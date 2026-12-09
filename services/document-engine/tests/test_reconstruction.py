import os
import tempfile
import time
import unittest
from io import BytesIO
from pathlib import Path

import httpx
from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader

from app.engine import PROFILE, normalize
from app.models import Options, Report, Stage
from app.package import DocumentError
from app.structure import extract


def fixture(path, prefix="Aurora"):
    doc = Document()
    authors = "Renata Duarte" if prefix == "Aurora" else "Pedro Galvão"
    cover = (f"Instituto {prefix}", "Curso de Estatística", f"Estudo sobre amostragem {prefix}",
             authors, "Disciplina: Pesquisa", "Professor: José de Souza", "2025 / Salvador - BA")
    for text in cover:
        doc.add_paragraph(text)
    doc.add_page_break()
    doc.add_paragraph("Resumo")
    doc.add_paragraph("Resumo sintético sobre dados de observação.")
    doc.add_paragraph("Palavras-chave: dados, método.")
    doc.add_paragraph("Abstract")
    doc.add_paragraph("This synthetic study concerns observation.")
    doc.add_paragraph("Sumário")
    doc.add_paragraph("Introdução ...... 18\nDesenvolvimento ...... 19")
    doc.add_page_break()
    doc.add_paragraph("1.\tIntrodução")
    doc.add_paragraph("Costa (2001) analisa observações disponíveis.")
    doc.add_paragraph("2 - DESENVOLVIMENTO")
    doc.add_paragraph("2.1 Técnicas de coleta")
    doc.add_paragraph("“A observação deve ser registrada.” (Costa, 2001, p. 2)", "Quote")
    doc.add_paragraph("2.2 Resultados preliminares")
    doc.add_paragraph("Transcrição de entrevista:")
    doc.add_paragraph("“Ao registrar os dados, observei mudanças no comportamento.”")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0,0).text = "Categoria"
    table.cell(0,1).text = "Total"
    table.cell(1,0).text = "Modelo"
    table.cell(1,1).text = "19"
    doc.add_paragraph("Tabela 1 — Distribuição. Fonte: dados da equipe.")
    doc.add_paragraph("Metodologia")
    doc.add_paragraph("Foi usada observação direta.")
    doc.add_paragraph("Bibliografia")
    doc.add_paragraph("Costa, Raul. Método inicial. Salvador: Editora Sul, 2001.")
    doc.add_paragraph("ALMEIDA, Rui. Técnicas de observação. Recife: Editora Norte, 2000.")
    doc.save(path)


def terminal(client, base):
    deadline = time.monotonic() + 65
    while time.monotonic() < deadline:
        state = client.get(f"{base}/status").raise_for_status().json()
        if state["status"] in {"completed", "failed"}:
            return client.get(f"{base}/report").raise_for_status().json()
        time.sleep(.2)
    raise RuntimeError("Job exceeded test timeout")


class ReconstructionTests(unittest.TestCase):
    def setUp(self):
        root = tempfile.TemporaryDirectory()
        self.addCleanup(root.cleanup)
        self.directory = Path(root.name)
        self.source = self.directory / "source.docx"
        fixture(self.source)

    def process(self, **options):
        report = Report(id="test",status=Stage.UPLOADED,profile=PROFILE["id"],version=PROFILE["version"])
        return normalize(self.source,self.directory,Options(**options),report,lambda _:None), report

    def test_structure_and_integrity(self):
        output, report = self.process(cover=True,title_page=True,layout="completo")
        self.assertTrue(report.integrity["passed"])
        document = Document(output)
        texts = [p.text for p in document.paragraphs]
        self.assertEqual(texts.count("SUMÁRIO"), 1)
        self.assertEqual(texts.count("Instituto Aurora"), 2)  # cover and title page
        self.assertNotIn("Introdução ...... 18", "\n".join(texts))
        self.assertIn("3 METODOLOGIA", texts)
        self.assertIn("Palavras-chave: dados, método.", texts)
        self.assertIn("REFERÊNCIAS", texts)
        self.assertEqual([p.text.split(",")[0] for p in document.paragraphs[-2:]], ["ALMEIDA", "COSTA"])
        self.assertTrue(any(r.italic for r in document.paragraphs[-2].runs))
        self.assertIn("A observação deve ser registrada. (Costa, 2001, p. 2)", texts)
        self.assertIn("Ao registrar os dados, observei mudanças no comportamento.", texts)
        table = document.tables[0]
        self.assertEqual(table.cell(1,1).text, "19")
        self.assertTrue(table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
        self.assertEqual(table._tbl.tblPr.xpath("./w:tblBorders/w:insideV")[0].get(qn("w:val")), "nil")
        self.assertIn("Tabela 1", "".join(table._tbl.getprevious().xpath(".//w:t/text()")))
        self.assertEqual("".join(table._tbl.getnext().xpath(".//w:t/text()")), "Fonte: dados da equipe.")

    def test_incomplete_and_no_cover_no_toc(self):
        doc = Document()
        doc.add_paragraph("Introdução")
        doc.add_paragraph("Uma estrutura sem capa e sem sumário.")
        doc.save(self.source)
        output, report = self.process(layout="compacto")
        self.assertEqual([p.text for p in Document(output).paragraphs],
                         ["1 INTRODUÇÃO","Uma estrutura sem capa e sem sumário."])
        self.assertFalse(report.pagination["cover"])
        self.assertFalse(report.pagination["toc"])
        with self.assertRaisesRegex(DocumentError,"autoria"):
            self.process(cover=True)

    def test_conflicting_form_and_document(self):
        self.assertEqual(extract(Document(self.source)).metadata.authors,"Renata Duarte")
        with self.assertRaisesRegex(DocumentError,"instituição"):
            self.process(cover=True,institution="Instituto Boreal")

    @unittest.skipUnless(os.getenv("NORMALIZA_TEST_API"),"Requer API e LibreOffice.")
    def test_real_export_and_separate_documents(self):
        other = self.directory / "other.docx"
        fixture(other, "Boreal")
        with httpx.Client(base_url=os.environ["NORMALIZA_TEST_API"], trust_env=False) as client:
            docs = []
            for source in (self.source, other):
                uploaded = client.post("/api/v1/documents",files={"file":(source.name,source.read_bytes())}).raise_for_status().json()
                docs.append(uploaded)
            base = [f"/api/v1/documents/{d['id']}" for d in docs]
            self.assertEqual([d["metadata"]["institution"] for d in docs],["Instituto Aurora","Instituto Boreal"])
            self.assertEqual(client.post(f"{base[0]}/normalize",json={"institution":"Instituto Boreal","cover":True}).status_code,422)
            for path in base:
                client.post(f"{path}/normalize",json={"layout":"completo","cover":True,"title_page":True}).raise_for_status()
            for i,path in enumerate(base):
                report = terminal(client,path)
                self.assertEqual(report["status"], "completed",report["message"])
                self.assertTrue(report["integrity"]["passed"])
                pdf = PdfReader(BytesIO(client.get(f"{path}/download/pdf").raise_for_status().content))
                texts = [p.extract_text() for p in pdf.pages]
                mine = ("Aurora","Boreal")[i]
                other_name = ("Boreal","Aurora")[i]
                self.assertTrue(all(t.strip() for t in texts))
                self.assertIn(f"Instituto {mine}", texts[0])
                self.assertNotIn(f"Instituto {other_name}","\n".join(texts))
                self.assertIn("Palavras-chave", texts[2])
                self.assertIn("ABSTRACT", texts[3])
                self.assertIn("SUMÁRIO", texts[4])
                self.assertTrue(texts[5].startswith("5\n1 INTRODUÇÃO"))
                result = Document(BytesIO(client.get(f"{path}/download/docx").raise_for_status().content))
                self.assertIn("2.1 Técnicas de coleta\t6", [p.text for p in result.paragraphs])
                self.assertTrue(all(entry["page"] > 0 for entry in report["pagination"]["entries"]))
                client.delete(path).raise_for_status()
