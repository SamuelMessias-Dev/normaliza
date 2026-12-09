"""Create synthetic DOCX fixtures and optionally normalize them through the API."""
import argparse
import json
import struct
import time
import zlib
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from lxml import etree

ROOT = Path(__file__).resolve().parents[1] / "samples"
TITLES = {
    "01-simples": "Observação de bibliotecas comunitárias",
    "02-hierarquia": "Organização de acervos",
    "03-citacoes": "Leitura em espaços compartilhados",
    "04-imagens-tabelas": "Mapeamento de uso de espaços",
    "05-capa-existente": "Registros de circulação",
    "06-ambiguo": "Notas sobre catalogação",
    "07-notas-links": "Acesso a fontes abertas",
}
WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
BODY = ("Este estudo fictício observa como materiais acadêmicos são organizados em um ambiente de leitura. "
        "A descrição registra condições de uso e oferece um exemplo para testar a formatação de um documento.")


def add_text(document, text=BODY):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.line_spacing = 2
    paragraph.paragraph_format.first_line_indent = Cm(.3)
    first = paragraph.add_run(text[:20])
    first.bold = True
    second = paragraph.add_run(text[20:])
    for run in (first, second):
        run.font.name = "Courier New"
        run.font.size = Pt(15)
    return paragraph


def sample_image():
    width, height = 240, 90
    colors = ((123, 159, 229), (230, 202, 125), (142, 184, 160))
    raw = b"".join(b"\x00" + b"".join(bytes(colors[min(x // 80, 2)]) for x in range(width))
                   for _ in range(height))

    def chunk(kind, value):
        return struct.pack(">I", len(value)) + kind + value + struct.pack(">I", zlib.crc32(kind + value))

    return BytesIO(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
                   + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def add_link_and_note(paragraph):
    hyperlink = OxmlElement("w:hyperlink")
    rid = paragraph.part.relate_to("https://example.org/", f"{REL_NS}/hyperlink", is_external=True)
    hyperlink.set(qn("r:id"), rid)
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "Fonte de exemplo"
    run.append(text)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)
    note = OxmlElement("w:footnoteReference")
    note.set(qn("w:id"), "1")
    paragraph.add_run()._r.append(note)


def attach_note_part(file):
    with ZipFile(file) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    rels_name = "word/_rels/document.xml.rels"
    rels = etree.fromstring(parts[rels_name])
    etree.SubElement(rels, f"{{{etree.QName(rels).namespace}}}Relationship", Id="rIdSyntheticNote",
                     Target="footnotes.xml", Type=f"{REL_NS}/footnotes")
    types_name = "[Content_Types].xml"
    types = etree.fromstring(parts[types_name])
    etree.SubElement(types, f"{{{etree.QName(types).namespace}}}Override", PartName="/word/footnotes.xml",
                     ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml")
    parts[rels_name] = etree.tostring(rels)
    parts[types_name] = etree.tostring(types)
    parts["word/footnotes.xml"] = (
        f'<w:footnotes xmlns:w="{WORD_NS}"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/>'
        '<w:t>Nota de rodapé sintética.</w:t></w:r></w:p></w:footnote></w:footnotes>'
    ).encode()
    with ZipFile(file, "w", ZIP_DEFLATED) as target:
        for name, content in parts.items():
            target.writestr(name, content)


def generate(directory=ROOT / "originais"):
    directory.mkdir(parents=True, exist_ok=True)
    files = []
    for name, title in TITLES.items():
        document = Document()
        document.core_properties.author = "Equipe Fictícia de Testes"
        document.core_properties.title = title
        section = document.sections[0]
        section.top_margin = section.left_margin = Cm(1)
        if name == "05-capa-existente":
            for line in ("Instituto Fictício de Pesquisa", "Equipe Fictícia", title, "Cidade Modelo", "2026"):
                document.add_paragraph(line).alignment = WD_ALIGN_PARAGRAPH.CENTER
            document.add_page_break()
        if name == "06-ambiguo":
            document.add_paragraph("CONJUNTO A")
            document.add_paragraph("“Frase breve sem fonte identificada.”")
        else:
            document.add_heading("1 Introdução", level=1)
        paragraph = add_text(document)
        if name == "02-hierarquia":
            document.add_heading("1.1 Procedimento", level=2)
            add_text(document)
            document.add_paragraph("Organizar a classificação do acervo.", style="List Bullet")
            document.add_heading("2 Resultados", level=1)
            add_text(document)
        if name == "03-citacoes":
            document.add_paragraph("Os projetos simulados permitem observar padrões recorrentes em acervos "
                                   "de estudo. A análise considera os elementos disponíveis no ambiente. "
                                   "(Exemplo, 2024, p. 4)", style="Quote")
            document.add_heading("Referências", level=1)
            document.add_paragraph("EXEMPLO, A. Pesquisa de demonstração. Cidade Modelo: Editora Fictícia, 2024.")
        if name == "04-imagens-tabelas":
            document.add_paragraph("Figura 1 — Faixas de observação", style="Caption")
            document.add_picture(sample_image(), width=Cm(7))
            document.add_paragraph("Tabela 1 — Categorias fictícias", style="Caption")
            table = document.add_table(rows=2, cols=2)
            for cell, value in zip((cell for row in table.rows for cell in row.cells),
                                   ("Categoria", "Total", "Modelo A", "12"), strict=True):
                cell.text = value
        if name == "07-notas-links":
            add_link_and_note(paragraph)
        file = directory / f"{name}.docx"
        document.save(file)
        if name == "07-notas-links":
            attach_note_part(file)
        files.append(file)
    return files


def processed(files, api):
    import httpx

    with httpx.Client(base_url=api.rstrip("/"), timeout=12, trust_env=False) as client:
        for file in files:
            response = client.post("/api/v1/documents", files={"file": (file.name, file.read_bytes())})
            response.raise_for_status()
            base = f"/api/v1/documents/{response.json()['id']}"
            options = {}
            if file.stem in {"02-hierarquia", "05-capa-existente"}:
                options = {"cover": True, "title_page": file.stem.startswith("02"),
                           "toc": file.stem.startswith("02"), "title": TITLES[file.stem],
                           "authors": "Equipe Fictícia", "institution": "Instituto Fictício de Pesquisa",
                           "city": "Cidade Modelo", "year": "2026", "nature": "Exercício acadêmico fictício."}
            client.post(f"{base}/normalize", json=options).raise_for_status()
            for _ in range(240):
                report = client.get(f"{base}/status").raise_for_status().json()
                if report["status"] in {"completed", "failed"}:
                    break
                time.sleep(.25)
            if report["status"] != "completed":
                raise RuntimeError(f"{file.name}: {report}")
            target = ROOT / "processados" / file.stem
            target.mkdir(parents=True, exist_ok=True)
            for extension in ("docx", "pdf"):
                result = client.get(f"{base}/download/{extension}").raise_for_status()
                (target / f"normalizado.{extension}").write_bytes(result.content)
            report = client.get(f"{base}/report").raise_for_status().json()
            (target / "relatorio.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n")
            client.delete(base).raise_for_status()
            print(f"{file.stem}: {report['pages']} página(s), integridade {report['integrity']['passed']}", flush=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--api", help="URL do FastAPI ou do proxy Next.js para gerar os resultados")
    arguments = parser.parse_args()
    generated = generate()
    if arguments.api:
        processed(generated, arguments.api)
