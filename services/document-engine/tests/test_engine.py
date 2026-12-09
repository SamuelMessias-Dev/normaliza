import tempfile
import unittest
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from app.classifier import DeterministicClassifier
from app.engine import normalize, verify
from app.models import Options, Report, Stage
from app.package import DocumentError, MAX_UPLOAD, validate_docx
from scripts.make_samples import TITLES, generate


class EngineTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)
        self.sources = {path.stem: path for path in generate(self.directory / "inputs")}

    def run_engine(self, key, **settings):
        source = self.sources[key]
        validate_docx(source)
        report = Report(id="teste", status=Stage.UPLOADED, profile="academico", version="1.0.0")
        stages = []
        output = normalize(source, self.directory, Options(**settings), report, stages.append)
        self.assertEqual(stages, ["classifying", "formatting", "verifying"])
        self.assertTrue(report.integrity["passed"])
        return output, report

    def test_word_properties_and_semantic_bold(self):
        original = Document(self.sources["01-simples"])
        output, _ = self.run_engine("01-simples", font="Arial")
        normalized = Document(output)
        section = normalized.sections[0]
        self.assertAlmostEqual(section.page_width.cm, 21, places=2)
        self.assertAlmostEqual(section.page_height.cm, 29.7, places=2)
        for side in ("top", "left", "bottom", "right"):
            self.assertAlmostEqual(getattr(section, f"{side}_margin").cm,
                                   3 if side in {"top", "left"} else 2, places=2)
        headline, paragraph = normalized.paragraphs
        self.assertIn("Normaliza Seção 1", headline.style.name)
        self.assertEqual(headline._p.xpath("./w:pPr/w:outlineLvl")[0].get(qn("w:val")), "0")
        self.assertEqual(paragraph.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
        self.assertEqual(paragraph.paragraph_format.line_spacing, 1.5)
        self.assertAlmostEqual(paragraph.paragraph_format.first_line_indent.cm, 1.25, places=2)
        self.assertEqual(paragraph.runs[0].font.name, "Arial")
        self.assertEqual(paragraph.runs[0].font.size.pt, 12)
        self.assertTrue(paragraph.runs[0].bold)
        self.assertEqual(normalized.paragraphs[0].text, "1 INTRODUÇÃO")
        self.assertEqual([p.text for p in normalized.paragraphs][1:], [p.text for p in original.paragraphs][1:])
        self.assertIn("PAGE", "".join(normalized.sections[-1].header._element.xpath(".//w:instrText")[0].itertext()))

    def test_quote_and_references(self):
        output, report = self.run_engine("03-citacoes")
        _, _, quote, _, reference = Document(output).paragraphs
        self.assertAlmostEqual(quote.paragraph_format.left_indent.cm, 4, places=2)
        self.assertEqual(quote.paragraph_format.line_spacing, 1)
        self.assertEqual(quote.runs[0].font.size.pt, 10)
        self.assertEqual(reference.alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertEqual(reference.paragraph_format.line_spacing, 1)
        self.assertTrue(any(run.italic for run in reference.runs))

    def test_classification_ambiguity(self):
        original = Document(self.sources["06-ambiguo"])
        items = DeterministicClassifier().classify(original.paragraphs)
        self.assertEqual([item.kind for item in items], ["desconhecido", "desconhecido", "corpo"])
        output, report = self.run_engine("06-ambiguo")
        self.assertEqual(Document(output).paragraphs[0].text, original.paragraphs[0].text)
        self.assertEqual(report.elements["desconhecido"], 2)

    def test_images_and_tables(self):
        output, report = self.run_engine("04-imagens-tabelas")
        document = Document(output)
        self.assertEqual(len(document.inline_shapes), 1)
        self.assertEqual(document.tables[0].cell(1, 1).text, "12")
        self.assertEqual(report.integrity["images"], 1)
        self.assertEqual(report.integrity["tables"], 1)

    def test_notes_and_links(self):
        output, report = self.run_engine("07-notas-links")
        self.assertEqual(report.integrity["footnote_references"], 1)
        self.assertEqual(report.integrity["hyperlinks"], 1)
        with ZipFile(output) as result, ZipFile(self.sources["07-notas-links"]) as original:
            self.assertIn(b'w:val="20"', result.read("word/footnotes.xml"))
            self.assertIn("Nota de rodapé sintética.".encode(), result.read("word/footnotes.xml"))
            self.assertIn(b"https://example.org/", result.read("word/_rels/document.xml.rels"))

    def test_cover_title_page_toc(self):
        output, _ = self.run_engine("02-hierarquia", cover=True, title_page=True, toc=True,
                                    authors="Autora Fictícia", title="Trabalho de teste",
                                    city="Cidade Modelo", year="2026")
        document = Document(output)
        self.assertEqual(sum(p.text == "Trabalho de teste" for p in document.paragraphs), 2)
        self.assertEqual(sum(p.text == "SUMÁRIO" for p in document.paragraphs), 1)
        self.assertTrue(document._element.xpath(".//w:instrText[contains(text(),'TOC')]"))
        self.assertEqual(len(document.sections), 3)

    def test_no_duplicate_existing_cover(self):
        key = "05-capa-existente"
        output, report = self.run_engine(key, cover=True, authors="Equipe Fictícia",
                                         title=TITLES[key], city="Cidade Modelo", year="2026")
        self.assertEqual(sum(p.text == TITLES[key] for p in Document(output).paragraphs), 1)
        self.assertTrue(any("Capa existente" in change for change in report.changes))

    def test_preserve_existing_toc_and_title_page(self):
        document = Document(self.sources["01-simples"])
        document.paragraphs[0].insert_paragraph_before("Folha de rosto")
        document.paragraphs[1].insert_paragraph_before("SUMÁRIO")
        document.save(self.sources["01-simples"])
        output, report = self.run_engine("01-simples", toc=True, title_page=True,
                                        title="Trabalho", authors="Autora Fictícia", city="Cidade", year="2026")
        self.assertEqual(sum(p.text == "SUMÁRIO" for p in Document(output).paragraphs), 1)
        self.assertTrue(any("sumário inserido" in change for change in report.changes))
        self.assertTrue(any("Folha de rosto existente" in change for change in report.changes))

    def test_integrity_refuses_an_altered_word(self):
        source = self.sources["01-simples"]
        altered = self.directory / "alterado.docx"
        document = Document(source)
        document.paragraphs[1].runs[0].text = "Alteração indevida"
        document.save(altered)
        report = Report(id="teste", status=Stage.VERIFYING, profile="academico", version="1.0.0")
        with self.assertRaisesRegex(DocumentError, "alteração inesperada"):
            verify(source, altered, [0, 1], report)
        self.assertFalse(report.integrity["passed"])

    def test_extension_is_not_a_validity_check(self):
        invalid = self.directory / "invalid.docx"
        invalid.write_text("texto simples")
        with self.assertRaises(DocumentError):
            validate_docx(invalid)

    def test_reject_oversize_traversal_macros_and_external_targets(self):
        file = self.directory / "invalid.docx"
        with file.open("wb") as output:
            output.truncate(MAX_UPLOAD + 1)
        with self.assertRaisesRegex(DocumentError, "limite"):
            validate_docx(file)
        with ZipFile(self.sources["01-simples"]) as source:
            parts = {name: source.read(name) for name in source.namelist()}
        for part, data, expected in (
            ("../escapa", b"texto", "caminho"),
            ("word/vbaProject.bin", b"macro", "Macros"),
            ("word/media/huge.bin", b"0" * 1_000_000, "compactada"),
            ("word/_rels/bad.xml.rels", b'<Relationships><Relationship TargetMode="External" '
             b'Type="image" Target="https://example.org/image"/></Relationships>', "externa"),
        ):
            with self.subTest(part=part):
                with ZipFile(file, "w", ZIP_DEFLATED) as archive:
                    for name, content in {**parts, part: data}.items():
                        archive.writestr(name, content)
                with self.assertRaisesRegex(DocumentError, expected):
                    validate_docx(file)


if __name__ == "__main__":
    unittest.main()
