import json
import os
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree

from .package import DocumentError, xml

RULES_DIR = Path(os.environ.get("RULES_DIR", Path(__file__).resolve().parent.parent.parent.parent / "config/rules"))
PROFILE = json.loads((RULES_DIR / "academic.json").read_text())
SEMANTIC = {"b", "bCs", "i", "iCs", "u", "strike", "dstrike", "vertAlign", "lang", "rStyle",
            "smallCaps", "caps", "vanish", "rtl", "em", "highlight"}


def word_element(name, **attributes):
    element = OxmlElement(f"w:{name}")
    for key, value in attributes.items():
        element.set(qn(f"w:{key}"), str(value))
    return element


def local(element):
    return etree.QName(element).localname if isinstance(element.tag, str) else ""


def attribute(element, name):
    return element.get(qn(f"w:{name}"))


def field(paragraph, instruction):
    paragraph.add_run()._r.append(word_element("fldChar", fldCharType="begin", dirty="true"))
    instruction_node = word_element("instrText")
    instruction_node.text = f" {instruction} "
    instruction_node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    paragraph.add_run()._r.append(instruction_node)
    paragraph.add_run()._r.append(word_element("fldChar", fldCharType="separate"))
    paragraph.add_run("Atualize o campo no Word." if instruction.startswith("TOC") else "1")
    paragraph.add_run()._r.append(word_element("fldChar", fldCharType="end"))


def apply_font(run, font, size):
    run.font.name = font
    run.font.size = Pt(size)
    fonts = run._element.rPr.rFonts
    for name in list(fonts.attrib):
        del fonts.attrib[name]
    for script in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{script}"), font)
    complex_size = run._element.rPr.find(qn("w:szCs"))
    if complex_size is not None:
        complex_size.set(qn("w:val"), str(size * 2))


def page_start(section, start=None):
    numbering = section.find(qn("w:pgNumType"))
    if numbering is not None:
        section.remove(numbering)
    if start is not None:
        section.insert_element_before(word_element("pgNumType", start=start, fmt="decimal"),
                                      "w:cols", "w:formProt", "w:vAlign", "w:titlePg", "w:docGrid")


def signature(node):
    tag = local(node)
    if tag == "pPr":
        columns = [signature(child) for child in node if local(child) in {"numPr", "sectPr"}]
        return ("pPr", tuple(columns)) if columns else None
    if tag == "rPr":
        # Existing semantic properties are separately compared as a subset.
        return None
    if tag == "sectPr":
        children = [signature(child) for child in node if local(child) in
                    {"headerReference", "footerReference", "footnotePr", "endnotePr", "cols"}]
        return (tag, tuple(children))
    return (node.tag, tuple(sorted(node.attrib.items())), node.text or "",
            tuple(item for child in node if (item := signature(child)) is not None))


def semantic_runs(node):
    return [set(etree.tostring(prop, method="c14n", exclusive=True) for prop in run.iterfind(qn("w:rPr") + "/*")
                if local(prop) in SEMANTIC) for run in node.xpath(".//w:r", namespaces={"w": qn("w:r")[1:].split("}")[0]})]


def format_note_part(data, font):
    root = xml(data)
    for note in root:
        if attribute(note, "type") not in (None, "normal"):
            continue
        for paragraph in note.iter(qn("w:p")):
            props = paragraph.find(qn("w:pPr"))
            if props is None:
                props = word_element("pPr")
                paragraph.insert(0, props)
            for element in list(props):
                if local(element) in {"spacing", "jc", "ind", "pageBreakBefore", "keepNext"}:
                    props.remove(element)
            props.extend([word_element("spacing", before=0, after=0, line=240, lineRule="auto"),
                          word_element("jc", val="left")])
            for run in paragraph.iter(qn("w:r")):
                if not any(child.tag == qn("w:t") for child in run):
                    continue
                run_props = run.find(qn("w:rPr"))
                if run_props is None:
                    run_props = word_element("rPr")
                    run.insert(0, run_props)
                for element in list(run_props):
                    if local(element) in {"rFonts", "sz", "szCs", "color"}:
                        run_props.remove(element)
                run_props.insert(0, word_element("rFonts", ascii=font, hAnsi=font, cs=font, eastAsia=font))
                run_props.extend([word_element("color", val=PROFILE["institutional"]["text_color"]),
                                  word_element("sz", val=2*PROFILE["small_pt"]),
                                  word_element("szCs", val=2*PROFILE["small_pt"])])
    return etree.tostring(root, encoding="UTF-8", xml_declaration=True)


def merge_package(original, staged, output, note_font=None):
    with ZipFile(original) as source, ZipFile(staged) as modified, ZipFile(output, "w", ZIP_DEFLATED) as result:
        mutable = {"word/document.xml", "word/styles.xml", "word/settings.xml",
                   "word/_rels/document.xml.rels", "[Content_Types].xml"}
        source_names = set(source.namelist())
        modified_names = set(modified.namelist())
        for name in sorted(source_names | modified_names):
            # Only normalizer-owned parts can change. Preserve even unreferenced source parts.
            if name in modified_names and (name not in source_names or name in mutable):
                data = modified.read(name)
                if name in ("[Content_Types].xml", "word/_rels/document.xml.rels") and name in source_names:
                    root = xml(source.read(name))
                    new = xml(data)
                    key = (lambda node: node.get("Id")) if name.endswith(".rels") else (
                        lambda node: node.get("PartName") or node.get("Extension"))
                    known = {key(node) for node in root}
                    for node in new:
                        if key(node) not in known:
                            root.append(node)
                    data = etree.tostring(root, encoding="UTF-8", xml_declaration=True)
            else:
                data = source.read(name)
            if note_font and name in {"word/footnotes.xml", "word/endnotes.xml"}:
                data = format_note_part(data, note_font)
            result.writestr(name, data)


def verify(original, output, indices, report):
    namespaces = {"w": qn("w:r")[1:].split("}")[0]}
    with ZipFile(original) as source, ZipFile(output) as result:
        raw = xml(source.read("word/document.xml"))
        formatted = xml(result.read("word/document.xml"))
        before = [node for node in raw.find(qn("w:body")) if local(node) != "sectPr"]
        body = list(formatted.find(qn("w:body")))
        after = [body[index] for index in indices]
        consistent = len(before) == len(after) and all(
            signature(a) == signature(b) and all(x <= y for x, y in zip(semantic_runs(a), semantic_runs(b), strict=True))
            for a, b in zip(before, after)
        )
        preserved = [name for name in source.namelist() if name not in
                     {"word/document.xml", "word/styles.xml", "word/settings.xml",
                      "word/_rels/document.xml.rels", "[Content_Types].xml"}]
        consistent = consistent and all(source.read(name) == result.read(name) for name in preserved)
        report.integrity = {
            "passed": consistent,
            "original_blocks": len(before),
            "images": len(raw.xpath(".//w:drawing | .//w:pict", namespaces=namespaces)),
            "tables": len(raw.xpath(".//w:tbl", namespaces=namespaces)),
            "footnote_references": len(raw.xpath(".//w:footnoteReference", namespaces=namespaces)),
            "hyperlinks": len(raw.xpath(".//w:hyperlink", namespaces=namespaces)),
        }
        if not consistent:
            raise DocumentError("A validação detectou alteração inesperada no conteúdo original.")


def normalize(original, directory, options, report, progress, classifier=None):
    from .reconstruct import normalize as reconstruct
    return reconstruct(original, directory, options, report, progress, classifier)
