"""Cross-check final PDF page locations and populate the native DOCX TOC cache."""
import re
from zipfile import ZIP_DEFLATED, ZipFile

from docx.oxml.ns import qn
from lxml import etree

from .engine import PROFILE, word_element
from .package import DocumentError, xml
from .structure import clean, normalized

DOTS = re.compile(r"[.·…]{3,}\s*(\d+)\s*$")


def outline(reader, items=None):
    for item in reader.outline if items is None else items:
        if isinstance(item, list):
            yield from outline(reader, item)
        else:
            page = reader.get_destination_page_number(item)
            if item.title and page is not None:
                yield clean(item.title), page + 1


def verify_pdf(reader, report):
    plan = report.pagination
    if not plan:
        return []
    pages = [page.extract_text() or "" for page in reader.pages]
    for i, (page, text) in enumerate(zip(reader.pages, pages, strict=True), 1):
        if not text.strip() and not tuple(page.images) and not (page.get_contents().get_data().strip() if page.get_contents() else b""):
            raise DocumentError(f"A página {i} ficou vazia após a renderização.")
        if not text.strip() and not tuple(page.images):
            stream = page.get_contents()
            graph = stream and any(op in {b"S", b"f", b"f*", b"B", b"Do", b"sh", b"B*", b"s"} for _,op in stream.operations)
            if not graph:
                raise DocumentError(f"A página {i} ficou vazia após a renderização.")
    if plan["cover"] and any(normalized(clean(line)) not in normalized(clean(pages[0]))
                            for line in plan["cover_lines"] if line):
        raise DocumentError("Os dados da capa excederam a primeira página. Reduza o comprimento dos campos.")
    destinations = dict(outline(reader))
    start = destinations.get(plan["textual_start"])
    if plan["textual_start"] and start is None:
        raise DocumentError("O início textual não foi localizado no PDF final.")
    offset = int(plan["cover"])
    if start and any(text.splitlines()[:1] == [str(page-offset)]
                     for page,text in enumerate(pages[:start-1], 1) if text):
        raise DocumentError("Numeração visível encontrada antes do início textual.")
    if start and any("Campo PAGE" in change for change in report.changes):
        for page, text in enumerate(pages[start-1:], start):
            number = str(page-offset)
            lines = [line.strip() for line in text.splitlines() if line.strip()]
            if lines == [number] and not tuple(reader.pages[page-1].images):
                raise DocumentError(f"A página física {page} contém apenas o número de página.")
            if not lines or number not in {lines[0], lines[-1]}:
                raise DocumentError(f"O número acadêmico esperado na página física {page} é {number}.")
    plan["textual_physical_page"] = start
    plan["textual_number"] = start-offset if start else None
    if not plan["toc"]:
        return []
    toc = next((index for index,text in enumerate(pages[:start-1]) if text.strip().splitlines()[:1] == ["SUMÁRIO"]), None)
    if toc is None:
        raise DocumentError("O sumário não foi localizado nas páginas pré-textuais do PDF.")
    expected = []
    for item in plan["entries"]:
        page = destinations.get(item["title"])
        if page is None:
            raise DocumentError("Há um título do documento sem destino no PDF.")
        expected.append({**item, "page":page-offset})
    read = []
    pending = []
    for text in pages[toc:start-1]:
        for line in text.splitlines():
            if clean(line) == "SUMÁRIO" or not line.strip():
                continue
            match = DOTS.search(line)
            if match:
                pending.append(line[:match.start()])
                read.append((normalized(clean(" ".join(pending))), int(match[1])))
                pending.clear()
            else:
                pending.append(line)
    want = [(normalized(clean(entry["title"])), entry["page"]) for entry in expected]
    if read != want:
        raise DocumentError("O sumário renderizado não corresponde à hierarquia e à paginação finais.")
    plan["entries"] = expected
    plan["toc_physical_page"] = toc + 1
    return expected


def cache_toc(source, entries):
    """Keep the TOC field and write its verified result into the Word package."""
    if not entries:
        return
    staged = source.with_name("toc-cache.docx")
    try:
        with ZipFile(source) as original, ZipFile(staged, "w", ZIP_DEFLATED) as output:
            for name in original.namelist():
                data = original.read(name)
                if name == "word/document.xml":
                    root = xml(data)
                    for instruction in root.iter(qn("w:instrText")):
                        if (instruction.text or "").strip().upper().split()[:1] == ["TOC"]:
                            set_cache(instruction, entries)
                            break
                    else:
                        raise DocumentError("O campo de sumário não foi encontrado no DOCX final.")
                    data = etree.tostring(root, encoding="UTF-8", xml_declaration=True)
                output.writestr(name, data)
        staged.replace(source)
    finally:
        staged.unlink(missing_ok=True)


def set_cache(instruction, entries):
    source_run = instruction.getparent()
    paragraph = source_run.getparent()
    field_end = next((run for run in paragraph if any(node.get(qn("w:fldCharType")) == "end"
                      for node in run.iter(qn("w:fldChar")))), None)
    if field_end is None:
        raise DocumentError("O campo de sumário do DOCX está incompleto.")
    begin = list(paragraph).index(source_run)
    for child in list(paragraph)[begin+2:]:
        paragraph.remove(child)
    current = paragraph
    available = PROFILE["paper_cm"][0] - PROFILE["margins_cm"]["left"] - PROFILE["margins_cm"]["right"]
    indent = round(available * 1440 / 2.54)
    for i, entry in enumerate(entries):
        if i:
            new = word_element("p")
            current.addnext(new)
            current = new
        props = word_element("pPr")
        props.append(word_element("pStyle", val=f"TOC{entry['level']}"))
        tabs = word_element("tabs")
        tabs.append(word_element("tab", val="right", leader="dot", pos=indent))
        props.append(tabs)
        props.append(word_element("ind", left=(entry["level"]-1)*216))
        props.append(word_element("outlineLvl", val=9))
        current.insert(0, props)
        run = word_element("r")
        title = word_element("t")
        title.text = entry["title"]
        num = word_element("t")
        num.text = str(entry["page"])
        run.extend([title, word_element("tab"), num])
        current.append(run)
    current.append(field_end)
