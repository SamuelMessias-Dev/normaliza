"""Apply an academic layout while preserving the source package and protected payload."""
import re
from collections import Counter
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from .engine import PROFILE, SEMANTIC, apply_font, attribute, field, local, merge_package, page_start, semantic_runs, signature, word_element
from .package import DocumentError, xml
from .structure import Block, Kind, SECTION, YEAR, clean, comparable, estimated_lines, extract, resolve_metadata, toc_field

RULES = PROFILE["institutional"]
FRONT_HEADINGS = {Kind.ABSTRACT_PT, Kind.ABSTRACT_EN, Kind.FRONT, Kind.TOC}
BACK_HEADINGS = {Kind.REFERENCES, Kind.ANNEX, Kind.APPENDIX, Kind.POST}
SECTION_KINDS = {Kind.HEADING, Kind.SUBHEADING}
SMALL = {Kind.QUOTE, Kind.TESTIMONY, Kind.CAPTION, Kind.SOURCE, Kind.NOTE}
QUOTES = {'“':'”', '"':'"', '«':'»', '„':'“'}


def paragraph_of(node, document):
    return Paragraph(node, document._body)


def spans(paragraph):
    return [node for node in paragraph._p.xpath(".//w:t | .//w:tab | .//w:br | .//w:cr")
            if node.getparent().tag == qn("w:r") and attribute(node, "type") != "page"]


def replace_span(paragraph, first, last, replacement):
    """Replace a structural range without rebuilding the runs around it."""
    offset = 0
    inserted = False
    for node in spans(paragraph):
        text = node.text or "" if local(node) == "t" else "\t"
        end = offset + len(text)
        if end > first and offset < last:
            left = text[:max(0, first - offset)]
            right = text[min(last - offset, len(text)):]
            value = left + (replacement if not inserted else "") + right
            inserted = True
            if local(node) != "t":
                replacement_node = word_element("t")
                node.addprevious(replacement_node)
                node.getparent().remove(node)
                node = replacement_node
            node.text = value
            node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        offset = end
    if not inserted and replacement:
        first_run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
        first_run._r.insert(0 if first_run._r.rPr is None else 1, word_element("t"))
        new = first_run._r.find(qn("w:t"))
        new.text = replacement
        new.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def academic_style(document, font, level):
    name = f"Normaliza Seção {level}" if level else "Normaliza Corpo acadêmico"
    if name in document.styles:
        style = document.styles[name]
    else:
        style = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = None
    style.font.name = font
    style.font.size = Pt(PROFILE["body_pt"])
    if level:
        style.font.bold = level == 1
    return style


def clean_formatting(paragraph, document, font, kind, level=0):
    old = paragraph.style
    styling = academic_style(document, font, level)
    old_props = paragraph._p.get_or_add_pPr()
    numbering = old_props.find(qn("w:numPr"))
    is_list = kind == Kind.LIST
    if is_list and numbering is None and old:
        numbering = old._element.find(".//" + qn("w:numPr"))
    for prop in list(old_props):
        if local(prop) not in {"pPrChange", "bidi", "framePr"}:
            old_props.remove(prop)
    paragraph.style = styling if not is_list or numbering is not None else old
    props = paragraph._p.get_or_add_pPr()
    if numbering is not None and is_list:
        props.append(deepcopy(numbering))
    if level:
        props.append(word_element("outlineLvl", val=level - 1))
    else:
        props.append(word_element("outlineLvl", val=9))
    fmt = paragraph.paragraph_format
    fmt.widow_control = True
    fmt.keep_with_next = bool(level or kind in FRONT_HEADINGS | BACK_HEADINGS)
    fmt.keep_together = bool(level or kind in FRONT_HEADINGS | BACK_HEADINGS)
    fmt.page_break_before = False
    fmt.space_before = Pt(RULES["heading_before_pt"] if level else 0)
    fmt.space_after = Pt(RULES["reference_gap_pt"] if kind == Kind.REFERENCE else RULES["heading_after_pt"] if level else 0)
    fmt.line_spacing = 1 if kind in SMALL | FRONT_HEADINGS | BACK_HEADINGS | {Kind.REFERENCE, Kind.COVER, Kind.TITLE_PAGE} else PROFILE["body_spacing"]
    quoted = kind in {Kind.QUOTE, Kind.TESTIMONY}
    body = kind in {Kind.BODY, Kind.SHORT_QUOTE, Kind.INDIRECT, Kind.KEYWORDS}
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if kind in FRONT_HEADINGS | BACK_HEADINGS else (
        WD_ALIGN_PARAGRAPH.JUSTIFY if body or quoted else WD_ALIGN_PARAGRAPH.LEFT)
    if not is_list:
        fmt.left_indent = Cm(PROFILE["quote_indent_cm"] if quoted else 0)
        fmt.first_line_indent = Cm(PROFILE["first_line_cm"] if body and kind != Kind.KEYWORDS else 0)
        fmt.right_indent = Cm(0)
    elements = paragraph._p.xpath(".//w:r[w:t]")
    presentation_heading = level > 0 or kind in FRONT_HEADINGS | BACK_HEADINGS
    # A property shared by the whole heading is presentation. Preserve emphasis
    # on individual terms when the author marked only part of the heading.
    uniform_italic = presentation_heading and bool(elements) and len({
        Run(element,paragraph).italic for element in elements
    }) == 1
    uniform_bold = presentation_heading and bool(elements) and len({
        Run(element,paragraph).bold for element in elements
    }) == 1
    for element in elements:
        run = Run(element, paragraph)
        run_props = element.get_or_add_rPr()
        style = old
        visited = set()
        while style and style.style_id not in visited:
            visited.add(style.style_id)
            inherited = style._element.find(qn("w:rPr"))
            for prop in inherited if inherited is not None else ():
                if local(prop) in SEMANTIC - {"rStyle"} and run_props.find(prop.tag) is None:
                    run_props.append(deepcopy(prop))
            style = style.base_style
        for prop in list(run_props):
            if local(prop) not in SEMANTIC:
                run_props.remove(prop)
        apply_font(run, font, PROFILE["small_pt"] if kind in SMALL else PROFILE["body_pt"])
        run.font.color.rgb = RGBColor.from_string(RULES["text_color"])
        if uniform_italic:
            run.italic = False
        if uniform_bold or level == 1 or kind in FRONT_HEADINGS | BACK_HEADINGS:
            run.bold = level in {1,2} or kind in FRONT_HEADINGS | BACK_HEADINGS


def set_style_for_heading(paragraph, block, counters):
    actual = paragraph.text
    scanned = actual.strip()
    parsed = SECTION.fullmatch(scanned)
    offset = len(actual) - len(actual.lstrip())
    expected = clean(parsed[2] if parsed else scanned)
    level = min(block.level, len(counters))
    if level > 1 and not counters[level-2]:
        level = max(1, next((index + 2 for index in reversed(range(level-1)) if counters[index]), 1))
    counters[level-1] += 1
    counters[level:] = [0] * (len(counters) - level)
    number = ".".join(str(v) for v in counters[:level])
    prefix = (parsed.start(2) if parsed else 0) + offset
    if prefix:
        replace_span(paragraph, 0, prefix, number + " ")
    else:
        replace_span(paragraph, 0, 0, number + " ")
    if level == 1:
        for node in spans(paragraph):
            if local(node) == "t":
                node.text = (node.text or "").upper()
    return level, f"{number} {expected.upper() if level == 1 else expected}"


def strip_layout_breaks(node):
    for br in node.xpath(".//w:br[@w:type='page'] | .//w:lastRenderedPageBreak"):
        br.getparent().remove(br)


def remove_section_breaks(document, report):
    body = document._element.body
    root = body.get_or_add_sectPr()
    for sect in body.xpath(".//w:sectPr"):
        cols = sect.xpath("./w:cols/@w:num")
        if cols and cols[0] not in {"1", "0"}:
            raise DocumentError("O DOCX possui seções multicoluna. Converta-as para uma coluna para preservar o fluxo.")
        if sect is not root:
            if sect.xpath("./w:headerReference | ./w:footerReference"):
                raise DocumentError("O DOCX possui cabeçalhos distintos por seção. Revise essas seções antes de normalizar.")
            sect.getparent().remove(sect)
    if root.xpath("./w:headerReference | ./w:footerReference"):
        # Remove standalone page-number furniture only. Textual running headers are preserved.
        for ref in list(root.xpath("./w:headerReference | ./w:footerReference")):
            part = document.part.related_parts.get(ref.get(qn("r:id")))
            if part is None:
                continue
            element = part.element
            codes = element.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr")
            if any(code.strip().upper().split()[:1] == ["PAGE"] for code in codes):
                # Retain mixed furniture using independent front-page versions below.
                if element.xpath(".//w:drawing | .//w:pict") or any(
                   text.strip() and not text.strip().isdigit() for text in element.xpath(".//w:t/text()")):
                    raise DocumentError("Há numeração misturada ao conteúdo de um cabeçalho. Separe o campo PAGE antes de normalizar.")
                root.remove(ref)
                report.changes.append("Paginação herdada removida para recompor a numeração.")
    for child in root.xpath("./w:titlePg | ./w:docGrid"):
        root.remove(child)
    section = document.sections[-1]
    section.page_width, section.page_height = map(Cm, PROFILE["paper_cm"])
    for side, value in PROFILE["margins_cm"].items():
        setattr(section, f"{side}_margin", Cm(value))
    section.gutter = Cm(0)
    section.header_distance = Cm(PROFILE["page_number_from_top_cm"])
    section.start_type = WD_SECTION_START.NEW_PAGE
    return root


def attach_section(previous, template, document, start=None):
    if previous.tag != qn("w:p") or toc_field(previous):
        marker = word_element("p")
        # The section break belongs outside the Word field. Writer can replace
        # every paragraph inside a TOC when recalculating its result.
        props = marker.get_or_add_pPr()
        props.append(word_element("spacing", after=0, before=0, line=20, lineRule="exact"))
        previous.addnext(marker)
        previous = marker
    section = deepcopy(template)
    page_start(section, start)
    previous.get_or_add_pPr().append(section)
    return section


def page_number(document, anchor, after_cover, final, font, report):
    if anchor is None:
        report.pending.append("Início textual incerto. A inserção de numeração exige um título reconhecido.")
        return
    template = deepcopy(final)
    previous = anchor.getprevious()
    if after_cover is not None and after_cover is not anchor:
        attach_section(after_cover.getprevious(), template, document, 1)
    if previous is not None:
        attach_section(previous, template, document, 1)
    page_start(final, 1 if previous is None or after_cover is anchor else None)
    p = paragraph_of(anchor, document)
    p.paragraph_format.page_break_before = False
    # Use the footer if an original header already carries academic content.
    section = document.sections[-1]
    header = section.footer if final.xpath("./w:headerReference") and not final.xpath("./w:footerReference") else section.header
    if final.xpath("./w:headerReference") and final.xpath("./w:footerReference"):
        report.pending.append("Cabeçalho e rodapé textuais foram mantidos. Revise a numeração manualmente.")
        return
    header.is_linked_to_previous = False
    paragraph = header.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    field(paragraph, "PAGE")
    for run in paragraph.runs:
        apply_font(run, font, PROFILE["small_pt"])
    report.changes.append("Campo PAGE aplicado somente a partir da primeira seção textual.")


def format_table(table, font, document):
    widths = [column.width.cm if column.width else 1 for column in table.columns]
    available = PROFILE["paper_cm"][0] - PROFILE["margins_cm"]["left"] - PROFILE["margins_cm"]["right"]
    total = sum(widths)
    table.autofit = False
    props = table._tbl.tblPr
    width = props.find(qn("w:tblW"))
    if width is not None:
        width.set(qn("w:type"), "dxa")
        width.set(qn("w:w"), str(round(Cm(available).twips)))
    for column, ratio in zip(table.columns, widths, strict=True):
        column.width = Cm(available * ratio / total)
    for old in props.xpath("./w:tblBorders | ./w:tblInd | ./w:tblpPr"):
        props.remove(old)
    borders = word_element("tblBorders")
    for side in ("top", "bottom", "insideH", "left", "right", "insideV"):
        borders.append(word_element(side, val="single" if side in {"top","bottom"} else "nil",
                                    sz=round(RULES["table_border_pt"]*8), color=RULES["text_color"]))
    props.insert_element_before(borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")
    for row in table.rows:
        for fixed_height in row._tr.xpath("./w:trPr/w:trHeight"):
            fixed_height.set(qn("w:hRule"), "atLeast")
            fixed_height.set(qn("w:val"), "0")
    for cell in table._tbl.xpath("./w:tr/w:tc"):
        tc_props = cell.get_or_add_tcPr()
        for old in tc_props.xpath("./w:tcBorders | ./w:shd | ./w:noWrap"):
            tc_props.remove(old)
        grid = cell.xpath("./w:tcPr/w:gridSpan/@w:val")
        # Auto cell width delegates merged-cell spans to the normalized grid.
        tc_width = tc_props.find(qn("w:tcW"))
        if tc_width is not None:
            tc_width.set(qn("w:type"), "auto" if grid else "dxa")
            if not grid:
                preceding = cell.xpath("preceding-sibling::w:tc")
                index = sum(int(c.xpath("./w:tcPr/w:gridSpan/@w:val")[0]) if c.xpath("./w:tcPr/w:gridSpan/@w:val") else 1 for c in preceding)
                if index < len(table.columns):
                    tc_width.set(qn("w:w"), str(table.columns[index].width.twips))
        for p in cell.xpath("./w:p"):
            paragraph = paragraph_of(p, document)
            if paragraph.text:
                clean_formatting(paragraph, document, font, Kind.NOTE)
    rows = table.rows
    if len(rows) > 1:
        first = [cell.text.strip() for cell in rows[0].cells]
        other = [cell.text.strip() for cell in rows[1].cells]
        if all(first) and not any(v[:1].isdigit() for v in first) and any(v[:1].isdigit() for v in other):
            row_props = rows[0]._tr.get_or_add_trPr()
            if row_props.find(qn("w:tblHeader")) is None:
                row_props.append(word_element("tblHeader", val="true"))
            for cell in rows[0]._tr.xpath("./w:tc"):
                cell_border = word_element("tcBorders")
                cell_border.append(word_element("bottom", val="single", sz=round(RULES["table_border_pt"]*8),
                                                color=RULES["text_color"]))
                cell.get_or_add_tcPr().insert_element_before(cell_border, "w:shd", "w:noWrap", "w:tcMar")


def table_labels(document, blocks, font):
    ordered = list(blocks)
    expected = {}
    for block in blocks:
        if block.kind != Kind.TABLE:
            continue
        table_at = ordered.index(block)
        caption = next((ordered[i] for i in (table_at - 1, table_at + 1) if 0 <= i < len(ordered)
                        and ordered[i].kind == Kind.CAPTION and comparable(ordered[i].text).startswith("tabela ")), None)
        if caption is None:
            continue
        parts = re.search(r"\s+(Fonte\s*:.*)$", caption.text, re.I | re.S)
        if parts:
            original = paragraph_of(caption.node, document)
            copy = deepcopy(caption.node)
            new = paragraph_of(copy, document)
            # Do not alter captions with inline semantic structures beyond styled text.
            if not caption.node.xpath(".//w:hyperlink | .//w:footnoteReference | .//w:drawing | .//w:fldChar"):
                replace_span(original, parts.start(), len(original.text), "")
                replace_span(new, 0, parts.start(1), "")
                clean_formatting(new, document, font, Kind.SOURCE)
                source = Block(copy, Kind.SOURCE, parts[1])
                ordered.insert(ordered.index(block)+1, source)
                expected[caption.source_index] = (original, new)
        ordered.remove(caption)
        ordered.insert(ordered.index(block), caption)
        paragraph_of(caption.node, document).paragraph_format.keep_with_next = True
    return ordered, expected


def reference_parts(text):
    author = re.match(r"^([A-ZÀ-Ü][\wÀ-ÿ'-]+),\s*([^.;]{1,80}?)\s*(?:\.\s+|\s+[-–—]\s+)", text)
    if not author:
        return None
    end = re.search(r"\.\s+|(?=\s*[,;]\s*(?:19|20)\d{2})", text[author.end():])
    if not end:
        return None
    container = re.search(r"\bIn:\s+([^,.]+)(?=[,.]|$)", text, re.I)
    return author, container.span(1) if container else (author.end(), author.end()+end.start())


def italicize(paragraph, start, end):
    position = 0
    for run in list(paragraph.runs):
        value = run.text
        a, b = max(start - position, 0), min(end - position, len(value))
        position += len(value)
        if a >= b or run._r.xpath("./*[not(self::w:t or self::w:rPr)]"):
            continue
        for part, italic in ((value[:a], False), (value[a:b], True), (value[b:], False)):
            if not part:
                continue
            copied = Run(deepcopy(run._r), paragraph)
            copied.text = part
            if italic:
                copied.italic = True
            run._r.addprevious(copied._r)
        run._r.getparent().remove(run._r)


def cover_paragraph(paragraph, block, font, document):
    clean_formatting(paragraph, document, font, block.region or Kind.COVER)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt = paragraph.paragraph_format
    fmt.space_after = Pt(8)
    fmt.keep_with_next = True
    if block.label == "title":
        fmt.space_before = Pt(RULES["cover_title_space_pt"])
        for run in paragraph.runs:
            run.bold = True
    elif block.label in {"city", "place"}:
        fmt.space_before = Pt(RULES["cover_city_space_pt"])


def position_cover(document, blocks):
    if not blocks:
        return
    city = next((b for b in blocks if b.label in {"place", "city"}),None)
    title = next((b for b in blocks if b.label == "title"),None)
    if city is None:
        return
    margins = PROFILE["margins_cm"]
    width = PROFILE["paper_cm"][0] - margins["left"] - margins["right"]
    usable = Cm(PROFILE["paper_cm"][1] - margins["top"] - margins["bottom"]).pt
    font = PROFILE["body_pt"]
    occupied = sum(estimated_lines(line,width,font) for b in blocks
                   for line in paragraph_of(b.node,document).text.splitlines()) * (font * 1.30) + len(blocks)*8
    room = max(0, usable - occupied - RULES["cover_bottom_safety_pt"])
    title_gap = min(RULES["cover_title_space_pt"], room * .34) if title else 0
    if title:
        paragraph_of(title.node,document).paragraph_format.space_before = Pt(title_gap)
    paragraph_of(city.node,document).paragraph_format.space_before = Pt(max(0, room-title_gap))


def make_front(document, metadata, kind, font, skip=()):
    keys = (["institution", "course", "authors", "title", "subtitle", "city", "year"] if kind == Kind.COVER
            else ["authors", "title", "subtitle", "nature", "discipline", "professor", "institution", "course", "city", "year"])
    result = []
    for key in keys:
        value = getattr(metadata, key)
        if not value or key in skip:
            continue
        text = {"discipline":"Disciplina: ", "professor":"Professor: "}.get(key, "") + value
        paragraph = document.add_paragraph(text)
        block = Block(paragraph._p, kind, text, label=key, region=kind)
        cover_paragraph(paragraph, block, font, document)
        result.append(block)
    return result


def prose(value):
    return clean(value)


def semantic_payload(node):
    # Layout and DOCX presentation are intentionally excluded. Keep field instructions,
    # links, drawings, note references and bookmarks in the verification projection.
    return tuple(signature(child) for child in node.xpath(
        ".//w:drawing | .//w:pict | .//w:footnoteReference | .//w:endnoteReference | "
        ".//w:instrText | .//w:fldSimple | .//w:bookmarkStart | .//w:bookmarkEnd")) + tuple(
        (child.get(qn("r:id")), attribute(child, "anchor")) for child in node.xpath(".//w:hyperlink"))


def snapshot(node, document):
    if node.tag == qn("w:p"):
        p = paragraph_of(node, document)
        return ("p", prose(p.text), semantic_payload(node))
    if node.tag == qn("w:tbl"):
        return ("tbl", tuple(tuple((attribute(cell.xpath("./w:tcPr/w:gridSpan")[0], "val")
                                    if cell.xpath("./w:tcPr/w:gridSpan") else None,
                                    tuple(attribute(v,"val") or "continue" for v in cell.xpath("./w:tcPr/w:vMerge")),
                                    tuple(snapshot(c, document) for c in cell if c.tag in {qn("w:p"), qn("w:tbl")}))
                                   for cell in row.xpath("./w:tc")) for row in node.xpath("./w:tr")), semantic_payload(node))
    return ("xml", signature(node))


def normalize(original: Path, directory: Path, options, report, progress, classifier=None):
    progress("classifying")
    try:
        document = Document(original)
    except (ValueError, KeyError, TypeError) as exc:
        raise DocumentError("Não foi possível interpretar a estrutura do documento.") from exc
    manuscript = extract(document, classifier)
    metadata = resolve_metadata(manuscript.metadata_context(), options)
    if any(b.kind == Kind.UNKNOWN and "Alterações controladas" in b.reason for b in manuscript.blocks):
        report.pending.append("Há alterações controladas preservadas no DOCX. Revise a apresentação desses trechos.")
    if manuscript.toc_unresolved:
        report.pending.append("Há conteúdo não reconhecido na região do sumário original. Trechos ambíguos foram preservados.")
    counts = Counter(b.kind for b in manuscript.blocks)
    report.elements = dict(counts)
    report.classifications = [{"paragraph":b.source_index+1,"kind":b.kind,"confidence":"média","reason":b.reason}
                              for b in manuscript.blocks if b.reason]
    snapshots = {b.source_index: snapshot(b.node, document) for b in manuscript.blocks}
    progress("formatting")
    terminal = remove_section_breaks(document, report)
    full = options.layout == "completo"
    counters = [0]*9
    expected = {}
    headings = []
    front_ids = {id(b.node) for b in manuscript.cover + manuscript.title_page}
    front_sections = {kind:[] for kind in (Kind.ABSTRACT_PT, Kind.ABSTRACT_EN, Kind.FRONT)}
    toc_exists = bool(counts[Kind.TOC] or counts[Kind.TOC_ENTRY])
    toc_label = None
    content = []
    report.changes.append("Papel A4, margens e formatação acadêmica aplicados.")
    for block in manuscript.blocks:
        p = paragraph_of(block.node, document) if block.node.tag == qn("w:p") else None
        if p is not None:
            strip_layout_breaks(block.node)
        if block.kind in {Kind.EMPTY, Kind.TOC_ENTRY}:
            continue
        if id(block.node) in front_ids:
            if block.label == "place" and re.fullmatch(r".{1,120}", clean(block.text)):
                year = YEAR.search(p.text)
                if year:
                    city = (p.text[:year.start()] + p.text[year.end():]).strip(" /–—-,")
                    if city:
                        replace_span(p, 0, len(p.text), city)
                        p.add_run().add_break()
                        p.add_run(year[0])
                        expected[block.source_index] = f"{clean(city)} {year[0]}"
            cover_paragraph(p, block, options.font, document)
            continue
        if block.kind == Kind.TOC:
            if toc_label is None:
                toc_label = block
            continue
        if block.kind == Kind.TABLE:
            format_table(Table(block.node, document._body), options.font, document)
        elif p is not None and block.kind not in {Kind.IMAGE, Kind.UNKNOWN}:
            if block.kind in SECTION_KINDS:
                level, display = set_style_for_heading(p, block, counters)
                clean_formatting(p, document, options.font, block.kind, level)
                p.paragraph_format.page_break_before = full and level == 1
                expected[block.source_index] = display
                headings.append((block.node, display, level))
            else:
                clean_formatting(p, document, options.font, block.kind)
                if block.kind in FRONT_HEADINGS | BACK_HEADINGS:
                    display = "REFERÊNCIAS" if block.kind == Kind.REFERENCES else clean(block.text).upper()
                    replace_span(p, 0, len(p.text), display)
                    for run in p.runs:
                        run.bold = True
                    expected[block.source_index] = display
                    p.paragraph_format.page_break_before = True
                    if block.kind in {Kind.REFERENCES, Kind.APPENDIX, Kind.ANNEX}:
                        p._p.pPr.find(qn("w:outlineLvl")).set(qn("w:val"), "0")
                        headings.append((block.node, display, 1))
                elif block.kind in {Kind.QUOTE, Kind.TESTIMONY}:
                    value = p.text
                    start = len(value)-len(value.lstrip())
                    last = len(value.rstrip())-1
                    close = QUOTES.get(value[start:start+1])
                    closing = value.rfind(close) if close else -1
                    if closing > start and (closing == last or value[closing+1:].lstrip().startswith(("(", ".", ","))):
                        replace_span(p, closing, closing+1, "")
                        replace_span(p, start, start+1, "")
                        expected[block.source_index] = prose(value[:start]+value[start+1:closing]+value[closing+1:])
                    if block.kind == Kind.QUOTE and not re.search(r"\b(?:p\.|pp\.|cap\.|§)\s*\d+", p.text, re.I):
                        report.pending.append(f"Citação direta no bloco {block.source_index+1}. Confirme a localização na fonte, se aplicável.")
                elif block.kind == Kind.SHORT_QUOTE and not re.search(r"\bp\.\s*\d+", p.text, re.I):
                    report.pending.append(f"Citação direta no bloco {block.source_index+1}. Confirme a extensão e a localização.")
                elif block.kind == Kind.REFERENCE:
                    parsed = reference_parts(p.text)
                    if parsed:
                        author, title = parsed
                        replace_span(p, 0, len(author[1]), author[1].upper())
                        italicize(p, *title)
                        expected[block.source_index] = prose(author[1].upper() + block.text[len(author[1]):])
                    if not parsed or not YEAR.search(p.text) or not re.search(r"\w[ ]*:[ ]*\S[^.]*,\s*(?:19|20)\d{2}", p.text):
                        report.pending.append(f"Referência no bloco {block.source_index+1}. Confira autoria, título e dados de publicação.")
        if block.region in front_sections:
            front_sections[block.region].append(block)
        else:
            content.append(block)
    if manuscript.citation_system == "autor-data":
        refs = [i for i,b in enumerate(content) if b.kind == Kind.REFERENCE]
        if refs and all(reference_parts(content[i].text) for i in refs):
            sorted_refs = sorted((content[i] for i in refs), key=lambda b:comparable(b.text))
            for i, block in zip(refs, sorted_refs, strict=True):
                content[i] = block
            report.changes.append("Referências ordenadas alfabeticamente pelo sistema autor-data identificado.")
        elif refs:
            report.pending.append("A ordenação das referências foi preservada porque há entradas de autoria ambígua.")
    content, split_captions = table_labels(document, content, options.font)
    if counts[Kind.TABLE]:
        report.changes.append("Tabelas ajustadas à área útil e formatadas com bordas horizontais externas.")
    rank = {"institution":0,"course":1,"authors":2,"title":3,"subtitle":4,"nature":5,"discipline":6,"professor":7,"place":9,"city":9,"year":10}
    cover = sorted([b for b in manuscript.cover if b.kind != Kind.EMPTY], key=lambda b:rank.get(b.label,8))
    title_page = [b for b in manuscript.title_page if b.kind != Kind.EMPTY]
    if cover:
        supplied = {"authors","title","city","year"} - {b.label for b in cover}
        if any(b.label == "place" for b in cover):
            supplied -= {"city","year"}
        if supplied:
            cover.extend(make_front(document, metadata, Kind.COVER, options.font,
                                    set(type(metadata).model_fields) - supplied))
            cover.sort(key=lambda b:rank.get(b.label,8))
        report.changes.append("Capa existente normalizada a partir dos próprios dados do DOCX.")
    elif options.cover:
        cover = make_front(document, metadata, Kind.COVER, options.font)
        report.changes.append("Capa gerada com os dados aprovados para este documento.")
    if title_page:
        supplied = {"authors","title","city","year"} - {b.label for b in title_page}
        if any(b.label == "place" for b in title_page):
            supplied -= {"city","year"}
        if supplied:
            title_page.extend(make_front(document, metadata, Kind.TITLE_PAGE, options.font,
                                        set(type(metadata).model_fields) - supplied))
        report.changes.append("Folha de rosto existente identificada e normalizada.")
    elif options.title_page:
        moved = [b for b in cover if b.label in {"discipline","professor","nature"}]
        cover = [b for b in cover if b not in moved]
        title_page = make_front(document, metadata, Kind.TITLE_PAGE, options.font, {b.label for b in moved})
        insert = next((i for i,b in enumerate(title_page) if b.label in {"institution","course","city","year"}),len(title_page))
        title_page[insert:insert] = moved
        report.changes.append("Folha de rosto gerada com os dados aprovados para este documento.")
    post_nodes = {b.node for b in content if b.kind in BACK_HEADINGS}
    regular_headings = [item for item in headings if item[0] not in post_nodes]
    first_text = regular_headings[0][0] if regular_headings else None
    toc_blocks = []
    if (options.toc or toc_exists) and first_text is not None:
        if toc_label is None:
            p = document.add_paragraph("SUMÁRIO")
            toc_label = Block(p._p, Kind.TOC, p.text)
        else:
            p = paragraph_of(toc_label.node, document)
            replace_span(p, 0, len(p.text), "SUMÁRIO")
            expected[toc_label.source_index] = "SUMÁRIO"
        clean_formatting(p, document, options.font, Kind.TOC)
        p.paragraph_format.page_break_before = True
        toc_paragraph = document.add_paragraph()
        field(toc_paragraph, r'TOC \o "1-9" \h \u')
        toc_blocks = [toc_label, Block(toc_paragraph._p, Kind.TOC_ENTRY)]
        report.changes.append("Campo nativo de sumário inserido para substituir a paginação antiga.")
    elif toc_exists or options.toc:
        report.pending.append("O sumário exige um início textual identificável. Linhas do índice original foram mantidas.")
        toc_blocks = [b for b in manuscript.blocks if b.kind in {Kind.TOC, Kind.TOC_ENTRY}]
    other_pre, lists = [], []
    group = other_pre
    for block in front_sections[Kind.FRONT]:
        if block.kind == Kind.FRONT:
            group = lists if comparable(block.text).startswith("lista ") else other_pre
        group.append(block)
    pre = other_pre + front_sections[Kind.ABSTRACT_PT] + front_sections[Kind.ABSTRACT_EN] + lists
    if cover:
        position_cover(document, cover)
        paragraph_of(cover[-1].node, document).paragraph_format.keep_with_next = False
    if title_page:
        paragraph_of(title_page[0].node, document).paragraph_format.page_break_before = True
        paragraph_of(title_page[-1].node, document).paragraph_format.keep_with_next = False
    order = cover + title_page + pre + toc_blocks + content
    if not order:
        raise DocumentError("O documento não possui blocos acadêmicos processáveis.")
    first_node = order[0].node
    if first_node.tag == qn("w:p"):
        paragraph_of(first_node, document).paragraph_format.page_break_before = False
    for child in list(document._element.body):
        if child is not terminal:
            document._element.body.remove(child)
    for block in order:
        terminal.addprevious(block.node)
    after_cover = order[len(cover)].node if cover and len(order) > len(cover) else None
    if after_cover is not None and after_cover.tag == qn("w:p") and first_text is not None:
        paragraph_of(after_cover, document).paragraph_format.page_break_before = False
    page_number(document, first_text, after_cover, terminal, options.font, report)
    if first_text is None and after_cover is not None and after_cover.tag == qn("w:p"):
        paragraph_of(after_cover, document).paragraph_format.page_break_before = True
    if toc_blocks and first_text is not None:
        settings = document.settings._element
        update = settings.find(qn("w:updateFields"))
        if update is None:
            settings.append(word_element("updateFields", val="true"))
        else:
            update.set(qn("w:val"), "true")
    index_map = {b.source_index: document._element.body.index(b.node) for b in order if b.source_index >= 0}
    split_map = {key: tuple(document._element.body.index(p._p) for p in paragraphs) for key, paragraphs in split_captions.items()}
    staged = directory / "staged.docx"
    output = directory / "normalizado.docx"
    document.save(staged)
    try:
        merge_package(original, staged, output, note_font=options.font)
        progress("verifying")
        verified = Document(output)
        nodes = list(verified._element.body)
        allowed = {b.source_index for b in manuscript.blocks if b.kind == Kind.EMPTY or
                   b.kind in {Kind.TOC, Kind.TOC_ENTRY} and b.source_index not in index_map and bool(toc_blocks)}
        passed = set(index_map) | allowed == set(snapshots)
        for source_index, index in index_map.items():
            prior = snapshots[source_index]
            actual = snapshot(nodes[index], verified)
            if source_index in split_map:
                merged = " ".join(paragraph_of(nodes[i], verified).text.strip() for i in split_map[source_index])
                actual = ("p", prose(merged), actual[2])
            want = ("p", expected[source_index], prior[2]) if source_index in expected else prior
            passed = passed and actual == want
        with ZipFile(original) as source, ZipFile(output) as result:
            protected_parts = set(source.namelist()) - {"word/document.xml","word/settings.xml","word/styles.xml","word/_rels/document.xml.rels","[Content_Types].xml"}
            for name in protected_parts:
                before, after = source.read(name), result.read(name)
                if before == after:
                    continue
                if name not in {"word/footnotes.xml", "word/endnotes.xml"}:
                    passed = False
                    continue
                a,b = xml(before),xml(after)
                inherited = semantic_runs(a)
                emitted = semantic_runs(b)
                passed = passed and signature(a) == signature(b) and len(inherited) == len(emitted) and all(
                    x <= y for x,y in zip(inherited,emitted))
        report.integrity = {"passed":passed,"original_blocks":len(snapshots),
                            "images":len(verified._element.body.xpath(".//w:drawing | .//w:pict")),
                            "tables":counts[Kind.TABLE],
                            "footnote_references":len(verified._element.body.xpath(".//w:footnoteReference")),
                            "hyperlinks":len(verified._element.body.xpath(".//w:hyperlink"))}
        if not passed:
            raise DocumentError("A validação detectou alteração não autorizada no conteúdo original.")
        report.pagination = {"cover":bool(cover),"toc":bool(toc_blocks and first_text is not None),
                             "cover_lines":[clean(paragraph_of(b.node, document).text) for b in cover if b.node.tag == qn("w:p")],
                             "font":options.font,
                             "textual_start":regular_headings[0][1] if regular_headings else None,
                             "entries":[{"title":display,"level":level} for _,display,level in headings if first_text is not None]}
    finally:
        staged.unlink(missing_ok=True)
    return output
