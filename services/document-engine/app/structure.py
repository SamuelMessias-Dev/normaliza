"""Semantic model of the input. Blocks refer to the source OOXML in document order."""
import re
from dataclasses import dataclass, field
from enum import StrEnum

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from pydantic import BaseModel, ConfigDict

from .classifier import PRE, REFS, POST, TEXT, DeterministicClassifier, normalized
from .package import DocumentError

SECTION = re.compile(r"^(\d{1,3}(?:\.\d{1,3}){0,8})(?:[.)]\s*|\s*[-–—:]\s*|\s+)(\D.*)$", re.S)
OUTLINE = TEXT | {"resultados e discussao", "materiais e metodos", "fundamentacao teorica"}
METADATA = re.compile(r"^(institui[cç][aã]o|curso|disciplina|professor[ae]?|orientador[ae]?|"
                      r"autor(?:a|es)?|t[ií]tulo|subt[ií]tulo|cidade|ano|natureza)\s*:\s*(.+)$", re.I)
PERSON = re.compile(r"^[^\W\d_]+(?:[ '-][^\W\d_]+){1,7}$", re.UNICODE)
YEAR = re.compile(r"\b(?:19|20)\d{2}\b")
TOC_LINE = re.compile(r"^.+?(?:\s*[.·…]{2,}\s*|\t+)\d+\s*$")
AUTHOR_DATE = re.compile(r"(?:\([^\n)]*\b(?:19|20)\d{2}\b[^\n)]*\)|\b[A-ZÀ-Ü][\wÀ-ÿ]+\s+\((?:19|20)\d{2})")
NUMERIC = re.compile(r"\[\d+(?:\s*[,;–-]\s*\d+)*\]")


class Kind(StrEnum):
    COVER = "capa"
    TITLE_PAGE = "folha de rosto"
    ABSTRACT_PT = "resumo"
    ABSTRACT_EN = "abstract"
    KEYWORDS = "palavras-chave"
    FRONT = "pré-textual"
    TOC = "sumário"
    TOC_ENTRY = "entrada de sumário"
    HEADING = "seção"
    SUBHEADING = "subseção"
    BODY = "corpo"
    LIST = "lista"
    QUOTE = "citação longa"
    SHORT_QUOTE = "citação curta"
    INDIRECT = "citação indireta"
    TESTIMONY = "depoimento"
    TABLE = "tabela"
    IMAGE = "imagem"
    CAPTION = "legenda"
    SOURCE = "fonte"
    REFERENCES = "referências"
    REFERENCE = "referência"
    APPENDIX = "apêndice"
    ANNEX = "anexo"
    POST = "pós-textual"
    NOTE = "nota de rodapé"
    EMPTY = "vazio"
    UNKNOWN = "desconhecido"


class AcademicMetadata(BaseModel):
    model_config = ConfigDict(frozen=True)
    institution: str = ""
    course: str = ""
    authors: str = ""
    title: str = ""
    subtitle: str = ""
    discipline: str = ""
    professor: str = ""
    city: str = ""
    year: str = ""
    nature: str = ""


@dataclass
class Block:
    node: object
    kind: Kind
    text: str = ""
    level: int = 0
    label: str = ""
    reason: str = ""
    source_index: int = -1
    region: Kind | None = None


@dataclass(frozen=True)
class MetadataContext:
    metadata: AcademicMetadata
    has_cover: bool = False
    has_title_page: bool = False
    ambiguous_front: bool = False


@dataclass
class Manuscript:
    blocks: list[Block]
    cover: list[Block] = field(default_factory=list)
    title_page: list[Block] = field(default_factory=list)
    metadata: AcademicMetadata = field(default_factory=AcademicMetadata)
    ambiguous_front: bool = False
    citation_system: str = "desconhecido"
    toc_unresolved: bool = False

    def metadata_context(self):
        return MetadataContext(self.metadata, bool(self.cover), bool(self.title_page), self.ambiguous_front)


def clean(value):
    return " ".join(value.split())


def comparable(value):
    return re.sub(r"[^\w]+", " ", normalized(clean(value))).strip()


def outline(paragraph):
    direct = paragraph._p.xpath("./w:pPr/w:outlineLvl/@w:val")
    style = paragraph.style
    visited = set()
    while not direct and style is not None and style.style_id not in visited:
        visited.add(style.style_id)
        direct = style._element.xpath("./w:pPr/w:outlineLvl/@w:val")
        if not direct:
            match = re.fullmatch(r"(?:heading|titulo|normaliza secao)\s*([1-9])", normalized(style.name))
            if match:
                return int(match[1])
        style = style.base_style
    return int(direct[0]) + 1 if direct and direct[0].isdigit() and int(direct[0]) < 9 else 0


def toc_field(node):
    return any(item.strip().upper().split()[:1] == ["TOC"] for item in
               node.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr"))


def clear_toc_entry(paragraph):
    lines = [line.strip() for line in paragraph.text.splitlines() if line.strip()]
    return bool(lines and all(TOC_LINE.fullmatch(line) for line in lines)) or toc_field(paragraph._p)


def extract_cover(blocks):
    values = {}
    candidates = []
    names = {"instituicao": "institution", "curso": "course", "disciplina": "discipline",
             "titulo": "title", "subtitulo": "subtitle", "cidade": "city", "ano": "year",
             "natureza": "nature"}
    for block in blocks:
        text = clean(block.text)
        key = normalized(text)
        if not text or key in {"capa", "folha de rosto"}:
            continue
        explicit = METADATA.fullmatch(text)
        if explicit:
            label = normalized(explicit[1])
            target = names.get(label) or ("authors" if label.startswith("autor") else "professor")
            values.setdefault(target, explicit[2])
            block.label = target
        elif re.match(r"^(universidade|faculdade|instituto|centro universitario|escola superior)\b", key):
            values.setdefault("institution", text)
            block.label = "institution"
        elif re.match(r"^curso\s+(?:de|em)\s+", key):
            values.setdefault("course", re.sub(r"^curso\s+(?:de|em)\s+", "", text, flags=re.I))
            block.label = "course"
        elif key.startswith(("trabalho apresentado", "dissertacao apresentada", "tese apresentada", "monografia apresentada")):
            values.setdefault("nature", text)
            block.label = "nature"
        elif (year := YEAR.search(text)) and len(text) <= 68:
            city = (text[:year.start()] + text[year.end():]).strip(" /–—-,")
            if not city or (not any(char.isdigit() for char in city) and len(city.split()) <= 8):
                values.setdefault("year", year[0])
                if city:
                    values.setdefault("city", city)
                block.label = "place" if city else "year"
            else:
                candidates.append(block)
        else:
            candidates.append(block)
    if values.get("year") and "city" not in values:
        year_at = next((i for i,b in enumerate(blocks) if b.label == "year"), -1)
        if year_at > 0:
            previous = next((b for b in reversed(blocks[:year_at]) if b.text.strip()), None)
            if previous in candidates and PERSON.fullmatch(clean(previous.text)) and len(clean(previous.text).split()) <= 5:
                values["city"] = clean(previous.text)
                previous.label = "city"
                candidates.remove(previous)
    declared_people = [b for b in candidates if PERSON.fullmatch(clean(b.text)) and
              2 <= len(clean(b.text).split()) <= 7 and not clean(b.text).isupper()
              and sum(word[:1].isupper() for word in clean(b.text).split()) >= 2
              and all(word[:1].isupper() or normalized(word) in {"da","de","di","do","das","dos","e","van","von","del"}
                      for word in clean(b.text).split())]
    if "authors" not in values and len(declared_people) == 1:
        person = declared_people[0]
        values["authors"] = clean(person.text)
        person.label = "authors"
        candidates.remove(person)
    if "title" not in values and candidates:
        titles = [b for b in candidates if len(clean(b.text)) >= 12 and len(clean(b.text).split()) >= 2]
        if len(titles) == 1:
            values["title"] = clean(titles[0].text)
            titles[0].label = "title"
    if not YEAR.fullmatch(values.get("year", "")):
        values.pop("year", None)
    return AcademicMetadata(**values)


def front_partition(blocks):
    """Partition only the bounded material preceding the first recognized academic heading."""
    groups = [[]]
    for block in blocks:
        if comparable(block.text) == "folha de rosto" and any(b.text.strip() for b in groups[-1]):
            groups.append([])
        elif groups[-1] and block.kind == Kind.EMPTY and any(YEAR.search(b.text) for b in groups[-1][-2:]):
            groups[-1].append(block)
            groups.append([])
            continue
        groups[-1].append(block)
    cover, title_page = [], []
    values = AcademicMetadata()
    for group in groups:
        if not group or any(b.kind in {Kind.TABLE, Kind.IMAGE, Kind.NOTE} or
                            b.kind == Kind.UNKNOWN and b.node.tag != qn("w:p") for b in group):
            continue
        text_blocks = [b for b in group if b.text.strip()]
        if not text_blocks or len(text_blocks) > 20 or any(len(b.text) > 450 for b in text_blocks):
            continue
        data = extract_cover(group)
        explicit_title_page = any(comparable(b.text) == "folha de rosto" for b in group)
        evidence = sum(bool(getattr(data, k)) for k in ("institution","title","authors","year","city"))
        if (explicit_title_page or data.nature or cover and evidence >= 3 and data.authors and data.title
                and comparable(data.title) == comparable(values.title)):
            title_page = group
            for b in group:
                b.region = Kind.TITLE_PAGE
        elif not cover and (any(comparable(b.text) == "capa" for b in group)
                or data.title and data.year and evidence >= 3):
            cover = group
            for b in group:
                b.region = Kind.COVER
        elif not (explicit_title_page or data.nature):
            continue
        values = AcademicMetadata(**{**{k:v for k,v in data.model_dump().items() if v},
                                     **{k:v for k,v in values.model_dump().items() if v}})
    return cover, title_page, values


def estimated_lines(text, width_cm, points):
    """Conservative estimate using the selected profile dimensions in typographic points."""
    limit = width_cm * 72 / 2.54
    rows = 1
    running = 0
    for word in text.split():
        advance = sum(.82 if char in "MW@%" else .30 if char in "ilI.,;:!" else .50
                      for char in word) * points
        spacing = points * .25 if running else 0
        if running and running + spacing + advance > limit:
            rows += 1
            running = advance
        else:
            running += spacing + advance
    return rows


def standalone_quote(text):
    closing = {'“': '”', '"': '"', '«': '»'}.get(text[:1])
    if closing is None or (end := text.rfind(closing)) <= 0:
        return False
    tail = text[end+1:].strip().strip(".")
    return not tail or tail.startswith("(") and tail.endswith(")")


def extract(document, classifier=None):
    classifications = iter((classifier or DeterministicClassifier()).classify(document.paragraphs))
    blocks = []
    region = None
    lead = []
    interview = False
    toc_unresolved = False
    for index, node in enumerate(document._element.body):
        if node.tag == qn("w:sectPr"):
            continue
        if node.tag != qn("w:p"):
            kind = Kind.TABLE if node.tag == qn("w:tbl") else Kind.UNKNOWN
            if toc_field(node):
                kind = Kind.TOC_ENTRY if all(b.kind in {Kind.TOC, Kind.TOC_ENTRY, Kind.EMPTY} for b in blocks[-1:]) else Kind.UNKNOWN
                if kind == Kind.TOC_ENTRY:
                    region = Kind.TOC
            blocks.append(Block(node, kind, source_index=index, region=region))
            if region is None:
                lead.append(blocks[-1])
            continue
        p = Paragraph(node, document._body)
        fallback = next(classifications)
        text = p.text.strip()
        key = normalized(clean(text))
        number = SECTION.fullmatch(key)
        heading_key = number[2].strip() if number else key
        level = outline(p)
        kind = Kind.BODY
        reason = fallback.reason
        if node.xpath(".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo"):
            kind = Kind.UNKNOWN
            reason = "Alterações controladas preservadas para revisão."
        elif not text and node.xpath(".//w:drawing | .//w:pict"):
            kind = Kind.IMAGE
        elif not text and node.xpath(".//w:footnoteReference | .//w:endnoteReference"):
            kind = Kind.NOTE
        elif toc_field(node) or region == Kind.TOC and clear_toc_entry(p):
            kind = Kind.TOC_ENTRY
            region = Kind.TOC
        elif not text:
            kind = Kind.EMPTY if not node.xpath(".//w:drawing | .//w:pict | .//w:object | .//w:hyperlink | .//w:bookmarkStart | .//w:fldChar | .//w:instrText | .//w:sym") else Kind.UNKNOWN
        elif heading_key in REFS:
            kind = region = Kind.REFERENCES
            level = 0
        elif heading_key in PRE:
            kind = {"resumo": Kind.ABSTRACT_PT, "abstract": Kind.ABSTRACT_EN, "sumario": Kind.TOC}.get(heading_key, Kind.FRONT)
            region = kind
            level = 0
        elif heading_key.split()[0] in POST and len(text) < 110:
            kind = {"apendice":Kind.APPENDIX, "anexo":Kind.ANNEX}.get(heading_key, Kind.POST)
            region = kind
            level = 0
        elif region == Kind.REFERENCES:
            kind = Kind.REFERENCE
            level = 0
        elif heading_key in OUTLINE or level or (number and len(text) <= 110 and not text.endswith((".", "!", "?"))
               and not node.xpath("./w:pPr/w:numPr") and (region not in {Kind.ABSTRACT_PT, Kind.ABSTRACT_EN})):
            level = level or (number[1].count(".") + 1 if number else 1)
            region = Kind.BODY
            kind = Kind.HEADING if level == 1 else Kind.SUBHEADING
        elif region == Kind.TOC:
            kind = Kind.UNKNOWN
            toc_unresolved = True
        elif key.startswith(("palavras-chave:", "keywords:", "key words:")):
            kind = Kind.KEYWORDS
        elif re.match(r"^fonte\s*:", key):
            kind = Kind.SOURCE
        elif fallback.kind == "legenda":
            kind = Kind.CAPTION
        elif node.xpath("./w:pPr/w:numPr") or "list" in normalized(p.style.name) or text.startswith(("• ", "▪ ")):
            kind = Kind.LIST
        elif interview and text[:1] in {'“', '"', '«'}:
            kind = Kind.TESTIMONY
        elif fallback.kind == "citação longa":
            kind = Kind.QUOTE
        elif standalone_quote(text) and AUTHOR_DATE.search(text):
            from .engine import PROFILE
            width = PROFILE["paper_cm"][0] - PROFILE["margins_cm"]["left"] - PROFILE["margins_cm"]["right"]
            kind = Kind.QUOTE if estimated_lines(text, width, PROFILE["body_pt"]) >= PROFILE["institutional"]["long_quote_min_lines"] else Kind.SHORT_QUOTE
        elif any(mark in text for mark in ('“', '"', '«')):
            kind = Kind.UNKNOWN if text[:1] in {'“', '"', '«'} and not AUTHOR_DATE.search(text) else Kind.SHORT_QUOTE
        elif AUTHOR_DATE.search(text):
            kind = Kind.INDIRECT
        elif fallback.kind == "desconhecido" and region is None:
            kind = Kind.UNKNOWN if text[:1] in {'“', '"', '«'} or len(text) <= 24 else Kind.BODY
        block = Block(node, kind, text, level, reason=reason, source_index=index, region=region)
        blocks.append(block)
        if region is None:
            lead.append(block)
        interview = bool(re.search(r"\b(?:entrevista|depoimento|participante|entrevistad[oa])\b", key)
                         and text.endswith(":")) or interview and not text
    cover, title_page, data = front_partition(lead)
    body_text = "\n".join(b.text for b in blocks if b.region == Kind.BODY and b.kind != Kind.REFERENCE)
    system = "numérico" if NUMERIC.search(body_text) else "autor-data" if AUTHOR_DATE.search(body_text) else "desconhecido"
    ambiguous = not cover and any(b.kind == Kind.EMPTY and b.node.xpath(".//w:br[@w:type='page']") for b in lead) and any(b.text.strip() for b in lead)
    return Manuscript(blocks, cover, title_page, data, ambiguous, system, toc_unresolved)


def resolve_metadata(source: MetadataContext, options):
    original = source.metadata.model_dump()
    supplied = {key: getattr(options, key) for key in original}
    conflicts = [key for key, value in supplied.items() if value and original[key]
                 and comparable(value) != comparable(original[key])
                 and not (key == "city" and comparable(value) == comparable(re.sub(r"\s*[-–]\s*[A-Z]{2}$", "", original[key])))]
    if conflicts:
        labels = {"institution":"instituição", "course":"curso", "authors":"autoria", "title":"título",
                  "subtitle":"subtítulo", "discipline":"disciplina", "professor":"professor",
                  "city":"cidade", "year":"ano", "nature":"natureza"}
        raise DocumentError("Os dados informados divergem dos dados identificados neste DOCX. Revise " +
                            ", ".join(labels[k] for k in conflicts) + ".")
    combined = AcademicMetadata(**{key: original[key] or value for key, value in supplied.items()})
    needs_front = options.cover or options.title_page or source.has_cover or source.has_title_page
    if needs_front and not all((combined.authors, combined.title, combined.city, combined.year)):
        raise DocumentError("Confirme autoria, título, cidade e ano para gerar capa ou folha de rosto.")
    if options.cover and source.ambiguous_front:
        raise DocumentError("A região pré-textual é ambígua. Confirme a identificação da capa no DOCX antes de gerar outra.")
    return combined
