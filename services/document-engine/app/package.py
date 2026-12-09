import os
import posixpath
import stat
from pathlib import Path
from urllib.parse import unquote, urlsplit
from zipfile import BadZipFile, ZipFile

from lxml import etree

MAX_UPLOAD = int(os.getenv("MAX_UPLOAD_BYTES", 10 * 1024 * 1024))
MAX_EXPANDED = 80 * 1024 * 1024
WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
DOC_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"


class DocumentError(ValueError):
    pass


def xml(data):
    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
    root = etree.fromstring(data, parser)
    if root.getroottree().docinfo.doctype:
        raise DocumentError("O documento contém uma declaração XML não permitida.")
    return root


def safe_name(name):
    return (
        bool(name)
        and not name.startswith("/")
        and "\\" not in name
        and ":" not in name
        and ".." not in name.split("/")
        and not any(ord(character) < 32 for character in name)
    )


def validate_docx(path: Path):
    if not 0 < path.stat().st_size <= MAX_UPLOAD:
        raise DocumentError("Arquivo vazio ou acima do limite de upload.")
    try:
        with ZipFile(path) as archive:
            entries = archive.infolist()
            if len(entries) > 2500 or sum(entry.file_size for entry in entries) > MAX_EXPANDED:
                raise DocumentError("O pacote excede os limites de descompactação.")
            names = {entry.filename for entry in entries}
            if len(names) != len(entries):
                raise DocumentError("O pacote contém nomes de partes duplicados.")
            for entry in entries:
                name = entry.filename.lower()
                if not safe_name(unquote(entry.filename)) or stat.S_ISLNK(entry.external_attr >> 16):
                    raise DocumentError("O pacote contém um caminho inválido.")
                if entry.flag_bits & 1 or entry.file_size > max(512_000, entry.compress_size * 300):
                    raise DocumentError("O pacote contém uma parte criptografada ou excessivamente compactada.")
                if any(item in name for item in ("vbaproject", "vbadata", "/activex/", "/embeddings/")):
                    raise DocumentError("Macros, controles ativos e objetos incorporados são bloqueados.")
            content_types = xml(archive.read("[Content_Types].xml"))
            if any("macroenabled" in value.lower() for node in content_types for value in node.attrib.values()):
                raise DocumentError("Documentos com macros são bloqueados.")
            if not any(
                node.get("PartName") == "/word/document.xml" and node.get("ContentType") == DOC_TYPE
                for node in content_types
            ):
                raise DocumentError("O pacote não é um documento DOCX padrão.")
            root = xml(archive.read("word/document.xml"))
            if root.tag != f"{{{WORD}}}document" or root.find(f"{{{WORD}}}body") is None:
                raise DocumentError("Estrutura principal do DOCX inválida.")
            for name in names:
                if not name.endswith((".xml", ".rels")):
                    continue
                root = xml(archive.read(name))
                if name.endswith(".rels"):
                    for rel in root:
                        target = rel.get("Target", "")
                        kind = rel.get("Type", "").rsplit("/", 1)[-1]
                        mode = rel.get("TargetMode", "Internal")
                        if kind in {"aFChunk", "oleObject", "package", "attachedTemplate"}:
                            raise DocumentError("O documento contém uma ligação ou objeto ativo bloqueado.")
                        if mode == "External":
                            if kind != "hyperlink" or urlsplit(target).scheme.lower() not in {"http", "https", "mailto"}:
                                raise DocumentError("O documento contém uma referência externa bloqueada.")
                        else:
                            directory = posixpath.dirname(posixpath.dirname(name))
                            resolved = posixpath.normpath(posixpath.join(directory, unquote(target).lstrip("/"))
                                                         if not target.startswith("/") else unquote(target[1:]))
                            if not safe_name(resolved):
                                raise DocumentError("O documento contém uma relação interna inválida.")
                if root.xpath("//*[local-name()='altChunk' or local-name()='object' or local-name()='control']"):
                    raise DocumentError("O documento contém um objeto ativo bloqueado.")
                validate_fields(root)
            if archive.testzip() is not None:
                raise DocumentError("O pacote DOCX está corrompido.")
    except (BadZipFile, KeyError, etree.XMLSyntaxError, OSError, RuntimeError, ValueError) as exc:
        if isinstance(exc, DocumentError):
            raise
        raise DocumentError("Arquivo DOCX inválido ou corrompido.") from exc


SAFE_FIELDS = {
    "PAGE", "NUMPAGES", "SECTION", "SECTIONPAGES", "TOC", "TC", "INDEX", "XE",
    "REF", "PAGEREF", "NOTEREF", "STYLEREF", "SEQ", "DATE", "TIME", "CREATEDATE",
    "SAVEDATE", "PRINTDATE", "AUTHOR", "TITLE", "SUBJECT", "KEYWORDS", "COMMENTS",
    "CITATION", "BIBLIOGRAPHY", "HYPERLINK", "DOCVARIABLE", "DOCPROPERTY",
}


def validate_fields(root):
    def check(code):
        tokens = code.strip().split()
        if tokens and tokens[0].upper() not in SAFE_FIELDS:
            raise DocumentError("O documento contém um campo não permitido para conversão.")
        if len(tokens) > 1 and tokens[0].upper() == "HYPERLINK":
            target = tokens[1].strip('"')
            if not target.startswith(("#", "\\l")) and urlsplit(target).scheme.lower() not in {"http", "https", "mailto"}:
                raise DocumentError("O documento contém um campo de hiperlink externo bloqueado.")

    # Field instructions may be split across runs or nested inside other fields.
    stack = []
    for node in root.iter():
        kind = etree.QName(node).localname if isinstance(node.tag, str) else ""
        if kind == "fldSimple":
            check(node.get(f"{{{WORD}}}instr", ""))
        elif kind == "fldChar":
            marker = node.get(f"{{{WORD}}}fldCharType")
            if marker == "begin":
                stack.append([])
            elif marker == "separate" and stack:
                check("".join(stack[-1]))
                stack[-1] = []
            elif marker == "end" and stack:
                check("".join(stack.pop()))
        elif kind == "instrText":
            if stack:
                stack[-1].append(node.text or "")
            else:
                check(node.text or "")
    for parts in stack:
        check("".join(parts))
