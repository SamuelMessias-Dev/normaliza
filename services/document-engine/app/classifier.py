import re
import unicodedata
from dataclasses import dataclass
from typing import Protocol

from docx.text.paragraph import Paragraph

PRE = {"resumo", "abstract", "agradecimentos", "dedicatoria", "epigrafe", "lista de figuras",
       "lista de tabelas", "lista de abreviaturas", "lista de siglas", "lista de simbolos", "sumario"}
TEXT = {"introducao", "apresentacao", "desenvolvimento", "metodologia", "resultados",
        "discussao", "conclusao", "consideracoes finais", "referencial teorico"}
REFS = {"referencias", "referencias bibliograficas", "bibliografia"}
POST = {"apendice", "anexo", "glossario", "indice"}


def normalized(text: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", text.casefold())
                   if not unicodedata.combining(c)).strip()


@dataclass(frozen=True)
class Classification:
    kind: str
    confidence: str
    reason: str
    level: int = 0


class Classifier(Protocol):
    def classify(self, paragraphs: list[Paragraph]) -> list[Classification]: ...


class DeterministicClassifier:
    def classify(self, paragraphs):
        region = ""
        results = []
        for paragraph in paragraphs:
            text = paragraph.text.strip()
            key = normalized(text)
            style = normalized(paragraph.style.name if paragraph.style else "")
            numbered = re.match(r"^(\d+(?:\.\d+){0,4})\s+([^\d].*)$", key)
            heading = re.fullmatch(r"(?:heading|titulo)\s*([1-9])", style)
            if not text:
                item = Classification("vazio", "alta", "Sem texto corrido")
            elif key in REFS:
                region = "referências"
                item = Classification("pós-textual", "alta", "Cabeçalho de referências", 1)
            elif key in PRE:
                region = "pré-textual"
                item = Classification("pré-textual", "alta", "Cabeçalho pré-textual reconhecido")
            elif key.split(" ")[0] in POST and len(text) <= 90:
                region = "pós-textual"
                item = Classification("pós-textual", "alta", "Cabeçalho pós-textual reconhecido", 1)
            elif key in TEXT or heading or (numbered and len(text) <= 100 and not text.endswith((".", "?", "!"))):
                region = "texto"
                level = int(heading[1]) if heading else numbered[1].count(".") + 1 if numbered else 1
                confidence = "alta" if heading or key in TEXT else "média"
                item = Classification("seção" if level == 1 else "subseção", confidence,
                                      "Estilo de título ou cabeçalho reconhecido" if confidence == "alta"
                                      else "Numeração progressiva em linha curta", level)
            elif style in {"title", "titulo"}:
                item = Classification("título", "alta", "Estilo de título do Word")
            elif style in {"caption", "legenda"} or re.match(r"^(figura|tabela|quadro|grafico)\s+\d+", key):
                item = Classification("legenda", "alta", "Estilo ou rótulo de legenda")
            elif style in {"quote", "intense quote", "citacao", "citacao longa", "block text"}:
                item = Classification("citação longa", "alta", "Estilo explícito de citação")
            elif region == "referências":
                item = Classification("referência", "alta", "Parágrafo na seção de referências")
            elif region == "pré-textual":
                item = Classification("pré-textual", "média", "Parágrafo após cabeçalho pré-textual")
            elif region == "pós-textual":
                item = Classification("pós-textual", "média", "Parágrafo após cabeçalho pós-textual")
            elif (len(text) <= 80 and text.isupper()) or text[:1] in {"“", '"', "«"}:
                item = Classification("desconhecido", "baixa", "Possível título ou citação sem estilo explícito")
            else:
                item = Classification("corpo", "média", "Parágrafo de texto sem marcador estrutural")
            results.append(item)
        return results
