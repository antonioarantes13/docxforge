"""Renderização a partir de uma especificação em dict/JSON.

Separa a camada de dados (o conteúdo do documento) do motor (esta biblioteca):
o mesmo JSON pode ser gerado por um script, por um LLM ou por uma planilha.

Formato::

    {
      "settings": {"font": "Arial", "size": 12, "lang": "pt-BR",
                   "margins_cm": [3, 2, 3, 2], "title": "...", "author": "..."},
      "header": [ ...blocos... ],
      "footer": [ ...blocos... ],
      "page_numbers": "Página {PAGE} de {NUMPAGES}",
      "body": [
        {"type": "title", "text": "LAUDO TÉCNICO"},
        {"type": "heading", "text": "1. Objeto", "level": 1},
        {"type": "paragraph", "text": "Texto com **negrito**.", "align": "justify",
         "first_line_cm": 1.25},
        {"type": "bullets", "items": ["a", "b", ["b.1"]]},
        {"type": "numbered", "items": ["um", "dois"]},
        {"type": "table", "rows": [["A", "B"], ["1", "2"]], "widths_cm": [8, 8],
         "caption": "Resumo", "source": "Elaborado pelo autor"},
        {"type": "image", "path": "foto.jpg", "width_cm": 15, "caption": "Vista geral"},
        {"type": "quote", "text": "..."},
        {"type": "page_break"},
        {"type": "toc"}
      ]
    }
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Mapping

from .document import Container, Document
from .units import Margins, A4, LETTER, OFICIO, cm, pt

_PAGES = {"A4": A4, "LETTER": LETTER, "OFICIO": OFICIO}


def _convert(block: Mapping) -> dict:
    """Converte chaves *_cm e *_pt em twips e remove a chave 'type'."""
    out = {}
    for key, value in block.items():
        if key == "type":
            continue
        if key.endswith("_cm"):
            base = key[:-3]
            out[base] = [cm(v) for v in value] if isinstance(value, list) else cm(value)
        elif key.endswith("_pt") and key != "size_pt":
            out[key[:-3]] = pt(value)
        else:
            out[key] = value
    return out


def render_blocks(container: Container, blocks: list, base_dir: Path) -> None:
    for block in blocks:
        kind = block.get("type", "paragraph")
        opts = _convert(block)
        if kind == "paragraph":
            text = opts.pop("text", "")
            opts.setdefault("markup", True)
            container.paragraph(text, **opts)
        elif kind == "heading":
            container.heading(opts.pop("text"), **opts)
        elif kind == "title":
            container.title(opts.pop("text"), **opts)
        elif kind == "quote":
            container.quote(opts.pop("text"), **opts)
        elif kind == "bullets":
            container.bullet_list(opts.pop("items"), **opts)
        elif kind == "numbered":
            container.numbered_list(opts.pop("items"), **opts)
        elif kind == "table":
            container.table(opts.pop("rows"), **opts)
        elif kind == "image":
            path = Path(opts.pop("path"))
            container.image(path if path.is_absolute() else base_dir / path, **opts)
        elif kind == "page_break":
            container.page_break()
        elif kind == "toc":
            if not isinstance(container, Document):
                raise ValueError("Sumário só pode ser inserido no corpo do documento.")
            container.toc(**opts)
        else:
            raise ValueError(f"Tipo de bloco desconhecido: {kind!r}")


def render(spec: Mapping | str | Path, target=None, base_dir: str | Path | None = None) -> Document:
    """Cria o documento a partir de dict, string JSON ou caminho de arquivo JSON."""
    if isinstance(spec, Path) or (isinstance(spec, str) and spec.endswith(".json")):
        path = Path(spec)
        base_dir = base_dir or path.parent
        spec = json.loads(path.read_text(encoding="utf-8"))
    elif isinstance(spec, str):
        spec = json.loads(spec)
    base = Path(base_dir or ".")
    settings = dict(spec.get("settings", {}))
    if "margins_cm" in settings:
        top, right, bottom, left = settings.pop("margins_cm")
        settings["margins"] = Margins(top=cm(top), right=cm(right), bottom=cm(bottom), left=cm(left))
    if "page" in settings:
        page = _PAGES[settings["page"].upper()]
        settings["page"] = page.landscape() if settings.pop("landscape", False) else page
    doc = Document(**settings)
    if spec.get("header"):
        render_blocks(doc.header(), spec["header"], base)
    if spec.get("footer"):
        render_blocks(doc.footer(), spec["footer"], base)
    if spec.get("page_numbers"):
        doc.page_numbers(spec["page_numbers"])
    render_blocks(doc, spec.get("body", []), base)
    if target is not None:
        doc.save(target)
    return doc
