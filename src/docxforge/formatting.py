"""Construção de <w:rPr> e <w:pPr> respeitando a ordem exigida pelo schema OOXML.

O Word recusa ou "repara" documentos cujos filhos de rPr/pPr estejam fora da
sequência definida no schema; por isso a ordem aqui é fixa e explícita.
"""

from __future__ import annotations

from dataclasses import dataclass, fields
from typing import Optional

from lxml import etree

from .ns import el, val

ALIGN = {
    "left": "left", "esquerda": "left",
    "center": "center", "centro": "center", "centralizado": "center",
    "right": "right", "direita": "right",
    "justify": "both", "justificado": "both", "both": "both",
}


@dataclass
class RunStyle:
    """Formatação de caractere."""

    bold: Optional[bool] = None
    italic: Optional[bool] = None
    underline: Optional[bool] = None
    strike: Optional[bool] = None
    caps: Optional[bool] = None
    small_caps: Optional[bool] = None
    font: Optional[str] = None
    size: Optional[float] = None  # pontos
    color: Optional[str] = None  # hex RRGGBB
    highlight: Optional[str] = None  # yellow, green, ...
    superscript: Optional[bool] = None
    subscript: Optional[bool] = None
    lang: Optional[str] = None
    style: Optional[str] = None  # id de estilo de caractere

    @classmethod
    def from_kwargs(cls, **kwargs) -> "RunStyle":
        names = {f.name for f in fields(cls)}
        unknown = set(kwargs) - names
        if unknown:
            raise TypeError(f"Opções de formatação desconhecidas: {sorted(unknown)}")
        return cls(**kwargs)

    def is_empty(self) -> bool:
        return all(getattr(self, f.name) is None for f in fields(self))


def build_rpr(style: RunStyle, parent: etree._Element | None = None) -> etree._Element | None:
    if style.is_empty():
        return None
    rpr = el("w:rPr", parent=parent)
    if style.style:
        val("w:rStyle", style.style, rpr)
    if style.font:
        el("w:rFonts", {"w:ascii": style.font, "w:hAnsi": style.font,
                        "w:cs": style.font, "w:eastAsia": style.font}, rpr)
    for flag, tags in ((style.bold, ("w:b", "w:bCs")), (style.italic, ("w:i", "w:iCs")),
                       (style.caps, ("w:caps",)), (style.small_caps, ("w:smallCaps",)),
                       (style.strike, ("w:strike",))):
        if flag is not None:
            for tag in tags:
                el(tag, None if flag else {"w:val": "0"}, rpr)
    if style.color:
        val("w:color", style.color.lstrip("#").upper(), rpr)
    if style.size is not None:
        half_points = round(style.size * 2)
        val("w:sz", half_points, rpr)
        val("w:szCs", half_points, rpr)
    if style.highlight:
        val("w:highlight", style.highlight, rpr)
    if style.underline is not None:
        val("w:u", "single" if style.underline else "none", rpr)
    if style.superscript:
        val("w:vertAlign", "superscript", rpr)
    elif style.subscript:
        val("w:vertAlign", "subscript", rpr)
    if style.lang:
        el("w:lang", {"w:val": style.lang, "w:eastAsia": style.lang, "w:bidi": style.lang}, rpr)
    return rpr


@dataclass
class ParagraphStyle:
    """Formatação de parágrafo. Medidas em twips (use ``units.cm``/``units.pt``)."""

    style: Optional[str] = None
    keep_next: Optional[bool] = None
    keep_lines: Optional[bool] = None
    page_break_before: Optional[bool] = None
    num_id: Optional[int] = None
    num_level: int = 0
    space_before: Optional[int] = None
    space_after: Optional[int] = None
    line: Optional[float] = None  # entrelinhas múltiplo (1.0, 1.5, 2.0)
    first_line: Optional[int] = None
    hanging: Optional[int] = None
    left: Optional[int] = None
    right: Optional[int] = None
    align: Optional[str] = None
    outline_level: Optional[int] = None

    @classmethod
    def from_kwargs(cls, **kwargs) -> "ParagraphStyle":
        names = {f.name for f in fields(cls)}
        unknown = set(kwargs) - names
        if unknown:
            raise TypeError(f"Opções de parágrafo desconhecidas: {sorted(unknown)}")
        return cls(**kwargs)


def build_ppr(style: ParagraphStyle, parent: etree._Element | None = None,
              rpr: RunStyle | None = None) -> etree._Element:
    ppr = el("w:pPr", parent=parent)
    if style.style:
        val("w:pStyle", style.style, ppr)
    if style.keep_next:
        el("w:keepNext", parent=ppr)
    if style.keep_lines:
        el("w:keepLines", parent=ppr)
    if style.page_break_before:
        el("w:pageBreakBefore", parent=ppr)
    if style.num_id is not None:
        num_pr = el("w:numPr", parent=ppr)
        val("w:ilvl", style.num_level, num_pr)
        val("w:numId", style.num_id, num_pr)
    if any(v is not None for v in (style.space_before, style.space_after, style.line)):
        attrs = {"w:before": style.space_before, "w:after": style.space_after}
        if style.line is not None:
            attrs["w:line"] = round(style.line * 240)
            attrs["w:lineRule"] = "auto"
        el("w:spacing", attrs, ppr)
    if any(v is not None for v in (style.first_line, style.hanging, style.left, style.right)):
        el("w:ind", {"w:left": style.left, "w:right": style.right,
                     "w:firstLine": style.first_line, "w:hanging": style.hanging}, ppr)
    if style.align:
        try:
            val("w:jc", ALIGN[style.align.lower()], ppr)
        except KeyError as exc:
            raise ValueError(f"Alinhamento inválido: {style.align!r}") from exc
    if style.outline_level is not None:
        val("w:outlineLvl", style.outline_level, ppr)
    if rpr is not None:
        build_rpr(rpr, ppr)
    return ppr
