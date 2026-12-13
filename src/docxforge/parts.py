"""Partes fixas do pacote: estilos, configurações, numeração, propriedades e relações."""

from __future__ import annotations

from datetime import datetime, timezone
from xml.sax.saxutils import escape

from lxml import etree

from .formatting import ParagraphStyle, RunStyle, build_ppr, build_rpr
from .ns import CT, PKG_REL, el, tostring, val
from .units import pt

REL_TYPES = {
    "styles": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
    "settings": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings",
    "numbering": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
    "header": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
    "footer": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
    "image": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
    "hyperlink": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
    "officeDocument": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "core": "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
    "app": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
}

CONTENT_TYPES = {
    "document": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    "styles": "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
    "settings": "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
    "numbering": "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
    "header": "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
    "footer": "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
    "core": "application/vnd.openxmlformats-package.core-properties+xml",
    "app": "application/vnd.openxmlformats-officedocument.extended-properties+xml",
}

IMAGE_TYPES = {"png": "image/png", "jpeg": "image/jpeg", "jpg": "image/jpeg", "gif": "image/gif"}


def content_types(overrides: dict[str, str]) -> bytes:
    root = etree.Element(f"{{{CT}}}Types", nsmap={None: CT})
    defaults = {"rels": "application/vnd.openxmlformats-package.relationships+xml",
                "xml": "application/xml", **IMAGE_TYPES}
    for ext, ctype in defaults.items():
        etree.SubElement(root, f"{{{CT}}}Default", Extension=ext, ContentType=ctype)
    for part, ctype in overrides.items():
        etree.SubElement(root, f"{{{CT}}}Override", PartName=part, ContentType=ctype)
    return tostring(root)


def relationships(rels: list[tuple[str, str, str, bool]]) -> bytes:
    """rels: lista de (rId, tipo, alvo, externo)."""
    root = etree.Element(f"{{{PKG_REL}}}Relationships", nsmap={None: PKG_REL})
    for rid, rtype, target, external in rels:
        node = etree.SubElement(root, f"{{{PKG_REL}}}Relationship", Id=rid,
                                Type=REL_TYPES[rtype], Target=target)
        if external:
            node.set("TargetMode", "External")
    return tostring(root)


def styles(font: str, size: float, lang: str, heading_font: str | None,
           heading_color: str | None) -> bytes:
    root = el("w:styles")
    defaults = el("w:docDefaults", parent=root)
    rpr_default = el("w:rPrDefault", parent=defaults)
    build_rpr(RunStyle(font=font, size=size, lang=lang), rpr_default)
    ppr_default = el("w:pPrDefault", parent=defaults)
    build_ppr(ParagraphStyle(space_after=0, line=1.0), ppr_default)

    def style(style_id: str, name: str, kind: str = "paragraph", based_on: str | None = None,
              ppr: ParagraphStyle | None = None, rpr: RunStyle | None = None,
              default: bool = False, ui_priority: int | None = None) -> None:
        node = el("w:style", {"w:type": kind, "w:styleId": style_id,
                              "w:default": "1" if default else None}, root)
        val("w:name", name, node)
        if based_on:
            val("w:basedOn", based_on, node)
        if kind == "paragraph":
            val("w:next", "Normal", node)
        if ui_priority is not None:
            val("w:uiPriority", ui_priority, node)
        el("w:qFormat", parent=node)
        if ppr is not None:
            build_ppr(ppr, node)
        if rpr is not None:
            build_rpr(rpr, node)

    style("Normal", "Normal", default=True)
    hfont = heading_font or font
    heading_sizes = {1: size + 2, 2: size + 1, 3: size}
    for level, hsize in heading_sizes.items():
        style(f"Heading{level}", f"heading {level}", based_on="Normal", ui_priority=9,
              ppr=ParagraphStyle(keep_next=True, keep_lines=True, space_before=pt(12),
                                 space_after=pt(6), outline_level=level - 1),
              rpr=RunStyle(font=hfont, size=hsize, bold=True, color=heading_color,
                           caps=True if level == 1 else None))
    style("Title", "Title", based_on="Normal", ui_priority=10,
          ppr=ParagraphStyle(align="center", space_after=pt(12)),
          rpr=RunStyle(font=hfont, size=size + 4, bold=True, color=heading_color))
    style("Caption", "caption", based_on="Normal", ui_priority=35,
          ppr=ParagraphStyle(align="center", space_before=pt(3), space_after=pt(9)),
          rpr=RunStyle(size=max(size - 2, 8), italic=False))
    style("ListParagraph", "List Paragraph", based_on="Normal", ui_priority=34,
          ppr=ParagraphStyle(left=720))
    style("Quote", "Quote", based_on="Normal", ui_priority=29,
          ppr=ParagraphStyle(left=pt(113), align="justify", space_after=pt(6)),
          rpr=RunStyle(size=max(size - 2, 8)))

    table = el("w:style", {"w:type": "table", "w:styleId": "TableGrid"}, root)
    val("w:name", "Table Grid", table)
    val("w:uiPriority", 39, table)
    tblpr = el("w:tblPr", parent=table)
    borders = el("w:tblBorders", parent=tblpr)
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el(f"w:{side}", {"w:val": "single", "w:sz": 4, "w:space": 0, "w:color": "000000"}, borders)
    margins = el("w:tblCellMar", parent=tblpr)
    el("w:left", {"w:w": 85, "w:type": "dxa"}, margins)
    el("w:right", {"w:w": 85, "w:type": "dxa"}, margins)
    return tostring(root)


def settings(lang: str) -> bytes:
    root = el("w:settings")
    val("w:defaultTabStop", 709, root)
    val("w:characterSpacingControl", "doNotCompress", root)
    compat = el("w:compat", parent=root)
    el("w:compatSetting", {"w:name": "compatibilityMode",
                           "w:uri": "http://schemas.microsoft.com/office/word", "w:val": "15"}, compat)
    el("w:themeFontLang", {"w:val": lang, "w:eastAsia": lang, "w:bidi": lang}, root)
    return tostring(root)


BULLETS = ["•", "◦", "▪"]


def numbering(lists: list[tuple[int, str]]) -> bytes:
    """lists: lista de (numId, tipo) onde tipo é 'bullet' ou 'decimal'."""
    root = el("w:numbering")
    for abstract_id, kind in ((0, "bullet"), (1, "decimal"), (2, "lowerLetter")):
        abstract = el("w:abstractNum", {"w:abstractNumId": abstract_id}, root)
        val("w:multiLevelType", "hybridMultilevel", abstract)
        for level in range(3):
            lvl = el("w:lvl", {"w:ilvl": level}, abstract)
            val("w:start", 1, lvl)
            if kind == "bullet":
                val("w:numFmt", "bullet", lvl)
                val("w:lvlText", BULLETS[level], lvl)
            else:
                fmt = kind if level == 0 else ("lowerLetter", "lowerRoman", "decimal")[level]
                val("w:numFmt", fmt, lvl)
                suffix = ")" if fmt == "lowerLetter" else "."
                val("w:lvlText", f"%{level + 1}{suffix}", lvl)
            val("w:lvlJc", "left", lvl)
            build_ppr(ParagraphStyle(left=720 * (level + 1), hanging=360), lvl)
    abstract_ids = {"bullet": 0, "decimal": 1, "lowerLetter": 2}
    for num_id, kind in lists:
        num = el("w:num", {"w:numId": num_id}, root)
        val("w:abstractNumId", abstract_ids[kind], num)
        override = el("w:lvlOverride", {"w:ilvl": 0}, num)
        val("w:startOverride", 1, override)
    return tostring(root)


def core(title: str, author: str, subject: str, keywords: str, lang: str) -> bytes:
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>{escape(title)}</dc:title><dc:subject>{escape(subject)}</dc:subject><dc:creator>{escape(author)}</dc:creator><cp:keywords>{escape(keywords)}</cp:keywords><cp:lastModifiedBy>{escape(author)}</cp:lastModifiedBy><dc:language>{escape(lang)}</dc:language>
<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>""".encode("utf-8")


def app() -> bytes:
    return b"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>docxforge</Application></Properties>"""
