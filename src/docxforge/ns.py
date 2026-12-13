"""Namespaces OOXML e funções auxiliares para montar XML com lxml."""

from __future__ import annotations

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
XML = "http://www.w3.org/XML/1998/namespace"

NSMAP = {"w": W, "r": R, "wp": WP, "a": A, "pic": PIC}
_PREFIX = {"w": W, "r": R, "wp": WP, "a": A, "pic": PIC, "xml": XML}


def qn(tag: str) -> str:
    """Converte 'w:p' em '{namespace}p'."""
    if ":" not in tag:
        return tag
    prefix, local = tag.split(":", 1)
    return f"{{{_PREFIX[prefix]}}}{local}"


def el(tag: str, attrs: dict | None = None, parent: etree._Element | None = None,
       text: str | None = None) -> etree._Element:
    """Cria um elemento (opcionalmente filho de ``parent``) com atributos prefixados."""
    if parent is None:
        node = etree.Element(qn(tag), nsmap=NSMAP)
    else:
        node = etree.SubElement(parent, qn(tag))
    for key, value in (attrs or {}).items():
        if value is None:
            continue
        node.set(qn(key), str(value))
    if text is not None:
        node.text = text
    return node


def val(tag: str, value, parent: etree._Element) -> etree._Element:
    """Atalho para elementos do tipo <w:xxx w:val="..."/>."""
    return el(tag, {"w:val": value}, parent)


def tostring(node: etree._Element) -> bytes:
    return etree.tostring(node, xml_declaration=True, encoding="UTF-8", standalone=True)
