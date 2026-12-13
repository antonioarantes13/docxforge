"""Preenchimento de modelos DOCX existentes, preservando a formatação original.

O problema clássico: o Word divide um marcador como ``{{processo}}`` em vários
``<w:r>`` (por revisão ortográfica, histórico de edição etc.), e uma busca por run
não o encontra. Aqui o texto do parágrafo é remontado, o marcador é localizado na
string completa e a substituição é aplicada de volta nos runs envolvidos, mantendo
a formatação do primeiro deles.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Mapping

from lxml import etree

from .ns import XML, el, qn

DEFAULT_PATTERN = r"\{\{\s*([\w.\-]+)\s*\}\}"
_TEXT_PARTS = re.compile(r"^word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$")


_AFTER_THEME_FONT_LANG = (
    "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures",
    "forceUpgrade", "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary",
    "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator")


class MissingKeysError(KeyError):
    pass


def _lookup(data: Mapping, key: str):
    node = data
    for piece in key.split("."):
        if isinstance(node, Mapping) and piece in node:
            node = node[piece]
        else:
            raise KeyError(key)
    return node


def _set_text(t: etree._Element, text: str) -> None:
    t.text = text
    if text != text.strip():
        t.set(f"{{{XML}}}space", "preserve")


def _write_multiline(t: etree._Element, text: str) -> None:
    """Coloca texto com quebras de linha em um <w:t>, criando <w:br/> no mesmo run."""
    lines = text.split("\n")
    _set_text(t, lines[0])
    anchor = t
    for line in lines[1:]:
        br = el("w:br")
        anchor.addnext(br)
        new_t = el("w:t")
        _set_text(new_t, line)
        br.addnext(new_t)
        anchor = new_t


def fill_paragraph(p: etree._Element, data: Mapping, pattern: re.Pattern,
                   missing: set[str]) -> int:
    texts = [t for t in p.iter(qn("w:t"))]
    if not texts:
        return 0
    full = "".join(t.text or "" for t in texts)
    matches = list(pattern.finditer(full))
    if not matches:
        return 0
    bounds, pos = [], 0
    for t in texts:
        length = len(t.text or "")
        bounds.append((pos, pos + length))
        pos += length
    count = 0
    pending_multiline: list[etree._Element] = []
    for match in reversed(matches):
        key = match.group(1)
        try:
            value = _lookup(data, key)
        except KeyError:
            missing.add(key)
            continue
        value = "" if value is None else str(value)
        start, end = match.span()
        first = True
        for t, (a, b) in zip(texts, bounds):
            if b <= start or a >= end:
                continue
            text = t.text or ""
            local_start, local_end = max(start, a) - a, min(end, b) - a
            if first:
                _set_text(t, text[:local_start] + value + text[local_end:])
                if "\n" in value:
                    pending_multiline.append(t)
                first = False
            else:
                _set_text(t, text[local_end:])
        count += 1
    for t in pending_multiline:
        _write_multiline(t, t.text or "")
    return count


def fill_xml(xml: bytes, data: Mapping, pattern: str = DEFAULT_PATTERN,
             missing: set[str] | None = None) -> tuple[bytes, int]:
    root = etree.fromstring(xml)
    regex = re.compile(pattern)
    missing = missing if missing is not None else set()
    total = sum(fill_paragraph(p, data, regex, missing) for p in root.iter(qn("w:p")))
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), total


def _rewrite(source, target, transform) -> None:
    raw = Path(source).read_bytes() if not isinstance(source, (bytes, bytearray)) else bytes(source)
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw)) as zin, \
            zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            data = transform(item.filename, data)
            zout.writestr(item, data)
    if hasattr(target, "write"):
        target.write(out.getvalue())
    else:
        Path(target).write_bytes(out.getvalue())


def fill_template(source, target, data: Mapping, pattern: str = DEFAULT_PATTERN,
                  strict: bool = False) -> dict:
    """Substitui marcadores ``{{chave}}`` em corpo, cabeçalhos, rodapés e notas.

    ``data`` aceita chaves aninhadas (``{{autor.nome}}``). Valores com ``\\n`` viram
    quebras de linha. Retorna ``{"replaced": n, "missing": [...]}``; com
    ``strict=True`` levanta ``MissingKeysError`` se algum marcador ficar sem valor.
    """
    missing: set[str] = set()
    total = 0

    def transform(name: str, blob: bytes) -> bytes:
        nonlocal total
        if _TEXT_PARTS.match(name):
            blob, n = fill_xml(blob, data, pattern, missing)
            total += n
        return blob

    if strict:
        # valida antes de gravar qualquer coisa
        _rewrite(source, io.BytesIO(), transform)
        if missing:
            raise MissingKeysError(sorted(missing))
        missing.clear()
        total = 0
    _rewrite(source, target, transform)
    return {"replaced": total, "missing": sorted(missing)}


def find_placeholders(source, pattern: str = DEFAULT_PATTERN) -> list[str]:
    """Lista os marcadores presentes no modelo (mesmo os quebrados em vários runs)."""
    regex = re.compile(pattern)
    found: list[str] = []
    raw = Path(source).read_bytes() if not isinstance(source, (bytes, bytearray)) else bytes(source)
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        for name in zf.namelist():
            if not _TEXT_PARTS.match(name):
                continue
            root = etree.fromstring(zf.read(name))
            for p in root.iter(qn("w:p")):
                text = "".join(t.text or "" for t in p.iter(qn("w:t")))
                for m in regex.finditer(text):
                    if m.group(1) not in found:
                        found.append(m.group(1))
    return found


def set_language(source, target, lang: str = "pt-BR", strip_run_langs: bool = True) -> None:
    """Define o idioma de revisão do documento inteiro (padrão: português do Brasil).

    Ajusta ``docDefaults`` em styles.xml, ``themeFontLang`` em settings.xml e, por
    padrão, reescreve os ``<w:lang>`` de estilos e runs que apontem para outro idioma.
    """

    def apply_lang(node: etree._Element) -> None:
        for attr in ("w:val", "w:eastAsia", "w:bidi"):
            node.set(qn(attr), lang)

    def transform(name: str, blob: bytes) -> bytes:
        if name == "word/styles.xml":
            root = etree.fromstring(blob)
            defaults = root.find(qn("w:docDefaults"))
            if defaults is None:
                defaults = el("w:docDefaults")
                root.insert(0, defaults)
            rpr_default = defaults.find(qn("w:rPrDefault"))
            if rpr_default is None:
                rpr_default = el("w:rPrDefault")
                defaults.insert(0, rpr_default)
            rpr = rpr_default.find(qn("w:rPr"))
            if rpr is None:
                rpr = el("w:rPr", parent=rpr_default)
            lang_node = rpr.find(qn("w:lang"))
            if lang_node is None:
                lang_node = el("w:lang", parent=rpr)
            apply_lang(lang_node)
            if strip_run_langs:
                for node in root.iter(qn("w:lang")):
                    apply_lang(node)
            return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if name == "word/settings.xml":
            root = etree.fromstring(blob)
            node = root.find(qn("w:themeFontLang"))
            if node is None:
                node = el("w:themeFontLang")
                later = [root.find(qn(f"w:{tag}")) for tag in _AFTER_THEME_FONT_LANG]
                later = [n for n in later if n is not None]
                if later:
                    min(later, key=root.index).addprevious(node)
                else:
                    root.append(node)
            apply_lang(node)
            return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if strip_run_langs and _TEXT_PARTS.match(name):
            root = etree.fromstring(blob)
            for node in root.iter(qn("w:lang")):
                apply_lang(node)
            return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        return blob

    _rewrite(source, target, transform)
