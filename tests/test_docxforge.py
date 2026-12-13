import io
import json
import struct
import zipfile
import zlib

import pytest
from lxml import etree

from docxforge import (Document, MissingKeysError, cm, fill_template, find_placeholders,
                       render, set_language)
from docxforge.cli import main
from docxforge.images import image_info
from docxforge.ns import W, qn


def png_bytes(width=40, height=20):
    raw = b"".join(b"\x00" + b"\xff\x00\x00" * width for _ in range(height))

    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data))

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def read_part(docx: bytes, name: str):
    with zipfile.ZipFile(io.BytesIO(docx)) as zf:
        return etree.fromstring(zf.read(name))


def body_text(docx: bytes) -> str:
    root = read_part(docx, "word/document.xml")
    return "\n".join("".join(t.text or "" for t in p.iter(qn("w:t"))) for p in root.iter(qn("w:p")))


def make_template(runs_per_paragraph):
    doc = Document()
    for runs in runs_per_paragraph:
        doc.paragraph([(r, {"bold": i == 0}) for i, r in enumerate(runs)])
    doc.footer().paragraph([("Proc. {{", {}), ("processo", {}), ("}}", {})])
    return doc.to_bytes()


def test_package_is_valid_and_portuguese():
    doc = Document()
    doc.heading("1. Objeto")
    doc.paragraph("Texto", align="justify", first_line=cm(1.25), line=1.5)
    data = doc.to_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        names = set(zf.namelist())
        assert {"[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/styles.xml",
                "word/settings.xml", "word/numbering.xml", "docProps/core.xml"} <= names
        for name in names:
            if name.endswith((".xml", ".rels")):
                etree.fromstring(zf.read(name))
    styles = read_part(data, "word/styles.xml")
    lang = styles.find(f".//{{{W}}}docDefaults//{{{W}}}lang")
    assert lang.get(qn("w:val")) == "pt-BR"
    settings = read_part(data, "word/settings.xml")
    assert settings.find(qn("w:themeFontLang")).get(qn("w:val")) == "pt-BR"


def test_paragraph_order_of_properties_follows_schema():
    doc = Document()
    doc.paragraph("x", style="Normal", keep_next=True, space_after=120, first_line=100,
                  align="center", bold=True, italic=True, size=11, color="#ff0000")
    p = read_part(doc.to_bytes(), "word/document.xml").find(f".//{{{W}}}p")
    ppr = [etree.QName(c).localname for c in p.find(qn("w:pPr"))]
    assert ppr == ["pStyle", "keepNext", "spacing", "ind", "jc"]
    rpr = [etree.QName(c).localname for c in p.find(f"{{{W}}}r/{{{W}}}rPr")]
    assert rpr == ["b", "bCs", "i", "iCs", "color", "sz", "szCs"]


def test_markup_and_whitespace():
    doc = Document()
    doc.paragraph("Valor **total** de *R$* 10 ", markup=True)
    root = read_part(doc.to_bytes(), "word/document.xml")
    runs = root.findall(f".//{{{W}}}r")
    assert [r.find(qn("w:t")).text for r in runs] == ["Valor ", "total", " de ", "R$", " 10 "]
    assert runs[1].find(f"{{{W}}}rPr/{{{W}}}b") is not None
    assert runs[0].find(qn("w:t")).get("{http://www.w3.org/XML/1998/namespace}space") == "preserve"


def test_lists_restart_numbering():
    doc = Document()
    doc.numbered_list(["a", "b"])
    doc.numbered_list(["c", ["c.1"]])
    doc.bullet_list(["x"])
    numbering = read_part(doc.to_bytes(), "word/numbering.xml")
    nums = numbering.findall(qn("w:num"))
    assert len(nums) == 3
    doc_root = read_part(doc.to_bytes(), "word/document.xml")
    levels = [n.get(qn("w:val")) for n in doc_root.iter(qn("w:ilvl"))]
    assert levels == ["0", "0", "0", "1", "0"]


def test_table_spans_and_header():
    doc = Document()
    doc.table([["A", "B", "C"],
               [{"text": "mesclada", "rowspan": 2}, {"text": "BC", "colspan": 2}],
               ["x", "y"]], widths=[cm(4), cm(4), cm(4)], caption="Resumo", source="Autor")
    data = doc.to_bytes()
    root = read_part(data, "word/document.xml")
    rows = root.findall(f".//{{{W}}}tr")
    assert len(rows) == 3
    assert rows[0].find(f"{{{W}}}trPr/{{{W}}}tblHeader") is not None
    assert len(rows[1].findall(qn("w:tc"))) == 2
    assert rows[2].findall(qn("w:tc"))[0].find(f"{{{W}}}tcPr/{{{W}}}vMerge").get(qn("w:val")) is None
    text = body_text(data)
    assert "Tabela 1 - Resumo" in text and "Fonte: Autor" in text


def test_table_too_many_cells():
    with pytest.raises(ValueError):
        Document().table([["a", "b"], ["1", "2", "3"]], widths=[100, 100])


def test_image_scaling_caption_and_dedup():
    doc = Document()
    img = png_bytes(400, 200)
    doc.image(img, width=cm(10), caption="Vista geral")
    doc.image(img, caption="Detalhe")
    data = doc.to_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        media = [n for n in zf.namelist() if n.startswith("word/media/")]
    assert media == ["word/media/image1.png"]
    root = read_part(data, "word/document.xml")
    extent = root.find(".//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")
    assert abs(int(extent.get("cx")) - 2 * int(extent.get("cy"))) <= 2 * 635  # 1 twip
    text = body_text(data)
    assert "Figura 1 - Vista geral" in text and "Figura 2 - Detalhe" in text


def test_image_info():
    assert image_info(png_bytes(7, 3))[:3] == ("png", 7, 3)
    with pytest.raises(ValueError):
        image_info(b"not an image")


def test_header_footer_and_page_numbers():
    doc = Document()
    doc.header().paragraph("ARANTES ENGENHARIA", bold=True, align="center")
    doc.page_numbers()
    doc.paragraph("corpo")
    data = doc.to_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        assert "word/header1.xml" in zf.namelist()
        footer = [n for n in zf.namelist() if n.startswith("word/footer")][0]
        xml = zf.read(footer).decode()
    assert "PAGE" in xml and "NUMPAGES" in xml
    sect = read_part(data, "word/document.xml").find(f".//{{{W}}}sectPr")
    assert sect.find(qn("w:headerReference")) is not None


def test_save_twice_is_stable():
    doc = Document()
    doc.page_numbers()
    first, second = doc.to_bytes(), doc.to_bytes()
    assert read_part(first, "word/_rels/document.xml.rels").__len__() == \
        read_part(second, "word/_rels/document.xml.rels").__len__()


def test_fill_template_split_runs(tmp_path):
    tpl = make_template([["Autor: {{au", "tor.nome}} e ", "{{ data }}"], ["{{faltando}}"]])
    out = io.BytesIO()
    result = fill_template(tpl, out, {"autor": {"nome": "Fulano"}, "data": "13/12/2026",
                                      "processo": "5000000-00"})
    assert result == {"replaced": 3, "missing": ["faltando"]}
    text = body_text(out.getvalue())
    assert "Autor: Fulano e 13/12/2026" in text
    assert "{{faltando}}" in text
    with zipfile.ZipFile(io.BytesIO(out.getvalue())) as zf:
        footer = [n for n in zf.namelist() if n.startswith("word/footer")][0]
        assert "5000000-00" in zf.read(footer).decode()
    first_run = read_part(out.getvalue(), "word/document.xml").find(f".//{{{W}}}r")
    assert first_run.find(f"{{{W}}}rPr/{{{W}}}b") is not None


def test_fill_template_multiline_and_strict():
    tpl = make_template([["Endereço: {{end}}"]])
    out = io.BytesIO()
    fill_template(tpl, out, {"end": "Rua A\nGoiânia", "processo": "1"})
    root = read_part(out.getvalue(), "word/document.xml")
    assert len(root.findall(f".//{{{W}}}br")) == 1
    with pytest.raises(MissingKeysError):
        fill_template(tpl, io.BytesIO(), {}, strict=True)


def test_find_placeholders():
    tpl = make_template([["{{a", "}} {{b}}"], ["{{a}}"]])
    assert find_placeholders(tpl) == ["a", "b", "processo"]


def test_set_language_overrides_english():
    doc = Document(lang="en-US")
    doc.paragraph("text", lang="en-US")
    out = io.BytesIO()
    set_language(doc.to_bytes(), out, "pt-BR")
    data = out.getvalue()
    for part in ("word/styles.xml", "word/document.xml"):
        for node in read_part(data, part).iter(qn("w:lang")):
            assert node.get(qn("w:val")) == "pt-BR"
    assert read_part(data, "word/settings.xml").find(qn("w:themeFontLang")).get(qn("w:val")) == "pt-BR"


def test_render_spec_and_cli(tmp_path):
    (tmp_path / "foto.png").write_bytes(png_bytes())
    spec = {
        "settings": {"font": "Calibri", "size": 11, "margins_cm": [3, 2, 2, 3], "title": "Teste"},
        "header": [{"type": "paragraph", "text": "Cabeçalho"}],
        "page_numbers": "Página {PAGE}",
        "body": [
            {"type": "title", "text": "RELATÓRIO"},
            {"type": "heading", "text": "1. Objeto"},
            {"type": "paragraph", "text": "Texto **forte**", "first_line_cm": 1.25},
            {"type": "bullets", "items": ["a", "b"]},
            {"type": "table", "rows": [["A", "B"], ["1", "2"]], "widths_cm": [8, 8]},
            {"type": "image", "path": "foto.png", "width_cm": 5, "caption": "Foto"},
            {"type": "page_break"},
            {"type": "toc"},
        ],
    }
    spec_path = tmp_path / "spec.json"
    spec_path.write_text(json.dumps(spec), encoding="utf-8")
    out = tmp_path / "out.docx"
    assert main(["render", str(spec_path), str(out)]) == 0
    text = body_text(out.read_bytes())
    assert "RELATÓRIO" in text and "Figura 1 - Foto" in text
    settings = read_part(out.read_bytes(), "word/settings.xml")
    assert settings.find(qn("w:updateFields")) is not None
    with pytest.raises(ValueError):
        render({"body": [{"type": "nada"}]})
