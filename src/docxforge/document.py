"""API principal: montagem de documentos DOCX diretamente em XML."""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable, Sequence, Union

from lxml import etree

from . import parts
from .formatting import ParagraphStyle, RunStyle, build_ppr, build_rpr
from .images import image_info
from .ns import XML, el, qn, tostring, val
from .units import A4, Margins, PageSize, to_emu

Cell = Union[str, dict, None]
_MARKUP = re.compile(r"(\*\*.+?\*\*|\*.+?\*)")


def _split_kwargs(kwargs: dict) -> tuple[dict, dict]:
    """Separa opções de parágrafo das opções de caractere."""
    para_names = set(ParagraphStyle.__dataclass_fields__)
    para = {k: v for k, v in kwargs.items() if k in para_names}
    run = {k: v for k, v in kwargs.items() if k not in para_names}
    return para, run


def _append_text(run: etree._Element, text: str) -> None:
    """Escreve texto em um <w:r>, convertendo \\n em quebra de linha e \\t em tabulação."""
    for li, line in enumerate(text.split("\n")):
        if li:
            el("w:br", parent=run)
        for ti, chunk in enumerate(line.split("\t")):
            if ti:
                el("w:tab", parent=run)
            if chunk:
                t = el("w:t", parent=run, text=chunk)
                if chunk != chunk.strip():
                    t.set(f"{{{XML}}}space", "preserve")


class _Part:
    """Parte XML com relações próprias (documento, cabeçalho ou rodapé)."""

    def __init__(self, doc: "Document", name: str):
        self.doc = doc
        self.name = name
        self.rels: list[tuple[str, str, str, bool]] = []

    def add_rel(self, rtype: str, target: str, external: bool = False) -> str:
        for rid, kind, tgt, ext in self.rels:
            if kind == rtype and tgt == target and ext == external:
                return rid
        rid = f"rId{len(self.rels) + 1}"
        self.rels.append((rid, rtype, target, external))
        return rid


class Paragraph:
    """Parágrafo já inserido no documento; permite acrescentar trechos encadeados."""

    def __init__(self, element: etree._Element, part: _Part):
        self.element = element
        self._part = part

    def add_run(self, text: str, **fmt) -> "Paragraph":
        run = el("w:r", parent=self.element)
        build_rpr(RunStyle.from_kwargs(**fmt), run)
        _append_text(run, text)
        return self

    def add_markup(self, text: str, **fmt) -> "Paragraph":
        """Aceita **negrito** e *itálico* no texto."""
        for piece in _MARKUP.split(text):
            if not piece:
                continue
            if piece.startswith("**") and piece.endswith("**"):
                self.add_run(piece[2:-2], **{**fmt, "bold": True})
            elif piece.startswith("*") and piece.endswith("*") and len(piece) > 2:
                self.add_run(piece[1:-1], **{**fmt, "italic": True})
            else:
                self.add_run(piece, **fmt)
        return self

    def add_link(self, text: str, url: str, **fmt) -> "Paragraph":
        rid = self._part.add_rel("hyperlink", url, external=True)
        link = el("w:hyperlink", {"r:id": rid, "w:history": "1"}, self.element)
        run = el("w:r", parent=link)
        build_rpr(RunStyle.from_kwargs(**{"color": "0563C1", "underline": True, **fmt}), run)
        _append_text(run, text)
        return self

    def add_field(self, instruction: str, placeholder: str = "1", **fmt) -> "Paragraph":
        """Campo do Word (PAGE, NUMPAGES, SEQ Figura, DATE...)."""
        fld = el("w:fldSimple", {"w:instr": f" {instruction} "}, self.element)
        run = el("w:r", parent=fld)
        build_rpr(RunStyle.from_kwargs(**fmt), run)
        el("w:t", parent=run, text=placeholder)
        return self

    def add_break(self, kind: str = "line") -> "Paragraph":
        run = el("w:r", parent=self.element)
        el("w:br", {"w:type": None if kind == "line" else kind}, run)
        return self

    @property
    def text(self) -> str:
        return "".join(self.element.itertext())


class Container:
    """Qualquer região que recebe blocos: corpo, cabeçalho, rodapé ou célula de tabela."""

    def __init__(self, element: etree._Element, part: _Part, doc: "Document"):
        self._element = element
        self._part = part
        self._doc = doc

    def _insert(self, node: etree._Element) -> etree._Element:
        self._element.append(node)
        return node

    # ---------------------------------------------------------------- texto
    def paragraph(self, text: str | Sequence = "", markup: bool = False, **kwargs) -> Paragraph:
        """Insere um parágrafo.

        ``text`` pode ser uma string ou uma lista de trechos ``(texto, {formatação})``.
        Opções de parágrafo (align, first_line, space_after, line, style...) e de
        caractere (bold, italic, size, font, color...) podem ser misturadas em kwargs;
        as de caractere valem para todo o texto passado aqui.
        """
        para_kw, run_kw = _split_kwargs(kwargs)
        p = el("w:p")
        build_ppr(ParagraphStyle.from_kwargs(**para_kw), p)
        self._insert(p)
        paragraph = Paragraph(p, self._part)
        if isinstance(text, str):
            if text:
                (paragraph.add_markup if markup else paragraph.add_run)(text, **run_kw)
        else:
            for item in text:
                if isinstance(item, str):
                    paragraph.add_run(item, **run_kw)
                else:
                    chunk, fmt = item
                    paragraph.add_run(chunk, **{**run_kw, **fmt})
        return paragraph

    def heading(self, text: str, level: int = 1, **kwargs) -> Paragraph:
        if level not in (1, 2, 3):
            raise ValueError("Nível de título deve ser 1, 2 ou 3.")
        return self.paragraph(text, style=f"Heading{level}", **kwargs)

    def title(self, text: str, **kwargs) -> Paragraph:
        return self.paragraph(text, style="Title", **kwargs)

    def quote(self, text: str, **kwargs) -> Paragraph:
        """Citação longa recuada (ABNT: recuo de 4 cm, fonte menor)."""
        return self.paragraph(text, style="Quote", **kwargs)

    def bullet_list(self, items: Iterable, **kwargs) -> list[Paragraph]:
        return self._list(items, "bullet", **kwargs)

    def numbered_list(self, items: Iterable, kind: str = "decimal", **kwargs) -> list[Paragraph]:
        """Lista numerada que reinicia em 1. ``kind``: 'decimal' ou 'lowerLetter'."""
        return self._list(items, kind, **kwargs)

    def _list(self, items: Iterable, kind: str, **kwargs) -> list[Paragraph]:
        num_id = self._doc._new_list(kind)
        out: list[Paragraph] = []

        def walk(seq: Iterable, level: int) -> None:
            for item in seq:
                if isinstance(item, (list, tuple)):
                    walk(item, min(level + 1, 2))
                    continue
                out.append(self.paragraph(item, style="ListParagraph", num_id=num_id,
                                          num_level=level, **kwargs))

        walk(items, 0)
        return out

    def page_break(self) -> None:
        p = self._insert(el("w:p"))
        el("w:br", {"w:type": "page"}, el("w:r", parent=p))

    # --------------------------------------------------------------- imagem
    def image(self, source: str | Path | bytes, width: int | None = None,
              height: int | None = None, caption: str | None = None,
              align: str = "center", description: str = "") -> Paragraph:
        """Insere imagem inline. ``width``/``height`` em twips (use ``cm()``).

        Sem dimensões, usa o tamanho nativo limitado à largura útil da página.
        Com ``caption``, adiciona legenda numerada automaticamente abaixo
        ("Figura N - legenda").
        """
        data = Path(source).read_bytes() if not isinstance(source, bytes) else source
        ext, px_w, px_h, dpi = image_info(data)
        native_w = round(px_w / dpi * 1440)
        native_h = round(px_h / dpi * 1440)
        if width and not height:
            height = round(width * px_h / px_w)
        elif height and not width:
            width = round(height * px_w / px_h)
        elif not width and not height:
            width, height = native_w, native_h
            usable = self._doc.text_width
            if width > usable:
                width, height = usable, round(usable * px_h / px_w)
        target = self._doc._add_media(data, ext)
        rid = self._part.add_rel("image", target)
        p = self.paragraph(align=align, keep_next=bool(caption))
        run = el("w:r", parent=p.element)
        run.append(self._doc._drawing(rid, to_emu(width), to_emu(height), description))
        if caption:
            self.caption(caption, self._doc.figure_label)
        return p

    def caption(self, text: str, label: str, keep_next: bool = False) -> Paragraph:
        """Legenda numerada automaticamente: "<label> N - <text>"."""
        p = self.paragraph(style="Caption", keep_next=keep_next or None)
        p.add_run(f"{label} ")
        number = self._doc._next_seq(label)
        p.add_field(f"SEQ {label} \\* ARABIC", str(number))
        p.add_run(f" - {text}")
        return p

    # --------------------------------------------------------------- tabela
    def table(self, rows: Sequence[Sequence[Cell]], widths: Sequence[int] | None = None,
              header_rows: int = 1, caption: str | None = None, align: str = "center",
              header_fill: str | None = "D9D9D9", size: float | None = None,
              cell_align: str | Sequence[str | None] | None = None,
              borders: bool = True, source: str | None = None) -> etree._Element:
        """Insere tabela.

        Cada célula é uma string (``\\n`` gera novo parágrafo) ou um dict com
        ``text``, ``bold``, ``italic``, ``colspan``, ``rowspan``, ``fill``, ``align``,
        ``valign``. Células cobertas por ``rowspan`` não devem ser repetidas nas
        linhas seguintes. ``caption`` gera "Tabela N - ..." acima (padrão ABNT/IBGE) e
        ``source`` gera a linha "Fonte: ..." abaixo.
        """
        if caption:
            self.caption(caption, self._doc.table_label, keep_next=True)

        n_cols = len(widths) if widths else max(
            sum(int(c.get("colspan", 1)) if isinstance(c, dict) else 1 for c in row) for row in rows)
        if not widths:
            widths = [self._doc.text_width // n_cols] * n_cols
        if len(widths) != n_cols:
            raise ValueError("Quantidade de larguras não confere com o número de colunas.")

        tbl = self._insert(el("w:tbl"))
        tblpr = el("w:tblPr", parent=tbl)
        val("w:tblStyle", "TableGrid", tblpr)
        el("w:tblW", {"w:w": sum(widths), "w:type": "dxa"}, tblpr)
        val("w:jc", {"center": "center", "left": "left", "right": "right"}.get(align, "center"), tblpr)
        if not borders:
            b = el("w:tblBorders", parent=tblpr)
            for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                el(f"w:{side}", {"w:val": "nil"}, b)
        val("w:tblLayout", "fixed", tblpr)
        grid = el("w:tblGrid", parent=tbl)
        for w in widths:
            el("w:gridCol", {"w:w": w}, grid)

        pending: dict[int, tuple[int, int]] = {}  # coluna -> (linhas restantes, colspan)
        for r_index, row in enumerate(rows):
            tr = el("w:tr", parent=tbl)
            is_header = r_index < header_rows
            trpr = el("w:trPr", parent=tr)
            el("w:cantSplit", parent=trpr)
            if is_header:
                el("w:tblHeader", parent=trpr)
            cells = list(row)
            col = 0
            while col < n_cols:
                if col in pending:
                    remaining, span = pending[col]
                    self._cell(tr, {"text": ""}, widths[col:col + span], vmerge="continue")
                    if remaining <= 1:
                        del pending[col]
                    else:
                        pending[col] = (remaining - 1, span)
                    col += span
                    continue
                if not cells:
                    self._cell(tr, {"text": ""}, widths[col:col + 1])
                    col += 1
                    continue
                cell = cells.pop(0)
                spec = cell if isinstance(cell, dict) else {"text": "" if cell is None else str(cell)}
                span = int(spec.get("colspan", 1))
                rowspan = int(spec.get("rowspan", 1))
                if is_header:
                    spec = {"bold": True, "align": "center",
                            **({"fill": header_fill} if header_fill else {}), **spec}
                elif cell_align and "align" not in spec:
                    col_align = cell_align if isinstance(cell_align, str) else cell_align[col]
                    if col_align:
                        spec = {**spec, "align": col_align}
                self._cell(tr, spec, widths[col:col + span], size=size,
                           vmerge="restart" if rowspan > 1 else None)
                if rowspan > 1:
                    pending[col] = (rowspan - 1, span)
                col += span
            if cells:
                raise ValueError(f"Linha {r_index + 1} tem mais células do que colunas.")
        if source:
            self.paragraph(f"Fonte: {source}", size=max(self._doc.size - 2, 8), space_before=60, space_after=120)
        elif caption:
            self.paragraph("", space_after=120)
        return tbl

    def _cell(self, tr: etree._Element, spec: dict, widths: Sequence[int],
              vmerge: str | None = None, size: float | None = None) -> None:
        tc = el("w:tc", parent=tr)
        tcpr = el("w:tcPr", parent=tc)
        el("w:tcW", {"w:w": sum(widths), "w:type": "dxa"}, tcpr)
        if len(widths) > 1:
            val("w:gridSpan", len(widths), tcpr)
        if vmerge:
            el("w:vMerge", {"w:val": "restart" if vmerge == "restart" else None}, tcpr)
        if spec.get("fill"):
            el("w:shd", {"w:val": "clear", "w:color": "auto", "w:fill": spec["fill"].lstrip("#")}, tcpr)
        val("w:vAlign", spec.get("valign", "center"), tcpr)
        run_kw = {k: spec[k] for k in ("bold", "italic", "color", "font") if k in spec}
        if size or spec.get("size"):
            run_kw["size"] = spec.get("size", size)
        cell = Container(tc, self._part, self._doc)
        text = str(spec.get("text", ""))
        for line in text.split("\n"):
            cell.paragraph(line, align=spec.get("align"), markup=bool(spec.get("markup")), **run_kw)


@dataclass
class _Media:
    files: dict[str, bytes] = field(default_factory=dict)


class Document(Container):
    """Documento DOCX montado do zero.

    Exemplo::

        doc = Document(font="Arial", size=12)
        doc.heading("1. Introdução")
        doc.paragraph("Texto justificado.", align="justify", first_line=cm(1.25))
        doc.save("saida.docx")
    """

    def __init__(self, font: str = "Arial", size: float = 12, lang: str = "pt-BR",
                 page: PageSize = A4, margins: Margins = Margins(),
                 heading_font: str | None = None, heading_color: str | None = None,
                 title: str = "", author: str = "", subject: str = "", keywords: str = "",
                 figure_label: str = "Figura", table_label: str = "Tabela"):
        self.font, self.size, self.lang = font, size, lang
        self.page, self.margins = page, margins
        self.heading_font, self.heading_color = heading_font, heading_color
        self.meta = {"title": title, "author": author, "subject": subject, "keywords": keywords}
        self.figure_label, self.table_label = figure_label, table_label
        self._root = el("w:document")
        body = el("w:body", parent=self._root)
        part = _Part(self, "document")
        for rtype in ("styles", "settings", "numbering"):
            part.add_rel(rtype, f"{rtype}.xml")
        super().__init__(body, part, self)
        self._doc_part = part
        self._media = _Media()
        self._lists: list[tuple[int, str]] = []
        self._seq: dict[str, int] = {}
        self._drawing_id = 0
        self._headers: dict[str, tuple[_Part, etree._Element]] = {}
        self._footers: dict[str, tuple[_Part, etree._Element]] = {}

    # ----------------------------------------------------------- utilidades
    @property
    def text_width(self) -> int:
        return self.page.width - self.margins.left - self.margins.right

    def _new_list(self, kind: str) -> int:
        if kind not in ("bullet", "decimal", "lowerLetter"):
            raise ValueError("Tipo de lista deve ser 'bullet', 'decimal' ou 'lowerLetter'.")
        num_id = len(self._lists) + 1
        self._lists.append((num_id, kind))
        return num_id

    def _next_seq(self, label: str) -> int:
        self._seq[label] = self._seq.get(label, 0) + 1
        return self._seq[label]

    def _add_media(self, data: bytes, ext: str) -> str:
        for name, existing in self._media.files.items():
            if existing == data:
                return f"media/{name}"
        name = f"image{len(self._media.files) + 1}.{ext}"
        self._media.files[name] = data
        return f"media/{name}"

    def _drawing(self, rid: str, cx: int, cy: int, description: str) -> etree._Element:
        self._drawing_id += 1
        did = self._drawing_id
        drawing = el("w:drawing")
        # atributos sem prefixo: DrawingML não os qualifica com namespace
        inline = el("wp:inline", {"distT": 0, "distB": 0, "distL": 0, "distR": 0}, drawing)
        el("wp:extent", {"cx": cx, "cy": cy}, inline)
        el("wp:effectExtent", {"l": 0, "t": 0, "r": 0, "b": 0}, inline)
        el("wp:docPr", {"id": did, "name": f"Imagem {did}", "descr": description}, inline)
        frame = el("wp:cNvGraphicFramePr", parent=inline)
        el("a:graphicFrameLocks", {"noChangeAspect": 1}, frame)
        graphic = el("a:graphic", parent=inline)
        gdata = el("a:graphicData",
                   {"uri": "http://schemas.openxmlformats.org/drawingml/2006/picture"}, graphic)
        pic = el("pic:pic", parent=gdata)
        nv = el("pic:nvPicPr", parent=pic)
        el("pic:cNvPr", {"id": did, "name": f"image{did}"}, nv)
        el("pic:cNvPicPr", parent=nv)
        fill = el("pic:blipFill", parent=pic)
        el("a:blip", {"r:embed": rid}, fill)
        el("a:fillRect", parent=el("a:stretch", parent=fill))
        sppr = el("pic:spPr", parent=pic)
        xfrm = el("a:xfrm", parent=sppr)
        el("a:off", {"x": 0, "y": 0}, xfrm)
        el("a:ext", {"cx": cx, "cy": cy}, xfrm)
        geom = el("a:prstGeom", {"prst": "rect"}, sppr)
        el("a:avLst", parent=geom)
        return drawing

    # ----------------------------------------------- cabeçalho e rodapé
    def header(self, kind: str = "default") -> Container:
        """Retorna o cabeçalho (criando-o) para receber parágrafos, tabelas ou logo."""
        return self._hf(self._headers, "header", kind)

    def footer(self, kind: str = "default") -> Container:
        return self._hf(self._footers, "footer", kind)

    def _hf(self, store: dict, tag: str, kind: str) -> Container:
        if kind not in ("default", "first"):
            raise ValueError("kind deve ser 'default' ou 'first'.")
        if kind not in store:
            root = el(f"w:{'hdr' if tag == 'header' else 'ftr'}")
            store[kind] = (_Part(self, f"{tag}{len(self._headers) + len(self._footers) + 1}"), root)
        part, root = store[kind]
        return Container(root, part, self)

    def page_numbers(self, template: str = "Página {PAGE} de {NUMPAGES}", align: str = "right",
                     size: float | None = None) -> Paragraph:
        """Atalho: insere numeração de página no rodapé padrão."""
        footer = self.footer()
        p = footer.paragraph(align=align)
        fmt = {"size": size} if size else {}
        for piece in re.split(r"(\{PAGE\}|\{NUMPAGES\})", template):
            if piece == "{PAGE}":
                p.add_field("PAGE", "1", **fmt)
            elif piece == "{NUMPAGES}":
                p.add_field("NUMPAGES", "1", **fmt)
            elif piece:
                p.add_run(piece, **fmt)
        return p

    def toc(self, levels: str = "1-3", title: str | None = "SUMÁRIO") -> None:
        """Sumário automático (atualizado pelo Word ao abrir o arquivo)."""
        if title:
            self.paragraph(title, style="Title")
        p = self.paragraph()
        fld = el("w:fldSimple", {"w:instr": f' TOC \\o "{levels}" \\h \\z \\u '}, p.element)
        el("w:t", parent=el("w:r", parent=fld),
           text="Atualize o campo (F9) para gerar o sumário.")
        self._update_fields = True

    # ---------------------------------------------------------------- salvar
    def _sect_pr(self, ids: dict[str, str]) -> etree._Element:
        sect = el("w:sectPr")
        for kind, (rid_h, rid_f) in ids.items():
            if rid_h:
                el("w:headerReference", {"w:type": kind, "r:id": rid_h}, sect)
            if rid_f:
                el("w:footerReference", {"w:type": kind, "r:id": rid_f}, sect)
        el("w:pgSz", {"w:w": self.page.width, "w:h": self.page.height,
                      "w:orient": "landscape" if self.page.width > self.page.height else None}, sect)
        m = self.margins
        el("w:pgMar", {"w:top": m.top, "w:right": m.right, "w:bottom": m.bottom, "w:left": m.left,
                       "w:header": m.header, "w:footer": m.footer, "w:gutter": 0}, sect)
        el("w:cols", {"w:space": 708}, sect)
        if "first" in self._headers or "first" in self._footers:
            el("w:titlePg", parent=sect)
        return sect

    def to_bytes(self) -> bytes:
        import io

        buffer = io.BytesIO()
        self.save(buffer)
        return buffer.getvalue()

    def save(self, target) -> None:
        part = self._doc_part
        overrides = {"/word/document.xml": parts.CONTENT_TYPES["document"],
                     "/word/styles.xml": parts.CONTENT_TYPES["styles"],
                     "/word/settings.xml": parts.CONTENT_TYPES["settings"],
                     "/word/numbering.xml": parts.CONTENT_TYPES["numbering"],
                     "/docProps/core.xml": parts.CONTENT_TYPES["core"],
                     "/docProps/app.xml": parts.CONTENT_TYPES["app"]}
        files: dict[str, bytes] = {}
        ids: dict[str, list] = {}
        for tag, store in (("header", self._headers), ("footer", self._footers)):
            for kind, (hf_part, root) in store.items():
                if len(root) == 0:
                    el("w:p", parent=root)
                name = f"{hf_part.name}.xml"
                rid = part.add_rel(tag, name)
                ids.setdefault(kind, [None, None])[0 if tag == "header" else 1] = rid
                files[f"word/{name}"] = tostring(root)
                overrides[f"/word/{name}"] = parts.CONTENT_TYPES[tag]
                if hf_part.rels:
                    files[f"word/_rels/{name}.rels"] = parts.relationships(hf_part.rels)

        body = self._root.find(qn("w:body"))
        for old in body.findall(qn("w:sectPr")):
            body.remove(old)
        body.append(self._sect_pr({k: tuple(v) for k, v in ids.items()}))

        files["word/numbering.xml"] = parts.numbering(self._lists)

        settings_xml = parts.settings(self.lang)
        if getattr(self, "_update_fields", False):
            settings_xml = settings_xml.replace(
                b"<w:defaultTabStop", b'<w:updateFields w:val="true"/><w:defaultTabStop')

        files.update({
            "[Content_Types].xml": parts.content_types(overrides),
            "_rels/.rels": parts.relationships([
                ("rId1", "officeDocument", "word/document.xml", False),
                ("rId2", "core", "docProps/core.xml", False),
                ("rId3", "app", "docProps/app.xml", False)]),
            "docProps/core.xml": parts.core(lang=self.lang, **self.meta),
            "docProps/app.xml": parts.app(),
            "word/document.xml": tostring(self._root),
            "word/_rels/document.xml.rels": parts.relationships(part.rels),
            "word/styles.xml": parts.styles(self.font, self.size, self.lang,
                                            self.heading_font, self.heading_color),
            "word/settings.xml": settings_xml,
        })
        for name, data in self._media.files.items():
            files[f"word/media/{name}"] = data

        order = ["[Content_Types].xml", "_rels/.rels"]
        with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zf:
            for name in order + sorted(n for n in files if n not in order):
                zf.writestr(name, files[name])
