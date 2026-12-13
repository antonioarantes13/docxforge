# docxforge

Geração e preenchimento de documentos **DOCX diretamente em XML** (lxml), com padrões brasileiros prontos: idioma de revisão **pt-BR**, margens **ABNT**, legendas numeradas **"Figura N" / "Tabela N"** e preenchimento de modelos que **não quebra quando o Word fragmenta o texto em vários runs**.

> *English summary:* a small, dependency-light (only `lxml`) library to build `.docx` files from scratch at the OOXML level, render them from JSON specs, and fill `{{placeholders}}` in existing Word templates even when Word splits them across runs. Defaults target Brazilian technical documents (pt-BR proofing language, ABNT margins), but everything is configurable.

## Por que existe

- **Modelos que não preenchem.** O Word divide `{{processo}}` em vários `<w:r>` por causa de revisão ortográfica e histórico de edição. Busca run a run não encontra o marcador. O `docxforge` remonta o texto do parágrafo, localiza o marcador e devolve a substituição aos runs, preservando a formatação.
- **Arquivos em inglês.** Documentos gerados por bibliotecas comuns abrem com revisão em inglês e o texto fica todo sublinhado. Aqui o padrão é `pt-BR` em `docDefaults`, `themeFontLang` e propriedades do arquivo; `set_language()` corrige qualquer DOCX existente.
- **Controle do XML.** Os filhos de `<w:pPr>` e `<w:rPr>` são emitidos na ordem exigida pelo schema OOXML, evitando a mensagem "o Word encontrou conteúdo ilegível".
- **Separação dados ⇌ motor.** O conteúdo pode vir de um JSON (escrito à mão, por script, planilha ou LLM) e o motor renderiza.

## Instalação

```bash
pip install git+https://github.com/antonioarantes13/docxforge.git
```

Requer Python 3.9+ e `lxml`.

## Uso rápido

```python
from docxforge import Document, cm

doc = Document(font="Arial", size=12, title="Relatório Técnico", author="Fulano")
doc.header().paragraph("EMPRESA EXEMPLO", bold=True, align="center")
doc.page_numbers("Página {PAGE} de {NUMPAGES}")

doc.title("RELATÓRIO TÉCNICO")
doc.heading("1. Objeto", level=1)
doc.paragraph(
    "Análise do **sistema de freios** do veículo, conforme *procedimento interno*.",
    markup=True, align="justify", first_line=cm(1.25), line=1.5,
)
doc.numbered_list(["Vistoria", "Ensaios", ["Ensaio de frenagem", "Ensaio de aderência"]])
doc.table(
    [["Item", "Valor"], ["Desaceleração média", "6,2 m/s²"], ["Distância", "24,8 m"]],
    widths=[cm(10), cm(6)], caption="Resultados", source="Ensaio de campo",
    cell_align=[None, "center"],
)
doc.image("foto.jpg", width=cm(15), caption="Vista geral do veículo")
doc.save("relatorio.docx")
```

### A partir de JSON

```json
{
  "settings": {"font": "Arial", "size": 12, "margins_cm": [3, 2, 2, 3]},
  "page_numbers": "Página {PAGE} de {NUMPAGES}",
  "body": [
    {"type": "title", "text": "RELATÓRIO"},
    {"type": "heading", "text": "1. Objeto"},
    {"type": "paragraph", "text": "Texto com **negrito**.", "align": "justify", "first_line_cm": 1.25},
    {"type": "table", "rows": [["A", "B"], ["1", "2"]], "widths_cm": [8, 8], "caption": "Resumo"},
    {"type": "image", "path": "foto.png", "width_cm": 15, "caption": "Vista geral"}
  ]
}
```

```python
from docxforge import render
render("relatorio.json", "relatorio.docx")
```

Tipos de bloco: `title`, `heading`, `paragraph`, `quote`, `bullets`, `numbered`, `table`, `image`, `page_break`, `toc`. Chaves terminadas em `_cm` ou `_pt` são convertidas automaticamente.

### Preencher um modelo existente

```python
from docxforge import fill_template, find_placeholders

print(find_placeholders("modelo.docx"))        # ['processo', 'autor.nome', ...]
result = fill_template("modelo.docx", "saida.docx", {
    "processo": "5000000-00.2026.8.09.0051",
    "autor": {"nome": "Fulano de Tal"},         # chaves aninhadas: {{autor.nome}}
    "endereco": "Rua A, 10\nGoiânia - GO",      # \n vira quebra de linha
}, strict=False)
print(result)  # {'replaced': 3, 'missing': []}
```

Funciona em corpo, cabeçalhos, rodapés, notas de rodapé e notas finais. Com `strict=True`, falha antes de gravar se algum marcador ficar sem valor.

### Corrigir o idioma de qualquer DOCX

```python
from docxforge import set_language
set_language("entrada.docx", "saida.docx", "pt-BR")
```

### Linha de comando

```bash
docxforge render relatorio.json relatorio.docx
docxforge placeholders modelo.docx
docxforge fill modelo.docx dados.json saida.docx --strict
docxforge lang entrada.docx saida.docx --lang pt-BR
```

## Recursos

| Recurso | API |
| --- | --- |
| Parágrafos com recuo, entrelinhas, alinhamento, quebra controlada | `paragraph(...)` |
| Negrito/itálico inline | `paragraph(text, markup=True)` |
| Títulos com nível de estrutura (aparecem no sumário/navegação) | `heading(text, level)` |
| Citação longa recuada (ABNT) | `quote(text)` |
| Listas com marcadores e numeradas, aninhadas, numeração reiniciada | `bullet_list`, `numbered_list` |
| Tabelas com mesclagem horizontal/vertical, cabeçalho repetido, legenda e fonte | `table(...)` |
| Imagens PNG/JPEG/GIF com escala automática e legenda numerada | `image(...)` |
| Cabeçalho/rodapé (inclusive com logo), primeira página distinta | `header()`, `footer()`, `kind="first"` |
| Numeração de páginas | `page_numbers("Página {PAGE} de {NUMPAGES}")` |
| Sumário automático | `toc()` |
| Hiperlinks e campos do Word | `Paragraph.add_link`, `Paragraph.add_field` |
| Papel A4, Carta, Ofício, paisagem | `page=A4.landscape()` |

## Desenvolvimento

```bash
pip install -e ".[dev]"
pytest
```

## Licença

MIT.
