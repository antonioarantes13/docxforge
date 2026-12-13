"""docxforge: geração e preenchimento de DOCX diretamente em XML (lxml).

Pensado para documentos técnicos em português: idioma pt-BR por padrão,
margens ABNT, legendas numeradas "Figura N"/"Tabela N" e preenchimento de modelos
que resiste à fragmentação de runs do Word.
"""

from .document import Container, Document, Paragraph
from .spec import render
from .template import MissingKeysError, fill_template, find_placeholders, set_language
from .units import A4, LETTER, OFICIO, Margins, PageSize, cm, inch, mm, pt

__version__ = "0.1.0"

__all__ = [
    "Document", "Container", "Paragraph", "render",
    "fill_template", "find_placeholders", "set_language", "MissingKeysError",
    "A4", "LETTER", "OFICIO", "Margins", "PageSize", "cm", "mm", "pt", "inch",
]
