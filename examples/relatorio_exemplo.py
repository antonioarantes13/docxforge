"""Gera um relatório técnico de exemplo com todos os recursos principais.

Uso: python examples/relatorio_exemplo.py [foto.png|foto.jpg]
"""

import sys
from pathlib import Path

from docxforge import Document, cm, pt

out_dir = Path(__file__).parent
doc = Document(font="Arial", size=12, title="Relatório Técnico de Exemplo",
               author="docxforge", heading_color="1F3864")

header = doc.header()
header.paragraph("EMPRESA EXEMPLO ENGENHARIA", bold=True, align="center", size=10)
header.paragraph("Relatório Técnico n.º 001/2026", align="center", size=9, color="595959")
doc.page_numbers("Página {PAGE} de {NUMPAGES}", size=9)

doc.title("RELATÓRIO TÉCNICO")
doc.paragraph("Avaliação de sistema de frenagem", align="center", italic=True, space_after=pt(18))

doc.heading("1. Objeto")
doc.paragraph(
    "Este relatório apresenta a avaliação do **sistema de frenagem** de um veículo de passeio, "
    "com base em vistoria e em ensaio de desaceleração em pista seca. O texto usa recuo de "
    "primeira linha de 1,25 cm e entrelinhas de 1,5, conforme prática usual em documentos "
    "técnicos brasileiros.",
    markup=True, align="justify", first_line=cm(1.25), line=1.5, space_after=pt(6))

doc.heading("2. Metodologia")
doc.numbered_list([
    "Inspeção visual dos componentes de freio.",
    "Medição da espessura das pastilhas e dos discos.",
    ["Eixo dianteiro", "Eixo traseiro"],
    "Ensaio de desaceleração a 60 km/h.",
], align="justify")

doc.heading("2.1 Referências", level=2)
doc.quote("Citação longa recuada a 4 cm, em fonte menor, para transcrição de trechos "
          "normativos ou bibliográficos com mais de três linhas.")

doc.heading("3. Resultados")
doc.table(
    [["Parâmetro", "Medido", "Referência"],
     ["Espessura da pastilha (mm)", "3,1", "≥ 3,0"],
     ["Desaceleração média (m/s²)", "6,2", {"text": "≥ 5,8", "bold": True}],
     [{"text": "Situação geral", "colspan": 2, "fill": "E2EFDA"}, "Conforme"]],
    widths=[cm(8), cm(4), cm(4)], caption="Resultados das medições",
    source="Ensaio de campo", cell_align=[None, "center", "center"], size=11)

if len(sys.argv) > 1:
    doc.image(sys.argv[1], width=cm(12), caption="Vista geral do conjunto de freio")

doc.heading("4. Conclusão")
doc.paragraph("O sistema de frenagem atende aos valores de referência adotados.",
              align="justify", first_line=cm(1.25), line=1.5)
p = doc.paragraph("Mais informações: ", align="left")
p.add_link("documentação do formato OOXML", "https://learn.microsoft.com/office/open-xml/")

target = out_dir / "relatorio_exemplo.docx"
doc.save(target)
print(f"Gerado: {target}")
