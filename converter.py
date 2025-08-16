from markdown2 import markdown
from pptx import Presentation
from pptx.util import Inches
from fpdf import FPDF

# Conteúdo do markdown (adicione o conteúdo completo aqui, se desejar)
markdown_content = """
### Título do Conteúdo?

**Descrição** Descrevendo o conteúdo:

* Tópico 1
* Tópico 2
* Tópico 3
* Tópico 4
* Tópico 5

...
"""  # (Coloque o conteúdo completo do Markdown aqui)

# HTML
html_content = markdown(markdown_content)
with open("exemplo.html", "w", encoding="utf-8") as f:
    f.write(f"<html><body>{html_content}</body></html>")

# PDF
pdf = FPDF()
pdf.add_page()
pdf.set_font("Arial", size=12)
for line in markdown_content.split('\n'):
    if line.strip() == "---":
        pdf.cell(200, 10, txt="---", ln=True)
    elif line.startswith("#"):
        level = line.count("#")
        pdf.set_font("Arial", 'B', 16 - (level * 2))
        pdf.cell(200, 10, txt=line.strip("# ").strip(), ln=True)
    else:
        pdf.set_font("Arial", size=12)
        pdf.multi_cell(0, 10, txt=line)
pdf.output("exemplo.pdf")

# PPTX (apenas exemplo de slide inicial)
prs = Presentation()
title_slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(title_slide_layout)
title = slide.shapes.title
subtitle = slide.placehoslidelders[1]
title.text = "Título do Slide"
subtitle.text = "Subtítulo do Slide"
prs.save("exemplo.pptx")
