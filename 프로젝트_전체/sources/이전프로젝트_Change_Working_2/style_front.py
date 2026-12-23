import pypdfium2 as pdfium
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

pdf = pdfium.PdfDocument(r'C:\Project\Change_Working\sources\corporate_guide.pdf')
image = pdf[0].render(scale=4).to_pil()
w, h = image.size
image.crop((int(w*.365), int(h*.435), int(w*.635), int(h*.529))).save('milbon_logo.png')
doc = Document('current_report_표지_목차.docx')
paragraphs = doc.paragraphs
element = OxmlElement('w:p')
paragraphs[0]._p.addprevious(element)
logo = Paragraph(element, doc._body)
logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
logo.paragraph_format.space_before = Pt(42)
logo.paragraph_format.space_after = Pt(20)
logo.add_run().add_picture('milbon_logo.png', width=Inches(2.15))

purple = RGBColor.from_string('4F2865')
muted = RGBColor.from_string('70617A')
for i in range(6):
    p = paragraphs[i]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(10 if i >= 2 else 12)
    if i == 1:
        p.paragraph_format.space_after = Pt(72)
    for run in p.runs:
        run.font.color.rgb = purple if i < 2 else muted
        run.bold = i < 2
        run.font.size = Pt(23 if i == 1 else 18 if i == 0 else 12)

title = paragraphs[7]
title.paragraph_format.space_before = Pt(35)
title.paragraph_format.space_after = Pt(25)
for run in title.runs:
    run.font.color.rgb = purple
    run.font.size = Pt(24)
    run.bold = True
for p in paragraphs[8:15]:
    p.paragraph_format.space_after = Pt(16)
    p.paragraph_format.left_indent = Pt(8)
    for run in p.runs:
        run.font.color.rgb = purple
        run.font.size = Pt(12)
doc.save('current_report_밀본디자인.docx')
