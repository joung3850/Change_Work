from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

doc = Document('current_report_활동계획_3개항목.docx')
first = doc.paragraphs[0]._p
headings = [p.text for p in doc.paragraphs if p.style.name == 'Heading 1']

def add(text='', size=12, bold=False, center=False, before=0, after=0):
    element = OxmlElement('w:p')
    first.addprevious(element)
    p = Paragraph(element, doc._body)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    return p

add('교육영업부 직무이동', 20, True, True, before=150, after=16)
add('희망서 및 활동계획서', 24, True, True, after=100)
add('소속  시스템물류부', 13, center=True, after=10)
add('작성자  정현도', 13, center=True, after=10)
add('희망 부서  교육영업부', 13, center=True, after=10)
add('작성일  2026년 12월 16일', 13, center=True)
add().add_run().add_break(__import__('docx').enum.text.WD_BREAK.PAGE)
add('목차', 22, True, before=35, after=28)
for heading in headings:
    add(heading, 12, after=14)
add().add_run().add_break(__import__('docx').enum.text.WD_BREAK.PAGE)
doc.save('current_report_표지_목차.docx')
