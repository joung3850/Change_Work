from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

doc=Document('교육영업부_주요업무_통합.docx')
body=False
for p in doc.paragraphs:
    if p.style.name=='Title' and '직무이동' in p.text:
        body=True
        continue
    if body:
        if p.paragraph_format.page_break_before:
            p.paragraph_format.page_break_before=False
        if p.style.name=='Normal' and p.text.strip():
            p.paragraph_format.space_after=Pt(5)
            p.paragraph_format.line_spacing=1.15
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.space_before=Pt(0)
                p.paragraph_format.space_after=Pt(0)
                p.paragraph_format.keep_with_next=False
                p.paragraph_format.line_spacing=1.1
settings=doc.settings.element
update=settings.find(qn('w:updateFields'))
if update is not None: update.set(qn('w:val'),'true')
doc.save('교육영업부_주요업무_통합_공란개선.docx')
