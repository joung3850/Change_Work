from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
d=Document('current_report_빈페이지정리.docx')
active=False
for el in d.element.body:
    if el.tag.endswith('}p'):
        p=Paragraph(el,d._body)
        if p.text.startswith('Ⅲ. 직무이동을 위한'): active=True
        if p.text.startswith('Ⅳ. 시스템물류부'): active=False
        if active: print('P', p.style.name, repr(p.text))
    elif active and el.tag.endswith('}tbl'):
        print('TABLE',[[c.text for c in r.cells] for r in Table(el,d._body).rows])
