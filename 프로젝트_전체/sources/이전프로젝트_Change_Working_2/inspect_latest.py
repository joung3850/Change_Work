from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
d=Document(r'C:\Project\Change_Working\current_report_PSI_위험물반영 (1).docx')
active=False
for el in d.element.body:
    if el.tag.endswith('}p'):
        p=Paragraph(el,d._body)
        if p.text.startswith('Ⅱ.'): active=True
        if p.text.startswith('Ⅲ.'): active=False
        if active: print('P', p.style.name, repr(p.text))
    elif active and el.tag.endswith('}tbl'):
        print('TABLE',[[c.text for c in r.cells] for r in Table(el,d._body).rows])
