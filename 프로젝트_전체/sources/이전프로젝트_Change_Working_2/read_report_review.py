from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
d=Document('current_report_PSI_위험물반영.docx')
for x in d.element.body:
    if x.tag.endswith('}p'):
        p=Paragraph(x,d._body)
        if p.text.strip(): print('P',p.text.replace('\n',' / '))
    elif x.tag.endswith('}tbl'):
        print('TABLE')
        for row in Table(x,d._body).rows:
            print(' | '.join(c.text.replace('\n',' / ') for c in row.cells))
