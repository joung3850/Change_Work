from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
d=Document('교육영업부_주요업무_통합_공란개선.docx')
for e in d.element.body:
    if e.tag.endswith('}p'):
        p=Paragraph(e,d._body)
        if p.text.strip(): print(p.style.name, repr(p.text))
    elif e.tag.endswith('}tbl'):
        print('TABLE',[[c.text for c in r.cells] for r in Table(e,d._body).rows])
