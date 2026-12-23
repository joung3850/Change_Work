from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.ns import qn
d=Document('교육영업부_직무이동_보고서_외국어역량반영.docx')
for n in d.element.body:
    if n.tag.endswith('}p'):
        p=Paragraph(n,d._body)
        if p.text.strip(): print('P',p.style.name,repr(p.text),'space',p.paragraph_format.space_after,'line',p.paragraph_format.line_spacing,'page',p.paragraph_format.page_break_before)
    elif n.tag.endswith('}tbl'):
        print('TABLE',[[c.text for c in r.cells] for r in Table(n,d._body).rows])
