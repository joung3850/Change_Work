from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.ns import qn
d=Document('교육영업부_직무이동_보고서_서식개선.docx')
for x in d.element.body:
    if x.tag.endswith('}p'):
        p=Paragraph(x,d._body)
        br=len([e for e in x.iter(qn('w:br')) if e.get(qn('w:type'))=='page'])
        if p.paragraph_format.page_break_before or br or p.style.name.startswith('Heading'):
            print('P',repr(p.text[:70]),p.style.name,'page_before',p.paragraph_format.page_break_before,'keep',p.paragraph_format.keep_with_next,'breaks',br)
    elif x.tag.endswith('}tbl'):
        t=Table(x,d._body)
        print('TABLE',len(t.rows),'cantSplit',len(x.xpath('.//w:cantSplit')),'keepNext',len(x.xpath('.//w:keepNext')))
