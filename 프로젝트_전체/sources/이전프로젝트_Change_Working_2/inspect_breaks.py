from docx import Document
from docx.oxml.ns import qn
d=Document('current_report_기여방향_3개항목.docx')
print('sections', len(d.sections))
for i,p in enumerate(d.paragraphs):
    breaks=[x.get(qn('w:type')) for x in p._p.iter(qn('w:br'))]
    if not p.text or breaks or p.paragraph_format.page_break_before:
        print(i, repr(p.text[:70]), 'breaks', breaks, 'page_before',p.paragraph_format.page_break_before, 'section', bool(p._p.xpath('./w:pPr/w:sectPr')))
