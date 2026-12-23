from docx import Document
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

doc = Document('current_report_기여방향_3개항목.docx')
count = 0
for paragraph in list(doc.paragraphs):
    page_breaks = [x for x in paragraph._p.iter(qn('w:br')) if x.get(qn('w:type')) == 'page']
    if page_breaks and not paragraph.text.strip() and paragraph._p.getnext() is not None:
        next_element = paragraph._p.getnext()
        if next_element.tag == qn('w:p'):
            Paragraph(next_element, doc._body).paragraph_format.page_break_before = True
            paragraph._p.getparent().remove(paragraph._p)
            count += 1
doc.save('current_report_빈페이지정리.docx')
print('페이지 나누기 정리:', count)
