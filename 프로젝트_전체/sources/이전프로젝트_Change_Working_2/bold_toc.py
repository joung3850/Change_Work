from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

doc = Document('current_report_상세목차_페이지.docx')
styles = doc.styles.element
matches = styles.xpath('./w:style[@w:styleId="TOC1"]')
if matches:
    style = matches[0]
else:
    style = OxmlElement('w:style')
    style.set(qn('w:type'), 'paragraph')
    style.set(qn('w:styleId'), 'TOC1')
    name = OxmlElement('w:name')
    name.set(qn('w:val'), 'toc 1')
    style.append(name)
    styles.append(style)
rpr = style.find(qn('w:rPr'))
if rpr is None:
    rpr = OxmlElement('w:rPr')
    style.append(rpr)
bold = rpr.find(qn('w:b'))
if bold is None:
    bold = OxmlElement('w:b')
    rpr.append(bold)
bold.set(qn('w:val'), '1')
doc.save('current_report_목차_굵은제목.docx')
