from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

doc = Document('current_report_최종수정.docx')
paragraphs = doc.paragraphs
toc_p = paragraphs[9]
for p in paragraphs[10:16]:
    p._element.getparent().remove(p._element)
for run in list(toc_p.runs):
    run._element.getparent().remove(run._element)
field = OxmlElement('w:fldSimple')
field.set(qn('w:instr'), 'TOC \\o "1-2" \\h \\z \\u')
run = OxmlElement('w:r')
txt = OxmlElement('w:t')
txt.text = '목차를 업데이트하세요.'
run.append(txt)
field.append(run)
toc_p._p.append(field)

for section in doc.sections:
    p = section.footer.paragraphs[0]
    for run in list(p.runs):
        run._element.getparent().remove(run._element)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run('시스템물류부 정현도  ·  ')
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor.from_string('70617A')
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), 'PAGE')
    p._p.append(field)

settings = doc.settings.element
update = settings.find(qn('w:updateFields'))
if update is None:
    update = OxmlElement('w:updateFields')
    settings.append(update)
update.set(qn('w:val'), 'true')
doc.save('current_report_상세목차_페이지.docx')
