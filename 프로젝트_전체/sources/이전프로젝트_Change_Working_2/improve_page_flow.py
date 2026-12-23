from docx import Document
from docx.shared import Pt

source = '교육영업부_직무이동_보고서_서식개선.docx'
doc = Document(source)
targets = {'2. 교육영업부의 주요 업무에 대한 이해', 'Ⅲ. 직무이동을 위한 본인의 활동계획'}
found = set()
for p in doc.paragraphs:
    if p.text in targets:
        p.paragraph_format.page_break_before = False
        found.add(p.text)
assert found == targets

for p in doc.paragraphs:
    if p.style.name == 'Normal' and p.text.strip():
        p.paragraph_format.widow_control = True
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.keep_with_next = False
doc.save('교육영업부_직무이동_보고서_공란개선.docx')
