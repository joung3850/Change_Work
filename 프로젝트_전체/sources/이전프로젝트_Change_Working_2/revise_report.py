from docx import Document

doc = Document('current_report_밀본디자인.docx')

def set_text(p, text):
    if p.runs:
        p.runs[0].text = text
        for run in p.runs[1:]:
            run.text = ''
    else:
        p.add_run(text)

def replace_across_runs(p, old, new):
    while old in p.text:
        start = p.text.index(old)
        end = start + len(old)
        offset = 0
        for run in p.runs:
            text = run.text
            a, b = offset, offset + len(text)
            if a <= start < b:
                run.text = text[:start-a] + new + text[min(end,b)-a:]
            elif start < b and end > a:
                run.text = text[min(end-a,len(text)):]
            offset = b

paragraphs = list(doc.paragraphs)
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            paragraphs.extend(cell.paragraphs)
for section in doc.sections:
    paragraphs.extend(section.header.paragraphs)
    paragraphs.extend(section.footer.paragraphs)
for p in paragraphs:
    replace_across_runs(p, '당사의', '밀본코리아의')
    replace_across_runs(p, '당사', '밀본')

for i, p in enumerate(doc.paragraphs):
    if p.text == '6. 일본어 및 글로벌 기업 근무 경험의 활용':
        set_text(p, '6. 밀본코리아 일본어 업무 경험의 활용')
        set_text(doc.paragraphs[i+1], '밀본코리아에서 일본 측과 이메일로 소통하고 본사 임직원에게 업무 프로세스를 설명하며 통역을 지원한 경험이 있습니다. 이러한 경험과 일본어 역량을 활용하여 일본 본사의 제품자료와 기술자료를 학습하고 제품에 대한 이해를 넓히겠습니다.')
        break
else:
    raise ValueError('Target section not found')

table = doc.tables[8]
items = [
    ('업무 목적 및 원리 이해', '제품과 기술의 목적·원리를 이해하고 복습과 피드백으로 학습 수준 점검'),
    ('사전 준비 및 정확성 확보', '강의·방문·제품 제안 전 준비사항을 확인하고 업무 과정과 결과를 기록·점검'),
    ('질문 및 정보 공유', '불명확한 사항은 적극적으로 확인하고 고객 문의와 문제를 관련 담당자에게 신속히 공유'),
]
for row, item in zip(table.rows[1:4], items):
    for cell, value in zip(row.cells, item):
        set_text(cell.paragraphs[0], value)
for row in list(table.rows)[4:]:
    table._tbl.remove(row._tr)
doc.save('current_report_최종수정.docx')
