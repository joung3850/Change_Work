from docx import Document

doc = Document('current_report_업무요약_수정.docx')
body = doc.element.body
children = list(body)

def replace_paragraph(paragraph, text):
    runs = paragraph.runs
    if runs:
        runs[0].text = text
        for run in runs[1:]:
            run.text = ''
    else:
        paragraph.add_run(text)

from docx.text.paragraph import Paragraph
replace_paragraph(Paragraph(children[23], body), '1. 직무이동 이전 학습 및 교육영업부 업무 이해')
replace_paragraph(Paragraph(children[24], body), '컬러스탠다드 교육 이수와 시험 90점 이상을 목표로 기초역량을 쌓고, 교육영업부의 실제 업무를 능동적으로 이해하겠습니다.')
table = doc.tables[2]
items = [
    ('교육 이수 및 시험 준비', '교육 일정 확인 후 수강하고 교재 복습 및 예상문제 풀이', '교육 이수 및 90점 이상'),
    ('컬러 기초 및 제품 학습', '모발 구조·색채학·염색 원리와 제품별 특성 학습', '기초 이론과 제품 이해'),
    ('자기평가 및 보완', '학습 내용을 설명하고 부족한 부분은 질문과 반복 학습으로 보완', '이해도 향상'),
    ('업무 조사 및 선임 면담', '영업·강의·고객관리 방식과 필요 역량 및 초기 적응 방법 파악', '직무 이해 확대'),
    ('현장 및 교육 참관', '회사 허가를 받아 살롱 방문·교육을 참관하고 고객 요구와 제안 과정을 기록·분석', '현장 이해 및 개선 과제 확인'),
]
for row, values in zip(table.rows[1:6], items):
    for cell, value in zip(row.cells, values):
        replace_paragraph(cell.paragraphs[0], value)
for row in list(table.rows)[6:]:
    table._tbl.remove(row._tr)
for element in children[26:33]:
    body.remove(element)
for p in doc.paragraphs:
    if p.text.startswith('Ⅳ.'):
        break
    for old, new in [('3. 직무이동 이후:', '2. 직무이동 이후:'), ('4. 컬러강사로서의', '3. 컬러강사로서의'), ('5. 현장 영업 및', '4. 현장 영업 및'), ('6. 단계별 활동', '5. 단계별 활동')]:
        if p.text.startswith(old):
            replace_paragraph(p, p.text.replace(old, new, 1))
            break
doc.save('current_report_추가반영.docx')
