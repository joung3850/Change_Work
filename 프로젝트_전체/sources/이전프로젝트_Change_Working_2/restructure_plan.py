from copy import deepcopy
from docx import Document
from docx.text.paragraph import Paragraph

doc = Document('current_report_빈페이지정리.docx')
def set_text(p, value):
    if p.runs:
        p.runs[0].text = value
        for run in p.runs[1:]:
            run.text = ''
    else:
        p.add_run(value)

before = [
    ('컬러 교육 및 시험 준비', '컬러 기초와 제품 특성을 학습하고 교육 수강·복습·예상문제 풀이', '교육 이수 및 시험 90점 이상'),
    ('직무 조사 및 강의 준비', '선임 강사 면담과 교육자료 분석을 통해 직무·강의 구성·필요 역량을 파악하고 학습 내용을 설명하는 연습', '직무 및 기초 강의 역량 이해'),
    ('현장 및 교육 참관', '회사 허가를 받아 살롱 방문과 교육을 참관하고 고객 요구·제품 제안·질문 대응 방식을 기록', '현장 영업 및 교육 이해'),
]
after = [
    ('미용 기술 및 제품 전문성', '미용사(일반) 자격증과 미용 기본기를 익히고 컬러 원리·밀본 제품을 학습하며 실습과 피드백으로 역량 점검'),
    ('컬러강사 강의 역량', '교육자료를 분석하고 모의 강의·기술 시연과 예상 질문 대응을 연습하여 정확성과 전달력 개선'),
    ('현장 영업 및 고객 개척', '살롱의 요구에 맞춰 제품·기술을 제안하고 기존 고객 관리, 대리점 협업 및 영업 성과 점검'),
]
for table, rows in [(doc.tables[2], before), (doc.tables[3], after)]:
    for row, values in zip(table.rows[1:], rows):
        for cell, value in zip(row.cells, values):
            set_text(cell.paragraphs[0], value)

body = doc.element.body
nodes = list(body)
table_node = doc.tables[3]._tbl
start = nodes.index(table_node)
end = next(i for i, n in enumerate(nodes) if i > start and n.tag.endswith('}p') and Paragraph(n, doc._body).text.startswith('Ⅳ. 시스템물류부'))
template = next(n for n in nodes[start+1:end] if n.tag.endswith('}p') and Paragraph(n, doc._body).text.startswith('세부적인 교육기간'))
summary = deepcopy(template)
set_text(Paragraph(summary, doc._body), '직무이동 이후에는 자격증과 전문기술을 익힌 뒤 모의 강의와 현장 동행을 거쳐 교육영업 활동으로 역량을 넓히겠습니다. 교육 일정은 회사와 교육영업부의 운영방침에 맞추고, 학습과 활동 결과를 점검하여 부족한 부분을 보완하겠습니다.')
for n in nodes[start+1:end]:
    body.remove(n)
nodes[end].addprevious(summary)
doc.save('current_report_직무이동_전후_활동계획.docx')
