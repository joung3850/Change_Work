from docx import Document

doc = Document('current_report_교육영업부_3개항목.docx')
table = doc.tables[1]
updates = {
    '클레임 및 결품 안내': (
        '위험물 검사 및 가스안전공사 협업',
        '가스안전공사와 정기검체 신고·신제품 설계단계 검사를 진행한 경험을 바탕으로 검사 일정과 제품 공급의 연계 이해'),
    '판촉물 PSI 및 부서 협업': (
        'PSI 적송 및 부서 협업',
        '판촉물·위험물 PSI 자료와 백오더·검사 일정을 확인하고 관련 부서와 협업하여 영업에 필요한 물품 공급 지원'),
}
seen = set()
for row in table.rows:
    key = row.cells[0].text
    if key in updates:
        for cell, value in zip(row.cells, updates[key]):
            p = cell.paragraphs[0]
            if p.runs:
                p.runs[0].text = value
                for run in p.runs[1:]:
                    run.text = ''
            else:
                p.add_run(value)
        seen.add(key)
assert seen == set(updates)
doc.save('current_report_PSI_위험물반영.docx')
