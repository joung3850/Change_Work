from docx import Document

doc = Document('current_report_직무이동_전후_활동계획.docx')
table = doc.tables[1]
rows = [
    ('대리점 발주 및 살롱 등록', '신규 살롱의 제품 도입과 대리점 주문·출고가 원활히 이어지도록 협업'),
    ('클레임 및 결품 안내', '추가 주문과 결품을 사전에 공유하고 문의·문제에 대응하여 고객 신뢰 유지'),
    ('대리점 매출 취합', '담당 팀의 매출과 거래처별 판매 현황을 확인하여 영업활동에 활용'),
    ('판촉물 PSI 및 부서 협업', '판촉물 수량과 수요를 파악하고 관련 부서와 협업하여 영업활동 지원'),
    ('재고실사 및 부족품 발주', '재고 현황과 부족품을 확인하여 제품·판촉물 공급 상황을 고려한 고객 대응'),
]
for row, values in zip(table.rows[1:6], rows):
    for cell, value in zip(row.cells, values):
        p = cell.paragraphs[0]
        if p.runs:
            p.runs[0].text = value
            for run in p.runs[1:]:
                run.text = ''
        else:
            p.add_run(value)
for row in list(table.rows)[6:]:
    table._tbl.remove(row._tr)
doc.save('current_report_목표챌린지_반영.docx')
