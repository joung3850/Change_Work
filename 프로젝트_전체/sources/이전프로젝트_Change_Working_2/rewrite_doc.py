from docx import Document

source = r'C:\Project\Change_Working\sources\current_report.docx'
target = r'C:\Users\User\Documents\ChatGPT\Change_Working 2\current_report_업무요약.docx'
doc = Document(source)
table = doc.tables[0]
items = [
    ('미용 기술 및 제품 교육', '미용 기술과 제품 특성·사용법을 익히고 고객에게 교육'),
    ('신규 거래처 개척 및 기존 거래처 관리', '잠재 살롱을 발굴하고 지속적인 방문과 소통으로 거래 확대'),
    ('제품 및 프로모션 제안', '살롱의 환경과 요구에 맞춰 제품·기술·프로모션을 제안'),
    ('대리점 협업 및 살롱 성장 지원', '대리점과 정보를 공유하고 공동 영업 및 판매 방안 지원'),
    ('시장 조사 및 영업 성과 관리', '시장·경쟁사·고객 요구를 파악하고 제품 도입과 매출 변화를 점검'),
]
for row, item in zip(table.rows[1:6], items):
    for cell, value in zip(row.cells, item):
        p = cell.paragraphs[0]
        if p.runs:
            p.runs[0].text = value
            for run in p.runs[1:]:
                run.text = ''
        else:
            p.add_run(value)
for row in list(table.rows)[6:]:
    table._tbl.remove(row._tr)
doc.save(target)
