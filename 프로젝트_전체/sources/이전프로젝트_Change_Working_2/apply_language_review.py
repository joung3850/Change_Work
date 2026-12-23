from docx import Document

doc = Document('교육영업부_직무이동_보고서_외국어역량반영.docx')

def replace_text(p, before, after):
    if before not in p.text:
        return False
    start = p.text.index(before)
    end = start + len(before)
    offset = 0
    for run in p.runs:
        original = run.text
        a, b = offset, offset + len(original)
        if a <= start < b:
            run.text = original[:start-a] + after + original[min(end,b)-a:]
        elif start < b and end > a:
            run.text = original[min(end-a,len(original)):]
        offset = b
    return True

changes = [
    ('PSI 및 대리점 발주관리', 'PSI 및 대리점 발주 관리'),
    ('신규 살롱 등록 및 매출자료 취합', '신규 살롱 등록 및 매출 자료 취합'),
    ('기존 강사 면담', '교육영업부 강사 면담'),
    ('컬러 원리·밀본 제품을 학습하며', '컬러 원리와 밀본 제품을 학습하고'),
    ('관련 부서와 공급 일정을 확인', '관련 부서와 검사 및 공급 일정을 확인'),
    ('체류경험을 기반으로', '현지 체류 경험을 바탕으로'),
    ('본사의 제품·기술자료', '일본 본사의 제품·기술자료'),
    ('영어 또한 업무 소통과 해외 고객 응대가 가능하며, 지속적으로 발전시켜 필요한 표현과 제품 지식을 보완하겠습니다.', '영어는 초중급 비즈니스 수준으로 기본적인 업무 소통과 해외 고객 응대를 지원하고, 필요한 표현과 제품 지식을 지속적으로 보완하겠습니다.'),
    ('현장의 제품 수요와 시장 반응을 관련 부서와 공유하고, 외국어 역량을 활용해 해외 출장·행사와 고객 응대를 지원하겠습니다.', '현장의 제품 수요와 시장 반응을 관련 부서와 공유하여 영업활동과 제품 공급을 연결하고 고객 대응력을 높이겠습니다.'),
    ('직무이동이 결정되면 초기 3개월에는 제품·컬러 교육과 선임자 동행을 중심으로 업무를 익히고, 이후 3개월에는 자격증 학습과 실습, 모의 강의를 병행하는 것을 목표로 하겠습니다.', '직무이동이 결정되면 초기 3개월에는 제품·컬러 교육과 선임자 동행을 중심으로 업무를 익히면서 자격증 학습을 병행하겠습니다. 이후 3개월에는 실습과 모의 강의를 확대하는 것을 목표로 하겠습니다.'),
]
paragraphs = list(doc.paragraphs)
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            paragraphs.extend(cell.paragraphs)
for old, new in changes:
    hits = sum(replace_text(p, old, new) for p in paragraphs)
    assert hits == 1, (old, hits)

doc.save('교육영업부_직무이동_보고서_문맥수정.docx')
