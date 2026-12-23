from copy import deepcopy
from docx import Document
from docx.text.paragraph import Paragraph

doc = Document('current_report_목차_굵은제목.docx')
body = doc.element.body
nodes = list(body)
def text(node):
    return Paragraph(node, doc._body).text if node.tag.endswith('}p') else ''
start = next(i for i, n in enumerate(nodes) if text(n).startswith('Ⅳ. 시스템물류부 경험'))
end = next(i for i, n in enumerate(nodes) if i > start and text(n).startswith('Ⅴ. 기존 업무'))
heading_template = next(n for n in nodes[start+1:end] if n.tag.endswith('}p') and Paragraph(n, doc._body).style.name == 'Heading 2')
body_template = next(n for n in nodes[start+1:end] if n.tag.endswith('}p') and Paragraph(n, doc._body).style.name == 'Normal' and text(n))
content = [
    ('1. 제품 공급과 거래처 관리 경험', '밀본코리아에서 제품 발주·재고 관리, 신규 살롱 등록 및 계약, 스타터키트 준비와 고객 문의 대응을 수행하였습니다. 제품 공급과 거래 흐름을 이해하고 결품·대체출고에 대응한 경험을 바탕으로 고객의 제품 도입을 지원하고 관련 부서와 협업하겠습니다.'),
    ('2. 판매 분석과 교육·영업 지원 경험', '신규 살롱 및 브랜드별 매출자료를 분석하고 교육 물품, 대리점 샘플과 판촉물을 지원하였습니다. 이 경험을 활용하여 거래처별 판매 현황과 제품 반응을 파악하고 교육 및 영업활동에 필요한 물품을 체계적으로 준비하겠습니다.'),
    ('3. 일본어 소통과 본사 협업 경험', '밀본코리아에서 일본 측과 이메일로 소통하고 본사 임직원에게 업무 프로세스를 설명하며 통역을 지원하였습니다. 일본어 역량을 활용하여 본사의 제품·기술자료를 학습하고 제품 이해도를 높이겠습니다.'),
]
for node in nodes[start+1:end]:
    body.remove(node)
anchor = nodes[end]
for title, detail in content:
    for template, value in ((heading_template, title), (body_template, detail)):
        node = deepcopy(template)
        p = Paragraph(node, doc._body)
        if p.runs:
            p.runs[0].text = value
            for run in p.runs[1:]:
                run.text = ''
        else:
            p.add_run(value)
        anchor.addprevious(node)
doc.save('current_report_4장_3개항목.docx')
