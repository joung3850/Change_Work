from docx import Document
from docx.text.paragraph import Paragraph

doc = Document('current_report_4장_3개항목.docx')
body = doc.element.body
nodes = list(body)
def text(node):
    return Paragraph(node, doc._body).text if node.tag.endswith('}p') else ''
def set_text(p, value):
    if p.runs:
        p.runs[0].text = value
        for run in p.runs[1:]:
            run.text = ''
    else:
        p.add_run(value)

start = next(i for i, n in enumerate(nodes) if text(n).startswith('Ⅴ. 기존 업무 수행'))
end = next(i for i, n in enumerate(nodes) if i > start and text(n).startswith('Ⅵ. 교육영업부 이동'))
for node in nodes[start:end]:
    body.remove(node)
set_text(Paragraph(nodes[end], doc._body), 'Ⅴ. 교육영업부 이동을 통한 회사 기여 방향')

paragraphs = doc.paragraphs
for i, p in enumerate(paragraphs):
    if p.text.startswith('3. 판매 데이터와 현장을'):
        set_text(p, '3. 판매 데이터 활용 및 부서 간 협업')
        set_text(paragraphs[i+1], '시스템물류부의 판매자료 분석과 제품 공급관리 경험을 활용하여 고객 요구와 판매 흐름을 함께 파악하겠습니다. 현장의 제품 수요와 시장 반응을 관련 부서와 공유하여 영업활동과 제품 공급을 연결하고 고객 대응력을 높이겠습니다.')
        for item in paragraphs[i+2:i+4]:
            item._element.getparent().remove(item._element)
        break
else:
    raise ValueError('Contribution section not found')
for p in doc.paragraphs:
    if p.text.startswith('Ⅶ. 직무이동에 대한 의지'):
        set_text(p, p.text.replace('Ⅶ.', 'Ⅵ.', 1))
        break
doc.save('current_report_기여방향_3개항목.docx')
