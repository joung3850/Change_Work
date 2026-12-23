from docx import Document
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

doc=Document(r'C:\Project\Change_Working\current_report_PSI_위험물반영 (1).docx')
def set_text(p,value):
    if p.runs:
        p.runs[0].text=value
        for r in p.runs[1:]: r.text=''
    else: p.add_run(value)

nodes=list(doc.element.body)
find=lambda needle: next(i for i,n in enumerate(nodes) if n.tag.endswith('}p') and Paragraph(n,doc._body).text==needle)
start=find('2. 교육영업부의 주요 업무에 대한 이해')
third=find('3. 시스템물류부 업무 경험을 통해 이해한 교육영업부')
end=next(i for i,n in enumerate(nodes) if i>third and n.tag.endswith('}p') and Paragraph(n,doc._body).text.startswith('Ⅲ. 직무이동'))
set_text(Paragraph(nodes[start],doc._body),'2. 교육영업부의 주요 업무와 시스템물류부 경험의 활용')
table_node=next(n for n in nodes[start+1:third] if n.tag.endswith('}tbl'))
table=next(t for t in doc.tables if t._tbl is table_node)
values=[
('주요 업무','업무에 대한 이해 및 기존 경험의 활용'),
('미용 기술 및 제품 교육','제품 특성과 사용법, 미용 기술을 교육하여 살롱의 제품 이해와 활용을 지원'),
('신규 살롱 개척 및 기존 살롱 관리','살롱의 요구를 파악하고 지속적으로 소통하며, 살롱 등록과 대리점 발주 경험을 제품 도입 지원에 활용'),
('제품 및 프로모션 제안','살롱 환경에 맞는 제품·기술·프로모션을 제안하고 판촉물 관리 경험을 활용해 필요한 물품 준비'),
('대리점 및 관련 부서 협업','대리점과 공동 영업·정보 공유를 추진하고, 판촉물·위험물 PSI와 가스안전공사 검사 일정 관리 경험을 활용해 공급 부서와 협업'),
('시장 조사 및 영업 성과 관리','시장과 고객 요구, 제품 도입 및 판매 변화를 살피고 대리점 매출 취합 경험을 활용해 거래처별 현황을 파악'),
]
assert len(table.rows)==len(values)
for row, vals in zip(table.rows,values):
    for cell,value in zip(row.cells,vals): set_text(cell.paragraphs[0],value)
for n in nodes[third:end]: doc.element.body.remove(n)
settings=doc.settings.element
update=settings.find(qn('w:updateFields'))
if update is not None: update.set(qn('w:val'),'true')
doc.save('교육영업부_주요업무_통합.docx')
