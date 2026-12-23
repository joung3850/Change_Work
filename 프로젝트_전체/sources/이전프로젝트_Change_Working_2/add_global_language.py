from docx import Document

d=Document('교육영업부_직무이동_보고서_어휘통일.docx')
old='3. 일본어 소통과 일본 본사 협업 경험'
new='3. 외국어 역량과 해외 업무 지원'
def replace(p,text):
    if p.runs:
        p.runs[0].text=text
        for r in p.runs[1:]: r.text=''
    else: p.add_run(text)
found=set()
for p in d.paragraphs:
    if p.style.name.startswith('toc'):
        for t in p._p.xpath('.//w:hyperlink//w:t'):
            if t.text and old in t.text:
                t.text=t.text.replace(old,new); found.add('toc')
    elif p.text==old:
        replace(p,new); found.add('heading')
    elif p.text.startswith('밀본코리아에서 일본 측과 업무 이메일을'):
        replace(p,'밀본코리아에서 일본 측과 업무 이메일을 주고받고, 감사 업무 등으로 방문한 일본 본사 관계자에게 물류 업무 절차를 설명하였습니다. 최상 수준의 일본어 역량을 활용하여 일본 본사의 제품·기술자료를 학습하고, 해외 출장과 미용 관련 행사에서 일본 측과의 의사소통 및 고객 응대를 지원하겠습니다. 영어는 초중급 비즈니스 수준으로, 기본적인 업무 소통과 해외 고객 응대를 지원하며 필요한 표현과 제품 지식을 지속적으로 보완하겠습니다.')
        found.add('experience')
    elif p.text.startswith('시스템물류부의 판매자료 분석과 제품 공급관리 경험을 활용하여'):
        replace(p,'시스템물류부의 판매자료 분석과 제품 공급관리 경험을 활용하여 고객 요구와 판매 흐름을 함께 파악하겠습니다. 현장의 제품 수요와 시장 반응을 관련 부서와 공유하고, 외국어 역량을 활용해 해외 출장·행사와 고객 응대를 지원하겠습니다.')
        found.add('contribution')
assert {'heading','experience','contribution'} <= found, found
d.save('교육영업부_직무이동_보고서_외국어역량반영.docx')
