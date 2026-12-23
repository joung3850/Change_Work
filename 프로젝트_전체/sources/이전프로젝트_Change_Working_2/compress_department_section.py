from docx import Document

doc = Document('current_report_목표챌린지_반영.docx')
def replace(p, value):
    if p.runs:
        p.runs[0].text = value
        for run in p.runs[1:]:
            run.text = ''
    else:
        p.add_run(value)

paragraphs = doc.paragraphs
heading = next(i for i,p in enumerate(paragraphs) if p.text == '1. 교육영업부의 역할과 존재 목적')
replace(paragraphs[heading], '1. 교육영업부의 역할과 교육·영업의 관계')
replace(paragraphs[heading+1], '교육영업부는 밀본 제품과 미용 기술에 대한 전문성을 바탕으로 살롱의 발전을 지원하고, 밀본코리아와 대리점, 살롱의 지속적인 성장을 도모하는 부서라고 생각합니다. 전문가용 제품은 미용사의 제품 이해도와 기술 활용 능력이 고객 만족과 판매에 영향을 미칩니다. 따라서 교육을 통해 제품의 가치와 올바른 사용법을 전달하고 고객의 기술적 문제를 해결하여 신뢰를 쌓는 것이 제품 도입과 지속적인 사용, 나아가 매출 확대에 기여한다고 이해하고 있습니다.')
paragraphs = doc.paragraphs
fourth = next(i for i,p in enumerate(paragraphs) if p.text == '4. 교육과 영업의 관계에 대한 이해')
for p in paragraphs[fourth:fourth+2]:
    p._element.getparent().remove(p._element)
doc.save('current_report_교육영업부_3개항목.docx')
