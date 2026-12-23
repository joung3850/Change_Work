from docx import Document
d=Document('교육영업부_주요업무_통합_공란개선.docx')
count=0
for p in d.paragraphs:
    for r in p.runs:
        if '2026년 12월 16일' in r.text:
            r.text=r.text.replace('2026년 12월 16일','2026년 12월 18일')
            count+=1
assert count == 1
d.save('교육영업부_주요업무_통합_1218.docx')
