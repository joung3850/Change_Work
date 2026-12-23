from docx import Document
d=Document('교육영업부_직무이동_보고서_검토반영.docx')
found=0
for p in list(d.paragraphs):
    if not p.style.name.startswith('toc'): continue
    if p.text.startswith('2. 교육영업부의 주요 업무에 대한 이해'):
        texts=p._p.xpath('.//w:hyperlink//w:t')
        assert texts
        texts[0].text='2. 교육영업부의 주요 업무와 시스템물류부 경험의 활용'
        found+=1
    elif p.text.startswith('3. 시스템물류부 업무 경험을 통해 이해한 교육영업부'):
        p._element.getparent().remove(p._element)
        found+=1
assert found==2
d.save('교육영업부_직무이동_보고서_검토반영.docx')
