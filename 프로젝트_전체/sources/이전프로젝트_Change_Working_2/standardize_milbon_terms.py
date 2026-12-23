from docx import Document

d=Document('교육영업부_직무이동_보고서_검토반영.docx')
changes=0
for p in d.paragraphs:
    if p.style.name.startswith('toc'):
        for t in p._p.xpath('.//w:hyperlink//w:t'):
            if t.text and '일본어 소통과 본사 협업 경험' in t.text:
                t.text=t.text.replace('일본어 소통과 본사 협업 경험','일본어 소통과 일본 본사 협업 경험')
                changes+=1
        continue
    for old,new in [('밀본의 제품 공급 및 영업 지원','밀본코리아의 제품 공급 및 영업 지원'),('일본어 소통과 본사 협업 경험','일본어 소통과 일본 본사 협업 경험'),('방문한 본사 관계자','방문한 일본 본사 관계자'),('본사의 제품·기술자료','일본 본사의 제품·기술자료')]:
        if old not in p.text: continue
        start=p.text.index(old); end=start+len(old); offset=0
        for r in p.runs:
            text=r.text; a=offset; b=a+len(text)
            if a<=start<b: r.text=text[:start-a]+new+text[min(end,b)-a:]
            elif start<b and end>a: r.text=text[min(end-a,len(text)):]
            offset=b
        changes+=1
assert changes>=3, changes
d.save('교육영업부_직무이동_보고서_어휘통일.docx')
