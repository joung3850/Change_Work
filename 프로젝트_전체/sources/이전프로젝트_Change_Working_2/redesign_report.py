from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

doc = Document('current_report_PSI_위험물반영.docx')
purple = '563468'
light = 'F1ECF4'
border = 'D9D9D9'
font = '맑은 고딕'

def style_font(style, size, color='222222', bold=False):
    style.font.name = font
    style._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), font)
    style.font.size = Pt(size)
    style.font.color.rgb = RGBColor.from_string(color)
    style.font.bold = bold

def direct_font(run, size=None, color=None, bold=None):
    run.font.name = font
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), font)
    if size is not None: run.font.size = Pt(size)
    if color is not None: run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None: run.bold = bold

normal = doc.styles['Normal']
style_font(normal, 10.5)
normal.paragraph_format.line_spacing = 1.22
normal.paragraph_format.space_after = Pt(7)
for name, size, before, after in [('Title',18,0,8), ('Heading 1',14,14,7), ('Heading 2',11,10,5)]:
    s=doc.styles[name]
    style_font(s,size,'000000',True)
    s.paragraph_format.space_before=Pt(before)
    s.paragraph_format.space_after=Pt(after)
    s.paragraph_format.keep_with_next=True
for name, size, bold in [('TOC 1',10.5,True),('TOC 2',9.5,False)]:
    try:
        s=doc.styles[name]
    except KeyError:
        continue
    style_font(s,size,purple if bold else '333333',bold)
    s.paragraph_format.space_before=Pt(4 if bold else 0)
    s.paragraph_format.space_after=Pt(2)
    s.paragraph_format.line_spacing=1.0

sec = doc.sections[0]
sec.top_margin=Cm(2.1)
sec.bottom_margin=Cm(2.0)
sec.left_margin=Cm(2.25)
sec.right_margin=Cm(2.25)

paragraphs=doc.paragraphs
cover=paragraphs[:7]
for i,p in enumerate(cover):
    p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    if i==0:
        p.paragraph_format.space_before=Pt(38)
        p.paragraph_format.space_after=Pt(20)
    elif i==1:
        p.paragraph_format.space_before=Pt(0)
        p.paragraph_format.space_after=Pt(8)
        for run in p.runs: direct_font(run,18,purple,True)
    elif i==2:
        p.paragraph_format.space_after=Pt(62)
        for run in p.runs: direct_font(run,24,purple,True)
    else:
        p.paragraph_format.space_after=Pt(9)
        for run in p.runs: direct_font(run,11,'605868',False)

for p in paragraphs[7:]:
    if p.text == '목차':
        p.paragraph_format.space_after=Pt(18)
        for run in p.runs: direct_font(run,20,purple,True)
    elif p.style.name in ('Heading 1','Heading 2','Title'):
        for run in p.runs:
            direct_font(run,14 if p.style.name=='Heading 1' else 11 if p.style.name=='Heading 2' else 18,'000000',True)
    elif p.style.name == 'Normal':
        for run in p.runs:
            direct_font(run,10.5,'222222',False)

def shade(cell, fill):
    tcPr=cell._tc.get_or_add_tcPr()
    shd=tcPr.find(qn('w:shd'))
    if shd is None:
        shd=OxmlElement('w:shd'); tcPr.append(shd)
    shd.set(qn('w:fill'),fill)

def set_borders(table):
    pr=table._tbl.tblPr
    borders=pr.find(qn('w:tblBorders'))
    if borders is None:
        borders=OxmlElement('w:tblBorders'); pr.append(borders)
    for side in ('top','left','bottom','right','insideH','insideV'):
        edge=borders.find(qn('w:'+side))
        if edge is None:
            edge=OxmlElement('w:'+side); borders.append(edge)
        for k,v in [('val','single'),('sz','4'),('space','0'),('color',border)]: edge.set(qn('w:'+k),v)
    mar=pr.find(qn('w:tblCellMar'))
    if mar is None:
        mar=OxmlElement('w:tblCellMar'); pr.append(mar)
    for side,val in [('top',90),('bottom',90),('left',110),('right',110)]:
        el=mar.find(qn('w:'+side))
        if el is None:
            el=OxmlElement('w:'+side); mar.append(el)
        el.set(qn('w:w'),str(val)); el.set(qn('w:type'),'dxa')

for table in doc.tables:
    set_borders(table)
    for i,row in enumerate(table.rows):
        if i==0:
            trPr=row._tr.get_or_add_trPr()
            repeat=trPr.find(qn('w:tblHeader'))
            if repeat is None:
                repeat=OxmlElement('w:tblHeader'); trPr.append(repeat)
        for cell in row.cells:
            cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if i==0: shade(cell,light)
            for p in cell.paragraphs:
                p.paragraph_format.space_before=Pt(0)
                p.paragraph_format.space_after=Pt(0)
                p.paragraph_format.line_spacing=1.14
                for run in p.runs: direct_font(run,9.5,'000000' if i==0 else '222222',i==0)

settings=doc.settings.element
update=settings.find(qn('w:updateFields'))
if update is None:
    update=OxmlElement('w:updateFields'); settings.append(update)
update.set(qn('w:val'),'true')
doc.save('교육영업부_직무이동_보고서_서식개선.docx')
