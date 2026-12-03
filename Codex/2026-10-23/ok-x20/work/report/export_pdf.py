from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle, Preformatted, KeepTogether
from reportlab.platypus import Image as PDFImage
from io import BytesIO
from xml.sax.saxutils import escape

ROOT=Path(r'C:\Users\Sreyan\Documents\Codex\2026-10-23\ok-x20')
src=ROOT/'outputs'/'Contact_Directory_Stock_Tracker_Report.docx'
dest=ROOT/'work'/'report'/'rendered'/'Contact_Directory_Stock_Tracker_Report.pdf'
dest.parent.mkdir(parents=True,exist_ok=True)
black=colors.black; gray=colors.HexColor('#5B6573'); light=colors.HexColor('#F3F6F9')
base=getSampleStyleSheet()
styles={
 'normal':ParagraphStyle('body',parent=base['BodyText'],fontName='Helvetica',fontSize=11,leading=14,spaceAfter=6,textColor=colors.HexColor('#202833')),
 'h1':ParagraphStyle('h1',parent=base['Heading1'],fontName='Helvetica-Bold',fontSize=16,leading=20,textColor=black,spaceBefore=1,spaceAfter=7,keepWithNext=True),
 'h2':ParagraphStyle('h2',parent=base['Heading2'],fontName='Helvetica-Bold',fontSize=12,leading=15,textColor=black,spaceBefore=2,spaceAfter=5,keepWithNext=True),
 'h3':ParagraphStyle('h3',parent=base['Heading3'],fontName='Helvetica-Bold',fontSize=9.5,leading=12,textColor=black,spaceBefore=2,spaceAfter=4,keepWithNext=True),
 'code':ParagraphStyle('code',fontName='Courier',fontSize=8.5,leading=9.2,spaceAfter=0,leftIndent=2,textColor=colors.HexColor('#202020')),
 'output':ParagraphStyle('output',fontName='Courier',fontSize=8.0,leading=9.2,spaceAfter=0,leftIndent=3,rightIndent=2,textColor=colors.HexColor('#202020')),
 'cover':ParagraphStyle('cover',fontName='Helvetica-Bold',fontSize=15,leading=19,alignment=TA_CENTER,textColor=black,spaceAfter=8),
 'covertitle':ParagraphStyle('covertitle',fontName='Helvetica-Bold',fontSize=24,leading=28,alignment=TA_CENTER,textColor=black,spaceAfter=8),
 'subtitle':ParagraphStyle('subtitle',fontName='Helvetica',fontSize=12,leading=15,alignment=TA_CENTER,textColor=gray,spaceAfter=5),
}
def on_page(canvas,doc):
    canvas.saveState(); w,h=A4
    canvas.setFont('Helvetica',9); canvas.setFillColor(colors.black); canvas.drawCentredString(w/2,0.32*inch,str(doc.page))
    canvas.restoreState()

docx=Document(src); story=[]; number_counter=0
for child in docx.element.body.iterchildren():
    tag=child.tag.split('}')[-1]
    if tag=='p':
        p=next((x for x in docx.paragraphs if x._p is child),None)
        if p is None: continue
        has_break=any(br.get(qn('w:type'))=='page' for br in child.iter(qn('w:br')))
        if has_break:
            story.append(PageBreak()); continue
        for blip in child.iter(qn('a:blip')):
            rid=blip.get(qn('r:embed'))
            if rid and rid in docx.part.related_parts:
                blob=docx.part.related_parts[rid].blob
                im=PDFImage(BytesIO(blob)); scale=min((6.65*inch)/im.drawWidth,(5.8*inch)/im.drawHeight)
                im.drawWidth*=scale; im.drawHeight*=scale; story.extend([im,Spacer(1,6)])
        text=p.text
        if not text: continue
        style=p.style.name if p.style else 'Normal'
        if not style.startswith('List Number'): number_counter=0
        codeish=any(r.font.name=='Consolas' for r in p.runs)
        if codeish:
            shaded=p._p.pPr is not None and p._p.pPr.find(qn('w:shd')) is not None
            size=6.0 if len(text)>112 else (7.0 if len(text)>94 else 8.5)
            st=styles['output'] if shaded else ParagraphStyle(f'code_{len(text)}',parent=styles['code'],fontSize=size,leading=size+1.0)
            if shaded:
                markup=escape(text).replace(' ','&#160;') if text.strip() else '&nbsp;'
            else:
                parts=[]
                for run in p.runs:
                    value=escape(run.text).replace(' ','&#160;').replace('\t','&#160;&#160;&#160;&#160;')
                    color=run.font.color.rgb if run.font.color and run.font.color.rgb else None
                    parts.append(f'<font color="#{color}">{value}</font>' if color else value)
                markup=''.join(parts) or '&nbsp;'
            story.append(Paragraph(markup,st))
        elif style=='Heading 1': story.append(Paragraph(escape(text),styles['h1']))
        elif style=='Heading 2': story.append(Paragraph(escape(text),styles['h2']))
        elif style=='Heading 3': story.append(Paragraph(escape(text),styles['h3']))
        elif style=='Title': story.append(Paragraph(escape(text),styles['covertitle']))
        elif p.alignment==1 and ('BUDGE BUDGE' in text): story.append(Paragraph(escape(text),styles['cover']))
        elif p.alignment==1 and ('CONTACT DIRECTORY' in text or 'STOCK TRACKER' in text): story.append(Paragraph(escape(text).replace('\n','<br/>'),styles['covertitle']))
        elif p.alignment==1 and ('Mini Project Report' in text): story.append(Paragraph(escape(text),styles['subtitle']))
        else:
            txt=escape(text).replace('\n','<br/>')
            if style.startswith('List Bullet'):
                number_counter=0; txt='- '+txt
            elif style.startswith('List Number'):
                number_counter+=1; txt=f'{number_counter}. '+txt
            else:
                number_counter=0
            story.append(Paragraph(txt,styles['normal']))
    elif tag=='tbl':
        number_counter=0
        tbl=next((x for x in docx.tables if x._tbl is child),None)
        if tbl is None: continue
        rows=[]
        for ri,row in enumerate(tbl.rows):
            cells=[]
            for cell in row.cells:
                content='<br/>'.join(escape(pp.text) for pp in cell.paragraphs if pp.text) or '&nbsp;'
                cells.append(Paragraph(content,ParagraphStyle(f'cell{ri}',fontName='Helvetica-Bold' if ri==0 else 'Helvetica',fontSize=9.0,leading=11,textColor=colors.white if ri==0 else colors.HexColor('#202833'))))
            rows.append(cells)
        t=Table(rows,repeatRows=1,hAlign='CENTER',splitByRow=1)
        commands=[('GRID',(0,0),(-1,-1),0.35,colors.HexColor('#AAB4BF')),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('BACKGROUND',(0,0),(-1,0),colors.black),('LEFTPADDING',(0,0),(-1,-1),4),('RIGHTPADDING',(0,0),(-1,-1),4),('TOPPADDING',(0,0),(-1,-1),3),('BOTTOMPADDING',(0,0),(-1,-1),3)]
        for ri in range(2,len(rows),2): commands.append(('BACKGROUND',(0,ri),(-1,ri),light))
        t.setStyle(TableStyle(commands)); story.extend([t,Spacer(1,5)])

pdf=SimpleDocTemplate(str(dest),pagesize=A4,rightMargin=.78*inch,leftMargin=.78*inch,topMargin=.62*inch,bottomMargin=.58*inch,title='Contact Directory & Stock Tracker Report',author='IT Workshop CSE B')
pdf.build(story,onFirstPage=on_page,onLaterPages=on_page)
print(dest)
