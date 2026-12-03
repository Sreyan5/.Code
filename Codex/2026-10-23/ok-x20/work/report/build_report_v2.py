from pathlib import Path
import json, subprocess, sys, textwrap, io, tokenize, keyword, builtins
from collections import defaultdict
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT=Path(r'C:\Users\Sreyan\Documents\Codex\2026-10-23\ok-x20')
OUT=ROOT/'outputs'; WORK=ROOT/'work'/'report'; APP=OUT/'Contact_Directory_Stock_Tracker.py'; DATA=OUT/'contact_stock_data.json'
WORK.mkdir(parents=True,exist_ok=True)
NAVY='17365D'; GRAY='5B6573'
SEED={"contacts":{"riya.sharma@example.com":{"name":"Riya Sharma","phone":"+91-90000-10001","category":"Supplier"},"arjun.sen@example.com":{"name":"Arjun Sen","phone":"+91-90000-10002","category":"Customer"}},"products":{"PEN-001":{"name":"Blue Ball Pen","price":10.0,"quantity":40,"reorder_level":15},"NOTE-010":{"name":"A4 Notebook","price":55.0,"quantity":12,"reorder_level":10},"USB-016":{"name":"16 GB USB Drive","price":450.0,"quantity":4,"reorder_level":5}}}
def reset(): DATA.write_text(json.dumps(SEED,indent=2),encoding='utf-8')
def run(name,inputs):
    reset(); p=subprocess.run([sys.executable,str(APP)],input=inputs,text=True,capture_output=True,cwd=OUT)
    if p.returncode: raise RuntimeError(p.stderr)
    (WORK/f'{name}.txt').write_text(p.stdout,encoding='utf-8'); return p.stdout
launch=run('launch_demo','0\n')
contacts=run('contacts_demo','1\n1\n0\n0\n')
search=run('search_demo','1\n3\nriya.sharma@example.com\n0\n0\n')
add=run('add_contact_demo','1\n2\nmeera.roy@example.com\nMeera Roy\n+91-90000-10003\nCustomer\n0\n0\n')
stock=run('stock_demo','2\n1\n0\n0\n')
low=run('low_stock_demo','2\n5\n0\n0\n')
adjust=run('adjust_demo','2\n4\nNOTE-010\n-3\n1\n0\n0\n')
exit_output=run('exit_demo','0\n'); DATA.unlink(missing_ok=True)

# Render captured stdout as terminal evidence cards; text is from actual runs.
font_path=Path('C:/Windows/Fonts/consola.ttf')
mono=ImageFont.truetype(str(font_path),21) if font_path.exists() else ImageFont.load_default()
small=ImageFont.truetype(str(font_path),18) if font_path.exists() else mono
def make_card(name,caption,raw):
    prompt=r'C:\Users\Sreyan\IT\ContactDirectoryStockTracker> python Contact_Directory_Stock_Tracker.py'
    lines=[]
    for rawline in [prompt,*raw.splitlines()]: lines.extend(textwrap.wrap(rawline,width=112,replace_whitespace=False,drop_whitespace=False) or [''])
    lines=lines[:20]; width=1400; line_h=31; height=76+line_h*len(lines)+22
    im=Image.new('RGB',(width,height),'#000000'); draw=ImageDraw.Draw(im); draw.rectangle((0,0,width,43),fill='#111111')
    draw.text((18,12),'Command Prompt',font=small,fill='#E5E7EB'); y=57
    for line in lines:
        color='#A9D18E' if any(k in line for k in ('Found:','Stock updated:','LOW STOCK','Contact added','Data saved')) else '#F2F2F2'
        draw.text((24,y),line,font=mono,fill=color); y+=line_h
    path=WORK/f'{name}.png'; im.save(path); return path
def extract_line(txt,marker):
    line=next(x for x in txt.splitlines() if marker in x); return line[line.index(marker):]
launch_card=make_card('evidence_launch','python Contact_Directory_Stock_Tracker.py',launch)
contact_ls=contacts.splitlines(); ci=contact_ls.index('CONTACT DIRECTORY'); contact_card=make_card('evidence_contacts','Contact directory - captured console output','\n'.join(contact_ls[ci:ci+4]))
search_card=make_card('evidence_search','Search result - captured console output',search)
add_card=make_card('evidence_add','Add contact - captured console output',add)
stock_ls=stock.splitlines(); si=stock_ls.index('STOCK REGISTER'); se=next(i for i in range(si,len(stock_ls)) if stock_ls[i].startswith('Inventory value:'))
stock_card=make_card('evidence_stock','Stock register - captured console output','\n'.join(stock_ls[si:se+1]))
low_card=make_card('evidence_low_stock','Low-stock report - captured console output',low)
adj_ls=adjust.splitlines(); ai=[i for i,x in enumerate(adj_ls) if x=='STOCK REGISTER'][-1]; ae=next(i for i in range(ai,len(adj_ls)) if adj_ls[i].startswith('Inventory value:'))
adjust_card=make_card('evidence_adjustment','Quantity adjustment - captured console output',extract_line(adjust,'Stock updated: ')+'\n'+'\n'.join(adj_ls[ai:ae+1]))
exit_card=make_card('evidence_exit','Save and exit - captured console output',extract_line(exit_output,'Data saved.'))

# Document styling
d=Document(); s=d.sections[0]; s.page_width=Inches(8.27); s.page_height=Inches(11.69)
s.top_margin=Inches(.68); s.bottom_margin=Inches(.62); s.left_margin=Inches(.78); s.right_margin=Inches(.78); s.header_distance=Inches(.3); s.footer_distance=Inches(.3)
normal=d.styles['Normal']; normal.font.name='Aptos'; normal._element.rPr.rFonts.set(qn('w:eastAsia'),'Aptos'); normal.font.size=Pt(11); normal.font.color.rgb=RGBColor(32,40,51); normal.paragraph_format.space_after=Pt(6); normal.paragraph_format.line_spacing=1.08
for nm,sz in [('Heading 1',17),('Heading 2',12.5),('Heading 3',11)]:
    st=d.styles[nm]; st.font.name='Aptos Display'; st._element.rPr.rFonts.set(qn('w:eastAsia'),'Aptos Display'); st.font.size=Pt(sz); st.font.bold=True; st.font.color.rgb=RGBColor(0,0,0); st.paragraph_format.space_before=Pt(1); st.paragraph_format.space_after=Pt(7); st.paragraph_format.keep_with_next=True
h=s.header.paragraphs[0]; h.text=''
f=s.footer.paragraphs[0]; f.text=''; f.alignment=WD_ALIGN_PARAGRAPH.CENTER; fld=OxmlElement('w:fldSimple'); fld.set(qn('w:instr'),'PAGE'); f._p.append(fld)
def shade(c,color): sh=OxmlElement('w:shd'); sh.set(qn('w:fill'),color); c._tc.get_or_add_tcPr().append(sh)
def P(txt='',italic=False,align=None):
    p=d.add_paragraph()
    if align is not None: p.alignment=align
    r=p.add_run(txt); r.italic=italic; return p
def H(txt,level=1): d.add_heading(txt,level=level)
def T(headers,rows,widths=None,size=9.5):
    t=d.add_table(rows=1,cols=len(headers)); t.style='Table Grid'; t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.autofit=False
    for i,x in enumerate(headers):
        c=t.rows[0].cells[i]; c.text=''; p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(2); r=p.add_run(str(x)); r.bold=True; r.font.size=Pt(size); r.font.color.rgb=RGBColor(255,255,255); shade(c,'000000')
    for ri,row in enumerate(rows):
        cells=t.add_row().cells
        for i,x in enumerate(row):
            c=cells[i]; c.text=''; c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER; p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(2); r=p.add_run(str(x)); r.font.size=Pt(size)
            if ri%2: shade(c,'F1F5F8')
    if widths:
        for row in t.rows:
            for i,w in enumerate(widths): row.cells[i].width=Inches(w)
    d.add_paragraph().paragraph_format.space_after=Pt(0)
def B(items):
    for x in items:
        p=d.add_paragraph(style='List Bullet'); p.paragraph_format.space_after=Pt(3); p.paragraph_format.left_indent=Inches(.24); p.add_run(x)
def N(items):
    for x in items:
        p=d.add_paragraph(style='List Number'); p.paragraph_format.space_after=Pt(3); p.add_run(x)
def C(txt,size=8):
    for line in txt.splitlines():
        p=d.add_paragraph(); p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.0; p.paragraph_format.keep_together=True
        r=p.add_run(line if line else ' '); r.font.name='Consolas'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'Consolas'); r.font.size=Pt(size)
def source_listing(code_lines, first_line, token_rows):
    for lineno,line in enumerate(code_lines,first_line):
        p=d.add_paragraph(); p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.0; p.paragraph_format.keep_together=True
        font_size=7.0 if len(line)>94 else 8.5; cursor=0
        for start,end,value,kind in token_rows.get(lineno,[]):
            if start>cursor:
                rr=p.add_run(line[cursor:start]); rr.font.name='Consolas'; rr._element.rPr.rFonts.set(qn('w:eastAsia'),'Consolas'); rr.font.size=Pt(font_size)
            rr=p.add_run(value); rr.font.name='Consolas'; rr._element.rPr.rFonts.set(qn('w:eastAsia'),'Consolas'); rr.font.size=Pt(font_size)
            col='202020'
            if kind==tokenize.STRING: col='A31515'
            elif kind==tokenize.COMMENT: col='008000'
            elif kind==tokenize.NUMBER: col='098658'
            elif kind==tokenize.NAME and value in keyword.kwlist: col='0000FF'
            elif kind==tokenize.NAME and value in dir(builtins): col='795E26'
            rr.font.color.rgb=RGBColor.from_string(col); cursor=end
        if cursor<len(line):
            rr=p.add_run(line[cursor:]); rr.font.name='Consolas'; rr._element.rPr.rFonts.set(qn('w:eastAsia'),'Consolas'); rr.font.size=Pt(font_size)
def page(): d.add_page_break()
def evidence(path,caption):
    P(caption,italic=True); p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(4); p.paragraph_format.space_after=Pt(4); p.add_run().add_picture(str(path),width=Inches(6.65))

# Page 1: cover
p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(20); r=p.add_run('BUDGE BUDGE INSTITUTE OF TECHNOLOGY, KOLKATA'); r.bold=True; r.font.size=Pt(15); r.font.color.rgb=RGBColor(0,0,0)
p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(25); r=p.add_run('CONTACT DIRECTORY\n& STOCK TRACKER'); r.bold=True; r.font.size=Pt(25); r.font.color.rgb=RGBColor(0,0,0)
p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run('IT Workshop (Python) Mini Project Report'); r.font.size=Pt(13); r.font.color.rgb=RGBColor.from_string(GRAY)
P('A Python console application using dictionaries to manage contacts and product stock',italic=True,align=WD_ALIGN_PARAGRAPH.CENTER)
T(['Project information','Details'],[('Subject','Programming with Python'),('Subject code','PCC-CS393'),('Department / section','Computer Science & Engineering / CSE B'),('Academic year','2026-2027'),('Assigned case-study no.','7'),('Group number','[Enter group number]')],[2.1,4.7],9.5)
T(['Group member','University roll number'],[('[Member 1 name]','[Roll number]'),('[Member 2 name]','[Roll number]'),('[Member 3 name]','[Roll number]'),('[Member 4 name]','[Roll number]')],[3.5,3.3],9.5)
P('Submitted to the Department of Computer Science & Engineering',align=WD_ALIGN_PARAGRAPH.CENTER)

# Page 2: main report
page(); H('1. Abstract')
P('Contact Directory & Stock Tracker is a menu-driven Python console application for maintaining contact details and basic product inventory. It stores contacts and products in dictionaries, looks up records by email address or stock-keeping unit (SKU), and saves changes in a local JSON file. The program demonstrates dictionary creation, safe retrieval, iteration, update and removal, along with input validation and the Python standard library.')
H('2. Problem Statement'); P('Small shops, clubs and workshops often keep customer or supplier details separately from stock records. Manual lists can become outdated and make it difficult to notice low quantities. This project brings both record types into one small application so a user can find contacts, revise details, check available stock and identify products that need reordering.')
H('3. Objectives'); B(['Create reusable dictionary records for contacts and products.','Use email and SKU values as unique keys for direct lookup.','Apply dict.get(), dict.items(), dict.update(), dict.pop() and dict.setdefault().','Provide add, list, search, update and delete operations for contacts.','Provide product listing, detail updates, quantity adjustments and a low-stock report.','Validate numeric input and prevent stock from becoming negative.',"Persist changes locally using Python's built-in json module."])
H('4. Software Requirements'); T(['Component','Requirement'],[('Operating system','Windows, macOS or Linux'),('Programming language','Python 3 only'),('Libraries','Python standard library: json and pathlib'),('Interface','Text menu in Command Prompt or terminal'),('Storage','Writable local folder for the script and JSON file')],[1.8,5.0],9.2)
H('5. Features and Python Concepts'); T(['Feature','Implementation / concept'],[('Contact records','Nested dictionary keyed by normalized email'),('Product records','Nested dictionary keyed by uppercase SKU'),('Safe lookup','dict.get(key, default)'),('Record editing','dict.update(changes)'),('Listing','Iteration over dict.items()'),('Removal','dict.pop(key, None)'),('Persistence',"JSON serialization through Python's json module")],[1.65,5.15],8.8)

# Page 3: file structure and algorithm
page(); H('5. Features and Python Concepts (continued)'); T(['Feature','Implementation / concept'],[('Local / temporary values','Menu choice and input values are local to functions.'),('Input validation','Loops and exception handling reject blank or invalid numeric input.'),('Stock monitoring','Compare quantity with the product reorder level.'),('Inventory valuation','Sum unit price multiplied by available quantity.')],[1.65,5.15],9.2)
H('6. Program File Structure'); C('ContactDirectoryStockTracker/\n|-- Contact_Directory_Stock_Tracker.py\n`-- contact_stock_data.json   (created when the program saves)',9)
P('Contact_Directory_Stock_Tracker.py contains the menu, dictionary operations and JSON storage functions. contact_stock_data.json stores the contact and product dictionaries after the first save. The JSON file is created beside the Python script.')
H('7. Algorithm'); N(['Start the program and load saved dictionaries; use sample records on the first run.','Display the main menu and open the Contacts or Stock submenu.','Read the selected action and required input.','Retrieve a record using its email or SKU; show a message if it does not exist.','Validate values, apply the requested dictionary operation and save successful changes.','Return to the menu; save and exit when the user selects 0.'])
H('8. Sample Inputs and Outputs'); T(['Operation','Sample input','Expected output'],[('Find contact','riya.sharma@example.com','Riya Sharma record is displayed.'),('List stock','Select Stock > List','Product rows, quantities and total value.'),('Low stock','Select Stock > Low-stock report','USB-016 is below its reorder threshold.'),('Stock adjustment','NOTE-010, change -3','Quantity changes from 12 to 9.'),('Invalid sale','PEN-001, change -999','Adjustment rejected; stock remains 40.')],[1.35,2.0,3.45],8.6)

# Page 4: test cases, limitations, conclusion
page(); H('9. Test Cases'); T(['Test','Input / action','Expected behaviour'],[('Normal contact list','Contacts > List','Displays saved contacts.'),('Contact search','Search known email','Displays matching contact details.'),('Unknown contact','Search missing@example.com','Not-found message; no crash.'),('Product list','Stock > List','Products, stock status and value.'),('Low-stock report','Stock > Low-stock report','Lists items at/below reorder level.'),('Valid stock change','NOTE-010, -3','Saves new quantity of 9.'),('Negative stock result','PEN-001, -999','Rejects change; quantity stays 40.'),('Persistence','Exit and run again','Saved quantity remains available.')],[1.25,2.1,3.45],8.1)
H('10. Limitations'); B(['Text interface only; no website or graphical user interface.','Local JSON is unencrypted and intended for one user at a time.','No audit history or automatic backup is maintained.'])
H('11. Future Enhancements'); B(['Add timestamped backup and restore.','Add transaction history and CSV import/export.','Add stronger email/phone validation and automated unit tests.'])
H('12. Conclusion'); P('This project demonstrates how Python dictionaries can represent practical contact and inventory records. Email and SKU keys support direct retrieval; dictionary methods make records easy to update, list and remove. The menu-based program connects these concepts to everyday tasks and JSON storage preserves changes between runs. The implementation uses Python only and the standard library, matching the IT Workshop focus.')
H('References',2); P('Python Software Foundation. Built-in Types - Mapping Types - dict. https://docs.python.org/3/library/stdtypes.html#mapping-types-dict')
P('Python Software Foundation. json - JSON encoder and decoder. https://docs.python.org/3/library/json.html')
P('Python Software Foundation. pathlib - Object-oriented filesystem paths. https://docs.python.org/3/library/pathlib.html')

# Pages 5-9: source listing
source=APP.read_text(encoding='utf-8').splitlines(); chunk_size=55
source_tokens=defaultdict(list)
for tok in tokenize.generate_tokens(io.StringIO('\n'.join(source)).readline):
    if tok.type in (tokenize.ENCODING,tokenize.ENDMARKER,tokenize.NEWLINE,tokenize.NL,tokenize.INDENT,tokenize.DEDENT): continue
    if tok.start[0]==tok.end[0]: source_tokens[tok.start[0]].append((tok.start[1],tok.end[1],tok.string,tok.type))
for n,start in enumerate(range(0,len(source),chunk_size),1):
    page(); H(f'Appendix A.{n} - Source Code'); P('Contact_Directory_Stock_Tracker.py - complete Python source listing',italic=True)
    source_listing(source[start:start+chunk_size],start+1,source_tokens)

# Page 10: run guide and references
page(); H('Appendix B - Running the Project'); N(['Place Contact_Directory_Stock_Tracker.py in a writable folder.','Open Command Prompt or a terminal in that folder.','Run: python Contact_Directory_Stock_Tracker.py (Windows may also use py Contact_Directory_Stock_Tracker.py).','Choose 1 for Contacts, 2 for Stock, or 0 to save and exit.','On save, contact_stock_data.json is created beside the Python file. Keep both files together.'])
H('Data File Notes',2); P('The JSON file is plain text with two top-level dictionaries: contacts and products. The application reads it at startup and writes it after successful changes. If it is deleted, the application starts with its sample records.')

# Pages 11-16: captured console output evidence
page(); H('Appendix C - Terminal Output Evidence'); P('These panels show output captured by running the Python application. Sample records are fictional and used for demonstration.')
evidence(launch_card,'1. Program launch and main menu')
page(); H('Appendix C - Terminal Output Evidence'); evidence(contact_card,'2. Contact directory listing')
page(); H('Appendix C - Terminal Output Evidence'); evidence(search_card,'3. Contact search result'); evidence(add_card,'4. Add contact confirmation')
page(); H('Appendix C - Terminal Output Evidence'); evidence(stock_card,'5. Product register and calculated inventory value')
page(); H('Appendix C - Terminal Output Evidence'); evidence(low_card,'6. Low-stock report')
page(); H('Appendix C - Terminal Output Evidence'); evidence(adjust_card,'7. Stock adjustment and refreshed register'); evidence(exit_card,'8. Save and exit confirmation')

path=OUT/'Contact_Directory_Stock_Tracker_Report.docx'; d.save(path)
print('Created',path,'planned pages=16; source lines=',len(source),'evidence panels=8')
