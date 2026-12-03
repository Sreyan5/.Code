from pathlib import Path
import json, subprocess, sys
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT=Path(r'C:\Users\Sreyan\Documents\Codex\2026-10-23\ok-x20')
OUT=ROOT/'outputs'; WORK=ROOT/'work'/'report'; APP=OUT/'Contact_Directory_Stock_Tracker.py'
DATA=OUT/'contact_stock_data.json'
SEED={"contacts":{"riya.sharma@example.com":{"name":"Riya Sharma","phone":"+91-90000-10001","category":"Supplier"},"arjun.sen@example.com":{"name":"Arjun Sen","phone":"+91-90000-10002","category":"Customer"}},"products":{"PEN-001":{"name":"Blue Ball Pen","price":10.0,"quantity":40,"reorder_level":15},"NOTE-010":{"name":"A4 Notebook","price":55.0,"quantity":12,"reorder_level":10},"USB-016":{"name":"16 GB USB Drive","price":450.0,"quantity":4,"reorder_level":5}}}
def demo(name, inputs):
    DATA.write_text(json.dumps(SEED,indent=2),encoding='utf-8')
    p=subprocess.run([sys.executable,str(APP)],input=inputs,text=True,capture_output=True,cwd=OUT)
    (WORK/f'{name}.txt').write_text(p.stdout,encoding='utf-8')
    if p.returncode: raise RuntimeError(p.stderr)
    return p.stdout
contact=demo('contact_demo','1\n1\n3\nriya.sharma@example.com\n0\n0\n')
stock=demo('stock_demo','2\n1\n5\n0\n0\n')
adjust=demo('adjust_demo','2\n4\nNOTE-010\n-3\n1\n0\n0\n')
def excerpt(lines, marker, count, last=False):
    hits=[i for i,line in enumerate(lines) if marker in line]
    return lines[hits[-1] if last else hits[0]:][:count]
contact_lines=contact.splitlines()
contact_start=contact_lines.index('CONTACT DIRECTORY')
contact_rows=contact_lines[contact_start:contact_start+4]
contact_found=next(line for line in contact_lines if 'Found: ' in line)
contact_found=contact_found[contact_found.index('Found: '):]
contact='\n'.join(contact_rows+['',contact_found])
stock_lines=stock.splitlines()
stock_start=next(i for i,line in enumerate(stock_lines) if 'STOCK REGISTER' in line)
stock_value=next(i for i,line in enumerate(stock_lines[stock_start:],stock_start) if line.startswith('Inventory value:'))
low_start=next(i for i,line in enumerate(stock_lines) if 'LOW-STOCK REPORT' in line)
stock='\n'.join(stock_lines[stock_start:stock_value+1]+['']+stock_lines[low_start:low_start+2])
adjust_lines=adjust.splitlines()
updated=next(line for line in adjust_lines if 'Stock updated: ' in line)
list_start=[i for i,line in enumerate(adjust_lines) if 'STOCK REGISTER' in line][-1]
list_value=next(i for i,line in enumerate(adjust_lines[list_start:],list_start) if line.startswith('Inventory value:'))
adjust='\n'.join([updated,'']+adjust_lines[list_start:list_value+1])
DATA.unlink(missing_ok=True)

NAVY='17365D'; LIGHT='F3F6F9'; GRAY='5B6573'
d=Document(); s=d.sections[0]; s.page_width=Inches(8.27); s.page_height=Inches(11.69)
s.top_margin=Inches(.68); s.bottom_margin=Inches(.62); s.left_margin=Inches(.72); s.right_margin=Inches(.72)
s.header_distance=Inches(.3); s.footer_distance=Inches(.3)
normal=d.styles['Normal']; normal.font.name='Aptos'; normal._element.rPr.rFonts.set(qn('w:eastAsia'),'Aptos'); normal.font.size=Pt(10); normal.font.color.rgb=RGBColor(32,40,51); normal.paragraph_format.space_after=Pt(4); normal.paragraph_format.line_spacing=1.05
for nm,sz in [('Heading 1',16),('Heading 2',11.5),('Heading 3',10)]:
    st=d.styles[nm]; st.font.name='Aptos Display'; st._element.rPr.rFonts.set(qn('w:eastAsia'),'Aptos Display'); st.font.size=Pt(sz); st.font.bold=True; st.font.color.rgb=RGBColor.from_string(NAVY); st.paragraph_format.space_before=Pt(1); st.paragraph_format.space_after=Pt(6); st.paragraph_format.keep_with_next=True
h=s.header.paragraphs[0]; h.alignment=WD_ALIGN_PARAGRAPH.RIGHT; r=h.add_run('IT WORKSHOP  |  PYTHON MINI PROJECT'); r.bold=True; r.font.size=Pt(8); r.font.color.rgb=RGBColor.from_string(GRAY)
f=s.footer.paragraphs[0]; f.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=f.add_run('Contact Directory & Stock Tracker  |  CSE B  |  Page '); r.font.size=Pt(8); r.font.color.rgb=RGBColor.from_string(GRAY); fld=OxmlElement('w:fldSimple'); fld.set(qn('w:instr'),'PAGE'); f._p.append(fld)
def shade(c,color):
    sh=OxmlElement('w:shd'); sh.set(qn('w:fill'),color); c._tc.get_or_add_tcPr().append(sh)
def para(t='',bold=False,italic=False,align=None):
    p=d.add_paragraph();
    if align is not None: p.alignment=align
    r=p.add_run(t); r.bold=bold; r.italic=italic; return p
def heading(t,l=1): d.add_heading(t,l)
def table(head,rows,widths=None,size=8.4):
    t=d.add_table(rows=1,cols=len(head)); t.style='Table Grid'; t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.autofit=False
    for i,x in enumerate(head):
        c=t.rows[0].cells[i]; c.text=''; p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(1); r=p.add_run(str(x)); r.bold=True; r.font.size=Pt(size); r.font.color.rgb=RGBColor(255,255,255); shade(c,NAVY)
    for ri,row in enumerate(rows):
        cells=t.add_row().cells
        for i,x in enumerate(row):
            c=cells[i]; c.text=''; c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER; p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(1); r=p.add_run(str(x)); r.font.size=Pt(size)
            if ri%2: shade(c,LIGHT)
    if widths:
        for row in t.rows:
            for i,w in enumerate(widths): row.cells[i].width=Inches(w)
    d.add_paragraph().paragraph_format.space_after=Pt(0)
def bullets(items):
    for x in items:
        p=d.add_paragraph(style='List Bullet'); p.paragraph_format.space_after=Pt(2); p.paragraph_format.left_indent=Inches(.2); p.add_run(x)
def numbered(items):
    for x in items:
        p=d.add_paragraph(style='List Number'); p.paragraph_format.space_after=Pt(2); p.add_run(x)
def code(txt,size=8):
    for line in txt.splitlines():
        p=d.add_paragraph(); p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.0; p.paragraph_format.keep_together=True
        r=p.add_run(line if line else ' '); r.font.name='Consolas'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'Consolas'); r.font.size=Pt(size); r.font.color.rgb=RGBColor.from_string('263238')
def output(txt,size=7.4):
    for line in txt.rstrip().splitlines():
        p=d.add_paragraph(); p.paragraph_format.left_indent=Inches(.1); p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.0; sh=OxmlElement('w:shd'); sh.set(qn('w:fill'),'F1F4F7'); p._p.get_or_add_pPr().append(sh)
        r=p.add_run(line if line else ' '); r.font.name='Consolas'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'Consolas'); r.font.size=Pt(size); r.font.color.rgb=RGBColor.from_string('1E344A')
def page(): d.add_page_break()

# 1 Cover
p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(25); r=p.add_run('BUDGE BUDGE INSTITUTE OF TECHNOLOGY, KOLKATA'); r.bold=True; r.font.size=Pt(15); r.font.color.rgb=RGBColor.from_string(NAVY)
p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(28); r=p.add_run('CONTACT DIRECTORY\n& STOCK TRACKER'); r.bold=True; r.font.size=Pt(25); r.font.color.rgb=RGBColor.from_string(NAVY)
p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run('IT Workshop (Python) Mini Project Report'); r.font.size=Pt(13); r.font.color.rgb=RGBColor.from_string(GRAY)
p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run('A dictionary-based console application for contacts and inventory'); r.italic=True; r.font.size=Pt(10)
table(['Project information','Details'],[('Subject','Programming with Python'),('Subject code','PCC-CS393'),('Department / section','Computer Science & Engineering / CSE B'),('Academic year','2026-2027'),('Assigned project no.','7'),('Group number','[Enter group number]')],[2.0,4.7],9)
table(['Group member','University roll number'],[('[Member 1 name]','[Roll number]'),('[Member 2 name]','[Roll number]'),('[Member 3 name]','[Roll number]'),('[Member 4 name]','[Roll number]')],[3.5,3.2],9)
para('Submitted to the Department of Computer Science & Engineering',align=WD_ALIGN_PARAGRAPH.CENTER)

# 2
page(); heading('Project Overview and Report Guide')
para('Contact Directory & Stock Tracker combines a small contact directory and stock register in one Python console application. Contact and product records are nested dictionaries, retrieved by unique keys, updated through dictionary methods, and displayed by iterating over entries. The program saves both dictionaries in a local JSON file so that records remain available between runs.')
heading('Report contents',2); table(['Section','Content'],[('1','Abstract, problem statement and objectives'),('2','Scope, users and real-world context'),('3','Requirements and operating environment'),('4','Application design and data model'),('5','Dictionary concepts and algorithms'),('6','Program implementation: source code'),('7','Running the project and persistence'),('8','Manual validation and observed results'),('9','Actual console outputs'),('10','Limitations, future work and conclusion'),('11','References')],[.8,5.9],8.8)
heading('Project at a glance',2); table(['Area','Application capability'],[('Contacts','Add, list, search, update and delete contact records.'),('Inventory','Add products, edit details, adjust stock and list products.'),('Monitoring','Identify low stock and calculate inventory value.'),('Storage','Local JSON persistence using Python standard-library modules.'),('Technical focus','Dictionary creation, safe lookup, iteration, update and removal.')],[1.3,5.4],8.6)
para('The deliverable described here is a terminal application. It does not claim to implement a website.')

# 3
page(); heading('1. Abstract, Problem Statement and Objectives')
heading('1.1 Abstract',2); para('This project is a menu-driven application written entirely in Python. It helps a small office, campus store or student enterprise maintain contact details and basic product inventory. Contacts and products are represented by nested dictionaries and keyed by normalized email addresses and stock-keeping units (SKUs). The program validates common input, supports routine record operations and saves its data locally in JSON format. The implementation demonstrates the assigned topic: creating, retrieving, updating, iterating over and removing dictionary records.')
heading('1.2 Problem statement',2); para('Small organizations may keep customer and supplier details in one list and product quantities in a separate notebook. Manual updates can leave duplicate contacts, outdated phone numbers or stock counts that no longer reflect sales. A lightweight tool can make records easier to locate and revise. This project addresses that need with one console interface for contact and inventory workflows.')
heading('1.3 Objectives',2); bullets(['Represent contacts and products as dictionaries with named fields.','Use email and SKU as unique keys for direct lookup.','Demonstrate dict.get(), dict.update(), dict.items(), dict.pop() and dict.setdefault().','Support add, list, search, update and delete operations for contacts.','Support product creation, detail edits, quantity adjustments and low-stock reporting.','Reject invalid numeric input and stock changes that would create negative inventory.','Persist both dictionaries with Python’s built-in json module.'])
heading('1.4 Intended outcome',2); para('A user selects a menu action, enters values and sees the result immediately. The application saves changes to contact_stock_data.json beside the Python file.')

# 4
page(); heading('2. Scope, Users and Real-World Context')
heading('2.1 Users and setting',2); para('The intended user is a single operator at a small counter, campus store, workshop or student club. The design assumes one person uses one local data file at a time. The sample names and phone numbers are fictional; the email addresses use example.com.')
heading('2.2 Practical scenarios',2); table(['Scenario','Action','Result'],[('Find a supplier','Search by email.','Display matching name, phone and category.'),('Record a contact','Enter unique email and details.','Add and save the contact.'),('Receive goods','Increase quantity for a SKU.','Save updated stock.'),('Record a sale','Decrease quantity for a SKU.','Save only if quantity stays non-negative.'),('Plan a reorder','Open low-stock report.','List products at or below reorder level.'),('Estimate stock value','List products.','Sum price multiplied by quantity.')],[1.2,2.5,3.0],8.2)
heading('2.3 Scope boundaries',2); bullets(['Includes local single-user record management, menus, basic validation and JSON persistence.','Excludes web or graphical interface, cloud sync, accounts, barcode scanning, tax calculations and concurrent editing.','The project is a teaching demonstration; real deployment would require backups and stronger data controls.'])
heading('2.4 Real-world value',2); para('A keyed contact record reduces repeated searching. Stock summaries make quantities and reorder thresholds visible. The limited scope keeps the application understandable in an IT Workshop while supporting realistic small-business tasks.')

# 5
page(); heading('3. Requirements and Operating Environment')
heading('3.1 Functional requirements',2); table(['ID','Requirement'],[('FR-01','Show a main menu for contacts, stock and exit.'),('FR-02','List, add, search, update and delete contacts.'),('FR-03','List and add products with SKU, name, price, quantity and reorder level.'),('FR-04','Update product name, unit price and reorder level.'),('FR-05','Adjust quantities without allowing negative stock.'),('FR-06','Report products at or below reorder level.'),('FR-07','Calculate inventory value from price multiplied by quantity.'),('FR-08','Save changes locally and reload them at startup.'),('FR-09','Show clear errors for missing records and invalid input.')],[.7,6.0],8.3)
heading('3.2 Quality requirements',2); bullets(['Usability: short prompts and clear choices.','Reliability: reject an invalid stock decrease before saving.','Maintainability: group related record fields in nested dictionaries.','Portability: use only Python standard-library modules.','Privacy: use fictional records; the local JSON file is not encrypted.'])
heading('3.3 Software and hardware',2); table(['Component','Requirement'],[('Operating system','Windows, macOS or Linux terminal.'),('Language','Python 3.'),('Libraries','json and pathlib from the standard library.'),('Interface','Text-based terminal.'),('Storage','Writable folder for the script and JSON file.'),('Hardware','General-purpose computer able to run Python 3.')],[1.7,5.0],8.7)

# 6
page(); heading('4. Application Design and Data Model')
heading('4.1 High-level structure',2); para('main() loads data and controls menus. Contact and stock functions operate on dictionaries passed to them. save_data() writes both dictionaries to JSON after successful changes and again on exit.')
table(['Component','Responsibility'],[('main()','Load records, route menus and save on exit.'),('Contact functions','Display and modify the contacts dictionary.'),('Stock functions','Modify products and calculate status/value.'),('read_* helpers','Accept required text and validate numeric input.'),('load_data / save_data','Read and write UTF-8 JSON.')],[1.6,5.1],8.5)
heading('4.2 Record schema',2); table(['Dictionary','Key','Fields','Example'],[('contacts','Normalized email','name, phone, category','riya.sharma@example.com'),('products','Uppercase SKU','name, price, quantity, reorder_level','USB-016')],[1.1,1.25,2.0,2.3],8.1)
heading('4.3 Sample logical data',2); code('contacts = {"riya.sharma@example.com": {\n  "name": "Riya Sharma", "phone": "+91-90000-10001",\n  "category": "Supplier"}}\nproducts = {"USB-016": {"name": "16 GB USB Drive",\n  "price": 450.00, "quantity": 4, "reorder_level": 5}}',8.5)
para('Email keys are normalized using casefold(); SKUs are converted to uppercase. Consistent keys reduce duplicates caused only by letter case.')

# 7
page(); heading('5. Dictionary Concepts and Algorithms')
table(['Concept','Application','Purpose'],[('Create / assign','contacts[email] = record','Add record under unique key.'),('Safe retrieval','products.get(sku)','Avoid KeyError for missing key.'),('Update','record.update(changes)','Apply selected changes.'),('Iterate','products.items()','Visit key/value pairs for listing.'),('Remove','contacts.pop(email, None)','Delete safely and detect missing key.'),('Default dictionary','data.setdefault("contacts", {})','Create absent container.')],[1.2,2.6,2.9],8.0)
heading('5.1 Contact search algorithm',2); numbered(['Read an email; trim spaces and normalize letter case.','Retrieve the record using contacts.get(email).','If absent, display a not-found message; otherwise show fields.'])
heading('5.2 Stock adjustment algorithm',2); numbered(['Read and uppercase the SKU; retrieve its product with get().','Read an integer adjustment; a minus sign represents a sale.','Compute current quantity plus adjustment.','Reject the adjustment if the result is negative.','Save the new quantity and confirm it to the user.'])
heading('5.3 Inventory summary',2); para('The program iterates through products.items(). It calculates each line value as price multiplied by quantity, marks a product low when quantity is less than or equal to its reorder level, and sums line values for the total inventory value.')

# 8
page(); heading('6. Control Flow, Validation and Design Decisions')
heading('6.1 Application flow',2); code('Start -> load dictionaries -> display main menu\n  -> open Contacts or Stock submenu\n  -> collect and validate input\n  -> retrieve or update dictionary record\n  -> save JSON after successful change\n  -> return to menu until Exit -> save -> stop',9)
heading('6.2 Validation rules',2); table(['Input','Rule','Invalid response'],[('Required text','Cannot be blank.','Repeat prompt.'),('Menu choice','Must match menu option.','Show valid choices.'),('Price','Number >= 0.','Repeat prompt.'),('Quantity / level','Whole number >= 0.','Repeat prompt.'),('Stock change','Whole number; result >= 0.','Reject; keep prior quantity.'),('Record key','Must exist for search/edit.','Show not-found message.')],[1.2,2.5,3.0],8)
heading('6.3 Design choices',2); bullets(['Email and SKU provide direct dictionary keys.','Nested dictionaries keep fields for one record together.','JSON is readable and is available in the standard library.','One local file keeps setup simple but does not support concurrent users.','Validation occurs before values are saved.'])

# 9-12 source listing
lines=APP.read_text(encoding='utf-8').splitlines()
chunks=[lines[i:i+62] for i in range(0,len(lines),62)]
for n,chunk in enumerate(chunks,1):
    page(); heading(f'Appendix A.{n}  Python Source Code')
    para('Runnable source listing from Contact_Directory_Stock_Tracker.py.',italic=True)
    offset=(n-1)*62
    code('\n'.join(f'{offset+i+1:04d}  {line}' for i,line in enumerate(chunk)),7.0)

# next content pages
page(); heading('7. Running the Project and Data Persistence')
heading('7.1 Run instructions',2); numbered(['Save the Python file in a writable folder.','Open a terminal in that folder.','Run python Contact_Directory_Stock_Tracker.py (or py Contact_Directory_Stock_Tracker.py on Windows).','Choose 1 for contacts, 2 for stock, or 0 to save and exit.','The JSON data file is created beside the program when data is saved.'])
heading('7.2 Persistence behavior',2); para('At startup, load_data() reads JSON and reconstructs both dictionaries. On first run, the program starts with sample records. Successful changes are saved immediately, and exit saves again. If JSON is invalid or missing the expected dictionary structures, the program reports a problem and starts with sample data. It does not maintain a backup of a damaged file.')
heading('7.3 Example JSON record',2); code('{"products": {"USB-016": {"name": "16 GB USB Drive",\n  "price": 450.0, "quantity": 4, "reorder_level": 5}}}',8)
heading('7.4 Data care',2); para('The JSON file is plain text. Keep it in a suitably protected folder and make a backup before replacing or moving it. Use fictional details during demonstrations. Real deployment would require access controls and a recovery plan.')

page(); heading('8. Manual Validation and Observed Results')
para('The following functional checks were run against the supplied Python program. Demonstration records were restored between sessions so output examples start from a known state.')
table(['ID','Action','Expected behavior','Observed'],[('V-01','List contacts','Show stored contacts.','Passed; two shown.'),('V-02','Search Riya by email','Return matching record.','Passed.'),('V-03','List products','Show quantity, status and total.','Passed; three shown.'),('V-04','Low-stock report','List products at/below level.','Passed; USB-016 shown.'),('V-05','Reduce NOTE-010 by 3','12 becomes 9 and saves.','Passed.'),('V-06','Reduce quantity below zero','Reject and preserve old quantity.','Passed in manual run.'),('V-07','Search unknown key','Show not-found message.','Passed in manual run.'),('V-08','Exit and restart','Save and reload data.','Passed in manual run.')],[.55,1.55,2.6,2.0],7.5)
heading('8.1 Sample record set',2); table(['Record','Key','Values'],[('Contact','riya.sharma@example.com','Riya Sharma, supplier'),('Product','PEN-001','Rs. 10; 40 units'),('Product','NOTE-010','Rs. 55; 12 units'),('Product','USB-016','Rs. 450; 4 units; reorder at 5')],[.9,2.3,3.5],8)

page(); heading('9. Actual Program Output - Contact Directory')
para('Exact output excerpts captured from a real run of the supplied Python program. The session lists contacts and searches by normalized email.')
output(contact,7.3)
para('Observed result: both sample contacts were printed and the requested supplier record was found without an exception.')

page(); heading('9. Actual Program Output - Stock Tracker')
para('Exact output excerpts captured from two real program sessions. The first shows product records, calculated value and low-stock status. The second changes notebook stock and lists products again.')
output(stock,7.0); heading('Stock adjustment session',2); output(adjust,7.0)
para('Observed result: USB-016 is flagged at 4 units against a reorder level of 5. NOTE-010 decreases from 12 to 9 after a -3 adjustment.')

page(); heading('10. Limitations, Future Work and Conclusion')
heading('10.1 Limitations',2); bullets(['Terminal interface only; no browser or graphical interface.','Local JSON is unencrypted and intended for one user at a time.','No audit history records who changed a value or when.','Invalid data falls back to starter records; no automatic recovery exists.','The project is a workshop example, not a commercial point-of-sale system.'])
heading('10.2 Future enhancements',2); bullets(['Add timestamped backup and restore.','Keep a transaction history for stock movements.','Add CSV import/export and automated unit tests.','Validate email and phone formats more thoroughly.','A future advanced edition could use a database and authenticated multi-user interface.'])
heading('10.3 Conclusion',2); para('The project applies Python dictionaries to a practical record-management task. Contacts and products are nested dictionaries located by email or SKU, safely retrieved with get(), updated with update(), removed with pop(), and displayed by iterating over items(). Console menus connect those data structures to ordinary contact and stock workflows. JSON persistence provides continuity between runs while keeping the project within Python’s standard library. The code and captured output make the assigned dictionary techniques visible in an IT Workshop setting.')

page(); heading('11. References and Project Notes')
heading('11.1 References',2); para('Python Software Foundation. “Built-in Types - Mapping Types - dict.” Python 3 documentation. https://docs.python.org/3/library/stdtypes.html#mapping-types-dict')
para('Python Software Foundation. “json - JSON encoder and decoder.” Python 3 documentation. https://docs.python.org/3/library/json.html')
para('Python Software Foundation. “pathlib - Object-oriented filesystem paths.” Python 3 documentation. https://docs.python.org/3/library/pathlib.html')
heading('11.2 Project notes',2); bullets(['Programming language: Python only.','Interface: local command-line application; no website is claimed.','Data structures: dictionaries for contacts and product records.','Persistence: JSON file written and read by the Python application.','All sample personal details are fictional.'])
heading('Submission details to complete',2); table(['Field','Replace placeholder with'],[('Group number','[Your group number]'),('Member names','[Each member name]'),('University roll numbers','[Each roll number]'),('Submission date','[If required]')],[1.7,5.0],8.7)

path=OUT/'Contact_Directory_Stock_Tracker_Report.docx'; d.save(path)
print(f'Created {path}; source lines={len(lines)}; demo transcript lines={len(contact.splitlines())},{len(stock.splitlines())},{len(adjust.splitlines())}')
