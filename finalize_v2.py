from pathlib import Path
from datetime import date, datetime
import re
from io import BytesIO
from PIL import Image
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Inches, Pt

R=Path(__file__).resolve().parents[1]
# Fully standard MIT License text (full standard grant, conditions, and disclaimer).
(R/'LICENSE').write_text('''MIT License\n\nCopyright (c) 2026 Institutional-Administration-MIS Portfolio Contributors\n\nPermission is hereby granted, free of charge, to any person obtaining a copy\nof this software and associated documentation files (the "Software"), to deal\nin the Software without restriction, including without limitation the rights\nto use, copy, modify, merge, publish, distribute, sublicense, and/or sell\ncopies of the Software, and to permit persons to whom the Software is\nfurnished to do so, subject to the following conditions:\n\nThe above copyright notice and this permission notice shall be included in all\ncopies or substantial portions of the Software.\n\nTHE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR\nIMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,\nFITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE\nAUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER\nLIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,\nOUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE\nSOFTWARE.\n''',encoding='utf-8')

# Embed a single source of dashboard filter/search/sort/drill-down/export logic into the standalone HTML.
html_path=R/'dashboard'/'index.html'
page=html_path.read_text(encoding='utf-8')
markers=['const filt=','const filters=()=>','for(const s of unique(D.attendance.map(x=>x.status)))']
start=min((page.index(m) for m in markers if m in page),default=-1)
if start<0:raise RuntimeError('Dashboard logic insertion point not found')
old_tail="window.addEventListener('resize',draw);draw();"
if 'window.__dashboardTest=' in page[start:]:
    end=page.index('window.__dashboardTest=',start)
    end=page.index(';',end)+1
else:
    end=page.index(old_tail,start)+len(old_tail)
logic=(R/'dashboard'/'dashboard_logic.js').read_text(encoding='utf-8')
# Add attendance status values to the shared status filter; status choices from other modules remain present.
logic="""for(const s of unique(D.attendance.map(x=>x.status))){if(!Array.from($('recordStatus').options).some(o=>o.value===s)){const o=document.createElement('option');o.value=s;o.textContent=s;$('recordStatus').append(o);}}\n"""+logic
page=page[:start]+logic+page[end:]
page=page.replace('Export visible records CSV','Export filtered/search records CSV')
page=re.sub(r'(?:<div class="filter-note">.*?</div>\s*)+','',page)
page=re.sub(r'</section>\s*(?=<section class="grid" id="metrics">)','<div class="filter-note">Department, location and employee status scope employee-linked records; month and record status scope dated/status-controlled records. Headcount is point-in-time, so month and record-status filters do not change employee totals.</div></section>',page,count=1)
page=re.sub(r'(?:\.filter-note\{[^}]*\})+','.filter-note{width:100%;font-size:11px;color:var(--muted);padding:2px 1px 0}',page)
page=page.replace('.grid{display:grid;','.filter-note{width:100%;font-size:11px;color:var(--muted);padding:2px 1px 0}.grid{display:grid;',1) if '.filter-note{' not in page else page
html_path.write_text(page,encoding='utf-8')

# Prepare both workbooks with formula guards, bounded entry areas, explicit validation, and alerts.
YELLOW=PatternFill('solid',fgColor='FFF2CC'); BLUE=PatternFill('solid',fgColor='DDEBF7'); RED=PatternFill('solid',fgColor='FFC7CE')
input_sheets=['Employee Master','Department Master','Attendance Register','Leave Applications','Inward Correspondence','Outward Correspondence','Document Register','File Movement Register','Administrative Task Tracker']
for path in sorted((R/'workbooks').glob('*.xlsx')):
    blank='blank_template' in path.name
    wb=load_workbook(path)
    # Workbook-level named ranges enable valid cross-sheet dropdown lists in standard Excel/LibreOffice.
    for name,ref in [('EmployeeIDs',"'Employee Master'!$A$2:$A$1001"),('DepartmentIDs',"'Department Master'!$A$2:$A$1001"),('DocumentIDs',"'Document Register'!$A$2:$A$1001")]:
        wb.defined_names[name]=DefinedName(name,attr_text=ref)
    # Calculated leave balances and an explicit negative-balance warning column.
    ws=wb['Leave Balance']
    if ws['J1'].value!='Balance Alert':
        ws['J1']='Balance Alert'
    bal_end=1001 if blank else max(ws.max_row,151)
    for r in range(2,bal_end+1):
        ws.cell(r,4,f'=IF($A{r}="","",Configuration!$B$3)')
        ws.cell(r,5,f'=IF($A{r}="","",SUMIFS(\'Leave Applications\'!$F:$F,\'Leave Applications\'!$B:$B,$A{r},\'Leave Applications\'!$C:$C,"Casual Leave",\'Leave Applications\'!$H:$H,"Approved"))')
        ws.cell(r,6,f'=IF($A{r}="","",D{r}-E{r})')
        ws.cell(r,7,f'=IF($A{r}="","",Configuration!$B$4)')
        ws.cell(r,8,f'=IF($A{r}="","",SUMIFS(\'Leave Applications\'!$F:$F,\'Leave Applications\'!$B:$B,$A{r},\'Leave Applications\'!$C:$C,"Earned Leave",\'Leave Applications\'!$H:$H,"Approved"))')
        ws.cell(r,9,f'=IF($A{r}="","",G{r}-H{r})')
        ws.cell(r,10,f'=IF($A{r}="","",IF(OR(F{r}<0,I{r}<0),"NEGATIVE BALANCE","OK"))')
    ws.conditional_formatting.add(f'F2:F{bal_end}',CellIsRule(operator='lessThan',formula=['0'],fill=RED))
    ws.conditional_formatting.add(f'I2:I{bal_end}',CellIsRule(operator='lessThan',formula=['0'],fill=RED))
    ws.conditional_formatting.add(f'J2:J{bal_end}',CellIsRule(operator='equal',formula=['"NEGATIVE BALANCE"'],fill=RED))

    # Formula columns use blank-safe predicates, so empty template rows do not create phantom dates/statuses.
    for sn,col,formula in [
        ('Attendance Register',8,lambda r:f'=IF(A{r}="","",TEXT(C{r},"yyyy-mm"))'),
        ('Attendance Register',9,lambda r:f'=IF(A{r}="","",IF(OR(D{r}="Present",D{r}="Work From Home"),1,0))'),
        ('Inward Correspondence',14,lambda r:f'=IF(A{r}="","",IF(AND(H{r}<>"Closed",G{r}<TODAY()),"OVERDUE",IF(H{r}="Closed","Closed","Open")))'),
        ('Outward Correspondence',14,lambda r:f'=IF(A{r}="","",IF(AND(H{r}<>"Closed",G{r}<TODAY()),"OVERDUE",IF(H{r}="Closed","Closed","Open")))'),
        ('Document Register',11,lambda r:f'=IF(A{r}="","",IF(AND(H{r}<>"Filed",H{r}<>"Archived",G{r}<TODAY()),"OVERDUE","OK"))'),
        ('Administrative Task Tracker',12,lambda r:f'=IF(A{r}="","",IF(AND(H{r}<>"Completed",F{r}<TODAY()),"OVERDUE","OK"))')]:
        sh=wb[sn]; nrows=1000 if blank else max(0,sh.max_row-1)
        for r in range(2,nrows+2):sh.cell(r,col,formula(r))
    # Monthly MIS: native date boundaries avoid text-vs-serial comparisons and invalid dates such as February 31.
    mis=wb['Monthly MIS']
    if mis['A2'].value=='Month':
        mis.delete_rows(2,1)
    for r in range(2,14):
        startdate=f'DATE(VALUE(LEFT($A{r},4)),VALUE(RIGHT($A{r},2)),1)'
        nextdate=f'EDATE({startdate},1)'
        mis.cell(r,3,f'=COUNTIFS(\'Attendance Register\'!$C:$C,">="&{startdate},\'Attendance Register\'!$C:$C,"<"&{nextdate})')
        mis.cell(r,4,f'=SUMIFS(\'Attendance Register\'!$I:$I,\'Attendance Register\'!$C:$C,">="&{startdate},\'Attendance Register\'!$C:$C,"<"&{nextdate})')
        mis.cell(r,5,f'=IFERROR(D{r}/C{r},0)')
        mis.cell(r,6,f'=SUMIFS(\'Leave Applications\'!$F:$F,\'Leave Applications\'!$D:$D,">="&{startdate},\'Leave Applications\'!$D:$D,"<"&{nextdate},\'Leave Applications\'!$H:$H,"Approved")')
        mis.cell(r,7,f'=COUNTIFS(\'Leave Applications\'!$G:$G,">="&{startdate},\'Leave Applications\'!$G:$G,"<"&{nextdate},\'Leave Applications\'!$H:$H,"Pending")')
        mis.cell(r,8,f'=COUNTIFS(\'Inward Correspondence\'!$F:$F,">="&{startdate},\'Inward Correspondence\'!$F:$F,"<"&{nextdate},\'Inward Correspondence\'!$H:$H,"<>Closed",\'Inward Correspondence\'!$H:$H,"<>")')
        mis.cell(r,9,f'=COUNTIFS(\'Outward Correspondence\'!$F:$F,">="&{startdate},\'Outward Correspondence\'!$F:$F,"<"&{nextdate},\'Outward Correspondence\'!$H:$H,"<>Closed",\'Outward Correspondence\'!$H:$H,"<>")')
        mis.cell(r,10,f'=COUNTIFS(\'Administrative Task Tracker\'!$F:$F,"<"&{nextdate},\'Administrative Task Tracker\'!$F:$F,"<>",\'Administrative Task Tracker\'!$H:$H,"<>Completed",\'Administrative Task Tracker\'!$H:$H,"<>")')
    for tab in mis.tables.values():tab.ref='A1:J13'
    # Executive summary: bounded ranges and blank-safe counts prevent empty rows inflating KPIs.
    dash=wb['Executive Dashboard']
    metrics={
        'A6':"=COUNTA('Employee Master'!A2:A1001)",
        'D6':"=COUNTIF('Employee Master'!I2:I1001,\"Active\")",
        'G6':"=COUNTIF('Leave Applications'!H2:H5001,\"Pending\")",
        'A9':"=COUNTIFS('Inward Correspondence'!H2:H5001,\"<>Closed\",'Inward Correspondence'!H2:H5001,\"<>\")",
        'D9':"=COUNTIFS('Administrative Task Tracker'!H2:H1001,\"<>Completed\",'Administrative Task Tracker'!H2:H1001,\"<>\")",
        'G9':"=COUNTA('Document Register'!A2:A1001)"}
    for cell,formula in metrics.items():dash[cell]=formula
    dash['A3']='Calculated snapshot; headcount is not month/status scoped. Detailed filters are in the offline HTML dashboard.'
    for i in range(8):
        rr=13+i; did=['AST','INS','COMP','ENG','ADM','FIN','LIB','OBS'][i]
        dash.cell(rr,2,f'=COUNTIFS(\'Employee Master\'!$D$2:$D$1001,"{did}",\'Employee Master\'!$I$2:$I$1001,"Active")')
    # Data quality coverage includes negative balances and validates formula-derived check outcomes.
    q=wb['Data Quality and Validation']
    if q.max_row<10 or q['B10'].value!='Leave balances are non-negative':
        q.cell(10,1,'QC09');q.cell(10,2,'Leave balances are non-negative')
    q.cell(10,3,'=IF(COUNTIF(\'Leave Balance\'!$F$2:$F$1001,"<0")+COUNTIF(\'Leave Balance\'!$I$2:$I$1001,"<0")=0,"Pass","Review")')
    q.cell(10,4,'Pass');q.cell(10,5,'=IF(C10=D10,"PASS","REVIEW")');q.cell(10,6,'Negative balances are surfaced, not silently clamped.')
    for tab in q.tables.values():tab.ref='A1:F10'
    for sh in wb.worksheets:
        sh.sheet_view.showGridLines=False
        # Apply input/formula visual distinction in operational tables; formula cells are not disguised as inputs.
        if sh.title in input_sheets or sh.title=='Leave Balance':
            end=1001 if blank else max(sh.max_row,2)
            for row in sh.iter_rows(min_row=2,max_row=end,min_col=1,max_col=sh.max_column):
                for cell in row:
                    if isinstance(cell.value,str) and cell.value.startswith('='):cell.fill=BLUE
                    elif sh.title in input_sheets or cell.column in [1,2,3,4,7]:cell.fill=YELLOW
        # Expand input table capacity only in the blank template (1,000 prepared data rows).
        if blank and sh.title in input_sheets+['Leave Balance']:
            for tab in sh.tables.values():
                tab.ref=f'A1:{get_column_letter(sh.max_column)}1001'
                if tab.autoFilter:tab.autoFilter.ref=tab.ref
            sh.auto_filter.ref=f'A1:{get_column_letter(sh.max_column)}1001'
    # Add/extend named-range dropdowns for relational IDs and fixed controlled vocabularies.
    lists={
        'Employee Master':{'D':'=DepartmentIDs'},
        'Department Master':{'C':'=EmployeeIDs','D':'"Bengaluru Campus,Kavalur Observatory,Hanle Observatory,Gauribidanur Field Station,Pune Liaison Office"'},
        'Attendance Register':{'B':'=EmployeeIDs'},
        'Leave Applications':{'B':'=EmployeeIDs','I':'=EmployeeIDs'},
        'Inward Correspondence':{'B':'=EmployeeIDs','C':'=DepartmentIDs','J':'=EmployeeIDs'},
        'Outward Correspondence':{'B':'=EmployeeIDs','C':'=DepartmentIDs','J':'=EmployeeIDs'},
        'Document Register':{'D':'=DepartmentIDs','E':'=EmployeeIDs'},
        'File Movement Register':{'B':'=DocumentIDs','C':'=EmployeeIDs','D':'=EmployeeIDs'},
        'Administrative Task Tracker':{'C':'=DepartmentIDs','D':'=EmployeeIDs'}}
    for sn,fields in lists.items():
        sh=wb[sn]
        for col,formula in fields.items():
            target=f'{col}2:{col}1001'
            if not any(str(dv.sqref)==target and dv.type=='list' for dv in sh.data_validations.dataValidation):
                sh.add_data_validation(DataValidation(type='list',formula1=formula,allow_blank=True));sh.data_validations.dataValidation[-1].add(target)
    wb.calculation.fullCalcOnLoad=True;wb.calculation.forceFullCalc=True;wb.calculation.calcMode='auto'
    wb.save(path)

# Tighten paragraph rhythm consistently to avoid sparse trailing pages while preserving page breaks in forms.
for p in list((R/'documentation').glob('*.docx'))+list((R/'templates').glob('*.docx')):
    doc=Document(p)
    for sec in doc.sections:
        sec.top_margin=Inches(.60);sec.bottom_margin=Inches(.60);sec.left_margin=Inches(.72);sec.right_margin=Inches(.72)
    for style in doc.styles:
        if style.type==1:
            if style.name=='Normal':style.font.size=Pt(9.5)
    for para in doc.paragraphs:
        para.paragraph_format.space_after=Pt(4)
        para.paragraph_format.line_spacing=1.0
        if 'Export visible records CSV downloads the filtered records.' in para.text:
            para.text=para.text.replace('Export visible records CSV downloads the filtered records.','Export filtered/search records CSV downloads all matching records.')
    if p.name=='user_manual.docx' and doc.inline_shapes:
        shape=doc.inline_shapes[0]
        rel_id=shape._inline.graphic.graphicData.pic.blipFill.blip.embed
        image=Image.open(BytesIO(doc.part.related_parts[rel_id].blob))
        aspect=image.height/image.width
        shape.width=Inches(3.6)
        shape.height=Inches(3.6*aspect)
    doc.save(p)

readme='''# Administrative Records & Establishment Management System — V2\n\n**Independent fictional portfolio simulation.** Not an official IIA system. Every dataset is synthetic; do not place live personnel or confidential government information in these files.\n\n## Contents and generated volumes\n- 150 employees, 8 departments, 5 locations, weekday attendance across 2026 (39,150 rows).\n- 500 leave applications, 500 inward and 500 outward correspondence records, 300 documents, 600 file movements, and 250 tasks.\n- Populated and blank XLSX workbooks; nine CSV datasets; relational SQLite database; 30 SQL queries; standalone offline HTML dashboard.\n- Editable project report, SOP, illustrated user manual, ten administrative document forms, interview guide, QA report (Markdown and PDF), rendered DOCX review PDFs, and changelog.\n\n## Dashboard behavior\nOpen `dashboard/index.html` in a current browser; it works offline with no API or network dependency. Department, location and employee-status filters scope employee-linked records. Month and record-status filters scope dated/status-controlled operational records. Point-in-time employee headcount is intentionally not changed by month or record-status filters. The record explorer includes attendance, leave, correspondence, documents and tasks; its search, sortable headers and row details apply to the current filtered set. CSV export contains **all records matching the active filters and search**, not only the 250 rows currently rendered in the table viewport. The “record status” selector contains values used by different register types; selecting a value naturally excludes other record types without that status.\n\n## Workbooks\n`workbooks/administration_mis_demo.xlsx` is the populated example; `workbooks/administration_mis_blank_template.xlsx` has empty input registers with prepared table capacity, controlled dropdowns, blank-safe formula columns, leave-balance and monthly MIS formulas, alerts and the executive summary. Insert a new fictional department first when using a department ID not already in the list. Formula cells are blue; entry cells are pale yellow. Leave balances are not clamped to zero: negative balances are flagged for review. Monthly date criteria use real date serial boundaries (month start inclusive, next-month start exclusive).\n\n## SQL, setup and free tools\nThe database is `database/administration_mis.sqlite`; schema and reporting statements are in `sql/`. Mermaid and rendered PNG ERDs are in `sql/erd.mmd` and `sql/erd.png`. To view/edit office files without paid Microsoft software, use LibreOffice Calc/Writer; use `sqlite3` or a free SQLite viewer for the database.\n\nFor regeneration, install `requirements.txt`, then run `python3 generate_project.py` followed by `python3 testing/finalize_v2.py`. Run `python3 testing/run_qa.py` for the reproducible validation suite. The extended suite uses LibreOffice, Chromium/Playwright, and Poppler tools when available; each unavailable test is reported as **UNVERIFIED**, not passed.\n\n## Quality and compatibility disclosure\nSee `testing/qa_report.md` and `testing/qa_report.pdf`. Browser interactions were automated against Chromium in the build environment. DOCX files were converted with LibreOffice and every rendered page was reviewed as page images. Spreadsheet formula results were recalculated and smoke-tested with LibreOffice Calc. **Native Microsoft Excel and Microsoft Word were not available and have not been tested; native compatibility is unverified.** Chromium results do not establish behavior in every browser; other browsers and accessibility assistive technologies are also unverified.\n\n## Limitations\nThis portfolio simulation is not production software. It has no authentication, access control, encryption, concurrent editing, actual institutional approvals or retention/back-up controls. Leave entitlements, deadlines and status meanings are illustrative. Spreadsheet calculations depend on the spreadsheet application's formula engine.\n\n## UDC role alignment\nDemonstrates structured record entry and maintenance, correspondence handling, file movement traceability, attendance and leave summaries, task follow-up, routine MIS reporting, data-quality checks and office documentation. See `documentation/interview_preparation.docx`.\n\n## License and disclaimer\nThe software is provided under the standard MIT License in `LICENSE`. Data is synthetic demonstration content, and no affiliation or endorsement by the Indian Institute of Astrophysics is implied.\n'''
(R/'README.md').write_text(readme,encoding='utf-8')
print('V2 corrections applied: dashboard logic embedded; both workbooks corrected; license, DOCX rhythm, README updated.')
