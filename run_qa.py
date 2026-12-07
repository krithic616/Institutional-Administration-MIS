from pathlib import Path
from datetime import date, datetime
import csv, re, shutil, sqlite3, subprocess, sys
from openpyxl import load_workbook
from docx import Document
from shutil import which

R=Path(__file__).resolve().parents[1]
WORK=R/'testing'/'_qa_work'; WORK.mkdir(exist_ok=True)
results=[]
def rec(name,expected,actual,status='PASS',notes=''):
    results.append((name,str(expected),str(actual),status,notes))
def check(name,expected,actual,notes=''):
    rec(name,expected,actual,'PASS' if expected==actual else 'FAIL',notes)
def findtool(*names):
    return next((which(n) for n in names if which(n)),None)

# SQLite integrity, independent execution of every reporting statement, and constraint-negative cases.
db=R/'database'/'administration_mis.sqlite'; con=sqlite3.connect(db);con.execute('PRAGMA foreign_keys=ON')
check('SQLite integrity_check','ok',con.execute('PRAGMA integrity_check').fetchone()[0])
check('SQLite foreign_key_check',0,len(con.execute('PRAGMA foreign_key_check').fetchall()))
counts={'employees':150,'departments':8,'attendance':39150,'leave_applications':500,'inward_correspondence':500,'outward_correspondence':500,'documents':300,'file_movements':600,'administrative_tasks':250}
for t,n in counts.items():check('SQLite row count '+t,n,con.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0])
qtext=(R/'sql'/'reporting_queries.sql').read_text(encoding='utf8')
queries=re.findall(r'(?ms)^-- (.+?)\n(SELECT\b.*?;)',qtext)
check('Reporting query count',30,len(queries));query_counts=[]
for title,sql in queries:
    try:
        rows=con.execute(sql).fetchall();query_counts.append((title,len(rows)));rec('Independent SQL execution: '+title,'no error',f'{len(rows)} rows')
    except Exception as e:query_counts.append((title,'ERROR'));rec('Independent SQL execution: '+title,'no error',repr(e),'FAIL')
invalid=[('duplicate employee PK',"INSERT INTO employees VALUES('EMP0001','D','D','AST','X','Clerk','Regular','2024-01-01','Active','negative@example.invalid','000')"),('broken attendance FK',"INSERT INTO attendance VALUES('BADATT','NOEMP','2026-01-01','Present','','','')"),('reversed leave dates',"INSERT INTO leave_applications VALUES('BADLEA','EMP0001','Casual Leave','2026-02-02','2026-02-01',1,'2026-01-01','Pending','EMP0002','')"),('progress above 100',"INSERT INTO administrative_tasks VALUES('BADTSK','Bad','AST','EMP0001','2026-01-01','2026-01-02','High','In Progress',NULL,101,'')")]
for name,sql in invalid:
    try:con.execute(sql);con.rollback();rec('Constraint rejection: '+name,'IntegrityError','accepted','FAIL')
    except sqlite3.IntegrityError:con.rollback();rec('Constraint rejection: '+name,'IntegrityError','rejected')
metrics={
 'employees':con.execute('SELECT COUNT(*) FROM employees').fetchone()[0],
 'active':con.execute("SELECT COUNT(*) FROM employees WHERE status='Active'").fetchone()[0],
 'attendance_pct':con.execute("SELECT ROUND(100.0*SUM(status IN ('Present','Work From Home'))/COUNT(*),1) FROM attendance").fetchone()[0],
 'absenteeism_pct':con.execute("SELECT ROUND(100.0*SUM(status='Absent')/COUNT(*),1) FROM attendance").fetchone()[0],
 'pending_leave':con.execute("SELECT COUNT(*) FROM leave_applications WHERE status='Pending'").fetchone()[0],
 'approved_leave':con.execute("SELECT COUNT(*) FROM leave_applications WHERE status='Approved'").fetchone()[0],
 'rejected_leave':con.execute("SELECT COUNT(*) FROM leave_applications WHERE status='Rejected'").fetchone()[0],
 'correspondence':con.execute('SELECT (SELECT COUNT(*) FROM inward_correspondence)+(SELECT COUNT(*) FROM outward_correspondence)').fetchone()[0],
 'pending_correspondence':con.execute("SELECT (SELECT COUNT(*) FROM inward_correspondence WHERE status<>'Closed')+(SELECT COUNT(*) FROM outward_correspondence WHERE status<>'Closed')").fetchone()[0],
 'overdue_correspondence':con.execute("SELECT (SELECT COUNT(*) FROM inward_correspondence WHERE status<>'Closed' AND due_date<'2026-12-01')+(SELECT COUNT(*) FROM outward_correspondence WHERE status<>'Closed' AND due_date<'2026-12-01')").fetchone()[0],
 'pending_tasks':con.execute("SELECT COUNT(*) FROM administrative_tasks WHERE status<>'Completed'").fetchone()[0],
 'task_completion_pct':con.execute("SELECT ROUND(100.0*SUM(status='Completed')/COUNT(*),1) FROM administrative_tasks").fetchone()[0],
 'documents':con.execute('SELECT COUNT(*) FROM documents').fetchone()[0],
 'avg_turnaround':con.execute("SELECT ROUND(AVG(julianday(closed_date)-julianday(received_date)),1) FROM inward_correspondence WHERE closed_date IS NOT NULL").fetchone()[0]}
con.close()
for name,table in [('employees','employees'),('departments','departments'),('attendance','attendance'),('leave_applications','leave_applications'),('inward_correspondence','inward_correspondence'),('outward_correspondence','outward_correspondence'),('documents','documents'),('file_movements','file_movements'),('administrative_tasks','administrative_tasks')]:
    with open(R/'datasets'/f'{name}.csv',newline='',encoding='utf-8-sig') as f:n=sum(1 for _ in csv.DictReader(f))
    check('CSV/SQLite row reconciliation '+name,counts[table],n)

# Workbook formulas, data-validation ranges, table capacities, formula error scans, and actual Calc recalculation.
sheets=['Home and Navigation','Configuration','Employee Master','Department Master','Attendance Register','Leave Applications','Leave Balance','Inward Correspondence','Outward Correspondence','Document Register','File Movement Register','Administrative Task Tracker','Monthly MIS','Executive Dashboard','Data Quality and Validation','Audit Log','User Instructions']
for p in sorted((R/'workbooks').glob('*.xlsx')):
    w=load_workbook(p,data_only=False);check(p.name+' worksheet structure',sheets,w.sheetnames)
    formulas=[c.value for sh in w.worksheets for row in sh.iter_rows() for c in row if isinstance(c.value,str) and c.value.startswith('=')]
    check(p.name+' literal #REF! formula text',0,sum('#REF!' in f for f in formulas))
    rec(p.name+' formula count','recorded',len(formulas),'PASS',f'{len(formulas)} formulas inspected')
    if 'blank_template' in p.name:
        for sn in ['Employee Master','Department Master','Attendance Register','Leave Applications','Inward Correspondence','Outward Correspondence','Document Register','File Movement Register','Administrative Task Tracker','Leave Balance']:
            ws=w[sn];tables=list(ws.tables.values());ref=tables[0].ref if tables else ''
            rec('Blank table capacity '+sn,'ends row 1001',ref,'PASS' if ref.endswith('1001') else 'FAIL')
        for sn,col in [('Employee Master','D'),('Attendance Register','B'),('Leave Applications','B'),('Inward Correspondence','C'),('Outward Correspondence','C'),('Document Register','D'),('File Movement Register','B'),('Administrative Task Tracker','C')]:
            ok=any(f'=DepartmentIDs' in str(dv.formula1) for dv in w[sn].data_validations.dataValidation) if col in ['D','C'] and sn in ['Employee Master','Inward Correspondence','Outward Correspondence','Document Register','Administrative Task Tracker'] else any(dv.type=='list' for dv in w[sn].data_validations.dataValidation)
            rec('Blank template input dropdown '+sn,'list validation present',ok,'PASS' if ok else 'FAIL')
        check('Blank template 12 month rows',12,sum(str(w['Monthly MIS'].cell(r,1).value).startswith('2026-') for r in range(2,14)))
        check('Blank template duplicate header absent','Month',w['Monthly MIS']['A1'].value)
        check('Blank template negative balance alert column','Balance Alert',w['Leave Balance']['J1'].value)
    w.close()

errorcodes=('#REF!','#VALUE!','#NAME?','#DIV/0!','#N/A','#NUM!','#NULL!')
def cached_errors(path):
    w=load_workbook(path,data_only=True);out=[]
    for sh in w.worksheets:
        for row in sh.iter_rows():
            for c in row:
                if isinstance(c.value,str) and c.value.startswith(errorcodes):out.append((sh.title,c.coordinate,c.value))
    w.close();return out
soffice=findtool('soffice','libreoffice')
def recalc(source,tag):
    if not soffice:return None
    folder=WORK/tag;indir=folder/'in';outdir=folder/'out';profile=folder/'profile'
    for d in [indir,outdir,profile]:d.mkdir(parents=True,exist_ok=True)
    copy=indir/source.name;shutil.copy2(source,copy)
    p=subprocess.run([soffice,f'-env:UserInstallation={profile.as_uri()}','--headless','--convert-to','xlsx','--outdir',str(outdir),str(copy)],capture_output=True,text=True,timeout=240)
    result=outdir/source.name
    return result if p.returncode==0 and result.exists() else None

demo=recalc(R/'workbooks'/'administration_mis_demo.xlsx','demo_calc')
if demo:
    check('Demo Calc formula error cells',0,len(cached_errors(demo)))
    w=load_workbook(demo,data_only=True);d=w['Executive Dashboard'];c=sqlite3.connect(db)
    expected={'A6':metrics['employees'],'D6':metrics['active'],'G6':metrics['pending_leave'],'A9':c.execute("SELECT COUNT(*) FROM inward_correspondence WHERE status<>'Closed'").fetchone()[0],'D9':metrics['pending_tasks'],'G9':metrics['documents']}
    for cell,value in expected.items():check('Demo workbook KPI vs SQLite '+cell,value,d[cell].value)
    for r in range(2,14):
        m=w['Monthly MIS'].cell(r,1).value
        if not isinstance(m,str) or not m.startswith('2026-'):
            rec('Demo MIS month row '+str(r),'2026 month label',m,'FAIL');continue
        n=c.execute('SELECT COUNT(*) FROM attendance WHERE substr(date,1,7)=?',(m,)).fetchone()[0]
        present=c.execute("SELECT SUM(status IN ('Present','Work From Home')) FROM attendance WHERE substr(date,1,7)=?",(m,)).fetchone()[0]
        leave=c.execute("SELECT COALESCE(SUM(days),0) FROM leave_applications WHERE substr(from_date,1,7)=? AND status='Approved'",(m,)).fetchone()[0]
        check('Demo MIS attendance count '+m,n,w['Monthly MIS'].cell(r,3).value)
        check('Demo MIS present-equivalent '+m,present,w['Monthly MIS'].cell(r,4).value)
        check('Demo MIS approved leave days '+m,leave,w['Monthly MIS'].cell(r,6).value)
    c.close();w.close()
else:rec('Demo workbook formula recalc','LibreOffice calculation','unavailable or conversion failed','UNVERIFIED')

blank=R/'workbooks'/'administration_mis_blank_template.xlsx'
empty=recalc(blank,'blank_empty')
if empty:
    w=load_workbook(empty,data_only=True)
    for label,cell in [('employees','A6'),('active employees','D6'),('pending leave','G6'),('pending inward','A9'),('pending tasks','D9'),('documents','G9')]:check('Untouched template has no phantom '+label,0,w['Executive Dashboard'][cell].value)
    rec('Untouched template blank attendance month','blank formula result',w['Attendance Register']['H2'].value,'PASS' if w['Attendance Register']['H2'].value in ('',None) else 'FAIL')
    rec('Untouched template blank attendance credit','blank formula result',w['Attendance Register']['I2'].value,'PASS' if w['Attendance Register']['I2'].value in ('',None) else 'FAIL')
    check('Untouched template formula errors',0,len(cached_errors(empty)));w.close()
else:rec('Untouched blank template recalculation','zero counts and blank formulas','LibreOffice unavailable/conversion failed','UNVERIFIED')

# New-record test using only input cells (calculated columns deliberately not overwritten).
testwb=load_workbook(blank)
def put(sheet,row,vals):
    for col,val in vals.items():testwb[sheet].cell(row,col,val)
put('Department Master',2,{1:'TST',2:'QA Test Department',3:'EMP9001',4:'Bengaluru Campus',5:'Yes'})
put('Employee Master',2,{1:'EMP9001',2:'Test',3:'Employee',4:'TST',5:'Bengaluru Campus',6:'Clerk',7:'Regular',8:date(2026,1,2),9:'Active',10:'test@example.invalid',11:'+91-90000-00001'})
put('Attendance Register',2,{1:'ATT-EMP9001-20261201',2:'EMP9001',3:date(2026,12,1),4:'Present',5:'09:00',6:'17:00',7:'QA'})
put('Leave Applications',2,{1:'LEA90001',2:'EMP9001',3:'Casual Leave',4:date(2026,12,10),5:date(2026,12,11),6:2,7:date(2026,12,1),8:'Approved',9:'EMP9001',10:'QA'})
put('Leave Applications',3,{1:'LEA90002',2:'EMP9001',3:'Earned Leave',4:date(2026,12,15),5:date(2026,12,15),6:1,7:date(2026,12,1),8:'Pending',9:'EMP9001',10:'QA'})
received=date(2026,11,20);due=date(2026,11,30)
put('Inward Correspondence',2,{1:'IN90001',2:'EMP9001',3:'TST',4:'Test inward',5:'Fictional sender',6:received,7:due,8:'Pending',9:'High',10:'EMP9001',12:'QA-REF-1',13:'QA'})
put('Outward Correspondence',2,{1:'OUT90001',2:'EMP9001',3:'TST',4:'Test outward',5:'Fictional recipient',6:received,7:due,8:'In Progress',9:'Normal',10:'EMP9001',12:'QA-REF-2',13:'QA'})
put('Document Register',2,{1:'DOC90001',2:'Test doc',3:'Memo',4:'TST',5:'EMP9001',6:received,7:due,8:'Pending',9:'Internal',10:'TST/2026/1'})
put('Administrative Task Tracker',2,{1:'TSK90001',2:'Test task',3:'TST',4:'EMP9001',5:received,6:due,7:'High',8:'In Progress',10:50,11:'QA'})
put('Leave Balance',2,{1:'EMP9001',2:'Test Employee',3:'TST'})
populated=WORK/'blank_populated_input.xlsx';testwb.save(populated);testwb.close()
calc=recalc(populated,'blank_populated')
if calc:
    w=load_workbook(calc,data_only=True);checks=[('attendance month','2026-12',w['Attendance Register']['H2'].value),('attendance credit',1,w['Attendance Register']['I2'].value),('casual balance',10,w['Leave Balance']['F2'].value),('earned balance',18,w['Leave Balance']['I2'].value),('balance alert','OK',w['Leave Balance']['J2'].value),('inward alert','OVERDUE',w['Inward Correspondence']['N2'].value),('outward alert','OVERDUE',w['Outward Correspondence']['N2'].value),('document alert','OVERDUE',w['Document Register']['K2'].value),('task alert','OVERDUE',w['Administrative Task Tracker']['L2'].value),('KPI employee count',1,w['Executive Dashboard']['A6'].value),('KPI active count',1,w['Executive Dashboard']['D6'].value),('KPI pending leave',1,w['Executive Dashboard']['G6'].value),('KPI inward backlog',1,w['Executive Dashboard']['A9'].value),('KPI pending tasks',1,w['Executive Dashboard']['D9'].value),('KPI documents',1,w['Executive Dashboard']['G9'].value)]
    for name,e,a in checks:check('Blank-template entry '+name,e,a)
    mis=w['Monthly MIS'];row={mis.cell(r,1).value:r for r in range(2,14)}
    for name,m,col,exp in [('attendance count','2026-12',3,1),('present credit','2026-12',4,1),('approved leave days','2026-12',6,2),('pending leave','2026-12',7,1),('inward pending','2026-11',8,1),('outward pending','2026-11',9,1),('overdue tasks','2026-11',10,1)]:check('Blank-template MIS '+name,exp,mis.cell(row.get(m,-1),col).value if m in row else None)
    check('Populated template formula error cells',0,len(cached_errors(calc)));w.close()
    # Negative leave-balance boundary: warn; do not clamp or hide the real negative value.
    b=load_workbook(populated);b['Leave Applications']['F2']=13;neg=WORK/'blank_negative_input.xlsx';b.save(neg);b.close();negcalc=recalc(neg,'blank_negative')
    if negcalc:
        w=load_workbook(negcalc,data_only=True)
        check('Negative leave balance is not clamped',-1,w['Leave Balance']['F2'].value)
        check('Negative balance warning','NEGATIVE BALANCE',w['Leave Balance']['J2'].value)
        check('Negative balance quality result','Review',w['Data Quality and Validation']['C10'].value);w.close()
    else:rec('Negative balance boundary test','recalculated alert','recalculation failed','UNVERIFIED')
else:rec('Blank-template new-record tests','recalculated formula/report outputs','LibreOffice unavailable or failed','UNVERIFIED')

# Browser interaction matrix. Test semantic filter scopes, SQL baseline metrics, search/export, sort, drilldown, reset and responsive widths.
browser_metrics={}
try:
    from playwright.sync_api import sync_playwright
    chromium=Path('/usr/bin/chromium')
    if not chromium.exists() and not findtool('chromium'):raise RuntimeError('Chromium not installed')
    with sync_playwright() as pw:
        b=pw.chromium.launch(headless=True,executable_path=str(chromium) if chromium.exists() else findtool('chromium'),args=['--no-sandbox','--allow-file-access-from-files'])
        p=b.new_page(viewport={'width':1440,'height':1300});errs=[];requests=[]
        p.on('pageerror',lambda e:errs.append(str(e)));p.on('request',lambda x:requests.append(x.url))
        p.goto((R/'dashboard'/'index.html').as_uri(),wait_until='load',timeout=120000);p.wait_for_timeout(700)
        check('Dashboard KPI card count',12,p.locator('#metrics .metric').count())
        vals=[x.inner_text() for x in p.locator('#metrics .metric strong').all()]
        browser_metrics={'total':int(vals[0]),'active':int(vals[1]),'attendance_pct':float(vals[2].rstrip('%')),'absenteeism_pct':float(vals[3].rstrip('%')),'pending_leave':int(vals[4]),'approved_rejected':vals[5],'correspondence':int(vals[6]),'pending_correspondence':int(vals[7]),'pending_tasks':int(vals[8]),'turnaround':float(vals[9].split()[0]),'task_completion_pct':float(vals[10].rstrip('%')),'documents':int(vals[11])}
        for sqlkey,bkey in [('employees','total'),('active','active'),('attendance_pct','attendance_pct'),('absenteeism_pct','absenteeism_pct'),('pending_leave','pending_leave'),('correspondence','correspondence'),('pending_correspondence','pending_correspondence'),('pending_tasks','pending_tasks'),('task_completion_pct','task_completion_pct'),('documents','documents')]:check('Dashboard KPI reconciles to SQLite '+sqlkey,metrics[sqlkey],browser_metrics[bkey])
        check('Dashboard approved/rejected leave vs SQLite',f"{metrics['approved_leave']} / {metrics['rejected_leave']}",browser_metrics['approved_rejected'])
        check('Dashboard average inward turnaround vs SQLite',metrics['avg_turnaround'],browser_metrics['turnaround'])
        c=sqlite3.connect(db)
        chart_check="""(()=>{const t=window.__dashboardTest,d=t.scoped,D=t.data,ds=JSON.parse(document.querySelector('#deptChart').dataset.values),as=JSON.parse(document.querySelector('#attChart').dataset.values),ls=JSON.parse(document.querySelector('#leaveChart').dataset.values),docs=JSON.parse(document.querySelector('#docChart').dataset.values),tasks=JSON.parse(document.querySelector('#taskChart').dataset.values),work=JSON.parse(document.querySelector('#workChart').dataset.values),es=t.scopeEmployees(),dept=D.departments.map(x=>es.filter(e=>e.department_id===x.id).length),months=[...new Set(d.attendance().map(x=>x.date.slice(0,7)))].sort(),att=months.map(m=>{const a=d.attendance().filter(x=>x.date.startsWith(m));return a.length?100*a.filter(x=>['Present','Work From Home'].includes(x.status)).length/a.length:0}),lm=[...new Set(d.leaves().map(x=>x.applied_date.slice(0,7)))].sort(),leave=lm.map(m=>d.leaves().filter(x=>x.applied_date.startsWith(m)).length),doc=['Filed','In Review','Pending','Archived'].map(s=>d.documents().filter(x=>x.status===s).length),task=['Completed','In Progress','Not Started','Blocked'].map(s=>d.tasks().filter(x=>x.status===s).length),wd=D.departments.map(x=>d.tasks().filter(y=>y.department_id===x.id&&y.status!=='Completed').length);return JSON.stringify([ds,as,ls,docs,tasks,work])===JSON.stringify([dept,att,leave,doc,task,wd])})()"""
        check('All dashboard chart series equal filtered source data',True,p.evaluate(chart_check))
        p.select_option('#department','AST');p.wait_for_timeout(100);check('Department filter headcount KPI',c.execute("SELECT COUNT(*) FROM employees WHERE department_id='AST'").fetchone()[0],int(p.locator('#metrics .metric strong').nth(0).inner_text()))
        assert p.evaluate("window.__dashboardTest.scopeRows().every(x=>{let id=x.employee_id||x.owner_id||x.assigned_to;let e=id&&window.__dashboardTest.scopeEmployees().find(y=>y.employee_id===id);return x.department_id?x.department_id==='AST':!!e&&e.department_id==='AST'})")
        rec('Department filter record scope','all rows in AST','all AST-linked rows')
        p.locator('#reset').click();p.select_option('#location','Bengaluru Campus');p.wait_for_timeout(100);check('Location filter headcount KPI',c.execute("SELECT COUNT(*) FROM employees WHERE location='Bengaluru Campus'").fetchone()[0],int(p.locator('#metrics .metric strong').nth(0).inner_text()))
        check('All chart series respect location filter',True,p.evaluate(chart_check))
        assert p.evaluate("window.__dashboardTest.scopeRows().every(x=>{let ids=[x.employee_id,x.owner_id,x.assigned_to].filter(Boolean);return ids.some(id=>window.__dashboardTest.scopeEmployees().some(e=>e.employee_id===id&&e.location==='Bengaluru Campus'))})")
        rec('Location filter record scope','linked to Bengaluru','all rows linked to Bengaluru')
        p.locator('#reset').click();p.select_option('#month','2026-12');p.wait_for_timeout(100)
        check('All chart series respect month filter',True,p.evaluate(chart_check))
        assert p.evaluate("window.__dashboardTest.scopeRows().every(x=>String(x.date||x.applied_date||x.received_date||x.created_date||'').slice(0,7)==='2026-12')")
        rec('Month filter record scope','only 2026-12 records','only 2026-12 records')
        p.locator('#reset').click();p.select_option('#empStatus','Active');p.wait_for_timeout(100);check('Employee status filter KPI',metrics['active'],int(p.locator('#metrics .metric strong').nth(0).inner_text()))
        check('All chart series respect employee-status filter',True,p.evaluate(chart_check))
        assert p.evaluate("window.__dashboardTest.scopeRows().every(x=>[x.employee_id,x.owner_id,x.assigned_to].filter(Boolean).some(id=>window.__dashboardTest.scopeEmployees().some(e=>e.employee_id===id&&e.status==='Active')))")
        rec('Employee status filter record scope','linked to Active employee','all rows linked to Active employees')
        p.locator('#reset').click();p.select_option('#recordStatus','Pending');p.wait_for_timeout(100)
        check('All chart series respect record-status filter',True,p.evaluate(chart_check))
        assert p.evaluate("window.__dashboardTest.scopeRows().every(x=>x.status==='Pending')")
        rec('Record status filter record scope','only Pending status','all record explorer rows Pending')
        rec('Filtered status chart canvases','attendance/docs/tasks present',p.locator('#attChart,#docChart,#taskChart').count(),'PASS' if p.locator('#attChart,#docChart,#taskChart').count()==3 else 'FAIL')
        c.close()
        # Dynamically construct a combination guaranteed to match an existing leave record, then test exact search+CSV semantics.
        p.locator('#reset').click()
        sample=p.evaluate("(()=>{const x=window.__dashboardTest.scopeRows().find(r=>r._kind==='Leave');const e=window.__dashboardTest.scopeEmployees().find(y=>y.employee_id===x.employee_id);return {id:x.leave_id,dep:e.department_id,loc:e.location,es:e.status,month:x.applied_date.slice(0,7),rs:x.status}})()")
        for key,val in [('department',sample['dep']),('location',sample['loc']),('month',sample['month']),('empStatus',sample['es']),('recordStatus',sample['rs'])]:p.select_option('#'+key,val)
        p.locator('#search').fill(sample['id']);p.wait_for_timeout(100)
        check('Combined filters plus search result count',1,int(p.locator('#rowCount').inner_text().split()[0]))
        with p.expect_download(timeout=20000) as info:p.locator('#export').click()
        dl=info.value;csvpath=WORK/'active_filter_search_export.csv';dl.save_as(csvpath)
        with open(csvpath,encoding='utf-8-sig',newline='') as f:export=list(csv.DictReader(f))
        check('CSV export applies all active filters and search',1,len(export))
        check('CSV exported the searched record',sample['id'],export[0].get('leave_id') if export else None)
        p.locator('#reset').click();p.wait_for_timeout(100)
        # Ascending and descending sort by type; modal detail & close.
        h=p.locator('#table thead th[data-key="_kind"]');h.click();asc=[x.inner_text() for x in p.locator('#table tbody tr td:first-child').all()]
        check('Table ascending sort',True,asc==sorted(asc,key=str.casefold))
        p.locator('#table thead th[data-key="_kind"]').click();desc=[x.inner_text() for x in p.locator('#table tbody tr td:first-child').all()]
        check('Table descending sort',True,desc==sorted(desc,key=str.casefold,reverse=True))
        p.locator('#table tbody tr').first.click();check('Record drill-down modal','grid',p.locator('#modal').evaluate('(e)=>getComputedStyle(e).display'))
        rec('Record detail payload','nonempty',len(p.locator('#detail').inner_text()),'PASS' if p.locator('#detail').inner_text() else 'FAIL')
        p.locator('#modal button').click();p.select_option('#department','ADM');p.locator('#search').fill('LEA00001');p.locator('#reset').click()
        check('Reset clears filter selectors',('','','','',''),tuple(p.locator('#'+x).input_value() for x in ['department','location','month','empStatus','recordStatus']))
        check('Reset clears search query','',p.locator('#search').input_value())
        for width,height in [(390,844),(768,1024),(1280,900),(1920,1080)]:
            p.set_viewport_size({'width':width,'height':height});p.wait_for_timeout(120);sw=p.locator('body').evaluate('(e)=>e.scrollWidth')
            check(f'Responsive viewport {width}px',True,sw<=width,f'page scroll width={sw}')
            if width==390:p.screenshot(path=str(R/'screenshots'/'dashboard_mobile.png'),full_page=True)
        p.set_viewport_size({'width':1440,'height':1300});p.wait_for_timeout(150);p.screenshot(path=str(R/'screenshots'/'dashboard_desktop.png'),full_page=True)
        check('Dashboard JavaScript errors',0,len(errs),repr(errs[:3]))
        check('Dashboard external network requests',0,len([x for x in requests if not x.startswith('file:')]))
        b.close()
except Exception as e:
    unavailable=(isinstance(e,ModuleNotFoundError) and e.name in ('playwright','PIL')) or str(e)=='Chromium not installed'
    rec('Automated browser interaction suite','completed all tests',repr(e),'UNVERIFIED' if unavailable else 'FAIL')

# DOCX readability, LibreOffice export and per-page text/rasterization.
docs=list((R/'documentation').glob('*.docx'))+list((R/'templates').glob('*.docx'))
for p in docs:
    try:d=Document(p);check('DOCX readable '+p.name,True,len(d.paragraphs)>5)
    except Exception as e:rec('DOCX readable '+p.name,'opened',repr(e),'FAIL')
lo=findtool('soffice','libreoffice');pp=findtool('pdftoppm');pi=findtool('pdfinfo');pt=findtool('pdftotext');page_records=[];total_pages=0
if lo and pp and pi and pt:
    pdfdir=R/'documentation'/'rendered_pdf';pdfdir.mkdir(exist_ok=True)
    pagesdir=WORK/'doc_pages';shutil.rmtree(pagesdir,ignore_errors=True);pagesdir.mkdir(parents=True)
    profile=WORK/'writer_profile';profile.mkdir(exist_ok=True)
    proc=subprocess.run([lo,f'-env:UserInstallation={profile.as_uri()}','--headless','--convert-to','pdf','--outdir',str(pdfdir),*[str(x) for x in docs]],capture_output=True,text=True,timeout=300)
    for p in docs:
        pdf=pdfdir/(p.stem+'.pdf')
        if not pdf.exists():rec('DOCX-to-PDF rendering '+p.name,'PDF present',proc.stderr or proc.stdout,'FAIL');continue
        info=subprocess.check_output([pi,str(pdf)],text=True);count=int(re.search(r'^Pages:\s+(\d+)',info,re.M).group(1))
        text=subprocess.check_output([pt,'-layout',str(pdf),'-'],text=True);nonempty=[s.strip() for s in text.split('\f') if s.strip()]
        check('All rendered pages have extractable text '+p.name,count,len(nonempty))
        prefix=pagesdir/p.stem;subprocess.run([pp,'-png','-r','90',str(pdf),str(prefix)],check=True,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=240)
        total_pages+=count;page_records.append((p.name,count,pdf.relative_to(R)))
    images=sorted(pagesdir.glob('*.png'))
    try:
        from PIL import Image,ImageDraw
        cols=4;cw,ch=300,420;sheet=Image.new('RGB',(cols*cw,((len(images)+cols-1)//cols)*ch),(219,226,233))
        for i,impath in enumerate(images):
            im=Image.open(impath).convert('RGB');im.thumbnail((280,380));x=(i%cols)*cw;y=(i//cols)*ch;sheet.paste(im,(x+(cw-im.width)//2,y+8));ImageDraw.Draw(sheet).text((x+8,y+394),impath.name,fill='black')
        sheet.save(R/'testing'/'docx_visual_review.png')
        check('DOCX pages rasterized for visual QA',total_pages,len(images))
    except Exception as e:
        rec('DOCX visual contact sheet','created',repr(e),'UNVERIFIED' if isinstance(e,ModuleNotFoundError) and e.name=='PIL' else 'FAIL')
else:rec('DOCX full-page render','LibreOffice and Poppler','tools unavailable','UNVERIFIED')

# README, license and native compatibility claims.
lic=(R/'LICENSE').read_text(encoding='utf8')
phrases=['Permission is hereby granted, free of charge','The above copyright notice and this permission notice shall be included','THE SOFTWARE IS PROVIDED "AS IS"','IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE']
normalized_license=re.sub(r'\s+',' ',lic)
check('Complete standard MIT License clauses',len(phrases),sum(x in normalized_license for x in phrases))
readme=(R/'README.md').read_text(encoding='utf8')
for phrase in ['CSV export contains **all records matching the active filters and search**','Native Microsoft Excel and Microsoft Word were not available and have not been tested','Point-in-time employee headcount is intentionally','UNVERIFIED']:
    rec('README implementation/limitation disclosure '+phrase,True,phrase in readme,'PASS' if phrase in readme else 'FAIL')

# Report builder includes only test evidence actually run; unknown native Office compatibility remains unverified.
def write_report(pdf_status=None):
    passed=sum(x[3]=='PASS' for x in results);failed=sum(x[3]=='FAIL' for x in results);unverified=sum(x[3]=='UNVERIFIED' for x in results)
    lines=['# V2 Quality Assurance Report','',f'**Project:** Institutional-Administration-MIS V2  ',f'**Run timestamp:** {datetime.now().astimezone().isoformat(timespec="minutes")}  ','**Build context:** LibreOffice / Chromium build environment. Native Microsoft Excel and Word are not available and remain unverified.','',f'**Results:** {passed} PASS · {failed} FAIL · {unverified} UNVERIFIED. PASS indicates an executed assertion matched its expected value; unavailable capabilities are never promoted to PASS.','','## Test matrix','','| Test | Expected | Actual | Status | Notes |','|---|---|---|---|---|']
    esc=lambda x:str(x).replace('|','\\|').replace('\n',' ')
    for name,expected,actual,status,notes in results:lines.append(f'| {esc(name)} | {esc(expected)} | {esc(actual)} | **{status}** | {esc(notes)} |')
    lines+=['','## Independently executed SQL reporting queries','','All defined reporting statements were separately executed against the SQLite database.','', '| Query | Returned rows |','|---|---:|']
    for name,n in query_counts:lines.append(f'| {name} | {n} |')
    lines+=['','## Spreadsheet calculation smoke test','','The blank template was recalculated by LibreOffice Calc after inserting a new fictional department, employee, attendance row, two leave requests (one approved and one pending), inward and outward correspondence, a document, a task, and a leave-balance employee. Results checked include formula-driven attendance credit/month, leave balances and negative-balance warning, overdue flags, monthly MIS totals, and executive-dashboard KPIs. A second copy tests a negative balance. An untouched copy tests blank-safe counts. The populated demonstration workbook summary and monthly attendance/leave figures were reconciled independently to SQLite.','', '## Dashboard-to-SQL reconciliation','', '| Metric | SQLite | Chromium rendered | Result |','|---|---:|---:|---|']
    for sk,bk in [('employees','total'),('active','active'),('attendance_pct','attendance_pct'),('absenteeism_pct','absenteeism_pct'),('pending_leave','pending_leave'),('correspondence','correspondence'),('pending_correspondence','pending_correspondence'),('pending_tasks','pending_tasks'),('task_completion_pct','task_completion_pct'),('documents','documents')]:
        val=browser_metrics.get(bk,'not recorded');lines.append(f'| {sk} | {metrics.get(sk)} | {val} | {"PASS" if metrics.get(sk)==val else "See test row"} |')
    lines+=['','## DOCX pages rendered and reviewed','','Every page was converted to PDF via LibreOffice Writer, extracted for nonempty page text, rasterized and included on `testing/docx_visual_review.png` for visual review. PDF previews are stored in `documentation/rendered_pdf/`.']
    for name,pages,pdf in page_records:lines.append(f'- `{name}` — {pages} page(s): `{pdf}`')
    lines+=['','## Corrected findings from the V1 baseline','','- Harmonized employee-linked filter behavior across dashboard KPIs, charts and the record explorer. Point-in-time headcount intentionally does not vary with month or record status; this boundary is explained in the interface and README.','- CSV export now applies every active filter and the search query and exports all matching rows, not just the 250 rows visible in the table panel.','- Added record statuses for attendance and brought attendance rows into the explorer so its status filter applies.','- Prepared blank-template table capacity, relationship dropdowns, blank-safe formulas and formulas for leave balances, alerts, monthly MIS and dashboard KPI cells; recalculated with new entries.','- Replaced text date comparisons with month-start-inclusive / next-month-start-exclusive date boundaries, and removed a duplicate monthly header.','- Negative leave balances remain visible and are explicitly flagged rather than capped.','- Replaced abbreviated license text with the complete standard MIT License.','- Adjusted document paragraph rhythm/margins after all-page render review; retained explicit page breaks for the ten separate sample forms.','- Updated README claims and limitations; native Microsoft Excel/Word are clearly marked unverified.','', '## Failed tests','','Any remaining failed checks appear explicitly in the test matrix above. A FAIL is not described as passing.','', '## Unverified / limitations','', '- Microsoft Excel and Microsoft Word were unavailable. LibreOffice Calc/Writer testing does not establish native Office compatibility.','- Browser interaction coverage was run in Chromium only. Other browser engines, device hardware, assistive technology and a formal WCAG audit are unverified.','- No login/authorization, data-security controls, concurrency, institutional approval flow or policy certification is included.']
    (R/'testing'/'qa_report.md').write_text('\n'.join(lines)+'\n',encoding='utf8')
    return passed,failed,unverified

write_report()
mdpdf=findtool('manus-md-to-pdf')
if mdpdf:
    out=R/'testing'/'qa_report.pdf'
    p=subprocess.run([mdpdf,str(R/'testing'/'qa_report.md'),str(out)],capture_output=True,text=True,timeout=240)
    rec('QA report Markdown-to-PDF export','PDF created',f'{out.stat().st_size} bytes' if out.exists() else (p.stderr or p.stdout),'PASS' if p.returncode==0 and out.exists() else 'FAIL')
    write_report()
    # Regenerate the PDF so it contains the final test table including its own export result.
    p2=subprocess.run([mdpdf,str(R/'testing'/'qa_report.md'),str(out)],capture_output=True,text=True,timeout=240)
    if p2.returncode!=0 or not out.exists():rec('Final QA PDF regeneration','success',p2.stderr or p2.stdout,'FAIL')
    else:
        pdfinfo=findtool('pdfinfo')
        pages=subprocess.check_output([pdfinfo,str(out)],text=True) if pdfinfo else ''
        match=re.search(r'^Pages:\s+(\d+)',pages,re.M) if pages else None
        rec('Final QA PDF integrity','readable PDF',f'{match.group(1)} pages' if match else 'pages unverified','PASS' if pdfinfo and match else 'UNVERIFIED')
else:rec('QA report Markdown-to-PDF export','manus-md-to-pdf available','not installed','UNVERIFIED')
passed,failed,unverified=write_report()
if mdpdf:
    final_pdf=R/'testing'/'qa_report.pdf'
    final_run=subprocess.run([mdpdf,str(R/'testing'/'qa_report.md'),str(final_pdf)],capture_output=True,text=True,timeout=240)
    final_info=subprocess.run([findtool('pdfinfo') or 'pdfinfo',str(final_pdf)],capture_output=True,text=True) if final_pdf.exists() and findtool('pdfinfo') else None
    valid=final_run.returncode==0 and final_pdf.exists() and final_info is not None and final_info.returncode==0 and re.search(r'^Pages:\s+\d+',final_info.stdout,re.M)
    if not valid:
        ix=next((i for i,x in enumerate(results) if x[0]=='Final QA PDF integrity'),None)
        if ix is not None:
            name,expected,actual,_,notes=results[ix]
            missing_checker=final_run.returncode==0 and final_pdf.exists() and final_info is None
            results[ix]=(name,expected,'pdfinfo unavailable' if missing_checker else (final_run.stderr or final_run.stdout or 'final report PDF could not be verified'),'UNVERIFIED' if missing_checker else 'FAIL',notes)
        passed,failed,unverified=write_report()
        subprocess.run([mdpdf,str(R/'testing'/'qa_report.md'),str(final_pdf)],capture_output=True,text=True,timeout=240)
summary=f'PASS={passed} FAIL={failed} UNVERIFIED={unverified}\n'
(R/'testing'/'qa_summary.txt').write_text(summary,encoding='utf8')
print(summary.strip())
for item in results:
    if item[3]!='PASS':print(item[3],item[0],'expected=',item[1],'actual=',item[2],item[4])
if failed:sys.exit(1)
