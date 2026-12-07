-- 30 tested administration MIS and data-quality queries
-- Reporting snapshot as-of date: 2026-12-01

-- 01 Active headcount by department
SELECT d.department_name,COUNT(*) AS active_employees FROM employees e JOIN departments d USING(department_id) WHERE e.status='Active' GROUP BY d.department_id ORDER BY active_employees DESC;

-- 02 Headcount by location
SELECT location,COUNT(*) AS headcount FROM employees WHERE status='Active' GROUP BY location ORDER BY headcount DESC;

-- 03 Employee directory
SELECT employee_id,first_name,last_name,department_id,designation,status FROM employees ORDER BY last_name,first_name;

-- 04 Attendance by month
SELECT substr(date,1,7) month,COUNT(*) records,SUM(status IN ('Present','Work From Home')) present_days,ROUND(100.0*SUM(status IN ('Present','Work From Home'))/COUNT(*),2) attendance_pct FROM attendance GROUP BY month ORDER BY month;

-- 05 Absence rate by department
SELECT d.department_name,ROUND(100.0*SUM(a.status='Absent')/COUNT(*),2) absent_pct FROM attendance a JOIN employees e USING(employee_id) JOIN departments d USING(department_id) GROUP BY d.department_id ORDER BY absent_pct DESC;

-- 06 Employees with most absences
SELECT e.employee_id,e.first_name,e.last_name,COUNT(*) absent_days FROM attendance a JOIN employees e USING(employee_id) WHERE a.status='Absent' GROUP BY e.employee_id ORDER BY absent_days DESC LIMIT 20;

-- 07 Pending leave applications
SELECT l.leave_id,e.first_name||' '||e.last_name employee,l.leave_type,l.from_date,l.to_date,l.days FROM leave_applications l JOIN employees e USING(employee_id) WHERE l.status='Pending' ORDER BY l.applied_date;

-- 08 Leave decisions summary
SELECT leave_type,status,COUNT(*) applications,SUM(days) requested_days FROM leave_applications GROUP BY leave_type,status ORDER BY leave_type,status;

-- 09 Approved leave utilization by employee
SELECT e.employee_id,e.first_name||' '||e.last_name employee,SUM(l.days) approved_days FROM employees e LEFT JOIN leave_applications l ON e.employee_id=l.employee_id AND l.status='Approved' GROUP BY e.employee_id ORDER BY approved_days DESC;

-- 10 Inward correspondence backlog
SELECT * FROM inward_correspondence WHERE status<>'Closed' ORDER BY due_date;

-- 11 Overdue inward correspondence
SELECT record_id,subject,department_id,due_date,status FROM inward_correspondence WHERE status<>'Closed' AND due_date<'2026-12-01' ORDER BY due_date;

-- 12 Outward correspondence backlog
SELECT * FROM outward_correspondence WHERE status<>'Closed' ORDER BY due_date;

-- 13 Open correspondence by department
SELECT d.department_name,COUNT(*) open_records FROM inward_correspondence c JOIN departments d USING(department_id) WHERE c.status<>'Closed' GROUP BY d.department_id ORDER BY open_records DESC;

-- 14 Correspondence closure turnaround days
SELECT ROUND(AVG(julianday(closed_date)-julianday(received_date)),1) avg_days,MIN(julianday(closed_date)-julianday(received_date)) min_days,MAX(julianday(closed_date)-julianday(received_date)) max_days FROM inward_correspondence WHERE closed_date IS NOT NULL;

-- 15 Documents by status
SELECT status,COUNT(*) documents FROM documents GROUP BY status ORDER BY documents DESC;

-- 16 Documents nearing deadline within seven days
SELECT document_id,title,due_date,status FROM documents WHERE status NOT IN ('Filed','Archived') AND due_date BETWEEN '2026-12-01' AND date('2026-12-01','+7 day') ORDER BY due_date;

-- 17 Overdue open documents
SELECT document_id,title,department_id,due_date,status FROM documents WHERE status NOT IN ('Filed','Archived') AND due_date<'2026-12-01' ORDER BY due_date;

-- 18 File movement outstanding receipt
SELECT m.*,d.title FROM file_movements m JOIN documents d USING(document_id) WHERE m.status='Awaiting Receipt' ORDER BY m.movement_date;

-- 19 Most moved files
SELECT d.document_id,d.title,COUNT(*) movement_count FROM file_movements m JOIN documents d USING(document_id) GROUP BY d.document_id ORDER BY movement_count DESC LIMIT 15;

-- 20 Administrative task status
SELECT status,COUNT(*) tasks,ROUND(AVG(progress),1) avg_progress FROM administrative_tasks GROUP BY status ORDER BY tasks DESC;

-- 21 Overdue administrative tasks
SELECT task_id,title,department_id,owner_id,due_date,priority FROM administrative_tasks WHERE status<>'Completed' AND due_date<'2026-12-01' ORDER BY due_date;

-- 22 Department workload
SELECT d.department_name,COUNT(t.task_id) total_tasks,SUM(t.status<>'Completed') open_tasks,SUM(t.status='Completed') completed FROM departments d LEFT JOIN administrative_tasks t USING(department_id) GROUP BY d.department_id ORDER BY open_tasks DESC;

-- 23 Task completion rate by department
SELECT d.department_name,COUNT(t.task_id) total,ROUND(100.0*SUM(t.status='Completed')/NULLIF(COUNT(t.task_id),0),1) completion_pct FROM departments d LEFT JOIN administrative_tasks t USING(department_id) GROUP BY d.department_id;

-- 24 Data quality: duplicate attendance keys
SELECT employee_id,date,COUNT(*) n FROM attendance GROUP BY employee_id,date HAVING COUNT(*)>1;

-- 25 Data quality: broken employee department reference
SELECT e.employee_id,e.department_id FROM employees e LEFT JOIN departments d USING(department_id) WHERE d.department_id IS NULL;

-- 26 Data quality: invalid leave dates
SELECT leave_id,from_date,to_date FROM leave_applications WHERE to_date<from_date OR days<=0;

-- 27 Task priority and status matrix
SELECT priority,status,COUNT(*) n FROM administrative_tasks GROUP BY priority,status ORDER BY priority,status;

-- 28 Month-wise leave applications
SELECT substr(applied_date,1,7) month,status,COUNT(*) applications FROM leave_applications GROUP BY month,status ORDER BY month,status;

-- 29 Current active staff by employment type
SELECT employment_type,COUNT(*) active_staff FROM employees WHERE status='Active' GROUP BY employment_type;

-- 30 Recent file movements
SELECT m.movement_id,d.title,m.from_employee_id,m.to_employee_id,m.movement_date,m.purpose,m.status FROM file_movements m JOIN documents d USING(document_id) ORDER BY movement_date DESC LIMIT 50;

