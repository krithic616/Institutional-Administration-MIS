# V2 Quality Assurance Report

**Project:** Institutional-Administration-MIS V2  
**Run timestamp:** 2026-12-07T04:59+00:00  
**Build context:** LibreOffice / Chromium build environment. Native Microsoft Excel and Word are not available and remain unverified.

**Results:** 220 PASS · 0 FAIL · 0 UNVERIFIED. PASS indicates an executed assertion matched its expected value; unavailable capabilities are never promoted to PASS.

## Test matrix

| Test | Expected | Actual | Status | Notes |
|---|---|---|---|---|
| SQLite integrity_check | ok | ok | **PASS** |  |
| SQLite foreign_key_check | 0 | 0 | **PASS** |  |
| SQLite row count employees | 150 | 150 | **PASS** |  |
| SQLite row count departments | 8 | 8 | **PASS** |  |
| SQLite row count attendance | 39150 | 39150 | **PASS** |  |
| SQLite row count leave_applications | 500 | 500 | **PASS** |  |
| SQLite row count inward_correspondence | 500 | 500 | **PASS** |  |
| SQLite row count outward_correspondence | 500 | 500 | **PASS** |  |
| SQLite row count documents | 300 | 300 | **PASS** |  |
| SQLite row count file_movements | 600 | 600 | **PASS** |  |
| SQLite row count administrative_tasks | 250 | 250 | **PASS** |  |
| Reporting query count | 30 | 30 | **PASS** |  |
| Independent SQL execution: 30 tested administration MIS and data-quality queries -- Reporting snapshot as-of date: 2026-12-01  -- 01 Active headcount by department | no error | 8 rows | **PASS** |  |
| Independent SQL execution: 02 Headcount by location | no error | 5 rows | **PASS** |  |
| Independent SQL execution: 03 Employee directory | no error | 150 rows | **PASS** |  |
| Independent SQL execution: 04 Attendance by month | no error | 12 rows | **PASS** |  |
| Independent SQL execution: 05 Absence rate by department | no error | 8 rows | **PASS** |  |
| Independent SQL execution: 06 Employees with most absences | no error | 20 rows | **PASS** |  |
| Independent SQL execution: 07 Pending leave applications | no error | 95 rows | **PASS** |  |
| Independent SQL execution: 08 Leave decisions summary | no error | 12 rows | **PASS** |  |
| Independent SQL execution: 09 Approved leave utilization by employee | no error | 150 rows | **PASS** |  |
| Independent SQL execution: 10 Inward correspondence backlog | no error | 183 rows | **PASS** |  |
| Independent SQL execution: 11 Overdue inward correspondence | no error | 170 rows | **PASS** |  |
| Independent SQL execution: 12 Outward correspondence backlog | no error | 186 rows | **PASS** |  |
| Independent SQL execution: 13 Open correspondence by department | no error | 8 rows | **PASS** |  |
| Independent SQL execution: 14 Correspondence closure turnaround days | no error | 1 rows | **PASS** |  |
| Independent SQL execution: 15 Documents by status | no error | 4 rows | **PASS** |  |
| Independent SQL execution: 16 Documents nearing deadline within seven days | no error | 2 rows | **PASS** |  |
| Independent SQL execution: 17 Overdue open documents | no error | 114 rows | **PASS** |  |
| Independent SQL execution: 18 File movement outstanding receipt | no error | 213 rows | **PASS** |  |
| Independent SQL execution: 19 Most moved files | no error | 15 rows | **PASS** |  |
| Independent SQL execution: 20 Administrative task status | no error | 4 rows | **PASS** |  |
| Independent SQL execution: 21 Overdue administrative tasks | no error | 108 rows | **PASS** |  |
| Independent SQL execution: 22 Department workload | no error | 8 rows | **PASS** |  |
| Independent SQL execution: 23 Task completion rate by department | no error | 8 rows | **PASS** |  |
| Independent SQL execution: 24 Data quality: duplicate attendance keys | no error | 0 rows | **PASS** |  |
| Independent SQL execution: 25 Data quality: broken employee department reference | no error | 0 rows | **PASS** |  |
| Independent SQL execution: 26 Data quality: invalid leave dates | no error | 0 rows | **PASS** |  |
| Independent SQL execution: 27 Task priority and status matrix | no error | 16 rows | **PASS** |  |
| Independent SQL execution: 28 Month-wise leave applications | no error | 35 rows | **PASS** |  |
| Independent SQL execution: 29 Current active staff by employment type | no error | 3 rows | **PASS** |  |
| Independent SQL execution: 30 Recent file movements | no error | 50 rows | **PASS** |  |
| Constraint rejection: duplicate employee PK | IntegrityError | rejected | **PASS** |  |
| Constraint rejection: broken attendance FK | IntegrityError | rejected | **PASS** |  |
| Constraint rejection: reversed leave dates | IntegrityError | rejected | **PASS** |  |
| Constraint rejection: progress above 100 | IntegrityError | rejected | **PASS** |  |
| CSV/SQLite row reconciliation employees | 150 | 150 | **PASS** |  |
| CSV/SQLite row reconciliation departments | 8 | 8 | **PASS** |  |
| CSV/SQLite row reconciliation attendance | 39150 | 39150 | **PASS** |  |
| CSV/SQLite row reconciliation leave_applications | 500 | 500 | **PASS** |  |
| CSV/SQLite row reconciliation inward_correspondence | 500 | 500 | **PASS** |  |
| CSV/SQLite row reconciliation outward_correspondence | 500 | 500 | **PASS** |  |
| CSV/SQLite row reconciliation documents | 300 | 300 | **PASS** |  |
| CSV/SQLite row reconciliation file_movements | 600 | 600 | **PASS** |  |
| CSV/SQLite row reconciliation administrative_tasks | 250 | 250 | **PASS** |  |
| administration_mis_blank_template.xlsx worksheet structure | ['Home and Navigation', 'Configuration', 'Employee Master', 'Department Master', 'Attendance Register', 'Leave Applications', 'Leave Balance', 'Inward Correspondence', 'Outward Correspondence', 'Document Register', 'File Movement Register', 'Administrative Task Tracker', 'Monthly MIS', 'Executive Dashboard', 'Data Quality and Validation', 'Audit Log', 'User Instructions'] | ['Home and Navigation', 'Configuration', 'Employee Master', 'Department Master', 'Attendance Register', 'Leave Applications', 'Leave Balance', 'Inward Correspondence', 'Outward Correspondence', 'Document Register', 'File Movement Register', 'Administrative Task Tracker', 'Monthly MIS', 'Executive Dashboard', 'Data Quality and Validation', 'Audit Log', 'User Instructions'] | **PASS** |  |
| administration_mis_blank_template.xlsx literal #REF! formula text | 0 | 0 | **PASS** |  |
| administration_mis_blank_template.xlsx formula count | recorded | 13128 | **PASS** | 13128 formulas inspected |
| Blank table capacity Employee Master | ends row 1001 | A1:K1001 | **PASS** |  |
| Blank table capacity Department Master | ends row 1001 | A1:E1001 | **PASS** |  |
| Blank table capacity Attendance Register | ends row 1001 | A1:I1001 | **PASS** |  |
| Blank table capacity Leave Applications | ends row 1001 | A1:J1001 | **PASS** |  |
| Blank table capacity Inward Correspondence | ends row 1001 | A1:N1001 | **PASS** |  |
| Blank table capacity Outward Correspondence | ends row 1001 | A1:N1001 | **PASS** |  |
| Blank table capacity Document Register | ends row 1001 | A1:K1001 | **PASS** |  |
| Blank table capacity File Movement Register | ends row 1001 | A1:I1001 | **PASS** |  |
| Blank table capacity Administrative Task Tracker | ends row 1001 | A1:L1001 | **PASS** |  |
| Blank table capacity Leave Balance | ends row 1001 | A1:J1001 | **PASS** |  |
| Blank template input dropdown Employee Master | list validation present | True | **PASS** |  |
| Blank template input dropdown Attendance Register | list validation present | True | **PASS** |  |
| Blank template input dropdown Leave Applications | list validation present | True | **PASS** |  |
| Blank template input dropdown Inward Correspondence | list validation present | True | **PASS** |  |
| Blank template input dropdown Outward Correspondence | list validation present | True | **PASS** |  |
| Blank template input dropdown Document Register | list validation present | True | **PASS** |  |
| Blank template input dropdown File Movement Register | list validation present | True | **PASS** |  |
| Blank template input dropdown Administrative Task Tracker | list validation present | True | **PASS** |  |
| Blank template 12 month rows | 12 | 12 | **PASS** |  |
| Blank template duplicate header absent | Month | Month | **PASS** |  |
| Blank template negative balance alert column | Balance Alert | Balance Alert | **PASS** |  |
| administration_mis_demo.xlsx worksheet structure | ['Home and Navigation', 'Configuration', 'Employee Master', 'Department Master', 'Attendance Register', 'Leave Applications', 'Leave Balance', 'Inward Correspondence', 'Outward Correspondence', 'Document Register', 'File Movement Register', 'Administrative Task Tracker', 'Monthly MIS', 'Executive Dashboard', 'Data Quality and Validation', 'Audit Log', 'User Instructions'] | ['Home and Navigation', 'Configuration', 'Employee Master', 'Department Master', 'Attendance Register', 'Leave Applications', 'Leave Balance', 'Inward Correspondence', 'Outward Correspondence', 'Document Register', 'File Movement Register', 'Administrative Task Tracker', 'Monthly MIS', 'Executive Dashboard', 'Data Quality and Validation', 'Audit Log', 'User Instructions'] | **PASS** |  |
| administration_mis_demo.xlsx literal #REF! formula text | 0 | 0 | **PASS** |  |
| administration_mis_demo.xlsx formula count | recorded | 81028 | **PASS** | 81028 formulas inspected |
| Demo Calc formula error cells | 0 | 0 | **PASS** |  |
| Demo workbook KPI vs SQLite A6 | 150 | 150 | **PASS** |  |
| Demo workbook KPI vs SQLite D6 | 140 | 140 | **PASS** |  |
| Demo workbook KPI vs SQLite G6 | 95 | 95 | **PASS** |  |
| Demo workbook KPI vs SQLite A9 | 183 | 183 | **PASS** |  |
| Demo workbook KPI vs SQLite D9 | 117 | 117 | **PASS** |  |
| Demo workbook KPI vs SQLite G9 | 300 | 300 | **PASS** |  |
| Demo MIS attendance count 2026-01 | 3300 | 3300 | **PASS** |  |
| Demo MIS present-equivalent 2026-01 | 3100 | 3100 | **PASS** |  |
| Demo MIS approved leave days 2026-01 | 75 | 75 | **PASS** |  |
| Demo MIS attendance count 2026-02 | 3000 | 3000 | **PASS** |  |
| Demo MIS present-equivalent 2026-02 | 2822 | 2822 | **PASS** |  |
| Demo MIS approved leave days 2026-02 | 107 | 107 | **PASS** |  |
| Demo MIS attendance count 2026-03 | 3300 | 3300 | **PASS** |  |
| Demo MIS present-equivalent 2026-03 | 3119 | 3119 | **PASS** |  |
| Demo MIS approved leave days 2026-03 | 76 | 76 | **PASS** |  |
| Demo MIS attendance count 2026-04 | 3300 | 3300 | **PASS** |  |
| Demo MIS present-equivalent 2026-04 | 3105 | 3105 | **PASS** |  |
| Demo MIS approved leave days 2026-04 | 99 | 99 | **PASS** |  |
| Demo MIS attendance count 2026-05 | 3150 | 3150 | **PASS** |  |
| Demo MIS present-equivalent 2026-05 | 2942 | 2942 | **PASS** |  |
| Demo MIS approved leave days 2026-05 | 88 | 88 | **PASS** |  |
| Demo MIS attendance count 2026-06 | 3300 | 3300 | **PASS** |  |
| Demo MIS present-equivalent 2026-06 | 3090 | 3090 | **PASS** |  |
| Demo MIS approved leave days 2026-06 | 67 | 67 | **PASS** |  |
| Demo MIS attendance count 2026-07 | 3450 | 3450 | **PASS** |  |
| Demo MIS present-equivalent 2026-07 | 3256 | 3256 | **PASS** |  |
| Demo MIS approved leave days 2026-07 | 103 | 103 | **PASS** |  |
| Demo MIS attendance count 2026-08 | 3150 | 3150 | **PASS** |  |
| Demo MIS present-equivalent 2026-08 | 2989 | 2989 | **PASS** |  |
| Demo MIS approved leave days 2026-08 | 103 | 103 | **PASS** |  |
| Demo MIS attendance count 2026-09 | 3300 | 3300 | **PASS** |  |
| Demo MIS present-equivalent 2026-09 | 3085 | 3085 | **PASS** |  |
| Demo MIS approved leave days 2026-09 | 64 | 64 | **PASS** |  |
| Demo MIS attendance count 2026-10 | 3300 | 3300 | **PASS** |  |
| Demo MIS present-equivalent 2026-10 | 3120 | 3120 | **PASS** |  |
| Demo MIS approved leave days 2026-10 | 109 | 109 | **PASS** |  |
| Demo MIS attendance count 2026-11 | 3150 | 3150 | **PASS** |  |
| Demo MIS present-equivalent 2026-11 | 2955 | 2955 | **PASS** |  |
| Demo MIS approved leave days 2026-11 | 66 | 66 | **PASS** |  |
| Demo MIS attendance count 2026-12 | 3450 | 3450 | **PASS** |  |
| Demo MIS present-equivalent 2026-12 | 3240 | 3240 | **PASS** |  |
| Demo MIS approved leave days 2026-12 | 8 | 8 | **PASS** |  |
| Untouched template has no phantom employees | 0 | 0 | **PASS** |  |
| Untouched template has no phantom active employees | 0 | 0 | **PASS** |  |
| Untouched template has no phantom pending leave | 0 | 0 | **PASS** |  |
| Untouched template has no phantom pending inward | 0 | 0 | **PASS** |  |
| Untouched template has no phantom pending tasks | 0 | 0 | **PASS** |  |
| Untouched template has no phantom documents | 0 | 0 | **PASS** |  |
| Untouched template blank attendance month | blank formula result | None | **PASS** |  |
| Untouched template blank attendance credit | blank formula result | None | **PASS** |  |
| Untouched template formula errors | 0 | 0 | **PASS** |  |
| Blank-template entry attendance month | 2026-12 | 2026-12 | **PASS** |  |
| Blank-template entry attendance credit | 1 | 1 | **PASS** |  |
| Blank-template entry casual balance | 10 | 10 | **PASS** |  |
| Blank-template entry earned balance | 18 | 18 | **PASS** |  |
| Blank-template entry balance alert | OK | OK | **PASS** |  |
| Blank-template entry inward alert | OVERDUE | OVERDUE | **PASS** |  |
| Blank-template entry outward alert | OVERDUE | OVERDUE | **PASS** |  |
| Blank-template entry document alert | OVERDUE | OVERDUE | **PASS** |  |
| Blank-template entry task alert | OVERDUE | OVERDUE | **PASS** |  |
| Blank-template entry KPI employee count | 1 | 1 | **PASS** |  |
| Blank-template entry KPI active count | 1 | 1 | **PASS** |  |
| Blank-template entry KPI pending leave | 1 | 1 | **PASS** |  |
| Blank-template entry KPI inward backlog | 1 | 1 | **PASS** |  |
| Blank-template entry KPI pending tasks | 1 | 1 | **PASS** |  |
| Blank-template entry KPI documents | 1 | 1 | **PASS** |  |
| Blank-template MIS attendance count | 1 | 1 | **PASS** |  |
| Blank-template MIS present credit | 1 | 1 | **PASS** |  |
| Blank-template MIS approved leave days | 2 | 2 | **PASS** |  |
| Blank-template MIS pending leave | 1 | 1 | **PASS** |  |
| Blank-template MIS inward pending | 1 | 1 | **PASS** |  |
| Blank-template MIS outward pending | 1 | 1 | **PASS** |  |
| Blank-template MIS overdue tasks | 1 | 1 | **PASS** |  |
| Populated template formula error cells | 0 | 0 | **PASS** |  |
| Negative leave balance is not clamped | -1 | -1 | **PASS** |  |
| Negative balance warning | NEGATIVE BALANCE | NEGATIVE BALANCE | **PASS** |  |
| Negative balance quality result | Review | Review | **PASS** |  |
| Dashboard KPI card count | 12 | 12 | **PASS** |  |
| Dashboard KPI reconciles to SQLite employees | 150 | 150 | **PASS** |  |
| Dashboard KPI reconciles to SQLite active | 140 | 140 | **PASS** |  |
| Dashboard KPI reconciles to SQLite attendance_pct | 94.1 | 94.1 | **PASS** |  |
| Dashboard KPI reconciles to SQLite absenteeism_pct | 2.5 | 2.5 | **PASS** |  |
| Dashboard KPI reconciles to SQLite pending_leave | 95 | 95 | **PASS** |  |
| Dashboard KPI reconciles to SQLite correspondence | 1000 | 1000 | **PASS** |  |
| Dashboard KPI reconciles to SQLite pending_correspondence | 369 | 369 | **PASS** |  |
| Dashboard KPI reconciles to SQLite pending_tasks | 117 | 117 | **PASS** |  |
| Dashboard KPI reconciles to SQLite task_completion_pct | 53.2 | 53.2 | **PASS** |  |
| Dashboard KPI reconciles to SQLite documents | 300 | 300 | **PASS** |  |
| Dashboard approved/rejected leave vs SQLite | 330 / 75 | 330 / 75 | **PASS** |  |
| Dashboard average inward turnaround vs SQLite | 10.6 | 10.6 | **PASS** |  |
| All dashboard chart series equal filtered source data | True | True | **PASS** |  |
| Department filter headcount KPI | 19 | 19 | **PASS** |  |
| Department filter record scope | all rows in AST | all AST-linked rows | **PASS** |  |
| Location filter headcount KPI | 30 | 30 | **PASS** |  |
| All chart series respect location filter | True | True | **PASS** |  |
| Location filter record scope | linked to Bengaluru | all rows linked to Bengaluru | **PASS** |  |
| All chart series respect month filter | True | True | **PASS** |  |
| Month filter record scope | only 2026-12 records | only 2026-12 records | **PASS** |  |
| Employee status filter KPI | 140 | 140 | **PASS** |  |
| All chart series respect employee-status filter | True | True | **PASS** |  |
| Employee status filter record scope | linked to Active employee | all rows linked to Active employees | **PASS** |  |
| All chart series respect record-status filter | True | True | **PASS** |  |
| Record status filter record scope | only Pending status | all record explorer rows Pending | **PASS** |  |
| Filtered status chart canvases | attendance/docs/tasks present | 3 | **PASS** |  |
| Combined filters plus search result count | 1 | 1 | **PASS** |  |
| CSV export applies all active filters and search | 1 | 1 | **PASS** |  |
| CSV exported the searched record | LEA00001 | LEA00001 | **PASS** |  |
| Table ascending sort | True | True | **PASS** |  |
| Table descending sort | True | True | **PASS** |  |
| Record drill-down modal | grid | grid | **PASS** |  |
| Record detail payload | nonempty | 334 | **PASS** |  |
| Reset clears filter selectors | ('', '', '', '', '') | ('', '', '', '', '') | **PASS** |  |
| Reset clears search query |  |  | **PASS** |  |
| Responsive viewport 390px | True | True | **PASS** | page scroll width=390 |
| Responsive viewport 768px | True | True | **PASS** | page scroll width=768 |
| Responsive viewport 1280px | True | True | **PASS** | page scroll width=1280 |
| Responsive viewport 1920px | True | True | **PASS** | page scroll width=1920 |
| Dashboard JavaScript errors | 0 | 0 | **PASS** | [] |
| Dashboard external network requests | 0 | 0 | **PASS** |  |
| DOCX readable project_report.docx | True | True | **PASS** |  |
| DOCX readable standard_operating_procedures.docx | True | True | **PASS** |  |
| DOCX readable user_manual.docx | True | True | **PASS** |  |
| DOCX readable interview_preparation.docx | True | True | **PASS** |  |
| DOCX readable sample_administrative_templates.docx | True | True | **PASS** |  |
| All rendered pages have extractable text project_report.docx | 3 | 3 | **PASS** |  |
| All rendered pages have extractable text standard_operating_procedures.docx | 2 | 2 | **PASS** |  |
| All rendered pages have extractable text user_manual.docx | 2 | 2 | **PASS** |  |
| All rendered pages have extractable text interview_preparation.docx | 3 | 3 | **PASS** |  |
| All rendered pages have extractable text sample_administrative_templates.docx | 10 | 10 | **PASS** |  |
| DOCX pages rasterized for visual QA | 20 | 20 | **PASS** |  |
| Complete standard MIT License clauses | 4 | 4 | **PASS** |  |
| README implementation/limitation disclosure CSV export contains **all records matching the active filters and search** | True | True | **PASS** |  |
| README implementation/limitation disclosure Native Microsoft Excel and Microsoft Word were not available and have not been tested | True | True | **PASS** |  |
| README implementation/limitation disclosure Point-in-time employee headcount is intentionally | True | True | **PASS** |  |
| README implementation/limitation disclosure UNVERIFIED | True | True | **PASS** |  |
| QA report Markdown-to-PDF export | PDF created | 108806 bytes | **PASS** |  |
| Final QA PDF integrity | readable PDF | 16 pages | **PASS** |  |

## Independently executed SQL reporting queries

All defined reporting statements were separately executed against the SQLite database.

| Query | Returned rows |
|---|---:|
| 30 tested administration MIS and data-quality queries
-- Reporting snapshot as-of date: 2026-12-01

-- 01 Active headcount by department | 8 |
| 02 Headcount by location | 5 |
| 03 Employee directory | 150 |
| 04 Attendance by month | 12 |
| 05 Absence rate by department | 8 |
| 06 Employees with most absences | 20 |
| 07 Pending leave applications | 95 |
| 08 Leave decisions summary | 12 |
| 09 Approved leave utilization by employee | 150 |
| 10 Inward correspondence backlog | 183 |
| 11 Overdue inward correspondence | 170 |
| 12 Outward correspondence backlog | 186 |
| 13 Open correspondence by department | 8 |
| 14 Correspondence closure turnaround days | 1 |
| 15 Documents by status | 4 |
| 16 Documents nearing deadline within seven days | 2 |
| 17 Overdue open documents | 114 |
| 18 File movement outstanding receipt | 213 |
| 19 Most moved files | 15 |
| 20 Administrative task status | 4 |
| 21 Overdue administrative tasks | 108 |
| 22 Department workload | 8 |
| 23 Task completion rate by department | 8 |
| 24 Data quality: duplicate attendance keys | 0 |
| 25 Data quality: broken employee department reference | 0 |
| 26 Data quality: invalid leave dates | 0 |
| 27 Task priority and status matrix | 16 |
| 28 Month-wise leave applications | 35 |
| 29 Current active staff by employment type | 3 |
| 30 Recent file movements | 50 |

## Spreadsheet calculation smoke test

The blank template was recalculated by LibreOffice Calc after inserting a new fictional department, employee, attendance row, two leave requests (one approved and one pending), inward and outward correspondence, a document, a task, and a leave-balance employee. Results checked include formula-driven attendance credit/month, leave balances and negative-balance warning, overdue flags, monthly MIS totals, and executive-dashboard KPIs. A second copy tests a negative balance. An untouched copy tests blank-safe counts. The populated demonstration workbook summary and monthly attendance/leave figures were reconciled independently to SQLite.

## Dashboard-to-SQL reconciliation

| Metric | SQLite | Chromium rendered | Result |
|---|---:|---:|---|
| employees | 150 | 150 | PASS |
| active | 140 | 140 | PASS |
| attendance_pct | 94.1 | 94.1 | PASS |
| absenteeism_pct | 2.5 | 2.5 | PASS |
| pending_leave | 95 | 95 | PASS |
| correspondence | 1000 | 1000 | PASS |
| pending_correspondence | 369 | 369 | PASS |
| pending_tasks | 117 | 117 | PASS |
| task_completion_pct | 53.2 | 53.2 | PASS |
| documents | 300 | 300 | PASS |

## DOCX pages rendered and reviewed

Every page was converted to PDF via LibreOffice Writer, extracted for nonempty page text, rasterized and included on `testing/docx_visual_review.png` for visual review. PDF previews are stored in `documentation/rendered_pdf/`.
- `project_report.docx` — 3 page(s): `documentation/rendered_pdf/project_report.pdf`
- `standard_operating_procedures.docx` — 2 page(s): `documentation/rendered_pdf/standard_operating_procedures.pdf`
- `user_manual.docx` — 2 page(s): `documentation/rendered_pdf/user_manual.pdf`
- `interview_preparation.docx` — 3 page(s): `documentation/rendered_pdf/interview_preparation.pdf`
- `sample_administrative_templates.docx` — 10 page(s): `documentation/rendered_pdf/sample_administrative_templates.pdf`

## Corrected findings from the V1 baseline

- Harmonized employee-linked filter behavior across dashboard KPIs, charts and the record explorer. Point-in-time headcount intentionally does not vary with month or record status; this boundary is explained in the interface and README.
- CSV export now applies every active filter and the search query and exports all matching rows, not just the 250 rows visible in the table panel.
- Added record statuses for attendance and brought attendance rows into the explorer so its status filter applies.
- Prepared blank-template table capacity, relationship dropdowns, blank-safe formulas and formulas for leave balances, alerts, monthly MIS and dashboard KPI cells; recalculated with new entries.
- Replaced text date comparisons with month-start-inclusive / next-month-start-exclusive date boundaries, and removed a duplicate monthly header.
- Negative leave balances remain visible and are explicitly flagged rather than capped.
- Replaced abbreviated license text with the complete standard MIT License.
- Adjusted document paragraph rhythm/margins after all-page render review; retained explicit page breaks for the ten separate sample forms.
- Updated README claims and limitations; native Microsoft Excel/Word are clearly marked unverified.

## Failed tests

Any remaining failed checks appear explicitly in the test matrix above. A FAIL is not described as passing.

## Unverified / limitations

- Microsoft Excel and Microsoft Word were unavailable. LibreOffice Calc/Writer testing does not establish native Office compatibility.
- Browser interaction coverage was run in Chromium only. Other browser engines, device hardware, assistive technology and a formal WCAG audit are unverified.
- No login/authorization, data-security controls, concurrency, institutional approval flow or policy certification is included.
