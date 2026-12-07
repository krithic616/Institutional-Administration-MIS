# Administrative Records & Establishment Management System — V2

**Independent fictional portfolio simulation.** Not an official IIA system. Every dataset is synthetic; do not place live personnel or confidential government information in these files.

## Dashboard preview

![Desktop dashboard](screenshots/dashboard_desktop.png)

[Mobile dashboard preview](screenshots/dashboard_mobile.png)

## Contents and generated volumes
- 150 employees, 8 departments, 5 locations, weekday attendance across 2026 (39,150 rows).
- 500 leave applications, 500 inward and 500 outward correspondence records, 300 documents, 600 file movements, and 250 tasks.
- Populated and blank XLSX workbooks; nine CSV datasets; relational SQLite database; 30 SQL queries; standalone offline HTML dashboard.
- Editable project report, SOP, illustrated user manual, ten administrative document forms, interview guide, QA report (Markdown and PDF), rendered DOCX review PDFs, and changelog.

## Dashboard behavior
Open `dashboard/index.html` in a current browser; it works offline with no API or network dependency. Department, location and employee-status filters scope employee-linked records. Month and record-status filters scope dated/status-controlled operational records. Point-in-time employee headcount is intentionally not changed by month or record-status filters. The record explorer includes attendance, leave, correspondence, documents and tasks; its search, sortable headers and row details apply to the current filtered set. CSV export contains **all records matching the active filters and search**, not only the 250 rows currently rendered in the table viewport. The “record status” selector contains values used by different register types; selecting a value naturally excludes other record types without that status.

## Workbooks
`workbooks/administration_mis_demo.xlsx` is the populated example; `workbooks/administration_mis_blank_template.xlsx` has empty input registers with prepared table capacity, controlled dropdowns, blank-safe formula columns, leave-balance and monthly MIS formulas, alerts and the executive summary. Insert a new fictional department first when using a department ID not already in the list. Formula cells are blue; entry cells are pale yellow. Leave balances are not clamped to zero: negative balances are flagged for review. Monthly date criteria use real date serial boundaries (month start inclusive, next-month start exclusive).

## SQL, setup and free tools
The database is `database/administration_mis.sqlite`; schema and reporting statements are in `sql/`. Mermaid and rendered PNG ERDs are in `sql/erd.mmd` and `sql/erd.png`. To view/edit office files without paid Microsoft software, use LibreOffice Calc/Writer; use `sqlite3` or a free SQLite viewer for the database.

For regeneration, install `requirements.txt`, then run `python3 generate_project.py` followed by `python3 testing/finalize_v2.py`. Run `python3 testing/run_qa.py` for the reproducible validation suite. The extended suite uses LibreOffice, Chromium/Playwright, and Poppler tools when available; each unavailable test is reported as **UNVERIFIED**, not passed.

## Quality and compatibility disclosure
See `testing/qa_report.md` and `testing/qa_report.pdf`. Browser interactions were automated against Chromium in the build environment. DOCX files were converted with LibreOffice and every rendered page was reviewed as page images. Spreadsheet formula results were recalculated and smoke-tested with LibreOffice Calc. **Native Microsoft Excel and Microsoft Word were not available and have not been tested; native compatibility is unverified.** Chromium results do not establish behavior in every browser; other browsers and accessibility assistive technologies are also unverified.

## Limitations
This portfolio simulation is not production software. It has no authentication, access control, encryption, concurrent editing, actual institutional approvals or retention/back-up controls. Leave entitlements, deadlines and status meanings are illustrative. Spreadsheet calculations depend on the spreadsheet application's formula engine.

## UDC role alignment
Demonstrates structured record entry and maintenance, correspondence handling, file movement traceability, attendance and leave summaries, task follow-up, routine MIS reporting, data-quality checks and office documentation. See `documentation/interview_preparation.docx`.

## License and disclaimer
The software is provided under the standard MIT License in `LICENSE`. Data is synthetic demonstration content, and no affiliation or endorsement by the Indian Institute of Astrophysics is implied.
