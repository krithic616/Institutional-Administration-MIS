# Changelog — Institutional-Administration-MIS V2

**Release date:** 2026-12-07  
**Baseline:** V1 portfolio archive and independent inspection findings.

## Corrections and improvements

- Centralized dashboard filtering so employee-linked records, attendance, leave, correspondence, documents, tasks, KPIs, charts and the record explorer use consistent department, location, month, employee-status and record-status scopes. Headcount remains point-in-time and deliberately ignores month and record-status selections; this is explained in the dashboard and README.
- Restored the standalone dashboard’s canvas chart renderer and changed every chart series to use the same filtered data as its related table/KPIs. Exposed chart payloads to the automated suite for data-level assertions.
- Updated CSV export to apply all active filters and the search query and export every match rather than only the visible table slice. Updated the dashboard, manual and README wording to match.
- Expanded the record explorer to include attendance records and attendance status values; kept search, sorting, row-level detail, reset and responsive layouts working.
- Completed the blank workbook template: 1,000-row table/filter capacities; controlled cross-sheet dropdowns; blank-safe formulas; formula-driven leave balances and negative-balance warnings; date-safe month boundaries; alerts; Monthly MIS and dashboard summaries. Removed the duplicate monthly header and corrected empty-row count behavior.
- Replaced the abbreviated license file with the full standard MIT License grant, conditions and disclaimer.
- Adjusted DOCX spacing and margins; proportionally resized the user-manual screenshot to remove a sparse extra page. Updated the manual’s export description. All rendered pages of all five DOCX files were converted and visually reviewed.
- Updated README claims and limitations, including synthetic-only data, non-official status, point-in-time headcount behavior, offline dashboard behavior and explicit unverified native Excel/Word compatibility.
- Expanded `testing/run_qa.py` to independently execute all 30 SQL queries, reconcile database/CSV/dashboard/workbook metrics, calculate blank/populated workbook cases through LibreOffice, exercise the dashboard through Chromium and render DOCX review evidence. Added Playwright and Pillow to project requirements.

## Final verification snapshot

The final reproducible QA run reports **220 PASS, 0 FAIL, 0 UNVERIFIED** for checks executed in the build environment. These include independent execution of all 30 SQL reporting queries; SQLite integrity/foreign-key and data-count checks; formula recalculation and blank/new-record/negative-balance spreadsheet cases; dashboard filter/chart/search/CSV/sort/drill-down/reset/responsive tests; and rendering/raster review of every page across five Word documents.

Native Microsoft Excel and Microsoft Word were not available and were not tested. LibreOffice results do not establish native Microsoft Office compatibility. Other browser engines, accessibility assistive technologies, and nonfunctional/production-security controls are outside this verification scope. See [`testing/qa_report.md`](testing/qa_report.md) and [`testing/qa_report.pdf`](testing/qa_report.pdf) for the detailed test matrix and limitations.
