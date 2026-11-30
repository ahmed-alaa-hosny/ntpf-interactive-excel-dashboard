# NTPF outpatient waiting lists 2026: interactive Excel dashboard

Independent portfolio learning exercise using public data. Not employer work. No personal or patient data.

**Source:** National Treatment Purchase Fund (NTPF) Open Data, "OP Waiting List by Hospital 2026" and "by Speciality 2026", 10 month-end snapshots (29 Jan to 29 Oct 2026). https://www.ntpf.ie/waiting-list-data/open-data/

![dashboard preview](dashboard_preview.png)

*Preview redrawn from the same source data. The workbook itself has the live drop-downs.*

## What it is
One Excel workbook, `NTPF_Interactive_Dashboard.xlsx`, with a Dashboard sheet. Pick the month, adult or child list, a hospital and a specialty from drop-downs (yellow cells). Cards and two charts update:
- people waiting, people waiting 12+ months, and the 12+ month share, for the hospital view and the specialty view
- change in share against the previous month
- share waiting 12+ months by month (line) and people by waiting band for the chosen month (columns)

Formulas only (SUMIFS, INDEX, MATCH). No macros. Source data is on the `Data_*` sheets, unchanged from the CSVs.

## Key numbers (all hospitals, adults, as published)
- 29 Oct 2026: 627,285 people waiting, 115,310 of them 12+ months (18.4%).
- The hospital file and the specialty file are separate tables. They agree within 4 people for the national adult total (627,285 vs 627,283 in October).

## Limits
- The data counts people on outpatient lists at each month-end. It does not publish numbers treated or removed, so it cannot explain why a share changes.
- Hospital and specialty files cannot be cross-tabbed: there is no hospital-by-specialty breakdown.
- NTPF groups lists under 20 people as "Small Volume Specialties". They stay rolled up as published.
- Shares on small lists swing widely. Read small hospitals with care.

## Files
- `NTPF_Interactive_Dashboard.xlsx`: the workbook.
- `build_dashboard.py`: rebuilds the workbook from the two CSVs (Python 3, pandas, openpyxl): `python build_dashboard.py`.
- `OP_by_hospital_2026.csv`, `OP_by_speciality_2026.csv`: source files as downloaded from NTPF.

Companion project: SQL and Python analysis of the same data, https://github.com/ahmed-alaa-hosny/ntpf-outpatient-waiting-lists-sql-python
