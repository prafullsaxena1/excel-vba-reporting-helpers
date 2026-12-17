# Excel VBA Reporting Helpers

Small, reusable VBA modules for MIS reporting: safe last-row detection, report formatting, KPI columns, PDF export.

> Sample data only (synthetic). No employer or client data.

By **Prafull Saxena** — Data Visualization & MIS Analyst (Apple Maps, Waymo & Google Maps Ops @ Cognizant)
[LinkedIn](https://www.linkedin.com/in/prafull-saxena) · [Tableau Public](https://public.tableau.com/app/profile/prafull.saxena1791/vizzes)

## Contents

| File | What it does |
|---|---|
| `vba/ReportingHelpers.bas` | `LastRow`, `FormatAsReport`, `AddCapacityKpis`, `ExportSheetToPdf` |
| `sample_data/operational_capacity_tracker.csv` | 72-row synthetic dataset to try the macros on |

## Use

1. Open Excel, import `sample_data/operational_capacity_tracker.csv` into Sheet1.
2. Alt+F11, File > Import File, choose `vba/ReportingHelpers.bas`.
3. Run `AddCapacityKpis` (adds Manday_Deficit and Efficiency_Pct), then `FormatAsReport`.

## Conventions

- Bounded ranges only; no `A:A` full-column references.
- Helper logic kept in separate procedures so each can be reused.

Topics: `excel` `vba` `reporting-automation` `mis` `macros` `data-analytics`
