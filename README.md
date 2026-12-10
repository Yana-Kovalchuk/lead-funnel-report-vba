# Lead Funnel Report (Excel VBA)

A one-click Excel macro that turns a raw CRM lead export into a funnel report: conversion at every stage, the biggest drop-off, conversion by lead source and by manager, plus a data-quality check.

I built it after working as a Lead Manager, where pipeline reports were assembled by hand every week. The macro does the same job in a few seconds and does not miss broken rows.

## What it does

1. **Reads** the `Leads` sheet (one row per lead: ID, created date, source, manager, last stage, status, hours to first contact).
2. **Validates every row** and moves broken ones to a `Data Issues` sheet with the reason:
   - missing Lead ID, date, source or manager
   - invalid date (for example `31.02.2026` typed as text)
   - unknown stage or status (typos such as `Qualifed`, `Closed`)
   - contradictions (status `Won` while the stage is `Proposal`)
3. **Builds the `Report` sheet**:
   - KPIs: leads, clients won, lead-to-client conversion, average hours to first contact
   - funnel table: leads reached per stage, % of all leads, step conversion, leads lost at each stage; the weakest step is highlighted
   - conversion by source and by manager, sorted best first
   - key findings written automatically in plain sentences
   - funnel bar chart
4. **Optional period filter**: set start and end dates on the `Settings` sheet.

## How to run

1. Open `Lead_Funnel_Report.xlsx` in Excel.
2. Press `Alt+F11`, then **File → Import File…** and choose `FunnelReport.bas`.
3. Close the editor, press `Alt+F8`, run `BuildFunnelReport`.
4. Save the workbook as **Excel Macro-Enabled Workbook (.xlsm)** to keep the macro.

To use your own data, paste a CRM export into `Leads` with the same seven columns and run the macro again. The report is rebuilt from scratch each time.

## Results on the sample data

The sample contains 320 fictional leads (January–November 2026) with 7 deliberately broken rows.

| Stage | Leads reached | Step conversion |
|---|---|---|
| New | 313 | – |
| Contacted | 255 | 81.5% |
| **Qualified** | **130** | **51.0%** ← biggest drop-off |
| Proposal | 93 | 71.5% |
| Won | 56 | 60.2% |

- Lead-to-client conversion: **17.9%** (56 of 313 valid leads); 7 rows excluded.
- Biggest leak: half of contacted leads never get qualified (111 lost at the Contacted stage).
- Referral converts at 55.3%, Instagram at 3.0%.
- The manager who replies fastest (2.9 h on average) converts 25.0%; the slowest (11.5 h) converts 11.9%.

## Skills shown

Excel VBA (arrays, validation logic, dynamic report layout, charts), funnel and conversion metrics, data-quality checks, process automation.

## Files

| File | Purpose |
|---|---|
| `Lead_Funnel_Report.xlsx` | Workbook with sample data and the Settings sheet |
| `FunnelReport.bas` | VBA module to import |
| `README.md` | This description |

All names and numbers in the sample data are fictional.
