# Modern Excel: Power Query, Dynamic Arrays & AI Workflows — Companion Pack

Official companion workbook & asset repository for **Volume 4** of *The Practical Excel Workplace Series*.

## Direct Download

Download the packaged companion archive from Releases:

**[Download `Vol4_Northstar_Modern_Pack.zip` (v1.0.0)](https://github.com/HKChannel/modern-excel-ai/releases/latest/download/Vol4_Northstar_Modern_Pack.zip)**

## Included Files (`seed=2026`, Microsoft 365)

| Path | Chapters | Description |
| :--- | :---: | :--- |
| `starter/V4_01_MultiYear_Sheets.xlsx` | Ch. 1–2 | Annual tabs `2023`–`2026` (`600` rows each = `2,400` rows) + `Live_Search_Report` staging tab |
| `starter/V4_02_GroupBy_Scan_AutoReport.xlsx` | Ch. 3–4 | `Merged_Monthly_Log` (`119` rows), `Sales_Transactions` (`480` rows), `Product_URLs` (`24` SKUs) |
| `starter/V4_03_Web_And_PowerQuery_Kit/Monthly_Drops/` | Ch. 5 | `6` monthly `.xlsx` branch exports (`360` baseline rows; `$507,125.15`) |
| `starter/V4_03_Web_And_PowerQuery_Kit/Northstar_Q4_Financials.pdf` | Ch. 5, 8 | 2-page financial summary PDF (`$1,694,000.00` Q4 total, `$0.00` variance) |
| `starter/V4_03_Web_And_PowerQuery_Kit/Web_Stock_Template.xlsx` | Ch. 6 | 30-day moving-average benchmark tracker with 3-color heatmap |
| `starter/V4_04_AI_Prompt_Library.md` | Ch. 7–9 | 6 tested copy-paste AI prompts + PII/control-total checklist |
| `starter/V4_05_AI_Workflow_Workbook.xlsm` | Ch. 6–9 | Macro-enabled workbook (`Messy_Customer_Reviews`, `Branch_Sales_Filter`, `Web_Dashboard_Export`) |
| `solution/V4_06_Completed_Solutions.xlsx` | All | Verified M365 `Formula2` arrays, `FILLDOWN` `LAMBDA`, `GROUPBY`/`PIVOTBY`, `=IMAGE()` PivotTable + Slicer, and Power Query outputs |

## Verified Checkpoints

- **Ch. 1:** `12` → `13` branches after adding `"Logistics"`; Data Validation bound to `=F8#`
- **Ch. 2:** `269` matches, `$646,805.40` revenue; Top-10 order `NS-2024-0586` (`$7,488.00`)
- **Ch. 3:** `119/119` rows filled by `SCAN`; `GROUPBY`/`PIVOTBY` tie to `$784,687.15` (`$0.00` variance)
- **Ch. 4:** `=FILLDOWN(A2:A120)` matches `SCAN`; `24/24` `=IMAGE()` thumbnails + `ptImageCatalog` + Slicer
- **Ch. 5:** Power Query consolidates `6` drops (`360` rows, `$507,125.15`) → `420` rows (`+$10,575.00`) with a 7th drop; PDF table ties to `$1,694,000.00`
- **Ch. 6:** `80/80` (`100.0%`) irregular review dates parsed to ISO `yyyy-mm-dd`
- **Ch. 7:** AI-built `FilterBranchReport` (`Midwest`): `26` visible rows (`$35,390.90`) == `COUNTIFS`; `ClearBranchFilter`: `120` rows
- **Ch. 8–9:** PDF Page 1 == Page 2 == `$1,694,000.00`; live `json.loads()` payload reflects exact `+$1,000.00` mutation

## Platform Notes

Volume 4 targets **Microsoft 365** (Windows Desktop primary; Excel for the Web supports dynamic arrays, `LAMBDA`, and `GROUPBY`). Update Power Query folder/PDF source paths via **Data → Queries & Connections** after extracting to a new local directory.

## Errata & Issues

Report workbook questions or errata at [Issues](https://github.com/HKChannel/modern-excel-ai/issues).
