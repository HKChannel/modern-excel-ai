# Northstar Supply Co. — Volume 4 AI Prompt Library

Tested, copy-paste prompts for Chapters 7–9 of *Modern Excel: Power Query, Dynamic Arrays & AI Workflows*.

> **AI DATA PRIVACY & VERIFICATION CHECKLIST**
> 1. **Strip PII before pasting:** Remove customer names, emails, phone numbers, tax IDs, and confidential bank numbers. Send column headers plus 3–5 anonymized sample rows.
> 2. **Specify exact Excel objects:** Always name the workbook tab, Excel Table name, cell addresses, and expected output format.
> 3. **Verify against control totals:** Check every AI-generated regex, Python snippet, or VBA macro against known `COUNTIFS`, `SUM`, or PDF control totals with `0.00` variance before trusting results.

---

## Prompt 1 — Python in Excel (`=PY()`) Regex Date Cleaning (Ch. 6 & Ch. 7)

```text
Role: Senior Python in Excel analyst.
Context: Sheet `Messy_Customer_Reviews`, column `Raw_Review_Text` (rows 2:81).
Task: Extract the single review date embedded inside each text row and return
a pandas Series formatted strictly as ISO `yyyy-mm-dd`.
Supported patterns in sample rows:
- "Jan 5th, 2026"
- "02/14/26"
- "2026.03.09"
- "March 21 2026"
- "14-Apr-2026"
Constraints:
- Use only Python standard library (`re`, `datetime`) plus `pandas`.
- Return `"UNMATCHED"` (never raise an unhandled exception) if no date matches.
- Output a short verification line confirming `matched_count == total_rows`.
```

---

## Prompt 2 — Zero-UserForm Click-to-Filter VBA Macro (Ch. 7)

```text
Role: Excel VBA developer specializing in clean, maintainable automation.
Context: Sheet `Branch_Sales_Filter` contains structured Excel Table
`tblBranchOrders` (Field 2 is `Region`). Input cell `C4` holds the region
to filter (e.g., "Midwest"). Status cell `C5` displays the result message.
Control cell `F4` holds `=COUNTIFS(tblBranchOrders[Region],C4)` and `F5`
holds `=SUBTOTAL(103,tblBranchOrders[Order_ID])`.
Task: Write two `Option Explicit` public macros:
1. `FilterBranchReport`: filters `tblBranchOrders` Field 2 to `C4` (or calls
   `ClearBranchFilter` when `C4` is blank) and writes row count to `C5`.
2. `ClearBranchFilter`: clears any active filter and writes total rows to `C5`.
Constraints: No UserForms, no `Select`/`Activate`, no hardcoded row numbers.
```

---

## Prompt 3 — 4-Step VBA Runtime Error Debugging Loop (Ch. 7)

```text
My VBA macro threw this error during testing:
- Error message: [paste exact message or screenshot]
- Line highlighted in yellow: [paste exact line]
- Worksheet / Table name: Branch_Sales_Filter / tblBranchOrders
- Current VBA module code:
[paste module code]

Explain in 2 sentences why it failed, return only the minimal fixed
procedure, and tell me one assertion I can run to prove the fix works.
```

---

## Prompt 4 — PDF Financial Statement to Styled Excel Summary (Ch. 8)

```text
Role: Financial reporting analyst.
Input: Attached `Northstar_Q4_Financials.pdf` (2 pages).
Task: Extract Table 1 (Regional Revenue & Margin) and Table 2 (Category
Revenue & Net Contribution) into two structured tables with exact numeric
values (no commas inside raw numeric fields, 2 decimals).
Control check: Print a reconciliation row proving:
  Page1_Total_Q4_Revenue - Page2_Total_Q4_Revenue = 0.00
Apply Northstar styling notes: Navy #1F3864 header fill, white bold text,
Segoe UI 10pt, zebra striping #F7F9FC, and currency format `$#,##0.00`.
```

---

## Prompt 5 — Executive PowerPoint 4-Region KPI Deck Brief (Ch. 8)

```text
Role: Executive communications lead at Northstar Supply Co.
Input: Verified Q4 2026 regional totals from `Northstar_Q4_Financials.pdf`
(Northeast, Mid-Atlantic, Midwest, Southeast; Total Q4 Revenue $1,694,000.00).
Task: Produce a 3-slide executive deck outline aligned to our corporate Slide
Master (16:9, Navy #1F3864, Steel #2E75B6):
- Slide 1: Headline Q4 takeaway + 4 regional KPI callout cards
- Slide 2: Revenue vs. Gross Margin comparison & category mix insight
- Slide 3: Q1 2027 operational risks and 3 concrete action items
Constraint: Quote only numbers present in the verified input table.
```

---

## Prompt 6 — Excel-to-Cloudflare Worker JSON Sync Payload (Ch. 9)

```text
Role: Full-stack web engineer.
Context: Excel sheet `Web_Dashboard_Export` produces a live formula-driven
JSON payload in cell `A12` with schema:
{"updated":"ISO-8601","regions":[{"region":"...","q4_revenue":0.00,
"q4_target":0.00,"variance_pct":0.0000,"orders":0,"status":"..."}]}
Task: Generate a minimal Cloudflare Worker (JavaScript ES module) that:
1. Serves `GET /api/northstar-kpis` with `application/json` and CORS headers.
2. Stores/reads the JSON payload from R2 bucket binding `KPI_BUCKET`.
3. Validates `POST /api/northstar-kpis` using a bearer token stored in
   `env.SYNC_TOKEN` (never hardcode secrets).
Include a 1-line `curl` command to verify the live endpoint.
```
