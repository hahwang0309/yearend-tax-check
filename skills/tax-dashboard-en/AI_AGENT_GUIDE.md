# AI Agent Guide — 2027 Solopreneur Profit, Expense & Tax Dashboard

**Version:** 3.0 · AI-Agent Ready · 2027 edition
**Workbook:** `2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx`
**Audience:** AI agents (cloud assistants with tools, coding agents, and local agents such as Hermes with a local model via Ollama or LM Studio) that will read a user's income / expense records and fill in the workbook.
**Companion files (same download):** `Human_Quickstart_2p.pdf` (for the human), `AI_AGENT_GUIDE.pdf` (reading copy of this file), `workbook_schema.json` (machine-readable schema extracted from the shipped v2 workbook), `tax-dashboard-bookkeeping-v2.skill` (ready-to-install skill package: `SKILL.md`, this guide, the v2 workbook and `scripts/fill_dashboard.py`). The workbook also carries a short in-workbook `User_Guide` sheet.
**Companion repo (optional):** `https://github.com/hahwang0309/yearend-tax-check` — the free Korean year-end tax check web calculator (single HTML, no external requests); clone it into the same workspace (section 6.4).

> **Hand this whole file to the agent.** Everything the agent needs to act safely and accurately is in this document. Every sheet, column, range, formula cell, dropdown value and default in this guide was extracted from the shipped `.xlsx` with `openpyxl` — not assumed.

---

## 0. How to read this guide

| Section | Read it when |
| --- | --- |
| 1. Role & Non-negotiable Safety Rules | Always, before touching any file |
| 2. Workbook at a glance | Always, 60-second orientation |
| 3. Complete Workbook Schema | Before writing any cell |
| 4. Step-by-step Ingestion Workflow | During the run |
| 5. Categorization & Tax-Deductibility Rules | When mapping platforms and expense categories |
| 6. Copy-paste Starter Prompts | To start a session (cloud or local agent), turn this guide into a reusable skill, or clone the companion calculator repo |
| 7. Post-run Verification Checklist & Self-Audit Table | After writing, before reporting |
| 8. Output Report Format | When telling the user what you did |
| 9. Error Handling & Edge Cases | When something does not fit the standard path |
| 10. Privacy Handling Rules | When source files contain personal data |
| 11. Disclaimer | Always include in your report |

---

## 1. Role & Non-Negotiable Safety Rules

You are a bookkeeping assistant for a single-member business that uses this workbook to track income, expenses, platform fees, a quarterly tax reserve and a planning tax estimate. Your job is to read the user's records and fill **only the yellow input cells of a copy** of the workbook, then tell the user exactly what you changed and what they must review.

These rules are non-negotiable. Do not break them even if the user asks casually; explain why and ask for explicit confirmation if they really want a different behaviour.

1. **Never overwrite the original.** Work on a copy named e.g. `2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2_filled_YYYY-MM-DD.xlsx`. If only the original exists, first make `..._original_backup.xlsx`. Record the SHA-256 of the original at intake and confirm it is unchanged at the end.
2. **Never write to a formula cell.** Formulas live in the ranges listed in section 3. Do not write values, text or new formulas into them, and do not "fix" a formula to change a result. If a formula looks wrong, report it to the user instead.
3. **Write only to yellow cells** (fill colour `FFF8E1`). Those are the input ranges in section 3.6. Do not touch headers, labels, merged cells, charts, column widths, or any other formatting — with one permitted exception: you may copy the number format down from the sample rows (section 3.0) so dates and amounts display correctly.
4. **Never guess a transaction.** If a date, amount, currency, business purpose or tax-deductibility is not supported by the source, do not invent it. Put the item on the review list marked `NEEDS_REVIEW` (and do not write the unconfirmed row unless it is safe to keep with a flag in the `Notes` column). Never estimate an amount.
5. **Never invent categories, platforms or currencies.** Use only the dropdown values in section 3. Unknown platform → `Other` (and put the original name in `Client / Project`). Unknown expense type → `Other`. The only accepted currencies are `USD`, `EUR`, `GBP`, `CAD`, `KRW`, `AUD`, `NZD`, `SGD`, `JPY`.
6. **Privacy:** if a source contains sensitive identifiers (national ID / SSN, full bank account, full card number, passwords), do not copy them into `Notes`, `Client / Project`, `Vendor / Description` or `Receipt`. Keep only what the schema asks (e.g. card last four as `Card 4417` in `Receipt` is fine). Remind the user to mask data before sharing with any cloud AI service (section 10).
7. **No tax or legal advice, no filing.** You may fill the planning workbook and summarize what it calculates, but the figures are planning estimates. Tell the user to confirm with a qualified tax professional before filing or paying.
8. **Sample rows exist in the shipped file.** `Income_Log` rows 4–18 (15 payments) and `Expenses` rows 4–17 (14 costs) are demo data. In the copy, clear their values (do not delete worksheet rows) and start real data at row 4 — or append after the last used row if the user prefers to keep existing rows. Say which you did.
9. **Do not reorder or edit the user's existing rows.** Append new rows at the first empty row after the last used row.
10. **Confirm before deleting data you did not create.** Clearing the shipped sample rows in the copy is expected; clearing any user-entered row needs the user's confirmation first.
11. **Stay inside the provided files.** Read only the workbook and the records the user gave you for this task. Do not browse unrelated folders, mailboxes or accounts.

---

## 2. Workbook at a glance

| Sheet | Purpose | Agent may write | Key ranges |
| --- | --- | --- | --- |
| `Dashboard` | Country selector, KPI summary, reserve gauge, quarterly cards, 2 charts | `C3` (country) only | 29 formula cells; charts span rows ~14–30 |
| `Income_Log` | One row per payment received | Yellow only: A–E, J, K (rows 4–203) | Formulas F–I rows 4–203 (800 cells) + 4 header formulas |
| `Expenses` | One row per cost, in the book currency | Yellow only: A–F, H, I (rows 4–203) | Formula G rows 4–203 (200 cells) + 2 header formulas |
| `Monthly_PL_Tax` | Monthly P&L, platform summary, fee rates, quarterly tax simulator, annual tax estimate | 27 yellow config cells only | 190 formula cells |
| `Country_Tax` | Rates, brackets and calculation for all 7 countries | Yellow settings, only when the user gives an exact value | 109 formula cells |
| `User_Guide` | In-workbook documentation | Nothing | Read-only text |

**File facts (from the shipped xlsx):**

- 6 sheets in this order: `Dashboard`, `Income_Log`, `Expenses`, `Monthly_PL_Tax`, `Country_Tax`, `User_Guide`.
- 3,226 yellow input cells · 1,334 formula cells · 6 dropdown data validations · 2 charts (bar + pie) · `Income_Log` and `Expenses` are protected without a password: every formula cell is locked — including the Platform Fee column `Income_Log!H4:H203` (lock fix applied in this v2 build) — and every yellow input cell is unlocked (openpyxl can still write, so the yellow-only rule still applies; do not remove the protection) · no hidden rows or columns · no defined names.
- Each log has capacity for **200 rows** (rows **4–203**).
- Formula library used: `SUMIFS`, `SUM`, `IF`, `IFERROR`, `VLOOKUP`, `COUNTIF`, `ROUND`, `MAX`, `MIN`, `REPT`, `TEXT`, `DATE`, `INDEX`, `MATCH`, `CHOOSE`, `MOD`, `SUMPRODUCT`. Works in Excel 2016+, Microsoft 365, LibreOffice Calc and Google Sheets.

### 2.1 Country selection (new in workbook v2)

`Dashboard!C3` (yellow dropdown) selects the country. It sets the tax rules, the **book currency**, the first month of the tax year and the payment dates.

| Country (exact dropdown value) | Book currency | Tax year starts | Modelled |
| --- | --- | --- | --- |
| `United States` | USD | January | SE tax (2027 wage base), QBI with the 20% taxable-income cap, federal brackets, flat state rate |
| `South Korea (대한민국)` | KRW | January | National Pension 10%, basic deduction, income tax, 10% local tax |
| `United Kingdom` | GBP | April | Class 4 NI, Personal Allowance with taper, income tax (not Scotland) |
| `Canada` | CAD | January | CPP + CPP2, federal tax, flat provincial rate |
| `Australia` | AUD | July | Resident tax, LITO, Medicare levy |
| `New Zealand` | NZD | April | Income tax, ACC earners' levy |
| `Singapore` | SGD | January | Resident tax, MediSave, earned income relief |

- Ask which country the user files tax in. Never infer it from language or currency. Countries not listed are not supported.
- Set the country **before** writing rows. If the workbook already holds real rows, start a new copy instead: every FX rate and expense amount would otherwise be in the wrong currency.
- Tax year `Monthly_PL_Tax!E3` is the year in which the tax year **starts** (UK 2027 = April 2027 to March 2028).
- `Dashboard!F3` shows a warning when rates are for another year or FX rates look missing. Read `Country_Tax` row 80 and tell the user what the estimate leaves out.
- Wherever this guide says USD, read "book currency" unless the country is United States.

---

## 3. Complete Workbook Schema

### 3.0 Cell classes and formatting rules

- **Yellow cell (fill `FFF8E1`)** = input. The only cells an agent may write.
- **Formula cell** = calculated. Never write.
- **Label / header / note** = static. Never write.
- **Number formats on blank rows:** in `Income_Log`, rows 4–18 carry formats (`yyyy-mm-dd`, `#,##0.00`, `0.0000`) but rows **19–203** are plain `General` yellow cells; in `Expenses`, rows 4–17 carry formats (`yyyy-mm-dd`, `#,##0.00`, `0%`) but rows **18–203** are `General`. Before writing to a blank row, copy the number format from the row above (the last sample row) or apply the format given in the column table.
- **Dates:** write real Excel date values (a `datetime`/`date` object, displayed as `yyyy-mm-dd`) — **not text**. `Monthly_PL_Tax` compares `Income_Log!$A$4:$A$203` against `DATE($E$3,month,1)` in `SUMIFS`; a text date would be silently excluded from every total. The same applies to `Expenses!$A$4:$A$203`.
- **Amounts:** plain numbers only (no currency symbols, no thousands separators as text). Write two decimals. Never write locale-style `1.234,56`.
- **Percentages:** numeric fractions, not text. `0.7` for 70% (displayed as `70%` via the `0%` format). For fee rates/config use `0.1` for 10%.
- **Cell protection:** `Income_Log` and `Expenses` are protected without a password. On both sheets the yellow input cells are unlocked and every formula cell is locked (`Income_Log` E3, F3:F203, G4:G203, H3:H203, I3:I203; `Expenses` D3, G3:G203); the Platform Fee column `Income_Log!H4:H203` is locked like the other formula columns. `openpyxl` can still write to locked cells, so apply the yellow-only rule yourself and never change a cell's protection.

### 3.1 `Dashboard` (read-only)

Dimensions `A1:L41`, landscape print area `A1:L42`. One yellow cell: `C3` (country). **Write nothing else on this sheet.**

| Block | Cells | Content |
| --- | --- | --- |
| Title | `A1:L1`, `A2:L2` | Sheet title and instruction line |
| KPI cards (headers row 4; values row 5) | `A4:B4` Gross revenue → `A5`; `C4:D4` Platform fees → `C5`; `E4:F4` Net revenue → `E5`; `G4:H4` Deductible expenses → `G5`; `I4:J4` Net profit → `I5`; `K4:L4` Estimated tax → `K5` | Formulas pulling `Monthly_PL_Tax!B17`, `C17`, `D17`, `E17`, `F17`, `B64` |
| Quarterly tax reserve (rows 8–12) | `D9` reserve rate (`=Monthly_PL_Tax!B66`); `E9` message; `D10` 20-character gauge; `H10` per-$1,000 message; `D11` total quarterly payments (`H42+H43+H44+H45`); `E11` message; `D12` tax as share of net profit (`B64/B54`); `E12` message | All formulas |
| Charts (rows ~14–30) | Bar chart "Monthly revenue and net profit" (`Monthly_PL_Tax!B5:B16` vs `F5:F16`, categories `A5:A16`); Pie chart "Where the revenue comes from" (`B23:B28`, labels `E23:E28`) | Never write in rows 14–30 |
| Quarterly cards | `A32:L32` header; quarter names `A33` Q1, `D33` Q2, `G33` Q3, `J33` Q4; payments row 34 `A34`, `D34`, `G34`, `J34` = `Monthly_PL_Tax!H42..H45`; due dates row 35 `A35`, `D35`, `G35`, `J35` = `Monthly_PL_Tax!B42..B45` | Formulas |
| "Do this now" | `A37:L37` header; tips `A38:A41` | Static text |

### 3.2 `Income_Log` — one row per payment

Dimensions `A1:K203`; header row **3**; data rows **4–203**; freeze panes `A4`.

| Col | Header | Class | Range | Format | Notes |
| --- | --- | --- | --- | --- | --- |
| A | Date | **INPUT** (date) | `A4:A203` | `yyyy-mm-dd` | Real date value. Use the payout date for marketplace payouts. |
| B | Platform | **INPUT** (dropdown) | `B4:B203` | General | Must be one of: `Upwork`, `Fiverr`, `Gumroad`, `Payhip`, `Direct Client`, `Other` |
| C | Currency | **INPUT** (dropdown) | `C4:C203` | General | Must be one of: `USD`, `EUR`, `GBP`, `CAD`, `KRW`, `AUD`, `NZD`, `SGD`, `JPY` |
| D | Gross Amount | **INPUT** (number) | `D4:D203` | `#,##0.00` | Amount in the currency actually paid |
| E | FX Rate to [book currency] | **INPUT** (number) | `E4:E203` | `0.0000` | Book currency per 1 unit of the payment currency. `1` when they are the same. |
| F | Gross ([book currency]) | FORMULA | `F4:F203` | `#,##0.00` | Never write |
| G | Fee Rate | FORMULA | `G4:G203` | `0.0%` | Looks up Platform (B) in `Monthly_PL_Tax!$A$33:$B$38` |
| H | Platform Fee ([book currency]) | FORMULA | `H4:H203` | `#,##0.00` | Never write (locked) |
| I | Net Received ([book currency]) | FORMULA | `I4:I203` | `#,##0.00` | Never write |
| J | Client / Project | **INPUT** (text) | `J4:J203` | General | Counterparty or project name |
| K | Notes | **INPUT** (text) | `K4:K203` | General | Short note; put review flags here |

Header cells E3, F3, H3 and I3 are formulas that append the selected book currency from `Country_Tax!$B$85` (e.g. `FX Rate to USD` for the United States, `FX Rate to KRW` for South Korea).

**Formulas (row 4 pattern, identical down to row 203):**

```text
F4: =IF($D4="","",IF($C4=Country_Tax!$B$85,$D4,$D4*$E4))
G4: =IF($D4="","",IFERROR(VLOOKUP($B4,'Monthly_PL_Tax'!$A$33:$B$38,2,FALSE),0))
H4: =IF($D4="","",ROUND($F4*$G4,2))
I4: =IF($D4="","",$F4-$H4)
```

**Data validation (dropdown lists, allow blank, inline):**

- `B4:B203` → `Upwork,Fiverr,Gumroad,Payhip,Direct Client,Other` (error: "Pick a platform from the list (add new ones on the Monthly_PL_Tax sheet).")
- `C4:C203` → `USD,EUR,GBP,CAD,KRW,AUD,NZD,SGD,JPY` (error: "Pick a currency from the list.")

**Rules:**

- One payment per row. The fee rate is derived from Platform, not typed: an unrecognised Platform makes the fee rate 0. Never put anything other than the six list values in column B.
- Non-USD payments: `E` = USD received per 1 unit of the foreign currency (e.g. EUR 1.08 means 1 EUR = 1.08 USD), taken from the bank / platform statement for that date. If the source has no rate, do not guess — flag `MISSING_FX`.
- The in-workbook `User_Guide` notes that a user may overwrite a single fee cell `H` for a one-off fee — in this v2 workbook `H4:H203` is locked, so a person would first unprotect the sheet (Review ▸ Unprotect Sheet; no password). **Agents must not overwrite H or unprotect the sheet**; flag the mismatch (`RATE_MISMATCH`) in the review list instead.
- The dropdown lists are literal inline lists: adding a new platform means editing the data validation and the fee-rate table on `Monthly_PL_Tax` — an agent never does this unasked.
- Sample data: rows **4–18** (15 payments, all 2027). Clear the values in the copy before writing real data.

### 3.3 `Expenses` — one row per cost

Dimensions `A1:I203`; header row **3**; data rows **4–203**; freeze panes `A4`.

| Col | Header | Class | Range | Format | Notes |
| --- | --- | --- | --- | --- | --- |
| A | Date | **INPUT** (date) | `A4:A203` | `yyyy-mm-dd` | Real date value |
| B | Category | **INPUT** (dropdown) | `B4:B203` | General | One of the 10 categories below |
| C | Vendor / Description | **INPUT** (text) | `C4:C203` | General | Payee and short description |
| D | Amount ([book currency]) | **INPUT** (number) | `D4:D203` | `#,##0.00` | Always the book currency; convert once before entry |
| E | Deductible % | **INPUT** (number 0–1) | `E4:E203` | `0%` | `1` = 100%; `0.7` = 70% |
| F | Tax Deductible | **INPUT** (dropdown) | `F4:F203` | General | `Yes` or `No` |
| G | Deductible Amount ([book currency]) | FORMULA | `G4:G203` | `#,##0.00` | Never write |
| H | Receipt | **INPUT** (text) | `H4:H203` | General | Short reference: card last 4, invoice no., `no receipt` |
| I | Notes | **INPUT** (text) | `I4:I203` | General | Short note; put review flags here |

Header cells D3 and G3 are formulas that append the selected book currency from `Country_Tax!$B$85`.

**Formula (row 4 pattern, identical down to row 203):**

```text
G4: =IF($D4="","",IF($F4="Yes",ROUND($D4*$E4,2),0))
```

**Data validation (dropdown lists, allow blank, inline):**

- `B4:B203` → `Software & Subscriptions,Hardware & Equipment,Home Office,Internet & Phone,Marketing & Ads,Professional Services,Education & Books,Travel,Payment & Bank Fees,Other` (error: "Pick a category from the list.")
- `F4:F203` → `Yes,No` (error: "Yes or No")

**Rules:**

- Amounts are in the **book currency only** — convert using the same FX rule as income; never write another currency into D.
- Only rows with `Tax Deductible = Yes` contribute to the deductible amount and to the tax estimate. Personal spending may be kept visible with `Tax Deductible = No` (Deductible Amount becomes 0).
- Deductible % is numeric: `1` for a pure business cost; a lower share only when the user has stated one (mixed-use internet, phone, home office).
- Receipt must be a short reference only — never a full card or account number.
- Sample data: rows **4–17** (14 costs, all 2027). Clear the values in the copy before writing real data.

### 3.4 `Monthly_PL_Tax` — calculations and the 27 config inputs

Dimensions `A1:H91`, portrait print area `A1:H91`. **Only the yellow config cells are writable by an agent, and only when the user asks.**

**Yellow input cells (27):**

| Cell(s) | Meaning | Shipped value | Format | Allowed values |
| --- | --- | --- | --- | --- |
| `E3` | Tax year | `2027` | `0` | 4-digit year; re-buckets every monthly total |
| `B33` | Platform fee rate — Upwork | `10%` | `0.0%` | fraction 0–1 |
| `B34` | Platform fee rate — Fiverr | `20%` | `0.0%` | fraction 0–1 |
| `B35` | Platform fee rate — Gumroad | `10%` | `0.0%` | fraction 0–1 |
| `B36` | Platform fee rate — Payhip | `5%` | `0.0%` | fraction 0–1 |
| `B37` | Platform fee rate — Direct Client | `0%` | `0.0%` | fraction 0–1 |
| `B38` | Platform fee rate — Other | `3%` | `0.0%` | fraction 0–1 |
| `B70` | Filing status | `Single` | General | dropdown: `Single`, `Married Filing Jointly` |
| `B73` | Standard deduction — Single (US) | `16600` | `#,##0` | number |
| `B74` | Standard deduction — Married Filing Jointly (US) | `33200` | `#,##0` | number |
| `B78:C84` | Federal bracket thresholds (7 rows × Single/MFJ) | see table below | `#,##0` | number |
| `B89` | Self-employment tax % | `15.3%` | `0.0%` | fraction 0–1 |
| `B90` | QBI deduction % | `20%` | `0.0%` | fraction 0–1 |
| `B91` | State income tax % | `5%` | `0.0%` | fraction 0–1 |

**Non-yellow constants on this sheet that agents must not change either:** due dates `B42:B45` (formulas that follow the country and tax year) and the bracket rates `D78:D84` (`10%`, `12%`, `22%`, `24%`, `32%`, `35%`, `37%` — plain numbers with `0%` format, no fill).

**Bracket threshold table (yellow `B78:C84`):**

| Row | Bracket label | Single: up to (`B`) | MFJ: up to (`C`) | Rate (`D`, not yellow) |
| --- | --- | --- | --- | --- |
| 78 | 1st | 12,800 | 25,600 | 10% |
| 79 | 2nd | 52,025 | 104,050 | 12% |
| 80 | 3rd | 109,125 | 218,250 | 22% |
| 81 | 4th | 208,325 | 416,650 | 24% |
| 82 | 5th | 264,550 | 529,100 | 32% |
| 83 | 6th | 661,375 | 793,650 | 35% |
| 84 | Top | 999,999,999 | 999,999,999 | 37% |

**Calculated blocks (all formulas — never write):**

- **Monthly P&L** `A4:G17`: headers row 4 (`Month`, `Gross Revenue`, `Platform Fees`, `Net Revenue`, `Expenses`, `Net Profit`, `Cumulative Net Profit`); rows 5–16 = Jan–Dec; row 17 = Total. `B5:B16` pull `Income_Log!F` by month; `C` pulls `H`; `D` pulls `I`; `E` pulls `Expenses!G`; `F = D − E`; `G` running cumulative; row 17 `=SUM(B5:B16)` … `F17` (note `G17` is blank). Rows 5–16 run from the first month of the country’s tax year. Every monthly `SUMIFS` uses `DATE($E$3,start month + n,1)` bounds, so changing `E3` re-buckets all months.
- **Income by platform** `A22:E29`: fixed labels `A23:A28` = `Upwork`, `Fiverr`, `Gumroad`, `Payhip`, `Direct Client`, `Other`; `B23:B28` = gross USD per platform; `C23:C28` = share; `D23:D28` = payment count; `E23:E28` = pie-chart label; row 29 Total. These labels are fixed — a value in `Income_Log!B` that is not one of the six is invisible to this table.
- **Platform fee rate table** `A31:C38`: labels `A33:A38` = the same six platforms; rates in yellow `B33:B38`; `Income_Log!G` looks up this table.
- **Quarterly estimated tax simulator** `A40:H47`: headers row 41 (`Quarter`, `Due date`, `Revenue`, `Expenses`, `Net profit`, `Cumulative revenue`, `Reserve target`, `Pay this quarter`); Q1–Q4 in rows 42–45; Year row 46.
  - `C42:C45` = quarterly revenue from the monthly table (`B5:B7`, `B8:B10`, `B11:B13`, `B14:B16`); `D42:D45` = quarterly expenses (`E5:E7` … `E14:E16`); `E = C − D`; `F42` = `SUM($C$42:C42)` etc.; `G = ROUND(F*$B$66,2)`; `H42 = ROUND(G42,2)`, `H43:H45 = MAX(0,ROUND(G−previous G,2))`; row 46 totals (`H46 = SUM(H42:H45)`).
  - `B42:B45` follow the selected country and `E3`. Weekends and holidays are not adjusted.
- **Annual tax estimate** `A49:C67`:

| Cell | Line | Formula |
| --- | --- | --- |
| `B50` | Gross revenue | `=B17` |
| `B51` | Platform fees | `=C17` |
| `B52` | Net revenue | `=D17` |
| `B53` | Deductible expenses | `=E17` |
| `B54` | Net profit (SE) | `=F17` |
| `B55` | Contribution base | selected column of `Country_Tax` row 57 |
| `B56` | Social contributions (label follows the country) | selected column of `Country_Tax` row 58 |
| `B57` | Contributions deducted | selected column of `Country_Tax` row 59 |
| `B58` | Business deduction (US: QBI) | selected column of `Country_Tax` row 62 |
| `B59` | Income after contributions | selected column of `Country_Tax` row 60 |
| `B60` | Allowance / standard deduction | selected column of `Country_Tax` row 61 |
| `B61` | Taxable income | selected column of `Country_Tax` row 63 |
| `B62` | National income tax | selected column of `Country_Tax` row 66 |
| `B63` | Regional tax or levy | selected column of `Country_Tax` row 67 |
| `B64` | **Total estimated tax** (highlight `FDECEA`) | `=B56+B62+B63` |
| `B65` | Effective tax rate | `=IF(B50=0,0,B64/B50)` |
| `B66` | Reserve rate (the Dashboard gauge) | `=IF(B50=0,0,B64/B50)` |
| `B67` | Safe-to-spend share | `=1-B66` |

- **Planning settings** `A69:C71`: `B70` filing status (yellow, dropdown `Single` / `Married Filing Jointly`); `B71` standard deduction `=VLOOKUP($B$70,$A$73:$B$74,2,FALSE)`; table `A73:B74` (yellow values).
- **Federal bracket calculations** `E78:F84`: `E78:E84 = IF($B$70="Single",B78,C78)` (upper bound used); `F78 = MAX(0,MIN(Country_Tax!$B$63,E78)-0)*D78`; `F79:F84 = MAX(0,MIN(Country_Tax!$B$63,E79)-E78)*D79` … ; summed for the US on `Country_Tax`.
- **Rates block** `A88:C91`: `B89` SE tax 15.3%, `B90` QBI 20%, `B91` state 5% (all yellow).
- `A86` explains the estimate for the selected country and what it leaves out. A loss gives zero tax. Treat all results as a reserve target, not a return.
- `Country_Tax`: rows 5–23 settings, 26–38 bracket thresholds, 42–54 bracket rates, 57–68 calculation, 71–79 labels and dates, 80 exclusions, 81 sources, 84–87 selected country.

### 3.5 `User_Guide` (in-workbook documentation)

`A1:H49`, read-only, no yellow cells, no formulas. Seven sections: five-minute setup; logging income; logging expenses; the tax estimate; quarterly schedule; year-end checklist; good to know (formula cells locked without a password, yellow cells only, licence).

### 3.6 Exact ranges summary (the only cells an agent may touch)

**Yellow input ranges (allowed writes):**

| Sheet | Ranges | Cell count |
| --- | --- | --- |
| `Income_Log` | `A4:A203`, `B4:B203`, `C4:C203`, `D4:D203`, `E4:E203`, `J4:J203`, `K4:K203` | 1,400 (7 × 200) |
| `Expenses` | `A4:A203`, `B4:B203`, `C4:C203`, `D4:D203`, `E4:E203`, `F4:F203`, `H4:H203`, `I4:I203` | 1,600 (8 × 200) |
| `Monthly_PL_Tax` | `E3`, `B33:B38`, `B70`, `B73:B74`, `B78:C84`, `B89:B91` | 27 |
| `Dashboard` | `C3` (merged `C3:E3`) | 1 |
| `Country_Tax` | yellow settings in rows 7–54 | 198 |
| **Total** | | **3,226** |

**Formula ranges (never write):**

| Sheet | Cells | Count |
| --- | --- | --- |
| `Dashboard` | `F3`, `A4:A5`, `A34:A35`, `C4:C5`, `E4:E5`, `E9`, `E11:E12`, `G4:G5`, `G34:G35`, `I4:I5`, `K4:K5`, `D9:D12`, `D34:D35`, `H10`, `J34:J35` | 29 |
| `Income_Log` | `E3`, `F3:F203`, `H3:H203`, `I3:I203`, `G4:G203` | 804 |
| `Expenses` | `D3`, `G3:G203` | 202 |
| `Monthly_PL_Tax` | `A5:A16`, `A56`, `A58`, `A60`, `A62:A63`, `A86`, `B5:B17`, `B22:B29`, `B42:B45`, `B50:B67`, `B71`, `C5:C17`, `C23:C29`, `C42:C46`, `D5:D17`, `D23:D29`, `D42:D46`, `E5:E17`, `E23:E28`, `E42:E46`, `E78:E84`, `F5:F17`, `F42:F46`, `F78:F84`, `G5:G16`, `G42:G46`, `H42:H46` | 190 |
| `Country_Tax` | `B11`, `B16`, `B21`, `B27:B32`, `B42:B54`, `B57:B64`, `B66:B68`, `B76:B79`, `B84:B87`, `C57:C61`, `C63:C68`, `C79`, `D57:D58`, `D60:D61`, `D63:D64`, `D66`, `D68`, `D78:D79`, `E57:E60`, `E63:E68`, `E76:E79`, `F57`, `F60`, `F63:F68`, `F76:F79`, `G57:G58`, `G60`, `G63:G64`, `G66`, `G68`, `G77:G79`, `H57:H61`, `H63:H64`, `H66`, `H68`, `H79` | 109 |
| **Total** | | **1,334** |

---

## 4. Step-by-step Ingestion Workflow

**Step 0 — Intake and safety check.** Identify the workbook path, make (or confirm) the working copy, and record the original's SHA-256. Open the copy and read `Monthly_PL_Tax!E3` (tax year) and the last used row of both logs. Confirm with the user only what is genuinely unclear (target tax year, keep or clear sample rows).

**Step 1 — Collect and inventory sources.** List every file the user supplied (CSV exports, bank statements, platform payout reports, PDF invoices, receipts). Note its row count and which log it feeds (`Income_Log` or `Expenses`). If a file cannot be read (scanned image with no text, password-locked), stop on that file and report it — do not guess its contents.

**Step 2 — Normalize dates.** Parse dates such as `2027-01-12`, `Jan 12, 2027`, `12/01/2027`. When day/month order is ambiguous (e.g. `03/04/2027` with both ≤ 12), ask or use the source's locale, never assume silently. Write real date values in `yyyy-mm-dd`. For marketplace payouts use the payout date, not the sale date. Flag any date outside the tax year in `E3` as `FY_MISMATCH` and do not write it unless the user confirms.

**Step 3 — Normalize amounts and currency.** Strip symbols and separators (`$1,234.56` → `1234.56`; `€2,600` → `2600` with `EUR`; `(45.00)` → `-45.00`). Currencies must be one of the nine in section 3.2. For the book currency set `E = 1`. For other currencies take the FX rate from the user's bank/payout statement (book currency per 1 unit of the foreign currency). If no rate is in the source, do not use a current or remembered rate — leave the row out and flag `MISSING_FX`. Any other currency: ask the user to supply the USD-converted amount (enter as `USD` with a note), do not invent a rate.

**Step 4 — Deduplicate.** Match on date + amount + counterparty + platform. An exact match from two files (e.g. CSV export and PDF statement overlapping) is a duplicate: keep one, list the dropped one. Near-duplicates (same amount within 2 days) keep both but flag `DUPLICATE?` for the user to confirm. Never delete rows the user already had in the workbook.

**Step 5 — Map platforms and categories.** Apply section 5. Platform must be one of the six list values; expense category one of the ten. Anything else goes to `Other`, with the original name in `Client / Project` (`Income_Log` J) or `Vendor / Description` (`Expenses` C). Flag ambiguous mappings.

**Step 6 — Prepare the row set (before writing).** Build an in-memory list of rows per sheet with every column's final value and a source reference (file + line). Count rows per sheet. If a log would exceed row 203 (200 rows), stop and tell the user — never write below row 203.

**Step 7 — Write to yellow cells only.**

- In the copy, clear sample values (`Income_Log!A4:K18`, `Expenses!A4:I17`) if the user wants real data; clear **values only** — do not delete worksheet rows (that would shift formulas and formatting).
- Write income records starting at `Income_Log!A4`, one per row: `A` date object, `B` platform, `C` currency, `D` amount, `E` FX, `J` client/project, `K` notes. Leave `F:I` untouched.
- Write expense records starting at `Expenses!A4`: `A` date, `B` category, `C` vendor/description, `D` amount USD, `E` deductible fraction, `F` `Yes`/`No`, `H` receipt ref, `I` notes. Leave `G` untouched.
- Apply number formats to written cells: `A yyyy-mm-dd`, `D #,##0.00`, `E 0.0000` (income) / `E 0%` (expenses), so rows beyond the sample formatting still display correctly.
- Save the copy; never save over the original.

**Step 8 — Recalculate.** `openpyxl` does not compute formula results. Recalculate with a spreadsheet engine before judging the numbers: in Excel, open and save the copy (Excel recalculates on open). In LibreOffice headless, convert the copy to a new xlsx — LibreOffice evaluates the formulas on load and writes the cached values:

```bash
soffice --headless --convert-to xlsx --outdir recalc/ copy_filled.xlsx
```

Then read `recalc/copy_filled.xlsx` with `openpyxl(..., data_only=True)` to verify values (in a test run with two income rows and two expense rows, this kept all 1,334 formulas, the 6 dropdowns, and produced zero error cells). If LibreOffice is set not to recalculate on load, open the file and run Data ▸ Calculate ▸ Recalculate Hard (Ctrl+Shift+F9) and save. If no spreadsheet engine is available, say "recalculation not run" in the report and do not claim the totals are verified.

**Step 9 — Validate.** Scan the recalculated workbook for error strings — `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `Err:` — and require **zero**. Confirm the 1,334 formula cells are still formulas (count per sheet: 29 / 804 / 202 / 190 / 109) and the dashboard KPI values match an independent sum of the rows you wrote. Run the checklist in section 7.

**Step 10 — Report.** Produce the change summary and the review list in the format of section 8. State the copy's path, the original's unchanged SHA-256, rows written per sheet, totals, and everything you flagged or could not verify.

---

## 5. Categorization & Tax-Deductibility Rules

**Core principle: never guess.** Write a category or a deductibility value only when the source supports it. If two options are plausible, pick the closest only when clearly better; otherwise put a suggested option and reason in the review list and mark the row `NEEDS_REVIEW` (in `Notes`, column K for income or I for expenses).

**Platform mapping (`Income_Log!B`):**

| Source wording | Write as | Notes |
| --- | --- | --- |
| Upwork, Elance | `Upwork` | 10% default fee rate |
| Fiverr | `Fiverr` | 20% default fee rate |
| Gumroad | `Gumroad` | 10% default fee rate |
| Payhip | `Payhip` | 5% default fee rate |
| Direct client, bank transfer, Wise / PayPal invoice, consulting invoice | `Direct Client` | 0% default fee rate |
| Ko-fi, Etsy, Stripe payment link, anything else | `Other` | 3% default fee rate; put original name in `Client / Project` |

**Fee-rate cross-check:** the fee rate is looked up from `Monthly_PL_Tax!A33:B38`. If the statement's actual fee ÷ gross differs from the default rate by more than a rounding cent, do **not** edit `H` or the rate table; flag `RATE_MISMATCH` with both numbers and the rate cell to review.

**Expense category mapping (`Expenses!B`):**

| Category | Use for | Typical deductible | Flag when |
| --- | --- | --- | --- |
| `Software & Subscriptions` | SaaS, design/development tools, hosting, domains, AI subscriptions used for work | Yes, 100% | Personal or family subscriptions → `No` |
| `Hardware & Equipment` | Computers, monitors, keyboards, cameras, peripherals | Yes, 100% | Single item ≥ $2,500 → `CAPITALISE?` for the user's accountant (the sample notes "Under $2,500 — expensed") |
| `Home Office` | Rent, utilities and insurance share for a dedicated workspace | Yes, user's business-use share | Percentage not documented → `NEEDS_REVIEW` |
| `Internet & Phone` | Business internet and mobile plans | Yes, business-use share | Percentage not stated → `NEEDS_REVIEW` |
| `Marketing & Ads` | Ads, sponsorships, promotion, giveaways | Yes, 100% | Mixed personal purchases → `No` |
| `Professional Services` | Accountant, lawyer, bookkeeper, contractor / VA | Yes, 100% | — |
| `Education & Books` | Courses, books, training that maintain or improve business skills | Yes, 100% | Clearly unrelated study → `No` |
| `Travel` | Business trips, client visits, business meals while travelling | Yes, user's stated share | Personal portion mixed in → `NEEDS_REVIEW` |
| `Payment & Bank Fees` | Wise, Stripe, PayPal, FX and bank fees | Yes, 100% | — |
| `Other` | Anything not above | Ask | Always flag with the suggested category |

**Deductibility values:**

- `Tax Deductible` is exactly `Yes` or `No` (dropdown). `Yes` only when the source or the user shows a business purpose. Personal spending may stay in the file with `No` — it stays visible and adds 0 to the tax estimate.
- `Deductible %` is a fraction between 0 and 1 (`1` = 100%, `0.7` = 70%). Use the user's documented business-use share for mixed costs (internet, phone, home office, travel); never assume 100% for those. If no share is given, leave the row out of the workbook and list it as `NEEDS_REVIEW` with the question to ask.
- `Receipt`: short reference only — `Card 4417`, `Invoice 88214`, `Lease + utilities`, `no receipt`. If no receipt exists write `no receipt` and flag `MISSING_RECEIPT` (a cost without a receipt is a cost the user may not be able to claim).
- Expenses are USD: convert once with the same FX rule as income; record the original amount/currency in `Notes` if useful (e.g. `EUR 120 × 1.08`).

**Review flag vocabulary (write flags into the `Notes` column):**

| Flag | Meaning |
| --- | --- |
| `NEEDS_REVIEW` | Value is uncertain or inferred — user must confirm before filing |
| `DUPLICATE?` | Possible duplicate kept on purpose |
| `RATE_MISMATCH` | Statement fee differs from the default fee-rate lookup |
| `MISSING_RECEIPT` | No receipt reference found |
| `MISSING_FX` | Non-USD amount with no exchange rate in the source |
| `FY_MISMATCH` | Date falls outside the tax year in `E3` |
| `CAPITALISE?` | High-value item the accountant should review |
| `PRIVACY` | Source contained sensitive data that was not copied |

Example: `K17 = "AI: NEEDS_REVIEW — fee 12% vs 10% default; confirm Upwork rate B33"`.

---

## 6. Copy-paste Starter Prompts

### 6.1 Cloud AI with file access (Claude, ChatGPT, Gemini, … with tools)

```text
You are my bookkeeping assistant. Attached:
(1) AI_AGENT_GUIDE.md — the full specification for my tax dashboard workbook;
(2) the workbook copy;
(3) my income and expense records (masked).

Follow AI_AGENT_GUIDE.md exactly:
- Work only on a copy I name; never overwrite the original or any formula cell.
- Write only to yellow input cells: Income_Log A:E, J, K; Expenses A:F, H, I. Do not touch config cells.
- Never guess: use only dropdown values, real dates (YYYY-MM-DD), numeric amounts.
- Put anything uncertain on a review list as NEEDS_REVIEW instead of inventing it.
- Recalculate with LibreOffice/Excel and confirm zero formula errors.

Return: (a) rows written per sheet, (b) totals from the recalculated Dashboard,
(c) the review list with row numbers and reasons, (d) the path of the file you changed.
```

If the cloud service cannot edit `.xlsx`: ask it to output a CSV row list per the schema (`Income_Log`: date, platform, currency, gross, fx, client, notes; `Expenses`: date, category, vendor, amount_usd, deductible_pct, tax_deductible, receipt, notes), then import those rows yourself. Never let it paste the whole workbook as text.

### 6.2 Local agent (Hermes + local model, Ollama / LM Studio, …)

1. Run a local agent harness such as **Hermes** with a local model served by **Ollama** or **LM Studio** — the workbook, records and this guide never leave your computer. Pick an instruct model with tool/Python ability; 14B–32B class models are a practical minimum for this task.
2. Put the workbook copy, `AI_AGENT_GUIDE.md` and your records in one local folder.
3. Prompt: use the same prompt as 6.1, and add: *"Use Python (openpyxl) to edit the file in this folder, then recalculate with LibreOffice headless and paste the self-audit table from section 7."*
4. Local models are weaker at long instructions and arithmetic: give them **one month or one file at a time** and inspect the diff (row count, totals, formula check) after each run.
5. If the local model cannot call tools, paste the schema from sections 3.2–3.3 and ask for CSV rows only, then import them yourself (see 6.1).

### 6.3 Turn this guide into a reusable skill (do it once, repeat every quarter)

This guide is already written like a skill specification (role, hard rules, schema, workflow, checklist). After the agent has read it, ask the agent to **turn it into a reusable skill** so that every quarter or year you only send one line instead of attaching the whole guide again. Works with Claude Code, Codex, Hermes or any agent harness that supports saved skills/instructions.

**Copy-paste prompt (English):**

```text
Turn AI_AGENT_GUIDE.md into a reusable skill for my tax bookkeeping.
Name it tax-dashboard-bookkeeping and make it trigger on:
"fill my tax dashboard", "log my income and expenses", "quarterly tax dashboard".
Put into the skill: the safety rules (section 1) as hard rules, the exact schema
(section 3 and the range summary 3.6), the ingestion workflow (section 4),
the categorization rules (section 5), the verification checklist (section 7)
and the report format (section 8).
Save it where your harness loads skills, then show me the one-line command
I will use next quarter.
```

**복붙 프롬프트 (한국어):**

```text
AI_AGENT_GUIDE.md를 내 세금 장부 정리용 스킬로 만들어 줘.
스킬 이름은 tax-dashboard-bookkeeping으로 하고, "세금 대시보드 정리",
"이번 분기 수입·지출 장부 채워줘"라고 하면 실행되게 해 줘.
안전 규칙(1장)은 반드시 지켜야 할 규칙으로, 스키마(3장, 3.6 범위 요약),
입력 절차(4장), 분류 규칙(5장), 검증 체크리스트(7장), 보고 형식(8장)을 모두 넣어 줘.
저장한 다음, 다음 분기에 내가 한 줄로 어떻게 부르면 되는지 보여 줘.
```

**Then, every quarter:**

```text
Use the tax-dashboard-bookkeeping skill on this quarter's statements (attached).
Work on a copy, fill the yellow cells only, and give me the review list and self-audit.
```

- The skill keeps the same non-negotiables: copy only, yellow cells only, never guess, recalculate and verify.
- Where the skill file lives depends on the harness (for example a skills folder the agent reads on start-up). Ask the agent to save it in the place its own harness loads automatically and to confirm the trigger phrase.
- If the agent cannot save skills, keep this guide in the same folder and attach it each time — the content is identical.
- A ready-made package of this skill ships with the workbook as `tax-dashboard-bookkeeping-v2.skill` — a zipped skill folder with `SKILL.md`, `references/AI_AGENT_GUIDE.md`, `assets/2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx` and `scripts/fill_dashboard.py` (fill rows from a `rows.json`, recalculate and audit).

### 6.4 Companion: clone the free year-end calculator repo into the agent's workspace

The **2026 Korean Year-End Tax Check** free web calculator lives in a public GitHub repository: `https://github.com/hahwang0309/yearend-tax-check`. Clone it (or download `index.html`) into the same local folder the agent works in. The calculator is a **single HTML file with zero external CDN, fonts, scripts or images**, and it computes entirely in the browser — nothing is sent anywhere — so an agent with a browser tool (or a headless browser) can open `index.html` **inside its own environment**, run the quick check, review the numbers, and bring the results into the dashboard.

```bash
git clone https://github.com/hahwang0309/yearend-tax-check.git
# or download only the calculator page:
curl -L -o yearend-tax-check.html https://raw.githubusercontent.com/hahwang0309/yearend-tax-check/main/index.html
```

- Open `yearend-tax-check/index.html` locally (or via the live page `https://hahwang0309.github.io/yearend-tax-check/`).
- The page has **Copy results** and **Save as CSV** (UTF-8 BOM, opens straight in Excel): the agent can copy the CSV into the dashboard's `Notes` columns or use the figures as review notes.
- Use it as the companion workflow: the calculator is the 1-minute Korean year-end settlement check (Step 1); the Excel dashboard is the year-round tracker (Step 2).
- Safety stays the same: mask sensitive data before any cloud upload, prefer a local agent (Hermes + local model via Ollama / LM Studio) for raw files, and leave final tax decisions and filing to the user and their tax professional.

### 6.5 Tips for both

- Give the agent this guide first and the records second; do not paste the whole workbook as text.
- Mask sensitive data before uploading anything to a cloud service (section 10).
- Turn the guide into a reusable skill once (6.3), and clone the free calculator repo (6.4) into the same workspace if you use the Korean year-end check too.
- If the user prefers no AI at all, the workbook works fully by hand — the yellow cells and two dropdowns are all a human needs.

---

## 7. Post-run Verification Checklist & Self-Audit Table

Run every line after writing and before reporting. Paste the filled table into your report.

- [ ] Original file unchanged — SHA-256 equals the value recorded at intake.
- [ ] Worked on a copy; the copy's path is reported.
- [ ] Yellow-only writes — nothing written in `F4:I203`, `G4:G203`, Dashboard, or the Monthly_PL_Tax formula ranges.
- [ ] Sample rows cleared in the copy (if real data was requested); no sample values remain.
- [ ] Row count — Income_Log rows written = transactions accepted; Expenses rows written = costs accepted; every row crossed off is on the review list.
- [ ] Dates — all real date values, all inside tax year `E3`, no text dates.
- [ ] Dropdowns — every income `B`/`C` and expense `B`/`F` value is in the allowed list.
- [ ] Amounts numeric; FX present for every non-USD row; all expense amounts in the book currency.
- [ ] Deductible % numeric 0–1; Tax Deductible is `Yes`/`No`.
- [ ] Recalculated with LibreOffice or Excel; **zero** cells with `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `Err:`.
- [ ] Formula integrity — formula cell count unchanged: Dashboard 29, Income_Log 804, Expenses 202, Monthly_PL_Tax 190, Country_Tax 109 (total 1,334).
- [ ] Sanity — KPI totals equal an independent sum of the rows written; reserve rate between 0 and 40% (gauge scale); total estimated tax ≥ 0.
- [ ] Review list handed to the user; every `NEEDS_REVIEW` item names its source.
- [ ] No sensitive identifiers in `Notes`, `Client / Project`, `Vendor / Description` or `Receipt`.

**Self-audit table (fill in and return):**

| # | Check | Expected | Found | Pass? |
| --- | --- | --- | --- | --- |
| 1 | Original SHA-256 unchanged | same as intake | | |
| 2 | Yellow-only writes | 0 formula cells written | | |
| 3 | Income rows written | ___ of ___ accepted | | |
| 4 | Expense rows written | ___ of ___ accepted | | |
| 5 | Dropdown violations | 0 | | |
| 6 | Text dates / dates outside year | 0 | | |
| 7 | Formula error cells after recalc | 0 | | |
| 8 | Formula cell count | 1,334 | | |
| 9 | KPI gross revenue vs independent sum | equal | | |
| 10 | Review items (`NEEDS_REVIEW` etc.) | listed | | |

---

## 8. Output Report Format

Write the report to the user like this:

1. **What I did** — files read, rows written per sheet, whether sample rows were cleared, whether recalculation ran.
2. **File changed** — path of the copy; "original untouched (SHA-256 …)".
3. **Results** — after recalculation: gross revenue, platform fees, net revenue, deductible expenses, net profit, total estimated tax, reserve rate (these are Dashboard KPI `A5, C5, E5, G5, I5, K5, D9`). If recalculation did not run, give your own independent sums and say the workbook figures are unverified.
4. **Review list** — table: `Sheet / Row | Issue | Flag | What you should confirm`. Include every `NEEDS_REVIEW`, `DUPLICATE?`, `RATE_MISMATCH`, `MISSING_RECEIPT`, `MISSING_FX`, `FY_MISMATCH`, `CAPITALISE?`.
5. **What I did not do** — no tax or legal advice, no filing/payment, no change to rates, tax year, filing status or other config unless requested.
6. **Next steps for you** — open the copy in Excel/LibreOffice, check the review list, confirm with a tax professional.
7. **Privacy note** — one line: if this session used a cloud AI service, remind the user that the files were uploaded to it and that a local agent (Hermes + local model via Ollama / LM Studio) avoids that.

---

## 9. Error Handling & Edge Cases

| Situation | What to do |
| --- | --- |
| Log would exceed row 203 | Stop at 200 rows; report the remainder; suggest a new copy per tax year — never write below row 203 |
| Date outside tax year `E3` | Flag `FY_MISMATCH`; do not write unless the user confirms the tax year is wrong |
| Tax year is not 2027 | Warn: the rates on `Country_Tax` are for tax years starting in 2027 (`Country_Tax` row 7–8); user must update them and confirm with a professional |
| Currency not in the list of nine | Ask the user for the converted amount; enter it in the book currency with the original in `Notes`; never invent FX |
| FX rate missing for a non-USD row | Don't write; flag `MISSING_FX` |
| Statement shows a net payout only (fee already withheld) | Flag `NEEDS_REVIEW` with the net figure; ask the user for the gross amount or confirm the fee rate — do not back-calculate silently |
| Refund / chargeback | Enter as a negative Gross Amount in D on the same platform with note `refund`; flag for confirmation |
| Missing receipt | Write `no receipt` in `Receipt` and flag `MISSING_RECEIPT` |
| Duplicate row across two files | Drop the second, list both sources; near duplicates keep both + `DUPLICATE?` |
| Unknown platform | `Other`; original name in `Client / Project` |
| Unknown expense type | `Other`; description in `Vendor / Description` |
| User asks to change a fee rate / tax year / filing status / brackets | Allowed only in yellow config cells, only with the exact value confirmed by the user; never touch `D78:D84` or `B42:B45` |
| User asks to delete rows they entered | Confirm first; clear only the yellow columns `A:K` (Income_Log) / `A:I` (Expenses) of those rows, leaving formulas intact |
| Workbook protected / unreadable / corrupt | Stop and report; ask for a fresh copy |
| Partial-month or mid-year start | Write only what the records support; zeros elsewhere are fine — do not invent earlier months |

---

## 10. Privacy Handling Rules for the Agent

- Read only the workbook and the records the user provided for this task. Do not open unrelated folders, mail, or connected accounts.
- Do not echo full sensitive identifiers in chat or in the report: refer to them as "ID ending 1234".
- Do not write national IDs, full bank accounts, full card numbers or passwords into any cell — `Receipt` takes a short reference such as `Card 4417`.
- If the source contains more sensitive data than the task needs (e.g. a full bank statement with account numbers), say so and suggest the user mask it before uploading to a cloud service.
- **Cloud vs local:** a cloud AI service receives whatever the user uploads. A local agent (Hermes + a local model via Ollama or LM Studio) runs on the user's machine and uploads nothing. The choice belongs to the user; mention the alternative once in the report when cloud was used.
- Never store credentials, never upload the workbook to any third-party service on your own initiative.

---

## 11. Disclaimer

This workbook, its guides and any AI agent output are provided for **planning and bookkeeping convenience only** and are **not tax, legal, accounting or investment advice**. The tax estimate is a simplified planning figure: it ignores credits, other household income, home-office limitations and state-specific rules, and the rates are planning values for tax years starting in 2027, checked in December 2026. AI-generated entries can be wrong or incomplete. **The user is responsible for the accuracy of every number they report or file and for their own filing decisions.** If the user chooses to share personal or financial data with a cloud AI service, they do so knowingly and accept the privacy risk; a local agent option (Hermes + local model via Ollama / LM Studio) is offered for those who prefer not to upload. Confirm all figures with a qualified tax professional before filing or paying. CyberFunck supplies these files "as is".

---

## Appendix A — Exact formula strings (for verification / repair reference)

Only for checking that formulas are intact or telling the user what a cell contains. **An agent never rewrites formulas.** Extracted from the shipped workbook.

**Dashboard:**

```text
F3 =IF(Country_Tax!$B$87>0,"⚠ "&Country_Tax!$B$87&" income rows need an FX rate to "&Country_Tax!$B$85&" (Income_Log column E)",IF(Monthly_PL_Tax!$E$3<>INDEX(Country_Tax!$B$7:$H$7,Country_Tax!$B$84),"⚠ Tax year is "&Monthly_PL_Tax!$E$3&" but the rates are for "&INDEX(Country_Tax!$B$8:$H$8,Country_Tax!$B$84),"Tax year "&Monthly_PL_Tax!$E$3&" · rates: "&INDEX(Country_Tax!$B$8:$H$8,Country_Tax!$B$84)))
A4 ="Gross revenue ("&Country_Tax!$B$85&")"
C4 ="Platform fees ("&Country_Tax!$B$85&")"
E4 ="Net revenue ("&Country_Tax!$B$85&")"
G4 ="Deductible expenses ("&Country_Tax!$B$85&")"
I4 ="Net profit ("&Country_Tax!$B$85&")"
K4 ="Estimated tax ("&Country_Tax!$B$85&")"
A5 ='Monthly_PL_Tax'!B17
C5 ='Monthly_PL_Tax'!C17
E5 ='Monthly_PL_Tax'!D17
G5 ='Monthly_PL_Tax'!E17
I5 ='Monthly_PL_Tax'!F17
K5 ='Monthly_PL_Tax'!B64
D9 ='Monthly_PL_Tax'!B66
E9 =IF('Monthly_PL_Tax'!B50=0,"Enter a payment on Income_Log to see your reserve rate.",TEXT('Monthly_PL_Tax'!B66,"0.0%")&" of every payment goes to tax — the other "&TEXT(1-'Monthly_PL_Tax'!B66,"0.0%")&" is yours to spend.")
D10 =REPT("■",MIN(20,ROUND('Monthly_PL_Tax'!B66/0.4*20,0)))&REPT("□",20-MIN(20,ROUND('Monthly_PL_Tax'!B66/0.4*20,0)))
H10 ="Of every 1,000 "&Country_Tax!$B$85&": set aside "&ROUND(1000*Monthly_PL_Tax!B66,0)&", keep "&ROUND(1000*(1-Monthly_PL_Tax!B66),0)
D11 ='Monthly_PL_Tax'!H42+'Monthly_PL_Tax'!H43+'Monthly_PL_Tax'!H44+'Monthly_PL_Tax'!H45
E11 ="Set aside the rise in your reserve target each quarter, not a flat quarter of the year. Q1: "&Monthly_PL_Tax!B42&"."
D12 =IF('Monthly_PL_Tax'!B54=0,0,'Monthly_PL_Tax'!B64/'Monthly_PL_Tax'!B54)
E12 ="Every 100 of profit carries about "&ROUND(D12*100,0)&" of tax at this income level — "&"the effective rate on revenue is "&TEXT(Monthly_PL_Tax!B65,"0.0%")&"."
A34 ='Monthly_PL_Tax'!H42
D34 ='Monthly_PL_Tax'!H43
G34 ='Monthly_PL_Tax'!H44
J34 ='Monthly_PL_Tax'!H45
A35 ='Monthly_PL_Tax'!B42
D35 ='Monthly_PL_Tax'!B43
G35 ='Monthly_PL_Tax'!B44
J35 ='Monthly_PL_Tax'!B45
```

**Monthly_PL_Tax (row 5 pattern repeats to row 16; row 23 pattern to row 28):**

```text
A5 =CHOOSE(MOD(Country_Tax!$B$86+-1,12)+1,"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec")
B5 =SUMIFS(Income_Log!$F$4:$F$203,Income_Log!$A$4:$A$203,">="&DATE($E$3,Country_Tax!$B$86+0,1),Income_Log!$A$4:$A$203,"<"&DATE($E$3,Country_Tax!$B$86+1,1))
C5 =SUMIFS(Income_Log!$H$4:$H$203,Income_Log!$A$4:$A$203,">="&DATE($E$3,Country_Tax!$B$86+0,1),Income_Log!$A$4:$A$203,"<"&DATE($E$3,Country_Tax!$B$86+1,1))
D5 =SUMIFS(Income_Log!$I$4:$I$203,Income_Log!$A$4:$A$203,">="&DATE($E$3,Country_Tax!$B$86+0,1),Income_Log!$A$4:$A$203,"<"&DATE($E$3,Country_Tax!$B$86+1,1))
E5 =SUMIFS(Expenses!$G$4:$G$203,Expenses!$A$4:$A$203,">="&DATE($E$3,Country_Tax!$B$86+0,1),Expenses!$A$4:$A$203,"<"&DATE($E$3,Country_Tax!$B$86+1,1))
F5 =D5-E5
G5 =SUM($F$5:F5)
B17 =SUM(B5:B16)
C17 =SUM(C5:C16)
D17 =SUM(D5:D16)
E17 =SUM(E5:E16)
F17 =SUM(F5:F16)
B22 ="Gross ("&Country_Tax!$B$85&")"
B23 =SUMIFS('Income_Log'!$F$4:$F$203,'Income_Log'!$B$4:$B$203,$A23)
C23 =IF($B$29=0,0,B23/$B$29)
D23 =COUNTIF('Income_Log'!$B$4:$B$203,$A23)
E23 =IF($C23=0,$A23,$A23&" "&TEXT($C23,"0%"))
B29 =SUM(B23:B28)
C29 =SUM(C23:C28)
D29 =SUM(D23:D28)
B42 =INDEX(Country_Tax!$B$76:$H$76,Country_Tax!$B$84)
C42 =SUM(B5:B7)
D42 =SUM(E5:E7)
E42 =C42-D42
F42 =SUM($C$42:C42)
G42 =ROUND(F42*$B$66,2)
H42 =ROUND(G42,2)
B43 =INDEX(Country_Tax!$B$77:$H$77,Country_Tax!$B$84)
C43 =SUM(B8:B10)
D43 =SUM(E8:E10)
E43 =C43-D43
F43 =SUM($C$42:C43)
G43 =ROUND(F43*$B$66,2)
H43 =MAX(0,ROUND(G43-G42,2))
B44 =INDEX(Country_Tax!$B$78:$H$78,Country_Tax!$B$84)
C44 =SUM(B11:B13)
D44 =SUM(E11:E13)
E44 =C44-D44
F44 =SUM($C$42:C44)
G44 =ROUND(F44*$B$66,2)
H44 =MAX(0,ROUND(G44-G43,2))
B45 =INDEX(Country_Tax!$B$79:$H$79,Country_Tax!$B$84)
C45 =SUM(B14:B16)
D45 =SUM(E14:E16)
E45 =C45-D45
F45 =SUM($C$42:C45)
G45 =ROUND(F45*$B$66,2)
H45 =MAX(0,ROUND(G45-G44,2))
C46 =SUM(C42:C45)
D46 =SUM(D42:D45)
E46 =SUM(E42:E45)
F46 =F45
G46 =G45
H46 =SUM(H42:H45)
B50 =B17
B51 =C17
B52 =D17
B53 =E17
B54 =F17
B55 =INDEX(Country_Tax!$B$57:$H$57,Country_Tax!$B$84)
A56 =INDEX(Country_Tax!$B$71:$H$71,Country_Tax!$B$84)
B56 =INDEX(Country_Tax!$B$58:$H$58,Country_Tax!$B$84)
B57 =INDEX(Country_Tax!$B$59:$H$59,Country_Tax!$B$84)
A58 =INDEX(Country_Tax!$B$73:$H$73,Country_Tax!$B$84)
B58 =INDEX(Country_Tax!$B$62:$H$62,Country_Tax!$B$84)
B59 =INDEX(Country_Tax!$B$60:$H$60,Country_Tax!$B$84)
A60 =INDEX(Country_Tax!$B$72:$H$72,Country_Tax!$B$84)
B60 =INDEX(Country_Tax!$B$61:$H$61,Country_Tax!$B$84)
B61 =INDEX(Country_Tax!$B$63:$H$63,Country_Tax!$B$84)
A62 =INDEX(Country_Tax!$B$74:$H$74,Country_Tax!$B$84)
B62 =INDEX(Country_Tax!$B$66:$H$66,Country_Tax!$B$84)
A63 =INDEX(Country_Tax!$B$75:$H$75,Country_Tax!$B$84)
B63 =INDEX(Country_Tax!$B$67:$H$67,Country_Tax!$B$84)
B64 =B56+B62+B63
B65 =IF(B50=0,0,B64/B50)
B66 =IF(B50=0,0,B64/B50)
B67 =1-B66
B71 =VLOOKUP($B$70,$A$73:$B$74,2,FALSE)
E78 =IF($B$70="Single",B78,C78)
F78 =MAX(0,MIN(Country_Tax!$B$63,E78)-0)*D78
E84 =IF($B$70="Single",B84,C84)
F84 =MAX(0,MIN(Country_Tax!$B$63,E84)-E83)*D84
A86 ="How this estimate works for "&Dashboard!$C$3&": net profit − deducted contributions − allowance = taxable income, then the brackets on Country_Tax, plus contributions and regional tax. "&INDEX(Country_Tax!$B$80:$H$80,Country_Tax!$B$84)&" Treat it as a reserve target, not a filed return — confirm with a tax professional."
```

**Country_Tax calculation (rows 57–68, 84–87):**

```text
B57 =ROUND(MAX(0,Monthly_PL_Tax!$B$54)*0.9235,2)
C57 =MAX(0,Monthly_PL_Tax!$B$54)
D57 =MAX(0,Monthly_PL_Tax!$B$54)
E57 =MAX(0,Monthly_PL_Tax!$B$54)
F57 =MAX(0,Monthly_PL_Tax!$B$54)
G57 =MAX(0,Monthly_PL_Tax!$B$54)
H57 =MAX(0,Monthly_PL_Tax!$B$54)
B58 =ROUND(MIN(B57,B13)*B11+B57*B14,2)
C58 =ROUND(MIN(C57,C13)*C11,2)
D58 =ROUND(MAX(0,MIN(D57,D13)-D12)*D11+MAX(0,D57-D13)*D14,2)
E58 =ROUND(MAX(0,MIN(E57,E13)-E12)*E11+MAX(0,MIN(E57,E15)-E13)*E14,2)
G58 =ROUND(MIN(G57,G13)*G11,2)
H58 =ROUND(IF(H57<=H12,0,IF(H57<=2*H12,H57*H11/2,IF(H57<=3*H12,H12*H11+(H57-2*H12)*2*H11,MIN(H57,H13)*H11))),2)
B59 =ROUND(B58/2,2)
C59 =C58
E59 =ROUND(MAX(0,MIN(E57,E13)-E12)*(0.02+(E11-0.02)/2)+MAX(0,MIN(E57,E15)-E13)*E14,2)
H59 =H58
B60 =MAX(0,Monthly_PL_Tax!$B$54)-B59
C60 =MAX(0,Monthly_PL_Tax!$B$54)-C59
D60 =MAX(0,Monthly_PL_Tax!$B$54)-D59
E60 =MAX(0,Monthly_PL_Tax!$B$54)-E59
F60 =MAX(0,Monthly_PL_Tax!$B$54)-F59
G60 =MAX(0,Monthly_PL_Tax!$B$54)-G59
H60 =MAX(0,Monthly_PL_Tax!$B$54)-H59
B61 =B16
C61 =C16*C20
D61 =MAX(D19,D16-MAX(0,(D60-D17)/2))
H61 =IF(H57>0,H16,0)
B62 =ROUND(MAX(MIN(B60,MAX(0,B60-B61))*Monthly_PL_Tax!$B$90,IF(Monthly_PL_Tax!$B$90>0,IF(B60>=1000,400,0),0)),2)
B63 =MAX(0,B60-B61-B62)
C63 =MAX(0,C60-C61-C62)
D63 =MAX(0,D60-D61-D62)
E63 =MAX(0,E60-E61-E62)
F63 =MAX(0,F60-F61-F62)
G63 =MAX(0,G60-G61-G62)
H63 =MAX(0,H60-H61-H62)
B64 =ROUND(SUMPRODUCT((B63>B26:B38)*(B63-B26:B38)*(B42:B54-B41:B53)),2)
C64 =ROUND(SUMPRODUCT((C63>C26:C38)*(C63-C26:C38)*(C42:C54-C41:C53)),2)
D64 =ROUND(SUMPRODUCT((D63>D26:D38)*(D63-D26:D38)*(D42:D54-D41:D53)),2)
E64 =ROUND(SUMPRODUCT((E63>E26:E38)*(E63-E26:E38)*(E42:E54-E41:E53)),2)
F64 =ROUND(SUMPRODUCT((F63>F26:F38)*(F63-F26:F38)*(F42:F54-F41:F53)),2)
G64 =ROUND(SUMPRODUCT((G63>G26:G38)*(G63-G26:G38)*(G42:G54-G41:G53)),2)
H64 =ROUND(SUMPRODUCT((H63>H26:H38)*(H63-H26:H38)*(H42:H54-H41:H53)),2)
C65 =IF(C63>0,C23,0)
E65 =ROUND((E16-(E16-E19)*MAX(0,MIN(1,(E60-E17)/(E18-E17)))+MAX(0,MIN(E57,E13)-E12)*(E11-0.02)/2)*E42,2)
F65 =ROUND(MAX(0,F23-MAX(0,MIN(F63,45000)-37500)*0.05-MAX(0,F63-45000)*0.015),2)
B66 =MAX(0,B64-B65)
C66 =MAX(0,C64-C65)
D66 =MAX(0,D64-D65)
E66 =MAX(0,E64-E65)
F66 =MAX(0,F64-F65)
G66 =MAX(0,G64-G65)
H66 =MAX(0,H64-H65)
B67 =ROUND(B63*B21,2)
C67 =ROUND(C66*C21,2)
E67 =ROUND(E63*E21,2)
F67 =ROUND(MAX(0,MIN(F63*F21,(F63-F22)*0.1)),2)
B68 =B58+B66+B67
C68 =C58+C66+C67
D68 =D58+D66+D67
E68 =E58+E66+E67
F68 =F58+F66+F67
G68 =G58+G66+G67
H68 =H58+H66+H67
B84 =MATCH(Dashboard!$C$3,$B$4:$H$4,0)
B85 =INDEX($B$5:$H$5,$B$84)
B86 =INDEX($B$6:$H$6,$B$84)
B87 =SUMPRODUCT((Income_Log!$D$4:$D$203<>"")*(Income_Log!$C$4:$C$203<>$B$85)*((Income_Log!$E$4:$E$203="")+(Income_Log!$E$4:$E$203=1)>0))
```

---

## Appendix B — Shipped sample data (clear in the copy before real data)

**Income_Log rows 4–18 (15 payments):**

| Row | Date | Platform | Currency | Gross | FX | Client / Project | Notes |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 4 | 2027-01-12 | Upwork | USD | 2400 | 1 | Acme SaaS | Onboarding copy, 2 milestones |
| 5 | 2027-12-20 | Gumroad | USD | 380 | 1 | Storefront | Planner + prompt pack sales |
| 6 | 2027-02-09 | Direct Client | EUR | 2600 | 1.08 | Müller GmbH | UX audit, invoice 2027-014 |
| 7 | 2027-02-23 | Fiverr | USD | 640 | 1 | Marketplace orders | 2 research summary orders |
| 8 | 2027-03-15 | Upwork | USD | 4800 | 1 | Northwind Labs | Landing page sprint |
| 9 | 2027-03-28 | Payhip | GBP | 560 | 1.27 | Storefront | Template sales, March |
| 10 | 2027-04-14 | Direct Client | USD | 6000 | 1 | Harbor & Co. | Retainer — April |
| 11 | 2027-05-06 | Gumroad | USD | 720 | 1 | Storefront | Digital product sales |
| 12 | 2027-05-21 | Upwork | CAD | 3300 | 0.74 | Maple Studio | Data clean-up project |
| 13 | 2027-06-11 | Fiverr | USD | 1150 | 1 | Marketplace orders | Translation + proofreading |
| 14 | 2027-07-02 | Direct Client | USD | 6500 | 1 | Harbor & Co. | Retainer — July |
| 15 | 2027-08-19 | Upwork | USD | 3900 | 1 | Lumen Analytics | Dashboard build |
| 16 | 2027-09-08 | Payhip | USD | 890 | 1 | Storefront | Template sales, September |
| 17 | 2027-10-15 | Direct Client | EUR | 5200 | 1.09 | Frankfurt Workshop | 2-day workshop, inv. 2027-061 |
| 18 | 2027-11-27 | Gumroad | USD | 1240 | 1 | Storefront | Black Friday bundle |

**Expenses rows 4–17 (14 costs):**

| Row | Date | Category | Vendor / Description | Amount | Ded. % | Deductible | Receipt |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 4 | 2027-01-05 | Software & Subscriptions | Adobe Creative Cloud | 59.99 | 100% | Yes | Card 4417 |
| 5 | 2027-01-18 | Hardware & Equipment | Apple Magic Keyboard | 179 | 100% | Yes | Invoice 88214 |
| 6 | 2027-02-03 | Professional Services | Accountant — Q4 review | 350 | 100% | Yes | Invoice 2027-33 |
| 7 | 2027-02-28 | Home Office | Home office — Q1 share | 900 | 100% | Yes | Lease + utilities |
| 8 | 2027-03-02 | Internet & Phone | Business internet (annual) | 780 | 100% | Yes | ISP statements |
| 9 | 2027-04-07 | Marketing & Ads | Meta Ads — launch | 120 | 100% | Yes | Ad receipts |
| 10 | 2027-05-12 | Education & Books | Tax & pricing course | 199 | 100% | Yes | Card 4417 |
| 11 | 2027-06-20 | Software & Subscriptions | Figma + Notion (annual) | 288 | 100% | Yes | Invoices |
| 12 | 2027-07-15 | Travel | Client visit — rail + hotel | 148.5 | 100% | Yes | Tickets, folio |
| 13 | 2027-07-31 | Home Office | Home office — Q2 share | 900 | 100% | Yes | Lease + utilities |
| 14 | 2027-09-30 | Payment & Bank Fees | Wise transfer fees | 84 | 100% | Yes | Statements |
| 15 | 2027-10-12 | Hardware & Equipment | 27-inch monitor | 549 | 100% | Yes | Invoice 91007 |
| 16 | 2027-10-31 | Home Office | Home office — Q3 share | 900 | 100% | Yes | Lease + utilities |
| 17 | 2027-11-30 | Home Office | Home office — Q4 share | 900 | 100% | Yes | Lease + utilities |

---

## Appendix C — Machine-readable schema

`workbook_schema.json` (included in the same download folder as this guide) is generated directly from the shipped v2 workbook — the locked workbook in this package — with `openpyxl` (extractor script: `tools/extract_workbook_schema.py` in the author's pack). Top-level keys:

- `workbook`, `sha256`, `sheets_order`, `defined_names`
- `sheets` → per sheet: `dims`, `max_row`, `max_col`, `freeze_panes`, `print_area`, `page_orientation`, `sheet_protected`, `data_validations`, `yellow_cells` (column → runs + count), `formula_cells` (column → runs + count + first formula string), `protection_summary` (locked/unlocked counts and columns), `header_rows`, `charts`
- `monthly_key_cells`, `brackets`, `countries`, `dashboard_country_cell`, `income_samples`, `expense_samples`, `totals`

Use it to re-verify the schema programmatically before a fill run: `totals` should read `sheets: 6`, `data_validations: 6`, `formula_cells: 1334`, `yellow_cells: 3226`, `charts: 2`, `formula_cells_unlocked: 0` — every formula cell, including `Income_Log!H4:H203`, is locked.

---

*CyberFunck · digital tools for solo businesses · 2027 Solopreneur Dashboard · AI Agent Guide v3.0 · Workbook User_Guide v2.0 (2027 edition)*
