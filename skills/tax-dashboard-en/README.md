# 2027 Solopreneur Profit, Expense & Tax Dashboard (v2) — open-core skill files (English edition)

**🌐 Edition:** **English** | [한국어 edition](../tax-dashboard-kr/README.md)

This folder holds the **agent side** of the 2027 Solopreneur Profit, Expense & Tax Dashboard v2 (English workbook: `2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx`), published open (no workbook inside — the `.xlsx` is the paid product).

It works **fully by hand** (yellow cells + dropdowns only), and the same workbook is compatible with personal AI agents such as **Claude, ChatGPT, Muse (뮤즈), Pickle (피클)**, or a local **Hermes + Ollama / LM Studio** setup (independent tools — no affiliation or endorsement implied).

| File | What it is |
|---|---|
| `SKILL.md` | interactive interview-mode skill (6 steps, one short batch at a time): confirm the workbook → country · tax year · book currency · sample rows → privacy masking check → income statements → expense receipts → ambiguous items only → fill, recalculate, verify, report |
| `AI_AGENT_GUIDE.md` | full spec: exact sheet/column/cell ranges, dropdown values, formula-protection rules, ingestion workflow, verification checklist, report format, error handling, privacy, disclaimer |
| `workbook_schema.json` | machine-readable schema of the shipped v2 workbook (sheets, columns, ranges, countries, currencies) |
| `scripts/fill_dashboard.py` | safe writer: `rows.json` → filled copy + LibreOffice recalculation + audit (original SHA-256 unchanged · 1,334 formulas preserved · 0 formula errors · independent KPI cross-check) |

## ⚡ Fastest Start — 1 workbook + 1 GitHub link + 1 prompt

1. **Attach your purchased workbook** — `2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx` — to your AI agent chat.
2. **Paste this one line** (public skill: https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-en):

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-en (SKILL.md) and use it with my attached Excel workbook: ask me the setup questions one short batch at a time, then fill in my income and expenses. Work only on a copy, never overwrite my original, keep all 1,334 formulas intact, recalculate, verify 0 errors, and give me the KPI summary, quarterly tax due dates and review checklist.
```

3. **Then answer in short batches** — the agent confirms the workbook and makes a working copy (`..._2027_mycopy.xlsx`, original untouched), asks country · tax year · book currency · sample rows, checks privacy masking, then takes income statements and expense receipts one batch at a time, asks only about ambiguous items, fills **only the yellow cells**, keeps all **1,334 locked formulas**, recalculates, verifies **0 errors**, and returns a KPI summary + quarterly tax due dates + open review checklist.

## 🔓 Open-core — the paid workbook is not in this repository

- The paid `.xlsx` workbook (`2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx` — 6 sheets: `Dashboard`, `Income_Log`, `Expenses`, `Monthly_PL_Tax`, `Country_Tax`, `User_Guide`; 3,226 yellow input cells · 1,334 locked formulas · 6 dropdowns · 2 charts · 200-row logs, rows 4–203 · 7 countries · 9 currencies) ships with your marketplace purchase. It is **not** stored in this public GitHub folder.
- Pass the path of the `.xlsx` you own with `--workbook <path>` (or a previous copy to continue). The script never edits the original — `--out` must be a new file name (it refuses `src == out` and any existing `--out`), and it records the original's SHA-256 and re-checks it at the end.
- Only **yellow input cells** are written: `Income_Log` rows 4–203 `A:E`, `J`, `K` · `Expenses` rows 4–203 `A:F`, `H`, `I` · `Dashboard!C3` (country) · the 27 yellow config cells on `Monthly_PL_Tax` (only with an exact value the user confirmed). All 1,334 formulas stay locked and sheet protection stays on — never write a formula, never unprotect a sheet.
- The shipped workbook opens with 15 sample income rows (`Income_Log` 4–18) and 14 sample expense rows (`Expenses` 4–17). The script clears them (values only) only if they are still intact and the user chose to clear.
- Recalculation runs through LibreOffice when `soffice` is on PATH. Without it the audit marks recalculation `FAIL` — tell the user the totals are not verified and do not present the file as done.
- Korean workbook (`v2_KR`) → use the Korean skill: [`../tax-dashboard-kr/`](../tax-dashboard-kr/).

## 🧰 Run the script directly

Requires `python3` + `openpyxl` (`pip install openpyxl`); LibreOffice is optional but recommended (recalculation).

```bash
# quick check without a purchase
python3 scripts/fill_dashboard.py --help

# first run: original in, working copy out
python3 scripts/fill_dashboard.py rows.json \
  --workbook "/path/to/2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx" \
  --out "/path/to/2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2_2027_mycopy.xlsx"

# continue: previous copy in, a fresh date-stamped copy out
python3 scripts/fill_dashboard.py rows.json \
  --workbook "/path/to/2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2_2027_mycopy.xlsx" \
  --out "/path/to/2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2_mycopy_2027-04-15.xlsx"
```

Minimal `rows.json`:

```json
{"country": "US", "tax_year": 2027,
 "income": [{"date": "2027-01-12", "platform": "Upwork", "currency": "USD", "gross": 2400, "fx": 1,
             "client": "Acme", "notes": "", "source": "upwork.csv:2"}],
 "expenses": [{"date": "2027-01-05", "category": "Software & Subscriptions", "vendor": "Adobe", "amount": 59.99,
               "deductible_pct": 1, "deductible": "Yes", "receipt": "Card 4417", "notes": "", "source": "card.csv:2"}]}
```

- `country`: `US`/`KR`/`UK`/`CA`/`AU`/`NZ`/`SG` or the exact dropdown name · `tax_year`: the year the tax year starts · `fx`: book currency per 1 foreign unit · `deductible_pct`: 0–1 · `deductible`: `"Yes"` / `"No"` · `hold` + `question` to park an uncertain row on the review list.
- Full schema, categorization rules, flags and the report format: `SKILL.md` and `AI_AGENT_GUIDE.md`.

## 🔗 Links

- **2027 Tax & Expense Dashboard Excel — v2** (6 sheets · 7 countries · 9 currencies + AI-Agent Ready pack) — **Launch Price $10** (regular $19): [Gumroad](https://ghkdgk.gumroad.com/l/solopreneur-tax-dashboard) · [Payhip](https://payhip.com/b/YlCsZ) · [Ko-fi](https://ko-fi.com/s/cd97964ace)
- Free browser calculator (2026 Korean year-end tax check): https://hahwang0309.github.io/yearend-tax-check/
- Repository root: [README.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.md) · [README.ko.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.ko.md)
- Korean edition of this skill: [`../tax-dashboard-kr/`](../tax-dashboard-kr/)

> Planning tool, not tax or legal advice — confirm with a qualified tax professional before filing.
