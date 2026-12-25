# 2027 Budget & Subscription Tracker — open-core skill files

This folder holds the **agent side** of the 2027 Personal Budget & Subscription Tracker, published open
(no workbook inside — the `.xlsx` is the paid product):

| File | What it is |
|---|---|
| `SKILL.md` | interview-mode skill (EN · KR editions): asks a short setup batch, then fills the user's own workbook |
| `workbook_schema.json` | machine-readable map of both editions — sheets, cells, picklists, bilingual labels, sample totals |
| `scripts/fill_budget.py` | fills a **copy** of the workbook from `data.json`, writes only unlocked (yellow) cells, audits (formula cells untouched, protection intact) and prints a JSON report |

The buyer pack (Gumroad / Payhip / Ko-fi / 크몽) ships the same files plus the workbook, the full
`AI_AGENT_GUIDE_*.md`, the 2-page quickstart PDF and an installable `budget-subscription-tracker-*.skill` that
already contains the workbook under `assets/`.

Quick check without a purchase:

```bash
python3 scripts/fill_budget.py --help
```
