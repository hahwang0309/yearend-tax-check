# 2027 All-in-One Travel Trip Planner — open-core skill files (English edition)

**🌐 Edition:** **English** | [한국어 edition](../travel-trip-planner-kr/README.md)

This folder holds the **agent side** of the 2027 All-in-One Travel Trip Planner (English workbook: `2027_All_in_One_Travel_Trip_Planner_EN.xlsx`), published open (no workbook inside — the `.xlsx` is the paid product).

It works **fully by hand** (yellow cells + dropdowns only), and the same workbook is compatible with personal AI agents such as **Claude, ChatGPT, Muse (뮤즈), Pickle (피클)**, or a local **Hermes + Ollama / LM Studio** setup (independent tools — no affiliation or endorsement implied).

| File | What it is |
|---|---|
| `SKILL.md` | fill-from-confirmations skill: reads flight, hotel and rental-car confirmations (emails, PDFs, screenshots, pasted text) → `trip.json` → fills a new copy of the planner (`Trip_Overview`, `Itinerary`, `Budget_Split`, `Packing_Checklist`) and reports the Dashboard numbers |
| `references/AI_AGENT_GUIDE_EN.md` | full spec: every cell, column, dropdown and rule, with a worked currency example |
| `scripts/fill_trip.py` | writes `trip.json` into a new copy, audits it (formula cells untouched, protection intact) and recalculates (needs `openpyxl`) |

## ⚡ Fastest Start — 1 workbook + 1 GitHub link + 1 prompt

1. **Attach your purchased workbook** — `2027_All_in_One_Travel_Trip_Planner_EN.xlsx` — plus your flight / hotel / rental-car confirmations (email text, PDF or screenshots) to your AI agent chat.
2. **Paste this one line** (public skill: https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/travel-trip-planner-en):

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/travel-trip-planner-en (SKILL.md) and use it with my attached trip planner workbook. Here are my flight, hotel and rental-car confirmation emails: fill a new copy (Trip_Overview, Itinerary, Budget_Split, Packing_Checklist) — yellow input cells only — recalculate, verify 0 errors, and report the Dashboard numbers.
```

3. **Then let it read** — the agent reads every confirmation, builds `trip.json`, fills a new copy (original untouched), asks only about missing or uncertain items, and reports the file path · rows per sheet · the 6 Dashboard numbers (trip length, total budget, confirmed spend, remaining budget, per-person estimate, packing %) · what is still `To book`.

## 🔓 Open-core — the paid workbook is not in this repository

- The paid `.xlsx` workbook (`2027_All_in_One_Travel_Trip_Planner_EN.xlsx` — 6 sheets: `Dashboard`, `Trip_Overview`, `Itinerary`, `Budget_Split`, `Packing_Checklist`, `User_Guide`; 925 locked formulas; 8 currencies) ships with your purchase. It is **not** stored in this public GitHub folder.
- Pass the path of the `.xlsx` you own with `--workbook <path>`; `--out` must be a new file name (the script refuses an existing `--out` and refuses `src == out`). Without `--workbook` the script looks for a bundled template under `assets/` — that folder is absent in this open-core copy, so always pass `--workbook`.
- Only **yellow input cells** are written (Trip_Overview 48 cells · Itinerary rows 5–124 · Budget_Split rows 6–125 · Packing_Checklist rows 6–85 · 5 booking rows). All 925 formulas stay locked and every sheet stays protected (no password) — the script audits that the formula cells are unchanged.
- Row limits: 5 booking rows · 120 itinerary rows · 120 budget rows · 80 packing rows. `replace_samples: true` clears the sample trip first.
- Currency: the workbook's own FX table on `Trip_Overview` (1 USD = ? units, 8 currencies: USD KRW JPY EUR GBP THB VND SGD). Only change it with a rate the user gave you.
- Privacy: never write passport, card, national-ID or bank numbers (the script masks 11–18 digit runs); confirmation numbers are fine.
- Recalculation runs through LibreOffice when `soffice` is on PATH; otherwise the file is still written and Excel recalculates on open (`fullCalcOnLoad`).

## 🧰 Run the script directly

Requires `python3` + `openpyxl` (`pip install openpyxl`); LibreOffice is optional (recalculation).

```bash
# quick check without a purchase
python3 scripts/fill_trip.py --help

# confirmations → trip.json → a new filled copy
python3 scripts/fill_trip.py trip.json \
  --workbook "/path/to/2027_All_in_One_Travel_Trip_Planner_EN.xlsx" \
  --out "/path/to/My_Trip_Planner.xlsx"

# continue from the latest filled copy (always a fresh --out name)
python3 scripts/fill_trip.py trip.json \
  --workbook "/path/to/My_Trip_Planner.xlsx" \
  --out "/path/to/My_Trip_Planner_v2.xlsx"
```

Minimal `trip.json` (missing facts stay out and go on the question list):

```json
{
  "locale": "en", "replace_samples": true,
  "trip": {"name": "Kyoto & Nara — Spring Break", "destination": "Kyoto & Nara, Japan",
           "start_date": "2027-04-02", "end_date": "2027-04-04", "adults": 2, "children": 1,
           "base_currency": "USD", "trip_currency": "JPY", "total_budget": 2600,
           "fx_usd": {"JPY": 156}},
  "bookings": [{"type": "Hotel", "provider": "Kyoto Machiya Inn", "confirmation": "KM-4471-8820"}],
  "itinerary": [{"day": 1, "time": "15:10", "place": "Haruka Express KIX → Kyoto Station",
                 "category": "Transport", "transport": "Train / Subway", "booking": "Confirmed",
                 "address": "JR Haruka, car 4", "cost": 5400}],
  "budget": [{"item": "Hotel — 2 nights", "category": "Lodging", "paid_by": "Alex", "currency": "JPY",
              "local": 52000, "budget": 350, "split": "Y"}],
  "packing": [{"category": "Documents", "item": "Passport", "qty": 3, "owner": "Alex"}]
}
```

- Dropdown values must be the workbook's labels (English/Korean aliases are normalised automatically; anything else is rejected — ask).
- Full JSON schema, all cells and rules: `SKILL.md` and `references/AI_AGENT_GUIDE_EN.md`.

## 🔗 Links

- Repository root — the full 2027 Tracker Series and current marketplace links: [README.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.md) · [README.ko.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.ko.md)
- Korean edition of this skill: [`../travel-trip-planner-kr/`](../travel-trip-planner-kr/)

> Visa and entry rules are not promised here — check the official sites. Packing items are a to-do list; proposed items are suggestions.
