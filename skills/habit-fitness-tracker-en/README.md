# 2027 Habit, Fitness & Meal Tracker — open-core skill files (English edition)

**🌐 Edition:** **English** | [한국어 edition](../habit-fitness-tracker-kr/README.md)

This folder holds the **agent side** of the 2027 Habit, Fitness & Meal Tracker (English workbook: `2027_Habit_Fitness_Meal_Tracker_EN.xlsx`), published open (no workbook inside — the `.xlsx` is the paid product).

It works **fully by hand** (yellow cells + dropdowns only), and the same workbook is compatible with personal AI agents such as **Claude, ChatGPT, Muse (뮤즈), Pickle (피클)**, or a local **Hermes + Ollama / LM Studio** setup (independent tools — no affiliation or endorsement implied).

| File | What it is |
|---|---|
| `SKILL.md` | check-in & weekly-coaching skill: turns a spoken or typed daily check-in into rows in a copy of the workbook (habit `Y` marks, one workout row, one meal/body row, the Dashboard as-of date), then reports this week's numbers and a short coaching summary. Also `--review` for a read-only weekly review |
| `references/AI_AGENT_GUIDE_EN.md` | full guide: workbook map, logic tables, JSON schema, conversation protocol, coaching rubric |
| `references/workbook_schema_en.json` | machine-readable map: sheet/cell addresses, editable ranges, dropdown values, logic, sample values |
| `scripts/fill_tracker.py` | writes one check-in (`checkin.json`) into a **copy** of the workbook, recalculates, prints the summary + coaching notes, and audits its own work (formula cells untouched, protection intact) |

## ⚡ Fastest Start — 1 workbook + 1 GitHub link + 1 prompt

1. **Attach your purchased workbook** — `2027_Habit_Fitness_Meal_Tracker_EN.xlsx` — to your AI agent chat.
2. **Paste this one line** (public skill: https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/habit-fitness-tracker-en):

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/habit-fitness-tracker-en (SKILL.md) and use it with my attached workbook. I will give you my daily check-in (habits, workout, meals, water, sleep, weight) — write it into a copy of my tracker, yellow input cells only, recalculate, verify 0 errors, and give me this week's numbers and a short coaching summary.
```

3. **Then just talk** — the agent reads `SKILL.md`, confirms the workbook, makes a working copy (`..._filled_<date>.xlsx`, original untouched), writes only the yellow input cells, recalculates, verifies 0 errors, and returns this week's numbers + up to 3 coaching suggestions.

## 🔓 Open-core — the paid workbook is not in this repository

- The paid `.xlsx` workbook (`2027_Habit_Fitness_Meal_Tracker_EN.xlsx` — 6 sheets · 3,472 locked formulas · 7,683 yellow input cells · 6 dropdowns · 2 charts) ships with your purchase. It is **not** stored in this public GitHub folder.
- Pass the path of the `.xlsx` you own with `--workbook <path>`. The script never edits the original — `--out` must be a new file path (it refuses `src == out`).
- Only **yellow input cells** are written: `Profile_Goals!C5:C9, C13:C14, C18:C22, C26:C35` · `Dashboard!C4` · `Habit_Log!C6:L371` (literal `Y`) · `Workout_Log!A5:G204` and `I5:I204` · `Meal_Body_Log!A5:L204`. All formula cells stay locked and every sheet stays protected (no password) — the script audits that formulas are unchanged.
- Recalculation runs through LibreOffice when `soffice` is on PATH; otherwise the file is still written and Excel recalculates on open (`fullCalcOnLoad`).
- The same script also drives the Korean edition (`2027_습관_운동_식단_체중_트래커_KR.xlsx`) — the edition is detected from the sheet names.

## 🧰 Run the script directly

Requires `python3` + `openpyxl` (`pip install openpyxl`); LibreOffice is optional (recalculation).

```bash
# quick check without a purchase
python3 scripts/fill_tracker.py --help

# one check-in → a new filled copy (the source workbook is never touched)
python3 scripts/fill_tracker.py checkin.json \
  --workbook "/path/to/2027_Habit_Fitness_Meal_Tracker_EN.xlsx" \
  --out "/path/to/2027_Habit_Fitness_Meal_Tracker_EN_filled_2027-01-15.xlsx"

# read-only weekly review — writes nothing
python3 scripts/fill_tracker.py --review \
  --workbook "/path/to/2027_Habit_Fitness_Meal_Tracker_EN.xlsx" --date 2027-01-15
```

Minimal `checkin.json` (send only what the user gave — missing keys are left untouched):

```json
{
  "date": "2027-01-15",
  "habits_done": [1, 2, 3, 5, 6, 7, 8, 10],
  "workout": {"workout": "Running", "area": "Cardio", "minutes": 30, "intensity": "Moderate"},
  "meal": {"weight": 77.1, "water_L": 2.5, "sleep_h": 7.5, "condition": 4}
}
```

- Change targets or habit names only when the user asks: add `--allow-profile` together with `profile_patch` / `targets_patch`.
- Add `--no-recalc` to skip LibreOffice recalculation.
- Full JSON schema, dropdown vocabulary and rules: `SKILL.md` and `references/AI_AGENT_GUIDE_EN.md`.

## 🔗 Links

- Repository root — the full 2027 Tracker Series and current marketplace links: [README.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.md) · [README.ko.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.ko.md)
- Korean edition of this skill: [`../habit-fitness-tracker-kr/`](../habit-fitness-tracker-kr/)

> Calories, BMI and target hits are estimates for personal tracking — not medical advice.
