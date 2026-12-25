# AI Agent Guide — 2027 Habit · Fitness · Meal Tracker (English edition)

**Version 1.0 · 2026-12-25 · companion to `2027_Habit_Fitness_Meal_Tracker_EN.xlsx` and `habit-fitness-tracker-en.skill`**

This guide tells an AI agent (Claude, ChatGPT, Muse, Pickle, local Hermes, or any assistant that can read files and run Python) how to use the workbook with a person: what to write, where, how the numbers are calculated, and how to turn a one-line check-in into a short weekly coaching summary.

---

## 1 · What is in the pack

| File | Purpose |
|---|---|
| `2027_Habit_Fitness_Meal_Tracker_EN.xlsx` | The tracker itself: 6 sheets, 3,472 formulas, 7,683 editable cells, 6 dropdowns, 2 charts. |
| `Human_Quickstart_2p_EN.pdf` | The 2-page human quickstart. |
| `AI_AGENT_GUIDE_EN.md` | This document. |
| `workbook_schema_en.json` | Machine-readable map: sheets, editable rectangles, dropdown values, key cells, logic, sample values, verification totals. |
| `habit-fitness-tracker-en.skill` | Installable agent skill: `SKILL.md` (check-in + weekly coaching modes), `scripts/fill_tracker.py`, `references/workbook_schema_en.json`, `references/AI_AGENT_GUIDE_EN.md`, `assets/2027_Habit_Fitness_Meal_Tracker_EN.xlsx`. |

The skill's script also drives the Korean edition (`2027_습관_운동_식단_체중_트래커_KR.xlsx`) — it detects the edition from the sheet names.

---

## 2 · Workbook map

| Sheet | What it shows | What you may write (yellow, unlocked) | What calculates itself (locked) |
|---|---|---|---|
| `Dashboard` | 6 KPI cards, weight line chart, weekly habit bar chart, last-7-days table, 53-week habit table | `C4` as-of date | everything else (426 formulas; helper columns S:T are hidden) |
| `Profile_Goals` | About you, daily targets, 10 habit names | `C5:C9` (year, unit, start weight, goal weight, height), `C13` weekly workout target, `C14` habit success threshold, `C18:C22` daily targets (kcal, protein, water, sleep, steps), `C26:C35` habit names | BMI start/goal, to-goal, weight in kg for kcal estimates |
| `Habit_Log` | 366-day grid (2027-01-01 … 2027-12-31) | `C6:L371` — `Y` or blank | `A` dates, `B` day name, `M` Done, `N` Rate %, `O` Streak |
| `Workout_Log` | 200 session rows + MET reference table | `A5:G204` (date, workout, body area, minutes, sets × reps, distance km, intensity) and `I5:I204` (notes) | `H` Est. kcal |
| `Meal_Body_Log` | 200 daily rows | `A5:L204` (date, weight, breakfast, lunch, dinner, snacks, calories, protein, water, sleep, condition 1–5, notes) | `M` Kcal vs target, `N` Protein %, `O` Water %, `P` Sleep Δ, `Q` Targets hit /4 |
| `User_Guide` | Human manual + 1-line AI prompts | — | — |

**Protection**: every sheet is protected **without a password** (Review ▸ Unprotect Sheet is possible for the user, but an agent must not). Only yellow cells are unlocked; all 3,472 formula cells are locked (verified). Dropdowns: `Profile_Goals!C6` (kg / lb), `Habit_Log!C6:L371` (Y), `Workout_Log!B5:B204` (workout), `Workout_Log!C5:C204` (body area), `Workout_Log!G5:G204` (intensity), `Meal_Body_Log!K5:K204` (1–5).

**Sample data** shipped in the file covers **Jan 1–14, 2027** (14 habit days, 10 workouts, 10 meal days). The Dashboard as-of date is **2027-01-14** so the cards show live numbers. Tell the user they can overwrite the sample or delete the yellow cells to start blank.

---

## 3 · How the numbers are calculated

| Where | Formula logic |
|---|---|
| `Habit_Log!A6:A371` | `DATE(year,1,1)` then +1 per row until Dec 31. Row 371 is the leap-day slot (blank in 2027). `Profile_Goals!C5` = year. |
| `Habit_Log!M` Done | `COUNTIF(C:L,"Y")` — 0–10. |
| `Habit_Log!N` Rate | `Done / 10`. |
| `Habit_Log!O` Streak | `1 + previous row's streak` when `Rate ≥ Profile_Goals!C14` (default 70 %), else 0. A day below the threshold resets the streak. |
| `Workout_Log!H` Est. kcal | `ROUND(minutes/60 × MET(workout) × weight_kg × intensity_factor, 0)` — blank while workout or minutes is empty. MET table: `K5:L14` (Running 9.8, Walking 3.5, Cycling 7.5, Swimming 7.0, Strength Training 5.0, HIIT 8.0, Yoga/Pilates 3.0, Home Workout 4.5, Sports 6.5, Other 4.0). Intensity factors: `M5:N8` (Low 0.8, Moderate 1.0, High 1.2, Max 1.4). `weight_kg` = `Profile_Goals!C15` (start weight, converted from lb if needed). |
| `Meal_Body_Log!M` | `calories − Profile_Goals!C18` (positive = over). |
| `Meal_Body_Log!N` / `O` | `protein ÷ C19` / `water ÷ C20` (shown as %). |
| `Meal_Body_Log!P` | `sleep − C21` (hours). |
| `Meal_Body_Log!Q` | Count of 4 targets met: kcal within ±10 % of `C18`, protein ≥ `C19`, water ≥ `C20`, sleep ≥ `C21` → text `"n/4"`. |
| `Dashboard!C4` | **As-of date** — the single input that drives every KPI, the last-7-days table and the weekly table. |
| Card 1 · Current weight | Latest weight logged on or before the as-of date (`Meal_Body_Log!B`). Sub-line: change vs `Profile_Goals!C7`. |
| Card 2 · To goal | Current − `Profile_Goals!C8`. Sub-line: goal + goal BMI (`C11`). |
| Card 3 · This week's habits | `SUM(Done for Mon of the as-of week … as-of date) ÷ (10 × days elapsed)`; sub-line: n of 10×days check-ins. |
| Card 4 · Workout time | `SUM(Workout_Log!D)`, sub-line: minutes and sessions in the as-of week vs `C13`. |
| Card 5 / 6 · Avg water / sleep | `AVERAGEIFS` over `Meal_Body_Log` for the last 7 days (as-of − 6 … as-of). |
| Last 7 days table (`B35:M41`) | One row per day; INDEX/MATCH finds the first Habit_Log, Workout_Log and Meal_Body_Log row for that date. |
| Weekly habit table (`B45:G97`) | 53 Mon–Sun weeks starting from the week that contains Jan 1. `Days` = days of the week inside the year and on/before the as-of date; `Rate` blank until a week has elapsed. `G` holds the bar-chart labels (every 4th week). |
| Charts | Weight = scatter of `Meal_Body_Log!A5:B204` (weight column). Weekly bars = `Dashboard!F45:F97`, categories `G45:G97`. |

**Verified sample numbers (as-of 2027-01-14):** 77.2 kg · 7.2 kg to goal · 88 % this week · 350 min workout · 2.4 L water · 7.4 h sleep · 35/40 check-ins · 4/4 sessions this week · goal BMI 22.9 · weight-kg 78.4.

---

## 4 · Daily check-in workflow

```
user says → you build checkin.json → run fill_tracker.py → report the printed summary
```

1. **Parse the message.** Map it to: date (default: today), habit numbers, workouts, the body row, optional as-of date. Ask only for what is genuinely needed and missing; never block a partial check-in.
2. **Write `checkin.json`** (UTF-8) — see the schema below.
3. **Run the script** (it copies the workbook, writes only yellow cells, recalculates with LibreOffice when present, audits itself):

   ```bash
   python3 scripts/fill_tracker.py checkin.json \
       --workbook path/to/2027_Habit_Fitness_Meal_Tracker_EN.xlsx \
       --out path/to/2027_Habit_Fitness_Meal_Tracker_EN_2027-01-15.xlsx
   ```

4. **Report** in the user's language: what was written, the Summary lines, the Suggestions (max 3), and every Warning. Hand back the output path and the `*.summary.json`.

### checkin.json reference

| Field | Type | Notes |
|---|---|---|
| `date` | `YYYY-MM-DD` | **required** — the day being logged. Must be inside the tracker year. |
| `habits_done` | `[1…10]` or `"all"` | Habit numbers (C = 1 … L = 10). You can also send strings — numbers or habit names. |
| `habits_done_names` | `["10,000 steps"]` | Partial, case-insensitive name match against `Profile_Goals!C26:C35` (EN or KR names). |
| `habits_clear` | `[4]` | Blank out these habit numbers for that day. |
| `replace_habits` | `true/false` | Clear all 10 first (when the user corrects the whole day). |
| `as_of_date` | `YYYY-MM-DD` | Moves `Dashboard!C4`. Without it the as-of date only moves forward to `date`. |
| `workout` | object | `workout` (type), `area`, `minutes`, `sets_reps`, `distance_km`, `intensity`, `notes`. One session per call. |
| `meal` | object | `weight`, `breakfast`, `lunch`, `dinner`, `snacks`, `calories`, `protein_g`, `water_L`, `sleep_h`, `condition` (1–5), `notes`. Only the keys you send are written. |
| `profile_patch` | object | `year`, `weight_unit`, `start_weight`, `goal_weight`, `height_cm`, `weekly_workout_target`, `habit_success_threshold` — **only with `--allow-profile` and the user's consent.** |
| `targets_patch` | object | `calories`, `protein_g`, `water_L`, `sleep_h`, `steps` — same rule. |

**Full example**

```json
{
  "date": "2027-01-15",
  "habits_done": [1, 2, 3, 5, 6, 7, 8, 10],
  "workout": {"workout": "Running", "area": "Cardio", "minutes": 30, "distance_km": 5.0,
              "intensity": "Moderate", "notes": "easy 5K"},
  "meal": {"weight": 77.1, "breakfast": "Oatmeal + eggs", "lunch": "Chicken salad",
           "dinner": "Kimchi stew + rice", "snacks": "Yogurt", "calories": 1950,
           "protein_g": 124, "water_L": 2.5, "sleep_h": 7.5, "condition": 4, "notes": ""}
}
```

**Partial example** — the user only says “did my 10,000 steps and ran 25 minutes, slept 6.5 hours”:

```json
{"date": "2027-01-15", "habits_done": [2], "workout": {"workout": "Running", "minutes": 25}, "meal": {"sleep_h": 6.5}}
```

**Second workout the same day** — call again with the same `date` and another `workout.workout` (a row is updated in place only when date **and** workout match; otherwise a new row is appended below the last used row).

### How the script places rows

- `Habit_Log`: row = 6 + (date − Jan 1). Y is written to columns C–L; nothing else changes.
- `Workout_Log`: finds the last used row (rows 5–204) and appends below it; updates an existing row if date + workout type match.
- `Meal_Body_Log`: updates the existing row with that date, otherwise appends below the last used row.
- `Dashboard!C4`: set to `as_of_date` if given, else moved to `date` only if later than the current value.

### Value vocabulary (dropdown wording)

- **Workout** — EN: `Running, Walking, Cycling, Swimming, Strength Training, HIIT, Yoga/Pilates, Home Workout, Sports, Other` · KR: `러닝, 걷기, 사이클, 수영, 근력 운동, HIIT, 요가·필라테스, 홈트, 구기·스포츠, 기타`
- **Body area** — EN: `Full Body, Upper Body, Lower Body, Core, Cardio, Mobility, Back, Arms & Shoulders, Glutes` · KR: `전신, 상체, 하체, 코어, 유산소, 유연성·스트레칭, 등, 팔·어깨, 힙·둔근`
- **Intensity** — EN: `Low, Moderate, High, Max` · KR: `낮음, 보통, 높음, 최고`
- **Condition** — 1 (drained) … 5 (great)

Synonyms the script understands include `run/jog/달리기/뛰기/조깅`, `walk/산책`, `bike/cycle/자전거`, `weights/웨이트/헬스/근력`, `yoga/필라테스`, `home/홈트`, `light/쉬움`, `medium/중간`, `hard/힘듦/고강도`, `all out/전력`. Values that cannot be mapped are written as given and reported in `warnings` (the kcal formula then shows blank until the type exists in `Workout_Log!K4:N14`).

---

## 5 · `fill_tracker.py` — reference

```
fill_tracker.py checkin.json [--workbook X.xlsx] --out out.xlsx
                [--no-recalc] [--allow-profile]
fill_tracker.py --review [--workbook X.xlsx] [--date YYYY-MM-DD] [--summary-out review.json]
```

- Without `--workbook` it uses the single `.xlsx` in `assets/` (skill layout). With the skill installed, the workbook is already there.
- It **never** edits the source (SHA-256 of the source is checked before/after) and refuses `--out` equal to the source.
- It preserves all formulas, locks, dropdowns, conditional formats and both charts (audited in its output).
- Recalculation: LibreOffice `soffice` if available (headless conversion), so cached values are visible everywhere. `--no-recalc` skips it; Excel then recalculates on open (`fullCalcOnLoad` is set).
- `*.summary.json` next to the output contains: `written`, `warnings`, `summary` (week, totals, last7, weight, targets), `coaching_notes`, `suggestions`, `audit`.

`summary` block:

| Key | Meaning |
|---|---|
| `week.habit_rate`, `habits_done`, `habits_possible`, `days_elapsed` | This week (Mon → as-of) habit completion. |
| `week.prev_week_rate` | The full previous Mon–Sun week (for the “vs last week” line). |
| `week.per_habit`, `best_day` | Days done per habit this week; best day. |
| `week.workouts`, `workout_minutes`, `workout_target` | Sessions this week vs `Profile_Goals!C13`. |
| `last7.avg_kcal / avg_protein / avg_water / avg_sleep / avg_condition` | Averages of logged days in as-of−6 … as-of; `*_days_hit` counts and `avg_targets_hit` (of 4). |
| `weight.current / start / goal / since_start / to_goal` | In the workbook's weight unit. |
| `totals` | All logged sessions, minutes, habit days and meal days. |

---

## 6 · Weekly coaching protocol (read-only)

Run the review — nothing is written:

```bash
python3 scripts/fill_tracker.py --review --workbook X.xlsx --date 2027-01-17 --summary-out review.json
```

It prints: habit rate vs last week, weakest/strongest habit, workouts vs target, last-7-days nutrition/sleep/water, weight trend, up to 3 rule-based suggestions.

**Coaching rubric**

1. **Win** — one concrete thing that went well (highest habit, target met, weight trend).
2. **Watch** — one gap with its number (weakest habit, water/sleep/protein shortfall, workouts short).
3. **Suggestions** — at most 3, small and specific; use the script's suggestions as the base and fit them to the person's life.
4. **One gentle question** — e.g. “Which of these is hardest to fit into your weekdays?”
5. Use only numbers from the output. No shaming, no extreme calorie targets, no supplements/medication; health concerns → suggest a clinician. These are estimates for personal tracking, **not medical advice**.

**Example (as-of 2027-01-14, sample data)**

> This week: habits 88 % (35/40) — up 6 points on last week. You kept “Wake by 6:30” every day; “Protein at breakfast” landed 2 of 4 days.
> Workouts: 4 of 4 sessions, 138 min — target met. Last 7 days: 1,990 kcal/day (target 2,000), protein 120 g, water 2.4 L (hit 3 days), sleep 7.4 h (hit 5 days), 2.4 of 4 targets a day.
> Weight 77.2 kg, down 1.2 kg since start, 7.2 kg to goal.
> Try: put a protein item next to the coffee maker so breakfast hits its target earlier in the week. Which day is hardest to get breakfast right?

---

## 7 · Copy-paste prompts

- **Daily:** “Use the attached habit tracker skill and workbook. Today: habits done [1,2,5,7,8], workout [Running 30 min moderate], meals [oatmeal / chicken salad / bibimbap, about 1,950 kcal and 120 g protein], water 2.2 L, sleep 7 h, weight 77.1 kg. Log it, then show my weekly coaching summary.”
- **Weekly:** “Every Sunday, read my tracker and write a short weekly coaching summary: habit rate, workouts vs target, nutrition and sleep vs targets, weight trend — plus 3 suggestions for next week.”
- **Review only:** “How is my week going so far? Use the tracker — don't write anything.”
- **Correction:** “I forgot to mark habit 3 on Jan 15 and my weight was 77.0 — fix it.”
- **Targets:** “Change my daily water target to 2.7 L and weekly workouts to 5.” (agent must confirm, then `targets_patch` + `--allow-profile`)

---

## 8 · Guardrails, limits and FAQ

- **One file = one year** (`Profile_Goals!C5`, default 2027). A date in another year is refused. Next year: copy the file, change `C5`, clear the logs.
- **Weight unit**: `Profile_Goals!C6` (kg or lb) drives every weight column, the goal and BMI. Switching does not convert existing numbers — tell the user to convert or keep the unit.
- **Daily targets** (`C18:C22`) stay until the user asks to change them; `--allow-profile` is required for any patch.
- **200 log rows** for workouts and meal days; **366 day rows** for habits (2027 uses 365). If full: unprotect (no password), copy the last row's formulas down, protect again.
- **Calories** are MET-based estimates; the MET table (`Workout_Log!K4:N14`) can be edited by the user. Never type kcal into column H.
- **Threshold** for streaks is `Profile_Goals!C14` (default 70 % of 10 habits).
- **Excel / LibreOffice / Google Sheets**: no dynamic-array functions are used. In Google Sheets import, dropdowns, conditional colours and formulas carry over; a chart may need re-insertion.
- **Hidden helper columns** `Dashboard!S:T` hold intermediate values — do not edit them.
- **The User_Guide sheet** carries rich text that openpyxl flattens to plain text after a fill — the content stays, the bolding is lost. That is expected.
- **Privacy**: the workbook stays local; nothing is uploaded by the script.

---

## 9 · Verification summary (build 2026-12-25)

| Check | Result |
|---|---|
| Sheets (EN / KR) | 6 / 6, order verified |
| Formulas | 3,472 (EN = KR) |
| Yellow editable cells | 7,683 (EN = KR) |
| Dropdowns | 6 |
| Charts | 2 (weight line/scatter, weekly habit bars) |
| Formula cells unlocked | 0 |
| Yellow cells locked | 0 |
| Sheets protected (no password) | 6 / 6 |
| Recalculation — LibreOffice | 0 errors |
| Recalculation — Python `formulas` | 0 errors (5,802 cells) |
| `fill_tracker.py` test (EN + KR) | PASS — source untouched, 3,472 formulas & 2 charts preserved, 0 errors after fill |
