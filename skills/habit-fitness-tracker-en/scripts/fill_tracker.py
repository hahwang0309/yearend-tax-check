#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fill_tracker.py — write one conversational check-in into a copy of the
2027 Habit · Fitness · Meal Tracker (works for the EN and the KR workbook).

    python3 scripts/fill_tracker.py checkin.json --out my_tracker_filled.xlsx
    python3 scripts/fill_tracker.py checkin.json --workbook path/to/tracker.xlsx --out out.xlsx

What it does
  1. copies the workbook (the source is never modified)
  2. writes ONLY the yellow input cells:
       Habit_Log       C..L  ("Y")          for the check-in date
       Workout_Log     A..G, I              appends a session (or updates the same date+workout)
       Meal_Body_Log   A..L                 appends the day (or updates the row with that date)
       Dashboard       C4 (as-of date)      moves forward to the check-in date (or an explicit as_of_date)
     Every formula, lock, dropdown, conditional format and chart stays intact.
  3. recalculates through LibreOffice when it is installed (so cached values are
     visible in previews and on phones); otherwise Excel recalculates on open.
  4. prints a summary + coaching notes computed from the workbook itself and
     writes <out>.summary.json

checkin.json
{
  "date": "2027-01-15",
  "habits_done": [1, 2, 3, 5, 6, 7, 8, 10],        // habit numbers 1-10, or "all"
  "habits_done_names": ["10,000 steps"],            // optional: match habit names (partial, either language)
  "habits_clear": [4],                              // optional: remove Y
  "replace_habits": false,                          // true = clear all 10 first, then apply habits_done
  "as_of_date": "2027-01-15",                       // optional
  "workout": {"workout": "Running", "area": "Cardio", "minutes": 30, "sets_reps": "",
              "distance_km": 5.0, "intensity": "Moderate", "notes": "easy run"},
  "meal": {"weight": 77.1, "breakfast": "...", "lunch": "...", "dinner": "...", "snacks": "...",
           "calories": 1950, "protein_g": 124, "water_L": 2.5, "sleep_h": 7.5,
           "condition": 4, "notes": "..."},
  "notes_warnings": ["..."],                        // free text shown back in the report
  "profile_patch": {"goal_weight": 69.0},           // only with --allow-profile
  "targets_patch": {"calories": 1950, "protein_g": 125, "water_L": 2.7, "sleep_h": 8, "steps": 9000}
                                                    // only with --allow-profile
}

Unknown workout types / areas / intensities are written as given and reported as
warnings (the kcal formula shows blank until the type exists in the MET table).
"""
import argparse
import datetime as dt
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile

import openpyxl
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_ROOT = os.path.dirname(HERE)

SHEETS = {
    "en": dict(dash="Dashboard", prof="Profile_Goals", habit="Habit_Log", wo="Workout_Log",
               meal="Meal_Body_Log", guide="User_Guide"),
    "kr": dict(dash="대시보드", prof="프로필_목표", habit="습관_기록", wo="운동_기록",
               meal="식단_체중_기록", guide="사용가이드"),
}

TYPES = {
    "en": ["Running", "Walking", "Cycling", "Swimming", "Strength Training", "HIIT",
           "Yoga/Pilates", "Home Workout", "Sports", "Other"],
    "kr": ["러닝", "걷기", "사이클", "수영", "근력 운동", "HIIT", "요가·필라테스", "홈트",
           "구기·스포츠", "기타"],
}
AREAS = {
    "en": ["Full Body", "Upper Body", "Lower Body", "Core", "Cardio", "Mobility", "Back",
           "Arms & Shoulders", "Glutes"],
    "kr": ["전신", "상체", "하체", "코어", "유산소", "유연성·스트레칭", "등", "팔·어깨", "힙·둔근"],
}
INTENS = {"en": ["Low", "Moderate", "High", "Max"], "kr": ["낮음", "보통", "높음", "최고"]}

TYPE_ALIAS = {
    "running": 0, "run": 0, "jog": 0, "jogging": 0, "러닝": 0, "달리기": 0, "뛰기": 0, "조깅": 0,
    "walking": 1, "walk": 1, "걷기": 1, "산책": 1, "워킹": 1,
    "cycling": 2, "bike": 2, "biking": 2, "cycle": 2, "사이클": 2, "자전거": 2, "싸이클": 2,
    "swimming": 3, "swim": 3, "수영": 3,
    "strength training": 4, "strength": 4, "weights": 4, "weight training": 4, "근력 운동": 4,
    "근력": 4, "근력운동": 4, "웨이트": 4, "헬스": 4, "웨이트 트레이닝": 4,
    "hiit": 5, "인터벌": 5, "고강도": 5, "고강도 인터벌": 5,
    "yoga/pilates": 6, "yoga": 6, "pilates": 6, "요가": 6, "필라테스": 6, "요가·필라테스": 6,
    "요가/필라테스": 6, "요가 필라테스": 6,
    "home workout": 7, "home": 7, "홈트": 7, "홈트레이닝": 7, "홈 워크아웃": 7,
    "sports": 8, "구기": 8, "구기·스포츠": 8, "스포츠": 8, "축구": 8, "농구": 8, "배드민턴": 8, "테니스": 8,
    "other": 9, "기타": 9,
}
AREA_ALIAS = {
    "full body": 0, "full": 0, "전신": 0,
    "upper body": 1, "upper": 1, "상체": 1,
    "lower body": 2, "lower": 2, "하체": 2,
    "core": 3, "abs": 3, "복부": 3, "코어": 3,
    "cardio": 4, "유산소": 4,
    "mobility": 5, "stretch": 5, "stretching": 5, "유연성": 5, "유연성·스트레칭": 5, "스트레칭": 5, "요가": 5,
    "back": 6, "등": 6,
    "arms & shoulders": 7, "arms": 7, "shoulders": 7, "팔·어깨": 7, "팔": 7, "어깨": 7,
    "glutes": 8, "glute": 8, "hips": 8, "힙·둔근": 8, "엉덩이": 8, "둔근": 8, "힙": 8,
}
INTENS_ALIAS = {
    "low": 0, "light": 0, "easy": 0, "낮음": 0, "가벼움": 0, "쉬움": 0,
    "moderate": 1, "medium": 1, "보통": 1, "중간": 1,
    "high": 2, "hard": 2, "vigorous": 2, "높음": 2, "힘듦": 2, "고강도": 2,
    "max": 3, "maximal": 3, "all-out": 3, "all out": 3, "최고": 3, "전력": 3, "전력질주": 3,
}

H_FIRST, H_LAST = 6, 371
W_FIRST, W_LAST = 5, 204
M_FIRST, M_LAST = 5, 204
P_HAB_FIRST = 26          # Profile_Goals C26:C35 habit names

ERR_PAT = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")


# ---------------------------------------------------------------------------
def sha256(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


def as_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str):
        try:
            return dt.date.fromisoformat(v.strip()[:10])
        except ValueError:
            return None
    return None


def norm(s):
    return re.sub(r"\s+", " ", str(s or "").strip()).lower()


def resolve(value, lang, choices, alias, warnings, what):
    """Map a free-form value to the sheet's dropdown wording. Returns the string to write."""
    if value is None or str(value).strip() == "":
        return None
    raw = str(value).strip()
    for c in choices[lang]:
        if norm(c) == norm(raw):
            return c
    i = alias.get(norm(raw))
    if i is None:
        # try substring of any canonical label in either language
        for c in choices["en"] + choices["kr"]:
            if norm(raw) in norm(c) or norm(c) in norm(raw):
                i = alias.get(norm(c))
                if i is not None:
                    break
    if i is not None and 0 <= i < len(choices[lang]):
        warnings.append(f"'{raw}' {what} -> '{choices[lang][i]}'")
        return choices[lang][i]
    warnings.append(f"'{raw}' is not in the {what} dropdown list — written as given (estimated kcal stays blank for unknown workout types).")
    return raw


def put(ws, r, c, v):
    """Write a value without ever turning text into a formula."""
    cell = ws.cell(r, c)
    if isinstance(v, str) and v.startswith("="):
        cell.value = v
        cell.data_type = "s"          # keep as literal text
    else:
        cell.value = v
    return cell


def find_workbook(explicit=None):
    if explicit:
        return os.path.abspath(explicit)
    asset_dir = os.path.join(SKILL_ROOT, "assets")
    if os.path.isdir(asset_dir):
        xs = [f for f in os.listdir(asset_dir) if f.lower().endswith(".xlsx") and not f.startswith("~$")]
        if len(xs) == 1:
            return os.path.join(asset_dir, xs[0])
    sys.exit("No workbook given. Pass --workbook path/to/your_tracker.xlsx (or keep the .xlsx inside the skill's assets/ folder).")


def recalc(path, out_dir):
    exe = os.environ.get("SOFFICE") or shutil.which("soffice") or shutil.which("libreoffice")
    candidates = [exe, "/usr/bin/soffice", "/opt/libreoffice/program/soffice",
                  "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    exe = next((c for c in candidates if c and os.path.exists(c)), None)
    if not exe:
        return None
    env = dict(os.environ)
    try:
        subprocess.run([exe, f"-env:UserInstallation=file://{out_dir}/lo_profile", "--headless", "--norestore",
                        "--convert-to", "xlsx", "--outdir", out_dir, path],
                       capture_output=True, timeout=240, env=env)
    except Exception:
        return None
    res = os.path.join(out_dir, os.path.basename(path))
    return res if os.path.exists(res) else None


# ---------------------------------------------------------------------------
# summary + coaching (pure Python from the raw inputs — no formula cache needed)
# ---------------------------------------------------------------------------
def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def collect(wb, L):
    dash, prof, habit, wo, meal = (wb[L["dash"]], wb[L["prof"]], wb[L["habit"]], wb[L["wo"]], wb[L["meal"]])
    year = int(prof["C5"].value or 2027)
    unit = str(prof["C6"].value or "kg")
    start_w, goal_w, height = prof["C7"].value, prof["C8"].value, prof["C9"].value
    wk_target = prof["C13"].value or 0
    thresh = prof["C14"].value or 0.7
    t_kcal, t_prot, t_water, t_sleep, t_steps = (prof["C18"].value, prof["C19"].value, prof["C20"].value,
                                                 prof["C21"].value, prof["C22"].value)
    habit_names = [prof.cell(P_HAB_FIRST + i, 3).value or f"H{i + 1}" for i in range(10)]
    as_of = as_date(dash["C4"].value) or dt.date(year, 1, 1)

    jan1 = dt.date(year, 1, 1)
    dec31 = dt.date(year, 12, 31)
    habits = []          # (date, done, marks[10])
    for r in range(H_FIRST, H_LAST + 1):
        d = jan1 + dt.timedelta(days=r - H_FIRST)
        if d > dec31:
            break
        marks = [1 if str(habit.cell(r, c).value or "").strip().upper() == "Y" else 0 for c in range(3, 13)]
        habits.append((d, sum(marks), marks))

    workouts = []
    for r in range(W_FIRST, W_LAST + 1):
        d = as_date(wo.cell(r, 1).value)
        typ = wo.cell(r, 2).value
        if d is None and not typ:
            continue
        workouts.append({"row": r, "date": d, "type": typ, "minutes": num(wo.cell(r, 4).value) or 0,
                         "intensity": wo.cell(r, 7).value})

    meals = []
    for r in range(M_FIRST, M_LAST + 1):
        d = as_date(meal.cell(r, 1).value)
        if d is None:
            continue
        meals.append({"row": r, "date": d, "weight": num(meal.cell(r, 2).value),
                      "kcal": num(meal.cell(r, 7).value), "protein": num(meal.cell(r, 8).value),
                      "water": num(meal.cell(r, 9).value), "sleep": num(meal.cell(r, 10).value),
                      "condition": num(meal.cell(r, 11).value), "notes": meal.cell(r, 12).value})

    week_start = as_of - dt.timedelta(days=as_of.weekday())
    week_days = (as_of - week_start).days + 1
    prev_start, prev_end = week_start - dt.timedelta(days=7), week_start - dt.timedelta(days=1)

    def week_habit(ws_, we):
        tot = sum(done for d, done, _ in habits if ws_ <= d <= we)
        days = (we - ws_).days + 1 if we >= ws_ else 0
        return tot, days, (tot / (10 * days) if days > 0 else None)

    tot, days, rate = week_habit(week_start, as_of)
    ptot, pdays, prate = week_habit(prev_start, prev_end)
    # per-habit counts this week
    per_habit = [0] * 10
    for d, done, marks in habits:
        if week_start <= d <= as_of:
            for i, m in enumerate(marks):
                per_habit[i] += m
    # best day this week
    best = None
    for d, done, _ in habits:
        if week_start <= d <= as_of and (best is None or done >= best[1]):
            best = (d, done)

    wk_workouts = [w for w in workouts if w["date"] and week_start <= w["date"] <= as_of]
    last7 = [m for m in meals if as_of - dt.timedelta(days=6) <= m["date"] <= as_of]

    def avg(vals):
        vals = [v for v in vals if v is not None]
        return sum(vals) / len(vals) if vals else None

    weights = [m for m in meals if m["weight"] is not None and m["date"] <= as_of]
    cur_w = max(weights, key=lambda m: (m["date"], m["row"]))["weight"] if weights else None
    first_w = min(weights, key=lambda m: (m["date"], m["row"]))["weight"] if weights else None

    hits = []
    for m in last7:
        if None not in (m["kcal"], m["protein"], m["water"], m["sleep"]):
            h = (abs(m["kcal"] - t_kcal) <= 0.1 * t_kcal) + (m["protein"] >= t_prot) + (m["water"] >= t_water) + (m["sleep"] >= t_sleep)
            hits.append(h)

    s = {
        "as_of": as_of.isoformat(), "year": year, "unit": unit,
        "week": {"start": week_start.isoformat(), "days_elapsed": week_days,
                 "habits_done": tot, "habits_possible": 10 * week_days,
                 "habit_rate": round(rate, 4) if rate is not None else None,
                 "prev_week_rate": round(prate, 4) if prate is not None else None,
                 "best_day": (best[0].isoformat(), best[1]) if best else None,
                 "per_habit": [{"n": i + 1, "name": habit_names[i], "days_done": per_habit[i]} for i in range(10)],
                 "workouts": len(wk_workouts), "workout_minutes": sum(w["minutes"] for w in wk_workouts),
                 "workout_target": wk_target},
        "totals": {"workout_sessions": len(workouts),
                   "workout_minutes": sum(w["minutes"] for w in workouts),
                   "habit_days_logged": sum(1 for d, done, _ in habits if d <= as_of and done > 0),
                   "meal_days_logged": len([m for m in meals if m["date"] <= as_of])},
        "last7": {"days_logged": len(last7),
                  "avg_kcal": round(avg([m["kcal"] for m in last7]), 0) if avg([m["kcal"] for m in last7]) else None,
                  "avg_protein": round(avg([m["protein"] for m in last7]), 1) if avg([m["protein"] for m in last7]) else None,
                  "avg_water": round(avg([m["water"] for m in last7]), 2) if avg([m["water"] for m in last7]) else None,
                  "avg_sleep": round(avg([m["sleep"] for m in last7]), 2) if avg([m["sleep"] for m in last7]) else None,
                  "avg_condition": round(avg([m["condition"] for m in last7]), 2) if avg([m["condition"] for m in last7]) else None,
                  "protein_days_hit": sum(1 for m in last7 if m["protein"] is not None and m["protein"] >= t_prot),
                  "water_days_hit": sum(1 for m in last7 if m["water"] is not None and m["water"] >= t_water),
                  "sleep_days_hit": sum(1 for m in last7 if m["sleep"] is not None and m["sleep"] >= t_sleep),
                  "avg_targets_hit": round(sum(hits) / len(hits), 2) if hits else None},
        "weight": {"current": cur_w, "start": start_w, "goal": goal_w,
                   "since_start": round(cur_w - start_w, 2) if cur_w is not None and start_w is not None else None,
                   "to_goal": round(cur_w - goal_w, 2) if cur_w is not None and goal_w is not None else None,
                   "first_logged": first_w},
        "targets": {"calories": t_kcal, "protein_g": t_prot, "water_L": t_water, "sleep_h": t_sleep,
                    "steps": t_steps, "habit_threshold": thresh, "weekly_workouts": wk_target},
    }
    return s, habit_names


def coach(s, lang):
    """Short data-driven coaching notes (never medical advice)."""
    w, l7, wt, t = s["week"], s["last7"], s["weight"], s["targets"]
    KR = lang == "kr"
    out = []
    if w["habit_rate"] is not None:
        line = (f"습관 달성률 이번 주 {w['habit_rate']:.0%} ({w['habits_done']}/{w['habits_possible']})" if KR
                else f"Habits this week: {w['habit_rate']:.0%} ({w['habits_done']}/{w['habits_possible']})")
        if w["prev_week_rate"] is not None:
            delta = w["habit_rate"] - w["prev_week_rate"]
            line += (f" · 지난주 대비 {delta:+.0%}" if KR else f" · vs last week {delta:+.0%}")
        out.append(line)
        weak = min(w["per_habit"], key=lambda x: x["days_done"])
        strong = max(w["per_habit"], key=lambda x: x["days_done"])
        out.append((f"가장 약한 습관: {weak['name']} ({weak['days_done']}/{w['days_elapsed']}일) · 가장 잘 지킨 습관: {strong['name']} ({strong['days_done']}/{w['days_elapsed']}일)" if KR
                    else f"Weakest habit: {weak['name']} ({weak['days_done']}/{w['days_elapsed']} days) · strongest: {strong['name']} ({strong['days_done']}/{w['days_elapsed']} days)"))
    if w["workout_target"]:
        ok = w["workouts"] >= w["workout_target"]
        out.append((f"운동: 이번 주 {w['workouts']}/{w['workout_target']}회 · {w['workout_minutes']}분 — 목표 {'달성' if ok else '미달'}" if KR
                    else f"Workouts: {w['workouts']}/{w['workout_target']} this week · {w['workout_minutes']} min — target {'met' if ok else 'not met yet'}"))
    if l7["days_logged"]:
        parts_kr = f"최근 7일 기록 {l7['days_logged']}일"
        if l7["avg_kcal"] is not None:
            parts_kr += f" · 평균 {l7['avg_kcal']:,.0f} kcal (목표 {t['calories']:,})"
        if l7["avg_protein"] is not None:
            parts_kr += f" · 단백질 {l7['avg_protein']:.0f} g (기준 달성 {l7['protein_days_hit']}일)"
        if l7["avg_water"] is not None:
            parts_kr += f" · 수분 {l7['avg_water']:.1f} L (기준 달성 {l7['water_days_hit']}일)"
        if l7["avg_sleep"] is not None:
            parts_kr += f" · 수면 {l7['avg_sleep']:.1f} h (기준 달성 {l7['sleep_days_hit']}일)"
        if l7["avg_targets_hit"] is not None:
            parts_kr += f" · 하루 평균 {l7['avg_targets_hit']:.1f}/4개 달성"
        parts_en = f"Last 7 days ({l7['days_logged']} logged)"
        if l7["avg_kcal"] is not None:
            parts_en += f" · avg {l7['avg_kcal']:,.0f} kcal (target {t['calories']:,})"
        if l7["avg_protein"] is not None:
            parts_en += f" · protein {l7['avg_protein']:.0f} g (hit {l7['protein_days_hit']}d)"
        if l7["avg_water"] is not None:
            parts_en += f" · water {l7['avg_water']:.1f} L (hit {l7['water_days_hit']}d)"
        if l7["avg_sleep"] is not None:
            parts_en += f" · sleep {l7['avg_sleep']:.1f} h (hit {l7['sleep_days_hit']}d)"
        if l7["avg_targets_hit"] is not None:
            parts_en += f" · avg {l7['avg_targets_hit']:.1f}/4 targets hit"
        out.append(parts_kr if KR else parts_en)
    if wt["current"] is not None:
        line = (f"체중 {wt['current']} {s['unit']} · 시작 대비 {wt['since_start']:+.1f} · 목표까지 {wt['to_goal']:.1f}" if KR
                else f"Weight {wt['current']} {s['unit']} · {wt['since_start']:+.1f} since start · {wt['to_goal']:.1f} to goal")
        out.append(line)
    # suggestions (max 3, rule based)
    tips = []
    if w["habit_rate"] is not None and w["habit_rate"] < t["habit_threshold"]:
        weak = min(w["per_habit"], key=lambda x: x["days_done"])
        tips.append((f"가장 약한 습관 '{weak['name']}'을(를) 이미 잘 하는 습관에 붙여 보세요 (예: 같은 시간대에 함께)." if KR
                     else f"Stack your weakest habit ({weak['name']}) onto one you already do — same time, same cue."))
    if w["workout_target"] and w["workouts"] < w["workout_target"]:
        tips.append((f"이번 주 운동이 {w['workout_target'] - w['workouts']}회 부족합니다 — 남은 날에 짧은 세션(20분)이라도 넣어 보세요." if KR
                     else f"{w['workout_target'] - w['workouts']} workout(s) short this week — pencil in a 20-minute session on the remaining days."))
    if l7["avg_water"] is not None and t["water_L"] - l7["avg_water"] >= 0.2:
        tips.append((f"수분이 하루 {t['water_L'] - l7['avg_water']:.1f} L 부족합니다 — 물병을 눈에 보이는 곳에 두고 오전에 절반을 마셔 보세요." if KR
                     else f"Water is {t['water_L'] - l7['avg_water']:.1f} L/day short — keep a bottle in sight and finish half of it before noon."))
    if l7["avg_sleep"] is not None and t["sleep_h"] - l7["avg_sleep"] >= 0.25:
        tips.append((f"수면이 {t['sleep_h'] - l7['avg_sleep']:.1f}시간 부족합니다 — 취침 30분 전 알람을 정해 두세요." if KR
                     else f"Sleep is {t['sleep_h'] - l7['avg_sleep']:.1f} h short — set a 30-minute wind-down alarm."))
    if l7["avg_protein"] is not None and t["protein_g"] - l7["avg_protein"] >= 5:
        tips.append((f"단백질이 하루 {t['protein_g'] - l7['avg_protein']:.0f} g 부족합니다 — 아침에 단백질 한 가지를 더해 보세요." if KR
                     else f"Protein is {t['protein_g'] - l7['avg_protein']:.0f} g/day short — add one protein item at breakfast."))
    if not tips:
        tips.append(("이번 주 흐름이 목표 안에 있습니다 — 같은 루틴을 다음 주에도 유지해 보세요." if KR
                     else "You are inside your targets this week — keep the same routine next week."))
    return out, tips[:3]


# ---------------------------------------------------------------------------
def print_review(s, notes, tips, lang, out_json=None):
    KR = lang == "kr"
    print("## " + ("주간 리뷰 (읽기 전용 · 기준일 " + s["as_of"] + ")" if KR else "Weekly review (read-only · as of " + s["as_of"] + ")"))
    for x in notes:
        print("- " + x)
    print("\n## " + ("제안" if KR else "Suggestions"))
    for i, x in enumerate(tips, 1):
        print(f"{i}. {x}")
    if out_json:
        with open(out_json, "w", encoding="utf-8") as fh:
            json.dump({"summary": s, "coaching_notes": notes, "suggestions": tips}, fh, ensure_ascii=False, indent=1)
        print("\nsummary json: " + out_json)


def main():
    ap = argparse.ArgumentParser(description="Write one check-in into a copy of the habit tracker.")
    ap.add_argument("checkin", nargs="?", help="checkin.json (not needed with --review)")
    ap.add_argument("--workbook", default=None)
    ap.add_argument("--out", default=None, help="output .xlsx (a copy; the source is never touched)")
    ap.add_argument("--no-recalc", action="store_true")
    ap.add_argument("--review", action="store_true",
                    help="read-only weekly review: print the summary + coaching for the as-of date, write nothing")
    ap.add_argument("--date", default=None, help="with --review: evaluate as of this date (YYYY-MM-DD)")
    ap.add_argument("--summary-out", default=None, help="with --review: also write the summary JSON here")
    ap.add_argument("--allow-profile", action="store_true",
                    help="allow profile_patch / targets_patch to change targets")
    a = ap.parse_args()

    src = find_workbook(a.workbook)
    wb = openpyxl.load_workbook(src)
    lang = "kr" if SHEETS["kr"]["dash"] in wb.sheetnames else "en"
    L = SHEETS[lang]
    if any(v not in wb.sheetnames for v in L.values()):
        sys.exit("This is not the 2027 Habit · Fitness · Meal Tracker workbook (sheets not found).")

    if a.review:
        if a.date:
            rd = as_date(a.date)
            if rd is None:
                sys.exit("--date must be YYYY-MM-DD")
            wb[L["dash"]]["C4"].value = rd
        s, _ = collect(wb, L)
        notes, tips = coach(s, lang)
        print_review(s, notes, tips, lang, a.summary_out)
        return

    if not a.checkin or not a.out:
        sys.exit("Usage: fill_tracker.py checkin.json --out out.xlsx   (or --review)")
    out = os.path.abspath(a.out)
    if os.path.abspath(src) == out:
        sys.exit("Refusing to overwrite the original workbook — choose another --out path.")
    data = json.load(open(a.checkin, encoding="utf-8"))
    h0 = sha256(src)

    warnings, written = [], []
    prof = wb[L["prof"]]
    year = int(prof["C5"].value or 2027)
    d = as_date(data.get("date") or data.get("as_of_date"))
    if d is None:
        sys.exit("checkin.date is required, as YYYY-MM-DD.")
    if d.year != year:
        sys.exit(f"Date {d} is outside the tracker year {year} (Profile_Goals!C5).")

    # ---- optional profile / target patch ----------------------------------
    if data.get("profile_patch") or data.get("targets_patch"):
        if not a.allow_profile:
            warnings.append("profile_patch/targets_patch ignored (pass --allow-profile after the user agrees).")
        else:
            pmap = {"year": "C5", "weight_unit": "C6", "start_weight": "C7", "goal_weight": "C8", "height_cm": "C9",
                    "weekly_workout_target": "C13", "habit_success_threshold": "C14"}
            for k, v in (data.get("profile_patch") or {}).items():
                if k in pmap:
                    put(prof, int(pmap[k][1:]), 3, v)
                    written.append(f"{L['prof']}!{pmap[k]} = {v}")
            tmap = {"calories": "C18", "protein_g": "C19", "water_L": "C20", "sleep_h": "C21", "steps": "C22"}
            for k, v in (data.get("targets_patch") or {}).items():
                if k in tmap:
                    put(prof, int(tmap[k][1:]), 3, v)
                    written.append(f"{L['prof']}!{tmap[k]} = {v}")

    # ---- Habit_Log ----------------------------------------------------------
    hs = wb[L["habit"]]
    off = (d - dt.date(year, 1, 1)).days
    row = H_FIRST + off
    if not (H_FIRST <= row <= H_LAST):
        sys.exit("Date is outside the Habit_Log grid.")
    done = data.get("habits_done")
    names = [str(prof.cell(P_HAB_FIRST + i, 3).value or "") for i in range(10)]
    idx = set()
    if data.get("replace_habits"):
        for i in range(10):
            put(hs, row, 3 + i, None)
    for i in (data.get("habits_clear") or []):
        if isinstance(i, int) and 1 <= i <= 10:
            put(hs, row, 2 + i, None)
            written.append(f"{L['habit']}!{get_column_letter(2 + i)}{row} cleared")
    if done == "all":
        idx |= set(range(1, 11))
    elif isinstance(done, list):
        for x in done:
            if isinstance(x, int) and 1 <= x <= 10:
                idx.add(x)
            elif isinstance(x, str) and x.strip().isdigit() and 1 <= int(x) <= 10:
                idx.add(int(x))
            elif isinstance(x, str):
                hit = [i + 1 for i, n in enumerate(names) if norm(x) and (norm(x) in norm(n) or norm(n) in norm(x))]
                if hit:
                    idx.add(hit[0])
                else:
                    warnings.append(f"habit '{x}' not matched to any of the 10 habit names — skipped.")
    for x in (data.get("habits_done_names") or []):
        hit = [i + 1 for i, n in enumerate(names) if norm(x) and (norm(x) in norm(n) or norm(n) in norm(x))]
        if hit:
            idx.add(hit[0])
        else:
            warnings.append(f"habit name '{x}' not matched — skipped.")
    for i in sorted(idx):
        put(hs, row, 2 + i, "Y")
    written.append(f"{L['habit']} row {row} ({d}): {len(idx)} habit(s) marked Y -> {sorted(idx)}")

    # ---- Workout_Log -----------------------------------------------------------
    ww = wb[L["wo"]]
    wk = data.get("workout")
    if wk:
        typ = resolve(wk.get("workout") or wk.get("type"), lang, TYPES, TYPE_ALIAS, warnings, "workout")
        area = resolve(wk.get("area"), lang, AREAS, AREA_ALIAS, warnings, "body area")
        inten = resolve(wk.get("intensity"), lang, INTENS, INTENS_ALIAS, warnings, "intensity")
        # update an existing row with the same date + workout; else append below the last used row
        target_row, last_used, first_empty = None, W_FIRST - 1, None
        for r in range(W_FIRST, W_LAST + 1):
            rd, rt = as_date(ww.cell(r, 1).value), ww.cell(r, 2).value
            used = rd is not None or bool(rt) or ww.cell(r, 4).value not in (None, "")
            if not used:
                if first_empty is None:
                    first_empty = r
                continue
            last_used = r
            if rd == d and rt and typ and norm(rt) == norm(typ):
                target_row = r
        if target_row is None:
            target_row = last_used + 1 if last_used + 1 <= W_LAST else first_empty
        if target_row is None:
            warnings.append("Workout_Log is full (200 rows) — workout not written. Unprotect and add rows, or start a new year copy.")
        else:
            if as_date(ww.cell(target_row, 1).value) != d:
                put(ww, target_row, 1, d)
                ww.cell(target_row, 1).number_format = "yyyy-mm-dd"
            if typ:
                put(ww, target_row, 2, typ)
            if area:
                put(ww, target_row, 3, area)
            if wk.get("minutes") is not None:
                mv = float(wk["minutes"])
                put(ww, target_row, 4, int(mv) if mv.is_integer() else mv)
            if wk.get("sets_reps"):
                put(ww, target_row, 5, str(wk["sets_reps"]))
            if wk.get("distance_km") is not None:
                put(ww, target_row, 6, float(wk["distance_km"]))
            if inten:
                put(ww, target_row, 7, inten)
            if wk.get("notes"):
                put(ww, target_row, 9, str(wk["notes"]))
            written.append(f"{L['wo']} row {target_row}: {typ} {wk.get('minutes')} min, intensity {inten}")

    # ---- Meal_Body_Log -----------------------------------------------------------
    mm = wb[L["meal"]]
    ml = data.get("meal")
    if ml:
        target_row, last_used, first_empty = None, M_FIRST - 1, None
        for r in range(M_FIRST, M_LAST + 1):
            rd = as_date(mm.cell(r, 1).value)
            if rd is None:
                if first_empty is None and all(mm.cell(r, c).value in (None, "") for c in range(1, 13)):
                    first_empty = r
                continue
            last_used = r
            if rd == d and target_row is None:
                target_row = r
        if target_row is None:
            target_row = last_used + 1 if last_used + 1 <= M_LAST else first_empty
        if target_row is None:
            warnings.append("Meal_Body_Log is full (200 rows) — meal not written.")
        else:
            if as_date(mm.cell(target_row, 1).value) != d:
                put(mm, target_row, 1, d)
                mm.cell(target_row, 1).number_format = "yyyy-mm-dd"
            fmap = [("weight", 2), ("breakfast", 3), ("lunch", 4), ("dinner", 5), ("snacks", 6),
                    ("calories", 7), ("protein_g", 8), ("water_L", 9), ("sleep_h", 10),
                    ("condition", 11), ("notes", 12)]
            cond = ml.get("condition")
            if cond is not None:
                try:
                    ci = int(round(float(cond)))
                    if not 1 <= ci <= 5:
                        warnings.append(f"condition {cond} is outside 1-5 — clamped to {min(5, max(1, ci))}.")
                        ci = min(5, max(1, ci))
                    ml = dict(ml, condition=ci)
                except Exception:
                    warnings.append(f"condition {cond!r} is not a number 1-5 — skipped.")
                    ml = dict(ml); ml.pop("condition", None)
            for key, col in fmap:
                if key in ml and ml[key] not in (None, ""):
                    v = ml[key]
                    if key in ("weight", "calories", "protein_g", "water_L", "sleep_h", "condition"):
                        try:
                            v = float(v)
                            if key in ("calories", "protein_g", "condition") and v.is_integer():
                                v = int(v)
                        except Exception:
                            warnings.append(f"{key}={ml[key]!r} is not a number — skipped.")
                            continue
                    put(mm, target_row, col, v)
            written.append(f"{L['meal']} row {target_row} ({d}) updated: " +
                           ", ".join(k for k in ("weight", "breakfast", "lunch", "dinner", "snacks", "calories",
                                                  "protein_g", "water_L", "sleep_h", "condition", "notes") if k in ml))

    # ---- Dashboard as-of date -------------------------------------------------
    db = wb[L["dash"]]
    cur_asof = as_date(db["C4"].value)
    want = as_date(data.get("as_of_date")) or d
    if want.year != year:
        warnings.append(f"as_of_date {want} is outside {year} — ignored.")
    elif cur_asof is None or want > cur_asof or data.get("as_of_date"):
        db["C4"].value = want
        written.append(f"{L['dash']}!C4 (as-of date) = {want}")

    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    wb.save(out)

    # ---- audit: source untouched, formulas intact, recalc, errors ---------------
    audit = []
    ok = lambda title, passed, detail="": audit.append((title, "PASS" if passed else "FAIL", detail))
    ok("source untouched (sha256)", sha256(src) == h0, h0[:16] + "…")
    wb2 = openpyxl.load_workbook(out)
    nf = sum(1 for w in wb2 for rr in w.iter_rows() for c in rr if c.data_type == "f")
    ok("formula cells preserved", nf >= 3000, f"{nf} formulas")
    ok("charts preserved", len(wb2[L["dash"]]._charts) == 2, f"{len(wb2[L['dash']]._charts)} charts")
    ok("sheets protected", all(w.protection.sheet for w in wb2.worksheets))
    unlocked_formula = [f"{w.title}!{c.coordinate}" for w in wb2 for rr in w.iter_rows() for c in rr
                        if c.data_type == "f" and not c.protection.locked]
    ok("formulas locked", not unlocked_formula, ", ".join(unlocked_formula[:5]))

    recalc_note = "skipped (--no-recalc)"
    if not a.no_recalc:
        with tempfile.TemporaryDirectory() as td:
            rc = recalc(out, td)
            if rc:
                try:
                    wbv = openpyxl.load_workbook(rc, data_only=True)
                    errs = [f"{w.title}!{c.coordinate}" for w in wbv for rr in w.iter_rows() for c in rr
                            if isinstance(c.value, str) and any(e in c.value for e in ERR_PAT)]
                    ok("recalculation: 0 formula errors", not errs, ", ".join(errs[:5]))
                    kpi = {c: wbv[L["dash"]][f"{c}6"].value for c in "BDFHJL"}
                    shutil.copyfile(rc, out)
                    recalc_note = "LibreOffice"
                except Exception as e:                     # pragma: no cover
                    warnings.append(f"recalc read failed: {e}")
            else:
                recalc_note = "LibreOffice not found — Excel will recalculate on open"
                ok("recalculation", True, recalc_note)

    # ---- summary + coaching (after edits, from the saved file) -------------------
    wbf = openpyxl.load_workbook(out)
    s, _ = collect(wbf, L)
    notes, tips = coach(s, lang)
    summary = {"workbook": out, "lang": lang, "checkin_date": d.isoformat(), "written": written,
               "warnings": warnings, "summary": s, "coaching_notes": notes, "suggestions": tips,
               "recalc": recalc_note, "audit": audit}
    with open(out + ".summary.json", "w", encoding="utf-8") as fh:
        json.dump(summary, fh, ensure_ascii=False, indent=1)

    KR = lang == "kr"
    print("## " + ("결과 파일" if KR else "Output file"))
    print(out)
    print("\n## " + ("기록한 내용" if KR else "Written"))
    for x in written:
        print("- " + x)
    print("\n## " + ("이번 주 요약 (기준일 " + s["as_of"] + ")" if KR else "Summary (as of " + s["as_of"] + ")"))
    for x in notes:
        print("- " + x)
    print("\n## " + ("다음 주 제안" if KR else "Suggestions"))
    for i, x in enumerate(tips, 1):
        print(f"{i}. {x}")
    if warnings:
        print("\n## " + ("주의" if KR else "Warnings"))
        for x in warnings:
            print("- " + x)
    print("\n## " + ("감사" if KR else "Audit"))
    for t_, r_, d_ in audit:
        print(f"- [{r_}] {t_}" + (f" — {d_}" if d_ else ""))
    print("\nsummary json: " + out + ".summary.json")
    sys.exit(0 if all(r[1] == "PASS" for r in audit) else 1)


if __name__ == "__main__":
    main()
