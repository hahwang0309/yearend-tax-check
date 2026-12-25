#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fill_budget.py — write classified transactions / subscriptions / income into the
2027 Budget & Subscription Tracker workbook, touching ONLY unlocked (yellow) cells.

usage:
  python3 scripts/fill_budget.py data.json --workbook copy.xlsx --out filled.xlsx
  python3 scripts/fill_budget.py data.json --lang en --out filled.xlsx      (uses the bundled asset)
  python3 scripts/fill_budget.py data.json --workbook copy.xlsx --out filled.xlsx --report report.json

data.json
{
  "setup": {"year": 2027, "currency": "USD", "monthly_income_goal": 5200,
            "savings_goal_pct": 20, "reporting_month": "January"},
  "income": [{"month": 1, "amount": 5200}],
  "transactions": [{"date": "2027-01-04", "item": "Trader Joe's", "category": "Groceries",
                    "payment_method": "Debit Card", "amount": 118.40,
                    "fixed_or_variable": "Variable", "notes": "", "source": "card.csv:12"}],
  "subscriptions": [{"service": "Netflix", "category": "Streaming", "billing_cycle": "Monthly",
                     "amount": 15.49, "next_payment_date": "2027-01-05", "auto_renew": "Yes",
                     "status": "Keep", "source": "netflix receipt"}]
}

Both language editions are supported (EN / KR). Category, payment method and other picklists are
resolved against the workbook's own dropdown lists; the other language's label is accepted too
(e.g. "식료품" for an EN workbook, "Groceries" for a KR workbook).
"""
import argparse
import datetime as dt
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
REF_DIRS = [os.path.join(HERE, "..", "references"), os.path.join(HERE, ".."), os.path.join(HERE, "..", "..")]

EN_SHEETS = {"dash": "Dashboard", "setup": "Budget_Setup", "tx": "Transactions",
             "sub": "Subscriptions", "sum": "Monthly_Summary", "guide": "User_Guide"}
KR_SHEETS = {"dash": "대시보드", "setup": "예산설정", "tx": "거래내역",
             "sub": "구독관리", "sum": "월별요약", "guide": "사용가이드"}
ASSETS = {"en": "2027_Personal_Budget_Subscription_Tracker_EN.xlsx",
          "kr": "2027_가계부_구독고정지출_트래커_KR.xlsx"}

TX_FIRST, TX_LAST = 6, 305
SB_FIRST, SB_LAST = 6, 65
SUM_FIRST = 15                      # Monthly_Summary January row
DEFAULTS = {
    "en": {"cats": ["Housing", "Utilities", "Groceries", "Dining & Cafes", "Transport", "Health & Fitness",
                    "Insurance", "Shopping", "Entertainment", "Education", "Personal Care", "Other"],
           "pay": ["Credit Card", "Debit Card", "Bank Transfer", "Auto-pay", "Mobile Pay", "Cash", "Other"],
           "fixed": ["Fixed", "Variable"],
           "subcats": ["Streaming", "Music", "Cloud", "AI & Productivity", "Software", "Fitness & Health",
                       "News & Reading", "Shopping", "Finance", "Other"],
           "cycles": ["Monthly", "Quarterly", "Annual"], "yesno": ["Yes", "No"],
           "status": ["Keep", "Review", "Cancel"],
           "months": ["January", "February", "March", "April", "May", "June", "July", "August",
                      "September", "October", "November", "December"]},
    "kr": {"cats": ["주거", "공과금", "식료품", "외식·카페", "교통", "건강·운동",
                    "보험", "쇼핑", "여가·문화", "교육", "생활·미용", "기타"],
           "pay": ["신용카드", "체크카드", "계좌이체", "자동이체", "간편결제", "현금", "기타"],
           "fixed": ["고정", "변동"],
           "subcats": ["스트리밍", "음악", "클라우드", "AI·생산성", "소프트웨어", "운동·건강",
                       "뉴스·구독", "쇼핑", "금융", "기타"],
           "cycles": ["월간", "분기", "연간"], "yesno": ["예", "아니오"],
           "status": ["유지", "검토", "해지"],
           "months": ["1월", "2월", "3월", "4월", "5월", "6월", "7월", "8월", "9월", "10월", "11월", "12월"]},
}


def sha256(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def mask(text):
    """Hide card / account numbers in free-text notes."""
    s = "" if text is None else str(text)
    new = re.sub(r"\b\d{4}[ -]?\d{4}[ -]?\d{4}[ -]?\d{4}\b", "card ••••", s)
    new = re.sub(r"(?<!\d)(?:[\d][ -]?){11,18}\d(?!\d)", "acct ••••", new)
    new = re.sub(r"\b\d{6}-[1-8]\d{6}\b", "[masked ID]", new)
    return new, new != s


def load_schema(lang):
    for d in REF_DIRS:
        for name in (f"workbook_schema_{lang}.json", "workbook_schema.json"):
            p = os.path.join(d, name)
            if os.path.exists(p):
                try:
                    data = json.load(open(p, encoding="utf-8"))
                except Exception:
                    continue
                if "editions" in data:
                    return data["editions"][lang]
                if data.get("language") == lang:
                    return data
    return None


class Ctx:
    def __init__(self, wb, lang, schema):
        self.wb = wb
        self.lang = lang
        self.S = EN_SHEETS if lang == "en" else KR_SHEETS
        d = DEFAULTS[lang].copy()
        if schema:
            dd = schema.get("dropdowns", {})
            d["cats"] = dd.get("category", d["cats"])
            d["pay"] = dd.get("payment_method", d["pay"])
            d["fixed"] = dd.get("fixed_or_variable", d["fixed"])
            d["subcats"] = dd.get("subscription_category", d["subcats"])
            d["cycles"] = dd.get("billing_cycle", d["cycles"])
            d["yesno"] = dd.get("auto_renew", d["yesno"])
            d["status"] = dd.get("status", d["status"])
            d["months"] = dd.get("reporting_month", d["months"])
        self.L = d
        self.bi = (schema or {}).get("bilingual", {})
        self.samples_tx = [tuple(str(x) for x in r) for r in
                           (schema or {}).get("sheets", {}).get("transactions", {}).get("sample_rows", [])]
        self.samples_sb = [tuple(str(x) for x in r) for r in
                           (schema or {}).get("sheets", {}).get("subscriptions", {}).get("sample_rows", [])]

    def resolve(self, value, allowed, bi_key):
        """Match value against the language's picklist, also accepting the other language's label."""
        if value is None:
            return None
        v = str(value).strip()
        for a in allowed:
            if v.lower() == str(a).lower():
                return a
        for pair in self.bi.get(bi_key, []):
            if v.lower() in (pair[0].lower(), pair[1].lower()):
                hit = [x for x in pair if x in allowed]
                if hit:
                    return hit[0]
        return None


def read_block(ws, r1, r2, cols):
    out = []
    for r in range(r1, r2 + 1):
        out.append(tuple(ws[f"{c}{r}"].value for c in cols))
    return out


def as_str_tuple(rows):
    res = []
    for r in rows:
        rr = []
        for v in r:
            if isinstance(v, (dt.datetime, dt.date)):
                rr.append(v.strftime("%Y-%m-%d"))
            elif isinstance(v, float) and v.is_integer():
                rr.append(str(int(v)))
            elif v is None:
                rr.append("")
            else:
                rr.append(str(v))
        res.append(tuple(rr))
    return res


def parse_date(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return dt.date(v.year, v.month, v.day)
    try:
        return dt.datetime.strptime(str(v).strip()[:10], "%Y-%m-%d").date()
    except Exception:
        return None


def month_number(v, months):
    """1..12 from 1, '2027-01', 'January', '1월'."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)) and 1 <= v <= 12:
        return int(v)
    s = str(v).strip()
    if re.fullmatch(r"\d{1,2}", s) and 1 <= int(s) <= 12:
        return int(s)
    m = re.match(r"^\d{4}[-/.](\d{1,2})", s)
    if m and 1 <= int(m.group(1)) <= 12:
        return int(m.group(1))
    for i, name in enumerate(months, 1):
        if s.lower() == str(name).lower():
            return i
    return None


def recalc_with_soffice(path, tmp):
    exe = shutil.which("soffice") or shutil.which("libreoffice") or os.environ.get("SOFFICE")
    if not exe or not os.path.exists(exe):
        return None
    outdir = os.path.join(tmp, "lo_out")
    os.makedirs(outdir, exist_ok=True)
    try:
        subprocess.run([exe, f"-env:UserInstallation=file://{tmp}/lo_prof", "--headless", "--norestore",
                        "--convert-to", "xlsx", "--outdir", outdir, path],
                       capture_output=True, timeout=240)
    except Exception:
        return None
    res = os.path.join(outdir, os.path.basename(path))
    return res if os.path.exists(res) else None


def main():
    ap = argparse.ArgumentParser(description="Fill the 2027 Budget & Subscription Tracker (yellow cells only).")
    ap.add_argument("data", help="data.json (see docstring)")
    ap.add_argument("--workbook", help="copy of the workbook to fill (default: bundled asset of --lang)")
    ap.add_argument("--out", required=True, help="path of the filled workbook to write")
    ap.add_argument("--lang", choices=["en", "kr"], default=None, help="edition (auto-detected from --workbook)")
    ap.add_argument("--report", help="optional path for the JSON report")
    ap.add_argument("--overwrite", action="store_true", help="allow replacing an existing --out file")
    a = ap.parse_args()

    out_path = os.path.abspath(a.out)
    if os.path.exists(out_path) and not a.overwrite:
        sys.exit(f"refusing to overwrite an existing file: {out_path} (use --overwrite or a new name)")
    if a.workbook:
        src = os.path.abspath(a.workbook)
    else:
        lang = a.lang or "en"
        src = os.path.abspath(os.path.join(HERE, "..", "assets", ASSETS[lang]))
    if not os.path.exists(src):
        sys.exit(f"workbook not found: {src}")
    if os.path.abspath(src) == out_path:
        sys.exit("--out must be a different file from --workbook (never overwrite the original)")

    data = json.load(open(a.data, encoding="utf-8"))
    wb = openpyxl.load_workbook(src)
    wb_kr = "거래내역" in wb.sheetnames
    lang = "kr" if wb_kr else "en"
    if a.lang and a.lang != lang:
        sys.exit(f"the workbook is the {lang} edition, not {a.lang}")
    schema = load_schema(lang)
    cx = Ctx(wb, lang, schema)
    S = cx.S
    ws_tx, ws_sb, ws_sm, ws_st = wb[S["tx"]], wb[S["sub"]], wb[S["sum"]], wb[S["setup"]]

    report = {"workbook_in": src, "workbook_out": out_path, "language": lang,
              "written": {"setup": 0, "income": 0, "transactions": 0, "subscriptions": 0},
              "skipped": [], "warnings": [], "audit": {}}
    warnings, skipped = report["warnings"], report["skipped"]

    # ---------- formula snapshot (must stay identical) ----------
    formulas_before = {(w.title, c.coordinate): c.value for w in wb for row in w.iter_rows()
                       for c in row if isinstance(c.value, str) and c.value.startswith("=")}
    n_formulas_before = len(formulas_before)

    def unlocked(ws, coord):
        return not bool(ws[coord].protection.locked)

    def write(ws, coord, value, kind):
        if not unlocked(ws, coord):
            skipped.append({"where": f"{ws.title}!{coord}", "reason": "cell is locked — not written"})
            return False
        ws[coord] = value
        report["written"][kind] += 1
        return True

    # ---------- 1) setup overrides ----------
    st = data.get("setup") or {}
    if "year" in st:
        try:
            write(ws_st, "B5", int(st["year"]), "setup")
        except Exception:
            skipped.append({"where": f"{S['setup']}!B5", "reason": "year is not a number"})
    if "currency" in st:
        cur = str(st["currency"]).strip().upper()
        if cur in ("USD", "KRW", "EUR", "GBP", "JPY", "CAD", "AUD"):
            write(ws_st, "B6", cur, "setup")
        else:
            skipped.append({"where": f"{S['setup']}!B6", "reason": f"currency not in list: {cur}"})
    if "monthly_income_goal" in st:
        if isnum(st["monthly_income_goal"]):
            write(ws_st, "B7", st["monthly_income_goal"], "setup")
        else:
            skipped.append({"where": f"{S['setup']}!B7", "reason": "monthly_income_goal is not a number"})
    if "savings_goal_pct" in st:
        g = st["savings_goal_pct"]
        if isnum(g):
            if g > 1:
                g = g / 100.0
            if 0 <= g <= 1:
                write(ws_st, "B8", g, "setup")
            else:
                skipped.append({"where": f"{S['setup']}!B8", "reason": "savings_goal_pct out of range"})
    if "reporting_month" in st:
        m = month_number(st["reporting_month"], cx.L["months"])
        if m:
            write(ws_st, "B9", cx.L["months"][m - 1], "setup")
        else:
            skipped.append({"where": f"{S['setup']}!B9", "reason": "reporting_month not recognised"})

    plan_year = ws_st["B5"].value

    # ---------- 2) clear shipped sample rows if they are untouched ----------
    tx_block = read_block(ws_tx, TX_FIRST, TX_FIRST + max(0, len(cx.samples_tx) - 1), "ABCDEFG")
    tx_has_rows = any(any(v not in (None, "") for v in row) for row in tx_block)
    tx_is_sample = bool(cx.samples_tx) and as_str_tuple(tx_block) == cx.samples_tx
    tx_mixed = False
    if tx_has_rows and not tx_is_sample:
        # data below the sample region alongside samples = mixed
        below = read_block(ws_tx, TX_FIRST + len(cx.samples_tx), TX_LAST, "A")
        if any(v[0] not in (None, "") for v in below):
            # is the top block a sample block?
            head = read_block(ws_tx, TX_FIRST, TX_FIRST + len(cx.samples_tx) - 1, "ABCDEFG")
            if bool(cx.samples_tx) and as_str_tuple(head) == cx.samples_tx:
                tx_mixed = True
    if tx_mixed:
        sys.exit("Transactions: the shipped sample rows (6-25) are still present together with real rows. "
                 "Clear rows 6-25 first or work on a fresh copy.")
    if tx_is_sample:
        for r in range(TX_FIRST, TX_FIRST + len(cx.samples_tx)):
            for c in "ABCDEFG":
                ws_tx[f"{c}{r}"].value = None
    # first free row
    tx_next = TX_FIRST
    for r in range(TX_FIRST, TX_LAST + 1):
        if ws_tx[f"A{r}"].value not in (None, ""):
            tx_next = r + 1
    existing_tx = {}
    for r in range(TX_FIRST, tx_next):
        d = parse_date(ws_tx[f"A{r}"].value)
        if d:
            key = (d.isoformat(), str(ws_tx[f"B{r}"].value or "").strip().lower(), round(float(ws_tx[f"E{r}"].value or 0), 2))
            existing_tx[key] = r

    sb_block = read_block(ws_sb, SB_FIRST, SB_FIRST + max(0, len(cx.samples_sb) - 1), "ABCDGHI")
    sb_has_rows = any(any(v not in (None, "") for v in row) for row in sb_block)
    sb_is_sample = bool(cx.samples_sb) and as_str_tuple(sb_block) == cx.samples_sb
    if sb_has_rows and not sb_is_sample:
        below = read_block(ws_sb, SB_FIRST + len(cx.samples_sb), SB_LAST, "A")
        head = read_block(ws_sb, SB_FIRST, SB_FIRST + len(cx.samples_sb) - 1, "ABCDGHI")
        if (any(v[0] not in (None, "") for v in below)
                and bool(cx.samples_sb) and as_str_tuple(head) == cx.samples_sb):
            sys.exit("Subscriptions: the shipped sample rows (6-15) are still present together with real rows. "
                     "Clear rows 6-15 first or work on a fresh copy.")
    if sb_is_sample:
        for r in range(SB_FIRST, SB_FIRST + len(cx.samples_sb)):
            for c in "ABCDGHI":
                ws_sb[f"{c}{r}"].value = None
    sb_next = SB_FIRST
    for r in range(SB_FIRST, SB_LAST + 1):
        if ws_sb[f"A{r}"].value not in (None, ""):
            sb_next = r + 1
    existing_sb = {}
    for r in range(SB_FIRST, sb_next):
        nm = str(ws_sb[f"A{r}"].value or "").strip().lower()
        if nm:
            existing_sb[(nm, round(float(ws_sb[f"D{r}"].value or 0), 2))] = r

    # ---------- 3) transactions ----------
    txs = data.get("transactions") or []
    t_written_total = 0.0
    for i, row in enumerate(txs):
        src_ref = row.get("source", f"transactions[{i}]")
        if row.get("hold"):
            skipped.append({"where": f"{S['tx']} row {tx_next}", "source": src_ref,
                            "reason": f"HOLD: {row['hold']} {row.get('question', '')}".strip()})
            continue
        d = parse_date(row.get("date"))
        if not d:
            skipped.append({"where": src_ref, "reason": "NEEDS_REVIEW: date missing or not YYYY-MM-DD"})
            continue
        if plan_year and d.year != int(plan_year):
            skipped.append({"where": src_ref, "reason": f"FY_MISMATCH: {d.isoformat()} is outside plan year {plan_year} "
                                                        f"(change the plan year in {S['setup']}!B5 or fix the date)"})
            continue
        cat = cx.resolve(row.get("category"), cx.L["cats"], "category")
        if not cat:
            skipped.append({"where": src_ref, "reason": f"NEEDS_REVIEW: unknown category '{row.get('category')}'. "
                                                        f"Use one of: {', '.join(cx.L['cats'])}"})
            continue
        pay = cx.resolve(row.get("payment_method") or row.get("payment"), cx.L["pay"], "payment_method")
        if not pay:
            skipped.append({"where": src_ref, "reason": f"NEEDS_REVIEW: unknown payment method '{row.get('payment_method')}'. "
                                                        f"Use one of: {', '.join(cx.L['pay'])}"})
            continue
        fv = cx.resolve(row.get("fixed_or_variable") or row.get("type"), cx.L["fixed"], "fixed_or_variable")
        if not fv:
            skipped.append({"where": src_ref, "reason": f"NEEDS_REVIEW: fixed_or_variable must be one of: {', '.join(cx.L['fixed'])}"})
            continue
        amt = row.get("amount")
        if not isnum(amt) or amt == 0:
            skipped.append({"where": src_ref, "reason": "NEEDS_REVIEW: amount missing or zero"})
            continue
        if amt < 0:
            warnings.append(f"{src_ref}: negative amount {amt} kept as a refund.")
        note, hit = mask(row.get("notes", ""))
        item = str(row.get("item") or "").strip()
        item, hit2 = mask(item)
        if hit or hit2:
            warnings.append(f"{src_ref}: a card / account number in the description was masked.")
        if not item:
            skipped.append({"where": src_ref, "reason": "NEEDS_REVIEW: item is empty"})
            continue
        key = (d.isoformat(), item.lower(), round(float(amt), 2))
        if key in existing_tx:
            skipped.append({"where": src_ref, "reason": f"DUPLICATE of {S['tx']} row {existing_tx[key]} — skipped"})
            continue
        if tx_next > TX_LAST:
            skipped.append({"where": src_ref, "reason": f"{S['tx']} is full ({TX_LAST - TX_FIRST + 1} rows)"})
            continue
        if write(ws_tx, f"A{tx_next}", d, "transactions"):
            ws_tx[f"A{tx_next}"].number_format = "yyyy-mm-dd"
            ws_tx[f"B{tx_next}"] = item
            ws_tx[f"C{tx_next}"] = cat
            ws_tx[f"D{tx_next}"] = pay
            ws_tx[f"E{tx_next}"] = float(amt)
            ws_tx[f"F{tx_next}"] = fv
            ws_tx[f"G{tx_next}"] = note
            existing_tx[key] = tx_next
            t_written_total += float(amt)
            tx_next += 1

    # ---------- 4) subscriptions ----------
    subs = data.get("subscriptions") or []
    for i, row in enumerate(subs):
        src_ref = row.get("source", f"subscriptions[{i}]")
        if row.get("hold"):
            skipped.append({"where": src_ref, "reason": f"HOLD: {row['hold']} {row.get('question', '')}".strip()})
            continue
        name = str(row.get("service") or row.get("name") or "").strip()
        if not name:
            skipped.append({"where": src_ref, "reason": "NEEDS_REVIEW: service name is empty"})
            continue
        cat = cx.resolve(row.get("category"), cx.L["subcats"], "subscription_category")
        if not cat:
            skipped.append({"where": src_ref, "reason": f"NEEDS_REVIEW: unknown subscription category '{row.get('category')}'. "
                                                        f"Use one of: {', '.join(cx.L['subcats'])}"})
            continue
        cyc = cx.resolve(row.get("billing_cycle") or row.get("cycle"), cx.L["cycles"], "billing_cycle")
        if not cyc:
            skipped.append({"where": src_ref, "reason": f"NEEDS_REVIEW: billing_cycle must be one of: {', '.join(cx.L['cycles'])}"})
            continue
        amt = row.get("amount")
        if not isnum(amt) or amt <= 0:
            skipped.append({"where": src_ref, "reason": "NEEDS_REVIEW: amount missing or not positive"})
            continue
        nxt = row.get("next_payment_date") or row.get("next_payment")
        nd = None
        if nxt not in (None, ""):
            nd = parse_date(nxt)
            if not nd:
                skipped.append({"where": src_ref, "reason": "NEEDS_REVIEW: next_payment_date not YYYY-MM-DD"})
                continue
        ar = cx.resolve(row.get("auto_renew"), cx.L["yesno"], "auto_renew")
        if not ar:
            skipped.append({"where": src_ref, "reason": f"NEEDS_REVIEW: auto_renew must be one of: {', '.join(cx.L['yesno'])}"})
            continue
        stt = cx.resolve(row.get("status"), cx.L["status"], "status")
        if not stt:
            skipped.append({"where": src_ref, "reason": f"NEEDS_REVIEW: status must be one of: {', '.join(cx.L['status'])}"})
            continue
        key = (name.lower(), round(float(amt), 2))
        if key in existing_sb:
            skipped.append({"where": src_ref, "reason": f"DUPLICATE of {S['sub']} row {existing_sb[key]} — skipped"})
            continue
        if sb_next > SB_LAST:
            skipped.append({"where": src_ref, "reason": f"{S['sub']} is full ({SB_LAST - SB_FIRST + 1} rows)"})
            continue
        if write(ws_sb, f"A{sb_next}", name, "subscriptions"):
            ws_sb[f"B{sb_next}"] = cat
            ws_sb[f"C{sb_next}"] = cyc
            ws_sb[f"D{sb_next}"] = float(amt)
            if nd:
                ws_sb[f"G{sb_next}"] = nd
                ws_sb[f"G{sb_next}"].number_format = "yyyy-mm-dd"
            ws_sb[f"H{sb_next}"] = ar
            ws_sb[f"I{sb_next}"] = stt
            existing_sb[key] = sb_next
            sb_next += 1

    # ---------- 5) monthly income ----------
    inc = data.get("income") or []
    for i, row in enumerate(inc):
        src_ref = row.get("source", f"income[{i}]")
        if row.get("hold"):
            skipped.append({"where": src_ref, "reason": f"HOLD: {row['hold']}"})
            continue
        m = month_number(row.get("month"), cx.L["months"])
        amt = row.get("amount")
        if not m:
            skipped.append({"where": src_ref, "reason": "NEEDS_REVIEW: month not recognised (1-12, YYYY-MM, or month name)"})
            continue
        if not isnum(amt):
            skipped.append({"where": src_ref, "reason": "NEEDS_REVIEW: income amount is not a number"})
            continue
        cell = f"B{SUM_FIRST + m - 1}"
        cur = ws_sm[cell].value
        # the shipped January income sample equals the income goal — clear it if it is untouched
        if cur not in (None, "") and m == 1 and isnum(cur) and cur == ws_st["B7"].value:
            ws_sm[cell].value = None
            cur = None
        if cur not in (None, "") and cur != amt:
            warnings.append(f"{src_ref}: {S['sum']}!{cell} already held {cur}; replaced with {amt}.")
        if write(ws_sm, cell, float(amt), "income"):
            pass
    jan = ws_sm[f"B{SUM_FIRST}"].value
    if isnum(jan) and isnum(ws_st["B7"].value) and jan == ws_st["B7"].value and not any(
            month_number(r.get("month"), cx.L["months"]) == 1 for r in inc):
        warnings.append(f"{S['sum']}!B{SUM_FIRST} still holds the sample January income (equal to the income goal). "
                        f"Clear it or include January in income[].")

    # ---------- 6) audit ----------
    formulas_after = {(w.title, c.coordinate): c.value for w in wb for row in w.iter_rows()
                      for c in row if isinstance(c.value, str) and c.value.startswith("=")}
    modified = [k for k, v in formulas_after.items() if k not in formulas_before or formulas_before[k] != v]
    report["audit"] = {
        "formula_cells_before": n_formulas_before,
        "formula_cells_after": len(formulas_after),
        "formula_cells_modified": len(modified),
        "modified_formula_samples": [f"{k[0]}!{k[1]}" for k in modified[:10]],
        "all_formulas_locked": all(bool(c.protection.locked) for w in wb for row in w.iter_rows()
                                   for c in row if isinstance(c.value, str) and c.value.startswith("=")),
        "sheet_protection_intact": all(bool(w.protection.sheet) for w in wb.worksheets),
    }

    # ---------- 7) preview totals (python-side mirror of the formulas) ----------
    tx_rows = []
    for r in range(TX_FIRST, tx_next):
        if ws_tx[f"A{r}"].value not in (None, ""):
            tx_rows.append((ws_tx[f"A{r}"].value, ws_tx[f"E{r}"].value or 0))
    sb_rows = []
    for r in range(SB_FIRST, sb_next):
        if ws_sb[f"A{r}"].value not in (None, ""):
            sb_rows.append((ws_sb[f"C{r}"].value, ws_sb[f"D{r}"].value or 0, ws_sb[f"I{r}"].value))
    cyc_m, cyc_q, cyc_a = cx.L["cycles"]
    cancel_w, review_w = cx.L["status"][2], cx.L["status"][1]
    active_m = 0.0
    save_y = 0.0
    for cyc, amt, stt in sb_rows:
        factor = 1 if cyc == cyc_m else (1 / 3 if cyc == cyc_q else 1 / 12)
        m = amt * factor
        if stt != cancel_w:
            active_m += m
        if stt in (cancel_w, review_w):
            save_y += m * 12
    report["preview_totals"] = {
        "transactions_rows_total": len(tx_rows),
        "transactions_total": round(sum(v for _, v in tx_rows), 2),
        "subscriptions_rows_total": len(sb_rows),
        "active_subscriptions_monthly": round(active_m, 2),
        "active_subscriptions_annual": round(active_m * 12, 2),
        "savings_if_cancelled_annual": round(save_y, 2),
        "note": "mirror of the workbook formulas from the rows now in the file — open the workbook to recalc and confirm.",
    }
    report["counts_after"] = {"transactions": len(tx_rows), "subscriptions": len(sb_rows)}

    wb.save(out_path)
    report["out_sha256"] = sha256(out_path)
    report["out_bytes"] = os.path.getsize(out_path)

    # optional: LibreOffice recalculation to confirm and read the live KPI values
    with tempfile.TemporaryDirectory() as tmp:
        rc = recalc_with_soffice(out_path, tmp)
        if rc:
            try:
                w2 = openpyxl.load_workbook(rc, data_only=True)
                d2 = w2[S["dash"]]
                report["recalc_kpi"] = {"monthly_income": d2["A5"].value, "monthly_spend": d2["C5"].value,
                                        "net_savings": d2["E5"].value, "savings_rate": d2["G5"].value,
                                        "monthly_subscriptions": d2["I5"].value, "annual_subscription_leak": d2["K5"].value}
                errs = []
                for w in w2.worksheets:
                    for row in w.iter_rows():
                        for c in row:
                            if isinstance(c.value, str) and c.value.startswith("#"):
                                errs.append(f"{w.title}!{c.coordinate}={c.value}")
                report["recalc_errors"] = errs[:20]
            except Exception as e:  # pragma: no cover
                report["recalc_error"] = str(e)
        else:
            report["recalc"] = "skipped (LibreOffice not found) — open the workbook in Excel to recalculate."

    text = json.dumps(report, ensure_ascii=False, indent=1)
    if a.report:
        open(a.report, "w", encoding="utf-8").write(text)
    print(text)
    ok = (report["audit"]["formula_cells_modified"] == 0 and report["audit"]["sheet_protection_intact"]
          and report["audit"]["all_formulas_locked"])
    if not ok:
        print("AUDIT FAILED — see audit above", file=sys.stderr)
        sys.exit(2)
    print(f"\nwrote {out_path}  ({report['out_bytes']} bytes)  — audit PASS: 0 formulas modified", file=sys.stderr)


if __name__ == "__main__":
    main()
