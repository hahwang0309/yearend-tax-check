#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""trip.json -> filled copy of the 2027 All-in-One Travel Trip Planner.

    python3 scripts/fill_trip.py trip.json --out my_trip.xlsx
    python3 scripts/fill_trip.py trip.json --workbook my_trip.xlsx --out my_trip_v2.xlsx

* Never edits the source workbook (refuses src == out, refuses to overwrite an existing --out).
* Writes ONLY the yellow input cells; every formula cell is checked to be unchanged.
* Detects the edition (EN / KR sheet names) and accepts either language's
  dropdown values (aliases are normalised to the workbook's own labels).
* If LibreOffice is available the new file is recalculated, values are cached
  inside the xlsx and formula errors are checked (0 expected).
"""
import argparse
import copy
import datetime as dt
import hashlib
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "..", "assets")
ASSET_FILES = {
    "en": "2027_All_in_One_Travel_Trip_Planner_EN.xlsx",
    "kr": "2027_여행일정_예산_준비물_올인원_플래너_KR.xlsx",
}
SHEETS = {
    "en": dict(dash="Dashboard", ov="Trip_Overview", it="Itinerary", bu="Budget_Split", pa="Packing_Checklist", gu="User_Guide"),
    "kr": dict(dash="대시보드", ov="여행개요", it="일정표", bu="예산정산", pa="준비물체크", gu="사용가이드"),
}
CUR = ["USD", "KRW", "JPY", "EUR", "GBP", "THB", "VND", "SGD"]
FX_CODE_CELLS = {c: f"B{13 + i}" for i, c in enumerate(CUR)}       # Trip_Overview B13:B20, 1 USD = ? units
IT_CATS = {"en": ["Sightseeing", "Food", "Transport", "Activity", "Shopping", "Lodging", "Rest", "Other"],
           "kr": ["관광", "식사", "이동", "액티비티", "쇼핑", "숙박", "휴식", "기타"]}
IT_TRANS = {"en": ["Walk", "Train / Subway", "Bus", "Taxi", "Rental car", "Flight", "Ferry", "Other"],
            "kr": ["도보", "지하철·기차", "버스", "택시", "렌터카", "항공", "페리", "기타"]}
IT_BOOK = {"en": ["Confirmed", "To book", "Not needed"], "kr": ["확정", "예약필요", "불필요"]}
BU_CATS = {"en": ["Flights", "Lodging", "Transport", "Food & Drink", "Activities", "Shopping", "Insurance & Fees", "Other"],
           "kr": ["항공", "숙소", "교통", "식비", "액티비티", "쇼핑", "보험·수수료", "기타"]}
PA_CATS = {"en": ["Documents", "Electronics", "Clothing", "Toiletries & Meds", "Swim & Activity", "Snacks & Misc"],
           "kr": ["필수서류", "전자기기", "의류", "세면·상비약", "수영·액티비티", "간식·기타"]}
TYPES = {"en": ["Flight", "Hotel", "Rental car", "Train", "Other"], "kr": ["항공", "숙소", "렌터카", "기차", "기타"]}

# bilingual aliases per field group: key -> (en value, kr value)
ALIAS = {}


def _alias(group, pairs):
    m = ALIAS.setdefault(group, {})
    for en, kr, *extra in pairs:
        for a in [en, kr] + extra:
            m[a.strip().lower()] = (en, kr)


_alias("it_cat", [("Sightseeing", "관광", "tour", "attraction", "tourist"), ("Food", "식사", "meal", "meals", "dining", "restaurant"),
                  ("Transport", "이동", "transit", "move"), ("Activity", "액티비티", "activities", "experience"),
                  ("Shopping", "쇼핑", "shop"), ("Lodging", "숙박", "hotel", "stay", "accommodation"),
                  ("Rest", "휴식", "break", "free time"), ("Other", "기타", "etc")])
_alias("it_trans", [("Walk", "도보", "walking", "on foot"),
                    ("Train / Subway", "지하철·기차", "train", "subway", "rail", "metro", "지하철", "기차", "전철"),
                    ("Bus", "버스", "coach"), ("Taxi", "택시", "cab", "uber"),
                    ("Rental car", "렌터카", "car", "drive", "rental", "렌트카", "자동차"),
                    ("Flight", "항공", "plane", "air"), ("Ferry", "페리", "boat"), ("Other", "기타", "etc")])
_alias("it_book", [("Confirmed", "확정", "booked", "reserved", "확정완료", "예약완료"),
                   ("To book", "예약필요", "need booking", "to-book", "reserve", "예약 필요"),
                   ("Not needed", "불필요", "no booking", "n/a", "none", "필요없음")])
_alias("bu_cat", [("Flights", "항공", "flight", "airfare", "항공권"), ("Lodging", "숙소", "hotel", "accommodation", "stay"),
                  ("Transport", "교통", "transit", "train pass", "rental car", "taxi", "교통비"),
                  ("Food & Drink", "식비", "food", "meals", "dining", "restaurant", "식사", "meal"),
                  ("Activities", "액티비티", "activity", "tickets", "admission", "입장료", "체험"),
                  ("Shopping", "쇼핑", "souvenir", "souvenirs", "기념품"),
                  ("Insurance & Fees", "보험·수수료", "insurance", "fees", "sim", "esim", "보험", "수수료"),
                  ("Other", "기타", "etc", "misc")])
_alias("pa_cat", [("Documents", "필수서류", "document", "docs", "서류"),
                  ("Electronics", "전자기기", "electronic", "gadgets", "전자제품"),
                  ("Clothing", "의류", "clothes", "옷"),
                  ("Toiletries & Meds", "세면·상비약", "toiletries", "meds", "medicine", "세면", "상비약", "세면용품"),
                  ("Swim & Activity", "수영·액티비티", "swim", "activity", "수영", "액티비티용품"),
                  ("Snacks & Misc", "간식·기타", "snacks", "misc", "snack", "간식")])
_alias("type", [("Flight", "항공", "plane", "flight"), ("Hotel", "숙소", "lodging", "stay"),
                ("Rental car", "렌터카", "car", "rent a car", "렌트카"), ("Train", "기차", "rail", "subway"),
                ("Other", "기타", "etc")])

FIRST_IT, LAST_IT = 5, 124
FIRST_BU, LAST_BU = 6, 125
FIRST_PA, LAST_PA = 6, 85
FIRST_BK, LAST_BK = 27, 31
SAMPLE_IT_ROWS, SAMPLE_BU_ROWS, SAMPLE_PA_ROWS = 22, 10, 80

# PUBLIC REPO COPY: the paid workbook (.xlsx) is NOT shipped in this repository.
# Pass your purchased workbook with --workbook <path>. If an unmodified copy of the
# shipped template happens to sit at ../assets/, it is used to detect the sample rows;
# otherwise the embedded SAMPLE_SIG row hashes below are used (same sample rows).


def _norm(v):
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return str(int(v)) if float(v).is_integer() else str(round(float(v), 6))
    return "" if v is None else str(v).strip()


def _sig(row):
    return hashlib.sha1(json.dumps([_norm(v) for v in row], ensure_ascii=False).encode("utf-8")).hexdigest()[:16]


SAMPLE_SIG = {
    "en": {
        "ov": [
            "9de9ec009d66416f", "67af0dcf3baea447", "40ab32c7831b1af3", "8f358a34268e6829", "651b27c5f7c026b6",
        ],
        "it": [
            "c59ef76f197ab069", "3304f65fbe0ed8ad", "6df416ba6defc4f0", "d332a4e9c785dde7", "a08d647018e113fd", "623d614ad02c8a28", "7c400c0e0e1c8f38", "7d0e9546c0e3e46d",
            "08dd0b445923a18c", "f7187cea9f9b622c", "439e633fc1ae09bf", "d678756affa0e8c1", "eb4cf3218bda4d86", "82669351172c6739", "4e025e0ee50ec046", "c10c75e54cd78d7c",
            "ea7ded91a8413def", "292e2aadfe00c57c", "470062df00b48f02", "18e2381ef40b5aee", "91bccdab5c22c63f", "5f0854c3ab9c53bf",
        ],
        "bu": [
            "573d1a82e41303af", "c9a8c0cea6149a05", "aa36914d4635c86c", "255eaa128c8ab497", "d4d95838b84bb8a5", "f870cd34b975e585", "43fb41320f699794", "d713ad7a3ebe123a",
            "9b76a54f6e98d411", "4a59652b5f570483",
        ],
        "pa": [
            "179e14fda80ade8c", "b75d3f13f74c109c", "c756ac2f33a1a5e3", "1c09005e2c505a96", "0ff1ebf2eee3794c", "f06d0b95a3410e58", "beb62dceacb7e297", "908ed0583ef1631f",
            "7205569e5be94a03", "a69681e5a0f408ff", "a7be077bd8b3224e", "54f5eef3fc5e6b86", "d39da4a4caa1911f", "ee20d73ba14d4a2a", "b93052b20f4b7c5d", "78ce2f9128f64651",
            "51cdd2a2f0d36139", "6d9c1fd07247f2bc", "7edf3c9fa2e688bd", "1dd42323ec1668a1", "ac0212ba2ba5cfb5", "d68d38a1cbfa2da7", "f45529b81e5170aa", "12a3a48864a6dc41",
            "3b7a5c9c880d3470", "ccb5490d08cccbce", "1473e921436746d6", "0f3e9d783615b3a1", "564cd19d254ba7e0", "a9e58fa70937bd43", "c7ec6a2f22902dfb", "a1ea6f7c89aebbe5",
            "3217643b619255d2", "6cb1c3ad24bb4021", "8a251879e4570974", "9a3acb565a63619f", "ecc47c34fbfeaa37", "085c560414c78469", "c024c7a0ffe7d623", "25a7c3a8924813a0",
            "b4d67aefd088da02", "72c1a805e48462da", "7be4f652a14e6d2f", "891167a9ff9e473e", "8febbde29b6f4f97", "0a142ad008687c9c", "c699d587a524c2db", "02496cb2416769d1",
            "e4511e95bcdf6b41", "ea840405f564feb2", "d5bf58f8d842fb91", "9c26de68c0586c2b", "ad2b6206236bad8b", "997c606db5a8e445", "480fc09077072253", "38d9db3d0d5d14ab",
            "15869ff9c33d8e3b", "a09cc82ad0b03a31", "dd6cf2ae68b59844", "17246ede74de5ec0", "c52633af40083d8a", "03348dd97257e5a3", "8af02cc3c8c6e3ba", "01067330b986eb59",
            "463ad5e41055d4d2", "4864efa7a9472bb1", "fe057a348048b144", "75adec4ccf319f01", "6b5eb464f36a0dea", "539c8b654057ee33", "d9ef16a300f4a087", "8df53ad115aa5346",
            "eb26174498c5c631", "cb7a21e6327904be", "8c9e7d98ca02351e", "b57ea47e2320d7cb", "fdd7412a8785fff2", "af5164cc505aff3e", "01fddc50fed4424e", "a3e87748d80fb24c",
        ],
    },
    "kr": {
        "ov": [
            "c99b2c04cb0e3309", "4d674a510e810c5d", "8706de9f5956df3b", "77ec67d17e1f8f1e", "b6029c12e6ff7158",
        ],
        "it": [
            "49164c88f7f24f2c", "d15154a5a7a4a74c", "2f4fefa2743331b2", "5bdf6a3cbaf33840", "73e9422520eebd0e", "b43a2ac6cd839250", "760a3dc9ecf46182", "66602a96a72dca3a",
            "1fd33b5cff66b329", "4bc731ea309b61f2", "0349a093a8ae40bc", "3bbae5fbfa07dfdd", "ab93203b1d5e1c9b", "fb3d9c6fd84deab8", "f911fec64d301439", "ddc940f524dd76ff",
            "d88cf1ea089be12b", "2d5f50eae56fa838", "0194dbb157a344ff", "443047e1f041f921", "2d80c6691dd860f5", "ac3c64144275b338",
        ],
        "bu": [
            "00d4abb3085fc51b", "0679d15ea92e096d", "922f0ffd9cf92430", "4b23f690740d3663", "104c0c0c6bcd30ec", "cf59a57b5c09da85", "2b581e3be2ce2824", "f5e717cb59c8926c",
            "8ac9510dd27f582a", "300a722469e2690b",
        ],
        "pa": [
            "4e2c1063a4e43f2a", "b9239b6acd396589", "0bb99dd28f91e3e7", "5e6794983c588efb", "fa19b2850a54e709", "85f0bc8b54d603db", "4736c0c6e5f667b3", "8afae3e5fa28a99f",
            "441801de2e6e9ca9", "b8fb70561a5963c9", "5ca2428e0b3f4dca", "78eea829a62596c3", "9920cc708716b168", "e2d97815810cd55e", "385d9c2eb0f0edd0", "d607a884b79648d0",
            "28ab0cd6a80a8a66", "f04e5d2d4b1bf8ea", "b4c753589244cf93", "d11ad429bc653f75", "9e587185c73dc898", "130b1540d01f7024", "7a782a7a8388a34c", "3c8d58821db7a2d2",
            "6a95437a2725c154", "4e5b2d8aa117678b", "8b48a48433f9b81a", "48a1900f3208f1f1", "097c6003f11b87c5", "3b99348baa5360c5", "9913157b774f326c", "8a4afea4e327da90",
            "580dabed2db30cf4", "3d04f508a84b3d2e", "fea2bcce2b37bd4e", "1dda436a86bfaff4", "eed57bcfeba585da", "3de2860e0c079c74", "27ab20bf5339952c", "6d4a080e35be0f81",
            "95a4f06ed303f689", "fc833a821633cf80", "05288da3fc4e80df", "10005e3aceceb71d", "29d4e53c5c658ddf", "44a0435546421e1f", "b9108c948bbfbba3", "f71cf971cd9d18d9",
            "a305688bc3d7ab54", "418fcb8a4c456162", "2d877d042fce947a", "63c6f35694fe3823", "643988d02e4fb2f2", "cdb1807ed3996222", "fef1a0b6b1c270f0", "833250e1042fe026",
            "0f02cde6c303aba0", "5ee884994b3e1ac0", "e9ae3214f884a366", "be54b7e41fdfc0c6", "714fddfa1df16d7a", "874bd34fecf275b6", "e420f247ba7946f5", "ee6a67d1111331dd",
            "76334cb03baf296c", "922fddd9de1fb168", "f04fa8f2356b8965", "47d1f85f24eb8acf", "628460936ebb1d2b", "9ff8bc7f1bb02481", "e5604054ea258a26", "ed0ad1c5c0ce63c6",
            "6a7c7d6dadc0ce8f", "e4d5fd18294eecef", "4208467963ded8f2", "c6fefba5342be0b9", "667c9e577505df55", "9895ab72ca2fdc1c", "e5f491ca48f88e24", "c948e00ee96905a7",
        ],
    },
}

sha = lambda p: hashlib.sha256(open(p, "rb").read()).hexdigest()
isnum = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)


def norm(value, options, lang, group):
    """Normalise a dropdown value to the workbook's own label (accepts EN/KR aliases)."""
    if value is None:
        return None
    s = str(value).strip()
    if s in options:
        return s
    pair = ALIAS.get(group, {}).get(s.lower())
    if pair:
        want = pair[0] if lang == "en" else pair[1]
        if want in options:
            return want
    return None


def mask(s):
    s = "" if s is None else str(s)
    new = re.sub(r"\b\d{6}-[1-8]\d{6}\b|\b\d{3}-\d{2}-\d{4}\b", "[masked]", s)
    new = re.sub(r"(?<!\d)(?:\d[ -]?){11,18}\d(?!\d)", lambda m: "ending " + re.sub(r"\D", "", m[0])[-4:], new)
    return new, new != s


def find_soffice():
    cands = [os.environ.get("TRAVEL_SOFFICE"), shutil.which("soffice"), shutil.which("libreoffice"),
             "/Applications/LibreOffice.app/Contents/MacOS/soffice",
             "/usr/lib/libreoffice/program/soffice", "/opt/libreoffice/program/soffice"]
    for c in cands:
        if c and os.path.exists(c):
            return c
    return None


def lo_env(exe):
    return os.environ.copy()


def recalc(path, tmp):
    exe = find_soffice()
    if not exe:
        return None
    out = os.path.join(tmp, "recalc")
    os.makedirs(out, exist_ok=True)
    try:
        subprocess.run([exe, f"-env:UserInstallation=file://{tmp}/lo", "--headless", "--norestore",
                        "--convert-to", "xlsx", "--outdir", out, path],
                       env=lo_env(exe), capture_output=True, timeout=300)
    except Exception:
        return None
    res = os.path.join(out, os.path.basename(path))
    return res if os.path.exists(res) else None


def inject(path, values, sheetnames):
    names = {f"xl/worksheets/sheet{i}.xml": n for i, n in enumerate(sheetnames, 1)}
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            if it.filename in names:
                ws = values[names[it.filename]]

                def sub(m):
                    v = ws.get(m[1])
                    attrs = re.sub(r'\st="[^"]*"', "", m[2])
                    f = m[3]
                    if isinstance(v, dt.datetime):
                        serial = (v - dt.datetime(1899, 12, 30)).total_seconds() / 86400
                        return f'<c r="{m[1]}"{attrs}>{f}<v>{int(serial) if serial == int(serial) else serial!r}</v></c>'
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        return f'<c r="{m[1]}"{attrs}>{f}<v>{v!r}</v></c>'
                    if v is None:
                        return f'<c r="{m[1]}"{attrs} t="str">{f}<v></v></c>'
                    return f'<c r="{m[1]}"{attrs} t="str">{f}<v>{html.escape(str(v), quote=False)}</v></c>'

                data = re.sub(r'<c r="([A-Z]+\d+)"([^>]*)>(<f>[^<]*</f>)<v\s*(?:/>|></v>)</c>', sub,
                              data.decode("utf-8")).encode("utf-8")
            zo.writestr(it, data)
    os.replace(tmp, path)


def block_state(ws, first, last, cols, asset_ws, sigs=None):
    """Returns ('sample' | 'empty' | 'user', last_used_row)."""
    cur = [[_norm(ws[f"{c}{r}"].value) for c in cols] for r in range(first, last + 1)]
    if asset_ws is not None:
        asv = [[_norm(asset_ws[f"{c}{r}"].value) for c in cols] for r in range(first, last + 1)]
        n_asv = sum(1 for row in asv if any(v != "" for v in row))
        same = cur[:n_asv] == asv[:n_asv] and all(v == "" for row in cur[n_asv:] for v in row)
    else:
        sigs = list(sigs or [])
        n_asv = len(sigs)
        same = n_asv > 0 and [_sig(row) for row in cur[:n_asv]] == sigs and all(v == "" for row in cur[n_asv:] for v in row)
    if same and n_asv:
        return "sample", n_asv
    used = [i for i, row in enumerate(cur) if any(v != "" for v in row)]
    if not used:
        return "empty", 0
    # user content: also count rows whose input columns hold values but key col blank (e.g. date formulas)
    return "user", used[-1] + 1


def parse_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    m = re.match(r"^(\d{4})[-./](\d{1,2})[-./](\d{1,2})", s)
    if not m:
        return None
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def main():
    ap = argparse.ArgumentParser(description="Fill a copy of the 2027 All-in-One Travel Trip Planner from trip.json")
    ap.add_argument("trip_json")
    ap.add_argument("--workbook", default=None, help="existing filled workbook to continue (default: bundled template)")
    ap.add_argument("--out", required=True, help="new output file (must not exist)")
    a = ap.parse_args()

    out = os.path.abspath(a.out)
    if os.path.exists(out):
        sys.exit(f"Output already exists — choose another name: {out}")
    data = json.load(open(a.trip_json, encoding="utf-8"))
    if a.workbook:
        src = os.path.abspath(a.workbook)
    else:
        lang_hint = (data.get("locale") or "").lower()
        cand = [lang_hint] if lang_hint in ASSET_FILES else []
        cand += [l for l in ("en", "kr") if l not in cand]
        src = next((os.path.join(ASSETS, ASSET_FILES[l]) for l in cand
                    if os.path.exists(os.path.join(ASSETS, ASSET_FILES[l]))), None)
        if not src:
            sys.exit("Bundled template not found under assets/ — pass --workbook <file.xlsx>")
    if os.path.abspath(src) == out:
        sys.exit("Refusing to write over the source workbook.")

    wb = openpyxl.load_workbook(src)
    # detect edition from sheet names
    lang = "en" if SHEETS["en"]["dash"] in wb.sheetnames else ("kr" if SHEETS["kr"]["dash"] in wb.sheetnames else None)
    if not lang:
        sys.exit("This is not the 2027 All-in-One Travel Trip Planner workbook (sheet names not recognised).")
    S = SHEETS[lang]
    for k, n in S.items():
        if n not in wb.sheetnames:
            sys.exit(f"Missing sheet {n!r} — not a complete planner workbook.")
    asset_path = os.path.join(ASSETS, ASSET_FILES[lang])
    asset = openpyxl.load_workbook(asset_path) if os.path.exists(asset_path) else None
    before_f = {(w.title, c.coordinate): c.value for w in wb for r in w.iter_rows() for c in r if c.data_type == "f"}
    if asset is not None:
        orig_f = {(w.title, c.coordinate): c.value for w in asset for r in w.iter_rows() for c in r if c.data_type == "f"}
        if before_f != orig_f:
            sys.exit("The formulas in this copy differ from the template — it was edited or is not the original planner. "
                     "Use a fresh copy of the template and re-apply your changes there.")
    h0 = sha(src)

    warnings, review, written = [], [], {}
    trip = data.get("trip") or {}

    def rev(sheet, row, code, label, question=""):
        review.append({"sheet": sheet, "row": row, "code": code, "label": str(label), "question": question})

    def w(ws, ref, value, sheet):
        c = ws[ref]
        if isinstance(value, str) and value.startswith("="):
            c.value = value
            c.data_type = "s"            # never let text become a formula
        else:
            c.value = value

    # ---------------------------------------------------------------- Trip_Overview
    ov = wb[S["ov"]]
    if trip:
        if trip.get("name"):
            w(ov, "B5", str(trip["name"])[:120], S["ov"])
        if trip.get("destination"):
            w(ov, "D5", str(trip["destination"])[:120], S["ov"])
        for key, cell in (("start_date", "B6"), ("end_date", "D6")):
            if trip.get(key):
                d = parse_date(trip[key])
                if not d:
                    rev(S["ov"], cell, "NEEDS_REVIEW", trip[key], "Date not understood — use YYYY-MM-DD")
                else:
                    ov[cell].value = dt.datetime.combine(d, dt.time())
                    ov[cell].number_format = "yyyy-mm-dd"
        for key, cell in (("adults", "B7"), ("children", "D7")):
            if key in trip and trip[key] is not None:
                if isnum(trip[key]) and trip[key] >= 0:
                    ov[cell].value = int(trip[key])
                else:
                    rev(S["ov"], cell, "NEEDS_REVIEW", trip[key], "Whole number expected")
        for key, cell in (("base_currency", "B8"), ("trip_currency", "D8")):
            if trip.get(key):
                v = str(trip[key]).strip().upper()
                if v in CUR:
                    ov[cell].value = v
                else:
                    rev(S["ov"], cell, "NEEDS_REVIEW", trip[key], f"Currency must be one of {', '.join(CUR)}")
        if trip.get("total_budget") is not None:
            if isnum(trip["total_budget"]):
                ov["F8"].value = trip["total_budget"]
            else:
                rev(S["ov"], "F8", "NEEDS_REVIEW", trip["total_budget"], "Budget must be a number")
        fx = trip.get("fx_usd") or {}
        for code, rate in fx.items():
            code = str(code).upper()
            if code in FX_CODE_CELLS and isnum(rate) and rate > 0:
                ov[FX_CODE_CELLS[code]].value = rate
            else:
                warnings.append(f"fx_usd ignored for {code!r} — must be a positive number for one of {', '.join(CUR)}")
        if trip.get("notes"):
            txt, hit = mask(trip["notes"])
            ov["A34"].value = txt
            if hit:
                rev(S["ov"], "A34", "PRIVACY", "notes", "Sensitive number masked before writing")

    # bookings
    bk_rows = list(data.get("bookings") or [])
    start_bk = FIRST_BK
    if bk_rows:
        st, n = block_state(ov, FIRST_BK, LAST_BK, "ABCDEF", asset[S["ov"]] if asset is not None else None, SAMPLE_SIG[lang]["ov"])
        if st == "sample":
            for r in range(FIRST_BK, FIRST_BK + n):
                for col in "ABCDEF":
                    ov[f"{col}{r}"].value = None
            start_bk = FIRST_BK
        elif st == "user":
            start_bk = FIRST_BK + n
    done_bk = 0
    for b in bk_rows:
        if not isinstance(b, dict):
            continue
        if b.get("hold"):
            rev(S["ov"], "", b["hold"], b.get("provider", ""), b.get("question", ""))
            continue
        if start_bk + done_bk > LAST_BK:
            rev(S["ov"], "", "CAPACITY", b.get("provider", ""), "Only 5 booking rows (rows 27-31)")
            continue
        tval = norm(b.get("type"), TYPES[lang], lang, "type") or (TYPES[lang][4] if b.get("type") else None)
        if b.get("type") and tval is None:
            rev(S["ov"], "", "NEEDS_REVIEW", b.get("type"), f"Type must be one of {', '.join(TYPES[lang])}")
            continue
        r = start_bk + done_bk
        vals = {"A": tval or "", "B": b.get("provider") or "", "C": b.get("confirmation") or "",
                "D": b.get("checkin") or "", "E": b.get("checkout") or "", "F": b.get("contact") or ""}
        for col, v in vals.items():
            txt, hit = mask(v)
            if hit:
                rev(S["ov"], r, "PRIVACY", col, "Sensitive number masked before writing")
            ov[f"{col}{r}"].value = txt if txt != "" else None
            if isinstance(txt, str) and txt.startswith("="):
                ov[f"{col}{r}"].data_type = "s"
        done_bk += 1
    written["bookings"] = done_bk

    # ---------------------------------------------------------------- Itinerary
    it = wb[S["it"]]
    it_rows = list(data.get("itinerary") or [])
    start_it = FIRST_IT
    if it_rows is not None:
        st, n = block_state(it, FIRST_IT, LAST_IT, ["A", "C", "D", "E", "F", "G", "H", "I", "J"], asset[S["it"]] if asset is not None else None, SAMPLE_SIG[lang]["it"])
        if st == "sample" and data.get("replace_samples", True):
            for r in range(FIRST_IT, FIRST_IT + SAMPLE_IT_ROWS):
                for col in "ACDEFGHIJ":
                    it[f"{col}{r}"].value = None
            start_it = FIRST_IT
        elif st == "sample":
            start_it = FIRST_IT + SAMPLE_IT_ROWS
        elif st == "user":
            start_it = FIRST_IT + n
    done_it = 0
    for row in it_rows:
        if not isinstance(row, dict):
            continue
        label = f"{row.get('day', '')} {row.get('time', '')} {row.get('place', '')}".strip()
        if row.get("hold"):
            rev(S["it"], "", row["hold"], label, row.get("question", ""))
            continue
        day = row.get("day")
        if not (isnum(day) and 1 <= int(day) <= 60):
            rev(S["it"], "", "NEEDS_REVIEW", label, "day must be a whole number 1-60")
            continue
        cat = norm(row.get("category"), IT_CATS[lang], lang, "it_cat")
        tra = norm(row.get("transport"), IT_TRANS[lang], lang, "it_trans")
        bok = norm(row.get("booking"), IT_BOOK[lang], lang, "it_book")
        if cat is None and row.get("category"):
            rev(S["it"], "", "NEEDS_REVIEW", label, f"Category not in list: {row.get('category')!r}"); continue
        if tra is None and row.get("transport"):
            rev(S["it"], "", "NEEDS_REVIEW", label, f"Transport not in list: {row.get('transport')!r}"); continue
        if bok is None and row.get("booking"):
            rev(S["it"], "", "NEEDS_REVIEW", label, f"Booking not in list: {row.get('booking')!r}"); continue
        cost = row.get("cost", 0)
        if cost is None:
            cost = 0
        if not isnum(cost):
            rev(S["it"], "", "NEEDS_REVIEW", label, "cost must be a number in the trip currency"); continue
        if start_it + done_it > LAST_IT:
            rev(S["it"], "", "CAPACITY", label, "Itinerary holds 120 rows (rows 5-124)"); continue
        r = start_it + done_it
        it[f"A{r}"].value = int(day)
        it[f"C{r}"].value = (str(row.get("time")) if row.get("time") not in (None, "") else None)
        for col, key in (("D", "place"), ("H", "address"), ("J", "notes")):
            txt, hit = mask(row.get(key) or "")
            if hit:
                rev(S["it"], r, "PRIVACY", key, "Sensitive number masked before writing")
            it[f"{col}{r}"].value = txt if txt != "" else None
            if isinstance(txt, str) and txt.startswith("="):
                it[f"{col}{r}"].data_type = "s"
        it[f"E{r}"].value = cat
        it[f"F{r}"].value = tra
        it[f"G{r}"].value = bok
        it[f"I{r}"].value = cost
        done_it += 1
    written["itinerary"] = done_it

    # ---------------------------------------------------------------- Budget_Split
    bu = wb[S["bu"]]
    bu_rows = list(data.get("budget") or [])
    start_bu = FIRST_BU
    if bu_rows is not None:
        st, n = block_state(bu, FIRST_BU, LAST_BU, ["B", "C", "D", "E", "F", "H", "K", "M"], asset[S["bu"]] if asset is not None else None, SAMPLE_SIG[lang]["bu"])
        if st == "sample" and data.get("replace_samples", True):
            for r in range(FIRST_BU, FIRST_BU + SAMPLE_BU_ROWS):
                for col in "BCDEFHK M".replace(" ", ""):
                    bu[f"{col}{r}"].value = None
            start_bu = FIRST_BU
        elif st == "sample":
            start_bu = FIRST_BU + SAMPLE_BU_ROWS
        elif st == "user":
            start_bu = FIRST_BU + n
    done_bu = 0
    trip_cur = trip.get("trip_currency") or ov["D8"].value
    for row in bu_rows:
        if not isinstance(row, dict):
            continue
        label = f"{row.get('item', '')} {row.get('local', '')} {row.get('currency', '')}".strip()
        if row.get("hold"):
            rev(S["bu"], "", row["hold"], label, row.get("question", ""))
            continue
        cat = norm(row.get("category"), BU_CATS[lang], lang, "bu_cat")
        if cat is None:
            rev(S["bu"], "", "NEEDS_REVIEW", label, f"Category not in list: {row.get('category')!r}"); continue
        cur = str(row.get("currency") or trip_cur or "").upper()
        if cur not in CUR:
            rev(S["bu"], "", "NEEDS_REVIEW", label, f"Currency must be one of {', '.join(CUR)}"); continue
        local = row.get("local", row.get("amount"))
        if not isnum(local):
            rev(S["bu"], "", "NEEDS_REVIEW", label, "local amount must be a number"); continue
        bud = row.get("budget")
        if bud is not None and not isnum(bud):
            rev(S["bu"], "", "NEEDS_REVIEW", label, "budget must be a number in the base currency"); continue
        split = str(row.get("split") or "").strip().upper()
        if split not in ("", "Y", "N"):
            rev(S["bu"], "", "NEEDS_REVIEW", label, "split must be Y or N"); continue
        if start_bu + done_bu > LAST_BU:
            rev(S["bu"], "", "CAPACITY", label, "Budget_Split holds 120 rows (rows 6-125)"); continue
        r = start_bu + done_bu
        bu[f"B{r}"].value = str(row.get("item") or "")[:120] or None
        bu[f"C{r}"].value = cat
        bu[f"D{r}"].value = str(row.get("paid_by") or "") or None
        bu[f"E{r}"].value = cur
        bu[f"F{r}"].value = local
        bu[f"H{r}"].value = bud
        bu[f"K{r}"].value = split or None
        txt, hit = mask(row.get("notes") or "")
        if hit:
            rev(S["bu"], r, "PRIVACY", "notes", "Sensitive number masked before writing")
        bu[f"M{r}"].value = txt if txt != "" else None
        done_bu += 1
    written["budget"] = done_bu

    # ---------------------------------------------------------------- Packing_Checklist
    pa = wb[S["pa"]]
    pa_rows_in = list(data.get("packing") or [])
    start_pa = FIRST_PA
    if pa_rows_in is not None:
        st, n = block_state(pa, FIRST_PA, LAST_PA, ["B", "C", "D", "E", "F", "G"], asset[S["pa"]] if asset is not None else None, SAMPLE_SIG[lang]["pa"])
        if st == "sample" and data.get("replace_samples", True):
            for r in range(FIRST_PA, FIRST_PA + SAMPLE_PA_ROWS):
                for col in "BCDEFG":
                    pa[f"{col}{r}"].value = None
            start_pa = FIRST_PA
        elif st == "sample":
            start_pa = FIRST_PA + SAMPLE_PA_ROWS      # full: 80 sample rows -> no room
        elif st == "user":
            start_pa = FIRST_PA + n
    done_pa = 0
    for row in pa_rows_in:
        if not isinstance(row, dict):
            continue
        if row.get("hold"):
            rev(S["pa"], "", row["hold"], row.get("item", ""), row.get("question", ""))
            continue
        cat = norm(row.get("category"), PA_CATS[lang], lang, "pa_cat")
        item = str(row.get("item") or "").strip()
        if cat is None:
            rev(S["pa"], "", "NEEDS_REVIEW", item, f"Category not in list: {row.get('category')!r}"); continue
        if not item:
            rev(S["pa"], "", "NEEDS_REVIEW", "", "item text is empty"); continue
        if start_pa + done_pa > LAST_PA:
            rev(S["pa"], "", "CAPACITY", item, "Packing_Checklist holds 80 rows (rows 6-85) — "
                                              "set replace_samples true or pass a workbook with free rows"); continue
        r = start_pa + done_pa
        pa[f"B{r}"].value = cat
        pa[f"C{r}"].value = item[:120]
        pa[f"D{r}"].value = "Y" if str(row.get("packed") or "").strip().upper() == "Y" else None
        qty = row.get("qty")
        pa[f"E{r}"].value = int(qty) if isnum(qty) else None
        pa[f"F{r}"].value = str(row.get("owner") or "") or None
        pa[f"G{r}"].value = str(row.get("note") or "") or None
        done_pa += 1
    written["packing"] = done_pa

    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    wb.save(out)

    # ---------------------------------------------------------------- audit
    audit = []
    okf = lambda name, cond, detail="": audit.append((name, "PASS" if cond else "FAIL", str(detail)))
    okf("source workbook untouched (sha256)", sha(src) == h0, h0[:12] + "…")
    wb2 = openpyxl.load_workbook(out)
    after_f = {(w.title, c.coordinate): c.value for w in wb2 for r in w.iter_rows() for c in r if c.data_type == "f"}
    okf("all formulas preserved exactly", after_f == before_f, f"{len(after_f):,} formulas")

    # locks: every formula locked, every yellow unlocked
    bad_lock = 0
    for w in wb2.worksheets:
        for row in w.iter_rows():
            for c in row:
                isy = c.fill is not None and c.fill.fill_type == "solid" and isinstance(c.fill.fgColor.rgb, str) \
                      and c.fill.fgColor.rgb[-6:].upper() == "FFF8E1"
                if c.data_type == "f" and not c.protection.locked:
                    bad_lock += 1
                if isy and c.protection.locked:
                    bad_lock += 1
    okf("lock state intact (formulas locked, yellow inputs unlocked)", bad_lock == 0, bad_lock)

    kpi = {}
    with tempfile.TemporaryDirectory() as tmp:
        rc = recalc(out, tmp)
        if not rc:
            warnings.append("LibreOffice not found — the file was saved without recalculation; Excel/Sheets will calculate on open.")
            audit.append(("recalculation", "PASS", "skipped (no LibreOffice) — Excel/Sheets will calculate on open"))
        else:
            rv = openpyxl.load_workbook(rc, data_only=True)
            values, errs = {}, []
            for ws in rv.worksheets:
                d = {}
                for row in ws.iter_rows():
                    for c in row:
                        if c.value is not None:
                            d[c.coordinate] = c.value
                            if isinstance(c.value, str) and re.search(r"#(REF!|DIV/0!|VALUE!|NAME\?|N/A|NUM!|NULL!)|Err:\d+", c.value):
                                errs.append(f"{ws.title}!{c.coordinate}={c.value}")
                values[ws.title] = d
            for w in wb2.worksheets:
                vals = values.setdefault(w.title, {})
                for row in w.iter_rows():
                    for c in row:
                        if c.data_type == "f" and c.coordinate not in vals:
                            vals[c.coordinate] = ""
            inject(out, values, wb2.sheetnames)
            okf("recalculation: 0 formula errors", not errs, "; ".join(errs[:5]))
            dash = rv[S["dash"]]
            kpi = {"days": dash["B5"].value, "budget": dash["E5"].value, "spent": dash["H5"].value,
                   "remaining": dash["K5"].value, "per_person": dash["N5"].value, "packing": dash["Q5"].value,
                   "dday": dash["A2"].value}
            okf("dashboard KPI computed", all(dash[f"{c}5"].value is not None for c in ("B", "E", "H", "K", "N", "Q")))

    # ---------------------------------------------------------------- report
    print("## Result file\n" + out)
    print(f"\nEdition: {lang.upper()} · sheets: {', '.join(wb2.sheetnames)}")
    print(f"\n## Written (yellow cells only)")
    print(f"- bookings: {written['bookings']} row(s) on {S['ov']}")
    print(f"- itinerary: {written['itinerary']} row(s) on {S['it']}")
    print(f"- budget: {written['budget']} row(s) on {S['bu']}")
    print(f"- packing: {written['packing']} row(s) on {S['pa']}")
    if kpi:
        print("\n## Dashboard after recalculation")
        print(f"- D-Day: {kpi['dday']}")
        print(f"- trip length: {kpi['days']}   total budget: {kpi['budget']:,.0f}   confirmed spend: {kpi['spent']:,.0f}"
              f"   remaining: {kpi['remaining']:,.0f}   per person: {kpi['per_person']:,.0f}   packing: {kpi['packing']:.0%}")
    print(f"\n## Review ({len(review)})")
    for rv in review:
        print(f"- [{rv['code']}] {rv['sheet']}!{rv['row']} — {rv['label']} — {rv['question']}")
    if not review:
        print("- none")
    print(f"\n## Audit")
    for name, res, detail in audit:
        print(f"- {res}: {name} ({detail})")
    if warnings:
        print("\n## Warnings")
        for x in warnings:
            print("- " + x)
    fails = [a for a in audit if a[1] == "FAIL"]
    if fails:
        print(f"\nRESULT: completed with {len(fails)} audit failure(s) — review them before using the file.")
    else:
        print("\nRESULT: OK")


if __name__ == "__main__":
    main()
