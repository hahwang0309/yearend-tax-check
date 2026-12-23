#!/usr/bin/env python3
"""rows.json -> filled copy of the dashboard, recalculated and audited. Never touches the source workbook."""
import argparse, copy, datetime as dt, hashlib, html, json, os, re, shutil, subprocess, sys, tempfile, zipfile
import openpyxl
HERE = os.path.dirname(os.path.abspath(__file__))
# PUBLIC REPO COPY: the paid workbook (.xlsx) is NOT shipped in this repository.
# Pass your purchased workbook with --workbook <path>. If an unmodified copy of the
# shipped workbook happens to sit at ../assets/, it is used to detect the demo rows;
# otherwise the embedded SAMPLE_ROWS signature below is used (same demo rows).
ASSET = os.path.join(HERE, '..', 'assets', '2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx')

def _norm(v):
    if isinstance(v, (dt.datetime, dt.date)): return v.strftime('%Y-%m-%d')
    if isinstance(v, (int, float)) and not isinstance(v, bool): return round(float(v), 6)
    return '' if v is None else str(v)

SAMPLE_ROWS = {
    'Income_Log': [
        ['2027-01-12', 'Upwork', 'USD', 2400.0, 1.0, 'Acme SaaS', 'Onboarding copy, 2 milestones'],
        ['2027-12-20', 'Gumroad', 'USD', 380.0, 1.0, 'Storefront', 'Planner + prompt pack sales'],
        ['2027-02-09', 'Direct Client', 'EUR', 2600.0, 1.08, 'Müller GmbH', 'UX audit, invoice 2027-014'],
        ['2027-02-23', 'Fiverr', 'USD', 640.0, 1.0, 'Marketplace orders', '2 research summary orders'],
        ['2027-03-15', 'Upwork', 'USD', 4800.0, 1.0, 'Northwind Labs', 'Landing page sprint'],
        ['2027-03-28', 'Payhip', 'GBP', 560.0, 1.27, 'Storefront', 'Template sales, March'],
        ['2027-04-14', 'Direct Client', 'USD', 6000.0, 1.0, 'Harbor & Co.', 'Retainer — April'],
        ['2027-05-06', 'Gumroad', 'USD', 720.0, 1.0, 'Storefront', 'Digital product sales'],
        ['2027-05-21', 'Upwork', 'CAD', 3300.0, 0.74, 'Maple Studio', 'Data clean-up project'],
        ['2027-06-11', 'Fiverr', 'USD', 1150.0, 1.0, 'Marketplace orders', 'Translation + proofreading'],
        ['2027-07-02', 'Direct Client', 'USD', 6500.0, 1.0, 'Harbor & Co.', 'Retainer — July'],
        ['2027-08-19', 'Upwork', 'USD', 3900.0, 1.0, 'Lumen Analytics', 'Dashboard build'],
        ['2027-09-08', 'Payhip', 'USD', 890.0, 1.0, 'Storefront', 'Template sales, September'],
        ['2027-10-15', 'Direct Client', 'EUR', 5200.0, 1.09, 'Frankfurt Workshop', '2-day workshop, inv. 2027-061'],
        ['2027-11-27', 'Gumroad', 'USD', 1240.0, 1.0, 'Storefront', 'Black Friday bundle'],
    ],
    'Expenses': [
        ['2027-01-05', 'Software & Subscriptions', 'Adobe Creative Cloud', 59.99, 1.0, 'Yes', 'Card 4417', 'Monthly plan'],
        ['2027-01-18', 'Hardware & Equipment', 'Apple Magic Keyboard', 179.0, 1.0, 'Yes', 'Invoice 88214', 'Under $2,500 — expensed'],
        ['2027-02-03', 'Professional Services', 'Accountant — Q4 review', 350.0, 1.0, 'Yes', 'Invoice 2027-33', 'Bookkeeping + 1099'],
        ['2027-02-28', 'Home Office', 'Home office — Q1 share', 900.0, 1.0, 'Yes', 'Lease + utilities', 'Dedicated room'],
        ['2027-03-02', 'Internet & Phone', 'Business internet (annual)', 780.0, 1.0, 'Yes', 'ISP statements', '70% business use'],
        ['2027-04-07', 'Marketing & Ads', 'Meta Ads — launch', 120.0, 1.0, 'Yes', 'Ad receipts', 'Test campaign'],
        ['2027-05-12', 'Education & Books', 'Tax & pricing course', 199.0, 1.0, 'Yes', 'Card 4417', 'Keeps skills current'],
        ['2027-06-20', 'Software & Subscriptions', 'Figma + Notion (annual)', 288.0, 1.0, 'Yes', 'Invoices', 'Business workspace'],
        ['2027-07-15', 'Travel', 'Client visit — rail + hotel', 148.5, 1.0, 'Yes', 'Tickets, folio', 'Business purpose noted'],
        ['2027-07-31', 'Home Office', 'Home office — Q2 share', 900.0, 1.0, 'Yes', 'Lease + utilities', 'Dedicated room'],
        ['2027-09-30', 'Payment & Bank Fees', 'Wise transfer fees', 84.0, 1.0, 'Yes', 'Statements', 'Cross-border payouts'],
        ['2027-10-12', 'Hardware & Equipment', '27-inch monitor', 549.0, 1.0, 'Yes', 'Invoice 91007', 'Desk setup'],
        ['2027-10-31', 'Home Office', 'Home office — Q3 share', 900.0, 1.0, 'Yes', 'Lease + utilities', 'Dedicated room'],
        ['2027-11-30', 'Home Office', 'Home office — Q4 share', 900.0, 1.0, 'Yes', 'Lease + utilities', 'Dedicated room'],
    ],
}
PLAT = ['Upwork', 'Fiverr', 'Gumroad', 'Payhip', 'Direct Client', 'Other']
CUR = ['USD', 'EUR', 'GBP', 'CAD', 'KRW', 'AUD', 'NZD', 'SGD', 'JPY']
ALIAS = {'US': 'United States', 'KR': 'South Korea (대한민국)', 'UK': 'United Kingdom', 'CA': 'Canada', 'AU': 'Australia', 'NZ': 'New Zealand', 'SG': 'Singapore'}
CAT = ['Software & Subscriptions', 'Hardware & Equipment', 'Home Office', 'Internet & Phone', 'Marketing & Ads',
       'Professional Services', 'Education & Books', 'Travel', 'Payment & Bank Fees', 'Other']
SHEETS = ['Dashboard', 'Income_Log', 'Expenses', 'Monthly_PL_Tax']
ICOL = dict(date='A', platform='B', currency='C', gross='D', fx='E', client='J', notes='K')
ECOL = dict(date='A', category='B', vendor='C', amount='D', deductible_pct='E', deductible='F', receipt='H', notes='I')
IFMT = {'A': 'yyyy-mm-dd', 'D': '#,##0.00', 'E': '0.0000'}
EFMT = {'A': 'yyyy-mm-dd', 'D': '#,##0.00', 'E': '0%'}
FIRST, LAST = 4, 203

sha = lambda p: hashlib.sha256(open(p, 'rb').read()).hexdigest()
isnum = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)

def mask(s):
    s = '' if s is None else str(s)
    new = re.sub(r'\b\d{6}-[1-8]\d{6}\b|\b\d{3}-\d{2}-\d{4}\b', '[masked]', s)
    new = re.sub(r'(?<!\d)(?:\d[ -]?){11,18}\d(?!\d)', lambda m: 'ending ' + re.sub(r'\D', '', m[0])[-4:], new)
    return new, new != s

def last_row(ws):
    r = LAST
    while r >= FIRST and all(ws[f'{c}{r}'].value in (None, '') for c in 'ABCD'): r -= 1
    return r

def snapshot(ws, cols):
    return [tuple(ws[f'{c}{r}'].value for c in cols) for r in range(FIRST, last_row(ws) + 1)]

def check(kind, row, period, base, curs):
    """returns (reason to reject | None, flags to write in Notes)"""
    flags = []
    if row.get('hold'): return (row['hold'], flags)
    try: row['date'] = dt.datetime.strptime(str(row.get('date')), '%Y-%m-%d')
    except ValueError: return ('NEEDS_REVIEW: 날짜 불명확', flags)
    if not period[0] <= row['date'] < period[1]: return ('FY_MISMATCH', flags)
    if kind == 'income':
        if row.get('platform') not in PLAT: return ('NEEDS_REVIEW: 플랫폼 값 오류', flags)
        if row.get('currency') not in curs: return ('NEEDS_REVIEW: 지원하지 않는 통화', flags)
        if not isnum(row.get('gross')): return ('NEEDS_REVIEW: 금액 없음', flags)
        if row['currency'] == base: row['fx'] = 1
        if not isnum(row.get('fx')) or row['fx'] <= 0: return (f'MISSING_FX ({row["currency"]}→{base})', flags)
        if row['gross'] < 0: flags.append('NEEDS_REVIEW refund')
    else:
        if row.get('category') not in CAT: return ('NEEDS_REVIEW: 분류 값 오류', flags)
        if row.get('deductible') not in ('Yes', 'No'): return ('NEEDS_REVIEW: 공제 여부 미정', flags)
        if not isnum(row.get('amount')): return (f'NEEDS_REVIEW: {base} 금액 없음', flags)
        if not isnum(row.get('deductible_pct')) or not 0 <= row['deductible_pct'] <= 1:
            return ('NEEDS_REVIEW: 공제 비율 없음', flags)
        if base == 'USD' and row['category'] == 'Hardware & Equipment' and row['amount'] >= 2500: flags.append('CAPITALISE?')
        if row['category'] == 'Other' and row['deductible'] == 'Yes': flags.append('NEEDS_REVIEW category')
        if not row.get('receipt') or row['receipt'] == 'no receipt':
            row['receipt'] = 'no receipt'; flags.append('MISSING_RECEIPT')
    return (None, flags)

def recalc(path, tmp):
    exe = shutil.which('soffice') or shutil.which('libreoffice')
    if not exe: return None
    out = os.path.join(tmp, 'recalc'); os.makedirs(out, exist_ok=True)
    subprocess.run([exe, f'-env:UserInstallation=file://{tmp}/lo', '--headless', '--convert-to', 'xlsx', '--outdir', out, path],
                   capture_output=True, timeout=180)
    res = os.path.join(out, os.path.basename(path))
    return res if os.path.exists(res) else None

def inject(path, values):
    """Store calculated results in the file so phone/preview/Protected View show numbers instead of blanks."""
    wb = openpyxl.load_workbook(path); names = {f'xl/worksheets/sheet{i}.xml': n for i, n in enumerate(wb.sheetnames, 1)}
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            if it.filename in names:
                ws = values[names[it.filename]]
                def sub(m):
                    v = ws[m[1]].value; attrs = re.sub(r'\st="[^"]*"', '', m[2])
                    if isnum(v): return f'<c r="{m[1]}"{attrs}>{m[3]}<v>{v!r}</v></c>'
                    return f'<c r="{m[1]}"{attrs} t="str">{m[3]}<v>{html.escape("" if v is None else str(v), quote=False)}</v></c>'
                data = re.sub(r'<c r="([A-Z]+\d+)"([^>]*)>(<f>[^<]*</f>)<v\s*(?:/>|></v>)</c>', sub, data.decode()).encode()
            zo.writestr(it, data)
    os.replace(tmp, path)

def main():
    ap = argparse.ArgumentParser(); ap.add_argument('rows'); ap.add_argument('--workbook', required=True, help='your purchased 2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx (or a previous copy to continue)'); ap.add_argument('--out', required=True)
    a = ap.parse_args(); src = os.path.abspath(a.workbook); out = os.path.abspath(a.out)
    if src == out: sys.exit('원본과 같은 경로에는 저장하지 않습니다.')
    if os.path.exists(out): sys.exit(f'이미 있는 파일입니다. 다른 이름을 쓰세요: {out}')
    data = json.load(open(a.rows, encoding='utf-8')); h0 = sha(src)
    wb = openpyxl.load_workbook(src); asset = openpyxl.load_workbook(ASSET) if os.path.exists(ASSET) else None
    if any(n not in wb.sheetnames for n in SHEETS): sys.exit('이 대시보드 양식이 아닙니다.')
    before = {(w.title, c.coordinate): c.value for w in wb for r in w.iter_rows() for c in r if c.data_type == 'f'}
    warnings, review, written = [], [], {}
    pl = wb['Monthly_PL_Tax']; year = int(data.get('tax_year') or pl['E3'].value)
    has_rows = False
    for name, cols in (('Income_Log', ICOL), ('Expenses', ECOL)):
        ws = wb[name]
        if asset is not None:
            samp = snapshot(asset[name], cols.values())
            same = snapshot(ws, cols.values())[:len(samp)] == samp
        else:
            samp = SAMPLE_ROWS[name]
            same = [tuple(_norm(v) for v in row) for row in snapshot(ws, cols.values())[:len(samp)]] == [tuple(r) for r in samp]
        if same:
            for r in range(FIRST, FIRST + len(samp)):
                for c in cols.values(): ws[f'{c}{r}'].value = None   # shipped demo rows only
            if last_row(ws) >= FIRST: sys.exit(f'{name}: 샘플 행과 실제 행이 섞여 있습니다. 사용자에게 확인하세요.')
        has_rows |= last_row(ws) >= FIRST
    if year != pl['E3'].value:
        if has_rows: sys.exit(f'기존 파일은 {pl["E3"].value}년입니다. 한 파일에는 한 해만 넣으세요.')
        pl['E3'].value = year
    base, start_m, curs, country = 'USD', 1, CUR[:4], 'United States'
    if 'Country_Tax' in wb.sheetnames:
        ct = wb['Country_Tax']; names = [c.value for c in ct[4][1:8]]; curs = CUR
        want = ALIAS.get(str(data.get('country') or '').upper(), data.get('country')) or wb['Dashboard']['C3'].value
        if want not in names: sys.exit(f'지원하지 않는 국가입니다: {want}. 가능: {", ".join(names)}')
        if want != wb['Dashboard']['C3'].value:
            if has_rows: sys.exit(f'기존 파일은 {wb["Dashboard"]["C3"].value} 기준입니다. 국가를 바꾸면 통화와 환율이 모두 틀어지므로 새 파일로 시작하세요.')
            wb['Dashboard']['C3'].value = want
        country = want; k = names.index(want) + 2
        base, start_m, rules, basis = (ct.cell(r, k).value for r in (5, 6, 7, 8))
        if rules != year: warnings.append(f'세율은 {basis} 기준인데 과세연도는 {year}입니다. 세금 추정이 다를 수 있습니다.')
        warnings.append('추정에서 빠진 것: ' + ct.cell(80, k).value)
    elif data.get('country') and ALIAS.get(str(data['country']).upper(), data['country']) != 'United States':
        sys.exit('예전 버전(v1) 엑셀은 미국 기준만 됩니다. 새 파일로 시작하세요.')
    period = (dt.datetime(year, start_m, 1), dt.datetime(year + 1, start_m, 1))
    rates = {pl[f'A{r}'].value: pl[f'B{r}'].value for r in range(33, 39)}

    def key(kind, r):
        d = r['date'].strftime('%Y-%m-%d')
        return (d, r['gross'], r['currency'], r.get('client', '').lower(), r['platform']) if kind == 'income' else (d, r['amount'], r.get('vendor', '').lower())
    for kind, name, cols, fmts in (('income', 'Income_Log', ICOL, IFMT), ('expenses', 'Expenses', ECOL, EFMT)):
        ws = wb[name]; n = last_row(ws) + 1; start = n; seen = {}; near = []
        who, amt = ('client', 'gross') if kind == 'income' else ('vendor', 'amount')
        for r in range(FIRST, n):
            old = {k: ws[f'{c}{r}'].value for k, c in cols.items()}
            old = {k: ('' if v is None and k in ('client', 'vendor') else v) for k, v in old.items()}
            if isinstance(old['date'], dt.datetime): seen[key(kind, old)] = f'기존 {name} {r}행'; near.append(old)
        for row in copy.deepcopy(data.get(kind, [])):
            srcref = row.get('source', '출처 없음')
            for t in ('client', 'vendor', 'receipt', 'notes'):
                if t in row:
                    row[t], hit = mask(row[t])
                    if hit: review.append((name, '-', srcref, 'PRIVACY', '민감번호를 가리고 기록했습니다'))
            why, flags = check(kind, row, period, base, curs)
            label = f"{str(row.get('date'))[:10]} {row.get(who, '')} {row.get(amt, '')} {row.get('currency', '')}".strip()
            if why: review.append((name, '미기입', srcref, why, f"{label} — {row.get('question', '')}".rstrip(' —'))); continue
            k = key(kind, row); srcfile = srcref.split(':')[0]
            if k in seen and seen[k].split(':')[0] != srcfile:
                review.append((name, '미기입', srcref, 'DUPLICATE', f'{label} — {seen[k]}와 동일')); continue
            if any(o[amt] == row[amt] and abs((o['date'] - row['date']).days) <= 2 for o in near): flags.append('DUPLICATE?')
            if isnum(row.get('fee_actual')):
                exp = round(row['gross'] * row['fx'] * rates[row['platform']], 2)
                got = round(row['fee_actual'] * row['fx'], 2)
                if abs(exp - got) > 0.01: flags.append(f"RATE_MISMATCH statement {got} vs sheet {exp} {base}")
            if n > LAST: review.append((name, '미기입', srcref, 'CAPACITY', f'{label} — 200행 초과')); continue
            seen[k] = srcref; near.append(row)
            if flags: row['notes'] = (str(row.get('notes') or '') + ' | AI: ' + '; '.join(flags)).strip(' |')
            for f, c in cols.items():
                cell = ws[f'{c}{n}']; v = row.get(f)
                cell.value = None if v == '' else v
                if isinstance(v, str) and v: cell.data_type = 's'          # text such as "=..." must not become a formula
                if c in fmts: cell.number_format = fmts[c]
            for fl in flags: review.append((name, n, srcref, fl, label))
            n += 1
        written[name] = (start, n - 1, len(data.get(kind, [])))
    os.makedirs(os.path.dirname(out), exist_ok=True); wb.save(out)

    audit = []; ok = lambda t, p, d='': audit.append((t, 'PASS' if p else 'FAIL', d))
    ok('원본 파일 그대로', sha(src) == h0, h0[:12] + '…')
    after = {(w.title, c.coordinate): c.value for w in openpyxl.load_workbook(out) for r in w.iter_rows() for c in r if c.data_type == 'f'}
    ok('수식 전부 보존', after == before, f'{len(after):,}개')
    kpi = {}
    with tempfile.TemporaryDirectory() as tmp:
        rc = recalc(out, tmp)
        if not rc: ok('재계산', False, 'LibreOffice 없음 — 합계 미검증. 엑셀에서 열면 계산됩니다')
        else:
            v = openpyxl.load_workbook(rc, data_only=True); inject(out, v)
            v = openpyxl.load_workbook(out, data_only=True); d, m = v['Dashboard'], v['Monthly_PL_Tax']
            errs = [f'{w.title}!{c.coordinate}' for w in v for r in w.iter_rows() for c in r
                    if isinstance(c.value, str) and re.match(r'#(REF|DIV|VALUE|NAME|N/A|NUM)|Err:', c.value)]
            ok('수식 오류 0건', not errs, ', '.join(errs[:5]))
            sheet_base = v['Country_Tax']['B85'].value if 'Country_Tax' in v.sheetnames else 'USD'
            ok('장부 통화 일치', sheet_base == base and base in CUR, f'{country} / {sheet_base}')
            I, X = wb['Income_Log'], wb['Expenses']; ri, rx = range(FIRST, last_row(I) + 1), range(FIRST, last_row(X) + 1)
            g = [I[f'D{r}'].value * (1 if I[f'C{r}'].value == base else I[f'E{r}'].value) for r in ri]
            fee = sum(round(x * rates[I[f'B{r}'].value], 2) for x, r in zip(g, ri))
            ded = sum(round(X[f'D{r}'].value * X[f'E{r}'].value, 2) for r in rx if X[f'F{r}'].value == 'Yes')
            kpi = {k: d[c].value for k, c in dict(총수입='A5', 플랫폼수수료='C5', 순수입='E5', 공제비용='G5', 순이익='I5', 추정세금='K5', 적립률='D9').items()}
            for t, mine, cell in (('총수입', sum(g), 'A5'), ('수수료', fee, 'C5'), ('공제비용', ded, 'G5'), ('순이익', sum(g) - fee - ded, 'I5')):
                ok(f'{t} 독립 검산', isnum(d[cell].value) and abs(mine - d[cell].value) < 0.02 * max(1, len(g)), f'{mine:,.2f}')
            np_ = m['B54'].value or 0
            if m['B64'].value < 0: warnings.append('순손실입니다. 엑셀이 세금을 음수로 표시하고 게이지가 #VALUE!가 될 수 있습니다. 세금은 0으로 보세요.')
            elif 'Country_Tax' not in v.sheetnames and m['B58'].value:
                pre = max(0, m['B59'].value - m['B60'].value); q = min(m['B58'].value, max(.2 * pre, min(400, pre) if np_ >= 1000 else 0))
                ti = pre - q; lo = tax = 0
                for r in range(78, 85): up = m[f'E{r}'].value; tax += max(0, min(ti, up) - lo) * m[f'D{r}'].value; lo = up
                alt = m['B56'].value + tax + ti * m['B91'].value; diff = alt - m['B64'].value
                if diff > 1: warnings.append(f'엑셀의 QBI 공제에 과세소득 20% 상한이 없어 세금이 약 ${diff:,.0f} 적게 나옵니다 (엑셀 ${m["B64"].value:,.0f}, 상한 반영 ${alt:,.0f}).')
    print('## 결과 파일\n' + out + f'\n\n국가 {country} · 통화 {base} · 과세기간 {period[0]:%Y-%m-%d} ~ {period[1] - dt.timedelta(1):%Y-%m-%d}\n\n## KPI')
    for k, x in kpi.items(): print(f'- {k}: {x:.1%}' if k == '적립률' else f'- {k}: {x:,.2f} {base}')
    print('\n## 기입'); [print(f'- {k}: {e - s + 1}행 기입 / {t}행 받음 ({s}~{e}행)' if e >= s else f'- {k}: 0행 기입 / {t}행 받음') for k, (s, e, t) in written.items()]
    print('\n## 검토 목록\n| 시트 | 행 | 출처 | 표시 | 내용 |\n|---|---|---|---|---|'); [print('| ' + ' | '.join(map(str, r)) + ' |') for r in review]
    print('\n## warnings'); [print('- ' + w) for w in warnings]
    print('\n## 감사\n| 항목 | 결과 | 값 |\n|---|---|---|'); [print('| ' + ' | '.join(r) + ' |') for r in audit]
    sys.exit(any(r[1] == 'FAIL' for r in audit))
if __name__ == '__main__': main()
