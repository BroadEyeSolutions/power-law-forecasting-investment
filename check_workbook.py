#!/usr/bin/env python3
"""Checks workbook/Forecasting-Investment_Workbook.xlsx against the article's numbers (expected/article_numbers.csv).
It recalculates the workbook with LibreOffice (soffice, headless), reads every checked cell, and then repeats with every input
doubled to check that every number scales with the inputs, and checks the SOAR tab against the same math done from the 2026 people's book.  Run:  python3 check_workbook.py   (needs openpyxl and LibreOffice)"""
import csv, os, shutil, subprocess, sys, tempfile
from openpyxl import load_workbook
ROOT = os.path.dirname(os.path.abspath(__file__)); WB = os.path.join(ROOT, 'workbook', 'Forecasting-Investment_Workbook.xlsx')
EXP = {r['number']: (float(r['value']), int(r['decimals_printed'])) for r in csv.DictReader(open(os.path.join(ROOT, 'expected', 'article_numbers.csv')))}
def recalc(src):
    d = tempfile.mkdtemp(); shutil.copy(src, os.path.join(d, 'in.xlsx'))
    subprocess.run(['soffice', '--headless', '--calc', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', os.path.join(d, 'out'), os.path.join(d, 'in.xlsx')], check=True, capture_output=True)
    return load_workbook(os.path.join(d, 'out', 'in.xlsx'), data_only=True)
def colof(ws, header):
    for c in ws[1]:
        if c.value == header: return c.column_letter
    raise KeyError(header)
def read(wb):
    d = wb['Daily']; q = wb['Quarters & months']; v = {}
    L = colof(d, 'Leads'); S = colof(d, 'Ad spend'); U = colof(d, 'Submissions (as posted)'); A = colof(d, 'Approvals (as posted)')
    v['ad_spend_year'] = d[f'{S}367'].value
    for i, key in enumerate(['q1', 'q2', 'q3', 'q4']): v[f'{key}_ad_spend'] = q[f'B{4 + i}'].value
    v['q1_leads'], v['q1_submissions'], v['q1_approvals'] = q['C4'].value, q['D4'].value, q['E4'].value
    for tag, row in (('jan4', 5), ('feb8', 40)):
        v[f'{tag}_ad_spend'], v[f'{tag}_leads'], v[f'{tag}_submissions'], v[f'{tag}_approvals'] = d[f'{S}{row}'].value, d[f'{L}{row}'].value, d[f'{U}{row}'].value, d[f'{A}{row}'].value
    v['week7_ad_spend'] = wb['TLD Spend']['J11'].value; v['week7_leads'] = wb['TLD Leads']['J11'].value
    v['week7_submissions'] = wb['TLD Submissions']['J11'].value; v['week7_approvals'] = wb['TLD Approvals']['J11'].value
    v['week22_submissions'], v['week23_submissions'], v['week48_submissions'] = (wb['TLD Submissions'][f'J{r}'].value for r in (26, 27, 52))
    v['jan5_leads'] = d[f'{L}6'].value
    v['march_leads'], v['march_submissions'] = q['C12'].value, q['D12'].value; v['december_submissions'] = q['D21'].value
    return v
def ties(wb):
    bad = []
    for t, nm in (('TLD Spend', 'AdSpend'), ('TLD Leads', 'Leads'), ('TLD Submissions', 'Subs'), ('TLD Approvals', 'Appr')):
        br = wb[t]['J58'].value; inp = {'AdSpend': wb['Inputs']['B6'].value, 'Leads': wb['Inputs']['B7'].value, 'Subs': wb['Inputs']['B8'].value, 'Appr': wb['Inputs']['B9'].value}[nm]
        if abs(br - inp) > 1e-6 * max(1, inp): bad.append(f'{t} bottom-right {br} vs Inputs {inp}')
    for t in ('TLX Spend', 'TLX Leads', 'TLX Submissions', 'TLX Approvals'):
        ws = wb[t]
        for row in ws.iter_rows():
            if row[0].value and str(row[0].value).startswith('Check'):
                if any(isinstance(c.value, (int, float)) and abs(c.value) > 1e-6 for c in row[1:]): bad.append(f'{t} check row not zero')
    iw = wb['In-week vs total']
    if abs(iw['D60'].value - iw['H60'].value) > 1e-6 or abs(iw['J60'].value - iw['N60'].value) > 1e-6: bad.append('In-week vs total: the two reads do not add to the same year')
    return bad
wb = recalc(WB); v = read(wb); fails = 0
print(f'{"number":24s}{"article":>16s}{"workbook":>16s}')
for k, (e, dp) in EXP.items():
    ok = round(v[k], dp) == round(e, dp); fails += not ok
    print(f'{k:24s}{round(e, dp):>16,}{round(v[k], dp):>16,}  {"ok" if ok else "OFF"}')
bad = ties(wb); fails += len(bad); [print('OFF', b) for b in bad]
# doubled inputs: every checked number doubles
tmp = tempfile.mkdtemp(); p = os.path.join(tmp, 'x2.xlsx'); w2 = load_workbook(WB)
for r in (4, 5, 7, 8, 9): w2['Inputs'][f'B{r}'].value = w2['Inputs'][f'B{r}'].value * 2
w2.save(p); v2 = read(recalc(p)); off2 = [k for k in v if abs(v2[k] - 2 * v[k]) > 1e-6 * max(1, abs(v[k]))]
fails += len(off2); print('doubled inputs:', 'every checked number doubles' if not off2 else f'OFF {off2}')
print(f'{len(EXP)} article numbers, {len(EXP) - sum(1 for k,(e,dp) in EXP.items() if round(v[k],dp)!=round(e,dp))} match; {fails} problems')

# The 2026 book, sales and marketing on one set of numbers (data/sample). actuals_2026.csv is the marketing side (day x source);
# reps_layers_2026.csv is the same book by who worked it (rep x source x week). Added up either way, every number has to agree.
import collections
S = lambda f: list(csv.DictReader(open(os.path.join(ROOT, 'data', 'sample', f))))
DAY, CUBE, REPS, FLOOR = S('actuals_2026.csv'), S('reps_layers_2026.csv'), S('reps_2026.csv'), S('referrals_2026.csv')
TO_SOURCE = {'manual': 'sales', 'partner_ref': 'sales', 'cs_ref': 'sales'}
F = (('leads', 'leads'), ('submissions', 'submissions'), ('closed_won', 'closed_won'), ('spend', 'spend'))
mk, sl = collections.Counter(), collections.Counter()
for r in DAY:
    for a, _ in F: mk[(int(r['week']), r['source'], a)] += round(float(r[a]) * 100)
for r in CUBE:
    for a, _ in F: sl[(int(r['week']), TO_SOURCE.get(r['layer'], r['layer']), a)] += round(float(r[a]) * 100)
off = [k for k in set(mk) | set(sl) if mk[k] != sl[k]]
print('2026: each source\'s week, marketing side (by day) = sales side (by rep):', 'ok' if not off else f'OFF {len(off)} {sorted(off)[:3]}'); fails += len(off)
rw = collections.Counter()
for r in CUBE:
    for a, _ in F: rw[(int(r['week']), r['rep'], a)] += round(float(r[a]) * 100)
off = [(r['week'], r['rep']) for r in REPS for a, b in (('leads', 'leads_worked'), ('submissions', 'submissions'), ('closed_won', 'approvals'), ('spend', 'spend'))
       if rw[(int(r['week']), r['rep'], a)] != round(float(r[b]) * 100)]
print('2026: each rep\'s week across sources = reps_2026.csv:', 'ok' if not off else f'OFF {len(off)}'); fails += len(off)
cs = collections.Counter()
for r in FLOOR:
    if r['role'] == 'Customer service':
        for a, b in (('leads', 'referrals_brought_in'), ('submissions', 'submissions'), ('closed_won', 'approvals')): cs[(int(r['week']), a)] += int(r[b]) * 100
off = [k for k in cs if cs[k] != rw[(k[0], 'Customer service', k[1])]]
print('2026: customer service\'s referral week = referrals_2026.csv:', 'ok' if not off else f'OFF {len(off)}'); fails += len(off)
tot = lambda c: {a: sum(v for k, v in c.items() if k[-1] == a) / 100 for a, _ in F}
tm, ts = tot(mk), tot(rw)
print('2026 year, marketing side:', {k: round(x, 2) for k, x in tm.items()}, '| sales side:', {k: round(x, 2) for k, x in ts.items()})
for name, t in (('marketing', tm), ('sales', ts)):
    print(f'   {name}: lead to submission {t["submissions"] / t["leads"]:.2%}, submission to won {t["closed_won"] / t["submissions"]:.2%}, cost per lead ${t["spend"] / t["leads"]:,.2f}, cost per won ${t["spend"] / t["closed_won"]:,.2f}')
fails += tm != ts
# SOAR (the 2026 people's book): the workbook's SOAR tab against the same math done here from reps_layers_2026.csv
RLc = [r for r in csv.DictReader(open(os.path.join(ROOT, 'data', 'sample', 'reps_layers_2026.csv'))) if r['rep'].startswith('Rep ')]
fl, gl = {}, {}
for r in RLc:
    for d_, k in ((fl, r['layer']), (gl, (r['rep'], r['layer']))):
        a_ = d_.setdefault(k, [0, 0]); a_[0] += int(r['leads']); a_[1] += int(r['closed_won'])
reps_ = sorted({r['rep'] for r in RLc})
want = {}
for rep in reps_:
    e_ = sum(v[0] * fl[k][1] / fl[k][0] for (p_, k), v in gl.items() if p_ == rep); w_ = sum(v[1] for (p_, k), v in gl.items() if p_ == rep)
    want[rep] = (e_, w_ - e_, (w_ - e_) / e_)
so = wb['SOAR']; got = {}
for row in so.iter_rows(min_row=1, max_row=so.max_row):
    if row[0].value in want and isinstance(row[6].value, (int, float)) and isinstance(row[4].value, (int, float)) and row[1].value and row[8].value:
        got[row[0].value] = (row[4].value, row[5].value, row[6].value)
off = [rep for rep in want if rep not in got or any(abs(a - b) > 1e-9 for a, b in zip(got[rep], want[rep]))]
chk = [row[4].value for row in so.iter_rows() if row[0].value and str(row[0].value).startswith('Check')]
if any(abs(c or 0) > 1e-6 for c in chk): off.append('expected does not add up to the floor')
print('SOAR tab = the same math from reps_layers_2026.csv:', 'ok' if not off else f'OFF {off}', '|', ', '.join(f'{r} {want[r][2]:+.1%}' for r in reps_))
fails += len(off)

print(f'{fails} problems')
sys.exit(1 if fails else 0)
