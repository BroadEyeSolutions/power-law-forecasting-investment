#!/usr/bin/env python3
"""Builds workbook/Forecasting-Investment_Workbook.xlsx from data/sample/ (Power Law Forecasting: Investment).
Every number on every tab is a live formula: type the year's totals on Inputs and every tab follows.
Run:  python3 workbook/build_workbook.py            (needs openpyxl)"""
import csv, os, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
OUT = os.path.join(ROOT, 'workbook', 'Forecasting-Investment_Workbook.xlsx')
rows = list(csv.DictReader(open(os.path.join(ROOT, 'data', 'sample', 'shares_2027.csv'))))
layers = list(csv.DictReader(open(os.path.join(ROOT, 'data', 'sample', 'layers.csv'))))
year = {r['input']: float(r['value']) for r in csv.DictReader(open(os.path.join(ROOT, 'data', 'sample', 'year_2027.csv')))}
N = len(rows); R0 = 2; R1 = R0 + N - 1                       # data rows on Shares, Daily and Actuals
PAID = [c[6:] for c in rows[0] if c.startswith('spend_')]
LK = [l['key'] for l in layers]; LN = {l['key']: l['layer'] for l in layers}
DOW = ['Sat', 'Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri']
NAVY = '0B1F3A'; GREY = 'F1F3F7'; RULE = 'D9DEE8'
F_HEAD = Font(bold=True, color='FFFFFF'); FILL_HEAD = PatternFill('solid', fgColor=NAVY)
F_IN = Font(color='1F4FD1', bold=True); FILL_IN = PatternFill('solid', fgColor='FFF4C2')
FILL_SAMPLE = PatternFill('solid', fgColor='EEF1F6'); FILL_OUT = PatternFill('solid', fgColor='E5E7EB'); FILL_TOT = PatternFill('solid', fgColor=GREY)
B_TOP = Border(top=Side(style='thin', color='8A94A6'))
USD = '$#,##0'; USD2 = '$#,##0.00'; NUM = '#,##0.0'; PCT = '0.0%'; INT = '#,##0'

wb = Workbook()
def sheet(title):
    ws = wb.create_sheet(title); ws.sheet_view.showGridLines = False; return ws
def head(ws, r, vals, c0=1):
    for i, v in enumerate(vals):
        x = ws.cell(r, c0 + i, v); x.font = F_HEAD; x.fill = FILL_HEAD; x.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
def note(ws, r, text, c=1, bold=False, size=11, color='3A4658'):
    x = ws.cell(r, c, text); x.font = Font(bold=bold, size=size, color=color); x.alignment = Alignment(wrap_text=False); return x
def name(n, ref): wb.defined_names[n] = DefinedName(n, attr_text=ref)

# ---------------------------------------------------------------- Start here
ws = wb.active; ws.title = 'Start here'; ws.sheet_view.showGridLines = False
lines = [
 ('Power Law Forecasting: Investment', True, 18),
 ('The working grids behind "Operationalize Your Marketing Forecast with Quarterly/Monthly/Weekly/Daily Targets" on powerlawperformance.com.', False, 11),
 ('', False, 11),
 ('How to use it', True, 13),
 ('1. On Inputs, type your year in the yellow cells: total spend, the part paid by invoice (not set by day), leads, submissions and approvals (or closed won).', False, 11),
 ('2. Every other tab follows: each day of the year by stage and lead type (Daily), a TLD for each stage (weeks down the side, Saturday to Friday across),', False, 11),
 ('   a TLX for each stage (weeks across, the lead types as rows), the quarters and months, the forecast against your actuals, and in-week against total.', False, 11),
 ('3. To compare, paste your daily actuals into the yellow cells on Actuals. Forecast vs actual and In-week vs total fill in.', False, 11),
 ('', False, 11),
 ('What the sample is', True, 13),
 ('Shares and Layers hold the sample year: an invented lead book, no client data. Typed in as they come, the Inputs give the article\'s numbers to the decimal.', False, 11),
 ('Each day\'s share of the year comes from how that stage posted, week by week and day by day, in the sample\'s last 52 weeks, with 2027\'s holidays marked.', False, 11),
 ('', False, 11),
 ('One simplification, on purpose', True, 13),
 ('Every lead type here converts at the same rates (cost per lead, lead to submission, submission to approval), so any year you type in stays consistent.', False, 11),
 ('So the TLD tabs, spend and leads match the article exactly, while the TLX for submissions and approvals, and What happened, split by each type\'s share of leads.', False, 11),
 ('Your own book won\'t convert evenly. Build your records into the PRO method\'s layers, read your own shares off your own last 52 weeks, and paste them into Shares and Layers.', False, 11),
 ('', False, 11),
 ('Tabs', True, 13),
 ('Inputs · Shares (sample) · Layers (sample) · Daily · TLD Spend · TLD Leads · TLD Submissions · TLD Approvals · TLX Spend · TLX Leads · TLX Submissions ·', False, 11),
 ('TLX Approvals · Quarters & months · Actuals · Forecast vs actual · In-week vs total · SOAR (2026, the sales reps)', False, 11),
 ('', False, 11),
 ('Weeks run Saturday to Friday. Week 1 holds Friday, January 1, 2027 alone; week 2 starts Saturday, January 2. Quarters are the calendar\'s.', False, 11),
 ('Broad Eye Solutions · powerlawperformance.com · MIT license', False, 10)]
for i, (t, b, s) in enumerate(lines, 1): note(ws, i, t, bold=b, size=s, color=NAVY if b else '3A4658')
ws.column_dimensions['A'].width = 160

# ---------------------------------------------------------------- Inputs
wi = sheet('Inputs'); wi.column_dimensions['A'].width = 46; wi.column_dimensions['B'].width = 18; wi.column_dimensions['C'].width = 70
note(wi, 1, 'Inputs: your year', bold=True, size=16, color=NAVY)
note(wi, 2, 'Type in the yellow cells. Everything else is a formula.')
inputs = [('Total spend for the year', 'total_spend', USD, 'TotalSpend', 'Everything the year costs, including events and lists paid by invoice.'),
          ('Of which paid by invoice (not set by day)', 'invoiced_spend', USD, 'InvoicedSpend', 'Events, lists and anything else billed, not spent by the day. Stays out of the daily grid.'),
          (None, None, None, None, None),
          ('Leads', 'leads', NUM, 'Leads', 'Counted on the day each lead is created.'),
          ('Submissions', 'submissions', NUM, 'Subs', 'Counted on the day the application is submitted (the SQL).'),
          ('Approvals (or closed won)', 'approvals', NUM, 'Appr', 'Counted on the day risk approves it (the RQO).')]
r = 4
for lab, key, fmt, nm, why in inputs:
    if lab is None:
        wi.cell(r, 1, 'Ad spend, set by day'); c = wi.cell(r, 2, '=TotalSpend-InvoicedSpend'); c.number_format = USD; wi.cell(r, 3, 'Total spend less the invoiced part. This is what the daily grid spreads.')
        name('AdSpend', f"Inputs!$B${r}"); r += 1; continue
    wi.cell(r, 1, lab); c = wi.cell(r, 2, round(year[key], 6)); c.number_format = fmt; c.font = F_IN; c.fill = FILL_IN; wi.cell(r, 3, why)
    name(nm, f"Inputs!$B${r}"); r += 1
r += 1; note(wi, r, 'The rates these give (the same for every lead type)', bold=True, size=12, color=NAVY); r += 1
for lab, f, fmt, nm in [('Cost per lead (total spend)', '=TotalSpend/Leads', USD2, 'CPL'), ('Submission rate (of leads)', '=Subs/Leads', PCT, 'SubRate'),
                        ('Approval rate (of leads)', '=Appr/Leads', PCT, 'ApprRate'), ('Submission to approval', '=Appr/Subs', PCT, None),
                        ('Cost per submission (total spend)', '=TotalSpend/Subs', USD2, None), ('Cost per approval (total spend)', '=TotalSpend/Appr', USD2, None)]:
    wi.cell(r, 1, lab); c = wi.cell(r, 2, f); c.number_format = fmt
    if nm: name(nm, f"Inputs!$B${r}")
    r += 1
r += 1; note(wi, r, 'Forecast vs actual: which quarter the day-of-week block reads', bold=True, size=12, color=NAVY); r += 1
wi.cell(r, 1, 'Quarter (1 to 4)'); c = wi.cell(r, 2, 1); c.font = F_IN; c.fill = FILL_IN; name('CompareQ', f"Inputs!$B${r}")
r += 2; note(wi, r, 'Sample defaults: $1,466,667 total, $95,333 by invoice, 13,467 leads, 1,931 submissions, 1,320 approvals (the year built in Generating a Marketing Forecast for the Year Ahead).', color='5B6B8C')

# ---------------------------------------------------------------- Shares (sample) and Layers (sample)
wsh = sheet('Shares (sample)')
cols = list(rows[0].keys())
labels = {'date': 'Date', 'week': 'Week', 'dow': 'Day', 'month': 'Month', 'quarter': 'Quarter', 'holiday': 'Holiday',
          'subs': 'Submissions: day\'s share of the year', 'appr': 'Approvals: day\'s share of the year',
          'landed_own_week': 'Share of a lead\'s submissions/approvals landed by the end of its own week',
          'landed_4_weeks': '… 4 weeks on', 'landed_12_weeks': '… 12 weeks on'}
for k in PAID: labels[f'spend_{k}'] = f'Ad spend · {LN[k]}: share of the year'
for k in LK: labels[f'leads_{k}'] = f'Leads · {LN[k]}: share of the year'
head(wsh, 1, [labels[c] for c in cols]); wsh.row_dimensions[1].height = 62
for i, rw in enumerate(rows):
    rr = R0 + i
    for j, c in enumerate(cols, 1):
        v = rw[c]
        if c == 'date': v = dt.date.fromisoformat(v)
        elif c in ('week', 'month', 'quarter'): v = int(v)
        elif c in ('dow', 'holiday'): v = v or None
        else: v = float(v)
        x = wsh.cell(rr, j, v)
        if c == 'date': x.number_format = 'ddd mmm d, yyyy'
        elif j > 6: x.number_format = '0.000000'; x.fill = FILL_SAMPLE
wsh.freeze_panes = 'G2'; wsh.column_dimensions['A'].width = 17; wsh.column_dimensions['F'].width = 18
for j in range(7, len(cols) + 1): wsh.column_dimensions[L(j)].width = 15
SC = {c: L(j) for j, c in enumerate(cols, 1)}          # Shares column letters

wl = sheet('Layers (sample)')
head(wl, 1, ['Key', 'Lead type', 'Level 1', 'Level 2', 'Level 3', 'Share of the year\'s leads', 'Share of the year\'s ad spend', 'How it posts'])
for i, l in enumerate(layers, 2):
    for j, c in enumerate(['key', 'layer', 'level_1', 'level_2', 'level_3', 'share_of_leads', 'share_of_ad_spend', 'posts'], 1):
        v = l[c]; v = float(v) if c.startswith('share') else (v or None); x = wl.cell(i, j, v)
        if c.startswith('share'): x.number_format = '0.0000%'; x.fill = FILL_SAMPLE
for j, w in enumerate([12, 18, 12, 12, 12, 16, 16, 12], 1): wl.column_dimensions[L(j)].width = w
LROW = {l['key']: i for i, l in enumerate(layers, 2)}

# ---------------------------------------------------------------- Daily
wd = sheet('Daily')
dcols = (['Date', 'Week', 'Day', 'Month', 'Quarter', 'Holiday'] + [f'Ad spend · {LN[k]}' for k in PAID] + ['Ad spend']
         + [f'Leads · {LN[k]}' for k in LK] + ['Leads', 'Submissions (as posted)', 'Approvals (as posted)',
            'What happened: submissions, every lead counted', '… by the end of its own week', '… 4 weeks on', '… 12 weeks on',
            'What happened: approvals, every lead counted', '… by the end of its own week', '… 4 weeks on', '… 12 weeks on'])
head(wd, 1, dcols); wd.row_dimensions[1].height = 62
DC = {}
c = 7
for k in PAID: DC[f'spend_{k}'] = L(c); c += 1
DC['spend'] = L(c); c += 1
for k in LK: DC[f'leads_{k}'] = L(c); c += 1
for key in ['leads', 'subs', 'appr', 'hs', 'hs_own', 'hs_4', 'hs_12', 'ha', 'ha_own', 'ha_4', 'ha_12']: DC[key] = L(c); c += 1
for i in range(N):
    rr = R0 + i
    for j, src in enumerate(['date', 'week', 'dow', 'month', 'quarter', 'holiday'], 1):
        x = wd.cell(rr, j, f"=IF('Shares (sample)'!{SC[src]}{rr}=\"\",\"\",'Shares (sample)'!{SC[src]}{rr})" if src == 'holiday' else f"='Shares (sample)'!{SC[src]}{rr}")
        if src == 'date': x.number_format = 'ddd mmm d, yyyy'
    for k in PAID: wd[f'{DC[f"spend_{k}"]}{rr}'] = f"=AdSpend*'Shares (sample)'!{SC[f'spend_{k}']}{rr}"
    wd[f"{DC['spend']}{rr}"] = f"=SUM({DC[f'spend_{PAID[0]}']}{rr}:{DC[f'spend_{PAID[-1]}']}{rr})"
    for k in LK: wd[f'{DC[f"leads_{k}"]}{rr}'] = f"=Leads*'Shares (sample)'!{SC[f'leads_{k}']}{rr}"
    wd[f"{DC['leads']}{rr}"] = f"=SUM({DC[f'leads_{LK[0]}']}{rr}:{DC[f'leads_{LK[-1]}']}{rr})"
    wd[f"{DC['subs']}{rr}"] = f"=Subs*'Shares (sample)'!{SC['subs']}{rr}"
    wd[f"{DC['appr']}{rr}"] = f"=Appr*'Shares (sample)'!{SC['appr']}{rr}"
    wd[f"{DC['hs']}{rr}"] = f"={DC['leads']}{rr}*SubRate"
    wd[f"{DC['ha']}{rr}"] = f"={DC['leads']}{rr}*ApprRate"
    for pre, base in (('hs', 'hs'), ('ha', 'ha')):
        for suf, sc in (('own', 'landed_own_week'), ('4', 'landed_4_weeks'), ('12', 'landed_12_weeks')):
            wd[f"{DC[f'{pre}_{suf}']}{rr}"] = f"={DC[base]}{rr}*'Shares (sample)'!{SC[sc]}{rr}"
    for key in DC:
        x = wd[f'{DC[key]}{rr}']; x.number_format = USD if key.startswith('spend') else NUM
tr = R1 + 1
wd.cell(tr, 1, 'Year').font = Font(bold=True)
for key in DC:
    x = wd[f'{DC[key]}{tr}']; x.value = f'=SUM({DC[key]}{R0}:{DC[key]}{R1})'; x.font = Font(bold=True); x.fill = FILL_TOT
    x.number_format = USD if key.startswith('spend') else NUM
wd.freeze_panes = 'G2'; wd.column_dimensions['A'].width = 17; wd.column_dimensions['F'].width = 18
for j in range(7, c): wd.column_dimensions[L(j)].width = 13
rng = lambda key: f"Daily!${DC[key]}${R0}:${DC[key]}${R1}"
WEEK, DAYC, MON, QTR = f"Daily!$B${R0}:$B${R1}", f"Daily!$C${R0}:$C${R1}", f"Daily!$D${R0}:$D${R1}", f"Daily!$E${R0}:$E${R1}"

# ---------------------------------------------------------------- TLD tabs
NW = max(int(r['week']) for r in rows)
first = {}
for r_ in rows: first.setdefault(int(r_['week']), r_['date'])
def tld(title, key, fmt, extra=None, happened=None):
    t = sheet(title)
    note(t, 1, f'{title}: weeks down the side, Saturday to Friday across, the year in the bottom-right cell', bold=True, size=14, color=NAVY)
    note(t, 2, 'Each cell is a SUMIFS of Daily. Greyed cells are days of 2026, outside the year.', color='5B6B8C')
    hdr = ['Week', 'Starts'] + DOW + ['Week total']
    if extra: hdr += [e[0] for e in extra]
    head(t, 4, hdr); top = 5
    for w in range(1, NW + 1):
        rr = top + w - 1; t.cell(rr, 1, w); x = t.cell(rr, 2, dt.date.fromisoformat(first[w])); x.number_format = 'mmm d'
        for j, d in enumerate(DOW):
            cc = t.cell(rr, 3 + j)
            if w == 1 and d != 'Fri': cc.fill = FILL_OUT; continue
            cc.value = f'=SUMIFS({rng(key)},{WEEK},$A{rr},{DAYC},"{d}")'; cc.number_format = fmt
        x = t.cell(rr, 10, f'=SUM(C{rr}:I{rr})'); x.number_format = fmt; x.font = Font(bold=True); x.fill = FILL_TOT
        if extra:
            for j, (_, f, efmt) in enumerate(extra):
                y = t.cell(rr, 11 + j, f.format(r=rr, w=f'$A{rr}')); y.number_format = efmt
    br = top + NW
    t.cell(br, 1, 'Year').font = Font(bold=True)
    for j in range(3, 11):
        x = t.cell(br, j, f'=SUM({L(j)}{top}:{L(j)}{br - 1})'); x.number_format = fmt; x.font = Font(bold=True); x.fill = FILL_TOT; x.border = B_TOP
    t.cell(br + 1, 9, 'Share of the week').font = Font(italic=True, color='5B6B8C')
    for j in range(3, 10):
        x = t.cell(br + 1, j, f'={L(j)}{br}/$J${br}'); x.number_format = PCT
    if happened:
        c0 = 12 + (len(extra) if extra else 0)
        note(t, 3, '', c=c0)
        t.cell(3, c0, 'What happened: locked to the day the lead was created (switch from What occurred)').font = Font(bold=True, color=NAVY)
        head(t, 4, DOW + ['Week total'], c0=c0)
        for w in range(1, NW + 1):
            rr = top + w - 1
            for j, d in enumerate(DOW):
                cc = t.cell(rr, c0 + j)
                if w == 1 and d != 'Fri': cc.fill = FILL_OUT; continue
                cc.value = f'=SUMIFS({rng(happened)},{WEEK},$A{rr},{DAYC},"{d}")'; cc.number_format = fmt
            x = t.cell(rr, c0 + 7, f'=SUM({L(c0)}{rr}:{L(c0 + 6)}{rr})'); x.number_format = fmt; x.font = Font(bold=True); x.fill = FILL_TOT
        for j in range(c0, c0 + 8):
            x = t.cell(br, j, f'=SUM({L(j)}{top}:{L(j)}{br - 1})'); x.number_format = fmt; x.font = Font(bold=True); x.fill = FILL_TOT; x.border = B_TOP
    t.freeze_panes = 'C5'; t.column_dimensions['A'].width = 7; t.column_dimensions['B'].width = 9
    for j in range(3, 30): t.column_dimensions[L(j)].width = 11.5
    return t, top, br
TLDR = {}
_, top, br = tld('TLD Spend', 'spend', USD, extra=[('Cost per lead', "=IFERROR(J{r}/'TLD Leads'!J{r},\"\")", USD2), ('Cost per submission', "=IFERROR(J{r}/'TLD Submissions'!J{r},\"\")", USD2), ('Cost per approval', "=IFERROR(J{r}/'TLD Approvals'!J{r},\"\")", USD2)])
tld('TLD Leads', 'leads', NUM, extra=[('Submission rate', "=IFERROR('TLD Submissions'!J{r}/J{r},\"\")", PCT), ('Approval rate', "=IFERROR('TLD Approvals'!J{r}/J{r},\"\")", PCT), ('Submission to approval', "=IFERROR('TLD Approvals'!J{r}/'TLD Submissions'!J{r},\"\")", PCT)])
tld('TLD Submissions', 'subs', NUM, happened='hs')
tld('TLD Approvals', 'appr', NUM, happened='ha')
TOP, BR = top, br

# ---------------------------------------------------------------- TLX tabs
def tlx(title, stage):
    t = sheet(title)
    note(t, 1, f'{title}: weeks across, the lead types as rows; the top row ties to the TLD', bold=True, size=14, color=NAVY)
    if stage in ('subs', 'appr'):
        note(t, 2, 'Every lead type converts at the same rate here, so each type\'s row is the TLD\'s week total times its share of the year\'s leads (Layers).', color='5B6B8C')
    else:
        note(t, 2, 'Each lead type\'s row is a SUMIFS of its own column on Daily.', color='5B6B8C')
    head(t, 4, ['Lead type'] + [f'Wk {w}' for w in range(1, NW + 1)] + ['Year'])
    t.cell(5, 1, 'Week starts').font = Font(italic=True, color='5B6B8C')
    for w in range(1, NW + 1):
        x = t.cell(5, 1 + w, dt.date.fromisoformat(first[w])); x.number_format = 'mmm d'; x.font = Font(italic=True, color='5B6B8C')
    keys = PAID if stage == 'spend' else LK
    fmt = USD if stage == 'spend' else NUM
    tree = []
    if stage == 'spend':
        tree = [('Ad spend', 0, None, 'total')] + [(LN[k], 1, k, 'leaf') for k in PAID]
    else:
        tree = [('Leads' if stage == 'leads' else ('Submissions' if stage == 'subs' else 'Approvals'), 0, None, 'total'),
                ('Brand', 1, None, ['meta', 'google', 'web', 'call_ads', 'call_site', 'call_main', 'events', 'list', 'sales', 'znaa']),
                ('Marketing', 2, None, ['meta', 'google', 'web', 'call_ads', 'call_site', 'call_main', 'events', 'list']),
                ('Online', 3, None, ['meta', 'google', 'web'])] + [(LN[k], 4, k, 'leaf') for k in ['meta', 'google', 'web']] + \
               [('Offline', 3, None, ['call_ads', 'call_site', 'call_main', 'events', 'list'])] + [(LN[k], 4, k, 'leaf') for k in ['call_ads', 'call_site', 'call_main', 'events', 'list']] + \
               [(LN['sales'], 2, 'sales', 'leaf'), (LN['znaa'], 2, 'znaa', 'leaf'), (LN['nb'], 1, 'nb', 'leaf')]
    rowof = {}; r = 6
    for lab, lvl, k, kind in tree:
        rowof[k or lab] = r; r += 1
    tld_title = {'spend': 'TLD Spend', 'leads': 'TLD Leads', 'subs': 'TLD Submissions', 'appr': 'TLD Approvals'}[stage]
    for lab, lvl, k, kind in tree:
        rr = rowof[k or lab]; x = t.cell(rr, 1, '   ' * lvl + lab)
        if kind != 'leaf': x.font = Font(bold=True)
        for w in range(1, NW + 1):
            col = L(1 + w); cc = t.cell(rr, 1 + w)
            if kind == 'total':
                cc.value = f"='{tld_title}'!$J${TOP + w - 1}"; cc.font = Font(bold=True); cc.fill = FILL_TOT
            elif kind == 'leaf':
                if stage in ('spend', 'leads'):
                    cc.value = f'=SUMIFS({rng(("spend_" if stage == "spend" else "leads_") + k)},{WEEK},{w})'
                else:
                    cc.value = f"={col}${rowof[tree[0][0]]}*'Layers (sample)'!$F${LROW[k]}"
            else:
                cc.value = '=' + '+'.join(f'{col}{rowof[c]}' for c in kind); cc.font = Font(bold=True)
            cc.number_format = fmt
        y = t.cell(rr, NW + 2, f'=SUM(B{rr}:{L(NW + 1)}{rr})'); y.number_format = fmt; y.font = Font(bold=True); y.fill = FILL_TOT
    chk = r + 1
    t.cell(chk, 1, 'Check: lead types add to the total (should be 0)').font = Font(italic=True, color='5B6B8C')
    leaves = [rowof[k] for lab, lvl, k, kind in tree if kind == 'leaf']
    for w in range(1, NW + 2):
        col = L(1 + w); x = t.cell(chk, 1 + w, f'=ROUND({col}{rowof[tree[0][0]]}-(' + '+'.join(f'{col}{q}' for q in leaves) + '),6)'); x.number_format = '0.0'
    t.freeze_panes = 'B6'; t.column_dimensions['A'].width = 28
    for j in range(2, NW + 3): t.column_dimensions[L(j)].width = 10.5
tlx('TLX Spend', 'spend'); tlx('TLX Leads', 'leads'); tlx('TLX Submissions', 'subs'); tlx('TLX Approvals', 'appr')

# ---------------------------------------------------------------- Quarters & months
q = sheet('Quarters & months')
note(q, 1, 'Quarters and months, read off the days', bold=True, size=14, color=NAVY)
hdr = ['Period', 'Ad spend', 'Leads', 'Submissions', 'Approvals', 'Ad spend per lead', 'Submission rate', 'Approval rate']
head(q, 3, hdr)
per = [(f'Q{i}', QTR, i) for i in range(1, 5)] + [('Year', None, None)] + \
      [(dt.date(2027, m, 1).strftime('%B'), MON, m) for m in range(1, 13)]
r = 4
for lab, crit, v in per:
    q.cell(r, 1, lab).font = Font(bold=lab.startswith('Q') or lab == 'Year')
    for j, key in enumerate(['spend', 'leads', 'subs', 'appr'], 2):
        f = f'=SUM({rng(key)})' if crit is None else f'=SUMIFS({rng(key)},{crit},{v})'
        x = q.cell(r, j, f); x.number_format = USD if key == 'spend' else NUM
        if lab == 'Year': x.fill = FILL_TOT; x.font = Font(bold=True)
    for j, f, fmt in [(6, f'=IFERROR(B{r}/C{r},"")', USD2), (7, f'=IFERROR(D{r}/C{r},"")', PCT), (8, f'=IFERROR(E{r}/C{r},"")', PCT)]:
        x = q.cell(r, j, f); x.number_format = fmt
    r += 1
    if lab == 'Year': r += 1
q.column_dimensions['A'].width = 14
for j in range(2, 9): q.column_dimensions[L(j)].width = 16

# ---------------------------------------------------------------- Actuals
a = sheet('Actuals')
note(a, 1, 'Actuals: paste each day as it closes (leave a day blank until it has)', bold=True, size=14, color=NAVY)
head(a, 2, ['Date', 'Week', 'Day', 'Quarter', 'Ad spend', 'Leads', 'Submissions', 'Approvals'])
for i in range(N):
    rr = 3 + i; src = R0 + i
    x = a.cell(rr, 1, f'=Daily!A{src}'); x.number_format = 'ddd mmm d, yyyy'
    a.cell(rr, 2, f'=Daily!B{src}'); a.cell(rr, 3, f'=Daily!C{src}'); a.cell(rr, 4, f'=Daily!E{src}')
    for j in range(5, 9):
        x = a.cell(rr, j); x.fill = FILL_IN; x.font = F_IN; x.number_format = USD if j == 5 else NUM
a.freeze_panes = 'E3'; a.column_dimensions['A'].width = 17
for j in range(2, 9): a.column_dimensions[L(j)].width = 13
AR0, AR1 = 3, 2 + N
arng = {'spend': f'Actuals!$E${AR0}:$E${AR1}', 'leads': f'Actuals!$F${AR0}:$F${AR1}', 'subs': f'Actuals!$G${AR0}:$G${AR1}', 'appr': f'Actuals!$H${AR0}:$H${AR1}'}
AWEEK, ADAY, AQTR = f'Actuals!$B${AR0}:$B${AR1}', f'Actuals!$C${AR0}:$C${AR1}', f'Actuals!$D${AR0}:$D${AR1}'

# ---------------------------------------------------------------- Forecast vs actual
fv = sheet('Forecast vs actual')
note(fv, 1, 'Forecast | Actual | Compare, by week and, for one quarter, by day of week', bold=True, size=14, color=NAVY)
note(fv, 2, 'Actual stays blank until Actuals has at least one day in that week. Compare is actual less forecast, and actual as a share of forecast.', color='5B6B8C')
stages = [('spend', 'Ad spend', USD), ('leads', 'Leads', NUM), ('subs', 'Submissions', NUM), ('appr', 'Approvals', NUM)]
c0 = 3
for i, (_, lab, _) in enumerate(stages):
    cc = c0 + i * 4; fv.merge_cells(start_row=4, start_column=cc, end_row=4, end_column=cc + 3)
    x = fv.cell(4, cc, lab); x.font = F_HEAD; x.fill = FILL_HEAD; x.alignment = Alignment(horizontal='center')
head(fv, 5, ['Week', 'Starts'] + ['Forecast', 'Actual', 'Difference', '% of forecast'] * 4)
for w in range(1, NW + 1):
    rr = 5 + w; fv.cell(rr, 1, w); x = fv.cell(rr, 2, dt.date.fromisoformat(first[w])); x.number_format = 'mmm d'
    for i, (key, lab, fmt) in enumerate(stages):
        cc = c0 + i * 4; F, A_, D_, P_ = (L(cc + n) for n in range(4))
        fv[f'{F}{rr}'] = f'=SUMIFS({rng(key)},{WEEK},$A{rr})'; fv[f'{F}{rr}'].number_format = fmt
        fv[f'{A_}{rr}'] = f'=IF(COUNTIFS({AWEEK},$A{rr},{arng[key]},"<>")=0,"",SUMIFS({arng[key]},{AWEEK},$A{rr}))'; fv[f'{A_}{rr}'].number_format = fmt
        fv[f'{D_}{rr}'] = f'=IF({A_}{rr}="","",{A_}{rr}-{F}{rr})'; fv[f'{D_}{rr}'].number_format = fmt
        fv[f'{P_}{rr}'] = f'=IF({A_}{rr}="","",IFERROR({A_}{rr}/{F}{rr},""))'; fv[f'{P_}{rr}'].number_format = PCT
dr = 5 + NW + 3
note(fv, dr, '=CONCATENATE("By day of week, Q",CompareQ," (set the quarter on Inputs)")', bold=True, size=12, color=NAVY)
for i, (_, lab, _) in enumerate(stages):
    cc = c0 + i * 4; fv.merge_cells(start_row=dr + 1, start_column=cc, end_row=dr + 1, end_column=cc + 3)
    x = fv.cell(dr + 1, cc, lab); x.font = F_HEAD; x.fill = FILL_HEAD; x.alignment = Alignment(horizontal='center')
head(fv, dr + 2, ['Day', ''] + ['Forecast', 'Actual', 'Difference', '% of forecast'] * 4)
for j, d in enumerate(DOW + ['Total']):
    rr = dr + 3 + j; fv.cell(rr, 1, d).font = Font(bold=d == 'Total')
    for i, (key, lab, fmt) in enumerate(stages):
        cc = c0 + i * 4; F, A_, D_, P_ = (L(cc + n) for n in range(4))
        if d == 'Total':
            fv[f'{F}{rr}'] = f'=SUM({F}{dr + 3}:{F}{rr - 1})'
            fv[f'{A_}{rr}'] = f'=IF(COUNT({A_}{dr + 3}:{A_}{rr - 1})=0,"",SUM({A_}{dr + 3}:{A_}{rr - 1}))'
        else:
            fv[f'{F}{rr}'] = f'=SUMIFS({rng(key)},{DAYC},$A{rr},{QTR},CompareQ)'
            fv[f'{A_}{rr}'] = f'=IF(COUNTIFS({ADAY},$A{rr},{AQTR},CompareQ,{arng[key]},"<>")=0,"",SUMIFS({arng[key]},{ADAY},$A{rr},{AQTR},CompareQ))'
        fv[f'{D_}{rr}'] = f'=IF({A_}{rr}="","",{A_}{rr}-{F}{rr})'
        fv[f'{P_}{rr}'] = f'=IF({A_}{rr}="","",IFERROR({A_}{rr}/{F}{rr},""))'
        for X in (F, A_, D_): fv[f'{X}{rr}'].number_format = fmt
        fv[f'{P_}{rr}'].number_format = PCT
fv.freeze_panes = 'C6'; fv.column_dimensions['A'].width = 8; fv.column_dimensions['B'].width = 9
for j in range(3, 19): fv.column_dimensions[L(j)].width = 12.5

# ---------------------------------------------------------------- In-week vs total
iw = sheet('In-week vs total')
note(iw, 1, 'In-week vs total: what occurred against what happened, week by week', bold=True, size=14, color=NAVY)
note(iw, 2, 'What occurred counts each stage on the day it posts, locked when the week ends. What happened follows each week\'s own leads, filling in as they land.', color='5B6B8C')
note(iw, 3, 'Landing follows the Fast curve from Sales Velocity: You Don\'t Have an Average You Have a Curve (about 90% inside two weeks), posting on business days only. Paste your own curve\'s landed shares into Shares to use yours.', color='5B6B8C')
for blk, (lab, c0b) in enumerate([('Submissions', 4), ('Approvals', 10)]):
    iw.merge_cells(start_row=5, start_column=c0b, end_row=5, end_column=c0b + 5)
    x = iw.cell(5, c0b, lab); x.font = F_HEAD; x.fill = FILL_HEAD; x.alignment = Alignment(horizontal='center')
head(iw, 6, ['Week', 'Starts', 'Leads'] + ['What occurred', 'What happened: by week\'s end', '… 4 weeks on', '… 12 weeks on', '… every lead counted', 'Share in by week\'s end'] * 2)
iw.row_dimensions[6].height = 48
for w in range(1, NW + 1):
    rr = 6 + w; iw.cell(rr, 1, w); x = iw.cell(rr, 2, dt.date.fromisoformat(first[w])); x.number_format = 'mmm d'
    x = iw.cell(rr, 3, f'=SUMIFS({rng("leads")},{WEEK},$A{rr})'); x.number_format = NUM
    for c0b, occ, pre in ((4, 'subs', 'hs'), (10, 'appr', 'ha')):
        for n, key in enumerate([occ, f'{pre}_own', f'{pre}_4', f'{pre}_12', pre]):
            x = iw.cell(rr, c0b + n, f'=SUMIFS({rng(key)},{WEEK},$A{rr})'); x.number_format = NUM
        x = iw.cell(rr, c0b + 5, f'=IFERROR({L(c0b + 1)}{rr}/{L(c0b + 4)}{rr},"")'); x.number_format = PCT
yr = 7 + NW
iw.cell(yr, 1, 'Year').font = Font(bold=True)
for j in range(3, 16):
    if j in (9, 15): continue
    x = iw.cell(yr, j, f'=SUM({L(j)}7:{L(j)}{yr - 1})'); x.number_format = NUM; x.font = Font(bold=True); x.fill = FILL_TOT; x.border = B_TOP
note(iw, yr + 2, 'Both reads add up to the same year. Sales reports from what occurred. Marketing decides where the next dollar goes from what happened.', color='5B6B8C')
iw.freeze_panes = 'D7'; iw.column_dimensions['A'].width = 7; iw.column_dimensions['B'].width = 9
for j in range(3, 16): iw.column_dimensions[L(j)].width = 13

# ---------------------------------------------------------------- SOAR (the 2026 people's book)
# Sales Over Average Rep, as "Close Rate Is Sales' Batting Average. SOAR Is Its VORP." builds it: each rep's leads by layer,
# times the floor's close rate on each layer, added up, is what the average rep would have closed on those leads.
RL = [r for r in csv.DictReader(open(os.path.join(ROOT, 'data', 'sample', 'reps_layers_2026.csv'))) if r['rep'].startswith('Rep ')]
SREPS = sorted({r['rep'] for r in RL})
SLAY = ['meta', 'google', 'web', 'list', 'nb', 'call_site', 'call_ads', 'call_main', 'znaa', 'events', 'partner_ref', 'manual']
SNAME = dict(LN, partner_ref='Partner referrals', manual='Manual entries')
SL_, SW_ = {}, {}
for r in RL:
    k = (r['rep'], r['layer']); SL_[k] = SL_.get(k, 0) + int(r['leads']); SW_[k] = SW_.get(k, 0) + int(r['closed_won'])
so = sheet('SOAR')
note(so, 1, 'SOAR: Sales Over Average Rep (the 2026 people\'s book, the 8 sales reps)', bold=True, size=14, color=NAVY)
note(so, 2, 'Each rep\'s leads by layer, times the floor\'s close rate on each layer, added up: what the average rep would have closed on those leads. SOAR = closed won minus that; the score = SOAR / expected.', color='5B6B8C')
note(so, 3, 'Yellow: the sample year (each lead counted for the first rep it was assigned to). Paste your own reps and layers over it; every other cell follows.', color='5B6B8C')
NC = len(SLAY); CT = 2 + NC                                     # layer columns B.., total column after them
def grid_head(r, title):
    note(so, r, title, bold=True, size=12, color=NAVY); head(so, r + 1, ['Rep'] + [SNAME[k] for k in SLAY] + ['Total']); so.row_dimensions[r + 1].height = 32
def floor_row(r, r0, r1, fmt):
    so.cell(r, 1, 'Floor').font = Font(bold=True)
    for j in range(2, CT + 1):
        x = so.cell(r, j, f'=SUM({L(j)}{r0}:{L(j)}{r1})'); x.number_format = fmt; x.font = Font(bold=True); x.fill = FILL_TOT; x.border = B_TOP
blocks = {}
r = 5
for key, title, src in (('leads', '1. Leads, by the first rep assigned and layer', SL_), ('won', '2. Closed won, by rep and layer', SW_)):
    grid_head(r, title); r0 = r + 2
    for i, rep in enumerate(SREPS):
        rr = r0 + i; so.cell(rr, 1, rep)
        for j, k in enumerate(SLAY, 2):
            x = so.cell(rr, j, src.get((rep, k), 0)); x.fill = FILL_IN; x.font = F_IN; x.number_format = INT
        x = so.cell(rr, CT, f'=SUM(B{rr}:{L(CT - 1)}{rr})'); x.number_format = INT
    r1 = r0 + len(SREPS) - 1; floor_row(r1 + 1, r0, r1, INT); blocks[key] = (r0, r1, r1 + 1); r = r1 + 4
note(so, r, '3. The floor\'s close rate on each layer (the baseline)', bold=True, size=12, color=NAVY)
head(so, r + 1, [''] + [SNAME[k] for k in SLAY] + ['Floor']); so.row_dimensions[r + 1].height = 32
RATE_R = r + 2; so.cell(RATE_R, 1, 'Close rate').font = Font(bold=True)
for j in range(2, CT + 1):
    x = so.cell(RATE_R, j, f'=IFERROR({L(j)}{blocks["won"][2]}/{L(j)}{blocks["leads"][2]},0)'); x.number_format = PCT
r = RATE_R + 3
grid_head(r, '4. Expected closed won: each rep\'s leads on a layer times the floor\'s close rate on it'); e0 = r + 2
for i, rep in enumerate(SREPS):
    rr = e0 + i; lr = blocks['leads'][0] + i; so.cell(rr, 1, rep)
    for j in range(2, CT):
        x = so.cell(rr, j, f'={L(j)}{lr}*{L(j)}${RATE_R}'); x.number_format = NUM
    x = so.cell(rr, CT, f'=SUM(B{rr}:{L(CT - 1)}{rr})'); x.number_format = NUM
e1 = e0 + len(SREPS) - 1; floor_row(e1 + 1, e0, e1, NUM)
r = e1 + 4
note(so, r, '5. SOAR: closed won against the average rep on the same leads', bold=True, size=12, color=NAVY)
head(so, r + 1, ['Rep', 'Leads', 'Closed won', 'Close rate', 'Expected', 'SOAR', 'Score', 'Rank on close rate', 'Rank on SOAR']); so.row_dimensions[r + 1].height = 32
s0 = r + 2; s1 = s0 + len(SREPS) - 1
for i, rep in enumerate(SREPS):
    rr = s0 + i; so.cell(rr, 1, rep)
    so.cell(rr, 2, f'={L(CT)}{blocks["leads"][0] + i}').number_format = INT
    so.cell(rr, 3, f'={L(CT)}{blocks["won"][0] + i}').number_format = INT
    so.cell(rr, 4, f'=IFERROR(C{rr}/B{rr},0)').number_format = PCT
    so.cell(rr, 5, f'={L(CT)}{e0 + i}').number_format = NUM
    so.cell(rr, 6, f'=C{rr}-E{rr}').number_format = '+#,##0.0;-#,##0.0;0.0'
    so.cell(rr, 7, f'=IFERROR(F{rr}/E{rr},0)').number_format = '+0.0%;-0.0%;0.0%'
    so.cell(rr, 8, f'=RANK(D{rr},$D${s0}:$D${s1})'); so.cell(rr, 9, f'=RANK(G{rr},$G${s0}:$G${s1})')
fr = s1 + 1; so.cell(fr, 1, 'Floor').font = Font(bold=True)
for j, fmt in ((2, INT), (3, INT), (5, NUM), (6, '+#,##0.0;-#,##0.0;0.0')):
    x = so.cell(fr, j, f'=SUM({L(j)}{s0}:{L(j)}{s1})'); x.number_format = fmt; x.font = Font(bold=True); x.fill = FILL_TOT; x.border = B_TOP
x = so.cell(fr, 4, f'=IFERROR(C{fr}/B{fr},0)'); x.number_format = PCT; x.font = Font(bold=True); x.fill = FILL_TOT; x.border = B_TOP
so.cell(fr + 1, 1, 'Check: expected adds up to the floor\'s closed won (should be 0)')
so.cell(fr + 1, 5, f'=ROUND(E{fr}-C{fr},6)').number_format = NUM
note(so, fr + 3, 'A score above zero: the rep closes more than the floor would have on the same leads. Below zero, fewer. Close rate counts the leads; SOAR counts the rep.', color='5B6B8C')
so.freeze_panes = 'B5'; so.column_dimensions['A'].width = 16
for j in range(2, CT + 1): so.column_dimensions[L(j)].width = 12
name('SOAR_TABLE', f"SOAR!$A${s0}:$I${s1}")

for t in wb.worksheets: t.sheet_properties.tabColor = {'Inputs': 'F2C14E', 'Actuals': 'F2C14E', 'SOAR': '2B8047'}.get(t.title, None)
wb.calculation.fullCalcOnLoad = True
wb.save(OUT); print('wrote', OUT)
