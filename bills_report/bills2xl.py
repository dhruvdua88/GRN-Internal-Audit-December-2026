"""Step 1 of the bills statement: the TDL "Bill history" export -> a workbook (sheets Checks, Bill History, Per Bill).
usage: python bills2xl.py "<Bill history .txt>" "<out .xlsx>"
Reads the 13-column file (bills v1-v4), 20 columns (bills v5: + 7 booking fields) and 21 (bills v6: + UDF Date 27551).
Then run billreport.py on the workbook (step 2)."""
import csv, io, re, sys
from pathlib import Path
import pandas as pd

src = Path(sys.argv[1]); out = Path(sys.argv[2])
raw = src.read_bytes()
txt = raw.decode('utf-16')
# narrations may hold line breaks: a record starts only where a line opens with "date"," or "CONTROL"
start = re.compile(r'^\s*"(\d{1,2}-[A-Z][a-z]{2}-\d{2}|CONTROL|Voucher Date)",')
recs = []
for ln in txt.splitlines():
    if start.match(ln) or not recs:
        recs.append(ln.strip())
    else:
        recs[-1] += ' | ' + ln.strip()
rows = []
guid = re.compile(r'^(?P<head>.*?),"(?P<g>[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}-[0-9a-f]{8})",(?P<tail>.*)$')
for r in recs:
    p = next(csv.reader([r]))
    if p and p[0] != 'CONTROL' and len([x for x in p if x != '']) and len(p[:-1] if p[-1].strip() == '' else p) not in (13, 20, 21):
        # stray quotes in the narration: cut on the GUID instead
        m = guid.match(r)
        if m:
            h = next(csv.reader([m['head'] + ',']))[:4]
            narr = m['head'].split('","', 4)[-1].strip('"') if m['head'].count('","') >= 4 else ''
            t = next(csv.reader([m['tail']]))
            p = h + [narr, m['g']] + t
    rows.append(p)
rows = [r[:-1] if r and r[-1].strip() == '' else r for r in rows]
rows = [r for r in rows if any(c.strip() for c in r)]
ctl = [r for r in rows if r and r[0] == 'CONTROL']
data = [r for r in rows if r and r[0] != 'CONTROL']
hdr = ['Voucher Date', 'Voucher Type', 'Voucher Number', 'Reference No', 'Narration', 'Voucher GUID', 'Ledger',
       'Bill Type', 'Bill Ref', 'Bill Amount Base', 'Bill Forex Text', 'Due or Credit Period', 'Ledger Line Amount Base']
# bills v5: 7 booking columns (GRN booking UDFs) after column 13; bills v6: an 8th, UDF Date 27551
UDF = ['Booking ID', 'Lead Pax', 'PAN', 'Started By', 'UDF Text 27519', 'UDF Date 27550', 'UDF Date 27574',
       'UDF Date 27551']
if data and data[0][0] == 'Voucher Date':
    data = data[1:]
ncol = max((n for n in (21, 20) if any(len(r) == n for r in data)), default=13)
if ncol > 13: hdr = hdr + UDF[:ncol - 13]
data = [r + [''] * (ncol - len(r)) if len(r) in (13, 20) and len(r) < ncol else r for r in data]
bad = [r for r in data if len(r) != ncol]
print('rows', len(data), 'bad', len(bad))
for r in bad[:5]: print(len(r), r[:8])
good = [r for r in data if len(r) == ncol]
d = pd.DataFrame(good, columns=hdr)
d['Voucher Date'] = pd.to_datetime(d['Voucher Date'], format='%d-%b-%y', errors='coerce')
for c in ['Bill Amount Base', 'Ledger Line Amount Base']:
    d[c] = pd.to_numeric(d[c].str.replace(',', ''), errors='coerce')
# forex text: "<ccy> <amount>" or a plain number (base currency)
fx = d['Bill Forex Text'].str.strip()
m = fx.str.extract(r'^-?\s*([^\d\-\s]*?)\s*(-?[\d,]+\.?\d*)$')
cc = m[0].fillna('').str.extract(r'([A-Z]{3})$')[0].fillna('')
d.insert(11, 'Forex Currency', cc.replace('', 'BASE'))
d.insert(12, 'Forex Amount', pd.to_numeric(m[1].str.replace(',', ''), errors='coerce'))
# Tally prints the amount sign in the base column; carry it to the forex amount
d['Forex Amount'] = d['Forex Amount'].abs() * d['Bill Amount Base'].apply(lambda v: -1 if v < 0 else 1)
d['Dr/Cr'] = d['Bill Amount Base'].apply(lambda v: 'Dr' if v < 0 else 'Cr')

# per bill: net of all allocations in the period (-ve = Dr)
d['_fx'] = d['Forex Amount'].where(d['Forex Currency'] != 'BASE', 0)
g = d.groupby(['Ledger', 'Bill Ref'], dropna=False)
s = g.agg(First_Date=('Voucher Date', 'min'), Last_Date=('Voucher Date', 'max'), Rows=('Bill Amount Base', 'size'),
          New_Ref=('Bill Type', lambda t: (t == 'New Ref').sum()), Agst_Ref=('Bill Type', lambda t: (t == 'Agst Ref').sum()),
          Currency=('Forex Currency', lambda t: ', '.join(sorted(set(t) - {'BASE'})) or 'BASE'),
          Net_Base=('Bill Amount Base', 'sum'), Net_Forex=('_fx', 'sum')).reset_index()
s['Net_Base'] = s['Net_Base'].round(2); s['Net_Forex'] = s['Net_Forex'].round(2)
s['Status'] = s.apply(lambda r: 'Settled in period' if abs(r.Net_Base) < 0.01 else
                      ('Agst Ref with no New Ref in period (bill raised before From, or wrong ref)' if r.New_Ref == 0 and r.Agst_Ref > 0 else 'Open in period'), axis=1)
s.columns = [c.replace('_', ' ') for c in s.columns]

c = ctl[0] if ctl else []
cd = dict(zip(c[1::2], c[2::2])) if c else {}
chk = pd.DataFrame([
    ['Rows in file (CONTROL)', cd.get('Rows', '')],
    ['Rows read', len(d)],
    ['Rows not read (wrong column count)', len(bad)],
    ['Bill amount total (CONTROL)', cd.get('Total', '')],
    ['Bill amount total read', round(d['Bill Amount Base'].sum(), 2)],
    ['Scope', cd.get('Scope', '')], ['From', cd.get('From', '')], ['To', cd.get('To', '')],
    ['Company', cd.get('Company', '')], ['Layout', cd.get('Layout', '')],
    ['Ledgers', d['Ledger'].nunique()], ['Bills', len(s)],
    ['Sign', 'Amounts: negative = Dr, positive = Cr (as Tally stores them)'],
    ['Note', 'Ledger Line Amount repeats on every bill row of the same ledger line: add up Bill Amount, not Ledger Line Amount.'],
], columns=['Check', 'Value'])
print(chk.to_string(index=False))

with pd.ExcelWriter(out, engine='xlsxwriter', datetime_format='dd-mmm-yy') as xw:
    for name, df in [('Checks', chk), ('Bill History', d), ('Per Bill', s)]:
        df.to_excel(xw, sheet_name=name, index=False)
        ws = xw.sheets[name]; wb = xw.book
        ws.freeze_panes(1, 0)
        if name != 'Checks': ws.autofilter(0, 0, len(df), len(df.columns) - 1)
        num = wb.add_format({'num_format': '#,##0.00;[Red]-#,##0.00'})
        for i, col in enumerate(df.columns):
            w = 12 if name != 'Checks' else 40
            if col in ('Narration', 'Status'): w = 60
            if col in ('Ledger', 'Voucher GUID'): w = 30
            fmt = num if df[col].dtype.kind == 'f' else None
            ws.set_column(i, i, w, fmt)
        if name == 'Bill History':
            ws.set_column(5, 5, 30, None, {'hidden': True})
print('written', out)
