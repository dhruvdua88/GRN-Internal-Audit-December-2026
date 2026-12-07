"""Step 1 of the bills statement: the TDL "Bill history" export -> a workbook (sheets Checks, Bill History, Per Bill).
usage: python bills2xl.py "<Bill history .txt>" ["<Bill history .txt>" ...] "<out .xlsx>"
One file, or several files of the same scope for consecutive periods - "DDCO Export All (fast)" with
"One file per month" writes one bill history per month. An argument may also be a folder (every "*bill history*.txt"
in it) or a pattern with * (quote it). The files are put in date order and read as one history; they must not overlap,
and a gap between two of them is reported on the Checks sheet. With several files a "Files" sheet lists each one.
Reads the 13-column file (bills v1-v4), 20 columns (bills v5: + 7 booking fields) and 21 (bills v6/v7: + UDF Date 27551).
bills v7 adds rows with Bill Type "Unallocated" (part of a ledger line not set against a bill).
Group exports before v7 repeated a voucher once per in-scope ledger on it: those repeats are dropped
(only where the voucher's whole block of rows appears again unchanged) and counted on the Checks sheet.
Then run billreport.py on the workbook (step 2)."""
import csv, glob, io, re, sys
from pathlib import Path
import pandas as pd

if len(sys.argv) < 3:
    sys.exit(__doc__)
out = Path(sys.argv[-1])
srcs = []
for a in sys.argv[1:-1]:
    if Path(a).is_dir():
        srcs += sorted(q for q in Path(a).iterdir() if q.suffix.lower() == '.txt' and 'bill history' in q.name.lower())
    elif any(ch in a for ch in '*?['):
        srcs += sorted(Path(x) for x in glob.glob(a))
    else:
        srcs.append(Path(a))
if not srcs:
    sys.exit('No bill history file found in: ' + ', '.join(sys.argv[1:-1]))
if out.suffix.lower() != '.xlsx':
    sys.exit(f'The last argument is the workbook to write and must end in .xlsx (got "{out.name}").')
# narrations may hold line breaks: a record starts only where a line opens with "date"," or "CONTROL"
start = re.compile(r'^\s*"(\d{1,2}-[A-Z][a-z]{2}-\d{2}|CONTROL|Voucher Date)",')
guid = re.compile(r'^(?P<head>.*?),"(?P<g>[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}-[0-9a-f]{8})",(?P<tail>.*)$')


def fnum(v):
    try:
        return float(str(v).replace(',', '') or 0)
    except ValueError:
        return 0.0


def read_file(src):
    """One export -> (data rows, CONTROL line as a dict, repeated rows dropped)."""
    raw = src.read_bytes()
    txt = raw.decode('utf-16') if raw[:2] in (b'\xff\xfe', b'\xfe\xff') else raw.decode('utf-8-sig')
    recs = []
    for ln in txt.splitlines():
        if start.match(ln) or not recs:
            recs.append(ln.strip())
        else:
            recs[-1] += ' | ' + ln.strip()
    rows = []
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
    cd = dict(zip(ctl[0][1::2], ctl[0][2::2])) if ctl else {}
    if data and data[0][0] == 'Voucher Date':
        data = data[1:]
    # pre-v7 group exports: a voucher with two in-scope ledgers came out twice, as two identical blocks
    repeats = 0
    _lv = re.search(r'v(\d+)', cd.get('Layout', ''), re.I)          # compare the number: 'bills v10' is after v7
    if not _lv or int(_lv.group(1)) < 7:
        runs = {}                                   # GUID -> list of contiguous blocks of rows
        for i, r in enumerate(data):
            g_ = r[5] if len(r) > 5 else ''
            blocks = runs.setdefault(g_, [])
            if blocks and blocks[-1][-1][0] == i - 1:
                blocks[-1].append((i, tuple(r)))
            else:
                blocks.append([(i, tuple(r))])
        drop = set()
        for g_, blocks in runs.items():
            if g_ and len(blocks) > 1:
                first = [t for _, t in blocks[0]]
                for b in blocks[1:]:
                    if [t for _, t in b] == first:
                        drop.update(i for i, _ in b)
        repeats = len(drop)
        data = [r for i, r in enumerate(data) if i not in drop]
    return data, cd, repeats


def pdate(v):
    return pd.to_datetime(v, format='%d-%b-%y', errors='coerce')


hdr = ['Voucher Date', 'Voucher Type', 'Voucher Number', 'Reference No', 'Narration', 'Voucher GUID', 'Ledger',
       'Bill Type', 'Bill Ref', 'Bill Amount Base', 'Bill Forex Text', 'Due or Credit Period', 'Ledger Line Amount Base']
# bills v5: 7 booking columns (GRN booking UDFs) after column 13; bills v6: an 8th, UDF Date 27551
UDF = ['Booking ID', 'Lead Pax', 'PAN', 'Started By', 'UDF Text 27519', 'UDF Date 27550', 'UDF Date 27574',
       'UDF Date 27551']
parts = sorted(((src,) + read_file(src) for src in srcs), key=lambda t: (pdate(t[2].get('From', '')), t[0].name))
# several files = one history: same scope and company, periods one after the other
if len(parts) > 1 and any(not cd for _, _, cd, _ in parts):
    sys.exit('Not a complete Tally export (the CONTROL line at the end is missing): ' +
             ', '.join(src.name for src, _, cd, _ in parts if not cd) + '. Export it again.')
for key in ('Scope', 'Company'):
    vals = sorted({cd.get(key, '') for _, _, cd, _ in parts})
    if len(vals) > 1:
        sys.exit(f'The files are not one history - they differ in {key}: ' + ' / '.join(vals))
period_notes, files_tbl = [], []
for k, (src, rows_, cd, rep_) in enumerate(parts):
    f_, t_ = pdate(cd.get('From', '')), pdate(cd.get('To', ''))
    if k:
        psrc, _, pcd, _ = parts[k - 1]
        pt = pdate(pcd.get('To', ''))
        if pd.notna(pt) and pd.notna(f_) and f_ <= pt:
            sys.exit(f'{psrc.name} ({pcd.get("From")} to {pcd.get("To")}) and {src.name} ({cd.get("From")} to '
                     f'{cd.get("To")}) overlap: the same vouchers would be counted twice. Give each period once.')
        if pd.notna(pt) and pd.notna(f_) and (f_ - pt).days > 1:
            period_notes.append(f'GAP: nothing from {pcd.get("To")} ({psrc.name}) to {cd.get("From")} ({src.name})')
    files_tbl.append([src.name, cd.get('From', ''), cd.get('To', ''), cd.get('Layout', ''), cd.get('Rows', ''),
                      len(rows_) + rep_, rep_, cd.get('Total', ''),
                      round(sum(fnum(r[9]) for r in rows_ if len(r) > 9), 2)])
data = [r for _, rows_, _, _ in parts for r in rows_]
repeats = sum(rep_ for _, _, _, rep_ in parts)
cd = dict(parts[0][2])
cd['To'] = parts[-1][2].get('To', '')
cd['Layout'] = ', '.join(dict.fromkeys(c.get('Layout', '') for _, _, c, _ in parts))
if len(parts) > 1:
    cd['Rows'] = sum(int(fnum(c.get('Rows', 0))) for _, _, c, _ in parts)
    cd['Total'] = round(sum(fnum(c.get('Total', 0)) for _, _, c, _ in parts), 2)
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

chk = pd.DataFrame([
    ['Files read', len(parts)],
    ['Periods of the files', 'one file' if len(parts) == 1 else ('; '.join(period_notes) or 'consecutive, no gap')],
    ['Rows in file (CONTROL)', cd.get('Rows', '')],
    ['Rows read', len(d)],
    ['Repeated voucher rows dropped (pre-v7 TDL)', repeats],
    ['Unallocated rows (v7)', int((d['Bill Type'] == 'Unallocated').sum())],
    ['Rows not read (wrong column count)', len(bad)],
    ['Bill amount total (CONTROL)', cd.get('Total', '')],
    ['Bill amount total read', round(d['Bill Amount Base'].sum(), 2)],
    ['Note on totals', 'CONTROL counts the repeated rows too: CONTROL - dropped rows = rows read' if repeats else ''],
    ['Scope', cd.get('Scope', '')], ['From', cd.get('From', '')], ['To', cd.get('To', '')],
    ['Company', cd.get('Company', '')], ['Layout', cd.get('Layout', '')],
    ['Ledgers', d['Ledger'].nunique()], ['Bills', len(s)],
    ['Sign', 'Amounts: negative = Dr, positive = Cr (as Tally stores them)'],
    ['Note', 'Ledger Line Amount repeats on every bill row of the same ledger line: add up Bill Amount, not Ledger Line Amount.'],
], columns=['Check', 'Value'])
print(chk.to_string(index=False))

files_df = pd.DataFrame(files_tbl, columns=['File', 'From', 'To', 'Layout', 'Rows (CONTROL)', 'Rows in file',
                                              'Repeated rows dropped', 'Total (CONTROL)', 'Total read'])
sheets = [('Checks', chk), ('Bill History', d), ('Per Bill', s)] + ([('Files', files_df)] if len(parts) > 1 else [])
with pd.ExcelWriter(out, engine='xlsxwriter', datetime_format='dd-mmm-yy') as xw:
    for name, df in sheets:
        df.to_excel(xw, sheet_name=name, index=False)
        ws = xw.sheets[name]; wb = xw.book
        ws.freeze_panes(1, 0)
        if name != 'Checks': ws.autofilter(0, 0, len(df), len(df.columns) - 1)
        num = wb.add_format({'num_format': '#,##0.00;[Red]-#,##0.00'})
        for i, col in enumerate(df.columns):
            w = 12 if name != 'Checks' else 40
            if col in ('Narration', 'Status'): w = 60
            if col in ('Ledger', 'Voucher GUID', 'File'): w = 30 if name != 'Files' else 55
            fmt = num if df[col].dtype.kind == 'f' else None
            ws.set_column(i, i, w, fmt)
        if name == 'Bill History':
            ws.set_column(5, 5, 30, None, {'hidden': True})
print('written', out)
