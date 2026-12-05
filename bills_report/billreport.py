"""Step 2 of the bills statement: plain-language bill report (outstanding statement) from the bill history workbook
made by bills2xl.py, with the opening bills (bills brought in before the books start) added as raised bills.
usage: python billreport.py <Bill History xlsx> <out xlsx> [--opening <TDL "Opening bills" file>]
                            [--books-from 2026-04-01] [--base INR]
--opening accepts the ASCII export (.txt) or the older XML export."""
import argparse, csv, io, re, sys
import numpy as np
from pathlib import Path
import pandas as pd

ap = argparse.ArgumentParser(); ap.add_argument('src'); ap.add_argument('out')
ap.add_argument('--books-from', default=None, help='first day of the Tally books (opening bills date from before it)')
ap.add_argument('--opening', default=None, help='TDL "Opening bills" export (File 3)')
ap.add_argument('--base', default='AED', help='base currency of the company (AED, INR ...)')
A = ap.parse_args(); src, out = A.src, A.out; BASE = A.base
chk = pd.read_excel(src, 'Checks').set_index('Check')['Value']
d = pd.read_excel(src, 'Bill History')
asof = pd.to_datetime(chk['To'], format='%d-%b-%y')
start = pd.to_datetime(chk['From'], format='%d-%b-%y')
books = pd.Timestamp(A.books_from) if A.books_from else start
d['Voucher Date'] = pd.to_datetime(d['Voucher Date'])

# opening bills (TDL File 3): each becomes the "raised" row of its bill, dated on its bill date
n_open_in = 0
if A.opening:
    raw = Path(A.opening).read_bytes()
    txt = raw.decode('utf-16') if raw[:2] in (b'\xff\xfe', b'\xfe\xff') else raw.decode('utf-8-sig')
    if txt.lstrip().startswith('<ENVELOPE'):
        # XML export: one <DDCBOSIDE>..<DDCBOOPENFX> run of 10 tags per bill
        import html
        order = ['DDCBOSIDE', 'DDCBOLED', 'DDCBOGRP', 'DDCBOREF', 'DDCBODATE', 'DDCBODUE',
                 'DDCBOOPEN', 'DDCBOPEND', 'DDCBOPENDFX', 'DDCBOOPENFX']
        rows, cur = [], None
        for tag, val in re.findall(r'<(DDCBO\w+)>(.*?)</\1>', txt, flags=re.S):
            if tag == 'DDCBOSIDE':
                cur = {}; rows.append(cur)
            if cur is not None and tag in order:
                cur[tag] = html.unescape(val).strip()
        rows = [[r.get(k, '') for k in order] for r in rows]
        ctl = re.search(r'<DDCBOPROWS>(\d+)</DDCBOPROWS>', txt)
        if ctl and int(ctl.group(1)) != len(rows):
            sys.exit(f'Opening bills XML: read {len(rows)} bills, CONTROL says {ctl.group(1)}')
    else:
        rows = [r for r in csv.reader(io.StringIO(txt)) if r and r[0] not in ('CONTROL', 'Side', '')]
    op = pd.DataFrame([r[:10] for r in rows], columns=['Side', 'Ledger', 'Group', 'Bill Ref', 'Bill Date', 'Due',
                                                       'Open Base', 'Pend Base', 'Pend Fx', 'Open Fx'])
    op = op[op.Ledger.isin(set(d.Ledger))]
    m = op['Open Fx'].str.strip().str.extract(r'^(-?)\s*([A-Z]{3})?[^\d-]*(-?[\d,]+\.?\d*)$')
    fxv = pd.to_numeric(m[2].str.replace(',', ''), errors='coerce').abs()
    base = pd.to_numeric(op['Open Base'].str.replace(',', ''), errors='coerce')
    add = pd.DataFrame({'Voucher Date': pd.to_datetime(op['Bill Date'], format='%d-%b-%y', errors='coerce'),
                        'Voucher Type': 'Opening bill', 'Voucher Number': '', 'Reference No': '',
                        'Narration': 'Opening bill brought forward from before ' + books.strftime('%d-%b-%Y'),
                        'Voucher GUID': '', 'Ledger': op.Ledger, 'Bill Type': 'New Ref', 'Bill Ref': op['Bill Ref'],
                        'Bill Amount Base': base, 'Forex Currency': m[1].fillna('').replace('', 'BASE'),
                        'Forex Amount': fxv * np.sign(base)})
    # the bill history's Bill Ref may be read as a number: compare as text
    d['Bill Ref'] = d['Bill Ref'].astype(str).str.replace(r'\.0$', '', regex=True)
    d = pd.concat([add, d], ignore_index=True)
    n_open_in = len(add)
d['Bill Ref'] = d['Bill Ref'].astype(str).str.replace(r'\.0$', '', regex=True)
d['Voucher Number'] = d['Voucher Number'].fillna('').astype(str)
d['fx'] = np.where(d['Forex Currency'] != 'BASE', d['Forex Amount'], 0.0)
# each ledger is in ONE currency: a bill with only exchange-difference lines must not switch to AED
# taken from the vouchers only: a base-currency ledger can hold a few old opening bills in USD/EUR
lcy = d[(d['Forex Currency'] != 'BASE') & (d['Voucher Type'] != 'Opening bill')].groupby('Ledger')['Forex Currency'].agg(lambda s: s.mode().iat[0])

# side per ledger: bills raised as credits = supplier (we owe them); as debits = customer (they owe us)
nr = d[d['Bill Type'] == 'New Ref']
side = nr.groupby('Ledger')['Bill Amount Base'].sum().apply(lambda v: 'Supplier' if v > 0 else 'Customer')
d['Side'] = d['Ledger'].map(side).fillna('Supplier')
f = np.where(d['Side'] == 'Supplier', 1, -1)          # +ve = owed on the bill
d['owe_base'] = d['Bill Amount Base'] * f
d['owe_fx'] = d['fx'] * f

pay_types = {'Payment', 'Receipt'}
note_types = {'Debit Note', 'Credit Note', 'Hotel-DN'}
vt = d['Voucher Type']
# a New Ref made by a payment (or one that reduces what is owed) is not a bill being raised
d['What'] = np.select(
    [(d['Bill Type'] == 'New Ref') & ~vt.isin(pay_types) & ~vt.isin(note_types) & (d['owe_base'] >= 0),
     vt.isin(pay_types) & (d['owe_base'] < 0), vt.isin(note_types),
     vt.str.contains('Forex', case=False)],
    ['Raised', 'Paid', 'Debit/credit note', 'Exchange difference'], 'Other adjustment')
# a payment that adds to the bill (refund back) is an adjustment, not a payment
d['Ref'] = d['Ledger'] + '|' + d['Bill Ref'].astype(str)

# Payments booked against a placeholder bill (e.g. "Inr 1crore") and later applied to the invoices by a
# settlement journal: the placeholder has payments but no bill raised on it, and the journal moves the
# money from the placeholder to each invoice. Those journal lines are the real payment of each invoice.
# A journal is also treated as a payment when it clears 5 or more bills at once and its net effect
# is a payment (e.g. "Being Payment ... NEFT" journals that credit the bank directly).
jl = d['Voucher Type'].str.contains('Journal', case=False)
# placeholder = a bill whose payments are more than any invoice raised on it outside journals
# compared in the ledger's own currency: in base currency a rate change makes a full payment look larger
_v = np.where(d.Ledger.isin(lcy.index), d.owe_fx, d.owe_base)
d['_own'] = _v
_pay = -d[d['Voucher Type'].isin(pay_types) & (d.owe_base < 0)].groupby('Ref')['_own'].sum()
_inv = d[(d['Bill Type'] == 'New Ref') & ~jl & (d.owe_base > 0)].groupby('Ref')['_own'].sum()
_cmp = pd.concat([_pay.rename('pay'), _inv.rename('inv')], axis=1).fillna(0)
holder = set(_cmp[_cmp.pay > _cmp.inv + 0.5].index)
js = d[jl].groupby('Voucher GUID').agg(n=('Ref', 'nunique'), net=('owe_base', 'sum'))
bulk_v = set(js[(js.n >= 5) & (js.net < 0)].index)
settle_v = set(d.loc[jl & d.Ref.isin(holder) & (d.owe_base > 0), 'Voucher GUID']) | bulk_v
d['Settlement Journal'] = jl & d['Voucher GUID'].isin(settle_v)
d.loc[d['Settlement Journal'] & ~d.Ref.isin(holder) & (d.owe_base < 0), 'What'] = 'Paid'
d.loc[d['Settlement Journal'] & d.Ref.isin(holder) & (d.owe_base > 0), 'What'] = 'Applied to bills'
d['Holder'] = d.Ref.isin(set(d.loc[d.What == 'Applied to bills', 'Ref']))
d['Voucher'] = d['Voucher Type'] + ' ' + d['Voucher Number'].astype(str)

def agg(g):
    r = g[g.What == 'Raised']; p = g[g.What == 'Paid']; n = g[g.What == 'Debit/credit note']
    o = g[g.What.isin(['Other adjustment', 'Exchange difference'])]
    ccy = [lcy[g.Ledger.iat[0]]] if g.Ledger.iat[0] in lcy.index else []
    return pd.Series({
        'Party': g.Ledger.iat[0], 'Side': g.Side.iat[0], 'Bill No': g['Bill Ref'].iat[0],
        'Currency': ', '.join(ccy) or BASE,
        'Raised On': r['Voucher Date'].min(), 'Raised By': ', '.join(v.strip() for v in r.Voucher.unique()[:2]),
        'Bill Amount': r.owe_fx.sum() if ccy else r.owe_base.sum(),
        'Paid Amount': -p.owe_fx.sum() if ccy else -p.owe_base.sum(),
        'Debit/Credit Notes': -n.owe_fx.sum() if ccy else -n.owe_base.sum(),
        'Other Adjustments': -o.owe_fx.sum() if ccy else -o.owe_base.sum(),
        'Outstanding': g.owe_fx.sum() if ccy else g.owe_base.sum(),
        'Outstanding Base': g.owe_base.sum(),
        'No of Payments': p['Voucher GUID'].nunique(),
        'First Paid On': p['Voucher Date'].min(), 'Last Paid On': p['Voucher Date'].max(),
        'Paid By': ', '.join(p.Voucher.unique()[:3]) + (' ...' if p.Voucher.nunique() > 3 else ''),
        'Last Activity': g['Voucher Date'].max(),
        'Narration': (r.Narration.iat[0] if len(r) else g.Narration.iat[0]),
        'Holder': bool(g.Holder.any()),
        'Has New Ref': bool((g['Bill Type'] == 'New Ref').any()),
        'Via Journal': bool((p['Settlement Journal']).any()),
    })

b = d.groupby('Ref', sort=False).apply(agg, include_groups=False).reset_index(drop=True)
for c in ['Bill Amount', 'Paid Amount', 'Debit/Credit Notes', 'Other Adjustments', 'Outstanding', 'Outstanding Base']:
    b[c] = b[c].round(2) + 0.0
raised_in = b['Raised On'].notna()
clear = (b.Outstanding.abs() < 0.01) & (b['Outstanding Base'].abs() < 1)
paid = b['Paid Amount'] > 0.005
b['Status'] = np.select(
    [~raised_in,
     clear & paid, clear & ~paid,
     b.Outstanding < 0,
     paid, ~paid],
    ['Opening bill from before ' + books.strftime('%d-%b-%Y'),
     'Paid in full', 'Closed by debit/credit note (no payment)',
     'Overpaid / credit in our favour',
     'Part paid - balance open', 'Not paid - open'], default='')
# a pre-period bill is still open or closed: say which
pre = ~raised_in & ~b['Has New Ref']
noinv = ~raised_in & b['Has New Ref']
b.loc[noinv & clear, 'Status'] = 'Debit/credit note or advance - fully used against bills'
b.loc[noinv & ~clear, 'Status'] = np.where(b.loc[noinv & ~clear, 'Outstanding'] < 0, 'Debit/credit note or advance - balance not yet used', 'Debit/credit note or advance - reversed / balance due')
b.loc[pre, 'Status'] = 'Opening bill from before ' + books.strftime('%d-%b-%Y') + ' - original amount not in this file'
# payments on account held on a placeholder bill and applied to invoices by settlement journals
b.loc[b.Holder, 'Status'] = 'Payment on account - applied to bills by settlement journal'
# customer wording
cust = b.Side == 'Customer'
b.loc[cust & (b.Status == 'Overpaid / credit in our favour'), 'Status'] = 'Customer overpaid / credit owed to customer'
b.loc[~cust & (b.Status == 'Overpaid / credit in our favour'), 'Status'] = 'Overpaid to supplier / credit due from supplier'

b['Days to Pay'] = np.where(b.Status == 'Paid in full', (b['Last Paid On'] - b['Raised On']).dt.days, np.nan)
openm = b.Status.isin(['Part paid - balance open', 'Not paid - open'])
b['Days Open (as on ' + asof.strftime('%d-%b-%Y') + ')'] = np.where(openm, (asof - b['Raised On']).dt.days, np.nan)
dopen = 'Days Open (as on ' + asof.strftime('%d-%b-%Y') + ')'

def bucket(x, edges=(30, 60, 90, 180)):
    if pd.isna(x): return ''
    lo = 0
    for e in edges:
        if x <= e: return f'{lo}-{e} days'
        lo = e + 1
    return f'Over {edges[-1]} days'
b['Payment Speed'] = b['Days to Pay'].apply(bucket)
b['Age Band'] = b[dopen].apply(bucket)

cols = ['Party', 'Bill No', 'Status', 'Currency', 'Raised On', 'Bill Amount', 'Paid Amount', 'Debit/Credit Notes',
        'Other Adjustments', 'Outstanding', 'Outstanding Base', 'First Paid On', 'Last Paid On', 'No of Payments',
        'Days to Pay', 'Payment Speed', dopen, 'Age Band', 'Raised By', 'Paid By', 'Last Activity', 'Narration']
b = b[cols].sort_values(['Party', 'Raised On', 'Bill No'])

open_b = b[openm.reindex(b.index)].sort_values(dopen, ascending=False)
paid_b = b[b.Status == 'Paid in full'].sort_values('Last Paid On')
other_b = b[~b.Status.isin(['Paid in full', 'Part paid - balance open', 'Not paid - open'])]

# payments: which bills each payment settled
p = d[d.What == 'Paid'].copy()
_appl = set(d.loc[d.What == 'Applied to bills', 'Voucher GUID'])
p['Kind'] = np.where(p['Voucher GUID'].isin(_appl), 'Settlement journal (applies payments on account to bills)',
             np.where(p['Settlement Journal'], 'Payment by journal (clears many bills)',
             np.where(p.Ref.isin(holder), 'Payment on account (placeholder bill)', 'Payment against bills')))
pay = p.groupby(['Ledger', 'Voucher GUID']).agg(
    **{'Paid On': ('Voucher Date', 'first'), 'Voucher': ('Voucher', 'first'), 'Kind': ('Kind', 'first'),
       'Amount': ('owe_fx', lambda s: -s.sum()), 'Amount Base': ('owe_base', lambda s: -s.sum()),
       'No of Bills': ('Bill Ref', 'nunique'),
       'Bills Paid': ('Bill Ref', lambda s: ', '.join(map(str, s.unique()[:20])) + (' ...' if s.nunique() > 20 else '')),
       'Narration': ('Narration', 'first')}).reset_index().rename(columns={'Ledger': 'Party'}).drop(columns='Voucher GUID')
pay['Amount'] = pay.Amount.round(2) + 0.0; pay['Amount Base'] = pay['Amount Base'].round(2) + 0.0
pay = pay.sort_values('Paid On')

# summary
S = []
def add(a, v='', n=''): S.append([a, v, n])
for party, g in b.groupby('Party'):
    ccy = g.Currency.mode().iat[0]
    s_open = g[g.Status.isin(['Part paid - balance open', 'Not paid - open'])]
    s_paid = g[g.Status == 'Paid in full']
    add(f'{party}  ({g.index.size:,} bills, amounts in {ccy})')
    rin = g[g['Raised On'].notna() & ~g['Raised By'].str.contains('Opening bill', na=False)]
    add(f'Bills raised from {books:%d-%b-%Y}', f"{len(rin):,}", f"worth {rin['Bill Amount'].sum():,.2f}")
    add('Paid in full', f'{len(s_paid):,}', f"{s_paid['Bill Amount'].sum():,.2f}")
    add('Closed by debit/credit note, no payment', f"{(g.Status == 'Closed by debit/credit note (no payment)').sum():,}")
    add('Not paid - open', f"{(g.Status == 'Not paid - open').sum():,}", f"outstanding {g.loc[g.Status == 'Not paid - open', 'Outstanding'].sum():,.2f}")
    add('Part paid - balance open', f"{(g.Status == 'Part paid - balance open').sum():,}", f"outstanding {g.loc[g.Status == 'Part paid - balance open', 'Outstanding'].sum():,.2f}")
    add('TOTAL OUTSTANDING on open bills', f"{s_open.Outstanding.sum():,.2f} {ccy}", f"{BASE} {s_open['Outstanding Base'].sum():,.2f}")
    ov = g[g.Status.str.startswith('Overpaid') | g.Status.str.startswith('Customer overpaid')]
    add('Overpaid / credit balances', f'{len(ov):,}', f'{ov.Outstanding.sum():,.2f}')
    h = g[g.Status.str.startswith('Payment on account')]
    if len(h):
        add('Payments on account (placeholder bills)', f'{len(h):,}',
            f"{-h.Outstanding.sum():,.2f} paid but not yet applied to bills (plus = still to apply); bills are paid from these by settlement journals")
    pre = g[g.Status.str.startswith('Opening bill from before')]
    if len(pre):
        add(f'Opening bills from before {books:%d-%b-%Y} - original amount not in this file', f'{len(pre):,}',
            f"{-pre.Outstanding.sum():,.2f} paid or adjusted against them in this period. To show their date and amount, "
            f"export the TDL 'Opening bills' file and add it to this report")
    if n_open_in:
        x = g[g['Raised By'].str.contains('Opening bill', na=False)]
        add(f'Opening bills from before {books:%d-%b-%Y} (from the Opening bills file)', f'{len(x):,}',
            f"worth {x['Bill Amount'].sum():,.2f}; still outstanding {x.Outstanding.sum():,.2f}")
    if len(s_paid):
        add('Average days from bill to full payment', f"{s_paid['Days to Pay'].mean():.0f}", f"median {s_paid['Days to Pay'].median():.0f}, slowest {s_paid['Days to Pay'].max():.0f}")
    add('')
    add('How fast bills were paid', 'Bills', 'Amount')
    for k in ['0-30 days', '31-60 days', '61-90 days', '91-180 days', 'Over 180 days']:
        x = s_paid[s_paid['Payment Speed'] == k]; add('   ' + k, f'{len(x):,}', f"{x['Bill Amount'].sum():,.2f}")
    add('')
    add(f'Open bills by age (as on {asof:%d-%b-%Y})', 'Bills', 'Outstanding')
    for k in ['0-30 days', '31-60 days', '61-90 days', '91-180 days', 'Over 180 days']:
        x = s_open[s_open['Age Band'] == k]; add('   ' + k, f'{len(x):,}', f"{x.Outstanding.sum():,.2f}")
    add('')
add('ABOUT THIS REPORT')
add('Source', f"Tally bill-wise allocations, {chk['Company']}", f"{chk['From']} to {chk['To']}, scope {chk['Scope']}")
add('Ties to Tally', f"{int(chk['Rows read']):,} of {int(chk['Rows in file (CONTROL)']):,} lines read", f"total {chk['Bill amount total read']} = Tally {chk['Bill amount total (CONTROL)']}")
add('Outstanding', 'Plus = we owe the supplier / customer owes us', 'Minus = the other way round')
add('Days to Pay', 'From the bill date to the date of the last payment that cleared it', 'Where payments are first held on account, the bill counts as paid on the date of the settlement journal that applied the money to it')
add('Days Open', f'From the bill date to {asof:%d-%b-%Y}')
add('Amounts', f'In each ledger currency (see Currency); the {BASE} columns are the base-currency value', 'Exchange differences are left out of foreign-currency figures')
summary = pd.DataFrame(S, columns=['Item', 'Count / Value', 'Amount / Note'])

with pd.ExcelWriter(out, engine='xlsxwriter', datetime_format='dd-mmm-yyyy', date_format='dd-mmm-yyyy') as xw:
    wb = xw.book
    num = wb.add_format({'num_format': '#,##0.00;[Red]-#,##0.00'})
    int_ = wb.add_format({'num_format': '#,##0'})
    hdr = wb.add_format({'bold': True, 'bg_color': '#1F4E78', 'font_color': 'white', 'text_wrap': True, 'valign': 'top', 'border': 1})
    bold = wb.add_format({'bold': True, 'font_size': 12})
    sheets = [('Summary', summary), ('Open Bills', open_b), ('Paid Bills', paid_b), ('Payments', pay),
              ('All Bills', b), ('Other Bills', other_b)]
    for name, df in sheets:
        df = df.rename(columns=lambda c: c[:-5] + ' ' + BASE if isinstance(c, str) and c.endswith(' Base') else c)
        df.to_excel(xw, sheet_name=name, index=False)
        ws = xw.sheets[name]
        for i, c in enumerate(df.columns): ws.write(0, i, c, hdr)
        ws.freeze_panes(1, 2 if name != 'Summary' else 0)
        if name == 'Summary':
            ws.set_column(0, 0, 48); ws.set_column(1, 1, 30); ws.set_column(2, 2, 70)
            for i, it in enumerate(summary.Item):
                if it and not it.startswith('   ') and summary['Count / Value'].iat[i] in ('', 'Bills'):
                    ws.write(i + 1, 0, it, bold)
            continue
        ws.autofilter(0, 0, len(df), len(df.columns) - 1)
        for i, c in enumerate(df.columns):
            w, fm = 14, None
            if df[c].dtype.kind == 'f' and not c.startswith('Days'): fm = num
            if c.startswith('Days') or c.startswith('No of'): fm = int_
            if c in ('Party', 'Status', 'Raised By', 'Paid By', 'Bills Paid'): w = 30
            if c == 'Status': w = 34
            if c == 'Narration': w = 70
            ws.set_column(i, i, w, fm)
print(summary.to_string(index=False))
print('open', len(open_b), 'paid', len(paid_b), 'other', len(other_b), 'payments', len(pay))
print('written', out)
