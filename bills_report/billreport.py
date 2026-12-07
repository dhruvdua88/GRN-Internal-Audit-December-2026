"""Step 2 of the bills statement: plain-language bill report (outstanding statement) from the bill history workbook
made by bills2xl.py, with the opening bills (bills brought in before the books start) added as raised bills.
usage: python billreport.py <Bill History xlsx> <out xlsx> [--opening <TDL "Opening bills" file>]
                            [--books-from 2026-04-01] [--base INR] [--ledgers <TDL "Ledgers" file>]
--opening accepts the ASCII export (.txt) or the older XML export.
--ledgers adds a "Tie" sheet: per ledger, opening bills + bill history against Tally's closing balance
(Ledgers export for the same To date), in base currency and in the ledger's own currency.
bills v7 rows "Unallocated" (history) and "Unallocated opening" (opening file) are amounts on the ledger
that are not set against a bill; they are kept, one line per ledger, so the totals tie to the ledger."""
import argparse, csv, io, re, sys
import numpy as np
from pathlib import Path
import pandas as pd

ap = argparse.ArgumentParser(); ap.add_argument('src'); ap.add_argument('out')
ap.add_argument('--books-from', default=None, help='first day of the Tally books (opening bills date from before it)')
ap.add_argument('--opening', default=None, help='TDL "Opening bills" export (File 3)')
ap.add_argument('--base', default='AED', help='base currency of the company (AED, INR ...)')
ap.add_argument('--open', default=None, help='TDL "Open bills" export for the same To date (adds Tally pending bills to the Tie sheet)')
ap.add_argument('--ledgers', default=None, help='TDL "Ledgers" export (DDCO Ledger Masters CSV) with the same To date')
ap.add_argument('--ledger-parquet', default=None, help='ledger.parquet of a TB Output folder (TB Builder) for the same '
                'period: the books balance per ledger, used instead of --ledgers')
ap.add_argument('--booking-formats', default=None, help='narration layouts for booking id / guest / check-in / '
                'check-out (default: booking_formats.yaml next to this script)')
ap.add_argument('--json', default=None, help='also write the key results to this JSON file (for the app)')
ap.add_argument('--ledger-to', default=None, help='To date of --ledger-parquet (e.g. 2026-08-05); taken from the '
                'TB Output folder name when not given')
def tdate(v, errors='raise'):
    """Tally date ('5-Aug-26', '05-Aug-2026', '2026-08-05' ...): fixed 2-digit-year layout first, then 4-digit, then day first."""
    for f in ('%d-%b-%y', '%d-%b-%Y'):
        r = pd.to_datetime(v, format=f, errors='coerce')
        if pd.Series(r).notna().all():
            return r
    return pd.to_datetime(v, dayfirst=True, errors=errors, format='mixed')

A = ap.parse_args(); src, out = A.src, A.out; BASE = A.base
chk = pd.read_excel(src, 'Checks').set_index('Check')['Value']
d = pd.read_excel(src, 'Bill History')
asof = tdate(chk['To'])
start = tdate(chk['From'])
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
    # same scope as the bill history (e.g. both from DDCO Export All): keep every ledger, also those with
    # no activity in the period; otherwise only the ledgers that are in the bill history
    _oc = next((r for r in csv.reader(io.StringIO(txt)) if r and r[0].lstrip('\ufeff') == 'CONTROL'), [])
    if dict(zip(_oc[1::2], _oc[2::2])).get('Scope', '') != str(chk.get('Scope', '')):
        op = op[op.Ledger.isin(set(d.Ledger))]
    un_op = op['Bill Ref'].eq('Unallocated opening')
    m = op['Open Fx'].str.strip().str.extract(r'^(-?)\s*([A-Z]{3})?[^\d-]*(-?[\d,]+\.?\d*)$')
    fxv = pd.to_numeric(m[2].str.replace(',', ''), errors='coerce').abs()
    base = pd.to_numeric(op['Open Base'].str.replace(',', ''), errors='coerce')
    add = pd.DataFrame({'Voucher Date': tdate(op['Bill Date'], errors='coerce'),
                        'Voucher Type': 'Opening bill', 'Voucher Number': '', 'Reference No': '',
                        'Narration': 'Opening bill brought forward from before ' + books.strftime('%d-%b-%Y'),
                        'Voucher GUID': '', 'Ledger': op.Ledger,
                        'Bill Type': np.where(un_op, 'Unallocated', 'New Ref'), 'Bill Ref': op['Bill Ref'],
                        'Bill Amount Base': base, 'Forex Currency': m[1].fillna('').replace('', 'BASE'),
                        'Forex Amount': fxv * np.sign(base)})
    # the bill history's Bill Ref may be read as a number: compare as text
    d['Bill Ref'] = d['Bill Ref'].astype(str).str.replace(r'\.0$', '', regex=True)
    # "Unallocated opening" has no bill date: it is the balance on the day before the books start
    add.loc[un_op.values, 'Voucher Date'] = books - pd.Timedelta(days=1)
    add.loc[un_op.values, 'Voucher Type'] = 'Opening balance'
    add.loc[un_op.values, 'Narration'] = 'Opening balance not in bill-wise details (on account)'
    d = pd.concat([add, d], ignore_index=True)
    n_open_in = int((~un_op).sum())
def clean_ref(s):
    """bill names: drop a number's '.0', and a line break at the end of the name (Tally keeps it; the
    history export prints it as ' | ', the opening/open bills files as a real line break)"""
    s = s.astype(str).str.replace('_x000D_', '', regex=False).str.replace(r'[\r\n]+', ' ', regex=True)
    return s.str.replace(r'\s*\|\s*$', '', regex=True).str.strip().str.replace(r'\.0$', '', regex=True)


d['Bill Ref'] = clean_ref(d['Bill Ref'])
# bills v7: amounts not set against a bill -> one line per ledger
d['Bill Type'] = d['Bill Type'].fillna('')
un = d['Bill Type'].eq('Unallocated')
d.loc[un, 'Bill Ref'] = 'On account (not against a bill)'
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
d.loc[d['Bill Type'].eq('Unallocated'), 'What'] = 'Unallocated'
# a payment that adds to the bill (refund back) is an adjustment, not a payment
d['Ref'] = d['Ledger'] + '|' + d['Bill Ref'].astype(str)
# each BILL has one currency (that of its own lines), not one per ledger: an INR ledger can hold a few USD
# bills and a USD ledger a few INR ones. A bill with only exchange-difference / base lines keeps its ledger's
# currency when that ledger is mostly kept in forex.
_nx = d[(d.What != 'Exchange difference') & (d['Forex Currency'] != 'BASE')]
bcy = _nx.groupby('Ref')['Forex Currency'].agg(lambda s: s.mode().iat[0])
_sh = (d.loc[d.What != 'Exchange difference', 'Forex Currency'] != 'BASE').groupby(d.Ledger).mean()
d['Bill Currency'] = d.Ref.map(bcy)
_fb = d['Bill Currency'].isna() & d.Ledger.isin(_sh[_sh > 0.5].index)
d.loc[_fb, 'Bill Currency'] = d.loc[_fb, 'Ledger'].map(lcy)
d['Bill Currency'] = d['Bill Currency'].fillna(BASE)
# amount in the bill's own currency
d['_own'] = np.where(d['Bill Currency'] != BASE, d.owe_fx, d.owe_base)

# Payments booked against a placeholder bill (e.g. "Inr 1crore") and later applied to the invoices by a
# settlement journal: the placeholder has payments but no bill raised on it, and the journal moves the
# money from the placeholder to each invoice. Those journal lines are the real payment of each invoice.
# A journal is also treated as a payment when it clears 5 or more bills at once and its net effect
# is a payment (e.g. "Being Payment ... NEFT" journals that credit the bank directly).
jl = d['Voucher Type'].str.contains('Journal', case=False)
# placeholder = a bill whose payments are more than any invoice raised on it outside journals
# compared in the ledger's own currency: in base currency a rate change makes a full payment look larger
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
    return pd.Series({
        'Party': g.Ledger.iat[0], 'Side': g.Side.iat[0], 'Bill No': g['Bill Ref'].iat[0],
        'Currency': g['Bill Currency'].iat[0],
        'Raised On': r['Voucher Date'].min(), 'Raised By': ', '.join(v.strip() for v in r.Voucher.unique()[:2]),
        'Bill Amount': r._own.sum(), 'Bill Amount Base': r.owe_base.sum(),
        'Paid Amount': -p._own.sum(), 'Paid Amount Base': -p.owe_base.sum(),
        'Debit/Credit Notes': -n._own.sum(),
        'Other Adjustments': -o._own.sum(),
        'Outstanding': g._own.sum(),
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
for c in ['Bill Amount', 'Bill Amount Base', 'Paid Amount', 'Paid Amount Base', 'Debit/Credit Notes',
          'Other Adjustments', 'Outstanding', 'Outstanding Base']:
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
b.loc[b['Bill No'].eq('On account (not against a bill)'), 'Status'] = 'On account - amounts not set against any bill'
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

# Tally's own pending amount of each bill at the To date (TDL "Open bills" file): in base it is the value
# Tally carries (forex bills revalued at the current rate), so these columns add up to the ledger closing
tally_cols, n_tally_only, n_tally_diff = [], 0, 0
tally_only_led = pd.Series(dtype=float)
if A.open:
    def _amt(t):
        m_ = re.match(r'^(-?)\s*([A-Za-z]{3})?[^\d\-]*(-?[\d,]*\.?\d+)$', (t or '').strip())
        if not m_: return np.nan
        v = abs(float(m_.group(3).replace(',', '')))
        return -v if m_.group(1) == '-' or m_.group(3).startswith('-') else v
    _raw = Path(A.open).read_bytes()
    _txt = _raw.decode('utf-16') if _raw[:2] in (b'\xff\xfe', b'\xfe\xff') else _raw.decode('utf-8-sig')
    _r = [r[:10] for r in csv.reader(io.StringIO(_txt)) if len(r) >= 10 and r[0].lstrip('﻿') not in ('CONTROL', 'Side')]
    if _r:
        po = pd.DataFrame(_r, columns=['Side', 'Ledger', 'Group', 'Bill Ref', 'Bill Date', 'Due', 'Open Base', 'Pend Base', 'Pend Fx', 'Open Fx'])
        po['Ref'] = po.Ledger + '|' + clean_ref(po['Bill Ref'])
        po['pb'] = pd.to_numeric(po['Pend Base'].str.replace(',', ''), errors='coerce')
        po['pf'] = po['Pend Fx'].map(_amt)
        po = po.groupby('Ref')[['pb', 'pf']].sum()
        key = b.Party + '|' + b['Bill No'].astype(str)
        # Tally prints credit = plus; on our side plus = owed on the bill (credit for a supplier, debit for a customer)
        sf = np.where(b.Side == 'Customer', -1, 1)
        b['Tally Pending'] = (key.map(po.pf).fillna(0) * sf).round(2) + 0.0
        b['Tally Pending Base'] = (key.map(po.pb).fillna(0) * sf).round(2) + 0.0
        b['Check vs Tally'] = np.where((b.Outstanding - b['Tally Pending']).abs() < 0.01, 'Agrees',
                                       'Differs by ' + (b.Outstanding - b['Tally Pending']).round(2).astype(str))
        n_tally_only = int((~po.index.isin(set(key))).sum())
        _to = po[~po.index.isin(set(key))]
        tally_only_led = _to.pb.groupby(_to.index.str.split('|', n=1).str[0]).sum()
        n_tally_diff = int((b['Check vs Tally'] != 'Agrees').sum())
        tally_cols = ['Tally Pending', 'Tally Pending Base', 'Check vs Tally']

# ---- booking details per bill (booking id, guest, check-in / check-out) from the voucher that raised it ----
# layouts of the narration: booking_formats.yaml (booking_details.py); payments are never read (bank text)
import booking_details as _bd
_rz = d[(d.What == 'Raised') & ~d['Voucher Type'].isin(['Opening bill', 'Opening balance'])] \
    .sort_values('Voucher Date').drop_duplicates('Ref')
_bk_ = _bd.details(_rz, _bd.load(Path(A.booking_formats)) if A.booking_formats else None) if len(_rz) else \
    pd.DataFrame(columns=_bd.COLS)
_key = b.Party + '|' + b['Bill No'].astype(str)
for c in _bd.COLS:
    b[c] = _key.map(_bk_[c]) if len(_bk_) else np.nan
for c in ('Booking ID', 'Guest', 'Supplier Ref', 'Invoice No', 'Stay read from'):
    b[c] = b[c].fillna('')
b['Check-in'] = pd.to_datetime(b['Check-in']); b['Check-out'] = pd.to_datetime(b['Check-out'])
dco = f'Days since check-out (as on {asof:%d-%b-%Y})'
b[dco] = np.where(openm & b['Check-out'].notna(), (asof - b['Check-out']).dt.days, np.nan)
b['Paid Days after Check-out'] = np.where(b.Status == 'Paid in full', (b['Last Paid On'] - b['Check-out']).dt.days, np.nan)
_inp = b['Raised On'].notna() & ~b['Raised By'].eq('Opening bill')
n_stay, n_raised = int((b['Check-in'].notna() & _inp).sum()), int(_inp.sum())

# ---- red flags per bill (internal audit): each rule adds its name to the bill's Flags ----
FLAG_RULES = {
    'Opposite balance': 'Advance / overpaid: the bill is owed the other way (debit in a creditor, credit in a debtor)',
    'Open over 180 days': 'Open bill raised more than 180 days before the To date',
    'Open over 1 year': 'Open bill raised more than 365 days before the To date',
    'Open over 3 years': 'Open bill raised more than 3 years before the To date (limitation period)',
    'On account': 'Amount on the ledger not set against any bill',
    'Round sum': f'Bill of {BASE} 10,000 or more in whole thousands (foreign currency: 1,000 or more in whole hundreds)',
    'Possible duplicate': 'Same party, amount and date with the same narration apart from the bill number, or the same bill number written differently',
    'Dated after To date': 'Bill date after the To date of the report',
    'Paid before bill date': 'First payment dated before the bill was raised',
    'Differs from Tally': "Our outstanding differs from Tally's own pending amount for the bill",
    'Stay after To date': 'Check-in after the To date: the bill is for a stay not yet taken (cut-off - expense / '
                          'revenue of a later period, or an advance booking)',
    'Open after check-out over 90 days': 'Still open more than 90 days after the guest checked out',
}
_fl = {k: pd.Series(False, index=b.index) for k in FLAG_RULES}
_has = b.Outstanding.abs() >= 0.01
_oa = b['Bill No'].eq('On account (not against a bill)')
_fl['Opposite balance'] = _has & (b.Outstanding < 0) & ~_oa
_age = (asof - b['Raised On']).dt.days
_fl['Open over 180 days'] = _has & (b.Outstanding > 0) & (_age > 180) & (_age <= 365)
_fl['Open over 1 year'] = _has & (b.Outstanding > 0) & (_age > 365) & (_age <= 1095)
_fl['Open over 3 years'] = _has & (b.Outstanding > 0) & (_age > 1095)
_fl['On account'] = _has & _oa
_amt = b['Bill Amount'].abs()
_inr = b.Currency == BASE
_fl['Round sum'] = (b['Raised On'].notna() & ((_inr & (_amt >= 10000) & ((_amt % 1000).round(2) == 0))
                                             | (~_inr & (_amt >= 1000) & ((_amt % 100).round(2) == 0))))
# same party, currency, amount and date with the same narration once the bill number is taken out: an amount
# match alone is common for hotel suppliers (several guests on one rate) and is not flagged
_k = b[b['Raised On'].notna() & (_amt > 0) & ~_oa & ~b['Raised By'].eq('Opening bill')].assign(_a=_amt.round(2))
_k['_n'] = [str(n).replace(str(r), '').lower().strip() for n, r in zip(_k.Narration.fillna(''), _k['Bill No'])]
_dup = set(_k.index[_k.duplicated(['Party', 'Currency', '_a', 'Raised On', '_n'], keep=False)])
_nref = b['Bill No'].astype(str).str.lower().str.replace(r'[^0-9a-z]', '', regex=True)
_same = b[~_oa & (_nref != '')].groupby([b.Party, _nref])['Bill No'].transform('nunique') > 1
_dup |= set(_same[_same].index)
_fl['Possible duplicate'] = b.index.isin(list(_dup))
_fl['Dated after To date'] = b['Raised On'] > asof
_fl['Paid before bill date'] = b['First Paid On'] < b['Raised On']
if tally_cols:
    _fl['Differs from Tally'] = b['Check vs Tally'] != 'Agrees'
_fl['Stay after To date'] = b['Check-in'] > asof
_fl['Open after check-out over 90 days'] = pd.Series(b[dco] > 90, index=b.index)
b['Flags'] = pd.DataFrame(_fl).apply(lambda r: '; '.join(k for k, v in r.items() if v), axis=1)

cols = ['Party', 'Bill No', 'Status', 'Currency', 'Raised On', 'Booking ID', 'Guest', 'Check-in', 'Check-out', 'Nights',
        'Bill Amount', 'Bill Amount Base', 'Paid Amount',
        'Paid Amount Base', 'Debit/Credit Notes',
        'Other Adjustments', 'Outstanding', 'Outstanding Base'] + tally_cols + ['First Paid On', 'Last Paid On', 'No of Payments',
        'Days to Pay', 'Paid Days after Check-out', 'Payment Speed', dopen, dco, 'Age Band', 'Flags', 'Raised By', 'Paid By',
        'Last Activity', 'Supplier Ref', 'Invoice No', 'Stay read from', 'Narration']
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
pay = p.groupby(['Ledger', 'Voucher GUID', 'Bill Currency']).agg(
    **{'Paid On': ('Voucher Date', 'first'), 'Voucher': ('Voucher', 'first'), 'Kind': ('Kind', 'first'),
       'Amount': ('_own', lambda s: -s.sum()), 'Amount Base': ('owe_base', lambda s: -s.sum()),
       'No of Bills': ('Bill Ref', 'nunique'),
       'Bills Paid': ('Bill Ref', lambda s: ', '.join(map(str, s.unique()[:20])) + (' ...' if s.nunique() > 20 else '')),
       'Narration': ('Narration', 'first')}).reset_index().rename(columns={'Ledger': 'Party', 'Bill Currency': 'Currency'}).drop(columns='Voucher GUID')
pay['Amount'] = pay.Amount.round(2) + 0.0; pay['Amount Base'] = pay['Amount Base'].round(2) + 0.0
pay = pay.sort_values('Paid On')[['Party', 'Paid On', 'Voucher', 'Kind', 'Currency', 'Amount', 'Amount Base', 'No of Bills', 'Bills Paid', 'Narration']]

# summary
S = []
def add(a, v='', n=''): S.append([a, v, n])
for (party, ccy), g in b.groupby(['Party', 'Currency']):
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
    if tally_cols:
        add(f"Tally's pending bills at {asof:%d-%b-%Y} (Open bills file)", f"{g['Tally Pending'].sum():,.2f} {ccy}",
            f"{BASE} {g['Tally Pending Base'].sum():,.2f} as Tally values them; bills that do not agree: {(g['Check vs Tally'] != 'Agrees').sum():,}")
    ov = g[g.Status.str.startswith('Overpaid') | g.Status.str.startswith('Customer overpaid')]
    add('Overpaid / credit balances', f'{len(ov):,}', f'{ov.Outstanding.sum():,.2f}')
    oa = g[g.Status.str.startswith('On account - ')]
    if len(oa):
        add('On account (not set against any bill)', '', f"{oa.Outstanding.sum():,.2f}")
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
if tally_cols:
    add('Tally Pending', f"Tally's own pending amount of the bill at {asof:%d-%b-%Y}, in the bill currency and in {BASE}",
        f"{BASE}: forex bills at Tally's current rate, so per ledger it adds up to the Tally closing. "
        f"Bills that do not agree with the Outstanding column: {n_tally_diff:,}; pending in Tally but not in this report: {n_tally_only:,}")
add('Amounts', f'In the currency of each bill (see Currency); the {BASE} columns are the base-currency value (as booked, at the rate of each voucher)', 'Exchange differences are left out of foreign-currency figures')

# ---- Tie: opening bills + bill history = Tally closing, per ledger ----
tie = pd.DataFrame()
if A.ledgers or A.ledger_parquet:
    def _fx(t):
        """'-USD 201.84' / 'USD 201.84' / '201.84' -> (currency or '', signed amount)"""
        t = (t or '').strip()
        m_ = re.match(r'^(-?)\s*([A-Za-z]{3})?[^\d\-]*(-?[\d,]*\.?\d+)$', t)
        if not m_: return '', np.nan
        v = float(m_.group(3).replace(',', '')); v = -abs(v) if m_.group(1) == '-' or v < 0 else abs(v)
        return (m_.group(2) or '').upper(), v
    led = {}
    n_ = lambda v: float(v.replace(',', '')) if v.strip() else 0.0
    if A.ledger_parquet:
        # TB Builder ledger.parquet: the Ledgers export read into Parquet (opening = Tally opening at From,
        # tally_col7 = Tally closing at To; plus = credit). Its To date is in the TB Output folder name.
        lp = pd.read_parquet(A.ledger_parquet)
        lto = A.ledger_to
        if not lto:
            m_ = re.search(r'to (\d{2}-[A-Za-z]{3}-\d{4})', str(Path(A.ledger_parquet).resolve()))
            lto = m_.group(1) if m_ else ''
        lto = pd.to_datetime(lto, errors='coerce')
        pf = pd.to_datetime(lp['period_from'].dropna().min()) if len(lp) else pd.NaT
        lkv = {'From': pf.strftime('%d-%b-%y') if pd.notna(pf) else '?',
               'To': lto.strftime('%d-%b-%y') if pd.notna(lto) else '?'}
        _nz = lambda v: 0.0 if pd.isna(v) else float(v)
        for r in lp.to_dict('records'):
            cfx = _fx(r.get('closing_forex') or '')
            led[r['ledger']] = dict(parent=r.get('parent_group') or '', primary=r.get('primary_group') or '', ccy=r.get('currency') or '',
                                    bw=r.get('bill_wise') or '', op_from=_nz(r.get('opening')),
                                    cl_to=_nz(r.get('tally_col7')), cl_fx_ccy=cfx[0], cl_fx=cfx[1])
    else:
        lraw = Path(A.ledgers).read_bytes()
        ltxt = lraw.decode('utf-16') if lraw[:2] in (b'\xff\xfe', b'\xfe\xff') else lraw.decode('utf-8-sig')
        lrows = [r for r in csv.reader(io.StringIO(ltxt)) if r and r[0] not in ('CONTROL', 'Ledger Name')]
        lctl = next((r for r in csv.reader(io.StringIO(ltxt)) if r and r[0].lstrip('\ufeff') == 'CONTROL'), [])
        lkv = dict(zip(lctl[1::2], lctl[2::2]))
        for r in lrows:
            r = r[:-1] if r and r[-1] == '' else r
            if len(r) < 12: continue
            cfx = _fx(r[11]) if len(r) >= 14 else ('', np.nan)
            led[r[0]] = dict(parent=r[1], primary=r[2], ccy=r[3], bw=r[4], op_from=n_(r[5]), cl_to=n_(r[6]), cl_fx_ccy=cfx[0], cl_fx=cfx[1])
    hist_from = start
    full = n_open_in > 0 or d['Bill Type'].eq('Unallocated').any()
    T = []
    # ledgers directly under the scope group with no bills at all (e.g. a balance with no bill-wise rows)
    scope = str(chk.get('Scope', ''))
    extra = [n for n, r in led.items() if r['parent'] == scope and n not in set(d.Ledger)]
    empty = pd.DataFrame(columns=d.columns)
    for lg, g in list(d.groupby('Ledger')) + [(n, empty) for n in extra]:
        L = led.get(lg)
        if L is None: continue
        is_op = g['Voucher Type'].isin(['Opening bill', 'Opening balance'])
        op_b = g.loc[is_op, 'Bill Amount Base'].sum(); hi_b = g.loc[~is_op, 'Bill Amount Base'].sum()
        op_f = g.loc[is_op, 'fx'].sum(); hi_f = g.loc[~is_op, 'fx'].sum()
        foreign = bool(L['cl_fx_ccy']) and L['cl_fx_ccy'] != BASE.upper()
        rate = L['cl_to'] / L['cl_fx'] if foreign and L['cl_fx'] else np.nan
        if not foreign and lg in lcy.index and abs(op_f + hi_f) > 0.005 and (g['Forex Currency'] != 'BASE').mean() > 0.5:
            # ledger kept in base currency in Tally but its bills are in forex (no forex text in the Ledgers
            # file): Tally's closing / the bills' own-currency balance gives the rate Tally valued it at
            foreign = True; L = dict(L, cl_fx=np.nan)
            rate = round(L['cl_to'] / (op_f + hi_f), 4)
        T.append({'Ledger': lg, 'Currency': L['ccy'] or BASE, 'Bill-wise': L['bw'],
                  'Opening bills + unallocated opening (base)': round(op_b, 2),
                  'Bill history incl. unallocated (base)': round(hi_b, 2),
                  'Bills total (base)': round(op_b + hi_b, 2),
                  'Tally closing at To (base)': round(L['cl_to'], 2),
                  'Gap base (Tally - bills)': round(L['cl_to'] - op_b - hi_b, 2),
                  'Bills total (own currency)': round(op_f + hi_f, 2) if foreign else np.nan,
                  'Tally closing (own currency)': L['cl_fx'] if foreign else np.nan,
                  'Gap own currency': round(L['cl_fx'] - op_f - hi_f, 2) if foreign else np.nan,
                  'Tally rate (closing base / own)': round(rate, 6) if foreign else np.nan,
                  'Bills valued at Tally rate (base)': round((op_f + hi_f) * rate, 2) if foreign else np.nan,
                  'Movement check: Tally opening at From + history (base)': round(L['op_from'] + hi_b, 2),
                  'Movement gap (Tally closing - that)': round(L['cl_to'] - L['op_from'] - hi_b, 2)})
    tie = pd.DataFrame(T)
    if len(tie) and A.open:
        # Tally's own pending bills at the To date: closing - pending = what is not in any bill
        oraw = Path(A.open).read_bytes()
        otxt = oraw.decode('utf-16') if oraw[:2] in (b'\xff\xfe', b'\xfe\xff') else oraw.decode('utf-8-sig')
        orows = [r for r in csv.reader(io.StringIO(otxt)) if r and r[0].lstrip('\ufeff') not in ('CONTROL', 'Side', '')]
        pend = pd.Series({}, dtype=float)
        if orows:
            o = pd.DataFrame([r[:10] for r in orows])
            pend = pd.to_numeric(o[7].str.replace(',', ''), errors='coerce').groupby(o[1]).sum()
        tie['Open bills at To (Tally pending, base)'] = tie.Ledger.map(pend).fillna(0).round(2)
        tie['Not in any open bill (Tally closing - pending)'] = (tie['Tally closing at To (base)']
                                                               - tie['Open bills at To (Tally pending, base)']).round(2)
    if len(tie) and tdate(lkv.get('From', ''), errors='coerce') == books:
        # Ledgers file From = first day of the books: its opening is the books-start opening
        tie['Opening not in opening bills (ledger opening - opening bills)'] = [
            round(led[l]['op_from'] - o_, 2) for l, o_ in zip(tie.Ledger, tie['Opening bills + unallocated opening (base)'])]
    if len(tie):
        own = tie['Gap own currency']
        r_ = tie['Tally rate (closing base / own)']
        at_rate = r_.notna() & ((r_ * 100).round(6) % 1 == 0) & own.isna()
        tie['Result'] = np.where(tie['Gap base (Tally - bills)'].abs() < 0.05, 'Ties',
                        np.where(own.notna() & (own.abs() < 0.05), 'Ties in own currency; base gap = revaluation at the Tally rate',
                        np.where(at_rate, 'Ties in own currency: Tally values the bills at exactly ' + r_.round(2).astype(str)
                                 + ' (base gap = that revaluation, no voucher behind it)', 'Does not tie')))
    lfrom = tdate(lkv.get('From', ''), errors='coerce')
    lto = tdate(lkv.get('To', ''), errors='coerce')
    add('TIE TO TALLY (sheet Tie)')
    add('Ledgers file period', f"{lkv.get('From', '?')} to {lkv.get('To', '?')}",
        'must end on the same To date as the bill history' + ('' if lto == asof else f' - IT DOES NOT ({asof:%d-%b-%y})'))
    if hist_from > books:
        add('Full tie', 'not possible', f'the bill history starts {hist_from:%d-%b-%Y}, after the books start '
            f'{books:%d-%b-%Y}: export it From the first day of the books. The Movement columns still check this period.')
    if len(tie):
        add('Ledgers that tie', f"{(tie.Result != 'Does not tie').sum():,} of {len(tie):,}")
        add('')

# ---- Reconciliation: bills to books, per ledger, in base currency (plus = owed on the ledger's natural side) ----
_led = led if (A.ledgers or A.ledger_parquet) else {}
_sgn = lambda lg: -1 if side.get(lg, 'Supplier') == 'Customer' else 1
_op_gap = dict(zip(tie.Ledger, tie['Opening not in opening bills (ledger opening - opening bills)'])) \
    if len(tie) and 'Opening not in opening bills (ledger opening - opening bills)' in tie else {}
R = []
for lg, g in b.groupby('Party'):
    oa_ = g['Bill No'].eq('On account (not against a bill)')
    gb = g[~oa_]
    r = {'Ledger': lg, 'Side': side.get(lg, 'Supplier'),
         'A. Open bills per this statement (as booked)': gb['Outstanding Base'].sum()}
    if tally_cols:
        dif = gb['Check vs Tally'] != 'Agrees'
        r['B. Add/(less): bills where Tally differs, and bills only in Tally'] = (
            (gb.loc[dif, 'Tally Pending Base'] - gb.loc[dif, 'Outstanding Base']).sum() + _sgn(lg) * tally_only_led.get(lg, 0.0))
        r['D. Add/(less): forex revaluation to Tally rate'] = (gb.loc[~dif, 'Tally Pending Base'] - gb.loc[~dif, 'Outstanding Base']).sum()
        r['C. = Open bills per Tally (A + B + D)'] = gb['Tally Pending Base'].sum() + _sgn(lg) * tally_only_led.get(lg, 0.0)
    else:
        r['C. = Open bills per Tally (A + B + D)'] = r['A. Open bills per this statement (as booked)']
    r['F. Add/(less): on account, not set against any bill'] = g.loc[oa_, 'Outstanding Base'].sum()
    gap = _op_gap.get(lg, np.nan)
    r['G. Add/(less): opening balance not in opening bills'] = _sgn(lg) * gap if pd.notna(gap) else np.nan
    r['H. = Balance per bill-wise details (C + F + G)'] = (r['C. = Open bills per Tally (A + B + D)']
                                                          + r['F. Add/(less): on account, not set against any bill']
                                                          + (0 if pd.isna(gap) else _sgn(lg) * gap))
    if _led:
        L = _led.get(lg)
        r['I. Balance per books (ledger closing)'] = _sgn(lg) * L['cl_to'] if L else np.nan
        r['J. Difference unexplained (I - H): must be nil'] = (r['I. Balance per books (ledger closing)']
                                                             - r['H. = Balance per bill-wise details (C + F + G)']) if L else np.nan
    R.append(r)
_rcols = ['Ledger', 'Side', 'A. Open bills per this statement (as booked)', 'B. Add/(less): bills where Tally differs, and bills only in Tally',
          'D. Add/(less): forex revaluation to Tally rate', 'C. = Open bills per Tally (A + B + D)',
          'F. Add/(less): on account, not set against any bill', 'G. Add/(less): opening balance not in opening bills',
          'H. = Balance per bill-wise details (C + F + G)', 'I. Balance per books (ledger closing)',
          'J. Difference unexplained (I - H): must be nil']
reco = pd.DataFrame(R)
reco = reco[[c for c in _rcols if c in reco.columns]]
if len(reco):
    _num = reco.columns[2:]
    reco[_num] = reco[_num].astype(float).round(2) + 0.0
    if _led:
        # ledgers of the books under the same scope with a balance but no bills at all
        _sc = str(chk.get('Scope', ''))
        for n_, L in _led.items():
            if L['parent'] == _sc and n_ not in set(reco.Ledger) and abs(L['cl_to']) >= 0.01:
                # its side: from its Tally group (Sundry Debtors / Creditors), else that of the other ledgers of
                # the statement, else its balance (Tally: credit = plus)
                pg = str(L.get('primary', '')).lower()
                sd = ('Customer' if 'debtor' in pg else 'Supplier' if 'creditor' in pg else
                      reco.Side.mode().iat[0] if reco.Side.notna().any() else
                      'Customer' if L['cl_to'] < 0 else 'Supplier')
                v = round(L['cl_to'] * (-1 if sd == 'Customer' else 1), 2)
                reco.loc[len(reco)] = {'Ledger': n_, 'Side': sd, 'I. Balance per books (ledger closing)': v,
                                       'J. Difference unexplained (I - H): must be nil': v}
        jcol = 'J. Difference unexplained (I - H): must be nil'
        reco['Result'] = np.where(reco[jcol].isna(), 'Ledger not in the books file',
                         np.where(reco[jcol].abs() <= 1, 'Agreed', 'Difference - to explain'))
    tot = reco[_num].sum(min_count=1).round(2)
    reco = pd.concat([pd.DataFrame([{'Ledger': 'TOTAL', **tot.to_dict(),
                                     **({'Result': 'Agreed' if abs(tot.get('J. Difference unexplained (I - H): must be nil', 0) or 0) <= 1
                                         else 'Difference - to explain'} if _led else {})}]), reco], ignore_index=True)

# ---- Party ageing: open amounts per party and currency, by bill date ----
_bk = [('After To date', -10**6, -1), ('0-30', 0, 30), ('31-60', 31, 60), ('61-90', 61, 90), ('91-180', 91, 180),
       ('Over 180', 181, 10**6)]
_x = b[_has].copy()
_x['_age'] = (asof - _x['Raised On']).dt.days
_x['_oa'] = _x['Bill No'].eq('On account (not against a bill)')
_x['_tally'] = _x['Tally Pending Base'] if tally_cols else _x['Outstanding Base']
P = []
for (pt, ccy), g in _x.groupby(['Party', 'Currency']):
    bills_ = g[~g._oa & (g.Outstanding > 0)]
    r = {'Party': pt, 'Currency': ccy}
    for lab, lo, hi in _bk:
        r[lab] = bills_.loc[bills_._age.between(lo, hi), 'Outstanding'].sum()
    r['No bill date'] = bills_.loc[bills_._age.isna(), 'Outstanding'].sum()
    r['Open bills'] = bills_.Outstanding.sum()
    r['Advances / overpaid (opposite)'] = g.loc[~g._oa & (g.Outstanding < 0), 'Outstanding'].sum()
    r['On account'] = g.loc[g._oa, 'Outstanding'].sum()
    r['Net outstanding'] = g.Outstanding.sum()
    r[f'Net outstanding {BASE} (as booked)'] = g['Outstanding Base'].sum()
    r[f'Net outstanding {BASE} (Tally)'] = g._tally.sum() if tally_cols else np.nan
    r['Oldest open bill'] = bills_['Raised On'].min()
    P.append(r)
page = pd.DataFrame(P)
if len(page):
    _v = f'Net outstanding {BASE} (Tally)' if tally_cols else f'Net outstanding {BASE} (as booked)'
    _t = page[_v].abs().sum()
    page['% of total'] = (page[_v].abs() / _t * 100).round(1) if _t else 0.0
    page['Rank'] = page[_v].abs().rank(ascending=False, method='min').astype(int)
    _n = [c for c in page.columns if page[c].dtype.kind == 'f' and c != '% of total']
    page[_n] = page[_n].round(2) + 0.0
    page = page.sort_values('Rank')

# ---- Schedule III ageing (Division I), base currency, by bill date: the export carries no due dates ----
_s3 = []
for sd, g in _x.groupby(b.loc[_x.index, 'Party'].map(side).fillna('Supplier')):
    edges = ([('Less than 6 months', 0, 182), ('6 months - 1 year', 183, 365)] if sd == 'Customer'
             else [('Less than 1 year', 0, 365)]) + [('1-2 years', 366, 730), ('2-3 years', 731, 1095), ('More than 3 years', 1096, 10**6)]
    for lab_, m in [('Undisputed - MSME status not known' if sd == 'Supplier' else 'Undisputed - considered good', ~g._oa),
                    ('Not set against any bill (on account)', g._oa)]:
        gg = g[m]
        r = {'Side': 'Trade payables' if sd == 'Supplier' else 'Trade receivables', 'Row': lab_}
        r['Not due / after To date'] = gg.loc[gg._age < 0, '_tally'].sum()
        for lab, lo, hi in edges:
            r[lab] = gg.loc[gg._age.between(lo, hi), '_tally'].sum()
        r['No bill date'] = gg.loc[gg._age.isna(), '_tally'].sum()
        r['Total'] = gg._tally.sum()
        _s3.append(r)
sched3 = pd.DataFrame(_s3)
if len(sched3):
    _n = [c for c in sched3.columns if sched3[c].dtype.kind == 'f']
    sched3[_n] = sched3[_n].round(2) + 0.0

# ---- Red flags: one row per bill and rule, plus party-level concentration / opposite balances ----
F = []
_fdf = pd.DataFrame(_fl)
for rule in FLAG_RULES:
    for i in _fdf.index[_fdf[rule]]:
        x = b.loc[i]
        F.append({'Check': rule, 'Party': x.Party, 'Bill No': x['Bill No'], 'Currency': x.Currency, 'Raised On': x['Raised On'],
                  'Booking ID': x['Booking ID'], 'Check-in': x['Check-in'], 'Check-out': x['Check-out'],
                  'Bill Amount': x['Bill Amount'], 'Outstanding': x.Outstanding, 'Outstanding Base': x['Outstanding Base'],
                  'Days Open': (asof - x['Raised On']).days if pd.notna(x['Raised On']) else np.nan,
                  'Status': x.Status, 'Rule': FLAG_RULES[rule]})
if len(page):
    _pt = page.groupby('Party')[_v].sum()
    _tt = _pt.abs().sum()
    for pt, v in _pt.items():
        if _tt and abs(v) / _tt > 0.10:
            F.append({'Check': 'Concentration', 'Party': pt, 'Outstanding Base': round(v, 2),
                      'Rule': f'Party holds {abs(v) / _tt * 100:.1f}% of the total outstanding (more than 10%)'})
        if v < -0.01:
            F.append({'Check': 'Party balance opposite', 'Party': pt, 'Outstanding Base': round(v, 2),
                      'Rule': 'The party as a whole is owed the other way (debit balance in a creditor / credit in a debtor)'})
flags = pd.DataFrame(F, columns=['Check', 'Party', 'Bill No', 'Currency', 'Raised On', 'Booking ID', 'Check-in', 'Check-out',
                                 'Bill Amount', 'Outstanding',
                                 'Outstanding Base', 'Days Open', 'Status', 'Rule'])

add('INTERNAL AUDIT')
if len(reco):
    T0 = reco.iloc[0]
    add('Reconciliation (sheet Reconciliation), total', '',
        f"open bills per Tally {T0['C. = Open bills per Tally (A + B + D)']:,.2f}; on account {T0['F. Add/(less): on account, not set against any bill']:,.2f}"
        + (f"; books {T0['I. Balance per books (ledger closing)']:,.2f}; UNEXPLAINED {T0['J. Difference unexplained (I - H): must be nil']:,.2f}"
           if _led else '; no books balance given (add the ledger file for the books reconciliation)'))
    if _led:
        add('Ledgers agreed with the books', f"{(reco.Result.iloc[1:] == 'Agreed').sum():,} of {len(reco) - 1:,}")
for rule in list(FLAG_RULES) + ['Concentration', 'Party balance opposite']:
    n_ = int((flags.Check == rule).sum())
    if n_:
        add('   Red flag: ' + rule, f'{n_:,}', FLAG_RULES.get(rule, ''))
add('Booking details', f'{n_stay:,} of {n_raised:,} bills raised in the period have a check-in date',
    'Booking ID, guest, check-in and check-out are read from the narration of the voucher that raised the bill '
    '(layouts in bills_report/booking_formats.yaml; column "Stay read from" says which). Opening bills have no voucher, so none.')
add('Ageing', 'By bill date (Tally bills carry no due date in this export)', 'Schedule III ageing uses the same dates; MSME status is not in the files')
add('')

if A.json:
    import json
    _j = {'bills': int(len(b)), 'open_bills': int(len(open_b)), 'flags': {k: int(v) for k, v in flags.Check.value_counts().items()},
          'has_books': bool(_led), 'has_tally_pending': bool(tally_cols), 'from': str(chk['From']), 'to': str(chk['To']),
          'scope': str(chk.get('Scope', '')), 'company': str(chk.get('Company', '')),
          'books_to': (lkv.get('To') if _led else None), 'bills_differing': n_tally_diff, 'tally_only': n_tally_only}
    if len(reco):
        _j['reco_total'] = {k: (None if pd.isna(v) else float(v)) for k, v in reco.iloc[0].items() if k not in ('Ledger', 'Side', 'Result')}
        if _led:
            _j['ledgers_agreed'] = int((reco.Result.iloc[1:] == 'Agreed').sum()); _j['ledgers'] = int(len(reco) - 1)
            _j['ledgers_not_agreed'] = reco.iloc[1:].loc[reco.Result.iloc[1:] != 'Agreed', ['Ledger', 'J. Difference unexplained (I - H): must be nil']] \
                .rename(columns={'J. Difference unexplained (I - H): must be nil': 'J'}).fillna(0).to_dict('records')
    Path(A.json).write_text(json.dumps(_j, indent=1, default=str), encoding='utf-8')

summary = pd.DataFrame(S, columns=['Item', 'Count / Value', 'Amount / Note'])

with pd.ExcelWriter(out, engine='xlsxwriter', datetime_format='dd-mmm-yyyy', date_format='dd-mmm-yyyy') as xw:
    wb = xw.book
    num = wb.add_format({'num_format': '#,##0.00;[Red]-#,##0.00'})
    int_ = wb.add_format({'num_format': '#,##0'})
    hdr = wb.add_format({'bold': True, 'bg_color': '#1F4E78', 'font_color': 'white', 'text_wrap': True, 'valign': 'top', 'border': 1})
    bold = wb.add_format({'bold': True, 'font_size': 12})
    diff_b = b[b['Check vs Tally'] != 'Agrees'] if tally_cols else pd.DataFrame()
    sheets = ([('Summary', summary), ('Reconciliation', reco), ('Party Ageing', page), ('Open Bills', open_b),
               ('Red Flags', flags), ('Schedule III Ageing', sched3)]
              + ([('Bill Differences', diff_b)] if len(diff_b) else [])
              + [('Payments', pay), ('Paid Bills', paid_b), ('All Bills', b), ('Other Bills', other_b)]
              + ([('Tie', tie)] if len(tie) else []))
    sheets = [(n, df) for n, df in sheets if n in ('Summary', 'Open Bills') or len(df)]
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
            if c in ('Ledger', 'Row', 'Check', 'Result'): w = 32
            if c in ('Rule', 'Flags'): w = 60
            if c in ('Guest', 'Stay read from'): w = 26
            if name == 'Reconciliation' and c[:2] in ('A.', 'B.', 'C.', 'D.', 'F.', 'G.', 'H.', 'I.', 'J.'): w = 20
            ws.set_column(i, i, w, fm)
        if name == 'Reconciliation':
            ws.set_row(0, 60)
            ws.conditional_format(1, 0, 1, len(df.columns) - 1, {'type': 'no_blanks', 'format': wb.add_format({'bold': True, 'bg_color': '#DDEBF7'})})
            if 'Result' in df:
                ri = list(df.columns).index('Result')
                ws.conditional_format(1, ri, len(df), ri, {'type': 'text', 'criteria': 'begins with', 'value': 'Difference',
                                                           'format': wb.add_format({'bg_color': '#FFC7CE'})})
print(summary.to_string(index=False))
print('open', len(open_b), 'paid', len(paid_b), 'other', len(other_b), 'payments', len(pay))
print('written', out)
