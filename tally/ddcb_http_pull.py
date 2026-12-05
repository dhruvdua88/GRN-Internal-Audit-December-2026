"""DDCO Bills over HTTP - the DDCO Bills Outstanding CSV TDL (bills v4), pulled from Tally's
HTTP-XML port instead of the Export screen. Writes the SAME files as the TDL, same columns,
same CONTROL row, UTF-16 like Tally's ASCII export, so the bill report reads them unchanged.

  Bill history  -> "<out>\\Bill history - <scope>.csv"   (TDL File 2, 13 columns)
  Opening bills -> "<out>\\Opening bills - <scope>.csv"  (TDL File 3, 10 columns)
  Open bills is not pulled: it makes Tally work out every bill's pending balance (that request
  crashed Tally). The bill report works out what is open from the history + opening bills.

Safe-for-Tally rules (Tally hung or crashed on heavier requests, Dec 2026):
  - no TDL formulas are sent (a formula error opens a box on Tally's screen and blocks it)
  - no request for all bills of a ledger
  - one small request at a time: ledger list, ledger masters, then vouchers of ONE ledger for
    a few days per request (--days, default 7); a pause between requests
  - Tally is pinged first; any timeout or error stops the run at once, no retries

usage:
  python ddcb_http_pull.py --company "AMAN TRAVELS LIMITED FY 2025-26" --scope Hotelbeds
         --from 2025-04-01 --to 2026-03-31 --out "C:\\...\\folder" [--what history,opening] [--days 7]
  --scope : a group (all ledgers under it, sub-groups included) or one ledger, as in the TDL
"""
import argparse, csv, re, sys, time, urllib.request
import xml.etree.ElementTree as ET
from datetime import date, timedelta
from pathlib import Path
from xml.sax.saxutils import escape

URL = 'http://localhost:9000'
LAYOUT = 'bills v4 http'
AMT = re.compile(r'^\s*(-?)\s*([A-Z]{3})?\s*(-?[\d,]+(?:\.\d+)?)(?:\s*@\s*\S+\s+([\d.]+)/\S+\s*=\s*(-?)\s*\S*\s*(-?[\d,]+(?:\.\d+)?))?')


def amount(s):
    """'-USD 108.13 @ AED 3.6725/USD = -AED 397.11' -> (base -397.11, fx -108.13, 'USD'); '-12.5' -> (-12.5, -12.5, '')"""
    s = (s or '').strip()
    m = AMT.match(s) if s else None
    if not m:
        return 0.0, 0.0, ''
    neg = m.group(1) == '-'
    fx = float(m.group(3).replace(',', '')) * (-1 if neg else 1)
    if m.group(6):
        base = abs(float(m.group(6).replace(',', ''))) * (-1 if (neg or m.group(5) == '-' or fx < 0) else 1)
        return base, fx, m.group(2) or ''
    return fx, fx, m.group(2) or ''


def fxtext(fx, ccy):
    """as the TDL prints it: 'USD 108.13' / '-USD 416.78'; base currency = plain number"""
    if not ccy:
        return f'{fx:.2f}'
    return f'{"-" if fx < 0 else ""}{ccy} {abs(fx):.2f}'


def udate(d):
    return f'{d.day}-{d:%b-%y}' if d else ''


def d8(s):
    try:
        return date(int(s[:4]), int(s[4:6]), int(s[6:8]))
    except Exception:
        return None


class Tally:
    def __init__(self, url, company, timeout, pause):
        self.url, self.co, self.timeout, self.pause = url, company, timeout, pause

    def post(self, coll, frm=None, to=None, what=''):
        # an empty or quoted value is read by Tally as a bad formula and blocks it with a box: never send one
        for v in re.findall(r'<CHILDOF>(.*?)</CHILDOF>', coll):
            if not v.strip() or '"' in v:
                sys.exit(f'STOPPED before {what}: bad ledger/group name "{v}" - nothing was sent to Tally.')
        dates = (f'<SVFROMDATE TYPE="Date">{frm:%Y%m%d}</SVFROMDATE><SVTODATE TYPE="Date">{to:%Y%m%d}</SVTODATE>'
                 if frm else '')
        xml = (f'<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST><TYPE>Collection</TYPE>'
               f'<ID>C</ID></HEADER><BODY><DESC><STATICVARIABLES><SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>'
               f'<SVCURRENTCOMPANY>{escape(self.co)}</SVCURRENTCOMPANY>{dates}</STATICVARIABLES>'
               f'<TDL><TDLMESSAGE><COLLECTION NAME="C">{coll}</COLLECTION></TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>')
        try:
            req = urllib.request.Request(self.url, data=xml.encode('utf-8'),
                                         headers={'Content-Type': 'text/xml;charset=utf-8'})
            with urllib.request.urlopen(req, timeout=self.timeout) as r:
                raw = r.read()
        except Exception as e:
            sys.exit(f'STOPPED at {what}: Tally did not answer ({e}).\n'
                     'Look at Tally for an error box, close it, then run again. Nothing more was sent.')
        txt = raw.decode('utf-16') if raw[:2] in (b'\xff\xfe', b'\xfe\xff') else raw.decode('utf-8', 'replace')
        txt = re.sub(r'&#([0-8]|1[1-2]|1[4-9]|2[0-9]|3[01]);', '', txt)
        txt = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', txt)
        time.sleep(self.pause)
        # user-defined fields come as <UDF:NAME ...>: drop the prefix so the XML reader accepts them
        txt = re.sub(r'(</?)[A-Za-z_][\w.]*:(?=[A-Za-z_])', r'\1', txt)
        txt = re.sub(r'\s[A-Za-z_][\w.]*:([A-Za-z_][\w.]*=)', r' \1', txt)
        root = ET.fromstring(txt)
        err = root.find('.//LINEERROR')
        if err is not None:
            sys.exit(f'STOPPED at {what}: Tally said: {err.text}')
        return root


def t(e, tag):
    x = e.find(tag)
    return (x.text or '').strip() if x is not None and x.text else ''


def due(e):
    x = e.find('BILLCREDITPERIOD')
    if x is None:
        return ''
    return (x.text or '').strip() or x.get('P', '')


def name_of(e):
    return e.get('NAME') or t(e, 'NAME')


def write_csv(path, header, rows, control):
    """UTF-16 like Tally's export; every value quoted; line breaks in narrations replaced by ' | '"""
    with open(path, 'w', encoding='utf-16', newline='') as f:
        w = csv.writer(f, quoting=csv.QUOTE_ALL, lineterminator='\r\n')
        w.writerow(header)
        for r in rows:
            w.writerow([str(v).replace('\r\n', ' | ').replace('\n', ' | ').replace('\r', ' | ') for v in r])
        w.writerow(control)


def control(rows, total, scope, frm, to, co):
    return ['CONTROL', 'Rows', rows, 'Total', f'{total:.2f}', 'Scope', scope, 'From', udate(frm), 'To', udate(to),
            'Company', co, 'Layout', LAYOUT]


def periods(a, b, days):
    cur = a
    while cur <= b:
        yield cur, min(cur + timedelta(days=days - 1), b)
        cur += timedelta(days=days)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--company', required=True); ap.add_argument('--scope', required=True)
    ap.add_argument('--from', dest='frm', required=True); ap.add_argument('--to', required=True)
    ap.add_argument('--out', required=True); ap.add_argument('--url', default=URL)
    ap.add_argument('--what', default='history,opening')
    ap.add_argument('--days', type=int, default=7, help='days of vouchers per request (smaller = lighter for Tally)')
    ap.add_argument('--timeout', type=int, default=120); ap.add_argument('--pause', type=float, default=1.0)
    a = ap.parse_args()
    frm, to = date.fromisoformat(a.frm), date.fromisoformat(a.to)
    what = {w.strip().lower() for w in a.what.split(',')}
    out = Path(a.out); out.mkdir(parents=True, exist_ok=True)
    T = Tally(a.url, a.company, a.timeout, a.pause)
    t0 = time.time()

    # 0. ping (company list, tiny) and check the company is open
    r = T.post('<TYPE>Company</TYPE><NATIVEMETHOD>Name</NATIVEMETHOD>', what='ping')
    cos = [name_of(c) for c in r.iter('COMPANY')]
    if a.company not in cos:
        sys.exit(f'Company "{a.company}" is not open in Tally. Open: {cos}')

    # 1. ledgers in scope: under the group (CHILDOF + BELONGSTO), else the one ledger
    sc = escape(a.scope)
    r = T.post(f'<TYPE>Ledger</TYPE><CHILDOF>{sc}</CHILDOF><BELONGSTO>Yes</BELONGSTO>'
               '<NATIVEMETHOD>Name, Parent</NATIVEMETHOD>', what='ledger list')
    # a ledger name (not a group) can come back as one blank entry: drop blanks
    leds = [(name_of(l), t(l, 'PARENT')) for l in r.iter('LEDGER') if name_of(l)]
    if not leds:
        r = T.post('<TYPE>Ledger</TYPE><NATIVEMETHOD>Name, Parent</NATIVEMETHOD>', what='ledger list')
        leds = [(name_of(l), t(l, 'PARENT')) for l in r.iter('LEDGER') if name_of(l) == a.scope]
    leds = [(n, p) for n, p in leds if n and p]
    if not leds:
        sys.exit(f'No ledger named or under "{a.scope}" in {a.company}')
    print(f'{len(leds)} ledgers: {", ".join(n for n, _ in leds)}')
    safe = re.sub(r'[\\/:*?"<>|]', '_', a.scope)

    # 2. opening bills: from the ledger masters (nothing recalculated) - one request per parent group
    if 'opening' in what:
        rows, tot = [], 0.0
        want = {n for n, _ in leds}
        for grp in sorted({p for _, p in leds}):
            r = T.post(f'<TYPE>Ledger</TYPE><CHILDOF>{escape(grp)}</CHILDOF>'
                       '<NATIVEMETHOD>Name, Parent, BillAllocations.Name, BillAllocations.BillDate, '
                       'BillAllocations.OpeningBalance, BillAllocations.BillCreditPeriod</NATIVEMETHOD>',
                       what=f'opening bills {grp}')
            for l in r.iter('LEDGER'):
                ln = name_of(l)
                if ln not in want:
                    continue
                for b in l.iter('BILLALLOCATIONS.LIST'):
                    ob = t(b, 'OPENINGBALANCE')
                    if not ob:
                        continue
                    base, fx, ccy = amount(ob)
                    rows.append(['', ln, t(l, 'PARENT') or grp, t(b, 'NAME'), udate(d8(t(b, 'BILLDATE'))), due(b),
                                 f'{base:.2f}', f'{base:.2f}', fxtext(fx, ccy), fxtext(fx, ccy)])
                    tot += base
        p = out / f'Opening bills - {safe}.csv'
        write_csv(p, ['Side', 'Ledger', 'Ledger Group', 'Bill Ref', 'Bill Date', 'Due or Credit Period',
                      'Bill Opening Base', 'Pending Base', 'Pending Forex Text', 'Bill Opening Forex Text'],
                  rows, control(len(rows), tot, a.scope, frm, to, a.company))
        print(f'opening bills: {len(rows)} rows, total {tot:,.2f} -> {p}')

    # 3. bill history: vouchers of ONE ledger, a few days per request
    if 'history' in what:
        rows, tot = [], 0.0
        for ln, _ in leds:
            n0 = len(rows)
            for p1, p2 in periods(frm, to, a.days):
                s = time.time()
                r = T.post(f'<TYPE>Vouchers : Ledger</TYPE><CHILDOF>{escape(ln)}</CHILDOF>'
                           '<NATIVEMETHOD>Date, VoucherTypeName, VoucherNumber, Reference, Narration, GUID, '
                           'IsCancelled, IsOptional</NATIVEMETHOD>'
                           '<NATIVEMETHOD>AllLedgerEntries.LedgerName, AllLedgerEntries.Amount, '
                           'AllLedgerEntries.BillAllocations.Name, AllLedgerEntries.BillAllocations.BillType, '
                           'AllLedgerEntries.BillAllocations.Amount, '
                           'AllLedgerEntries.BillAllocations.BillCreditPeriod</NATIVEMETHOD>',
                           p1, p2, what=f'history {ln} {p1}')
                k = 0
                for v in r.iter('VOUCHER'):
                    if t(v, 'ISCANCELLED') == 'Yes' or t(v, 'ISOPTIONAL') == 'Yes':
                        continue
                    vd = d8(t(v, 'DATE'))
                    if vd and not (p1 <= vd <= p2):
                        continue
                    for le in v.iter('ALLLEDGERENTRIES.LIST'):
                        if t(le, 'LEDGERNAME') != ln:
                            continue
                        lb = amount(t(le, 'AMOUNT'))[0]
                        for ba in le.iter('BILLALLOCATIONS.LIST'):
                            base, fx, ccy = amount(t(ba, 'AMOUNT'))
                            rows.append([udate(vd), t(v, 'VOUCHERTYPENAME'), t(v, 'VOUCHERNUMBER'), t(v, 'REFERENCE'),
                                         t(v, 'NARRATION'), t(v, 'GUID'), ln, t(ba, 'BILLTYPE'), t(ba, 'NAME'),
                                         f'{base:.2f}', fxtext(fx, ccy), due(ba), f'{lb:.2f}'])
                            tot += base; k += 1
                print(f'  {ln} {p1:%d-%b-%y}..{p2:%d-%b-%y}: {k} rows, {time.time() - s:.1f}s', flush=True)
            print(f'{ln}: {len(rows) - n0} rows')
        p = out / f'Bill history - {safe}.csv'
        write_csv(p, ['Voucher Date', 'Voucher Type', 'Voucher Number', 'Reference No', 'Narration', 'Voucher GUID',
                      'Ledger', 'Bill Type', 'Bill Ref', 'Bill Amount Base', 'Bill Forex Text', 'Due or Credit Period',
                      'Ledger Line Amount Base'],
                  rows, control(len(rows), tot, a.scope, frm, to, a.company))
        print(f'bill history: {len(rows)} rows, total {tot:,.2f} -> {p}')
    print(f'done in {time.time() - t0:.0f}s')


if __name__ == '__main__':
    main()
