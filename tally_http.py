"""Pull the ledger list straight from TallyPrime's HTTP/XML gateway (no TDL to load, no Alt+F2).

    python tally_http.py ledgers --from 1-Sep-2026 --to 10-Sep-2026 [--company "NAME"] [--out folder]
    python tally_http.py companies

Writes a file in exactly the v13 "DDCO Ledger Masters CSV" layout (UTF-16, 12 columns, CONTROL line),
so the TB Builder app reads it unchanged.

Why this replaces the TDL ledger export
---------------------------------------
The v13 TDL took Opening from $OpeningBalance / $TBalOpening. Outside Tally's own Trial Balance screen both
return the balance at the START OF THE BOOKS (1-Apr), not at the Alt+F2 From date, and $TBalDebits /
$TBalCredits come back blank. So a 1-Sep..10-Sep ledger list carried 1-Apr openings and never tied to the
day book.

Here the period is set explicitly per request (SVFROMDATE / SVTODATE) and every figure comes from two
point-in-time snapshots of the same Tally methods:
    snapshot(D) = $ClosingBalance, $DebitTotals, $CreditTotals as at D   (books start .. D)
    Opening at From = snapshot(From - 1).closing      (= master opening when From is the books' first day)
    Period Debits   = snapshot(To).debits  - snapshot(From - 1).debits
    Period Credits  = snapshot(To).credits - snapshot(From - 1).credits
    Closing at To   = snapshot(To).closing
and every ledger is checked: Opening - Debits + Credits = Closing (Cr positive), before anything is written.

Request practices (as in dhananjay1405/tally-database-loader and other Tally XML clients):
  * TYPE=Data with an inline TDL report, one XMLTAG per field -> flat <ROW><F..> output, XML-escaped by Tally
  * request sent as UTF-16 (charset declared) so non-ASCII company/ledger names survive both ways
  * response decoded by sniffing UTF-16/UTF-8, invalid XML char references (&#4; etc.) stripped before parsing
  * amounts emitted as plain signed numbers ($$NumValue + $$IsDebit), never Tally's "1,23,456.00 Dr" text
  * <LINEERROR>, empty company, timeouts and refused connections reported as plain-English errors
"""
from __future__ import annotations

import argparse
import re
import sys
import time
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from xml.sax.saxutils import escape

LAYOUT = "v13-http"
TOL = 0.005

# XML 1.0 forbids most control characters, even as &#n; references; Tally emits them from pasted text.
_BAD_REF = re.compile(r"&#(?:x0*(?:[0-8bcef]|1[0-9a-f])|0*(?:[0-8]|1[124-9]|2[0-9]|3[01]));", re.I)
_BAD_CHR = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


class TallyError(RuntimeError):
    pass


# ----------------------------------------------------------------------------- transport
class TallyClient:
    def __init__(self, host: str = "localhost", port: int = 9000, timeout: float = 600, retries: int = 2):
        self.url = f"http://{host}:{port}"
        self.timeout, self.retries = timeout, retries

    def post(self, envelope: str, allow_empty: bool = False) -> str:
        body = envelope.encode("utf-16")  # BOM + UTF-16LE
        req = urllib.request.Request(self.url, data=body, method="POST",
                                     headers={"Content-Type": "text/xml;charset=utf-16"})
        last = None
        for attempt in range(self.retries + 1):
            try:
                with urllib.request.urlopen(req, timeout=self.timeout) as r:
                    raw = r.read()
                break
            except urllib.error.URLError as e:  # refused / reset: Tally busy or not running
                last = e
                time.sleep(2 * (attempt + 1))
            except TimeoutError as e:
                raise TallyError(f"Tally did not answer within {self.timeout:.0f}s. "
                                 "Close any open report in Tally and try again.") from e
        else:
            raise TallyError(f"Cannot reach Tally at {self.url} ({getattr(last, 'reason', last)}). Is TallyPrime "
                             "open, and is F1 > Settings > Connectivity > 'TallyPrime acts as' Server/Both, port "
                             f"{self.url.rsplit(':', 1)[1]}?")
        text = self._decode(raw)
        if not text.strip() and not allow_empty:
            raise TallyError("Tally returned an empty reply. Is a company open?")
        if text.lstrip().startswith("<EXCEPTION>"):
            raise TallyError(f"Tally raised an exception: {text.strip()[:300]}")
        err = re.search(r"<LINEERROR>(.*?)</LINEERROR>", text, re.S)
        if err:
            raise TallyError(f"Tally rejected the request: {err.group(1).strip()}")
        return text

    @staticmethod
    def _decode(raw: bytes) -> str:
        if raw.startswith(b"\xff\xfe") or (len(raw) > 1 and raw[1] == 0):
            txt = raw.decode("utf-16-le", errors="replace")
        elif raw.startswith(b"\xfe\xff") or (len(raw) > 1 and raw[0] == 0):
            txt = raw.decode("utf-16-be", errors="replace")
        else:
            txt = raw.decode("utf-8", errors="replace")
        txt = txt.lstrip("﻿")
        return _BAD_CHR.sub("", _BAD_REF.sub("", txt))

    # ------------------------------------------------------------------ inline-TDL report
    def rows(self, collection: str, fields: dict[str, str], *, company: str | None = None,
             from_date: date | None = None, to_date: date | None = None, extra_tdl: str = "") -> list[dict]:
        """Flat export: one <ROW> per object of `collection`, one tag per field expression."""
        svars = ["<SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>"]
        if company:
            svars.append(f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>")
        fields = dict(fields)
        if from_date or to_date:
            # Static SVFROMDATE/SVTODATE alone are not reliably applied: Tally can keep the period of an earlier
            # request. Set the period with Tally's own "Change Period" action first (as tally-database-loader
            # does), then echo the period back in every row and refuse the data if it is not the one asked for.
            self.set_period(from_date or to_date, to_date or from_date, company)
            svars.append(f"<SVFROMDATE>{_td(from_date or to_date)}</SVFROMDATE>")
            svars.append(f"<SVTODATE>{_td(to_date or from_date)}</SVTODATE>")
            fields["ZZFROM"] = "$$String:##SVFromDate:UniversalDate"
            fields["ZZTO"] = "$$String:##SVToDate:UniversalDate"
        tags = list(fields)
        fdefs = "".join(f"<FIELD NAME='DDF{t}'><SET>{escape(expr)}</SET><XMLTAG>{t}</XMLTAG></FIELD>"
                        for t, expr in fields.items())
        env = f"""<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST><TYPE>Data</TYPE>
<ID>DDRep</ID></HEADER><BODY><DESC><STATICVARIABLES>{''.join(svars)}</STATICVARIABLES><TDL><TDLMESSAGE>
<REPORT NAME='DDRep'><FORMS>DDForm</FORMS></REPORT>
<FORM NAME='DDForm'><PARTS>DDPart</PARTS><XMLTAG>DATA</XMLTAG></FORM>
<PART NAME='DDPart'><LINES>DDLine</LINES><REPEAT>DDLine : {collection}</REPEAT><SCROLLED>Vertical</SCROLLED></PART>
<LINE NAME='DDLine'><FIELDS>{','.join('DDF' + t for t in tags)}</FIELDS><XMLTAG>ROW</XMLTAG></LINE>
{fdefs}{extra_tdl}</TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>"""
        text = self.post(env)
        try:
            root = ET.fromstring(text)
        except ET.ParseError as e:
            raise TallyError(f"Tally's reply is not valid XML ({e}). First 300 chars: {text[:300]!r}") from e
        out = [{t: (row.findtext(t) or "").strip() for t in tags} for row in root.iter("ROW")]
        if out and (from_date or to_date):
            want = (from_date or to_date, to_date or from_date)
            got = (_d(out[0]["ZZFROM"]), _d(out[0]["ZZTO"]))
            if got != want:
                raise TallyError(f"Tally used the period {got[0]} to {got[1]} instead of {want[0]} to {want[1]}. "
                                 "Close any report open in Tally (Esc to Gateway) and run again.")
            for r in out:
                r.pop("ZZFROM"), r.pop("ZZTO")
        return out

    def set_period(self, frm: date, to: date, company: str | None = None) -> None:
        sv = f"<SVCURRENTCOMPANY>{escape(company)}</SVCURRENTCOMPANY>" if company else ""
        self.post(f"""<ENVELOPE><HEADER><VERSION>1</VERSION><TALLYREQUEST>Export</TALLYREQUEST><TYPE>Data</TYPE>
<ID>DDSetPeriod</ID></HEADER><BODY><DESC><STATICVARIABLES>{sv}</STATICVARIABLES><TDL><TDLMESSAGE>
<REPORT NAME='DDSetPeriod'><USE>Change Period</USE><SET>SVFromDate : "{_td(frm)}"</SET>
<SET>SVToDate : "{_td(to)}"</SET></REPORT></TDLMESSAGE></TDL></DESC></BODY></ENVELOPE>""", allow_empty=True)

    def companies(self) -> list[dict]:
        rows = self.rows("DDCmp", {"NAME": "$Name", "START": "$$String:$StartingFrom:UniversalDate",
                                   "BOOKS": "$$String:$BooksFrom:UniversalDate",
                                   "EDU": "$$LicenseInfo:IsEducationalMode"},
                         extra_tdl="<COLLECTION NAME='DDCmp'><TYPE>Company</TYPE></COLLECTION>")
        for r in rows:
            r["START"] = _d(r["START"])
            r["BOOKS"] = _d(r["BOOKS"]) or r["START"]
        return rows


def _td(d: date) -> str:
    """Tally's own date text, e.g. 1-Sep-2026 (format used by the reference clients)."""
    return f"{d.day}-{d:%b-%Y}"


def _d(s: str) -> date | None:
    for fmt in ("%d-%b-%Y", "%d-%b-%y", "%Y%m%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            pass
    return None


def _f(s: str) -> float:
    """Tally number text -> float. Tally writes negatives as '(-)12.34' and may append Dr/Cr."""
    t = (s or "").replace(",", "").replace("(-)", "-").strip()
    if not t:
        return 0.0
    sign = 1.0
    if t[-2:] in ("Dr", "Cr"):
        sign = -1.0 if t[-2:] == "Dr" else 1.0
        t = t[:-2].strip()
    try:
        return sign * float(t)
    except ValueError:
        raise TallyError(f"Unexpected number from Tally: {s!r}") from None


def signed(method: str) -> str:
    """Signed base-currency amount as a plain number, Tally convention: negative = Dr."""
    return f"If $$IsEmpty:{method} Then 0 Else If $$IsDebit:{method} Then -$$NumValue:{method} Else $$NumValue:{method}"


# ----------------------------------------------------------------------------- ledger list
@dataclass
class LedgerRow:
    name: str
    parent: str
    primary: str
    currency: str
    bill_wise: str
    guid: str
    opening: float
    debits: float      # positive
    credits: float     # positive
    closing: float


SNAP_FIELDS = {
    "GUID": "$GUID", "NAME": "$Name",
    "CL": signed("$ClosingBalance"),
    "DR": "$$NumValue:$DebitTotals", "CR": "$$NumValue:$CreditTotals",
    "OP": signed("$OpeningBalance"),
}
MASTER_FIELDS = {"GUID": "$GUID", "NAME": "$Name", "PARENT": "$Parent", "PRIMARY": "$_PrimaryGroup",
                 "CUR": "$CurrencyName", "BW": "If $IsBillWiseOn Then \"Yes\" Else \"No\"",
                 # Profit & Loss A/c sits directly under Primary; Tally folds the year's profit into its balance
                 "PL": "If $$IsEqual:$Parent:$$SysName:Primary Then \"Yes\" Else \"No\""}
LEDGER_COLL = "<COLLECTION NAME='DDLed'><TYPE>Ledger</TYPE></COLLECTION>"


def _snapshot(cl: TallyClient, company: str, books: date, as_at: date) -> dict[str, dict]:
    rows = cl.rows("DDLed", SNAP_FIELDS, company=company, from_date=books, to_date=as_at, extra_tdl=LEDGER_COLL)
    return {r["GUID"]: {"cl": _f(r["CL"]), "dr": _f(r["DR"]), "cr": _f(r["CR"]), "op": _f(r["OP"])} for r in rows}


def fetch_ledgers(cl: TallyClient, company: str, frm: date, to: date, log=print) -> list[LedgerRow]:
    cos = {c["NAME"]: c for c in cl.companies()}
    if company not in cos:
        raise TallyError(f"Company '{company}' is not open in Tally. Open companies: {', '.join(cos) or 'none'}")
    books = cos[company]["BOOKS"]
    if cos[company].get("EDU") == "Yes":
        # Educational (unlicensed) mode: Tally only accepts the 1st, 2nd and 31st of a month as dates; any other
        # date silently becomes blank and the balances would be for the wrong day.
        ok = lambda d: d.day in (1, 2, 31)
        need = [("From - 1", frm - timedelta(days=1))] if frm > books else []
        bad = [f"{lbl} = {d:%d-%b-%Y}" for lbl, d in need + [("To", to)] if not ok(d)]
        if bad:
            raise TallyError("TallyPrime is running in Educational mode (no licence), which only allows dates on "
                             "the 1st, 2nd or 31st of a month. Not allowed here: " + ", ".join(bad) + ". Run this "
                             "on a licensed Tally, or pick a period that starts on the 1st/2nd/3rd and ends on "
                             "the 1st/2nd/31st.")
    if frm < books or to < frm:
        raise TallyError(f"Period {frm:%d-%b-%Y}..{to:%d-%b-%Y} is invalid (books begin {books:%d-%b-%Y}).")

    log(f"Reading ledger masters from '{company}'…")
    masters = cl.rows("DDLed", MASTER_FIELDS, company=company, extra_tdl=LEDGER_COLL)
    if not masters:
        raise TallyError(f"Tally returned no ledgers for '{company}'.")
    log(f"  {len(masters):,} ledgers. Balances as at {to:%d-%b-%Y}…")
    end = _snapshot(cl, company, books, to)
    if frm > books:
        log(f"  Balances as at {frm - timedelta(days=1):%d-%b-%Y} (= opening on {frm:%d-%b-%Y})…")
        start = _snapshot(cl, company, books, frm - timedelta(days=1))
    else:  # From is the first day of the books: opening is the master opening, nothing before it
        start = {g: {"cl": v["op"], "dr": 0.0, "cr": 0.0} for g, v in end.items()}

    out, missing, broken = [], [], []
    for m in masters:
        g = m["GUID"]
        if g not in end or g not in start:
            missing.append(m["NAME"])
            continue
        s, e = start[g], end[g]
        dr, cr = e["dr"] - s["dr"], e["cr"] - s["cr"]
        if m["PL"] == "Yes":
            # Tally's $ClosingBalance here includes the current profit, which the trial balance shows through
            # the income/expense ledgers instead. Keep only the master opening and entries posted to it.
            op = e["op"] - s["dr"] + s["cr"] if frm > books else e["op"]
            cl_ = op - dr + cr
        else:
            op, cl_ = s["cl"], e["cl"]
        r = LedgerRow(m["NAME"], m["PARENT"], m["PRIMARY"], m["CUR"], m["BW"], g,
                      opening=round(op, 2), debits=round(dr, 2), credits=round(cr, 2), closing=round(cl_, 2))
        if abs(r.opening - r.debits + r.credits - r.closing) > TOL:
            broken.append(f"{r.name}: {r.opening:,.2f} - {r.debits:,.2f} + {r.credits:,.2f} != {r.closing:,.2f}")
        out.append(r)
    if missing:
        raise TallyError(f"{len(missing)} ledgers missing from a balance snapshot (e.g. {missing[:5]}). "
                         "Was a ledger created or deleted while exporting? Run it again.")
    if broken:
        raise TallyError(f"{len(broken)} ledgers do not roll forward inside Tally's own figures:\n  "
                         + "\n  ".join(broken[:20]))
    return sorted(out, key=lambda r: r.name.lower())


# ----------------------------------------------------------------------------- v13 file
def _q(s: str) -> str:
    # ASCII export never escaped quotes; the app anchors rows on the GUID, so a doubled quote is harmless
    return '"' + (s or "").replace("\r", " ").replace("\n", " ").replace('"', "'") + '"'


def _n(x: float) -> str:
    return "" if abs(x) < 0.005 else f"{x:.2f}"


def _tally_date(d: date) -> str:
    return f"{d.day}-{d:%b-%y}"


def write_v13(rows: list[LedgerRow], path: Path, company: str, frm: date, to: date) -> Path:
    lines = []
    for r in rows:
        lines.append(",".join([_q(r.name), _q(r.parent), _q(r.primary), _q(r.currency), _q(r.bill_wise),
                               _n(r.opening), _n(r.closing), _n(r.opening), _n(-r.debits), _n(r.credits),
                               _n(r.closing), _q(r.guid)]) + ",")
    lines.append(",".join(['"CONTROL"', '"Ledgers"', str(len(rows)), '"From"', f'"{_tally_date(frm)}"', '"To"',
                           f'"{_tally_date(to)}"', '"Company"', _q(company), '"Layout"', f'"{LAYOUT}"']) + ",")
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-16", newline="\r\n") as fh:
        fh.write("\n".join(lines) + "\n")
    return path


# ----------------------------------------------------------------------------- CLI
def _arg_date(s: str) -> date:
    d = _d(s) or _d(s.replace("/", "-"))
    if not d:
        raise argparse.ArgumentTypeError(f"not a date: {s} (use e.g. 1-Sep-2026)")
    return d


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--host", default="localhost")
    ap.add_argument("--port", type=int, default=9000)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("companies")
    lp = sub.add_parser("ledgers")
    lp.add_argument("--from", dest="frm", type=_arg_date, required=True)
    lp.add_argument("--to", type=_arg_date, required=True)
    lp.add_argument("--company")
    lp.add_argument("--out", type=Path, default=Path("."))
    a = ap.parse_args(argv)
    cl = TallyClient(a.host, a.port)
    try:
        cos = cl.companies()
        if a.cmd == "companies":
            for c in cos:
                print(f"{c['NAME']}  (books from {c['BOOKS']:%d-%b-%Y})")
            return 0
        company = a.company or (cos[0]["NAME"] if len(cos) == 1 else None)
        if not company:
            raise TallyError("More than one company is open; pass --company. Open: "
                             + ", ".join(c["NAME"] for c in cos))
        t0 = time.time()
        rows = fetch_ledgers(cl, company, a.frm, a.to)
        safe = re.sub(r'[\\/:*?"<>|]+', "_", company)
        path = write_v13(rows, a.out / f"Ledgers {safe} {a.frm:%d-%b-%Y} to {a.to:%d-%b-%Y}.txt",
                         company, a.frm, a.to)
        op = sum(r.opening for r in rows)
        cl_ = sum(r.closing for r in rows)
        print(f"{len(rows):,} ledgers in {time.time() - t0:.0f}s -> {path}")
        print(f"  Opening net {op:,.2f} | Debits {sum(r.debits for r in rows):,.2f} | "
              f"Credits {sum(r.credits for r in rows):,.2f} | Closing net {cl_:,.2f}")
        print("  (a non-zero opening/closing net is Tally's 'Difference in opening balances')")
        return 0
    except TallyError as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
