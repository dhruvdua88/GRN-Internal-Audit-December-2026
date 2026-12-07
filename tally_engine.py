"""Tally TB engine.

Reads Tally day book + ledger .txt exports (UTF-16, headerless, ending in a
"CONTROL" line), runs control checks, and builds a trial balance:

    Opening  = balance in the ledger export whose "From" date = first day book date
    Debit /
    Credit   = every day book line in the dropped files
    Closing  = Opening - Debit + Credit         (Tally sign: negative = Dr)

Any FAIL check stops the trial balance from being produced.
"""
from __future__ import annotations

import csv
import hashlib
import os
import re
import shutil
import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from functools import lru_cache
from pathlib import Path
from typing import Callable

import duckdb
import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq
import yaml

APP_VERSION = "1.0.0"
TOL = 0.01

GUID = r"[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}-[0-9a-f]{8}"
GUID_RE = re.compile(GUID)
DATE = r"\d{1,2}[-/.](?:[A-Za-z]{3}|\d{1,2})[-/.]\d{2,4}"
REC_START = re.compile(rf'^"{DATE}",')
# date, voucher type, voucher no, reference, party, narration (may hold quotes/newlines), guid, rest
REC = re.compile(rf'^"({DATE})","(.*?)","(.*?)","(.*?)","(.*?)","(.*)","({GUID})",(.*)$', re.S)
# ledger, Dr/Cr, debit, credit, amount, foreign-currency amount, line no, trailing
REST = re.compile(r'^"(.*)","(Dr|Cr|)",([^,]*),([^,]*),([^,]*),([^,]*),([^,]*),\s*$', re.S)
# "v14 booking" layout: the same 14 columns, then 7 quoted text columns (Booking ID, Lead Pax, PAN, Started By,
# UDF Text 27519, UDF Date 27550, UDF Date 27574); "v14 booking2" adds an 8th, UDF Date 27551. The five number columns are never quoted, which is what
# separates them from the quoted booking columns (a blank Lead Pax must not be read as a blank Dr/Cr).
REST_BOOKING = re.compile(r'^"(.*)","(Dr|Cr|)",([^,"]*),([^,"]*),([^,"]*),([^,"]*),([^,"]*),"(.*)",\s*$', re.S)
LED_END = re.compile(rf'"{GUID}",\s*$')
LED = re.compile(
    # final v15.1: two forex texts (closing, opening in the ledger's own currency) before the GUID
    rf'^"(.*)","(.*?)","(.*?)","(.*?)","(.*?)",([^,]*),([^,]*),([^,]*),([^,]*),([^,]*),([^,]*),'
    rf'(?:"?([^,"]*)"?,"?([^,"]*)"?,)?"({GUID})",\s*$',
    re.S)
FC = re.compile(r"^(-?)\s*([^\d\s.\-]+)?\s*(-?[\d.]+)$")
CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")  # characters Excel rejects (keeps tab/newline)
PL_GROUPS = {"Sales Accounts", "Purchase Accounts", "Direct Expenses", "Indirect Expenses",
             "Direct Incomes", "Indirect Incomes"}

DAYBOOK_SCHEMA = pa.schema([
    ("source_file", pa.string()), ("period_from", pa.date32()),
    ("voucher_date", pa.date32()), ("voucher_type", pa.string()), ("voucher_no", pa.string()),
    ("reference", pa.string()), ("party", pa.string()), ("narration", pa.string()),
    ("voucher_guid", pa.string()), ("ledger", pa.string()), ("dr_cr", pa.string()),
    ("debit", pa.float64()), ("credit", pa.float64()), ("amount", pa.float64()),
    ("fc_currency", pa.string()), ("fc_amount", pa.float64()), ("line_no", pa.int64()),
    # only filled from the "DDCO Day Book CSV + Booking details" export (Layout "v14 booking"); null otherwise.
    # Voucher-level values, repeated on every line of the voucher. Keep these LAST: older readers use the columns above.
    ("booking_id", pa.string()), ("lead_pax", pa.string()), ("pan", pa.string()), ("started_by", pa.string()),
    ("udf_text_27519", pa.string()), ("udf_date_27550", pa.date32()), ("udf_date_27574", pa.date32()),
    ("udf_date_27551", pa.date32()),   # "v14 booking2" only
])
BOOKING_COLS = ["booking_id", "lead_pax", "pan", "started_by", "udf_text_27519", "udf_date_27550", "udf_date_27574",
                "udf_date_27551"]
LEDGER_SCHEMA = pa.schema([
    ("source_file", pa.string()), ("period_from", pa.date32()),
    ("ledger", pa.string()), ("parent_group", pa.string()), ("primary_group", pa.string()),
    ("currency", pa.string()), ("bill_wise", pa.string()), ("opening", pa.float64()),
    # v13 TDL: 7 closing at To, 8 TB opening, 9 TB debits, 10 TB credits, 11 TB closing
    # (v12 exports: these columns ran to the end of the year and are not used)
    ("tally_col7", pa.float64()), ("tally_col8", pa.float64()), ("tally_col9", pa.float64()),
    ("tally_col10", pa.float64()), ("tally_col11", pa.float64()), ("ledger_guid", pa.string()),
    # final v15.1: balance in the ledger's own currency, e.g. "USD 8175.82" (blank in older exports)
    ("closing_forex", pa.string()), ("opening_forex", pa.string()),
])

Progress = Callable[[float, str], None]


# ----------------------------------------------------------------------------- helpers
@lru_cache(maxsize=4096)
def parse_date(s: str) -> date | None:
    s = s.strip().strip('"')
    for fmt in ("%d-%b-%y", "%d-%b-%Y", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%d-%m-%y", "%d/%m/%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def num(s: str) -> float | None:
    s = s.strip().strip('"')
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def fc_split(s: str):
    s = s.strip().strip('"')
    if not s:
        return None, None
    m = FC.match(s)
    if not m:
        return None, None
    sign, cur, val = m.groups()
    try:
        v = float(val)
    except ValueError:
        return None, None
    return cur, (-v if sign else v)


def clean(s: str | None) -> str | None:
    if s is None:
        return None
    s = CTRL.sub("", s)
    return s if s != "" else None


def norm_key(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", name.lower())


def writable_root(root: Path) -> Path:
    """root if a folder can be made in it, else Documents/TB Builder Output (read-only places: Program Files,
    a network share, a CD)."""
    try:
        root.mkdir(parents=True, exist_ok=True)
        t = root / f".tb_write_test_{os.getpid()}"
        t.mkdir()
        t.rmdir()
        return root
    except OSError:
        alt = Path.home() / "Documents" / "TB Builder Output"
        alt.mkdir(parents=True, exist_ok=True)
        return alt


def sql_path(p) -> str:
    """A file path for a quoted SQL string: forward slashes, a ' doubled (D:/Clients/O'Brien/...)."""
    return Path(p).as_posix().replace("'", "''")


def fmt_d(d: date | None) -> str:
    return d.strftime("%d-%b-%Y") if d else "?"


def money(x: float) -> str:
    return f"{x:,.2f}"


def sha256(path: Path, progress: Progress | None = None, base=0.0, span=0.0) -> str:
    h = hashlib.sha256()
    size = max(path.stat().st_size, 1)
    done = 0
    with open(path, "rb") as fh:
        while chunk := fh.read(8 << 20):
            h.update(chunk)
            done += len(chunk)
            if progress:
                progress(base + span * done / size, f"Fingerprinting {path.name}")
    return h.hexdigest()


# ----------------------------------------------------------------------------- detection
@dataclass
class TallyFile:
    path: Path
    size: int = 0
    kind: str = "unknown"          # daybook | ledger | unknown
    encoding: str = "utf-16"
    company_id: str | None = None
    from_date: date | None = None
    to_date: date | None = None       # only filled by the v13 TDL
    layout: str = "v12"
    from_guessed: bool = False        # older TDL: no From date in the CONTROL line
    footer_count: int | None = None
    footer_dr: float | None = None
    footer_cr: float | None = None
    problem: str | None = None
    sha256: str = ""
    # filled by parsing
    rows: int = 0
    rejects: int = 0
    zero_lines: int = 0
    reject_samples: list = field(default_factory=list)
    dr_total: float = 0.0
    cr_total: float = 0.0
    min_date: date | None = None
    max_date: date | None = None
    booking_lines: int = 0            # "v14 booking" files: lines that carry a Booking ID
    bad_booking_dates: int = 0        # ... and UDF dates that were not blank but could not be read as a date
    repeat_lines: int = 0             # lines equal to an earlier line of the same voucher (ledger, Dr/Cr, amount)
    empty: bool = False               # day book with no entries (a month without vouchers): only the CONTROL line

    @property
    def has_booking(self) -> bool:
        """Day book exported with the 7 booking columns (CONTROL line: Layout "v14 booking")."""
        return self.kind == "daybook" and "booking" in (self.layout or "").lower()

    @property
    def booking_ncols(self) -> int:
        """Booking columns after the 14 day book columns: 7 ("v14 booking"), 8 ("v14 booking2": + UDF Date 27551)."""
        return 8 if "booking2" in (self.layout or "").lower() else 7

    @property
    def name(self) -> str:
        return self.path.name

    @property
    def label(self) -> str:
        return {"daybook": "Day book", "ledger": "Ledger list",
                "bills": "Bills outstanding file (not used here)"}.get(self.kind, "Not recognised")


def detect(path: str | Path) -> TallyFile:
    """Identify a file by its content: kind, company, From date, CONTROL totals."""
    p = Path(path)
    tf = TallyFile(path=p)
    try:
        tf.size = p.stat().st_size
        with open(p, "rb") as fh:
            head = fh.read(65536)
            tail_len = min(tf.size, 32768)
            fh.seek(tf.size - tail_len)
            tail = fh.read()
    except OSError as e:
        tf.problem = f"Cannot open the file ({e.strerror})."
        return tf
    if head.startswith(b"\xff\xfe"):
        tf.encoding, codec, unit = "utf-16", "utf-16-le", 2
    elif head.startswith(b"\xfe\xff"):
        tf.encoding, codec, unit = "utf-16", "utf-16-be", 2
    else:
        tf.encoding, codec, unit = "utf-8-sig", "utf-8", 1
    if unit == 2 and len(tail) % 2:
        tail = tail[1:]
    head_txt = head[2:].decode(codec, errors="ignore") if unit == 2 else head.decode("utf-8", errors="ignore")
    tail_txt = tail.decode(codec, errors="ignore")

    g = GUID_RE.search(head_txt)
    tf.company_id = g.group(0)[:36] if g else None

    footer = None
    for line in reversed(tail_txt.splitlines()):
        line = line.lstrip("﻿")       # an empty export (0 rows) has the CONTROL line first, after the BOM
        if line.startswith('"CONTROL",'):
            footer = line
            break
    if footer is None:
        tf.problem = ("This is not a complete Tally export: the CONTROL line at the end is missing. "
                      "Re-export it from Tally (the file may have been cut off or edited).")
        return tf
    row = next(csv.reader([footer]))
    kv = {row[i].strip().lower(): row[i + 1] for i in range(1, len(row) - 1) if row[i]}
    if row[1:2] == ["Vouchers"]:
        tf.kind = "daybook"
        tf.footer_count = int(float(kv.get("lines", "nan"))) if kv.get("lines") else None
        tf.footer_dr = num(kv.get("dr total", ""))
        tf.footer_cr = num(kv.get("cr total", ""))
    elif row[1:2] == ["Ledgers"]:
        tf.kind = "ledger"
        tf.footer_count = int(float(row[2])) if len(row) > 2 and row[2] else None
    elif row[1:2] == ["Rows"] and kv.get("layout", "").lower().startswith("bills"):
        # "DDCO Bills Outstanding CSV" (open bills / bill history / opening bills), e.g. from "DDCO Export All"
        # into the same folder as the day book: recognised and set aside, not read by these tabs
        tf.kind = "bills"
        tf.layout = kv.get("layout")
        tf.from_date = parse_date(kv.get("from", ""))
        tf.to_date = parse_date(kv.get("to", "")) if kv.get("to") else None
        return tf
    else:
        tf.problem = f"Unknown Tally export type ('{row[1] if len(row) > 1 else ''}')."
        return tf
    tf.from_date = parse_date(kv.get("from", ""))
    tf.to_date = parse_date(kv.get("to", "")) if kv.get("to") else None
    tf.layout = kv.get("layout", "v12") or "v12"
    first = head_txt.lstrip("﻿").splitlines()[0] if head_txt else ""
    if tf.kind == "daybook" and first.startswith('"CONTROL",') and not tf.footer_count:
        # a period with no vouchers (e.g. one month of "DDCO Export All (fast)", one file per month): the file is
        # only its CONTROL line. Nothing to read and no GUID to name the company by: it is set aside.
        tf.empty = True
        return tf
    if tf.kind == "daybook" and not REC_START.match(first):
        tf.problem = "Day book layout not recognised (first line does not start with a date)."
    elif tf.from_date is None:
        # older TDL versions did not print From/To: day book -> date of its first entry (Tally exports in
        # date order); ledger list -> decided later from the day books (see Runner)
        tf.from_guessed = True
        if tf.kind == "daybook":
            tf.from_date = parse_date(first.split('","')[0])
    if tf.company_id is None:
        tf.problem = "No Tally GUID found, so the company cannot be identified."
    return tf


# ----------------------------------------------------------------------------- parsing
def _iter_lines(tf: TallyFile, progress: Progress | None, base: float, span: float, what: str):
    total = max(tf.size / (2 if tf.encoding == "utf-16" else 1), 1)
    read = 0
    with open(tf.path, encoding=tf.encoding, errors="replace", newline="") as fh:
        for i, line in enumerate(fh):
            read += len(line)
            if progress and i % 100000 == 0:
                progress(base + span * min(read / total, 1), f"Reading {what}: {tf.name}  ({i:,} lines)")
            line = line.rstrip("\r\n")
            if line.startswith('"CONTROL",'):
                return
            yield line


def parse_daybook(tf: TallyFile, writer: pq.ParquetWriter, progress=None, base=0.0, span=0.0):
    cols = {k: [] for k in DAYBOOK_SCHEMA.names}
    dr_c = cr_c = 0
    tf.rows = tf.rejects = tf.zero_lines = tf.booking_lines = tf.bad_booking_dates = tf.repeat_lines = 0
    seen = set()    # (guid, ledger, Dr/Cr, cents): a TDL that walks each voucher twice repeats every line
    booking = tf.has_booking
    nb = tf.booking_ncols

    def udf_date(s: str):
        s = s.strip()
        if not s:
            return None
        v = parse_date(s)
        if v is None:
            tf.bad_booking_dates += 1
        return v

    def flush():
        if cols["voucher_guid"]:
            writer.write_table(pa.table(cols, schema=DAYBOOK_SCHEMA))
            for v in cols.values():
                v.clear()

    def reject(rec):
        tf.rejects += 1
        if len(tf.reject_samples) < 20:
            tf.reject_samples.append(rec[:500])

    def handle(rec: str):
        nonlocal dr_c, cr_c
        m = REC.match(rec)
        r = extra = None
        if m and booking:
            r = REST_BOOKING.match(m.group(8))
            if r:
                # fields are separated by ","  - a comma or a quote inside a name is harmless; should a name hold
                # the separator itself, the surplus goes to Lead Pax (the only free-text name among them)
                parts = r.group(8).split('","')
                if len(parts) >= nb:
                    extra = [parts[0], '","'.join(parts[1:-(nb - 2)])] + parts[-(nb - 2):]
                else:
                    r = None
        if m and r is None:
            r = REST.match(m.group(8))          # plain 14-column line
        d = parse_date(m.group(1)) if m else None
        if not r or d is None:
            reject(rec)
            return
        _, vt, vn, ref, party, narr, guid, _ = m.groups()
        led, drcr, dr, cr, amt, fc, ln = r.groups()[:7]
        dr_v, cr_v, amt_v = num(dr), num(cr), num(amt)
        if amt_v is None:  # blank amounts = a zero line (Tally still counts it)
            amt_v = (cr_v or 0.0) - (dr_v or 0.0)
            if dr_v is None and cr_v is None:
                tf.zero_lines += 1
        cents = round(amt_v * 100)
        if cents < 0:
            dr_c -= cents
        else:
            cr_c += cents
        cur, fcv = fc_split(fc)
        try:
            ln_v = int(ln) if ln.strip() else None
        except ValueError:
            ln_v = None
        cols["source_file"].append(tf.name)
        cols["period_from"].append(tf.from_date)
        cols["voucher_date"].append(d)
        cols["voucher_type"].append(clean(vt))
        cols["voucher_no"].append(clean(vn))
        cols["reference"].append(clean(ref))
        cols["party"].append(clean(party))
        cols["narration"].append(clean(narr))
        cols["voucher_guid"].append(guid)
        cols["ledger"].append(clean(led) or "")
        cols["dr_cr"].append(drcr or None)
        cols["debit"].append(dr_v)
        cols["credit"].append(cr_v)
        cols["amount"].append(amt_v)
        cols["fc_currency"].append(cur)
        cols["fc_amount"].append(fcv)
        cols["line_no"].append(ln_v)
        k = (guid, led, drcr, cents)
        if k in seen:
            tf.repeat_lines += 1
        else:
            seen.add(k)
        if extra:
            bid = clean(extra[0].strip())
            cols["booking_id"].append(bid)
            cols["lead_pax"].append(clean(extra[1].strip()))
            cols["pan"].append(clean(extra[2].strip()))
            cols["started_by"].append(clean(extra[3].strip()))
            cols["udf_text_27519"].append(clean(extra[4].strip()))
            cols["udf_date_27550"].append(udf_date(extra[5]))
            cols["udf_date_27574"].append(udf_date(extra[6]))
            cols["udf_date_27551"].append(udf_date(extra[7]) if nb > 7 else None)
            tf.booking_lines += bid is not None
        else:
            for k in BOOKING_COLS:
                cols[k].append(None)
        tf.rows += 1
        tf.min_date = d if tf.min_date is None or d < tf.min_date else tf.min_date
        tf.max_date = d if tf.max_date is None or d > tf.max_date else tf.max_date
        if len(cols["voucher_guid"]) >= 200_000:
            flush()

    buf = None
    for line in _iter_lines(tf, progress, base, span, "day book"):
        if REC_START.match(line):
            if buf is not None:
                handle(buf)
            buf = line
        elif buf is not None:
            buf += "\n" + line
        elif line.strip():
            reject(line)
    if buf is not None:
        handle(buf)
    flush()
    tf.dr_total, tf.cr_total = dr_c / 100, cr_c / 100


def parse_ledgers(tf: TallyFile, progress=None, base=0.0, span=0.0) -> pa.Table:
    rows = []
    tf.rows = tf.rejects = 0
    buf = None
    for line in _iter_lines(tf, progress, base, span, "ledger list"):
        if buf is None and not line.strip():
            continue
        buf = line if buf is None else buf + "\n" + line
        if LED_END.search(buf):
            m = LED.match(buf)
            if m:
                g = m.groups()
                rows.append([tf.name, tf.from_date, clean(g[0]) or "", clean(g[1]), clean(g[2]), clean(g[3]),
                             clean(g[4]), num(g[5]), num(g[6]), num(g[7]), num(g[8]), num(g[9]), num(g[10]), g[13],
                             clean(g[11]), clean(g[12])])
                tf.rows += 1
            else:
                tf.rejects += 1
                if len(tf.reject_samples) < 20:
                    tf.reject_samples.append(buf[:500])
            buf = None
    if buf and buf.strip():
        tf.rejects += 1
        tf.reject_samples.append(buf[:500])
    cols = list(zip(*rows)) if rows else [[] for _ in LEDGER_SCHEMA.names]
    return pa.table({n: list(c) for n, c in zip(LEDGER_SCHEMA.names, cols)}, schema=LEDGER_SCHEMA)


# ----------------------------------------------------------------------------- config
def load_config(path: Path) -> dict:
    if path.exists():
        with open(path, encoding="utf-8") as fh:
            return yaml.safe_load(fh) or {}
    return {}


# ----------------------------------------------------------------------------- checks
@dataclass
class Check:
    title: str
    status: str          # PASS | WARN | FAIL | INFO
    detail: str


@dataclass
class RunResult:
    status: str = "FAIL"
    company: str = ""
    currency: str = ""
    period_from: date | None = None
    period_to: date | None = None
    checks: list[Check] = field(default_factory=list)
    out_dir: Path | None = None
    excel: Path | None = None
    summary: str = ""
    seconds: float = 0.0


class Runner:
    """mode='tb'      : day books + ledger lists -> checked trial balance
       mode='daybook' : day books only -> checked Parquet + CSV + Excel summary for analysis"""

    def __init__(self, paths, config_path: Path, progress: Progress | None = None, out_root: Path | None = None,
                 mode: str = "tb", csv_export: bool = True):
        self.mode = mode
        self.csv_export = csv_export
        self.paths = [Path(p) for p in dict.fromkeys(str(Path(p).resolve()) for p in paths)]
        self.config = load_config(config_path)
        self.progress = progress or (lambda f, m: None)
        self.out_root = out_root
        self.res = RunResult()

    def add(self, title, status, detail=""):
        self.res.checks.append(Check(title, status, detail))

    @property
    def failed(self):
        return any(c.status == "FAIL" for c in self.res.checks)

    # ------------------------------------------------------------------ main
    def run(self) -> RunResult:
        t0 = time.time()
        try:
            self._run()
        except Exception as e:  # never crash the UI; report as a failed check
            import traceback
            self.add("Unexpected error", "FAIL", f"{e}\n\n{traceback.format_exc()[-1500:]}")
            self._write_outputs(None)
        self.res.seconds = time.time() - t0
        fails = sum(c.status == "FAIL" for c in self.res.checks)
        warns = sum(c.status == "WARN" for c in self.res.checks)
        self.res.status = "FAIL" if fails else ("WARN" if warns else "PASS")
        return self.res

    def _run(self):
        P = self.progress
        P(0.0, "Checking files…")
        files = [detect(p) for p in self.paths]
        side = [f for f in files if f.kind == "bills"]   # bills outstanding files: recognised, not used here
        files = [f for f in files if f.kind != "bills"]
        # day books with no entries (a month without vouchers, from a one-file-per-month export): set aside, but
        # their periods still count when looking for a gap between day books
        self.empty_daybooks = [f for f in files if f.empty]
        files = [f for f in files if not f.empty]
        self.files = files
        if side:
            self.add("Bills outstanding files", "INFO", "Recognised and left aside (the trial balance and day book "
                     "do not use them): " + ", ".join(f.name for f in side))
        if self.empty_daybooks:
            self.add("Day books with no entries", "INFO", "No vouchers in the period of these files (only Tally's "
                     "control line), so there is nothing to read: " + ", ".join(
                         f"{f.name} ({fmt_d(f.from_date)} to {fmt_d(f.to_date)})" for f in self.empty_daybooks))
        bad = [f for f in files if f.problem]
        if not files:
            self.add("Files dropped", "FAIL", "The day books given have no entries, so there is nothing to build from."
                     if self.empty_daybooks else "No files were given.")
        elif bad:
            self.add("Files recognised", "FAIL", "\n".join(f"{f.name}: {f.problem}" for f in bad))
        else:
            self.add("Files recognised", "PASS",
                     "\n".join(f"{f.name}: {f.label} from {fmt_d(f.from_date)}" for f in files))
        good = [f for f in files if not f.problem]

        # company
        ids = sorted({f.company_id for f in good})
        companies = self.config.get("companies") or {}
        if len(ids) > 1:
            self.res.company = good[0].path.parent.name + " (mixed companies)"
            self.add("All files from one company", self.soft("FAIL"),
                     "The files come from different Tally companies:\n" + "\n".join(
                         f"{companies.get(i, {}).get('name', i)}: " +
                         ", ".join(f.name for f in good if f.company_id == i) for i in ids))
        elif ids:
            cfg = companies.get(ids[0])
            if cfg:
                self.res.company, self.res.currency = cfg.get("name", ids[0]), cfg.get("currency", "")
                self.add("All files from one company", "PASS", f"{self.res.company}  (Tally company ID {ids[0]})")
            else:
                self.res.company = good[0].path.parent.name
                self.add("All files from one company", "WARN",
                         f"Company ID {ids[0]} is not in subsidiaries.yaml, so it is named after the folder "
                         f"('{self.res.company}'). Add it to subsidiaries.yaml to give it a proper name and currency.")
        self.cfg = companies.get(ids[0], {}) if len(ids) == 1 else {}

        daybooks = sorted([f for f in good if f.kind == "daybook"], key=lambda f: f.from_date)
        start = daybooks[0].from_date if daybooks else None
        notes = [f"{f.name}: no 'From' date in the file (older TDL) - taken as {fmt_d(f.from_date)}, "
                 f"the date of its first entry." for f in daybooks if f.from_guessed]
        for l in good:
            if l.kind == "ledger" and l.from_date is None:
                l.from_date = start
                if start:
                    notes.append(f"{l.name}: no 'From' date in the file (older TDL) - taken as balances at "
                                 f"{fmt_d(start)}, the start of the day books. Make sure it was exported "
                                 f"with Alt+F2 From {fmt_d(start)}.")
        if notes:
            self.add("Period dates", "WARN", "\n".join(notes) +
                     "\nRe-export with the v14 TDL to have the dates printed in the files.")
        ledgers = sorted([f for f in good if f.kind == "ledger" and f.from_date], key=lambda f: f.from_date)
        self.daybooks, self.ledgers = daybooks, ledgers
        if not daybooks:
            unusable = [f.name for f in bad if f.kind == "daybook"]
            self.add("Day book present", "FAIL",
                     ("Day book(s) dropped but not usable - see 'Files recognised': " + ", ".join(unusable))
                     if unusable else "No Tally day book export was dropped.")
        self.opening_file = next((l for l in ledgers if l.from_date == start), None)
        if self.mode == "daybook" and ledgers:
            self.add("Ledger lists", "INFO", "Ledger lists are not needed for a day book export and were ignored: " +
                     ", ".join(l.name for l in ledgers))
            ledgers = self.ledgers = []
        if self.mode == "tb" and daybooks and not self.opening_file:
            have = ", ".join(f"{l.name} (from {fmt_d(l.from_date)})" for l in ledgers) or "none"
            self.add("Opening balances available", "FAIL",
                     f"The day books start on {fmt_d(start)}, so a ledger export 'From {fmt_d(start)}' is needed "
                     f"for opening balances. Ledger exports given: {have}.")
        starts = [f.from_date for f in daybooks]
        dup = {d for d in starts if starts.count(d) > 1}
        if dup:
            self.add("Day book periods do not overlap", self.soft("FAIL"),
                     "More than one day book starts on " + ", ".join(fmt_d(d) for d in sorted(dup)) +
                     ". The same period was probably dropped twice.")
        if self.failed:
            self._write_outputs(None)
            return

        # fingerprints
        used = daybooks + ledgers
        total = sum(f.size for f in used) or 1
        done = 0
        for f in used:
            f.sha256 = sha256(f.path, P, 0.02 + 0.10 * done / total, 0.10 * f.size / total)
            done += f.size

        # parse
        self.work = self._work_dir()
        pq_dir = self.work / "parquet"
        pq_dir.mkdir(parents=True, exist_ok=True)
        db_path = pq_dir / "daybook.parquet"
        span_total = sum(f.size for f in daybooks) or 1
        pos = 0.12
        with pq.ParquetWriter(db_path, DAYBOOK_SCHEMA, compression="zstd", compression_level=9) as w:
            for f in daybooks:
                sp = 0.68 * f.size / span_total
                parse_daybook(f, w, P, pos, sp)
                pos += sp
        self._check_daybooks(daybooks)
        self.con = duckdb.connect()
        self.con.execute(f"CREATE VIEW d AS SELECT * FROM read_parquet('{sql_path(db_path)}')")
        self._check_overlap(daybooks)
        self.res.period_from = daybooks[0].from_date
        self.res.period_to = max((f.to_date or f.max_date) for f in daybooks if (f.to_date or f.max_date))
        if self.mode == "daybook":
            self._write_daybook_export(db_path)
            P(1.0, "Done")
            return

        led_tables = []
        for f in ledgers:
            led_tables.append(parse_ledgers(f, P, pos, 0.02 / max(len(ledgers), 1)))
        led_path = pq_dir / "ledger.parquet"
        pq.write_table(pa.concat_tables(led_tables), led_path, compression="zstd")
        self._check_ledgers(ledgers)
        self.con.execute(f"CREATE VIEW l AS SELECT * FROM read_parquet('{sql_path(led_path)}')")
        P(0.84, "Matching ledgers…")
        mapping = self._map_ledgers()
        if self.failed:
            self._write_outputs(None)
            return
        P(0.88, "Building trial balance…")
        tb = self._build_tb(mapping)
        P(0.94, "Writing Excel…")
        self._write_outputs(tb)
        P(1.0, "Done")

    # ------------------------------------------------------------------ checks
    def soft(self, status: str) -> str:
        """In a day book export only Debit = Credit (and every line read) can block; the rest is advisory."""
        return "WARN" if self.mode == "daybook" and status == "FAIL" else status

    def _check_daybooks(self, daybooks):
        # 1. Debit = Credit - the essential check, blocks in both modes
        lines, unequal = [], False
        for f in daybooks:
            eq = abs(f.dr_total - f.cr_total) <= TOL
            unequal |= not eq
            lines.append(f"{f.name}: Dr {money(f.dr_total)} {'=' if eq else '≠'} Cr {money(f.cr_total)}"
                         + ("" if eq else f"   (difference {money(f.dr_total - f.cr_total)})"))
        tot_dr, tot_cr = sum(f.dr_total for f in daybooks), sum(f.cr_total for f in daybooks)
        lines.append(f"All day books: Dr {money(tot_dr)} {'=' if abs(tot_dr - tot_cr) <= TOL else '≠'} "
                     f"Cr {money(tot_cr)}")
        self.add("Debit = Credit", "FAIL" if unequal or abs(tot_dr - tot_cr) > TOL else "PASS", "\n".join(lines))

        # 2. every line read - otherwise the output would silently miss rows
        rej = [f for f in daybooks if f.rejects]
        self.add("Every line read", "FAIL" if rej else "PASS",
                 "\n".join(f"{f.name}: {f.rejects:,} lines could not be read, e.g.:\n    " +
                           "\n    ".join(s.replace("\n", " ⏎ ")[:200] for s in f.reject_samples[:3]) for f in rej)
                 if rej else "\n".join(f"{f.name}: {f.rows:,} lines, {fmt_d(f.min_date)} to {fmt_d(f.max_date)}"
                                       + (f" ({f.zero_lines} zero-amount lines)" if f.zero_lines else "")
                                       for f in daybooks))

        # 3. tie to Tally's CONTROL line (blocks for a trial balance, advisory for a day book export)
        bad, ok = [], []
        for f in daybooks:
            msgs = []
            if f.footer_count is not None and f.rows != f.footer_count:
                msgs.append(f"read {f.rows:,} lines but Tally says {f.footer_count:,}")
            if f.footer_dr is not None and abs(f.dr_total - f.footer_dr) > TOL:
                msgs.append(f"Dr total {money(f.dr_total)} vs Tally {money(f.footer_dr)}")
            if f.footer_cr is not None and abs(f.cr_total - f.footer_cr) > TOL:
                msgs.append(f"Cr total {money(f.cr_total)} vs Tally {money(f.footer_cr)}")
            line = f"{f.name}: {f.rows:,} lines = Tally's count; Dr/Cr = Tally's totals" if not msgs \
                else f.name + "\n  → " + "\n  → ".join(msgs)
            (bad if msgs else ok).append(line)
        self.add("Day books match Tally's control totals", self.soft("FAIL") if bad else "PASS",
                 "\n".join(bad + ok))
        twice = [f for f in daybooks if f.rows and f.repeat_lines * 4 >= f.rows]
        if twice:   # Tally's own CONTROL count is doubled too, so the control check above cannot see this
            self.add("Each line exported once", "FAIL", "\n".join(
                f"{f.name}: {f.repeat_lines:,} of {f.rows:,} lines repeat an earlier line of the same voucher "
                f"(same ledger and amount). The TDL walked the vouchers twice (Layout '{f.layout}'): re-export with "
                f"DDCO_Tally_Exports_Fast_v16.tdl (or DDCO_Tally_Exports_Final_v15.tdl)." for f in twice))
        bk = [f for f in daybooks if f.has_booking]
        if bk:      # only when a "Day Book CSV + Booking details" file is present; plain day books add no line
            plain = [f for f in daybooks if not f.has_booking]
            bad_d = sum(f.bad_booking_dates for f in bk)
            empty = [f for f in bk if f.rows and not f.booking_lines]
            self.add("Booking details", "WARN" if bad_d or empty else "INFO",
                     "\n".join(f"{f.name}: {f.booking_lines:,} of {f.rows:,} lines carry a Booking ID"
                               + (f"; {f.bad_booking_dates:,} UDF dates could not be read as a date and are blank"
                                  if f.bad_booking_dates else "") for f in bk)
                     + ("\nNo booking details (plain day book export, columns left blank): "
                        + ", ".join(f.name for f in plain) if plain else "")
                     + ("\nNo line carries a Booking ID in " + ", ".join(f.name for f in empty)
                        + ". If the vouchers do have one in Tally, the booking fields were not declared when exporting: "
                          "load ONE DDCO TDL alone - DDCO_Tally_Exports_Fast_v16.tdl or DDCO_Tally_Exports_Final_v15.tdl - "
                          "(F1 > TDL & Add-On > F4), restart Tally and export again."
                        if empty else "")
                     + "\nColumns: booking_id, lead_pax, pan, started_by, udf_text_27519, udf_date_27550, "
                       "udf_date_27574, udf_date_27551 (Layout 'v14 booking2' only) "
                       "(voucher level, repeated on every line).")
        early = [f for f in daybooks if f.min_date and f.from_date and f.min_date < f.from_date]
        if early:
            self.add("Entries inside each file's period", "WARN",
                     "\n".join(f"{f.name}: entries from {fmt_d(f.min_date)}, before its 'From' date "
                               f"{fmt_d(f.from_date)}" for f in early))

    def _check_ledgers(self, ledgers):
        bad, ok = [], []
        for f in ledgers:
            if (f.footer_count is not None and f.rows != f.footer_count) or f.rejects:
                bad.append(f"{f.name}: read {f.rows:,} ledgers, Tally says {f.footer_count:,}, "
                           f"{f.rejects} unreadable")
            else:
                ok.append(f"{f.name}: {f.rows:,} ledgers, balances as at {fmt_d(f.from_date)}")
        self.add("Ledger lists match Tally's control count", "FAIL" if bad else "PASS", "\n".join(bad + ok))

    def _check_overlap(self, daybooks):
        msgs, gaps = [], []
        for a, b in zip(daybooks, daybooks[1:]):
            if a.max_date and b.min_date and b.min_date <= a.max_date:
                msgs.append(f"{a.name} runs to {fmt_d(a.max_date)} but {b.name} starts {fmt_d(b.min_date)}")
        # a gap = days that no file's period covers. A file that prints its To date (v13 TDL onwards) covers up to
        # that date even if its last entry is earlier; older files are taken to end at their last entry. Day books
        # with no entries (set aside above) cover their period too.
        spans = sorted(((f.from_date, f.to_date or f.max_date, f.name) for f in
                        list(daybooks) + list(getattr(self, "empty_daybooks", [])) if f.from_date), key=lambda t: t[0])
        for (_, a_end, a_name), (b_from, _, b_name) in zip(spans, spans[1:]):
            if a_end and (b_from - a_end).days > 1:
                gaps.append(f"No entries between {fmt_d(a_end)} ({a_name}) and {fmt_d(b_from)} "
                            f"({b_name}). Check that no day book is missing.")
        dups = self.con.execute("""SELECT COUNT(*) FROM (SELECT voucher_guid FROM d GROUP BY 1
                                   HAVING COUNT(DISTINCT source_file) > 1)""").fetchone()[0]
        if dups:
            msgs.append(f"{dups:,} vouchers appear in more than one day book file.")
        if msgs:
            self.add("Day book periods do not overlap", self.soft("FAIL"), "\n".join(msgs))
        else:
            self.add("Day book periods do not overlap", "PASS",
                     f"{len(daybooks)} day book(s), no voucher appears twice.")
        if gaps:
            self.add("No gap between day books", "WARN", "\n".join(gaps))

    def _map_ledgers(self) -> pd.DataFrame:
        aliases = {k.strip().lower(): v for k, v in (self.cfg.get("ledger_aliases") or {}).items()}
        master = self.con.execute("""
            SELECT ledger, ANY_VALUE(parent_group ORDER BY period_from) parent_group,
                   ANY_VALUE(primary_group ORDER BY period_from) primary_group
            FROM l GROUP BY ledger""").df()
        exact = {n.strip().lower(): n for n in master.ledger}
        by_norm: dict[str, list[str]] = {}
        for n in master.ledger:
            by_norm.setdefault(norm_key(n), []).append(n)
        self.master = master
        db_ledgers = [r[0] for r in self.con.execute("SELECT DISTINCT ledger FROM d").fetchall()]
        rows, missing, ambiguous = [], [], []
        for name in db_ledgers:
            k = name.strip().lower()
            if k in exact:
                rows.append((name, exact[k], "exact"))
            elif k in aliases and aliases[k].strip().lower() in exact:
                rows.append((name, exact[aliases[k].strip().lower()], "alias (subsidiaries.yaml)"))
            elif len(by_norm.get(norm_key(name), [])) == 1:
                rows.append((name, by_norm[norm_key(name)][0], "same name ignoring spaces/punctuation/case"))
            elif len(by_norm.get(norm_key(name), [])) > 1:
                ambiguous.append(f"'{name}' could be any of: " + ", ".join(by_norm[norm_key(name)]))
            else:
                missing.append(name)
        mapping = pd.DataFrame(rows, columns=["daybook_ledger", "master_ledger", "how"])
        if missing or ambiguous:
            lines = [f"'{m}' is used in the day book but is not in any ledger list." for m in missing] + ambiguous
            self.add("Every day book ledger found in the ledger list", "FAIL",
                     "\n".join(lines[:40]) + ("\n…" if len(lines) > 40 else "") +
                     "\nFix: export the ledger list again, or add the name under ledger_aliases in subsidiaries.yaml.")
        else:
            renamed = (mapping.how != "exact").sum()
            self.add("Every day book ledger found in the ledger list", "PASS",
                     f"{len(mapping):,} ledgers used; {renamed} matched by a slightly different name "
                     f"(see 'Ledger Name Matches' sheet).")
        self.mapping = mapping
        return mapping

    # ------------------------------------------------------------------ trial balance
    def _build_tb(self, mapping: pd.DataFrame) -> dict:
        con = self.con
        con.register("map_df", mapping)
        con.register("master_df", self.master)
        of = self.opening_file
        con.execute(f"""CREATE TABLE opening AS SELECT ledger, SUM(COALESCE(opening,0)) opening FROM l
                        WHERE source_file = '{of.name.replace("'", "''")}' GROUP BY 1""")
        tb = con.execute("""
            WITH mv AS (
              SELECT m.master_ledger ledger,
                     -SUM(CASE WHEN amount < 0 THEN amount ELSE 0 END) debit,
                      SUM(CASE WHEN amount > 0 THEN amount ELSE 0 END) credit,
                      COUNT(*) lines
              FROM d JOIN map_df m ON m.daybook_ledger = d.ledger GROUP BY 1)
            SELECT md.ledger, COALESCE(md.parent_group,'') parent_group,
                   COALESCE(md.primary_group, 'Profit & Loss A/c') primary_group,
                   COALESCE(o.opening,0) opening, COALESCE(mv.debit,0) debit, COALESCE(mv.credit,0) credit,
                   COALESCE(mv.lines,0) lines
            FROM master_df md LEFT JOIN opening o USING (ledger) LEFT JOIN mv USING (ledger)""").df()
        tb = tb[(tb.opening.abs() > 0.004) | (tb.debit > 0.004) | (tb.credit > 0.004)].copy()

        open_diff = round(tb.opening.sum(), 2)
        if abs(open_diff) > TOL and of.from_guessed:
            # the file carries no date, and its balances do not net to zero: it is not a clean set of
            # balances at the day books' start date - a trial balance built on it would be wrong
            self.add("Opening balances agree (Dr = Cr)", "FAIL",
                     f"{of.name} has no date in it, and its balances do not add up to zero (difference "
                     f"{money(abs(open_diff))}). So it is not a clean list of balances as at {fmt_d(of.from_date)}.\n"
                     f"Fix: in Tally, Alt+F2 From {fmt_d(of.from_date)}, export the ledger list with the v14 TDL "
                     f"and drop that file instead.")
        elif abs(open_diff) > TOL:
            tb = pd.concat([tb, pd.DataFrame([{
                "ledger": "Difference in opening balances", "parent_group": "", "primary_group": "Difference in opening balances",
                "opening": -open_diff, "debit": 0.0, "credit": 0.0, "lines": 0}])], ignore_index=True)
            # first month of the company's financial year: subsidiaries.yaml fy_start_month (default April)
            try:
                fy_m = int((getattr(self, "cfg", None) or {}).get("fy_start_month") or 4)
            except (TypeError, ValueError):
                fy_m = 4
            mid_year = not (of.from_date.month == fy_m and of.from_date.day == 1)
            self.add("Opening balances agree (Dr = Cr)", "WARN",
                     f"Opening balances in {of.name} differ by {money(abs(open_diff))} "
                     f"({'Cr' if open_diff > 0 else 'Dr'} side larger). Shown as 'Difference in opening balances', "
                     f"as Tally does." +
                     (f"\nThe list starts mid-year ({fmt_d(of.from_date)}), so this is most likely Tally's unadjusted "
                      f"forex gain/loss on foreign-currency parties at that date (Tally keeps it outside the ledgers). "
                      f"See the 'Closing balances agree with Tally' check." if mid_year else ""))
        else:
            self.add("Opening balances agree (Dr = Cr)", "PASS",
                     f"From {of.name}, balances as at {fmt_d(of.from_date)}.")

        tb["closing"] = tb.opening - tb.debit + tb.credit
        for side in ("opening", "closing"):
            tb[f"{side}_dr"] = (-tb[side]).clip(lower=0).round(2)
            tb[f"{side}_cr"] = tb[side].clip(lower=0).round(2)
        tb["debit"], tb["credit"] = tb.debit.round(2), tb.credit.round(2)
        tb["nature"] = tb.primary_group.map(
            lambda g: "P&L" if g in PL_GROUPS else ("Difference" if g.startswith("Difference") else "Balance Sheet"))
        cols = ["nature", "primary_group", "parent_group", "ledger", "opening_dr", "opening_cr",
                "debit", "credit", "closing_dr", "closing_cr", "lines"]
        tb = tb.sort_values(["nature", "primary_group", "parent_group", "ledger"])[cols].reset_index(drop=True)

        # every ledger: Opening + Debit - Credit = Closing, on the rounded figures shown in Excel
        lhs = (tb.opening_dr - tb.opening_cr + tb.debit - tb.credit).round(2)
        rhs = (tb.closing_dr - tb.closing_cr).round(2)
        brk = tb[(lhs - rhs).abs() > TOL]
        self.add("Each ledger: Opening + Debit − Credit = Closing",
                 "FAIL" if len(brk) else "PASS",
                 (f"{len(brk)} ledgers do not add up, e.g. " + ", ".join(brk.ledger.head(10))) if len(brk) else
                 f"Checked on all {len(tb):,} ledgers. The 'Check' column in the Trial Balance sheet recalculates "
                 f"this in Excel and should show 0 on every row.")

        t = tb[cols[4:10]].sum()
        ctrl_dr = sum(f.footer_dr or 0 for f in self.daybooks)
        rows = [("Opening", t.opening_dr, t.opening_cr), ("Period movement", t.debit, t.credit),
                ("Closing", t.closing_dr, t.closing_cr)]
        bad = [f"{n}: Dr {money(a)} vs Cr {money(b)}" for n, a, b in rows if abs(a - b) > TOL]
        if abs(t.debit - ctrl_dr) > TOL:
            bad.append(f"Period Dr {money(t.debit)} vs Tally control totals {money(ctrl_dr)}")
        self.add("Trial balance agrees (Dr = Cr)", "FAIL" if bad else "PASS",
                 "\n".join(bad) if bad else "\n".join(f"{n}: Dr {money(a)} = Cr {money(b)}" for n, a, b in rows) +
                 f"\nPeriod Dr = Tally control totals {money(ctrl_dr)}")

        # vouchers that do not balance on their own
        unbal = self.con.execute("""SELECT voucher_date, voucher_type, voucher_no, party, source_file,
                ROUND(SUM(amount),2) difference, COUNT(*) lines FROM d
                GROUP BY voucher_guid, voucher_date, voucher_type, voucher_no, party, source_file
                HAVING ABS(SUM(amount)) > 0.01 ORDER BY ABS(SUM(amount)) DESC""").df()
        if len(unbal):
            self.add("Each voucher balances", "WARN",
                     f"{len(unbal):,} vouchers have Dr ≠ Cr on their own (largest {money(unbal.difference.abs().max())}). "
                     "Totals still agree overall. See 'Unbalanced Vouchers' sheet.")
        else:
            self.add("Each voucher balances", "PASS", "Every voucher has Dr = Cr.")

        # roll-forward against later ledger exports
        rf_frames = []
        for lf in self.ledgers:
            if lf is self.opening_file or lf.from_date <= of.from_date:
                continue
            rf = self.con.execute(f"""
                WITH mv AS (SELECT m.master_ledger ledger, SUM(amount) net FROM d JOIN map_df m
                            ON m.daybook_ledger = d.ledger WHERE voucher_date < DATE '{lf.from_date}' GROUP BY 1),
                     later AS (SELECT ledger, SUM(COALESCE(opening,0)) opening FROM l
                               WHERE source_file = '{lf.name.replace("'", "''")}' GROUP BY 1)
                SELECT '{fmt_d(lf.from_date)}' AS as_at, md.ledger, md.primary_group,
                       ROUND(COALESCE(o.opening,0),2) opening_start, ROUND(COALESCE(mv.net,0),2) movement,
                       ROUND(COALESCE(o.opening,0)+COALESCE(mv.net,0),2) calculated,
                       ROUND(COALESCE(later.opening,0),2) per_tally_export,
                       ROUND(COALESCE(o.opening,0)+COALESCE(mv.net,0)-COALESCE(later.opening,0),2) difference
                FROM master_df md LEFT JOIN opening o USING (ledger) LEFT JOIN mv USING (ledger)
                LEFT JOIN later USING (ledger)
                WHERE md.primary_group IS NOT NULL AND md.primary_group NOT IN ({", ".join(f"'{g}'" for g in PL_GROUPS)})
                  AND ABS(COALESCE(o.opening,0)+COALESCE(mv.net,0)-COALESCE(later.opening,0)) > 0.05
                ORDER BY ABS(difference) DESC""").df()
            rf_frames.append(rf)
            if len(rf):
                self.add(f"Balances roll forward to {lf.name}", "WARN",
                         f"{len(rf)} balance-sheet ledgers differ from Tally's {fmt_d(lf.from_date)} balances "
                         f"(net {money(rf.difference.sum())}). Usually forex revaluation or entries changed after "
                         f"export. The trial balance itself is not affected. See 'Roll-forward Check' sheet.")
            else:
                self.add(f"Balances roll forward to {lf.name}", "PASS",
                         f"Opening + movement = Tally's balance as at {fmt_d(lf.from_date)} for every balance-sheet ledger.")
        rf_all = pd.concat(rf_frames, ignore_index=True) if rf_frames else pd.DataFrame()

        self.res.period_from = of.from_date
        self.res.period_to = max((f.to_date or f.max_date) for f in self.daybooks if (f.to_date or f.max_date))
        tc_all = self._check_tally_closing()

        grp = tb.groupby(["nature", "primary_group"], as_index=False)[cols[4:10]].sum().round(2)
        return {"tb": tb, "groups": grp, "rollforward": rf_all, "unbalanced": unbal, "tally_closing": tc_all}

    def _check_tally_closing(self) -> pd.DataFrame:
        """v13 ledger lists carry Tally's own Opening / Debits / Credits / Closing for From..To.
        For each such file, every ledger must satisfy: day book movement = Tally's, and
        opening + day book Dr - Cr = Tally's closing."""
        start = self.daybooks[0].from_date
        end = self.res.period_to
        last_from = self.daybooks[-1].from_date
        # a v13 ledger list is comparable if its period lies inside the day books' span
        usable = [lf for lf in self.ledgers if lf.to_date and start <= lf.from_date and lf.to_date >= last_from]
        if usable:
            self.res.period_to = end = max(end, max(lf.to_date for lf in usable))
        if not usable:
            self.add("Closing balances agree with Tally", "INFO",
                     "Not checked: the ledger lists have no 'To' date (exported with TDL v12). Export the ledger "
                     f"list with the v14 TDL, From {fmt_d(start)} To {fmt_d(end)}, and drop it in to compare every "
                     "ledger's closing with Tally's own Trial Balance.")
            return pd.DataFrame()
        frames = []
        for lf in usable:
            name = lf.name.replace("'", "''")
            df = self.con.execute(f"""
                WITH mv AS (SELECT m.master_ledger ledger,
                                   -SUM(CASE WHEN amount < 0 THEN amount ELSE 0 END) dr,
                                    SUM(CASE WHEN amount > 0 THEN amount ELSE 0 END) cr
                            FROM d JOIN map_df m ON m.daybook_ledger = d.ledger
                            WHERE voucher_date BETWEEN DATE '{lf.from_date}' AND DATE '{lf.to_date}' GROUP BY 1),
                     t AS (SELECT ledger, ANY_VALUE(primary_group) grp, SUM(COALESCE(tally_col8, opening, 0)) t_open,
                                  SUM(ABS(COALESCE(tally_col9, 0))) t_dr, SUM(ABS(COALESCE(tally_col10, 0))) t_cr,
                                  SUM(COALESCE(tally_col11, tally_col7, 0)) t_close,
                                  SUM(COALESCE(tally_col8, opening, 0) + COALESCE(tally_col9, 0) + COALESCE(tally_col10, 0)
                                      - COALESCE(tally_col11, tally_col7, 0)) own_gap
                           FROM l WHERE source_file = '{name}' GROUP BY 1)
                SELECT '{fmt_d(lf.from_date)} to {fmt_d(lf.to_date)}' AS period, t.ledger, t.grp AS primary_group,
                       ROUND(t.own_gap, 2) AS tally_row_gap,
                       ROUND(t.t_open,2) tally_opening,
                       ROUND(COALESCE(mv.dr,0),2) daybook_debit, ROUND(t.t_dr,2) tally_debit,
                       ROUND(COALESCE(mv.cr,0),2) daybook_credit, ROUND(t.t_cr,2) tally_credit,
                       ROUND(t.t_open - COALESCE(mv.dr,0) + COALESCE(mv.cr,0),2) calculated_closing,
                       ROUND(t.t_close,2) tally_closing,
                       ROUND(t.t_open - COALESCE(mv.dr,0) + COALESCE(mv.cr,0) - t.t_close,2) difference
                FROM t LEFT JOIN mv USING (ledger)
                WHERE ABS(t.t_open - COALESCE(mv.dr,0) + COALESCE(mv.cr,0) - t.t_close) > {TOL}
                   OR ABS(COALESCE(mv.dr,0) - t.t_dr) > {TOL} OR ABS(COALESCE(mv.cr,0) - t.t_cr) > {TOL}
                ORDER BY ABS(difference) DESC""").df()
            frames.append(df.drop(columns=["tally_row_gap"]))
            # Is the gap Tally's own unadjusted forex gain/loss (not a voucher, not a ledger)?
            # Evidence required: (1) Tally's ledger-list Debits and Credits do not balance each other - vouchers always
            # balance, so the extra amounts are not vouchers; (2) every differing ledger is a party (Sundry Debtors /
            # Creditors); (3) each of those ledger rows adds up on its own; (4) the day book ties to Tally's footer
            # (already a blocking check). Otherwise it stays a "look into it" warning.
            tdr, tcr = self.con.execute(f"""SELECT SUM(COALESCE(tally_col9,0)), SUM(COALESCE(tally_col10,0))
                                            FROM l WHERE source_file = '{name}'""").fetchone()
            ledger_list_gap = round((tdr or 0) + (tcr or 0), 2)       # Dr negative, Cr positive
            parties_only = len(df) and df.primary_group.isin(["Sundry Debtors", "Sundry Creditors"]).all()
            rows_ok = len(df) and (df.tally_row_gap.abs() <= TOL).all()
            if len(df) and parties_only and rows_ok and abs(ledger_list_gap) > TOL \
                    and abs(ledger_list_gap + df.difference.sum()) <= 1:
                self.add(f"Closing balances agree with Tally ({lf.name})", "INFO",
                         f"{len(df)} party ledgers differ from Tally's closing by a net {money(-df.difference.sum())}. "
                         f"This is Tally's own unadjusted forex gain/loss, not missing day book entries:\n"
                         f"  • Tally's ledger list does not balance by itself: its period Debits and Credits differ by "
                         f"{money(abs(ledger_list_gap))}. Vouchers always balance, so these amounts are not vouchers.\n"
                         f"  • Only Sundry Debtors / Creditors are affected (foreign-currency parties); every bank, "
                         f"sales, purchase and expense ledger agrees.\n"
                         f"  • The day book ties to Tally's own control totals.\n"
                         f"Tally shows this as a separate 'Unadjusted Forex Gain/Loss' line in its Trial Balance. It "
                         f"becomes a voucher only when a Forex Gain/Loss Adjustment is passed. To confirm: in Tally, "
                         f"Trial Balance for {fmt_d(lf.from_date)} to {fmt_d(lf.to_date)} with unadjusted forex shown "
                         f"(F12) should show {money(abs(ledger_list_gap))} for the period. "
                         f"Ledger detail: 'Tally Closing Check' sheet.")
            elif len(df):
                self.add(f"Closing balances agree with Tally ({lf.name})", "WARN",
                         f"{len(df)} ledgers: Opening + day book Debit − Credit ≠ Tally's closing for "
                         f"{fmt_d(lf.from_date)} to {fmt_d(lf.to_date)}, or the period Debit/Credit differ "
                         f"(net {money(df.difference.sum())}). The day book may be missing entries for these "
                         "ledgers. See 'Tally Closing Check' sheet.")
            else:
                self.add(f"Closing balances agree with Tally ({lf.name})", "PASS",
                         f"Every ledger: Opening + day book Debit − Credit = Tally's closing as at "
                         f"{fmt_d(lf.to_date)}, and period Debit/Credit equal Tally's.")
        return pd.concat(frames, ignore_index=True)

    # ------------------------------------------------------------------ day book export
    def _write_daybook_export(self, db_path: Path):
        P = self.progress
        con = self.con
        if self.failed:
            self._write_outputs(None)
            return
        P(0.82, "Summarising…")
        unbal = con.execute("""SELECT COUNT(*) FROM (SELECT voucher_guid FROM d GROUP BY 1
                               HAVING ABS(SUM(amount)) > 0.01)""").fetchone()[0]
        self.add("Each voucher balances", "WARN" if unbal else "PASS",
                 f"{unbal:,} vouchers have Dr ≠ Cr on their own." if unbal else "Every voucher has Dr = Cr.")
        summary = {
            "monthly": con.execute("""
                SELECT strftime(voucher_date, '%Y-%m') AS month, voucher_type,
                       COUNT(DISTINCT voucher_guid) vouchers, COUNT(*) lines,
                       ROUND(-SUM(CASE WHEN amount < 0 THEN amount ELSE 0 END),2) debit,
                       ROUND(SUM(CASE WHEN amount > 0 THEN amount ELSE 0 END),2) credit
                FROM d GROUP BY 1,2 ORDER BY 1,2""").df(),
            "ledgers": con.execute("""
                SELECT ledger, COUNT(*) lines, COUNT(DISTINCT voucher_guid) vouchers,
                       MIN(voucher_date) first_entry, MAX(voucher_date) last_entry,
                       ROUND(-SUM(CASE WHEN amount < 0 THEN amount ELSE 0 END),2) debit,
                       ROUND(SUM(CASE WHEN amount > 0 THEN amount ELSE 0 END),2) credit,
                       ROUND(SUM(amount),2) net_cr_positive
                FROM d GROUP BY 1 ORDER BY SUM(ABS(amount)) DESC""").df(),
            "types": con.execute("""
                SELECT voucher_type, COUNT(DISTINCT voucher_guid) vouchers, COUNT(*) lines,
                       ROUND(-SUM(CASE WHEN amount < 0 THEN amount ELSE 0 END),2) debit
                FROM d GROUP BY 1 ORDER BY debit DESC""").df(),
        }
        has_booking = any(f.has_booking for f in self.daybooks)
        if has_booking:
            summary["bookings"] = con.execute("""
                SELECT booking_id, MAX(lead_pax) lead_pax, MAX(pan) pan, MAX(started_by) started_by,
                       MAX(udf_text_27519) udf_text_27519, MAX(udf_date_27550) udf_date_27550,
                       MAX(udf_date_27574) udf_date_27574, MAX(udf_date_27551) udf_date_27551,
                       COUNT(DISTINCT voucher_guid) vouchers, COUNT(*) lines,
                       MIN(voucher_date) first_entry, MAX(voucher_date) last_entry,
                       ROUND(-SUM(CASE WHEN amount < 0 THEN amount ELSE 0 END),2) debit
                FROM d WHERE booking_id IS NOT NULL GROUP BY 1 ORDER BY 1 LIMIT 1000000""").df()
        rows = con.execute("SELECT COUNT(*) FROM d").fetchone()[0]
        con.close()
        del self.con
        out = self._final_dir(True)
        shutil.move(str(self.work), str(out))
        db_path = out / "parquet" / "daybook.parquet"
        if self.csv_export:
            import pyarrow.csv as pacsv
            csv_path = out / f"{self._safe(self.res.company)} Day Book {fmt_d(self.res.period_from)} to " \
                             f"{fmt_d(self.res.period_to)}.csv"
            pf = pq.ParquetFile(db_path)
            done = 0
            # the booking columns appear in the CSV only when a "+ Booking details" day book was dropped,
            # so the CSV of plain day books keeps the columns it always had
            names = [n for n in pf.schema_arrow.names if has_booking or n not in BOOKING_COLS]
            with open(csv_path, "wb") as fh:
                fh.write("﻿".encode("utf-8"))          # BOM so Excel reads UTF-8 correctly
                with pacsv.CSVWriter(fh, pa.schema([pf.schema_arrow.field(n) for n in names])) as w:
                    for batch in pf.iter_batches(batch_size=100_000, columns=names):
                        w.write_batch(batch)
                        done += batch.num_rows
                        P(0.86 + 0.10 * done / max(rows, 1), f"Writing CSV ({done:,} of {rows:,} lines)")
        self.res.out_dir = out
        title = f"{self.res.company} Day Book {fmt_d(self.res.period_from)} to {fmt_d(self.res.period_to)}"
        self.res.excel = out / (self._safe(title) + " - Summary.xlsx")
        write_excel(self.res.excel, title, self, None, daybook_summary=summary)
        self.res.summary = f"{rows:,} lines exported" + (" (Parquet + CSV)" if self.csv_export else " (Parquet)")

    @staticmethod
    def _safe(s: str) -> str:
        return re.sub(r'[\\/:*?"<>|]', "-", s)

    # ------------------------------------------------------------------ output
    def _work_dir(self) -> Path:
        root = writable_root(self.out_root or self.paths[0].parent)
        p = root / f".tb_work_{int(time.time())}"
        p.mkdir(parents=True, exist_ok=True)
        return p

    def _final_dir(self, ok: bool) -> Path:
        root = writable_root(self.out_root or self.paths[0].parent)
        stamp = datetime.now().strftime("%Y-%m-%d %H%M")
        kind = "Day Book Export" if self.mode == "daybook" else "TB Output"
        name = (f"{kind} - {self.res.company} - {fmt_d(self.res.period_from)} to {fmt_d(self.res.period_to)}"
                if ok else f"{kind} - CHECKS FAILED - {stamp}")
        name = re.sub(r'[\\/:*?"<>|]', "-", name)
        p = root / name
        if p.exists():
            p = root / f"{name} ({stamp})"
        return p

    def _write_outputs(self, tb: dict | None):
        ok = tb is not None and not self.failed
        if hasattr(self, "con"):
            self.con.close()
            del self.con
        out = self._final_dir(ok)
        work = getattr(self, "work", None)
        if ok and work:
            shutil.move(str(work), str(out))
            tb["tb"].to_parquet(out / "parquet" / "trial_balance.parquet", compression="zstd")
        else:
            out.mkdir(parents=True, exist_ok=True)
            if work:
                shutil.rmtree(work, ignore_errors=True)
        self.res.out_dir = out
        title = (f"{self.res.company} Trial Balance {fmt_d(self.res.period_from)} to {fmt_d(self.res.period_to)}"
                 if ok else f"{self.res.company or 'Tally'} - CHECKS FAILED")
        xl = out / (re.sub(r'[\\/:*?"<>|]', "-", title) + ".xlsx")
        write_excel(xl, title, self, tb if ok else None)
        self.res.excel = xl
        if ok:
            t = tb["tb"]
            self.res.summary = (f"{len(t):,} ledgers. Closing Dr {money(t.closing_dr.sum())} = "
                                f"Cr {money(t.closing_cr.sum())}")


# ----------------------------------------------------------------------------- Excel
def write_excel(path: Path, title: str, run: Runner, tb: dict | None, daybook_summary: dict | None = None):
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE as ILLEGAL
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    HDR = PatternFill("solid", fgColor="1F3864")
    TOT = PatternFill("solid", fgColor="D9E1F2")
    FILL = {"PASS": PatternFill("solid", fgColor="C6EFCE"), "WARN": PatternFill("solid", fgColor="FFEB9C"),
            "FAIL": PatternFill("solid", fgColor="FFC7CE"), "INFO": PatternFill("solid", fgColor="DDEBF7")}
    NUM = '#,##0.00;(#,##0.00);"-"'
    thin = Side(style="thin", color="8EA9DB")
    cur = f" ({run.res.currency})" if run.res.currency else ""

    def sheet(xw, df, name, heading, money_from=None, total=False, wrap_cols=()):
        df = df.copy()
        for c in df.columns:
            if not pd.api.types.is_numeric_dtype(df[c]):
                df[c] = df[c].map(lambda v: ILLEGAL.sub("", v) if isinstance(v, str) else v)
        df.to_excel(xw, sheet_name=name, index=False, startrow=2)
        ws = xw.sheets[name]
        ws["A1"] = heading
        ws["A1"].font = Font(bold=True, size=13)
        for c in ws[3]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = HDR
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        n = len(df)
        if total and n:
            r = n + 4
            ws.cell(r, 1, "TOTAL").font = Font(bold=True)
            for j in range(money_from, df.shape[1] + 1):
                L = get_column_letter(j)
                ws.cell(r, j, f"=SUBTOTAL(9,{L}4:{L}{n + 3})").font = Font(bold=True)
            for c in ws[r]:
                c.fill = TOT
                c.border = Border(top=thin, bottom=thin)
        if money_from:
            for row in ws.iter_rows(min_row=4, max_row=n + 4, min_col=money_from, max_col=df.shape[1]):
                for c in row:
                    c.number_format = NUM
        for j, col in enumerate(df.columns, 1):
            if col in wrap_cols:
                ws.column_dimensions[get_column_letter(j)].width = 100
                for row in ws.iter_rows(min_row=4, max_row=n + 3, min_col=j, max_col=j):
                    for c in row:
                        c.alignment = Alignment(wrap_text=True, vertical="top")
                continue
            sample = [len(str(v)) for v in df.iloc[:300, j - 1]] if n else []
            ws.column_dimensions[get_column_letter(j)].width = min(max([len(str(col))] + sample) + 2, 50)
        ws.freeze_panes = "A4"
        if n:
            ws.auto_filter.ref = f"A3:{get_column_letter(df.shape[1])}{n + 3}"
        return ws

    pretty = {"nature": "Nature", "primary_group": "Primary Group", "parent_group": "Parent Group",
              "ledger": "Ledger", "opening_dr": "Opening Dr", "opening_cr": "Opening Cr", "debit": "Debit",
              "credit": "Credit", "closing_dr": "Closing Dr", "closing_cr": "Closing Cr", "lines": "Day Book Lines"}
    checks = pd.DataFrame([(c.status, c.title, c.detail) for c in run.res.checks],
                          columns=["Result", "Check", "Details"])
    files = pd.DataFrame([{
        "File": f.name, "Type": f.label, "From": fmt_d(f.from_date),
        "Lines / ledgers read": f.rows, "Tally control count": f.footer_count,
        "Tally Dr total": f.footer_dr, "Tally Cr total": f.footer_cr,
        "Size MB": round(f.size / 1e6, 1), "SHA-256 fingerprint": f.sha256 or "(not read)",
        "Full path": str(f.path)} for f in getattr(run, "files", [])])
    info = pd.DataFrame({"Item": ["Company", "Currency", "Period", "Result", "Built", "App version",
                                  "Opening balances from", "Basis"],
                         "Value": [run.res.company, run.res.currency,
                                   f"{fmt_d(run.res.period_from)} to {fmt_d(run.res.period_to)}",
                                   "Day book export - checks passed" if daybook_summary is not None else
                                   "CHECKS FAILED - nothing produced" if tb is None else "Checks passed",
                                   datetime.now().strftime("%d-%b-%Y %H:%M"), APP_VERSION,
                                   getattr(getattr(run, "opening_file", None), "name", ""),
                                   "Opening (ledger export) − Debit + Credit (day book). Amounts in company base "
                                   "currency as exported by Tally. Tally sign: negative = Dr."]})

    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        ws = sheet(xw, checks, "Control Checks", f"{title} - control checks", wrap_cols=("Details",))
        for r in range(4, len(checks) + 4):
            c = ws.cell(r, 1)
            c.fill = FILL.get(c.value, FILL["INFO"])
            c.font = Font(bold=True)
            c.alignment = Alignment(horizontal="center", vertical="top")
            ws.cell(r, 2).alignment = Alignment(vertical="top", wrap_text=True)
        ws.column_dimensions["B"].width = 42
        if tb is not None:
            sheet(xw, tb["groups"].rename(columns=pretty), "Group Summary", f"{title}{cur} - by group",
                  money_from=3, total=True)
            ws = sheet(xw, tb["tb"].rename(columns=pretty), "Trial Balance", f"{title}{cur}", money_from=5, total=True)
            n = len(tb["tb"])
            ws.cell(n + 4, 11).value = None
            for row in ws.iter_rows(min_row=4, max_row=n + 3, min_col=11, max_col=11):
                for c in row:
                    c.number_format = "#,##0"
            # live Excel proof: (Opening Dr - Opening Cr + Debit - Credit) - (Closing Dr - Closing Cr) = 0
            ws.cell(3, 12, "Check (should be 0)")
            ws.cell(3, 12).font = Font(bold=True, color="FFFFFF")
            ws.cell(3, 12).fill = HDR
            ws.cell(3, 12).alignment = Alignment(horizontal="center", wrap_text=True)
            ws.column_dimensions["L"].width = 14
            for r in range(4, n + 4):
                c = ws.cell(r, 12, f"=ROUND((E{r}-F{r}+G{r}-H{r})-(I{r}-J{r}),2)")
                c.number_format = NUM
            c = ws.cell(n + 4, 12, f"=SUMPRODUCT(ABS(L4:L{n + 3}))")
            c.number_format = NUM
            c.font = Font(bold=True)
            c.fill = TOT
            if len(tb["rollforward"]):
                sheet(xw, tb["rollforward"], "Roll-forward Check",
                      "Balance-sheet ledgers where opening + movement ≠ Tally's later ledger export",
                      money_from=4, total=True)
            if len(tb["tally_closing"]):
                sheet(xw, tb["tally_closing"], "Tally Closing Check",
                      "Ledgers where Opening + day book Debit − Credit ≠ Tally's closing (v13 ledger list)",
                      money_from=3, total=True)
            m = run.mapping[run.mapping.how != "exact"]
            if len(m):
                sheet(xw, m.rename(columns={"daybook_ledger": "Name in day book", "master_ledger": "Ledger in ledger list",
                                            "how": "Matched by"}),
                      "Ledger Name Matches", "Day book ledger names matched to a slightly different ledger name")
            if len(tb["unbalanced"]):
                sheet(xw, tb["unbalanced"].head(5000), "Unbalanced Vouchers",
                      "Vouchers whose own Dr ≠ Cr (first 5,000)", money_from=6)
        if daybook_summary is not None:
            sheet(xw, daybook_summary["monthly"], "By Month & Type",
                  f"{title}{cur} - by month and voucher type", money_from=5, total=True)
            sheet(xw, daybook_summary["types"], "By Voucher Type", f"{title}{cur} - by voucher type",
                  money_from=4, total=True)
            sheet(xw, daybook_summary["ledgers"], "By Ledger",
                  f"{title}{cur} - movement by ledger (net: Cr positive)", money_from=6, total=True)
            bookings = daybook_summary.get("bookings")
            if bookings is not None and len(bookings):
                sheet(xw, bookings, "By Booking",
                      f"{title}{cur} - by Booking ID (from the 'Day Book CSV + Booking details' export)"
                      + (" - first 1,000,000" if len(bookings) >= 1_000_000 else ""), money_from=13, total=True)
            notes = pd.DataFrame({"How to use the full data": [
                "parquet\\daybook.parquet - every line, for SQL (DuckDB: SELECT * FROM 'parquet/daybook.parquet').",
                "The .csv file - same data; open in Excel via Data > From Text/CSV (too many rows for one sheet), "
                "or load into Power BI.",
                "Columns: voucher_date, voucher_type, voucher_no, reference, party, narration, voucher_guid, ledger, "
                "dr_cr, debit, credit, amount (signed, negative = Dr), fc_currency, fc_amount, line_no, "
                "source_file, period_from.",
                "Booking columns (filled only from the 'DDCO Day Book CSV + Booking details' export): booking_id, "
                "lead_pax, pan, started_by, udf_text_27519, udf_date_27550, udf_date_27574, "
                "udf_date_27551 (Layout 'v14 booking2' only) - voucher level, "
                "repeated on every line. Example: SELECT * FROM 'parquet/daybook.parquet' WHERE booking_id = '...' "
                "or lead_pax ILIKE '%name%'.",
                "Ledger groups are not in the day book: drop the ledger list in the Trial Balance tab when you "
                "need groups and the tie-out."]})
            sheet(xw, notes, "Read Me", "Using the exported day book")
        sheet(xw, info, "Run Info", "Run information")
        if len(files):
            sheet(xw, files, "Files Used", "Input files and their fingerprints (SHA-256)")
