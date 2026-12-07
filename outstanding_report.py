"""Outstanding tab: Tally bill-wise exports -> outstanding statement with an internal-audit view.

Input   (drop the files or their folder; the DDCO TDL "Export All" / "Bills Outstanding CSV" exports)
        - Bill history (one file or one per month)                    required
        - Opening bills (bills brought in before the books start)     optional, needed for a full statement
        - Open bills (Tally's own pending bills at the To date)       optional, gives Tally's value per bill
        - Books balance: ledger.parquet of a TB Output folder, or the
          Ledgers export, for the same To date                         optional, adds the reconciliation to books
Output  "Outstanding - <scope> - <from> to <to>" folder next to the files: the outstanding statement workbook
        (Summary, Reconciliation, Party Ageing, Open Bills, Red Flags, Schedule III Ageing, ...) and the
        bill history workbook it was built from.

The work is done by bills_report/bills2xl.py and bills_report/billreport.py (run as their own processes, so the
statement is exactly what the command line gives).
"""
from __future__ import annotations

import csv
import io
import json
import os
import subprocess
import sys
import time
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import pandas as pd

from tally_engine import Check, RunResult, writable_root

APP_DIR = Path(__file__).parent
SCRIPTS = APP_DIR / "bills_report"

ROLE_LABEL = {"history": "Bill history", "history_xlsx": "Bill history (workbook)", "opening": "Opening bills",
              "open": "Open bills (Tally)", "ledger_parquet": "Books balance (ledger.parquet)",
              "ledgers_txt": "Books balance (Ledgers export)"}


@dataclass
class OSFile:
    path: Path
    role: str | None = None
    rows: int = 0
    scope: str = ""
    company: str = ""
    period: tuple[str, str] = ("", "")
    problem: str = ""

    @property
    def label(self):
        return ROLE_LABEL.get(self.role, "-")


@dataclass
class OSResult(RunResult):
    hist_excel: Path | None = None
    flags: dict = field(default_factory=dict)


def _read_text(p: Path) -> str:
    raw = p.read_bytes()
    return raw.decode("utf-16") if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else raw.decode("utf-8-sig", errors="replace")


def _control(txt: str) -> dict:
    for line in reversed(txt.splitlines()):
        if line.strip():
            r = next(csv.reader([line]), [])
            if r and r[0].lstrip("﻿") == "CONTROL":
                return dict(zip(r[1::2], r[2::2]))
            return {}
    return {}


def inspect_file(path) -> OSFile:
    p = Path(path)
    f = OSFile(p)
    ext = p.suffix.lower()
    try:
        if ext == ".parquet":
            import pyarrow.parquet as pq
            names = pq.read_schema(p).names
            if "tally_col7" in names and "ledger" in names:
                f.role, f.rows = "ledger_parquet", pq.ParquetFile(p).metadata.num_rows
                to = _to_from_path(p)
                f.period = ("", to.strftime("%d-%b-%y") if to else "")
                if not to:
                    f.problem = "To date not in the folder name: the books balance is taken as at the bills' To date"
            else:
                f.problem = "not a ledger.parquet (only the ledger file of a TB Output folder is used here)"
        elif ext == ".xlsx":
            if p.name.startswith("~$"):
                f.problem = "Excel lock file"
            else:
                xs = pd.ExcelFile(p).sheet_names
                if "Bill History" in xs and "Checks" in xs:
                    chk = pd.read_excel(p, "Checks").set_index("Check")["Value"]
                    f.role, f.scope, f.company = "history_xlsx", str(chk.get("Scope", "")), str(chk.get("Company", ""))
                    f.period, f.rows = (str(chk.get("From", "")), str(chk.get("To", ""))), int(chk.get("Rows read", 0) or 0)
                else:
                    f.problem = "not a bill history workbook"
        elif ext in (".txt", ".csv"):
            txt = _read_text(p)
            c = _control(txt)
            lay, nm = c.get("Layout", ""), p.name.lower()
            if lay.startswith("bills"):
                f.scope, f.company, f.period = c.get("Scope", ""), c.get("Company", ""), (c.get("From", ""), c.get("To", ""))
                f.rows = int(float(c.get("Rows", 0) or 0))
                first = next((r for r in csv.reader(io.StringIO(txt)) if r and r[0] != "CONTROL"), [])
                if "opening bills" in nm:
                    f.role = "opening"
                elif "open bills" in nm:
                    f.role = "open"
                elif "bill history" in nm or len(first) >= 18 or not first:
                    f.role = "history"
                else:
                    f.role = "open"
                    f.problem = "taken as Open bills (name does not say open / opening): rename the file if wrong"
            elif "Ledgers" in c:
                f.role, f.rows, f.company = "ledgers_txt", int(float(c.get("Ledgers", 0) or 0)), c.get("Company", "")
                f.period = (c.get("From", ""), c.get("To", ""))
            else:
                f.problem = "not a bills export of the DDCO TDL (e.g. a day book) - left out"
        else:
            f.problem = "not used here"
    except Exception as e:  # unreadable file: show it, leave it out
        f.role, f.problem = None, f"could not read: {e}"
    return f


def _to_from_path(p: Path) -> date | None:
    import re
    m = re.search(r"to (\d{2}-[A-Za-z]{3}-\d{4})", str(p.resolve()))
    return datetime.strptime(m.group(1), "%d-%b-%Y").date() if m else None


def expand_paths(paths) -> list[Path]:
    """Files as given; a folder gives its .txt / .xlsx files and the ledger.parquet of a TB Output folder in it."""
    out = []
    for x in paths:
        p = Path(x)
        if p.is_dir():
            out += sorted(q for q in p.iterdir() if q.is_file() and q.suffix.lower() in (".txt", ".xlsx") and not q.name.startswith("~$"))
            out += sorted(p.glob("ledger.parquet")) + sorted(p.glob("parquet/ledger.parquet"))
        elif p.is_file():
            out.append(p)
    return out


def _d(s: str) -> date | None:
    try:
        return datetime.strptime(s, "%d-%b-%y").date()
    except (TypeError, ValueError):
        return None


class OSRunner:
    def __init__(self, files: list[OSFile], base: str = "INR", progress=None):
        self.files, self.base = files, (base or "INR").strip().upper()
        self.progress = progress or (lambda f, m: None)
        self.res = OSResult()

    def _add(self, title, status, detail):
        self.res.checks.append(Check(title, status, detail))

    def _run(self, args: list[str]) -> tuple[bool, str]:
        flags = 0x08000000 if os.name == "nt" else 0          # CREATE_NO_WINDOW
        p = subprocess.run([sys.executable, *map(str, args)], capture_output=True, text=True, encoding="utf-8",
                           errors="replace", creationflags=flags, env={**os.environ, "PYTHONIOENCODING": "utf-8"})
        return p.returncode == 0, (p.stderr or p.stdout or "").strip()

    def run(self) -> OSResult:
        t0 = time.time()
        try:
            self._run_inner()
        finally:
            self.res.seconds = time.time() - t0
            o = self.res.out_dir
            if self.res.status == "FAIL" and o and o.exists() and not any(o.iterdir()):
                o.rmdir()                                    # nothing written: no empty folder left behind
                self.res.out_dir = None
        return self.res

    def _run_inner(self):
        r = self.res
        by = {}
        for f in self.files:
            if f.role:
                by.setdefault(f.role, []).append(f)
        hist_txt, hist_x = by.get("history", []), by.get("history_xlsx", [])
        if not hist_txt and not hist_x:
            self._add("Bill history", "FAIL", "No bill history file. Export 'Bill history' with the DDCO TDL "
                      "(DDCO Export All, or DDCO Bills Outstanding CSV) and drop it here.")
            return
        if hist_txt and hist_x:
            self._add("Bill history", "FAIL", "Drop the bill history either as the Tally .txt files or as one workbook, not both.")
            return
        if len(hist_x) > 1:
            self._add("Bill history", "FAIL", "More than one bill history workbook: drop one.")
            return
        for role in ("opening", "open"):
            if len(by.get(role, [])) > 1:
                self._add(ROLE_LABEL[role], "FAIL", f"{len(by[role])} {ROLE_LABEL[role]} files: drop one.")
                return
        books = by.get("ledger_parquet", []) + by.get("ledgers_txt", [])
        if len(books) > 1:
            self._add("Books balance", "FAIL", "More than one books file (ledger.parquet / Ledgers export): drop one.")
            return

        first = (hist_txt or hist_x)[0]
        h0 = min((f.period[0] for f in (hist_txt or hist_x)), key=lambda s: _d(s) or date.max)
        h1 = max((f.period[1] for f in (hist_txt or hist_x)), key=lambda s: _d(s) or date.min)
        scope = first.scope or "Bills"
        r.company, r.currency, r.period_from, r.period_to = first.company, self.base, _d(h0), _d(h1)
        out = self._out_dir(first.path.parent, f"Outstanding - {scope} - {h0} to {h1}")
        r.out_dir = out

        # 1. bill history -> workbook
        if hist_txt:
            self.progress(0.1, "Reading the bill history...")
            r.hist_excel = out / f"Bill history {scope} {h0} to {h1}.xlsx"
            ok, msg = self._run([SCRIPTS / "bills2xl.py", *[f.path for f in hist_txt], r.hist_excel])
            if not ok:
                self._add("Bill history read", "FAIL", msg[-1500:])
                return
        else:
            r.hist_excel = hist_x[0].path
        chk = pd.read_excel(r.hist_excel, "Checks").set_index("Check")["Value"]
        rows_ok = str(chk.get("Rows read")) == str(chk.get("Rows in file (CONTROL)"))
        per = str(chk.get("Periods of the files", ""))
        self._add("Bill history read", "PASS" if rows_ok and "gap" not in per.replace("no gap", "") else "WARN",
                  f"{int(chk.get('Rows read', 0)):,} bill lines, {chk.get('From')} to {chk.get('To')}, scope {chk.get('Scope')}"
                  f" ({len(hist_txt) or 1} file(s){', ' + per if per and per != 'nan' else ''}). "
                  f"Total {chk.get('Bill amount total read')} = Tally {chk.get('Bill amount total (CONTROL)')}.")
        hto = _d(str(chk.get("To")))
        r.period_from, r.period_to = _d(str(chk.get("From"))) or r.period_from, hto or r.period_to

        # 2. statement
        self.progress(0.4, "Building the outstanding statement...")
        args = [SCRIPTS / "billreport.py", r.hist_excel, None, "--base", self.base,
                "--books-from", (r.period_from or date.today()).isoformat()]
        op, opn = (by.get("opening") or [None])[0], (by.get("open") or [None])[0]
        if op:
            args += ["--opening", op.path]
            self._add("Opening bills", "PASS", f"{op.rows:,} bills brought in from before the books start. The bill "
                      f"history must start on the first day of the books (here {fmt(r.period_from)}), or the bills "
                      "raised in between are missing from the statement.")
        else:
            self._add("Opening bills", "WARN", "No opening bills file: bills raised before the history starts show "
                      "without their date and amount, and the statement does not tie to the ledger.")
        if opn:
            args += ["--open", opn.path]
            if _d(opn.period[1]) != hto:
                self._add("Open bills (Tally) - same date", "WARN", f"The open bills file is at {opn.period[1]}, the bill history ends {chk.get('To')}: export both to the same To date.")
        else:
            self._add("Open bills (Tally)", "INFO", "No open bills file: the statement cannot be checked bill by bill against "
                      "Tally, and forex bills are shown only at their booked rate.")
        bk = books[0] if books else None
        if bk:
            args += (["--ledger-parquet", bk.path] if bk.role == "ledger_parquet" else ["--ledgers", bk.path])
            if bk.role == "ledger_parquet" and not _to_from_path(bk.path) and hto:
                args += ["--ledger-to", hto.isoformat()]
        name = f"Outstanding statement {scope} {h0} to {h1}.xlsx"
        r.excel = out / name
        args[2] = r.excel
        js = out / "outstanding.json"
        ok, msg = self._run(args + ["--json", js])
        if not ok:
            self._add("Outstanding statement", "FAIL", msg[-1500:])
            r.excel = None
            return
        j = json.loads(js.read_text(encoding="utf-8"))
        js.unlink(missing_ok=True)
        self.progress(0.9, "Checking the results...")
        r.flags = j.get("flags", {})
        self._add("Outstanding statement", "PASS", f"{j['bills']:,} bills, {j['open_bills']:,} open at {j['to']}.")
        if j.get("has_tally_pending"):
            nd, nt = j.get("bills_differing", 0), j.get("tally_only", 0)
            self._add("Bills agree with Tally's own pending", "PASS" if not nd and not nt else "WARN",
                      "Every bill agrees with Tally." if not nd and not nt else
                      f"{nd:,} bills differ from Tally's pending amount, {nt:,} pending in Tally are not in the history "
                      "(sheet Bill Differences).")
        t = j.get("reco_total", {})
        if j.get("has_books"):
            bto = _d(str(j.get("books_to") or ""))
            if bto and hto and bto != hto:
                self._add("Books balance - same date", "WARN", f"The books file is at {j.get('books_to')}, the bills at {j['to']}: "
                          "the reconciliation compares different dates.")
            un = t.get("J. Difference unexplained (I - H): must be nil") or 0.0
            bad = j.get("ledgers_not_agreed", [])
            self._add("Reconciliation to books", "PASS" if abs(un) <= 1 and not bad else "WARN",
                      f"Books {t.get('I. Balance per books (ledger closing)', 0):,.2f} = bill-wise "
                      f"{t.get('H. = Balance per bill-wise details (C + F + G)', 0):,.2f} + unexplained {un:,.2f}. "
                      f"{j.get('ledgers_agreed', 0)} of {j.get('ledgers', 0)} ledgers agree."
                      + ("\nNot agreed: " + "; ".join(f"{x['Ledger']} {x['J']:,.2f}" for x in bad[:15]) if bad else "")
                      + "\nSee sheet Reconciliation: line J must be nil.")
        else:
            self._add("Reconciliation to books", "INFO", "No books balance given - outstanding statement only. Drop the "
                      "ledger.parquet of the TB Output folder for the same period (or the Ledgers export) to add it.")
        if r.flags:
            self._add("Red flags", "INFO", "\n".join(f"{k}: {v:,}" for k, v in sorted(r.flags.items(), key=lambda kv: -kv[1]))
                      + "\nSee sheet Red Flags.")
        st = [c.status for c in r.checks]
        r.status = "FAIL" if "FAIL" in st else "WARN" if "WARN" in st else "PASS"
        r.summary = f"{j['open_bills']:,} open bills" + (f", unexplained {t.get('J. Difference unexplained (I - H): must be nil') or 0:,.2f}"
                                                         if j.get("has_books") else "")
        self.progress(1.0, "Done.")

    @staticmethod
    def _out_dir(root: Path, name: str) -> Path:
        root = writable_root(root)                    # next to the files, or Documents\TB Builder Output
        p = root / name
        if p.exists():
            p = root / f"{name} ({datetime.now():%Y-%m-%d %H%M%S})"
        p.mkdir(parents=True)
        return p


def fmt(d: date | None) -> str:
    return d.strftime("%d-%b-%Y") if d else "?"
