"""Internal Audit tab: builds an internal audit report from the three Parquet files of a TB Output folder.

Input   daybook.parquet, ledger.parquet, trial_balance.parquet (one company; the "parquet" folder written by the Trial Balance tab).
Checks  ia_config/ia_checks.sql: the GRN IA Desk checks (rule pack v1.1.0), rewritten for this app's files and one company per run,
        plus BS1 and BS2, which read the trial balance. Texts, priorities and limits: ia_config/checks.csv and ia_config/thresholds.csv.
Output  next to the input, in "Internal Audit - <company> - <from> to <to>":
          <company> IA Report <from> to <to>.xlsx         How to read this, Top findings, Summary, Findings, How each check works,
                                                          Understand each check (question-first guide, ia_config/check_guide.json),
                                                          Tested - nothing found, then one detail sheet per finding (F01, F02 ...)
          <company> Booking Profit <from> to <to>.xlsx    Summary, Bookings, Loss-making bookings, By customer, By supplier,
                                                          Not linked to booking
The whole period of the day book is treated as one audit period.
"""
from __future__ import annotations

import json
import re
import time
import traceback
import warnings
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import duckdb
import pandas as pd
import pyarrow.parquet as pq
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.properties import Outline

from tally_engine import Check, RunResult, fmt_d, load_config, money

APP = Path(__file__).resolve().parent
CFG = APP / "ia_config"
TOL = 0.01
FIRM = "Prepared by Dhruv Dua & Co., Chartered Accountants, New Delhi."

ROLE_COLS = {
    "daybook": {"voucher_guid", "voucher_date", "voucher_type", "voucher_no", "ledger", "amount", "fc_currency", "fc_amount"},
    "ledger": {"ledger", "parent_group", "primary_group", "ledger_guid"},
    "trial_balance": {"ledger", "primary_group", "opening_dr", "opening_cr", "debit", "credit", "closing_dr", "closing_cr"},
}
ROLE_LABEL = {"daybook": "Day book", "ledger": "Ledger masters", "trial_balance": "Trial balance"}
STAFF_ADV_RE = re.compile(
    r"(STAFF|EMPLOYEE|EMPLOYEES|EMP\b|SALARY|IMPREST)[^|]{0,30}(ADVANCE|ADVANCES|ADV\b|LOAN|LOANS)"
    r"|(ADVANCE|ADVANCES|ADV\b\.?|LOAN|LOANS)\s*(TO|FOR|-|:)?\s*(THE\s+)?(STAFF|EMPLOYEE|EMPLOYEES|SALARY)|IMPREST", re.I)
STAFF_GROUP_RE = re.compile(r"^\s*(STAFF|EMPLOYEES?)(\s+(DEBIT|DEBTORS?|RECEIVABLES?|DUES?))?\s*$", re.I)
OUT_COLS = ["vdate", "vtype", "vno", "party", "ledger", "booking_key", "amount", "detail"]


# ----------------------------------------------------------------------------- input files
@dataclass
class InputFile:
    path: Path
    role: str | None = None
    rows: int = 0
    company_id: str | None = None
    problem: str | None = None

    @property
    def label(self) -> str:
        return ROLE_LABEL.get(self.role, "?")


def inspect_file(path) -> InputFile:
    f = InputFile(Path(path))
    if f.path.suffix.lower() != ".parquet":
        f.problem = "not a Parquet file - not needed here (the Excel trial balance is for reading only)"
        return f
    try:
        pf = pq.ParquetFile(f.path)
        cols = set(pf.schema_arrow.names)
        f.rows = pf.metadata.num_rows
    except Exception as e:  # noqa: BLE001
        f.problem = f"cannot be read as Parquet ({e.__class__.__name__})"
        return f
    for role, need in ROLE_COLS.items():
        if need <= cols:
            f.role = role
            break
    if f.role is None:
        f.problem = "not a day book, ledger or trial balance Parquet written by this app"
        return f
    gcol = {"daybook": "voucher_guid", "ledger": "ledger_guid"}.get(f.role)
    if gcol and f.rows:
        t = pf.read_row_group(0, columns=[gcol]).column(0)
        ids = {str(v)[:36] for v in t.to_pylist()[:2000] if v}
        f.company_id = ids.pop() if len(ids) == 1 else ("several" if ids else None)
    return f


def expand_paths(paths) -> list[Path]:
    out = []
    for p in paths:
        p = Path(p)
        if p.is_dir():
            found = sorted(p.glob("*.parquet")) or sorted((p / "parquet").glob("*.parquet"))
            out += found
        else:
            out.append(p)
    return out


# ----------------------------------------------------------------------------- config
@dataclass
class CheckDef:
    cid: str
    applies: str
    title: str
    sql: str
    meta: dict = field(default_factory=dict)

    def t(self, k: str) -> str:
        v = self.meta.get(k, "")
        return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)


def load_checks(cfg: Path = CFG) -> tuple[str, list[CheckDef]]:
    text = (cfg / "ia_checks.sql").read_text(encoding="utf-8")
    cat = pd.read_csv(cfg / "checks.csv", dtype=str).fillna("").set_index("check_id")
    head, *blocks = re.split(r"^--\s*@check\s+", text, flags=re.M)
    view_sql = head.split("-- @view", 1)[-1]
    defs = {}
    for b in blocks:
        first, body = b.split("\n", 1)
        cid, applies, title = [x.strip() for x in first.split("|", 2)]
        defs[cid] = CheckDef(cid, applies.replace(" ", ""), title, body.strip().rstrip(";"))
    out = []
    for cid, row in cat.iterrows():      # catalogue order = sheet order (F01 ...): a new check at the end never renumbers the others
        d = defs.pop(cid, None) or CheckDef(cid, row.get("applies_to", "ALL"), row.get("short_name", cid), "")
        d.meta = row.to_dict()
        out.append(d)
    for d in defs.values():              # a check in the SQL but not yet in the catalogue still runs
        d.meta = {"priority": "Medium", "area": "Other", "short_name": d.title, "finding": d.title}
        out.append(d)
    return view_sql, out


def load_thresholds(entity: str, cfg: Path = CFG) -> dict:
    th = pd.read_csv(cfg / "thresholds.csv")
    row = th[th.entity == entity]
    if row.empty:
        row = th[th.entity == "DEFAULT"]
    return row.iloc[0].to_dict()


# ----------------------------------------------------------------------------- runner
@dataclass
class IAResult(RunResult):
    bid_excel: Path | None = None
    entity: str = ""
    findings: int = 0


DATE_FORMATS = ("%d-%b-%Y", "%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%b-%y", "%d/%m/%y", "%d %b %Y", "%d.%m.%Y")


def parse_date(s) -> date | None:
    """'05-Sep-2026', '05-09-2026', '05/09/2026', '2026-09-05' ... -> date. Blank -> None. Raises ValueError otherwise."""
    if isinstance(s, datetime):
        return s.date()
    if isinstance(s, date):
        return s
    s = str(s or "").strip()
    if not s:
        return None
    for f in DATE_FORMATS:
        try:
            return datetime.strptime(s, f).date()
        except ValueError:
            pass
    raise ValueError(f"'{s}' is not a date. Use a date like 05-Sep-2026 or 05-09-2026.")


def file_dates(paths) -> tuple[date, date, list[tuple[str, date, date]]] | None:
    """First and last date of the day book among the given paths, and the months it covers as (label, first day, last day),
    each month cut to the file's own dates. None when there is no readable day book."""
    for p in expand_paths(paths):
        f = inspect_file(p)
        if f.role != "daybook":
            continue
        try:
            d0, d1, pf = duckdb.execute(f"select min(voucher_date)::date, max(voucher_date)::date, min(period_from)::date "
                                        f"from read_parquet('{str(f.path).replace(chr(39), chr(39) * 2)}')").fetchone()
        except Exception:  # noqa: BLE001
            return None
        if d1 is None:
            return None
        a = pf or d0
        months, m = [], date(a.year, a.month, 1)
        while m <= d1:
            nxt = date(m.year + (m.month == 12), m.month % 12 + 1, 1)
            months.append((m.strftime("%b-%Y"), max(m, a), min(date.fromordinal(nxt.toordinal() - 1), d1)))
            m = nxt
        return a, d1, months
    return None


class IARunner:
    def __init__(self, paths, config_path: Path, progress=None, out_root: Path | None = None, cfg_dir: Path = CFG,
                 date_from=None, date_to=None):
        """date_from / date_to (date or text such as 05-Sep-2026) narrow the audit to part of the file's period; blank = whole file."""
        self.date_from, self.date_to = parse_date(date_from), parse_date(date_to)
        self.sub = False
        self.paths = expand_paths(paths)
        self.config = load_config(config_path)
        self.progress = progress or (lambda f, m: None)
        self.out_root = out_root
        self.cfg_dir = cfg_dir
        self.res = IAResult()
        self.files: dict[str, InputFile] = {}

    # ------------------------------------------------------------------ helpers
    def _add(self, title, status, detail):
        self.res.checks.append(Check(title, status, detail))

    def _fail(self) -> bool:
        return any(c.status == "FAIL" for c in self.res.checks)

    def run(self) -> IAResult:
        t0 = time.time()
        try:
            self._run()
        finally:
            self.res.seconds = time.time() - t0
        st = [c.status for c in self.res.checks]
        self.res.status = "FAIL" if "FAIL" in st else ("WARN" if "WARN" in st else "PASS")
        return self.res

    def _run(self):
        P = self.progress
        P(0.02, "Reading the files")
        if not self._gate_files():
            return
        self.con = con = duckdb.connect()
        for role, f in self.files.items():
            con.execute(f"create table raw_{role} as select * from read_parquet('{str(f.path).replace(chr(39), chr(39) * 2)}')")
        P(0.10, "Checking the files agree with each other")
        if not self._gate_company() or not self._gate_books():
            return
        P(0.20, "Building the audit tables")
        self._build_tables()
        view_sql, checks = load_checks(self.cfg_dir)
        con.execute(view_sql)
        self._gate_groups()
        ex, status = self._run_checks(checks, P)
        P(0.80, "Writing the internal audit report")
        out = self._out_dir()
        name = re.sub(r'[\\/:*?"<>|]', "-", f"{self.res.company} IA Report {fmt_d(self.res.period_from)} to {fmt_d(self.res.period_to)}.xlsx")
        bname = re.sub(r'[\\/:*?"<>|]', "-", f"{self.res.company} Booking Profit {fmt_d(self.res.period_from)} to {fmt_d(self.res.period_to)}.xlsx")
        rep = Report(self, checks, ex, status)
        rep.write_ia(out / name)
        P(0.92, "Writing the booking profit workbook")
        rep.write_bid(out / bname)
        self.res.out_dir, self.res.excel, self.res.bid_excel = out, out / name, out / bname
        n_find = sum(1 for c in checks if status[c.cid][0] == "found")
        self.res.findings = n_find
        self.res.summary = (f"{n_find} findings, {len(ex):,} items listed; "
                            f"{sum(1 for c in checks if status[c.cid][0] == 'clean')} checks found nothing")
        P(1.0, "Done")
        con.close()

    # ------------------------------------------------------------------ gates
    def _gate_files(self) -> bool:
        seen: dict[str, list[InputFile]] = {}
        ignored = []
        for p in self.paths:
            f = inspect_file(p)
            if f.role:
                seen.setdefault(f.role, []).append(f)
            else:
                ignored.append(f"{p.name}: {f.problem}")
        miss = [ROLE_LABEL[r] for r in ROLE_COLS if r not in seen]
        dup = [f"{ROLE_LABEL[r]}: " + ", ".join(x.path.name for x in v) for r, v in seen.items() if len(v) > 1]
        det = "\n".join(f"{ROLE_LABEL[r]}: {v[0].path}  ({v[0].rows:,} rows)" for r, v in seen.items())
        if ignored:
            det += "\n\nNot used:\n" + "\n".join(ignored)
        if miss or dup:
            msg = (("Missing: " + ", ".join(miss) + ". Drop the 'parquet' folder of a TB Output folder (or the TB Output folder itself), "
                    "which holds daybook.parquet, ledger.parquet and trial_balance.parquet.\n") if miss else "") + \
                  (("More than one file of the same kind - keep one of each:\n" + "\n".join(dup) + "\n") if dup else "")
            self._add("1. The three input files are present", "FAIL", msg + "\n" + det)
            return False
        self.files = {r: v[0] for r, v in seen.items()}
        self._add("1. The three input files are present", "PASS", det)
        return True

    def _gate_company(self) -> bool:
        con = self.con
        ids = [r[0] for r in con.execute("select distinct substr(voucher_guid,1,36) from raw_daybook").fetchall()]
        lids = [r[0] for r in con.execute("select distinct substr(ledger_guid,1,36) from raw_ledger where ledger_guid is not null").fetchall()]
        if len(ids) != 1:
            self._add("2. One company in all three files", "FAIL", f"The day book holds {len(ids)} companies: {', '.join(map(str, ids))}.")
            return False
        cid = ids[0]
        if lids and set(lids) != {cid}:
            self._add("2. One company in all three files", "FAIL",
                      f"The day book is company {cid} but the ledger masters are company {', '.join(lids)}. Use the files of one TB Output folder.")
            return False
        miss_tb = con.execute("select count(*) from raw_trial_balance where coalesce(nature,'')<>'Difference' and ledger not in (select ledger from raw_ledger)").fetchone()[0]
        comp = (self.config.get("companies") or {}).get(cid) or {}
        self.res.company = comp.get("name") or f"Company {cid[:8]}"
        self.res.currency = comp.get("currency") or ""
        self.res.entity = comp.get("audit_entity") or ""
        d0, d1, pf = con.execute("select min(voucher_date), max(voucher_date), min(period_from) from raw_daybook").fetchone()
        self.file_from, self.file_to = (pf or d0), d1
        a, b = self.date_from or self.file_from, self.date_to or self.file_to
        det = f"Company {self.res.company} (ID {cid}), currency {self.res.currency or '?'}, audit code {self.res.entity or 'none'}.\n"
        if a > b or a < self.file_from or b > self.file_to:
            why = "the From date is after the To date" if a > b else "it is outside the dates the files hold"
            self._add("2. One company in all three files", "FAIL",
                      det + f"The period asked for, {fmt_d(a)} to {fmt_d(b)}, cannot be used: {why}. "
                            f"The files hold {fmt_d(self.file_from)} to {fmt_d(self.file_to)}.")
            return False
        n_in = con.execute("select count(distinct voucher_guid) from raw_daybook where voucher_date::date between ? and ?", [a, b]).fetchone()[0]
        if n_in == 0:
            self._add("2. One company in all three files", "FAIL",
                      det + f"There is no voucher between {fmt_d(a)} and {fmt_d(b)}. The files hold {fmt_d(self.file_from)} to {fmt_d(self.file_to)}.")
            return False
        self.res.period_from, self.res.period_to = a, b
        self.sub = (a, b) != (self.file_from, self.file_to)
        if self.sub:
            det += (f"Period audited {fmt_d(a)} to {fmt_d(b)} ({n_in:,} vouchers), chosen from files that hold "
                    f"{fmt_d(self.file_from)} to {fmt_d(self.file_to)}. Entries outside the chosen dates are not looked at; "
                    f"balances are worked out as at {fmt_d(b)} from the trial balance opening and the day book.")
        else:
            det += f"Period {fmt_d(a)} to {fmt_d(b)} (the whole file, treated as one audit period)."
        status = "PASS"
        if miss_tb:
            status = "FAIL"
            det += f"\n{miss_tb} trial balance ledgers are not in the ledger masters: the files come from different runs."
        if not self.res.entity:
            status = "WARN" if status == "PASS" else status
            det += ("\nThis company has no audit_entity in subsidiaries.yaml: the default limits are used and only the checks for all "
                    "companies are run (no country-specific GST / TDS / VAT checks).")
        if not self.res.currency:
            status = "WARN" if status == "PASS" else status
            det += "\nNo currency in subsidiaries.yaml: exchange-rate check FX1 treats every tagged currency as foreign."
        self.company_id = cid
        self._add("2. One company in all three files", status, det)
        return status != "FAIL"

    def _gate_books(self) -> bool:
        con = self.con
        dr, cr, n = con.execute("select round(sum(coalesce(debit,0)),2), round(sum(coalesce(credit,0)),2), count(distinct voucher_guid) from raw_daybook").fetchone()
        unb = con.execute("""select count(*) from (select voucher_guid from raw_daybook group by 1
                             having abs(sum(coalesce(debit,0))-sum(coalesce(credit,0)))>0.01)""").fetchone()[0]
        undated = con.execute("select count(*) from raw_daybook where voucher_date is null").fetchone()[0]
        ok = abs(dr - cr) <= TOL and unb == 0 and undated == 0
        self._add("3. Day book: every voucher balances", "PASS" if ok else "FAIL",
                  ("Whole file: " if self.sub else "") + f"{n:,} vouchers. Debits {money(dr)}, credits {money(cr)}. Unbalanced vouchers: {unb}. Lines with no date: {undated}.")
        if not ok:
            return False
        t = con.execute("""select round(sum(opening_dr),2), round(sum(opening_cr),2), round(sum(debit),2), round(sum(credit),2),
                                  round(sum(closing_dr),2), round(sum(closing_cr),2) from raw_trial_balance""").fetchone()
        tb_ok = abs(t[4] - t[5]) <= TOL
        od = con.execute("select coalesce(sum(closing_dr-closing_cr),0) from raw_trial_balance where nature='Difference'").fetchone()[0]
        diff = con.execute("""select count(*) from raw_trial_balance t full join
              (select ledger, sum(coalesce(debit,0)) dr, sum(coalesce(credit,0)) cr from raw_daybook group by 1) x using(ledger)
              where coalesce(t.nature,'')<>'Difference' and abs(coalesce(t.debit,0)-coalesce(x.dr,0))>0.01 or abs(coalesce(t.credit,0)-coalesce(x.cr,0))>0.01""").fetchone()[0]
        status = "FAIL" if not tb_ok else ("WARN" if diff or abs(od) > TOL else "PASS")
        self._add("4. Trial balance agrees with the day book", status,
                  f"Trial balance: opening Dr {money(t[0])} / Cr {money(t[1])}; period Dr {money(t[2])} / Cr {money(t[3])}; "
                  f"closing Dr {money(t[4])} / Cr {money(t[5])}.\n"
                  f"Ledgers whose period debits or credits differ from the day book: {diff}."
                  + ("" if diff == 0 else "\nThe trial balance and day book are not from the same run: balance check BS1 may not match the entries.")
                  + ("" if abs(od) <= TOL else f"\nTally's opening balances do not agree: the trial balance carries 'Difference in opening balances' of "
                     f"{money(abs(od))} ({'Dr' if od > 0 else 'Cr'}). Ask the accounts team why the opening trial balance does not tally."))
        return status != "FAIL"

    def _gate_groups(self):
        n = self.con.execute("select count(distinct ledger), count(*) from v_lines where cls='UNMAPPED'").fetchone()
        self._add("5. Every ledger in the day book has a Tally group", "PASS" if n[0] == 0 else "WARN",
                  "All day book ledgers are in the ledger masters with a group." if n[0] == 0 else
                  f"{n[0]} ledgers ({n[1]:,} lines) have no group, so checks that read income / cost / party lines do not see them.")

    # ------------------------------------------------------------------ tables
    def _build_tables(self):
        con, r = self.con, self.res
        ccy = (r.currency or "XXX").upper()
        con.execute(f"""create table lines as select
              voucher_date::date vdate, coalesce(voucher_type::varchar,'') vtype, coalesce(voucher_no::varchar,'') vno,
              coalesce(reference::varchar,'') vref, coalesce(party::varchar,'') party, coalesce(narration::varchar,'') narration,
              voucher_guid::varchar guid, coalesce(ledger::varchar,'') ledger, coalesce(dr_cr::varchar,'') drcr, line_no src_row,
              round(amount::double,2) amount, round(coalesce(debit::double,0),2) debit, round(coalesce(credit::double,0),2) credit,
              upper(coalesce(nullif(trim(fc_currency::varchar),''),'{ccy}')) fx_ccy, coalesce(fc_amount::double, amount::double) fx_amount
            from raw_daybook where amount is not null and voucher_date::date between ? and ?""", [r.period_from, r.period_to])
        con.execute("create table ledgers as select ledger::varchar ledger, any_value(parent_group::varchar) parent, any_value(primary_group::varchar) primary_group from raw_ledger group by 1")
        con.execute("""create table tb as select ledger::varchar ledger, nature::varchar nature, primary_group::varchar primary_group, parent_group::varchar parent_group, coalesce(opening_dr,0) opening_dr,
                       coalesce(opening_cr,0) opening_cr, coalesce(debit,0) debit, coalesce(credit,0) credit, coalesce(closing_dr,0) closing_dr,
                       coalesce(closing_cr,0) closing_cr, coalesce(lines,0) lines from raw_trial_balance""")
        if self.sub:
            # Part of the file chosen: rebuild the trial balance for the chosen dates. Opening = file opening + entries before the
            # From date; period = entries in the chosen dates; closing = opening + period. ('Difference' rows have no entries.)
            con.execute("""create or replace table tb as
                with mv as (select ledger::varchar ledger,
                        sum(case when voucher_date::date < $1 then coalesce(debit,0)-coalesce(credit,0) else 0 end) pre,
                        sum(case when voucher_date::date between $1 and $2 then coalesce(debit,0) else 0 end) dr,
                        sum(case when voucher_date::date between $1 and $2 then coalesce(credit,0) else 0 end) cr,
                        count(*) filter (where voucher_date::date between $1 and $2) n
                      from raw_daybook group by 1),
                o as (select t.ledger, t.nature, t.primary_group, t.parent_group,
                        t.opening_dr - t.opening_cr + coalesce(m.pre,0) op, coalesce(m.dr,0) dr, coalesce(m.cr,0) cr, coalesce(m.n,0) n
                      from tb t left join mv m using(ledger))
                select ledger, nature, primary_group, parent_group, greatest(op,0) opening_dr, greatest(-op,0) opening_cr, dr debit, cr credit,
                       greatest(op+dr-cr,0) closing_dr, greatest(-(op+dr-cr),0) closing_cr, n lines from o""", [r.period_from, r.period_to])
        self.thr = load_thresholds(r.entity, self.cfg_dir)
        con.register("thr_df", pd.DataFrame([self.thr]))
        con.execute("create table thr as select * from thr_df")
        con.unregister("thr_df")
        label = f"{fmt_d(r.period_from)} to {fmt_d(r.period_to)}"
        con.execute("create table per as select ?::date period_start, ?::date period_end, ? period_label", [r.period_from, r.period_to, label])
        con.execute("create table meta as select ? entity, ? currency", [r.entity or "DEFAULT", ccy])
        lm = con.execute("select ledger, coalesce(parent,'') parent, coalesce(primary_group,'') pg from ledgers").df()
        hit = (lm.ledger + " | " + lm.parent + " | " + lm.pg).map(lambda s: bool(STAFF_ADV_RE.search(s))) | \
            lm.parent.map(lambda s: bool(STAFF_GROUP_RE.match(s)))
        con.register("st_df", pd.DataFrame({"ledger": sorted(set(lm.ledger[hit].str.upper()))}, dtype=str))
        con.execute("create table staff_ledger as select ledger::varchar ledger from st_df")
        con.unregister("st_df")
        con.execute("create table staff_voucher as select distinct guid from lines where upper(ledger) in (select ledger from staff_ledger)")
        self.staff_n = con.execute("select count(*) from staff_ledger").fetchone()[0]

    # ------------------------------------------------------------------ checks
    def _applies(self, c: CheckDef) -> bool:
        a = c.applies.upper()
        return a == "ALL" or (self.res.entity and self.res.entity.upper() in a.split(","))

    def _run_checks(self, checks: list[CheckDef], P):
        con = self.con
        frames, status = [], {}
        runnable = [c for c in checks if self._applies(c) and not c.t("not_covered") and c.sql]
        errors = []
        for i, c in enumerate(checks):
            if c.t("not_covered"):
                status[c.cid] = ("not_covered", c.t("not_covered"))
                continue
            if not self._applies(c):
                status[c.cid] = ("not_applicable", f"Applies to {c.applies} only.")
                continue
            if not c.sql:
                status[c.cid] = ("not_covered", "No query for this check.")
                continue
            P(0.22 + 0.55 * (len(status) / max(len(checks), 1)), f"Check {c.cid} - {c.t('short_name') or c.title}")
            try:
                df = con.execute(c.sql).df()
                df.columns = OUT_COLS[:len(df.columns)]
                for k in ("vtype", "vno", "party", "ledger", "booking_key", "detail"):
                    df[k] = df[k].astype(object).where(df[k].notna(), None)
                    df[k] = df[k].map(lambda v: None if v is None else str(v))
                df["amount"] = pd.to_numeric(df["amount"], errors="coerce").astype(float)
                df["vdate"] = pd.to_datetime(df["vdate"], errors="coerce")
            except Exception as e:  # noqa: BLE001
                status[c.cid] = ("error", f"{e.__class__.__name__}: {str(e).splitlines()[0][:300]}")
                errors.append(f"{c.cid}: {status[c.cid][1]}")
                continue
            df = self._drop_staff(df)
            pop = None
            if c.t("population_sql"):
                try:
                    pop = int(con.execute(c.t("population_sql")).fetchone()[0])
                except Exception:  # noqa: BLE001
                    pop = None
            if len(df):
                df.insert(0, "check_id", c.cid)
                frames.append(df)
                status[c.cid] = ("found", pop)
            else:
                status[c.cid] = ("no_data" if pop == 0 else "clean", pop)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", FutureWarning)
            ex = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=["check_id"] + OUT_COLS)
        n_found = sum(1 for v in status.values() if v[0] == "found")
        det = (f"{len(runnable)} checks run, {n_found} with items, {len(ex):,} items listed. "
               f"{sum(1 for v in status.values() if v[0] == 'not_applicable')} checks are for other companies; "
               f"{sum(1 for v in status.values() if v[0] == 'not_covered')} need inputs these files do not have (contracts, gateways, group match). "
               f"{self.staff_n} staff advance / imprest ledgers left out of every check.")
        if errors:
            det += "\n\nChecks that could not run:\n" + "\n".join(errors)
        self._add("6. Audit checks run", "WARN" if errors else "PASS", det)
        return ex, status

    def _drop_staff(self, df: pd.DataFrame) -> pd.DataFrame:
        if df.empty:
            return df
        txt = df.party.fillna("") + " | " + df.ledger.fillna("") + " | " + df.detail.fillna("")
        bad = txt.map(lambda s: bool(STAFF_ADV_RE.search(s)))
        # also every item of a voucher that touches a staff / imprest ledger (e.g. a journal paid through an imprest)
        if not hasattr(self, "_staff_keys"):
            self._staff_keys = set(self.con.execute(
                "select distinct vtype, vno from lines where guid in (select guid from staff_voucher)").fetchall())
        if self._staff_keys:
            bad |= pd.Series([(a, b) in self._staff_keys for a, b in zip(df.vtype, df.vno)], index=df.index)
        return df[~bad].reset_index(drop=True)

    # ------------------------------------------------------------------ output folder
    def _out_dir(self) -> Path:
        r = self.res
        base = self.out_root or self.files["daybook"].path.parent
        if base.name.lower() == "parquet":
            base = base.parent
        name = re.sub(r'[\\/:*?"<>|]', "-", f"Internal Audit - {r.company} - {fmt_d(r.period_from)} to {fmt_d(r.period_to)}")
        for root in (base, Path.home() / "Documents" / "TB Builder Output"):
            p = root / name
            if p.exists():
                p = root / f"{name} ({datetime.now():%Y-%m-%d %H%M%S})"
            try:
                p.mkdir(parents=True)
                (p / ".w").write_text("x")
                (p / ".w").unlink()
                if root != base:
                    self._add("7. Output folder", "INFO", f"The input folder is read-only, so the report was saved in {p}.")
                return p
            except OSError:
                continue
        raise OSError("No folder could be written for the report.")


# ----------------------------------------------------------------------------- Excel
HDR = PatternFill("solid", fgColor="1F3864")
HF = Font(bold=True, color="FFFFFF")
B = Font(bold=True)
T1 = Font(bold=True, size=13)
LINK = Font(color="0563C1", underline="single")
NOTE = Font(italic=True, color="595959")
SUBF = PatternFill("solid", fgColor="D9E1F2")
OKF = PatternFill("solid", fgColor="E2EFDA")
WARNF = PatternFill("solid", fgColor="FFEB9C")
BADF = PatternFill("solid", fgColor="F8CBAD")
WRAP = Alignment(wrap_text=True, vertical="top")
TOP = Alignment(vertical="top")
DATEF = "DD-MM-YYYY"
CNT = "#,##0"
PCT = "0.0%"
PRI = {"High": 0, "Medium": 1, "Low": 2}
GUIDE = "Understand each check"
QF = Font(bold=True, color="1F3864")
ANSF = PatternFill("solid", fgColor="F2F2F2")


def numfmt(ccy):
    return "[>=10000000]##\\,##\\,##\\,##0.00;[>=100000]##\\,##\\,##0.00;##,##0.00" if ccy == "INR" else "#,##0.00;-#,##0.00"


def clean(v):
    if v is None:
        return None
    if isinstance(v, float) and pd.isna(v):
        return None
    if v is pd.NaT:
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime().date()
    if isinstance(v, str):
        return ILLEGAL_CHARACTERS_RE.sub("", v)[:32000]
    return v


def put(ws, r, c, v, font=None, fmt=None, fill=None, align=None):
    x = ws.cell(r, c, clean(v))
    if font:
        x.font = font
    if fmt:
        x.number_format = fmt
    if fill:
        x.fill = fill
    if align:
        x.alignment = align
    return x


def header(ws, r, labels):
    for j, h in enumerate(labels, 1):
        put(ws, r, j, h, font=HF, fill=HDR, align=Alignment(wrap_text=True, vertical="center"))


def q(sheet):
    return "'" + sheet.replace("'", "''") + "'"


def link(ws, r, c, sheet, text, cell="A1"):
    x = ws.cell(r, c, text)
    x.hyperlink = f"#{q(sheet)}!{cell}"
    x.font = LINK
    return x


def widths(ws, ww):
    for i, w in enumerate(ww, 1):
        ws.column_dimensions[L(i)].width = w


def height(ws, r, text, per_line=90, lo=15, hi=300):
    lines = sum(max(1, len(seg) // per_line + 1) for seg in str(text or "").split("\n"))
    ws.row_dimensions[r].height = min(hi, max(lo, 15 * lines))


class Report:
    def __init__(self, run: IARunner, checks: list[CheckDef], ex: pd.DataFrame, status: dict):
        self.run, self.res, self.con = run, run.res, run.con
        self.checks, self.ex, self.status = checks, ex, status
        self.ccy = self.res.currency or ""
        self.MF = numfmt(self.ccy)
        self.period = f"{fmt_d(self.res.period_from)} to {fmt_d(self.res.period_to)}"
        self.name = self.res.company
        self.ref = {c.cid: f"F{i:02d}" for i, c in enumerate(checks, 1)}
        self.by = {c.cid: c for c in checks}
        self.found = [c for c in checks if status[c.cid][0] == "found"]
        sc = self.con.execute("""select coalesce(sum(revenue),0), coalesce(sum(margin),0), count(*) from v_booking_pl""").fetchone()
        self.sales, self.margin, self.bookings = float(sc[0]), float(sc[1]), int(sc[2])
        self.unlinked = float(self.con.execute("""select coalesce(sum(amount),0) from v_lines where booking_key is null
               and cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST')""").fetchone()[0])
        self.fxnet = float(self.con.execute("select coalesce(sum(amount),0) from v_lines where cls='FX'").fetchone()[0])
        d0, d1 = pd.Timestamp(self.res.period_from), pd.Timestamp(self.res.period_to)
        self.days = int((d1 - d0).days) + 1
        self.month_end = bool(pd.date_range(d0, d1, freq="D").is_month_end.any())    # does the period hold the last day of a month?
        self.mat_pct = float(run.thr.get("materiality_pct", 1.0))
        self.floor = abs(self.margin) * self.mat_pct / 100.0
        self._fill_texts(run.thr)

    def _fill_texts(self, t):
        """Put the company's limits into the texts of checks.csv ({journal_min}, {high_margin} ...). Unknown {..} are left as they are."""
        m = lambda v: f"{self.ccy} {float(v):,.2f}".replace(".00", "")  # noqa: E731
        jl, jf = self.con.execute("""with j as (select guid, sum(debit) dr, max(case when trim(narration)='' then 1 else 0 end) nn,
              max(case when cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST','OVERHEAD','OTHER_INCOME','FX')
                       and day(vdate) >= day(last_day(vdate))-2 then 1 else 0 end) pe from v_lines where vclass='JOURNAL' group by guid)
            select count(*), count(*) filter (where nn=1 or pe=1 or round(dr,2)=round(dr/(t.journal_min/10))*(t.journal_min/10))
            from j cross join thr t where dr >= t.journal_min and guid not in (select guid from staff_voucher)""").fetchone()
        fill = {"period": self.period, "journal_min": m(t["journal_min"]), "journal_tenth": m(float(t["journal_min"]) / 10),
                "roundoff_max": m(t["roundoff_max"]), "rate_tol": f"{float(t['rate_tol_pct']):g}", "min_entry": m(1),
                "high_margin": f"{float(t['high_margin_pct']):g}", "roundoff_list_min": m(t["roundoff_list_min"]),
                "journal_pick": f"{int(t['journal_pick'])}", "journals_large": f"{int(jl):,}", "journals_flagged": f"{int(jf):,}",
                "small_floor": m(t.get("small_floor", 1)), "idle_balance_min": m(t.get("idle_balance_min", 1)),
                "sd1_back": f"{int(float(t.get('sd1_months_back', 8)))}", "sd1_ahead": f"{int(float(t.get('sd1_months_ahead', 9)))}"}
        sub = lambda s: re.sub(r"\{(\w+)\}", lambda k: fill.get(k.group(1), k.group(0)), s)  # noqa: E731
        deep = lambda v: sub(v) if isinstance(v, str) else ([deep(x) for x in v] if isinstance(v, list) else v)  # noqa: E731
        gp = Path(self.run.cfg_dir) / "check_guide.json"
        raw = json.loads(gp.read_text(encoding="utf-8")) if gp.exists() else {}
        self.guide = {k: {f: deep(v) for f, v in g.items()} for k, g in raw.items() if not k.startswith("_")}
        for c in self.checks:
            c.meta = {k: (sub(v) if isinstance(v, str) and k not in ("population_sql",) else v) for k, v in c.meta.items()}
            c.meta["observation"] = c.meta.get("observation", "").replace("In the month", "In the period").replace("in the month", "in the period")

    # ---------------------------------------------------------------- IA workbook
    def sheet(self, c):
        return f"{self.ref[c.cid]} {c.t('short_name') or c.cid}"[:31].replace("/", "-").replace(":", "-").replace("?", "").replace("*", "").replace("[", "(").replace("]", ")")

    def write_ia(self, path: Path):
        wb = Workbook()
        rm = wb.active
        rm.title = "How to read this"
        wtop = wb.create_sheet("Top findings")
        ws = wb.create_sheet("Summary")
        wf = wb.create_sheet("Findings")
        wl = wb.create_sheet("How each check works")
        wu = wb.create_sheet(GUIDE)
        wno = wb.create_sheet("Tested - nothing found")
        self.pos = {}
        for c in self.found:
            self._detail(wb, c)
        self._guide(wu)
        for c in self.found:
            if c.cid in self.grow:
                link(wb[self.pos[c.cid][0]], 2, 7, GUIDE, "Why and how we check this (questions to think through)",
                     cell=f"A{self.grow[c.cid]}")
        self._summary(ws)
        self._findings(wf)
        self._top(wtop)
        self._logic(wl)
        self._nothing(wno)
        self._howto(rm)
        for w in wb.worksheets:
            w.sheet_view.zoomScale = 90
            w.page_setup.orientation = "landscape"
            w.page_setup.fitToWidth = 1
            w.page_setup.fitToHeight = 0
            w.sheet_properties.pageSetUpPr.fitToPage = True
            w.oddFooter.left.text = f"{self.name} - Internal audit - {self.period} - &A"
            w.oddFooter.right.text = "Page &P of &N"
        wb.save(path)

    TROW, HROW = 10, 12

    def _detail(self, wb, c: CheckDef):
        d = self.ex[self.ex.check_id == c.cid]
        n = len(d)
        D0 = self.HROW + 1
        dn = D0 + max(n, 1) - 1
        sh = self.sheet(c)
        w = wb.create_sheet(sh)
        self.pos[c.cid] = (sh, D0, dn)
        put(w, 1, 1, f"{self.ref[c.cid]} ({c.cid}) - {c.t('finding') or c.title}", font=T1)
        link(w, 2, 1, "Summary", "<< Back to Summary")
        link(w, 2, 4, "Findings", "Findings: why it matters and what to do")
        for r_, lab, t_ in ((3, "What we found", c.t("observation")), (4, "What the Amount column shows", c.t("amount_shows")),
                            (5, "What to do", c.t("recommendation")), (6, "How this check works", c.t("how_it_works")),
                            (7, "What this check cannot see", c.t("cannot_see"))):
            put(w, r_, 1, lab, font=B, align=WRAP)
            w.merge_cells(start_row=r_, start_column=1, end_row=r_, end_column=2)
            put(w, r_, 3, t_, align=WRAP)
            w.merge_cells(start_row=r_, start_column=3, end_row=r_, end_column=10)
            height(w, r_, t_, 150)
        T = self.TROW
        for j, h in ((7, "Items"), (8, f"Amount ({self.ccy})"), (9, f"Amount without sign ({self.ccy})")):
            put(w, T - 1, j, h, font=HF, fill=HDR, align=WRAP)
        put(w, T, 5, "Total - all items", font=B)
        put(w, T + 1, 5, "Total - rows showing (changes when you filter)", font=B)
        put(w, T, 7, f"=COUNTA(A{D0}:A{dn})", font=B, fmt=CNT, fill=SUBF)
        put(w, T + 1, 7, f"=SUBTOTAL(103,A{D0}:A{dn})", font=B, fmt=CNT, fill=SUBF)
        for col, j in (("H", 8), ("I", 9)):
            put(w, T, j, f"=SUM({col}{D0}:{col}{dn})", font=B, fmt=self.MF, fill=SUBF)
            put(w, T + 1, j, f"=SUBTOTAL(109,{col}{D0}:{col}{dn})", font=B, fmt=self.MF, fill=SUBF)
        booking = (d.vtype == "Booking").all()
        header(w, self.HROW, ["No.", "Date", "Voucher type", "Voucher no.", "Party (customer)" if booking else "Party",
                              "Ledger (supplier)" if booking else "Ledger", "Booking ref", f"Amount ({self.ccy})",
                              f"Amount without sign ({self.ccy})", "What is wrong"])
        big = n > 3000
        for i, row in enumerate(d.itertuples(index=False), D0):
            w.cell(i, 1, i - D0 + 1)
            v = clean(row.vdate)
            if v is not None:
                w.cell(i, 2, v).number_format = DATEF
            put(w, i, 3, "Booking (all entries of the booking)" if row.vtype == "Booking" else row.vtype)
            put(w, i, 4, row.vno)
            put(w, i, 5, row.party)
            put(w, i, 6, row.ledger)
            put(w, i, 7, row.booking_key)
            a = clean(row.amount)
            if a is not None:
                w.cell(i, 8, round(float(a), 2)).number_format = self.MF
            w.cell(i, 9, f'=IF(H{i}="","",ABS(H{i}))').number_format = self.MF
            x = put(w, i, 10, row.detail or "Check this entry against the note at the top of this sheet.")
            if not big:
                x.alignment = WRAP
                height(w, i, row.detail, 75, hi=150)
        widths(w, [7, 12, 20, 24, 34, 30, 22, 18, 18, 80])
        w.auto_filter.ref = f"A{self.HROW}:J{dn}"
        w.print_title_rows = f"{self.HROW}:{self.HROW}"
        top = sum(w.row_dimensions[k].height or 15 for k in range(1, self.HROW + 1))
        if n > 20 and top <= 330:      # keep the headings in view on a long list, unless the notes above would fill the screen
            w.freeze_panes = f"A{D0}"

    def _impact(self, c, col):
        sh, a, b = self.pos[c.cid]
        cell = f"${col}${self.TROW}"
        return f'=IF(COUNT({q(sh)}!$H${a}:$H${b})=0,"Not a money item",{q(sh)}!{cell})'

    def _items(self, c):
        sh, _, _ = self.pos[c.cid]
        return f"={q(sh)}!$G${self.TROW}"

    def _sorted_found(self):
        return sorted(self.found, key=lambda c: (PRI.get(c.t("priority"), 3), self.ref[c.cid]))

    def _summary(self, ws):
        put(ws, 1, 1, f"{self.name} - Internal audit - {self.period} - Summary", font=T1)
        put(ws, 2, 1, f"Amounts in {self.ccy}. Period covered: {self.period}. {FIRM}")
        link(ws, 3, 1, "How to read this", "New to this file? Open 'How to read this'")
        link(ws, 3, 3, "Findings", "Open Findings")
        link(ws, 3, 5, "Top findings", "Open Top findings")
        put(ws, 5, 1, "1. Could we rely on the books received?", font=B)
        header(ws, 6, ["No.", "Control check", "Result", "What we saw"])
        r = 7
        for i, ck in enumerate(self.res.checks, 1):
            fill = {"PASS": OKF, "WARN": WARNF, "FAIL": BADF}.get(ck.status, SUBF)
            put(ws, r, 1, i, align=TOP)
            put(ws, r, 2, re.sub(r"^\d+\.\s*", "", ck.title), align=WRAP)
            put(ws, r, 3, {"PASS": "Passed", "WARN": "Passed - see note", "FAIL": "Failed", "INFO": "Note"}.get(ck.status, ck.status),
                font=B, fill=fill, align=WRAP)
            put(ws, r, 4, ck.detail, align=WRAP)
            ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
            height(ws, r, ck.detail, 120, lo=30)
            r += 1
        r += 1
        put(ws, r, 1, "2. What we found (click the link at the end of a line to see every entry)", font=B)
        r += 1
        put(ws, r, 1, "Each number is a formula that reads the detail sheet. 'Net' adds the amounts with their signs; 'Value of items' adds "
                      "them ignoring signs. These are the values of the entries to be checked, not money at risk and not a confirmed loss.", font=NOTE)
        r += 1
        header(ws, r, ["Ref", "Area", "What we found", "Items", "Amount of the items listed - net", "Value of items (ignoring sign)",
                       "Priority", "Detail", "Where it is reported"])
        fr0 = r + 1
        top_ids = {c.cid for c in self._main()}
        rows = self._sorted_found()
        for i, c in enumerate(rows, fr0):
            sh = self.pos[c.cid][0]
            put(ws, i, 1, self.ref[c.cid], align=TOP)
            put(ws, i, 2, c.t("area"), align=WRAP)
            put(ws, i, 3, c.t("finding") or c.title, align=WRAP)
            put(ws, i, 4, self._items(c), fmt=CNT, align=TOP)
            put(ws, i, 5, self._impact(c, "H"), fmt=self.MF, align=TOP)
            put(ws, i, 6, self._impact(c, "I"), fmt=self.MF, align=TOP)
            put(ws, i, 7, c.t("priority"), align=TOP)
            link(ws, i, 8, sh, f"Open {self.ref[c.cid]}").alignment = TOP
            put(ws, i, 9, "Top findings" if c.cid in top_ids else "Below the reporting floor", align=WRAP)
            height(ws, i, c.t("finding"), 60, lo=30)
        r = fr0 + len(rows)
        fr1 = max(r - 1, fr0)
        r += 1
        put(ws, r, 2, "Number of findings by priority", font=B)
        r += 1
        for p in ("High", "Medium", "Low"):
            put(ws, r, 2, p)
            put(ws, r, 4, f"=COUNTIF($G${fr0}:$G${fr1},B{r})", fmt=CNT)
            r += 1
        put(ws, r, 2, "All findings", font=B)
        put(ws, r, 4, f"=SUM(D{r - 3}:D{r - 1})", fmt=CNT, font=B)
        r += 2
        put(ws, r, 1, "3. Checks we also ran where there is nothing to report", font=B)
        link(ws, r, 4, "Tested - nothing found", "Open 'Tested - nothing found'")
        r += 1
        header(ws, r, ["Ref", "Area", "What we looked for", "Result"])
        r += 1
        for c in self.checks:
            st, info = self.status[c.cid]
            if st in ("clean", "no_data"):
                put(ws, r, 1, self.ref[c.cid], align=TOP)
                put(ws, r, 2, c.t("area"), align=WRAP)
                put(ws, r, 3, c.t("finding") or c.title, align=WRAP)
                put(ws, r, 4, "Nothing found" if st == "clean" else "Nothing to test in the period", align=TOP)
                height(ws, r, c.t("finding"), 60)
                r += 1
        widths(ws, [7, 26, 62, 13, 22, 22, 10, 14, 26])
        ws.freeze_panes = "A4"

    def _findings(self, wf):
        put(wf, 1, 1, f"{self.name} - {self.period} - Findings: what we found, why it matters and what to do", font=T1)
        link(wf, 2, 1, "Summary", "<< Back to Summary")
        header(wf, 4, ["Ref", "Area", "Observation (what we found)", "Why it matters", "Items", "Amount of the items listed - net",
                       "Value of items (ignoring sign)", "What the amount shows", "Recommended action", "Priority", "Detail"])
        for i, c in enumerate(self._sorted_found(), 5):
            vals = [self.ref[c.cid], c.t("area"), c.t("observation"), c.t("why_it_matters"), self._items(c), self._impact(c, "H"),
                    self._impact(c, "I"), c.t("amount_shows"), c.t("recommendation"), c.t("priority")]
            for j, v in enumerate(vals, 1):
                put(wf, i, j, v, align=WRAP, fmt=CNT if j == 5 else (self.MF if j in (6, 7) else None))
            link(wf, i, 11, self.pos[c.cid][0], f"Open {self.ref[c.cid]}").alignment = WRAP
            longest = max(len(str(vals[k])) / w for k, w in ((2, 48), (3, 48), (7, 28), (8, 48)))
            wf.row_dimensions[i].height = min(400, max(45, 15 * (int(longest) + 1)))
        widths(wf, [7, 20, 50, 50, 10, 20, 20, 30, 50, 10, 16])
        wf.freeze_panes = "A5"

    def _value(self, c):
        d = self.ex[self.ex.check_id == c.cid].amount
        return float(pd.to_numeric(d, errors="coerce").abs().sum())

    def _size(self, c):
        """Value and share-of-margin cells for the Top findings sheet. A list with no amounts is 'Not a money item'; a closing balance
        (checks.csv, amount_basis = balance) built up over earlier periods, so it is not set against the period's booking margin."""
        if not pd.to_numeric(self.ex[self.ex.check_id == c.cid].amount, errors="coerce").notna().any():
            return "Not a money item", None
        v = self._value(c)
        if c.t("amount_basis") == "balance":
            return round(v, 2), "n/a (balance)"
        return round(v, 2), ((v / abs(self.margin)) if self.margin else None)

    def _no_money(self, c):
        """A list with no amounts (missing numbers, odd dates ...): its size cannot be set against the floor."""
        return pd.to_numeric(self.ex[self.ex.check_id == c.cid].amount, errors="coerce").notna().sum() == 0

    def _main(self):
        """High always; Medium lists with no amounts (they cannot be measured against the floor); the rest by size."""
        return [c for c in self.found if c.t("priority") == "High" or self._value(c) >= self.floor
                or (c.t("priority") == "Medium" and self._no_money(c))]

    def _top(self, w):
        put(w, 1, 1, f"{self.name} - Internal audit - {self.period} - Top findings", font=T1)
        put(w, 2, 1, f"Amounts in {self.ccy}. Period covered: {self.period}. {FIRM}")
        link(w, 3, 1, "Summary", "Open Summary (all checks)")
        link(w, 3, 3, "Tested - nothing found", "Open 'Tested - nothing found'")
        link(w, 3, 5, "How to read this", "How to read this file")
        put(w, 5, 1, "1. Before you read the findings", font=B)
        lim = [f"We see only the entries of {self.period}. An item can be listed because its other half falls outside the period.",
               "Every amount is the value of what needs an answer. It is not a confirmed loss until the item has been checked with the accounts team."]
        if self.run.sub:
            lim.insert(1, f"This report covers {self.period}, chosen from files that hold {fmt_d(self.run.file_from)} to "
                          f"{fmt_d(self.run.file_to)}. Entries of the other dates are left out on purpose; closing balances are as at "
                          f"{fmt_d(self.res.period_to)}.")
        if self.days < 28 or not self.month_end:
            lim.insert(1, f"The period is {self.days} day{'s' if self.days != 1 else ''} long"
                          + ("" if self.month_end else " and holds no month-end")
                          + ". The other half of a cancellation, a credit note or a commission receipt often falls just outside so short a period: "
                            "treat the booking findings as questions of timing first."
                          + ("" if self.month_end else " Checks of month-end entries had nothing to test (see section 5)."))
        if any(c.status in ("WARN", "FAIL") for c in self.res.checks):
            lim.insert(0, "Some control checks on the files carry a note (see Summary, section 1). Read them before relying on the findings.")
        r = 6
        for k, t_ in enumerate(lim, 1):
            put(w, r, 1, f"{k}. {t_}", align=WRAP)
            w.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
            height(w, r, t_, 190, lo=30)
            r += 1
        r += 1
        put(w, r, 1, "2. Size of the business in the period", font=B)
        r += 1
        b0 = r
        for lab, val, f_ in (("Sales value of bookings", self.sales, self.MF), ("Number of bookings", self.bookings, CNT),
                             ("Booking margin (the yardstick used on this sheet)", self.margin, self.MF),
                             ("Sales and cost entries not linked to any booking (net; plus is income)", self.unlinked, self.MF),
                             ("Exchange differences (net; minus is a loss)", self.fxnet, self.MF)):
            put(w, r, 1, lab)
            w.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
            put(w, r, 4, round(val, 2) if f_ != CNT else val, fmt=f_)
            r += 1
        put(w, r, 1, "Result before overheads (margin + not linked + exchange)", font=B)
        w.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        put(w, r, 4, f"=D{b0 + 2}+D{b0 + 3}+D{b0 + 4}", fmt=self.MF, font=B, fill=SUBF)
        r += 1
        put(w, r, 1, f"Reporting floor: {self.mat_pct:g}% of booking margin (ia_config/thresholds.csv, materiality_pct)")
        w.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        put(w, r, 4, round(self.floor, 2), fmt=self.MF)
        r += 1
        put(w, r, 1, "A finding goes on this sheet when the value of its items is at or above the floor, or when it is High priority "
                     "(compliance and booking-chain breaks are reported whatever their size), or when it is Medium priority and lists "
                     "no amounts (such as missing invoice numbers), since its size cannot be measured against the floor. The rest are listed in section 4. "
                     "Closing balances built up over earlier periods, so they are not shown as a % of the period's margin.", font=NOTE, align=WRAP)
        w.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
        w.row_dimensions[r].height = 30
        r += 2
        put(w, r, 1, "3. Top findings, by priority and then by size", font=B)
        r += 1
        header(w, r, ["Rank", "Finding", "What we found", "Items", f"Value of items ({self.ccy})", "% of booking margin", "Priority",
                      "Why it matters", "Suggested action", "Detail"])
        r += 1
        main = sorted(self._main(), key=lambda c: (PRI.get(c.t("priority"), 3), -self._value(c)))
        for k, c in enumerate(main, 1):
            v, share = self._size(c)
            vals = [k, c.t("short_name") or c.title, c.t("finding"), self._items(c), v, share, c.t("priority"), c.t("why_it_matters"),
                    c.t("recommendation")]
            for j, x in enumerate(vals, 1):
                put(w, r, j, x, align=WRAP, fmt=CNT if j == 4 else (self.MF if j == 5 else (PCT if j == 6 else None)),
                    font=B if j in (2, 5) else None)
            link(w, r, 10, self.pos[c.cid][0], f"Open {self.ref[c.cid]}").alignment = WRAP
            w.row_dimensions[r].height = min(400, max(60, 15 * (int(max(len(c.t("finding")) / 52, len(c.t("why_it_matters")) / 46,
                                                                     len(c.t("recommendation")) / 40)) + 1)))
            r += 1
        if not main:
            put(w, r, 1, "No finding reached the reporting floor in the period.")
            r += 1
        r += 1
        put(w, r, 1, "4. Looked at and below the reporting floor", font=B)
        r += 1
        rest = sorted([c for c in self.found if c not in main], key=lambda c: -self._value(c))
        if rest:
            header(w, r, ["", "Finding", "What we found", "Items", f"Value of items ({self.ccy})", "% of booking margin", "Priority", "", "", "Detail"])
            r += 1
            for c in rest:
                v, share = self._size(c)
                for j, x in ((2, c.t("short_name")), (3, c.t("finding")), (4, self._items(c)), (5, v), (6, share), (7, c.t("priority"))):
                    put(w, r, j, x, align=WRAP, fmt=CNT if j == 4 else (self.MF if j == 5 else (PCT if j == 6 else None)))
                link(w, r, 10, self.pos[c.cid][0], f"Open {self.ref[c.cid]}")
                height(w, r, c.t("finding"), 52, lo=30)
                r += 1
        else:
            put(w, r, 1, "None.")
            r += 1
        r += 1
        put(w, r, 1, "5. Not covered by this report", font=B)
        r += 1
        for st, lab in (("not_covered", "Need inputs the three files do not have"), ("error", "Could not run (see Summary, control check 6)"),
                        ("no_data", "Nothing to test in the period")):
            ids = [c for c in self.checks if self.status[c.cid][0] == st]
            if ids:
                txt = f"{lab}: " + ", ".join(f"{self.ref[c.cid]} {c.t('short_name')}" for c in ids) + "."
                put(w, r, 2, txt, align=WRAP)
                w.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
                height(w, r, txt, 150, lo=30)
                r += 1
        widths(w, [7, 30, 52, 16, 18, 14, 9, 46, 46, 16])

    def _guide(self, w):
        """One teaching block per check, in question-first order. Each answer sits in a collapsed row under its question:
        the reader thinks first, then clicks + in the left margin (or the outline button 2 at the top left to open them all)."""
        self.grow = {}
        put(w, 1, 1, f"{self.name} - {self.period} - Understand each check: why we check it and how", font=T1)
        link(w, 2, 1, "Summary", "<< Back to Summary")
        intro = ("How to use this sheet. Each check starts with a question. Read it and decide your own answer first (say it out loud or "
                 "write it down), then click + in the left margin to open the answer. The steps build up to the rule the check applies, "
                 "then give you a case to try, the innocent explanations, and two questions to test yourself. To open every answer at once "
                 "click the small 2 at the top left of the sheet; click 1 to hide them again.")
        put(w, 3, 1, intro, align=WRAP)
        w.merge_cells("A3:B3")
        height(w, 3, intro, 130)
        lab = {"found": None, "clean": "Nothing found this period", "no_data": "Nothing to test this period", "error": "Could not run"}
        cs = [c for c in self.checks if c.cid in self.guide and self.status[c.cid][0] in lab]
        put(w, 5, 1, "Checks on this sheet", font=B)
        r = 6
        idx = {}
        for c in cs:
            idx[c.cid] = r
            r += 1
        r += 1
        hide = lambda rr: w.row_dimensions.group(rr, rr, hidden=True)  # noqa: E731

        def row(label, text, font=None, fill=None, answer=False):
            nonlocal r
            put(w, r, 1, label, font=font or B, align=WRAP, fill=fill)
            put(w, r, 2, text, font=font, align=WRAP, fill=fill)
            height(w, r, text, 115)
            if answer:
                hide(r)
            r += 1

        def qa(label, qa_):
            row(label, qa_[0], font=QF)
            row("Answer", qa_[1], fill=ANSF, answer=True)

        for c in cs:
            g, st = self.guide[c.cid], self.status[c.cid][0]
            self.grow[c.cid] = r
            title = f"{self.ref[c.cid]} ({c.cid}) - {c.t('plain_name') or c.t('short_name')}"
            put(w, r, 1, title, font=T1, fill=SUBF)
            put(w, r, 2, None, fill=SUBF)
            w.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            r += 1
            if st == "found":
                link(w, r, 1, self.pos[c.cid][0], f"This period: items found - open {self.ref[c.cid]}")
            else:
                put(w, r, 1, f"This period: {lab[st]}", font=NOTE)
            link(w, r, 2, GUIDE, "^ Back to the list of checks", cell="A5")
            r += 1
            row("Start here", g["puzzle"], font=QF)
            for k, step in enumerate(g.get("ladder", []), 1):
                qa(f"Step {k}", step)
            qa("The rule", ["Before opening: can you say, in one sentence, what the check tests?", g["rule"]])
            ex = g.get("example")
            if ex:
                row("Try this", ex[0])
                qa("Your call", [ex[1], ex[2]])
            if st == "found":
                d = self.ex[self.ex.check_id == c.cid].copy()
                d["_a"] = pd.to_numeric(d.amount, errors="coerce").abs()
                x = d.sort_values("_a", ascending=False, na_position="last").iloc[0]
                bits = list(dict.fromkeys(v.strip() for v in (x.vno, x.party, x.ledger, x.booking_key) if isinstance(v, str) and v.strip()))
                amt = f"; amount {self.ccy} {float(x.amount):,.2f}" if pd.notna(x.amount) else ""
                qa("From this period", [f"A real item from the detail sheet: {' / '.join(bits)}{amt}. Using the rule, why was it listed, "
                                        "and what would you ask the accounts team?", x.detail or "See the note at the top of the detail sheet."])
            if g.get("innocent"):
                qa("Could it be fine?", g["innocent"])
            for k, qq in enumerate(g.get("quiz", []), 1):
                qa(f"Check yourself {k}", qq)
            if c.t("cannot_see"):
                row("What the check cannot see", c.t("cannot_see"), font=NOTE)
            r += 1
        for c in cs:
            link(w, idx[c.cid], 1, GUIDE, f"{self.ref[c.cid]} ({c.cid})", cell=f"A{self.grow[c.cid]}")
            put(w, idx[c.cid], 2, c.t("plain_name") or c.t("short_name"))
        w.sheet_properties.outlinePr = Outline(summaryBelow=False, summaryRight=True)
        widths(w, [24, 125])
        w.freeze_panes = "A4"

    def _logic(self, wl):
        put(wl, 1, 1, f"{self.name} - {self.period} - How each check works", font=T1)
        link(wl, 2, 1, "Summary", "<< Back to Summary")
        header(wl, 4, ["Ref", "Check", "Everyday name", "Priority", "Applies to", "What we check", "What this check cannot see",
                       "This period", "Population tested", "Detail sheet", "Understand it"])
        lab = {"found": None, "clean": "Nothing found", "no_data": "Nothing to test", "not_applicable": "Not for this company",
               "not_covered": "Not covered", "error": "Could not run"}
        for i, c in enumerate(self.checks, 5):
            st, info = self.status[c.cid]
            this = (f'={self._items(c)[1:]}&" items"' if st == "found" else lab[st])
            pop = (f"{info:,} {c.t('population_what')}" if isinstance(info, int) else (info if st in ("not_covered", "error", "not_applicable") else ""))
            vals = [self.ref[c.cid], c.cid, c.t("plain_name") or c.t("short_name"), c.t("priority"), c.applies, c.t("how_it_works"),
                    c.t("cannot_see"), this, pop]
            for j, v in enumerate(vals, 1):
                put(wl, i, j, v, align=WRAP)
            if st == "found":
                link(wl, i, 10, self.pos[c.cid][0], f"Open {self.ref[c.cid]}").alignment = TOP
            if c.cid in self.grow:
                link(wl, i, 11, GUIDE, "Why and how", cell=f"A{self.grow[c.cid]}").alignment = TOP
            height(wl, i, c.t("how_it_works"), 60, lo=30, hi=409)
        widths(wl, [7, 8, 30, 10, 12, 70, 45, 16, 40, 14, 14])
        wl.freeze_panes = "C5"

    def _nothing(self, w):
        put(w, 1, 1, f"{self.name} - {self.period} - Checks we ran where nothing was found", font=T1)
        link(w, 2, 1, "Summary", "<< Back to Summary")
        put(w, 3, 1, "'Nothing found' means the check, as built, found no item. It does not prove there is no problem of that kind: "
                     "see 'What this check cannot see'.", align=WRAP)
        w.merge_cells("A3:F3")
        w.row_dimensions[3].height = 30
        r = 5
        groups = [("clean", "Tested - nothing found"), ("no_data", "Nothing to test: the period held no entry of the kind these checks test"),
                  ("not_applicable", "Not for this company (country-specific checks)"),
                  ("not_covered", "Not covered: need inputs the three files do not have"), ("error", "Could not run")]
        for st, title in groups:
            ids = [c for c in self.checks if self.status[c.cid][0] == st]
            if not ids:
                continue
            put(w, r, 1, title, font=B)
            r += 1
            header(w, r, ["Ref", "Area", "What we looked for", "How we checked", "What this check cannot see", "Result"])
            r += 1
            for c in ids:
                info = self.status[c.cid][1]
                res = {"clean": "Nothing found" + (f". Tested: {info:,} {c.t('population_what')}." if isinstance(info, int) else "."),
                       "no_data": f"Nothing to test: no {c.t('population_what')} in the period.",
                       "not_applicable": str(info), "not_covered": str(info), "error": str(info)}[st]
                for j, v in enumerate([self.ref[c.cid], c.t("area"), c.t("finding") or c.title, c.t("how_it_works"), c.t("cannot_see"), res], 1):
                    put(w, r, j, v, align=WRAP)
                height(w, r, c.t("how_it_works"), 70, lo=30, hi=300)
                r += 1
            r += 1
        widths(w, [7, 24, 50, 70, 40, 30])

    def _howto(self, rm):
        lines = [(f"{self.name} - Internal audit - {self.period}", T1), (FIRM, None), ("", None),
                 ("What this file is", B),
                 (f"An internal audit of the Tally books of {self.name} for {self.period}, built from the day book, ledger masters and "
                  f"trial balance of the TB Builder. All amounts are in {self.ccy}.", None),
                 ("Each check reads every entry of the period and lists the items that need an answer from the accounts team.", None),
                 ("", None), ("How to use it - start at the top and click down", B),
                 ("Top findings: the findings that matter most, ranked by priority and size, with why they matter and what to do.", None),
                 ("Summary: whether the files could be relied on (control checks), then every check with items, with a link to its detail sheet.", None),
                 ("Findings: the observation, why it matters and the recommended action for every finding.", None),
                 ("How each check works: one row per check - what it looks for, what it cannot see, and the result this period.", None),
                 (f"{GUIDE}: for someone learning the audit. Each check is taught through questions - why we check it, how the "
                  "rule is built, a case to try and a real item from this period. Answers are folded away: think first, then click + to open.", None),
                 ("Tested - nothing found: the checks that listed nothing, and the checks not run for this company and why.", None),
                 ("F01, F02 ...: one sheet per finding, with every item listed. The number of a finding is fixed: F05 is always the same check.", None),
                 ("", None), ("How to read the amounts", B),
                 ("Amounts carry the sign of the books: income and credits are positive, costs and debits are negative.", None),
                 ("'Net' adds the amounts with their signs; 'Value of items (ignoring sign)' adds them as if all were positive.", None),
                 ("These amounts are the value of the entries listed for checking. They are not a confirmed loss until each entry has been looked at.", None),
                 ("Two findings read closing balances from the trial balance (balances on the wrong side; suspense, test and holding accounts). "
                  "A balance built up over earlier periods: do not add it to the period's amounts or compare it with the period's margin.", None),
                 ("On a detail sheet you can filter any column. 'Total - rows showing' changes with your filter; 'Total - all items' does not.", None),
                 ("", None), ("Bookings", B),
                 ("A booking is identified by the reference in the narration: the BID number if there is one, else the GRN number. A line "
                  "with neither is linked through the customer invoice number it quotes (INV...). All entries with the same key are added together.", None),
                 ("Advances and loans to employees and imprest accounts are left out of every check (management instruction).", None),
                 ("", None),
                 (f"Booking-wise profit is in the separate file '{self.name} Booking Profit {self.period}.xlsx' in the same folder.", None),
                 (f"Files used: {self.run.files['daybook'].path}; {self.run.files['ledger'].path}; {self.run.files['trial_balance'].path}.", NOTE),
                 (f"Built {datetime.now():%d-%b-%Y %H:%M} by Tally TB Builder (Internal Audit tab). Checks adapted from the GRN IA Desk rule pack v1.1.0.", NOTE)]
        for i, (t_, f_) in enumerate(lines, 1):
            put(rm, i, 1, t_, font=f_, align=Alignment(wrap_text=True))
        r = len(lines) + 2
        for k, s in enumerate(("Top findings", "Summary", "Findings")):
            link(rm, r + k, 1, s, f">> Go to {s}")
        rm.column_dimensions["A"].width = 150

    # ---------------------------------------------------------------- BID workbook
    def write_bid(self, path: Path):
        ccy, MF = self.ccy, self.MF
        det = self.con.execute("""select booking_key, coalesce(customer,'(no customer recorded)') customer, coalesce(supplier,'(no supplier recorded)') supplier,
            first_date, last_date, n_sale, n_purchase, n_cn, n_dn, n_other, round(revenue,2) revenue, round(other_direct_income,2) odi,
            round(supplier_cost,2) supplier_cost, round(direct_cost,2) direct_cost, round(margin,2) margin, round(fx,2) fx,
            (margin<-0.5 and revenue>0 and supplier_cost<-0.005) is_loss from v_booking_pl order by margin, booking_key""").df()
        BH = ["Booking ref", "Customer", "Supplier", "First entry date", "Last entry date", "Sales invoices", "Supplier purchases", "Credit notes",
              "Debit notes", "Other entries", f"Sales value ({ccy})", "Other booking income (fees, round-off, rebooking)", "Supplier cost",
              "Other booking costs (discount, commission shared, platform fee)", "Margin", "Margin % of sales", "Exchange difference (not in margin)"]
        BW = [24, 36, 32, 13, 13, 10, 11, 9, 9, 9, 18, 18, 18, 18, 18, 11, 18]
        wb = Workbook()
        hb = wb.active
        hb.title = "How to read this"
        s = wb.create_sheet("Summary")

        def booking_sheet(title, df, heading):
            w = wb.create_sheet(title)
            n = len(df)
            a = 7
            b = a + max(n, 1) - 1
            link(w, 1, 1, "Summary", "<< Back to Summary")
            put(w, 1, 3, heading, font=T1)
            put(w, 3, 1, "Total - all rows", font=B)
            put(w, 4, 1, "Total - rows showing (changes when you filter)", font=B)
            for rr, fc, fs in ((3, "COUNTA({})", "SUM({})"), (4, "SUBTOTAL(103,{})", "SUBTOTAL(109,{})")):
                put(w, rr, 2, "=" + fc.format(f"A{a}:A{b}") + '&" bookings"', font=B, fill=SUBF)
                for j in (11, 12, 13, 14, 15, 17):
                    put(w, rr, j, "=" + fs.format(f"{L(j)}{a}:{L(j)}{b}"), font=B, fmt=MF, fill=SUBF)
                put(w, rr, 16, f"=IF(K{rr}=0,0,O{rr}/K{rr})", font=B, fmt=PCT, fill=SUBF)
            header(w, 6, BH)
            for i, row in enumerate(df.itertuples(index=False), a):
                put(w, i, 1, row.booking_key)
                put(w, i, 2, row.customer)
                put(w, i, 3, row.supplier)
                for j, v in ((4, row.first_date), (5, row.last_date)):
                    v = clean(v)
                    if v is not None:
                        w.cell(i, j, v).number_format = DATEF
                for j, v in ((6, row.n_sale), (7, row.n_purchase), (8, row.n_cn), (9, row.n_dn), (10, row.n_other)):
                    w.cell(i, j, int(v))
                for j, v in ((11, row.revenue), (12, row.odi), (13, row.supplier_cost), (14, row.direct_cost), (15, row.margin), (17, row.fx)):
                    w.cell(i, j, float(v)).number_format = MF
                w.cell(i, 16, f'=IF(K{i}>0,O{i}/K{i},"")').number_format = PCT
            widths(w, BW)
            w.freeze_panes = "B7"
            w.auto_filter.ref = f"A6:Q{b}"
            return a, b

        a, b = booking_sheet("Bookings", det, f"{self.name} - every booking with entries in {self.period} ({ccy}), lowest margin first")
        booking_sheet("Loss-making bookings", det[det.is_loss], f"{self.name} - bookings that made a loss in {self.period} ({ccy}), biggest loss first")
        put(wb["Loss-making bookings"], 2, 3, "Listed when the booking has a sale and a supplier cost and its margin is a loss of more than 0.50 (same rule as finding BP1).", font=NOTE)
        BK = lambda col: f"Bookings!${col}${a}:${col}${b}"  # noqa: E731

        def party_sheet(title, col, label, heading, sort_col, asc):
            w = wb.create_sheet(title)
            g = det.assign(k=det[label].str.upper()).groupby("k", sort=False).agg(nm=(label, "first"), sv=(sort_col, "sum")).sort_values("sv", ascending=asc)
            n = len(g)
            r0 = 7
            r1 = r0 + max(n, 1) - 1
            link(w, 1, 1, "Summary", "<< Back to Summary")
            put(w, 1, 3, heading, font=T1)
            put(w, 2, 3, "Every figure is a formula over the Bookings sheet. Where one booking names more than one party, the names are joined with ';'.", font=NOTE)
            put(w, 3, 1, "Total - all rows", font=B)
            put(w, 4, 1, "Total - rows showing (changes when you filter)", font=B)
            for rr, fn in ((3, "SUM({})"), (4, "SUBTOTAL(109,{})")):
                for j in (2, 3, 4, 5, 7, 8):
                    put(w, rr, j, "=" + fn.format(f"{L(j)}{r0}:{L(j)}{r1}"), font=B, fmt=CNT if j in (2, 7) else MF, fill=SUBF)
                put(w, rr, 6, f"=IF(C{rr}=0,0,E{rr}/C{rr})", font=B, fmt=PCT, fill=SUBF)
            header(w, 6, [label.capitalize(), "Bookings", f"Sales value ({ccy})", "Supplier cost", "Margin", "Margin % of sales",
                          "Loss-making bookings", "Value of those losses"])
            for i, nm in enumerate(g.nm, r0):
                put(w, i, 1, nm)
                N = BK(col)
                if re.search(r"[*?~]", nm) or len(nm) > 250:       # SUMIFS treats * ? ~ as wildcards and stops at 255 characters
                    m_ = f"({N}=$A{i})"
                    ls = f'*({BK("O")}<-0.5)*({BK("K")}>0)*({BK("M")}<0)'
                    f = [f"=SUMPRODUCT(--{m_})", f"=SUMPRODUCT({m_}*{BK('K')})", f"=SUMPRODUCT({m_}*{BK('M')})", f"=SUMPRODUCT({m_}*{BK('O')})",
                         None, f"=SUMPRODUCT({m_}{ls})", f"=SUMPRODUCT({m_}{ls}*{BK('O')})"]
                else:
                    c = f'"="&$A{i}'
                    f = [f"=COUNTIFS({N},{c})", f"=SUMIFS({BK('K')},{N},{c})", f"=SUMIFS({BK('M')},{N},{c})", f"=SUMIFS({BK('O')},{N},{c})", None,
                         f'=COUNTIFS({N},{c},{BK("O")},"<-0.5",{BK("K")},">0",{BK("M")},"<0")',
                         f'=SUMIFS({BK("O")},{N},{c},{BK("O")},"<-0.5",{BK("K")},">0",{BK("M")},"<0")']
                f[4] = f"=IF(C{i}=0,0,E{i}/C{i})"
                for j, ff in enumerate(f, 2):
                    w.cell(i, j, ff).number_format = CNT if j in (2, 7) else (PCT if j == 6 else MF)
            widths(w, [48, 11, 20, 20, 20, 12, 13, 20])
            w.freeze_panes = "B7"
            w.auto_filter.ref = f"A6:H{r1}"
            return r0, n

        c0, cn = party_sheet("By customer", "B", "customer", f"{self.name} - profit by customer - {self.period} ({ccy}), largest sales first", "revenue", False)
        s0, sn = party_sheet("By supplier", "C", "supplier", f"{self.name} - profit by supplier - {self.period} ({ccy}), largest cost first", "supplier_cost", True)
        CLS = {"REVENUE": "Sales", "OTHER_DIRECT_INCOME": "Other booking income", "SUPPLIER_COST": "Supplier cost", "DIRECT_COST": "Commission shared / platform cost"}
        nl = self.con.execute("""select ledger, cls, count(*) n, round(sum(amount),2) amount from v_lines where booking_key is null
            and cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST') group by 1,2 order by abs(sum(amount)) desc, ledger""").df()
        wn = wb.create_sheet("Not linked to booking")
        n0 = 7
        n1 = n0 + max(len(nl), 1) - 1
        link(wn, 1, 1, "Summary", "<< Back to Summary")
        put(wn, 1, 3, f"{self.name} - sales and cost entries with no booking reference - {self.period} ({ccy})", font=T1)
        put(wn, 2, 3, "These entries carry no BID, GRN or invoice reference in the narration, so they are in no booking. Entry-by-entry list: "
                      "finding BP3 in the internal audit file.", font=NOTE)
        put(wn, 3, 1, "Total - all rows", font=B)
        put(wn, 4, 1, "Total - rows showing (changes when you filter)", font=B)
        for rr, fn in ((3, "SUM({})"), (4, "SUBTOTAL(109,{})")):
            put(wn, rr, 3, "=" + fn.format(f"C{n0}:C{n1}"), font=B, fmt=CNT, fill=SUBF)
            put(wn, rr, 4, "=" + fn.format(f"D{n0}:D{n1}"), font=B, fmt=MF, fill=SUBF)
        header(wn, 6, ["Ledger", "Type of entry", "Number of entry lines", f"Amount ({ccy})"])
        for i, row in enumerate(nl.itertuples(index=False), n0):
            put(wn, i, 1, row.ledger)
            put(wn, i, 2, CLS.get(row.cls, row.cls))
            wn.cell(i, 3, int(row.n)).number_format = CNT
            wn.cell(i, 4, float(row.amount)).number_format = MF
        widths(wn, [48, 32, 14, 20])
        wn.freeze_panes = "A7"
        wn.auto_filter.ref = f"A6:D{n1}"

        # ---- Summary
        put(s, 1, 1, f"{self.name} - Booking-wise profit - {self.period} ({ccy}) - Summary", font=T1)
        put(s, 2, 1, "Margin = sales value + other booking income - supplier cost - other booking costs; exchange differences are shown "
                     "separately and are not part of margin.")
        link(s, 3, 1, "How to read this", "New to this file? Open 'How to read this'")
        header(s, 5, ["Key figures for the period", "Amount", "Where to see the detail"])
        R = lambda col: f"Bookings!{col}{a}:{col}{b}"  # noqa: E731
        rows = [("Number of bookings", f"=COUNTA({R('A')})", CNT, "Bookings"),
                ("Sales value", f"=SUM({R('K')})", MF, "Bookings"),
                ("Other booking income (service fee, round-off, rebooking)", f"=SUM({R('L')})", MF, "Bookings"),
                ("Supplier cost (shown as a negative number)", f"=SUM({R('M')})", MF, "Bookings"),
                ("Other booking costs: discount, commission shared, platform fee (negative)", f"=SUM({R('N')})", MF, "Bookings"),
                ("Margin on bookings", f"=SUM({R('O')})", MF, "Bookings"),
                ("Margin % of sales value", "=IF(B7=0,0,B11/B7)", PCT, None),
                ("Number of loss-making bookings", f'=COUNTIFS({R("O")},"<-0.5",{R("K")},">0",{R("M")},"<0")', CNT, "Loss-making bookings"),
                ("Value of those losses", f'=SUMIFS({R("O")},{R("O")},"<-0.5",{R("K")},">0",{R("M")},"<0")', MF, "Loss-making bookings"),
                ("Cross-check: line above less the Loss-making bookings sheet total (should be zero)", "=ROUND(B14-'Loss-making bookings'!O3,2)", MF, None),
                ("Exchange differences on bookings (not part of margin)", f"=SUM({R('Q')})", MF, "Bookings"),
                ("Sales and cost entries not linked to any booking", "='Not linked to booking'!D3", MF, "Not linked to booking"),
                ("Total trading result in the day book (margin on bookings + entries not linked)", "=B11+B17", MF, None)]
        for i, (lab, f, fmt, tgt) in enumerate(rows, 6):
            bold = B if lab == "Margin on bookings" else None
            put(s, i, 1, lab, align=WRAP, font=bold)
            put(s, i, 2, f, fmt=fmt, font=bold)
            if tgt:
                link(s, i, 3, tgt, f"Open {tgt}")
        r = 6 + len(rows) + 1

        def top_block(r, title, sheet_, r0, n, first):
            put(s, r, 1, title, font=B)
            link(s, r, 3, sheet_, f"Open {sheet_} (full list)")
            r += 1
            for j, h in enumerate([first, "Bookings", "Sales value", "Supplier cost", "Margin", "Margin % of sales", "Loss-making bookings"], 1):
                put(s, r, j, h, font=HF, fill=HDR, align=WRAP)
            for k in range(min(15, n)):
                r += 1
                for j in range(1, 8):
                    put(s, r, j, f"={q(sheet_)}!{L(j)}{r0 + k}", fmt=CNT if j in (2, 7) else (PCT if j == 6 else (MF if j > 1 else None)))
            return r + 2

        r = top_block(r, "Top 15 customers by sales value", "By customer", c0, cn, "Customer")
        top_block(r, "Top 15 suppliers by cost", "By supplier", s0, sn, "Supplier")
        widths(s, [62, 22, 30, 20, 20, 14, 14])

        lines = [(f"{self.name} - Booking-wise profit - {self.period}", T1), (FIRM, None), ("", None), ("What this file is", B),
                 (f"The profit (margin) on every hotel booking that had entries in {self.period}. All amounts are in {ccy}.", None),
                 ("A booking is identified by the reference in the narration: the BID number if there is one, else the GRN number; a line "
                  "with neither is linked through the customer invoice number it quotes. All entries with the same key are added together.", None),
                 ("The figures follow the date of the accounting entry, not the date of the stay.", None), ("", None),
                 ("Sheets", B),
                 ("Summary: key figures and the top customers and suppliers. Bookings: one line per booking, lowest margin first.", None),
                 ("Loss-making bookings: only bookings that made a loss. By customer / By supplier: the bookings added up per party.", None),
                 ("Not linked to booking: sales and cost entries with no booking reference, by ledger.", None), ("", None),
                 ("Columns", B),
                 ("Sales value: invoices less credit notes. Supplier cost: supplier bills less debit notes (negative).", None),
                 ("Other booking income: service fee, round-off, rebooking income. Other booking costs: discount, commission passed on, platform charges.", None),
                 ("Margin: the four columns added together; a negative margin is a loss. Exchange difference is shown for information only.", None),
                 ("No total is typed in: every Summary, By customer and By supplier figure is a formula over the Bookings sheet.", None)]
        for i, (t_, f_) in enumerate(lines, 1):
            put(hb, i, 1, t_, font=f_, align=Alignment(wrap_text=True))
        link(hb, len(lines) + 2, 1, "Summary", ">> Go to Summary")
        hb.column_dimensions["A"].width = 150
        wb.save(path)


def run_cli(args, out_root=None):
    """python ia_report.py <folder or files> [--from 05-Sep-2026] [--to 30-Sep-2026] [--month Sep-2026]"""
    paths, opt, it = [], {}, iter(args)
    for a in it:
        if a in ("--from", "--to", "--month"):
            opt[a[2:]] = next(it, "")
        else:
            paths.append(a)
    d0, d1 = opt.get("from"), opt.get("to")
    if opt.get("month"):
        m = datetime.strptime(opt["month"], "%b-%Y").date()
        nxt = date(m.year + (m.month == 12), m.month % 12 + 1, 1)
        fd = file_dates(paths)
        d0 = max(m, fd[0]) if fd else m
        d1 = min(date.fromordinal(nxt.toordinal() - 1), fd[1]) if fd else date.fromordinal(nxt.toordinal() - 1)
    res = IARunner(paths, APP / "subsidiaries.yaml", lambda f, m: print(f"{f:6.1%} {m}", flush=True), out_root=out_root,
                   date_from=d0, date_to=d1).run()
    print(f"\nRESULT {res.status}  {res.company}  {res.summary}  ({res.seconds:.0f}s)")
    for c in res.checks:
        print(f"[{c.status}] {c.title}\n    " + c.detail.replace("\n", "\n    "))
    print("IA report:", res.excel, "\nBooking profit:", res.bid_excel)
    return 0 if res.status != "FAIL" else 1


if __name__ == "__main__":
    import sys
    try:
        sys.exit(run_cli(sys.argv[1:]))
    except Exception:
        traceback.print_exc()
        sys.exit(2)
