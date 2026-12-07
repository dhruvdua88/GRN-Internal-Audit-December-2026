"""Regression tests for the fixes listed in IMPROVEMENTS.md (A1-A8, B3, B9, B11)."""
import ast
import shutil
import subprocess
import sys
from pathlib import Path

import duckdb
import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq
import pytest

APP = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(APP))
sys.path.insert(0, str(APP / "tests"))
import tally_engine  # noqa: E402
from ia_report import CFG, IARunner  # noqa: E402
from tally_engine import LEDGER_SCHEMA, Runner, sql_path, writable_root  # noqa: E402

import test_engine as te  # noqa: E402
import test_ia_report as ti  # noqa: E402
import test_outstanding_tab as to  # noqa: E402


def _status(res, start):
    return next(c for c in res.checks if c.title.startswith(start))


# ----------------------------------------------------------------------------- A1
def test_a1_difference_row_is_not_counted_as_a_day_book_mismatch():
    con = duckdb.connect()
    con.execute("""create table raw_daybook as select * from (values
        ('g1', date '2026-04-01', 'Bank', 100.0, null), ('g1', date '2026-04-01', 'Sales', null, 100.0))
        t(voucher_guid, voucher_date, ledger, debit, credit)""")
    con.execute("""create table raw_trial_balance as select * from (values
        ('Bank', 'Asset', 0.0, 0.0, 100.0, 0.0, 100.0, 0.0),
        ('Sales', 'Income', 0.0, 0.0, 0.0, 100.0, 0.0, 100.0),
        ('Difference in opening balances', 'Difference', 0.0, 0.0, 0.0, 25.0, 0.0, 0.0))
        t(ledger, nature, opening_dr, opening_cr, debit, credit, closing_dr, closing_cr)""")
    r = IARunner([], te.CONFIG)
    r.con = con
    assert r._gate_books()
    chk = _status(r.res, "4. Trial balance agrees")
    assert "differ from the day book: 0." in chk.detail and chk.status == "PASS"


# ----------------------------------------------------------------------------- A2
def test_a2_sql_path_doubles_apostrophe():
    assert sql_path(Path("D:/Clients/O'Brien/x.parquet")) == "D:/Clients/O''Brien/x.parquet"


def test_a2_engine_runs_in_a_folder_with_an_apostrophe(tmp_path):
    d = tmp_path / "O'Brien & Co"
    d.mkdir()
    res = Runner(te.good_set(d), te.CONFIG, out_root=d / "out").run()
    assert res.status in ("PASS", "WARN"), [(c.title, c.status, c.detail) for c in res.checks]
    assert te.status(res, "Trial balance agrees") == "PASS"


# ----------------------------------------------------------------------------- A3
def test_a3_debtor_ledger_with_no_bills_is_a_customer(tmp_path):
    d = to.make(tmp_path)
    tb = tmp_path / "TB Output - Test - 01-Apr-2026 to 05-Aug-2026" / "parquet" / "ledger.parquet"
    rows = pq.read_table(tb).to_pylist()
    rows.append({**rows[0], "ledger": "D9", "primary_group": "Sundry Debtors", "opening": 0.0, "tally_col7": -300.0,
                 "ledger_guid": "g9"})
    pq.write_table(pa.Table.from_pylist(rows, schema=LEDGER_SCHEMA), tb)
    fs = [to.inspect_file(p) for p in to.expand_paths([d, tb.parent.parent])]
    r = to.OSRunner(fs, "INR").run()
    rec = pd.read_excel(r.excel, "Reconciliation").set_index("Ledger")
    assert rec.loc["D9", "Side"] == "Customer"
    assert rec.loc["D9", "I. Balance per books (ledger closing)"] == 300          # a debit, owed to us


# ----------------------------------------------------------------------------- A4
def test_a4_layout_v10_is_not_treated_as_pre_v7(tmp_path):
    from test_bills_report import G1, G2, hist_row, write
    a = hist_row("1-Aug-26", "Purchase", "1", G1, "L1", "New Ref", "B1", 100, 100)
    p1 = hist_row("2-Aug-26", "Payment", "2", G2, "L1", "Agst Ref", "B1", -60, -60)
    p2 = hist_row("2-Aug-26", "Payment", "2", G2, "L2", "Agst Ref", "B9", -40, -40)
    for layout, kept in (("bills v6", 3), ("bills v7", 5), ("bills v10", 5)):
        src = write(tmp_path / f"{layout}.txt", [p1, p2, a, p1, p2], layout, -100)
        out = tmp_path / f"{layout}.xlsx"
        r = subprocess.run([sys.executable, str(APP / "bills_report" / "bills2xl.py"), str(src), str(out)],
                           capture_output=True, text=True, encoding="utf-8")
        assert r.returncode == 0, r.stderr
        assert len(pd.read_excel(out, "Bill History")) == kept, layout


# ----------------------------------------------------------------------------- A5
def _unbalanced_opening(tmp_path, from_, fy_start=None):
    cfg = tmp_path / "subs.yaml"
    extra = f"\n    fy_start_month: {fy_start}" if fy_start else ""
    cfg.write_text(f'companies:\n  "{te.CO}":\n    name: Test\n    currency: INR{extra}\n', encoding="utf-8")
    recs = [te.dline(from_, "1", "x", "n", te.g(1), "Bank", -100, 1), te.dline(from_, "1", "x", "n", te.g(1), "Sales", 100, 2)]
    f = [te.write_daybook(tmp_path / "db.txt", recs, from_=from_),
         te.write_ledgers(tmp_path / "led.txt", [("Bank", "Bank Accounts", "Bank Accounts", -1000.0),
                                                ("Sales", "Sales Accounts", "Sales Accounts", 900.0)], from_=from_)]
    res = Runner(f, cfg, out_root=tmp_path / "out").run()
    return _status(res, "Opening balances agree")


def test_a5_january_year_start_is_not_mid_year(tmp_path):
    c = _unbalanced_opening(tmp_path, "1-Jan-26", fy_start=1)
    assert c.status == "WARN" and "mid-year" not in c.detail


def test_a5_default_april_year_flags_january_as_mid_year(tmp_path):
    c = _unbalanced_opening(tmp_path, "1-Jan-26")
    assert c.status == "WARN" and "mid-year" in c.detail


# ----------------------------------------------------------------------------- A6
def test_a6_open_path_falls_back_to_the_folder(tmp_path, monkeypatch):
    import app
    opened, warned = [], []

    def fake_start(p):
        opened.append(Path(p))
        if Path(p).suffix:
            raise OSError("no application is associated")

    monkeypatch.setattr(app.os, "startfile", fake_start, raising=False)
    monkeypatch.setattr(app.messagebox, "showwarning", lambda *a, **k: warned.append(a))
    f = tmp_path / "report.xlsx"
    app.open_path(f)                                   # does not raise
    assert warned and str(f) in warned[0][1]
    assert opened == [f, tmp_path]


# ----------------------------------------------------------------------------- A7
def test_a7_connection_closed_when_the_run_fails(monkeypatch):
    r = IARunner([], te.CONFIG)
    seen = {}

    def boom(self):
        self.con = seen["con"] = duckdb.connect()
        raise RuntimeError("failed half way")

    monkeypatch.setattr(IARunner, "_run", boom)
    with pytest.raises(RuntimeError):
        r.run()
    assert r.con is None
    with pytest.raises(duckdb.Error):
        seen["con"].execute("select 1")


# ----------------------------------------------------------------------------- A8
def test_a8_user_guide_has_no_control_characters():
    t = (APP / "HOW TO USE.txt").read_bytes().decode("utf-8", errors="replace")
    assert "\x08" not in t and "bills_report\\booking_formats.yaml" in t


# ----------------------------------------------------------------------------- B3
def _tdate():
    src = (APP / "bills_report" / "billreport.py").read_text(encoding="utf-8")
    fn = next(n for n in ast.parse(src).body if isinstance(n, ast.FunctionDef) and n.name == "tdate")
    ns = {"pd": pd}
    exec(compile(ast.Module([fn], []), "billreport", "exec"), ns)
    return ns["tdate"]


def test_b3_dates_with_two_or_four_digit_years():
    tdate = _tdate()
    want = pd.Timestamp(2026, 8, 5)
    assert tdate("5-Aug-26") == tdate("05-Aug-2026") == tdate("2026-08-05") == tdate("05/08/2026") == want
    s = tdate(pd.Series(["1-Mar-2025", "", None]), errors="coerce")
    assert s.iat[0] == pd.Timestamp(2025, 3, 1) and s.iloc[1:].isna().all()
    assert pd.isna(tdate("?", errors="coerce"))


# ----------------------------------------------------------------------------- B9
def test_b9_read_only_place_falls_back_to_documents(tmp_path, monkeypatch):
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path / "home"))
    blocker = tmp_path / "a file"
    blocker.write_text("x")
    got = writable_root(blocker / "out")                       # cannot make a folder inside a file
    assert got == tmp_path / "home" / "Documents" / "TB Builder Output" and got.is_dir()
    ok = tmp_path / "fine"
    assert writable_root(ok) == ok and not list(ok.iterdir())  # the test folder is removed


def test_b9_log_error_falls_back(tmp_path, monkeypatch):
    import app
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path / "home"))
    blocker = tmp_path / "a file"
    blocker.write_text("x")
    monkeypatch.setattr(app, "APP_DIR", blocker / "app")
    app.log_error("boom")
    assert "boom" in (tmp_path / "home" / "Documents" / "TB Builder Output" / "app_error.log").read_text(encoding="utf-8")


# ----------------------------------------------------------------------------- B11
def test_b11_broken_population_sql_is_reported(tmp_path):
    cfg = tmp_path / "cfg"
    shutil.copytree(CFG, cfg)
    ck = pd.read_csv(cfg / "checks.csv", dtype=str, keep_default_na=False)
    i = ck.index[ck.population_sql.str.strip() != ""][0]
    ck.loc[i, "population_sql"] = "select count(*) from no_such_table"
    ck.to_csv(cfg / "checks.csv", index=False)
    res = IARunner([ti.make(tmp_path)], te.CONFIG, out_root=tmp_path / "out", cfg_dir=cfg).run()
    c = _status(res, "6. Audit checks run")
    assert c.status == "WARN" and f"{ck.check_id[i]}: population_sql in checks.csv failed" in c.detail
