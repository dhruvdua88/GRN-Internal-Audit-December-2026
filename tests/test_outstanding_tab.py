"""Outstanding tab: bills exports (+ ledger.parquet) -> statement with a reconciliation to the books."""
import datetime as dt
import json
import sys
from pathlib import Path

import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from outstanding_report import OSRunner, expand_paths, inspect_file  # noqa: E402
from tally_engine import LEDGER_SCHEMA  # noqa: E402

G1 = "2aea17d5-b099-4821-b5a0-aa7a9b54e4a2-00000001"
G2 = "2aea17d5-b099-4821-b5a0-aa7a9b54e4a2-00000002"


def hist_row(date, vtype, no, guid, led, btype, ref, amt, narr="narr"):
    return (f'"{date}","{vtype}","{no}","","{narr}","{guid}","{led}","{btype}","{ref}",{amt},{amt},"",{amt},'
            '"","","","","","","","",')


def ctl(rows, total, from_, to_):
    return (f'"CONTROL","Rows",{rows},"Total",{total},"Scope","G","From","{from_}","To","{to_}",'
            '"Company","Test Co","Layout","bills v7",')


def write(p, lines):
    p.write_text("\r\n".join(lines) + "\r\n", encoding="utf-16", newline="")
    return p


def make(tmp, closing_l1=700, with_books=True):
    d = tmp / "exports"
    d.mkdir()
    write(d / "Creditors bill history 1-Apr-26 to 5-Aug-26.txt",
          [hist_row("1-Aug-26", "Purchase", "1", G1, "L1", "New Ref", "B1", 1000),
           hist_row("2-Aug-26", "Payment", "2", G2, "L1", "Agst Ref", "B1", -400),
           hist_row("2-Aug-26", "Payment", "2", G2, "L1", "Agst Ref", "B0", -50),
           ctl(3, 550, "1-Apr-26", "5-Aug-26")])
    write(d / "Creditors opening bills 1-Aug-26 to 5-Aug-26.txt",
          ['"Creditor","L1","G","B0","1-Mar-26","",150,150,150,150,', ctl(1, 150, "1-Aug-26", "5-Aug-26")])
    write(d / "Creditors open bills 1-Aug-26 to 5-Aug-26.txt",
          ['"Creditor","L1","G","B1","1-Aug-26","",1000,600,600,1000,',
           '"Creditor","L1","G","B0","1-Mar-26","",150,100,100,150,', ctl(2, 700, "1-Aug-26", "5-Aug-26")])
    if with_books:
        tb = tmp / "TB Output - Test - 01-Apr-2026 to 05-Aug-2026" / "parquet"
        tb.mkdir(parents=True)
        rows = [dict(source_file="x", period_from=dt.date(2026, 4, 1), ledger="L1", parent_group="G",
                     primary_group="Sundry Creditors", currency="", bill_wise="Yes", opening=150.0,
                     tally_col7=float(closing_l1), tally_col8=None, tally_col9=None, tally_col10=None,
                     tally_col11=None, ledger_guid="g", closing_forex=None, opening_forex=None)]
        pq.write_table(pa.Table.from_pylist(rows, schema=LEDGER_SCHEMA), tb / "ledger.parquet")
    return d


def test_files_are_recognised(tmp_path):
    d = make(tmp_path)
    roles = {inspect_file(p).role for p in expand_paths([d, tmp_path / "TB Output - Test - 01-Apr-2026 to 05-Aug-2026"])}
    assert roles == {"history", "opening", "open", "ledger_parquet"}


def test_statement_reconciles_to_books(tmp_path):
    d = make(tmp_path)
    fs = [inspect_file(p) for p in expand_paths([d, tmp_path / "TB Output - Test - 01-Apr-2026 to 05-Aug-2026"])]
    r = OSRunner(fs, "INR").run()
    assert r.status == "PASS", [(c.title, c.status, c.detail) for c in r.checks]
    rec = pd.read_excel(r.excel, "Reconciliation").set_index("Ledger")
    assert rec.loc["L1", "I. Balance per books (ledger closing)"] == 700
    assert rec.loc["L1", "J. Difference unexplained (I - H): must be nil"] == 0
    assert rec.loc["TOTAL", "Result"] == "Agreed"
    for s in ("Party Ageing", "Open Bills", "Schedule III Ageing"):
        assert s in pd.ExcelFile(r.excel).sheet_names


def test_unexplained_difference_is_shown(tmp_path):
    d = make(tmp_path, closing_l1=725)
    fs = [inspect_file(p) for p in expand_paths([d, tmp_path / "TB Output - Test - 01-Apr-2026 to 05-Aug-2026"])]
    r = OSRunner(fs, "INR").run()
    rec = next(c for c in r.checks if c.title == "Reconciliation to books")
    assert r.status == "WARN" and rec.status == "WARN" and "unexplained 25.00" in rec.detail


def test_without_books_gives_the_statement_only(tmp_path):
    d = make(tmp_path, with_books=False)
    r = OSRunner([inspect_file(p) for p in expand_paths([d])], "INR").run()
    assert r.excel and r.excel.exists() and r.status == "PASS"
    assert next(c for c in r.checks if c.title == "Reconciliation to books").status == "INFO"
    rec = pd.read_excel(r.excel, "Reconciliation")
    assert "J. Difference unexplained (I - H): must be nil" not in rec.columns


def test_no_history_fails_and_leaves_no_folder(tmp_path):
    d = make(tmp_path, with_books=False)
    (d / "Creditors bill history 1-Apr-26 to 5-Aug-26.txt").unlink()
    r = OSRunner([inspect_file(p) for p in expand_paths([d])], "INR").run()
    assert r.status == "FAIL" and not any(p.name.startswith("Outstanding") for p in d.iterdir())
