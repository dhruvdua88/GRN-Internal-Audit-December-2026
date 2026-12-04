"""Tests for the Internal Audit tab engine (ia_report.py).

Synthetic tests build the three Parquet files in a temp folder; the golden test runs the real DMC output folder when present.
Run:  .venv\\Scripts\\python -m pytest -q tests/test_ia_report.py
"""
import json
import re
import sys
from datetime import date
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

APP = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(APP))
from ia_report import IARunner, file_dates, load_checks, parse_date  # noqa: E402

CONFIG = APP / "subsidiaries.yaml"
DMC = "59b9cb5c-0f2d-44f7-b12d-6a2dfb6d7be6"
REAL = Path(r"C:/Program Files/TallyPrimeEditLog/TB Output - DMC - 01-Sep-2026 to 02-Sep-2026")

LEDGERS = [("SALES WEB ONLINE", "Sales Accounts", "Sales Accounts"), ("PURCHASE ONLINE", "Purchase Accounts", "Purchase Accounts"),
           ("Agent A", "Overseas Parties", "Sundry Debtors"), ("Hotel Supplier", "Suppliers", "Sundry Creditors"),
           ("Round Off", "Indirect Expenses", "Indirect Expenses"), ("Office Rent", "Indirect Expenses", "Indirect Expenses"),
           ("Bank", "Bank Accounts", "Bank Accounts"), ("Agent B", "Overseas Parties", "Sundry Debtors"),
           ("Staff Advance - Ravi", "Loans & Advances (Asset)", "Loans & Advances (Asset)"),
           ("SUSPENSE ACCOUNT", "Sundry Debtors", "Sundry Debtors"), ("SHORT & EXCESS", "Indirect Expenses", "Indirect Expenses")]


def line(n, d, vt, vno, party, narr, ledger, amt, line_no, co=DMC):
    return dict(source_file="Daybook.txt", period_from=date(2026, 9, 1), voucher_date=d, voucher_type=vt, voucher_no=vno,
                reference=vno, party=party, narration=narr, voucher_guid=f"{co}-{n:08x}", ledger=ledger,
                dr_cr="Dr" if amt < 0 else "Cr", debit=-amt if amt < 0 else None, credit=amt if amt > 0 else None,
                amount=amt, fc_currency=None, fc_amount=amt, line_no=line_no)


def make(tmp: Path, co=DMC, drop=None, unbalanced=False, extra=False):
    d1, d2 = date(2026, 9, 1), date(2026, 9, 2)
    rows, k = [], 0

    def v(n, d, vt, vno, party, narr, legs):
        nonlocal k
        for led, amt in legs:
            k += 1
            rows.append(line(n, d, vt, vno, party, narr, led, amt, k, co))

    # booking 1: sale and purchase (normal)
    v(1, d1, "Online Booking", "INV2627DMCC/101", "Agent A", "INV2627DMCC/101 Mr.X 07-SEP-2026 09-SEP-2026 GRN-2609-1001 ABC123",
      [("Agent A", -1000.0), ("SALES WEB ONLINE", 1000.0)])
    v(2, d1, "Online Purchase", "PUR/1", "Hotel Supplier", "INV2627DMCC/101 PUR/1 Mr.X 07-SEP-2026 09-SEP-2026 GRN-2609-1001 ABC123",
      [("PURCHASE ONLINE", -900.0), ("Hotel Supplier", 900.0)])
    # booking 2: billed, no supplier (BC1)
    v(3, d1, "Online Booking", "INV2627DMCC/102", "Agent A", "INV2627DMCC/102 Mr.Y 10-SEP-2026 12-SEP-2026 GRN-2609-1002 XYZ999",
      [("Agent A", -500.0), ("SALES WEB ONLINE", 500.0)])
    # invoices 103/104 exist, 105 missing, 106 present -> NS1 needs 4 numbers in the series
    for n, no in ((4, 103), (5, 104), (6, 106)):
        v(n, d2, "Online Booking", f"INV2627DMCC/{no}", "Agent B", f"INV2627DMCC/{no} Mr.Z 10-SEP-2026 GRN-2609-{1000 + no}",
          [("Agent B", -50.0), ("SALES WEB ONLINE", 50.0)])
        v(100 + n, d2, "Online Purchase", f"PUR/{no}", "Hotel Supplier", f"INV2627DMCC/{no} Mr.Z 10-SEP-2026 GRN-2609-{1000 + no}",
          [("PURCHASE ONLINE", -45.0), ("Hotel Supplier", 45.0)])
    # booking 3: stay date written "10-Aug-28" (the INTL style), two years ahead -> SD1 on the sale and on the purchase
    v(9, d1, "Online Booking", "INV/26-27/INTL/000201", "Agent A", "INV/26-27/INTL/000201,Mr Q,10-Aug-28,14-Aug-28,X1,GRN-202609-5001",
      [("Agent A", -200.0), ("SALES WEB ONLINE", 200.0)])
    v(10, d1, "Online Purchase", "X1", "Hotel Supplier", "INV/26-27/INTL/000201,Mr Q,10-Aug-28,14-Aug-28,X1,GRN-202609-5001",
      [("PURCHASE ONLINE", -180.0), ("Hotel Supplier", 180.0)])
    # two small short & excess entries, together under the listing limit (AED 20) -> OT1 must not report them
    v(11, d2, "Journal", "J3", "", "difference on receipt", [("SHORT & EXCESS", -6.0), ("Bank", 6.0)])
    v(12, d2, "Journal", "J4", "", "difference on receipt 2", [("SHORT & EXCESS", 2.0), ("Bank", -2.0)])
    # journal with no narration (JV2)
    v(7, d2, "Journal", "J1", "", "", [("Office Rent", -300.0), ("Bank", 300.0 if not unbalanced else 299.0)])
    # staff advance journal with no narration: must be left out of every check
    v(8, d2, "Journal", "J2", "", "", [("Staff Advance - Ravi", -100.0), ("Bank", 100.0)])
    led = list(LEDGERS)
    if extra:   # meeting 04-Dec-2026 cases
        # a journal quoting booking 2 (BC1 trail)
        v(20, d2, "Journal", "J7", "", "supplier cost for GRN-2609-1002 paid by card", [("Office Rent", -10.0), ("Bank", 10.0)])
        # a nil journal with no narration: JV2 would list it; it goes to the Zero-value items sheet instead
        v(21, d2, "Journal", "J5", "", "", [("Office Rent", 0.0), ("Bank", 0.0)])
        # one bank receipt entered twice (DP1)
        bn = "02 Sep 2026\t02 Sep 2026\t033CMDB262450001\tCheque Deposit INSTRUMENT AMOUNT006602\t+75.00"
        v(22, d2, "Receipt", "R1", "Agent A", bn, [("Bank", -75.0), ("Agent A", 75.0)])
        v(23, d2, "Receipt", "R2", "Agent A", bn, [("Bank", -75.0), ("Agent A", 75.0)])
        # the same supplier opened twice (SN1)
        led.append(("HOTEL SUPPLIER LLC", "Suppliers", "Sundry Creditors"))
    db = pd.DataFrame(rows)
    lg = pd.DataFrame([dict(source_file="TrialBal.txt", period_from=d1, ledger=n, parent_group=p, primary_group=g, currency="AED",
                            bill_wise="No", opening=0.0, tally_col7=None, tally_col8=None, tally_col9=None, tally_col10=None,
                            tally_col11=None, ledger_guid=f"{co}-{i:08x}") for i, (n, p, g) in enumerate(led)])
    mv = db.groupby("ledger").agg(debit=("debit", "sum"), credit=("credit", "sum"), lines=("ledger", "size")).reset_index()
    tb = pd.DataFrame([dict(nature="Balance Sheet", primary_group=g, parent_group=p, ledger=n) for n, p, g in led]).merge(mv, on="ledger", how="left")
    tb[["debit", "credit"]] = tb[["debit", "credit"]].fillna(0.0)
    tb["lines"] = tb["lines"].fillna(0).astype("int64")
    tb["opening_dr"] = 0.0
    tb["opening_cr"] = 0.0
    # Agent B closes in credit by 2,000 (customer in credit -> BS1): opening credit balance
    tb.loc[tb.ledger == "Agent B", "opening_cr"] = 2150.0
    # a balance parked on suspense before the period (BS2); it is under the BS1 limit and is left out of BS1 anyway
    tb.loc[tb.ledger == "SUSPENSE ACCOUNT", "opening_cr"] = 300.0
    tb.loc[tb.ledger == "Bank", "opening_dr"] = 2450.0
    net = tb.opening_dr - tb.opening_cr + tb.debit - tb.credit
    tb["closing_dr"] = net.clip(lower=0)
    tb["closing_cr"] = (-net).clip(lower=0)
    out = tmp / "TB Output - DMC" / "parquet"
    out.mkdir(parents=True)
    for name, df in (("daybook", db), ("ledger", lg), ("trial_balance", tb)):
        if name != drop:
            df.to_parquet(out / f"{name}.parquet")
    return out.parent


def run(folder, tmp):
    return IARunner([folder], CONFIG, out_root=tmp / "out").run()


def sheet_ids(xl):
    return {n.split(" ")[0] for n in openpyxl.load_workbook(xl, read_only=True).sheetnames if n[:1] == "F" and n[1:3].isdigit()}


def test_catalogue_and_sql_line_up():
    view, checks = load_checks()
    ids = [c.cid for c in checks]
    assert len(ids) == len(set(ids))
    assert all(c.sql or c.t("not_covered") for c in checks), "every check needs a query or a reason it is not covered"
    guide = json.loads((APP / "ia_config" / "check_guide.json").read_text(encoding="utf-8"))
    missing = [c.cid for c in checks if c.sql and c.cid not in guide]
    assert not missing, f"checks with no teaching guide: {missing}"
    for k, g in guide.items():
        if not k.startswith("_"):
            assert g["puzzle"] and g["rule"] and len(g["ladder"]) >= 2 and len(g["quiz"]) == 2, k
            assert all(len(x) == 2 for x in g["ladder"] + g["quiz"] + [g["innocent"]]) and len(g["example"]) == 3, k


def test_report_built_with_expected_findings(tmp_path):
    res = run(make(tmp_path), tmp_path)
    assert res.status in ("PASS", "WARN"), [(c.title, c.detail) for c in res.checks]
    assert res.excel.exists() and res.bid_excel.exists()
    refs = {c.title: c for c in res.checks}
    assert "Checks that could not run" not in refs["6. Audit checks run"].detail
    wb = openpyxl.load_workbook(res.excel)
    names = wb.sheetnames
    assert names[:8] == ["How to read this", "Top findings", "Summary", "Findings", "Management responses", "How each check works",
                         "Understand each check", "Tested - nothing found"]
    found = {n.split(" ", 1)[1] for n in names if re.match(r"^F\d\d ", n)}
    gu = wb["Understand each check"]
    text = [str(gu.cell(r, 1).value or "") + " " + str(gu.cell(r, 2).value or "") for r in range(1, gu.max_row + 1)]
    assert not any(re.search(r"\{[a-z_]+\}", t) for t in text), "every limit placeholder is filled"
    answers = [r for r in range(1, gu.max_row + 1) if gu.cell(r, 1).value == "Answer"]
    assert answers and all(gu.row_dimensions[r].hidden for r in answers), "answers start folded away"
    assert any(str(gu.cell(r, 1).value) == "From this period" for r in range(1, gu.max_row + 1))
    assert any("Billed-no supplier" in n for n in found)          # BC1
    assert any("no narration" in n.lower() for n in found)        # JV2
    assert any("Missing numbers" in n for n in found)             # NS1
    assert any("wrong side" in n for n in found)                  # BS1
    assert any("Suspense and test" in n for n in found)           # BS2: balance parked on a holding account
    assert not any("Test-suspense" in n for n in found), "OT1: small entries under the listing limit in total are not a finding"
    bs1 = wb[[n for n in names if "wrong side" in n][0]]
    assert [bs1.cell(r, 5).value for r in range(13, bs1.max_row + 1)] == ["Agent B"], "the suspense account is on BS2 only"
    assert bs1.cell(13, 3).value == "Balance: customer in credit"
    sd1 = wb[[n for n in names if "Stay dates" in n][0]]          # SD1 reads the "10-Aug-28" date style
    assert {sd1.cell(r, 4).value for r in range(13, sd1.max_row + 1)} == {"INV/26-27/INTL/000201", "X1"}
    assert "Check-in 10-08-2028" in sd1.cell(13, 10).value
    top = wb["Top findings"]
    ttext = " ".join(str(c.value) for row in top.iter_rows() for c in row if c.value is not None)
    assert "holds no month-end" in ttext and "n/a (balance)" in ttext and "Not a money item" in ttext
    rows_ = {str(top.cell(r, 2).value): r for r in range(1, top.max_row + 1)}
    sec4 = next(r for r in range(1, top.max_row + 1) if str(top.cell(r, 1).value).startswith("4. "))
    assert rows_["Missing numbers"] < sec4, "a Medium finding with no amounts (NS1) goes in Top findings"
    sm = wb["Summary"]
    assert any(sm.cell(r, 3).value and "number" in str(sm.cell(r, 3).value).lower() and sm.cell(r, 9).value == "Top findings"
               for r in range(1, sm.max_row + 1))
    nf = wb["Tested - nothing found"]
    ntext = [str(nf.cell(r, 6).value) for r in range(1, nf.max_row + 1) if nf.cell(r, 1).value in ("F10", "F13")]
    assert len(ntext) == 2 and all(t.startswith("Nothing to test") for t in ntext), "month-end checks say so when the period has no month-end"
    for w_ in wb.worksheets:
        for row in w_.iter_rows():
            for c in row:
                assert not (isinstance(c.value, str) and c.value.startswith("#")), f"{w_.title}!{c.coordinate}"
    jv2 = wb[[n for n in names if "no narration" in n.lower()][0]]
    vnos = [jv2.cell(r, 4).value for r in range(13, jv2.max_row + 1)]
    assert vnos == ["J1"], "the staff advance journal must be left out"
    bc1 = wb[[n for n in names if "Billed-no supplier" in n][0]]
    assert bc1.cell(13, 7).value == "GRN-2609-1002" and bc1.cell(13, 8).value == 500.0
    bid = openpyxl.load_workbook(res.bid_excel, read_only=True)
    assert bid.sheetnames == ["How to read this", "Summary", "Bookings", "Loss-making bookings", "By customer", "By supplier", "Not linked to booking"]


def test_missing_numbers_keep_their_leading_zeros(tmp_path):
    import duckdb
    view, checks = load_checks()
    con = duckdb.connect()
    con.execute("create table v_vouchers as select * from (values "
                + ", ".join(f"('Hotel-CN', 'CREDIT_NOTE', 'CN/26-27/INTL/{n:06d}')" for n in (3043, 3044, 3047, 3048)) + ") t(vtype, vclass, vno)")
    con.execute("create macro padn(n, w) as lpad(n::varchar, greatest(w, length(n::varchar))::int, '0')")
    df = con.execute({c.cid: c for c in checks}["NS1"].sql).df()
    assert list(df.iloc[:, 2]) == ["CN/26-27/INTL/003045 to CN/26-27/INTL/003046"]


def test_missing_file_fails(tmp_path):
    res = run(make(tmp_path, drop="trial_balance"), tmp_path)
    assert res.status == "FAIL" and res.excel is None
    assert "Trial balance" in res.checks[0].detail


def test_unbalanced_daybook_fails(tmp_path):
    res = run(make(tmp_path, unbalanced=True), tmp_path)
    assert res.status == "FAIL" and res.excel is None


def test_unknown_company_uses_defaults(tmp_path):
    res = run(make(tmp_path, co="11111111-2222-3333-4444-555555555555"), tmp_path)
    assert res.status == "WARN" and res.excel.exists()
    assert "default limits" in res.checks[1].detail


@pytest.mark.skipif(not REAL.exists(), reason="real DMC output folder not present")
def test_real_dmc_folder(tmp_path):
    res = run(REAL, tmp_path)
    assert res.status in ("PASS", "WARN")
    assert "could not run" not in res.checks[-1].detail.lower()
    assert res.findings >= 5


def test_parse_date_and_file_months(tmp_path):
    for s in ("05-Sep-2026", "05-09-2026", "05/09/2026", "2026-09-05", "05-Sep-26"):
        assert parse_date(s) == date(2026, 9, 5), s
    assert parse_date("") is None
    with pytest.raises(ValueError):
        parse_date("31-31-2026")
    a, b, months = file_dates([make(tmp_path)])
    assert (a, b) == (date(2026, 9, 1), date(2026, 9, 2))
    assert months == [("Sep-2026", date(2026, 9, 1), date(2026, 9, 2))], "a month is cut to the dates the file holds"


def _items(res, word):
    wb = openpyxl.load_workbook(res.excel)
    n = [s for s in wb.sheetnames if word.lower() in s.lower()]
    return [] if not n else [[wb[n[0]].cell(r, c).value for c in (4, 5, 10)] for r in range(13, wb[n[0]].max_row + 1)]


def test_date_range_narrows_the_audit(tmp_path):
    folder = make(tmp_path)
    day2 = IARunner([folder], CONFIG, out_root=tmp_path / "o2", date_from="02-Sep-2026", date_to="02-09-2026").run()
    assert day2.status in ("PASS", "WARN") and (day2.period_from, day2.period_to) == (date(2026, 9, 2), date(2026, 9, 2))
    assert "02-Sep-2026 to 02-Sep-2026" in day2.excel.name
    assert "chosen from files that hold 01-Sep-2026 to 02-Sep-2026" in day2.checks[1].detail
    assert not _items(day2, "Billed-no supplier"), "booking 2 is dated 1 Sep, outside the chosen day"
    assert [x[0] for x in _items(day2, "no narration")] == ["J1"]
    bs = {x[1]: x[2] for x in _items(day2, "wrong side")}
    assert "Customer in credit by 2000" in bs["Agent B"], "closing balance as at 2 Sep"
    day1 = IARunner([folder], CONFIG, out_root=tmp_path / "o1", date_to="01-Sep-2026").run()
    assert day1.period_to == date(2026, 9, 1)
    assert [x[0] for x in _items(day1, "Billed-no supplier")] == ["GRN-2609-1002"]
    assert not _items(day1, "no narration")
    bs = {x[1]: x[2] for x in _items(day1, "wrong side")}
    assert "Customer in credit by 2150" in bs["Agent B"] and "No movement in the period" in bs["Agent B"], "balance as at 1 Sep"


def test_date_range_outside_the_file_fails(tmp_path):
    res = IARunner([make(tmp_path)], CONFIG, out_root=tmp_path / "o", date_from="01-Oct-2026").run()
    assert res.status == "FAIL" and res.excel is None and "files hold 01-Sep-2026 to 02-Sep-2026" in res.checks[1].detail


def _sheet(wb, word):
    return wb[[n for n in wb.sheetnames if word.lower() in n.lower()][0]]


def test_meeting_changes_04_dec_2026(tmp_path):
    """BID / supplier reference on every item, response tracker, zero-value appendix, booking trail, DP1 and SN1."""
    res = run(make(tmp_path, extra=True), tmp_path)
    assert res.status in ("PASS", "WARN"), [(c.title, c.detail) for c in res.checks]
    wb = openpyxl.load_workbook(res.excel)
    bc1 = _sheet(wb, "Billed-no supplier")
    head = [bc1.cell(12, j).value for j in range(1, 20)]
    assert head[10:] == ["BID", "Supplier booking ref", "Classification", "Owner", "Management response", "Evidence / reference",
                         "Status", "Carried forward from", "Item key"]
    assert bc1.cell(13, 11).value == "(missing)" and bc1.cell(13, 12).value == "(missing)", "booking 2 has no BID and no supplier"
    assert bc1.cell(13, 19).value and "TRAIL" in bc1.cell(13, 10).value and "J7" in bc1.cell(13, 10).value
    assert {str(dv.sqref) for dv in bc1.data_validations.dataValidation} == {"M13", "Q13"}
    jv2 = _sheet(wb, "no narration")
    assert [jv2.cell(r, 4).value for r in range(13, jv2.max_row + 1)] == ["J1"], "the nil journal J5 left the finding"
    z = wb["Zero-value items"]
    assert [z.cell(r, 5).value for r in range(6, z.max_row + 1)] == ["J5"]
    dp = _sheet(wb, "Same bank-card")
    assert [dp.cell(r, 4).value for r in range(13, dp.max_row + 1)] == ["R1", "R2"] and dp.cell(13, 8).value is None
    assert dp.cell(14, 8).value == 75.0 and "033CMDB262450001" in dp.cell(14, 10).value
    sn = _sheet(wb, "Repeated party")
    assert {sn.cell(r, 5).value for r in range(13, sn.max_row + 1)} == {"Hotel Supplier", "HOTEL SUPPLIER LLC"}
    mr = wb["Management responses"]
    assert mr.cell(5, 5).value == "Not yet classified" and mr.cell(6, 1).value
    fd = wb["Findings"]
    assert fd.cell(4, 12).value.startswith("Examples") and fd.cell(5, 12).value
    bw = openpyxl.load_workbook(res.bid_excel)
    bk = bw["Bookings"]
    assert bk.cell(3, 2).value.startswith("=COUNTA(") and bk.cell(4, 11).value.startswith("=SUBTOTAL(109,"), "total rows written"
    assert [bk.cell(6, j).value for j in (18, 19, 27)] == ["BID", "GRN", "Source vouchers"]
    keys = {bk.cell(r, 1).value: r for r in range(7, bk.max_row + 1)}
    r2 = keys["GRN-2609-1002"]
    assert bk.cell(r2, 11).value == 500.0 and bk.cell(r2, 18).value == "(missing)" and bk.cell(r2, 22).value == 500.0
    assert bk.cell(r2, 4).value.date() == date(2026, 9, 1) and "INV2627DMCC/102" in bk.cell(r2, 27).value
    assert bw["Summary"].cell(15, 2).value == "=ROUND(B14-'Loss-making bookings'!O3,2)"
    assert bw["Not linked to booking"].cell(3, 4).value.startswith("=SUM(")


def test_responses_carried_forward(tmp_path):
    folder = make(tmp_path, extra=True)
    first = IARunner([folder], CONFIG, out_root=tmp_path / "m1").run()
    wb = openpyxl.load_workbook(first.excel)
    bc1, jv2 = _sheet(wb, "Billed-no supplier"), _sheet(wb, "no narration")
    for ws, (cl, resp, st) in ((bc1, ("Timing difference", "supplier bill due next month", "Open")),
                               (jv2, ("Genuine issue", "narration added in Tally", "Closed"))):
        ws.cell(13, 13).value, ws.cell(13, 15).value, ws.cell(13, 17).value = cl, resp, st
    prev = tmp_path / "previous.xlsx"
    wb.save(prev)
    nxt = IARunner([folder], CONFIG, out_root=tmp_path / "m2", date_from="02-Sep-2026", prev_report=prev).run()
    assert nxt.status in ("PASS", "WARN")
    wb2 = openpyxl.load_workbook(nxt.excel)
    j = _sheet(wb2, "no narration")
    assert (j.cell(13, 13).value, j.cell(13, 15).value, j.cell(13, 17).value) == ("Genuine issue", "narration added in Tally", "Closed")
    assert j.cell(13, 18).value, "carried forward from the previous report"
    cf = wb2["Carried forward"]
    rows = [[cf.cell(r, c).value for c in (7, 10, 12, 14)] for r in range(6, cf.max_row + 1)]
    assert rows == [["GRN-2609-1002", "Timing difference", "supplier bill due next month", "Open"]], "BC1 is dated 1 Sep: not in this report"
