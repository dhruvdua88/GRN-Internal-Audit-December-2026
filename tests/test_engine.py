"""Tests for the Tally TB engine.

Run:  .venv\\Scripts\\python -m pytest -q          (fast edge-case tests + real-data golden tests)
Golden tests are skipped automatically if the real export folders are not present.
"""
import sys
from pathlib import Path

import pandas as pd
import pytest

APP = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(APP))
from tally_engine import Runner, detect  # noqa: E402

CONFIG = APP / "subsidiaries.yaml"
CO = "11111111-2222-3333-4444-555555555555"
CO2 = "99999999-2222-3333-4444-555555555555"
DATA = APP.parent / "26.11.2026"


# ----------------------------------------------------------------------------- fixture builders
def g(n, co=CO):
    return f"{co}-{n:08x}"


def dline(d, vno, party, narr, guid, ledger, amt, line_no, fc=None):
    drcr = "Dr" if amt < 0 else "Cr"
    dr = f"{-amt:.2f}" if amt < 0 else ""
    cr = f"{amt:.2f}" if amt > 0 else ""
    return (f'"{d}","Journal","{vno}","","{party}","{narr}","{guid}","{ledger}","{drcr}",{dr},{cr},'
            f'{amt:.2f},{fc if fc else f"{amt:.2f}"},{line_no},')


def write_daybook(path, records, from_="1-Apr-26", tamper_lines=0, co=CO):
    """records: one string per day book line (may contain newlines inside the narration)."""
    import re
    dr = sum(float(m.group(1) or 0) for r in records for m in [re.search(r'"(?:Dr|Cr)",([^,]*),', r)])
    n = len(records) + tamper_lines
    body = list(records) + [
        f'"CONTROL","Vouchers",0,"Lines",{n},"Dr total",{dr:.2f},"Cr total",{dr:.2f},"From","{from_}","To","",']
    path.write_text("\r\n".join(body) + "\r\n", encoding="utf-16", newline="")
    return path


def write_ledgers(path, rows, from_="1-Apr-26", co=CO):
    body = []
    for i, (name, parent, primary, opening) in enumerate(rows):
        o = "" if opening is None else f"{opening:.2f}"
        body.append(f'"{name}","{parent}","{primary}","","Yes",{o},,,,,,"{g(9000 + i, co)}",')
    body.append(f'"CONTROL","Ledgers",{len(rows)},"From","{from_}","To","",')
    path.write_text("\r\n".join(body) + "\r\n", encoding="utf-16", newline="")
    return path


LEDGERS = [("Bank", "Bank Accounts", "Bank Accounts", -1000.0),
           ('TA "HO" LTD - Odessa', "Overseas Parties", "Sundry Debtors", None),
           ("Agoda - Usd", "Creditors", "Sundry Creditors", 1000.0),
           ("Sales", "Sales Accounts", "Sales Accounts", None),
           ("Weird\x01Group Ledger", "Misc\x02", "Current Liabilities", None)]


def q1_records():
    q1 = [
        dline("1-Apr-26", "1", "x", 'Multi\nline "quoted" narration, with commas', g(1), 'TA "HO" LTD - Odessa', -500, 1),
        dline("1-Apr-26", "1", "x", 'Multi\nline "quoted" narration, with commas', g(1), "Sales", 500, 2),
        dline("2-Apr-26", "2", "y", "receipt", g(2), "Bank", -500, 3),
        dline("2-Apr-26", "2", "y", "receipt", g(2), 'TA "HO" LTD - Odessa', 500, 4),
        dline("3-Apr-26", "3", "z", "pay agoda", g(3), "Agoda USD", -200, 5, fc="-UUSD 54.46"),
        dline("3-Apr-26", "3", "z", "pay agoda", g(3), "Bank", 200, 6),
        dline("3-Apr-26", "3", "z", "pay agoda", g(3), "Weird\x01Group Ledger", 0, 7).replace(",0.00,0.00,7,", ",,,7,"),
    ]
    return q1


def good_set(tmp_path):
    q1 = q1_records()
    q2 = [dline("1-Jul-26", "4", "w", "sale", g(4), "Bank", -100, 1),
          dline("1-Jul-26", "4", "w", "sale", g(4), "Sales", 100, 2)]
    f = [write_daybook(tmp_path / "db_q1.txt", q1),
         write_daybook(tmp_path / "db_q2.txt", q2, from_="1-Jul-26"),
         write_ledgers(tmp_path / "led_q1.txt", LEDGERS),
         write_ledgers(tmp_path / "led_q2.txt",
                       [("Bank", "Bank Accounts", "Bank Accounts", -1300.0),
                        ('TA "HO" LTD - Odessa', "Overseas Parties", "Sundry Debtors", None),
                        ("Agoda - Usd", "Creditors", "Sundry Creditors", 800.0),
                        ("Sales", "Sales Accounts", "Sales Accounts", None),
                        ("Weird\x01Group Ledger", "Misc\x02", "Current Liabilities", None)], from_="1-Jul-26")]
    return f


def run(files, tmp_path):
    return Runner(files, CONFIG, out_root=tmp_path / "out").run()


def status(res, title_start):
    return next(c.status for c in res.checks if c.title.startswith(title_start))


# ----------------------------------------------------------------------------- edge cases
def test_detect(tmp_path):
    f = good_set(tmp_path)
    d = detect(f[0])
    assert (d.kind, d.company_id, str(d.from_date), d.footer_count) == ("daybook", CO, "2026-04-01", 7)
    assert detect(f[2]).kind == "ledger"


def test_good_set_builds_balanced_tb(tmp_path):
    res = run(good_set(tmp_path), tmp_path)
    assert res.status in ("PASS", "WARN"), [(c.title, c.status, c.detail) for c in res.checks]
    assert status(res, "Day books match") == "PASS"
    assert status(res, "Trial balance agrees") == "PASS"
    assert status(res, "Balances roll forward") == "PASS"
    tb = pd.read_parquet(res.out_dir / "parquet" / "trial_balance.parquet").set_index("ledger")
    assert tb.loc["Bank", "closing_dr"] == pytest.approx(1000 + 500 - 200 + 100)
    assert tb.loc["Agoda - Usd", "closing_cr"] == pytest.approx(800)          # renamed ledger matched
    assert tb.loc["Sales", "closing_cr"] == pytest.approx(600)
    assert 'TA "HO" LTD - Odessa' in tb.index                                  # quotes in name kept
    assert tb.closing_dr.sum() == pytest.approx(tb.closing_cr.sum())
    assert res.excel.exists()


def test_line_count_mismatch_fails(tmp_path):
    f = good_set(tmp_path)
    write_daybook(tmp_path / "db_q1.txt", q1_records(), tamper_lines=1)
    res = run(f, tmp_path)
    assert res.status == "FAIL" and status(res, "Day books match") == "FAIL"
    assert not list((tmp_path / "out").glob("*/parquet"))                      # no TB data left behind


def test_mixed_companies_fail(tmp_path):
    f = good_set(tmp_path)
    other = write_ledgers(tmp_path / "other.txt", LEDGERS, co=CO2)
    res = run(f + [other], tmp_path)
    assert status(res, "All files from one company") == "FAIL"


def test_missing_opening_ledger_fails(tmp_path):
    f = good_set(tmp_path)
    res = run([f[0], f[1], f[3]], tmp_path)
    assert status(res, "Opening balances available") == "FAIL"


def test_same_daybook_twice_fails(tmp_path):
    f = good_set(tmp_path)
    copy = tmp_path / "copy_q1.txt"
    copy.write_bytes(f[0].read_bytes())
    res = run(f + [copy], tmp_path)
    assert res.status == "FAIL"


def test_unknown_ledger_fails(tmp_path):
    f = good_set(tmp_path)
    write_ledgers(tmp_path / "led_q1.txt", [r for r in LEDGERS if r[0] != "Sales"])
    write_ledgers(tmp_path / "led_q2.txt", [r for r in LEDGERS if r[0] != "Sales"], from_="1-Jul-26")
    res = run(f, tmp_path)
    assert status(res, "Every day book ledger") == "FAIL"


def test_truncated_file_fails(tmp_path):
    f = good_set(tmp_path)
    text = f[0].read_text(encoding="utf-16")
    f[0].write_text(text[:text.index('"CONTROL"')], encoding="utf-16", newline="")   # cut-off export
    res = run(f, tmp_path)
    assert status(res, "Files recognised") == "FAIL"


def write_ledgers_v13(path, rows, from_, to_):
    """rows: (name, parent, primary, opening, debits, credits, closing) signed, -ve = Dr."""
    f = lambda v: f"{v:.2f}" if v else ""
    body = [f'"{n}","{p}","{pg}","","Yes",{f(o)},{f(c)},{f(o)},{f(dr)},{f(cr)},{f(c)},"{g(7000 + i)}",'
            for i, (n, p, pg, o, dr, cr, c) in enumerate(rows)]
    body.append(f'"CONTROL","Ledgers",{len(rows)},"From","{from_}","To","{to_}","Company","Test Co","Layout","v13",')
    path.write_text("\r\n".join(body) + "\r\n", encoding="utf-16", newline="")
    return path


V13_ROWS = [("Bank", "Bank Accounts", "Bank Accounts", -1000.0, -600.0, 200.0, -1400.0),
            ('TA "HO" LTD - Odessa', "Overseas Parties", "Sundry Debtors", 0.0, -500.0, 500.0, 0.0),
            ("Agoda - Usd", "Creditors", "Sundry Creditors", 1000.0, -200.0, 0.0, 800.0),
            ("Sales", "Sales Accounts", "Sales Accounts", 0.0, 0.0, 600.0, 600.0),
            ("Weird\x01Group Ledger", "Misc\x02", "Current Liabilities", 0.0, 0.0, 0.0, 0.0)]


def test_v13_closing_matches_tally(tmp_path):
    f = good_set(tmp_path)
    v13 = write_ledgers_v13(tmp_path / "led_apr_sep.txt", V13_ROWS, "1-Apr-26", "30-Sep-26")
    res = run([f[0], f[1], v13], tmp_path)
    assert status(res, "Closing balances agree with Tally") == "PASS", \
        [(c.title, c.status, c.detail) for c in res.checks]
    assert str(res.period_to) == "2026-09-30"


def test_v13_closing_mismatch_flagged(tmp_path):
    f = good_set(tmp_path)
    rows = list(V13_ROWS)
    rows[2] = ("Agoda - Usd", "Creditors", "Sundry Creditors", 1000.0, -200.0, 0.0, 750.0)   # Tally says 750
    v13 = write_ledgers_v13(tmp_path / "led_apr_sep.txt", rows, "1-Apr-26", "30-Sep-26")
    res = run([f[0], f[1], v13], tmp_path)
    c = next(c for c in res.checks if c.title.startswith("Closing balances agree with Tally"))
    assert c.status == "WARN" and "1 ledgers" in c.detail


def test_v12_ledger_says_closing_not_checked(tmp_path):
    res = run(good_set(tmp_path), tmp_path)
    assert status(res, "Closing balances agree with Tally") == "INFO"


def strip_period(path):
    """Simulate an older TDL: CONTROL line without From/To."""
    t = path.read_text(encoding="utf-16")
    i = t.index('"From"')
    path.write_text(t[:i] + "\r\n", encoding="utf-16", newline="")
    return path


def test_old_tdl_without_from_date_still_works(tmp_path):
    f = good_set(tmp_path)
    for p in (f[0], f[2]):
        strip_period(p)
    res = Runner([f[0], f[2]], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    assert res.status == "WARN" and status(res, "Period dates") == "WARN"
    assert str(res.period_from) == "2026-04-01" and list(res.out_dir.glob("*.csv"))
    tb = Runner([f[0], f[2]], CONFIG, out_root=tmp_path / "out2").run()
    assert tb.status == "WARN" and status(tb, "Trial balance agrees") == "PASS"


def test_daybook_export(tmp_path):
    f = good_set(tmp_path)
    res = Runner(f, CONFIG, out_root=tmp_path / "out", mode="daybook").run()   # ledger lists ignored
    assert res.status in ("PASS", "WARN"), [(c.title, c.status, c.detail) for c in res.checks]
    assert status(res, "Ledger lists") == "INFO"
    csv = next(res.out_dir.glob("*.csv"))
    df = pd.read_csv(csv, encoding="utf-8-sig")
    assert len(df) == 9 and round(df.amount.sum(), 2) == 0
    assert any("quoted" in str(n) and "\n" in str(n) for n in df.narration)     # multi-line narration kept
    assert (res.out_dir / "parquet" / "daybook.parquet").exists()
    xl = pd.ExcelFile(res.excel)
    assert {"Control Checks", "By Month & Type", "By Ledger"} <= set(xl.sheet_names)


def test_daybook_export_blocked_when_debit_not_credit(tmp_path):
    recs = q1_records() + [dline("4-Apr-26", "9", "q", "one-sided", g(9), "Bank", -75, 8)]   # Dr 75, no Cr
    bad = write_daybook(tmp_path / "db_bad.txt", recs)
    res = Runner([bad], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    assert res.status == "FAIL" and status(res, "Debit = Credit") == "FAIL"
    assert not list(res.out_dir.glob("*.csv")) and not (res.out_dir / "parquet").exists()


def test_daybook_export_footer_mismatch_is_only_a_warning(tmp_path):
    f = write_daybook(tmp_path / "db_q1.txt", q1_records(), tamper_lines=2)
    res = Runner([f], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    assert status(res, "Debit = Credit") == "PASS"
    assert status(res, "Day books match Tally's control totals") == "WARN"
    assert res.status == "WARN" and list(res.out_dir.glob("*.csv"))


# ----------------------------------------------------------------------------- "v14 booking" layout
def bline(line, bid="", pax="", pan="", by="", t19="", d50="", d74=""):
    """A day book line of the 'DDCO Day Book CSV + Booking details' export: 14 columns + 7 quoted text columns."""
    return line + f'"{bid}","{pax}","{pan}","{by}","{t19}","{d50}","{d74}",'


def as_layout(path, layout):
    """Add Company / Layout to the CONTROL line, as the v14 TDL prints them."""
    t = path.read_text(encoding="utf-16").rstrip("\r\n")
    path.write_text(t + f'"Company","Test Co","Layout","{layout}",\r\n', encoding="utf-16", newline="")
    return path


def booking_records():
    narr = 'Multi\nline "quoted" narration, with commas'
    v1 = dict(bid="BK-1001", pax="Doe, Jane", pan="ABCDE1234F", by="ops1", t19="note, with comma",
              d50="5-Apr-26", d74="12-May-26")
    v3 = dict(bid="BK-1003", pax='Sam "Sammy" Roe', by="Dr")            # quotes in the name, a tricky Started By
    return [
        bline(dline("1-Apr-26", "1", "x", narr, g(1), 'TA "HO" LTD - Odessa', -500, 1), **v1),
        bline(dline("1-Apr-26", "1", "x", narr, g(1), "Sales", 500, 2), **v1),
        bline(dline("2-Apr-26", "2", "y", "receipt", g(2), "Bank", -500, 3)),                    # all blank
        bline(dline("2-Apr-26", "2", "y", "receipt", g(2), 'TA "HO" LTD - Odessa', 500, 4)),
        bline(dline("3-Apr-26", "3", "z", "pay agoda", g(3), "Agoda USD", -200, 5, fc="-UUSD 54.46"), **v3),
        bline(dline("3-Apr-26", "3", "z", "pay agoda", g(3), "Bank", 200, 6), **v3),
        bline(dline("3-Apr-26", "3", "z", "pay agoda", g(3), "Weird\x01Group Ledger", 0, 7)
              .replace(",0.00,0.00,7,", ",,,7,"), **v3),
    ]


BASE_COLS = ["voucher_date", "voucher_type", "voucher_no", "reference", "party", "narration", "voucher_guid",
             "ledger", "dr_cr", "debit", "credit", "amount", "fc_currency", "fc_amount", "line_no"]
BOOKING = ["booking_id", "lead_pax", "pan", "started_by", "udf_text_27519", "udf_date_27550", "udf_date_27574",
           "udf_date_27551"]


def read_db(res):
    return pd.read_parquet(res.out_dir / "parquet" / "daybook.parquet")


def test_booking_layout_parses(tmp_path):
    f = as_layout(write_daybook(tmp_path / "db_booking.txt", booking_records()), "v14 booking")
    assert f.read_bytes()[:2] == b"\xff\xfe"                                                   # UTF-16, as Tally writes
    d = detect(f)
    assert (d.kind, d.layout, d.has_booking, d.footer_count, d.problem) == ("daybook", "v14 booking", True, 7, None)
    res = Runner([f], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    assert res.status in ("PASS", "WARN"), [(c.title, c.status, c.detail) for c in res.checks]
    assert status(res, "Every line read") == "PASS"
    assert status(res, "Day books match Tally's control totals") == "PASS"
    assert status(res, "Booking details") == "INFO"
    df = read_db(res).sort_values("line_no").reset_index(drop=True)
    assert len(df) == 7 and round(df.amount.sum(), 2) == 0 and df.debit.sum() == pytest.approx(1200)
    r = df.iloc[0]
    assert (r.ledger, r.narration) == ('TA "HO" LTD - Odessa', 'Multi\nline "quoted" narration, with commas')
    assert (r.booking_id, r.lead_pax, r.pan, r.started_by, r.udf_text_27519) == \
        ("BK-1001", "Doe, Jane", "ABCDE1234F", "ops1", "note, with comma")
    assert (str(r.udf_date_27550), str(r.udf_date_27574)) == ("2026-04-05", "2026-05-12")
    assert df.iloc[1].booking_id == "BK-1001" and df.iloc[1].ledger == "Sales"
    assert df.iloc[2:4][BOOKING].isna().all().all()                                             # blank -> null
    assert (df.iloc[2].ledger, df.iloc[2].dr_cr, df.iloc[2].debit, df.iloc[2].line_no) == ("Bank", "Dr", 500, 3)
    r = df.iloc[4]
    assert (r.booking_id, r.lead_pax, r.started_by, r.fc_currency, r.fc_amount) == \
        ("BK-1003", 'Sam "Sammy" Roe', "Dr", "UUSD", -54.46)
    assert pd.isna(r.pan) and pd.isna(r.udf_date_27550)
    assert df.iloc[6].booking_id == "BK-1003" and pd.isna(df.iloc[6].debit)                     # zero line
    csv = pd.read_csv(next(res.out_dir.glob("*.csv")), encoding="utf-8-sig")
    assert set(BOOKING) <= set(csv.columns) and (csv.lead_pax == "Doe, Jane").sum() == 2
    by = pd.read_excel(res.excel, sheet_name="By Booking", header=2)
    assert list(by.booking_id[:2]) == ["BK-1001", "BK-1003"] and list(by.lines[:2]) == [2, 3]
    assert df.udf_date_27551.isna().all()                                    # "v14 booking" has no check-out column


def test_booking2_layout_reads_checkout(tmp_path):
    """Layout "v14 booking2": an 8th booking column, UDF Date 27551 (check-out)."""
    recs = [r + ('"13-Apr-26",' if '"BK-1001"' in r else '"",') for r in booking_records()]
    f = as_layout(write_daybook(tmp_path / "db_b2.txt", recs), "v14 booking2")
    d = detect(f)
    assert (d.has_booking, d.booking_ncols) == (True, 8)
    res = Runner([f], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    assert status(res, "Every line read") == "PASS" and status(res, "Booking details") == "INFO"
    df = read_db(res).sort_values("line_no").reset_index(drop=True)
    r = df.iloc[0]
    assert (r.booking_id, r.lead_pax, r.udf_text_27519) == ("BK-1001", "Doe, Jane", "note, with comma")
    assert (str(r.udf_date_27550), str(r.udf_date_27574), str(r.udf_date_27551)) == ("2026-04-05", "2026-05-12", "2026-04-13")
    assert df.iloc[4].lead_pax == 'Sam "Sammy" Roe' and pd.isna(df.iloc[4].udf_date_27551)
    by = pd.read_excel(res.excel, sheet_name="By Booking", header=2)
    assert str(by.udf_date_27551[0])[:10] == "2026-04-13"


def test_booking_export_with_no_booking_id_warns(tmp_path):

    blank = [r.replace('"BK-1001"', '""').replace('"BK-1003"', '""') for r in booking_records()]
    f = as_layout(write_daybook(tmp_path / "db_blank.txt", blank), "v14 booking")
    res = Runner([f], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    c = next(c for c in res.checks if c.title == "Booking details")
    assert c.status == "WARN" and "DDCO_Tally_Exports_Final_v15.tdl" in c.detail


def test_plain_v14_parses_as_before_and_mixes_with_booking(tmp_path):
    (tmp_path / "plain").mkdir()
    (tmp_path / "book").mkdir()
    plain = as_layout(write_daybook(tmp_path / "plain" / "db.txt", q1_records()), "v14")
    book = as_layout(write_daybook(tmp_path / "book" / "db.txt", booking_records()), "v14 booking")
    assert not detect(plain).has_booking
    rp = Runner([plain], CONFIG, out_root=tmp_path / "out_p", mode="daybook").run()
    rb = Runner([book], CONFIG, out_root=tmp_path / "out_b", mode="daybook").run()
    assert rp.status in ("PASS", "WARN") and not any(c.title == "Booking details" for c in rp.checks)
    p, b = read_db(rp), read_db(rb)
    assert len(p) == 7 and p[BOOKING].isna().all().all()                                        # extra columns null
    pd.testing.assert_frame_equal(p[BASE_COLS], b[BASE_COLS])                                   # 14 columns identical
    assert list(p.columns[:17]) == ["source_file", "period_from"] + BASE_COLS                    # old columns first
    assert [c.status for c in rp.checks] == [c.status for c in rb.checks if c.title != "Booking details"]
    csv = pd.read_csv(next(rp.out_dir.glob("*.csv")), encoding="utf-8-sig")
    assert list(csv.columns) == ["source_file", "period_from"] + BASE_COLS                       # plain CSV unchanged
    assert "By Booking" not in pd.ExcelFile(rp.excel).sheet_names

    # mixed load: Q1 with booking details, Q2 plain, plus ledger lists -> trial balance still ties
    f = good_set(tmp_path)
    as_layout(write_daybook(f[0], booking_records()), "v14 booking")
    res = run(f, tmp_path)
    assert res.status in ("PASS", "WARN"), [(c.title, c.status, c.detail) for c in res.checks]
    assert status(res, "Day books match") == "PASS" and status(res, "Trial balance agrees") == "PASS"
    m = read_db(res)
    assert len(m) == 9 and m.booking_id.notna().sum() == 5
    assert m[m.source_file == "db_q2.txt"][BOOKING].isna().all().all()
    tb = pd.read_parquet(res.out_dir / "parquet" / "trial_balance.parquet").set_index("ledger")
    assert tb.loc["Bank", "closing_dr"] == pytest.approx(1000 + 500 - 200 + 100)


def test_booking_columns_do_not_leak_into_plain_or_break_rejects(tmp_path):
    # a 21-column line inside a file that says plain v14 is NOT silently accepted (plain files read as before)
    f = as_layout(write_daybook(tmp_path / "db.txt", booking_records()), "v14")
    res = Runner([f], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    assert res.status == "FAIL" and status(res, "Every line read") == "FAIL"
    # a booking file with an unreadable UDF date keeps the line and says so
    recs = booking_records()
    recs[0] = recs[0].replace('"5-Apr-26"', '"not a date"')
    f2 = as_layout(write_daybook(tmp_path / "db2.txt", recs), "v14 booking")
    res = Runner([f2], CONFIG, out_root=tmp_path / "out2", mode="daybook").run()
    assert status(res, "Every line read") == "PASS" and status(res, "Booking details") == "WARN"


# ----------------------------------------------------------------------------- golden (real data)
GOLDEN = {
    "DMC": dict(dr=1_052_238_484.65, closing=292_643_083.62, rf=(315, -59_346.71)),
    "GRN INC": dict(dr=516_173_610.26, closing=78_393_456.34, rf=(47, -6_536.99)),
    "aman": dict(dr=12_022_465_942.12, closing=3_045_540_327.32, rf=(112, 3_175_820.88)),
}


@pytest.mark.parametrize("folder", list(GOLDEN))
def test_golden(folder, tmp_path):
    src = DATA / folder
    if not src.exists():
        pytest.skip(f"{src} not present")
    exp = GOLDEN[folder]
    res = Runner(sorted(src.glob("*.txt")), CONFIG, out_root=tmp_path).run()
    assert res.status == "WARN", [(c.title, c.status) for c in res.checks]
    tb = pd.read_parquet(res.out_dir / "parquet" / "trial_balance.parquet")
    assert round(tb.debit.sum(), 2) == pytest.approx(exp["dr"], abs=0.01)
    assert round(tb.closing_dr.sum(), 2) == pytest.approx(exp["closing"], abs=0.01)
    assert round(tb.closing_cr.sum(), 2) == pytest.approx(exp["closing"], abs=0.01)
    rf = pd.read_excel(res.excel, sheet_name="Roll-forward Check", header=2)
    rf = rf[rf.ledger.notna() & (rf.as_at != "TOTAL")]
    assert (len(rf), round(rf.difference.sum(), 2)) == (exp["rf"][0], pytest.approx(exp["rf"][1], abs=0.01))


def test_bills_file_in_folder_is_set_aside(tmp_path):
    """'DDCO Export All' writes the bills files next to the day book: recognised, not read, no failure."""
    db = as_layout(write_daybook(tmp_path / "Day book booking.txt", booking_records()), "v14 booking")
    bills = tmp_path / "Creditors open bills.txt"
    bills.write_text('"Creditor","Hotelbeds - INR","Hotelbeds","270-1","1-Aug-26","",-100.00,-100.00,"",-100.00,\r\n'
                     '"CONTROL","Rows",1,"Total",-100.00,"Scope","Sundry Creditors","From","1-Apr-26","To","3-Apr-26",'
                     '"Company","Test Co","Layout","bills v6",\r\n', encoding="utf-16", newline="")
    d = detect(bills)
    assert (d.kind, d.problem, d.layout) == ("bills", None, "bills v6")
    res = Runner([db, bills], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    assert status(res, "Files recognised") == "PASS" and status(res, "Bills outstanding files") == "INFO"
    assert status(res, "Every line read") == "PASS"


def test_empty_bills_file_is_recognised(tmp_path):
    """A bills export with 0 rows is only the CONTROL line, straight after the UTF-16 BOM."""
    f = tmp_path / "Creditors open bills.txt"
    f.write_text('"CONTROL","Rows",0,"Total",,"Scope","Hotelbeds","From","1-Aug-26","To","5-Aug-26",'
                 '"Company","Test Co","Layout","bills v6",\r\n', encoding="utf-16", newline="")
    d = detect(f)
    assert (d.kind, d.problem) == ("bills", None)


def test_day_book_exported_twice_fails(tmp_path):
    """The v14-booking TDL bug: every voucher walked twice, Tally's CONTROL count doubled with it."""
    recs = booking_records()
    f = as_layout(write_daybook(tmp_path / "db_twice.txt", recs + recs), "v14 booking")
    res = Runner([f], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    assert status(res, "Each line exported once") == "FAIL"
    ok = as_layout(write_daybook(tmp_path / "db_once.txt", recs), "v14 booking")
    res = Runner([ok], CONFIG, out_root=tmp_path / "out2", mode="daybook").run()
    assert not any(c.title == "Each line exported once" for c in res.checks)


def test_ledger_list_with_forex_columns_parses(tmp_path):
    """final v15.1 Ledgers file: Closing/Opening Forex Text before the GUID; older 12-column rows still read."""
    from tally_engine import parse_ledgers
    g = "2aea17d5-b099-4821-b5a0-aa7a9b54e4a2-0000"
    f = tmp_path / "Ledgers.txt"
    f.write_text(
        f'"HOTEL BEDS - USD","Hotelbeds","Sundry Creditors","USD","Yes",-10,20,-10,0,30,20,"USD 0.21","-USD 0.11","{g}0001",\r\n'
        f'"Cash","Cash-in-Hand","Cash-in-Hand","","No",5,5,5,0,0,5,"{g}0002",\r\n'
        '"CONTROL","Ledgers",2,"From","1-Aug-26","To","5-Aug-26","Company","Test Co","Layout","v14",\r\n',
        encoding="utf-16", newline="")
    tf = detect(f)
    t = parse_ledgers(tf).to_pandas().set_index("ledger")
    assert tf.rejects == 0 and len(t) == 2
    assert t.loc["HOTEL BEDS - USD", "closing_forex"] == "USD 0.21"
    assert t.loc["HOTEL BEDS - USD", "opening_forex"] == "-USD 0.11"
    assert t.loc["HOTEL BEDS - USD", "ledger_guid"] == g + "0001"
    assert t.loc["Cash", "closing_forex"] is None and t.loc["Cash", "tally_col11"] == 5


# ----------------------------------------------------------------------------- one day book file per month
def month_file(path, records, from_, to_):
    """A day book as "DDCO Export All (fast)" writes it with One file per month: its own CONTROL line with the
    month's From / To; Vouchers is always 0 in the fast TDL. A month with no vouchers is the CONTROL line alone."""
    import re
    dr = sum(float(m.group(1) or 0) for r in records for m in [re.search(r'"(?:Dr|Cr)",([^,]*),', r)])
    tot = f"{dr:.2f}" if records else ""
    body = list(records) + [
        f'"CONTROL","Vouchers",0,"Lines",{len(records)},"Dr total",{tot},"Cr total",{tot},"From","{from_}",'
        f'"To","{to_}","Company","Test Co","Layout","v14",']
    path.write_text("\r\n".join(body) + "\r\n", encoding="utf-16", newline="")
    return path


def monthly_set(tmp_path):
    jul = [dline("1-Jul-26", "4", "w", "sale", g(4), "Bank", -100, 1),
           dline("1-Jul-26", "4", "w", "sale", g(4), "Sales", 100, 2)]
    return [month_file(tmp_path / "Day book booking 1-Apr-26 to 30-Apr-26.txt", q1_records(), "1-Apr-26", "30-Apr-26"),
            month_file(tmp_path / "Day book booking 1-May-26 to 31-May-26.txt", [], "1-May-26", "31-May-26"),
            month_file(tmp_path / "Day book booking 1-Jun-26 to 30-Jun-26.txt", [], "1-Jun-26", "30-Jun-26"),
            month_file(tmp_path / "Day book booking 1-Jul-26 to 31-Jul-26.txt", jul, "1-Jul-26", "31-Jul-26"),
            write_ledgers_v13(tmp_path / "Ledgers 1-Apr-26 to 31-Jul-26.txt", V13_ROWS, "1-Apr-26", "31-Jul-26")]


def test_monthly_day_books_build_the_same_trial_balance(tmp_path):
    """Four monthly files (two of them months without vouchers) + ONE ledger list for the whole period."""
    f = monthly_set(tmp_path)
    empty = detect(f[1])
    assert (empty.kind, empty.empty, empty.problem, str(empty.from_date), str(empty.to_date)) == \
           ("daybook", True, None, "2026-05-01", "2026-05-31")
    res = run(f, tmp_path)
    assert res.status in ("PASS", "WARN"), [(c.title, c.status, c.detail) for c in res.checks]
    assert status(res, "Files recognised") == "PASS"
    assert status(res, "Day books with no entries") == "INFO"
    assert status(res, "Day books match") == "PASS"
    assert status(res, "Day book periods do not overlap") == "PASS"
    assert status(res, "Closing balances agree with Tally") == "PASS"
    # the two empty months cover May and June, and April's file runs to 30-Apr although its last entry is 3-Apr
    assert not any(c.title == "No gap between day books" for c in res.checks)
    assert (str(res.period_from), str(res.period_to)) == ("2026-04-01", "2026-07-31")
    tb = pd.read_parquet(res.out_dir / "parquet" / "trial_balance.parquet").set_index("ledger")
    assert tb.loc["Bank", "closing_dr"] == pytest.approx(1000 + 500 - 200 + 100)
    assert tb.closing_dr.sum() == pytest.approx(tb.closing_cr.sum())


def test_missing_month_is_flagged(tmp_path):
    """Leave out the two empty months: the gap between 30-Apr and 1-Jul is reported."""
    f = monthly_set(tmp_path)
    res = run([f[0], f[3], f[4]], tmp_path)
    c = next(c for c in res.checks if c.title == "No gap between day books")
    assert c.status == "WARN" and "30-Apr-2026" in c.detail and "01-Jul-2026" in c.detail


def test_same_month_twice_fails(tmp_path):
    """The same month dropped twice (two copies of a monthly file) is still caught."""
    f = monthly_set(tmp_path)
    copy = tmp_path / "copy of april.txt"
    copy.write_bytes(f[0].read_bytes())
    res = run(f + [copy], tmp_path)
    assert status(res, "Day book periods do not overlap") == "FAIL"


def test_only_empty_day_books_is_a_clear_failure(tmp_path):
    f = monthly_set(tmp_path)
    res = Runner([f[1], f[2]], CONFIG, out_root=tmp_path / "out", mode="daybook").run()
    assert res.status == "FAIL" and status(res, "Day books with no entries") == "INFO"
