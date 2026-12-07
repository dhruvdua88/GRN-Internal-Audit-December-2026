"""bills_report scripts: pre-v7 repeated voucher blocks dropped; v7 Unallocated rows; Tie sheet."""
import subprocess
import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
G1 = "2aea17d5-b099-4821-b5a0-aa7a9b54e4a2-00000001"
G2 = "2aea17d5-b099-4821-b5a0-aa7a9b54e4a2-00000002"


def run(*a):
    r = subprocess.run([sys.executable, *map(str, a)], capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stderr
    return r.stdout


def hist_row(date, vtype, no, guid, led, btype, ref, amt, line):
    return (f'"{date}","{vtype}","{no}","","narr","{guid}","{led}","{btype}","{ref}",{amt},{amt},"",{line},'
            '"","","","","","","","",')


def write(p, rows, layout, total, scope="Hotelbeds", from_="1-Apr-25", to_="5-Aug-26"):
    ctl = (f'"CONTROL","Rows",{len(rows)},"Total",{total},"Scope","{scope}","From","{from_}","To","{to_}",'
           f'"Company","Test Co","Layout","{layout}",')
    p.write_text("\r\n".join(rows + [ctl]) + "\r\n", encoding="utf-16", newline="")
    return p


def test_pre_v7_repeated_voucher_block_is_dropped(tmp_path):
    a = hist_row("1-Aug-26", "Purchase", "1", G1, "L1", "New Ref", "B1", 100, 100)
    p1 = hist_row("2-Aug-26", "Payment", "2", G2, "L1", "Agst Ref", "B1", -60, -60)
    p2 = hist_row("2-Aug-26", "Payment", "2", G2, "L2", "Agst Ref", "B9", -40, -40)
    # v6 group export: the payment (2 ledgers in scope) came out twice, as a second identical block
    src = write(tmp_path / "h.txt", [p1, p2, a, p1, p2], "bills v6", -100)
    run(ROOT / "bills_report" / "bills2xl.py", src, tmp_path / "h.xlsx")
    chk = pd.read_excel(tmp_path / "h.xlsx", "Checks").set_index("Check")["Value"]
    d = pd.read_excel(tmp_path / "h.xlsx", "Bill History")
    assert int(chk["Repeated voucher rows dropped (pre-v7 TDL)"]) == 2 and len(d) == 3
    assert round(d["Bill Amount Base"].sum(), 2) == 0
    # v7: nothing is dropped, even if a block repeats
    src = write(tmp_path / "h7.txt", [p1, p2, a, p1, p2], "bills v7", -100)
    run(ROOT / "bills_report" / "bills2xl.py", src, tmp_path / "h7.xlsx")
    assert len(pd.read_excel(tmp_path / "h7.xlsx", "Bill History")) == 5


def test_v7_unallocated_rows_and_tie(tmp_path):
    rows = [hist_row("1-Aug-26", "Purchase", "1", G1, "L1", "New Ref", "B1", 100, 100),
            hist_row("2-Aug-26", "Payment", "2", G2, "L1", "Unallocated", "", -30, -30)]
    src = write(tmp_path / "h.txt", rows, "bills v7", 70)
    run(ROOT / "bills_report" / "bills2xl.py", src, tmp_path / "h.xlsx")
    op = tmp_path / "op.txt"
    op.write_text('"Creditor","L1","Hotelbeds","B0","1-Mar-25","",50,50,50,50,\r\n'
                  '"Creditor","L1","Hotelbeds","Unallocated opening","","",5,5,5,5,\r\n'
                  '"CONTROL","Rows",2,"Total",55,"Scope","Hotelbeds","From","1-Apr-25","To","1-Apr-25",'
                  '"Company","Test Co","Layout","bills v7",\r\n', encoding="utf-16", newline="")
    led = tmp_path / "led.txt"
    g = "2aea17d5-b099-4821-b5a0-aa7a9b54e4a2-0000"
    led.write_text(f'"L1","Hotelbeds","Sundry Creditors","","Yes",55,125,55,-30,100,125,125,55,"{g}0001",\r\n'
                   f'"L2","Hotelbeds","Sundry Creditors","","Yes",0,9,0,0,9,9,9,0,"{g}0002",\r\n'
                   '"CONTROL","Ledgers",2,"From","1-Apr-25","To","5-Aug-26","Company","Test Co","Layout","v14",\r\n',
                   encoding="utf-16", newline="")
    # the history file says From 1-Apr-25 (= books start), so the full tie applies
    run(ROOT / "bills_report" / "billreport.py", tmp_path / "h.xlsx", tmp_path / "r.xlsx", "--opening", op,
        "--books-from", "2025-04-01", "--base", "INR", "--ledgers", led)
    t = pd.read_excel(tmp_path / "r.xlsx", "Tie").set_index("Ledger")
    assert t.loc["L1", "Bills total (base)"] == 125 and t.loc["L1", "Result"] == "Ties"
    # a ledger of the scope group with no bills at all is listed, and does not tie
    assert t.loc["L2", "Result"] == "Does not tie" and t.loc["L2", "Gap base (Tally - bills)"] == 9
    b = pd.read_excel(tmp_path / "r.xlsx", "All Bills")
    oa = b[b["Bill No"] == "On account (not against a bill)"]
    assert len(oa) == 1 and oa.Status.iat[0] == "On account - amounts not set against any bill"


def monthly_history(tmp_path):
    """Bill history as "DDCO Export All (fast)" writes it with One file per month; July has no rows at all."""
    jun = [hist_row("10-Jun-26", "Purchase", "1", G1, "L1", "New Ref", "B1", 100, 100)]
    aug = [hist_row("2-Aug-26", "Payment", "2", G2, "L1", "Agst Ref", "B1", -60, -60),
           hist_row("2-Aug-26", "Payment", "2", G2, "L1", "Unallocated", "", -30, -30)]
    return [write(tmp_path / "Creditors bill history 1-Aug-26 to 5-Aug-26.txt", aug, "bills v7", -90, from_="1-Aug-26"),
            write(tmp_path / "Creditors bill history 1-Jun-26 to 30-Jun-26.txt", jun, "bills v7", 100,
                  from_="1-Jun-26", to_="30-Jun-26"),
            write(tmp_path / "Creditors bill history 1-Jul-26 to 31-Jul-26.txt", [], "bills v7", "",
                  from_="1-Jul-26", to_="31-Jul-26")]


def test_monthly_history_files_read_as_one(tmp_path):
    f = monthly_history(tmp_path)
    run(ROOT / "bills_report" / "bills2xl.py", *f, tmp_path / "h.xlsx")          # given out of date order
    chk = pd.read_excel(tmp_path / "h.xlsx", "Checks").set_index("Check")["Value"]
    d = pd.read_excel(tmp_path / "h.xlsx", "Bill History")
    assert int(chk["Files read"]) == 3 and chk["Periods of the files"] == "consecutive, no gap"
    assert (chk["From"], chk["To"], chk["Layout"]) == ("1-Jun-26", "5-Aug-26", "bills v7")
    assert int(chk["Rows in file (CONTROL)"]) == int(chk["Rows read"]) == len(d) == 3
    assert float(chk["Bill amount total (CONTROL)"]) == float(chk["Bill amount total read"]) == 10
    assert list(d["Voucher Date"].dt.month) == [6, 8, 8]                          # put in date order
    files = pd.read_excel(tmp_path / "h.xlsx", "Files")
    assert list(files["Rows in file"]) == [1, 0, 2] and list(files["From"]) == ["1-Jun-26", "1-Jul-26", "1-Aug-26"]
    # the same three files given as their folder: same result
    run(ROOT / "bills_report" / "bills2xl.py", tmp_path, tmp_path / "h2.xlsx")
    assert len(pd.read_excel(tmp_path / "h2.xlsx", "Bill History")) == 3
    # step 2 runs on the combined workbook: B1 raised 100, paid 60; 30 on account
    run(ROOT / "bills_report" / "billreport.py", tmp_path / "h.xlsx", tmp_path / "r.xlsx", "--base", "INR")
    b = pd.read_excel(tmp_path / "r.xlsx", "All Bills")
    assert len(b[b["Bill No"] == "B1"]) == 1 and len(b[b["Bill No"] == "On account (not against a bill)"]) == 1


def test_monthly_history_gap_and_overlap(tmp_path):
    f = monthly_history(tmp_path)
    run(ROOT / "bills_report" / "bills2xl.py", f[0], f[1], tmp_path / "gap.xlsx")       # July left out
    chk = pd.read_excel(tmp_path / "gap.xlsx", "Checks").set_index("Check")["Value"]
    assert chk["Periods of the files"].startswith("GAP: nothing from 30-Jun-26")
    copy = tmp_path / "copy.txt"
    copy.write_bytes(f[1].read_bytes())                                                # June twice
    r = subprocess.run([sys.executable, str(ROOT / "bills_report" / "bills2xl.py"), str(f[1]), str(copy),
                        str(tmp_path / "x.xlsx")], capture_output=True, text=True, encoding="utf-8")
    assert r.returncode != 0 and "overlap" in r.stderr and not (tmp_path / "x.xlsx").exists()


def test_currency_is_per_bill_and_base_values_shown(tmp_path):
    """An INR ledger with one USD bill: INR bills stay in INR (not 0 in a USD column), the USD bill in USD,
    and every bill shows its INR value next to the bill currency value."""
    g3 = G1[:-1] + "3"
    rows = [hist_row("1-Aug-26", "Purchase", "1", G1, "L1", "New Ref", "B1", 1000, 1000),
            hist_row("1-Aug-26", "Purchase", "3", g3, "L1", "New Ref", "B2", 9500, 9500),
            hist_row("2-Aug-26", "Payment", "2", G2, "L1", "Agst Ref", "B1", -400, -400)]
    src = write(tmp_path / "h.txt", rows, "bills v7", 10100)
    run(ROOT / "bills_report" / "bills2xl.py", src, tmp_path / "h.xlsx")
    x = pd.read_excel(tmp_path / "h.xlsx", None)
    d = x["Bill History"]
    d["Forex Currency"] = d["Forex Currency"].astype(object)
    d.loc[d["Bill Ref"] == "B2", ["Forex Currency", "Forex Amount"]] = ["USD", 100.0]   # USD 100 at 95
    with pd.ExcelWriter(tmp_path / "h.xlsx") as w:
        for k, v in x.items():
            v.to_excel(w, sheet_name=k, index=False)
    run(ROOT / "bills_report" / "billreport.py", tmp_path / "h.xlsx", tmp_path / "r.xlsx", "--base", "INR")
    b = pd.read_excel(tmp_path / "r.xlsx", "All Bills").set_index("Bill No")
    assert b.loc["B1", "Currency"] == "INR" and b.loc["B1", "Outstanding"] == 600
    assert b.loc["B1", "Bill Amount INR"] == 1000 and b.loc["B1", "Paid Amount INR"] == 400
    assert b.loc["B2", "Currency"] == "USD" and b.loc["B2", "Outstanding"] == 100
    assert b.loc["B2", "Bill Amount INR"] == 9500 and b.loc["B2", "Outstanding INR"] == 9500
    p = pd.read_excel(tmp_path / "r.xlsx", "Payments")
    assert p.Currency.iat[0] == "INR" and p.Amount.iat[0] == 400 and p["Amount INR"].iat[0] == 400
    # Tally's own pending amounts (Open bills file); a bill name with a line break at its end in Tally
    # ("B2\n" there, "B2 | " in the history export) is the same bill
    ob = tmp_path / "open.txt"
    ob.write_text('"Creditor","L1","G","B1","1-Aug-26","",1000,600,600,1000,\r\n'
                  '"Creditor","L1","G","B2\r\n","1-Aug-26","",9500,9700,USD 100.00,USD 100.00,\r\n'
                  '"CONTROL","Rows",2,"Total",10300,"Scope","G","From","1-Aug-26","To","5-Aug-26",'
                  '"Company","Test Co","Layout","bills v7",\r\n', encoding="utf-16", newline="")
    run(ROOT / "bills_report" / "billreport.py", tmp_path / "h.xlsx", tmp_path / "r2.xlsx", "--base", "INR", "--open", ob)
    b = pd.read_excel(tmp_path / "r2.xlsx", "All Bills").set_index("Bill No")
    assert b.loc["B2", "Tally Pending"] == 100 and b.loc["B2", "Tally Pending INR"] == 9700
    assert (b["Check vs Tally"] == "Agrees").all()
