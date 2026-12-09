"""Tests for the per-company check sets (ia_config/AMAN, ia_config/DMCC, ia_config/INC).

The common checks run for every company. A company folder can replace a check or add one for that company only. These tests
hold three things: a company with no folder runs the common set unchanged, each company folder changes only the checks it names,
and the Aman changes made from GRN's remarks of 08-12-2026 work.
Run:  .venv\\Scripts\\python -m pytest -q tests/test_entity_checks.py
"""
import json
import sys
from datetime import date
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

APP = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(APP))
import ia_report  # noqa: E402
from ia_report import IARunner, load_checks  # noqa: E402

CONFIG = APP / "subsidiaries.yaml"
CFG = APP / "ia_config"
DMC = "59b9cb5c-0f2d-44f7-b12d-6a2dfb6d7be6"
AMAN = "2aea17d5-b099-4821-b5a0-aa7a9b54e4a2"
AMAN_CHANGED = {"BC2", "BP3", "DP1", "JV1", "JV2", "JV3", "TX6"}
OWN = {"DMCC": {"BP3"}, "INC": {"DP1", "JV3"}}
AMAN_NEW = {"JV5"}

LEDGERS = [("SALES WEB ONLINE", "Sales Accounts", "Sales Accounts"), ("SALES MISC", "Sales Accounts", "Sales Accounts"),
           ("PURCHASE ONLINE", "Purchase Accounts", "Purchase Accounts"),
           ("Agent A", "Sundry Debtors", "Sundry Debtors"), ("Agent B", "Sundry Debtors", "Sundry Debtors"),
           ("Hotel Supplier", "Sundry Creditors", "Sundry Creditors"), ("Roibos - GBP", "Sundry Creditors", "Sundry Creditors"), ("COGNI CORE OU", "Sundry Creditors", "Sundry Creditors"),
           ("CITI BANK CARD", "Sundry Creditors", "Sundry Creditors"), ("COMMISSION PROVISION", "Sundry Creditors", "Sundry Creditors"),
           ("Office Rent", "Indirect Expenses", "Indirect Expenses"), ("Realized Exchange Gain/(Loss)", "Indirect Expenses", "Indirect Expenses"),
           ("DOMAIN & SUBSCRIPTION CHARGES", "Indirect Expenses", "Indirect Expenses"), ("Bank", "Bank Accounts", "Bank Accounts")]


def make(tmp: Path, co: str) -> Path:
    """Sep and Oct 2026 day book for one company; the audit is run on September."""
    rows, k = [], 0

    def v(n, d, vt, vno, party, narr, legs, ccy=None):
        nonlocal k
        for led, amt in legs:
            k += 1
            rows.append(dict(source_file="Daybook.txt", period_from=date(2026, 9, 1), voucher_date=d, voucher_type=vt, voucher_no=vno,
                             reference=vno, party=party, narration=narr, voucher_guid=f"{co}-{n:08x}", ledger=led,
                             dr_cr="Dr" if amt < 0 else "Cr", debit=-amt if amt < 0 else None, credit=amt if amt > 0 else None,
                             amount=amt, fc_currency=ccy if led == party else None, fc_amount=amt / 100 if ccy and led == party else amt, line_no=k))

    d1, d2, d30, o1 = date(2026, 9, 1), date(2026, 9, 2), date(2026, 9, 30), date(2026, 10, 1)
    # a normal booking
    v(1, d1, "Online Booking", "INV/101", "Agent A", "INV/101 Mr.X 07-SEP-2026 09-SEP-2026 GRN-2609-1001", [("Agent A", -1000.0), ("SALES WEB ONLINE", 1000.0)])
    v(2, d1, "Online Purchase", "PUR/1", "Hotel Supplier", "INV/101 PUR/1 Mr.X 07-SEP-2026 09-SEP-2026 GRN-2609-1001", [("PURCHASE ONLINE", -900.0), ("Hotel Supplier", 900.0)])
    # a purchase with no sale, reversed by a debit note that carries no booking number (GRN's F02 case)
    v(3, d1, "Online Purchase", "PUR/2627/IND/9", "Hotel Supplier", "INV/109 PUR/2627/IND/9 Mr.Y 20-SEP-2026 22-SEP-2026 GRN-2609-3001", [("PURCHASE ONLINE", -127268.03), ("Hotel Supplier", 127268.03)])
    v(4, d2, "Debit Note", "DN/256", "Hotel Supplier", "DN/256 PUR/2627/IND/9 20-SEP-2026 22-SEP-2026 Mr.Y", [("Hotel Supplier", -127268.03), ("PURCHASE ONLINE", 127268.03)])
    # a miscellaneous sale with no booking number (allowed by GRN's rule)
    v(5, d2, "Sales", "OTH/1", "Agent B", "integration fee for the month", [("Agent B", -5000.0), ("SALES MISC", 5000.0)])
    # a miscellaneous sale that names no service: the ledger name alone does not make it the allowed exception
    v(12, d2, "Sales", "OTH/2", "Agent B", "SALES MISC INV RAISED Q2 FY 26-27 OTH/2", [("Agent B", -150000.0), ("SALES MISC", 150000.0)])
    # a transfer from one supplier to another with an exchange loss and no narration: a person's entry, so it stays a finding
    v(13, d2, "Journal", "J4", "Hotel Supplier", "", [("Hotel Supplier", -700000.0), ("COGNI CORE OU", 690000.0), ("Realized Exchange Gain/(Loss)", 10000.0)])
    # one foreign-currency party against the exchange ledger with no narration: GRN treats it as system-made
    v(14, d2, "Journal", "J5", "Roibos - GBP", "", [("Roibos - GBP", -5000.0), ("Realized Exchange Gain/(Loss)", 5000.0)], ccy="GBP")
    # the same entry on a rupee ledger cannot be an exchange difference: it is a write-off through the exchange ledger
    v(15, d2, "Journal", "J6", "Hotel Supplier", "", [("Hotel Supplier", -5000.0), ("Realized Exchange Gain/(Loss)", 5000.0)])
    # one bank payment entered twice under one voucher number, in Aman's bank narration layout (date, text, bank reference, amount)
    for n_ in (16, 17):
        v(n_, d2, "Payment", "PAY/7", "Hotel Supplier", "02-09-2026\tNEFT O/W-HOTEL SUPPLIER\tYESCX62480007389\t100,000.00", [("Hotel Supplier", -100000.0), ("Bank", 100000.0)])
    # a reference knock-off: one ledger, nets to nil, no narration, large
    v(6, d2, "Journal", "K1", "Agent A", "", [("Agent A", -900000.0), ("Agent A", 900000.0)])
    # a journal between two ledgers with no narration, large
    v(7, d2, "Journal", "J1", "Agent B", "", [("Office Rent", -600000.0), ("Agent B", 600000.0)])
    # month end: a card statement posting and a provision
    v(8, d30, "Journal", "J2", "CITI BANK CARD", "30-Sep-26 Airtel 52733.80 DR", [("Office Rent", -52733.8), ("CITI BANK CARD", 52733.8)])
    v(9, d30, "Journal", "J3", "COMMISSION PROVISION", "commission provision for Sept 2026", [("Office Rent", -80000.0), ("COMMISSION PROVISION", 80000.0)])
    # a foreign service with no reverse charge, paid on 1 October (GRN's F27 case)
    v(10, d30, "Journal", "COGNI", "COGNI CORE OU", "INVOICE NO. X-0004 OF COGNI CORE EURO 600", [("DOMAIN & SUBSCRIPTION CHARGES", -65862.0), ("COGNI CORE OU", 65862.0)])
    v(11, o1, "Payment", "P1", "COGNI CORE OU", "paid cogni", [("COGNI CORE OU", -65862.0), ("Bank", 65862.0)])
    db = pd.DataFrame(rows)
    lg = pd.DataFrame([dict(source_file="TrialBal.txt", period_from=d1, ledger=n, parent_group=p, primary_group=g, currency="INR",
                            bill_wise="No", opening=0.0, tally_col7=None, tally_col8=None, tally_col9=None, tally_col10=None,
                            tally_col11=None, ledger_guid=f"{co}-{i:08x}") for i, (n, p, g) in enumerate(LEDGERS)])
    mv = db.groupby("ledger").agg(debit=("debit", "sum"), credit=("credit", "sum"), lines=("ledger", "size")).reset_index()
    tb = pd.DataFrame([dict(nature="Balance Sheet", primary_group=g, parent_group=p, ledger=n) for n, p, g in LEDGERS]).merge(mv, on="ledger", how="left")
    tb[["debit", "credit"]] = tb[["debit", "credit"]].fillna(0.0)
    tb["lines"] = tb["lines"].fillna(0).astype("int64")
    tb["opening_dr"], tb["opening_cr"] = 0.0, 0.0
    net = tb.debit - tb.credit
    tb["closing_dr"], tb["closing_cr"] = net.clip(lower=0), (-net).clip(lower=0)
    out = tmp / "TB Output" / "parquet"
    out.mkdir(parents=True)
    for name, df in (("daybook", db), ("ledger", lg), ("trial_balance", tb)):
        df.to_parquet(out / f"{name}.parquet")
    return out.parent


def items(tmp: Path, co: str, monkeypatch) -> tuple[pd.DataFrame, object]:
    """Run September for the company and return the items every check listed."""
    got = {}
    orig = ia_report.Report.__init__

    def init(self, run, checks, ex, status):
        got["ex"] = ex.copy()
        orig(self, run, checks, ex, status)

    monkeypatch.setattr(ia_report.Report, "__init__", init)
    res = IARunner([make(tmp, co)], CONFIG, out_root=tmp / "out", date_from=date(2026, 9, 1), date_to=date(2026, 9, 30)).run()
    assert res.excel and res.excel.exists(), [c.detail for c in res.checks]
    return got["ex"], res


def of(ex, cid):
    return ex[ex.check_id == cid]


# ------------------------------------------------------------------ the split itself
def test_common_set_is_unchanged_without_a_company():
    view, checks = load_checks()
    assert "aman_knockoff" not in view and "JV5" not in [c.cid for c in checks]
    assert {c.meta["check_set"] for c in checks} == {"COMMON"}


@pytest.mark.parametrize("entity", ["DMCC", "INC", "DEFAULT", ""])
def test_dmcc_and_inc_change_only_the_checks_they_name(entity):
    """DMCC and INC replace a few checks (review of 09-12-2026); every other check, and the order, is the common one."""
    v0, base = load_checks()
    v1, own = load_checks(CFG, entity)
    assert v0 == v1 and [c.cid for c in base] == [c.cid for c in own]
    changed = {b.cid for b, o in zip(base, own) if b.sql != o.sql}
    assert changed == OWN.get(entity, set())
    assert {o.cid for o in own if o.meta["check_set"] != "COMMON"} == changed
    for b, o in zip(base, own):
        assert {k: x for k, x in b.meta.items() if k != "check_set"} == {k: x for k, x in o.meta.items() if k != "check_set"}, "the catalogue text is common"
    if entity in OWN:
        assert (CFG / entity / "README.md").exists() and (CFG / entity / "ia_checks.sql").exists()


def test_aman_replaces_and_adds_checks_and_keeps_the_order():
    _, base = load_checks()
    _, aman = load_checks(CFG, "AMAN")
    b, a = {c.cid: c for c in base}, {c.cid: c for c in aman}
    assert [c.cid for c in aman][:len(base)] == [c.cid for c in base], "a replaced check keeps its place, so F numbers do not move"
    assert [c.cid for c in aman][len(base):] == sorted(AMAN_NEW)
    assert {c.cid for c in aman if c.meta["check_set"] == "AMAN"} == AMAN_CHANGED | AMAN_NEW
    for cid in b:
        same = a[cid].sql == b[cid].sql and {k: v for k, v in a[cid].meta.items() if k != "check_set"} == {k: v for k, v in b[cid].meta.items() if k != "check_set"}
        assert same == (cid not in AMAN_CHANGED), cid
    assert all(a[c].applies == "AMAN" and a[c].t("finding") and a[c].t("how_it_works") and a[c].t("cannot_see") for c in AMAN_CHANGED | AMAN_NEW)
    guide = json.loads((CFG / "check_guide.json").read_text(encoding="utf-8"))
    guide.update(json.loads((CFG / "AMAN" / "check_guide.json").read_text(encoding="utf-8")))
    assert not [c.cid for c in aman if c.sql and c.cid not in guide], "every Aman check needs a teaching guide"
    g = guide["JV5"]
    assert g["puzzle"] and g["rule"] and len(g["ladder"]) >= 2 and len(g["quiz"]) == 2 and len(g["example"]) == 3 and len(g["innocent"]) == 2


# ------------------------------------------------------------------ the Aman changes, on one day book run as Aman and as DMCC
def test_aman_changes_from_grn_remarks_08_dec_2026(tmp_path, monkeypatch):
    ex, res = items(tmp_path, AMAN, monkeypatch)
    assert res.entity == "AMAN"
    # F11 / JV1 and JV5: the knock-off is not picked as a large journal; it is counted on its party
    assert "K1" not in set(of(ex, "JV1").vno) and "J1" in set(of(ex, "JV1").vno)
    k = of(ex, "JV5")
    assert len(k) == 1 and k.iloc[0].party == "Agent A" and k.iloc[0].amount == 900000.0 and "1 with no narration" in k.iloc[0].detail
    # F12 / JV2: the knock-off is not a no-narration finding, the two-ledger journal is
    assert set(of(ex, "JV2").vno) == {"J1", "J4", "J6"}, "the knock-off and the foreign-currency exchange journal are left out; the transfer and the rupee write-off are not"
    # F13 / JV3: the other side is named, and a card statement posting is told apart from a provision
    j = of(ex, "JV3").set_index("vno").detail
    assert j["J2"].startswith("Card statement posting, not a provision.") and "Other side: CITI BANK CARD" in j["J2"]
    assert j["J3"].startswith("RESULT: Provision.")
    # F02 / BC2: the debit note with no booking number is found and named
    b = of(ex, "BC2")
    assert list(b.booking_key) == ["GRN-2609-3001"] and "RESULT: Debit note DN/256 of 02-09-2026 reverses purchase PUR/2627/IND/9 of 01-09-2026 of this booking but carries no booking number" in b.iloc[0].detail
    # F08 / BP3: marked against GRN's own rule
    p = of(ex, "BP3").set_index("vno").detail
    assert p["OTH/1"].startswith("Allowed by GRN's rule") and p["DN/256"].startswith("RESULT: Breaks GRN's own rule")
    assert p["OTH/2"].startswith("RESULT: Miscellaneous sale with no service named")
    # F27 / TX6: no reverse charge in the file; paid on 1 October, so due in the October return
    t = of(ex, "TX6")
    assert list(t.vno) == ["COGNI"] and t.iloc[0].amount == 65862.0
    assert "The file holds no reverse-charge IGST posting for any supplier after 30-09-2026" in t.iloc[0].detail and "obtain the voucher" in t.iloc[0].detail
    assert "Paid on 01-10-2026, after the period, so the tax falls due in the return for Oct-2026: not late in this period" in t.iloc[0].detail
    # F45 / DP1: Aman's bank narration layout is read, so the payment entered twice is found; the same number used twice is listed with its value
    d = of(ex, "DP1")
    assert len(d) == 2 and set(d.vno) == {"PAY/7"} and "YESCX62480007389" in d.iloc[0].detail
    n2 = of(ex, "NS2")
    assert len(n2) == 2 and set(n2.amount) == {100000.0}, "a number used twice is a finding with its value, not a zero-value item"
    # the report itself: the knock-off list is information, so it is not a top finding, and the large-journal count leaves knock-offs out
    wb = openpyxl.load_workbook(res.excel)
    top = [[c for c in row] for row in wb["Top findings"].iter_rows(values_only=True)]
    below = next(i for i, row in enumerate(top) if row[0] and str(row[0]).startswith("4. Looked at and below"))
    at = [i for i, row in enumerate(top) if "Knock-off journals" in row]
    assert at and all(i > below for i in at), "the knock-off list is not ranked among the top findings"
    assert top[at[0]][5] == "n/a (information)"
    f11 = [n for n in wb.sheetnames if "Large journals" in n][0]
    assert str(wb[f11].cell(3, 3).value).startswith("In the period 2 manual journals"), wb[f11].cell(3, 3).value


def test_same_day_book_as_dmcc_gets_the_common_checks(tmp_path, monkeypatch):
    ex, res = items(tmp_path, DMC, monkeypatch)
    assert res.entity == "DMCC"
    assert of(ex, "JV5").empty and of(ex, "TX6").empty
    assert {"K1", "J1"} <= set(of(ex, "JV1").vno), "the common check still picks the knock-off"
    assert set(of(ex, "JV2").vno) == {"K1", "J1", "J4", "J5", "J6"}
    assert of(ex, "DP1").empty, "the common pattern does not read Aman's bank layout"
    assert len(of(ex, "NS2")) == 2
    assert set(of(ex, "JV3").detail.str[:10]) == {"Narration:"}
    assert "Debit note found" not in of(ex, "BC2").iloc[0].detail
    assert set(of(ex, "BP3").detail) == {"No GRN / BID / invoice reference in the narration"}
