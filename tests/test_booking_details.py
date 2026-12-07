"""Booking id / guest / check-in / check-out read from the narration of the voucher that raised a bill."""
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "bills_report"))
import booking_details as bd  # noqa: E402

T = pd.Timestamp


def one(narr, bill_date="2026-03-10", **extra):
    raised = pd.DataFrame([{"Ref": "L|B1", "Voucher Date": T(bill_date), "Narration": narr, **extra}])
    return bd.details(raised).loc["L|B1"]


def test_comma_layout_with_placeholder_checkout():
    r = one("SKT/63702,SHIVSEHGAL,12 Mar 26,13 Mar 26,270-2873264,BID-4943908 0001")
    assert (r["Check-in"], r["Check-out"], r.Nights) == (T("2026-03-12"), T("2026-03-13"), 1)
    assert (r["Booking ID"], r.Guest, r["Supplier Ref"], r["Invoice No"]) == ("BID-4943908", "SHIVSEHGAL", "270-2873264", "SKT/63702")
    r = one("SKT/08351,NITINCHOUDHARY,21 May 25,01 Jan 00,194-4214202,BID-4257748 0001", "2025-05-01")
    assert r["Check-in"] == T("2025-05-21") and pd.isna(r["Check-out"])        # "01 Jan 00" is a fill-in


def test_dash_dates_empty_checkout_and_us_dates():
    r = one("2526/IN/357,ARGHYA BISWAS,22-Apr-25,24-Apr-25,218-3391918,GRN-202412-1630032", "2025-04-10")
    assert (r["Check-in"], r["Check-out"], r["Booking ID"]) == (T("2025-04-22"), T("2025-04-24"), "GRN-202412-1630032")
    r = one("2526/IN/7009,Manish Gupta,26-Oct-25,,228-3589356,GRN-T-202510-006069", "2025-10-20")
    assert r["Check-in"] == T("2025-10-26") and pd.isna(r["Check-out"]) and r["Supplier Ref"] == "228-3589356"
    r = one("2526/SKT/33460,RAGHAVGUPTA,9/30/2025 0:00,10/3/2025 0:00,321-10134534,BID-4547494", "2025-09-20")
    assert (r["Check-in"], r["Check-out"]) == (T("2025-09-30"), T("2025-10-03"))   # month first, both dates


def test_spaced_layout_and_tally_field_wins():
    r = one("2526IND/85 PUR/2526/IND/83 INR agent Mr.pawandeep singh 13-JUL-2026 14-JUL-2026 hotelbeds "
            "GRN-2510-10186 148-5821219", "2026-07-01")
    assert (r["Check-in"], r["Check-out"], r["Booking ID"], r["Supplier Ref"]) == \
        (T("2026-07-13"), T("2026-07-14"), "GRN-2510-10186", "148-5821219")
    r = one("SKT/1,X,12 Mar 26,13 Mar 26,9,BID-1", **{"Booking ID": "BID-777"})
    assert r["Booking ID"] == "BID-777"


def test_misreads_are_left_blank():
    assert pd.isna(one("SKT/1,X,12 Mar 26,10 Mar 26,9,BID-1")["Check-out"])     # check-out before check-in
    assert pd.isna(one("SKT/1,X,12 Mar 26,12 Jun 26,9,BID-1")["Check-out"])     # over 60 nights
    assert pd.isna(one("SKT/1,X,12 Mar 19,13 Mar 19,9,BID-1")["Check-in"])      # years away from the bill
    assert pd.isna(one("Write off Approval Email Attached")["Check-in"])
