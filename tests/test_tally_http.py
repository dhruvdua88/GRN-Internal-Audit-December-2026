"""Offline tests for tally_http (no Tally needed): number parsing, reply decoding, and that the
written ledger file is read back by the engine with the same figures."""
from datetime import date

import pytest

import tally_engine as te
import tally_http as th


@pytest.mark.parametrize("txt,val", [("1,234.50", 1234.5), ("(-)0.01", -0.01), ("-12", -12.0), ("", 0.0),
                                     ("100.00 Dr", -100.0), ("100.00 Cr", 100.0)])
def test_number_parsing(txt, val):
    assert th._f(txt) == val


def test_number_parsing_rejects_garbage():
    with pytest.raises(th.TallyError):
        th._f("12 GBP @ 5")


def test_decode_utf16_and_strip_bad_chars():
    xml = "<DATA><ROW><N>A &amp; B&#4;\x01 Ltd</N></ROW></DATA>"
    for raw in (xml.encode("utf-16"), xml.encode("utf-16-le"), xml.encode("utf-8")):
        assert th.TallyClient._decode(raw) == "<DATA><ROW><N>A &amp; B Ltd</N></ROW></DATA>"


def test_tally_date_text():
    assert th._td(date(2026, 9, 1)) == "1-Sep-2026"
    assert th._d("1-Sep-26") == date(2026, 9, 1)


def test_written_file_reads_back_in_engine(tmp_path):
    g = "59b9cb5c-0f2d-44f7-b12d-6a2dfb6d7be6-0000"
    rows = [th.LedgerRow('Cash "Main"', "Cash-in-Hand", "Cash-in-Hand", "AED", "No", g + "0001",
                         opening=-100.0, debits=50.0, credits=20.0, closing=-130.0),
            th.LedgerRow("Sales", "Sales Accounts", "Sales Accounts", "AED", "No", g + "0002",
                         opening=100.0, debits=0.0, credits=30.0, closing=130.0)]
    p = th.write_v13(rows, tmp_path / "led.txt", "X & Co", date(2026, 9, 1), date(2026, 9, 2))
    tf = te.detect(p)
    assert tf.problem is None and tf.kind == "ledger"
    assert (tf.from_date, tf.to_date, tf.footer_count) == (date(2026, 9, 1), date(2026, 9, 2), 2)
    t = te.parse_ledgers(tf).to_pandas()
    assert tf.rejects == 0 and len(t) == 2
    cash = t.set_index("ledger_guid").loc[g + "0001"]
    # engine layout: opening, col8 opening, col9 debits (negative), col10 credits, col11 closing
    assert (cash.opening, cash.tally_col8, cash.tally_col9, cash.tally_col10, cash.tally_col11) == \
        (-100.0, -100.0, -50.0, 20.0, -130.0)
    assert cash.tally_col8 + cash.tally_col9 + cash.tally_col10 == cash.tally_col11
