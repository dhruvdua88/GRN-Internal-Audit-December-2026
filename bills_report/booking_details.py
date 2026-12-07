"""Booking details of a bill (booking id, guest, check-in, check-out, supplier ref) from the voucher that raised it.

Tally keeps the stay dates in the narration. The layouts are in booking_formats.yaml (tried in order, first match
wins); Tally fields named there (e.g. Booking ID) win over the narration when filled.
"""
from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd

CFG = Path(__file__).with_name("booking_formats.yaml")
# a date, optionally followed by a time ("9/30/2025 0:00" as Excel writes it)
DATE_RE = r"(?<!\d)\d{1,2}[ \-/](?:[A-Za-z]{3,9}|\d{1,2})[ \-/]\d{2,4}(?!\d)(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?"
_FMTS = ("%d %b %y", "%d-%b-%y", "%d/%b/%y", "%d %b %Y", "%d-%b-%Y", "%d/%b/%Y", "%d/%m/%Y", "%d/%m/%y",
         "%d-%m-%Y", "%d-%m-%y", "%d %B %Y", "%d %B %y", "%d-%B-%Y", "%d-%B-%y")
_US = ("%m/%d/%Y", "%m/%d/%y")
COLS = ["Booking ID", "Guest", "Check-in", "Check-out", "Nights", "Supplier Ref", "Invoice No", "Stay read from"]


def load(cfg: Path = CFG) -> dict:
    import yaml
    c = yaml.safe_load(cfg.read_text(encoding="utf-8")) or {}
    c["_compiled"] = [(f.get("name", f"format {i + 1}"), re.compile(f["pattern"].replace("{DATE}", DATE_RE), re.I))
                      for i, f in enumerate(c.get("formats") or [])]
    c["_floor"] = pd.Timestamp(str(c.get("placeholder_before") or "2001-01-01"))
    return c


def to_date(s, us: bool = False) -> pd.Timestamp | None:
    """Day first (12/03/2026 = 12 March); us=True reads month first (9/30/2025)."""
    s = re.sub(r"\s+\d{1,2}:\d{2}(?::\d{2})?$", "", re.sub(r"\s+", " ", str(s or "")).strip())
    for f in (_US if us else _FMTS):
        try:
            return pd.Timestamp(datetime.strptime(s, f))
        except ValueError:
            pass
    return None


def _us_pair(a: str, b: str) -> bool:
    """Both dates of a stay are written the same way: month first when either can only be read month first."""
    return any(to_date(x) is None and to_date(x, us=True) is not None for x in (a, b) if x)


def parse(narr: str, cfg: dict) -> dict:
    """-> {invoice, guest, check_in, check_out, supplier_ref, booking_id, format} from one narration."""
    n = str(narr or "")
    for name, rx in cfg["_compiled"]:
        m = rx.search(n)
        if m:
            g = {k: (v or "").strip() for k, v in m.groupdict().items()}
            g["format"] = name
            return g
    return {}


def details(raised: pd.DataFrame, cfg: dict | None = None) -> pd.DataFrame:
    """raised: one row per bill with columns Ref, Voucher Date, Narration (+ Tally fields named in the config).
    -> DataFrame indexed by Ref with COLS."""
    cfg = cfg or load()
    flds = cfg.get("fields") or {}
    floor, span = cfg["_floor"], float(cfg.get("max_years_from_bill") or 3) * 365.25
    max_n = int(cfg.get("max_nights") or 60)
    rows = {}
    for r in raised.to_dict("records"):
        p = parse(r.get("Narration"), cfg)
        bdate = r.get("Voucher Date")
        us = _us_pair(p.get("check_in", ""), p.get("check_out", ""))

        def dt(v):
            d = v if isinstance(v, (pd.Timestamp, datetime, date)) and not pd.isna(v) else to_date(v, us)
            if d is None or pd.isna(d):
                return None
            d = pd.Timestamp(d)
            if d < floor or (pd.notna(bdate) and abs((d - pd.Timestamp(bdate)).days) > span):
                return None
            return d

        def fld(k):
            c = flds.get(k) or ""
            v = r.get(c) if c else None
            return None if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == "" else v

        ci = dt(fld("check_in")) or dt(p.get("check_in"))
        co = dt(fld("check_out")) or dt(p.get("check_out"))
        if ci is not None and co is not None and (co < ci or (co - ci).days > max_n):
            src = p.get("format", "") + (" - check-out before check-in" if co < ci else f" - over {max_n} nights") \
                + ", check-out left blank"
            co = None
        else:
            src = p.get("format", "") if (p.get("check_in") or p.get("check_out")) else ""
        if fld("check_in") or fld("check_out"):
            src = "Tally fields" + (" + " + src if src else "")
        bid = fld("booking_id") or p.get("booking_id") or ""
        bid = re.sub(r"\s+\d{4}$", "", str(bid)).strip()          # "BID-4943908 0001" -> "BID-4943908"
        rows[r["Ref"]] = {"Booking ID": bid, "Guest": str(fld("guest") or p.get("guest") or "").strip(),
                          "Check-in": ci, "Check-out": co,
                          "Nights": (co - ci).days if ci is not None and co is not None else None,
                          "Supplier Ref": p.get("supplier_ref", ""), "Invoice No": p.get("invoice", ""),
                          "Stay read from": src}
    out = pd.DataFrame.from_dict(rows, orient="index", columns=COLS)
    for c in ("Check-in", "Check-out"):
        out[c] = pd.to_datetime(out[c])
    out["Nights"] = pd.to_numeric(out["Nights"])
    return out
