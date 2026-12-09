# GRNCONNECT DMCC: own check set

GRNCONNECT DMCC runs the common checks (`ia_config/ia_checks.sql`, `checks.csv`, `check_guide.json`), except the checks written in this folder.

Changed for DMCC (review of the September 2026 report against the Apr-Oct 2026 day book, 09-12-2026):

| Check | What changed | September 2026 |
|---|---|---|
| BP3 (trading entry with no booking number) | Card-fee invoices of the `INV2627DMCCCF/` series, monthly accrual journals on the PLB, Tech Platform and Commission ledgers, and ORC reversal journals that quote the supplier's itinerary number of one purchase are no longer listed. | 478 lines to 28 |
| SD1 (stay date far ahead), in `ia_config/thresholds.csv` | `sd1_months_ahead` is 12 for DMCC (9 before): forward bookings up to a year ahead are normal for DMCC. | 81 lines to 14 |

GRN's own remarks on the DMCC checks are still awaited. When they arrive, put the changes in this folder and nowhere else:

- `ia_checks.sql`: a check with the same ID as a common check replaces it for DMCC only; a new ID is added for DMCC only.
- `checks.csv`: the report wording for those checks (same columns as the common catalogue).
- `check_guide.json`: the teaching guide for any new check.

See `ia_config/AMAN/` for a worked example.
