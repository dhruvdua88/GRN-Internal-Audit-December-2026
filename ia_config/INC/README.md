# GRNCONNECT INC: own check set

GRNCONNECT INC runs the common checks (`ia_config/ia_checks.sql`, `checks.csv`, `check_guide.json`), except the checks written in this folder.

Changed for INC (review of the September 2026 report against the Apr-Oct 2026 day book, 09-12-2026):

| Check | What changed | September 2026 |
|---|---|---|
| DP1 (same bank reference on two vouchers) | The JP Morgan reference (`TRN:`, `IMAD`, `SSN`) is read from the narration. Before this the check read no INC bank reference at all. | none found, now tested |
| JV3 (month-end journals) | The fortnightly payroll journals (salary, withholding, social security, Medicare) are left out. | 58 lines to 32 |
| SD1 (stay date far ahead), in `ia_config/thresholds.csv` | `sd1_months_ahead` is 12 for INC (9 before). | 61 lines to 4 |

GRN's own remarks on the INC checks are still awaited. When they arrive, put the changes in this folder and nowhere else:

- `ia_checks.sql`: a check with the same ID as a common check replaces it for INC only; a new ID is added for INC only.
- `checks.csv`: the report wording for those checks (same columns as the common catalogue).
- `check_guide.json`: the teaching guide for any new check.

See `ia_config/AMAN/` for a worked example.
