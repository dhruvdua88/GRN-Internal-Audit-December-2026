# GRNCONNECT DMCC: own check set

Nothing here yet: GRNCONNECT DMCC runs the common checks (`ia_config/ia_checks.sql`, `checks.csv`, `check_guide.json`) exactly as before.

When GRN's remarks on the DMCC checks arrive, put the changes in this folder and nowhere else:

- `ia_checks.sql`: a check with the same ID as a common check replaces it for DMCC only; a new ID is added for DMCC only.
- `checks.csv`: the report wording for those checks (same columns as the common catalogue).
- `check_guide.json`: the teaching guide for any new check.

See `ia_config/AMAN/` for a worked example.
