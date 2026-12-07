# Improvements to make

Review date: 7 Dec 2026. Source: a Gemini review of the core Python, with every item in Part A checked by hand against the code at the commit this file was added in. Line numbers refer to that commit.

Work through Part A first. Each item is small. Add a test in `tests/` for each fix and run `pytest` before pushing.

## Part A: confirmed bugs (do these)

### A1. Book-check query counts "Difference" rows as errors
`ia_report.py:413`, in `_gate_books`.

```sql
where coalesce(t.nature,'')<>'Difference' and abs(...debit...)>0.01 or abs(...credit...)>0.01
```

`AND` binds tighter than `OR`, so the "not Difference" filter only applies to the debit test. Any Difference row with a credit mismatch still gets counted, which can raise a false WARN.

Fix: put brackets around the two `abs()` tests:

```sql
where coalesce(t.nature,'')<>'Difference'
  and (abs(coalesce(t.debit,0)-coalesce(x.dr,0))>0.01 or abs(coalesce(t.credit,0)-coalesce(x.cr,0))>0.01)
```

Test: a trial balance with a Difference row that has a credit amount should give `diff == 0`.

### A2. File paths pasted into SQL break on apostrophes
`tally_engine.py:634` and `:649`.

```python
self.con.execute(f"CREATE VIEW d AS SELECT * FROM read_parquet('{db_path.as_posix()}')")
```

DuckDB fails if a folder name contains `'` (for example `D:\Clients\O'Brien\...`).

Fix: escape the quote, e.g. `db_path.as_posix().replace("'", "''")`, at both lines. Check whether `ia_report.py` builds SQL from paths the same way, and fix it there too if it does.

Test: run the engine with a temp folder whose name contains an apostrophe.

### A3. Ledgers with no bills are always added as "Supplier"
`bills_report/billreport.py:563`.

```python
reco.loc[len(reco)] = {'Ledger': n_, 'Side': 'Supplier', ...}
```

If the scope is Sundry Debtors, a debtor ledger with a balance but no bill-wise entries is labelled Supplier. Its sign in the reconciliation then comes out reversed.

Fix: work out the side the same way lines 104–105 do. If the scope group is a debtors group, or the ledger closing is a debit balance, use `'Customer'`. Otherwise use `'Supplier'`.

Test: a debtor ledger with a closing balance and no bills should show `Side == 'Customer'`.

### A4. Layout version is compared as text
`bills_report/bills2xl.py:74`.

```python
if cd.get('Layout', '').lower() < 'bills v7':
```

Text comparison gives `'bills v10' < 'bills v7'` as True, so a future v10 export would be treated as pre-v7 and go through the duplicate-block removal.

Fix:

```python
m = re.search(r'v(\d+)', cd.get('Layout', ''), re.I)
if not m or int(m.group(1)) < 7:
```

Test: assert that layouts `bills v6`, `bills v7` and `bills v10` give the right result.

### A5. Mid-year warning assumes an April year
`tally_engine.py:844`.

```python
mid_year = not (of.from_date.month == 4 and of.from_date.day == 1)
```

Companies with a January–December year (overseas subsidiaries) get a false "mid-year" warning on every full-year run.

Fix: add `fy_start_month` per company in `subsidiaries.yaml` (default 4) and compare against it.

### A6. "Open" buttons crash when Excel or the file association is missing
`app.py:325`, `:646`, `:859`, `:952`, all unguarded `os.startfile(...)`.

Fix: write one small helper that tries `os.startfile(path)`. On `OSError` it shows a `messagebox` with the full path and opens the parent folder instead. Use it at all four places.

### A7. Database connection not closed on failure
`ia_report.py:293`. `con.close()` only runs on success. If the Excel write raises, the DuckDB connection stays open, and on Windows the `.duckdb` file stays locked until the app closes.

Fix: wrap everything after `duckdb.connect()` in `try/finally`. In the `finally`, join the booking-profit thread and close `con`.

### A8. Stray backspace character in the user guide
`HOW TO USE.txt:38`. It contains a literal backspace (`\x08`) where `bills_report\booking_formats.yaml` was meant, because `\b` was written in a Python string. Replace it with the correct path text.

## Part B: suggestions from the review (not yet checked, judge each one)

Before changing anything here, confirm the problem exists.

| # | Area | Where | Suggestion |
|---|---|---|---|
| B1 | Money | `tally_engine.py` `_build_tb` | Amounts are summed as float64. Consider summing whole paise (int) or DuckDB `DECIMAL(18,2)` to avoid rounding drift on very large day books. |
| B2 | Correctness | `tally_engine.py` `parse_daybook` | The `repeat_lines` duplicate check keys on (guid, ledger, drcr, amount). A genuine voucher with two identical lines could trip the FAIL on a small file. Consider adding line number to the key. |
| B3 | Correctness | `bills_report/billreport.py` | Dates are parsed with a fixed `'%d-%b-%y'` format. A 4-digit year in Checks or opening bills would crash it. Reuse `tally_engine.parse_date`. |
| B4 | Tally HTTP | `tally/ddcb_http_pull.py` | Sends UTF-8 where `tally_http.py` sends UTF-16, so non-English ledger names could break. It also doesn't catch `ET.ParseError`. Reuse `tally_http.TallyClient` instead of its own transport. |
| B5 | Speed | `bills_report/billreport.py` | `groupby('Ref').apply(agg)` runs Python once per bill, which is slow on 50k+ bills. Replace it with a vectorised `groupby().agg()`. |
| B6 | Structure | `billreport.py`, `bills2xl.py` | Both run all their code at import time, so `outstanding_report.py` has to start them as subprocesses. Wrap them in functions with an `if __name__ == "__main__"` block and call them directly. |
| B7 | Structure | `ia_report.py` | One large file handles checks, Excel output and XML post-processing. Split it into runner, Excel and booking-profit modules. |
| B8 | Structure | `app.py` | The three tab classes repeat about 150 lines (results tree, drag-drop, queue polling, open). Move that into one base tab class. |
| B9 | Windows | `app.py` `log_error`, `tally_engine.py` `_work_dir` | Writing next to the app or the input file fails on read-only locations (Program Files, network shares). Fall back to Documents\TB Builder Output, as `ia_report.py` `_out_dir` already does. |
| B10 | Robustness | `ia_report.py` `_inject_rows` | Edits the xlsxwriter XML by string slicing, and `tmp.replace(path)` fails if Excel or antivirus is holding the file. Retry briefly on `PermissionError` and add a test that reopens the output in openpyxl. |
| B11 | Error handling | `ia_report.py` `_run_checks` | `except Exception: pop = None` hides a broken `population_sql` in `checks.csv`. Report it as a WARN in the "Audit checks run" control check. |
| B12 | Tests | `tests/` | No tests for `ddcb_http_pull.py`, unusual paths, non-April years, or Difference rows in `_gate_books`. Cover these along with the Part A fixes. |

Not covered by this review: the TDL files, `checks.csv`, `check_guide.json`, most of `ia_checks.sql`, and the existing tests.
