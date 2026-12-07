# Bills outstanding statement (Python)

Builds a plain-language outstanding statement for a party group or ledger (for example Hotelbeds) from the
TDL bills exports. It is separate from the TB Builder app.

## Exports from Tally

Use `tally/DDCO_Tally_Exports_Fast_v16.tdl` (menu items end in "(fast)"), or `tally/DDCO_Tally_Exports_Final_v15.tdl`
as the fallback. Load one of them, never both. Set the period with Alt+F2, then use one of these:

- **DDCO Export All:** tick the bills files. In the fast TDL, "One file per month" writes one bill history file
  per calendar month.
- **DDCO Bills Outstanding CSV:** export each file on its own.

Export these files for the same group or ledger:

| File | What it holds |
|---|---|
| Bill history | Every bill allocation in the period: invoices, payments, notes, journals, with booking fields |
| Opening bills | Bills brought in before the books start (ledger opening bill-wise details), always read at the books start, plus one "Unallocated opening" row per ledger for opening not in bill-wise details |
| Open bills | Bills still pending at the To date (a cross-check; not read by the scripts) |
| Ledgers | Tally's balance per ledger at the To date, in base and in the ledger's own currency (for the Tie sheet) |

For the full life of each bill, and for the tie to Tally, set From to the first day of the books.

From TDL final v15.1 (layout bills v7), the bill history has a row with Bill Type "Unallocated" for any part of a
ledger line not set against a bill. A group export no longer repeats a voucher that touches two ledgers of the
group; when `bills2xl.py` reads an older export, it drops those repeated blocks and counts them on the Checks sheet.

## Run

```
python bills2xl.py "Creditors bill history <dates>.txt" hist.xlsx
python bills2xl.py "<folder with the monthly files of ONE side>" hist.xlsx
python bills2xl.py "Creditors bill history 1-Apr-25 to 30-Apr-25.txt" "Creditors bill history 1-May-25 to 31-May-25.txt" hist.xlsx
python billreport.py hist.xlsx "Outstanding statement.xlsx" --opening "Creditors opening bills <dates>.txt" --books-from 2025-04-01 --base INR --ledgers "Ledgers <dates>.txt" --open "Creditors open bills <dates>.txt"
```

- **`bills2xl.py`** reads the bill history export. It accepts layouts bills v1–v7 (13, 20 or 21 columns). It checks
  the rows and total against Tally's CONTROL line and writes the sheets Checks, Bill History and Per Bill.
  Give it one file, several files, or a folder (every `*bill history*.txt` in it). Several files must be the same
  scope and company for periods that follow each other, such as the monthly files of the fast TDL: they are put in
  date order and read as one history, with From taken from the first file and To from the last. Files that overlap
  stop the run; a gap between two files is reported on the Checks sheet ("Periods of the files"). A "Files" sheet
  lists each file with its own CONTROL rows and total. The last argument is always the workbook to write.
- **`billreport.py`** adds the opening bills as raised bills and classifies every bill. The statuses are paid in
  full, part paid, not paid, closed by note, overpaid, and payment on account.
- The statement workbook has these sheets: Summary, Open Bills, Paid Bills, Payments, All Bills and Other Bills,
  plus **Tie** with `--ledgers`. For each ledger, Tie compares opening bills + bill history with Tally's closing. It
  makes the comparison in base currency and in the ledger's own currency, and shows the rate Tally used. A foreign
  ledger that ties in its own currency but not in base differs by Tally's revaluation at that rate. The Movement
  columns (opening at From + history = closing) work for any period.
  Amounts are in each bill's own currency (an INR ledger can hold a few USD bills), with base-currency columns alongside: Bill Amount, Paid Amount and Outstanding each have a base column (as booked, at each voucher's rate). With --open, Tally Pending and Tally Pending INR give Tally's own pending amount per bill (forex at Tally's current rate, so per ledger they add up to the closing), and Check vs Tally flags bills that differ. Payments show their currency and base amount.

Requires `pandas`, `numpy`, `openpyxl` and `xlsxwriter`.

**Direct tie (`--open`).** For each ledger, the Tie sheet shows Tally's closing minus its own pending bills (from the
Open bills file). Zero means every rupee of the closing is in an open bill. Any other figure is an amount not in a
bill: on account, or opening balance missing from the bill-wise details. Export the Ledgers file with From = the first
day of the books, and the sheet also shows the ledger opening minus the opening bills. On Hotelbeds (5-Aug-26) every
ledger is 0.00, except INR (-3,470.01) and GBP (+42.54); both of those are opening differences.


## Internal-audit sheets and the app tab (Dec 2026)

`billreport.py` also writes, for internal audit:

- **Reconciliation**: per ledger, in base currency, positive on the ledger's natural side.
  - A: open bills as booked;
  - B: bills where Tally differs, plus bills only in Tally;
  - D: forex revaluation to Tally's rate;
  - C = A + B + D: open bills per Tally;
  - F: on account;
  - G: opening balance not in the opening bills (only when the books file starts on the books start date);
  - H = C + F + G: balance per bill-wise details;
  - I: books balance;
  - **J = I − H: unexplained, must be nil** (tolerance 1).
- **Party Ageing**, **Red Flags** (rules in `FLAG_RULES`; each bill also gets a Flags column), **Schedule III Ageing** (by bill date) and **Bill Differences**.

New options:
- `--ledger-parquet` takes the books balance from a TB Output `ledger.parquet` instead of `--ledgers`. Its To date comes from the folder name, or from `--ledger-to`.
- `--json` writes the key results for the app.

The app's **Outstanding** tab (`outstanding_report.py`) runs `bills2xl.py` and `billreport.py` on the dropped files.

## Booking details per bill: check-in / check-out (Dec 2026)

Every bill gets these columns from the narration of the voucher that raised it (`booking_details.py`):
- Booking ID, Guest, Check-in, Check-out, Nights, Supplier Ref, Invoice No;
- Stay read from: which layout matched.

How it reads them:
- Payments are never read, and opening bills have no voucher.
- The narration layouts are in **`booking_formats.yaml`**. They are tried in order and the first match wins. To add a supplier's layout, write a regex with named groups, using `{DATE}` for any date.
- Tally fields named under `fields:` (e.g. `Booking ID`) win over the narration.
- Fill-in dates such as "01 Jan 00", a check-out before check-in, a stay over 60 nights, or a date years away from the bill are left blank.

Derived columns:
- Days since check-out, on open bills;
- Paid Days after Check-out, on paid bills.

Red flags:
- **Stay after To date**: cut-off, a bill for a stay not yet taken.
- **Open after check-out over 90 days**.

Hotelbeds 1-Apr-25 to 5-Aug-26: check-in read on 99.7% of bills, check-out on 95-98%. The rest have "01 Jan 00" or no date.
