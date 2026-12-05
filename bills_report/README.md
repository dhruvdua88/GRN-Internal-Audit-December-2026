# Bills outstanding statement (Python)

Builds a plain-language outstanding statement for a party group or ledger (for example Hotelbeds) from the
TDL bills exports. It is separate from the TB Builder app.

## Exports from Tally

Use `tally/DDCO_Tally_Exports_Final_v15.tdl`. Set the period with Alt+F2, then use one of these:

- **DDCO Export All:** tick the bills files.
- **DDCO Bills Outstanding CSV:** export each file on its own.

Export these files for the same group or ledger:

| File | What it holds |
|---|---|
| Bill history | Every bill allocation in the period: invoices, payments, notes, journals, with booking fields |
| Opening bills | Bills brought in before the books start (ledger opening bill-wise details) |
| Open bills | Bills still pending at the To date (a cross-check; not read by the scripts) |

For the full life of each bill, set From to the first day of the books.

## Run

```
python bills2xl.py "Creditors bill history <dates>.txt" hist.xlsx
python billreport.py hist.xlsx "Outstanding statement.xlsx" --opening "Creditors opening bills <dates>.txt" --books-from 2025-04-01 --base INR
```

- **`bills2xl.py`** reads the bill history export. It accepts layouts bills v1–v6 (13, 20 or 21 columns). It checks
  the rows and total against Tally's CONTROL line and writes the sheets Checks, Bill History and Per Bill.
- **`billreport.py`** adds the opening bills as raised bills and classifies every bill. The statuses are paid in
  full, part paid, not paid, closed by note, overpaid, and payment on account.
- The statement workbook has these sheets: Summary, Open Bills, Paid Bills, Payments, All Bills and Other Bills.
  Amounts are in each ledger's own currency, with base-currency columns alongside.

Requires `pandas`, `numpy`, `openpyxl` and `xlsxwriter`.
