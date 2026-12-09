# Aman Travels: own check set

The common checks (`ia_config/ia_checks.sql`, `checks.csv`, `check_guide.json`) run for every company. The files in this folder
are read only when the company's audit code is AMAN.

- `ia_checks.sql`: a check with the same ID as a common check replaces it for Aman; a new ID is added for Aman.
- `checks.csv`: the report wording for those checks (same columns as the common catalogue). A replaced check keeps its place and its F number; a new check goes after the common ones.
- `check_guide.json`: the teaching guide for checks that are new here.

## What differs from the common set

Source: GRN's remarks on the September 2026 check logic (mail of 08-12-2026, sheet "Aman Travels"), each tested on the Apr-Oct 2026 day book.

| Check | Change for Aman |
|---|---|
| BC2 (F02) | Finds a supplier debit note with no booking number through the purchase number it quotes, names it, and says when the item is a rebooking (old purchase reversed, new one booked). |
| BP3 (F08) | Each line is marked against GRN's own rule: a BID on every sale and purchase, except miscellaneous sales whose narration names the service. |
| JV1 (F11) | Reference knock-off journals (one ledger, net nil) are not picked. |
| JV2 (F12) | Knock-offs and journals of one foreign-currency party against the exchange ledger are not listed. A rupee ledger taken to the exchange ledger stays listed. |
| JV3 (F13) | Each line names the other side and says whether it is a provision, a card statement posting, payroll or a bill. |
| JV5 (new) | Knock-off journals counted party by party, for information. |
| TX6 (F27) | Searches the rest of the file for a later reverse-charge entry and for the payment date. Says when the file has no reverse-charge posting at all after the period, and when the payment (so the tax) falls after the period. |
| DP1 (F45) | Reads the bank reference from Aman's bank narration layout (date, text, reference, amount). Before this the check read only gateway order numbers. |
