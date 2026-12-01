# December 2026 Close: Preflight

Carried from the November 2026 close (Dec 1, 2026).

## Small Planes rent credit
- November JE `SRP-SmallPlanes-Nov26` debited Rent Liability $2,685.74 for green coffee transferred to Small Planes (Las Esmeraldas 1 bag, Kebena 2 bags, Danilo Perez 10 lb).
- Ryan (12/1): Small Planes will likely take it by not charging December rent ($1,900.00) and crediting the balance ($785.74) on the next bill.
- So expect no SRP rent payment in December and about $1,114.26 the month after. Still book `SRP-Rent` at $1,900.00 each month. Do not treat the missing payment as an open item.

## SRP inventory
- SRP roasted, packed and finished stock is in the inventory app's stock tables (`stock_lot`, `stock_adjust` with reason "Month end inventory"), not in `month_count`. Green coffee and packaging are only on the SRP inventory sheet.
- Check the sheet's "Previous Month inventory" and "Purchases" inputs every close. The December 2026 tab carried stale values (27,724.64 and 7,052.17) and showed 11,709.85 instead of 7,118.98.

## Inventory counts
- Studio tea and bulk coffee jumped in November with no matching purchase found. Confirm bag sizes with Studio before the December count.
- NMWA: Ryan is checking for missing Downtown to NMWA transfers.
- Items first counted in November (NMWA sodas, chips, snacks, drinkable yogurt) were not in the October baseline.

## Still open from November
- Model sync, validation and reports wait on the import and the Coefficient refresh.
- 1899 payroll clearing JE (Ryan posts): $8,322.35.
- NMWA $5,041 and 1899 $5,100 November fee payments were late; watch for two payments in December.
- Downtown BID $3,000 deposit (11/19) sits in Cash on hand. $1,500 (Macy's 11/21, invoice 001411) was recognized in November by `DT-Macys-Nov26`, with balancing entry `DT-MacysRev-Dec26` dated 12/1 already in the November import. Build the December Downtown Sales JE as normal with the full $3,000 check tender: the balancing entry leaves December with its own $1,500 (12/5 Frosted at Franklin Park) and clears Cash on hand. Do not add another adjustment.
- Downtown to NMWA food transfers were not invoiced in November (Ryan: will do better in December). Check Downtown invoices to the other cafes in Square and book them with the transfers.
- Tea is held at the Oct 31 quantity in the November valuation (HOLD_TEA in inventory_nov26.py). Song Tea's last purchase was 7/27/26. Get real bag sizes before valuing the December count.

## JE posting (changed at the November close)
- Ryan (12/1): Claude posts the month's JEs directly in QuickBooks through the QuickBooks Labs connector. He no longer imports the CSV.
- November: all 26 JEs posted 12/1 as JournalEntry ids 10659 to 10684, DocNumber = JournalNo, each total checked against the build. Payloads saved in `November Sales JEs/je_payloads_posted_nov26.json`. The CSV stays in the repo as the record; do not import it.
- Method: build the CSV as usual, map account names to ids and locations to ids, search first so nothing is posted twice, post one JournalEntry per JournalNo, check each returned total.
