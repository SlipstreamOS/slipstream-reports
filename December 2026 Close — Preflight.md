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

## Posted after the 26 November JEs (Ryan's adjustments, 12/1 evening)
- `Adj2-Nov26` (10685): $300 chemicals and $250 general supplies Downtown to 1899; printing and postage $299.59 from Central split evenly to Downtown, Studio, 1899. Downtown had no chemicals expense in November (it sits at Studio, $1,297.72), so Downtown chemicals now reads -$300. Flagged to Ryan.
- `SRP-1899-Kegs-Nov26` (10686): SRP undercharged 1899 by 2 kegs of concentrate, $550. Transfers tab col AC updated (concentrate 4,430; 1899 SRP purchases 2,289).
- `Inv-DT-Adj-Nov26` (10687): Oct 31 Downtown retail bags corrected 42 to 18 (24 x $9 = $216): DR Opening Balance Equity, CR Downtown Coffee Purchases.
- `IncentFee-A-Nov26` (10688) and `IncentFee-B-Nov26` (10689): 1899 sales 16,722.50, NI 3,432.65, incentive fee 836.13 (5% of sales), owner share 2,596.52.
- Ryan (12/1): Claude now calculates the incentive fee and posts both JEs every close, before the Coefficient refresh. Then give him the cash transfers.
- Cash transfers given to Ryan: GHC6 to GHC3, $836.13 (incentive) and $4,875.33 (Inter-company AP - GHC6 balance). After he moves the cash: post `Cash move` JE DR Inter-company AP - GHC6 4,875.33 @1899 / CR Inter-company AR - GHC3 4,875.33 @Downtown, and the payroll clearing JE 8,322.35 (DR Penn 1899 Payroll Clearing @1899 / CR Inter-company AR - GHC3 @Downtown) if he wants Claude to post it.
- To look at: Penn 1899 Payroll Clearing carries -50,834.52 (only 8,322.35 is November), and Inter-company AR - GHC3 will go negative after the cash move because the Transfers JE credits AP - GHC6 against AR - COMM and AR - SRP.

## Year end: raise with Ryan at the start of this close
- **Inventory method and taxes (Ryan asked on 12/1 to be reminded).** Remind him to ask his CPA how the switch to inventory-based COGS is treated on the 2026 return: (1) whether the October 31 baseline, booked to Opening Balance Equity and already deducted when purchased, is picked up as income or handled as an accounting method change, and (2) whether the return follows the books or keeps expensing purchases.
- Have ready for the CPA: the October 31 baseline by entity, the November change (about $2,740 lower expense across cafes and Commissary, including the $216 Downtown retail bag correction), and the December change once counts are in. Full-year P&L effect = December 31 count minus October 31 baseline.

## Carried from the November reports (12/1 night)
- **Loyalty pull gap: closed 12/2.** November 15 to 30 was backfilled from Square on 12/2 (2,078 events; the ledger now holds 4,530 November events through 11/30). Every trading day at Downtown, Studio and 1899 has loyalty visits; NMWA returned zero as expected. `analyze_loyalty.py 2026-11` was rerun and November monthly report v1.1 (docx and PDF, repo root and the Drive month folder) carries the full month in Section 6: 4,191 visits (October 4,758), 1,697 members (1,816), 38.5% of walk-in tickets (37.6%). Only the loyalty text, the masthead note and the loyalty caveat changed from v1.0. The Saturday runbook in CLAUDE.md now has the loyalty step, so the 12/5 run should pull the week of 11/29 itself.
- **Model v21:** one hand correction on `QBO - Central` (L23, L26, L30, L42): $321 of Amtrak moved from unnumbered "Travel" to 61280 after the Coefficient refresh. The December refresh will carry the same values. Do not post to the unnumbered Travel account (id 20) again; use 61280 (id 12).
- **Sales store:** Nov 29 and 30 were added from a two-day bundle (`deltas/delta_2026-11-29_2026-11-30`); the Saturday 12/5 run replaces those days. The from-tenders bundle counts gift card sales as net sales and carries no discount names, so NMWA staff and member purchases could not be split for November.
- **Ops Metrics:** Downtown weekend set to 0 by hand (a $100 eGift card sale on Sunday 11/29).
- **NMWA report:** waiting on November guest counts (Ryan emailed Carin 12/1), reasons for the 11/4, 11/14 and 11/25 closures, and the December event calendar for page 4.
- **1899 report:** Ryan writes Next Steps; December projection ($12,400) looks low, see the internal review.
- **JLL report:** November "Other" excludes an $80 invoiced item.
- **Chemicals (12/2):** Ryan confirmed the $300 shared cleaning supplies came from Studio, not Downtown. The Adj2-Nov26 credit line was moved to Studio in QuickBooks and the same $300 was corrected by hand on `QBO - Downtown` and `QBO - Studio` in model v21 (November NI: Downtown $7,784.34, Studio $9,835.87).
- **NMWA cafe days:** Thursday to Sunday; Wednesdays only on community days.
- **Projections v1.12 (12/2, Ryan approved):** December raised at Downtown ($26,674 to $28,114), 1899 ($12,400 to $14,187) and NMWA ($3,025 to $5,214; Thursday to Sunday plus community days Dec 6 and 9, closed Dec 25, open days per NMWA's calendar); Studio unchanged. Downtown open Dec 23 then closed through Jan 1; 1899 closed from Dec 23. The edited file is `Projections/2026 Projections.xlsx` in the repo; the Drive copy was replaced on 12/2 with a new file (id 1XUWVSNNUJkR4WqzB6J5QlHhPxi6ei6x5); the old one is renamed "v1.11 (superseded 12-2)". The connector cannot overwrite a Drive file, so each projections change means a new file and a new id in CLAUDE.md.
- **Model v21 Projections tab (12/2):** December sales inputs raised to match Projections v1.12: Downtown N6 28,114, 1899 N7 14,187, NMWA N8 5,214 (Studio unchanged at 40,875, which already differed from the workbook's 39,815). 1899 owner report rebuilt on it.
- **Model v21 projection inputs (12/2, Ryan approved):** Commissary and SRP `% drv` inputs replaced with September to November actual ratios (they were 5% placeholders). Commissary food share set to 38.48% of cafe food sales (November share times the 21.2% price increase effective Dec 1; prices also rose 17.7% from October to November), COGS inputs restated at December prices (about 40.6% of revenue), labor at the floor, delivery 5.5%, occupancy $1,975, and a stray 7.01% Bank Charges driver (D48) set to 0. SRP roasted 8.65% and concentrate 6.54% of cafe coffee sales, green coffee 36%, supplies 6.86%, repairs 3.25%, shipping 6.49%, paper goods 0. Cafe food COGS inputs were not raised for the Commissary price increase. Change with `_pipeline/monthly/scripts/patch_model_inputs.py`.
- **Projections v1.13 (12/2):** workbook extended through 2027 with a `<Cafe> 2027` tab per cafe (`_pipeline/monthly/scripts/extend_projections_2027.py`; rerun replaces the 2027 tabs). 2026 Sales Actual (col J) filled from the sales store for Aug 30 to Nov 30. Studio 2027 = 2026 base x 0% growth, Downtown x 5%, 1899 = 54.56% of Downtown, NMWA = $248 regular day and $747 community day, Thursday to Sunday. The weekly scripts still read the `2026` tabs; switch them to the `2027` tabs for the first week of January.
- **Model v21 2027 sales (12/2):** Projections tab now has 2027 months in O:Z, and row 35 on the four cafe tabs (AF:AQ) pulls walk-in sales from it plus the catering line (`model_2027_from_projections.py`). Rows 20 to 23 (transactions and ticket) for 2027 no longer drive sales. Cafe labor and COGS `% drv` inputs for 2027 are still the old ones (Studio labor 38%, Downtown 42% of sales against about 29% actual): waiting on Ryan's choice of actuals or targets.
- **Model v21 cafe labor inputs (12/2, Ryan's method):** FOH labor `% drv` (D48) = top of the core labor range less average card tips: Studio 34% - 12.3% = 21.7%, Downtown 36% - 12.8% = 23.2%, 1899 40% - 11.2% = 28.8%. Payroll tax, admin (3%, 1899 2%), training (1%) and health lines unchanged and added on top. NMWA unchanged (staffing rule).
- **Projections v1.14 and model inputs, round 3 (12/2, Ryan):** NMWA 2027 regular day $225, community Sunday $670, community Wednesday $525 (2027 walk-in $57,990). Model: NMWA 2027 catering = $500 a month plus $8,500 NMWA Nights except Jun, Jul, Aug, Dec (Projections tab row 14, O:Z); cafe management 4% and training 1.5% of sales; FOH labor = MAX(% of sales, floor in E48) with placeholder floors Studio $9,470, Downtown $7,640, 1899 $5,170 (90% of the average month; Ryan to give real minimums and better management estimates); coffee COGS inputs at Sep to Nov actuals, food COGS at Sep to Nov actuals plus 3.4 points for the Commissary price increase, catering COGS 35% (1899 40%); Commissary occupancy $2,125. Rerun order when projections change: `extend_projections_2027.py`, recalc with soffice, `model_2027_from_projections.py <model> <recalculated projections> '<floors json>'`.
- **Model v21 Central annual columns (12/2):** on `Income Statement - Central`, the 2026 FY and 2027 FY cells for rows 38 to 46 all summed row 33 (a copy error), which understated total net income in the FY columns by $7,599 (2026) and $11,314 (2027). Each now sums its own row. All other tabs' FY columns equal the sum of their months.
- **Transfers billed from the wrong location (12/2):** seven unpaid Square invoices titled "gng food" were issued from the 1899 location to Slipstream NMWA (000024 to 000030, $366.55 incl. $31.50 from October) for grab and go food that Downtown sent. Booked as `DT-NMWA-GnG-Nov26` (JE 10693): Food Purchases debit NMWA, credit Downtown. Model v21 `QBO - Downtown` and `QBO - NMWA` corrected by hand to match (November NI: Downtown $8,150.89, NMWA $13,024.70); monthly report reissued as v1.2. **At every close, search Square invoices at all four locations for ones billed to another Slipstream cafe, not only Downtown's.**

## Retail tea added to the inventory baseline (12/7/2026)

- Downtown missed retail tea in the 11/30 count, and it was never in the 10/31 baseline. Ryan's 12/7 count: 2 Wild Tree Yunnan Red Box, 3 Carrot Ginger Box, 4 Meadow Box, 6 A Box of Botanical. Square shows no retail tea sold at Downtown 12/1 to 12/7 (last sale 11/17), so 11/30 on hand equals the 12/7 count.
- Posted JE `Inv-DT-RetailTea-N26` (id 10715), dated 11/30: DR Coffee Inventory $229.00, CR Opening Balance Equity $229.00, Downtown. Booked to the baseline (equity), not November COGS: the last Song Tea purchase was 7/27/2026, so this stock was on hand before the baseline. November P&L, the model and the reports do not change.
- Cost is an estimate: 50% of Square retail ($28, $22, $24, $40). True up when Ryan or Mo gives the Song Tea wholesale prices.
- Studio (12/8): Ryan's count 5 Snow Jasmine Box, 5 Meadow Box, 5 Song Red Box. Square: none sold 12/1 to 12/7; one Meadow Box sold 12/8 (if the count was taken after that sale, 11/30 Meadow was 6, a $12 difference, not adjusted). Posted JE `Inv-St-RetailTea-N26` (id 10718), dated 11/30: DR Coffee Inventory $215.00, CR Opening Balance Equity $215.00, Studio. Same baseline treatment and 50% of retail costs ($38, $24, $24).
- The food and beverage task had already added the three Studio retail box items to the count app (I0165 Snow Jasmine, I0166 Meadow, I0167 Song Red) and entered 5 / 5 / 5 on Studio's November count. It posted nothing in QuickBooks. Downtown's boxes (Wild Tree Yunnan Red, Carrot Ginger, A Box of Botanical, and Meadow at Downtown) are not in the app yet.
- `November Inventory Counts v3.xlsx` and `inventory_nov26.json` now include the retail tea (opening and closing both raised, November change unchanged). QuickBooks ties at 11/30: Coffee Inventory $11,465.64, Food Inventory $6,269.00. Use v3 as the opening for the December valuation.
- At the December count, retail tea boxes must be counted at every cafe (add the items to the count app), valued at the same unit costs.

## T-shirts and hats (Ryan, 12/15/2026)
- Shirts were ordered in December on a credit card (not in QuickBooks yet as of 12/15) and some were delivered to each cafe. Tracking sheet: Google Sheet "T-shirt inventory 2026" (id 1ktBj6sKLqhe6EhV0nWxsA7zOaFy_1wpT5vkeJ8phw_g); snapshot saved at `_pipeline/monthly/data/merch/tshirt_inventory_2026-12-15.csv`.
- Counts on 12/15: 162 shirts received. 79 sent out: Studio 27, Downtown 25, 1899 Penn 25, other 2 (for Mo). 83 left over, stored at SRP. Hats: 7 received, Downtown 4, 1899 Penn 3, none left.
- The sheet's own check shows 144 expected (72 per design) against 162 counted: Coffee Deserve Better 67 (5 short), Slipstream Logo 95 (23 over). Compare with the vendor invoice before setting a unit cost.
- Treatment (Ryan, 12/15): the shirts are SRP inventory, and cafes order them from SRP the way they order coffee. So the card charge is an SRP purchase; the 79 shirts and 7 hats already delivered are transfers from SRP to Studio, Downtown and 1899 (1899's share is the owner's cost); the 83 left over are SRP inventory on 12/31.
- At close: find the card charge, get the unit cost from the vendor invoice, book the transfers for the delivered shirts and hats, and add the leftover shirts to the SRP inventory count. Open with Ryan: the price SRP charges the cafes (cost or a markup), where the 2 shirts for Mo go, and whether cafes sell them (then unsold shirts are counted in each cafe's December inventory).

## Projections v1.16 and Model v27 (12/15/2026)
- NMWA 2027 walk-in = museum visitors x conversion x average ticket, plus NMWA staff purchases per open day (Ryan: base it on conversion, the monthly report KPI). New tab `NMWA Visitors`; columns V:AG on `NMWA 2027`; script `_pipeline/monthly/scripts/nmwa_visitor_projection.py`. Inputs by day type from September to November 2026. 2027 = $51,724 (was $57,990 on flat day values), conversion 10.1%. Rerun the script when the museum sends attendance for Dec 14 to 31, 2026: those days use 2025 as the base for now.
- Studio, Downtown and 1899 2027 tabs match the 12/11 budget (Studio growth 7.93%, Downtown 6.16%, 1899 = 53.4% of Downtown).
- Model v27 = v25 with Projections!O5:Z8 set from the workbook (`model_set_2027_sales.py`).
- Drive: the projections workbook is replaced by a new file each version; the current id is in CLAUDE.md.

## Projections v1.17 and Model v28 (12/16/2026)
- Ryan asked for a check that 2027 does not blindly repeat 2026. It did in places: each 2027 day took its sales from the same weekday in 2026, including storm closures and the Studio closure in November.
- `_pipeline/monthly/scripts/projections_oneoffs_2027.py` moves the 2026 base date (blue, with a v1.17 note in the 2027 Notes column) for one-off low days and for the July 4 and New Year's Eve weeks. Studio: Jan 24 and 25, Feb 22, Mar 22, Jul 3, 4 and 16, Nov 15 and 16, Dec 30. Downtown: Jan 25 to 28, Feb 22, Mar 15, May 30, Jul 1 and 2, Dec 30. 1899 follows Downtown; its ratio is reset so the year stays $237,000.
- NMWA: visitor counts from the storm days (Jan 22 to Feb 1 and Feb 22 to 23, 2026) are replaced by the median of the same weekday in the weeks around them; Christmas Eve and New Year's Eve use the same date in 2025.
- 2027 walk-in: Studio $637,185, Downtown $451,592, 1899 $236,996, NMWA $52,056. Model v28 net income $181,737.
- Not confirmed with Ryan: why Studio was low on Mar 23 and Jul 17 and closed Nov 16 and 17, 2026, why Downtown was low on Mar 16, 2026, and whether Downtown and 1899 close Dec 24 to 31, 2027 as they did in 2026.

## Projections v1.18 and Model v29 (12/16/2026)

- Ryan: Studio closes Saturday April 17, 2027 for an event. `_pipeline/monthly/scripts/projections_closures_2027.py` sets that day's 2027 Sales Proj to a blue 0 (v1.18 note). Add a line to its CLOSED list when Ryan gives another date, then rerun `model_set_2027_sales.py` on a new model version.
- Not planned, on Ryan's instruction, because the dates are not known: a handful more Studio closure days in 2027, and about a week closed in January or February 2027 for upgrades. Ask for dates at each close until they are set. A normal Studio week is about $12,000 of sales.
- 2027 walk-in: Studio $633,326, Downtown $451,592, 1899 $236,996, NMWA $52,056. Model v29 net income $180,603.
- Still unanswered from the 12/16 audit: why Studio was low on March 23 and July 17, 2026 and Downtown on March 16, 2026; whether Studio's November 16 and 17, 2026 closure was the upgrade work; whether Downtown and 1899 close December 24 to 31, 2027.

## Model v30 and budget summary v1.5 (12/18/2026)

- Ryan 12/18: Claire and Josias signed up for health care at the same cost as Michelle and Mo today. Priced as the current DC Health Link bill ($1,134.86 a month) again for the two of them, employer share 35%: $9,533 for 2027 (Projections row 36, `model_set_health_2027.py`). Check the January DC Health Link bill against $2,269.72 a month and the ADP deductions against 65% of it.
- Ryan is keeping the other budget assumptions for now. Model v30 net income $177,426. Plan: freeze the budget once at the December close (December actuals, price increase read, theoretical COGS, closure dates), then leave it fixed.
- Budget summary v1.5 is the version shared with the 2027 planning chat.

## Model v31, Projections v1.19, budget summary v1.6 (12/21/2026)

- Ryan 12/21: the v30 budget had every cafe below 2026 on prime profit. Rebuilt as a goal budget (Model v31): core labor = gross wages incl. raises at the range top (Studio 34%, Downtown 36%, 1899 40%) on walk-in sales, no labor on catering, training 1%, COGS gliding to 28.5% by July (1899 30%, NMWA 26.5%). Projections workbook C3 on the 2027 tabs set to the same range tops (Studio was 36%, 1899 50%).
- Result: every cafe ahead of 2026 on prime profit; 2027 net income $239,758 ($119,758 after the founder salary).
- Rule from now on: the budget's core labor must equal what the team schedules to (gross wages vs projected walk-in, projections workbook labor column); every budget version is checked cafe by cafe against 2026 prime profit.
- At the December close: check theoretical COGS (Menu & Costing workbook, December Commissary prices) against the 28.5% glide.

## Model v32 replaces v31 (12/21/2026, later)

- Ryan rejected the goal budget: labor must be built on real hours and schedules, training stays 1.5%, COGS 28.5% is a stretch only, budget must be realistic. Model v32: core labor = hours x rate (`core_labor_hours_2027.py`), COGS back on the v30 basis, NMWA held at 26.7%. 2027 net income $201,264.
- Findings Ryan must decide on: (1) on 2026 hours plus raises core labor is Studio 34.6%, Downtown 38.9%, 1899 41.7% of walk-in, above the ranges; the Sep templates fit the ranges but need 8 / 20 / 10 fewer hours a week. (2) The Commissary price increases move an estimated $40K to $48K a year onto the cafes, so Studio and Downtown prime profit is below 2026 as booked.
- At the December close: measure the real Commissary charge by cafe for December (Commissary food sales by cafe against each cafe's food sales) and reset each cafe's food cost ratio; rerun `core_labor_hours_2027.py` with full December timecards; check the December 38.5% Commissary ratio (D21 on the Commissary income statement).
- Projections workbook v1.19 still shows range tops as the 2027 labor target (C3); update it when Ryan decides on the ranges.

## Budget accepted in principle: Model v34 (12/21/2026, end of day)

- Ryan: likes the realistic budget; scheduling targets stay as they are (Studio 30 to 34%, Downtown 32 to 36%, 1899 35 to 40%); 1899 labor left as budgeted; prime cost for the cafes = COGS + core labor only (leadership and training outside); NMWA COGS 35% of walk-in + catering at its 2026 rate; 1899 management fee fixed at $5,000.
- Shared with the 2027 planning chat: `2027 Location Financial Summary - 2026 and 2027 Budget (12-21) v1.2.md` (no pay detail).
- Model v34: 2027 net income $202,297. Projections workbook C3 (range tops) is right as is.

## Model v35: Commissary at a $7,500 loss (12/21/2026)

- Ryan: a $5K to $10K Commissary loss for 2027 is more realistic than breakeven. v35 lowers the Commissary food sales share from 38.48% to 36.24% of cafe food sales with cost dollars unchanged. Cafe food cost not changed. 2027 net income $191,753.
- Checked in Square 12/21: October to November Commissary prices rose 18 to 19% like for like (matches 17.7%); November volume was 24% below October at constant prices. December Commissary orders are not in Square until the close.
- At the December close: measure the December price increase item by item against November (the 21.2%), December Commissary sales as a share of cafe food sales, by cafe, and true up the Commissary and the cafes' food cost together.
