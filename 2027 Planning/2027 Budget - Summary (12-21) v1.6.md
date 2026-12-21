# 2027 budget: summary

From the financial chat, Mon 12/21/2026, v1.6. This is Model v31, the goal budget (Ryan 12/21): core labor at the top of each scheduling range on walk-in sales with pay raises inside it, no labor budgeted on catering, training at 1% of sales, and cost of goods gliding to 28.5% by July (1899 to 30%, NMWA at its 2026 level). Underneath it is Model v30: the 12/11 budget with NMWA walk-in sales from museum visitors and conversion (12/15), and 2026 one-off days and holiday shifts taken out of the 2027 base (12/16), and Studio closed on Saturday April 17, 2027 for an event. Other Studio closures in 2027 (a few event days, and about a week in January or February for upgrades) are not in the budget because the dates are not set. Health care now has Claire and Josias enrolled (12/18). It is the baseline the Slipstream Share would be measured against. Ryan reviewed the assumptions on 12/18 and is keeping them for now.

## Result

| | 2026 (11 months actual, December projected) | 2027 budget |
|---|---|---|
| Net income, all entities | $164,537 | **$239,758** |
| After a $120K founder salary | | **$119,758** |
| Cafes (Studio, Downtown, NMWA) | $298,524 | $315,496 |
| Cafe Mgmt (1899 fee and incentive) | $66,975 | $74,150 |
| Commissary | -$43,533 | $3,044 |
| SRP | -$4,316 | $4,956 |
| Central | -$153,113 | -$157,888 |

The founder salary is before employer payroll tax (about $9,600 if paid as wages). The Commissary rises against 2026 mostly because its price increases move cost from the cafes to it; the cafes still come out ahead because of the cost of goods and labor goals.

## Sales

| Cafe | 2026 walk-in | 2027 walk-in | Growth | Built from | 2026 catering | 2027 catering |
|---|---|---|---|---|---|---|
| Studio | $585,154 | $633,326 | +8.2% | 2026 without one-off closures + price 3.2% + guests 4% | $3,375 | $8,000 |
| Downtown | $420,235 | $451,592 | +7.5% | 2026 without one-off closures + price 3.0% + guests 2.5% | $43,932 | $46,400 |
| 1899 | $189,864 | $236,996 | +24.8% | second-half 2026 run rate + price 3.2% + guests 7% | $6,854 | $10,000 |
| NMWA | $19,222 | $52,056 | +170.8% | 2026 museum visitors x conversion x average ticket, plus staff purchases | $67,826 | $74,600 |
| Total | $1,214,476 | $1,373,971 | +13.1% | | $121,986 | $139,000 |

## Cost lines by cafe, 2027

| Cafe | COGS | 2026 | Core labor, % of walk-in | Range | 2026 | Leadership | Training | Net income |
|---|---|---|---|---|---|---|---|---|
| Studio | 28.9% | 29.3% | 34.0% | 30 to 34% | 34.2% | 3.8% | 1.0% | $125,772 |
| Downtown | 29.2% | 31.3% | 36.3% | 32 to 36% | 37.6% | 4.5% | 1.0% | $93,437 |
| 1899 | 31.1% | 36.4% | 40.6% | 35 to 40% | 45.0% | 4.8% | 1.0% | $32,045 to MRP |
| NMWA | 26.5% | | staffing rule | | | | | $96,286 |

- **COGS** is a goal: from the v30 level in January (2026 cost ratios less the November 23 price increase) down to 28.5% of sales by July at Studio and Downtown, 30% at 1899, then held. It needs the menu prices, waste and vendor management to land; theoretical cost from the Menu & Costing workbook at December Commissary prices is the check. NMWA is at its 2026 level (26.5%).
- **Core labor** is gross wages (before tips are applied, pay raises included) at the top of each scheduling range on projected walk-in sales: the same number the team schedules to, and the same as the projections workbook's 2027 labor column (v1.19). Only slow months with minimum coverage (December, and August at Downtown and 1899) run above it. No labor is budgeted on catering. 2026 is Square timecards, the weekly report's basis.
- **Labor upside:** each point of core labor is worth $6,932 at Studio and $4,943 at Downtown, with tax. The midpoint of the ranges would add $25,388.

## How each cafe's 2027 line is built

| Line | How the budget sets it | Where to change it |
|---|---|---|
| Walk-in sales | Day by day in the projections workbook: the 2026 same weekday (one-off days and holiday shifts taken out), times menu price and guest growth. 1899 from its second-half 2026 run rate. NMWA from museum visitors x conversion x average ticket. | Projections workbook, 2027 tabs |
| Catering and events | A yearly plan per cafe, spread by the 2026 monthly shape. | Model Projections D39:D41 (NMWA row 14) |
| Cost of goods | Coffee, food and catering cost from 2026 ratios less the November price increase, then scaled to a monthly goal: 28.5% of sales by July at Studio and Downtown, 30% at 1899, NMWA 26.5%. | Model Projections rows 53 to 56 |
| Core labor (FOH) | Gross wages at the top of the scheduling range x projected walk-in sales, less expected card tips (the books show FOH net of tips). A monthly minimum covers slow months. Pay raises are inside the range, not added. | Model Projections D47:D50; workbook C3 on each 2027 tab |
| Leadership shifts (60130) | The people plan: shifts a week per leader x their rate x level timeline. | _pipeline/planning/people_package_2027.py |
| Training (60145) | 1% of sales. | Model Projections D51 |
| Payroll tax (60200) | The 2026 rate on sales, plus 9.46% on leadership pay and raises. It does not fall when labor falls, so it is slightly high now that raises sit inside the range (about $2,000). | Model income statements D51 |
| Health (60255) | Employer share of the company plan, all booked at Downtown. | Model Projections row 36 |
| Other costs | Supplies, paper and merchant fees as a % of sales; fixed costs and rent from 2026 with growth. | Model income statements, columns D and E |

## How the earlier budget (v30) ended up below 2026

Each step from 12/2 to 12/18 was checked against the company total, which kept rising, so no one saw that every cafe was below 2026 on its own. Three things did it:

1. **Labor was set on the wrong base.** Following the 12/2 direction (top of range, less tips, plus tax, training and admin), the model applied the range to total sales including catering, and then added the pay raises on top of the range. The team schedules gross wages, raises included, against walk-in sales, so the budget sat 1 to 4 points above what the team was asked to hit. At Downtown that was about $10,800 for catering alone.
2. **Cost of goods carried no improvement.** On 12/2 the instruction was that improvement could not be counted on, so the budget only took out the menu price increase. Food cost rose from the Commissary price increases, catering cost was added as its own line, and at NMWA catering cost was counted twice (a model error: 37% against 26% in 2026).
3. **Training at 1.5%** against 0.4% to 1.2% actual, and the leadership plan as new money with nothing offsetting it at cafe level.

The checks now in place: every budget version is compared cafe by cafe to 2026 on prime profit, and the budget's core labor is tied to the projections workbook's labor column, so the budget and the team's scheduling target cannot drift apart.

## People plan in the budget

| Line | New money against 2026 |
|---|---|
| Leadership shifts: 6.5 a week, 8 from July | $27,171 |
| Level moves on the +3 / +4.50 / +6 chart | $18,201 |
| LM1 at +8: Gee January, Colin March, Eli July | $8,662 |
| Hospitality 2: +$0.50 on floor shifts, half the team, all year | $6,239 |
| Health care at 35%, Claire and Josias added | $6,808 |
| Mo 5% from mid-January | $4,024 |
| Ines 5% from June 1 | $1,807 |
| **Total** | **$72,912** |

## 1899 and MRP

1899 sales $246,996; cafe profit to MRP $32,045; fees to Slipstream $60,000 plus $12,350 incentive. **MRP's net cost averages $3,359 a month** ($40,305 for the year), against about $4,475 a month in 2026.

To lower it further: COGS from 31.1% to 30% is worth $229 a month; core labor from 40.6% to the 37.5% midpoint is worth $669 a month. Both together would bring MRP to about $2,460 a month.

## Slipstream Share

Not in the budget: it pays only on results better than this budget. Q2 to Q4 cafe sales are $1,113,671, so each point better is $11,137: $5,568 to the team, $6,095 with employer tax.

## Still open

1. Theoretical COGS from the Menu & Costing workbook at December Commissary prices, to confirm the 28.5% glide is reachable.
2. Slipstream Share: go or no go, and the guardrails.
3. 1899 catering at $10,000: set by the financial chat, not yet confirmed by Ryan.
4. Whether Downtown and 1899 close December 24 to 31, 2027, as they did in 2026 (the budget assumes yes).
5. Studio closures without dates: a handful of event days and about a week in January or February for upgrades. Not in the budget. A normal Studio week is about $12,000 of sales and roughly $3,500 of profit.
6. Re-read the price increase in mid-January with four clean weeks, as your price study says.

## Health care detail

Employer share goes from 25% to 35%. Claire and Josias join at the same cost as Michelle and Mo today, taken as the current bill, so the premium doubles from $13,618 to $27,237 a year. Slipstream pays $9,533 in 2027 against $2,725 in 2026, $6,808 more. Of the 2027 cost, $4,766 is for the two new people.

## Comments from the financial chat

1. **This is now a goal budget, not a cushion.** Core labor sits at the range tops (34.0% at Studio, 36.3% at Downtown, 40.6% at 1899, against 2026 34.2%, 37.6% and 45.0%) with the pay raises absorbed, and COGS has to reach 28.5% by July. Missing either costs real money, and the Slipstream Share pays only above this budget.
2. **The cushion is thin.** $119,758 after the founder salary is about 8% of cafe sales. Prices are already in place, so the risk sits in guest growth (4% at Studio, 2.5% at Downtown) and in hitting the cost goals.
3. **NMWA is concentrated.** It earns $96,286, second only to Studio, and $74,600 of its sales is catering from one client.
4. **1899 does not reach the MRP goal on this budget.** Net cost stays about $3,359 a month even with strong sales growth. Getting it lower needs the COGS and labor moves above, or a separate plan.
5. **Freeze the budget once, at the December close in mid-January.** That pass picks up December actuals (December 2026 is still a projection in the base), the first clean read on the price increase, theoretical COGS and any closure dates. After that it should not move, so the Share and monthly variances have a fixed baseline.

