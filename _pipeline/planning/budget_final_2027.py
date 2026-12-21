#!/usr/bin/env python3
"""2027 budget summary from the recalculated Model v25 (~/rc). Writes 2027 Planning/2027 Budget - Summary (12-21) v1.6.md"""
import openpyxl,os,json,warnings
from openpyxl.utils import column_index_from_string as ci
warnings.simplefilter('ignore')
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'
wb=openpyxl.load_workbook(os.path.expanduser('~/rc/Slipstream Consolidated Model 2026 v34.xlsx'),data_only=True)
HR=json.load(open(D+'core_labor_hours_2027.json')); PK=json.load(open(D+'package_2027_numbers.json')); LG=json.load(open(D+'labor_gross_2026_2027.json')); a=PK['cases']['a']; TAX=PK['tax']; MT=0.087
C=wb['Consolidated']; g=lambda ref: float(C[ref].value or 0)
def s(cafe,r,a_='AF',b_='AQ'): ws=wb[f'Income Statement - {cafe}']; return sum(float(ws.cell(r,c).value or 0) for c in range(ci(a_),ci(b_)+1))
d=lambda x: ("-" if x<-0.5 else "")+f"${abs(x):,.0f}"
MG={'Studio':100,'Downtown':102,'1899':101}; TR={'Studio':101,'Downtown':103,'1899':102}; TIP={'Studio':0.123,'Downtown':0.128,'1899':0.112}; RNG={'Studio':'30 to 34%','Downtown':'32 to 36%','1899':'35 to 40%'}; TOP={'Studio':34,'Downtown':36,'1899':40}
ni=g('AT106'); ni26=g('AS106'); inc=sum(float(wb['Income Statement - Cafe Mgmt'].cell(20,c).value or 0) for c in range(ci('AF'),ci('AQ')+1))
mo=PK['mo']['raise_']*(1+MT); ines=PK['ines']['raise_']*(1+MT); H=PK['health']; tot=a['days_new']+a['levels']+a['lm']+mo+ines+H['added']+a['hospitality2']
o=[]; w=o.append
w("# 2027 budget: summary\n")
w("From the financial chat, Mon 12/21/2026, v1.9. This is Model v34, the realistic budget (Ryan 12/21): core labor built from hours and rates, training at 1.5%, cost of goods on 2026 ratios with the menu price increase taken out and the Commissary price increases in (NMWA at 35% of walk-in sales, catering cost at its 2026 rate). The 28.5% cost of goods figure is a stretch target, not in the budget. Underneath it is Model v30: the 12/11 budget with NMWA walk-in sales from museum visitors and conversion (12/15), and 2026 one-off days and holiday shifts taken out of the 2027 base (12/16), and Studio closed on Saturday April 17, 2027 for an event. Other Studio closures in 2027 (a few event days, and about a week in January or February for upgrades) are not in the budget because the dates are not set. Health care now has Claire and Josias enrolled (12/18). It is the baseline the Slipstream Share would be measured against. Ryan reviewed the assumptions on 12/18 and is keeping them for now.\n")
w("## Result\n")
w("| | 2026 (11 months actual, December projected) | 2027 budget |\n|---|---|---|")
w(f"| Net income, all entities | {d(ni26)} | **{d(ni)}** |")
w(f"| After a $120K founder salary | | **{d(ni-120000)}** |")
for lab,ref in (('Cafes (Studio, Downtown, NMWA)','96'),('Cafe Mgmt (1899 fee and incentive)','102'),('Commissary','100'),('SRP','101'),('Central','103')):
    w(f"| {lab} | {d(g('AS'+ref))} | {d(g('AT'+ref))} |")
w("\nThe founder salary is before employer payroll tax (about $9,600 if paid as wages). The Commissary rises against 2026 mostly because its price increases move cost from the cafes to it; that cost now sits in the cafes.\n")
w("## Sales\n")
w("| Cafe | 2026 walk-in | 2027 walk-in | Growth | Built from | 2026 catering | 2027 catering |\n|---|---|---|---|---|---|---|")
basis={'Studio':'2026 without one-off closures + price 3.2% + guests 4%','Downtown':'2026 without one-off closures + price 3.0% + guests 2.5%','1899':'second-half 2026 run rate + price 3.2% + guests 7%','NMWA':'2026 museum visitors x conversion x average ticket, plus staff purchases'}
tw6=tw7=tc6=tc7=0
for c in ('Studio','Downtown','1899','NMWA'):
    w6=s(c,35,'S','AD')-s(c,30,'S','AD'); w7=s(c,35)-s(c,30); c6=s(c,30,'S','AD'); c7=s(c,30); tw6+=w6; tw7+=w7; tc6+=c6; tc7+=c7
    w(f"| {c} | {d(w6)} | {d(w7)} | {100*(w7/w6-1):+.1f}% | {basis[c]} | {d(c6)} | {d(c7)} |")
w(f"| Total | {d(tw6)} | {d(tw7)} | {100*(tw7/tw6-1):+.1f}% | | {d(tc6)} | {d(tc7)} |")
w("\n## Cost lines by cafe, 2027\n")
w("| Cafe | COGS | 2026 | Core labor, % of walk-in | Range | 2026 | Leadership | Training | Net income |\n|---|---|---|---|---|---|---|---|---|")
t_=lambda c,y,f: sum(x[f] for x in LG[c][y]); ACT={c:round(100*t_(c,'2026','core')/t_(c,'2026','walkin'),1) for c in ('Studio','Downtown','1899')}; LB={}
for c in ('Studio','Downtown','1899'):
    S=s(c,35); Wk=t_(c,'2027','walkin'); core=100*t_(c,'2027','core')/Wk; LB[c]=(core,Wk)
    w(f"| {c} | {100*s(c,43)/S:.1f}% | {100*s(c,43,'S','AD')/s(c,35,'S','AD'):.1f}% | {core:.1f}% | {RNG[c]} | {ACT[c]}% | {100*s(c,MG[c])/S:.1f}% | {100*s(c,TR[c])/S:.1f}% | {d(s(c,96)) if c!='1899' else d(s(c,89))+' to MRP'} |")
w(f"| NMWA | {100*s('NMWA',43)/s('NMWA',35):.1f}% | | staffing rule | | | | | {d(s('NMWA',96))} |")
w("\n- **COGS** is the 2026 cost ratios with the November 23 menu price increase taken out and the Commissary price increases in. The two are about the same size, so cost of goods % does not fall at Studio. The stretch target stays 28.5%; it is not budgeted. NMWA is 35% of walk-in sales plus catering cost at its 2026 rate (17.1% of catering sales).")
w("- **Core labor** is hours x rate: the core hours worked on each day's 2026 base date, plus template hours where sales move up a tier, at current rates plus the pay plan raises. See the table below. No separate labor for catering.")
w("- **Training** is 1.5% of sales.\n")
w("## Core labor from hours, against the ranges\n")
w("| Cafe | Budget hours | Rate | Raises | Core wages | % of walk-in | Range (max) | On the Sep 2026 templates | Hours above the templates |\n|---|---|---|---|---|---|---|---|---|")
hh=lambda c,f: sum(x.get(f,0) for x in HR[c]['months']); RGX={'Studio':'30 to 34% (36%)','Downtown':'32 to 36% (38%)','1899':'35 to 40% (42%)'}
for c in ('Studio','Downtown','1899'):
    w(f"| {c} | {hh(c,'hours'):,.0f} | ${HR[c]['rate']:.2f} | {d(hh(c,'raises'))} | {d(hh(c,'wages'))} | **{100*hh(c,'wages')/hh(c,'walkin'):.1f}%** | {RGX[c]} | {100*hh(c,'wages_template')/hh(c,'walkin'):.1f}% | {hh(c,'hours')-hh(c,'hours_template'):,.0f} ({(hh(c,'hours')-hh(c,'hours_template'))/52:.0f} a week) |")
w("\n**The ranges do not hold on 2026 hours once the raises are in.** Studio is just over the top of its range, 1899 over the top, and Downtown is above its 38% maximum. The September templates fit the ranges, but need about 8 fewer hours a week at Studio, 20 at Downtown and 10 at 1899 than 2026 actually used. Downtown's hours also produce about $46,000 of catering that the walk-in % does not count.\n")
w("Decision needed: move the ranges to where real hours land (about Studio 31 to 35%, Downtown 35 to 39%, 1899 37 to 42%), or keep the ranges and ask the cafes to schedule to the templates. The budget carries 2026 hours either way; scheduling to the templates would be worth about $9,000 at Studio, $23,000 at Downtown and $12,000 at 1899.\n")
w("## How each cafe's 2027 line is built\n")
w("| Line | How the budget sets it | Where to change it |\n|---|---|---|")
w("| Walk-in sales | Day by day in the projections workbook: the 2026 same weekday (one-off days and holiday shifts taken out), times menu price and guest growth. 1899 from its second-half 2026 run rate. NMWA from museum visitors x conversion x average ticket. | Projections workbook, 2027 tabs |")
w("| Catering and events | A yearly plan per cafe, spread by the 2026 monthly shape. | Model Projections D39:D41 (NMWA row 14) |")
w("| Cost of goods | Coffee and food cost from 2026 ratios less the November menu price increase, with food cost raised for the Commissary price increases; catering cost as a % of catering sales. NMWA: 35% of walk-in sales plus 17.1% of catering sales. | Model income statements D37, D39, D41; Projections D43:D45 and row 56 |")
w("| Core labor (FOH) | Hours x rate by month (2026 hours on each base day, template step-ups, current rates, pay plan raises), less expected card tips because the books show FOH net of tips. | Model Projections rows 63 to 71; _pipeline/planning/core_labor_hours_2027.py |")
w("| Leadership shifts (60130) | The people plan: shifts a week per leader x their rate x level timeline. | _pipeline/planning/people_package_2027.py |")
w("| Training (60145) | 1.5% of sales. | Model Projections D51 |")
w("| Payroll tax (60200) | The 2026 rate on sales, plus 9.46% on leadership pay and raises. | Model income statements D51 |")
w("| Health (60255) | Employer share of the company plan, all booked at Downtown. | Model Projections row 36 |")
w("| Other costs | Supplies, paper and merchant fees as a % of sales; fixed costs and rent from 2026 with growth. | Model income statements, columns D and E |")
w("\n## Why Studio and Downtown do not beat 2026 as booked\n")
w("Prime profit (sales less cost of goods and gross labor): Studio 2026 $200,194, 2027 $196,974. Downtown 2026 $153,260, 2027 $140,173. 1899 and NMWA are ahead ($34,271 to $49,449, and $42,941 to $54,732).\n")
w("1. **The Commissary price increases moved about $40,000 to $48,000 a year of cost from the Commissary to the cafes** (about $22,000 at Studio and $14,000 at Downtown, estimated). The Commissary goes from a $43,500 loss to breakeven. This offsets the menu price increase almost exactly.")
w("2. **Leadership shifts:** about $14,600 more at Studio and $16,400 more at Downtown than 2026.")
w("3. **Pay:** rates are about 3% above the 2026 average, plus the raises, on 2026 hours.\n")
w("Restating 2026 at today's Commissary prices, Studio is ahead by about $19,000 and Downtown is level. The v31 goal budget of earlier today hid this by assuming cost of goods at 28.5% while the Commissary still collected the higher prices; it overstated company profit by roughly $40,000 and is withdrawn.\n")
w("## People plan in the budget\n")
w("| Line | New money against 2026 |\n|---|---|")
for lab,v in (("Leadership shifts: 6.5 a week, 8 from July",a['days_new']),("Level moves on the +3 / +4.50 / +6 chart",a['levels']),("LM1 at +8: Gee January, Colin March, Eli July",a['lm']),("Hospitality 2: +$0.50 on floor shifts, half the team, all year",a['hospitality2']),("Health care at 35%, Claire and Josias added",H['added']),("Mo 5% from mid-January",mo),("Ines 5% from June 1",ines)): w(f"| {lab} | {d(v)} |")
w(f"| **Total** | **{d(tot)}** |\n")
n99=s('1899',89); fee=60000+inc-n99
w("## 1899 and MRP\n")
w(f"1899 sales {d(s('1899',35))}; cafe profit to MRP {d(n99)}; fees to Slipstream $60,000 (fixed at $5,000 a month) plus {d(inc)} incentive. **MRP's net cost averages {d(fee/12)} a month** ({d(fee)} for the year), against about $4,475 a month in 2026.\n")
S9=s('1899',35); cg=(s('1899',43)/S9-0.30)*S9; lb=(LB['1899'][0]-37.5)/100*LB['1899'][1]*(1+TAX)
w(f"To lower it further: COGS from {100*s('1899',43)/S9:.1f}% to 30% is worth {d(cg/12)} a month; core labor from {LB['1899'][0]:.1f}% to the 37.5% midpoint is worth {d(lb/12)} a month. Both together would bring MRP to about {d((fee-cg-lb)/12)} a month.\n")
q=sum(sum(float(wb[f'Income Statement - {c}'].cell(35,k).value or 0) for k in range(ci('AI'),ci('AQ')+1)) for c in ('Studio','Downtown','1899','NMWA'))
w("## Slipstream Share\n")
w(f"Not in the budget: it pays only on results better than this budget. Q2 to Q4 cafe sales are {d(q)}, so each point better is {d(q/100)}: {d(q/200)} to the team, {d(q/200*(1+TAX))} with employer tax.\n")
w("## Still open\n")
w("1. Labor ranges: move them to real hours, or schedule to the templates (see above).")
w("1b. The Commissary price increase by cafe: an estimate until the December close; cafe cost of goods could move about a point either way between cafes.")
w("2. Slipstream Share: go or no go, and the guardrails.")
w("3. 1899 catering at $10,000: set by the financial chat, not yet confirmed by Ryan.")
w("4. Whether Downtown and 1899 close December 24 to 31, 2027, as they did in 2026 (the budget assumes yes).")
w("5. Studio closures without dates: a handful of event days and about a week in January or February for upgrades. Not in the budget. A normal Studio week is about $12,000 of sales and roughly $3,500 of profit.")
w("6. Re-read the price increase in mid-January with four clean weeks, as your price study says.\n")
w("## Health care detail\n")
w(f"Employer share goes from 25% to 35%. Claire and Josias join at the same cost as Michelle and Mo today, taken as the current bill, so the premium doubles from {d(H['premium_now'])} to {d(H['premium_now']+H['claire_premium'])} a year. Slipstream pays {d(H['employer_new'])} in 2027 against {d(H['employer_now'])} in 2026, {d(H['added'])} more. Of the 2027 cost, {d(H['claire_cost'])} is for the two new people.\n")
w("## Comments from the financial chat\n")
w("1. **The budget is realistic on labor and cost of goods.** The upside is in hours (scheduling to the templates) and in the 28.5% cost of goods stretch, neither of which is counted.")
w(f"2. **The cushion is thin.** {d(ni-120000)} after the founder salary is about {100*(ni-120000)/(tw7+tc7):.0f}% of cafe sales. Prices are already in place, so the risk sits in guest growth (4% at Studio, 2.5% at Downtown).")
w(f"3. **NMWA is concentrated.** It earns {d(s('NMWA',96))}, second only to Studio, and {d(s('NMWA',30))} of its sales is catering from one client.")
w(f"4. **1899 does not reach the MRP goal on this budget.** Net cost stays about {d(fee/12)} a month even with strong sales growth. Getting it lower needs the COGS and labor moves above, or a separate plan.")
w("5. **Freeze the budget once, at the December close in mid-January.** That pass picks up December actuals (December 2026 is still a projection in the base), the first clean read on the price increase, theoretical COGS and any closure dates. After that it should not move, so the Share and monthly variances have a fixed baseline.\n")
out=D+'2027 Budget - Summary (12-21) v1.9.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
