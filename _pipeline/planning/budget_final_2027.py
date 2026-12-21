#!/usr/bin/env python3
"""2027 budget summary from the recalculated Model v25 (~/rc). Writes 2027 Planning/2027 Budget - Summary (12-21) v1.6.md"""
import openpyxl,os,json,warnings
from openpyxl.utils import column_index_from_string as ci
warnings.simplefilter('ignore')
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'
wb=openpyxl.load_workbook(os.path.expanduser('~/rc/Slipstream Consolidated Model 2026 v31.xlsx'),data_only=True)
PK=json.load(open(D+'package_2027_numbers.json')); LG=json.load(open(D+'labor_gross_2026_2027.json')); a=PK['cases']['a']; TAX=PK['tax']; MT=0.087
C=wb['Consolidated']; g=lambda ref: float(C[ref].value or 0)
def s(cafe,r,a_='AF',b_='AQ'): ws=wb[f'Income Statement - {cafe}']; return sum(float(ws.cell(r,c).value or 0) for c in range(ci(a_),ci(b_)+1))
d=lambda x: ("-" if x<-0.5 else "")+f"${abs(x):,.0f}"
MG={'Studio':100,'Downtown':102,'1899':101}; TR={'Studio':101,'Downtown':103,'1899':102}; TIP={'Studio':0.123,'Downtown':0.128,'1899':0.112}; RNG={'Studio':'30 to 34%','Downtown':'32 to 36%','1899':'35 to 40%'}; TOP={'Studio':34,'Downtown':36,'1899':40}
ni=g('AT106'); ni26=g('AS106'); inc=sum(float(wb['Income Statement - Cafe Mgmt'].cell(20,c).value or 0) for c in range(ci('AF'),ci('AQ')+1))
mo=PK['mo']['raise_']*(1+MT); ines=PK['ines']['raise_']*(1+MT); H=PK['health']; tot=a['days_new']+a['levels']+a['lm']+mo+ines+H['added']+a['hospitality2']
o=[]; w=o.append
w("# 2027 budget: summary\n")
w("From the financial chat, Mon 12/21/2026, v1.6. This is Model v31, the goal budget (Ryan 12/21): core labor at the top of each scheduling range on walk-in sales with pay raises inside it, no labor budgeted on catering, training at 1% of sales, and cost of goods gliding to 28.5% by July (1899 to 30%, NMWA at its 2026 level). Underneath it is Model v30: the 12/11 budget with NMWA walk-in sales from museum visitors and conversion (12/15), and 2026 one-off days and holiday shifts taken out of the 2027 base (12/16), and Studio closed on Saturday April 17, 2027 for an event. Other Studio closures in 2027 (a few event days, and about a week in January or February for upgrades) are not in the budget because the dates are not set. Health care now has Claire and Josias enrolled (12/18). It is the baseline the Slipstream Share would be measured against. Ryan reviewed the assumptions on 12/18 and is keeping them for now.\n")
w("## Result\n")
w("| | 2026 (11 months actual, December projected) | 2027 budget |\n|---|---|---|")
w(f"| Net income, all entities | {d(ni26)} | **{d(ni)}** |")
w(f"| After a $120K founder salary | | **{d(ni-120000)}** |")
for lab,ref in (('Cafes (Studio, Downtown, NMWA)','96'),('Cafe Mgmt (1899 fee and incentive)','102'),('Commissary','100'),('SRP','101'),('Central','103')):
    w(f"| {lab} | {d(g('AS'+ref))} | {d(g('AT'+ref))} |")
w("\nThe founder salary is before employer payroll tax (about $9,600 if paid as wages). The Commissary rises against 2026 mostly because its price increases move cost from the cafes to it; the cafes still come out ahead because of the cost of goods and labor goals.\n")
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
w("\n- **COGS** is a goal: from the v30 level in January (2026 cost ratios less the November 23 price increase) down to 28.5% of sales by July at Studio and Downtown, 30% at 1899, then held. It needs the menu prices, waste and vendor management to land; theoretical cost from the Menu & Costing workbook at December Commissary prices is the check. NMWA is at its 2026 level (26.5%).")
w("- **Core labor** is gross wages (before tips are applied, pay raises included) at the top of each scheduling range on projected walk-in sales: the same number the team schedules to, and the same as the projections workbook's 2027 labor column (v1.19). Only slow months with minimum coverage (December, and August at Downtown and 1899) run above it. No labor is budgeted on catering. 2026 is Square timecards, the weekly report's basis.")
pt=lambda c: LB[c][1]/100*(1+TAX)
w(f"- **Labor upside:** each point of core labor is worth {d(pt('Studio'))} at Studio and {d(pt('Downtown'))} at Downtown, with tax. The midpoint of the ranges would add {d((LB['Studio'][0]-32)*pt('Studio')+(LB['Downtown'][0]-34)*pt('Downtown'))}.\n")
w("## How each cafe's 2027 line is built\n")
w("| Line | How the budget sets it | Where to change it |\n|---|---|---|")
w("| Walk-in sales | Day by day in the projections workbook: the 2026 same weekday (one-off days and holiday shifts taken out), times menu price and guest growth. 1899 from its second-half 2026 run rate. NMWA from museum visitors x conversion x average ticket. | Projections workbook, 2027 tabs |")
w("| Catering and events | A yearly plan per cafe, spread by the 2026 monthly shape. | Model Projections D39:D41 (NMWA row 14) |")
w("| Cost of goods | Coffee, food and catering cost from 2026 ratios less the November price increase, then scaled to a monthly goal: 28.5% of sales by July at Studio and Downtown, 30% at 1899, NMWA 26.5%. | Model Projections rows 53 to 56 |")
w("| Core labor (FOH) | Gross wages at the top of the scheduling range x projected walk-in sales, less expected card tips (the books show FOH net of tips). A monthly minimum covers slow months. Pay raises are inside the range, not added. | Model Projections D47:D50; workbook C3 on each 2027 tab |")
w("| Leadership shifts (60130) | The people plan: shifts a week per leader x their rate x level timeline. | _pipeline/planning/people_package_2027.py |")
w("| Training (60145) | 1% of sales. | Model Projections D51 |")
w("| Payroll tax (60200) | The 2026 rate on sales, plus 9.46% on leadership pay and raises. It does not fall when labor falls, so it is slightly high now that raises sit inside the range (about $2,000). | Model income statements D51 |")
w("| Health (60255) | Employer share of the company plan, all booked at Downtown. | Model Projections row 36 |")
w("| Other costs | Supplies, paper and merchant fees as a % of sales; fixed costs and rent from 2026 with growth. | Model income statements, columns D and E |")
w("\n## How the earlier budget (v30) ended up below 2026\n")
w("Each step from 12/2 to 12/18 was checked against the company total, which kept rising, so no one saw that every cafe was below 2026 on its own. Three things did it:\n")
w("1. **Labor was set on the wrong base.** Following the 12/2 direction (top of range, less tips, plus tax, training and admin), the model applied the range to total sales including catering, and then added the pay raises on top of the range. The team schedules gross wages, raises included, against walk-in sales, so the budget sat 1 to 4 points above what the team was asked to hit. At Downtown that was about $10,800 for catering alone.")
w("2. **Cost of goods carried no improvement.** On 12/2 the instruction was that improvement could not be counted on, so the budget only took out the menu price increase. Food cost rose from the Commissary price increases, catering cost was added as its own line, and at NMWA catering cost was counted twice (a model error: 37% against 26% in 2026).")
w("3. **Training at 1.5%** against 0.4% to 1.2% actual, and the leadership plan as new money with nothing offsetting it at cafe level.\n")
w("The checks now in place: every budget version is compared cafe by cafe to 2026 on prime profit, and the budget's core labor is tied to the projections workbook's labor column, so the budget and the team's scheduling target cannot drift apart.\n")
w("## People plan in the budget\n")
w("| Line | New money against 2026 |\n|---|---|")
for lab,v in (("Leadership shifts: 6.5 a week, 8 from July",a['days_new']),("Level moves on the +3 / +4.50 / +6 chart",a['levels']),("LM1 at +8: Gee January, Colin March, Eli July",a['lm']),("Hospitality 2: +$0.50 on floor shifts, half the team, all year",a['hospitality2']),("Health care at 35%, Claire and Josias added",H['added']),("Mo 5% from mid-January",mo),("Ines 5% from June 1",ines)): w(f"| {lab} | {d(v)} |")
w(f"| **Total** | **{d(tot)}** |\n")
n99=s('1899',89); fee=60000+inc-n99
w("## 1899 and MRP\n")
w(f"1899 sales {d(s('1899',35))}; cafe profit to MRP {d(n99)}; fees to Slipstream $60,000 plus {d(inc)} incentive. **MRP's net cost averages {d(fee/12)} a month** ({d(fee)} for the year), against about $4,475 a month in 2026.\n")
S9=s('1899',35); cg=(s('1899',43)/S9-0.30)*S9; lb=(LB['1899'][0]-37.5)/100*LB['1899'][1]*(1+TAX)
w(f"To lower it further: COGS from {100*s('1899',43)/S9:.1f}% to 30% is worth {d(cg/12)} a month; core labor from {LB['1899'][0]:.1f}% to the 37.5% midpoint is worth {d(lb/12)} a month. Both together would bring MRP to about {d((fee-cg-lb)/12)} a month.\n")
q=sum(sum(float(wb[f'Income Statement - {c}'].cell(35,k).value or 0) for k in range(ci('AI'),ci('AQ')+1)) for c in ('Studio','Downtown','1899','NMWA'))
w("## Slipstream Share\n")
w(f"Not in the budget: it pays only on results better than this budget. Q2 to Q4 cafe sales are {d(q)}, so each point better is {d(q/100)}: {d(q/200)} to the team, {d(q/200*(1+TAX))} with employer tax.\n")
w("## Still open\n")
w("1. Theoretical COGS from the Menu & Costing workbook at December Commissary prices, to confirm the 28.5% glide is reachable.")
w("2. Slipstream Share: go or no go, and the guardrails.")
w("3. 1899 catering at $10,000: set by the financial chat, not yet confirmed by Ryan.")
w("4. Whether Downtown and 1899 close December 24 to 31, 2027, as they did in 2026 (the budget assumes yes).")
w("5. Studio closures without dates: a handful of event days and about a week in January or February for upgrades. Not in the budget. A normal Studio week is about $12,000 of sales and roughly $3,500 of profit.")
w("6. Re-read the price increase in mid-January with four clean weeks, as your price study says.\n")
w("## Health care detail\n")
w(f"Employer share goes from 25% to 35%. Claire and Josias join at the same cost as Michelle and Mo today, taken as the current bill, so the premium doubles from {d(H['premium_now'])} to {d(H['premium_now']+H['claire_premium'])} a year. Slipstream pays {d(H['employer_new'])} in 2027 against {d(H['employer_now'])} in 2026, {d(H['added'])} more. Of the 2027 cost, {d(H['claire_cost'])} is for the two new people.\n")
w("## Comments from the financial chat\n")
w(f"1. **This is now a goal budget, not a cushion.** Core labor sits at the range tops ({LB['Studio'][0]:.1f}% at Studio, {LB['Downtown'][0]:.1f}% at Downtown, {LB['1899'][0]:.1f}% at 1899, against 2026 {ACT['Studio']}%, {ACT['Downtown']}% and {ACT['1899']}%) with the pay raises absorbed, and COGS has to reach 28.5% by July. Missing either costs real money, and the Slipstream Share pays only above this budget.")
w(f"2. **The cushion is thin.** {d(ni-120000)} after the founder salary is about {100*(ni-120000)/(tw7+tc7):.0f}% of cafe sales. Prices are already in place, so the risk sits in guest growth (4% at Studio, 2.5% at Downtown) and in hitting the cost goals.")
w(f"3. **NMWA is concentrated.** It earns {d(s('NMWA',96))}, second only to Studio, and {d(s('NMWA',30))} of its sales is catering from one client.")
w(f"4. **1899 does not reach the MRP goal on this budget.** Net cost stays about {d(fee/12)} a month even with strong sales growth. Getting it lower needs the COGS and labor moves above, or a separate plan.")
w("5. **Freeze the budget once, at the December close in mid-January.** That pass picks up December actuals (December 2026 is still a projection in the base), the first clean read on the price increase, theoretical COGS and any closure dates. After that it should not move, so the Share and monthly variances have a fixed baseline.\n")
out=D+'2027 Budget - Summary (12-21) v1.6.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
