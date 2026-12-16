#!/usr/bin/env python3
"""2027 budget summary from the recalculated Model v25 (~/rc). Writes 2027 Planning/2027 Budget - Summary (12-16) v1.4.md"""
import openpyxl,os,json,warnings
from openpyxl.utils import column_index_from_string as ci
warnings.simplefilter('ignore')
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'
wb=openpyxl.load_workbook(os.path.expanduser('~/rc/Slipstream Consolidated Model 2026 v29.xlsx'),data_only=True)
PK=json.load(open(D+'package_2027_numbers.json')); a=PK['cases']['a']; TAX=PK['tax']; MT=0.087
C=wb['Consolidated']; g=lambda ref: float(C[ref].value or 0)
def s(cafe,r,a_='AF',b_='AQ'): ws=wb[f'Income Statement - {cafe}']; return sum(float(ws.cell(r,c).value or 0) for c in range(ci(a_),ci(b_)+1))
d=lambda x: ("-" if x<-0.5 else "")+f"${abs(x):,.0f}"
MG={'Studio':100,'Downtown':102,'1899':101}; TR={'Studio':101,'Downtown':103,'1899':102}; TIP={'Studio':0.123,'Downtown':0.128,'1899':0.112}; RNG={'Studio':'30 to 34%','Downtown':'32 to 36%','1899':'35 to 40%'}; TOP={'Studio':34,'Downtown':36,'1899':40}
ni=g('AT106'); ni26=g('AS106'); inc=sum(float(wb['Income Statement - Cafe Mgmt'].cell(20,c).value or 0) for c in range(ci('AF'),ci('AQ')+1))
mo=PK['mo']['raise_']*(1+MT); ines=PK['ines']['raise_']*(1+MT); H=PK['health']; tot=a['days_new']+a['levels']+a['lm']+mo+ines+H['added']+a['hospitality2']
o=[]; w=o.append
w("# 2027 budget: summary\n")
w("From the financial chat, Wed 12/16/2026, v1.4. This is Model v29: the 12/11 budget with NMWA walk-in sales from museum visitors and conversion (12/15), and 2026 one-off days and holiday shifts taken out of the 2027 base (12/16), and Studio closed on Saturday April 17, 2027 for an event. Other Studio closures in 2027 (a few event days, and about a week in January or February for upgrades) are not in the budget because the dates are not set. It is the baseline the Slipstream Share would be measured against.\n")
w("## Result\n")
w("| | 2026 (11 months actual, December projected) | 2027 budget |\n|---|---|---|")
w(f"| Net income, all entities | {d(ni26)} | **{d(ni)}** |")
w(f"| After a $120K founder salary | | **{d(ni-120000)}** |")
for lab,ref in (('Cafes (Studio, Downtown, NMWA)','96'),('Cafe Mgmt (1899 fee and incentive)','102'),('Commissary','100'),('SRP','101'),('Central','103')):
    w(f"| {lab} | {d(g('AS'+ref))} | {d(g('AT'+ref))} |")
w("\nThe founder salary is before employer payroll tax (about $9,600 if paid as wages). Cafe net income falls and the Commissary rises mostly because the Commissary price increases move cost from one to the other; the people plan is the rest of the cafe decline.\n")
w("## Sales\n")
w("| Cafe | 2026 walk-in | 2027 walk-in | Growth | Built from | 2026 catering | 2027 catering |\n|---|---|---|---|---|---|---|")
basis={'Studio':'2026 without one-off closures + price 3.2% + guests 4%','Downtown':'2026 without one-off closures + price 3.0% + guests 2.5%','1899':'second-half 2026 run rate + price 3.2% + guests 7%','NMWA':'2026 museum visitors x conversion x average ticket, plus staff purchases'}
tw6=tw7=tc6=tc7=0
for c in ('Studio','Downtown','1899','NMWA'):
    w6=s(c,35,'S','AD')-s(c,30,'S','AD'); w7=s(c,35)-s(c,30); c6=s(c,30,'S','AD'); c7=s(c,30); tw6+=w6; tw7+=w7; tc6+=c6; tc7+=c7
    w(f"| {c} | {d(w6)} | {d(w7)} | {100*(w7/w6-1):+.1f}% | {basis[c]} | {d(c6)} | {d(c7)} |")
w(f"| Total | {d(tw6)} | {d(tw7)} | {100*(tw7/tw6-1):+.1f}% | | {d(tc6)} | {d(tc7)} |")
w("\n## Cost lines by cafe, 2027\n")
w("| Cafe | COGS | 2026 | Core labor | Range | 2026 | Leadership | Training | Net income |\n|---|---|---|---|---|---|---|---|---|")
ACT={'Studio':34.7,'Downtown':38.0,'1899':44.3}; LB={}
for c in ('Studio','Downtown','1899'):
    S=s(c,35); core=100*(s(c,48)/S+TIP[c]); LB[c]=(core,S)
    w(f"| {c} | {100*s(c,43)/S:.1f}% | {100*s(c,43,'S','AD')/s(c,35,'S','AD'):.1f}% | {core:.1f}% | {RNG[c]} | {ACT[c]}% | {100*s(c,MG[c])/S:.1f}% | {100*s(c,TR[c])/S:.1f}% | {d(s(c,96)) if c!='1899' else d(s(c,89))+' to MRP'} |")
w(f"| NMWA | {100*s('NMWA',43)/s('NMWA',35):.1f}% | | staffing rule | | | | | {d(s('NMWA',96))} |")
w("\n- **COGS** is the model's 2026-based cost ratios with the November 23 price increase taken out (about one point lower). It is not yet a theoretical build from the Menu & Costing workbook with the December Commissary prices; December's close is the first clean month to check it against.")
w("- **Core labor** is budgeted at the top of each range plus the pay plan on floor hours and slow-month minimum staffing. Ranges are unchanged.")
pt=lambda c: LB[c][1]/100*(1+TAX)
w(f"- **Labor upside:** each point of core labor is worth {d(pt('Studio'))} at Studio and {d(pt('Downtown'))} at Downtown. Landing at the top of the range itself is worth {d((LB['Studio'][0]-34)*pt('Studio')+(LB['Downtown'][0]-36)*pt('Downtown'))}; the midpoint {d((LB['Studio'][0]-32)*pt('Studio')+(LB['Downtown'][0]-34)*pt('Downtown'))}.\n")
w("## People plan in the budget\n")
w("| Line | New money against 2026 |\n|---|---|")
for lab,v in (("Leadership shifts: 6.5 a week, 8 from July",a['days_new']),("Level moves on the +3 / +4.50 / +6 chart",a['levels']),("LM1 at +8: Gee January, Colin March, Eli July",a['lm']),("Hospitality 2: +$0.50 on floor shifts, half the team, all year",a['hospitality2']),("Health care at 35% with Claire",H['added']),("Mo 5% from mid-January",mo),("Ines 5% from June 1",ines)): w(f"| {lab} | {d(v)} |")
w(f"| **Total** | **{d(tot)}** |\n")
n99=s('1899',89); fee=60000+inc-n99
w("## 1899 and MRP\n")
w(f"1899 sales {d(s('1899',35))}; cafe profit to MRP {d(n99)}; fees to Slipstream $60,000 plus {d(inc)} incentive. **MRP's net cost averages {d(fee/12)} a month** ({d(fee)} for the year), against about $4,475 a month in 2026.\n")
S9=s('1899',35); cg=(s('1899',43)/S9-0.30)*S9; lb=(LB['1899'][0]-37.5)/100*S9*(1+TAX)
w(f"To lower it further: COGS from {100*s('1899',43)/S9:.1f}% to 30% is worth {d(cg/12)} a month; core labor from {LB['1899'][0]:.1f}% to the 37.5% midpoint is worth {d(lb/12)} a month. Both together would bring MRP to about {d((fee-cg-lb)/12)} a month.\n")
q=sum(sum(float(wb[f'Income Statement - {c}'].cell(35,k).value or 0) for k in range(ci('AI'),ci('AQ')+1)) for c in ('Studio','Downtown','1899','NMWA'))
w("## Slipstream Share\n")
w(f"Not in the budget: it pays only on results better than this budget. Q2 to Q4 cafe sales are {d(q)}, so each point better is {d(q/100)}: {d(q/200)} to the team, {d(q/200*(1+TAX))} with employer tax.\n")
w("## Still open\n")
w("1. Theoretical COGS from the Menu & Costing workbook, to decide whether 28.5% is a budget or a stretch.")
w("2. Slipstream Share: go or no go, and the guardrails.")
w("3. Health care: number enrolled today and Claire's actual premium.")
w("4. Re-read the price increase in mid-January with four clean weeks, as your price study says.\n")
out=D+'2027 Budget - Summary (12-16) v1.4.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
