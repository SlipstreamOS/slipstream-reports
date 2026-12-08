#!/usr/bin/env python3
"""2027 options price list for Ryan's planning chat (12/8/2026): unit costs for every lever so a plan can be priced without the model.
Run from the repo root. Reuses the data layer of people_cost_2027.py and the outputs of people_package_2027.py and model_scenarios_2027.py (v23)."""
import os,json,io,contextlib,calendar
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'
src=open(os.path.join(ROOT,'_pipeline/planning/people_cost_2027.py')).read().split('# ---------------- page ----------------')[0]
src=src.replace("json.dump(nums,open(ROOT+'/2027 Planning/people_cost_2027_numbers.json','w'),indent=1,default=float)","")
g={'__file__':os.path.join(ROOT,'_pipeline/planning/people_cost_2027.py')}
with contextlib.redirect_stdout(io.StringIO()): exec(src,g)
I,P,HOME,RATE,CUR,LEVEL,SHARE,FLOOR,TAX,daycost,R,CH,LMB=[g[k] for k in ('I','P','HOME','RATE','CUR','LEVEL','SHARE','FLOOR','TAX','daycost','R','CH','LMB')]
PK=json.load(open(D+'package_2027_numbers.json')); M=json.load(open(D+'model_v23_scenarios.json')); V21=json.load(open(D+'model_v21_scenarios.json'))['v21']
d=lambda x: ("-" if x<-0.5 else "")+f"${abs(x):,.0f}"; WK=52.14; MT=0.087
D_H1={'Colin':2,'Claire':1,'Gee':2,'Eli':1,'Opal':.25,'Josias':.25}; D_REL={'Colin':2.5,'Claire':1.5,'Gee':2.5,'Eli':2,'Opal':.25,'Josias':.25}
def lvl(k,m,case):
    if k=='Gee': return 'LM'
    if k in ('Colin','Eli'): return 'LM' if (case=='b' and m>=7) else 'ALL3'
    if k=='Claire': return 'ALL1' if m<3 else 'ALL3'
    if k=='Opal': return 'ALL1'
    if k=='Josias': return 'SL1' if m<3 else 'ALL1' if m<6 else 'ALL2'
def chartcost(ch,case):
    t=0
    for k in P:
        for m in range(1,13):
            l=lvl(k,m,case); b=LMB[ch] if l=='LM' else 1 if l=='SL1' else CH[ch][l]
            t+=(b-CUR[k])*I[k]['rec_all']*calendar.monthrange(2027,m)[1]/7
    return t*(1+TAX)
o=[]; w=o.append
w("# 2027 options price list: brief for the planning chat\n")
w("From the financial chat, Tue 12/8/2026, v1.0. Purpose: price any version of the 2027 people plan without the model. Every lever has a unit cost from real 2026 data (Square timecards through 11/30, ADP, the DC Health Link bill, Consolidated Model v23). Pick the plan, add up the units, then bring it back to the financial chat to run through the model. Contains pay and salary figures: confidential.\n")
w("## 1. Where things stand\n")
A,B=PK['cases']['a'],PK['cases']['b']; mo=PK['mo']['raise_']*(1+MT); ines=PK['ines']['raise_']*(1+MT); H=PK['health']
ta=A['days_new']+A['levels']+A['lm']+mo+ines+H['added']; tb=B['days_new']+B['levels']+B['lm']+mo+ines+H['added']
w("The 12/8 working package (chart +3 / +4.50 / +6, LM1 +8; 6.5 leadership shifts a week; Mo and Ines 5%; health care at 35% with Claire):\n")
w("| | Case a: Hold | Case b: Release from July |\n|---|---|---|")
w(f"| Package cost, new money against 2026 | {d(ta)} | {d(tb)} |")
w(f"| 2027 net income, Model v23 | {d(M['a']['ni_2027'])} | {d(M['b']['ni_2027'])} |")
w(f"| After a $120K founder salary | {d(M['a']['ni_2027']-120000)} | {d(M['b']['ni_2027']-120000)} |")
w(f"\nReference points: 2026 net income is about {d(M['a']['ni_2026'])} (11 months actual plus December projected). The model before the package showed {d(V21['ni_2027'])} for 2027, with placeholder leadership at 4% of sales. Hold = 6.5 shifts all year, Colin and Eli stay ALL3. Release = 9 shifts a week from July (Colin 2.5, Claire 1.5, Gee 2.5, Eli 2, Opal 0.25, Josias 0.25) and Colin and Eli to LM1 in July.\n")
w("Two ways the same plan gets counted, both used below:")
w("- **New money against 2026:** what the plan adds to what was actually spent in 2026. This is the number to plan with.")
w("- **Against the model:** the model already budgeted leadership time, so the same plan lowers model net income by less (about $17.5k in case a, $26.8k in case b).\n")
w("## 2. Leadership shifts (off-floor time)\n")
w("Cost of a leadership shift is the cost of covering the floor while the leader is off it. Measured from 2026 timecards: when a leader is off the floor, the cafe replaces 94% of those hours at Studio, 82% at Downtown, 64% at 1899. Unit cost = shift hours x replaced share x the cafe's average floor rate x 1.0946 employer tax.\n")
w("| Leader | Home cafe | Avg shift (hours) | Shifts a week now (last 13 weeks) | 12/8 plan Jan to Jun | Release, Jul to Dec | Cost of 1 shift a week for a full year | If every hour is replaced |\n|---|---|---|---|---|---|---|---|")
tu=0
for k in P:
    h=I[k]['shift']*WK; u=daycost(k,h); full=h*FLOOR[HOME[k]]*(1+TAX)
    w(f"| {k} | {HOME[k]} | {I[k]['shift']:.1f} | {I[k]['rec_off']/I[k]['shift']:.1f} | {D_H1[k]:g} | {D_REL[k]:g} | {d(u)} | {d(full)} |")
c26=sum(R[k]['c26'] for k in P); now=sum(I[k]['rec_off']/I[k]['shift'] for k in P)
w(f"\n- To price a plan: shifts a week x unit cost x share of the year. Example: Gee at 2 a week all year = 2 x {d(daycost('Gee',I['Gee']['shift']*WK))}. Half a year is half.")
w(f"- 2026 actual: about {sum(R[k]['h26'] for k in P):,.0f} leadership hours, {d(c26)} of added cost. The team ran about {now:.1f} shifts a week over the last 13 weeks, so 6.5 a week is about {6.5-now:.1f} more than today, and 9 is about {9-now:.1f} more.")
w(f"- 6.5 a week all year costs {d(A['days_added_2027'])} ({d(A['days_new'])} more than 2026). 9 a week from July costs {d(B['days_added_2027'])} for the year ({d(B['days_new'])} more than 2026). Each extra shift a week for a full year is roughly $6k to $7k at Studio and Downtown and $4.5k to $5k at 1899.")
w("- Colin's Wonka (roasting) time is inside his shifts, about 30% of them, and books to SRP.")
w("- Not counted: some leadership shifts get lost to covering sick calls, and a leader on an admin shift can jump on the floor in a rush. Both make the real cost of the time lower than shown and the admin output lower too.\n")
w("## 3. Pay chart and levels\n")
w("A raise costs: dollars per hour x paid hours. Paid hours are each person's average over the last 13 weeks, all hours (floor and leadership). Employer tax of 9.46% is included.\n")
w("| Leader | Rate today | Leadership bump in that rate today | Paid hours a week | Cost of each +$1.00 an hour, full year | Per month |\n|---|---|---|---|---|---|")
for k in P:
    u=I[k]['rec_all']*52*(1+TAX); w(f"| {k} | ${RATE[k]:.2f} | +${CUR[k]:g} ({LEVEL[k]}) | {I[k]['rec_all']:.0f} | {d(u)} | {d(u/12)} |")
w(f"| All six | | | {sum(I[k]['rec_all'] for k in P):.0f} | {d(sum(I[k]['rec_all'] for k in P)*52*(1+TAX))} | {d(sum(I[k]['rec_all'] for k in P)*52*(1+TAX)/12)} |")
w("\nChart options (bump over base pay):\n")
w("| Chart | ALL1 | ALL2 | ALL3 | LM1 |\n|---|---|---|---|---|")
for nm,key in (("Today","cur"),("Option 1","A"),("Option 2","B")): w(f"| {nm} | +${CH[key]['ALL1']:g} | +${CH[key]['ALL2']:g} | +${CH[key]['ALL3']:g} | +${LMB[key]:g} |")
w("\nFull-year cost of holding each level, against today's pay, on Option 1 (+3 / +4.50 / +6 / LM1 +8). A blank means the level is at or below what the person is paid now.\n")
w("| Leader | ALL1 (+3) | ALL2 (+4.50) | ALL3 (+6) | LM1 (+8) |\n|---|---|---|---|---|")
for k in P:
    u=I[k]['rec_all']*52*(1+TAX); cells=[]
    for b in (3,4.5,6,8): cells.append(d((b-CUR[k])*u) if b>CUR[k] else "")
    w(f"| {k} | "+" | ".join(cells)+" |")
w("\n- To price a timeline: (new bump less today's bump) x the per-month cost x months at that level. Example: Claire to ALL3 in March on Option 1 = (6 less 3) x "+d(I['Claire']['rec_all']*52*(1+TAX)/12)+" x 10 months.")
w("- The 12/8 timeline (Gee LM1 Jan; Colin and Eli ALL3 Jan; Claire ALL3 Mar; Opal ALL1 Jan; Josias ALL1 Mar, ALL2 Jun) priced on each chart:\n")
w("| Chart | Case a: Hold | Case b: Colin and Eli LM1 in July |\n|---|---|---|")
for nm,key in (("Today (+3 / +4 / +5, LM1 +6)","cur"),("Option 1 (+3 / +4.50 / +6, LM1 +8)","A"),("Option 2 (+3 / +5 / +7, LM1 +9 to +10, priced at +9.50)","B")): w(f"| {nm} | {d(chartcost(key,'a'))} | {d(chartcost(key,'b'))} |")
w(f"\n- Each LM1 promotion from ALL3 on Option 1 is +$2 an hour: about {d(2*I['Colin']['rec_all']*52*(1+TAX))} a year per person, half that from July.")
w("- Only these six are priced. If the new chart also moves other shift leads or ALLs, each +$1.00 an hour for a 30 hour a week person is about $1,700 a year.\n")
w("## 4. Mo and Ines\n")
w("| | Salary | Each 1%, full year, with employer tax | 5% full year | 5% as planned |\n|---|---|---|---|---|")
w(f"| Mo | $77,000 | {d(770*(1+MT))} | {d(3850*(1+MT))} | {d(mo)} (from mid-January) |")
w(f"| Ines | $57,000 | {d(570*(1+MT))} | {d(2850*(1+MT))} | {d(ines)} (from June 1) |")
w("\nThe shared model carries these as one pay growth input for Central salaries (4.6%), with no names.\n")
w("## 5. Health care\n")
prem=H['premium_now']; cl=H['claire_premium']
w(f"Current group premium is {d(prem)} a year ($1,134.86 a month, DC Health Link). Slipstream pays {d(H['employer_now'])} of it today, about 20% in practice. Assumes three people enrolled and prices one more person at the group average ({d(cl)} a year); neither is confirmed.\n")
w("| Employer share | Current group: employer cost | Added vs today | With Claire: employer cost | Added vs today |\n|---|---|---|---|---|")
for s in (0.25,0.35,0.50):
    a=s*prem; b=s*(prem+cl); w(f"| {s:.0%} | {d(a)} | {d(a-H['employer_now'])} | {d(b)} | {d(b-H['employer_now'])} |")
w(f"\nEach 10 points of employer share is about {d(0.1*prem)} on the current group. Each added person is about {d(0.35*cl)} at 35% or {d(0.5*cl)} at 50%. A renewal increase would raise all of these in proportion.\n")
w("## 6. Slipstream Share\n")
cafes=('Studio','Downtown','1899','NMWA'); qs=[sum(sum(M['a'][c]['sales_m'][q*3:q*3+3]) for c in cafes) for q in range(4)]
w("Company-wide, 1899 included, paid quarterly, live from Q2; the team gets 50% of results better than budget. Costed as points of cafe sales on net income. It costs nothing at budget and never more than half the gain, plus employer tax on the payout.\n")
w("| Quarter | Budget cafe sales | 1 point better | Team payout at 50% | With employer tax |\n|---|---|---|---|---|")
for q in range(4): w(f"| Q{q+1}{' (not live)' if q==0 else ''} | {d(qs[q])} | {d(qs[q]/100)} | {d(qs[q]/200)} | {d(qs[q]/200*(1+TAX))} |")
q3=sum(qs[1:]); w(f"| Q2 to Q4 | {d(q3)} | {d(q3/100)} | {d(q3/200)} | {d(q3/200*(1+TAX))} |")
w(f"\nAt 2 points better the Q2 to Q4 cost is {d(q3/100*(1+TAX))} and Slipstream keeps about {d(2*q3/100-q3/100*(1+TAX))}. A 25% share halves the payout. Open point: 1899's better results go to its owner first, so decide how the 1899 part of a payout is charged.\n")
w("## 7. What moves 2027 net income (from Model v23, case a)\n")
TIP={'Studio':0.123,'Downtown':0.128,'1899':0.112}; RNG={'Studio':(30,34),'Downtown':(32,36),'1899':(35,40)}; ACT={'Studio':34.7,'Downtown':38.0,'1899':44.3}
per=(M['a']['ni_2027']-M['a_4pct']['ni_2027'])/4
w("| Lever | Worth |\n|---|---|")
w(f"| Each 1 point of walk-in sales growth (budget is 8% over 2026) | about {d(per)} of net income |")
w(f"| Sales up 4% instead of 8% | net income {d(M['a_4pct']['ni_2027'])} in case a, {d(M['b_4pct']['ni_2027'])} in case b |")
w("| 1 COGS point across the cafes | about $13,200 |")
w(f"| Release instead of Hold | {d(M['a']['ni_2027']-M['b']['ni_2027'])} less net income |")
w("| $120K founder salary | $120,000, plus about $9,600 employer tax if paid as wages |")
w("| Commissary | at breakeven on current pricing (+$1,252 for 2027), already in the model; efficiency or volume gains are upside |")
w("\nCore labor is the biggest lever. The model prices core labor above the top of each range, because the raises on floor hours and slow-month minimum staffing sit on top of it:\n")
w("| Cafe | 2027 sales | Core in model | Range (midpoint) | Core 2026 actual | Each 1 point of core labor, with employer tax | Gain at top of range | Gain at midpoint |\n|---|---|---|---|---|---|---|---|")
for c in TIP:
    m=M['a'][c]; core=100*(m['foh']/m['sales']+TIP[c]); mid=sum(RNG[c])/2; top=RNG[c][1]; pt=m['sales']/100*(1+TAX)
    w(f"| {c} | {d(m['sales'])} | {core:.1f}% | {RNG[c][0]} to {top}% ({mid:g}%) | {ACT[c]}% | {d(pt)} | {d((core-top)*pt)} | {d((core-mid)*pt)} |")
sd=sum((100*(M['a'][c]['foh']/M['a'][c]['sales']+TIP[c])-sum(RNG[c])/2)*M['a'][c]['sales']/100*(1+TAX) for c in ('Studio','Downtown'))
w(f"\n- Midpoint at Studio and Downtown is worth about {d(sd)} to Slipstream, more than the whole Hold package costs against the model. 1899's gain goes to its owner first.")
w("- Distance from today: the midpoint is 2.7 points below 2026 actual at Studio, 4.0 at Downtown, 6.8 at 1899, after absorbing the raises. Top of range is the nearer target.")
w("- Leadership labor in the plan: 3.6% to 4.1% of sales in case a, 4.4% to 5.7% in case b, against 1.3% to 2.1% in 2026. All-in labor lands at 40% to 43% at Studio and Downtown against a 36% target, and 47% to 50% at 1899 against 50%.\n")
w("## 8. Who carries the cost\n")
w("| 2027 package lines in the model | Studio | Downtown | 1899 | NMWA |\n|---|---|---|---|---|")
for nm,case in (("Case a","a"),("Case b","b")):
    L=PK['cases'][case]['lead']; Rz=PK['cases'][case]['raises']
    w(f"| {nm}: leadership shift pay | "+" | ".join(d(sum(L[c])) for c in cafes)+" |"); w(f"| {nm}: raises on floor hours | "+" | ".join(d(sum(Rz[c])) for c in cafes)+" |")
w(f"\n1899's share comes out of the owner's profit, not Slipstream's. It lowers 1899's profit to about {d(M['a']['1899']['noi'])} in case a and {d(M['b']['1899']['noi'])} in case b, and trims Slipstream's incentive fee to {d(M['a']['incentive'])} and {d(M['b']['incentive'])} (from $12,181 before the package).\n")
w("## 9. Still to confirm\n")
w("1. Health care: number enrolled today and Claire's actual premium.")
w("2. Slipstream Share: the measure, and how 1899's part is charged.")
w("3. Whether the new chart moves anyone besides these six.")
w("4. The labor target to plan against: top of range or midpoint. That choice is worth more than any single line of the package.\n")
out=D+'2027 Options Price List - Brief for planning chat (12-8) v1.0.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
