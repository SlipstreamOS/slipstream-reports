#!/usr/bin/env python3
"""Writes the 2027 working package brief from package_2027_numbers.json and model_v23_scenarios.json (and v21 for comparison)."""
import json,os
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'
P=json.load(open(D+'package_2027_numbers.json')); M=json.load(open(D+'model_v23_scenarios.json')); V21=json.load(open(D+'model_v21_scenarios.json'))['v21']
k=lambda x: f"${x/1000:,.1f}k"; d=lambda x: ("-" if x<-0.5 else "")+f"${abs(x):,.0f}"
WALK=1318380; TAX=P['tax']; MT=0.087; FOUNDER=120000
mo=P['mo']['raise_']*(1+MT); ines=P['ines']['raise_']*(1+MT); H=P['health']
tot={}
for c in 'ab':
    o=P['cases'][c]; tot[c]=o['days_new']+o['levels']+o['lm']+mo+ines+H['added']
q=sum(sum(M['a'][c]['sales_m'][3:]) for c in ('Studio','Downtown','1899','NMWA')); q_ex=q-sum(M['a']['1899']['sales_m'][3:])
TIP={'Studio':0.123,'Downtown':0.128,'1899':0.112}; RANGE={'Studio':('30 to 34%','36%',36),'Downtown':('32 to 36%','38%',36),'1899':('35 to 40%','42%',50)}
ACT={'Studio':(34.7,1.6,1.1),'Downtown':(38.0,1.3,0.4),'1899':(44.3,2.1,0.5)}
o=[]; w=o.append
w("# 2027 working package: priced and run through the model\n")
w("From the financial chat, Tue 12/8/2026, v1.1. Starts from the 12/4 brief (2027 People Cost v1.1) and Consolidated Model v21; the result is Model v23 (v22 with Ryan's 12/8 notes: Central salaries on one pay growth input instead of 3% inflation plus named raises; 1899 inside the Share; Colin's $480 confirmed as delivery pay already in the model). Case a = Hold from July (6.5 leadership shifts a week, Colin and Eli stay ALL3). Case b = Release from July (9 a week, Colin and Eli to LM1). Contains pay and salary figures: confidential.\n")
w("## 1. The package, priced (new money against 2026)\n")
w("| Line | Case a: Hold | Case b: Release |\n|---|---|---|")
A,B=P['cases']['a'],P['cases']['b']
w(f"| Leadership shifts: added cost in 2027 ({d(A['days_added_2027'])} / {d(B['days_added_2027'])}) less 2026 ({d(A['days_added_2026'])}) | {d(A['days_new'])} | {d(B['days_new'])} |")
w(f"| Level moves at +3 / +4.50 / +6 (Colin, Eli ALL3 Jan; Claire ALL3 Mar; Opal ALL1 Jan; Josias ALL1 Mar, ALL2 Jun; Gee at the ALL3 rate) | {d(A['levels'])} | {d(B['levels'])} |")
w(f"| LM1 at +8: Gee from January; in case b Colin and Eli from July | {d(A['lm'])} | {d(B['lm'])} |")
w(f"| Mo: 5% on $77,000 from mid-January ({d(P['mo']['raise_'])} plus employer tax) | {d(mo)} | {d(mo)} |")
w(f"| Ines: 5% on $57,000 from June 1 ({d(P['ines']['raise_'])} plus employer tax) | {d(ines)} | {d(ines)} |")
w(f"| Health care: employer share to 35%, Claire added | {d(H['added'])} | {d(H['added'])} |")
w(f"| **Total before Slipstream Share** | **{d(tot['a'])}** | **{d(tot['b'])}** |")
w(f"| Points of 2027 walk-in sales ($1.318M) | {100*tot['a']/WALK:.1f} | {100*tot['b']/WALK:.1f} |\n")
w(f"Leadership shifts: {A['lead_hours']:,.0f} hours in case a, {B['lead_hours']:,.0f} in case b, against about 950 in 2026. Same method as the 12/4 brief: each leader's actual shift length, the measured share of the floor that gets replaced (Studio 94%, Downtown 82%, 1899 64%), the cafe's average floor rate, 9.46% employer tax. Raises use current rates and recent paid hours.\n")
w("### Health care\n")
w(f"- Current premium: $1,134.86 a month from DC Health Link, {d(H['premium_now'])} a year. Employees pay $418.97 per paycheck through ADP, {d(H['employee_deductions'])} over 26 checks. Slipstream's share today is {d(H['employer_now'])}, about {100*H['employer_now']/H['premium_now']:.0f}% in practice (the 25% is set on a monthly premium but collected on 26 checks).")
w(f"- At 35% with Claire added: {d(H['employer_new'])} a year. **Added annual cost {d(H['added'])}**: {d(H['rate_change'])} for the higher share on the current group, {d(H['claire_cost'])} for Claire, and {d(H['added']-H['rate_change']-H['claire_cost'])} from moving the current group to a true 25% baseline first.")
w(f"- Assumptions to confirm: three people enrolled today, and Claire's premium at the group average ({d(H['claire_premium']/12)} a month). Premiums are age-rated, so her real number may differ. Current premiums are used as asked; an 11% renewal increase would add about {d(0.11*H['employer_new'])}.\n")
w("### Slipstream Share\n")
w(f"Read as: company-wide, paid quarterly for Q2, Q3 and Q4; the team gets 50% of any result better than the 2027 budget (Model v23), measured in points of cafe sales. Budgeted cafe sales for Q2 to Q4 are {d(q)}, so one point is {d(q/100)}.\n")
w("| Result vs budget | Gain | Team payout (50%) | Employer tax on payout | Cost of the Share | Net income vs budget |\n|---|---|---|---|---|---|")
for pts in (0,1,2):
    g=pts*q/100; pay=g/2; tx=pay*TAX; w(f"| {pts} points better | {d(g)} | {d(pay)} | {d(tx)} | {d(pay+tx)} | {'+' if pts else ''}{d(g-pay-tx)} |")
w(f"\nThe Share costs nothing at budget and never costs more than the gain. 1899 is inside the pool (Ryan, 12/8). {d(sum(M['a']['1899']['sales_m'][3:]))} of the sales base is 1899, where a better result goes to the owner first, so the 1899 part of a payout needs to be charged to 1899 or it comes from Slipstream's side.\n")
w("## 2. Model v23: 2027 net income\n")
w("| | 2026 (11 months actual) | Model v21 | v23 case a: Hold | v23 case b: Release |\n|---|---|---|---|---|")
w(f"| Net income, all entities | {d(M['a']['ni_2026'])} | {d(V21['ni_2027'])} | **{d(M['a']['ni_2027'])}** | **{d(M['b']['ni_2027'])}** |")
w(f"| After a $120K founder salary | | {d(V21['ni_2027']-FOUNDER)} | **{d(M['a']['ni_2027']-FOUNDER)}** | **{d(M['b']['ni_2027']-FOUNDER)}** |")
for lab,key in (('Cafes (Studio, Downtown, NMWA; 1899 passes to its owner)','cafes'),('Cafe Mgmt (1899 fee and incentive)','cafe_mgmt'),('Commissary','commissary'),('SRP','srp'),('Central','central')):
    w(f"| {lab} | | {d(V21[key])} | {d(M['a'][key])} | {d(M['b'][key])} |")
w(f"\n- v23 is {d(V21['ni_2027']-M['a']['ni_2027'])} below v21 in case a and {d(V21['ni_2027']-M['b']['ni_2027'])} below in case b. That is less than the package total because v21 already carried placeholders: management at 4% of sales ($52.6k) and health insurance at $6.6k.")
w(f"- The 1899 share of the package does not reduce Slipstream's net income directly: 1899's profit passes to its owner. It does cut 1899's profit for the owner from $24.0k (v21) to {k(M['a']['1899']['noi'])} in case a and {k(M['b']['1899']['noi'])} in case b, and with it Slipstream's incentive fee: $12.2k in v21, {k(M['a']['incentive'])} in case a, {k(M['b']['incentive'])} in case b.")
w("- The $120K founder salary is shown before employer payroll tax. If it runs through payroll as wages, add about $9.6k.\n")
w("How the package sits in the model (Projections tab, rows 17 to 37, blue inputs; cell D18 switches the case, 1 = Hold, 2 = Release):")
w("- Shared Management Labor at Studio, Downtown and 1899 is now the leadership shift pay itself (hours x each leader's 2027 rate), not 4% of sales. Colin's Wonka hours (30% of his leadership time) stay in SRP's labor.")
w("- Raises on the leaders' floor hours are added to FOH labor. Employer tax at 9.46% is added on leadership pay and raises.")
w("- Central salaries grow by one input, Assumptions!C6 = 4.6%, in place of 3% inflation. That matches the two 5% raises with their start dates ($5.4k) and keeps named salaries out of the model so it can be shared. Health insurance at Downtown is set to the new employer share.")
w("- Slipstream Share is not in the model: at budget it is zero.\n")
w("## 3. Labor % by cafe: core, leadership, training\n")
w("Wage basis (before tips and employer tax), the basis the targets use, as % of each cafe's 2027 sales in the model. The model shows floor labor net of tips; the tip rate (Studio 12.3%, Downtown 12.8%, 1899 11.2%) is added back here.\n")
w("| Cafe | Core 2027 | Core range (max) | Core 2026 actual | Leadership a / b | 2026 actual | Training | All labor a / b | Projection sheet target |\n|---|---|---|---|---|---|---|---|---|")
for c in ('Studio','Downtown','1899'):
    a,b=M['a'][c],M['b'][c]; core=100*a['foh']/a['sales']+100*TIP[c]; la=100*a['lead']/a['sales']; lb=100*b['lead']/b['sales']; tr=100*a['training']/a['sales']; coreb=100*b['foh']/b['sales']+100*TIP[c]
    w(f"| {c} | {core:.1f}% | {RANGE[c][0]} ({RANGE[c][1]}) | {ACT[c][0]}% | {la:.1f}% / {lb:.1f}% | {ACT[c][1]}% | {tr:.1f}% | {core+la+tr:.1f}% / {coreb+lb+tr:.1f}% | {RANGE[c][2]}% |")
w("\n- Core runs above the top of each range because the model holds a minimum monthly floor in slow months and now carries the raises on floor hours. Studio and Downtown land between the top of the range and the max; 1899 lands at its max.")
w("- The model's core for 1899 (42.0%) is about 2 points better than 2026 actual (44.3%), and Downtown's is slightly better. If floor labor repeats 2026 instead, Downtown costs about $3k more and the 1899 owner about $6k more.")
w("- Leadership is 3.6% to 4.1% of sales in case a and 4.4% to 5.7% in case b, against 1.3% to 2.1% in 2026. NMWA stays on its staffing rule with no leadership line.\n")
w("## 4. Downside cases (run through Model v23)\n")
w("| 2027 net income | Case a: Hold | Case b: Release | After $120K founder salary, a / b |\n|---|---|---|---|")
rows=[('Budget: sales up 8%, Commissary at breakeven',M['a']['ni_2027'],M['b']['ni_2027'])]
rows.append(('Sales up 4% instead of 8%',M['a_4pct']['ni_2027'],M['b_4pct']['ni_2027']))
ca=M['a']['ni_2027']-(20000+M['a']['commissary']); cb=M['b']['ni_2027']-(20000+M['b']['commissary']); rows.append(('Commissary loses $20K instead of breaking even',ca,cb))
ba=M['a_4pct']['ni_2027']-(20000+M['a_4pct']['commissary']); bb=M['b_4pct']['ni_2027']-(20000+M['b_4pct']['commissary']); rows.append(('Both',ba,bb))
for lab,a,b in rows: w(f"| {lab} | {d(a)} | {d(b)} | {d(a-FOUNDER)} / {d(b-FOUNDER)} |")
w(f"\n- 4% growth is every cafe's 2027 walk-in sales scaled to 4% above 2026's $1.220M ({d(M['a_4pct']['walkin27'])} instead of $1,318,380), with catering unchanged. It costs {d(M['a']['ni_2027']-M['a_4pct']['ni_2027'])} of net income in case a: labor only falls part of the way because of the minimum floors and the fixed leadership pay.")
w("- With both downsides and the founder salary, case a is about breakeven and case b is slightly negative.\n")
w("## 5. Breakeven\n")
w("| To cover | Extra sales at 65% flow-through | As % of 2027 walk-in sales | Or COGS points |\n|---|---|---|---|")
for lab,x in ((f"Package, case a ({d(tot['a'])})",tot['a']),(f"Package, case b ({d(tot['b'])})",tot['b']),(f"Gap to Model v21, case a ({d(V21['ni_2027']-M['a']['ni_2027'])})",V21['ni_2027']-M['a']['ni_2027']),(f"Gap to Model v21, case b ({d(V21['ni_2027']-M['b']['ni_2027'])})",V21['ni_2027']-M['b']['ni_2027']),(f"Release instead of Hold ({d(M['a']['ni_2027']-M['b']['ni_2027'])} of net income)",M['a']['ni_2027']-M['b']['ni_2027'])):
    w(f"| {lab} | {d(round(x/.65,-2))} | {100*x/.65/WALK:.1f}% | {100*x/WALK:.1f} |")
w("\nOne COGS point across the cafes is worth about $13.2k. The first two rows are the full package against 2026. The next two are what it takes to get back to the net income the model showed before the package, which is the smaller number because v21 already budgeted for leadership time.\n")
w("## 6. Open items\n")
w("1. Health care: confirm how many people are enrolled today and Claire's actual premium.")
w("2. Slipstream Share: confirm the measure (points of cafe sales on net income, as costed).")
w("3. Colin's standing $480 per pay period is Commissary and SRP delivery pay. It is already in the model through the delivery lines (5.5% of Commissary sales, 6.5% of SRP sales), so nothing to add.")
w("4. Slipstream Share: decide how the 1899 part of a payout is charged.")
w("5. The 2027 sales projection in the projections sheet (v1.14) is unchanged. The model's 2026 column still has December as a projection.\n")
w("## Files\n")
w("- `Slipstream Consolidated Model 2026 v23.xlsx` (case a is the saved setting; change Projections!D18 to 2 for case b). A recalculated view copy is delivered alongside it, because the file's stored values stay stale until Excel opens and saves it.")
w("- Scripts: `_pipeline/planning/people_package_2027.py`, `_pipeline/monthly/scripts/model_v22_package.py`, `model_v23_paygrowth.py`, `model_scenarios_2027.py`, `_pipeline/planning/package_brief.py`.")
out=D+'2027 Working Package - Priced and Modeled (12-8) v1.1.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
