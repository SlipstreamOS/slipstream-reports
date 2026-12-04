#!/usr/bin/env python3
"""Writes the markdown brief from 2027 Planning/people_cost_2027_numbers.json (run people_cost_2027.py first)."""
import json,os
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..'))
N=json.load(open(ROOT+'/2027 Planning/people_cost_2027_numbers.json'))
L=N['lines']; SC=N['scenarios']; PP=N['people']; U=N['unit_cost_per_day_week_year']; M=N['monthly_off_floor_hours']; WK=N['weeks_with_off_floor_of_13']; BF=N['backfill']; FR=N['floor_rate']; WP=N['wages_pct']; AL=N['alloc']
k=lambda x: f"${x/1000:,.1f}k"; d=lambda x: f"${x:,.0f}"
S27={'Studio':581979,'Downtown':438930,'1899':239480,'NMWA':57990}; TOT=sum(S27.values()); TG={'Studio':36,'Downtown':36,'1899':50}
P=['Colin','Claire','Gee','Eli','Opal','Josias']
NEAR={'Colin':2,'Claire':1,'Gee':2,'Eli':1,'Opal':.25,'Josias':.25}; MID={'Colin':2.5,'Claire':1.5,'Gee':3,'Eli':2,'Opal':1,'Josias':1}
LV={'Colin':'ALL2 pay (+4), $24.75','Claire':'ALL1 (+3), $22.75','Gee':'ALL3 (+5), $25.25','Eli':'ALL2 (+4), $24.25','Opal':'SL3 (+2), $21.75','Josias':'SL1 (+1), $20.75'}
c26=sum(PP[p]['c26'] for p in P); c27=sum(PP[p]['c27'] for p in P); td=sum(PP[p]['rec_off'] for p in P)
run=sum(PP[p]['rec_off']*52 for p in P); avg=sum(sum(M.get(p,{}).values()) for p in P)/47.7
mt=[sum(M.get(p,{}).get(str(m),0) for p in P) for m in range(1,12)]
o=[]; w=o.append
w("# 2027 people cost: brief for the planning chat\n")
w("From the financial / month close chat, Fri 12/4/2026, v1.1. Replaces the 12/4 placeholder estimates with real numbers and includes Ryan's 12/4 afternoon notes. One-page PDF version: `2027 Planning/2027 People Cost - One Page v1.1.pdf`. Contains pay rates: confidential.\n")
w("## 1. Bottom line\n")
w(f"- New people cost in 2027, plan as written: **{k(L['cur']['total'])} on today's chart, {k(L['A']['total'])} on +3/+4.50/+6 (LM1 +8), {k(L['B']['total'])} on +3/+5/+7 (LM1 +9.50)**. That is {100*L['cur']['total']/TOT:.1f} / {100*L['A']['total']/TOT:.1f} / {100*L['B']['total']/TOT:.1f} points of 2027 projected walk-in sales ($1.318M). The placeholder was $47k before Mo and Ines.")
w(f"- Is it too much? As a full-year commitment made now, yes. Studio and Downtown already ran over the projection sheet labor target in 2026 (37.4% and 39.7% against 36%), and the plan adds 4 to 5 points on top. It only pays if the 8% sales growth and the Commissary turnaround in the model both happen.")
w(f"- The biggest lever is the number of off-floor days, not the pay chart. Leadership days are {k(L['A']['days'])} of the new money; the chart choice moves the total by {k(L['B']['total']-L['A']['total'])}.")
w(f"- Staged version (section 7): start at near-term days with Gee as LM1 for about **{k(SC['A']['near_gee_only']['total'])}** on Option 1 ({100*SC['A']['near_gee_only']['total']/TOT:.1f} points), and release the mid-year step-up and the Colin and Eli LM moves ({k(SC['A']['plan']['total']-SC['A']['near_gee_only']['total'])} in 2027) only at a Q2 checkpoint.\n")
w("## 2. Answers to Ryan's 12/4 notes\n")
w("1. **LM1 bump moves with the chart.** Applied: LM1 = +6 on today's chart, +8 on +3/+4.50/+6, +9.50 on +3/+5/+7 (midpoint of +9 to +10). Each $1.00 of LM1 bump is worth " + k(N['per_lm']) + " in 2027.")
w("2. **Mo and Ines in the model.** Their salaries are in the model already: Central labor (60130 at Central), net of the standing credits to SRP for Mo ($700 per pay period, $18.2k a year) and to the Commissary for Ines ($1,000 per pay period, $26k a year), per the Month Close Sheet. What is not in the model is the 5% raise: " + k(L['A']['moines']) + " with employer tax, on combined salaries of $134,000. The 2027 Central line is flat to 2026. To add when the plan is final.")
w("3. **Colin's Wonka time** (about 4.5 hours a week clocked at Roasting) is counted inside his 2 days, now and in the plan.")
w("4. **Eli to ALL3 in January**: applied (then LM1 in July).")
w(f"5. **Is the 27 hours Jan to Nov?** No. 27 hours a week ({sum(PP[p]['rec_off']/PP[p]['shift'] for p in P):.1f} days) is the last 13 weeks, Aug 30 to Nov 28. The January to November average is {avg:.1f} hours a week ({avg/6.27:.1f} days), because off-floor time ramped up through the year (table in section 3). So there are two honest baselines: against 2026 actual cost ({k(c26)}) the plan's leadership days are {k(c27-c26)} new; against today's pace held for a full year ({k(c26+SC['A']['today_days']['days'])}) they are {k(c27-c26-SC['A']['today_days']['days'])} new.")
w("6. **Days lost to covering, and admin used as rush cover.** Both cut the real cost, and the data shows both are already happening:")
w(f"   - Off-floor time is irregular today. In the last 13 weeks Colin clocked off-floor time in {WK.get('Colin',0)} weeks, Eli in {WK.get('Eli',0)}, Claire in {WK.get('Claire',0)}, Gee in {WK.get('Gee',0)}. Planned days do get lost.")
w(f"   - On off-floor days the floor is not fully replaced: about 94% at Studio, 82% at Downtown, 64% at 1899. The gap is the leader doubling as cover.")
w(f"   - I cannot measure planned vs kept days directly: only 21 of 110 off-floor shifts (April to mid-November) were on the Square schedule under the Manager title. The rest were scheduled as floor shifts or not scheduled. If off-floor days go on the schedule under their own job title, this becomes measurable.")
w(f"   - Sensitivity: if 15% of planned days are lost to coverage, 2027 drops by {k(SC['A']['plan']['total']-SC['A']['plan_85']['total'])}. Every 10 points less floor replacement is worth about {k(0.10*sum(PP[p]['h27']*FR[{'Colin':'Studio','Claire':'Studio','Gee':'Downtown','Eli':'1899','Opal':'1899','Josias':'Downtown'}[p]]*1.0946 for p in P))}.\n")
w("## 3. 2026 actual: leadership time by person\n")
w("Source: Square timecards, Jan 1 to Nov 30 2026, 3,047 shifts. Off-floor time is clocked under the job title \"Manager\" (a few \"admin\"), as a separate shift on its own day, 6.3 hours on average. In QuickBooks it is 60130 Shared Management Labor at each cafe location, starting with the August 2026 close. Opal, Kesi, Melvin and Michelle have clocked none.\n")
w("| Leader | Level and rate today | Off-floor hours Jan to Nov | Paid to the leader for those hours | Hours a week, last 13 weeks | Days a week now | Avg shift (hours) | 2026 added cost, full year est. |\n|---|---|---|---|---|---|---|---|")
for p in P: w(f"| {p} | {LV[p]} | {PP[p]['off_h']:.0f} | {d(PP[p]['off_w'])} | {PP[p]['rec_off']:.1f} | {PP[p]['rec_off']/PP[p]['shift']:.1f} | {PP[p]['shift']:.1f} | {d(PP[p]['c26'])} |")
w(f"| Total | | {sum(PP[p]['off_h'] for p in P):.0f} | {d(sum(PP[p]['off_w'] for p in P))} | {td:.1f} | {sum(PP[p]['rec_off']/PP[p]['shift'] for p in P):.1f} | 6.3 | {d(c26)} |\n")
w("Off-floor hours by month, 2026 (all six):\n")
w("| | Jan | Feb | Mar | Apr | May | Jun | Jul | Aug | Sep | Oct | Nov |\n|---|---|---|---|---|---|---|---|---|---|---|---|")
for p in P: w(f"| {p} | "+" | ".join(f"{M.get(p,{}).get(str(m),0):.0f}" for m in range(1,12))+" |")
w("| Total | "+" | ".join(f"{x:.0f}" for x in mt)+" |\n")
w("Not in these numbers: Colin's standing $480 per pay period ($12.5k a year) and seven of his Manager shifts clocked at $0 in Square. If that is leadership pay, 2026 is higher and the new money lower. Still open.\n")
w("## 4. Is it really backfill?\n")
w("Yes, mostly. Test: for every day a leader clocked an off-floor shift (April to November), compare that cafe's floor hours with the same weekday within four weeks that had no off-floor shift.\n")
w("| Cafe | Days tested | Off-floor hours that day | Floor hours lower by | Replaced (matched days) | Replaced (regression with sales, weekday, month) | Used for costing |\n|---|---|---|---|---|---|---|")
for c,r in (('Studio',.90),('Downtown',.88),('1899',.68)): w(f"| {c} | {BF[c]['n']} | {BF[c]['mgr']:.1f} | {BF[c]['drop']:.1f} | {100*BF[c]['share']:.0f}% | {100*r:.0f}% | {100*(BF[c]['share']+r)/2:.0f}% |")
w("\nLeaders' own weekly hours do not rise in weeks with off-floor time (about 35 either way), so the extra money goes to whoever covers the floor.\n")
w(f"Cost method: added cost = off-floor hours x share replaced x the cafe's average floor rate (Studio ${FR['Studio']:.2f}, Downtown ${FR['Downtown']:.2f}, 1899 ${FR['1899']:.2f}, Sep to Nov) x 1.0946 employer tax. The real employer tax rate from ADP is 9.5% of gross for 2026 ($50,435 on $533,412 across 25 pay dates), not the 12% charge. Result: about ${c27/(26*sum(NEAR[p]+MID[p] for p in P)):.0f} per off-floor day, against the $149 placeholder (7 hours, $19, 12%).\n")
w("## 5. 2027 plan cost\n")
w("Inputs (Ryan, 12/4): off-floor days a week near term / mid-year: Colin 2 / 2.5, Claire 1 / 1.5, Gee 2 / 3, Eli 1 / 2, Opal 0.25 / 1, Josias 0.25 / 1; Kesi, Melvin, Michelle 1 hour a week each inside existing time (no added cost). Near term = January to June, mid-year = July to December. A day = each leader's actual average off-floor shift. Level timeline: Colin ALL3 January, LM1 June; Eli ALL3 January, LM1 July; Gee LM1 January; Claire ALL3 March (LM by end of 2027, no 2027 cost); Opal ALL1 January; Josias ALL1 March, ALL2 June. Raises use current rates and recent paid hours a week (Colin 32, Claire 31, Gee 32, Eli 33, Opal 28, Josias 20).\n")
w("Leadership days by person:\n")
w("| Leader | Plan days near / mid | 2027 off-floor hours | 2027 added cost | 2026 added cost | New | One day a week for a year costs |\n|---|---|---|---|---|---|---|")
for p in P: w(f"| {p} | {NEAR[p]:g} / {MID[p]:g} | {PP[p]['h27']:.0f} | {d(PP[p]['c27'])} | {d(PP[p]['c26'])} | {d(PP[p]['c27']-PP[p]['c26'])} | {d(U[p])} |")
w(f"| Total | 6.5 / 11 | {sum(PP[p]['h27'] for p in P):.0f} | {d(c27)} | {d(c26)} | {d(c27-c26)} | |\n")
w("New money by line and pay chart:\n")
w("| New money vs 2026 (wages plus employer tax) | Today: +3/+4/+5, LM1 +6 | Option 1: +3/+4.50/+6, LM1 +8 | Option 2: +3/+5/+7, LM1 +9.50 |\n|---|---|---|---|")
for lab,key in (('Leadership days','days'),('Level moves on the timeline at the ALL chart','levels'),('LM1 promotions (Gee Jan, Colin Jun, Eli Jul), on top of the line above','lm'),('Mo and Ines, 5%','moines'),('**Total**','total')):
    w(f"| {lab} | "+" | ".join(d(L[c][key]) for c in ('cur','A','B'))+" |")
w("| Points of 2027 projected sales | "+" | ".join(f"{100*L[c]['total']/TOT:.1f}" for c in ('cur','A','B'))+" |\n")
w("## 6. Labor % by location\n")
w("Basis: gross wages (before tips and employer tax) as % of walk-in sales, the same basis as the scheduling targets. 2026 = January to November. 2027 with the plan = 2026 held flat as a % of sales plus the plan's new money (Option 1) over 2027 projected sales (Projections v1.14: Studio $581,979, Downtown $438,930, 1899 $239,480, NMWA $57,990).\n")
w("| Cafe | 2026 floor | 2026 off-floor | 2026 training | 2026 all labor | Plan adds | 2027 with the plan | Projection sheet target | Over target |\n|---|---|---|---|---|---|---|---|---|")
tw=ts=ta=0
for c in ('Studio','Downtown','1899'):
    x=WP[c]; al=x['core']+x['admin']+x['training']; ad=100*AL[c]/S27[c]; s=N['sales_2026_jan_nov'][c]
    tw+=al*s/100; ts+=s; ta+=AL[c]
    w(f"| {c} | {x['core']:.1f}% | {x['admin']:.1f}% | {x['training']:.1f}% | {al:.1f}% | +{ad:.1f} pts ({k(AL[c])}) | {al+ad:.1f}% | {TG[c]}% | {al+ad-TG[c]:+.1f} pts |")
s3=sum(S27[c] for c in TG); tg=sum(TG[c]*S27[c] for c in TG)/s3
w(f"| Three cafes | | | | {100*tw/ts:.1f}% | +{100*ta/s3:.1f} pts ({k(ta)}) | {100*tw/ts+100*ta/s3:.1f}% | {tg:.1f}% | {100*tw/ts+100*ta/s3-tg:+.1f} pts |\n")
w(f"Notes: Downtown wages include catering prep while the denominator is walk-in only, so Downtown reads a little high. 1899 sales are projected up sharply in 2027, so holding 2026's % flat is conservative there. NMWA is on its staffing rule (one person a day); the plan adds {k(AL['NMWA'])} there. Company-wide including Mo and Ines, Option 1 is {100*L['A']['total']/TOT:.1f} points.\n")
w("Does the projected labor already include leadership time? The projections sheet has one labor target per cafe (36% / 36% / 50% / 28%) with no separate leadership line. The Consolidated Model does separate it for 2027: floor labor at the top of each cafe's range less tips with a minimum, management at 4% of sales ($52.6k across the cafes), training at 1.5% ($19.7k). 2026 booked management at the cafes is $11.3k (August to December).\n")
w("## 7. Is it too expensive? Options\n")
w("All on Option 1 (+3/+4.50/+6, LM1 +8) unless noted. New money vs 2026.\n")
w("| Version | Leadership days | Raises | Mo and Ines | Total | Points of sales |\n|---|---|---|---|---|---|")
for lab,key in (('A. Plan as written (6.5 days to 11 at mid-year; Gee, Colin, Eli to LM1)','plan'),('B. Plan, but 15% of days lost to coverage','plan_85'),('C. Near-term days all year (6.5); all three LM1 moves','near_all_year'),('D. Near-term days all year; Gee LM1 only (Colin and Eli stay ALL3)','near_gee_only'),('E. Today\'s pace (4.3 days) all year; Gee LM1 only','today_days')):
    x=SC['A'][key]; w(f"| {lab} | {d(x['days'])} | {d(x['raises'])} | {d(x['moines'])} | {d(x['total'])} | {100*x['total']/TOT:.1f} |")
w("\nSame five versions on the other two charts (totals):\n")
w("| Version | Today's chart, LM1 +6 | Option 1, LM1 +8 | Option 2, LM1 +9.50 |\n|---|---|---|---|")
for lab,key in (('A','plan'),('B','plan_85'),('C','near_all_year'),('D','near_gee_only'),('E','today_days')):
    w(f"| {lab} | "+" | ".join(d(SC[c][key]['total']) for c in ('cur','A','B'))+" |")
w("\nMy read:\n")
w(f"- **Version A is too much to lock in now.** {k(SC['A']['plan']['total'])} is {100*SC['A']['plan']['total']/TOT:.1f} points of sales, on top of 2026 labor that was already over the projection target at Studio and Downtown. Breakeven is about {d(round(SC['A']['plan']['total']/.65,-3))} of extra sales at 65% flow-through ({100*SC['A']['plan']['total']/.65/TOT:.1f}% above the 2027 projection). One point of COGS is worth {k(TOT/100)}.")
w(f"- **It does fit the model, but only on the model's assumptions.** The 2027 model has cafe labor at $492k, $85k above 2026, and still shows net income of $182k against $165k in 2026. 2026 labor plus the plan's cafe money ({k(sum(AL[c] for c in S27))}) is about {k(407179+sum(AL[c] for c in S27))}, leaving about {k(491787-407179-sum(AL[c] for c in S27))} for more floor hours on 8% more sales. That net income depends on the 8% sales growth and on the Commissary going from a $43.5k loss to breakeven. If either slips, this spend comes straight out of net income.")
w(f"- **Version D is the defensible start: {k(SC['A']['near_gee_only']['total'])} ({100*SC['A']['near_gee_only']['total']/TOT:.1f} points).** It funds the near-term days for everyone, every level move on the timeline, the new chart, Gee as LM1 and Mo and Ines. It holds back {k(SC['A']['plan']['total']-SC['A']['near_gee_only']['total'])}: the mid-year step from 6.5 to 11 days ({k(N['h2']-N['h1'])} in the second half of 2027, {k(2*(N['h2']-N['h1']))} a year after that) and the Colin and Eli LM1 moves ({k(N['lm_h2'])} in 2027).")
w("- **Q2 checkpoint for the held-back part:** at least one new revenue stream signed by June 30, plus floor labor at or under 2026's % of sales through May. If both hold, release the step-up and the two LM moves in July as planned.")
w(f"- **Cheaper ways to get the same leadership time.** (1) Schedule off-floor blocks where the leader can double as rush cover, as Ryan described: every 10 points less replacement saves about $6.5k a year at plan volume. (2) Shorter blocks: a 5-hour block instead of 6.3 cuts leadership days by about 20% ({k(0.2*c27)}). (3) Opal and Josias at 1 day each by mid-year are {k(PP['Opal']['c27']+PP['Josias']['c27'])} in 2027; hold them at a quarter day until ALL2 and coverage-eligible. (4) The chart: today's chart with LM1 at +6 is {k(L['A']['total']-L['cur']['total'])} cheaper than Option 1; Option 2 is {k(L['B']['total']-L['A']['total'])} more.")
w(f"- **Unit prices for trading off:** one off-floor day a week for a full year costs Colin {d(U['Colin'])}, Claire {d(U['Claire'])}, Gee {d(U['Gee'])}, Josias {d(U['Josias'])}, Opal {d(U['Opal'])}, Eli {d(U['Eli'])} (1899 is cheaper because less of the floor is replaced there). $1.00 an hour for one leader for a year is about $1,800 with tax.\n")
w("## 8. Still open\n")
w("1. Colin's standing $480 per pay period and the seven $0 Manager shifts: is that leadership pay? (Not in the numbers.)")
w("2. LM1 on Option 2: +9 or +10? Costed at +9.50; each $0.50 is about " + k(N['per_lm']/2) + ".")
w("3. Josias's hours: costed at his current 20 a week. At 32 a week his raise line is about 60% higher.")
w("4. Whether leaders' off-floor days should go on the Square schedule under their own job title, so kept vs lost days can be measured. Name still open (\"lead shift\" was the working name).")
w("5. Where the one-pager and this brief should live on Drive (they contain pay rates, so they are not in the shared Month Close folder).\n")
w("## 9. When the plan is final (back in the financial chat)\n")
w("- Model v21 to v22: replace the 4% management placeholder at Studio, Downtown and 1899 with the plan's off-floor pay by month; add the 5% for Mo and Ines to Central from the effective date; check the SRP and Commissary credits; re-read 2027 net income.")
w("- Projections sheet: decide whether the 36 / 36 / 50 targets stay as all-labor targets or move to floor-only with leadership on its own line.")
w("- Payroll: new rates into the ROSTER, Asana pay fields and Square on each effective date.\n")
w("## Sources\n")
w("Square timecards Jan 1 to Nov 30 2026 (Payroll cache for Apr 5 to Nov 14, fresh pulls for the rest); Square team list; Asana Team Summary and Leadership Team Summary pay and level fields; ADP employer tax and management gross from the Month Close Sheet, Payroll Detail tab; QuickBooks labor by location via Consolidated Model v21 (recalculated copy); 2026 Projections v1.14; plan inputs from the 2027 Plan and Direction card (Asana 1219380371529632) and Ryan's 12/4 notes. Scripts: `_pipeline/planning/people_cost_2027.py` and `people_cost_brief.py` in the slipstream-reports repo.")
out=ROOT+'/2027 Planning/2027 People Cost - Brief for planning chat (12-4) v1.1.md'
open(out,'w').write("\n".join(o)+"\n"); print(out)
