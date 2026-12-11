#!/usr/bin/env python3
"""2027 budget review (Ryan 12/11/2026): locked people plan priced, Model v24 result, and the six open budget questions.
Inputs: package_2027_numbers.json, model_v24_scenarios.json, model_v21_scenarios.json, /tmp/model_cafes.json (IS rows from the recalculated model),
/tmp/sales2025.json (Square 2025 daily net sales), QuickBooks P&L by location and Square invoices pulled 12/11 (figures entered below)."""
import json,os
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'
PK=json.load(open(D+'package_2027_numbers.json')); M=json.load(open(D+'model_v24_scenarios.json')); A=M['a']; V21=json.load(open(D+'model_v21_scenarios.json'))['v21']
S25=json.load(open('/tmp/sales2025.json'))
d=lambda x: ("-" if x<-0.5 else "")+f"${abs(x):,.0f}"; k=lambda x: ("-" if x<0 else "")+f"${abs(x)/1000:,.1f}k"; TAX=PK['tax']; MT=0.087
# model IS rows, 2026 (11 months actual + December projected) and 2027, from the recalculated v23/v24 (sales, catering and COGS rows are unchanged by the plan)
S26={'Studio':[41876,41797,55072,56260,55838,53117,44698,48115,47057,56912,46913,40875],'Downtown':[32921,33883,50971,46783,40043,41873,41621,29793,40691,41097,36376,28114],'1899':[9850,12375,14518,20333,15233,19596,18012,15755,20200,19936,16722,14187],'NMWA':[8730,0,26190,68,368,20,4414,3791,12392,12462,13398,5214]}
C26={'Studio':[63,219,63,28,1555,34,42,38,0,962,94,279],'Downtown':[8252,1560,11944,3301,3033,737,2265,10,4093,3906,3982,848],'1899':[1525,1035,419,1042,126,557,132,56,276,419,324,942],'NMWA':[9700,0,29100,0,334,0,1508,184,9789,8686,8524,0]}
G26={'Studio':[12958,13473,14661,17314,13978,17010,12711,13929,13681,16570,13339,12523],'Downtown':[8718,11298,11981,16755,13047,12818,15816,11168,10978,12870,11614,8208],'1899':[3688,5006,4936,7201,5720,8646,6698,5819,7707,5908,5168,5056]}
S27={'Studio':[42887,42696,53436,57323,56589,52740,45612,43640,45177,58280,46406,40669],'Downtown':[35572,36117,56493,46754,44542,44305,37561,31831,40014,40821,41572,28598],'1899':[16342,19894,24542,24727,22728,24332,19356,17419,19816,20509,20778,16097],'NMWA':[14020,13570,13570,14020,14020,5070,5745,5295,13795,14245,13345,5295]}
C27={'Studio':3477,'Downtown':45250,'1899':7060,'NMWA':74000}
G27={'Studio':[13060,13058,16267,17436,17763,16045,13881,13280,13733,18063,14141,12464],'Downtown':[12985,10726,20204,14347,13629,12734,11387,8962,12736,12896,13135,8354],'1899':[6018,6988,8267,8585,7548,8254,6438,5768,6649,6936,6986,5697]}
CAT25={'Studio':3871,'Downtown':70340,'1899':2372,'NMWA':0}   # QuickBooks 40300, 2025
TIP={'Studio':0.123,'Downtown':0.128,'1899':0.112}; RNG={'Studio':(30,34,36),'Downtown':(32,36,38),'1899':(35,40,42)}; ACT={'Studio':34.7,'Downtown':38.0,'1899':44.3}
o=[]; w=o.append
w("# 2027 plan and budget: review for decisions\n")
w("From the financial chat, Fri 12/11/2026, v1.0. The people plan you locked is priced and in Model v24. The six open questions follow, each with the numbers and my recommendation. Contains pay and salary figures: confidential.\n")
a=PK['cases']['a']; mo=PK['mo']['raise_']*(1+MT); ines=PK['ines']['raise_']*(1+MT); H=PK['health']
tot=a['days_new']+a['levels']+a['lm']+mo+ines+H['added']+a['hospitality2']
w("## 1. The locked people plan, priced\n")
w("| Line | 2027 cost, new money against 2026 |\n|---|---|")
w(f"| Leadership shifts: 6.5 a week Jan to June, 8 from July (Gee 2.5, Claire 1.5, Eli 1.5) | {d(a['days_new'])} |")
w(f"| Level moves on the +3 / +4.50 / +6 chart | {d(a['levels'])} |")
w(f"| LM1 at +8: Gee January, Colin March, Eli July | {d(a['lm'])} |")
w(f"| Hospitality 2: +$0.50 an hour, half the team, July to December | {d(a['hospitality2'])} |")
w(f"| Health care at 35% with Claire | {d(H['added'])} |")
w(f"| Ines 5% from June 1 | {d(ines)} |")
w(f"| Mo 5% from mid-January (see question 1 at the end) | {d(mo)} |")
w(f"| **Total** | **{d(tot)}** |")
w(f"\nThat is {a['lead_hours']:,.0f} leadership hours against about 950 in 2026. Hospitality 2 assumes the +$0.50 primary certification bump on all floor hours at the four cafes ({sum(PK['floor_hours_week'].values()):,.0f} hours a week).\n")
w("**Model v24 with this plan**\n")
w("| 2027 | Net income | After $120K founder salary |\n|---|---|---|")
w(f"| Budget as modeled (sales +8.6%, core labor at top of range, COGS as modeled) | {d(A['ni_2027'])} | {d(A['ni_2027']-120000)} |")
w(f"| Sales up 4% instead | {d(M['a_4pct']['ni_2027'])} | {d(M['a_4pct']['ni_2027']-120000)} |")
w(f"\n2026 is tracking to about {d(A['ni_2026'])} (11 months actual plus December projected). The model before any people plan showed {d(V21['ni_2027'])}.\n")
# ---- 2 projections
w("## 2. Sales projections by location\n")
w("Walk-in sales (catering and events excluded). 2025 is Square daily net sales; 2026 is 11 months actual plus December projected; 2027 is the projections sheet (v1.14) that drives the model.\n")
w("| Cafe | 2025 | 2026 | 2027 plan | 2027 vs 2026 | What the plan assumes |\n|---|---|---|---|---|---|")
note={'Studio':'Flat. 2026 ran 1% under 2025.','Downtown':'Up 4%.','1899':'Up 26%. Every month from March to June is above the best month of 2026.','NMWA':'First full year: 2026 was July to December only.'}
tw26=tw27=0
for c in ('Studio','Downtown','1899','NMWA'):
    w26=sum(S26[c])-sum(C26[c]); w27=sum(S27[c])-C27[c]; tw26+=w26; tw27+=w27
    s25=d(sum(S25[c])) if c in S25 else "not open"
    w(f"| {c} | {s25} | {d(w26)} | {d(w27)} | {100*(w27/w26-1):+.0f}% | {note[c]} |")
w(f"| Total | | {d(tw26)} | {d(tw27)} | {100*(tw27/tw26-1):+.1f}% | |")
sd26=sum(S26['Studio'])-sum(C26['Studio'])+sum(S26['Downtown'])-sum(C26['Downtown']); sd27=sum(S27['Studio'])-C27['Studio']+sum(S27['Downtown'])-C27['Downtown']
w(f"\n- The 8.6% total is mostly 1899 and a full year of NMWA. Studio and Downtown together are up {100*(sd27/sd26-1):.1f}%, which is a conservative base.")
h2=sum(S26['1899'][6:11])-sum(C26['1899'][6:11])
w(f"- **1899 is the one to look at.** July to November 2026 averaged {d(h2/5)} a month in walk-in sales, about {d(h2/5*12)} a year. The plan has {d(sum(S27['1899'])-C27['1899'])}, 11% above that run rate. If 1899 only holds its second-half run rate, the miss is about {d(sum(S27['1899'])-C27['1899']-h2/5*12)} of sales. That lands on the owner's result and on your incentive fee, not on Slipstream's cafes.")
w("- 2025 Downtown has a known gap between Square and QuickBooks ($131k of 2025 coffee sales sit unassigned to a location in QuickBooks), so read the Downtown 2025 figure as approximate.")
w("- Recommendation: keep Studio, Downtown and NMWA as they are. Decide whether to budget 1899 at the plan or at the run rate (question 2).\n")
# ---- 3 catering
w("## 3. Catering and events by location\n")
w("Sales from QuickBooks (account 40300). Clients from Square invoices, with management fees and internal transfers removed. Plan and stretch are my starting proposal for you to set.\n")
w("| Location | 2025 | 2026 | In the model for 2027 | Proposed plan | Proposed stretch | 2026 clients | Repeat share of 2026 sales |\n|---|---|---|---|---|---|---|---|")
w(f"| Downtown (outside clients) | about $44,100 | {d(sum(C26['Downtown']))} | {d(C27['Downtown'])} | $48,000 | $60,000 | 23 | 76% from 10 repeat clients |")
w(f"| NMWA (museum events) | about $26,200, billed through Downtown | {d(sum(C26['NMWA']))} | {d(C27['NMWA'])} | $80,000 | $88,000 | 1 (the museum, 6 contacts) | 100% |")
w(f"| 1899 | {d(CAT25['1899'])} | {d(sum(C26['1899']))} | {d(C27['1899'])} | $9,000 | $15,000 | 12 | 48% from 3 repeat clients |")
w(f"| Studio | {d(CAT25['Studio'])} | {d(sum(C26['Studio']))} | {d(C27['Studio'])} | $5,000 | $10,000 | 4 | none |")
t26=sum(sum(v) for v in C26.values()); w(f"| Total | {d(sum(CAT25.values()))} | {d(t26)} | {d(sum(C27.values()))} | $142,000 | $173,000 | | |")
w("\n- **Downtown** outside catering was flat at about $44k both years. It is concentrated: NFTC (18 orders, $6.5k), DowntownDC BID ($5.8k), Arnold Ventures ($5.1k, down from $11.4k in 2025) and Borger ($3.5k) are half of it. The plan is 2026 plus about 10%; the stretch needs Arnold Ventures back at its 2025 level plus four or five new regular accounts.")
w("- **NMWA** is one client. 2026 was NMWA Nights (about $8,300 each), seven cafe closure fees since July ($800 to $1,200 each, $6,400 in total) and four small caterings. The model has $8,500 for eight Nights plus $500 a month. Closure fees alone ran about $1,300 a month since July, so $500 a month is light: the proposed plan adds $6,000 for that.")
w("- **1899** tripled from a small base. JLL, the World Bank and the Adaptation Fund already order; building tenants are the natural market.")
w("- **Studio** has no repeat catering client. One $2,500 all-day booking in December is most of the year.")
w("- The model simply repeats each cafe's 2026 months plus 3%, which bakes one-off months (Downtown March, $11.9k) into the budget. I recommend replacing that with the plan row, spread by season.")
w("- Value: catering carries about 35% COGS in the model. Each extra $10,000 is worth roughly $5,500 to $6,000 after labor. Plan over model is about +$12,200 of sales; stretch over plan another $31,000.")
w("- Coverage: invoices only. Catering rung through the register is in the sales totals but not in the client counts. The Downtown invoice pull reaches back to February 2025.\n")
# ---- 4 labor
w("## 4. Core labor targets\n")
w("Core wages (before tips and employer tax, leadership and training excluded) as % of walk-in sales.\n")
w("| Cafe | Range today (max) | 2026 actual | Pay plan adds | In Model v24 | Each point is worth | Beat to top of range today | Beat to midpoint today |\n|---|---|---|---|---|---|---|---|")
LB={}
for c in TIP:
    m=A[c]; core=100*(m['foh']/m['sales']+TIP[c]); rz=100*sum(PK['cases']['a']['raises'][c])/m['sales']; pt=m['sales']/100*(1+TAX); lo,hi,mx=RNG[c]; mid=(lo+hi)/2
    LB[c]=(core,rz,pt,(core-hi)*pt,(core-mid)*pt)
    w(f"| {c} | {lo} to {hi}% ({mx}%) | {ACT[c]}% | +{rz:.1f} pts | {core:.1f}% | {d(pt)} | {d((core-hi)*pt)} | {d((core-mid)*pt)} |")
w(f"\n- **What the pay plan does:** the raises and Hospitality 2 add 1.2 to 2.1 points to core labor for the same hours. A range set on 2026 pay is that much harder to hit in 2027.")
w("- **Where 2026 landed:** Studio just over the top of its range, Downtown at its max, 1899 over its max. Nobody ran inside the range for the year.")
w("- **Recommendation: move each range up by the pay effect, and budget at the new top.**\n")
w("| Cafe | Proposed 2027 range (max) | Budget at | Versus 2026 actual on 2027 pay | Realistic beat (midpoint) | Worth |\n|---|---|---|---|---|---|")
NEW={'Studio':(31,35,37),'Downtown':(33,37,39),'1899':(37,42,44)}
for c in TIP:
    core,rz,pt,_,_=LB[c]; lo,hi,mx=NEW[c]; mid=(lo+hi)/2; same=ACT[c]+rz
    w(f"| {c} | {lo} to {hi}% ({mx}%) | {hi}% | {same:.1f}% if hours per dollar of sales stay as in 2026 | {mid:g}% | {d((hi-mid)*pt)} |")
sdmid=sum((NEW[c][1]-(NEW[c][0]+NEW[c][1])/2)*LB[c][2] for c in ('Studio','Downtown'))
w(f"\n- This is almost exactly what Model v24 already carries (within half a point), so the budget barely moves. What changes is that the published range matches the budget.")
w(f"- Is it achievable? Studio has to take about 1 point out of hours against 2026. Downtown gets most of the way on its 4% sales growth with hours held flat, and needs about half a point more. 1899 needs sales about 10% above 2026 on the same hours, which its second-half run rate already delivers.")
w(f"- Is it profitable? At the top of the new ranges the year is the {d(A['ni_2027'])} above. Hitting the midpoints at Studio and Downtown adds about {d(sdmid)}; that is the realistic beat. The old midpoints (32% and 34%) would be worth about {d(LB['Studio'][4]+LB['Downtown'][4])} but sit 4 to 5 points below where 2026 ran on 2027 pay.")
w("- NMWA stays on its staffing rule.\n")
# ---- 5 COGS
w("## 5. COGS: is 28.5% by mid-year realistic?\n")
w("| Cafe | 2026 | Sep to Nov 2026 | In the model for 2027 | At 28.5% from July, halfway there Jan to June | Worth |\n|---|---|---|---|---|---|")
for c,tg in (('Studio',28.5),('Downtown',28.5),('1899',30.0)):
    p26=100*sum(G26[c])/sum(S26[c]); l3=100*sum(G26[c][8:11])/sum(S26[c][8:11]); p27=100*sum(G27[c])/sum(S27[c])
    h1=sum(S27[c][:6]); h2s=sum(S27[c][6:]); val=(p27-tg)/100*h2s+(p27-tg)/200*h1
    w(f"| {c}{' (planning target 30%)' if c=='1899' else ''} | {p26:.1f}% | {l3:.1f}% | {p27:.1f}% | {tg}% | {d(val)}{' (to the owner)' if c=='1899' else ''} |")
w("\n- Studio is close: 28.4% in November and 29% through the fall. Downtown is not: 31% to 32% in October and November.")
w("- The headwind is the Commissary. Its prices rose 17.7% in November and 21.2% in December. At 2026 volumes that moves roughly $45,000 a year of cost from the Commissary to the cafes, about 3.5 points of cafe COGS. That is why the Commissary goes from a $43.5k loss to breakeven, and why the model has Studio's COGS rising 1.3 points in 2027 and Downtown's flat.")
w("- The late-November menu price increase works the other way: each 1% of price is worth about 0.3 points of COGS. I do not have the size of that increase, so I cannot net the two (question 4).")
w("- **My read: 28.5% at Studio by mid-year is a stretch but possible. 28.5% at Downtown is not realistic without a further price or mix change.** Budget COGS as modeled (Studio 30.6%, Downtown 31.4%, 1899 34.1%) and treat 28.5% as the stretch. December's close will be the first month with both the new menu prices and the new Commissary prices, and will show where the run rate actually is.")
w("- Getting there at Studio and Downtown would be worth about $20,000 in 2027.\n")
# ---- 6 Share
cafes=('Studio','Downtown','1899','NMWA'); q=sum(sum(A[c]['sales_m'][3:]) for c in cafes)
w("## 6. Slipstream Share\n")
w("**How it would work:** each quarter from Q2, compare company net income with the budget for that quarter. If it is better, half of the difference goes to the team, split by hours worked. If it is at or below budget, nothing is paid.\n")
w("| Result vs budget, Q2 to Q4 | Gain | Paid to the team | With employer tax | Slipstream keeps |\n|---|---|---|---|---|")
for pts in (0,1,2,3):
    g=pts*q/100; pay=g/2*(1+TAX); w(f"| {pts} point{'s' if pts!=1 else ''} of sales better | {d(g)} | {d(g/2)} | {d(pay)} | {d(g-pay)} |")
hrs=sum(PK['floor_hours_week'].values())*39
w(f"\n- At 2 points better, the payout is about ${(2*q/200)/hrs:,.2f} an hour across the team's Q2 to Q4 hours.")
w("- It costs nothing at budget and never more than about 55% of a gain. The cost is that Slipstream gives up half of the upside in a year where the budget leaves only about $35k after your salary.")
w("- **Recommendation: do it, with three guardrails.** 1) Measure against the budget in the final model, set at the top of the labor ranges, so it is beatable. 2) Pay only when the year to date is also at or above budget, so one good quarter after a bad one does not pay out. 3) Charge the 1899 part of any payout to 1899, since its gains go to the owner first; otherwise leave 1899 out of the pool.")
w(f"- If the team hits the labor midpoints at Studio and Downtown from Q2, the payout would be roughly {d(sdmid*0.75/2*(1+TAX))} and Slipstream keeps about the same.\n")
# ---- 7 1899
n99=A['1899']['noi']; s99=A['1899']['sales']; inc=A['incentive']
w("## 7. 1899: can it be cost neutral for MRP?\n")
w("How I am reading it: MRP receives 1899's profit and pays Slipstream $5,000 a month plus the incentive fee. Cost neutral means the cafe's profit covers those fees.\n")
w("| | 2026, Jan to Nov actual | 2027 in Model v24 |\n|---|---|---|")
w(f"| 1899 sales | $182,530 | {d(s99)} |")
w(f"| Cafe profit passed to MRP | $12,733 | {d(n99)} |")
w(f"| Management fee | $55,000 | $60,000 |")
w(f"| Incentive fee | $6,953 | {d(inc)} |")
w(f"| **MRP net cost** | **$49,220** | **{d(60000+inc-n99)}** |")
gap=60000+inc-n99; cg=(100*sum(G27['1899'])/sum(S27['1899'])-30)/100*s99; lb=(LB['1899'][0]-37.5)*LB['1899'][2]
w(f"\n- Not in 2027 on this plan. The gap is about {d(gap)}, and the people plan adds about $17k of cost at 1899 (leadership shifts, raises, Hospitality 2).")
w(f"- What closes it: COGS from 34.1% to 30% is worth {d(cg)}. Core labor from 42.6% to 37.5% is worth {d(lb)}. Each extra $10,000 of sales is worth about $5,000.")
Sn=(60000-(n99+cg+lb)+0.5*s99)/0.45   # NOI(S)=n99+cg+lb+0.5*(S-s99) must equal 60,000 + 5% of S
w(f"- With both the COGS and the labor moves, the cafe profit is about {d(n99+cg+lb)} against fees of about {d(60000+0.05*s99)}. Closing the rest takes sales of about {d(round(Sn,-3))} a year, or {d(round(Sn/12,-2))} a month, against {d(s99/12)} in the plan and about $18,000 today. The incentive fee grows with sales, which is part of why the number is that high.")
w(f"- **So: cost neutral needs about {d(round(Sn/12,-3))} a month in sales with 30% COGS and labor at the midpoint.** That is a 2028 run rate if the building keeps filling, not 2027. A realistic 2027 goal is to cut MRP's net cost by a third to a half.")
w("- A faster route is the fee itself: the incentive fee rises with sales and is paid whether or not MRP is whole. Tying part of it to MRP's net result would move neutral closer, at Slipstream's expense (about $10k a year).")
w("- Please confirm the reading: that MRP pays the fees outside the cafe's books and is not charging the cafe rent (question 5).\n")
w("## Questions for you\n")
w(f"1. **Mo's raise.** Your locked list has Ines at 5% from June 1 and does not mention Mo. The model still carries Mo at 5% from mid-January ({d(mo)}). Keep it or take it out?")
w("2. **1899 sales.** Budget at the plan ($239k walk-in) or at the second-half run rate (about $215k)?")
w("3. **Labor ranges.** Adopt the proposed 2027 ranges (Studio 31 to 35, Downtown 33 to 37, 1899 37 to 42), or hold today's ranges and accept that the budget sits above the top?")
w("4. **Menu prices.** How large was the late-November increase? That decides whether 28.5% COGS is a budget or a stretch.")
w("5. **MRP.** Is my reading of cost neutral right?")
w("6. **Catering.** Set plan and stretch by location; I will put the plan in the model in place of 2026 plus 3%.")
w("7. **Hospitality 2.** Confirm +$0.50 an hour and that it applies to all hourly team members.\n")
w("## What happens next\n")
w("Model v24 has the locked people plan. Once you answer the questions, the final budget (v25) gets the catering plan, the 1899 sales call, the labor ranges and the COGS call, and becomes the baseline the Slipstream Share is measured against.\n")
out=D+'2027 Plan and Budget - Review for decisions (12-11) v1.0.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
