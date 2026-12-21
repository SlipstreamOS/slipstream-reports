#!/usr/bin/env python3
"""Brief for the 2027 people-plan chat: gross labor, cost of goods and prime profit by cafe and month, 2026 vs the 2027 budget.
Reads 2027 Planning/labor_gross_2026_2027.json (run labor_gross_2026_2027.py <ver> first), labor_gross_2027_v30.json (the v30 budget, for comparison)
and the recalculated models in ~/rc. v1.1 (12/21): Model v31 goal budget; 2026 on Square timecards (the team's basis)."""
import json,os,openpyxl,warnings; warnings.simplefilter('ignore')
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'; VER='v1.2'; MV='32'
J=json.load(open(D+'labor_gross_2026_2027.json')); J30=json.load(open(D+'labor_gross_2027_v30.json')); CAFES=['Studio','Downtown','1899','NMWA']
WB={v:openpyxl.load_workbook(os.path.expanduser(f'~/rc/Slipstream Consolidated Model 2026 v{v}.xlsx'),data_only=True) for v in ('30',MV)}
def m(v,c,r,y): ws=WB[v][f'Income Statement - {c}']; s=19 if y=='2026' else 32; return [float(ws.cell(r,s+i).value or 0) for i in range(12)]
d=lambda x: ("-" if x<-0.5 else "")+f"${abs(x):,.0f}"; k=lambda x: ("-" if x<-50 else "")+f"{abs(x)/1000:,.1f}"
pc=lambda a,b: f"{100*a/b:.1f}%" if b else ""; MON=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
tot=lambda M,f: sum(x[f] for x in M); TOP={'Studio':.34,'Downtown':.36,'1899':.40}
P={}
for c in CAFES:
    S6,S7,C6,C7=m(MV,c,35,'2026'),m(MV,c,35,'2027'),m(MV,c,43,'2026'),m(MV,c,43,'2027'); C30=m('30',c,43,'2027')
    G6=[x['gross'] for x in J[c]['2026']]; G7=[x['gross'] for x in J[c]['2027']]; G30=[x['gross'] for x in J30[c]['2027']]
    P[c]=dict(S6=S6,S7=S7,C6=C6,C7=C7,G6=G6,G7=G7,p6=[a-b-g for a,b,g in zip(S6,C6,G6)],p7=[a-b-g for a,b,g in zip(S7,C7,G7)],p30=0)
o=[]; w=o.append
w("# 2027 cafe budget: gross labor, cost of goods and prime profit, 2026 vs 2027\n")
w(f"From the financial chat, Mon 12/21/2026, {VER}. For the 2027 people-plan chat. Replaces v1.0 and v1.1 of earlier today. Sources: Square timecards and card tips, QuickBooks through November 2026, Consolidated Model v{MV} (the 2027 budget, realistic basis). No individual pay.\n")
HR=json.load(open(D+'core_labor_hours_2027.json')); cm=WB[MV][[x for x in WB[MV].sheetnames if 'Commissary' in x and 'Income' in x][0]]
ratio=[float(cm.cell(21,19+i).value or 0)/float(cm.cell(19,19+i).value or 1) for i in range(12)]; R27=float(cm['D21'].value)
ADJ={c:sum(max(0,R27-ratio[i])*m(MV,c,29,'2026')[i] for i in range(12)) for c in CAFES}
h=lambda c,f: sum(x.get(f,0) for x in HR[c]['months'])
w("## Prime profit by cafe\n")
w("Prime profit = sales less cost of goods less gross labor (core, leadership shifts and training).\n")
w("| Cafe | 2026 as booked | 2026 at today's Commissary prices (estimate) | **2027 budget** | vs 2026 as booked | vs 2026 like for like |\n|---|---|---|---|---|---|")
for c in CAFES:
    p6,p7=sum(P[c]['p6']),sum(P[c]['p7']); w(f"| {c} | {d(p6)} | {d(p6-ADJ[c])} | **{d(p7)}** | {d(p7-p6)} | {d(p7-p6+ADJ[c])} |")
w("\n**Read this first.** On a realistic build, 1899 and NMWA are ahead of 2026. Studio is slightly below 2026 as booked and Downtown is clearly below. Three things explain it:\n")
w(f"1. **The Commissary price increases moved cost onto the cafes.** The Commissary lost about $43,500 in 2026 and is budgeted to break even in 2027, because it now charges the cafes about 38% of their food sales against about 28% through October 2026. That is roughly {d(sum(ADJ.values()))} a year of cost the cafes did not carry in 2026: about {d(ADJ['Studio'])} at Studio and {d(ADJ['Downtown'])} at Downtown (estimated from food sales; the December close will show the real split). It is about the same size as the menu price increase, which is why cost of goods % does not fall. The company as a whole is no worse off: the Commissary's result improves by the same amount.")
w(f"2. **Leadership shifts are new money:** {d(tot(J['Studio']['2027'],'lead')-tot(J['Studio']['2026'],'lead'))} at Studio and {d(tot(J['Downtown']['2027'],'lead')-tot(J['Downtown']['2026'],'lead'))} at Downtown over 2026.")
w("3. **Pay:** current rates are about 3% above the 2026 average, plus the pay plan raises, on the same hours as 2026.\n")
w("Like for like (2026 restated at today's Commissary prices), Studio, 1899 and NMWA improve and Downtown is level.\n")
w("## Core labor from hours\n")
w("Built from hours, not a percentage: the core hours actually worked on each day's 2026 base date (Square timecards), plus template hours where 2027 sales move a week into a higher schedule-template tier, at each cafe's current average rate (October 1 to December 12, 2026) plus the pay plan raises.\n")
w("| Cafe | 2027 budget hours | of which added for higher sales | Current rate | Pay plan raises | Core wages | % of walk-in | Range (max) | If run on the Sep 2026 templates | Hours to cut to get there |\n|---|---|---|---|---|---|---|---|---|---|")
RG={'Studio':'30 to 34% (36%)','Downtown':'32 to 36% (38%)','1899':'35 to 40% (42%)'}
for c in ('Studio','Downtown','1899'):
    W=h(c,'walkin'); w(f"| {c} | {h(c,'hours'):,.0f} | {h(c,'hours_step'):,.0f} | ${HR[c]['rate']:.2f} | {d(h(c,'raises'))} | {d(h(c,'wages'))} | **{pc(h(c,'wages'),W)}** | {RG[c]} | {pc(h(c,'wages_template'),W)} | {h(c,'hours')-h(c,'hours_template'):,.0f} ({(h(c,'hours')-h(c,'hours_template'))/52:.0f} a week) |")
w(f"| NMWA | {h('NMWA','hours'):,.0f} | | ${HR['NMWA']['rate']:.2f} | {d(h('NMWA','raises'))} | {d(h('NMWA','wages'))} | staffing rule | | | |")
w(f"\n- **The ranges do not hold on 2026 hours.** With the raises, Studio lands just over the top of its range, 1899 over the top, and Downtown above its 38% maximum. The September templates do fit the ranges, but they need fewer hours than 2026 actually used: about 8 a week at Studio, 20 at Downtown and 10 at 1899.")
w(f"- **Downtown's catering is inside these hours.** The same team produces about $46,000 of catering, which the walk-in % does not count. On total sales Downtown is {pc(h('Downtown','wages'),sum(P['Downtown']['S7']))}.")
w(f"- **NMWA** is {HR['NMWA']['hours_per_open_day']:.2f} hours per open day (its September to November 2026 average) x {h('NMWA','open_days'):.0f} open days.")
w("- **Slow months run high** because coverage does not fall with sales: Studio is 37% to 39% in January, February, July, August and December; Downtown is above 41% in seven months and 48% in August.\n")
w("## Basis\n")
w("- **Gross labor** is wages before card tips are applied (hours x rate), the basis the team schedules on and the weekly report shows. Payroll tax and health care are left out, and so are Central (Mo, Ines) and Commissary labor.")
w("- **2026 January to November** is Square timecards: Manager and admin shifts are leadership, Training is training, everything else at the cafe is core. QuickBooks plus tips lands within 1 to 3% of it for the year (Studio +1.1%, Downtown -3.1%, 1899 +1.8%).")
w("- **December 2026** is the model's projection. **2027** core labor is the hours build above; leadership shifts are the people plan; training is 1.5% of sales.")
w("- **Months are lumpy** in the books because payroll posts on pay dates; Square timecards are by shift date. Read the quarter and the year.\n")
w("## Labor, year totals\n")
w("| Cafe | Year | Walk-in sales | Core | Leadership | Training | Gross | Core % of walk-in | Scheduling target |\n|---|---|---|---|---|---|---|---|---|")
for c in CAFES:
    for y in ('2026','2027'):
        M=J[c][y]; W=tot(M,'walkin')
        w(f"| {c} | {y} | {d(W)} | {d(tot(M,'core'))} | {d(tot(M,'lead'))} | {d(tot(M,'train'))} | **{d(tot(M,'gross'))}** | {pc(tot(M,'core'),W) if c!='NMWA' else 'n/a'} | {f'{100*TOP[c]:.0f}% (range top)' if c in TOP else 'staffing rule'} |")
w("\nNMWA 2026 percentages are not meaningful: the cafe was not trading normally until the summer, and most 2026 sales were catering for the museum.\n")
for c in CAFES:
    A=J[c]['2026']; B=J[c]['2027']; p=P[c]
    w(f"## {c}\n")
    w("**Labor by month** (dollars)\n")
    w("| Month | 2026 Core | Leadership | Training | **2026 Gross** | 2027 Core | Leadership | Training | **2027 Gross** | 2027 core % of walk-in |\n|---|---|---|---|---|---|---|---|---|---|")
    for i in range(12):
        a,b=A[i],B[i]; lab=MON[i]+(' (proj.)' if i==11 else '')
        w(f"| {lab} | {d(a['core'])} | {d(a['lead'])} | {d(a['train'])} | **{d(a['gross'])}** | {d(b['core'])} | {d(b['lead'])} | {d(b['train'])} | **{d(b['gross'])}** | {pc(b['core'],b['walkin'])} |")
    w(f"| **Year** | **{d(tot(A,'core'))}** | **{d(tot(A,'lead'))}** | **{d(tot(A,'train'))}** | **{d(tot(A,'gross'))}** | **{d(tot(B,'core'))}** | **{d(tot(B,'lead'))}** | **{d(tot(B,'train'))}** | **{d(tot(B,'gross'))}** | **{pc(tot(B,'core'),tot(B,'walkin'))}** |\n")
    w("**Prime profit by month** (thousands)\n")
    w("| Month | 2026 Sales | COGS % | Gross labor | **2026 Prime** | 2027 Sales | COGS % | Gross labor | **2027 Prime** | Change |\n|---|---|---|---|---|---|---|---|---|---|")
    for i in range(12):
        lab=MON[i]+(' (proj.)' if i==11 else '')
        w(f"| {lab} | {k(p['S6'][i])} | {pc(p['C6'][i],p['S6'][i])} | {k(p['G6'][i])} | **{k(p['p6'][i])}** | {k(p['S7'][i])} | {pc(p['C7'][i],p['S7'][i])} | {k(p['G7'][i])} | **{k(p['p7'][i])}** | {k(p['p7'][i]-p['p6'][i])} |")
    w(f"| **Year** | **{k(sum(p['S6']))}** | **{pc(sum(p['C6']),sum(p['S6']))}** | **{k(sum(p['G6']))}** | **{k(sum(p['p6']))}** | **{k(sum(p['S7']))}** | **{pc(sum(p['C7']),sum(p['S7']))}** | **{k(sum(p['G7']))}** | **{k(sum(p['p7']))}** | **{k(sum(p['p7'])-sum(p['p6']))}** |\n")
S=J['Studio']['2027']; Ss=sum(P['Studio']['S7'])
w("## How core labor % is defined, and why it differs from Total Labor\n")
w("| Measure | Wages counted | Tips | Tax and health | Leadership and training | Denominator |\n|---|---|---|---|---|---|")
w("| Weekly report and this brief: core labor % | Square timecard wages (hours x rate), pay raises included | Before tips (gross) | No | No | Walk-in sales (no catering, no invoices) |")
w("| Model Total Labor % | 60105 + 60125 + 60200 + 60255 + 60130 + 60145 | Net of tips | Yes | Yes | Total sales including catering |")
w("\nStudio 2027, as % of total sales:\n")
w("| Studio 2027 | % of total sales |\n|---|---|")
for lab,v in (("Core labor, gross",tot(S,'core')),("less card tips (paid by guests)",-tot(S,'tips')),("= 60105 FOH as booked",tot(S,'core')-tot(S,'tips')),("plus leadership shifts 60130",tot(S,'lead')),("plus training 60145",tot(S,'train')),("plus payroll tax 60200",tot(S,'tax')),("plus health 60255 and 60125",tot(S,'health')+tot(S,'lm60125'))):
    w(f"| {lab} | {100*v/Ss:.1f}% |")
w(f"| **= Total Labor in the model** | **{100*tot(S,'total_labor_model')/Ss:.1f}%** |")
w(f"\nOn walk-in sales, the same Studio core labor is {pc(tot(S,'core'),tot(S,'walkin'))}.\n")
w("## What Total Labor in each income statement includes\n")
w("- **Yes at all four cafes:** 60105 FOH, 60125 Location Management (zero in 2026 and 2027), 60200 payroll tax and fees, 60255 health, 60130 leadership shifts, 60145 training.")
w("- **Health is booked only at Downtown,** for the whole company plan ($9,533 in 2027). Studio, 1899 and NMWA show $0.")
w("- **Not in Total Labor:** payroll processing fees (60300, Downtown), Central labor (Mo, Ines), Commissary and SRP labor.")
w("- **2026 January to July:** leadership and training sat inside 60105 in the books; the split starts with the August close.\n")
out=D+f'2027 Cafe Labor and Prime Profit - 2026 vs 2027 Budget (12-21) {VER}.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
