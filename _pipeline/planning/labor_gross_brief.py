#!/usr/bin/env python3
"""Brief for the 2027 people-plan chat: gross labor, cost of goods and prime profit by cafe and month, 2026 vs the 2027 budget.
Reads 2027 Planning/labor_gross_2026_2027.json (run labor_gross_2026_2027.py <ver> first), labor_gross_2027_v30.json (the v30 budget, for comparison)
and the recalculated models in ~/rc. v1.1 (12/21): Model v31 goal budget; 2026 on Square timecards (the team's basis)."""
import json,os,openpyxl,warnings; warnings.simplefilter('ignore')
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'; VER='v1.1'; MV='31'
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
    P[c]=dict(S6=S6,S7=S7,C6=C6,C7=C7,G6=G6,G7=G7,p6=[a-b-g for a,b,g in zip(S6,C6,G6)],p7=[a-b-g for a,b,g in zip(S7,C7,G7)],p30=sum(S7)-sum(C30)-sum(G30))
o=[]; w=o.append
w("# 2027 cafe budget: gross labor, cost of goods and prime profit, 2026 vs 2027\n")
w(f"From the financial chat, Mon 12/21/2026, {VER}. For the 2027 people-plan chat. Replaces v1.0 of this morning. Sources: Square timecards and card tips, QuickBooks through November 2026, Consolidated Model v{MV} (the 2027 goal budget). No individual pay.\n")
w("## Prime profit by cafe\n")
w("Prime profit = sales less cost of goods less gross labor (core, leadership shifts and training).\n")
w("| Cafe | 2026 | 2027, earlier budget (v30) | **2027 budget (v31)** | Change vs 2026 | Prime margin 2026 | Prime margin 2027 |\n|---|---|---|---|---|---|---|")
for c in CAFES:
    p6,p7=sum(P[c]['p6']),sum(P[c]['p7']); w(f"| {c} | {d(p6)} | {d(P[c]['p30'])} | **{d(p7)}** | {d(p7-p6)} ({100*(p7/p6-1):+.1f}%) | {pc(p6,sum(P[c]['S6']))} | {pc(p7,sum(P[c]['S7']))} |")
w("\nEvery cafe is now ahead of 2026 in dollars. Studio and Downtown margins are still slightly below 2026 because of the leadership shift plan (new money of about $15,000 at Studio and $17,000 at Downtown), a choice already made.\n")
w("## Why the earlier budget read worse, and what changed\n")
w("- **Labor sat above what the team schedules to.** v30 put the top of each range on total sales including catering, then added the pay raises on top. v31 budgets core labor as the team sees it: gross wages, raises included, at the top of each scheduling range (Studio 34%, Downtown 36%, 1899 40%) on projected walk-in sales, with no labor on catering. The raises are absorbed by efficiency. The projections workbook's 2027 labor column now shows the same numbers (v1.19).")
w("- **Training was budgeted at 1.5% of sales** against 0.4% to 1.2% actual in 2026. v31 uses 1%, the scheduling framework's plan level.")
w("- **Cost of goods had no improvement in it.** v30 was 2026 cost ratios less the November price increase, with food cost up from the Commissary price increases, catering cost as its own line at 35% of catering sales, and NMWA's catering cost counted twice (37% against 26% in 2026). v31 sets a goal: Studio and Downtown glide from the v30 level in January to 28.5% by July, 1899 to 30%, NMWA at its 2026 level (26.5%).")
w("- **Unchanged:** sales, the leadership shift plan, pay plan, health care, payroll tax (a % of sales in the model, so it does not fall with labor).")
WB31=WB[MV]['Consolidated']; WB30=WB['30']['Consolidated']
w(f"- **Company result:** 2027 net income {d(WB31['AT106'].value)} ({d(WB31['AT106'].value-120000)} after the founder salary), up from {d(WB30['AT106'].value)} in v30 and {d(WB31['AS106'].value)} in 2026.\n")
w("## Basis\n")
w("- **Gross labor** is wages before card tips are applied (hours x rate), the basis the team schedules on and the weekly report shows. Payroll tax and health care are left out, and so are Central (Mo, Ines) and Commissary labor.")
w("- **2026 January to November** is Square timecards: Manager and admin shifts are leadership, Training is training, everything else at the cafe is core. QuickBooks plus tips lands within 1 to 3% of it for the year (Studio +1.1%, Downtown -3.1%, 1899 +1.8%).")
w("- **December 2026** is the model's projection. **2027** is the budget: the model's FOH (booked net of tips) plus card tips at each cafe's 2026 rate on walk-in sales (Studio 12.3%, Downtown 12.9%, 1899 11.4%, NMWA 13.4%).")
w("- **Months are lumpy** in the books because payroll posts on pay dates; Square timecards are by shift date. Read the quarter and the year.\n")
w("## Labor, year totals\n")
w("| Cafe | Year | Walk-in sales | Core | Leadership | Training | Gross | Core % of walk-in | Scheduling target |\n|---|---|---|---|---|---|---|---|---|")
for c in CAFES:
    for y in ('2026','2027'):
        M=J[c][y]; W=tot(M,'walkin')
        w(f"| {c} | {y} | {d(W)} | {d(tot(M,'core'))} | {d(tot(M,'lead'))} | {d(tot(M,'train'))} | **{d(tot(M,'gross'))}** | {pc(tot(M,'core'),W) if c!='NMWA' or y=='2027' else 'n/a'} | {f'{100*TOP[c]:.0f}% (range top)' if c in TOP else 'staffing rule'} |")
w("\nNMWA 2026 percentages are not meaningful: the cafe was not trading normally until the summer, and most 2026 sales were catering for the museum. 2027 NMWA labor is a flat staffing level (its July to November 2026 average) plus pay raises.\n")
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
w("\nStudio 2027 in v31, as % of total sales:\n")
w("| Studio 2027 | % of total sales |\n|---|---|")
for lab,v in (("Core labor, gross",tot(S,'core')),("less card tips (paid by guests)",-tot(S,'tips')),("= 60105 FOH as booked",tot(S,'core')-tot(S,'tips')),("plus leadership shifts 60130",tot(S,'lead')),("plus training 60145",tot(S,'train')),("plus payroll tax 60200",tot(S,'tax')),("plus health 60255 and 60125",tot(S,'health')+tot(S,'lm60125'))):
    w(f"| {lab} | {100*v/Ss:.1f}% |")
w(f"| **= Total Labor in the model** | **{100*tot(S,'total_labor_model')/Ss:.1f}%** |")
w(f"\nOn walk-in sales, the same Studio core labor is {pc(tot(S,'core'),tot(S,'walkin'))}: the 34% range top, plus December's minimum coverage.\n")
w("## What Total Labor in each income statement includes\n")
w("- **Yes at all four cafes:** 60105 FOH, 60125 Location Management (zero in 2026 and 2027), 60200 payroll tax and fees, 60255 health, 60130 leadership shifts, 60145 training.")
w("- **Health is booked only at Downtown,** for the whole company plan ($9,533 in 2027). Studio, 1899 and NMWA show $0.")
w("- **Not in Total Labor:** payroll processing fees (60300, Downtown), Central labor (Mo, Ines), Commissary and SRP labor.")
w("- **2026 January to July:** leadership and training sat inside 60105 in the books; the split starts with the August close.\n")
out=D+f'2027 Cafe Labor and Prime Profit - 2026 vs 2027 Budget (12-21) {VER}.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
