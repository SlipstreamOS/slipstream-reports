#!/usr/bin/env python3
"""Brief for the 2027 people-plan chat: gross labor by cafe and month, 2026 vs 2027 budget. Reads 2027 Planning/labor_gross_2026_2027.json and ~/rc Model v30."""
import json,os,openpyxl,warnings; warnings.simplefilter('ignore')
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'; VER='v1.0'
J=json.load(open(D+'labor_gross_2026_2027.json')); CAFES=['Studio','Downtown','1899','NMWA']
wb=openpyxl.load_workbook(os.path.expanduser('~/rc/Slipstream Consolidated Model 2026 v30.xlsx'),data_only=True)
D48={c:float(wb[f'Income Statement - {c}']['D48'].value) for c in CAFES}
d=lambda x: ("-" if x<-0.5 else "")+f"${abs(x):,.0f}"; pc=lambda a,b: f"{100*a/b:.1f}%" if b else "n/a"
MON=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
tot=lambda M,f: sum(x[f] for x in M)
o=[]; w=o.append
w("# 2027 labor on a gross basis: 2026 vs 2027 budget, by cafe and month\n")
w(f"From the financial chat, Mon 12/21/2026, {VER}. For the 2027 people-plan chat. Source: QuickBooks through November 2026, Square card tips and timecards, Consolidated Model v30 (2027 budget). No individual pay.\n")
w("## Basis\n")
w("- **Gross** means wages before tips are applied. Slipstream pays guaranteed rates and card tips count toward them, so QuickBooks 60105 FOH Labor is booked net of tips. Gross core = 60105 + card tips. Leadership shifts (60130) and training (60145) carry no tips and are already gross.")
w("- **Excludes** payroll tax (60200), health care (60255), Central (Mo, Ines) and Commissary labor.")
w("- **2026 January to November:** books plus Square card tips. 60130 and 60145 only exist from the August close, so January to July is split by each month's Square timecard wages (Manager and admin shifts to leadership, Training to training). Books plus tips land within 1 to 3% of Square timecard wages for the year: Studio +1.5%, Downtown -3%, 1899 +1%.")
w("- **December 2026:** the model's projection (top of each range), not actuals.")
w("- **2027:** Model v30. Tips are added back at each cafe's 2026 card-tip rate on walk-in sales (Studio 12.3%, Downtown 12.9%, 1899 11.4%, NMWA 13.4% for September to November), because catering carries no card tips.")
w("- **Months are lumpy** (about +/- $2,000) because payroll posts on pay dates. Read the year and the quarter, not one month.\n")
w("## Year totals\n")
w("| Cafe | Year | Walk-in sales | Core | Leadership | Training | Gross | Core % of walk-in | Gross % of total sales |\n|---|---|---|---|---|---|---|---|---|")
for c in CAFES:
    for y in ('2026','2027'):
        M=J[c][y]; W=tot(M,'walkin'); S=tot(M,'sales')
        w(f"| {c} | {y} | {d(W)} | {d(tot(M,'core'))} | {d(tot(M,'lead'))} | {d(tot(M,'train'))} | **{d(tot(M,'gross'))}** | {pc(tot(M,'core'),W) if c!='NMWA' or y=='2027' else 'n/a'} | {pc(tot(M,'gross'),S)} |")
w("\nNMWA 2026 percentages are not meaningful: the cafe was not trading normally until the summer, and most of its 2026 sales were one catering client.\n")
for c in CAFES:
    w(f"## {c} by month\n")
    w("| Month | 2026 Core | Leadership | Training | **2026 Gross** | 2027 Core | Leadership | Training | **2027 Gross** | Change |\n|---|---|---|---|---|---|---|---|---|---|")
    A=J[c]['2026']; B=J[c]['2027']
    for i in range(12):
        a,b=A[i],B[i]; lab=MON[i]+(' (proj.)' if i==11 else '')
        w(f"| {lab} | {d(a['core'])} | {d(a['lead'])} | {d(a['train'])} | **{d(a['gross'])}** | {d(b['core'])} | {d(b['lead'])} | {d(b['train'])} | **{d(b['gross'])}** | {d(b['gross']-a['gross'])} |")
    w(f"| **Year** | **{d(tot(A,'core'))}** | **{d(tot(A,'lead'))}** | **{d(tot(A,'train'))}** | **{d(tot(A,'gross'))}** | **{d(tot(B,'core'))}** | **{d(tot(B,'lead'))}** | **{d(tot(B,'train'))}** | **{d(tot(B,'gross'))}** | **{d(tot(B,'gross')-tot(A,'gross'))}** |")
    w(f"| % of walk-in | {pc(tot(A,'core'),tot(A,'walkin')) if c!='NMWA' else ''} | {pc(tot(A,'lead'),tot(A,'walkin')) if c!='NMWA' else ''} | {pc(tot(A,'train'),tot(A,'walkin')) if c!='NMWA' else ''} | {pc(tot(A,'gross'),tot(A,'walkin')) if c!='NMWA' else ''} | {pc(tot(B,'core'),tot(B,'walkin'))} | {pc(tot(B,'lead'),tot(B,'walkin'))} | {pc(tot(B,'train'),tot(B,'walkin'))} | {pc(tot(B,'gross'),tot(B,'walkin'))} | |")
    w(f"\nCard tips included in core: 2026 {d(tot(A,'tips'))}, 2027 {d(tot(B,'tips'))}. Walk-in sales: 2026 {d(tot(A,'walkin'))}, 2027 {d(tot(B,'walkin'))}.\n")
# definitions
S=J['Studio']['2027']; Ssum=tot(S,'sales'); ws=wb['Income Statement - Studio']
g=lambda r: sum(float(ws.cell(r,k).value or 0) for k in range(32,44))
foh,tax,hl,lead,trn,lm,tl=g(48),g(51),g(52),g(100),g(101),g(50),g(53)
w("## How core labor % is defined, and why it differs from Total Labor\n")
w("Three different measures are in use:\n")
w("| Measure | Wages counted | Tips | Tax and health | Leadership and training | Denominator |\n|---|---|---|---|---|---|")
w("| Weekly report Core Labor % | Square timecard wages (hours x rate) | Before tips (gross) | No | No (Manager, admin, Training shifts left out; commissary work left out) | Core walk-in sales (no catering, no invoices) |")
w("| Budget summary core labor | Model 60105 FOH | Added back at the model's tip rate on total sales | No | No | Total sales including catering |")
w("| Model Total Labor % | 60105 + 60125 + 60200 + 60255 + 60130 + 60145 | Net of tips | Yes | Yes | Total sales including catering |")
w(f"\nThe first two are the same idea (gross core wages); the budget's denominator includes catering. Total Labor is the P&L cost. Studio 2027 bridge:\n")
w("| Studio 2027 | % of total sales |\n|---|---|")
w(f"| Core labor, gross (budget summary) | {100*(foh/Ssum+0.123):.1f}% |")
w(f"| less card tips (paid by guests, not Slipstream) | -12.3% |")
w(f"| = 60105 FOH as booked | {100*foh/Ssum:.1f}% |")
w(f"| plus leadership shifts 60130 | {100*lead/Ssum:.1f}% |")
w(f"| plus training 60145 | {100*trn/Ssum:.1f}% |")
w(f"| plus payroll tax 60200 | {100*tax/Ssum:.1f}% |")
w(f"| plus health 60255 and 60125 | {100*(hl+lm)/Ssum:.1f}% |")
w(f"| **= Total Labor in the model** | **{100*tl/Ssum:.1f}%** |")
w("\nThis brief's Studio 2027 core is 35.2% of total sales, not 35.3%, because it adds back tips on walk-in sales only (real tips), not on catering.\n")
w("## What Total Labor in each income statement includes\n")
w("- **Yes at all four cafes:** 60105 FOH, 60125 Location Management (zero in 2026 and 2027), 60200 payroll tax and fees, 60255 health, 60130 leadership shifts, 60145 training. Row 53 sums all six.")
w("- **Health is booked only at Downtown.** The whole company plan sits there: 2026 about $4,200, 2027 budget $9,533. Studio, 1899 and NMWA show $0.")
w("- **Not in Total Labor:** payroll processing fees (60300, Downtown, below operating income), Central labor (Mo, Ines), Commissary and SRP labor.")
w("- **2026 January to July:** leadership and training were inside 60105 (the split started with the August close), so Total Labor is complete but the lines are not.\n")
w("## One thing worth a decision\n")
cat={c:D48[c]*(tot(J[c]['2027'],'sales')-tot(J[c]['2027'],'walkin')) for c in CAFES}
w(f"The budget sets 2027 FOH as the range top minus tips **on total sales, including catering**. Catering therefore gets labor at the walk-in rate: Downtown {d(cat['Downtown'])}, 1899 {d(cat['1899'])}, Studio {d(cat['Studio'])}, NMWA {d(cat['NMWA'])} (NMWA's labor line is 22% of total sales, so it also rises in NMWA Nights months and falls in summer, when the cafe is still open). In 2026 the labor that served catering sat inside the walk-in %, so on walk-in sales the 2027 budget looks higher than 2026 partly for this reason. Downtown is the big one:\n")
DT=J['Downtown']; W7=tot(DT['2027'],'walkin')
w(f"| Downtown core, % of walk-in | |\n|---|---|")
w(f"| 2026 actual (books plus tips) | {pc(tot(DT['2026'],'core'),tot(DT['2026'],'walkin'))} |")
w(f"| 2027 budget | {pc(tot(DT['2027'],'core'),W7)} |")
w(f"| of which catering allowance | {100*cat['Downtown']/W7:.1f} points |")
w(f"| of which pay plan raises on floor hours | {100*6844/W7:.1f} points |")
w(f"| 2027 budget without the catering allowance | {pc(tot(DT['2027'],'core')-cat['Downtown'],W7)} |")
w(f"\nSo about {d(cat['Downtown'])} of Downtown's 2027 labor budget is a catering allowance that 2026 never spent as a separate amount. It can be read as cushion inside the budget, or taken out in the next model version so the budget matches how the ranges are measured. Ryan kept the budget assumptions on 12/18; this is for the planning conversation.\n")
out=D+f'2027 Labor Gross Basis - 2026 vs 2027 by Cafe (12-21) {VER}.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
