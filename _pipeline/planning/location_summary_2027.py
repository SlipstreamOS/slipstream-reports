#!/usr/bin/env python3
"""Location financial summary, 2026 and the 2027 budget, one table per cafe in the planning chat's appendix format (Ryan 12/21/2026).
usage: location_summary_2027.py <model version> <recalculated projections workbook>   (run labor_gross_2026_2027.py <version> first)
Prime cost = cost of goods + CORE labor (the weekly report's basis). Leadership shifts and training are shown below it and are not in prime."""
import os,sys,json,csv,collections,datetime as dt,warnings,openpyxl
warnings.simplefilter('ignore')
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); D=ROOT+'/2027 Planning/'; V=sys.argv[1]; VER='v1.2'
J=json.load(open(D+'labor_gross_2026_2027.json')); wb=openpyxl.load_workbook(os.path.expanduser(f'~/rc/Slipstream Consolidated Model 2026 v{V}.xlsx'),data_only=True); pw=openpyxl.load_workbook(sys.argv[2],data_only=True)
CAFES=['Studio','Downtown','1899','NMWA']; DM={'Studio':'Studio','Downtown':'Downtown','1899':'1899 Penn','NMWA':'NMWA'}; TOP={'Studio':.34,'Downtown':.36,'1899':.40}; PRICE={'Studio':.0322,'Downtown':.0303,'1899':.032,'NMWA':0}
WKND={'Studio':True,'Downtown':False,'1899':False,'NMWA':True}
def row(c,r,y): ws=wb[f'Income Statement - {c}']; s=19 if y==2026 else 32; return [float(ws.cell(r,s+i).value or 0) for i in range(12)]
T6=collections.defaultdict(lambda:[0.0,0.0,0])     # (cafe, month, weekend) -> walk-in txns, walk-in sales, open days (2026 actual)
for r in csv.DictReader(open(ROOT+'/_pipeline/shared/daily_metrics.csv')):
    if not r['date'].startswith('2026'): continue
    d=dt.date.fromisoformat(r['date']); t=float(r['walkin_transactions'] or 0)
    if t<=0: continue
    k=(r['cafe'],d.month,d.weekday()>=5); T6[k][0]+=t; T6[k][1]+=float(r['walkin_net_sales'] or 0); T6[k][2]+=1
k1=lambda x: ("-" if x<-0.05 else "")+f"{abs(x)/1000:,.1f}"; pct=lambda a,b: f"{100*a/b:.1f}%" if b else ""
def chg(a,b,kind):
    if kind=='pct': return f"{100*(b/a-1):+.1f}%" if a else ""
    return f"{100*(b-a):+.1f} pts"
o=[]; w=o.append
w("# Location financial summary: 2026 and the 2027 budget\n")
w(f"From the financial chat, Mon 12/21/2026, {VER}. Budget Model v{V} (realistic basis: core labor from hours and rates, training 1.5%, cost of goods with the menu price increase and the Commissary price increases). Dollars in thousands. 2026 is January to November actual plus a December projection. No individual pay.\n")
w("**Prime cost is cost of goods plus core labor**, the basis the cafes budget and schedule on and the weekly report uses. Leadership shifts and training are shown below the prime lines and are not part of it.\n")
SUM=[]
for c in CAFES:
    S={y:row(c,35,y) for y in (2026,2027)}; CAT={y:row(c,30,y) for y in (2026,2027)}; CG={y:row(c,43,y) for y in (2026,2027)}
    BV={y:(row(c,37,y),row(c,27,y)) for y in (2026,2027)}; FD={y:(row(c,39,y),row(c,29,y)) for y in (2026,2027)}
    L={y:J[c][str(y)] for y in (2026,2027)}
    cols=[('2026 Jan to Nov',2026,range(0,11)),('Dec proj.',2026,[11])]+[(f"{m} 27",2027,[i]) for i,m in enumerate(['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'])]+[('2026 full year',2026,range(12)),('2027 budget',2027,range(12))]
    sm=lambda a,y,rg: sum(a[y][i] for i in rg); lb=lambda f,y,rg: sum(L[y][i][f] for i in rg)
    # guests and ticket
    ws7=pw[f'{c} 2027']; P7=collections.defaultdict(lambda:[0.0,0])
    for r in range(6,371):
        dd=ws7.cell(r,6).value; g=ws7.cell(r,7).value
        if isinstance(dd,dt.datetime) and isinstance(g,(int,float)) and g>0: k=(dd.month,dd.weekday()>=5); P7[k][0]+=g; P7[k][1]+=1
    def base_ticket(m,we):
        t=T6.get((DM[c],m,we))
        if t and t[0]>50 and not (c=='NMWA' and m<7): return t[1]/t[0]
        a=[T6[(DM[c],mm,we)] for mm in (9,10,11)]; return sum(x[1] for x in a)/max(1,sum(x[0] for x in a))
    def guests(y,rg,we):
        if y==2026: tx=sum(T6[(DM[c],i+1,we)][0] for i in rg); sl=sum(T6[(DM[c],i+1,we)][1] for i in rg); dy=sum(T6[(DM[c],i+1,we)][2] for i in rg)
        else:
            tx=sl=dy=0
            for i in rg:
                s_,n_=P7[(i+1,we)]; tk=base_ticket(i+1,we)*(1+(PRICE[c] if i<11 else 0)); tx+=s_/tk if tk else 0; sl+=s_; dy+=n_
        return (tx/dy if dy else 0, sl/tx if tx else 0)
    def line(lab,fn,kind=None):
        v=[fn(y,rg) for _,y,rg in cols]; a,b=fn(2026,range(12)),fn(2027,range(12)); return (lab,v,a,b,kind)
    R=[]
    R.append(line('Walk-in sales',lambda y,rg: sm(S,y,rg)-sm(CAT,y,rg),'pct')); R.append(line('Catering and events',lambda y,rg: sm(CAT,y,rg),'pct')); R.append(line('**Total sales**',lambda y,rg: sm(S,y,rg),'pct'))
    G=[('Weekday',False)]+([('Weekend',True)] if WKND[c] else [])
    for nm,we in G:
        R.append((f'{nm} guests per day',[guests(y,rg,we)[0] for _,y,rg in cols],guests(2026,range(12),we)[0],guests(2027,range(12),we)[0],'n'))
        R.append((f'{nm} average ticket',[guests(y,rg,we)[1] for _,y,rg in cols],guests(2026,range(12),we)[1],guests(2027,range(12),we)[1],'$'))
    CC={y:[a+b+x for a,b,x in zip(row(c,37,y),row(c,39,y),row(c,42,y))] for y in (2026,2027)}; KC={y:row(c,41,y) for y in (2026,2027)}
    if c=='NMWA':
        CC[2027]=[0.35*(x-y) for x,y in zip(S[2027],CAT[2027])]; KC[2027]=[t-x for t,x in zip(CG[2027],CC[2027])]   # the model scales its lines to this blend; show the inputs
        R.append(line('Core cost of goods, % of walk-in sales',lambda y,rg: (sum(CC[y][i] for i in rg if S[y][i]-CAT[y][i]>0),sum(S[y][i]-CAT[y][i] for i in rg if S[y][i]-CAT[y][i]>0)),'r')); R.append(line('Catering cost, % of catering sales',lambda y,rg: (sum(KC[y][i] for i in rg),sum(CAT[y][i] for i in rg)),'r'))
    else: R.append(line('Beverage cost, % of beverage sales',lambda y,rg: (sum(BV[y][0][i] for i in rg),sum(BV[y][1][i] for i in rg)),'r')); 
    if c!='NMWA': R.append(line('Food cost, % of food sales',lambda y,rg: (sum(FD[y][0][i] for i in rg),sum(FD[y][1][i] for i in rg)),'r'))
    R.append(line('Cost of goods',lambda y,rg: sm(CG,y,rg),'pct')); R.append(line('Cost of goods, % of sales',lambda y,rg: (sm(CG,y,rg),sm(S,y,rg)),'r'))
    R.append(line('Core labor (gross)',lambda y,rg: lb('core',y,rg),'pct'))
    if c in TOP:
        R.append(line('Core labor, % of walk-in sales',lambda y,rg: (lb('core',y,rg),sm(S,y,rg)-sm(CAT,y,rg)),'r')); R.append(('Scheduling target (top of range)',[TOP[c]]*len(cols),TOP[c],TOP[c],'t'))
    R.append(line('Core labor, % of total sales',lambda y,rg: (lb('core',y,rg),sm(S,y,rg)),'r'))
    R.append(line('**Prime cost, % of sales**',lambda y,rg: (sm(CG,y,rg)+lb('core',y,rg),sm(S,y,rg)),'r'))
    R.append(line('**Prime profit**',lambda y,rg: sm(S,y,rg)-sm(CG,y,rg)-lb('core',y,rg),'pct')); R.append(line('**Prime margin, % of sales**',lambda y,rg: (sm(S,y,rg)-sm(CG,y,rg)-lb('core',y,rg),sm(S,y,rg)),'r'))
    R.append(line('Not in prime: leadership shifts',lambda y,rg: lb('lead',y,rg),'pct')); R.append(line('Not in prime: training',lambda y,rg: lb('train',y,rg),'pct'))
    w(f"## {c}\n"); w("| | "+" | ".join(x[0] for x in cols)+" | Change |"); w("|---"*(len(cols)+2)+"|")
    for lab,v,a,b,kind in R:
        if kind=='r': cells=[pct(*x) for x in v]; ch=chg(a[0]/a[1] if a[1] else 0,b[0]/b[1] if b[1] else 0,'pts') if a[1] and b[1] and a[0] else ''
        elif kind=='t': cells=[f"{100*x:.0f}%" for x in v]; ch=''
        elif kind=='n': cells=[f"{x:,.0f}" if x else '' for x in v]; ch=chg(a,b,'pct') if a else ''
        elif kind=='$': cells=[f"${x:,.2f}" if x else '' for x in v]; ch=chg(a,b,'pct') if a else ''
        else: cells=[k1(x) for x in v]; ch=chg(a,b,'pct') if a>500 else ''
        if c=='NMWA' and lab.startswith(('Weekday','Weekend')) : ch=''
        w(f"| {lab} | "+" | ".join(cells)+f" | {ch} |")
    p6=sum(S[2026])-sum(CG[2026])-lb('core',2026,range(12)); p7=sum(S[2027])-sum(CG[2027])-lb('core',2027,range(12)); SUM.append((c,p6,p7,sum(S[2026]),sum(S[2027])))
    note={'Studio':'Studio is closed April 17, 2027 for an event. Other closures (event days, the upgrade week) are not in the budget yet.','Downtown':"Downtown's core hours also produce its catering, which the walk-in % does not count; the % of total sales line shows it with catering included.",'1899':'1899 sales are built from its second-half 2026 run rate. 2026 first-half months were still ramping up.','NMWA':'NMWA 2026 percentages are not comparable: the cafe was not trading normally until the summer and most 2026 sales were catering for the museum. Labor follows the staffing rule (one person a day, two on community days), not a % target. 2027 cost of goods is 35% of walk-in sales (2026 ran in the mid 40s once the cafe was open) and catering cost at its 2026 share of catering sales. 2026 catering cost posts in different months from the sales, so read its year figure.'}[c]
    w(f"\n{note}\n")
w("## Prime profit, all locations\n"); w("| Cafe | 2026 | 2027 budget | Change | Prime margin 2026 | Prime margin 2027 |\n|---|---|---|---|---|---|")
for c,p6,p7,s6,s7 in SUM: w(f"| {c} | ${p6:,.0f} | ${p7:,.0f} | {'-' if p7<p6 else '+'}${abs(p7-p6):,.0f} ({100*(p7/p6-1):+.1f}%) | {pct(p6,s6)} | {pct(p7,s7)} |")
w("\n## Notes\n")
w("- **Labor is gross:** wages before card tips are applied, the basis the weekly report and scheduling use. Payroll tax and health care are left out. 2026 is Square timecards.")
w("- **2027 core labor is hours x rate:** the core hours worked on each day's 2026 base date, plus template hours where sales move a week into a higher tier, at current rates plus the pay plan raises. The scheduling targets are unchanged (Ryan 12/21): Studio 30 to 34%, Downtown 32 to 36%, 1899 35 to 40%. The budget sits a little above them because it carries 2026 hours and slow weeks that run over with Ryan's approval. The target is what the cafes schedule to; the budget is the realistic case, and scheduling to target beats it.")
w("- **Cost of goods** uses 2026 ratios with the November menu price increase taken out and the Commissary price increases in. The Commissary now charges the cafes more (about $40,000 a year in total, estimated), which offsets most of the price increase. Beverage and food cost lines exclude catering cost, which is its own line in the model.")
w("- **Guests and average ticket** are walk-in transactions (no invoices); December 2026 is month to date through December 18. 2027 takes each month's 2026 average ticket plus the menu price effect, and derives guests from budgeted walk-in sales.")
w("- **Months are lumpy** in 2026 cost of goods because inventory is counted monthly. Read the quarter and the year.")
out=D+f'2027 Location Financial Summary - 2026 and 2027 Budget (12-21) {VER}.md'; open(out,'w').write("\n".join(o)+"\n"); print(out)
for x in SUM: print(x[0],round(x[1]),round(x[2]))
