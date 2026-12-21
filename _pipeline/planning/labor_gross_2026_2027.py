#!/usr/bin/env python3
"""Gross labor by cafe and month, 2026 (Jan-Nov books + Square, Dec model projection) and 2027 budget (Model v30), for the 2027 people plans.
Gross = wages before tips are applied: QuickBooks 60105 FOH is net of credit card tips (tips count toward the guaranteed rate),
so core gross = 60105 + tips. 60130 leadership shifts and 60145 training carry no tips and are already gross.
2026 Jan-Nov: Square timecard wages (hours x rate), the weekly report's basis (Ryan 12/21: the team schedules gross rates against projected sales).
Books basis (60105 + card tips + 60130 + 60145) is kept per month as a check. Dec 2026 and 2027: model; tips at the model's own rate (Studio 12.3%, Downtown 12.8%, 1899 11.2% of total sales,
the model's IS!D48 rate); here tips are the 2026 actual card-tip rate on walk-in sales (NMWA: Sep-Nov), since catering carries no card tips.
Writes 2027 Planning/labor_gross_2026_2027.json and prints the tables."""
import os,sys,json,csv,glob,collections,datetime as dt,warnings,openpyxl
warnings.simplefilter('ignore')
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); V=sys.argv[1] if len(sys.argv)>1 else '30'
CAFES=['Studio','Downtown','1899','NMWA']; LOC={'LGVKCKX9B9DZT':'Studio','LXM7V1QWDHKZJ':'Downtown','L4ZBMGCWJ5C7R':'1899','LV2D18H0DD9ES':'NMWA'}
ROWS={'Studio':(100,101),'Downtown':(102,103),'1899':(101,102),'NMWA':(100,101)}; TIPR={'Studio':.123,'Downtown':.128,'1899':.112}
wb=openpyxl.load_workbook(os.path.expanduser(f'~/rc/Slipstream Consolidated Model 2026 v{V}.xlsx'),data_only=True)
def row(c,r,y): ws=wb[f'Income Statement - {c}']; s=19 if y==2026 else 32; return [float(ws.cell(r,s+i).value or 0) for i in range(12)]
# Square tips and walk-in sales by cafe-month
tips=collections.defaultdict(float); LN={'Slipstream Studio':'Studio','Slipstream Downtown':'Downtown','Slipstream 1899 Penn':'1899','Slipstream NMWA':'NMWA'}
for f in sorted(glob.glob(ROOT+'/_pipeline/shared/transactions/2026-*.csv')):     # card tips from Square transactions (daily_metrics has no 1899)
    for r in csv.DictReader(open(f)):
        c=LN.get(r.get('Location',''))
        if c: tips[(c,int(r['Date'][5:7]))]+=float((r.get('Tip') or '0').replace('$','').replace(',','') or 0)
# Square timecard gross wages by bucket (same rules as the weekly report)
tc={}
for p in sorted(glob.glob(ROOT+'/Payroll/_pipeline/cache/periods/*/timecards_all.json'))+sorted(glob.glob(ROOT+'/_pipeline/planning/data/timecards_*.json')):
    if '_c/' in p: continue
    for t in json.load(open(p))['timecards']: tc[t['id']]=t
sq=collections.defaultdict(float)
for t in tc.values():
    if not t.get('end_at') or t.get('location_id') not in LOC: continue
    s=dt.datetime.fromisoformat(t['start_at']); e=dt.datetime.fromisoformat(t['end_at']); h=(e-s).total_seconds()/3600
    for b in t.get('breaks') or []:
        if not b.get('is_paid') and b.get('end_at'): h-=(dt.datetime.fromisoformat(b['end_at'])-dt.datetime.fromisoformat(b['start_at'])).total_seconds()/3600
    if h>16 or s.year!=2026: continue
    w=t.get('wage') or {}; job=(w.get('title') or '').strip().lower(); rate=(w.get('hourly_rate') or {}).get('amount',0)/100
    if job.startswith('commissary') or job=='cook': continue
    b='lead' if job in ('manager','admin') else 'train' if job=='training' else 'core'
    sq[(LOC[t['location_id']],s.month,b)]+=h*rate
out={}
for c in CAFES:
    a,tr=ROWS[c]; o={}
    for y in (2026,2027):
        S=row(c,35,y); CAT=row(c,30,y); F=row(c,48,y); L=row(c,a,y); T=row(c,tr,y); TAX=row(c,51,y); HL=row(c,52,y); LM=row(c,50,y); TOT=row(c,53,y)
        W6=[x-y for x,y in zip(row(c,35,2026),row(c,30,2026))]
        MS=(9,10,11) if c=='NMWA' else range(1,12)                       # NMWA: open-period rate only
        nr=sum(tips[(c,m)] for m in MS)/sum(W6[m-1] for m in MS)          # 2026 card tips / walk-in sales
        M=[]
        for i in range(12):
            m=i+1; actual=(y==2026 and m<=11)
            if actual: tp=tips[(c,m)]; src='books + Square tips'
            else: tp=nr*(S[i]-CAT[i]); src='model, tips at the 2026 rate on walk-in sales'
            core,lead,train=F[i]+tp,L[i],T[i]
            books=F[i]+tp+L[i]+T[i]                                        # books basis: 60105 + card tips + 60130 + 60145
            if actual:                                                     # the team's basis (weekly report): Square timecard wages, hours x rate
                core,lead,train=sq[(c,m,'core')],sq[(c,m,'lead')],sq[(c,m,'train')]; src='Square timecards (weekly report basis)'
            M.append(dict(books_gross=books if actual else None,tiprate=nr,month=m,sales=S[i],walkin=S[i]-CAT[i],tips=tp,core=core,lead=lead,train=train,gross=core+lead+train,tax=TAX[i],health=HL[i],lm60125=LM[i],
                          total_labor_model=TOT[i],sq_core=sq[(c,m,'core')] if actual else None,sq_lead=sq[(c,m,'lead')] if actual else None,sq_train=sq[(c,m,'train')] if actual else None,src=src))
        o[y]=M
    out[c]=o
json.dump(out,open(ROOT+'/2027 Planning/labor_gross_2026_2027.json','w'),indent=1)
k=lambda x:f"{x/1000:6.1f}"
for c in CAFES:
    print('=====',c)
    for y in (2026,2027):
        M=out[c][y]; print(y,'sales   ',' '.join(k(x['sales']) for x in M),'|',k(sum(x['sales'] for x in M)))
        for f in ('tips','core','lead','train','gross','tax','health','total_labor_model'): print(y,f"{f[:8]:8}",' '.join(k(x[f]) for x in M),'|',k(sum(x[f] for x in M)))
        if y==2026:
            for f in ('sq_core','sq_lead','sq_train'): print(y,f"{f:8}",' '.join(k(x[f] or 0) for x in M))
    a6=out[c][2026]; a7=out[c][2027]; S6=sum(x['sales'] for x in a6); S7=sum(x['sales'] for x in a7); W6=sum(x['walkin'] for x in a6); W7=sum(x['walkin'] for x in a7)
    for lab,f in (('core','core'),('lead','lead'),('train','train'),('gross','gross'),('model total','total_labor_model')):
        print(f"  {lab:12} 2026 {100*sum(x[f] for x in a6)/S6:5.1f}%  2027 {100*sum(x[f] for x in a7)/S7:5.1f}%   | on walk-in: 2026 {100*sum(x[f] for x in a6)/W6:5.1f}% 2027 {100*sum(x[f] for x in a7)/W7:5.1f}%")
    print('  tips % total sales 2026 Jan-Nov', round(100*sum(x['tips'] for x in a6[:11])/sum(x['sales'] for x in a6[:11]),1),' of walk-in', round(100*sum(x['tips'] for x in a6[:11])/sum(x['walkin'] for x in a6[:11]),1))
