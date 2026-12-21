#!/usr/bin/env python3
"""2027 core labor built from hours (Ryan 12/21/2026): real hours x real rates, not a % of sales.
usage: core_labor_hours_2027.py <recalculated projections workbook.xlsx>
Hours, per 2027 day (Studio, Downtown, 1899):
  base  = core hours actually worked on that day's 2026 base date in the projections workbook (Square timecards; one-off closures already
          replaced by normal days there). Base dates after Dec 12 2026 (no timecards yet) use the Dec 1-12 same-weekday average.
          A 2027 day projected closed has 0 hours.
  step  = where the 2027 week lands in a higher schedule-template tier than its 2026 base week, the difference in template hours for that weekday
          (Schedule Templates Sep 2026 v1.4; tier bands raised by the menu price effect so tiers still mean guest counts). Never negative.
NMWA: open days in 2027 x the Sep-Nov 2026 average core hours per open day (staffing rule: one person a day, two on community days).
Cost: hours x the cafe's current average core rate (Oct 1 to Dec 12 2026) + the pay plan raises on floor hours (package_2027_numbers.json).
Also prints the pure template hours (what the optimised templates alone would schedule) for comparison.
Writes 2027 Planning/core_labor_hours_2027.json and _pipeline/planning/data/core_hours_2027_daily.csv."""
import sys,os,json,glob,csv,collections,datetime as dt,warnings,openpyxl
warnings.simplefilter('ignore')
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); PROJ=sys.argv[1]
LOC={'LGVKCKX9B9DZT':'Studio','LXM7V1QWDHKZJ':'Downtown','L4ZBMGCWJ5C7R':'1899','LV2D18H0DD9ES':'NMWA'}; CAFES=['Studio','Downtown','1899','NMWA']
TN={'Studio':'Studio','Downtown':'Downtown','1899':'1899 Penn'}; BANDS={'Studio':(10500,12500),'Downtown':(7500,9000),'1899':(3300,4200)}; PRICE={'Studio':.0322,'Downtown':.0303,'1899':.032}
DOW=['Mon','Tue','Wed','Thu','Fri','Sat','Sun']
# --- 2026 actual core hours and wages by cafe and day
tc={}
for p in sorted(glob.glob(ROOT+'/Payroll/_pipeline/cache/periods/*/timecards_all.json'))+sorted(glob.glob(ROOT+'/_pipeline/planning/data/timecards_*.json')):
    if '_c/' in p: continue
    for t in json.load(open(p))['timecards']: tc[t['id']]=t
H=collections.defaultdict(float); WG=collections.defaultdict(float)
for t in tc.values():
    if not t.get('end_at') or t.get('location_id') not in LOC: continue
    s=dt.datetime.fromisoformat(t['start_at']); e=dt.datetime.fromisoformat(t['end_at']); h=(e-s).total_seconds()/3600
    for b in t.get('breaks') or []:
        if not b.get('is_paid') and b.get('end_at'): h-=(dt.datetime.fromisoformat(b['end_at'])-dt.datetime.fromisoformat(b['start_at'])).total_seconds()/3600
    if h>16 or s.year!=2026: continue
    w=t.get('wage') or {}; job=(w.get('title') or '').strip().lower(); rate=(w.get('hourly_rate') or {}).get('amount',0)/100
    if job.startswith('commissary') or job in ('cook','manager','admin','training'): continue
    k=(LOC[t['location_id']],s.date()); H[k]+=h; WG[k]+=h*rate
LAST=dt.date(2026,12,12)
RATE={c:sum(v for (cc,d),v in WG.items() if cc==c and d>=dt.date(2026,10,1))/sum(v for (cc,d),v in H.items() if cc==c and d>=dt.date(2026,10,1)) for c in CAFES}
# --- templates
tw=openpyxl.load_workbook(glob.glob(ROOT+'/Slipstream Schedule Templates - Sep 2026 v1.4.xlsx')[0],data_only=True)['Summary']; TH={}
for r in tw.iter_rows(min_row=4,values_only=True):
    if r[0] and r[2] in DOW: TH[(r[0],str(r[1]).lower(),r[2])]=float(r[4])
tier=lambda c,wk,f=1.0: 'slow' if wk<BANDS[c][0]*f else ('mid' if wk<BANDS[c][1]*f else 'busy')
pw=openpyxl.load_workbook(PROJ,data_only=True); PK=json.load(open(ROOT+'/2027 Planning/package_2027_numbers.json'))['cases']['a']['raises']
out={}; daily=[]
for c in ('Studio','Downtown','1899'):
    w6=pw[f'{c} 2026']; S6={}
    for r in range(6,371):
        d=w6.cell(r,6).value
        if isinstance(d,dt.datetime): a=w6.cell(r,10).value; p=w6.cell(r,7).value; S6[d.date()]=float(a) if isinstance(a,(int,float)) else (float(p) if isinstance(p,(int,float)) else 0.0)
    wk6=collections.defaultdict(float)
    for d,v in S6.items(): wk6[d-dt.timedelta(d.weekday())]+=v
    w7=pw[f'{c} 2027']; days=[]
    for r in range(6,371):
        d=w7.cell(r,6).value
        if not isinstance(d,dt.datetime): continue
        b=w7.cell(r,3).value; g=w7.cell(r,7).value; days.append((d.date(),b.date() if isinstance(b,dt.datetime) else None,float(g) if isinstance(g,(int,float)) else 0.0))
    wk7=collections.defaultdict(float)
    for d,b,g in days: wk7[d-dt.timedelta(d.weekday())]+=g
    dec=collections.defaultdict(list)
    for (cc,d),h in H.items():
        if cc==c and dt.date(2026,12,1)<=d<=LAST: dec[d.weekday()].append(h)
    M=[dict(month=m,hours_base=0.0,hours_step=0.0,hours_template=0.0,walkin=0.0,open_days=0) for m in range(1,13)]
    for d,b,g in days:
        x=M[d.month-1]; x['walkin']+=g
        if g<=0: continue
        x['open_days']+=1; dn=DOW[d.weekday()]; t7=tier(c,wk7[d-dt.timedelta(d.weekday())],1+PRICE[c]); tpl=TH.get((TN[c],t7,dn),0.0)
        if b is None: hb=tpl
        elif b>LAST: hb=sum(dec[b.weekday()])/len(dec[b.weekday()]) if dec[b.weekday()] else tpl
        else: hb=H.get((c,b),0.0) or tpl
        t6=tier(c,wk6[b-dt.timedelta(b.weekday())]) if b else t7; st=max(0.0,tpl-TH.get((TN[c],t6,DOW[b.weekday()] if b else dn),tpl)) if t6!=t7 else 0.0
        x['hours_base']+=hb; x['hours_step']+=st; x['hours_template']+=tpl; daily.append((c,d.isoformat(),dn,round(g,2),t7,round(hb,2),round(st,2),round(tpl,2)))
    for i,x in enumerate(M):
        x['hours']=x['hours_base']+x['hours_step']; x['raises']=float(PK[c][i]); x['wages']=x['hours']*RATE[c]+x['raises']; x['wages_template']=x['hours_template']*RATE[c]+x['raises']
        x['hours_2026']=sum(h for (cc,d),h in H.items() if cc==c and d.month==i+1)
    out[c]=dict(rate=RATE[c],months=M)
# --- NMWA
wn=pw['NMWA 2027']; od=collections.Counter()
for r in range(6,371):
    d=wn.cell(r,6).value; g=wn.cell(r,7).value
    if isinstance(d,dt.datetime) and isinstance(g,(int,float)) and g>0: od[d.month]+=1
nd=[d for (cc,d) in H if cc=='NMWA' and dt.date(2026,9,1)<=d<=dt.date(2026,11,30)]; hpd=sum(H[('NMWA',d)] for d in nd)/len(nd)
M=[]
for m in range(1,13):
    h=od[m]*hpd; M.append(dict(month=m,hours_base=h,hours_step=0.0,hours=h,hours_template=od[m]*6.75,open_days=od[m],raises=float(PK['NMWA'][m-1]),wages=h*RATE['NMWA']+float(PK['NMWA'][m-1]),
                              hours_2026=sum(x for (cc,d),x in H.items() if cc=='NMWA' and d.month==m)))
out['NMWA']=dict(rate=RATE['NMWA'],months=M,hours_per_open_day=hpd)
json.dump(out,open(ROOT+'/2027 Planning/core_labor_hours_2027.json','w'),indent=1)
with open(ROOT+'/_pipeline/planning/data/core_hours_2027_daily.csv','w',newline='') as f:
    wr=csv.writer(f); wr.writerow(['cafe','date','day','walkin_proj','tier','hours_2026_base','hours_tier_step','hours_template']); wr.writerows(daily)
for c in CAFES:
    M=out[c]['months']; t=lambda k: sum(x.get(k,0) for x in M)
    print(f"{c:9} rate {out[c]['rate']:.2f} | 2026 hrs Jan-Dec12 {t('hours_2026'):,.0f} | 2027 base {t('hours_base'):,.0f} + step {t('hours_step'):,.0f} = {t('hours'):,.0f} | template {t('hours_template'):,.0f} | wages {t('wages'):,.0f} (raises {t('raises'):,.0f})"+(f" | walk-in {t('walkin'):,.0f} -> {100*t('wages')/t('walkin'):.1f}% ; template-only {100*t('wages_template')/t('walkin'):.1f}%" if c!='NMWA' else f" | h/open day {out[c]['hours_per_open_day']:.2f} days {t('open_days')}"))
    print('          hrs',[round(x['hours']) for x in M], '%' ,[round(100*x['wages']/x['walkin'],1) for x in M] if c!='NMWA' else '')
