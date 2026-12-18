#!/usr/bin/env python3
"""2027 working package (Ryan, 12/8/2026): prices the package from real data and writes the monthly inputs for model v22.
Run from the repo root: python3 _pipeline/planning/people_package_2027.py
Reuses the data layer of people_cost_2027.py (timecards, backfill shares, floor rates). Output: 2027 Planning/package_2027_numbers.json
Cases for July to December: a = Hold (6.5 leadership shifts a week, Colin and Eli stay ALL3); b = Release (9 a week, Colin and Eli LM1 in July)."""
import os,json,calendar,collections,sys,io,contextlib
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..'))
src=open(os.path.join(ROOT,'_pipeline/planning/people_cost_2027.py')).read().split('# ---------------- page ----------------')[0]
src=src.replace("json.dump(nums,open(ROOT+'/2027 Planning/people_cost_2027_numbers.json','w'),indent=1,default=float)","")
g={'__file__':os.path.join(ROOT,'_pipeline/planning/people_cost_2027.py')}; exec(src,g)
T,I,P,NAME,HOME,RATE,CUR,SHARE,FLOOR,TAX,ADM,NONFLOOR,daycost,R,dt=[g[k] for k in ('T','I','P','NAME','HOME','RATE','CUR','SHARE','FLOOR','TAX','ADM','NONFLOOR','daycost','R','dt')]
# ---------------- package inputs (blue) ----------------
CHART={'ALL1':3,'ALL2':4.5,'ALL3':6,'LM':8,'SL1':1}
D_H1={'Colin':2,'Claire':1,'Gee':2,'Eli':1,'Opal':.25,'Josias':.25}            # 6.5 a week
D_REL={'Colin':2,'Claire':1.5,'Gee':2.5,'Eli':1.5,'Opal':.25,'Josias':.25}      # FINAL PLAN (Ryan 12/11): 8 a week from July
MO,INES=77000,57000; RAISE=0.05; MGMT_TAX=0.087
MO_FRAC=(dt.date(2027,12,31)-dt.date(2027,1,15)).days/365+1/365; INES_FRAC=7/12   # mid-January; June 1
PREMIUM_MO=1134.86; ADDED_PREMIUM_MO=1134.86;   # Ryan 12/18: Claire and Josias signed up, same cost as Michelle and Mo today (the current bill)
EMP_DEDUCT_YR=418.97*26; SHARE_NOW=0.25; SHARE_NEW=0.35   # DC Health Link bill, ADP deductions
def level(k,m,case):
    if k=='Gee': return 'LM'
    if k=='Colin': return 'LM' if m>=3 else 'ALL3'      # FINAL PLAN: Colin LM1 March, Eli LM1 July
    if k=='Eli': return 'LM' if m>=7 else 'ALL3'
    if k=='Claire': return 'ALL1' if m<3 else 'ALL3'
    if k=='Opal': return 'ALL1'
    if k=='Josias': return 'SL1' if m<3 else 'ALL1' if m<6 else 'ALL2'
def days(k,m,case): return D_REL[k] if m>=7 else D_H1[k]   # both cases now carry the final plan
wk=lambda m: calendar.monthrange(2027,m)[1]/7
# floor-hour location mix and Colin's roasting share of leadership time (last 13 weeks)
W0,W1=dt.date(2026,8,30),dt.date(2026,11,28); CAFES=('Studio','Downtown','1899','NMWA')
mix={}; 
for k in P:
    fl=collections.defaultdict(float)
    for t in T:
        if t['who']==NAME[k] and t['job'] not in ADM and t['loc'] in CAFES and W0<=t['date']<=W1: fl[t['loc']]+=t['hours']
    s=sum(fl.values()); mix[k]={c:fl[c]/s for c in CAFES}
colin=[t for t in T if t['who']==NAME['Colin'] and t['job'] in ADM and W0<=t['date']<=W1]
ROAST=sum(t['hours'] for t in colin if t['loc']=='Roasting')/sum(t['hours'] for t in colin)
out={}
for case in 'ab':
    lead={c:[0.0]*12 for c in CAFES}; rais={c:[0.0]*12 for c in CAFES}; hrs=0; added=0; lm=0; lv=0; per={}
    for k in P:
        pl=pr=ph=0
        for m in range(1,13):
            l=level(k,m,case); bump=CHART[l]-CUR[k]; rate=RATE[k]+bump
            lh=days(k,m,case)*I[k]['shift']*wk(m); paid=I[k]['rec_all']*wk(m); fh=max(paid-lh,0)
            share=(1-ROAST) if k=='Colin' else 1.0                       # Colin's Wonka hours book to SRP, already in its labor line
            lead[HOME[k]][m-1]+=lh*rate*share
            for c in CAFES: rais[c][m-1]+=bump*fh*mix[k][c]
            pl+=lh*rate; pr+=bump*paid; ph+=lh
            base=(CHART['ALL3'] if l=='LM' and k!='Gee' else CHART[l])    # LM increment shown separately for Colin and Eli; Gee's whole move is LM
            if l=='LM': lm+=(CHART['LM']-(CHART['ALL3']))*paid; lv+=(CHART['ALL3']-CUR[k])*paid
            else: lv+=bump*paid
        hrs+=ph; added+=daycost(k,ph); per[k]=dict(lead_hours=ph,lead_pay=pl,raise_all_hours=pr*(1+TAX),added_cost=daycost(k,ph))
    c26=sum(R[k]['c26'] for k in P)
    out[case]=dict(lead=lead,raises=rais,lead_hours=hrs,days_added_2027=added,days_added_2026=c26,days_new=added-c26,levels=lv*(1+TAX),lm=lm*(1+TAX),people=per)
# Hospitality 2 (primary certification, +$0.50 an hour): 50% of floor hours, all year
H2_BUMP,H2_SHARE=0.50,0.50
flr={c:sum(t['hours'] for t in T if t['loc']==c and t['job'] not in ADM and W0<=t['date']<=W1)/13 for c in CAFES}   # weekly floor hours, last 13 weeks
hosp={c:[flr[c]*wk(m)*H2_BUMP*H2_SHARE for m in range(1,13)] for c in CAFES}   # Ryan 12/11: +$0.50 on all floor shifts, 50% of the team, full year
for case in 'ab':
    for c in CAFES: out[case]['raises'][c]=[a+b for a,b in zip(out[case]['raises'][c],hosp[c])]
    out[case]['hospitality2']=sum(sum(v) for v in hosp.values())*(1+TAX)
mo=MO*RAISE*MO_FRAC; ines=INES*RAISE*INES_FRAC
prem_yr=PREMIUM_MO*12; claire=ADDED_PREMIUM_MO*12;   # Claire and Josias together
er_now=prem_yr-EMP_DEDUCT_YR; er_new=SHARE_NEW*(prem_yr+claire)
health=dict(premium_now=prem_yr,employee_deductions=EMP_DEDUCT_YR,employer_now=er_now,claire_premium=claire,employer_new=er_new,added=er_new-er_now,
            rate_change=(SHARE_NEW-SHARE_NOW)*prem_yr,claire_cost=SHARE_NEW*claire)
res=dict(cases=out,mo=dict(raise_=mo,loaded=mo*(1+MGMT_TAX),monthly=[MO*RAISE/12*(0.5 if m==1 else 1) for m in range(1,13)]),
         ines=dict(raise_=ines,loaded=ines*(1+MGMT_TAX),monthly=[INES*RAISE/12*(1 if m>=6 else 0) for m in range(1,13)]),health=health,
         health_monthly=[er_new/12]*12,floor_hours_week=flr,hospitality2_by_cafe={c:sum(v)*(1+TAX) for c,v in hosp.items()},tax=TAX,roast_share=ROAST,mix=mix,chart=CHART)
json.dump(res,open(ROOT+'/2027 Planning/package_2027_numbers.json','w'),indent=1,default=float)
k=lambda x: f"{x:,.0f}"
for case in 'ab':
    o=out[case]; tot=o['days_new']+o['levels']+o['lm']+(mo+ines)*(1+MGMT_TAX)+health['added']+o['hospitality2']
    print(case,'lead hours',k(o['lead_hours']),'| days: 2027',k(o['days_added_2027']),'2026',k(o['days_added_2026']),'new',k(o['days_new']),'| levels',k(o['levels']),'LM',k(o['lm']),'| Mo',k(mo*(1+MGMT_TAX)),'Ines',k(ines*(1+MGMT_TAX)),'| health',k(health['added']),'| Hosp2',k(o['hospitality2']),'| TOTAL',k(tot))
    print('   model lines: leadership pay',{c:k(sum(v)) for c,v in o['lead'].items()},'sum',k(sum(sum(v) for v in o['lead'].values())),'| raises on floor hours',{c:k(sum(v)) for c,v in o['raises'].items()},k(sum(sum(v) for v in o['raises'].values())))
print('health',{a:round(b) for a,b in health.items()}); print('roast share',round(ROAST,3),'mo frac',round(MO_FRAC,3))
