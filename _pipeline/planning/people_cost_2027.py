#!/usr/bin/env python3
"""2027 people cost one-pager (leadership days, pay chart, LM promotions, Mo and Ines) from real data.
Usage: python3 _pipeline/planning/people_cost_2027.py            (run from the repo root)
Inputs: Square timecards Jan 1 to Nov 30 2026 (Payroll/_pipeline/cache/periods/*/timecards_all.json for Apr 5 to Nov 14,
        _pipeline/planning/data/timecards_*.json for the rest), _pipeline/shared/daily_metrics.csv (walk-in sales),
        plan inputs in the PLAN block below (Ryan, 12/4/2026, Asana 1219380371529632).
Output: 2027 Planning/2027 People Cost - One Page v<VER>.pdf and people_cost_2027_numbers.json
Method notes are printed on the page. Edit the PLAN block and rerun when Ryan changes an input."""
import json,glob,csv,collections,statistics as st,datetime as dt,os,sys
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..')); VER='1.1'
LOC={'LGVKCKX9B9DZT':'Studio','LXM7V1QWDHKZJ':'Downtown','L4ZBMGCWJ5C7R':'1899','LV2D18H0DD9ES':'NMWA','LZCA3EY4GB7BM':'Commissary','LFXQF0X8CKYF5':'Roasting'}
# ---------------- PLAN inputs (blue) ----------------
TAX=0.0946                      # employer payroll tax, ADP FOH 2026: $50,435 on $533,412 gross (25 pay dates)
MGMT_TAX=0.087                  # same, management department
SALARIES=134000                 # Mo + Ines, ADP management gross $5,153.85 x 26
RAISE=0.05
NAME={'Colin':'Colin Anders','Claire':'Claire Nichols','Gee':'Gricelda Hernandez','Eli':'Eli Schug','Opal':'Opal Payne','Josias':'Josias Michalko','Kesi':'Kesi Harford','Melvin':'Melvin Gutierrez','Michelle':'Michelle Pankow'}
HOME={'Colin':'Studio','Claire':'Studio','Gee':'Downtown','Eli':'1899','Opal':'1899','Josias':'Downtown'}
RATE={'Gee':25.25,'Colin':24.75,'Eli':24.25,'Claire':22.75,'Opal':21.75,'Josias':20.75}
LEVEL={'Colin':'ALL2 pay','Claire':'ALL1','Gee':'ALL3','Eli':'ALL2','Opal':'SL3','Josias':'SL1'}
CUR={'Colin':4,'Claire':3,'Gee':5,'Eli':4,'Opal':2,'Josias':1}            # leadership bump in pay today (Asana multipliers)
NEAR={'Colin':2,'Claire':1,'Gee':2,'Eli':1,'Opal':.25,'Josias':.25}       # off-floor days/week, Jan to Jun
MID={'Colin':2.5,'Claire':1.5,'Gee':3,'Eli':2,'Opal':1,'Josias':1}        # Jul to Dec
CH={'cur':{'ALL1':3,'ALL2':4,'ALL3':5},'A':{'ALL1':3,'ALL2':4.5,'ALL3':6},'B':{'ALL1':3,'ALL2':5,'ALL3':7}}
LMB={'cur':6,'A':8,'B':9.5}   # LM1 bump by chart (Ryan 12/4: +6 today, +8 with +3/+4.50/+6, +9 to +10 with +3/+5/+7)
LM=LMB['A']
S27={'Studio':581979,'Downtown':438930,'1899':239480,'NMWA':57990}       # projections v1.14, walk-in
TARGET={'Studio':36,'Downtown':36,'1899':50}
def level(k,m,lm=True):
    lm=(k in lm) if isinstance(lm,(set,tuple,list)) else lm
    if k=='Colin': return 'LM' if (lm and m>=6) else 'ALL3'
    if k=='Claire': return 'ALL1' if m<3 else 'ALL3'
    if k=='Gee': return 'LM' if lm else 'ALL3'
    if k=='Eli': return 'LM' if (lm and m>=7) else 'ALL3'      # ALL3 from January (Ryan 12/4, likely)
    if k=='Opal': return 'ALL1'
    if k=='Josias': return 'SL1' if m<3 else 'ALL1' if m<6 else 'ALL2'
# ---------------- load ----------------
def cards():
    tc={}
    for p in sorted(glob.glob(ROOT+'/Payroll/_pipeline/cache/periods/*/timecards_all.json'))+sorted(glob.glob(ROOT+'/_pipeline/planning/data/timecards_*.json')):
        if '_c/' in p: continue
        for t in json.load(open(p))['timecards']: tc[t['id']]=t
    team={m['id']:(m.get('given_name','')+' '+m.get('family_name','')).strip() for m in json.load(open(ROOT+'/_pipeline/planning/data/square_team_2026-12-04.json'))}
    out=[]
    for t in tc.values():
        if not t.get('end_at'): continue
        s=dt.datetime.fromisoformat(t['start_at']); e=dt.datetime.fromisoformat(t['end_at']); h=(e-s).total_seconds()/3600
        for b in t.get('breaks') or []:
            if not b.get('is_paid') and b.get('end_at'): h-=(dt.datetime.fromisoformat(b['end_at'])-dt.datetime.fromisoformat(b['start_at'])).total_seconds()/3600
        if h>16 or not (dt.date(2026,1,1)<=s.date()<=dt.date(2026,11,30)): continue   # 2 auto-closed 24h punches dropped
        w=t.get('wage') or {}
        out.append(dict(who=team.get(t['team_member_id'],t['team_member_id']),loc=LOC.get(t['location_id'],'?'),date=s.date(),start=s,hours=h,job=(w.get('title') or '').strip(),rate=(w.get('hourly_rate') or {}).get('amount',0)/100))
    byp=collections.defaultdict(list)
    for t in out: byp[t['who']].append(t)
    for ts in byp.values():                      # shifts clocked at $0: value at the person's nearest real rate
        for t in ts:
            if t['rate']==0:
                near=[u['rate'] for u in sorted(ts,key=lambda u:abs((u['start']-t['start']).total_seconds())) if u['rate']>0 and u['job']!='Event']
                t['rate']=near[0] if near else 0
    return out
T=cards()
ADM={'Manager','admin'}; NONFLOOR=ADM|{'Training','Commissary','Commissary Driver','Event','Cook'}
sales=collections.defaultdict(float); dsales={}
for r in csv.DictReader(open(ROOT+'/_pipeline/shared/daily_metrics.csv')):
    c={'1899 Penn':'1899'}.get(r['cafe'],r['cafe'])
    if r['date']<='2026-11-30': sales[c]+=float(r['walkin_net_sales'] or 0); dsales[(c,r['date'])]=float(r['walkin_net_sales'] or 0)
# ---------------- backfill test: floor hours on days with an off-floor shift vs the same weekday within 4 weeks ----------------
SHARE={}; FLOOR={}; BF={}
for cafe in ('Studio','Downtown','1899'):
    days=collections.defaultdict(lambda:[0.0,0.0])
    for t in T:
        if t['loc']!=cafe or t['date']<dt.date(2026,4,1): continue
        if t['job'] in ADM: days[t['date']][1]+=t['hours']
        elif t['job'] not in NONFLOOR: days[t['date']][0]+=t['hours']
    rows=[(d,v) for d,v in days.items() if dsales.get((cafe,str(d)),0)>150 and v[0]>0]
    diffs=[]
    for d,v in rows:
        if v[1]>0:
            peers=[w[0] for dd,w in rows if w[1]==0 and dd.weekday()==d.weekday() and abs((dd-d).days)<=28]
            if peers: diffs.append((v[0]-st.mean(peers),v[1]))
    drop=-st.mean(x[0] for x in diffs); mh=st.mean(x[1] for x in diffs)
    BF[cafe]=dict(n=len(diffs),drop=drop,mgr=mh,share=1-drop/mh)
    x=[t for t in T if t['loc']==cafe and t['job'] not in NONFLOOR and t['date']>=dt.date(2026,9,1)]
    FLOOR[cafe]=sum(t['hours']*t['rate'] for t in x)/sum(t['hours'] for t in x)
# share of off-floor hours replaced on the floor, used for costing = average of two tests:
#   matched days (above): Studio 0.99, Downtown 0.76, 1899 0.59; regression with sales, weekday and month controls: 0.90, 0.88, 0.68
REG={'Studio':0.90,'Downtown':0.88,'1899':0.68}
SHARE={c:round((BF[c]['share']+REG[c])/2,2) for c in REG}
# ---------------- people ----------------
W0,W1=dt.date(2026,8,30),dt.date(2026,11,28)
I={}
for k,n in NAME.items():
    ts=[t for t in T if t['who']==n]; m=[t for t in ts if t['job'] in ADM]; tot=sum(t['hours'] for t in ts)
    I[k]=dict(off_h=sum(t['hours'] for t in m),off_w=sum(t['hours']*t['rate'] for t in m),rec_off=sum(t['hours'] for t in m if W0<=t['date']<=W1)/13,
      rec_all=sum(t['hours'] for t in ts if W0<=t['date']<=W1)/13,shift=st.mean(t['hours'] for t in m) if len(m)>=5 else None,
      locshare={l:sum(t['hours'] for t in ts if t['loc']==l)/tot for l in LOC.values()})
allm=[t['hours'] for t in T if t['job'] in ADM]; AVG_SHIFT=st.mean(allm)
P=['Colin','Claire','Gee','Eli','Opal','Josias']
for k in P: I[k]['shift']=I[k]['shift'] or AVG_SHIFT
def daycost(k,h): c=HOME[k]; return h*SHARE[c]*FLOOR[c]*(1+TAX)
R={}
for k in P:
    h26=I[k]['off_h']+I[k]['rec_off']*31/7; h27=26*I[k]['shift']*(NEAR[k]+MID[k])
    R[k]=dict(h26=h26,h27=h27,c26=daycost(k,h26),c27=daycost(k,h27))
def raise_cost(k,chart,L=None,lm=True):
    L=LMB[chart] if L is None else L
    tot=0
    for m in range(1,13):
        l=level(k,m,lm); b=L if l=='LM' else 1 if l=='SL1' else CH[chart][l]
        tot+=(b-CUR[k])*I[k]['rec_all']*52/12
    return tot*(1+TAX)
S=lambda f: sum(R[k][f] for k in P)
days_new=S('c27')-S('c26')
lines={}
for ch in CH:
    base=sum(raise_cost(k,ch,lm=False) for k in P); full=sum(raise_cost(k,ch) for k in P)
    lines[ch]=dict(days=days_new,levels=base,lm=full-base,moines=SALARIES*RAISE*(1+MGMT_TAX))
    lines[ch]['total']=sum(lines[ch].values())
alloc=collections.defaultdict(float)
for k in P:
    alloc[HOME[k]]+=R[k]['c27']-R[k]['c26']
    for l,s in I[k]['locshare'].items(): alloc[l]+=raise_cost(k,'A')*s
WG={}
for c in S27:
    b=collections.defaultdict(float)
    for t in T:
        if t['loc']==c: b['admin' if t['job'] in ADM else 'training' if t['job']=='Training' else 'other' if t['job'] in NONFLOOR else 'core']+=t['hours']*t['rate']
    WG[c]=b
TOT27=sum(S27.values())
h1=sum(daycost(k,26*I[k]['shift']*NEAR[k]) for k in P); h2=sum(daycost(k,26*I[k]['shift']*MID[k]) for k in P)
lm_h2=sum(raise_cost(k,'A')-raise_cost(k,'A',lm=False) for k in ('Colin','Eli'))
per_lm=sum(raise_cost(k,'A',LM+1) for k in P)-sum(raise_cost(k,'A',LM) for k in P)
nums=dict(lines=lines,people={k:dict(R[k],**{a:b for a,b in I[k].items() if a!='locshare'}) for k in P},alloc=dict(alloc),backfill=BF,floor_rate=FLOOR,h1=h1,h2=h2,lm_h2=lm_h2,per_lm=per_lm,
  wages_pct={c:{a:100*b/sales[c] for a,b in WG[c].items()} for c in S27},sales_2026_jan_nov=dict(sales))
json.dump(nums,open(ROOT+'/2027 Planning/people_cost_2027_numbers.json','w'),indent=1,default=float)
# ---------------- page ----------------
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate,Paragraph,Table,TableStyle,Spacer
INK=colors.HexColor('#1f2a37'); MUTED=colors.HexColor('#5b6672'); LINE=colors.HexColor('#c9d1d9'); BAND=colors.HexColor('#eef2f6'); ACC=colors.HexColor('#0f5c6e')
ps=lambda n,**k: ParagraphStyle(n,fontName=k.pop('font','Helvetica'),fontSize=k.pop('size',7.6),leading=k.pop('lead',9.4),textColor=k.pop('color',INK),**k)
B=ps('b'); SM=ps('sm',size=6.9,lead=8.4,color=MUTED); H=ps('h',font='Helvetica-Bold',size=9.2,lead=11,color=ACC,spaceBefore=4,spaceAfter=1.5)
TT=ps('tt',font='Helvetica-Bold',size=15,lead=17); BIG=ps('big',font='Helvetica-Bold',size=10.2,lead=12.6)
C=ps('c',size=7.4,lead=8.8); CB=ps('cb',font='Helvetica-Bold',size=7.4,lead=8.8); CR=ps('cr',size=7.4,lead=8.8,alignment=2); CRB=ps('crb',font='Helvetica-Bold',size=7.4,lead=8.8,alignment=2)
HD=ps('hd',font='Helvetica-Bold',size=6.9,lead=8,color=MUTED); HDR=ps('hdr',font='Helvetica-Bold',size=6.9,lead=8,color=MUTED,alignment=2)
d=lambda x: f'${x:,.0f}'; kk=lambda x: f'${x/1000:,.1f}k'
def tbl(rows,widths,bold_last=True,band=()):
    t=Table(rows,colWidths=widths)
    s=[('VALIGN',(0,0),(-1,-1),'MIDDLE'),('LINEBELOW',(0,0),(-1,0),0.6,INK),('LINEBELOW',(0,1),(-1,-2),0.25,LINE),('TOPPADDING',(0,0),(-1,-1),1.6),('BOTTOMPADDING',(0,0),(-1,-1),1.6),('LEFTPADDING',(0,0),(-1,-1),3),('RIGHTPADDING',(0,0),(-1,-1),3)]
    if bold_last: s+=[('LINEABOVE',(0,-1),(-1,-1),0.6,INK),('BACKGROUND',(0,-1),(-1,-1),BAND)]
    for c in band: s.append(('BACKGROUND',(c,1),(c,-1),BAND))
    t.setStyle(TableStyle(s)); return t
A=lines['A']; el=[]
el.append(Table([[Paragraph('2027 People Cost: the real numbers',TT),Paragraph('For the budget session with Mo, Tue 12/8/2026<br/>Prepared Fri 12/4/2026, v'+VER+'. Replaces the 12/4 estimates.',ps('r',size=7.2,lead=8.8,color=MUTED,alignment=2))]],colWidths=[4.5*inch,3.1*inch],style=[('VALIGN',(0,0),(-1,-1),'BOTTOM'),('LEFTPADDING',(0,0),(-1,-1),0),('RIGHTPADDING',(0,0),(-1,-1),0),('LINEBELOW',(0,0),(-1,0),1,ACC)]))
el.append(Spacer(1,4))
el.append(Paragraph(f"New people cost in 2027 is about {kk(A['total'])}, or {100*A['total']/TOT27:.1f} points of projected sales ($1.318M). The 12/4 estimate was $47k before Mo and Ines.",BIG))
td=sum(I[k]['rec_off'] for k in P)
el.append(Paragraph(f"&bull; <b>Off-floor days are backfilled, so they are real money.</b> On days a leader clocked off the floor, floor hours barely moved: about {100*SHARE['Studio']:.0f}% replaced at Studio, {100*SHARE['Downtown']:.0f}% at Downtown and {100*SHARE['1899']:.0f}% at 1899 Penn.<br/>"
 f"&bull; <b>Today (last 13 weeks) is {td:.0f} off-floor hours a week ({sum(I[k]['rec_off']/I[k]['shift'] for k in P):.1f} days), not 5 days.</b> The plan is {sum(NEAR.values()):.1f} days near term and {sum(MID.values()):.0f} by mid-year, so the step up is bigger than estimated.<br/>"
 f"&bull; <b>The pay chart choice is {kk(lines['B']['total']-A['total'])}.</b> +3/+5/+7 with LM1 at +$9.50 costs that much more than +3/+4.50/+6 with LM1 at +$8. Staying on today's chart (LM1 at +$6) saves {kk(A['total']-lines['cur']['total'])}.",B))
el.append(Paragraph('1. Leadership time: 2026 actual and the 2027 plan, by person',H))
rows=[[Paragraph(x,HD if i<2 else HDR) for i,x in enumerate(['Leader','Level and rate today','Off-floor hours<br/>Jan to Nov 2026','Paid to the leader<br/>for those hours','Hours a week now<br/>(days)','2026 added cost<br/>full year est.','Plan days a week<br/>near term / mid-year','2027 added<br/>cost'])]]
for k in P:
    rows.append([Paragraph(k,CB),Paragraph(f"{LEVEL[k]}, ${RATE[k]:.2f}",C),Paragraph(f"{I[k]['off_h']:,.0f}",CR),Paragraph(d(I[k]['off_w']),CR),Paragraph(f"{I[k]['rec_off']:.1f} ({I[k]['rec_off']/I[k]['shift']:.1f})",CR),Paragraph(d(R[k]['c26']),CR),Paragraph(f"{NEAR[k]:g} / {MID[k]:g}",CR),Paragraph(d(R[k]['c27']),CR)])
rows.append([Paragraph('Kesi, Melvin, Michelle',CB),Paragraph('SL or ALL1',C),Paragraph('0',CR),Paragraph('$0',CR),Paragraph('0',CR),Paragraph('$0',CR),Paragraph('1 hour each',CR),Paragraph('$0',CR)])
rows.append([Paragraph('Total',CB),'',Paragraph(f"{sum(I[k]['off_h'] for k in P):,.0f}",CRB),Paragraph(d(sum(I[k]['off_w'] for k in P)),CRB),Paragraph(f"{td:.1f} ({sum(I[k]['rec_off']/I[k]['shift'] for k in P):.1f})",CRB),Paragraph(d(S('c26')),CRB),Paragraph(f"{sum(NEAR.values()):g} / {sum(MID.values()):g}",CRB),Paragraph(d(S('c27')),CRB)])
el.append(tbl(rows,[1.12*inch,1.05*inch,0.92*inch,0.98*inch,0.92*inch,0.9*inch,1.0*inch,0.71*inch]))
el.append(Paragraph(f"How off-floor time is clocked today: Square job title \"Manager\" (a few as \"admin\"), a separate shift on its own day, average {AVG_SHIFT:.1f} hours. Opal, Kesi, Melvin and Michelle have clocked none. In the books it is 60130 Shared Management Labor at each cafe, starting with the August 2026 close. "
 f"Added cost = off-floor hours x share of the floor that gets replaced x the cafe's average floor rate (${FLOOR['Studio']:.2f} Studio, ${FLOOR['Downtown']:.2f} Downtown, ${FLOOR['1899']:.2f} 1899) x 1.095 for employer tax (ADP actual is 9.5%, not the 12% charge). That is about ${S('c27')/(26*sum(NEAR[k]+MID[k] for k in P)):.0f} a day; the estimate used $149. "
 f"Backfill test, April to November, same weekday within four weeks: Studio {BF['Studio']['n']} days, floor down {BF['Studio']['drop']:.1f} of {BF['Studio']['mgr']:.1f} hours; Downtown {BF['Downtown']['n']} days, down {BF['Downtown']['drop']:.1f} of {BF['Downtown']['mgr']:.1f}; 1899 {BF['1899']['n']} days, down {BF['1899']['drop']:.1f} of {BF['1899']['mgr']:.1f}. A second test that controls for sales, weekday and month gives 90%, 88% and 68% replaced; costing uses the average of the two.",SM))
el.append(Paragraph('2. 2027 cost of the plan by line, pay chart options side by side',H))
hdr=[Paragraph('New money vs 2026 (wages plus employer tax)',HD)]+[Paragraph(x,HDR) for x in ['Today\'s chart<br/>+3 / +4 / +5','Option 1<br/>+3 / +4.50 / +6','Option 2<br/>+3 / +5 / +7']]
def r(label,key,bold=False): return [Paragraph(label,CB if bold else C)]+[Paragraph(d(lines[c][key]),CRB if bold else CR) for c in ('cur','A','B')]
rows=[hdr,r(f"Leadership days: {d(S('c27'))} in 2027 less {d(S('c26'))} in 2026",'days'),
 r('Level moves on Ryan\'s timeline at the ALL chart (Colin and Eli ALL3 Jan, Claire ALL3 Mar, Opal ALL1 Jan, Josias ALL1 Mar and ALL2 Jun)','levels'),
 r('LM1 promotions at +$6 / +$8 / +$9.50 by chart: Gee from January, Colin from June, Eli from July (on top of the line above)','lm'),
 r(f'Mo and Ines, 5% on combined salaries of ${SALARIES:,} (ADP)','moines'),r('Total new people cost','total',True)]
rows.append([Paragraph('As points of 2027 projected sales',C)]+[Paragraph(f"{100*lines[c]['total']/TOT27:.1f} pts",CR) for c in ('cur','A','B')])
t=tbl(rows,[4.75*inch,0.95*inch,0.95*inch,0.95*inch],bold_last=False,band=(2,)); t.setStyle(TableStyle([('LINEABOVE',(0,-2),(-1,-2),0.6,INK),('BACKGROUND',(0,-2),(-1,-2),BAND)])); el.append(t)
el.append(Paragraph(f"Raises use each person's current rate and recent paid hours (Colin {I['Colin']['rec_all']:.0f}, Claire {I['Claire']['rec_all']:.0f}, Gee {I['Gee']['rec_all']:.0f}, Eli {I['Eli']['rec_all']:.0f}, Opal {I['Opal']['rec_all']:.0f}, Josias {I['Josias']['rec_all']:.0f} a week). The level moves cost {kk(lines['cur']['levels'])} even on today's chart; the 12/4 estimate left that out. Each $1.00 of LM1 bump moves the total by {kk(per_lm)}, so LM1 at +$10 on Option 2 adds {kk(0.5*per_lm)}.",SM))
el.append(Paragraph('3. Labor % by location: 2026 actual and 2027 with the plan (Option 1)',H))
rows=[[Paragraph(x,HD if i<1 else HDR) for i,x in enumerate(['Gross wages as % of walk-in sales','2026 floor','2026 off-floor<br/>and training','2026 all labor','Plan adds','2027 with<br/>the plan','Projection<br/>sheet target','Over target'])]]
tw=ts=ta=0
for c in ('Studio','Downtown','1899'):
    s=sales[c]; core=100*WG[c]['core']/s; oth=100*(WG[c]['admin']+WG[c]['training'])/s; add=100*alloc[c]/S27[c]
    tw+=WG[c]['core']+WG[c]['admin']+WG[c]['training']; ts+=s; ta+=alloc[c]
    rows.append([Paragraph({'1899':'1899 Penn'}.get(c,c),CB),Paragraph(f'{core:.1f}%',CR),Paragraph(f'{oth:.1f}%',CR),Paragraph(f'{core+oth:.1f}%',CR),Paragraph(f'+{add:.1f} pts ({kk(alloc[c])})',CR),Paragraph(f'{core+oth+add:.1f}%',CRB),Paragraph(f'{TARGET[c]}%',CR),Paragraph(f'{core+oth+add-TARGET[c]:+.1f} pts',CR)])
s3=sum(S27[c] for c in TARGET); tg=sum(TARGET[c]*S27[c] for c in TARGET)/s3
rows.append([Paragraph('Three cafes',CB),'','',Paragraph(f'{100*tw/ts:.1f}%',CRB),Paragraph(f'+{100*ta/s3:.1f} pts ({kk(ta)})',CRB),Paragraph(f'{100*tw/ts+100*ta/s3:.1f}%',CRB),Paragraph(f'{tg:.1f}%',CRB),Paragraph(f'{100*tw/ts+100*ta/s3-tg:+.1f} pts',CRB)])
el.append(tbl(rows,[1.75*inch,0.72*inch,0.85*inch,0.8*inch,1.2*inch,0.75*inch,0.78*inch,0.75*inch]))
el.append(Paragraph(f"2026 is January to November from Square timecards, the same basis as the scheduling targets (wages before tips and tax). 2027 without the plan is 2026 held flat as a % of sales; with the plan adds the new money against 2027 projected sales (v1.14). NMWA is on its staffing rule: plan adds {kk(alloc['NMWA'])}. Company-wide with Mo and Ines the plan is {100*A['total']/TOT27:.1f} points. "
 "The projections sheet has one labor target per cafe with no separate leadership line. The model does: management at 4% of sales ($52.6k) and training at 1.5% for 2027.",SM))
el.append(Paragraph('4. What pays for it, and the Q2 checkpoint',H))
gate=h2-h1+lm_h2
el.append(Paragraph(f"&bull; <b>Breakeven.</b> {kk(A['total'])} needs about {d(round(A['total']/.65,-3))} of extra sales at 65% flow-through ({100*A['total']/.65/TOT27:.1f}% above the 2027 projection), or {100*A['total']/TOT27:.1f} points of margin. One point of COGS is worth about {kk(TOT27/100)}.<br/>"
 f"&bull; <b>Against the model.</b> The 2027 model has cafe labor at $492k, $85k above 2026. 2026 labor plus the plan's {kk(sum(alloc[c] for c in S27))} of cafe money is about {kk(407179+sum(alloc[c] for c in S27))}, which leaves about {kk(491787-407179-sum(alloc[c] for c in S27))} for added floor hours on 8% more sales. Mo and Ines are in the model's Central labor at today's salaries; the 5% raise ({kk(A['moines'])}) is not. Model net income for 2027 is $182k.<br/>"
 f"&bull; <b>Q2 checkpoint.</b> {kk(gate)} of the total only starts mid-year: the step from {sum(NEAR.values()):.1f} to {sum(MID.values()):.0f} days ({kk(h2-h1)} in the second half, {kk(2*(h2-h1))} a year after that) and the Colin and Eli LM moves ({kk(lm_h2)}). Suggested gate: take those only with at least one new revenue stream signed by June 30. Holding at near-term days brings 2027 to about {kk(A['total']-gate)}.",B))
el.append(Paragraph('Assumptions to confirm',H))
el.append(Paragraph(f"1) Colin's Wonka (roasting) time, about 4.5 hours a week, is inside his 2 days (Ryan confirmed). 2) Colin's standing $480 per pay period ($12.5k a year) and seven Manager shifts clocked at $0 are not in these numbers; if that is leadership pay, 2026 is higher. "
 f"3) Near term runs January to June and mid-year July to December. A day is each leader's actual average off-floor shift (5.6 to 6.6 hours); at 7.5 hours the 2027 leadership days are {kk(sum(daycost(k,26*7.5*(NEAR[k]+MID[k])) for k in P))} instead of {kk(S('c27'))}. 4) Eli goes to ALL3 in January (likely, per Ryan), then LM1 in July. "
 f"5) Claire as LM by the end of 2027 has no cost in 2027. Josias is costed at his current {I['Josias']['rec_all']:.0f} hours a week. 6) If every off-floor hour were replaced, 2027 leadership days would be about {kk(sum(R[k]['h27']*FLOOR[HOME[k]]*(1+TAX) for k in P))}.",SM))
el.append(Paragraph('Sources: Square timecards Jan 1 to Nov 30 2026 (3,047 shifts); Asana Team Summary and Leadership Team Summary pay fields; ADP figures from the Month Close Sheet Payroll Detail tab; QuickBooks labor by location via Consolidated Model v21; 2026 Projections v1.14. Confidential: contains pay rates.',ps('src',size=6.3,lead=7.6,color=MUTED)))
out=ROOT+f'/2027 Planning/2027 People Cost - One Page v{VER}.pdf'
SimpleDocTemplate(out,pagesize=letter,leftMargin=0.45*inch,rightMargin=0.45*inch,topMargin=0.36*inch,bottomMargin=0.3*inch,title='2027 People Cost',author='Slipstream').build(el)
print(out); print(json.dumps({c:{k:round(v) for k,v in lines[c].items()} for c in lines})); print({k:round(v,2) for k,v in BF['Studio'].items()},BF['Downtown'],BF['1899'])

# ---------------- scenarios and brief (v1.1) ----------------
def scen(chart,days='plan',lms=('Gee','Colin','Eli'),realized=1.0):
    dn={k:(NEAR[k] if days in('plan','near') else I[k]['rec_off']/I[k]['shift']) for k in P}; dm={k:(MID[k] if days=='plan' else dn[k]) for k in P}
    dc=sum(daycost(k,26*I[k]['shift']*(dn[k]+dm[k]))*realized for k in P)-S('c26')
    rs=sum(raise_cost(k,chart,lm=set(lms)) for k in P)
    return dict(days=dc,raises=rs,moines=SALARIES*RAISE*(1+MGMT_TAX),total=dc+rs+SALARIES*RAISE*(1+MGMT_TAX))
SC={}
for ch in ('cur','A','B'):
    SC[ch]={'plan':scen(ch),'near_all_year':scen(ch,'near'),'near_gee_only':scen(ch,'near',('Gee',)),'today_days':scen(ch,'today',('Gee',)),'plan_85':scen(ch,realized=0.85)}
unit={k:daycost(k,52*I[k]['shift']) for k in P}
monthly=collections.defaultdict(lambda:collections.defaultdict(float))
for t in T:
    if t['job'] in ADM:
        for k,n in NAME.items():
            if t['who']==n: monthly[k][t['date'].month]+=t['hours']
wk=collections.defaultdict(set)
for t in T:
    if t['job'] in ADM and W0<=t['date']<=W1:
        for k,n in NAME.items():
            if t['who']==n: wk[k].add((t['date']-W0).days//7)
nums.update(scenarios=SC,unit_cost_per_day_week_year=unit,monthly_off_floor_hours={k:dict(v) for k,v in monthly.items()},weeks_with_off_floor_of_13={k:len(v) for k,v in wk.items()},lines=lines)
json.dump(nums,open(ROOT+'/2027 Planning/people_cost_2027_numbers.json','w'),indent=1,default=float)
print(json.dumps({c:{a:{x:round(y) for x,y in b.items()} for a,b in SC[c].items()} for c in SC},indent=0))
print('unit',{k:round(v) for k,v in unit.items()}); print('weeks',{k:len(v) for k,v in wk.items()})
for k in P: print(k,[round(monthly[k][m]) for m in range(1,12)], round(sum(monthly[k].values())/47.7,1))
print('jan-nov avg h/wk',sum(sum(monthly[k].values()) for k in P)/47.7)
