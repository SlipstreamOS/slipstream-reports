#!/usr/bin/env python3
"""Slipstream month-close JE builder. CONFIG block below is the only thing to edit each month.
Validated June+July 2026; August 2026 adds the Core/Admin/Training payroll split (SPLIT per pay date),
`oc_ref_food` (route Other-Categories refunds to Returns - Food), and PENDING inputs (set TRANSFERS /
RECUR['srp_green_coffee'] to None to skip those JEs until Ryan's sheets are filled -> DRAFT CSV).
Reads Square sales CSVs from UP, writes per-JE xlsx + combined import CSV (QBO format: UTF-8 BOM, CRLF,
date/USD on first JE line, zero rows filtered).
Run from the repo (cloud, no Mac):  python3 _pipeline/monthly/scripts/build_jes.py
Sales CSVs are read from _pipeline/monthly/data/sales/<YYYY-MM>/ (override with CLOSE_UP); outputs land in "<Month> Sales JEs/" and
"<Month> Sales JEs CSV/" at the repo root. Legacy on-device layout still works when CLOSE_BASE is set."""
import csv, openpyxl, os, sys
from openpyxl.styles import Font

### ================= CONFIG (NOVEMBER 2026) =================
MON="Nov26"; MONNAME="November"; EOM="11/30/26"; REV_DATE="12/1/26"; REV_MON="Dec26"
_ROOT=os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)),"..","..",".."))   # repo root (same layout as the old Mac folder)
_LEGACY=os.environ.get("CLOSE_BASE")             # legacy: dir containing "Weekly and Monthly Reports/"
WR=os.path.join(_LEGACY,"Weekly and Monthly Reports") if _LEGACY else _ROOT
_YM="20%s-%02d"%(EOM.split("/")[2],int(EOM.split("/")[0]))
UP=os.environ.get("CLOSE_UP", os.path.join(_ROOT,"_pipeline","monthly","data","sales",_YM,""))   # Square sales CSVs for the month
OUT=os.path.join(WR,f"{MONNAME} Sales JEs","")
CSVDIR=os.path.join(WR,f"{MONNAME} Sales JEs CSV","")
SALES={  # loc tag -> (csv, opts)   oc_* = mapping of Square "Other Categories" rollup (must sum to the rollup gross)
 'GHC5 - Studio':   (f"Sales Report {MONNAME} Studio.csv", dict(oc_coffee=163.00, oc_food=3.75)),                    # Coffee Drinks 153 + Uncategorized 10 -> Coffee; Grab&Go 3.75 -> Food
 'GHC6 - 1899':     (f"Sales Report {MONNAME} 1899 Penn.csv", dict(oc_coffee=78.50, oc_food=0.0)),                    # Coffee Drinks 78.50 -> Coffee. No $5,100 fee payment in Nov (late)
 'NMWA':            (f"Sales Report {MONNAME} NMWA.csv",   dict(oc_coffee=162.00, oc_food=89.00,                      # Uncategorized 156 + Coffee Drinks 6 -> Coffee; Grab&Go 89 -> Food
                      extra=[('Sales:Core Location Sales:Coffee Sales:Coffee Beverage Sales',0,3.47,'Commissary - Coffee item (unmapped rollup)','NMWA'),
                             ('GHC3 Cash on hand',9846.10,0,'Museum payment 11/18 (Bill.com, not through Square)','NMWA'),
                             ('Sales:Core Location Sales:Catering and Event Sales',0,8246.10,'NMWA Nights catering event (Nov), paid 11/18','NMWA'),
                             ('Sales:Management Income:Management Fees',0,1600.00,'Forced closure mgmt fees 2 x $800','NMWA'),
                             ('Sales:Core Location Sales:Catering and Event Sales',9.17,0,'Event discounts netted to event sales','NMWA'),
                             ('Sales:Core Location Sales:Discounts',0,9.17,'Event discounts netted to event sales','NMWA')])),   # no $5,041 fee payment in Nov (late)
 'GHC3 - Downtown': (f"Sales Report {MONNAME} Downtown.csv", dict(oc_coffee=324.20, oc_food=15.00, use_check=True,  # Uncategorized 252.20 + Coffee Drinks 72 -> Coffee; Grab&Go 15 -> Food; Check 1,232 (Arnold Ventures) -> Cash on hand
                      extra=[('Sales:Core Location Sales:Catering and Event Sales',30.00,0,'Event discounts netted to event sales','GHC3 - Downtown'),
                             ('Sales:Core Location Sales:Discounts',0,30.00,'Event discounts netted to event sales','GHC3 - Downtown')])),
}
TRANSFERS=dict(comm_sales_food=9723.29, comm_sales_coffee=529.38,   # Month Close Sheet Transfers col AC (11/30/26), Square CR Commissary invoices
 comm_purch={'GHC3 - Downtown':(3800.33,149.16),'GHC5 - Studio':(4819.50,303.34),'GHC6 - 1899':(882.41,60.16),'NMWA':(221.05,16.72)},
 srp_roasted=8405.00, srp_concentrate=3880.00,
 srp_purch={'GHC3 - Downtown':4267.00,'GHC5 - Studio':5574.00,'GHC6 - 1899':1739.00,'NMWA':705.00})
ADJ=dict(tech={'GHC3 - Downtown':-700.00,'GHC5 - Studio':450.00,'GHC6 - 1899':250.00},    # Transfers col AC rows 25-32, same as Oct
 insr={'GHC3 - Downtown':-650.00,'GHC5 - Studio':325.00,'GHC6 - 1899':325.00},
 linen_dt_to_1899=150.00, catering_dt_to_1899=129.60,   # 40% x 1899 catering net (554.00 - 230.00 returns)
 ghc3_card_1899=85.63)   # 1899 share of Mo's Amex x2005 supplies split after the NMWA/1899 flip (58.80+22.13+13.77+10.00-19.07)
PAYROLL=[ # Payroll Detail rows 44-45 (11/6, 11/20)
 ('1106','11/6/26', dict(L3=5185.83,L5=6004.04,L6=2699.68,L7=1219.00,Comm=2634.92,CommDrv=300,SRP=1037.46,SRPDrv=180,Mgmt=4714.24,
   Tips=6831.40,TL3=907.31,TL5=1101.67,TL6=452.55,TL7=171.25,TComm=120,TSRP=124.50,MgmtRes=-342.58,HC=418.97,C1899=4223.84,
   SPLIT={'L3':{'admin':375.81,'training':0.0},'L5':{'admin':456.52,'training':162.92},'L6':{'admin':242.10,'training':0.0},'L7':{'admin':0.0,'training':0.0}})),   # labor_split.py 2026-10-18 2026-10-31
 ('1120','11/20/26', dict(L3=4741.34,L5=6061.13,L6=2628.95,L7=778.11,Comm=2539.09,CommDrv=300,SRP=1091.26,SRPDrv=180,Mgmt=4496.63,
   Tips=6922.73,TL3=848.62,TL5=1108.40,TL6=439.13,TL7=139.73,TComm=120,TSRP=130.95,MgmtRes=-344.51,HC=418.97,C1899=4098.51,
   SPLIT={'L3':{'admin':503.74,'training':0.0},'L5':{'admin':848.37,'training':0.0},'L6':{'admin':144.69,'training':0.0},'L7':{'admin':0.0,'training':0.0}})),   # labor_split.py 2026-11-01 2026-11-14
]
# ACCR = 12/4 check (11/15-11/28, Payroll Detail row 46; ADP figures from the 12/4 preview) + 11/29-11/30 by work date
# (Square timecards 11/29-30: DT 563.49, Studio 1,121.99, 1899 364.49, NMWA 129.27; card tips = month report less store 11/1-28;
#  k from the 12/4 check). Two-day add: DT 427.45, Studio 1,056.23, 1899 296.27, NMWA 109.50. Comm/SRP/Mgmt = the check.
ACCR=dict(L3=4125.73,L5=5010.29,L6=2451.19,L7=1314.21,Comm=2064.75,CommDrv=300,SRP=1103.17,SRPDrv=180,Mgmt=6736.52,
 TL3=715.45,TL5=928.61,TL6=401.00,TL7=187.06,TComm=120,TSRP=132.38,MgmtRes=-29.46)
NN_COGS=0   # no Commissary food cost for the NMWA event this month; direct event purchases are already in 50170 @ NMWA
RECUR=dict(mgmt_fee=5000.00, nmwa_fee=5041.00, srp_green_coffee=7118.98,   # SRP sheet: Oct 31 inventory 30,185.94 (NOVEMBER tab) + 0 Nov purchases - Nov 30 inventory 23,066.96 (DECEMBER tab). The DECEMBER tab formula still shows 11,709.85 from stale inputs (27,724.64 + 7,052.17). 2,685.74 of it moves to rent (SRP-SmallPlanes)
 dt_rent=2112.09, srp_rent=1900.00,
 st_rent=dict(core=5624.02, linen=191.60, repairs=-100.00, total_due=5675.62, general_supplies=0.0, freeze_dried=40.00))   # Studio Rent Sheet col AA: Net Sales 44,109.95
# --- November extras (v2.10/v2.6 rules) ---
CAT_COGS={  # loc: (catering net sales, already in 50170, food purchases, coffee purchases)  target 35%
 'GHC3 - Downtown':(3981.60, 0.0, 4591.72, 6098.62),   # 2,370 + 141.60 svc - 30 disc + 1,500 Macy's event (DT-Macys)
 'GHC5 - Studio':(94.00, 0.0, 5977.99, 8600.88),
}   # NMWA left out: the 1,723.66 already in 50170 (733.19 catering + 990.47 alcohol) is all of its event cost (Ryan 12/1)
INV={  # closing - opening by bucket (inventory_nov26.py; tea held at Oct 31 count)
 'DT':('GHC3 - Downtown',-736.78,-26.74),'Studio':('GHC5 - Studio',1664.55,451.86),'1899':('GHC6 - 1899',-63.33,-109.44),'NMWA':('NMWA',134.23,267.72),'Comm':('Commissary',120.22,821.68)}
SMALL_PLANES=2685.74   # green coffee transferred to Small Planes in Nov, credited against SRP rent (Ryan 12/1)
### ================= END CONFIG =================

def money(s):
    s=str(s).replace('$','').replace(',','').strip()
    if s in ('','-'): return 0.0
    neg=s.startswith('-') or (s.startswith('(') and s.endswith(')'))
    s=s.strip('()').lstrip('-')
    try: v=float(s)
    except: return 0.0
    return -v if neg else v
def parse_sales(path):
    rows=list(csv.reader(open(path,newline='',encoding='utf-8-sig')))
    def sv(label):
        for r in rows:
            if r and r[0].strip()==label: return money(r[1]) if len(r)>1 else 0.0
        return 0.0
    cats={}; i=0
    while i<len(rows):
        if rows[i] and rows[i][0].strip()=='Category Rollup':
            j=i+1
            while j<len(rows) and rows[j] and rows[j][0].strip() and rows[j][0].strip()!='Category Rollup':
                r=rows[j]; nm=r[0].strip()
                if nm in ('Catering and Events','Coffee','Food','Retail','Other Categories','Bar'):
                    cats[nm]={'gross':money(r[2]),'refund':money(r[4])}
                j+=1
            break
        i+=1
    return sv,cats
def sales_je(loc, path, o):
    sv,cats=parse_sales(path)
    g=lambda c:cats.get(c,{}).get('gross',0.0); ref=lambda c:cats.get(c,{}).get('refund',0.0)
    oc=g('Other Categories'); oc_c=o.get('oc_coffee',0.0); oc_f=o.get('oc_food',0.0)
    extra=o.get('extra',[]); oc_extra=o.get('oc_extra',0.0)
    assert abs(oc-(oc_c+oc_f+oc_extra))<0.01, f"{loc}: OtherCat {oc} != mapped {oc_c+oc_f+oc_extra}"
    svc=sv('Service Charges')-o.get('svc_to_merchant',0.0)
    ocr=abs(ref('Other Categories')); ocr_food=ocr if o.get('oc_ref_food') else 0.0; ocr_coffee=ocr-ocr_food
    L=[]; A=L.append
    A(['Sales:Core Location Sales:Food Sales',0,g('Food')+oc_f,'Food','',loc])
    A(['Sales:Core Location Sales:Catering and Event Sales',0,g('Catering and Events')+svc,'Catering and Other','',loc])
    A(['Sales:Core Location Sales:Coffee Sales:Retail Coffee Sales',0,g('Retail'),'Retail','',loc])
    A(['Sales:Core Location Sales:Coffee Sales:Coffee Beverage Sales',0,g('Coffee')+oc_c,'Coffee','',loc])
    for acct,d,c,desc,l in extra: A([acct,d,c,desc,'',l])
    A(['Sales Tax Payable',0,sv('Tax'),'Sales Tax','',loc])
    A(['Employee Tips Payable',0,sv('Tip'),'Tips','',loc])
    A(['Gift Card Liability',0,sv('Gift Card Sales'),'gift cards sold','',loc])
    A(['Sales:Core Location Sales:Discounts',abs(sv('Discounts & Comps')),0,'Discounts','',loc])
    A(['Sales:Core Location Sales:Coffee Sales:Coffee Beverage Sales',abs(ref('Coffee'))+ocr_coffee,0,'Returns - Coffee','',loc])
    A(['Sales:Core Location Sales:Coffee Sales:Retail Coffee Sales',abs(ref('Retail')),0,'Returns - Retail','',loc])
    A(['Sales:Core Location Sales:Food Sales',abs(ref('Food'))+ocr_food,0,'Returns - Food','',loc])
    A(['Sales:Core Location Sales:Catering and Event Sales',abs(ref('Catering and Events')),0,'Returns - Catering and events','',loc])
    A(['Other Operating Expenses:Merchant Fees',abs(sv('Fees')),0,'merchant fees','',loc])
    A(['Gift Card Liability',sv('Gift Card'),0,'gift card liability claimed','',loc])
    A(['GHC3 Cash on hand',sv('Cash'),0,'Cash','',loc])
    if o.get('use_check') and sv('Check'): A(['GHC3 Cash on hand',sv('Check'),0,'Check tender','',loc])
    if o.get('other_check'): A(['GHC3 Cash on hand',o['other_check'],0,'check','',loc])
    if o.get('other_cash'): A(['GHC3 Cash on hand',o['other_cash'],0,o.get('other_cash_desc','ACH'),'',loc])
    oe=sv('Other')-o.get('other_check',0.0)-o.get('other_cash',0.0)
    assert oe>-0.005, f"{loc}: Other tender {sv('Other')} < mapped check/ACH"
    A(['GHC3 Credit Card Receivables',max(oe,0),0,'Other','',loc])
    A(['Sales:Core Location Sales:Refunds and Voids',abs(sv('Refunds by Amount')),0,'Refunds','',loc])
    cr=sum(l[2] for l in L); dr=sum(l[1] for l in L)
    L.append(['GHC3 Credit Card Receivables',round(cr-dr,2),0,'CC Receivables','',loc])
    return L
FOODP='Cost of Goods Sold:Core Location COGS:Location Food COGS:Food Purchases'
COFP='Cost of Goods Sold:Core Location COGS:Location Coffee COGS:Coffee Purchases'
APACCT={'GHC3 - Downtown':'Inter-company AP - GHC3','GHC5 - Studio':'Inter-company AP - GHC5','GHC6 - 1899':'Inter-company AP - GHC6','NMWA':'Inter-company AP - NMWA'}
def transfers_je(t):
    L=[]
    L.append(['Sales:Commissary Sales:Commissary Food Sales',0,t['comm_sales_food'],'Commissary Food Sales','','Commissary'])
    L.append(['Sales:Commissary Sales:Commissary Coffee Sales',0,t['comm_sales_coffee'],'Commissary Coffee Sales','','Commissary'])
    comm_ar=0.0
    for loc,(f,c) in t['comm_purch'].items():
        tag=loc.split(' - ')[0].replace('GHC3','L3').replace('GHC5','L5').replace('GHC6','L6') if loc!='NMWA' else 'L7'
        if f: L.append([FOODP,f,0,f'{tag} Food Purchases from Com','',loc])
        if c: L.append([COFP,c,0,f'{tag} Coffee Purchases from Com','',loc])
        comm_ar+=f+c
    L.append(['Sales:Roasting Sales:Roasted Coffee Sales',0,t['srp_roasted'],'SRP Sales - Roasted Coffee','','SRP'])
    L.append(['Sales:Roasting Sales:Concentrate Sales',0,t['srp_concentrate'],'SRP Sales - Concentrate','','SRP'])
    srp_ar=0.0
    for loc,v in t['srp_purch'].items():
        tag='L3' if 'GHC3' in loc else 'L5' if 'GHC5' in loc else 'L6' if 'GHC6' in loc else 'L7'
        if v: L.append([COFP,v,0,f'{tag} SRP Purchases','',loc]); srp_ar+=v
    L.append(['Inter-company AR - COMM',round(comm_ar,2),0,'AR/AP Adj','','Commissary'])
    for loc,(f,c) in t['comm_purch'].items():
        if f+c: L.append([APACCT[loc],0,round(f+c,2),'AR/AP Adj','',loc])
    L.append(['Inter-company AR - SRP',round(srp_ar,2),0,'AR/AP Adj','','SRP'])
    for loc,v in t['srp_purch'].items():
        if v: L.append([APACCT[loc],0,v,'AR/AP Adj','',loc])
    return L
def adjustment_je(a):
    L=[]
    for acct,d in [('Other Operating Expenses:POS & Technology',a['tech']),('Other Operating Expenses:Insurance - Liability and Commercial',a['insr'])]:
        for loc,v in d.items():
            if v<0: L.append([acct,0,-v,acct.split(':')[-1]+' Adj','',loc])
            elif v: L.append([acct,v,0,acct.split(':')[-1]+' Adj','',loc])
    if a['linen_dt_to_1899']:
        L.append(['Operating Expenses:Operating Supplies:Linen and Uniforms',0,a['linen_dt_to_1899'],'Linen Adj','','GHC3 - Downtown'])
        L.append(['Operating Expenses:Operating Supplies:Linen and Uniforms',a['linen_dt_to_1899'],0,'Linen Adj','','GHC6 - 1899'])
    if a['catering_dt_to_1899']:
        L.append([FOODP,0,a['catering_dt_to_1899'],'1899 Catering COGS from DT food','','GHC3 - Downtown'])
        L.append(['Cost of Goods Sold:Core Location COGS:Location Catering and Event COGS',a['catering_dt_to_1899'],0,'Catering COGS Adj','','GHC6 - 1899'])
    share=a['tech'].get('GHC6 - 1899',0)+a['insr'].get('GHC6 - 1899',0)+a['linen_dt_to_1899']+a['catering_dt_to_1899']
    if a.get('ghc3_card_1899'):
        v=a['ghc3_card_1899']
        L.append(['Amex CC x2005',v,0,'1899 share of Mo card supplies (moved to DT)','','GHC6 - 1899'])
        L.append(['Amex CC x2005',0,v,'1899 share of Mo card supplies (moved to DT)','','GHC3 - Downtown'])
        share+=v
    L.append(['Inter-company AR - GHC3',round(share,2),0,'1899 share','','GHC3 - Downtown'])
    L.append(['Inter-company AP - GHC6',0,round(share,2),'1899 share','','GHC6 - 1899'])
    return L
FOH='Employee Labor:Salaries & Wages:FOH Labor'; TAX='Employee Labor:Payroll Tax'
ADMIN='Employee Labor:Salaries & Wages:Management Labor:Shared Management Labor'
TRAIN='Employee Labor:Salaries & Wages:Training Labor'   # 60145 Training Labor, created by Ryan Aug 2026 (parent assumed Salaries & Wages — confirm path)
LOC={'L3':'GHC3 - Downtown','L5':'GHC5 - Studio','L6':'GHC6 - 1899','L7':'NMWA'}
def payroll_reg(d):
    # Core/Admin/Training split (Aug 2026+): d['SPLIT'] = output of labor_split.py --json for the pay period
    # {'L3':{'admin':x,'training':y},...}. FOH = ADP location gross - admin - training; admin -> 60130 @ location; training -> Training Labor @ location.
    L=[]; A=L.append; SP=d.get('SPLIT',{})
    for k in ('L3','L5','L6','L7'):
        adm=round(SP.get(k,{}).get('admin',0),2); trn=round(SP.get(k,{}).get('training',0),2)
        core=round(d[k]-adm-trn,2); assert core>=0, f"{k}: admin+training {adm+trn} exceeds ADP gross {d[k]}"
        A([FOH,core,0,f'{k} FOH (core)' if SP else f'{k} Adj FOH','',LOC[k]])
        if adm: A([ADMIN,adm,0,f'{k} Admin shifts (Manager)','',LOC[k]])
        if trn: A([TRAIN,trn,0,f'{k} Training shifts','',LOC[k]])
    A(['Employee Labor:Salaries & Wages:Commissary Labor',d['Comm'],0,'Comm Labor (incl Ines)','','Commissary'])
    A(['Operating Expenses:Commissary Delivery',d['CommDrv'],0,'Commissary Delivery','','Commissary'])
    A(['Employee Labor:Salaries & Wages:Roasting Labor',d['SRP'],0,'SRP Labor (Mo + Rstg)','','SRP'])
    A(['Operating Expenses:Roasting Expenses:Roasting Shipping and Delivery',d['SRPDrv'],0,'SRP Delivery','','SRP'])
    A(['Employee Labor:Salaries & Wages:Management Labor:Shared Management Labor',d['Mgmt'],0,'Management + Adj','','Central Admin'])
    A(['Employee Tips Payable',d['Tips'],0,'Tips (Location)','','GHC3 - Downtown'])
    for k,lab,loc in [('TL3','L3','GHC3 - Downtown'),('TL5','L5','GHC5 - Studio'),('TL6','L6','GHC6 - 1899'),('TL7','L7','NMWA'),('TComm','Comm','Commissary'),('TSRP','SRP','SRP')]:
        A([TAX,d[k],0,f'{lab} Payroll Tax','',loc])
    A([TAX,0,abs(d['MgmtRes']),'Mgmt Tax Residual','','Central Admin'])
    if d.get('HC'): A(['Employee Labor:Health Insurance Expense',0,d['HC'],'Healthcare Adj','','GHC3 - Downtown'])
    A(['Inter-company AR - GHC3',d['C1899'],0,'1899 Payroll Clearing','','GHC3 - Downtown'])
    A(['Penn 1899 Payroll Clearing',0,d['C1899'],'1899 Payroll Clearing','','GHC6 - 1899'])
    dr=sum(l[1] for l in L); cr=sum(l[2] for l in L)
    pos=max(i for i,l in enumerate(L) if l[0]==TAX)+1   # clearing plug right after the tax lines
    L.insert(pos,['Payroll Clearing Account',0,round(dr-cr,2),'Clearing','','GHC3 - Downtown'])
    return L
def payroll_accr(d,rev=False):
    base=[(FOH,'L3','GHC3 - Downtown','L3 Adj FOH'),(FOH,'L5','GHC5 - Studio','L5 Adj FOH'),(FOH,'L6','GHC6 - 1899','L6 Adj FOH'),(FOH,'L7','NMWA','L7 Adj FOH'),
     ('Employee Labor:Salaries & Wages:Commissary Labor','Comm','Commissary','Comm Labor (incl Ines)'),
     ('Operating Expenses:Commissary Delivery','CommDrv','Commissary','Commissary Delivery'),
     ('Employee Labor:Salaries & Wages:Roasting Labor','SRP','SRP','SRP Labor (Mo)'),
     ('Operating Expenses:Roasting Expenses:Roasting Shipping and Delivery','SRPDrv','SRP','SRP Delivery'),
     ('Employee Labor:Salaries & Wages:Management Labor:Shared Management Labor','Mgmt','Central Admin','Management + Adj'),
     (TAX,'TL3','GHC3 - Downtown','L3 Payroll Tax'),(TAX,'TL5','GHC5 - Studio','L5 Payroll Tax'),(TAX,'TL6','GHC6 - 1899','L6 Payroll Tax'),
     (TAX,'TL7','NMWA','L7 Payroll Tax'),(TAX,'TComm','Commissary','Comm Payroll Tax'),(TAX,'TSRP','SRP','SRP Payroll Tax')]
    L=[[acct,0 if rev else d[k], d[k] if rev else 0, desc,'',loc] for acct,k,loc,desc in base]
    m=abs(d['MgmtRes']); L.append([TAX,m if rev else 0,0 if rev else m,'Mgmt Tax Residual','','Central Admin'])
    dr=sum(l[1] for l in L); cr=sum(l[2] for l in L); clr=round(abs(dr-cr),2)
    L.append(['Payroll Clearing Account',clr if rev else 0,0 if rev else clr,'Clearing','','GHC3 - Downtown'])
    return L
def recurring(R):
    out=[]
    out.append((f'MgmtFee-{MON}',EOM,[['Management Income Clearing',R['mgmt_fee'],0,'Mgmt Fee (1899)','','Cafe Management'],
        ['Sales:Management Income:Management Fees',0,R['mgmt_fee'],'Mgmt Fee (1899)','','Cafe Management']]))
    if R.get('srp_green_coffee') is not None:
        out.append((f'SRP-GreenCoffee-{MON}',EOM,[['Cost of Goods Sold:Roasting COGS:Green Coffee COGS',R['srp_green_coffee'],0,f'Implied {MONNAME} Green Coffee','','SRP'],
            ['Green Coffee Inventory',0,R['srp_green_coffee'],f'Implied {MONNAME} Green Coffee','','SRP']]))
    else: print("  ! SRP-GreenCoffee JE SKIPPED (srp_green_coffee pending)")
    st=R['st_rent']
    if st is None:
        print("  ! ST-Rent JE SKIPPED (st_rent pending)")
        st=dict(core=0,linen=0,repairs=0,total_due=0,freeze_dried=0,general_supplies=0)
    stl=[['Occupancy:Rent',st['core'],0,'Rent Amount','','GHC5 - Studio']]
    if st['linen']: stl.append(['Operating Expenses:Operating Supplies:Linen and Uniforms',st['linen'],0,'Linen Share','','GHC5 - Studio'])
    if st['repairs']>=0: stl.append(['Operating Expenses:Repairs & Maintenance',st['repairs'],0,'Misc Repairs / Etc','','GHC5 - Studio'])
    else: stl.append(['Operating Expenses:Repairs & Maintenance',0,-st['repairs'],'Other credit (Studio Rent sheet)','','GHC5 - Studio'])
    stl.append(['Rent Liability',0,st['total_due'],'Rent Payment','','GHC5 - Studio'])
    if st['freeze_dried']: stl.append(['Cost of Goods Sold:Core Location COGS:Location Coffee COGS:Coffee Purchases',0,st['freeze_dried'],'Coffee Concentrate','','GHC5 - Studio'])   # 50110, not the 50100 parent (fixed Sept 2026)
    if st['general_supplies']: stl.append(['Operating Expenses:Operating Supplies:General Supplies',0,st['general_supplies'],'Dry Goods Share','','GHC5 - Studio'])
    if R['st_rent'] is not None: out.append((f'ST-Rent-{MON}',EOM,stl))
    out.append((f'NMWA-MgmtFee-{MON}',EOM,[['Management Income Clearing',R['nmwa_fee'],0,'NMWA Mgmt + Equip fee','','NMWA'],
        ['Sales:Management Income:Management Fees',0,3950.00,'Mgmt Fee (NMWA)','','NMWA'],['Sales:Management Income:Management Fees',0,1091.00,'Equip Fee (NMWA)','','NMWA']]))
    out.append((f'DT-Rent-{MON}',EOM,[['Occupancy:Rent',R['dt_rent'],0,'Rent','','GHC3 - Downtown'],['Rent Liability',0,R['dt_rent'],'Rent','','GHC3 - Downtown']]))
    out.append((f'SRP-Rent-{MON}',EOM,[['Occupancy:Rent',R['srp_rent'],0,'Rent','','SRP'],['Rent Liability',0,R['srp_rent'],'Rent','','SRP']]))
    return out
# ---------- assemble ----------
os.makedirs(OUT,exist_ok=True); os.makedirs(CSVDIR,exist_ok=True)
JEs=[]; pending=[]
name={'GHC5 - Studio':'Studio','GHC6 - 1899':'1899','NMWA':'NMWA','GHC3 - Downtown':'DT'}
fname={'GHC5 - Studio':'Studio Sales JE','GHC6 - 1899':'1899 Penn Sales JE','NMWA':'NMWA Sales JE','GHC3 - Downtown':'Downtown Sales JE'}
for loc,(f,o) in SALES.items():
    if not os.path.exists(UP+f): pending.append(f'Sales-{name[loc]}'); print(f"  ! Sales-{name[loc]} JE SKIPPED ({f} missing)"); continue
    JEs.append((f'Sales-{name[loc]}-{MON}',EOM,sales_je(loc,UP+f,o),fname[loc]))
if TRANSFERS: JEs.append((f'Transfers-{MON}',EOM,transfers_je(TRANSFERS),'Transfers JE'))
else: pending.append('Transfers'); print("  ! Transfers JE SKIPPED (TRANSFERS pending)")
JEs.append((f'Adjustment-{MON}',EOM,adjustment_je(ADJ),'Adjustment JE'))
for suf,dt,d in PAYROLL:
    JEs.append((f'Payroll-{suf}-26',dt,payroll_reg(d),f'Payroll JE {dt.replace("/","-")}'))
JEs.append((f'Payroll-Accr-{MON}',EOM,payroll_accr(ACCR,False),'Payroll JE Accr'))
JEs.append((f'Payroll-Rev-{REV_MON}',REV_DATE,payroll_accr(ACCR,True),'Payroll JE Reversal'))
for jn,dt,lines in recurring(RECUR):
    JEs.append((jn,dt,lines,jn.replace(f'-{MON}','')+' JE'))
if RECUR.get('srp_green_coffee') is None: pending.append('SRP-GreenCoffee')
if RECUR.get('st_rent') is None: pending.append('ST-Rent')
CATCOGS='Cost of Goods Sold:Core Location COGS:Location Catering and Event COGS'
if NN_COGS: JEs.append((f'NN-COGS-Trans-{MON}',EOM,[[CATCOGS,NN_COGS,0,'NMWA event food cost','','NMWA'],[FOODP,0,NN_COGS,'NMWA event food cost (billed to DT)','','GHC3 - Downtown']],'NN COGS Trans JE'))
else: print('  ! NN-COGS-Trans not included (Commissary food cost for NMWA events pending) - import separately')
# ---- November 2026 extras ----
_cl=[]
for loc,(sales,booked,fp,cp) in CAT_COGS.items():
    rem=round(sales*0.35-booked,2)
    if rem<=0: continue
    f=round(rem*fp/(fp+cp),2); c=round(rem-f,2)
    _cl+= [[CATCOGS,rem,0,f'Catering COGS 35% of {sales:,.2f} less {booked:,.2f} booked','',loc],[FOODP,0,f,'Catering COGS from food purchases','',loc],[COFP,0,c,'Catering COGS from coffee purchases','',loc]]
JEs.append((f'CatCOGS-{MON}',EOM,_cl,'CatCOGS JE'))
COFINV='Beverages:Coffee Inventory'; FOODINV='Food Inventory'
for tag,(loc,cc,fc) in INV.items():
    comm=(loc=='Commissary')
    cofx='Cost of Goods Sold:Commissary COGS:Commissary Coffee Purchases' if comm else COFP
    foodx='Cost of Goods Sold:Commissary COGS:Commissary Food Purchases' if comm else FOODP
    L=[]
    for inv,exp,v,lab in ((COFINV,cofx,cc,'coffee'),(FOODINV,foodx,fc,'food')):
        if v>0: L+=[[inv,v,0,f'Nov inventory change, {lab} (count up)','',loc],[exp,0,v,f'Nov inventory change, {lab}','',loc]]
        elif v<0: L+=[[exp,-v,0,f'Nov inventory change, {lab}','',loc],[inv,0,-v,f'Nov inventory change, {lab} (count down)','',loc]]
    JEs.append((f'Inv-{tag}-{MON}',EOM,L,f'Inv {tag} JE'))
JEs.append((f'SRP-SmallPlanes-{MON}',EOM,[['Rent Liability',SMALL_PLANES,0,'Green coffee transferred to Small Planes, credited against rent','','SRP'],
    ['Cost of Goods Sold:Roasting COGS:Green Coffee COGS',0,SMALL_PLANES,'Green coffee transferred to Small Planes (Las Esmeraldas 1 bag, Kebena 2 bags, Danilo Perez 10 lb)','','SRP']],'SRP SmallPlanes JE'))
# Downtown invoices to other cafes (Square, unpaid internal invoices; Ryan 12/1). Nov: NMWA gng food 21.60 + birthday bev 5.33;
# Studio birthday bev 93.01; 1899 birthday bev 53.66. Oct invoices to NMWA never booked: 78.34 + 41.04 + 64.75 = 184.13 (food).
_dt=[[FOODP,205.73,0,'From Downtown: grab and go food (Nov 21.60, Oct 184.13)','','NMWA'],[COFP,5.33,0,'From Downtown: birthday beverage','','NMWA'],
     [COFP,93.01,0,'From Downtown: birthday beverages','','GHC5 - Studio'],[COFP,53.66,0,'From Downtown: birthday beverages','','GHC6 - 1899'],
     [FOODP,0,205.73,'Transfers to NMWA (invoiced in Square)','','GHC3 - Downtown'],[COFP,0,152.00,'Transfers to NMWA, Studio, 1899 (invoiced in Square)','','GHC3 - Downtown'],
     ['Inter-company AR - GHC3',53.66,0,'1899 share','','GHC3 - Downtown'],['Inter-company AP - GHC6',0,53.66,'1899 share','','GHC6 - 1899']]
JEs.append((f'DT-Transfers-{MON}',EOM,_dt,'DT Transfers JE'))
# Macy's Window Reveal event 11/21 (Downtown BID invoice 001411, $1,500): held in November but marked paid in Square 12/1,
# so Square reports the sale in December. Ryan 12/1: recognize in November, with a balancing entry dated 12/1 so the
# December Downtown Sales JE (which will carry the full $3,000 BID check tender) nets to December's own $1,500.
CATS='Sales:Core Location Sales:Catering and Event Sales'
JEs.append((f'DT-Macys-{MON}',EOM,[['GHC3 Cash on hand',1500.00,0,"Macy's Window Reveal 11/21, BID invoice 001411 (deposit received 11/19)",'','GHC3 - Downtown'],
    [CATS,0,1500.00,"Macy's Window Reveal 11/21, recognized in November",'','GHC3 - Downtown']],'DT Macys JE'))
JEs.append((f'DT-MacysRev-{REV_MON}',REV_DATE,[[CATS,1500.00,0,"Balancing entry: Macy's 11/21 event recognized in November",'','GHC3 - Downtown'],
    ['GHC3 Cash on hand',0,1500.00,"Balancing entry: Macy's 11/21 event recognized in November",'','GHC3 - Downtown']],'DT Macys Reversal JE'))
for jn,_,_,_ in JEs: assert len(jn)<=21, f"JournalNo {jn} is {len(jn)} chars; QBO limit is 21"
print("JE BALANCE CHECK"); ok=True
for jn,dt,lines,_ in JEs:
    dr=round(sum(l[1] for l in lines),2); cr=round(sum(l[2] for l in lines),2)
    good=abs(dr-cr)<0.005; ok&=good
    print(f"  {jn:22} DR {dr:>12,.2f}  CR {cr:>12,.2f}  Δ {dr-cr:+.2f}  {'OK' if good else 'FAIL'}")
print("ALL BALANCED" if ok else "!!! FAILURES"); assert ok
BOLD=Font(bold=True)
def fmt(x):
    x=round(x,2); return '' if x==0 else (str(int(x)) if x==int(x) else f"{x:.2f}")
for jn,dt,lines,fn in JEs:
    wb=openpyxl.Workbook(); ws=wb.active
    ws.append(['ACCOUNT','DEBITS','CREDITS','DESCRIPTION','NAME','LOCATION'])
    for c in ws[1]: c.font=BOLD
    for a,d,c,desc,nm,loc in lines: ws.append([a,round(d,2) or None,round(c,2) or None,desc,nm,loc])
    ws.column_dimensions['A'].width=58
    for col in 'DEF': ws.column_dimensions[col].width=24
    wb.save(OUT+fn+".xlsx")
rows=[['*JournalNo','*JournalDate','*AccountName','*Debits','*Credits','Description','Name','Currency','Location','Class']]
for jn,dt,lines,_ in JEs:
    first=True
    for a,d,c,desc,nm,loc in lines:
        if round(d,2)==0 and round(c,2)==0: continue
        rows.append([jn,dt if first else '',a,fmt(d),fmt(c),desc,'','USD' if first else '',loc,''])
        first=False
tag=" DRAFT" if pending else ""
csvname=f"All {MONNAME} JEs (names){tag}.csv"
with open(CSVDIR+csvname,'w',newline='',encoding='utf-8-sig') as f:
    csv.writer(f,lineterminator='\r\n').writerows(rows)
print(f"\nWrote {len(JEs)} JEs -> {CSVDIR}{csvname} ({len(rows)-1} rows)"+(f"  [PENDING: {', '.join(pending)}]" if pending else ""))
print("1899 shares:", ", ".join(f"{s}={d['C1899']}" for s,_,d in PAYROLL), "| month-end clear =", round(sum(d['C1899'] for _,_,d in PAYROLL),2))
