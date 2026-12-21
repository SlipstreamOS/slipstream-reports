#!/usr/bin/env python3
"""Model v31 = 2027 goal budget (Ryan 12/21/2026). usage: model_v31_goals.py <model v31.xlsx (copy of v30)>
Ryan: no labor on catering at Downtown; budget core labor = the scheduling target the team sees (gross wages incl. raises / projected walk-in); COGS down at every cafe (menu prices, waste, vendor management); core labor kept close to 2026 levels
(pay raises absorbed by efficiency); every cafe at least slightly more profitable than 2026 on prime profit.
Projections tab, new inputs (blue) rows 46 to 61:
  D47:D49  core FOH 2027 net of tips, % of WALK-IN sales (no catering) = top of the scheduling range (Studio 34%, Downtown 36%, 1899 40%)
           minus the 2026 card-tip rate; pay raises are INSIDE the range (Ryan 12/21: the team schedules gross rates against projected sales,
           so the budget must equal what they see), so the raises rows are no longer added to FOH (they still drive payroll tax)
  D50      NMWA core FOH, $ a month, net of tips (staffing rule: 2026 July to November average)
  D51      training 2027, % of sales (1%, the scheduling framework's plan level; was 1.5%)
  O53:Z56  COGS goal, % of total sales, by month: Studio and Downtown glide from the v30 level in January to 28.5% in July,
           1899 to 30% in July, NMWA flat at its 2026 level (26.5%)
  O58:Z61  scale factor (formula): goal x sales / COGS before the goal; multiplies coffee, food and catering COGS so the lines add to the goal
Income statements, 2027 columns only (2026 and the December 2026 projection are untouched): FOH row 48, training row, COGS rows 37, 39, 41."""
import sys,zipfile,os,warnings
from lxml import etree
import openpyxl
warnings.simplefilter('ignore')
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; Q=lambda t:'{%s}%s'%(NS,t)
COLS=['O','P','Q','R','S','T','U','V','W','X','Y','Z']; IS27=['AF','AG','AH','AI','AJ','AK','AL','AM','AN','AO','AP','AQ']
CORE={'Studio':(47,round(.34-.1228,4)),'Downtown':(48,round(.36-.1287,4)),'1899':(49,round(.40-.1138,4))}; NMWA_FOH=(50,2229.0); TRAIN=(51,0.01)   # CORE = range top minus 2026 card tips on walk-in; NMWA_FOH=(50,2229.0); TRAIN=(51,0.01)
def glide(a,b): return [round(a+(b-a)*min(i,6)/6,4) for i in range(12)]
GOAL={'Studio':(53,glide(.299,.285)),'Downtown':(54,glide(.306,.285)),'1899':(55,glide(.336,.30)),'NMWA':(56,[.265]*12)}
SCALE={'Studio':58,'Downtown':59,'1899':60,'NMWA':61}; PRICE={'Studio':'$D$43','Downtown':'$D$44','1899':'$D$45','NMWA':None}
TRN_ROW={'Studio':101,'Downtown':103,'1899':102}
def main(model):
    wb=openpyxl.load_workbook(model)
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels']); rid={x.get('Id'):x.get('Target') for x in rels}
    sheets={s.get('name'):'xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets'))}; changed=[]
    sf=sheets['Projections']; root=etree.fromstring(members[sf]); sd=root.find(Q('sheetData')); rows={int(r.get('r')):r for r in sd}; cells={c.get('r'):c for c in root.iter(Q('c'))}
    assert max(rows)==45,max(rows)
    S_LAB=cells['B39'].get('s'); S_NUM=cells['D43'].get('s'); S_HDR=cells['B38'].get('s')
    def newrow(r):
        el=etree.SubElement(sd,Q('row')); el.set('r',str(r)); rows[r]=el; return el
    def text(row,col,s,style):
        c=etree.SubElement(row,Q('c')); c.set('r',f"{col}{row.get('r')}"); c.set('t','inlineStr')
        if style: c.set('s',style)
        etree.SubElement(etree.SubElement(c,Q('is')),Q('t')).text=s
    def num(row,col,v,style=S_NUM):
        c=etree.SubElement(row,Q('c')); c.set('r',f"{col}{row.get('r')}")
        if style: c.set('s',style)
        etree.SubElement(c,Q('v')).text=repr(float(v))
    def form(row,col,f,style=S_LAB):
        c=etree.SubElement(row,Q('c')); c.set('r',f"{col}{row.get('r')}")
        if style: c.set('s',style)
        etree.SubElement(c,Q('f')).text=f
    text(newrow(46),'B','2027 goal budget (Ryan 12/21/2026): core labor at the top of the scheduling range on walk-in sales (raises inside it), no labor on catering, training 1%, COGS down to the goal by July (model_v31_goals.py)',S_HDR)
    for cafe,(r,v) in CORE.items(): row=newrow(r); text(row,'B',f'Core FOH 2027, net of tips, % of walk-in sales: {cafe} (= range top less 2026 card tips; pay raises inside the range)',S_LAB); num(row,'D',v)
    row=newrow(NMWA_FOH[0]); text(row,'B','NMWA core FOH 2027, net of tips, $ a month (staffing rule: 2026 Jul to Nov average)',S_LAB); num(row,'D',NMWA_FOH[1])
    row=newrow(TRAIN[0]); text(row,'B','Training 2027, % of sales (Studio, Downtown, 1899)',S_LAB); num(row,'D',TRAIN[1])
    text(newrow(52),'B','COGS goal 2027, % of total sales: from the v30 level in January to the goal in July (Studio, Downtown 28.5%; 1899 30%; NMWA 2026 level)',S_HDR)
    for cafe,(r,vals) in GOAL.items():
        row=newrow(r); text(row,'B',f'COGS goal: {cafe}',S_LAB)
        for col,v in zip(COLS,vals): num(row,col,v)
    text(newrow(57),'B','COGS scale to goal (formula: goal x sales / coffee, food and catering COGS before the goal)',S_HDR)
    for cafe,r in SCALE.items():
        row=newrow(r); text(row,'B',f'COGS scale: {cafe}',S_LAB); I=f"'Income Statement - {cafe}'!"; p=PRICE[cafe]; dv=f"/(1+{p})" if p else ""
        for col,a in zip(COLS,IS27):
            form(row,col,f"IFERROR({col}{GOAL[cafe][0]}*{I}{a}35/({I}$D$37*{I}{a}27{dv}+{I}$D$39*{I}{a}29{dv}+{I}$D$41*{I}{a}30),1)")
    root.find(Q('dimension')).set('ref','B2:Z61')
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf)
    n=0
    for cafe in ('Studio','Downtown','1899','NMWA'):
        name=f'Income Statement - {cafe}'; sfn=sheets[name]; rt=etree.fromstring(members[sfn]); ws=wb[name]; cs={c.get('r'):c for c in rt.iter(Q('c'))}
        def setf(ref,ftxt):
            nonlocal n
            c=cs[ref]; f=c.find(Q('f'))
            if f is None: f=etree.SubElement(c,Q('f'))
            for a in list(f.attrib): del f.attrib[a]
            f.text=ftxt; v=c.find(Q('v'))
            if v is not None: c.remove(v)
            if c.get('t') in ('str','e','b','s'): del c.attrib['t']
            n+=1
        sc=f"*INDEX(Projections!$O${SCALE[cafe]}:$Z${SCALE[cafe]},MATCH({{a}}14,Projections!$O$4:$Z$4,0))"
        for a in IS27:
            old=str(ws[f'{a}48'].value)
            if cafe=='NMWA':
                assert old.startswith(f'=$D$48*{a}35+'),old; setf(f'{a}48','Projections!$D$50+'+old[len(f'=$D$48*{a}35+'):])
            else:
                k=f'MAX($D$48*{a}35,$E$48)'; assert old.startswith('='+k),old; setf(f'{a}48',f'MAX(Projections!$D${CORE[cafe][0]}*({a}35-{a}30),$E$48)')
                t=TRN_ROW[cafe]; old=str(ws[f'{a}{t}'].value); assert old==f'=$D${t}*{a}35',old; setf(f'{a}{t}',f'Projections!$D$51*{a}35')
            for r in (37,39,41):
                old=str(ws[f'{a}{r}'].value); assert old.startswith(f'=$D${r}*'),(cafe,r,old); setf(f'{a}{r}',f'({old[1:]})'+sc.format(a=a))
        members[sfn]=etree.tostring(rt,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sfn)
    tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for nm in zin.namelist():
            zi=zipfile.ZipInfo(nm,date_time=infos[nm].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[nm].external_attr; zo.writestr(zi,members[nm])
    z2=zipfile.ZipFile(tmp); diff=[x for x in zin.namelist() if z2.read(x)!=zin.read(x)]; assert sorted(diff)==sorted(changed),(diff,changed)
    zin.close(); z2.close(); os.replace(tmp,model); print('patched',len(changed),'sheets, formula cells',n)
if __name__=='__main__': main(sys.argv[1])
