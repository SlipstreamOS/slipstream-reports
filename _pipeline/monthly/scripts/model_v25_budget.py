#!/usr/bin/env python3
"""Model v25 = 2027 budget (Ryan 12/11/2026). usage: model_v25_budget.py <model v25.xlsx (copy of v24)> "2027 Planning/package_2027_numbers.json"
Projections tab: 2027 walk-in sales rescaled (Studio, Downtown: 2026 x menu price x guest growth; 1899: second-half 2026 run rate x price x 7% guests),
NMWA catering +10% on 2026, raises rows refreshed (Hospitality 2 all year), new inputs: catering plan by cafe (D39:D41) and menu price effect (D43:D45).
Income statements, 2027 columns: catering = plan spread by the 2026 monthly shape; coffee and food COGS divided by (1 + price effect)."""
import sys,zipfile,os,re,json,warnings
from lxml import etree
import openpyxl
warnings.simplefilter('ignore')
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; Q=lambda t:'{%s}%s'%(NS,t)
COLS=['O','P','Q','R','S','T','U','V','W','X','Y','Z']; IS27=['AF','AG','AH','AI','AJ','AK','AL','AM','AN','AO','AP','AQ']; IS26=['S','T','U','V','W','X','Y','Z','AA','AB','AC','AD']
SALES={5:628155/581978,6:443794/438930,7:237000/239480}      # Studio, Downtown, 1899 (row 8 NMWA unchanged)
NMWA_CAT=74600/74000
CATER={'Studio':(39,8000),'Downtown':(40,46400),'1899':(41,10000)}
PRICE={'Studio':(43,0.0322),'Downtown':(44,0.0303),'1899':(45,0.0320)}   # new-in-2027 price effect on walk-in sales (price study 12/11: 88% of the annual value)
def main(model,pkg):
    N=json.load(open(pkg))['cases']['a']; wb=openpyxl.load_workbook(model)
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels']); rid={x.get('Id'):x.get('Target') for x in rels}
    sheets={s.get('name'):'xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets'))}; changed=[]
    sf=sheets['Projections']; root=etree.fromstring(members[sf]); sd=root.find(Q('sheetData')); rows={int(r.get('r')):r for r in sd}; cells={c.get('r'):c for c in root.iter(Q('c'))}
    for r,f in list(SALES.items())+[(14,NMWA_CAT)]:
        for col in COLS:
            c=cells[f'{col}{r}']; assert c.find(Q('f')) is None,(col,r); v=c.find(Q('v')); v.text=repr(round(float(v.text)*f,2))
    rr={26:N['raises']['Studio'],27:N['raises']['Downtown'],28:N['raises']['1899'],29:N['raises']['NMWA'],30:N['raises']['Studio'],31:N['raises']['Downtown'],32:N['raises']['1899'],33:N['raises']['NMWA']}
    for r,vals in rr.items():
        for col,v in zip(COLS,vals): cells[f'{col}{r}'].find(Q('v')).text=repr(round(float(v),2))
    S_LAB=cells['B37'].get('s'); S_NUM=cells['D37'].get('s'); S_HDR=cells['B17'].get('s')
    def newrow(r):
        el=etree.Element(Q('row')); el.set('r',str(r)); sd.insert(list(sd).index(rows[max(k for k in rows if k<r)])+1,el); rows[r]=el; return el
    def text(row,col,s,style):
        c=etree.SubElement(row,Q('c')); c.set('r',f"{col}{row.get('r')}"); c.set('t','inlineStr')
        if style: c.set('s',style)
        etree.SubElement(etree.SubElement(c,Q('is')),Q('t')).text=s
    def num(row,col,v):
        c=etree.SubElement(row,Q('c')); c.set('r',f"{col}{row.get('r')}")
        if S_NUM: c.set('s',S_NUM)
        etree.SubElement(c,Q('v')).text=repr(float(v))
    text(newrow(38),'B','2027 budget inputs (Ryan 12/11/2026): catering and events plan for the year, spread by the 2026 monthly shape',S_HDR)
    for cafe,(r,v) in CATER.items(): row=newrow(r); text(row,'B',f'Catering and events plan 2027: {cafe}',S_LAB); num(row,'D',v)
    text(newrow(42),'B','Menu price increase of Nov 23, 2026: effect on 2027 walk-in sales (lowers coffee and food COGS % by the same factor)',S_HDR)
    for cafe,(r,v) in PRICE.items(): row=newrow(r); text(row,'B',f'Menu price effect 2027: {cafe}',S_LAB); num(row,'D',v)
    def settext(ref,s):
        c=cells[ref]
        for ch in list(c): c.remove(ch)
        c.set('t','inlineStr'); etree.SubElement(etree.SubElement(c,Q('is')),Q('t')).text=s
    settext('B17','2027 people plan, final (Ryan 12/11/2026): chart +3 / +4.50 / +6, LM1 +8; leadership shifts 6.5 a week Jan to June, 8 from July; Hospitality 2 for half the team all year; inputs from _pipeline/planning/people_package_2027.py')
    root.find(Q('dimension')).set('ref','B2:Z45')
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf)
    tot=0
    for cafe in ('Studio','Downtown','1899'):
        name=f'Income Statement - {cafe}'; sfn=sheets[name]; rt=etree.fromstring(members[sfn]); ws=wb[name]; cs={c.get('r'):c for c in rt.iter(Q('c'))}
        def setf(ref,ftxt):
            c=cs[ref]; f=c.find(Q('f'))
            if f is None: f=etree.SubElement(c,Q('f'))
            for a in list(f.attrib): del f.attrib[a]
            f.text=ftxt; v=c.find(Q('v'))
            if v is not None: c.remove(v)
            if c.get('t') in ('str','e','b','s'): del c.attrib['t']
        for a,b in zip(IS27,IS26):
            assert str(ws[f'{a}30'].value).startswith(f'={b}30*'),(cafe,ws[f'{a}30'].value)
            setf(f'{a}30',f"IFERROR({b}30/SUM($S$30:$AD$30),1/12)*Projections!$D${CATER[cafe][0]}")
            for r in (37,39):
                old=str(ws[f'{a}{r}'].value); assert old.startswith(f'=$D${r}*'),(cafe,r,old)
                setf(f'{a}{r}',f"{old[1:]}/(1+Projections!$D${PRICE[cafe][0]})"); tot+=1
            tot+=1
        members[sfn]=etree.tostring(rt,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sfn)
    tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            zi=zipfile.ZipInfo(n,date_time=infos[n].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[n].external_attr; zo.writestr(zi,members[n])
    z2=zipfile.ZipFile(tmp); diff=[n for n in zin.namelist() if z2.read(n)!=zin.read(n)]; assert sorted(diff)==sorted(changed),(diff,changed)
    zin.close(); z2.close(); os.replace(tmp,model); print('patched',len(changed),'sheets, formula cells',tot)
if __name__=='__main__': main(sys.argv[1],sys.argv[2])
