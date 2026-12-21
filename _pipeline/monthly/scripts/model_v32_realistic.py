#!/usr/bin/env python3
"""Model v32 = realistic 2027 budget (Ryan 12/21/2026, later). usage: model_v32_realistic.py <model v32.xlsx (copy of v31)>
Replaces the v31 goal settings:
  Core labor   = hours x rate: Projections rows 63:66 hold monthly core gross wages by cafe from _pipeline/planning/core_labor_hours_2027.py
                 (2026 hours actually worked on each day's base date, plus schedule-template step-ups where sales move up a tier, at current rates
                 plus the pay plan raises). FOH row 48 = those wages less card tips (tip rate D68:D71 x walk-in sales). Rows 47:50 are no longer used.
  Training     = 1.5% of sales (D51).
  Cost of goods= Studio, Downtown, 1899 back to the v30 basis (2026 ratios, menu price increase taken out, Commissary price increases in): scale rows 58:60 = 1.
                 The 28.5% glide (rows 53:55) is kept only as the stretch reference. NMWA held at its 2026 January to November level (26.7%, row 56)."""
import sys,zipfile,os,json,warnings
from lxml import etree
import openpyxl
warnings.simplefilter('ignore')
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; Q=lambda t:'{%s}%s'%(NS,t)
ROOT=os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','..','..'))
COLS=['O','P','Q','R','S','T','U','V','W','X','Y','Z']; IS27=['AF','AG','AH','AI','AJ','AK','AL','AM','AN','AO','AP','AQ']
CAFES=['Studio','Downtown','1899','NMWA']; WROW={'Studio':63,'Downtown':64,'1899':65,'NMWA':66}; TROW={'Studio':68,'Downtown':69,'1899':70,'NMWA':71}
def main(model):
    HRS=json.load(open(ROOT+'/2027 Planning/core_labor_hours_2027.json')); LG=json.load(open(ROOT+'/2027 Planning/labor_gross_2026_2027.json'))
    TIP={c:round(LG[c]['2027'][0]['tiprate'],4) for c in CAFES}
    wb=openpyxl.load_workbook(model)
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels']); rid={x.get('Id'):x.get('Target') for x in rels}
    sheets={s.get('name'):'xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets'))}; changed=[]
    sf=sheets['Projections']; root=etree.fromstring(members[sf]); sd=root.find(Q('sheetData')); rows={int(r.get('r')):r for r in sd}; cells={c.get('r'):c for c in root.iter(Q('c'))}
    assert max(rows)==61,max(rows)
    S_LAB=cells['B39'].get('s'); S_NUM=cells['D43'].get('s'); S_HDR=cells['B38'].get('s')
    def settext(ref,s):
        c=cells[ref]
        for ch in list(c): c.remove(ch)
        c.set('t','inlineStr'); etree.SubElement(etree.SubElement(c,Q('is')),Q('t')).text=s
    def setnum(ref,v):
        c=cells[ref]
        for ch in list(c): c.remove(ch)
        if c.get('t'): del c.attrib['t']
        etree.SubElement(c,Q('v')).text=repr(float(v))
    def newrow(r): el=etree.SubElement(sd,Q('row')); el.set('r',str(r)); rows[r]=el; return el
    def text(row,col,s,style):
        c=etree.SubElement(row,Q('c')); c.set('r',f"{col}{row.get('r')}"); c.set('t','inlineStr')
        if style: c.set('s',style)
        etree.SubElement(etree.SubElement(c,Q('is')),Q('t')).text=s
    def num(row,col,v):
        c=etree.SubElement(row,Q('c')); c.set('r',f"{col}{row.get('r')}")
        if S_NUM: c.set('s',S_NUM)
        etree.SubElement(c,Q('v')).text=repr(float(v))
    settext('B46','2027 budget settings. v32 (Ryan 12/21/2026): realistic budget. Core labor is hours x rate (rows 63 to 71); rows 47 to 50 are NOT USED from v32; training 1.5% (D51)')
    setnum('D51',0.015)
    settext('B52','COGS: Studio, Downtown and 1899 are on the realistic basis from v32 (scale rows 58 to 60 = 1). Rows 53 to 55 are the 28.5% STRETCH reference only. NMWA (row 56) is held at its 2026 level')
    for col in COLS:
        setnum(f'{col}56',0.267)
        for r in (58,59,60): setnum(f'{col}{r}',1.0)
    text(newrow(62),'B','Core labor 2027, gross wages by month = hours x rate (2026 hours worked on each base day + template tier step-ups, current rates + pay plan raises): core_labor_hours_2027.py',S_HDR)
    for c in CAFES:
        row=newrow(WROW[c]); text(row,'B',f'Core gross wages: {c} ({sum(x["hours"] for x in HRS[c]["months"]):,.0f} hours at ${HRS[c]["rate"]:.2f} + raises)',S_LAB)
        for col,x in zip(COLS,HRS[c]['months']): num(row,col,round(x['wages'],2))
    text(newrow(67),'B','Card tips, % of walk-in sales (2026 actual). The books show FOH net of tips: FOH = core gross wages less tips',S_HDR)
    for c in CAFES: row=newrow(TROW[c]); text(row,'B',f'Card tip rate: {c}',S_LAB); num(row,'D',TIP[c])
    root.find(Q('dimension')).set('ref','B2:Z71')
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf); n=0
    for cafe in CAFES:
        name=f'Income Statement - {cafe}'; sfn=sheets[name]; rt=etree.fromstring(members[sfn]); ws=wb[name]; cs={c.get('r'):c for c in rt.iter(Q('c'))}
        for a in IS27:
            old=str(ws[f'{a}48'].value); assert 'Projections!$D$' in old,old
            c=cs[f'{a}48']; f=c.find(Q('f')); f.text=f"INDEX(Projections!$O${WROW[cafe]}:$Z${WROW[cafe]},MATCH({a}14,Projections!$O$4:$Z$4,0))-Projections!$D${TROW[cafe]}*({a}35-{a}30)"
            v=c.find(Q('v'))
            if v is not None: c.remove(v)
            n+=1
        members[sfn]=etree.tostring(rt,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sfn)
    tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for nm in zin.namelist():
            zi=zipfile.ZipInfo(nm,date_time=infos[nm].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[nm].external_attr; zo.writestr(zi,members[nm])
    z2=zipfile.ZipFile(tmp); diff=[x for x in zin.namelist() if z2.read(x)!=zin.read(x)]; assert sorted(diff)==sorted(changed),(diff,changed)
    zin.close(); z2.close(); os.replace(tmp,model); print('patched',len(changed),'sheets, FOH cells',n,'tips',TIP)
if __name__=='__main__': main(sys.argv[1])
