#!/usr/bin/env python3
"""Model v22: put the 2027 people package into the model (XML patch, no openpyxl save).
usage: model_v22_package.py <model v22.xlsx (a copy of v21)> "2027 Planning/package_2027_numbers.json"
Projections tab, new block rows 17-37 (2027 months in O:Z, same header as row 4):
  D18 case switch (1 = Hold, 2 = Release) | 20-22 leadership shift pay, Hold (Studio, Downtown, 1899) | 23-25 same, Release
  26-29 raises on floor hours, Hold (Studio, Downtown, 1899, NMWA) | 30-33 same, Release
  34 Mo raise | 35 Ines raise | 36 health care, employer share (Downtown) | D37 employer payroll tax on the package
Income statement tabs, columns AF:AQ (2027):
  Shared Mgmt Labor (Studio 100, Downtown 102, 1899 101) = leadership shift pay for the chosen case (replaces 4% of sales)
  FOH Labor row 48 = existing formula + raises on floor hours | Payroll Tax row 51 = existing + D37 x (leadership pay + raises)
  Downtown Health Insurance row 52 = Projections row 36 | Central row 21 = existing + Mo and Ines raises"""
import sys,zipfile,os,re,json,warnings
from lxml import etree
import openpyxl
warnings.simplefilter('ignore')
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
Q=lambda t:'{%s}%s'%(NS,t)
COLS=['O','P','Q','R','S','T','U','V','W','X','Y','Z']; ISCOLS=['AF','AG','AH','AI','AJ','AK','AL','AM','AN','AO','AP','AQ']
MGMT={'Studio':100,'Downtown':102,'1899':101}; LEAD={'Studio':(20,23),'Downtown':(21,24),'1899':(22,25)}; RAIS={'Studio':(26,30),'Downtown':(27,31),'1899':(28,32),'NMWA':(29,33)}
def idx(r,col): return f"INDEX(Projections!$O${r}:$Z${r},MATCH({col}14,Projections!$O$4:$Z$4,0))"
def pk(pair,col): return f"CHOOSE(Projections!$D$18,{idx(pair[0],col)},{idx(pair[1],col)})"
def main(model,pkg):
    N=json.load(open(pkg)); A,B=N['cases']['a'],N['cases']['b']
    wb=openpyxl.load_workbook(model)   # read only: per-cell formula text (shared formulas translated)
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels'])
    rid={x.get('Id'):x.get('Target') for x in rels}
    sheets={s.get('name'):'xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets'))}
    changed=[]
    # ---- Projections block
    sf=sheets['Projections']; root=etree.fromstring(members[sf]); sd=root.find(Q('sheetData'))
    rows={int(r.get('r')):r for r in sd}
    r5={re.match(r'[A-Z]+',c.get('r')).group(0):c for c in rows[5]}; r4={re.match(r'[A-Z]+',c.get('r')).group(0):c for c in rows[4]}; r2={re.match(r'[A-Z]+',c.get('r')).group(0):c for c in rows[2]}
    S_LAB=r5['B'].get('s'); S_NUM=r5['N'].get('s'); S_DATE=r4['N'].get('s'); S_HDR=r2['B'].get('s')
    def getrow(r):
        if r in rows:
            for c in list(rows[r]): rows[r].remove(c)
            return rows[r]
        el=etree.Element(Q('row')); el.set('r',str(r)); after=[k for k in rows if k<r]
        if after: sd.insert(list(sd).index(rows[max(after)])+1,el)
        else: sd.insert(0,el)
        rows[r]=el; return el
    def text(row,col,s,style): c=etree.SubElement(row,Q('c')); c.set('r',f"{col}{row.get('r')}"); c.set('t','inlineStr'); c.set('s',style); etree.SubElement(etree.SubElement(c,Q('is')),Q('t')).text=s
    def num(row,col,v,style=None): c=etree.SubElement(row,Q('c')); c.set('r',f"{col}{row.get('r')}"); c.set('s',style or S_NUM); etree.SubElement(c,Q('v')).text=repr(float(v))
    def line(r,label,vals):
        row=getrow(r); text(row,'B',label,S_LAB)
        for col,v in zip(COLS,vals): num(row,col,round(v,2))
        row.set('spans','2:26')
    row=getrow(17); text(row,'B','2027 people package (v22, Ryan 12/8/2026): chart +3 / +4.50 / +6, LM1 +8; leadership shifts 6.5 a week; inputs from _pipeline/planning/people_package_2027.py',S_HDR)
    row=getrow(18); text(row,'B','Case for July to December: 1 = Hold (6.5 shifts, Colin and Eli stay ALL3), 2 = Release (9 shifts, Colin and Eli LM1 in July)',S_LAB); num(row,'D',1)
    row=getrow(19); text(row,'B','Package lines, 2027 by month',S_LAB)
    serial={c:r4[c].find(Q('v')).text for c in COLS}
    for col in COLS: c=etree.SubElement(row,Q('c')); c.set('r',f'{col}19'); c.set('s',S_DATE); etree.SubElement(c,Q('v')).text=serial[col]
    for cafe,(h,rl) in LEAD.items():
        line(h,f'Leadership shift pay, Hold: {cafe}',A['lead'][cafe]); line(rl,f'Leadership shift pay, Release: {cafe}',B['lead'][cafe])
    for cafe,(h,rl) in RAIS.items():
        line(h,f'Raises on floor hours, Hold: {cafe}',A['raises'][cafe]); line(rl,f'Raises on floor hours, Release: {cafe}',B['raises'][cafe])
    line(34,'Mo: 5% raise from mid-January (on $77,000)',N['mo']['monthly']); line(35,'Ines: 5% raise from June 1 (on $57,000)',N['ines']['monthly'])
    line(36,'Health care, employer share at 35% with Claire added (current premiums), booked at Downtown',N['health_monthly'])
    row=getrow(37); text(row,'B','Employer payroll tax on leadership pay and raises (ADP 2026 actual)',S_LAB); num(row,'D',N['tax'])
    for r in sorted(rows):   # keep rows in order
        pass
    root.find(Q('dimension')).set('ref','B2:Z37')
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf)
    # ---- income statement formulas
    def patch(sheet,edits):
        sfn=sheets[sheet]; rt=etree.fromstring(members[sfn]); ws=wb[sheet]; n=0
        cells={c.get('r'):c for c in rt.iter(Q('c'))}
        for (row,fn) in edits:
            for col in ISCOLS:
                ref=f'{col}{row}'; c=cells[ref]; old=ws[ref].value; assert isinstance(old,str) and old.startswith('='),(sheet,ref,old)
                f=c.find(Q('f'))
                if f is None: f=etree.SubElement(c,Q('f'))
                for a in list(f.attrib): del f.attrib[a]
                f.text=fn(old[1:],col); v=c.find(Q('v'))
                if v is not None: c.remove(v)
                if c.get('t') in ('str','e','b','s'): del c.attrib['t']
                n+=1
        members[sfn]=etree.tostring(rt,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sfn); return n
    tot=0
    for cafe in ('Studio','Downtown','1899','NMWA'):
        ed=[(48,lambda old,col,cafe=cafe: f"{old}+{pk(RAIS[cafe],col)}")]
        if cafe in MGMT:
            ed.append((MGMT[cafe],lambda old,col,cafe=cafe: pk(LEAD[cafe],col)))
            ed.append((51,lambda old,col,cafe=cafe: f"{old}+Projections!$D$37*({col}{MGMT[cafe]}+{pk(RAIS[cafe],col)})"))
        else: ed.append((51,lambda old,col,cafe=cafe: f"{old}+Projections!$D$37*{pk(RAIS[cafe],col)}"))
        if cafe=='Downtown': ed.append((52,lambda old,col: idx(36,col)))
        tot+=patch(f'Income Statement - {cafe}',ed)
    tot+=patch('Income Statement - Central',[(21,lambda old,col: f"{old}+{idx(34,col)}+{idx(35,col)}")])
    # force full recalc on load
    cp=wbx.find(Q('calcPr'))
    if cp is None: cp=etree.SubElement(wbx,Q('calcPr'))
    if cp.get('fullCalcOnLoad')!='1':
        cp.set('fullCalcOnLoad','1'); members['xl/workbook.xml']=etree.tostring(wbx,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append('xl/workbook.xml')
    tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            zi=zipfile.ZipInfo(n,date_time=infos[n].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[n].external_attr
            zo.writestr(zi,members[n])
    z2=zipfile.ZipFile(tmp); diff=[n for n in zin.namelist() if z2.read(n)!=zin.read(n)]; assert sorted(diff)==sorted(set(changed)),(diff,changed)
    zin.close(); z2.close(); os.replace(tmp,model); print('patched',sorted(set(changed)),'formula cells',tot)
if __name__=='__main__': main(sys.argv[1],sys.argv[2])
