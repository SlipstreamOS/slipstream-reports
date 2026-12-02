"""Feed 2027 walk-in sales in the model from the projections workbook (XML patch, no openpyxl save).
- Projections tab: adds/updates 2027 month columns O:Z (row 4 dates, rows 5-8 Studio, Downtown, 1899, NMWA).
- Income Statement tabs for the four cafes: row 35, columns AF:AQ (Jan-Dec 2027) becomes
  =INDEX(Projections!$O$r:$Z$r, MATCH(AF14, Projections!$O$4:$Z$4, 0)) + AF30   (walk-in from projections + catering line)
usage: model_2027_from_projections.py <model.xlsx> <recalculated projections.xlsx>
"""
import sys, zipfile, os, re, datetime, calendar, warnings
from lxml import etree
import openpyxl
warnings.simplefilter('ignore')
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
Q=lambda t:'{%s}%s'%(NS,t)
COLS=['O','P','Q','R','S','T','U','V','W','X','Y','Z']; ISCOLS=['AF','AG','AH','AI','AJ','AK','AL','AM','AN','AO','AP','AQ']
ROWS={'Studio':5,'Downtown':6,'1899':7,'NMWA':8}
NMWA_CATERING=[9000,9000,9000,9000,9000,500,500,500,9000,9000,9000,500]
FLOORS={}  # cafe -> minimum monthly FOH labor $ (set from argv[3] json)
def main(model, proj):
    pw=openpyxl.load_workbook(proj,data_only=True)
    vals={c:[round(float(pw[f'{c} 2027'].cell(6+m,18).value),2) for m in range(1,13)] for c in ROWS}
    serial=lambda m:(datetime.date(2027,m,calendar.monthrange(2027,m)[1])-datetime.date(1899,12,30)).days
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels'])
    rid={x.get('Id'):x.get('Target') for x in rels}
    sheets={s.get('name'):'xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets'))}
    changed=[]
    # Projections tab
    sf=sheets['Projections']; root=etree.fromstring(members[sf])
    for row in root.find(Q('sheetData')):
        r=int(row.get('r'))
        if r not in (4,5,6,7,8): continue
        cells={re.match(r'[A-Z]+',c.get('r')).group(0):c for c in row}
        style=cells['N'].get('s')
        cafe=next((k for k,v in ROWS.items() if v==r),None)
        for i,col in enumerate(COLS):
            c=cells.get(col)
            if c is None:
                c=etree.SubElement(row,Q('c')); c.set('r',f'{col}{r}'); c.set('s',style)
            for ch in list(c): c.remove(ch)
            etree.SubElement(c,Q('v')).text=str(serial(i+1)) if r==4 else repr(vals[cafe][i])
        row.set('spans','2:26')
    root.find(Q('dimension')).set('ref','B2:Z14')
    # NMWA catering 2027 (row 14) and its date header (row 10): Ryan 12/2: $500 a month plus $8,500 NMWA Nights except Jun, Jul, Aug, Dec
    for row in root.find(Q('sheetData')):
        r=int(row.get('r'))
        if r not in (10,14): continue
        cells={re.match(r'[A-Z]+',c.get('r')).group(0):c for c in row}
        for i,col in enumerate(COLS):
            c=cells.get(col)
            if c is None:
                c=etree.SubElement(row,Q('c')); c.set('r',f'{col}{r}'); c.set('s',cells['N'].get('s'))
            for ch in list(c): c.remove(ch)
            etree.SubElement(c,Q('v')).text=str(serial(i+1)) if r==10 else repr(float(NMWA_CATERING[i]))
        row.set('spans','2:26')
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf)
    # Income statement tabs
    for cafe,r in ROWS.items():
        sf=sheets[f'Income Statement - {cafe}']; root=etree.fromstring(members[sf]); n=0
        for c in root.iter(Q('c')):
            m=re.match(r'([A-Z]+)35$',c.get('r'))
            if m and m.group(1) in ISCOLS:
                col=m.group(1); f=c.find(Q('f')); assert f is not None,c.get('r')
                for a in list(f.attrib): del f.attrib[a]
                f.text=f"INDEX(Projections!$O${r}:$Z${r},MATCH({col}14,Projections!$O$4:$Z$4,0))+{col}30"; n+=1
            m=re.match(r'([A-Z]+)(30|48)$',c.get('r'))
            if m and m.group(1) in ISCOLS:
                col=m.group(1); f=c.find(Q('f')); assert f is not None,c.get('r')
                if m.group(2)=='30' and cafe=='NMWA':
                    for a in list(f.attrib): del f.attrib[a]
                    f.text=f"INDEX(Projections!$O$14:$Z$14,MATCH({col}14,Projections!$O$4:$Z$4,0))"
                if m.group(2)=='48' and cafe in FLOORS:
                    for a in list(f.attrib): del f.attrib[a]
                    f.text=f"MAX($D$48*{col}35,$E$48)"
            if c.get('r')=='AD48' and cafe in FLOORS:
                f=c.find(Q('f'))
                if f.text.endswith('$D$48*AD35)'): f.text=f.text[:-len('$D$48*AD35)')]+'MAX($D$48*AD35,$E$48))'
            if c.get('r')=='D48' and cafe in FLOORS: d48=c
        if cafe in FLOORS:
            row=d48.getparent(); e=next((x for x in row if x.get('r')=='E48'),None)
            if e is None:
                e=etree.Element(Q('c')); e.set('r','E48'); row.insert(list(row).index(d48)+1,e)
            for ch in list(e): e.remove(ch)
            if 't' in e.attrib: del e.attrib['t']
            e.set('s',d48.get('s')); etree.SubElement(e,Q('v')).text=repr(float(FLOORS[cafe]))
        assert n==12,(cafe,n)
        members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf)
    tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            zi=zipfile.ZipInfo(n,date_time=infos[n].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[n].external_attr
            zo.writestr(zi,members[n])
    z2=zipfile.ZipFile(tmp); diff=[n for n in zin.namelist() if z2.read(n)!=zin.read(n)]; assert sorted(diff)==sorted(changed),diff
    zin.close(); z2.close(); os.replace(tmp,model); print('patched',len(changed),'sheets'); print({k:round(sum(v)) for k,v in vals.items()})
if __name__=='__main__':
    import json
    if len(sys.argv)>3: FLOORS.update(json.loads(sys.argv[3]))
    main(sys.argv[1],sys.argv[2])
