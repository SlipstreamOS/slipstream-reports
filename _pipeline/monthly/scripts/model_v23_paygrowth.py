#!/usr/bin/env python3
"""Model v23 (Ryan 12/8/2026): shareable version of the 2027 people package.
usage: model_v23_paygrowth.py <model v23.xlsx (a copy of v22)> <pay growth, e.g. 0.046>
- Assumptions row 6: 'Annual pay growth, Central salaries' (blue input). Replaces 3% inflation on Central labor row 21.
- Central row 21 AF:AQ = $E$21*(1+Assumptions!$C$6)^(year-2026). No named salary detail.
- Projections rows 34 and 35 (named raises) cleared; row 17 and 18 labels carry no names."""
import sys,zipfile,os,re,copy
from lxml import etree
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
Q=lambda t:'{%s}%s'%(NS,t)
ISCOLS=['AF','AG','AH','AI','AJ','AK','AL','AM','AN','AO','AP','AQ']
def main(model,g):
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels'])
    rid={x.get('Id'):x.get('Target') for x in rels}
    sheets={s.get('name'):'xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets'))}
    changed=[]
    def settext(c,s):
        for ch in list(c): c.remove(ch)
        c.set('t','inlineStr'); etree.SubElement(etree.SubElement(c,Q('is')),Q('t')).text=s
    # Assumptions row 6
    sf=sheets['Assumptions']; root=etree.fromstring(members[sf]); sd=root.find(Q('sheetData')); rows={int(r.get('r')):r for r in sd}
    r4={re.match(r'[A-Z]+',c.get('r')).group(0):c for c in rows[4]}
    if 6 in rows: row=rows[6]; [row.remove(c) for c in list(row)]
    else:
        row=etree.Element(Q('row')); row.set('r','6'); sd.insert(list(sd).index(rows[5])+1,row)
    b=etree.SubElement(row,Q('c')); b.set('r','B6'); (r4['B'].get('s') and b.set('s',r4['B'].get('s'))); settext(b,'Annual pay growth, Central salaries (2027: 5% raises, phased in during the year)')
    c=etree.SubElement(row,Q('c')); c.set('r','C6'); (r4['C'].get('s') and c.set('s',r4['C'].get('s'))); etree.SubElement(c,Q('v')).text=repr(float(g))
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf)
    # Projections
    sf=sheets['Projections']; root=etree.fromstring(members[sf]); sd=root.find(Q('sheetData')); rows={int(r.get('r')):r for r in sd}
    for r in (34,35):
        for c in list(rows[r]): rows[r].remove(c)
    for c in rows[17]:
        if c.get('r')=='B17': settext(c,'2027 people package (Ryan 12/8/2026): chart +3 / +4.50 / +6, LM1 +8; leadership shifts 6.5 a week; inputs from _pipeline/planning/people_package_2027.py')
    for c in rows[18]:
        if c.get('r')=='B18': settext(c,'Case for July to December: 1 = Hold (6.5 leadership shifts a week), 2 = Release (9 a week, two LM1 promotions in July)')
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf)
    # Central row 21
    sf=sheets['Income Statement - Central']; root=etree.fromstring(members[sf]); cells={c.get('r'):c for c in root.iter(Q('c'))}
    for col in ISCOLS:
        c=cells[f'{col}21']; f=c.find(Q('f')); assert f is not None and 'Projections!$O$34' in f.text,(col,f.text)
        for a in list(f.attrib): del f.attrib[a]
        f.text=f"$E$21*(1+Assumptions!$C$6)^(YEAR({col}14)-2026)"; v=c.find(Q('v'))
        if v is not None: c.remove(v)
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf)
    tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            zi=zipfile.ZipInfo(n,date_time=infos[n].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[n].external_attr
            zo.writestr(zi,members[n])
    z2=zipfile.ZipFile(tmp); diff=[n for n in zin.namelist() if z2.read(n)!=zin.read(n)]; assert sorted(diff)==sorted(set(changed)),(diff,changed)
    zin.close(); z2.close(); os.replace(tmp,model); print('patched',sorted(changed))
if __name__=='__main__': main(sys.argv[1],sys.argv[2])
