#!/usr/bin/env python3
"""Model v24 (Ryan 12/11/2026): final 2027 people plan. usage: model_v24_plan.py <model v24.xlsx (copy of v23)> "2027 Planning/package_2027_numbers.json"
Rewrites the values in Projections rows 20-33 (leadership shift pay and raises on floor hours, incl. Hospitality 2) with the final plan.
Hold and Release rows now carry the same plan, so the D18 switch no longer changes anything (kept so formulas stay intact)."""
import sys,zipfile,os,re,json
from lxml import etree
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; Q=lambda t:'{%s}%s'%(NS,t)
COLS=['O','P','Q','R','S','T','U','V','W','X','Y','Z']
def main(model,pkg):
    N=json.load(open(pkg))['cases']['a']
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels']); rid={x.get('Id'):x.get('Target') for x in rels}
    sf=[ 'xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets')) if s.get('name')=='Projections'][0]
    root=etree.fromstring(members[sf]); cells={c.get('r'):c for c in root.iter(Q('c'))}
    rows={20:N['lead']['Studio'],21:N['lead']['Downtown'],22:N['lead']['1899'],23:N['lead']['Studio'],24:N['lead']['Downtown'],25:N['lead']['1899'],
          26:N['raises']['Studio'],27:N['raises']['Downtown'],28:N['raises']['1899'],29:N['raises']['NMWA'],30:N['raises']['Studio'],31:N['raises']['Downtown'],32:N['raises']['1899'],33:N['raises']['NMWA']}
    for r,vals in rows.items():
        for col,v in zip(COLS,vals): cells[f'{col}{r}'].find(Q('v')).text=repr(round(float(v),2))
    def settext(ref,s):
        c=cells[ref]
        for ch in list(c): c.remove(ch)
        c.set('t','inlineStr'); etree.SubElement(etree.SubElement(c,Q('is')),Q('t')).text=s
    settext('B17','2027 people plan, final (Ryan 12/11/2026): chart +3 / +4.50 / +6, LM1 +8; leadership shifts 6.5 a week Jan to June, 8 from July; Hospitality 2 for half the team from July; inputs from _pipeline/planning/people_package_2027.py')
    settext('B18','Case switch (kept for the formulas): both cases now carry the final plan, so 1 and 2 give the same result')
    cells['D18'].find(Q('v')).text='1.0'
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
    tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            zi=zipfile.ZipInfo(n,date_time=infos[n].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[n].external_attr; zo.writestr(zi,members[n])
    z2=zipfile.ZipFile(tmp); diff=[n for n in zin.namelist() if z2.read(n)!=zin.read(n)]; assert diff==[sf],diff
    zin.close(); z2.close(); os.replace(tmp,model); print('patched',sf)
if __name__=='__main__': main(sys.argv[1],sys.argv[2])
