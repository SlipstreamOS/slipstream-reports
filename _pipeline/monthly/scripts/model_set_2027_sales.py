#!/usr/bin/env python3
"""Set the model's 2027 walk-in sales (Projections!O5:Z8) from the projections workbook's 2027 tabs.
usage: model_set_2027_sales.py <model.xlsx (already a copy at the new version)> <recalculated projections workbook.xlsx>
Rows: 5 Studio, 6 Downtown, 7 1899, 8 NMWA. Values come from each '<Cafe> 2027' tab's monthly summary (R7:R18)."""
import sys,zipfile,os,warnings
from lxml import etree
import openpyxl
warnings.simplefilter('ignore')
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; Q=lambda t:'{%s}%s'%(NS,t)
COLS=['O','P','Q','R','S','T','U','V','W','X','Y','Z']
def main(model,proj):
    pw=openpyxl.load_workbook(proj,data_only=True); vals={}
    for cafe,row in (('Studio',5),('Downtown',6),('1899',7),('NMWA',8)):
        v=[float(pw[f'{cafe} 2027'].cell(r,18).value or 0) for r in range(7,19)]; assert min(v)>0,(cafe,v); vals[row]=v
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels']); rid={x.get('Id'):x.get('Target') for x in rels}
    sf=['xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets')) if s.get('name')=='Projections'][0]
    root=etree.fromstring(members[sf]); cells={c.get('r'):c for c in root.iter(Q('c'))}
    for row,v in vals.items():
        for col,x in zip(COLS,v):
            c=cells[f'{col}{row}']; assert c.find(Q('f')) is None; c.find(Q('v')).text=repr(round(x,2))
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            zi=zipfile.ZipInfo(n,date_time=infos[n].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[n].external_attr; zo.writestr(zi,members[n])
    zin.close(); os.replace(tmp,model); print({r:round(sum(v)) for r,v in vals.items()})
if __name__=='__main__': main(sys.argv[1],sys.argv[2])
