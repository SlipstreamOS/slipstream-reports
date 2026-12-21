#!/usr/bin/env python3
"""Commissary 2027 at a realistic small loss (Ryan 12/21/2026: a $5K to $10K loss for the year is more realistic than breakeven).
usage: model_set_commissary_2027.py <model.xlsx (copy at the new version)> <recalculated copy of the previous version> [target NI = -7500]
Lowers the food sales share (D21) so 2027 revenue falls by the gap, and scales the cost drivers (D27, D28, D29, D35, D41) up by the same factor
so cost dollars do not move: the change is price realised, not volume. Cafe food cost is not changed."""
import sys,zipfile,os,warnings,openpyxl
from lxml import etree
warnings.simplefilter('ignore')
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; Q=lambda t:'{%s}%s'%(NS,t)
model,rc=sys.argv[1],sys.argv[2]; target=float(sys.argv[3]) if len(sys.argv)>3 else -7500.0
ws=openpyxl.load_workbook(rc,data_only=True)['Income Statement - Commissary']; g=lambda r: sum(float(ws.cell(r,k).value or 0) for k in range(32,44)); D=lambda r: float(ws.cell(r,4).value)
ni,food,rev=g(45),g(21),g(25); cut=ni-target; f=rev/(rev-cut); new={21:D(21)*(food-cut)/food}
for r in (27,28,29,35,41): new[r]=D(r)*f
zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels']); rid={x.get('Id'):x.get('Target') for x in rels}
sf=['xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets')) if s.get('name')=='Income Statement - Commissary'][0]
root=etree.fromstring(members[sf]); cells={c.get('r'):c for c in root.iter(Q('c'))}
for r,v in new.items():
    c=cells[f'D{r}']; assert c.find(Q('f')) is None; c.find(Q('v')).text=repr(round(v,6))
members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); tmp=model+'.tmp'
with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
    for nm in zin.namelist():
        zi=zipfile.ZipInfo(nm,date_time=infos[nm].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[nm].external_attr; zo.writestr(zi,members[nm])
zin.close(); os.replace(tmp,model); print('revenue cut',round(cut),'new drivers',{k:round(v,4) for k,v in new.items()})
