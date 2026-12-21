#!/usr/bin/env python3
"""1899 management fee is fixed at $5,000 a month (Ryan 12/21/2026): remove the inflation growth from Cafe Mgmt row 19 in projection columns.
usage: model_fix_mgmt_fee.py <model.xlsx (copy at the new version)>"""
import sys,zipfile,os
from lxml import etree
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; Q=lambda t:'{%s}%s'%(NS,t)
model=sys.argv[1]; zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels']); rid={x.get('Id'):x.get('Target') for x in rels}
sf=['xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets')) if s.get('name')=='Income Statement - Cafe Mgmt'][0]
root=etree.fromstring(members[sf]); n=0
for row in root.iter(Q('row')):
    if row.get('r')!='19': continue
    for c in row:
        f=c.find(Q('f'))
        if f is not None and f.text and 'Assumptions!$C$4' in f.text and f.text.startswith('$E$19*'):
            f.text='$E$19'; v=c.find(Q('v'))
            if v is not None: c.remove(v)
            n+=1
assert n>=12,n
members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); tmp=model+'.tmp'
with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
    for nm in zin.namelist():
        zi=zipfile.ZipInfo(nm,date_time=infos[nm].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[nm].external_attr; zo.writestr(zi,members[nm])
zin.close(); os.replace(tmp,model); print('fee cells fixed',n)
