#!/usr/bin/env python3
"""Set the model's 2027 health care line (Projections row 36, O:Z, and its label) from 2027 Planning/package_2027_numbers.json.
usage: model_set_health_2027.py <model.xlsx (already a copy at the new version)> "<label for B36>" """
import sys,zipfile,os,json
from lxml import etree
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; Q=lambda t:'{%s}%s'%(NS,t)
ROOT=os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','..','..'))
def main(model,label):
    hm=json.load(open(ROOT+'/2027 Planning/package_2027_numbers.json'))['health_monthly']; assert len(hm)==12
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels']); rid={x.get('Id'):x.get('Target') for x in rels}
    sf=['xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets')) if s.get('name')=='Projections'][0]
    root=etree.fromstring(members[sf]); cells={c.get('r'):c for c in root.iter(Q('c'))}
    for col,x in zip('OPQRSTUVWXYZ',hm):
        c=cells[f'{col}36']; assert c.find(Q('f')) is None; c.find(Q('v')).text=repr(round(x,2))
    b=cells['B36']
    for ch in list(b): b.remove(ch)
    b.set('t','inlineStr'); t=etree.SubElement(etree.SubElement(b,Q('is')),Q('t')); t.text=label
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            zi=zipfile.ZipInfo(n,date_time=infos[n].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[n].external_attr; zo.writestr(zi,members[n])
    zin.close(); os.replace(tmp,model); print('row 36 monthly',round(hm[0],2),'year',round(sum(hm)))
if __name__=='__main__': main(sys.argv[1],sys.argv[2])
