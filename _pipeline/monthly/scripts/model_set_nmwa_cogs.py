#!/usr/bin/env python3
"""NMWA cost of goods for 2027 (Ryan 12/21/2026): 35% of walk-in (core) sales, catering cost flat at its 2026 % of catering sales.
usage: model_set_nmwa_cogs.py <model.xlsx (copy at the new version)> <recalculated copy of the previous version> [core_pct=0.35]
Writes the blended monthly goal (% of total sales) to Projections!O56:Z56; the NMWA scale row 61 turns it into the COGS lines."""
import sys,zipfile,os,warnings,openpyxl
from lxml import etree
warnings.simplefilter('ignore')
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; Q=lambda t:'{%s}%s'%(NS,t)
def main(model,rc,core=0.35):
    ws=openpyxl.load_workbook(rc,data_only=True)['Income Statement - NMWA']; g=lambda r,a,b:[float(ws.cell(r,k).value or 0) for k in range(a,b)]
    cat=sum(g(41,19,31))/sum(g(30,19,31)); S=g(35,32,44); C=g(30,32,44); goal=[(core*(s-c)+cat*c)/s for s,c in zip(S,C)]
    zin=zipfile.ZipFile(model); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels']); rid={x.get('Id'):x.get('Target') for x in rels}
    sf=['xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(Q('sheets')) if s.get('name')=='Projections'][0]
    root=etree.fromstring(members[sf]); cells={c.get('r'):c for c in root.iter(Q('c'))}
    for col,x in zip('OPQRSTUVWXYZ',goal): cells[f'{col}56'].find(Q('v')).text=repr(round(x,5))
    b=cells['B56']
    for ch in list(b): b.remove(ch)
    b.set('t','inlineStr'); etree.SubElement(etree.SubElement(b,Q('is')),Q('t')).text=f'COGS: NMWA, % of total sales = {100*core:.0f}% of walk-in sales + {100*cat:.1f}% of catering sales (catering at its 2026 rate; Ryan 12/21/2026)'
    members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); tmp=model+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            zi=zipfile.ZipInfo(n,date_time=infos[n].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[n].external_attr; zo.writestr(zi,members[n])
    zin.close(); os.replace(tmp,model); print('catering rate',round(cat,4),'year COGS',round(sum(x*s for x,s in zip(goal,S))),'=',round(100*sum(x*s for x,s in zip(goal,S))/sum(S),1),'%')
if __name__=='__main__': main(sys.argv[1],sys.argv[2],float(sys.argv[3]) if len(sys.argv)>3 else 0.35)
