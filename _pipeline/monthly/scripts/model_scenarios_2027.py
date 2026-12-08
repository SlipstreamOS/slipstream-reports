#!/usr/bin/env python3
"""Run 2027 scenarios through the model without touching the real file: temp copies with the case switch and a sales factor,
recalculated with LibreOffice. usage: model_scenarios_2027.py <version> -> 2027 Planning/model_v<ver>_scenarios.json"""
import sys,os,zipfile,re,subprocess,json,warnings,shutil
from lxml import etree
import openpyxl
from openpyxl.utils import column_index_from_string as ci
warnings.simplefilter('ignore')
V=sys.argv[1]; H=os.path.expanduser('~'); ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..','..'))
NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
src=os.path.join(ROOT,f'Slipstream Consolidated Model 2026 v{V}.xlsx')
def run(tag,case=None,factor=1.0):
    zin=zipfile.ZipFile(src); wbx=etree.fromstring(zin.read('xl/workbook.xml')); rels=etree.fromstring(zin.read('xl/_rels/workbook.xml.rels'))
    rid={x.get('Id'):x.get('Target') for x in rels}
    proj=[ 'xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','') for s in wbx.find(NS+'sheets') if s.get('name')=='Projections'][0]
    d=os.path.join(H,'scen_in'); o=os.path.join(H,'scen'); os.makedirs(d,exist_ok=True); os.makedirs(o,exist_ok=True)
    tmp=os.path.join(d,f'{tag}.xlsx')
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            b=zin.read(n)
            if re.match(r'xl/worksheets/sheet\d+\.xml$',n):
                t=etree.fromstring(b)
                if n==proj:
                    for c in t.iter(NS+'c'):
                        m=re.match(r'([A-Z]+)(\d+)$',c.get('r')); col,row=m.group(1),int(m.group(2))
                        if case and c.get('r')=='D18': c.find(NS+'v').text=str(float(case))
                        if factor!=1.0 and row in (5,6,7,8) and ci('O')<=ci(col)<=ci('Z'): v=c.find(NS+'v'); v.text=repr(float(v.text)*factor)
                for c in t.iter(NS+'c'):
                    if c.find(NS+'f') is not None:
                        v=c.find(NS+'v')
                        if v is not None: c.remove(v)
                        if c.get('t') in ('str','e','b'): del c.attrib['t']
                b=etree.tostring(t,xml_declaration=True,encoding='UTF-8',standalone=True)
            zo.writestr(n,b)
    out=os.path.join(o,f'{tag}.xlsx')
    if os.path.exists(out): os.remove(out)
    subprocess.run(['soffice','--headless','--calc','--convert-to','xlsx','--outdir',o,tmp],check=True,capture_output=True)
    wb=openpyxl.load_workbook(out,data_only=True); C=wb['Consolidated']; g=lambda ws,ref: float(ws[ref].value or 0)
    months=lambda ws,r: [float(ws.cell(r,c).value or 0) for c in range(ci('AF'),ci('AQ')+1)]
    res=dict(ni_2026=g(C,'AS106'),ni_2027=g(C,'AT106'),cafes=g(C,'AT96'),commissary=g(C,'AT100'),srp=g(C,'AT101'),cafe_mgmt=g(C,'AT102'),central=g(C,'AT103'),
             labor=g(C,'AT53'),sales=g(C,'AT35'),cogs=g(C,'AT43'))
    MG={'Studio':(100,101),'Downtown':(102,103),'1899':(101,102),'NMWA':(100,101)}
    for cafe,(mg,tr) in MG.items():
        ws=wb['Income Statement - '+cafe]
        res[cafe]=dict(sales=g(ws,'AT35'),catering=g(ws,'AT30'),foh=g(ws,'AT48'),lead=g(ws,f'AT{mg}'),training=g(ws,f'AT{tr}'),tax=g(ws,'AT51'),health=g(ws,'AT52'),labor=g(ws,'AT53'),ni=g(ws,'AT96'),
                       noi=g(ws,'AT89'),sales_m=months(ws,35),cogs=g(ws,'AT43'),sales26=g(ws,'AS35'),foh26=g(ws,'AS48'),lead26=g(ws,f'AS{mg}'),training26=g(ws,f'AS{tr}'),labor26=g(ws,'AS53'))
    res['incentive']=g(wb['Income Statement - Cafe Mgmt'],'AT20'); res['central_labor']=g(wb['Income Statement - Central'],'AT24')
    P=wb['Projections']; res['walkin26']=sum(float(P.cell(r,c).value or 0) for r in (5,6,7,8) for c in range(ci('C'),ci('N')+1)); res['walkin27']=sum(float(P.cell(r,c).value or 0) for r in (5,6,7,8) for c in range(ci('O'),ci('Z')+1))
    return res
if __name__=='__main__':
    out={}
    if V=='21': out['v21']=run('v21')
    else:
        base=run('a',1); f=1.04*1220000/base['walkin27']   # 2026 walk-in $1.220M (Projections v1.14); the model's own 2026 row misses 1899 before April
        out=dict(a=base,b=run('b',2),a_4pct=run('a4',1,f),b_4pct=run('b4',2,f),factor=f)
    json.dump(out,open(os.path.join(ROOT,'2027 Planning',f'model_v{V}_scenarios.json'),'w'),indent=1)
    for k,v in out.items():
        if isinstance(v,dict): print(k,'NI27 %.0f | cafes %.0f comm %.0f srp %.0f mgmt %.0f central %.0f | labor %.0f sales %.0f walkin27 %.0f'%(v['ni_2027'],v['cafes'],v['commissary'],v['srp'],v['cafe_mgmt'],v['central'],v['labor'],v['sales'],v['walkin27']), {c:round(v[c]['ni']) for c in ('Studio','Downtown','1899','NMWA')}, 'incentive',round(v['incentive']))
        else: print(k,v)
