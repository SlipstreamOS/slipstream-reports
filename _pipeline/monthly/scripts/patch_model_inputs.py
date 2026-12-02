"""Set constant input cells in the model by XML patch (no openpyxl save).
usage: patch_model_inputs.py <model.xlsx> '<json {"Sheet name": {"D21": [old_or_null, new], ...}}>'
Refuses formula cells and cells whose current value differs from `old` (when old is given)."""
import sys, json, zipfile, os
from lxml import etree
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
Q=lambda t:'{%s}%s'%(NS,t)
def patch(path, spec):
    zin=zipfile.ZipFile(path); members={n:zin.read(n) for n in zin.namelist()}; infos={i.filename:i for i in zin.infolist()}
    wbx=etree.fromstring(members['xl/workbook.xml']); rels=etree.fromstring(members['xl/_rels/workbook.xml.rels'])
    rid={x.get('Id'):x.get('Target') for x in rels}; changed=[]; log=[]
    for s in wbx.find(Q('sheets')):
        if s.get('name') not in spec: continue
        sf='xl/'+rid[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','')
        root=etree.fromstring(members[sf]); want=dict(spec[s.get('name')]); done=set()
        for c in root.iter(Q('c')):
            r=c.get('r')
            if r in want:
                old,new=want[r]
                assert c.find(Q('f')) is None and c.get('t') in (None,'n'),(s.get('name'),r,'not a numeric constant')
                v=c.find(Q('v')); cur=float(v.text)
                if old is not None: assert abs(cur-old)<=max(1e-4,abs(old)*1e-4),(s.get('name'),r,cur,old)
                v.text=repr(float(new)); done.add(r); log.append((s.get('name'),r,cur,new))
        assert done==set(want),(s.get('name'),set(want)-done)
        members[sf]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True); changed.append(sf)
    assert len(changed)==len(spec)
    tmp=path+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for n in zin.namelist():
            zi=zipfile.ZipInfo(n,date_time=infos[n].date_time); zi.compress_type=zipfile.ZIP_DEFLATED; zi.external_attr=infos[n].external_attr
            zo.writestr(zi,members[n])
    z2=zipfile.ZipFile(tmp); diff=[n for n in zin.namelist() if z2.read(n)!=zin.read(n)]
    assert sorted(diff)==sorted(changed),diff
    zin.close(); z2.close(); os.replace(tmp,path)
    for l in log: print('  %s!%s: %s -> %s'%l)
if __name__=='__main__': patch(sys.argv[1], json.loads(sys.argv[2]))
