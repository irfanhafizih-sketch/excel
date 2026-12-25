"""vals(path) -> {sheet: {(row, col): value}} read straight from the sheet XML, cached next to the file"""
import zipfile, re, pickle, os, sys
from lxml import etree
from openpyxl.utils import column_index_from_string as CI
NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
def vals(path, only=None):
    pk=path+'.vals'
    if only is None and os.path.exists(pk) and os.path.getmtime(pk)>=os.path.getmtime(path):
        return pickle.load(open(pk,'rb'))
    z=zipfile.ZipFile(path)
    ss=[]
    if 'xl/sharedStrings.xml' in z.namelist():
        for si in etree.fromstring(z.read('xl/sharedStrings.xml')):
            ss.append(''.join(t.text or '' for t in si.iter(NS+'t') if t.getparent().tag!=NS+'rPh'))
    rel={x.get('Id'):x.get('Target') for x in etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    out={}
    for s in etree.fromstring(z.read('xl/workbook.xml')).iter(NS+'sheet'):
        if only and s.get('name') not in only: continue
        t=rel[s.get(R+'id')]; t=t.lstrip('/') if t.startswith('/') else 'xl/'+t
        d=out[s.get('name')]={}
        with z.open(t) as f:
            for _,c in etree.iterparse(f,tag=NS+'c'):
                v=c.find(NS+'v'); ty=c.get('t')
                if ty=='inlineStr': x=''.join(t.text or '' for t in c.iter(NS+'t'))
                elif v is None or v.text is None: x=None
                elif ty=='s': x=ss[int(v.text)]
                elif ty in('str','e'): x=v.text
                elif ty=='b': x=v.text=='1'
                else: x=float(v.text)
                if x not in (None,''):
                    m=re.match(r'([A-Z]+)(\d+)',c.get('r')); d[(int(m[2]),CI(m[1]))]=x
                c.clear()
                p=c.getparent()
                while c.getprevious() is not None: del p[0]
    if only is None: pickle.dump(out,open(pk,'wb'),protocol=5)
    return out
if __name__=='__main__':
    import time; t=time.time(); v=vals(sys.argv[1]); print(sys.argv[1][-30:],len(v),sum(map(len,v.values())),round(time.time()-t,1),'s')
