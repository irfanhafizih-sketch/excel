"""比较两本已重算的报表本：每张表（「取数_」页除外）每个公式格的值。

用法: python3 -I fastlink_check_hy.py <A.xlsx> <B.xlsx>
2026-12-21 用来验 fastlink_hy.py：把取数页换成常量（录入本原样）和转换后的值各用 LibreOffice 重算再比，0 差异。
"""
import sys,re,zipfile,pickle,collections,math
from lxml import etree
NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
def load(path):
    z=zipfile.ZipFile(path)
    sst=[]
    if 'xl/sharedStrings.xml' in z.namelist():
        r=etree.fromstring(z.read('xl/sharedStrings.xml'))
        sst=[''.join(t.text or '' for t in si.iter(NS+'t')) for si in r.findall(NS+'si')]
    wb=z.read('xl/workbook.xml').decode()
    rels=etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    rid={r.get('Id'):r.get('Target') for r in rels}
    out={}
    for name,r_ in re.findall(r'<sheet name="([^"]+)" sheetId="\d+"(?: state="\w+")? r:id="(rId\d+)"',wb):
        if name.startswith('取数_'): continue
        t=rid[r_]; p='xl/'+(t[4:] if t.startswith('/xl/') else t)
        d={}
        for _,c in etree.iterparse(z.open(p),tag=NS+'c'):
            if c.find(NS+'f') is not None:
                v=c.find(NS+'v'); tt=c.get('t')
                if v is None: val=None
                elif tt=='s': val=sst[int(v.text)]
                elif tt in ('str','e','b'): val=(tt, v.text or '')
                else: val=float(v.text)
                if isinstance(val,tuple) and val[0]=='str': val=val[1]
                d[c.get('r')]=val
            c.clear()
        out[name]=d
    return out
def same(a,b):
    if isinstance(a,float) and isinstance(b,float):
        return abs(a-b)<=1e-6*max(1,abs(a),abs(b))
    if a in (None,'') and b in (None,''): return True
    return a==b
A=load(sys.argv[1]); B=load(sys.argv[2])
diff=collections.Counter(); ex=collections.defaultdict(list); n=0
for sh in A:
    for r,va in A[sh].items():
        n+=1
        vb=B[sh].get(r,'MISSING')
        if not same(va,vb):
            diff[sh]+=1
            if len(ex[sh])<6: ex[sh].append((r,va,vb))
print('compared',n,'cells; differing',sum(diff.values()))
for sh,c in diff.most_common(): print(' ',sh,c,ex[sh])
