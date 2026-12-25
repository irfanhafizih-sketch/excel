"""chkpack.py <dir> : packed books against the built ones: same formulas (shared ones expanded), every value there, unique ids, relative links, no personal data"""
import sys,re,zipfile,pickle,html,openpyxl,collections; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from openpyxl.formula.translate import Translator
A=__import__('os').environ.get('A050_TMP','/tmp/a050')+'/'; D=sys.argv[1]
from pack import sheets
C=re.compile(r'<c r="([A-Z]+\d+)"([^>]*)>(<f([^>]*)/>|<f([^>]*)>([^<]*)</f>)(<v>([^<]*)</v>|<v\s*/>)?</c>')
def forms(p):
    z=zipfile.ZipFile(p); out={}; miss=dup=0; raw=0
    for n,s in sheets(z).items():
        t=z.read(n).decode(); t=re.sub(r'&#(\d+);',lambda m:chr(int(m[1])) if int(m[1])>127 else m[0],t); ms={}; d={}; raw+=len(re.findall(r'<f[ >/]',t))
        for m in C.finditer(t):
            at=m[4] or m[5] or ''; f=m[6]; si=re.search(r'si="(\d+)"',at)
            if 't="shared"' in at and f:
                dup+=si[1] in ms; ms[si[1]]=(m[1],Translator('='+html.unescape(f),origin=m[1]))
            if f: d[m[1]]=html.unescape(f)
            else: d[m[1]]=('s',si[1])
            miss+= m[7] is None
        for k,v in d.items():
            if isinstance(v,tuple): d[k]=ms[v[1]][1].translate_formula(k)[1:]
        out[s]=d
    return out,raw,miss,dup
for f in ('01_业务录入表','02_业务查询表','03_财务账套与报表模板','04_综合查询对账单模板','05_财务录入表'):
    if '-q' in sys.argv and f[:2] not in sys.argv[3]: continue
    a,ra,_,_=forms(f'{A}new/{f}.xlsx'); b,rb,miss,dup=forms(f'{D}/{f}.xlsx')
    na=sum(map(len,a.values())); diff=[(s,k,a[s][k],b[s].get(k)) for s in a for k in a[s] if a[s][k]!=b[s].get(k)]
    z=zipfile.ZipFile(f'{D}/{f}.xlsx'); allx=''.join(z.read(n).decode('utf8','ignore') for n in z.namelist() if n.endswith(('.rels','workbook.xml','core.xml','app.xml')))
    print(f,'公式',na,ra,rb,'不同',len(diff),diff[:2],'没有存值',miss,'重号',dup,'链接',re.findall(r'relationships/externalLinkPath" Target="([^"]+)"|Target="([^"]+\.xlsx)"',allx),'个人路径',bool(re.search(r'xwechat|[A-Z]:\\|file:///',allx)))
