"""pack.py <out dir> [entry dir] : the five books ready to hand over: link caches filled, every formula carries its value, filled-down formulas shared,
no full recalculation when opening, no personal paths or names.  With [entry dir] the entry books are taken from there"""
import sys,os,re,zipfile,shutil,subprocess,pickle,html,time
from xml.sax.saxutils import escape
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__))); sys.path.insert(0,__import__('os').path.abspath(__file__+'/../../../门业出纳往来财务模板/程式'))
from xl import F01,F02,F03,F04,F05
from cache import write_caches
from shared import share
from openpyxl.utils import column_index_from_string as CI
A=os.environ.get('A050_TMP','/tmp/a050')+'/'; P=os.path.dirname(os.path.abspath(__file__))+'/'
LINKS={F01:[],F05:[],F02:[F01],F03:[F02,F05],F04:[F02]}
CELL=re.compile(r'<c r="([A-Z]+)(\d+)"((?: [a-zA-Z]+="[^"]*")*)>(<f(?:\s[^>]*)?/>|<f(?:\s[^>]*)?>[^<]*</f>)(?:<v>[^<]*</v>|<v\s*/>)?</c>')
NCR=re.compile(r'&#(\d+);')
D='零壹贰叁肆伍陆柒捌玖'
def words(x):
    n,c=divmod(round(abs(x)*100),100)
    if not n and not c: return '零元整'
    s='';z=False
    for i,u in ((3,'亿'),(2,'万'),(1,'')):
        g=n//10**(4*(i-1))%10**4; t=''
        for p,w in ((1000,'仟'),(100,'佰'),(10,'拾'),(1,'')):
            d=g//p%10
            if d: t+=('零' if z and (s or t) else '')+D[d]+w; z=False
            else: z=True
        if t: s+=t+u
        if g and g%10: z=False
    return s+'元'+('整' if not c else (D[c//10]+'角' if c//10 else '零')+(D[c%10]+'分' if c%10 else '整'))
def sheets(z):
    w=z.read('xl/workbook.xml').decode(); r=z.read('xl/_rels/workbook.xml.rels').decode()
    rel={re.search(r'Id="([^"]+)"',x)[1]:re.search(r'Target="([^"]+)"',x)[1] for x in re.findall(r'<Relationship [^>]+>',r)}
    return {'xl/'+rel[re.search(r'r:id="([^"]+)"',x)[1]].lstrip('/').removeprefix('xl/'):html.unescape(re.search(r'name="([^"]+)"',x)[1]) for x in re.findall(r'<sheet [^>]+>',w)}
def inject(path,V):
    tmp=path+'.t'; st=[0,0]
    with zipfile.ZipFile(path) as z, zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED,compresslevel=9) as o:
        S=sheets(z)
        for n in z.namelist():
            b=z.read(n)
            if n in S:
                v=V[S[n]]
                def rep(m):
                    a=re.sub(r' t="[^"]*"','',m[3]); x=v.get((int(m[2]),CI(m[1]))); st[0]+=1
                    if x is None or x=='': return f'<c r="{m[1]}{m[2]}"{a} t="str">{m[4]}<v></v></c>'
                    st[1]+=1
                    if isinstance(x,(int,float)): return f'<c r="{m[1]}{m[2]}"{a}>{m[4]}<v>{int(x) if float(x).is_integer() and abs(x)<1e15 else repr(x)}</v></c>'
                    return f'<c r="{m[1]}{m[2]}"{a} t="str">{m[4]}<v>{escape(x)}</v></c>'
                t=NCR.sub(lambda m: chr(int(m[1])) if int(m[1])>=128 else m[0],b.decode()); b=re.sub(r'(<f t="shared"[^>]*?si=")(\d+)"',lambda m:f'{m[1]}{int(m[2])+100000}"',CELL.sub(rep,t)).encode()   # ids already in use stay apart from the ones share() gives
            elif n=='xl/workbook.xml':
                t=b.decode(); t=re.sub(r'<calcPr[^>]*/>','<calcPr calcId="191029"/>',t); t=re.sub(r'<mc:AlternateContent.*?</mc:AlternateContent>','',t,flags=re.S); b=t.encode()
            elif n=='docProps/core.xml':
                t=b.decode(); t=re.sub(r'<(dc:creator|cp:lastModifiedBy)>[^<]*</\1>','',t); b=t.encode()
            o.writestr(n,b)
    os.replace(tmp,path); return st
def main(out,src=None):
    os.makedirs(out,exist_ok=True); W=A+'pk/'; vals={}
    def one(f):
        t=time.time(); p=out+'/'+f
        shutil.copy((src+'/' if src and f in (F01,F05) else A+'new/')+f,p)
        if LINKS[f]: write_caches(p,{i+1:vals[x] for i,x in enumerate(LINKS[f])})
        q=W+f; shutil.copy(p,q); subprocess.run(['python3',P+'uval.py',q,W+f+'.pk'],check=True,capture_output=True); os.remove(q)
        V=vals[f]=pickle.load(open(W+f+'.pk','rb'))
        for s in ('往来对账单','应收账款对账单','应付账款对账单'):
            if f==F03: V[s][(1,13)]=V[s][(60,6)]=words(V[s].get((59,6),0) or 0)
        st=inject(p,V); g=share(p); assert max(x[0] for x in g.values())<100000; print(f,'公式',st,'大小 %.1f MB'%(os.path.getsize(p)/1e6),'%.0f 秒'%(time.time()-t),flush=True)
    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(2) as e: list(e.map(one,(F01,F05)))
    one(F02)
    with ThreadPoolExecutor(2) as e: list(e.map(one,(F03,F04)))
if __name__=='__main__':
    assert words(6859)=='陆仟捌佰伍拾玖元整' and words(696310)=='陆拾玖万陆仟叁佰壹拾元整' and words(100200.05)=='壹拾万零贰佰元零伍分' and words(10000001)=='壹仟万零壹元整',(words(100200.05),words(10000001))
    main(*sys.argv[1:])
