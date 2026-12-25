"""iso.py <recalculated book> [groups] : time calculateAll with only one sheet's formulas left (others frozen as values)"""
import sys,re,zipfile,html,os,time,tempfile; sys.path.insert(0,__import__('os').path.abspath(__file__+'/../../../门业出纳往来财务模板/程式'))
from concurrent.futures import ThreadPoolExecutor
import subprocess
def names(z):
    w=z.read('xl/workbook.xml').decode(); r=z.read('xl/_rels/workbook.xml.rels').decode()
    rel=dict((i,t) for i,t in ((re.search(r'Id="([^"]+)"',x)[1],re.search(r'Target="([^"]+)"',x)[1]) for x in re.findall(r'<Relationship [^>]+>',r)))
    return {html.unescape(re.search(r'name="([^"]+)"',x)[1]):'xl/'+rel[re.search(r'r:id="([^"]+)"',x)[1]].lstrip('/').replace('xl/','') for x in re.findall(r'<sheet [^>]+>',w)}
def make(src,keep,out,cols=None):
    z=zipfile.ZipFile(src); n=names(z); k={n[x] for x in keep}
    with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED,compresslevel=1) as o:
        for i in z.namelist():
            b=z.read(i)
            if i.startswith('xl/worksheets/sheet') and i not in k:
                b=re.sub(rb'<f[^>]*/>|<f[^>]*>.*?</f>',b'',b)
            elif i in k and cols:
                t=b.decode()
                t=re.sub(r'<c r="([A-Z]+)(\d+)"([^>]*)>(<f[^>]*/>|<f[^>]*>.*?</f>)',lambda m:m[0] if m[1] in cols else f'<c r="{m[1]}{m[2]}"{m[3]}>',t)
                b=t.encode()
            o.writestr(i,b)
if __name__=='__main__':
    src=sys.argv[1]; z=zipfile.ZipFile(src); n=names(z)
    todo=[(x.split('=')[0].split('+'),(x.split('=')[1].split(',') if '=' in x else None)) for x in sys.argv[2:]] or [([x],None) for x in n]
    tmp=tempfile.mkdtemp(dir=__import__('os').environ.get('A050_TMP','/tmp/a050'))
    def one(a):
        keep,cols=a
        p=f'{tmp}/{abs(hash((tuple(keep),tuple(cols or ()))))}.xlsx'; make(src,keep,p,cols)
        r=subprocess.run(['python3',__import__('os').path.abspath(__file__+'/../tm.py'),p],capture_output=True,text=True,timeout=300).stdout
        os.remove(p); s='+'.join(keep)+('='+','.join(cols) if cols else ''); m=re.search(r'整本重算 ([\d.]+)',r)
        print(m[1] if m else '超时',s,flush=True)
    with ThreadPoolExecutor(3) as e: list(e.map(one,todo))
    __import__("shutil").rmtree(tmp,ignore_errors=True)
