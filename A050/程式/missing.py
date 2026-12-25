import zipfile,re,sys; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from iso import names
def cells(p):
    z=zipfile.ZipFile(p); out={}
    for n,f in names(z).items():
        b=z.read(f).decode(); out[n]=set(re.findall(r'<c r="([A-Z]+\d+)"[^>]*><f',b))
    return out
for b in sys.argv[1:]:
    a,c=cells(__import__('os').environ.get('A050_TMP','/tmp/a050')+f'/new/{b}'),cells(__import__('os').environ.get('A050_TMP','/tmp/a050')+f'/run/{b}')
    for n in a:
        d=a[n]-c.get(n,set())
        if d:
            r=sorted(int(re.sub(r'\D','',x)) for x in d); print(b[:2],n,len(a[n]),'缺',len(d),r[0],r[-1])
    print(b,'核完')
