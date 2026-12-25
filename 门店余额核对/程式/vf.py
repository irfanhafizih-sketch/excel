import zipfile,re,sys,hashlib
from xml.dom import pulldom
import xml.sax
b=zipfile.ZipFile(sys.argv[1]); f=zipfile.ZipFile(sys.argv[2]); nb={n for n in b.namelist() if not n.endswith('/')}; nf=set(f.namelist())
print('少了',nb-nf,'多了',nf-nb); ch=[]
for n in sorted(nb&nf):
    if n=='xl/worksheets/sheet2.xml': ch.append(n); continue
    x,y=b.read(n),f.read(n)
    if x!=y: ch.append(n)
print('有变的部分',ch)
for n in nf:
    if n.endswith(('.xml','.rels','.vml')): xml.sax.parseString(f.read(n),xml.sax.ContentHandler())
print('XML 都合法'); print({n:f.getinfo(n).file_size for n in ('xl/worksheets/sheet1.xml','xl/worksheets/sheet2.xml','xl/worksheets/sheet28.xml','xl/worksheets/sheet29.xml')})
s=f.read('xl/styles.xml').decode(); n=int(re.search(r'<cellXfs count="(\d+)"',s)[1]); d=int(re.search(r'<dxfs count="(\d+)"',s)[1])
for p in ('1','2','28','29'):
    x=f.read(f'xl/worksheets/sheet{p}.xml').decode(); print(p,'样式最大',max(map(int,re.findall(r' s="(\d+)"',x)),default=0),'<',n,'dxf',max(map(int,re.findall(r'dxfId="(\d+)"',x)),default=-1),'<',d,'公式',x.count('<f'),'数组/易失',len(re.findall('OFFSET|INDIRECT|TODAY|NOW\\(',x)),'空值',x.count('<v></v>'),'错误',x.count('t="e"'))
w=f.read('xl/workbook.xml').decode(); print(re.findall(r'<calcPr[^>]*>',w),w.count('<definedName'),[m[:90] for m in re.findall(r'<definedName .*?</definedName>',w)][:18])
