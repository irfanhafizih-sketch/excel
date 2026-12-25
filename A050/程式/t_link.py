"""the packed books in a moved folder, entry books replaced by edited ones, links updated on opening the way a user does it"""
import sys,os,shutil,time,pickle; sys.path.insert(0,__import__('os').path.abspath(__file__+'/../../../门业出纳往来财务模板/程式')); sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from linktest import Office, refresh, links
A=__import__('os').environ.get('A050_TMP','/tmp/a050')+'/'; M=A+'mv/新电脑 D盘/果然鲜 账套/'; E=sys.argv[1]
F01,F02,F03,F04,F05='01_业务录入表.xlsx','02_业务查询表.xlsx','03_财务账套与报表模板.xlsx','04_综合查询对账单模板.xlsx','05_财务录入表.xlsx'
def read(d):
    out={}
    for s in d.Sheets:
        e=s.createCursor(); e.gotoEndOfUsedArea(False); a=e.RangeAddress
        out[s.Name]={(r+1,c+1):x for r,row in enumerate(s.getCellRangeByPosition(0,0,a.EndColumn,a.EndRow).getDataArray()) for c,x in enumerate(row) if x not in ('',None)}
    return out
def cmp(t,V,W):
    z=lambda x: round(x,2) if isinstance(x,float) else x
    n=0; ex=[]
    for s in W:
        for k in set(V.get(s,{}))|set(W[s]):
            a,b=z(V.get(s,{}).get(k,0.0)),z(W[s].get(k,0.0))
            if a!=b: n+=1; ex.append((s,k,a,b))
    print(t,'格数',sum(map(len,W.values())),'不同',n,ex[:4],flush=True)
def go(f):
    o=Office(trusted=[M])
    try:
        t=time.time(); d=o.open(M+f,update=True); print('  链接指向',[x.split('/')[-1] for x in links(d)]); refresh(o,d); v=read(d); print(f,'打开并更新',round(time.time()-t,1),flush=True); d.close(True); return v
    finally: o.close()
for f in (F02,F03,F04): shutil.copy(A+'out/'+f,M+f)
for f in (F01,F05): shutil.copy(A+E+'/'+f,M+f)
from pack import main as _
W2=pickle.load(open(A+'uv/'+E+'_02.pk','rb'))
V=go(F02); cmp('02',V,W2)
shutil.copy(A+E+'/'+F02,M+F02)
for f,k in ((F03,'03'),(F04,'04')): V=go(f); cmp(k,V,pickle.load(open(A+f'uv/{E}_{k}.pk','rb')))
