"""04 (caches = original data) next to an edited 02: does it end up with the edited data?  t_wait.py <name> <wait seconds> [calc|refresh]"""
import sys,os,shutil,time,pickle; sys.path.insert(0,__import__('os').path.abspath(__file__+'/../../../门业出纳往来财务模板/程式'))
from linktest import Office,refresh
A=__import__('os').environ.get('A050_TMP','/tmp/a050')+'/'; v,w,mode=sys.argv[1],int(sys.argv[2]),sys.argv[3]; M=A+f'tw/{v}/果然鲜 账套/'; shutil.rmtree(M,ignore_errors=True); os.makedirs(M)
shutil.copy(A+'out/04_综合查询对账单模板.xlsx',M); shutil.copy(A+'t1/02_业务查询表.xlsx',M); shutil.copy(A+'t1/01_业务录入表.xlsx',M)
z=lambda x: round(x,2) if isinstance(x,float) else x
W=pickle.load(open(A+'uv/t1_04.pk','rb')); B=pickle.load(open(A+'uv/x_04_综合查询对账单模板.pk','rb'))
new=[(s,k) for s in W for k in set(W[s])|set(B.get(s,{})) if z(W[s].get(k,0.0))!=z(B.get(s,{}).get(k,0.0))]; print(v,'改过的数据跟原来不同的格',len(new),flush=True)
def cmp(d,t):
    n=m=0; ex=[]; tot=0; ns=set(new)
    for s in d.Sheets:
        if s.Name not in W: continue
        e=s.createCursor(); e.gotoEndOfUsedArea(False); a=e.RangeAddress; V={(r+1,c+1):x for r,row in enumerate(s.getCellRangeByPosition(0,0,a.EndColumn,a.EndRow).getDataArray()) for c,x in enumerate(row) if x not in('',None)}
        for k in set(V)|set(W[s.Name]):
            tot+=1
            if z(V.get(k,0.0))!=z(W[s.Name].get(k,0.0)): n+=1; m+=(s.Name,k) in ns; ex.append((s.Name,k,V.get(k),W[s.Name].get(k)))
    print(v,t,'比',tot,'格，不同',n,'（其中该更新没更新的',m,'）',ex[:2],flush=True)
o=Office(trusted=[M])
try:
    t=time.time(); d=o.open(M+'04_综合查询对账单模板.xlsx',update=True); print(v,'打开',round(time.time()-t,1),flush=True); time.sleep(w)
    (refresh(o,d) if mode=='refresh' else d.calculateAll()); cmp(d,f'等{w}秒后{mode} {time.time()-t:.0f}秒'); time.sleep(12); d.calculateAll(); cmp(d,f'再等12秒重算 {time.time()-t:.0f}秒')
finally: o.close()
