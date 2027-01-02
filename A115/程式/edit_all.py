"""每张录入表：复制上面一行插到中间、删一行；订单本贴新订单、客户绑定插一行。看余额、提示、有没有错误值，做完存一份给报表本连动用"""
import sys,time,shutil,os; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from linktest import Office,cell,_pv
import uno
from com.sun.star.table import CellRangeAddress,CellAddress
from com.sun.star.sheet.CellInsertMode import ROWS as INS
from com.sun.star.sheet.CellDeleteMode import ROWS as DEL
src=sys.argv[1]; T=sys.argv[2]; shutil.rmtree(T,ignore_errors=True); shutil.copytree(src,T); bad=0
def ck(n,a,b,tol=.005):
    global bad; ok=abs(a-b)<tol if isinstance(a,(int,float)) and isinstance(b,(int,float)) else a==b; bad+=not ok; print('✓' if ok else '✗',n,a,'' if ok else f'应该是 {b}')
o=Office(trusted=(T,))
def ins(s,r,w=70):      # 复制第 r-1 行，插到第 r 行（＝插入复制的单元格）
    sh=s.RangeAddress.Sheet; A=CellRangeAddress(); A.Sheet=sh; A.StartColumn=0; A.EndColumn=s.Columns.Count-1; A.StartRow=A.EndRow=r-1; s.insertCells(A,INS)
    c=CellRangeAddress(); c.Sheet=sh; c.StartColumn=0; c.EndColumn=w; c.StartRow=c.EndRow=r-2; t=CellAddress(); t.Sheet=sh; t.Column=0; t.Row=r-1; s.copyRange(t,c)
def dele(s,r):
    A=CellRangeAddress(); A.Sheet=s.RangeAddress.Sheet; A.StartColumn=0; A.EndColumn=s.Columns.Count-1; A.StartRow=A.EndRow=r-1; s.removeRange(A,DEL)
def put(s,r,**k):
    for c,v in k.items():
        x=s.getCellRangeByName(f'{c}{r}')
        if v is None: x.String=''
        elif isinstance(v,(int,float)): x.Value=v
        else: x.String=v
def tips(d,n,col,a,b): return sum(1 for r in d.Sheets.getByName(n).getCellRangeByName(f'{col}{a}:{col}{b}').getDataArray() if r[0]!='' and not str(r[0]).startswith(('注意','（')))
def errs(d):
    n=0
    for i in range(d.Sheets.Count):
        q=d.Sheets.getByIndex(i).queryFormulaCells(4)
        for a in q.RangeAddresses: n+=(a.EndColumn-a.StartColumn+1)*(a.EndRow-a.StartRow+1)
    return n
try:
    p=f'{T}/A115-2_录入本.xlsx'; d=o.open(p,update=False); d.calculateAll(); g=lambda n,r: cell(d,n,r); Z=d.Sheets.getByName('资金台帐')
    print(g('资金台帐','A1')); base={k:g('基础资料',k) for k in ('H5','H6','H7')}; print('账户余额',base)
    t0=time.time(); put(Z,1241,A=46390,B='建行公户',C='电子汇入：充电费',D=100,G='韩城利隆工贸有限公司',H='收充电款'); d.calculate(); print('接着录一笔',round(time.time()-t0,2),'秒'); ck('接着录 建行余额',g('资金台帐','F1241'),81624.62); ck('凭证号',g('资金台帐','P1241'),'记-005')
    put(Z,1242,A=46390,B='邮储私户',C='微信转账',E=23.71,G='王小青',H='股东往来'); d.calculate(); ck('接着录 邮储余额',g('资金台帐','F1242'),6300.0)
    b0=g('资金台帐','F1204'); ins(Z,1205); put(Z,1205,A=46306,B='邮储私户',C='他行汇入',D=50,E=None,G='王小青',H='股东往来',O=None); d.calculate()
    ck('邮储中间插一行 这行',g('资金台帐','F1205'),b0+50); ck('最后一笔邮储跟着加 50',g('资金台帐','F1243'),6350.0); ck('建行不变',g('资金台帐','F1242'),81624.62)
    v=[r[0] for r in Z.getCellRangeByName('P4:P1243').getDataArray()]; x=[r[0] for r in Z.getCellRangeByName('Y4:Y1243').getDataArray()]; ck('同一个月没有重复凭证号',len(set(zip(x,v))),len(v))
    b1=g('资金台帐','F300'); ins(Z,301); put(Z,301,A=46174,B='建行公户',C='电子汇入',D=1000,E=None,G='王小青',H='股东往来',I=None,J=None,K=None,L=None,M=None,O=None); d.calculate(); ck('建行中间插一行',g('资金台帐','F301'),b1+1000); ck('最后一笔建行跟着加 1000',g('资金台帐','F1243'),82624.62)
    dele(Z,301); d.calculate(); ck('删掉，建行还原',g('资金台帐','F1242'),81624.62); ck('没有红字',tips(d,'资金台帐','Q',4,1300),0)
    sh=Z.RangeAddress.Sheet; A=CellRangeAddress(); A.Sheet=sh; A.StartColumn=0; A.EndColumn=Z.Columns.Count-1; A.StartRow=A.EndRow=699; Z.insertCells(A,INS); put(Z,700,A=46357,B='建行公户',D=7); d.calculate(); print('只插空白行：',g('资金台帐','A1')[-45:]); ck('标题提醒没有公式','※有 1 行没有公式' in g('资金台帐','A1'),True); dele(Z,700); d.calculate(); ck('删掉后标题不提醒','※' in g('资金台帐','A1'),False)
    W=d.Sheets.getByName('往来单位'); ins(W,20); put(W,20,A='测试新客户',B='车队客户',K=None); d.calculate(); ck('往来单位插一行 没有红字',tips(d,'往来单位','L',4,303),0); ck('资金台帐没有红字',tips(d,'资金台帐','Q',4,1300),0)
    dele(W,20); dele(W,69); d.calculate(); print('   删掉的是姚明明那行 → 资金台帐红字',tips(d,'资金台帐','Q',4,1300),'（他有账，应该有红字）'); ins(W,69); put(W,69,A='姚明明',B='车队客户',K=None); d.calculate(); ck('补回来没有红字',tips(d,'资金台帐','Q',4,1300)+tips(d,'往来单位','L',4,303),0)
    Q=d.Sheets.getByName('资产登记'); s0=sum(x[0] for x in Q.getCellRangeByName('Q4:Q40').getDataArray() if isinstance(x[0],float)); ins(Q,10); put(Q,10,A='CD0099',B='测试设备',C='充电设备',D=1,E=None,F=12000,G=None,H=46371,P=None); d.calculate(); ck('资产登记插一行 没有红字',tips(d,'资产登记','T',4,303),0); s1=sum(x[0] for x in Q.getCellRangeByName('Q4:Q40').getDataArray() if isinstance(x[0],float)); ck('每月折旧加 12000×95%÷120',s1-s0,95.0); dele(Q,10); d.calculate(); ck('删掉还原',sum(x[0] for x in Q.getCellRangeByName('Q4:Q40').getDataArray() if isinstance(x[0],float)),s0)
    G=d.Sheets.getByName('购电登记'); n=next(r for r in range(4,60) if G.getCellRangeByName(f'A{r}').String==''); put(G,n,A=46357,F=900000); ins(G,n); put(G,n,A=46327); d.calculate(); print('   购电登记提示',[G.getCellRangeByName(f'AT{r}').String[:40] for r in (n-1,n,n+1)]); dele(G,n); put(G,n,A=None,F=None); d.calculate(); ck('购电登记还原 没有红字',tips(d,'购电登记','AT',4,60),0)
    K=d.Sheets.getByName('手工凭证'); put(K,4,A=46387,B=1,C='计提所得税',D='5801',G=1000); put(K,5,A=46387,B=1,C='计提所得税',D='222106',H=1000); put(K,6,A=46387,B=2,C='第二张',D='5801',G=50); put(K,7,A=46387,B=2,C='第二张',D='222106',H=50); d.calculate(); a=tips(d,'手工凭证','J',4,40); ins(K,6); put(K,6,A=46387,B=1,C='计提所得税',D='222106',G=None,H=200); put(K,4,G=1200); d.calculate(); ck('手工凭证插一行 没有红字',a+tips(d,'手工凭证','J',4,40),0)
    ck('录入本错误值',errs(d),0); ck('基础资料 邮储账户余额',g('基础资料','H7'),base['H7']+50-23.71); ck('基础资料 建行余额',g('基础资料','H5'),base['H5']+100)
    if len(sys.argv)>3: d.store()
    d.close(True)
finally: o.close()
print('不对的',bad)
