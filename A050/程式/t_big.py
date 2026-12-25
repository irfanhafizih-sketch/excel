"""about a year of data: existing rows repeated with later dates (saved to t2/)"""
import sys,datetime,time; sys.path.insert(0,__import__('os').path.abspath(__file__+'/../../../门业出纳往来财务模板/程式'))
from linktest import Office,_pv
import uno
from com.sun.star.table import CellRangeAddress, CellAddress
A=__import__('os').environ.get('A050_TMP','/tmp/a050')+'/'; T=A+'t2/'
def L(n):
    s=''
    while n>=0: s=chr(65+n%26)+s; n=n//26-1
    return s
def guard(s):
    v=s.getCellRangeByName('A1:A20000').getDataArray(); return 1+next(i for i,x in enumerate(v) if str(x[0]).startswith('▲'))
def fill(s,key,target,date='B'):
    g=guard(s); e=s.createCursor(); e.gotoEndOfUsedArea(False); W=e.RangeAddress.EndColumn
    kv=s.getCellRangeByName(f'{key}4:{key}{g-1}').getDataArray(); n=4+max(i for i,x in enumerate(kv) if x[0]!='')
    need=4+target-(g-1)
    if need>0:
        s.Rows.insertByIndex(g-1,need); a=CellRangeAddress(s.RangeAddress.Sheet,0,g-2,W,g-2)
        for i in range(need): s.copyRange(CellAddress(s.RangeAddress.Sheet,0,g-1+i),a)
    N=n-4+0; k=target-N; blank=[s.getCellRangeByName(f'{L(c)}{n+1}').Formula for c in range(W+1)]
    for c in range(1,W+1):
        if blank[c][:1]=='=': continue
        v=[x[0] for x in s.getCellRangeByName(f'{L(c)}4:{L(c)}{n-1}').getDataArray()]
        if not any(x!='' for x in v): continue
        out=[]
        for i in range(k):
            x=v[i%N]
            if L(c)==date and isinstance(x,float) and x>40000: x=x+140*(i//N+1)
            out.append((x,))
        r=s.getCellRangeByName(f'{L(c)}{n}:{L(c)}{n+k-1}'); r.setDataArray(tuple(out))
    print(s.Name,'原',N,'→',target,'灰行',guard(s),flush=True)
o=Office()
try:
    d=o.open(A+'run/01_业务录入表.xlsx',update=False); S=d.Sheets.getByName; d.enableAutomaticCalculation(False)
    for a,k,n in (('原料入库明细','B',3800),('原料出库明细','B',1400),('成品出库明细','B',1700),('周转筐出入库明细','D',2750),('包装物料出入库明细','E',1150)): fill(S(a),k,n)
    d.enableAutomaticCalculation(True); t=time.time(); d.calculateAll(); print('01 重算',round(time.time()-t,2))
    t=time.time(); S('原料入库明细').getCellRangeByName('H3000').Value=33; print('01 改一格',round(time.time()-t,3))
    t=time.time(); S('周转筐出入库明细').getCellRangeByName('H10').Value=33; print('01 周转筐改一格',round(time.time()-t,3))
    d.storeToURL(uno.systemPathToFileUrl(T+'01_业务录入表.xlsx'),(_pv('FilterName','Calc MS Excel 2007 XML'),)); d.close(True)
    d=o.open(A+'run/05_财务录入表.xlsx',update=False); S=d.Sheets.getByName; d.enableAutomaticCalculation(False)
    fill(S('资金日记账'),'C',6600)
    d.enableAutomaticCalculation(True); t=time.time(); d.calculateAll(); print('05 重算',round(time.time()-t,2))
    t=time.time(); S('资金日记账').getCellRangeByName('I10').Value=261; print('05 改第10行一格',round(time.time()-t,3))
    d.storeToURL(uno.systemPathToFileUrl(T+'05_财务录入表.xlsx'),(_pv('FilterName','Calc MS Excel 2007 XML'),)); d.close(True)
finally: o.close()
