"""edits an operator would do, in the two entry books (saved to t1/)"""
import sys,os,time,datetime; sys.path.insert(0,__import__('os').path.abspath(__file__+'/../../../门业出纳往来财务模板/程式'))
from linktest import Office,_pv
import uno
from com.sun.star.table import CellRangeAddress, CellAddress
A=__import__('os').environ.get('A050_TMP','/tmp/a050')+'/'; T=A+'t1/'
d0=datetime.date(1899,12,30); D=lambda y,m,d:(datetime.date(y,m,d)-d0).days
o=Office()
def ci(c):
    n=0
    for x in c: n=n*26+ord(x)-64
    return n-1
def setr(s,r,**k):
    for c,v in k.items():
        x=s.getCellRangeByName(f'{c}{r}')
        if isinstance(v,str): x.String=v
        else: x.Value=v
def copyrow(s,src,dst,n=1):
    """copy a whole row and insert it n times above row dst (insert copied cells)"""
    s.Rows.insertByIndex(dst-1,n); src=src if src<dst else src+n
    e=s.createCursor(); e.gotoEndOfUsedArea(False); last=e.RangeAddress.EndColumn
    a=CellRangeAddress(s.RangeAddress.Sheet,0,src-1,last,src-1)
    for i in range(n): s.copyRange(CellAddress(s.RangeAddress.Sheet,0,dst-1+i),a)
def last(s,col,guard):
    v=s.getCellRangeByName(f'{col}4:{col}{guard-1}').getDataArray(); return 4+max(i for i,x in enumerate(v) if x[0]!='')
def guard(s):
    v=s.getCellRangeByName('A1:A20000').getDataArray(); return 1+next(i for i,x in enumerate(v) if str(x[0]).startswith('▲'))
def clear(s,r,cols):
    for c in cols: s.getCellRangeByName(f'{c}{r}').String=''
try:
    d=o.open(A+'run/01_业务录入表.xlsx',update=False); S=d.Sheets.getByName
    s=S('原料入库明细'); g=guard(s); print('入库 灰行',g,'最后',last(s,'B',g))
    copyrow(s,99,100); setr(s,100,B=D(2026,9,20),D='香梨',E='测试一级',F='测试甲',G='客户仓储加工',H=100,I='筐',J=20)
    s.Rows.removeByIndex(49,1)
    g=guard(s); copyrow(s,g-1,g,200); g2=guard(s); print('扩 200 行：灰行',g,'→',g2)
    n=last(s,'B',g2)
    for i,(y,m,dd) in enumerate(((2027,8,5),(2027,12,31),(2028,1,2))): setr(s,n+1+i,B=D(y,m,dd),D='香梨',E='测试一级',F='测试甲',G='客户仓储加工',H=10*(i+1),I='筐',J=20)
    setr(s,g2-1,B=D(2028,2,1),D='苹果',E='测试二级',F='测试乙',G='周转打冷',H=7,I='箱',J=10)
    print('入库 扩出来的最后一行',[s.getCellRangeByName(f'{c}{g2-1}').getString() for c in 'ABDEFHJK'])
    s=S('包装物料出入库明细'); g=guard(s); n=last(s,'E',g); it=s.getCellRangeByName('E100').String
    setr(s,n+1,B=D(2027,7,10),D='测试供应商',E=it,H='采购入库',I=200,J=0,K=0,M=3); setr(s,n+2,B=D(2027,8,10),D='测试甲',E=it,H='销售出库',I=0,J=100,K=0,M=5)
    copyrow(s,99,150); clear(s,150,'IJKMNO'); setr(s,150,B=D(2026,10,10),D='测试甲',E=it,H='领用出库',J=10,M=5); 
    s=S('周转筐出入库明细'); g=guard(s); n=last(s,'D',g); setr(s,n+1,B=D(2028,1,9),C='测试甲',D='公司红周转筐',F='销售出库',K=30,P=12)
    s.Rows.removeByIndex(599,1); s.Rows.insertByIndex(299,1)      # delete a row, and leave a blank inserted row without formulas
    d.calculateAll(); d.storeToURL(uno.systemPathToFileUrl(T+'01_业务录入表.xlsx'),(_pv('FilterName','Calc MS Excel 2007 XML'),)); d.close(True)
    d=o.open(A+'run/05_财务录入表.xlsx',update=False); S=d.Sheets.getByName
    s=S('资金日记账'); g=guard(s); n0=last(s,'C',g); acc=s.getCellRangeByName('C4').String
    copyrow(s,199,200); clear(s,200,'DEFGHILM'); setr(s,200,B=D(2026,10,1),C=acc,D='插行测试',E='果然鲜',F='费用支出',G='吃饭',I=88.88)
    print('删掉的行',[s.getCellRangeByName(f'{c}300').getString() for c in 'ABCDEFGHI']); s.Rows.removeByIndex(299,1)
    g=guard(s); copyrow(s,g-1,g,500); n=last(s,'C',guard(s))
    for i,(dt,w,f,gg,h,e) in enumerate(((D(2027,7,31),'果然鲜','费用支出','吃饭',0,1000),(D(2027,8,1),'果然鲜','费用支出','吃饭',0,2000),(D(2028,1,15),'测试甲','物料收款','',300,0),(D(2028,7,31),'果然鲜','费用支出','吃饭',0,500),(D(2028,8,2),'果然鲜','费用支出','吃饭',0,700))):
        setr(s,n+1+i,B=dt,C=acc,D='跨年测试',E=w,F=f,G=gg); setr(s,n+1+i,**({'H':h} if h else {'I':e}))
    s=S('手工凭证'); setr(s,4,B=D(2027,7,31),C='记-手-1',D='计提折旧',E='管理费用',F=600); setr(s,5,B=D(2027,7,31),C='记-手-1',D='计提折旧',E='累计折旧',G=600)
    s=S('成本费用登记表'); setr(s,4,B=D(2026,12,1),C='测试供应商',D='电费',E='12月电费',F=1,G=450)
    s=S('原料入库计价')
    for r in range(4,52):
        if s.getCellRangeByName(f'B{r}').String: s.getCellRangeByName(f'H{r}').Value=D(2026,10,31)
    d.calculateAll(); d.storeToURL(uno.systemPathToFileUrl(T+'05_财务录入表.xlsx'),(_pv('FilterName','Calc MS Excel 2007 XML'),)); d.close(True)
finally: o.close()
