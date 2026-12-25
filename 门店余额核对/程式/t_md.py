"""t_md.py <book> <A|B|C|D> ：在 LibreOffice 里真的改数据，再用自己读出来的流水独立重算一遍，跟三张表逐项比。"""
import os, sys,time,datetime,collections; sys.path.insert(0,os.path.join(os.path.dirname(os.path.abspath(__file__)), '../../门业出纳往来财务模板/程式'))
from linktest import Office
import three
VIEW,WHY,SCOPE=three.VIEW,three.WHY,three.SCOPE
bad=[0]
def ok(n,c,x=''):
    if not c: bad[0]+=1
    print('  ','✔' if c else '✘✘',n,x if not c else '')
class T:
    def __init__(s,p):
        s.o=Office(); t=time.time(); s.d=s.o.open(p,update=False); s.d.calculateAll(); print('打开＋整本重算',round(time.time()-t,1)); s.S=s.d.Sheets.getByName
    def c(s,sh,a): return s.S(sh).getCellRangeByName(a)
    def g(s,sh,a): return s.c(sh,a).getDataArray()
    def set(s,sh,a,v):
        x=s.c(sh,a)
        if v is None: x.String=''; x.clearContents(1|2|4|16)
        elif isinstance(v,str): x.String=v
        else: x.Value=v
    def calc(s):
        t=time.time(); s.d.calculate(); [s.g(x,'A1:N60') for x in ('余额核对','差额明细','月度差额追查')]; return round(time.time()-t,2)
    def check(s,tag):
        print('■',tag,'重算',s.calc(),'秒')
        n=lambda x:x if isinstance(x,(int,float)) else 0
        last=int(s.g('核对辅助','L16')[0][0]); L=s.g('数据录入',f'A4:O{last}'); ents={r[0] for r in s.g('基础资料','F2:F200') if r[0]!=''}; accs=[r[0] for r in s.g('数据录入','C5:C18')]
        st=s.g(three.STAT,'A5:I691'); O=[r for r in st if r[0]=='年度合计'][0][6]; Y=int(s.g(three.STAT,'B2')[0][0])*100+1; Ob=sum(n(r[0]) for r in s.g('数据录入','H5:H18'))
        Q=[]
        for i,r in enumerate(L):
            if i==0: continue
            f,g=n(r[5]),n(r[6]); net=f-g
            if net==0: continue
            try: mo=int(float(r[11])) if r[11]!='' else 0
            except ValueError: mo=0
            if not(190000<mo and 1<=mo%100<=12): mo=0
            Q.append(dict(r=i+4,net=net,d=int(n(r[1])),mo=mo,a=r[2] in accs,acc=r[2],ent=r[8],pl=r[9]))
        day=collections.defaultdict(float)
        for q in Q:
            if not q['a']: day[q['d']]+=q['net']
        flag=any(abs(v)>.004 for v in day.values()) and s.g('核对辅助','L9')[0][0]==1
        for q in Q:
            un=flag and not q['a'] and abs(day[q['d']])>.004; ly=0<q['mo']<Y
            q['k']=(4 if un else 0) if ly else 1 if q['ent']=='' else 2 if q['ent'] not in ents else 3 if not q['mo'] else (4 if un else 0)
            q['c']=0 if q['k']==0 else q['net'] if q['k']==4 else (0 if un else -q['net'])
        tab=s.g('余额核对','B30:L41'); LYs=sum(q['net'] for q in Q if 0<q['mo']<Y); fx=round(O-LYs-Ob,2)
        names=[r[0] for r in s.g('核对辅助','AC3:AC17')]; prev=O; good=True; K=0
        for i,r in enumerate(tab):
            M,D=int(r[0]),int(r[1])
            inn=sum(n(x[3]) for x in st[:680] if x[2]==M)+sum(n(x[5]) for x in L[1:] if x[8] in names and str(x[11]).replace('.0','')==str(M))
            ou=sum(n(x[4]) for x in st[:680] if x[2]==M)+sum(n(x[6]) for x in L[1:] if x[8] in names and str(x[11]).replace('.0','')==str(M))
            gd=[q for q in Q if q['k'] in (0,4)]; K+=inn-ou-sum(q['net'] for q in gd if q['mo']==M)
            x1=sum(q['net'] for q in gd if q['mo']>M and q['d']<=D); x2=sum(q['net'] for q in gd if q['mo']<=M and q['d']>D); B=Ob+sum(q['net'] for q in Q if q['a'] and q['d']<=D)
            e=[prev,inn,ou,prev+inn-ou,x1-x2,prev+inn-ou+x1-x2,B]; e.append(e[5]-e[6]); prev=e[3]
            w=[abs(u-v) for u,v in zip(e,r[2:10])]
            if max(w)>.011: good=False; print('     ',M,[round(z,2) for z in e],r[2:10])
            tot=fx+K+sum(q['c'] for q in Q if q['d']<=D)
            if abs(tot-r[9])>.011: good=False; print('      分解不等',M,tot,r[9])
        ok('12个月逐项等于独立重算、差额＝逐笔合计',good)
        a=s.g('余额核对','A1:L42'); ok('原因合计＝差额',abs(a[24][5]-a[7][10])<.011 and a[24][6][0]=='✔',(a[24][5],a[7][10]))
        M=int(a[4][2]); i=[int(r[0]) for r in tab].index(M); D=int(tab[i][1]); v=VIEW.index(s.g('差额明细','D5')[0][0]); lo=(int(tab[i-1][1]) if i else -1) if s.g('差额明细','F5')[0][0]==SCOPE[1] else -1
        if v==5: E=[(q['r'],q['net'] if q['d']<=D else -q['net']) for q in Q if q['k']==0 and ((q['mo']>M and q['d']<=D) or (q['mo']<=M and q['d']>D)) and q['d']>lo]
        else: E=[(q['r'],q['c']) for q in Q if abs(q['c'])>0 and q['d']<=D and q['d']>lo and v in (0,q['k'])]
        lst=s.g('差额明细',f'B9:N{three.LR1}'); X=[(int(float(r[1])),r[11]) for r in lst if r[0]!='']
        ok(f'明细逐笔一致（{VIEW[v]}，{len(E)} 笔）',X==[(r,x) for r,x in E][:three.LIST] or (len(X)==min(len(E),three.LIST) and all(p[0]==q[0] and abs(p[1]-q[1])<.005 for p,q in zip(X,E))),(len(X),len(E),X[:3],E[:3]))
        h=s.g('差额明细','G5:I5')[0]; ok('明细笔数和合计',h[0]==len(E) and (len(E)>three.LIST or abs(h[1]-sum(x for _,x in E))<.011),h); print('     ',h[2])
        m=s.g('月度差额追查','B6:K37'); ok('月度追查跟余额核对一致',not any(str(r[9]).startswith('※') for r in m[:12])); ok('平台合计＝账户合计',abs(m[31][2]-m[31][7])<.011 and m[31][1]==m[31][6],m[31])
        er=0
        for sh,rg in (('余额核对','A1:L42'),('差额明细',f'A1:N{three.LR1}'),('月度差额追查','A1:K100'),('核对辅助',f'A1:AC{three.HE}')):
            cs=s.c(sh,rg).queryFormulaCells(4); er+=cs.Count
        ok('没有错误值',er==0,er); print('     ',a[8][1]); return Q
    def row(s,r,**k):
        for c,v in k.items(): s.set('数据录入',f'{c}{r}',v)
D0=lambda y,m,d:(datetime.date(y,m,d)-datetime.date(1899,12,30)).days
def ins(t,r,n):
    x=t.S('数据录入'); x.Rows.insertByIndex(r-1,n)
def main(p,w):
    t=T(p)
    try:
        if w=='A':
            t.check('原样 202601')
            for M,v,sc in ((202605,0,0),(202605,0,1),(202602,1,0),(202604,2,1),(202603,3,0),(202602,5,0),(202604,5,1),(202612,0,0)):
                t.set('余额核对','C5',M); t.set('差额明细','D5',VIEW[v]); t.set('差额明细','F5',SCOPE[sc]); t.check(f'{M} {VIEW[v]} {SCOPE[sc]}')
            t.set('余额核对','C31',D0(2026,2,28)); t.set('余额核对','C5',202602); t.set('差额明细','D5',VIEW[0]); t.set('差额明细','F5',SCOPE[0]); t.check('核对日改成月末')
        if w=='B':
            t.set('余额核对','C5',202605); s=t.S('数据录入')
            ins(t,500,3); t.row(501,B=D0(2026,3,5),C='现金',F=1234.56,I='公司',L=202603); t.check('中间插 3 行、录 1 笔正常')
            s.Rows.removeByIndex(999,2); t.check('删 2 行')
            s.Rows.insertByIndex(18,1); t.row(19,B=D0(2026,2,3),C='邮政公户',G=88.8,I='配送',L=202602); t.check('最前面插行')
            r=11600
            t.row(r,B=D0(2026,5,20),C='农发行',F=50000,L=202605,J='聚合'); t.row(r+1,B=D0(2026,5,21),G=700,I='公司',L=202605); t.row(r+2,B=D0(2026,5,22),C='现金',F=10,I='公司 ',L=202605)
            t.row(r+3,B=D0(2026,5,22),C='现金',F=20,I='公司',L=202613); t.row(r+4,B=D0(2026,5,22),C='写错账户',F=30,I='公司',L=202605); t.row(r+5,C='现金',F=40,I='公司',L=202605); t.row(r+6,B=D0(2026,5,23),G=55,L=202605)
            t.check('录 7 笔有毛病的：没归属、没账户、归属多空格、月份写错、账户写错、没日期、三样都没填')
            t.set('差额明细','D5',WHY[3]); t.check('只看公司账户没填')
            t.set('差额明细','D5',VIEW[0]); a=s.getCellRangeByName('A2000:O2100').RangeAddress; s.copyRange(s.getCellRangeByName('A11700').CellAddress,a); t.check('复制 101 行到最后')
            t.set('基础资料','F64','新开的店（70店）'); t.row(11900,B=D0(2026,5,25),C='现金',F=999,I='新开的店（70店）',L=202605); t.check('新增门店（统计表还没有）')
        if w=='C':
            t.set('余额核对','C5',202612); Q=t.check('改之前')
            for q in Q:
                if q['k'] in (1,2): t.set('数据录入',f"I{q['r']}",'明细表')
                if q['k'] and not q['mo']: t.set('数据录入',f"L{q['r']}",int((datetime.date(1899,12,30)+datetime.timedelta(q['d'])).strftime('%Y%m')))
            t.check('归属、月份全部补好'); t.c(three.STAT,'D630').Formula=t.c(three.STAT,'D630').Formula.replace('+260+300',''); t.set('数据录入','H11',0); t.check('再改手工数和年初 15.62'); print('   结果',[r[10] for r in t.g('余额核对','B30:L41')])
            r=11600
            t.row(r,B=D0(2027,1,5),C='现金',F=500,I='公司',L=202612); t.row(r+1,B=D0(2027,1,6),C='现金',F=600,I='公司',L=202701); t.row(r+2,B=D0(2027,1,25),C='现金',F=700,I='公司',L=202612); t.row(r+3,B=D0(2026,12,29),C='现金',G=800,I='配送',L=202701)
            t.check('跨年：12 月业务 1 月收、1 月业务 12 月付'); t.set('差额明细','D5',VIEW[5]); t.check('看跨期')
        if w=='D':
            s=t.S('数据录入'); src=s.getCellRangeByName('A2000:O5999').RangeAddress
            for k in range(4): s.copyRange(s.getCellRangeByName(f'A{11600+k*4000}').CellAddress,src)
            s.copyRange(s.getCellRangeByName('A27600').CellAddress,s.getCellRangeByName('A3000:O5000').RangeAddress)
            s.getCellRangeByName('I12000:I14399').clearContents(1|2|4|16)
            t.set('余额核对','C5',202605); t.check('灌到 29,600 行'); print('     ',t.g('余额核对','G5')[0][0])
            for a,v in (('F29000',77.7),('I29001','公司'),('L29002',202603)):
                t.set('数据录入',a,v); print('   改一格',a,t.calc(),'秒')
            tt=time.time(); t.d.calculateAll(); print('   整本重算',round(time.time()-tt,1))
            s.Rows.insertByIndex(27000,3000); t.check('中间再插 3,000 行（上限跟着变）'); print('     ',t.g('余额核对','G5')[0][0])
    finally: t.o.close()
    print('不通过' if bad[0] else '全部通过',bad[0])
main(sys.argv[1],sys.argv[2])
