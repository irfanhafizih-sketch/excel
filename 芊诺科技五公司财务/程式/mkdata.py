"""把五家公司的原始资料整理成录入本各表的行 → n/entry.json"""
import json,re,sys,os,datetime as dt,collections as C,calendar
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from nap import norm; import custmap,openpyxl
D=dt.date.fromisoformat; J=lambda f: json.load(open('n/'+f)); R2=lambda x: round(x+1e-9,2)
B,W,AP,INV,SET=J('bank.json'),J('wage.json'),J('ap.json'),J('inv.json'),J('set.json')
eom=lambda y,m: dt.date(y,m,calendar.monthrange(y,m)[1]).isoformat()
CO=['芊诺科技','千依文化','知依科技','芊壹科技','之壹科技']; C5={'芊诺':CO[0],'千依文化':CO[1],'知依':CO[2],'芊壹':CO[3],'之壹':CO[4]}; SH='共用'
FULL={'芊诺科技':'深圳芊诺科技有限公司','千依文化':'深圳宝安区千依文化传媒工作室（个体工商户）','知依科技':'东莞知依科技有限公司','芊壹科技':'东莞市芊壹科技有限公司','之壹科技':'深圳之壹科技有限公司'}
ACC={'芊诺':'芊诺民生银行','千依文化':'千依文化工商银行','知依':'知依工商银行','芊壹':'芊壹工商银行','之壹':'之壹工商银行'}; LS='李三元备用金卡'
own=lambda w: next((k for k,v in (('芊诺','深圳芊诺科技'),('知依','东莞知依科技'),('千依文化','千依文化传媒'),('芊壹','芊壹科技有限'),('之壹','深圳之壹科技')) if v in w),None)
ZJ=[]; FY=[]; XS=[]; ZL=[]; GZ=[]; SG=[]; WT=[]; NOTE=C.defaultdict(list); UNIT={}; 
def unit(n,t):
    if n and n not in UNIT: UNIT[n]=t
    return n
def zj(d,memo,cat,acc,amt,u='',e='',peer='',co='',note='',src=''):
    ZJ.append(dict(d=d,memo=memo[:60],cat=cat,u=u,e=e,co=co,acc=acc,inn=R2(amt) if amt>0 else None,out=R2(-amt) if amt<0 else None,peer=peer,note=note,src=src))
# ───────── 订单
S,CU=custmap.load(); 
STAFF={w['n'] for w in W}; FIXN={'沈少茹':'沈少如','古丽娜':'古丽那'}
def isale(x):
    n,w=x['name'],x['way'] or ''; p=x['price'] if isinstance(x['price'],(int,float)) else None
    if any(k in w for k in('出售','购买','印刷')): return 1
    if w: return 0
    if any(k in n for k in('定制','开模','打样','手环','库存','花卡','外盒','钥匙扣','彩盒','挂绳','礼品盒','仓储费','香港运费')): return 1
    return 1 if (p and p>5.2 and p<1000 and '颜人中' in n) or n[:3] in('无限极','小芒 ','丛台酒','周柏豪') else 0
def prod(x,s):
    n=x['name']+str(x['model'] or ''); w=x['way'] or ''; p=x['price'] if isinstance(x['price'],(int,float)) else 0
    if '丢失' in w and '租赁' not in w or x['r']==153: return '丢失赔付'
    if '运输' in w or '运费' in n or '仓储' in n: return '运输仓储费'
    if any(k in n for k in('控台','充电台')) or '控台' in w: return '控台充电台'
    if '手环' in n: return '手环'
    if any(k in n for k in('开模','打样','模具','CNC')): return '模具打样费'
    if any(k in n for k in('彩盒','挂绳','礼品盒','花卡','外盒','钥匙扣','棒帽','电池盖','印刷')) or '印刷' in w: return '包装配件'
    if s: return '荧光棒（定制）' if p>12 or '定制' in n else '荧光棒（出售）'
    return '荧光棒（租赁）'
CANCEL={24,39,177,181,190}; DEP=[]
for x in S:
    s=isale(x); a=x['amt'] or 0; qr=x['qty'] if isinstance(x['qty'],(int,float)) and x['qty'] else None; can=x['r'] in CANCEL
    if not a and not can and not qr: 
        NOTE['订单没有数量金额'].append((x['r'],x['name'])); 
    q=qr or (x['sent'] if isinstance(x['sent'],(int,float)) else None) or 1; co=C5.get(x['co'],SH); cu=unit(CU[x['r']],'客户')
    b=[]
    if can: b.append(f"取消，原金额 {x['amt'] or 0:,.2f}" if x['amt'] else '取消'); a=0
    if x['way']: b.append(str(x['way']))
    if x['model']: b.append('型号 '+str(x['model']).replace('\n',' ')[:20])
    if x['sent']: b.append('发货 '+str(x['sent']).replace('\n','/')[:60])
    if x['paytxt']: b.append('收款 '+str(x['paytxt']).replace('\n','/')[:80])
    if x['inv']: b.append('发票 '+str(x['inv']).replace('\n','/')[:50])
    for k,t in(('profit','项目利润'),('vol','志愿者'),('cash','返现')):
        v=x[k]
        if v not in(None,''): b.append(f"{t} {v:g}" if isinstance(v,(int,float)) else f"{t} "+str(v).replace('\n','/')[:40])
    if x['follow']: b.append('跟场 '+x['follow'])
    e=FIXN.get(x['sales'],x['sales']) or ''; 
    if e: STAFF.add(e)
    rec=dict(d=x['d'],co=co,cu=cu,ev=x['name'].replace('\n',' ')[:40],e=e,p=prod(x,s),q=q,amt=R2(a),note='；'.join(b)[:250],r=x['r'],m=int(x['d'][5:7]))
    (XS if s else ZL).append(rec)
    if x['r']==x['head'] or 1:
        for d,v in x['pays']:
            if d<'2026-01-01' and v>100: DEP.append((x['r'],cu,d,v,x['name'],co))
tot=lambda L: R2(sum(r['amt'] for r in L)); print('销售单',len(XS),tot(XS),'租赁单',len(ZL),tot(ZL),'合计',R2(tot(XS)+tot(ZL)))
print('2025年已收定金',R2(sum(x[3] for x in DEP)),len(DEP),[(r,n[:8],d[2:],v) for r,c,d,v,n,co in DEP])
CUSTS={k for k,v in UNIT.items()}
# ───────── 应付账单：供应商名对应
APU={'深圳市博奥创新科技有限公司':'深圳市博奥光电科技有限公司','东莞市厚街博达五金店':'东莞市厚街博达五金店','东莞市江胜纸品有限公司':'东莞市江胜纸品包装有限公司','楚韵科技（深圳）有限公司':'深圳市扬大电子有限公司','东莞市太义电子有限公司:':'东莞市太义电子有限公司'}
def apu(k):
    if k in APU: return APU[k]
    for a,b in(('赤然','东莞市万江赤然电子厂'),('红升','东莞市万江红升塑料制品厂'),('镇东','东莞市寮步青松纸制品厂'),('泰旭','金华市岚梦织带有限公司'),('内江','深圳市创界五金制品有限公司'),('长艺','东莞市石排文昊电子加工厂')):
        if a in k: return b
    return k
APCAT={'工厂房租':'房租','物流':'租赁物流运费','加工费':'加工费','石排模具':'模具费','石凯模具费定金':'模具费','彩盒':'包装印刷费','中堂纸箱':'包装印刷费','气泡袋':'包装印刷费','胶袋':'包装印刷费','不干胶标签':'包装印刷费','广告纸':'包装印刷费','王力宏广告纸':'包装印刷费','道滘镇丝印':'加工费','超声波':'设备工具'}
SUP={}
for a in AP:
    u=apu(a['k']); s=SUP.setdefault(u,dict(bill=0,paid=0,open=0)); 
    for m,v in a['m'].items(): 
        FY.append(dict(d=eom(2026,int(m)),u=unit(u,'供应商'),cat=APCAT.get(a['biz'],'材料货款'),amt=v,co='',memo=f"{int(m)}月账单 {a['biz']}",note=('应付表名称：'+a['name'][:30]) if norm(a['name'])!=u else '',src='应付')); s['bill']+=v
    s['paid']+=a['paid']; s['open']+=a['open']
# ───────── 银行流水分类
SSP=lambda b: b['zhai']; DROP=set(); PAIR=C.defaultdict(list)
for i,b in enumerate(B):
    if own(b['who']) and b['inn']: DROP.add(i)
SSAMT={'之壹':{9337.61,6624.67,5270.36,3868.36,352.8,358.08},'千依文化':{1767.12,3534.24},'知依':{1379.98,1387.14,1566.18,88.16,88.32,176.4,179.04},'芊壹':{1370.43,1377.59,1556.63,176.4,179.04}}
PIT={'之壹':{61.86,61.84,164.72,164.73,325.14,386.63,121.65},'千依文化':{300.0},'知依':{282.22,490.75,739.04,1563.44,741.85,320.18,598.63,591.96},'芊壹':{1249.35,1055.59,150.0,218.52,585.84,496.6}}
SSPAY=C.defaultdict(float); PITPAY=C.defaultdict(float)
EMP=STAFF-{'李三元'}; WL={'李喜元','李昆','叶文通','胡廉栋','刘普佳','李俊锦','田治双','古丽那','喻复平','潘启英','韦雪丽','李霞','周丹'}
wl=lambda n: unit(n+'（往来）','其他')
SETPAY={('之壹','02-05',3275.26):'李俊锦',('芊诺','02-07',5347.28):'田治双',('芊诺','02-07',6579.02):'古丽那',('芊诺','07-20',10989.9):'古丽那',('芊诺','04-29',3957.0):'古丽那',('芊诺','04-29',1341.79):'田治双',('知依','02-06',7597.93):'叶文通',('之壹','02-06',4297.0):'刘普佳',('之壹','05-18',1098.19):'胡廉栋',('芊诺','07-15',4391.76):'潘启英'}
def cls(b):
    """→ (类别, 往来单位, 员工, 对方账户)"""
    w,z,co=b['who'],b['zhai'],b['co']; n=norm(w); o=b['out']>0; k=(co,b['d'][5:],round(b['out'] or b['inn'],2))
    if own(w): return '内部转账','','',ACC[own(w)]
    if w=='李三元': return '内部转账','','',LS
    if '取款' in z or (co=='千依文化' and not w and b['d'] in('2026-05-23','2026-05-24')) or (co=='知依' and not w and b['d']=='2026-05-07' and '备用金' in z): return '内部转账','','',LS
    if k in SETPAY: return '员工借支',wl(SETPAY[k]),'',''
    if not w and '备用金' in z: return '员工借支',unit('知依取现备用金（去向待补）','其他'),'',''
    if '国库' in z or '预算收入' in w or w=='暂收款' or '社保' in z[:4]:
        a=round(b['out'] or b['inn'],2); m=int(b['d'][5:7])
        if '个人所得税' in z or a in PIT.get(co,()): PITPAY[co,m]+=b['out']; return '交社保个税','','',''
        if '保险' in z or '社保' in z+w or a in SSAMT.get(co,()): SSPAY[co,m]+=b['out']; return '交社保个税','','',''
        return '税费','','',''
    if any(q in z+w for q in('手续费','收费','服务费','年费','开户费','工本费','工行证书')) and (not w or '银行' in w or '工行' in w or '工本' in w or '客户证书' in w): return '银行手续费','','',''
    if '利息' in z or z=='结息': return '利息收入','','',''
    if n=='林花相' or n=='张静' or (not w and '工资' in z) or w=='中国民生银行代付过渡户': return '发工资','','银行批量代发',''
    if n in EMP or n in('刘瑾涵','苏永安','潘增亮'):
        if n=='潘增亮' : return '其他往来款',unit('潘增亮','其他'),'',''
        if n=='苏永安': return '包装印刷费',unit('佛山市南海中欣美印商贸中心','供应商'),'',''
        if any(q in z for q in('备用金','借款','还款','账户已销户','贷记')): return '员工借支',wl(n),'',''
        STAFF.add(n); return '发工资','',n,''
    if n in CUSTS:
        t=C.Counter(r['m'] is not None and ('收租金' if r in ZL else '收销售货款') for r in XS+ZL if r['cu']==n).most_common(1)[0][0]
        return ('退客户款' if o else t),n,'',''
    if n in SUP: return '付供应商货款',n,'',''
    if b['inn'] and n in('深圳美角科技有限公司','广东英格数字传媒有限公司'): return '其他收入',unit(n,'客户'),'',''
    if '曾韬' in n: return '其他往来款',unit('曾韬','其他'),'',''
    if b['inn'] and b['inn']<10: return '其他收入','','',''
    P=[('差旅费',('携程','美团')),('外包服务费',('灵狐','贝小贝','杰邦','龙木羽','追光社','姣杰','源创','乐悠悠')),('租赁物流运费',('跨越','小蜗牛','和宏','君诚','瑞平达','港通达','货拉拉','柿柿程','旭川','高佳','电商管家')),('快递运费',('顺丰',)),
       ('房租',('合悦兴','友诚')),('律师诉讼费',('律师',)),('财税咨询费',('互帮','博锐兴')),('通讯费',('电信','腾讯云')),('模具费',('模具',)),('加工费',('加工厂','加工店','赤然','红升','林音')),('办公费',('网银在线','明胜','搬运帮')),
       ('包装印刷费',('包装','纸品','纸箱','胶粘','彩诗','印刷','中欣美印')),('业务招待费',('酒业',))]
    if b['inn'] and not b['out'] and n not in {norm(x['who']) for x in B if x['out']}: return '收销售货款',unit(n,'客户'),'',''
    for c,ks in P:
        if any(q in n for q in ks): return c,unit(n,'供应商'),'',''
    if '酒业' in n: return '收销售货款',unit(n,'客户'),'',''
    return '材料货款',unit(n,'供应商'),'',''
LSB=[]
for i,b in enumerate(B):
    if i in DROP: continue
    cat,u,e,peer=cls(b); a=(b['inn'] or 0)-(b['out'] or 0)
    if not a: NOTE['银行0元行'].append((b['co'],b['row'])); continue
    w=re.sub(r'\d{7,}','',b['who']); z=re.sub(r'\d{7,}','',b['zhai']).strip(); memo=(w+' '+z).strip() or '（银行没写摘要）'
    if cat=='内部转账' and a>0: # 李三元转进公司 → 从李三元卡转出
        zj(b['d'],'李三元 '+z,cat,LS,-a,peer=ACC[b['co']],src='银行'); LSB.append([b['d'],-a,b['co'],0]); continue
    if peer==LS: LSB.append([b['d'],-a,b['co'],0])
    co=C5['之壹'] if cat=='律师诉讼费' and '之壹' in z else ''
    zj(b['d'],memo,cat,ACC[b['co']],a,u,e,peer,co,src='银行')
# ───────── 李三元个人明细（2026）
wb=openpyxl.load_workbook('in/各项数据明细/对私个人支出明细.xlsx',data_only=True); ws=wb.worksheets[0]; mon=0; last=None; LG=[]
for r in range(302,ws.max_row+1):
    a,i,o,t=[ws.cell(r,c).value for c in(1,2,3,4)]; s=str(a or '')
    m=re.search(r'2026年(\d+)月',s); 
    if m: mon=int(m[1]); last=dt.date(2026,mon,1); continue
    if '凭证时间' in s or '合计' in s or not t or re.fullmatch(r'-?[\d.]+',str(t).strip()) or '志愿者费用' in str(t) and not a: continue
    if isinstance(a,dt.datetime): d=a.date()
    elif isinstance(a,(int,float)): d=dt.date(1899,12,30)+dt.timedelta(int(a))
    else:
        q=re.findall(r'(\d+)月(\d+)',s); q2=re.search(r'[-—](?:\d+月)?(\d+)',s)
        d=dt.date(2026,int(q[0][0]),int(q2[1]) if q2 else int(q[0][1])) if q else (dt.date(2026,mon,calendar.monthrange(2026,mon)[1]) if re.match(r'\d+月$',s) else last)
    last=d; num=lambda v: float(v) if isinstance(v,(int,float)) else 0.0
    LG.append([r,d.isoformat(),num(i),num(o),str(t).strip(),0])
SKIPIN=('转李三元','转入李三元','转李三元','李三元收款','芊诺工资形式','芊诺转','芊诺科技','千依','收到千依','结算卡取现','之壹备用金转出')
INFLOW={652,660,665,671}   # 收入写在支出栏的行
def take(v,d,tol=9):
    dd=lambda x: abs((D(x[0])-D(d)).days)
    for lim in (1,tol):
        h=[x for x in LSB if not x[3] and abs(x[1]-v)<.01 and dd(x)<=lim]
        if h: x=min(h,key=dd); x[3]=1; return x
        for q in sorted({x[0] for x in LSB if not x[3] and dd(x)<=min(lim,4)}):
            g=[x for x in LSB if not x[3] and x[0]==q and (x[1]>0)==(v>0)]
            if len(g)>1 and abs(sum(x[1] for x in g)-v)<.01:
                for x in g: x[3]=1
                return g[0]
LCAT=[(('返点','公关'),'客户返点'),(('志愿者',),'志愿者及现场人工'),(('灯光师','马甲'),'现场服务费'),(('聚餐','吃饭','茶','乌龟','龟粮','接待','餐费','送礼','吃'),'业务招待费'),(('出差','差旅','酒店','商旅'),'差旅费'),(('律师','诉讼','法院','调解','罚款'),'律师诉讼费'),
      (('样品','应援棒','打样','喷油','视频制作','设计','渲染','模具','开发费','外观','软板','周杰伦','陈嘉桦','星空'),'样品设计打样费'),(('快递','顺丰','货拉拉','跑腿','专车','运费','到付','物流','卸货','搬运'),'快递运费'),(('加工费',),'加工费'),
      (('反光纸','胶袋','OPP','制板','贴纸','海报','挂绳','弹簧','灯珠','碎纸片','胶水','标签','封箱','卡龙线','充电台','亚克力','遥控器','转接头','棒子','物料','金属'),'材料货款'),(('专利','商标'),'知识产权费'),(('BOSS','Boss','直聘'),'招聘费')]
for g in LG:
    r,d,i,o,t,_=g
    if r in INFLOW: i,o=o,0
    if r==700: pass
    # 银行已经记过的转进、转出
    if i and any(k in t for k in SKIPIN) and take(i,d): 
        if not o: continue
        i=0
    if o and any(k in t for k in('还款','存入芊诺','还入芊诺')) and any(k in t for k in('芊诺','千依')) and take(-o,d): continue
    a=i-o
    if r in(661,): pass
    if '李霞社保' in t: cat,u=('代收代交社保',''); 
    elif '王存超' in t: cat,u=('其他收入',unit('王存超','客户'))
    elif '之壹备用金转出' in t: cat,u=('员工借支',wl('李喜元'))
    elif '李昊款' in t: cat,u=('收销售货款','李昆（李昊香港定制款代收）')
    elif '沄舍民谣集市' in t and i: cat,u=('收租金','潘潘（沄舍民谣集市）')
    elif '胡廉栋客户转定金' in t: cat,u=('收销售货款',unit('待补客户（胡廉栋 11月定金）','客户'))
    elif '金鑫晖' in t: cat,u=('付供应商货款','深圳市金鑫晖光电有限公司')
    elif '专车运输退款' in t: cat,u=('快递运费','')
    elif any(k in t for k in('借','预支','提成','转李昆','微信转','收李昆','喻复平','喻福平','李喜元','周丹','还工厂','詹总','李新民')) and not any(k in t for k in('工资）收','送礼','荔枝')) or '补贴' in t or '12月份工资' in t:
        n=next((k for k in('李昆','叶文通','胡廉栋','刘普佳','李喜元','喻复平','潘启英','刘瑾涵','莫斯','李新民') if k in t),None) or ('喻复平' if '喻福平' in t else '詹总、周丹' if '周丹' in t and '詹' in t else None)
        if '志愿者支出' in t: cat,u=('志愿者及现场人工','')
        elif '周丹携程' in t: cat,u=('差旅费','')
        elif n in('刘瑾涵','潘启英') and '工资' in t: cat,u=('发工资','')
        elif n=='莫斯': cat,u=('发工资','')
        elif n=='李新民': cat,u=('员工借支',unit('李新民（往来）','其他'))
        elif n=='詹总、周丹': cat,u=('其他往来款',unit('詹总、周丹（6月24日支付宝10万）','其他'))
        elif n: cat,u=('员工借支',wl(n))
        else: cat,u=('其他往来款',unit('李三元私人借还（待分清）','其他'))
    elif i: cat,u=('其他往来款',unit('李三元卡收入（来源待补）','其他')); NOTE['李三元卡收入没配到银行'].append((r,d,i,t))
    else:
        cat=next((c for ks,c in LCAT if any(k in t for k in ks)),None) or '办公费'; u=''
    e=next((k for k in('刘瑾涵','潘启英','莫斯') if k in t),'') if cat=='发工资' else ''
    if e: STAFF.add(e)
    zj(d,t.replace('\n',' '),cat,LS,a,u,e,co=SH if cat not in('发工资',) else '',src='个人卡')
NOTE['银行转李三元但个人明细没写']=[(x[0],x[2],x[1]) for x in LSB if not x[3]]
# ───────── 工资表
STF={}
for w in W:
    n=FIXN.get(w['n'],w['n']); g=w['gross']; nt=''
    if not g: g=R2(w['net']+w['ss']+w['gjj']+w['tax']+w['leave']); nt='原表没写应发，按实发＋扣款补'
    GZ.append(dict(d=f"2026-{w['m']:02d}-01",co=C5[w['co']],n=n,base=g,ded=w['leave'] or None,ss=w['ss'] or None,tax=w['tax'] or None,ssc=None,note=nt,net=w['net'])); STF.setdefault(n,[w['join'],w['left'],set()])[2].add((w['co'],w['m'])); 
    if w['left']: STF[n][1]=w['left']
ws=C.defaultdict(float); wt=C.defaultdict(float)
for w in W: ws[w['co'],w['m']]+=w['ss']; wt[w['co'],w['m']]+=w['tax']
for (co,m) in sorted(set(SSPAY)|set(PITPAY),key=lambda k:(k[1],k[0])):
    v=R2(SSPAY[co,m]+PITPAY[co,m]-ws[co,m]-wt.get((co,m-1),0)) if m<12 else 0
    if v: GZ.append(dict(d=f"2026-{m:02d}-01",co=C5[co],n='公司承担社保',base=None,ded=None,ss=None,tax=None,ssc=v,note=f"银行交社保 {SSPAY[co,m]:,.2f}、个税 {PITPAY[co,m]:,.2f}，减去工资表代扣的",net=0))
# ───────── 差旅、提成结算
SK=re.compile('合计|应发|余额|底薪|补贴|基本工资|结余|已发'); seen=set(); key=lambda s: re.sub(r'[\s⏎/.\-]','',s)
def ordco(p):
    a=re.split(r'[\s⏎]',p.strip())[0]; k=re.sub(r'[\d.\-⏎\s]','',p.replace(a,''))[:2]
    h={C5.get(x['co']) for x in S if x['name'].startswith(a[:3]) and k and k in x['name'] and x['co'] in C5}
    return h.pop() if len(h)==1 else SH
for a in SET:
    if not a['who'] or SK.search(a['raw'].split('|')[0]) or not a['proj'] or SK.search(a['proj']) or not(a['self'] or a['comm']): continue
    n=FIXN.get(a['who'],a['who']); k=(n,key(a['proj']))
    if (n,a['m'])==('田治双',6) or (n=='潘启英' and a['m']!=6): NOTE['已在工资表里的结算'].append((n,a['m'],a['self'],a['comm'])); continue
    if (k,'c') in seen: a['comm']=0
    if (k,'s') in seen: a['self']=0
    if a['comm']: seen.add((k,'c'))
    if a['self']: seen.add((k,'s'))
    p=a['proj'].replace('\n',' ')[:40]; co=ordco(a['proj'])
    for v,c in((a['self'],'差旅费'),(a['comm'],'项目提成')):
        if v: FY.append(dict(d=eom(2026,a['m']),u=wl(n),cat=c,amt=R2(v),co=co,memo=f"{a['m']}月结算 {n} {p}",note='',src='结算'))
print('结算',R2(sum(f['amt'] for f in FY if f['src']=='结算')),sum(f['src']=='结算' for f in FY),'定到公司',sum(f['src']=='结算' and f['co']!=SH for f in FY))
# ───────── 供应商：1~4月等没有账单的付款补一笔账单
ALIAS={'深圳市博奥创新科技有限公司':'深圳市博奥光电科技有限公司','深圳市博奥创新技术有限公司':'深圳市博奥光电科技有限公司','博罗县石湾镇文昊电子加工厂':'东莞市石排文昊电子加工厂'}
for z in ZJ:
    if z['u'] in ALIAS: z['note']=((z['note'] or '')+f" 收款方：{z['u']}").strip(); z['u']=ALIAS[z['u']]; z['cat']='付供应商货款'
PAY=C.defaultdict(list)
for z in ZJ:
    if z['cat']=='付供应商货款': PAY[z['u']].append((z['d'],(z['out'] or 0)-(z['inn'] or 0)))
BO='深圳市博奥光电科技有限公司'
for u,s in SUP.items():
    L=sorted(PAY.get(u,[])); t=sum(v for _,v in L); s['bank']=R2(t); ex=R2(t-s['paid']); s['ex']=ex
    if ex<0.01: 
        if ex<-0.01: NOTE['应付表已付比银行多'].append((u,s['paid'],s['bank'],ex))
        continue
    left=ex; by=C.OrderedDict()
    for d,v in L:
        x=min(left,v) if v>0 else v
        if left<=0.005: break
        by[d[:7]]=by.get(d[:7],0)+x; left=R2(left-x)
    c=next((f['cat'] for f in FY if f['u']==u),'材料货款' if '跨越' not in u else '租赁物流运费')
    for ym,v in by.items():
        if abs(v)>.005: FY.append(dict(d=eom(2026,int(ym[5:])),u=u,cat=c,amt=R2(v),co='',memo='应付表里没有这笔账单，按付款金额补记',note='拿到对账单后可以改',src='补记'))
print('补记账单',sum(f['src']=='补记' for f in FY),R2(sum(f['amt'] for f in FY if f['src']=='补记')))
# ───────── 建账前（2025年）的收款
AR=C.defaultdict(float); RC=C.defaultdict(float)
for r in XS+ZL: AR[r['cu']]+=r['amt']
for z in ZJ:
    if z['cat'] in('收租金','收销售货款','退客户款'): RC[z['u']]+=(z['inn'] or 0)-(z['out'] or 0)
dep=C.defaultdict(float)
for r,cu,d,v,n,co in DEP: dep[cu]+=v
json.dump(dict(co=CO,full=FULL,acc=ACC,ls=LS,XS=XS,ZL=ZL,ZJ=sorted(ZJ,key=lambda z:z['d']),FY=sorted(FY,key=lambda f:f['d']),GZ=GZ,DEP=DEP,SUP=SUP,UNIT=UNIT,STF={k:[v[0],v[1],sorted(v[2],key=str)] for k,v in STF.items()},STAFF=sorted(STAFF|{'银行批量代发','公司承担社保'}),AR=AR,RC=RC,dep=dep,NOTE=NOTE),open('n/entry.json','w'),ensure_ascii=False)
if __name__=='__main__':
    G=C.defaultdict(lambda:[0,0.0])
    for z in ZJ: g=G[z['cat']]; g[0]+=1; g[1]+=(z['inn'] or 0)-(z['out'] or 0)
    print('资金',len(ZJ),{k:(v[0],round(v[1])) for k,v in sorted(G.items(),key=lambda t:t[1][1])}); print('单位',len(UNIT),'员工',len(STAFF),'费用',len(FY),'工资',len(GZ))
    for k,v in NOTE.items(): print('◇',k,len(v),v[:14])
    print('客户余额',[(k,R2(AR.get(k,0)-RC.get(k,0)-dep.get(k,0))) for k in sorted(set(AR)|set(RC)) if abs(AR.get(k,0)-RC.get(k,0)-dep.get(k,0))>1])
