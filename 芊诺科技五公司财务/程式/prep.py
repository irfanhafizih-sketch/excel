"""n/entry.json → 录入本要填的行 n/data.json"""
import json,os,sys,re,collections as C
os.chdir('/tmp/claude-0/s/125538907429/scratchpad/yc'); E=json.load(open('n/entry.json')); R2=lambda x: round(x+1e-9,2)
CO,SH=E['co'],'共用'; PRE='建账前（2025年）往来'
def pr(x):
    x['q']=round(x['q'],4); q=x['q']; a=x['amt']; p=x.get('price')
    p=round(p,4) if isinstance(p,(int,float)) else p; x['note']=re.sub(r'\d+\.\d{5,}',lambda m: f'{float(m[0]):.2f}',x.get('note') or '')
    if isinstance(p,(int,float)) and abs(R2(q*p)-a)<.005: x['pr']=p; x['amt']=None
    x['co']=x['co'] if x['co'] in CO else SH; return x
P={x['r']:x['price'] for x in json.load(open('n/sales.json'))}
for L in (E['XS'],E['ZL']):
    for x in L: x['price']=P[x['r']]; pr(x)
    L.sort(key=lambda x:(x['d'],x['r']))
for z in E['ZJ']: z['co']=z['co'] if z['co'] in CO else None
for f in E['FY']: f['co']=f['co'] if f['co'] in CO else None
cats=[('收销售货款','收款','','','','','客户付的货款'),('收租金','收款','','','','','客户付的租金、全包款'),('退客户款','收款','','','','','退给客户的'),
 ('付供应商货款','付款','','','','','有对账单的供应商；欠款在【费用登记】记'),('供应商退款','付款','','','','','供应商退回来的'),
 ('收租赁押金','押金','','','','',''),('退租赁押金','押金','','','','','')]
def fy(n,seg,co,it,sm=''): cats.append((n,'费用',seg,co,it,'',sm))
for a in [('材料货款','公共',SH,'主营业务成本','灯珠、电池、塑料件、棒子等材料'),('加工费','公共',SH,'主营业务成本','外发加工、组装、丝印'),('模具费','公共',SH,'主营业务成本','开模'),('包装印刷费','公共',SH,'主营业务成本','彩盒、纸箱、贴纸、胶袋'),
 ('租赁物流运费','租赁',SH,'主营业务成本','跨越等大件运费'),('志愿者及现场人工','租赁',SH,'主营业务成本',''),('现场服务费','租赁',SH,'主营业务成本','灯光师、马甲等'),('设备工具','公共',SH,'管理费用','不当资产的小设备'),
 ('电池耗材','租赁',SH,'主营业务成本',''),('包装材料','销售',SH,'主营业务成本',''),('项目提成','公共',SH,'销售费用','按差旅提成结算表'),('客户返点','公共',SH,'销售费用',''),('差旅费','公共',SH,'销售费用','携程、美团、个人报销'),('快递运费','公共',SH,'销售费用','小件快递、货拉拉'),
 ('样品设计打样费','公共',SH,'销售费用',''),('演出场地摊位费','销售',SH,'销售费用',''),('平台服务费','公共',SH,'销售费用',''),('广告推广费','公共',SH,'销售费用',''),('临时人工','公共',SH,'销售费用',''),
 ('外包服务费','公共',SH,'管理费用','服务公司、人力资源公司的服务费'),('房租','公共',SH,'管理费用',''),('水电费','公共',SH,'管理费用',''),('办公费','公共',SH,'管理费用',''),('通讯费','公共',SH,'管理费用',''),('车辆费用','公共',SH,'管理费用',''),('业务招待费','公共',SH,'管理费用',''),
 ('律师诉讼费','公共',SH,'管理费用',''),('财税咨询费','公共',SH,'管理费用',''),('招聘费','公共',SH,'管理费用',''),('知识产权费','公共',SH,'管理费用',''),('代收代交社保','公共',SH,'管理费用','别人挂靠交社保付回来的钱，记在收入栏，冲减社保'),('其他费用','公共',SH,'管理费用',''),
 ('银行手续费','公共','跟账户','财务费用',''),('利息支出','公共','跟账户','财务费用',''),('税费','公共','跟账户','税金及附加','增值税、附加、印花税等实际交的'),('企业所得税','公共','跟账户','所得税费用',''),('罚款滞纳金','公共','跟账户','营业外支出','')]: fy(*a)
cats+=[('利息收入','收入','公共','跟账户','财务费用','',''),('其他收入','收入','公共',SH,'其他业务收入','',''),('处置资产收入','收入','公共',SH,'营业外收入','',''),('发工资','发工资','','','','',''),('交社保个税','社保个税','','','','',''),
 ('员工借支','往来款','','','','','备用金、预支、提成款，跟【费用登记】的结算冲'),('其他往来款','往来款','','','','',''),('借款','借款','','','','',''),('股东投入','股东投入','','','','',''),('股东取款','股东取款','','','','',''),('付设备款','资产购置','','','','',''),('内部转账','内部转账','','','','','五家公司之间、跟备用金卡之间互转，只记一行')]
have={c[0] for c in cats}; used={z['cat'] for z in E['ZJ']}|{f['cat'] for f in E['FY']}; assert used<=have,used-have
TPL={}
goods=[]; T=[('荧光棒（租赁）','租赁','支'),('荧光棒（出售）','出售','支'),('荧光棒（定制）','定制','支'),('手环','出售','个'),('包装配件','配件','个'),('模具打样费','服务','项'),('控台充电台','租赁','台'),('丢失赔付','赔付','支'),('运输仓储费','服务','项')]
for i,(n,c,u) in enumerate(T,1): goods.append(dict(A=f'P{i:02d}',B=n,C=c,E=u,J='否'))
gs={x['p'] for x in E['XS']+E['ZL']}; assert gs<={g[0] for g in T},gs
# 建账前（2025年）的收款
SG=[]; v=lambda d,no,memo,u,dr=None,cr=None: SG.append(dict(d=d,no=no,memo=memo[:60],km='1221 其他应收款' if u==PRE else '1122/2202 往来单位货款',u=u,dr=dr and R2(dr),cr=cr and R2(cr)))
for r,cu,d,a,n,co in sorted(E['DEP']): v('2026-01-01',1,f'2026年订单在{d}已收的定金（建账前收的）{n[:10]}',cu,cr=a)
v('2026-01-01',1,'2026年订单在2025年12月已收的定金（建账前收的）',PRE,dr=sum(x[3] for x in E['DEP']))
RC=[z for z in E['ZJ'] if z['cat'] in('收租金','收销售货款')]
def pre(u,amt,d): 
    m=int(d[5:7]); no=2 if m==1 else 1
    v(d,no,f'今年收到的2025年业务款 {u[:16]}',u,dr=amt); return m
PR=[('海南中晟文体集团有限公司',42250,'01'),('内蒙古故乡的云文化演艺有限公司',38000,'01'),('成都非米文化传播集团有限公司',24500,'01'),('我们创造（北京）文化传播有限公司',17500,'01'),('纯米科技（上海）股份有限公司',11680,'01'),('上海橙石影视文化有限公司',7350,'01'),('杭州电光火石文化发展有限公司',10500,'01'),('踢抖文化经纪（上海）有限公司',392210,'01'),('江苏他石文化传媒有限公司',36050,'01'),('北京棋乐忱艺科技有限公司',7000,'02'),('上海肯索廷贸易有限公司',551162,'03'),('朝日慕羽（杭州）企业管理咨询有限公司',10000,None)]
G=C.defaultdict(float); LIST=[]
for u,a,m in PR:
    if m is None: m=max(z['d'][5:7] for z in RC if z['u']==u)
    assert sum(z['inn'] or 0 for z in RC if z['u']==u and z['d'][5:7]<=m)>=a-1e-6,(u,a,[(z['d'],z['inn']) for z in RC if z['u']==u])
    d={'01':'2026-01-31','02':'2026-02-28','03':'2026-03-31'}.get(m) or f'2026-{m}-28'; pre(u,a,d); G[d]+=a; LIST.append((u,a,d))
for d,a in G.items(): v(d,2 if d[5:7]=='01' else 1,'今年收到的2025年业务款（转出，不算今年客户的预收）',PRE,cr=a)
SG.sort(key=lambda x:(x['d'],x['no'],x['dr'] is None))
E['UNIT'][PRE]='其他'
for a in json.load(open('n/inv.json')):
    if a['io']=='出':
        k=re.sub('（个体工商户）','',str(a['v'][7]).replace('(','（').replace(')','）')).strip()
        E['UNIT'].setdefault(k,'客户')
for x in E['ZJ']+E['FY']:
    if x['u']: E['UNIT'].setdefault(x['u'],'供应商')
# 同一天里排一下先后：各账户照流水次序，互转的先收后付，余额不出现假的负数
bal=C.defaultdict(float); bal.update({E['acc'][k]:o for k,o in (('芊诺',7769.14),('千依文化',569.37),('知依',30337.66),('芊壹',0),('之壹',11544.39))}); out=[]; days=C.OrderedDict()
for z in E['ZJ']: days.setdefault(z['d'],C.OrderedDict()).setdefault(z['acc'],[]).append(z)
amt=lambda z:(z['inn'] or 0)-(z['out'] or 0)
for d,Q in days.items():
    while any(Q.values()):
        H=[q[0] for q in Q.values() if q]
        ok=[z for z in H if bal[z['acc']]+amt(z)>=-.005 or z['acc']==E['ls']]
        z=min(ok or H,key=lambda z:(0 if amt(z)>0 else 1 if z['peer'] else 2, -bal[z['acc']])); Q[z['acc']].pop(0); bal[z['acc']]+=amt(z)
        if z['peer']: bal[z['peer']]-=amt(z)
        out.append(z)
E['ZJ']=out; print('余额',{k:round(v,2) for k,v in bal.items()})
AL={'深圳市博奥创新科技有限公司':'深圳市博奥光电科技有限公司','深圳市博奥创新技术有限公司':'深圳市博奥光电科技有限公司','博罗县石湾镇文昊电子加工厂':'东莞市石排文昊电子加工厂','东莞市厚街博达五金加工店':'东莞市厚街博达五金店'}
for k,v2 in AL.items(): E['UNIT'][k]='供应商'; assert v2 in E['UNIT'],v2
units=[dict(A='零售客户',B='客户')]+[dict(A=k,B=t) for t in('客户','供应商','其他') for k,q in sorted(E['UNIT'].items()) if q==t]
for u in units:
    if u['A'] in AL: u['L']=AL[u['A']]
cnt=C.Counter(z['e'] for z in E['ZJ'] if z['e']); 
staff=[dict(A=n) for n in E['STAFF'] if n not in('银行批量代发','公司承担社保')]
for s in staff:
    j=E['STF'].get(s['A'])
    if j and j[0] and re.match(r'20\d\d-\d\d-\d\d',str(j[0])): s['J']=str(j[0])[:10]
staff+=[dict(A='银行批量代发',N='银行一笔代发、流水没写姓名的工资；跟各人的工资表对冲'),dict(A='公司承担社保',N='银行交的社保个税减去工资表代扣的，就是公司负担的')]
acc=[(E['acc'][k],'银行',c,o or None,'期初按没有余额算') for k,c,o in (('芊诺','芊诺科技',7769.14),('千依文化','千依文化',569.37),('知依','知依科技',30337.66),('芊壹','芊壹科技',0),('之壹','之壹科技',11544.39))]+[('李三元备用金卡','个人卡',None,None,'公司转给李三元的备用金和个人记账明细；每笔支出按用途记')]
INV={'销项发票':[],'进项发票':[]}; order={'芊诺':0,'千依文化':1,'知依':2,'芊壹':3,'之壹':4}
import datetime as dt
for a in sorted(json.load(open('n/inv.json')),key=lambda a:(order[a['co']],a['v'][8])):
    w=list(a['v']); w[0]=int(w[0]) if str(w[0]).isdigit() else w[0]; INV['销项发票' if a['io']=='出' else '进项发票'].append(w)
import re
bad=0
def hide(v):
    """备注里的开户账号、电话去掉（红字发票对应的发票号码留着）"""
    if not isinstance(v,str): return v
    v=re.sub(r'((?:账号|帐号|卡号)[：: ]*)\d{6,}',r'\1（号码已去掉）',v)
    return re.sub(r'(?<![0-9A-Za-z.])\d(?:[ \-]?\d){10,30}(?![0-9A-Za-z])',lambda m: m[0] if re.search(r'(票号码|票号|发票代码)[：: ]{0,2}$',v[max(0,m.start()-8):m.start()]) else '（号码已去掉）',v)
for s in INV:
    for w in INV[s]:
        w[18]=hide(w[18]) if len(w)>18 else None
        for k in (4,6):
            if re.fullmatch(r'\d{20}',str(w[k] or '')): w[k]='（个人证号已去掉）'
        for i in(4,6):
            if re.fullmatch(r'\d{6}(19|20)\d{2}[01]\d[0-3]\d{4}[\dXx]',str(w[i] or '')): w[i]='（个人，证号不填）'; bad+=1
TAX={}
for a in json.load(open('n/inv.json')):
    if a['io']=='出': TAX[{'芊诺':0,'千依文化':1,'知依':2,'芊壹':3,'之壹':4}[a['co']]]=a['v'][4]
json.dump(dict(tax={CO[k]:v for k,v in TAX.items()},co=CO,full=E['full'],acc=acc,cats=cats,goods=goods,units=units,staff=staff,ZJ=E['ZJ'],XS=E['XS'],ZL=E['ZL'],FY=E['FY'],GZ=E['GZ'],SG=SG,WT=[],INV=INV,PRE=LIST),open('n/data.json','w'),ensure_ascii=False)
print('类别',len(cats),'单位',len(units),'员工',len(staff),'手工凭证',len(SG),'发票',{k:len(v) for k,v in INV.items()},'个人证号',bad)
