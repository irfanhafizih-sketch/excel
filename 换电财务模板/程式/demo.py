"""假资料：make() 产生一整套帐（纯资料，不看表格），write() 写进活页簿。check.py 用同一份资料独立记账。"""
import random, datetime as dt, collections as Co
from lay import *
from kit_e import opening_cols

D = dt.date
CO = [x[0] for x in COMPANIES]
FULL = ['示范二轮换电有限公司（假资料）', '示范汽车换电有限公司（假资料）', '示范重卡换电有限公司（假资料）']
PA, PB = '甲换电平台', '乙换电平台'
BUS = [('绿行网约车队', '客户'), ('城南出租车公司', '客户'), ('宏达重卡车队', '客户'), ('北山矿业运输', '客户'), ('永丰砂石车队', '客户'), ('快送站点（团购）', '客户')]
ELEC, LAND, FIX, BAT, PART, INS = '城东供电公司', '示范商业广场', '设备维修行', '电池设备厂', '配件商行', '财产保险公司'
UN = [(PA, '平台', .1, 38), (PB, '平台', .06, 56)] + [(n, t, None, 30) for n, t in BUS] + [(ELEC, '供应商', None, None), (LAND, '场地方', None, None), (FIX, '供应商', None, None), (BAT, '供应商', None, None), (PART, '供应商', None, None), (INS, '供应商', None, None)]
ZD = [(f'电柜{i:02d}-{n}', 0, f'GZ{1000 + i}') for i, n in enumerate(('人民路口', '大学城东门', '火车站', '南苑小区', '美食街', '工业园'), 1)] + [('汽车站-城南', 1, None), ('汽车站-机场路', 1, None), ('重卡站-北山矿', 2, None), ('重卡站-物流港', 2, None), ('重卡站-西沟矿', 2, None)]
KS = [('北山矿', '铁矿，矿方：北山矿业'), ('西沟矿', '砂石')]; ZKS = {ZD[8][0]: KS[0][0], ZD[10][0]: KS[1][0]}; YKS = {'老郑': KS[0][0], '大刘': KS[1][0]}          # 矿山；哪个站、哪个人在哪个矿
STAFF_ = [('小马', 0, '运维', '现场运维', 5500, 480, 1260), ('小林', 0, '运维', '现场运维', 5200, None, None), ('周经理', 0, '区域经理', '销售', 8000, 520, 1380), ('老陈', 1, '站长', '现场运维', 7000, 520, 1380), ('小吴', 1, '换电员', '现场运维', 5000, 480, 1260), ('老郑', 2, '站长', '现场运维', 7500, 520, 1380), ('大刘', 2, '换电员', '现场运维', 6000, 480, 1260), ('会计小孙', 2, '会计', '管理', 6500, 520, 1380)]
ITEMS = [('电柜锁', '个'), ('充电模块', '个'), ('通讯模块', '个'), ('电池连接线', '条'), ('换电机械臂油', '桶')]
TY = [('换电', '收入', None), ('单次换电', '收入', None), ('周套餐', '套餐按天摊', 7), ('月套餐', '套餐按天摊', 30), ('季套餐', '套餐按天摊', 90), ('年套餐', '套餐按天摊', 365), ('押金', '收押金', None), ('退押金', '退押金', None), ('退款', '退款（减收入）', None), ('套餐内换电', '只记次数', None), ('提现', '不算', None), ('体验套餐', '套餐按天摊', None)]
HB = ['订单编号', '下单时间', '套餐名称', '网点名称', '用电量', '实付金额', '退款金额', '到账金额']
m2 = lambda x: round(x + 1e-9, 2)
last_of = lambda y, m: D(y + m // 12, m % 12 + 1, 1) - dt.timedelta(1)


def make(seed=7, hard=False, start=D(2026, 11, 1), last=D(2027, 2, 24), per=1.0, open_=True, nice=False, wages=True):
    R = random.Random(seed); d = dict(启用=start, 公司=list(zip(CO, FULL)), 摊月=3, 损率=.15)
    base = {'基本户': 265800.5, '微信': 12450.3, '支付宝': 6320, '现金': 1500}
    d['账户'] = [(CO[c], f'{CO[c]}-{t}', y, (base[t] + 60000 * c * (y == '银行')) if open_ else 0) for c in range(NC) for t, y in (('基本户', '银行'), ('微信', '微信'), ('支付宝', '支付宝'), ('现金', '现金'))]
    d['账户'].append((CO[0], '乙平台钱包', '平台', 1850 if open_ else 0))
    d['单位'], d['站点'], d['型'], d['货品'] = list(UN), [(n, CO[c], a, ZKS.get(n)) for n, c, a in ZD], TY if hard else TY[:-1] + [(TY[-1][0], TY[-1][1], 7)], [dict(货品=a, 货单=b) for a, b in ITEMS]
    d['员工'] = [dict(zip(('员工', '员公司', '岗位', '员用途', '底薪', '员个社', '员公社'), (n, CO[c], *x)), 员矿=YKS.get(n)) for n, c, *x in STAFF_]; d['矿山'] = list(KS)
    d['价'] = [(CO[1], None, '按度', D(2025, 1, 1), 1.35), (CO[1], None, '按度', D(2027, 1, 10), 1.28), (CO[1], BUS[1][0], '按度', D(2026, 1, 1), 1.2), (CO[1], None, '按次', D(2025, 1, 1), 48), (CO[2], None, '按度', D(2025, 1, 1), 1.28), (CO[2], BUS[3][0], '按公里', D(2025, 6, 1), 3.05), (CO[2], BUS[3][0], '按公里', D(2027, 2, 1), 3.2), (CO[2], BUS[4][0], '按次', D(2025, 1, 1), 335), (CO[2], BUS[4][0], '按吨', D(2025, 1, 1), 2.35), (CO[2], BUS[4][0], '按吨', D(2027, 1, 20), 2.42), (CO[2], BUS[2][0], '按度', D(2026, 12, 15), 1.22)]
    T = {s: [] for s in LEDGERS}; d['表'] = T; no = [0]
    months = []; y, m = start.year, start.month
    while D(y, m, 1) <= last:
        months.append((y, m)); y, m = y + m // 12, m % 12 + 1
    used, settle = Co.Counter(), Co.Counter()                               # (站, 年月) → 卖出度数；(平台, 年月) → 应结
    dates = lambda a, b, n: sorted(a + dt.timedelta(R.randint(0, (b - a).days)) for _ in range(n))
    # ---- 平台账单：甲平台给次数、手续费；乙平台给「到账金额」，没有次数
    for y, m in months:
        a, b = max(start, D(y, m, 1)), min(last, last_of(y, m)); rows = []; clock = lambda x: f'{x:%Y-%m-%d} {R.randint(6, 22):02d}:{R.randint(0, 59):02d}:{R.randint(0, 59):02d}'
        T[PT].append(dict(公司=CO[0], 平台=PA, **{f'p{i}': h for i, h in enumerate(SAMPLE_HEAD, 1)}))
        for x in dates(a, b, int(34 * per)):
            no[0] += 1; z = R.random(); st = R.choice(ZD[:6]); q = None; k = '换电'; amt = R.choice([3.9, 4.5, 5.2, 6]); du = m2(R.uniform(.7, 1.6)); ci = 1; tk = None
            if z < .28:
                k, amt = '套餐内换电', 0
            elif z < .46:
                k, amt, du, ci = *R.choice([('周套餐', 69), ('月套餐', 239), ('月套餐', 259.9), ('季套餐', 659)]), None, None
            elif z < .56:
                k, amt, du, ci = '押金', R.choice([199, 299]), None, None
            elif z < .60:
                k, amt, du, ci = '退押金', 199, None, None
            elif z < .63:
                k, amt, du, ci = '退款', R.choice([5.2, 30]), None, None
            elif z < .66:
                tk = 1.5
            if ci and nice:                                                 # 示范：一行＝这个站这一天的合计
                ci = R.randint(70, 150); du = m2(ci * R.uniform(.9, 1.2)); amt = 0 if k == '套餐内换电' else m2(ci * R.choice([4.2, 4.8]))
            elif not ci and nice:
                amt = m2(amt * R.randint(6, 16))
            sg = -1 if k in ('退押金', '退款') else 1; net = m2(sg * amt - (tk or 0)); fee = 0 if '押金' in k else m2(net * .1); rows.append((x, k, st, ci, du, amt, tk, abs(fee) if hard and R.random() < .3 else fee, net, fee))
            T[PT].append(dict(p1=clock(x), p2=f'A{x:%y%m%d}{no[0]:05d}', p3=k, p4=st[2] if R.random() < .4 else st[0], p5=ci, p6=du, p7=amt, p8=tk, p9=None if fee == 0 else (abs(fee) if net < 0 and hard else fee)))
            used[st[0], y * 100 + m] += du or 0; settle[PA, y * 100 + m] += net - fee
        T[PT].append(dict(p1='合计', p7=m2(sum(r[5] for r in rows))))
        T[PT].append(dict(公司=CO[0], 平台=PB, **{f'p{i}': h for i, h in enumerate(HB, 1)}))
        for x in dates(a, b, int(18 * per)):
            no[0] += 1; st = R.choice(ZD[:6]); z = R.random(); k, amt, du = ('单次换电', R.choice([4.8, 5.5]), m2(R.uniform(.7, 1.6))) if z < .5 else ('套餐内换电', 0, m2(R.uniform(.7, 1.6))) if z < .65 else (*R.choice([('月套餐', 249), ('周套餐', 75), ('年套餐', 1999)]), None) if z < .92 else ('押金', 299, None)
            if nice:
                amt = m2(amt * (R.randint(50, 110) if k == '单次换电' else R.randint(3, 9) if amt else 0)); du = m2(du * 80) if du else None
            tk = m2(amt * .1) if hard and z < .05 else None; net = m2(amt - (tk or 0)); dz = net if k == '押金' else m2(net * .94)
            T[PT].append(dict(p1=f'2026{no[0]:014d}'[:18] + 'B', p2=x if R.random() < .5 else f'{x:%Y/%m/%d}', p3=k, p4=st[0], p5=du, p6=amt, p7=tk, p8=dz)); used[st[0], y * 100 + m] += du or 0; settle[PB, y * 100 + m] += dz
    # ---- 换电业务（不经过平台的）；per 很大的时候（test.py max）一天好多行
    rep = max(1, int(per * .75))
    for x in (start + dt.timedelta(i) for i in range((last - start).days + 1)):
        ym = x.year * 100 + x.month
        for _ in range(R.choice([1, 1, 2]) * rep if R.random() < .75 * per else 0):                       # 汽车：散客扫码、车队挂账
            u = R.choice([None, None, BUS[0][0], BUS[1][0]]); st = R.choice(ZD[6:8]); du = m2(R.uniform(28, 62)) if u is None else m2(R.uniform(300, 900)); ci = 1 if u is None else R.randint(8, 20); z = 1 if not nice else R.randint(9, 16) if u is None else 3; du, ci = m2(du * z), ci * z
            T[HD].append(dict(日期=x, 公司=CO[1], 站点=st[0], 客户=u, 车牌=f'示A·D{R.randint(1000, 9999)}' if u is None and not nice else None, 备注='当天散客合计' if u is None and nice else None, 计费='按度', 次数=None if ci == 1 else ci, 度数=du, 账户=R.choice([f'{CO[1]}-微信', f'{CO[1]}-支付宝']) if u is None else None)); used[st[0], ym] += du
        for _ in range(rep if R.random() < .6 * per else 0):                                           # 重卡：矿山按公里、砂石按次、车队按度
            u = R.choice(BUS[2:5])[0]; st = {BUS[2][0]: ZD[9], BUS[3][0]: ZD[8], BUS[4][0]: ZD[10]}[u] if nice or R.random() < .7 else R.choice(ZD[8:]); ci = R.randint(4, 14) * (4 if nice else 1); du = m2(ci * R.uniform(240, 280)); jf = {BUS[2][0]: '按度', BUS[3][0]: '按公里', BUS[4][0]: '按吨' if nice or R.random() < .6 else '按次'}[u]; ks = ZKS.get(st[0]) or jf == '按吨'
            T[HD].append(dict(日期=x, 公司=CO[2], 站点=st[0], 客户=u, 计费=jf, 次数=ci, 度数=du, 里程=ci * R.randint(90, 160) if jf == '按公里' else None, 吨数=m2(ci * R.uniform(150, 215)) if ks else None, 车牌=f'矿{"AB"[st[0] == ZD[10][0]]}{R.randint(1, 9):02d}' if ks and R.random() < .9 else None)); used[st[0], ym] += du
        if x.day == 3:
            T[HD].append(dict(日期=x, 公司=CO[0], 站点=ZD[4][0], 客户=BUS[5][0], 计费='包月', 次数=60, 实额=4800, 备注='20 个骑手包月'))
    # ---- 费用、资金
    pay = lambda c, x, cat, amt, u=None, zy=None, acc='基本户', own=None: T[ZJ].append(dict(日期=x, 账户=f'{CO[c]}-{acc}', 归属=own, 类别=cat, 摘要=zy or cat, 支出=m2(amt), 单位=u))
    get = lambda c, x, cat, amt, u=None, zy=None, acc='基本户': T[ZJ].append(dict(日期=x, 账户=f'{CO[c]}-{acc}', 类别=cat, 摘要=zy or cat, 收入=m2(amt), 单位=u))
    N_ = len(months)
    for i, (y, m) in enumerate(months):
        ym = y * 100 + m; e = min(last, last_of(y, m)); bill = Co.Counter(); nx = D(y + m // 12, m % 12 + 1, 12)
        for j, (st, c, _) in enumerate(ZD):
            u = used[st, ym]
            if not u:
                continue
            du = m2(u * (1.28 if j == 2 and i == 1 else R.uniform(1.04, 1.11))); am = m2(du * (.82 if c == 0 else .68)); bill[c] += am; T[FY].append(dict(日期=e, 公司=CO[c], 站点=st, 类别='电费', 摘要=f'{m}月电费', 度数=du, 金额=am, 单位=ELEC))
            if c or j < 3:
                rent = [300, 300, 350, 0, 0, 0, 6000, 4500, 9000, 8000, 7000][j]; T[FY].append(dict(日期=D(y, m, min(5, e.day)) if D(y, m, 5) <= last else e, 公司=CO[c], 站点=st, 类别='场地租金、分成', 摘要=f'{m}月场地费', 金额=rent, 单位=LAND)); bill[c, 2] += rent
        T[FY].append(dict(日期=e, 公司=CO[0], 站点=ZD[i % 6][0], 类别='设备维修保养', 摘要='换电柜门锁、模块', 金额=m2(180 + 35 * i), 账户=f'{CO[0]}-微信'))
        T[FY].append(dict(日期=e, 公司=CO[2], 站点=ZD[8][0], 类别='设备维修保养', 摘要='机械臂保养', 金额=2600, 单位=FIX))
        T[FY].append(dict(日期=e, 公司=CO[2], 类别='办公室房租、水电', 摘要='办公室房租', 金额=2500, 账户=f'{CO[2]}-基本户'))
        if i % 3 == 0:
            T[FY].append(dict(日期=e, 公司=CO[1], 站点=ZD[6][0], 类别='保险费', 摘要='设备保险一季', 金额=3600, 单位=INS))
        if nx <= last:
            for c in range(NC):
                bill[c] and pay(c, nx, '付电费、货款、场地费等欠款', bill[c], ELEC, f'付{m}月电费'); bill[c, 2] and pay(c, nx, '付电费、货款、场地费等欠款', bill[c, 2], LAND, f'付{m}月场地费')
        for u, lag, share in ((PA, 7, 1), (PB, 25, .8 if i == 1 else 1)):                    # 平台隔月结
            x = last_of(y, m) + dt.timedelta(lag); v = m2(settle[u, ym] * share)
            if x <= last and v > 0:
                T[ZJ].append(dict(日期=x, 账户='乙平台钱包' if u == PB else f'{CO[0]}-基本户', 类别='收平台、客户的钱', 摘要=f'{u} {m}月结算', 收入=v, 单位=u))
                u == PB and v > 300 and T[ZJ].append(dict(日期=x, 账户='乙平台钱包', 类别='内部转账', 摘要='平台钱包提现', 支出=m2(v - 200), 对方=f'{CO[0]}-基本户'))
        if e.day >= 26 or e == last:
            pay(0, e, '广告、推广费', 400 + 20 * i, zy='骑手推广', acc='微信'); pay(1, e, '办公费', 230.5, acc='现金') if i < 3 else None; pay(2, e, '刷卡、扫码、银行手续费', 45, zy='网银手续费'); get(2, e, '利息收入', 21.36)
            pay(0, e, '办公费', 168, zy='替汽车换电买办公用品', own=CO[1])
            i % 3 == 2 and [pay(c, D(y, m, 15), '缴增值税、附加税', 620 + 310 * c, zy='上季增值税、附加') for c in range(NC) if D(y, m, 15) <= last]
        T[JH].append(dict(日期=D(y, m, 4), 公司=CO[0], 类型='采购入库', 单位=PART, 单号=f'P{ym}', 货品='电柜锁', 数量=20, 单价=36.5)) if D(y, m, 4) <= last else None
        T[JH].append(dict(日期=D(y, m, 4), 公司=CO[0], 类型='采购入库', 单位=PART, 单号=f'P{ym}', 货品='通讯模块', 数量=6, 实额=m2(777 + i))) if D(y, m, 4) <= last else None
        for j in range(3):
            x = D(y, m, 6 + 7 * j); x <= last and T[JH].append(dict(日期=x, 公司=CO[0], 类型='领用', 货品=['电柜锁', '通讯模块', '充电模块'][j], 数量=R.randint(1, 4), 站点=ZD[(i + j) % 6][0], 备注='换坏的'))
        x = D(y, m, 16)
        if x <= last:
            T[JH] += [dict(日期=x, 公司=CO[2], 类型='采购入库', 单位=PART, 货品='换电机械臂油', 数量=4, 单价=310), dict(日期=x, 公司=CO[2], 类型='领用', 货品='换电机械臂油', 数量=2, 站点=ZD[9][0]), dict(日期=x, 公司=CO[0], 类型='调给别家', 货品='电池连接线', 数量=3, 调到=CO[1])]
            T[ZJ].append(dict(日期=x, 账户=f'{CO[0]}-基本户', 类别='付电费、货款、场地费等欠款', 摘要='付配件款', 支出=1200, 单位=PART))
            T[ZJ].append(dict(日期=x, 账户=f'{CO[2]}-基本户', 类别='内部转账', 摘要='借给二轮周转', 支出=3000, 对方=f'{CO[0]}-基本户'))
    D1 = lambda k, x: D(start.year + (start.month - 1 + k) // 12, (start.month - 1 + k) % 12 + 1, x)
    T[JH].append(dict(日期=D1(1, 28), 公司=CO[0], 类型='盘点', 货品='电柜锁', 数量=2, 备注='盘亏 2 个'))
    T[ZJ] += [dict(日期=D1(0, 6), 账户=f'{CO[2]}-基本户', 类别='借入长期借款', 摘要='设备贷款', 收入=300000), dict(日期=D1(2, 6), 账户=f'{CO[2]}-基本户', 类别='借款利息、融资租赁利息', 摘要='一季利息', 支出=3150), dict(日期=D1(1, 15), 账户=f'{CO[2]}-基本户', 类别='买电池、设备付款', 摘要='付新电池首款', 支出=180000, 单位=BAT),
              dict(日期=D1(2, 11), 账户=f'{CO[0]}-基本户', 类别='分红', 摘要='股东分红', 支出=8000), dict(日期=D1(1, 3), 账户=f'{CO[1]}-现金', 类别='员工借支、还款', 摘要='小吴借支', 支出=1000), dict(日期=D1(2, 3), 账户=f'{CO[1]}-现金', 类别='员工借支、还款', 摘要='小吴还款', 收入=1000), dict(日期=D1(1, 18), 账户=f'{CO[1]}-基本户', 类别='政府补贴', 摘要='充换电补贴', 收入=20000), dict(日期=D1(0, 25), 账户=f'{CO[0]}-基本户', 类别='广告、其他业务收入', 摘要='电柜广告费', 收入=1500)]
    G = lambda c, n, k, x, v, r, ms, y0=None, ut='换电设备', sup=None, st=None, sl=None: dict(公司=CO[c], 名称=n, 类别=list(ASSET)[k], 数量=sl, 站点=st, 日期=x, 原值=v, 供应商=sup, 残值=r, 月数=ms, 已提=y0, 用途=ut)
    T[GD] += [G(0, '二轮电池 200 块', 0, D(2025, 10, 8), 180000, .05, 36, 57000, sl=200), G(0, '换电柜 6 台', 0, D(2025, 10, 8), 90000, .05, 60, 17100, st=ZD[0][0], sl=6), G(1, '汽车换电站设备', 0, D(2025, 6, 20), 480000, .05, 96, 76000, st=ZD[6][0], sl=1), G(1, '站点场地建设', 1, D(2025, 6, 1), 72000, 0, 60, 19200, st=ZD[6][0]),
              G(2, '重卡换电站设备', 0, D(2025, 3, 12), 960000, .05, 96, 190000, st=ZD[8][0], sl=1), G(2, '办公电脑', 0, D(2025, 4, 2), 12000, 0, 36, 6000, '管理', sl=3)] if open_ else []
    T[GD] += [G(2, '重卡电池 2 块', 0, D1(1, 12), 360000, .05, 60, None, sup=BAT, st=ZD[9][0], sl=2), G(0, '二轮电池 40 块（新增）', 0, D1(0, 20), 33600, .05, 36, None, sup=BAT, sl=40)]
    T[FL].append(dict(日期=D1(1, 28), 公司=CO[1], 摘要='计提 12 月物业费', 借方='管理费用', 贷方='应付账款', 金额=860, 单位=LAND))
    d['科目期初'] = {'其他应收款': [6000, 20000, 30000], '短期借款': [0, 0, 100000], '预收套餐款': [4200, 0, 0], '用户押金': [19900, 0, 0], '应付职工薪酬': [16150, 10900, 18100], '应交税费': [300, 0, 860], '其他应付款': [0, 50000, 0], '长期借款': [0, 0, 400000], '实收资本': [300000, 500000, 600000]} if open_ else {}
    d['往来期初'] = [(0, PA, '应收', 5120.4), (0, PB, '应收', 2210), (1, BUS[0][0], '应收', 3600), (2, BUS[2][0], '应收', 8800.5), (2, BUS[3][0], '应收', -2000), (0, ELEC, '应付', 1860.2), (1, ELEC, '应付', 4210), (2, ELEC, '应付', 9900), (2, LAND, '应付', 17000), (0, BAT, '应付', -1500)] if open_ else []
    d['存货期初'] = [(0, '电柜锁', 12, 420), (0, '充电模块', 15, 1950), (0, '电池连接线', 60, 540), (2, '换电机械臂油', 2, 610)] if open_ else []
    if hard:
        tricky(d, R, start, last, D1, no)
    for s in (HD, FY, ZJ, JH, FL):
        T[s].sort(key=lambda x: x['日期'] if isinstance(x.get('日期'), D) else start)
        for _ in range(6 if hard else 0):                                   # 偶尔补录，不按日期
            if len(T[s]) > 12:
                i, j = R.randrange(5, len(T[s])), R.randrange(5, len(T[s])); T[s].insert(j, T[s].pop(i))
    if wages:
        import check
        ms = [x for x in months if last_of(*x) <= last]
        for y, m in ms:
            for w in STAFF_:
                T[GZ].append(dict(月份=y * 100 + m, 姓名=w[0], 计件=m2(R.randint(20, 60) * 8) if w[2] in ('运维', '换电员') else None, 补贴=200 if w[2] == '站长' else None, 扣款=50 if w[0] == '小林' and m == 12 else None, 个税=42.5 if w[0] == '周经理' else None))
        if hard:
            T[GZ].insert(3, dict(月份=(start.year * 100 + start.month - 1) if start.month > 1 else (start.year - 1) * 100 + 12, 姓名='小马')); T[GZ].append(dict(月份=ms[-1][0] * 100 + ms[-1][1], 姓名='不存在的人')); T[GZ][0]['改底'] = 0; T[GZ][1]['个社'] = 0; T[GZ][2]['公社'] = 333.33
        M = check.Model(d); W = M.wages(); owe = Co.Counter(); far = lambda k: D(k // 100 + k % 100 // 12, k % 100 % 12 + 1, 20)
        for z in M.H:
            if z['u'] and not z['a']:
                owe[z['co'], z['u'], z['day'].year * 100 + z['day'].month] += z['amt']
        for (c, u, k), v in owe.items():                                    # 客户次月 20 号付上个月的，砂石车队每次只付九成
            far(k) <= last and v > 0 and get(c, far(k), '收平台、客户的钱', v * (.9 if u == BUS[4][0] else 1), u, f'{u}付{k % 100}月换电费')
        for (ym, c), v in sorted(W.items()):
            y, m = ym // 100, ym % 100; nx = D(y + m // 12, m % 12 + 1, 10)
            if nx <= last and v['实发']:
                pay(c, nx, '发放工资', v['实发'], zy=f'发{m}月工资'); s = m2(v['个'] + v['公'])
                s and pay(c, nx, '缴社保公积金', s, zy=f'{m}月社保'); v['个税'] and pay(c, nx, '缴个税、以前欠的税', v['个税'], zy=f'{m}月个税')
        for c in range(NC) if open_ else ():
            pay(c, D1(0, 10), '发放工资', d['科目期初']['应付职工薪酬'][c], zy='发启用前欠的工资')
        T[ZJ].sort(key=lambda x: x['日期'] if isinstance(x.get('日期'), D) else start)
    return d


def tricky(d, R, start, last, D1, no):
    """难的、录错的：每一种都要算对，或者不算而且有提醒"""
    T = d['表']; H = {f'p{i}': h for i, h in enumerate(SAMPLE_HEAD, 1)}; x = D1(1, 14); y = D1(2, 9); before = start - dt.timedelta(3); s0 = ZD[0][0]
    T[PT] += [dict(p1='甲换电平台 12 月对账单（导出）'), dict(公司=CO[0], 平台=PA, **H),
              dict(p1=f'{x:%Y年%m月%d日}', p2='T001', p3='换电', p4=s0, p5='12', p6='13.5', p7='¥1,254.50', p9='125.45'), dict(p1=int(f'{x:%Y%m%d}'), p2='T002', p3='年套餐', p4=ZD[1][0], p7='1,999.00元'),
              dict(p1=f'{x:%Y%m%d}', p2='T003', p3='会员升级', p4=s0, p7=88), dict(p1=f'{x:%Y.%m.%d}', p2='T004', p4='没登记的柜子', p7=6.5), dict(p1=x, p2='T004', p4='没登记的柜子', p7=6.5), dict(p1=x, p2='T004', p4='没登记的柜子', p7=7.5),
              dict(p1=x, p3='体验套餐', p4=s0, p7=9.9), dict(p1=x, p2='T006', p3='退押金', p4=s0, p7=-299), dict(p1=x, p2='T007', p3='退款', p4=s0, p8=12.8, p9=1.28), dict(p1=x, p2='T008', p3='提现', p7=5000), dict(p1=before, p2='T009', p3='换电', p4=s0, p7=99), dict(p1='没有日期', p2='T010', p3='换电', p4=s0, p7=8),
              dict(p1=y, p2='T011', p3='季套餐', p4=ZD[2][2], p7=659, p8=59, p9=60), dict(p1=y, p2='T012', p3='套餐内换电', p4=ZD[3][0], p5=0, p6=1.1), dict(p1='小计', p7=999), dict(p1=y, p2='T013', p3='押金', p4=s0, p7=299, p9=2.99), dict(p1=last, p2='T014', p3='月套餐', p4=s0, p7=239),
              dict(公司=CO[0], **H), dict(p1=y, p2='T020', p3='换电', p4=s0, p7=50), dict(平台=PA, **H), dict(p1=y, p2='T021', p3='换电', p4=s0, p7=51),
              dict(公司=CO[1], 平台=PB, p3='商户实收', p4='交易金额', p5='交易时间', p6='订单类型'), dict(p3=94, p4=100, p5=y, p6='换电'), dict(p4=200, p5=y, p6='月套餐'), dict(公司='写错的公司', 平台=PA, **H), dict(p1=y, p2='T022', p3='换电', p7=52)]
    A = lambda **k: k
    T[HD] += [A(日期=x, 公司=CO[2], 计费='按吨', 吨数=320.5, 单价=2.5, 客户=BUS[4][0], 站点=ZD[10][0], 车牌='矿B01'), A(日期=x, 公司=CO[2], 计费='按吨', 客户=BUS[4][0], 站点=ZD[10][0]), A(日期=y, 公司=CO[2], 计费='包月', 里程=2, 单价=3000, 客户=BUS[3][0], 站点=ZD[8][0], 车牌='矿A03'),
              A(日期=x, 公司=CO[1], 计费='按次', 次数=3, 客户='没登记的客户', 站点=ZD[7][0]), A(日期=x, 公司=CO[1], 计费='按公里', 里程=120, 账户=f'{CO[1]}-现金'), A(日期=x, 公司=CO[2], 计费='按度', 度数=500, 单价=.99, 客户=BUS[2][0], 站点=ZD[8][0]), A(日期=x, 公司=CO[2], 计费='按度', 度数=300, 账户=f'{CO[0]}-基本户', 站点=ZD[9][0]),
              A(日期=before, 公司=CO[2], 计费='按度', 度数=300, 客户=BUS[2][0]), A(日期=x, 计费='按度', 度数=100), A(日期=x, 公司=CO[1], 度数=100), A(日期=x, 公司=CO[1], 计费='按度', 度数=100, 账户='写错的账户', 站点='写错的站'), A(公司=CO[1], 计费='按度', 度数=100), A(日期=y, 公司=CO[0], 计费='包月', 实额=-300, 客户=BUS[5][0], 备注='退一部分'),
              A(日期=y, 公司=CO[1], 计费='按度', 度数=40, 实额=0, 客户=BUS[0][0], 站点=ZD[6][0]), A(日期=D(2027, 1, 10), 公司=CO[1], 计费='按度', 度数=33.33, 客户=BUS[0][0], 站点=ZD[6][0]), A(日期=D(2027, 1, 9), 公司=CO[1], 计费='按度', 度数=33.33, 客户=BUS[1][0], 站点=ZD[6][0]), A(日期=y, 公司=CO[1], 计费='按次', 次数=0, 实额=20, 客户=BUS[1][0]), A(日期=y, 公司=CO[2], 计费='按次', 次数=2, 客户=BUS[2][0])]
    T[FY] += [A(日期=x, 公司=CO[0], 类别='写错的类别', 金额=66.6, 账户=f'{CO[0]}-现金'), A(日期=x, 公司=CO[0], 金额=33.3, 单位='没登记的单位', 站点=s0), A(日期=x, 类别='电费', 金额=10), A(日期=before, 公司=CO[0], 类别='电费', 金额=1000, 单位=ELEC, 站点=s0), A(日期=x, 公司=CO[1], 类别='电费', 摘要='二轮替付', 度数=100, 金额=70, 账户=f'{CO[0]}-微信', 站点=ZD[7][0]),
              A(日期=x, 公司=CO[2], 类别='电费', 摘要='电费退回', 金额=-120, 度数=-150, 单位=ELEC, 站点=ZD[8][0]), A(日期=x, 公司=CO[2], 类别='内部转账', 金额=15, 账户=f'{CO[2]}-现金'), A(日期=y, 公司=CO[2], 类别='付出去的押金、保证金', 金额=2000, 单位=LAND), A(日期=y, 公司=CO[0], 类别='收平台、客户的钱', 金额=25, 单位=PA), A(日期=y, 公司=CO[1], 类别='政府补贴', 金额=40, 单位=INS), A(日期=y, 公司=CO[1], 类别='缴增值税、附加税', 金额=50, 账户=f'{CO[1]}-现金')]
    T[ZJ] += [A(日期=x, 账户=f'{CO[0]}-微信', 摘要='没写类别', 收入=77), A(日期=x, 账户=f'{CO[0]}-微信', 类别='内部转账', 摘要='没写对方', 支出=88), A(日期=x, 账户='写错的账户', 类别='办公费', 支出=11), A(日期=before, 账户=f'{CO[0]}-微信', 类别='办公费', 支出=12), A(日期=x, 账户=f'{CO[1]}-微信', 类别='收平台、客户的钱', 收入=300, 单位='没登记的客户'), A(日期=x, 账户=f'{CO[1]}-微信', 归属='写错的公司', 类别='办公费', 支出=13),
              A(日期=x, 账户=f'{CO[1]}-微信', 归属=CO[2], 类别='收平台、客户的钱', 摘要='汽车代收重卡', 收入=1500, 单位=BUS[2][0]), A(日期=y, 账户=f'{CO[0]}-现金', 类别='收用户押金', 收入=299), A(日期=y, 账户=f'{CO[0]}-微信', 类别='退用户押金', 支出=199), A(日期=y, 账户=f'{CO[0]}-基本户', 类别='付电费、货款、场地费等欠款', 支出=45, 单位='没登记的单位'), A(日期=y, 账户=f'{CO[0]}-基本户', 类别='办公费', 摘要='退货退款', 收入=30),
              A(日期=y, 账户=f'{CO[1]}-基本户', 类别='内部转账', 摘要='调给重卡', 支出=5000, 对方=f'{CO[2]}-基本户'), A(日期=y, 账户=f'{CO[1]}-基本户', 类别='内部转账', 摘要='从二轮调来', 收入=2500, 对方=f'{CO[0]}-基本户'), A(日期=y, 账户=f'{CO[2]}-基本户', 类别='卖设备收款', 摘要='卖旧电脑', 收入=900), A(日期=y, 账户=f'{CO[2]}-基本户', 类别='股东、个人借款往来', 收入=8000), A(日期=y, 账户=f'{CO[0]}-基本户', 归属=CO[1], 类别='内部转账', 摘要='帮汽车转给重卡', 支出=600, 对方=f'{CO[2]}-微信')]
    T[JH] += [A(日期=x, 公司=CO[1], 类型='领用', 货品='通讯模块', 数量=3, 站点=ZD[6][0], 备注='还没进货就领了'), A(日期=y, 公司=CO[1], 类型='采购入库', 单位=PART, 货品='通讯模块', 数量=5, 单价=130), A(日期=x, 公司=CO[0], 类型='调给别家', 货品='电柜锁', 数量=2, 调到=CO[0]), A(日期=x, 公司=CO[0], 类型='调给别家', 货品='电柜锁', 数量=2), A(日期=x, 公司=CO[0], 货品='电柜锁', 数量=2), A(日期=x, 公司=CO[0], 类型='领用', 货品='没登记的配件', 数量=2), A(日期=before, 公司=CO[0], 类型='领用', 货品='电柜锁', 数量=2),
              A(日期=y, 公司=CO[2], 类型='采购入库', 单位='没登记的单位', 货品='电柜锁', 数量=3, 单价=40), A(日期=y, 公司=CO[0], 类型='盘点', 货品='充电模块', 数量=-1, 备注='盘盈'), A(日期=y, 公司=CO[0], 类型='采购入库', 单位=PART, 货品='电柜锁', 数量=-3, 单价=36.5, 备注='退货'), A(日期=y, 公司=CO[0], 类型='调给别家', 货品='换电机械臂油', 数量=1, 调到=CO[2])]
    k = [i for i, z in enumerate(T[GD]) if z['名称'] == '办公电脑']
    if k:
        T[GD][k[0]]['处置'] = D1(2, 18)
    T[GD] += [A(公司=CO[0], 名称='展示架', 类别=list(ASSET)[0], 日期=D1(1, 2), 原值=5000, 残值=0, 月数=2, 用途='销售'), A(公司=CO[1], 名称='站点围栏', 类别=list(ASSET)[1], 日期=D1(0, 28), 原值=9000, 残值=0, 月数=18, 用途='换电设备', 供应商='没登记的单位', 站点=ZD[7][0]), A(公司=CO[2], 名称='矿上旧充电机', 类别=list(ASSET)[0], 日期=D(2025, 9, 9), 原值=24000, 残值=.05, 月数=48, 已提=6650, 用途='换电设备', 站点=ZD[10][0], 处置=D1(2, 20))]
    T[FL] += [A(日期=x, 公司=CO[0], 摘要='平台少结', 借方='财务费用', 贷方='应收账款', 金额=18.8, 单位=PA), A(日期=x, 公司=CO[2], 摘要='补记收入', 借方='应收账款', 贷方='换电收入', 金额=640, 单位=BUS[4][0]), A(日期=x, 公司=CO[0], 摘要='押金不退转收入', 借方='用户押金', 贷方='营业外收入', 金额=199), A(日期=y, 公司=CO[2], 摘要='供应商少收', 借方='应付账款', 贷方='营业外收入', 金额=35, 单位=FIX),
              A(日期=y, 公司=CO[1], 摘要='写错科目', 借方='没有的科目', 贷方='管理费用', 金额=50), A(日期=y, 公司=CO[1], 摘要='计提所得税', 借方='所得税费用', 贷方='应交税费', 金额=1200), A(日期=y, 公司=CO[0], 摘要='没登记', 借方='应收账款', 贷方='其他业务收入', 金额=70, 单位='没登记的单位'), A(日期=before, 公司=CO[0], 摘要='启用前', 借方='管理费用', 贷方='其他应付款', 金额=5)]


def write(wb, dat, only=None):
    S = lambda s: wb[s] if s in wb.sheetnames else None; day = lambda v: dt.datetime.combine(v, dt.time()) if isinstance(v, dt.date) and not isinstance(v, dt.datetime) else v
    if S(JC) is not None:
        j = wb[JC]; put_ = lambda k, i, v: setattr(j[f'{B[k]}{T0 + i}'], 'value', day(v))
        def table(keys, rows):
            for i in range(BN[keys[0]]):                                    # 先把预填的例子清掉
                x = rows[i] if i < len(rows) else (None,) * len(keys)
                [put_(k, i, v) for k, v in zip(keys, x)]
        for i, (a, b) in enumerate(dat['公司']):
            put_('简称', i, a), put_('全称', i, b)
        j[f'C{P_["启用"][0]}'].value = day(dat['启用']); j[f'C{P_["摊月"][0]}'].value = dat['摊月']; j[f'C{P_["损率"][0]}'].value = dat['损率']
        table(('账公司', '账户', '账型', '账期初'), dat['账户']); table(('单位', '单类', '费率', '天数'), dat['单位']); table(('站点', '站公司', '站别名', '站矿'), dat['站点']); table(('矿山', '矿备'), dat['矿山']); table(('型名', '型算', '型天'), dat['型']); table(('价公司', '价客户', '价计费', '价日', '价'), dat['价'])
        ks = ('员工', '员公司', '岗位', '员用途', '底薪', '员个社', '员公社', '员矿'); table(ks, [[x.get(k) for k in ks] for x in dat['员工']]); table(('货品', '货单'), [(x['货品'], x['货单']) for x in dat['货品']])
        q = wb[QC]; X = opening_cols()
        for k, vs in dat['科目期初'].items():
            for i, v in enumerate(vs):
                q[f'{CL(2 + i)}{QR[k]}'].value = v or None
        for i, (c, w, s, v) in enumerate(dat['往来期初']):
            r = T0 + i; q[f'{X["往公司"]}{r}'].value, q[f'{X["往单位"]}{r}'].value, q[f'{X[s]}{r}'].value = CO[c], w, v
        for i, (c, g, n, v) in enumerate(dat['存货期初']):
            r = T0 + i; q[f'{X["存公司"]}{r}'].value, q[f'{X["存货品"]}{r}'].value, q[f'{X["存数"]}{r}'].value, q[f'{X["存额"]}{r}'].value = CO[c], g, n, v
    for sh in LEDGERS:
        if S(sh) is None:
            continue
        if sh == PT:
            for i in range(1, N_PC + 1):
                wb[sh][f'{C[sh][f"p{i}"]}{T0}'].value = None
            wb[sh][f'{C[sh]["公司"]}{T0}'].value = wb[sh][f'{C[sh]["平台"]}{T0}'].value = None
        for i, x in enumerate(dat['表'][sh]):
            for k, v in x.items():
                if v is not None:
                    c = wb[sh][f'{C[sh][k]}{T0 + i}']; c.value = day(v)
                    if sh == PT and isinstance(v, dt.date):
                        c.number_format = 'yyyy/mm/dd'


def _nice():
    return make(nice=True, per=1.0)


def laid_for(dat, spare=60):
    return {k: max(LAID[k], len(v) + spare) for k, v in dat['表'].items()}


def fill(wb):
    write(wb, _nice())


def pick(wb):
    wb['对账单']['B3'].value = CO[2]; wb['对账单']['E3'].value = BUS[2][0]; wb['对账单']['H3'].value = '应收'; wb['平台对账']['B28'].value = PA; wb['记账凭证']['B3'].value = wb['科目余额表']['B3'].value = CO[2]


LAID_DEMO = laid_for(_nice()) if __name__ != '__main__' else None
