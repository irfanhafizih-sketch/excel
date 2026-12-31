"""假资料：make(哪一种, 随机数) → dat。nice 示范本（录屏用，全是代号）、hard 故意有错的、few 几笔、none 全空、big 接近上限。"""
import random, collections as Co
from dk import *
X_ = '（示例）'
UNITS = [('东方改装件厂' + X_, '供应商'), ('西城轮毂厂' + X_, '供应商'), ('南湾灯饰厂' + X_, '供应商'), ('北岭避震厂' + X_, '供应商'), ('甲号代工厂' + X_, '代工厂'), ('乙号代工厂' + X_, '代工厂'), ('快达快递' + X_, '快递物流'), ('远洋货代' + X_, '快递物流'), ('海外仓公司一' + X_, '海外仓'), ('海外仓公司二' + X_, '海外仓'), ('城东物业' + X_, '其他'), ('某某汽车用品店' + X_, '客户')]
U = [u[0] for u in UNITS]
WH = [('东仓', '自仓', U[6], 9, 2, 0, 0, 3), ('南仓', '自仓', U[6], 8, 2, 0, 0, 3), ('海外一仓', '海外仓', U[8], 46, 12, 8, 3, 2), ('海外二仓', '海外仓', U[9], 52, 10, 9, 2, 2, 18), ('代工甲厂', '代工直发', U[4], 10, 3, 0, 0, 2), ('代工乙厂', '代工直发', U[5], 11, 2, 0, 0, 2)]
SHOP = [('A1店', 'A平台', .05, .12, '东仓', 18600), ('A2店', 'A平台', .05, .08, '南仓', 9400), ('B1店', 'B平台', .03, .03, '东仓', 12500), ('B2店', 'B平台', .03, None, '代工甲厂', None), ('C1店', 'C平台', .06, .05, '代工乙厂', 6800), ('D1店', 'D平台', .15, .04, '海外一仓', 21000), ('D2店', 'D平台', .15, .06, '海外二仓', None)]
# 商品：分类、单位、进价、国内卖价、海外卖价、大件加运、佣金、供应商、代工价（甲、乙）
IT = [('碳纹尾翼', '外观', '件', 210, 468, 899, 25, None, 0, 236, None), ('前唇三段式', '外观', '套', 128, 298, 629, 15, None, 0, 142, None), ('侧裙一对', '外观', '对', 165, 368, 739, 20, None, 0, 178, None), ('后扩散器', '外观', '件', 142, 328, 669, 15, None, 0, None, 158), ('车门防撞条', '外观', '套', 18, 59, 139, None, None, 0, None, None), ('锻造轮毂18寸', '轮毂', '只', 860, 1580, 2680, 45, .03, 1, None, None), ('铸造轮毂17寸', '轮毂', '只', 390, 758, 1390, 40, .04, 1, None, None), ('轮毂螺丝套装', '轮毂', '套', 46, 128, 259, None, None, 1, None, None), ('卡钳罩四只装', '制动', '套', 72, 188, 359, None, None, 1, 81, None), ('高性能刹车片', '制动', '副', 168, 365, 629, None, None, 1, None, 185),
      ('车内氛围灯', '灯光', '套', 58, 169, 189, None, .15, 2, 66, 64), ('大灯总成一对', '灯光', '对', 720, 1380, 2390, 20, .06, 2, None, None), ('贯穿式尾灯', '灯光', '套', 480, 960, 1690, 15, .06, 2, None, 520), ('车门迎宾灯', '灯光', '对', 15, 49, 99, None, .15, 2, 17, None), ('绞牙避震套装', '底盘', '套', 1850, 3280, 4980, 35, .03, 3, None, None), ('短弹簧四只装', '底盘', '套', 410, 798, 1380, 15, None, 3, None, None), ('平衡杆', '底盘', '根', 260, 529, 959, 15, None, 3, None, 288), ('中尾段排气', '排气', '套', 980, 1880, 3180, 45, .04, 3, None, 1060),
      ('全包围脚垫', '内饰', '套', 96, 258, 459, None, .12, 0, 104, 101), ('翻毛皮方向盘套', '内饰', '个', 26, 89, 169, None, .15, 0, 29, 28), ('铝合金踏板', '内饰', '套', 32, 99, 199, None, .12, 0, 35, None), ('桶形座椅', '内饰', '张', 1120, 1980, 3380, 60, .04, 0, None, 1190), ('换挡拨片', '内饰', '对', 38, 119, 229, None, .12, 0, None, 42), ('高流量进气套件', '动力', '套', 330, 688, 1190, 15, .05, 3, None, None)]
NAMES = [x[0] for x in IT]; INFO = {x[0]: x for x in IT}


def base_of(d):
    d['基础'] = {'账户': [dict(账户='基本户', 账型='银行', 账期初=286000), dict(账户='A平台钱包', 账型='平台钱包', 账期初=8200), dict(账户='B平台钱包', 账型='平台钱包', 账期初=5600), dict(账户='C平台钱包', 账型='平台钱包', 账期初=0), dict(账户='D平台钱包', 账型='平台钱包', 账期初=15400), dict(账户='备用金', 账型='现金', 账期初=2000)], '单位': UNITS + [dict(单位='个人买家' + X_, 单类='其他', 单票='个人')], '平台': [(f'{c}平台', None) for c in 'ABCD'] ,
        '仓库': [dict(zip(('仓库', '仓类', '仓单', '单运', '件运', '单操', '件操', '单包', '件头'), w)) for w in WH], '对象': [dict(zip(('对象', '象台', '象扣', '象佣', '象仓', '象初'), x)) for x in SHOP],
        '货品': [dict(货品=x[0], 货单=x[2], 货类=x[1], 件加=x[6], 商佣=x[7], 货参=x[3], 货低=6 if x[3] < 200 else 2) for x in IT], '代工价': [dict(代仓=w, 代货=x[0], 代价=x[k]) for x in IT for w, k in (('代工甲厂', 9), ('代工乙厂', 10)) if x[k]] + [dict(代仓='代工甲厂', 代货='车内氛围灯', 代起=D(2027, 4, 1), 代价=61)],
        '员工': [dict(员工=n, 岗位=p, 员用途=u, 员对象=o, 底薪=b, 员个社=420, 员公社=980) for n, p, u, o, b in [('小甲', '店长', '运营客服', 'A1店', 7200), ('小乙', '客服', '运营客服', None, 4800), ('小丙', '发货', '仓库发货', None, 5200), ('小丁', '跨境运营', '运营客服', 'D1店', 6800), ('小戊', '会计', '管理', None, 5600)]]}
    d['科目期初'] = {'应付职工薪酬': 29500, '应交税费': 3600, '实收资本': 500000, '其他应收款': 20000, '预提费用': 1500}; d['往来期初'] = [(U[0], {'应付': 32000}), (U[1], {'应付': 18500}), (U[6], {'应付': 4600}), (U[8], {'应付': 7300})]


def nice(R, d):
    """示范：半年，七个店铺、六个仓。先排订单，再照卖出去的量进货、调拨；平台半个月后结算，月初付上个月的货款、运费"""
    import model
    T, start = d['表'], d['启用']; O = []; seq = Co.Counter(); cnt = {1: 230, 2: 190, 3: 265, 4: 285, 5: 320, 6: 350}; wt = dict(A1店=25, A2店=16, B1店=14, B2店=13, C1店=10, D1店=13, D2店=9); hot = {'车内氛围灯': 9, '全包围脚垫': 8, '碳纹尾翼': 6, '翻毛皮方向盘套': 6, '卡钳罩四只装': 5, '前唇三段式': 5, '大灯总成一对': 3, '锻造轮毂18寸': 2, '绞牙避震套装': 1.6, '桶形座椅': 1, '车门迎宾灯': 5, '平衡杆': 1}; S = {x[0]: x for x in SHOP}
    for m, n in cnt.items():
        days = sorted(R.randint(1, calendar.monthrange(2027, m)[1]) for _ in range(n))
        for dd in days:
            shop = R.choices(list(wt), wt.values())[0]; wh = S[shop][4]
            if wh in ('东仓', '南仓') and R.random() < .12:
                wh = '南仓' if wh == '东仓' else '东仓'
            sea = wh[:2] == '海外'; k = {'代工甲厂': 9, '代工乙厂': 10}.get(wh); pool = [x for x in NAMES if (not k or INFO[x][k]) and not (sea and x in ('车门迎宾灯', '车门防撞条'))]; day = D(2027, m, dd); seq[shop] += 1; no = f'{shop[:2]}27{m:02d}{dd:02d}{seq[shop]:04d}'
            for it in dict.fromkeys(R.choices(pool, [hot.get(x, 2.5) for x in pool], k=2 if R.random() < .1 else 1)):
                p = INFO[it][5 if sea else 4]; q = R.choices([1, 2, 4], [86, 10, 4])[0] if INFO[it][1] != '轮毂' else R.choice([4, 4, 2, 1]) if '轮毂1' in it or '毂17' in it else 1; off = R.choice([1, 1, .98, .95, .92, .88]); x = dict(日期=day, 对象=shop, 单号=no, 货品=it, 仓库=wh if wh != S[shop][4] else None, 数量=q, 成交=m2(round(p * q * off)))
                if R.random() < .035 and not k and q == 1:          # 当天就退、还没寄或能再卖
                    x.update(退款=x['成交'], 退数=q)
                elif R.random() < .03:
                    x['退款'] = m2(round(x['成交'] * R.choice([.05, .1, .2])))
                if R.random() < .02:
                    x['尾改'] = R.choice([68, 85, 120])
                if R.random() < .015 and not sea:
                    x['成交'] = m2(round(x['成交'] * .55)); x['备注'] = '清仓价'; x.get('退款') and x.update(退款=min(x['退款'], x['成交']))
                O.append(x)
                if '退款' not in x and R.random() < .045:           # 几天以后才退的，同一个订单号再录一行
                    back = min(day + dt.timedelta(R.randint(4, 14)), D(2027, 6, 30)); good = R.random() < .7; O.append(dict(日期=back, 对象=shop, 单号=no, 货品=it, 仓库=wh if wh != S[shop][4] else None, 退款=x['成交'], 退数=q if good else None, 尾改=18 if not sea else 60, 备注='退货' if good else '破损，不能再卖'))
    O.sort(key=lambda x: x['日期']); T[DD] = O; use = Co.Counter()                                                          # 每个月、每个仓、每种货卖多少
    for x in O:
        w = x.get('仓库') or S[x['对象']][4]
        if w[:2] != '代工':
            use[w, x['货品'], x['日期'].month] += (x.get('数量') or 0)
    G = []; near = ('东仓', '南仓'); far = ('海外一仓', '海外二仓')
    for w in near + far:
        for it in NAMES:
            q = max(use[w, it, 1], 1 if any(use[w, it, m] for m in range(1, 7)) else 0) + (2 if use[w, it, 1] else 0); land = 1 if w in near else 1.22
            if q:
                G.append(dict(日期=None, 类型='期初库存', 货品=it, 仓库=w, 数量=q, 实额=m2(q * INFO[it][3] * land)))
    left = Co.Counter({(x['仓库'], x['货品']): x['数量'] for x in G})
    for x in O:
        if x.get('退数'):
            use[x.get('仓库') or S[x['对象']][4], x['货品'], x['日期'].month] -= x['退数']
    for w, it, m in [k for k in use if k[2] == 6]:                  # 7 月还没到，先当成跟 6 月差不多
        use[w, it, 7] = round(use[w, it, 6] * R.uniform(.7, 1.1))
    for m in range(1, 7):                                           # 每个月中备下个月的货（扣掉还剩的）；海外仓的先进东仓，再调拨过去
        for it in NAMES:
            def want(w, spare):
                left[w, it] -= use[w, it, m]; n = use[w, it, m + 1]; q = max(0, n + spare - left[w, it]) if n > 0 else 0; left[w, it] += q; return q
            sea = {w: want(w, 1) for w in far}; up = INFO[it][3] * R.choice([1, 1, 1.02, 1.03, .98]); big = INFO[it][6] or 6; sup = U[INFO[it][8]]; day = D(2027, m, R.randint(12, 17))
            for w in near:
                q = want(w, R.choice([1, 2, 3])) + (sum(sea.values()) if w == '东仓' else 0)
                if q:
                    G.append(dict(日期=day, 类型='采购入库', 单位=sup, 单号=f'CG27{m:02d}{day.day:02d}', 货品=it, 仓库=w, 数量=q, 单价=m2(up)))
            for w, q in sea.items():
                if q:
                    G.append(dict(日期=D(2027, m, R.randint(19, 25)), 类型='调拨', 货品=it, 仓库='东仓', 调到=w, 数量=q, 附加=m2(q * big * (2.6 if w == '海外一仓' else 1.6)), 附单位=U[7], 备注='海运头程＋关税'))
    G += [dict(日期=D(2027, 3, 31), 类型='盘点', 货品='车内氛围灯', 仓库='东仓', 数量=-1, 备注='盘点少一套'), dict(日期=D(2027, 6, 30), 类型='盘点', 货品='车门防撞条', 仓库='东仓', 数量=1), dict(日期=D(2027, 5, 18), 类型='领用', 货品='全包围脚垫', 仓库='东仓', 数量=2, 对象='A1店', 备注='拍视频用的样品'), dict(日期=D(2027, 4, 20), 类型='采购退货', 单位=U[2], 货品='车内氛围灯', 仓库='东仓', 数量=1, 单价=58)]
    G.sort(key=lambda x: x['日期'] or start - DAY1); T[JH] = [{k: v for k, v in x.items() if v is not None} for x in G]
    # 费用
    F = T[FY]; ad = dict(A1店=.05, A2店=.05, B1店=.035, B2店=.03, C1店=.04, D1店=.05, D2店=.07); purse = lambda s: S[s][1] + '钱包'; sale = Co.Counter()
    for x in O:
        sale[x['对象'], x['日期'].month] += (x.get('成交') or 0) - (x.get('退款') or 0)
    for m in range(1, 7):
        for s, r in ad.items():
            for dd in (10, 25):
                F.append(dict(日期=D(2027, m, dd), 类别='广告推广费', 摘要='投流充值', 金额=m2(round(sale[s, m] * r / 2, -1) + R.randint(0, 9)), 对象=s, 账户='基本户'))
        for s, v in (('A1店', 300), ('B1店', 200), ('D1店', 280), ('D2店', 280)):
            F.append(dict(日期=D(2027, m, 1), 类别='店铺月租、软件费', 摘要='店铺月租', 金额=v, 对象=s, 账户='基本户'))
        F += [dict(日期=D(2027, m, 28), 类别='海外仓仓租', 摘要='按体积算的仓租', 金额=m2(R.uniform(900, 1500)), 对象='D1店', 单位=U[8]), dict(日期=D(2027, m, 5), 类别='办公室房租、水电', 摘要='仓库连办公室房租', 金额=4800, 单位=U[10], 账户='基本户'), dict(日期=D(2027, m, 26), 类别='拍摄、样品、赠品', 摘要='拍短视频', 金额=m2(R.randint(200, 900)), 对象=R.choice(['A1店', 'A2店']), 账户='备用金' if m % 2 else '基本户'), dict(日期=D(2027, m, 16), 类别='平台罚款、售后赔付', 摘要='晚发货赔付', 金额=m2(R.randint(30, 260)), 对象=R.choice(['A2店', 'C1店']), 账户='A平台钱包'), dict(日期=eom(2027, m), 类别='快递账单差额', 摘要='快递公司账单比我们算的多', 金额=m2(R.randint(20, 180)), 单位=U[6])]
    F.append(dict(日期=D(2027, 3, 12), 类别='办公费', 摘要='打印机、标签纸', 金额=860, 账户='备用金'))
    F.sort(key=lambda x: x['日期']); staff = [x['员工'] for x in d['基础']['员工']]
    for m in range(1, 7):
        for p in staff:
            T[GZ].append({k: v for k, v in dict(月份=202700 + m, 姓名=p, 计件=m2(R.randint(3, 14) * 100) if p in ('小甲', '小丁') else None, 补贴=200 if p == '小丙' else None, 扣款=80 if (p, m) == ('小乙', 3) else None, 个税=m2(R.uniform(20, 90)) if p == '小甲' else None).items() if v is not None})
    T[GD] = [dict(名称='打包工作台、货架', 类别='设备、车辆等', 数量=1, 日期=D(2026, 3, 10), 原值=12600, 残值=.05, 月数=60, 已提=1795.5, 用途='仓库'), dict(名称='电脑三台', 类别='设备、车辆等', 数量=3, 日期=D(2026, 8, 2), 原值=13500, 残值=.05, 月数=36, 已提=1425, 用途='管理'), dict(名称='摄影棚装修', 类别='装修、场地（待摊）', 数量=1, 日期=D(2027, 2, 15), 原值=9600, 供应商=U[10], 月数=24, 用途='仓库', 对象='A1店')]
    T[FL] = [dict(日期=D(2027, 6, 30), 摘要='计提第二季度所得税', 借方='所得税费用', 贷方='应交税费', 金额=1800)]
    # 钱：先算好每个店铺该结多少、每个单位欠多少（独立模型算的），再排到账、付款
    m0 = model.Model(d); Z = T[ZJ]; add = lambda day, acc, cat, zy, sr=None, zc=None, **k: Z.append({a: v for a, v in dict(日期=day, 账户=acc, 类别=cat, 摘要=zy, 收入=sr, 支出=zc, **k).items() if v is not None})
    half = lambda s, a, b: m2(sum(z['ys'] for z in m0.D if z['ob'] == s and a <= z['day'] <= b))
    for m in range(1, 7):
        for s in S:
            if m == 1 and S[s][5]:
                add(D(2027, 1, 8), purse(s), '平台结算到账', '上年 12 月下半月货款', S[s][5], 对象=s)
            v = half(s, D(2027, m, 1), D(2027, m, 15)); v > 0 and add(D(2027, m, 24), purse(s), '平台结算到账', f'{m} 月上半月货款', v, 对象=s)
            if m > 1:
                v = half(s, D(2027, m - 1, 16), eom(2027, m - 1)); v > 0 and add(D(2027, m, 9), purse(s), '平台结算到账', f'{m - 1} 月下半月货款', v, 对象=s)
        for p in 'ABCD':
            bal = 0
            for day in (D(2027, m, 11), D(2027, m, 26)):
                got = sum(z.get('收入', 0) for z in Z if z['账户'] == p + '平台钱包' and z['日期'] <= day) - sum(z.get('支出', 0) for z in Z if z['账户'] == p + '平台钱包'); amt = int(got / 100) * 100; amt > 500 and add(day, p + '平台钱包', '内部转账', '提到银行', None, amt, 对方='基本户')
        for u in U:
            owe = sum(v if not f else v for q, v, f in m0.P[2].get(u, []) if q is None or q < D(2027, m, 1)) - sum(z.get('支出', 0) for z in Z if z.get('单位') == u); owe = m2(owe); owe > 5 and add(D(2027, m, 20 if u in U[:4] else 12), '基本户', '付快递、海外仓账单' if u in U[6:10] else '付供应商、代工厂货款', f'付 {m - 1 or 12} 月底前的账', None, owe if u != U[1] or m % 2 else m2(owe * .6), 单位=u)
        W = [w for w in m0.W if w['ym'] == 202700 + m - 1]; add(D(2027, m, 10), '基本户', '发放工资', '发上个月工资', None, m2(sum(w['实发'] for w in W)) if W else 22700); add(D(2027, m, 15), '基本户', '缴社保公积金', '社保', None, m2(sum(w['个'] + w['公'] for w in W)) if W else 6800)
        m % 3 == 1 and add(D(2027, m, 14), '基本户', '缴增值税、附加税' if m > 1 else '缴个税、以前欠的税', '上季度的税', None, 5260.4 if m > 1 else 3600); add(D(2027, m, 21), '基本户', '利息收入' if m % 3 == 0 else '银行手续费', '结息' if m % 3 == 0 else '转账手续费', 66.3 if m % 3 == 0 else None, None if m % 3 == 0 else 35)
        add(D(2027, m, 6), '基本户', '付头程、关税、包装物', '买纸箱、气泡膜', None, m2(R.randint(500, 900))); m % 2 and add(D(2027, m, 3), '基本户', '内部转账', '补备用金', None, 2000, 对方='备用金')
    add(D(2027, 6, 28), '基本户', '付头程、关税、包装物', '海外二仓头程账单', None, 1650); Z.sort(key=lambda x: x['日期'])
    buy = [(z['day'] + dt.timedelta(8), z['u'], z['je']) for z in m0.G if z['t'] == 2]; by = Co.Counter()
    for q, u, v in buy:
        by[min(eom(q.year, q.month), D(2027, 6, 30)), u] += v
    T[JP] = invoices(R, JP, d['公司'], [(q, u, m2(v)) for (q, u), v in sorted(by.items()) if q < D(2027, 6, 1)], 5000); T[XP] = invoices(R, XP, d['公司'], sorted([(D(2027, R.randint(1, 6), R.randint(1, 28)), R.choice(['个人', '个人', '个人', U[11]]), m2(R.choice([469, 1380, 258, 758, 3280, 169]))) for _ in range(36)], key=lambda x: x[0]), 8000)
    return d


def rough(R, d, last, n, bad):
    """订单的难资料：没登记的店铺商品仓库、早于启用、没填、重复单号、退款、负数、代工没价、改过的费用"""
    T, start = d['表'], d['启用']; oops = lambda p=bad: R.random() < p; O = []; nos = []; span = (last - start).days; shops = [x[0] for x in SHOP]; whs = [w[0] for w in WH]
    for i in range(n):
        day = start - dt.timedelta(R.randint(1, 30)) if oops(bad / 2) else start + dt.timedelta(R.randint(0, span)); q = R.choices([1, 2, 3, 12], [80, 12, 6, 2])[0]; it = R.choice(NAMES); p = INFO[it][4]; no = f'NO{i:07d}'
        if nos and R.random() < .08:
            no, d2 = R.choice(nos[-40:]); day = d2 if R.random() < .5 else day
        nos.append((no, day)); x = dict(日期=day, 对象=R.choice(shops), 单号=no, 货品=it, 仓库=R.choice(whs) if R.random() < .5 else None, 数量=q, 成交=m2(p * q * R.uniform(.5, 1.3)))
        z = R.random()
        if z < .06: x.update(退款=x['成交'], 退数=q)
        elif z < .1: x['退款'] = m2(x['成交'] * R.random())
        elif z < .14: x.update(数量=None, 成交=None, 退款=m2(R.uniform(20, 300)), 退数=R.choice([None, 1]))
        elif z < .16: x.update(数量=-1, 成交=-m2(p))
        for k in ('头改', '扣改', '佣改', '尾改', '操改', '包改'):
            if R.random() < .03: x[k] = R.choice([0, m2(R.uniform(1, 60))])
        if R.random() < .03: x['成改'] = m2(R.uniform(10, 300))
        if bad:
            if oops(): x['对象'] = R.choice([None, '没有的店'])
            if oops(): x['货品'] = R.choice([None, '没有的货'])
            if oops(): x['仓库'] = '没有的仓'
            if oops(): x['数量'] = R.choice([None, 0])
            if oops(bad / 3): x['日期'] = None
            if oops(): x['单号'] = R.choice([None, i, ' ' + no + ' '])
            if oops(): x['退数'] = q + 1
        O.append({k: v for k, v in x.items() if v is not None})
    O.sort(key=lambda x: (x.get('日期') or start) + dt.timedelta(R.randint(-4, 4))); T[DD] = O


def make(kind='nice', seed=0):
    R = random.Random({'nice': 27, 'hard': 11, 'few': 3, 'none': 1, 'big': 8}[kind] + 100 * seed); start = D(2027, 1, 1); d = blank(start, '示例改装汽配有限公司（假资料）')
    if kind == 'none':
        return d
    base_of(d)
    if kind == 'nice':
        return nice(R, d)
    last = {'hard': D(2028, 3, 20), 'few': D(2027, 1, 9), 'big': D(2028, 6, 30)}[kind]
    if kind == 'hard':                                              # 设定也有缺的
        b = d['基础']; b['对象'][2]['象仓'] = None; b['对象'][4]['象台'] = '没有的平台'; b['仓库'][5]['仓单'] = None; b['仓库'][1]['仓单'] = '没登记的快递'; b['代工价'] = b['代工价'][3:] + [dict(代仓='代工甲厂', 代货='碳纹尾翼', 代起=D(2027, 6, 1), 代价=220), dict(代仓='东仓', 代货='碳纹尾翼', 代价=9), dict(代仓='代工甲厂', 代货='没有的货', 代价=9)]
    n = {FY: 90, ZJ: 160, JH: 170, GZ: 60, GD: 14, FL: 24, XP: 70, JP: 60} if kind == 'hard' else {FY: 4, ZJ: 6, JH: 8, GZ: 3, GD: 2, FL: 2, XP: 6, JP: 6} if kind == 'few' else {k: CAP[k] - 20 for k in CAP}
    if kind == 'big':                                               # 名单也放满：500 种商品、30 个店铺、270 个单位、10 个仓库
        b = d['基础']; b['货品'] += [dict(货品=f'配件{i:03d}', 货单='件', 货类=f'分类{i % 9}', 货参=R.randint(10, 900)) for i in range(N_HP - len(NAMES))]; b['对象'] += [dict(对象=f'店{i:02d}', 象台='ABCD'[i % 4] + '平台', 象扣=.05, 象佣=.03, 象仓='东仓') for i in range(N_OB - len(SHOP))]; b['仓库'] += [dict(仓库=f'仓{i}', 仓类='自仓', 仓单=U[6], 单运=9, 件运=2) for i in range(N_WH - len(WH))]; b['单位'] += [(f'单位{i:03d}', '供应商') for i in range(UN0 - len(b['单位']))]
        for x in b['货品'][len(NAMES):]:
            INFO[x['货品']] = (x['货品'], '', '件', x['货参'], x['货参'] * 2, x['货参'] * 3, None, None, 0, None, None)
        NAMES[:] = [x['货品'] for x in b['货品']]; SHOP[:] = [(x['对象'],) for x in b['对象']]; WH[:] = [(w['仓库'],) for w in b['仓库']]
    rough(R, d, last, {'hard': 420, 'few': 12, 'big': CAP[DD] - 20}[kind], .04 if kind == 'hard' else 0 if kind == 'few' else .005); hard(R, d, last, n, bad=.05 if kind == 'hard' else .01 if kind == 'big' else 0)
    return d


dat = make('nice'); LAID_DEMO = laid_of(dat, 30)
fill = lambda wb: write(wb, dat)


def pick(wb):
    """示范本打开时先选好的"""
    if '对账单' in wb.sheetnames:
        wb['对账单']['B3'].value = U[0]
