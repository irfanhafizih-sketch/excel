"""示范（测试）资料：美容店、美发店两家，跨年。make() 回传纯资料（跟表格无关，check.py 用同一份独立算）；write() 填进录入本。hard=True 混进各种难搞的情况。"""
import datetime as dt, random
from lay import *
from kit_e import opening_cols

D = dt.date
CO = ['美容店', '美发店']
FULL = ['示范甲美容服务有限公司', '示范乙美发店（个体工商户）']
#        姓名        公司 岗位   用途  底薪  保底  系数 个社 公社
YG = [('陈店长', 0, '店长', '管理', 8000, None, 1, 420, 1080), ('林美容', 0, '美容师', '服务', 3000, 5000, 1, 380, 960), ('苏美容', 0, '美容师', '服务', 3000, 5000, 1.1, None, None), ('艾助理', 0, '美容助理', '服务', 2800, 3500, 1, None, None), ('赵前台', 0, '前台', '销售', 3500, None, 1, None, None),
      ('周店长', 1, '店长', '管理', 8500, None, 1, 420, 1080), ('阿杰', 1, '发型师', '服务', 3000, 6000, 1, 380, 960), ('阿峰', 1, '发型师', '服务', 3000, 6000, 1.05, None, None), ('小飞', 1, '发型助理', '服务', 2600, 3200, 1, None, None), ('钱前台', 1, '前台', '销售', 3500, None, 1, None, None)]
SVC = {0: ['面部基础护理', '深层补水', '肩颈按摩'], 1: ['洗剪吹', '烫发', '染发', '头皮护理']}
GOOD = {0: ['面霜', '精华液'], 1: ['洗发水']}
USE = {0: ['面膜（院装）'], 1: ['染膏', '烫发药水']}
COST = {'面霜': 98, '精华液': 145, '洗发水': 32, '面膜（院装）': 65, '染膏': 12.5, '烫发药水': 28}
SUP = ['康妍化妆品批发', '美发用品批发部', '仪器设备公司', '房东王先生', '装修队']
NAMES = '张 王 李 赵 刘 陈 杨 黄 周 吴 徐 孙 马 朱 胡 郭 何 高 林 罗 郑 梁 谢 宋 唐 许 韩 冯 邓 曹'.split()
BIG = {'面霜', '精华液'}
m2 = lambda x: round(x + 1e-9, 2)


def make(seed=5, hard=False, start=D(2026, 11, 1), last=D(2027, 2, 24), per=1.0, open_=True, nice=False, wages=True):
    R = random.Random(seed); d = dict(启用=start, 公司=list(zip(CO, FULL)), 基数='确认收入', 沉睡=60)
    acc = [(c, f'{CO[c]}-{t}', y) for c in (0, 1) for t, y in (('现金', '现金'), ('基本户', '银行'), ('微信', '微信'), ('支付宝', '支付宝'), ('美团', '平台'), ('抖音', '平台'))]
    base = {'现金': 6800, '基本户': 186500.5, '微信': 21450.3, '支付宝': 9320, '美团': 3180, '抖音': 0}
    d['账户'] = [(CO[c], n, y, (base[n.split('-')[1]] + (12000 if c and y == '银行' else 0)) if open_ else 0) for c, n, y in acc]
    d['员工'] = [dict(zip(('员工', '员公司', '岗位', '员用途', '底薪', '保底', '系数', '员个社', '员公社'), (n, CO[c], *x))) for n, c, *x in YG]
    d['货品'] = [dict(zip(('货品', '货类', '大类', '货单', '标价', '提成1', '提成2', '提成3'), x)) for x in ITEMS]
    d['档'] = [(CO[0], 12000, .02), (CO[0], 20000, .04), (CO[1], 12000, .02), (CO[1], 20000, .035)]
    d['储提'], d['次提'] = [.02, .02], [.03, .025]
    d['单位'] = list(SUP); T = {s: [] for s in LEDGERS}; d['表'] = T
    vip = [(f'{NAMES[i % 30]}{"女士" if i % 3 else "先生"}{1000 + i * 37 % 9000:04d}', i % 2) for i in range(int(44 if per <= 1 else 44 * per))]
    for i, (n, c) in enumerate(vip):
        T[HY].append(dict(会员=n, 公司=CO[c], 手机=f'139****{1000 + i * 37 % 9000:04d}', 生日=f'{1 + i % 12}-{1 + i % 28}', 备注='敏感肌' if i % 9 == 0 else None))
    price = {x['货品']: x['标价'] for x in d['货品']}; pay = lambda c: R.choice([f'{CO[c]}-微信'] * 5 + [f'{CO[c]}-支付宝'] * 3 + [f'{CO[c]}-现金', f'{CO[c]}-美团'])
    card, times, no, ev = {}, {}, [0], []                                   # 储值余额、次卡余额
    days = [start + dt.timedelta(i) for i in range((last - start).days + 1)]
    if open_:
        for i, (n, c) in enumerate(vip[:14]):
            if i % 3 == 2:
                g = R.choice(SVC[c][-2:]); k = R.randint(3, 9); a = m2(k * price[g] * .7); T[KK].append(dict(日期=None, 公司=CO[c], 会员=n, 类型=KT[3], 项目=g, 实收=a, 次数=k)); times[n, g] = k
            else:
                a = R.choice([600, 1250.5, 2000, 3480]); z = m2(a * .2); T[KK].append(dict(日期=start if i % 2 else None, 公司=CO[c], 会员=n, 类型=KT[2], 实收=a, 赠送=z, 欠款=300 if i == 4 else None)); card[n] = m2(a + z)
    def topup(day, n, c, kind=None):
        no[0] += 1; who = R.choice([w for w in YG if w[1] == c]); two = R.random() < .25; o = dict(日期=day, 公司=CO[c], 单号=f'K{no[0]:04d}', 会员=n, 账户=pay(c), 人1=who[0], 人2=YG[0 if c == 0 else 5][0] if two and who[2] != '店长' else None)
        if kind == '次' or (kind is None and R.random() < .35):
            g = R.choice(SVC[c][1:]); k = R.choice([5, 10, 12]); z = R.choice([None, 1, 2]); a = m2(k * price[g] * .75); T[KK].append(dict(o, 类型=KT[1], 项目=g, 实收=a, 次数=k, 赠送=z)); times[n, g] = times.get((n, g), 0) + k + (z or 0)
        else:
            a, z = R.choice([(1000, 100), (2000, 300), (3000, 600), (5000, 1200), (500, None)]); q = 500 if a >= 3000 and R.random() < .3 else None
            T[KK].append(dict(o, 类型=KT[0], 实收=a - (q or 0), 欠款=q, 赠送=z)); card[n] = card.get(n, 0) + a + (z or 0)
    def visit(day, c):
        no[0] += 1; o = dict(日期=day, 公司=CO[c], 单号=f'X{no[0]:05d}'); v = R.random() < .72; n = R.choice([x for x, y in vip if y == c]) if v else None
        if v and R.random() < .10 and sum(card.get(n, 0) for _ in (1,)) < 400:
            topup(day, n, c)
        for _ in range(R.choice([1, 1, 1, 2])):
            g = R.choice(SVC[c] * 3 + GOOD[c]); p = g in BIG or g == '洗发水'; fw = R.choice([w for w in YG if w[1] == c and w[2] in ('美容师', '发型师')]); o2 = dict(o, 会员=n, 项目=g, 数量=1, 人1=(R.choice([w for w in YG if w[1] == c])[0] if p else fw[0]))
            if not p and c == 1 and R.random() < .5:
                o2['人2'] = '小飞'
            if not p and c == 0 and R.random() < .3:
                o2['人3'] = '赵前台'
            amt = price[g]
            if R.random() < .25:
                o2['单价'] = amt = m2(amt * R.choice([.9, .85, .8]))
            if R.random() < .12:
                o2['实额'] = amt = float(int(amt / 5) * 5)
            if times.get((n, g), 0) >= 1:
                o2.update(方式=FF[2]); times[n, g] -= 1; o2.pop('单价', None); o2.pop('实额', None)
            elif n and card.get(n, 0) >= amt:
                o2.update(方式=FF[1]); card[n] = m2(card[n] - amt)
            elif n and card.get(n, 0) > 30:
                x = m2(amt - card[n]); o2.update(方式=FF[1], 另收=x, 账户=pay(c)); card[n] = 0
            elif n and R.random() < .04:
                o2.update(方式=FF[3])
            elif n and R.random() < .05 and not p:
                o2.update(方式=FF[4]); o2.pop('单价', None); o2.pop('实额', None)
            else:
                o2.update(方式=FF[0], 账户=pay(c))
            T[XF].append(o2)
    for day in days:
        wk = day.weekday() >= 5
        for c in (0, 1):
            for _ in range(max(0, int((R.randint(3, 6) + (3 if wk else 0) + c * 2) * per + R.random() * .9))):
                visit(day, c)
        if day.day in (3, 12, 21, 27):
            for c in (0, 1):
                n = R.choice([x for x, y in vip if y == c]); topup(day, n, c)
        if day.day in (2, 16):
            for c in (0, 1):
                for g in GOOD[c] + USE[c]:
                    k = (10 if g in BIG else 24) * max(1, int(per)); T[JH].append(dict(日期=day, 公司=CO[c], 类型=JT[0], 单位=SUP[c], 单号=f'J{day:%m%d}', 货品=g, 数量=k, 单价=m2(COST[g] * R.uniform(.97, 1.05))))
        if day.day in (10, 25):
            for c in (0, 1):
                for g in USE[c]:
                    T[JH].append(dict(日期=day, 公司=CO[c], 类型=JT[1], 货品=g, 数量=R.randint(4, 9)))
        if day.day == 28:
            T[JH].append(dict(日期=day, 公司=CO[0], 类型=JT[2], 货品='面霜', 数量=R.choice([1, -1, 2])))
        ev.append(day)
        if day.day == 5:
            for c in (0, 1):
                T[ZJ].append(dict(日期=day, 账户=f'{CO[c]}-基本户', 类别='房租', 摘要=f'{day.month}月房租', 支出=12000 if c == 0 else 9500)); T[ZJ].append(dict(日期=day, 账户=f'{CO[c]}-微信', 类别='物业、水电费', 摘要='水电', 支出=m2(R.uniform(1400, 2300))))
        if day.day == 8:
            for c in (0, 1):
                T[ZJ].append(dict(日期=day, 账户=f'{CO[c]}-基本户', 类别='付供应商货款', 摘要='付货款', 支出=2000 if c == 0 else 1200, 单位=SUP[c])); T[ZJ].append(dict(日期=day, 账户=f'{CO[c]}-现金', 类别='布草清洗、易耗品', 摘要='毛巾清洗', 支出=m2(R.uniform(280, 460))))
        if day.day == 18:
            T[ZJ] += [dict(日期=day, 账户='美容店-美团', 类别='内部转账', 摘要='美团提现', 支出=600, 对方='美容店-基本户'), dict(日期=day, 账户='美容店-美团', 类别='平台佣金、手续费', 摘要='美团佣金', 支出=36.5),
                      dict(日期=day, 账户='美发店-微信', 类别='内部转账', 摘要='微信提现', 支出=5000, 对方='美发店-基本户'), dict(日期=day, 账户='美容店-微信', 类别='内部转账', 摘要='微信提现', 支出=26000, 对方='美容店-基本户') if day != start else {}, dict(日期=day, 账户='美容店-微信', 类别='广告、推广费', 摘要='抖音投流', 支出=900), dict(日期=day, 账户='美发店-基本户', 类别='利息收入', 摘要='存款利息', 收入=12.35),
                      dict(日期=day, 账户='美容店-基本户', 类别='缴增值税、附加税', 摘要='缴税', 支出=m2(R.uniform(500, 900)))]
        if day.day == 20:
            T[ZJ] += [dict(日期=day, 账户='美容店-基本户', 归属='美发店', 类别='办公费', 摘要='替美发店买收银机纸', 支出=168), dict(日期=day, 账户='美容店-微信', 类别='内部转账', 摘要='借给美发店周转', 支出=2000, 对方='美发店-微信')]
    D1 = lambda m, x: D(start.year + (start.month - 1 + m) // 12, (start.month - 1 + m) % 12 + 1, x)
    T[ZJ] += [dict(日期=D1(0, 9), 账户='美容店-现金', 类别='收回会员欠款', 摘要='还上次欠款', 收入=300, 单位=vip[4][0])] if open_ else []
    T[ZJ] += [dict(日期=D1(0, 6), 账户='美发店-基本户', 类别='借入短期借款', 摘要='银行经营贷', 收入=50000), dict(日期=D1(2, 6), 账户='美发店-基本户', 类别='借款利息', 摘要='利息', 支出=412.5), dict(日期=D1(1, 15), 账户='美容店-基本户', 类别='买设备、装修付款', 摘要='付射频仪首款', 支出=20000, 单位=SUP[2]),
              dict(日期=D1(2, 11), 账户='美容店-基本户', 类别='分红', 摘要='股东分红', 支出=8000), dict(日期=D1(1, 3), 账户='美发店-现金', 类别='员工借支、还款', 摘要='阿杰借支', 支出=1500), dict(日期=D1(2, 3), 账户='美发店-现金', 类别='员工借支、还款', 摘要='阿杰还款', 收入=1500)]
    T[GD] += [dict(公司=CO[0], 名称='美容床 6 张', 类别='设备家具', 日期=D(2025, 6, 10), 原值=18000, 残值=.05, 月数=60, 已提=4845, 用途='服务'), dict(公司=CO[1], 名称='烫发机、椅子', 类别='设备家具', 日期=D(2025, 3, 5), 原值=26000, 残值=.05, 月数=60, 已提=8233.4, 用途='服务'),
              dict(公司=CO[0], 名称='门店装修', 类别='装修（长期待摊）', 日期=D(2025, 5, 20), 原值=96000, 残值=0, 月数=48, 已提=36000, 用途='管理'), dict(公司=CO[1], 名称='门店装修', 类别='装修（长期待摊）', 日期=D(2025, 2, 20), 原值=72000, 残值=0, 月数=48, 已提=31500, 用途='管理')] if open_ else []
    T[GD] += [dict(公司=CO[0], 名称='射频美容仪', 类别='设备家具', 日期=D1(1, 12), 原值=36800, 供应商=SUP[2], 残值=.05, 月数=36, 用途='服务')]
    T[FL] += [dict(日期=D1(1, 28), 公司=CO[0], 摘要='计提 12 月物业费', 借方='管理费用', 贷方='应付账款', 金额=860, 单位=SUP[3])]
    d['科目期初'] = {'其他应收款': [24000, 18000], '短期借款': [0, 0], '应付职工薪酬': [28650, 31200], '应交税费': [760, 0], '其他应付款': [0, 20000], '长期借款': [0, 0], '实收资本': [200000, 150000]} if open_ else {}
    d['往来期初'] = [(0, SUP[0], 5600), (1, SUP[1], 3280.5), (0, SUP[4], 6000)] if open_ else []
    d['存货期初'] = [(0, '面霜', 12, 1170), (0, '精华液', 8, 1152), (0, '面膜（院装）', 20, 1300), (1, '洗发水', 30, 960), (1, '染膏', 40, 500), (1, '烫发药水', 25, 700)] if open_ else []
    if hard:
        tricky(d, R, start, vip, D1)
    for s in (KK, XF, ZJ, JH, FL):                                          # 大致按日期录，偶尔补录
        T[s].sort(key=lambda x: (x.get('日期') or start) if not isinstance(x.get('日期'), str) else start)
        if hard:
            for _ in range(6):
                if len(T[s]) > 12:
                    i, j = R.randrange(5, len(T[s])), R.randrange(5, len(T[s])); T[s].insert(j, T[s].pop(i))
    if wages:
        import check
        ms = sorted({(x.year, x.month) for x in days}); ms = ms[:-1] if last.month == (last + dt.timedelta(1)).month else ms
        for y, m in ms:
            for w in YG:
                T[GZ].append(dict(月份=y * 100 + m, 姓名=w[0], 补贴=200 if w[2] in ('美容师', '发型师') and m % 2 else None, 扣款=50 if w[0] == '小飞' and m == 12 else None, 个税=35.5 if w[2] == '店长' else None))
        if hard:
            T[GZ].insert(3, dict(月份=start.year * 100 + start.month - 1, 姓名='阿杰')); T[GZ].append(dict(月份=ms[-1][0] * 100 + ms[-1][1], 姓名='不存在的人')); T[GZ][0]['改底'] = 0; T[GZ][1]['个社'] = 0; T[GZ][2]['公社'] = 333.33
        W = check.Model(d).wages()
        for (ym, c), v in sorted(W.items()):
            y, m = ym // 100, ym % 100; nx = D(y + m // 12, m % 12 + 1, 10)
            if nx <= last and v['实发']:
                T[ZJ].append(dict(日期=nx, 账户=f'{CO[c]}-基本户', 类别='发放工资提成', 摘要=f'发{m}月工资', 支出=v['实发'])); s = m2(v['个'] + v['公'])
                s and T[ZJ].append(dict(日期=nx, 账户=f'{CO[c]}-基本户', 类别='缴社保公积金', 摘要=f'{m}月社保', 支出=s)); v['个税'] and T[ZJ].append(dict(日期=nx, 账户=f'{CO[c]}-基本户', 类别='缴个税、以前欠的税', 摘要=f'{m}月个税', 支出=v['个税']))
        if open_:
            for c in (0, 1):
                T[ZJ].append(dict(日期=D1(0, 10), 账户=f'{CO[c]}-基本户', 类别='发放工资提成', 摘要='发启用前欠的工资', 支出=d['科目期初']['应付职工薪酬'][c]))
        T[ZJ].sort(key=lambda x: x['日期'] if isinstance(x.get('日期'), D) else start)
    return d


def tricky(d, R, start, vip, D1):
    """各种难搞的情况：跨店扣卡、钱进别家账户、退卡、退货、扣超、补录、名称有星号、没登记、没日期、早于启用、长单号……"""
    T = d['表']; a, b = vip[0][0], vip[1][0]; T[HY] += [dict(会员='星*号0001', 公司=CO[0]), dict(会员='星星号0001', 公司=CO[1]), dict(会员='没选公司9999')]; d['单位'] += ['批发*部', '批发大部']
    d['货品'] += [dict(货品='A*霜', 货类='产品', 大类='护肤品', 货单='瓶', 标价=100, 提成1=.1), dict(货品='AB霜', 货类='产品', 大类='护肤品', 货单='瓶', 标价=60, 提成1=6), dict(货品='没类型', 标价=50), dict(货品='停售护理', 货类='服务', 大类='美容', 标价=None, 提成1=.2)]
    w = '林美容'; s = D1(1, 14)
    T[KK] += [dict(日期=D1(0, 20), 公司=CO[1], 单号='T1', 会员=a, 类型=KT[0], 实收=3000, 赠送=600, 账户='美发店-微信', 人1='钱前台', 人2='周店长'), dict(日期=D1(0, 21), 公司=CO[0], 单号='T2', 会员='星*号0001', 类型=KT[1], 项目='肩颈按摩', 实收=1000, 欠款=333.33, 次数=7, 赠送=2, 账户='美发店-现金', 人1=w),
              dict(日期=D1(0, 22), 公司=CO[0], 会员='没这个人', 类型=KT[0], 实收=500, 账户='美容店-现金', 人1=w), dict(日期=D1(0, 23), 公司=CO[0], 会员=a, 类型=KT[1], 实收=500, 次数=5, 账户='美容店-现金'), dict(日期=None, 公司=CO[0], 会员=a, 类型=KT[0], 实收=88, 账户='美容店-现金'),
              dict(日期=start - dt.timedelta(9), 公司=CO[0], 会员=a, 类型=KT[0], 实收=77, 账户='美容店-现金'), dict(日期=D1(1, 2), 公司=CO[0], 会员=a, 类型=KT[0], 实收=0, 赠送=200, 人1=w), dict(日期=D1(1, 3), 公司=CO[1], 会员='星星号0001', 类型=KT[0], 实收=700, 人1='阿杰'), dict(日期=D1(1, 4), 公司=CO[0], 会员=a, 类型=KT[0], 实收=66)]
    T[XF] += [dict(日期=s, 公司=CO[1], 单号='1234567890123456', 会员=a, 项目='染发', 数量=1, 方式=FF[1], 人1='阿杰', 人2='小飞'), dict(日期=s, 公司=CO[1], 单号='1234567890123457', 会员=a, 项目='洗发水', 数量=2, 方式=FF[1], 另收=50, 账户='美容店-微信', 人1='阿峰'), dict(日期=s, 公司=CO[0], 单号='T5', 会员='星*号0001', 项目='肩颈按摩', 数量=2, 方式=FF[2], 人1=w, 人3='赵前台'),
              dict(日期=s, 公司=CO[0], 单号='T5', 会员='星*号0001', 项目='A*霜', 数量=3, 实额=250, 方式=FF[3], 另收=100, 账户='美容店-现金', 人1=w), dict(日期=s, 公司=CO[0], 单号='T6', 项目='AB霜', 数量=2, 方式=FF[0], 账户='美容店-支付宝', 人1=w), dict(日期=s + dt.timedelta(2), 公司=CO[0], 单号='T7', 项目='AB霜', 数量=-1, 方式=FF[0], 账户='美容店-支付宝', 人1=w),
              dict(日期=s + dt.timedelta(5), 公司=CO[0], 单号='T8', 会员='星*号0001', 项目='肩颈按摩', 数量=2, 方式=FF[6], 另收=280, 账户='美容店-现金'), dict(日期=s + dt.timedelta(6), 公司=CO[1], 单号='T9', 会员=a, 实额=600, 方式=FF[5], 另收=480, 账户='美发店-微信'), dict(日期=s, 公司=CO[0], 会员=a, 项目='面霜', 数量=1, 方式=FF[4], 人1=w),
              dict(日期=s, 公司=CO[0], 会员='没这个人', 项目='面霜', 数量=1, 方式=FF[0], 账户='美容店-现金'), dict(日期=s, 公司=CO[0], 项目='没登记项目', 数量=1, 实额=39, 方式=FF[0], 账户='美容店-现金'), dict(日期=s, 公司=CO[0], 项目='没类型', 数量=1, 方式=FF[0], 账户='美容店-现金'), dict(日期=None, 公司=CO[0], 项目='面霜', 数量=1, 方式=FF[0], 账户='美容店-现金'), dict(日期=s, 公司=CO[0], 项目='面霜', 数量=1, 账户='美容店-现金'),
              dict(日期=start - dt.timedelta(3), 公司=CO[0], 项目='面霜', 数量=1, 方式=FF[0], 账户='美容店-现金'), dict(日期=s, 公司=CO[0], 会员=b, 项目='深层补水', 数量=3, 方式=FF[2], 人1='苏美容'), dict(日期=s, 公司=CO[0], 单号='T10', 会员='没选公司9999', 项目='停售护理', 数量=1, 实额=120, 方式=FF[3], 人1=w), dict(日期=D1(2, 2), 公司=CO[1], 单号='T11', 项目='A*霜', 数量=2, 方式=FF[0], 人1='阿峰'), dict(日期=s, 公司=CO[0], 单号='T12', 会员='星*号0001', 项目='面霜', 数量=1, 方式=FF[1], 人1=w)]
    T[ZJ] += [dict(日期=D1(1, 20), 账户='美容店-现金', 类别='收回会员欠款', 摘要='还欠款', 收入=133.33, 单位='星*号0001'), dict(日期=D1(1, 21), 账户='美发店-现金', 类别='收回会员欠款', 摘要='别家账户收欠款', 收入=50, 单位='星*号0001'), dict(日期=D1(1, 9), 账户='美容店-现金', 类别='付供应商货款', 支出=100, 单位='批发*部'), dict(日期=D1(1, 9), 账户='美容店-现金', 类别='付供应商货款', 支出=66, 单位='没登记的'),
              dict(日期=D1(1, 10), 账户='美容店-现金', 摘要='没选类别', 支出=33.3), dict(日期=D1(1, 10), 账户='没有这个户', 类别='房租', 支出=1), dict(日期=None, 账户='美容店-现金', 类别='房租', 支出=2), dict(日期=start - dt.timedelta(1), 账户='美容店-现金', 类别='房租', 支出=3), dict(日期=D1(1, 11), 账户='美容店-现金', 类别='内部转账', 支出=44), dict(日期=D1(1, 11), 账户='美发店-基本户', 类别='内部转账', 收入=700, 对方='美容店-基本户'),
              dict(日期=D1(2, 12), 账户='美发店-基本户', 归属='美容店', 类别='付供应商货款', 支出=500, 单位=SUP[0]), dict(日期=D1(2, 12), 账户='美容店-现金', 类别='收回会员欠款', 收入=9, 单位='没这个人'), dict(日期=D1(2, 13), 账户='美容店-基本户', 类别='付供应商货款', 收入=88.8, 摘要='供应商退款', 单位=SUP[0]), dict(日期=D1(2, 20), 账户='美发店-基本户', 类别='归还短期借款', 支出=10000)]
    T[JH] += [dict(日期=D1(0, 11), 公司=CO[0], 类型=JT[0], 单位='批发*部', 货品='A*霜', 数量=5, 实额=211.11), dict(日期=D1(1, 1), 公司=CO[0], 类型=JT[0], 单位='批发大部', 货品='AB霜', 数量=4, 单价=20.005), dict(日期=D1(1, 5), 公司=CO[0], 类型=JT[3], 货品='面霜', 数量=2), dict(日期=D1(1, 6), 公司=CO[1], 类型=JT[3], 货品='洗发水', 数量=3), dict(日期=D1(1, 7), 公司=CO[0], 类型=JT[0], 单位=SUP[0], 货品='面霜', 数量=-1, 单价=99),
              dict(日期=D1(1, 8), 公司=CO[0], 类型=JT[2], 货品='精华液', 数量=-1), dict(日期=D1(2, 25) if False else D1(2, 22), 公司=CO[1], 类型=JT[0], 单位='批发*部', 货品='A*霜', 数量=6, 单价=41), dict(日期=D1(1, 8), 公司=CO[0], 类型=JT[0], 单位=SUP[0], 货品='没登记', 数量=1, 单价=5), dict(日期=D1(1, 8), 公司=CO[0], 类型=JT[0], 货品='面霜', 数量=1, 单价=5), dict(日期=None, 公司=CO[0], 类型=JT[1], 货品='面霜', 数量=1), dict(日期=D1(2, 1), 公司=CO[0], 类型=JT[1], 货品='面膜（院装）', 数量=200)]
    T[GD] += [dict(公司=CO[1], 名称='旧洗头床', 类别='设备家具', 日期=D(2023, 1, 8), 原值=7000, 残值=.05, 月数=36, 已提=6650, 用途='服务', 处置=D1(2, 18)), dict(公司=CO[1], 名称='空调', 类别='设备家具', 日期=D(2026, 8, 8), 原值=5000, 残值=0, 月数=24, 已提=625, 用途='销售', 处置=D1(1, 20)), dict(公司=CO[0], 名称='没填月数', 类别='设备家具', 日期=D1(0, 15), 原值=999, 供应商=SUP[2]), dict(公司=CO[0], 名称='快提完', 类别='设备家具', 日期=D(2024, 1, 1), 原值=1200, 残值=0, 月数=36, 已提=1130, 用途='管理')]
    T[FL] += [dict(日期=D1(1, 27), 公司=CO[0], 摘要='计提所得税', 借方='所得税费用', 贷方='应交税费', 金额=1200), dict(日期=D1(2, 5), 公司=CO[0], 摘要='减免会员欠款', 借方='营业外支出', 贷方='应收账款（会员欠款）', 金额=20, 单位='星*号0001'), dict(日期=D1(1, 27), 公司=CO[0], 摘要='缺贷方', 借方='管理费用', 金额=5), dict(日期=D1(2, 6), 公司=CO[1], 摘要='房租还没付', 借方='管理费用', 贷方='应付账款', 金额=9500, 单位=SUP[3]), dict(日期=D1(2, 7), 公司=CO[1], 摘要='冲应付', 借方='应付账款', 贷方='营业外收入', 金额=.5, 单位=SUP[1])]


def write(wb, dat, only=None):
    S = lambda s: wb[s] if s in wb.sheetnames else None; day = lambda v: dt.datetime.combine(v, dt.time()) if isinstance(v, dt.date) and not isinstance(v, dt.datetime) else v
    if S(JC) is not None:
        j = wb[JC]; put_ = lambda k, i, v: setattr(j[f'{B[k]}{T0 + i}'], 'value', v)
        for i, (a, b) in enumerate(dat['公司']):
            put_('简称', i, a), put_('全称', i, b), put_('储提', i, dat['储提'][i]), put_('次提', i, dat['次提'][i])
        j[f'C{P_["启用"][0]}'].value = day(dat['启用']); j[f'C{P_["基数"][0]}'].value = dat['基数']; j[f'C{P_["沉睡"][0]}'].value = dat['沉睡']
        for i, x in enumerate(dat['账户']):
            [put_(k, i, v) for k, v in zip(('账公司', '账户', '账型', '账期初'), x)]
        for i, n in enumerate(dat['单位']):
            put_('单位', i, n)
        for i, x in enumerate(dat['员工']):
            [put_(k, i, x.get(k)) for k in ('员工', '员公司', '岗位', '员用途', '底薪', '保底', '系数', '员个社', '员公社')]
        for i, x in enumerate(dat['货品']):
            [put_(k, i, x.get(k)) for k in ('货品', '货类', '大类', '货单', '标价', '提成1', '提成2', '提成3')]
        for i, x in enumerate(dat['档']):
            [put_(k, i, v) for k, v in zip(('档公司', '档线', '档比'), x)]
        q = wb[QC]; X = opening_cols()
        for k, vs in dat['科目期初'].items():
            for i, v in enumerate(vs):
                q[f'{CL(2 + i)}{QR[k]}'].value = v or None
        for i, (c, w, v) in enumerate(dat['往来期初']):
            r = T0 + i; q[f'{X["往公司"]}{r}'].value, q[f'{X["往单位"]}{r}'].value, q[f'{X["应付"]}{r}'].value = CO[c], w, v
        for i, (c, g, n, v) in enumerate(dat['存货期初']):
            r = T0 + i; q[f'{X["存公司"]}{r}'].value, q[f'{X["存货品"]}{r}'].value, q[f'{X["存数"]}{r}'].value, q[f'{X["存额"]}{r}'].value = CO[c], g, n, v
    for sh in LEDGERS:
        for i, x in enumerate(dat['表'][sh]):
            for k, v in x.items():
                if v is not None:
                    wb[sh][f'{C[sh][k]}{T0 + i}'].value = day(v)


def _nice():
    return make(nice=True)


def laid_for(dat, spare=60):
    return {k: max(LAID[k], len(v) + spare) for k, v in dat['表'].items()}


def fill(wb):
    write(wb, _nice())


def pick(wb):
    x = _nice(); wb['会员对账单']['B3'].value = x['表'][HY][0]['会员']


LAID_DEMO = laid_for(_nice())
