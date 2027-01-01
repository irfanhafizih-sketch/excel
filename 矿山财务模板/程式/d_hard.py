"""hard：故意有错的随机资料；big：接近上限。hard:0～3 四种分摊方法、不同启用日"""
import random
from dk import *
from lay import *
from demo import few


def hard_(base, seed=0, kind='hard'):
    R = random.Random(77 + seed); s0 = [D(2027, 1, 1), D(2027, 4, 1), D(2027, 3, 16), D(2027, 11, 1)][seed % 4]; big = kind == 'big'; last = D(2030, 12, 20) if big else [D(2028, 8, 19), D(2029, 2, 11), D(2028, 12, 31), D(2029, 6, 5)][seed % 4]; d = base(blank(s0, '示例矿业（假资料）')); B_, T = d['基础'], d['表']; days = (last - s0).days
    day = lambda: s0 + dt.timedelta(R.randint(0, days)); bad = 0 if big else .05; oops = lambda: R.random() < bad; one = lambda L: '没登记的名称' if oops() else R.choice(L); clean = lambda x: {k: v for k, v in x.items() if v is not None}; f = lambda a, b, n=2: round(R.uniform(a, b), n); P_R = {'美元': 12200, '人民币': 1800, '欧元': 12900}
    hl = [('美元', s0 - dt.timedelta(9), 12186.46), ('人民币', s0 - dt.timedelta(9), 1798.28)] + [(c, day(), round(P_R[c] * R.uniform(.93, 1.09), 2)) for _ in range(60 if not big else 150) for c in ('美元', '人民币')] + [('欧元', s0 + dt.timedelta(70), 12950.5), ('欧元', s0 + dt.timedelta(200), 13110)]
    if not big: hl += [('美元', s0 + dt.timedelta(40), 0), ('没登记的币', day(), 5), ('人民币', None, 1700), hl[5][:2] + (9999,)]
    B_['汇率'] = hl; d['参数'] = {'分摊': FENS[seed % 4], '看久': [60, 30, 45, 90][seed % 4]}; B_['账户'] = B_['账户'] + [('欧元户', '银行', '欧元', 1200.5), ('卢布户', '其他', '卢布', 900), ('美元现金', '现金', '美元', 0)]
    B_['单位'] = B_['单位'] + [('欧洲设备厂（假）', '供应商', '欧元'), ('卢布客户（假）', '客户', '卢布', 20), ('币种写错的（假）', '客户', '没登记的币'), ('煤贩（假）', '客户', None, 15)]; obs = B_['对象'] + [('东岭铜矿', '其他', '露天', None, 100, None, 50, 2, '基建'), ('没分种类的矿', None, None, 500, None, 70, None, None, None)]; B_['对象'] = [(*x[:3], R.choice([x[3], 9000]) if seed % 2 else x[3], *x[4:]) for x in obs]
    B_['产品'] = B_['产品'] + [('铜精矿', '其他', None, 22, None, .05, 1500), ('块煤', '煤矿', None, 6500, 1.8, None, 900), ('尾砂', None, None, None, 0, None)]; B_['币种'] = [('美元', 1200), ('人民币', 5000), ('欧元',), ('卢布', 300)]; O_, PD, UN = [x[0] for x in obs], [x[0] for x in B_['产品']], [x[0] for x in B_['单位']]; sel = [p for p in PD if p not in ('原煤', '钨原矿')]
    B_['矿期'] = [('北山煤矿', '原煤', 300, 60000000), ('北山煤矿', '精煤', 100, 52000000), ('红石钨矿', '钨精矿 65%', 3, 300000000), ('红石钨矿', '钨精矿 65%', 1, 90000000), ('没登记的名称', '精煤', 5, 100), ('小岭钨矿', '钨原矿', 40, 0), ('东岭铜矿', '铜精矿', 0, 5000)]
    d['科目期初'] = {'应付职工薪酬': 22000000, '实收资本': 900000000, '专项储备': 7000000, '预计负债（复垦）': 3300000, '在建工程': 120000000, '应交税费': 4100000, '其他应收款': 2600000, '其他应付款': 900000, '采矿成本': 0}; d['科目期初'].pop('采矿成本')
    d['往来期初'] = [(u, {k: f(-900, 9000) for k in R.sample(['应收', '应付', '短期借款', '长期借款', '没开票', '没收票'], 3)}) for u in R.sample(UN, 9) + ['没登记的名称']]
    n = {FY: 260, ZJ: 420, JH: 260, GZ: 150, GD: 34, FL: 60, XP: 60, JP: 60, SC: 330, XS: 300} if not big else {k: CAP[k] - 12 for k in LEDGERS}; hard(R, d, last, n, bad=bad)
    for x in T[FY]:
        if R.random() < .5: x['环节'] = R.choice(list(HJ)) if not oops() else '写错的环节'
        if R.random() < .3: x['数量'] = f(10, 5000, 0)
        if R.random() < .06: x['汇率'] = 12222.5
        if '对象' not in x and R.random() < .6: x['对象'] = R.choice(O_)
    for x in T[JH]:
        if x['类型'] == '领用' and R.random() < .8: x['对象'] = R.choice(O_)
        if R.random() < .15: x['环节'] = R.choice(list(HJ))
        if x['类型'] in ('采购入库', '采购退货') and R.random() < .08: x['汇率'] = f(1700, 13000)
    cz = 0
    for x in T[GD]:
        cz += 1
        if cz % 2 and cz < 74 if big else R.random() < .45: x.update(方法='按产量', 储量=R.choice([None, 500, 4000, 20000]), 对象=R.choice(O_) if R.random() < .93 else None); x = clean(x)
        if R.random() < .15: x['来源'] = '在建工程转入'
        x['用途'] = R.choice(list(YT_GD)) if R.random() < .9 else None
    T[GD] = [clean(x) for x in T[GD]]; stop = {(o, y * 12 + m) for o in O_ for y in range(2026, 2032) for m in range(12) if R.random() < .15}
    def daily():
        o = R.choice(O_); x = dict(日期=day() if not oops() else R.choice([None, s0 - dt.timedelta(5)]), 对象=o if not oops() else R.choice([None, '没登记的名称'])); z = x['日期']; md = R.random(); off = z and (o, z.year * 12 + z.month - 1) in stop; coal = '煤' in o
        if md < .8 and not off: x.update(原矿=f(50, 900, 1), 品位=f(4000, 6000, 0) if coal else f(.2, .6, 3) if R.random() < .95 else None, 掘进=f(1, 30, 1) if R.random() < .5 else None, 剥离=f(10, 3000, 0) if R.random() < .4 else None)
        if md > .35 and (not off or R.random() < .2):
            x.update(入选=f(30, 800, 1)); x.setdefault('品位', f(.2, .5, 3)); L = R.sample(['精煤', '中煤', '块煤'] if coal else ['钨精矿 65%', '钨次精矿 50%', '铜精矿', '尾砂'], R.randint(1, 3)); L = L if not oops() else ['原煤', *L][:3]
            for j, p in enumerate(L, 1): x.update({f'品{j}': one([p]), f'吨{j}': f(5, 300, 2) if coal else f(.1, 9, 3), f'度{j}': f(3000, 6500, 0) if coal else f(20, 66, 1)})
        if R.random() < .4: x.update(单位=one(['甲承包队（假）', '乙掘进队（假）', '欧洲设备厂（假）', '卢布客户（假）']), 计价=R.choice(CBJ) if not oops() else None, 单价=f(1, 900, 3), 汇率=f(1700, 1900) if R.random() < .1 else None)
        if R.random() < .07: x.update(盘品=one([o and ('精煤' if '煤' in o else '钨精矿 65%')] if big else PD), 盘吨=f(-20, 20, 2))
        return clean(x)
    T[SC] += sorted([daily() for _ in range(n[SC])], key=lambda x: (x.get('日期') or s0) + dt.timedelta(R.randint(-4, 4)))
    def sale():
        o = R.choice(O_); coal = '煤' in o; p = R.choice(PD) if R.random() < .1 and not big else R.choice(['原煤', '精煤', '中煤', '块煤'] if coal else ['钨原矿', '钨精矿 65%', '钨次精矿 50%', '铜精矿']); z = day() if not oops() else R.choice([None, s0 - dt.timedelta(3)]); q = f(20, 700, 2) if coal or p == '钨原矿' else f(.2, 8, 3); j = R.choice(JJ) if not oops() else R.choice([None, '别的计价'])
        x = dict(日期=z, 单位=one(['南方钨业（假）', '东方五金矿产（假）', '城东电厂（假）', '建材厂（假）', '煤贩（假）', '卢布客户（假）', '币种写错的（假）'][:7 if R.random() < .15 else 5]), 对象=o if not oops() else '没登记的名称', 产品=p if not oops() else None, 发吨=q if not oops() else None, 到吨=round(q * R.uniform(.97, 1.01), 2) if R.random() < .5 else None, 水分=f(0, .12, 3) if R.random() < .7 else None, 品位=(f(4000, 6500, 0) if coal else f(20, 66, 1)) if R.random() < .95 else None, 计价=j, 单价=f(.01, .2, 3) if j == JJ[3] and coal else f(5, 900, 2), 加减=(f(-.003, .02, 4) if coal else f(-3, 20)) if R.random() < .5 else None, 扣款=f(1, 90) if R.random() < .2 else None, 汇率=f(1700, 13000) if R.random() < .08 else None, 合同=f'H{R.randint(1, 60):03d}' if R.random() < .4 else None)
        if R.random() < .55: x.update(结额=f(100, 90000), 结日=(z or s0) + dt.timedelta(R.randint(-5, 150)) if R.random() < .85 else None)
        if R.random() < .3: x.update(车队=one(['长途车队（假）', '设备进口商（假）', '药剂厂（假）']), 运费=f(5, 900))
        return clean(x)
    T[XS] += sorted([sale() for _ in range(n[XS])], key=lambda x: (x.get('日期') or s0) + dt.timedelta(R.randint(-4, 4)))
    ms = [y * 100 + m for y in range(s0.year, last.year + 1) for m in range(1, 13)]; B_['计划'] = [clean(dict(计月=R.choice(ms) if not oops() else R.choice([202713, 2027]), 计矿=one(O_), 计产=f(100, 900, 0) if R.random() < .8 else None, 计销=f(10, 900, 1) if R.random() < .7 else None, 计收=f(1e5, 9e7) if R.random() < .7 else None, 计本=f(100, 90000) if R.random() < .6 else None, 计利=f(1e4, 9e6) if R.random() < .6 else None)) for _ in range(120 if not big else 280)]
    return cut(d)


def big_(base, seed=0):
    return hard_(base, seed, 'big')
