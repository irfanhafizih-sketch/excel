"""09 冷链仓储服务 示范版的资料（模拟的半年帐：开账 2026-08-01，8 月～次年 1 月）：六个客户的冻肉、水产、速冻食品、果蔬存在冷冻库、
冷藏库，每周进出货；月底每个客户记仓储费（吨天×单价）、装卸费（入库＋出库吨数×单价），有的还做冷链运输；下个月收钱。
电费月底出账单、下个月付；库管装卸、司机工资、油费、维修每月付；冷库、制冷机组、叉车、冷藏车按月折旧。"""
import random
import zlib
import datetime as dt_
from dfill import *

OPEN = d(2026, 8, 1)
END = d(2027, 1, 31)

UNITS = [  # name, type, inv, ch, term, ar0, ap0, or0, op0, ni0, nr0, note, sprice, mprice
    ('零星客户', '客户', '否', '仓储费', None, None, None, None, None, None, None, '零星存货的客人', 4.0, 30),
    ('鲜丰肉业', '客户', '是', '仓储费', 30, 42600, None, None, None, None, None, '冻肉（猪肉、牛羊肉）', 3.2, 25),
    ('海港水产', '客户', '是', '仓储费', 30, 26800, None, None, None, None, None, '冷冻水产', 3.5, 28),
    ('金穗速冻食品', '客户', '是', '仓储费', 30, 31500, None, None, None, None, None, '水饺、汤圆等速冻食品', 3.0, 22),
    ('绿源果蔬', '客户', '否', '仓储费', 15, None, None, None, None, None, None, '苹果、柑橘冷藏（秋冬）', 2.4, 20),
    ('城北农贸市场', '客户', '否', '仓储费', 15, None, None, None, None, None, None, '摊主的冻品', 3.6, 30),
    ('鲜到家生鲜超市', '客户', '是', '冷链运输', 30, None, None, None, None, None, None, '仓储＋门店配送', 3.3, 25),
    ('供电公司', '供应商', '否', None, 15, None, 46800, None, None, None, None, '冷库电费', None, None),
    ('冷机维修服务部', '供应商', '是', None, 30, None, None, None, None, None, None, '制冷机组、冷风机维修', None, None),
    ('包装材料行', '供应商', '否', None, 30, None, None, None, None, None, None, '托盘、缠绕膜、纸箱', None, None),
    ('顺通装卸队', '供应商', '否', None, 15, None, None, None, None, None, None, '临时装卸', None, None),
    ('平安财险', '供应商', '是', None, 0, None, None, None, None, None, None, '库存货物保险', None, None),
    ('刘库管', '员工', '否', None, None, None, None, None, None, None, None, '库管主管', None, None),
    ('张师傅', '员工', '否', None, None, None, None, None, None, None, None, '冷藏车司机', None, None),
    ('工商银行（贷款）', '其他', '否', None, None, None, None, None, None, None, None, '冷库建设贷款', None, None),
]

ACCOUNTS = [('对公户', 1, '银行公户', 386000), ('现金', 1, '现金', 6000), ('微信', 1, '微信', 4000), ('支付宝', 1, '支付宝', 2000),
            ('老板个人卡', 1, '个人卡', 0)]

# customer: (goods list, 库房, opening tons, weekly in (lo, hi), keep (lo, hi) tons, months it stores (None = all))
FLOW = {
    '鲜丰肉业': (['冻猪肉', '冻牛肉', '冻羊肉'], '冷冻库', 320, (60, 95), (280, 380), None),
    '海港水产': (['冻带鱼', '冻虾仁', '冻鱿鱼'], '冷冻库', 210, (35, 60), (180, 260), None),
    '金穗速冻食品': (['速冻水饺', '速冻汤圆'], '冷冻库', 260, (50, 85), (220, 330), None),
    '绿源果蔬': (['红富士苹果', '砂糖橘'], '冷藏库', 0, (40, 70), (90, 200), {9, 10, 11, 12, 1}),
    '城北农贸市场': (['冻鸡腿', '冻丸子'], '冷冻库', 45, (8, 16), (35, 60), None),
    '鲜到家生鲜超市': (['冻品', '冷藏奶制品'], '冷藏库', 70, (15, 30), (60, 95), None),
}


def _next(day, dd):
    return d(day.year + (day.month // 12), day.month % 12 + 1, dd)


def data():
    rnd = random.Random(20261219)
    unit = {u[0]: u for u in UNITS}
    bal = {a[0]: a[3] for a in ACCOUNTS}
    zj, fy, tz, fp, zc, qc, sv, st = [], [], [], [], [], [], [], []
    due = []
    stock = {}

    def cash(day, acc, amt, cat=None, u=None, memo=None, bmon=None, peer=None, asset=None, no=None):
        amt = round(amt, 2)
        if amt == 0:
            return
        row = dict(date=day, acc=acc, memo=memo, no=no)
        row['inc' if amt > 0 else 'exp'] = abs(amt)
        for k, v in (('cat', cat), ('unit', u), ('bmon', bmon), ('peer', peer), ('asset', asset)):
            if v:
                row[k] = v
        zj.append(row)
        bal[acc] += amt
        if peer:
            bal[peer] -= amt

    # opening stock (期初在库, one row a goods)
    for cu, (goods, loc, q0, win, keep, months) in FLOW.items():
        if q0:
            parts = [round(q0 * w, 1) for w in (0.5, 0.3)] if len(goods) > 2 else [round(q0 * 0.6, 1)]
            parts.append(round(q0 - sum(parts), 1))
            for g, q in zip(goods, parts):
                row = dict(type='期初在库', unit=cu, goods=g, qty=q)
                if loc != '冷冻库':
                    row['sloc'] = loc
                st.append(row)
                stock[(cu, g)] = q
    plates = ['粤A·3K872', '粤B·6C315', '粤A·9D206', '粤E·2F718', '粤A·5M093', '粤S·7H541']
    day = OPEN
    while day <= END:
        y, mo, dd = day.year, day.month, day.day
        last = (day + dt_.timedelta(days=1)).month != mo
        wd = day.weekday()
        # goods in on Tuesdays, out on Thursdays and Saturdays
        for cu, (goods, loc, q0, (lo, hi), (klo, khi), months) in FLOW.items():
            have = sum(stock.get((cu, g), 0) for g in goods)
            active = months is None or mo in months
            if wd == 1 and active and have < khi:
                g = rnd.choice(goods)
                q = round(rnd.uniform(lo, hi), 1)
                row = dict(date=day, unit=cu, goods=g, type='入库', pieces=int(q * 40), qty=q, plate=rnd.choice(plates), memo='到货入库')
                if loc != '冷冻库':
                    row['sloc'] = loc
                st.append(row)
                stock[(cu, g)] = round(stock.get((cu, g), 0) + q, 1)
            if wd in (3, 5) and have > 0:
                target = klo if active else 0
                cands = [g for g in goods if stock.get((cu, g), 0) > 0.05]
                if cands and have > target:
                    g = rnd.choice(cands)
                    q = round(min(stock[(cu, g)], rnd.uniform(lo, hi) * 0.55 if active else stock[(cu, g)]), 1)
                    if q > 0:
                        row = dict(date=day, unit=cu, goods=g, type='出库', pieces=int(q * 40), qty=q, plate=rnd.choice(plates), memo='提货出库')
                        if loc != '冷冻库':
                            row['sloc'] = loc
                        st.append(row)
                        stock[(cu, g)] = round(stock[(cu, g)] - q, 1)
        for x in [x for x in due if x[0] == day]:
            _, acc, amt, cat, u, memo = x
            cash(day, acc, amt, cat, u, memo)
        due = [x for x in due if x[0] != day]
        if last:
            # 仓储费、装卸费 for every customer (数量、单价 from 货物进出 and the customer's prices), 冷链运输 for two
            for cu in FLOW:
                for ch in ('仓储费', '装卸费'):
                    sv.append(dict(date=day, ch=ch, unit=cu, no=f'{"CC" if ch == "仓储费" else "ZX"}{day:%y%m}-{list(FLOW).index(cu) + 1}',
                                   content=f'{mo}月{ch}'))
            for cu, trips, price in (('鲜到家生鲜超市', (18, 26), 480), ('金穗速冻食品', (6, 12), 650)):
                n = rnd.randint(*trips)
                sv.append(dict(date=day, ch='冷链运输', unit=cu, no=f'YS{day:%y%m}-{1 if cu.startswith("鲜") else 2}', content=f'{mo}月冷链配送',
                               qty=n, price=price))
            # 电费账单 (paid on the 15th next month)
            a = round(rnd.uniform(38000, 52000), 2)
            fy.append(dict(date=day, unit='供电公司', cat='冷库电费', amt=a, no=f'DF{day:%y%m}', memo=f'{mo}月冷库电费'))
            due.append((_next(day, 15), '对公户', -a, '付欠的费用', '供电公司', f'付{mo}月电费'))
            a = round(rnd.uniform(2500, 4200), -1)
            fy.append(dict(date=day, unit='顺通装卸队', cat='外包装卸', amt=a, no=f'ZX{day:%y%m}', memo=f'{mo}月临时装卸'))
            due.append((_next(day, 10), '对公户', -a, '付欠的费用', '顺通装卸队', f'付{mo}月装卸费'))
            cash(day, '对公户', -32000, '库管装卸工资', None, f'{mo}月库管、叉车工、装卸工工资')
            cash(day, '对公户', -11500, '司机工资', None, f'{mo}月司机工资')
            cash(day, '对公户', -16000, '管理人员工资', None, f'{mo}月管理人员工资')
            cash(day, '对公户', -6500, '销售人员工资', None, f'{mo}月业务员工资')
        if dd == 15:
            cash(day, '对公户', -6200, '社保', None, f'{mo}月社保')
            cash(day, '对公户', -round(rnd.uniform(2500, 4500), 2), '税金及附加', None, '上月增值税、附加')
        if dd == 20:
            cash(day, '对公户', -3850, '利息支出', '工商银行（贷款）', f'{mo}月贷款利息')
            cash(day, '对公户', -round(rnd.uniform(5500, 8500), 2), '冷藏车油费路费', None, f'{mo}月冷藏车油费、过路费')
        if dd == 8 and mo % 2 == 0:
            a = round(rnd.uniform(2200, 5200), -1)
            cash(day, '对公户', -a, '制冷设备维修', '冷机维修服务部', '制冷机组保养')
            fp.append(dict(date=day, dir='收到', unit='冷机维修服务部', no=f'{zlib.crc32(str(day).encode()) % 90000000 + 10000000}', kind='数电专票',
                           amt=round(a / 1.13, 2), tax=round(a - round(a / 1.13, 2), 2)))
        if dd == 22:
            cash(day, '现金', -round(rnd.uniform(800, 1800), 2), '包装耗材', None, '缠绕膜、标签')
            cash(day, '现金', -round(rnd.uniform(300, 900), 2), '办公费', None, '办公用品')
            cash(day, '微信', -round(rnd.uniform(600, 1600), -1), '业务招待费', None, '客户吃饭')
            cash(day, '现金', -round(rnd.uniform(400, 700), 2), '水费', None, f'{mo}月水费')
        if day == d(2026, 8, 3):
            cash(day, '对公户', -14400, '货物保险', '平安财险', '库存货物保险（一年）', bmon=None)
        if day == d(2026, 10, 12):
            cash(day, '对公户', -68000, '购置资产', None, '电动叉车', asset='ZC-004')
        if day == d(2026, 12, 20):
            cash(day, '对公户', -100000, '归还借款', '工商银行（贷款）', '还一部分贷款')
        if day == d(2027, 1, 25):
            cash(day, '对公户', -60000, '老板取款', None, '老板取款')
        if wd == 0:
            for acc, keep in (('微信', 2500), ('现金', 4000)):
                if bal[acc] < keep:
                    cash(day, '对公户', -keep, '内部转账', None, f'对公户转到{acc}', peer=acc)
        day += dt_.timedelta(days=1)
    # the month's fees are worked out from the rows above (吨天、装卸量, the way 货物进出 does): collect them next month; invoices
    import calendar
    eom = lambda x: d(x.year, x.month, calendar.monthrange(x.year, x.month)[1])
    moves = [(cu_, OPEN if x['type'] == '期初在库' else x['date'], (-1 if x['type'] == '出库' else 1) * x['qty'], x['type'])
             for x in st for cu_ in [x['unit']]]
    bills = {}
    idle = []                                 # a customer with no goods that month gets no 仓储费 / 装卸费 row
    for r in sv:
        cu = r['unit']
        u = unit[cu]
        ms, me = d(r['date'].year, r['date'].month, 1), eom(r['date'])
        if r['ch'] == '仓储费':
            beg = sum(q for c_, du, q, t in moves if c_ == cu and du < ms)
            q = beg * (me - ms).days + beg + sum(q * ((me - du).days + 1) for c_, du, q, t in moves if c_ == cu and ms <= du <= me)
            amt = xr(q * u[12])
        elif r['ch'] == '装卸费':
            q = sum(abs(q) for c_, du, q, t in moves if c_ == cu and ms <= du <= me and t != '期初在库')
            amt = xr(q * u[13])
        else:
            amt = xr(r['qty'] * r['price'])
        if amt <= 0:
            idle.append(r)
            continue
        key = (cu, r['date'])
        bills[key] = bills.get(key, 0) + amt
    sv[:] = [r for r in sv if not any(r is x for x in idle)]
    for (cu, day), amt in sorted(bills.items(), key=lambda kv: (kv[0][1], kv[0][0])):
        u = unit[cu]
        pay = day + dt_.timedelta(days=(u[4] or 0) + rnd.randint(1, 8))
        if u[2] == '是':
            fp.append(dict(date=day, dir='开出', unit=cu, no=f'{zlib.crc32((cu + str(day)).encode()) % 90000000 + 10000000}', kind='数电专票',
                           amt=round(amt / 1.06, 2), tax=round(amt - round(amt / 1.06, 2), 2), ref=f'{day:%y%m}'))
        if pay <= END:
            zj.append(dict(date=pay, acc='对公户', inc=round(amt, 2), cat='仓储费收款', unit=cu, memo=f'{day.month}月仓储、装卸、运输费'))
    for cu, ar0 in ((u[0], u[5]) for u in UNITS if u[5]):
        zj.append(dict(date=d(2026, 8, 12), acc='对公户', inc=ar0, cat='仓储费收款', unit=cu, memo='7月仓储费'))
    zj.append(dict(date=d(2026, 8, 15), acc='对公户', exp=46800, cat='付欠的费用', unit='供电公司', memo='付7月电费'))
    zc += [dict(code='ZC-001', name='冷库库体及保温工程', cat='房屋建筑', date=d(2024, 5, 1), cost=2400000, use='营业', note='5000 吨冷库'),
           dict(code='ZC-002', name='制冷机组', cat='机器设备', date=d(2024, 5, 1), cost=620000, use='营业', note=''),
           dict(code='ZC-003', name='冷藏车（两台）', cat='运输工具', date=d(2025, 3, 1), cost=520000, use='营业', note=''),
           dict(code='ZC-004', name='电动叉车', cat='机器设备', date=d(2026, 10, 12), cost=68000, use='营业', note='')]
    qc += [dict(item='短期借款（我们借的）', unit='工商银行（贷款）', amt=800000, note='冷库建设贷款')]
    for L in (fy, fp, zj, sv):
        L.sort(key=lambda r: r['date'])
    return dict(zj=zj, fy=fy, tz=tz, fp=fp, zc=zc, qc=qc, sv=sv, st=st, bal=bal, stock=stock)


def book():
    from ind_coldchain import CFG
    D = data()
    keys = ('name', 'type', 'inv', 'ch', 'term', 'ar0', 'ap0', 'or0', 'op0', 'ni0', 'nr0', 'note', 'sprice', 'mprice')
    units = [{k: v for k, v in zip(keys, u) if v is not None and v != ''} for u in UNITS]
    return dict(
        settings=dict(name='恒冷冷链物流', open=OPEN, term=30),
        companies=list(CFG['companies']),
        accounts=ACCOUNTS,
        categories=list(CFG['categories']),
        lists=dict(ch=[c for c, _ in CFG['channels']], sloc=['冷冻库', '冷藏库', '恒温库']),
        units=units,
        rows={k: D[k] for k in ('zj', 'fy', 'tz', 'fp', 'zc', 'qc', 'sv', 'st')},
    )


def audit():
    D = data()
    b = book()
    bal = {a[0]: a[3] for a in ACCOUNTS}
    low = {}
    for r in sorted(b['rows']['zj'], key=lambda r: r['date']):
        v = (r.get('inc') or 0) - (r.get('exp') or 0)
        bal[r['acc']] += v
        if r.get('peer'):
            bal[r['peer']] -= v
        for a in (r['acc'], r.get('peer')):
            if a:
                low[a] = min(low.get(a, 0), bal[a])
    return dict(rows={k: len(v) for k, v in b['rows'].items()}, end={k: round(v) for k, v in bal.items()},
                low={k: round(v) for k, v in low.items() if v < 0}, neg={k: v for k, v in D['stock'].items() if v < -0.05},
                stock=round(sum(D['stock'].values()), 1))


def fill(wb):
    from tbook import fill_book
    fill_book(wb, book())


def fill_report(wb):
    wb['往来对账单']['B3'] = '鲜丰肉业'


if __name__ == '__main__':
    print(audit())
