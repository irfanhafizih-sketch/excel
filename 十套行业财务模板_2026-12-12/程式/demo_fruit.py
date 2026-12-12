"""08 水果 示范版的资料（模拟的半年帐：开账 2026-08-01，8 月～次年 1 月）：8 月收嘎啦、酥梨，9～10 月收红富士、猕猴桃（放冷库），
12 月进砂糖橘；卖给批发市场、商超、电商、门市；发货领用纸箱、网套；冷库电费、分拣人工；收购季贷款。"""
import random
import datetime as dt_
from dfill import *

OPEN = d(2026, 8, 1)
END = d(2027, 1, 31)

ITEMS = [  # code, name, spec, unit, cat, q0 收购点, q0 冷库, q0 常温库, cost, sell, safe
    ('PG-80', '红富士苹果80#', '果径80以上', '斤', '苹果', 0, 0, 0, 3.6, 5.8, 0),
    ('PG-75', '红富士苹果75#', '果径75～80', '斤', '苹果', 0, 0, 0, 3.0, 4.8, 0),
    ('PG-70', '红富士苹果70#', '果径70～75', '斤', '苹果', 0, 0, 0, 2.2, 3.6, 0),
    ('PG-GL', '嘎啦苹果', '75以上', '斤', '苹果', 0, 0, 0, 2.8, 4.5, 0),
    ('LI-01', '酥梨', '一级', '斤', '梨', 0, 0, 0, 1.6, 2.8, 0),
    ('MH-01', '徐香猕猴桃', '90克以上', '斤', '猕猴桃', 0, 0, 0, 3.2, 5.5, 0),
    ('JZ-01', '砂糖橘', '中果', '斤', '柑橘', 0, 0, 0, 2.4, 3.9, 0),
    ('ZX-10', '纸箱（10斤装）', '五层瓦楞', '个', '包装物料', 0, 0, 800, 2.2, 3.0, 300),
    ('ZX-20', '纸箱（20斤装）', '五层瓦楞', '个', '包装物料', 0, 0, 600, 3.0, 4.0, 300),
    ('WT-01', '泡沫网套', '80规格', '个', '包装物料', 0, 0, 5000, 0.05, 0.1, 2000),
    ('BQ-01', '品牌标签', '不干胶', '张', '包装物料', 0, 0, 3000, 0.03, 0.05, 1000),
]

UNITS = [  # name, type, inv, ch, term, ar0, ap0, or0, op0, ni0, nr0, note
    ('零散果农', '供应商', '否', None, None, None, None, None, None, None, None, '收购时当场付钱的零散果农'),
    ('零售客户', '客户', '否', '门市零售', None, None, None, None, None, None, None, '门市的零星客人'),
    ('全体员工', '员工', '否', None, None, None, None, None, None, None, None, '工资下个月 10 号发，月底计提的记在这里'),
    ('洛川果业合作社', '供应商', '否', None, 30, None, 18000, None, None, None, None, '红富士、嘎啦，月底结'),
    ('周至猕猴桃合作社', '供应商', '否', None, 30, None, None, None, None, None, None, '徐香猕猴桃'),
    ('蒲城梨园', '供应商', '否', None, 30, None, None, None, None, None, None, '酥梨'),
    ('广西鑫橘果业', '供应商', '是', None, 15, None, None, None, None, None, None, '砂糖橘，开专票'),
    ('宏达包装厂', '供应商', '是', None, 30, None, 3200, None, None, None, None, '纸箱、网套、标签'),
    ('王建军（批发市场）', '客户', '否', '批发市场', 15, 26000, None, None, None, None, None, '果品批发市场档口'),
    ('李红梅（批发市场）', '客户', '否', '批发市场', 15, None, None, None, None, None, None, '果品批发市场档口'),
    ('惠民连锁超市', '客户', '是', '商超', 30, 15600, None, None, None, 15600, None, '每月对账开票'),
    ('鲜到家生鲜店', '客户', '否', '商超', 15, None, None, None, None, None, None, ''),
    ('电商平台', '客户', '否', '电商', 7, None, None, None, None, None, None, '网店的货款（平台结算到支付宝）'),
    ('城东冷库', '其他', '否', None, None, None, None, 20000, None, None, None, '租的冷库押金'),
    ('张伟', '员工', '否', None, None, None, None, None, None, None, None, '收购、仓库'),
    ('刘洋', '员工', '否', None, None, None, None, None, None, None, None, '销售'),
    ('农商银行', '其他', '否', None, None, None, None, None, None, None, None, '收购季流动资金贷款'),
]

ACCOUNTS = [('对公户', 1, '银行公户', 150000), ('现金', 1, '现金', 12000), ('微信', 1, '微信', 3600), ('支付宝', 1, '支付宝', 2500),
            ('老板个人卡', 1, '个人卡', 0)]


def data():
    rnd = random.Random(20261208)
    it = {x[0]: x for x in ITEMS}
    st = {(x[0], loc): q for x in ITEMS for loc, q in zip(('收购点', '冷库', '常温库'), x[5:8])}
    bal = {a[0]: a[3] for a in ACCOUNTS}
    xs, cg, kt, zj, fy, tz, fp, zc, qc = [], [], [], [], [], [], [], [], []
    owe = {}                                     # supplier -> owed for the month
    due = []

    def cash(day, acc, amt, cat=None, unit=None, memo=None, bmon=None, peer=None, asset=None, no=None):
        amt = round(amt, 2)
        if amt == 0:
            return
        row = dict(date=day, acc=acc, memo=memo, unit=unit, no=no)
        row['inc' if amt > 0 else 'exp'] = abs(amt)
        for k, v in (('cat', cat), ('bmon', bmon), ('peer', peer), ('asset', asset)):
            if v:
                row[k] = v
        zj.append(row)
        bal[acc] += amt
        if peer:
            bal[peer] -= amt

    def buy(day, unit, code, gw, price, loc='收购点', no=None):
        kw = round(gw * rnd.uniform(0.02, 0.04)) if it[code][4] != '包装物料' else 0
        row = dict(date=day, item=code, price=price, no=no)
        if unit:
            row['unit'] = unit
        if it[code][4] == '包装物料':
            row['qty'] = gw
        else:
            row['gw'], row['kw'] = gw, kw
        if loc != '收购点':
            row['loc'] = loc
        cg.append(row)
        q = gw - kw
        st[(code, loc)] += q
        return xr(q * price)

    def sale(day, ch, unit, code, qty, price, loc, no=None):
        qty = min(qty, st[(code, loc)])
        if qty <= 0:
            return 0
        row = dict(date=day, ch=ch, item=code, qty=qty, price=price, no=no)
        if unit:
            row['unit'] = unit
        if loc != {'批发市场': '冷库', '商超': '冷库', '电商': '冷库', '门市零售': '常温库', '物料销售': '常温库'}[ch]:
            row['loc'] = loc
        xs.append(row)
        st[(code, loc)] -= qty
        return xr(qty * price)

    def move(day, code, qty, lf, lt):
        qty = min(qty, st[(code, lf)])
        if qty <= 0:
            return
        kt.append(dict(date=day, type='调拨', item=code, qty=qty, lf=lf, lt=lt, memo='入冷库' if lt == '冷库' else '出库到门市'))
        st[(code, lf)] -= qty
        st[(code, lt)] += qty

    def use(day, code, qty, memo):
        qty = min(qty, st[(code, '常温库')])
        if qty <= 0:
            return
        kt.append(dict(date=day, type='领用', item=code, qty=qty, lf='常温库', memo=memo))
        st[(code, '常温库')] -= qty

    season = {'PG-GL': (d(2026, 8, 1), d(2026, 8, 31)), 'LI-01': (d(2026, 8, 10), d(2026, 9, 20)),
              'PG-80': (d(2026, 9, 20), d(2026, 10, 31)), 'PG-75': (d(2026, 9, 20), d(2026, 10, 31)), 'PG-70': (d(2026, 9, 20), d(2026, 10, 31)),
              'MH-01': (d(2026, 9, 15), d(2026, 10, 15))}
    price0 = {'PG-80': 3.6, 'PG-75': 3.0, 'PG-70': 2.2, 'PG-GL': 2.8, 'LI-01': 1.6, 'MH-01': 3.2}
    coop = {'PG-80': '洛川果业合作社', 'PG-75': '洛川果业合作社', 'PG-70': '洛川果业合作社', 'PG-GL': '洛川果业合作社',
            'LI-01': '蒲城梨园', 'MH-01': '周至猕猴桃合作社'}
    sell0 = {k: it[k][9] for k in it}
    week_use = {'ZX-10': 0, 'ZX-20': 0, 'WT-01': 0, 'BQ-01': 0}
    day = OPEN
    while day <= END:
        y, m, dd = day.year, day.month, day.day
        wd = day.weekday()
        nxt = lambda n: day + dt_.timedelta(days=n)
        # ---- 收购: 零散果农 every third day (cash), 合作社 on Thursdays (paid early next month)
        for code, (a, b) in season.items():
            if a <= day <= b:
                if (day - a).days % 3 == 0:
                    gw = rnd.randrange(1500, 3000, 50)
                    pr = round(price0[code] * rnd.uniform(0.95, 1.05), 2)
                    amt = buy(day, None, code, gw, pr, no=f'SG{m:02d}{dd:02d}')
                    cash(day, '现金' if amt < 3000 else '对公户', -amt, '收购付款', '零散果农', f'收{it[code][1]}（零散果农）')
                if wd == 3:
                    gw = rnd.randrange(5000, 9000, 100)
                    pr = round(price0[code] * rnd.uniform(0.93, 1.0), 2)
                    amt = buy(day, coop[code], code, gw, pr, no=f'HZ{m:02d}{dd:02d}')
                    owe[coop[code]] = owe.get(coop[code], 0) + amt
        # ---- 入冷库 on Mondays (90% of what is at the 收购点)
        if wd == 0:
            for code in ('PG-80', 'PG-75', 'PG-70', 'PG-GL', 'LI-01', 'MH-01', 'JZ-01'):
                q = st[(code, '收购点')]
                if q > 500:
                    move(day, code, round(q * 0.9), '收购点', '冷库')
        # ---- 门市: every other Tuesday bring fruit to 常温库, sell on Saturdays
        if wd == 1 and day.isocalendar()[1] % 2 == 0:
            for code in ('PG-80', 'PG-75', 'MH-01', 'JZ-01'):
                if st[(code, '常温库')] < 400:
                    move(day, code, 600, '冷库', '常温库')
        if wd == 5:
            tot = 0
            for code in ('PG-80', 'PG-75', 'MH-01', 'JZ-01'):
                tot += sale(day, '门市零售', None, code, rnd.randint(60, 160), round(sell0[code] * 1.2, 1), '常温库')
            if tot:
                cash(day, '微信', round(tot * 0.7, 2), '销售收款', '零售客户', '门市零售收款')
                cash(day, '现金', tot - round(tot * 0.7, 2), '销售收款', '零售客户', '门市零售收款')
        # ---- 批发市场 (Mondays), paid 15 days later
        if wd == 0:
            for unit in ('王建军（批发市场）', '李红梅（批发市场）'):
                tot = 0
                for code in rnd.sample(['PG-80', 'PG-75', 'PG-70', 'PG-GL', 'LI-01', 'MH-01', 'JZ-01'], 3):
                    tot += sale(day, '批发市场', unit, code, rnd.randrange(1500, 4000, 50), round(sell0[code] * rnd.uniform(0.92, 1.0), 2),
                                '冷库', no=f'PF{m:02d}{dd:02d}')
                if tot:
                    due.append((nxt(15), unit, tot, '对公户'))
                    week_use['ZX-20'] += round(tot / 4.5 / 20)
        # ---- 商超 (Fridays; 鲜到家 every other week), 惠民 monthly settlement & invoice
        if wd == 4:
            for unit in ('惠民连锁超市', '鲜到家生鲜店'):
                if unit == '鲜到家生鲜店' and day.isocalendar()[1] % 2:
                    continue
                tot = 0
                for code in rnd.sample(['PG-80', 'PG-75', 'MH-01', 'LI-01', 'JZ-01'], 3):
                    tot += sale(day, '商超', unit, code, rnd.randrange(600, 1500, 10), round(sell0[code] * 1.05, 2), '冷库', no=f'SC{m:02d}{dd:02d}')
                if tot:
                    boxes = round(tot / 5 / 10)
                    week_use['ZX-10'] += boxes
                    week_use['WT-01'] += boxes * 30
                    week_use['BQ-01'] += boxes
                    if unit == '惠民连锁超市':
                        owe.setdefault('_huimin', []).append(tot)
                    else:
                        due.append((nxt(15), unit, tot, '对公户'))
        # ---- 电商 (every 6 days), paid to 支付宝 a week later, the platform keeps 5%
        if dd % 6 == 0:
            tot = 0
            for code in rnd.sample(['PG-80', 'MH-01', 'JZ-01'], 2):
                tot += sale(day, '电商', '电商平台', code, rnd.randrange(120, 360, 10), round(sell0[code] * 1.4, 2), '冷库', no=f'DS{m:02d}{dd:02d}')
            if tot:
                week_use['ZX-10'] += round(tot / 8 / 10) + 1
                pay = nxt(7) if nxt(7) <= END else day
                due.append((pay, '电商平台', round(tot * 0.95, 2), '支付宝'))
                owe['_fee'] = owe.get('_fee', 0) + round(tot * 0.05, 2)
        # ---- 包装物料 used this week (Saturday)
        if wd == 5:
            for code, q in week_use.items():
                use(day, code, q, '本周发货用的包装')
                week_use[code] = 0
        # ---- 物料销售 to 果农 on 收购 days (cash)
        if dd in (10, 20) and m in (9, 10) and y == 2026:
            amt = sale(day, '物料销售', None, 'ZX-20', rnd.randrange(100, 200, 10), 4.0, '常温库')
            if amt:
                cash(day, '现金', amt, '销售收款', '零售客户', '卖纸箱给果农')
        # ---- 包装物料 purchase on the 6th when low
        if dd == 6:
            tot = 0
            for code, target in (('ZX-10', 1500), ('ZX-20', 1500), ('WT-01', 30000), ('BQ-01', 5000)):
                q = target - st[(code, '常温库')]
                if q > 0:
                    tot += buy(day, '宏达包装厂', code, q, it[code][8], '常温库', no=f'WL{m:02d}06')
            if tot:
                fp.append(dict(date=nxt(2), dir='收到', unit='宏达包装厂', no=f'3101{m:02d}06', kind='数电专票', amt=round(tot / 1.13, 2),
                               tax=round(tot - round(tot / 1.13, 2), 2)))
                due.append((d(y + (m // 12), m % 12 + 1, 5), '宏达包装厂', -tot, '对公户'))
        # ---- 砂糖橘 from 广西 in December / January
        if (m, dd) in ((12, 3), (12, 17), (1, 8)):
            amt = buy(day, '广西鑫橘果业', 'JZ-01', rnd.randrange(8000, 12000, 100), 2.4, '冷库', no=f'JZ{m:02d}{dd:02d}')
            fp.append(dict(date=nxt(1), dir='收到', unit='广西鑫橘果业', no=f'4501{m:02d}{dd:02d}', kind='数电专票', amt=round(amt / 1.09, 2),
                           tax=round(amt - round(amt / 1.09, 2), 2)))
            due.append((nxt(10), '广西鑫橘果业', -amt, '对公户'))
        # ---- month end: pay the 合作社 next month, bill the supermarket, 损耗
        last = (day + dt_.timedelta(days=1)).month != m
        if last:
            for sup in ('洛川果业合作社', '周至猕猴桃合作社', '蒲城梨园'):
                if owe.get(sup):
                    due.append((nxt(5), sup, -round(owe.pop(sup), 2), '对公户'))
            if owe.get('_fee'):
                fy.append(dict(date=day, unit='电商平台', cat='平台服务费', amt=round(owe.pop('_fee'), 2), no=f'PT{m:02d}',
                               memo=f'{m}月平台扣的服务费（5%）'))
            hm = owe.pop('_huimin', [])
            if hm:
                tot = round(sum(hm), 2)
                fp.append(dict(date=day, dir='开出', unit='惠民连锁超市', no=f'6101{m:02d}30', kind='数电普票', amt=tot))
                due.append((nxt(20), '惠民连锁超市', tot, '对公户'))
            for code in ('PG-80', 'PG-75', 'PG-70', 'MH-01', 'LI-01', 'PG-GL', 'JZ-01'):
                q = st[(code, '冷库')]
                if q > 1000:
                    loss = round(q * rnd.uniform(0.004, 0.012))
                    kt.append(dict(date=day, type='盘亏', item=code, qty=loss, lf='冷库', memo='月底盘点（失水、损耗）'))
                    st[(code, '冷库')] -= loss
            q = st[('MH-01', '冷库')]
            if q > 500 and m in (11, 12):
                kt.append(dict(date=day, type='报损', item='MH-01', qty=round(q * 0.02), lf='冷库', memo='软果、烂果'))
                st[('MH-01', '冷库')] -= round(q * 0.02)
        # ---- money in / out today
        for pay, unit, amt, acc in [x for x in due if x[0] == day]:
            cat = '销售收款' if amt > 0 else ('物料付款' if unit == '宏达包装厂' else '收购付款')
            cash(day, acc, amt, cat, unit, f'{unit}货款' if amt > 0 else f'付{unit}货款')
        due = [x for x in due if x[0] != day]
        # ---- monthly expenses
        if dd == 25:
            elec = {8: 9800, 9: 14500, 10: 13200, 11: 8600, 12: 6200, 1: 5400}[m]
            cash(day, '对公户', -elec, '冷库电费', None, f'{m}月冷库电费')
        if dd == 28:
            cash(day, '现金', -round(rnd.uniform(6000, 9000) if m in (9, 10) else rnd.uniform(2500, 4000), -2), '分拣装卸人工', None, '分拣、装车临时工')
            cash(day, '对公户', -round(rnd.uniform(800, 1600), 2), '运费', None, '发货运费')
            cash(day, '现金', -round(rnd.uniform(600, 1200), 2), '车辆油费', None, '送货车油费')
        pm = d(y, m - 1, 1) if m > 1 else d(y - 1, 12, 1)
        if dd == 10 and pm >= OPEN:
            cash(day, '对公户', -6500, '销售人员工资', None, f'{pm.month}月销售工资', bmon=pm)
            cash(day, '对公户', -5000, '管理人员工资', None, f'{pm.month}月管理工资', bmon=pm)
            cash(day, '对公户', -1600, '社保', None, '社保')
        if dd == 1:
            cash(day, '对公户', -1200, '市场摊位费', None, '批发市场摊位费')
        if dd == 15:
            cash(day, '微信', -round(rnd.uniform(150, 400), 2), '办公费', None, '办公用品')
            cash(day, '对公户', -round(rnd.uniform(500, 900), 2), '水电费', None, '办公室、收购点水电')
        if dd == 20 and m in (8, 9, 10):
            cash(day, '现金', -3000, '收购点场地费', None, f'{m}月收购点、地磅')
        if dd == 21 and m in (10, 1):
            cash(day, '对公户', -round(rnd.uniform(1800, 2600), 2), '税金及附加', None, '季度增值税及附加')
        if dd == 30 and m in (9, 10, 11, 12):
            cash(day, '对公户', -round((500000 if m < 12 else 300000) * 0.045 / 12, 2), '利息支出', '农商银行', '贷款利息')
        # ---- one-offs
        if day == d(2026, 8, 20):
            cash(day, '对公户', 500000, '借入款', '农商银行', '收购季流动资金贷款')
        if day == d(2026, 9, 3):
            cash(day, '对公户', 200000, '老板投入', None, '老板投入收购资金')
        if day == d(2026, 12, 2):
            cash(day, '对公户', -200000, '归还借款', '农商银行', '还一部分贷款')
        if day == d(2026, 9, 18):
            cash(day, '对公户', -45000, '购置资产', None, '买叉车', asset='GD-003')
        if day == d(2026, 11, 12):
            cash(day, '对公户', -1800, '冷库维修', None, '制冷机组保养')
        if day == d(2027, 1, 15):
            cash(day, '对公户', -30000, '老板取款', None, '老板拿走')
        if day == d(2026, 9, 5):
            cash(day, '现金', -1000, '员工借支', '张伟', '张伟借支')
        if day == d(2026, 11, 5):
            cash(day, '现金', 1000, '员工借支', '张伟', '张伟还借支')
        if day == d(2026, 12, 20):
            cash(day, '现金', 380, '其他收入', None, '卖废筐')
        if wd == 0:
            for acc, keep in (('现金', 15000), ('微信', 4000), ('支付宝', 3000)):
                if bal[acc] - keep > 1000:
                    amt = round(bal[acc] - keep, -2)
                    cash(day, acc, -amt, None, None, f'{acc}存到对公户', peer='对公户')
            if bal['现金'] < 8000:
                cash(day, '对公户', -10000, None, None, '对公户取现备用', peer='现金')
        day = nxt(1)
    tz.append(dict(date=d(2026, 10, 15), unit='王建军（批发市场）', type='销售折让抹零', amt=68, memo='货款抹零'))
    tz.append(dict(date=d(2026, 12, 28), unit='洛川果业合作社', type='采购返利减免', amt=500, memo='烂果扣款'))
    fy.append(dict(date=d(2026, 12, 31), unit='城东冷库', cat='冷库电费', amt=2400, memo='12月租用冷库的分摊电费（1月付）'))
    # 1 月的工资 2 月 10 号才发：月底计提
    fy.append(dict(date=END, unit='全体员工', cat='销售人员工资', amt=6500, no=f'JT{END:%y%m}', memo='1月销售工资（计提，2月10日发）'))
    fy.append(dict(date=END, unit='全体员工', cat='管理人员工资', amt=5000, no=f'JT{END:%y%m}', memo='1月管理工资（计提，2月10日发）'))
    zc.append(dict(code='GD-001', name='冷库', cat='房屋建筑', date=d(2024, 8, 15), cost=820000, use='销售'))
    zc.append(dict(code='GD-002', name='分选机', cat='机器设备', date=d(2025, 5, 20), cost=62000, use='销售'))
    zc.append(dict(code='GD-003', name='叉车', cat='运输工具', date=d(2026, 9, 18), cost=45000, use='销售'))
    zc.append(dict(code='GD-004', name='货车', cat='运输工具', date=d(2024, 3, 10), cost=118000, use='销售'))
    qc.append(dict(item='实收资本', amt=1000000))
    qc.append(dict(item='短期借款（我们借的）', unit='农商银行', amt=150000))
    key = lambda r: r['date']
    fp.sort(key=key)
    cg.sort(key=key)
    return dict(xs=xs, cg=cg, kt=kt, zj=zj, fy=fy, tz=tz, fp=fp, zc=zc, qc=qc, bal=bal, st=st)


EXTRA_CATS = [('付欠的费用', '付款', '', '付费用登记里欠的')]


def book():
    from ind_fruit import CFG
    cats = list(CFG['categories'])
    at = [i for i, c in enumerate(cats) if c[1] == '付款'][-1] + 1
    cats[at:at] = EXTRA_CATS
    D = data()
    return dict(
        settings=dict(name='鑫源果业', open=OPEN, term=15, retail='零售客户', loc_buy='收购点', supp='零散果农'),
        companies=list(CFG['companies']),
        accounts=ACCOUNTS,
        categories=cats,
        lists=dict(loc=list(CFG['locations']), ch=[c for c, _ in CFG['channels']], chloc=[l_ for _, l_ in CFG['channels']],
                   icat=list(CFG['item_cats'])),
        units=[{k: v for k, v in zip(('name', 'type', 'inv', 'ch', 'term', 'ar0', 'ap0', 'or0', 'op0', 'ni0', 'nr0', 'note'), u)
                if v is not None and v != ''} for u in UNITS],
        items=[dict(code=x[0], name=x[1], spec=x[2], unit=x[3], cat=x[4], q0_1=x[5] or None, q0_2=x[6] or None, q0_3=x[7] or None,
                    v0=round((x[5] + x[6] + x[7]) * x[8], 2) or None, buy=x[8], sell=x[9], safe=x[10] or None) for x in ITEMS],
        rows={k: D[k] for k in ('xs', 'cg', 'kt', 'zj', 'fy', 'tz', 'fp', 'zc', 'qc')},
    )


def fill(wb):
    from tbook import fill_book
    fill_book(wb, book())


def fill_report(wb):
    wb['往来对账单']['B3'] = '王建军（批发市场）'
