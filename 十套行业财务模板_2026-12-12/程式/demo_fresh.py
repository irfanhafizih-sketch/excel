"""生鲜配送 示范版的资料（模拟的半年帐：开账 2026-08-01，8 月～次年 1 月）：每周一进货（批发市场的菜微信当场付，肉、禽蛋、粮油向供应商
月结），蔬菜两个礼拜调一次报价、肉一个月调一次；送学校食堂（8 月暑假、1 月 16 日起寒假不送）、医院、机关、企业食堂、酒楼、社区超市，
每个客户每周对一次账（一周一个商品记一行），月底开票，按账期收钱；菜每周挑掉的记报损，周转用的保鲜袋、冰袋每周领用；配送车辆油费、
司机工资、维修保险、过路停车；10 月买第二辆冷藏车。"""
import math
import random
import datetime as dt_
from dfill import *

OPEN = d(2026, 8, 1)
END = d(2027, 1, 31)
LOCS = ['分拣中心', '冷库', '干货仓']

ITEMS = [  # code, name, spec, unit, cat, q0 (分拣中心, 冷库, 干货仓), cost, 参考售价, safe, supplier, weekly loss rate, location, σ (price moves)
    ('SC-01', '大白菜', '', '公斤', '叶菜类', (0, 0, 0), 1.6, 2.2, 0, '市场散户', 0.04, '分拣中心', 0.05),
    ('SC-02', '菠菜', '', '公斤', '叶菜类', (0, 0, 0), 4.2, 5.6, 0, '市场散户', 0.06, '分拣中心', 0.06),
    ('SC-03', '土豆', '', '公斤', '根茎类', (0, 0, 0), 2.2, 3.0, 0, '城郊蔬菜基地', 0.02, '分拣中心', 0.03),
    ('SC-04', '胡萝卜', '', '公斤', '根茎类', (0, 0, 0), 2.0, 2.7, 0, '城郊蔬菜基地', 0.02, '分拣中心', 0.03),
    ('SC-05', '西红柿', '', '公斤', '瓜果茄豆', (0, 0, 0), 4.0, 5.3, 0, '城郊蔬菜基地', 0.05, '分拣中心', 0.06),
    ('SC-06', '黄瓜', '', '公斤', '瓜果茄豆', (0, 0, 0), 3.2, 4.3, 0, '市场散户', 0.04, '分拣中心', 0.05),
    ('SC-07', '香菇', '鲜香菇', '公斤', '菌菇类', (0, 0, 0), 9.0, 12.0, 0, '市场散户', 0.05, '分拣中心', 0.04),
    ('SC-08', '豆腐', '', '公斤', '豆制品', (0, 0, 0), 3.5, 4.7, 0, '市场散户', 0.03, '分拣中心', 0.01),
    ('RL-01', '猪前腿肉', '冷鲜', '公斤', '猪肉', (0, 0, 0), 24.0, 31.0, 0, '顺发肉联厂', 0.0, '冷库', 0.025),
    ('RL-02', '猪五花肉', '冷鲜', '公斤', '猪肉', (0, 0, 0), 27.0, 35.0, 0, '顺发肉联厂', 0.0, '冷库', 0.025),
    ('RL-03', '牛腩', '冷鲜', '公斤', '牛羊肉', (0, 0, 0), 52.0, 67.0, 0, '顺发肉联厂', 0.0, '冷库', 0.01),
    ('QR-01', '鸡腿', '冷鲜', '公斤', '禽肉', (0, 0, 0), 13.0, 17.0, 0, '金穗禽蛋合作社', 0.0, '冷库', 0.02),
    ('DL-01', '鸡蛋', '散装', '公斤', '蛋类', (0, 0, 0), 9.2, 12.0, 0, '金穗禽蛋合作社', 0.01, '分拣中心', 0.02),
    ('SC-09', '草鱼', '鲜活', '公斤', '水产', (0, 0, 0), 12.0, 15.6, 0, '市场散户', 0.02, '冷库', 0.03),
    ('LY-01', '大米', '25公斤/袋', '公斤', '米面粮油', (0, 0, 1200), 4.6, 5.8, 500, '丰收粮油批发部', 0.0, '干货仓', 0.0),
    ('LY-02', '面粉', '25公斤/袋', '公斤', '米面粮油', (0, 0, 400), 3.6, 4.6, 200, '丰收粮油批发部', 0.0, '干货仓', 0.0),
    ('LY-03', '菜籽油', '20升/桶，按公斤', '公斤', '米面粮油', (0, 0, 300), 13.0, 16.4, 120, '丰收粮油批发部', 0.0, '干货仓', 0.0),
    ('TL-01', '酱油', '20公斤/桶', '公斤', '干货调料', (0, 0, 120), 8.0, 10.6, 40, '丰收粮油批发部', 0.0, '干货仓', 0.0),
    ('BZ-01', '保鲜袋', '大号', '个', '包装物料', (0, 0, 20000), 0.08, 0, 5000, '鑫达包装材料店', 0.0, '干货仓', 0.0),
    ('BZ-02', '冰袋', '可重复用', '个', '包装物料', (0, 0, 800), 0.5, 0, 300, '鑫达包装材料店', 0.0, '干货仓', 0.0),
]
IT = {x[0]: x for x in ITEMS}

UNITS = [  # name, type, inv, ch, term, ar0, ap0, or0, op0, ni0, nr0, disc, note
    ('市场散户', '供应商', '否', None, None, None, None, None, None, None, None, None, '批发市场里当场付钱的摊位'),
    ('零售客户', '客户', '否', '零售批发', None, None, None, None, None, None, None, None, '分拣中心门口卖的零星客人'),
    ('城郊蔬菜基地', '供应商', '否', None, 15, None, 4200, None, None, None, None, None, '土豆、胡萝卜、西红柿，半个月结一次'),
    ('顺发肉联厂', '供应商', '是', None, 30, None, 32000, None, None, None, None, None, '猪肉、牛肉，月底对账开专票'),
    ('金穗禽蛋合作社', '供应商', '否', None, 30, None, 6800, None, None, None, None, None, '鸡腿、鸡蛋'),
    ('丰收粮油批发部', '供应商', '是', None, 30, None, 9600, None, None, None, None, None, '大米、面粉、食用油、调料'),
    ('鑫达包装材料店', '供应商', '否', None, 30, None, None, None, None, None, None, None, '保鲜袋、冰袋'),
    ('供电局', '供应商', '否', None, None, None, None, None, None, None, None, None, '冷库、分拣中心的电费，每月账单'),
    ('实验小学食堂', '客户', '是', '学校食堂', 45, None, None, None, None, None, None, 0.06, '午餐 1200 人，寒暑假不送，月底对账开票'),
    ('第一中学食堂', '客户', '是', '学校食堂', 45, None, None, None, None, None, None, 0.06, '寄宿制三餐，交了 2 万履约保证金'),
    ('区人民医院食堂', '客户', '是', '医院养老院', 60, 68000, None, None, None, None, None, 0.04, '职工和病人餐，付款慢'),
    ('税务局机关食堂', '客户', '是', '机关企事业食堂', 30, 18500, None, None, None, None, None, 0.03, '机关食堂'),
    ('园区企业食堂', '客户', '是', '机关企事业食堂', 30, 39000, None, None, None, None, None, 0.02, '工业园区的企业食堂'),
    ('好运来酒楼', '客户', '否', '餐饮酒店', 7, None, None, None, None, None, None, None, '每周一微信结上周的货，牛腩按 60 元'),
    ('邻里生鲜超市', '客户', '是', '商超社区店', 30, 25000, None, None, None, None, None, 0.05, '社区生鲜店'),
    ('王强', '员工', '否', None, None, None, None, None, None, None, None, None, '配送司机'),
    ('农商银行', '其他', '否', None, None, None, None, None, None, None, None, None, '流动资金贷款'),
    ('刘芳', '员工', '否', None, None, None, None, None, None, None, None, None, '出纳'),
]

ACCOUNTS = [('对公户', 1, '银行公户', 300000), ('现金', 1, '现金', 6000), ('微信', 1, '微信', 3000), ('支付宝', 1, '支付宝', 1000),
            ('老板个人卡', 1, '个人卡', 0)]

# weekly basket (kg) of each customer: scale, items, active
SCHOOL = {'SC-01': 190, 'SC-03': 160, 'SC-05': 95, 'SC-08': 80, 'RL-01': 145, 'QR-01': 95, 'DL-01': 130, 'LY-01': 480}
CANTEEN = {'SC-01': 150, 'SC-02': 60, 'SC-03': 120, 'SC-05': 90, 'RL-01': 110, 'RL-02': 60, 'QR-01': 80, 'DL-01': 90, 'LY-01': 300}
K = 1.5                                          # all baskets
CUSTOMERS = [
    ('实验小学食堂', 1.0, SCHOOL, 'school', 4, 45),
    ('第一中学食堂', 2.0, SCHOOL, 'school', 4, 45),
    ('区人民医院食堂', 1.2, CANTEEN, 'all', 5, 60),
    ('税务局机关食堂', 0.5, CANTEEN, 'office', 4, 30),
    ('园区企业食堂', 1.0, CANTEEN, 'office', 5, 30),
    ('好运来酒楼', 1.0, {'SC-02': 50, 'SC-06': 50, 'SC-07': 35, 'RL-02': 65, 'RL-03': 45, 'SC-09': 70, 'TL-01': 15}, 'all', 5, 7),
    ('邻里生鲜超市', 1.0, {'SC-01': 160, 'SC-04': 90, 'SC-05': 110, 'SC-06': 90, 'SC-07': 30, 'SC-08': 60, 'DL-01': 120, 'LY-02': 60,
                       'LY-03': 40}, 'all', 5, 30),
]
DISC = {u[0]: (u[11] or 0) for u in UNITS}


def active(kind, day):
    """a customer's deliveries that week (day = the Monday): schools off in August and from 2027-01-16; the National Day week"""
    if d(2026, 10, 1) <= day + dt_.timedelta(days=4) and day <= d(2026, 10, 7):
        return 0.4 if kind in ('school', 'office') else 1.0
    if kind == 'school':
        if day < d(2026, 9, 1) - dt_.timedelta(days=3):
            return 0
        if day >= d(2027, 1, 16):
            return 0
        if day >= d(2027, 1, 11):
            return 0.8
    return 1


def data():
    rnd = random.Random(20261215)
    st = {(x[0], loc): q for x in ITEMS for loc, q in zip(LOCS, x[5])}
    bal = {a[0]: a[3] for a in ACCOUNTS}
    xs, cg, kt, zj, fy, tz, fp, bj = [], [], [], [], [], [], [], []
    cost = {x[0]: x[6] for x in ITEMS}
    quote = {}
    owe = {}                                     # supplier -> this month's purchases
    sold = {}                                    # customer -> this month's sales
    due = []

    def cash(day, acc, amt, cat=None, unit=None, memo=None, bmon=None, peer=None, asset=None, no=None):
        amt = round(amt, 2)
        if amt == 0:
            return
        row = dict(date=day, acc=acc, memo=memo, no=no)
        if unit:
            row['unit'] = unit
        row['inc' if amt > 0 else 'exp'] = abs(amt)
        for k, v in (('cat', cat), ('bmon', bmon), ('peer', peer), ('asset', asset)):
            if v:
                row[k] = v
        zj.append(row)
        bal[acc] += amt
        if peer:
            bal[peer] -= amt

    def set_quote(day, code, force=False):
        q = round(cost[code] * 1.36, 1)
        if force or abs(q - quote[code]) / quote[code] > 0.03:
            bj.append(dict(date=day, item=code, price=q))
            quote[code] = q

    def buy(day, code, q, no):
        x = IT[code]
        sup = x[9]
        pr = round(cost[code] * rnd.uniform(0.98, 1.02), 2)
        row = dict(date=day, item=code, price=pr, no=no)
        if sup != '市场散户':
            row['unit'] = sup
        if x[11] != '分拣中心':
            row['loc'] = x[11]
        if x[4] in ('米面粮油', '干货调料', '包装物料'):
            row['qty'] = q
            nq = q
        else:                                    # weighed: the baskets and ice are taken off
            kw = round(q * rnd.uniform(0.03, 0.05), 1) if x[4] != '蛋类' else round(q * 0.06, 1)
            row['gw'], row['kw'] = round(q + kw, 1), kw
            nq = round(row['gw'] - kw, 1)
        cg.append(row)
        st[(code, x[11])] += nq
        return xr(nq * pr), sup

    def sale(day, unit, code, q, price=None, no=None):
        x = IT[code]
        loc = x[11]
        if q > 0:
            q = min(q, round(st[(code, loc)], 1))
        if q == 0:
            return 0
        row = dict(date=day, item=code, qty=q, no=no)
        if unit != '零售客户':
            row['unit'] = unit
        if loc != '分拣中心':
            row['loc'] = loc
        if price is None:
            price = round(quote[code] * (1 - DISC.get(unit, 0)), 2)
        else:
            row['price'] = price
        xs.append(row)
        st[(code, loc)] -= q
        return xr(q * price)

    for x in ITEMS:
        if x[7]:
            quote[x[0]] = round(x[6] * 1.36, 1)
            bj.append(dict(date=OPEN, item=x[0], price=quote[x[0]]))
    day = OPEN
    wk = 0
    week_orders = []
    while day <= END:
        y, m, dd = day.year, day.month, day.day
        wd = day.weekday()
        nxt = lambda n: day + dt_.timedelta(days=n)
        last = nxt(1).month != m
        if wd == 0:
            wk += 1
            # ---- the market moves; quotes follow every other week (meat and grains once a month)
            for x in ITEMS:
                c, s0 = x[0], x[12]
                if s0:
                    cost[c] = round(max(x[6] * 0.7, min(x[6] * 1.4, cost[c] * math.exp(rnd.gauss(0, s0)))), 2)
            for x in ITEMS:
                if not x[7]:
                    continue
                if x[4] in ('叶菜类', '根茎类', '瓜果茄豆', '菌菇类', '水产') and wk % 2 == 1 and wk > 1:
                    set_quote(day, x[0])
                elif x[4] in ('猪肉', '牛羊肉', '禽肉', '蛋类', '豆制品') and dd <= 7 and day > OPEN:
                    set_quote(day, x[0])
            # ---- this week's orders
            orders = []
            for unit, scale, basket, kind, ddays, term in CUSTOMERS:
                a = active(kind, day)
                if a <= 0:
                    continue
                for code, q in basket.items():
                    if q:
                        orders.append((unit, code, round(q * K * scale * a * rnd.uniform(0.85, 1.15), 1), ddays))
            need = {}
            for unit, code, q, _ in orders:
                need[code] = need.get(code, 0) + q
            # ---- buy for the week (market by 微信 today; the others on account)
            mkt = 0
            for x in ITEMS:
                code = x[0]
                if x[4] == '包装物料':
                    continue
                want = need.get(code, 0) * (1 + x[10]) + (30 if x[4] in ('叶菜类', '瓜果茄豆') and need.get(code) else 0) + 60 * (x[4] == '米面粮油')
                have = st[(code, x[11])]
                q = math.ceil(max(0, want - have) / 5) * 5
                if x[4] in ('米面粮油', '干货调料'):
                    if have >= need.get(code, 0) * 1.2 + x[8]:
                        continue
                    pack = 25 if code in ('LY-01', 'LY-02') else 20
                    q = math.ceil((need.get(code, 0) * 2 + x[8] - have) / pack) * pack
                if q <= 0:
                    continue
                amt, sup = buy(day, code, q, f'CG{day:%m%d}')
                if sup == '市场散户':
                    mkt += amt
                else:
                    owe[sup] = owe.get(sup, 0) + amt
            if mkt:
                if bal['微信'] < mkt + 500:
                    cash(day, '对公户', -math.ceil((mkt + 3000 - bal['微信']) / 1000) * 1000, None, None, '转到微信付市场货款', peer='微信')
                cash(day, '微信', -mkt, '采购付款', '市场散户', '本周批发市场进货')
            if st[('BZ-01', '干货仓')] < 8000:
                amt, sup = buy(day, 'BZ-01', 20000, f'BZ{day:%m%d}')
                owe[sup] = owe.get(sup, 0) + amt
            if st[('BZ-02', '干货仓')] < 300:
                amt, sup = buy(day, 'BZ-02', 500, f'BZ{day:%m%d}')
                owe[sup] = owe.get(sup, 0) + amt
            week_orders = orders
        # ---- the week's statements on Friday (schools, offices) and Saturday (the others)
        if wd in (4, 5) and week_orders:
            for unit, code, q, ddays in week_orders:
                if (ddays == 4 and wd == 4) or (ddays == 5 and wd == 5):
                    price = 60.0 if (unit == '好运来酒楼' and code == 'RL-03') else None
                    amt = sale(day, unit, code, q, price, no=f'DZ{day:%m%d}')
                    sold[unit] = sold.get(unit, 0) + amt
            if wd == 5:
                # 报损: what was picked out this week
                for x in ITEMS:
                    if x[10] > 0:
                        lost = round(sum(o[2] for o in week_orders if o[1] == x[0]) * x[10] * rnd.uniform(0.7, 1.1), 1)
                        lost = min(lost, round(st[(x[0], x[11])], 1))
                        if lost > 0:
                            kt.append(dict(date=day, type='报损', item=x[0], qty=lost, lf=x[11], memo='挑掉的烂菜、损耗'))
                            st[(x[0], x[11])] -= lost
                # 领用: bags and ice packs for the week
                bags = int(sum(o[2] for o in week_orders) / 4)
                for code, q in (('BZ-01', bags), ('BZ-02', int(bags / 60))):
                    q = min(q, int(st[(code, '干货仓')]))
                    if q > 0:
                        kt.append(dict(date=day, type='领用', item=code, qty=q, lf='干货仓', memo='本周送货用'))
                        st[(code, '干货仓')] -= q
                # 零售: leftovers sold at the door
                tot = 0
                for code in rnd.sample(['SC-01', 'SC-03', 'SC-05', 'SC-06'], 2):
                    left = st[(code, '分拣中心')]
                    if left > 20:
                        tot += sale(day, '零售客户', code, round(min(left, rnd.uniform(15, 35)), 1), no=f'LS{day:%m%d}')
                if tot:
                    cash(day, '微信', tot, '销售收款', '零售客户', '门口零售收款')
                # whatever fresh is left at the weekend is picked over: the rest is thrown away
                for x in ITEMS:
                    if x[4] in ('叶菜类', '菌菇类', '豆制品') and st[(x[0], x[11])] > 0.05:
                        q = round(st[(x[0], x[11])], 1)
                        if q > 0:
                            kt.append(dict(date=day, type='报损', item=x[0], qty=q, lf=x[11], memo='周末剩下的处理掉'))
                            st[(x[0], x[11])] -= q
        # ---- 好运来 pays last week's goods every Monday by 微信
        if wd == 0 and sold.get('_hy'):
            cash(day, '微信', sold['_hy'], '销售收款', '好运来酒楼', '好运来上周货款')
            sold['_hy'] = 0
        if wd == 5 and sold.get('好运来酒楼'):
            sold['_hy'] = sold.get('_hy', 0) + sold.pop('好运来酒楼')
        # ---- month end: invoices and statements, supplier bills, stock count
        if last:
            for unit, tot in sorted((k, v) for k, v in sold.items() if not k.startswith('_')):
                tot = round(tot, 2)
                if tot <= 0:
                    continue
                inv = next(u[2] for u in UNITS if u[0] == unit) == '是'
                if inv:
                    fp.append(dict(date=day, dir='开出', unit=unit, no=f'{20260000 + m * 100 + dd}{len(fp):03d}', kind='数电普票',
                                   amt=round(tot / 1.01, 2), tax=round(tot - round(tot / 1.01, 2), 2), note=f'{m}月货款'))
                term = next(c[5] for c in CUSTOMERS if c[0] == unit)
                pay = day + dt_.timedelta(days=term)
                due.append((pay if pay <= END else None, unit, tot, '对公户', '销售收款', f'{unit}{m}月货款'))
            sold = {k: v for k, v in sold.items() if k.startswith('_')}
            for sup, tot in sorted(owe.items()):
                tot = round(tot, 2)
                if sup in ('顺发肉联厂', '丰收粮油批发部'):
                    fp.append(dict(date=day, dir='收到', unit=sup, no=f'{30260000 + m * 100 + dd}{len(fp):03d}', kind='数电专票',
                                   amt=round(tot / 1.09, 2), tax=round(tot - round(tot / 1.09, 2), 2)))
                pay = d(y + (m // 12), m % 12 + 1, 20)
                due.append((pay if pay <= END else None, sup, -tot, '对公户', '采购付款', f'付{sup}{m}月货款'))
            owe.clear()
            a = round(rnd.uniform(2800, 3600), 2)
            fy.append(dict(date=day, unit='供电局', cat='冷库电费', amt=a, no=f'DF{day:%y%m}', memo=f'{m}月冷库、分拣中心电费'))
            pay = d(y + (m // 12), m % 12 + 1, 8)
            due.append((pay if pay <= END else None, '供电局', -a, '对公户', '付欠的费用', f'付{m}月电费'))
            if m == 11:
                kt.append(dict(date=day, type='盘盈', item='LY-01', qty=3, lt='干货仓', memo='月底盘点'))
                st[('LY-01', '干货仓')] += 3
            if m == 12:
                kt.append(dict(date=day, type='盘亏', item='LY-03', qty=2, lf='干货仓', memo='月底盘点（漏油）'))
                st[('LY-03', '干货仓')] -= 2
        # ---- money due today
        for x in [x for x in due if x[0] == day]:
            pay, unit, amt, acc, cat = x[:5]
            cash(day, acc, amt, cat, unit, x[5])
        due = [x for x in due if x[0] != day]
        # ---- monthly expenses
        for mday, acc, cat, spec, memo, prev in MONTHLY:
            if dd != mday:
                continue
            pm = d(y, m - 1, 1) if m > 1 else d(y - 1, 12, 1)
            if prev and pm < OPEN:
                continue
            if isinstance(spec, dict):
                a = spec.get(m, 0)
            elif isinstance(spec, tuple):
                a = round(round(rnd.uniform(spec[0], spec[1]) / spec[2]) * spec[2], 2)
            else:
                a = spec
            if a:
                cash(day, acc, -a, cat, None, memo.format(m=m, pm=pm.month), bmon=pm if prev else None)
        for x in ONCE:
            if x[0] == day:
                dt0, acc, amt, cat, unit, memo = x[:6]
                kw = x[6] if len(x) > 6 else {}
                cash(day, acc, amt, cat, unit, memo, **kw)
        if wd == 0 and bal['现金'] < 3000:
            cash(day, '对公户', -5000, None, None, '对公户取现备用', peer='现金')
        if wd == 0 and bal['微信'] > 20000:
            a = round(bal['微信'] - 5000, -2)
            cash(day, '微信', -a, None, None, '微信提现到对公户', peer='对公户')
        day = nxt(1)
    # the last month's wages are paid next month: accrue them at the month end
    for mday, acc, cat, spec, memo, prev in MONTHLY:
        if prev:
            fy.append(dict(date=END, unit='全体员工', cat=cat, amt=spec, no=f'JT{END:%y%m}',
                           memo=memo.format(m=END.month, pm=END.month) + f'（计提，{(END + dt_.timedelta(days=1)).month}月{mday}日发）'))
    tz.append(dict(date=d(2026, 11, 2), unit='好运来酒楼', type='销售折让抹零', amt=35.5, memo='货款抹零'))
    for L in (fp, cg, fy, kt, xs, bj):
        L.sort(key=lambda r: r['date'])
    return dict(xs=xs, cg=cg, kt=kt, zj=zj, fy=fy, tz=tz, fp=fp, bj=bj, zc=ZC, qc=QC), bal, st


MONTHLY = [
    (10, '对公户', '分拣装卸人工', 18000, '{pm}月分拣装卸工资', True),
    (10, '对公户', '配送司机工资', 11600, '{pm}月司机工资', True),
    (10, '对公户', '管理人员工资', 9000, '{pm}月管理工资', True),
    (10, '对公户', '销售人员工资', 6500, '{pm}月业务员工资', True),
    (15, '对公户', '社保', 6200, '社保', False),
    (5, '对公户', '仓库租金', 8000, '{m}月分拣中心、冷库租金', False),
    (18, '对公户', '配送车辆油费', (6800, 8800, 1), '油卡充值', False),
    (20, '对公户', '配送车辆维修保险', (600, 2200, 1), '车辆保养维修', False),
    (25, '现金', '配送过路停车费', (500, 900, 1), '过路费、停车费', False),
    (12, '现金', '农残检测费', (600, 900, 1), '农残快检试剂、送检', False),
    (22, '现金', '包装物料', (400, 800, 1), '保鲜膜、胶带、标签', False),
    (16, '现金', '办公费', (300, 600, 1), '办公用品', False),
    (26, '现金', '业务招待费', (900, 2200, 1), '客户招待', False),
    (28, '对公户', '银行手续费', (30, 80, 0.01), '手续费', False),
    (27, '对公户', '水电费', (350, 550, 1), '办公室水电', False),
    (15, '对公户', '税金及附加', {10: 5200, 1: 5800}, '季度增值税及附加', False),
    (21, '对公户', '利息支出', {9: 1810, 10: 1810, 11: 1810, 12: 1810, 1: 1810}, '贷款利息', False),
]

ONCE = [
    (d(2026, 8, 12), '对公户', 500000, '借入款', '农商银行', '流动资金贷款（一年）'),
    (d(2026, 8, 18), '对公户', -3500, '投标服务费', None, '第一中学食材配送项目投标、中标服务费'),
    (d(2026, 8, 20), '对公户', -20000, '押金', '第一中学食堂', '交履约保证金'),
    (d(2026, 9, 8), '对公户', -9800, '配送车辆维修保险', None, '两辆冷藏车的车险'),
    (d(2026, 10, 9), '对公户', -128000, '购置资产', None, '买第二辆冷藏车', {'asset': 'GD-002'}),
    (d(2026, 9, 6), '现金', -1000, '员工借支', '王强', '王强借支'),
    (d(2026, 10, 12), '现金', 1000, '员工借支', '王强', '王强还借支'),
    (d(2026, 12, 18), '现金', 420, '其他收入', None, '卖废纸箱、泡沫箱'),
    (d(2026, 9, 30), '对公户', 52.6, '利息收入', None, '存款利息'),
    (d(2026, 12, 21), '对公户', 61.4, '利息收入', None, '存款利息'),
    (d(2027, 1, 22), '对公户', -30000, '老板取款', None, '老板拿走'),
]

ZC = [dict(code='GD-001', name='冷藏车（4.2米）', cat='运输工具', date=d(2025, 3, 1), cost=138000, use='销售'),
      dict(code='GD-002', name='冷藏车（4.2米）二号', cat='运输工具', date=d(2026, 10, 9), cost=128000, use='销售'),
      dict(code='GD-003', name='冷库设备', cat='机器设备', date=d(2024, 6, 1), cost=85000, use='销售'),
      dict(code='GD-004', name='电子秤、分拣台', cat='其他', date=d(2025, 8, 1), cost=12000, use='销售'),
      dict(code='GD-005', name='办公电脑', cat='电子设备', date=d(2025, 9, 1), cost=6000, use='管理')]
QC = [dict(item='实收资本', amt=600000)]


def book():
    from ind_fresh import CFG
    rows, bal, st = data()
    items = []
    for x in ITEMS:
        row = dict(code=x[0], name=x[1], spec=x[2] or None, unit=x[3], cat=x[4], v0=round(sum(x[5]) * x[6], 2) or None, buy=x[6],
                   sell=x[7] or None, safe=x[8] or None)
        for i, q in enumerate(x[5], 1):
            row[f'q0_{i}'] = q or None
        items.append(row)
    keys = ('name', 'type', 'inv', 'ch', 'term', 'ar0', 'ap0', 'or0', 'op0', 'ni0', 'nr0', 'disc', 'note')
    units = [{k: v for k, v in zip(keys, u) if v is not None and v != ''} for u in UNITS]
    units.append(dict(name='全体员工', type='员工', inv='否', note='工资下个月 10 号发，月底计提的记在这里'))
    return dict(
        settings=dict(name='鲜之源生鲜配送', open=OPEN, term=30, retail='零售客户', loc_buy='分拣中心', supp='市场散户'),
        companies=list(CFG['companies']),
        accounts=ACCOUNTS,
        categories=list(CFG['categories']),
        lists=dict(loc=list(LOCS), ch=[c for c, _ in CFG['channels']], chloc=[l_ for _, l_ in CFG['channels']], icat=list(CFG['item_cats'])),
        units=units,
        items=items,
        rows=rows,
    )


def fill(wb):
    from tbook import fill_book
    fill_book(wb, book())


def fill_report(wb):
    wb['往来对账单']['B3'] = '区人民医院食堂'
