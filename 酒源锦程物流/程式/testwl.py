"""Synthetic test of the 酒源锦程物流 books: both companies Aug–Oct 2026 (开账 2026-08-01, a few rows before it), own trucks and an
外协 truck, routes with a later price change and a more specific route below a general one, typed overrides (price, 运费重量 as a
number, a flat 运费), trips without a price, drivers 按趟 and 保底+超趟 (from 驾驶员) and 工资子表 rows in her 10月工资表
format (all defaults, typed overrides incl. a =3*300 formula, typed 起止日期, the previous-month rule above and out of order, a month
with no trips, 扣款, 个税), salary months by calendar month and with 工资月份截止日 9, driver expenses paid from the advance or partly / fully 未付 to a repair shop, receipts (first in first out),
回扣 paid and deducted, 付欠款, company costs with and without a plate, transfers, 代付 accounts, 往来; wrong rows on purpose.
Every computed column of the entry book and every report is compared with an independent Python model, three times:
首页 2026-09 (both companies, 截止日 blank), 2026-10 锦程物流 and 2026-08 酒源物流 (截止日 9), each with its own
运费结算单 / 应付对账单 choices.
usage: testwl.py <recalc.py> <输出资料夹> [--pair] [--clean] [--reuse]
  --clean  leave out the rows that are wrong on purpose;  --pair  also write the two real books (the 示范);
  --reuse  only re-check the last recalculated copies"""
import datetime as dt
import os
import random
import sys
from collections import defaultdict, Counter
from decimal import Decimal, ROUND_HALF_UP
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
import buildwl
import presetswl
from layoutwl import *
import rbasewl
from rbasewl import HOME, JSD, JSB, YFD, YH, DC, GZH, GZN, LR, NR
import reportwl
from entrywl import MSGS

EPS = 0.006
CHECKS = Counter()
FAILS = []
OPEN = dt.date(2026, 8, 1)


def ok(cond, label, got=None, want=None):
    CHECKS['ok' if cond else 'fail'] += 1
    if not cond:
        FAILS.append(f'{label}: 表 {got!r}  算 {want!r}')
    return cond


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def N(v):
    return num(v) or 0


def same(a, b):
    """a = workbook value, b = model value ('' / None = blank)"""
    if isinstance(b, dt.date) and not isinstance(b, dt.datetime):
        return isinstance(a, dt.datetime) and a.date() == b
    if isinstance(b, (int, float)) and not isinstance(b, bool):
        return num(a) is not None and abs(a - b) < EPS
    if b in ('', None):
        return a in (None, '')
    return str(a if a is not None else '').strip() == str(b).strip()


def xr(x, n=2):
    """ROUND like Excel / LibreOffice"""
    return float(Decimal(format(x, '.15g')).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def T(v):
    """TRIM(v&"")"""
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, (dt.date, dt.datetime)):
        return str(v)
    return ' '.join(str(v).split())


def ym_of(d):
    return d.year * 100 + d.month


def cn_upper(x):
    """人民币大写 by the bank rules (《支付结算办法》): a run of zeros inside the number is one 零; zeros at the end of a 万／亿 group
    are not written (万位是 0、千位不是 0 时可以不写零: 103600 → 壹拾万叁仟陆佰); 10100 → 壹万零壹佰"""
    digits = '零壹贰叁肆伍陆柒捌玖'

    def int_text(n):
        s_ = f'{n:012d}'
        out, zero = '', False
        for gi, g in enumerate((s_[0:4], s_[4:8], s_[8:12])):
            for p_, ch in enumerate(g):
                d = int(ch)
                if d == 0:
                    zero = zero or out != ''
                    continue
                if zero:
                    out += '零'
                    zero = False
                out += digits[d] + ('仟', '佰', '拾', '')[p_]
            if int(g) > 0 and gi < 2:
                out += ('亿', '万')[gi]
                zero = False
        return out

    c = int(xr(abs(x) * 100, 0))
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10
    if c == 0:
        return '零元整'
    s = ('负' if x < 0 else '') + (int_text(yuan) + '元' if yuan > 0 else '')
    if c % 100 == 0:
        return s + '整'
    s += digits[jiao] + '角' if jiao > 0 else ('零' if yuan > 0 else '')
    return s + (digits[fen] + '分' if fen > 0 else '整')


# ============================================================================== master data (presets + test changes)
def masters():
    m = {}
    m['settings'] = dict(name='示范物流（假资料）', open=dt.datetime(2026, 8, 1), taxbase=5000, cit=0.05, limit=6000, warn=0.8, cut=None)
    m['companies'] = [list(x) for x in presetswl.COMPANIES]
    m['vehicles'] = [list(x) for x in presetswl.VEHICLES]
    drv = [list(x) for x in presetswl.DRIVERS]
    for d in drv:
        if d[0] == '李雷':
            d[3:7] = ['保底+超趟', 4000, 10, 150]
        if d[0] == '胡定友':
            d[7] = 1000
        if d[0] == '程超':
            d[8] = 3000
        if d[0] == '王超':
            d[8] = 9000
        if d[0] == '田少波':
            d[4:7] = [3500, 8, 200]               # 计薪方式还是按趟：工资子表的保底工资、补贴工资从这里带
        if d[0] == '余昌万':
            d[4:7] = [3000, 6, 150]
    m['drivers'] = drv
    m['routes'] = [list(x) for x in presetswl.ROUTES] + [
        ['红谷-酒庄', '红谷科技', None, '酒庄', 50, '收货量', None, 300, None, None],
        ['泸州-平正201', '泸州济垄', '平正', '201', 105, '发货量', 5, None, None, '比到201更具体'],
        ['红谷-酒庄', '红谷科技', None, '酒庄', 55, '收货量', None, 320, dt.datetime(2026, 10, 1), '10月起改价'],
    ]
    parties = [list(x) for x in presetswl.PARTIES]
    for p in parties:
        if p[0] == '裕仁':
            p[2] = 5000
        if p[0] == '修理厂（待确认）':
            p[3] = 2000
        if p[0] == '遵义优立商贸有限公司（苟江红樱子）':
            p[4] = 300
        if p[0] == '钟总':
            p[5] = -1000
    parties.append(['小斯修车', '供应商', None, None, None, None, None, '指定修理厂（月结）'])
    m['parties'] = parties
    acc = [list(x) for x in presetswl.ACCOUNTS]
    acc[0][3] = 20000
    acc[1][3] = 1000
    m['accounts'] = acc
    m['categories'] = [list(x) for x in presetswl.CATEGORIES]
    return m


def write_masters(wb, m):
    ws = wb[JC]
    for k, row in SET.items():
        ws[f'B{row}'] = m['settings'][k]
    blocks = [('companies', GSc, GS0, GS1, ['name', 'full', 'note']),
              ('vehicles', CLc, CL0, CL1, ['plate', 'co', 'type', 'model', 'driver', 'ins', 'insdue', 'insp', 'note']),
              ('drivers', DRc, DR0, DR1, ['name', 'phone', 'plate', 'method', 'base', 'quota', 'extra', 'open', 'limit', 'state', 'note']),
              ('routes', XLc, XL0, XL1, ['name', 'cus', 'src', 'dst', 'price', 'basis', 'rbr', 'wage', 'start', 'note']),
              ('parties', DWc, DW0, DW1, ['name', 'type', 'ar0', 'ap0', 'rb0', 'ow0', 'contact', 'note']),
              ('accounts', ZHc, ZH0, ZH1, ['name', 'co', 'type', 'open', 'note']),
              ('categories', LBc, LB0, LB1, ['name', 'type', 'pl', 'note'])]
    for key, cm, r0, r1, keys in blocks:
        rows = m[key]
        assert len(rows) <= r1 - r0 + 1
        for i in range(r0, r1 + 1):
            vals = rows[i - r0] if i - r0 < len(rows) else [None] * len(keys)
            for k, v in zip(keys, vals):
                ws[f'{cm[k]}{i}'] = v


# ============================================================================== synthetic data
CUS_Y = '遵义优立商贸有限公司（苟江红樱子）'
CUS_H = '滑县亿华粮油贸易有限公司'
LANES = [  # (客户, 起点, 终点, 货物, 工资)
    (CUS_Y, '苟江红樱子', 301, '小麦', 600), (CUS_Y, '苟江红樱子', '201', '小麦', 600), (CUS_H, '苟江亿华', '酒庄', '小麦', 700),
    ('红谷科技', '大坝仓库红谷科技', '酒庄', '散装高粱', None), ('泸州济垄', '平正库房 红樱子', '201', '小麦', 650),
    ('裕仁', '裕仁', '201', '小麦', 800), ('茅台物流（贵友）', '茅台物流（贵友）', '华昱', '袋装小麦', 500),
]
OWN = [('川R99089', 0), ('渝D51559', 0), ('渝D82195', 0), ('川R89258', 0), ('渝DS3760', 0), ('渝DX8623', 1), ('川R82983', 1)]


def make(clean):
    rnd = random.Random(20261104)
    trips, costs, cash, subs = [], [], [], []
    day = dt.date(2026, 8, 3)
    while day <= dt.date(2026, 10, 30):
        for plate, _ in OWN:
            if rnd.random() < 0.33:
                cus, src, dst, goods, wage = LANES[rnd.choice([0, 0, 1, 2, 2, 3, 3, 4, 5, 6])]
                t = dict(date=dt.datetime(day.year, day.month, day.day), plate=plate, goods=goods, cus=cus, src=src, dst=dst)
                net = round(rnd.uniform(30, 55), 2)
                if rnd.random() < 0.3:
                    t['sg'], t['st'] = round(net + 15.3, 2), 15.3
                else:
                    t['sn'] = net
                t['rn'] = round(net - rnd.uniform(0, 0.4), 4)
                if wage and plate not in ('川R89258',) and not (plate == '川R82983' and day.month == 10):
                    t['wage'] = wage + (100 if plate == '川R99089' else 0)
                trips.append(t)
        day += dt.timedelta(days=1)
    # a few special trips
    trips += [
        dict(date=dt.datetime(2026, 7, 28), plate='渝D51559', goods='小麦', cus=CUS_Y, src='苟江红樱子', dst=301, sn=40, rn=40, wage=600),
        dict(date=dt.datetime(2026, 8, 20), plate='川R99089', driver='姚光剑', goods='小麦', cus=CUS_Y, src='苟江红樱子', dst=301, sn=44, rn=43.9,
             wage=500, price=108),                                                     # 改了单价
        dict(date=dt.datetime(2026, 9, 9), plate='渝DS3760', goods='小麦', cus=CUS_H, src='苟江亿华', dst='酒庄', sn=42, rn=41.5, wage=700,
             basis=40.5),                                                              # 运费重量直接填吨数
        dict(date=dt.datetime(2026, 9, 21), plate='电梯装卸搬运', goods=None, cus=CUS_H, src='苟江亿华', dst='酒庄', rn=350, price=40,
             basis='收货量'),
        dict(date=dt.datetime(2026, 9, 21), plate='新车间装卸搬运', cus=CUS_H, src='苟江亿华', dst='酒庄', amt=35070),     # 直接填运费
        dict(date=dt.datetime(2026, 10, 16), plate='贵AH696G', goods='袋装高粱', cus='白超军', src='白超军', dst='四川富顺', rn=13, price=160,
             basis='收货量', wage=100),
        dict(date=dt.datetime(2026, 10, 22), plate='渝D82195', goods='麻袋', cus=CUS_Y, src='201', dst='苟江红缨子', rn=4.2),  # 没运价
        dict(date=dt.datetime(2026, 9, 2), plate='渝DX8623', co='酒源物流', goods='小麦', cus=CUS_Y, src='苟江红樱子', dst=301, sn=45, rn=45,
             wage=600),                                                                # 锦程的车记在酒源
        dict(date=dt.datetime(2026, 10, 25), plate='渝D51559', goods='小麦', cus=CUS_Y, src='苟江红樱子', dst='201', sn=39, rn=39, wage=600,
             note='退货', price=None, basis=None),
    ]
    if not clean:
        trips += [
            dict(date=dt.datetime(2026, 9, 12), plate='川R00000', goods='小麦', cus=CUS_Y, src='苟江红樱子', dst=301, sn=40, rn=40),
            dict(date=dt.datetime(2026, 9, 13), plate='渝D51559', driver='张三', goods='小麦', cus='不认识的客户', src='x', dst=301, sn=40, rn=40),
            dict(date=dt.datetime(2026, 9, 14), plate='渝D82195', goods='小麦', src='苟江红樱子', dst=301, sn=41, rn=41),     # 没客户
            dict(date=dt.datetime(2026, 9, 15), plate='渝D82195', goods='小麦', cus=CUS_Y, src='苟江红樱子', dst=301, sn=41, rn=41,
                 basis='装货'),
            dict(date='9月16号', plate='渝D82195', goods='小麦', cus=CUS_Y, dst=301, sn=41, rn=41),
        ]
    trips.sort(key=lambda t: (t['date'] if isinstance(t['date'], dt.datetime) else dt.datetime(2026, 9, 16)))
    # ---- driver expenses: one slip per trip of an own truck (fuel, weigh, water), some repairs
    for t in trips:
        if t['plate'] in [p for p, _ in OWN] and isinstance(t['date'], dt.datetime) and t['date'].date() >= OPEN and rnd.random() < 0.7:
            c = dict(date=t['date'], driver=None, fuel=round(rnd.uniform(900, 2000), 2), weigh=rnd.choice([30, 40, 50]), water=rnd.choice([10, 20, 30]))
            if rnd.random() < 0.2:
                c['repair'] = rnd.choice([150, 270, 400])
            if rnd.random() < 0.1:
                c['toll'] = 96
            c['_plate_of'] = t['plate']
            costs.append(c)
    # assign drivers: the default driver of the truck (known from presets) unless the trip says otherwise
    vdrv = {v[0]: v[4] for v in presetswl.VEHICLES}
    for c in costs:
        c['driver'] = vdrv[c.pop('_plate_of')]
    costs += [
        dict(date=dt.datetime(2026, 9, 18), driver='程超', repair=270, unpaid=130, payee='小斯修车', desc='打黄油换刹车断气泵',
             note='小斯修车130元未付财务对接'),
        dict(date=dt.datetime(2026, 10, 5), driver='余昌万', repair=1680, unpaid=1680, payee='修理厂（待确认）', summ='未支付'),
        dict(date=dt.datetime(2026, 10, 8), driver=None, plate='渝DS3760', other=16000, unpaid=16000, payee='车辆保险（待确认）',
             summ='车辆保险费'),
        dict(date=dt.datetime(2026, 9, 30), driver='王超', plate='川R89258', water=10, fine=200),          # 开别人的车
        dict(date=dt.datetime(2026, 7, 30), driver='万远浪', fuel=1500),                                   # 开账以前
        dict(date=dt.datetime(2026, 10, 12), driver='李雷', tarp=360, lid=100, urea=60, raise_=250, ent=88, other=50),
    ]
    for c in costs:
        if 'raise_' in c:
            c['raise'] = c.pop('raise_')
    if not clean:
        costs += [dict(date=dt.datetime(2026, 9, 20), fuel=500),                                          # 没写驾驶员
                  dict(date=dt.datetime(2026, 9, 21), driver='程超', repair=300, unpaid=300),              # 没写未付给谁
                  dict(date=dt.datetime(2026, 9, 22), driver='程超', repair=100, unpaid=100, payee='不认识的修理厂'),
                  dict(date=dt.datetime(2026, 9, 23), driver='程超', repair=100, unpaid=150, payee='小斯修车')]
    # ---- cash
    D = lambda m, d: dt.datetime(2026, m, d)
    cash += [dict(date=D(7, 30), acct='建行3733', inc=5000, cat='备用金拨入', summ='开账以前')]
    for m in (8, 9, 10):
        cash.append(dict(date=D(m, 1), acct='建行3733', inc=40000, cat='备用金拨入', sup='钟总', summ='备用金'))
        cash.append(dict(date=D(m, 2), acct='微信（锦程）', inc=15000, cat='备用金拨入', summ='备用金'))
        for dname, acct in (('万远浪', '建行3733'), ('胡定友', '建行3733'), ('程超', '建行3733'), ('王超', '微信（酒源）'),
                            ('李雷', '建行3733'), ('余昌万', '微信（锦程）'), ('田少波', '微信（锦程）')):
            for d in (3, 12, 22):
                cash.append(dict(date=D(m, d), acct=acct, exp=rnd.choice([1500, 2000, 2500]), drv=dname, summ='预支'))
        cash.append(dict(date=D(m, 6), acct='建行3733', exp=3000, cat='内部转账', opp='微信（酒源）', summ='转微信'))
        cash.append(dict(date=D(m, 25), acct='酒源公户（待确认）', inc=rnd.choice([40000, 60000]), cus=CUS_Y, summ='收运费'))
        cash.append(dict(date=D(m, 26), acct='酒源公户（待确认）', inc=30000, cus=CUS_H, summ='收运费'))
        cash.append(dict(date=D(m, 27), acct='微信（锦程）', exp=round(rnd.uniform(800, 1500), 2), cus=CUS_Y, summ='付回扣'))
    cash += [
        dict(date=D(9, 15), acct='建行3733', exp=760, cat='GPS监控', summ='3台车GPS续费'),
        dict(date=D(9, 16), acct='建行3733', exp=3008, cat='维修保养', plate='渝DS3760', summ='购买轮胎'),
        dict(date=D(10, 3), acct='微信（酒源）', exp=580.77, cat='燃油费', plate='贵C212PG', summ='皮卡油费'),
        dict(date=D(10, 4), acct='微信（酒源）', exp=2100, cat='办公费用', summ='广告+材料'),
        dict(date=D(10, 5), acct='建行3733', exp=345.11, cat='税费', summ='税款'),
        dict(date=D(10, 6), acct='建行3733', exp=5370, cat='外协车运费', summ='白超军3台车', plate='贵AH696G'),
        dict(date=D(10, 7), acct='建行3733', exp=2000, sup='修理厂（待确认）', summ='付修理厂'),
        dict(date=D(10, 8), acct='建行3733', exp=100, sup='小斯修车', summ='付小斯'),
        dict(date=D(10, 9), acct='建行3733', exp=10000, cat='往来款', sup='钟总', summ='钟总'),
        dict(date=D(10, 10), acct='微信（锦程）', inc=500, cat='其他收入', summ='卖废料'),
        dict(date=D(10, 11), acct='建行3733', inc=800, drv='程超', summ='程超退回多预支的'),
        dict(date=D(9, 28), acct='建行3733', exp=3200, cat='发工资', drv='李雷', summ='8月工资'),
        dict(date=D(9, 29), acct='钟总代付', exp=1000, drv='祁登华', summ='钟总付'),
        dict(date=D(10, 20), acct='建行3733', exp=60, cat='代缴个税', summ='个税'),
        dict(date=D(10, 21), acct='建行3733', exp=35, cat='银行手续费', summ='手续费'),
        dict(date=D(10, 22), acct='酒源公户（待确认）', inc=12000, cat='收运费', cus='裕仁', summ='裕仁付款'),
        dict(date=D(10, 23), acct='微信（锦程）', exp=150, cat='维修保养', plate='渝DX8623', co='锦程物流', summ='补胎'),
        dict(date=D(10, 24), acct='建行3733', exp=200, cat='收运费', cus=CUS_H, summ='退客户'),
        dict(date=D(10, 28), acct='建行3733', exp=40000, drv='程超', summ='预支（超过额度）'),
        dict(date=D(10, 28), acct='微信（酒源）', exp=46420.66, drv='王超', summ='预支（接近额度）'),
        dict(date=D(10, 31), acct='建行3733', exp=500, cat='内部转账', opp='微信（酒源）', summ='月底转微信'),
    ]
    if not clean:
        cash += [dict(date=D(10, 26), acct='建行3733', exp=999, summ='不知道是什么'),                       # 没选类别（待查）
                 dict(date=D(10, 27), acct='建行3733', inc=500, cat='收运费', summ='没写客户'),
                 dict(date=D(10, 28), acct='建行3733', exp=300, cat='内部转账', summ='转账没写对方'),
                 dict(date=D(10, 29), acct='不认识的账户', exp=50, cat='办公费用', summ='账户不对')]
    cash.sort(key=lambda z: z['date'])
    # ---- 工资子表（照 10 月工资表）
    subs += [dict(month=D(9, 1), drv='田少波'),                                              # 全部用淡绿的预设
             dict(month=D(10, 20), drv='田少波', ded=300, tax=50, note='油耗扣款'),           # 上面有他 9 月那一行：预支工资减 9 月的实发
             dict(month=D(10, 15), drv='万远浪', adv=9000, fee=8000.55, sadv=1500, n=12, bonus='=3*300', base=9000, note='截止9号'),
             dict(month=D(10, 1), drv='程超', base=10000),                                    # 只填保底工资（像她的余昌万、田少波）
             dict(month=D(9, 1), drv='祁登华', base=2000),                                     # 那个月没跑车
             dict(month=D(10, 1), drv='胡定友', base=5000),                                    # 9 月那一行在下面：按帐上的上月底欠款
             dict(month=D(9, 1), drv='胡定友', base=4800, sadv=0),
             dict(month=D(10, 1), drv='李雷', base=4200, start=D(10, 5), end=D(10, 25)),       # 他是保底+超趟，这个月按工资子表；起止自己填
             dict(month=D(8, 15), drv='余昌万', tax=20),
             dict(month=D(9, 1), drv='余昌万', note='上面有 8 月')]
    if not clean:
        subs += [dict(month=D(10, 1), drv='田少波', ded=999),                 # 重复（只认第一行）
                 dict(month='10月', drv='王超'),
                 dict(month=D(9, 1), drv='不认识'),
                 dict(month=D(9, 1), drv='王超', start=D(9, 20), end=D(9, 10)),   # 起始比截止晚
                 dict(month=D(10, 1), drv='王超', ded='一百'),                     # 金额不是数字
                 dict(month=D(7, 1), drv='姚光剑', base=3000),                     # 开账以前
                 dict(month=D(9, 1))]                                            # 没填驾驶员
    return dict(trips=trips, costs=costs, cash=cash, subs=subs, m=masters())


def fill(wb, data, cut=None):
    write_masters(wb, data['m'])
    wb[JC][f'B{SET["cut"]}'] = cut
    ys, fy, zj, gz = wb[YS], wb[FY], wb[ZJ], wb[GZB]
    for i, t in enumerate(data['trips']):
        r = R0 + i
        for k, v in t.items():
            if k.startswith('_'):
                continue
            ys[f'{YSc[k]}{r}'] = v
        for k in t.get('_clear', []):
            ys[f'{YSc[k]}{r}'] = None
    for i, c in enumerate(data['costs']):
        for k, v in c.items():
            fy[f'{FYc[k]}{R0 + i}'] = v
    for i, z in enumerate(data['cash']):
        for k, v in z.items():
            zj[f'{ZJc[k]}{R0 + i}'] = v
    for i, s in enumerate(data['subs']):
        for k, v in s.items():
            gz[f'{GZc[k]}{R0 + i}'] = v


VIEWS = [
    dict(name='2026年9月 合计', cut=None, home=dict(B=2026, D=9), jsd=dict(H2=CUS_Y),
         yfd=dict(B2='修理厂（待确认）', E2=dt.datetime(2026, 8, 1), G2=dt.datetime(2026, 10, 31))),
    dict(name='2026年10月 锦程物流（截止日9）', cut=9, home=dict(B=2026, D=10, F='锦程物流'),
         jsd=dict(Q4='锦程物流', B2=dt.datetime(2026, 10, 1), E2=dt.datetime(2026, 10, 31), Q5=1000, Q6=2500),
         yfd=dict(B2='小斯修车', E2=dt.datetime(2026, 8, 1), G2=dt.datetime(2026, 10, 31)),
         zjhide=lambda z: z.get('acct') != '微信（酒源）'),
    dict(name='2026年8月 酒源物流（截止日9）', cut=9, home=dict(B=2026, D=8, F='酒源物流'),
         jsd=dict(Q3='渝D51559', H2=CUS_Y, B2=dt.datetime(2026, 8, 15), E2=dt.datetime(2026, 10, 15)), yfd=dict(),
         zjhide=lambda z: z.get('acct') != '建行3733' or z['date'] > dt.datetime(2026, 9, 30)),
]


def zj_hidden(view, data):
    """资金台帐 rows hidden in this view (like a filter: the row-2 balance only looks at the rows you can see)"""
    h = view.get('zjhide')
    return {R0 + i for i, z in enumerate(data['cash']) if h and h(z)}


def fill_view(view, data=None):
    def f(wb):
        for sh, cells in ((HOME, view['home']), (JSD, view['jsd']), (YFD, view['yfd'])):
            for k, v in cells.items():
                wb[sh][f'{k}4' if sh == HOME else k] = v
        if data is not None:
            for r in zj_hidden(view, data):
                wb[ZJ].row_dimensions[r].hidden = True
    return f


# ============================================================================== model
def model(data, view):
    m = data['m']
    S = m['settings']
    opn = S['open'].date()
    E = {}
    names = lambda key: [T(x[0]) for x in m[key]]

    def index(name, lst):
        t = T(name)
        if t == '':
            return 0
        for i, x in enumerate(lst):
            if x == t:
                return i + 1
        return 0
    vplates, dnames, pnames, anames, cnames, conames = (names('vehicles'), names('drivers'), names('parties'), names('accounts'),
                                                         names('categories'), names('companies'))
    veh = {i + 1: v for i, v in enumerate(m['vehicles'])}
    drv = {i + 1: d for i, d in enumerate(m['drivers'])}
    par = {i + 1: p for i, p in enumerate(m['parties'])}
    acc = {i + 1: a for i, a in enumerate(m['accounts'])}
    cat = {i + 1: c for i, c in enumerate(m['categories'])}
    vtypes = ['自有车', '外协车', '公司用车', '装卸业务']
    # ---- routes
    routes = []
    for i, x in enumerate(m['routes']):
        okr = 1 if (T(x[0]) or T(x[1]) or T(x[2]) or T(x[3]) or num(x[4]) is not None) else 0
        start = x[8].date() if isinstance(x[8], dt.datetime) else None
        routes.append(dict(k=i + 1, ok=okr, cus=T(x[1]), src=T(x[2]), dst=T(x[3]), price=num(x[4]), basis=T(x[5]), rbr=num(x[6]),
                           wage=num(x[7]), start=start))

    def route_of(cus, src, dst, du):
        best = 0
        for rt in routes:
            if not rt['ok']:
                continue
            if rt['dst'] and rt['dst'].lower() not in T(dst).lower():
                continue
            if rt['src'] and rt['src'].lower() not in T(src).lower():
                continue
            if rt['cus'] and rt['cus'] != T(cus):
                continue
            if (rt['start'].toordinal() if rt['start'] else 0) > (du.toordinal() if du else 0):
                continue
            best = rt['k']
        return best
    mo_of = lambda d: (d.year - opn.year) * 12 + d.month - opn.month
    cut = int(N(view.get('cut')))
    smo_of = lambda d: max(0, mo_of(d - dt.timedelta(days=cut)))           # salary month of a date (date − 截止日, not before 开账)
    first_of = lambda j: dt.date(opn.year + (opn.month - 1 + j) // 12, (opn.month - 1 + j) % 12 + 1, 1)
    p_start = lambda j: opn if j == 0 else first_of(j) + dt.timedelta(days=cut)
    p_end = lambda j: first_of(j + 1) + dt.timedelta(days=cut - 1)
    # ---- 运费明细
    Y = []
    for i, t in enumerate(data['trips']):
        r = R0 + i
        y = dict(r=r)
        dval = t.get('date')
        du = dval.date() if isinstance(dval, dt.datetime) else None
        okk = 1 if (du or T(dval) or T(t.get('plate')) or T(t.get('cus')) or num(t.get('sn')) is not None
                    or num(t.get('rn')) is not None or T(t.get('dst'))) else 0
        # sn / rn (typed, else gross - tare)
        sn = t['sn'] if 'sn' in t else (xr(t['sg'] - t['st'], 4) if num(t.get('sg')) is not None and num(t.get('st')) is not None else '')
        rn = t['rn'] if 'rn' in t else (xr(t['rg'] - t['rt'], 4) if num(t.get('rg')) is not None and num(t.get('rt')) is not None else '')
        okk = 1 if (okk or num(sn) is not None or num(rn) is not None) else 0
        ym = ym_of(du) if (okk and du and du >= opn) else 0
        pi = index(t.get('plate'), vplates) if okk else 0
        vt = (vtypes.index(T(veh[pi][2])) + 1 if T(veh[pi][2]) in vtypes else 0) if pi else 0
        ri = route_of(t.get('cus'), t.get('src'), t.get('dst'), du) if okk else 0
        rt = routes[ri - 1] if ri else None
        if 'price' in t:
            price = t['price'] if t['price'] is not None else ''
        else:
            price = rt['price'] if rt and rt['price'] is not None else ''
        if 'basis' in t:
            basis = t['basis'] if t['basis'] is not None else ''
        else:
            basis = rt['basis'] if rt else ''
        if num(basis) is not None:
            qty = basis
        elif T(basis) == '发货量':
            qty = sn if num(sn) is not None else ''
        elif T(basis) == '收货量':
            qty = rn if num(rn) is not None else ''
        else:
            qty = ''
        if 'amt' in t:
            amt = t['amt']
        else:
            amt = xr(qty * price) if (qty != '' and num(price) is not None) else ''
        wage = t['wage'] if 'wage' in t else (rt['wage'] if (vt == 1 and rt and rt['wage'] is not None) else '')
        rbr = t['rbr'] if 'rbr' in t else (rt['rbr'] if rt and rt['rbr'] is not None else '')
        rb = xr(qty * rbr) if (qty != '' and N(rbr) != 0) else ''
        co = t['co'] if 'co' in t else (T(veh[pi][1]) if pi else '')
        # driver default: last row above with the same plate and a known driver, else the truck's default driver
        if 'driver' in t:
            dname = t['driver']
        elif not T(t.get('plate')):
            dname = ''
        else:
            prev = [z for z in Y if T(data['trips'][z['r'] - R0].get('plate')) == T(t.get('plate')) and z['drv_i'] > 0]
            dname = prev[-1]['driver'] if prev else (T(veh[pi][4]) if pi else '')
        y.update(du=du, ok=okk, ym=ym, pi=pi, vt=vt, ri=ri, price=price, basis=basis, qty=qty, amt=amt, wage=wage, rbr=rbr, rb=rb,
                 co=co, driver=T(dname), sn=sn, rn=rn, date=dval, plate=t.get('plate'), cus=t.get('cus'), src=t.get('src'),
                 dst=t.get('dst'), goods=t.get('goods'))
        y['drv_i'] = index(dname, dnames) if okk else 0
        y['cus_i'] = index(t.get('cus'), pnames) if okk else 0
        y['co_i'] = index(co, conames) if okk else 0
        y['key'] = (du.toordinal() - dt.date(1899, 12, 30).toordinal()) * 10000 + r if ym else None
        mo = smo_of(du) if (du and ym) else -1
        y['gm'] = (y['drv_i'] - 1) * NM + mo + 1 if (y['drv_i'] and ym and 0 <= mo < NM) else 0
        Y.append(y)
    # ---- 资金台帐
    Z = []
    tnames = TYPES
    for i, z0 in enumerate(data['cash']):
        r = R0 + i
        z = dict(r=r)
        du = z0['date'].date() if isinstance(z0.get('date'), dt.datetime) else None
        okk = 1 if (du or T(z0.get('acct')) or num(z0.get('inc')) is not None or num(z0.get('exp')) is not None or T(z0.get('summ'))) else 0
        ym = ym_of(du) if (okk and du and du >= opn) else 0
        inc, exp = z0.get('inc'), z0.get('exp')
        if 'cat' in z0:
            c = z0['cat']
        elif not okk:
            c = ''
        elif T(z0.get('cus')):
            c = '收运费' if N(inc) > 0 else '支付回扣'
        elif T(z0.get('sup')):
            c = '付欠款'
        elif T(z0.get('drv')):
            c = '司机预支' if N(exp) > 0 else '司机还款'
        elif T(z0.get('opp')):
            c = '内部转账'
        else:
            c = ''
        ci = index(c, cnames) if okk else 0
        typ = (tnames.index(T(cat[ci][1])) + 1 if T(cat[ci][1]) in tnames else 0) if ci else 0
        pl = 0
        if typ in (T_EXP, T_INC):
            p = T(cat[ci][2])
            pl = PL.index(p) + 1 if p in PL else (len(PL) if typ == T_EXP else 2)
        ai = index(z0.get('acct'), anames) if okk else 0
        pi = index(z0.get('plate'), vplates) if okk else 0
        co = z0['co'] if 'co' in z0 else (T(veh[pi][1]) if pi else (T(acc[ai][1]) if ai else ''))
        z.update(du=du, ok=okk, ym=ym, cat=c, ci=ci, typ=typ, pl=pl, ai=ai, oi=index(z0.get('opp'), anames) if okk else 0,
                 cus_i=index(z0.get('cus'), pnames) if okk else 0, sup_i=index(z0.get('sup'), pnames) if okk else 0,
                 drv_i=index(z0.get('drv'), dnames) if okk else 0, pi=pi, co=co, co_i=index(co, conames) if okk else 0,
                 net=(N(inc) - N(exp)) if okk else 0, wg=1 if T(c) == '发工资' else 0, exp=exp, inc=inc, src=z0)
        Z.append(z)
    for z in Z:
        if z['ai'] == 0 or z['ym'] == 0:
            z['bal'] = ''
        else:
            a = z['ai']
            z['bal'] = N(acc[a][3]) + sum(w['net'] for w in Z if w['r'] <= z['r'] and w['ym'] > 0 and w['ai'] == a) - \
                sum(w['net'] for w in Z if w['r'] <= z['r'] and w['ym'] > 0 and w['oi'] == a)
    # ---- 司机费用
    F = []
    FK = [k for k, _ in FY_COSTS]
    for i, c0 in enumerate(data['costs']):
        r = R0 + i
        du = c0['date'].date() if isinstance(c0.get('date'), dt.datetime) else None
        cnt = [k for k in FK if num(c0.get(k)) is not None]
        okk = 1 if (du or T(c0.get('driver')) or cnt or num(c0.get('unpaid')) is not None or T(c0.get('payee'))) else 0
        ym = ym_of(du) if (okk and du and du >= opn) else 0
        di = index(c0.get('driver'), dnames) if okk else 0
        if 'plate' in c0:
            plate = c0['plate']
        elif di == 0:
            plate = ''
        else:
            cand = [y for y in Y if y['drv_i'] == di and y['du'] and du and y['du'] <= du]
            plate = T(cand[-1]['plate']) if cand else T(drv[di][2])
            if cand:
                rmax = max(y['r'] for y in cand)
                plate = T([y for y in Y if y['r'] == rmax][0]['plate'])
        pi = index(plate, vplates) if okk else 0
        co = c0['co'] if 'co' in c0 else (T(veh[pi][1]) if pi else '')
        total = sum(c0[k] for k in cnt) if cnt else ''
        f = dict(r=r, du=du, ok=okk, ym=ym, di=di, plate=plate, pi=pi, co=co, co_i=index(co, conames) if okk else 0,
                 payee_i=index(c0.get('payee'), pnames) if okk else 0, total=total, unpaid=c0.get('unpaid'),
                 reimb=(N(total) - N(c0.get('unpaid'))) if okk else '', src=c0, cnt=cnt)
        for k in FK:
            f[k] = N(c0.get(k))
        F.append(f)
    # ---- 工资子表 + 工资计算
    def typed(v):
        """value of a typed cell: '=3*300' is a formula"""
        if isinstance(v, str) and v.startswith('='):
            return eval(v[1:], {'__builtins__': {}})
        return v
    inper = lambda d, st, en: d is not None and st is not None and en is not None and st <= d <= en
    G = []
    for i, s0 in enumerate(data['subs']):
        r = R0 + i
        mv = s0.get('month')
        mu = mv.date().replace(day=1) if isinstance(mv, dt.datetime) else None
        mk = ym_of(mu) if mu else 0
        okk = 1 if (mu or T(mv) or T(s0.get('drv'))) else 0
        di = index(s0.get('drv'), dnames) if okk else 0
        gk = di * 1000000 + mk if (di and mk) else None
        first = 1 if (gk and not any(g['gk'] == gk for g in G)) else 0
        mo = mo_of(mu) if mu else -1
        gm = (di - 1) * NM + mo + 1 if (first and 0 <= mo < NM) else 0
        prev = 0
        if gm and i > 0:
            pm = (mu.replace(day=1) - dt.timedelta(days=1)).replace(day=1)
            pk = di * 1000000 + ym_of(pm)
            prev = next((k + 1 for k, g in enumerate(G) if g['gk'] == pk), 0)
        g = dict(r=r, ok=okk, mu=mu, mk=mk, di=di, gk=gk, first=first, mo=mo, gm=gm, prev=prev, src=s0, typed=set(s0) - {'month', 'drv'})
        g['start'] = typed(s0['start']).date() if isinstance(s0.get('start'), dt.datetime) else (
            s0.get('start') if 'start' in s0 else ('' if gm == 0 else p_start(mo)))
        g['end'] = typed(s0['end']).date() if isinstance(s0.get('end'), dt.datetime) else (
            s0.get('end') if 'end' in s0 else ('' if gm == 0 else p_end(mo)))
        st = g['start'] if isinstance(g['start'], dt.date) else None
        en = g['end'] if isinstance(g['end'], dt.date) else None
        valid = gm > 0 and st is not None and en is not None
        g['valid'] = valid
        g['pay'] = -sum(z['net'] for z in Z if z['drv_i'] == di and z['typ'] == T_DRV and z['wg'] == 1 and inper(z['du'], st, en)) if valid else 0
        dflt = {
            'adv': -sum(z['net'] for z in Z if z['drv_i'] == di and z['typ'] == T_DRV and z['wg'] == 0 and inper(z['du'], st, en)),
            'fee': sum(N(f['reimb']) for f in F if f['di'] == di and inper(f['du'], st, en)),
            'n': sum(1 for y in Y if y['drv_i'] == di and inper(y['du'], st, en)),
        }
        for k in ('adv', 'fee', 'n'):
            g[k] = typed(s0[k]) if k in s0 else (dflt[k] if valid else '')
        q_, x_ = (drv[di][5], drv[di][6]) if di else (None, None)
        if 'bonus' in s0:
            g['bonus'] = typed(s0['bonus'])
        elif not valid or num(q_) is None or num(x_) is None:
            g['bonus'] = ''
        else:
            g['bonus'] = max(0, N(g['n']) - q_) * x_
        if 'base' in s0:
            g['base'] = typed(s0['base'])
        else:
            g['base'] = '' if gm == 0 else (drv[di][4] if num(drv[di][4]) is not None else '')
        g['ded'] = typed(s0['ded']) if 'ded' in s0 else None
        g['tax'] = typed(s0['tax']) if 'tax' in s0 else None
        g['wage'] = (N(g['base']) + N(g['bonus']) - N(g['ded'])) if okk else ''
        G.append(g)
    grid = {}
    nd = DR1 - DR0 + 1
    dus = [x['du'] for x in Y + F + Z if x['du']]
    last_rec = max(dus) if dus else None
    for i in range(1, nd + 1):
        name = T(drv[i][0]) if i in drv else ''
        b1 = 0
        for j in range(NM):
            mk = ym_of(first_of(j))
            st, en = p_start(j), p_end(j)
            g = dict(name=name, mk=mk, m=j, start=st, end=en)
            k_ = (i - 1) * NM + j + 1
            if not name:
                g.update(sub=0, mode=0, label='', n=0, tripw=0, amt=0, adv=0, pay=0, fee=0, base=0, quota=0, extra=0, wage=0, tax=0,
                         netw=0, b0=0, b1=0, share=0, nodrv=0)
                grid[(i, j)] = g
                continue
            sub = next((k + 1 for k, s_ in enumerate(G) if s_['gk'] == i * 1000000 + mk), 0)
            method = T(drv[i][3])
            mode = 1 if sub else (2 if method == '保底+超趟' else 3)
            trips_ = [y for y in Y if y['gm'] == k_]
            n = len(trips_)
            tripw = sum(N(y['wage']) for y in trips_)
            amt = sum(N(y['amt']) for y in trips_)
            skip = last_rec is None or st > last_rec
            adv = 0 if skip else -sum(z['net'] for z in Z if z['drv_i'] == i and z['typ'] == T_DRV and z['wg'] == 0 and inper(z['du'], st, en))
            pay = 0 if skip else -sum(z['net'] for z in Z if z['drv_i'] == i and z['typ'] == T_DRV and z['wg'] == 1 and inper(z['du'], st, en))
            fee = 0 if skip else sum(N(f['reimb']) for f in F if f['di'] == i and inper(f['du'], st, en))
            base, quota, extra = N(drv[i][4]), N(drv[i][5]), N(drv[i][6])
            if mode == 1:
                w = N(G[sub - 1]['wage'])
            elif mode == 2:
                w = (base + max(0, n - quota) * extra) if n > 0 else 0
            else:
                w = tripw
            if mode == 1:
                tax = N(G[sub - 1]['tax'])
            else:
                t_ = w - S['taxbase']
                tax = 0 if w <= S['taxbase'] else xr(max(0, max(t_ * r_ - d_ for r_, d_ in zip(
                    [0.03, 0.1, 0.2, 0.25, 0.3, 0.35, 0.45], [0, 210, 1410, 2660, 4410, 7160, 15160]))))
            b0 = N(drv[i][7]) if j == 0 else b1
            b1 = b0 + adv + pay - fee - (w - tax)
            g.update(sub=sub, mode=mode, label=GJ_LABELS[mode - 1], n=n, tripw=tripw, amt=amt, adv=adv, pay=pay, fee=fee, base=base,
                     quota=quota, extra=extra, wage=w, tax=tax, netw=w - tax, b0=b0, b1=b1,
                     share=0 if n == 0 else (0 if mode == 3 else w / n), nodrv=w if n == 0 else 0)
            grid[(i, j)] = g
    # the rest of each 工资子表 row (top to bottom: 预支工资 looks at the row of last month above)
    for g in G:
        s0 = g['src']
        gg = grid[(g['di'], g['mo'])] if g['gm'] else None
        if 'sadv' in s0:
            g['sadv'] = typed(s0['sadv'])
        elif not g['valid']:
            g['sadv'] = ''
        else:
            last_m = N(G[g['prev'] - 1]['netw']) if g['prev'] else -gg['b0']
            g['sadv'] = g['pay'] - last_m
        okk = g['ok']
        g['left'] = (N(g['adv']) - N(g['fee'])) if okk else ''
        g['due'] = (N(g['base']) + N(g['bonus']) - N(g['left']) - N(g['sadv']) - N(g['ded'])) if okk else ''
        g['netw'] = (N(g['due']) - N(g['tax'])) if okk else ''
        g['book'] = -gg['b1'] if gg else ''
        g['seq'] = g['r'] - 3 if okk else ''
    for (i, j), g in grid.items():
        if g['mode'] == 1:
            s_ = G[g['sub'] - 1]
            g.update(s_adv=N(s_['adv']), s_fee=N(s_['fee']), s_left=N(s_['left']), s_sadv=N(s_['sadv']), s_n=N(s_['n']), s_tripw=0,
                     s_bonus=N(s_['bonus']), s_ded=N(s_['ded']), s_base=N(s_['base']), s_due=N(s_['due']), s_netw=N(s_['netw']),
                     note=T(s_['src'].get('note')))
        else:
            sl = g['adv'] - g['fee']
            ss = g['pay'] + g['b0']
            due = g['wage'] - sl - ss
            g.update(s_adv=g['adv'], s_fee=g['fee'], s_left=sl, s_sadv=ss, s_n=g['n'], s_tripw=g['tripw'] if g['mode'] == 3 else 0,
                     s_bonus=max(0, g['n'] - g['quota']) * g['extra'] if (g['mode'] == 2 and g['n'] > 0) else 0, s_ded=0,
                     s_base=g['base'] if (g['mode'] == 2 and g['n'] > 0) else 0, s_due=due, s_netw=due - g['tax'], note='')
    for y in Y:
        if y['ym'] == 0:
            y['hs'] = 0
        elif y['drv_i'] == 0 or y['gm'] == 0:
            y['hs'] = N(y['wage'])
        else:
            g = grid[(y['drv_i'], (y['gm'] - 1) % NM)]
            y['hs'] = N(y['wage']) if g['mode'] == 3 else g['share']
    # ---- per party, driver, account (entry book 基础资料)
    rcv = defaultdict(float)
    for z in Z:
        if z['typ'] == T_RCV and z['ym'] > 0:
            rcv[z['cus_i']] += z['net']
    for y in Y:
        if y['cus_i'] and y['ym'] and N(y['amt']) > 0:
            prior = sum(N(w['amt']) for w in Y if w['cus_i'] == y['cus_i'] and w['key'] is not None and w['key'] < y['key'])
            y['got'] = min(y['amt'], max(0, rcv[y['cus_i']] - N(par[y['cus_i']][2]) - prior))
        else:
            y['got'] = ''
        y['due'] = xr(y['amt'] - N(y['got'])) if (y['ym'] and N(y['amt']) != 0) else ''
    P = {}
    for i, p in par.items():
        frt = sum(N(y['amt']) for y in Y if y['cus_i'] == i and y['ym'] > 0)
        rbs = sum(N(y['rb']) for y in Y if y['cus_i'] == i and y['ym'] > 0)
        rbpaid = -sum(z['net'] for z in Z if z['cus_i'] == i and z['typ'] == T_RB and z['ym'] > 0)
        apin = sum(N(f['unpaid']) for f in F if f['payee_i'] == i and f['ym'] > 0)
        appaid = -sum(z['net'] for z in Z if z['sup_i'] == i and z['typ'] == T_PAY and z['ym'] > 0)
        owm = sum(z['net'] for z in Z if z['sup_i'] == i and z['typ'] == T_WL and z['ym'] > 0)
        P[i] = dict(ar=N(p[2]) + frt - rcv[i], ap=N(p[3]) + apin - appaid, rbp=N(p[4]) + rbs - rbpaid, ow=N(p[5]) - owm)
    Dd = {}
    for i, d in drv.items():
        adv = -sum(z['net'] for z in Z if z['drv_i'] == i and z['typ'] == T_DRV and z['ym'] > 0)
        reimb = sum(N(f['reimb']) for f in F if f['di'] == i and f['ym'] > 0)
        netw = sum(grid[(i, j)]['netw'] for j in range(NM))
        lim = d[8] if num(d[8]) is not None else (S['limit'] if num(S['limit']) is not None else '')
        owe = N(d[7]) + adv - reimb - netw
        warn = '' if lim == '' else ('超过额度' if owe > lim else ('接近额度' if S['warn'] > 0 and owe >= lim * S['warn'] else ''))
        last = max([z['r'] for z in Z if z['drv_i'] == i and z['typ'] == T_DRV and N(z['exp']) > 0 and z['ym'] > 0] or [0])
        Dd[i] = dict(adv=adv, reimb=reimb, netw=netw, lim=lim, owe=owe, warn=warn, last=last)
    A = {}
    for i, a in acc.items():
        A[i] = N(a[3]) + sum(z['net'] for z in Z if z['ai'] == i and z['ym'] > 0) - sum(z['net'] for z in Z if z['oi'] == i and z['ym'] > 0)
    E.update(Y=Y, Z=Z, F=F, G=G, grid=grid, P=P, Dd=Dd, A=A, routes=routes)
    # ---- tips (same order as entrywl)
    for y in Y:
        t = data['trips'][y['r'] - R0]
        dval = y['date']
        lst = [(T(dval) != '' and not isinstance(dval, dt.datetime), '日期不对（要填日期，例如 2026-10-25）'),
               (not isinstance(dval, dt.datetime), '没填日期'),
               (y['du'] is not None and y['du'] < opn, '（开账日期以前的，不算）'),
               (T(t.get('plate')) == '', '没填车牌号'),
               (y['pi'] == 0, '车牌号不在【基础资料】③车辆（写法要一样）'),
               (y['driver'] != '' and y['drv_i'] == 0, '驾驶员不在【基础资料】④驾驶员'),
               (T(y['co']) == '', '没填公司（【基础资料】③车辆没设所属公司）'),
               (y['co_i'] == 0, '公司不在【基础资料】②公司'),
               (T(t.get('cus')) != '' and y['cus_i'] == 0, '客户不在【基础资料】⑥往来单位（名称要一字不差）'),
               (N(y['amt']) != 0 and T(t.get('cus')) == '', '有运费没填客户（对账单、应收出不来）'),
               (T(y['basis']) != '' and num(y['basis']) is None and T(y['basis']) not in BASIS, '运费重量要选发货量或收货量（或直接填计费吨数）'),
               (T(y['amt']) != '' and num(y['amt']) is None, '运费要填数字'),
               (N(y['wage']) != 0 and y['driver'] == '', '有司机工资没写驾驶员'),
               (num(y['amt']) is None and num(y['price']) is not None, '注意：没算运费（运费重量没选，或选的那个重量没填）'),
               (num(y['amt']) is None, '注意：没有运费单价（这条线路的运价可以在【基础资料】⑤线路运价设一次）'),
               (y['vt'] == 1 and y['drv_i'] > 0 and N(y['wage']) == 0 and y['gm'] > 0 and
                grid[(y['drv_i'], (y['gm'] - 1) % NM)]['mode'] == 3, '注意：自有车没填这一趟的司机工资')]
        y['tip'] = '' if not y['ok'] else next((msg for cnd, msg in lst if cnd), '')
    for f in F:
        c0 = f['src']
        dval = c0.get('date')
        lst = [(T(dval) != '' and not isinstance(dval, dt.datetime), '日期不对（要填日期，例如 2026-10-25）'),
               (not isinstance(dval, dt.datetime), '没填日期'),
               (f['du'] is not None and f['du'] < opn, '（开账日期以前的，不算）'),
               (T(c0.get('driver')) != '' and f['di'] == 0, '驾驶员不在【基础资料】④驾驶员'),
               (T(c0.get('driver')) == '' and N(f['reimb']) != 0,
                '没写驾驶员：司机垫付的要写是谁；公司直接付的记在【资金台帐】（全部没付的把金额填在「其中未付金额」）'),
               (T(f['plate']) != '' and f['pi'] == 0, '车牌号不在【基础资料】③车辆'),
               (N(f['unpaid']) != 0 and T(c0.get('payee')) == '', '有未付金额，要填未付给谁'),
               (T(c0.get('payee')) != '' and f['payee_i'] == 0, '未付给谁不在【基础资料】⑥往来单位（先加上）'),
               (abs(N(f['unpaid'])) > abs(N(f['total'])) + 0.005, '未付金额不能比费用合计大'),
               (T(f['co']) != '' and f['co_i'] == 0, '公司不在【基础资料】②公司'),
               (not f['cnt'], '注意：没有金额'),
               (T(f['plate']) == '', '注意：没填车牌号（算不到单车利润里）')]
        f['tip'] = '' if not f['ok'] else next((msg for cnd, msg in lst if cnd), '')
    for z in Z:
        z0 = z['src']
        dval = z0.get('date')
        di = z['drv_i']
        lst = [(T(dval) != '' and not isinstance(dval, dt.datetime), '日期不对（要填日期，例如 2026-10-25）'),
               (not isinstance(dval, dt.datetime), '没填日期'),
               (z['du'] is not None and z['du'] < opn, '（开账日期以前的，不算）'),
               (T(z0.get('acct')) == '', '没填账户'), (z['ai'] == 0, '账户不在【基础资料】⑦资金账户'),
               (False, '金额要填数字'),
               (num(z['inc']) is not None and num(z['exp']) is not None, '收入、支出只填一个'),
               (num(z['inc']) is None and num(z['exp']) is None, '没有金额'),
               (T(z['cat']) == '', '没选收支类别（这一行算「待查」）'), (z['ci'] == 0, '收支类别不在【基础资料】⑧收支类别'),
               (z['typ'] == 0, '这个收支类别的类型不对（【基础资料】⑧收支类别）'),
               (z['typ'] in (T_RCV, T_RB) and T(z0.get('cus')) == '', '收运费、支付回扣要填客户'),
               (T(z0.get('cus')) != '' and z['cus_i'] == 0, '客户不在【基础资料】⑥往来单位（名称要一字不差）'),
               (z['typ'] == T_PAY and T(z0.get('sup')) == '', '付欠款要填付给谁（供应商／收款单位）'),
               (z['typ'] == T_WL and T(z0.get('cus')) != '', '往来、备用金拨入的单位填在「供应商／收款单位」那一栏'),
               (T(z0.get('sup')) != '' and z['sup_i'] == 0, '供应商／收款单位不在【基础资料】⑥往来单位'),
               (z['typ'] == T_DRV and T(z0.get('drv')) == '', '司机预支、发工资、司机还款要填司机'),
               (T(z0.get('drv')) != '' and di == 0, '司机不在【基础资料】④驾驶员'),
               (z['typ'] == T_TR and (z['oi'] == 0 or z['oi'] == z['ai']), '内部转账要选对方账户（不能跟账户一样）'),
               (z['typ'] != T_TR and T(z0.get('opp')) != '', '只有内部转账才填对方账户'),
               (T(z0.get('plate')) != '' and z['pi'] == 0, '车牌号不在【基础资料】③车辆'),
               (T(z['co']) != '' and z['co_i'] == 0, '公司不在【基础资料】②公司'),
               (z['typ'] == T_DRV and N(z['exp']) > 0 and di > 0 and z['r'] == Dd[di]['last'] and Dd[di]['warn'] == '超过额度',
                '注意：这个司机的欠款已经超过额度（看【基础资料】④驾驶员）'),
               (z['typ'] == T_DRV and N(z['exp']) > 0 and di > 0 and z['r'] == Dd[di]['last'] and Dd[di]['warn'] == '接近额度',
                '注意：这个司机的欠款接近额度（看【基础资料】④驾驶员）'),
               (z['typ'] == T_EXP and T(z0.get('plate')) == '' and 4 <= z['pl'] <= 14, '（没填车牌：算公共的车辆费用，不分到车）')]
        z['tip'] = '' if not z['ok'] else next((msg for cnd, msg in lst if cnd), '')
    for g in G:
        s0 = g['src']
        mv = s0.get('month')
        bad_num = any(T(g.get(k)) != '' and num(g.get(k)) is None for k in ('adv', 'fee', 'sadv', 'n', 'bonus', 'ded', 'base', 'tax'))
        st, en = g['start'], g['end']
        lst = [(T(mv) != '' and not isinstance(mv, dt.datetime), '工资月份要填日期（那个月任何一天都可以）'),
               (not isinstance(mv, dt.datetime), '没填工资月份'), (T(s0.get('drv')) == '', '没填驾驶员'),
               (g['di'] == 0, '驾驶员不在【基础资料】④驾驶员'), (g['first'] == 0, '同一个司机同一个月上面已经有一行（只认上面那一行）'),
               (g['gm'] == 0, '（月份在开账以前或开账 60 个月以后，不算）'),
               ((T(st) != '' and not isinstance(st, dt.date)) or (T(en) != '' and not isinstance(en, dt.date)), '起始、截止日期要填日期'),
               (isinstance(st, dt.date) and isinstance(en, dt.date) and st > en, '起始日期比截止日期晚'),
               (bad_num, '金额、趟数要填数字'),
               (abs(N(g['netw']) - N(g['book'])) > 1, '注意：实发工资跟帐上还欠他的不一样（以前月份的工资、预支没对上，或单据没记全）')]
        g['tip'] = '' if not g['ok'] else next((msg for cnd, msg in lst if cnd), '')
    # ============================================================ reports
    year, month = view['home']['B'], view['home']['D']
    sel = year * 100 + month
    cof = view['home'].get('F')
    cosel = conames.index(cof) + 1 if cof else 0
    coin = lambda c: cosel == 0 or c == cosel
    months = [year * 100 + k for k in range(1, 13)]

    def line(l, lo, hi):
        inr = lambda v: lo <= v <= hi and v > 0
        if l == 1:
            return sum(N(y['amt']) for y in Y if inr(y['ym']) and coin(y['co_i']))
        zline = sum(z['net'] for z in Z if z['pl'] == l and inr(z['ym']) and coin(z['co_i']))
        if l == 2:
            return zline
        v = -zline
        if l == 3:
            v += sum(y['hs'] for y in Y if inr(y['ym']) and coin(y['co_i']))
            if cosel == 0:
                v += sum(g['nodrv'] for g in grid.values() if inr(g['mk']))
        if l == 12:
            v += sum(N(y['rb']) for y in Y if inr(y['ym']) and coin(y['co_i']))
        for k, ln in FY_PL.items():
            if ln == l:
                v += sum(f[k] for f in F if inr(f['ym']) and coin(f['co_i']))
        return v
    LRm = {}
    for k in range(13):
        lo, hi = (months[k], months[k]) if k < 12 else (months[0], months[11])
        vals = {l: line(l, lo, hi) for l in range(1, len(PL) + 1)}
        inc = vals[1] + vals[2]
        cost = sum(vals[l] for l in PL_COST)
        gp = inc - cost
        adm = sum(vals[l] for l in PL_ADMIN)
        pr = gp - adm
        tax = xr(max(pr, 0) * S['cit'])
        LRm[k] = dict(vals=vals, inc=inc, cost=cost, gp=gp, adm=adm, pr=pr, tax=tax, net=pr - tax)
    E['LR'] = LRm
    # NR (years from the 开账 year)
    NRm = {}
    for j in range(10):
        yy = opn.year + j
        vals = {l: line(l, yy * 100 + 1, yy * 100 + 12) for l in range(1, len(PL) + 1)}
        inc = vals[1] + vals[2]
        cost = sum(vals[l] for l in PL_COST)
        adm = sum(vals[l] for l in PL_ADMIN)
        pr = inc - cost - adm
        tax = xr(max(pr, 0) * S['cit'])
        NRm[j] = dict(year=yy, vals=vals, inc=inc, cost=cost, gp=inc - cost, adm=adm, pr=pr, tax=tax, net=pr - tax)
    E['NR'] = NRm
    # vehicles (单车) for the selected month and the 12-month grid
    def vstats(i, ymk):
        ys_ = [y for y in Y if y['pi'] == i and y['ym'] == ymk and coin(y['co_i'])]
        fs = [f for f in F if f['pi'] == i and f['ym'] == ymk and coin(f['co_i'])]
        zs = [z for z in Z if z['pi'] == i and z['ym'] == ymk and coin(z['co_i'])]
        zl = lambda lo, hi: sum(z['net'] for z in zs if lo <= z['pl'] <= hi)
        st = dict(n=len(ys_), qty=sum(N(y['qty']) for y in ys_), amt=sum(N(y['amt']) for y in ys_),
                  rb=sum(N(y['rb']) for y in ys_) - zl(12, 12),
                  wage=sum(y['hs'] for y in Y if y['pi'] == i and y['ym'] == ymk and coin(y['co_i'])) - zl(3, 3),
                  fuel=sum(f['fuel'] for f in fs) - zl(4, 4), toll=sum(f['weigh'] + f['toll'] for f in fs) - zl(5, 5),
                  rep=sum(f['repair'] for f in fs) - zl(6, 6),
                  oth=sum(N(f['total']) - f['fuel'] - f['weigh'] - f['toll'] - f['repair'] for f in fs) - zl(7, 11) - zl(13, 14))
        if i == 0 and cosel == 0:
            st['wage'] += sum(g['nodrv'] for g in grid.values() if g['mk'] == ymk)
        st['cost'] = st['rb'] + st['wage'] + st['fuel'] + st['toll'] + st['rep'] + st['oth']
        st['gp'] = st['amt'] - st['cost']
        firsts = sorted(y['key'] for y in ys_ if y['key'] and y['drv_i'])      # the first trip whose driver is in ④
        st['drv'] = ''
        if firsts:
            y0 = [y for y in ys_ if y['key'] == firsts[0]][0]
            st['drv'] = T(drv[y0['drv_i']][0])
        return st
    V = {}
    for i, v in veh.items():
        st = vstats(i, sel)
        st.update(vn=T(v[0]), vco=T(v[1]), vt=T(v[2]))
        st['flag'] = 1 if (st['n'] > 0 or abs(st['amt']) + abs(st['cost']) > 0.005) else 0
        st['g'] = [vstats(i, mk)['gp'] for mk in months]
        st['ng'] = [vstats(i, mk)['n'] for mk in months]
        st['flag12'] = 1 if sum(abs(x) for x in st['g']) + sum(st['ng']) > 0.005 else 0
        V[i] = st
    E['V'] = V
    E['V0'] = vstats(0, sel)
    # drivers (司机工资汇总) for the selected salary month: everything from the 工资计算 grid
    mo_sel = (year - opn.year) * 12 + month - opn.month
    DK = ('label', 'mode', 's_adv', 's_fee', 's_left', 's_sadv', 's_n', 's_tripw', 's_bonus', 's_ded', 's_base', 's_due', 'tax', 's_netw',
          'note', 'wage', 'b0', 'b1')
    DG = {}
    for i, d in drv.items():
        g = grid[(i, mo_sel)] if (0 <= mo_sel < NM and T(d[0])) else None
        v = {k: (g[k] if g else ('' if k in ('label', 'note') else 0)) for k in DK}
        lim = Dd[i]['lim']
        b1 = v['b1']
        warn = '' if lim == '' else ('超过额度' if b1 > lim else ('接近额度' if S['warn'] > 0 and b1 >= lim * S['warn'] else ''))
        flag = 1 if T(d[0]) and (v['mode'] == 1 or v['s_n'] != 0 or abs(v['s_adv']) + abs(v['s_fee']) + abs(v['s_sadv']) + abs(v['wage'])
                                  + abs(v['b0']) + abs(v['b1']) > 0.005) else 0
        DG[i] = dict(name=T(d[0]), v=v, lim=lim, warn=warn, flag=flag)
    E['DG'] = DG
    # 司机工资年度汇总: salary months shown = 开账 .. the salary month of the last record (参照日 − 截止日), in the selected year
    dus = [x['du'] for x in Y + F + Z if x['du']]
    ref = max(dus) if dus else dt.date.today()
    refm = max(ym_of(opn), ym_of(ref - dt.timedelta(days=cut)))
    first_m = 1 if year > opn.year else (opn.month if year == opn.year else 13)
    last_m = 12 if year < refm // 100 else (refm % 100 if year == refm // 100 else 0)
    GK = ('s_adv', 's_fee', 's_left', 's_sadv', 's_n', 's_tripw', 's_bonus', 's_ded', 's_base', 's_due', 'tax', 's_netw', 'b1')
    GN = {}
    for i, d in drv.items():
        v = {k: [] for k in GK}
        for k in range(1, 13):
            mo = (year - opn.year) * 12 + k - opn.month
            g = grid[(i, mo)] if (0 <= mo < NM and T(d[0])) else None
            for key in GK:
                v[key].append(g[key] if g else 0)
        flag = 1 if T(d[0]) and sum(abs(x) for key in GK for x in v[key]) > 0.005 else 0
        GN[i] = dict(name=T(d[0]), v=v, flag=flag)
    E['GN'] = GN
    E['GN_months'] = (first_m, last_m)
    # 资金台帐 row 2: the account(s) you can see and their balance
    hid = zj_hidden(view, data)
    okz = [z for z in Z if z['ok']]
    vis = [z for z in okz if z['r'] not in hid]
    nofilter = len(vis) == len(okz)
    sel_acc, mixed = [], False
    for i, a in acc.items():
        if not T(a[0]):
            continue
        nv = sum(1 for z in vis if z['ai'] == i)
        na = sum(1 for z in okz if z['ai'] == i)
        if nofilter or nv > 0:
            sel_acc.append(i)
        if nv > 0 and nv < na:
            mixed = True
    cut = ZJ1 + 1 if (nofilter or not mixed) else max([z['r'] for z in vis] or [0])
    zbal = lambda i: N(acc[i][3]) + sum(z['net'] for z in Z if z['ai'] == i and z['ym'] > 0 and z['r'] <= cut) - \
        sum(z['net'] for z in Z if z['oi'] == i and z['ym'] > 0 and z['r'] <= cut)
    E['ZJ2'] = dict(D='全部账户' if nofilter else ('' if not sel_acc else (T(acc[sel_acc[0]][0]) if len(sel_acc) == 1 else
                                                                             f'{len(sel_acc)}个账户')),
                    G='' if not sel_acc else sum(zbal(i) for i in sel_acc))
    E['plists'] = ([T(p[0]) for i, p in sorted(par.items()) if T(p[0]) and T(p[1]) == '客户'],
                   [T(p[0]) for i, p in sorted(par.items()) if T(p[0]) and T(p[1]) != '客户'])
    # customers (运费结算表)
    yk0 = year * 100 + 1
    JB = {}
    for i, p in par.items():
        ysc = [y for y in Y if y['cus_i'] == i and coin(y['co_i'])]
        zsc = [z for z in Z if z['cus_i'] == i and coin(z['co_i'])]
        m0 = (N(p[2]) if cosel == 0 else 0) + sum(N(y['amt']) for y in ysc if 0 < y['ym'] < sel) - \
            sum(z['net'] for z in zsc if z['typ'] == T_RCV and 0 < z['ym'] < sel)
        d_ = dict(name=T(p[0]), m0=m0, n=sum(1 for y in ysc if y['ym'] == sel), qty=sum(N(y['qty']) for y in ysc if y['ym'] == sel),
                  amt=sum(N(y['amt']) for y in ysc if y['ym'] == sel),
                  rcv=sum(z['net'] for z in zsc if z['typ'] == T_RCV and z['ym'] == sel),
                  yamt=sum(N(y['amt']) for y in ysc if yk0 <= y['ym'] <= sel),
                  yrcv=sum(z['net'] for z in zsc if z['typ'] == T_RCV and yk0 <= z['ym'] <= sel),
                  rb=sum(N(y['rb']) for y in ysc if y['ym'] == sel),
                  rbpaid=-sum(z['net'] for z in zsc if z['typ'] == T_RB and z['ym'] == sel),
                  rbo=(N(p[4]) if cosel == 0 else 0) + sum(N(y['rb']) for y in ysc if 0 < y['ym'] <= sel) +
                  sum(z['net'] for z in zsc if z['typ'] == T_RB and 0 < z['ym'] <= sel))
        d_['m1'] = d_['m0'] + d_['amt'] - d_['rcv']
        d_['flag'] = 1 if (d_['n'] > 0 or sum(abs(d_[k]) for k in ('m0', 'amt', 'rcv', 'yamt', 'yrcv', 'rb', 'rbpaid', 'rbo')) > 0.005) else 0
        JB[i] = d_
    E['JB'] = JB
    # YH (月度汇总)
    YHm = {}
    vn_by_m = {mk: sum(1 for i in veh if vstats(i, mk)['n'] > 0) for mk in months}
    for k, mk in enumerate(months):
        lr = LRm[k]
        YHm[k] = dict(n=sum(1 for y in Y if y['ym'] == mk and coin(y['co_i'])), qty=sum(N(y['qty']) for y in Y if y['ym'] == mk and coin(y['co_i'])),
                      amt=lr['vals'][1], oth=lr['vals'][2], wage=lr['vals'][3],
                      fyt=sum(N(f['total']) for f in F if f['ym'] == mk and coin(f['co_i'])),
                      zv=-sum(z['net'] for z in Z if 4 <= z['pl'] <= 14 and z['pl'] != 12 and z['ym'] == mk and coin(z['co_i'])),
                      rb=lr['vals'][12], cost=lr['cost'], gp=lr['gp'], adm=lr['adm'], pr=lr['pr'],
                      rcv=sum(z['net'] for z in Z if z['typ'] == T_RCV and z['ym'] == mk and coin(z['co_i'])),
                      ar=(sum(N(p[2]) for p in par.values()) if cosel == 0 else 0) +
                      sum(N(y['amt']) for y in Y if 0 < y['ym'] <= mk and coin(y['co_i'])) -
                      sum(z['net'] for z in Z if z['typ'] == T_RCV and 0 < z['ym'] <= mk and coin(z['co_i'])),
                      veh=vn_by_m[mk])
    E['YH'] = YHm
    E['veh_year'] = sum(1 for i in veh if any(vstats(i, mk)['n'] > 0 for mk in months))
    # ---- 运费结算单
    j = view['jsd']
    cname = j.get('H2')
    csel = (pnames.index(T(cname)) + 1 if T(cname) in pnames else -1) if T(cname) else 0
    jco = j.get('Q4')
    jcos = (conames.index(T(jco)) + 1 if T(jco) in conames else -1) if T(jco) else 0
    jp = j.get('Q3')
    jps = (vplates.index(T(jp)) + 1 if T(jp) in vplates else -1) if T(jp) else 0
    st_ = j['B2'].date() if 'B2' in j else dt.date(year, month, 1)
    en_ = j['E2'].date() if 'E2' in j else (dt.date(year + (month == 12), month % 12 + 1, 1) - dt.timedelta(days=1))
    jf = lambda y: ((csel == 0 or y['cus_i'] == csel) and (jcos == 0 or y['co_i'] == jcos) and (jps == 0 or y['pi'] == jps)
                    and y['du'] and st_ <= y['du'] <= en_)
    lines = sorted([y for y in Y if y['ym'] > 0 and num(y['amt']) is not None and jf(y)], key=lambda y: y['key'])
    miss = sum(1 for y in Y if y['ym'] > 0 and num(y['amt']) is None and jf(y))
    yjf = lambda y: ((csel == 0 or y['cus_i'] == csel) and (jcos == 0 or y['co_i'] == jcos) and (jps == 0 or y['pi'] == jps))
    zjf = lambda z: ((csel == 0 or z['cus_i'] == csel) and (jcos == 0 or z['co_i'] == jcos))
    ar0 = 0 if (jps > 0 or jcos > 0) else (N(par[csel][2]) if csel > 0 else (sum(N(p[2]) for p in par.values()) if csel == 0 else 0))
    opening = ar0 + sum(N(y['amt']) for y in Y if y['ym'] > 0 and y['du'] < st_ and yjf(y)) - \
        (0 if jps > 0 else sum(z['net'] for z in Z if z['typ'] == T_RCV and z['ym'] > 0 and z['du'] < st_ and zjf(z)))
    period = sum(N(y['amt']) for y in Y if y['ym'] > 0 and st_ <= y['du'] <= en_ and yjf(y))
    got_ = 0 if jps > 0 else sum(z['net'] for z in Z if z['typ'] == T_RCV and z['ym'] > 0 and st_ <= z['du'] <= en_ and zjf(z))
    carrier = ''
    if jcos > 0:
        cof_ = m['companies'][jcos - 1]
        carrier = T(cof_[1]) or T(cof_[0])
    elif lines:
        c_ = next((ln['co_i'] for ln in lines if ln['co_i']), 0)          # the first listed trip whose company is in ②
        if c_:
            cof_ = m['companies'][c_ - 1]
            carrier = T(cof_[1]) or T(cof_[0])
    E['JSD'] = dict(lines=lines[:150], total=len(lines), miss=miss, opening=opening, period=period, got=got_,
                    owe=opening + period - got_, carrier=carrier, cname=T(cname), jps=jps, h3=N(j.get('Q5')), j3=N(j.get('Q6')))
    # ---- 应付对账单
    yv = view['yfd']
    sname = yv.get('B2')
    slist = [i for i, p in par.items() if T(p[0]) and T(p[1]) != '客户']
    ssel = (pnames.index(T(sname)) + 1 if T(sname) in pnames else -1) if T(sname) else (slist[0] if slist else 0)
    ys_ = yv['E2'].date() if 'E2' in yv else dt.date(year, month, 1)
    ye_ = yv['G2'].date() if 'G2' in yv else (dt.date(year + (month == 12), month % 12 + 1, 1) - dt.timedelta(days=1))
    serial = lambda d: d.toordinal() - dt.date(1899, 12, 30).toordinal()
    yl = []
    if ssel > 0:
        for f in F:
            if f['ym'] > 0 and f['payee_i'] == ssel and N(f['unpaid']) != 0 and ys_ <= f['du'] <= ye_:
                yl.append((serial(f['du']) * 100000 + f['r'], 'f', f))
        for z in Z:
            if z['ym'] > 0 and z['sup_i'] == ssel and z['typ'] == T_PAY and ys_ <= z['du'] <= ye_:
                yl.append((serial(z['du']) * 100000 + 50000 + z['r'], 'z', z))
    yl.sort(key=lambda x: x[0])
    yop = 0
    if ssel > 0:
        yop = N(par[ssel][3]) + sum(N(f['unpaid']) for f in F if f['payee_i'] == ssel and f['ym'] > 0 and f['du'] < ys_) + \
            sum(z['net'] for z in Z if z['sup_i'] == ssel and z['typ'] == T_PAY and z['ym'] > 0 and z['du'] < ys_)
    E['YFD'] = dict(lines=yl[:200], opening=yop, ssel=ssel, start=ys_, end=ye_)
    return E


# ============================================================================== checks
def check_entry(wb, E, tag):
    ys, fy, zj, gz, jc, gj = wb[YS], wb[FY], wb[ZJ], wb[GZB], wb[JC], wb[GJ]
    for y in E['Y']:
        r = y['r']
        for k in ('driver', 'price', 'basis', 'amt', 'wage', 'rbr', 'rb', 'co', 'got', 'due', 'tip', 'ym', 'route_i', 'gm', 'sn', 'rn'):
            want = y['ri'] if k == 'route_i' else y.get(k)
            if k in ('sn', 'rn') and want == '':
                want = None
            got = ys[f'{YSc[k]}{r}'].value
            if k == 'basis' and want == '':
                want = None
            ok(same(got, want), f'{tag} 运费明细{r} {k}', got, want)
    for f in E['F']:
        r = f['r']
        for k in ('plate', 'co', 'total', 'reimb', 'tip', 'ym'):
            want = f[k]
            got = fy[f'{FYc[k]}{r}'].value
            ok(same(got, want), f'{tag} 司机费用{r} {k}', got, want)
    for z in E['Z']:
        r = z['r']
        for k in ('bal', 'cat', 'co', 'tip', 'typ', 'pl', 'net'):
            got = zj[f'{ZJc[k]}{r}'].value
            ok(same(got, z[k]), f'{tag} 资金台帐{r} {k}', got, z[k])
    for g in E['G']:
        r = g['r']
        for k in ('seq', 'adv', 'fee', 'left', 'sadv', 'n', 'bonus', 'base', 'due', 'netw', 'wage', 'book', 'start', 'end', 'tip'):
            want = g[k]
            if k in g['typed'] and not (isinstance(g['src'].get(k), str) and g['src'][k].startswith('=')):
                continue                       # typed over the default: the cell holds what was typed
            got = gz[f'{GZc[k]}{r}'].value
            ok(same(got, want), f'{tag} 工资子表{r} {k}', got, want)
    gk_cols = ('sub', 'mode', 'label', 'n', 'tripw', 'amt', 'adv', 'pay', 'fee', 'wage', 'tax', 'netw', 'b0', 'b1', 's_adv', 's_fee',
               's_left', 's_sadv', 's_n', 's_tripw', 's_bonus', 's_ded', 's_base', 's_due', 's_netw', 'note', 'share', 'nodrv',
               'start', 'end')
    for (i, j), g in E['grid'].items():
        if not g['name']:
            continue
        r = GJ0 + (i - 1) * NM + j
        for k in gk_cols:
            got = gj[f'{GJc[k]}{r}'].value
            ok(same(got, g[k]), f'{tag} 工资计算 {g["name"]} {g["mk"]} {k}', got, g[k])
    for i, d in E['Dd'].items():
        x = DR0 + i - 1
        for k in ('owe', 'warn', 'adv', 'reimb', 'netw'):
            got = jc[f'{DRc[k]}{x}'].value
            ok(same(got, d[k]), f'{tag} 驾驶员{i} {k}', got, d[k])
    for i, p in E['P'].items():
        x = DW0 + i - 1
        for k in ('ar', 'ap', 'rbp', 'ow'):
            got = jc[f'{DWc[k]}{x}'].value
            ok(same(got, p[k]), f'{tag} 往来单位{i} {k}', got, p[k])
    for i, a in E['A'].items():
        got = jc[f'{ZHc["now"]}{ZH0 + i - 1}'].value
        ok(same(got, a), f'{tag} 账户{i} 余额', got, a)
    # dropdown lists (基础资料, hidden): customers, then everything that isn't a customer
    for key, lst in zip(('cus_list', 'sup_list'), E['plists']):
        for k in range(DW1 - DW0 + 1):
            w = lst[k] if k < len(lst) else ''
            got = jc[f'{JHc[key]}{DW0 + k}'].value
            ok(same(got, w), f'{tag} 下拉清单 {key} {k + 1}', got, w)


def check_reports(wb, E, tag, view):
    rows = reportwl.ROWS
    zj = wb[ZJ]
    for c, k in ((ZJc['acct'], 'D'), (ZJc['bal'], 'G')):
        got = zj[f'{c}2'].value
        ok(same(got, E['ZJ2'][k]), f'{tag} 资金台帐第2行 {k}', got, E['ZJ2'][k])
    lr = rows['lr']
    ws = wb[LR]
    labels = [lab for lab, kind, pay in reportwl.LR_ROWS]
    for k in range(13):
        c = chr(66 + k)
        m = E['LR'][k]
        for lab, kind, pay in reportwl.LR_ROWS:
            x = lr[lab]
            got = ws[f'{c}{x}'].value
            if kind == 'line':
                want = m['vals'][pay]
            elif kind == 'sum':
                want = m['inc']
            elif kind == 'sumlines':
                want = m['cost'] if pay == PL_COST else m['adm']
            elif kind == 'gp':
                want = m['gp']
            elif kind == 'profit':
                want = m['pr']
            elif kind == 'tax':
                want = m['tax']
            elif kind == 'net':
                want = m['net']
            elif kind == 'gpr':
                want = '' if m['inc'] == 0 else m['gp'] / m['inc']
            elif kind == 'npr':
                want = '' if m['inc'] == 0 else m['net'] / m['inc']
            else:
                continue
            ok(same(got, want), f'{tag} 月度利润表 {lab} {k + 1}', got, want)
    # 年度利润表
    ws = wb[NR]
    col = rows['nr']['col']
    for j, n_ in E['NR'].items():
        x = rows['nr']['row0'] + j
        want = {'年份': n_['year'], '营业收入': n_['inc'], '其中：运费收入': n_['vals'][1], '其他收入': n_['vals'][2],
                '营业成本合计': n_['cost'], '毛利': n_['gp'], '期间费用': n_['adm'], '利润总额': n_['pr'], '所得税费用（估算）': n_['tax'],
                '净利润': n_['net']}
        for i in PL_COST:
            want[PL[i - 1]] = n_['vals'][i]
        for h, w in want.items():
            got = ws[f'{col[h]}{x}'].value
            ok(same(got, w), f'{tag} 年度利润表 {n_["year"]} {h}', got, w)
    # 月度汇总
    ws = wb[YH]
    for k in range(12):
        x = rows['yh']['m0'] + k
        h = E['YH'][k]
        for c, key in zip('BCDEFGHIJKLMNOP', ['n', 'qty', 'amt', 'oth', 'wage', 'fyt', 'zv', 'rb', 'cost', 'gp', 'adm', 'pr', 'rcv', 'ar', 'veh']):
            got = ws[f'{c}{x}'].value
            ok(same(got, h[key]), f'{tag} 月度汇总 {k + 1}月 {key}', got, h[key])
        q = '' if h['veh'] == 0 else h['gp'] / h['veh']
        ok(same(ws[f'Q{x}'].value, q), f'{tag} 月度汇总 {k + 1}月 单车平均', ws[f'Q{x}'].value, q)
    ok(same(ws[f'P{rows["yh"]["tot"]}'].value, E['veh_year']), f'{tag} 月度汇总 全年出车车辆', ws[f'P{rows["yh"]["tot"]}'].value, E['veh_year'])
    # 运费结算表
    ws = wb[JSB]
    listed = [d for i, d in sorted(E['JB'].items()) if d['flag']]
    x0 = rows['jsb']['list0']
    keys = ['name', 'm0', 'n', 'qty', 'amt', 'rcv', 'm1', 'yamt', 'yrcv', 'rb', 'rbpaid', 'rbo']
    for k, d in enumerate(listed):
        for c, key in zip('BCDEFGHIJKLM', keys):
            got = ws[f'{c}{x0 + k}'].value
            ok(same(got, d[key]), f'{tag} 运费结算表 {d["name"]} {key}', got, d[key])
    ok(same(ws[f'B{x0 + len(listed)}'].value, ''), f'{tag} 运费结算表 行数', ws[f'B{x0 + len(listed)}'].value, '')
    for c, key in zip('CDEFGHIJKLM', keys[1:]):
        want = sum(d[key] for d in listed)
        ok(same(ws[f'{c}{rows["jsb"]["tot"]}'].value, want), f'{tag} 运费结算表 合计 {key}', ws[f'{c}{rows["jsb"]["tot"]}'].value, want)
    # 单车月度汇总
    ws = wb[DC]
    listed = [v for i, v in sorted(E['V'].items()) if v['flag']]
    x0 = rows['dc']['list0']
    keys = [('B', 'vn'), ('C', 'vco'), ('D', 'vt'), ('E', 'drv'), ('F', 'n'), ('G', 'qty'), ('H', 'amt'), ('I', 'rb'), ('J', 'wage'),
            ('K', 'fuel'), ('L', 'toll'), ('M', 'rep'), ('N', 'oth'), ('O', 'cost'), ('P', 'gp')]
    for k, v in enumerate(listed):
        for c, key in keys:
            got = ws[f'{c}{x0 + k}'].value
            ok(same(got, v[key]), f'{tag} 单车 {v["vn"]} {key}', got, v[key])
    xo = rows['dc']['other']
    for c, key in keys[4:]:
        got = ws[f'{c}{xo}'].value
        ok(same(got, E['V0'][key]), f'{tag} 单车 其他 {key}', got, E['V0'][key])
        want = sum(v[key] for v in listed) + E['V0'][key]
        ok(same(ws[f'{c}6'].value, want), f'{tag} 单车 合计 {key}', ws[f'{c}6'].value, want)
    lrm = E['LR'][view['home']['D'] - 1]
    ok(abs(N(ws['P6'].value) - (lrm['vals'][1] - lrm['cost'])) < EPS, f'{tag} 单车毛利合计＝利润表运费－营业成本', ws['P6'].value,
       lrm['vals'][1] - lrm['cost'])
    g12 = [v for i, v in sorted(E['V'].items()) if v['flag12']]
    g0 = rows['dc']['grid0']
    for k, v in enumerate(g12):
        ok(same(ws[f'B{g0 + k}'].value, v['vn']), f'{tag} 单车全年 车牌{k}', ws[f'B{g0 + k}'].value, v['vn'])
        for mi in range(12):
            got = ws.cell(g0 + k, 3 + mi).value
            ok(same(got, v['g'][mi]), f'{tag} 单车全年 {v["vn"]} {mi + 1}月', got, v['g'][mi])
    # 司机工资汇总
    ws = wb[GZH]
    listed = [d for i, d in sorted(E['DG'].items()) if d['flag']]
    x0 = rows['gz']['list0']
    keys = dict(rows['gz']['cols'])
    sums = defaultdict(float)
    for k, d in enumerate(listed):
        v = d['v']
        want = {'A': k + 1, 'B': d['name'], 'R': d['lim'], 'S': d['warn']}
        for c, key in keys.items():
            if key.startswith('d_'):
                want[c] = v[key[2:]]
        for c, w in want.items():
            got = ws[f'{c}{x0 + k}'].value
            ok(same(got, w), f'{tag} 司机工资 {d["name"]} {c}', got, w)
            if isinstance(w, (int, float)) and c not in ('A', 'R'):
                sums[c] += w
    ok(same(ws[f'B{x0 + len(listed)}'].value, ''), f'{tag} 司机工资 行数', ws[f'B{x0 + len(listed)}'].value, '')
    for c in 'DEFGHIJKLMNOQ':
        got = ws[f'{c}{rows["gz"]["tot"]}'].value
        ok(same(got, sums[c]), f'{tag} 司机工资 合计 {c}', got, sums[c])
    # 司机工资年度汇总
    ws = wb[GZN]
    gn = rows['gn']
    fm, lm = E['GN_months']
    shown = lambda k: fm <= k <= lm
    listed = [d for i, d in sorted(E['GN'].items()) if d['flag']]

    def gn_rows(x0, name, vals, tag2):
        if name is not None:
            ok(same(ws[f'A{x0}'].value, name), f'{tag} 年度 {tag2} 名字', ws[f'A{x0}'].value, name)
        for j, key in enumerate(gn['items']):
            x = x0 + j
            disp = []
            for k in range(1, 13):
                w = vals[key][k - 1] if shown(k) else ''
                disp.append(w)
                got = ws.cell(x, 2 + k).value
                ok(same(got, w), f'{tag} 年度 {tag2} {key} {k}月', got, w)
            if key == 'b1':
                w = disp[min(12, lm) - 1] if lm >= fm else ''
            else:
                w = sum(N(z) for z in disp)
            got = ws[f'O{x}'].value
            ok(same(got, w), f'{tag} 年度 {tag2} {key} 全年', got, w)
    tot = {key: [sum(d['v'][key][k] for d in E['GN'].values()) for k in range(12)] for key in gn['items']}
    gn_rows(gn['tot0'], '合计', tot, '合计')
    for k, d in enumerate(listed):
        gn_rows(gn['grid0'] + k * gn['nb'], d['name'], d['v'], d['name'])
    x = gn['grid0'] + len(listed) * gn['nb']
    ok(same(ws[f'A{x}'].value, ''), f'{tag} 年度 列完以后空白', ws[f'A{x}'].value, '')
    # 运费结算单
    ws = wb[JSD]
    J = E['JSD']
    n = len(J['lines'])
    for k, y in enumerate(J['lines']):
        x = 7 + k
        want = [y['du'], T(y['plate']), T(y['cus']), T(y['src']), T(y['dst']), T(y['goods']),
                y['sn'] if num(y['sn']) is not None else '', y['rn'] if num(y['rn']) is not None else '',
                y['price'] if num(y['price']) is not None else '', y['amt']]
        for c, w in zip('ABCDEFGHIJ', want):
            got = ws[f'{c}{x}'].value
            ok(same(got, w), f'{tag} 结算单 第{k + 1}条 {c}', got, w)
    xt = 7 + n
    tj = sum(y['amt'] for y in J['lines'])
    tg, th = sum(N(y['sn']) for y in J['lines']), sum(N(y['rn']) for y in J['lines'])
    sign_d = '日期：' + '\u3000' * 6
    want = {f'C{xt}': f'合计（共{n}条）', f'G{xt}': tg, f'H{xt}': th, f'J{xt}': tj,
            f'A{xt + 2}': '运费合计（大写）', f'C{xt + 2}': cn_upper(tj),
            f'A{xt + 4}': '期初累计欠款', f'C{xt + 4}': J['opening'], f'D{xt + 4}': '本期收款金额',
            f'F{xt + 4}': '' if J['jps'] > 0 else J['got'], f'H{xt + 4}': '累计欠款金额', f'J{xt + 4}': J['owe'],
            f'A{xt + 5}': '上期开票金额', f'C{xt + 5}': J['h3'], f'D{xt + 5}': '本期开票金额', f'F{xt + 5}': J['j3'],
            f'H{xt + 5}': '累计开票金额', f'J{xt + 5}': J['h3'] + J['j3'],
            f'A{xt + 7}': '托运单位（签章）：', f'F{xt + 7}': '承运单位（签章）：', f'A{xt + 8}': sign_d, f'F{xt + 8}': sign_d,
            f'A{xt + 9}': '', f'C{xt + 9}': '', f'J{xt + 9}': '', f'A{xt + 1}': '', f'C{xt + 3}': '',
            'B4': J['cname'] or '全部客户', 'B5': J['carrier'],
            'P9': f'明细共{J["total"]}条' + ('：只列了前150条，请缩短日期范围分批结算' if J['total'] > 150 else ''),
            'P10': f'另有{J["miss"]}趟没有运费单价（没列出来），先在录入本【运费明细】补上' if J['miss'] else '',
            'P11': '按车牌选的：期初累计欠款、本期收款不分车，没算' if J['jps'] > 0 else ''}
    for ref, w in want.items():
        got = ws[ref].value
        ok(same(got, w), f'{tag} 结算单 {ref}', got, w)
    # 应付对账单
    ws = wb[YFD]
    Y_ = E['YFD']
    ok(same(ws['H5'].value, Y_['opening']), f'{tag} 应付 期初', ws['H5'].value, Y_['opening'])
    bal = Y_['opening']
    for k, (key, kind, row) in enumerate(Y_['lines']):
        x = 6 + k
        if kind == 'f':
            up, pay, d = N(row['unpaid']), 0, row['du']
        else:
            up, pay, d = 0, -row['net'], row['du']
        bal += up - pay
        for c, w in (('A', d), ('E', up or ''), ('F', pay or ''), ('H', bal)):
            got = ws[f'{c}{x}'].value
            ok(same(got, w), f'{tag} 应付 第{k + 1}条 {c}', got, w)
    xt = 6 + len(Y_['lines'])
    ok(same(ws[f'A{xt}'].value, '本期合计'), f'{tag} 应付 合计行', ws[f'A{xt}'].value, '本期合计')
    ok(same(ws[f'H{xt + 1}'].value, bal), f'{tag} 应付 期末', ws[f'H{xt + 1}'].value, bal)
    ok(same(ws[f'B{xt + 2}'].value, cn_upper(bal)), f'{tag} 应付 大写', ws[f'B{xt + 2}'].value, cn_upper(bal))
    # 首页
    ws = wb[HOME]
    hk = rows['home_kpi']
    k = view['home']['D'] - 1
    m = E['LR'][k]
    ytd = lambda f: sum(f(E['LR'][i]) for i in range(k + 1))
    want = {'趟数': (E['YH'][k]['n'], sum(E['YH'][i]['n'] for i in range(k + 1))),
            '运费收入': (m['vals'][1], ytd(lambda z: z['vals'][1])), '司机工资': (m['vals'][3], ytd(lambda z: z['vals'][3])),
            '营业成本合计': (m['cost'], ytd(lambda z: z['cost'])), '利润总额': (m['pr'], ytd(lambda z: z['pr'])),
            '净利润（所得税估算后）': (m['net'], ytd(lambda z: z['net']))}
    for lab, (a, b) in want.items():
        ok(same(ws[f'B{hk[lab]}'].value, a), f'{tag} 首页 本月 {lab}', ws[f'B{hk[lab]}'].value, a)
        ok(same(ws[f'C{hk[lab]}'].value, b), f'{tag} 首页 本年 {lab}', ws[f'C{hk[lab]}'].value, b)
    x = rows['home']['ar0']
    for j, w in enumerate([sum(p['ar'] for p in E['P'].values()), sum(p['rbp'] for p in E['P'].values()),
                           sum(p['ap'] for p in E['P'].values()), sum(p['ow'] for p in E['P'].values()),
                           sum(d['owe'] for d in E['Dd'].values() if d['owe'] > 0), -sum(d['owe'] for d in E['Dd'].values() if d['owe'] < 0)]):
        ok(same(ws[f'F{x + j}'].value, w), f'{tag} 首页 往来 {j}', ws[f'F{x + j}'].value, w)
    warned = [i for i, d in sorted(E['Dd'].items()) if d['warn']]
    a0 = rows['home']['acct0']
    for k2, i in enumerate(warned):
        ok(same(ws[f'H{a0 + k2}'].value, E['Dd'][i]['warn']), f'{tag} 首页 预警 {i}', ws[f'H{a0 + k2}'].value, E['Dd'][i]['warn'])
    for k2, (i, a) in enumerate(sorted(E['A'].items())):
        ok(same(ws[f'D{a0 + k2}'].value, a), f'{tag} 首页 账户 {i}', ws[f'D{a0 + k2}'].value, a)


def run(recalc, outdir, clean, reuse):
    data = make(clean)
    if reuse:
        from openpyxl import Workbook
        reportwl.build_report(Workbook(), ext=False)
    for n_, view in enumerate(VIEWS):
        path = os.path.join(outdir, f'_testwl_view{n_ + 1}.xlsx')
        if not reuse:
            info = buildwl.recalc_merged(path, recalc, lambda wb: fill(wb, data, view['cut']), fill_view(view, data))
            print(view['name'], 'recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '')
            ok(info.get('total_errors') == 0, f'{view["name"]} 公式错误', info.get('total_errors'), 0)
        wb = load_workbook(path, data_only=True)
        E = model(data, view)
        if n_ in (0, 1):                       # once with 截止日 blank, once with 截止日 9
            check_entry(wb, E, view['name'])
        check_reports(wb, E, view['name'], view)
        print(view['name'], dict(CHECKS))
    return data


if __name__ == '__main__':
    recalc, outdir = sys.argv[1], sys.argv[2]
    flags = set(sys.argv[3:])
    os.makedirs(outdir, exist_ok=True)
    data = run(recalc, outdir, '--clean' in flags, '--reuse' in flags)
    for f in FAILS[:80]:
        print('  ✘', f)
    print(f'共 {sum(CHECKS.values())} 项：ok {CHECKS["ok"]}，不对 {CHECKS["fail"]}')
    if '--pair' in flags:
        buildwl.main(outdir, recalc, None, lambda wb: fill(wb, data, VIEWS[1]['cut']), fill_view(VIEWS[1]))
    sys.exit(1 if CHECKS['fail'] else 0)
