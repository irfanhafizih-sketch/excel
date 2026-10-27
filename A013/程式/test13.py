"""Synthetic test of A013: 开账 2025-10-01, six months of orders (default and typed prices, pick dates in the next month, plant
typed by hand, typed 配方价, products with no 配方价, 商品 and 运费 lines), money (receipts several orders at a time, refunds, plant
and supplier payments, costs, expenses, 股东, loans, transfers, rows left 待查), 配方价 (dates, duplicates), 厂商杂项, 原料采购,
客户直付厂家, 原料月末结存, plus a few rows typed wrong.
Every figure on the report book (首页, 利润表, 资产负债表, 应收 / 应付汇总, 销售汇总, 资金汇总, 费用汇总, both 结算单 line by line)
and the entry book's own columns (defaults, 厂商金额, 收款情况, running balance, 往来单位 balances, problem hints) is compared with an
independent Python model. Three looks: 首页 2025-12, 2026-03 and left empty.
usage: test13.py <recalc.py> <输出资料夹> [--reuse]
       test13.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import datetime as dt
import os
import random
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout13 import *
import presets13 as P
import report13
from rbase13 import ROWS, HOME, KJ, CJ, YS, YF, XH, LR, ZC, ZB, FH, upper
from report13 import LIST0

D = dt.date
OPEN = D(2025, 10, 1)
EPOCH = D(1899, 12, 30)
CLEAN = False


def xr(x, n=2):
    """Excel ROUND (half away from zero)"""
    q = Decimal(1).scaleb(-n)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP)) if x >= 0 else -xr(-x, n)


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if isnum(v) else 0


def tx(v):
    return '' if v is None else str(v).strip()


def ser(d):
    return (d - EPOCH).days


def eom(y, m):
    return D(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)


# ============================================================================= the made-up books
SETTINGS = dict(name='测试农牧', open=OPEN, cap0=200000, stock0=30000, contact='张会计', phone='13800000000',
                bank='测试农牧 平安银行 6222 0000 1111 2222')
ACCOUNTS = [('公户A', '公户', 100000), ('公户B', '公户', 20000), ('老板卡', '私户', 5000), ('现金', '现金', 1000), ('微信', '微信', None)]
CATS = P.CATS + [('自定义费用', '费用', None, None), ('坏类别', None, None, None), ('错项目', '成本', '销售费用', None)]
UNITS = [  # name, type, full, contact, phone, open_r, open_p, open_o
    ('客户甲', '客户', '甲牧业有限公司', '甲总', '13900000001', 10000, None, None),
    ('客户乙', '客户', None, None, None, None, 3000, None),           # 开账时预收 3000
    ('客户丙', '客户', '丙家庭农场', None, None, None, None, None),
    ('客户丁', '客户', None, None, '13900000004', None, None, None),
    ('客户戊', '客户', None, None, None, None, None, None),
    ('老客户', '客户', None, None, None, 5000, None, None),             # nothing happens, still owes 5000
    ('金鼎', '生产厂商', '遵义市金鼎农业科技有限公司', None, None, None, 50000, None),
    ('二厂', '生产厂商', '二号代工厂', None, None, 2000, None, None),   # we prepaid 2000
    ('供A', '供应商', None, None, None, None, 8000, None),
    ('供B', '供应商', None, None, None, None, None, None),
    ('供C', '供应商', None, None, None, None, None, None),
    ('运输队', '供应商', None, None, None, None, None, None),
    ('股东王', '个人', None, None, None, None, None, -5000),            # we owe him 5000 (loan)
    ('借款人', '个人', None, None, None, None, None, None),
    ('无类型单位', None, None, None, None, None, None, None),
]
A30, A50, C30 = 'A30 雪花母牛30%浓缩料', 'A50 雪花母牛50%浓缩料', 'C30 肉牛育肥30%浓缩料'
A30P, DZ, TH, JB, QQ = 'A30（公司预混料）', '育肥牛精补料（定制）', 'TH30', '育肥牛精补料', '30%肉牛前期浓料'
KS, WCK, YF_ = '克酸', '胃肠康', '运费（向客户收）'
PRICES = [  # date, product, price, plant, note, bad
    (D(2025, 10, 1), A30, 2800.00, None, None, False), (D(2025, 10, 1), A50, 2300.00, None, None, False),
    (D(2025, 10, 1), C30, 2600.00, None, None, False), (D(2025, 12, 1), A30, 2850.50, None, None, False),
    (D(2025, 12, 1), A50, 2350.25, None, None, False), (D(2026, 2, 15), A30, 2900.00, None, None, False),
    (D(2026, 2, 15), C30, 2650.75, None, None, False),
    (D(2026, 2, 15), A30, 2999.00, None, '重复的', True),                 # same product same day: only the first counts
    (D(2025, 10, 1), DZ, 2100.00, '二厂', '二厂的价', False), (D(2025, 10, 1), DZ, 2050.00, None, '金鼎的价', False),
    (D(2025, 11, 1), A30P, 2950.00, None, None, False),
    (D(2025, 10, 1), '不存在的产品', 100, None, None, True), (D(2025, 11, 1), TH, 'abc', None, None, True),
]
STOCK = [  # month (any day), amount, note, bad
    (D(2025, 9, 30), 25000, '开账以前', True), (D(2025, 11, 15), 35000, None, False), (D(2026, 1, 31), 28000, None, False),
    (D(2026, 1, 10), 99999, '同一个月填两次', True), (D(2026, 3, 5), 40000, None, False),
]
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
CUS = ['客户甲', '客户乙', '客户丙', '客户丁', '客户戊']
DEF_PRICE = {p[0]: p[4] for p in P.PRODUCTS}


def gen():
    rnd = random.Random(13)
    orders, fund, misc, buys, direct = [], [], [], [], []
    prev_month, prev_buy = [], 0
    for y, m in MONTHS:
        last = eom(y, m).day
        days = sorted(rnd.randint(1, 28) for _ in range(18))
        for day in days:
            prod = rnd.choices([A30, A50, C30, A30P, DZ, TH, KS, WCK], [30, 25, 20, 5, 8, 4, 4, 4])[0]
            feed = prod not in (KS, WCK)
            qty = rnd.choice([1, 2, 3, 4, 5, 6, 10, 12]) if feed else rnd.choice([1, 2] if prod == KS else [2, 4, 5])
            o = dict(date=D(y, m, day), cus=rnd.choice(CUS), prod=prod, qty=qty, bad=False)
            if rnd.random() < 0.35:
                o['price'] = DEF_PRICE[prod] + rnd.choice([-100, -50, 50, 100])
            if rnd.random() < 0.10 and 'price' in o:
                o['amt'] = qty * o['price'] - 50                                       # a discount typed over the amount
            u = rnd.random()
            if u < 0.4:
                o['pick'] = o['date'] + dt.timedelta(days=rnd.randint(0, 3))
            elif u < 0.5:
                o['pick'] = D(y + (m == 12), m % 12 + 1, 2)
            if prod == DZ and rnd.random() < 0.5:
                o['mfr'] = '二厂'
            if feed and rnd.random() < 0.15:
                o['cprice'] = xr(2500 + rnd.randint(0, 600) + rnd.choice([0.25, 0.5, 0.75]), 2)
            if rnd.random() < 0.2:
                o['note'] = rnd.choice(['送2件胃肠康', '香味换炒黄豆香', '只发60包', '加急'])
            orders.append(o)
        # money of the month: receipts (most of what the customers took), the plant paid for last month's feed (about what it
        # charged), suppliers paid for last month's purchases, costs, expenses
        mo = [o for o in orders if (o['date'].year, o['date'].month) == (y, m)]
        for c in CUS:
            due = sum(xr(N(o.get('amt')) or o['qty'] * (o.get('price', DEF_PRICE[o['prod']]) or 0), 2) for o in mo if o['cus'] == c)
            if due > 0 and rnd.random() < 0.9:
                fund.append(dict(date=D(y, m, rnd.randint(20, last)), acct=rnd.choice(['公户A', '老板卡', '微信']), cat='客户回款', unit=c,
                                 memo='饲料款', inc=xr(round(due * rnd.uniform(0.85, 1.0), -2), 2)))
        plant = sum(o['qty'] * o.get('cprice', 2700) for o in prev_month if o['prod'] not in (KS, WCK) and o.get('mfr') != '二厂')
        if not prev_month:
            plant = 60000                                                                 # 开账时欠金鼎的
        for k in range(2):
            fund.append(dict(date=D(y, m, 8 + 12 * k), acct=['公户A', '老板卡'][k], cat='付厂商货款', unit='金鼎', memo='饲料款',
                             out=float(max(1000, round(plant * 0.5, -3)))))
        prev_month = mo
        fund.append(dict(date=D(y, m, 15), acct='公户A', cat='付供应商款', unit='供A', memo='原料款',
                         out=float(round(prev_buy, -3)) if prev_buy else 8000.0))
        if m in (11, 1, 3):
            fund.append(dict(date=D(y, m, 16), acct='公户B', cat='付供应商款', unit='供B', memo='袋子款', out=6000.0))
        fund.append(dict(date=D(y, m, rnd.randint(1, 28)), acct='老板卡', cat='原料采购（现付）', unit=None, memo='脲酶抑制剂',
                         out=float(rnd.randint(3, 20) * 100)))
        fund.append(dict(date=D(y, m, rnd.randint(1, 28)), acct='微信', cat='原料采购（现付）', unit='供C', memo='香味剂',
                         out=float(rnd.randint(2, 9) * 100)))
        fund.append(dict(date=D(y, m, rnd.randint(1, 28)), acct='公户A', cat='包装袋标签', unit=None, memo='标签印刷',
                         out=float(rnd.randint(8, 30) * 100)))
        fund.append(dict(date=D(y, m, rnd.randint(1, 28)), acct='老板卡', cat='原料运费装卸', unit=None, memo='DDGS运费',
                         out=float(rnd.randint(2, 15) * 100)))
        for cat, lo, hi in (('销售运费', 1, 8), ('差旅费', 5, 25), ('办公费', 1, 6), ('银行手续费', 1, 5)):
            fund.append(dict(date=D(y, m, rnd.randint(1, 28)), acct=rnd.choice(['公户A', '老板卡', '微信']), cat=cat, unit=None,
                             memo=cat, out=float(rnd.randint(lo, hi) * (100 if cat != '银行手续费' else 10))))
        fund.append(dict(date=D(y, m, 10), acct='公户A', cat='工资', unit=None, memo='工资', out=6000.0))
        # 厂商杂项, 原料采购 of the month
        misc.append(dict(date=D(y, m, 28), mfr='金鼎', item=f'{m}月标签 {rnd.randint(20, 70)}吨×25×0.06', amt=float(rnd.randint(30, 105))))
        buys.append(dict(date=D(y, m, rnd.randint(1, 10)), sup='供A', item='DDGS', qty=float(rnd.randint(10, 30)), unit='吨',
                         price=float(rnd.choice([2300, 2400, 2550])), cat='原料', to='金鼎'))
        prev_buy = buys[-1]['qty'] * buys[-1]['price']
    # one-off rows
    fund += [
        dict(date=D(2025, 11, 3), acct='公户A', cat='股东投入', unit='股东王', memo='投资款', inc=50000.0),
        dict(date=D(2026, 2, 20), acct='公户A', cat='股东取款', unit='股东王', memo='取款', out=10000.0),
        dict(date=D(2025, 12, 10), acct='公户A', cat='借款往来', unit='借款人', memo='借给他', out=20000.0),
        dict(date=D(2026, 2, 12), acct='公户A', cat='借款往来', unit='借款人', memo='还了一部分', inc=8000.0),
        dict(date=D(2026, 1, 8), acct='老板卡', cat='代垫代付', unit='股东王', memo='还他借的', out=2000.0),
        dict(date=D(2025, 12, 20), acct='老板卡', cat='内部转账', unit=None, memo='个人卡转公户', out=30000.0, peer='公户A'),
        dict(date=D(2026, 1, 15), acct='公户B', cat='内部转账', unit=None, memo='现金存银行', inc=5000.0, peer='现金'),
        dict(date=D(2026, 2, 14), acct='公户A', cat='付厂商货款', unit='金鼎', memo='金鼎退回多付的', inc=1000.0),
        dict(date=D(2026, 1, 20), acct='公户B', cat='付厂商货款', unit='二厂', memo='二厂加工费', out=3000.0),
        dict(date=D(2026, 1, 25), acct='微信', cat='客户回款', unit='客户乙', memo='退客户多付的', out=500.0),
        dict(date=D(2025, 12, 28), acct='公户A', cat='税费', unit=None, memo='季度税', out=1200.0),
        dict(date=D(2026, 3, 28), acct='公户A', cat='税费', unit=None, memo='季度税', out=1350.0),
        dict(date=D(2026, 3, 29), acct='公户A', cat='所得税', unit=None, memo='所得税', out=2000.0),
        dict(date=D(2026, 1, 18), acct='公户A', cat='其他收入', unit=None, memo='补贴', inc=500.0),
        dict(date=D(2025, 11, 9), acct='老板卡', cat='自定义费用', unit=None, memo='杂费', out=300.0),
        dict(date=D(2025, 12, 9), acct='老板卡', cat='错项目', unit=None, memo='类别的利润表项目选错', out=450.0),
        dict(date=D(2025, 11, 21), acct='公户A', cat='付供应商款', unit='运输队', memo='运费', out=2500.0),
        dict(date=D(2025, 10, 5), acct='现金', cat='办公费', unit=None, memo='现金不够', out=1500.0, bad=True),
        dict(date=D(2025, 10, 20), acct='公户A', cat=None, unit=None, memo='没选类别', out=300.0, bad=True),
        dict(date=D(2025, 11, 18), acct='微信', cat='客户回款', unit=None, memo='没选客户', inc=1000.0, bad=True),
        dict(date=D(2025, 12, 5), acct='公户B', cat='内部转账', unit=None, memo='没选对方账户', out=2000.0, bad=True),
        dict(date=D(2026, 1, 22), acct='公户A', cat='内部转账', unit=None, memo='对方账户跟本账户一样', out=1000.0, peer='公户A', bad=True),
        dict(date=D(2026, 2, 3), acct='公户A', cat='坏类别', unit=None, memo='类别没有类型', out=150.0, bad=True),
        dict(date=D(2026, 3, 2), acct='公户A', cat='付供应商款', unit='某某', memo='单位不在表里', out=500.0, bad=True),
        dict(date=D(2026, 3, 10), acct='公户A', cat='办公费', unit=None, memo='填了对方账户', out=200.0, peer='公户B', bad=True),
        dict(date=D(2025, 9, 28), acct='公户A', cat='办公费', unit=None, memo='开账以前', out=100.0, bad=True),
        dict(date=D(2026, 2, 25), acct='公户A', cat='办公费', unit=None, memo='两边都填', inc=100.0, out=300.0, bad=True),
        dict(date=D(2026, 1, 3), acct='农行', cat='办公费', unit=None, memo='账户不在表里', out=100.0, bad=True),
        dict(date=D(2026, 3, 15), acct='公户A', cat='办公费', unit=None, memo='没填金额', bad=True),
    ]
    orders += [
        dict(date=D(2025, 9, 25), cus='客户甲', prod=A30, qty=1, bad=True),
        dict(date=D(2025, 11, 12), cus=None, prod=A30, qty=2, bad=True),
        dict(date=D(2025, 11, 13), cus='不存在客户', prod=A50, qty=1, bad=True),
        dict(date=D(2025, 12, 14), cus='客户丙', prod=None, qty=3, bad=True),
        dict(date=D(2026, 1, 9), cus='客户丁', prod=KS, qty='8袋', bad=True),
        dict(date=D(2026, 1, 19), cus='客户戊', prod=JB, qty=2, note='换包送的'),
        dict(date=D(2026, 2, 6), cus='供A', prod=A50, qty=1, price=4000, bad=True),
        dict(date=D(2026, 2, 9), cus='客户甲', prod=C30, qty=2, pick=D(2026, 2, 7), bad=True),
        dict(date=D(2026, 2, 11), cus='客户乙', prod=TH, qty=2),
        dict(date=D(2026, 2, 16), cus='客户丙', prod=QQ, qty=2, price=3600),
        dict(date=D(2026, 2, 21), cus='客户丁', prod=A30, qty=1, mfr='不存在厂', bad=True),
        dict(date=D(2026, 3, 4), cus='客户戊', prod=KS, qty=2, price=2200),
        dict(date=D(2026, 3, 4), cus='客户戊', prod=YF_, qty=1, price=400, note='送货运费'),
        dict(date=D(2026, 3, 18), cus='客户乙', prod=A50, qty=3, cprice='x', bad=True),
    ]
    misc += [
        dict(date=D(2025, 11, 30), mfr='金鼎', item='自购原料卸车费 44.6吨×10元', amt=446.0),
        dict(date=D(2025, 12, 31), mfr='金鼎', item='用公司棉粕 1580.35×3.36', amt=5309.98),
        dict(date=D(2025, 12, 31), mfr='金鼎', item='公司用我们的糠渣 945.8×2.7', amt=-2553.66),
        dict(date=D(2026, 1, 31), mfr='二厂', item='卸车费', amt=120.0),
        dict(date=D(2026, 3, 31), mfr='金鼎', item='代购 DDGS 3吨（运费自付）', amt=7800.0),
        dict(date=D(2026, 2, 27), mfr=None, item='没选厂商', amt=50.0, bad=True),
        dict(date=D(2026, 3, 20), mfr='供A', item='类型不是厂商', amt=300.0, bad=True),
    ]
    buys += [
        dict(date=D(2025, 11, 5), sup='供B', item='编织袋', qty=5000.0, unit='条', price=1.2, cat='包装标签'),
        dict(date=D(2026, 1, 6), sup='供B', item='编织袋', qty=5000.0, unit='条', price=1.25, cat='包装标签'),
        dict(date=D(2026, 3, 6), sup='供B', item='标签', qty=3000.0, unit='个', price=0.06, cat='包装标签'),
        dict(date=D(2025, 12, 3), sup='供C', item='克酸', qty=5.0, unit='吨', price=1800.0, cat='商品'),
        dict(date=D(2026, 2, 3), sup='供C', item='胃肠康', qty=30.0, unit='件', price=150.0, cat='商品'),
        dict(date=D(2026, 1, 7), sup='金鼎', item='厂里的玉米', qty=2.0, unit='吨', price=3000.0, cat='原料'),
        dict(date=D(2026, 2, 7), sup='供A', item='DDGS（抹零）', qty=12.0, unit='吨', price=2400.0, amt=28500.0, cat='原料'),
        dict(date=D(2026, 3, 9), sup='供A', item='脂肪粉', qty=1.0, unit='吨', price=11000.0, cat=None),
        dict(date=D(2026, 3, 12), sup='不存在供应商', item='玉米', qty=1.0, unit='吨', price=2000.0, cat='原料', bad=True),
        dict(date=D(2026, 3, 13), sup='供C', item='杂物', qty=1.0, unit='批', price=500.0, cat='杂物', bad=True),
    ]
    direct += [
        dict(date=D(2025, 11, 20), cus='客户甲', mfr='金鼎', amt=10000.0, note='三方对冲'),
        dict(date=D(2026, 1, 12), cus='客户丙', mfr='金鼎', amt=5000.0),
        dict(date=D(2026, 2, 8), cus='客户丁', mfr='二厂', amt=3000.0),
        dict(date=D(2026, 3, 3), cus='客户戊', mfr='金鼎', amt=-500.0, note='厂里退给客户', bad=True),
        dict(date=D(2026, 3, 8), cus='不存在', mfr='金鼎', amt=800.0, bad=True),
        dict(date=D(2026, 3, 9), cus='金鼎', mfr='金鼎', amt=800.0, bad=True),
    ]
    fund.sort(key=lambda r: r['date'])
    orders.sort(key=lambda r: r['date'])
    return dict(orders=orders, fund=fund, misc=misc, buys=buys, direct=direct)


_DATA = {}


def data():
    if 'd' not in _DATA:
        _DATA['d'] = gen()
    d = _DATA['d']
    if CLEAN:
        return {k: [r for r in v if not r.get('bad')] for k, v in d.items()}
    return d


def put(ws, r, cmap, vals):
    for k, v in vals.items():
        if v is not None:
            ws[f'{cmap[k]}{r}'] = v


def fill_entry(wb, clean=None):
    global CLEAN
    if clean is not None:
        CLEAN = clean
    d = data()
    j = wb[JC]
    for k, row in SET.items():
        if k in SETTINGS:
            j[f'B{row}'] = SETTINGS[k]
    for i in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'open', 'no', 'note'):
            j[f'{ACCc[k]}{i}'] = None
    for i, a in enumerate(ACCOUNTS):
        put(j, ACC0 + i, ACCc, dict(name=a[0], type=a[1], open=a[2]))
    for i in range(LB0, LB1 + 1):
        for k in ('name', 'type', 'pl', 'note'):
            j[f'{LBc[k]}{i}'] = None
    cats = [c for c in CATS if not (CLEAN and c[0] in ('坏类别', '错项目'))]
    for i, c in enumerate(cats):
        put(j, LB0 + i, LBc, dict(name=c[0], type=c[1], pl=c[2], note=c[3]))
    for i, s in enumerate([s for s in STOCK if not (CLEAN and s[3])]):
        put(j, KC0 + i, KCc, dict(month=s[0], amt=s[1], note=s[2]))
    w = wb[DW]
    for r in range(R0, DW1 + 1):
        for k in DW_INPUT:
            w[f'{DWc[k]}{r}'] = None
    for i, u in enumerate(UNITS):
        put(w, R0 + i, DWc, dict(zip(['name', 'type', 'full', 'contact', 'phone', 'open_r', 'open_p', 'open_o'], u)))
    p = wb[PF]
    for r in range(R0, PF1 + 1):
        for k in PF_INPUT:
            p[f'{PFc[k]}{r}'] = None
    for i, x in enumerate([x for x in PRICES if not (CLEAN and x[5])]):
        put(p, R0 + i, PFc, dict(zip(['date', 'prod', 'price', 'mfr', 'note'], x[:5])))
    for sh, cmap, rows in ((DH, DHc, d['orders']), (ZJ, ZJc, d['fund']), (ZX, ZXc, d['misc']), (CG, CGc, d['buys']),
                           (ZF, ZFc, d['direct'])):
        ws = wb[sh]
        for i, row in enumerate(rows):
            put(ws, R0 + i, cmap, {k: v for k, v in row.items() if k != 'bad'})


VIEWS = {
    'v1': dict(b4=2025, d4=12, kj=('客户甲', None, None), cj=('金鼎', None, None)),
    'v2': dict(b4=2026, d4=3, kj=('客户乙', D(2025, 10, 1), D(2026, 3, 31)), cj=('金鼎', D(2026, 2, 1), D(2026, 3, 31))),
    'v3': dict(b4=None, d4=None, kj=(None, None, None), cj=('二厂', D(2025, 10, 1), D(2026, 3, 31))),
}
VIEW = dict(VIEWS['v1'])


def fill_report(wb):
    h = wb[HOME]
    h['B4'], h['D4'] = VIEW['b4'], VIEW['d4']
    k = wb[KJ]
    k['B3'], k['E3'], k['H3'] = VIEW['kj']
    c = wb[CJ]
    c['B3'], c['E3'], c['G3'] = VIEW['cj']


# ============================================================================= the model
def idx_of(names, x):
    """1-based position of TRIM(x) among names (first match), 0 when blank or not there"""
    t = tx(x)
    if not t:
        return 0
    for i, n in enumerate(names):
        if tx(n) == t:
            return i + 1
    return 0


class Model:
    pass


def model():
    M = Model()
    d = data()
    M.d = d
    M.acc = [a for a in ACCOUNTS]
    M.acc_names = [a[0] for a in M.acc] + [None] * (ACC1 - ACC0 + 1 - len(M.acc))
    cats = [c for c in CATS if not (CLEAN and c[0] in ('坏类别', '错项目'))]
    M.cats = cats
    M.cat_names = [c[0] for c in cats]
    M.cat_kind, M.cat_pl = [], []
    for c in cats:
        k = KIND.get(tx(c[1]), 0)
        M.cat_kind.append(k)
        z = PL.get(tx(c[2]), 0)
        if k in (KIND['成本'], KIND['费用'], KIND['收入']):
            kname = LB_TYPES[k - 1]
            ok_ = z and PL_ITEMS[z - 1] in PL_OF_KIND[kname]
            M.cat_pl.append(z if ok_ else PL[PL_DEFAULT[kname]])
        else:
            M.cat_pl.append(0)
    M.units = UNITS
    M.unit_names = [u[0] for u in UNITS]
    M.type_i = [DWT.get(tx(u[1]), DWT['其他']) for u in UNITS]
    M.h0 = [N(u[5]) - N(u[6]) for u in UNITS]
    M.o0 = [N(u[7]) for u in UNITS]
    M.prods = P.PRODUCTS
    M.prod_names = [p[0] for p in M.prods]
    M.prod_cat = [CPT.get(p[2], 0) for p in M.prods]
    M.prod_mfr = [idx_of(M.unit_names, p[5]) for p in M.prods]
    M.prod_mname = [p[1] or p[0] for p in M.prods]
    M.prod_unit = [p[3] or '' for p in M.prods]
    M.prod_price = [p[4] for p in M.prods]
    # 配方价
    prices = [x for x in PRICES if not (CLEAN and x[5])]
    M.pkeys = []
    for x in prices:
        pi = idx_of(M.prod_names, x[1])
        mi = (M.prod_mfr[pi - 1] if pi else 0) if not tx(x[3]) else idx_of(M.unit_names, x[3])
        ok = isinstance(x[0], D) and pi > 0 and mi > 0 and isnum(x[2])
        M.pkeys.append(((mi * 1000 + pi) * KEY_D + ser(x[0])) if ok else None)
    M.pvals = [x[2] for x in prices]

    def lookup(mi, pi, dser, latest=False):
        base = (mi * 1000 + pi) * KEY_D
        cands = [k for k in M.pkeys if k is not None and base < k < base + KEY_D and (latest or k <= base + dser)]
        if not cands:
            return ''
        best = max(cands)
        return M.pvals[M.pkeys.index(best)]
    M.lookup = lookup
    M.prod_cprice = [lookup(M.prod_mfr[i], i + 1, 0, latest=True) if M.prod_mfr[i] else '' for i in range(len(M.prods))]
    # stock
    M.stock = []
    for s in [s for s in STOCK if not (CLEAN and s[3])]:
        e = eom(s[0].year, s[0].month)
        M.stock.append(e if e >= OPEN else None)
    M.stock_amt = [s[1] for s in STOCK if not (CLEAN and s[3])]

    def stock_at(day):
        c = [e for e in M.stock if e is not None and e <= day]
        if not c:
            return SETTINGS['stock0']
        return N(M.stock_amt[M.stock.index(max(c))])
    M.stock_at = stock_at
    # orders
    M.o = []
    for r in d['orders']:
        o = dict(r)
        pi = idx_of(M.prod_names, r.get('prod'))
        ci_ = idx_of(M.unit_names, r.get('cus'))
        price = r['price'] if 'price' in r else (M.prod_price[pi - 1] if pi and N(M.prod_price[pi - 1]) != 0 else '')
        qty = r.get('qty')
        amt = r['amt'] if 'amt' in r else (xr(qty * price, 2) if isnum(qty) and isnum(price) else '')
        mfr = r['mfr'] if 'mfr' in r else (M.unit_names[M.prod_mfr[pi - 1] - 1] if pi and M.prod_mfr[pi - 1] else '')
        mi = idx_of(M.unit_names, mfr)
        if 'cprice' in r:
            cp = r['cprice']
        else:
            cp = lookup(mi, pi, ser(r['date'])) if (mi and pi and isinstance(r.get('date'), D)) else ''
        pick = r.get('pick')
        du = pick if isinstance(pick, D) else r['date']
        ok = (isinstance(r.get('date'), D) and du >= OPEN and ci_ > 0 and pi > 0 and (isnum(qty) or isnum(amt))
              and (qty is None or isnum(qty)))
        qty_u = qty if isnum(qty) else 0
        amt_u = xr(N(amt), 2) if ok else 0
        cost_ok = ok and mi > 0 and isnum(cp)
        cost_u = xr(qty_u * cp, 2) if cost_ok else 0
        o.update(pi=pi, ci=ci_, price=price, amt=amt, mfr=mfr, mi=mi, cprice=cp, du=du, ok=ok, qty_u=qty_u, amt_u=amt_u,
                 cost_ok=cost_ok, cost_u=cost_u, cat=M.prod_cat[pi - 1] if pi else 0)
        M.o.append(o)
    # money
    M.z = []
    for r in d['fund']:
        z = dict(r)
        ai = idx_of(M.acc_names, r.get('acct'))
        cai = idx_of(M.cat_names, r.get('cat'))
        k0 = M.cat_kind[cai - 1] if cai else 0
        ui = idx_of(M.unit_names, r.get('unit'))
        pi = idx_of(M.acc_names, r.get('peer'))
        peer = 0 if k0 != KIND['内部转账'] else (0 if pi == ai else pi)
        inc, out = N(r.get('inc')), N(r.get('out'))
        ok = isinstance(r.get('date'), D) and r['date'] >= OPEN and ai > 0 and (inc != 0 or out != 0)
        net = inc - out if ok else 0
        kind = 0
        if ok:
            kind = k0
            if k0 in (KIND['收付款'], KIND['往来']) and ui == 0:
                kind = 0
            if k0 == KIND['内部转账'] and peer == 0:
                kind = 0
        pl = M.cat_pl[cai - 1] if kind in (KIND['成本'], KIND['费用'], KIND['收入']) else 0
        z.update(ai=ai, cai=cai, k0=k0, ui=ui, peer=peer, ok=ok, net=net, kind=kind, pl=pl,
                 h=-net if kind == KIND['收付款'] else 0, o=-net if kind == KIND['往来'] else 0,
                 cap=net if kind == KIND['股东'] else 0,
                 pl_amt=(-net if kind in (KIND['成本'], KIND['费用']) else net if kind == KIND['收入'] else 0),
                 tbd=-net if (ok and kind == 0) else 0)
        M.z.append(z)
    bal = {i + 1: N(a[2]) for i, a in enumerate(M.acc)}
    for z in M.z:
        if z['ok']:
            bal[z['ai']] += z['net']
            if z['peer']:
                bal[z['peer']] -= z['net']
            z['bal'] = xr(bal[z['ai']], 2)
        else:
            z['bal'] = ''
    M.acc_bal_end = {k: xr(v, 2) for k, v in bal.items()}
    # 厂商杂项, 原料采购, 客户直付
    M.x = []
    for r in d['misc']:
        mi = idx_of(M.unit_names, r.get('mfr'))
        ok = isinstance(r.get('date'), D) and r['date'] >= OPEN and mi > 0 and isnum(r.get('amt'))
        M.x.append(dict(r, mi=mi, ok=ok, amt_u=xr(r['amt'], 2) if ok else 0, du=r['date']))
    M.b = []
    for r in d['buys']:
        si = idx_of(M.unit_names, r.get('sup'))
        amt = r['amt'] if 'amt' in r else (xr(r['qty'] * r['price'], 2) if isnum(r.get('qty')) and isnum(r.get('price')) else '')
        ok = isinstance(r.get('date'), D) and r['date'] >= OPEN and si > 0 and isnum(amt)
        cat = tx(r.get('cat'))
        pl = PL['包装标签'] if cat == '包装标签' else PL['原料商品']
        M.b.append(dict(r, si=si, ok=ok, amt=amt, amt_u=xr(amt, 2) if ok else 0, pl=pl, du=r['date']))
    M.f = []
    for r in d['direct']:
        c_, m_ = idx_of(M.unit_names, r.get('cus')), idx_of(M.unit_names, r.get('mfr'))
        ok = isinstance(r.get('date'), D) and r['date'] >= OPEN and c_ > 0 and m_ > 0 and c_ != m_ and isnum(r.get('amt'))
        M.f.append(dict(r, ci=c_, mi=m_, ok=ok, amt_u=xr(r['amt'], 2) if ok else 0, du=r['date']))
    # FIFO 收款情况
    credit = {}
    for i in range(1, len(UNITS) + 1):
        credit[i] = (-sum(z['h'] for z in M.z if z['ui'] == i) + sum(f['amt_u'] for f in M.f if f['ci'] == i) - M.h0[i - 1])
    seen = {}
    for o in M.o:
        c_ = o['ci']
        before = seen.get(c_, 0)
        if o['ok'] and o['amt_u'] > 0:
            paid = xr(max(0, min(o['amt_u'], credit[c_] - before)), 2)
        else:
            paid = 0
        o['paid'] = paid
        o['unpaid'] = xr(o['amt_u'] - paid, 2) if o['amt_u'] > 0 else 0
        if o['ci']:
            seen[c_] = before + o['amt_u']
    M.last = max([o['du'] for o in M.o if isinstance(o.get('du'), D)] + [r['date'] for r in d['fund'] if isinstance(r.get('date'), D)]
                 + [x['date'] for x in d['misc']] + [b['date'] for b in d['buys']] + [f['date'] for f in d['direct']])
    return M


def h_change(M, i, lo=None, hi=None):
    """move of unit i's 货款 between lo and hi (inclusive; None = open)"""
    inr = lambda dd: isinstance(dd, D) and (lo is None or dd >= lo) and (hi is None or dd <= hi)
    s = sum(o['amt_u'] for o in M.o if o['ci'] == i and o['ok'] and inr(o['du']))
    s -= sum(o['cost_u'] for o in M.o if o['mi'] == i and o['cost_ok'] and inr(o['du']))
    s -= sum(x['amt_u'] for x in M.x if x['mi'] == i and x['ok'] and inr(x['du']))
    s -= sum(b['amt_u'] for b in M.b if b['si'] == i and b['ok'] and inr(b['du']))
    s += sum(z['h'] for z in M.z if z['ui'] == i and z['ok'] and inr(z['date']))
    s -= sum(f['amt_u'] for f in M.f if f['ci'] == i and f['ok'] and inr(f['du']))
    s += sum(f['amt_u'] for f in M.f if f['mi'] == i and f['ok'] and inr(f['du']))
    return s


def unit_figs(M, i, y0, m0, m1):
    """单位底稿 numbers of unit i for the 年初 y0, 月初 m0, 月末 m1"""
    day = dt.timedelta(days=1)
    inr = lambda dd, lo, hi: isinstance(dd, D) and lo <= dd <= hi
    F = {}
    F['h_y0'] = xr(M.h0[i - 1] + h_change(M, i, None, y0 - day), 2)
    F['h_m0'] = xr(M.h0[i - 1] + h_change(M, i, None, m0 - day), 2)
    for p, lo in (('m', m0), ('y', y0)):
        F[f'{p}_sale'] = sum(o['amt_u'] for o in M.o if o['ci'] == i and o['ok'] and inr(o['du'], lo, m1))
        F[f'{p}_cost'] = sum(o['cost_u'] for o in M.o if o['mi'] == i and o['cost_ok'] and inr(o['du'], lo, m1))
        F[f'{p}_misc'] = sum(x['amt_u'] for x in M.x if x['mi'] == i and x['ok'] and inr(x['du'], lo, m1))
        F[f'{p}_buy'] = sum(b['amt_u'] for b in M.b if b['si'] == i and b['ok'] and inr(b['du'], lo, m1))
        F[f'{p}_cash'] = -sum(z['h'] for z in M.z if z['ui'] == i and z['ok'] and inr(z['date'], lo, m1))
        F[f'{p}_zfc'] = sum(f['amt_u'] for f in M.f if f['ci'] == i and f['ok'] and inr(f['du'], lo, m1))
        F[f'{p}_zfm'] = sum(f['amt_u'] for f in M.f if f['mi'] == i and f['ok'] and inr(f['du'], lo, m1))
        F[f'{p}_qty'] = sum(o['qty_u'] for o in M.o if o['ci'] == i and o['ok'] and o['cat'] == CPT['饲料'] and inr(o['du'], lo, m1))
        F[f'{p}_camt'] = sum(o['amt_u'] for o in M.o if o['ci'] == i and o['cost_ok'] and inr(o['du'], lo, m1))
        F[f'{p}_ocost'] = sum(o['cost_u'] for o in M.o if o['ci'] == i and o['cost_ok'] and inr(o['du'], lo, m1))
    F['m_chg'] = F['m_cost'] + F['m_misc'] + F['m_buy']
    F['y_chg'] = F['y_cost'] + F['y_misc'] + F['y_buy']
    F['h_m1'] = xr(F['h_m0'] + F['m_sale'] - F['m_chg'] - F['m_cash'] - F['m_zfc'] + F['m_zfm'], 2)
    F['o_y0'] = xr(M.o0[i - 1] + sum(z['o'] for z in M.z if z['ui'] == i and z['ok'] and z['date'] < y0), 2)
    F['o_m1'] = xr(M.o0[i - 1] + sum(z['o'] for z in M.z if z['ui'] == i and z['ok'] and z['date'] <= m1), 2)
    F['unpaid'] = sum(o['unpaid'] for o in M.o if o['ci'] == i)
    F['n_unpaid'] = sum(1 for o in M.o if o['ci'] == i and o['unpaid'] > 0.005)
    lo_ = [o['du'] for o in M.o if o['ci'] == i and o['ok'] and o['du'] <= m1]
    F['last_ord'] = max(lo_) if lo_ else 0
    lc = [z['date'] for z in M.z if z['ui'] == i and z['kind'] == KIND['收付款'] and z['date'] <= m1]
    F['last_cash'] = max(lc) if lc else 0
    any_y = any(abs(F[k]) > 0.005 for k in ('h_y0', 'h_m1')) or any(F[k] != 0 for k in ('y_sale', 'y_cash', 'y_zfc', 'y_chg', 'y_zfm'))
    t = M.type_i[i - 1]
    F['act_ar'] = 1 if (t == DWT['客户'] and any_y) else 0
    F['act_ap'] = 1 if (t != DWT['客户'] and any_y) else 0
    return F


def month_figs(M, lo, hi):
    """利润表 numbers between lo and hi"""
    inr = lambda dd: isinstance(dd, D) and lo <= dd <= hi
    F = {}
    for k, c in (('s1', CPT['饲料']), ('s2', CPT['商品']), ('s3', CPT['其他'])):
        F[k] = sum(o['amt_u'] for o in M.o if o['ok'] and o['cat'] == c and inr(o['du']))
    F['sales'] = F['s1'] + F['s2'] + F['s3']
    F['qty'] = sum(o['qty_u'] for o in M.o if o['ok'] and o['cat'] == CPT['饲料'] and inr(o['du']))
    F['c_mfr'] = sum(o['cost_u'] for o in M.o if o['cost_ok'] and inr(o['du']))
    F['c_misc'] = sum(x['amt_u'] for x in M.x if x['ok'] and inr(x['du']))
    zpl = lambda k: sum(z['pl_amt'] for z in M.z if z['pl'] == PL[k] and inr(z['date']))
    F['c_mat'] = sum(b['amt_u'] for b in M.b if b['ok'] and b['pl'] == PL['原料商品'] and inr(b['du'])) + zpl('原料商品')
    F['c_pack'] = sum(b['amt_u'] for b in M.b if b['ok'] and b['pl'] == PL['包装标签'] and inr(b['du'])) + zpl('包装标签')
    F['c_frt'] = zpl('运费装卸')
    F['d_st'] = 0 if hi < lo else M.stock_at(hi) - M.stock_at(lo - dt.timedelta(days=1))
    F['cogs'] = F['c_mfr'] + F['c_misc'] + F['c_mat'] + F['c_pack'] + F['c_frt'] - F['d_st']
    F['gross'] = F['sales'] - F['cogs']
    for k, n in (('e_sell', '销售费用'), ('e_admin', '管理费用'), ('e_fin', '财务费用'), ('e_tax', '税金及附加'), ('oth', '其他收入'),
                 ('e_it', '所得税')):
        F[k] = zpl(n)
    F['pbt'] = F['gross'] - F['e_sell'] - F['e_admin'] - F['e_fin'] - F['e_tax'] + F['oth']
    F['net'] = F['pbt'] - F['e_it']
    F['og'] = sum(o['amt_u'] for o in M.o if o['cost_ok'] and inr(o['du'])) - F['c_mfr']
    F['nc_n'] = sum(1 for o in M.o if o['ok'] and o['cat'] == CPT['饲料'] and not o['cost_ok'] and inr(o['du']))
    F['cash_in'] = sum(z['net'] for z in M.z if z['net'] > 0 and z['kind'] != KIND['内部转账'] and inr(z['date']))
    F['cash_out'] = -sum(z['net'] for z in M.z if z['net'] < 0 and z['kind'] != KIND['内部转账'] and inr(z['date']))
    return F


def acc_bal(M, i, day):
    b = N(M.acc[i - 1][2])
    for z in M.z:
        if z['ok'] and z['date'] <= day:
            if z['ai'] == i:
                b += z['net']
            if z['peer'] == i:
                b -= z['net']
    return xr(b, 2)


def acc_flow(M, i, lo, hi):
    inn = out = 0
    for z in M.z:
        if z['ok'] and lo <= z['date'] <= hi:
            if z['ai'] == i:
                inn += max(z['net'], 0)
                out += max(-z['net'], 0)
            if z['peer'] == i:
                inn += max(-z['net'], 0)
                out += max(z['net'], 0)
    return inn, out


def view_period(M, v):
    y = v['b4'] if v['b4'] is not None else max(M.last, OPEN).year
    if v['d4'] is not None:
        m = v['d4']
    else:
        m = max(M.last, OPEN).month if y == max(M.last, OPEN).year else 12
    return y, m, D(y, 1, 1), D(y, m, 1), eom(y, m)


# ============================================================================= checking
def checker(res):
    def norm(x):
        if isinstance(x, dt.datetime):
            return x.date()
        if x is None:
            return ''
        return x

    def close(got, want, tol):
        got, want = norm(got), norm(want)
        if isnum(want) and isnum(got):
            return abs(got - want) <= tol
        if isinstance(want, D) and isnum(got):
            return ser(want) == got
        if isinstance(want, D) and isinstance(got, D):
            return want == got
        if want == 0 and got in ('', None):
            return False
        return (got if got != '' else '') == want

    def chk(label, got, want, tol=0.006, quiet=False):
        ok = close(got, want, tol)
        res.append(ok)
        if not ok or not quiet:
            print(f'  {"ok " if ok else "XX "} {label}: got {norm(got)!r} want {norm(want)!r}' if not ok else f'  ok  {label}')
        return ok
    return chk


def load_view(recalc, outdir, name, reuse):
    import build13
    path = os.path.join(outdir, f'_test_{name}.xlsx')
    VIEW.clear()
    VIEW.update(VIEWS[name])
    if not (reuse and os.path.exists(path)):
        info = build13.recalc_merged(path, recalc, fill_entry, fill_report)
        print(name, 'recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
    else:
        import build13 as b
        wb = b.build_entry()
        report13.build_report(wb, ext=False)              # fills ROWS
    return load_workbook(path, data_only=True)


def check_entry(wb, M, chk):
    print('== entry book')
    tipped = lambda ws, col_, r: tx(ws[f'{col_}{r}'].value)
    ws = wb[DH]
    bad_tips = {'缺客户', '客户不在【往来单位】（先去加上）', '缺产品', '数量要填数字（袋、件这些单位在【产品】表选）',
                '生产厂商不在【往来单位】（厂商金额没算）', '配方价要填数字'}
    n_rows = 0
    for i, o in enumerate(M.o):
        r = R0 + i
        g = lambda k: ws[f'{DHc[k]}{r}'].value
        lab = f'订货 {r} {o.get("cus")} {o.get("prod")}'
        n_rows += chk(lab + ' 单价', g('price') if g('price') is not None else '', o['price'], quiet=True)
        chk(lab + ' 金额', g('amt') if g('amt') is not None else '', o['amt'], quiet=True)
        chk(lab + ' 生产厂商', tx(g('mfr')), tx(o['mfr']), quiet=True)
        chk(lab + ' 配方价', g('cprice') if g('cprice') is not None else '', o['cprice'], quiet=True)
        chk(lab + ' 厂商金额', g('cost') if g('cost') is not None else '', o['cost_u'] if o['cost_ok'] else '', quiet=True)
        gross = xr(o['amt_u'] - o['cost_u'], 2) if o['cost_ok'] else ''
        chk(lab + ' 毛利', g('gross') if g('gross') is not None else '', gross, quiet=True)
        if not o['ok'] or o['amt_u'] <= 0:
            st = ''
        elif o['unpaid'] < 0.005:
            st = '已收清'
        elif o['paid'] < 0.005:
            st = '未收'
        else:
            st = f'已收 {o["paid"]:,.2f}，还欠 {o["unpaid"]:,.2f}'
        chk(lab + ' 收款情况', tx(g('recv')), st, quiet=True)
        tip = tx(g('tip'))
        if o.get('bad'):
            chk(lab + ' 有提示', tip != '', True, quiet=True)
        elif tip and not tip.startswith('注意') and not tip.startswith('（'):
            chk(lab + ' 不该有红字', tip, '', quiet=True)
    print(f'  订货台账 {len(M.o)} 行')
    for want_tip, cond in (('缺客户', lambda o: o.get('cus') is None and o.get('bad')),
                           ('客户不在【往来单位】（先去加上）', lambda o: o.get('cus') == '不存在客户'),
                           ('数量要填数字（袋、件这些单位在【产品】表选）', lambda o: o.get('qty') == '8袋'),
                           ('生产厂商不在【往来单位】（厂商金额没算）', lambda o: o.get('mfr') == '不存在厂'),
                           ('配方价要填数字', lambda o: o.get('cprice') == 'x'),
                           ('注意：拉货日期比订货日期早', lambda o: o.get('pick') == D(2026, 2, 7) and o.get('bad')),
                           ('注意：这个往来单位的类型不是客户', lambda o: o.get('cus') == '供A'),
                           ('注意：还没有配方价（厂商金额先算 0；厂商账单来了在【配方价】填，或这里直接填）', lambda o: o.get('prod') == TH)):
        rows = [R0 + i for i, o in enumerate(M.o) if cond(o)]
        if rows:
            chk(f'订货台账提示「{want_tip[:14]}」第 {rows[0]} 行', tipped(ws, DHc['tip'], rows[0]), want_tip)
    # 资金台帐
    ws = wb[ZJ]
    for i, z in enumerate(M.z):
        r = R0 + i
        g = lambda k: ws[f'{ZJc[k]}{r}'].value
        lab = f'资金 {r} {z.get("acct")} {z.get("cat")}'
        chk(lab + ' 余额', g('bal') if g('bal') is not None else '', z['bal'], quiet=True)
        chk(lab + ' 类型', g('kind'), z['kind'], quiet=True)
        chk(lab + ' 待查', g('tbd'), z['tbd'], quiet=True)
        tip = tx(g('tip'))
        if z.get('bad'):
            chk(lab + ' 有提示', tip != '', True, quiet=True)
        elif tip and not tip.startswith('注意') and not tip.startswith('（'):
            chk(lab + ' 不该有红字', tip, '', quiet=True)
    print(f'  资金台帐 {len(M.z)} 行')
    for want_tip, memo in (('缺收支类别（这笔先算「待查」）', '没选类别'), ('收付款、往来要选往来单位（不然算「待查」）', '没选客户'),
                           ('内部转账要选对方账户（不然算「待查」）', '没选对方账户'),
                           ('对方账户不对（不在账户表，或者跟本账户一样；先算「待查」）', '对方账户跟本账户一样'),
                           ('这个收支类别在【基础资料】没选类型（先算「待查」）', '类别没有类型'),
                           ('往来单位不在【往来单位】表（收付款、往来先算「待查」）', '单位不在表里'),
                           ('注意：只有内部转账才填对方账户（这一笔没记到对方账户）', '填了对方账户'),
                           ('一行只填收入或支出一边', '两边都填'), ('账户不在【基础资料】的账户表', '账户不在表里'), ('没填金额', '没填金额'),
                           ('注意：余额是负数（期初没填，或漏记了收入）', '现金不够')):
        rows = [R0 + i for i, z in enumerate(M.z) if z.get('memo') == memo]
        if rows:
            chk(f'资金台帐提示「{want_tip[:14]}」', tipped(ws, ZJc['tip'], rows[0]), want_tip)
    # 往来单位, 产品, 基础资料
    ws = wb[DW]
    for i, u in enumerate(UNITS):
        r = R0 + i
        h = xr(M.h0[i] + h_change(M, i + 1), 2)
        o = xr(M.o0[i] + sum(z['o'] for z in M.z if z['ui'] == i + 1), 2)
        chk(f'往来单位 {u[0]} 货款余额', ws[f'{DWc["h_bal"]}{r}'].value, h)
        chk(f'往来单位 {u[0]} 其他往来', ws[f'{DWc["o_bal"]}{r}'].value, o, quiet=True)
    ws = wb[CP]
    for i, p in enumerate(M.prods):
        chk(f'产品 {p[0]} 现在的配方价', ws[f'{CPc["cprice"]}{R0 + i}'].value or '', M.prod_cprice[i], quiet=True)
    ws = wb[JC]
    for i, a in enumerate(M.acc):
        chk(f'账户 {a[0]} 当前余额', ws[f'{ACCc["bal"]}{ACC0 + i}'].value, M.acc_bal_end[i + 1])
    ws = wb[PF]
    for i, x in enumerate([x for x in PRICES if not (CLEAN and x[5])]):
        if x[5]:
            chk(f'配方价第 {R0 + i} 行有提示（{x[4] or x[1]}）', tx(ws[f'{PFc["tip"]}{R0 + i}'].value) != '', True)


def check_view(wb, M, name, chk):
    v = VIEWS[name]
    y, m, y0, m0, m1 = view_period(M, v)
    print(f'== view {name}: {y}-{m:02d}')
    day = dt.timedelta(days=1)
    # 月度 / 利润表
    rows = {n: month_figs(M, D(y, n, 1), eom(y, n)) for n in range(1, 13)}
    pre = month_figs(M, OPEN, y0 - day)
    ws = wb[LR]
    pos = ROWS['lr']
    for label, key, bold, _ in report13.LR_LINES:
        if label is None:
            continue
        x = pos[label]
        for n in range(1, 13):
            if key == 'RATE':
                want = '' if rows[n]['sales'] == 0 else rows[n]['gross'] / rows[n]['sales']
            else:
                want = sum(rows[n][k] for k in key.split('+'))
            chk(f'利润表 {label.strip()} {n}月', ws.cell(x, 1 + n).value, want, tol=1e-6 if key == 'RATE' else 0.006, quiet=True)
        if key != 'RATE':
            chk(f'利润表 {label.strip()} 本年合计', ws.cell(x, 14).value, sum(rows[n][k] for n in range(1, m + 1) for k in key.split('+')))
    # units
    U = {i: unit_figs(M, i, y0, m0, m1) for i in range(1, len(UNITS) + 1)}
    # 资产负债表
    acc_m1 = {i: acc_bal(M, i, m1) for i in range(1, len(M.acc) + 1)}
    acc_y0 = {i: acc_bal(M, i, y0 - day) for i in range(1, len(M.acc) + 1)}
    own = lambda i: M.acc[i - 1][1] == '私户'
    open_eq = (sum(N(a[2]) for a in M.acc) + sum(M.h0) + sum(M.o0) + SETTINGS['stock0'] - SETTINGS['cap0'])

    def bs(accb, hk, ok_, dday, ytd):
        tbd = sum(z['tbd'] for z in M.z if z['ok'] and z['date'] <= dday)
        cus = DWT['客户']
        L = {
            '货币资金': sum(b for i, b in accb.items() if not own(i)) + sum(b for i, b in accb.items() if own(i) and b > 0),
            '应收账款': sum(U[i][hk] for i in U if M.type_i[i - 1] == cus and U[i][hk] > 0),
            '预付账款': sum(U[i][hk] for i in U if M.type_i[i - 1] != cus and U[i][hk] > 0),
            '其他应收款': sum(U[i][ok_] for i in U if U[i][ok_] > 0),
            '其他应收款（待查）': max(0, tbd),
            '存货（放在厂里的自购原料、包装）': M.stock_at(dday),
            '应付账款': -sum(U[i][hk] for i in U if M.type_i[i - 1] != cus and U[i][hk] < 0),
            '预收账款': -sum(U[i][hk] for i in U if M.type_i[i - 1] == cus and U[i][hk] < 0),
            '其他应付款': -sum(U[i][ok_] for i in U if U[i][ok_] < 0),
            '其他应付款（私户垫付）': -sum(b for i, b in accb.items() if own(i) and b < 0),
            '其他应付款（待查）': max(0, -tbd),
            '实收资本': SETTINGS['cap0'] + sum(z['cap'] for z in M.z if z['ok'] and z['date'] <= dday),
            '未分配利润': open_eq + pre['net'] + ytd,
        }
        L['资产合计'] = sum(L[k] for k in ('货币资金', '应收账款', '预付账款', '其他应收款', '其他应收款（待查）',
                                           '存货（放在厂里的自购原料、包装）'))
        L['负债合计'] = sum(L[k] for k in ('应付账款', '预收账款', '其他应付款', '其他应付款（私户垫付）', '其他应付款（待查）'))
        L['所有者权益合计'] = L['实收资本'] + L['未分配利润']
        L['负债和所有者权益合计'] = L['负债合计'] + L['所有者权益合计']
        L['核对（资产－负债－权益，应为 0）'] = xr(L['资产合计'] - L['负债和所有者权益合计'], 2)
        return L
    BM = bs(acc_m1, 'h_m1', 'o_m1', m1, sum(rows[n]['net'] for n in range(1, m + 1)))
    BY = bs(acc_y0, 'h_y0', 'o_y0', y0 - day, 0)
    ws = wb[ZC]
    for label, x in ROWS['zc'].items():
        if label in BM:
            chk(f'资产负债表 {label} 月末', ws[f'B{x}'].value, BM[label])
            chk(f'资产负债表 {label} 年初', ws[f'C{x}'].value, BY[label], quiet=True)
    chk('资产负债表 核对 月末＝0', BM['核对（资产－负债－权益，应为 0）'], 0)
    # 应收汇总
    ws = wb[YS]
    ar = [i for i in U if U[i]['act_ar']]
    cols = ROWS['ys']['cols']
    for k, i in enumerate(ar):
        x = LIST0 + k
        F = U[i]
        want = {'name': UNITS[i - 1][0], 'h_m0': F['h_m0'], 'm_sale': F['m_sale'], 'm_qty': F['m_qty'], 'm_cash': F['m_cash'],
                'm_zfc': F['m_zfc'], 'h_m1': F['h_m1'], 'y_sale': F['y_sale'], '本年收款（含直付厂家）': F['y_cash'] + F['y_zfc'],
                'unpaid': F['unpaid'], 'n_unpaid': F['n_unpaid'], 'last_ord': F['last_ord'] or '', 'last_cash': F['last_cash'] or ''}
        for key, w in want.items():
            chk(f'应收汇总 {UNITS[i - 1][0]} {key}', ws[f'{cols[key]}{x}'].value, w, quiet=key not in ('h_m1',))
    chk('应收汇总 行数', sum(1 for k in range(len(UNITS)) if wb[YS][f'B{LIST0 + k}'].value not in (None, '')), len(ar))
    # 应付汇总
    ws = wb[YF]
    ap = [i for i in U if U[i]['act_ap']]
    cols = ROWS['yf']['cols']
    for k, i in enumerate(ap):
        x = LIST0 + k
        F = U[i]
        want = {'单位': UNITS[i - 1][0], '月初应付': -F['h_m0'], '本月厂商加工（配方价）': F['m_cost'], '本月厂商杂项': F['m_misc'],
                '本月采购': F['m_buy'], '本月付款': -F['m_cash'], '本月客户直付': F['m_zfm'], '月末应付（负数＝我们预付）': -F['h_m1'],
                '本年应付增加': F['y_chg'], '本年付款（含客户直付）': -F['y_cash'] + F['y_zfm']}
        for key, w in want.items():
            chk(f'应付汇总 {UNITS[i - 1][0]} {key}', ws[f'{cols[key]}{x}'].value, w, quiet=key != '月末应付（负数＝我们预付）')
    chk('应付汇总 行数', sum(1 for k in range(len(UNITS)) if wb[YF][f'B{LIST0 + k}'].value not in (None, '')), len(ap))
    # 销售汇总 (products and customers)
    ws = wb[XH]
    inr = lambda dd, lo, hi: isinstance(dd, D) and lo <= dd <= hi
    plist = []
    for p in range(1, len(M.prods) + 1):
        os_ = [o for o in M.o if o['pi'] == p]
        qy = sum(o['qty_u'] for o in os_ if o['ok'] and inr(o['du'], y0, m1))
        ay = sum(o['amt_u'] for o in os_ if inr(o['du'], y0, m1))
        cy = sum(o['cost_u'] for o in os_ if inr(o['du'], y0, m1))
        if qy or ay or cy:
            plist.append(p)
    for k, p in enumerate(plist):
        x = LIST0 + k
        os_ = [o for o in M.o if o['pi'] == p]
        feed = M.prod_cat[p - 1] == CPT['饲料']
        am = sum(o['amt_u'] for o in os_ if inr(o['du'], m0, m1))
        cm = sum(o['cost_u'] for o in os_ if inr(o['du'], m0, m1))
        gm = sum(o['amt_u'] for o in os_ if o['cost_ok'] and inr(o['du'], m0, m1)) - cm
        ay = sum(o['amt_u'] for o in os_ if inr(o['du'], y0, m1))
        gy = sum(o['amt_u'] for o in os_ if o['cost_ok'] and inr(o['du'], y0, m1)) - sum(o['cost_u'] for o in os_ if inr(o['du'], y0, m1))
        chk(f'销售汇总 {M.prod_names[p - 1]} 名称', ws[f'B{x}'].value, M.prod_names[p - 1], quiet=True)
        chk(f'销售汇总 {M.prod_names[p - 1]} 本月货款', ws[f'E{x}'].value, am, quiet=True)
        chk(f'销售汇总 {M.prod_names[p - 1]} 本月毛利', ws[f'G{x}'].value, gm if feed else '（按采购算）', quiet=True)
        chk(f'销售汇总 {M.prod_names[p - 1]} 本年货款', ws[f'I{x}'].value, ay, quiet=True)
        chk(f'销售汇总 {M.prod_names[p - 1]} 本年毛利', ws[f'K{x}'].value, gy if feed else '（按采购算）')
    for k, i in enumerate(ar):
        x = LIST0 + k
        F = U[i]
        chk(f'销售汇总 客户 {UNITS[i - 1][0]} 本年毛利', ws[f'S{x}'].value, F['y_camt'] - F['y_ocost'], quiet=True)
        chk(f'销售汇总 客户 {UNITS[i - 1][0]} 本月货款', ws[f'O{x}'].value, F['m_sale'], quiet=True)
    # 资金汇总
    ws = wb[ZB]
    for i, a in enumerate(M.acc, 1):
        x = ROWS['zb']['row0'] + i - 1
        yi, yo = acc_flow(M, i, y0, m1)
        mi, mo = acc_flow(M, i, m0, m1)
        for c, w in (('D', acc_y0[i]), ('E', yi), ('F', yo), ('G', acc_bal(M, i, m0 - day)), ('H', mi), ('I', mo), ('J', acc_m1[i]),
                     ('K', M.acc_bal_end[i])):
            chk(f'资金汇总 {a[0]} {c}', ws[f'{c}{x}'].value, w, quiet=c != 'J')
    for n in range(1, 13):
        x = ROWS['zb']['m0'] + n
        chk(f'资金汇总 {n}月 收入', ws[f'D{x}'].value, rows[n]['cash_in'], quiet=True)
        chk(f'资金汇总 {n}月 支出', ws[f'E{x}'].value, rows[n]['cash_out'], quiet=True)
    # 费用汇总
    ws = wb[FH]
    lst = [j for j in range(1, len(M.cats) + 1) if M.cat_kind[j - 1] in (KIND['成本'], KIND['费用'], KIND['收入'])]
    for k, j in enumerate(lst):
        x = ROWS['fh']['row0'] + k
        chk(f'费用汇总 {M.cat_names[j - 1]} 名称', ws[f'A{x}'].value, M.cat_names[j - 1], quiet=True)
        for n in range(1, 13):
            want = sum(z['pl_amt'] for z in M.z if z['cai'] == j and z['kind'] in (3, 4, 5) and inr(z['date'], D(y, n, 1), eom(y, n)))
            chk(f'费用汇总 {M.cat_names[j - 1]} {n}月', ws.cell(x, 2 + n).value, want, quiet=True)
    # 首页
    ws = wb[HOME]
    ym = rows[m]
    yy = {k: sum(rows[n][k] for n in range(1, m + 1)) for k in rows[1]}
    for x, key in zip(range(7, 16), ['qty', 'sales', 'cogs', 'gross', 'RATE', 'e_sell+e_admin+e_fin+e_tax', 'oth', 'net', 'og']):
        for c, src in (('B', ym), ('C', yy)):
            want = ('' if src['sales'] == 0 else src['gross'] / src['sales']) if key == 'RATE' else sum(src[k] for k in key.split('+'))
            chk(f'首页 {key} {c}', ws[f'{c}{x}'].value, want, tol=1e-6 if key == 'RATE' else 0.006, quiet=True)
    for x, label in zip(range(7, 14), ['货币资金', '应收账款', '预收账款', '应付账款', '预付账款', '存货（放在厂里的自购原料、包装）',
                                       '其他应付款（私户垫付）']):
        chk(f'首页 月末 {label}', ws[f'F{x}'].value, BM[label], quiet=True)
    a0 = ROWS['home']['alert0']
    chk('首页 订单还没配方价（笔）', ws[f'B{a0 + 1}'].value,
        sum(1 for o in M.o if o['ok'] and o['cat'] == CPT['饲料'] and not o['cost_ok']))
    chk('首页 资金台帐待查（笔）', ws[f'B{a0 + 2}'].value, sum(1 for z in M.z if z['ok'] and z['kind'] == 0))
    chk('首页 订单还没收清（金额）', ws[f'C{a0 + 5}'].value, sum(o['unpaid'] for o in M.o))
    check_kj(wb, M, v, U, m0, m1)
    check_cj(wb, M, v, m0, m1)


def check_kj(wb, M, v, U, m0, m1):
    ws = wb[KJ]
    name, d0, d1 = v['kj']
    d0 = d0 or m0
    d1 = d1 or m1
    if name is None:
        name = next(UNITS[i - 1][0] for i in sorted(U) if U[i]['act_ar'])
    i = M.unit_names.index(name) + 1
    day = dt.timedelta(days=1)
    open_ = xr(M.h0[i - 1] + h_change(M, i, None, d0 - day), 2)
    lines = []
    for k, o in enumerate(M.o, 1):
        if o['ci'] == i and o['ok'] and d0 <= o['du'] <= d1:
            lines.append((ser(o['du']) * 100000 + k, 'o', o))
    for j, z in enumerate(M.z, 1):
        if z['kind'] == KIND['收付款'] and z['ui'] == i and d0 <= z['date'] <= d1:
            lines.append((ser(z['date']) * 100000 + 50000 + j, 'z', z))
    for k, f in enumerate(M.f, 1):
        if f['ok'] and f['ci'] == i and d0 <= f['du'] <= d1:
            lines.append((ser(f['du']) * 100000 + 90000 + k, 'f', f))
    lines.sort(key=lambda t: t[0])
    sale = sum(t[2]['amt_u'] for t in lines if t[1] == 'o')
    recv = sum(t[2]['net'] for t in lines if t[1] == 'z') + sum(t[2]['amt_u'] for t in lines if t[1] == 'f')
    chk = CHK[0]
    vc = ROWS['kj_cols']['val']
    pos = ROWS['kj']
    print(f'  客户结算单 {name} {d0}～{d1}: {len(lines)} 行')
    chk('客户结算单 期初', ws[f'{vc}{pos["客户期初"]}'].value, open_)
    chk('客户结算单 本期货款', ws[f'{vc}{pos["客户本期货款"]}'].value, sale)
    chk('客户结算单 本期收款', ws[f'{vc}{pos["客户本期收款"]}'].value, recv)
    chk('客户结算单 期末', ws[f'{vc}{pos["客户期末"]}'].value, xr(open_ + sale - recv, 2))
    chk('客户结算单 大写', ws['I8'].value, ('（预收）' if open_ + sale - recv < 0 else '') + cn_upper(xr(open_ + sale - recv, 2)))
    bal = open_
    for n, (key, kind, row) in enumerate(lines):
        x = stmt_line0() + n
        g = lambda c: ws[f'{c}{x}'].value
        lab = f'客户结算单第 {n + 1} 行'
        chk(lab + ' 日期', g('B'), D.fromordinal(EPOCH.toordinal() + key // 100000), quiet=True)
        if kind == 'o':
            bal += row['amt_u']
            chk(lab + ' 产品', tx(g('C')), tx(row.get('prod')), quiet=True)
            chk(lab + ' 金额', g('G'), row['amt_u'], quiet=True)
            note = tx(row.get('note'))
            if isinstance(row.get('pick'), D) and row['pick'] != row['date']:
                note += ('，' if note else '') + f'订货 {row["date"].month}月{row["date"].day}日'
            chk(lab + ' 备注', tx(g('J')), note, quiet=True)
        elif kind == 'z':
            bal -= row['net']
            desc = ('退款' if row['net'] < 0 else '收款') + (f'：{row["memo"]}' if tx(row.get('memo')) else '')
            chk(lab + ' 摘要', tx(g('C')), desc, quiet=True)
            chk(lab + ' 收款', g('H'), row['net'], quiet=True)
            chk(lab + ' 备注', tx(g('J')), row['acct'] + (f'，{row["note"]}' if tx(row.get('note')) else ''), quiet=True)
        else:
            bal -= row['amt_u']
            chk(lab + ' 摘要', tx(g('C')), f'直付厂家（{M.unit_names[row["mi"] - 1]}）', quiet=True)
            chk(lab + ' 收款', g('H'), row['amt_u'], quiet=True)
        chk(lab + ' 余额', g('I'), xr(bal, 2), quiet=True)
    x = stmt_line0() + len(lines)
    chk('客户结算单 本期合计行', tx(ws[f'B{x}'].value), '本期合计')
    chk('客户结算单 本期合计 期末', ws[f'I{x}'].value, xr(open_ + sale - recv, 2))


def stmt_line0():
    import stmt13
    return stmt13.LINE0


def check_cj(wb, M, v, m0, m1):
    import stmt13
    ws = wb[CJ]
    chk = CHK[0]
    name, d0, d1 = v['cj']
    d0 = d0 or m0
    d1 = d1 or m1
    i = M.unit_names.index(name) + 1
    day = dt.timedelta(days=1)
    open_ = -xr(M.h0[i - 1] + h_change(M, i, None, d0 - day), 2)
    groups = {}
    for o in M.o:
        if o['ok'] and o['mi'] == i and d0 <= o['du'] <= d1:
            gid = o['pi'] * 10 ** 7 + (int(xr(o['cprice'] * 100, 0)) if o['cost_ok'] else 0)
            g = groups.setdefault(gid, dict(qty=0, amt=0, n=0))
            g['qty'] += o['qty_u']
            g['amt'] += o['cost_u']
            g['n'] += 1
    misc = sorted([(ser(x['du']) * 1000 + k, x) for k, x in enumerate(M.x, 1) if x['ok'] and x['mi'] == i and d0 <= x['du'] <= d1],
                  key=lambda t: t[0])
    buy = sum(b['amt_u'] for b in M.b if b['ok'] and b['si'] == i and d0 <= b['du'] <= d1)
    pays = sorted([(ser(z['date']) * 10000 + j, 'z', z) for j, z in enumerate(M.z, 1)
                   if z['kind'] == KIND['收付款'] and z['ui'] == i and d0 <= z['date'] <= d1]
                  + [(ser(f['du']) * 10000 + 5000 + k, 'f', f) for k, f in enumerate(M.f, 1) if f['ok'] and f['mi'] == i and d0 <= f['du'] <= d1],
                  key=lambda t: t[0])
    prod_amt = sum(g['amt'] for g in groups.values())
    misc_amt = sum(x['amt_u'] for _, x in misc)
    paid = sum(t[2]['h'] if t[1] == 'z' else t[2]['amt_u'] for t in pays)
    due = prod_amt + misc_amt + buy
    end = xr(open_ + due - paid, 2)
    print(f'  厂商结算单 {name} {d0}～{d1}: {len(groups)} 个品种, {len(misc)} 杂项, {len(pays)} 笔付款')
    vc = ROWS['cj_cols']['val']
    pos = ROWS['cj']
    for k, w in (('厂商期初', open_), ('厂商产品', prod_amt), ('厂商杂项', misc_amt), ('厂商采购', buy), ('厂商付款', paid),
                 ('厂商期末', end)):
        chk(f'厂商结算单 {k}', ws[f'{vc}{pos[k]}'].value, w)
    chk('厂商结算单 缺价笔数', ws[f'{vc}{pos["厂商缺价笔数"]}'].value,
        sum(1 for o in M.o if o['ok'] and o['mi'] == i and d0 <= o['du'] <= d1 and not o['cost_ok']))
    x = stmt13.CL0
    for gid in sorted(groups):
        g = groups[gid]
        pi, pc = gid // 10 ** 7, gid % 10 ** 7
        lab = f'厂商结算单 {M.prod_mname[pi - 1]} @{pc / 100}'
        chk(lab + ' 品名', tx(ws[f'C{x}'].value), M.prod_mname[pi - 1], quiet=True)
        chk(lab + ' 数量', ws[f'D{x}'].value, g['qty'], quiet=True)
        chk(lab + ' 配方价', ws[f'F{x}'].value, '未填' if pc == 0 else pc / 100, quiet=True)
        chk(lab + ' 金额', ws[f'G{x}'].value, g['amt'], quiet=True)
        note = f'订单 {g["n"]} 笔' + (f'（{M.prod_names[pi - 1]}）' if M.prod_names[pi - 1] != M.prod_mname[pi - 1] else '')
        chk(lab + ' 备注', tx(ws[f'H{x}'].value), note, quiet=True)
        x += 1
    chk('厂商结算单 产品合计', ws[f'G{x}'].value, prod_amt)
    x += 1
    for _, mrow in misc:
        chk(f'厂商结算单 杂项 {mrow["item"][:10]}', ws[f'G{x}'].value, mrow['amt_u'], quiet=True)
        x += 1
    if misc:
        chk('厂商结算单 杂项小计', ws[f'G{x}'].value, misc_amt)
        x += 1
    if abs(buy) > 0.005:
        chk('厂商结算单 采购', ws[f'G{x}'].value, buy)
        x += 1
    chk('厂商结算单 本期应付合计', ws[f'G{x}'].value, due)
    x += 2
    chk('厂商结算单 上期结转', ws[f'G{x}'].value, open_)
    x += 1
    for _, kind, row in pays:
        want = row['h'] if kind == 'z' else row['amt_u']
        desc = (f'客户直付（{M.unit_names[row["ci"] - 1]}）' if kind == 'f'
                else ('厂商退款（' if row['h'] < 0 else '付款（') + row['acct'] + '）')
        chk(f'厂商结算单 付款 {desc}', ws[f'G{x}'].value, want, quiet=True)
        chk(f'厂商结算单 付款 {desc} 摘要', tx(ws[f'C{x}'].value), desc, quiet=True)
        x += 1
    chk('厂商结算单 本期付款合计', ws[f'G{x}'].value, paid)
    chk('厂商结算单 期末应付', ws[f'G{x + 1}'].value, end)


def cn_upper(x):
    """人民币大写, the way LibreOffice / Excel write TEXT(n,"[DBNum2][$-804]0"): 零 only for zeros inside a 4-digit group or the
    leading zeros of a lower group (103600 → 壹拾万叁仟陆佰, 100100 → 壹拾万零壹佰)"""
    digits = '零壹贰叁肆伍陆柒捌玖'
    c = int(xr(abs(x) * 100, 0))
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10

    def num(n):
        groups = []
        while n:
            groups.append(n % 10000)
            n //= 10000
        out = ''
        for gi in range(len(groups) - 1, -1, -1):
            v = groups[gi]
            if v == 0:
                continue
            ds = str(v) if gi == len(groups) - 1 else str(v).rjust(4, '0')
            pending, seen = False, False
            for p_, ch in enumerate(ds):
                if ch == '0':
                    if seen or gi != len(groups) - 1:
                        pending = True
                    continue
                if pending and (seen or out):
                    out += '零'
                pending = False
                seen = True
                out += digits[int(ch)] + ['', '拾', '佰', '仟'][len(ds) - 1 - p_]
            out += ['', '万', '亿'][gi]
        return out
    if c == 0:
        return '零元整'
    s = (num(yuan) + '元') if yuan > 0 else ''
    if c % 100 == 0:
        return s + '整'
    s += (digits[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    s += (digits[fen] + '分') if fen > 0 else '整'
    return s


CHK = []


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    res = []
    chk = checker(res)
    CHK[:] = [chk]
    M = model()
    for n_ in ('v1', 'v2', 'v3'):
        wb = load_view(recalc, outdir, n_, reuse)
        if n_ == 'v1':
            check_entry(wb, M, chk)
        check_view(wb, M, n_, chk)
    n_ok = sum(res)
    print(f'\n{n_ok}/{len(res)} ok')
    return n_ok == len(res)


if __name__ == '__main__':
    if '--pair' in sys.argv:       # the two linked books with the synthetic data (示范 with --clean, and for linkcheck13.py)
        import build13
        CLEAN = '--clean' in sys.argv
        VIEW.update(VIEWS['v2'] if not CLEAN else dict(b4=2026, d4=3, kj=('客户甲', None, None), cj=('金鼎', None, None)))
        build13.main(sys.argv[2], sys.argv[1], fill=lambda wb: fill_entry(wb, CLEAN), fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
