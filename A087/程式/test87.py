"""Synthetic test of A087: 开账 2025-10-01, six months (2025-10 .. 2026-03) of four business lines: orders on the shops of the
four companies (自有, 他方过单 净额, 同行介绍, 我方过单; a 窗帘 order sold through a 家纺 shop and a 家具 order through 山业齐心 pay
内部扣点; returns; an order whose 收入确认日 is later; a pre-开账 order with 期初应收; an order with lines of two 业务线), customer
receipts (one per order, one receipt split over three orders in 资金分配, receipts without an order), supplier payments,
a private account paying three 业务线 at once (资金分配), direct order costs, 业务线 expenses, 共同 office costs and income
(split by month ratios that change in 2026-01), tax, 往来, loans, shareholders, internal transfers between accounts of different
units, 费用登记 (暂估 replaced by 实际, an open 暂估, staff reimbursement, a 共同 accrual, rebate income accrued), 期初余额,
invoices, plus rows typed wrong. Every report (首页, 利润表, 业务线经营, 月度利润, 资产负债表, 订单利润, 应收账款, 客户分析,
往来余额, 资金报表, 共同费用分摊, 发票汇总, 利润与现金差异) and the entry book's own figures (hints, running balances, balances of
accounts and 往来单位, 暂估 status) are compared with an independent Python model.
Three looks: 2025-12 (订单利润 本月, 客户分析 本年, 月度利润 合计), 2026-03 (本年, 本月, 家纺非主营), 2026-02 with 税费口径＝实缴
(本月, 本年, 家具).
usage: test87.py <recalc.py> <输出资料夹> [--reuse]
       test87.py <recalc.py> <输出资料夹> --pair [--clean]   (the two linked books with these data; --clean = 示范)"""
import datetime as dt
import os
import random
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout87 import *
import presets87 as P
import report87
import ledger87 as LG
from rbase87 import ROWS, BUCKETS, HOME, LR, YW, YD, ZC, DLR, YS, KF, WL, ZB, FT, FPH, CX, UDG, MDG, N_ACC, N_DW

D = dt.date
K = KIND
OPEN = D(2025, 10, 1)
CLOSED = D(2025, 12, 31)
CLEAN = False
TAXMODE = 1


def xr(x, n=2):
    """Excel ROUND (half away from zero)"""
    q = Decimal(1).scaleb(-n)
    return float(Decimal(repr(float(x))).quantize(q, rounding=ROUND_HALF_UP)) if x >= 0 else -xr(-x, n)


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if isnum(v) else 0


def tx(v):
    return '' if v is None else str(v).strip()


def ym(d):
    return d.year * 100 + d.month


def eom(y, m):
    return D(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)


def first_of(d):
    return D(d.year, d.month, 1)


# ============================================================================= the made-up books
ACC_OPEN = {'山业公账（工行）': 300000, '爱的港湾公账（上饶银行）': 200000, '合轩俪公账（工行）': 120000, '现金（家纺）': 30000,
            '亚百亚公账': 400000, '亚百亚私账5399': 20000, '窗帘专用私账（工行7325）': 80000, '现金（窗帘）': 5000,
            '建行（办公室）': 30000, '现金（办公室）': 5000}
EXTRA_PARTIES = [('刘老板', '借款方', '家纺')]
ALIASES = [('南昌供电段行办', '中国铁路南昌局集团有限公司南昌供电段')]
RATIOS = [(None, 0.3, 0.2, 0.3, 0.2, '开账起'), (D(2026, 1, 1), 0.25, 0.25, 0.3, 0.2, '2026 年起')]
CUSTOMERS = ['中国铁路南昌局集团有限公司南昌供电段', '南昌供电段行办', '鹰潭工务机械段', '南昌电务段', '南昌车辆段', '萍乡工务段',
             '福州房建公寓段工会', '重庆工电段', '南昌客运段', '向塘西车站']
SHOPS_OF = {'家纺': ['合轩俪顾享家', '爱的港湾百纳千禧', '山业齐心'], '非主营': ['阳采', '山业京东', '得力'],
            '家具': ['亚百亚红缅', '山业居萃缘', '山业齐心'], '窗帘': ['合轩俪顾享家', '爱的港湾百纳千禧', '山业梦佳莉']}
SUPS_OF = {'家纺': ['梦洁家纺', '美舒特'], '非主营': ['圆圆日化', '多喜爱'], '家具': ['屿木', '金业'], '窗帘': ['金灿布艺', '淑菲布艺']}
ITEMS_OF = {'家纺': [('顾享家全棉三件套', 249), ('羽丝绒被芯', 208), ('枕芯', 48)], '非主营': [('复印纸A4', 17.9), ('一次性餐盒', 180)],
            '家具': [('办公桌', 1075), ('办公椅', 298), ('文件柜', 1185)], '窗帘': [('遮光窗帘（米）', 129), ('百叶窗帘（平方米）', 169)]}
ACC_OF_SHOP = {'合轩俪顾享家': '合轩俪公账（工行）', '爱的港湾百纳千禧': '爱的港湾公账（上饶银行）', '山业齐心': '山业公账（工行）',
               '阳采': '山业公账（工行）', '山业京东': '山业公账（工行）', '得力': '山业公账（工行）', '亚百亚红缅': '亚百亚公账',
               '山业居萃缘': '山业公账（工行）', '山业梦佳莉': '山业公账（工行）'}
PAY_ACC = {'家纺': '爱的港湾公账（上饶银行）', '非主营': '山业公账（工行）', '家具': '亚百亚公账', '窗帘': '窗帘专用私账（工行7325）'}
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
LAST = D(2026, 3, 31)

# order line tuple: dict keys = DD_INPUT (missing = None) + 'hint' (substring the 问题提示 must contain; None = empty)


def L(**k):
    base = {key: None for key in DD_INPUT}
    base.update(k)
    base.setdefault('hint', None)
    return base


def gen_orders(rnd):
    out = []
    n = 0
    for y, m in MONTHS:
        for line, cnt in (('家纺', 3), ('非主营', 2), ('家具', 2), ('窗帘', 2)):
            for _ in range(cnt):
                n += 1
                d = D(y, m, rnd.randint(1, 26))
                shop = rnd.choice(SHOPS_OF[line])
                btype = '自有'
                if line == '家纺' and shop == '山业齐心' and rnd.random() < 0.5:
                    btype = '他方过单'
                elif line == '家具' and rnd.random() < 0.3:
                    btype = '同行介绍'
                elif line == '非主营' and rnd.random() < 0.3:
                    btype = '我方过单'
                no = f'12{d:%y%m%d}{rnd.randint(100000, 999999)}'
                cus = rnd.choice(CUSTOMERS)
                done = '是' if d < D(2026, 1, 1) or rnd.random() < 0.4 else None
                for k in range(rnd.choice([1, 1, 2])):
                    item, price = rnd.choice(ITEMS_OF[line])
                    qty = rnd.choice([10, 20, 30, 50, 80])
                    amt = xr(qty * price)
                    row = L(line=line, date=d, cus=cus, shop=shop, no=no, item=item, qty=qty, price=price, btype=btype, done=done)
                    if btype == '他方过单':
                        row['c1'] = xr(amt * 0.95)
                    else:
                        row['c1'] = xr(amt * rnd.choice([0.35, 0.45, 0.55]))
                        row['sup'] = rnd.choice(SUPS_OF[line] + [None])
                        if line in ('窗帘', '家具'):
                            row['c3'] = rnd.choice([0, 60, 120, 200])
                        if line == '窗帘':
                            row['c2'] = xr(qty * 8)
                            row['c5'] = xr(qty * 4.5)
                        if rnd.random() < 0.4:
                            row['c4'] = rnd.choice([15, 30, 65])
                    out.append(row)
    return out


SPECIAL_ORDERS = [
    # 开账以前的订单：只用来对回款（期初应收 8000）
    L(line='家纺', date=D(2025, 9, 15), cus='南昌电务段', shop='合轩俪顾享家', no='1250915100000001', item='三件套', qty=10, price=800,
      btype='自有', c1=3000, done='是', hint='开账以前的订单'),
    # 收入确认日比下单日期晚
    L(line='家具', date=D(2025, 12, 28), rdate=D(2026, 1, 5), cus='向塘西车站', shop='亚百亚红缅', no='1251228100000002', item='更衣柜',
      qty=12, price=2150, btype='自有', sup='屿木', c1=14000, c3=600, done='是'),
    # 窗帘用家纺的店卖：内部扣点 12% 给家纺
    L(line='窗帘', date=D(2025, 11, 10), cus='南昌车辆段', shop='合轩俪顾享家', no='1251110100000003', item='顾享家窗帘', qty=90,
      price=13.9, btype='自有', sup='金灿布艺', c1=280.25, c2=119, c3=60, c4=15, c5=35, done='是'),
    # 家具用山业齐心：平台费 5%、内部扣点 2.5% 给家纺
    L(line='家具', date=D(2026, 1, 13), cus='鹰潭工务机械段', shop='山业齐心', no='LINK20260113340000147', pno='1260112085100330',
      item='储物卡座', qty=14, price=960, btype='自有', sup='屿木', c1=6100, c4=132, done='是'),
    # 他方过单（净额）
    L(line='家纺', date=D(2026, 1, 30), cus='重庆工电段', shop='山业齐心', no='1260130104603168', item='加厚保护套', qty=10, price=158,
      btype='他方过单', c1=1501, done='是'),
    # 两行的订单 + 后来退货一行（负数）
    L(line='非主营', date=D(2025, 12, 5), cus='南昌客运段', shop='阳采', no='RO251205090235195731', item='复印纸A4', qty=100, price=17.9,
      btype='自有', sup='圆圆日化', c1=1200, done='是'),
    L(line='非主营', date=D(2025, 12, 5), cus='南昌客运段', shop='阳采', no='RO251205090235195731', item='一次性餐盒', qty=10, price=180,
      btype='自有', sup='圆圆日化', c1=800, done='是'),
    L(line='非主营', date=D(2026, 1, 8), cus='南昌客运段', shop='阳采', no='RO251205090235195731', item='退货：一次性餐盒', qty=-2,
      price=180, btype='退单', sup='圆圆日化', c1=-160, done='是'),
    # 还没有任何成本（待核）
    L(line='窗帘', date=D(2026, 3, 18), cus='萍乡工务段', shop='山业梦佳莉', no='线下2026-001', item='窗帘测量安装', qty=1, price=3600,
      btype='线下订单', c7=0, ic=0),
    # 金额手改、平台费手填 0
    L(line='家纺', date=D(2026, 2, 9), cus='南昌供电段行办', shop='爱的港湾百纳千禧', no='1260209100000006', item='枕芯', qty=30, price=48,
      amt=1400, btype='自有', sup='梦洁家纺', c1=420, done='是', hint='注意：金额≠数量×单价'),
    # 有一笔暂估费用还没冲（订单利润是暂估）
    L(line='窗帘', date=D(2026, 2, 20), cus='福州房建公寓段工会', shop='爱的港湾百纳千禧', no='1260220100000007', item='百叶窗帘（平方米）',
      qty=40, price=169, btype='自有', sup='淑菲布艺', c1=2200, c2=320, c5=180, done='是'),
    # 店铺不在表里、没填业务类型（注意）
    L(line='非主营', date=D(2026, 3, 3), cus='南昌电务段', shop='广东瑞祥实业有限公司', no='1260303100000008', item='餐盒', qty=12, price=160,
      sup='圆圆日化', c1=876, done='是', hint='注意：下单店铺不在'),
]
BAD_ORDERS = [
    L(line='家纺', date=D(2026, 1, 20), cus='南昌车辆段', shop='合轩俪顾享家', no='1260120100000009', item='三件套', qty=4, price=249,
      btype='自有', c1=400, hint=None),
    L(line='窗帘', date=D(2026, 1, 20), cus='南昌车辆段', shop='合轩俪顾享家', no='1260120100000009', item='窗帘', qty=10, price=13.9,
      btype='自有', c1=50, hint='同一个订单号只能一条业务线'),
    L(line='床品', date=D(2026, 2, 2), cus='南昌车辆段', shop='合轩俪顾享家', no='1260202100000010', item='床单', qty=3, price=99,
      hint='业务线只能选'),
    L(line='家纺', date=D(2026, 2, 3), cus='南昌车辆段', shop='合轩俪顾享家', no=None, item='床单', qty=3, price=99, hint='没填订单号'),
    L(line='家具', date=D(2026, 2, 4), cus='南昌车辆段', shop='亚百亚红缅', no='1260204100000011', item='桌子', qty=None, price=None,
      hint='没有金额'),
    L(line='家纺', date=D(2026, 2, 5), cus='南昌车辆段', shop='合轩俪顾享家', no='1260205100000012', item='被芯', qty=2, price=208,
      btype='普通单', hint='业务类型不在'),
]


def F(**k):
    base = {key: None for key in FY_INPUT}
    base.update(k)
    base.setdefault('hint', None)
    return base


def Z(**k):
    base = {key: None for key in ZJ_INPUT}
    base.update(k)
    base.setdefault('hint', None)
    return base


def A(**k):
    base = {key: None for key in FP_INPUT}
    base.update(k)
    base.setdefault('hint', None)
    return base


def Q(**k):
    base = {key: None for key in QC_INPUT}
    base.update(k)
    base.setdefault('hint', None)
    return base


FY_ROWS = [
    F(date=D(2025, 11, 30), month=D(2025, 11, 1), no='1251110100000003', cat='平台扣费', amt=300, state='暂估', eno='Z001',
      memo='平台后扣的费用先暂估'),
    F(date=D(2026, 1, 10), month=D(2025, 11, 1), no='1251110100000003', cat='平台扣费', amt=320, state='实际', eno='Z001',
      memo='平台扣费实际', hint='注意：补登到已结账的月份'),
    F(date=D(2026, 2, 28), no='1260220100000007', cat='安装费', amt=500, state='暂估', eno='Z002', memo='安装尾款还没结'),
    F(date=D(2025, 11, 20), line='家纺', cat='差旅费', amt=650, party='陈正', memo='陈正出差垫付'),
    F(date=D(2026, 1, 31), line='共同', cat='办公室租金', amt=3000, party='房东', memo='一月房租（二月付）'),
    F(date=D(2026, 1, 25), no='1251228100000002', cat='订单货款（直接付）', amt=2000, party='屿木', memo='月底补的进项成本'),
    F(date=D(2026, 2, 15), line='非主营', cat='返点收入', amt=800, party='阳采', memo='阳采返点（还没收）'),
    F(date=D(2025, 9, 30), line='家纺', cat='快递费', amt=50, hint='开账以前的'),
]
FY_BAD = [
    F(date=D(2026, 2, 1), line='家纺', amt=100, hint='没选费用类别'),
    F(date=D(2026, 2, 1), line='家纺', cat='税费', amt=100, hint='费用登记只能选'),
    F(date=D(2026, 2, 1), line='床品', cat='快递费', amt=100, hint='业务线只能选'),
    F(date=D(2026, 2, 1), no='9999', cat='安装费', amt=100, hint='订单号不在'),
]

QC_ROWS = [
    Q(line='家纺', item='应收账款', no='1250915100000001', amt=8000),
    Q(line='家具', item='应收账款', amt=12000, note='开账前的应收（没分订单）'),
    Q(line='家纺', item='应付账款', party='梦洁家纺', amt=6000),
    Q(line='家具', item='预付账款', party='屿木', amt=3000),
    Q(line='窗帘', item='其他应收', party='房东', amt=2000),
    Q(line='家纺', item='借款', party='刘老板', amt=50000),
    Q(line='家具', item='股东投入', amt=100000),
    Q(line='窗帘', item='板块往来', amt=5000),
    Q(line='家纺', item='板块往来', amt=-5000),
    Q(line='家纺', item='应交税费', amt=3000),
]
QC_BAD = [Q(line='家纺', amt=100, hint='没选项目'), Q(line='床品', item='应收账款', amt=100, hint='业务线只能选')]

XP_ROWS = [  # date, comp, cus, no, ono, line, total, rate, kind, state
    dict(date=D(2025, 12, 10), comp='山业', cus='南昌客运段', no='26360000000000000001', ono='RO251205090235195731', total=3590, rate=0.13,
         kind='专票', state='正常'),
    dict(date=D(2026, 1, 20), comp='亚百亚', cus='向塘西车站', no='26360000000000000002', ono='1251228100000002', total=15000, rate=0.13,
         kind='专票', state='正常'),
    dict(date=D(2026, 1, 20), comp='亚百亚', cus='向塘西车站', no='26360000000000000002', ono=None, line='家具', total=10800, rate=0.13,
         kind='专票', state='正常'),
    dict(date=D(2026, 2, 5), comp='合轩俪', cus='南昌车辆段', no='26360000000000000003', ono=None, line='窗帘', total=1251, rate=0.13,
         kind='普票', state='作废'),
    dict(date=D(2026, 3, 1), comp='山业', cus='南昌客运段', no='26360000000000000004', ono='RO251205090235195731', total=-360, rate=0.13,
         kind='专票', state='正常'),
]
JP_ROWS = [  # date, comp, sup, no, ono, line, total, rate, kind, auth, state
    dict(date=D(2025, 12, 31), comp='亚百亚', sup='屿木', no='36000001', ono='1251228100000002', total=14000, rate=0.13, kind='专票',
         auth='已认证', state='正常'),
    dict(date=D(2026, 1, 31), comp='爱的港湾', sup='梦洁家纺', no='36000002', ono=None, line='家纺', total=5000, rate=0.13, kind='专票',
         auth='未认证', state='正常'),
    dict(date=D(2026, 2, 28), comp='山业', sup='圆圆日化', no='36000003', ono=None, line='非主营', total=2000, rate=0.13, kind='专票',
         auth='已认证', state='正常'),
]


def arx_of(rows, no):
    """what the platform pays for this order (lines' amount - 平台费)"""
    tot = 0
    for o in rows:
        if tx(o['no']) == no and o['line'] in LINES:
            amt = o['amt'] if o['amt'] is not None else xr(o['qty'] * o['price'])
            shop = SHOP.get(o['shop'])
            rate = shop['rate_u'] if shop else 0
            c7 = o['c7'] if o['c7'] is not None else xr(amt * rate)
            tot += amt - c7
    return xr(tot)


def gen():
    rnd = random.Random(87)
    orders = gen_orders(rnd) + SPECIAL_ORDERS + ([] if CLEAN else BAD_ORDERS)
    cash, alloc = [], []
    # ---- receipts: one per order (some partial), one receipt for three orders through 资金分配
    seen = []
    for o in orders:
        if o in BAD_ORDERS or o['no'] in seen or o['no'] in (None, '1250915100000001', '线下2026-001'):
            continue
        seen.append(o['no'])
    group = [nn for nn in seen if nn.startswith('12512')][:3]
    for nn in seen:
        first = next(o for o in orders if o['no'] == nn)
        d = (first['rdate'] or first['date']) + dt.timedelta(days=rnd.randint(30, 70))
        if d > LAST or nn in group:
            continue
        amt = arx_of(orders, nn)
        if amt <= 0:
            continue
        if rnd.random() < 0.15:
            amt = xr(amt * 0.9)
        cash.append(Z(date=d, acct=ACC_OF_SHOP.get(first['shop'], PAY_ACC[first['line']]), inc=amt, cat='销售回款', no=nn,
                      memo=f'{first["cus"]}货款'))
    tot = sum(arx_of(orders, nn) for nn in group)
    cash.append(Z(date=D(2026, 2, 10), acct='山业公账（工行）', inc=xr(tot), cat='销售回款', memo='齐心一次付了三个订单', sn='QX202602'))
    for nn in group:
        alloc.append(A(sn='QX202602', no=nn, amt=arx_of(orders, nn)))
    cash.append(Z(date=D(2025, 10, 20), acct='合轩俪公账（工行）', inc=8000, cat='销售回款', no='1250915100000001', memo='开账前订单的回款'))
    cash.append(Z(date=D(2026, 3, 20), acct='爱的港湾公账（上饶银行）', inc=1000, cat='销售回款', line='家纺', memo='客户预付定金（还没下单）',
                  hint='注意：回款没填订单号'))
    cash.append(Z(date=D(2026, 3, 25), acct='窗帘专用私账（工行7325）', out=200, cat='销售回款', no='1251110100000003', memo='退客户差价'))
    # ---- supplier payments: what each one was owed last month (货物、加工)
    owe = defaultdict(float)
    unspec = defaultdict(float)
    for o in orders:
        if o in BAD_ORDERS or o['line'] not in LINES or o['no'] is None:
            continue
        d = o['rdate'] or o['date']
        if d < OPEN:
            continue
        amt = o['amt'] if o['amt'] is not None else xr(o['qty'] * o['price'])
        if o['sup']:
            owe[(o['sup'], o['line'], d.year, d.month)] += N(o['c1']) + N(o['c2'])
        else:
            unspec[(o['line'], d.year, d.month)] += N(o['c1']) + N(o['c2'])
        unspec[(o['line'], d.year, d.month)] += N(o['c3']) + N(o['c4']) + N(o['c5']) + N(o['c6'])
    for n_, (y, m) in enumerate(MONTHS[1:]):
        py, pm = MONTHS[n_]
        for (sup, line, yy, mm), v in sorted(owe.items()):
            if (yy, mm) == (py, pm) and v > 0:
                cash.append(Z(date=D(y, m, 8), acct=PAY_ACC[line], out=xr(v), cat='付货款', party=sup, memo=f'付{sup}{pm}月货款'))
        for (line, yy, mm), v in sorted(unspec.items()):
            if (yy, mm) == (py, pm) and v > 0:
                cash.append(Z(date=D(y, m, 9), acct=PAY_ACC[line], out=xr(v), cat='付安装费', line=line, memo=f'付{pm}月安装、物流（{line}）',
                              hint='（付款没填往来单位'))
    # ---- monthly expenses, 共同 office, tax, transfers
    for y, m in MONTHS:
        cash += [
            Z(date=D(y, m, 12), acct='爱的港湾公账（上饶银行）', out=120, cat='快递费', line='家纺', memo='快递'),
            Z(date=D(y, m, 15), acct='亚百亚公账', out=800, cat='业务提成', line='家具', memo='提成'),
            Z(date=D(y, m, 16), acct='山业公账（工行）', out=300, cat='京东苏宁运营费', line='非主营', memo='京东运营费'),
            Z(date=D(y, m, 17), acct='窗帘专用私账（工行7325）', out=200, cat='差旅费', line='窗帘', memo='量尺差旅'),
            Z(date=D(y, m, 20), acct='建行（办公室）', out=15000, cat='工资', line='共同', memo=f'{m}月办公室工资'),
            Z(date=D(y, m, 21), acct='现金（办公室）', out=600, cat='水电燃气', line='共同', memo='水电'),
            Z(date=D(y, m, 22), acct='山业公账（工行）', out=30, cat='转账手续费', line='家纺', memo='手续费'),
            Z(date=D(y, m, 25), acct='山业公账（工行）', inc=12, cat='利息收入', line='家纺', memo='利息'),
            Z(date=D(y, m, 18), acct='爱的港湾公账（上饶银行）', out=1500, cat='税费', line='家纺', memo='增值税'),
            Z(date=D(y, m, 18), acct='亚百亚公账', out=2500, cat='税费', line='家具', memo='增值税'),
            Z(date=D(y, m, 5), acct='山业公账（工行）', out=12000, cat='内部转账', peer='建行（办公室）', memo='运营费'),
            Z(date=D(y, m, 5), acct='亚百亚公账', out=8000, cat='内部转账', peer='建行（办公室）', memo='运营费'),
        ]
    cash += [
        Z(date=D(2025, 10, 28), acct='山业公账（工行）', out=50000, cat='内部转账', peer='亚百亚公账', memo='家具款'),
        Z(date=D(2025, 11, 2), acct='窗帘专用私账（工行7325）', out=10000, cat='内部转账', peer='现金（窗帘）', memo='取现'),
        Z(date=D(2025, 11, 25), acct='建行（办公室）', inc=500, cat='陪标配合费收入', line='共同', memo='陪标配合费'),
        Z(date=D(2025, 12, 28), acct='建行（办公室）', out=3000, cat='办公室租金', line='共同', month=D(2026, 1, 1), memo='一月房租（先付）'),
        Z(date=D(2026, 2, 6), acct='建行（办公室）', out=3000, cat='付货款', party='房东', memo='付一月房租'),
        Z(date=D(2025, 12, 1), acct='现金（家纺）', out=650, cat='付报销款', party='陈正', line='家纺', memo='陈正报销'),
        Z(date=D(2026, 1, 6), acct='亚百亚公账', out=2000, cat='付货款', party='屿木', memo='月底补的货款'),
        Z(date=D(2026, 3, 10), acct='山业公账（工行）', inc=800, cat='付货款', party='阳采', memo='收阳采返点'),
        Z(date=D(2025, 10, 25), acct='窗帘专用私账（工行7325）', out=880, cat='安装费', no='1251110100000003', memo='订单的安装费（直接付）'),
        Z(date=D(2026, 1, 5), acct='爱的港湾公账（上饶银行）', out=260, cat='快递费', line='家纺', month=D(2025, 12, 1), memo='十二月的快递（晚付）',
          hint='注意：归属到已结账的月份'),
        Z(date=D(2025, 11, 3), acct='现金（家纺）', out=2000, cat='员工借支', party='李叶', line='家纺', memo='李叶借支'),
        Z(date=D(2026, 1, 3), acct='现金（家纺）', inc=1000, cat='员工借支', party='李叶', line='家纺', memo='李叶还一部分'),
        Z(date=D(2025, 12, 15), acct='亚百亚公账', out=5000, cat='押金保证金', party='齐心', line='家具', memo='齐心保证金'),
        Z(date=D(2025, 10, 15), acct='山业公账（工行）', inc=100000, cat='借款', party='刘老板', line='家纺', memo='借款'),
        Z(date=D(2026, 3, 15), acct='山业公账（工行）', out=20000, cat='借款', party='刘老板', line='家纺', memo='还款'),
        Z(date=D(2025, 11, 1), acct='窗帘专用私账（工行7325）', inc=50000, cat='股东投入', line='窗帘', memo='股东投入'),
        Z(date=D(2026, 2, 26), acct='亚百亚公账', out=30000, cat='分红', line='家具', memo='分红'),
        # 私账一笔付三条业务线（资金分配）
        Z(date=D(2026, 2, 12), acct='亚百亚私账5399', out=60000, cat='付货款', party='淘宝', memo='私账一起付三条业务线的货', sn='SZ0212'),
        # 一笔物流费付两个订单（资金分配，订单费用）
        Z(date=D(2026, 1, 28), acct='现金（家纺）', out=500, cat='物流运费', memo='两个订单的物流', sn='WL0128'),
        # 没写业务线、也没订单（待分配）
        Z(date=D(2026, 2, 27), acct='山业公账（工行）', out=450, cat='办公费', memo='不知道算谁的', hint='没写业务线、没对上订单'),
        # 只分配了一部分
        Z(date=D(2026, 3, 5), acct='亚百亚公账', out=1000, cat='业务费', line='家具', memo='业务费（一部分是窗帘的）', sn='YW0305',
          hint='注意：只分配了一部分'),
    ]
    alloc += [
        A(sn='SZ0212', line='家具', amt=30000, note='家具的'),
        A(sn='SZ0212', line='家纺', amt=20000, note='家纺的'),
        A(sn='SZ0212', line='窗帘', amt=10000, note='窗帘的'),
        A(sn='WL0128', no='1260130104603168', amt=200),
        A(sn='WL0128', no='LINK20260113340000147', amt=300),
        A(sn='YW0305', line='窗帘', amt=400),
    ]
    if not CLEAN:
        cash += [
            Z(date=D(2026, 2, 1), out=100, cat='快递费', line='家纺', hint='没选账户'),
            Z(date=D(2026, 2, 1), acct='现金（家纺）', inc=50, out=50, cat='快递费', line='家纺', hint='一行只填收入或支出一边'),
            Z(date=D(2026, 2, 1), acct='现金（家纺）', out=100, cat='内部转账', hint='内部转账要填对方账户'),
            Z(date=D(2026, 2, 1), acct='现金（家纺）', out=100, cat='买菜', line='家纺', hint='收支类别不在'),
            Z(date=D(2026, 2, 1), acct='现金（家纺）', inc=100, cat='销售回款', no='999999', hint='订单号不在'),
            Z(date=D(2026, 2, 1), acct='现金（家纺）', out=100, cat='快递费', line='床品', hint='业务线只能选'),
            Z(date=D(2026, 2, 2), acct='现金（家纺）', out=300, cat='付货款', party='不认识的供应商', line='家纺', hint='往来单位不在'),
            Z(date=D(2026, 2, 2), acct='现金（家纺）', out=300, cat='员工借支', line='家纺', hint='往来、借款要填往来单位'),
            Z(date=D(2026, 2, 3), acct='现金（家纺）', out=100, cat='快递费', line='家纺', sn='OVER01', hint='分的比这笔钱还多'),
        ]
        alloc += [A(sn='OVER01', line='家纺', amt=150), A(sn='NOPE', line='家纺', amt=10, hint='流水号在【资金流水】找不到')]
    key = lambda t: t['date'] if isinstance(t['date'], dt.date) else D(2026, 2, 1)
    cash.sort(key=key)
    fy = FY_ROWS + ([] if CLEAN else FY_BAD)
    qc = QC_ROWS + ([] if CLEAN else QC_BAD)
    return dict(orders=orders, fy=fy, cash=cash, alloc=alloc, qc=qc, xp=XP_ROWS, jp=JP_ROWS)


# presets as the entry book has them
SHOP = {}
for _i, s_ in enumerate(P.SHOPS):
    name, plat, comp, line, rate, icr, note = s_
    pl = next((p for p in P.PLATFORMS if p[0] == plat), None)
    SHOP.setdefault(name, dict(i=_i + 1, plat=plat, plat_i=[p[0] for p in P.PLATFORMS].index(plat) + 1 if pl else 0,
                               line_i=LINES.index(line) + 1 if line in LINES else 0,
                               rate_u=rate if isnum(rate) else (pl[1] if pl else 0), ic=N(icr)))
BT = {}
for _i, b_ in enumerate(P.BTYPES):
    BT.setdefault(b_[0], dict(i=_i + 1, net=1 if b_[1] == '净额' else 0, frate=N(b_[2]), tax=0 if b_[3] == '否' else 1))
ACC = {}
for _i, a_ in enumerate(P.ACCOUNTS):
    ACC.setdefault(a_[0], dict(i=_i + 1, unit=HOLDERS.index(a_[3]) + 1, type=a_[1], open=ACC_OPEN.get(a_[0], 0)))
ACC_NAMES = [a_[0] for a_ in P.ACCOUNTS]
CAT = {}
for _i, c_ in enumerate(P.CATEGORIES):
    kind = KIND[c_[1]]
    item = c_[2]
    if c_[1] in ITEMS_OF_KIND:
        it = PLI[item] if item and item in ITEMS_OF_KIND[c_[1]] else PLI[ITEM_DEFAULT[c_[1]]]
    else:
        it = 0
    CAT.setdefault(c_[0], dict(i=_i + 1, kind=kind, item=it))
PARTIES = list(P.PARTIES) + EXTRA_PARTIES
PARTY_NAMES = [p[0] for p in PARTIES]
COMPANIES = [c[0] for c in P.COMPANIES]
TAXR = {i + 1: P.LINE_PRESET[i][2] for i in range(4)}
DATA = None


def data():
    global DATA
    if DATA is None:
        DATA = gen()
    return DATA


# ============================================================================= fill the entry book / the report selectors
def put(ws, r, cmap, vals):
    for k, v in vals.items():
        if v is not None and k in cmap:
            ws.cell(r, ci(cmap[k]), v)


def fill_entry(wb, clean=None):
    global CLEAN, DATA
    if clean is not None and clean != CLEAN:
        CLEAN, DATA = clean, None
    X = data()
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = '示范：四家公司商贸'
    jc[f'B{SET["open"]}'] = OPEN
    jc[f'B{SET["closed"]}'] = CLOSED
    jc[f'B{SET["taxmode"]}'] = '实缴' if TAXMODE == 2 else '暂估'
    for i in range(4):
        jc[f'{BLc["boss"]}{BL0 + i}'] = ['负责人甲', '负责人乙', '负责人丙', '负责人丁'][i]
    for name, a_ in ACC.items():
        if a_['open']:
            jc[f'{ACc["open"]}{AC0 + a_["i"] - 1}'] = a_['open']
    for i, rr in enumerate(RATIOS):
        x = FT0 + i
        jc[f'{FTc["month"]}{x}'] = rr[0]
        for k, v in zip(('l1', 'l2', 'l3', 'l4'), rr[1:5]):
            jc[f'{FTc[k]}{x}'] = v
        jc[f'{FTc["note"]}{x}'] = rr[5]
    for i, (a, b) in enumerate(ALIASES):
        jc[f'{KAc["alias"]}{KA0 + i}'] = a
        jc[f'{KAc["name"]}{KA0 + i}'] = b
    ws = wb[DW]
    for i, p in enumerate(EXTRA_PARTIES):
        r = R0 + len(P.PARTIES) + i
        put(ws, r, DWc, dict(zip(['name', 'type', 'line'], p)))
    for sh, rows, cmap in ((DD, X['orders'], DDc), (FY, X['fy'], FYc), (ZJ, X['cash'], ZJc), (FP, X['alloc'], FPc), (QC, X['qc'], QCc),
                           (XP, X['xp'], XPc), (JP, X['jp'], JPc)):
        ws = wb[sh]
        for i, row in enumerate(rows):
            put(ws, R0 + i, cmap, {k: v for k, v in row.items() if k != 'hint'})


VIEW = {}
VIEWS = {
    'v1': dict(y=2025, m=12, op='本月', kf='本年', yd='合计', tax=1),
    'v2': dict(y=2026, m=3, op='本年', kf='本月', yd='家纺非主营', tax=1),
    'v3': dict(y=2026, m=2, op='本月', kf='本年', yd='家具', tax=2),
}


def fill_report(wb):
    v = VIEW
    wb[HOME]['B4'] = v['y']
    wb[HOME]['D4'] = v['m']
    wb[DLR]['D3'] = v['op']
    wb[KF]['D3'] = v['kf']
    wb[YD]['B3'] = v['yd']


# ============================================================================= the model
def unit_of(li):
    return 5 if li == 0 else {1: 1, 2: 1, 3: 2, 4: 3, 5: 4}[li]


def first_index(vals, v, key=lambda x: x):
    """MATCH(v, vals, 0): 1-based position of the first equal value, 0 when none"""
    for i, x in enumerate(vals):
        if key(x) == v:
            return i + 1
    return 0


def model():
    X = data()
    M = {}
    pnames = PARTY_NAMES + [None] * (N_DW - len(PARTY_NAMES))
    pline = {i + 1: (LINE_CHOICES.index(p[2]) + 1 if p[2] in LINE_CHOICES else 0) for i, p in enumerate(PARTIES)}
    party_i = lambda nm: first_index(PARTY_NAMES, tx(nm)) if tx(nm) else 0
    # ---------------- 订单明细
    dd = []
    O = X['orders']
    nos = [tx(o['no']) if not isnum(o['no']) else None for o in O]
    for i, o in enumerate(O, 1):
        r = dict(i=i, o=o)
        r['line_i'] = LINES.index(o['line']) + 1 if o['line'] in LINES else 0
        r['unit_i'] = {0: 0, 1: 1, 2: 1, 3: 2, 4: 3}[r['line_i']]
        sh = SHOP.get(tx(o['shop'])) if tx(o['shop']) else None
        r['shop_i'] = sh['i'] if sh else 0
        r['plat_i'] = sh['plat_i'] if sh else 0
        bt = BT.get(tx(o['btype'])) if tx(o['btype']) else None
        r['bt_i'] = bt['i'] if bt else 0
        r['net'] = bt['net'] if bt else 0
        r['date_u'] = o['rdate'] if isinstance(o['rdate'], dt.date) else (o['date'] if isinstance(o['date'], dt.date) else None)
        amt = o['amt'] if o['amt'] is not None else (xr(o['qty'] * o['price']) if isnum(o['qty']) and isnum(o['price']) else '')
        r['amt'] = amt
        r['c7'] = o['c7'] if o['c7'] is not None else ('' if not sh or not isnum(amt) else xr(amt * sh['rate_u']))
        r['c8'] = o['c8'] if o['c8'] is not None else ('' if not bt or not isnum(amt) else xr(amt * bt['frate']))
        li = r['line_i']
        if o['ic'] is not None:
            r['ic'] = o['ic']
        elif not sh or li == 0 or not isnum(amt):
            r['ic'] = ''
        else:
            r['ic'] = 0 if sh['line_i'] in (0, li) else xr(amt * sh['ic'])
        if o['tax'] is not None:
            r['tax'] = o['tax']
        elif li == 0 or not isnum(amt):
            r['tax'] = ''
        else:
            r['tax'] = 0 if (bt and bt['tax'] == 0) else xr(amt * TAXR[li])
        for k in ('c1', 'c2', 'c3', 'c4', 'c5', 'c6'):
            r[k] = o[k] if o[k] is not None else ''
        no = nos[i - 1] or ''
        r['okey'] = first_index(nos, no) if no else 0
        dd.append(r)
    for r in dd:
        o = r['o']
        r['oline'] = dd[r['okey'] - 1]['line_i'] if r['okey'] else 0
        r['ok'] = int(r['line_i'] > 0 and r['line_i'] == r['oline'] and r['date_u'] is not None and r['date_u'] >= OPEN and r['okey'] > 0
                      and isnum(r['amt']))
        r['mi'] = ym(r['date_u']) if r['ok'] else 0
        cus = tx(o['cus'])
        alias = dict(ALIASES)
        r['cus_u'] = (alias.get(cus) or cus) if cus else ''
    cus_list = [r['cus_u'] for r in dd]
    for r in dd:
        r['cus_i'] = first_index(cus_list, r['cus_u']) if (r['ok'] and r['cus_u']) else 0
        r['pair'] = r['cus_i'] * 100 + r['shop_i'] if r['cus_i'] else 0
    pairs = [r['pair'] for r in dd]
    ckeys = [r['cus_i'] for r in dd]
    ko = kp = kc = 0
    for r in dd:
        o = r['o']
        r['pfirst'] = int(bool(r['pair']) and first_index(pairs, r['pair']) == r['i'])
        r['cfirst'] = int(bool(r['cus_i']) and first_index(ckeys, r['cus_i']) == r['i'])
        r['sup_i'] = party_i(o['sup'])
        r['first'] = int(r['okey'] == r['i'])
        ko += r['first']
        kp += r['pfirst']
        kc += r['cfirst']
        r['ko'], r['kp'], r['kc'] = ko, kp, kc
        sh = SHOP.get(tx(o['shop'])) if tx(o['shop']) else None
        r['icl'] = sh['line_i'] if (sh and N(r['ic']) != 0) else 0
        r['icu'] = {0: 0, 1: 1, 2: 1, 3: 2, 4: 3}[r['icl']]
        r['ic_u'] = N(r['ic']) if (r['ok'] and r['icl'] > 0 and r['icl'] != r['line_i']) else 0
        ok = r['ok']
        r['rev'] = (r['amt'] - N(r['c1']) if r['net'] else r['amt']) if ok else 0
        r['cost'] = ((0 if r['net'] else N(r['c1'])) + sum(N(r[k]) for k in ('c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8')) + r['ic_u']) if ok else 0
        r['tax_u'] = N(r['tax']) if ok else 0
        r['arx'] = r['amt'] - N(r['c7']) if ok else 0
        r['aps'] = N(r['c1']) + N(r['c2']) if (ok and r['sup_i']) else 0
        r['apx'] = ((0 if r['sup_i'] else N(r['c1']) + N(r['c2'])) + sum(N(r[k]) for k in ('c3', 'c4', 'c5', 'c6', 'c8'))) if ok else 0
    for r in dd:
        r['ototal'] = sum(x['amt'] for x in dd if x['okey'] == r['okey'] and isnum(x['amt'])) if r['okey'] else ''
        r['gp'] = xr(r['rev'] - r['cost'] - r['tax_u']) if r['ok'] else ''
    M['dd'] = dd
    order_line = lambda k: dd[k - 1]['line_i'] if k else 0
    order_date = lambda k: dd[k - 1]['date_u'] if k else None

    def okey_of(no):
        no = tx(no)
        return first_index(nos, no) if no else 0

    def mbase(month, d):
        return first_of(month) if isinstance(month, dt.date) else d
    # ---------------- 费用登记
    fy = []
    for i, x in enumerate(X['fy'], 1):
        r = dict(i=i, x=x)
        r['date_u'] = x['date'] if isinstance(x['date'], dt.date) else None
        c = CAT.get(tx(x['cat'])) if tx(x['cat']) else None
        r['kind'] = c['kind'] if c else 0
        r['item_i'] = c['item'] if c else 0
        r['okey'] = okey_of(x['no'])
        lg = LINE_CHOICES.index(tx(x['line'])) + 1 if tx(x['line']) in LINE_CHOICES else 0
        r['party_i'] = party_i(x['party'])
        if r['kind'] == K['订单费用'] and r['okey']:
            r['line_i'] = order_line(r['okey'])
        else:
            r['line_i'] = lg or (order_line(r['okey']) if r['okey'] else (pline.get(r['party_i'], 0) if (r['party_i'] and r['kind'] != K['订单费用']) else 0))
        r['unit_i'] = unit_of(r['line_i'])
        st = tx(x['state'])
        r['est'] = int(st == '暂估')
        r['ok'] = int(r['date_u'] is not None and r['date_u'] >= OPEN and r['kind'] in (K['订单费用'], K['费用'], K['其他收入'])
                      and isnum(x['amt']) and r['line_i'] > 0 and st in ('', '实际', '暂估')
                      and not (r['line_i'] == 5 and r['kind'] == K['订单费用']) and (x['month'] is None or isinstance(x['month'], dt.date)))
        fy.append(r)
    for r in fy:
        x = r['x']
        eno = tx(x['eno'])
        if not r['ok']:
            r['live'] = 0
        elif not r['est'] or not eno:
            r['live'] = 1
        else:
            r['live'] = 0 if any(tx(y['x']['eno']) == eno and y['est'] == 0 and y['ok'] for y in fy) else 1
        if r['ok']:
            base = order_date(r['okey']) if (r['kind'] == K['订单费用'] and r['okey']) else mbase(x['month'], r['date_u'])
            r['rd'] = max(OPEN, base) if base else OPEN
        else:
            r['rd'] = None
        r['mi'] = ym(r['rd']) if r['ok'] else 0
        r['amt_u'] = x['amt'] if r['live'] else 0
        r['apv'] = -r['amt_u'] if r['kind'] == K['其他收入'] else r['amt_u']
        ests = [y for y in fy if tx(y['x']['eno']) == eno and y['est'] == 1] if eno else []
        r['diff'] = xr(x['amt'] - sum(y['x']['amt'] for y in ests)) if (r['ok'] and not r['est'] and eno and ests) else ''
        r['rst'] = '' if (not r['ok'] or not r['est']) else ('暂估（还算）' if r['live'] else '已由实际冲掉')
    M['fy'] = fy
    # ---------------- 资金流水 + 资金分配
    zj = []
    for i, x in enumerate(X['cash'], 1):
        r = dict(i=i, x=x)
        r['sn'] = tx(x['sn']) if x['sn'] else f'LS{i:05d}'
        r['date_u'] = x['date'] if isinstance(x['date'], dt.date) else None
        a = ACC.get(tx(x['acct'])) if tx(x['acct']) else None
        r['acct_i'] = a['i'] if a else 0
        r['holder'] = a['unit'] if a else 0
        c = CAT.get(tx(x['cat'])) if tx(x['cat']) else None
        r['kind'] = c['kind'] if c else 0
        r['item_i'] = c['item'] if c else 0
        r['lgiven'] = LINE_CHOICES.index(tx(x['line'])) + 1 if tx(x['line']) in LINE_CHOICES else 0
        r['okey'] = okey_of(x['no'])
        r['party_i'] = party_i(x['party'])
        pa = ACC.get(tx(x['peer'])) if tx(x['peer']) else None
        pp = pa['i'] if pa else 0
        r['peer_i'] = 0 if r['kind'] != K['内部转账'] else (0 if pp == r['acct_i'] else pp)
        r['peer_h'] = ACC[ACC_NAMES[r['peer_i'] - 1]]['unit'] if r['peer_i'] else 0
        inc, out = x['inc'], x['out']
        r['ok'] = int(r['date_u'] is not None and r['date_u'] >= OPEN and r['acct_i'] > 0 and (N(inc) != 0 or N(out) != 0)
                      and (N(inc) == 0 or N(out) == 0) and r['kind'] > 0 and (r['kind'] != K['内部转账'] or r['peer_i'] > 0)
                      and (x['month'] is None or isinstance(x['month'], dt.date)))
        r['gross'] = N(inc) - N(out) if r['ok'] else 0
        r['xfer'] = -r['gross'] if (r['ok'] and r['kind'] == K['内部转账']) else 0
        r['sign'] = 1 if N(inc) > 0 else -1
        zj.append(r)
    sns = [r['sn'] for r in zj]
    fp = []
    for i, x in enumerate(X['alloc'], 1):
        r = dict(i=i, x=x)
        r['prow'] = first_index(sns, tx(x['sn'])) if tx(x['sn']) else 0
        par = zj[r['prow'] - 1] if r['prow'] else None
        r['kind'] = par['kind'] if par else 0
        r['item_i'] = par['item_i'] if par else 0
        r['party_i'] = par['party_i'] if par else 0
        r['date_u'] = par['date_u'] if par else None
        r['okey'] = okey_of(x['no'])
        lg = LINE_CHOICES.index(tx(x['line'])) + 1 if tx(x['line']) in LINE_CHOICES else 0
        if r['kind'] in (K['收货款'], K['订单费用']) and r['okey']:
            r['l_i'] = order_line(r['okey'])
        else:
            r['l_i'] = lg or (order_line(r['okey']) if r['okey'] else
                              (pline.get(r['party_i'], 0) if (r['party_i'] and r['kind'] not in (K['收货款'], K['订单费用'])) else 0))
        r['unit_i'] = unit_of(r['l_i'])
        r['ok'] = int(bool(par) and par['ok'] == 1 and r['kind'] != K['内部转账'] and isnum(x['amt']) and x['amt'] != 0
                      and not (r['l_i'] == 5 and r['kind'] in (K['收货款'], K['订单费用'])))
        r['cash'] = par['sign'] * x['amt'] if r['ok'] else 0
        fp.append(r)
    for r in zj:
        x = r['x']
        r['alloc_u'] = sum(f['x']['amt'] for f in fp if f['prow'] == r['i'] and f['ok']) if r['ok'] else 0
        tr_ = r['kind'] == K['内部转账']
        r['own'] = 0 if (not r['ok'] or tr_) else r['gross'] - r['sign'] * r['alloc_u']
        if not r['ok'] or tr_:
            r['own_l'] = 0
        elif r['kind'] in (K['收货款'], K['订单费用']) and r['okey']:
            r['own_l'] = order_line(r['okey'])
        elif r['lgiven']:
            r['own_l'] = r['lgiven']
        elif r['okey']:
            r['own_l'] = order_line(r['okey'])
        elif r['party_i'] and r['kind'] not in (K['收货款'], K['订单费用']):
            r['own_l'] = pline.get(r['party_i'], 0)
        else:
            r['own_l'] = 0
        r['own_u'] = 0 if (not r['ok'] or tr_) else unit_of(r['own_l'])
        if r['ok']:
            base = order_date(r['okey']) if (r['kind'] == K['订单费用'] and r['okey']) else mbase(x['month'], r['date_u'])
            r['rd'] = max(OPEN, base) if base else OPEN
        else:
            r['rd'] = None
        r['mi'] = ym(r['rd']) if r['ok'] else 0
    for f in fp:
        par = zj[f['prow'] - 1] if f['prow'] else None
        if f['ok']:
            f['rd'] = max(OPEN, order_date(f['okey'])) if (f['kind'] == K['订单费用'] and f['okey']) else par['rd']
        else:
            f['rd'] = None
        f['mi'] = ym(f['rd']) if f['ok'] else 0
    run = {}
    for r in zj:
        if r['ok']:
            a = r['acct_i']
            run[a] = run.get(a, ACC[ACC_NAMES[a - 1]]['open']) + r['gross']
            if r['peer_i']:
                run[r['peer_i']] = run.get(r['peer_i'], ACC[ACC_NAMES[r['peer_i'] - 1]]['open']) + r['xfer']
            r['bal'] = xr(run[a])
        else:
            r['bal'] = None
    M['zj'], M['fp'] = zj, fp
    # ---------------- 期初余额
    qc = []
    for i, x in enumerate(X['qc'], 1):
        r = dict(i=i, x=x)
        r['line_i'] = LINE_CHOICES.index(tx(x['line'])) + 1 if tx(x['line']) in LINE_CHOICES else 0
        r['unit_i'] = unit_of(r['line_i']) if r['line_i'] else 0
        r['item'] = tx(x['item']) if tx(x['item']) in QC_ITEMS else ''
        r['party_i'] = party_i(x['party'])
        r['okey'] = okey_of(x['no'])
        r['ok'] = int(r['line_i'] > 0 and r['item'] != '' and isnum(x['amt']))
        a = x['amt'] if r['ok'] else 0
        it = r['item']
        r['ar'] = a if it == '应收账款' else -a if it == '预收账款' else 0
        r['ap'] = a if it == '应付账款' else -a if it == '预付账款' else 0
        r['o'] = a if it == '其他应收' else -a if it == '其他应付' else 0
        r['loan'] = a if it == '借款' else 0
        r['taxv'] = a if it == '应交税费' else 0
        r['cap'] = a if it == '股东投入' else 0
        r['ic'] = a if it == '板块往来' else 0
        qc.append(r)
    M['qc'] = qc
    # ---------------- invoices
    for side, rows in (('xp', X['xp']), ('jp', X['jp'])):
        out = []
        for x in rows:
            r = dict(x=x)
            r['date_u'] = x['date']
            r['comp_i'] = first_index(COMPANIES, tx(x.get('comp')))
            r['okey'] = okey_of(x.get('ono'))
            lg = LINE_CHOICES.index(tx(x.get('line'))) + 1 if tx(x.get('line')) in LINE_CHOICES else 0
            r['line_i'] = lg or (order_line(r['okey']) if r['okey'] else 0)
            r['ok'] = int(r['date_u'] >= OPEN and isnum(x['total']) and tx(x.get('state')) != '作废')
            r['mi'] = ym(r['date_u']) if r['ok'] else 0
            tax = xr(x['total'] / (1 + x['rate']) * x['rate'])
            r['tax_u'] = tax if r['ok'] else 0
            r['total'] = x['total']
            if side == 'jp':
                r['sup_i'] = party_i(x.get('sup'))
                r['auth_u'] = r['tax_u'] if (r['ok'] and tx(x.get('auth')) == '已认证') else 0
            out.append(r)
        M[side] = out
    M['pline'] = pline
    return M


# ---------------- P&L buckets
PLK = LG.PLK


def bucket_pl(M, b, cond):
    """P&L lines of bucket b (1..6) for records whose 月份码 passes cond(mi)"""
    dd, zj, fp, fy = M['dd'], M['zj'], M['fp'], M['fy']
    bv = 0 if b == 6 else b

    def flow(kind, item, sign=1):
        s = sum(r['own'] for r in zj if r['kind'] == kind and (item is None or r['item_i'] == item) and r['own_l'] == bv and r['mi'] and cond(r['mi']))
        s += sum(f['cash'] for f in fp if f['kind'] == kind and (item is None or f['item_i'] == item) and f['l_i'] == bv and f['mi'] and cond(f['mi']))
        return s * sign

    def fyv(kind, item):
        if b == 6:
            return 0
        return sum(r['amt_u'] for r in fy if r['kind'] == kind and (item is None or r['item_i'] == item) and r['line_i'] == b and r['mi'] and cond(r['mi']))
    lines = [r for r in dd if r['line_i'] == b and r['mi'] and cond(r['mi'])] if b <= 4 else []
    v = {}
    v['rev_full'] = sum(r['rev'] for r in lines if r['net'] == 0)
    v['rev_net'] = sum(r['rev'] for r in lines if r['net'] == 1)
    v['rev_ic'] = sum(r['ic_u'] for r in dd if r['icl'] == b and r['mi'] and cond(r['mi'])) if b <= 4 else 0
    v['rev_oth'] = flow(K['其他收入'], PLI['其他业务收入']) + fyv(K['其他收入'], PLI['其他业务收入'])
    for i in range(1, 9):
        k = f'c{i}'
        ln = sum(N(r[k]) for r in lines if (i != 1 or r['net'] == 0))
        v[k] = ln + flow(K['订单费用'], i, -1) + fyv(K['订单费用'], i)
    v['ic'] = sum(r['ic_u'] for r in lines)
    v['gp'] = v['rev_full'] + v['rev_net'] + v['rev_ic'] + v['rev_oth'] - sum(v[f'c{i}'] for i in range(1, 9)) - v['ic']
    v['tax'] = sum(r['tax_u'] for r in lines) if TAXMODE == 1 else flow(K['税费'], None, -1)
    v['sell'] = flow(K['费用'], PLI['销售费用'], -1) + fyv(K['费用'], PLI['销售费用'])
    v['admin'] = flow(K['费用'], PLI['管理费用'], -1) + fyv(K['费用'], PLI['管理费用'])
    v['fin'] = (flow(K['费用'], PLI['财务费用'], -1) + flow(K['其他收入'], PLI['财务费用'], -1) + fyv(K['费用'], PLI['财务费用'])
                - fyv(K['其他收入'], PLI['财务费用']))
    v['nin'] = flow(K['其他收入'], PLI['营业外收入']) + fyv(K['其他收入'], PLI['营业外收入'])
    v['nout'] = flow(K['费用'], PLI['营业外支出'], -1) + fyv(K['费用'], PLI['营业外支出'])
    return v


def share_table(M):
    """共同 pool and split, month by month from 开账 (60 months)"""
    zj, fp, fy = M['zj'], M['fp'], M['fy']
    keys = []
    for rr in RATIOS:
        keys.append(1 if rr[0] is None else first_of(rr[0]))
    out = []
    for i in range(60):
        d = D(OPEN.year + (OPEN.month - 1 + i) // 12, (OPEN.month - 1 + i) % 12 + 1, 1)
        m = ym(d)
        pk = (K['订单费用'], K['费用'], K['其他收入'])
        s = sum(r['own'] for r in zj if r['own_l'] == 5 and r['mi'] == m and r['kind'] in pk)
        s += sum(f['cash'] for f in fp if f['l_i'] == 5 and f['mi'] == m and f['kind'] in pk)
        fyc = (sum(r['amt_u'] for r in fy if r['line_i'] == 5 and r['mi'] == m and r['kind'] in (K['订单费用'], K['费用']))
               - sum(r['amt_u'] for r in fy if r['line_i'] == 5 and r['mi'] == m and r['kind'] == K['其他收入']))
        taxz = (sum(r['own'] for r in zj if r['own_l'] == 5 and r['mi'] == m and r['kind'] == K['税费'])
                + sum(f['cash'] for f in fp if f['l_i'] == 5 and f['mi'] == m and f['kind'] == K['税费']))
        pool = xr(-s + fyc - (taxz if TAXMODE == 2 else 0))
        dnum = lambda k: (k if isinstance(k, int) else (k - D(1899, 12, 30)).days)
        cand = [k for k in keys if dnum(k) <= dnum(d)]
        if cand:
            best = max(cand, key=dnum)
            rr = RATIOS[keys.index(best)]
            ratios = list(rr[1:5])
        else:
            ratios = [0, 0, 0, 0]
        a = [xr(pool * ratios[k]) for k in range(3)]
        a.append(0 if sum(ratios) == 0 else xr(pool - a[0] - a[1] - a[2]))
        out.append(dict(d=d, ym=m, mend=eom(d.year, d.month), pool=pool, r=ratios, a=a, ok=1 if cand else 0))
    return out


def pl_all(M, y):
    """{(b, m): {line: value}} for m in 0 (年前) .. 12 of year y, after the 共同 split"""
    st = share_table(M)
    res = {}
    y0 = y * 100 + 1
    for b in range(1, 7):
        for m in range(0, 13):
            cond = (lambda mi: 0 < mi < y0) if m == 0 else (lambda mi, mm=m: mi == y0 + mm - 1)
            v = bucket_pl(M, b, cond)
            if b <= 4:
                v['share'] = sum(s['a'][b - 1] for s in st if cond(s['ym']))
            elif b == 5:
                v['share'] = -sum(s['pool'] for s in st if cond(s['ym']))
            else:
                v['share'] = 0
            v['op'] = v['gp'] - v['tax'] - v['sell'] - v['admin'] - v['fin'] - v['share']
            v['np'] = v['op'] + v['nin'] - v['nout']
            res[(b, m)] = v
    return res, st


# ============================================================================= per-view figures
DAY = dt.timedelta(days=1)
MIN_D = D(1899, 12, 30)
UNITS_OF = {1: (1, 2), 2: (3,), 3: (4,), 4: (5,), 5: (6,)}


def ser(d):
    return (d - MIN_D).days


def dle(d, D_):
    """a date column "<="&D (blank = 0 counts)"""
    return (d or MIN_D) <= D_


def S(rows, val, pred):
    return sum(N(r[val]) for r in rows if pred(r))


def period(v):
    y, m = v['y'], v['m']
    y0 = D(y, 1, 1)
    return dict(y=y, m=m, y0=y0, m0=D(y, m, 1), m1=eom(y, m), ys=max(y0 - DAY, OPEN - DAY), yc=y * 100 + 1, ymc=y * 100 + m)


def acc_open(u):
    return sum(a['open'] for a in ACC.values() if a['unit'] == u)


def wd_ap(M, p, u, D_):
    """应付 of 往来单位 p (0 = 未指定) in 核算单位 u (0 = all) on day D_ (positive = we owe)"""
    um = lambda x: u == 0 or x == u
    if p == 0:
        s = S(M['dd'], 'apx', lambda r: um(r['unit_i']) and dle(r['date_u'], D_))
    else:
        s = S(M['dd'], 'aps', lambda r: r['sup_i'] == p and um(r['unit_i']) and dle(r['date_u'], D_))
    s += S(M['fy'], 'apv', lambda r: r['party_i'] == p and um(r['unit_i']) and dle(r['rd'], D_))
    s += S(M['qc'], 'ap', lambda r: r['party_i'] == p and um(r['unit_i']))
    s += S(M['zj'], 'own', lambda r: r['kind'] == K['付应付款'] and r['party_i'] == p and um(r['own_u']) and dle(r['date_u'], D_))
    s += S(M['fp'], 'cash', lambda r: r['kind'] == K['付应付款'] and r['party_i'] == p and um(r['unit_i']) and dle(r['date_u'], D_))
    return s


def wd_o(M, p, u, D_, kind='往来'):
    um = lambda x: u == 0 or x == u
    q0 = S(M['qc'], 'o' if kind == '往来' else 'loan', lambda r: r['party_i'] == p and um(r['unit_i']))
    flow = (S(M['zj'], 'own', lambda r: r['kind'] == K[kind] and r['party_i'] == p and um(r['own_u']) and dle(r['date_u'], D_))
            + S(M['fp'], 'cash', lambda r: r['kind'] == K[kind] and r['party_i'] == p and um(r['unit_i']) and dle(r['date_u'], D_)))
    return q0 - flow if kind == '往来' else q0 + flow


def party_rows(M, P):
    """往来底稿: row 0 = 未指定单位, then every 往来单位"""
    out = []
    for p in range(0, len(PARTIES) + 1):
        w = dict(p=p, name='（未指定单位）' if p == 0 else PARTIES[p - 1][0], type='' if p == 0 else PARTIES[p - 1][1])
        for dk, D_ in (('e', P['m1']), ('s', P['ys'])):
            for u in (1, 2, 3, 4):
                w[f'ap{u}{dk}'] = xr(wd_ap(M, p, u, D_))
                w[f'o{u}{dk}'] = xr(wd_o(M, p, u, D_))
            w[f'apT{dk}'] = xr(wd_ap(M, p, 0, D_))
            w[f'oT{dk}'] = xr(wd_o(M, p, 0, D_))
            for kind in ('ap', 'o'):
                w[f'{kind}5{dk}'] = xr(w[f'{kind}T{dk}'] - sum(w[f'{kind}{u}{dk}'] for u in (1, 2, 3, 4)))
            w[f'loanT{dk}'] = xr(wd_o(M, p, 0, D_, '借款'))
        inper = lambda d: d is not None and P['ys'] < d <= P['m1']
        w['apout'] = xr(-(S(M['zj'], 'own', lambda r: r['kind'] == K['付应付款'] and r['party_i'] == p and inper(r['date_u']))
                          + S(M['fp'], 'cash', lambda r: r['kind'] == K['付应付款'] and r['party_i'] == p and inper(r['date_u']))))
        w['apin'] = xr(wd_ap(M, p, 0, P['m1']) - wd_ap(M, p, 0, P['ys']) + w['apout'])
        w['act'] = int(any(abs(w[k]) > 0.005 for k in ('apTe', 'apTs', 'apin', 'apout', 'oTe', 'oTs', 'loanTe', 'loanTs')))
        out.append(w)
    return out


def orders_of(M, P, res, v):
    """订单底稿: one row per 订单号 (its first line)"""
    dd, zj, fp, fy, qc = M['dd'], M['zj'], M['fp'], M['fy'], M['qc']
    out = []
    for r in dd:
        if not r['first']:
            continue
        R = r['i']
        lines = [x for x in dd if x['okey'] == R]
        okl = [x for x in lines if x['ok']]
        o = r['o']
        d = r['date_u']
        w = dict(R=R, no=tx(o['no']), line=r['line_i'], unit=r['unit_i'], date=d, cus=r['cus_u'], shop=tx(o['shop']), btype=tx(o['btype']),
                 pair=r['pair'], cus_i=r['cus_i'])
        w['ym'] = ym(d) if d else 0
        if d is None or d < OPEN or d > P['m1']:
            sel = 0
        elif v['op'] == '本年':
            sel = int(d >= P['y0'])
        else:
            sel = int(d >= P['m0'])
        w['sel'] = sel
        z3 = lambda kind: (-S(zj, 'own', lambda x: x['kind'] == K[kind] and x['okey'] == R)
                           - S(fp, 'cash', lambda x: x['kind'] == K[kind] and x['okey'] == R)
                           + S(fy, 'amt_u', lambda x: x['kind'] == K[kind] and x['okey'] == R))
        if sel:
            w['amt'] = sum(x['amt'] for x in okl)
            w['rev'] = sum(x['rev'] for x in lines)
            for k in DD_COSTS:
                w[k] = sum(N(x[k]) for x in okl)
            w['xc'] = z3('订单费用')
            w['ic'] = sum(x['ic_u'] for x in lines)
            w['cost'] = sum(x['cost'] for x in lines) + w['xc']
            w['tax'] = sum(x['tax_u'] for x in lines)
            w['oe'] = z3('费用')
            w['nd'] = sum(1 for x in okl if tx(x['o']['done']) != '是')
            w['oest'] = sum(1 for y in fy if y['okey'] == R and y['est'] == 1 and y['live'] == 1)
        else:
            for k in ['amt', 'rev', 'xc', 'ic', 'cost', 'tax', 'oe', 'nd', 'oest'] + DD_COSTS:
                w[k] = 0
        w['gp'] = xr(w['rev'] - w['cost'])
        w['op'] = xr(w['gp'] - w['tax'] - w['oe'])
        if sel and w['line']:
            mm = w['ym'] - P['yc'] + 1
            pl = res[(w['line'], mm)]
            den = pl['rev_full'] + pl['rev_net']
            w['share'] = xr(w['rev'] / den * pl['share']) if den else 0
        else:
            w['share'] = 0
        w['mp'] = xr(w['op'] - w['share'])
        rcv = lambda D_=None: (S(zj, 'own', lambda x: x['kind'] == K['收货款'] and x['okey'] == R and (D_ is None or dle(x['date_u'], D_)))
                               + S(fp, 'cash', lambda x: x['kind'] == K['收货款'] and x['okey'] == R and (D_ is None or dle(x['date_u'], D_))))
        w['rcv'] = rcv()
        w['ar0'] = S(qc, 'ar', lambda x: x['okey'] == R)
        for suf, D_ in (('e', P['m1']), ('s', P['ys'])):
            w[f'arx_{suf}'] = sum(x['arx'] for x in lines if dle(x['date_u'], D_))
            w[f'rcv_{suf}'] = rcv(D_)
            w[f'ar_{suf}'] = xr(w[f'arx_{suf}'] + w['ar0'] - w[f'rcv_{suf}'])
        if not sel:
            w['status'] = ''
        elif xr(w['cost']) == 0:
            w['status'] = '待核'
        elif w['nd'] > 0 or w['oest'] > 0:
            w['status'] = '暂估'
        else:
            w['status'] = '已确认'
        w['fa'] = int(abs(w['ar_e']) > 0.005)
        out.append(w)
    return out


def bs_units(M, P, st, res, od):
    """单位底稿: {(u, dk): {line: value}} for u 1..6 (6 = 合计), dk e (月末) / s (年初)"""
    zj, fp, dd, qc = M['zj'], M['fp'], M['dd'], M['qc']
    out = {}
    for dk, D_ in (('e', P['m1']), ('s', P['ys'])):
        for u in range(1, 6):
            le = lambda d: dle(d, D_)
            b = {}
            b['cash'] = 0 if u == 5 else xr(acc_open(u) + S(zj, 'gross', lambda r: r['holder'] == u and le(r['date_u']))
                                              + S(zj, 'xfer', lambda r: r['peer_h'] == u and le(r['date_u'])))
            b['own'] = xr((acc_open(u) if u <= 4 else 0) + S(zj, 'own', lambda r: r['own_u'] == u and le(r['date_u']))
                          + S(fp, 'cash', lambda r: r['unit_i'] == u and le(r['date_u'])))
            ich = (S(qc, 'ic', lambda r: r['unit_i'] == u) + S(dd, 'ic_u', lambda r: r['icu'] == u and le(r['date_u']))
                   - S(dd, 'ic_u', lambda r: r['unit_i'] == u and le(r['date_u'])))
            if u == 4:
                ich += sum(s['pool'] for s in st if s['mend'] <= D_)
            elif u <= 3:
                ich -= sum(s['a'][bb - 1] for bb in UNITS_OF[u] for s in st if s['mend'] <= D_)
            b['ich'] = xr(ich)
            b['icn'] = xr(b['own'] - b['cash'] + b['ich'])
            b['icr'], b['icp'] = max(0, b['icn']), max(0, -b['icn'])
            b['oth'] = xr(S(qc, 'ar', lambda r: r['okey'] == 0 and r['unit_i'] == u)
                          - S(zj, 'own', lambda r: r['kind'] == K['收货款'] and r['okey'] == 0 and r['own_u'] == u and le(r['date_u']))
                          - S(fp, 'cash', lambda r: r['kind'] == K['收货款'] and r['okey'] == 0 and r['unit_i'] == u and le(r['date_u'])))
            ars = [w[f'ar_{dk}'] for w in od if w['unit'] == u]
            b['ar'] = xr(sum(x for x in ars if x > 0) + max(0, b['oth']))
            b['adv'] = xr(-sum(x for x in ars if x < 0) + max(0, -b['oth']))
            pr = PR[dk]
            for key, kind in (('ap', 'ap'), ('pre', 'ap'), ('oar', 'o'), ('oap', 'o')):
                vals = [w[f'{kind}{u}{dk}'] for w in pr]
                b[key] = xr(sum(x for x in vals if x > 0)) if key in ('ap', 'oar') else xr(-sum(x for x in vals if x < 0))
            fl = lambda kind, by='date_u': (S(zj, 'own', lambda r: r['kind'] == K[kind] and r['own_u'] == u and le(r[by]))
                                            + S(fp, 'cash', lambda r: r['kind'] == K[kind] and r['unit_i'] == u and le(r[by])))
            b['loan'] = xr(S(qc, 'loan', lambda r: r['unit_i'] == u) + fl('借款'))
            b['taxp'] = 0 if TAXMODE == 2 else xr(S(qc, 'taxv', lambda r: r['unit_i'] == u)
                                                  + S(dd, 'tax_u', lambda r: r['unit_i'] == u and le(r['date_u'])) + fl('税费'))
            kinds = ['订单费用', '费用', '其他收入'] + (['税费'] if TAXMODE == 2 else [])
            b['tnet'] = xr(sum(fl(k, 'rd') - fl(k) for k in kinds))
            b['tpre'], b['tacc'] = max(0, b['tnet']), max(0, -b['tnet'])
            b['cap'] = xr(S(qc, 'cap', lambda r: r['unit_i'] == u) + fl('股东'))
            q = lambda k: S(qc, k, lambda r: r['unit_i'] == u)
            b['re0'] = xr((acc_open(u) if u <= 4 else 0) + q('ar') - q('ap') + q('o') - q('loan') - (q('taxv') if TAXMODE == 1 else 0)
                          + q('ic') - q('cap'))
            npv = sum(res[(bb, 0)]['np'] for bb in UNITS_OF[u])
            if dk == 'e':
                npv += sum(res[(bb, mm)]['np'] for bb in UNITS_OF[u] for mm in range(1, P['m'] + 1))
            b['re'] = xr(npv)
            out[(u, dk)] = b
        t = {k: sum(out[(u, dk)][k] for u in range(1, 6)) for k in out[(1, dk)]}
        net = xr(sum(out[(u, dk)]['icn'] for u in range(1, 6)))
        t['icr'], t['icp'] = max(0, net), max(0, -net)
        out[(6, dk)] = t
        for u in range(1, 7):
            b = out[(u, dk)]
            b['ta'] = b['cash'] + b['ar'] + b['pre'] + b['oar'] + b['tpre'] + b['icr']
            b['tl'] = b['ap'] + b['adv'] + b['oap'] + b['loan'] + b['taxp'] + b['tacc'] + b['icp']
            b['te'] = b['cap'] + b['re0'] + b['re']
            b['tle'] = b['tl'] + b['te']
            b['chk'] = xr(b['ta'] - b['tle'])
    return out


PR = {}


def customers(M, P, od, kf):
    """客户底稿: pairs (客户×店铺) and customers for the 客户分析 period"""
    dd = M['dd']
    lo = max(P['y0'] if kf == '本年' else P['m0'], OPEN)
    hi = P['m1']
    inper = lambda r: r['date_u'] is not None and lo <= r['date_u'] <= hi
    plat_names = [p[0] for p in P_PLATFORMS]
    out = {}
    for side, flag, key in (('p', 'pfirst', 'pair'), ('c', 'cfirst', 'cus_i')):
        rows = []
        for r in dd:
            if not r[flag]:
                continue
            kv = r[key]
            m = [x for x in dd if x[key] == kv and inper(x)]
            w = dict(cus=r['cus_u'], shop=tx(r['o']['shop']), plat=plat_names[r['plat_i'] - 1] if r['plat_i'] else '')
            w['n'] = sum(1 for x in m if x['first'])
            w['sales'] = sum(x['amt'] for x in m if isnum(x['amt']) and x['amt'] > 0)
            w['ref'] = -sum(x['amt'] for x in m if isnum(x['amt']) and x['amt'] < 0)
            w['rev'] = sum(x['rev'] for x in m)
            w['gp'] = xr(sum(x['rev'] for x in m) - sum(x['cost'] for x in m) - sum(x['tax_u'] for x in m))
            w['ar'] = sum(o['ar_e'] for o in od if o[key] == kv)
            w['act'] = int(w['n'] > 0 or abs(w['sales']) + abs(w['ref']) > 0.005 or abs(w['ar']) > 0.005)
            rows.append(w)
        out[side] = rows
    return out


P_PLATFORMS = P.PLATFORMS


def cash_rows(M, P):
    zj = M['zj']
    out = []
    for j in range(1, N_ACC + 1):
        if j > len(ACC_NAMES):
            out.append(None)
            continue
        a = ACC[ACC_NAMES[j - 1]]
        bal = lambda f: xr(a['open'] + S(zj, 'gross', lambda r: r['acct_i'] == j and f(r['date_u']))
                           + S(zj, 'xfer', lambda r: r['peer_i'] == j and f(r['date_u'])))
        w = dict(name=ACC_NAMES[j - 1], unit=HOLDERS[a['unit'] - 1])
        w['b_y'] = bal(lambda d: (d or MIN_D) < P['y0'])
        w['b_m'] = bal(lambda d: (d or MIN_D) < P['m0'])
        w['b_e'] = bal(lambda d: (d or MIN_D) <= P['m1'])
        for suf, lo in (('m', P['m0']), ('y', P['y0'])):
            inp_ = lambda d: d is not None and lo <= d <= P['m1']
            mine = [r for r in zj if r['acct_i'] == j and inp_(r['date_u'])]
            tr_ = K['内部转账']
            w[f'inc_{suf}'] = sum(r['gross'] for r in mine if r['kind'] != tr_ and r['gross'] > 0)
            w[f'out_{suf}'] = -sum(r['gross'] for r in mine if r['kind'] != tr_ and r['gross'] < 0)
            peer = [r for r in zj if r['peer_i'] == j and inp_(r['date_u'])]
            w[f'tin_{suf}'] = sum(r['gross'] for r in mine if r['kind'] == tr_ and r['gross'] > 0) + sum(r['xfer'] for r in peer if r['xfer'] > 0)
            w[f'tout_{suf}'] = -(sum(r['gross'] for r in mine if r['kind'] == tr_ and r['gross'] < 0) + sum(r['xfer'] for r in peer if r['xfer'] < 0))
        out.append(w)
    return out


def view_figs(M, v):
    global TAXMODE
    TAXMODE = v['tax']
    P_ = period(v)
    res, st = pl_all(M, P_['y'])
    pr = party_rows(M, P_)
    PR.clear()
    PR.update(e=pr, s=pr)
    od = orders_of(M, P_, res, v)
    bs = bs_units(M, P_, st, res, od)
    return dict(P=P_, res=res, st=st, wd=pr, od=od, bs=bs, kd=customers(M, P_, od, v['kf']), zb=cash_rows(M, P_))


# ============================================================================= checking
def checker(res):
    def norm(x):
        if isinstance(x, dt.datetime):
            return 0 if x.date() == MIN_D else x.date()       # a date-formatted 0 reads back as 1899-12-30 or 00:00
        if isinstance(x, dt.time) and x == dt.time(0, 0):
            return 0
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
        if isnum(want) and want == 0 and got == '':
            return False
        return got == want

    def chk(label, got, want, tol=0.006):
        ok = close(got, want, tol)
        res.append(ok)
        if not ok:
            print(f'  XX  {label}: got {norm(got)!r} want {norm(want)!r}')
        return ok
    return chk


def V(ws, c, r):
    return ws[f'{c}{r}'].value


def tipclass(t):
    t = tx(t)
    if not t:
        return ''
    if t.startswith('注意'):
        return 'orange'
    if t.startswith('（'):
        return 'gray'
    return 'red'


def check_tips(ws, cmap, rows, label, chk, only=None):
    """rows with a 'hint' must show a tip containing it; the others none at all"""
    for n_, r in enumerate(rows):
        if only and n_ not in only:
            continue
        got = tx(V(ws, cmap['tip'], R0 + n_))
        if r.get('hint'):
            chk(f'{label} 第{R0 + n_}行 提示含「{r["hint"]}」', r['hint'] in got, True) or print('     ', got)
        else:
            chk(f'{label} 第{R0 + n_}行 没有提示', got, '')


def party_all(M, p):
    """往来单位 sheet balances (记到最后)"""
    ap = (S(M['dd'], 'aps', lambda r: r['sup_i'] == p) + S(M['fy'], 'apv', lambda r: r['party_i'] == p)
          + S(M['qc'], 'ap', lambda r: r['party_i'] == p)
          + S(M['zj'], 'own', lambda r: r['kind'] == K['付应付款'] and r['party_i'] == p)
          + S(M['fp'], 'cash', lambda r: r['kind'] == K['付应付款'] and r['party_i'] == p))
    o = (S(M['qc'], 'o', lambda r: r['party_i'] == p) - S(M['zj'], 'own', lambda r: r['kind'] == K['往来'] and r['party_i'] == p)
         - S(M['fp'], 'cash', lambda r: r['kind'] == K['往来'] and r['party_i'] == p))
    loan = (S(M['qc'], 'loan', lambda r: r['party_i'] == p) + S(M['zj'], 'own', lambda r: r['kind'] == K['借款'] and r['party_i'] == p)
            + S(M['fp'], 'cash', lambda r: r['kind'] == K['借款'] and r['party_i'] == p))
    return xr(ap), xr(o), xr(loan)


def check_entry(wb, M, chk):
    X = data()
    n0 = 0
    # 订单明细
    ws = wb[DD]
    check_tips(ws, DDc, X['orders'], '订单明细', chk)
    for r in M['dd']:
        x = R0 + r['i'] - 1
        o = r['o']
        for k in DD_CALC:
            if o[k] is None:
                chk(f'订单明细 第{x}行 {k}', V(ws, DDc[k], x), r[k])
        chk(f'订单明细 第{x}行 订单总额', V(ws, DDc['ototal'], x), r['ototal'])
        chk(f'订单明细 第{x}行 毛利', V(ws, DDc['gp'], x), r['gp'])
        chk(f'订单明细 第{x}行 有效', V(ws, DDc['ok'], x), r['ok'])
    # 费用登记
    ws = wb[FY]
    check_tips(ws, FYc, X['fy'], '费用登记', chk)
    for r in M['fy']:
        x = R0 + r['i'] - 1
        chk(f'费用登记 第{x}行 实际－暂估', V(ws, FYc['diff'], x), r['diff'])
        chk(f'费用登记 第{x}行 暂估情况', V(ws, FYc['rst'], x), r['rst'])
        chk(f'费用登记 第{x}行 入账日', V(ws, FYc['rd'], x), r['rd'] if r['ok'] else 0)
    # 资金流水
    ws = wb[ZJ]
    check_tips(ws, ZJc, X['cash'], '资金流水', chk)
    for r in M['zj']:
        x = R0 + r['i'] - 1
        chk(f'资金流水 第{x}行 流水号', V(ws, ZJc['sn'], x), r['sn'])
        chk(f'资金流水 第{x}行 余额', V(ws, ZJc['bal'], x), r['bal'] if r['ok'] else '')
        chk(f'资金流水 第{x}行 已分配', V(ws, ZJc['alloc'], x), r['alloc_u'] if r['alloc_u'] else '')
        chk(f'资金流水 第{x}行 归属业务线', V(ws, ZJc['own_l'], x), r['own_l'])
        chk(f'资金流水 第{x}行 自己这部分', V(ws, ZJc['own'], x), r['own'])
    # 资金分配
    ws = wb[FP]
    check_tips(ws, FPc, X['alloc'], '资金分配', chk)
    for f in M['fp']:
        x = R0 + f['i'] - 1
        par = M['zj'][f['prow'] - 1] if f['prow'] else None
        chk(f'资金分配 第{x}行 流水金额', V(ws, FPc['p_amt'], x), abs(par['gross']) if par else '')
        chk(f'资金分配 第{x}行 业务线码', V(ws, FPc['l_i'], x), f['l_i'])
        chk(f'资金分配 第{x}行 收－支', V(ws, FPc['cash'], x), f['cash'])
    # 期初余额 (税费口径＝暂估 here)
    ws = wb[QC]
    check_tips(ws, QCc, X['qc'], '期初余额', chk)
    # 发票
    for sh, cmap, rows in ((XP, XPc, X['xp']), (JP, JPc, X['jp'])):
        ws = wb[sh]
        check_tips(ws, cmap, rows, sh, chk)
        for n_, r in enumerate(M['xp' if sh == XP else 'jp']):
            x = R0 + n_
            chk(f'{sh} 第{x}行 税额', V(ws, cmap['tax'], x), xr(r['total'] / (1 + r['x']['rate']) * r['x']['rate']))
    # 往来单位 balances and tips
    ws = wb[DW]
    for n_, p in enumerate(PARTIES):
        x = R0 + n_
        ap, o, loan = party_all(M, n_ + 1)
        chk(f'往来单位 {p[0]} 应付余额', V(ws, DWc['ap'], x), ap)
        chk(f'往来单位 {p[0]} 其他往来', V(ws, DWc['o'], x), o)
        chk(f'往来单位 {p[0]} 借款', V(ws, DWc['loan'], x), loan)
        chk(f'往来单位 {p[0]} 提示', tx(V(ws, DWc['tip'], x)), '')
    # 资金账户 当前余额 and the other 基础资料 tips
    ws = wb[JC]
    for name in ACC_NAMES:
        a = ACC[name]
        x = AC0 + a['i'] - 1
        bal = xr(a['open'] + S(M['zj'], 'gross', lambda r: r['acct_i'] == a['i']) + S(M['zj'], 'xfer', lambda r: r['peer_i'] == a['i']))
        chk(f'账户 {name} 当前余额', V(ws, ACc['bal'], x), bal)
        want = '注意：余额是负数（期初没填，或漏记了收入）' if (bal < 0 and a['type'] != '私账') else ''
        chk(f'账户 {name} 提示', tx(V(ws, ACc['tip'], x)), want)
    for col, r0, r1, lab in ((PFc['tip'], PF0, PF1, '平台'), (SHc['tip'], SH0, SH1, '店铺'), (BTc['tip'], BT0, BT1, '业务类型'),
                             (FTc['tip'], FT0, FT1, '分摊比例'), (KAc['tip'], KA0, KA1, '客户归并')):
        bad = [(x, V(ws, col, x)) for x in range(r0, r1 + 1) if tipclass(V(ws, col, x)) in ('red', 'orange')]
        chk(f'基础资料 {lab} 没有红字、注意', bad, [])
    bad = [(x, V(ws, LBc['tip'], x)) for x in range(LB0, LB1 + 1) if tipclass(V(ws, LBc['tip'], x)) in ('red', 'orange')]
    chk('基础资料 收支类别 没有红字、注意', bad, [])
    chk('基础资料 共同费用 合计', [V(ws, FTc['tot'], FT0 + i) for i in range(len(RATIOS))], [1.0] * len(RATIOS))
    chk('基础资料 最后日', V(ws, JCh['open'], 9), max([OPEN] + [r['date_u'] for r in M['dd'] if r['date_u']]
                                                       + [r['date_u'] for r in M['zj'] if r['date_u']]
                                                       + [r['date_u'] for r in M['fy'] if r['date_u']]))


def tip_counts(wb):
    out = []
    for sh in ROWS['home_tip_sheets']:
        ws = wb[sh]
        col = {DD: DDc, FY: FYc, ZJ: ZJc, FP: FPc, QC: QCc, XP: XPc, JP: JPc, DW: DWc}[sh]['tip']
        r1 = {DD: DD1, FY: FY1, ZJ: ZJ1, FP: FP1, QC: QC1, XP: XP1, JP: JP1, DW: DW1}[sh]
        cls = [tipclass(V(ws, col, x)) for x in range(R0, r1 + 1)]
        out.append((cls.count('red'), cls.count('orange')))
    return out


def unit_pl(F, u, key, which):
    m = F['P']['m']
    res = F['res']
    if which == 0:
        return sum(res[(b, m)][key] for b in UNITS_OF[u])
    return sum(res[(b, mm)][key] for b in UNITS_OF[u] for mm in range(1, m + 1))


def bucket(F, b, key, which):
    m = F['P']['m']
    res = F['res']
    if which == 0:
        return res[(b, m)][key]
    return sum(res[(b, mm)][key] for mm in range(1, m + 1))


def check_view(wb, M, name, chk):
    v = VIEWS[name]
    F = view_figs(M, v)
    P_ = F['P']
    tag = f'[{name}]'
    revk = ('rev_full', 'rev_net', 'rev_ic', 'rev_oth')
    # ---------------- 利润表
    ws = wb[LR]
    rows = ROWS['pl']
    cols_m, cols_y = ROWS['pl_cols']
    tot = {}
    for which, cols in ((0, cols_m), (1, cols_y)):
        el = {}
        for key, _ in LG.PL_LINES:
            x = rows[key]
            vals = [unit_pl(F, u, key, which) for u in range(1, 6)]
            for u in range(1, 6):
                chk(f'{tag} 利润表 {key} {"本月" if which == 0 else "本年"} {UNITS[u - 1]}', V(ws, cols[u - 1], x), xr(vals[u - 1]))
            if key in ('rev_ic', 'ic'):
                e = -sum(vals)
            elif key == 'gp':
                e = el['rev_ic'] - el['ic']
            elif key in ('op', 'np'):
                e = el['gp']
            else:
                e = 0
            el[key] = e
            chk(f'{tag} 利润表 {key} 内部抵销', V(ws, cols[5], x), e)
            chk(f'{tag} 利润表 {key} 合计', V(ws, cols[6], x), sum(vals) + e)
            tot[(which, key)] = sum(vals) + e
        for cc_i, cc in enumerate(cols):
            rv = (unit_pl(F, cc_i + 1, 'rev_full', which) + unit_pl(F, cc_i + 1, 'rev_net', which)) if cc_i < 5 else \
                (0 if cc_i == 5 else tot[(which, 'rev_full')] + tot[(which, 'rev_net')])
            gp = unit_pl(F, cc_i + 1, 'gp', which) if cc_i < 5 else (el['gp'] if cc_i == 5 else tot[(which, 'gp')])
            npv = unit_pl(F, cc_i + 1, 'np', which) if cc_i < 5 else (el['np'] if cc_i == 5 else tot[(which, 'np')])
            x0 = 5 + len(LG.PL_LINES)
            chk(f'{tag} 利润表 毛利率 {cc}', V(ws, cc, x0), gp / rv if abs(rv) > 1e-9 else '', 1e-6)
            chk(f'{tag} 利润表 净利率 {cc}', V(ws, cc, x0 + 1), npv / rv if abs(rv) > 1e-9 else '', 1e-6)
    den = tot[(1, 'rev_full')] + tot[(1, 'rev_net')] + tot[(1, 'rev_oth')]
    for key, _ in LG.PL_LINES:
        chk(f'{tag} 利润表 {key} 占收入', V(ws, 'P', rows[key]), tot[(1, key)] / den if den else '', 1e-6)
    # ---------------- 业务线经营
    ws = wb[YW]
    rows = ROWS['yw']
    cols_m, cols_y = ROWS['yw_cols']
    dd = M['dd']
    for which, cols, lo in ((0, cols_m, P_['m0']), (1, cols_y, P_['y0'])):
        lab = '本月' if which == 0 else '本年'
        inper = lambda r: r['date_u'] is not None and lo <= r['date_u'] <= P_['m1']
        colv = {}
        for b in range(1, 7):
            g = lambda k: bucket(F, b, k, which)
            vals = {
                'boss': ['负责人甲', '负责人乙', '负责人丙', '负责人丁'][b - 1] if b <= 4 else '',
                'n': sum(1 for r in dd if r['first'] and r['ok'] and r['line_i'] == b and inper(r)) if b <= 4 else 0,
                'sales': sum(r['amt'] for r in dd if r['ok'] and r['line_i'] == b and inper(r)) if b <= 4 else 0,
                'rev': g('rev_full') + g('rev_net'), 'cost1': g('c1'), 'costo': sum(g(f'c{i}') for i in range(2, 9)),
                'icn': g('rev_ic') - g('ic'), 'oth': g('rev_oth'), 'gp': g('gp'), 'tax': g('tax'),
                'exp': g('sell') + g('admin') + g('fin'), 'share': g('share'), 'nonop': g('nin') - g('nout'), 'np': g('np')}
            vals['gpr'] = vals['gp'] / vals['rev'] if abs(vals['rev']) > 1e-9 else ''
            vals['npr'] = vals['np'] / vals['rev'] if abs(vals['rev']) > 1e-9 else ''
            colv[b] = vals
        t = {k: sum(colv[b][k] for b in range(1, 7)) for k in colv[1] if k not in ('boss', 'gpr', 'npr')}
        t['boss'] = ''
        t['icn'] = 0
        t['gpr'] = t['gp'] / t['rev'] if abs(t['rev']) > 1e-9 else ''
        t['npr'] = t['np'] / t['rev'] if abs(t['rev']) > 1e-9 else ''
        colv[7] = t
        for b in range(1, 8):
            for key, x in rows.items():
                want = colv[b][key]
                if isnum(want) and key not in ('gpr', 'npr', 'n'):
                    want = xr(want)
                chk(f'{tag} 业务线经营 {lab} {(BUCKETS + ["合计"])[b - 1]} {key}', V(ws, cols[b - 1], x), want,
                    1e-6 if key in ('gpr', 'npr') else 0.006)
    # ---------------- 月度利润
    ws = wb[YD]
    views = LINES + ['家纺非主营', '办公室', '待分配', '合计']
    sets = {1: {1}, 2: {2}, 3: {3}, 4: {4}, 5: {1, 2}, 6: {5}, 7: {6}, 8: {1, 2, 3, 4, 5, 6}}
    k8 = views.index(v['yd']) + 1
    for key, x in ROWS['yd'].items():
        allm = 0
        for mm in range(1, 13):
            val = 0 if (k8 == 8 and key in ('rev_ic', 'ic')) else xr(sum(F['res'][(b, mm)][key] for b in sets[k8]))
            allm += val
            chk(f'{tag} 月度利润 {v["yd"]} {key} {mm}月', V(ws, CL(1 + mm), x), val)
        chk(f'{tag} 月度利润 {key} 全年', V(ws, 'N', x), allm)
    # ---------------- 资产负债表
    ws = wb[ZC]
    for key, x in ROWS['bs'].items():
        for u in range(1, 7):
            for j, dk in enumerate(('e', 's')):
                cc = CL(2 + (u - 1) * 2 + j)
                chk(f'{tag} 资产负债表 {key} {(UNITS + ["合计"])[u - 1]} {dk}', V(ws, cc, x), F['bs'][(u, dk)][key])
    # ---------------- 订单利润
    ws = wb[DLR]
    cols = ROWS['ord']['cols']
    lst = [o for o in F['od'] if o['sel']]
    x0 = ROWS['ord']['list0']
    for j, o in enumerate(lst, 1):
        x = x0 + j - 1
        want = dict(K=j, no=o['no'], line=LINES[o['line'] - 1] if o['line'] else '', shop=o['shop'], cus=o['cus'], btype=o['btype'],
                    date=o['date'], rate=o['op'] / o['amt'] if o['amt'] else '', rcv=o['rcv_e'], ar=o['ar_e'])
        for k in cols:
            if k not in want:
                want[k] = o[k]
            chk(f'{tag} 订单利润 {o["no"]} {k}', V(ws, cols[k], x), want[k], 1e-6 if k == 'rate' else 0.006)
    chk(f'{tag} 订单利润 列完了', V(ws, cols['K'], x0 + len(lst)), '')
    for k in ('amt', 'rev', 'cost' if 'cost' in cols else 'gp', 'op', 'share', 'mp'):
        if k in cols:
            chk(f'{tag} 订单利润 合计 {k}', V(ws, cols[k], 6), sum(o[k] for o in lst))
    chk(f'{tag} 订单利润 合计 已收', V(ws, cols['rcv'], 6), sum(o['rcv_e'] for o in lst))
    chk(f'{tag} 订单利润 合计 未收', V(ws, cols['ar'], 6), sum(o['ar_e'] for o in lst))
    # ---------------- 应收账款
    ws = wb[YS]
    cols = ROWS['ar']['cols']
    lst = [o for o in F['od'] if o['fa']]
    x0 = ROWS['ar']['list0']
    for j, o in enumerate(lst, 1):
        x = x0 + j - 1
        age = (P_['m1'] - o['date']).days if o['date'] else ''
        want = dict(K=j, no=o['no'], line=LINES[o['line'] - 1] if o['line'] else '', cus=o['cus'], shop=o['shop'], date=o['date'],
                    due=o['arx_e'] + o['ar0'], got=o['rcv_e'], left=o['ar_e'], age=age,
                    od='逾期' if (o['ar_e'] > 0 and o['date'] and age > 90) else '')
        for k in cols:
            chk(f'{tag} 应收账款 {o["no"]} {k}', V(ws, cols[k], x), want[k])
    chk(f'{tag} 应收账款 列完了', V(ws, cols['K'], x0 + len(lst)), '')
    chk(f'{tag} 应收账款 合计 未收', V(ws, cols['left'], 6), sum(o['ar_e'] for o in lst))
    chk(f'{tag} 应收账款 合计 应收', V(ws, cols['due'], 6), sum(o['arx_e'] + o['ar0'] for o in lst))
    # ---------------- 客户分析
    ws = wb[KF]
    for side, ck in (('p', 'colp'), ('c', 'colc')):
        cols = ROWS['kf'][ck]
        lst = [w for w in F['kd'][side] if w['act']]
        for j, w in enumerate(lst, 1):
            x = LIST0_ + j - 1
            for k in cols:
                want = j if k == 'K' else w[k]
                chk(f'{tag} 客户分析{side} {w["cus"]} {k}', V(ws, cols[k], x), want)
        chk(f'{tag} 客户分析{side} 列完了', V(ws, cols['K'], LIST0_ + len(lst)), '')
        for k in ('n', 'sales', 'ref', 'rev', 'gp', 'ar'):
            chk(f'{tag} 客户分析{side} 合计 {k}', V(ws, cols[k], 6), sum(w[k] for w in lst))
    # ---------------- 往来余额
    ws = wb[WL]
    cols = ROWS['wl']['cols']
    lst = [w for w in F['wd'] if w['act']]
    for j, w in enumerate(lst, 1):
        x = LIST0_ + j - 1
        for k in cols:
            want = j if k == 'K' else w[k]
            chk(f'{tag} 往来余额 {w["name"]} {k}', V(ws, cols[k], x), want)
    chk(f'{tag} 往来余额 列完了', V(ws, cols['K'], LIST0_ + len(lst)), '')
    for k in ('apTs', 'apin', 'apout', 'apTe', 'oTs', 'oTe', 'loanTs', 'loanTe'):
        chk(f'{tag} 往来余额 合计 {k}', V(ws, cols[k], 6), sum(w[k] for w in lst))
    # ---------------- 资金报表
    ws = wb[ZB]
    zb = ROWS['zb']
    cols = zb['cols']
    for j, w in enumerate(F['zb'], 1):
        x = zb['first'] + j - 1
        for k in cols:
            chk(f'{tag} 资金报表 第{j}个账户 {k}', V(ws, cols[k], x), '' if w is None else w[k])
    for k in cols:
        if k not in ('name', 'unit'):
            chk(f'{tag} 资金报表 合计 {k}', V(ws, cols[k], zb['total']), sum(w[k] for w in F['zb'] if w))
    for u in range(1, 6):
        x = zb['units'] + u - 1
        b = F['bs'][(u, 'e')]
        chk(f'{tag} 资金报表 {UNITS[u - 1]} 账户实存', V(ws, 'C', x), b['cash'])
        chk(f'{tag} 资金报表 {UNITS[u - 1]} 归属资金', V(ws, 'D', x), b['own'])
        chk(f'{tag} 资金报表 {UNITS[u - 1]} 差', V(ws, 'E', x), b['cash'] - b['own'])
    # ---------------- 共同费用分摊
    ws = wb[FT]
    stm = {s['ym']: s for s in F['st']}
    sums = defaultdict(float)
    for mm in range(1, 13):
        s = stm.get(P_['y'] * 100 + mm)
        x = 3 + mm
        chk(f'{tag} 共同费用分摊 {mm}月 净费用', V(ws, 'B', x), s['pool'] if s else 0)
        sums['B'] += s['pool'] if s else 0
        for b in range(1, 5):
            chk(f'{tag} 共同费用分摊 {mm}月 比例{b}', V(ws, CL(2 + b), x), s['r'][b - 1] if s else 0, 1e-9)
            chk(f'{tag} 共同费用分摊 {mm}月 分到{b}', V(ws, CL(6 + b), x), s['a'][b - 1] if s else 0)
            sums[CL(6 + b)] += s['a'][b - 1] if s else 0
    for c_, val in sums.items():
        chk(f'{tag} 共同费用分摊 全年 {c_}', V(ws, c_, 16), val)
    # ---------------- 发票汇总
    ws = wb[FPH]
    fx = ROWS['fph']
    xp, jp = M['xp'], M['jp']
    tot = defaultdict(float)
    for mm in range(1, 13):
        ymv = P_['y'] * 100 + mm
        x = fx['month0'] + mm - 1
        want = dict(B=sum(r['total'] for r in xp if r['mi'] == ymv and r['ok']), C=sum(r['tax_u'] for r in xp if r['mi'] == ymv),
                    D=sum(r['total'] for r in jp if r['mi'] == ymv and r['ok']), E=sum(r['tax_u'] for r in jp if r['mi'] == ymv),
                    F=sum(r['auth_u'] for r in jp if r['mi'] == ymv))
        want['G'] = want['C'] - want['F']
        for c_, val in want.items():
            chk(f'{tag} 发票汇总 {mm}月 {c_}', V(ws, c_, x), val)
            tot[c_] += val
    for c_, val in tot.items():
        chk(f'{tag} 发票汇总 全年 {c_}', V(ws, c_, 16), val)
    yr = lambda r: P_['yc'] <= r['mi'] <= P_['ymc']
    for i in range(CP1 - CP0 + 2):
        ci_ = i + 1 if i <= CP1 - CP0 else 0
        x = fx['comp0'] + i
        want = dict(B=sum(r['total'] for r in xp if r['comp_i'] == ci_ and r['ok'] and yr(r)),
                    C=sum(r['tax_u'] for r in xp if r['comp_i'] == ci_ and yr(r)),
                    D=sum(r['total'] for r in jp if r['comp_i'] == ci_ and r['ok'] and yr(r)),
                    E=sum(r['tax_u'] for r in jp if r['comp_i'] == ci_ and yr(r)),
                    F=sum(r['auth_u'] for r in jp if r['comp_i'] == ci_ and yr(r)))
        for c_, val in want.items():
            chk(f'{tag} 发票汇总 公司{ci_} {c_}', V(ws, c_, x), val)
    for i in range(6):
        li = i + 1 if i < 5 else 0
        x = fx['line0'] + i
        want = dict(B=sum(r['total'] for r in xp if r['line_i'] == li and r['ok'] and yr(r)),
                    C=sum(r['tax_u'] for r in xp if r['line_i'] == li and yr(r)),
                    D=sum(r['total'] for r in jp if r['line_i'] == li and r['ok'] and yr(r)),
                    E=sum(r['tax_u'] for r in jp if r['line_i'] == li and yr(r)),
                    F=sum(r['auth_u'] for r in jp if r['line_i'] == li and yr(r)))
        for c_, val in want.items():
            chk(f'{tag} 发票汇总 业务线{li} {c_}', V(ws, c_, x), val)
    sup = []
    for p in range(1, len(PARTIES) + 1):
        due = xr(S(M['dd'], 'aps', lambda r: r['sup_i'] == p and r['date_u'] is not None and P_['y0'] <= r['date_u'] <= P_['m1'])
                 + S(M['fy'], 'apv', lambda r: r['party_i'] == p and r['kind'] == K['订单费用'] and r['rd'] is not None
                     and P_['y0'] <= r['rd'] <= P_['m1']))
        got = xr(sum(r['total'] for r in jp if r.get('sup_i') == p and r['ok'] and yr(r)))
        if abs(due) > 0.005 or abs(got) > 0.005:
            sup.append((PARTIES[p - 1][0], due, got))
    for j, (nm_, due, got) in enumerate(sup):
        x = fx['sup0'] + j
        chk(f'{tag} 发票汇总 供应商 {nm_}', [V(ws, c_, x) for c_ in 'ABCD'], [nm_, due, got, xr(due - got)])
    chk(f'{tag} 发票汇总 供应商 列完了', V(ws, 'A', fx['sup0'] + len(sup)), '')
    # ---------------- 利润与现金差异
    ws = wb[CX]
    rows = ROWS['cx']
    for u in range(1, 7):
        e, s = F['bs'][(u, 'e')], F['bs'][(u, 's')]
        d = lambda f: f(e) - f(s)
        want = dict(np=d(lambda b: b['re']), ar=-d(lambda b: b['ar'] - b['adv']), ap=d(lambda b: b['ap'] - b['pre']),
                    o=-d(lambda b: b['oar'] - b['oap']), loan=d(lambda b: b['loan']), tax=d(lambda b: b['taxp']),
                    t=-d(lambda b: b['tpre'] - b['tacc']), cap=d(lambda b: b['cap']), ic=-d(lambda b: b['icr'] - b['icp']))
        want['sum'] = sum(want.values())
        want['act'] = e['cash'] - s['cash']
        want['chk'] = 0
        for key, x in rows.items():
            chk(f'{tag} 利润与现金差异 {(UNITS + ["合计"])[u - 1]} {key}', V(ws, CL(1 + u), x), want[key])
    # ---------------- 首页
    ws = wb[HOME]
    x0 = ROWS['home_units']
    for u in range(1, 7):
        x = x0 + u - 1
        if u <= 5:
            rev = lambda w: sum(unit_pl(F, u, k, w) for k in revk)
            npv = lambda w: unit_pl(F, u, 'np', w)
        else:
            rev = lambda w: sum(unit_pl(F, uu, k, w) for uu in range(1, 6) for k in revk) - sum(unit_pl(F, uu, 'rev_ic', w) for uu in range(1, 6))
            npv = lambda w: sum(unit_pl(F, uu, 'np', w) for uu in range(1, 6))
        b = F['bs'][(u, 'e')]
        want = dict(B=xr(rev(0)), C=xr(npv(0)), D=xr(rev(1)), E=xr(npv(1)), F=b['cash'], G=b['ar'] - b['adv'], H=b['ap'] - b['pre'],
                    I=b['icn'] if u <= 5 else b['icr'] - b['icp'], J='✔ 平')
        for c_, val in want.items():
            chk(f'{tag} 首页 {(UNITS + ["合计"])[u - 1]} {c_}', V(ws, c_, x), val)
    x0 = ROWS['home_lines']
    for b in range(1, 5):
        x = x0 + b - 1
        cnt = lambda lo: sum(1 for r in dd if r['first'] and r['ok'] and r['line_i'] == b and lo <= r['date_u'] <= P_['m1'])
        amt = lambda lo: sum(r['amt'] for r in dd if r['ok'] and r['line_i'] == b and lo <= r['date_u'] <= P_['m1'])
        want = dict(B=['负责人甲', '负责人乙', '负责人丙', '负责人丁'][b - 1], C=cnt(P_['m0']), D=amt(P_['m0']), E=xr(bucket(F, b, 'np', 0)),
                    F=cnt(P_['y0']), G=amt(P_['y0']), H=xr(bucket(F, b, 'np', 1)), I=xr(bucket(F, b, 'gp', 1)),
                    J=xr(bucket(F, b, 'share', 1)))
        for c_, val in want.items():
            chk(f'{tag} 首页 {LINES[b - 1]} {c_}', V(ws, c_, x), val)
    x0 = ROWS['home_tips']
    for i, (red, orange) in enumerate(tip_counts(wb)):
        chk(f'{tag} 首页 提示 {ROWS["home_tip_sheets"][i]}', (V(ws, 'B', x0 + i), V(ws, 'C', x0 + i)), (red, orange))
    zj, fp, fy = M['zj'], M['fp'], M['fy']
    od = F['od']
    closed = CLOSED
    late_fy = [r for r in fy if r['live'] and r['rd'] and r['rd'] <= closed and r['date_u'] > closed]
    late_zj = [r for r in zj if r['ok'] and K['订单费用'] <= r['kind'] <= K['税费'] and r['rd'] <= closed and r['date_u'] > closed]
    mds = [s for s in F['st'] if P_['yc'] <= s['ym'] <= P_['ymc'] and abs(s['pool']) > 0.005 and not s['ok']]
    want = [
        (sum(1 for r in zj if r['own_u'] == 5 and abs(r['own']) > 0.005) + sum(1 for f in fp if f['unit_i'] == 5 and f['ok']),
         xr(sum(abs(r['own']) for r in zj if r['own_u'] == 5) + sum(abs(f['cash']) for f in fp if f['unit_i'] == 5))),
        (sum(1 for r in zj if r['alloc_u'] > 0 and abs(r['alloc_u'] - abs(r['gross'])) > 0.005),
         xr(sum(abs(r['gross']) - r['alloc_u'] for r in zj if r['alloc_u'] > 0 and abs(r['alloc_u'] - abs(r['gross'])) > 0.005))),
        (sum(1 for r in fy if r['est'] == 1 and r['live'] == 1), sum(r['amt_u'] for r in fy if r['est'] == 1)),
        (sum(1 for o in od if o['status'] == '待核'), sum(o['amt'] for o in od if o['status'] == '待核')),
        (len(late_fy) + len(late_zj), xr(sum(r['amt_u'] for r in late_fy) - sum(r['own'] for r in late_zj))),
        (len(mds), ''),
        (int(abs(sum(r['ic'] for r in M['qc'])) > 0.005), xr(sum(r['ic'] for r in M['qc']))),
    ]
    x0 = ROWS['home_checks']
    for i, (n_, amt_) in enumerate(want):
        chk(f'{tag} 首页 检查{i + 1} 数量', V(ws, 'I', x0 + i), n_)
        chk(f'{tag} 首页 检查{i + 1} 金额', V(ws, 'J', x0 + i), amt_)


LIST0_ = report87.LIST0
VIEW_RECALC = {}


def load_view(recalc, outdir, name, reuse):
    import build87
    global TAXMODE
    path = os.path.join(outdir, f'_test_{name}.xlsx')
    VIEW.clear()
    VIEW.update(VIEWS[name])
    TAXMODE = VIEWS[name]['tax']
    if not (reuse and os.path.exists(path)):
        info = build87.recalc_merged(path, recalc, fill_entry, fill_report)
        VIEW_RECALC[name] = info
        print(name, 'recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
    else:
        wb = build87.build_entry()
        report87.build_report(wb, ext=False)              # fills ROWS
    return load_workbook(path, data_only=True)


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    res = []
    chk = checker(res)
    M = model()
    for n_ in ('v1', 'v2', 'v3'):
        wb = load_view(recalc, outdir, n_, reuse)
        if n_ in VIEW_RECALC:
            chk(f'[{n_}] 公式错误', VIEW_RECALC[n_].get('total_errors'), 0)
        if n_ == 'v1':
            check_entry(wb, M, chk)
        if n_ == 'v3':
            x = R0 + next(i for i, q in enumerate(data()['qc']) if q['item'] == '应交税费')
            chk('[v3] 期初余额 应交税费 实缴的提示', tx(V(wb[QC], QCc['tip'], x)).startswith('注意：税费口径是实缴'), True)
        n0 = len(res)
        check_view(wb, M, n_, chk)
        print(f'{n_}: {sum(res[n0:])}/{len(res) - n0} ok')
    n_ok = sum(res)
    print(f'\n{n_ok}/{len(res)} ok')
    return n_ok == len(res)


if __name__ == '__main__':
    if '--pair' in sys.argv:       # the two linked books with the synthetic data (示范 with --clean, and for linkcheck87.py)
        import build87
        CLEAN = '--clean' in sys.argv
        VIEW.update(VIEWS['v2'] if not CLEAN else dict(y=2026, m=3, op='本年', kf='本年', yd='合计', tax=1))
        TAXMODE = VIEW['tax']
        build87.main(sys.argv[2], sys.argv[1], fill=lambda wb: fill_entry(wb, CLEAN), fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
