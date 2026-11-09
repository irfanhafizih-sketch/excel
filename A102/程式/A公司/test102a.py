"""Synthetic test of A102 A公司 (砂石加工合资公司): 开账 2025-10-01, data 2025-10..2026-03, 录入本截止日期 2026-03-15 (so the entry book's
own columns cut in the middle of a month and the reports at month ends are checked separately).
Four customers (甲公司 priced per product with a mid-February change, 乙建材 per 原石投料, 丙 and 丁 on the all-customer 成品 price
that changes in February; one customer prepaid; one written off), six suppliers (electricity bills, diesel deliveries, wear parts with
a typed-over amount and a return, repairs without invoices, rent, an equipment maker), two partners (shareholding 60/40, paid-in capital,
partner loans both ways, dividends declared by percentage with one amount typed over and paid in part), five employees (生产 and 管理,
one leaving), seven fixed assets (bought before 开账 with auto and typed 开账前已提, one fully depreciated, bought after 开账 with and
without a supplier, one 管理, one sold with the money partly received), 月末库存 carried over months, loans and 往来 categories with
opening balances, a private card, internal transfers, and the 电子税务局 exports pasted as they are (title row, 基础信息 and 明细, the
same invoice in both, pasted twice, 作废, 红字, before 开账, another company's invoice, names that do not match, one picked by hand),
plus rows typed wrong. Every auto column and tip of the entry book and every report figure are compared with an independent Python
model, for three looks of the 首页: empty (= 2026年3月, the last record), 2025年12月 (开账 year: 年初 = the day before 开账) and
2026年2月, each with a different 加工结算单 (customer, dates).
usage: test102a.py <recalc.py> <输出资料夹> [--reuse]
       test102a.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import calendar
import datetime as dt
import math
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CLx
from layout102a import *
from presets102a import ACCOUNTS as PRE_ACC, CATS as PRE_CATS, PRODUCTS as PRE_PROD
import report102a
import stmt102a
import ledger102a
from rbase102a import (ROWS, HOME, LR, ZCB, SCT, CB, DZ, JS, YF, GQ, ZJB, GZH, ZB, FPH, N_KH, N_GY, N_ACC, N_CAT, N_YG, N_ZC, N_FH,
                       KC_IDX)
import build102a

D = dt.date
DAY = dt.timedelta(days=1)
OPEN = D(2025, 10, 1)
ASOF = D(2026, 3, 15)
TITLE = '示范砂石加工（假资料）'
FULL = '示范砂石加工有限公司'
CLEAN = False
TERM0, SALV0, LIFE0 = 1, 0.05, 5
WAGE0, WH0 = 36000, 4200
RATE0 = 0.13


# ============================================================================= helpers
def xr(x, n=2):
    """Excel ROUND (half away from zero, from the value as shown with 15 significant digits)"""
    if x < 0:
        return -xr(-x, n)
    return float(Decimal('%.15g' % x).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if isnum(v) else 0


def tx(v):
    return '' if v is None else str(v).strip()


def edate(d, m):
    y, mo = divmod(d.month - 1 + m, 12)
    y += d.year
    mo += 1
    return D(y, mo, min(d.day, calendar.monthrange(y, mo)[1]))


def eom(d, m=0):
    y, mo = divmod(d.month - 1 + m, 12)
    y += d.year
    mo += 1
    return D(y, mo, calendar.monthrange(y, mo)[1])


def mi(d):
    return d.year * 12 + d.month


def dep_t(d):
    return mi(d) - (1 if d < eom(d) else 0)


def pct(v):
    return (v / 100 if v > 1 else v) if isnum(v) else 0


def rate_of(v):
    if tx(v) == '':
        return ''
    if isnum(v):
        x = v
    else:
        s = tx(v)
        try:
            x = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return ''
    return x / 100 if x >= 1 else x


def numv(v):
    if isnum(v):
        return v
    try:
        return float(tx(v).replace(',', '').replace('¥', ''))
    except ValueError:
        return 0


def datev(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, D):
        return v
    s = tx(v).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-')
    s = s.split(' ')[0]
    try:
        y, m, d = (int(x) for x in s.split('-'))
        return D(y, m, d)
    except ValueError:
        return ''


def first_pos(lst, v):
    """MATCH(v, lst, 0): 1-based position of the first equal item, 0 when not there"""
    for i, x in enumerate(lst, 1):
        if x == v and v != '':
            return i
    return 0


def isdate(v):
    return isinstance(v, D)


def lcg(seed):
    x = seed
    while True:
        x = (x * 1103515245 + 12345) % 2 ** 31
        yield x / 2 ** 31


# ============================================================================= the made-up books
PRODS = [p[0] for p in PRE_PROD] + [None] * (NP - len(PRE_PROD))
SHOW = [p or f'产品{k}' for k, p in enumerate(PRODS, 1)]
ACC_OPEN = {'A公司基本户': 500000, 'A公司一般户': 80000, '现金': 5000, '经办人私户': -3000}
ACC_NO = {'A公司基本户': '6222 0000 1111', 'A公司一般户': '6222 0000 2222'}
CAT_OPEN = {'银行借款': -300000, '押金保证金': 50000, '员工借支': 2000}
BAD_CATS = [('乱填的类别', '成本', '管理费用', '归属选错了'), ('没类型的', None, None, '类型没选')]

CUS = [  # name, 开票名称, 要发票, 账期, 期初应收, 期初未开票, 期初原石, 联系人
    ('甲公司', '甲砂石贸易有限公司', None, None, 120000, 120000, 3500, '刘经理'),
    ('乙建材', '乙建材有限公司', '是', 2, None, None, None, None),
    ('丙搅拌站', None, '否', 0, 8000, None, 200, None),
    ('丁老板', None, '否', None, -5000, None, None, None),
    ('老客户', None, None, None, None, None, None, None),
]
SUP = [  # name, 开票名称, 要发票, 账期, 默认类别, 期初应付, 期初未收票, 联系人
    ('供电公司', '国网某某供电公司', None, 0, '电费', None, None, None),
    ('柴油供应商', '某某石油销售有限公司', None, None, '柴油', 30000, 30000, '陈站长'),
    ('配件商', '某某矿山机械配件有限公司', None, 2, '易损件', None, None, None),
    ('设备厂', '某某重工机械有限公司', None, None, None, None, None, None),
    ('修理厂', None, '否', None, '配件维修', None, None, None),
    ('场地出租方', None, '否', None, '场地租金', None, None, None),
]
PTN = [  # name, 持股比例, 认缴, 期初实缴, 期初往来, 期初应付股利
    ('张老板', 0.6, 1200000, 1000000, None, None),
    ('李合伙人', 0.4, 800000, 600000, -20000, None),
]
EMP = [  # name, 岗位, 工资计入, 状态, 入职, 离职, 基本, 补贴, 个人社保, 公司社保
    ('王班长', '破碎班长', '生产', '在职', D(2023, 3, 1), None, 6000, 300, 400, 800),
    ('赵操作工', '筛分', None, '在职', None, None, 5000, None, 350, 700),
    ('钱铲车司机', '铲车', '生产', '在职', None, None, 5500, 200, None, None),
    ('孙会计', '会计', '管理', '在职', None, None, 4500, None, 300, 600),
    ('周经理', '经理', '管理', '离职', None, D(2026, 2, 15), 8000, None, 500, 1000),
]
PRICES = [  # 起用日期, 客户, 计价对象, 单价, hint
    (D(2025, 9, 1), None, '成品（全部规格）', 12, None),
    (D(2026, 2, 1), None, '成品（全部规格）', 13, None),
    (D(2025, 9, 1), '甲公司', '机制砂', 14, None),
    (D(2025, 9, 1), '甲公司', '石粉', 3, None),
    (D(2025, 9, 1), '甲公司', '瓜子片5-10', 12, None),
    (D(2025, 9, 1), '甲公司', '碎石10-20', 11, None),
    (D(2025, 9, 1), '甲公司', '碎石16-31.5', 10.5, None),
    (D(2025, 9, 1), '甲公司', '碎石20-40', 9.5, None),
    (D(2026, 2, 15), '甲公司', '机制砂', 15, None),
    (D(2025, 10, 1), '乙建材', '原石投料', 10, None),
    (D(2026, 2, 15), '乙建材', '原石投料', 10.5, None),
    (D(2026, 3, 1), '乙建材', '原石投料', 11, None),
    (D(2026, 3, 1), '丁老板', '成品（全部规格）', 14, None),
    (D(2026, 1, 1), '老客户', '成品（全部规格）', 25, '注意：这个客户「成品（全部规格）」和单个产品都设了单价'),
    (D(2026, 1, 1), '老客户', '机制砂', 30, '注意：这个客户「成品（全部规格）」和单个产品都设了单价'),
]
PRICES_BAD = [
    (D(2025, 9, 1), '甲公司', '机制砂', 99, '同一个客户、计价对象、起用日期上面已经有了'),
    (D(2025, 10, 1), '不认识的客户', '机制砂', 20, '客户不在【客户】表'),
    (D(2025, 10, 1), None, '碎石5-10', 20, '计价对象不在清单'),
    (D(2025, 10, 1), '丙搅拌站', '石粉', None, '没填单价'),
    (D(2026, 1, 1), '丙搅拌站', '碎石10-20', -5, '单价不能是负数'),
]
JIA_SPLIT = [0.34, 0.08, 0.12, 0.20, 0.13, 0.11]


def production():
    """生产日报 rows: (date, cus, recv, feed, {k: qty}, hours, down, reason, kwh, oil, fee, note, hint)"""
    rows = []
    g = lcg(102)
    rows.append(dict(date=D(2025, 9, 28), cus='甲公司', feed=900, q={1: 300, 4: 280}, hint='（开账以前的'))
    d = OPEN
    n_j = 0
    while d <= D(2026, 3, 31):
        holiday = D(2026, 2, 14) <= d <= D(2026, 2, 20)
        if d.weekday() != 6 and not holiday:
            n_j += 1
            feed = round(800 + 400 * next(g), 2)
            yld = 0.96 + 0.03 * next(g)
            q = {k + 1: round(feed * yld * sh, 2) for k, sh in enumerate(JIA_SPLIT)}
            r = dict(date=d, cus=None if n_j % 10 == 0 else '甲公司', feed=feed, q=q, hours=round(8 + 3 * next(g), 1),
                     kwh=round(feed * 2.1), oil=round(feed * 0.3))
            if n_j % 4 == 0:
                r['recv'] = round(feed * 4 + 200 * next(g), 2)
            if n_j % 7 == 3:
                r['down'] = round(1 + 2 * next(g), 1)
                r['reason'] = '换锤头'
            if d == D(2026, 3, 20):
                r['fee'] = 20000
                r['hint'] = '注意：加工费≠按单价算的'
            if d == D(2026, 2, 25):
                r['hours'], r['down'] = 20, 6
                r['hint'] = '注意：运行小时＋停机小时超过 24'
            rows.append(r)
            if (d - OPEN).days % 3 == 0:
                feed = round(300 + 200 * next(g), 2)
                q = {1: round(feed * 0.5, 2), 4: round(feed * 0.3, 2), 2: round(feed * 0.15, 2)}
                rows.append(dict(date=d, cus='乙建材', recv=round(feed * 1.1, 2), feed=feed, q=q))
            if (d - OPEN).days % 5 == 2:
                feed = round(150 + 100 * next(g), 2)
                q = {4: round(feed * 0.6, 2), 6: round(feed * 0.35, 2)}
                r = dict(date=d, cus='丙搅拌站', recv=feed, feed=feed, q=q)
                if d == D(2026, 1, 12):
                    r['q'] = {4: round(feed * 0.7, 2), 6: round(feed * 0.4, 2)}
                    r['hint'] = '注意：产量合计比投料还多'
                rows.append(r)
        d += DAY
    for dd, fee in ((D(2025, 11, 20), None), (D(2026, 1, 22), None), (D(2026, 2, 22), None), (D(2026, 3, 5), 1000)):
        feed = 50
        r = dict(date=dd, cus='丁老板', feed=feed, q={3: 47.5})
        if fee:
            r['fee'] = fee
            r['hint'] = '注意：加工费≠按单价算的'
        rows.append(r)
    rows.append(dict(date=D(2025, 11, 5), cus='乙建材', recv=600, note='只拉来原石，没加工'))
    rows.append(dict(date=D(2026, 3, 28), cus='甲公司', feed=500, note='今天的产量明天一起记', hint='注意：有吨数没有单价'))
    return rows


PROD_BAD = [
    dict(date=D(2026, 3, 2), cus='甲公司A', feed=100, q={1: 50}, hint='客户不在【客户】表'),
    dict(date=D(2026, 3, 2), cus='乙建材', feed=100, q={1: '一百'}, hint='吨数、小时、用电、柴油要填数字'),
    dict(date=D(2026, 3, 3), cus='甲公司', feed=100, q={8: 40}, hint='产量填在没有名字的产品栏'),
    dict(date='2026年3月4日', cus='甲公司', feed=100, q={1: 40}, hint='日期不对'),
]
ADJ = [  # date, cus, amt, kind, note, hint
    dict(date=D(2025, 11, 30), cus='甲公司', amt=-2000, kind='扣款', note='含泥量超标扣款'),
    dict(date=D(2026, 1, 31), cus='乙建材', amt=1500, kind='结算差额'),
    dict(date=D(2026, 2, 28), cus='丙搅拌站', amt=-8000, kind='坏账核销', note='开账时的欠款收不回来了'),
    dict(date=D(2026, 3, 20), cus='甲公司', amt=-500, kind='折让'),
    dict(date=D(2026, 3, 21), cus='乙建材', amt=300, kind='运费补贴', hint='注意：类型不是常用的那几种'),
]
ADJ_BAD = [
    dict(date=D(2026, 3, 22), cus='戊公司', amt=-100, kind='扣款', hint='客户不在【客户】表'),
    dict(date=D(2026, 3, 23), cus='甲公司', amt='五百', kind='扣款', hint='金额要填数字'),
    dict(date=D(2026, 3, 24), cus='丁老板', amt=200, kind='坏账核销', hint='注意：坏账核销一般填负数'),
]


def z(date, memo, inc=None, out=None, acct=None, cus=None, sup=None, ptn=None, peer=None, cat=None, hint=None, note=None):
    r = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, cus=cus, sup=sup, ptn=ptn, peer=peer, hint=hint, note=note)
    if cat is not None:
        r['cat'] = cat                 # typed over the light-green default
    return r


ZJ_ROWS = [
    z(D(2025, 9, 25), '开账前的', 1000, cus='甲公司', hint='（开账以前的'),
    z(D(2025, 10, 5), '收甲公司9月加工费', 120000, cus='甲公司'),
    z(D(2025, 10, 8), '发9月工资', out=36000, cat='发工资'),
    z(D(2025, 10, 10), '交9月社保个税', out=4200, cat='缴社保个税'),
    z(D(2025, 10, 15), '还经办人垫的钱', out=3000, peer='经办人私户'),
    z(D(2025, 10, 20), '付柴油款', out=20000, acct='A公司一般户', sup='柴油供应商'),
    z(D(2025, 10, 25), '交9月增值税', out=5000, cat='税费'),
    z(D(2025, 10, 31), '10月贷款利息', out=1500, cat='借款利息'),
    z(D(2025, 11, 1), '交环保保证金', out=10000, cat='押金保证金'),
    z(D(2025, 11, 5), '收甲公司10月加工费', 260000, cus='甲公司'),
    z(D(2025, 11, 8), '发10月工资', out=26000, cat='发工资'),
    z(D(2025, 11, 10), '交10月社保个税', out=3500, cat='缴社保个税'),
    z(D(2025, 11, 12), '收乙建材', 60000, cus='乙建材'),
    z(D(2025, 11, 15), '还李合伙人借款', out=20000, ptn='李合伙人', cat='股东借款往来'),
    z(D(2025, 11, 20), '付办公电脑', out=8000, cat='买卖设备'),
    z(D(2025, 11, 25), '付10月电费', out=40800, sup='供电公司'),
    z(D(2025, 11, 28), '买办公用品', out=1200, cat='办公费'),
    z(D(2025, 11, 30), '11月贷款利息', out=1500, cat='借款利息'),
    z(D(2025, 12, 1), '借流动资金贷款', 200000, cat='银行借款'),
    z(D(2025, 12, 3), '收丙搅拌站', 5000, cus='丙搅拌站'),
    z(D(2025, 12, 5), '取备用金', out=20000, peer='现金'),
    z(D(2025, 12, 6), '收甲公司（部分）', 150000, cus='甲公司'),
    z(D(2025, 12, 8), '发11月工资', out=30000, cat='发工资'),
    z(D(2025, 12, 10), '李合伙人实缴出资', 100000, ptn='李合伙人'),
    z(D(2025, 12, 15), '请客', out=2600, acct='现金', cat='业务招待'),
    z(D(2025, 12, 20), '付装载机', out=380000, cat='买卖设备'),
    z(D(2025, 12, 22), '付振动筛款', out=60000, sup='设备厂'),
    z(D(2025, 12, 28), '付11月电费', out=45000, sup='供电公司'),
    z(D(2025, 12, 31), '利息', 320, cat='利息收入'),
    z(D(2025, 12, 31), '12月贷款利息', out=1500, cat='借款利息'),
    z(D(2026, 1, 5), '借给张老板', out=20000, ptn='张老板', cat='股东借款往来'),
    z(D(2026, 1, 6), '收甲公司11月加工费', 280000, cus='甲公司'),
    z(D(2026, 1, 8), '发12月工资', out=30000, cat='发工资'),
    z(D(2026, 1, 10), '赵借支', out=1000, acct='现金', cat='员工借支'),
    z(D(2026, 1, 12), '收乙建材', 80000, cus='乙建材'),
    z(D(2026, 1, 15), '交12月增值税', out=6000, cat='税费'),
    z(D(2026, 1, 18), '经办人垫付招待费', out=1200, acct='经办人私户', cat='业务招待'),
    z(D(2026, 1, 20), '丁老板微信付款', 4000, acct='微信', cus='丁老板'),
    z(D(2026, 1, 25), '付一季度场地租金', out=30000, sup='场地出租方'),
    z(D(2026, 1, 26), '收丙搅拌站', 30000, cus='丙搅拌站'),
    z(D(2026, 1, 31), '1月贷款利息', out=1800, cat='借款利息'),
    z(D(2026, 2, 5), '付配件款', out=50000, sup='配件商'),
    z(D(2026, 2, 8), '发1月工资', out=32000, cat='发工资'),
    z(D(2026, 2, 10), '付张老板分红', out=150000, ptn='张老板', cat='支付分红'),
    z(D(2026, 2, 10), '付李合伙人分红', out=120000, ptn='李合伙人', cat='支付分红'),
    z(D(2026, 2, 10), '赵还借支', 1000, acct='现金', cat='员工借支'),
    z(D(2026, 2, 12), '张老板实缴出资', 50000, ptn='张老板'),
    z(D(2026, 2, 13), '收甲公司12月加工费', 290000, cus='甲公司'),
    z(D(2026, 2, 14), '收乙建材', 50000, cus='乙建材'),
    z(D(2026, 2, 15), '现金加柴油', out=2500, acct='现金', cat='柴油'),
    z(D(2026, 2, 20), '卖废铁', 900, cat='废料收入'),
    z(D(2026, 2, 28), '卖旧给料机', 12000, cat='买卖设备'),
    z(D(2026, 2, 28), '2月贷款利息', out=1800, cat='借款利息'),
    z(D(2026, 3, 1), '张老板还款', 5000, ptn='张老板', cat='股东借款往来'),
    z(D(2026, 3, 3), '收甲公司1月加工费', 300000, cus='甲公司'),
    z(D(2026, 3, 5), '付柴油款', out=35000, sup='柴油供应商'),
    z(D(2026, 3, 8), '发2月工资', out=31000, cat='发工资'),
    z(D(2026, 3, 10), '退回环保保证金', 50000, cat='押金保证金'),
    z(D(2026, 3, 12), '环保罚款', out=3000, cat='罚款赔偿'),
    z(D(2026, 3, 15), '还贷款', out=100000, cat='银行借款'),
    z(D(2026, 3, 18), '交一季度所得税', out=18000, cat='所得税'),
    z(D(2026, 3, 20), '退丙搅拌站多收的', out=2000, cus='丙搅拌站'),
    z(D(2026, 3, 22), '手续费', out=800, cat='银行手续费'),
    z(D(2026, 3, 25), '微信买筛网配件', out=2000, acct='微信', cat='易损件'),
    z(D(2026, 3, 28), '收甲公司2月加工费', 200000, acct='A公司一般户', cus='甲公司'),
    z(D(2026, 3, 31), '3月贷款利息', out=1800, cat='借款利息'),
    z(D(2026, 3, 31), '利息', 300, cat='利息收入'),
]
ZJ_BAD = [
    z(D(2026, 1, 9), '收付都填了', 100, 100, cus='甲公司', hint='一行只填收入或支出一边'),
    z(D(2026, 1, 11), '没分类', out=50, hint='收支类别没选'),
    z(D(2026, 1, 13), '客户写错', 100, cus='甲公司B', hint='客户不在【客户】表'),
    z(D(2026, 1, 14), '转给自己', out=100, acct='现金', peer='现金', hint='对方账户跟本账户一样'),
    z('2026年1月16日', '日期写成字', 100, cus='甲公司', hint='日期不对'),
    z(D(2026, 1, 17), '用了没类型的类别', out=70, cat='没类型的', hint='这个收支类别没设类型'),
    z(D(2026, 1, 19), '股东没填', 1000, cat='股东投入', hint='股东投入、支付分红、股东往来要填股东'),
]
CG_ROWS = [  # date, sup, item, qty, unit, price, amt (typed), cat (typed), need, hint
    dict(date=D(2025, 10, 1), sup='场地出租方', item='四季度场地租金', amt=30000),
    dict(date=D(2025, 10, 8), sup='柴油供应商', item='柴油', qty=3000, unit='升', price=7.6),
    dict(date=D(2025, 10, 18), sup='配件商', item='锤头', qty=20, unit='个', price=850),
    dict(date=D(2025, 10, 31), sup='供电公司', item='10月电费', qty=60000, unit='度', price=0.68),
    dict(date=D(2025, 11, 10), sup='柴油供应商', item='柴油', qty=3500, unit='升', price=7.55),
    dict(date=D(2025, 11, 18), sup='修理厂', item='修破碎机', amt=6500),
    dict(date=D(2025, 11, 30), sup='供电公司', item='11月电费', qty=66000, unit='度', price=0.68),
    dict(date=D(2025, 12, 2), sup='配件商', item='筛网', qty=10, unit='张', price=1200),
    dict(date=D(2025, 12, 12), sup='柴油供应商', item='柴油', qty=3000, unit='升', price=7.45),
    dict(date=D(2025, 12, 31), sup='供电公司', item='12月电费', qty=64000, unit='度', price=0.68),
    dict(date=D(2026, 1, 1), sup='场地出租方', item='一季度场地租金', amt=30000),
    dict(date=D(2026, 1, 15), sup='柴油供应商', item='柴油', qty=3200, unit='升', price=7.5),
    dict(date=D(2026, 1, 22), sup='配件商', item='衬板', qty=8, unit='块', price=3200, amt=26000, hint='注意：金额≠数量×单价'),
    dict(date=D(2026, 1, 31), sup='供电公司', item='1月电费', qty=62000, unit='度', price=0.68),
    dict(date=D(2026, 2, 26), sup='配件商', item='退衬板', amt=-3000),
    dict(date=D(2026, 2, 28), sup='供电公司', item='2月电费', qty=40000, unit='度', price=0.68),
    dict(date=D(2026, 3, 2), sup='柴油供应商', item='柴油', qty=3000, unit='升', price=7.7, need='否'),
    dict(date=D(2026, 3, 10), sup='修理厂', item='管理用车修理', amt=1800, cat='车辆费用'),
    dict(date=D(2026, 3, 20), sup='配件商', amt=500, hint='注意：没填品名'),
    dict(date=D(2026, 3, 31), sup='供电公司', item='3月电费', qty=70000, unit='度', price=0.68),
]
CG_BAD = [
    dict(date=D(2026, 2, 1), sup='不认识的', item='x', amt=100, hint='供应商不在【供应商】表'),
    dict(date=D(2026, 2, 2), sup='设备厂', item='没类别', amt=300, hint='收支类别没选'),
    dict(date=D(2026, 2, 3), sup='配件商', item='类别不对', amt=400, cat='股东投入', hint='这里只登成本、费用类的'),
]


def payroll():
    rows = [dict(month=D(2025, 9, 1), emp='王班长', hint='（开账以前月份的不算')]
    m = D(2025, 10, 1)
    while m <= D(2026, 3, 1):
        for e in EMP:
            name = e[0]
            if name == '周经理' and m > D(2026, 3, 1):
                continue
            r = dict(month=m + dt.timedelta(days=9), emp=name, days=26)
            if name == '王班长':
                r['tax'] = 30
                if m == D(2025, 12, 1):
                    r['ot'] = 800
                if m == D(2026, 1, 1):
                    r['ded'] = 200
            if name == '周经理':
                r['tax'] = 300
                if m == D(2026, 3, 1):
                    r['hint'] = '注意：员工表上他已经离职了'
            if name == '钱铲车司机' and m == D(2026, 3, 1):
                r['ot'] = 1200
            if name == '赵操作工' and m == D(2026, 2, 1):
                r['base'] = 4800                      # typed over the default
            rows.append(r)
        m = edate(m, 1)
    return rows


GZ_BAD = [dict(month=D(2026, 1, 20), emp='王班长', hint='这个人这个月上面已经有一行'),
          dict(month=D(2026, 1, 20), emp='吴某', hint='姓名不在【员工】表')]
FA_ROWS = [  # no, name, cat, bdate, cost, salv, years, line, pre, sup, ddate, dprice, hint
    dict(no='PS-01', name='颚式破碎机', cat='破碎机', bdate=D(2023, 5, 10), cost=680000, years=10),
    dict(no='PS-02', name='圆锥破碎机', cat='破碎机', bdate=D(2024, 3, 15), cost=520000, years=10, pre=50000),
    dict(no='SF-01', name='振动筛', cat='筛分机', bdate=D(2025, 10, 20), cost=160000, years=5, sup='设备厂'),
    dict(no='ZZ-01', name='装载机', cat='装载机', bdate=D(2025, 12, 5), cost=380000, salv=0.03, years=8),
    dict(no='GL-01', name='旧给料机', cat='给料机', bdate=D(2022, 1, 10), cost=60000, ddate=D(2026, 2, 20), dprice=15000),
    dict(no='BG-01', name='办公电脑', cat='办公设备', bdate=D(2025, 11, 15), cost=8000, years=3, line='管理'),
    dict(no='SS-01', name='皮带输送机', cat='输送机', bdate=D(2020, 1, 1), cost=50000),
    dict(no='PS-01', name='重复编号的电机', cat='电力设备', bdate=D(2025, 10, 5), cost=12000, years=5, hint='注意：编号重复了'),
]
FA_BAD = [
    dict(no='X-01', name='没原值的', cat='其他', bdate=D(2025, 11, 1), hint='没填原值'),
    dict(no='X-02', name='开账前卖掉的', cat='其他', bdate=D(2021, 1, 1), cost=10000, ddate=D(2025, 6, 30), dprice=1000,
         hint='（开账以前处置的'),
    dict(no='X-03', name='新买的', cat='其他', bdate=D(2026, 1, 10), cost=5000, pre=100, hint='开账以后买的，开账前已提不用填'),
]
FH_ROWS = [  # date, memo, total, {j: typed}, hint
    dict(date=D(2025, 9, 30), memo='开账前的分红', total=100000, hint='（开账以前的不算'),
    dict(date=D(2026, 1, 20), memo='2025年分红', total=300000),
    dict(date=D(2026, 3, 25), memo='一季度预分', total=50000, s={1: 26000}),
]
FH_BAD = [dict(date=D(2026, 3, 28), memo='填错栏', s={3: 1000}, hint='有金额的那一栏没有股东')]
KC_ROWS = [  # month, elem, amt, hint
    dict(month=D(2025, 9, 30), elem='柴油', amt=12000, hint='（开账以前的'),
    dict(month=D(2025, 9, 30), elem='易损件', amt=30000, hint='（开账以前的'),
    dict(month=D(2025, 12, 15), elem='柴油', amt=15000),
    dict(month=D(2025, 12, 15), elem='易损件', amt=28000),
    dict(month=D(2025, 12, 15), elem='配件维修', amt=5000),
    dict(month=D(2026, 2, 1), elem='柴油', amt=9000),
    dict(month=D(2026, 3, 31), elem='易损件', amt=35000),
]
KC_BAD = [dict(month=D(2026, 1, 31), elem='人工', amt=1000, hint='人工、折旧不用登库存'),
          dict(month=D(2025, 12, 31), elem='柴油', amt=99999, hint='同一个月这一项上面已经登了')]

# ---- invoices: (cells A.., pick, hint)
BASIC = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额', '税额', '价税合计',
         '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
DETAIL = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '税收分类编码', '特定业务类型',
          '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票',
          '发票风险等级', '开票人', '备注']
ZP, PP = '数电发票（增值税专用发票）', '数电发票（普通发票）'


def b_row(n, no, sell, buy, date, amt, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, amt, tax, round(amt + tax, 2), '电子发票服务平台',
            kind, status, '是' if amt >= 0 else '否', '正常', '张会计', None]


def d_row(n, no, sell, buy, date, goods, amt, rate, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, '304', None, goods, None, '吨', 1, amt, amt, rate,
            tax, round(amt + tax, 2), '电子发票服务平台', kind, status, '是', '正常', '张会计', None]


def inv(cells, pick=None, hint=None):
    return dict(cells=cells, pick=pick, hint=hint)


JIA, YI = '甲砂石贸易有限公司', '乙建材有限公司'
XX_ROWS = [
    inv(['全量发票查询（开具发票）导出']),
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '25310000000000000001', FULL, JIA, '2025-10-31 10:12:00', 159292.04, 20707.96)),
    inv(b_row(2, '25310000000000000002', FULL, JIA, '2025-11-30 09:00:00', 176991.15, 23008.85)),
    inv(b_row(3, '25310000000000000003', FULL, YI, '2025-11-30 15:30:00', 53097.35, 6902.65)),
    inv(b_row(4, '25310000000000000001', FULL, JIA, '2025-10-31 10:12:00', 159292.04, 20707.96), hint='（重复贴的'),
    inv(b_row(5, '25310000000000000005', FULL, JIA, '2025-12-15 11:00:00', 1000, 130, PP, '已作废'), hint='（作废的票'),
    inv(b_row(6, '26310000000000000006', FULL, JIA, '2026-01-10 08:30:00', -1769.91, -230.09)),
    inv(b_row(7, '26310000000000000007', FULL, JIA, '2026-01-31 08:30:00', 212389.38, 27610.62)),
    inv(b_row(8, '25310000000000000008', FULL, JIA, '2025-09-30 08:30:00', 88495.58, 11504.42), hint='（开账以前开的票'),
    inv(b_row(9, '26310000000000000009', FULL, '某工地项目部', '2026-02-10 14:00:00', 26548.67, 3451.33), pick='乙建材'),
    inv(b_row(10, '26310000000000000010', FULL, '丙搅拌站', '2026-02-12 10:00:00', 4424.78, 575.22, PP),
        hint='注意：这家在【客户】表设的是不要发票'),
    inv(b_row(11, '26310000000000000011', FULL, JIA, '2026-02-20 10:00:00', 990.10, 9.90, PP),
        hint='注意：税率跟【基础资料】的加工费税率不一样'),
    inv(b_row(12, '26310000000000000012', FULL, '甲公司（分公司）', '2026-02-27 10:00:00', 1769.91, 230.09)),
]
XX_DETAIL = [
    inv([None]),
    inv(['发票明细导出']),
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '25310000000000000001', FULL, JIA, '2025-10-31 10:12:00', '*加工劳务*砂石加工', 159292.04, '13%', 20707.96),
        hint='（这张票的基础信息已经贴了'),
    inv(d_row(2, '26310000000000000020', FULL, YI, '2026-03-31 09:00:00', '*加工劳务*加工费', 70796.46, '13%', 9203.54)),
    inv(d_row(3, '26310000000000000021', FULL, JIA, '2026-03-31 09:00:00', '*加工劳务*机制砂加工', 88495.58, '13%', 11504.42)),
    inv(d_row(4, '26310000000000000021', FULL, JIA, '2026-03-31 09:00:00', '*加工劳务*碎石加工', 44247.79, '13%', 5752.21)),
    inv(d_row(5, '26310000000000000020', FULL, YI, '2026-03-31 09:00:00', '*加工劳务*加工费', 70796.46, '13%', 9203.54), hint='（重复贴的'),
]
XX_BAD = [
    inv(b_row(13, '26310000000000000013', JIA, YI, '2026-03-05 10:00:00', 8849.56, 1150.44),
        hint='销方名称不是【基础资料】的公司全称'),
    inv(b_row(14, '26310000000000000014', FULL, '某个不认识的单位', '2026-03-06 10:00:00', 943.40, 56.60, PP), hint='购方名称对不上客户'),
]
ELEC, OILCO, PARTS, MACH = '国网某某供电公司', '某某石油销售有限公司', '某某矿山机械配件有限公司', '某某重工机械有限公司'
JX_ROWS = [inv(BASIC, hint='（表头）')]
for _n, (_d, _amt) in enumerate(((D(2025, 10, 31), 40800), (D(2025, 11, 30), 44880), (D(2025, 12, 31), 43520), (D(2026, 1, 31), 42160),
                                 (D(2026, 2, 28), 27200), (D(2026, 3, 31), 47600)), 1):
    _a = xr(_amt / 1.13)
    JX_ROWS.append(inv(b_row(_n, f'2644000000000000010{_n}', ELEC, FULL, f'{_d.isoformat()} 10:00:00', _a, xr(_amt - _a))))
JX_ROWS += [
    inv(b_row(7, '25440000000000000201', OILCO, FULL, '2025-10-09 10:00:00', 20176.99, 2623.01)),
    inv(b_row(8, '25440000000000000202', OILCO, FULL, '2025-11-11 10:00:00', 23384.96, 3040.04)),
    inv(b_row(9, '25440000000000000203', PARTS, FULL, '2025-10-20 10:00:00', 15044.25, 1955.75)),
    inv(b_row(10, '25440000000000000204', MACH, FULL, '2025-10-25 10:00:00', 141592.92, 18407.08)),
    inv(b_row(11, '25440000000000000205', '修理厂', FULL, '2025-11-19 10:00:00', 6500, 0, PP), hint='注意：这家在【供应商】表设的是不要发票'),
    inv(b_row(12, '26440000000000000206', PARTS, FULL, '2026-02-27 10:00:00', -2654.87, -345.13)),
]
JX_DETAIL = [
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26440000000000000207', PARTS, FULL, '2026-01-23 10:00:00', '*金属制品*衬板', 23008.85, '13%', 2991.15)),
]
JX_BAD = [
    inv(b_row(13, '26440000000000000208', '不认识的公司', FULL, '2026-02-01 10:00:00', 100, 13), hint='销方名称对不上供应商'),
    inv(b_row(14, '26440000000000000209', OILCO, JIA, '2026-02-02 10:00:00', 1000, 130), hint='购方名称不是【基础资料】的公司全称'),
]


def data():
    bad = lambda lst: [] if CLEAN else lst
    return dict(cats=PRE_CATS + bad(BAD_CATS), dj=PRICES + bad(PRICES_BAD), sc=production() + bad(PROD_BAD), tz=ADJ + bad(ADJ_BAD),
                zj=ZJ_ROWS + bad(ZJ_BAD), cg=CG_ROWS + bad(CG_BAD), gz=payroll() + bad(GZ_BAD), zc=FA_ROWS + bad(FA_BAD),
                fh=FH_ROWS + bad(FH_BAD), kc=KC_ROWS + bad(KC_BAD), xx=XX_ROWS + bad(XX_BAD) + XX_DETAIL, jx=JX_ROWS + bad(JX_BAD) + JX_DETAIL)


# ============================================================================= write them into the entry book
def fill(wb):
    d = data()
    jc = wb[JC]
    for k, v in (('name', TITLE), ('full', FULL), ('open', OPEN), ('asof', ASOF), ('wage0', WAGE0), ('wh0', WH0), ('contact', '王会计'),
                 ('phone', '138 0000 0000'), ('bank', '示范砂石加工有限公司 某某银行 6222 0000 1111')):
        jc[f'B{SET[k]}'] = v
    for i, a in enumerate(PRE_ACC):
        jc[f'{ACCc["open"]}{ACC0 + i}'] = ACC_OPEN.get(a[0])
        jc[f'{ACCc["no"]}{ACC0 + i}'] = ACC_NO.get(a[0])
    for i, c in enumerate(d['cats']):
        for k, v in zip(['name', 'type', 'pl', 'note'], c):
            jc[f'{CATc[k]}{CAT0 + i}'] = v
        jc[f'{CATc["open"]}{CAT0 + i}'] = CAT_OPEN.get(c[0])
    for sh, C, lst, keys in ((KH, KHc, CUS, ['name', 'inv_name', 'need', 'term', 'open', 'inv0', 'stone0', 'contact']),
                             (GY, GYc, SUP, ['name', 'inv_name', 'need', 'term', 'cat', 'open', 'inv0', 'contact']),
                             (GD, GDc, PTN, ['name', 'pct', 'sub', 'paid0', 'cur0', 'div0']),
                             (YG, YGc, EMP, ['name', 'post', 'line', 'state', 'start', 'end', 'base', 'allow', 'soc_p', 'soc_c'])):
        ws = wb[sh]
        for i, p in enumerate(lst):
            for k, v in zip(keys, p):
                ws[f'{C[k]}{R0 + i}'] = v
    ws = wb[DJ]
    for i, (dd, cus, obj, price, _) in enumerate(d['dj']):
        x = R0 + i
        ws[f'{DJc["date"]}{x}'], ws[f'{DJc["cus"]}{x}'], ws[f'{DJc["obj"]}{x}'], ws[f'{DJc["price"]}{x}'] = dd, cus, obj, price

    def put(sh, C, rows, keys):
        ws = wb[sh]
        for i, r in enumerate(rows):
            for k in keys:
                if k in r:
                    ws[f'{C[k]}{R0 + i}'] = r[k]
    ws = wb[SC]
    for i, r in enumerate(d['sc']):
        x = R0 + i
        for k in ('date', 'cus', 'recv', 'feed', 'hours', 'down', 'reason', 'kwh', 'oil', 'fee', 'note'):
            if k in r:
                ws[f'{SCc[k]}{x}'] = r[k]
        for k, v in r.get('q', {}).items():
            ws[f'{SCc[QK[k - 1]]}{x}'] = v
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ['cat'])
    put(CG, CGc, d['cg'], CG_INPUT + ['cat', 'amt'])
    put(TZ, TZc, d['tz'], TZ_INPUT)
    put(GZ, GZc, d['gz'], GZ_INPUT + ['base'])
    put(ZC, ZCc, d['zc'], ZC_INPUT + ['salv', 'years'])
    ws = wb[FH]
    for i, r in enumerate(d['fh']):
        x = R0 + i
        for k in ('date', 'memo', 'total'):
            if k in r:
                ws[f'{FHc[k]}{x}'] = r[k]
        for j, v in r.get('s', {}).items():
            ws[f'{FHc[SK[j - 1]]}{x}'] = v
    put(KC, KCc, d['kc'], KC_INPUT)
    for sh, rows in ((XX, d['xx']), (JX, d['jx'])):
        ws = wb[sh]
        for i, r in enumerate(rows):
            x = R0 + i
            for j, v in enumerate(r['cells']):
                ws.cell(x, 1 + j, v)
            if r['pick']:
                ws[f'{FPc["pick"]}{x}'] = r['pick']


VIEWS = [('首页空着', None, None, {}), ('2025年12月', 2025, 12, dict(cus='乙建材', d0=D(2026, 2, 1), d1=D(2026, 3, 31))),
         ('2026年2月', 2026, 2, dict(cus='丙搅拌站', d0=D(2026, 1, 15), d1=D(2026, 3, 10)))]


def fill_report_for(view):
    def f(wb):
        ws = wb[HOME]
        ws['B4'], ws['D4'] = view[1], view[2]
        js = wb[JS]
        js['B3'], js['E3'], js['G3'] = view[3].get('cus'), view[3].get('d0'), view[3].get('d1')
    return f


# ============================================================================= the model of the entry book
OBJ = OBJ_FIXED + [p or '' for p in PRODS]


class Model:
    def __init__(self):
        self.d = data()
        cats = list(self.d['cats']) + [(None,) * 4] * (N_CAT - len(self.d['cats']))
        self.cat = []
        for c in cats:
            name, typ, pl_, _ = c
            ct = CT.get(tx(typ), 0) if tx(name) else 0
            plt = tx(pl_)
            if ct == CT['成本']:
                e = ELEM.index(plt) + 1 if plt in ELEM else 9
                pl = 9 if e == 8 else e
            elif ct == CT['费用']:
                pl = 10 + (EXPS.index(plt) + 1 if plt in EXPS else 1)
            elif ct == CT['其他收入']:
                pl = 20 + (INCS.index(plt) + 1 if plt in INCS else 1)
            else:
                pl = 0
            self.cat.append(dict(name=tx(name), type=tx(typ), plt=plt, ct=ct, pl=pl, open=N(CAT_OPEN.get(name))))
        self.cat_names = [c['name'] for c in self.cat]
        self.dflt = {t: next((c['name'] for c in self.cat if c['ct'] == t), '') for t in range(1, len(CAT_TYPES) + 1)}
        self.acc = [dict(name=a[0], type=a[1], open=N(ACC_OPEN.get(a[0])), no=ACC_NO.get(a[0]) or '') for a in PRE_ACC]
        self.acc += [dict(name='', type='', open=0, no='')] * (N_ACC - len(self.acc))
        self.acc_names = [a['name'] for a in self.acc]
        self.kh = []
        for i in range(N_KH):
            p = CUS[i] if i < len(CUS) else (None,) * 8
            name, inv_name, need, term, open_, inv0, stone0, contact = p
            self.kh.append(dict(i=i + 1, name=tx(name), nm_u=tx(inv_name) or tx(name), need_u=0 if tx(need) == '否' else 1,
                                term_u=max(0, int(term)) if isnum(term) else TERM0, open=N(open_), inv0=N(inv0), stone0=N(stone0),
                                contact=tx(contact)))
        self.gy = []
        for i in range(N_GY):
            p = SUP[i] if i < len(SUP) else (None,) * 8
            name, inv_name, need, term, cat, open_, inv0, contact = p
            self.gy.append(dict(i=i + 1, name=tx(name), nm_u=tx(inv_name) or tx(name), need_u=0 if tx(need) == '否' else 1,
                                term_u=max(0, int(term)) if isnum(term) else TERM0, cat=tx(cat), open=N(open_), inv0=N(inv0),
                                contact=tx(contact)))
        self.kh_names = [p['name'] for p in self.kh]
        self.gy_names = [p['name'] for p in self.gy]
        self.gd = []
        for j in range(NG):
            p = PTN[j] if j < len(PTN) else (None,) * 6
            name, pc, sub, paid0, cur0, div0 = p
            self.gd.append(dict(j=j + 1, name=tx(name), pct=pct(pc) if tx(name) else 0, sub=sub, paid0=N(paid0), cur0=N(cur0), div0=N(div0)))
        lastp = max([g['j'] for g in self.gd if g['pct'] > 0] or [0])
        for g in self.gd:
            g['last'] = 1 if g['j'] == lastp else 0
        self.gd_names = [g['name'] for g in self.gd]
        self.yg = []
        for i in range(N_YG):
            p = EMP[i] if i < len(EMP) else (None,) * 10
            name, post, line, state, start, end, base, allow, soc_p, soc_c = p
            self.yg.append(dict(i=i + 1, name=tx(name), post=tx(post), line_i=2 if tx(line) == '管理' else 1, base=base, allow=allow,
                                soc_p=soc_p, soc_c=soc_c, end=end))
        self.yg_names = [e['name'] for e in self.yg]
        self.prices()
        self.prod()
        self.cash()
        self.buys()
        self.adjusts()
        self.wages()
        self.assets()
        self.divs()
        self.stocks()
        self.xx = self.inv_rows(self.d['xx'], 1)
        self.jx = self.inv_rows(self.d['jx'], 2)

    def pidx(self, side, v):
        lst = {1: self.kh_names, 2: self.gy_names}[side]
        return first_pos(lst, tx(v)) if tx(v) else 0

    # ---------------------------------------------------------------- 加工单价
    def prices(self):
        self.dj = []
        for i, (dd, cus, obj, price, hint) in enumerate(self.d['dj'], 1):
            r = dict(i=i, date_u=dd if isdate(dd) else 0, hint=hint)
            r['cus_i'] = 0 if tx(cus) == '' else (first_pos(self.kh_names, tx(cus)) or -1)
            r['obj_i'] = first_pos(OBJ, tx(obj)) if tx(obj) else 0
            r['price'] = price
            r['ok'] = 1 if (r['date_u'] and r['cus_i'] >= 0 and r['obj_i'] > 0 and isnum(price) and price >= 0) else 0
            r['key'] = (r['cus_i'], r['obj_i'], r['date_u']) if r['ok'] else None
            self.dj.append(r)
        keys = [r['key'] for r in self.dj]
        for r in self.dj:
            r['first'] = 1 if r['key'] and keys.index(r['key']) == r['i'] - 1 else 0

    def price(self, ci, s, d, own):
        cc = ci if own else 0
        cand = [r for r in self.dj if r['ok'] and r['cus_i'] == cc and r['obj_i'] == s and r['date_u'] <= d]
        if not cand:
            return ''
        best = max(r['date_u'] for r in cand)
        return next(r for r in cand if r['date_u'] == best)['price']

    # ---------------------------------------------------------------- 生产日报
    def prod(self):
        self.sc = []
        for i, r0 in enumerate(self.d['sc']):
            r = dict(r0)
            r['row'] = R0 + i
            r['date_u'] = r['date'] if isdate(r.get('date')) else 0
            if tx(r.get('cus')) == '':
                r['cus_i'] = 1 if self.kh_names[0] else 0
            else:
                r['cus_i'] = first_pos(self.kh_names, tx(r['cus']))
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['cus_i'] > 0) else 0
            q = r.get('q', {})
            nums = [v for v in q.values() if isnum(v)]
            r['qsum'] = sum(nums) if nums else ''
            r['qv'] = {k: q.get(k) for k in range(1, NP + 1)}
            r['own'] = 1 if (r['ok'] and any(p['ok'] and p['cus_i'] == r['cus_i'] and p['date_u'] <= r['date_u'] for p in self.dj)) else 0
            qty = {1: r.get('feed'), 2: r['qsum']}
            for k in range(1, NP + 1):
                qty[k + 2] = r['qv'][k]
            r['qty'] = qty
            p = {}
            for s in range(1, SLOTS + 1):
                v = -1 if (not r['ok'] or N(qty[s]) == 0) else self.price(r['cus_i'], s, r['date_u'], r['own'])
                p[s] = -1 if v == '' else v
            r['p'] = p
            r['fee_c'] = sum(N(qty[s]) * max(0, p[s]) for s in range(1, SLOTS + 1)) if r['ok'] else 0
            tons = N(r.get('feed')) != 0 or N(r['qsum']) != 0
            r['fee_v'] = r['fee'] if 'fee' in r0 else (r['fee_c'] if tons else '')
            r['fee_u'] = (r['fee_v'] if isnum(r['fee_v']) else 0) if r['ok'] else 0
            r['diff'] = r['fee_u'] - r['fee_c'] if r['ok'] else 0
            anyp = sum(1 for s in range(1, SLOTS + 1) if p[s] >= 0)
            if not r['ok']:
                r['np'] = 0
            elif anyp == 0 and (N(r.get('feed')) + N(r['qsum'])) != 0:
                r['np'] = 1
            elif p[1] >= 0 or p[2] >= 0:
                r['np'] = 0
            else:
                r['np'] = sum(1 for k in range(1, NP + 1) if N(r['qv'][k]) != 0 and p[k + 2] < 0)
            r['yld'] = (r['qsum'] / r['feed']) if (N(r.get('feed')) > 0 and N(r['qsum']) > 0) else ''
            cus = self.kh[r['cus_i'] - 1] if r['cus_i'] else None
            r['due'] = eom(r['date_u'], cus['term_u']) if r['ok'] else 0
            r['need_u'] = cus['need_u'] if cus else 0
            self.sc.append(r)

    # ---------------------------------------------------------------- 资金台帐
    def cash(self):
        self.zj = []
        run = {}
        for i, r0 in enumerate(self.d['zj']):
            r = dict(r0)
            r['row'] = R0 + i
            r['date_u'] = r['date'] if isdate(r.get('date')) else 0
            r['acct_i'] = (1 if self.acc_names[0] else 0) if not tx(r.get('acct')) else first_pos(self.acc_names, tx(r['acct']))
            r['cus_i'] = self.pidx(1, r.get('cus'))
            r['sup_i'] = self.pidx(2, r.get('sup'))
            r['ptn_i'] = first_pos(self.gd_names, tx(r.get('ptn'))) if tx(r.get('ptn')) else 0
            if 'cat' in r0:
                cat = r0['cat']
            elif tx(r.get('peer')):
                cat = self.dflt[CT['内部转账']]
            elif tx(r.get('cus')):
                cat = self.dflt[CT['收客户款']]
            elif tx(r.get('sup')):
                cat = self.dflt[CT['付供应商款']]
            elif tx(r.get('ptn')) and N(r.get('inc')) > 0:
                cat = self.dflt[CT['股东投入']]
            else:
                cat = ''
            r['cat_v'] = cat
            r['cat_i'] = first_pos(self.cat_names, tx(cat)) if tx(cat) else 0
            ct = self.cat[r['cat_i'] - 1]['ct'] if r['cat_i'] else 0
            r['ct'] = ct
            r['pl'] = self.cat[r['cat_i'] - 1]['pl'] if r['cat_i'] else 0
            pm = first_pos(self.acc_names, tx(r.get('peer'))) if tx(r.get('peer')) else 0
            r['pm'] = pm
            r['peer_i'] = pm if (ct == CT['内部转账'] and pm > 0 and pm != r['acct_i']) else 0
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['acct_i'] and (N(r.get('inc')) != 0 or N(r.get('out')) != 0)) else 0
            r['net'] = N(r.get('inc')) - N(r.get('out')) if r['ok'] else 0
            r['recv'] = r['net'] if (ct == CT['收客户款'] and r['cus_i']) else 0
            r['paid'] = -r['net'] if (ct == CT['付供应商款'] and r['sup_i']) else 0
            bad = (ct == 0 or (ct == CT['收客户款'] and not r['cus_i']) or (ct == CT['付供应商款'] and not r['sup_i'])
                   or (ct in PTN_TYPES and not r['ptn_i']) or (ct == CT['内部转账'] and not r['peer_i']))
            r['tbd'] = r['net'] if bad else 0
            if r['ok']:
                a = r['acct_i']
                run[a] = run.get(a, 0) + r['net']
                if r['peer_i']:
                    run[r['peer_i']] = run.get(r['peer_i'], 0) - r['net']
                r['bal'] = xr(self.acc[a - 1]['open'] + run[a])
            else:
                r['bal'] = ''
            self.zj.append(r)

    # ---------------------------------------------------------------- 采购费用登记
    def buys(self):
        self.cg = []
        for i, r0 in enumerate(self.d['cg']):
            r = dict(r0)
            r['row'] = R0 + i
            r['date_u'] = r['date'] if isdate(r.get('date')) else 0
            r['sup_i'] = self.pidx(2, r.get('sup'))
            if 'cat' in r0:
                cat = r0['cat']
            else:
                cat = self.gy[r['sup_i'] - 1]['cat'] if r['sup_i'] else ''
            r['cat_v'] = cat
            r['cat_i'] = first_pos(self.cat_names, tx(cat)) if tx(cat) else 0
            r['ct'] = self.cat[r['cat_i'] - 1]['ct'] if r['cat_i'] else 0
            r['pl'] = self.cat[r['cat_i'] - 1]['pl'] if r['ct'] in (CT['成本'], CT['费用']) else 0
            if 'amt' in r0:
                amt = r0['amt']
            else:
                amt = xr(r['qty'] * r['price']) if (isnum(r.get('qty')) and isnum(r.get('price'))) else ''
            r['amt_v'] = amt
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['sup_i'] and isnum(amt)) else 0
            r['amt_u'] = amt if r['ok'] else 0
            r['tbd'] = amt if (r['ok'] and r['pl'] == 0) else 0
            sup = self.gy[r['sup_i'] - 1] if r['sup_i'] else None
            nd = tx(r.get('need'))
            r['need_u'] = 0 if not sup else (0 if nd == '否' else 1 if nd == '是' else sup['need_u'])
            r['due'] = eom(r['date_u'], sup['term_u']) if r['ok'] else 0
            self.cg.append(r)

    # ---------------------------------------------------------------- 收入调整
    def adjusts(self):
        self.tz = []
        for i, r0 in enumerate(self.d['tz']):
            r = dict(r0)
            r['row'] = R0 + i
            r['date_u'] = r['date'] if isdate(r.get('date')) else 0
            r['cus_i'] = self.pidx(1, r.get('cus'))
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['cus_i'] and isnum(r.get('amt'))) else 0
            r['amt_u'] = r['amt'] if r['ok'] else 0
            r['bad'] = 1 if tx(r.get('kind')) == '坏账核销' else 0
            cus = self.kh[r['cus_i'] - 1] if r['cus_i'] else None
            r['due'] = eom(r['date_u'], cus['term_u']) if r['ok'] else 0
            self.tz.append(r)

    # ---------------------------------------------------------------- 工资表
    def wages(self):
        self.gz = []
        seen = set()
        for i, r0 in enumerate(self.d['gz']):
            r = dict(r0)
            r['row'] = R0 + i
            r['mu'] = eom(r['month']) if isdate(r.get('month')) else 0
            r['emp_i'] = first_pos(self.yg_names, tx(r.get('emp'))) if tx(r.get('emp')) else 0
            e = self.yg[r['emp_i'] - 1] if r['emp_i'] else None
            dflt = lambda k: ('' if not e or N(e[k]) == 0 else e[k])
            r['line_v'] = ('' if not e else ('管理' if e['line_i'] == 2 else '生产'))
            for k in ('base', 'allow', 'soc_p', 'soc_c'):
                r[k + '_v'] = r0[k] if k in r0 else dflt(k)
            if e:
                r['gross'] = xr(N(r['base_v']) + N(r.get('ot')) + N(r['allow_v']) - N(r.get('ded')))
                r['net'] = xr(r['gross'] - N(r['soc_p_v']) - N(r.get('tax')))
            else:
                r['gross'] = r['net'] = ''
            r['line_i'] = 2 if r['line_v'] == '管理' else 1
            key = (r['emp_i'], r['mu'])
            above = key not in seen
            seen.add(key)
            r['ok'] = 1 if (r['mu'] and r['mu'] >= OPEN and r['emp_i'] and above) else 0
            r['cost'] = xr(N(r['gross']) + N(r['soc_c_v'])) if r['ok'] else 0
            r['wh'] = xr(r['cost'] - N(r['net'])) if r['ok'] else 0
            self.gz.append(r)

    # ---------------------------------------------------------------- 固定资产
    def assets(self):
        self.zc = []
        o = mi(OPEN)
        for i, r0 in enumerate(self.d['zc']):
            r = dict(r0)
            r['row'] = R0 + i
            named = tx(r.get('name')) != ''
            r['salv_v'] = r0['salv'] if 'salv' in r0 else (SALV0 if named else '')
            r['years_v'] = r0['years'] if 'years' in r0 else (LIFE0 if named else '')
            bd = r.get('bdate') if isdate(r.get('bdate')) else None
            dd = r.get('ddate') if isdate(r.get('ddate')) else None
            r['b'] = mi(bd) if bd else 0
            r['dd'] = dd or 0
            cost = r.get('cost')
            ok = (named and r['b'] > 0 and isnum(cost) and cost > 0 and isnum(r['years_v']) and r['years_v'] > 0
                  and (not dd or dd >= OPEN) and (not dd or dd >= bd))
            r['ok'] = 1 if ok else 0
            r['capv'] = max(0, cost - xr(cost * pct(r['salv_v']))) if ok else 0
            r['md'] = xr(r['capv'] / (r['years_v'] * 12)) if ok else ''
            if not ok or bd >= OPEN:
                r['pre_u'] = 0
            elif isnum(r.get('pre')):
                r['pre_u'] = min(r['capv'], r['pre'])
            else:
                r['pre_u'] = min(r['capv'], N(r['md']) * max(0, o - (r['b'] + 1)))
            r['rem'] = max(0, r['capv'] - r['pre_u']) if ok else 0
            r['f'] = max(r['b'] + 1, o) if ok else 0
            r['nm'] = (max(0, math.ceil(round(r['rem'] / r['md'], 6))) if (ok and N(r['md']) > 0) else 0)
            r['E'] = min(r['f'] + r['nm'] - 1, mi(dd) if dd else FAR) if ok else 0
            r['sup_i'] = self.pidx(2, r.get('sup'))
            r['line_i'] = 2 if tx(r.get('line')) == '管理' else 1
            after = ok and bd >= OPEN
            r['ap_u'] = cost if (after and r['sup_i']) else 0
            r['eq_u'] = cost if (after and not r['sup_i']) else 0
            r['dp_u'] = N(r.get('dprice')) if (ok and dd) else 0
            r['dg'] = xr(N(r.get('dprice')) - (cost - r['pre_u'] - self.acc_after(r, mi(dd)))) if (ok and dd) else 0
            r['due'] = eom(bd, self.gy[r['sup_i'] - 1]['term_u']) if r['ap_u'] else 0
            r['cost_u'] = cost if ok else 0
            r['bd'] = bd
            self.zc.append(r)

    @staticmethod
    def acc_after(r, t):
        if not r['ok'] or r['nm'] == 0:
            return 0
        cnt = max(0, min(t, r['E']) - r['f'] + 1)
        return r['rem'] if cnt >= r['nm'] else r['md'] * cnt

    # ---------------------------------------------------------------- 利润分配
    def divs(self):
        self.fh = []
        for i, r0 in enumerate(self.d['fh']):
            r = dict(r0)
            r['row'] = R0 + i
            r['date_u'] = r['date'] if isdate(r.get('date')) else 0
            typed = r.get('s', {})
            s = {}
            for j in range(1, NG + 1):
                if j in typed:
                    s[j] = typed[j]
                    continue
                g = self.gd[j - 1]
                if not isnum(r.get('total')) or g['pct'] == 0:
                    s[j] = ''
                elif g['last']:
                    s[j] = xr(r['total'] - sum(N(s[i_]) for i_ in range(1, j)))
                else:
                    s[j] = xr(r['total'] * g['pct'])
            r['sv'] = s
            nums = [v for v in s.values() if isnum(v)]
            r['ssum'] = xr(sum(nums)) if nums else ''
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and N(r['ssum']) != 0) else 0
            r['amt_u'] = sum(nums) if r['ok'] else 0
            self.fh.append(r)

    # ---------------------------------------------------------------- 月末库存
    def stocks(self):
        self.kc = []
        for i, r0 in enumerate(self.d['kc']):
            r = dict(r0)
            r['mu'] = eom(r['month']) if isdate(r.get('month')) else 0
            r['elem_i'] = ELEM.index(tx(r.get('elem'))) + 1 if tx(r.get('elem')) in ELEM else 0
            r['ok'] = 1 if (r['mu'] and r['elem_i'] not in (0, 1, 8) and isnum(r.get('amt'))) else 0
            self.kc.append(r)
        keys = [(r['elem_i'], r['mu']) if r['ok'] else None for r in self.kc]
        for i, r in enumerate(self.kc):
            r['first'] = 1 if r['ok'] and keys.index(keys[i]) == i else 0

    def stock(self, k, d):
        cand = [r for r in self.kc if r['ok'] and r['elem_i'] == k and r['mu'] <= d]
        if not cand:
            return 0
        best = max(r['mu'] for r in cand)
        return next(r for r in cand if r['mu'] == best)['amt']

    # ---------------------------------------------------------------- 发票
    def inv_rows(self, rows, side):
        out = []
        pos = dict(FP_DEFAULT)
        seen_dkey = []
        names = self.kh_names if side == 1 else self.gy_names
        plist = self.kh if side == 1 else self.gy
        for i, r0 in enumerate(rows):
            r = dict(r0)
            cells = (list(r['cells']) + [None] * 27)[:27]
            vals = [tx(c) if not isnum(c) else c for c in cells]
            r['is_hdr'] = 1 if ('开票日期' in vals and ('金额' in vals or '价税合计' in vals)) else 0
            if r['is_hdr']:
                for k, lst in FP_NAMES.items():
                    pos[k] = 0
                    for nm_ in lst:
                        if nm_ in vals:
                            pos[k] = vals.index(nm_) + 1
                            break
            v = lambda k: cells[pos[k] - 1] if pos[k] else None
            hdr = r['is_hdr']
            raw = '' if hdr else (tx(v('no')) if tx(v('no')) else tx(tx(v('code')) + tx(v('no2'))))
            r['no'] = '#' + raw if raw else ''                 # the workbook keeps "#" in front (Excel / WPS COUNTIF on 20 digits)
            r['other'] = '' if hdr else tx(v('sell' if side == 2 else 'buy'))
            r['ours'] = '' if hdr else tx(v('buy' if side == 2 else 'sell'))
            r['status'] = '' if hdr else tx(v('status'))
            r['goods'] = '' if hdr else tx(v('goods'))
            r['rtxt'] = '' if hdr else tx(v('rate'))
            r['fmt'] = '明细' if pos['goods'] else '基础'
            r['data'] = 1 if (not hdr and r['no'] and (numv(v('amt')) != 0 or numv(v('tax')) != 0 or numv(v('total')) != 0)) else 0
            if r['data']:
                r['amt'] = numv(v('amt'))
                r['tax'] = numv(v('tax'))
                r['date_u'] = datev(v('date'))
                r['total'] = numv(v('total')) if pos['total'] else r['amt'] + r['tax']
                r['dkey'] = f"{r['no']}|{r['goods']}|{xr(r['amt']):.2f}|{xr(r['tax']):.2f}"
            else:
                r['amt'] = r['tax'] = r['total'] = r['date_u'] = r['dkey'] = ''
            r['dup'] = 1 if (r['dkey'] and r['dkey'] in seen_dkey) else 0
            seen_dkey.append(r['dkey'])
            r['void'] = 1 if '作废' in r['status'] else 0
            r['mine'] = 1 if (r['data'] and r['ours'] in ('', FULL, TITLE)) else 0
            out.append(r)
        for r in out:
            r['basic'] = 1 if (r['fmt'] == '明细' and any(o['no'] == r['no'] and o['fmt'] == '基础' and o['data'] for o in out)) else 0
            r['use'] = 1 if (r['data'] and isdate(r['date_u']) and r['date_u'] >= OPEN and r['mine'] and not r['void'] and not r['dup']
                             and not r['basic']) else 0
            pick = tx(r['pick'])
            if not r['data']:
                r['party_i'] = 0
            elif pick:
                r['party_i'] = first_pos(names, pick)
            elif r['other'] == '':
                r['party_i'] = 0
            else:
                r['party_i'] = first_pos([p['nm_u'] for p in plist], r['other']) or first_pos(names, r['other'])
                if not r['party_i']:
                    hit = [i for i, nme in enumerate(names, 1) if len(nme) >= 2 and nme.lower() in r['other'].lower()]
                    r['party_i'] = hit[-1] if hit else 0
            if not r['data']:
                r['rate_u'] = ''
            else:
                rv = rate_of(r['rtxt'])
                r['rate_u'] = rv if rv != '' else ('' if N(r['amt']) == 0 else xr(N(r['tax']) / N(r['amt']), 3))
            ru = r['rate_u']
            r['rb'] = 7 if ru == '' else next((j for j, rv in enumerate(RATES, 1) if xr(ru, 2) == rv), 7)
        for j, r in enumerate(out):
            r['first'] = 1 if (r['use'] and not any(o['no'] == r['no'] and o['use'] for o in out[:j])) else 0
        return out


def ntext(x):
    """number → text the way Excel writes it with &"" (up to 15 significant digits)"""
    s = '%.15g' % x
    return s


class Model2(Model):
    # ---------------------------------------------------------------- the entry book's own columns (as of 截止日期)
    def acc_bal(self, j, d):
        a = self.acc[j - 1]
        return xr(a['open'] + sum(z_['net'] for z_ in self.zj if z_['acct_i'] == j and z_['date_u'] and z_['date_u'] <= d)
                  - sum(z_['net'] for z_ in self.zj if z_['peer_i'] == j and z_['date_u'] and z_['date_u'] <= d))

    def cus_parts(self, i, d, strict=False):
        le = (lambda x: bool(x) and x < d) if strict else (lambda x: bool(x) and x <= d)
        fee = sum(r['fee_u'] for r in self.sc if r['cus_i'] == i and le(r['date_u']))
        adj = sum(r['amt_u'] for r in self.tz if r['cus_i'] == i and le(r['date_u']))
        adjn = sum(r['amt_u'] for r in self.tz if r['cus_i'] == i and r['bad'] == 0 and le(r['date_u']))
        got = sum(r['recv'] for r in self.zj if r['cus_i'] == i and le(r['date_u']))
        inv = sum(v['total'] for v in self.xx if v['party_i'] == i and v['use'] and le(v['date_u']))
        return fee, adj, adjn, got, inv

    def cus_due(self, i, x):
        p = self.kh[i - 1]
        return ((p['open'] if eom(OPEN - DAY, p['term_u']) <= x else 0)
                + sum(r['fee_u'] for r in self.sc if r['cus_i'] == i and r['due'] and r['due'] <= x)
                + sum(r['amt_u'] for r in self.tz if r['cus_i'] == i and r['due'] and r['due'] <= x))

    def stone(self, i, d, lo=None):
        rows = [r for r in self.sc if r['ok'] and r['cus_i'] == i and r['date_u'] <= d and (lo is None or r['date_u'] >= lo)]
        return sum(N(r.get('recv')) for r in rows), sum(N(r.get('feed')) for r in rows), sum(N(r['qsum']) for r in rows)

    def sup_parts(self, i, d):
        buy = (sum(r['amt_u'] for r in self.cg if r['sup_i'] == i and r['date_u'] and r['date_u'] <= d)
               + sum(a['ap_u'] for a in self.zc if a['sup_i'] == i and a['bd'] and a['bd'] <= d))
        pay = sum(r['paid'] for r in self.zj if r['sup_i'] == i and r['date_u'] and r['date_u'] <= d)
        p = self.gy[i - 1]
        need = (sum(r['amt_u'] for r in self.cg if r['sup_i'] == i and r['need_u'] == 1 and r['date_u'] and r['date_u'] <= d)
                + (sum(a['ap_u'] for a in self.zc if a['sup_i'] == i and a['bd'] and a['bd'] <= d) if p['need_u'] else 0))
        inv = sum(v['total'] for v in self.jx if v['party_i'] == i and v['use'] and v['date_u'] <= d)
        return buy, pay, need, inv

    def sup_due(self, i, x):
        p = self.gy[i - 1]
        return ((p['open'] if eom(OPEN - DAY, p['term_u']) <= x else 0)
                + sum(r['amt_u'] for r in self.cg if r['sup_i'] == i and r['due'] and r['due'] <= x)
                + sum(a['ap_u'] for a in self.zc if a['sup_i'] == i and a['due'] and a['due'] <= x))

    def ptn(self, j, d):
        g = self.gd[j - 1]
        zs = lambda ct_: sum(r['net'] for r in self.zj if r['ct'] == ct_ and r['ptn_i'] == j and r['date_u'] and r['date_u'] <= d)
        decl = sum(N(r['sv'][j]) for r in self.fh if r['ok'] and r['date_u'] <= d)
        return dict(paid=xr(g['paid0'] + zs(CT['股东投入'])), cur=xr(g['cur0'] - zs(CT['股东往来'])),
                    divp=xr(g['div0'] + decl + zs(CT['支付分红'])), decl=decl)

    # ---------------------------------------------------------------- one month (or the 年前 row) of the 利润表
    def pl(self, d0, d1, Y, n_, cut=None):
        inr = lambda d: bool(d) and d0 <= d <= d1
        zpl = lambda c: -sum(r['net'] for r in self.zj if r['pl'] == c and inr(r['date_u']))
        cpl = lambda c: sum(r['amt_u'] for r in self.cg if r['pl'] == c and inr(r['date_u']))
        o = {}
        o['rev'] = sum(r['fee_u'] for r in self.sc if inr(r['date_u']))
        o['adj'] = sum(r['amt_u'] for r in self.tz if r['bad'] == 0 and inr(r['date_u']))
        o['oi'] = sum(r['net'] for r in self.zj if r['pl'] == 21 and inr(r['date_u']))
        o['sales'] = o['rev'] + o['adj'] + o['oi']
        o['wage1'] = sum(r['cost'] for r in self.gz if r['line_i'] == 1 and inr(r['mu']))
        o['wage2'] = sum(r['cost'] for r in self.gz if r['line_i'] == 2 and inr(r['mu']))
        A = lambda line, t: sum(self.acc_after(a, t) for a in self.zc if a['ok'] and a['line_i'] == line)
        if n_ == 0:
            o['dep1'], o['dep2'] = A(1, Y * 12), A(2, Y * 12)
        elif cut and D(Y, n_, 1) > cut:
            o['dep1'] = o['dep2'] = 0
        else:
            o['dep1'] = A(1, Y * 12 + n_) - A(1, Y * 12 + n_ - 1)
            o['dep2'] = A(2, Y * 12 + n_) - A(2, Y * 12 + n_ - 1)
        for k in range(1, len(ELEM) + 1):
            e = zpl(k) + cpl(k)
            if k in KC_IDX and d1 >= d0:
                e -= self.stock(k, d1) - self.stock(k, d0 - DAY)
            if k == 1:
                e += o['wage1']
            if k == 8:
                e += o['dep1']
            o[f'e{k}'] = e
        o['cogs'] = sum(o[f'e{k}'] for k in range(1, len(ELEM) + 1))
        o['gross'] = o['sales'] - o['cogs']
        o['admin'] = zpl(11) + cpl(11) + o['wage2'] + o['dep2']
        o['sell'] = zpl(12) + cpl(12)
        o['fin'] = zpl(13) + cpl(13) - sum(r['net'] for r in self.zj if r['pl'] == 23 and inr(r['date_u']))
        o['taxs'] = zpl(14) + cpl(14)
        o['op'] = o['gross'] - o['admin'] - o['sell'] - o['fin'] - o['taxs']
        o['nin'] = sum(r['net'] for r in self.zj if r['pl'] == 22 and inr(r['date_u']))
        o['nout'] = zpl(15) + cpl(15) - sum(r['amt_u'] for r in self.tz if r['bad'] == 1 and inr(r['date_u']))
        o['disp'] = sum(a['dg'] for a in self.zc if inr(a['dd']))
        o['pbt'] = o['op'] + o['nin'] - o['nout'] + o['disp']
        o['it'] = zpl(16) + cpl(16)
        o['net'] = o['pbt'] - o['it']
        rows = [r for r in self.sc if r['ok'] and inr(r['date_u'])]
        for k in ('recv', 'feed', 'hours', 'down', 'kwh', 'oil'):
            o['stone' if k == 'recv' else k] = sum(N(r.get(k)) for r in rows)
        o['out'] = sum(N(r['qsum']) for r in rows)
        for k in range(1, NP + 1):
            o[f'o{k}'] = sum(N(r['qv'][k]) for r in rows)
        o['recv'] = sum(r['recv'] for r in self.zj if inr(r['date_u']))
        o['paid'] = sum(r['paid'] for r in self.zj if inr(r['date_u']))
        o['decl'] = sum(r['amt_u'] for r in self.fh if inr(r['date_u']))
        o['per'] = o['admin'] + o['sell'] + o['fin'] + o['taxs']
        return o

    # ---------------------------------------------------------------- the report book for one look of the 首页
    def view(self, Y, M, js):
        last = max([r['date_u'] or D(1900, 1, 1) for r in self.sc] + [r['date_u'] or D(1900, 1, 1) for r in self.zj]
                   + [r['date_u'] or D(1900, 1, 1) for r in self.cg] + [r['date_u'] or D(1900, 1, 1) for r in self.tz]
                   + [r['mu'] or D(1900, 1, 1) for r in self.gz] + [r['date_u'] or D(1900, 1, 1) for r in self.fh])
        L = max(last, OPEN)
        Y = Y or L.year
        M = M or (L.month if Y == L.year else 12)
        y0, m0 = D(Y, 1, 1), D(Y, M, 1)
        m1 = eom(m0)
        Y0 = max(y0 - DAY, OPEN - DAY)
        V = dict(Y=Y, M=M, y0=y0, m0=m0, m1=m1, Y0=Y0)
        cut = max(m1, eom(L))
        V['cut'] = cut
        rows = [self.pl(OPEN, y0 - DAY, Y, 0)]
        for m in range(1, 13):
            rows.append(self.pl(max(OPEN, D(Y, m, 1)), eom(D(Y, m, 1)), Y, m, cut))
        V['yd'] = rows
        ytd = lambda k: sum(rows[m][k] for m in range(1, M + 1))
        V['ytd'] = ytd
        # ---- customers
        kd = []
        for p in self.kh:
            i = p['i']
            q = dict(name=p['name'], contact=p['contact'])
            fy0, ay0, any0, ry0, vy0 = self.cus_parts(i, Y0)
            fm0, am0, _, rm0, _ = self.cus_parts(i, m0 - DAY)
            fm1, am1, anm1, rm1, vm1 = self.cus_parts(i, m1)
            q['bal_y0'] = xr(p['open'] + fy0 + ay0 - ry0)
            q['bal_m0'] = xr(p['open'] + fm0 + am0 - rm0)
            q['bal_m1'] = xr(p['open'] + fm1 + am1 - rm1)
            q.update(fee_m=fm1 - fm0, adj_m=am1 - am0, rcv_m=rm1 - rm0, fee_y=fm1 - fy0, adj_y=am1 - ay0, rcv_y=rm1 - ry0, r_m1=rm1)
            sm, fdm, om = self.stone(i, m1, m0)
            sy, fdy, oy = self.stone(i, m1, Y0 + DAY)
            s1, f1, _ = self.stone(i, m1)
            q.update(stone_m=sm, feed_m=fdm, out_m=om, stone_y=sy, feed_y=fdy, out_y=oy, stone_m1=xr(p['stone0'] + s1 - f1))
            for tag, x in (('0', m1), ('3', edate(m1, -3)), ('6', edate(m1, -6)), ('12', edate(m1, -12))):
                q['u' + tag] = xr(max(0, self.cus_due(i, x) - rm1))
            q['nd'] = xr(max(0, q['bal_m1'] - q['u0']))
            q['ni_y0'] = xr(p['inv0'] + ((fy0 + any0) if p['need_u'] else 0) - vy0)
            q['need_y'] = xr(fm1 - fy0 + anm1 - any0) if p['need_u'] else 0
            q['inv_y'] = xr(vm1 - vy0)
            q['ni_m1'] = xr(q['ni_y0'] + q['need_y'] - q['inv_y'])
            ds = [r['date_u'] for r in self.zj if r['cus_i'] == i and r['ct'] == CT['收客户款'] and r['date_u'] and r['date_u'] <= m1]
            q['last'] = max(ds) if ds else ''
            q['act'] = 1 if (q['name'] and (abs(q['bal_m0']) > 0.005 or abs(q['bal_m1']) > 0.005 or abs(q['fee_y']) > 0.005
                                            or abs(q['rcv_y']) > 0.005 or abs(q['adj_y']) > 0.005 or abs(q['stone_m1']) > 0.005
                                            or q['feed_y'] != 0 or q['out_y'] != 0)) else 0
            q['act_i'] = 1 if (q['name'] and any(abs(q[k]) > 0.005 for k in ('ni_y0', 'need_y', 'inv_y', 'ni_m1'))) else 0
            q['act_p'] = 1 if (q['name'] and (q['feed_m'] != 0 or q['out_m'] != 0 or q['stone_m'] != 0 or abs(q['fee_m']) > 0.005)) else 0
            q['open'] = p['open']
            kd.append(q)
        V['kd'] = kd
        # ---- suppliers
        gyd = []
        for p in self.gy:
            i = p['i']
            q = dict(name=p['name'], contact=p['contact'], open=p['open'])
            by0, py0, ny0, vy0 = self.sup_parts(i, Y0)
            bm0, pm0, _, _ = self.sup_parts(i, m0 - DAY)
            bm1, pm1, nm1, vm1 = self.sup_parts(i, m1)
            q['bal_y0'] = xr(p['open'] + by0 - py0)
            q['bal_m0'] = xr(p['open'] + bm0 - pm0)
            q['bal_m1'] = xr(p['open'] + bm1 - pm1)
            q.update(buy_m=bm1 - bm0, pay_m=pm1 - pm0, buy_y=bm1 - by0, pay_y=pm1 - py0)
            for tag, x in (('0', m1), ('3', edate(m1, -3)), ('6', edate(m1, -6)), ('12', edate(m1, -12))):
                q['u' + tag] = xr(max(0, self.sup_due(i, x) - pm1))
            q['nd'] = xr(max(0, q['bal_m1'] - q['u0']))
            q['ni_y0'] = xr(p['inv0'] + ny0 - vy0)
            q['need_y'] = xr(nm1 - ny0)
            q['inv_y'] = xr(vm1 - vy0)
            q['ni_m1'] = xr(q['ni_y0'] + q['need_y'] - q['inv_y'])
            ds = [r['date_u'] for r in self.zj if r['sup_i'] == i and r['ct'] == CT['付供应商款'] and r['date_u'] and r['date_u'] <= m1]
            q['last'] = max(ds) if ds else ''
            q['act'] = 1 if (q['name'] and (abs(q['bal_m0']) > 0.005 or abs(q['bal_m1']) > 0.005 or abs(q['buy_y']) > 0.005
                                            or abs(q['pay_y']) > 0.005)) else 0
            q['act_i'] = 1 if (q['name'] and any(abs(q[k]) > 0.005 for k in ('ni_y0', 'need_y', 'inv_y', 'ni_m1'))) else 0
            gyd.append(q)
        V['gyd'] = gyd
        # ---- accounts
        zb = []
        pm = lambda d: bool(d) and m0 <= d <= m1
        py = lambda d: bool(d) and Y0 + DAY <= d <= m1
        for j, a in enumerate(self.acc, 1):
            if not a['name']:
                zb.append(None)
                continue
            mine = [z_ for z_ in self.zj if z_['acct_i'] == j]
            into = [z_ for z_ in self.zj if z_['peer_i'] == j]
            q = dict(name=a['name'], type=a['type'], no=a['no'], priv=1 if a['type'] == '私户' else 0, open=a['open'])
            q['y0'], q['m0'] = self.acc_bal(j, Y0), self.acc_bal(j, m0 - DAY)
            q['inc'] = sum(z_['net'] for z_ in mine if not z_['peer_i'] and z_['net'] > 0 and pm(z_['date_u']))
            q['out'] = -sum(z_['net'] for z_ in mine if not z_['peer_i'] and z_['net'] < 0 and pm(z_['date_u']))
            q['tin'] = (sum(z_['net'] for z_ in mine if z_['peer_i'] and z_['net'] > 0 and pm(z_['date_u']))
                        - sum(z_['net'] for z_ in into if z_['net'] < 0 and pm(z_['date_u'])))
            q['tout'] = (-sum(z_['net'] for z_ in mine if z_['peer_i'] and z_['net'] < 0 and pm(z_['date_u']))
                         + sum(z_['net'] for z_ in into if z_['net'] > 0 and pm(z_['date_u'])))
            q['m1'] = xr(q['m0'] + q['inc'] - q['out'] + q['tin'] - q['tout'])
            q['inc_y'] = sum(z_['net'] for z_ in mine if not z_['peer_i'] and z_['net'] > 0 and py(z_['date_u']))
            q['out_y'] = -sum(z_['net'] for z_ in mine if not z_['peer_i'] and z_['net'] < 0 and py(z_['date_u']))
            zb.append(q)
        V['zb'] = zb
        cats, wls = [], []
        for jj, c in enumerate(self.cat, 1):
            if not c['name']:
                continue
            sel = [z_ for z_ in self.zj if z_['cat_i'] == jj]
            cnt = sum(1 for z_ in sel if z_['ok'] and py(z_['date_u']))
            if cnt:
                f = lambda P, sg: sum(z_['net'] for z_ in sel if (z_['net'] > 0 if sg > 0 else z_['net'] < 0) and not z_['peer_i'] and P(z_['date_u']))
                cats.append(dict(name=c['name'], type=c['type'], im=f(pm, 1), om=-f(pm, -1), iy=f(py, 1), oy=-f(py, -1), n=cnt))
            if c['ct'] in BAL_TYPES:
                b = lambda d: xr(c['open'] - sum(z_['net'] for z_ in sel if z_['date_u'] and z_['date_u'] <= d))
                w = dict(name=c['name'], type=c['type'], ct=c['ct'], open=c['open'], y0=b(Y0), m1=b(m1),
                         dy=-sum(z_['net'] for z_ in sel if z_['net'] < 0 and py(z_['date_u'])),
                         cy=sum(z_['net'] for z_ in sel if z_['net'] > 0 and py(z_['date_u'])))
                w['act'] = 1 if (w['open'] != 0 or abs(w['y0']) > 0.005 or abs(w['m1']) > 0.005 or cnt > 0) else 0
                wls.append(w)
        V['cats'], V['wl'] = cats, wls
        # ---- partners
        V['gq'] = [dict(g, y0=self.ptn(g['j'], Y0), m1=self.ptn(g['j'], m1)) for g in self.gd]
        # ---- fixed assets
        ad = []
        for a in self.zc:
            if not a['ok']:
                continue
            A = [self.acc_after(a, Y * 12 + m) for m in range(13)]
            q = dict(a=a, A=A, acc_m1=xr(a['pre_u'] + A[M]), acc_y0=xr(a['pre_u'] + A[0]))
            q['in_m1'] = 1 if (a['bd'] <= m1 and (not a['dd'] or a['dd'] > m1)) else 0
            q['in_y0'] = 1 if (a['bd'] <= Y0 and (not a['dd'] or a['dd'] > Y0)) else 0
            q['dep_m'] = xr(A[M] - A[M - 1])
            q['dep_y'] = xr(A[M] - A[0])
            q['state'] = ('还没买' if a['bd'] > m1 else '已处置' if (a['dd'] and a['dd'] <= m1) else
                          '已提足' if q['acc_m1'] >= a['capv'] - 0.005 else '在用')
            q['act'] = 1 if (a['bd'] <= m1 and (not a['dd'] or a['dd'] >= y0)) else 0
            ad.append(q)
        V['ad'] = ad
        # ---- balance sheet
        stock = lambda d: sum(self.stock(k, d) for k in KC_IDX)
        V['open_re'] = xr(sum(a['open'] for a in self.acc if a['name']) + sum(p['open'] for p in self.kh) - sum(p['open'] for p in self.gy)
                          + sum(c['open'] for c in self.cat if c['ct'] in BAL_TYPES) + sum(g['cur0'] for g in self.gd)
                          - sum(g['div0'] for g in self.gd) + stock(OPEN - DAY)
                          + sum(a['cost_u'] - a['pre_u'] for a in self.zc if a['bd'] and a['bd'] < OPEN)
                          - WAGE0 - WH0 - sum(g['paid0'] for g in self.gd))
        V['bs'] = {}
        for col, d, tag in (('B', m1, 'm1'), ('C', Y0, 'y0')):
            accs = [q for q in zb if q]
            ab = lambda q: q[tag]
            kbal = [q['bal_' + tag] for q in kd]
            gbal = [q['bal_' + tag] for q in gyd]
            wl = [(w['ct'], w[tag]) for w in wls]
            cur = [g[tag]['cur'] for g in V['gq']]
            divp = [g[tag]['divp'] for g in V['gq']]
            Ld = (sum(a['eq_u'] for a in self.zc if a['bd'] and a['bd'] <= d) - sum(a['dp_u'] for a in self.zc if a['dd'] and a['dd'] <= d)
                  + sum(r['net'] for r in self.zj if r['ct'] == CT['资产购置处置'] and r['date_u'] and r['date_u'] <= d))
            Td = (sum(r['tbd'] for r in self.cg if r['date_u'] and r['date_u'] <= d)
                  - sum(r['tbd'] for r in self.zj if r['date_u'] and r['date_u'] <= d))
            b = {}
            b['cash'] = sum(ab(q) for q in accs if not q['priv']) + sum(ab(q) for q in accs if q['priv'] and ab(q) > 0)
            b['ar'] = sum(x for x in kbal if x > 0)
            b['pre'] = -sum(x for x in gbal if x < 0)
            b['oth_r'] = (sum(v for ct_, v in wl if ct_ == CT['往来款'] and v > 0) + sum(x for x in cur if x > 0)
                          - sum(x for x in divp if x < 0) + max(0, -Ld))
            b['tbd_r'] = max(0, Td)
            b['stock'] = stock(d)
            b['fa'] = sum(q['a']['cost_u'] * q['in_' + tag] for q in ad)
            b['dep'] = sum(q['acc_' + tag] * q['in_' + tag] for q in ad)
            b['NBV'] = b['fa'] - b['dep']
            b['SUMA'] = b['cash'] + b['ar'] + b['pre'] + b['oth_r'] + b['tbd_r'] + b['stock'] + b['NBV']
            b['loan'] = -sum(v for ct_, v in wl if ct_ == CT['借款'])
            b['ap'] = sum(x for x in gbal if x > 0)
            b['adv'] = -sum(x for x in kbal if x < 0)
            b['wage'] = (WAGE0 + sum(N(r['net']) for r in self.gz if r['ok'] and r['mu'] <= d)
                         + sum(r['net'] for r in self.zj if r['ct'] == CT['发工资'] and r['date_u'] and r['date_u'] <= d))
            b['wh'] = (WH0 + sum(r['wh'] for r in self.gz if r['mu'] and r['mu'] <= d)
                       + sum(r['net'] for r in self.zj if r['ct'] == CT['缴社保个税'] and r['date_u'] and r['date_u'] <= d))
            b['divp'] = sum(x for x in divp if x > 0)
            b['oth_p'] = (-sum(v for ct_, v in wl if ct_ == CT['往来款'] and v < 0) - sum(x for x in cur if x < 0) + max(0, Ld)
                          - sum(ab(q) for q in accs if q['priv'] and ab(q) < 0))
            b['tbd_p'] = max(0, -Td)
            b['SUML'] = sum(b[k] for k in ('loan', 'ap', 'adv', 'wage', 'wh', 'divp', 'oth_p', 'tbd_p'))
            b['cap'] = sum(g[tag]['paid'] for g in V['gq'])
            profit = rows[0]['net'] + (sum(rows[m]['net'] for m in range(1, M + 1)) if tag == 'm1' else 0)
            b['re'] = V['open_re'] + profit - sum(r['amt_u'] for r in self.fh if r['date_u'] and r['date_u'] <= d)
            b['SUME'] = b['cap'] + b['re']
            b['SUMLE'] = b['SUML'] + b['SUME']
            b['CHK'] = xr(b['SUMA'] - b['SUMLE'])
            V['bs'][col] = b
        V['re_m1'] = xr(V['bs']['B']['re'])          # 股东权益② rounds it before it is shared out
        V['np_y'] = ytd('net')
        # ---- employees
        ed = []
        for e in self.yg:
            mine = [r for r in self.gz if r['emp_i'] == e['i'] and r['ok']]
            mm = [r for r in mine if r['mu'] == m1]
            yy = [r for r in mine if y0 <= r['mu'] <= m1]
            q = dict(name=e['name'], post=e['post'], line=('' if not e['name'] else '管理' if e['line_i'] == 2 else '生产'),
                     days_m=sum(N(r.get('days')) for r in mm), gross_m=sum(N(r['gross']) for r in mm),
                     socp_m=sum(N(r['soc_p_v']) for r in mm), tax_m=sum(N(r.get('tax')) for r in mm), net_m=sum(N(r['net']) for r in mm),
                     socc_m=sum(N(r['soc_c_v']) for r in mm), gross_y=sum(N(r['gross']) for r in yy), net_y=sum(N(r['net']) for r in yy),
                     n_y=len(yy))
            q['act'] = 1 if (e['name'] and q['n_y'] > 0) else 0
            ed.append(q)
        V['ed'] = ed
        V['js'] = self.statement(js, kd, m0, m1)
        return V

    # ---------------------------------------------------------------- 加工结算单
    def statement(self, js, kd, m0, m1):
        b3 = tx(js.get('cus'))
        if not b3:
            ks = [n for n, q in enumerate(kd, 1) if q['act']]
            sel = ks[0] if ks else (1 if kd[0]['name'] else 0)
        else:
            sel = first_pos([q['name'] for q in kd], b3)
        d0 = js.get('d0') or m0
        d1 = js.get('d1') or m1
        S = dict(sel=sel, d0=d0, d1=d1, b3=b3)
        if not sel:
            return S
        p = self.kh[sel - 1]
        inr = lambda d: bool(d) and d0 <= d <= d1
        f0, a0, an0, r0, v0 = self.cus_parts(sel, d0, strict=True)
        S['open'] = xr(p['open'] + f0 + a0 - r0)
        S['fee'] = sum(r['fee_u'] for r in self.sc if r['cus_i'] == sel and inr(r['date_u']))
        S['adj'] = sum(r['amt_u'] for r in self.tz if r['cus_i'] == sel and inr(r['date_u']))
        S['rcv'] = sum(r['recv'] for r in self.zj if r['cus_i'] == sel and inr(r['date_u']))
        S['end'] = xr(S['open'] + S['fee'] + S['adj'] - S['rcv'])
        rows = [r for r in self.sc if r['ok'] and r['cus_i'] == sel and inr(r['date_u'])]
        S['stone'] = sum(N(r.get('recv')) for r in rows)
        S['feed'] = sum(N(r.get('feed')) for r in rows)
        S['out'] = sum(N(r['qsum']) for r in rows)
        S['need'] = p['need_u']
        S['ni0'] = xr(p['inv0'] + ((f0 + an0) if p['need_u'] else 0) - v0)
        S['needp'] = xr(S['fee'] + sum(r['amt_u'] for r in self.tz if r['cus_i'] == sel and r['bad'] == 0 and inr(r['date_u']))) \
            if p['need_u'] else 0
        S['invd'] = sum(v['total'] for v in self.xx if v['party_i'] == sel and v['use'] and inr(v['date_u']))
        S['ni1'] = xr(S['ni0'] + S['needp'] - S['invd'])
        S['np'] = sum(1 for r in rows if r['np'] > 0)
        keys = []
        for j, r in enumerate(self.sc, 1):
            if r['cus_i'] == sel and r['ok'] and inr(r['date_u']) and (N(r['fee_u']) != 0 or N(r.get('feed')) != 0 or N(r['qsum']) != 0
                                                                       or N(r.get('recv')) != 0):
                keys.append((r['date_u'], j, 1, r))
        for j, r in enumerate(self.tz, 1):
            if r['cus_i'] == sel and r['ok'] and inr(r['date_u']) and r['amt_u'] != 0:
                keys.append((r['date_u'], 10000 + j, 2, r))
        for j, r in enumerate(self.zj, 1):
            if r['cus_i'] == sel and r['recv'] != 0 and inr(r['date_u']):
                keys.append((r['date_u'], 20000 + j, 3, r))
        keys.sort(key=lambda t: (t[0], t[1]))
        S['count'] = len(keys)
        lines = []
        bal = S['open']
        for k, (dd, _, src, r) in enumerate(keys[:stmt102a.LMAX], 1):
            ln = dict(A=k, B=dd, D='', E='', F='', G='', H='', I='', K='')
            if src == 1:
                parts = ''.join(f'、{SHOW[q - 1]} {ntext(xr(r["qv"][q]))}' for q in range(1, NP + 1) if N(r['qv'][q]) != 0)
                ln['C'] = parts[1:] if parts else ('投料' if N(r.get('feed')) != 0 else '原石进场')
                ln['D'] = r.get('recv') if N(r.get('recv')) != 0 else ''
                ln['E'] = r.get('feed') if N(r.get('feed')) != 0 else ''
                ln['F'] = r['qsum'] if N(r['qsum']) != 0 else ''
                ln['G'] = r['fee_u']
                ln['K'] = tx(r.get('note'))
            elif src == 2:
                ln['C'] = '调整：' + tx(r.get('kind')) + ('' if not tx(r.get('note')) else '：' + tx(r.get('note')))
                ln['H'] = r['amt_u']
            else:
                ln['C'] = ('退款' if r['recv'] < 0 else '收款') + ('' if not tx(r.get('memo')) else '：' + tx(r.get('memo')))
                ln['I'] = r['recv']
                ln['K'] = self.acc_names[max(1, r['acct_i']) - 1] + ('' if not tx(r.get('note')) else '，' + tx(r.get('note')))
            bal = xr(bal + N(ln['G']) + N(ln['H']) - N(ln['I']))
            ln['J'] = bal
            lines.append(ln)
        S['lines'] = lines
        cands = []
        for s in range(1, SLOTS + 1):
            pr = [r for r in rows if r['p'][s] >= 0]
            ps = [r['p'][s] for r in pr]
            name = (OBJ_FIXED[0] + '（按投料吨数）' if s == 1 else OBJ_FIXED[1] + '（按产量合计）' if s == 2 else SHOW[s - 3])
            lo, hi = (min(ps), max(ps)) if ps else (0, 0)
            mids = [x for x in ps if lo < x < hi]
            levels = [(lo, bool(ps)), (min(mids) if mids else 0, bool(mids)), (hi, bool(ps) and hi > lo)]
            for price, ex in levels:
                if ex:
                    tons = sum(N(r['qty'][s]) for r in pr if r['p'][s] == price)
                    cands.append(dict(name=name, price=price, tons=tons, amt=tons * price))
        diff = sum(r['diff'] for r in rows)
        if abs(diff) > 0.005:
            cands.append(dict(name='手改加工费的差额（生产日报手改过加工费的）', price='', tons='', amt=diff))
        S['cands'] = cands
        S['ctot'] = sum(c['amt'] for c in cands)
        return S


# ============================================================================= read the recalculated book
def grab(path, sheets):
    wb = load_workbook(path, data_only=True, read_only=True)
    out = {}
    for n in sheets:
        ws = wb[n]
        out[n] = {}
        for r, row in enumerate(ws.iter_rows(values_only=True), 1):
            out[n][r] = row
    wb.close()
    return out


class Book:
    def __init__(self, data_):
        self.data = data_

    def v(self, sheet, ref, row=None):
        """v(sheet, 'B7') or v(sheet, 'B', 7)"""
        if row is None:
            col = ''.join(ch for ch in ref if ch.isalpha())
            row = int(ref[len(col):])
        else:
            col = ref
        r = self.data[sheet].get(row) or ()
        c = ci(col) - 1
        x = r[c] if c < len(r) else None
        if isinstance(x, dt.datetime):
            x = x.date()
        return x


class Check:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        self.n += 1
        if isinstance(want, D) and isinstance(got, (int, float)) and not isinstance(got, bool):
            got = D(1899, 12, 30) + dt.timedelta(days=int(got))
        if want in (None, '') and got in (None, ''):
            return True
        if isnum(want) and want == 0 and got in (None, ''):
            got = 0
        if isnum(want) and isnum(got):
            if abs(got - want) <= tol:
                return True
        elif tx(got) == tx(want):
            return True
        self.bad.append(f'{what}: got {got!r}, want {want!r}')
        return False

    def true(self, what, cond):
        self.n += 1
        if not cond:
            self.bad.append(what)

    def report(self, label):
        print(f'{label}: {self.n - len(self.bad)}/{self.n} ok')
        for b in self.bad[:80]:
            print('  ✘', b)
        if len(self.bad) > 80:
            print(f'  … {len(self.bad) - 80} more')


def red(t):
    t = tx(t)
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def tipcheck(ck, what, tip, hint):
    if hint:
        ck.true(f'{what} 提示应有「{hint}」，是「{tip}」', hint in tx(tip))
    else:
        ck.true(f'{what} 提示不该是红字：「{tip}」', not red(tip))


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    for j, a in enumerate(M.acc, 1):
        if a['name']:
            ck.eq(f'账户余额 {a["name"]}', B.v(JC, ACCc['bal'], ACC0 + j - 1), M.acc_bal(j, ASOF))
            tipcheck(ck, f'账户 {a["name"]}', B.v(JC, ACCc['tip'], ACC0 + j - 1), None)
    for i, c in enumerate(M.cat):
        if not c['name']:
            continue
        hint = next((b[3] for b in BAD_CATS if b[0] == c['name']), None)
        tip = B.v(JC, CATc['tip'], CAT0 + i)
        if hint:
            ck.true(f'类别 {c["name"]} 应该是红字：「{tip}」', red(tip))
        else:
            tipcheck(ck, f'类别 {c["name"]}', tip, None)
    for k in range(NP):
        tipcheck(ck, f'产品 {k + 1}', B.v(JC, PRc['tip'], PR0 + k), None)
    for p in M.kh:
        if not p['name']:
            continue
        x = R0 + p['i'] - 1
        fee, adj, adjn, got, inv = M.cus_parts(p['i'], ASOF)
        rc, fd, _ = M.stone(p['i'], ASOF)
        want = dict(bal=xr(p['open'] + fee + adj - got), od=xr(max(0, M.cus_due(p['i'], ASOF) - got)),
                    ninv=xr(p['inv0'] + ((fee + adjn) if p['need_u'] else 0) - inv), stone=xr(p['stone0'] + rc - fd))
        for k, v in want.items():
            ck.eq(f'客户 {p["name"]} {k}', B.v(KH, KHc[k], x), v)
        tipcheck(ck, f'客户 {p["name"]}', B.v(KH, KHc['tip'], x), None)
    for p in M.gy:
        if not p['name']:
            continue
        x = R0 + p['i'] - 1
        buy, pay, need, inv = M.sup_parts(p['i'], ASOF)
        want = dict(bal=xr(p['open'] + buy - pay), od=xr(max(0, M.sup_due(p['i'], ASOF) - pay)), ninv=xr(p['inv0'] + need - inv))
        for k, v in want.items():
            ck.eq(f'供应商 {p["name"]} {k}', B.v(GY, GYc[k], x), v)
        tipcheck(ck, f'供应商 {p["name"]}', B.v(GY, GYc['tip'], x), None)
    for g in M.gd:
        if not g['name']:
            continue
        x = R0 + g['j'] - 1
        p = M.ptn(g['j'], ASOF)
        want = dict(paid=p['paid'], unpaid=xr(g['sub'] - p['paid']) if isnum(g['sub']) else '', cur=p['cur'], divp=p['divp'],
                    divd=xr(p['decl']))
        for k, v in want.items():
            ck.eq(f'股东 {g["name"]} {k}', B.v(GD, GDc[k], x), v)
        ck.eq(f'股东 {g["name"]} 提示', B.v(GD, GDc['tip'], x), '')
    for e in M.yg:
        if e['name']:
            tipcheck(ck, f'员工 {e["name"]}', B.v(YG, YGc['tip'], R0 + e['i'] - 1), None)
    for r in M.dj:
        tipcheck(ck, f'加工单价 第{R0 + r["i"] - 1}行', B.v(DJ, DJc['tip'], R0 + r['i'] - 1), r['hint'])
    for r in M.sc:
        x = r['row']
        w = f'生产日报 第{x}行 {r.get("date")} {r.get("cus") or ""}'
        tipcheck(ck, w, B.v(SC, SCc['tip'], x), r.get('hint'))
        ck.eq(f'{w} 产量合计', B.v(SC, SCc['qsum'], x), r['qsum'])
        ck.eq(f'{w} 成品率', B.v(SC, SCc['yld'], x), r['yld'], tol=1e-6)
        ck.eq(f'{w} 加工费', B.v(SC, SCc['fee'], x), r['fee_v'])
    for r in M.zj:
        x = r['row']
        w = f'资金台帐 第{x}行 {r["memo"]}'
        tipcheck(ck, w, B.v(ZJ, ZJc['tip'], x), r.get('hint'))
        ck.eq(f'{w} 余额', B.v(ZJ, ZJc['bal'], x), r['bal'])
        ck.eq(f'{w} 收支类别', B.v(ZJ, ZJc['cat'], x), r['cat_v'])
    for r in M.cg:
        x = r['row']
        w = f'采购费用登记 第{x}行 {r.get("item") or ""}'
        tipcheck(ck, w, B.v(CG, CGc['tip'], x), r.get('hint'))
        ck.eq(f'{w} 类别', B.v(CG, CGc['cat'], x), r['cat_v'])
        ck.eq(f'{w} 金额', B.v(CG, CGc['amt'], x), r['amt_v'])
    for r in M.tz:
        tipcheck(ck, f'收入调整 第{r["row"]}行', B.v(TZ, TZc['tip'], r['row']), r.get('hint'))
    for r in M.gz:
        x = r['row']
        w = f'工资表 第{x}行 {r.get("emp")} {r.get("month")}'
        tipcheck(ck, w, B.v(GZ, GZc['tip'], x), r.get('hint'))
        for k, v in (('line', r['line_v']), ('base', r['base_v']), ('allow', r['allow_v']), ('soc_p', r['soc_p_v']),
                     ('soc_c', r['soc_c_v']), ('gross', r['gross']), ('net', r['net'])):
            ck.eq(f'{w} {k}', B.v(GZ, GZc[k], x), v)
    t = dep_t(ASOF)
    for a in M.zc:
        x = a['row']
        w = f'固定资产 第{x}行 {a.get("name")}'
        tipcheck(ck, w, B.v(ZC, ZCc['tip'], x), a.get('hint'))
        ck.eq(f'{w} 残值率', B.v(ZC, ZCc['salv'], x), a['salv_v'])
        ck.eq(f'{w} 年限', B.v(ZC, ZCc['years'], x), a['years_v'])
        ck.eq(f'{w} 月折旧额', B.v(ZC, ZCc['md'], x), a['md'])
        if a['ok'] and a['bd'] <= ASOF:
            acc = xr(a['pre_u'] + M.acc_after(a, t))
            nbv = 0 if (a['dd'] and a['dd'] <= ASOF) else xr(a['cost'] - acc)
            st = '已处置' if (a['dd'] and a['dd'] <= ASOF) else '已提足' if acc >= a['capv'] - 0.005 else '在用'
        else:
            acc = nbv = st = ''
        ck.eq(f'{w} 累计折旧', B.v(ZC, ZCc['acc'], x), acc)
        ck.eq(f'{w} 净值', B.v(ZC, ZCc['nbv'], x), nbv)
        ck.eq(f'{w} 状态', B.v(ZC, ZCc['state'], x), st)
    for r in M.fh:
        x = r['row']
        w = f'利润分配 第{x}行 {r.get("memo")}'
        tipcheck(ck, w, B.v(FH, FHc['tip'], x), r.get('hint'))
        for j in range(1, NG + 1):
            ck.eq(f'{w} 股东{j}', B.v(FH, FHc[SK[j - 1]], x), r['sv'][j])
        ck.eq(f'{w} 合计', B.v(FH, FHc['ssum'], x), r['ssum'])
    for i, r in enumerate(M.kc):
        tipcheck(ck, f'月末库存 第{R0 + i}行', B.v(KC, KCc['tip'], R0 + i), r.get('hint'))
    for sh, lst in ((XX, M.xx), (JX, M.jx)):
        names = M.kh_names if sh == XX else M.gy_names
        for i, v in enumerate(lst):
            x = R0 + i
            w = f'{sh} 第{x}行 {v.get("no") or ""}'
            tipcheck(ck, w, B.v(sh, FPc['tip'], x), v.get('hint'))
            if not v['data']:
                continue
            ck.eq(f'{w} 对应单位', B.v(sh, FPc['party'], x), names[v['party_i'] - 1] if v['party_i'] else '')
            ck.eq(f'{w} 开票日期', B.v(sh, FPc['date_u'], x), v['date_u'])
            for k in ('amt', 'tax', 'total'):
                ck.eq(f'{w} {k}', B.v(sh, FPc[k], x), v[k])
            ck.eq(f'{w} 税率', B.v(sh, FPc['rate'], x), v['rate_u'])
            ck.eq(f'{w} 计入', B.v(sh, FPc['use'], x), v['use'])
    d = M.d
    hint_rows = {SC: d['sc'], ZJ: d['zj'], CG: d['cg'], TZ: d['tz'], GZ: d['gz'], ZC: d['zc'], FH: d['fh'], KC: d['kc'], XX: d['xx'],
                 JX: d['jx']}
    cols = {SC: SCc, ZJ: ZJc, CG: CGc, TZ: TZc, GZ: GZc, ZC: ZCc, FH: FHc, KC: KCc, XX: FPc, JX: FPc}
    for sh, lst in hint_rows.items():
        n = sum(1 for r in lst if red(r.get('hint')))
        got = sum(1 for r in B.data[sh] if r >= R0 and red(B.v(sh, cols[sh]['tip'], r)))
        ck.eq(f'{sh} 红字行数', got, n)
    n = sum(1 for r in d['dj'] if red(r[4]))
    ck.eq('加工单价 红字行数', sum(1 for r in B.data[DJ] if r >= R0 and red(B.v(DJ, DJc['tip'], r))), n)


# ============================================================================= compare: report book
def check_view(M, V, B, ck, label):
    Y, MM = V['Y'], V['M']
    rows = V['yd']
    ck.eq(f'{label} 首页期间', B.v(HOME, 'E4'), f'期间：{Y}年{MM}月（本年＝1 月到 {MM} 月）')
    # ---- 利润表
    pos = ROWS['lr']
    for key, r in pos.items():
        for m in range(1, 13):
            o = rows[m]
            if key == 'RATE':
                want = (o['gross'] / o['sales']) if o['sales'] else ''
            elif key.startswith('PT:'):
                want = (o[key[3:]] / o['out']) if o['out'] else ''
            else:
                want = sum(o[k] for k in key.split('+'))
            ck.eq(f'{label} 利润表 {key} {m}月', B.v(LR, CLx(1 + m), r), want, tol=1e-6 if key in ('RATE',) else 0.006)
        if key == 'RATE':
            s, g = V['ytd']('sales'), V['ytd']('gross')
            want = g / s if s else ''
        elif key.startswith('PT:'):
            o_, a_ = V['ytd']('out'), V['ytd'](key[3:])
            want = a_ / o_ if o_ else ''
        else:
            want = sum(V['ytd'](k) for k in key.split('+'))
        ck.eq(f'{label} 利润表 {key} 本年', B.v(LR, 'N', r), want, tol=1e-6 if key == 'RATE' else 0.006)
    # ---- 资产负债表
    zp = ROWS['zcb']
    for col in ('B', 'C'):
        b = V['bs'][col]
        for k, r in zp.items():
            if k in b:
                ck.eq(f'{label} 资产负债表 {k} {col}', B.v(ZCB, col, r), b[k])
        ck.eq(f'{label} 资产负债表 模型自己核对 {col}', b['CHK'], 0)
    # ---- 生产统计
    S = ROWS['sct']
    for m in range(1, 14):
        x = S['m0'] + m - 1
        if m <= 12:
            o = rows[m]
            g = lambda k: o[k]
        else:
            g = lambda k: V['ytd'](k)
        for colx, k in [('B', 'stone'), ('C', 'feed')] + [(S['pc'][k - 1], f'o{k}') for k in range(1, NP + 1)] + [(S['out'], 'out')]:
            ck.eq(f'{label} 生产统计① {m} {k}', B.v(SCT, colx, x), g(k))
        ck.eq(f'{label} 生产统计① {m} 成品率', B.v(SCT, S['yld'], x), (g('out') / g('feed')) if g('feed') else '', tol=1e-6)
        x = S['i0'] + m - 1
        h, dn, kwh, oil, e2, e3, out = g('hours'), g('down'), g('kwh'), g('oil'), g('e2'), g('e3'), g('out')
        want = dict(B=h, C=dn, D=(h / (h + dn)) if (h + dn) else '', E=(out / h) if h else '', F=kwh, G=(kwh / out) if out else '', H=e2,
                    I=(e2 / kwh) if kwh else '', J=oil, K=(oil / out) if out else '', L=e3, M=(e3 / oil) if oil else '')
        for colx, v in want.items():
            ck.eq(f'{label} 生产统计② {m} {colx}', B.v(SCT, colx, x), v, tol=1e-6 if colx in 'DEGIKM' else 0.006)
    m0, m1 = V['m0'], V['m1']
    days = [m0 + dt.timedelta(days=k) for k in range((m1 - m0).days + 1)]
    dcols = [('B', lambda r: N(r.get('recv'))), ('C', lambda r: N(r.get('feed')))]
    dcols += [(S['pc'][k], (lambda k_: (lambda r: N(r['qv'][k_ + 1])))(k)) for k in range(NP)]
    dcols += [(CLx(4 + NP + k), (lambda key: (lambda r: N(r['qsum']) if key == 'qsum' else N(r.get(key))))(key))
              for k, key in enumerate(['qsum', 'hours', 'down', 'kwh', 'oil'])]
    tot = {c: 0 for c, _ in dcols}
    for n in range(31):
        x = S['d0'] + n
        if n < len(days):
            dd = days[n]
            rs = [r for r in M.sc if r['ok'] and r['date_u'] == dd]
            ck.eq(f'{label} 生产统计③ {dd} 日期', B.v(SCT, 'A', x), dd)
            for colx, f in dcols:
                v = sum(f(r) for r in rs)
                tot[colx] += v
                ck.eq(f'{label} 生产统计③ {dd} {colx}', B.v(SCT, colx, x), v)
        else:
            ck.eq(f'{label} 生产统计③ 第{n + 1}天空着', B.v(SCT, 'A', x), '')
    for colx, v in tot.items():
        ck.eq(f'{label} 生产统计③ 合计 {colx}', B.v(SCT, colx, S['d0'] + 31), v)
    lst = [q for q in V['kd'] if q['act_p']]
    for n, q in enumerate(lst):
        x = S['l0'] + n
        want = dict(B=q['name'], C=q['stone_m'], D=q['feed_m'], E=q['out_m'], F=q['fee_m'], G=q['stone_m1'])
        for colx, v in want.items():
            ck.eq(f'{label} 生产统计④ {q["name"]} {colx}', B.v(SCT, colx, x), v)
    ck.eq(f'{label} 生产统计④ 列完了', B.v(SCT, 'B', S['l0'] + len(lst)), '')
    # ---- 单位成本
    for key, r in ROWS['cb'].items():
        for m in range(1, 14):
            g = (lambda k: rows[m][k]) if m <= 12 else (lambda k: V['ytd'](k))
            if key.startswith('PT:'):
                want = (g(key[3:]) / g('out')) if g('out') else ''
            elif key.startswith('UP:'):
                a_, b_ = key[3:].split('/')
                want = (g(a_) / g(b_)) if g(b_) else ''
            else:
                want = g(key)
            ck.eq(f'{label} 单位成本 {key} {m}', B.v(CB, CLx(1 + m), r), want, tol=1e-6 if (key.startswith('UP') or key in ('PT:kwh', 'PT:oil')) else 0.006)
    # ---- 加工收入对账 / 应付账款
    for sh, key_, cols in ((DZ, 'kd', dict(B='name', C='bal_m0', D='feed_m', E='out_m', F='fee_m', G='adj_m', H='rcv_m', I='bal_m1', J='nd',
                                           N='u12', O='fee_y', P='rcv_y', Q='ni_m1', R='stone_m1', S='last')),
                           (YF, 'gyd', dict(B='name', C='bal_m0', D='buy_m', E='pay_m', F='bal_m1', G='nd', K='u12', L='buy_y', M='pay_y',
                                            N='ni_m1', O='last', P='contact'))):
        lst = [q for q in V[key_] if q['act']]
        b1, b2, b3 = ('K', 'L', 'M') if sh == DZ else ('H', 'I', 'J')
        for n, q in enumerate(lst):
            x = 7 + n
            for colx, k in cols.items():
                ck.eq(f'{label} {sh} {q["name"]} {k}', B.v(sh, colx, x), q[k])
            for colx, (a_, b_) in ((b1, ('u0', 'u3')), (b2, ('u3', 'u6')), (b3, ('u6', 'u12'))):
                ck.eq(f'{label} {sh} {q["name"]} {colx}', B.v(sh, colx, x), q[a_] - q[b_])
        ck.eq(f'{label} {sh} 列完了', B.v(sh, 'B', 7 + len(lst)), '')
        for colx, k in cols.items():
            if k in ('name', 'last', 'contact'):
                continue
            ck.eq(f'{label} {sh} 合计 {colx}', B.v(sh, colx, 6), sum(q[k] for q in V[key_]))
    # ---- 加工结算单
    J = V['js']
    jr = ROWS['js']
    ck.eq(f'{label} 结算单 客户序', B.v(JS, stmt102a.VAL, jr['结算客户序']), J['sel'])
    if J['sel']:
        for nm_, k in (('结算期初', 'open'), ('结算加工费', 'fee'), ('结算调整', 'adj'), ('结算收款', 'rcv'), ('结算期末', 'end'),
                       ('结算进场', 'stone'), ('结算投料', 'feed'), ('结算产量', 'out'), ('结算期初未开票', 'ni0'), ('结算本期应开票', 'needp'),
                       ('结算本期已开票', 'invd'), ('结算期末未开票', 'ni1'), ('结算没单价', 'np'), ('结算笔数', 'count'),
                       ('结算汇总数', None), ('结算汇总合计', 'ctot')):
            want = len(J['cands']) if k is None else J[k]
            ck.eq(f'{label} 结算单 {nm_}', B.v(JS, stmt102a.VAL, jr[nm_]), want)
        L0 = stmt102a.LINE0
        for n, ln in enumerate(J['lines']):
            x = L0 + n
            for colx in 'ABCDEFGHIJK':
                ck.eq(f'{label} 结算单 第{n + 1}行 {colx}', B.v(JS, colx, x), ln[colx])
        n = len(J['lines'])
        x = L0 + n
        for colx, v in dict(B='本期合计', D=J['stone'], E=J['feed'], F=J['out'], G=J['fee'], H=J['adj'], I=J['rcv'], J=J['end']).items():
            ck.eq(f'{label} 结算单 本期合计 {colx}', B.v(JS, colx, x), v)
        ck.eq(f'{label} 结算单 空行', B.v(JS, 'C', x + 1), '')
        ck.eq(f'{label} 结算单 汇总表头', B.v(JS, 'C', x + 2), '计价对象')
        for t, c in enumerate(J['cands']):
            xx = x + 3 + t
            ck.eq(f'{label} 结算单 汇总 {c["name"]} 名称', B.v(JS, 'C', xx), c['name'])
            ck.eq(f'{label} 结算单 汇总 {c["name"]} 单价', B.v(JS, 'D', xx), c['price'])
            ck.eq(f'{label} 结算单 汇总 {c["name"]} 吨数', B.v(JS, 'F', xx), c['tons'] if c['tons'] else '')
            ck.eq(f'{label} 结算单 汇总 {c["name"]} 金额', B.v(JS, 'G', xx), c['amt'])
        xx = x + 3 + len(J['cands'])
        ck.eq(f'{label} 结算单 汇总合计', B.v(JS, 'G', xx), J['ctot'])
        ck.eq(f'{label} 结算单 签章', B.v(JS, 'B', xx + 2), '客户（签章）：')
        ck.eq(f'{label} 结算单 日期', B.v(JS, 'H', xx + 3), '日期：')
        ck.eq(f'{label} 结算单 签章后空', B.v(JS, 'B', xx + 4), '')
        ck.eq(f'{label} 结算单 汇总合计＝本期加工费', xr(J['ctot']), xr(J['fee']))
        for col_, k in (('A', 'open'), ('C', 'fee'), ('D', 'adj'), ('F', 'rcv'), ('H', 'end')):
            ck.eq(f'{label} 结算单 抬头 {k}', B.v(JS, col_, 8), J[k])
        p = M.kh[J['sel'] - 1]
        ck.eq(f'{label} 结算单 客户行', B.v(JS, 'A', 6), '客户：' + p['name'] + (f'（{p["nm_u"]}）' if p['nm_u'] != p['name'] else ''))
        ck.eq(f'{label} 结算单 期间行', B.v(JS, 'G', 6),
              f'结算期间：{J["d0"].year}年{J["d0"].month}月{J["d0"].day}日 至 {J["d1"].year}年{J["d1"].month}月{J["d1"].day}日')
        if not J['need'] and J['needp'] == 0 and J['invd'] == 0 and abs(J['ni1']) < 0.005:
            inv_t = '发票：这个客户不要发票'
        else:
            tail = (f' 还没开票 {J["ni1"]:,.2f}' if J['ni1'] >= 0.005 else f' 多开了 {-J["ni1"]:,.2f}' if J['ni1'] <= -0.005 else ' 票已开齐')
            inv_t = (f'发票：本期要开票的加工费 {J["needp"]:,.2f}，本期已开票 {J["invd"]:,.2f}；截至 {J["d1"].year}年{J["d1"].month}月'
                     f'{J["d1"].day}日{tail}')
        ck.eq(f'{label} 结算单 发票行', B.v(JS, 'A', 9), inv_t)
        st = ''
        if J['np'] > 0:
            st = f'注意：这段期间有 {J["np"]} 天有吨数没有单价（没算钱），到录入本【加工单价】补上'
        elif not J['b3']:
            st = '（客户空着：先显示加工收入对账的第一个客户，在 B3 下拉选别的）'
        ck.eq(f'{label} 结算单 状态', B.v(JS, 'A', 4), st)
    # ---- 股东权益
    G = ROWS['gq']
    re_m1, npy = V['re_m1'], V['np_y']
    for j, g in enumerate(V['gq']):
        x = G['p0'] + j
        show = bool(g['name'] or g['pct'] or g['paid0'] or g['cur0'] or g['div0'] or g['m1']['paid'] or g['m1']['cur'] or g['m1']['divp']
                    or (g['m1']['decl'] - g['y0']['decl']))
        if not show:
            ck.eq(f'{label} 股东权益 第{j + 1}行空着', B.v(GQ, 'A', x), '')
            continue
        want = dict(A=g['name'] or f'（第{j + 1}行没名字）', B=g['pct'], C=g['sub'] if isnum(g['sub']) else '', D=g['y0']['paid'],
                    E=g['m1']['paid'] - g['y0']['paid'], F=g['m1']['paid'], G=xr(g['sub'] - g['m1']['paid']) if isnum(g['sub']) else '',
                    H=xr(npy * g['pct']), I=xr(re_m1 * g['pct']), J=xr(g['m1']['paid'] + re_m1 * g['pct']),
                    K=xr(g['m1']['decl'] - g['y0']['decl']), L=g['m1']['divp'], M=g['m1']['cur'])
        for colx, v in want.items():
            ck.eq(f'{label} 股东权益 {g["name"]} {colx}', B.v(GQ, colx, x), v)
    tt = G['tt']
    ck.eq(f'{label} 股东权益 合计实缴', B.v(GQ, 'F', tt), sum(g['m1']['paid'] for g in V['gq']))
    ck.eq(f'{label} 股东权益 合计应付股利', B.v(GQ, 'L', tt), sum(g['m1']['divp'] for g in V['gq']))
    b0 = G['b0']
    decl_m1 = sum(r['amt_u'] for r in M.fh if r['date_u'] and r['date_u'] <= m1)
    want = [V['open_re'], rows[0]['net'] + V['ytd']('net'), decl_m1, xr(V['open_re'] + rows[0]['net'] + V['ytd']('net') - decl_m1),
            V['ytd']('net'), sum(r['amt_u'] for r in M.fh if r['date_u'] and V['Y0'] < r['date_u'] <= m1)]
    for k, v in enumerate(want):
        ck.eq(f'{label} 股东权益② 第{k + 1}项', B.v(GQ, 'D', b0 + k), v)
    lst = [r for r in M.fh if r['ok'] and V['Y0'] < r['date_u'] <= m1]
    for n, r in enumerate(lst):
        x = G['l0'] + n
        ck.eq(f'{label} 股东权益③ {r["memo"]} 日期', B.v(GQ, 'A', x), r['date_u'])
        ck.eq(f'{label} 股东权益③ {r["memo"]} 合计', B.v(GQ, 'C', x), r['amt_u'])
        for j in range(1, NG + 1):
            ck.eq(f'{label} 股东权益③ {r["memo"]} 股东{j}', B.v(GQ, CLx(3 + j), x), N(r['sv'][j]))
    ck.eq(f'{label} 股东权益③ 列完了', B.v(GQ, 'A', G['l0'] + len(lst)), '')
    # ---- 固定资产折旧
    lst = [q for q in V['ad'] if q['act']]
    for n, q in enumerate(lst):
        x = 7 + n
        a = q['a']
        want = dict(B=tx(a.get('no')), C=a['name'], D=tx(a.get('cat')), E=a['bd'], F=a['cost'], G=a['years_v'], H=a['md'], I=q['dep_m'],
                    J=q['dep_y'], K=q['acc_m1'], L=(a['cost'] - q['acc_m1']) if q['in_m1'] else 0, M=q['state'],
                    N='管理' if a['line_i'] == 2 else '生产')
        for colx, v in want.items():
            ck.eq(f'{label} 固定资产折旧 {a["name"]} {colx}', B.v(ZJB, colx, x), v)
    ck.eq(f'{label} 固定资产折旧 列完了', B.v(ZJB, 'C', 7 + len(lst)), '')
    for colx, v in dict(F=sum(q['a']['cost_u'] * q['in_m1'] for q in V['ad']), I=sum(q['dep_m'] for q in V['ad']),
                        J=sum(q['dep_y'] for q in V['ad']), K=sum(q['acc_m1'] * q['in_m1'] for q in V['ad'])).items():
        ck.eq(f'{label} 固定资产折旧 合计 {colx}', B.v(ZJB, colx, 6), v)
    # ---- 工资汇总
    W = ROWS['gzh']
    totals = {c: 0 for c in 'BCDEFGHIJ'}
    for m in range(1, 13):
        x = W['m0'] + m - 1
        me = eom(D(Y, m, 1))
        rs = [r for r in M.gz if r['ok'] and r['mu'] == me]
        want = dict(B=len(rs), C=sum(N(r['gross']) for r in rs), D=sum(N(r['soc_p_v']) for r in rs), E=sum(N(r.get('tax')) for r in rs),
                    F=sum(N(r['net']) for r in rs), G=sum(N(r['soc_c_v']) for r in rs),
                    H=sum(r['cost'] for r in M.gz if r['line_i'] == 1 and r['mu'] == me),
                    I=sum(r['cost'] for r in M.gz if r['line_i'] == 2 and r['mu'] == me),
                    J=-sum(r['net'] for r in M.zj if r['ct'] == CT['发工资'] and r['date_u'] and D(Y, m, 1) <= r['date_u'] <= me))
        if me < OPEN:
            want['K'] = want['L'] = ''
        else:
            want['K'] = xr(WAGE0 + sum(N(r['net']) for r in M.gz if r['ok'] and r['mu'] <= me)
                           + sum(r['net'] for r in M.zj if r['ct'] == CT['发工资'] and r['date_u'] and r['date_u'] <= me))
            want['L'] = xr(WH0 + sum(r['wh'] for r in M.gz if r['mu'] and r['mu'] <= me)
                           + sum(r['net'] for r in M.zj if r['ct'] == CT['缴社保个税'] and r['date_u'] and r['date_u'] <= me))
        for colx, v in want.items():
            ck.eq(f'{label} 工资汇总① {m}月 {colx}', B.v(GZH, colx, x), v)
            if colx in totals and m <= MM:
                totals[colx] += v
    for colx, v in totals.items():
        ck.eq(f'{label} 工资汇总① 本年 {colx}', B.v(GZH, colx, W['t1']), v)
    lst = [q for q in V['ed'] if q['act']]
    for n, q in enumerate(lst):
        x = W['l0'] + n
        want = dict(B=q['name'], C=q['post'], D=q['line'], E=q['days_m'], F=q['gross_m'], G=q['socp_m'], H=q['tax_m'], I=q['net_m'],
                    J=q['socc_m'], K=q['gross_y'], L=q['net_y'])
        for colx, v in want.items():
            ck.eq(f'{label} 工资汇总② {q["name"]} {colx}', B.v(GZH, colx, x), v)
    ck.eq(f'{label} 工资汇总② 列完了', B.v(GZH, 'B', W['l0'] + len(lst)), '')
    # ---- 资金汇总
    Z = ROWS['zb']
    for j, a in enumerate(V['zb']):
        x = Z['a0'] + j
        if a is None:
            ck.eq(f'{label} 资金汇总 第{x}行空着', B.v(ZB, 'A', x), '')
            continue
        want = dict(A=a['name'], B=a['type'], C=a['y0'], D=a['m0'], E=a['inc'], F=a['out'], G=a['tin'], H=a['tout'], I=a['m1'],
                    J=a['inc_y'], K=a['out_y'], L=a['no'])
        for colx, v in want.items():
            ck.eq(f'{label} 资金汇总 {a["name"]} {colx}', B.v(ZB, colx, x), v)
    accs = [a for a in V['zb'] if a]
    for colx, k in zip('CDEFGHIJK', ('y0', 'm0', 'inc', 'out', 'tin', 'tout', 'm1', 'inc_y', 'out_y')):
        ck.eq(f'{label} 资金汇总 合计 {colx}', B.v(ZB, colx, Z['at']), sum(a[k] for a in accs))
    for n, c in enumerate(V['cats']):
        x = Z['cat0'] + n
        want = dict(A=c['name'], B=c['type'], C=c['im'], D=c['om'], E=c['iy'], F=c['oy'], G=c['n'])
        for colx, v in want.items():
            ck.eq(f'{label} 资金汇总② {c["name"]} {colx}', B.v(ZB, colx, x), v)
    ck.eq(f'{label} 资金汇总② 列完了', B.v(ZB, 'A', Z['cat0'] + len(V['cats'])), '')
    lst = [w for w in V['wl'] if w['act']]
    for n, w in enumerate(lst):
        x = Z['wl0'] + n
        want = dict(A=w['name'], B=w['type'], C=w['y0'], D=w['dy'], E=w['cy'], F=w['m1'])
        for colx, v in want.items():
            ck.eq(f'{label} 资金汇总③ {w["name"]} {colx}', B.v(ZB, colx, x), v)
    ck.eq(f'{label} 资金汇总③ 列完了', B.v(ZB, 'A', Z['wl0'] + len(lst)), '')
    # ---- 发票汇总
    F = ROWS['fph']
    tot = {c: 0 for c in 'BCDEFGHIJ'}
    for m in range(1, 13):
        x = F['m0'] + m - 1
        a, b = D(Y, m, 1), eom(D(Y, m, 1))
        inm = lambda d_: isdate(d_) and a <= d_ <= b
        xs = [v for v in M.xx if v['use'] and inm(v['date_u'])]
        js_ = [v for v in M.jx if v['use'] and inm(v['date_u'])]
        want = dict(B=sum(1 for v in M.xx if v['first'] and inm(v['date_u'])), C=sum(v['amt'] for v in xs), D=sum(v['tax'] for v in xs),
                    E=sum(v['total'] for v in xs), F=sum(1 for v in M.jx if v['first'] and inm(v['date_u'])), G=sum(v['amt'] for v in js_),
                    H=sum(v['tax'] for v in js_), I=sum(v['total'] for v in js_))
        want['J'] = xr(want['D'] - want['H'])
        for colx, v in want.items():
            ck.eq(f'{label} 发票汇总① {m}月 {colx}', B.v(FPH, colx, x), v)
            if m <= MM:
                tot[colx] += v
    for colx, v in tot.items():
        ck.eq(f'{label} 发票汇总① 本年 {colx}', B.v(FPH, colx, F['mt']), v)
    iny = lambda d_: isdate(d_) and V['y0'] <= d_ <= m1
    for k in range(1, 8):
        x = F['b0'] + k - 1
        xs = [v for v in M.xx if v['use'] and v['rb'] == k and iny(v['date_u'])]
        js_ = [v for v in M.jx if v['use'] and v['rb'] == k and iny(v['date_u'])]
        want = dict(B=sum(1 for v in M.xx if v['first'] and v['rb'] == k and iny(v['date_u'])), C=sum(v['amt'] for v in xs),
                    D=sum(v['tax'] for v in xs), E=sum(v['total'] for v in xs),
                    F=sum(1 for v in M.jx if v['first'] and v['rb'] == k and iny(v['date_u'])), G=sum(v['amt'] for v in js_),
                    H=sum(v['tax'] for v in js_), I=sum(v['total'] for v in js_))
        for colx, v in want.items():
            ck.eq(f'{label} 发票汇总② 税率{k} {colx}', B.v(FPH, colx, x), v)
    for k_, key_, verb in ((0, 'kd', '开'), (1, 'gyd', '收')):
        lst = [q for q in V[key_] if q['act_i']]
        x0 = F['sec'][k_]['list0']
        for n, q in enumerate(lst):
            x = x0 + n
            n1 = q['ni_m1']
            stt = f'已{verb}齐' if abs(n1) < 0.005 else (f'还要{verb} {n1:,.2f}' if n1 > 0 else f'多{verb}了 {-n1:,.2f}')
            want = dict(B=q['name'], C=q['ni_y0'], D=q['need_y'], E=q['inv_y'], F=q['ni_m1'], G=stt)
            for colx, v in want.items():
                ck.eq(f'{label} 发票汇总{"③" if k_ == 0 else "④"} {q["name"]} {colx}', B.v(FPH, colx, x), v)
        ck.eq(f'{label} 发票汇总{"③" if k_ == 0 else "④"} 列完了', B.v(FPH, 'B', x0 + len(lst)), '')
    # ---- 首页
    hl = ROWS['home_left']
    yt = V['ytd']
    vals = [(rows[MM]['out'], yt('out')), (rows[MM]['feed'], yt('feed')), (rows[MM]['rev'], yt('rev')), (rows[MM]['sales'], yt('sales')),
            (rows[MM]['cogs'], yt('cogs')), (rows[MM]['gross'], yt('gross')), (rows[MM]['per'], yt('per')), (rows[MM]['net'], yt('net')),
            ((rows[MM]['cogs'] / rows[MM]['out']) if rows[MM]['out'] else '', (yt('cogs') / yt('out')) if yt('out') else ''),
            (rows[MM]['recv'], yt('recv')), (rows[MM]['paid'], yt('paid'))]
    for k, (a, b) in enumerate(vals):
        ck.eq(f'{label} 首页① 第{k + 1}项 本月', B.v(HOME, 'B', hl + k), a)
        ck.eq(f'{label} 首页① 第{k + 1}项 本年', B.v(HOME, 'C', hl + k), b)
    bs = V['bs']['B']
    right = [bs['ar'], sum(q['u0'] for q in V['kd']), bs['adv'], bs['ap'], sum(q['u0'] for q in V['gyd']), sum(a['m1'] for a in accs),
             bs['stock'], bs['NBV'], bs['wage'], bs['divp'], bs['re'], 0]
    for k, v in enumerate(right):
        ck.eq(f'{label} 首页② 第{k + 1}项', B.v(HOME, 'G', ROWS['home_right'] + k), v)
    for j, g in enumerate(V['gq']):
        x = ROWS['home_gq'] + j
        show = bool(g['name'] or g['pct'] or g['paid0'] or g['cur0'] or g['div0'] or g['m1']['paid'] or g['m1']['cur'] or g['m1']['divp']
                    or (g['m1']['decl'] - g['y0']['decl']))
        ck.eq(f'{label} 首页③ 第{j + 1}行 名称', B.v(HOME, 'A', x), (g['name'] or f'（第{j + 1}行没名字）') if show else '')
        if show:
            ck.eq(f'{label} 首页③ 第{j + 1}行 比例', B.v(HOME, 'B', x), g['pct'])
            ck.eq(f'{label} 首页③ 第{j + 1}行 实缴', B.v(HOME, 'C', x), g['m1']['paid'])
            ck.eq(f'{label} 首页③ 第{j + 1}行 应享', B.v(HOME, 'D', x), xr(V['re_m1'] * g['pct']))
    for k, (lab, sh, cl, r0, r1) in enumerate(report102a.ENTRY_TIPS):
        tips = [B.v(sh, cl, r) for r in range(r0, r1 + 1)]
        ck.eq(f'{label} 首页④ {lab} 红字', B.v(HOME, 'G', ROWS['home_tips'] + k), sum(1 for t in tips if red(t)))
        ck.eq(f'{label} 首页④ {lab} 注意', B.v(HOME, 'H', ROWS['home_tips'] + k), sum(1 for t in tips if tx(t).startswith('注意')))
    for j, a in enumerate(V['zb']):
        ck.eq(f'{label} 首页⑤ 第{j + 1}个账户', B.v(HOME, 'B', ROWS['home_acc'] + j), a['m1'] if a else '')


# ============================================================================= run
def main():
    global CLEAN
    recalc, outdir = sys.argv[1], sys.argv[2]
    CLEAN = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        def fr(wb):
            wb[HOME]['B4'], wb[HOME]['D4'] = None, None
        info = build102a.main(outdir, recalc, fill=fill)
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return
    M = Model2()
    ck = Check()
    if '--reuse' not in sys.argv:
        for k, view in enumerate(VIEWS):
            path = os.path.join(outdir, f'test102a_v{k + 1}.xlsx')
            info = build102a.recalc_merged(path, recalc, fill, fill_report_for(view))
            print(view[0], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
            ck.eq(f'{view[0]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report102a.build_report(wb, ext=False)              # ROWS
    sheets = ENTRY_SHEETS[:-1] + [HOME, LR, ZCB, SCT, CB, DZ, JS, YF, GQ, ZJB, GZH, ZB, FPH]
    for k, view in enumerate(VIEWS):
        B = Book(grab(os.path.join(outdir, f'test102a_v{k + 1}.xlsx'), sheets))
        if k == 0:
            check_entry(M, B, ck)
        V = M.view(view[1], view[2], view[3])
        check_view(M, V, B, ck, view[0])
    ck.report('A102 A公司 test')
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
