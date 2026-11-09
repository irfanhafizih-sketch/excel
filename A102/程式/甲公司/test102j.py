"""Synthetic test of A102 甲公司 (原石采购 → 委托加工 → 销售砂石): 开账 2025-10-01, half a year of made-up books.
Two processors (A公司 with 原石, B加工厂 with 石灰岩原石), three mines (专票 13%, 普票 3% 矿场包运, 无票), a haulier (专票 9%) and a
driver (个人，无票); opening stock and balances; purchases by the truck (several a day → one movement), a deduction, a return, a
bought-in 成品, rows with no price; weekly processing batches (price table by input and by output spec, a fee typed over, outputs
only, a high loss); sales by the truck (自提 and 送到 with freight, a discount, a return, 原石 sold as it is, prices and rates typed
over); stock counts; the cash book (receipts, payments, refunds, expenses, VAT, 股东, a loan, deposits, transfers, a private
card); 费用登记 (cost and income); the 电子税务局 invoice exports pasted as they are (title row, 基础信息 and 明细, pasted twice,
作废, 红字, before 开账, a buyer that is not us, names that do not match, one picked by hand); plus rows typed wrong.
Every auto column and tip of the entry book and every report figure are compared with an independent Python model, for three looks
of the 首页: 2025-12 本月, 2026-03 本年, 2026-02 本月 (with different parties / processors / dates on the two statements).
usage: test102j.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test102j.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import calendar
import datetime as dt
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci
from layout102j import *
from presets102j import ACCOUNTS as PRE_ACC, CATS as PRE_CATS, PZS as PRE_PZ
import report102j
import stmt102j
import ledger102j
from rbase102j import (ROWS, HOME, LR, ZC, YJ, CJ, JD, XH, YS, YF, DZ, ZB, FH, LS, NL, N_DW, N_PZ, N_ACC, N_CAT, N_YD as _NYD, OFF_XS)
import build102j

D = dt.date
DAY = dt.timedelta(days=1)
OPEN = D(2025, 10, 1)
CLEAN = False
TITLE = '示范砂石（假资料）'
FULL = '示范砂石贸易有限公司'


# ============================================================================= helpers
def xr(x, n=2):
    """Excel ROUND (half away from zero)"""
    if x < 0:
        return -xr(-x, n)
    return float(Decimal(repr(x)).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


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


def first_pos(lst, v):
    for i, x in enumerate(lst, 1):
        if x == v and v != '':
            return i
    return 0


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
    s = tx(v).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-').split(' ')[0]
    try:
        y, m, d = (int(x) for x in s.split('-'))
        return D(y, m, d)
    except ValueError:
        return ''


def kind_code(v, default):
    t = tx(v)
    if t == '':
        return default
    return {'专票': 1, '普票': 2, '无票': 3, '不开票': 3}.get(t, 0)


def tax_of(amt, rate):
    return xr(amt / (1 + rate) * rate) if rate and amt else 0


# ============================================================================= the made-up books
SETTINGS = dict(name=TITLE, full=FULL, open=OPEN, tax='一般计税', srate=None, term=1, cap0=300000, tax0=3000, loss=0.06,
                contact='王会计', phone='138-0000-0000', bank='示范砂石贸易有限公司 农行示范支行 6228 0000 0000 1234')
ACC_OPEN = {'基本户': 200000, '一般户': 50000, '现金': 5000, '微信': 2000}
ACC_NO = {'基本户': '6228 0000 0000 1234', '一般户': '6217 0000 0000 5678'}

PARTIES = [  # name, type, full, kind, rate, term, open_r, open_p, open_o, inv0, contact, phone, note
    ('A公司', '加工厂', '示范A加工有限公司', '专票', 0.13, None, None, 30000, None, None, '李厂长', '139-1111-0001', '开账时欠加工费 30,000'),
    ('B加工厂', '加工厂', '示范B建材加工厂', '专票', 0.13, 2, None, None, None, None, None, None, None),
    ('青山矿场', '矿场', '青山矿业有限公司', '专票', 0.13, 1, None, 40000, None, 40000, '赵经理', None, None),
    ('石岭矿业', '矿场', None, '普票', 0.03, None, None, None, None, None, None, None, '矿场包运'),
    ('小河矿', '矿场', None, '无票', None, None, None, None, None, None, None, None, None),
    ('顺达车队', '运输', '顺达运输有限公司', '专票', None, None, None, 6000, None, 6000, None, None, None),
    ('张师傅', '个人', None, None, None, None, None, None, None, None, None, None, '自己的车拉货'),
    ('宏达建筑', '客户', '宏达建筑工程有限公司', '专票', None, 1, 80000, None, None, 80000, '孙工', '137-2222-0002', None),
    ('城建三公司', '客户', '城建第三工程有限公司', None, None, 2, None, None, None, None, None, None, None),
    ('李老板', '客户', None, '不开票', None, 0, 3000, None, None, None, None, None, '个人买砂'),
    ('路桥公司', '客户', '某市路桥建设有限公司', '普票', None, None, None, None, None, None, None, None, None),
    ('新港搅拌站', '客户', '新港商品混凝土有限公司', '专票', None, 1, None, 10000, None, None, None, None, '开账时预付了 10,000'),
    ('五金店', '其他供应商', None, '无票', None, None, None, None, None, None, None, None, None),
    ('王总', '个人', None, None, None, None, None, None, -20000, None, None, None, '开账时借给公司 20,000'),
    ('老客户', '客户', None, None, None, None, None, None, None, None, None, None, '没有往来'),
]
PZ_TEST = [  # name, cat, w, price, ref, note
    ('原石', '原石', None, 55, 32, None),
    ('机制砂', '成品', 1.2, 95, 45, None),
    ('瓜米石（0.5-1）', '成品', None, 85, None, None),
    ('石子（1-2）', '成品', None, 80, None, None),
    ('石子（1-3）', '成品', None, 78, None, None),
    ('石子（2-4）', '成品', 0.9, 75, 50, None),
    ('石粉', '成品', 0.5, 40, None, None),
    ('石灰岩原石', '原石', None, None, None, 'B加工厂用的'),
]
QK_ROWS = [  # yard, pz, qty, amt
    ('A公司', '原石', 2000, 60000), (None, '机制砂', 300, 13500), ('A公司', '石粉', 100, 1500), ('B加工厂', '石灰岩原石', 500, 17500),
    ('A公司', '瓜米石（0.5-1）', 50, 2250), ('A公司', '石子（1-3）', 60, 2700),
]
JJ_ROWS = [  # date, yard, mode, pz, price
    (D(2025, 9, 1), 'A公司', '按投料', None, 12), (D(2026, 1, 1), None, '按投料', None, 13), (D(2025, 10, 1), 'A公司', '按产出', '机制砂', 3),
    (D(2025, 10, 1), 'B加工厂', '按产出', None, 15), (D(2025, 12, 1), 'B加工厂', '按投料', '石灰岩原石', 2),
]
JJ_BAD = [(D(2026, 1, 1), 'A公司', '按产出', '原石', 5, '按产出的品种要选成品规格'), (D(2026, 1, 2), 'A公司', '论车', None, 5, '计费方式只选')]


def daterange(a, b, step):
    d = a
    while d <= b:
        yield d
        d += dt.timedelta(days=step)


def cg_rows():
    out = []
    for k, d in enumerate(daterange(D(2025, 10, 3), D(2026, 3, 28), 7)):
        for t in range(4):
            out.append(dict(date=d, sup='青山矿场', truck=f'晋A{1000 + t}', no=f'QS{k:03d}{t}', qty=32 + t * 0.5, price=35 if d < D(2026, 1, 1) else 36,
                            fsup='顺达车队', fprice=8))
    for k, d in enumerate(daterange(D(2025, 10, 6), D(2026, 3, 28), 10)):
        for t in range(2):
            out.append(dict(date=d, sup='石岭矿业', qty=30 + t, price=33, fprice=5, no=f'SL{k:02d}{t}'))
    for k, d in enumerate(daterange(D(2025, 10, 9), D(2026, 3, 28), 15)):
        out.append(dict(date=d, sup='小河矿', qty=28, price=30, fsup='张师傅', fprice=6))
    out += [
        dict(date=D(2025, 11, 20), sup='青山矿场', qty=31, hint='注意：没有金额'),
        dict(date=D(2025, 11, 25), sup='青山矿场', amt=-500, note='磅差扣款'),
        dict(date=D(2025, 12, 12), sup='石岭矿业', pz='机制砂', qty=50, price=70, hint='（外购的成品'),
        dict(date=D(2025, 12, 15), sup='青山矿场', pz='石灰岩原石', yard='B加工厂', qty=120, price=34, fsup='顺达车队', fprice=10),
        dict(date=D(2026, 1, 20), sup='青山矿场', pz='石灰岩原石', yard='B加工厂', qty=100, price=35, kind='普票', fsup='张师傅', famt=900),
        dict(date=D(2025, 9, 28), sup='青山矿场', qty=30, price=35, hint='（开账以前'),
        dict(date=D(2026, 2, 3), sup='石岭矿业', qty=-2, price=33, hint='（吨数是负数'),
        dict(date=D(2026, 2, 10), sup='青山矿场', qty=33, price=36, amt=1200, hint='注意：金额≠吨数×单价'),
    ]
    out.sort(key=lambda r_: (r_['date'], r_.get('sup', '')))
    return out


CG_BAD = [dict(date=D(2026, 1, 5), sup='不认识的矿', qty=30, price=30, hint='矿场／供应商不在【往来单位】'),
          dict(date=D(2026, 1, 6), sup='青山矿场', qty='三十吨', price=30, hint='吨数要填数字'),
          dict(date=D(2026, 1, 7), sup='青山矿场', qty=30, price=30, fsup='不认识的车队', fprice=5, hint='运费付给谁不在【往来单位】'),
          dict(date=D(2026, 1, 8), sup='青山矿场', qty=30, price=30, yard='宏达建筑', hint='送到的加工厂不在【往来单位】，或者类型不是加工厂'),
          dict(date=D(2026, 1, 9), sup='宏达建筑', qty=30, price=30, hint='注意：供应商是客户类型的单位')]

JG_STD = [('机制砂', 95), ('瓜米石（0.5-1）', 30), ('石子（1-2）', 40), ('石子（1-3）', 45), ('石粉', 20)]


def jg_rows():
    out = []
    for k, d in enumerate(daterange(D(2025, 10, 5), D(2026, 3, 29), 7)):
        qin = 240 + 5 * (k % 3)
        outs = [(p, q + (k % 3)) for p, q in JG_STD]
        out.append(dict(date=d, no=f'A{k + 1:03d}', qin=qin, outs=outs))
    for k, d in enumerate(daterange(D(2025, 10, 20), D(2026, 3, 20), 30)):
        out.append(dict(date=d, yard='B加工厂', raw='石灰岩原石', no=f'B{k + 1:02d}', qin=100, outs=[('石子（2-4）', 60), ('石粉', 36)]))
    out += [
        dict(date=D(2025, 11, 16), no='A-X1', qin=150, outs=[('机制砂', 80), ('石粉', 65)], fee=2000, hint='注意：加工费跟按加工价格算的不一样'),
        dict(date=D(2025, 12, 21), no='A-X2', outs=[('石子（1-2）', 30)], hint='注意：没填投料'),
        dict(date=D(2026, 2, 22), no='A-X3', qin=100, outs=[('机制砂', 50), ('石粉', 30)], hint='注意：损耗率超过'),
    ]
    out.sort(key=lambda r_: r_['date'])
    return out


JG_BAD = [dict(date=D(2026, 3, 2), no='BAD1', qin=50, hint='没填产出'),
          dict(date=D(2026, 3, 3), no='BAD2', qin=50, outs=[('原石', 45)], hint='产出要选成品规格'),
          dict(date=D(2026, 3, 4), no='BAD3', raw='机制砂', qin=50, outs=[('石粉', 45)], hint='投料要选原石'),
          dict(date=D(2026, 3, 5), no='BAD4', yard='不认识的厂', qin=50, outs=[('石粉', 45)], hint='加工厂不在【往来单位】')]


def xs_rows():
    out = []
    for k, d in enumerate(daterange(D(2025, 10, 4), D(2026, 3, 30), 2)):
        c = k % 5
        if c == 0:
            for t, q in enumerate((35, 34.5, 36)):
                out.append(dict(date=d, cus='宏达建筑', pz='机制砂', qty=q, deliv='送到', fsup='顺达车队', fprice=10, truck=f'晋A200{t + 1}'))
        elif c == 1:
            out.append(dict(date=d, cus='城建三公司', pz='石子（1-2）', qty=33, truck='晋B3001'))
            out.append(dict(date=d, cus='城建三公司', pz='石子（1-3）', qty=30, truck='晋B3002'))
            out.append(dict(date=d, cus='城建三公司', pz='瓜米石（0.5-1）', qty=20, truck='晋B3001'))
        elif c == 2:
            out.append(dict(date=d, cus='李老板', pz='瓜米石（0.5-1）', qty=18, truck='个人车'))
        elif c == 3:
            out.append(dict(date=d, cus='路桥公司', pz='石子（1-3）', qty=30, deliv='送到', fsup='张师傅', fprice=8))
            out.append(dict(date=d, cus='路桥公司', pz='石粉', qty=20, price=28))
        else:
            out.append(dict(date=d, cus='新港搅拌站', pz='机制砂', qty=36, price=96, deliv='送到', fsup='顺达车队', famt=380))
    for k, d in enumerate(daterange(D(2025, 11, 2), D(2026, 3, 30), 20)):
        out.append(dict(date=d, cus='城建三公司', pz='石子（2-4）', yard='B加工厂', qty=40, truck='晋B3003'))
        out.append(dict(date=d, cus='城建三公司', pz='石粉', yard='B加工厂', qty=20))
    out += [
        dict(date=D(2025, 12, 20), cus='宏达建筑', pz='机制砂', amt=-300, note='抹零'),
        dict(date=D(2026, 1, 15), cus='李老板', pz='瓜米石（0.5-1）', qty=-5, hint='（吨数是负数'),
        dict(date=D(2026, 1, 18), cus='李老板', pz='原石', qty=20, price=45),
        dict(date=D(2026, 2, 6), cus='宏达建筑', pz='石子（1-2）', qty=30, kind='普票', rate=0.03),
        dict(date=D(2025, 9, 25), cus='宏达建筑', pz='机制砂', qty=30, hint='（开账以前'),
        dict(date=D(2026, 3, 12), cus='路桥公司', pz='机制砂', qty=30, deliv='送到', hint='注意：送到的没填运费'),
    ]
    out.sort(key=lambda r_: r_['date'])
    return out


XS_BAD = [dict(date=D(2026, 3, 1), cus='宏达建筑公司', pz='机制砂', qty=30, hint='客户不在【往来单位】'),
          dict(date=D(2026, 3, 2), cus='宏达建筑', qty=30, price=70, hint='没填品种'),
          dict(date=D(2026, 3, 3), cus='宏达建筑', pz='机制砂', qty=30, famt=200, hint='有运费要填运费付给谁'),
          dict(date=D(2026, 3, 4), cus='宏达建筑', pz='机制砂', qty=30, deliv='上门', hint='交货方式只选'),
          dict(date=D(2026, 3, 6), cus='宏达建筑', pz='石子（2-4）', qty=30, hint=None, neg=True),
          dict(date=D(2026, 3, 7), cus='青山矿场', pz='机制砂', qty=10, hint='注意：客户在【往来单位】的类型不是客户')]


def z(date, memo, inc=None, out=None, acct=None, unit=None, peer=None, hint=None, **kw):
    r_ = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, unit=unit, peer=peer, hint=hint)
    r_.update(kw)
    return r_


def zj_rows():
    out = [z(D(2025, 9, 29), '开账前的', 2000, unit='宏达建筑', hint='（开账以前')]
    months = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
    for y, m in months:
        e = D(y, m, calendar.monthrange(y, m)[1])
        out += [z(D(y, m, 10), f'{m}月收宏达', 28000 + m * 100, unit='宏达建筑'),
                z(D(y, m, 12), f'{m}月收城建', 25000, acct='一般户', unit='城建三公司'),
                z(D(y, m, 14), f'{m}月收李老板', 4000, acct='微信', unit='李老板'),
                z(D(y, m, 16), f'{m}月收路桥', 9000, unit='路桥公司'),
                z(D(y, m, 18), f'{m}月收新港', 10000, unit='新港搅拌站'),
                z(D(y, m, 8), f'付青山 {m}月', out=18000, unit='青山矿场'),
                z(D(y, m, 9), f'付石岭 {m}月', out=6500, unit='石岭矿业'),
                z(D(y, m, 20), f'付小河', out=1500, acct='现金', unit='小河矿'),
                z(D(y, m, 21), f'付加工费 {m}月', out=13000, unit='A公司'),
                z(D(y, m, 22), f'付车队运费', out=8000, unit='顺达车队'),
                z(D(y, m, 23), f'付张师傅', out=1000, acct='现金', unit='张师傅'),
                z(e, f'{m}月工资', out=8000, cat='工资社保'),
                z(D(y, m, 5), f'{m}月房租', out=2000, cat='房租水电'),
                z(D(y, m, 15), f'交{m - 1 if m > 1 else 12}月增值税', out=4500 + m * 10, cat='交增值税'),
                z(D(y, m, 15), '附加税', out=420, cat='附加税印花税'),
                z(D(y, m, 25), '手续费', out=35, cat='银行手续费'),
                z(D(y, m, 2), '取现', out=4000, peer='现金')]
    out += [
        z(D(2025, 10, 28), '招待', out=1800, acct='老板私户', cat='业务招待'),
        z(D(2025, 11, 1), '股东投入', 100000, cat='股东投入'),
        z(D(2025, 11, 3), '加油', out=600, acct='现金', cat='车辆油费'),
        z(D(2025, 12, 5), '王总借款', 50000, unit='王总', cat='借款往来'),
        z(D(2025, 12, 8), '付B加工厂', out=8000, unit='B加工厂'),
        z(D(2025, 12, 28), '退宏达多收的', out=1000, unit='宏达建筑', hint='（退给客户的钱'),
        z(D(2026, 1, 9), '石岭退款', 500, unit='石岭矿业', hint='（供应商退回来的钱'),
        z(D(2026, 1, 11), '交城建投标保证金', out=5000, unit='城建三公司', cat='押金保证金'),
        z(D(2026, 1, 21), '利息', 85, cat='利息收入'),
        z(D(2026, 2, 5), '私户转公户', out=20000, acct='老板私户', peer='基本户'),
        z(D(2026, 2, 25), '付五金店', out=300, acct='现金', unit='五金店'),
        z(D(2026, 3, 5), '还王总', out=20000, unit='王总', cat='借款往来'),
        z(D(2026, 3, 18), '交所得税', out=6000, cat='所得税'),
        z(D(2026, 3, 19), '付B加工厂', out=10000, acct='一般户', unit='B加工厂'),
        z(D(2026, 3, 26), '罚款', out=200, cat='罚款滞纳金'),
        z(D(2026, 3, 27), '卖废铁', 650, acct='现金', cat='其他收入'),
    ]
    out.sort(key=lambda r_: r_['date'])
    return out


ZJ_BAD = [z(D(2026, 3, 10), '收付都填了', 100, 100, unit='宏达建筑', hint='一行只填收入或支出一边'),
          z(D(2026, 3, 11), '没分类', out=50, hint='收支类别没选'),
          z(D(2026, 3, 12), '单位写错', 100, unit='宏达建筑公司', hint='往来单位不在【往来单位】表'),
          z(D(2026, 3, 13), '转给自己', out=100, acct='现金', peer='现金', hint='对方账户不对'),
          z(D(2026, 3, 14), '收付货款没单位', 300, cat='收客户货款', hint='收付货款要填往来单位'),
          z('2026年3月15日', '日期写成字', 100, unit='宏达建筑', hint='日期不对'),
          z(D(2026, 3, 16), '类别写错', out=80, cat='吃饭', hint='收支类别不在')]

FY_ROWS = []
for _y, _m in ((2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)):
    FY_ROWS.append(dict(date=D(_y, _m, calendar.monthrange(_y, _m)[1]), unit='A公司', cat='场地费', memo=f'{_m}月堆场场地费', amt=2000))
FY_ROWS += [dict(date=D(2025, 12, 31), unit='顺达车队', cat='其他费用', memo='车队杂费', amt=500, kind='普票'),
            dict(date=D(2026, 2, 25), unit='五金店', cat='其他费用', memo='五金配件', amt=300),
            dict(date=D(2026, 1, 31), unit='A公司', cat='其他收入', memo='电费返还', amt=400, hint='（收入类'),
            dict(date=D(2025, 9, 30), unit='A公司', cat='场地费', amt=2000, hint='（开账以前')]
FY_BAD = [dict(date=D(2026, 3, 1), unit='A公司', cat='付供应商货款', amt=100, hint='收支类别要选费用或收入类'),
          dict(date=D(2026, 3, 2), unit='不认识的', cat='场地费', amt=100, hint='往来单位不在【往来单位】表')]

PD_ROWS = [dict(date=D(2025, 12, 31), yard='A公司', pz='原石', qty=1300),
           dict(date=D(2026, 2, 28), pz='机制砂', qty=900),
           dict(date=D(2026, 3, 31), yard='B加工厂', pz='石粉', qty=150)]
PD_BAD = [dict(date=D(2026, 3, 31), pz='不认识的', qty=10, hint='品种不在【品种】表'),
          dict(date=D(2026, 3, 30), pz='原石', qty=-5, hint='实盘数量不能是负数')]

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


US = FULL
XX_ROWS = [
    inv(['全量发票查询（开具发票）导出']),
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '26310000000000000101', US, '宏达建筑工程有限公司', '2025-10-31 10:12:00', 70796.46, 9203.54)),
    inv(b_row(2, '26310000000000000102', US, '宏达建筑工程有限公司', '2025-11-30 09:00:00', 61946.90, 8053.10)),
    inv(b_row(3, '26310000000000000103', US, '城建第三工程有限公司', '2025-12-15 15:30:00', 88495.58, 11504.42)),
    inv(b_row(4, '26310000000000000104', US, '某市路桥建设有限公司', '2026-01-06 11:00:00', 26548.67, 3451.33, PP)),
    inv(b_row(5, '26310000000000000105', US, '宏达建筑工程有限公司', '2026-01-15 11:00:00', 1000, 130, PP, '已作废'), hint='（作废的票'),
    inv(b_row(6, '26310000000000000106', US, '宏达建筑工程有限公司', '2026-03-01 08:30:00', -265.49, -34.51)),
    inv(b_row(7, '26310000000000000107', US, '宏达建筑工程有限公司', '2025-09-15 08:30:00', 8849.56, 1150.44), hint='（开账以前开的票'),
    inv(b_row(8, '26310000000000000108', US, '新港商品混凝土公司', '2026-02-12 14:00:00', 30973.45, 4026.55), pick='新港搅拌站'),
    inv(b_row(9, '26310000000000000109', US, '新港商品混凝土有限公司', '2026-03-10 10:00:00', 61946.90, 8053.10)),
    inv(b_row(10, '26310000000000000110', '示范砂石（另一家）', '城建第三工程有限公司', '2026-02-14 10:00:00', 17699.12, 2300.88),
        hint='注意：销方名称不是【基础资料】的公司全称'),
    inv(b_row(11, '26310000000000000102', US, '宏达建筑工程有限公司', '2025-11-30 09:00:00', 61946.90, 8053.10), hint='（重复贴的'),
]
XX_DETAIL = [
    inv([None]),
    inv(['发票明细导出']),
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26310000000000000101', US, '宏达建筑工程有限公司', '2025-10-31 10:12:00', '*非金属矿物制品*机制砂', 70796.46, '13%', 9203.54),
        hint='（这张票的基础信息已经贴了'),
    inv(d_row(2, '26310000000000000111', US, '城建第三工程有限公司', '2026-02-05 09:00:00', '*非金属矿物制品*石子', 26548.67, '13%', 3451.33)),
    inv(d_row(3, '26310000000000000111', US, '城建第三工程有限公司', '2026-02-05 09:00:00', '*非金属矿物制品*石粉', 8849.56, '13%', 1150.44)),
    inv(d_row(4, '26310000000000000111', US, '城建第三工程有限公司', '2026-02-05 09:00:00', '*非金属矿物制品*石子', 26548.67, '13%', 3451.33),
        hint='（重复贴的'),
    inv(d_row(5, '26310000000000000112', US, '李老板', '2026-03-03 09:00:00', '*非金属矿物制品*瓜米石', 990.10, '1%', 9.90, PP),
        hint='注意：对上的单位不是客户', pick='五金店'),
]
XX_BAD = [inv(b_row(12, '26310000000000000113', US, '某某不认识的单位', '2026-02-20 10:00:00', 943.4, 56.6, PP), hint='购方名称对不上往来单位')]
JX_ROWS = [
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '26440000000000000201', '青山矿业有限公司', US, '2025-10-31 10:00:00', 30973.45, 4026.55)),
    inv(b_row(2, '26440000000000000202', '青山矿业有限公司', US, '2025-12-31 10:00:00', 61946.90, 8053.10)),
    inv(b_row(3, '26440000000000000203', '某县石岭矿业有限公司', US, '2025-11-20 10:00:00', 19417.48, 582.52, PP)),
    inv(b_row(4, '26440000000000000204', '示范A加工有限公司', US, '2025-12-25 10:00:00', 26548.67, 3451.33)),
    inv(b_row(5, '26440000000000000205', '顺达运输有限公司', US, '2026-01-31 10:00:00', 18348.62, 1651.38)),
    inv(b_row(6, '26440000000000000206', '示范B建材加工厂', US, '2026-03-20 10:00:00', 4424.78, 575.22)),
]
JX_DETAIL = [
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26440000000000000207', '示范A加工有限公司', US, '2026-02-28 10:00:00', '*加工劳务*加工费', 17699.12, '13%', 2300.88)),
    inv(d_row(2, '26440000000000000201', '青山矿业有限公司', US, '2025-10-31 10:00:00', '*非金属矿*原石', 30973.45, '13%', 4026.55),
        hint='（这张票的基础信息已经贴了'),
]
JX_BAD = [inv(b_row(7, '26440000000000000208', '不认识的公司', US, '2026-02-01 10:00:00', 100, 13), hint='销方名称对不上往来单位')]


def data():
    bad = lambda lst: [] if CLEAN else lst
    return dict(cg=cg_rows() + bad(CG_BAD), jg=jg_rows() + bad(JG_BAD), xs=xs_rows() + bad(XS_BAD), zj=zj_rows() + bad(ZJ_BAD),
                fy=FY_ROWS + bad(FY_BAD), pd=PD_ROWS + bad(PD_BAD), jj=JJ_ROWS + bad(JJ_BAD),
                xx=XX_ROWS + bad(XX_BAD) + XX_DETAIL, jx=JX_ROWS + bad(JX_BAD) + JX_DETAIL)


# ============================================================================= write them into the entry book
def fill(wb, st=None):
    d = data()
    jc = wb[JC]
    for k, v in (st or SETTINGS).items():
        jc[f'B{SET[k]}'] = v
    for i, a in enumerate(PRE_ACC):
        jc[f'{ACCc["open"]}{ACC0 + i}'] = ACC_OPEN.get(a[0])
        jc[f'{ACCc["no"]}{ACC0 + i}'] = ACC_NO.get(a[0])
    ws = wb[DW]
    for i, p in enumerate(PARTIES):
        for k, v in zip(DW_INPUT, p):
            ws[f'{DWc[k]}{R0 + i}'] = v
    ws = wb[PZ]
    for i, p in enumerate(PZ_TEST):
        for k, v in zip(PZ_INPUT, p):
            ws[f'{PZc[k]}{R0 + i}'] = v
    for i, (y, p, q, a) in enumerate(QK_ROWS):
        for k, v in zip(('yard', 'pz', 'qty', 'amt'), (y, p, q, a)):
            ws[f'{QKc[k]}{QK0 + i}'] = v
    ws = wb[JJ]
    for i, row in enumerate(d['jj']):
        for k, v in zip(('date', 'yard', 'mode', 'pz', 'price'), row[:5]):
            ws[f'{JJc[k]}{R0 + i}'] = v

    def put(sh, C, rows, keys):
        ws_ = wb[sh]
        for i, r_ in enumerate(rows):
            for k in keys:
                if k in r_:
                    ws_[f'{C[k]}{R0 + i}'] = r_[k]
    put(CG, CGc, d['cg'], CG_INPUT + CG_CALC)
    put(XS, XSc, d['xs'], XS_INPUT + XS_CALC)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ZJ_CALC)
    put(FY, FYc, d['fy'], FY_INPUT + FY_CALC)
    put(PD, PDc, d['pd'], PD_INPUT)
    ws = wb[JG]
    for i, r_ in enumerate(d['jg']):
        x = R0 + i
        for k in ('date', 'yard', 'no', 'raw', 'qin', 'fee', 'kind', 'note'):
            if k in r_:
                ws[f'{JGc[k]}{x}'] = r_[k]
        for j, (p, q) in enumerate(r_.get('outs', []), 1):
            ws[f'{JGc[f"p{j}"]}{x}'] = p
            ws[f'{JGc[f"q{j}"]}{x}'] = q
    for sh, rows in ((XX, d['xx']), (JX, d['jx'])):
        ws = wb[sh]
        for i, r_ in enumerate(rows):
            x = R0 + i
            for j, v in enumerate(r_['cells']):
                ws.cell(x, 1 + j, v)
            if r_['pick']:
                ws[f'{FPc["pick"]}{x}'] = r_['pick']


VIEWS = [('2025年12月', 2025, 12, None, dict(dz=(None, None, None), jd=(None, None, None))),
         ('2026年1～3月', 2026, 3, '本年', dict(dz=('青山矿场', D(2026, 1, 1), D(2026, 3, 31)), jd=('B加工厂', D(2025, 10, 1), D(2026, 3, 31)))),
         ('2026年2月', 2026, 2, None, dict(dz=('顺达车队', None, None), jd=('A公司', D(2026, 2, 1), D(2026, 2, 28)))),
         ('简易计税 2026年1～3月', 2026, 3, '本年', dict(dz=('A公司', D(2025, 10, 1), D(2026, 3, 31)), jd=(None, None, None)),
          dict(tax='简易计税', srate='3%'))]


def view_settings(view):
    return dict(SETTINGS, **(view[5] if len(view) > 5 else {}))


def fill_for(view):
    return lambda wb: fill(wb, view_settings(view))


def fill_report_for(view):
    def f(wb):
        ws = wb[HOME]
        ws['B4'], ws['D4'], ws['F4'] = view[1], view[2], view[3]
        for sh, key in ((DZ, 'dz'), (JD, 'jd')):
            a, b, c = view[4][key]
            wb[sh]['B3'], wb[sh]['E3'], wb[sh]['G3'] = a, b, c
    return f


# ============================================================================= the model: entry book
MODE_CODE = {'一般计税': 1, '简易计税': 2, '小规模': 3}


class Model:
    def __init__(self, st=None):
        self.d = data()
        st = self.st = st or SETTINGS
        self.mode = MODE_CODE.get(tx(st['tax']), 1)
        r_ = rate_of(st.get('srate'))
        self.srate = r_ if isnum(r_) else {1: 0.13, 2: 0.03, 3: 0.01}[self.mode]
        self.ded_ok = 1 if self.mode == 1 else 0
        self.term0 = st['term'] if isnum(st.get('term')) else 1
        self.lossw = st['loss'] if isnum(st.get('loss')) else 0.05
        self.acc = [a[0] for a in PRE_ACC] + [None] * (N_ACC - len(PRE_ACC))
        self.acc_type = [a[1] for a in PRE_ACC] + [None] * (N_ACC - len(PRE_ACC))
        self.cat = [c[0] for c in PRE_CATS] + [None] * (N_CAT - len(PRE_CATS))
        self.cat_ct = {c[0]: CT[c[1]] for c in PRE_CATS}
        self.cat_type = {c[0]: c[1] for c in PRE_CATS}
        self.cat_pl = {}
        for c in PRE_CATS:
            ct = CT[c[1]]
            self.cat_pl[c[0]] = (PL[c[2]] if c[2] else PL['管理费用']) if ct == 3 else ((PL[c[2]] if c[2] else PL['其他收入']) if ct == 4 else 0)
        self.parties()
        self.pzs()
        self.opening()
        self.prices()
        self.purchases()
        self.processing()
        self.sales()
        self.cash()
        self.charges()
        self.counts()
        self.invoices()
        self.flow()
        self.sales_cost()

    # ---------------------------------------------------------------- 往来单位
    def parties(self):
        self.dw = []
        names = []
        for i in range(N_DW):
            p = PARTIES[i] if i < len(PARTIES) else (None,) * 13
            name, typ, full, kind, rate, term, open_r, open_p, open_o, inv0 = p[:10]
            q = dict(i=i + 1, name=tx(name), contact=tx(p[10]), phone=tx(p[11]))
            q['type_i'] = (DW_TYPES.index(tx(typ)) + 1 if tx(typ) in DW_TYPES else 0) if q['name'] else 0
            dflt = 3 if q['type_i'] == 6 else 1
            q['kind_i'] = max(1, kind_code(kind, dflt)) if q['name'] else 0
            if not q['name']:
                q['rate_u'] = 0
            elif tx(rate) != '':
                q['rate_u'] = N(rate_of(rate))
            else:
                q['rate_u'] = [self.srate, 0.13, 0.13, 0.09, 0.13, 0, 0.13][max(1, q['type_i']) - 1]
            q['term_u'] = term if isnum(term) else self.term0
            q['nm_u'] = (tx(full) or q['name']) if q['name'] else ''
            q['h0'] = N(open_r) - N(open_p) if q['name'] else 0
            q['o0'] = N(open_o) if q['name'] else 0
            q['inv0'] = N(inv0)
            self.dw.append(q)
            names.append(q['name'])
        self.dw_names = names
        yards = [q['i'] for q in self.dw if q['type_i'] == 3]
        self.yards = yards                              # 加工厂 party indices in order
        self.yard1 = yards[0] if yards else 0

    def P(self, i):
        return self.dw[i - 1]

    def pidx(self, v):
        return first_pos(self.dw_names, tx(v)) if tx(v) else 0

    def yard_of(self, v):
        if tx(v) == '':
            return self.yard1
        i = self.pidx(v)
        return i if i and self.P(i)['type_i'] == 3 else 0

    def ktxt(self, c, cus=False):
        return {1: '专票', 2: '普票', 3: '不开票' if cus else '无票'}[c]

    # ---------------------------------------------------------------- 品种、期初库存、加工价格
    def pzs(self):
        self.pz = []
        for i in range(N_PZ):
            p = PZ_TEST[i] if i < len(PZ_TEST) else (None,) * 6
            name, cat, w, price, ref, note = p
            q = dict(i=i + 1, name=tx(name), cat_i=(PZ_CATS.index(tx(cat)) + 1 if tx(cat) in PZ_CATS else 0) if tx(name) else 0,
                     w=w if (isnum(w) and w > 0) else 1, price=price, ref=N(ref))
            self.pz.append(q)
        self.pz_names = [q['name'] for q in self.pz]
        raws = [q['i'] for q in self.pz if q['cat_i'] == 1]
        self.raw1 = raws[0] if raws else 0

    def zidx(self, v):
        return first_pos(self.pz_names, tx(v)) if tx(v) else 0

    def opening(self):
        self.qk = []
        for (y, p, q, a) in QK_ROWS:
            yi, pi = self.yard_of(y), self.zidx(p)
            kk = yi * 100 + pi if yi and pi else 0
            ok = 1 if kk and (N(q) != 0 or N(a) != 0) else 0
            self.qk.append(dict(kk=kk, ok=ok, qty=N(q) if ok else 0, amt=N(a) if ok else 0, cat=self.pz[pi - 1]['cat_i'] if pi else 0))

    def q0(self, kk):
        return sum(r_['qty'] for r_ in self.qk if r_['kk'] == kk), sum(r_['amt'] for r_ in self.qk if r_['kk'] == kk)

    def prices(self):
        self.jj = []
        for row in self.d['jj']:
            date, yard, mode, pz, price = row[:5]
            du = date if isinstance(date, D) else 0
            yi = self.yard_of(yard)
            mi = MODES.index(tx(mode)) + 1 if tx(mode) in MODES else 0
            pi = 0 if tx(pz) == '' else (self.zidx(pz) or -1)
            ok = 1 if (du and yi and mi and pi >= 0 and isnum(price)) else 0
            base = yi * 1000 + mi * 100 + max(0, pi)
            self.jj.append(dict(row=row, ok=ok, key=(base * KEY_D + (du - D(1899, 12, 30)).days) if ok else '', price=price, du=du,
                                yi=yi, mi=mi, pi=pi))

    def price(self, y, m, p, du):
        if not du:
            return ''
        dn = (du - D(1899, 12, 30)).days
        for b in ((y * 1000 + m * 100 + p) * KEY_D, (y * 1000 + m * 100) * KEY_D):
            ks = [r_['key'] for r_ in self.jj if r_['key'] != '' and b <= r_['key'] <= b + dn]
            if ks:
                best = max(ks)
                return [r_['price'] for r_ in self.jj if r_['key'] == best][0]
        return ''

    # ---------------------------------------------------------------- 原石采购
    def purchases(self):
        self.cg = []
        for i, r0 in enumerate(self.d['cg'], 1):
            r_ = dict(r0)
            r_['i'] = i
            du = r_['date'] if isinstance(r_.get('date'), D) else 0
            r_['du'] = du
            used = bool(tx(r_.get('date')) or tx(r_.get('sup')) or tx(r_.get('qty')))
            si = self.pidx(r_.get('sup'))
            pi = self.raw1 if tx(r_.get('pz')) == '' else self.zidx(r_.get('pz'))
            yi = self.yard_of(r_.get('yard'))
            r_.update(sup_i=si, pz_i=pi, yard_i=yi, kk=yi * 100 + pi if (pi and yi) else 0)
            qty, price = r_.get('qty'), r_.get('price')
            amt = r_['amt'] if 'amt' in r_ else (xr(qty * price) if isnum(qty) and isnum(price) else '')
            r_['amt_v'] = amt
            r_['kind_v'] = r_['kind'] if 'kind' in r_ else (self.ktxt(self.P(si)['kind_i']) if (used and si) else '')
            r_['rate_v'] = r_['rate'] if 'rate' in r_ else (self.P(si)['rate_u'] if (used and si) else '')
            fam = r_['famt'] if 'famt' in r_ else (xr(qty * r_['fprice']) if isnum(qty) and isnum(r_.get('fprice')) else '')
            r_['famt_v'] = fam
            fpay = si if tx(r_.get('fsup')) == '' else self.pidx(r_.get('fsup'))
            r_['fpay_i'] = fpay
            r_['fkind_v'] = self.ktxt(self.P(fpay)['kind_i']) if (N(fam) != 0 and fpay) else ''
            ok = 1 if (du and du >= OPEN and si and pi and yi and (N(qty) != 0 or isnum(amt))) else 0
            r_['ok'] = ok
            r_['qty_u'] = N(qty) if ok else 0
            r_['amt_u'] = amt if (ok and isnum(amt)) else 0
            r_['kind_i'] = kind_code(r_['kind_v'], self.P(si)['kind_i'] if si else 3)
            r_['rate_u'] = (self.P(si)['rate_u'] if si else 0) if tx(r_['rate_v']) == '' else N(rate_of(r_['rate_v']))
            r_['ded'] = tax_of(r_['amt_u'], r_['rate_u']) if (self.ded_ok and r_['kind_i'] == 1 and r_['rate_u'] > 0) else 0
            r_['famt_u'] = fam if (ok and fpay and isnum(fam)) else 0
            r_['fkind_i'] = kind_code(r_['fkind_v'], self.P(fpay)['kind_i'] if fpay else 3)
            r_['frate_u'] = self.P(fpay)['rate_u'] if fpay else 0
            r_['fded'] = tax_of(r_['famt_u'], r_['frate_u']) if (self.ded_ok and r_['fkind_i'] == 1 and r_['frate_u'] > 0) else 0
            r_['cost'] = xr(r_['amt_u'] - r_['ded'] + r_['famt_u'] - r_['fded']) if ok else ''
            r_['ucost'] = r_['cost'] / r_['qty_u'] if (ok and r_['qty_u'] != 0) else ''
            r_['gkey'] = (r_['kk'], du) if ok else None
            r_['due'] = edate(du, self.P(si)['term_u']) if (du and si) else 0
            r_['fdue'] = edate(du, self.P(fpay)['term_u']) if (du and fpay) else 0
            self.cg.append(r_)
        seen = set()
        for r_ in self.cg:
            r_['first'] = 1 if (r_['ok'] and r_['gkey'] not in seen) else 0
            if r_['ok']:
                seen.add(r_['gkey'])

    # ---------------------------------------------------------------- 委外加工
    def processing(self):
        self.jg = []
        for j, r0 in enumerate(self.d['jg'], 1):
            r_ = dict(r0)
            r_['j'] = j
            du = r_['date'] if isinstance(r_.get('date'), D) else 0
            r_['du'] = du
            outs = list(r_.get('outs', [])) + [(None, None)] * NOUT
            outs = outs[:NOUT]
            yi = self.yard_of(r_.get('yard'))
            if tx(r_.get('raw')) == '':
                ri = self.raw1
            else:
                m = self.zidx(r_.get('raw'))
                ri = (m if self.pz[m - 1]['cat_i'] == 1 else -2) if m else -1
            qin = r_.get('qin')
            qin_u = qin if isnum(qin) else 0
            ii, wq = [], []
            for p, q in outs:
                if tx(p) == '':
                    k = 0
                else:
                    m = self.zidx(p)
                    k = (m if self.pz[m - 1]['cat_i'] == 2 else -2) if m else -1
                ii.append(k)
                wq.append(N(q) * self.pz[k - 1]['w'] if (k > 0 and isnum(q)) else 0)
            filled = [bool(tx(p) or tx(q)) for p, q in outs]
            bad = [filled[k] and (ii[k] <= 0 or not isnum(outs[k][1])) for k in range(NOUT)]
            qout_u = sum(N(outs[k][1]) for k in range(NOUT) if ii[k] > 0)
            wsum = sum(wq)
            raw_ok = qin_u == 0 or ri > 0
            ok = 1 if (du and du >= OPEN and yi and not any(bad) and (qin_u != 0 or qout_u != 0) and raw_ok
                       and (tx(qin) == '' or isnum(qin))) else 0
            pr0 = self.price(yi, 1, ri, du) if (yi and ri > 0) else ''
            prs = [self.price(yi, 2, ii[k], du) if (yi and ii[k] > 0) else '' for k in range(NOUT)]
            fee_c = qin_u * N(pr0) + sum(N(outs[k][1]) * N(prs[k]) for k in range(NOUT) if ii[k] > 0)
            if 'fee' in r_:
                fee = r_['fee']
            else:
                fee = xr(fee_c) if (pr0 != '' or any(x != '' for x in prs)) else ''
            used = bool(tx(r_.get('date')) or tx(qin) or any(filled))
            kind_v = r_['kind'] if 'kind' in r_ else (self.ktxt(self.P(yi)['kind_i']) if (used and yi) else '')
            kind_i = kind_code(kind_v, self.P(yi)['kind_i'] if yi else 3)
            rate_u = self.P(yi)['rate_u'] if yi else 0
            fee_u = fee if (ok and isnum(fee)) else 0
            ded = tax_of(fee_u, rate_u) if (self.ded_ok and kind_i == 1 and rate_u > 0) else 0
            r_.update(outs=outs, yard_i=yi, raw_i=ri, qin_u=qin_u, kk_in=yi * 100 + ri if (yi and ri > 0) else 0, ii=ii, wq=wq, wsum=wsum,
                      qout_u=qout_u, ok=ok, pr0=pr0, prs=prs, fee_c=fee_c, fee_v=fee, kind_v=kind_v, kind_i=kind_i, rate_u=rate_u,
                      fee_u=fee_u, ded=ded, fee_net=fee_u - ded, fee_no=(fee_u - ded) if (ok and wsum == 0) else 0, used=used,
                      due=edate(du, self.P(yi)['term_u']) if (du and yi) else 0, bad=bad)
            self.jg.append(r_)

    # ---------------------------------------------------------------- 销售明细
    def sales(self):
        self.xs = []
        for k, r0 in enumerate(self.d['xs'], 1):
            r_ = dict(r0)
            r_['k'] = k
            du = r_['date'] if isinstance(r_.get('date'), D) else 0
            r_['du'] = du
            used = bool(tx(r_.get('date')) or tx(r_.get('cus')) or tx(r_.get('pz')) or tx(r_.get('qty')))
            ci_ = self.pidx(r_.get('cus'))
            pi = self.zidx(r_.get('pz'))
            yi = self.yard_of(r_.get('yard'))
            qty = r_.get('qty')
            if 'price' in r_:
                price = r_['price']
            else:
                price = self.pz[pi - 1]['price'] if (used and pi and isnum(self.pz[pi - 1]['price'])) else ''
            amt = r_['amt'] if 'amt' in r_ else (xr(qty * price) if isnum(qty) and isnum(price) else '')
            fam = r_['famt'] if 'famt' in r_ else (xr(qty * r_['fprice']) if isnum(qty) and isnum(r_.get('fprice')) else '')
            kind_v = r_['kind'] if 'kind' in r_ else (self.ktxt(self.P(ci_)['kind_i'], cus=True) if (used and ci_) else '')
            rate_v = r_['rate'] if 'rate' in r_ else (self.srate if used else '')
            ok = 1 if (du and du >= OPEN and ci_ and pi and yi and (N(qty) != 0 or isnum(amt))) else 0
            amt_u = amt if (ok and isnum(amt)) else 0
            kind_i = kind_code(kind_v, self.P(ci_)['kind_i'] if ci_ else 3)
            rate_u = self.srate if tx(rate_v) == '' else N(rate_of(rate_v))
            vat_u = tax_of(amt_u, rate_u) if (ok and rate_u > 0) else 0
            fpay = self.pidx(r_.get('fsup'))
            famt_u = fam if (ok and fpay and isnum(fam)) else 0
            fkind_i = self.P(fpay)['kind_i'] if fpay else 3
            frate_u = self.P(fpay)['rate_u'] if fpay else 0
            fded = tax_of(famt_u, frate_u) if (self.ded_ok and fkind_i == 1 and frate_u > 0) else 0
            r_.update(cus_i=ci_, pz_i=pi, yard_i=yi, kk=yi * 100 + pi if (pi and yi) else 0, price_v=price, amt_v=amt, famt_v=fam,
                      kind_v=kind_v, rate_v=rate_v, ok=ok, qty_u=N(qty) if ok else 0, amt_u=amt_u, kind_i=kind_i, rate_u=rate_u, vat_u=vat_u,
                      fpay_i=fpay, famt_u=famt_u, fkind_i=fkind_i, frate_u=frate_u, fded=fded, fcost=famt_u - fded,
                      due=edate(du, self.P(ci_)['term_u']) if (du and ci_) else 0, fdue=edate(du, self.P(fpay)['term_u']) if (du and fpay) else 0,
                      net=(amt_u - vat_u) if ok else '', vat=vat_u if ok else '')
            r_['gkey'] = (r_['kk'], du) if ok else None
            self.xs.append(r_)
        firstrow = {}
        for r_ in self.xs:
            if r_['ok'] and r_['gkey'] not in firstrow:
                firstrow[r_['gkey']] = r_['k']
        for r_ in self.xs:
            r_['g1'] = firstrow[r_['gkey']] if r_['ok'] else 0
            r_['first'] = 1 if (r_['ok'] and r_['g1'] == r_['k']) else 0

    # ---------------------------------------------------------------- 资金台帐
    def cash(self):
        self.zj = []
        run = {}
        for j, r0 in enumerate(self.d['zj'], 1):
            r_ = dict(r0)
            r_['j'] = j
            du = r_['date'] if isinstance(r_.get('date'), D) else 0
            r_['du'] = du
            ai = (1 if self.acc[0] else 0) if not tx(r_.get('acct')) else first_pos([tx(a) for a in self.acc], tx(r_['acct']))
            ui = self.pidx(r_.get('unit'))
            ut = self.P(ui)['type_i'] if ui else 0
            if 'cat' in r0:
                cat = r0['cat']
            else:
                cat = CAT_PRE['转账'] if tx(r_.get('peer')) else ((CAT_PRE['客户'] if ut == 1 else CAT_PRE['供应商']) if tx(r_.get('unit')) else '')
            ci_ = first_pos([tx(c) for c in self.cat], tx(cat)) if tx(cat) else 0
            ct = self.cat_ct.get(tx(cat), 0) if ci_ else 0
            pl = self.cat_pl.get(tx(cat), 0) if ci_ else 0
            pi = first_pos([tx(a) for a in self.acc], tx(r_.get('peer'))) if tx(r_.get('peer')) else 0
            peer = 0 if pi == ai else pi
            peer_u = peer if ct == 7 else 0
            ok = 1 if (du and du >= OPEN and ai and (N(r_.get('inc')) != 0 or N(r_.get('out')) != 0)) else 0
            net = N(r_.get('inc')) - N(r_.get('out')) if ok else 0
            r_.update(acct_i=ai, unit_i=ui, utype=ut, cat_v=cat, cat_i=ci_, ct=ct, pl_i=pl, peer_i=peer, peer_u=peer_u, ok=ok, net=net,
                      h=-net if (ct == 1 and ui) else 0, o=-net if (ct == 2 and ui) else 0, cap=net if ct == 6 else 0, vat=-net if ct == 5 else 0,
                      pl_amt=-net if ct == 3 else (net if ct == 4 else 0),
                      tbd=-net if (ct == 0 or (ct in (1, 2) and ui == 0) or (ct == 7 and peer == 0)) else 0)
            if ok:
                run[ai] = run.get(ai, 0) + net
                if peer_u:
                    run[peer_u] = run.get(peer_u, 0) - net
                r_['bal'] = xr(N(ACC_OPEN.get(self.acc[ai - 1])) + run[ai])
            else:
                r_['bal'] = ''
            self.zj.append(r_)

    def acct_bal(self, j, upto=None):
        a = self.acc[j - 1]
        le = lambda d_: bool(d_) and (upto is None or d_ <= upto)
        return xr(N(ACC_OPEN.get(a)) + sum(z_['net'] for z_ in self.zj if z_['acct_i'] == j and le(z_['du']))
                  - sum(z_['net'] for z_ in self.zj if z_['peer_u'] == j and le(z_['du'])))

    # ---------------------------------------------------------------- 费用登记、库存盘点
    def charges(self):
        self.fy = []
        for m, r0 in enumerate(self.d['fy'], 1):
            r_ = dict(r0)
            r_['m'] = m
            du = r_['date'] if isinstance(r_.get('date'), D) else 0
            r_['du'] = du
            used = bool(tx(r_.get('date')) or tx(r_.get('unit')) or tx(r_.get('amt')))
            ui = self.pidx(r_.get('unit'))
            cat = r_.get('cat')
            ci_ = first_pos([tx(c) for c in self.cat], tx(cat)) if tx(cat) else 0
            ct = self.cat_ct.get(tx(cat), 0) if ci_ else 0
            pl = self.cat_pl.get(tx(cat), 0) if ci_ else 0
            kind_v = r_['kind'] if 'kind' in r_ else (self.ktxt(self.P(ui)['kind_i']) if (used and ui) else '')
            kind_i = kind_code(kind_v, self.P(ui)['kind_i'] if ui else 3)
            rate_u = self.P(ui)['rate_u'] if ui else 0
            ok = 1 if (du and du >= OPEN and ui and ct in (3, 4) and isnum(r_.get('amt'))) else 0
            amt_u = r_['amt'] if ok else 0
            ded = tax_of(amt_u, rate_u) if (ct == 3 and self.ded_ok and kind_i == 1 and rate_u > 0) else 0
            r_.update(unit_i=ui, cat_i=ci_, ct=ct, pl_i=pl, kind_v=kind_v, kind_i=kind_i, rate_u=rate_u, ok=ok, amt_u=amt_u, ded=ded,
                      h=-amt_u if ct == 3 else amt_u, pl_amt=amt_u - ded, pl=(amt_u - ded) if ok else '',
                      due=edate(du, self.P(ui)['term_u']) if (du and ui) else 0)
            self.fy.append(r_)

    def counts(self):
        self.pd = []
        for m, r0 in enumerate(self.d['pd'], 1):
            r_ = dict(r0)
            r_['m'] = m
            du = r_['date'] if isinstance(r_.get('date'), D) else 0
            yi, pi = self.yard_of(r_.get('yard')), self.zidx(r_.get('pz'))
            kk = yi * 100 + pi if (yi and pi) else 0
            r_.update(du=du, yard_i=yi, pz_i=pi, kk=kk, ok=1 if (du and du >= OPEN and kk and isnum(r_.get('qty')) and r_['qty'] >= 0) else 0)
            self.pd.append(r_)

    # ---------------------------------------------------------------- 发票
    def invoices(self):
        self.xx = self.inv_rows(self.d['xx'])
        self.jx = self.inv_rows(self.d['jx'], buy=False)

    def inv_rows(self, rows, buy=True):
        out = []
        pos = dict(FP_DEFAULT)
        seen = []
        nm_u = [q['nm_u'] for q in self.dw]
        for i, r0 in enumerate(rows):
            r_ = dict(r0)
            cells = (list(r_['cells']) + [None] * 27)[:27]
            vals = [tx(c) if not isnum(c) else c for c in cells]
            r_['is_hdr'] = 1 if ('开票日期' in vals and ('金额' in vals or '价税合计' in vals)) else 0
            if r_['is_hdr']:
                for k, lst in FP_NAMES.items():
                    pos[k] = 0
                    for nm_ in lst:
                        if nm_ in vals:
                            pos[k] = vals.index(nm_) + 1
                            break
            v = lambda k: cells[pos[k] - 1] if pos[k] else None
            hdr = r_['is_hdr']
            no_ = '' if hdr else (tx(v('no')) if tx(v('no')) else tx(tx(v('code')) + tx(v('no2'))))
            r_['no'] = '#' + no_ if no_ else ''          # same "#" key as the workbook (text compare in Excel/WPS COUNTIFS)
            r_['other'] = '' if hdr else tx(v('buy' if buy else 'sell'))
            r_['ours'] = '' if hdr else tx(v('sell' if buy else 'buy'))
            r_['status'] = '' if hdr else tx(v('status'))
            r_['goods'] = '' if hdr else tx(v('goods'))
            r_['rtxt'] = '' if hdr else tx(v('rate'))
            r_['fmt'] = '明细' if pos['goods'] else '基础'
            r_['data'] = 1 if (not hdr and r_['no'] and (numv(v('amt')) != 0 or numv(v('tax')) != 0 or numv(v('total')) != 0)) else 0
            if r_['data']:
                r_['amt'], r_['tax'] = numv(v('amt')), numv(v('tax'))
                r_['date_u'] = datev(v('date'))
                r_['total'] = numv(v('total')) if pos['total'] else r_['amt'] + r_['tax']
                r_['dkey'] = f"{r_['no']}|{r_['goods']}|{xr(r_['amt']):.2f}|{xr(r_['tax']):.2f}"
            else:
                r_['amt'] = r_['tax'] = r_['total'] = r_['date_u'] = r_['dkey'] = ''
            r_['dup'] = 1 if (r_['dkey'] and r_['dkey'] in seen) else 0
            seen.append(r_['dkey'])
            r_['void'] = 1 if '作废' in r_['status'] else 0
            out.append(r_)
        for r_ in out:
            r_['basic'] = 1 if (r_['fmt'] == '明细' and any(o['no'] == r_['no'] and o['fmt'] == '基础' and o['data'] for o in out)) else 0
            r_['use'] = 1 if (r_['data'] and isinstance(r_['date_u'], D) and r_['date_u'] >= OPEN and not r_['void'] and not r_['dup']
                              and not r_['basic']) else 0
            pick = tx(r_['pick'])
            if not r_['data']:
                r_['party_i'] = 0
            elif pick:
                r_['party_i'] = first_pos(self.dw_names, pick)
            elif r_['other'] == '':
                r_['party_i'] = 0
            else:
                r_['party_i'] = first_pos(nm_u, r_['other']) or first_pos(self.dw_names, r_['other'])
                if not r_['party_i']:
                    hit = [i for i, nme in enumerate(self.dw_names, 1) if len(nme) >= 2 and nme.lower() in r_['other'].lower()]
                    r_['party_i'] = hit[-1] if hit else 0
            if not r_['data']:
                r_['rate_u'] = ''
            else:
                rv = rate_of(r_['rtxt'])
                r_['rate_u'] = rv if rv != '' else ('' if N(r_['amt']) == 0 else xr(N(r_['tax']) / N(r_['amt']), 3))
            ru = r_['rate_u']
            r_['rb'] = 7 if ru == '' else next((j for j, rv in enumerate(RATES, 1) if xr(ru, 2) == rv), 7)
        for j, r_ in enumerate(out):
            r_['first'] = 1 if (r_['use'] and not any(o['no'] == r_['no'] and o['use'] for o in out[:j])) else 0
        return out
    # ---------------------------------------------------------------- 库存流水 (sort, moving weighted average)
    def flow(self):
        sl = []
        ser = lambda d_: (d_ - D(1899, 12, 30)).days
        for r_ in self.cg:
            if r_['ok'] and r_['first']:
                g = [x for x in self.cg if x['ok'] and x['gkey'] == r_['gkey']]
                sl.append(dict(key=ser(r_['du']) * 10 ** 7 + 10 ** 6 + r_['i'], typ=1, kk=r_['kk'], dq0=sum(x['qty_u'] for x in g),
                               inv=sum(x['cost'] for x in g), n=len(g), src=1, srow=r_['i'], slot=1, date=r_['du'], nout=0, w=0))
        for r_ in self.jg:
            if not r_['ok']:
                continue
            base = ser(r_['du']) * 10 ** 7 + 2 * 10 ** 6 + r_['j'] * 10
            if r_['qin_u'] != 0 and r_['kk_in'] > 0:
                sl.append(dict(key=base + 1, typ=2, kk=r_['kk_in'], dq0=-r_['qin_u'], inv=0, n=0, src=2, srow=r_['j'], slot=1, date=r_['du'],
                               nout=1 if r_['wsum'] == 0 else 0, w=0))
            for k in range(NOUT):
                q = r_['outs'][k][1]
                if r_['ii'][k] > 0 and N(q) != 0 and r_['wsum'] != 0:
                    sl.append(dict(key=base + 2 + k, typ=3, kk=r_['yard_i'] * 100 + r_['ii'][k], dq0=N(q), inv=0, n=0, src=2, srow=r_['j'],
                                   slot=2 + k, date=r_['du'], nout=0, w=r_['wq'][k] / r_['wsum']))
        for r_ in self.xs:
            if r_['ok'] and r_['first']:
                g = [x for x in self.xs if x['ok'] and x['gkey'] == r_['gkey']]
                sl.append(dict(key=ser(r_['du']) * 10 ** 7 + 3 * 10 ** 6 + r_['k'], typ=4, kk=r_['kk'], dq0=-sum(x['qty_u'] for x in g),
                               inv=0, n=len(g), src=3, srow=r_['k'], slot=1, date=r_['du'], nout=0, w=0))
        for r_ in self.pd:
            if r_['ok']:
                sl.append(dict(key=ser(r_['du']) * 10 ** 7 + 4 * 10 ** 6 + r_['m'], typ=5, kk=r_['kk'], dq0=r_['qty'], inv=0, n=0, src=4,
                               srow=r_['m'], slot=1, date=r_['du'], nout=0, w=0))
        sl.sort(key=lambda s_: s_['key'])
        self.nmov = len(sl)
        assert self.nmov <= NL
        state, last_in, inputs = {}, {}, {}
        for p, s_ in enumerate(sl, 1):
            kk = s_['kk']
            q0, v0 = self.q0(kk)
            qb, vb = state.get(kk, (q0, v0))
            need = s_['typ'] in (2, 4, 5)
            uc, fb = '', 0
            if need:
                if qb > 0.0005 and vb >= 0:
                    uc = vb / qb
                else:
                    fb = 1
                    uc = last_in[kk] if kk in last_in else (v0 / q0 if q0 > 0 else self.pz[kk % 100 - 1]['ref'])
            dq = s_['dq0'] - qb if s_['typ'] == 5 else s_['dq0']
            if s_['typ'] == 1:
                dv = s_['inv']
            elif s_['typ'] == 3:
                dv = (inputs.get(s_['srow'], 0) + self.jg[s_['srow'] - 1]['fee_net']) * s_['w']
            else:
                dv = dq * uc
            if s_['typ'] == 2:
                inputs[s_['srow']] = -dv
            state[kk] = (qb + dq, vb + dv)
            if dq > 0 and dv > 0:
                last_in[kk] = dv / dq
            s_.update(p=p, qb=qb, vb=vb, uc=uc, fb=fb, dq=dq, dv=dv, qa=qb + dq, va=vb + dv,
                      cat=self.pz[kk % 100 - 1]['cat_i'] if kk % 100 else 0)
        self.ls = sl

    def sales_cost(self):
        uc_of = {s_['srow']: s_['uc'] for s_ in self.ls if s_['typ'] == 4}
        for r_ in self.xs:
            r_['uc'] = uc_of.get(r_['g1'], 0) if r_['ok'] else 0
            r_['cost'] = r_['qty_u'] * r_['uc']

    # ---------------------------------------------------------------- entry-book auto columns
    def party_entry(self, i):
        """往来单位 right side (记到最后)"""
        q = self.P(i)
        h = (q['h0'] + sum(x['amt_u'] for x in self.xs if x['cus_i'] == i) - sum(x['amt_u'] for x in self.cg if x['sup_i'] == i)
             - sum(x['famt_u'] for x in self.cg if x['fpay_i'] == i) - sum(x['famt_u'] for x in self.xs if x['fpay_i'] == i)
             - sum(x['fee_u'] for x in self.jg if x['yard_i'] == i) + sum(x['h'] for x in self.fy if x['unit_i'] == i)
             + sum(x['h'] for x in self.zj if x['unit_i'] == i))
        o = q['o0'] + sum(x['o'] for x in self.zj if x['unit_i'] == i)
        nd = lambda k: 0 < k < 3
        if q['type_i'] == 1:
            ninv = (q['inv0'] + sum(x['amt_u'] for x in self.xs if x['cus_i'] == i and nd(x['kind_i']))
                    - sum(v['total'] for v in self.xx if v['party_i'] == i and v['use']))
        else:
            ninv = (q['inv0'] + sum(x['amt_u'] for x in self.cg if x['sup_i'] == i and nd(x['kind_i']))
                    + sum(x['famt_u'] for x in self.cg if x['fpay_i'] == i and nd(x['fkind_i']))
                    + sum(x['famt_u'] for x in self.xs if x['fpay_i'] == i and nd(x['fkind_i']))
                    + sum(x['fee_u'] for x in self.jg if x['yard_i'] == i and nd(x['kind_i']))
                    + sum(x['amt_u'] for x in self.fy if x['unit_i'] == i and nd(x['kind_i']) and x['ct'] == 3)
                    - sum(v['total'] for v in self.jx if v['party_i'] == i and v['use']))
        return dict(h_bal=xr(h), o_bal=xr(o), ninv=xr(ninv))

    # ---------------------------------------------------------------- report book for one look of the 首页
    def parts(self, i, lo=None, hi=None):
        inn = lambda d_: bool(d_) and (lo is None or d_ >= lo) and (hi is None or d_ <= hi)
        return dict(
            sale=sum(x['amt_u'] for x in self.xs if x['cus_i'] == i and inn(x['du'])),
            fyr=sum(x['amt_u'] for x in self.fy if x['unit_i'] == i and x['ct'] == 4 and inn(x['du'])),
            buy=sum(x['amt_u'] for x in self.cg if x['sup_i'] == i and inn(x['du'])),
            bfrt=sum(x['famt_u'] for x in self.cg if x['fpay_i'] == i and inn(x['du'])),
            sfrt=sum(x['famt_u'] for x in self.xs if x['fpay_i'] == i and inn(x['du'])),
            fee=sum(x['fee_u'] for x in self.jg if x['yard_i'] == i and inn(x['du'])),
            fyp=sum(x['amt_u'] for x in self.fy if x['unit_i'] == i and x['ct'] == 3 and inn(x['du'])),
            cash=sum(x['h'] for x in self.zj if x['unit_i'] == i and inn(x['du'])))

    @staticmethod
    def delta(m):
        return m['sale'] + m['fyr'] - (m['buy'] + m['bfrt'] + m['sfrt'] + m['fee'] + m['fyp']) + m['cash']

    def view(self, view):
        label, y, mth, rng_, sel = view[:5]
        ben = tx(rng_) == '本年'
        y0, m0 = D(y, 1, 1), D(y, mth, 1)
        m1 = D(y, mth, calendar.monthrange(y, mth)[1])
        start, stop = (y0 if ben else m0), m1
        V = dict(start=start, stop=stop, y0=y0, ben=ben, y=y, m=mth)
        inp_ = lambda d_, a=start, b=stop: bool(d_) and a <= d_ <= b
        # ---- 库存底稿
        kd = []
        for yk in range(1, _NYD + 1):
            yi = self.yards[yk - 1] if yk <= len(self.yards) else 0
            for pz in range(1, N_PZ + 1):
                kk = yi * 100 + pz if yi else 0
                p_ = self.pz[pz - 1]
                k_ = dict(yi=yi, pz=pz, kk=kk, yname=self.P(yi)['name'] if yi else '', pname=p_['name'], cat=p_['cat_i'])
                on = kk > 0 and p_['name'] != ''
                q0, v0 = self.q0(kk) if kk else (0, 0)
                mine = [s_ for s_ in self.ls if s_['kk'] == kk] if on else []
                k_['qo'] = (q0 + sum(s_['dq'] for s_ in mine if s_['date'] < start)) if on else 0
                k_['vo'] = (v0 + sum(s_['dv'] for s_ in mine if s_['date'] < start)) if on else 0
                for t in range(1, 6):
                    k_[f'q{t}'] = sum(s_['dq'] for s_ in mine if s_['typ'] == t and inp_(s_['date']))
                    k_[f'v{t}'] = sum(s_['dv'] for s_ in mine if s_['typ'] == t and inp_(s_['date']))
                k_['qc'] = k_['qo'] + sum(k_[f'q{t}'] for t in range(1, 6))
                k_['vc'] = k_['vo'] + sum(k_[f'v{t}'] for t in range(1, 6))
                k_['avg'] = k_['vc'] / k_['qc'] if k_['qc'] > 0.0005 else ''
                moved = (abs(k_['qo']) > 0.0005 or abs(k_['vo']) > 0.005 or any(abs(k_[f'q{t}']) > 0.0005 for t in range(1, 6))
                         or any(abs(k_[f'v{t}']) > 0.005 for t in range(1, 6)))
                k_['act'] = 1 if (on and k_['cat'] > 0 and moved) else 0
                kd.append(k_)
        V['kd'] = kd
        # ---- 月度底稿
        yd = []
        for n in range(13):
            a = OPEN if n == 0 else D(y, n, 1)
            b = (y0 - DAY) if n == 0 else D(y, n, calendar.monthrange(y, n)[1])
            P = lambda d_: bool(d_) and a <= d_ <= b
            row = dict(m=n)
            row['s_amt'] = sum(x['amt_u'] for x in self.xs if P(x['du']))
            row['s_vat'] = sum(x['vat_u'] for x in self.xs if P(x['du']))
            row['rev'] = row['s_amt'] - row['s_vat']
            row['s_qty'] = sum(x['qty_u'] for x in self.xs if P(x['du']))
            row['c_sale'] = -sum(s_['dv'] for s_ in self.ls if s_['typ'] == 4 and P(s_['date']))
            row['c_frt'] = sum(x['fcost'] for x in self.xs if P(x['du']))
            row['c_adj'] = -sum(s_['dv'] for s_ in self.ls if s_['typ'] == 5 and P(s_['date']))
            row['c_noout'] = (-sum(s_['dv'] for s_ in self.ls if s_['typ'] == 2 and s_['nout'] and P(s_['date']))
                              + sum(x['fee_no'] for x in self.jg if P(x['du'])))
            plk = lambda k: (sum(x['pl_amt'] for x in self.zj if x['pl_i'] == k and P(x['du']))
                             + sum(x['pl_amt'] for x in self.fy if x['pl_i'] == k and P(x['du'])))
            row['c_oth'] = plk(1)
            row['cogs'] = row['c_sale'] + row['c_frt'] + row['c_adj'] + row['c_noout'] + row['c_oth']
            row['gross'] = row['rev'] - row['cogs']
            for k in range(2, 10):
                row[f'e{k}'] = plk(k)
            row['op'] = row['gross'] - row['e5'] - row['e2'] - row['e3'] - row['e4'] + row['e8']
            row['pbt'] = row['op'] + row['e9'] - row['e6']
            row['net'] = row['pbt'] - row['e7']
            row['q_buy'] = sum(s_['dq'] for s_ in self.ls if s_['typ'] == 1 and s_['cat'] == 1 and P(s_['date']))
            row['q_in'] = -sum(s_['dq'] for s_ in self.ls if s_['typ'] == 2 and P(s_['date']))
            row['q_out'] = sum(s_['dq'] for s_ in self.ls if s_['typ'] == 3 and P(s_['date']))
            row['fee'] = sum(x['fee_u'] for x in self.jg if P(x['du']))
            row['vat_out'] = row['s_vat']
            row['vat_in'] = (sum(x['ded'] + x['fded'] for x in self.cg if P(x['du'])) + sum(x['fded'] for x in self.xs if P(x['du']))
                             + sum(x['ded'] for x in self.jg if P(x['du'])) + sum(x['ded'] for x in self.fy if P(x['du'])))
            row['vat_paid'] = sum(x['vat'] for x in self.zj if P(x['du']))
            row['cash_in'] = sum(x['net'] for x in self.zj if x['net'] > 0 and x['ct'] != 7 and P(x['du']))
            row['cash_out'] = -sum(x['net'] for x in self.zj if x['net'] < 0 and x['ct'] != 7 and P(x['du']))
            yd.append(row)
        V['yd'] = yd
        # ---- 销售底稿 stats per customer / 品种
        # ---- 单位底稿
        wd = []
        for q in self.dw:
            i = q['i']
            w = dict(i=i, name=q['name'], type_i=q['type_i'], term=q['term_u'], contact=q['contact'], phone=q['phone'], full=q['nm_u'])
            on = q['name'] != ''
            if not on:
                w.update({k: 0 for k in ('h_y0', 'h_s0', 'h_e', 'o_y0', 'o_e', 'u0', 'u3', 'u6', 'u12', 'nd', 'ninv0', 'needp', 'invd',
                                         'ninv1', 's_n', 's_qty', 's_amt', 's_net', 's_cost', 's_frt', 'last_cash', 'sale', 'fyr', 'buy',
                                         'bfrt', 'sfrt', 'fee', 'fyp', 'cash', 'owed')})
                w.update(act_ar=0, act_ap=0, act_i=0, act_s=0)
                wd.append(w)
                continue
            py = self.parts(i, hi=y0 - DAY)
            ps = self.parts(i, hi=start - DAY)
            pp = self.parts(i, start, stop)
            pa = self.parts(i, hi=stop)
            w.update(pp)
            w['h_y0'] = xr(q['h0'] + self.delta(py))
            w['h_s0'] = xr(q['h0'] + self.delta(ps))
            w['h_e'] = xr(w['h_s0'] + pp['sale'] + pp['fyr'] - (pp['buy'] + pp['bfrt'] + pp['sfrt'] + pp['fee'] + pp['fyp']) + pp['cash'])
            w['o_y0'] = xr(q['o0'] + sum(x['o'] for x in self.zj if x['unit_i'] == i and x['du'] and x['du'] < y0))
            w['o_e'] = xr(q['o0'] + sum(x['o'] for x in self.zj if x['unit_i'] == i and x['du'] and x['du'] <= stop))
            r_all, p_all, c_all = pa['sale'] + pa['fyr'], pa['buy'] + pa['bfrt'] + pa['sfrt'] + pa['fee'] + pa['fyp'], pa['cash']
            cus = q['type_i'] == 1

            def op_due(x0, x):
                return x0 if x0 < 0 else (x0 if edate(OPEN - DAY, q['term_u']) <= x else 0)
            for tag, x in (('0', stop), ('3', edate(stop, -3)), ('6', edate(stop, -6)), ('12', edate(stop, -12))):
                if cus:
                    due = (sum(r_['amt_u'] for r_ in self.xs if r_['cus_i'] == i and r_['due'] and r_['due'] <= x)
                           + sum(r_['amt_u'] for r_ in self.fy if r_['unit_i'] == i and r_['ct'] == 4 and r_['due'] and r_['due'] <= x))
                    v = max(0, op_due(q['h0'], x) + due - p_all + c_all)
                else:
                    due = (sum(r_['amt_u'] for r_ in self.cg if r_['sup_i'] == i and r_['due'] and r_['due'] <= x)
                           + sum(r_['famt_u'] for r_ in self.cg if r_['fpay_i'] == i and r_['fdue'] and r_['fdue'] <= x)
                           + sum(r_['famt_u'] for r_ in self.xs if r_['fpay_i'] == i and r_['fdue'] and r_['fdue'] <= x)
                           + sum(r_['fee_u'] for r_ in self.jg if r_['yard_i'] == i and r_['due'] and r_['due'] <= x)
                           + sum(r_['amt_u'] for r_ in self.fy if r_['unit_i'] == i and r_['ct'] == 3 and r_['due'] and r_['due'] <= x))
                    v = max(0, op_due(-q['h0'], x) + due - r_all - c_all)
                w['u' + tag] = xr(v)
            w['owed'] = w['h_e'] if cus else -w['h_e']
            w['nd'] = xr(max(0, w['owed'] - w['u0']))
            nd_ = lambda k: 0 < k < 3

            def need(lo, hi):
                inn = lambda d_: bool(d_) and (lo is None or d_ >= lo) and (hi is None or d_ <= hi)
                if cus:
                    return sum(r_['amt_u'] for r_ in self.xs if r_['cus_i'] == i and nd_(r_['kind_i']) and inn(r_['du']))
                return (sum(r_['amt_u'] for r_ in self.cg if r_['sup_i'] == i and nd_(r_['kind_i']) and inn(r_['du']))
                        + sum(r_['famt_u'] for r_ in self.cg if r_['fpay_i'] == i and nd_(r_['fkind_i']) and inn(r_['du']))
                        + sum(r_['famt_u'] for r_ in self.xs if r_['fpay_i'] == i and nd_(r_['fkind_i']) and inn(r_['du']))
                        + sum(r_['fee_u'] for r_ in self.jg if r_['yard_i'] == i and nd_(r_['kind_i']) and inn(r_['du']))
                        + sum(r_['amt_u'] for r_ in self.fy if r_['unit_i'] == i and nd_(r_['kind_i']) and r_['ct'] == 3 and inn(r_['du'])))

            def got(lo, hi):
                inn = lambda d_: isinstance(d_, D) and (lo is None or d_ >= lo) and (hi is None or d_ <= hi)
                lst = self.xx if cus else self.jx
                return sum(v['total'] for v in lst if v['party_i'] == i and v['use'] and inn(v['date_u']))
            w['ninv0'] = xr(q['inv0'] + need(None, start - DAY) - got(None, start - DAY))
            w['needp'] = need(start, stop)
            w['invd'] = got(start, stop)
            w['ninv1'] = xr(w['ninv0'] + w['needp'] - w['invd'])
            sd = [r_ for r_ in self.xs if r_['cus_i'] == i and inp_(r_['du'])]
            w['s_n'] = sum(1 for r_ in sd if r_['ok'])
            w['s_qty'] = sum(r_['qty_u'] for r_ in sd)
            w['s_amt'] = sum(r_['amt_u'] for r_ in sd)
            w['s_net'] = sum(r_['amt_u'] - r_['vat_u'] for r_ in sd)
            w['s_cost'] = sum(r_['cost'] for r_ in sd)
            w['s_frt'] = sum(r_['fcost'] for r_ in sd)
            ds = [x['du'] for x in self.zj if x['unit_i'] == i and x['ct'] == 1 and x['du'] and x['du'] <= stop]
            w['last_cash'] = max(ds) if ds else ''
            moved = (abs(w['h_s0']) > 0.005 or abs(pp['sale'] + pp['fyr']) > 0.005
                     or abs(pp['buy'] + pp['bfrt'] + pp['sfrt'] + pp['fee'] + pp['fyp']) > 0.005 or abs(pp['cash']) > 0.005 or abs(w['h_e']) > 0.005)
            w['act_ar'] = 1 if (cus and moved) else 0
            w['act_ap'] = 1 if (q['type_i'] != 1 and moved) else 0
            w['act_i'] = 1 if any(abs(w[k]) > 0.005 for k in ('ninv0', 'needp', 'invd', 'ninv1')) else 0
            w['act_s'] = 1 if w['s_n'] > 0 else 0
            wd.append(w)
        V['wd'] = wd
        # ---- 资金汇总
        zb = []
        for j, a in enumerate(self.acc, 1):
            if not a:
                zb.append(None)
                continue
            mine = [x for x in self.zj if x['acct_i'] == j]
            into = [x for x in self.zj if x['peer_u'] == j]
            c = self.acct_bal(j, start - DAY)
            dd = sum(x['net'] for x in mine if not x['peer_u'] and x['net'] > 0 and inp_(x['du']))
            ee = -sum(x['net'] for x in mine if not x['peer_u'] and x['net'] < 0 and inp_(x['du']))
            ff = (sum(x['net'] for x in mine if x['peer_u'] and x['net'] > 0 and inp_(x['du']))
                  - sum(x['net'] for x in into if x['net'] < 0 and inp_(x['du'])))
            gg = (-sum(x['net'] for x in mine if x['peer_u'] and x['net'] < 0 and inp_(x['du']))
                  + sum(x['net'] for x in into if x['net'] > 0 and inp_(x['du'])))
            zb.append(dict(name=a, type=tx(self.acc_type[j - 1]) or '公户', c=c, d=dd, e=ee, f=ff, g=gg, h=xr(c + dd - ee + ff - gg),
                           i=self.acct_bal(j), no=tx(ACC_NO.get(a)), y0=self.acct_bal(j, y0 - DAY)))
        V['zb'] = zb
        cats = []
        for jj, cname in enumerate(self.cat, 1):
            if not tx(cname):
                continue
            sel_ = [x for x in self.zj if x['cat_i'] == jj and x['ok'] and inp_(x['du'])]
            if not sel_:
                continue
            cats.append(dict(name=cname, type=self.cat_type[cname], inc=sum(x['net'] for x in sel_ if x['net'] > 0 and not x['peer_u']),
                             out=-sum(x['net'] for x in sel_ if x['net'] < 0 and not x['peer_u']), n=len(sel_)))
        V['cats'] = cats
        return V

def cn_upper(x):
    """人民币大写, the way LibreOffice / Excel write TEXT(n,"[DBNum2][$-804]0") (same rule as A013's test)"""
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


def t2(x):
    """TEXT(x,"0.00")"""
    return f'{xr(x):.2f}'


def tmoney(x):
    """TEXT(x,"#,##0.00")"""
    return f'{xr(x):,.2f}'


def pct1(x):
    """TEXT(x,"0.0%")"""
    return f'{xr(x * 100, 1):.1f}%'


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
        ck.true(f'{what} 提示应该空着或者是灰字说明：「{tip}」', tx(tip) == '' or tx(tip).startswith('（'))


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    for j, a in enumerate(M.acc, 1):
        if a:
            ck.eq(f'账户余额 {a}', B.v(JC, ACCc['bal'], ACC0 + j - 1), M.acct_bal(j))
    for q in M.dw:
        x = R0 + q['i'] - 1
        if not q['name']:
            continue
        e = M.party_entry(q['i'])
        for k in ('h_bal', 'o_bal', 'ninv'):
            ck.eq(f'往来单位 {q["name"]} {k}', B.v(DW, DWc[k], x), e[k])
        tipcheck(ck, f'往来单位 {q["name"]}', B.v(DW, DWc['tip'], x), None)
    for q in M.pz:
        if q['name']:
            tipcheck(ck, f'品种 {q["name"]}', B.v(PZ, PZc['tip'], R0 + q['i'] - 1), None)
    for i in range(len(QK_ROWS)):
        tipcheck(ck, f'期初库存 第{QK0 + i}行', B.v(PZ, QKc['tip'], QK0 + i), None)
    for i, row in enumerate(M.d['jj']):
        tipcheck(ck, f'加工价格 第{R0 + i}行', B.v(JJ, JJc['tip'], R0 + i), row[5] if len(row) > 5 else None)
    for r_ in M.cg:
        x = R0 + r_['i'] - 1
        w = f'原石采购 第{x}行 {r_.get("sup")}'
        tipcheck(ck, w, B.v(CG, CGc['tip'], x), r_.get('hint'))
        for k, v in (('amt', r_['amt_v']), ('kind', r_['kind_v']), ('rate', r_['rate_v']), ('famt', r_['famt_v']), ('fkind', r_['fkind_v']),
                     ('cost', r_['cost']), ('ucost', r_['ucost'])):
            ck.eq(f'{w} {k}', B.v(CG, CGc[k], x), v)
    for r_ in M.jg:
        x = R0 + r_['j'] - 1
        w = f'委外加工 第{x}行 {r_.get("no")}'
        tipcheck(ck, w, B.v(JG, JGc['tip'], x), r_.get('hint'))
        ok = r_['ok']
        want = dict(fee=r_['fee_v'], kind=r_['kind_v'], qout=r_['qout_u'] if ok else '', loss=(r_['qin_u'] - r_['qout_u']) if ok else '',
                    yld=(r_['qout_u'] / r_['qin_u']) if (ok and r_['qin_u']) else '', upin=r_['pr0'] if ok else '')
        for k, v in want.items():
            ck.eq(f'{w} {k}', B.v(JG, JGc[k], x), v)
    for r_ in M.xs:
        x = R0 + r_['k'] - 1
        w = f'销售明细 第{x}行 {r_.get("cus")}'
        tipcheck(ck, w, B.v(XS, XSc['tip'], x), r_.get('hint'))
        for k, v in (('price', r_['price_v']), ('amt', r_['amt_v']), ('famt', r_['famt_v']), ('kind', r_['kind_v']), ('rate', r_['rate_v']),
                     ('net', r_['net']), ('vat', r_['vat'])):
            ck.eq(f'{w} {k}', B.v(XS, XSc[k], x), v)
    for r_ in M.zj:
        x = R0 + r_['j'] - 1
        w = f'资金台帐 第{x}行 {r_["memo"]}'
        tipcheck(ck, w, B.v(ZJ, ZJc['tip'], x), r_.get('hint'))
        ck.eq(f'{w} 余额', B.v(ZJ, ZJc['bal'], x), r_['bal'])
        ck.eq(f'{w} 收支类别', B.v(ZJ, ZJc['cat'], x), r_['cat_v'])
    for r_ in M.fy:
        x = R0 + r_['m'] - 1
        w = f'费用登记 第{x}行 {r_.get("memo")}'
        tipcheck(ck, w, B.v(FY, FYc['tip'], x), r_.get('hint'))
        ck.eq(f'{w} 票种', B.v(FY, FYc['kind'], x), r_['kind_v'])
        ck.eq(f'{w} 计入利润表', B.v(FY, FYc['pl'], x), r_['pl'])
    for r_ in M.pd:
        tipcheck(ck, f'库存盘点 第{R0 + r_["m"] - 1}行', B.v(PD, PDc['tip'], R0 + r_['m'] - 1), r_.get('hint'))
    for sh, lst in ((XX, M.xx), (JX, M.jx)):
        for i, v in enumerate(lst):
            x = R0 + i
            w = f'{sh} 第{x}行 {v.get("no") or ""}'
            tipcheck(ck, w, B.v(sh, FPc['tip'], x), v.get('hint'))
            if not v['data']:
                continue
            ck.eq(f'{w} 对应单位', B.v(sh, FPc['party'], x), M.dw_names[v['party_i'] - 1] if v['party_i'] else '')
            ck.eq(f'{w} 开票日期', B.v(sh, FPc['date_u'], x), v['date_u'])
            for k in ('amt', 'tax', 'total'):
                ck.eq(f'{w} {k}', B.v(sh, FPc[k], x), v[k])
            ck.eq(f'{w} 税率', B.v(sh, FPc['rate'], x), v['rate_u'])
            ck.eq(f'{w} 计入', B.v(sh, FPc['use'], x), v['use'])
    d = M.d
    reds = {JJ: sum(1 for r_ in d['jj'] if len(r_) > 5 and red(r_[5])), CG: sum(1 for r_ in d['cg'] if red(r_.get('hint'))),
            JG: sum(1 for r_ in d['jg'] if red(r_.get('hint'))), XS: sum(1 for r_ in d['xs'] if red(r_.get('hint'))),
            ZJ: sum(1 for r_ in d['zj'] if red(r_.get('hint'))), FY: sum(1 for r_ in d['fy'] if red(r_.get('hint'))),
            PD: sum(1 for r_ in d['pd'] if red(r_.get('hint'))), XX: sum(1 for r_ in d['xx'] if red(r_.get('hint'))),
            JX: sum(1 for r_ in d['jx'] if red(r_.get('hint')))}
    cols = {JJ: JJc, CG: CGc, JG: JGc, XS: XSc, ZJ: ZJc, FY: FYc, PD: PDc, XX: FPc, JX: FPc}
    for sh, n in reds.items():
        got = sum(1 for r in B.data[sh] if r >= R0 and red(B.v(sh, cols[sh]['tip'], r)))
        ck.eq(f'{sh} 红字行数', got, n)


# ============================================================================= compare: 库存流水 (same for every look)
def check_flow(M, B, ck):
    C = ledger102j.LSc
    x0 = ROWS['ls']['first']
    for s_ in M.ls:
        x = x0 + s_['p'] - 1
        w = f'库存流水 第{s_["p"]}个'
        kk = s_['kk']
        if s_['typ'] == 1:
            desc = M.P(M.cg[s_['srow'] - 1]['sup_i'])['name'] + (f' 等 {s_["n"]} 车' if s_['n'] > 1 else '')
        elif s_['typ'] == 4:
            desc = M.P(M.xs[s_['srow'] - 1]['cus_i'])['name'] + (f' 等 {s_["n"]} 车' if s_['n'] > 1 else '')
        elif s_['typ'] == 5:
            desc = f'账面 {t2(s_["qb"])} 吨，实盘 {t2(s_["dq0"])} 吨'
        else:
            no = tx(M.jg[s_['srow'] - 1].get('no'))
            desc = '加工 ' + (no if no else f'（第{s_["srow"] + R0 - 1}行）')
        dq, dv = s_['dq'], s_['dv']
        if dq < 0 and s_['qb'] + dq < -0.0005:
            tip = f'负库存：出库前只有 {t2(s_["qb"])} 吨'
        elif s_['fb']:
            tip = '注意：库存是 0，按最近的进价算'
        else:
            tip = ''
        want = {'seq': s_['p'], 'date': s_['date'], 'yard': M.P(kk // 100)['name'], 'pz': M.pz[kk % 100 - 1]['name'],
                'typ_t': TYP_N[s_['typ'] - 1], 'desc': desc, 'qin': dq if dq > 0 else '', 'qout': -dq if dq < 0 else '', 'dv': dv,
                'price': abs(dv / dq) if dq else '', 'qa': s_['qa'], 'va': s_['va'], 'avg': s_['va'] / s_['qa'] if s_['qa'] > 0.0005 else '',
                'tip': tip}
        for k, v in want.items():
            ck.eq(f'{w} {k}', B.v(LS, C[k], x), v, tol=0.006 if k not in ('price', 'avg') else 0.0001)
    ck.eq('库存流水 列完了', B.v(LS, C['seq'], x0 + len(M.ls)), '')


TYP_N = ['采购入库', '加工投料', '加工产出', '销售出库', '盘点']

# ============================================================================= compare: report book
def check_view(M, V, B, ck, label, view):
    S, E = V['start'], V['stop']
    y, mth = V['y'], V['m']
    ck.eq(f'{label} 首页期间', B.v(HOME, 'G4'), f'期间：{y}年1～{mth}月' if V['ben'] else f'期间：{y}年{mth}月')
    wd = V['wd']
    W = {w['i']: w for w in wd}
    # ---- 原石进销存 / 成品进销存
    for cat, sh in ((1, YJ), (2, CJ)):
        rows = [k_ for k_ in V['kd'] if k_['act'] and k_['cat'] == cat]
        raw = cat == 1
        for n, k_ in enumerate(rows):
            x = 7 + n
            mid = (dict(F=k_['q1'], G=k_['v1'], H=-k_['q2'], I=-k_['v2']) if raw else dict(F=k_['q3'], G=k_['v3'], H=k_['q1'], I=k_['v1']))
            want = dict(A=n + 1, B=k_['yname'], C=k_['pname'], D=k_['qo'], E=k_['vo'], J=-k_['q4'], K=-k_['v4'], L=k_['q5'], M=k_['v5'],
                        N=k_['qc'], O=k_['vc'], P=k_['avg'])
            want.update(mid)
            for col_, v in want.items():
                ck.eq(f'{label} {sh} {k_["yname"]} {k_["pname"]} {col_}', B.v(sh, col_, x), v)
        ck.eq(f'{label} {sh} 列完了', B.v(sh, 'B', 7 + len(rows)), '')
        allr = [k_ for k_ in V['kd'] if k_['act'] and k_['cat'] == cat]
        tot = lambda key, sign=1: sign * sum(k_[key] for k_ in allr)
        twant = dict(D=tot('qo'), E=tot('vo'), J=tot('q4', -1), K=tot('v4', -1), L=tot('q5'), M=tot('v5'), N=tot('qc'), O=tot('vc'))
        twant.update(dict(F=tot('q1'), G=tot('v1'), H=tot('q2', -1), I=tot('v2', -1)) if raw else dict(F=tot('q3'), G=tot('v3'), H=tot('q1'), I=tot('v1')))
        for col_, v in twant.items():
            ck.eq(f'{label} {sh} 合计 {col_}', B.v(sh, col_, 6), v)
    # ---- 利润表
    yd = V['yd']
    for key, row in ROWS['lr'].items():
        for m in range(1, 13):
            col_ = CL_(1 + m)
            if key == 'RATE':
                want = yd[m]['gross'] / yd[m]['rev'] if yd[m]['rev'] else ''
            else:
                want = yd[m][key]
            ck.eq(f'{label} 利润表 {key} {m}月', B.v(LR, col_, row), want)
        if key == 'RATE':
            rv = sum(yd[m]['rev'] for m in range(1, mth + 1))
            want = sum(yd[m]['gross'] for m in range(1, mth + 1)) / rv if rv else ''
        else:
            want = sum(yd[m][key] for m in range(1, mth + 1))
        ck.eq(f'{label} 利润表 {key} 本年', B.v(LR, 'N', row), want)
    # ---- 资产负债表
    zc = ROWS['zc']
    accs = [a for a in V['zb'] if a]
    inv_at = lambda cat, d_: (sum(q['amt'] for q in M.qk if q['cat'] == cat) + sum(s_['dv'] for s_ in M.ls if s_['cat'] == cat and s_['date'] <= d_))
    tbd_at = lambda d_: sum(x['tbd'] for x in M.zj if x['du'] and x['du'] <= d_)
    vat0 = yd[0]['vat_out'] - yd[0]['vat_in'] - yd[0]['vat_paid']
    vatm = sum(yd[m]['vat_out'] - yd[m]['vat_in'] - yd[m]['vat_paid'] for m in range(1, mth + 1))
    open_re = (sum(N(ACC_OPEN.get(a)) for a in M.acc if a) + sum(q['h0'] for q in M.dw) + sum(q['o0'] for q in M.dw)
               + sum(q['amt'] for q in M.qk) - M.st['tax0'] - M.st['cap0'])
    for col_, at, hk, ok_, zbk, ytd, vat in (('B', E, 'h_e', 'o_e', 'h', sum(yd[m]['net'] for m in range(1, mth + 1)), vatm),
                                              ('C', V['y0'] - DAY, 'h_y0', 'o_y0', 'y0', 0, 0)):
        cash = sum(a[zbk] for a in accs if a['type'] != '私户') + sum(a[zbk] for a in accs if a['type'] == '私户' and a[zbk] > 0)
        want = dict(cash=cash, ar=sum(w[hk] for w in wd if w['type_i'] == 1 and w[hk] > 0),
                    pre=sum(w[hk] for w in wd if w['type_i'] != 1 and w[hk] > 0), oth_r=sum(w[ok_] for w in wd if w[ok_] > 0),
                    tbd_r=max(0, tbd_at(at)), inv_r=inv_at(1, at), inv_f=inv_at(2, at),
                    ap=-sum(w[hk] for w in wd if w['type_i'] != 1 and w[hk] < 0), adv=-sum(w[hk] for w in wd if w['type_i'] == 1 and w[hk] < 0),
                    oth_p=-sum(w[ok_] for w in wd if w[ok_] < 0), own=-sum(a[zbk] for a in accs if a['type'] == '私户' and a[zbk] < 0),
                    tbd_p=max(0, -tbd_at(at)), vat=M.st['tax0'] + vat0 + vat,
                    cap=M.st['cap0'] + sum(x['cap'] for x in M.zj if x['du'] and x['du'] <= at),
                    re=open_re + yd[0]['net'] + ytd)
        want['SUMA'] = sum(want[k] for k in ('cash', 'ar', 'pre', 'oth_r', 'tbd_r', 'inv_r', 'inv_f'))
        want['SUML'] = sum(want[k] for k in ('ap', 'adv', 'oth_p', 'own', 'tbd_p', 'vat'))
        want['SUME'] = want['cap'] + want['re']
        want['SUMLE'] = want['SUML'] + want['SUME']
        want['CHK'] = 0
        for k, v in want.items():
            ck.eq(f'{label} 资产负债表 {k} {col_}', B.v(ZC, col_, zc[k]), v)
    # ---- 资金汇总
    Z = ROWS['zb']
    for j, a in enumerate(V['zb']):
        x = Z['a0'] + j
        if a is None:
            ck.eq(f'{label} 资金汇总 第{x}行空着', B.v(ZB, 'A', x), '')
            continue
        for col_, k in zip('ABCDEFGHIJ', ('name', 'type', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'no')):
            ck.eq(f'{label} 资金汇总 {a["name"]} {col_}', B.v(ZB, col_, x), a[k])
    for col_, k in zip('CDEFGHI', 'cdefghi'):
        ck.eq(f'{label} 资金汇总 合计 {col_}', B.v(ZB, col_, Z['at']), sum(a[k] for a in accs))
    for n, c in enumerate(V['cats']):
        x = Z['cat0'] + n
        want = dict(A=c['name'], B=c['type'], C=c['inc'], D=c['out'], E=xr(c['inc'] - c['out']), F=c['n'])
        for col_, v in want.items():
            ck.eq(f'{label} 资金汇总② {c["name"]} {col_}', B.v(ZB, col_, x), v)
    ck.eq(f'{label} 资金汇总② 列完了', B.v(ZB, 'A', Z['cat0'] + len(V['cats'])), '')
    # ---- 销售汇总
    X = ROWS['xh']
    rows = [w for w in wd if w.get('act_s')]
    for n, w in enumerate(rows):
        x = X['list0'] + n
        gp = w['s_net'] - w['s_cost'] - w['s_frt']
        want = dict(A=n + 1, B=w['name'], C=w['s_n'], D=w['s_qty'], E=w['s_amt'], F=w['s_net'], G=w['s_cost'], H=w['s_frt'], I=gp,
                    J=gp / w['s_net'] if w['s_net'] else '', K=w['s_amt'] / w['s_qty'] if w['s_qty'] else '')
        for col_, v in want.items():
            ck.eq(f'{label} 销售汇总① {w["name"]} {col_}', B.v(XH, col_, x), v)
    ck.eq(f'{label} 销售汇总① 列完了', B.v(XH, 'B', X['list0'] + len(rows)), '')
    tot = {k: sum(w.get(k, 0) for w in wd) for k in ('s_n', 's_qty', 's_amt', 's_net', 's_cost', 's_frt')}
    for col_, k in zip('CDEFGH', ('s_n', 's_qty', 's_amt', 's_net', 's_cost', 's_frt')):
        ck.eq(f'{label} 销售汇总① 合计 {col_}', B.v(XH, col_, X['tot']), tot[k])
    inper = lambda d_: bool(d_) and S <= d_ <= E
    pzrows = []
    for q in M.pz:
        sel_ = [r_ for r_ in M.xs if r_['pz_i'] == q['i'] and inper(r_['du'])]
        n_ = sum(1 for r_ in sel_ if r_['ok'])
        if n_ == 0:
            continue
        a_ = dict(name=q['name'], n=n_, qty=sum(r_['qty_u'] for r_ in sel_), amt=sum(r_['amt_u'] for r_ in sel_),
                  net=sum(r_['amt_u'] - r_['vat_u'] for r_ in sel_), cost=sum(r_['cost'] for r_ in sel_), frt=sum(r_['fcost'] for r_ in sel_))
        pzrows.append(a_)
    for n, a_ in enumerate(pzrows):
        x = X['pz0'] + n
        gp = a_['net'] - a_['cost'] - a_['frt']
        want = dict(A=n + 1, B=a_['name'], C=a_['n'], D=a_['qty'], E=a_['amt'], F=a_['net'], G=a_['cost'], H=a_['frt'], I=gp,
                    J=gp / a_['net'] if a_['net'] else '', K=a_['amt'] / a_['qty'] if a_['qty'] else '', L=a_['cost'] / a_['qty'] if a_['qty'] else '')
        for col_, v in want.items():
            ck.eq(f'{label} 销售汇总② {a_["name"]} {col_}', B.v(XH, col_, x), v)
    ck.eq(f'{label} 销售汇总② 列完了', B.v(XH, 'B', X['pz0'] + len(pzrows)), '')
    for col_, k in zip('CDEFGH', ('n', 'qty', 'amt', 'net', 'cost', 'frt')):
        ck.eq(f'{label} 销售汇总② 合计 {col_}', B.v(XH, col_, X['pztot']), sum(a_[k] for a_ in pzrows))
    # ---- 应收账款 / 应付账款
    for sh, kind in ((YS, 'kh'), (YF, 'gy')):
        kh = kind == 'kh'
        sg = 1 if kh else -1
        rows = [w for w in wd if w.get('act_ar' if kh else 'act_ap')]
        for n, w in enumerate(rows):
            x = 7 + n
            goods = w['sale'] + w['fyr'] - (w['buy'] + w['bfrt'] + w['sfrt'] + w['fee'] + w['fyp'])
            want = dict(A=n + 1, B=w['name'], C=DW_TYPES[w['type_i'] - 1] if w['type_i'] else '', D=sg * w['h_s0'], E=sg * goods, F=-sg * w['cash'],
                        G=sg * w['h_e'], H=w['nd'], I=w['u0'] - w['u3'], J=w['u3'] - w['u6'], K=w['u6'] - w['u12'], L=w['u12'],
                        M=w['last_cash'], N=w['term'], O=w['contact'], P=w['phone'])
            for col_, v in want.items():
                ck.eq(f'{label} {sh} {w["name"]} {col_}', B.v(sh, col_, x), v)
        ck.eq(f'{label} {sh} 列完了', B.v(sh, 'B', 7 + len(rows)), '')
        for col_, fn in (('D', lambda w: sg * w['h_s0']), ('G', lambda w: sg * w['h_e']), ('H', lambda w: w['nd']), ('L', lambda w: w['u12'])):
            ck.eq(f'{label} {sh} 合计 {col_}', B.v(sh, col_, 6), sum(fn(w) for w in rows))
        owe = sum(w['owed'] for w in rows if w['owed'] > 0)
        od = '逾期' if kh else '到期没付'
        ck.eq(f'{label} {sh} 第4行', B.v(sh, 'A', 4), f'共 {len(rows)} 个；期末{"客户欠我们" if kh else "我们欠"} {tmoney(owe)}，其中{od} '
                                                     f'{tmoney(sum(w["u0"] for w in rows))}，{od} 3 个月以上 {tmoney(sum(w["u3"] for w in rows))}')
    # ---- 发票汇总
    F = ROWS['fh']
    for b in range(1, 8):
        x = F['r0'] + b - 1
        sx = [v for v in M.xx if v['rb'] == b and isinstance(v['date_u'], D) and inper(v['date_u'])]
        sj = [v for v in M.jx if v['rb'] == b and isinstance(v['date_u'], D) and inper(v['date_u'])]
        want = dict(B=sum(1 for v in sx if v['first']), C=sum(v['amt'] for v in sx if v['use']), D=sum(v['tax'] for v in sx if v['use']),
                    E=sum(v['total'] for v in sx if v['use']), F=sum(1 for v in sj if v['first']), G=sum(v['amt'] for v in sj if v['use']),
                    H=sum(v['tax'] for v in sj if v['use']), I=sum(v['total'] for v in sj if v['use']))
        want['J'] = xr(want['D'] - want['H'])
        for col_, v in want.items():
            ck.eq(f'{label} 发票汇总① {b} {col_}', B.v(FH, col_, x), v)
    for m in range(1, 13):
        x = F['m0'] + m - 1
        a_, b_ = D(y, m, 1), D(y, m, calendar.monthrange(y, m)[1])
        inm = lambda d_: isinstance(d_, D) and a_ <= d_ <= b_
        sx = [v for v in M.xx if v['use'] and inm(v['date_u'])]
        sj = [v for v in M.jx if v['use'] and inm(v['date_u'])]
        want = dict(B=sum(v['total'] for v in sx), C=sum(v['tax'] for v in sx), D=sum(v['total'] for v in sj), E=sum(v['tax'] for v in sj),
                    G=sum(1 for v in M.xx if v['first'] and inm(v['date_u'])), H=sum(1 for v in M.jx if v['first'] and inm(v['date_u'])))
        want['F'] = xr(want['C'] - want['E'])
        for col_, v in want.items():
            ck.eq(f'{label} 发票汇总② {m}月 {col_}', B.v(FH, col_, x), v)
    for k_, cus in ((0, True), (1, False)):
        rows = [w for w in wd if w.get('act_i') and ((w['type_i'] == 1) == cus)]
        x0 = F['sec'][k_]['list0']
        verb = '开' if cus else '收'
        for n, w in enumerate(rows):
            n1 = w['ninv1']
            status = f'已{verb}齐' if abs(n1) < 0.005 else (f'还要{verb} {tmoney(n1)}' if n1 > 0 else f'多{verb}了 {tmoney(-n1)}')
            want = dict(B=w['name'], C=w['ninv0'], D=w['needp'], E=w['invd'], F=n1, G=status)
            for col_, v in want.items():
                ck.eq(f'{label} 发票汇总{"③" if cus else "④"} {w["name"]} {col_}', B.v(FH, col_, x0 + n), v)
        ck.eq(f'{label} 发票汇总{"③" if cus else "④"} 列完了', B.v(FH, 'B', x0 + len(rows)), '')
    # ---- 往来对账单
    check_dz(M, V, B, ck, label, view)
    check_jd(M, V, B, ck, label, view)
    # ---- 首页
    m_lo = 1 if V['ben'] else mth
    ys = lambda k: sum(yd[m][k] for m in range(m_lo, mth + 1))
    left = [ys('rev'), ys('cogs'), ys('gross'), ys('net'), ys('s_qty'), ys('q_buy'), ys('q_in'), ys('q_out'), ys('fee'),
            -sum(w['cash'] for w in wd if w['type_i'] == 1), sum(w['cash'] for w in wd if w['type_i'] != 1)]
    for k, v in enumerate(left):
        ck.eq(f'{label} 首页① 第{k + 1}项', B.v(HOME, 'B', ROWS['home_left'] + k), v)
    r0 = ROWS['home_right']
    ck.eq(f'{label} 首页② 资金', B.v(HOME, 'F', r0), sum(a['h'] for a in accs))
    rawq = sum(k_['qc'] for k_ in V['kd'] if k_['act'] and k_['cat'] == 1)
    finq = sum(k_['qc'] for k_ in V['kd'] if k_['act'] and k_['cat'] == 2)
    ck.eq(f'{label} 首页② 原石吨', B.v(HOME, 'F', r0 + 5), rawq)
    ck.eq(f'{label} 首页② 成品吨', B.v(HOME, 'F', r0 + 7), finq)
    ck.eq(f'{label} 首页② 核对', B.v(HOME, 'F', r0 + 10), 0)
    for k, row in ((1, 'ar'), (2, 'adv'), (3, 'ap'), (4, 'pre'), (6, 'inv_r'), (8, 'inv_f'), (9, 'vat')):
        ck.eq(f'{label} 首页② {row}', B.v(HOME, 'F', r0 + k), B.v(ZC, 'B', zc[row]))
    for i, (lab, sh, cl, a, b) in enumerate(report102j.ENTRY_TIPS):
        tips = [B.v(sh, cl, r) for r in range(a, b + 1)]
        ck.eq(f'{label} 首页③ {lab} 红字', B.v(HOME, 'B', ROWS['home_tips'] + i), sum(1 for t in tips if red(t)))
        ck.eq(f'{label} 首页③ {lab} 注意', B.v(HOME, 'C', ROWS['home_tips'] + i), sum(1 for t in tips if tx(t).startswith('注意')))
    neg = sum(1 for s_ in M.ls if s_['dq'] < 0 and s_['qb'] + s_['dq'] < -0.0005)
    fbn = sum(1 for s_ in M.ls if s_['fb'] and not (s_['dq'] < 0 and s_['qb'] + s_['dq'] < -0.0005))
    ck.eq(f'{label} 首页③ 负库存', B.v(HOME, 'B', ROWS['home_ls']), neg)
    ck.eq(f'{label} 首页③ 按进价', B.v(HOME, 'C', ROWS['home_ls']), fbn)
    ck.eq(f'{label} 首页③ 容量', B.v(HOME, 'A', ROWS['home_cap']), f'库存流水用了 {M.nmov} 行（最多 {NL} 行）')
    for j, a in enumerate(V['zb']):
        ck.eq(f'{label} 首页④ 第{j + 1}个账户', B.v(HOME, 'F', ROWS['home_acc'] + j), a['h'] if a else '')


def CL_(n):
    from openpyxl.utils import get_column_letter
    return get_column_letter(n)


def stmt_party(M, V, view, key):
    """the party picked on a statement (None = default) and its dates"""
    name, a, b = view[4][key]
    return name, (a or V['start']), (b or V['stop'])


def check_dz(M, V, B, ck, label, view):
    name, d0, d1 = stmt_party(M, V, view, 'dz')
    W = {w['i']: w for w in V['wd']}
    if tx(name) == '':
        ar = [w['i'] for w in V['wd'] if w.get('act_ar')]
        ap = [w['i'] for w in V['wd'] if w.get('act_ap')]
        sel = ar[0] if ar else (ap[0] if ap else 0)
    else:
        sel = M.pidx(name)
    q = M.P(sel)
    sg = 1 if q['type_i'] == 1 else -1
    pre = M.parts(sel, hi=d0 - DAY)
    cur = M.parts(sel, d0, d1)
    goods = cur['sale'] + cur['fyr'] - (cur['buy'] + cur['bfrt'] + cur['sfrt'] + cur['fee'] + cur['fyp'])
    p0 = sg * xr(q['h0'] + M.delta(pre))
    fa = sg * xr(goods)
    pay = -sg * xr(cur['cash'])
    p1 = xr(p0 + fa - pay)
    tons = (sum(r_['qty_u'] for r_ in M.xs if r_['cus_i'] == sel and d0 <= (r_['du'] or D(1900, 1, 1)) <= d1)
            + sum(r_['qty_u'] for r_ in M.cg if r_['sup_i'] == sel and d0 <= (r_['du'] or D(1900, 1, 1)) <= d1))
    ck.eq(f'{label} 往来对账单 单位', B.v(DZ, 'A', 6), f'往来单位：{q["name"]}' + (f'（{q["nm_u"]}）' if q['nm_u'] != q['name'] else ''))
    ck.eq(f'{label} 往来对账单 期间', B.v(DZ, 'F', 6), f'对账期间：{d0.year}年{d0.month}月{d0.day}日 至 {d1.year}年{d1.month}月{d1.day}日')
    for col_, v in (('A', p0), ('C', fa), ('E', tons), ('F', pay), ('H', p1)):
        ck.eq(f'{label} 往来对账单 第8行 {col_}', B.v(DZ, col_, 8), v)
    ck.eq(f'{label} 往来对账单 大写', B.v(DZ, 'I', 8), (('（预收）' if sg == 1 else '（预付）') if p1 < 0 else '') + cn_upper(p1))
    ck.eq(f'{label} 往来对账单 上期结转', B.v(DZ, 'I', 12), p0)
    inn = lambda d_: bool(d_) and d0 <= d_ <= d1
    lines = []
    ser = lambda d_: (d_ - D(1899, 12, 30)).days
    off = ledger102j.ZD_OFF
    trk = lambda r_: f'{tx(r_.get("truck"))} {tx(r_.get("no"))}'.strip()
    val = lambda v: '' if tx(v) == '' else v
    pzn = lambda i: M.pz[max(1, i) - 1]['name']
    for r_ in M.xs:
        if r_['cus_i'] == sel and r_['ok'] and inn(r_['du']):
            lines.append((ser(r_['du']) * 100000 + off['xs'] + r_['k'], dict(C=pzn(r_['pz_i']), D=trk(r_), E=val(r_.get('qty')),
                                                                            F=val(r_['price_v']) if isnum(r_.get('qty')) else '',
                                                                            G=sg * r_['amt_u'], H='', J=tx(r_.get('note')))))
    for r_ in M.cg:
        if r_['sup_i'] == sel and r_['ok'] and inn(r_['du']):
            lines.append((ser(r_['du']) * 100000 + off['cg'] + r_['i'], dict(C=pzn(r_['pz_i']), D=trk(r_), E=val(r_.get('qty')),
                                                                            F=val(r_.get('price')) if isnum(r_.get('qty')) else '',
                                                                            G=-sg * r_['amt_u'], H='', J=tx(r_.get('note')))))
    for r_ in M.cg:
        if r_['fpay_i'] == sel and r_['famt_u'] != 0 and inn(r_['du']):
            lines.append((ser(r_['du']) * 100000 + off['cgf'] + r_['i'], dict(C=f'运费（{pzn(r_["pz_i"])}）', D=trk(r_), E=val(r_.get('qty')),
                                                                             F=val(r_.get('fprice')), G=-sg * r_['famt_u'], H='',
                                                                             J=M.P(max(1, r_['sup_i']))['name'])))
    for r_ in M.xs:
        if r_['fpay_i'] == sel and r_['famt_u'] != 0 and inn(r_['du']):
            lines.append((ser(r_['du']) * 100000 + off['xsf'] + r_['k'], dict(C=f'送货运费（{pzn(r_["pz_i"])}）', D=trk(r_), E=val(r_.get('qty')),
                                                                             F=val(r_.get('fprice')), G=-sg * r_['famt_u'], H='',
                                                                             J='送 ' + M.P(max(1, r_['cus_i']))['name'])))
    for r_ in M.jg:
        if r_['yard_i'] == sel and r_['ok'] and r_['fee_u'] != 0 and inn(r_['du']):
            no = tx(r_.get('no'))
            lines.append((ser(r_['du']) * 100000 + off['jg'] + r_['j'], dict(C='加工费' + (' ' + no if no else ''), D='', E=val(r_.get('qin')), F='',
                                                                            G=-sg * r_['fee_u'], H='', J=tx(r_.get('note')))))
    for r_ in M.fy:
        if r_['unit_i'] == sel and r_['ok'] and inn(r_['du']):
            lines.append((ser(r_['du']) * 100000 + off['fy'] + r_['m'], dict(C=tx(r_.get('memo')) or tx(r_.get('cat')), D='', E='', F='',
                                                                            G=sg * r_['h'], H='', J=tx(r_.get('note')))))
    for r_ in M.zj:
        if r_['unit_i'] == sel and r_['h'] != 0 and inn(r_['du']):
            pay_ = -sg * r_['h']
            lab = '退款' if pay_ < 0 else ('收款' if sg == 1 else '付款')
            lines.append((ser(r_['du']) * 100000 + off['zj'] + r_['j'], dict(C=lab + (('：' + tx(r_['memo'])) if tx(r_.get('memo')) else ''),
                                                                            D=M.acc[max(1, r_['acct_i']) - 1], E='', F='', G='', H=pay_,
                                                                            J=tx(r_.get('note')))))
    lines.sort()
    bal = p0
    x0 = stmt102j.LINE0
    for k, (key, want) in enumerate(lines[:stmt102j.LMAX], 1):
        x = x0 + k - 1
        bal = xr(bal + N(want['G']) - N(want['H']))
        want.update(A=k, B=D(1899, 12, 30) + dt.timedelta(days=key // 100000), I=bal)
        for col_, v in want.items():
            ck.eq(f'{label} 往来对账单 第{k}行 {col_}', B.v(DZ, col_, x), v)
    n = min(len(lines), stmt102j.LMAX)
    ck.eq(f'{label} 往来对账单 本期合计', B.v(DZ, 'B', x0 + n), '本期合计')
    for col_, v in (('G', fa), ('H', pay), ('I', p1)):
        ck.eq(f'{label} 往来对账单 本期合计 {col_}', B.v(DZ, col_, x0 + n), v)
    ck.eq(f'{label} 往来对账单 签章', B.v(DZ, 'B', x0 + n + 2), '客户签章：' if sg == 1 else '对方签章：')
    ck.eq(f'{label} 往来对账单 签章日期', B.v(DZ, 'F', x0 + n + 3), '日期：')
    ck.eq(f'{label} 往来对账单 之后空着', B.v(DZ, 'B', x0 + n + 4), '')
    ck.eq(f'{label} 往来对账单 行数对上', abs(bal - p1) < 0.006 if n == len(lines) else True, True)


def check_jd(M, V, B, ck, label, view):
    name, d0, d1 = stmt_party(M, V, view, 'jd')
    sel = M.yards[0] if tx(name) == '' else M.yard_of(name)
    q = M.P(sel)
    inn = lambda d_: bool(d_) and d0 <= d_ <= d1
    jg = [r_ for r_ in M.jg if r_['ok'] and r_['yard_i'] == sel and inn(r_['du'])]
    qin = sum(r_['qin_u'] for r_ in jg)
    qout = sum(r_['qout_u'] for r_ in jg)
    fee = sum(r_['fee_u'] for r_ in M.jg if r_['yard_i'] == sel and inn(r_['du']))
    pre = M.parts(sel, hi=d0 - DAY)
    cur = M.parts(sel, d0, d1)
    p0 = -xr(q['h0'] + M.delta(pre))
    fyv = cur['fyp'] - cur['fyr']
    oth = xr(cur['buy'] + cur['bfrt'] + cur['sfrt'] - cur['sale'])
    pay = cur['cash']
    p1 = xr(p0 + fee + fyv + oth - pay)
    ck.eq(f'{label} 加工对账 加工厂', B.v(JD, 'A', 6), f'加工厂：{q["name"]}' + (f'（{q["nm_u"]}）' if q['nm_u'] != q['name'] else ''))
    for col_, v in (('A', qin), ('C', qout), ('D', qin - qout), ('E', qout / qin if qin else ''), ('F', fee), ('H', pay), ('I', p1)):
        ck.eq(f'{label} 加工对账 第8行 {col_}', B.v(JD, col_, 8), v)
    ser = lambda d_: (d_ - D(1899, 12, 30)).days
    jg.sort(key=lambda r_: ser(r_['du']) * 1000 + r_['j'])
    stock = []
    for p_ in M.pz:
        kk = sel * 100 + p_['i']
        if not p_['name']:
            continue
        q0, _ = M.q0(kk)
        mine = [s_ for s_ in M.ls if s_['kk'] == kk]
        k_ = dict(name=p_['name'], cat=p_['cat_i'], qo=q0 + sum(s_['dq'] for s_ in mine if s_['date'] < d0))
        for t in range(1, 6):
            v = sum(s_['dq'] for s_ in mine if s_['typ'] == t and inn(s_['date']))
            k_[f'q{t}'] = -v if t in (2, 4) else v
        k_['qc'] = k_['qo'] + k_['q1'] + k_['q3'] - k_['q2'] - k_['q4'] + k_['q5']
        if any(abs(k_[x]) > 0.0005 for x in ('qo', 'q1', 'q3', 'q2', 'q4', 'q5', 'qc')):
            stock.append(k_)
    fys = sorted([r_ for r_ in M.fy if r_['ok'] and r_['unit_i'] == sel and inn(r_['du'])], key=lambda r_: ser(r_['du']) * 10000 + r_['m'])
    pays = sorted([r_ for r_ in M.zj if r_['h'] != 0 and r_['unit_i'] == sel and inn(r_['du'])], key=lambda r_: ser(r_['du']) * 10000 + r_['j'])
    rows = [dict(A='序号', B='日期', C='加工单号', D='原石品种', E='投料（吨）', F='产出（吨）', G='损耗（吨）', H='出成率', I='每吨加工费', J='加工费')]
    for k, r_ in enumerate(jg[:stmt102j.NB], 1):
        rows.append(dict(A=k, B=r_['du'], C=tx(r_.get('no')), D=M.pz[max(1, r_['raw_i']) - 1]['name'] if r_['qin_u'] else '', E=r_['qin_u'],
                         F=r_['qout_u'], G=r_['qin_u'] - r_['qout_u'], H=pct1(r_['qout_u'] / r_['qin_u']) if r_['qin_u'] else '',
                         I=r_['fee_u'] / r_['qin_u'] if r_['qin_u'] else '', J=r_['fee_u']))
    rows.append(dict(A='', B='合计', E=qin, F=qout, G=qin - qout, H=pct1(qout / qin) if qin else '', I=fee / qin if qin else '', J=fee))
    rows.append({})
    rows.append(dict(A='序号', B='品种／规格', C='类别', D='期初（吨）', E='进场（吨）', F='产出（吨）', G='投料（吨）', H='发货（吨）', I='盘盈盘亏',
                     J='期末（吨）'))
    for k, s_ in enumerate(stock[:stmt102j.NK], 1):
        rows.append(dict(A=k, B=s_['name'], C='原石' if s_['cat'] == 1 else '成品', D=s_['qo'], E=s_['q1'], F=s_['q3'], G=s_['q2'], H=s_['q4'],
                         I=s_['q5'], J=s_['qc']))
    rows.append({})
    rows.append(dict(A='序号', B='日期', C='摘要', D='说明', J='金额'))
    rows.append(dict(C='上期结转', D=f'{d0 - DAY:%Y-%m-%d} 欠的', J=p0))
    rows.append(dict(C='本期加工费', D='上面的加工明细', J=fee))
    for k, r_ in enumerate(fys[:stmt102j.NY], 1):
        rows.append(dict(A=k, B=r_['du'], C=tx(r_.get('memo')) or tx(r_.get('cat')), D=tx(r_.get('note')), J=-r_['h']))
    if abs(oth) > 0.005:
        rows.append(dict(C='其他往来', D='原石采购、运费等', J=oth))
    for k, r_ in enumerate(pays[:stmt102j.NP], 1):
        rows.append(dict(A=k, B=r_['du'], C=('退款（' if r_['h'] < 0 else '付款（') + M.acc[max(1, r_['acct_i']) - 1] + '）',
                         D=tx(r_.get('memo')), J=-r_['h']))
    rows.append(dict(C='期末应付', D='负数＝我们预付', J=p1))
    rows.append({})
    rows.append(dict(B='加工厂签章：', F='本公司签章：'))
    rows.append(dict(B='日期：', F='日期：'))
    x0 = stmt102j.JL0
    for n, want in enumerate(rows):
        x = x0 + n
        for col_ in 'ABCDEFGHIJ':
            ck.eq(f'{label} 加工对账 第{x}行 {col_}', B.v(JD, col_, x), want.get(col_, ''))
    ck.eq(f'{label} 加工对账 之后空着', B.v(JD, 'B', x0 + len(rows)), '')

def main():
    global CLEAN
    recalc, outdir = sys.argv[1], sys.argv[2]
    CLEAN = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        merged = os.path.join(outdir, '_merged_recalc.xlsx')
        for a in sys.argv:
            if a.startswith('--merged='):
                merged = a.split('=', 1)[1]
        def home_year(wb):                  # 示范: 首页 shows 本年 (1 月到最后一笔的月份)
            wb[HOME]['F4'] = '本年'
        info = build102j.main(outdir, recalc, fill=fill, fill_report=home_year, merged=merged)
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return 0
    ck = Check()
    if '--reuse' not in sys.argv:
        for k, view in enumerate(VIEWS):
            path = os.path.join(outdir, f'test102j_v{k + 1}.xlsx')
            info = build102j.recalc_merged(path, recalc, fill_for(view), fill_report_for(view))
            print(view[0], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '', flush=True)
            ck.eq(f'{view[0]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report102j.build_report(wb, ext=False)              # ROWS
    models = {}
    sheets = ENTRY_SHEETS[:-1] + [HOME, LR, ZC, YJ, CJ, JD, XH, YS, YF, DZ, ZB, FH, LS]
    for k, view in enumerate(VIEWS):
        st = view_settings(view)
        key = tuple(sorted((a, str(b)) for a, b in st.items()))
        B = Book(grab(os.path.join(outdir, f'test102j_v{k + 1}.xlsx'), sheets))
        if key not in models:
            models[key] = Model(st)
            check_entry(models[key], B, ck)
            check_flow(models[key], B, ck)
        M = models[key]
        V = M.view(view)
        check_view(M, V, B, ck, view[0], view)
    ck.report('A102 甲公司 test' + (' (clean)' if CLEAN else ''))
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
