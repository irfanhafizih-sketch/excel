"""Synthetic test of A100 (电梯公司：销售安装、维修保养、配件): 开账 2025-10-01, 录入本截止日期 2026-03-31.
Three companies (一般纳税人 / 小规模 / 待确认), six accounts, eight customers and five suppliers; 销售安装合同 (signed before 开账
with 开账时未收, 结算金额 different from 合同金额, 终止, own ratios, 9% 安装, signed after the entry 截止), 维保合同 (季付期末 started
before 开账, 月付期初, 半年付期初, 年付期末 invoiced in advance, 提前终止, 快到期, 月费合计 typed), 采购合同 (before 开账 with 开账时未付,
for a 销售合同, 外包安装 with 质保金, 配件框架协议 settled by 配件单, 全额预付), 收费单 / 配件单 (linked to contracts, standalone, no 单号,
before 开账, linked to another party's contract), 应收应付调整, 资金台帐 (receipts and payments by contract number or by the only
contract, refunds, transfers, 费用 by module, 往来), 电梯台账 (停保, 年检 due / past, a contract number that does not exist) and the
电子税务局 exports pasted as they are (title row, 基础信息 and 明细, the same invoice in both, pasted twice, 作废, 红字, before 开账,
names that do not match, one picked by hand, a company picked by hand), plus rows typed wrong.
Every auto column of the entry book (合同表右边、客户供应商、账户余额、收费单配件单合计、发票识别、提示) and every report sheet are compared
with an independent Python model, for three looks of the 首页: empty (2026-01-01..2026-03-31), 2025-10-01..2025-12-31 and
2026-02-01..2026-06-30 (later than the entry book's 截止日期).
usage: test100.py <recalc.py> <输出资料夹> [--reuse]
       test100.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import calendar
import datetime as dt
import math
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci
from layout100 import *
from presets100 import ACCOUNTS as PRE_ACC, CATS as PRE_CATS
import report100
from rbase100 import ROWS, HOME, YS, YF, HT, ZBJ, FPG, FPH, WBG, MK, ZB, N_KH, N_GY, N_XA, N_WB, N_CA, N_ACC, N_CAT, N_CO
import build100

D = dt.date
DAY = dt.timedelta(days=1)
OPEN = D(2025, 10, 1)
ASOF = D(2026, 3, 31)
TITLE = '示范电梯（假资料）'
CLEAN = False
WARN = 30
TERM0, WY0 = 3, 12
XP, CP = (0.3, 0.6, 0.07, 0.03), (0.3, 0.7, 0, 0)
CYC0, TM0 = 3, 0                     # 季付、期末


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


def keyof(v):
    s = tx(v).replace(' ', '').replace('　', '')
    return '#' + s if tx(v) else ''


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


MODS4 = ['销售安装', '维修保养', '配件', '公共']


def mod_index(v):
    return MODS4.index(tx(v)) + 1 if tx(v) in MODS4 else 0


def mod_name(i):
    return MODS4[i - 1] if i else ''


def first_pos(lst, v):
    """MATCH(v, lst, 0): 1-based position of the first equal item, 0 when not there"""
    for i, x in enumerate(lst, 1):
        if x == v and v != '':
            return i
    return 0


# ============================================================================= the made-up books
COS = [('甲公司', '甲电梯工程有限公司', '一般纳税人', 0.13, 0.06, 0.13, None),
       ('乙公司', '乙电梯服务有限公司', '小规模纳税人', 0.01, 0.01, 0.01, None),
       ('丙公司', '丙电梯配件有限公司', '待确认', None, None, None, '类型还没确认')]
ACC_OPEN = {'甲公司基本户': 300000, '乙公司基本户': 50000, '老板私户': 20000, '现金': 3000}
ACC_NO = {'甲公司基本户': '6222 0000 1111', '乙公司基本户': '6222 0000 2222'}

CUS = [  # name, 开票名称, 要发票, 账期, 期初应收, 期初未开票, 联系人
    ('东湖物业', '东湖物业服务有限公司', None, None, 60000, 28800, '王经理'),       # 开账时欠 WB-2401 第一季 28,800 + 别的 31,200
    ('南山置业', '南山置业集团有限公司', None, 2, 3900, None, None),               # 账期 2 个月；开账时欠 WB-2505 九月 3,900
    ('翠园物业', None, '是', None, 8000, 8000, None),                              # 发票购方「翠园物业服务股份有限公司」靠全称里有简称对上
    ('个人业主', None, '否', None, 1500, None, None),                              # 不要发票
    ('市一中', '某市第一中学', None, 6, None, None, '总务处'),                     # 账期 6 个月
    ('北辰置地', '北辰置地有限公司', None, None, None, None, None),
    ('金桂物业', '金桂物业服务股份有限公司', None, None, 210000, 195000, None),    # 开账前签的 XA-2501 欠 180,000、WB-2507 欠 15,000
    ('老客户', None, None, None, None, None, None),                               # 没有往来
]
SUP = [
    ('恒达电梯', '恒达电梯设备有限公司', None, None, 120000, 50000, '李总'),       # 开账前签的 CA-2401 欠 75,000、票还差 50,000
    ('安装队张三', None, '否', 1, None, None, None),
    ('配件商A', '上海安达电梯配件有限公司', None, None, None, None, None),
    ('五金店', None, '否', None, 600, None, None),
    ('检测所', '某市特种设备检测研究院', None, None, None, None, None),
]

XA_ROWS = [
    dict(no='XA-2501', date=D(2025, 8, 10), cus='金桂物业', proj='金桂花园 3 台', units=3, amt=900000, arr=D(2025, 9, 20),
         acc=D(2025, 11, 25), oc=180000, oi=180000, note='开账前签的：开账时欠到货款 180,000'),
    dict(no='XA-2502', date=D(2025, 11, 5), cus='南山置业', proj='南山中心 6 台', units=6, amt=1800000, arr=D(2026, 1, 10)),
    dict(no='XA-2503', date=D(2025, 10, 15), cus='北辰置地', proj='北辰广场 2 台', units=2, amt=500000, settle=480000, arr=D(2025, 12, 1),
         acc=D(2026, 1, 15), wy=2, note='结算少了 20,000；质保 2 个月'),
    dict(no='XA-2504', date=D(2025, 10, 20), cus='市一中', proj='教学楼 1 台', units=1, amt=300000, status='终止', note='只收了预付就不做了'),
    dict(no='XA-2505', date=D(2025, 12, 1), cus='北辰置地', co='乙公司', amt=200000, p=(0.5, 0.5, 0, 0), arr=D(2026, 2, 1),
         acc=D(2026, 2, 20), need='否', note='两个节点各 50%，不要票'),
    dict(no='XA-2506', date=D(2026, 2, 10), cus='南山置业', amt=400000, rate=0.09, note='只做安装 9%'),
    dict(no='XA-2507', date=D(2026, 4, 10), cus='翠园物业', amt=600000, arr=D(2026, 5, 20), note='录入本截止日期以后签的'),
]
XA_BAD = [
    dict(no='XA-2502', date=D(2026, 1, 1), cus='南山置业', amt=1000, hint='合同号重复'),
    dict(no='XA-2599', date=D(2026, 1, 5), cus='不存在的客户', amt=1000, hint='客户不在【客户】表'),
    dict(no='XA-2598', date=D(2026, 1, 5), cus='北辰置地', hint='没填合同金额'),
    dict(no='WB-2599', date=D(2026, 1, 6), cus='市一中', amt=1000, hint='合同号跟【维保合同】重复'),
]
WB_ROWS = [
    dict(no='WB-2401', cus='东湖物业', proj='东湖城 12 台', units=12, ufee=800, start=D(2025, 7, 1), end=D(2026, 6, 30), oc=28800, oi=28800,
         note='开账前开始的：第一季开账时还没收'),
    dict(no='WB-2501', date=D(2025, 10, 10), cus='东湖物业', proj='东湖二期 8 台', units=8, ufee=750, start=D(2025, 10, 15),
         end=D(2026, 10, 14), cyc='月付', tm='期初'),
    dict(no='WB-2502', cus='翠园物业', units=5, ufee=900, start=D(2025, 11, 1), end=D(2026, 10, 31), cyc='半年付', tm='期初'),
    dict(no='WB-2503', cus='市一中', co='乙公司', units=2, ufee=600, start=D(2025, 12, 10), end=D(2026, 12, 9), cyc='年付', tm='期末',
         note='年底收一次，发票先开了'),
    dict(no='WB-2504', cus='北辰置地', units=4, ufee=700, start=D(2025, 10, 1), end=D(2026, 9, 30), stop=D(2026, 2, 15), note='提前终止'),
    dict(no='WB-2505', cus='南山置业', units=6, ufee=650, start=D(2025, 4, 21), end=D(2026, 4, 20), cyc='月付', tm='期末', oc=3900,
         note='4 月 20 日到期'),
    dict(no='WB-2506', cus='个人业主', co='乙公司', units=1, ufee=300, start=D(2026, 1, 1), end=D(2026, 12, 31), tm='期初'),
    dict(no='WB-2507', cus='金桂物业', fee=5000, start=D(2025, 6, 1), end=D(2026, 5, 31), oc=15000, note='月费合计直接填'),
]
WB_BAD = [
    dict(no='WB-2599', cus='市一中', units=1, ufee=100, start=D(2026, 1, 1), end=D(2026, 12, 31), hint='合同号跟【销售安装合同】重复'),
    dict(no='WB-2598', cus='东湖物业', units=1, ufee=100, start=D(2026, 3, 1), end=D(2026, 2, 1), hint='终止日期早于起始日期'),
    dict(no='WB-2597', cus='东湖物业', start=D(2026, 1, 1), end=D(2026, 12, 31), hint='没填月费'),
]
CA_ROWS = [
    dict(no='CA-2401', date=D(2025, 3, 1), sup='恒达电梯', content='去年的设备合同', amt=1500000, p=(0.3, 0.6, 0.05, 0.05), arr=D(2025, 6, 1),
         acc=D(2025, 8, 1), oc=75000, oi=50000, note='开账前签的：开账时欠验收款 75,000，票还差 50,000'),
    dict(no='CA-2501', date=D(2025, 11, 10), sup='恒达电梯', xa='XA-2502', content='6 台电梯设备', amt=1080000, arr=D(2026, 1, 5)),
    dict(no='CA-2502', date=D(2025, 10, 20), sup='安装队张三', xa='XA-2503', content='外包安装', amt=60000, p=(0, 0, 0.9, 0.1),
         acc=D(2026, 1, 15)),
    dict(no='CA-2503', date=D(2025, 10, 1), sup='配件商A', mod='维修保养', content='配件框架协议（按单结算）', amt=0, p=(None, None, None, None)),
    dict(no='CA-2504', date=D(2026, 1, 5), sup='检测所', co='乙公司', mod='维修保养', content='年检检测', amt=24000, p=(1, 0, 0, 0), rate=0.06),
]
CA_BAD = [
    dict(no='CA-2501', date=D(2026, 1, 1), sup='恒达电梯', amt=100, hint='合同号重复'),
    dict(no='CA-2599', date=D(2026, 1, 2), sup='不存在的供应商', amt=100, hint='供应商不在【供应商】表'),
]
SF_ROWS = [
    dict(no='SF-2601', date=D(2025, 11, 12), cus='东湖物业', con='WB-2401', elev='E-0003', item='更换钢丝绳', qty=4, price=1200),
    dict(no='SF-2601', date=D(2025, 11, 12), cus='东湖物业', con='WB-2401', item='人工费', amt=800),
    dict(no='SF-2602', date=D(2025, 12, 3), cus='个人业主', item='维修门机', qty=1, price=1500),
    dict(no='SF-2603', date=D(2026, 1, 8), cus='翠园物业', item='卖配件：按钮', spec='BA-21', qty=10, price=85),
    dict(no='SF-2604', date=D(2026, 2, 2), cus='南山置业', con='XA-2502', item='增项：轿厢装潢', amt=36000),
    dict(no=None, date=D(2026, 3, 10), cus='市一中', item='临时维修', qty=1, price=600),
    dict(no='SF-2605', date=D(2025, 9, 20), cus='东湖物业', item='开账前的维修', qty=1, price=100, hint='（开账以前的'),
    dict(no='SF-2607', date=D(2026, 3, 25), cus='翠园物业', con='WB-2502', mod='配件', item='换控制板', amt=4200),
    dict(no='SF-2608', date=D(2026, 5, 6), cus='北辰置地', item='5 月的维修', qty=2, price=450),
]
SF_BAD = [
    dict(no='SF-2606', date=D(2026, 3, 20), cus='北辰置地', con='WB-2501', item='挂错合同', amt=500, hint='关联合同是别的客户的'),
    dict(no='SF-2609', date=D(2026, 3, 21), cus='不存在的客户', item='x', amt=100, hint='客户不在【客户】表'),
    dict(no='SF-2603', date=D(2026, 1, 8), cus='东湖物业', item='同单号不同客户', amt=100, hint='同一个单号前面那一行的客户不一样'),
]
PJ_ROWS = [
    dict(no='PJ-2601', date=D(2025, 11, 10), sup='五金店', item='钢丝绳', qty=4, price=600, use='WB-2401', elev='E-0003'),
    dict(no='PJ-2602', date=D(2025, 12, 5), sup='配件商A', ca='CA-2503', item='门机', qty=2, price=3500, use='XA-2502'),
    dict(no='PJ-2602', date=D(2025, 12, 5), sup='配件商A', ca='CA-2503', item='光幕', qty=3, price=800),
    dict(no='PJ-2603', date=D(2026, 1, 20), sup='配件商A', item='按钮', qty=20, price=40, use='WB-2502'),
    dict(no=None, date=D(2026, 2, 25), sup='五金店', item='螺丝', amt=180),
    dict(no='PJ-2605', date=D(2025, 9, 5), sup='五金店', item='开账前买的', amt=100, hint='（开账以前的'),
    dict(no='PJ-2606', date=D(2026, 3, 18), sup='恒达电梯', item='主板', amt=5000, mod='销售安装', use='XA-2506'),
]
PJ_BAD = [
    dict(no='PJ-2604', date=D(2026, 3, 5), sup='恒达电梯', ca='CA-2503', item='挂错合同', amt=5000, hint='采购合同是别的供应商的'),
    dict(no='PJ-2607', date=D(2026, 3, 6), sup='五金店', item='没金额', qty=2, hint='没有金额'),
]
TZ_ROWS = [
    dict(date=D(2026, 1, 31), side='应收', party='东湖物业', ref='WB-2401', amt=-500, kind='扣款', note='电梯困人扣款'),
    dict(date=D(2026, 2, 28), side='应收', party='南山置业', ref='XA-2502', amt=-20000, kind='折让'),
    dict(date=D(2026, 3, 15), side='应付', party='恒达电梯', ref='CA-2501', amt=3000, kind='结算差额'),
    dict(date=D(2026, 1, 10), side='应收', party='个人业主', ref='SF-2602', amt=-200, kind='坏账核销'),
    dict(date=D(2025, 12, 31), side='应收', party='北辰置地', ref=None, amt=-1000, kind='折让', note='没挂合同'),
]
TZ_BAD = [
    dict(date=D(2026, 3, 1), side=None, party='东湖物业', amt=100, hint='应收／应付要选'),
    dict(date=D(2026, 3, 2), side='应收', party='东湖物业', ref='XA-2502', amt=-100, hint='关联单号是别的单位的合同'),
]


def z(date, memo, inc=None, out=None, acct=None, cus=None, sup=None, peer=None, hint=None, **kw):
    r = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, cus=cus, sup=sup, peer=peer, hint=hint)
    r.update(kw)                       # cat / ref / mod typed over the light-green default
    return r


ZJ_ROWS = [
    z(D(2025, 9, 28), '开账前收的', 1000, cus='东湖物业', hint='（开账以前的'),
    z(D(2025, 10, 8), '收金桂 XA-2501 到货款', 100000, cus='金桂物业', ref='XA-2501'),
    z(D(2025, 10, 10), '付恒达去年的验收款', out=75000, sup='恒达电梯', ref='CA-2401'),
    z(D(2025, 10, 25), '收东湖城第一季维保费', 28800, cus='东湖物业', ref='WB-2401'),
    z(D(2025, 11, 15), '付恒达设备预付款', out=324000, sup='恒达电梯', ref='CA-2501'),
    z(D(2025, 11, 20), '收南山中心预付款', 540000, cus='南山置业', ref='XA-2502'),
    z(D(2025, 11, 20), '付五金店', out=2400, acct='现金', sup='五金店', ref='PJ-2601'),
    z(D(2025, 11, 30), '收北辰预付款', 150000, cus='北辰置地', ref='XA-2503'),
    z(D(2025, 12, 1), '提现', out=5000, peer='现金'),
    z(D(2025, 12, 15), '收市一中预付款', 90000, cus='市一中', ref='XA-2504'),
    z(D(2025, 12, 20), '收东湖二期 10～12 月', 18000, cus='东湖物业', ref='WB-2501'),
    z(D(2026, 1, 5), '收翠园维保费', 27000, cus='翠园物业', hint='注意：这个客户有几个合同'),
    z(D(2026, 1, 6), '付检测费', out=24000, acct='乙公司基本户', sup='检测所'),
    z(D(2026, 1, 15), '利息', 120, cat='利息收入'),
    z(D(2026, 1, 25), '付张三安装费', out=54000, sup='安装队张三'),
    z(D(2026, 2, 1), '私户转公户', out=50000, acct='老板私户', peer='甲公司基本户'),
    z(D(2026, 2, 1), '付配件商A', out=10000, sup='配件商A', ref='CA-2503'),
    z(D(2026, 2, 5), '买工具（配件业务用）', out=1500, cat='工具耗材', mod='配件'),
    z(D(2026, 2, 10), '收南山中心到货款', 1000000, cus='南山置业', ref='XA-2502'),
    z(D(2026, 2, 15), '收个人业主维修费', 1300, acct='微信', cus='个人业主', ref='SF-2602'),
    z(D(2026, 3, 5), '收北辰 XA-2505', 100000, acct='乙公司基本户', cus='北辰置地', ref='XA-2505'),
    z(D(2026, 3, 10), '付恒达设备到货款', out=500000, sup='恒达电梯', ref='CA-2501'),
    z(D(2026, 3, 12), '配件商A退款', 300, sup='配件商A', ref='PJ-2603'),
    z(D(2026, 3, 20), '收东湖', 5000, cus='东湖物业', hint='注意：这个客户有几个合同'),
    z(D(2026, 3, 28), '退南山多收的', out=2000, cus='南山置业', ref='XA-2502'),
    z(D(2026, 3, 30), '收金桂维保费', 15000, cus='金桂物业', ref='WB-2507'),
    z(D(2026, 3, 31), '股东投入', 100000, acct='乙公司基本户', cat='股东投入'),
    z(D(2026, 3, 31), '交投标保证金', out=20000, cat='押金保证金'),
    z(D(2026, 4, 15), '收南山中心（4 月）', 300000, cus='南山置业', ref='XA-2502'),
    z(D(2026, 5, 31), '收东湖城维保费', 50000, cus='东湖物业', ref='WB-2401'),
    z(D(2026, 6, 10), '收翠园 XA-2507 预付', 180000, cus='翠园物业', ref='XA-2507'),
]
for _y, _m in ((2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3), (2026, 4), (2026, 5), (2026, 6)):
    _e = D(_y, _m, calendar.monthrange(_y, _m)[1])
    ZJ_ROWS.append(z(_e, f'{_m}月维保人员工资', out=20000 + 500 * (_m % 3), cat='维保人员工资'))
    ZJ_ROWS.append(z(D(_y, _m, 5), f'{_m}月房租', out=5000, cat='房租水电'))
    ZJ_ROWS.append(z(D(_y, _m, 18), f'{_m}月油费', out=800 + 37 * _m, acct='现金' if _m % 2 else None, cat='车辆油费过路'))
    if _m in (1, 4, 10):
        ZJ_ROWS.append(z(D(_y, _m, 15), '交税', out=8000 + 100 * _m, cat='税费'))
ZJ_BAD = [
    z(D(2026, 1, 10), '收付都填了', 100, 100, cus='东湖物业', hint='一行只填收入或支出一边'),
    z(D(2026, 1, 11), '没分类', out=50, hint='收支类别没选'),
    z(D(2026, 1, 12), '客户写错', 100, cus='东湖物业公司', hint='客户不在【客户】表'),
    z(D(2026, 1, 13), '转给自己', out=100, acct='现金', peer='现金', hint='对方账户不对'),
    z(D(2026, 1, 14), '挂错合同', 100, cus='北辰置地', ref='XA-2502', hint='关联单号是别的单位的合同'),
    z('2026年1月15日', '日期写成字', 100, cus='东湖物业', hint='日期不对'),
]


def elevators():
    out = []
    n = 0
    for w in WB_ROWS:
        units = w.get('units') or 3
        if w['no'] == 'WB-2501':
            units -= 1                                   # 台账少登一台：合同上的台数不一样（注意）
        for j in range(units):
            n += 1
            insp = D(2026, 1, 10) + dt.timedelta(days=(n * 37) % 330)
            out.append(dict(no=f'E-{n:04d}', user=(w.get('proj') or w['cus']), addr=f'{w["cus"]} {j + 1} 号梯', con=w['no'],
                            brand=('通力', '日立', '三菱')[n % 3], model='乘客电梯', floors=f'{8 + n % 20}/{8 + n % 20}/{8 + n % 20}',
                            insp=insp))
    out[4]['state'] = '停保'
    out[4]['note'] = '业主自己找了别家'
    out.append(dict(no='3101000999', user='新接的单位', con=None, insp=D(2026, 8, 1), hint='注意：没挂维保合同'))
    return out


DT_BAD = [dict(no='E-0001', user='重复登的', con='WB-2401', hint='电梯编号重复'),
          dict(no='E-9001', user='合同号写错', con='WB-9999', hint='维保合同号在【维保合同】里找不到')]

# ---- invoices: (cells A.., pick, ref, copick, hint); ref=None → the light-green default stays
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
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, '304', None, goods, None, '项', 1, amt, amt, rate,
            tax, round(amt + tax, 2), '电子发票服务平台', kind, status, '是', '正常', '张会计', None]


def inv(cells, pick=None, ref=None, copick=None, hint=None):
    """ref=None keeps the light-green default (the party's only contract)"""
    return dict(cells=cells, pick=pick, ref=ref, copick=copick, hint=hint)


JIA, YI, BING = '甲电梯工程有限公司', '乙电梯服务有限公司', '丙电梯配件有限公司'
XX_ROWS = [
    inv(['全量发票查询（开具发票）导出'], ref=None),
    inv(BASIC, ref=None, hint='（表头）'),
    inv(b_row(1, '26310000000000000101', JIA, '东湖物业服务有限公司', '2025-10-20 10:12:00', 27169.81, 1630.19), ref='WB-2401'),
    inv(b_row(2, '26310000000000000102', JIA, '南山置业集团有限公司', '2025-11-25 09:00:00', 477876.11, 62123.89), ref='XA-2502'),
    inv(b_row(3, '26310000000000000103', JIA, '北辰置地有限公司', '2025-12-02 15:30:00', 132743.36, 17256.64), ref='XA-2503'),
    inv(b_row(4, '26310000000000000104', JIA, '翠园物业服务股份有限公司', '2026-01-06 11:00:00', 25471.7, 1528.3, PP), ref='WB-2502'),
    inv(b_row(5, '26310000000000000105', JIA, '南山置业集团有限公司', '2026-01-15 11:00:00', 1000, 130, PP, '已作废'), ref='XA-2502',
        hint='（作废的票'),
    inv(b_row(6, '26310000000000000106', JIA, '南山置业集团有限公司', '2026-03-01 08:30:00', -4424.78, -575.22), ref='XA-2502'),
    inv(b_row(7, '26310000000000000107', JIA, '金桂物业服务股份有限公司', '2025-09-15 08:30:00', 88495.58, 11504.42), ref=None,
        hint='（开账以前开的票'),
    inv(b_row(8, '26310000000000000108', JIA, '市一中后勤', '2026-03-12 14:00:00', 530.97, 69.03, PP), pick='市一中', ref=None,
        hint='注意：这家有几个合同'),
    inv(b_row(9, '26310000000000000109', YI, '某市第一中学', '2026-01-10 10:00:00', 14257.43, 142.57, PP), ref='WB-2503'),
    inv(b_row(10, '26310000000000000110', '丙电梯配件公司（旧名）', '翠园物业服务股份有限公司', '2026-02-14 10:00:00', 2000, 260, PP),
        copick='丙公司', ref=None, hint='注意：这家有几个合同'),
    inv(b_row(11, '26310000000000000102', JIA, '南山置业集团有限公司', '2025-11-25 09:00:00', 477876.11, 62123.89), ref='XA-2502',
        hint='（重复贴的'),
    inv(b_row(12, '26310000000000000112', JIA, '北辰置地有限公司', '2026-04-20 10:00:00', 9433.96, 566.04, PP), ref='WB-2504'),
]
XX_DETAIL = [
    inv([None]),
    inv(['发票明细导出']),
    inv(DETAIL, ref=None, hint='（表头）'),
    inv(d_row(1, '26310000000000000101', JIA, '东湖物业服务有限公司', '2025-10-20 10:12:00', '*现代服务*电梯维保费', 27169.81, '6%', 1630.19),
        ref='WB-2401', hint='（这张票的基础信息已经贴了'),
    inv(d_row(2, '26310000000000000113', JIA, '东湖物业服务有限公司', '2026-02-05 09:00:00', '*修理修配劳务*更换钢丝绳', 4247.79, '13%', 552.21),
        ref='SF-2601'),
    inv(d_row(3, '26310000000000000113', JIA, '东湖物业服务有限公司', '2026-02-05 09:00:00', '*修理修配劳务*人工费', 707.96, '13%', 92.04),
        ref='SF-2601'),
    inv(d_row(4, '26310000000000000114', YI, '个人业主', '2026-03-03 09:00:00', '*现代服务*电梯维保费', 297.03, '1%', 2.97, PP), ref='WB-2506',
        hint='注意：这家在【客户】表设的是不要发票'),
    inv(d_row(5, '26310000000000000113', JIA, '东湖物业服务有限公司', '2026-02-05 09:00:00', '*修理修配劳务*更换钢丝绳', 4247.79, '13%', 552.21),
        ref='SF-2601', hint='（重复贴的'),
]
XX_BAD = [
    inv(b_row(13, '26310000000000000115', JIA, '某某不认识的单位', '2026-02-20 10:00:00', 943.4, 56.6, PP), ref=None, hint='购方名称对不上客户'),
    inv(b_row(14, '26310000000000000116', '丁公司', '东湖物业服务有限公司', '2026-02-21 10:00:00', 943.4, 56.6, PP), ref='WB-2501',
        hint='销方名称对不上我们的公司'),
]
JX_ROWS = [
    inv(BASIC, ref=None, hint='（表头）'),
    inv(b_row(1, '26440000000000000201', '恒达电梯设备有限公司', JIA, '2025-12-01 10:00:00', 44247.79, 5752.21), ref='CA-2401'),
    inv(b_row(2, '26440000000000000202', '恒达电梯设备有限公司', JIA, '2025-11-16 10:00:00', 286725.66, 37274.34), ref='CA-2501'),
    inv(b_row(3, '26440000000000000203', '上海安达电梯配件有限公司', JIA, '2025-12-06 10:00:00', 8318.58, 1081.42)),
    inv(b_row(4, '26440000000000000204', '某市特种设备检测研究院', YI, '2026-01-06 10:00:00', 22641.51, 1358.49)),
    inv(b_row(5, '26440000000000000205', '恒达电梯设备有限公司', JIA, '2026-03-12 10:00:00', 442477.88, 57522.12), ref='CA-2501'),
]
JX_DETAIL = [
    inv(DETAIL, ref=None, hint='（表头）'),
    inv(d_row(1, '26440000000000000206', '上海安达电梯配件有限公司', JIA, '2026-01-21 10:00:00', '*电梯配件*按钮', 707.96, '13%', 92.04),
        ref='PJ-2603'),
]
JX_BAD = [
    inv(b_row(6, '26440000000000000207', '不认识的公司', JIA, '2026-02-01 10:00:00', 100, 13), ref=None, hint='销方名称对不上供应商'),
]


def data():
    bad = lambda lst: [] if CLEAN else lst
    return dict(xa=XA_ROWS + bad(XA_BAD), wb=WB_ROWS + bad(WB_BAD), ca=CA_ROWS + bad(CA_BAD), sf=SF_ROWS + bad(SF_BAD),
                pj=PJ_ROWS + bad(PJ_BAD), tz=TZ_ROWS + bad(TZ_BAD), zj=ZJ_ROWS + bad(ZJ_BAD), dt=elevators() + bad(DT_BAD),
                xx=XX_ROWS + bad(XX_BAD) + XX_DETAIL, jx=JX_ROWS + bad(JX_BAD) + JX_DETAIL)


# ============================================================================= write them into the entry book
def fill(wb):
    d = data()
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = TITLE
    jc[f'B{SET["open"]}'] = OPEN
    jc[f'B{SET["asof"]}'] = ASOF
    for i, row in enumerate(COS):
        for k, v in zip(['name', 'full', 'ttype', 'r1', 'r2', 'r3', 'note'], row):
            jc[f'{COc[k]}{CO0 + i}'] = v
    for i, a in enumerate(PRE_ACC):
        jc[f'{ACCc["open"]}{ACC0 + i}'] = ACC_OPEN.get(a[0])
        jc[f'{ACCc["no"]}{ACC0 + i}'] = ACC_NO.get(a[0])
    for sh, lst in ((KH, CUS), (GY, SUP)):
        ws = wb[sh]
        for i, p in enumerate(lst):
            for k, v in zip(['name', 'inv_name', 'need', 'term', 'open', 'inv0', 'contact'], p):
                ws[f'{PTc[k]}{R0 + i}'] = v

    def put(sh, C, rows, keys, extra=None):
        ws = wb[sh]
        for i, r in enumerate(rows):
            x = R0 + i
            for k in keys:
                if k in r:
                    ws[f'{C[k]}{x}'] = r[k]
            if extra:
                extra(ws, x, r)

    def ratios(ws, x, r, C):
        if 'p' in r:
            for k, v in zip(('p1', 'p2', 'p3', 'p4'), r['p']):
                ws[f'{C[k]}{x}'] = v
        if 'rate' in r:
            ws[f'{C["rate"]}{x}'] = r['rate']
    put(XA, XAc, d['xa'], XA_INPUT, lambda ws, x, r: ratios(ws, x, r, XAc))
    put(CA, CAc, d['ca'], CA_INPUT, lambda ws, x, r: ratios(ws, x, r, CAc))
    put(WB, WBc, d['wb'], WB_INPUT + ['fee', 'rate'])
    put(DT, DTc, d['dt'], DT_INPUT)
    put(SF, SFc, d['sf'], SF_INPUT + ['amt', 'rate'])
    put(PJ, PJc, d['pj'], PJ_INPUT + ['amt', 'rate'])
    put(TZ, TZc, d['tz'], TZ_INPUT)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ['cat', 'ref', 'mod'])
    for sh, rows in ((XX, d['xx']), (JX, d['jx'])):
        ws = wb[sh]
        for i, r in enumerate(rows):
            x = R0 + i
            for j, v in enumerate(r['cells']):
                ws.cell(x, 1 + j, v)
            if r['pick']:
                ws[f'{FPc["pick"]}{x}'] = r['pick']
            if r['copick']:
                ws[f'{FPc["copick"]}{x}'] = r['copick']
            if r['ref'] is not None:
                ws[f'{FPc["ref"]}{x}'] = r['ref'] or None


VIEWS = [('首页空着', None, None), ('2025年第四季度', D(2025, 10, 1), D(2025, 12, 31)), ('2026-02-01～06-30', D(2026, 2, 1), D(2026, 6, 30))]


def fill_report_for(view):
    def f(wb):
        ws = wb[HOME]
        ws['B4'] = view[1]
        ws['D4'] = view[2]
    return f


# ============================================================================= the model
class Model:
    def __init__(self):
        self.d = data()
        self.co = [c[0] for c in COS] + [None] * (N_CO - len(COS))
        self.co_full = [c[1] for c in COS] + [None] * (N_CO - len(COS))
        self.co_rates = [c[3:6] for c in COS] + [(None, None, None)] * (N_CO - len(COS))
        self.acc = [a[0] for a in PRE_ACC] + [None] * (N_ACC - len(PRE_ACC))
        self.acc_co = [a[1] for a in PRE_ACC] + [None] * (N_ACC - len(PRE_ACC))
        self.cat = [c[0] for c in PRE_CATS] + [None] * (N_CAT - len(PRE_CATS))
        self.cat_type = {c[0]: CT[c[1]] for c in PRE_CATS}
        self.cat_mod = {c[0]: c[2] or '' for c in PRE_CATS}
        self.parties()
        self.contracts()
        self.slips()
        self.adjust()
        self.cash()
        self.invoices()
        self.elevators()

    # ---------------------------------------------------------------- 客户、供应商
    def parties(self):
        def mk(lst, n):
            out = []
            for i in range(n):
                p = lst[i] if i < len(lst) else (None,) * 7
                name, inv_name, need, term, open_, inv0, contact = p
                out.append(dict(i=i + 1, name=name, inv_name=inv_name, need_u=0 if tx(need) == '否' else 1, term_u=term if isnum(term) else TERM0,
                                open=N(open_), inv0=N(inv0), contact=tx(contact), nm_u=tx(inv_name) or tx(name)))
            return out
        self.kh = mk(CUS, N_KH)
        self.gy = mk(SUP, N_GY)
        self.kh_names = [tx(p['name']) for p in self.kh]
        self.gy_names = [tx(p['name']) for p in self.gy]

    def pidx(self, side, v):
        return first_pos(self.kh_names if side == 1 else self.gy_names, tx(v)) if tx(v) else 0

    def party(self, side, i):
        return (self.kh if side == 1 else self.gy)[i - 1]

    def co_idx(self, v):
        if tx(v) == '':
            return 1 if self.co[0] else 0
        return first_pos([tx(x) for x in self.co], tx(v))

    # ---------------------------------------------------------------- contracts
    def contracts(self):
        self.xa = self.ms(self.d['xa'], 1)
        self.ca = self.ms(self.d['ca'], 2)
        self.wb = self.wbs(self.d['wb'])
        xk, wk = [r['key'] for r in self.xa], [r['key'] for r in self.wb]
        for r in self.xa:
            r['dupx'] = 1 if r['key'] and r['key'] in wk else 0
        for r in self.wb:
            r['dupx'] = 1 if r['key'] and r['key'] in xk else 0
        for r in self.xa:
            r['ok'] = 1 if (r['key'] and r['first'] and not r['dupx'] and r['date_u'] and r['pi'] and isnum(r.get('amt'))) else 0
        for r in self.ca:
            r['ok'] = 1 if (r['key'] and r['first'] and r['date_u'] and r['pi'] and isnum(r.get('amt'))) else 0
        for r in self.wb:
            r['ok'] = 1 if (r['key'] and r['first'] and not r['dupx'] and r['pi'] and r['S'] and r['E'] and r['E'] >= r['S']
                            and isnum(r['fee'])) else 0
            r['pre'] = self.wb_amt(r, OPEN - DAY) if r['ok'] else 0
        for r in self.xa + self.ca:
            if not r['ok']:
                r['pre'] = 0
        self.keys = {'xa': xk, 'wb': wk, 'ca': [r['key'] for r in self.ca]}
        for side, lst in ((1, self.kh), (2, self.gy)):
            cons = (self.xa + self.wb) if side == 1 else self.ca
            for p in lst:
                mine = [r for r in cons if r['ok'] and r['pi'] == p['i']]
                p['ncon'] = len(mine)
                p['con1'] = tx(mine[0]['no']) if len(mine) == 1 else ''

    def ms(self, rows, side):
        keys = [keyof(r.get('no')) for r in rows]
        out = []
        for i, r0 in enumerate(rows, 1):
            r = dict(r0)
            r['i'], r['side'], r['typ'] = i, side, 1 if side == 1 else 3
            r['key'] = keys[i - 1]
            r['first'] = 1 if r['key'] and keys.index(r['key']) == i - 1 else 0
            r['date_u'] = r.get('date') if isinstance(r.get('date'), D) else 0
            r['pi'] = self.pidx(side, r.get('cus' if side == 1 else 'sup'))
            r['co_i'] = self.co_idx(r.get('co'))
            used = tx(r.get('no')) != ''
            p = self.party(side, r['pi']) if r['pi'] else None
            nd = tx(r.get('need'))
            r['need_u'] = 0 if not r['pi'] else (0 if nd == '否' else 1 if nd == '是' else p['need_u'])
            r['term_u'] = r['term'] if isnum(r.get('term')) else (p['term_u'] if p else TERM0)
            r['base'] = r['settle'] if isnum(r.get('settle')) else N(r.get('amt'))
            ps = r['p'] if 'p' in r else ((XP if side == 1 else CP) if used else ('', '', '', ''))
            amt = N(r.get('amt'))
            r['a1'] = xr(amt * pct(ps[0]))
            r['a2'] = xr(amt * pct(ps[1]))
            r['a4'] = xr(r['base'] * pct(ps[3]))
            r['a3'] = xr(r['base'] - r['a1'] - r['a2'] - r['a4'])
            r['d1'] = r['date_u']
            r['d2'] = r.get('arr') or 0
            r['d3'] = r.get('acc') or 0
            r['d4'] = edate(r['d3'], r['wy'] if isnum(r.get('wy')) else WY0) if (r['d3'] and tx(r.get('status')) != '终止') else 0
            r['pre'] = sum(r[f'a{j}'] for j in (1, 2, 3) if r[f'd{j}'] and r[f'd{j}'] < OPEN)
            early = r['date_u'] and r['date_u'] < OPEN
            r['ocu'] = N(r.get('oc')) if early else 0
            r['oiu'] = N(r.get('oi')) if early else 0
            if 'rate' in r:
                rate = r['rate']
            elif side == 1:
                rr = self.co_rates[r['co_i'] - 1][0] if r['co_i'] else None
                rate = rr if (used and rr is not None) else ''
            else:
                rate = 0.13 if used else ''
            r['rate_u'] = rate_of(rate)
            r['mod_i'] = 1 if side == 1 else (1 if tx(r.get('mod')) == '' else mod_index(r.get('mod')))
            r['xa_key'] = keyof(r.get('xa')) if side == 2 else ''
            r['ret_bad'] = 1 if (r['d4'] and r['d4'] < OPEN) else 0
            out.append(r)
        return out

    def wbs(self, rows):
        keys = [keyof(r.get('no')) for r in rows]
        out = []
        for i, r0 in enumerate(rows, 1):
            r = dict(r0)
            r['i'], r['side'], r['typ'] = i, 1, 2
            r['key'] = keys[i - 1]
            r['first'] = 1 if r['key'] and keys.index(r['key']) == i - 1 else 0
            r['pi'] = self.pidx(1, r.get('cus'))
            r['co_i'] = self.co_idx(r.get('co'))
            p = self.party(1, r['pi']) if r['pi'] else None
            nd = tx(r.get('need'))
            r['need_u'] = 0 if not r['pi'] else (0 if nd == '否' else 1 if nd == '是' else p['need_u'])
            r['term_u'] = r['term'] if isnum(r.get('term')) else (p['term_u'] if p else TERM0)
            used = tx(r.get('no')) != ''
            if 'fee' not in r:
                r['fee'] = xr(r['units'] * r['ufee']) if isnum(r.get('units')) and isnum(r.get('ufee')) else ''
            if 'rate' in r:
                rate = r['rate']
            else:
                rr = self.co_rates[r['co_i'] - 1][1] if r['co_i'] else None
                rate = rr if (used and rr is not None) else ''
            r['rate_u'] = rate_of(rate)
            S = r.get('start') if isinstance(r.get('start'), D) else 0
            end = r.get('end') if isinstance(r.get('end'), D) else None
            stop = r.get('stop') if isinstance(r.get('stop'), D) else None
            E = 0 if (not S or end is None) else (max(stop, S) if (stop and stop < end) else end)
            r['S'], r['E'], r['end0'] = S, E, end or 0
            r['k'] = CYC.get(tx(r.get('cyc')), CYC0) if tx(r.get('cyc')) else CYC0
            r['tmu'] = 1 if tx(r.get('tm')) == '期初' else (0 if tx(r.get('tm')) == '期末' else TM0)
            if S and E and E >= S:
                m = 1
                while edate(S, m) < E + DAY:
                    m += 1
                r['M'] = m
            else:
                r['M'] = 0
            r['N'] = math.ceil(r['M'] / r['k']) if r['M'] else 0
            r['fee_u'] = r['fee'] if isnum(r['fee']) else 0
            bills = []
            for j in range(r['N']):
                ps = edate(S, j * r['k'])
                pe = min(edate(S, (j + 1) * r['k']) - DAY, E)
                bills.append(ps if r['tmu'] else pe)
            r['bills'] = bills
            early = S and S < OPEN
            r['ocu'] = N(r.get('oc')) if early else 0
            r['oiu'] = N(r.get('oi')) if early else 0
            r['date_u'] = r.get('date') if isinstance(r.get('date'), D) else 0
            r['sdate'] = r['date_u'] or S
            r['mod_i'] = 2
            out.append(r)
        return out

    @staticmethod
    def wb_n(r, d):
        if r['N'] <= 0 or not r['S'] or d < r['S']:
            return 0
        return sum(1 for b in r['bills'] if b <= d)

    def wb_amt(self, r, d):
        return xr(r['fee_u'] * min(self.wb_n(r, d) * r['k'], r['M']))

    def own(self, r, x):
        """contract amounts billed by day x (after 开账; the opening part is ocu)"""
        if not r['ok']:
            return 0
        if r['typ'] == 2:
            return max(0, self.wb_amt(r, x) - r['pre'])
        return sum(r[f'a{j}'] for j in (1, 2, 3, 4) if r[f'd{j}'] and OPEN <= r[f'd{j}'] <= x)

    # ---------------------------------------------------------------- 收费单 / 配件单
    def slips(self):
        self.sf = self.slip_rows(self.d['sf'], 1)
        self.pj = self.slip_rows(self.d['pj'], 2)
        self.keys['sf'] = [r['key'] for r in self.sf]
        self.keys['pj'] = [r['key'] for r in self.pj]

    def slip_rows(self, rows, side):
        out = []
        for i, r0 in enumerate(rows):
            r = dict(r0)
            x = R0 + i
            r['row'] = x
            r['used'] = bool(tx(r.get('no')) or r.get('date') or tx(r.get('cus' if side == 1 else 'sup')) or tx(r.get('item')))
            r['date_u'] = r['date'] if isinstance(r.get('date'), D) else 0
            r['pi'] = self.pidx(side, r.get('cus' if side == 1 else 'sup'))
            r['key'] = keyof(r['no']) if tx(r.get('no')) else f'#行{x}'
            ck = keyof(r.get('con' if side == 1 else 'ca'))
            r['ck'] = ck
            lt, lp, owner = 0, 0, None
            if ck and r['pi']:
                if side == 1:
                    p1 = first_pos(self.keys['xa'], ck)
                    p2 = first_pos(self.keys['wb'], ck)
                    if p1 and self.xa[p1 - 1]['pi'] == r['pi']:
                        lt, lp, owner = 1, p1, self.xa[p1 - 1]
                    elif p2 and self.wb[p2 - 1]['pi'] == r['pi']:
                        lt, lp, owner = 2, p2, self.wb[p2 - 1]
                else:
                    p1 = first_pos(self.keys['ca'], ck)
                    if p1 and self.ca[p1 - 1]['pi'] == r['pi']:
                        lt, lp, owner = 1, p1, self.ca[p1 - 1]
            r['lt'], r['lp'] = lt, lp
            r['lk'] = ck if lt else ''
            r['own'] = r['lk'] or r['key']
            if side == 2:
                uk = keyof(r.get('use'))
                r['use_k'] = uk if uk and (uk in self.keys['xa'] or uk in self.keys['wb']) else ''
            r['co_i'] = self.co_idx(r.get('co')) if tx(r.get('co')) else (owner['co_i'] if owner else (1 if self.co[0] else 0))
            if tx(r.get('mod')):
                r['mod_i'] = mod_index(r.get('mod'))
            elif side == 1:
                r['mod_i'] = lt if lt else 3
            else:
                r['mod_i'] = (1 if r['use_k'] in self.keys['xa'] else 2) if r['use_k'] else 2
            p = self.party(side, r['pi']) if r['pi'] else None
            nd = tx(r.get('need'))
            own_need = 0 if not r['pi'] else (0 if nd == '否' else 1 if nd == '是' else p['need_u'])
            own_term = r['term'] if isnum(r.get('term')) else (p['term_u'] if p else TERM0)
            r['need_u'] = owner['need_u'] if owner else own_need
            r['term_u'] = owner['term_u'] if owner else own_term
            if 'amt' in r:
                amt = r['amt']
            else:
                amt = xr(r['qty'] * r['price']) if isnum(r.get('qty')) and isnum(r.get('price')) else ''
            r['amt_v'] = amt
            r['amt_u'] = amt if isnum(amt) else 0
            if 'rate' in r:
                rate = r['rate']
            elif side == 1:
                if r['used'] and r['co_i'] and r['mod_i']:
                    v = self.co_rates[r['co_i'] - 1][min(r['mod_i'], 3) - 1]
                    rate = '' if v is None else v
                else:
                    rate = ''
            else:
                rate = 0.13 if r['used'] else ''
            r['rate_v'] = rate
            r['rate_u'] = rate_of(rate)
            r['due'] = edate(r['date_u'], r['term_u']) if r['date_u'] else 0
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['pi'] and isnum(amt)) else 0
            out.append(r)
        keys = [r['key'] for r in out]
        for r in out:
            r['first'] = 1 if keys.index(r['key']) == out.index(r) else 0
        return out

    # ---------------------------------------------------------------- items a 关联单号 points at
    def item(self, side, key):
        """(item key, item party, module, company, on a contract, need, term) of the first contract / slip with this key"""
        if not key:
            return None
        if side == 1:
            for typ, lst in (('xa', self.xa), ('wb', self.wb), ('sf', self.sf)):
                p = first_pos(self.keys[typ], key)
                if p:
                    r = lst[p - 1]
                    if typ == 'sf':
                        return dict(ik=r['own'], pi=r['pi'], mod=r['mod_i'], co=r['co_i'], con=r['lt'], need=r['need_u'], term=r['term_u'])
                    return dict(ik=r['key'], pi=r['pi'], mod=1 if typ == 'xa' else 2, co=r['co_i'], con=1, need=r['need_u'], term=r['term_u'])
        else:
            for typ, lst in (('ca', self.ca), ('pj', self.pj)):
                p = first_pos(self.keys[typ], key)
                if p:
                    r = lst[p - 1]
                    if typ == 'pj':
                        return dict(ik=r['own'], pi=r['pi'], mod=r['mod_i'], co=r['co_i'], con=r['lt'], need=r['need_u'], term=r['term_u'])
                    return dict(ik=r['key'], pi=r['pi'], mod=r['mod_i'], co=r['co_i'], con=1, need=r['need_u'], term=r['term_u'])
        return None

    # ---------------------------------------------------------------- 应收应付调整
    def adjust(self):
        self.tz = []
        for r0 in self.d['tz']:
            r = dict(r0)
            r['date_u'] = r['date'] if isinstance(r.get('date'), D) else 0
            r['sd'] = {'应收': 1, '应付': 2}.get(tx(r.get('side')), 0)
            r['pi'] = self.pidx(r['sd'], r.get('party')) if r['sd'] else 0
            r['key'] = keyof(r.get('ref'))
            it = self.item(r['sd'], r['key']) if r['sd'] else None
            r['ipi'] = it['pi'] if it else 0
            good = it and it['pi'] > 0 and it['pi'] == r['pi']
            r['ik'] = it['ik'] if good else ''
            r['ink'] = it['con'] if good else 0
            r['mod_i'] = it['mod'] if good else 0
            p = self.party(r['sd'], r['pi']) if r['pi'] else None
            r['need_u'] = it['need'] if good else (p['need_u'] if p else 0)
            r['term_u'] = it['term'] if good else (p['term_u'] if p else TERM0)
            r['due'] = edate(r['date_u'], r['term_u']) if r['date_u'] else 0
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['sd'] and r['pi'] and isnum(r.get('amt'))) else 0
            r['amt_u'] = r['amt'] if r['ok'] else 0
            self.tz.append(r)

    # ---------------------------------------------------------------- 资金台帐
    def cash(self):
        self.zj = []
        run = {}
        for i, r0 in enumerate(self.d['zj']):
            r = dict(r0)
            r['row'] = R0 + i
            r['date_u'] = r['date'] if isinstance(r.get('date'), D) else 0
            r['acct_i'] = (1 if self.acc[0] else 0) if not tx(r.get('acct')) else first_pos([tx(a) for a in self.acc], tx(r['acct']))
            r['cus_i'] = self.pidx(1, r.get('cus'))
            r['sup_i'] = self.pidx(2, r.get('sup'))
            if 'cat' in r0:
                cat = r0['cat']
            else:
                cat = '内部转账' if tx(r.get('peer')) else '收客户款' if tx(r.get('cus')) else '付供应商款' if tx(r.get('sup')) else ''
            r['cat_v'] = cat
            r['cat_i'] = first_pos([tx(c) for c in self.cat], tx(cat)) if tx(cat) else 0
            r['ct'] = self.cat_type.get(tx(cat), 0) if r['cat_i'] else 0
            pi = first_pos([tx(a) for a in self.acc], tx(r.get('peer'))) if tx(r.get('peer')) else 0
            r['peer_i'] = 0 if pi == r['acct_i'] else pi
            if 'ref' in r0:
                ref = r0['ref']
            else:
                ref = ''
                if r['ct'] == 1 and r['cus_i'] and self.kh[r['cus_i'] - 1]['ncon'] == 1:
                    ref = self.kh[r['cus_i'] - 1]['con1']
                if r['ct'] == 2 and r['sup_i'] and self.gy[r['sup_i'] - 1]['ncon'] == 1:
                    ref = self.gy[r['sup_i'] - 1]['con1']
            r['ref_v'] = ref
            r['key'] = keyof(ref)
            side = r['ct'] if r['ct'] in (1, 2) else 0
            it = self.item(side, r['key']) if side else None
            r['ipi'] = it['pi'] if it else 0
            party = r['cus_i'] if r['ct'] == 1 else r['sup_i']
            good = it and it['pi'] > 0 and it['pi'] == party
            r['ik'] = it['ik'] if good else ''
            r['imod'] = it['mod'] if good else 0
            if 'mod' in r0:
                mod = r0['mod']
            else:
                mod = mod_name(r['imod']) if r['imod'] else (self.cat_mod.get(tx(cat), '') if r['cat_i'] else '')
            r['mod_v'] = mod
            r['mod_i'] = mod_index(mod)
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['acct_i'] and (N(r.get('inc')) != 0 or N(r.get('out')) != 0)) else 0
            r['net'] = N(r.get('inc')) - N(r.get('out')) if r['ok'] else 0
            r['recv'] = r['net'] if (r['ct'] == 1 and r['cus_i']) else 0
            r['paid'] = -r['net'] if (r['ct'] == 2 and r['sup_i']) else 0
            r['exp'] = -r['net'] if r['ct'] == 3 else 0
            if r['ok']:
                a = r['acct_i']
                run[a] = run.get(a, 0) + r['net']
                if r['peer_i']:
                    run[r['peer_i']] = run.get(r['peer_i'], 0) - r['net']
                r['bal'] = xr(N(ACC_OPEN.get(self.acc[a - 1])) + run[a])
            else:
                r['bal'] = ''
            self.zj.append(r)

    # ---------------------------------------------------------------- 发票
    def invoices(self):
        self.xx = self.inv_rows(self.d['xx'], 1)
        self.jx = self.inv_rows(self.d['jx'], 2)

    def inv_rows(self, rows, side):
        out = []
        pos = dict(FP_DEFAULT)
        seen_dkey = []
        names = self.kh_names if side == 1 else self.gy_names
        plist = self.kh if side == 1 else self.gy
        for i, r0 in enumerate(rows):
            r = dict(r0)
            cells = list(r['cells']) + [None] * 27
            cells = cells[:27]
            vals = [tx(c) if not isnum(c) else c for c in cells]
            r['is_hdr'] = 1 if ('开票日期' in vals and ('金额' in vals or '价税合计' in vals)) else 0
            if r['is_hdr']:
                for k, lst in FP_NAMES.items():
                    pos[k] = 0
                    for nm_ in lst:
                        if nm_ in vals:
                            pos[k] = vals.index(nm_) + 1
                            break
            r['pos'] = dict(pos)
            v = lambda k: cells[pos[k] - 1] if pos[k] else None
            hdr = r['is_hdr']
            raw = '' if hdr else (tx(v('no')) if tx(v('no')) else tx(tx(v('code')) + tx(v('no2'))))
            r['no'] = '#' + raw if raw else ''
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
            out.append(r)
        for r in out:
            r['basic'] = 1 if (r['fmt'] == '明细' and any(o['no'] == r['no'] and o['fmt'] == '基础' and o['data'] for o in out)) else 0
            r['use'] = 1 if (r['data'] and isinstance(r['date_u'], D) and r['date_u'] >= OPEN and not r['void'] and not r['dup']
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
            cp = tx(r['copick'])
            if not r['data']:
                r['co_i'] = 0
            elif cp:
                r['co_i'] = first_pos([tx(c) for c in self.co], cp)
            elif r['ours'] == '':
                r['co_i'] = 0
            else:
                r['co_i'] = first_pos([tx(c) for c in self.co_full], r['ours']) or first_pos([tx(c) for c in self.co], r['ours'])
            if r['ref'] is None:
                p = plist[r['party_i'] - 1] if r['party_i'] else None
                ref = p['con1'] if (p and p['ncon'] == 1) else ''
            else:
                ref = r['ref']
            r['ref_v'] = ref
            r['rkey'] = keyof(ref)
            it = self.item(side, r['rkey'])
            r['ipi'] = it['pi'] if it else 0
            good = it and it['pi'] > 0 and it['pi'] == r['party_i']
            r['ik'] = it['ik'] if good else ''
            r['mod_i'] = it['mod'] if good else 0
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

    # ---------------------------------------------------------------- 电梯台账
    def elevators(self):
        self.dt = []
        nks = [tx(r.get('no')) for r in self.d['dt']]
        for i, r0 in enumerate(self.d['dt']):
            r = dict(r0)
            r['ok'] = 1 if tx(r.get('no')) else 0
            r['key'] = keyof(r.get('con'))
            r['wb_i'] = first_pos(self.keys['wb'], r['key']) if r['key'] else 0
            r['first'] = 1 if (r['ok'] and nks.index(tx(r['no'])) == i) else 0
            w = self.wb[r['wb_i'] - 1] if r['wb_i'] else None
            r['act'] = 1 if (r['ok'] and tx(r.get('state')) != '停保' and w and w['ok']) else 0
            r['cus'] = tx(w['cus']) if w else ''
            r['cend'] = (w['E'] or '') if w else ''
            self.dt.append(r)
        for w in self.wb:
            w['cnt'] = sum(1 for e in self.dt if e['act'] and e['key'] == w['key']) if w['ok'] else ''

    # ---------------------------------------------------------------- sums the contracts need
    def ext(self, r, x):
        side = r['side']
        sl = self.sf if side == 1 else self.pj
        return (sum(s['amt_u'] for s in sl if s['own'] == r['key'] and s['ok'] and s['date_u'] <= x)
                + sum(t['amt_u'] for t in self.tz if t['ik'] == r['key'] and t['sd'] == side and t['date_u'] and t['date_u'] <= x))

    def got(self, r, x):
        k = 'recv' if r['side'] == 1 else 'paid'
        return sum(z_[k] for z_ in self.zj if z_['ik'] == r['key'] and z_['date_u'] and z_['date_u'] <= x)

    def invd(self, r, x):
        lst = self.xx if r['side'] == 1 else self.jx
        return sum(v['total'] for v in lst if v['ik'] == r['key'] and v['use'] and v['date_u'] <= x)

    # ---------------------------------------------------------------- the entry book's own columns (as of 截止日期)
    def entry_contract(self, r):
        if not r['ok']:
            return None
        x = ASOF
        xd = edate(x, -r['term_u'])
        own, ownd = self.own(r, x), self.own(r, xd)
        ext, extd = self.ext(r, x), self.ext(r, xd)
        got = self.got(r, x)
        inv = self.invd(r, x)
        due_open = r['ocu'] if edate(OPEN - DAY, r['term_u']) <= x else 0
        out = dict(billed=xr(own + ext + r['ocu']), got=got, inv=inv)
        out['bal'] = xr(out['billed'] - got)
        out['od'] = xr(max(0, ownd + extd + due_open - got))
        out['uninv'] = '不要票' if not r['need_u'] else xr(own + ext + r['oiu'] - inv)
        if r['typ'] != 2:
            ret = 0 if (r['ret_bad'] or tx(r.get('status')) == '终止') else r['a4']
            out['ret'] = ret
            out['retl'] = 0 if not ret else xr(r['a4'] - min(r['a4'], max(0, got - (r['ocu'] + r['a1'] + r['a2'] + r['a3'] - r['pre'] + ext))))
            if tx(r.get('status')) == '终止':
                out['left'] = xr(out['billed'] - got)
            else:
                out['left'] = xr(r['base'] - r['pre'] - (r['a4'] if r['ret_bad'] else 0) + ext + r['ocu'] - got)
            out['rd'] = r['d4'] or ''
            if r['typ'] == 1:
                cost = (sum(c['base'] for c in self.ca if c['xa_key'] == r['key'] and c['ok'])
                        + sum(p['amt_u'] for p in self.pj if p['use_k'] == r['key'] and p['ok']))
                out['cost'] = xr(cost)
                out['gp'] = xr(r['base'] + ext - out['cost'])
        else:
            nb = self.wb_n(r, x)
            out.update(months=r['M'], total=xr(r['fee_u'] * r['M']), per=xr(r['fee_u'] * r['k']), nb=nb, cnt=r['cnt'],
                       cost=sum(p['amt_u'] for p in self.pj if p['use_k'] == r['key'] and p['ok']))
            if nb >= r['N']:
                out['next'] = ''
            elif r['tmu']:
                out['next'] = edate(r['S'], nb * r['k'])
            else:
                out['next'] = r['E'] if nb == r['N'] - 1 else edate(r['S'], (nb + 1) * r['k']) - DAY
            stopped = r.get('stop') and r['stop'] <= x and r['stop'] < r['end0']
            S, E = r['S'], r['E']
            out['state'] = ('未开始' if S > x else '已终止' if stopped else '已到期' if E < x else
                            f'快到期（{(E - x).days}天）' if (E - x).days <= WARN else '执行中')
        return out

    def entry_party(self, side, p):
        if not tx(p['name']):
            return None
        x = ASOF
        i = p['i']
        cons = [r for r in ((self.xa + self.wb) if side == 1 else self.ca) if r['ok'] and r['pi'] == i]
        sl = self.sf if side == 1 else self.pj
        mine = [s for s in sl if s['ok'] and s['pi'] == i]
        alone = [s for s in mine if not s['lt']]
        adj = [t for t in self.tz if t['ok'] and t['pi'] == i and t['sd'] == side]
        money = 'recv' if side == 1 else 'paid'
        pk = 'cus_i' if side == 1 else 'sup_i'
        got = sum(z_[money] for z_ in self.zj if z_[pk] == i and z_['date_u'] and z_['date_u'] <= x)
        ec = {id(r): self.entry_contract(r) for r in cons}
        billed = sum(ec[id(r)]['billed'] - r['ocu'] for r in cons)
        bal = p['open'] + billed + sum(s['amt_u'] for s in alone if s['date_u'] <= x) + sum(t['amt_u'] for t in adj if not t['ink']
                                                                                             and t['date_u'] <= x) - got
        due = ((p['open'] if edate(OPEN - DAY, p['term_u']) <= x else 0) + sum(self.own(r, edate(x, -r['term_u'])) for r in cons)
               + sum(s['amt_u'] for s in mine if s['due'] <= x) + sum(t['amt_u'] for t in adj if t['due'] <= x) - got)
        ret = sum(ec[id(r)]['retl'] for r in cons if r['typ'] != 2)
        lst = self.xx if side == 1 else self.jx
        ninv = (p['inv0'] + sum(ec[id(r)]['billed'] - r['ocu'] for r in cons if r['need_u'])
                + sum(s['amt_u'] for s in alone if s['need_u'] and s['date_u'] <= x)
                + sum(t['amt_u'] for t in adj if not t['ink'] and t['need_u'] and t['date_u'] <= x)
                - sum(v['total'] for v in lst if v['party_i'] == i and v['use'] and v['date_u'] <= x))
        return dict(bal=xr(bal), od=xr(max(0, due)), ret=ret, ninv=xr(ninv))

    def entry_accounts(self):
        out = []
        for j, a in enumerate(self.acc, 1):
            if not a:
                out.append(None)
                continue
            v = N(ACC_OPEN.get(a)) + sum(z_['net'] for z_ in self.zj if z_['acct_i'] == j and z_['date_u'] and z_['date_u'] <= ASOF) \
                - sum(z_['net'] for z_ in self.zj if z_['peer_i'] == j and z_['date_u'] and z_['date_u'] <= ASOF)
            out.append(xr(v))
        return out

    def entry_slips(self, side):
        sl = self.sf if side == 1 else self.pj
        money = 'recv' if side == 1 else 'paid'
        out = []
        for s in sl:
            o = dict(amt=s['amt_v'], rate=s['rate_u'] if s['rate_u'] != '' else '')
            if s['first'] and s['used']:
                o['stot'] = xr(sum(t['amt_u'] for t in sl if t['key'] == s['key'] and t['ok']))
                if not s['lt']:
                    o['got'] = sum(z_[money] for z_ in self.zj if z_['ik'] == s['key'] and z_['date_u'] and z_['date_u'] <= ASOF)
                    tzk = sum(t['amt_u'] for t in self.tz if t['ik'] == s['key'] and t['sd'] == side and t['date_u'] and t['date_u'] <= ASOF)
                    o['sbal'] = xr(o['stot'] + tzk - o['got'])
            out.append(o)
        return out

    # ---------------------------------------------------------------- report book for one look of the 首页
    def view(self, b4, d4):
        stop_ = d4 or ASOF
        start = b4 or max(D(stop_.year, 1, 1), OPEN)
        before = start - DAY
        m_first = D(stop_.year, stop_.month, 1)
        m_last = D(stop_.year, stop_.month, calendar.monthrange(stop_.year, stop_.month)[1])
        V = dict(start=start, stop=stop_)
        inper = lambda d_: bool(d_) and start <= d_ <= stop_
        # ---- 合同底稿
        hd = []
        for r in self.xa + self.wb + self.ca:
            if not r['ok']:
                continue
            h = dict(r=r, typ=r['typ'], side=r['side'], pi=r['pi'], mod_i=r['mod_i'], need=r['need_u'], term=r['term_u'], oc=r['ocu'],
                     oi=r['oiu'])
            t = r['term_u']
            cut = {'d': edate(stop_, -t), '3': edate(stop_, -t - 3), '6': edate(stop_, -t - 6), '12': edate(stop_, -t - 12)}
            h['o0'], h['o1'] = self.own(r, before), self.own(r, stop_)
            for k_, x in cut.items():
                h['od' + k_] = self.own(r, x)
            ext0, ext1, extd = self.ext(r, before), self.ext(r, stop_), self.ext(r, cut['d'])
            h['ext1'] = ext1
            h['bx0'], h['bx1'] = xr(h['o0'] + ext0), xr(h['o1'] + ext1)
            h['b0'], h['b1'] = xr(h['bx0'] + r['ocu']), xr(h['bx1'] + r['ocu'])
            h['bd'] = xr(h['odd'] + extd + (r['ocu'] if edate(OPEN - DAY, t) <= stop_ else 0))
            h['nb0'], h['nb1'] = xr(h['bx0'] + r['oiu']), xr(h['bx1'] + r['oiu'])
            h['r0'], h['r1'] = self.got(r, before), self.got(r, stop_)
            h['bal1'] = xr(h['b1'] - h['r1'])
            h['od'] = xr(max(0, h['bd'] - h['r1']))
            h['inv0'], h['inv1'] = self.invd(r, before), self.invd(r, stop_)
            h['uninv'] = xr(h['nb1'] - h['inv1']) if r['need_u'] else 0
            if r['typ'] != 2:
                d4_ = r['d4']
                h['ret'] = 0 if (r['ret_bad'] or tx(r.get('status')) == '终止') else r['a4']
                h['retr'] = 0 if h['ret'] == 0 else min(h['ret'], max(0, h['r1'] - (r['ocu'] + r['a1'] + r['a2'] + r['a3'] - r['pre'] + ext1)))
                h['retl'] = xr(h['ret'] - h['retr'])
                got_w, due_w = ('已收清', '到期未收') if r['side'] == 1 else ('已付清', '到期未付')
                h['rstat'] = ('' if h['ret'] == 0 else got_w if h['retl'] <= 0.005 else '还没验收' if not d4_ else '未到期' if d4_ > stop_
                              else due_w)
                h['rdays'] = (stop_ - d4_).days if (h['ret'] > 0 and h['retl'] > 0.005 and d4_ and d4_ <= stop_) else ''
                st = tx(r.get('status'))
                h['left'] = xr(h['b1'] - h['r1']) if st == '终止' else xr(r['base'] - r['pre'] - (r['a4'] if r['ret_bad'] else 0) + ext1
                                                                          + r['ocu'] - h['r1'])
                h['state'] = ('还没签' if r['date_u'] > stop_ else '终止' if st == '终止' else '完成' if st == '完成' else
                              '已验收' if (r['d3'] and r['d3'] <= stop_) else '已到货' if (r['d2'] and r['d2'] <= stop_) else '执行中')
                h['sdate'], h['total'] = r['date_u'], r['base']
                h['nextd'], h['days'], h['billm'] = '', '', 0
                active = st not in ('完成', '终止')
                h['proj'] = tx(r.get('proj') if r['typ'] == 1 else r.get('content'))
            else:
                S, E = r['S'], r['E']
                h['ret'] = h['retr'] = h['retl'] = 0
                h['rstat'] = h['rdays'] = ''
                h['left'] = xr(r['fee_u'] * r['M'] - r['pre'] + ext1 + r['ocu'] - h['r1'])
                h['state'] = ('未开始' if S > stop_ else '已终止' if (E < r['end0'] and E <= stop_) else '已到期' if E < stop_ else
                              f'快到期（{(E - stop_).days}天）' if (E - stop_).days <= WARN else '执行中')
                n1 = self.wb_n(r, stop_)
                h['nextd'] = ('' if n1 >= r['N'] else edate(S, n1 * r['k']) if r['tmu'] else
                              (E if n1 == r['N'] - 1 else edate(S, (n1 + 1) * r['k']) - DAY))
                h['days'] = (E - stop_).days
                h['billm'] = xr(self.own(r, m_last) - self.own(r, m_first - DAY))
                h['sdate'] = r['sdate']
                h['total'] = xr(r['fee_u'] * r['M'])
                active = S <= stop_ and E >= start
                h['proj'] = tx(r.get('proj'))
            h['act_c'] = 1 if (h['sdate'] <= stop_ and (abs(h['bal1']) > 0.005 or abs(h['left']) > 0.005 or abs(h['b1'] - h['b0']) > 0.005
                                                       or abs(h['r1'] - h['r0']) > 0.005 or active)) else 0
            h['act_r'] = 1 if (r['typ'] != 2 and h['ret'] > 0 and h['retl'] > 0.005 and h['sdate'] <= stop_) else 0
            h['act_i'] = 1 if (r['need_u'] and h['sdate'] <= stop_ and (abs(h['uninv']) > 0.005 or abs(h['b1'] - h['b0']) > 0.005
                                                                       or abs(h['inv1'] - h['inv0']) > 0.005)) else 0
            h['act_b'] = 1 if (r['typ'] == 2 and h['billm'] > 0.005) else 0
            h['act_e'] = 1 if (r['typ'] == 2 and r['E'] >= stop_ - dt.timedelta(days=WARN) and (r['E'] - stop_).days <= WARN) else 0
            h['party'] = self.party(r['side'], r['pi'])['name']
            h['co'] = self.co[r['co_i'] - 1] if r['co_i'] else ''
            h['rate'] = r['rate_u']
            hd.append(h)
        V['hd'] = hd
        # ---- 客户底稿 / 供应商底稿
        for side, plist, key_ in ((1, self.kh, 'khd'), (2, self.gy, 'gyd')):
            rows = []
            sl = self.sf if side == 1 else self.pj
            money, pk = ('recv', 'cus_i') if side == 1 else ('paid', 'sup_i')
            lst = self.xx if side == 1 else self.jx
            for p in plist:
                i = p['i']
                mh = [h for h in hd if h['side'] == side and h['pi'] == i]
                mine = [s for s in sl if s['ok'] and s['pi'] == i]
                alone = [s for s in mine if not s['lt']]
                adj = [t for t in self.tz if t['ok'] and t['pi'] == i and t['sd'] == side]
                zs = [z_ for z_ in self.zj if z_[pk] == i]
                le = lambda d_, x: bool(d_) and d_ <= x
                q = dict(name=tx(p['name']), contact=p['contact'])
                hb0, hb1 = sum(h['bx0'] for h in mh), sum(h['bx1'] for h in mh)
                t0 = sum(s['amt_u'] for s in alone if le(s['date_u'], before))
                t1 = sum(s['amt_u'] for s in alone if le(s['date_u'], stop_))
                z0 = sum(t['amt_u'] for t in adj if not t['ink'] and le(t['date_u'], before))
                z1 = sum(t['amt_u'] for t in adj if not t['ink'] and le(t['date_u'], stop_))
                m0 = sum(z_[money] for z_ in zs if le(z_['date_u'], before))
                m1 = sum(z_[money] for z_ in zs if le(z_['date_u'], stop_))
                q['bal0'] = xr(p['open'] + hb0 + t0 + z0 - m0)
                q['bill'] = xr(hb1 - hb0 + t1 - t0 + z1 - z0)
                q['cash'] = xr(m1 - m0)
                q['bal1'] = xr(q['bal0'] + q['bill'] - q['cash'])
                for tag, x in (('0', stop_), ('3', edate(stop_, -3)), ('6', edate(stop_, -6)), ('12', edate(stop_, -12))):
                    hkey = 'odd' if tag == '0' else 'od' + tag
                    opd = p['open'] if edate(OPEN - DAY, p['term_u']) <= x else 0
                    v = (opd + sum(h[hkey] for h in mh) + sum(s['amt_u'] for s in mine if s['due'] <= x)
                         + sum(t['amt_u'] for t in adj if t['due'] <= x) - m1)
                    q['u' + tag] = xr(max(0, v))
                q['nd'] = xr(max(0, q['bal1'] - q['u0']))
                q['hret'] = sum(h['retl'] for h in mh)
                q['hretd'] = sum(h['retl'] for h in mh if h['r']['typ'] != 2 and h['r']['d4'] and h['r']['d4'] <= stop_)
                hn0, hn1 = sum(h['bx0'] for h in mh if h['need']), sum(h['bx1'] for h in mh if h['need'])
                tn0 = sum(s['amt_u'] for s in alone if s['need_u'] and le(s['date_u'], before))
                tn1 = sum(s['amt_u'] for s in alone if s['need_u'] and le(s['date_u'], stop_))
                zn0 = sum(t['amt_u'] for t in adj if not t['ink'] and t['need_u'] and le(t['date_u'], before))
                zn1 = sum(t['amt_u'] for t in adj if not t['ink'] and t['need_u'] and le(t['date_u'], stop_))
                v0 = sum(v['total'] for v in lst if v['party_i'] == i and v['use'] and v['date_u'] <= before)
                v1 = sum(v['total'] for v in lst if v['party_i'] == i and v['use'] and v['date_u'] <= stop_)
                q['ninv0'] = xr(p['inv0'] + hn0 + tn0 + zn0 - v0)
                q['needp'] = xr(hn1 - hn0 + tn1 - tn0 + zn1 - zn0)
                q['invd'] = xr(v1 - v0)
                q['ninv1'] = xr(q['ninv0'] + q['needp'] - q['invd'])
                ds = [z_['date_u'] for z_ in zs if z_['ct'] == side and z_['date_u'] and z_['date_u'] <= stop_]
                q['last_cash'] = max(ds) if ds else ''
                q['act'] = 1 if (q['name'] and (abs(q['bal0']) > 0.005 or abs(q['bill']) > 0.005 or abs(q['cash']) > 0.005
                                                or abs(q['bal1']) > 0.005 or q['hret'] > 0.005)) else 0
                q['act_i'] = 1 if (q['name'] and any(abs(q[k]) > 0.005 for k in ('ninv0', 'needp', 'invd', 'ninv1'))) else 0
                rows.append(q)
            V[key_] = rows
        # ---- 发票底稿
        fd = []
        for co in list(range(1, N_CO + 1)) + [0]:
            for rb in range(1, 8):
                f = dict(co=('（没认出公司）' if co == 0 else tx(self.co[co - 1])), rl=report100.ledger100.RATE_LABELS[rb - 1])
                for pre_, lst in (('x', self.xx), ('j', self.jx)):
                    sel = [v for v in lst if v['co_i'] == co and v['rb'] == rb and isinstance(v['date_u'], D) and inper(v['date_u'])]
                    f[pre_ + 'n'] = sum(1 for v in sel if v['first'])
                    f[pre_ + 'a'] = sum(v['amt'] for v in sel if v['use'])
                    f[pre_ + 't'] = sum(v['tax'] for v in sel if v['use'])
                    f[pre_ + 's'] = sum(v['total'] for v in sel if v['use'])
                f['act'] = 1 if (f['xn'] or abs(f['xs']) > 0.005 or abs(f['xt']) > 0.005 or f['jn'] or abs(f['js']) > 0.005
                                 or abs(f['jt']) > 0.005) else 0
                fd.append(f)
        V['fd'] = fd
        # ---- 台账底稿
        td = []
        for e in self.dt:
            w = self.wb[e['wb_i'] - 1] if e['wb_i'] else None
            st = tx(e.get('state'))
            insp = e.get('insp') if isinstance(e.get('insp'), D) else 0
            inb = 1 if (e['ok'] and st != '停保' and w and w['ok'] and w['S'] <= stop_ <= w['E']) else 0
            alert = 1 if (e['ok'] and st != '停保' and insp and (insp - stop_).days <= WARN) else 0
            td.append(dict(e=e, inb=inb, alert=alert, days=(insp - stop_).days if insp else '', insp=insp))
        V['td'] = td
        # ---- 业务模块汇总
        mk = []
        for m in (1, 2, 3, 4, 0):
            row = {}
            row['new'] = sum(h['total'] for h in hd if h['side'] == 1 and h['mod_i'] == m and inper(h['sdate']))
            row['ar'] = xr(sum(h['b1'] - h['b0'] for h in hd if h['side'] == 1 and h['mod_i'] == m)
                           + sum(s['amt_u'] for s in self.sf if s['ok'] and not s['lt'] and s['mod_i'] == m and inper(s['date_u']))
                           + sum(t['amt_u'] for t in self.tz if t['ok'] and t['sd'] == 1 and not t['ink'] and t['mod_i'] == m and inper(t['date_u'])))
            row['recv'] = sum(z_['recv'] for z_ in self.zj if z_['mod_i'] == m and inper(z_['date_u']))
            row['ap'] = xr(sum(h['b1'] - h['b0'] for h in hd if h['side'] == 2 and h['mod_i'] == m)
                           + sum(s['amt_u'] for s in self.pj if s['ok'] and not s['lt'] and s['mod_i'] == m and inper(s['date_u']))
                           + sum(t['amt_u'] for t in self.tz if t['ok'] and t['sd'] == 2 and not t['ink'] and t['mod_i'] == m and inper(t['date_u'])))
            row['paid'] = sum(z_['paid'] for z_ in self.zj if z_['mod_i'] == m and inper(z_['date_u']))
            row['exp'] = sum(z_['exp'] for z_ in self.zj if z_['mod_i'] == m and inper(z_['date_u']))
            row['oth'] = sum(z_['net'] for z_ in self.zj if z_['ct'] == 4 and z_['mod_i'] == m and inper(z_['date_u']))
            row['cash'] = xr(row['recv'] + row['oth'] - row['paid'] - row['exp'])
            mk.append(row)
        V['mk'] = mk
        months = []
        for m in range(1, 13):
            a, b = D(stop_.year, m, 1), D(stop_.year, m, calendar.monthrange(stop_.year, m)[1])
            inm = lambda d_: bool(d_) and a <= d_ <= b
            row = dict(recv=sum(z_['recv'] for z_ in self.zj if inm(z_['date_u'])), paid=sum(z_['paid'] for z_ in self.zj if inm(z_['date_u'])),
                       exp=sum(z_['exp'] for z_ in self.zj if inm(z_['date_u'])),
                       oth=sum(z_['net'] for z_ in self.zj if z_['ct'] == 4 and inm(z_['date_u'])))
            row['cash'] = xr(row['recv'] + row['oth'] - row['paid'] - row['exp'])
            for j in (1, 2, 3):
                row[f'm{j}'] = xr(sum(z_['recv'] + (z_['net'] if z_['ct'] == 4 else 0) - z_['paid'] - z_['exp'] for z_ in self.zj
                                      if z_['mod_i'] == j and inm(z_['date_u'])))
            x_ = [v for v in self.xx if v['use'] and inm(v['date_u'])]
            j_ = [v for v in self.jx if v['use'] and inm(v['date_u'])]
            row['xs'], row['xt'] = sum(v['total'] for v in x_), sum(v['tax'] for v in x_)
            row['js'], row['jt'] = sum(v['total'] for v in j_), sum(v['tax'] for v in j_)
            row['xn'] = sum(1 for v in self.xx if v['first'] and inm(v['date_u']))
            row['jn'] = sum(1 for v in self.jx if v['first'] and inm(v['date_u']))
            months.append(row)
        V['months'] = months
        # ---- 资金汇总
        zb = []
        for j, a in enumerate(self.acc, 1):
            if not a:
                zb.append(None)
                continue
            mine = [z_ for z_ in self.zj if z_['acct_i'] == j]
            into = [z_ for z_ in self.zj if z_['peer_i'] == j]
            lt_ = lambda d_: bool(d_) and d_ < start
            c = xr(N(ACC_OPEN.get(a)) + sum(z_['net'] for z_ in mine if lt_(z_['date_u'])) - sum(z_['net'] for z_ in into if lt_(z_['date_u'])))
            dd = sum(z_['net'] for z_ in mine if not z_['peer_i'] and z_['net'] > 0 and inper(z_['date_u']))
            ee = -sum(z_['net'] for z_ in mine if not z_['peer_i'] and z_['net'] < 0 and inper(z_['date_u']))
            ff = (sum(z_['net'] for z_ in mine if z_['peer_i'] and z_['net'] > 0 and inper(z_['date_u']))
                  - sum(z_['net'] for z_ in into if z_['net'] < 0 and inper(z_['date_u'])))
            gg = (-sum(z_['net'] for z_ in mine if z_['peer_i'] and z_['net'] < 0 and inper(z_['date_u']))
                  + sum(z_['net'] for z_ in into if z_['net'] > 0 and inper(z_['date_u'])))
            zb.append(dict(name=a, co=tx(self.acc_co[j - 1]), c=c, d=dd, e=ee, f=ff, g=gg, h=xr(c + dd - ee + ff - gg)))
        V['zb'] = zb
        cats = []
        for jj, cname in enumerate(self.cat, 1):
            if not tx(cname):
                continue
            sel = [z_ for z_ in self.zj if z_['cat_i'] == jj and z_['ok'] and inper(z_['date_u'])]
            if not sel:
                continue
            cats.append(dict(name=cname, type=[c[1] for c in PRE_CATS if c[0] == cname][0],
                             inc=sum(z_['net'] for z_ in sel if z_['net'] > 0 and not z_['peer_i']),
                             out=-sum(z_['net'] for z_ in sel if z_['net'] < 0 and not z_['peer_i']), n=len(sel)))
        V['cats'] = cats
        return V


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
        for b in self.bad[:60]:
            print('  ✘', b)
        if len(self.bad) > 60:
            print(f'  … {len(self.bad) - 60} more')


def red(t):
    t = tx(t)
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    # accounts
    for j, want in enumerate(M.entry_accounts()):
        if want is not None:
            ck.eq(f'账户余额 {M.acc[j]}', B.v(JC, ACCc['bal'], ACC0 + j), want)
    # customers / suppliers
    for side, sh, plist in ((1, KH, M.kh), (2, GY, M.gy)):
        for p in plist:
            e = M.entry_party(side, p)
            if not e:
                continue
            x = R0 + p['i'] - 1
            for k in ('bal', 'od', 'ret', 'ninv'):
                ck.eq(f'{sh} {p["name"]} {k}', B.v(sh, PTc[k], x), e[k])
            ck.eq(f'{sh} {p["name"]} 提示', red(B.v(sh, PTc['tip'], x)), False)
    # contracts
    for sh, C, lst, money in ((XA, XAc, M.xa, 'recv'), (WB, WBc, M.wb, 'recv'), (CA, CAc, M.ca, 'paid')):
        for r in lst:
            x = R0 + r['i'] - 1
            tip = B.v(sh, C['tip'], x)
            if r.get('hint'):
                ck.true(f'{sh} {r["no"]} 提示应有「{r["hint"]}」，是「{tip}」', r['hint'] in tx(tip))
            else:
                ck.true(f'{sh} {r["no"]} 提示不该是红字：「{tip}」', not red(tip))
            e = M.entry_contract(r)
            if e is None:
                ck.eq(f'{sh} {r["no"]} 应收空着', B.v(sh, C['billed'], x), '')
                continue
            ck.eq(f'{sh} {r["no"]} 应收', B.v(sh, C['billed'], x), e['billed'])
            ck.eq(f'{sh} {r["no"]} 已收付', B.v(sh, C[money], x), e['got'])
            for k in ('bal', 'od', 'inv', 'uninv'):
                ck.eq(f'{sh} {r["no"]} {k}', B.v(sh, C[k], x), e[k])
            if sh != WB:
                for k in ('ret', 'retl', 'left', 'rd'):
                    ck.eq(f'{sh} {r["no"]} {k}', B.v(sh, C[k], x), e[k])
                ck.eq(f'{sh} {r["no"]} 税率', B.v(sh, C['rate'], x), r['rate_u'])
                if sh == XA:
                    ck.eq(f'{sh} {r["no"]} 已挂成本', B.v(sh, C['cost'], x), e['cost'])
                    ck.eq(f'{sh} {r["no"]} 毛利', B.v(sh, C['gp'], x), e['gp'])
            else:
                for k in ('months', 'total', 'per', 'nb', 'next', 'state', 'cnt', 'cost'):
                    ck.eq(f'{sh} {r["no"]} {k}', B.v(sh, C[k], x), e[k])
                ck.eq(f'{sh} {r["no"]} 月费合计', B.v(sh, C['fee'], x), r['fee'])
                ck.eq(f'{sh} {r["no"]} 税率', B.v(sh, C['rate'], x), r['rate_u'])
    # 收费单 / 配件单
    for side, sh, C, lst in ((1, SF, SFc, M.sf), (2, PJ, PJc, M.pj)):
        es = M.entry_slips(side)
        sgot = 'srecv' if side == 1 else 'spaid'
        for s, e in zip(lst, es):
            x = s['row']
            what = f'{sh} 第{x}行 {s.get("no") or ""}'
            tip = B.v(sh, C['tip'], x)
            if s.get('hint'):
                ck.true(f'{what} 提示应有「{s["hint"]}」，是「{tip}」', s['hint'] in tx(tip))
            else:
                ck.true(f'{what} 提示不该是红字：「{tip}」', not red(tip))
            ck.eq(f'{what} 金额', B.v(sh, C['amt'], x), e['amt'])
            ck.eq(f'{what} 税率', B.v(sh, C['rate'], x), e['rate'])
            ck.eq(f'{what} 本单合计', B.v(sh, C['stot'], x), e.get('stot', ''))
            ck.eq(f'{what} 本单已收付', B.v(sh, C[sgot], x), e.get('got', ''))
            ck.eq(f'{what} 本单未收付', B.v(sh, C['sbal'], x), e.get('sbal', ''))
    # 调整
    for i, t in enumerate(M.tz):
        tip = B.v(TZ, TZc['tip'], R0 + i)
        if t.get('hint'):
            ck.true(f'调整 第{R0 + i}行 提示应有「{t["hint"]}」，是「{tip}」', t['hint'] in tx(tip))
        else:
            ck.true(f'调整 第{R0 + i}行 提示不该是红字：「{tip}」', not red(tip))
    # 资金台帐
    for z_ in M.zj:
        x = z_['row']
        what = f'资金台帐 第{x}行 {z_["memo"]}'
        tip = B.v(ZJ, ZJc['tip'], x)
        if z_.get('hint'):
            ck.true(f'{what} 提示应有「{z_["hint"]}」，是「{tip}」', z_['hint'] in tx(tip))
        else:
            ck.true(f'{what} 提示不该是红字：「{tip}」', not red(tip))
        ck.eq(f'{what} 余额', B.v(ZJ, ZJc['bal'], x), z_['bal'])
        ck.eq(f'{what} 收支类别', B.v(ZJ, ZJc['cat'], x), z_['cat_v'])
        ck.eq(f'{what} 关联单号', B.v(ZJ, ZJc['ref'], x), z_['ref_v'])
        ck.eq(f'{what} 业务模块', B.v(ZJ, ZJc['mod'], x), z_['mod_v'])
    # 电梯台账
    for i, e in enumerate(M.dt):
        x = R0 + i
        tip = B.v(DT, DTc['tip'], x)
        if e.get('hint'):
            ck.true(f'电梯台账 {e["no"]} 提示应有「{e["hint"]}」，是「{tip}」', e['hint'] in tx(tip))
        else:
            ck.true(f'电梯台账 {e["no"]} 提示不该是红字：「{tip}」', not red(tip))
        ck.eq(f'电梯台账 {e["no"]} 客户', B.v(DT, DTc['cus'], x), e['cus'])
        ck.eq(f'电梯台账 {e["no"]} 合同终止日期', B.v(DT, DTc['cend'], x), e['cend'])
    # 发票
    for sh, lst in ((XX, M.xx), (JX, M.jx)):
        for i, v in enumerate(lst):
            x = R0 + i
            what = f'{sh} 第{x}行 {v.get("no") or ""}'
            tip = B.v(sh, FPc['tip'], x)
            if v.get('hint'):
                ck.true(f'{what} 提示应有「{v["hint"]}」，是「{tip}」', v['hint'] in tx(tip))
            else:
                ck.true(f'{what} 提示不该是红字：「{tip}」', not red(tip))
            if not v['data']:
                continue
            party_name = (M.kh_names if sh == XX else M.gy_names)[v['party_i'] - 1] if v['party_i'] else ''
            ck.eq(f'{what} 对应单位', B.v(sh, FPc['party'], x), party_name)
            ck.eq(f'{what} 我方公司', B.v(sh, FPc['co'], x), tx(M.co[v['co_i'] - 1]) if v['co_i'] else '')
            ck.eq(f'{what} 开票日期', B.v(sh, FPc['date_u'], x), v['date_u'])
            for k in ('amt', 'tax', 'total'):
                ck.eq(f'{what} {k}', B.v(sh, FPc[k], x), v[k])
            ck.eq(f'{what} 税率', B.v(sh, FPc['rate'], x), v['rate_u'])
            ck.eq(f'{what} 计入', B.v(sh, FPc['use'], x), v['use'])
            ck.eq(f'{what} 业务模块', B.v(sh, FPc['mod'], x), mod_name(v['mod_i']))
            ck.eq(f'{what} 对应合同', B.v(sh, FPc['ref'], x), v['ref_v'])
    # every sheet: the rows typed wrong are the only red ones
    d = M.d
    want_red = {XA: sum(1 for r in d['xa'] if r.get('hint')), WB: sum(1 for r in d['wb'] if r.get('hint')),
                CA: sum(1 for r in d['ca'] if r.get('hint')), SF: sum(1 for r in d['sf'] if red(r.get('hint'))),
                PJ: sum(1 for r in d['pj'] if red(r.get('hint'))), TZ: sum(1 for r in d['tz'] if red(r.get('hint'))),
                ZJ: sum(1 for r in d['zj'] if red(r.get('hint'))), DT: sum(1 for r in d['dt'] if red(r.get('hint'))),
                XX: sum(1 for r in d['xx'] if red(r.get('hint'))), JX: sum(1 for r in d['jx'] if red(r.get('hint')))}
    for sh, n in want_red.items():
        C = {XA: XAc, WB: WBc, CA: CAc, SF: SFc, PJ: PJc, TZ: TZc, ZJ: ZJc, DT: DTc, XX: FPc, JX: FPc}[sh]
        got = sum(1 for r in B.data[sh] if r >= R0 and red(B.v(sh, C['tip'], r)))
        ck.eq(f'{sh} 红字行数', got, n)


# ============================================================================= compare: report book
def check_view(M, V, B, ck, label):
    S, E = V['start'], V['stop']
    ck.eq(f'{label} 首页期间', B.v(HOME, 'E4'), f'期间：{S.year}年{S.month}月{S.day}日 至 {E.year}年{E.month}月{E.day}日')
    # ---- 应收账款 / 应付账款
    for sh, key_ in ((YS, 'khd'), (YF, 'gyd')):
        rows = [q for q in V[key_] if q['act']]
        L = ROWS['party_kh' if sh == YS else 'party_gy']
        x0 = L['list0']
        for n, q in enumerate(rows):
            x = x0 + n
            w = f'{label} {sh} {q["name"]}'
            ck.eq(f'{w} 名称', B.v(sh, 'B', x), q['name'])
            want = dict(C=q['bal0'], D=q['bill'], E=q['cash'], F=q['bal1'], G=q['nd'], H=q['u0'] - q['u3'], I=q['u3'] - q['u6'],
                        J=q['u6'] - q['u12'], K=q['u12'], L=q['hret'], M=q['last_cash'], N=q['contact'])
            for col_, v in want.items():
                ck.eq(f'{w} {col_}', B.v(sh, col_, x), v)
        ck.eq(f'{label} {sh} 列完了', B.v(sh, 'B', x0 + len(rows)), '')
        for col_, k in (('C', 'bal0'), ('D', 'bill'), ('E', 'cash'), ('F', 'bal1'), ('G', 'nd'), ('K', 'u12'), ('L', 'hret')):
            ck.eq(f'{label} {sh} 合计 {col_}', B.v(sh, col_, 6), sum(q[k] for q in V[key_]))
    # ---- 合同执行
    rows = [h for h in V['hd'] if h['act_c']]
    x0 = ROWS['ht']['list0']
    tname = {1: '销售安装', 2: '维保', 3: '采购'}
    for n, h in enumerate(rows):
        x = x0 + n
        r = h['r']
        w = f'{label} 合同执行 {r["no"]}'
        want = dict(B=tname[h['typ']], C=r['no'], D=h['party'], E=mod_name(h['mod_i']), F=h['co'], G=h['sdate'] or '', H=h['total'],
                    I=h['b1'] - h['b0'], J=h['b1'], K=h['r1'], L=h['bal1'], M=h['od'], N=h['inv1'], O=h['uninv'] if h['need'] else '不要票',
                    P=h['retl'] if h['ret'] else '', Q=h['left'], R=h['state'])
        for col_, v in want.items():
            ck.eq(f'{w} {col_}', B.v(HT, col_, x), v)
    ck.eq(f'{label} 合同执行 列完了', B.v(HT, 'C', x0 + len(rows)), '')
    # ---- 质保金跟踪
    for k_, typ in ((0, 1), (1, 3)):
        rows = [h for h in V['hd'] if h['typ'] == typ and h['act_r']]
        x0 = ROWS['zbj'][k_]['list0']
        for n, h in enumerate(rows):
            x = x0 + n
            r = h['r']
            w = f'{label} 质保金 {r["no"]}'
            want = dict(B=r['no'], C=h['party'], D=r['d3'] or '', E=r['d4'] or '', F=h['ret'], G=h['retr'], H=h['retl'], I=h['rstat'],
                        J=h['rdays'])
            for col_, v in want.items():
                ck.eq(f'{w} {col_}', B.v(ZBJ, col_, x), v)
        ck.eq(f'{label} 质保金 {typ} 列完了', B.v(ZBJ, 'B', x0 + len(rows)), '')
    # ---- 发票跟踪
    for k_, side in ((0, 1), (1, 2)):
        rows = [h for h in V['hd'] if h['side'] == side and h['act_i']]
        x0 = ROWS['fpg'][k_]['list0']
        for n, h in enumerate(rows):
            x = x0 + n
            r = h['r']
            w = f'{label} 发票跟踪 {r["no"]}'
            want = dict(B=tname[h['typ']], C=r['no'], D=h['party'], E=h['co'], F=h['rate'], G=h['nb1'], H=h['inv1'], I=h['uninv'],
                        J=h['nb1'] - h['nb0'], K=h['inv1'] - h['inv0'])
            for col_, v in want.items():
                ck.eq(f'{w} {col_}', B.v(FPG, col_, x), v)
        ck.eq(f'{label} 发票跟踪 {side} 列完了', B.v(FPG, 'C', x0 + len(rows)), '')
    # ---- 发票汇总
    F = ROWS['fph']
    rows = [f for f in V['fd'] if f['act']]
    for n, f in enumerate(rows):
        x = F['list1'] + n
        w = f'{label} 发票汇总 {f["co"]} {f["rl"]}'
        want = dict(A=f['co'], B=f['rl'], C=f['xn'], D=f['xa'], E=f['xt'], F=f['xs'], G=f['jn'], H=f['ja'], I=f['jt'], J=f['js'],
                    K=f['xt'] - f['jt'])
        for col_, v in want.items():
            ck.eq(f'{w} {col_}', B.v(FPH, col_, x), v)
    ck.eq(f'{label} 发票汇总① 列完了', B.v(FPH, 'A', F['list1'] + len(rows)), '')
    for col_, k in (('C', 'xn'), ('D', 'xa'), ('E', 'xt'), ('F', 'xs'), ('G', 'jn'), ('H', 'ja'), ('I', 'jt'), ('J', 'js')):
        ck.eq(f'{label} 发票汇总① 合计 {col_}', B.v(FPH, col_, F['tot']), sum(f[k] for f in V['fd']))
    for m, row in enumerate(V['months']):
        x = F['m0'] + m
        want = dict(B=row['xs'], C=row['xt'], D=row['js'], E=row['jt'], F=xr(row['xt'] - row['jt']), G=row['xn'], H=row['jn'])
        for col_, v in want.items():
            ck.eq(f'{label} 发票汇总② {m + 1}月 {col_}', B.v(FPH, col_, x), v)
    for k_, key_, verb in ((0, 'khd', '开'), (1, 'gyd', '收')):
        rows = [q for q in V[key_] if q['act_i']]
        x0 = F['sec'][k_]['list0']
        for n, q in enumerate(rows):
            x = x0 + n
            n1 = q['ninv1']
            status = f'已{verb}齐' if abs(n1) < 0.005 else (f'还要{verb} {n1:,.2f}' if n1 > 0 else f'多{verb}了 {-n1:,.2f}')
            want = dict(B=q['name'], C=q['ninv0'], D=q['needp'], E=q['invd'], F=q['ninv1'], G=status)
            for col_, v in want.items():
                ck.eq(f'{label} 发票汇总{"③" if k_ == 0 else "④"} {q["name"]} {col_}', B.v(FPH, col_, x), v)
        ck.eq(f'{label} 发票汇总{"③" if k_ == 0 else "④"} 列完了', B.v(FPH, 'B', x0 + len(rows)), '')
    # ---- 维保管理
    t0 = ROWS['wbg_top']
    wbh = [h for h in V['hd'] if h['typ'] == 2]
    top = [sum(1 for h in wbh if h['r']['S'] <= E <= h['r']['E']), sum(N(h['r'].get('units')) for h in wbh if h['r']['S'] <= E <= h['r']['E']),
           sum(t['inb'] for t in V['td']), sum(h['billm'] for h in wbh), sum(h['bal1'] for h in wbh if h['bal1'] > 0), sum(h['od'] for h in wbh),
           sum(h['act_e'] for h in wbh), sum(t['alert'] for t in V['td'])]
    for k, v in enumerate(top):
        ck.eq(f'{label} 维保管理① 第{k + 1}项', B.v(WBG, 'F', t0 + k), v)
    W = ROWS['wbg']
    rows = [h for h in wbh if h['act_b']]
    for n, h in enumerate(rows):
        x = W['bill']['list0'] + n
        want = dict(B=h['r']['no'], C=h['party'], D=h['proj'], E=N(h['r'].get('units')), F=h['billm'], G='要' if h['need'] else '不要',
                    H=h['bal1'], I=h['nextd'])
        for col_, v in want.items():
            ck.eq(f'{label} 维保管理② {h["r"]["no"]} {col_}', B.v(WBG, col_, x), v)
    ck.eq(f'{label} 维保管理② 列完了', B.v(WBG, 'B', W['bill']['list0'] + len(rows)), '')
    rows = [h for h in wbh if h['act_e']]
    for n, h in enumerate(rows):
        x = W['exp']['list0'] + n
        want = dict(B=h['r']['no'], C=h['party'], D=h['proj'], E=N(h['r'].get('units')), F=h['r']['E'], G=h['days'], H=h['state'],
                    I=h['bal1'])
        for col_, v in want.items():
            ck.eq(f'{label} 维保管理③ {h["r"]["no"]} {col_}', B.v(WBG, col_, x), v)
    ck.eq(f'{label} 维保管理③ 列完了', B.v(WBG, 'B', W['exp']['list0'] + len(rows)), '')
    rows = [t for t in V['td'] if t['alert']]
    for n, t in enumerate(rows):
        x = W['insp']['list0'] + n
        e = t['e']
        want = dict(B=e['no'], C=tx(e.get('user')), D=tx(e.get('con')), E=e['cus'], F=t['insp'], G=t['days'],
                    H='已经过期' if t['days'] < 0 else '快到了')
        for col_, v in want.items():
            ck.eq(f'{label} 维保管理④ {e["no"]} {col_}', B.v(WBG, col_, x), v)
    ck.eq(f'{label} 维保管理④ 列完了', B.v(WBG, 'B', W['insp']['list0'] + len(rows)), '')
    # ---- 业务模块汇总
    K = ROWS['mk']
    tot = {k: 0 for k in ('new', 'ar', 'recv', 'ap', 'paid', 'exp', 'oth', 'cash')}
    for n, row in enumerate(V['mk']):
        x = K['r0'] + n
        for col_, k in zip('BCDEFGHI', ('new', 'ar', 'recv', 'ap', 'paid', 'exp', 'oth', 'cash')):
            ck.eq(f'{label} 业务模块 第{n + 1}行 {col_}', B.v(MK, col_, x), row[k])
            tot[k] += row[k]
    for col_, k in zip('BCDEFGHI', ('new', 'ar', 'recv', 'ap', 'paid', 'exp', 'oth', 'cash')):
        ck.eq(f'{label} 业务模块 合计 {col_}', B.v(MK, col_, K['tot']), tot[k])
    for m, row in enumerate(V['months']):
        x = K['m0'] + m
        for col_, k in zip('BCDEFGHI', ('recv', 'paid', 'exp', 'oth', 'cash', 'm1', 'm2', 'm3')):
            ck.eq(f'{label} 业务模块② {m + 1}月 {col_}', B.v(MK, col_, x), row[k])
    # ---- 资金汇总
    Z = ROWS['zb']
    for j, a in enumerate(V['zb']):
        x = Z['a0'] + j
        if a is None:
            ck.eq(f'{label} 资金汇总 第{x}行空着', B.v(ZB, 'A', x), '')
            continue
        for col_, k in zip('ABCDEFGH', ('name', 'co', 'c', 'd', 'e', 'f', 'g', 'h')):
            ck.eq(f'{label} 资金汇总 {a["name"]} {col_}', B.v(ZB, col_, x), a[k])
    accs = [a for a in V['zb'] if a]
    for col_, k in zip('CDEFGH', 'cdefgh'):
        ck.eq(f'{label} 资金汇总 合计 {col_}', B.v(ZB, col_, Z['at']), sum(a[k] for a in accs))
    for k_, cname in enumerate(M.co):
        if not cname:
            continue
        sel = [a for a in accs if a['co'] == cname]
        for col_, k in zip('BCDE', 'cdeh'):
            ck.eq(f'{label} 资金汇总 按公司 {cname} {col_}', B.v(ZB, col_, Z['c0'] + k_), sum(a[k] for a in sel))
    sel = [a for a in accs if a['co'] not in M.co]
    for col_, k in zip('BCDE', 'cdeh'):
        ck.eq(f'{label} 资金汇总 个人/其他 {col_}', B.v(ZB, col_, Z['c0'] + N_CO), sum(a[k] for a in sel))
    for n, c in enumerate(V['cats']):
        x = Z['cat0'] + n
        want = dict(A=c['name'], B=c['type'], C=c['inc'], D=c['out'], E=xr(c['inc'] - c['out']), F=c['n'])
        for col_, v in want.items():
            ck.eq(f'{label} 资金汇总② {c["name"]} {col_}', B.v(ZB, col_, x), v)
    ck.eq(f'{label} 资金汇总② 列完了', B.v(ZB, 'A', Z['cat0'] + len(V['cats'])), '')
    # ---- 首页
    mk_tot = {k: sum(r[k] for r in V['mk']) for k in ('new', 'ar', 'recv', 'ap', 'paid', 'exp')}
    xl = ROWS['home_left']
    left = [mk_tot['ar'], mk_tot['recv'], mk_tot['ap'], mk_tot['paid'], mk_tot['exp'], mk_tot['new'], sum(f['xs'] for f in V['fd']),
            sum(f['js'] for f in V['fd'])]
    for k, v in enumerate(left):
        ck.eq(f'{label} 首页① 第{k + 1}项', B.v(HOME, 'B', xl + k), v)
    kh_, gy_ = V['khd'], V['gyd']
    right = [sum(q['bal1'] for q in kh_ if q['bal1'] > 0), -sum(q['bal1'] for q in kh_ if q['bal1'] < 0), sum(q['u0'] for q in kh_),
             sum(q['u3'] for q in kh_), sum(q['hretd'] for q in kh_), sum(q['hret'] - q['hretd'] for q in kh_),
             sum(q['bal1'] for q in gy_ if q['bal1'] > 0), sum(q['u0'] for q in gy_), sum(q['hret'] for q in gy_), sum(a['h'] for a in accs),
             sum(q['ninv1'] for q in kh_ if q['ninv1'] > 0), sum(q['ninv1'] for q in gy_ if q['ninv1'] > 0)]
    for k, v in enumerate(right):
        ck.eq(f'{label} 首页② 第{k + 1}项', B.v(HOME, 'G', ROWS['home_right'] + k), v)
    for k, v in enumerate(top):
        ck.eq(f'{label} 首页③ 第{k + 1}项', B.v(HOME, 'B', ROWS['home_wb'] + k), v)
    for i, (lab, sh, cl, r0, r1) in enumerate(report100.ENTRY_TIPS):
        tips = [B.v(sh, cl, r) for r in range(r0, r1 + 1)]
        ck.eq(f'{label} 首页④ {lab} 红字', B.v(HOME, 'G', ROWS['home_tips'] + i), sum(1 for t in tips if red(t)))
        ck.eq(f'{label} 首页④ {lab} 注意', B.v(HOME, 'H', ROWS['home_tips'] + i), sum(1 for t in tips if tx(t).startswith('注意')))
    for j, a in enumerate(V['zb']):
        x = ROWS['home_acc'] + j
        ck.eq(f'{label} 首页⑤ 第{j + 1}个账户', B.v(HOME, 'B', x), a['h'] if a else '')


# ============================================================================= run
def main():
    global CLEAN
    recalc, outdir = sys.argv[1], sys.argv[2]
    CLEAN = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        info = build100.main(outdir, recalc, fill=fill)
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return
    M = Model()
    ck = Check()
    if '--reuse' not in sys.argv:
        for k, view in enumerate(VIEWS):
            path = os.path.join(outdir, f'test100_v{k + 1}.xlsx')
            info = build100.recalc_merged(path, recalc, fill, fill_report_for(view))
            print(view[0], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
            ck.eq(f'{view[0]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report100.build_report(wb, ext=False)              # ROWS
    sheets = ENTRY_SHEETS[:-1] + [HOME, YS, YF, HT, ZBJ, FPG, FPH, WBG, MK, ZB]
    for k, view in enumerate(VIEWS):
        B = Book(grab(os.path.join(outdir, f'test100_v{k + 1}.xlsx'), sheets))
        if k == 0:
            check_entry(M, B, ck)
        V = M.view(view[1], view[2])
        check_view(M, V, B, ck, view[0])
    ck.report('A100 test')
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
