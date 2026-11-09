"""Synthetic test of A104 (小型外贸：帮国外客户在国内采购): 开账 2025-10-01, 录入本截止日期 2026-03-31.
Six fund accounts (人民币、美元×2、现金、个人卡、微信), six customers (美元、人民币), six suppliers, orders (开账以前下的单和开账以前
出货的、买断和代理、出货汇率手改、取消、还没出货、出货在以后), purchases (出货以后才到的、代理订单的、专票 13% 和退货、没有订单号的),
费用登记, 资金台帐 (收款按订单号或唯一订单、结汇购汇、提现、人民币收美元客户、退款、代收代付、个人卡、股东投入、利息), 手工凭证
(两行、三行、借贷不平), 期初余额, plus rows typed wrong. Every auto column and tip of the entry book and every report sheet
(资产负债表、利润表、科目余额表、记账凭证、订单利润、应收应付、对账单、资金汇总、汇兑损益、首页) is compared with an independent Python
model (the vouchers are rebuilt as journal lines and added up), for four looks of the 首页: 2025-12 (月末调汇凭证), 2026-03,
2026-02 with 出口退税＝是 and 2026-01.
usage: test104.py <recalc.py> <输出资料夹> [--reuse]
       test104.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import calendar
import datetime as dt
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci
from layout104 import *
from presets104 import SUBJECTS as PRE_SUBJ, SYS, SYS_USE, ACCOUNTS as PRE_ACC
import report104
import ledger104 as LG
from rbase104 import ROWS, HOME, BS, PL, KB, PZ, OP, YS, KDZ, YF, GDZ, ZB, HB, YD, HX, N_KM, N_ACC
import build104

D = dt.date
OPEN = D(2025, 10, 1)
ASOF = D(2026, 3, 31)
TITLE = '示范外贸（假资料）'
CLEAN = False
TERM_C, TERM_S, DEP0, TRATE0 = 30, 30, 0.3, 0.13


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


def S(d):
    """date -> Excel serial (0 when not a date)"""
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - D(1899, 12, 30)).days if isinstance(d, D) else 0


def DS(n):
    return D(1899, 12, 30) + dt.timedelta(days=int(n))


def ymof(serial):
    d = DS(serial)
    return d.year * 100 + d.month


def month_end(y, m):
    return S(D(y, m, calendar.monthrange(y, m)[1]))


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


def match(lst, v):
    """MATCH(v, lst, 0) on text (case-insensitive): 1-based position, 0 when not there"""
    if tx(v) == '':
        return 0
    want = tx(v).lower()
    for i, x in enumerate(lst, 1):
        if x is not None and str(x).lower() == want:
            return i
    return 0


def wild(s):
    return any(ch in tx(s) for ch in '*?~')


def first(pairs):
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


def sign(x):
    return (x > 0) - (x < 0)


WILD = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


# ============================================================================= the made-up books
def rates():
    r = {202510: (7.12, None), 202511: (7.10, None), 202512: (7.08, 7.05), 202601: (7.06, None),
         202602: (7.04 if CLEAN else None, None), 202603: (7.03, 7.02), 202604: (7.01, None)}
    return r


ACCS = [('人民币账户', '人民币', '银行', 200000, None, '6222 0000 1111'), ('美元账户', '美元', '银行', 30000, 7.10, '6222 0000 2222'),
        ('现金', '人民币', '现金', 2000, None, None), ('美元二户', '美元', None, 1000, None, None),
        ('老板个人卡', None, '个人卡', None, None, None), ('微信', '人民币', '微信支付宝', 500, None, None)]
ACCS_BAD = [('美元账户', '美元', '银行', None, None, None, '账户名称重复'), ('欧元户', '欧元', None, None, None, None, '币种只选')]

CUS = [  # name, full, country, cur, term, open, orate
    ('ABC Trading', 'ABC Trading LLC', '美国', None, 30, 5000, 7.10),
    ('Global Imports', 'Global Imports Ltd', '英国', '美元', 45, -2000, None),
    ('欧洲客户B', None, '德国', '美元', None, None, None),
    ('国内客户C', '国内客户C有限公司', '中国', '人民币', 15, 8000, None),
    ('Zeta Co', None, '加拿大', None, 10, None, None),
    ('Delta GmbH', None, '德国', None, None, None, None)]
CUS_BAD = [('ABC Trading', None, None, None, None, None, None, '名称重复'), ('Bad*Name', None, None, None, None, None, None, '名称里不能有'),
           ('加拿大客户', None, None, '加元', None, None, None, '币种只选')]
SUP = [('义乌工厂', '义乌某某服饰厂', '王厂长', None, 30, 20000), ('宁波五金厂', None, None, None, 60, -3000),
       ('深圳货代', '深圳某某国际货运代理有限公司', None, None, None, None), ('报关行', None, None, None, 15, None),
       ('顺丰快递', None, None, None, None, None), ('苏州纺织', None, None, None, 7, None)]
SUP_BAD = [('义乌工厂', None, None, None, None, None, '名称重复'), ('工厂?', None, None, None, None, None, '名称里不能有')]

KM_ADD = [('560107', '销售费用', '佣金支出', '销售费用', '是', '介绍客户的佣金'), ('560209', '管理费用', '折旧费', '管理费用', None, None)]
KM_BAD = [('ABC', '测试科目', None, '管理费用', None, None, '代码要是数字'), ('560299', '管理费用', '其他', '管理费用', None, None, '科目重复'),
          ('6601', '其他费用', None, None, None, None, '报表项目没选'), ('5602', '管理费用X', None, '管理费用', None, None, '注意：同一个总账代码'),
          ('560108', '销售费用', '测试', '销售费用', '对', None, '订单费用只填')]


def o(no, cus, date, amt=None, **kw):
    r = dict(no=no, cus=cus, date=date, amt=amt)
    r.update(kw)
    return r


DD_ROWS = [
    o('PO-2501', 'ABC Trading', D(2025, 9, 10), 20000, goods='T恤', qty=5000, ship=D(2025, 10, 15), pre_recv=6000, pre_cost=80000),
    o('PO-2502', 'ABC Trading', D(2025, 10, 20), 50000, goods='卫衣', qty=8000, ship=D(2025, 12, 10), rate=7.09, note='出货汇率按报关单'),
    o('GI-001', 'Global Imports', D(2025, 11, 5), 30000, goods='箱包', ship=D(2026, 2, 15), trate=0.09, note='退税率 9%'),
    o('EU-B-01', '欧洲客户B', D(2026, 1, 10), 15000, goods='鞋'),
    o('EU-B-02', '欧洲客户B', D(2026, 2, 1), 8000, goods='帽子', dep=0.5),
    o('CN-C-01', '国内客户C', D(2025, 11, 10), 60000, goods='礼品', ship=D(2025, 12, 1)),
    o('Z-AG-01', 'Zeta Co', D(2025, 12, 1), 40000, mode='代理', comm=1200, goods='面料（代客户采购）', ship=D(2026, 1, 20)),
    o('PO-2503', 'ABC Trading', D(2026, 2, 20), 12000, status='取消', note='客户取消，定金退回'),
    o('PO-2504', 'ABC Trading', D(2026, 3, 1), 25000, goods='围巾', ship=D(2026, 3, 25)),
    o('CN-C-02', '国内客户C', D(2026, 3, 5), 9000, goods='礼品', ship=D(2026, 4, 10)),
    o('OLD-01', 'ABC Trading', D(2025, 8, 1), 10000, goods='去年的单', ship=D(2025, 9, 1), pre_recv=4000),
    o('PO-2505', 'ABC Trading', D(2026, 3, 15), 20000, goods='毛衣'),
]
DD_BAD = [
    o('PO-2501', 'ABC Trading', D(2026, 1, 1), 100, hint='订单号重复'),
    o('X-2', '不存在的客户', D(2026, 1, 2), 100, hint='客户不在【客户】表'),
    o('X-3', 'Zeta Co', D(2026, 1, 3), mode='代理', hint='代理订单要填佣金'),
    o('X-4', '欧洲客户B', D(2026, 3, 10), 1000, ship=D(2026, 3, 5), hint='注意：出货日期早于下单日期'),
    o('X-5', '国内客户C', D(2026, 1, 5), 500, status='暂停', hint='状态只填'),
    o('X-6', 'ABC Trading', D(2026, 2, 1), 1000, pre_recv=500, hint='开账以后下的单不用填开账前的数'),
    o('X-7', '国内客户C', D(2026, 2, 2), 2000, rate=7.0, hint='注意：人民币客户不用填出货汇率'),
]


def p(date, sup, ord_, amt=None, **kw):
    r = dict(date=date, sup=sup, ord=ord_, amt=amt)
    r.update(kw)
    return r


CG_ROWS = [
    p(D(2025, 10, 5), '义乌工厂', 'PO-2501', None, goods='T恤补货', qty=3000, price=10),
    p(D(2025, 10, 3), '宁波五金厂', 'OLD-01', 2000, goods='配件（出货以后才到）', hint='（订单出货以后才到的'),
    p(D(2025, 11, 10), '义乌工厂', 'PO-2502', None, goods='卫衣', qty=20000, price=9.5),
    p(D(2025, 11, 25), '宁波五金厂', 'PO-2502', 35000, goods='辅料'),
    p(D(2025, 12, 20), '义乌工厂', 'PO-2502', 5000, goods='补货（出货以后）', hint='（订单出货以后才到的'),
    p(D(2025, 11, 15), '义乌工厂', 'CN-C-01', 45000, goods='礼品'),
    p(D(2026, 1, 8), '宁波五金厂', 'GI-001', 113000, goods='箱包', vrate=0.13, doc='专票 00012345'),
    p(D(2026, 1, 12), '义乌工厂', 'GI-001', 40000, goods='箱包配件'),
    p(D(2026, 1, 10), '苏州纺织', 'Z-AG-01', 280000, goods='面料（代客户采购）'),
    p(D(2026, 3, 10), '义乌工厂', 'PO-2504', None, goods='围巾', qty=10000, price=11.3, vrate='13%'),
    p(D(2026, 3, 12), '宁波五金厂', 'PO-2504', -1130, goods='退货', vrate=0.13),
    p(D(2026, 3, 20), '义乌工厂', 'CN-C-02', 5000, goods='礼品'),
    p(D(2026, 3, 22), '义乌工厂', 'EU-B-01', 50000, goods='鞋'),
    p(D(2025, 9, 20), '义乌工厂', 'PO-2501', 1000, goods='开账以前的', hint='（开账以前的不算'),
    p(D(2026, 3, 28), '宁波五金厂', 'GI-001', 11300, goods='出货以后补的箱包', vrate=0.13, hint='（订单出货以后才到的'),
]
CG_BAD = [
    p(D(2026, 2, 1), '义乌工厂', 'NOPE', 1000, hint='订单号在【订单】里找不到'),
    p(D(2026, 2, 2), '不存在的供应商', 'PO-2502', 1000, hint='供应商不在【供应商】表'),
    p(D(2026, 2, 25), '义乌工厂', 'PO-2503', 1000, hint='订单已经取消'),
    p(D(2026, 2, 3), '义乌工厂', None, 500, hint='没填订单号'),
    p(D(2026, 2, 4), '义乌工厂', 'PO-2502', 800, vrate='abc', hint='专票税率要填'),
]


def f_(date, sup, subj, ord_, amt, memo, **kw):
    r = dict(date=date, sup=sup, subj=subj, ord=ord_, amt=amt, memo=memo)
    r.update(kw)
    return r


FY_ROWS = [
    f_(D(2025, 10, 20), '深圳货代', '销售费用—海运费货代费', 'PO-2501', 8500, '海运费'),
    f_(D(2025, 12, 15), '深圳货代', '销售费用—海运费货代费', 'PO-2502', 12000, '海运费'),
    f_(D(2026, 2, 16), '报关行', '销售费用—报关报检费', 'GI-001', 800, '报关'),
    f_(D(2026, 1, 31), '深圳货代', '管理费用—其他', 'GI-001', 600, '仓储', hint='注意：这个科目不是订单费用'),
    f_(D(2026, 3, 26), '深圳货代', '销售费用—海运费货代费', 'PO-2504', 6000, '海运费'),
    f_(D(2026, 2, 28), '顺丰快递', '销售费用—样品快递费', None, 350, '样品快递'),
    f_(D(2026, 3, 15), '深圳货代', '销售费用—佣金支出', 'PO-2504', 1500, '介绍佣金'),
]
FY_BAD = [
    f_(D(2026, 1, 5), '深圳货代', '银行存款', None, 100, 'x', hint='这个科目不能在这里用'),
    f_(D(2026, 1, 6), None, '管理费用—其他', None, 100, 'x', hint='没填供应商'),
    f_(D(2026, 1, 7), '深圳货代', '销售费用—海运费货代费', 'NOPE', 100, 'x', hint='注意：订单号在【订单】里找不到'),
]


def z(date, acct, memo, inc=None, out=None, **kw):
    r = dict(date=date, acct=acct, memo=memo, inc=inc, out=out)
    r.update(kw)
    return r


SAL = '管理费用—工资'
ZJ_ROWS = [
    z(D(2025, 10, 8), '美元账户', '收 ABC PO-2501 尾款', 10000, cus='ABC Trading', ord='PO-2501'),
    z(D(2025, 10, 10), '人民币账户', '付义乌工厂', out=50000, sup='义乌工厂'),
    z(D(2025, 10, 25), '美元账户', '收 ABC OLD-01 尾款', 6000, cus='ABC Trading', ord='OLD-01'),
    z(D(2025, 10, 28), '美元账户', '结汇', out=20000, peer='人民币账户', xamt=142600),
    z(D(2025, 10, 31), '人民币账户', '10月工资', out=25000, subj=SAL),
    z(D(2025, 10, 31), '人民币账户', '手续费', out=120, subj='财务费用—银行手续费'),
    z(D(2025, 11, 5), '美元账户', '收 Global Imports 定金', 9000, cus='Global Imports'),
    z(D(2025, 11, 12), '人民币账户', '付宁波五金厂', out=20000, sup='宁波五金厂'),
    z(D(2025, 11, 18), '人民币账户', '利息收入', 35.6, subj='财务费用—利息'),
    z(D(2025, 11, 20), '现金', '买文具', out=800, subj='管理费用—办公费'),
    z(D(2025, 11, 30), '人民币账户', '11月工资', out=25000, subj=SAL),
    z(D(2025, 12, 15), '美元账户', '收 ABC PO-2502 定金', 15000, cus='ABC Trading', ord='PO-2502'),
    z(D(2025, 12, 20), '人民币账户', '付义乌工厂', out=100000, sup='义乌工厂'),
    z(D(2025, 12, 28), '美元账户', '付海运费（美元）', out=500, subj='销售费用—海运费货代费', ord='PO-2502'),
    z(D(2025, 12, 31), '人民币账户', '12月工资', out=25000, subj=SAL),
    z(D(2026, 1, 5), '美元账户', '收 Zeta 代采货款', 40000, subj='其他应付款—代收代付货款', ord='Z-AG-01'),
    z(D(2026, 1, 5), '人民币账户', '收国内客户C', 30000, cus='国内客户C', ord='CN-C-01'),
    z(D(2026, 1, 15), '美元账户', '收欧洲客户B 定金', 4500, cus='欧洲客户B', ord='EU-B-01'),
    z(D(2026, 1, 18), '美元账户', '结汇', out=30000, peer='人民币账户', xamt=211500),
    z(D(2026, 1, 20), '人民币账户', '付苏州纺织（代客户采购）', out=280000, sup='苏州纺织'),
    z(D(2026, 1, 25), '老板个人卡', '请客户吃饭', out=1500, subj='管理费用—业务招待费'),
    z(D(2026, 1, 28), '美元账户', '收 ABC PO-2502 尾款', 20000, rate=7.08, cus='ABC Trading', ord='PO-2502'),
    z(D(2026, 1, 31), '人民币账户', '1月工资', out=26000, subj=SAL),
    z(D(2026, 2, 5), '微信', '卖样品', 600, subj='其他业务收入'),
    z(D(2026, 2, 10), '美元账户', '收 Zeta 佣金', 1200, cus='Zeta Co'),
    z(D(2026, 2, 12), '人民币账户', '提现', out=3000, peer='现金'),
    z(D(2026, 2, 16), '人民币账户', '付报关行', out=800, sup='报关行'),
    z(D(2026, 2, 20), '美元账户', '收 ABC PO-2503 定金', 3600, cus='ABC Trading', ord='PO-2503'),
    z(D(2026, 2, 26), '人民币账户', '股东投入', 100000, subj='实收资本'),
    z(D(2026, 2, 28), '人民币账户', '2月工资', out=26000, subj=SAL),
    z(D(2026, 3, 2), '人民币账户', '购汇', out=70500, peer='美元账户', xamt=10000),
    z(D(2026, 3, 10), '美元二户', '收 Global Imports 尾款', 21000, cus='Global Imports'),
    z(D(2026, 3, 18), '美元账户', '付深圳货代', out=1000, sup='深圳货代'),
    z(D(2026, 3, 20), '人民币账户', '收 ABC PO-2505 定金（人民币）', 42180, cus='ABC Trading', ord='PO-2505', hint='注意：账户币种跟客户币种不一样'),
    z(D(2026, 3, 28), '人民币账户', '收国内客户C', 5000, cus='国内客户C', hint='注意：这个客户有几个订单'),
    z(D(2026, 3, 30), '人民币账户', '收出口退税', 1000, subj='其他应收款—应收出口退税'),
    z(D(2026, 3, 31), '人民币账户', '3月工资', out=27000, subj=SAL),
    z(D(2026, 3, 31), '美元账户', '退 ABC PO-2503 定金', out=3600, cus='ABC Trading', ord='PO-2503'),
    z(D(2026, 4, 10), '美元账户', '收欧洲客户B EU-B-02 定金', 2400, cus='欧洲客户B', ord='EU-B-02'),
    z(D(2025, 9, 28), '人民币账户', '开账以前的', 100, subj='其他业务收入', hint='（开账以前的不算'),
]
ZJ_BAD = [
    z(D(2026, 1, 10), '人民币账户', '收付都填了', 100, 100, cus='ABC Trading', hint='一行只填收入或支出一边'),
    z(D(2026, 1, 11), '人民币账户', '没分类', out=50, hint='科目没选'),
    z(D(2026, 1, 12), '美元账户', '客户写错', 100, cus='ABC Tradin', hint='客户不在【客户】表'),
    z(D(2026, 1, 13), '人民币账户', '转给自己', out=100, peer='人民币账户', hint='对方账户不对'),
    z(D(2026, 1, 14), '美元账户', '转人民币没填对方金额', out=100, peer='人民币账户', hint='转到别的币种的账户'),
    z(D(2026, 1, 16), '美元账户', '订单是别人的', 100, cus='欧洲客户B', ord='PO-2501', hint='订单号是别的客户的'),
    z(D(2026, 1, 17), '人民币账户', '选了自动科目', 100, subj='主营业务收入—货物销售', hint='这个科目是自动记的'),
    z(D(2026, 1, 19), '招商银行', '账户写错', out=100, subj=SAL, hint='账户不在【基础资料】'),
    z('2026年1月20日', '人民币账户', '日期写成字', out=100, subj=SAL, hint='日期不对'),
    z(D(2026, 1, 21), '人民币账户', '对方金额写了没转账', out=100, subj='管理费用—其他', xamt=50, hint='注意：对方金额只在内部转账用'),
    z(D(2026, 1, 22), '人民币账户', '人民币写了汇率', out=100, rate=7.0, subj='管理费用—其他', hint='注意：人民币账户不用填汇率'),
    z(D(2026, 1, 23), '人民币账户', '转现金被扣了手续费', out=1000, peer='现金', xamt=995, hint='注意：同币种转账金额不一样'),
]

SG_ROWS = [
    dict(date=D(2025, 12, 31), no='1', memo='计提折旧', subj='管理费用—折旧费', dr=500),
    dict(date=D(2025, 12, 31), no='1', memo='计提折旧', subj='累计折旧', cr=500),
    dict(date=D(2026, 3, 31), no='1', memo='计提附加税', subj='税金及附加', dr=300),
    dict(date=D(2026, 3, 31), no='1', memo='计提附加税', subj='应交税费—附加税费', cr=300),
    dict(date=D(2026, 3, 31), no='2', memo='预提所得税', subj='所得税费用', dr=1000),
    dict(date=D(2026, 3, 31), no='2', memo='预提所得税', subj='应交税费—企业所得税', cr=1000),
    dict(date=D(2026, 3, 15), no='A1', memo='房租（股东垫付）', subj='管理费用—房租水电', dr=2000),
    dict(date=D(2026, 3, 15), no='A1', memo='房租（股东垫付）', subj='其他应付款—其他', cr=1500),
    dict(date=D(2026, 3, 15), no='A1', memo='房租（股东垫付）', subj='其他应付款—股东借款', cr=500),
]
SG_BAD = [
    dict(date=D(2026, 2, 28), no='9', memo='不平的', subj='管理费用—其他', dr=100, hint='这张凭证借贷不平'),
    dict(date=D(2026, 2, 28), no='9', memo='不平的', subj='其他应付款—其他', cr=90, hint='这张凭证借贷不平'),
    dict(date=D(2026, 2, 28), no='8', memo='选了银行', subj='银行存款', dr=100, hint='货币资金、应收应付不能在手工凭证记'),
    dict(date=D(2026, 2, 28), no='8', memo='', subj='管理费用—其他', cr=100, hint='这张凭证借贷不平'),
]
QC_ROWS = [dict(subj='固定资产', dr=12000), dict(subj='累计折旧', cr=3000), dict(subj='实收资本', cr=100000),
           dict(subj='应交税费—应交增值税', cr=1200), dict(subj='其他应收款—押金保证金', dr=5000)]
QC_BAD = [dict(subj='应收账款', dr=100, hint='资金账户、客户、供应商的期初'), dict(subj='库存商品', dr=100, hint='库存商品在【订单】'),
          dict(subj='管理费用—工资', dr=100, hint='损益类科目没有期初'), dict(subj='短期借款', dr=100, cr=100, hint='借方、贷方只填一边')]


def data():
    bad = (lambda lst: []) if CLEAN else (lambda lst: lst)
    return dict(acc=ACCS + bad(ACCS_BAD), kh=CUS + bad(CUS_BAD), gy=SUP + bad(SUP_BAD), km=KM_ADD + bad(KM_BAD),
                dd=DD_ROWS + bad(DD_BAD), cg=CG_ROWS + bad(CG_BAD), fy=FY_ROWS + bad(FY_BAD), zj=ZJ_ROWS + bad(ZJ_BAD),
                sg=SG_ROWS + bad(SG_BAD), qc=QC_ROWS + bad(QC_BAD), rates=rates())


# ============================================================================= write them into the entry book
def fill(wb, tax=False):
    d = data()
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = TITLE
    jc[f'B{SET["open"]}'] = OPEN
    jc[f'B{SET["asof"]}'] = ASOF
    jc[f'B{SET["tax"]}'] = '是' if tax else '否'
    jc[f'B{SET["maker"]}'] = '张会计'
    jc[f'B{SET["checker"]}'] = '李经理'
    for i, a in enumerate(d['acc']):
        for k, v in zip(['name', 'cur', 'type', 'open', 'orate', 'no'], a[:6]):
            jc[f'{ACCc[k]}{ACC0 + i}'] = v
        jc[f'{ACCc["note"]}{ACC0 + i}'] = None
    hl = wb[HL]
    for k in range(N_HL):
        y, m = divmod(OPEN.month - 1 + k, 12)
        ym = (OPEN.year + y) * 100 + m + 1
        if ym in d['rates']:
            b, c = d['rates'][ym]
            hl[f'{HLc["rate"]}{HL0 + k}'] = b
            hl[f'{HLc["eom"]}{HL0 + k}'] = c
    km = wb[KM]
    for i, row in enumerate(d['km']):
        x = KM0 + len(PRE_SUBJ) + i
        for k, v in zip(['code', 'gl', 'det', 'item', 'ofee', 'note'], row[:6]):
            km[f'{KMc[k]}{x}'] = v
    for sh, C, lst, keys in ((KH, KHc, d['kh'], ['name', 'full', 'country', 'cur', 'term', 'open', 'orate']),
                             (GY, GYc, d['gy'], ['name', 'full', 'contact', 'phone', 'term', 'open'])):
        ws = wb[sh]
        for i, row in enumerate(lst):
            for k, v in zip(keys, row):
                ws[f'{C[k]}{R0 + i}'] = v

    def put(sh, C, rows, keys):
        ws = wb[sh]
        for i, r in enumerate(rows):
            for k in keys:
                if r.get(k) is not None:
                    ws[f'{C[k]}{R0 + i}'] = r[k]
    put(DD, DDc, d['dd'], DD_INPUT + DD_CALC)
    put(CG, CGc, d['cg'], CG_INPUT + CG_CALC)
    put(FY, FYc, d['fy'], FY_INPUT)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ZJ_CALC)
    put(SG, SGc, d['sg'], SG_INPUT)
    put(QC, QCc, d['qc'], QC_INPUT)


def views():
    """(label, 年, 月, 出口退税, 客户对账单 (客户, 起, 止), 供应商对账单, 凭证号 (from the model))"""
    return [('2025年12月', 2025, 12, False, ('ABC Trading', None, None), (None, None, None), 'fx'),
            ('2026年3月', 2026, 3, False, ('Global Imports', D(2026, 1, 1), D(2026, 3, 31)), ('义乌工厂', None, None), 'sg:A1'),
            ('2026年2月 出口退税', 2026, 2, True, (None, None, None), ('宁波五金厂', D(2025, 10, 1), None), 'dd:GI-001'),
            ('2026年1月', 2026, 1, False, ('国内客户C', None, None), ('深圳货代', D(2026, 1, 1), D(2026, 2, 28)), 'zj:结汇')]


def fill_for(view, M):
    label, y, m, tax, kdz, gdz, pz = view

    def f(wb):
        fill(wb, tax)
        h = wb[HOME]
        h['B4'] = y
        h['D4'] = m
        for sh, sel in ((KDZ, kdz), (GDZ, gdz)):
            ws = wb[sh]
            ws['B3'], ws['D3'], ws['F3'] = sel
        wb[PZ]['B3'] = M.pick_voucher(pz, y * 100 + m)
    return f


# ============================================================================= the model
ITEM_CLS = {n: c for n, c, _d in ITEMS}
ITEM_DIR = {n: d_ for n, _c, d_ in ITEMS}
KEY_OF_ROW = {v: k for k, v in SYS.items()}


class Model:
    def __init__(self, tax=False):
        self.tax = 1 if tax else 0
        self.d = data()
        self.open, self.asof = S(OPEN), S(ASOF)
        self.settings()
        self.subjects()
        self.rates_()
        self.accounts()
        self.parties()
        self.orders_basic()
        self.purchases()
        self.fees()
        self.cash()
        self.manual()
        self.opening()
        self.orders_more()
        self.numbering()
        self.balances()
        self.journal()

    # ---------------------------------------------------------------- settings, 科目表, 汇率
    def settings(self):
        self.cterm, self.sterm, self.dep0, self.trate0 = TERM_C, TERM_S, DEP0, TRATE0
        self.open_ym = ymof(self.open)

    def subjects(self):
        rows = [list(s_[:6]) + [s_[6]] for s_ in PRE_SUBJ] + [list(r[:6]) + [None] for r in self.d['km']]
        rows += [[None] * 7] * (N_KM - len(rows))
        self.km = []
        fulls = []
        for i, (code, gl, det, item, ofee, note, key) in enumerate(rows, 1):
            gl_, det_ = tx(gl), tx(det)
            full = '' if gl_ == '' else (gl_ if det_ == '' else f'{gl_}—{det_}')
            fulls.append(full)
            self.km.append(dict(i=i, code=tx(code), gl=gl_, det=det_, item=tx(item), ofee=tx(ofee), key=key, full=full,
                                hint=(rows[i - 1] + [None])[7] if False else None))
        bad_hints = {len(PRE_SUBJ) + len(KM_ADD) + j + 1: r[6] for j, r in enumerate(KM_BAD)} if not CLEAN else {}
        for k in self.km:
            i = k['i']
            code = k['code']
            try:
                glc = int(float(code[:4])) if code[:4] else 0
            except ValueError:
                glc = 0
            k['glc'] = glc
            k['item_i'] = ITEM_I.get(k['item'], 0)
            k['cls'] = ITEM_CLS.get(k['item'], 0)
            k['use'] = -1 if k['gl'] == '' else (SYS_USE.get(k['key'], USE_NORMAL) if k['key'] else USE_NORMAL)
            k['first'] = 1 if k['full'] and match(fulls, k['full']) == i else 0
            k['ok'] = 1 if (glc >= 1000 and len(code) >= 4 and k['gl'] and (k['item_i'] > 0 or k['use'] == USE_TR) and k['first']) else 0
            k['of'] = 1 if k['ok'] and k['ofee'] == '是' else 0
            k['dirn'] = ITEM_DIR.get(k['item'], '')
            try:
                rest = int(code[4:8]) if code[4:8] else 0
            except ValueError:
                rest = 0
            k['skey'] = glc * 10000000 + rest * 1000 + i if k['ok'] else ''
            k['exp'] = code if k['key'] else ''
            k['hint'] = bad_hints.get(i)
        self.km_full = fulls
        for k in self.km:
            k['tip'] = self.km_tip(k)
        f1 = [k for k in self.km if k['ok'] and k['use'] in (USE_AR, USE_AP, USE_TR, USE_NORMAL)]
        f2 = [k for k in self.km if k['ok'] and k['use'] in (USE_SYS, USE_NORMAL)]
        self.l1 = [k['full'] for k in f1]
        self.l2 = [k['full'] for k in f2]

    def km_tip(self, k):
        if not (k['code'] or k['gl'] or k['det'] or k['item']):
            return ''
        code = k['code']
        codes = [x['code'] for x in self.km]
        dup = sum(1 for c in codes if c.lower() == code.lower()) > 1
        glname_diff = any(x['glc'] == k['glc'] and x['gl'] != k['gl'] for x in self.km)
        return first([
            (k['exp'] != '' and code != k['exp'], '系统科目：代码不要改（自动凭证按这一行记；改回原来的代码）'),
            (code == '', '没填代码'),
            (k['glc'] < 1000 or len(code) < 4, '代码要是数字（总账 4 位、明细 6 位，例如 560101）'),
            (k['gl'] == '', '没填总账科目'),
            (wild(k['full']), WILD),
            (k['first'] == 0, '科目重复（总账＋明细跟上面一行一样，只认第一个）'),
            (k['item'] == '' and k['use'] != USE_TR, '报表项目没选（资产负债表、利润表放哪一行）'),
            (k['item'] != '' and k['item_i'] == 0, '报表项目要从下拉选'),
            (k['ofee'] != '' and k['ofee'] != '是', '订单费用只填「是」（空着＝不算进订单）'),
            (k['ok'] == 1 and dup, '注意：代码跟别的行重复'),
            (k['ok'] == 1 and glname_diff, '注意：同一个总账代码，总账科目的名字不一样（科目余额表用第一行的）'),
            (k['of'] == 1 and k['cls'] != 5, '注意：订单费用一般是费用、成本类的科目'),
            (k['exp'] != '', '（系统：自动凭证要用这一行，代码不要改、不要删）'),
        ])

    def sidx(self, v):
        return match(self.km_full, v)

    def use_of(self, s):
        if s == 0:
            return -1
        k = self.km[s - 1]
        return -1 if k['ok'] == 0 else k['use']

    def rates_(self):
        r = self.d['rates']
        self.hl = []
        prev = 0
        for k in range(N_HL):
            y, m = divmod(OPEN.month - 1 + k, 12)
            ym = (OPEN.year + y) * 100 + m + 1
            b, c = r.get(ym, (None, None))
            ru = b if isnum(b) and b > 0 else prev
            prev = ru
            self.hl.append(dict(ym=ym, b=b, c=c, rate_u=ru))
        for k, h in enumerate(self.hl):
            nb = self.hl[k + 1]['b'] if k + 1 < len(self.hl) else None
            if isnum(h['c']) and h['c'] > 0:
                h['eom_u'] = h['c']
            elif k + 1 < len(self.hl) and isnum(nb) and nb > 0:
                h['eom_u'] = nb
            else:
                h['eom_u'] = h['rate_u']
        self.hl_by = {h['ym']: h for h in self.hl}
        self.rate0 = self.hl[0]['rate_u']

    def mrate(self, ym):
        h = self.hl_by.get(ym)
        return h['rate_u'] if h else 0

    def eom(self, ym):
        h = self.hl_by.get(ym)
        return h['eom_u'] if h else 0

    # ---------------------------------------------------------------- accounts, customers, suppliers
    def accounts(self):
        lst = self.d['acc']
        self.acc = []
        names = [a[0] for a in lst] + [None] * (N_ACC - len(lst))
        self.acc_names = names
        for j in range(1, N_ACC + 1):
            a = lst[j - 1] if j - 1 < len(lst) else (None,) * 7
            name, cur, typ, open_, orate, no = a[:6]
            hint = a[6] if len(a) > 6 else None
            n = tx(name)
            cur_i = 0 if n == '' else (1 if tx(cur) in ('', '人民币') else (2 if tx(cur) == '美元' else 0))
            t = tx(typ)
            s = 0 if n == '' else (SYS['bank'] if t == '' else (SYS[ACC_TYPE_KEY[t]] if t in ACC_TYPE_KEY else 0))
            orate_u = 1 if cur_i != 2 else (orate if isnum(orate) and orate > 0 else self.rate0)
            self.acc.append(dict(j=j, name=n, cur=cur, cur_i=cur_i, type=t, s=s, open=N(open_), orate=orate, orate_u=orate_u,
                                 open_c=xr(N(open_) * orate_u) if n else 0, first=1 if n and match(names, n) == j else 0, hint=hint))

    def parties(self):
        self.kh, self.gy = [], []
        lst = self.d['kh']
        names = [c[0] for c in lst] + [None] * (N_KH - len(lst))
        self.kh_names = names
        for j in range(1, N_KH + 1):
            c = lst[j - 1] if j - 1 < len(lst) else (None,) * 8
            name, full, country, cur, term, open_, orate = c[:7]
            n = tx(name)
            cur_i = 0 if n == '' else (2 if tx(cur) in ('', '美元') else (1 if tx(cur) == '人民币' else 0))
            orate_u = 1 if cur_i != 2 else (orate if isnum(orate) and orate > 0 else self.rate0)
            self.kh.append(dict(j=j, name=n, cur=cur, cur_i=cur_i, term=term, term_u=term if isnum(term) else self.cterm, open=N(open_),
                                orate=orate, orate_u=orate_u, open_c=xr(N(open_) * orate_u) if n else 0,
                                first=1 if n and match(names, n) == j else 0, hint=c[7] if len(c) > 7 else None))
        lst = self.d['gy']
        names = [c[0] for c in lst] + [None] * (N_GY - len(lst))
        self.gy_names = names
        for j in range(1, N_GY + 1):
            c = lst[j - 1] if j - 1 < len(lst) else (None,) * 7
            name, full, contact, phone, term, open_ = c[:6]
            n = tx(name)
            self.gy.append(dict(j=j, name=n, term=term, term_u=term if isnum(term) else self.sterm, open=N(open_),
                                first=1 if n and match(names, n) == j else 0, hint=c[6] if len(c) > 6 else None))

    def cus_i(self, v):
        return match(self.kh_names, v)

    def sup_i(self, v):
        return match(self.gy_names, v)

    def acct_i(self, v):
        if tx(v) == '':
            return 1 if self.acc_names[0] else 0
        return match(self.acc_names, v)

    # ---------------------------------------------------------------- orders
    def orders_basic(self):
        rows = self.d['dd']
        self.dd = []
        keys = [keyof(r.get('no')) for r in rows] + [''] * (N_DD - len(rows))
        self.dd_keys = keys
        for i in range(1, N_DD + 1):
            r = dict(rows[i - 1]) if i - 1 < len(rows) else {}
            r['i'] = i
            r['key'] = keys[i - 1]
            r['first'] = 1 if r['key'] and match(keys, r['key']) == i else 0
            r['cus_i'] = self.cus_i(r.get('cus'))
            r['cur_i'] = self.kh[r['cus_i'] - 1]['cur_i'] if r['cus_i'] else 0
            md = tx(r.get('mode'))
            r['mode_i'] = 1 if md in ('', '买断') else (2 if md == '代理' else 0)
            r['date_u'] = S(r.get('date'))
            r['ok'] = 1 if (r['key'] and r['first'] and r['cus_i'] and r['date_u'] and r['mode_i'] and
                            (isnum(r.get('comm')) if r['mode_i'] == 2 else isnum(r.get('amt')))) else 0
            r['ship_u'] = S(r.get('ship'))
            r['canc'] = 1 if tx(r.get('status')) == '取消' else 0
            r['ship_e'] = r['ship_u'] if (r['ok'] and not r['canc'] and r['ship_u'] > 0) else 0
            r['post'] = 1 if r['ship_e'] > 0 and r['ship_e'] >= self.open else 0
            r['pend'] = 1 if (r['ok'] and not r['canc'] and (r['ship_e'] == 0 or r['ship_e'] > self.asof)) else 0
            r['sym'] = ymof(r['ship_e']) if r['post'] else 0
            no = tx(r.get('no'))
            # light green defaults
            r['dep_c'] = r['dep'] if 'dep' in r else (self.dep0 if no and r['mode_i'] == 1 else '')
            r['rate_c'] = r['rate'] if 'rate' in r else ('' if (r['cur_i'] != 2 or r['ship_u'] == 0) else self.mrate(ymof(r['ship_u'])))
            r['trate_c'] = r['trate'] if 'trate' in r else (self.trate0 if (self.tax and no and r['mode_i'] == 1) else '')
            r['rate_u'] = 1 if r['cur_i'] == 1 else (r['rate_c'] if isnum(r['rate_c']) and r['rate_c'] > 0 else 0)
            r['base_o'] = xr(N(r.get('comm')) if r['mode_i'] == 2 else N(r.get('amt'))) if r['ok'] else 0
            r['rev_c'] = xr(r['base_o'] * r['rate_u']) if r['post'] else 0
            r['pre_c'] = (xr(N(r.get('pre_cost'))) if (r['ok'] and r['mode_i'] == 1 and r['date_u'] < self.open and
                                                       not (r['ship_e'] > 0 and r['ship_e'] < self.open)) else 0)
            r['precv_u'] = xr(N(r.get('pre_recv'))) if (r['ok'] and r['date_u'] < self.open) else 0
            tu = rate_of(r['trate_c'])
            r['trate_u'] = 0 if (not r['ok'] or r['mode_i'] != 1 or not self.tax) else (0 if tu == '' else tu)
            r['dep_u'] = pct(r['dep_c']) if isnum(r['dep_c']) else 0
            r['due_u'] = r['ship_e'] + self.kh[r['cus_i'] - 1]['term_u'] if (r['ship_e'] and r['cus_i']) else 0
            self.dd.append(r)
        for p_ in self.kh:
            mine = [r for r in self.dd if r['cus_i'] == p_['j'] and r['ok']]
            p_['nord'] = len(mine) if p_['name'] else 0
            p_['ord1'] = tx(mine[-1].get('no')) if p_['nord'] == 1 else ''

    def ord_i(self, v):
        k = keyof(v)
        if not k:
            return 0
        pos = match(self.dd_keys, k)
        return pos if pos and self.dd[pos - 1]['ok'] else 0

    # ---------------------------------------------------------------- purchases
    def purchases(self):
        rows = self.d['cg']
        self.cg = []
        for i in range(1, N_CG + 1):
            r = dict(rows[i - 1]) if i - 1 < len(rows) else {}
            r['i'] = i
            r['amt_c'] = r['amt'] if r.get('amt') is not None else (xr(r['qty'] * r['price']) if isnum(r.get('qty')) and isnum(r.get('price')) else '')
            r['date_u'] = S(r.get('date'))
            r['ym'] = ymof(r['date_u']) if r['date_u'] else 0
            r['sup_i'] = self.sup_i(r.get('sup'))
            r['okey'] = keyof(r.get('ord'))
            r['ord_i'] = self.ord_i(r.get('ord'))
            o_ = self.dd[r['ord_i'] - 1] if r['ord_i'] else None
            r['mode_i'] = o_['mode_i'] if o_ else 1
            r['ship'] = o_['ship_e'] if o_ else 0
            r['amt_u'] = xr(r['amt_c']) if isnum(r['amt_c']) else 0
            r['ok'] = 1 if (r['date_u'] >= self.open and r['sup_i'] and r['amt_u'] != 0) else 0
            r['late'] = 1 if (r['ok'] and r['mode_i'] == 1 and r['ship'] > 0 and r['date_u'] > r['ship']) else 0
            vr = rate_of(r.get('vrate'))
            r['vr_u'] = 0 if vr == '' else vr
            r['ts'] = 1 if (r['ok'] and self.tax and r['mode_i'] == 1 and r['vr_u'] > 0) else 0
            r['tro'] = o_['trate_u'] if o_ else 0
            if r['ok']:
                r['ex'] = xr(r['amt_u'] / (1 + r['vr_u'])) if r['ts'] else r['amt_u']
                r['tax'] = xr(r['amt_u'] - r['ex'])
            else:
                r['ex'] = r['tax'] = ''
            r['tr'] = xr(N(r['ex']) * r['tro']) if r['ts'] else 0
            r['tz'] = xr(N(r['tax']) - r['tr']) if r['ts'] else 0
            r['due'] = r['date_u'] + self.gy[r['sup_i'] - 1]['term_u'] if r['ok'] else 0
            ok, late, mode = r['ok'], r['late'], r['mode_i']
            r['v'] = [N(r['ex']) if (ok and mode == 1 and not late) else 0, N(r['ex']) if late else 0, r['amt_u'] if (ok and mode == 2) else 0,
                      N(r['tax']) if (ok and mode == 1 and not late) else 0, r['tr'] if late else 0, r['tz'] if late else 0,
                      -r['amt_u'] if ok else 0]
            r['to'] = '' if not ok else ('代收代付（代理订单）' if mode == 2 else ('直接计成本（出货以后到的）' if late else '库存商品'))
            self.cg.append(r)

    # ---------------------------------------------------------------- 费用登记
    def fees(self):
        rows = self.d['fy']
        self.fy = []
        for i in range(1, N_FY + 1):
            r = dict(rows[i - 1]) if i - 1 < len(rows) else {}
            r['i'] = i
            r['date_u'] = S(r.get('date'))
            r['ym'] = ymof(r['date_u']) if r['date_u'] else 0
            r['sup_i'] = self.sup_i(r.get('sup'))
            r['s1'] = self.sidx(r.get('subj'))
            r['use'] = self.use_of(r['s1'])
            r['okey'] = keyof(r.get('ord'))
            r['ord_i'] = self.ord_i(r.get('ord'))
            r['amt_u'] = xr(r['amt']) if isnum(r.get('amt')) else 0
            r['ok'] = 1 if (r['date_u'] >= self.open and r['sup_i'] and r['use'] == USE_NORMAL and r['amt_u'] != 0) else 0
            r['oexp'] = r['amt_u'] if (r['ok'] and r['ord_i'] and self.km[r['s1'] - 1]['of']) else 0
            r['due'] = r['date_u'] + self.gy[r['sup_i'] - 1]['term_u'] if r['ok'] else 0
            r['v'] = [r['amt_u'] if r['ok'] else 0, -r['amt_u'] if r['ok'] else 0]
            self.fy.append(r)

    # ---------------------------------------------------------------- 资金台帐
    def cash(self):
        rows = self.d['zj']
        self.zj = []
        for i in range(1, N_ZJ + 1):
            r = dict(rows[i - 1]) if i - 1 < len(rows) else {}
            r['i'] = i
            r['date_u'] = S(r.get('date')) if isinstance(r.get('date'), D) else 0
            r['ym'] = ymof(r['date_u']) if r['date_u'] else 0
            r['acct_i'] = self.acct_i(r.get('acct')) if r else (1 if self.acc_names[0] else 0)
            a = self.acc[r['acct_i'] - 1] if r['acct_i'] else None
            r['cur_i'] = a['cur_i'] if a else 0
            r['s1'] = a['s'] if a else 0
            r['cus_i'] = self.cus_i(r.get('cus'))
            r['sup_i'] = self.sup_i(r.get('sup'))
            g, h, kk = tx(r.get('cus')), tx(r.get('sup')), tx(r.get('peer'))
            # light green defaults
            r['subj_c'] = r['subj'] if 'subj' in r else (self.km[SYS['transfer'] - 1]['full'] if kk else (
                self.km[SYS['ar'] - 1]['full'] if g else (self.km[SYS['ap'] - 1]['full'] if h else '')))
            r['sub_i'] = self.sidx(r['subj_c'])
            r['use'] = self.use_of(r['sub_i'])
            mr = self.mrate(r['ym']) if r['date_u'] else 0
            r['mrate'] = mr
            r['rate_c'] = r['rate'] if 'rate' in r else (mr if (r['cur_i'] == 2 and r['date_u'] > 0) else '')
            ord_default = (self.kh[r['cus_i'] - 1]['ord1'] if (r['cus_i'] and r['sub_i'] == SYS['ar'] and self.kh[r['cus_i'] - 1]['nord'] == 1)
                           else '')
            r['ord_c'] = r['ord'] if 'ord' in r else ord_default
            pi = 0 if kk == '' else match(self.acc_names, kk)
            r['peer_i'] = 0 if pi == r['acct_i'] else pi
            r['curb'] = self.acc[r['peer_i'] - 1]['cur_i'] if r['peer_i'] else 0
            r['rate_u'] = 1 if r['cur_i'] == 1 else (r['rate_c'] if isnum(r['rate_c']) and r['rate_c'] > 0 else 0)
            r['rateb'] = 0 if not r['peer_i'] else (r['rate_u'] if r['curb'] == r['cur_i'] else (1 if r['curb'] == 1 else mr))
            inc, out = N(r.get('inc')), N(r.get('out'))
            net = inc - out
            r['net'] = net
            xamt = r.get('xamt')
            r['xb'] = 0 if not r['peer_i'] else (abs(xamt) if isnum(xamt) else (abs(net) if r['curb'] == r['cur_i'] else 0))
            r['ok'] = 1 if (r['date_u'] >= self.open and r['date_u'] > 0 and r['acct_i'] and (inc != 0 or out != 0)
                            and not (inc != 0 and out != 0)) else 0
            use = r['use']
            if not r['ok']:
                kind = 0
            elif use == USE_TR:
                kind = 1 if (r['peer_i'] and r['xb'] > 0) else 9
            elif r['peer_i']:
                kind = 9
            elif use == USE_AR:
                kind = 2 if r['cus_i'] else 9
            elif use == USE_AP:
                kind = 3 if r['sup_i'] else 9
            elif use == USE_NORMAL:
                kind = 4
            else:
                kind = 9
            r['kind'] = kind
            v1 = xr(net * r['rate_u']) if r['ok'] else 0
            r['s2'] = 0 if kind == 0 else (self.acc[r['peer_i'] - 1]['s'] if kind == 1 else (SYS['pending'] if kind == 9 else r['sub_i']))
            r['t2'] = kind if kind in (1, 2, 3) else 0
            r['a2'] = {1: r['peer_i'], 2: r['cus_i'], 3: r['sup_i']}.get(kind, 0)
            r['ob'] = -sign(net) * r['xb'] if kind == 1 else 0
            v2 = 0 if kind == 0 else (xr(r['ob'] * r['rateb']) if kind == 1 else -v1)
            v3 = xr(-(v1 + v2)) if kind == 1 else 0
            r['v'] = [v1, v2, v3]
            r['oa'] = net if r['ok'] else 0
            r['ccur'] = self.kh[r['cus_i'] - 1]['cur_i'] if r['cus_i'] else 0
            if kind != 2:
                aro = 0
            elif r['ccur'] == r['cur_i']:
                aro = -net
            elif r['ccur'] == 1:
                aro = v2
            else:
                aro = xr(v2 / mr) if mr > 0 else 0
            r['aro'] = aro
            r['okey'] = keyof(r['ord_c'])
            r['ord_i'] = self.ord_i(r['ord_c'])
            r['ocus'] = self.dd[r['ord_i'] - 1]['cus_i'] if r['ord_i'] else 0
            r['orecv'] = -aro if (kind == 2 and r['ord_i'] and r['ocus'] == r['cus_i']) else 0
            r['oexp'] = v2 if (kind == 4 and r['ord_i'] and self.km[r['sub_i'] - 1]['of']) else 0
            r['oagent'] = v2 if (kind == 4 and r['ord_i'] and r['sub_i'] == SYS['agent']) else 0
            self.zj.append(r)

    # ---------------------------------------------------------------- 手工凭证
    def manual(self):
        rows = self.d['sg']
        self.sg = []
        for i in range(1, N_SG + 1):
            r = dict(rows[i - 1]) if i - 1 < len(rows) else {}
            r['i'] = i
            r['date_u'] = S(r.get('date'))
            r['ym'] = ymof(r['date_u']) if r['date_u'] else 0
            r['s1'] = self.sidx(r.get('subj'))
            r['use'] = self.use_of(r['s1'])
            dr_, cr_ = N(r.get('dr')), N(r.get('cr'))
            r['v'] = xr(dr_ - cr_)
            r['pre'] = 1 if (r['date_u'] >= self.open and r['date_u'] > 0 and tx(r.get('no')) and r['use'] in (USE_SYS, USE_NORMAL)
                             and not (dr_ != 0 and cr_ != 0) and r['v'] != 0) else 0
            r['gk'] = '' if (not r['date_u'] or not tx(r.get('no'))) else f'{r["ym"]}|{tx(r.get("no"))}'
            self.sg.append(r)
        for r in self.sg:
            r['bal'] = xr(sum(x['v'] for x in self.sg if x['gk'] == r['gk'] and x['pre'])) if r['gk'] else 0
            r['ok'] = 1 if r['pre'] and abs(r['bal']) < 0.005 else 0
            r['gko'] = r['gk'] if r['ok'] else ''
        seen, kmonth = {}, {}
        for r in self.sg:
            if not r['ok']:
                r['first'] = r['k'] = r['ln'] = 0
                continue
            seen[r['gk']] = seen.get(r['gk'], 0) + 1
            r['ln'] = seen[r['gk']]
            r['first'] = 1 if r['ln'] == 1 else 0
            if r['first']:
                kmonth[r['ym']] = kmonth.get(r['ym'], 0) + 1
                r['k'] = kmonth[r['ym']]
            else:
                r['k'] = next(x['k'] for x in self.sg if x['gko'] == r['gk'] and x['first'])

    def opening(self):
        rows = self.d['qc']
        self.qc = []
        for i in range(1, N_QC + 1):
            r = dict(rows[i - 1]) if i - 1 < len(rows) else {}
            r['s'] = self.sidx(r.get('subj'))
            r['use'] = self.use_of(r['s'])
            r['cls'] = self.km[r['s'] - 1]['cls'] if r['s'] else 0
            dr_, cr_ = N(r.get('dr')), N(r.get('cr'))
            r['net'] = xr(dr_ - cr_)
            r['ok'] = 1 if (r['use'] == USE_NORMAL and 1 <= r['cls'] <= 3 and not (dr_ != 0 and cr_ != 0) and r['net'] != 0) else 0
            self.qc.append(r)

    # ---------------------------------------------------------------- orders: what the other sheets add
    def orders_more(self):
        for r in self.dd:
            i = r['i']
            mine_cg = [c for c in self.cg if c['ord_i'] == i and c['ok']]
            if r['post'] and r['mode_i'] == 1:
                pre = [c for c in mine_cg if c['date_u'] <= r['ship_e']]
                r['cost_in'] = sum(N(c['ex']) for c in pre)
                r['ctr'] = xr(r['pre_c'] + r['cost_in'])
                r['tr'] = xr(sum(c['tr'] for c in pre))
                r['tz'] = xr(sum(c['tz'] for c in pre))
            else:
                r['cost_in'] = r['ctr'] = r['tr'] = r['tz'] = 0
            r['v'] = [r['rev_c'], -r['rev_c'] if r['mode_i'] == 1 else 0, -r['rev_c'] if r['mode_i'] == 2 else 0, r['ctr'], -r['ctr'],
                      r['tr'], r['tz'], -(r['tr'] + r['tz'])]
            if not r['post']:
                r['v'] = [0] * 8

    def numbering(self):
        def nums(rows, ymk='ym', okk='ok'):
            cnt = {}
            for r in rows:
                if r.get(okk):
                    cnt[r[ymk]] = cnt.get(r[ymk], 0) + 1
                    r['vn'] = cnt[r[ymk]]
                else:
                    r['vn'] = 0
            return cnt
        self.n_cg = nums(self.cg)
        n_fy = nums(self.fy)
        self.n_fy = n_fy
        for r in self.fy:
            if r['ok']:
                r['vn'] += self.n_cg.get(r['ym'], 0)
        self.n_dd = nums(self.dd, 'sym', 'post')
        for r in self.dd:
            if r['post']:
                r['vn'] += self.n_cg.get(r['sym'], 0) + n_fy.get(r['sym'], 0)
        self.n_zj = nums(self.zj)
        self.n_sg = {}
        for r in self.sg:
            if r['ok']:
                r['vn'] = self.n_cg.get(r['ym'], 0) + n_fy.get(r['ym'], 0) + self.n_dd.get(r['ym'], 0) + r['k']
                if r['first']:
                    self.n_sg[r['ym']] = self.n_sg.get(r['ym'], 0) + 1
            else:
                r['vn'] = 0
        for rows, ymk, okk in ((self.cg, 'ym', 'ok'), (self.fy, 'ym', 'ok'), (self.dd, 'sym', 'post'), (self.zj, 'ym', 'ok')):
            for r in rows:
                r['vk'] = r[ymk] * 10000 + r['vn'] if r.get(okk) else 0
                r['vtot'] = sum(max(v, 0) for v in r['v']) if r.get(okk) else 0
        for r in self.sg:
            r['vk'] = r['ym'] * 10000 + r['vn'] if r.get('first') else 0
            r['lk'] = (r['ym'] * 10000 + r['vn']) * 100 + r['ln'] if r['ok'] else 0
            r['vtot'] = sum(x['v'] for x in self.sg if x['gko'] == r['gk'] and x['v'] > 0) if r.get('first') else 0

    # ---------------------------------------------------------------- entry-book balances
    def balances(self):
        a_ = self.asof
        for a in self.acc:
            j = a['j']
            a['bal'] = xr(a['open'] + sum(r['oa'] for r in self.zj if r['acct_i'] == j and r['date_u'] <= a_)
                          + sum(r['ob'] for r in self.zj if r['peer_i'] == j and r['date_u'] <= a_)) if a['name'] else ''
        for p_ in self.kh:
            j = p_['j']
            if not p_['name']:
                p_['bal'] = p_['pend'] = ''
                continue
            p_['bal'] = xr(p_['open'] + sum(r['base_o'] for r in self.dd if r['cus_i'] == j and r['post'] and r['ship_e'] <= a_)
                           + sum(r['aro'] for r in self.zj if r['a2'] == j and r['t2'] == 2 and r['date_u'] <= a_))
            p_['pend'] = sum(1 for r in self.dd if r['cus_i'] == j and r['pend'])
        for p_ in self.gy:
            j = p_['j']
            p_['bal'] = '' if not p_['name'] else xr(
                p_['open'] - sum(r['v'][6] for r in self.cg if r['sup_i'] == j and r['date_u'] <= a_)
                - sum(r['v'][1] for r in self.fy if r['sup_i'] == j and r['date_u'] <= a_)
                - sum(r['v'][1] for r in self.zj if r['a2'] == j and r['t2'] == 3 and r['date_u'] <= a_))
        # running balance on 资金台帐
        for r in self.zj:
            if r['ok']:
                a = r['acct_i']
                upto = self.zj[:r['i']]
                r['bal'] = xr(self.acc[a - 1]['open'] + sum(x['oa'] for x in upto if x['acct_i'] == a)
                              + sum(x['ob'] for x in upto if x['peer_i'] == a))
            else:
                r['bal'] = ''
        # orders: the visible columns (to 截止)
        for r in self.dd:
            i, ok = r['i'], r['ok']
            if not ok:
                continue
            canc = r['canc']
            r['recv'] = xr(r['precv_u'] + sum(z_['orecv'] for z_ in self.zj if z_['ord_i'] == i and z_['date_u'] <= a_))
            r['left'] = xr((0 if canc else r['base_o']) - r['recv'])
            shipped = r['ship_e'] > 0 and r['ship_e'] <= a_
            r['depleft'] = '' if (canc or r['mode_i'] == 2 or shipped) else max(0, xr(r['base_o'] * r['dep_u'] - r['recv']))
            r['rev'] = r['rev_c'] if (r['post'] and r['ship_e'] <= a_) else ''
            r['cost'] = 0 if r['mode_i'] == 2 else xr(r['pre_c'] + sum(N(c['ex']) for c in self.cg if c['ord_i'] == i and c['ok']
                                                                       and c['date_u'] <= a_))
            r['exp'] = xr(sum(z_['oexp'] for z_ in self.zj if z_['ord_i'] == i and z_['date_u'] <= a_)
                          + sum(f['oexp'] for f in self.fy if f['ord_i'] == i and f['date_u'] <= a_))
            r['vout'] = xr((r['tz'] if (r['post'] and r['ship_e'] <= a_) else 0)
                           + sum(c['v'][5] for c in self.cg if c['ord_i'] == i and c['date_u'] <= a_))
            r['gp'] = '' if not (r['post'] and r['ship_e'] <= a_) else xr(r['rev_c'] - r['cost'] - r['exp'] - r['vout'])
            r['gpr'] = '' if (r['gp'] == '' or r['rev_c'] == 0) else r['gp'] / r['rev_c']
            r['agent'] = '' if r['mode_i'] != 2 else xr(-sum(z_['oagent'] for z_ in self.zj if z_['ord_i'] == i and z_['date_u'] <= a_)
                                                        - sum(c['v'][2] for c in self.cg if c['ord_i'] == i and c['date_u'] <= a_))
            if canc:
                st = '取消'
            elif not shipped:
                st = '未出货，定金未到' if N(r['depleft']) > 0.005 else '未出货'
            elif abs(r['left']) <= 0.005:
                st = '已收清'
            elif r['left'] < 0:
                st = '多收了'
            elif r['due_u'] < a_:
                st = f'逾期 {a_ - r["due_u"]} 天'
            else:
                st = '已出货，未收清'
            r['state'] = st

    # ---------------------------------------------------------------- the journal (all voucher lines)
    def journal(self):
        """lines: (ym, subject, aux type 1 account / 2 customer / 3 supplier / 0, aux index, value)"""
        L = []
        for r in self.zj:
            if not r['ok']:
                continue
            v1, v2, v3 = r['v']
            L.append((r['ym'], r['s1'], 1, r['acct_i'], v1))
            L.append((r['ym'], r['s2'], r['t2'] if r['t2'] in (1, 2, 3) else 0, r['a2'], v2))
            if v3:
                L.append((r['ym'], SYS['fx'], 0, 0, v3))
        for r in self.dd:
            if not r['post']:
                continue
            for k, (key, v) in enumerate(zip(DD_SUBJ, r['v'])):
                L.append((r['sym'], SYS[key], 2 if k == 0 else 0, r['cus_i'] if k == 0 else 0, v))
        for r in self.cg:
            if not r['ok']:
                continue
            for k, (key, v) in enumerate(zip(CG_SUBJ, r['v'])):
                L.append((r['ym'], SYS[key], 3 if k == 6 else 0, r['sup_i'] if k == 6 else 0, v))
        for r in self.fy:
            if r['ok']:
                L.append((r['ym'], r['s1'], 0, 0, r['v'][0]))
                L.append((r['ym'], SYS['ap'], 3, r['sup_i'], r['v'][1]))
        for r in self.sg:
            if r['ok']:
                L.append((r['ym'], r['s1'], 0, 0, r['v']))
        self.lines = [x for x in L if x[4] != 0]
        # opening by subject and aux
        op = {}

        def add(s, v):
            op[s] = op.get(s, 0) + v
        for a in self.acc:
            if a['name']:
                add(a['s'], a['open_c'])
        add(SYS['ar'], sum(p_['open_c'] for p_ in self.kh))
        add(SYS['ap'], -sum(p_['open'] for p_ in self.gy if p_['name']))
        add(SYS['inv'], sum(r['pre_c'] for r in self.dd))
        for r in self.qc:
            if r['ok']:
                add(r['s'], r['net'])
        add(SYS['re'], -sum(v for s, v in op.items()))
        self.op = {s: xr(v) for s, v in op.items()}

    # ============================================================== the report for one look of the 首页
    def view(self, y, m):
        return View(self, y, m)

    def pick_voucher(self, spec, ym):
        if spec == 'fx':
            n = self.n_cg.get(ym, 0) + self.n_fy.get(ym, 0) + self.n_dd.get(ym, 0) + self.n_sg.get(ym, 0) + 1
            return f'转-{n:03d}'
        kind, what = spec.split(':')
        if kind == 'sg':
            r = next(x for x in self.sg if x['ok'] and x['first'] and x['ym'] == ym and tx(x.get('no')) == what)
            return f'转-{r["vn"]:03d}'
        if kind == 'dd':
            r = next(x for x in self.dd if x['post'] and tx(x.get('no')) == what)
            return f'转-{r["vn"]:03d}'
        r = next(x for x in self.zj if x['ok'] and x['ym'] == ym and x.get('memo') == what)
        return f'记-{r["vn"]:03d}'


class View:
    def __init__(self, M, y, m):
        self.M, self.y, self.m = M, y, m
        self.c_y0, self.c_ym = y * 100 + 1, y * 100 + m
        self.mend = month_end(y, m)
        self.y0d = S(D(y, 1, 1))
        self.pstart = max(self.y0d, M.open)
        self.fx()
        self.ledger()

    # ---------------------------------------------------------------- 月末调汇
    def fx(self):
        M, y = self.M, self.y
        ends = [S(D(y, 1, 1)) - 1] + [month_end(y, k) for k in range(1, 13)]
        self.ends = ends
        self.rates_m = [M.eom(ymof(e)) for e in ends]
        items = []
        for a in M.acc:
            j = a['j']
            if not a['name']:
                items.append(dict(typ=1, i=j, name='', cur=a['cur_i'], s=a['s'], B=[0] * 13, K=[0] * 13, cum=[0] * 13))
                continue
            B = [xr(a['open'] + sum(r['oa'] for r in M.zj if r['acct_i'] == j and r['date_u'] <= e)
                    + sum(r['ob'] for r in M.zj if r['peer_i'] == j and r['date_u'] <= e)) for e in ends]
            K = [xr(a['open_c'] + sum(r['v'][0] for r in M.zj if r['ok'] and r['acct_i'] == j and r['date_u'] <= e)
                    + sum(r['v'][1] for r in M.zj if r['t2'] == 1 and r['a2'] == j and r['date_u'] <= e)) for e in ends]
            items.append(dict(typ=1, i=j, name=a['name'], cur=a['cur_i'], s=a['s'], B=B, K=K))
        for p_ in M.kh:
            j = p_['j']
            if not p_['name']:
                items.append(dict(typ=2, i=j, name='', cur=p_['cur_i'], s=SYS['ar'], B=[0] * 13, K=[0] * 13, cum=[0] * 13))
                continue
            B = [xr(p_['open'] + sum(r['base_o'] for r in M.dd if r['cus_i'] == j and r['post'] and r['ship_e'] <= e)
                    + sum(r['aro'] for r in M.zj if r['t2'] == 2 and r['a2'] == j and r['date_u'] <= e)) for e in ends]
            K = [xr(p_['open_c'] + sum(r['v'][0] for r in M.dd if r['cus_i'] == j and r['ship_e'] <= e and r['post'])
                    + sum(r['v'][1] for r in M.zj if r['t2'] == 2 and r['a2'] == j and r['date_u'] <= e)) for e in ends]
            items.append(dict(typ=2, i=j, name=p_['name'], cur=p_['cur_i'], s=SYS['ar'], B=B, K=K))
        for it in items:
            if 'cum' not in it:
                it['cum'] = [0 if (it['cur'] != 2 or e < M.open or R == 0) else xr(xr(b * R) - k)
                             for e, R, b, k in zip(ends, self.rates_m, it['B'], it['K'])]
            it['adj'] = [None] + [xr(it['cum'][k] - it['cum'][k - 1]) for k in range(1, 13)]
            mm = self.m
            it['adjM'] = it['adj'][mm]
            it['bM'] = it['B'][mm]
            it['kM'] = xr(it['K'][mm] + it['cum'][mm])
            it['kpre'] = xr(it['K'][mm] + it['cum'][mm - 1])
            it['b0'] = it['B'][0]
            it['k0'] = xr(it['K'][0] + it['cum'][0])
            it['rM'] = self.rates_m[mm] if it['cur'] == 2 else 1
        self.items = items
        self.T = [None] + [xr(sum(it['adj'][k] for it in items)) for k in range(1, 13)]
        self.Tpre = xr(sum(it['cum'][0] for it in items))

    # ---------------------------------------------------------------- 余额 (科目表 rows, accounts, customers, suppliers)
    def per(self, ym):
        """which period a 年月 falls in: 'pre', a month 1..12 of the year, or None (later)"""
        if ym < self.c_y0:
            return 'pre'
        if ym <= self.y * 100 + 12:
            return ym - self.y * 100
        return None

    def ledger(self):
        M, mm = self.M, self.m

        def empty():
            return dict(open=0, pre=0, mq=0, mdr=0, mcr=0, ydr=0, ycr=0, mon=[0] * 13)

        def addv(b, per, v):
            if per is None:
                return
            if per == 'pre':
                b['pre'] += v
                return
            b['mon'][per] += v
            if per < mm:
                b['mq'] += v
            if per == mm:
                if v > 0:
                    b['mdr'] += v
                else:
                    b['mcr'] -= v
            if per <= mm:
                if v > 0:
                    b['ydr'] += v
                else:
                    b['ycr'] -= v
        A = {i: empty() for i in range(1, N_KM + 1)}
        Bacc = {j: empty() for j in range(1, N_ACC + 1)}
        Ckh = {j: empty() for j in range(1, N_KH + 1)}
        Dgy = {j: empty() for j in range(1, N_GY + 1)}
        for ym, s, at, ai, v in M.lines:
            per = self.per(ym)
            addv(A[s], per, v)
            if at == 1:
                addv(Bacc[ai], per, v)
            elif at == 2:
                addv(Ckh[ai], per, v)
            elif at == 3:
                addv(Dgy[ai], per, v)
        for it in self.items:
            tgt = Bacc[it['i']] if it['typ'] == 1 else Ckh[it['i']]
            if not it['name']:
                continue
            addv(A[it['s']], 'pre', it['cum'][0])
            addv(tgt, 'pre', it['cum'][0])
            for k in range(1, 13):
                addv(A[it['s']], k, it['adj'][k])
                addv(tgt, k, it['adj'][k])
        addv(A[SYS['fx']], 'pre', -self.Tpre)
        for k in range(1, 13):
            addv(A[SYS['fx']], k, -self.T[k])
        for s, v in M.op.items():
            A[s]['open'] = v
        for a in M.acc:
            Bacc[a['j']]['open'] = a['open_c'] if a['name'] else 0
        for p_ in M.kh:
            Ckh[p_['j']]['open'] = p_['open_c'] if p_['name'] else 0
        for p_ in M.gy:
            Dgy[p_['j']]['open'] = -p_['open'] if p_['name'] else 0

        def finish(b, cls):
            for k in ('pre', 'mq', 'mdr', 'mcr', 'ydr', 'ycr'):
                b[k] = xr(b[k])
            b['mon'] = [xr(x) for x in b['mon']]
            b['y0'] = 0 if cls >= 4 else xr(b['open'] + b['pre'])
            return b
        for i, b in A.items():
            k = M.km[i - 1]
            if not k['ok']:
                A[i] = finish(empty(), 0)
                continue
            finish(b, k['cls'])
        pl_pre = sum(A[i]['pre'] for i in A if M.km[i - 1]['ok'] and M.km[i - 1]['cls'] >= 4)
        A[SYS['re']]['y0'] = xr(A[SYS['re']]['open'] + A[SYS['re']]['pre'] + pl_pre)
        for grp in (Bacc, Ckh, Dgy):
            for b in grp.values():
                finish(b, 0)
        for grp in (A, Bacc, Ckh, Dgy):
            for b in grp.values():
                b['bm'] = xr(b['y0'] + b['mq'])
                b['be'] = xr(b['bm'] + b['mdr'] - b['mcr'])
                b['mnet'] = xr(b['mdr'] - b['mcr'])
                b['ynet'] = xr(b['ydr'] - b['ycr'])
                b['nz'] = 1 if any(abs(b[k]) >= 0.005 for k in ('bm', 'mdr', 'mcr', 'ydr', 'ycr', 'be', 'y0')) else 0
        for i, b in A.items():
            if not M.km[i - 1]['ok'] or M.km[i - 1]['cls'] < 4:
                b['mon'] = [0] * 13
        self.A, self.Bacc, self.Ckh, self.Dgy = A, Bacc, Ckh, Dgy

    # ---------------------------------------------------------------- statements
    def items_of(self, item):
        return [i for i in self.A if self.M.km[i - 1]['ok'] and self.M.km[i - 1]['item'] == item]

    def isum(self, item, k, filt=None):
        return sum(self.A[i][k] for i in self.items_of(item) if filt is None or filt(self.A[i][k]))

    def pl(self):
        out = {}
        for col in ['mnet', 'ynet'] + [f'm{k}' for k in range(1, 13)]:
            g = (lambda b, c=col: b[c]) if not col.startswith('m') or col == 'mnet' else (lambda b, c=col: b['mon'][int(c[1:])])
            if col == 'mnet':
                g = lambda b: b['mnet']
            v = lambda item: sum(g(self.A[i]) for i in self.items_of(item))
            rev = xr(-v('营业收入'))
            vals = {1: rev, 2: xr(v('营业成本')), 3: xr(v('税金及附加')), 4: xr(v('销售费用')), 5: xr(v('管理费用')), 6: xr(v('财务费用')),
                    7: xr(g(self.A[SYS['fx']])), 9: xr(-v('营业外收入')), 10: xr(v('营业外支出')), 12: xr(v('所得税费用'))}
            vals[8] = xr(vals[1] - vals[2] - vals[3] - vals[4] - vals[5] - vals[6])
            vals[11] = xr(vals[8] + vals[9] - vals[10])
            vals[13] = xr(vals[11] - vals[12])
            out[col] = vals
        return out

    def bs(self):
        out = {}
        pc = self.A[SYS['pcard']]
        for b in ('be', 'y0'):
            it = lambda name, f=None: self.isum(name, b, f)
            cl = [x[b] for x in self.Ckh.values()]
            sp = [x[b] for x in self.Dgy.values()]
            pcs = [self.Bacc[a['j']][b] for a in self.M.acc if a['name'] and a['s'] == SYS['pcard']]
            rem = pc[b] - sum(pcs)
            pos = lambda xs: sum(x for x in xs if x > 0)
            neg = lambda xs: sum(x for x in xs if x < 0)
            v = {}
            v[1] = it('货币资金')
            v[2] = it('应收账款') - sum(cl) + pos(cl)
            v[3] = it('预付账款') + pos(sp)
            v[4] = (it('其他应收款', lambda x: x > 0) + it('其他应付款', lambda x: x > 0) - max(pc[b], 0) + pos(pcs) + max(rem, 0))
            v[5] = it('存货')
            v[7] = it('固定资产原价')
            v[8] = -it('累计折旧')
            v[10] = it('其他非流动资产')
            v[13] = -it('短期借款')
            v[14] = -(it('应付账款') - sum(sp) + neg(sp))
            v[15] = -(it('预收账款') + neg(cl))
            v[16] = -it('应付职工薪酬')
            v[17] = -it('应交税费')
            v[18] = -(it('其他应收款', lambda x: x < 0) + it('其他应付款', lambda x: x < 0) - min(pc[b], 0) + neg(pcs) + min(rem, 0))
            v[20] = -it('长期借款')
            v[23] = -it('实收资本')
            v[24] = -it('资本公积')
            v[25] = -it('盈余公积')
            v[26] = -(it('未分配利润') + (sum(self.A[i]['be'] for i in self.A if self.M.km[i - 1]['ok'] and self.M.km[i - 1]['cls'] >= 4)
                                     if b == 'be' else 0))
            v = {k: xr(x) for k, x in v.items()}
            v[6] = xr(v[1] + v[2] + v[3] + v[4] + v[5])
            v[9] = xr(v[7] - v[8])
            v[11] = xr(v[9] + v[10])
            v[12] = xr(v[6] + v[11])
            v[19] = xr(sum(v[k] for k in range(13, 19)))
            v[21] = v[20]
            v[22] = xr(v[19] + v[21])
            v[27] = xr(v[23] + v[24] + v[25] + v[26])
            v[28] = xr(v[22] + v[27])
            v['check'] = xr(v[12] - v[28])
            v['pending'] = self.A[SYS['pending']][b]
            out[b] = v
        return out

    def kb(self):
        """科目余额表 lines in code order: (key, 1 = 总账 / 0 = 明细或辅助, values)"""
        M, A = self.M, self.A
        V = ('bm', 'mdr', 'mcr', 'ydr', 'ycr', 'be')
        gls = {}
        for i in sorted(A):
            k = M.km[i - 1]
            if k['ok'] and k['glc']:
                gls.setdefault(k['glc'], []).append(i)
        lines = []
        for glc, rows in gls.items():
            if any(A[i]['nz'] for i in rows):
                f0 = M.km[rows[0] - 1]
                lines.append((glc * 10000000, 1, dict(code=str(glc), name=f0['gl'], dirn=f0['dirn'],
                                                        **{k_: xr(sum(A[i][k_] for i in rows)) for k_ in V})))
        for i in A:
            k = M.km[i - 1]
            if k['ok'] and k['det'] and A[i]['nz']:
                lines.append((k['skey'], 0, dict(code=k['code'], name=k['det'], dirn=k['dirn'], **{k_: A[i][k_] for k_ in V})))
        for grp, names, subj in ((self.Bacc, M.acc, None), (self.Ckh, M.kh, SYS['ar']), (self.Dgy, M.gy, SYS['ap'])):
            for j, b in grp.items():
                p_ = names[j - 1]
                if not p_['name'] or not b['nz']:
                    continue
                s_ = p_['s'] if subj is None else subj
                k = M.km[s_ - 1] if s_ else None
                if not k or not k['ok']:
                    continue
                lines.append((k['skey'] + j / 1000, 0, dict(code=k['code'], name=p_['name'], dirn=k['dirn'], **{k_: b[k_] for k_ in V})))
        lines.sort(key=lambda x: x[0])
        return lines

    # ---------------------------------------------------------------- 记账凭证
    def voucher_lines(self, vno):
        """[(摘要, subject, aux name, value)] of one voucher, as the 记账凭证 sheet orders them (debits first)"""
        M, ym = self.M, self.c_ym
        word, n = vno[0], int(vno[2:])
        out = []
        sname = lambda s: M.km[s - 1]
        if word == '记':
            r = next((x for x in M.zj if x['ok'] and x['ym'] == ym and x['vn'] == n), None)
            if r is None:
                return None
            aux2 = {1: lambda: M.acc[r['a2'] - 1]['name'], 2: lambda: M.kh[r['a2'] - 1]['name'], 3: lambda: M.gy[r['a2'] - 1]['name']}
            cand = [(r['memo'], r['s1'], M.acc[r['acct_i'] - 1]['name'], r['v'][0]),
                    (r['memo'], r['s2'], aux2[r['t2']]() if r['t2'] in aux2 else '', r['v'][1]),
                    (r['memo'], SYS['fx'], '', r['v'][2])]
        else:
            a1 = M.n_cg.get(ym, 0)
            a2 = a1 + M.n_fy.get(ym, 0)
            a3 = a2 + M.n_dd.get(ym, 0)
            a4 = a3 + M.n_sg.get(ym, 0)
            if n <= a1:
                r = next(x for x in M.cg if x['ok'] and x['ym'] == ym and x['vn'] == n)
                memo = f'采购：{tx(r.get("ord"))} {tx(r.get("goods"))}'
                cand = [(memo, SYS[key], M.gy[r['sup_i'] - 1]['name'] if k == 6 else '', v) for k, (key, v) in enumerate(zip(CG_SUBJ, r['v']))]
            elif n <= a2:
                r = next(x for x in M.fy if x['ok'] and x['ym'] == ym and x['vn'] == n)
                memo = tx(r.get('memo')) or f'费用：{tx(r.get("ord"))}'
                cand = [(memo, r['s1'], '', r['v'][0]), (memo, SYS['ap'], M.gy[r['sup_i'] - 1]['name'], r['v'][1])]
            elif n <= a3:
                r = next(x for x in M.dd if x['post'] and x['sym'] == ym and x['vn'] == n)
                memo = f'出货：{tx(r.get("no"))} {tx(r.get("cus"))}'
                cand = [(memo, SYS[key], M.kh[r['cus_i'] - 1]['name'] if k == 0 else '', v) for k, (key, v) in enumerate(zip(DD_SUBJ, r['v']))]
            elif n <= a4:
                rs = [x for x in M.sg if x['ok'] and x['ym'] == ym and x['vn'] == n]
                cand = [(tx(x.get('memo')), x['s1'], '', x['v']) for x in sorted(rs, key=lambda x: x['ln'])]
            else:
                its = [it for it in self.items if abs(it['adjM']) >= 0.005]
                memo = f'月末调汇（月末汇率 {self.rates_m[self.m]:.4f}）'
                cand = [(memo, it['s'], it['name'], it['adjM']) for it in its[:LG_VL - 1]]
                cand.append((memo, SYS['fx'], '', -self.T[self.m]))
        dr = [c for c in cand if c[3] >= 0.005]
        cr = [c for c in cand if c[3] <= -0.005]
        return [(m_, sname(s)['gl'], sname(s)['det'], aux, v) for m_, s, aux, v in dr + cr]

    def directory(self):
        M, ym = self.M, self.c_ym
        out = []
        a1 = M.n_cg.get(ym, 0)
        a2 = a1 + M.n_fy.get(ym, 0)
        a3 = a2 + M.n_dd.get(ym, 0)
        a4 = a3 + M.n_sg.get(ym, 0)
        nfx = 1 if any(abs(it['adjM']) >= 0.005 for it in self.items) else 0
        for n in range(1, a4 + nfx + 1):
            if n <= a1:
                r = next(x for x in M.cg if x['ok'] and x['ym'] == ym and x['vn'] == n)
                out.append((f'采购：{tx(r.get("ord"))} {tx(r.get("goods"))}', f'转-{n:03d}', r['date_u'], r['vtot'], '采购明细'))
            elif n <= a2:
                r = next(x for x in M.fy if x['ok'] and x['ym'] == ym and x['vn'] == n)
                memo = tx(r.get('memo')) or f'费用：{tx(r.get("ord"))}'
                out.append((memo, f'转-{n:03d}', r['date_u'], r['vtot'], '费用登记'))
            elif n <= a3:
                r = next(x for x in M.dd if x['post'] and x['sym'] == ym and x['vn'] == n)
                out.append((f'出货：{tx(r.get("no"))} {tx(r.get("cus"))}', f'转-{n:03d}', r['ship_e'], r['vtot'], '订单出货'))
            elif n <= a4:
                r = next(x for x in M.sg if x['ok'] and x['first'] and x['ym'] == ym and x['vn'] == n)
                out.append((tx(r.get('memo')), f'转-{n:03d}', r['date_u'], r['vtot'], '手工凭证'))
            else:
                tot = xr(sum(max(it['adjM'], 0) for it in self.items) + max(-self.T[self.m], 0))
                out.append(('月末调汇', f'转-{n:03d}', self.mend, tot, '月末调汇'))
        for r in M.zj:
            if r['ok'] and r['ym'] == ym:
                out.append((tx(r.get('memo')), f'记-{r["vn"]:03d}', r['date_u'], r['vtot'], '资金台帐'))
        return out

    # ---------------------------------------------------------------- 订单利润
    def orders(self):
        M, me = self.M, self.mend
        out = []
        for r in M.dd:
            if not r['ok']:
                continue
            i = r['i']
            shipped = 1 if (r['ship_e'] > 0 and r['ship_e'] <= me) else 0
            rev = r['rev_c'] if (r['post'] and shipped) else 0
            cost = 0 if r['mode_i'] == 2 else xr(r['pre_c'] + sum(N(c['ex']) for c in M.cg if c['ord_i'] == i and c['ok'] and c['date_u'] <= me))
            exp = xr(sum(z_['oexp'] for z_ in M.zj if z_['ord_i'] == i and z_['date_u'] <= me)
                     + sum(f['oexp'] for f in M.fy if f['ord_i'] == i and f['date_u'] <= me))
            vout = xr((r['tz'] if (r['post'] and shipped) else 0) + sum(c['v'][5] for c in M.cg if c['ord_i'] == i and c['date_u'] <= me))
            gp = xr(rev - cost - exp - vout) if (r['post'] and shipped) else ''
            recv = xr(r['precv_u'] + sum(z_['orecv'] for z_ in M.zj if z_['ord_i'] == i and z_['date_u'] <= me))
            left = xr((0 if r['canc'] else r['base_o']) - recv)
            depleft = 0 if (r['canc'] or r['mode_i'] == 2 or shipped) else max(0, xr(r['base_o'] * r['dep_u'] - recv))
            due = r['due_u']
            if r['canc']:
                st = '取消'
            elif not shipped:
                st = '未出货，定金未到' if depleft > 0.005 else '未出货'
            elif abs(left) <= 0.005:
                st = '已收清'
            elif left < 0:
                st = '多收了'
            elif due > 0 and due < me:
                st = f'逾期 {me - due} 天'
            else:
                st = '已出货，未收清'
            lst = 1 if (not r['canc'] and r['date_u'] <= me and (not shipped or r['ship_e'] >= self.pstart)) else 0
            out.append(dict(i=i, no=tx(r.get('no')), cus=tx(r.get('cus')), mode=r['mode_i'], cur=r['cur_i'], date_u=r['date_u'],
                            ship=r['ship_e'] if shipped else '', base=r['base_o'], rate=(r['rate_u'] if rev else ''), rev=rev,
                            cost=cost, exp=exp, vout=vout, gp=gp, gpr=('' if gp == '' or rev == 0 else gp / rev), recv=recv, left=left,
                            state=st, list=lst, shipped=shipped, depleft=depleft))
        return out

    # ---------------------------------------------------------------- 应收、应付
    def ar(self):
        M, me = self.M, self.mend
        out = []
        for it in self.items:
            if it['typ'] != 2 or not it['name']:
                continue
            p_ = M.kh[it['i'] - 1]
            j = p_['j']
            ship = sum(r['base_o'] for r in M.dd if r['cus_i'] == j and r['post'] and self.c_y0 <= r['sym'] <= self.c_ym)
            recv = -sum(r['aro'] for r in M.zj if r['t2'] == 2 and r['a2'] == j and self.c_y0 <= r['ym'] <= self.c_ym)
            paid = max(0, -p_['open']) - sum(r['aro'] for r in M.zj if r['t2'] == 2 and r['a2'] == j and r['date_u'] <= me)

            def due(x):
                v = p_['open'] if (p_['open'] > 0 and M.open - 1 + p_['term_u'] <= x) else 0
                return v + sum(r['base_o'] for r in M.dd if r['cus_i'] == j and r['post'] and r['ship_e'] <= me and r['due_u'] <= x)
            od = [xr(max(0, due(x) - paid)) for x in (me, me - 30, me - 90)]
            last = max([r['date_u'] for r in M.zj if r['t2'] == 2 and r['a2'] == j and r['aro'] < 0 and r['date_u'] <= me] or [0])
            row = dict(name=p_['name'], cur=p_['cur_i'], b0=it['b0'], ship=ship, recv=recv, bM=it['bM'], kM=it['kM'], rM=it['rM'],
                       od0=od[0], od30=od[1], od90=od[2], notdue=xr(max(0, it['bM'] - od[0])), last=last)
            row['list'] = 1 if any(abs(row[k]) >= 0.005 for k in ('b0', 'ship', 'recv', 'bM')) else 0
            out.append(row)
        return out

    def ap(self):
        M, me = self.M, self.mend
        out = []
        for p_ in M.gy:
            if not p_['name']:
                continue
            j = p_['j']
            b = self.Dgy[j]
            buy = (-sum(r['v'][6] for r in M.cg if r['sup_i'] == j and self.c_y0 <= r['ym'] <= self.c_ym)
                   - sum(r['v'][1] for r in M.fy if r['sup_i'] == j and self.c_y0 <= r['ym'] <= self.c_ym))
            pay = sum(r['v'][1] for r in M.zj if r['t2'] == 3 and r['a2'] == j and self.c_y0 <= r['ym'] <= self.c_ym)
            paid = max(0, -p_['open']) + sum(r['v'][1] for r in M.zj if r['t2'] == 3 and r['a2'] == j and r['date_u'] <= me)

            def due(x):
                v = p_['open'] if (p_['open'] > 0 and M.open - 1 + p_['term_u'] <= x) else 0
                return (v - sum(r['v'][6] for r in M.cg if r['sup_i'] == j and r['date_u'] <= me and r['ok'] and r['due'] <= x)
                        - sum(r['v'][1] for r in M.fy if r['sup_i'] == j and r['date_u'] <= me and r['ok'] and r['due'] <= x))
            od = [xr(max(0, due(x) - paid)) for x in (me, me - 30, me - 90)]
            last = max([r['date_u'] for r in M.zj if r['t2'] == 3 and r['a2'] == j and r['v'][1] > 0 and r['date_u'] <= me] or [0])
            row = dict(name=p_['name'], y0=-b['y0'], buy=buy, pay=pay, bE=-b['be'], od0=od[0], od30=od[1], od90=od[2],
                       notdue=xr(max(0, -b['be'] - od[0])), last=last, open=p_['open'])
            row['list'] = 1 if any(abs(row[k]) >= 0.005 for k in ('y0', 'buy', 'pay', 'bE')) else 0
            out.append(row)
        return out

    def stmt(self, kind, sel):
        """lines of a statement: [(date, 摘要, 订单号, 增加, 减少, 余额, 凭证)] and the opening, for the 客户 / 供应商 picked"""
        M = self.M
        name, d0, d1 = sel
        s0 = S(d0) if d0 else self.pstart
        s1 = S(d1) if d1 else self.mend
        if kind == 'kh':
            rows = [r for r in self.ar() if r['list']]
            j = (M.cus_i(name) if tx(name) else (match(M.kh_names, rows[0]['name']) if rows else 0))
            if not j:
                return None
            p_ = M.kh[j - 1]
            opening = xr(p_['open'] + sum(r['base_o'] for r in M.dd if r['cus_i'] == j and r['post'] and r['ship_e'] < s0)
                         + sum(r['aro'] for r in M.zj if r['t2'] == 2 and r['a2'] == j and r['date_u'] < s0))
            ev = []
            for r in M.dd:
                if r['post'] and r['cus_i'] == j and s0 <= r['ship_e'] <= s1:
                    ev.append((r['ship_e'] * 100000 + r['i'], r['ship_e'], f'出货 {tx(r.get("goods"))}', tx(r.get('no')), r['base_o'], '',
                               f'转-{r["vn"]:03d}'))
            for r in M.zj:
                if r['t2'] == 2 and r['a2'] == j and s0 <= r['date_u'] <= s1:
                    ev.append((r['date_u'] * 100000 + 2000 + r['i'], r['date_u'], tx(r.get('memo')), tx(r['ord_c']), '', -r['aro'],
                               f'记-{r["vn"]:03d}'))
        else:
            rows = [r for r in self.ap() if r['list']]
            j = (M.sup_i(name) if tx(name) else (match(M.gy_names, rows[0]['name']) if rows else 0))
            if not j:
                return None
            p_ = M.gy[j - 1]
            opening = xr(p_['open'] - sum(r['v'][6] for r in M.cg if r['sup_i'] == j and r['date_u'] < s0)
                         - sum(r['v'][1] for r in M.fy if r['sup_i'] == j and r['date_u'] < s0)
                         - sum(r['v'][1] for r in M.zj if r['t2'] == 3 and r['a2'] == j and r['date_u'] < s0))
            ev = []
            for r in M.cg:
                if r['ok'] and r['sup_i'] == j and s0 <= r['date_u'] <= s1:
                    ev.append((r['date_u'] * 100000 + r['i'], r['date_u'], f'采购 {tx(r.get("goods"))}', tx(r.get('ord')), -r['v'][6], '',
                               f'{tx(r.get("doc"))} 转-{r["vn"]:03d}'))
            for r in M.fy:
                if r['ok'] and r['sup_i'] == j and s0 <= r['date_u'] <= s1:
                    ev.append((r['date_u'] * 100000 + 4000 + r['i'], r['date_u'], f'{tx(r.get("subj"))} {tx(r.get("memo"))}', tx(r.get('ord')),
                               -r['v'][1], '', f'{tx(r.get("doc"))} 转-{r["vn"]:03d}'))
            for r in M.zj:
                if r['t2'] == 3 and r['a2'] == j and s0 <= r['date_u'] <= s1:
                    ev.append((r['date_u'] * 100000 + 6000 + r['i'], r['date_u'], tx(r.get('memo')), tx(r['ord_c']), '', r['v'][1],
                               f'记-{r["vn"]:03d}'))
        ev.sort()
        bal = opening
        lines = []
        for _k, d_, memo, ordno, inc, dec, vno in ev:
            bal = xr(bal + N(inc) - N(dec))
            lines.append((d_, memo, ordno, inc, dec, bal, vno))
        return dict(j=j, opening=opening, lines=lines, s0=s0, s1=s1)


LG_VL = report104.N_VL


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
            x = S(x)
        elif isinstance(x, dt.time):
            x = 0
        return x


class Check:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        self.n += 1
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


# ============================================================================= the tips (same order as the codechains of the entry book)
def datechk(d_raw, du, missing, before=None, open_=None):
    out = [(tx(d_raw) != '' and du == 0, '日期不对（要填真的日期，例如 2026-10-8）'), (du == 0, missing)]
    if before:
        out.append((du < open_, before))
    return out


def notnum(v):
    return tx(v) != '' and not isnum(v)


def tips(M):
    T = {}
    # 资金账户
    T['acc'] = []
    for a in M.acc:
        if not a['name']:
            T['acc'].append('')
            continue
        T['acc'].append(first([
            (wild(a['name']), WILD), (a['first'] == 0, '账户名称重复（资金台帐只认第一个）'),
            (a['cur_i'] == 0, '币种只选 人民币 或 美元'), (a['type'] != '' and a['s'] == 0, '类型只选 银行、现金、微信支付宝、个人卡'),
            (notnum(a['open'] if a['open'] else None), '期初余额要填数字'), (notnum(a['orate']), '期初汇率要填数字（1 美元换多少人民币）'),
            (a['cur_i'] == 2 and a['open'] != 0 and a['orate_u'] == 0, '美元账户没有期初汇率（这一行填，或者【月度汇率】开账那个月填记账汇率）'),
            (a['cur_i'] == 1 and tx(a['orate']) != '', '注意：人民币账户不用填汇率'),
            (a['type'] == '个人卡', '（个人卡：余额正数算其他应收款、负数算其他应付款，不算公司的货币资金）')]))
    # 月度汇率
    usd_acc = any(a['cur_i'] == 2 for a in M.acc) or any(p_['cur_i'] == 2 for p_ in M.kh)
    last_ym = M.last_ym
    T['hl'] = []
    for h in M.hl:
        bad = lambda x: tx(x) != '' and (not isnum(x) or x <= 0)
        usd = (sum(1 for r in M.zj if r['ok'] and r['ym'] == h['ym'] and (r['cur_i'] == 2 or r['curb'] == 2))
               + sum(1 for r in M.dd if r['post'] and r['sym'] == h['ym'] and r['cur_i'] == 2))
        active = usd_acc and h['ym'] <= last_ym
        T['hl'].append(first([
            (bad(h['b']), '汇率填 1 美元换多少人民币（例如 7.1）'), (bad(h['c']), '汇率填 1 美元换多少人民币（例如 7.1）'),
            (h['rate_u'] == 0 and usd > 0, '没有汇率：这个月有美元的收付款或出货，折不了人民币（填这个月的记账汇率）'),
            (active and tx(h['b']) == '', '注意：这个月的记账汇率还没填（没填的按上个月的算）'),
            ((isnum(h['b']) and (h['b'] < 1 or h['b'] > 20)) or (isnum(h['c']) and (h['c'] < 1 or h['c'] > 20)),
             '注意：汇率看起来不对（1 美元大约换 7 元人民币）')]))
    # 客户、供应商
    T['kh'] = []
    for p_ in M.kh:
        if not p_['name']:
            T['kh'].append('')
            continue
        T['kh'].append(first([
            (wild(p_['name']), WILD), (p_['first'] == 0, '名称重复（只认第一个）'), (p_['cur_i'] == 0, '币种只选 美元 或 人民币'),
            (notnum(p_['term']), '账期填天数（例如 30）'), (False, '期初应收要填数字'), (notnum(p_['orate']), '期初汇率要填数字（1 美元换多少人民币）'),
            (p_['cur_i'] == 2 and p_['open'] != 0 and p_['orate_u'] == 0, '美元客户没有期初汇率（这一行填，或者【月度汇率】开账那个月填记账汇率）'),
            (p_['cur_i'] == 1 and tx(p_['orate']) != '', '注意：人民币客户不用填汇率')]))
    T['gy'] = []
    for p_ in M.gy:
        if not p_['name']:
            T['gy'].append('')
            continue
        T['gy'].append(first([(wild(p_['name']), WILD), (p_['first'] == 0, '名称重复（只认第一个）'), (notnum(p_['term']), '账期填天数（例如 30）')]))
    # 订单
    T['dd'] = []
    for r in M.dd:
        if not (tx(r.get('no')) or tx(r.get('cus')) or tx(r.get('date')) or tx(r.get('amt')) or tx(r.get('comm'))):
            T['dd'].append('')
            continue
        has_cg = any(c['ord_i'] == r['i'] and c['ok'] for c in M.cg)
        T['dd'].append(first([
            (tx(r.get('no')) == '', '没填订单号'), (r['first'] == 0, '订单号重复（只算第一个）'), (tx(r.get('cus')) == '', '没填客户'),
            (r['cus_i'] == 0, '客户不在【客户】表（新客户先加进去）'),
            (tx(r.get('date')) != '' and r['date_u'] == 0, '下单日期不对（要填真的日期，例如 2026-10-8）'), (r['date_u'] == 0, '没填下单日期'),
            (r['mode_i'] == 0, '方式只选 买断 或 代理（空着＝买断）'),
            (r['mode_i'] == 1 and not isnum(r.get('amt')), '买断订单要填销售金额（原币）'),
            (r['mode_i'] == 2 and not isnum(r.get('comm')), '代理订单要填佣金／服务费（原币）'),
            (tx(r.get('ship')) != '' and not isinstance(r.get('ship'), D), '出货日期不对'),
            (tx(r.get('status')) != '' and not r['canc'], '状态只填「取消」（空着＝正常）'),
            (notnum(r['rate_c']), '出货汇率要填数字（1 美元换多少人民币）'),
            (r['post'] and r['rate_u'] == 0, '出货那个月没有汇率（【月度汇率】填记账汇率，或者这一行填出货汇率）'),
            (tx(r['trate_c']) != '' and rate_of(r['trate_c']) == '', '退税率要填 13% 这样'),
            (notnum(r['dep_c']), '定金比例要填 30% 这样'),
            (notnum(r.get('pre_recv')) or notnum(r.get('pre_cost')), '开账前已收、开账前采购成本要填数字'),
            ((N(r.get('pre_recv')) != 0 or N(r.get('pre_cost')) != 0) and r['date_u'] >= M.open, '开账以后下的单不用填开账前的数（不算）'),
            (r['ship_u'] > 0 and r['ship_u'] < r['date_u'], '注意：出货日期早于下单日期'),
            (r['mode_i'] == 1 and N(r.get('comm')) != 0, '注意：买断订单的佣金不算（收入＝销售金额）'),
            (r['mode_i'] == 2 and tx(r['trate_c']) != '', '注意：代理订单不退税（退税率不用填）'),
            (r['cur_i'] == 1 and tx(r['rate_c']) != '', '注意：人民币客户不用填出货汇率'),
            (r['canc'] and (r['pre_c'] != 0 or has_cg), '注意：取消的订单有采购（货在库存商品，不会结转成本）'),
            (r['post'] and r['mode_i'] == 1 and r['ctr'] == 0, '注意：已出货，没有采购成本（【采购明细】没登这个订单？）'),
            (r['ship_e'] > 0 and r['ship_e'] < M.open, '（开账以前出货的：不再记收入、成本，钱在客户的期初应收里）')]))
    # 采购明细
    T['cg'] = []
    for r in M.cg:
        if not (tx(r.get('date')) or tx(r.get('sup')) or tx(r.get('ord')) or tx(r.get('qty')) or tx(r.get('price')) or tx(r.get('amt'))):
            T['cg'].append('')
            continue
        vr = rate_of(r.get('vrate'))
        T['cg'].append(first(datechk(r.get('date'), r['date_u'], '没填日期',
                                     '（开账以前的不算：开账时欠的填【供应商】期初应付，货填【订单】的开账前采购成本）', M.open) + [
            (tx(r.get('sup')) == '', '没填供应商'), (r['sup_i'] == 0, '供应商不在【供应商】表（新供应商先加进去）'),
            (notnum(r['amt_c']), '金额要填数字'), (r['amt_u'] == 0, '没填金额（填数量、单价，或者直接填金额）'),
            (r['okey'] == '', '没填订单号（给哪个订单买的；这笔货进了库存商品，不会结转成本）'),
            (r['ord_i'] == 0, '订单号在【订单】里找不到（或者那一行有错）：这笔货进了库存商品，不会结转成本'),
            (r['ord_i'] and M.dd[r['ord_i'] - 1]['canc'] == 1, '订单已经取消：这笔货进了库存商品，不会结转成本'),
            (tx(r.get('vrate')) != '' and vr == '', '专票税率要填 13% 这样'),
            (r['mode_i'] == 2 and tx(r.get('vrate')) != '', '注意：代理订单不算进项税（专票税率不用填）'),
            (M.tax and r['mode_i'] == 1 and tx(r.get('vrate')) == '', '注意：出口退税＝是，这行没填专票税率（没有专票就不能退税）'),
            (r['late'] == 1, '（订单出货以后才到的：直接记主营业务成本）')]))
    # 费用登记
    T['fy'] = []
    for r in M.fy:
        if not (tx(r.get('date')) or tx(r.get('sup')) or tx(r.get('subj')) or tx(r.get('amt')) or tx(r.get('ord'))):
            T['fy'].append('')
            continue
        T['fy'].append(first(datechk(r.get('date'), r['date_u'], '没填日期', '（开账以前的不算：开账时欠的填【供应商】期初应付）', M.open) + [
            (tx(r.get('sup')) == '', '没填供应商（欠谁的）'), (r['sup_i'] == 0, '供应商不在【供应商】表（新供应商先加进去）'),
            (tx(r.get('subj')) == '', '科目没选'), (r['s1'] == 0, '科目不在【科目表】'), (r['use'] == -1, '【科目表】这个科目那一行有错'),
            (r['use'] != USE_NORMAL, '这个科目不能在这里用（货币资金、应收应付、库存商品、主营业务收入成本、内部转账、待查是自动的）'),
            (notnum(r.get('amt')), '金额要填数字'), (r['amt_u'] == 0, '没填金额'),
            (r['okey'] != '' and r['ord_i'] == 0, '注意：订单号在【订单】里找不到（费用照样算，订单上看不到）'),
            (r['ord_i'] > 0 and M.km[r['s1'] - 1]['of'] == 0, '注意：这个科目不是订单费用（【科目表】订单费用＝是的才算进订单）')]))
    # 资金台帐
    T['zj'] = []
    for r in M.zj:
        g, h, k = tx(r.get('cus')), tx(r.get('sup')), tx(r.get('peer'))
        if not (tx(r.get('date')) or tx(r.get('acct')) or tx(r.get('memo')) or N(r.get('inc')) or N(r.get('out')) or g or h or k
                or tx(r.get('xamt'))):
            T['zj'].append('')
            continue
        inc, out = N(r.get('inc')), N(r.get('out'))
        use = r['use']
        T['zj'].append(first(datechk(r.get('date'), r['date_u'], '没填日期', '（开账以前的不算：开账那天的余额填在【基础资料】账户的期初余额）', M.open) + [
            (tx(r.get('acct')) != '' and r['acct_i'] == 0, '账户不在【基础资料】的账户表'), (r['acct_i'] == 0, '【基础资料】还没有账户'),
            (inc != 0 and out != 0, '一行只填收入或支出一边'), (inc == 0 and out == 0, '没填金额'),
            (notnum(r['rate_c']), '汇率要填数字（1 美元换多少人民币）'),
            (r['cur_i'] == 2 and r['rate_u'] == 0, '没有汇率（【月度汇率】填这个月的记账汇率，或者这一行填汇率）'),
            (k != '' and r['peer_i'] == 0, '对方账户不对（不在账户表，或者跟本账户一样）'), (notnum(r.get('xamt')), '对方金额要填数字'),
            (r['peer_i'] > 0 and r['curb'] != r['cur_i'] and not isnum(r.get('xamt')), '转到别的币种的账户，要填对方金额（对方账户实际收到多少）'),
            (r['peer_i'] > 0 and r['curb'] == 2 and r['mrate'] == 0, '没有汇率（【月度汇率】填这个月的记账汇率）'),
            (r['peer_i'] > 0 and use != USE_TR, '填了对方账户，科目要选「内部转账」'),
            (tx(r['subj_c']) == '', '科目没选（从下拉选；填了客户、供应商、对方账户会自动带）'), (r['sub_i'] == 0, '科目不在【科目表】'),
            (use == -1, '【科目表】这个科目那一行有错'),
            (use == USE_SYS, '这个科目是自动记的（库存商品、主营业务收入成本、未分配利润），资金台帐不能选'),
            (use == USE_ACC, '银行存款、现金这类科目不能选：账户之间倒钱填「对方账户」'), (use == USE_PEND, '待查是自动的，不能选'),
            (use == USE_TR and r['peer_i'] == 0, '内部转账要填对方账户'), (use == USE_TR and (g or h), '内部转账不要填客户、供应商'),
            (g and h, '客户、供应商只填一个'), (use == USE_AR and g == '', '应收账款要填客户'), (use == USE_AP and h == '', '应付账款要填供应商'),
            (g != '' and r['cus_i'] == 0, '客户不在【客户】表（应收没有冲，记到待查）'),
            (h != '' and r['sup_i'] == 0, '供应商不在【供应商】表（应付没有冲，记到待查）'),
            (r['kind'] == 2 and r['ccur'] != r['cur_i'] and r['ccur'] == 2 and r['mrate'] == 0, '人民币收美元客户的钱：这个月没有汇率，折不成美元'),
            (r['kind'] == 2 and r['ord_i'] > 0 and r['ocus'] != r['cus_i'], '订单号是别的客户的（这笔钱没记在订单上）'),
            (r['okey'] != '' and r['ord_i'] == 0, '注意：订单号在【订单】里找不到（钱照样记，订单上看不到）'),
            (r['kind'] == 2 and r['ccur'] != r['cur_i'], '注意：账户币种跟客户币种不一样，按当月记账汇率折成客户的币种'),
            (r['kind'] == 2 and r['okey'] == '' and M.kh[max(1, r['cus_i']) - 1]['nord'] > 1, '注意：这个客户有几个订单，订单号填了，订单上才看得到这笔钱'),
            (r['okey'] != '' and r['ord_i'] > 0 and r['kind'] != 2 and r['oexp'] == 0 and r['oagent'] == 0,
             '注意：订单号只对收客户款、订单费用（运费、报关…）、代收代付有用'),
            (g != '' and use != USE_AR, '注意：填了客户，科目不是应收账款（不冲客户的应收）'),
            (h != '' and use != USE_AP, '注意：填了供应商，科目不是应付账款（不冲供应商的应付）'),
            (r['cur_i'] == 1 and tx(r['rate_c']) != '', '注意：人民币账户不用填汇率'),
            (tx(r.get('xamt')) != '' and r['peer_i'] == 0, '注意：对方金额只在内部转账用'),
            (r['kind'] == 1 and r['curb'] == r['cur_i'] and abs(r['xb'] - abs(r['net'])) >= 0.005,
             '注意：同币种转账金额不一样，差额记了汇兑损益（手续费最好另记一行）'),
            (isnum(r['bal']) and r['bal'] < -0.005 and M.acc[r['acct_i'] - 1]['s'] != SYS['pcard'], '注意：余额是负数（期初没填或者漏记了收入）')]))
    # 手工凭证
    T['sg'] = []
    for r in M.sg:
        if not (tx(r.get('date')) or tx(r.get('no')) or tx(r.get('memo')) or tx(r.get('subj')) or N(r.get('dr')) or N(r.get('cr'))):
            T['sg'].append('')
            continue
        T['sg'].append(first(datechk(r.get('date'), r['date_u'], '没填日期', '（开账以前的不算）', M.open) + [
            (tx(r.get('no')) == '', '没填凭证号（同一张凭证的几行填一样的号）'), (tx(r.get('subj')) == '', '科目没选'),
            (r['s1'] == 0, '科目不在【科目表】'), (r['use'] == -1, '【科目表】这个科目那一行有错'),
            (r['use'] in (USE_ACC, USE_AR, USE_AP), '货币资金、应收应付不能在手工凭证记（收付钱记资金台帐，应收应付记订单、采购、费用登记）'),
            (r['use'] in (USE_TR, USE_PEND), '内部转账、待查不能在手工凭证记'), (N(r.get('dr')) != 0 and N(r.get('cr')) != 0, '借方、贷方只填一边'),
            (notnum(r.get('dr')) or notnum(r.get('cr')), '金额要填数字'), (r['v'] == 0, '没填金额'),
            (r['pre'] and abs(r['bal']) >= 0.005, '这张凭证借贷不平（同一个凭证号的几行借方合计≠贷方合计），整张不算')]))
    # 期初余额
    T['qc'] = []
    for r in M.qc:
        if not (tx(r.get('subj')) or N(r.get('dr')) or N(r.get('cr'))):
            T['qc'].append('')
            continue
        dup = sum(1 for x in M.qc if x['s'] == r['s'] and x['ok']) > 1
        T['qc'].append(first([
            (tx(r.get('subj')) == '', '科目没选'), (r['s'] == 0, '科目不在【科目表】'), (r['use'] == -1, '【科目表】这个科目那一行有错'),
            (r['use'] in (USE_ACC, USE_AR, USE_AP), '资金账户、客户、供应商的期初在【基础资料】【客户】【供应商】填'),
            (r['use'] == USE_SYS, '库存商品在【订单】填开账前采购成本；未分配利润自动倒算；收入成本没有期初'),
            (r['use'] in (USE_TR, USE_PEND), '内部转账、待查没有期初'), (r['cls'] in (4, 5), '损益类科目没有期初（开账以前的利润在未分配利润里）'),
            (N(r.get('dr')) != 0 and N(r.get('cr')) != 0, '借方、贷方只填一边'), (notnum(r.get('dr')) or notnum(r.get('cr')), '金额要填数字'),
            (r['net'] == 0, '没填金额'), (dup, '注意：这个科目填了好几行（加起来算）')]))
    return T


def last_dates(M):
    ds = [M.open] + [r['date_u'] for r in M.zj if r['ok']] + [r['ship_e'] for r in M.dd if r['post']] + \
         [r['date_u'] for r in M.cg if r['ok']] + [r['date_u'] for r in M.fy if r['ok']] + [r['date_u'] for r in M.sg if r['ok']]
    return max(ds)


# ============================================================================= compare: entry book
def check_entry(M, B, ck, T, label):
    p = f'[{label}] '
    # 资金账户
    for a, t in zip(M.acc, T['acc']):
        x = ACC0 + a['j'] - 1
        if a['name']:
            for k in ('cur_i', 's', 'orate_u', 'open_c', 'first', 'bal'):
                ck.eq(f'{p}账户 {a["name"]} {k}', B.v(JC, ACCc[k], x), a[k])
            ck.eq(f'{p}账户 {a["name"]} 科目', B.v(JC, ACCc['subj'], x), M.km[a['s'] - 1]['full'] if a['s'] else '')
        ck.eq(f'{p}账户{a["j"]} 提示', B.v(JC, ACCc['tip'], x), t)
        if a.get('hint'):
            ck.true(f'{p}账户 {a["name"]} hint {a["hint"]} / {t}', t.startswith(a['hint']))
    ck.eq(f'{p}最后日期', B.v(JC, HC, HROW['最后日期']), M.last)
    # 科目表
    for k in M.km:
        x = KM0 + k['i'] - 1
        for c in ('full', 'glc', 'item_i', 'cls', 'ok', 'use', 'of', 'first'):
            ck.eq(f'{p}科目{k["i"]} {c}', B.v(KM, KMc[c], x), k[c])
        if k['ok']:
            ck.eq(f'{p}科目{k["i"]} skey', B.v(KM, KMc['skey'], x), k['skey'])
        ck.eq(f'{p}科目{k["i"]} 提示', B.v(KM, KMc['tip'], x), k['tip'])
        if k.get('hint'):
            ck.true(f'{p}科目 {k["full"]} hint {k["hint"]} / {k["tip"]}', k['tip'].startswith(k['hint']))
    for n, full in enumerate(M.l1, 1):
        ck.eq(f'{p}科目下拉1 {n}', B.v(KM, KMc['l1'], KM0 + n - 1), full)
    for n, full in enumerate(M.l2, 1):
        ck.eq(f'{p}科目下拉2 {n}', B.v(KM, KMc['l2'], KM0 + n - 1), full)
    # 月度汇率
    for k, (h, t) in enumerate(zip(M.hl, T['hl'])):
        x = HL0 + k
        ck.eq(f'{p}汇率 {h["ym"]} 用', B.v(HL, HLc['rate_u'], x), h['rate_u'])
        ck.eq(f'{p}汇率 {h["ym"]} 月末用', B.v(HL, HLc['eom_u'], x), h['eom_u'])
        ck.eq(f'{p}汇率 {h["ym"]} 提示', B.v(HL, HLc['tip'], x), t)
    # 客户、供应商
    for c, t in zip(M.kh, T['kh']):
        x = R0 + c['j'] - 1
        if c['name']:
            for k in ('cur_i', 'term_u', 'orate_u', 'open_c', 'first', 'nord', 'ord1', 'bal', 'pend'):
                ck.eq(f'{p}客户 {c["name"]} {k}', B.v(KH, KHc[k], x), c[k])
        ck.eq(f'{p}客户{c["j"]} 提示', B.v(KH, KHc['tip'], x), t)
        if c.get('hint'):
            ck.true(f'{p}客户 {c["name"]} hint {c["hint"]} / {t}', t.startswith(c['hint']))
    for c, t in zip(M.gy, T['gy']):
        x = R0 + c['j'] - 1
        if c['name']:
            for k in ('term_u', 'first', 'bal'):
                ck.eq(f'{p}供应商 {c["name"]} {k}', B.v(GY, GYc[k], x), c[k])
        ck.eq(f'{p}供应商{c["j"]} 提示', B.v(GY, GYc['tip'], x), t)
        if c.get('hint'):
            ck.true(f'{p}供应商 {c["name"]} hint {c["hint"]} / {t}', t.startswith(c['hint']))
    # 订单
    for r, t in zip(M.dd, T['dd']):
        x = R0 + r['i'] - 1
        nm_ = f'{p}订单{r["i"]} {tx(r.get("no"))}'
        ck.eq(f'{nm_} 提示', B.v(DD, DDc['tip'], x), t)
        if r.get('hint') and not M.tax:
            ck.true(f'{nm_} hint {r["hint"]} / {t}', t.startswith(r['hint']))
        if not (tx(r.get('no')) or tx(r.get('cus'))):
            continue
        for k in ('ok', 'first', 'cus_i', 'cur_i', 'mode_i', 'date_u', 'ship_e', 'post', 'pend', 'sym', 'rate_u', 'base_o', 'rev_c', 'pre_c',
                  'precv_u', 'ctr', 'tr', 'tz', 'trate_u', 'dep_u', 'due_u', 'canc'):
            ck.eq(f'{nm_} {k}', B.v(DD, DDc[k], x), r[k])
        for c_, k in (('dep', 'dep_c'), ('rate', 'rate_c'), ('trate', 'trate_c')):
            ck.eq(f'{nm_} {c_}(淡绿)', B.v(DD, DDc[c_], x), r[k])
        for n_, v in zip(DD_V, r['v']):
            ck.eq(f'{nm_} {n_}', B.v(DD, DDc[n_], x), v)
        ck.eq(f'{nm_} vn', B.v(DD, DDc['vn'], x), r['vn'] if r['post'] else 0)
        ck.eq(f'{nm_} vk', B.v(DD, DDc['vk'], x), r.get('vk', 0))
        ck.eq(f'{nm_} vtot', B.v(DD, DDc['vtot'], x), r.get('vtot', 0))
        ck.eq(f'{nm_} 凭证号', B.v(DD, DDc['vno'], x), f'转-{r["vn"]:03d}' if r['post'] else '')
        if r['ok']:
            ck.eq(f'{nm_} 币种', B.v(DD, DDc['cur'], x), '美元' if r['cur_i'] == 2 else '人民币')
            for k in ('recv', 'left', 'depleft', 'rev', 'cost', 'exp', 'vout', 'gp', 'gpr', 'agent', 'state'):
                ck.eq(f'{nm_} {k}', B.v(DD, DDc[k], x), r[k])
            ck.eq(f'{nm_} base', B.v(DD, DDc['base'], x), r['base_o'])
            ck.eq(f'{nm_} due', B.v(DD, DDc['due'], x), r['due_u'] if r['due_u'] else '')
    # 采购明细
    for r, t in zip(M.cg, T['cg']):
        x = R0 + r['i'] - 1
        nm_ = f'{p}采购{r["i"]}'
        ck.eq(f'{nm_} 提示', B.v(CG, CGc['tip'], x), t)
        if r.get('hint') and not M.tax:
            ck.true(f'{nm_} hint {r["hint"]} / {t}', t.startswith(r['hint']))
        if not r.get('date'):
            continue
        ck.eq(f'{nm_} 金额(淡绿)', B.v(CG, CGc['amt'], x), r['amt_c'])
        for k in ('ok', 'ym', 'sup_i', 'ord_i', 'mode_i', 'ship', 'late', 'ts', 'tro', 'amt_u', 'tr', 'tz', 'due', 'ex', 'tax', 'to'):
            ck.eq(f'{nm_} {k}', B.v(CG, CGc[k], x), r[k])
        for n_, v in zip(CG_V, r['v']):
            ck.eq(f'{nm_} {n_}', B.v(CG, CGc[n_], x), v)
        for k in ('vn', 'vk', 'vtot'):
            ck.eq(f'{nm_} {k}', B.v(CG, CGc[k], x), r[k])
        ck.eq(f'{nm_} 凭证号', B.v(CG, CGc['vno'], x), f'转-{r["vn"]:03d}' if r['ok'] else '')
    # 费用登记
    for r, t in zip(M.fy, T['fy']):
        x = R0 + r['i'] - 1
        nm_ = f'{p}费用{r["i"]}'
        ck.eq(f'{nm_} 提示', B.v(FY, FYc['tip'], x), t)
        if r.get('hint') and not M.tax:
            ck.true(f'{nm_} hint {r["hint"]} / {t}', t.startswith(r['hint']))
        if not r.get('date'):
            continue
        for k in ('ok', 'ym', 'sup_i', 's1', 'use', 'ord_i', 'amt_u', 'oexp', 'due', 'vn', 'vk', 'vtot'):
            ck.eq(f'{nm_} {k}', B.v(FY, FYc[k], x), r[k])
        ck.eq(f'{nm_} v1', B.v(FY, FYc['v1'], x), r['v'][0])
        ck.eq(f'{nm_} v2', B.v(FY, FYc['v2'], x), r['v'][1])
        ck.eq(f'{nm_} 凭证号', B.v(FY, FYc['vno'], x), f'转-{r["vn"]:03d}' if r['ok'] else '')
    # 资金台帐
    for r, t in zip(M.zj, T['zj']):
        x = R0 + r['i'] - 1
        nm_ = f'{p}资金台帐{r["i"]} {tx(r.get("memo"))}'
        ck.eq(f'{nm_} 提示', B.v(ZJ, ZJc['tip'], x), t)
        if r.get('hint') and not M.tax:
            ck.true(f'{nm_} hint {r["hint"]} / {t}', t.startswith(r['hint']))
        if not r.get('memo'):
            continue
        for c_, k in (('rate', 'rate_c'), ('subj', 'subj_c'), ('ord', 'ord_c')):
            ck.eq(f'{nm_} {c_}(淡绿)', B.v(ZJ, ZJc[c_], x), r[k])
        for k in ('ok', 'ym', 'acct_i', 'cur_i', 's1', 'cus_i', 'sup_i', 'sub_i', 'use', 'peer_i', 'curb', 'mrate', 'rate_u', 'rateb', 'xb',
                  'kind', 's2', 't2', 'a2', 'oa', 'ob', 'ccur', 'aro', 'ord_i', 'ocus', 'orecv', 'oexp', 'oagent', 'vn', 'vk', 'vtot'):
            ck.eq(f'{nm_} {k}', B.v(ZJ, ZJc[k], x), r[k])
        for n_, v in zip(('v1', 'v2', 'v3'), r['v']):
            ck.eq(f'{nm_} {n_}', B.v(ZJ, ZJc[n_], x), v)
        ck.eq(f'{nm_} 折人民币', B.v(ZJ, ZJc['cny'], x), r['v'][0] if r['ok'] else '')
        ck.eq(f'{nm_} 余额', B.v(ZJ, ZJc['bal'], x), r['bal'])
        ck.eq(f'{nm_} 凭证号', B.v(ZJ, ZJc['vno'], x), f'记-{r["vn"]:03d}' if r['ok'] else '')
    # 手工凭证
    for r, t in zip(M.sg, T['sg']):
        x = R0 + r['i'] - 1
        nm_ = f'{p}手工{r["i"]}'
        ck.eq(f'{nm_} 提示', B.v(SG, SGc['tip'], x), t)
        if r.get('hint') and not M.tax:
            ck.true(f'{nm_} hint {r["hint"]} / {t}', t.startswith(r['hint']))
        if not r.get('date'):
            continue
        for k in ('pre', 'ym', 's1', 'v', 'bal', 'ok', 'first', 'k', 'ln', 'vn', 'vk', 'lk', 'vtot'):
            ck.eq(f'{nm_} {k}', B.v(SG, SGc[k], x), r[k])
        ck.eq(f'{nm_} 转字号', B.v(SG, SGc['vno'], x), f'转-{r["vn"]:03d}' if r['ok'] else '')
    # 期初余额
    for i, (r, t) in enumerate(zip(M.qc, T['qc'])):
        x = R0 + i
        ck.eq(f'{p}期初{i + 1} 提示', B.v(QC, QCc['tip'], x), t)
        if r.get('hint'):
            ck.true(f'{p}期初{i + 1} hint {r["hint"]} / {t}', t.startswith(r['hint']))
        if r.get('subj'):
            for k in ('s', 'net', 'ok'):
                ck.eq(f'{p}期初{i + 1} {k}', B.v(QC, QCc[k], x), r[k])


# ============================================================================= compare: report book
def check_view(M, V, B, ck, label, view):
    p = f'[{label}] '
    y, m = V.y, V.m
    # ---- 余额底稿 (every row)
    YC = LG.YDc
    for i in range(1, N_KM + 1):
        b = V.A[i]
        x = LG.YD_A0 + i - 1
        for k in ('open', 'pre', 'mq', 'mdr', 'mcr', 'ydr', 'ycr', 'y0', 'bm', 'be'):
            ck.eq(f'{p}余额底稿 科目{i} {k}', B.v(YD, YC[k], x), b[k])
        if M.km[i - 1]['ok'] and M.km[i - 1]['cls'] >= 4:
            for mo in range(1, 13):
                ck.eq(f'{p}余额底稿 科目{i} m{mo}', B.v(YD, YC[f'm{mo}'], x), b['mon'][mo])
    for grp, base, names in ((V.Bacc, LG.YD_B0, M.acc), (V.Ckh, LG.YD_C0, M.kh), (V.Dgy, LG.YD_D0, M.gy)):
        for j, b in grp.items():
            if not names[j - 1]['name']:
                continue
            x = base + j - 1
            for k in ('open', 'pre', 'mq', 'mdr', 'mcr', 'ydr', 'ycr', 'y0', 'bm', 'be'):
                ck.eq(f'{p}余额底稿 {names[j - 1]["name"]} {k}', B.v(YD, YC[k], x), b[k])
    # ---- 汇兑底稿
    HC_ = LG.HXc
    for n, it in enumerate(V.items):
        x = LG.HX_A0 + n
        if not it['name']:
            continue
        for mo in range(13):
            ck.eq(f'{p}汇兑 {it["name"]} B{mo}', B.v(HX, HC_[f'B{mo}'], x), it['B'][mo])
            ck.eq(f'{p}汇兑 {it["name"]} K{mo}', B.v(HX, HC_[f'K{mo}'], x), it['K'][mo])
            ck.eq(f'{p}汇兑 {it["name"]} cum{mo}', B.v(HX, HC_[f'cum{mo}'], x), it['cum'][mo])
        for k in ('adjM', 'bM', 'kM', 'kpre', 'b0', 'k0'):
            ck.eq(f'{p}汇兑 {it["name"]} {k}', B.v(HX, HC_[k], x), it[k])
    for mo in range(13):
        ck.eq(f'{p}汇兑 月末汇率 {mo}', B.v(HX, HC_[f'B{mo}'], 6), V.rates_m[mo])
    # ---- 利润表
    pl = V.pl()
    rows = ROWS['pl']
    cols = [('C', 'mnet'), ('D', 'ynet')] + [(chr(ord('E') + k - 1), f'm{k}') for k in range(1, 13)]
    for no, row in rows.items():
        for c_, k in cols:
            ck.eq(f'{p}利润表 {no} {k}', B.v(PL, c_, row), pl[k][no])
    # ---- 资产负债表
    bs = V.bs()
    for no, row in ROWS['bs'].items():
        c_end, c_start = ('C', 'D') if no <= 12 else ('G', 'H')
        ck.eq(f'{p}资产负债表 {no} 期末', B.v(BS, c_end, row), bs['be'][no])
        ck.eq(f'{p}资产负债表 {no} 年初', B.v(BS, c_start, row), bs['y0'][no])
    ck.eq(f'{p}资产负债表 核对期末', B.v(BS, 'C', ROWS['bs_check']), 0)
    ck.eq(f'{p}资产负债表 核对年初', B.v(BS, 'D', ROWS['bs_check']), 0)
    ck.eq(f'{p}资产负债表 核对(模型)', bs['be']['check'], 0)
    ck.eq(f'{p}资产负债表 待查', B.v(BS, 'C', ROWS['bs_pending']), bs['be']['pending'])
    # ---- 科目余额表
    kbl = V.kb()
    kb = ROWS['kb']
    vals = lambda d: [max(d['bm'], 0), max(-d['bm'], 0), d['mdr'], d['mcr'], d['ydr'], d['ycr'], max(d['be'], 0), max(-d['be'], 0)]
    for n, (key, isgl, d) in enumerate(kbl):
        x = kb['k0'] + n
        ck.eq(f'{p}科目余额表 行{n + 1} 代码', B.v(KB, 'A', x), d['code'])
        ck.eq(f'{p}科目余额表 行{n + 1} 名称', B.v(KB, 'B', x), d['name'])
        ck.eq(f'{p}科目余额表 行{n + 1} 方向', B.v(KB, 'C', x), d['dirn'])
        for c_, v in zip('DEFGHIJK', vals(d)):
            ck.eq(f'{p}科目余额表 {d["code"]} {d["name"]} {c_}', B.v(KB, c_, x), v)
    ck.eq(f'{p}科目余额表 行数', B.v(KB, 'B', kb['k0'] + len(kbl)), '')
    tot = [xr(sum(vals(d)[k] for _k, isgl, d in kbl if isgl)) for k in range(8)]
    for c_, v in zip('DEFGHIJK', tot):
        ck.eq(f'{p}科目余额表 合计 {c_}', B.v(KB, c_, kb['tot']), v)
    for c_ in 'DFHJ':
        ck.eq(f'{p}科目余额表 核对 {c_}', B.v(KB, c_, kb['tot'] + 1), 0)
    ck.true(f'{p}科目余额表 模型借贷平 {tot}', abs(tot[0] - tot[1]) < 0.01 and abs(tot[6] - tot[7]) < 0.01 and abs(tot[2] - tot[3]) < 0.01)
    # ---- 记账凭证
    vno = M.pick_voucher(view[6], V.c_ym)
    lines = V.voucher_lines(vno)
    top = ROWS['pz']['top']
    ck.true(f'{p}凭证 {vno} 有行', bool(lines))
    for n, (memo, gl, det, aux, v) in enumerate(lines):
        x = top + n
        ck.eq(f'{p}凭证 {vno} 行{n + 1} 摘要', B.v(PZ, 'A', x), memo)
        ck.eq(f'{p}凭证 {vno} 行{n + 1} 总账', B.v(PZ, 'B', x), gl)
        want_det = det if not aux else (aux if not det else f'{det}—{aux}')
        ck.eq(f'{p}凭证 {vno} 行{n + 1} 明细', B.v(PZ, 'C', x), want_det)
        ck.eq(f'{p}凭证 {vno} 行{n + 1} 借', B.v(PZ, 'D', x), v if v > 0 else '')
        ck.eq(f'{p}凭证 {vno} 行{n + 1} 贷', B.v(PZ, 'E', x), -v if v < 0 else '')
    nl = max(5, len(lines))
    for n in range(len(lines), nl):
        ck.eq(f'{p}凭证 {vno} 空行{n + 1}', B.v(PZ, 'B', top + n), '')
    dsum = xr(sum(v for *_r, v in lines if v > 0))
    ck.eq(f'{p}凭证 {vno} 合计行', B.v(PZ, 'A', top + nl), '合计')
    ck.eq(f'{p}凭证 {vno} 借方合计', B.v(PZ, 'D', top + nl), dsum)
    ck.eq(f'{p}凭证 {vno} 贷方合计', B.v(PZ, 'E', top + nl), dsum)
    ck.eq(f'{p}凭证 {vno} 制单', B.v(PZ, 'A', top + nl + 1), '制单：张会计')
    ck.eq(f'{p}凭证 {vno} 审核', B.v(PZ, 'B', top + nl + 1), '审核：李经理')
    ck.eq(f'{p}凭证 {vno} 没有警告', B.v(PZ, 'A', 4), '')
    dirs = V.directory()
    d0 = ROWS['pz_dir']
    for n, (memo, no, d_, amt, src) in enumerate(dirs):
        x = d0 + n
        ck.eq(f'{p}凭证目录 {n + 1} 号', B.v(PZ, 'B', x), no)
        ck.eq(f'{p}凭证目录 {no} 摘要', B.v(PZ, 'A', x), memo)
        ck.eq(f'{p}凭证目录 {no} 日期', B.v(PZ, 'C', x), d_)
        ck.eq(f'{p}凭证目录 {no} 金额', B.v(PZ, 'D', x), amt)
        ck.eq(f'{p}凭证目录 {no} 来源', B.v(PZ, 'E', x), src)
    ck.eq(f'{p}凭证目录 张数', B.v(PZ, 'B', d0 + len(dirs)), '')
    # ---- 订单利润
    ords = [o_ for o_ in V.orders() if o_['list']]
    r0 = ROWS['op']['list0']
    for n, o_ in enumerate(ords):
        x = r0 + n
        nm_ = f'{p}订单利润 {o_["no"]}'
        exp = [('B', o_['no']), ('C', o_['cus']), ('D', '代理' if o_['mode'] == 2 else '买断'), ('E', '美元' if o_['cur'] == 2 else '人民币'),
               ('F', o_['date_u']), ('G', o_['ship']), ('H', o_['base']), ('I', o_['rate']), ('J', o_['rev']), ('K', o_['cost']),
               ('L', o_['exp']), ('M', o_['vout']), ('N', o_['gp']), ('O', o_['gpr']), ('P', o_['recv']), ('Q', o_['left']), ('R', o_['state'])]
        for c_, v in exp:
            ck.eq(f'{nm_} {c_}', B.v(OP, c_, x), v)
    ck.eq(f'{p}订单利润 行数', B.v(OP, 'B', r0 + len(ords)), '')
    shipped = [o_ for o_ in ords if o_['shipped']]
    for c_, k in (('J', 'rev'), ('K', 'cost'), ('L', 'exp'), ('M', 'vout'), ('N', 'gp')):
        ck.eq(f'{p}订单利润 合计 {k}', B.v(OP, c_, ROWS['op']['tot']), xr(sum(N(o_[k]) for o_ in shipped)))
    # ---- 应收账款
    ars = [a for a in V.ar() if a['list']]
    r0 = ROWS['ys']['list0']
    for n, a in enumerate(ars):
        x = r0 + n
        nm_ = f'{p}应收 {a["name"]}'
        exp = [('B', a['name']), ('C', '美元' if a['cur'] == 2 else '人民币'), ('D', a['b0']), ('E', a['ship']), ('F', a['recv']),
               ('G', a['bM']), ('H', a['rM'] if a['cur'] == 2 else ''), ('I', a['kM']), ('J', a['notdue']), ('K', xr(a['od0'] - a['od30'])),
               ('L', xr(a['od30'] - a['od90'])), ('M', a['od90']), ('N', a['last'] if a['last'] else '')]
        for c_, v in exp:
            ck.eq(f'{nm_} {c_}', B.v(YS, c_, x), v)
    ck.eq(f'{p}应收 行数', B.v(YS, 'B', r0 + len(ars)), '')
    for rr, cur in ((6, 2), (7, 1)):
        sel = [a for a in ars if a['cur'] == cur]
        for c_, k in (('D', 'b0'), ('E', 'ship'), ('F', 'recv'), ('G', 'bM'), ('I', 'kM'), ('M', 'od90')):
            ck.eq(f'{p}应收 合计{cur} {k}', B.v(YS, c_, rr), xr(sum(a[k] for a in sel)))
    # ---- 应付账款
    aps = [a for a in V.ap() if a['list']]
    r0 = ROWS['yf']['list0']
    for n, a in enumerate(aps):
        x = r0 + n
        nm_ = f'{p}应付 {a["name"]}'
        exp = [('B', a['name']), ('C', a['y0']), ('D', a['buy']), ('E', a['pay']), ('F', a['bE']), ('G', a['notdue']),
               ('H', xr(a['od0'] - a['od30'])), ('I', xr(a['od30'] - a['od90'])), ('J', a['od90']), ('K', a['last'] if a['last'] else '')]
        for c_, v in exp:
            ck.eq(f'{nm_} {c_}', B.v(YF, c_, x), v)
        ck.eq(f'{nm_} 期末＝年初＋采购－付款', a['bE'], xr(a['y0'] + a['buy'] - a['pay']))
    ck.eq(f'{p}应付 行数', B.v(YF, 'B', r0 + len(aps)), '')
    # ---- 对账单
    for kind, sh, sel in (('kh', KDZ, view[4]), ('gy', GDZ, view[5])):
        st = V.stmt(kind, sel)
        r0 = ROWS['stmt_' + kind]['first']
        if st is None:
            ck.eq(f'{p}{sh} 没有单位', B.v(sh, 'A', 4), f'（没有这个{"客户" if kind == "kh" else "供应商"}）')
            continue
        ck.eq(f'{p}{sh} 上期结转', B.v(sh, 'F', r0 - 1), st['opening'])
        for n, (d_, memo, ordno, inc, dec, bal, vno_) in enumerate(st['lines']):
            x = r0 + n
            for c_, v in (('A', d_), ('B', memo), ('C', ordno), ('D', inc), ('E', dec), ('F', bal), ('G', vno_)):
                ck.eq(f'{p}{sh} 行{n + 1} {c_}', B.v(sh, c_, x), v)
        x = r0 + len(st['lines'])
        ck.eq(f'{p}{sh} 本期合计', B.v(sh, 'B', x), '本期合计')
        ck.eq(f'{p}{sh} 本期增加', B.v(sh, 'D', x), xr(sum(N(l_[3]) for l_ in st['lines'])))
        ck.eq(f'{p}{sh} 本期减少', B.v(sh, 'E', x), xr(sum(N(l_[4]) for l_ in st['lines'])))
        ck.eq(f'{p}{sh} 期末', B.v(sh, 'F', x), st['lines'][-1][5] if st['lines'] else st['opening'])
        ck.eq(f'{p}{sh} 签章', B.v(sh, 'B', x + 1), '客户确认（签章）：' if kind == 'kh' else '供应商确认（签章）：')
        ck.eq(f'{p}{sh} 对账单位', B.v(sh, 'B', x + 2), f'对账单位（签章）：{TITLE}')
        ck.eq(f'{p}{sh} 签章日期', B.v(sh, 'B', x + 3), '日期：')
        ck.eq(f'{p}{sh} 之后空', B.v(sh, 'B', x + 4), '')
    # ---- 资金汇总
    zb = ROWS['zb']
    for it in V.items:
        if it['typ'] != 1 or not it['name']:
            continue
        j = it['i']
        x = zb['a0'] + j - 1
        flows = [r for r in M.zj if r['ok']]
        inc_y = sum(r['oa'] for r in flows if r['acct_i'] == j and r['oa'] > 0 and V.c_y0 <= r['ym'] <= V.c_ym) + \
            sum(r['ob'] for r in flows if r['peer_i'] == j and r['ob'] > 0 and V.c_y0 <= r['ym'] <= V.c_ym)
        out_y = -(sum(r['oa'] for r in flows if r['acct_i'] == j and r['oa'] < 0 and V.c_y0 <= r['ym'] <= V.c_ym) +
                  sum(r['ob'] for r in flows if r['peer_i'] == j and r['ob'] < 0 and V.c_y0 <= r['ym'] <= V.c_ym))
        inc_m = sum(r['oa'] for r in flows if r['acct_i'] == j and r['oa'] > 0 and r['ym'] == V.c_ym) + \
            sum(r['ob'] for r in flows if r['peer_i'] == j and r['ob'] > 0 and r['ym'] == V.c_ym)
        out_m = -(sum(r['oa'] for r in flows if r['acct_i'] == j and r['oa'] < 0 and r['ym'] == V.c_ym) +
                  sum(r['ob'] for r in flows if r['peer_i'] == j and r['ob'] < 0 and r['ym'] == V.c_ym))
        tr_y = sum(r['ob'] for r in flows if r['peer_i'] == j and V.c_y0 <= r['ym'] <= V.c_ym) + \
            sum(r['oa'] for r in flows if r['acct_i'] == j and r['kind'] == 1 and V.c_y0 <= r['ym'] <= V.c_ym)
        nm_ = f'{p}资金汇总 {it["name"]}'
        for c_, v in (('A', it['name']), ('B', '美元' if it['cur'] == 2 else '人民币'), ('C', M.km[it['s'] - 1]['full']), ('D', it['b0']),
                      ('E', xr(inc_y)), ('F', xr(out_y)), ('G', xr(inc_m)), ('H', xr(out_m)), ('I', it['bM']),
                      ('J', it['rM'] if it['cur'] == 2 else ''), ('K', it['kM']), ('L', xr(tr_y))):
            ck.eq(f'{nm_} {c_}', B.v(ZB, c_, x), v)
        ck.eq(f'{nm_} 年初＋收－支＝月末', it['bM'], xr(it['b0'] + inc_y - out_y))
    accs = [it for it in V.items if it['typ'] == 1 and it['name']]
    ck.eq(f'{p}资金汇总 人民币合计', B.v(ZB, 'I', zb['cny']), xr(sum(it['bM'] for it in accs if it['cur'] == 1)))
    ck.eq(f'{p}资金汇总 美元合计', B.v(ZB, 'I', zb['usd']), xr(sum(it['bM'] for it in accs if it['cur'] == 2)))
    ck.eq(f'{p}资金汇总 折人民币合计', B.v(ZB, 'K', zb['all']), xr(sum(it['kM'] for it in accs)))
    # ---- 汇兑损益
    hb = ROWS['hb']
    for mo in range(1, 13):
        x = hb['m0'] + mo - 1
        fxnet = V.A[SYS['fx']]['mon'][mo]
        jie = -sum(r['v'][2] for r in M.zj if r['ok'] and r['ym'] == y * 100 + mo)
        ck.eq(f'{p}汇兑损益 {mo}月 汇率', B.v(HB, 'B', x), V.rates_m[mo] if y * 100 + mo <= M.last_ym else '')
        ck.eq(f'{p}汇兑损益 {mo}月 调汇', B.v(HB, 'C', x), V.T[mo])
        ck.eq(f'{p}汇兑损益 {mo}月 结汇', B.v(HB, 'D', x), xr(jie))
        ck.eq(f'{p}汇兑损益 {mo}月 合计', B.v(HB, 'F', x), xr(-fxnet))
        ck.eq(f'{p}汇兑损益 {mo}月 其他', B.v(HB, 'E', x), xr(-fxnet - V.T[mo] - jie))
        ck.eq(f'{p}汇兑损益 {mo}月 财务费用', B.v(HB, 'G', x), fxnet)
    hbi = [it for it in V.items if it['name'] and it['cur'] == 2 and (abs(it['bM']) >= 0.005 or abs(it['adjM']) >= 0.005
                                                                      or abs(it['kpre']) >= 0.005)]
    for n, it in enumerate(hbi):
        x = hb['top'] + 2 + n
        for c_, v in (('B', it['name']), ('C', '资金账户' if it['typ'] == 1 else '客户（应收）'), ('D', it['bM']), ('E', it['kpre']),
                      ('F', it['kM']), ('G', it['adjM'])):
            ck.eq(f'{p}汇兑损益 {it["name"]} {c_}', B.v(HB, c_, x), v)
    ck.eq(f'{p}汇兑损益 行数', B.v(HB, 'B', hb['top'] + 2 + len(hbi)), '')
    # ---- 首页
    hp = ROWS['home_pl']
    for k, no in enumerate([1, 2, None, 4, 5, 6, 7, 13]):
        b_ = xr(pl['mnet'][1] - pl['mnet'][2]) if no is None else pl['mnet'][no]
        d_ = xr(pl['ynet'][1] - pl['ynet'][2]) if no is None else pl['ynet'][no]
        ck.eq(f'{p}首页 利润 {k}', B.v(HOME, 'B', hp + k), b_)
        ck.eq(f'{p}首页 利润本年 {k}', B.v(HOME, 'C', hp + k), d_)
    hr = ROWS['home_right']
    want = [bs['be'][1], xr(sum(it['bM'] for it in accs if it['cur'] == 1)), xr(sum(it['bM'] for it in accs if it['cur'] == 2)),
            bs['be'][2], bs['be'][15], bs['be'][14], bs['be'][3], bs['be'][5], 0, 0, bs['be']['pending']]
    for k, v in enumerate(want):
        ck.eq(f'{p}首页 月末 {k}', B.v(HOME, 'G', hr + k), v)
    ho = ROWS['home_ord']
    allord = V.orders()
    lst = [o_ for o_ in allord if o_['list']]
    want = [sum(1 for o_ in lst if o_['shipped']), xr(sum(N(o_['gp']) for o_ in lst if o_['shipped'])),
            sum(1 for o_ in lst if not o_['shipped']), sum(1 for o_ in lst if not o_['shipped'] and o_['depleft'] > 0.005),
            sum(1 for o_ in allord if o_['state'].startswith('逾期')),
            xr(sum(a['od0'] for a in ars if a['cur'] == 2)), xr(sum(a['od0'] for a in ars if a['cur'] == 1)), xr(sum(a['od0'] for a in aps))]
    for k, v in enumerate(want):
        ck.eq(f'{p}首页 订单 {k}', B.v(HOME, 'B', ho + k), v)
    ht = ROWS['home_tips']
    T = M.T
    for k, key in enumerate(['acc', 'km', 'hl', 'kh', 'gy', 'dd', 'cg', 'fy', 'zj', 'sg', 'qc']):
        tl = [k_['tip'] for k_ in M.km] if key == 'km' else T[key]
        ck.eq(f'{p}首页 红字 {key}', B.v(HOME, 'G', ht + k), sum(1 for t in tl if red(t)))
        ck.eq(f'{p}首页 注意 {key}', B.v(HOME, 'H', ht + k), sum(1 for t in tl if tx(t).startswith('注意')))


# ============================================================================= run
def main():
    global CLEAN
    recalc, outdir = sys.argv[1], sys.argv[2]
    CLEAN = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        M = Model(False)

        def fill_pair(wb):
            fill(wb, False)

        def fill_rep(wb):
            h = wb[HOME]
            h['B4'], h['D4'] = 2026, 3
            wb[KDZ]['B3'] = 'ABC Trading'
            wb[GDZ]['B3'] = '义乌工厂'
            wb[PZ]['B3'] = M.pick_voucher('dd:PO-2504', 202603)
        info = build104.main(outdir, recalc, fill=fill_pair, fill_report=fill_rep)
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return 0
    models = {False: Model(False), True: Model(True)}
    for M in models.values():
        M.last = last_dates(M)
        M.last_ym = ymof(M.last)
        M.T = tips(M)
        for r, t in zip(M.dd, M.T['dd']):
            r['tip'] = t
    ck = Check()
    vs = views()
    if '--reuse' not in sys.argv:
        for k, view in enumerate(vs):
            path = os.path.join(outdir, f'test104_v{k + 1}.xlsx')
            info = build104.recalc_merged(path, recalc, None, fill_for(view, models[view[3]]))
            print(view[0], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '',
                  flush=True)
            ck.eq(f'{view[0]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report104.build_report(wb, ext=False)              # ROWS
    sheets = ENTRY_SHEETS[:-1] + [HOME, BS, PL, KB, PZ, OP, YS, KDZ, YF, GDZ, ZB, HB, YD, HX]
    done_entry = set()
    for k, view in enumerate(vs):
        B = Book(grab(os.path.join(outdir, f'test104_v{k + 1}.xlsx'), sheets))
        M = models[view[3]]
        if view[3] not in done_entry:
            check_entry(M, B, ck, M.T, view[0])
            done_entry.add(view[3])
        V = M.view(view[1], view[2])
        check_view(M, V, B, ck, view[0], view)
    ck.report('A104 test')
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
