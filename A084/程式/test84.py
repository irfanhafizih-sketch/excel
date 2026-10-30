"""Synthetic test of A084: 开账 2025-10-01, six months of sales (her 规格 format), purchases (长度 × 宽度 → 平方数), money rows
(merged receipts, refunds, transfers, 费用项目, rows left unclassified), and the 电子税务局 exports pasted as they are (title rows,
发票基础信息 and 发票明细, pasted twice, 作废, 红字, names that do not match, one picked by hand), plus a few rows typed wrong.
Every figure on the report book (首页, 应收 / 应付汇总, both 对账单 line by line, 销项 / 进项发票汇总, 资金汇总) and the entry
book's own totals (running balance, 当前未收 / 未开票, problem hints) is compared with an independent Python model.
Three looks: 首页 left empty (今年 1 月 1 日 to the last row), 2025-11-01..2026-02-28, and up to 2025-12-31.
usage: test84.py <recalc.py> <输出资料夹> [--reuse]
       test84.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import datetime as dt
import os
import random
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout84 import *
from presets84 import ACCOUNTS as PRE_ACC, ITEMS as PRE_IT
import report84
import stmt84
from rbase84 import ROWS, HOME, YS, YF, KD, GD, XFH, JFH, ZB, upper

D = dt.date
OPEN = D(2025, 10, 1)
COMPANY = '鑫达输送带加工厂'
COMPANY_INV = '临沂鑫达输送带有限公司'
CLEAN = False


def xr(x, n=2):
    """Excel ROUND (half away from zero)"""
    q = Decimal(1).scaleb(-n)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP)) if x >= 0 else -xr(-x, n)


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def tx(v):
    return '' if v is None else str(v).strip()


# ============================================================================= the made-up books
CUS = [  # name, 开票名称, 默认要发票（空＝不要）, 期初应收, 期初未开票, 联系人  (how each one pays: see gen())
    ('山东千为', '山东千为新材料有限公司', '是', 50000, 8000, '张经理'),     # 月结
    ('临沂鑫源', None, '否', 12000, None, None),                          # 季结
    ('青岛宏达', '青岛宏达橡塑制品有限公司', '是', None, None, None),        # 现结
    ('散客', None, None, None, None, None),                               # 现结; 默认要发票空着＝不要
    ('济南重工', None, '是', -3000, None, '王工'),                         # 月结; 开账时预收 3000
    None,                                                                 # an empty line in the list
    ('潍坊恒信', '潍坊恒信工贸有限公司', '是', None, None, None),           # 季结
    ('淄博旧客户', None, None, None, None, None),                          # nothing happens
]
SUP = [
    ('欧通', '江苏欧通输送带有限公司', '是', 30000, 5000, '李总'),          # 月结
    ('华南', None, '否', None, None, None),                               # 季结
    ('恒力橡胶', None, '是', None, None, None),                           # 月结
    ('小五金店', None, None, 800, None, None),                            # 现结; 空着＝不要票
]
ACC_OPEN = {'公户': 200000, '老板私户': 50000, '现金': 3000}
ACC_NO = {'公户': '6228 0000 1234 5678'}

SPECS = [  # 规格, 数量 choices, 单价 choices
    ('80000*800*4丁硅胶包边开口', [1], [14720, 13800]), ('14300*2300*4硅胶包边开口', [1, 2], [7565, 7200]),
    ('输送带 5000*600*4', [1, 2, 3], [980, 1050]), ('硅胶条 20米', [5, 10, 20], [45, 48]), ('PVC绿带 1200*3000', [2, 4, 6], [456.5, 480]),
    ('包边条', [100, 200, 500], [3.2, 3.5])]
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]

# special sales rows: date, customer, 规格, 数量, 单价, typed 金额, 是否需要发票, 备注, the hint it must give (None = no hint)
SALES_SPECIAL = [
    (D(2025, 9, 20), '山东千为', '开账前卖的', 1, 500, None, None, None, '开账以前'),
    (D(2025, 10, 8), '山东千为', '80000*800*4丁硅胶包边开口', 1, 14720, None, None, None, None),
    (D(2025, 10, 8), '临沂鑫源', '包边条', 100, 3.5, None, None, None, None),
    (D(2025, 11, 24), '山东千为', '14300*2300*4硅胶包边开口', 1, 7565, None, '否', '这笔不要票', None),
    (D(2025, 12, 1), '青岛宏达', '输送带 5000*600*4', 2, 1000, 1900, None, '让了 100', '注意：金额≠数量×单价'),
    (D(2025, 12, 15), '临沂鑫源', '硅胶条 20米', None, None, 2600, '是', '这笔要开票', None),
    (D(2026, 1, 10), '济南重工', '输送带 5000*600*4', 3, 980, None, None, None, None),
    (D(2026, 2, 3), '济南重工', '包边条', 200, 3.2, None, None, None, None),
    (D(2026, 3, 30), '潍坊恒信', 'PVC绿带 1200*3000', 5, 456.5, None, None, None, None),
    (D(2026, 2, 14), '山东千为', '样品 硅胶条', 2, 0, None, None, '送的样品', None),                          # 单价 0 → 金额 0，照样算
    (D(2026, 3, 5), '济南重工', '补发包边条', 50, 3.2, 0, None, '质量问题补发，不收钱', '注意：金额≠数量×单价'),  # 金额直接填 0
]
SALES_BAD = [
    ('2026年1月12日', '山东千为', '日期是打的字', 1, 100, None, None, None, '日期不对'),
    (D(2026, 1, 13), '不存在的客户', '输送带', 1, 100, None, None, None, '客户不在【客户】表'),
    (D(2026, 1, 14), '山东千为', '没有单价', 2, None, None, None, None, '没有金额'),
    (D(2026, 1, 15), '青岛宏达', '发票填错', 1, 300, None, '要', None, '是否需要发票填 是 或 否'),
]

# special purchase rows: date, supplier, 长度, 宽度, 厚度, typed 平方数, 单价, typed 金额, 型号, 是否需要发票, 备注, hint
PUR_SPECIAL = [
    (D(2025, 9, 28), '欧通', 100, '600*5', '3.0', None, 39, None, None, None, None, '开账以前'),
    (D(2025, 10, 15), '欧通', 150, '600*5', '3.0绿', None, 39, None, '输送带', None, None, None),          # 450 → 17550
    (D(2025, 10, 15), '欧通', 100, '1000+2000', '4.5绿草带', None, 47, None, '草带', None, None, None),     # 300 → 14100
    (D(2025, 11, 3), '欧通', 50, 1200, '2.0', None, 30, None, None, None, None, None),                      # 60 → 1800
    (D(2025, 11, 20), '华南', 80, '800×3', '3.0', None, 28, None, None, '是', '这车要票', None),               # 192 → 5376
    (D(2025, 12, 5), '恒力橡胶', 60, '600*2+300', '5.0', None, 55, None, '黑胶', None, None, None),          # 90 → 4950
    (D(2026, 1, 8), '欧通', 120, '1.2米', '3.0', 144, 40, None, None, None, '宽度写的米，平方数手填', None),     # 5760
    (D(2026, 1, 9), '欧通', 100, 600, '3.0', 61, 40, None, None, None, None, '注意：平方数跟长度×宽度算的不一样'),
    (D(2026, 2, 2), '小五金店', None, None, None, None, None, 350, '刀片', None, '直接填金额', None),
    (D(2026, 2, 6), '恒力橡胶', 30, ' 600 x 2 ', '2.0', None, 50, 1790, None, None, None, '注意：金额≠平方数×单价'),
    (D(2026, 3, 1), '欧通', 10, 60, '3.0', None, 40, None, None, None, None, '注意：平方数不到 1'),
    (D(2026, 1, 20), '欧通', 20, 600, '3.0', None, 0, None, '样品', None, '欧通送的样品', None),               # 单价 0 → 金额 0
    (D(2026, 3, 2), '恒力橡胶', 10, 600, '2.0', None, 55, 0, None, None, '质量问题换货，不要钱', '注意：金额≠平方数×单价'),
]
PUR_BAD = [
    (D(2026, 2, 10), '欧通', 100, '1.2米', '3.0', None, 40, None, None, None, None, '宽度认不出来'),
    (D(2026, 2, 11), '不存在的供应商', 100, 600, '3.0', None, 40, None, None, None, None, '供应商不在【供应商】表'),
]

# special money rows: date, 账户, 摘要, 收入, 支出, 客户, 供应商, 费用项目, 对方账户, 备注, hint
CASH_SPECIAL = [
    (D(2025, 9, 30), None, '开账前收的', 1000, None, '山东千为', None, None, None, None, '开账以前'),
    (D(2025, 10, 10), None, '收山东千为9月以前的货款', 50000, None, '山东千为', None, None, None, None, None),
    (D(2025, 10, 12), '现金', '买胶水', None, 260, None, None, '辅料杂费', None, None, None),
    (D(2025, 10, 20), '公户', '付欧通货款', None, 30000, None, '欧通', None, None, None, None),
    (D(2025, 11, 5), '现金', '现金存公户', None, 2000, None, None, None, '公户', None, None),
    (D(2025, 11, 30), '公户', '收临沂鑫源 10、11月货款', 12350, None, '临沂鑫源', None, None, None, '三笔合一起', None),
    (D(2025, 12, 2), '公户', '退山东千为多付的', None, 500, '山东千为', None, None, None, None, None),
    (D(2025, 12, 10), '公户', '欧通退回运费', 300, None, None, '欧通', None, None, None, None),
    (D(2026, 1, 5), '公户', '卖废料', 450, None, None, None, '其他收入', None, None, None),
    (D(2026, 1, 6), '公户', '杂七杂八', None, 100, None, None, None, None, None, '注意：没填客户、供应商或费用项目'),
    (D(2026, 1, 7), '公户', '买茶叶', None, 300, None, None, '茶叶费', None, None, '注意：费用项目不在'),
    (D(2026, 1, 10), '微信', '收济南重工', 2940, None, '济南重工', None, None, None, None, None),
    (D(2026, 2, 1), '微信', '提现到公户', None, 1500, None, None, None, '公户', None, None),
    (D(2026, 2, 3), None, '收济南重工', 640, None, '济南重工', None, None, None, None, None),
    (D(2026, 2, 3), '老板私户', '老板私户转现金', None, 3000, None, None, None, '现金', None, None),
    (D(2026, 3, 31), '老板私户', '预付华南下季度货款', None, 10000, None, '华南', None, None, None, None),
]
CASH_BAD = [
    (D(2026, 1, 20), '公户', '收支都填了', 100, 50, '山东千为', None, None, None, None, '一行只填收入或支出一边'),
    (D(2026, 1, 21), '现金', '对方账户填自己', None, 200, None, None, None, '现金', None, '对方账户不对'),
    (D(2026, 1, 22), '建行', '没有这个账户', 500, None, None, None, '其他收入', None, None, '账户不在【基础资料】的账户表'),
    (D(2026, 1, 23), '公户', '客户供应商都填', 800, None, '青岛宏达', '欧通', None, None, None, '客户、供应商只填一个'),
    (D(2026, 1, 24), '公户', '客户名字打错', 900, None, '青岛宏大', None, None, None, None, '客户不在【客户】表'),
    (D(2026, 1, 25), '公户', '转账还填客户', None, 700, '散客', None, None, '现金', None, '内部转账不要填客户、供应商'),
]

BASIC_HDR = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额', '税额',
             '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
DETAIL_HDR = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '税收分类编码',
              '特定业务类型', '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种',
              '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']


def basic(n, no, sell, buy, date, amt, tax, status='正常', code=None, no2=None):
    return [n, code, no2, no, '91370000000000001X', sell, '91370000000000002Y', buy, date, amt, tax, round(amt + tax, 2), '电子发票服务平台',
            '数电发票（增值税专用发票）', status, '是' if amt >= 0 else '否', '正常', '张会计', None]


def detail(n, no, sell, buy, date, goods, amt, tax):
    return [n, None, None, no, '91370000000000001X', sell, '91370000000000002Y', buy, date, '1070101', None, goods, None, '米', 1, amt,
            amt, '13%', tax, round(amt + tax, 2), '电子发票服务平台', '数电发票（增值税专用发票）', '正常', '是', '正常', '张会计', None]


def xx_paste(clean):
    """销项 export pasted three times (two 发票基础信息, one 发票明细), as it comes out of 电子税务局"""
    me = COMPANY_INV
    a = [['发票基础信息'], BASIC_HDR,
         basic(1, '26370000000000000001', me, '山东千为新材料有限公司', '2025-09-25 09:00:00', 4000, 520),        # before 开账
         basic(2, '26370000000000000002', me, '山东千为新材料有限公司', '2025-10-09 10:11:12', 13026.55, 1693.45),
         basic(3, '26370000000000000003', me, '青岛宏达橡塑制品有限公司', '2025-12-03 15:00:00', 1681.42, 218.58),
         basic(4, '26370000000000000004', me, '济南重工机械股份有限公司', '2026-01-12 08:30:00', 2601.77, 338.23),
         basic(5, '26370000000000000005', me, '山东千为新材料有限公司', '2026-01-15 11:00:00', 1000, 130, status='已作废'),
         basic(6, '26370000000000000006', me, '山东千为新材料有限公司', '2026-02-20 11:00:00', -1000, -130),      # 红字
         basic(7, '26370000000000000007', me, '临沂市鑫源商贸有限公司', '2025-12-16 09:00:00', 2300.88, 299.12),  # picked by hand
         basic(8, '', me, '山东千为新材料有限公司', D(2025, 11, 28), 7079.65, 920.35, code='037002300111', no2='00123456'),
         ]
    if not clean:
        a.append(basic(9, '26370000000000000009', me, '某某贸易有限公司', '2026-02-25 10:00:00', 500, 65))
    b = [['发票基础信息'], BASIC_HDR,
         basic(1, '26370000000000000003', me, '青岛宏达橡塑制品有限公司', '2025-12-03 15:00:00', 1681.42, 218.58),   # pasted again
         basic(2, '26370000000000000010', me, '潍坊恒信工贸有限公司', '2026-03-31 16:00:00', 2020.13, 262.62)]
    c = [DETAIL_HDR,
         detail(1, '26370000000000000004', me, '济南重工机械股份有限公司', '2026-01-12 08:30:00', '*橡胶制品*输送带', 2601.77, 338.23),
         detail(2, '26370000000000000011', me, '济南重工机械股份有限公司', '2026-02-05 09:00:00', '*橡胶制品*包边条', 300, 39),
         detail(3, '26370000000000000011', me, '济南重工机械股份有限公司', '2026-02-05 09:00:00', '*橡胶制品*输送带', 266.37, 34.63)]
    rows = a + b + c
    picks = {8: '临沂鑫源'}                 # 0-based index of the paste row -> 对应客户 typed by hand
    return rows, picks


def jx_paste(clean):
    me = COMPANY_INV
    rows = [BASIC_HDR,
            basic(1, '26320000000000000101', '江苏欧通输送带有限公司', me, '2025-10-16 10:00:00', 27013.27, 3511.73),
            basic(2, '26320000000000000102', '常州恒力橡胶制品有限公司', me, '2025-12-06 10:00:00', 4380.53, 569.47),
            basic(3, '26320000000000000103', '临沂华南橡胶厂', me, '2025-11-21 10:00:00', 4757.52, 618.48),          # 华南: picked
            basic(4, '26320000000000000104', '江苏欧通输送带有限公司', me, '2026-01-10 10:00:00', 3000, 390)]
    if not clean:
        rows.append(basic(5, '26320000000000000105', '江苏欧通输送带有限公司', '别的公司', '2026-01-11 10:00:00', 100, 13))
    rows += [DETAIL_HDR,
             detail(1, '26320000000000000106', '江苏欧通输送带有限公司', me, '2026-02-12 10:00:00', '*橡胶制品*输送带', 5000, 650),
             detail(2, '26320000000000000106', '江苏欧通输送带有限公司', me, '2026-02-12 10:00:00', '*橡胶制品*草带', 1000, 130)]
    picks = {3: '华南'}
    return rows, picks


def gen():
    """the same made-up books every time (random goods rows from a fixed seed + the special rows); customers and suppliers pay
    月结 (next month for last month), 季结 (after the quarter) or 现结 (the same day), see the notes on CUS / SUP. Sorted by date."""
    rnd = random.Random(84)
    sales, pur, cash = list(SALES_SPECIAL), list(PUR_SPECIAL), list(CASH_SPECIAL)
    if not CLEAN:
        sales += SALES_BAD
        pur += PUR_BAD
        cash += CASH_BAD
    cus_act = ['山东千为', '临沂鑫源', '青岛宏达', '散客', '济南重工', '潍坊恒信']
    for y, m in MONTHS:
        for _ in range(9):
            c = rnd.choice(cus_act)
            sp, qs, ps = rnd.choice(SPECS)
            inv = rnd.choice([None, None, None, '是', '否'])
            sales.append((D(y, m, rnd.randint(1, 27)), c, sp, rnd.choice(qs), rnd.choice(ps), None, inv, None, None))
        for _ in range(4):
            s_ = rnd.choice(['欧通', '欧通', '华南', '恒力橡胶'])
            ln = rnd.choice([50, 80, 100, 150])
            w = rnd.choice(['600*5', '1000+2000', 1200, '800*3', 600, '500x4', '600*2+300'])
            pur.append((D(y, m, rnd.randint(1, 24)), s_, ln, w, rnd.choice(['3.0绿', '4.5', '2.0黑']), None, rnd.choice([28, 39, 47, 55]),
                        None, rnd.choice(['输送带', '草带', None]), rnd.choice([None, None, '是', '否']), None, None))
        for it, amt, ac in (('房租', 5000, '公户'), ('水电费', rnd.choice([800, 1234.5]), '公户'), ('工资', 12000, '公户'),
                            ('运费', rnd.choice([300, 450]), rnd.choice(['现金', '微信']))):
            cash.append((D(y, m, rnd.randint(1, 27)), ac, it, None, amt, None, None, it, None, None, None))
    # what each one owes per month (goods only, the way the entry book counts them)
    owe = {}
    for d, c, sp, q, p, a, *_ in sales:
        if isinstance(d, dt.date) and d >= OPEN:
            amt = a if a is not None else (xr(q * p) if isnum(q) and isnum(p) else 0)
            owe[(c, d.year, d.month)] = owe.get((c, d.year, d.month), 0) + amt
            if c in ('青岛宏达', '散客') and amt:            # 现结: paid the same day
                cash.append((d, rnd.choice(['现金', '微信']), f'收{c}货款', amt, None, c, None, None, None, None, None))
    for d, s_, ln, w, t, sq, p, a, *_ in pur:
        if isinstance(d, dt.date) and d >= OPEN:
            wm = width_mm(w) if w is not None else ''
            sqm = sq if sq is not None else (xr(ln * wm / 1000) if isnum(ln) and isnum(wm) else '')
            amt = a if a is not None else (xr(sqm * p) if isnum(sqm) and isnum(p) else 0)
            owe[(s_, d.year, d.month)] = owe.get((s_, d.year, d.month), 0) + amt
            if s_ == '小五金店' and amt:
                cash.append((d, '现金', f'付{s_}', None, amt, None, s_, None, None, None, None))
    for n, (y, m) in enumerate(MONTHS[1:]):
        py, pm = MONTHS[n]
        for c, day, ac in (('山东千为', 28, '公户'), ('济南重工', 26, None)):              # 月结: last month, all in one row
            if owe.get((c, py, pm)):
                cash.append((D(y, m, day), ac, f'收{c}{pm}月货款', xr(owe[(c, py, pm)]), None, c, None, None, None, '月结', None))
        for s_ in ('欧通', '恒力橡胶'):
            if owe.get((s_, py, pm)):
                cash.append((D(y, m, 25), '公户', f'付{s_}{pm}月货款', None, xr(owe[(s_, py, pm)]), None, s_, None, None, '月结', None))
    q4 = lambda who: sum(owe.get((who, 2025, mm), 0) for mm in (10, 11, 12))
    for c in ('临沂鑫源', '潍坊恒信'):                                                  # 季结: Q4 paid in January (rounded down)
        if q4(c) > 0:
            cash.append((D(2026, 1, 15), '公户', f'收{c}四季度货款', float(int(q4(c)) // 100 * 100), None, c, None, None, None, '季结，零头下次',
                         None))
    if q4('华南') > 0:
        cash.append((D(2026, 1, 20), '公户', '付华南四季度货款', None, xr(q4('华南')), None, '华南', None, None, '季结', None))
    key = lambda t: (t[0] if isinstance(t[0], dt.date) else D(2026, 1, 12))
    return dict(sales=sorted(sales, key=key), pur=sorted(pur, key=key), cash=sorted(cash, key=key), xx=xx_paste(CLEAN), jx=jx_paste(CLEAN))


DATA = None


def data():
    global DATA
    if DATA is None:
        DATA = gen()
    return DATA


# ============================================================================= fill the entry book / the report selectors
def put(ws, r, cmap, vals):
    for k, v in vals.items():
        if v is not None:
            ws.cell(r, ci(cmap[k]), v)


def fill_entry(wb, clean=None):
    global CLEAN, DATA
    if clean is not None and clean != CLEAN:
        CLEAN, DATA = clean, None
    X = data()
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = COMPANY
    jc[f'B{SET["inv_name"]}'] = COMPANY_INV
    jc[f'B{SET["open"]}'] = OPEN
    jc[f'B{SET["contact"]}'] = '刘会计'
    jc[f'B{SET["phone"]}'] = '0539-8888888'
    jc[f'B{SET["bank"]}'] = '临沂鑫达输送带有限公司 农行临沂分行 6228 0000 1234 5678'
    for i, (name, *_rest) in enumerate(PRE_ACC):
        r = ACC0 + i
        if name in ACC_OPEN:
            jc[f'{ACCc["open"]}{r}'] = ACC_OPEN[name]
        if name in ACC_NO:
            jc[f'{ACCc["no"]}{r}'] = ACC_NO[name]
    for sh, rows in ((KH, CUS), (GY, SUP)):
        ws = wb[sh]
        for i, p in enumerate(rows):
            r = R0 + i
            for k in PT_INPUT:
                ws.cell(r, ci(PTc[k])).value = None
            if p:
                put(ws, r, PTc, dict(zip(['name', 'inv_name', 'need', 'open', 'inv0', 'contact'], p)))
    ws = wb[XS]
    for i, (d, c, sp, q, p, a, inv, note, _) in enumerate(X['sales']):
        put(ws, R0 + i, XSc, dict(date=d, cus=c, spec=sp, qty=q, price=p, amt=a, inv=inv, note=note))
    ws = wb[CG]
    for i, (d, s, ln, w, t, sq, p, a, mo, inv, note, _) in enumerate(X['pur']):
        put(ws, R0 + i, CGc, dict(date=d, sup=s, len=ln, wid=w, thk=t, sqm=sq, price=p, amt=a, model=mo, inv=inv, note=note))
    ws = wb[ZJ]
    for i, (d, ac, memo, inc, out, c, s, it, peer, note, _) in enumerate(X['cash']):
        put(ws, R0 + i, ZJc, dict(date=d, acct=ac, memo=memo, inc=inc, out=out, cus=c, sup=s, item=it, peer=peer, note=note))
    for sh, (rows, picks) in ((XX, X['xx']), (JX, X['jx'])):
        ws = wb[sh]
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                if v is not None:
                    ws.cell(R0 + i, 1 + j, v)
            if i in picks:
                ws.cell(R0 + i, ci(FPc['pick']), picks[i])


VIEW = {}
VIEWS = {
    'v1': dict(b4=None, d4=None, kd=(None, None, None), gd=(None, None, None)),
    'v2': dict(b4=D(2025, 11, 1), d4=D(2026, 2, 28), kd=('山东千为', D(2025, 12, 1), None), gd=('欧通', None, None)),
    'v3': dict(b4=None, d4=D(2025, 12, 31), kd=('济南重工', None, D(2026, 3, 31)), gd=('华南', D(2025, 10, 1), D(2026, 3, 31))),
}


def fill_report(wb):
    v = VIEW
    wb[HOME]['B4'] = v['b4']
    wb[HOME]['D4'] = v['d4']
    for sh, (name, d0, d1) in ((KD, v['kd']), (GD, v['gd'])):
        wb[sh]['B3'] = name
        wb[sh]['E3'] = d0
        wb[sh]['G3'] = d1


# ============================================================================= the model
def match_first(names, x):
    """MATCH(x, names, 0): first position (1-based) of an exact (case-insensitive) match, 0 when none"""
    x = tx(x).lower()
    if x == '':
        return 0
    for i, n in enumerate(names):
        if n is not None and str(n).lower() == x:
            return i + 1
    return 0


def width_mm(w):
    if isnum(w):
        return w
    t = tx(w) if w is not None else ''
    t = str(w or '').replace(' ', '').replace('×', '*').replace('x', '*').replace('X', '*').replace('＊', '*').replace('＋', '+')
    if t == '':
        return ''

    def term(x):
        if '*' in x:
            a, b = x.split('*', 1)
            return float(a) * float(b)
        return float(x)
    try:
        if '+' in t:
            a, b = t.split('+', 1)
            return term(a) + term(b)
        return term(t)
    except ValueError:
        return ''


def model():
    X = data()
    M = {}
    cus_names = [p[0] if p else None for p in CUS] + [None] * (PT1 - R0 + 1 - len(CUS))
    sup_names = [p[0] if p else None for p in SUP] + [None] * (PT1 - R0 + 1 - len(SUP))
    need = lambda p: 1 if (p and tx(p[2]) == '是') else 0
    cus_need = [need(p) for p in CUS]
    sup_need = [need(p) for p in SUP]
    acc_names = [a[0] for a in PRE_ACC]
    it_names = [i[0] for i in PRE_IT]
    M.update(cus_names=cus_names, sup_names=sup_names, acc_names=acc_names, it_names=it_names)
    dnum = lambda d: d if isinstance(d, dt.date) else None
    # 销售明细
    xs = []
    for i, (d, c, sp, q, p, a, inv, note, hint) in enumerate(X['sales']):
        amt = a if a is not None else (xr(q * p) if isnum(q) and isnum(p) else '')
        ci_ = match_first(cus_names, c)
        du = dnum(d)
        amt_u = amt if isnum(amt) else 0
        inv_u = 0 if ci_ == 0 else (0 if tx(inv) == '否' else 1 if tx(inv) == '是' else cus_need[ci_ - 1] if ci_ <= len(CUS) else 0)
        ok = bool(du and du >= OPEN and ci_ > 0 and isnum(amt))          # 0 counts (单价、金额 can be 0)
        xs.append(dict(i=i + 1, date=du, p=ci_, amt=amt, amt_u=amt_u, inv_u=inv_u, ok=ok, spec=sp, qty=q, price=p, note=note, hint=hint))
    # 采购明细
    cg = []
    for i, (d, s, ln, w, t, sq, p, a, mo, inv, note, hint) in enumerate(X['pur']):
        wm = width_mm(w) if w is not None else ''
        sqm_c = xr(ln * wm / 1000) if isnum(ln) and isnum(wm) else ''
        sqm = sq if sq is not None else sqm_c
        amt = a if a is not None else (xr(sqm * p) if isnum(sqm) and isnum(p) else '')
        si = match_first(sup_names, s)
        du = dnum(d)
        amt_u = amt if isnum(amt) else 0
        inv_u = 0 if si == 0 else (0 if tx(inv) == '否' else 1 if tx(inv) == '是' else sup_need[si - 1] if si <= len(SUP) else 0)
        ok = bool(du and du >= OPEN and si > 0 and isnum(amt))
        cg.append(dict(i=i + 1, date=du, p=si, amt_u=amt_u, inv_u=inv_u, ok=ok, len=ln, wid=w, thk=t, sqm=sqm, price=p, model=mo, note=note,
                       hint=hint))
    # 资金台帐
    zj = []
    run = {}
    for i, (d, ac, memo, inc, out, c, s, it, peer, note, hint) in enumerate(X['cash']):
        du = dnum(d)
        ai = 1 if tx(ac) == '' else match_first(acc_names, ac)
        pi = match_first(acc_names, peer) if tx(peer) else 0
        pi = 0 if pi == ai else pi
        cu, su, iu = match_first(cus_names, c), match_first(sup_names, s), match_first(it_names, it)
        ok = bool(du and du >= OPEN and ai > 0 and ((inc or 0) != 0 or (out or 0) != 0))
        net = (inc or 0) - (out or 0) if ok else 0
        kind = 0 if not ok else 3 if pi > 0 else 1 if (cu > 0 and tx(s) == '') else 2 if (su > 0 and tx(c) == '') else 4 if iu > 0 else 5
        bal = None
        if ok:
            run[ai] = run.get(ai, ACC_OPEN.get(acc_names[ai - 1], 0)) + net
            if pi:
                run[pi] = run.get(pi, ACC_OPEN.get(acc_names[pi - 1], 0)) - net
            bal = xr(run[ai])
        zj.append(dict(i=i + 1, date=du, acct=ai, peer=pi, cus=cu, sup=su, item=iu, ok=ok, net=net, kind=kind,
                       recv=net if kind == 1 else 0, paid=-net if kind == 2 else 0, memo=memo, note=note, hint=hint, bal=bal))
    M.update(xs=xs, cg=cg, zj=zj)
    # 发票
    for side, (rows, picks), names, nm_raw, ours_key in (
            ('xx', X['xx'], cus_names, [(p[1] or p[0]) if p else None for p in CUS], 'sell'),
            ('jx', X['jx'], sup_names, [(p[1] or p[0]) if p else None for p in SUP], 'buy')):
        nm_u = nm_raw + [None] * (len(names) - len(nm_raw))
        pos = None
        out = []
        seen_keys = set()
        for idx, row in enumerate(rows):
            row = list(row) + [None] * (30 - len(row))
            cells = [tx(v) if not isnum(v) and not isinstance(v, dt.date) else v for v in row]
            is_hdr = '开票日期' in cells and ('金额' in cells or '价税合计' in cells)
            if is_hdr:
                pos = {}
                for k, cand in FP_NAMES.items():
                    pos[k] = 0
                    for c_ in cand:
                        if c_ in cells:
                            pos[k] = cells.index(c_) + 1
                            break
            elif pos is None:
                pos = dict(FP_DEFAULT)
            if is_hdr:
                out.append(dict(data=False, use=0, key=None, no='', fmt='基础', party=0, first=0, total=0, is_hdr=True))
                continue
            v = lambda k: '' if pos[k] == 0 else row[pos[k] - 1]
            sv = lambda k: tx(v(k)) if not isinstance(v(k), dt.date) else v(k)

            def num(x):
                if isnum(x):
                    return x
                try:
                    return float(str(x or '').replace(',', '').replace('¥', ''))
                except ValueError:
                    return 0
            no = tx(v('no')) if tx(v('no')) != '' else tx(v('code')) + tx(v('no2'))
            amt, tax = num(v('amt')), num(v('tax'))
            data_ = no != '' and (amt != 0 or tax != 0 or num(v('total')) != 0)
            fmt = '明细' if pos['goods'] > 0 else '基础'
            goods = tx(v('goods'))
            dv_ = v('date')
            if isinstance(dv_, dt.datetime):
                du = dv_.date()
            elif isinstance(dv_, dt.date):
                du = dv_
            else:
                s_ = tx(dv_).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-').split(' ')[0]
                try:
                    du = dt.date(*map(int, s_.split('-')))
                except (ValueError, TypeError):
                    du = None
            total = (num(v('total')) if pos['total'] > 0 else amt + tax) if data_ else 0
            key = f'{no}|{goods}|{amt:.2f}|{tax:.2f}' if data_ else None
            status = tx(v('status'))
            out.append(dict(data=data_, no=no, fmt=fmt, date=du, total=total, amt=amt, tax=tax, key=key, status=status, goods=goods,
                            other=tx(v('buy' if side == 'xx' else 'sell')), ours=tx(v(ours_key)), pick=picks.get(idx), is_hdr=False))
        for j, rr in enumerate(out):
            if rr['is_hdr'] or not rr['data']:
                rr['use'] = 0
                continue
            dup = any(o.get('key') == rr['key'] for o in out[:j])
            basic_ = rr['fmt'] == '明细' and any(o.get('data') and o['no'] == rr['no'] and o['fmt'] == '基础' for o in out)
            rr['use'] = int(bool(rr['date'] and rr['date'] >= OPEN and '作废' not in rr['status'] and not dup and not basic_))
        for j, rr in enumerate(out):
            if not rr.get('data'):
                rr['party'] = 0
                rr['first'] = 0
                continue
            if rr['pick']:
                pi = match_first(names, rr['pick'])
            elif rr['other'] == '':
                pi = 0
            else:
                pi = match_first(nm_u, rr['other']) or match_first(names, rr['other'])
                if not pi:
                    best = (0, 0)
                    for k_, n in enumerate(names):
                        if n and n.lower() in rr['other'].lower():
                            best = max(best, (len(n), k_ + 1))
                    pi = best[1]
            rr['party'] = pi
            rr['first'] = int(rr['use'] == 1 and not any(o.get('use') == 1 and o['no'] == rr['no'] for o in out[:j]))
        M[side] = out
    dates = [x['date'] for x in xs + cg + zj if x['date']]
    M['last'] = max(dates)
    return M


def period(M, b4, d4):
    stop = d4 or (M['last'] if M['last'] >= OPEN else OPEN)
    start = b4 or max(D(stop.year, 1, 1), OPEN)
    return start, stop


def party_figs(M, kind, i, d0, d1):
    """期初 (before d0), 本期, 期末 and the invoice figures of one customer / supplier"""
    kh = kind == 'kh'
    P = (CUS if kh else SUP)
    p = P[i - 1] if i - 1 < len(P) else None
    T = M['xs'] if kh else M['cg']
    Z = [z for z in M['zj'] if z['kind'] == (1 if kh else 2) and (z['cus'] if kh else z['sup']) == i]
    cashv = lambda z: z['recv'] if kh else z['paid']
    F = [f for f in M['xx' if kh else 'jx'] if f.get('data') and f['party'] == i]
    tr_ = [x for x in T if x['ok'] and x['p'] == i]
    inp = lambda d: d0 <= d <= d1
    o = (p[3] or 0) if p else 0
    inv0_ = (p[4] or 0) if p else 0
    f = {}
    f['bal0'] = xr(o + sum(x['amt_u'] for x in tr_ if x['date'] < d0) - sum(cashv(z) for z in Z if z['date'] < d0))
    f['tr'] = sum(x['amt_u'] for x in tr_ if inp(x['date']))
    f['cash'] = sum(cashv(z) for z in Z if inp(z['date']))
    f['bal1'] = xr(f['bal0'] + f['tr'] - f['cash'])
    f['inv0'] = xr(inv0_ + sum(x['amt_u'] for x in tr_ if x['inv_u'] and x['date'] < d0)
                   - sum(v['total'] for v in F if v['use'] and v['date'] < d0))
    f['need'] = sum(x['amt_u'] for x in tr_ if x['inv_u'] and inp(x['date']))
    f['invd'] = sum(v['total'] for v in F if v['use'] and inp(v['date']))
    f['inv1'] = xr(f['inv0'] + f['need'] - f['invd'])
    f['ninv'] = sum(1 for v in F if v['first'] and inp(v['date']))
    li = [v['date'] for v in F if v['use'] and v['date'] <= d1]
    f['last_inv'] = max(li) if li else ''
    f['cnt'] = sum(1 for x in tr_ if inp(x['date']))
    lt = [x['date'] for x in tr_ if x['date'] <= d1]
    f['last_tr'] = max(lt) if lt else ''
    lc = [z['date'] for z in Z if z['date'] <= d1]
    f['last_cash'] = max(lc) if lc else ''
    f['sqm'] = 0 if kh else sum(x['sqm'] for x in tr_ if inp(x['date']) and isnum(x['sqm']))
    name = p[0] if p else ''
    f['name'] = name
    f['contact'] = (p[5] or '') if p else ''
    f['act'] = bool(name) and (abs(f['bal0']) > 0.005 or f['tr'] != 0 or f['cash'] != 0 or abs(f['bal1']) > 0.005)
    f['act_inv'] = bool(name) and (abs(f['inv0']) > 0.005 or f['need'] != 0 or f['invd'] != 0 or abs(f['inv1']) > 0.005)
    f['need_u'] = 1 if (p and tx(p[2]) == '是') else 0
    return f


def st_lines(M, kind, i, d0, d1):
    kh = kind == 'kh'
    T = M['xs'] if kh else M['cg']
    goods = [(x['date'], 0, x['i'], x) for x in T if x['ok'] and x['p'] == i and d0 <= x['date'] <= d1]
    money = [(z['date'], 1, z['i'], z) for z in M['zj'] if z['kind'] == (1 if kh else 2) and (z['cus'] if kh else z['sup']) == i
             and d0 <= z['date'] <= d1]
    return sorted(goods + money, key=lambda t: t[:3])


# ============================================================================= run + compare
def checker(res):
    def norm(x):
        if isinstance(x, dt.datetime):
            return x.date()
        if isinstance(x, (list, tuple)):
            return type(x)(norm(y) for y in x)
        return '' if x is None else x

    def close(got, want, tol):
        if isnum(want):
            return isnum(got) and abs(got - want) <= tol
        if isinstance(want, (list, tuple)):
            return isinstance(got, (list, tuple)) and len(got) == len(want) and all(close(g, w, tol) for g, w in zip(got, want))
        return got == want

    def chk(label, got, want, tol=0.006, quiet=False):
        got, want = norm(got), norm(want)
        ok = close(got, want, tol)
        res.append(ok)
        if not ok or not quiet:
            print(('ok  ' if ok else 'FAIL'), label, got, '' if ok else f'(want {want})')
        return ok
    return chk


def load_view(recalc, outdir, name, reuse):
    from build84 import recalc_merged
    VIEW.clear()
    VIEW.update(VIEWS[name])
    path = os.path.join(outdir, f'test84_{name}{"_clean" if CLEAN else ""}.xlsx')
    if reuse and os.path.exists(path):
        from entry84 import build_entry
        report84.build_report(build_entry(), ext=False)        # fills ROWS (cell positions)
    else:
        info = recalc_merged(path, recalc, fill_entry, fill_report)
        print(f'recalc {name}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    return load_workbook(path, data_only=True)


def check_entry(wb, M, chk):
    """the entry book on its own: hints, running balances, 当前余额 / 当前未收 / 当前未开票"""
    v = lambda sh, ref: wb[sh][ref].value
    for sh, C, rows in ((XS, XSc, M['xs']), (CG, CGc, M['cg']), (ZJ, ZJc, M['zj'])):
        bad = []
        for x in rows:
            tip = v(sh, f'{C["tip"]}{R0 + x["i"] - 1}') or ''
            want = x['hint']
            if (want is None and tip != '') or (want is not None and want not in tip):
                bad.append((x['i'], tip, want))
        chk(f'{sh} 每行的问题提示（{len(rows)} 行）', bad, [])
    last_rows = [v(XS, f'{XSc["err"]}2'), v(CG, f'{CGc["err"]}2'), v(ZJ, f'{ZJc["err"]}2'), v(KH, f'{PTc["len"]}2'), v(GY, f'{PTc["len"]}2')]
    chk('录入表打印到最后一笔（销售、采购、资金台帐、客户、供应商）', last_rows,
        [R0 + len(M['xs']) - 1, R0 + len(M['cg']) - 1, R0 + len(M['zj']) - 1, R0 + len(CUS) - 1, R0 + len(SUP) - 1])
    zj_bad = [(z['i'], v(ZJ, f'{ZJc["bal"]}{R0 + z["i"] - 1}'), z['bal']) for z in M['zj']
              if (z['bal'] is None and (v(ZJ, f'{ZJc["bal"]}{R0 + z["i"] - 1}') or '') != '') or
              (z['bal'] is not None and abs((v(ZJ, f'{ZJc["bal"]}{R0 + z["i"] - 1}') or 0) - z['bal']) > 0.006)]
    chk('资金台帐 每一行的余额（这个账户记到这一行）', zj_bad, [])
    for j, name in enumerate(M['acc_names']):
        bal = ACC_OPEN.get(name, 0) + sum(z['net'] for z in M['zj'] if z['acct'] == j + 1) - sum(z['net'] for z in M['zj'] if z['peer'] == j + 1)
        chk(f'基础资料 {name} 当前余额', v(JC, f'{ACCc["bal"]}{ACC0 + j}'), xr(bal))
    far = D(2100, 1, 1)
    for kind, sh, P in (('kh', KH, CUS), ('gy', GY, SUP)):
        for i, p in enumerate(P):
            if not p:
                continue
            f = party_figs(M, kind, i + 1, OPEN, far)
            chk(f'{sh} {p[0]} 当前未收付 / 当前未开票', (v(sh, f'{PTc["bal"]}{R0 + i}'), v(sh, f'{PTc["ninv"]}{R0 + i}')), (f['bal1'], f['inv1']))
    # invoice rows: 计入, 对应, 价税合计
    for sh, side in ((XX, 'xx'), (JX, 'jx')):
        got, want = [], []
        for j, rr in enumerate(M[side]):
            r = R0 + j
            got.append((v(sh, f'{FPc["use"]}{r}') or 0, v(sh, f'{FPc["party"]}{r}') or '', v(sh, f'{FPc["total"]}{r}') if rr.get('data') else ''))
            names = M['cus_names'] if side == 'xx' else M['sup_names']
            want.append((rr['use'], (names[rr['party'] - 1] if rr.get('party') else ''), rr['total'] if rr.get('data') else ''))
        chk(f'{sh} 每一行 计入 / 对应 / 价税合计（{len(want)} 行）', got, want)


def check_view(wb, M, name, chk):
    v = lambda sh, ref: wb[sh][ref].value
    V = VIEWS[name]
    d0, d1 = period(M, V['b4'], V['d4'])
    print(f'---- view {name}: {d0} .. {d1}')
    chk(f'[{name}] 首页 期间、连上', (v(HOME, 'E4'), v(HOME, 'A3')), (f'期间：{d0.year}年{d0.month}月{d0.day}日 至 {d1.year}年{d1.month}月{d1.day}日',
                                                           '✔ 录入本已连上（开账日期：2025年10月1日）'))
    figs = {k: [party_figs(M, k, i, d0, d1) for i in range(1, N + 1)] for k, N in (('kh', len(CUS)), ('gy', len(SUP)))}
    # ---- 应收 / 应付账款汇总
    for kind, sh in (('kh', YS), ('gy', YF)):
        H = ROWS[f'hz_{kind}']
        cols = H['cols']
        act = [f for f in figs[kind] if f['act']]
        keys = ['name', 'bal0', 'tr', 'cash', 'bal1', 'cnt', 'last_tr', 'last_cash', 'contact'] + ([] if kind == 'kh' else ['sqm'])
        got = [tuple(v(sh, f'{cols[k]}{H["list0"] + n}') for k in keys) for n in range(len(act) + 1)]
        want = [tuple(f[k] for k in keys) for f in act] + [tuple('' for _ in keys)]
        chk(f'[{name}] {sh} 每一行（{len(act)} 个）', got, want)
        tot = [v(sh, f'{cols[k]}6') for k in ('bal0', 'tr', 'cash', 'bal1')]
        chk(f'[{name}] {sh} 合计', tot, [sum(f[k] for f in figs[kind]) for k in ('bal0', 'tr', 'cash', 'bal1')])
    # ---- 销项 / 进项发票汇总
    for kind, sh, side, T in (('kh', XFH, 'xx', 'xs'), ('gy', JFH, 'jx', 'cg')):
        R_ = ROWS[f'fph_{kind}']
        act = [f for f in figs[kind] if f['act_inv']]
        keys = ['name', 'inv0', 'need', 'invd', 'inv1', 'ninv', 'last_inv']
        got = [tuple(v(sh, f'{CL(2 + j)}{R_["list0"] + n}') for j in range(len(keys))) for n in range(len(act) + 1)]
        want = [tuple(f[k] for k in keys) for f in act] + [tuple('' for _ in keys)]
        chk(f'[{name}] {sh} 按单位每一行（{len(act)} 个）', got, want)
        verb = '开' if kind == 'kh' else '收'
        st = [v(sh, f'I{R_["list0"] + n}') for n in range(len(act))]
        chk(f'[{name}] {sh} 状态', st, [f'已{verb}齐' if abs(f['inv1']) < 0.005 else (f'还要{verb} {f["inv1"]:,.2f}' if f['inv1'] > 0 else
                                                                                    f'多{verb}了 {-f["inv1"]:,.2f}') for f in act])
        y = d1.year
        mrows = []
        for m in range(1, 13):
            a, b = D(y, m, 1), (D(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1))
            ins = lambda d: d is not None and a <= d <= b
            need = sum(x['amt_u'] for x in M[T] if x['ok'] and x['inv_u'] and ins(x['date']))
            used = [r_ for r_ in M[side] if r_.get('use') and ins(r_['date'])]
            tot_ = sum(r_['total'] for r_ in used)
            mrows.append((f'{y}年{m}月', need, tot_, sum(r_['amt'] for r_ in used), sum(r_['tax'] for r_ in used), xr(need - tot_),
                          sum(1 for r_ in M[side] if r_.get('first') and ins(r_['date']))))
        got = [tuple(v(sh, f'{c}{R_["m0"] + m}') for c in 'ABCDEFG') for m in range(12)]
        chk(f'[{name}] {sh} 按月 12 个月', got, mrows)
        un = [r_ for r_ in M[side] if r_.get('use') and r_['party'] == 0]
        who = '客户' if kind == 'kh' else '供应商'
        want4 = (f'✔ 发票都对上了{who}' if not un else f'✘ 对不上{who}的发票 {sum(1 for r_ in un if r_["first"])} 张（价税合计 '
                                                       f'{sum(r_["total"] for r_ in un):,.2f}）')
        chk(f'[{name}] {sh} 对不上的发票', (v(sh, 'A4') or '')[:len(want4)], want4)
    # ---- 对账单
    for kind, sh, (pick, e3, g3) in (('kh', KD, V['kd']), ('gy', GD, V['gd'])):
        kh = kind == 'kh'
        P = CUS if kh else SUP
        names = M['cus_names'] if kh else M['sup_names']
        if pick:
            i = match_first(names, pick)
        else:
            act = [n + 1 for n, f in enumerate(figs[kind]) if f['act']]
            i = act[0] if act else 0
        s0, s1 = e3 or d0, g3 or d1
        f = party_figs(M, kind, i, s0, s1)
        who = '客户' if kh else '供应商'
        chk(f'[{name}] {sh} 抬头', (v(sh, 'A6'), v(sh, 'H6' if not kh else 'G6')),
            (f'{who}：{P[i - 1][0]}' + (f'（{P[i - 1][1]}）' if P[i - 1][1] else ''),
             f'对账期间：{s0.year}年{s0.month}月{s0.day}日 至 {s1.year}年{s1.month}月{s1.day}日'))
        boxes = ('A8', 'C8', 'D8', 'F8') if kh else ('A8', 'F8', 'H8', 'J8')
        chk(f'[{name}] {sh} 上期结转 / 本期 / 本期收付 / 期末', [v(sh, b) for b in boxes], [f['bal0'], f['tr'], f['cash'], f['bal1']])
        if not kh:
            chk(f'[{name}] {sh} 本期平方数', v(sh, 'C8'), f['sqm'])
        lines = st_lines(M, kind, i, s0, s1)
        cols = ROWS[f'st_{kind}_cols']
        got, want = [], []
        bal = f['bal0']
        for k, (d, src, row, x) in enumerate(lines):
            r = stmt84.LINE0 + k
            if kh:
                if src == 0:
                    bal = xr(bal + x['amt_u'])
                    w = (k + 1, d, tx(x['spec']), x['qty'] if x['qty'] is not None else '', x['price'] if x['price'] is not None else '',
                         x['amt_u'], '', bal, '是' if x['inv_u'] else '否', tx(x['note']))
                else:
                    bal = xr(bal - x['recv'])
                    acc = M['acc_names'][x['acct'] - 1]
                    w = (k + 1, d, ('退款' if x['recv'] < 0 else '收款') + (f'：{x["memo"]}' if x['memo'] else ''), '', '', '', x['recv'], bal, '',
                         acc + (f'，{x["note"]}' if x['note'] else ''))
                got.append(tuple(v(sh, f'{c}{r}') for c in 'ABCDEFGHIJ'))
            else:
                if src == 0:
                    bal = xr(bal + x['amt_u'])
                    e = lambda y: '' if y is None else y
                    w = (k + 1, d, e(x['len']), e(x['wid']), e(x['thk']), x['sqm'], e(x['price']), x['amt_u'], tx(x['model']), '', bal,
                         '是' if x['inv_u'] else '否', tx(x['note']))
                else:
                    bal = xr(bal - x['paid'])
                    acc = M['acc_names'][x['acct'] - 1]
                    w = (k + 1, d, '退款' if x['paid'] < 0 else '付款', '', '', '', '', '', '', x['paid'], bal, '',
                         acc + (f'：{x["memo"]}' if x['memo'] else '') + (f'，{x["note"]}' if x['note'] else ''))
                got.append(tuple(v(sh, f'{c}{r}') for c in 'ABCDEFGHIJKLM'))
            want.append(w)
        chk(f'[{name}] {sh} {P[i - 1][0]} 明细 {len(lines)} 行（日期、规格、金额、逐行余额…）', got, want)
        r = stmt84.LINE0 + len(lines)
        tot = (v(sh, f'B{r}'), v(sh, f'{cols["inc"]}{r}'), v(sh, f'{cols["out"]}{r}'), v(sh, f'{cols["bal"]}{r}'))
        chk(f'[{name}] {sh} 本期合计行', tot, ('本期合计', f['tr'], f['cash'], f['bal1']))
        sig = (v(sh, f'B{r + 1}'), v(sh, f'B{r + 2}'), v(sh, f'{cols["inc"]}{r + 2}'), v(sh, f'B{r + 3}'), v(sh, f'{cols["inc"]}{r + 3}'),
               v(sh, f'B{r + 4}'))
        chk(f'[{name}] {sh} 合计行下面空一行、再签章、日期', sig, ('', f'{who}签章：', '本公司签章：', '日期：', '日期：', ''))
        chk(f'[{name}] {sh} 最后一行余额＝期末', bal, f['bal1'])
        st = ROWS[f'st_{kind}']
        chk(f'[{name}] {sh} 打印到第几行', v(sh, f'{cols["val"]}{st[who + "打印止"]}'), stmt84.LINE0 - 1 + len(lines) + 4)
        verb = '开' if kh else '收'
        if f['need_u'] == 0 and f['need'] == 0 and f['invd'] == 0 and abs(f['inv1']) < 0.005:
            w9 = f'发票：这个{who}不要发票'
        else:
            tail = (f' 还没{verb}票 {f["inv1"]:,.2f}' if f['inv1'] >= 0.005 else f' 多{verb}了 {-f["inv1"]:,.2f}' if f['inv1'] <= -0.005
                    else f' 票已{verb}齐')
            w9 = (f'发票：本期要{verb}票的{"销售" if kh else "采购"} {f["need"]:,.2f}，本期已{verb}票 {f["invd"]:,.2f}；截至 '
                  f'{s1.year}年{s1.month}月{s1.day}日{tail}')
        chk(f'[{name}] {sh} 发票那一行', v(sh, 'A9'), w9)
    # ---- 资金汇总
    a0, at = ROWS['zb_acc']
    pz = lambda z: z['date'] is not None and d0 <= z['date'] <= d1
    accs = []
    for j, an in enumerate(M['acc_names']):
        jj = j + 1
        Z = M['zj']
        op = xr(ACC_OPEN.get(an, 0) + sum(z['net'] for z in Z if z['acct'] == jj and z['date'] and z['date'] < d0)
                - sum(z['net'] for z in Z if z['peer'] == jj and z['date'] and z['date'] < d0))
        inc = sum(z['net'] for z in Z if z['acct'] == jj and z['peer'] == 0 and z['net'] > 0 and pz(z))
        out = -sum(z['net'] for z in Z if z['acct'] == jj and z['peer'] == 0 and z['net'] < 0 and pz(z))
        tin = sum(z['net'] for z in Z if z['acct'] == jj and z['peer'] > 0 and z['net'] > 0 and pz(z)) - sum(
            z['net'] for z in Z if z['peer'] == jj and z['net'] < 0 and pz(z))
        tout = -sum(z['net'] for z in Z if z['acct'] == jj and z['peer'] > 0 and z['net'] < 0 and pz(z)) + sum(
            z['net'] for z in Z if z['peer'] == jj and z['net'] > 0 and pz(z))
        accs.append((an, op, inc, out, tin, tout, xr(op + inc - out + tin - tout)))
    got = [tuple(v(ZB, f'{c}{a0 + j}') for c in 'ACDEFGH') for j in range(len(accs))]
    chk(f'[{name}] 资金汇总 每个账户 期初/收入/支出/转入/转出/期末', got, accs)
    chk(f'[{name}] 资金汇总 合计 期末', v(ZB, f'H{at}'), sum(a[6] for a in accs))
    cat = ROWS['zb_cat']
    Zp = [z for z in M['zj'] if z['ok'] and pz(z)]
    def kind_row(k):
        zz = [z for z in Zp if z['kind'] == k]
        return (sum(z['net'] for z in zz if z['net'] > 0), -sum(z['net'] for z in zz if z['net'] < 0), len(zz))
    for label, k, row in (('收客户款', 1, cat['kh']), ('付供应商款', 2, cat['gy']), ('没分类', 5, cat['other'])):
        chk(f'[{name}] 资金汇总 {label} 收入/支出/笔数', (v(ZB, f'B{row}'), v(ZB, f'C{row}'), v(ZB, f'E{row}')), kind_row(k))
    trn = [z for z in Zp if z['kind'] == 3]
    chk(f'[{name}] 资金汇总 内部转账 金额/笔数', (v(ZB, f'B{cat["tr"]}'), v(ZB, f'C{cat["tr"]}'), v(ZB, f'E{cat["tr"]}')),
        (sum(abs(z['net']) for z in trn), sum(abs(z['net']) for z in trn), len(trn)))
    items = []
    for j, it in enumerate(M['it_names']):
        zz = [z for z in Zp if z['kind'] == 4 and z['item'] == j + 1]
        if zz:
            items.append(('　' + it, sum(z['net'] for z in zz if z['net'] > 0), -sum(z['net'] for z in zz if z['net'] < 0), len(zz)))
    got = [tuple(v(ZB, f'{c}{cat["it0"] + n}') for c in 'ABCE') for n in range(len(items) + 1)]
    chk(f'[{name}] 资金汇总 费用项目 {len(items)} 个', got, items + [('', '', '', '')])
    tot_in = sum(z['net'] for z in Zp if z['kind'] != 3 and z['net'] > 0)
    tot_out = -sum(z['net'] for z in Zp if z['kind'] != 3 and z['net'] < 0)
    chk(f'[{name}] 资金汇总 分类合计＝账户收入/支出', (v(ZB, f'B{cat["tot"]}'), v(ZB, f'C{cat["tot"]}'), v(ZB, f'D{cat["tot"]}')),
        (tot_in, tot_out, xr(tot_in - tot_out)))
    chk(f'[{name}] 资金汇总 账户合计收入/支出', (v(ZB, f'D{at}'), v(ZB, f'E{at}')), (tot_in, tot_out))
    # ---- 首页
    hl = ROWS['home_left']
    sum_k = lambda kind, k: sum(f[k] for f in figs[kind])
    inv_used = lambda side: sum(r_['total'] for r_ in M[side] if r_.get('use') and d0 <= r_['date'] <= d1)
    want_left = [sum_k('kh', 'tr'), sum_k('kh', 'cash'), sum_k('gy', 'tr'), sum_k('gy', 'cash'), tot_in, tot_out, sum_k('kh', 'need'),
                 inv_used('xx'), sum_k('gy', 'need'), inv_used('jx')]
    chk(f'[{name}] 首页 ① 本期 10 个数', [v(HOME, f'B{hl + n}') for n in range(10)], want_left)
    pos = lambda kind: sum(f['bal1'] for f in figs[kind] if f['bal1'] > 0)
    neg = lambda kind: -sum(f['bal1'] for f in figs[kind] if f['bal1'] < 0)
    want_right = [pos('kh'), neg('kh'), pos('gy'), neg('gy'), sum(a[6] for a in accs), sum_k('kh', 'inv1'), sum_k('gy', 'inv1')]
    chk(f'[{name}] 首页 ② 截止日 7 个数', [v(HOME, f'G{hl + n}') for n in range(7)], want_right)
    ha = ROWS['home_acc']
    chk(f'[{name}] 首页 ④ 账户余额', [(v(HOME, f'F{ha + j}'), v(HOME, f'G{ha + j}')) for j in range(len(accs))], [(a[0], a[6]) for a in accs])
    ht = ROWS['home_tips']
    got, want = [], []
    for n, (label, sh, cl, r0, r1) in enumerate(report84.ENTRY_TIPS):
        tips = [wb[sh][f'{cl}{r}'].value or '' for r in range(r0, r1 + 1)]
        red = sum(1 for t in tips if t and not t.startswith('注意') and not t.startswith('（'))
        orange = sum(1 for t in tips if t.startswith('注意'))
        got.append((v(HOME, f'B{ht + n}'), v(HOME, f'C{ht + n}')))
        want.append((red, orange))
    chk(f'[{name}] 首页 ③ 每张录入表的红字 / 注意行数', got, want)
    return figs


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    res = []
    chk = checker(res)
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
    if '--pair' in sys.argv:       # the two linked books with the synthetic data (示范 with --clean, and for linkcheck84.py)
        import build84
        CLEAN = '--clean' in sys.argv
        VIEW.update(VIEWS['v2'] if not CLEAN else dict(b4=None, d4=None, kd=('山东千为', None, None), gd=('欧通', None, None)))
        build84.main(sys.argv[2], sys.argv[1], fill=lambda wb: fill_entry(wb, CLEAN), fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
