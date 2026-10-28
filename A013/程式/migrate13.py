"""migrate13.py — move the client's data (2026-10-27 upload) into the new A013 entry book.

Three uploads (A013/原版/):
  her book   2026-10-27_财务范本（委外生产直配客户财务核算模板）.xlsx: 销售发出, 资金流水, 原材料采购, 客户直付厂家, 基础资料
  拉货统计表  拉货统计表（订货台账）.xls: 金鼎's pick-up log (计划生产日期, 客户, 商品名称, 数量, 单价, 金额, 收款, 实际拉货日期, 备注)
  金鼎账单    金鼎应收款明细表及配方-10-27.xlsx: 全年对账明细 = 金鼎's monthly statements 2026-01..08 (品名、数量、配方价、杂项、汇款)

What goes where:
  订货台账   拉货统计表 rows merged with her 销售发出 (same product family and 数量, dates close, customer the same or blank):
             a matched pair is one row (customer and price from her 销售发出 when the pick-up log has none); rows found on only
             one side are kept and say so in 备注. Pick-up rows without a customer go to 「待确认客户」 (no price: the plant still
             charges for them, so the 厂商金额 counts).
  配方价     金鼎's 配方价, one row per product and month: the tonnage-weighted average of 金鼎's lines of that product family
             (the pick-up log does not say which tons were 公司预混料 / 定制, so the family average makes the month's total right
             whenever the tonnage is the same).
  厂商杂项   金鼎's 杂项 lines (dated the last day of the month), plus what her 资金流水 shows 金鼎 paid for us.
  资金台帐   her 资金流水, row by row, mapped to the new 收支类别 (see cash()).
  原料采购   only her 原材料采购 rows that have no payment in 资金流水 (the paid ones are 原料采购（现付） in 资金台帐 already).
  客户直付厂家 her table, plus the customers 金鼎's May / June statements list as paying 金鼎 directly (重庆融达, 纳雍牟麟含, 万丰谷).
Opening (开账 2026-01-01): her 期初 is empty, so accounts start at 0; 金鼎 starts at −676.30 (金鼎's January statement,
上月欠款). Her 2026-01-01 rows that 金鼎 put in December 2025 (贵州牛悦悦 sale 8,300 paid straight to 金鼎) are dated 2025-12-31
so they are not counted twice.
Only for this upload (row numbers and texts are checked with assert)."""
import datetime as dt
import os
import re
import sys
from collections import defaultdict

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)

D = dt.date
OPEN = D(2026, 1, 1)
UNKNOWN = '待确认客户'


def num(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(',', '')
    try:
        return float(s)
    except ValueError:
        return None


def txt(v):
    return '' if v is None else str(v).strip()


def day(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


# ============================================================================ readers
def read_lahuo(path):
    """拉货统计表 Sheet1: header on row 2, data from row 3. A row without a date takes the date of the row above."""
    import xlrd
    b = xlrd.open_workbook(path)
    sh = b.sheet_by_index(0)
    assert sh.cell_value(1, 0) == '计划生产日期' and sh.cell_value(1, 8) == '实际拉货日期'

    def cdate(r, c):
        cell = sh.cell(r, c)
        if cell.ctype == xlrd.XL_CELL_DATE:
            return xlrd.xldate.xldate_as_datetime(cell.value, b.datemode).date()
        return None
    out, last = [], None
    for r in range(2, sh.nrows):
        vals = [sh.cell_value(r, c) for c in range(10)]
        if all(v in ('', None) for v in vals):
            continue
        d = cdate(r, 0)
        guessed = d is None
        d = d or last
        last = d
        q_raw = vals[3]
        qty, unit = num(q_raw), ''
        if qty is None and isinstance(q_raw, str):
            m = re.match(r'\s*([\d.]+)\s*(\S*)', q_raw)
            if m:
                qty, unit = float(m.group(1)), m.group(2)
        rd = cdate(r, 6)
        out.append(dict(i=r + 1, date=d, guessed=guessed, cus=txt(vals[1]), prod=txt(vals[2]), qty=qty, unit=unit,
                        q_raw=txt(q_raw), price=num(vals[4]) or None, amt=num(vals[5]) or None,
                        recv=rd or txt(vals[6]), recv_amt=num(vals[7]), pick=cdate(r, 8), note=txt(vals[9])))
    return out


def read_her(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    out = {}
    ws = wb['销售发出']
    assert [ws.cell(3, c).value for c in (1, 2, 4, 10, 11, 12, 13)] == ['生产/销售日期', '客户名称', '销售金额', '备注', '数量', '单价', '运费']
    sales = []
    for r in range(4, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, 14)]
        if day(v[0]) is None:
            continue
        sales.append(dict(i=r, date=day(v[0]), cus=txt(v[1]), mfr=txt(v[2]), amt=num(v[3]), prod=txt(v[9]), qty=num(v[10]),
                          price=num(v[11]), freight=num(v[12])))
    out['sales'] = sales
    ws = wb['资金流水']
    assert [ws.cell(3, c).value for c in range(1, 12)] == ['日期', '业务类型', '客户名称', '供应商/生产厂商', '费用明细', '利润表科目',
                                                          '收入账户', '支出账户', '收入金额', '支出金额', '摘要']
    cash = []
    for r in range(4, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, 12)]
        if day(v[0]) is None:
            continue
        cash.append(dict(i=r, date=day(v[0]), type=txt(v[1]), cus=txt(v[2]), sup=txt(v[3]), fee=txt(v[4]), pl=txt(v[5]),
                         ga=txt(v[6]), ha=txt(v[7]), inc=num(v[8]), out=num(v[9]), memo=txt(v[10])))
    out['cash'] = cash
    ws = wb['原材料采购']
    assert [ws.cell(3, c).value for c in range(1, 7)] == ['采购日期', '原材料供应商', '对应生产厂商', '采购金额', '用途/摘要', '备注']
    buys = []
    for r in range(4, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, 7)]
        if all(x in (None, '') for x in v):
            continue
        buys.append(dict(i=r, date=day(v[0]), sup=txt(v[1]), mfr=txt(v[2]), amt=num(v[3]), memo=txt(v[4]), note=txt(v[5])))
    out['buys'] = buys
    ws = wb['客户直付厂家']
    direct = []
    for r in range(4, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, 7)]
        if day(v[0]) is None:
            continue
        direct.append(dict(i=r, date=day(v[0]), cus=txt(v[1]), mfr=txt(v[2]), amt=num(v[3]), basis=txt(v[4]), note=txt(v[5])))
    out['direct'] = direct
    ws = wb['基础资料']
    out['customers'] = [txt(ws.cell(r, 1).value) for r in range(5, ws.max_row + 1) if txt(ws.cell(r, 1).value)]
    out['suppliers'] = [txt(ws.cell(r, 5).value) for r in range(5, ws.max_row + 1) if txt(ws.cell(r, 5).value)]
    out['accounts'] = [(txt(ws.cell(r, 7).value), num(ws.cell(r, 8).value)) for r in range(5, ws.max_row + 1) if txt(ws.cell(r, 7).value)]
    ws = wb['报表设置']
    out['base_day'] = day(ws['B4'].value)
    return out


def read_jinding(path):
    """全年对账明细: one block per month (title 「牛商汇2026.N月份应收款明细表」): product lines (品名, 数量, 配方价, 金额) until
    小计 / 合计, then 杂项 lines until 应收合计 (E = 应收合计, G = 应收余额); F/G on the right: 上月欠款 and the money 金鼎 got."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    ws = wb['全年对账明细']
    months, cur, part = {}, None, None
    for r in range(1, ws.max_row + 1):
        a, b, c, d_, e, f, g = (ws.cell(r, k).value for k in range(1, 8))
        if isinstance(b, str) and '月份应收款明细表' in b:
            m = int(re.search(r'2026\.(\d+)月', b).group(1))
            cur = months[m] = dict(lines=[], misc=[], pays=[], open=None, total=None, close=None, row=r)
            part = 'lines'
            continue
        if cur is None:
            continue
        if isinstance(f, str) and f.strip() and isinstance(g, (int, float)):
            if f.strip() == '上月欠款':
                cur['open'] = g
            elif f.strip() not in ('当月欠款',):
                cur['pays'].append((f.strip(), g, r))
        if txt(b) == '应收合计':
            cur['total'], cur['close'] = e, g
            cur['end_row'] = r
            continue
        if part == 'lines':
            if txt(b) in ('小计', '合计') or (b is None and isinstance(c, (int, float)) and isinstance(e, (int, float)) and e > 0):
                part = 'misc'
                continue
            if isinstance(b, str) and b.strip() not in ('品名',) and isinstance(c, (int, float)) and isinstance(e, (int, float)):
                cur['lines'].append((b.strip(), float(c), float(d_), float(e), r))
        elif part == 'misc':
            if txt(b) in ('合计', '小计'):
                continue
            if txt(b) == '杂项小计':
                cur['misc_total'] = e
                continue
            if isinstance(b, str) and b.strip():
                cur['misc'].append((b.strip(), float(e) if isinstance(e, (int, float)) else None, r))
    # the statement's own check: 上月欠款 + 应收合计 − 汇款 = 应收余额
    for m, x in months.items():
        lines = sum(t[3] for t in x['lines'])
        misc = sum(t[1] or 0 for t in x['misc'])
        assert abs(lines + misc - x['total']) < 0.01, (m, lines, misc, x['total'])
        assert abs(x['open'] + x['total'] - sum(p[1] for p in x['pays']) - x['close']) < 0.01, m
    for m in range(2, 9):
        assert abs(months[m]['open'] - months[m - 1]['close']) < 0.01, m
    return months


# ============================================================================ names
# customers: the names in the three files -> one name each (her own list's spelling when she has one)
CUS = {
    '沙土门店新客户': '沙土门店', '沙土': '沙土门店', '沙土客户': '沙土门店',
    '沙土小经销商': '沙土经销商',
    '鸭溪': '鸭溪门店',
    '大方牛悦悦': '大方客户', '大方徐总': '大方客户', '贵州牛悦悦牧业发展有限公司': '大方客户',
    '重庆刘总': '重庆刘鹭', '重庆': '重庆刘鹭', '重庆市融达牧业有限公司': '重庆刘鹭', '重庆融达': '重庆刘鹭',
    '镇远县陈总': '镇远陈总',
    '镇远县小陈总': '镇远陈凯祥', '镇远陈凯强': '镇远陈凯祥', '陈凯祥': '镇远陈凯祥', '镇远县陈凯祥': '镇远陈凯祥',
    '镇远县成总': '镇远成文升',
    '思南县罗恒福': '思南罗恒福', '思南县罗总': '思南罗恒福', '思南县罗福': '思南罗恒福',
    '黔西': '黔西赵总',
    '凤岗陈总': '陈总（凤岗）',
    '金沙廖华江牧场': '高平廖华江',
    '贵州聚希源农业有限公司（镇远李总）': '贵州聚希源农业有限公司',
}
WEAK = {'金沙', '门店'}          # place names in the pick-up log: can be any customer from there
CUS_INFO = {  # 往来单位: 全称, 备注
    '沙土门店': (None, '原表也写：沙土客户（1/1 收款 11,900＝沙土门店 1/1 那三吨）、沙土门店新客户、沙土'),
    '沙土经销商': (None, '拉货统计表写「沙土小经销商」'),
    '鸭溪门店': (None, '拉货统计表也写「鸭溪」'),
    '大方客户': ('贵州牛悦悦牧业发展有限公司', '原表也写：贵州牛悦悦牧业发展有限公司、大方牛悦悦、大方徐总（2/6 收款备注写大方客户自己打款金鼎 2,950，'
                '客户直付厂家表记的是牛悦悦；2/11 路亮付金鼎「大方徐总饲料款」、2/25 大方客户直付 4,000「三方对冲」）。是不是同一家请确认'),
    '重庆刘鹭': ('重庆市融达牧业有限公司', '原表也写：重庆刘总、重庆、重庆市融达牧业有限公司（金鼎账单「重庆融达」汇入）'),
    '镇远陈总': (None, '大陈总；拉货统计表写「镇远县陈总」'),
    '镇远陈凯祥': (None, '小陈总。原表也写：镇远陈凯强、陈凯祥、镇远县陈凯祥、镇远县小陈总（9/9 收款「7月25号和8月20日」33,050＝7/25 镇远陈凯祥'
                  ' 12,450＋8/15 镇远县小陈总 20,600）。名字是凯祥还是凯强请确认'),
    '镇远成文升': (None, '拉货统计表写「镇远县成总」（8/5 那 7 吨 28,700，10/27 收 28,000）'),
    '思南罗恒福': (None, '拉货统计表也写：思南县罗恒福、思南县罗总、思南县罗福'),
    '黔西赵总': (None, '拉货统计表也写「黔西」'),
    '陈总（凤岗）': (None, '拉货统计表写「凤岗陈总」'),
    '高平廖华江': (None, '销售发出 3/13 写「金沙廖华江牧场」'),
    '贵州聚希源农业有限公司': (None, '镇远李总'),
    '郑州市金水区牛商汇': (None, '拉货统计表 2/12 C30 2 吨（没有单价）；跟供应商「郑州牛商汇」是不是同一家请确认'),
    '小牛场': (None, '拉货统计表 8/25 C30 2 吨'),
    '纳雍牟麟含': (None, '金鼎 5 月账单：直接汇给金鼎 12,450（订货台账还没有他的订单）'),
    '万丰谷': (None, '金鼎 5 月账单：直接汇给金鼎 15,300（订货台账还没有他的订单）'),
    UNKNOWN: (None, '拉货统计表没写客户的订单、资金流水没写客户的收款先记这里：查到是谁就把那一行的客户改过来（单价也要补）'),
}


def cus_of(name):
    n = txt(name)
    return CUS.get(n, n)


# product families (配方价 averages per family per month) and the product each family / text maps to
FAMILY_OF_PRODUCT = {
    'A30 雪花母牛30%浓缩料': 'A30', 'A30（公司预混料）': 'A30',
    'A50 雪花母牛50%浓缩料': 'A50', 'A50（公司预混料）': 'A50',
    'C30 肉牛育肥30%浓缩料': 'C30', 'C30 通用型': 'C30', 'C30（公司配方）': 'C30',
    '30%肉牛前期浓料': 'C30前',
    'TH30': 'TH30',
    '育肥牛精补料': '精补', '育肥牛精补料（定制）': '精补', '育肥母牛精补料': '精补', '犊牛精补料': '精补', '小公牛精补料': '精补',
    '育肥牛精补料（公司预混料）': '精补',
}
BASE = {'A30': 'A30 雪花母牛30%浓缩料', 'A50': 'A50 雪花母牛50%浓缩料', 'C30': 'C30 肉牛育肥30%浓缩料', 'C30前': '30%肉牛前期浓料',
        'TH30': 'TH30', '精补': '育肥牛精补料'}
# 金鼎's 品名 -> product
JD_PRODUCT = {
    '30%雪花牛浓前期': 'A30 雪花母牛30%浓缩料', '30%雪花牛浓': 'A30 雪花母牛30%浓缩料',
    '50%雪花牛浓后期': 'A50 雪花母牛50%浓缩料', '50%雪花牛浓': 'A50 雪花母牛50%浓缩料',
    '30%雪花牛浓前期（公司预混料）': 'A30（公司预混料）', '30%雪花牛浓公司预混料': 'A30（公司预混料）',
    '50%雪花牛浓后期（公司预混料）': 'A50（公司预混料）', '50%雪花牛浓公司预混料': 'A50（公司预混料）',
    '30%肉牛后期浓料': 'C30 肉牛育肥30%浓缩料', '30%育肥牛后期浓': 'C30 肉牛育肥30%浓缩料', '30%育肥后期浓': 'C30 肉牛育肥30%浓缩料',
    '3%育肥后期浓': 'C30 肉牛育肥30%浓缩料', '30%育肥后期浓（公司配方）': 'C30（公司配方）', 'C30(通用型）': 'C30 通用型',
    '30%肉牛前期浓料': '30%肉牛前期浓料', 'TH30': 'TH30',
    '育肥牛料精补': '育肥牛精补料', '育肥牛精补料': '育肥牛精补料', '育肥牛料精补公司预混料': '育肥牛精补料（公司预混料）',
    '育肥牛精补料（定制）': '育肥牛精补料（定制）', '育肥牛精补料（老片母牛定制）': '育肥母牛精补料', '小公牛精补料': '小公牛精补料',
    '前期精补料（定制）': '育肥牛精补料（定制）', '中期精补料（定制）': '育肥牛精补料（定制）', '后期精补料（定制）': '育肥牛精补料（定制）',
}
# products added to the preset list (金鼎 bills them under their own names)
NEW_PRODUCTS = [  # name, 厂商品名, 类别, 单位, 默认售价, 生产厂商, 备注
    ('C30（公司配方）', '30%育肥后期浓（公司配方）', '饲料', '吨', 3850, '金鼎', '金鼎 3 月账单有这个品名'),
    ('育肥牛精补料（公司预混料）', '育肥牛料精补公司预混料', '饲料', '吨', None, '金鼎', '金鼎 1 月账单有这个品名'),
    ('育肥母牛精补料', '育肥牛精补料（老片母牛定制）', '饲料', '吨', 3280, '金鼎', '重庆刘鹭（融达）的老片母牛定制料；拉货统计表写「育肥母牛精补料」'),
    ('外拉料换包', None, '其他', '吨', None, None, '外面拉来的料在金鼎换包（不是金鼎生产的；金鼎按杂项收换包费）'),
]
FEED = ('A30', 'A50', 'C30', 'C30前', 'TH30', '精补')
JD_FAMILY = {k: FAMILY_OF_PRODUCT[v] for k, v in JD_PRODUCT.items()}


def tonnage(orders, J):
    """tons per month and family: ours (订货台账, from 开账) and 金鼎's statement"""
    ours, theirs = defaultdict(float), defaultdict(float)
    for o in orders:
        if o['date'] >= OPEN and o['fam'] in FEED:
            ours[(o['date'].month, o['fam'])] += o['qty']
    for m, x in J.items():
        for name, q, p, a, r in x['lines']:
            theirs[(m, JD_FAMILY[name])] += q
    return ours, theirs


def family_of_text(t, price=None):
    """product family from the text in the pick-up log / her 销售发出 ('' = can't tell)"""
    t = txt(t)
    if re.search('克酸', t):
        return '克酸'
    if re.search('胃肠康|肠胃康', t):
        return '胃肠康'
    if 'TH30' in t:
        return 'TH30'
    if '换包' in t or '翻包' in t:
        return '换包'
    if re.search(r'C30|30%肉牛|30%育肥', t):
        return 'C30'
    if re.search('精补|犊牛料|定制', t):
        return '精补'
    if re.search(r'公牛|肉牛|育肥', t):
        return 'C30前' if re.search('公牛前期', t) else 'C30'
    if re.search(r'A50|50%|百分之50|%50', t):
        return 'A50'
    if re.search(r'A30|30%|百分之30|%30', t):
        return 'A30'
    return ''


def product_of(fam, t, unit='', price=None):
    t = txt(t)
    if fam == '克酸':
        return '克酸（袋）' if (unit in ('袋', '包') or re.search('包|袋|H1', t) or (price and price <= 100)) else '克酸'
    if fam == '胃肠康':
        return '胃肠康'
    if fam == '换包':
        return '外拉料换包'
    if fam == '运费':
        return '运费（向客户收）'
    if fam == '精补':
        if '犊牛' in t or '精补粉' in t:
            return '犊牛精补料'
        if '小公牛' in t:
            return '小公牛精补料'
        if '母牛' in t:
            return '育肥母牛精补料'
        if '定制' in t or '中期' in t:
            return '育肥牛精补料（定制）'
        return '育肥牛精补料'
    return BASE.get(fam, '')


# ============================================================================ 订货台账
# fixes to single rows (row numbers of her 销售发出 / the pick-up log); every one says why in 备注
S_FIX = {
    4: dict(date=D(2025, 12, 31), why='原表记 2026-01-01；金鼎把这 2 吨算在 2025 年 12 月（客户直付 8,300 在金鼎 12 月账单），开账时金鼎的余额'
                                       '已经有了，日期改成 2025-12-31，不重复算'),
    14: dict(drop='跟第 25 行是同一吨（第 14 行只有品名，第 25 行只有数量、单价），合成一行'),
    25: dict(prod='肉牛精补料', why='品名取销售发出第 14 行「肉牛精补料」（2/6 收款备注：一吨精补料大方客户自己打款金鼎 2,950）'),
    28: dict(qty=1, price=3850, why='原表数量 4、单价 3980（跟下一行犊牛料一样）、金额 3850：按金额当成 1 吨×3850，请确认'),
    40: dict(drop='跟第 36 行（4/20 沙土门店 C30 1 吨 3850）一样，当成重复（4/21 只收了一笔 7,900）'),
    41: dict(drop='跟第 37 行（4/20 沙土门店 A30 1 吨 4050）一样，当成重复'),
    47: dict(why='拉货统计表、金鼎 5 月账单都没有这 3 吨；跟 3/13「金沙廖华江牧场 雪花公牛C30 3×4050」一样，可能重复（廖华江两笔都还没收款），请确认'),
    57: dict(qty=5, price=4150, why='原表没写数量、单价：金额 20,750＝5 吨×4150（5/15 收 22,670＝20,750＋胃肠康 1,920）'),
    53: dict(drop='跟第 38 行（4/20 镇远陈总 A50 3 吨 12,300）一样，当成重复（4/20 只收了一笔 12,300）'),
    54: dict(drop='跟第 39 行（4/20 镇远陈总 胃肠康 2×480）一样，当成重复'),
}
S_SPLIT = {  # her row -> several rows (product text, 数量): the pick-up log shows what the 4 吨 were
    15: [('A30', 3), ('A50', 1)],
}
L_FIX = {
    10: dict(why='金鼎 1 月杂项「1月外拉育肥牛料75件翻包 75」：外面拉来的料在金鼎换包，不是金鼎生产的（1/5 资金流水「6吨海大精补料换包费用900」）'),
    27: dict(why='拉货表这一行没写日期，按上一行（3/17）'),
    59: dict(price=3580, why='单价按 5/11 收款「10吨饲料款」35,800'),
    61: dict(price='', why='拉货表写李忠元，但 7/4 收款备注「应收12150，减之前多打的2970」没有这一吨：单价先空着（不算钱），请确认'),
    62: dict(price='', why='拉货表写李忠元，但 7/4 收款备注「应收12150」没有这一吨：单价先空着（不算钱），请确认'),
    73: dict(cus='温邦进', why='6/4 销售发出三行没写客户（A30 4,050、A30 4,050、C30 3,850），当天收 11,950（也没写客户）；拉货表 6/4 温邦进 A30 2 吨 8,100、'
                             'C30 1 吨 3,850（没写客户）：当成温邦进的一单（他常常 A30、C30 一起买），请确认'),
    69: dict(prod='育肥母牛精补料', why='拉货表没写产品，按单价 3280 当成重庆刘鹭（融达）的育肥母牛精补料'),
    74: dict(prod='A30', why='拉货表写「雪花母牛」没写 A30 还是 A50：金鼎 6 月账单 30%雪花牛浓前期 8 吨，拉货表写明 A30 的只有 4 吨，按 A30 记'),
    80: dict(prod='A50', why='拉货表没写产品（8 吨）：金鼎 6 月账单 50%雪花牛浓后期 22 吨，拉货表写明 A50 的只有 10 吨，按 A50 记'),
    108: dict(cus='鸭溪门店', why='拉货表写「小牛场」（收款日期 9/1）；9/1 资金流水收鸭溪门店 7,700，就是这 2 吨的钱，记在鸭溪门店'),
}
DUP_L = {  # pick-up rows written twice (planned, then the real one): only the later one is kept
    93: (101, '7/15「黔西 A50 6 吨 24,600」跟 7/25「黔西赵总 A50 6 吨 24,600」当成同一批（金鼎 7 月账单 50%雪花牛浓后期只有 9 吨）'),
    97: (102, '7/24「大方客户 50%雪花母牛 1 吨 4,100」跟 7/25 那行当成同一批（金鼎 7 月 A50 只有 9 吨）'),
    94: (100, '7/16「30%雪花母牛浓缩料 3 吨」（没写客户）跟 7/25「镇远陈凯祥 3 吨」当成同一批（金鼎 7 月 30%雪花牛浓前期只有 9 吨）'),
    96: (100, '7/23「30%雪花母牛浓缩料 3 吨」（没写客户）跟 7/25「镇远陈凯祥 3 吨」当成同一批（金鼎 7 月 30%雪花牛浓前期只有 9 吨）'),
    111: (114, '9/11「思南县罗总 C30 3 吨」（没有单价）跟 9/17「思南县罗福 C30 3 吨 9,960」当成同一批（9/17 备注「只发60包」）；'
               '如果是两批，在订货台账加一行'),
}
PAIR = {  # pick-up row -> her 销售发出 row(s), decided by hand (the automatic match can't see these)
    15: ([5], '日期差五周（拉货表 1/8、销售发出 2/15），按品种、数量对上，请确认'),
    21: ([16], '拉货表写「郑州市金水区牛商汇」，销售发出、2/16 收款 7,700 都是沙土门店；金鼎 2 月账单 C30 只有 2 吨'),
    56: ([57, 60], '拉货表 5/5「镇远县陈总 A30 6 吨」，销售发出分成镇远陈凯强 5 吨、镇远成文升 1 吨'),
    57: ([59], '拉货表写「镇远县陈总」，销售发出是镇远成文升'),
    58: ([58], '拉货表写「镇远县陈总 胃肠康 4×320」，销售发出是镇远陈凯强 4×480'),
    66: ([63], '销售发出只写「2*3450」，拉货表是 TH30 2 吨'),
    68: ([65], '销售发出写「A30饲料1吨X3900」，拉货表是 A50 1 吨'),
    70: ([66, 67], '6/4 销售发出两行 A30 各 1 吨（没写客户）＝拉货表 6/4 温邦进 A30 2 吨；当天收 11,950 没写客户，当成温邦进的一单，请确认'),
    73: ([68], '销售发出 6/4 C30 1 吨 3,850（没写客户）'),
    77: ([76], '拉货表 6/9 克酸 1 吨 2,400（没写客户），销售发出 6/29 重庆刘鹭 克酸 1 吨 2,400'),
}


def her_orders(sales):
    out = []
    for s in sales:
        fx = S_FIX.get(s['i'], {})
        if 'drop' in fx:
            continue
        s = dict(s, notes=[])
        for k in ('date', 'prod', 'qty', 'price'):
            if k in fx:
                s[k] = fx[k]
        if 'why' in fx:
            s['notes'].append(fx['why'])
        q, p, a = s['qty'], s['price'], s['amt']
        if q and p and a and abs(q * p - a) > 0.5 and abs(a / p - round(a / p)) < 1e-9 and 'qty' not in fx:
            s['notes'].append(f'原表数量 {q:g}，按金额 {a:,.0f}÷单价 {p:,.0f}＝{a / p:g}')
            s['qty'] = q = a / p
        if s['freight']:     # goods + 运费 on one row: two rows
            goods = round(q * p, 2)
            assert abs(goods + s['freight'] - a) < 0.01, s
            out.append(dict(s, amt=goods, freight=None))
            out.append(dict(s, prod='运费', qty=1, price=s['freight'], amt=s['freight'], freight=None, fam='运费',
                            notes=[f'原表同一行的运费 {s["freight"]:,.0f}'], is_freight=True))
            continue
        if s['i'] in S_SPLIT:
            for t, qq in S_SPLIT[s['i']]:
                out.append(dict(s, prod=t, qty=qq, price=None, amt=None,
                                notes=[f'原表「{s["prod"]}」{s["qty"]:g} 吨（没有单价），拉货统计表 2/11 是 A30 3 吨＋A50 1 吨']))
            continue
        out.append(s)
    for s in out:
        if 'fam' not in s:
            s['fam'] = family_of_text(s['prod'], s['price'])
        s['product'] = product_of(s['fam'], s['prod'], price=s['price'])
    return out


def lahuo_orders(rows):
    out = []
    for x in rows:
        fx = L_FIX.get(x['i'], {})
        x = dict(x, notes=[], raw=x['prod'])
        for k in ('prod', 'price', 'cus'):
            if k in fx:
                x[k] = fx[k]
        if 'why' in fx:
            x['notes'].append(fx['why'])
        if x['i'] in DUP_L:
            x['dup_of'], why = DUP_L[x['i']]
            x['notes'].append(why)
        x['fam'] = family_of_text(x['prod'], x['price'])
        x['product'] = product_of(x['fam'], x['prod'], x['unit'], x['price'] or None)
        out.append(x)
    return out


def match(L, S, forced):
    """pairs {pick-up row number: index in S}: same product (feed: same family), same 数量 (商品: or the same money), dates
    within 16 days, customers the same (or one of them blank / a place name); best score first. Rows before 开账 and the
    hand-made pairs are left out."""
    taken = {k for ks in forced.values() for k in ks}
    cand = []
    for a in L:
        if a.get('dup_of') or not a['fam'] or a['date'] < OPEN or a['i'] in forced:
            continue
        for k, b in enumerate(S):
            if k in taken or b['fam'] != a['fam'] or b.get('is_freight') or b['date'] < OPEN:
                continue
            if a['fam'] in ('克酸', '胃肠康') and a['product'] != b['product']:
                continue
            same_q = a['qty'] is not None and b['qty'] is not None and abs(a['qty'] - b['qty']) < 1e-9
            same_amt = a['amt'] and b['amt'] and abs(a['amt'] - b['amt']) < 0.01
            if not same_q and not (a['fam'] in ('克酸', '胃肠康') and same_amt):
                continue
            days = abs((a['date'] - b['date']).days)
            if days > 16:
                continue
            ca, cb = cus_of(a['cus']), cus_of(b['cus'])
            if ca and cb and ca != cb and a['cus'] not in WEAK:
                continue
            score = 10 - 0.3 * days
            score += 5 if (ca and ca == cb) else (-2 if not (ca and cb) else 0)
            if a['price'] and b['price']:
                score += 3 if abs(a['price'] - b['price']) < 0.01 else -4
            cand.append((score, days, a['i'], k))
    cand.sort(key=lambda t: (-t[0], t[1], t[2], t[3]))
    used_a, used_b, pairs = set(), set(), {}
    for score, _, ia, k in cand:
        if ia in used_a or k in used_b:
            continue
        used_a.add(ia)
        used_b.add(k)
        pairs[ia] = k
    return pairs


def build_orders(L_rows, sales):
    """the 订货台账 rows, in date order: dict(date, cus, prod, qty, price, amt, pick, notes, fam, src) — price None = 产品默认
    售价 (the formula stays), '' = no price (the cell is left empty: 金额 0); amt None = 数量×单价 (the formula stays)"""
    L = lahuo_orders(L_rows)
    S = her_orders(sales)
    s_index = defaultdict(list)
    for k, b in enumerate(S):
        s_index[b['i']].append(k)
    forced = {}
    for li, (rows, why) in PAIR.items():
        ks = [k for r in rows for k in s_index[r] if not S[k].get('is_freight')]
        assert len(ks) == len(rows), (li, rows, ks)
        forced[li] = ks
    pairs = match(L, S, forced)
    used = set(pairs.values()) | {k for ks in forced.values() for k in ks}
    by_i = {a['i']: a for a in L}
    for a in L:
        if a.get('dup_of'):
            by_i[a['dup_of']]['notes'].append(f'拉货表第 {a["i"]} 行（{a["date"]:%m/%d} {a["cus"] or "没写客户"} {a["raw"]} '
                                              f'{a["qty"]:g} 吨）当成同一批，没另外记')
    out = []
    for a in L:
        if a.get('dup_of'):
            continue
        if a['i'] in forced:
            ks = forced[a['i']]
            why = PAIR[a['i']][1]
            rest = a['qty']
            for n, k in enumerate(ks):
                b = S[k]
                qty = b['qty'] if len(ks) > 1 else a['qty']
                rest -= qty
                out.append(row_of(a, b, qty, [why] if n == 0 else []))
            assert abs(rest) < 1e-9, a
            continue
        b = S[pairs[a['i']]] if a['i'] in pairs else None
        out.append(row_of(a, b, a['qty'], []))
    for k, b in enumerate(S):
        if k not in used:
            out.append(row_of(None, b, b['qty'], []))
    out.sort(key=lambda o: (o['date'], o['src_key']))
    return L, S, out


def row_of(a, b, qty, extra):
    """one 订货台账 row from a pick-up row a and / or her 销售发出 row b"""
    notes = []
    if a and b:
        src = 'LS'
        notes.append(f'拉货表第 {a["i"]} 行＋销售发出第 {b["i"]} 行')
    elif a:
        src = 'L'
        notes.append(f'拉货表第 {a["i"]} 行' + ('（销售发出没有）' if a['date'] >= OPEN and a['date'] <= D(2026, 7, 9) else ''))
    else:
        src = 'S'
        notes.append(f'销售发出第 {b["i"]} 行（拉货统计表没有这一笔）')
    notes += extra
    if a:
        notes += a['notes']
    if b:
        notes += b['notes']
    fam = (a or b)['fam']
    text = ' '.join(x['prod'] for x in (a, b) if x)
    product = (a or b)['product'] if fam in ('克酸', '胃肠康', '运费') else product_of(fam, text, (a or {}).get('unit', ''))
    if not product and b:
        product = b['product']
    cus = cus_of(b['cus']) if b and b['cus'] else (cus_of(a['cus']) if a and a['cus'] and a['cus'] not in WEAK else '')
    if a and a.get('cus') and 'cus' in L_FIX.get(a['i'], {}):
        cus = a['cus']
    raw_names = [x['cus'] for x in (a, b) if x and x['cus']]
    if raw_names and any(n != cus for n in raw_names):
        notes.append('原表客户写「' + '」「'.join(dict.fromkeys(raw_names)) + '」')
    raw_prod = [x['raw' if x is a else 'prod'] for x in (a, b) if x]
    if raw_prod:
        notes.append('原表品名「' + '」「'.join(dict.fromkeys(p for p in raw_prod if p)) + '」')
    if a and a.get('unit'):
        notes.append(f'拉货表数量写「{a["q_raw"]}」')
    known = bool(cus)
    cus = cus or UNKNOWN
    # price / amount: her 销售发出 first, then the pick-up log, then the product's 默认售价 (known customers only)
    price, amt = None, None
    if b and (b['price'] or b['amt']):
        price = b['price']
        amt = b['amt'] if (b['amt'] and qty == b['qty']) else None
        if price is None and amt and qty:
            price = round(amt / qty, 2)
        if b['qty'] and qty != b['qty'] and b['amt'] and a and a['qty'] == qty and abs((a['amt'] or 0) - b['amt']) < 0.01:
            price = a['price'] or round(b['amt'] / qty, 2)        # 商品 matched on the money: the pick-up log's 数量、单价
            notes.append(f'销售发出写「{b["qty"]:g}×{b["price"]:g}」')
        if a and a['price'] and price and abs(a['price'] - price) > 0.01:
            notes.append(f'拉货表单价 {a["price"]:g}')
    elif a and a['price'] not in (None, ''):
        price = a['price']
        if a['amt'] and qty == a['qty'] and abs(a['amt'] - a['price'] * a['qty']) > 0.005:
            amt = a['amt']
    elif a and a['price'] == '':
        price = ''
    elif not known:
        price = ''
    else:
        notes.append('原表没有单价，按产品默认售价')
    if a and a['amt'] == 15 and not a['price']:
        notes.append('拉货表金额栏写 15（不知道是什么钱，没算）')
    if amt is not None and price not in (None, '') and qty and abs(round(qty * price, 2) - amt) < 0.005:
        amt = None        # same as 数量×单价: keep the formula
    pick = a['pick'] if a else None
    date = a['date'] if a else b['date']
    if a and b and b['date'] != a['date']:
        notes.append(f'销售发出日期 {b["date"]:%m/%d}')
    if a and a.get('recv_amt'):
        notes.append(f'拉货表记收款 {a["recv_amt"]:,.0f}' + (f'（{a["recv"]:%m/%d}）' if isinstance(a['recv'], dt.date) else ''))
    if a and a['note']:
        notes.append(f'拉货表备注「{a["note"]}」')
    biz = a['note'] if a and a['note'] and cus_of(a['note']) != cus else ''      # 拉货表的备注 stays in 备注 (结算单上会印)
    return dict(date=date, cus=cus, prod=product, qty=qty, price=price, amt=amt, pick=pick, fam=fam, src=src, biz=biz,
                notes=list(dict.fromkeys(notes)), src_key=(a['i'] if a else 500 + b['i']), a=a, b=b)


def show_orders(orders):
    m0 = None
    for o in orders:
        m = o['date'].strftime('%Y-%m')
        if m != m0:
            print('=' * 30, m)
            m0 = m
        pr = '默认' if o['price'] is None else ('空' if o['price'] == '' else f'{o["price"]:g}')
        am = '' if o['amt'] is None else f'{o["amt"]:,.2f}'
        print(f'{o["src"]:2s} {o["date"]:%m-%d} {o["cus"][:8]:8s} {o["prod"][:12]:12s} {o["qty"] or 0:5g} {pr:>6s} {am:>10s} '
              f'{(o["pick"] or ""):} | {"；".join(o["notes"])[:150]}')


# ============================================================================ 资金台帐
JD_FULL = '遵义市金鼎农业科技有限公司'
PERSONS = ('温邦毅', '路亮')
SUP_NAME = {'（嘉能健）': '嘉能健', JD_FULL: '金鼎'}
CASH_FIX = {  # her 资金流水 row: (text it must contain, what to do) — every one is written into 备注
    18: ('膨化尿素', dict(acct='温邦毅', cat='原料采购（现付）', why='原表收入账户写温邦毅、支出 4,200（原表没算进温邦毅的余额）：按温邦毅付的记')),
    25: ('大豆皮', dict(cat='付厂商货款', unit='金鼎', why='金鼎 1 月账单「转账转抵货款 15000」（12 月账单写「大豆皮打款 15000」）：金鼎当成我们付的货款')),
    34: ('袋子印刷', dict(cat='包装袋标签', why='跟第 37 行摘要一样（10,479、20,479 两笔），是不是重复请确认')),
    36: ('沙土门店销售', dict(acct='温邦毅', cat='内部转账', inc=10000, out=None, peer='',
                            why='原表内部调拨只有收入账户温邦毅 10,000（摘要写沙土门店销售1吨C30浓缩料3850），不知道从哪个账户转来，先算待查')),
    37: ('袋子印刷', dict(cat='包装袋标签', why='跟第 34 行摘要一样，是不是重复请确认')),
    38: ('', dict(skip='只有日期和账户（温邦毅），没有金额')),
    42: ('换包费用', dict(acct='平安银行', cat='其他收入', inc=900, out=None, peer='',
                        why='原表记内部调拨（只有平安银行支出 900，校验「调拨收支不相等」）：按摘要是温邦毅收到的换包费转进平安银行，记成平安银行收入')),
    44: ('支付金鼎', dict(acct='温邦毅', cat='付厂商货款', unit='金鼎', why='原表没写业务类型、收入账户写温邦毅：按摘要是温邦毅的钱付给金鼎（金鼎 1 月「本月汇款 8950」＝6000＋大方客户直付 2950）')),
    45: ('饲料款', dict(cat='付厂商货款', unit='金鼎', why='原表业务类型写「10%脲酶抑制剂」，摘要是付金鼎饲料款（原材料采购表 2/6 记 13,750「5吨玉米糖渣」，当成同一笔）')),
    68: ('路亮报销', dict(acct='路亮', why='原表没写账户：路亮自己垫付的，记在路亮')),
    82: ('DDGS', dict(skip='金鼎替我们付的（支出账户写「金鼎」）：记在【厂商杂项】')),
    99: ('海大犊牛料款', dict(cat='原料采购（现付）', why='原表费用明细「工资」，摘要是付陈永超海大犊牛料款，按采购记')),
    100: ('垫付', dict(cat='销售运费', unit='思南吴总', why='原表「垫付」：替思南吴总付的克酸运费，订货台账已经向他收运费 4,000')),
    101: ('联合采购DDGS', dict(cat='原料采购（现付）', unit='', why='我们出的那部分（金鼎付 50,000），不是付给金鼎的货款（金鼎 5 月账单没有这笔）')),
    107: ('投资款', dict(unit='温邦毅')),
    109: ('差旅费', dict(split=[(636, '原料运费装卸', '脂肪粉运费560＋快递费76'), (2551, '差旅费', '差旅费2551')],
                         why='原表一行 3,187（脂肪粉运费560＋快递费76＋差旅费2551），拆两行')),
    122: ('', dict(unit='陈总（凤岗）', why='原表没写客户：5/21 陈总（凤岗）TH30 2 吨正好 6,900')),
    125: ('路亮报销', dict(acct='路亮', why='原表没写账户：路亮自己垫付的，记在路亮（6/15 温邦毅转给路亮 2,410）')),
    130: ('', dict(unit='温邦进', why='原表没写客户：6/4 那三笔没写客户的销售（4,050＋4,050＋3,850）正好 11,950，拉货表 6/4 是温邦进的，请确认')),
    134: ('', dict(cat='内部转账', acct='温邦毅', peer='路亮', out=2410, inc=None,
                   why='原表运营费用、收入账户路亮、支出账户温邦毅各 2,410：温邦毅还路亮 5/22 垫付的费用，记成内部转账（费用在 5/22 记过了）')),
    136: ('', dict(cat='股东取款', why='原表业务类型「股东投入」、收入支出账户都是温邦毅、只有支出 10,000：温邦毅账户少了 10,000，先记股东取款，请确认')),
    145: ('毅辰农牧支付13300', dict(cat='付厂商货款', unit='',
                                  why='原表没写付给谁：金鼎 7 月账单收到 81,300，资金流水 7 月付金鼎 68,000，差 13,300，可能是这笔的一半；先算待查，请确认')),
    156: ('路亮报销', dict(acct='路亮', why='原表没写账户：路亮自己垫付的，记在路亮（7/29 温邦毅转给路亮 1,549）')),
    162: ('', dict(cat='内部转账', peer='路亮',
                   why='原表运营费用 1,549：跟 7/24 路亮报销 1,549 一样，当成温邦毅还给路亮（费用在 7/24 记过了），请确认')),
    168: ('', dict(why='原表业务类型「客户回款7月25号和8月20日」：7/25 镇远陈凯祥 12,450＋8/15 镇远县小陈总 20,600')),
}


def expense_cat(memo, fee, typ, sup=''):
    m = memo
    if re.search('差旅|到江西', m):
        return '差旅费'
    if re.search('换胎|违章|油费|过路|修车', m):
        return '车辆费用'
    if re.search('香烟|招待', m):
        return '业务招待'
    if re.search('标签|袋子|编织袋|制版|印刷', m):
        return '包装袋标签'
    if re.search('运费|过磅|物流|找车|快递', m):
        raw = re.search('原料|原材料|脂肪|DDGS|尿素|克酸|预混料|玉米|厂家|饲料厂|香味', m) or (sup and sup != JD_FULL)
        return '原料运费装卸' if raw else '销售运费'
    if re.search('打码机|办公', m):
        return '办公费'
    if re.search('采购|香味剂|抑制剂|脲酶', m + typ):
        return '原料采购（现付）'
    if typ in ('原材料采购付款', '生产厂商付款', '退款') or fee == '成本':
        return '原料采购（现付）'
    return {'工资': '工资', '办公费': '办公费', '物流费': '销售运费', '报销费用': '其他费用'}.get(fee, '其他费用')


def cash(rows):
    """her 资金流水 -> 资金台帐 rows (in date order) and the rows that go to 厂商杂项"""
    out, misc, skipped = [], [], []
    for x in rows:
        i = x['i']
        must, fx = CASH_FIX.get(i, ('', {}))
        assert must in x['memo'] + x['type'], (i, must, x['memo'])
        notes = [f'资金流水第 {i} 行']
        if 'why' in fx:
            notes.append(fx['why'])
        if 'skip' in fx:
            skipped.append((i, fx['skip']))
            if i == 82:
                misc.append(dict(date=x['date'], mfr='金鼎', item=f'替我们付{x["sup"]}{x["memo"]}', amt=x['out'],
                                 note='金鼎替我们付的（金鼎账单没有这一笔）',
                                 trace=f'资金流水第 {i} 行：支出账户写「金鼎」＝金鼎替我们付的，算欠金鼎的；金鼎 4、5 月账单没有这一笔，请跟金鼎核对'))
            continue
        t = x['type']
        r = dict(date=x['date'], acct='', cat='', unit='', memo=x['memo'], inc=None, out=None, peer='', src=i)
        if t == '股东投入':
            r.update(acct=x['ga'] or x['ha'], cat='股东投入', inc=x['inc'], unit=x['ha'] if x['ha'] in PERSONS else '')
            if fx.get('cat') == '股东取款':
                r.update(inc=None, out=x['out'], unit='温邦毅')
        elif t.startswith('客户回款'):
            r.update(acct=x['ga'], cat='客户回款', inc=x['inc'], unit=cus_of(x['cus']))
            if x['cus'] and cus_of(x['cus']) != x['cus']:
                notes.append(f'原表客户写「{x["cus"]}」')
        elif t == '内部调拨':
            assert x['inc'] == x['out'] or i in (36, 42), i
            r.update(acct=x['ha'], peer=x['ga'], cat='内部转账', out=x['out'])
        elif t == '退款':
            r.update(acct=x['ga'], cat='原料采购（现付）', inc=x['inc'], unit=SUP_NAME.get(x['sup'], x['sup']))
            notes.append('原表「退款」：供应商退回的货款，冲减采购成本')
        elif t == '生产厂商付款' and x['sup'] == JD_FULL:
            r.update(acct=x['ha'], cat='付厂商货款', unit='金鼎', out=x['out'])
        elif t == '原材料采购付款' or t == '生产厂商付款':
            cat = '原料采购（现付）'
            if re.search('袋子|标签', x['memo']):
                cat = '包装袋标签'
            elif re.search('运费', x['memo']) and not re.search('含运费', x['memo']):
                cat = '原料运费装卸'
            r.update(acct=x['ha'], cat=cat, out=x['out'], unit=SUP_NAME.get(x['sup'], x['sup']))
            if t == '生产厂商付款' and 'cat' not in fx:
                notes.append('原表业务类型「生产厂商付款」，没写厂商，摘要是买原料')
        else:          # 运营费用 and rows without a usable type
            r.update(acct=x['ha'] or (x['ga'] if x['out'] else ''), cat=expense_cat(x['memo'], x['fee'], t, x['sup']), out=x['out'],
                     unit=SUP_NAME.get(x['sup'], x['sup']))
            if t not in ('运营费用', '') and 'why' not in fx:
                notes.append(f'原表业务类型「{t}」')
        for k in ('acct', 'cat', 'unit', 'inc', 'out', 'peer'):
            if k in fx:
                r[k] = fx[k]
        if '毅辰农牧' in x['memo'] and r['acct'] == '温邦毅':
            notes.append('摘要写「毅辰农牧」（是不是从毅辰农牧公户付的？）')
        if not r['acct']:
            notes.append('原表没写账户：查到是哪个账户付的再填上（现在不算）')
        if r['unit'] == JD_FULL:
            r['unit'] = '金鼎'
        if 'split' in fx:
            for amt, cat, memo in fx['split']:
                out.append(dict(r, cat=cat, out=amt, memo=memo, note='', trace='；'.join(notes)))
            assert abs(sum(a for a, _, _ in fx['split']) - x['out']) < 0.01
            continue
        r['note'], r['trace'] = '', '；'.join(notes)
        out.append(r)
    out.sort(key=lambda r: r['date'])
    return out, misc, skipped


# ============================================================================ 原料采购 (only rows no payment covers)
BUY_KEEP = {  # her 原材料采购 row: (text it must contain, note)
    15: ('', '4/14 3,975 没写摘要、供应商：跟 4/7 那笔 3,975（4/15 付 DDGS承运方）一样，可能重复；不是重复的话填供应商'),
    16: ('脂肪粉', '资金流水没有对应的付款（3/12 付过 11,000 脂肪粉尾款、10/18 付 11,000 脂肪粉）：赊账没付的话填供应商（嘉能健），重复的话删掉'),
    18: ('脲酶抑制剂', '资金流水没有对应的付款（5/10「减路总采购10%脲酶抑制剂」1,100 是温邦毅转平安银行）：路亮自己付的话在资金台帐记路亮支出'),
    20: ('蜜糖', '资金流水没有对应的付款：金鼎替我们买的话记【厂商杂项】（金鼎 5 月账单没有这一笔），赊账的话填供应商'),
    21: ('胃肠康', '没有金额'),
    22: ('克酸', '没有日期、金额'),
}
BUY_PAID = {8: 7, 9: 8, 10: 17, 11: 18, 12: 45, 13: 55, 14: 83, 17: 96, 19: 101, 23: 127, 24: 148, 25: 151, 26: 163}   # -> 资金流水 row


def buys(rows, cash_rows):
    out = []
    by_i = {x['i']: x for x in cash_rows}
    for x in rows:
        i = x['i']
        if i < 8:
            assert x['sup'] in ('万盛材料有限公司', '鑫源包装有限公司', '华兴原料有限公司'), x    # 范本的示范行
            continue
        if i in BUY_PAID:
            c = by_i[BUY_PAID[i]]
            assert c['out'] and (x['amt'] is None or abs(c['out'] - x['amt']) < 0.01 or i == 10), (i, x, c)
            continue
        must, why = BUY_KEEP[i]
        assert must in x['memo'], (i, x)
        out.append(dict(date=x['date'], sup=SUP_NAME.get(x['sup'], x['sup']), item=x['memo'], amt=x['amt'],
                        to='金鼎' if x['mfr'] == JD_FULL else '', note=f'原材料采购第 {i} 行：{why}'))
    return out


# ============================================================================ 客户直付厂家
def directs(rows, J):
    out = []
    for x in rows:
        note = f'原表客户直付厂家第 {x["i"]} 行'
        cus = cus_of(x['cus'])
        if x['cus'] != cus:
            note += f'；原表客户写「{x["cus"]}」'
        if x['i'] == 5:
            assert x['amt'] == 8300
            out.append(dict(date=D(2025, 12, 31), cus=cus, amt=x['amt'], note=x['basis'],
                            trace=note + '；原表记 2026-01-01，金鼎算在 2025 年 12 月账单（本月汇款 8,300），开账时金鼎的余额已经有了，'
                            '日期改成 2025-12-31，不重复算'))
            continue
        if x['i'] == 10:
            assert x['amt'] == 41760
            continue           # inside 金鼎's June 「重庆融达汇入 120,360」
        if x['i'] == 6:
            note += '（2/6 收款备注：一吨精补料大方客户自己打款金鼎 2,950；金鼎算在 1 月「本月汇款 8950」）'
        out.append(dict(date=x['date'], cus=cus, amt=x['amt'], note=x['basis'], trace=note))
    for m, who, label in ((5, '重庆刘鹭', '重庆融达'), (5, '纳雍牟麟含', '纳雍牟麟含'), (5, '万丰谷', '万丰谷'), (6, '重庆刘鹭', '重庆融达汇入')):
        amt = [p[1] for p in J[m]['pays'] if p[0] == label]
        assert len(amt) == 1, (m, label)
        last = D(2026, m + 1, 1) - dt.timedelta(days=1)
        note = f'金鼎 {m} 月账单「{label} {amt[0]:,.0f}」（没有日期，记在月底）'
        if m == 6 and who == '重庆刘鹭':
            note += '；含原表客户直付厂家第 10 行 6/29 重庆刘鹭 41,760（＝6/29 那 12 吨 39,360＋克酸 2,400），那一行没另外记'
        out.append(dict(date=last, cus=who, amt=amt[0], note=f'金鼎 {m} 月账单「{label}」', trace=note))
    out.sort(key=lambda r: r['date'])
    return out


# ============================================================================ 配方价、厂商杂项
def formula_prices(orders, J):
    """one row per product and month: 金鼎's tonnage-weighted average of the product's family (the products the 订货台账 uses
    that month), and the other products 金鼎 billed at their own average"""
    used = defaultdict(set)
    for o in orders:
        if o['date'] >= OPEN and o['fam'] in FEED:
            used[(o['date'].month, o['fam'])].add(o['prod'])
    out = []
    for m in sorted(J):
        fam_lines = defaultdict(list)
        for name, q, p, a, r in J[m]['lines']:
            fam_lines[JD_FAMILY[name]].append((name, q, p, a))
        first = D(2026, m, 1)
        for fam in FEED:
            lines = fam_lines.get(fam)
            if not lines:
                continue
            avg = sum(a for *_, a in lines) / sum(q for _, q, _, _ in lines)
            desc = '＋'.join(f'{n} {q:g}吨×{p:,.2f}' for n, q, p, _ in lines)
            own = defaultdict(list)
            for n, q, p, a in lines:
                own[JD_PRODUCT[n]].append((q, a))
            for prod in sorted(used.get((m, fam), ())):
                note = f'金鼎 {m} 月账单：{desc}'
                if len(lines) > 1:
                    note += '（订货台账分不出哪几吨是哪一种，按吨数加权平均）'
                out.append(dict(date=first, prod=prod, price=avg, note=note))
            for prod, qa in own.items():
                if prod in used.get((m, fam), ()):
                    continue
                p = sum(a for _, a in qa) / sum(q for q, _ in qa)
                out.append(dict(date=first, prod=prod, price=p,
                                note=f'金鼎 {m} 月账单的价（订货台账这个月没有用这个产品，记下来参考）'))
    return out


def misc_rows(J, extra):
    out = []
    for m in sorted(J):
        last = D(2026, m + 1, 1) - dt.timedelta(days=1)
        pend = ''
        for text, amt, r in J[m]['misc']:
            if amt is None:
                pend = text + '；'
                continue
            out.append(dict(date=last, mfr='金鼎', item=pend + text, amt=amt, note=f'金鼎 {m} 月账单杂项'))
            pend = ''
    out += extra
    out.sort(key=lambda r: r['date'])
    return out


# ============================================================================ 往来单位、产品
def parties(her):
    import presets13 as P
    out, seen = [], set()

    def add(name, typ, full=None, note=None, open_r=None):
        if name in seen:
            return
        seen.add(name)
        info = CUS_INFO.get(name, (None, None))
        out.append(dict(name=name, type=typ, full=full or info[0], note=note or info[1], open_r=open_r))
    for n in her['customers']:
        c = cus_of(n)
        if c == '金鼎':
            continue
        add(c, '客户')
    for n in ('黔西李斌', '陈总（凤岗）', '纳雍牟麟含', '万丰谷', UNKNOWN):
        add(n, '客户')
    add('金鼎', '生产厂商', JD_FULL, '按配方代工，直接发给客户。期初：金鼎 2026 年 1 月账单「上月欠款 −676.30」（我们多付了 676.30）', 676.30)
    for name, typ, full, contact, phone, note in P.PARTIES:
        if typ in ('供应商', '个人'):
            add(name, typ, full, note)
    return out


def products():
    import presets13 as P
    return list(P.PRODUCTS) + NEW_PRODUCTS


# ============================================================================ write into the entry book
NOTES = []     # what was not moved (printed by build13)


def load(up):
    """the three uploads in folder `up` (names as kept in A013/原版/)"""
    f = {k: os.path.join(up, n) for k, n in (('her', '2026-10-27_财务范本（委外生产直配客户财务核算模板）.xlsx'),
                                              ('lh', '拉货统计表（订货台账）.xls'), ('jd', '金鼎应收款明细表及配方-10-27.xlsx'))}
    return read_her(f['her']), read_lahuo(f['lh']), read_jinding(f['jd'])


# ============================================================================ 金鼎 month by month (Python; verify() checks it
# against the LibreOffice recalculation), and the 搬资料说明 sheet
def round2(v):
    """ROUND(v, 2) the way Excel / LibreOffice do it (halves away from zero; Python's round() goes to the even cent)"""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(repr(round(v, 9))).quantize(Decimal('0.01'), ROUND_HALF_UP))


def plant_months(moved):
    """per month 1..10 of 2026: 订货台账 tons and 厂商金额 (数量×配方价 looked up like the 订货台账 does), 杂项, money to 金鼎,
    month-end balance in 金鼎's sign (正＝我们欠金鼎) — and 金鼎's own figures"""
    import presets13 as P
    mfr = {p[0]: p[5] for p in products()}
    prices = defaultdict(list)
    for r in moved['pf']:
        prices[r['prod']].append((r['date'], r['price']))
    out, bal = [], -676.30
    J = moved['J']
    for m in range(1, 11):
        x = dict(m=m, tons=0.0, cost=0.0, misc=0.0, pay=0.0)
        for o in moved['orders']:
            d = o['pick'] or o['date']
            if d < OPEN or d.month != m or mfr.get(o['prod']) != '金鼎':
                continue
            ps = [p for dd, p in sorted(prices[o['prod']]) if dd <= o['date']]
            if ps:
                x['tons'] += o['qty']
                x['cost'] += round2(o['qty'] * ps[-1])
        x['misc'] = sum(r['amt'] for r in moved['zx'] if r['date'] >= OPEN and r['date'].month == m)
        x['pay'] = sum((r['out'] or 0) - (r['inc'] or 0) for r in moved['zj']
                       if r['cat'] == '付厂商货款' and r['unit'] == '金鼎' and r['acct'] and r['date'].month == m)
        x['pay'] += sum(r['amt'] for r in moved['zf'] if r['date'] >= OPEN and r['date'].month == m)
        bal += x['cost'] + x['misc'] - x['pay']
        x['bal'] = bal
        j = J.get(m)
        x['jt'] = sum(t[1] for t in j['lines']) if j else None
        x['jcost'] = sum(t[3] for t in j['lines']) if j else None
        x['jmisc'] = sum(t[1] or 0 for t in j['misc']) if j else None
        x['jpay'] = sum(p[1] for p in j['pays']) if j else None
        x['jbal'] = j['close'] if j else None
        out.append(x)
    return out


def note_sheet(wb, moved):
    """搬资料说明: what went where, how it was decided, what to confirm, 金鼎 month by month (simplified Chinese, for her)"""
    from common import title, note, heads, plain, section, widths, MONEY, QTY, A_HEAD
    from layout13 import JC
    ws = wb.create_sheet('搬资料说明', 0)
    ws.sheet_properties.tabColor = '00C00000'
    last = 'M'
    title(ws, 'A013 · 搬资料说明（2026-10-27 上传的三个表格怎么搬进这套新帐）', last)
    note(ws, '这张表只是说明，看完可以删掉（删掉不影响别的表）。每一行是从哪里来的、为什么这样记，写在【订货台账】【资金台帐】【客户直付厂家】'
             '「备注」格的批注里（鼠标移到备注格上就看到；批注不会打印，也不会印到结算单上）。红字、橙字的问题提示照常看。'
             '下面「要确认的」改好以后，报表本的数字会自动跟着变。', last, height=44)
    o = moved['orders']
    n = lambda f: sum(1 for x in o if f(x))
    feed = lambda x: x['fam'] in FEED
    unk = [x for x in o if x['cus'] == UNKNOWN and x['date'] >= OPEN]
    unk_t = sum(x['qty'] for x in unk if feed(x))
    pre = n(lambda x: x['date'] < OPEN)
    dups = len(DUP_L)
    r = 4
    section(ws, r, '一、搬了什么')
    r += 1
    heads(ws, r, 'A', ['原来的表', '搬到', '行数', '说明'], height=22)
    ws.merge_cells(f'D{r}:{last}{r}')
    rows = [
        ('拉货统计表 117 行＋财务范本「销售发出」79 行', '订货台账', len(o),
         f'两边对上的合成一行（客户、单价用销售发出的）{n(lambda x: x["src"] == "LS")} 行；只在拉货统计表 {n(lambda x: x["src"] == "L")} 行；'
         f'只在销售发出 {n(lambda x: x["src"] == "S")} 行；其中 2025 年 12 月的 {pre} 行在开账以前（不算）。拉货表同一批写了两次的 {dups} 行'
         '（先写计划、拉货时又写一次）当成一批；销售发出看起来重复的 4 行只搬一次；一行写了货款＋运费的拆成两行。'),
        ('金鼎应收款明细表（2026 年 1–8 月）', '配方价', len(moved['pf']),
         '每个月每一类（A30、A50、C30、精补料、TH30）的吨数加权平均配方价（拉货表看不出哪几吨是公司预混料、定制）；'
         '订货台账没用到的品名也记了金鼎的价，以后用得到。'),
        ('金鼎应收款明细表的杂项', '厂商杂项', len(moved['zx']),
         '金鼎每月账单的杂项（标签、用了金鼎的原料、抵扣我们的原料…），记在那个月月底；另加资金流水 4/14「金鼎」账户替我们付 DDGS 29,160。'),
        ('财务范本「资金流水」178 行', '资金台帐', len(moved['zj']),
         '一行一笔照搬，日期排好；业务类型换成新的收支类别（客户回款、付厂商货款、原料采购（现付）、包装袋标签、运费、差旅费…）。'
         '没搬：第 38 行（没有金额）、第 82 行（记在厂商杂项）；第 109 行（运费＋差旅费）拆两行。'),
        ('财务范本「原材料采购」19 行', '原料采购', len(moved['cg']),
         '13 行资金流水有付款，在资金台帐记「原料采购（现付）」，不重复记；没有付款记录的 6 行搬过来，没写供应商或金额（红字，先不算）。'),
        ('财务范本「客户直付厂家」7 行＋金鼎账单', '客户直付厂家', len(moved['zf']),
         '1/1 牛悦悦 8,300 是 2025 年 12 月的（日期改 2025-12-31，不算）；6/29 重庆刘鹭 41,760 在金鼎 6 月「重庆融达汇入 120,360」里，没另外记；'
         '金鼎 5、6 月账单上客户直接汇给金鼎的（重庆融达 71,980、120,360，纳雍牟麟含 12,450，万丰谷 15,300）也记进来。'),
        ('财务范本「基础资料」、三个表里出现的名字', '往来单位、产品', len(moved['dw']),
         '同一个客户的不同写法合成一个（往来单位备注写了原来的写法）；产品照拉货表、销售发出、金鼎品名对到新的产品表（加了 4 个）。'),
    ]
    for a, b, c, d in rows:
        r += 1
        plain(ws, r, 'A', a, wrap=True)
        plain(ws, r, 'B', b, wrap=True)
        plain(ws, r, 'C', c).alignment = A_HEAD
        plain(ws, r, 'D', d, wrap=True)
        ws.merge_cells(f'D{r}:{last}{r}')
        ws.row_dimensions[r].height = 15 * max(2, len(d) // 70 + 1)
    r += 2
    section(ws, r, '二、怎么判断的')
    rules = [
        '1. 订货台账以拉货统计表为准（金鼎按它生产、按它收加工钱）：品种、数量一样，日期差 16 天以内，客户一样或一边没写的，跟销售发出合成一行；'
        '对不上的分开记。几笔对不上的是看收款、金鼎账单人工对的，批注里都有写原因。',
        f'2. 拉货表没写客户、销售发出也对不上的记「待确认客户」，单价空着（不算收入），厂商金额照算（金鼎照样收钱），现在有 {len(unk)} 行、饲料 {unk_t:g} 吨；'
        '写了客户、没写单价的，按产品默认售价（淡绿格，可以直接改）。',
        '3. 配方价：同一类按吨数加权平均，所以吨数跟金鼎一样的月份，厂商结算单的金额就跟金鼎账单一样（2、3、7、8 月；3、6 月因为平均价四舍五入差 1 分）。',
        '4. 开账 2026-01-01：资金账户期初都是 0（原表期初没填）；金鼎期初 −676.30（金鼎 1 月账单「上月欠款」：我们多付）。原表 1/1 的行有一些是 2025 年的事，'
        '照 1/1 记。',
        '5. 客户名称合并：沙土客户、沙土门店新客户、沙土→沙土门店；重庆刘总、重庆市融达牧业→重庆刘鹭；镇远陈凯强、陈凯祥、镇远县小陈总→镇远陈凯祥；'
        '镇远县成总→镇远成文升；思南县罗恒福、罗总、罗福→思南罗恒福；贵州牛悦悦、大方牛悦悦、大方徐总→大方客户；金沙廖华江牧场→高平廖华江；'
        '拉货表 8/25「小牛场」记鸭溪门店（9/1 鸭溪门店付了这 7,700）。不是同一个的话，在订货台账、资金台帐把客户改回来。',
        '6. 资金流水：「生产厂商付款」没写厂商、摘要是买原料的记原料采购（现付）；路亮报销没写账户的记路亮（之后温邦毅转给路亮的记内部转账）；'
        '「运营费用」按摘要分到运费、差旅费、办公费、包装袋标签……（原表办公费放在销售费用，新表办公费在管理费用）。',
    ]
    for t in rules:
        r += 1
        plain(ws, r, 'A', t, wrap=True)
        ws.merge_cells(f'A{r}:{last}{r}')
        ws.row_dimensions[r].height = 15 * max(2, len(t) // 95 + 1)
    pm = moved['pm']
    gap = {x['m']: (x['tons'], x['jt']) for x in pm}
    r += 2
    section(ws, r, '三、要确认的（改录入本就行，报表自动跟着变）')
    todo = [
        f'1. 「待确认客户」的 {len(unk)} 行（饲料 {unk_t:g} 吨）：查是哪个客户、多少钱，在订货台账改客户、填单价。',
        '2. 金鼎账单的吨数比订货台账：1 月少 3 吨、4 月少 8 吨（订货台账多），5 月多 9 吨、6 月多 16 吨（金鼎多，主要是重庆的精补料）：订货台账可能漏了订单，'
        '或拉货表的日期跟金鼎生产的月份不一样。',
        '3. 客户多付的（预收）：镇远成文升、重庆刘鹭、镇远陈凯祥、鸭溪门店，和金鼎账单上直接汇给金鼎的纳雍牟麟含 12,450、万丰谷 15,300（订货台账没有他们的订单）：'
        '多半是漏了订单，或者是「待确认客户」那几行。',
        '4. 资金流水 4/14「金鼎」账户付河南神州华帝 12 吨 DDGS 29,160：记成金鼎替我们付的（欠金鼎），金鼎 4、5 月账单都没有这一笔，请跟金鼎核对。',
        '5. 付金鼎的钱跟金鼎账单对不上：2 月我们多 4,150（含大方客户直付 2,950，金鼎记在 1 月）；3 月我们记付 14,000，金鼎只记 250；4 月我们 54,310（含客户直付），'
        '金鼎 98,770；5 月我们 100,000，金鼎记「牛悦账户 54,700＋毅辰账户 10,000」（牛悦账户是谁的？）；7/8 温邦毅付 26,600「毅辰农牧支付13300」没写付给谁'
        '（先算待查，金鼎 7 月比资金流水多收 13,300）。',
        '6. 资金台帐红字：1/1 找车费 200、3/6 脂肪粉运费 500、4/19 运费 500 没写账户；1/1 温邦毅收 10,000「沙土门店销售1吨C30浓缩料3850」不知道从哪个账户来（先算待查）。',
        '7. 平安银行记到最后 −32,655.42、毅辰农牧 −12,300：开账余额没填，或收入漏记（摘要写「毅辰农牧」的温邦毅付款，是不是其实从毅辰农牧公户付的？）。',
        '8. 原表可能重复的：1/1 两笔袋子印刷费 10,479、20,479（都搬了）；3/13、5/5 廖华江 C30 3 吨（都搬了，都没收款）；4/14、4/20 镇远陈总 A50 3 吨，'
        '4/20、4/21 沙土门店 C30＋A30（各只搬一次）。',
        '9. 原料采购 6 行红字：没有付款记录，也没写供应商或金额（赊账的填供应商；金鼎替我们买的改记厂商杂项；重复的删掉）。',
        '10. 本年利润现在是负的：1 月买的原料、袋子约 20 万，买了就算成本（基础资料「原料月末结存」没填，填了就按用掉的算），'
        '「待确认客户」的订单也还没算收入。',
    ]
    for t in todo:
        r += 1
        c = plain(ws, r, 'A', t, wrap=True)
        ws.merge_cells(f'A{r}:{last}{r}')
        ws.row_dimensions[r].height = 15 * max(2, len(t) // 95 + 1)
    r += 2
    section(ws, r, '四、金鼎每月对账（新帐算的，跟金鼎应收款明细表比；余额正数＝我们欠金鼎，负数＝我们预付）')
    r += 1
    heads(ws, r, 'A', ['月份', '订货台账（吨）', '金鼎账单（吨）', '产品金额（新帐）', '产品金额（金鼎）', '杂项（新帐）', '杂项（金鼎）',
                       '付款（新帐，含客户直付）', '付款（金鼎）', '月末余额（新帐）', '月末余额（金鼎）', '差额（新帐－金鼎）'], height=34)
    for x in pm:
        r += 1
        vals = [f'{x["m"]}月', x['tons'], x['jt'], x['cost'], x['jcost'], x['misc'], x['jmisc'], x['pay'], x['jpay'], x['bal'],
                x['jbal'], None if x['jbal'] is None else round(x['bal'] - x['jbal'], 2)]
        for k, v in enumerate(vals):
            c = plain(ws, r, k + 1, v, QTY if k in (1, 2) else (MONEY if k else None))
    r += 2
    section(ws, r, '五、资金账户（新帐记到最后，跟原表资金流水按它自己的算法比）')
    r += 1
    heads(ws, r, 'A', ['账户', '新帐', '原表', '差额', '差在哪里'], height=22)
    ws.merge_cells(f'E{r}:{last}{r}')
    why = {'平安银行': '1/5「温邦毅收到的换包费转入平安银行」900 原表没算进余额，新帐记成平安银行收入（其他收入）',
           '温邦毅': '1/1 膨化尿素 4,200、1/26 付金鼎 6,000 两行原表写在「收入账户」栏、没算进余额，新帐按温邦毅付的记',
           '路亮': '路亮自己垫付、原表没写账户的报销（3/21 967、5/22 2,410、7/24 1,549）记在路亮；7/29 温邦毅还路亮 1,549 记成内部转账'}
    for a, ours, hers in moved['acc']:
        r += 1
        plain(ws, r, 'A', a)
        plain(ws, r, 'B', ours, MONEY)
        plain(ws, r, 'C', hers, MONEY)
        plain(ws, r, 'D', round(ours - hers, 2), MONEY)
        plain(ws, r, 'E', why.get(a, ''), wrap=True)
        ws.merge_cells(f'E{r}:{last}{r}')
    r += 1
    plain(ws, r, 'A', '金鼎（原表的账户）')
    plain(ws, r, 'B', None)
    plain(ws, r, 'C', -29160, MONEY)
    plain(ws, r, 'D', None)
    plain(ws, r, 'E', '原表「金鼎」账户只有 4/14 付 DDGS 29,160 一笔：新帐不是资金账户，记在厂商杂项（欠金鼎的）', wrap=True)
    ws.merge_cells(f'E{r}:{last}{r}')
    widths(ws, {'A': 30, 'B': 14, 'C': 13, 'D': 15, 'E': 15, 'F': 13, 'G': 13, 'H': 16, 'I': 13, 'J': 15, 'K': 15, 'L': 12, 'M': 4})
    ws.freeze_panes = 'A4'
    ws.sheet_view.zoomScale = 90
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def her_accounts(her):
    eff = her_effect(her['cash'])
    out = defaultdict(float)
    for (i, a), v in eff.items():
        out[a] += v
    return out


def our_accounts(zj):
    out = defaultdict(float)
    for r in zj:
        if r['acct'] and r['date'] >= OPEN:
            out[r['acct']] += (r['inc'] or 0) - (r['out'] or 0)
        if r['peer'] and r['acct'] and r['peer'] != r['acct'] and r['cat'] == '内部转账':
            out[r['peer']] += (r['out'] or 0) - (r['inc'] or 0)
    return out


def comment(cell, text):
    """where the row came from and why (批注: shows when the mouse is on the cell, not printed, not on any 结算单)"""
    from openpyxl.comments import Comment
    c = Comment(text, '搬资料')
    c.width = 420
    c.height = 40 + 20 * (len(text) // 26 + 1)
    cell.comment = c


def fill(wb, up):
    from layout13 import (R0, DW, DWc, DW_INPUT, DW1, CP, CPc, CP_INPUT, CP1, DH, DHc, DH1, ZJ, ZJc, ZJ1, PF, PFc, PF_INPUT, PF1,
                          ZX, ZXc, ZX1, CG, CGc, CG1, ZF, ZFc, ZF1, JC, SET)
    her, lh, J = load(up)
    assert her['base_day'] == D(2025, 12, 31) and all(v is None for _, v in her['accounts'])
    L, S, orders = build_orders(lh, her['sales'])
    zj, extra_misc, skipped = cash(her['cash'])
    cg = buys(her['buys'], her['cash'])
    zf = directs(her['direct'], J)
    pf = formula_prices(orders, J)
    zx = misc_rows(J, extra_misc)
    dw = parties(her)
    cp = products()
    NOTES[:] = [f'资金流水第 {i} 行：{why}' for i, why in skipped]
    NOTES.append('销售发出第 206–208、215 行（没有日期或日期是数字 46385 的几行 A50、A30、肉牛育肥后期、C30 各 1）：跟拉货表 2025-12-29 那几行一样，没搬')

    def clear(ws, cmap, keys, r1):
        for r in range(R0, r1 + 1):
            for k in keys:
                ws[f'{cmap[k]}{r}'] = None

    def put(ws, cmap, rows, keys, r1):
        assert len(rows) <= r1 - R0 + 1, (ws.title, len(rows))
        for n, row in enumerate(rows):
            for k in keys:
                if k in row and row[k] not in (None, ''):
                    ws[f'{cmap[k]}{R0 + n}'] = row[k]
    ws = wb[DW]
    clear(ws, DWc, DW_INPUT, DW1)
    put(ws, DWc, dw, ['name', 'type', 'full', 'note', 'open_r'], DW1)
    ws = wb[CP]
    clear(ws, CPc, CP_INPUT, CP1)
    put(ws, CPc, [dict(zip(['name', 'mname', 'cat', 'unit', 'price', 'mfr', 'note'], p)) for p in cp], CP_INPUT, CP1)
    names = {p[0] for p in cp}
    for o in orders:
        assert o['prod'] in names, o['prod']
    units = {d['name'] for d in dw}
    ws = wb[DH]
    assert len(orders) <= DH1 - R0 + 1
    for n, o in enumerate(orders):
        r = R0 + n
        assert o['cus'] in units, o['cus']
        for k in ('date', 'cus', 'prod', 'qty', 'pick'):
            if o[k] not in (None, ''):
                ws[f'{DHc[k]}{r}'] = o[k]
        if o['price'] == '':
            ws[f'{DHc["price"]}{r}'] = None          # no price: the cell stays empty (金额 0)
        elif o['price'] is not None:
            ws[f'{DHc["price"]}{r}'] = o['price']
        if o['amt'] is not None:
            ws[f'{DHc["amt"]}{r}'] = o['amt']
        if o['biz']:
            ws[f'{DHc["note"]}{r}'] = o['biz']
        comment(ws[f'{DHc["note"]}{r}'], '；'.join(o['notes']))
    ws = wb[ZJ]
    for r in zj:
        assert not r['unit'] or r['unit'] in units, r
    put(ws, ZJc, zj, ['date', 'acct', 'cat', 'unit', 'memo', 'inc', 'out', 'peer', 'note'], ZJ1)
    for n, r in enumerate(zj):
        comment(ws[f'{ZJc["note"]}{R0 + n}'], r['trace'])
    ws = wb[PF]
    clear(ws, PFc, PF_INPUT, PF1)
    put(ws, PFc, pf, ['date', 'prod', 'price', 'note'], PF1)
    put(wb[ZX], ZXc, zx, ['date', 'mfr', 'item', 'amt', 'note'], ZX1)
    for n, r in enumerate(zx):
        if r.get('trace'):
            comment(wb[ZX][f'{ZXc["note"]}{R0 + n}'], r['trace'])
    for r in cg:
        assert not r['sup'] or r['sup'] in units, r
    put(wb[CG], CGc, cg, ['date', 'sup', 'item', 'amt', 'to', 'note'], CG1)
    for r in zf:
        assert r['cus'] in units, r
    put(wb[ZF], ZFc, [dict(r, mfr='金鼎') for r in zf], ['date', 'cus', 'mfr', 'amt', 'note'], ZF1)
    for n, r in enumerate(zf):
        comment(wb[ZF][f'{ZFc["note"]}{R0 + n}'], r['trace'])
    wb[JC][f'B{SET["open"]}'] = OPEN
    moved = dict(orders=orders, zj=zj, cg=cg, zf=zf, pf=pf, zx=zx, dw=dw, J=J, her=her)
    moved['pm'] = plant_months(moved)
    hers, ours = her_accounts(her), our_accounts(zj)
    import presets13 as P
    moved['acc'] = [(a, round(ours.get(a, 0), 2), round(hers.get(a, 0), 2)) for a, *_ in P.ACCOUNTS]
    note_sheet(wb, moved)
    return moved


def show_tonnage(orders, J):
    ours, theirs = tonnage(orders, J)
    print('月份  ' + ''.join(f'{f:>14s}' for f in FEED) + '      合计（订货台账／金鼎）')
    for m in range(1, 11):
        print(f'{m:2d}月  ' + ''.join(f'{ours[(m, f)]:6g}/{theirs[(m, f)]:<6g}'.rjust(14) for f in FEED),
              f'{sum(ours[(m, f)] for f in FEED):8g}/{sum(theirs[(m, f)] for f in FEED):g}')


def her_effect(rows):
    """her 资金流水 by her own rule (收入账户 + 收入金额, 支出账户 − 支出金额): {(row, account): amount}"""
    eff = defaultdict(float)
    for x in rows:
        if x['ga'] and x['inc']:
            eff[(x['i'], x['ga'])] += x['inc']
        if x['ha'] and x['out']:
            eff[(x['i'], x['ha'])] -= x['out']
    return eff


def verify(src, moved):
    """after the merged recalculation: red hints, 金鼎 month by month against 金鼎's statements, accounts against her 资金流水,
    customers' balances, the 资产负债表 check. Returns True when nothing red is left that should not be there."""
    from layout13 import (R0, DH, DHc, ZJ, ZJc, ZX, ZXc, ZF, ZFc, CG, CGc, PF, PFc, DW, DWc, CP, CPc, JC, ACC0, ACCc)
    from rbase13 import ROWS, ZC, HOME
    J, her = moved['J'], moved['her']
    val = lambda ws, c, r: ws[f'{c}{r}'].value
    print('=' * 20, 'A013 搬资料核对')
    expect_red = {CG: 6, ZJ: 5}     # 原料采购: rows without 供应商 / 金额; 资金台帐: 3 without 账户, the 10,000 内部转账, the 26,600
    red_total = defaultdict(int)
    for sheet, cmap, n in ((DH, DHc, len(moved['orders'])), (ZJ, ZJc, len(moved['zj'])), (PF, PFc, len(moved['pf'])),
                           (ZX, ZXc, len(moved['zx'])), (CG, CGc, len(moved['cg'])), (ZF, ZFc, len(moved['zf'])),
                           (DW, DWc, len(moved['dw'])), (CP, CPc, 30)):
        ws = src[sheet]
        cnt = defaultdict(list)
        for r in range(R0, R0 + n):
            t = val(ws, cmap['tip'], r)
            if t:
                cnt[t].append(r)
        red = {t: rs for t, rs in cnt.items() if not t.startswith('注意') and not t.startswith('（')}
        red_total[sheet] = sum(len(v) for v in red.values())
        print(f'【{sheet}】{n} 行；红色提示 {red_total[sheet]} 行，橙色／灰色 {sum(len(v) for t, v in cnt.items() if t not in red)} 行')
        for t, rs in sorted(cnt.items(), key=lambda kv: -len(kv[1])):
            print(f'    {"红" if t in red else "  "} {len(rs):3d}  {t[:70]}  行 {rs[:8]}{"…" if len(rs) > 8 else ""}')
    # 金鼎 month by month (金鼎's sign: 应收余额 正＝我们欠金鼎)
    jd_i = [d['name'] for d in moved['dw']].index('金鼎') + 1
    dh, zx, zj, zf = src[DH], src[ZX], src[ZJ], src[ZF]
    mon = lambda d: (d.year, d.month) if isinstance(d, dt.datetime) else None
    cost, misc, pay = defaultdict(float), defaultdict(float), defaultdict(float)
    tons = defaultdict(float)
    for r in range(R0, R0 + len(moved['orders'])):
        if val(dh, DHc['mfr_i'], r) == jd_i and val(dh, DHc['cost_ok'], r) == 1:
            cost[mon(val(dh, DHc['date_u'], r))] += val(dh, DHc['cost_u'], r)
            tons[mon(val(dh, DHc['date_u'], r))] += val(dh, DHc['qty_u'], r)
    for r in range(R0, R0 + len(moved['zx'])):
        if val(zx, ZXc['mfr_i'], r) == jd_i and val(zx, ZXc['ok'], r) == 1:
            misc[mon(val(zx, ZXc['date_u'], r))] += val(zx, ZXc['amt_u'], r)
    for r in range(R0, R0 + len(moved['zj'])):
        if val(zj, ZJc['unit_i'], r) == jd_i and val(zj, ZJc['kind'], r) == 1:
            pay[mon(val(zj, ZJc['date_u'], r))] += val(zj, ZJc['h'], r)
    for r in range(R0, R0 + len(moved['zf'])):
        if val(zf, ZFc['mfr_i'], r) == jd_i and val(zf, ZFc['ok'], r) == 1:
            pay[mon(val(zf, ZFc['date_u'], r))] += val(zf, ZFc['amt_u'], r)
    bal = -676.30
    pm_bad = 0
    for x in moved['pm']:            # the 搬资料说明 sheet's numbers (Python) = the recalculated ones
        k = (2026, x['m'])
        for name, a, b in (('吨', x['tons'], tons[k]), ('产品', x['cost'], cost[k]), ('杂项', x['misc'], misc[k]), ('付款', x['pay'], pay[k])):
            if abs(a - b) > 0.005:
                pm_bad += 1
                print(f'    {x["m"]} 月 {name}：Python {a:,.2f}，重算 {b:,.2f}')
    print('搬资料说明的金鼎对账（Python 算的）跟重算的不一样：', pm_bad, '处')
    print('金鼎（应收余额正＝我们欠金鼎）     订货台账吨／金鼎吨   产品金额（我们／金鼎）     杂项（我们／金鼎）       付款（我们／金鼎）      月末余额（我们／金鼎）')
    for m in range(1, 11):
        k = (2026, m)
        x = J.get(m)
        jl = sum(t[3] for t in x['lines']) if x else 0
        jm = sum(t[1] or 0 for t in x['misc']) if x else 0
        jp = sum(p[1] for p in x['pays']) if x else 0
        jt = sum(t[1] for t in x['lines']) if x else 0
        bal += cost[k] + misc[k] - pay[k]
        print(f'  {m:2d}月  {tons[k]:6g}/{jt:<6g}  {cost[k]:12,.2f}/{jl:<12,.2f} {misc[k]:10,.2f}/{jm:<10,.2f} {pay[k]:12,.2f}/{jp:<12,.2f} '
              f'{bal:12,.2f}/{(x["close"] if x else 0):,.2f}')
    moved['jd_end'] = bal
    # accounts: ours (基础资料 当前余额) and her 资金流水 by her own rule
    eff = her_effect(her['cash'])
    hers = defaultdict(float)
    for (i, a), v in eff.items():
        hers[a] += v
    jc = src[JC]
    print('账户        我们（记到最后）    她的资金流水')
    acc = {a: (o_, h_) for a, o_, h_ in moved['acc']}
    for r in range(ACC0, ACC0 + 5):
        a = val(jc, ACCc['name'], r)
        print(f'  {a:12s} {val(jc, ACCc["bal"], r):14,.2f}  {hers.get(a, 0):14,.2f}')
        pm_bad += abs(acc[a][0] - val(jc, ACCc['bal'], r)) > 0.005 or abs(acc[a][1] - hers.get(a, 0)) > 0.005
    print(f'  {"金鼎":12s} {"（不是账户）":>14s}  {hers.get("金鼎", 0):14,.2f}  ← 记在【厂商杂项】')
    ours = defaultdict(float)
    for r in moved['zj']:
        if r['acct']:
            ours[(r['src'], r['acct'])] += (r['inc'] or 0) - (r['out'] or 0)
        if r['peer']:
            ours[(r['src'], r['peer'])] += (r['out'] or 0) - (r['inc'] or 0)
    diff = sorted({k for k in set(eff) | set(ours) if abs(eff.get(k, 0) - ours.get(k, 0)) > 0.005})
    print('  账户余额跟原表不一样的行（资金流水行号、账户、原表、我们）：')
    for i, a in diff:
        print(f'    第 {i:3d} 行 {a:8s} {eff.get((i, a), 0):12,.2f} {ours.get((i, a), 0):12,.2f}')
    # customers and others: 货款余额
    dw = src[DW]
    print('往来单位货款余额（正＝对方欠我们，负＝我们欠对方／预收）：')
    for n, d in enumerate(moved['dw']):
        h = val(dw, DWc['h_bal'], R0 + n)
        o = val(dw, DWc['o_bal'], R0 + n)
        if (h and abs(h) > 0.005) or (o and abs(o) > 0.005):
            print(f'    {d["type"]:4s} {d["name"][:14]:14s} {h or 0:14,.2f} {"" if not o else f"其他往来 {o:,.2f}"}')
    zc = src[ZC]
    chk = zc[f'B{ROWS["zc"]["核对（资产－负债－权益，应为 0）"]}'].value
    print('资产负债表核对（应为 0）：', chk, '| 首页', src[HOME]['E4'].value if src[HOME]['E4'].value else '')
    ok = pm_bad == 0 and abs(chk or 0) < 0.005 and red_total[DH] == 0 and red_total[PF] == 0 and red_total[ZX] == 0 and red_total[ZF] == 0 \
        and red_total[DW] == 0 and all(red_total[k] <= v for k, v in expect_red.items())
    for n in NOTES:
        print('  没搬：', n)
    return ok


if __name__ == '__main__':
    her, lh, J = load(sys.argv[1])
    L, S, orders = build_orders(lh, her['sales'])
    if '--orders' in sys.argv:
        show_orders(orders)
    show_tonnage(orders, J)
    zj, extra, skipped = cash(her['cash'])
    if '--cash' in sys.argv:
        for r in zj:
            print(f'{r["date"]:%m-%d} {r["acct"]:6s} {r["cat"]:8s} {r["unit"][:8]:8s} {r["inc"] or "":>9} {r["out"] or "":>9} '
                  f'{r["peer"]:4s} {r["memo"][:24]:24s} | {r["note"][:90]}')
    print('资金台帐', len(zj), '行；没搬', skipped, '；厂商杂项另加', extra)
    for r in buys(her['buys'], her['cash']):
        print('原料采购', r)
    for r in directs(her['direct'], J):
        print('客户直付', r['date'], r['cus'], r['amt'], r['note'][:80])
    for r in formula_prices(orders, J):
        print('配方价', r['date'], r['prod'], round(r['price'], 2), r['note'][:80])
    for r in misc_rows(J, extra):
        print('杂项', r['date'], r['item'][:40], r['amt'])
