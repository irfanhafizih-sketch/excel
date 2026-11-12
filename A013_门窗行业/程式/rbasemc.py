"""Shared pieces of the A013 门窗业 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4 / 月 D4)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layoutmc import *

HOME, PL, BS, DB_, WG, KDZ, GDZ, ZB, FY, JHH, XSH, ZJB, TZH, SM = (
    '首页', '利润表', '资产负债表', '收支对比', '往来跟进', '客户对账单', '供应商对账单', '资金报表', '费用明细', '进货汇总', '销售汇总',
    '固定资产折旧', '投资汇总', '报表说明')
MD, WD, XD, AD, ZD = '月度底稿', '往来底稿', '销售底稿', '资产底稿', '账户底稿'
VISIBLE = [HOME, PL, BS, DB_, WG, KDZ, GDZ, ZB, FY, JHH, XSH, ZJB, TZH, SM]
HIDDEN = [MD, WD, XD, AD, ZD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 8                          # first data row of the 底稿 sheets (header on row 7)
N_WLR = WL1 - R0 + 1
N_XSR = XS1 - R0 + 1
N_JHR = JH1 - R0 + 1
N_ZJR = ZJ1 - R0 + 1
N_GDR = GZ1 - R0 + 1
N_ACCR = ACC1 - ACC0 + 1
N_CATR = CAT1 - CAT0 + 1
N_XMR = XM1 - XM0 + 1
L_CUS = 30 if SMALL else 200     # 往来跟进 / 销售汇总 list rows
L_SUP = 30 if SMALL else 120
L_PER = 20 if SMALL else 60
L_ST = 60 if SMALL else 300      # 对账单 lines
DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
# 月度底稿 period columns: 本月, 本年, 1..12 月, 开账以来, 年前（开账到上年末）
PERIODS = ['本月', '本年'] + [f'{m}月' for m in range(1, 13)] + ['开账以来', '年前']
PCOL = {p: CL(3 + i) for i, p in enumerate(PERIODS)}          # C ..

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    old = NAMES.setdefault(name, ref)
    assert old == ref, (name, old, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (zj_net, xs_amt_u, …) so the formulas stay small"""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def xs(self, k): return self.n('xs', XS, XSc, k, R0, XS1)
    def jh(self, k): return self.n('jh', JH, JHc, k, R0, JH1)
    def wl(self, k): return self.n('wl', WL, WLc, k, R0, WL1)
    def gd(self, k): return self.n('gd', GZ, GDc, k, R0, GZ1)
    def kc(self, k): return self.n('kc', KC, KCc, k, R0, KC1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def tz(self, k): return self.n('tz', TZ, TZc, k, TZ0, TZ1)
    def inv(self, k): return self.n('inv', TZ, {**INVc, **INV_X}, k, INV0, INV1)
    def acc(self, k): return self.n('acc', JC, {**ACCc, **ACC_H}, k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, {**CATc, **CAT_H}, k, CAT0, CAT1)
    def xm(self, k): return self.n('xm', JC, {**XMc, **XM_H}, k, XM0, XM1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (开账日, 最后年月, 开账倒算 …)"""
        return self.cell(JC, HC, HROW[name])

    def e(self, sheet, cols, k, row):
        """one entry cell (absolute: shared.py leaves formulas with [1] alone, LibreOffice reads them over the link)"""
        return f"{self.X(sheet)}${cols[k]}${row}"


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份; empty = the month of the last entry) and derived cells with short names"""
    inp(ws, 4, 'B', None, '0')
    inp(ws, 4, 'D', None, '0')
    items = [
        ('报_开账日', f'=N({r.helper("开账日")})', DATE),
        ('报_开账前', '=报_开账日-1', DATE),
        ('报_开账ym', '=YEAR(报_开账日)*100+MONTH(报_开账日)', INT),
        ('报_最后ym', f'=IF(N({r.helper("最后年月")})>0,N({r.helper("最后年月")}),报_开账ym)', INT),
        ('选年', f"=IF(AND(ISNUMBER('{HOME}'!$B$4),'{HOME}'!$B$4>=2000,'{HOME}'!$B$4<=2100),INT('{HOME}'!$B$4),INT(报_最后ym/100))", INT),
        ('选月', f"=IF(AND(ISNUMBER('{HOME}'!$D$4),'{HOME}'!$D$4>=1,'{HOME}'!$D$4<=12),INT('{HOME}'!$D$4),MOD(报_最后ym,100))", INT),
        ('月末日', '=DATE(选年,选月+1,0)', DATE),
        ('月初前', '=DATE(选年,选月,0)', DATE),
        ('年初前', '=DATE(选年,1,0)', DATE),
        ('年初点', '=MAX(年初前,报_开账前)', DATE),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f'=IF(TRIM({r.setting("name")}&"")="","{CO}",TRIM({r.setting("name")}&""))', None),
        ('报_跟进天数', f'=N({r.helper("跟进天数")})', INT),
        ('报_设备原值', f'=N({r.helper("设备按原值")})', INT),
        ('报_其他算进', f'=N({r.helper("其他收入算进")})', INT),
        ('报_期初库存', f'=N({r.helper("期初库存")})', MONEY),
        ('报_倒算', f'=N({r.helper("开账倒算")})', MONEY),
        ('报_未指定往来', f'=N({r.helper("未指定往来期初")})', MONEY),
        ('报_未指定借款', f'=N({r.helper("未指定借款期初")})', MONEY),
        ('报_开账资本', f'=N({r.helper("开账实收资本")})', MONEY),
        ('报_开账资产', f'=N({r.helper("开账资产")})', MONEY),
        ('报_开账负债', f'=N({r.helper("开账负债")})', MONEY),
        ('选月序', '=选年*12+选月', INT),
    ]
    hidden_names(ws, items, 'Y', 'Z')


def per(rng, lo, hi):
    """SUMIFS criteria: date in (lo, hi]"""
    return f'{rng},">"&{lo},{rng},"<="&{hi}'


def upto(rng, d):
    return f'{rng},"<="&{d}'


def money_text(x):
    return f'TEXT({x},"#,##0.00")'
