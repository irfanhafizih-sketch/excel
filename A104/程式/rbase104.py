"""Shared pieces of the A104 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4 / 月 D4)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout104 import *
from presets104 import SYS

HOME, BS, PL, KB, PZ, OP, YS, KDZ, YF, GDZ, ZB, HB, SM = ('首页', '资产负债表', '利润表', '科目余额表', '记账凭证', '订单利润', '应收账款',
                                                       '客户对账单', '应付账款', '供应商对账单', '资金汇总', '汇兑损益', '使用说明')
YD, HX, DG, WL, DZ = '余额底稿', '汇兑底稿', '订单底稿', '往来底稿', '对账底稿'
VISIBLE = [HOME, BS, PL, KB, PZ, OP, YS, KDZ, YF, GDZ, ZB, HB, SM]
HIDDEN = [YD, HX, DG, WL, DZ]
REPORT_SHEETS = VISIBLE + HIDDEN
N_KM = KM1 - KM0 + 1
N_ACC = ACC1 - ACC0 + 1
DATE_CN = 'yyyy"年"m"月"d"日"'
FXF = '0.0000'

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (zj_v1, dd_post, …) so the formulas stay small"""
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
    def dd(self, k): return self.n('dd', DD, DDc, k, R0, DD1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def sg(self, k): return self.n('sg', SG, SGc, k, R0, SG1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def kh(self, k): return self.n('kh', KH, KHc, k, R0, KH1)
    def gy(self, k): return self.n('gy', GY, GYc, k, R0, GY1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def km(self, k): return self.n('km', KM, KMc, k, KM0, KM1)
    def hl(self, k): return self.n('hl', HL, HLc, k, HL0, HL1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (开账日, 截止, 最后年月 …)"""
        return self.cell(JC, HC, HROW[name])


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
        ('开账日期', f'=N({r.helper("开账日")})', DATE),
        ('开账ym', f'=N({r.helper("开账年月")})', INT),
        ('最后ym', f'=IF(N({r.helper("最后年月")})>0,N({r.helper("最后年月")}),开账ym)', INT),
        ('选年', f"=IF(AND(ISNUMBER('{HOME}'!$B$4),'{HOME}'!$B$4>=2000,'{HOME}'!$B$4<=2100),INT('{HOME}'!$B$4),INT(最后ym/100))", INT),
        ('选月', f"=IF(AND(ISNUMBER('{HOME}'!$D$4),'{HOME}'!$D$4>=1,'{HOME}'!$D$4<=12),INT('{HOME}'!$D$4),MOD(最后ym,100))", INT),
        ('c_y0', '=选年*100+1', INT),
        ('c_ym', '=选年*100+选月', INT),
        ('月末日', '=DATE(选年,选月+1,1)-1', DATE),
        ('月初日', '=DATE(选年,选月,1)', DATE),
        ('年初日', '=DATE(选年,1,1)', DATE),
        ('年前末', '=DATE(选年,1,1)-1', DATE),
        ('期初日', '=MAX(年初日,开账日期)', DATE),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f'=IF(TRIM({r.setting("name")}&"")="","{CO}",TRIM({r.setting("name")}&""))', None),
        ('制单人', f'=TRIM({r.setting("maker")}&"")', None),
        ('审核人', f'=TRIM({r.setting("checker")}&"")', None),
        ('录入截止', f'=N({r.helper("截止")})', DATE),
    ]
    hidden_names(ws, items, 'Y', 'Z')


def money_text(x):
    return f'TEXT({x},"#,##0.00")'
