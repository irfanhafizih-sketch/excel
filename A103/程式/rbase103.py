"""Shared pieces of the A103 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4)."""
from common import *
from layout103 import *

HOME, SY, ZC, TJ, LY, BB, DB, CB, YSK, DZD, YFK, ZB, SM = ('首页', '损益表', '资产负债表', '运输统计表', '路线盈亏', '损益两平分析',
                                                         '燃油电动对比', '车辆成本', '应收账款', '客户对账单', '应付账款', '资金汇总', '使用说明')
MD, VD, LD, WD, DZ = '月度底稿', '车辆底稿', '线路底稿', '往来底稿', '对账底稿'
VISIBLE = [HOME, SY, ZC, TJ, LY, BB, DB, CB, YSK, DZD, YFK, ZB, SM]
HIDDEN = [MD, VD, LD, WD, DZ]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
N_XL, N_CL, N_YS, N_ZJ, N_FY = XL1 - R0 + 1, CL1 - R0 + 1, YS1 - R0 + 1, ZJ1 - R0 + 1, FY1 - R0 + 1
N_KH, N_GY = KH1 - R0 + 1, GY1 - R0 + 1
N_ACC, N_CAT, N_HW = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1, HW1 - HW0 + 1
DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = '0"月"'

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (ys_rev, zj_net, …) so the formulas stay small"""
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

    def xl(self, k): return self.n('xl', XL, XLc, k, R0, XL1)
    def yj(self, k): return self.n('yj', YJ, YJc, k, R0, YJ1)
    def cl(self, k): return self.n('cl', CL, CLc, k, R0, CL1)
    def ys(self, k): return self.n('ys', YS, YSc, k, R0, YS1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def kh(self, k): return self.n('kh', KH, KHc, k, R0, KH1)
    def gy(self, k): return self.n('gy', GY, GYc, k, R0, GY1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, CATc, k, CAT0, CAT1)
    def hw(self, k): return self.n('hw', JC, HWc, k, HW0, HW1)
    def ep(self, k): return self.n('ep', JC, EPc, k, EP0, EP1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def open0(self, k):
        return self.cell(JC, 'B', OPEN0[k])

    def hset(self, name):
        return self.cell(JC, HC, 5 + HSET.index(name))

    def unit(self, k):
        return self.cell(JC, UNc['idx'], UNR[k])

    def at(self, sheet, col_, row):
        """one cell of the entry book, absolute (a relative one would become a shared formula that LibreOffice cannot follow
        through the link)"""
        return f"{self.X(sheet)}${col_}${row}"


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份; empty = 录入本截止日期那个月) and derived cells with short names"""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, MONTH_CN)
    items = [
        ('开账日期', f'=N({r.hset("开账日")})', DATE),
        ('录入截止', f'=N({r.hset("截止")})', DATE),
        ('开账月序', f'=N({r.hset("开账月")})', INT),
        ('分摊方式', f'=N({r.hset("分摊码")})', INT),
        ('管理分摊方式', f'=N({r.hset("管理分摊码")})', INT),
        ('每车管理费用', f'=N({r.hset("每车管理费")})', MONEY),
        ('选年', f"=IF(AND(ISNUMBER('{HOME}'!$B$4),N('{HOME}'!$B$4)>=2000),INT('{HOME}'!$B$4),YEAR(IF(录入截止>0,录入截止,TODAY())))", INT),
        ('选月', (f"=IF(AND(ISNUMBER('{HOME}'!$D$4),N('{HOME}'!$D$4)>=1,N('{HOME}'!$D$4)<=12),INT('{HOME}'!$D$4),"
                f"MONTH(IF(录入截止>0,录入截止,TODAY())))"), INT),
        ('年初序', '=选年*12+1', INT),
        ('本月序', '=选年*12+选月', INT),
        ('年初点', '=MAX(年初序-1,开账月序-1)', INT),
        ('月初日', '=DATE(选年,选月,1)', DATE),
        ('月末日', '=DATE(选年,选月+1,1)-1', DATE),
        ('年初日', '=DATE(选年,1,1)', DATE),
        ('期间', '=选年&"年"&选月&"月（本年＝1～"&选月&"月）"', None),
        ('公司名', f'=IF(TRIM({r.setting("name")}&"")="","{CO}",TRIM({r.setting("name")}&""))', None),
    ]
    for k, _, _ in UNIT_ITEMS:
        items.append((f'结算_{k}', f'=N({r.unit(k)})', INT))
    hidden_names(ws, items, 'Y', 'Z')


def money_text(x):
    return f'TEXT({x},"#,##0.00")'
