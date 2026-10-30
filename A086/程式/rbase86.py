"""Shared pieces of the A086 report book: sheet names, short names for the entry-book ranges, 首页 selectors
(年 B4, 月 D4, 起始日期 F4, 截止日期 H4)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout86 import *

HOME, LS, XM, XH, JSB, SST, YH, DC, GZ = ('首页', '每日流水明细', '线路明细', '线路汇总', '运费结算表', '实收统计', '月度汇总表',
                                         '单车月度汇总表', '司机工资汇总')
TD, FD, SD, LB = '车次底稿', '费用底稿', '收款底稿', '列表'
VISIBLE = [HOME, LS, XM, XH, JSB, SST, YH, DC, GZ]
HIDDEN = [TD, FD, SD, LB]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                                        # first data row of the hidden 底稿 sheets (header on row 5)
N_YS, N_FY, N_SS = YS1 - YS0 + 1, FY1 - R0 + 1, SS1 - R0 + 1
N_CL, N_XL, N_OB, N_DR = CL1 - CL0 + 1, XL1 - XL0 + 1, OB1 - OB0 + 1, DR1 - DR0 + 1
NUM2 = '#,##0.00;[Red]-#,##0.00;"-"'
TON = '#,##0.00;[Red]-#,##0.00;"-"'
YMD = 'yy.m.d'
DEFAULT_CO = '重卡运输车队'

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at
PRINT = {}               # sheet -> print area formula (ends at a row worked out by a formula; written after saving)


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (ys_due, ss_cash, …) so the formulas stay small."""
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

    def ys(self, k): return self.n('ys', YS, YSc, k, YS0, YS1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def ss(self, k): return self.n('ss', SS, SSc, k, R0, SS1)
    def cl(self, k): return self.n('cl', JC, CLc, k, CL0, CL1)
    def js(self, k): return self.n('js', JC, JSc, k, JS0, JS1)
    def xl(self, k): return self.n('xl', JC, XLc, k, XL0, XL1)
    def ob(self, k): return self.n('ob', JC, JHc, k, OB0, OB1)

    def dr(self):
        return nm('dr_drv', self.c(JC, JHc['drv'], DR0, DR1))

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def misc(self, row):
        return self.cell(JC, JHc['misc'], row)


def hidden_names(ws, items, col_label, col_value, row0=2):
    """small helper cells (label / value, hidden columns) that get short names."""
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份: empty = the month of the last trip; F4 起始日期, H4 截止日期: empty = that month)."""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    inp(ws, 4, 'F', None, DATE)
    inp(ws, 4, 'H', None, DATE)
    h = lambda c: f"'{HOME}'!${c}$4"
    items = [
        ('对账日', f'=IF(ISNUMBER({r.misc(5)}),{r.misc(5)},TODAY())', DATE),
        ('末运输日', f"=MAX({r.ys('date_u')})", DATE),
        ('末收款日', f"=MAX({r.ss('date_u')})", DATE),
        ('参照日', '=IF(末运输日>0,末运输日,对账日)', DATE),
        ('选年', f'=IF(ISNUMBER({h("B")}),INT({h("B")}),YEAR(参照日))', INT),
        ('选月', f'=IF(ISNUMBER({h("D")}),MIN(12,MAX(1,INT({h("D")}))),IF(选年=YEAR(参照日),MONTH(参照日),12))', INT),
        ('选月键', '=选年*100+选月', INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('年末', '=DATE(选年,12,31)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('期起', f'=IF(ISNUMBER({h("F")}),INT({h("F")}),月初)', DATE),
        ('期止', f'=IF(ISNUMBER({h("H")}),INT({h("H")}),月末)', DATE),
        ('期间文字', '=TEXT(期起,"yyyy年m月d日")&"～"&TEXT(期止,"yyyy年m月d日")', None),
        ('公司名', f"=IF(TRIM({r.setting('name')}&\"\")=\"\",\"{DEFAULT_CO}\",TRIM({r.setting('name')}&\"\"))", None),
    ]
    hidden_names(ws, items, 'Y', 'Z')


def per(rng, lo, hi):
    """SUMIFS / COUNTIFS criteria: date between lo and hi (both included)"""
    return f'{rng},">="&{lo},{rng},"<="&{hi}'


def esc(x):
    """lookup value with Excel wildcards switched off (only for MATCH on this book's own ranges)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def nz(x):
    return f'IF(N({x})=0,"",{x})'


def landscape(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def lined(ws, rng, flag):
    """listing rows: borders only on the rows in use (conditional formatting)"""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[flag], border=BORDER))


def bold_rows(ws, rng, flag):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[flag], font=F_TOTAL, fill=FILL_TOTAL, border=BORDER))


def nob(c):
    c.border = Border()
    return c
