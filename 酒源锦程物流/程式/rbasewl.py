"""Shared pieces of the report book (报表本): sheet names, short names for the entry-book ranges, 首页 selectors
(年 B4, 月 D4, 公司 F4)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layoutwl import *

HOME, JSD, JSB, YFD, YH, DC, GZH, GZN, LR, NR, RSM = ('首页', '运费结算单', '运费结算表', '应付对账单', '月度汇总表', '单车月度汇总表',
                                                     '司机工资汇总', '司机工资年度汇总', '月度利润表', '年度利润表', '报表说明')
TD, JD, LB = '车次底稿', '对账底稿', '列表'
VISIBLE = [HOME, JSD, JSB, YFD, YH, DC, GZH, GZN, LR, NR, RSM]
HIDDEN = [TD, JD, LB]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                                        # first data row of the hidden 底稿 sheets (header on row 5)
N_YS, N_FY, N_ZJ = YS1 - R0 + 1, FY1 - R0 + 1, ZJ1 - R0 + 1
N_GS, N_CL, N_DR, N_DW, N_ZH = GS1 - GS0 + 1, CL1 - CL0 + 1, DR1 - DR0 + 1, DW1 - DW0 + 1, ZH1 - ZH0 + 1
N_GJ = N_DR * NM
NUM2 = '#,##0.00;[Red]-#,##0.00;"-"'
TON = '#,##0.00##;[Red]-#,##0.00##;"-"'
YMD = 'yyyy-mm-dd'

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at
PRINT = {}               # sheet -> print area formula (ends at a row worked out by a formula; written after saving)


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (ys_amt, zj_net, …) so the formulas stay small."""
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

    def ys(self, k): return self.n('ys', YS, YSc, k, R0, YS1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def gz(self, k): return self.n('gz', GZB, GZc, k, R0, GZ1)
    def gj(self, k): return self.n('gj', GJ, GJc, k, GJ0, GJ0 + N_GJ - 1)
    def gs(self, k): return self.n('gs', JC, GSc, k, GS0, GS1)
    def cl(self, k): return self.n('cl', JC, CLc, k, CL0, CL1)
    def dr(self, k): return self.n('dr', JC, DRc, k, DR0, DR1)
    def dw(self, k): return self.n('dw', JC, DWc, k, DW0, DW1)
    def zh(self, k): return self.n('zh', JC, ZHc, k, ZH0, ZH1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])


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
    """首页 selectors: B4 年份, D4 月份 (empty = the month of the last record), F4 公司 (empty = 全部)."""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    inp(ws, 4, 'F', None)
    h = lambda c: f"'{HOME}'!${c}$4"
    last = f"MAX({r.ys('du')},{r.fy('du')},{r.zj('du')})"
    items = [
        ('开账', f"=N({r.setting('open')})", YMD),
        ('末记录日', f'={last}', YMD),
        ('参照日', '=IF(末记录日>0,末记录日,TODAY())', YMD),
        ('选年', f'=IF(ISNUMBER({h("B")}),INT({h("B")}),YEAR(参照日))', INT),
        ('选月', f'=IF(ISNUMBER({h("D")}),MIN(12,MAX(1,INT({h("D")}))),IF(选年=YEAR(参照日),MONTH(参照日),12))', INT),
        ('选月键', '=选年*100+选月', INT),
        ('年初', '=DATE(选年,1,1)', YMD),
        ('月初', '=DATE(选年,选月,1)', YMD),
        ('月末', '=DATE(选年,选月+1,0)', YMD),
        ('年初键', '=选年*100+1', INT),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司选', f"=IF(TRIM({h('F')}&\"\")=\"\",0,IFERROR(MATCH({esc(tr(h('F')))},lb_co,0),-1))", INT),
        ('公司lo', '=IF(公司选=0,0,公司选)', INT),
        ('公司hi', '=IF(公司选=0,999,公司选)', INT),
        ('公司文字', f"=IF(公司选=0,\"全部公司\",IF(公司选<0,\"（公司不在清单）\",INDEX(lb_co,公司选)))", None),
        ('公司名', f"=IF(TRIM({r.setting('name')}&\"\")=\"\",\"{CO}\",TRIM({r.setting('name')}&\"\"))", None),
        ('选月序', '=(选年-YEAR(开账))*12+选月-MONTH(开账)', INT),
        ('起征点', f"=N({r.setting('taxbase')})", INT),
        ('工资截止', f"=N({r.setting('cut')})", INT),
        ('工资起', '=IF(选月序<=0,开账,DATE(选年,选月,工资截止+1))', YMD),
        ('工资止', '=DATE(选年,选月+1,工资截止)', YMD),
        ('参照工资月', '=MAX(YEAR(开账)*100+MONTH(开账),YEAR(参照日-工资截止)*100+MONTH(参照日-工资截止))', INT),
        ('税率', f"=N({r.setting('cit')})", '0%'),
    ]
    hidden_names(ws, items, 'Y', 'Z')


def co(prefix_range):
    """SUMIFS / COUNTIFS criteria: company index within the 首页 selection"""
    return f'{prefix_range},">="&公司lo,{prefix_range},"<="&公司hi'


def per(rng, lo, hi):
    """criteria: value between lo and hi (both included)"""
    return f'{rng},">="&{lo},{rng},"<="&{hi}'


def esc(x):
    """lookup value with Excel wildcards switched off (only for MATCH on this book's own ranges)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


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
