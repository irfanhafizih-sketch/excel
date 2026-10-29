"""Shared pieces of the A048 report book: sheet names, short names for the entry-book ranges, 首页 selectors
(起始日 C4, 截止日 C5, 查询年 C6, 项目筛选 C7, 上年 C8)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout48 import *
from presets48 import *

HOME, SR, CB, KC, YL, ZH, XL, YS, YF, GK, XC, JY, LR, SF, BM, LB = (
    '首页', '收入确认', '成本费用归集', '库存收发', '项目一览表', '本月账号汇总', '本年现金流量表', '应收账款', '应付账款', '挂靠项目',
    '项目成本', '经营报表', '利润表', '项目税负', '部门费用', '列表')
VISIBLE = [HOME, SR, CB, KC, YL, ZH, XL, YS, YF, GK, XC, JY, LR, SF, BM]
HIDDEN = [LB]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 4                   # first data row of the list reports (header on row 3)
N_HT, N_ZJ, N_GX, N_CZ = HT1 - R0 + 1, ZJ1 - R0 + 1, GX1 - R0 + 1, CZ1 - R0 + 1
N_AP = 200               # 应付账款 rows
NUM = '#,##0.####;[Red]-#,##0.####;"-"'
RATE = '0%;[Red]-0%;"-"'
PCT2 = '0.00%;[Red]-0.00%;"-"'
MONEY0 = '#,##0.00;[Red]-#,##0.00;""'

NAMES = {}               # short defined names (entry ranges, selectors)
PRINT = {}               # sheet -> print area formula (written after saving)


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


class R:
    """ranges of the entry book; each one gets a short defined name (zj_inc, ht_name, …) so the formulas stay small."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def cell(self, sheet, col_, row, absolute=True):
        return f"{self.X(sheet)}${col_}${row}" if absolute else f"{self.X(sheet)}{col_}{row}"

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def ht(self, k): return self.n('ht', HT, HTc, k, R0, HT1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def gx(self, k): return self.n('gx', GX, GXc, k, R0, GX1)
    def xx(self, k): return self.n('xx', XX, XXc, k, R0, XX1)
    def jx(self, k): return self.n('jx', JX, JXc, k, R0, JX1)
    def cz(self, k): return self.n('cz', CZ, CZc, k, R0, CZ1)
    def sp(self, k): return self.n('sp', SP, SPc, k, R0, SP1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])


def per(rng, lo, hi):
    """criteria pair: date range rng within [lo, hi] (both formulas)"""
    return f'{rng},">="&{lo},{rng},"<="&{hi}'


def before(rng, d):
    return f'{rng},"<"&{d}'


def upto(rng, d):
    return f'{rng},"<="&{d}'


def esc(x):
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def landscape(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def num_cell(ws, r, c, f, fmt=MONEY, bold=False):
    cell = plain(ws, r, c, f, fmt)
    if bold:
        cell.font = F_TOTAL
    return cell


def tot_cell(ws, r, c, f, fmt=MONEY):
    return total(ws, r, c, f, fmt)
