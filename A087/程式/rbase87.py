"""Shared pieces of the A087 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout87 import *

HOME, LR, YW, YD, ZC, DLR, YS, KF, WL, ZB, FT, FPH, CX, SM = (
    '首页', '利润表', '业务线经营', '月度利润', '资产负债表', '订单利润', '应收账款', '客户分析', '往来余额', '资金报表', '共同费用分摊',
    '发票汇总', '利润与现金差异', '使用说明')
MDG, ODG, WDG, UDG, KDG, ZDG = '月度底稿', '订单底稿', '往来底稿', '单位底稿', '客户底稿', '资金底稿'
VISIBLE = [HOME, LR, YW, YD, ZC, DLR, YS, KF, WL, ZB, FT, FPH, CX, SM]
HIDDEN = [MDG, ODG, WDG, UDG, KDG, ZDG]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
N_DD, N_FY, N_ZJ, N_FP, N_QC, N_DW = DD1 - R0 + 1, FY1 - R0 + 1, ZJ1 - R0 + 1, FP1 - R0 + 1, QC1 - R0 + 1, DW1 - R0 + 1
N_ACC = AC1 - AC0 + 1
N_ORD = 3000             # 订单底稿 rows (distinct 订单号)
N_PAIR = 2000            # 客户×店铺
N_CUS = 1500             # 客户
LIST_ORD = 2000          # 订单利润 list rows
LIST_AR = 1500           # 应收账款 list rows
N_MON = 60               # 共同费用分摊：开账起 60 个月
DATE_CN = 'yyyy"年"m"月"d"日"'
NUM = '#,##0.####;[Red]-#,##0.####;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
K = KIND
BUCKETS = LINES + [COMMON, '待分配']                 # 月度底稿 buckets 1..6 (业务线 1..4, 共同 5, 待分配 6)

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at
PRINT = {}               # sheet -> print area formula (ends at a row worked out by a formula; written after saving)


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (zj_own, dd_amt, …) so the formulas stay small."""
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

    def dd(self, k): return self.n('dd', DD, DDc, k, R0, DD1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fp(self, k): return self.n('fp', FP, FPc, k, R0, FP1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def xp(self, k): return self.n('xp', XP, XPc, k, R0, XP1)
    def jp(self, k): return self.n('jp', JP, JPc, k, R0, JP1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def acc(self, k): return self.n('acc', JC, dict(ACc, **ACh), k, AC0, AC1)
    def ft(self, k): return self.n('ft', JC, dict(FTc, **FTh), k, FT0, FT1)
    def bl(self, k): return self.n('bl', JC, BLc, k, BL0, BL1)
    def cp(self, k): return self.n('cp', JC, CPc, k, CP0, CP1)
    def sh(self, k): return self.n('sh', JC, dict(SHc, **SHh), k, SH0, SH1)
    def pf(self, k): return self.n('pf', JC, PFc, k, PF0, PF1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def jch(self, row):
        return self.cell(JC, JCh['open'], row)

    def tip(self, sheet):
        return {DD: self.dd, FY: self.fy, ZJ: self.zj, FP: self.fp, QC: self.qc, XP: self.xp, JP: self.jp, DW: self.dw}[sheet]('tip')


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
    """首页 selectors (B4 年份, D4 月份; empty = the year / month of the last row) and derived cells with short names."""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    s = lambda k: r.setting(k)
    items = [
        ('开账日期', f"=IF(ISNUMBER({r.jch(5)}),{r.jch(5)},DATE(2026,11,1))", DATE),
        ('税费口径', f"=IF(N({r.jch(6)})=2,2,1)", INT),
        ('应收逾期天', f"=IF(N({r.jch(7)})>0,N({r.jch(7)}),90)", INT),
        ('已结账日', f"=N({r.jch(8)})", DATE),
        ('最后记录日', f"=MAX(开账日期,N({r.jch(9)}))", DATE),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(最后记录日))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(最后记录日),MONTH(最后记录日),12))", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('年初日', '=MAX(年初-1,开账日期-1)', DATE),               # the 年初 column: the day before 年初, not before 开账
        ('年月码', '=选年*100+选月', INT),
        ('年初码', '=选年*100+1', INT),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f"=IF(TRIM({s('name')}&\"\")=\"\",\"{CO}\",TRIM({s('name')}&\"\"))", None),
        ('月序', '=(选年-YEAR(开账日期))*12+选月-MONTH(开账日期)+1', INT),          # 开账 month = 1
        ('年前月序', '=(选年-YEAR(开账日期))*12+1-MONTH(开账日期)', INT),           # months before 选年 (0 when 开账 in 选年)
    ]
    hidden_names(ws, items, 'Y', 'Z')


def per(rng, lo, hi):
    """SUMIFS / COUNTIFS criteria: between lo and hi (both included)"""
    return f'{rng},">="&{lo},{rng},"<="&{hi}'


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
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def chooser(texts, x):
    """CHOOSE(x, "a", "b", …) for a code that starts at 1"""
    return f'CHOOSE({x},{",".join(chr(34) + t + chr(34) for t in texts)})'
