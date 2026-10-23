"""Shared pieces of the A080 report book: sheet names, short names for the entry-book ranges, 首页 selectors, the month grid."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout80 import *

HOME, YS, LR, XL, BSH, YGB, JYC, SPB, GZD, WLY, ZJB, FYF, TXM, GZH, SFC, SM = (
    '首页', '营收表', '利润表', '现金流量表', '资产负债表', '油罐进销存', '进油成本', '商品进销存', '挂账对账', '往来余额', '资金报表', '费用分析',
    '摊销明细', '工资汇总', '税费测算', '使用说明')
RD, JD, PDD, SD, MD, WD, CXD = '日报底稿', '进货底稿', '盘点底稿', '商品底稿', '月度底稿', '往来底稿', '查询底稿'
VISIBLE = [HOME, YS, LR, XL, BSH, YGB, JYC, SPB, GZD, WLY, ZJB, FYF, TXM, GZH, SFC, SM]
HIDDEN = [RD, JD, PDD, SD, MD, WD, CXD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
NM = 60                  # 月度底稿: 60 months from 开账月
N_RB, N_GA, N_JH, N_PD, N_SPJ, N_ZJ, N_FY, N_TZ, N_SB = (RB1 - R0 + 1, GA1 - R0 + 1, JH1 - R0 + 1, PD1 - R0 + 1, SPJ1 - R0 + 1,
                                                       ZJ1 - R0 + 1, FY1 - R0 + 1, TZ1 - R0 + 1, SB1 - R0 + 1)
N_WL, N_LB, N_SPZ = WL1 - R0 + 1, LB1 - R0 + 1, SPZ1 - R0 + 1
N_TK, N_NZ, N_PR, N_ACC, N_EMP, N_DT = TK1 - TK0 + 1, NZ1 - NZ0 + 1, PR1 - PR0 + 1, ACC1 - ACC0 + 1, EMP1 - EMP0 + 1, DT1 - DT0 + 1

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, 首页 selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (rb_qty, zj_inc, …) so the formulas stay small."""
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

    def rb(self, k): return self.n('rb', RB, RBc, k, R0, RB1)
    def ga(self, k): return self.n('ga', GA, GAc, k, R0, GA1)
    def jh(self, k): return self.n('jh', JH, JHc, k, R0, JH1)
    def pd(self, k): return self.n('pd', PD, PDc, k, R0, PD1)
    def spj(self, k): return self.n('spj', SPJ, SPJc, k, R0, SPJ1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def tz(self, k): return self.n('tz', TZ, TZc, k, R0, TZ1)
    def sb(self, k): return self.n('sb', SB, SBc, k, R0, SB1)
    def wl(self, k): return self.n('wl', WL, WLc, k, R0, WL1)
    def lb(self, k): return self.n('lb', LB, LBc, k, R0, LB1)
    def spz(self, k): return self.n('spz', SPZ, SPZc, k, R0, SPZ1)
    def tk(self, k): return self.n('tk', YG, TKc, k, TK0, TK1)
    def nz(self, k): return self.n('nz', YG, NZc, k, NZ0, NZ1)
    def pr(self, k): return self.n('pr', YG, PRc, k, PR0, PR1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def emp(self, k): return self.n('emp', JC, EMPc, k, EMP0, EMP1)
    def dt(self, k): return self.n('dt', JC, DTc, k, DT0, DT1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])


class Cols:
    """column letters of a hidden 底稿 sheet, assigned in order; every column also gets a defined name <prefix>_<key>."""
    def __init__(self, sheet, prefix, n_rows, start=1):
        self.sheet, self.prefix, self.r1 = sheet, prefix, D0 + n_rows - 1
        self.start = start
        self.m, self.i = {}, start

    def reset(self):
        self.m, self.i = {}, self.start

    def add(self, key):
        self.m[key] = CL(self.i)
        self.i += 1
        return self.m[key]

    def __getitem__(self, k):
        return self.m[k]

    def rng(self, k):
        return f'${self.m[k]}${D0}:${self.m[k]}${self.r1}'

    def nm(self, k):
        return nm(f'{self.prefix}_{k}', loc(self.sheet, self.m[k], D0, self.r1))


def hidden_names(ws, items, col_label='Y', col_value='Z', row0=2):
    """small helper cells (label in Y, value in Z, hidden) that get short names."""
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份) and derived cells (hidden Y/Z) with short names."""
    inp(ws, 4, 'B', 2026, INT)
    inp(ws, 4, 'D', 9, INT)
    dv_list(ws, '2024,2025,2026,2027,2028,2029,2030,2031,2032', 'B4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'D4')
    nm('选年', f"'{HOME}'!$B$4")
    nm('选月', f"'{HOME}'!$D$4")
    s = lambda k: r.setting(k)
    items = [
        ('本月', '=选年*100+选月', INT), ('年初月', '=选年*100+1', INT), ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=EOMONTH(DATE(选年,选月,1),0)', DATE), ('年初日', '=DATE(选年,1,1)', DATE),
        ('开账日', f'=IF(ISNUMBER({s("open")}),{s("open")},DATE(2026,1,1))', DATE),
        ('开账月', '=YEAR(开账日)*100+MONTH(开账日)', INT), ('开账序', '=YEAR(开账日)*12+MONTH(开账日)-1', INT),
        ('本月序', '=选年*12+选月-1', INT), ('年初序', '=选年*12', INT),
        ('年初点', '=MAX(年初序-1,开账序-1)', INT),                       # 年初 balances = end of this month index (开账序-1 = opening)
        ('年初点末', '=IF(年初点<开账序,开账日-1,DATE(INT(年初点/12),MOD(年初点,12)+2,0))', DATE),
        ('年初点月', '=IF(年初点<开账序,0,INT(年初点/12)*100+MOD(年初点,12)+1)', INT),
        ('站名', f'={s("name")}&""', None), ('制表', f'={r.cell(JC, "B", SET["maker"])}&""', None), ('月份名', '=选年&"年"&选月&"月"', None),
        ('税率', f'=N({s("vat")})', '0%'), ('附加率', f'=N({s("city")})+N({s("edu")})+N({s("edu2")})+N({s("sur")})', '0.0%'),
        ('估算口径', f'=IF({s("taxmode")}="估算",1,0)', INT), ('未申报计税', f'=IF({s("unrep")}="否",0,1)', INT),
        ('期初留抵', f'=N({s("credit0")})', MONEY), ('汽油换算', f'=N({s("l_gas")})', INT), ('柴油换算', f'=N({s("l_die")})', INT),
        ('差额提示', f'=N({s("diff_tip")})', MONEY), ('待到账期初', f'=N({s("pre_cash")})', MONEY),
        ('期初应交税费', f'=N({s("tax_open")})', MONEY), ('实收资本', f'=N({s("capital")})', MONEY),
        ('开账未分配', f"={r.cell(JC, 'B', RE_ROW)}", MONEY),
        ('账户期初合计', f'=SUM({r.acc("open")})', MONEY), ('欠薪期初', f'=SUM({r.emp("owe")})', MONEY),
        ('罐期初金额', f'=SUM({r.tk("v0")})', MONEY), ('商品期初金额', f'=SUM({r.spz("v0")})', MONEY),
        ('本月j', '=本月序-开账序', INT), ('年初j', '=年初序-开账序', INT),
    ]
    hidden_names(ws, items)


def mrow(j):
    """月度底稿 row of month offset j (0..NM-1) from 开账月"""
    return D0 + j


def months_head(ws, row, c0, helper_=False):
    for m in range(1, 13):
        h = head(ws, row, col(c0) + m - 1, m, helper=helper_)
        h.number_format = MONTH_HDR


def md(name, jexpr):
    """value of 月度底稿 column `name` at month offset jexpr; 0 outside the grid"""
    return f'IF(AND({jexpr}>=0,{jexpr}<{NM}),INDEX({name},{jexpr}+1),0)'


def md_sum(name, j0, j1):
    """sum of 月度底稿 column `name` for month offsets j0..j1 (clipped to the grid)"""
    return (f'IF(MIN({j1},{NM - 1})<MAX({j0},0),0,SUM(INDEX({name},MAX({j0},0)+1):INDEX({name},MIN({j1},{NM - 1})+1)))')
