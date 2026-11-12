"""Shared pieces of the A079 report book: sheet names, short names for the entry-book ranges, 首页 selectors."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout79 import *

HOME, LR, MR, BSH, ZY, QD_V, YSF, GYD, FYF, LYM, JXC, DBS, ZJT, CX, SM = (
    '首页', '利润表', '月度利润', '资产负债表', '资金余额表', '收银到账核对', '应收应付汇总', '供应商对账表', '费用分析', '联营毛利', '进销存',
    '调拨报损领用', '折旧摊销', '流水查询', '使用说明')
MD, KD, QD, AD, WD, CD = '月度底稿', '库存底稿', '渠道底稿', '资产底稿', '往来底稿', '查询底稿'
REPORT_SHEETS = [HOME, LR, MR, BSH, ZY, QD_V, YSF, GYD, FYF, LYM, JXC, DBS, ZJT, CX, SM, MD, KD, QD, AD, WD, CD]
HIDDEN = [MD, KD, QD, AD, WD, CD]
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, 首页 selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (zj_a1, sk_rev, …) so the formulas stay small."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def at(self, sheet, ref):
        return self.X(sheet) + ref

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def jh(self, k): return self.n('jh', JH, JHc, k, R0, JH1)
    def ly(self, k): return self.n('ly', LY, LYc, k, R0, LY1)
    def db(self, k): return self.n('db', DB, DBc, k, R0, DB1)
    def bs(self, k): return self.n('bs', BS, BSc, k, R0, BS1)
    def kc(self, k): return self.n('kc', KC, KCc, k, R0, KC1)
    def py(self, k): return self.n('py', PY, PYc, k, R0, PY1)
    def lq(self, k): return self.n('lq', LQ, LQc, k, R0, LQ1)
    def yk(self, k): return self.n('yk', YK, YKc, k, R0, YK1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def gd(self, k): return self.n('gd', GD, GDc, k, R0, GD1)
    def tx(self, k): return self.n('tx', TX, TXc, k, R0, TX1)
    def qw(self, k): return self.n('qw', QW, QWc, k, R0, QW1)
    def wl(self, k): return self.n('wl', WL, WLc, k, R0, WL1)
    def lb(self, k): return self.n('lb', LB, LBc, k, R0, LB1)

    def dz(self, k):
        cols = dict(DZc, **DZ_AFTER)
        return self.n('dz', DZ, cols, k, DZ0, DZ1)

    def sk(self, k):
        if k.startswith('g') and k[1:].isdigit():
            return nm(f'sk_{k}', self.c(SK, CL(CI(SKc['g0']) + int(k[1:]) - 1), R0, SK1))
        cols = dict(SKc, **SK_AFTER)
        return self.n('sk', SK, cols, k, R0, SK1)

    def acc(self, k):
        return self.n('acc', JC, ACCc, k, ACC0, ACC1)


class Cols:
    """column letters of a hidden 底稿 sheet, assigned in order; every column also gets a defined name <prefix>_<key>."""
    def __init__(self, sheet, prefix, n_rows):
        self.sheet, self.prefix, self.r1 = sheet, prefix, D0 + n_rows - 1
        self.m, self.i = {}, 1

    def reset(self):
        self.m, self.i = {}, 1

    def add(self, key):
        self.m[key] = CL(self.i)
        self.i += 1
        return self.m[key]

    def __getitem__(self, k):
        return self.m[k]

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
    """首页 selectors (B4 年份, D4 月份, F4 门店) and derived cells (hidden Y/Z) with short names."""
    inp(ws, 4, 'B', 2026, INT)
    inp(ws, 4, 'D', 10, INT)
    inp(ws, 4, 'F', '合计')
    dv_list(ws, '2024,2025,2026,2027,2028,2029,2030,2031,2032', 'B4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'D4')
    nm('选年', f"'{HOME}'!$B$4")
    nm('选月', f"'{HOME}'!$D$4")
    nm('选店', f"'{HOME}'!$F$4")
    jc = lambda row, c='B': r.at(JC, f'${c}${row}')
    items = [
        ('本月', '=选年*100+选月', INT), ('年初月', '=选年*100+1', INT), ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=EOMONTH(DATE(选年,选月,1),0)', DATE), ('年初日', '=DATE(选年,1,1)', DATE),
        ('开账日', f'=N({jc(SET["open"])})', DATE), ('开账月', '=IF(开账日>0,YEAR(开账日)*100+MONTH(开账日),0)', INT),
        ('开账月序', f'=N({jc(SET["open"], "C")})', INT), ('本月序', '=选年*12+选月-1', INT), ('年初序', '=选年*12', INT),
        ('年初点', '=MAX(年初序-1,开账月序-1)', INT),
        ('c_le', '="<="&本月', None), ('c_lty', '="<"&年初月', None), ('c_gey', '=">="&年初月', None), ('c_ltm', '="<"&本月', None),
        ('公司名称', f'={jc(SET["name"])}&""', None), ('制表', f'={jc(SET["maker"])}&""', None),
        ('联营总额', f'=IF({jc(SET["ly"])}="{LY_MODES[1]}",0,1)', INT), ('月份名', '=选年&"年"&选月&"月"', None),
    ]
    for k in range(1, N_ST + 1):
        items.append((f'店名{k}', f'={r.at(JC, "$" + STc["name"] + "$" + str(ST0 + k - 1))}&""', None))
    items.append(('选店序', f'=IFERROR(MATCH(选店,{r.at(JC, "$" + STc["name"] + "$" + str(ST0) + ":$" + STc["name"] + "$" + str(ST0 + N_ST - 1))},0),0)', INT))
    hidden_names(ws, items)
    dv_list(ws, f"='{HOME}'!$X$2:$X${2 + N_ST}", 'F4')
    for k in range(N_ST):
        helper(ws, 2 + k, 'X', f'=店名{k + 1}')
    helper(ws, 2 + N_ST, 'X', '合计')
    ws.column_dimensions['X'].hidden = True


def months_head(ws, row, c0, helper_=False):
    for m in range(1, 13):
        h = head(ws, row, col(c0) + m - 1, m, helper=helper_)
        h.number_format = MONTH_HDR
