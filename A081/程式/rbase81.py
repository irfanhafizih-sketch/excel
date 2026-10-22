"""Shared pieces of the A081 report book: sheet names, short names for the entry-book ranges, 首页 selectors, the month grid."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout81 import *

HOME, LR, MR, BSH, KC, PDB, JGB, CC, LS, XSH, CGH, YFH, DZ, ZJB, FYF, SF, SFH, HTZ, CXQ, HZB, SM = (
    '首页', '利润表', '月度利润', '资产负债表', '库存表', '盘点表', '加工成本', '车次利润', '库存流水', '销售汇总', '采购汇总', '运费汇总',
    '往来对账', '资金报表', '费用分析', '税费试算', '税费汇总', '合同执行', '业务查询', '合作项目汇总', '使用说明')
DY, MD, PJD, WD = '动账源', '月度底稿', '项目底稿', '往来底稿'
REPORT_SHEETS = [HOME, LR, MR, BSH, KC, PDB, JGB, CC, LS, XSH, CGH, YFH, DZ, ZJB, FYF, SF, SFH, HTZ, CXQ, HZB, SM, DY, MD, PJD, WD]
HIDDEN = [DY, MD, PJD, WD]
D0 = 6                   # first data row of the hidden 底稿 sheets and of 库存流水 / 车次利润 (header on row 5)
NM = 60                  # 月度底稿: 60 months from 开账月 per company
NL = 8000                # 库存流水 capacity (inventory movements)
N_RB, N_JG, N_PD = RB1 - R0 + 1, JG1 - R0 + 1, PD1 - R0 + 1
DY_RB, DY_JG, DY_PD = 2, 5, 1            # movement slots per source row
DY_N = N_RB * DY_RB + N_JG * DY_JG + N_PD * DY_PD

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, 首页 selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (rb_type, zj_net, …) so the formulas stay small."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def at(self, sheet, ref):
        return self.X(sheet) + ref

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def rb(self, k): return self.n('rb', RB, RBc, k, R0, RB1)
    def jg(self, k): return self.n('jg', JG, JGc, k, R0, JG1)
    def pd(self, k): return self.n('pd', PD, PDc, k, R0, PD1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def ht(self, k): return self.n('ht', HT, HTc, k, R0, HT1)
    def jx(self, k): return self.n('jx', JX, FPc, k, R0, FP1)
    def xx(self, k): return self.n('xx', XX, FPc, k, R0, FP1)
    def gd(self, k): return self.n('gd', GD, GDc, k, R0, GD1)
    def hz(self, k): return self.n('hz', HZ, HZc, k, R0, HZ1)
    def wl(self, k): return self.n('wl', WL, WLc, k, R0, WL1)
    def lb(self, k): return self.n('lb', LB, LBc, k, R0, LB1)
    def mz(self, k): return self.n('mz', MZ, MZc, k, R0, MZ1)
    def qk(self, k): return self.n('qk', QC, QKc, k, R0, QK1)
    def qw(self, k): return self.n('qw', QC, QWc, k, R0, QW1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def emp(self, k): return self.n('emp', JC, EMPc, k, EMP0, EMP1)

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
    """首页 selectors (B4 年份, D4 月份, F4 公司) and derived cells (hidden Y/Z) with short names."""
    inp(ws, 4, 'B', 2026, INT)
    inp(ws, 4, 'D', 10, INT)
    inp(ws, 4, 'F', '合计')
    dv_list(ws, '2024,2025,2026,2027,2028,2029,2030,2031,2032', 'B4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'D4')
    nm('选年', f"'{HOME}'!$B$4")
    nm('选月', f"'{HOME}'!$D$4")
    nm('选司', f"'{HOME}'!$F$4")
    s = lambda k: r.setting(k)
    co = lambda k, c: r.cell(JC, COc[c], CO0 + k - 1)
    items = [
        ('本月', '=选年*100+选月', INT), ('年初月', '=选年*100+1', INT), ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=EOMONTH(DATE(选年,选月,1),0)', DATE), ('年初日', '=DATE(选年,1,1)', DATE),
        ('开账日', f'=IF(ISNUMBER({s("open")}),{s("open")},DATE(2026,1,1))', DATE),
        ('开账月', '=YEAR(开账日)*100+MONTH(开账日)', INT), ('开账序', '=YEAR(开账日)*12+MONTH(开账日)-1', INT),
        ('本月序', '=选年*12+选月-1', INT), ('年初序', '=选年*12', INT),
        ('c_le', '="<="&本月', None), ('c_lty', '="<"&年初月', None), ('c_gey', '=">="&年初月', None), ('c_ltm', '="<"&本月', None),
        ('集团名称', f'={s("name")}&""', None), ('制表', f'={s("maker")}&""', None), ('月份名', '=选年&"年"&选月&"月"', None),
        ('税率', f'=N({s("vat")})', '0%'), ('教育率', f'=N({s("edu")})', '0%'), ('地方教育率', f'=N({s("edu2")})', '0%'),
        ('印花率', f'=N({s("stamp")})', '0.000%'), ('印花采购比', f'=N({s("stamp_buy")})', '0%'), ('印花销售比', f'=N({s("stamp_sale")})', '0%'),
        ('小微额', f'=N({s("micro_inc")})', MONEY), ('小微人数', f'=N({s("micro_emp")})', INT), ('小微资产', f'=N({s("micro_asset")})', MONEY),
        ('小微税负', f'=N({s("micro_rate")})', '0%'), ('所得税率', f'=N({s("cit")})', '0%'),
        ('未开票计销项', f'=IF({s("unbilled")}="是",1,0)', INT),
    ]
    for k in range(1, N_CO + 1):
        items += [(f'司名{k}', f'={co(k, "name")}&""', None), (f'司往来{k}', f'={co(k, "party")}&""', None),
                  (f'城建{k}', f'=N({co(k, "city")})', '0%'), (f'减半{k}', f'=IF({co(k, "half")}="是",0.5,1)', None),
                  (f'人数{k}', f'=N({co(k, "emp")})', INT), (f'资产{k}', f'=N({co(k, "asset")})', MONEY)]
    items.append(('选司序', f'=IFERROR(MATCH(选司,{r.c(JC, COc["name"], CO0, CO0 + N_CO - 1)},0),0)', INT))
    items.append(('公司数', '=' + '+'.join(f'(司名{k}<>"")' for k in range(1, N_CO + 1)), INT))
    hidden_names(ws, items)
    dv_list(ws, f"='{HOME}'!$X$2:$X${2 + N_CO}", 'F4')
    for k in range(N_CO):
        helper(ws, 2 + k, 'X', f'=IF(司名{k + 1}="","（空）",司名{k + 1})')
    helper(ws, 2 + N_CO, 'X', '合计')
    ws.column_dimensions['X'].hidden = True


def co_name(k):
    return f'司名{k}'


def sel(parts):
    """value for the 首页 company from the per-company expressions (合计 = sum)"""
    return f'IF(选司序=0,{"+".join(parts)},CHOOSE(MAX(1,选司序),{",".join(parts)}))'


def months_head(ws, row, c0, helper_=False):
    for m in range(1, 13):
        h = head(ws, row, col(c0) + m - 1, m, helper=helper_)
        h.number_format = MONTH_HDR


def md_row(k, j):
    """月度底稿 row of company k (1..N_CO), month offset j (0..NM-1) from 开账月"""
    return D0 + (k - 1) * NM + j
