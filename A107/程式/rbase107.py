"""Shared pieces of the A107 report book: sheet names, short names for the entry-book ranges, 首页 selectors (B4 年份, D4 月份,
F4 门店／总部／合计). Units: 1..12 = the stores, 13 = 总部; 选店序 0 = 合计."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout107 import *

HOME, LR, MR, BSH, XS, JXC, FYF, GZH, QDV, YF, DZD, ZB, ZJT, SM = (
    '首页', '门店利润表', '月度利润', '门店资产负债表', '销售分析', '进销存与毛利', '费用分析', '工资汇总', '收银到账核对', '应付供应商',
    '供应商对账单', '资金汇总', '折旧摊销', '使用说明')
MD, KD, FT, QD, WD, AD, CD = '月度底稿', '库存底稿', '分摊底稿', '渠道底稿', '往来底稿', '资产底稿', '查询底稿'
VISIBLE = [HOME, LR, MR, BSH, XS, JXC, FYF, GZH, QDV, YF, DZD, ZB, ZJT, SM]
HIDDEN = [MD, KD, FT, QD, WD, AD, CD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
UNITS = list(range(1, HQ + 1))
DATE_CN = 'yyyy"年"m"月"d"日"'

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


def uname(u):
    """the 首页 short name of unit u's name (店名1..店名12, 总部)"""
    return f'店名{u}' if u <= N_ST else f'"{PUB}"'


class R:
    """ranges of the entry book; each one gets a short defined name (zj_net, sk_rev, …) so the formulas stay small"""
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
    def sk(self, k): return self.n('sk', SK, SKc, k, R0, SK1)
    def zf(self, k): return self.n('zf', ZF, ZFc, k, R0, ZF1)
    def fl(self, k): return self.n('fl', FL, FLc, k, R0, FL1)
    def jh(self, k): return self.n('jh', JH, JHc, k, R0, JH1)
    def ly(self, k): return self.n('ly', LY, LYc, k, R0, LY1)
    def dz(self, k): return self.n('dz', DZ, DZc, k, DZ0, DZ1)
    def db(self, k): return self.n('db', DB, DBc, k, R0, DB1)
    def bs(self, k): return self.n('bs', BS, BSc, k, R0, BS1)
    def kc(self, k): return self.n('kc', KC, KCc, k, R0, KC1)
    def yk(self, k): return self.n('yk', YK, YKc, k, R0, YK1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def yg(self, k): return self.n('yg', YG, YGc, k, R0, YG1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def gd(self, k): return self.n('gd', GD, GDc, k, R0, GD1)
    def tx(self, k): return self.n('tx', TX, TXc, k, R0, TX1)
    def wl(self, k): return self.n('wl', WL, WLc, k, R0, WL1)
    def lb(self, k): return self.n('lb', LB, LBc, k, R0, LB1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def st(self, k): return self.n('mst', JC, STc, k, ST0, ST1)

    def rt(self, k):
        """分摊比例表: 'mi' (month index, -1 = not used) or store k's ratio column"""
        col_ = RTc['mi'] if k == 'mi' else rt_col(k)
        return nm(f'rt_{k}', self.c(JC, col_, RT0, RT1))

    def qc(self, item, u):
        """期初余额 item (name) of unit u"""
        return self.at(QC, f'${qc_col(u)}${QC0 + [x[0] for x in QC_ITEMS].index(item)}')

    def qc_all(self, item):
        r = QC0 + [x[0] for x in QC_ITEMS].index(item)
        return self.at(QC, f'${QC_TOT}${r}')

    def setting(self, key, col_='B'):
        return self.at(JC, f'${col_}${SET[key]}')


class Cols:
    """column letters of a hidden 底稿 sheet, given out in order; every column also gets a defined name <prefix>_<key>"""
    def __init__(self, sheet, prefix, n_rows, start=1):
        self.sheet, self.prefix, self.r1, self.start = sheet, prefix, D0 + n_rows - 1, start
        self.m, self.i = {}, start

    def reset(self):
        self.m, self.i = {}, self.start

    def add(self, key):
        self.m[key] = CL(self.i)
        self.i += 1
        return self.m[key]

    def __getitem__(self, k):
        return self.m[k]

    def nm(self, k):
        return nm(f'{self.prefix}_{k}', loc(self.sheet, self.m[k], D0, self.r1))


def hidden_names(ws, items, col_label='Y', col_value='Z', row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份, F4 门店) and derived cells (hidden Y/Z) with short names"""
    inp(ws, 4, 'B', None, INT)
    inp(ws, 4, 'D', None, INT)
    inp(ws, 4, 'F', None)
    dv_list(ws, '2024,2025,2026,2027,2028,2029,2030,2031,2032', 'B4')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'D4')
    jc = lambda c, row: r.at(JC, f'${c}${row}')
    b4, d4, f4 = f"'{HOME}'!$B$4", f"'{HOME}'!$D$4", f"'{HOME}'!$F$4"
    items = [
        # 年份、月份空着＝最后一笔记录（资金流水、销售汇总，不晚于今天）那个月；门店空着＝合计
        ('最后记录日', f'=MAX(0,_xlfn.MAXIFS({r.zj("date")},{r.zj("date")},"<="&TODAY()),_xlfn.MAXIFS({r.sk("date")},{r.sk("date")},"<="&TODAY()))', DATE),
        ('选年', f'=IF(ISNUMBER({b4}),INT({b4}),IF(最后记录日>0,YEAR(最后记录日),YEAR(TODAY())))', INT),
        ('选月', f'=IF(ISNUMBER({d4}),MAX(1,MIN(12,INT({d4}))),IF(最后记录日>0,MONTH(最后记录日),MONTH(TODAY())))', INT),
        ('选店', f'=IF(TRIM({f4}&"")="","{TOT}",TRIM({f4}&""))', None),
        ('本月', '=选年*100+选月', INT), ('年初月', '=选年*100+1', INT), ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=EOMONTH(DATE(选年,选月,1),0)', DATE), ('年初日', '=DATE(选年,1,1)', DATE),
        ('上月', '=IF(选月=1,(选年-1)*100+12,选年*100+选月-1)', INT), ('去年同月', '=(选年-1)*100+选月', INT),
        ('报_开账日', f'=N({jc("B", SET["open"])})', DATE), ('开账月', f'=N({jc("C", SET["maker"])})', INT),
        ('报_开账序', f'=N({jc("C", SET["open"])})', INT), ('本月序', '=选年*12+选月-1', INT), ('年初序', '=选年*12', INT),
        ('年初点', '=MAX(年初序-1,报_开账序-1)', INT),
        ('c_le', '="<="&本月', None), ('c_lty', '="<"&年初月', None), ('c_gey', '=">="&年初月', None), ('c_ltm', '="<"&本月', None),
        ('公司名称', f'=IF(TRIM({jc("B", SET["name"])}&"")="","{CO}",TRIM({jc("B", SET["name"])}&""))', None),
        ('制表', f'={jc("B", SET["maker"])}&""', None),
        ('报_联营总额', f'=N({jc("C", SET["ly"])})', INT), ('报_按销售额', f'=N({jc("C", SET["alloc"])})', INT),
        ('月份名', '=选年&"年"&选月&"月"', None), ('报_门店数', f'=N({jc(STc["ke"], ST1)})', INT),
    ]
    for k in range(1, N_ST + 1):
        items.append((f'店名{k}', f'={jc(STc["name"], ST0 + k - 1)}&""', None))
    items += [('选店序', f"=IF(选店=\"{TOT}\",0,IFERROR(MATCH(选店,'{HOME}'!$W$2:$W${2 + N_ST},0),0))", INT),
              ('选店crit', '=IF(选店序=0,">0",选店序)', None),
              ('窗口外', f'=IF(OR(本月序<报_开账序,本月序>报_开账序+{WIN - 1}),1,0)', INT)]
    hidden_names(ws, items)
    # W2..W14: positional unit names (店名1..12, 总部) for 选店序; X2..: the drop-down (合计, stores, 总部)
    for u in UNITS:
        helper(ws, 1 + u, 'W', f'={uname(u)}' if u <= N_ST else PUB)
    helper(ws, 2, 'X', TOT)
    for i in range(N_ST + 1):
        helper(ws, 3 + i, 'X', f'={r.at(JC, "$" + STc["list"] + "$" + str(ST0 + i))}&""')
    nm('单位名', f"'{HOME}'!$W$2:$W${1 + HQ}")
    dv_list(ws, f"=OFFSET('{HOME}'!$X$2,0,0,报_门店数+2,1)", 'F4')
    for c in ('W', 'X'):
        ws.column_dimensions[c].hidden = True


def months_head(ws, row, c0, helper_=False):
    for m in range(1, 13):
        h = head(ws, row, col(c0) + m - 1, m, helper=helper_)
        h.number_format = MONTH_HDR


def unit_heads(ws, row, c0, with_total=True, suffix=''):
    """column heads: 12 store names, 总部, (合计) from column c0"""
    for u in UNITS:
        head(ws, row, col(c0) + u - 1, f'=IF({uname(u)}="","（空）",{uname(u)}&"{suffix}")' if u <= N_ST else PUB + suffix)
    if with_total:
        head(ws, row, col(c0) + HQ, TOT + suffix)


def ucol(c0, u):
    """column letter of unit u (1..13; 14 = 合计) in a block that starts at c0"""
    return CL(col(c0) + u - 1)


def cf_blank_unit(ws, rng_, head_ref):
    """gray out the columns of store slots with no name"""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{head_ref}="（空）"'], font=Font(color='FFBFBFBF')))
