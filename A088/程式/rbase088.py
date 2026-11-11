"""Shared pieces of the A088 report book: sheet names, short names for the entry-book ranges, 首页 year / month selectors."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout088 import *

N_GD = 12                                    # how many 工地 sheets
HOME, LR, ZC, ZB, ZM, GW, GH, GC, HH, YS, YFR, DZ, FP, WJ, JMS, NB, SM = (
    '首页', '利润表', '资产负债表', '资金汇总', '账户明细', '挂靠单位往来', '工地汇总', '工地成本明细', '合同汇总', '应收账款', '应付账款',
    '供应商对账单', '发票跟踪', '往来借款', '借款明细', '收支年表', '使用说明')
GS = [f'工地{k}' for k in range(1, N_GD + 1)]
HD, KD, DD, SD, MD, LB = '合同底稿', '挂靠底稿', '单位底稿', '工地底稿', '月度底稿', '列表'
VISIBLE = [HOME, LR, ZC, ZB, ZM, GW, GH] + GS + [GC, HH, YS, YFR, DZ, FP, WJ, JMS, NB, SM]
HIDDEN = [HD, KD, DD, SD, MD, LB]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
DATE_CN = 'yyyy"年"m"月"d"日"'
NUM4 = '#,##0.00##;[Red]-#,##0.00##;"-"'
PCT2 = '0.00##%'
GEN = 'General'
NALL = NA + NH

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (zj_net, ht_i0, …) so the formulas stay small"""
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

    def gk(self, k): return self.n('gk', GK, GKc, k, R0, GK1)
    def gd(self, k): return self.n('gd', GD, GDc, k, R0, GD1)
    def ht(self, k): return self.n('ht', HT, HTc, k, R0, HT1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def jk(self, k): return self.n('jk', JK, JKc, k, R0, JK1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def yf(self, k): return self.n('yf', YF, YFc, k, R0, YF1)
    def cz(self, k): return self.n('cz', CZ, CZc, k, R0, CZ1)
    def wt(self, k): return self.n('wt', WT, WTc, k, R0, WT1)
    def xx(self, k): return self.n('xx', XX, XXc, k, R0, XX1)
    def jx(self, k): return self.n('jx', JX, JXc, k, R0, JX1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, CATc, k, CAT0, CAT1)
    def kc(self, k): return self.n('kc', JC, KCc, k, KC0, KC1)

    def hx(self, k, r0, r1):
        return nm(f'jc_{k}', self.c(JC, HX[k], r0, r1))

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (W5 开账日, W6 截止, …)"""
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
    """首页 selectors (B4 年, D4 月; empty = the month of the last record, not after the entry book's 截止日期) and derived cells"""
    inp(ws, 4, 'B', None, '0')
    inp(ws, 4, 'D', None, '0')
    items = [
        ('开账日期', f'=N({r.helper("开账日")})', DATE),
        ('录入截止', f'=N({r.helper("截止")})', DATE),
        ('末笔日', f'=N({r.helper("最后记录日")})', DATE),
        ('基准日', '=IF(末笔日>=开账日期,MIN(末笔日,录入截止),录入截止)', DATE),
        ('年份', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(基准日))", INT),
        ('月份', f"=IF(ISNUMBER('{HOME}'!$D$4),MAX(1,MIN(12,INT('{HOME}'!$D$4))),IF(年份=YEAR(基准日),MONTH(基准日),12))", INT),
        ('开账前', '=开账日期-1', DATE),
        ('月末', '=EOMONTH(DATE(年份,月份,1),0)', DATE),
        ('月初前', '=MAX(DATE(年份,月份,1)-1,开账前)', DATE),
        ('年初前', '=MAX(DATE(年份,1,1)-1,开账前)', DATE),
        ('期间', '=年份&"年"&月份&"月"', None),
        ('公司名', f'=IF(TRIM({r.setting("name")}&"")="","{CO}",TRIM({r.setting("name")}&""))', None),
    ]
    for m in range(0, 13):        # 月度：每个月底（不早于开账前一天）
        items.append((f'月界{m}', f'=MAX(EOMONTH(DATE(年份,{max(m, 1)},1),{0 if m else -1}),开账前)', DATE))
    hidden_names(ws, items, 'Y', 'Z')


def per(rng, lo, hi):
    """SUMIFS / COUNTIFS criteria: date in (lo, hi]"""
    return f'{rng},">"&{lo},{rng},"<="&{hi}'


def upto(rng, d):
    return f'{rng},"<="&{d}'


def money_text(x):
    return f'TEXT({x},"#,##0.00")'


def upper(x):
    """人民币大写 of ABS(x)"""
    c = f'ROUND(ABS({x})*100,0)'
    yuan, jiao, fen = f'INT({c}/100)', f'INT(MOD({c},100)/10)', f'MOD({c},10)'
    D = lambda v: f'TEXT({v},"[DBNum2][$-804]0")'
    return (f'IF({c}=0,"零元整",IF({yuan}>0,{D(yuan)}&"元","")&IF(MOD({c},100)=0,"整",IF({jiao}>0,{D(jiao)}&"角",IF({yuan}>0,"零",""))'
            f'&IF({fen}>0,{D(fen)}&"分","整")))')


def esc_(x):
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr_(x):
    return f'TRIM({x}&"")'


def landscape(ws, fit_h=0):
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_h
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def period_line(ws, row, last, extra=None, txt=None):
    from openpyxl.styles import Border
    ws.merge_cells(f'A{row}:{last}{row}')
    t = txt or f'"期间："&期间&"（在【首页】改年月{"；" + extra if extra else ""}）"'
    plain(ws, row, 'A', '=' + t).font = F_SECTION
    ws[f'A{row}'].border = Border()
