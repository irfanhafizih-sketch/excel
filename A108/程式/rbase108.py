"""Shared pieces of the A108 report book: sheet names, short names for the entry-book ranges, 首页 date selectors."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout108 import *

HOME, LR, ZC, JXC, LS, ML, DGH, WLH, YS, YF, DK, DGS, ZB, FPH, SM = (
    '首页', '利润表', '资产负债表', '进销存', '库存流水', '销售毛利', '代购汇总', '往来款汇总', '应收账款', '应付账款', '客户对账单',
    '供应商对账单', '资金汇总', '发票汇总', '使用说明')
DY, MD, SD, KD, GD2, WD, DD = '动账源', '月度底稿', '商品底稿', '客户底稿', '供应商底稿', '往来底稿', '代购底稿'
VISIBLE = [HOME, LR, ZC, JXC, LS, ML, DGH, WLH, YS, YF, DK, DGS, ZB, FPH, SM]
HIDDEN = [DY, MD, SD, KD, GD2, WD, DD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets and of 库存流水 (header on row 5)
N_SP, N_KH, N_GY = SP1 - R0 + 1, KH1 - R0 + 1, GY1 - R0 + 1
N_CG, N_XS, N_TZ, N_ZJ, N_DG, N_WT = CG1 - R0 + 1, XS1 - R0 + 1, TZ1 - R0 + 1, ZJ1 - R0 + 1, DG1 - R0 + 1, WT1 - R0 + 1
N_XX, N_JX = XX1 - R0 + 1, JX1 - R0 + 1
N_ACC, N_CAT, N_OT = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1, OT1 - OT0 + 1
N_DY = N_CG + N_XS + N_TZ          # movement slots
NL = 6000                          # 库存流水 rows (movements that change the cost)
N_WD = N_KH + N_GY + N_OT          # 往来底稿 rows
DATE_CN = 'yyyy"年"m"月"d"日"'
NUM4 = '#,##0.00##;[Red]-#,##0.00##;"-"'
QTY = '#,##0.###;[Red]-#,##0.###;"-"'
TC_NAMES = ['采购入库', '采购退货', '销售出库', '销售退货', '盘点', '损坏报废', '其他入库', '其他出库']     # 库存流水 类型 1..8

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (cg_qty, zj_net, …) so the formulas stay small"""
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

    def sp(self, k): return self.n('sp', SP, SPc, k, R0, SP1)
    def kh(self, k): return self.n('kh', KH, KHc, k, R0, KH1)
    def gy(self, k): return self.n('gy', GY, GYc, k, R0, GY1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def xs(self, k): return self.n('xs', XS, XSc, k, R0, XS1)
    def dg(self, k): return self.n('dg', DG, DGc, k, R0, DG1)
    def tz(self, k): return self.n('tz', TZ, TZc, k, R0, TZ1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def wt(self, k): return self.n('wt', WT, WTc, k, R0, WT1)
    def xx(self, k): return self.n('xx', XX, FPc, k, R0, XX1)
    def jx(self, k): return self.n('jx', JX, FPc, k, R0, JX1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def ot(self, k): return self.n('ot', JC, OTc, k, OT0, OT1)
    def cat(self, k): return self.n('cat', JC, CATc, k, CAT0, CAT1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (S5 开账日, S6 截止, …)"""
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
    """首页 selectors (B4 起始日期, D4 截止日期; empty = 今年 1 月 1 日 / 录入本的截止日期) and derived cells with short names"""
    inp(ws, 4, 'B', None, DATE_CN)
    inp(ws, 4, 'D', None, DATE_CN)
    items = [
        ('开账日期', f'=N({r.helper("开账日")})', DATE),
        ('录入截止', f'=N({r.helper("截止")})', DATE),
        ('一般纳税', f'=N({r.helper("一般纳税人")})', INT),
        ('止日', f"=IF(ISNUMBER('{HOME}'!$D$4),INT('{HOME}'!$D$4),IF(录入截止>0,录入截止,TODAY()))", DATE),
        ('起日', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),MAX(DATE(YEAR(止日),1,1),开账日期))", DATE),
        ('起前', '=起日-1', DATE),
        ('开账前', '=开账日期-1', DATE),
        ('起前c', '=MAX(起前,开账前)', DATE),
        ('年初点', '=MAX(DATE(YEAR(止日),1,1)-1,开账前)', DATE),
        ('年份', '=YEAR(止日)', INT),
        ('期间', '=TEXT(起日,"yyyy年m月d日")&" 至 "&TEXT(止日,"yyyy年m月d日")', None),
        ('公司名', f'=IF(TRIM({r.setting("name")}&"")="","{CO}",TRIM({r.setting("name")}&""))', None),
    ]
    for m in range(1, 13):        # 月度利润表的月底（不早于开账前一天，不晚于止日）
        items.append((f'月界{m}', f'=MIN(MAX(EOMONTH(DATE(年份,{m},1),0),开账前),止日)', DATE))
    hidden_names(ws, items, 'Y', 'Z')


def per(rng, lo='起前', hi='止日'):
    """SUMIFS / COUNTIFS criteria: date in (lo, hi]"""
    return f'{rng},">"&{lo},{rng},"<="&{hi}'


def upto(rng, d):
    return f'{rng},"<="&{d}'


def money_text(x):
    return f'TEXT({x},"#,##0.00")'


def upper(x):
    """人民币大写 of ABS(x): 壹万肆仟柒佰贰拾元整, 壹佰元零伍分, 伍角整"""
    c = f'ROUND(ABS({x})*100,0)'
    yuan, jiao, fen = f'INT({c}/100)', f'INT(MOD({c},100)/10)', f'MOD({c},10)'
    D = lambda v: f'TEXT({v},"[DBNum2][$-804]0")'
    return (f'IF({c}=0,"零元整",IF({yuan}>0,{D(yuan)}&"元","")&IF(MOD({c},100)=0,"整",IF({jiao}>0,{D(jiao)}&"角",IF({yuan}>0,"零",""))'
            f'&IF({fen}>0,{D(fen)}&"分","整")))')


def esc_(x):
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr_(x):
    return f'TRIM({x}&"")'
