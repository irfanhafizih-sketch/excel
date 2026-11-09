"""Shared pieces of the A102 甲公司 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4,
范围 F4: 本月／本年)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout102j import *

HOME, LR, ZC, YJ, CJ, JD, XH, YS, YF, DZ, ZB, FH, LS, SM = ('首页', '利润表', '资产负债表', '原石进销存', '成品进销存', '加工对账',
                                                           '销售汇总', '应收账款', '应付账款', '往来对账单', '资金汇总', '发票汇总',
                                                           '库存流水', '使用说明')
DY, KD, YD, WD, SD, ZD, JDD = '动账源', '库存底稿', '月度底稿', '单位底稿', '销售底稿', '对账底稿', '加工底稿'
VISIBLE = [HOME, LR, ZC, YJ, CJ, JD, XH, YS, YF, DZ, ZB, FH, LS, SM]
HIDDEN = [DY, KD, YD, WD, SD, ZD, JDD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets and of 库存流水 (header on row 5)
N_DW, N_PZ, N_QK, N_JJ = DW1 - R0 + 1, PZ1 - R0 + 1, QK1 - QK0 + 1, JJ1 - R0 + 1
N_CG, N_JG, N_XS, N_ZJ, N_FY, N_PD = CG1 - R0 + 1, JG1 - R0 + 1, XS1 - R0 + 1, ZJ1 - R0 + 1, FY1 - R0 + 1, PD1 - R0 + 1
N_XX, N_JX = XX1 - R0 + 1, JX1 - R0 + 1
N_ACC, N_CAT = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1
NSLOT = NOUT + 1         # 委外加工：每一行 1 个投料 + 6 个产出
OFF_CG, OFF_JG = 0, N_CG
OFF_XS = OFF_JG + N_JG * NSLOT
OFF_PD = OFF_XS + N_XS
DY_N = OFF_PD + N_PD
NL = 5000                # 库存流水 capacity (inventory movements after joining the trucks of one day)
DATE_CN = 'yyyy"年"m"月"d"日"'
TONF = '#,##0.00#;[Red]-#,##0.00#;"-"'
UNIT = '#,##0.00;[Red]-#,##0.00;"-"'
TYP_NAMES = ['采购入库', '加工投料', '加工产出', '销售出库', '盘点']

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (cg_amt_u, zj_h, …) so the formulas stay small"""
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

    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def pz(self, k): return self.n('pz', PZ, PZc, k, R0, PZ1)
    def qk(self, k): return self.n('qk', PZ, QKc, k, QK0, QK1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def jg(self, k): return self.n('jg', JG, JGc, k, R0, JG1)
    def xs(self, k): return self.n('xs', XS, XSc, k, R0, XS1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def pd(self, k): return self.n('pd', PD, PDc, k, R0, PD1)
    def xx(self, k): return self.n('xx', XX, FPc, k, R0, XX1)
    def jx(self, k): return self.n('jx', JX, FPc, k, R0, JX1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, dict(CATc, **CAT_H), k, CAT0, CAT1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, row):
        """the hidden helper cells of 基础资料 (T5 开账日, T6 计税码, T7 销售税率, T8 默认账期, T10 可抵扣)"""
        return self.cell(JC, HC, row)


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份; empty = the year / month of the last row; F4 范围 本月／本年) and derived cells"""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    inp(ws, 4, 'F', None)
    s = lambda k: r.setting(k)
    items = [
        ('开账日期', f'=N({r.helper(5)})', DATE),
        ('最后日', f"=MAX({r.cg('date_u')},{r.jg('date_u')},{r.xs('date_u')},{r.zj('date_u')},{r.fy('date_u')},{r.pd('date_u')})", DATE),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(MAX(最后日,开账日期)))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(MAX(最后日,开账日期)),"
                 f"MONTH(MAX(最后日,开账日期)),12))", INT),
        ('本年', f"=IF(TRIM('{HOME}'!$F$4&\"\")=\"本年\",1,0)", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('起日', '=IF(本年=1,年初,月初)', DATE),
        ('止日', '=月末', DATE),
        ('起前', '=起日-1', DATE),
        ('期间', '=IF(本年=1,选年&"年1～"&选月&"月",选年&"年"&选月&"月")', None),
        ('公司名', f'=IF(TRIM({s("name")}&"")="","甲公司",TRIM({s("name")}&""))', None),
        ('公司全称', f'=IF(TRIM({s("full")}&"")="",公司名,TRIM({s("full")}&""))', None),
        ('联系人', f'=TRIM({s("contact")}&"")', None),
        ('电话', f'=TRIM({s("phone")}&"")', None),
        ('收款账户', f'=TRIM({s("bank")}&"")', None),
        ('对账说明', f'=TRIM({s("stmt_note")}&"")', None),
        ('期初实收资本', f'=N({s("cap0")})', MONEY),
        ('期初税费', f'=N({s("tax0")})', MONEY),
        ('计税方式', f'=CHOOSE(MAX(1,N({r.helper(6)})),"一般计税","简易计税","小规模")', None),
    ]
    hidden_names(ws, items, 'Y', 'Z')


def per(rng, lo='起日', hi='止日'):
    """SUMIFS / COUNTIFS criteria: date inside [lo, hi]"""
    return f'{rng},">="&{lo},{rng},"<="&{hi}'


def before(rng, d):
    return f'{rng},"<"&{d}'


def upto(rng, d):
    return f'{rng},"<="&{d}'


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def upper(x):
    """人民币大写 of ABS(x): 壹万肆仟柒佰贰拾元整, 壹佰元零伍分, 伍角整"""
    c = f'ROUND(ABS({x})*100,0)'
    yuan, jiao, fen = f'INT({c}/100)', f'INT(MOD({c},100)/10)', f'MOD({c},10)'
    D = lambda v: f'TEXT({v},"[DBNum2][$-804]0")'
    return (f'IF({c}=0,"零元整",IF({yuan}>0,{D(yuan)}&"元","")&IF(MOD({c},100)=0,"整",IF({jiao}>0,{D(jiao)}&"角",IF({yuan}>0,"零",""))'
            f'&IF({fen}>0,{D(fen)}&"分","整")))')


def money_text(x):
    return f'TEXT({x},"#,##0.00")'


def landscape(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
