"""Shared pieces of the A013 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout13 import *

HOME, KJ, CJ, YS, YF, XH, LR, ZC, ZB, FH, SM = ('首页', '客户结算单', '厂商结算单', '应收汇总', '应付汇总', '销售汇总', '利润表',
                                               '资产负债表', '资金汇总', '费用汇总', '使用说明')
DWD, YDD, JSD, CSD = '单位底稿', '月度底稿', '结算底稿', '厂商底稿'
VISIBLE = [HOME, KJ, CJ, YS, YF, XH, LR, ZC, ZB, FH, SM]
HIDDEN = [DWD, YDD, JSD, CSD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
N_DW, N_CP = DW1 - R0 + 1, CP1 - R0 + 1
N_DH, N_ZJ, N_ZX, N_CG, N_ZF = DH1 - R0 + 1, ZJ1 - R0 + 1, ZX1 - R0 + 1, CG1 - R0 + 1, ZF1 - R0 + 1
N_ACC, N_LB = ACC1 - ACC0 + 1, LB1 - LB0 + 1
DATE_CN = 'yyyy"年"m"月"d"日"'
MD = 'm"月"d"日"'
NUM = '#,##0.####;[Red]-#,##0.####;"-"'

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at
PRINT = {}               # sheet -> print area formula (ends at a row worked out by a formula; written after saving)


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (dh_amt_u, zj_h, …) so the formulas stay small."""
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

    def dh(self, k): return self.n('dh', DH, DHc, k, R0, DH1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def pf(self, k): return self.n('pf', PF, PFc, k, R0, PF1)
    def zx(self, k): return self.n('zx', ZX, ZXc, k, R0, ZX1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def zf(self, k): return self.n('zf', ZF, ZFc, k, R0, ZF1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def cp(self, k): return self.n('cp', CP, CPc, k, R0, CP1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def lb(self, k): return self.n('lb', JC, dict(LBc, kind='X', pl_i='Y'), k, LB0, LB1)
    def kc(self, k): return self.n('kc', JC, dict(KCc, m='V'), k, KC0, KC1)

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


def stock_at(d):
    """自购原料、包装 still at the plant at the end of day d: the last 原料月末结存 on or before d, else 期初原料结存"""
    best = f'_xlfn.MAXIFS(kc_m,kc_m,"<="&({d}))'
    return f'IF({best}=0,期初结存,N(INDEX(kc_amt,MATCH({best},kc_m,0))))'


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份; empty = the year / month of the last row) and derived cells with short names."""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    s = lambda k: r.setting(k)
    r.kc('m'), r.kc('amt')
    items = [
        ('开账日期', f"=IF(ISNUMBER({s('open')}),INT({s('open')}),DATE(2026,1,1))", DATE),
        ('最后日', f"=MAX({r.dh('date_u')},{r.zj('date_u')},{r.zx('date_u')},{r.cg('date_u')},{r.zf('date_u')})", DATE),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(MAX(最后日,开账日期)))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(MAX(最后日,开账日期)),"
                 f"MONTH(MAX(最后日,开账日期)),12))", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f"=IF(TRIM({s('name')}&\"\")=\"\",\"{CO}\",TRIM({s('name')}&\"\"))", None),
        ('联系人', f"=TRIM({s('contact')}&\"\")", None),
        ('电话', f"=TRIM({s('phone')}&\"\")", None),
        ('收款账户', f"=TRIM({s('bank')}&\"\")", None),
        ('结算说明', f"=TRIM({s('stmt_note')}&\"\")", None),
        ('期初实收资本', f"=N({s('cap0')})", MONEY),
        ('期初结存', f"=N({s('stock0')})", MONEY),
    ]
    hidden_names(ws, items, 'Y', 'Z')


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
