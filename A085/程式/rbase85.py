"""Shared pieces of the A085 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout85 import *

HOME, XH, YS, JS, CB, WS, LR, ZC, YF, DZ, FP, GZH, JKH, ZB, FY, SM = (
    '首页', '项目汇总', '应收汇总', '完工结算单', '项目成本明细', '完工结算损益表', '利润表', '资产负债表', '应付汇总', '往来对账单',
    '发票跟踪', '薪资汇总', '借款汇总', '资金汇总', '费用汇总', '使用说明')
XMD, DWD, YDD, JKD, JSD, DZD = '项目底稿', '单位底稿', '月度底稿', '借款底稿', '结算底稿', '对账底稿'
VISIBLE = [HOME, XH, YS, JS, CB, WS, LR, ZC, YF, DZ, FP, GZH, JKH, ZB, FY, SM]
HIDDEN = [XMD, DWD, YDD, JKD, JSD, DZD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
N_DW, N_XM, N_YG, N_JK = DW1 - R0 + 1, XM1 - R0 + 1, YG1 - R0 + 1, JK1 - R0 + 1
N_ZX, N_CG, N_GF, N_KK, N_ZJ, N_GZ, N_TC, N_XP, N_JP = (ZX1 - R0 + 1, CG1 - R0 + 1, GF1 - R0 + 1, KK1 - R0 + 1, ZJ1 - R0 + 1,
                                                        GZ1 - R0 + 1, TC1 - R0 + 1, XP1 - R0 + 1, JP1 - R0 + 1)
N_ACC, N_LB, N_BM = ACC1 - ACC0 + 1, LB1 - LB0 + 1, BM1 - BM0 + 1
DATE_CN = 'yyyy"年"m"月"d"日"'
MD = 'm"月"d"日"'
NUM = '#,##0.####;[Red]-#,##0.####;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
K = KIND
LINE = {t: i + 1 for i, t in enumerate(WAGE_LINES)}          # 1 销售费用, 2 管理费用, 3 营业成本
HOW = {t: i + 1 for i, t in enumerate(KK_HOW)}

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at
PRINT = {}               # sheet -> print area formula (ends at a row worked out by a formula; written after saving)


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each one gets a short defined name (zj_gross, cg_net_u, …) so the formulas stay small."""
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

    def xm(self, k): return self.n('xm', XM, XMc, k, R0, XM1)
    def zx(self, k): return self.n('zx', ZX, ZXc, k, R0, ZX1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def gf(self, k): return self.n('gf', GF, GFc, k, R0, GF1)
    def kk(self, k): return self.n('kk', KK, KKc, k, R0, KK1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def yg(self, k): return self.n('yg', YG, YGc, k, R0, YG1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def tc(self, k): return self.n('tc', TC, TCc, k, R0, TC1)
    def jk(self, k): return self.n('jk', JK, JKc, k, R0, JK1)
    def xp(self, k): return self.n('xp', XP, XPc, k, R0, XP1)
    def jp(self, k): return self.n('jp', JP, JPc, k, R0, JP1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def lb(self, k): return self.n('lb', JC, dict(LBc, **LBh), k, LB0, LB1)
    def bm(self, k): return self.n('bm', JC, dict(BMc, **BMh), k, BM0, BM1)
    def gx(self, k): return self.n('gx', JC, GXc, k, GX0, GX1)
    def kx(self, k): return self.n('kx', JC, dict(KXc, **KXh), k, KX0, KX1)
    def cl(self, k): return self.n('cl', JC, CLc, k, CL0_, CL1_)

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


def mseq(d):
    """month number counted from the 开账 month (开账 month = 1)"""
    return f'((YEAR({d})-YEAR(开账日期))*12+MONTH({d})-MONTH(开账日期)+1)'


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份; empty = the year / month of the last row) and derived cells with short names."""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    s = lambda k: r.setting(k)
    items = [
        ('开账日期', f"=IF(ISNUMBER({s('open')}),INT({s('open')}),DATE(2026,1,1))", DATE),
        ('最后记录日', f"=MAX({r.zj('date_u')},{r.cg('date_u')},{r.gf('date_u')},{r.kk('date_u')},{r.gz('mu')},{r.tc('mu')})", DATE),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(MAX(最后记录日,开账日期)))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(MAX(最后记录日,开账日期)),"
                 f"MONTH(MAX(最后记录日,开账日期)),12))", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('年初日', '=MAX(年初-1,开账日期-1)', DATE),               # the 年初 column: the day before 年初, not before 开账
        ('月末月序', f'={mseq("月末")}', INT),
        ('计提到', '=MAX(月末,EOMONTH(MAX(最后记录日,开账日期),0))', DATE),   # interest is accrued up to this month end
        ('年前月序', f'={mseq("年初-1")}', INT),
        ('公司名', f"=IF(TRIM({s('name')}&\"\")=\"\",\"{CO}\",TRIM({s('name')}&\"\"))", None),
        ('联系人', f"=TRIM({s('contact')}&\"\")", None),
        ('电话', f"=TRIM({s('phone')}&\"\")", None),
        ('收款账户', f"=TRIM({s('bank')}&\"\")", None),
        ('结算说明', f"=TRIM({s('stmt_note')}&\"\")", None),
        ('期初实收资本', f"=N({s('cap0')})", MONEY),
        ('期初应付薪酬', f"=N({s('wage0')})", MONEY),
        ('期初代扣代缴', f"=N({s('wh0')})", MONEY),
        ('逾期天数', f"=IF(ISNUMBER({s('overdue')}),{s('overdue')},30)", INT),
        ('提醒天数', f"=IF(ISNUMBER({s('warn')}),{s('warn')},30)", INT),
    ]
    hidden_names(ws, items, 'Y', 'Z')


def per(rng, lo, hi):
    """SUMIFS / COUNTIFS criteria: date between lo and hi (both included)"""
    return f'{rng},">="&{lo},{rng},"<="&{hi}'


def upto(rng, d):
    return f'{rng},"<="&{d}'


def before(rng, d):
    return f'{rng},"<"&{d}'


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


def chooser(codes_texts, x):
    """CHOOSE(x, "a", "b", …) for a code that starts at 1"""
    return f'CHOOSE({x},{",".join(chr(34) + t + chr(34) for t in codes_texts)})'
