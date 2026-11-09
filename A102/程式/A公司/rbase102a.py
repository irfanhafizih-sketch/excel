"""Shared pieces of the A102 A公司 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout102a import *
from calc102a import esc, tr

HOME, LR, ZCB, SCT, CB, DZ, JS, YF, GQ, ZJB, GZH, ZB, FPH, SM = (
    '首页', '利润表', '资产负债表', '生产统计', '单位成本', '加工收入对账', '加工结算单', '应付账款', '股东权益', '固定资产折旧', '工资汇总',
    '资金汇总', '发票汇总', '使用说明')
YD, KD, GYD, AD, ED, JD = '月度底稿', '客户底稿', '供应商底稿', '资产底稿', '员工底稿', '结算底稿'
VISIBLE = [HOME, LR, ZCB, SCT, CB, DZ, JS, YF, GQ, ZJB, GZH, ZB, FPH, SM]
HIDDEN = [YD, KD, GYD, AD, ED, JD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
N_KH, N_GY, N_YG, N_ZC, N_FH = KH1 - R0 + 1, GY1 - R0 + 1, YG1 - R0 + 1, ZC1 - R0 + 1, FH1 - R0 + 1
N_SC, N_ZJ, N_CG, N_TZ, N_GZ, N_KC = SC1 - R0 + 1, ZJ1 - R0 + 1, CG1 - R0 + 1, TZ1 - R0 + 1, GZ1 - R0 + 1, KC1 - R0 + 1
N_XX, N_JX, N_DJ = XX1 - R0 + 1, JX1 - R0 + 1, DJ1 - R0 + 1
N_ACC, N_CAT, N_PR = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1, PR1 - PR0 + 1
DATE_CN = 'yyyy"年"m"月"d"日"'
MD = 'm"月"d"日"'
TON = '#,##0.00;[Red]-#,##0.00;"-"'
PRICE = '#,##0.00##;[Red]-#,##0.00##;"-"'
RATIO = '#,##0.000;[Red]-#,##0.000;"-"'
RATE = '0%'
PCT2 = '0.00%'
KC_IDX = [ELEM.index(e) + 1 for e in KC_ELEMS]           # 成本要素 that can have a 月末库存

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (sc_fee_u, zj_net, …) so the formulas stay small"""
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

    def kh(self, k): return self.n('kh', KH, KHc, k, R0, KH1)
    def gy(self, k): return self.n('gy', GY, GYc, k, R0, GY1)
    def gd(self, k): return self.n('gd', GD, GDc, k, R0, GD1)
    def yg(self, k): return self.n('yg', YG, YGc, k, R0, YG1)
    def sc(self, k): return self.n('sc', SC, SCc, k, R0, SC1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def tz(self, k): return self.n('tz', TZ, TZc, k, R0, TZ1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def zc(self, k): return self.n('zc', ZC, ZCc, k, R0, ZC1)
    def fh(self, k): return self.n('fh', FH, FHc, k, R0, FH1)
    def kc(self, k): return self.n('kc', KC, KCc, k, R0, KC1)
    def xx(self, k): return self.n('xx', XX, FPc, k, R0, XX1)
    def jx(self, k): return self.n('jx', JX, FPc, k, R0, JX1)
    def acc(self, k): return self.n('acc', JC, dict(ACCc, t=JCH['acc_t']), k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, dict(CATc, ct=JCH['ct']), k, CAT0, CAT1)
    def pr(self, k): return self.n('pr', JC, dict(PRc, show=JCH['pk']), k, PR0, PR1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, row):
        """hidden helper cells of 基础资料 (S5 开账日, S6 截止, …)"""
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
    """首页 selectors (B4 年份, D4 月份; empty = the year / month of the last record) and derived cells with short names"""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    s = lambda k: r.setting(k)
    last = ','.join([r.sc('date_u'), r.zj('date_u'), r.cg('date_u'), r.tz('date_u'), r.gz('mu'), r.fh('date_u')])
    items = [
        ('开账日期', f'=N({r.helper(5)})', DATE),
        ('最后记录日', f'=MAX({last})', DATE),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(MAX(最后记录日,开账日期)))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(MAX(最后记录日,开账日期)),"
                 f"MONTH(MAX(最后记录日,开账日期)),12))", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('年初日', '=MAX(年初-1,开账日期-1)', DATE),          # the 年初 column: the day before 年初, not before 开账
        ('开账序', '=YEAR(开账日期)*12+MONTH(开账日期)', INT),
        ('计提到', '=MAX(月末,EOMONTH(MAX(最后记录日,开账日期),0))', DATE),   # depreciation is shown up to this month end
        ('公司名', f'=IF({tr(s("name"))}="","{CO}",{tr(s("name"))})', None),
        ('联系人', f'={tr(s("contact"))}', None),
        ('电话', f'={tr(s("phone"))}', None),
        ('收款账户', f'={tr(s("bank"))}', None),
        ('结算说明', f'={tr(s("stmt"))}', None),
        ('期初应付薪酬', f'=N({s("wage0")})', MONEY),
        ('期初代扣', f'=N({s("wh0")})', MONEY),
    ]
    hidden_names(ws, items, 'Y', 'Z')


def per(rng, lo, hi):
    """SUMIFS / COUNTIFS criteria: date between lo and hi (both included)"""
    return f'{rng},">="&{lo},{rng},"<="&{hi}'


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


def landscape(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def stock_at(r, k, d):
    """月末库存 of 成本要素 k at day d: the latest 月末库存 row of that element with month end ≤ d (0 when none; keys of the rows
    that do not count are -1, so MATCH(0, …) finds nothing)"""
    m = f'_xlfn.MAXIFS({r.kc("key")},{r.kc("key")},"<="&({k * 100000}+{d}),{r.kc("key")},">"&{k * 100000})'
    return f'IFERROR(INDEX({r.kc("amt")},MATCH({m},{r.kc("key")},0)),0)'
