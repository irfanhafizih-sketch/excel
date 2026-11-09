"""Shared pieces of the A105 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout105 import *

HOME, LR, ZC, XL, JH, HG, YS, DZK, YF, DZG, GZH, ZB, FPH, SM = (
    '首页', '利润表', '资产负债表', '项目利润', '服务费结算汇总', '合规检查', '应收账款', '委托方对账单', '应付账款', '供应商对账单',
    '工资佣金汇总', '资金汇总', '发票汇总', '使用说明')
HTD, KD, GD, YD, JD, HDD, YGD, CPD, DZD = ('合同底稿', '委托方底稿', '供应商底稿', '月度底稿', '结算底稿', '活动底稿', '员工底稿',
                                         '产品底稿', '对账底稿')
VISIBLE = [HOME, LR, ZC, XL, JH, HG, YS, DZK, YF, DZG, GZH, ZB, FPH, SM]
HIDDEN = [HTD, KD, GD, YD, JD, HDD, YGD, CPD, DZD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
N_KH, N_GY, N_YG, N_CP, N_HT, N_FL = (KH1 - R0 + 1, GY1 - R0 + 1, YG1 - R0 + 1, CP1 - R0 + 1, HT1 - R0 + 1, FL1 - R0 + 1)
N_LX, N_JS, N_HD, N_CB, N_ZJ, N_TC, N_GZ = (LX1 - R0 + 1, JS1 - R0 + 1, HD1 - R0 + 1, CB1 - R0 + 1, ZJ1 - R0 + 1, TC1 - R0 + 1,
                                           GZ1 - R0 + 1)
N_XX, N_JX = XX1 - R0 + 1, JX1 - R0 + 1
N_ACC, N_CAT, N_AT, N_RG = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1, AT1 - AT0 + 1, RG1 - RG0 + 1
DATE_CN = 'yyyy"年"m"月"d"日"'
RATE2 = '0.0#%'
YD_N = 13                # 月度底稿: row 0 (开账～年初前一天) + 12 months

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (js_amt_u, zj_recv, …) so the formulas stay small"""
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
    def yg(self, k): return self.n('yg', YG, YGc, k, R0, YG1)
    def cp(self, k): return self.n('cp', CP, CPc, k, R0, CP1)
    def ht(self, k): return self.n('ht', HT, HTc, k, R0, HT1)
    def fl(self, k): return self.n('fl', FL, FLc, k, R0, FL1)
    def lx(self, k): return self.n('lx', LX, LXc, k, R0, LX1)
    def js(self, k): return self.n('js', JS, JSc, k, R0, JS1)
    def hd(self, k): return self.n('hd', HD, HDc, k, R0, HD1)
    def cb(self, k): return self.n('cb', CB, CBc, k, R0, CB1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def tc(self, k): return self.n('tc', TC, TCc, k, R0, TC1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def xx(self, k): return self.n('xx', XX, XXc, k, R0, XX1)
    def jx(self, k): return self.n('jx', JX, JXc, k, R0, JX1)
    def acc(self, k): return self.n('acc', JC, dict(ACCc, tcode='AC'), k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, dict(CATc, tcode='AD', icode='AE'), k, CAT0, CAT1)
    def at(self, k): return self.n('at', JC, ATc, k, AT0, AT1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, row):
        """the hidden helper cells of 基础资料 (AB5 开账日 … AB11 提醒天数)"""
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
    """首页 selectors (B4 年份, D4 月份; empty = the year / month of 录入本「截止日期」, which itself is empty = today) and the
    derived cells with short names"""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    s = lambda k: r.setting(k)
    items = [
        ('开账日期', f'=N({r.helper(5)})', DATE),
        ('录入截止', f'=N({r.helper(6)})', DATE),
        ('一般纳税', f'=N({r.helper(7)})', INT),
        ('附加率', f'=N({r.helper(9)})', RATE2),
        ('提醒天', f'=IF(N({r.helper(11)})>0,N({r.helper(11)}),30)', INT),
        ('基准日', '=IF(录入截止>0,录入截止,TODAY())', DATE),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(基准日))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(基准日),MONTH(基准日),12))", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('年初日', '=MAX(年初-1,开账日期-1)', DATE),          # the 年初 column: the day before 年初, not before 开账
        ('月初日', '=MAX(月初-1,开账日期-1)', DATE),
        ('选月序', '=选年*12+选月', INT),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f'=IF(TRIM({s("name")}&"")="","{CO}",TRIM({s("name")}&""))', None),
        ('对账联系人', f'=TRIM({s("contact")}&"")', None),
        ('收款账户', f'=TRIM({s("bank")}&"")', None),
        ('对账说明', f'=TRIM({s("stmt")}&"")', None),
        ('期初实收资本', f'=N({s("cap0")})', MONEY),
        ('期初应付薪酬', f'=N({s("wage0")})', MONEY),
        ('期初代扣代缴', f'=N({s("wh0")})', MONEY),
        ('期初应交税费', f'=N({s("tax0")})', MONEY),
        ('期初其他应收', f'=N({s("or0")})', MONEY),
        ('期初其他应付', f'=N({s("op0")})', MONEY),
        ('期初短期借款', f'=N({s("loan0")})', MONEY),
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
