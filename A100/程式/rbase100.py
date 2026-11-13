"""Shared pieces of the A100 report book: sheet names, short names for the entry-book ranges, 首页 date selectors."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout100 import *

HOME, ZB, YS, YF, HT, ZBJ, FPG, FPH, WBG, MK, SM = ('首页', '资金汇总', '应收账款', '应付账款', '合同执行', '质保金跟踪', '发票跟踪',
                                                   '发票汇总', '维保管理', '业务模块汇总', '使用说明')
PLS, BSS, XMS, XDS, DZS, WFS, TCS, RJS, CDS, WLS = ('利润表', '资产负债表', '项目损益', '项目明细', '合同对账单', '维保分户账', '维保人提成',
                                                   '资金日记账', '承兑汇票', '往来款')
HD, KD, GD, FD, TD = '合同底稿', '客户底稿', '供应商底稿', '发票底稿', '台账底稿'
PD, XD, LD = '损益底稿', '项目底稿', '列表底稿'
VISIBLE = [HOME, PLS, BSS, XMS, XDS, YS, YF, HT, DZS, ZBJ, FPG, FPH, WBG, WFS, TCS, MK, ZB, RJS, CDS, WLS, SM]
HIDDEN = [HD, KD, GD, FD, TD, PD, XD, LD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
N_HD = N_XA + N_WB + N_CA
N_KH, N_GY = KH1 - R0 + 1, GY1 - R0 + 1
N_SF, N_PJ, N_ZJ, N_TZ, N_JY = SF1 - R0 + 1, PJ1 - R0 + 1, ZJ1 - R0 + 1, TZ1 - R0 + 1, JY1 - R0 + 1
N_XX, N_JX, N_DT = XX1 - R0 + 1, JX1 - R0 + 1, DT1 - R0 + 1
N_ACC, N_CAT, N_CO, N_RY = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1, CO1 - CO0 + 1, RY1 - RY0 + 1
N_PRJ = N_XA + N_WB      # 项目底稿 rows: 销售安装 slots, then 维保 slots
DATE_CN = 'yyyy"年"m"月"d"日"'
TYPE_NAMES = {1: '销售安装', 2: '维保', 3: '采购'}

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """ranges of the entry book; each gets a short defined name (xa_billed, zj_recv, …) so the formulas stay small"""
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

    def xa(self, k): return self.n('xa', XA, XAc, k, R0, XA1)
    def wb(self, k): return self.n('wb', WB, WBc, k, R0, WB1)
    def ca(self, k): return self.n('ca', CA, CAc, k, R0, CA1)
    def sf(self, k): return self.n('sf', SF, SFc, k, R0, SF1)
    def pj(self, k): return self.n('pj', PJ, PJc, k, R0, PJ1)
    def jy(self, k): return self.n('jy', JY, JYc, k, R0, JY1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def tz(self, k): return self.n('tz', TZ, TZc, k, R0, TZ1)
    def xx(self, k): return self.n('xx', XX, FPc, k, R0, XX1)
    def jx(self, k): return self.n('jx', JX, FPc, k, R0, JX1)
    def kh(self, k): return self.n('kh', KH, PTc, k, R0, KH1)
    def gy(self, k): return self.n('gy', GY, PTc, k, R0, GY1)
    def dt(self, k): return self.n('dt', DT, DTc, k, R0, DT1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def co(self, k): return self.n('co', JC, COc, k, CO0, CO1)
    def cat(self, k): return self.n('cat', JC, CATc, k, CAT0, CAT1)
    def ry(self, k): return self.n('ry', JC, RYc, k, RY0, RY1)

    def acc_h(self, k):
        """hidden per-account codes on 基础资料 (acc_co, acc_type)"""
        return nm(f'acc_{k}', self.c(JC, JH[k], ACC0, ACC1))

    def cat_h(self, k):
        """hidden per-category codes on 基础资料 (cat_type, cat_item, cat_sign)"""
        return nm(f'cat_{k}', self.c(JC, JH[k], CAT0, CAT1))

    def acc_coi(self):
        return self.acc_h('acc_co')

    def cat_tc(self):
        return self.cat_h('cat_type')

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, key):
        """the hidden helper cells of 基础资料 (open 开账日, asof 截止, warn 提醒天数, …)"""
        return self.cell(JC, HC, HCR[key])


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


MONTH_ENDS = [f'月末{k}' for k in range(1, 12)]


def home_names(ws, r):
    """首页 selectors (B4 起始日期, D4 截止日期; empty = 今年 1 月 1 日 / 录入本的截止日期) and derived cells with short names"""
    inp(ws, 4, 'B', None, DATE_CN)
    inp(ws, 4, 'D', None, DATE_CN)
    items = [
        ('开账日期', f'=N({r.helper("open")})', DATE),
        ('录入截止', f'=N({r.helper("asof")})', DATE),
        ('提醒天', f'=IF(N({r.helper("warn")})>0,{r.helper("warn")},30)', INT),
        ('止日', f"=IF(ISNUMBER('{HOME}'!$D$4),INT('{HOME}'!$D$4),IF(录入截止>0,录入截止,TODAY()))", DATE),
        ('起日', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),MAX(DATE(YEAR(止日),1,1),开账日期))", DATE),
        ('起前', '=起日-1', DATE),
        ('月初', '=DATE(YEAR(止日),MONTH(止日),1)', DATE),
        ('月末', '=DATE(YEAR(止日),MONTH(止日)+1,1)-1', DATE),
        ('期间', '=TEXT(起日,"yyyy年m月d日")&" 至 "&TEXT(止日,"yyyy年m月d日")', None),
        ('公司名', f'=IF(TRIM({r.setting("name")}&"")="","{CO}",TRIM({r.setting("name")}&""))', None),
        ('选年', '=YEAR(止日)', INT),
        ('选月', '=MONTH(止日)', INT),
        ('年初前', '=MAX(DATE(选年,1,1),开账日期)-1', DATE),
        ('开账前', '=开账日期-1', DATE),
        ('年初日', '=年初前+1', DATE),
        ('去年末', '=DATE(选年,1,1)-1', DATE),
    ]
    items += [(MONTH_ENDS[k - 1], f'=DATE(选年,{k + 1},1)-1', DATE) for k in range(1, 12)]
    hidden_names(ws, items, 'Y', 'Z')


def per(rng):
    """SUMIFS / COUNTIFS criteria: date inside the 首页 period"""
    return f'{rng},">="&起日,{rng},"<="&止日'


def money_text(x):
    return f'TEXT({x},"#,##0.00")'
