"""Shared pieces of the A084 report book: sheet names, short names for the entry-book ranges, 首页 period selectors."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout84 import *

HOME, YS, YF, KD, GD, XFH, JFH, ZB, SM = ('首页', '应收账款汇总', '应付账款汇总', '客户对账单', '供应商对账单', '销项发票汇总', '进项发票汇总',
                                          '资金汇总', '使用说明')
KHD, GYD, DZD = '客户底稿', '供应商底稿', '对账底稿'
VISIBLE = [HOME, YS, YF, KD, GD, XFH, JFH, ZB, SM]
HIDDEN = [KHD, GYD, DZD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
N_PT = PT1 - R0 + 1
N_XS, N_CG, N_ZJ, N_FP = XS1 - R0 + 1, CG1 - R0 + 1, ZJ1 - R0 + 1, FP1 - R0 + 1
N_ACC, N_IT = ACC1 - ACC0 + 1, IT1 - IT0 + 1
DATE_CN = 'yyyy"年"m"月"d"日"'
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
    """ranges of the entry book; each one gets a short defined name (xs_amt_u, zj_recv, …) so the formulas stay small."""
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

    def xs(self, k): return self.n('xs', XS, XSc, k, R0, XS1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def xx(self, k): return self.n('xx', XX, FPc, k, R0, FP1)
    def jx(self, k): return self.n('jx', JX, FPc, k, R0, FP1)
    def kh(self, k): return self.n('kh', KH, PTc, k, R0, PT1)
    def gy(self, k): return self.n('gy', GY, PTc, k, R0, PT1)
    def acc(self, k): return self.n('acc', JC, ACCc, k, ACC0, ACC1)
    def it(self, k): return self.n('it', JC, ITc, k, IT0, IT1)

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


def home_names(ws, r):
    """首页 selectors (B4 起始日期, D4 截止日期; empty = 本年1月1日 / 最后一笔) and derived cells with short names."""
    inp(ws, 4, 'B', None, DATE_CN)
    inp(ws, 4, 'D', None, DATE_CN)
    s = lambda k: r.setting(k)
    items = [
        ('开账日期', f"=IF(ISNUMBER({s('open')}),INT({s('open')}),DATE(2026,1,1))", DATE),
        ('最后日', f"=MAX({r.xs('date_u')},{r.cg('date_u')},{r.zj('date_u')})", DATE),
        ('止日', f"=IF(ISNUMBER('{HOME}'!$D$4),INT('{HOME}'!$D$4),IF(最后日>=开账日期,最后日,开账日期))", DATE),
        ('起日', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),MAX(DATE(YEAR(止日),1,1),开账日期))", DATE),
        ('起前', '=起日-1', DATE),
        ('期间', '=TEXT(起日,"yyyy年m月d日")&" 至 "&TEXT(止日,"yyyy年m月d日")', None),
        ('公司名', f"=IF(TRIM({s('name')}&\"\")=\"\",\"{CO}\",TRIM({s('name')}&\"\"))", None),
        ('联系人', f"=TRIM({s('contact')}&\"\")", None),
        ('电话', f"=TRIM({s('phone')}&\"\")", None),
        ('收款账户', f"=TRIM({s('bank')}&\"\")", None),
        ('对账说明', f"=TRIM({s('stmt_note')}&\"\")", None),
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
