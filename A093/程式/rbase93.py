"""A093 报表本共用的：表名、录入本范围的短名称（jh_*、gy_*）、各表的位置、名称登记。"""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout93 import *
from calc93 import esc, tr, check_name

HOME, HZ, MX, YD, SM, LB = '首页', '供应商汇总', '供应商明细', '月度汇总', '使用说明', '列表'
VISIBLE = [HOME, HZ, MX, YD, SM]
HIDDEN = [LB]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)

N_MX = 30 if SMALL else 3000      # 对账单最多列几笔
L0 = 6                            # 列表：第 i 家在第 L0+i-1 列
L1 = L0 + N_GY - 1
H0 = 6                            # 供应商汇总、月度汇总：清单从第 6 列（第 4 列表头、第 5 列合计）
H1 = H0 + N_GY - 1
MX_HEAD = 7                       # 供应商明细：第 7 列表头，第 8 列起
MX0 = MX_HEAD + 1
MX_TAIL = 8                       # 明细下面最多几行（合计、其中、税额、含税合计、大写、空行、签字）
MX1 = MX0 + N_MX + MX_TAIL - 1
XM_R0 = 19                        # 首页 ② 按项目：第 17 列合计、第 18 列其他、第 19 列起每个项目
DATE_CN = 'yyyy"年"m"月"d"日"'
NUM = '#,##0.####;[Red]-#,##0.####;0'
MONEY = '#,##0.00;[Red]-#,##0.00;0.00'
MONEYZ = '#,##0.00;[Red]-#,##0.00;"-"'
RATE = '0.0%;[Red]-0.0%;""'
GEN = 'General'

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
    low = {k.lower(): k for k in NAMES}
    assert name.lower() not in low or low[name.lower()] == name, ('名称只差大小写', name)
    check_name(name)
    NAMES.setdefault(name, ref)
    return name


class R:
    """ranges of the entry book; each one gets a short defined name so the formulas stay small"""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def jh(self, k):
        return nm(f'jh_{k}', self.c(JH, JHc[k], R0, JH1))

    def gy(self, k):
        return nm(f'gy_{k}', self.c(GY, GYc[k], R0, GY1))

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        return self.cell(JC, HC, 5 + HC_ITEMS.index(name))

    def item(self, j):
        return self.cell(JC, 'D', XM0 + j - 1)


def lb(col_):
    """a column of the hidden 列表 (one row per 供应商 slot)"""
    return f"'{LB}'!${col_}${L0}:${col_}${L1}"


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def jump(ws, row, col_, text, target):
    c = ws.cell(row, CI(col_), text)
    c.hyperlink = f'#{target}'
    c.font = F_LINK
    return c


def sel(ws, ref, fmt=None, width=None):
    """yellow selector cell"""
    c = ws[ref]
    c.font, c.fill, c.border = F_INPUT, fill('FFFFFF00'), BORDER
    c.alignment = A_VC
    if fmt:
        c.number_format = fmt
    return c


def label(ws, ref, text, bold=False):
    c = ws[ref]
    c.value = text
    c.font = F_TOTAL if bold else F_PLAIN
    c.alignment = Alignment(horizontal='right', vertical='center')
    return c


def lined(ws, rng_, cond):
    """thin borders on the rows of a list that have something (cond is the formula for the first row)"""
    from openpyxl.formatting.rule import FormulaRule
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[cond], border=BORDER))
