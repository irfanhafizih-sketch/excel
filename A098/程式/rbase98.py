"""A098 报表本共用的：表名、录入本范围的短名称、各表的位置、名称登记、黄格。
报表本读录入本：底稿（隐藏）一格一格读录入本的数字栏（绝对参照，不改成共用公式），计算都在报表本自己的底稿上；
要显示的文字（单号、品名、规格、单位、备注）只在列出来的那几行用 INDEX 读录入本。"""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.styles import Alignment, Border, Font
from openpyxl.formatting.rule import FormulaRule
from common import *
from layout98 import *
from calc98 import esc, tr, check_name, cn_upper, accd, mi

HOME, LR, ZC, ZJB, WL, JXC, XF, FY, JY, DKH, DGY, SM = ('首页', '利润表', '资产负债表', '资金报表', '往来款报表', '进销存', '销售分析',
                                                       '费用分析', '经营分析', '客户对账单', '供应商对账单', '使用说明')
XSM, JHM, TZM, ZJM, ZDM, FAM, DYS, DYL, SPD, WLD, MD, DZM, LB = ('销货底稿', '进货底稿', '调整底稿', '资金底稿', '主档底稿', '资产底稿',
                                                                '动账源', '动账流水', '商品底稿', '往来底稿', '月度底稿', '对账底稿', '列表')
VISIBLE = [HOME, LR, ZC, ZJB, WL, JXC, XF, FY, JY, DKH, DGY, SM]
HIDDEN = [XSM, JHM, TZM, ZJM, ZDM, FAM, DYS, DYL, SPD, WLD, MD, DZM, LB]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)

DATE_CN = 'yyyy"年"m"月"d"日"'
NUM = '#,##0.####;[Red]-#,##0.####;0'
NUMZ = '#,##0.####;[Red]-#,##0.####;"-"'
PRICE = '#,##0.00##;[Red]-#,##0.00##;0'
MONEY = '#,##0.00;[Red]-#,##0.00;0.00'
MONEYZ = '#,##0.00;[Red]-#,##0.00;"-"'
PCTZ = '0.0%;[Red]-0.0%;"-"'
GEN = 'General'
EPS = '0.00005'                        # 公式里写小数（不写成 5e-05）
BIG = 9 * 10 ** 15                     # 排好的键用完以后的占位（二分查找要一直是升序）

N_LS = N_DY                            # 动账流水的行数
N_DZ = 80 if SMALL else 1000           # 对账单最多列几笔
N_JXC = N_SP                           # 进销存最多列几个型号
N_TOP = 20                             # 销售分析：卖得最多的型号
N_CUS = N_KH + 1                       # 往来底稿：客户（最后一行＝不在客户表的「其他客户」）
N_SUP = N_GY + 1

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


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """cells and ranges of the entry book ('[1]表'! when ext, plain '表'! in the merged check book)"""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        return self.cell(JC, HC, 5 + HC_ITEMS.index(name))

    # entry-book ranges used for the display text of the rows a list shows (INDEX only on those rows)
    def xs(self, k):
        return self.c(XS, XSc[k], R0, XS1)

    def jh(self, k):
        return self.c(JH, JHc[k], R0, JH1)

    def zj(self, k):
        return self.c(ZJ, ZJc[k], R0, ZJ1)

    def wt(self, k):
        return self.c(WT, WTc[k], R0, WT1)

    def tz(self, k):
        return self.c(TZ, TZc[k], R0, TZ1)

    def sp(self, k):
        return self.c(SP, SPc[k], R0, SP1)

    def kh(self, k):
        return self.c(KH, KHc[k], R0, KH1)

    def gy(self, k):
        return self.c(GY, GYc[k], R0, GY1)

    def fa(self, k):
        return self.c(FA, FAc[k], R0, FA1)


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


def sel(ws, ref, fmt=None):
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


NO_BORDER = Border()


def lined(ws, rng_, cond):
    """thin borders on the rows of a list that have something (cond is the formula for the first row); the empty rows get no lines
    (the static borders plain() put there are taken off). Rules that colour cells in the same range go first (cf_bad_b, cf_remind_b,
    with their own border): LibreOffice uses only the first rule that applies to a cell."""
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[cond], border=BORDER))
    for row in ws[rng_]:
        for c in row:
            c.border = NO_BORDER


def cf_bad_b(ws, sqref, formula):
    ws.conditional_formatting.add(sqref, FormulaRule(formula=[formula], fill=BAD_FILL, font=BAD_FONT, border=BORDER))


def cf_remind_b(ws, sqref, formula):
    ws.conditional_formatting.add(sqref, FormulaRule(formula=[formula], fill=FILL_REMIND, font=FONT_REMIND, border=BORDER))


def setup_print(ws, landscape=True):
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def date_text(x):
    return f'TEXT({x},"yyyy-mm-dd")'


def sheet_title(ws, text, last, height=28):
    ws.merge_cells(f'A1:{last}1')
    t = ws['A1']
    t.value = text
    t.font, t.fill, t.alignment = F_TITLE, FILL_TITLE, Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = height
