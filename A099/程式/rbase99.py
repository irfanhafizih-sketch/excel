"""A099 报表本共用的：表名、名称登记、录入本的参照、镜像表的位置、首页选的年月、黄格。
报表本读录入本只用镜像（隐藏的表一行对录入本一行，一格一格直接参照：WPS、Excel 在录入本关着时也照快取算；
SUMIFS 直接读关着的录入本会是 #VALUE!），计算都在报表本自己的镜像和底稿上。"""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.styles import Alignment, Border, Font
from common import *
from layout99 import *
from calc99 import esc, tr, check_name, mon

HOME, LR, ZC, PT, GZ_T, GC, YJ, ZJH, FYM, GZH, SM = ('首页', '利润表', '资产负债表', '平台对账', '订单跟踪', '工厂对账', '销售业绩',
                                                   '资金汇总', '费用明细', '工资汇总', '使用说明')
LB, MKD, MZJ, MXB, MDD, MLS, MTK, MD, SD, WL, ZH = ('列表', '开单镜像', '资金镜像', '小表镜像', '订单镜像', '流水镜像', '退款镜像',
                                                  '月度底稿', '店铺底稿', '往来底稿', '账户底稿')
VISIBLE = [HOME, LR, ZC, PT, GZ_T, GC, YJ, ZJH, FYM, GZH, SM]
HIDDEN = [LB, MKD, MZJ, MXB, MDD, MLS, MTK, MD, SD, WL, ZH]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)

DATE_CN = 'yyyy"年"m"月"d"日"'
MON_CN = 'yyyy"年"m"月"'
MONEY = '#,##0.00;[Red]-#,##0.00;0.00'
MONEYZ = '#,##0.00;[Red]-#,##0.00;"-"'
CNT = '#,##0;[Red]-#,##0;"-"'
PCTZ = '0.0%;[Red]-0.0%;"-"'
GEN = 'General'

N_LIST = 50 if SMALL else 500          # 订单跟踪、对账清单最多列几行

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
    """cells of the entry book ('[1]表'! when ext, plain '表'! in the merged check book)"""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def hc(self, name):
        return self.cell(JC, HC, 5 + HC_ITEMS.index(name))


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")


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


def label(ws, ref, text, bold=False, right=True):
    c = ws[ref]
    c.value = text
    c.font = F_TOTAL if bold else F_PLAIN
    c.alignment = Alignment(horizontal='right' if right else 'left', vertical='center', wrap_text=False)
    return c


NO_BORDER = Border()


def mi_of(year, month):
    """月序 of a year and month (开账那个月＝1)"""
    return f'(({year}-YEAR(报开账日))*12+{month}-MONTH(报开账日)+1)'


def upto(t):
    """criteria pair for 月序 1..t (0 = no month / invalid rows left out)"""
    return f'">=1",{{rng}},"<="&{t}'


def le(rng, t):
    """月序 range between 1 and t"""
    return f'{rng},">=1",{rng},"<="&{t}'


def lined(ws, rng_, cond_col, r0, r1, c0, c1):
    """borders only on the rows a list shows (cond_col of the row is not empty)"""
    from openpyxl.formatting.rule import FormulaRule
    ws.conditional_formatting.add(f'{c0}{r0}:{c1}{r1}', FormulaRule(formula=[f'${cond_col}{r0}<>""'], border=BORDER))


def page(ws, landscape=True, rows=None, area=None):
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    if rows:
        ws.print_title_rows = rows
    if area:
        PRINT[ws.title] = area
