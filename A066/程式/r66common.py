"""Shared bits for the A066 second revision: styles copied from the workbook itself, small cell helpers."""
from copy import copy

from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

FONT = '微软雅黑'
MONEY = '#,##0.00;[Red]\\-#,##0.00;"-"'
DATE = 'yyyy/mm/dd'
PCT = '0.00%'
GRID = 'FFBFBFBF'
_thin = Side(style='thin', color=GRID)
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

F_IN = Font(name=FONT, size=10, color='FF1F4E79')          # what you type
F_AUTO = Font(name=FONT, size=10, color='FF404040')        # computed
F_HEAD = Font(name=FONT, size=10, bold=True, color='FFFFFFFF')
F_NOTE = Font(name=FONT, size=10, color='FFFF6600')
F_GRAY = Font(name=FONT, size=9, color='FF7F7F7F')
F_LINK = Font(name=FONT, size=10, color='FF0563C1', underline='single')
F_BOLD = Font(name=FONT, size=10, bold=True)
F_TITLE_W = Font(name=FONT, size=11, bold=True, color='FFFFFFFF')


def fill(rgb):
    return PatternFill(fill_type='solid', fgColor=rgb, bgColor=rgb)


FILL_HEAD_GRAY = fill('FF7F7F7F')
FILL_HEAD_BLUE = fill('FF2F75B5')
FILL_HEAD_GREEN = fill('FF548235')
FILL_INPUT = fill('FFFFF7E0')
FILL_NOTE = fill('FFFFF2CC')
FILL_AUTO = fill('FFF2F2F2')
FILL_TOTAL = fill('FFFCE4D6')
FILL_ORANGE = 'FFFCE4D6'          # 收入行（淡橙色）

A_C = Alignment(horizontal='center', vertical='center')
A_CW = Alignment(horizontal='center', vertical='center', wrap_text=True)
A_L = Alignment(horizontal='left', vertical='center')
A_LW = Alignment(horizontal='left', vertical='center', wrap_text=True)
A_R = Alignment(horizontal='right', vertical='center')
UNLOCK = Protection(locked=False)


def setc(ws, ref, value, font=None, fill_=None, fmt=None, align=None, border=None, style_of=None, unlock=False):
    c = ws[ref]
    if style_of is not None:
        c._style = copy(style_of._style)
    c.value = value
    if font is not None:
        c.font = font
    if fill_ is not None:
        c.fill = fill_
    if fmt is not None:
        c.number_format = fmt
    if align is not None:
        c.alignment = align
    if border is not None:
        c.border = border
    if unlock:
        c.protection = UNLOCK
    return c


def copy_style(src, dst):
    dst._style = copy(src._style)


def esc(x):
    """criteria-safe text for COUNTIF/SUMIFS: escape ~ * ?"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def add_name(wb, name, ref):
    if name in wb.defined_names:
        del wb.defined_names[name]
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def list_dv(ws, sqref, formula, warn=False, title='不在清单里', msg='请从下拉里选'):
    dv = DataValidation(type='list', formula1=formula, allow_blank=True, showErrorMessage=True,
                        errorTitle=title, error=msg, errorStyle='warning' if warn else 'stop')
    dv.add(sqref)
    ws.add_data_validation(dv)
    return dv


def expr_rule(formula, font=None, fill_rgb=None, border=False, stop=False):
    dxf = DifferentialStyle()
    if font is not None:
        dxf.font = font
    if fill_rgb is not None:
        dxf.fill = PatternFill(bgColor=fill_rgb, fgColor=fill_rgb, fill_type='solid')
    if border:
        s = Side(style='thin', color=GRID)
        dxf.border = Border(left=s, right=s, top=s, bottom=s)
    r = Rule(type='expression', dxf=dxf, formula=[formula], stopIfTrue=stop)
    return r


def clear_cf(ws, keep=None):
    """drop every conditional format of ws (keep(sqref_str) -> True keeps it)"""
    from openpyxl.formatting.formatting import ConditionalFormattingList
    old = ws.conditional_formatting
    new = ConditionalFormattingList()
    if keep is not None:
        for cf in old:
            if keep(str(cf.sqref)):
                for rule in cf.rules:
                    new.add(str(cf.sqref), rule)
    ws.conditional_formatting = new


def link(ws, ref, text, target_sheet, target_cell='A1', font=F_LINK):
    from openpyxl.worksheet.hyperlink import Hyperlink
    c = ws[ref]
    c.value = text
    q = target_sheet if target_sheet.isidentifier() else f"'{target_sheet}'"
    c.hyperlink = Hyperlink(ref=ref, location=f"'{target_sheet}'!{target_cell}", display=text)
    c.font = font
    return c
