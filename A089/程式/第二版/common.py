"""Shared styles and helpers that mirror the original A076 workbooks' look."""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

FONT = '微软雅黑'
MONEY = '#,##0.00;[Red]-#,##0.00;"-"'
QTY = '#,##0.##;[Red]-#,##0.##;"-"'
DATE = 'yyyy-mm-dd'
DATETIME_S = 'yyyy-mm-dd h:mm:ss'
DATETIME_M = 'yyyy-mm-dd hh:mm'
INT = '0'
MONTH_HDR = '0"月"'
PCT = '0.0%;[Red]-0.0%;"-"'

_side = Side(style='thin', color='FFBFBFBF')
BORDER = Border(left=_side, right=_side, top=_side, bottom=_side)

F_TITLE = Font(name=FONT, size=14, bold=True, color='FFFFFFFF')
F_NOTE = Font(name=FONT, size=9, color='FF7F6000')
F_HEAD = Font(name=FONT, size=10, bold=True, color='FFFFFFFF')
F_INPUT = Font(name=FONT, size=10)
F_AUTO = Font(name=FONT, size=10, color='FF404040')
F_TOTAL = Font(name=FONT, size=10, bold=True)
F_SECTION = Font(name=FONT, size=11, bold=True, color='FF1F4E79')
F_HELPER = Font(name=FONT, size=8, color='FF808080')
F_BIG = Font(name=FONT, size=12, bold=True, color='FFC00000')
F_PLAIN = Font(name=FONT, size=10)
F_LINK = Font(name=FONT, size=10, color='FF0563C1', underline='single')
F_WARN = Font(name=FONT, size=10, bold=True, color='FFC00000')

def fill(rgb):
    return PatternFill(fill_type='solid', fgColor=rgb, bgColor=rgb)

FILL_TITLE = fill('FF1F4E79')
FILL_NOTE = fill('FFFFF2CC')
FILL_HEAD = fill('FF2F75B5')
FILL_INPUT = fill('FFFFF7E0')
FILL_AUTO = fill('FFF2F2F2')
FILL_TOTAL = fill('FFFCE4D6')
FILL_HELPER = fill('FFE7E6E6')

A_HEAD = Alignment(horizontal='center', vertical='center', wrap_text=True)
A_VC = Alignment(vertical='center')
A_WRAP = Alignment(vertical='center', wrap_text=True)
A_TOPWRAP = Alignment(vertical='top', wrap_text=True)

BAD_FILL = fill('FFFFC7CE')
BAD_FONT = Font(color='FFC00000')
GOOD_FILL = fill('FFE2EFDA')
GOOD_FONT = Font(color='FF006100')

TAB_GRAY = '00595959'
TAB_BLUE = '002F75B5'
TAB_PURPLE = '007030A0'
TAB_ORANGE = '00C55A11'
TAB_NAVY = '001F4E79'
TAB_GREEN = '00548235'


def col(c):
    """Accept 'A' or 1 and return a column index."""
    return column_index_from_string(c) if isinstance(c, str) else c


def L(c):
    return get_column_letter(c) if isinstance(c, int) else c


def title(ws, text, last_col, height=26):
    ws.merge_cells(f'A1:{L(last_col)}1')
    c = ws['A1']
    c.value = text
    c.font = F_TITLE
    c.fill = FILL_TITLE
    c.alignment = A_VC
    ws.row_dimensions[1].height = height


def note(ws, text, last_col, row=2, height=48):
    ws.merge_cells(f'A{row}:{L(last_col)}{row}')
    c = ws[f'A{row}']
    c.value = text
    c.font = F_NOTE
    c.fill = FILL_NOTE
    c.alignment = A_WRAP
    ws.row_dimensions[row].height = height


def head(ws, row, column, text, helper=False):
    c = ws.cell(row, col(column), text)
    if helper:
        c.font, c.fill = F_HELPER, FILL_HELPER
    else:
        c.font, c.fill = F_HEAD, FILL_HEAD
    c.alignment = A_HEAD
    c.border = BORDER
    return c


def heads(ws, row, start_col, texts, height=30):
    for i, t in enumerate(texts):
        head(ws, row, col(start_col) + i, t)
    ws.row_dimensions[row].height = height


def inp(ws, row, column, value=None, fmt=None):
    c = ws.cell(row, col(column))
    if value is not None:
        c.value = value
    c.font, c.fill, c.border = F_INPUT, FILL_INPUT, BORDER
    if fmt:
        c.number_format = fmt
    return c


def auto(ws, row, column, value=None, fmt=None, big=False):
    c = ws.cell(row, col(column))
    if value is not None:
        c.value = value
    c.font = F_BIG if big else F_AUTO
    c.fill, c.border = FILL_AUTO, BORDER
    if fmt:
        c.number_format = fmt
    return c


def helper(ws, row, column, value=None, fmt=None):
    c = ws.cell(row, col(column))
    if value is not None:
        c.value = value
    c.font, c.fill, c.border = F_HELPER, FILL_HELPER, BORDER
    if fmt:
        c.number_format = fmt
    return c


def total(ws, row, column, value=None, fmt=None):
    c = ws.cell(row, col(column))
    if value is not None:
        c.value = value
    c.font, c.fill, c.border = F_TOTAL, FILL_TOTAL, BORDER
    if fmt:
        c.number_format = fmt
    return c


def plain(ws, row, column, value=None, fmt=None, wrap=False):
    c = ws.cell(row, col(column))
    if value is not None:
        c.value = value
    c.font, c.border = F_PLAIN, BORDER
    if wrap:
        c.alignment = A_WRAP
    if fmt:
        c.number_format = fmt
    return c


def section(ws, row, text, column=1):
    c = ws.cell(row, col(column), text)
    c.font = F_SECTION
    return c


def widths(ws, mapping):
    for k, v in mapping.items():
        ws.column_dimensions[k].width = v


def dv_list(ws, formula1, sqref, allow_blank=True):
    """formula1: either a literal list 'a,b,c' (quoted for you) or '=Name'."""
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    dv = DataValidation(type='list', formula1=formula1, allow_blank=allow_blank)
    dv.showErrorMessage = True
    ws.add_data_validation(dv)
    dv.add(sqref)
    return dv


def cf_bad(ws, sqref, formula):
    ws.conditional_formatting.add(sqref, FormulaRule(formula=[formula], fill=BAD_FILL, font=BAD_FONT))


def cf_good(ws, sqref, formula):
    ws.conditional_formatting.add(sqref, FormulaRule(formula=[formula], fill=GOOD_FILL, font=GOOD_FONT))


FILL_REMIND = fill('FFFCE4D6')
FONT_REMIND = Font(color='FFC55A11')


def cf_remind(ws, sqref, formula):
    """orange: reminders and 注意 (things to look at, not errors)."""
    ws.conditional_formatting.add(sqref, FormulaRule(formula=[formula], fill=FILL_REMIND, font=FONT_REMIND))


def warn(ws, row, column, value):
    """a red warning text without a frame (it only says something when there is something wrong)"""
    cell = ws.cell(row, col(column), value)
    cell.font = F_WARN
    cell.border = Border()
    return cell


WIDTH_OF_FORMAT = {DATE: 12, 'yyyy"年"m"月"d"日"': 16, 'yyyy"年"m"月"': 12}


def fit_widths(ws, money=13, rows=200):
    """at least wide enough for the number formats of the column (dates, money): LibreOffice shows ### for 2026-04-24 in an
    11-wide column and for a 7-digit amount with a total in a 12-wide one"""
    from collections import Counter
    seen = {}
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, rows)):
        for c_ in row:
            # the input rows of an entry sheet are still empty when it is built: their date formats count too
            if c_.value is None and c_.number_format not in WIDTH_OF_FORMAT:
                continue
            seen.setdefault(c_.column_letter, Counter())[c_.number_format] += 1
    for letter, cnt in seen.items():
        cd = ws.column_dimensions[letter]
        if cd.hidden:
            continue
        # every format the column shows counts (a sheet with several blocks has money in one block, text in another)
        need = max((WIDTH_OF_FORMAT.get(f) or (money if f.startswith('#,##0.00') else 0)) for f in cnt)
        if need and (cd.width or 8.43) < need:
            cd.width = need
