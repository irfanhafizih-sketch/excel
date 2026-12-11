"""style117.py：跟她那本「资金台帐报表」一样的样子（深蓝标题、淡黄要填、灰色公式、※ 红字、△ 琥珀字）。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation

FONT = 'Noto Sans'
NUMF = '微软雅黑'
C_TITLE, C_NOTE, C_SEC, C_SEC2, C_SEC3 = '1F3864', 'FFF7E6', '1F4E79', '30561E', '806000'
C_LABEL, C_VAL, C_IN, C_GRAY = 'FFF2CC', 'F2F2F2', 'FFFBEA', '7F7F7F'
C_RED, C_AMBER, C_YEL = 'C00000', '8B5E00', 'FFFF00'
MONEY = '#,##0.00'
MONEY0 = '#,##0.00;-#,##0.00;;@'          # 0 不显示
DATE = 'yyyy/mm/dd'
MONTH = 'yyyy"年"m"月"'
MD = 'm"月"d"日"'

thin = Side(style='thin', color='BFBFBF')
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
NOBOX = Border()


def fill(c):
    return PatternFill('solid', fgColor=c)


def put(ws, ref, value=None, *, font=None, fill_=None, fmt=None, al=None, border=BOX, bold=False, color=None, size=10):
    c = ws[ref]
    if value is not None and type(c).__name__ != 'MergedCell':
        c.value = value
    c.font = font or Font(name=FONT, size=size, bold=bold, color=color)
    if fill_:
        c.fill = fill(fill_)
    if fmt:
        c.number_format = fmt
    c.alignment = al or Alignment(horizontal='center', vertical='center', wrap_text=True)
    c.border = border
    return c


def title(ws, text, last_col, height=30):
    ws.merge_cells(f'A1:{last_col}1')
    put(ws, 'A1', text, font=Font(name=FONT, size=15, bold=True, color='FFFFFF'), fill_=C_TITLE,
        al=Alignment(horizontal='left', vertical='center'), border=NOBOX)
    ws.row_dimensions[1].height = height


def note(ws, ref_range, text, height=24):
    a = ref_range.split(':')[0]
    ws.merge_cells(ref_range)
    put(ws, a, text, font=Font(name=FONT, size=9, color=C_AMBER), fill_=C_NOTE,
        al=Alignment(horizontal='left', vertical='center', wrap_text=True), border=NOBOX)
    row = int(''.join(ch for ch in a if ch.isdigit()))
    ws.row_dimensions[row].height = height


def section(ws, ref_range, text, color=C_SEC, height=22):
    a = ref_range.split(':')[0]
    if ':' in ref_range:
        ws.merge_cells(ref_range)
    put(ws, a, text, font=Font(name=FONT, size=11, bold=True, color='FFFFFF'), fill_=color,
        al=Alignment(horizontal='left', vertical='center', wrap_text=True))
    row = int(''.join(ch for ch in a if ch.isdigit()))
    ws.row_dimensions[row].height = height


def head(ws, ref, text, color=C_SEC):
    return put(ws, ref, text, font=Font(name=FONT, size=10, bold=True, color='FFFFFF'), fill_=color)


def label(ws, ref, text):
    return put(ws, ref, text, font=Font(name=FONT, size=9, bold=True), fill_=C_LABEL)


PCT2 = '[<=1]0%;0"%"'        # 比例：0.8 显示 80%，填 80 也显示 80%


def inp(ws, ref, value=None, fmt=None, align='center'):
    num = fmt is not None and fmt != '@'
    return put(ws, ref, value, font=Font(name=NUMF if num else FONT, size=10), fill_=C_IN, fmt=fmt,
               al=Alignment(horizontal=align, vertical='center', wrap_text=align != 'left'))


def calc(ws, ref, formula, fmt=None, align=None, bold=False, color=C_GRAY, fill_=C_VAL, size=10):
    if align is None:
        align = 'right' if fmt and fmt not in ('@', DATE, MONTH, MD, 'General') else 'center'
    return put(ws, ref, formula, font=Font(name=NUMF, size=size, bold=bold, color=color), fill_=fill_, fmt=fmt,
               al=Alignment(horizontal=align, vertical='center', wrap_text=align == 'left'))


def big(ws, ref, formula, fmt=MONEY, fill_=C_VAL, color=C_RED):
    return put(ws, ref, formula, font=Font(name=NUMF, size=10, bold=True, color=color), fill_=fill_, fmt=fmt,
               al=Alignment(horizontal='center', vertical='center', wrap_text=True))


def hint_cf(ws, rng):
    """※ 红字、△ 琥珀字（跟原来那本一样）。"""
    a = rng.split(':')[0]
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({a},1)="※"'], font=Font(color=C_RED, bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({a},1)="△"'], font=Font(color=C_AMBER)))


def dv_list(ws, rng, formula1, error='先去【基础资料】或【往来单位】把它加上，或者选一个已有的。'):
    dv = DataValidation(type='list', formula1=formula1, allow_blank=True, showErrorMessage=False,
                        errorTitle='不在清单里', error=error)
    dv.add(rng)
    ws.add_data_validation(dv)
    return dv


def dv_date(ws, rng):
    dv = DataValidation(type='date', operator='between', formula1='DATE(2000,1,1)', formula2='DATE(2100,12,31)',
                        allow_blank=True, showErrorMessage=True, errorTitle='不是有效日期',
                        error='日期必须是真正的日期，不能是文本。像 2026.12.3 这种会被当成文字，改成 2026/12/3 就行。')
    dv.add(rng)
    ws.add_data_validation(dv)
    return dv


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def hide_cols(ws, first, last):
    from openpyxl.utils import column_index_from_string as CI
    for i in range(CI(first), CI(last) + 1):
        ws.column_dimensions[CL(i)].hidden = True


def link(ws, ref, text, target):
    c = put(ws, ref, text, font=Font(name=FONT, size=10, color='0563C1', underline='single'),
            al=Alignment(horizontal='left', vertical='center'))
    c.hyperlink = f'#{target}'
    return c
