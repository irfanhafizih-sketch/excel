"""Helpers of the A089 entry book (第四版, her 12-20 layout): input cells, drop-down lists, light-green default formulas, the price
list lookup, the dashboard styles, and the light rows of the 录入 sheets.

Light rows (资金录入、采购录入、销售录入、直营红包费用、后勤工资费用、往来调整): only the rows in use plus a reserve have formulas, and every
row has the same formulas: they look at their own row, at ranges from the header row down to their own row, and at whole columns
(header row .. SRC_N). No formula points at one cell of another row, so a row can be inserted anywhere (also above the first data
row), deleted, or copied below the reserve without #REF! or a gap."""
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout89 import *
from calc89 import check_name, esc

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
MONEYB = '#,##0.00;[Red]-#,##0.00;""'
PRICE = '#,##0.00##;[Red]-#,##0.00##;0'
QTY0 = '#,##0.##;[Red]-#,##0.##;0'
RATE = '0.0%'
PCT1 = '0.0%;[Red]-0.0%;""'
TEXT = '@'
YUAN = '"¥"#,##0.00;[Red]-"¥"#,##0.00;"¥"0.00'

PHYS = {}            # light sheet: the last row with formulas (build_entry: the rows in use + RESERVE)
USED = {}            # light sheet: rows in use when the book was built


def q(sheet):
    return f"'{sheet}'!"


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def cell(sh, c, r):
    return f'{q(sh)}${c}${r}'


def whole(sh, c):
    """a light sheet's column from its header row to SRC_N: rows inserted above the first data row and rows copied below the
    reserve are inside; the header is text, so SUMIFS / COUNTIFS / MAXIFS on numbers skip it"""
    return rng(sh, c, HROW[sh], SRC_N)


def upto(sh, c, r):
    """this sheet's column from the header row down to row r (a running total: deleting a row above shrinks it, no #REF!)"""
    return f'${c}${HROW[sh]}:{c}{r}'


def above(sh, c, r):
    """from the header row down to the row above r (the header alone for the first data row)"""
    return f'${c}${HROW[sh]}:{c}{r - 1}'


def tx(x):
    return f'TRIM({x}&"")'


def nk(x):
    """a name as a key: trimmed, full-width brackets （） as ()  (兰沙燕（北京） and 兰沙燕(北京) are the same supplier)"""
    return f'SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"（","("),"）",")")'


def pct(x, default='0'):
    """5% / 0.05 / 5 → 0.05 (default when blank / not a number)"""
    return f'IF(ISNUMBER({x}),IF({x}>=1,{x}/100,{x}),{default})'


def numtxt(x):
    """a number, or the first number in a text like “≥225元<450元”, “资质2元一本”, “<225元” (0 when there is none)"""
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x}&"","资质",""),"≥",""),">=",""),"<",""),"＜",""),"元",REPT(" ",60))'
    return f'IF(ISNUMBER({x}),{x},IFERROR(--TRIM(LEFT({s},60)),0))'


def dday(d):
    """a typed date cell → the day (0 when not a date)"""
    return f'IF(ISNUMBER({d}),IF(AND({d}>=36526,{d}<73051),INT({d}),0),0)'


NAMES = {}


def add_name(wb, name, ref):
    check_name(name)
    old = NAMES.setdefault(name, ref)
    assert old == ref, (name, old, ref)
    wb.defined_names[name] = DefinedName(name, attr_text=ref)
    return name


def dv(ws, formula1, sqref, prompt=None):
    """drop-down that never blocks typing: formula1 = 'a,b,c' (fixed list) or '=Name'. A name that is not in the list goes in
    (the cell turns red / the report book's 数据检查 lists it)"""
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = False
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


FILL_DEF = GOOD_FILL      # 淡绿＝默认公式（可以直接改）


def dflt(ws, row, column, formula, fmt=None):
    """a default formula in an input cell (light green): typing over it is fine"""
    c = ws.cell(row, col(column))
    c.value = formula
    c.font, c.fill, c.border = F_INPUT, FILL_DEF, BORDER
    if fmt:
        c.number_format = fmt
    return c


def sheet_title(ws, text, first, last, row=1, height=26):
    ws.merge_cells(f'{first}{row}:{last}{row}')
    c = ws[f'{first}{row}']
    c.value = text
    c.font = F_TITLE
    c.fill = FILL_TITLE
    c.alignment = A_VC
    ws.row_dimensions[row].height = height
    return c


def head_height(text, width):
    """the row height a wrapped header needs (bold 10 pt: about two width units a Chinese character, 14 pt a line)"""
    per = max(1.0, (width - 1) / 2.0)
    lines = 0
    for part in str(text).split('\n'):
        n = sum(1.0 if ord(ch) > 255 else 0.55 for ch in part)
        lines += max(1, -(-n // per))
    return lines * 14 + 6


def heads_spec(ws, row, cmap, spec, height=40):
    for k, h in spec:
        if h:
            head(ws, row, cmap[k], h)
        else:
            c = ws.cell(row, col(cmap[k]))
            c.fill, c.border = FILL_HEAD, BORDER
    ws.row_dimensions[row].height = height


def inputs(ws, cmap, keys, r0, r1, fmts=None):
    fmts = fmts or {}
    for k in keys:
        for r in range(r0, r1 + 1):
            inp(ws, r, cmap[k], None, fmts.get(k))


def hide(ws, letters):
    for c_ in letters:
        ws.column_dimensions[c_].hidden = True


def flag_f(r, cols):
    """=1 when any of the typed cells `cols` (column letters, no default formulas: COUNTA counts a formula that shows "") of row r
    has something"""
    groups, run = [], []
    for c in sorted(cols, key=CI):
        if run and CI(c) == CI(run[-1]) + 1:
            run.append(c)
        else:
            if run:
                groups.append(run)
            run = [c]
    groups.append(run)
    parts = ','.join(f'{g[0]}{r}' if len(g) == 1 else f'{g[0]}{r}:{g[-1]}{r}' for g in groups)
    return f'=IF(COUNTA({parts})=0,0,1)'


def price_expr(field, prod, d):
    """the price (cost / dj / gh) of the product named in cell `prod` on the day in cell `d`, the same rule as the report book: the
    价格调整 row of that product with that price filled and the latest 起用日期 on or before that day (two on the same day: the lower
    one), else 商品登记 (blank price = 0; a product not in the table = error)"""
    jg = lambda k: rng(JG, JGc[k], JG_R0, JG1)
    sp = lambda k: rng(SP, SPc[k], SP_R0, SP1)
    mx = (f'IF(ISNUMBER({d}),_xlfn.MAXIFS({jg("date")},{jg("prod")},"="&{esc(prod)},{jg("date")},"<"&(INT({d})+1),'
          f'{jg(field)},">-1E+300"),0)')
    hit = f'LOOKUP(2,1/(({jg("prod")}={prod})*(INT({jg("date")})=INT({mx}))*ISNUMBER({jg(field)})),{jg(field)})'
    return f'IF({mx}>0,N({hit}),N(INDEX({sp(field)},MATCH({esc(prod)},{sp("name")},0))))'


def print_to_last(ws, sh, used_cols, hc, last, first_row):
    """print the header and the rows filled in so far: the last row with 有内容 (the has column hc, rows down to SRC_N: rows
    copied below the reserve count too) goes in the hidden cell hc of row 1; the report book's mirrors read rows only down to it.
    LOOKUP(2,1/…) not SUMPRODUCT(MAX(…)) (WPS, A013 门窗). used_cols: kept for the callers (the has column covers them)."""
    hr = HROW[sh]
    rng_ = f'${hc}${hr}:${hc}${SRC_N}'
    c = ws[f'{hc}1']
    c.value = f'=MAX({ROW0[sh]},IFERROR(LOOKUP(2,1/({rng_}=1),ROW({rng_})),{ROW0[sh]}))'
    c.font = F_HELPER
    c.number_format = '0'
    PRINT_AREAS[sh] = f"'{sh}'!$A${first_row}:INDEX('{sh}'!${last}$1:${last}${SRC_N},'{sh}'!${hc}$1)"
    ws.print_title_rows = f'{hr}:{hr}'
    page_setup(ws)


PRINT_AREAS = {}


def page_setup(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


# ---------------------------------------------------------------- dashboards (采购录入、销售录入: the same look)
DASH_BAND = 'FF1F4E79'
F_DTITLE = Font(name=FONT, size=16, bold=True, color='FFFFFFFF')
F_DLABEL = Font(name=FONT, size=10, color='FF595959')
F_DSMALL = Font(name=FONT, size=10, color='FF404040')
F_DV = {'tot': Font(name=FONT, size=18, bold=True, color='FF1F3864'),
        'paid': Font(name=FONT, size=18, bold=True, color='FF2E7D32'),
        'open': Font(name=FONT, size=18, bold=True, color='FFC00000')}
F_DV2 = {'tot': Font(name=FONT, size=14, bold=True, color='FF1F3864'),
         'paid': Font(name=FONT, size=14, bold=True, color='FF2E7D32'),
         'open': Font(name=FONT, size=14, bold=True, color='FFC00000')}
FILL_CARD = fill('FFF2F5FA')
FILL_CARD2 = {'tot': fill('FFE8EEF7'), 'paid': fill('FFE6F4EA'), 'open': fill('FFFDECEA')}
FILL_LBL = fill('FFF2F2F2')
FILL_SEL = fill('FFFFF2CC')
FILL_BAND = fill(DASH_BAND)
_w = Side(style='thin', color='FFD9D9D9')
BOX = Border(left=_w, right=_w, top=_w, bottom=_w)
A_C = Alignment(horizontal='center', vertical='center')
A_L = Alignment(horizontal='left', vertical='center', indent=1)
A_R = Alignment(horizontal='right', vertical='center')


def merge_val(ws, rng_, value=None, font=None, fill_=None, align=None, fmt=None, border=None):
    a = rng_.split(':')[0]
    if ':' in rng_:
        ws.merge_cells(rng_)
    c = ws[a]
    if value is not None:
        c.value = value
    if font:
        c.font = font
    if align:
        c.alignment = align
    if fmt:
        c.number_format = fmt
    from openpyxl.utils.cell import range_boundaries
    if ':' in rng_:
        c0, r0_, c1, r1_ = range_boundaries(rng_)
    else:
        c0 = c1 = ws[a].column
        r0_ = r1_ = ws[a].row
    for rr in range(r0_, r1_ + 1):
        for cc in range(c0, c1 + 1):
            x = ws.cell(rr, cc)
            if fill_:
                x.fill = fill_
            if border:
                x.border = border
    return c


def databar(ws, sqref, color='FFFFC000'):
    ws.conditional_formatting.add(sqref, DataBarRule(start_type='num', start_value=0, end_type='max', color=color,
                                                     showValue=True))


def text_width(t):
    """Excel column width that shows the text in one line (CJK and full-width ＝ 2, the rest ＝ 1, plus a margin)"""
    return sum(2 if ord(ch) > 255 else 1 for ch in t) + 2
