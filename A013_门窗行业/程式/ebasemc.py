"""Helpers of the A013 门窗业 entry book: message numbers for the 问题提示 columns, list-sheet scaffolding, formats."""
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.utils import column_index_from_string as CI
from common import *
from layoutmc import *
from calcmc import esc, tr

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
PRICE = '#,##0.00##;[Red]-#,##0.00##;0'
QTY0 = '#,##0.##;[Red]-#,##0.##;0'
RATE = '0%'
PCT1 = '0.0%'
FX = '0.0000'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over

MSGS = ['']
ENTRY_PRINT = {}


def q(sheet):
    return f"'{sheet}'!"


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    """nested IF that returns a message number; the text is looked up in 提示 (keeps the big sheets small)."""
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
    look = f'INDEX(提示,1+{f})&""'
    return f'=IF({empty_if},"",{look})' if empty_if else '=' + look


def tip_rules(ws, colref, r0, r1):
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')
    ws.conditional_formatting.add(f'{colref}{r0}:{colref}{r1}',
                                  FormulaRule(formula=[f'LEFT({a},1)="（"'], font=Font(color='FF808080')))


def err_flag(tipref):
    return f'=IF(AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（"),1,0)'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【往来单位】【基础资料】【固定资产】加上，不然报表找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=64, hdr_h=44, fmts=None):
    ws.sheet_properties.tabColor = tab
    vis = [k for k, _ in spec if k not in hidden]
    last = cmap[vis[-1]]
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    ws.freeze_panes = freeze
    for k, h in spec:
        head(ws, 3, cmap[k], h, helper=k in hidden)
    ws.row_dimensions[3].height = hdr_h
    widths(ws, {cmap[k]: w for k, w in widths_.items()})
    fmts = fmts or {}
    for k in inputs_:
        for r in range(R0, r1 + 1):
            inp(ws, r, cmap[k], None, fmts.get(k))
    return last


def calc_cell(ws, r, c, f, fmt):
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
    cell.number_format = fmt
    return cell


def put(ws, r, cmap, f, hidden, fmts=None):
    fmts = fmts or {}
    for k, v in f.items():
        if k in hidden:
            helper(ws, r, cmap[k], v, fmts.get(k, INT))
        else:
            auto(ws, r, cmap[k], v, fmts.get(k))


def finish(ws, cmap, hidden, tipcol, r1, last):
    tip_rules(ws, tipcol, R0, r1)
    for k in hidden:
        ws.column_dimensions[cmap[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{r1}'


def print_to_last(ws, used, hc, last, r1):
    """print the header and the rows filled in so far; used = columns that mark a row in use; the last row goes in hc2"""
    t = ws.title
    filled = '&'.join(f'${c}${R0}:${c}${r1}' for c in used)
    # LOOKUP(2,1/(…),ROW(…)) = the last filled row; WPS gets SUMPRODUCT(MAX(LEN(range)…)) wrong (#VALUE!: the range is
    # cut to the cell in the same row), LOOKUP takes the whole range in WPS, Excel and LibreOffice
    helper(ws, 2, hc, f'=MAX({R0},IFERROR(LOOKUP(2,1/(LEN({filled})>0),ROW(${used[0]}${R0}:${used[0]}${r1})),0))', INT)
    ENTRY_PRINT[t] = f"'{t}'!$A$3:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"
    ws.print_title_rows = '3:3'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def datechk(d, du, missing, before=None):
    """checks of a date cell d (du = its helper: the day, 0 when not a date)"""
    out = [(f'AND({tr(d)}<>"",{du}=0)', '日期不对（要填真的日期，例如 2026-10-8）'),
           (f'{du}=0', missing)]
    if before:
        out.append((f'{du}<开账日', before))
    return out


def date_u(d):
    return f'=IF(ISNUMBER({d}),INT({d}),0)'


def optdate(d):
    return f'AND({tr(d)}<>"",NOT(ISNUMBER({d})))'


def notnum(x):
    return f'AND({tr(x)}<>"",NOT(ISNUMBER({x})))'


def pos_sum(vals):
    return '+'.join(f'MAX({v},0)' for v in vals)


def cum_rank(vals):
    """cumulative count of the non-zero voucher lines: r_k = number of non-zero values among the first k"""
    out, acc = [], ''
    for v in vals:
        acc = (acc + '+' if acc else '') + f'IF(ABS({v})>=0.005,1,0)'
        out.append('=' + acc)
    return out
