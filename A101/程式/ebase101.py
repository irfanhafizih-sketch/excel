"""Helpers of the A101 entry book: message numbers for the 问题提示 columns, list-sheet scaffolding, formats."""
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import column_index_from_string as CI
from common import *
from layout101 import *
from calc101 import esc, tr

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
NUM4 = '#,##0.00##;[Red]-#,##0.00##;0'
QTY3 = '#,##0.###;[Red]-#,##0.###;0'
RATE = '0%'
PCT1 = '0.0%'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
USE_FMT = '"计入";"计入";"不算"'
WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'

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


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【商品】【客户】【供应商】【基础资料】加上，不然汇总表找不到它'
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
    helper(ws, 2, hc, f'=MAX({R0},SUMPRODUCT(MAX((LEN({filled})>0)*ROW(${used[0]}${R0}:${used[0]}${r1}))))', INT)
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


def code_of(x, names):
    """position of the text x in a fixed list (1..n; 0 when blank or not one of them)"""
    t = tr(x)
    f = '0'
    for i, n in reversed(list(enumerate(names, 1))):
        f = f'IF({t}="{n}",{i},{f})'
    return f


def unit_fac(p, u):
    """how many base units in one unit u of product p (p = 商品序 cell; 0 = this unit does not fit the product)"""
    t = tr(u)
    from calc101 import kgw
    ix = lambda name: f'TRIM(INDEX({name},{p})&"")'
    return (f'IF({p}=0,0,IF(OR({t}="",{t}={ix("商品单位")}),1,IF(AND({t}={ix("商品单位2")},INDEX(商品换算2,{p})>0),'
            f'INDEX(商品换算2,{p}),IF(AND({t}={ix("商品单位3")},INDEX(商品换算3,{p})>0),INDEX(商品换算3,{p}),'
            f'IF(AND({kgw(u)}>0,INDEX(商品公斤,{p})>0),{kgw(u)}/INDEX(商品公斤,{p}),0)))))')
