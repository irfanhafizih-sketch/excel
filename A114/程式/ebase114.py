"""Shared pieces of the entry book (entry114*.py): message codes for the 问题提示 columns, list-sheet layout, range helpers."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout114 import *
from calc114 import esc, tr, idx, rate_of, mon, numok, skey, code_of, chooser

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
TEXT = '@'
RATE = '0.0%'
KWH = '#,##0.0000;[Red]-#,##0.0000;"-"'
KWH2 = '#,##0.00;[Red]-#,##0.00;0'        # 电费单五段：0 显示 0（真的是 0），空着就是空的（没填）
PRICE = '0.000000'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
MONEY_Z = '#,##0.00;[Red]-#,##0.00;;@'   # 0 shows nothing (the empty rows)


def q(sheet):
    return f"'{sheet}'!"


MSGS = ['']
ENTRY_PRINT = {}
CUR = [None]                # the sheet being built: codechain notes which messages it can show (fit_tips)
USED = {}


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    """nested IF that returns a message number; the text is looked up in 提示文字 (keeps the big sheets small)."""
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
        if CUR[0]:
            USED.setdefault(CUR[0], set()).add(msg)
    look = f'INDEX(提示,1+{f})&""'
    return f'=IF({empty_if},"",{look})' if empty_if else '=' + look


def is_red(msg):
    return bool(msg) and not msg.startswith('注意') and not msg.startswith('（')


def tip_rules(ws, colref, r0, r1):
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')


def err_flag(tipref):
    return f'=IF(AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（"),1,0)'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【基础资料】【站点信息】【往来单位】【资产登记】加上，不然报表找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=64, hdr_h=58, fmts=None):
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
    """print the header and the rows filled in so far; used = columns that mark a row in use; the last row goes in hc2.
    LOOKUP(2,1/…) not SUMPRODUCT(MAX(…)): WPS cuts the range of the second one down to one cell (#VALUE!, A013 门窗)."""
    t = ws.title
    filled = '+'.join(f'(LEN(${c}${R0}:${c}${r1})>0)' for c in used)
    helper(ws, 2, hc, f'=MAX({R0},IFERROR(LOOKUP(2,1/(({filled})>0),ROW(${used[0]}${R0}:${used[0]}${r1})),{R0}))', INT)
    ENTRY_PRINT[t] = f"'{t}'!$A$3:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"
    ws.print_title_rows = '3:3'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def datechk(d, du, missing=None, before=None):
    out = [(f'AND({tr(d)}<>"",{du}=0)', DATE_BAD)]
    if missing:
        out.append((f'{du}=0', missing))
    if before:
        out.append((f'{du}<开账日', before))
        out.append((f'{mon(du, "开账日")}>{N_MON}', MON_MSG))
    return out


def dval(d):
    return f'IF(ISNUMBER({d}),INT({d}),0)'


def pv(p):
    return f'AND({p}>0,INDEX(单位有效,MAX(1,{p}))=1)'


def sv(s):
    """station index s points at a valid 站点信息 row"""
    return f'AND({s}>0,INDEX(站点有效,MAX(1,{s}))=1)'


def st_of(x):
    """站点信息 position of a station name (0 blank, −1 not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},站点,0),-1))'


def av(a):
    return f'AND({a}>0,INDEX(资产有效,MAX(1,{a}))=1)'


def asset_of(x):
    """资产登记 position (0 blank, −1 not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(skey(x))},资产键,0),-1))'


def dw_(k): return rng(DW, DWc[k], R0, DW1)
def zj_(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def sd_(k): return rng(SD, SDc[k], R0, SD1)
def gj_(k): return rng(GJ, GJc[k], R0, GJ1)
def zc_(k): return rng(ZC, ZCc[k], R0, ZC1)
def zd_(k): return rng(ZD, ZDc[k], R0, ZD1)
def qc_(k): return rng(QC, QCc[k], R0, QC1)


def text_width(t):
    """display width of a text (a CJK character counts 2)"""
    import unicodedata
    return sum(2 if unicodedata.east_asian_width(ch) in 'WF' else 1 for ch in str(t))


def fit_tips(wb, tip_cols):
    """widen each sheet's 问题提示 column so its longest possible message shows on one line (tip_cols: sheet -> column letters)"""
    for sh, cols in tip_cols.items():
        msgs = USED.get(sh, ())
        if not msgs:
            continue
        need = min(80, max(text_width(m) for m in msgs) + 3)
        for col_ in cols:
            d = wb[sh[0] if isinstance(sh, tuple) else sh].column_dimensions[col_]
            if (d.width or 0) < need:
                d.width = need

