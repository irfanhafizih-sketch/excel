"""Shared pieces of the entry book (entry116*.py): message codes for the 问题提示 columns, list-sheet layout, range helpers, the
"previous row of the same key" lookup (running balances and first-in-first-out allocations stay quick: each row only looks back
through a window of WIN rows, the whole column only when the key is not in the window)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout116 import *
from calc116 import esc, tr, idx, rate_of, mon, numok, skey, code_of, chooser, seg_code, rng_key

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
TEXT = '@'
RATE = '0.0%'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
MONEY_Z = '#,##0.00;[Red]-#,##0.00;;@'   # 0 shows nothing (the empty rows)
USE_FMT = '"计入";;""'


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
DATE_BAD = '日期不对（要填真的日期，例如 2027-1-8）'


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【基础资料】【往来单位】【员工】加上，不然报表找不到它'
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


def dval(d):
    return f'IF(ISNUMBER({d}),INT({d}),0)'


def datechk(d, du, missing=None, before=None):
    out = [(f'AND({tr(d)}<>"",{du}=0)', DATE_BAD)]
    if missing:
        out.append((f'{du}=0', missing))
    if before:
        out.append((f'{du}<开账日', before))
    out.append((f'AND({du}>0,{mon(du, "开账日")}>{N_MON})', MON_MSG))
    return out


def pv(p):
    """unit index p points at a valid 往来单位 row"""
    return f'AND({p}>0,INDEX(单位有效,MAX(1,{p}))=1)'


def yv(e):
    """employee index e points at a valid 员工 row"""
    return f'AND({e}>0,INDEX(员工有效,MAX(1,{e}))=1)'


def unit_of(x):
    """往来单位 position (0 blank, −1 not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},单位,0),-1))'


def emp_of(x):
    """员工 position (0 blank, −1 not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},员工,0),-1))'


def key_of(x, keys):
    """position of a 单号 (订单号、批次号) in the key list (0 blank, −1 not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({skey(x)},{keys},0),-1))'


def prev_row(cols, key, r, win=WIN):
    """row number of the last row above r whose key (in any of `cols`) equals `key` (0 when none): the window of `win` rows first,
    the rest of the column only when the window does not have it."""
    if r == R0:
        return '0'
    a = max(R0, r - win)

    def look(r0_, r1_, absolute):
        d = '$' if absolute else ''
        cond = '+'.join(f'({d}{c}{d}{r0_}:{c}{r1_}={key})' for c in cols)
        return f'LOOKUP(2,1/({cond}),ROW({d}{cols[0]}{d}{r0_}:{cols[0]}{r1_}))'
    if a == R0:
        return f'IFERROR({look(R0, r - 1, True)},0)'
    return f'IFERROR({look(a, r - 1, False)},IFERROR({look(R0, a - 1, True)},0))'


def at_row(col_, prow, r):
    """value of column col_ on row prow (a row number above r); 0 when prow = 0"""
    if r == R0:
        return '0'
    return f'IF({prow}=0,0,N(INDEX(${col_}${R0}:{col_}{r - 1},{prow}-{R0 - 1})))'


def dw_(k): return rng(DW, DWc[k], R0, DW1)
def yg_(k): return rng(YG, YGc[k], R0, YG1)
def lp_(k): return rng(LP, LPc[k], R0, LP1)
def sk_(k): return rng(SK, SKc[k], R0, SK1)
def dh_(k): return rng(DH, DHc[k], R0, DH1)
def cg_(k): return rng(CG, CGc[k], R0, CG1)
def zj_(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def gz_(k): return rng(GZ, GZc[k], R0, GZ1)
def tz_(k): return rng(TZ, TZc[k], R0, TZ1)
def ku_(k): return rng(KU, KUc[k], R0, KU1)
def qc_(k): return rng(QC, QCc[k], R0, QC1)
def xx_(k): return rng(XX, FPc[k], R0, XX1)
def jx_(k): return rng(JX, FPc[k], R0, JX1)


def seg_name(code_):
    """版块 name of code 1 / 2 / 3"""
    return f'INDEX(版块清单,{code_})&""'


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
