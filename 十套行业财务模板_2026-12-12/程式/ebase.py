"""Shared pieces of the entry book: message codes for the 问题提示 columns (the text sits in the hidden 提示文字 sheet, the big sheets
only keep a number), list-sheet layout, the "previous row of the same key" lookup (running balances stay quick: each row only looks
back through a window of WIN rows, the whole column only when the key is not in the window), print areas, names."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout import *
from calc import esc, tr, mon, numok, skey, check_name

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
TEXT = '@'
RATE = '0.0%'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
MONEY_Z = '#,##0.00;[Red]-#,##0.00;;@'   # 0 shows nothing (the empty rows)
QTY_Z = '#,##0.###;[Red]-#,##0.###;;@'

MSGS = ['']
ENTRY_PRINT = {}
CUR = [None]                # the sheet being built: codechain notes which messages it can show (fit_tips)
USED = {}
NAMES = {}                  # defined names of the entry book


def nm(name, ref):
    check_name(name)
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
    low = {k.lower(): k for k in NAMES}
    assert name.lower() not in low or low[name.lower()] == name, ('名称只差大小写', name)
    NAMES[name] = ref
    return name


def q(sheet):
    return f"'{sheet}'!"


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


def red_of(tipref):
    """1 when the 问题提示 cell shows a red message (not 注意, not a grey note in brackets)"""
    return f'IF(AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（"),1,0)'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
DATE_BAD = '日期不对（要填真的日期，例如 2027-1-8）'


def dv(ws, formula1, sqref, prompt=None, stop=True):
    """drop-down list; stop=False lets other text in (a warning only)"""
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if not stop:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【基础资料】【往来单位】等表加上，不然报表找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(t, ws, title_text, note_text, widths_, inputs_, freeze, tab, note_h=64, hdr_h=40, fmts=None):
    """title, note, headers (row 3) and the input cells of a list sheet built from a layout T"""
    ws.sheet_properties.tabColor = tab
    title(ws, title_text, t.last)
    note(ws, note_text, t.last, height=note_h)
    ws.freeze_panes = freeze
    for k in t.vis:
        head(ws, 3, t.c[k], t.head[k])
    for k in t.hid:
        head(ws, 3, t.c[k], t.head[k], helper=True)
    ws.row_dimensions[3].height = hdr_h
    widths(ws, {t.c[k]: w for k, w in widths_.items() if k in t.c})
    fmts = fmts or {}
    for k in inputs_:
        for r in range(t.r0, t.r1 + 1):
            inp(ws, r, t.c[k], None, fmts.get(k))


def calc_cell(ws, r, c, f, fmt):
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
    cell.number_format = fmt
    return cell


def put(ws, t, r, f, fmts=None):
    """auto (grey) cells for visible keys, helper cells for hidden ones"""
    fmts = fmts or {}
    for k, v in f.items():
        if k in t.hid:
            helper(ws, r, t.c[k], v, fmts.get(k, INT))
        else:
            auto(ws, r, t.c[k], v, fmts.get(k))


def finish(ws, t, tipkey='tip'):
    if 'err' in t.hid and t.sheet != ZJ:
        for r in range(t.r0, t.r1 + 1):
            helper(ws, r, t.c['err'], '=' + red_of(f'{t.c[tipkey]}{r}'), INT)
    tip_rules(ws, t.c[tipkey], t.r0, t.r1)
    for k in t.hid:
        ws.column_dimensions[t.c[k]].hidden = True
    if t.gapcol:
        ws.column_dimensions[t.gapcol].width = 2
    ws.auto_filter.ref = f'A3:{t.last}{t.r1}'


def name_cols(t, prefix, keys):
    """short names for whole columns (the report book reads them through [1])"""
    for k in keys:
        nm(f'{prefix}_{k}', t.rng(k))


def print_to_last(ws, t, used, hc_row=2):
    """print the header and the rows filled in so far; used = keys that mark a row in use; the last row goes in a helper cell.
    LOOKUP(2,1/…) not SUMPRODUCT(MAX(…)): WPS cuts the range of the second one down to one cell (#VALUE!, A013 门窗)."""
    hc = t.c[t.hid[0]]
    filled = '+'.join(f'(LEN(${t.c[k]}${t.r0}:${t.c[k]}${t.r1})>0)' for k in used)
    first = t.c[used[0]]
    helper(ws, hc_row, hc, f'=MAX({t.r0},IFERROR(LOOKUP(2,1/(({filled})>0),ROW(${first}${t.r0}:${first}${t.r1})),{t.r0}))', INT)
    s = t.sheet
    ENTRY_PRINT[s] = f"'{s}'!$A$3:INDEX('{s}'!${t.last}$1:${t.last}${t.r1},'{s}'!${hc}${hc_row})"
    ws.print_title_rows = '3:3'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def datechk(d, du, missing=None, before=None):
    out = [(f'AND({tr(d)}<>"",{du}=0)', DATE_BAD)]
    if missing:
        out.append((f'{du}=0', missing))
    if before:
        out.append((f'AND({du}>0,{du}<开账日)', before))
    out.append((f'AND({du}>0,{mon(du)}>{N_MON})', MON_MSG))
    return out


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


def first_of(colref, r, r0, r1):
    """1 when the text in this row is the first row with that text in the column (0 blank / later ones)"""
    x = f'${colref}{r}'
    return f'IF({tr(x)}="",0,IF(IFERROR(MATCH({esc(tr(x))},${colref}${r0}:${colref}${r1},0),0)={r - r0 + 1},1,0))'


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
            d = wb[sh].column_dimensions[col_]
            if (d.width or 0) < need:
                d.width = need


def date_widths(ws, cols, w=16):
    for c in cols:
        d = ws.column_dimensions[c]
        if (d.width or 0) < w:
            d.width = w
