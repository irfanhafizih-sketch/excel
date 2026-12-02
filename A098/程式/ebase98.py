"""Shared pieces of the entry book (entry98*.py): message codes for the 问题提示 columns, list-sheet layout, range helpers."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout98 import *
from calc98 import esc, tr, numok, rate_of, dateval, check_name, cn_upper, pct, mi, accd

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
TEXT = '@'
NUM = '#,##0.####;[Red]-#,##0.####;0'
PRICE = '#,##0.00##;[Red]-#,##0.00##;0'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
MONEYZ = '#,##0.00;[Red]-#,##0.00;"-"'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over

NAMES = {}


def nm(name, ref):
    check_name(name)
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
    low = {k.lower(): k for k in NAMES}
    assert name.lower() not in low or low[name.lower()] == name, ('名称只差大小写', name)
    NAMES[name] = ref
    return name


def q(sheet):
    return f"'{sheet}'!"


MSGS = ['']
ENTRY_PRINT = {}
ROW_BREAKS = {}


USED = set()                         # 这张表用到的提示（fit_tips 按最长的放宽「这一行的问题」）


def code(msg):
    USED.add(msg)
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    """nested IF that returns a message number; the text is looked up in 提示文字 (keeps the big sheets small)."""
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
    look = f'INDEX(提示,1+{f})&""'
    return f'=IF({empty_if},"",{look})' if empty_if else '=' + look


def text_width(t):
    """大约几个栏宽单位（9～10 号字：中文字、全形标点约 1.8，其他 1）。"""
    import unicodedata
    return sum(1.8 if unicodedata.east_asian_width(ch) in 'WF' else 1.0 for ch in t)


def fit_tips(ws, hdr_row=3):
    """「这一行的问题」栏放宽到这张表最长的提示一行放得下（LibreOffice 看 PDF 发现长的提示被切掉）。"""
    need = max((text_width(m) for m in USED), default=0) + 2
    for c in ws[hdr_row]:
        if c.value == '这一行的问题':
            d = ws.column_dimensions[c.column_letter]
            d.width = max(d.width or 0, min(round(need), 90))
    USED.clear()


def tip_rules(ws, colref, r0, r1):
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font
    ws.conditional_formatting.add(f'{colref}{r0}:{colref}{r1}',
                                  FormulaRule(formula=[f'LEFT({a},1)="（"'], font=Font(color='FF808080')))


def red_of(tipref):
    return f'AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（")'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


def dv(ws, formula1, sqref, warn=False, prompt=None, error=None):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.error = error or '不在清单里（也可以照样用）'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=64, hdr_h=58):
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
    return last


def calc_cell(ws, r, c, f, fmt=None):
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
    if fmt:
        cell.number_format = fmt
    return cell


def finish(ws, cmap, hidden, tipcol, r1, last):
    tip_rules(ws, tipcol, R0, r1)
    for k in hidden:
        ws.column_dimensions[cmap[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{r1}'


def print_to_last(ws, used, hc, last, r1, landscape=True):
    """print the header and the rows filled in so far; used = columns that mark a row in use; the last row goes in hc2.
    LOOKUP(2,1/…) not SUMPRODUCT(MAX(…)): WPS cuts the range of the second one down to one cell (#VALUE!, A013 门窗)."""
    t = ws.title
    filled = '+'.join(f'(LEN(${c}${R0}:${c}${r1})>0)' for c in used)
    helper(ws, 2, hc, f'=MAX({R0},IFERROR(LOOKUP(2,1/(({filled})>0),ROW(${used[0]}${R0}:${used[0]}${r1})),{R0}))', INT)
    ws.column_dimensions[hc].hidden = True             # 印到第几行的辅助格，不给人看
    ENTRY_PRINT[t] =f"'{t}'!$A$3:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"
    ws.print_title_rows = '3:3'
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def sp_(k): return rng(SP, SPc[k], R0, SP1)
def kh_(k): return rng(KH, KHc[k], R0, KH1)
def gy_(k): return rng(GY, GYc[k], R0, GY1)
def xs_(k): return rng(XS, XSc[k], R0, XS1)
def jh_(k): return rng(JH, JHc[k], R0, JH1)
def zj_(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def tz_(k): return rng(TZ, TZc[k], R0, TZ1)
def wt_(k): return rng(WT, WTc[k], R0, WT1)
def fa_(k): return rng(FA, FAc[k], R0, FA1)


def setting(k):
    return f"'{JC}'!$B${SET[k]}"


def lookup_pos(keyname, okname, text):
    """position of a name in a master list (0 = blank, -1 = not there or that row is red)"""
    pos = f'IFERROR(MATCH({esc(text)},{keyname},0),0)'
    return f'IF({text}="",0,IF({pos}=0,-1,IF(INDEX({okname},MAX(1,{pos}))=1,{pos},-1)))'


def prev_row(colkey, key, r, r0, win, two=None):
    """sheet row of the last earlier row (r0..r-1) whose column `colkey` (or `two`, a second key column) equals key; 0 if none.
    Looks in the `win` rows above first (typing a row costs a few hundred comparisons), then in the rest (A089)."""
    if r == r0:
        return '0'

    def cond(a, b):
        c1 = f'({colkey}{a}:{colkey}{b}={key})' if a != r0 else f'(${colkey}${r0}:{colkey}{b}={key})'
        if two:
            c2 = f'({two}{a}:{two}{b}={key})' if a != r0 else f'(${two}${r0}:{two}{b}={key})'
            c1 = f'({c1}+{c2})'
        rows = f'ROW({colkey}{a}:{colkey}{b})' if a != r0 else f'ROW(${colkey}${r0}:{colkey}{b})'
        return f'LOOKUP(2,1/{c1},{rows})'
    a = max(r0, r - win)
    if a == r0:
        return f'IFERROR({cond(r0, r - 1)},0)'
    return f'IFERROR({cond(a, r - 1)},IFERROR({cond(r0, a - 1)},0))'


def hc(name):
    """a hidden helper cell of 基础资料 (AG)"""
    return f"'{JC}'!${HC}${5 + HC_ITEMS.index(name)}"
