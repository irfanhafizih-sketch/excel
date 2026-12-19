"""Shared pieces of the entry book (entryjd*.py, 酒店公寓): message codes for the 问题提示 columns, list-sheet layout, range helpers,
the 有内容 flags of the light sheets. Every formula of a light-sheet row refers to its own row (and to ranges from the header row HR
down to its own row: a row inserted above the first data row is inside), so a copied row works anywhere: inserted between two rows, pasted below the reserve."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layoutjd import *
from calcjd import esc, tr, idx_or_bad, rate_of, mon, chooser, code_of, q2

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
RATE = '0.0%'
QTYF = '#,##0.##;[Red]-#,##0.##;0'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
MONEY_Z = '#,##0.00;[Red]-#,##0.00;;@'   # 0 shows nothing (the empty rows)

MSGS = ['']
ENTRY_PRINT = {}
PHYS = {}            # 每张录入的表有公式到第几行（build_entry 按资料的行数＋预留的空行定）
USED = {}            # 每张录入的表资料用了几行


def q(sheet):
    return f"'{sheet}'!"


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


SHEET_MSGS = {}          # 每张表用到的提示文字（问题提示栏按最长的那句放宽：fit_tips）
CUR = ['']


def codechain(pairs, empty_if=None):
    """nested IF that returns a message number; the text is looked up in 提示文字 (keeps the sheets small).
    empty_if: a cheap test for a row with nothing typed (no message, the chain is not worked out)."""
    SHEET_MSGS.setdefault(CUR[0], set()).update(m for _c, m in pairs)
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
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
SPACE_MSG = '名称前后有多余的空格（去掉，不然别的表对不上）'
DATE_BAD = '日期不对（要填真的日期，例如 2026-12-18）'


def spaced(x):
    return f'AND(ISTEXT({x}),{x}<>TRIM({x}))'


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【基础资料】【收支类别】【房间】【往来单位】【员工】加上，不然报表找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=64, hdr_h=58, fmts=None):
    """r1: the last row with formulas and input cells (a light sheet: the rows used + the reserve)"""
    ws.sheet_properties.tabColor = tab
    vis = [k for k, _ in spec if k not in hidden]
    last = cmap[vis[-1]]
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    ws.freeze_panes = freeze
    for k, h in spec:
        head(ws, 3, cmap[k], h, helper=k in hidden)
    ws.row_dimensions[3].height = max(hdr_h, max(head_height(h, widths_.get(k, 9)) for k, h in spec if k not in hidden))
    widths(ws, {cmap[k]: w for k, w in widths_.items()})
    fmts = fmts or {}
    for k in inputs_:
        for r in range(R0, r1 + 1):
            inp(ws, r, cmap[k], None, fmts.get(k))
    return last


def head_height(text, width):
    """the row height a wrapped header needs (bold 10 pt: about two width units a Chinese character, 14 pt a line)"""
    per = max(1.0, (width - 1) / 2.0)
    lines = 0
    for part in str(text).split('\n'):
        n = sum(1.0 if ord(ch) > 255 else 0.55 for ch in part)
        lines += max(1, -(-n // per))
    return lines * 14 + 6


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


def print_to_last(ws, used, hc, last, portrait=False, first_row=3):
    """print the header and the rows filled in so far (rows R0..SRC_N looked at, so rows copied below the reserve count too);
    used = columns that mark a row in use; the last row goes in hc2. LOOKUP(2,1/…) not SUMPRODUCT(MAX(…)) (WPS, A013 门窗)."""
    t = ws.title
    filled = '+'.join(f'(LEN(${c}${HR}:${c}${SRC_N})>0)' for c in used)
    helper(ws, 2, hc, f'=MAX({R0},IFERROR(LOOKUP(2,1/(({filled})>0),ROW(${used[0]}${HR}:${used[0]}${SRC_N})),{R0}))', INT)
    ENTRY_PRINT[t] = f"'{t}'!$A${first_row}:INDEX('{t}'!${last}$1:${last}${SRC_N},'{t}'!${hc}$2)"
    ws.print_title_rows = f'{first_row}:{first_row}'
    page_setup(ws, portrait)


def page_setup(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def whole(sh, c):
    """the column of a light sheet from the header row to SRC_N (rows inserted above the first data row and rows copied below
    the reserve are inside; the header is text, so COUNTIF/SUMIFS/MAXIFS on numbers skip it)"""
    return rng(sh, c, HR, SRC_N)


def datechk(d, du, missing=None, before=None):
    out = [(f'AND({tr(d)}<>"",{du}=0)', DATE_BAD)]
    if missing:
        out.append((f'{du}=0', missing))
    if before:
        out.append((f'{du}<开账日', before))
        out.append((f'{mon(du, "开账日")}>{N_MON}', MON_MSG))
    return out


def dday(d):
    """a typed date cell → the day (0 when not a date)"""
    return f'IF(ISNUMBER({d}),IF(AND({d}>=36526,{d}<73051),INT({d}),0),0)'


def flag_f(r, cols):
    """=1 when any of the input cells cols (column letters, typed by hand: no default formulas) of row r has something"""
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


def pv(p):
    """往来单位 p is a valid row"""
    return f'AND({p}>0,INDEX(单位有效,MAX(1,{p}))=1)'


def ev(e):
    """员工 e is a valid row"""
    return f'AND({e}>0,INDEX(员工有效,MAX(1,{e}))=1)'


def seg_code(x):
    """业态 typed → 1 酒店 2 公寓 3 公共 (blank → 0, not in the list → −1)"""
    return code_of(x, SEGS)


def dw_(k): return rng(DW, DWc[k], R0, DW1)
def yg_(k): return rng(YG, YGc[k], R0, YG1)
def fj_(k): return rng(FJ, FJc[k], R0, FJ1)
def lb_(k): return rng(LB, LBc[k], R0, CAT1)
def qc_(k): return rng(QC, QCc[k], R0, QC1)


def text_width(t):
    """Excel column width that shows the text in one line (CJK and full-width ＝ 2, the rest ＝ 1, plus a margin)"""
    return sum(2 if ord(ch) > 255 else 1 for ch in t) + 2


def fit_tips(wb, cmaps, cap=92):
    """widen each sheet's 问题提示 column to its longest message (A094/A114 的做法)"""
    for sh, cm in cmaps.items():
        msgs = SHEET_MSGS.get(sh) or ()
        if not msgs or 'tip' not in cm:
            continue
        col_ = cm['tip']
        cd = wb[sh].column_dimensions[col_]
        need = min(cap, max(text_width(m) for m in msgs))
        if (cd.width or 0) < need:
            cd.width = need
