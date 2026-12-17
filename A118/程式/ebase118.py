"""Shared pieces of the entry book (entry118*.py): message codes for the 问题提示 columns, list-sheet layout, range helpers,
the paste area of the 汽修 settlement import, the 有内容 (content) flags of the trimmed sheets (轻量版)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout118 import *
from calc118 import esc, tr, idx, idx_or_bad, rate_of, mon, numok, skey, code_of, chooser, q2, num, isnumtxt, dtext, dval

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
TEXT = '@'
RATE = '0.0%'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
MONEY_Z = '#,##0.00;[Red]-#,##0.00;;@'   # 0 shows nothing (the empty rows)


def q(sheet):
    return f"'{sheet}'!"


MSGS = ['']
ENTRY_PRINT = {}
PHYS = {}            # 轻量版：每张录入的表有公式到第几行（build_entry 按资料的行数＋预留的空行定）
USED = {}            # 轻量版：每张录入的表资料用了几行（填写说明算预留了几行）


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    """nested IF that returns a message number; the text is looked up in 提示文字 (keeps the big sheets small).
    empty_if: a cheap test for a row with nothing typed (no message): the rest of the chain is then not worked out."""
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
DATE_BAD = '日期不对（要填真的日期，例如 2026-12-8）'


def spaced(x):
    """a typed name with spaces before / after it (the lists are matched on the trimmed text)"""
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
        d.error = '不在清单里：先到【基础资料】【收支类别】【往来单位】【员工】加上，不然报表找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=64, hdr_h=58, fmts=None):
    """r1: the last row the sheet has formulas and input cells in (on a trimmed sheet: the rows used + the reserve)"""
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


def print_to_last(ws, used, hc, last, r1, portrait=False, first_row=3):
    """print the header and the rows filled in so far; used = columns that mark a row in use; the last row goes in hc2.
    LOOKUP(2,1/…) not SUMPRODUCT(MAX(…)): WPS cuts the range of the second one down to one cell (#VALUE!, A013 门窗)."""
    t = ws.title
    filled = '+'.join(f'(LEN(${c}${R0}:${c}${r1})>0)' for c in used)
    helper(ws, 2, hc, f'=MAX({R0},IFERROR(LOOKUP(2,1/(({filled})>0),ROW(${used[0]}${R0}:${used[0]}${r1})),{R0}))', INT)
    ENTRY_PRINT[t] = f"'{t}'!$A${first_row}:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"
    ws.print_title_rows = f'{first_row}:{first_row}'
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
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


def dday(d):
    """a typed date cell → the day (0 when not a date)"""
    return f'IF(ISNUMBER({d}),INT({d}),0)'


def pv(p):
    """往来单位 p is a valid row"""
    return f'AND({p}>0,INDEX(单位有效,MAX(1,{p}))=1)'


def ev(e):
    """员工 e is a valid row"""
    return f'AND({e}>0,INDEX(员工有效,MAX(1,{e}))=1)'


def dw_(k): return rng(DW, DWc[k], R0, DW1)
def yg_(k): return rng(YG, YGc[k], R0, YG1)
def zj_(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def ys_(k): return rng(YS, YSc[k], R0, YS1)
def js_(k): return rng(JS, JSc[k], R0, JS1)
def bl_(k): return rng(BL, BLc[k], R0, BL1)
def gf_(k): return rng(GF, GFc[k], R0, GF1)
def gz_(k): return rng(GZ, GZc[k], R0, GZ1)
def dk_(k): return rng(DK, DKc[k], R0, DK1)
def qc_(k): return rng(QC, QCc[k], R0, QC1)
def lb_(k): return rng(LB, LBc[k], R0, CAT1)
def ln_(k): return rng(LB, LNc[k], R0, LN1)


# ===================================================================== 有内容 (the trimmed sheets: the report reads a row only when it has something)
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


# ===================================================================== 汽修 settlement import (paste area)
POS = {JS: (JS_POS, JS_POS0)}


def posname(sheet, key):
    """the defined name of a field's column position in the paste area (e.g. 结_车牌列)"""
    lab = [p[1] for p in POS[sheet][0] if p[0] == key][0]
    return f'结_{lab}列'


def pos_names():
    out = {}
    for sheet, (pos, pos0) in POS.items():
        for i, (key, label, alias, default) in enumerate(pos):
            c = CL(CI(pos0) + i)
            out[posname(sheet, key)] = f"{q(sheet)}${c}$3"
    return out


def paste_area(ws, headers, pos, pos0):
    """row 3: export headers (A..Z, pasted over by mom if the layout changes), 批次 and the two inputs in AA..AC, header positions from pos0."""
    for i in range(26):
        ws.column_dimensions[CL(i + 1)].width = 12.625 if i < 3 else 10
    for i in range(26):
        h = headers[i] if i < len(headers) else None
        inp(ws, 3, i + 1, h)
    ws.row_dimensions[3].height = 30
    for k, h in JS_INPUT:
        head(ws, 3, JSi[k], h)
    for i, (key, label, alias, default) in enumerate(pos):
        c = CL(CI(pos0) + i)
        expr = str(default)
        for nm_ in reversed(alias):
            expr = f'IFERROR(MATCH("{nm_}",$A$3:$Z$3,0),{expr})'
        head(ws, 2, c, f'{label}列', helper=True)
        helper(ws, 3, c, f'={expr}', INT)
        ws.column_dimensions[c].width = 6
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = 'A4'


def pv_(sheet, key, r, optional=False):
    """the value of a field in row r of the paste area"""
    nm_ = posname(sheet, key)
    v = f'INDEX($A{r}:$Z{r},{nm_})'
    return f'IF({nm_}=0,"",{v})' if optional else v


def stats(ws, last_col, key_col, counted_col, amt_col, r1):
    ws.merge_cells(f'AD1:{last_col}1')
    c = ws['AD1']
    k, n, a = (f'${key_col}${R0}:${key_col}${r1}', f'${counted_col}${R0}:${counted_col}${r1}', f'${amt_col}${R0}:${amt_col}${r1}')
    c.value = (f'="结算单 "&COUNTIF({k},"?*")&" 张，计入 "&SUM({n})&" 张，应收金额 "&TEXT(SUMIFS({a},{n},1),"#,##0.00")'
               f'&"；重复、不算的 "&(COUNTIF({k},"?*")-SUM({n}))&" 张"')
    c.font, c.fill, c.alignment = F_TOTAL, FILL_TOTAL, A_VC
