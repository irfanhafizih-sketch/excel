"""Shared pieces of the 商砼 entry book (entryst*.py): message codes for the 问题提示 columns, list-sheet layout, range helpers."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layoutst import *
from calcst import esc, tr, idx, rate_of, mon, numok, skey, item_of, item_one, use_code, wfac, code_of, chooser, price_at, price_of

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
RATE = '0.0%'
VOLF = '#,##0.00;[Red]-#,##0.00;"-"'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
MONEY_Z = '#,##0.00;[Red]-#,##0.00;;@'   # 0 shows nothing (the empty rows)


def q(sheet):
    return f"'{sheet}'!"


MSGS = ['']
ENTRY_PRINT = {}


def code(msg):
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
        d.error = '不在清单里：先到【基础资料】【往来单位】【工程项目】【原材料】【配合比】【车辆】【员工】加上，不然报表找不到它'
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


def optdate(d):
    return f'AND({tr(d)}<>"",NOT(ISNUMBER({d})))'


def pv(p):
    return f'AND({p}>0,INDEX(单位有效,MAX(1,{p}))=1)'


def xv(x):
    return f'AND({x}>0,INDEX(项目有效,MAX(1,{x}))=1)'


def mv(j):
    return f'AND({j}>0,INDEX(材料有效,MAX(1,{j}))=1)'


def prv(p):
    return f'AND({p}>0,INDEX(产品有效,MAX(1,{p}))=1)'


def vv(v):
    return f'AND({v}>0,INDEX(车辆有效,MAX(1,{v}))=1)'


def ev(e):
    return f'AND({e}>0,INDEX(员工有效,MAX(1,{e}))=1)'


def keys(f, c, ut, mi, nat):
    """the keys every cost row carries: onk = (中心×10+性质)×100+月序, gk = 中心×100+月序"""
    f['onk'] = f'=IF(AND({c("ok")}=1,{ut}>=1),({ut}*10+{nat})*100+{mi},0)'
    f['gk'] = f'=IF(AND({c("ok")}=1,{ut}>=1),{ut}*100+{mi},0)'


def dw_(k): return rng(DW, DWc[k], R0, DW1)
def xm_(k): return rng(XM, XMc[k], R0, XM1)
def jg_(k): return rng(JG, JGc[k], R0, JG1)
def ml_(k): return rng(ML, MLc[k], R0, ML1)
def pb_(k): return rng(PB, PBc[k], R0, PB1)
def cl_(k): return rng(CLV, CLc[k], R0, CL1)
def yg_(k): return rng(YG, YGc[k], R0, YG1)
def gd_(k): return rng(GZC, GDc[k], R0, GZC1)
def tx_(k): return rng(TX, TXc[k], R0, TX1)
def fh_(k): return rng(FH, FHc[k], R0, FH1)
def cg_(k): return rng(CG, CGc[k], R0, CG1)
def pd_(k): return rng(PD, PDc[k], R0, PD1)
def cy_(k): return rng(CY, CYc[k], R0, CY1)
def gz_(k): return rng(GZ, GZc[k], R0, GZ1)
def zj_(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def fy_(k): return rng(FY, FYc[k], R0, FY1)
def tz_(k): return rng(TZ, TZc[k], R0, TZ1)
def qc_(k): return rng(QC, QCc[k], R0, QC1)
