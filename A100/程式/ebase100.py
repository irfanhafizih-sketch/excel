"""Shared pieces of the A100 entry book builders (entry100.py, entry100b.py): message codes, sheet set-up, the lookups that turn a
合同号／单号 into the 账目 it points at."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout100 import *
from calc100 import esc, tr

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
RATE = '0%'
PCT1 = '0.0%'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
USE_FMT = '"计入";"计入";"不算"'


def q(sheet):
    return f"'{sheet}'!"


MSGS = ['']
ENTRY_PRINT = {}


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
        d.error = '不在清单里：先到【客户】【供应商】【基础资料】加上，不然汇总表找不到它'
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


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def pct(x):
    return f'IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),0)'


def datechk(d, du, missing, before=None):
    """checks of a date cell d (du = its helper: the day, 0 when not a date)"""
    out = [(f'AND({tr(d)}<>"",{du}=0)', '日期不对（要填真的日期，例如 2026-10-8）'),
           (f'{du}=0', missing)]
    if before:
        out.append((f'{du}<开账日', before))
    return out


def optdate(d):
    return f'AND({tr(d)}<>"",NOT(ISNUMBER({d})))'


def maxdate(f):
    """a MAXIFS date that shows blank when there is none"""
    return f'IFERROR(1/(1/{f}),"")'


# ===================================================================== item lookups (合同号／单号 → 账目)
# AR side: 销售安装合同, 维保合同, 收费单, 检验检测费 (q1..q4);  AP side: 采购合同, 配件单, 检验检测费 (q1..q3)
SIDE_KEYS = {1: ['销售合同键', '维保合同键', '收费单键', '检验键'], 2: ['采购合同键', '配件单键', '检验键']}
AR_ITEMS = [
    dict(ik='销售合同键', pi='销售合同客户', mod='1', co='销售合同公司', con='1', slot='销售合同项目首行', pc='销售合同项目确认日', dfr='1',
         lc='1', islot=lambda p: p),
    dict(ik='维保合同键', pi='维保合同客户', mod='2', co='维保合同公司', con='1', slot=lambda p: f'{N_XA}+{p}', pc='0', dfr='0', lc='2',
         islot=lambda p: f'{N_XA}+{p}'),
    dict(ik='收费单归属键', pi='收费单客户', mod='收费单模块', co='收费单公司', con='收费单挂合同', slot='收费单槽', pc='收费单项目确认日',
         dfr='收费单递延', lc='收费单利润表行', islot='收费单合同槽'),
    dict(ik='检验键', pi='检验客户', mod='2', co='0', con='0', slot='检验槽', pc='0', dfr='0', lc='5', islot='0'),
]
AP_ITEMS = [
    dict(ik='采购合同键', pi='采购合同供应商', mod='采购合同模块', co='采购合同公司', con='1', slot='采购合同槽', pc='采购合同项目确认日',
         dfr='采购合同递延', lc='采购合同成本行', islot=lambda p: f'{N_XA + N_WB}+{p}'),
    dict(ik='配件单归属键', pi='配件单供应商', mod='配件单模块', co='配件单公司', con='配件单挂合同', slot='配件单槽', pc='配件单项目确认日',
         dfr='配件单递延', lc='配件单利润表行', islot='配件单合同槽'),
    dict(ik='检验键', pi='检验供应商', mod='2', co='0', con='0', slot='检验槽', pc='0', dfr='0', lc='11', islot='0'),
]


VALID = {'销售合同键': '销售合同有效', '维保合同键': '维保合同有效', '采购合同键': '采购合同有效', '收费单键': '收费单有效',
         '配件单键': '配件单有效', '检验键': '检验有效'}


def pos(key, name):
    """where the 合同号／单号 key is in the list `name`; 0 when it is not there or that row is not valid (a row with problems does not
    take money, invoices or adjustments: they count as this party's own, the same way the 利润表 and the 资产负债表 count them)"""
    p = f'MATCH({esc(key)},{name},0)'
    v = VALID.get(name)
    if v:
        return f'IF({key}="",0,IFERROR(IF(INDEX({v},{p})=1,{p},0),0))'
    return f'IF({key}="",0,IFERROR({p},0))'


def positions(side, key):
    return [pos(key, n) for n in SIDE_KEYS[side]]


def item_attr(side, qs, attr):
    """attribute of the 账目 a 关联单号 points at, from the match positions qs (0 = not found): ik (账目键), pi (单位序),
    mod (模块序), co (公司序), con (1 = it sits on a contract), slot (项目／合同槽 for 项目损益), pc (项目确认日), dfr (1 = waits for
    the 项目确认日), lc (利润表行), islot (合同底稿 slot of the contract the money is on, for 合同对账单)"""
    items = AR_ITEMS if side == 1 else AP_ITEMS
    f = '""' if attr == 'ik' else '0'
    for p, it in reversed(list(zip(qs, items))):
        v = it[attr]
        if callable(v):
            v = v(p)
        elif not v.isdigit():
            v = f'INDEX({v},{p})'
        f = f'IF({p}>0,{v},{f})'
    return f
