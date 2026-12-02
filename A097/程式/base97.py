"""Shared pieces of the three A097 books: formats, the defined-name registry (one registry over the three books: the merged check
copy holds all of them, so names must differ), references across books, message codes, sheet writers, formula fragments.
Book 1 = 资金台帐 (reaches book 2 as [1]), book 2 = 工程合同 (no links), book 3 = 报表本 ([1] = 资金台帐, [2] = 工程合同)."""
import re
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Side, Font, Alignment
from common import *
from layout97 import *

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
MONEYF = '#,##0.00;[Red]-#,##0.00;"-"'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
CNT = '#,##0;[Red]-#,##0;"-"'
PCTF = '0.00%;[Red]-0.00%;"-"'
RATEF = '0%'
RATE2 = '0.00%'
INTF = '0'
TEXTF = '@'
USE_FMT = '"计入";"计入";"不算"'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over

BOOK_OF = {}
for _s in FUND_SHEETS:
    BOOK_OF[_s] = 1
for _s in CON_SHEETS:
    BOOK_OF[_s] = 2
for _s in REPORT_SHEETS:
    BOOK_OF[_s] = 3

NAMES = {}          # name -> (book, ref)
PRINT = {1: {}, 2: {}, 3: {}}


def looks_like_ref(name):
    """A1 style (column A..XFD, row 1..1048576, e.g. msg1) or R1C1 style names: WPS renames them, Excel refuses them (A089)"""
    m = re.fullmatch(r'([A-Za-z]{1,3})([0-9]+)', name)
    if m:
        c = 0
        for ch in m.group(1).upper():
            c = c * 26 + ord(ch) - 64
        if c <= 16384 and 1 <= int(m.group(2)) <= 1048576:
            return True
    return bool(re.fullmatch(r'[RrCc]|[Rr][0-9]*[Cc]?[0-9]*', name))


def nm(name, ref, book):
    assert not looks_like_ref(name), ('defined name reads as a cell reference', name)
    old = NAMES.setdefault(name, (book, ref))
    assert old == (book, ref), (name, old, ref)
    low = [k for k in NAMES if k.lower() == name.lower() and k != name]
    assert not low, ('names differ only in case', name, low)
    return name


def define_names(wb, books):
    for name, (book, ref) in NAMES.items():
        if book in books:
            wb.defined_names[name] = DefinedName(name, attr_text=ref)


class Ctx:
    """which book is being built and how the other books are reached (merged=True: every sheet is local).
    book 1 reaches book 2 as [1]; book 3 reaches book 1 as [1] and book 2 as [2]."""
    def __init__(self, book, merged):
        self.book, self.merged = book, merged

    def X(self, sheet):
        b = BOOK_OF[sheet]
        if self.merged or b == self.book:
            return f"'{sheet}'!"
        if self.book == 1:
            assert b == 2, sheet
            return f"'[1]{sheet}'!"
        assert self.book == 3, (self.book, sheet)
        return f"'[{b}]{sheet}'!"

    def e(self, sheet, col_, row):
        """one cell, absolute (shared.py leaves formulas with [n] alone; LibreOffice reads them over the link)"""
        return f'{self.X(sheet)}${col_}${row}'

    def rng(self, sheet, col_, r0, r1):
        return f'{self.X(sheet)}${col_}${r0}:${col_}${r1}'


def q(sheet):
    return f"'{sheet}'!"


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


# ---------------------------------------------------------------- message codes (one registry per book)
MSGS = {1: {}, 2: {}, 3: {}}
SEV_BASE = {'bad': 1, 'note': 201, 'info': 401}


def code(book, msg):
    """number of a message: 1..199 = 红字 (the row does not count), 201..399 = 注意 (orange), 401.. = （说明） (grey)"""
    sev = 'note' if msg.startswith('注意') else ('info' if msg.startswith('（') else 'bad')
    d = MSGS[book]
    if msg not in d:
        used = [v for v in d.values() if SEV_BASE[sev] <= v < SEV_BASE[sev] + 199]
        d[msg] = SEV_BASE[sev] + len(used)
        assert d[msg] < SEV_BASE[sev] + 199
    return d[msg]


def codechain(book, pairs):
    """[(condition, message)] -> nested IF giving the first message's number (0 = no problem)"""
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(book, msg)},{f})'
    return f


def msg_table(ws, book, col_='A', col_txt='B', r0=2, name='提示'):
    """the texts by number (1..600): name = the B column range"""
    d = {v: k for k, v in MSGS[book].items()}
    for i in range(1, 601):
        r = r0 + i - 1
        ws.cell(r, CI(col_), i)
        if i in d:
            ws.cell(r, CI(col_txt), d[i])
    nm(name, loc(ws.title, col_txt, r0, r0 + 599), book)


def tip_text(coderef, name='提示'):
    return f'=IF({coderef}=0,"",INDEX({name},{coderef})&"")'


def tip_rules(ws, colref, r0, r1):
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')
    ws.conditional_formatting.add(f'{colref}{r0}:{colref}{r1}',
                                  FormulaRule(formula=[f'LEFT({a},1)="（"'], font=Font(color='FF808080')))


def bad_code(c):
    return f'AND({c}>=1,{c}<200)'


# ---------------------------------------------------------------- formula fragments
def tr(x):
    return f'TRIM({x}&"")'


def esc(x):
    """a text used as MATCH / COUNTIF criterion: * ? ~ are wildcards there"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def num(x):
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({tr(x)},",",""),"¥","")),0))'


def datev(x):
    """a date typed as a date or as text (2026-11-01、2026/11/1、2026-11-01 19:40:08、2026年11月1日) -> serial, 0 when not a date"""
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({tr(x)},"年","-"),"月","-"),"日",""),"/","-")'
    return (f'IF(ISNUMBER({x}),IF(AND({x}>=36526,{x}<73051),INT({x}),0),IFERROR(INT(DATEVALUE(IFERROR(LEFT({s},FIND(" ",{s})-1),{s}))),0))')


def mo_of(d, y0):
    """月序 of a date serial d (0 stays 0)"""
    return f'IF({d}=0,0,(YEAR({d})-{y0})*12+MONTH({d}))'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


def idx_of(x, rng_, missing='-1'):
    """position of the text x in rng_ (0 when blank, `missing` when not there); x has no wildcards (the lists check that)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({tr(x)},{rng_},0),{missing}))'


# ---------------------------------------------------------------- sheet writers
def dv(ws, formula1, sqref, warn=False, prompt=None, err=None):
    """drop-down: formula1 = 'a,b,c' (fixed list) or '=Name'. warn=True lets a name that is not in the list through"""
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.errorTitle = '不在清单里'
        d.error = err or '不在清单里（可以照样填；报表会把它列在问题里）'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def calc_cell(ws, r, c, f, fmt):
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
    cell.number_format = fmt
    return cell


def table(ws, prefix, keys, n, rowfn, book, fmts=None, text_keys=(), title_text=None, r0=D0, name_cols=True, c0=1):
    """a hidden calculation table: keys = column keys in order (from column c0), n rows from r0; rowfn(i, rr, c) returns
    {key: formula or value} for row i (1-based), c(key) gives the cell address of that key in the same row.
    Defines names prefix_key for every column (in `book`). Returns {key: column letter}."""
    C = {k: CL(c0 + j) for j, k in enumerate(keys)}
    fmts = fmts or {}
    if title_text:
        ws.cell(1, c0, title_text).font = F_SECTION
    for k in keys:
        head(ws, r0 - 1, C[k], k, helper=True)
    for i in range(1, n + 1):
        rr = r0 + i - 1
        c = lambda k, _rr=rr: f'{C[k]}{_rr}'
        f = rowfn(i, rr, c)
        for k, v in f.items():
            cell = ws.cell(rr, CI(C[k]), v)
            cell.number_format = fmts.get(k, GEN if k in text_keys else '#,##0.####')
    if name_cols:
        for k in keys:
            nm(f'{prefix}_{k}', loc(ws.title, C[k], r0, r0 + n - 1), book)
    return C


def hidden_names(ws, items, col_label, col_value, book, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}", book)


def date_widths(ws, rows=(R0, JR0)):
    for r in rows:
        for c in ws[r]:
            f = c.number_format or ''
            need = 19 if ('h' in f and ('yy' in f or '年' in f)) else (16 if '年' in f and '日' in f else (12 if '年' in f else 0))
            if need:
                L = CL(c.column)
                cur = ws.column_dimensions[L].width or 0
                if cur < need:
                    ws.column_dimensions[L].width = need


def unborder(ws, cols, r0, r1):
    for r in range(r0, r1 + 1):
        for c_ in cols:
            ws[f'{c_}{r}'].border = Border()


def lined(ws, rng_, cond):
    """thin borders on a list block only where the row is in use (cond: formula on the first cell of the row)"""
    s = Side(style='thin', color='FFBFBFBF')
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[cond], border=Border(left=s, right=s, top=s, bottom=s)))


def link(ws, r, col_, sheet, text, cell='A1'):
    c = ws.cell(r, CI(col_) if isinstance(col_, str) else col_, text)
    c.hyperlink = f"#'{sheet}'!{cell}"
    c.font = F_LINK
    return c


def cf_rule(ws, sqref, formula, fill_=None, font_=None):
    ws.conditional_formatting.add(sqref, FormulaRule(formula=[formula], fill=fill_, font=font_))


def list_head(ws, spec, cmap, hidden, title_text, note_text, widths_, tab, note_h=56, hdr_h=44, freeze='A4'):
    """title row 1, note row 2, header row 3 of an input list sheet; returns the last visible column"""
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


def put(ws, r, cmap, f, hidden, fmts=None):
    fmts = fmts or {}
    for k, v in f.items():
        if k in hidden:
            helper(ws, r, cmap[k], v, fmts.get(k, INTF))
        else:
            auto(ws, r, cmap[k], v, fmts.get(k))


def finish(ws, cmap, hidden, r1, last, tipcol=None, book=None, used=None):
    """hide the helper columns, filter on the header; book given: print row 1 to the last row typed in (used = the columns that
    mark a row in use, default the first three columns typed in)"""
    if tipcol:
        tip_rules(ws, tipcol, R0, r1)
    for k in hidden:
        ws.column_dimensions[cmap[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{r1}'
    if book:
        if not used:
            used = [cmap[k] for k in cmap if k not in hidden and ws[f'{cmap[k]}{r1}'].value is None][:3]
        print_to_last(ws, book, last, R0, r1, used)


def page(ws, fit_w=1, portrait=False, rows=None, cols=None):
    """A4, fit_w pages wide and as many pages tall as needed; rows / cols = printed again on every page"""
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = fit_w
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    if rows:
        ws.print_title_rows = rows
    if cols:
        ws.print_title_cols = cols


def pages(wb):
    """every visible sheet without a page setup yet: A4 landscape, one page wide"""
    for ws in wb.worksheets:
        if ws.sheet_state == 'visible' and not ws.sheet_properties.pageSetUpPr.fitToPage:
            page(ws)


def print_to_last(ws, book, last, r0, r1, used, head_row=3, titles=True):
    """input sheet: print row 1 to the last row with something typed in the used columns (that row number is in a hidden cell,
    row 2, right of everything). LOOKUP(2,1/…): WPS cuts SUMPRODUCT(MAX(…)) ranges (A013门窗)."""
    t = ws.title
    hc = CL(ws.max_column + 2)
    filled = '+'.join(f'(LEN(${c}${r0}:${c}${r1})>0)' for c in used)
    helper(ws, 2, hc, f'=MAX({head_row},IFERROR(LOOKUP(2,1/(({filled})>0),ROW(${used[0]}${r0}:${used[0]}${r1})),{head_row}))', INTF)
    ws.column_dimensions[hc].hidden = True
    PRINT[book][t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"
    page(ws, rows=f'{head_row}:{head_row}' if titles else None)


def print_list(ws, book, last, pos, r0, r1):
    """report list (rows r0..r1, pos = the hidden column with each row's position, 0 = empty): print row 1 to the last listed row"""
    t = ws.title
    helper(ws, 2, pos, f'={r0 - 1}+COUNTIF(${pos}${r0}:${pos}${r1},">0")', INTF)
    PRINT[book][t] = f"'{t}'!$A$1:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${pos}$2)"


def wrap_note(ws, row=3):
    """a note in A{row} longer than the printed width (the title row's merge): merge it across and wrap it, so paper shows all"""
    c = ws.cell(row, 1)
    if not isinstance(c.value, str) or c.value.startswith('='):
        return
    m = next((g for g in ws.merged_cells.ranges if g.min_row == 1 and g.min_col == 1), None)
    if m is None or any(g.min_row <= row <= g.max_row for g in ws.merged_cells.ranges):
        return
    lastc = m.max_col
    if any(ws.cell(row, j).value is not None for j in range(2, lastc + 1)):
        return
    avail = sum((ws.column_dimensions[CL(j)].width or 8.43) for j in range(1, lastc + 1) if not ws.column_dimensions[CL(j)].hidden)
    size = c.font.sz or 11
    units = sum(2.0 if ord(ch) > 0x2E80 else 1.0 for ch in c.value) * size / 11
    if units <= avail * 0.95:
        return
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=lastc)
    c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[row].height = (int(units / (avail * 0.95)) + 1) * size * 1.45 + 4


def last_row_formula(sheet, cols, r0, r1):
    """row number of the last row with something in any of cols (LOOKUP(2,1/…): WPS cuts SUMPRODUCT(MAX(…)) ranges, A013门窗)"""
    cond = '+'.join(f'(LEN(\'{sheet}\'!${c}${r0}:${c}${r1})>0)' for c in cols)
    return f'IFERROR(LOOKUP(2,1/(({cond})>0),ROW(\'{sheet}\'!${cols[0]}${r0}:${cols[0]}${r1})),{r0})'
