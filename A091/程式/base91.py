"""Shared pieces of the three A091 books: formats, defined names (one registry over the three books: the merged check copy holds
all of them, so names must differ), references across books ('[1]表'! / '[2]表'! in the linked books, '表'! in the merged copy),
input-table and hidden-table writers, and formula fragments."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Side
from common import *
from layout91 import *

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
MONEYF = '#,##0.00;[Red]-#,##0.00;"-"'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
PRICEF = '#,##0.00;[Red]-#,##0.00;"-"'
QTYF = '#,##0.00;[Red]-#,##0.00;"-"'
QTYIN = '#,##0.00##;[Red]-#,##0.00##;0'
CNT = '#,##0;[Red]-#,##0;"-"'
PCTF = '0.00%;[Red]-0.00%;"-"'
RATEF = '0.0%'
INTF = '0'
TEXTF = '@'

BOOK_OF = {}
for _s in JXC_SHEETS:
    BOOK_OF[_s] = 1
for _s in ZJB_SHEETS:
    BOOK_OF[_s] = 2
for _s in REPORT_SHEETS:
    BOOK_OF[_s] = 3

NAMES = {}          # name -> (book, ref)
PRINT = {1: {}, 2: {}, 3: {}}


def nm(name, ref, book):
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
    """which book is being built and how the other books are reached:
    merged=True: every sheet is local; else book 2 reaches book 1 as [1], book 3 reaches book 1 as [1] and book 2 as [2]."""
    def __init__(self, book, merged):
        self.book, self.merged = book, merged

    def X(self, sheet):
        b = BOOK_OF[sheet]
        if self.merged or b == self.book:
            return f"'{sheet}'!"
        idx = 1 if b == 1 else 2
        assert self.book > b, (self.book, sheet)
        return f"'[{idx}]{sheet}'!"

    def e(self, sheet, col_, row):
        """one cell, absolute (shared.py leaves formulas with [n] alone; LibreOffice reads them over the link)"""
        return f'{self.X(sheet)}${col_}${row}'

    def rng(self, sheet, col_, r0, r1):
        return f'{self.X(sheet)}${col_}${r0}:${col_}${r1}'

    def local(self, sheet):
        return self.merged or BOOK_OF[sheet] == self.book


def q(sheet):
    return f"'{sheet}'!"


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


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
    return (f'IF(ISNUMBER({x}),IF({x}>=36526,INT({x}),0),IFERROR(INT(DATEVALUE(IFERROR(LEFT({s},FIND(" ",{s})-1),{s}))),0))')


def isdate(x):
    return f'AND(ISNUMBER({x}),{x}>=36526,{x}<73051)'


def idx_of(x, rng_):
    """position of the text x in the list rng_ (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{rng_},0),0))'


def codechain(pairs, last='0'):
    """[(condition, code)] -> nested IF giving the first code whose condition holds"""
    f = last
    for cond, code in reversed(pairs):
        f = f'IF({cond},{code},{f})'
    return f


def code_text(codevar, codes):
    """problem code -> text (CHOOSE over the codes in order)"""
    f = '""'
    for k, t in sorted(codes.items(), key=lambda kv: -kv[0] if kv[0] > 0 else 999):
        f = f'IF({codevar}={k},"{t}",{f})'
    return f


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
        d.error = err or '不在清单里：先到基础资料、供应商、往来单位加上，不然报表找不到它（问题清单会列出来）'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, r1, title_text, note_text, widths_, tab, fmts=None, note_h=56, hdr_h=44, freeze='A4',
               auto_keys=(), fill_rows=True):
    """a plain input table: title row 1, note row 2, header row 3, input cells R0..r1 (auto_keys: grey worked-out columns)"""
    ws.sheet_properties.tabColor = tab
    last = cmap[spec[-1][0]]
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    ws.freeze_panes = freeze
    for k, h in spec:
        c = head(ws, 3, cmap[k], h)
        if k in auto_keys:
            c.fill = FILL_HELPER
            c.font = Font(name=FONT, size=10, bold=True, color='FF404040')
    ws.row_dimensions[3].height = hdr_h
    widths(ws, {cmap[k]: w for k, w in widths_.items()})
    fmts = fmts or {}
    if fill_rows:
        for k, _h in spec:
            if k in auto_keys:
                continue
            f = fmts.get(k)
            for r in range(R0, r1 + 1):
                inp(ws, r, cmap[k], None, f)
    ws.auto_filter.ref = f'A3:{last}{r1}'
    return last


def put_rows(ws, cmap, rows, r0=R0, fmts=None):
    """write values (dicts keyed like the spec) from row r0 down"""
    fmts = fmts or {}
    for i, row in enumerate(rows):
        r = r0 + i
        for k, v in row.items():
            if k in cmap and v is not None and v != '':
                c = ws[f'{cmap[k]}{r}']
                c.value = v
                if k in fmts:
                    c.number_format = fmts[k]


def table(ws, prefix, keys, n, rowfn, book, fmts=None, text_keys=(), title_text=None, r0=D0, name_cols=True, c0=1):
    """write a hidden calculation table: keys = column keys in order (from column c0), n rows from r0; rowfn(i, rr, c) returns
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
    """columns whose cells (in the first data rows) carry a 年月日 date format get at least 16 wide, date-times 19
    (narrower ones show ### once a date is typed)"""
    for r in rows:
        for c in ws[r]:
            f = c.number_format or ''
            need = 19 if ('h' in f and ('yy' in f or '年' in f)) else (16 if '年' in f else 0)
            if need:
                L_ = CL(c.column)
                cur = ws.column_dimensions[L_].width or 0
                if cur < need:
                    ws.column_dimensions[L_].width = need


def unborder(ws, cols, r0, r1):
    """no static borders on rows r0..r1 of the columns cols (a list block whose rows in use get borders from `lined`)"""
    for r in range(r0, r1 + 1):
        for c_ in cols:
            ws[f'{c_}{r}'].border = Border()


def lined(ws, rng_, cond):
    """thin borders on a list block only where the row is in use (cond: formula on the first cell of the row)"""
    s = Side(style='thin', color='FFBFBFBF')
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[cond], border=Border(left=s, right=s, top=s, bottom=s)))


def link(ws, r, col_, sheet, text):
    c = ws.cell(r, CI(col_) if isinstance(col_, str) else col_, text)
    c.hyperlink = f"#'{sheet}'!A1"
    c.font = F_LINK
    return c


def selector(ws, cell, label_cell, label, fmt=None, name=None, book=1, value=None):
    plain(ws, int(label_cell[1:]), label_cell[0], label)
    c = inp(ws, int(cell[1:]), cell[0], value, fmt)
    if name:
        nm(name, f"'{ws.title}'!${cell[0]}${cell[1:]}", book)
    return c


def heads_at(ws, row, cols_texts, height=32):
    for col_, t in cols_texts:
        head(ws, row, col_, t)
    ws.row_dimensions[row].height = height


def cf_rule(ws, sqref, formula, fill_=None, font_=None):
    ws.conditional_formatting.add(sqref, FormulaRule(formula=[formula], fill=fill_, font=font_))


def cn_int(n):
    """人民币大写 of the integer n (1 ≤ n < 1E12) — reportwl.cn_int: digit by digit with units, zeros merged (WPS, Excel and
    LibreOffice give the same text; TEXT(…,"[DBNum2]") is written without units by WPS / Excel)"""
    T = '" 壹贰叁肆伍陆柒捌玖"'
    dig = lambda k: f'MID({T},INT(MOD({n},{10 ** (13 - k)})/{10 ** (12 - k)})+1,1)'
    unit = {1: '"仟"', 2: '"佰"', 3: '"拾"', 4: f'IF({n}>=100000000,"亿","")', 5: '"仟"', 6: '"佰"', 7: '"拾"',
            8: f'IF(MOD(INT({n}/10000),10000)>0,"万","")', 9: '"仟"', 10: '"佰"', 11: '"拾"'}
    raw = '&'.join(dig(k) + ('&' + unit[k] if k in unit else '') for k in range(1, 13))
    s1 = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({raw}," 仟"," ")," 佰"," ")," 拾"," ")'
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({s1})," 亿","亿")," 万","万")," ","零")'


def cn_upper(x):
    """人民币大写 of ABS(x): 捌万肆仟壹佰玖拾玖元伍角整 (reportwl.upper)"""
    c = f'ROUND(ABS({x})*100,0)'
    yuan, jiao, fen = f'INT({c}/100)', f'INT(MOD({c},100)/10)', f'MOD({c},10)'
    D = lambda v: f'MID("零壹贰叁肆伍陆柒捌玖",{v}+1,1)'
    return (f'IF({c}=0,"零元整",IF({x}<0,"负","")&IF({yuan}>0,{cn_int(yuan)}&"元","")&IF(MOD({c},100)=0,"整",'
            f'IF({jiao}>0,{D(jiao)}&"角",IF({yuan}>0,"零",""))&IF({fen}>0,{D(fen)}&"分","整")))')
