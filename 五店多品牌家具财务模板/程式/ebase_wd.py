"""Shared pieces of the entry book: message codes for the 问题提示 columns (the text sits in the hidden 提示文字 sheet, the big sheets
only keep a number), list-sheet layout, the "previous row of the same key" lookup (running balances stay quick: each row only looks
back through a window of WIN rows, the whole column only when the key is not in the window), print areas, names, and (b) the
import sheets: a system export pasted at A4, read with the header row of its batch (fields found by the names in 导入字段对照)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout_wd import *
from calc_wd import esc, tr, mon, numok, skey, check_name, clean

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
TEXT = '@'
RATE = '0.0%'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
MONEY_Z = '#,##0.00;[Red]-#,##0.00;;@'   # 0 shows nothing (the empty rows)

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
        d.error = '不在清单里：先到【基础资料】【往来单位】加上，不然报表找不到它'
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


def counts(ws, tipcol, errcol, r0, r1):
    """row 1 of the hidden 红字 column: how many rows have a red message; row 2: how many have a 注意 (首页 of the report book)"""
    helper(ws, 1, errcol, f'=SUM(${errcol}${r0}:${errcol}${r1})', INT)
    helper(ws, 2, errcol, f'=COUNTIF(${tipcol}${r0}:${tipcol}${r1},"注意*")', INT)


def finish(ws, t, tipkey='tip', err=True):
    if err and 'err' in t.hid:
        for r in range(t.r0, t.r1 + 1):
            helper(ws, r, t.c['err'], '=' + red_of(f'{t.c[tipkey]}{r}'), INT)
    if 'err' in t.hid:
        counts(ws, t.c[tipkey], t.c['err'], t.r0, t.r1)
    tip_rules(ws, t.c[tipkey], t.r0, t.r1)
    for k in t.hid:
        ws.column_dimensions[t.c[k]].hidden = True
    if t.gapcol:
        ws.column_dimensions[t.gapcol].width = 2
    ws.auto_filter.ref = f'A3:{t.last}{t.r1}'


def print_to_last(ws, t, used, hc_row=2):
    """print the header and the rows filled in so far; used = keys that mark a row in use; the last row goes in a helper cell.
    LOOKUP(2,1/…) not SUMPRODUCT(MAX(…)): WPS cuts the range of the second one down to one cell (#VALUE!, A013 门窗)."""
    hc = t.c[t.hid[0]]
    filled = '+'.join(f'(LEN(${t.c[k]}${t.r0}:${t.c[k]}${t.r1})>0)' for k in used)
    first = t.c[used[0]]
    helper(ws, hc_row, hc, f'=MAX({t.r0},IFERROR(LOOKUP(2,1/(({filled})>0),ROW(${first}${t.r0}:${first}${t.r1})),{t.r0}))', INT)
    s = t.sheet
    ENTRY_PRINT[s] = f"'{s}'!$A$3:INDEX('{s}'!${t.last}$1:${t.last}${t.r1},'{s}'!${hc}${hc_row})"
    landscape_print(ws)
    ws.print_title_rows = '3:3'


def landscape_print(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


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


def head_w(text, minimum=10):
    """a column wide enough for its header on two lines (CJK text)"""
    return max(minimum, 2 * ((text_width(text) // 2 + 1) // 2) + 2)


# ---------------------------------------------------------------- b: import sheets
class Paste:
    """a system export pasted at A4 (A..AD), batch after batch; every row is read with the header row of its batch (header table
    on the right, hidden: the row of the k-th header and the column of every field in it). A field is found by the name typed in
    导入字段对照 (实际字段名) when there is one, else by the example names (示例字段名, first found wins)."""
    def __init__(self, ws, sheet, C, H, r1):
        self.ws, self.sheet, self.C, self.H, self.r1 = ws, sheet, C, H, r1
        spec = IMP[sheet]
        self.fields = {k: (zh, need, names) for k, zh, need, names, _ in spec['fields']}
        self.anchors = spec['anchors']
        self.miss = PASTE_MISS
        self.last = PASTE_LAST

    def g(self, k, r):
        return f'${self.C[k]}{r}'

    def row(self, r):
        return f'$A{r}:${self.last}{r}'

    def pos(self, key, r):
        h = self.H['p_' + key]
        return f'INDEX(${h}${R0}:${h}${R0 + N_HDR - 1},MAX(1,MIN({self.g("hk", r)},{N_HDR})))'

    def v(self, key, r):
        return f'INDEX($A{r}:${CL(self.miss)}{r},1,{self.pos(key, r)})'

    def t(self, key, r):
        return f'TRIM({self.v(key, r)}&"")'

    def has(self, key, r):
        """the header of this batch has the field"""
        return f'({self.pos(key, r)}<>{self.miss})'

    def actual(self, key):
        """the 实际字段名 cell of a field in 导入字段对照"""
        return f"'{DZ}'!$E${DZ_ROW[(self.sheet, key)]}"

    def name_count(self, key, r):
        """how many cells of row r carry the field's header name"""
        a = self.actual(key)
        ex = '+'.join(f'COUNTIF({self.row(r)},"{nm_}")' for nm_ in self.fields[key][2])
        return f'IF({tr(a)}<>"",COUNTIF({self.row(r)},{esc(tr(a))}),{ex})'

    def base(self, r):
        g = lambda k: self.g(k, r)
        groups = ['(' + '+'.join(self.name_count(k, r) for k in grp) + ')>0' for grp in self.anchors]
        return {'is_hdr': f'=IF(COUNTA({self.row(r)})=0,0,IF(AND({",".join(groups)}),1,0))',
                'hk': f'={g("is_hdr")}' if r == R0 else f'=${self.C["hk"]}{r - 1}+{g("is_hdr")}',
                'tot': f'=IF(OR({g("is_hdr")}=1,{g("hk")}=0,COUNTA({self.row(r)})=0),0,'
                       f'IF(({"+".join(f"COUNTIF({self.row(r)},{chr(34)}{w}{chr(34)})" for w in TOT_WORDS)})>0,1,0))'}

    def data(self, r):
        """a data row: under a header, not a 合计 row, at least two cells (a title or a note between two exports is one cell)"""
        g = lambda k: self.g(k, r)
        return f'AND({g("is_hdr")}=0,{g("hk")}>0,{g("hk")}<={N_HDR},{g("tot")}=0,COUNTA({self.row(r)})>1)'

    def carry(self, key, inkey, r, date=False):
        """a value typed in the column on the right (the batch's header row or first row), used down to the next header"""
        g = lambda k: self.g(k, r)
        here = f'IF(ISNUMBER({g(inkey)}),INT({g(inkey)}),"")' if date else f'{tr(g(inkey))}'
        cond = f'ISNUMBER({g(inkey)})' if date else f'{tr(g(inkey))}<>""'
        if r == R0:
            return f'={here}'
        return f'=IF({cond},{here},IF({g("is_hdr")}=1,"",${self.C[key]}{r - 1}))'

    def first(self, r):
        """the first row with this key is in this row's batch: an export pasted again is left out; no key = always"""
        C, g = self.C, lambda k: self.g(k, r)
        k = g('key')
        return (f'IF({k}="",TRUE,INDEX(${C["hk"]}${R0}:${C["hk"]}{r},'
                f'MATCH({esc(k)},${C["key"]}${R0}:${C["key"]}{r},0))={g("hk")})')

    def head_tips(self, r):
        g = lambda k: self.g(k, r)
        return [(f'{g("is_hdr")}=1', '（表头）'),
                (f'{g("hk")}=0', '（表头以前的行：标题等，不算）'),
                (f'{g("hk")}>{N_HDR}', f'贴了超过 {N_HDR} 次（{N_HDR} 个表头），这行不算：请换一本新的录入本'),
                (f'{g("tot")}=1', '（合计、小计行，不算）'),
                (f'COUNTA({self.row(r)})=1', '（只有一格：标题、说明行，不算）')]

    def header_table(self):
        ws, H, C = self.ws, self.H, self.C
        head(ws, 3, H['h_row'], '第几个表头在哪一行', helper=True)
        for k in self.fields:
            head(ws, 3, H['p_' + k], f'「{self.fields[k][0]}」在第几栏', helper=True)
        for k in range(1, N_HDR + 1):
            r = R0 + k - 1
            hr = f'${H["h_row"]}{r}'
            helper(ws, r, H['h_row'], f'=IFERROR(MATCH({k},${C["hk"]}${R0}:${C["hk"]}${self.r1},0),0)', INT)
            hdr = f'INDEX($A${R0}:${self.last}${self.r1},{hr},0)'
            for f in self.fields:
                chain = str(self.miss)
                for nm_ in reversed(self.fields[f][2]):
                    chain = f'IFERROR(MATCH("{nm_}",{hdr},0),{chain})'
                a = self.actual(f)
                look = f'IF({tr(a)}<>"",IFERROR(MATCH({esc(tr(a))},{hdr},0),{self.miss}),{chain})'
                helper(ws, r, H['p_' + f], f'=IF({hr}=0,{self.miss},{look})', INT)
        for k in H:
            ws.column_dimensions[H[k]].hidden = True


DZ_ROW = {}                 # (sheet, field) -> row of the field in 导入字段对照 (filled by entry_imp.build_dz)


def _dz_rows():
    r = 4
    for s in IMP_SHEETS:
        r += 2                       # the block's title row, then its header row
        for k, *_ in IMP[s]['fields']:
            DZ_ROW[(s, k)] = r
            r += 1
        r += 1                       # a blank row between the blocks
    return r


DZ_LAST = _dz_rows() if B else 0


# ---------------------------------------------------------------- lookups in 基础资料 / 往来单位 (position in the block, 0 blank, −1 not there)
def shop_of(x):
    t = tr(x)
    if A:
        return f'IF({t}="",0,IFERROR(MATCH({esc(t)},店铺键,0),-1))'
    return (f'IF({t}="",0,IFERROR(MATCH({esc(t)},店铺键,0),IFERROR(MATCH({esc(t)},店铺别名1,0),'
            f'IFERROR(MATCH({esc(t)},店铺别名2,0),-1))))')


def brand_raw(x):
    """brand position by name (b: or one of its two 系统名称); 0 blank, −1 not there"""
    t = tr(x)
    if A:
        return f'IF({t}="",0,IFERROR(MATCH({esc(t)},品牌键,0),-1))'
    return (f'IF({t}="",0,IFERROR(MATCH({esc(t)},品牌键,0),IFERROR(MATCH({esc(t)},品牌别名1,0),'
            f'IFERROR(MATCH({esc(t)},品牌别名2,0),-1))))')


def acc_of(x):
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},账户键,0),-1))'


def cat_of(x):
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},类别键,0),-1))'


def unit_of(x, alias=False):
    t = tr(x)
    if alias and B:
        return f'IF({t}="",0,IFERROR(MATCH({esc(t)},单位键,0),IFERROR(MATCH({esc(t)},单位系统名,0),-1)))'
    return f'IF({t}="",0,IFERROR(MATCH({esc(t)},单位键,0),-1))'


def order_of(x):
    """订单序 of the order number typed in x: 0 blank, −1 not found (a: 销售订单; b: 导入-订单, then 订单补充)"""
    k = esc(skey(x))
    if A:
        return f'IF({tr(x)}="",0,IFERROR(INDEX(订单序号,MATCH({k},订单号键,0)),-1))'
    return (f'IF({tr(x)}="",0,IFERROR(INDEX(导出订单序,MATCH({k},导出订单键,0)),'
            f'IFERROR(INDEX(补充订单序,MATCH({k},补充订单键,0)),-1)))')


def catname(t_code):
    """the first 收支类别 of a type (the defaults keep working when a category is renamed)"""
    return f'IFERROR(INDEX(类别名单,MATCH({t_code},类别类型码,0))&"","")'
