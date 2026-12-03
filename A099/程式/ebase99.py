"""Shared pieces of the A099 entry book (entry99*.py): message codes for the 问题提示 columns, list-sheet layout, names, range helpers,
the paste-sheet reader (header table on the right: the row of the k-th header and the column of every field in it) and the
running-balance lookup of 资金台帐 (A089: only the rows above, the last 300 first)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from common import *
from layout99 import *
from calc99 import esc, tr, idx, rate_of, mon, numok, num, isnumtxt, datev, dtv, okey, clean, check_name, chooser

DATE_CN = 'yyyy"年"m"月"d"日"'
MON_CN = 'yyyy"年"m"月"'
GEN = 'General'
TEXT = '@'
NUM = '#,##0.####;[Red]-#,##0.####;0'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
MONEYZ = '#,##0.00;[Red]-#,##0.00;;@'      # 0 shows nothing (empty rows under a paste)
RATE = '0.0%'
FILL_CALC = fill('FFE2EFDA')               # light green: a formula by default, can be typed over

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
USED = set()                               # 这张表用到的提示（fit_tips 按最长的放宽「问题提示」栏）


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
    import unicodedata
    return sum(1.8 if unicodedata.east_asian_width(ch) in 'WF' else 1.0 for ch in t)


def fit_tips(ws, hdr_row=3, names=('问题提示', '提示')):
    need = max((text_width(m) for m in USED), default=0) + 2
    for c in ws[hdr_row]:
        if c.value in names:
            d = ws.column_dimensions[c.column_letter]
            d.width = max(d.width or 0, min(round(need), 90))
    USED.clear()


def is_red(msg):
    return bool(msg) and not msg.startswith('注意') and not msg.startswith('（')


def tip_rules(ws, colref, r0, r1):
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')
    ws.conditional_formatting.add(f'{colref}{r0}:{colref}{r1}', FormulaRule(formula=[f'LEFT({a},1)="（"'], font=Font(color='FF808080')))


def red_of(tipref):
    return f'AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（")'


def err_flag(tipref):
    return f'=IF({red_of(tipref)},1,0)'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'


def dv(ws, formula1, sqref, warn=False, prompt=None, error=None):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.error = error or '不在清单里：先到【基础资料】【往来单位】【员工】加上，不然报表找不到它'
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


def put(ws, r, cmap, f, hidden, fmts=None):
    fmts = fmts or {}
    for k, v in f.items():
        if k in hidden:
            helper(ws, r, cmap[k], v, fmts.get(k, INT))
        else:
            auto(ws, r, cmap[k], v, fmts.get(k))


def finish(ws, cmap, hidden, tipcol, r1, last, filt=True):
    tip_rules(ws, tipcol, R0, r1)
    for k in hidden:
        ws.column_dimensions[cmap[k]].hidden = True
    if filt:
        ws.auto_filter.ref = f'A3:{last}{r1}'


def print_to_last(ws, used, hc, last, r1, landscape=True):
    """print the header and the rows filled in so far; used = columns that mark a row in use; the last row goes in hc2.
    LOOKUP(2,1/…) not SUMPRODUCT(MAX(…)): WPS cuts the range of the second one down to one cell (#VALUE!, A013 门窗)."""
    t = ws.title
    filled = '+'.join(f'(LEN(${c}${R0}:${c}${r1})>0)' for c in used)
    helper(ws, 2, hc, f'=MAX({R0},IFERROR(LOOKUP(2,1/(({filled})>0),ROW(${used[0]}${R0}:${used[0]}${r1})),{R0}))', INT)
    ws.column_dimensions[hc].hidden = True
    ENTRY_PRINT[t] = f"'{t}'!$A$3:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"
    ws.print_title_rows = '3:3'
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def dw_(k): return rng(DW, DWc[k], R0, DW1)
def yg_(k): return rng(YG, YGc[k], R0, YG1)
def kd_(k): return rng(KD, KDc[k], R0, KD1)
def gj_(k): return rng(GJ, GJc[k], R0, GJ1)
def zj_(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def yf_(k): return rng(YF, YFc[k], R0, YF1)
def dd_(k): return rng(DD, DDc[k], R0, DD1)
def ls_(k): return rng(LS, LSc[k], R0, LS1)
def tk_(k): return rng(TK, TKc[k], R0, TK1)
def kq_(k): return rng(KQ, KQc[k], R0, KQ1)
def gz_(k): return rng(GZ, GZc[k], R0, GZ1)
def qc_(k): return rng(QC, QCc[k], R0, QC1)


def setting(k):
    return f"'{JC}'!$B${SET[k]}"


def hc(name):
    """a hidden helper cell of 基础资料"""
    return f"'{JC}'!${HC}${5 + HC_ITEMS.index(name)}"


def lookup_pos(keyname, okname, text):
    """position of a name in a master list (0 = blank, -1 = not there or that row is red)"""
    pos = f'IFERROR(MATCH({esc(text)},{keyname},0),0)'
    return f'IF({text}="",0,IF({pos}=0,-1,IF(INDEX({okname},MAX(1,{pos}))=1,{pos},-1)))'


def party_pos(text):
    """往来对象: 往来单位第 k 个 = k, 员工第 k 个 = 1000+k; 0 = blank, -1 = in neither list (or that row is red)"""
    a = f'IFERROR(MATCH({esc(text)},单位,0),0)'
    b = f'IFERROR(MATCH({esc(text)},员工,0),0)'
    return (f'IF({text}="",0,IF({a}>0,IF(INDEX(单位有效,MAX(1,{a}))=1,{a},-1),'
            f'IF({b}>0,IF(INDEX(员工有效,MAX(1,{b}))=1,{PARTY_EMP_OFF}+{b},-1),-1)))')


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


def mi_of(du):
    """月序 of a date value (0 when not a date)"""
    return f'IF(N({du})=0,0,{mon(du, "开账日")})'


# ===================================================================== paste sheets (平台订单、平台流水、平台退款)
class Paste:
    """a system export pasted at A4 (A..last), batch after batch; every row is read with the header row of its batch
    (header table on the right, hidden: the row of the k-th header and the column of every field in it)"""
    def __init__(self, ws, C, H, fields, anchors, last, miss, r1, n_hdr):
        self.ws, self.C, self.H, self.fields, self.anchors = ws, C, H, fields, anchors
        self.last, self.miss, self.r1, self.n_hdr = last, miss, r1, n_hdr

    def g(self, k, r):
        return f'${self.C[k]}{r}'

    def row(self, r):
        return f'$A{r}:${self.last}{r}'

    def pos(self, key, r):
        h = self.H['p_' + key]
        return f'INDEX(${h}${R0}:${h}${R0 + self.n_hdr - 1},MAX(1,MIN({self.g("hk", r)},{self.n_hdr})))'

    def v(self, key, r):
        return f'INDEX($A{r}:${CL(self.miss)}{r},1,{self.pos(key, r)})'

    def t(self, key, r):
        return f'TRIM({self.v(key, r)}&"")'

    def has(self, key, r):
        """the header of this batch has the field"""
        return f'({self.pos(key, r)}<>{self.miss})'

    def cnt(self, words, r):
        return '+'.join(f'COUNTIF({self.row(r)},"{w}")' for w in words)

    def base(self, r):
        a, b = self.anchors
        g = lambda k: self.g(k, r)
        return {'is_hdr': f'=IF(COUNTA({self.row(r)})=0,0,IF(AND(({self.cnt(a, r)})>0,({self.cnt(b, r)})>0),1,0))',
                'hk': f'={g("is_hdr")}' if r == R0 else f'=${self.C["hk"]}{r - 1}+{g("is_hdr")}',
                'tot': f'=IF(OR({g("is_hdr")}=1,{g("hk")}=0,COUNTA({self.row(r)})=0),0,IF(({self.cnt(TOT_WORDS, r)})>0,1,0))'}

    def data(self, r):
        g = lambda k: self.g(k, r)
        return f'AND({g("is_hdr")}=0,{g("hk")}>0,{g("hk")}<={self.n_hdr},{g("tot")}=0,COUNTA({self.row(r)})>0)'

    def carry(self, key, inkey, r):
        """a value typed in the column on the right (the batch's header row or first row), used down to the next header"""
        g = lambda k: self.g(k, r)
        here = f'{tr(g(inkey))}'
        cond = f'{tr(g(inkey))}<>""'
        if r == R0:
            return f'={here}'
        return f'=IF({cond},{here},IF({g("is_hdr")}=1,"",${self.C[key]}{r - 1}))'

    def first(self, r, strict=False):
        """the first row with this key is in this row's batch: an export pasted again is left out; no key = always.
        strict (流水号、售后单号 are unique): only the first row with the key counts, also inside one batch"""
        C, g = self.C, lambda k: self.g(k, r)
        k = g('key')
        m = f'MATCH({esc(k)},${C["key"]}${R0}:${C["key"]}${self.r1},0)'
        if strict:
            return f'IF({k}="",TRUE,{m}={r - R0 + 1})'
        return f'IF({k}="",TRUE,INDEX(${C["hk"]}${R0}:${C["hk"]}${self.r1},{m})={g("hk")})'

    def head_tips(self, r):
        g = lambda k: self.g(k, r)
        return [(f'{g("is_hdr")}=1', '（表头）'),
                (f'{g("hk")}=0', '（表头以前的行：标题等，不算）'),
                (f'{g("hk")}>{self.n_hdr}', f'贴了超过 {self.n_hdr} 次（{self.n_hdr} 个表头），这行不算：请换一本新的录入本'),
                (f'{g("tot")}=1', '（合计、小计行，不算）')]

    def header_table(self, hspec):
        ws, H, C = self.ws, self.H, self.C
        for k, h in hspec:
            head(ws, 3, H[k], h, helper=True)
        for k in range(1, self.n_hdr + 1):
            r = R0 + k - 1
            hr = f'${H["h_row"]}{r}'
            helper(ws, r, H['h_row'], f'=IFERROR(MATCH({k},${C["hk"]}${R0}:${C["hk"]}${self.r1},0),0)', INT)
            hdr = f'INDEX($A${R0}:${self.last}${self.r1},{hr},0)'
            for f, names in self.fields.items():
                chain = str(self.miss)
                for nm_ in reversed(names):
                    chain = f'IFERROR(MATCH("{nm_}",{hdr},0),{chain})'
                helper(ws, r, H['p_' + f], f'=IF({hr}=0,{self.miss},{chain})', INT)
        for k in H:
            ws.column_dimensions[H[k]].hidden = True


def paste_sheet(ws, C, H, hspec, fields, anchors, last, miss, r1, n_hdr, spec, show, inputs, title_text, note_text, widths_):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, title_text, C['tip'])
    note(ws, note_text, C['tip'], height=96)
    ws.freeze_panes = 'A4'
    for c in range(1, miss):
        ws.column_dimensions[CL(c)].width = 19 if c == 1 else 12
    ws.column_dimensions[CL(miss)].width = 2
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴后台导出的整张表（A～{last}，连表头一起），下一次接着往下贴；贴好以后在右边「店铺」栏表头那一行填店铺')
    c3.font = F_NOTE
    for k, h in spec:
        head(ws, 3, C[k], h, helper=(k not in show and k not in inputs))
    ws.row_dimensions[3].height = 58
    for k in C:
        if k not in show and k not in inputs:
            ws.column_dimensions[C[k]].hidden = True
    widths(ws, {C[k]: w for k, w in widths_.items()})
    P = Paste(ws, C, H, fields, anchors, last, miss, r1, n_hdr)
    P.header_table(hspec)
    return P


def show_cells(ws, r, C, keys, fmts):
    """visible auto columns: gray auto style instead of the helper style"""
    for k in keys:
        c = ws[f'{C[k]}{r}']
        auto(ws, r, C[k], c.value, fmts.get(k, c.number_format))


def codenum(pairs):
    """nested IF that returns the number of the first message whose condition holds (0 = none)"""
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
    return f


def tip_of(filled, err, notes):
    """the visible 问题提示: the red message (err = its number) or else the first 注意"""
    nn = codenum(notes) if notes else '0'
    return f'=IF(NOT({filled}),"",INDEX(提示,1+IF({err}>0,{err},{nn}))&"")'
