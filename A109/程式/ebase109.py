"""Shared pieces of the A109 entry book (entry109*.py): message codes for the 问题提示 columns, list-sheet layout, the paste-sheet
reader (header table on the right: the row of the k-th header and the column of every field in it), and the formulas for balances
(account 原币, store 未结算 原币, supplier 应付) that several sheets use."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout109 import *
from calc109 import esc, tr, idx, rate_of, mon, numok, num, isnumtxt, datev, dtv, skey, sku_of, sku_one, rate_at, clean

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
RATE = '0.0%'
FX = '0.0000'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
USE_FMT = '"✓";"✓";""'
MONEY_Z = '#,##0.00;[Red]-#,##0.00;;@'   # 0 shows nothing (the empty rows under a paste)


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
NO_RATE = '没有汇率：【月度汇率】这个月这个币种还没填过（这行不算）'


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【基础资料】【商品】【店铺】【往来单位】加上，不然报表找不到它'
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


def sv(s):
    """store valid: found in 店铺 and that row has no red"""
    return f'AND({s}>0,INDEX(店铺有效,MAX(1,{s}))=1)'


def pv(p):
    return f'AND({p}>0,INDEX(单位有效,MAX(1,{p}))=1)'


def kv(k):
    return f'AND({k}>0,INDEX(商品有效,MAX(1,{k}))=1)'


def xs_(k): return rng(XS, XSc[k], R0, XS1)
def ck_(k): return rng(CK, CKc[k], R0, CK1)
def zd_(k): return rng(ZD, ZDc[k], R0, ZD1)
def dr_(k): return rng(DR, DRc[k], R0, DR1)
def cg_(k): return rng(CG, CGc[k], R0, CG1)
def kc_(k): return rng(KC, KCc[k], R0, KC1)
def zj_(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def qc_(k): return rng(QC, QCc[k], R0, QC1)
def fp_(k): return rng(FP, FPc[k], R0, FP1)


def acct_bal(a, d=None):
    """balance of account a (index) in its own currency: opening + 资金台帐 (own rows, and transfers in as the 对方账户) + the wallet
    changes of 平台账单 and 账单导入; up to day d when given"""
    upto = (lambda rr: f',{rr},"<="&{d}') if d else (lambda rr: '')
    return (f'N(INDEX(账户期初,{a}))+SUMIFS({zj_("net")},{zj_("acc_i")},{a}{upto(zj_("date_u"))})'
            f'+SUMIFS({zj_("pnet")},{zj_("peer_i")},{a}{upto(zj_("date_u"))})'
            f'+SUMIFS({zd_("wv")},{zd_("acc_i")},{a}{upto(zd_("date_u"))})'
            f'+SUMIFS({dr_("wchg")},{dr_("acc_i")},{a}{upto(dr_("date"))})')


def store_unset(s, d=None):
    """未结算 (应收平台款, store currency) of store s: 期初 + (净销售额 − 平台扣点) − 平台账单／账单导入的结算净额 − 资金台帐店铺回款"""
    up = (lambda rr: f',{rr},"<="&{d}') if d else (lambda rr: '')
    return (f'N(INDEX(店铺期初未结,{s}))+SUMIFS({xs_("due")},{xs_("s_i")},{s}{up(xs_("date_u"))})'
            f'-SUMIFS({zd_("snet")},{zd_("s_i")},{s}{up(zd_("date_u"))})'
            f'-SUMIFS({dr_("sn")},{dr_("st")},{s}{up(dr_("date"))})'
            f'-SUMIFS({zj_("samt")},{zj_("s_i")},{s},{zj_("eff")},{CT["店铺回款"]}{up(zj_("date_u"))})')


def party_ap(p, co=None, d=None):
    """应付 of 往来单位 p (all 主体, or 主体 co): 期初 + 采购 + 资金台帐付货款（人民币，付款是负数）"""
    up = (lambda rr: f',{rr},"<="&{d}') if d else (lambda rr: '')
    c1 = f',{qc_("co_i")},{co}' if co else ''
    c2 = f',{cg_("co_i")},{co}' if co else ''
    c3 = f',{zj_("gco_i")},{co}' if co else ''
    return (f'SUMIFS({qc_("amt")},{qc_("it")},1,{qc_("p_i")},{p},{qc_("ok")},1{c1})'
            f'+SUMIFS({cg_("amt")},{cg_("sup_i")},{p},{cg_("mi")},">0"{c2}{up(cg_("date_u"))})'
            f'+SUMIFS({zj_("cnet")},{zj_("p_i")},{p},{zj_("eff")},{CT["付货款"]}{c3}{up(zj_("date_u"))})')


# ===================================================================== paste sheets (销售出库、账单导入)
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
        return f'AND({g("is_hdr")}=0,{g("hk")}>0,{g("hk")}<={self.n_hdr},{g("tot")}=0)'

    def carry(self, key, inkey, r, date=False):
        """a value typed in the column on the right (the batch's header row or first row), used down to the next header"""
        g = lambda k: self.g(k, r)
        here = f'IF(ISNUMBER({g(inkey)}),INT({g(inkey)}),"")' if date else f'{tr(g(inkey))}'
        cond = f'ISNUMBER({g(inkey)})' if date else f'{tr(g(inkey))}<>""'
        if r == R0:
            return f'={here}'
        return f'=IF({cond},{here},IF({g("is_hdr")}=1,"",${self.C[key]}{r - 1}))'

    def first(self, r, text_key=False):
        """the first row with this key is in this row's batch: an export pasted again is left out; no key = always"""
        C, g = self.C, lambda k: self.g(k, r)
        k = g('key')
        look = esc(k) if text_key else k
        empty = f'{k}=""' if text_key else f'{k}=0'
        return (f'IF({empty},TRUE,INDEX(${C["hk"]}${R0}:${C["hk"]}${self.r1},'
                f'MATCH({look},${C["key"]}${R0}:${C["key"]}${self.r1},0))={g("hk")})')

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


def paste_sheet(ws, C, H, hspec, fields, anchors, last, miss, r1, n_hdr, spec, show, inputs, title_text, note_text, widths_, prefill=None):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, title_text, C['tip'])
    note(ws, note_text, C['tip'], height=88)
    ws.freeze_panes = 'A4'
    for c in range(1, miss):
        ws.column_dimensions[CL(c)].width = 19 if c == 1 else 12        # exports usually start with the date (and time)
    ws.column_dimensions[CL(miss)].width = 2
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{last}，连表头一起；标题、合计一起贴也可以），下一次接着往下贴')
    c3.font = F_NOTE
    for k, h in spec:
        head(ws, 3, C[k], h, helper=(k not in show and k not in inputs))
    ws.row_dimensions[3].height = 58
    for k in C:
        if k not in show and k not in inputs:
            ws.column_dimensions[C[k]].hidden = True
    widths(ws, {C[k]: w for k, w in widths_.items()})
    if prefill:
        for i, h in enumerate(prefill):
            head(ws, R0, CL(1 + i), h)
    P = Paste(ws, C, H, fields, anchors, last, miss, r1, n_hdr)
    P.header_table(hspec)
    return P


def show_cells(ws, r, C, keys, fmts):
    """visible auto columns: gray auto style instead of the helper style"""
    for k in keys:
        c = ws[f'{C[k]}{r}']
        auto(ws, r, C[k], c.value, fmts.get(k, c.number_format))
