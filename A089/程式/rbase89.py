"""Shared pieces of the A089 report book (第四版): sheet names, defined names, references into the entry book, the 首页 selectors
(年 B4 / 月 D4 / 起始 F4 / 截止 H4 / 利润期间 B5), the mirrors and the hidden table writer.

The report book reads the entry book only through mirrors: a hidden sheet with one row per entry row, read by position
INDEX(src_<第几张表>_<栏>, ROW()+偏移) (rows inserted or deleted in the entry book never shift the report), only when the row's
有内容 flag is 1. Every mirror ends with a ▲ row; the names of a mirror's columns include it (insert copied rows above it to make the
mirror longer). All sums run on the report book's own mirrors and tables."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.styles import Alignment, Border, Font
from openpyxl.formatting.rule import FormulaRule
from common import *
from layout89 import *
from calc89 import *

# visible report sheets (her 12-20 names, the five she does not want any more left out; 业务员工资 → 业务员高开)
HOME, PLS, ZK, CB, KLR, YSH, YFH, KXS, GJX, YWG, SJJ, RSM = (
    '首页', '利润分析表', '资产负债表', '产品利润分析', '客户利润分析表', '应收汇总', '应付汇总', '客户销售', '供应商进货', '业务员高开',
    '数据检查', '报表使用说明')
VISIBLE = [HOME, PLS, ZK, CB, KLR, YSH, YFH, KXS, GJX, YWG, RSM, SJJ]
SHOWN_HIDDEN = [SJJ]          # she hid 数据检查 (首页 counts the problems; unhide it to see the lines)
LB = '列表'
MIRROR = {XS: '销售镜像', GJ: '采购镜像', ZJ: '资金镜像', HB: '红包镜像', GZ: '工资镜像', TZ: '调整镜像'}
PREFIX = {XS: 'xm', GJ: 'gm', ZJ: 'zm', HB: 'hm', GZ: 'wm', TZ: 'tm'}
KD, SD, MD, QD, WD, HZ = '库存底稿', '商业底稿', '月度底稿', '期初底稿', '往来底稿', '汇总底稿'
HIDDEN = [LB, QD] + [MIRROR[s] for s in LIGHT] + [KD, SD, MD, WD, HZ]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)

GEN = 'General'
DATE_CN = 'yyyy"年"m"月"d"日"'
MONEYF = '#,##0.00;[Red]-#,##0.00;"-"'
MONEYB = '#,##0.00;[Red]-#,##0.00;;@'
QTYF = '#,##0.##;[Red]-#,##0.##;"-"'
PCTF = '0.00%;[Red]-0.00%;"-"'
CNT = '#,##0;[Red]-#,##0;"-"'
SENT = '▲ 到这里为止（要加长：选中上面一行复制，在这一行插入复制的单元格）'
YI0 = 2000            # 年月序 = (年－2000)×12＋月

NAMES = {}
PRINT = {}
ROWS = {}


def nm(name, ref):
    check_name(name)
    old = NAMES.setdefault(name, ref)
    assert old == ref, (name, old, ref)
    low = [k for k in NAMES if k.lower() == name.lower() and k != name]
    assert not low, ('names differ only in case', name, low)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """references into the entry book ('[1]表'! in the linked book, '表'! in the merged check copy)"""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def src(self, sheet, col_):
        """the defined name of a column of an entry sheet, rows 1 .. SRC_N (a light sheet) or its last row (a register), read
        by position"""
        name = f'src_{SHEET_NO[sheet]}_{col_}'
        nm(name, f"{self.X(sheet)}${col_}$1:${col_}${SRC_N if sheet in LIGHT else SRC_LAST[sheet]}")
        return name


M = {}               # (prefix, key) -> column letter
MROWS = {}           # prefix -> (first data row, last data row, sentinel row)


def mname(prefix, key):
    return f'{prefix}_{key}'


class Mirror:
    """a mirror (or any hidden table read by position): header row 1, rows 2..cap+1 data, cap+2 the ▲ row (mirrors only).
    sheet: the entry sheet (None = a plain table); off: entry row = mirror row + off"""
    def __init__(self, ws, r, sheet, prefix, cap, off=None, sentinel=True, c0=1):
        self.ws, self.r, self.sheet, self.prefix, self.cap = ws, r, sheet, prefix, cap
        self.r1 = cap + 1
        self.rs = cap + 2 if sentinel else cap + 1
        self.col = c0
        self.off = off
        MROWS[prefix] = (2, self.r1, self.rs)
        ws.sheet_state = 'hidden'
        if sentinel:
            ws.cell(self.rs, c0, SENT).font = F_WARN

    def _new(self, key, header=None):
        L_ = CL(self.col)
        head(self.ws, 1, L_, header or f'{self.prefix}_{key}', helper=True)
        M[(self.prefix, key)] = L_
        nm(mname(self.prefix, key), loc(self.ws.title, L_, 2, self.rs))
        self.col += 1
        return L_

    def read(self, cols, flag_col):
        """cols: [(key, entry column)]; keys ending '$' are text. The first column is the 有内容 flag (flag_col).
        The cell under the ▲ row is 1 when the first entry row the mirror does not read has data (the mirror is too short).
        Two rows under ▲: the entry's last row with content (its print cell, row 1 of the flag column): rows below it are not
        looked up at all (each lookup in another file is slow in LibreOffice)."""
        F = self._new('has')
        self.F = F
        name = self.r.src(self.sheet, flag_col)
        last = f'${F}${self.rs + 2}'
        lc = self.ws.cell(self.rs + 2, CI(F), f'=N(INDEX({name},1))')
        lc.font = F_HELPER
        lastn = f'{self.prefix}_lastrow'
        nm(lastn, f"'{self.ws.title}'!{last}")
        # by its name, not by the cell address: rows copied and inserted above ▲ (使用说明: making the mirror longer) keep pointing
        # at it (a pasted $F$n would point at a new row, ops89 ⑤)
        for x in range(2, self.r1 + 1):
            self.ws.cell(x, CI(F), f'=IF(ROW()+{self.off}>{lastn},0,N(INDEX({name},ROW()+{self.off})))')
        ov = self.ws.cell(self.rs + 1, CI(F), f'=N(INDEX({name},ROW()-1+{self.off}))')
        ov.font = F_WARN
        nm(f'{self.prefix}_over', f"'{self.ws.title}'!${F}${self.rs + 1}")
        self.read_more(cols)

    def read_more(self, cols, cond=None):
        """more entry columns of the rows with content; cond(x): a formula of row x, the lookup is made only when it holds (else 0)"""
        F = self.F
        for key, ecol in cols:
            txt = key.endswith('$')
            k = key.rstrip('$')
            L_ = self._new(k)
            name = self.r.src(self.sheet, ecol)
            for x in range(2, self.r1 + 1):
                look = f'INDEX({name},ROW()+{self.off})&""' if txt else f'N(INDEX({name},ROW()+{self.off}))'
                if cond:
                    look = f'IF({cond(x)},{look},{chr(34) * 2 if txt else 0})'
                self.ws.cell(x, CI(L_), f'=IF(${F}{x}=0,{chr(34) * 2 if txt else 0},{look})')

    def local(self, key, fn, fmt=GEN):
        """a computed column: fn(x) -> formula of row x (same-row cells through c(key))"""
        L_ = self._new(key)
        for x in range(2, self.r1 + 1):
            c = self.ws.cell(x, CI(L_), fn(x))
            if fmt != GEN:
                c.number_format = fmt
        return L_

    def c(self, key, x):
        return f'{M[(self.prefix, key)]}{x}'

    def run(self, key, x):
        """$X$2:X<x> (from the first row down to this row)"""
        L_ = M[(self.prefix, key)]
        return f'${L_}$2:{L_}{x}'


def shrink(ws, ref):
    """shrink the text of the cells of ref to fit their column (long customer / supplier names stay inside it when printed)"""
    from openpyxl.styles import Alignment
    for row in ws[ref]:
        for c in row:
            a = c.alignment
            c.alignment = Alignment(horizontal=a.horizontal, vertical=a.vertical or 'center', wrap_text=False,
                                    shrink_to_fit=True, indent=a.indent)


def col_of(prefix, key):
    return M[(prefix, key)]


def table(ws, prefix, keys, n, rowfn, fmts=None, text_keys=(), title_text=None, r0=2, c0=1):
    """a hidden calculation table (fixed rows): rowfn(i, rr, c) → {key: formula} for row i (1-based); names prefix_key"""
    C = {k: CL(c0 + j) for j, k in enumerate(keys)}
    fmts = fmts or {}
    if title_text and c0 == 1:
        ws.cell(r0 - 1, 1).value = None
    for k in keys:
        head(ws, r0 - 1, C[k], f'{prefix}_{k}', helper=True)
    for i in range(1, n + 1):
        rr = r0 + i - 1
        c = lambda k, _rr=rr: f'{C[k]}{_rr}'
        f = rowfn(i, rr, c)
        for k, v in f.items():
            cell = ws.cell(rr, CI(C[k]), v)
            cell.number_format = fmts.get(k, GEN if k in text_keys else '#,##0.####')
    for k in keys:
        nm(f'{prefix}_{k}', loc(ws.title, C[k], r0, r0 + n - 1))
    for k in keys:
        M[(prefix, k)] = C[k]
    return C


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")


def yidx(d):
    """年月序 of a day: (年－2000)×12＋月"""
    return f'((YEAR({d})-{YI0})*12+MONTH({d}))'


# ---------------------------------------------------------------- visible-report helpers
def rtitle(ws, formula, last_col, sub=None, sub_h=34):
    title(ws, formula, last_col)
    if sub:
        note(ws, sub, last_col, height=sub_h)


def sel_dv(ws, cell, lst):
    """a drop-down on a selector cell: lst = a list name (dvl_…) or 'a,b,c'; other text is let through with a warning"""
    from openpyxl.worksheet.datavalidation import DataValidation
    f1 = lst if not ',' in lst or lst.startswith('dvl_') else '"' + lst + '"'
    d = DataValidation(type='list', formula1=f1, allow_blank=True)
    d.showErrorMessage = True
    d.errorStyle = 'warning'
    d.errorTitle = '不在清单里'
    d.error = '不在清单里（名字要跟录入本一样）；空着＝默认'
    ws.add_data_validation(d)
    d.add(cell)
    return d


def selector(ws, cell, label_cell, label, fmt=None, name=None, value=None, lst=None):
    plain(ws, int(label_cell[1:]), label_cell[0], label)
    c = inp(ws, int(cell[1:]), cell[0], value, fmt)
    if name:
        nm(name, f"'{ws.title}'!${cell[0]}${cell[1:]}")
    if lst:
        sel_dv(ws, cell, lst)
    return c


def mcell(ws, r, col_, f, fmt=MONEYF, bold=False):
    return total(ws, r, col_, f, fmt) if bold else auto(ws, r, col_, f, fmt)


def heads_at(ws, row, cols_texts, height=32):
    for col_, t in cols_texts:
        head(ws, row, col_, t)
    ws.row_dimensions[row].height = height


def lined(ws, rng_, cond):
    """thin borders on a list block only where the row is in use (cond on the first cell of the row); the static grid and grey
    fill of the formula cells in the block are taken off, so the unused lines stay blank"""
    from openpyxl.styles import Side, PatternFill
    from openpyxl.utils.cell import range_boundaries
    s = Side(style='thin', color='FFBFBFBF')
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[cond], border=Border(left=s, right=s, top=s, bottom=s)))
    c1, r1, c2, r2 = range_boundaries(rng_)
    grey = FILL_AUTO.fgColor.rgb
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for c in row:
            if c.has_style and c.fill is not None and c.fill.fgColor is not None and c.fill.fgColor.rgb == grey:
                c.border, c.fill = Border(), PatternFill(fill_type=None)


def link(ws, r, col_, sheet, text):
    c = ws.cell(r, CI(col_) if isinstance(col_, str) else col_, text)
    c.hyperlink = f"#'{sheet}'!A1"
    c.font = F_LINK
    return c


def page(ws, landscape=True, rows=None, area=None):
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    if rows:
        ws.print_title_rows = rows
    if area:
        PRINT[ws.title] = area


def div(a, b):
    return f'IF(ABS({b})<0.000001,"",({a})/({b}))'


def cf_first(ws):
    """LibreOffice uses only the first conditional format of a cell: the colour rules go before the border-only list rules."""
    cf = ws.conditional_formatting
    rules = []
    for rng_ in list(cf):
        for rule in rng_.rules:
            rules.append((str(rng_.sqref), rule))
    if not rules:
        return
    border_only = [(s_, r_) for s_, r_ in rules if r_.dxf is not None and r_.dxf.border is not None and r_.dxf.fill is None
                   and r_.dxf.font is None]
    others = [(s_, r_) for s_, r_ in rules if (s_, r_) not in border_only]
    from openpyxl.formatting.formatting import ConditionalFormattingList
    ws.conditional_formatting = ConditionalFormattingList()
    for i, (s_, r_) in enumerate(others + border_only, 1):
        r_.priority = i
        ws.conditional_formatting.add(s_, r_)


def rank_cols(ws, r0, n, act, val, idx_col, rank_col):
    """rank of the active rows by value (largest first; ties by the row's place): rank_col = 1, 2, … (0 = not active)"""
    for i in range(n):
        rr = r0 + i
        a, v, k = f'{act}{rr}', f'{val}{rr}', f'{idx_col}{rr}'
        A_, V_, K_ = f'${act}${r0}:${act}${r0 + n - 1}', f'${val}${r0}:${val}${r0 + n - 1}', f'${idx_col}${r0}:${idx_col}${r0 + n - 1}'
        helper(ws, rr, rank_col, f'=IF({a}<>1,0,COUNTIFS({A_},1,{V_},">"&{v})+COUNTIFS({A_},1,{V_},{v},{K_},"<"&{k})+1)', '0')
