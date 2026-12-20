"""Shared pieces of the A089 report book: sheet names, defined names, references into the entry book, the 首页 selectors
(年 B4 / 月 D4 / 起始 F4 / 截止 H4) and a writer for the hidden 底稿 tables (one formula row per entry row)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout89 import *
from calc89 import *

# visible report sheets (her 12-01 names and order; names must differ from the entry sheets: the merged check copy holds both)
HOME, PLS, ZK, CB, YWC, KLR, YSH, YSM, WHK, YFH, YFM, KXS, GJX, YWG, GPF, HBH, BZJ, FYM, SJJ = (
    '首页', '利润分析表', '资产负债表', '产品利润分析', '人员利润分析表', '客户利润分析表', '应收汇总', '应收明细', '未回款', '应付汇总',
    '应付明细', '客户销售', '供应商进货', '业务员工资', '过票费用', '红包汇总', '保证金台账', '费用明细', '数据检查')
VISIBLE = [HOME, PLS, ZK, CB, YWC, KLR, YSH, YSM, WHK, YFH, YFM, KXS, GJX, YWG, GPF, HBH, BZJ, FYM, SJJ]
SHOWN_HIDDEN = [SJJ]          # she hid 数据检查 (首页 counts the problems; unhide it to see the lines)
LB, XD, GDD, ZD, QD, JGD, GZD, HBD, TZD, FYD, KD, SD, WD, RD, MD, CD, PXS = (
    '列表', '销售底稿', '购进底稿', '资金底稿', '期初底稿', '价格底稿', '工资底稿', '红包底稿', '调整底稿', '费用底稿', '库存底稿',
    '商业底稿', '往来底稿', '人员底稿', '月度底稿', '查询底稿', '排序底稿')
HIDDEN = [LB, XD, PXS, GDD, ZD, QD, JGD, GZD, HBD, TZD, FYD, KD, SD, WD, RD, MD, CD]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)

D0 = 8                    # first data row of the 底稿 sheets (header on row 7)
BIG = '9E+15'
# 往来底稿 row of a pid: customers first, then 商业, 人员, 往来单位
POFF = {1: 0, 2: N_KH, 3: N_KH + N_SY, 4: N_KH + N_SY + N_RY}
N_PARTY = N_KH + N_SY + N_RY + N_WL
NXD = N_QY + N_XS          # 销售底稿 rows: 期初余额 block first (only its 应收账款 rows count), then 销售
FPKM = 100000             # 发票汇总 key = 商业 × FPKM ＋ 月序 (year×12＋month)
SKEYM = 10 ** 10           # 销售底稿 pk = 往来底稿 row × SKEYM ＋ key (key = 日期×SKM＋行 < 1E10; 排序底稿 sorts by it); ≤ 15 digits
assert N_PARTY * SKEYM < 10 ** 15

NAMES = {}
PRINT = {}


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

    def e(self, sheet, col_, row):
        """one entry cell, absolute (shared.py leaves formulas with [1] alone; LibreOffice reads them over the link)"""
        return f"{self.X(sheet)}${col_}${row}"


def table(ws, prefix, keys, n, rowfn, fmts=None, text_keys=(), title_text=None, r0=D0, name_cols=True, c0=1):
    """write a hidden calculation table: keys = column keys in order (from column c0), n rows from r0; rowfn(i, rr, c) returns
    {key: formula or value} for row i (1-based), c(key) gives the cell address of that key in the same row.
    Defines names prefix_key for every column. Returns {key: column letter}."""
    C = {k: CL(c0 + j) for j, k in enumerate(keys)}
    fmts = fmts or {}
    if title_text:
        ws['A1'] = title_text
        ws['A1'].font = F_SECTION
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
            nm(f'{prefix}_{k}', loc(ws.title, C[k], r0, r0 + n - 1))
    return C


GEN = 'General'
DATE_CN = 'yyyy"年"m"月"d"日"'


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")


def per(rng_, lo, hi):
    """SUMIFS criteria: value in (lo, hi]"""
    return f'{rng_},">"&{lo},{rng_},"<="&{hi}'


def upto(rng_, d):
    return f'{rng_},"<="&{d}'


def prow(pid):
    """往来底稿 row (1-based) of a pid (0 when pid is 0)"""
    return (f'IF({pid}<=0,0,CHOOSE(INT({pid}/{PIDM}),0,{POFF[2]},{POFF[3]},{POFF[4]})+MOD({pid},{PIDM}))')


# ---------------------------------------------------------------- visible-report helpers
MONEYF = '#,##0.00;[Red]-#,##0.00;"-"'
QTYF = '#,##0.##;[Red]-#,##0.##;"-"'
PCTF = '0.00%;[Red]-0.00%;"-"'


def rtitle(ws, formula, last_col, sub=None):
    title(ws, formula, last_col)
    if sub:
        note(ws, sub, last_col, height=34)


# drop-down lists of the yellow selector cells (names defined on 列表 by ledger89a.build_lb: the list up to its last name)
SEL_LISTS = {'业务员': 'dvl_ry', '人员': 'dvl_ry', '客户': 'dvl_kh', '商业': 'dvl_sy', '事业部': 'dvl_dept', '厂家': 'dvl_wl',
             '供应商': 'dvl_wl', '账户': 'dvl_acc', '商品': 'dvl_sp', '对象': 'dvl_obj', '年份': 'dvl_year', '月份': 'dvl_month'}


def sel_dv(ws, cell, lst):
    """a drop-down on a selector cell: lst = a list name (dvl_…) or 'a,b,c'; other text is let through with a warning"""
    from openpyxl.worksheet.datavalidation import DataValidation
    f1 = lst if lst.startswith('dvl_') else '"' + lst + '"'
    d = DataValidation(type='list', formula1=f1, allow_blank=True)
    d.showErrorMessage = True
    d.errorStyle = 'warning'
    d.errorTitle = '不在清单里'
    d.error = '不在清单里（名字要跟录入本一样）；空着＝全部'
    ws.add_data_validation(d)
    d.add(cell)
    return d


def selector(ws, cell, label_cell, label, fmt=None, name=None, value=None, lst=None):
    plain(ws, int(label_cell[1:]), label_cell[0], label)
    c = inp(ws, int(cell[1:]), cell[0], value, fmt)
    if name:
        nm(name, f"'{ws.title}'!${cell[0]}${cell[1:]}")
    lst = lst or SEL_LISTS.get(label)
    if lst:
        sel_dv(ws, cell, lst)
    return c


def mcell(ws, r, col_, f, fmt=MONEYF, bold=False):
    c = total(ws, r, col_, f, fmt) if bold else auto(ws, r, col_, f, fmt)
    return c


def heads_at(ws, row, cols_texts, height=32):
    for col_, t in cols_texts:
        head(ws, row, col_, t)
    ws.row_dimensions[row].height = height


def lined(ws, rng_, cond):
    """thin borders on a list block only where the row is in use (cond: formula on the first cell of the row); the static grid and
    grey fill of the formula cells (auto / mcell) in the block are taken off, so the unused lines stay blank"""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Border, Side, PatternFill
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


CD_NEXT = [1]


def cd_table(ws, prefix, keys, n, rowfn, **kw):
    """a table on 查询底稿 at the next free columns"""
    C = table(ws, prefix, keys, n, rowfn, c0=CD_NEXT[0], **kw)
    CD_NEXT[0] += len(keys) + 1
    return C


def chain_rows(n, first, nxt):
    """MINIFS chain of sort keys: row 1 = first, row k = nxt(previous key cell) — returns a list of formulas"""
    return [first] + [None] * (n - 1)


# sort-key offsets of the sources that go into the date-sorted lists (key = 日期×1E5 ＋ offset ＋ row)
OFFS = {'xd': 0, 'gd': 14000, 'sd': 17500, 'pm': 18000, 'gz': 21000, 'hb': 22000, 'tz': 40000, 'zd': 50000}
assert NXD < OFFS['gd'] and OFFS['gd'] + N_GJ < OFFS['sd'] and OFFS['sd'] + N_SY * NM < OFFS['pm']
assert OFFS['pm'] + N_RY * NM < OFFS['gz'] and OFFS['gz'] + N_GZ < OFFS['hb'] and OFFS['hb'] + N_HB < OFFS['tz']
assert OFFS['tz'] + N_TZ < OFFS['zd'] and OFFS['zd'] + N_ZJ < SKM


def src_of(key):
    """which source a list key comes from: the offset part"""
    return f'MOD({key},{SKM})'


def key_chain(ws, r0, L, srcs, kcol):
    """a date-sorted list: srcs = [(hidden column, 'MINIFS(... ">"&{p} ...)')] — {p} = the previous key; kcol = the key column.
    Row r0+t-1 holds the t-th smallest key over all sources (0 when the list has ended)."""
    for t in range(1, L + 1):
        rr = r0 + t - 1
        prev = '0' if t == 1 else f'${kcol}{rr - 1}'
        parts = []
        for col_, f in srcs:
            body = f.format(p=prev)
            helper(ws, rr, col_, f'={body}' if t == 1 else f'=IF({prev}=0,0,{body})', '0')
            parts.append(f'IF(${col_}{rr}>0,${col_}{rr},{BIG})')
        mn = f'MIN({",".join(parts)})'
        helper(ws, rr, kcol, f'=IF({mn}>={BIG},0,{mn})' if t == 1 else f'=IF({prev}=0,0,IF({mn}>={BIG},0,{mn}))', '0')
    for col_, _f in srcs:
        ws.column_dimensions[col_].hidden = True
    ws.column_dimensions[kcol].hidden = True


def small_keys(ws, r0, L, src, kcol, n_name):
    """a list sorted by key without a chain: row t = the t-th smallest key > 0 of the key column `src` (0 after the end).
    n_name = a hidden name holding COUNTIF(src, ">0"); the zeros come first in SMALL, so the t-th key is SMALL(src, zeros + t)."""
    for t in range(1, L + 1):
        helper(ws, r0 + t - 1, kcol, f'=IF({t}>{n_name},0,SMALL({src},ROWS({src})-{n_name}+{t}))', '0')
    ws.column_dimensions[kcol].hidden = True


def crit(col_, sel):
    """SUMIFS/MINIFS criteria pair: col = sel when sel > 0, everything (>=0) otherwise"""
    return f'{col_},IF({sel}>0,{sel},">=0")'
