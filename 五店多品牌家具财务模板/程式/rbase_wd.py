"""Shared pieces of the report book: sheet names, the mirrors of the entry book ([1] 录入本: every number the report book adds up is
copied cell by cell into a hidden 镜像 sheet first, so SUMIFS only run on local ranges — Excel cannot work SUMIFS out over a closed
book), 首页 selectors (B4 年, D4 起始月, F4 截止月, H4 公共费用), names, list / table helpers."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.formatting.rule import FormulaRule
from common import *
from layout_wd import *
from calc_wd import esc, tr, check_name

HOME, LR, ZCB, DPL, PPL, JCL, DDM, KYS, KDZ, GBT, KCZ, GYW, GDZ, FYH, ZJH, JYF, JZ, SM = (
    '首页', '利润表', '资产负债表', '店铺利润', '品牌利润', '店铺品牌交叉', '订单毛利', '客户应收预收', '客户对账单', '国补跟踪', '品牌库存周转',
    '供应商往来', '供应商对账单', '费用汇总', '资金汇总', '经营分析', '结转', '使用说明')
VISIBLE = (HOME, LR, ZCB, DPL, PPL, JCL, DDM, KYS, KDZ, GBT, KCZ, GYW, GDZ, FYH, ZJH, JYF, JZ, SM)
LB, ODD, YDD, KCD, QJD, WLD, ZHD, ZCD, DZD = '列表', '订单底稿', '月度底稿', '库存底稿', '期间底稿', '往来底稿', '账户底稿', '资产底稿', '对账底稿'
XSM, CGM, DOM, BCM, DXM, DRM, DKM = '销售镜像', '采购镜像', '订单镜像', '补充镜像', '出库镜像', '入库镜像', '库存镜像'
ZJM, FYM, KTM, ZCM, QCM, DWM = '资金镜像', '费用镜像', '调整镜像', '资产镜像', '期初镜像', '单位镜像'

D0 = 6                   # first data row of the hidden sheets (header on row 5)
DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
NUM = '#,##0.##;[Red]-#,##0.##;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
GEN = 'General'
DAYS = '0"天";-0"天";"-"'
TIMES = '0.00"次";-0.00"次";"-"'

NAMES = {}               # short defined names of the report book
ROWS = {}                # row / column positions other sheets (and the tests) point at
PRINT = {}               # sheet -> print area formula (ends at a row worked out by a formula; written after saving)


def nm(name, ref):
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
    low = {k.lower(): k for k in NAMES}
    assert name.lower() not in low or low[name.lower()] == name, ('名称只差大小写（Excel 当成同一个）', name, low.get(name.lower()))
    check_name(name)
    NAMES[name] = ref
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """the entry book ([1]) when ext, else the same sheets in this book (the merged copy for checking)"""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"


# ---------------------------------------------------------------- mirrors
MIRRORS = {}             # mirror sheet -> dict(sheet=, prefix=, keys=, text=, cols=, n=, r0=)


def spec(mirror_, sheet, col_of, r0, n, prefix, keys, text=()):
    """col_of: entry key -> column letter of the entry sheet"""
    MIRRORS[mirror_] = dict(sheet=sheet, col_of=dict(col_of), r0=r0, n=n, prefix=prefix, keys=list(keys), text=list(text), cols={})


def mirror(ws, r, mirror_):
    """one row per entry row: =N('[1]sheet'!$X$row) for every key (text keys: ="…"&""); local extra columns come after them."""
    m = MIRRORS[mirror_]
    n, sheet, r0 = m['n'], m['sheet'], m['r0']
    keys = m['keys'] + m['text']
    cols = {k: CL(2 + i) for i, k in enumerate(keys)}
    m['cols'] = cols
    ws['A1'] = f'【{sheet}】一行对一行的数（报表本的加总都从这里算；别改）'
    ws['A1'].font = F_NOTE
    helper(ws, 5, 'A', '第几行')
    for k, col_ in cols.items():
        helper(ws, 5, col_, k)
        nm(f'{m["prefix"]}_{k}', loc(mirror_, col_, D0, D0 + n - 1))
    for i in range(n):
        x = D0 + i
        ws.cell(x, 1, i + 1)
        for k in m['keys']:
            ws.cell(x, CI(cols[k]), f"=N({r.cell(sheet, m['col_of'][k], r0 + i)})")
        for k in m['text']:
            ws.cell(x, CI(cols[k]), f"={r.cell(sheet, m['col_of'][k], r0 + i)}&\"\"")
    ws.sheet_state = 'hidden'
    return cols, n


def extra(ws, mirror_, specs, fmt=None):
    """local columns after the mirrored ones: specs = [(key, fn(x) → formula of row x)]"""
    m = MIRRORS[mirror_]
    n = m['n']
    start = 2 + len(m['cols'])
    for i, (k, fn) in enumerate(specs):
        col_ = CL(start + i)
        m['cols'][k] = col_
        helper(ws, 5, col_, k)
        nm(f'{m["prefix"]}_{k}', loc(mirror_, col_, D0, D0 + n - 1))
        for j in range(n):
            x = D0 + j
            c_ = ws.cell(x, CI(col_), fn(x))
            if fmt:
                c_.number_format = fmt


def mc(mirror_, k, x):
    """cell of mirror column k on row x"""
    return f'{MIRRORS[mirror_]["cols"][k]}{x}'


def mr(mirror_, k):
    """name of mirror column k"""
    return f'{MIRRORS[mirror_]["prefix"]}_{k}'


# ---------------------------------------------------------------- 首页 selectors
def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def home_names(ws, r):
    hv = lambda row: r.cell(JC, 'B', row)
    items = [
        ('开账日期', f'=N({hv(SET["open"])})', DATE),
        ('报_账套名称', f'={hv(SET["name"])}&""', None),
        ('报_尾款天数', f'=N({hv(SET["d_tail"])})', INT),
        ('报_国补天数', f'=N({hv(SET["d_gb"])})', INT),
        ('报_交付天数', f'=N({hv(SET["d_wait"])})', INT),
        ('报_最后记录日', f'=MAX(开账日期,N({hv(SET_LAST)}))', DATE),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(报_最后记录日))", INT),
        ('选起月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),1)", INT),
        ('选止月', f"=MAX(选起月,IF(ISNUMBER('{HOME}'!$F$4),MIN(12,MAX(1,INT('{HOME}'!$F$4))),"
                   f"IF(选年=YEAR(报_最后记录日),MONTH(报_最后记录日),12)))", INT),
        ('分摊公共', f"=IF(TRIM('{HOME}'!$H$4&\"\")=\"按收入分摊\",1,0)", INT),
        ('年初月序', '=(选年-YEAR(开账日期))*12+1-MONTH(开账日期)+1', INT),
        ('起序', f'=MAX(1,年初月序+选起月-1)', INT),
        ('末序', f'=MAX(0,MIN({N_MON},年初月序+选止月-1))', INT),
        ('起前序', f'=MAX(0,MIN({N_MON},起序-1))', INT),
        ('初序', f'=MAX(0,MIN({N_MON},年初月序-1))', INT),
        ('年起序', '=MAX(1,年初月序)', INT),
        ('期初日', '=MAX(开账日期,DATE(选年,选起月,1))', DATE),
        ('期末日', '=DATE(选年,选止月+1,0)', DATE),
        ('账龄日', '=MIN(期末日,报_最后记录日)', DATE),
        ('期间天数', '=MAX(0,期末日-期初日+1)', INT),
        ('期间', '=选年&"年"&IF(选起月=选止月,选止月&"月",选起月&"～"&选止月&"月")', None),
        ('期末文字', '=选年&"年"&选止月&"月底"', None),
    ]
    hidden_names(ws, items, 'Y', 'Z')


# ---------------------------------------------------------------- helpers
def landscape(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def ym(i):
    """月序 of month i (1..12) of the selected year"""
    return f'(年初月序+{i - 1})'


def div(a, b):
    return f'IF(ABS({b})<0.000001,"",({a})/({b}))'


def jump(ws, row, col_, text, target):
    c = ws.cell(row, CI(col_), text)
    c.hyperlink = f'#{target}'
    c.font = F_LINK
    return c


def lined(ws, rng_, flag):
    """borders on a list block only where the row is in use; the empty rows lose their static border and grey fill"""
    from openpyxl.styles import Border, PatternFill
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(rng_)
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for c in row:
            c.border = Border()
            c.fill = PatternFill()
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def listing(ws, r0, n, cum, hc, specs):
    """k-th row (r0 + k − 1) shows the 底稿 row whose running count `cum` reaches k. specs: (col, fn(idx) → formula body, fmt)."""
    for k in range(1, n + 1):
        x = r0 + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            auto(ws, x, col_, f'=IF({i}=0,"",{fn(i)})', fmt)
    ws.column_dimensions[hc].hidden = True


def table(ws, r0, cols, n, cum, hc, total_label='合计'):
    """a list block: header on r0, a 合计 row under it, then rows listing the 底稿 rows by running count `cum`;
    cols: (col, header, fn(i), fmt, sum?)"""
    for col_, h, fn, fmt, sm in cols:
        head(ws, r0, col_, h)
    ws.row_dimensions[r0].height = 40
    first = r0 + 1
    total(ws, first, cols[0][0], total_label)
    for col_, h, fn, fmt, sm in cols[1:]:
        total(ws, first, col_, f'=SUM({col_}{first + 1}:{col_}{first + n})' if sm else None, fmt)
    first += 1
    listing(ws, first, n, cum, hc, [(col_, fn, fmt) for col_, h, fn, fmt, sm in cols])
    lined(ws, f'{cols[0][0]}{first}:{cols[-1][0]}{first + n - 1}', f'${hc}{first}>0')
    return first, first + n - 1


def top(ws, text, last, note_text=None, note_h=40):
    title(ws, f'=报_账套名称&" · {text}（"&期间&"）"', last)
    if note_text:
        note(ws, note_text, last, height=note_h)


def mon_hdr(ws, row, col0):
    for i in range(12):
        head(ws, row, col0 + i, f'{i + 1}月')


def cn_int(n):
    """人民币大写 of the integer n (1 ≤ n < 1E12), one digit at a time with its unit (no TEXT(…,"[DBNum2]")): see reportwl"""
    T = '" 壹贰叁肆伍陆柒捌玖"'
    dig = lambda k: f'MID({T},INT(MOD({n},{10 ** (13 - k)})/{10 ** (12 - k)})+1,1)'
    unit = {1: '"仟"', 2: '"佰"', 3: '"拾"', 4: f'IF({n}>=100000000,"亿","")', 5: '"仟"', 6: '"佰"', 7: '"拾"',
            8: f'IF(MOD(INT({n}/10000),10000)>0,"万","")', 9: '"仟"', 10: '"佰"', 11: '"拾"'}
    raw = '&'.join(dig(k) + ('&' + unit[k] if k in unit else '') for k in range(1, 13))
    s1 = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({raw}," 仟"," ")," 佰"," ")," 拾"," ")'
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({s1})," 亿","亿")," 万","万")," ","零")'


def cn_upper(x):
    c = f'ROUND(ABS({x})*100,0)'
    yuan, jiao, fen = f'INT({c}/100)', f'INT(MOD({c},100)/10)', f'MOD({c},10)'
    D = lambda v: f'MID("零壹贰叁肆伍陆柒捌玖",{v}+1,1)'
    return (f'IF({c}=0,"零元整",IF({x}<0,"负","")&IF({yuan}>0,{cn_int(yuan)}&"元","")&IF(MOD({c},100)=0,"整",'
            f'IF({jiao}>0,{D(jiao)}&"角",IF({yuan}>0,"零",""))&IF({fen}>0,{D(fen)}&"分","整")))')


def cf_first(ws):
    """LibreOffice uses only the first conditional format of a cell: put the colour rules before the plain border rules"""
    cf = ws.conditional_formatting
    rules = []
    for rng_ in list(cf._cf_rules):
        for rule in cf._cf_rules[rng_]:
            rules.append((rng_, rule))
    border_only = [(r_, x) for r_, x in rules if x.dxf is not None and x.dxf.border is not None and x.dxf.fill is None
                   and x.dxf.font is None]
    colored = [(r_, x) for r_, x in rules if (r_, x) not in border_only]
    prio = 1
    for r_, x in colored + border_only:
        x.priority = prio
        prio += 1


def sel(ws, ref, fmt=None):
    """a yellow selector cell"""
    return inp(ws, int(''.join(ch for ch in ref if ch.isdigit())), ''.join(ch for ch in ref if ch.isalpha()), None, fmt)


def stmt_chain(ws, first, n, srcs, kcol, hcols):
    """statement rows: row t's key = the smallest key bigger than the row above among the named ranges srcs (0 = no more rows);
    one MINIFS per source per row (helper columns hcols)"""
    for t in range(n):
        x = first + t
        prev = '0' if t == 0 else f'${kcol}{x - 1}'
        stop = 'FALSE' if t == 0 else f'{prev}=0'
        for s_, hc in zip(srcs, hcols):
            helper(ws, x, hc, f'=IF({stop},0,_xlfn.MINIFS({s_},{s_},">"&{prev}))', '0')
        hs = [f'${hc}{x}' for hc in hcols]
        mins = ','.join(f'IF({h}>0,{h},9E+15)' for h in hs)
        helper(ws, x, kcol, f'=IF(MAX({",".join(hs)})=0,0,MIN({mins}))', '0')
    for c in [kcol] + list(hcols):
        ws.column_dimensions[c].hidden = True


def print_rows(ws, sheet, last_col, hc_cell, row_formula, max_row):
    """print area from A1 to the row worked out in hc_cell (written into workbook.xml after saving)"""
    col_, row_ = ''.join(ch for ch in hc_cell if ch.isalpha()), int(''.join(ch for ch in hc_cell if ch.isdigit()))
    helper(ws, row_, col_, row_formula, INT)
    PRINT[sheet] = f"'{sheet}'!$A$1:INDEX('{sheet}'!${last_col}$1:${last_col}${max_row},'{sheet}'!${col_}${row_})"
