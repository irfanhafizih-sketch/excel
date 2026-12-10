"""Shared pieces of the report book (A116-2_报表本.xlsx): sheet names, the mirrors of the entry book ([1] 录入本: every number the
report book adds up is copied cell by cell into a hidden 镜像 sheet first, so SUMIFS only ever run on local ranges — Excel cannot
work SUMIFS / COUNTIFS out over a closed book), short names for them, 首页 selectors (年 B4, 月 D4) and list / table helpers."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.formatting.rule import FormulaRule
from common import *
from layout116 import *
from calc116 import esc, tr, chooser, check_name, rate_of

HOME, LR, YL, ZCB, BK, DD, KY, BX, WL, DZ, FP, GZH, ZJH, FYM, SM = (
    '首页', '利润表', '月度利润', '资产负债表', '版块分析', '订单利润', '超市卡余额', '员工报销跟踪', '往来汇总', '往来对账单', '发票汇总',
    '工资汇总', '资金汇总', '费用明细', '使用说明')
LPM, SKM, DHM, CGM, ZJM, GZM, TZM, QCM, KUM, XXM, JXM = (
    '订单镜像', '售卡镜像', '兑换镜像', '采购镜像', '资金镜像', '工资镜像', '调整镜像', '期初镜像', '库存镜像', '销项镜像', '进项镜像')
LB, YDD, WLD, YGD, ZHD, LBD, DZD = ('列表', '月度底稿', '往来底稿', '员工底稿', '账户底稿', '类别底稿', '对账底稿')
VISIBLE = [HOME, LR, YL, ZCB, BK, DD, KY, BX, WL, DZ, FP, GZH, ZJH, FYM, SM]
MIRRORS = [LPM, SKM, DHM, CGM, ZJM, GZM, TZM, QCM, KUM, XXM, JXM]
HIDDEN = MIRRORS + [LB, YDD, WLD, YGD, ZHD, LBD, DZD]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)
D0 = 6                   # first data row of the hidden sheets (header on row 5)
DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
NUM = '#,##0.##;[Red]-#,##0.##;"-"'
RATE = '0.00%;[Red]-0.00%;"-"'
GEN = 'General'
SEG3 = ('版块1', '版块2', '公共')           # names of the three 版块 labels on the report book

NAMES = {}               # short defined names (mirror columns, hidden-sheet columns, selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at
PRINT = {}               # sheet -> print area formula (ends at a row worked out by a formula; written after saving)


def nm(name, ref):
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
    low = {k.lower(): k for k in NAMES}
    assert name.lower() not in low or low[name.lower()] == name, ('名称只差大小写（Excel 当成同一个）', name, low.get(name.lower()))
    check_name(name)
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """the entry book ([1]): ranges (for INDEX on the rows a list shows) and single cells (the settings, the mirrors)."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (AG5 开账日 …)"""
        return self.cell(JC, HC, 5 + HC_ITEMS.index(name))


# ---------------------------------------------------------------- mirrors
MIRROR_SPEC = {
    # mirror: (entry sheet, column map, first row, last row, prefix, keys)
    LPM: (LP, LPc, R0, LP1, 'lpm', ['ok', 'cu', 'du', 'dd', 'mi', 'dmi', 'amtu', 'hk', 'hv', 'ik', 'iv', 'ivc', 'sk', 'ck', 'cum', 'paid',
                                     'unpaid']),
    SKM: (SK, SKc, R0, SK1, 'skm', ['ok', 'cu', 'du', 'mi', 'expu', 'fu', 'pu', 'preu', 'invu', 'hk', 'hv', 'ik', 'ivc', 'sk', 'rk', 'spec',
                                     'alloc', 'xexp', 'ck', 'cum', 'paid', 'unpaid']),
    DHM: (DH, DHc, R0, DH1, 'dhm', ['ok', 'du', 'mi', 'cu', 'bi', 'amtu']),
    CGM: (CG, CGc, R0, CG1, 'cgm', ['ok', 'du', 'mi', 'rm', 'seg_i', 'su', 'ei', 'oi', 'amtu', 'tpu', 'invu', 'dueu', 'hk', 'hv', 'ek', 'ek2',
                                     'ev', 'gk', 'ak', 'sk', 'cum', 'reimb', 'unre']),
    ZJM: (ZJ, ZJc, R0, ZJ1, 'zjm', ['ok', 'du', 'mi', 'gi', 'acc_i', 'peer_i', 'eff', 'ct', 'cat_i', 'gs', 'seg_i', 'p_i', 'e_i', 'net', 'pk',
                                     'pa', 'hk', 'hv', 'ek', 'ev', 'ok2', 'ov', 'lv', 'wv', 'sv', 'cap', 'draw', 'dq', 'ck', 'sk']),
    GZM: (GZ, GZc, R0, GZ1, 'gzm', ['ok', 'mi', 'ei', 'seg_i', 'wk', 'costu', 'netu', 'wh', 'gross', 'ssme', 'hfme', 'tax', 'ssco', 'hfco']),
    TZM: (TZ, TZc, R0, TZ1, 'tzm', ['ok', 'du', 'mi', 't_i', 'p_i', 'seg_i', 'bi', 'amtu', 'hk', 'hv', 'xb', 'xv', 'ak', 'sk']),
    QCM: (QC, QCc, R0, QC1, 'qcm', ['ok', 'it', 'p_i', 'e_i', 'seg_i', 'amtu', 'hk', 'hv', 'ek', 'ev', 'ok2', 'ov']),
    KUM: (KU, KUc, R0, KU1, 'kum', ['ok', 'key', 'amt']),
    XXM: (XX, FPc, R0, XX1, 'xxm', ['use', 'first', 'mi', 'party_i', 'seg_i', 'ik', 'amt', 'tax', 'total']),
    JXM: (JX, FPc, R0, JX1, 'jxm', ['use', 'first', 'mi', 'party_i', 'seg_i', 'ik', 'amt', 'tax', 'total']),
}
MC = {}                  # mirror -> {key: column letter}


def mirror(ws, r, sheet):
    """one row per entry row: =N('[1]sheet'!$X$row) for every key; the extra local columns some ledgers want come after them."""
    src, cmap, r0, r1, prefix, keys = MIRROR_SPEC[sheet]
    n = r1 - r0 + 1
    cols = {k: CL(2 + i) for i, k in enumerate(keys)}
    MC[sheet] = cols
    ws['A1'] = f'【{src}】一行对一行的数（报表本的加总都从这里算；别改）'
    ws['A1'].font = F_NOTE
    helper(ws, 5, 'A', '第几行')
    for k, col_ in cols.items():
        helper(ws, 5, col_, k)
        nm(f'{prefix}_{k}', loc(sheet, col_, D0, D0 + n - 1))
    nm(f'{prefix}_j', loc(sheet, 'A', D0, D0 + n - 1))
    for i in range(n):
        x = D0 + i
        ws.cell(x, 1, i + 1)
        for k, col_ in cols.items():
            ws.cell(x, CI(col_), f"=N({r.cell(src, cmap[k], r0 + i)})")
    return cols, n


def mirror_extra(ws, sheet, specs):
    """local columns after the mirrored ones: specs = [(key, fn(x) → formula of row x)]"""
    src, cmap, r0, r1, prefix, keys = MIRROR_SPEC[sheet]
    n = r1 - r0 + 1
    start = 2 + len(MC[sheet])                 # after the mirrored keys and the extras added before
    for i, (k, fn) in enumerate(specs):
        col_ = CL(start + i)
        MC[sheet][k] = col_
        helper(ws, 5, col_, k)
        nm(f'{prefix}_{k}', loc(sheet, col_, D0, D0 + n - 1))
        for j in range(n):
            x = D0 + j
            ws.cell(x, CI(col_), fn(x))


def mref(sheet, k, x):
    """cell of mirror column k on row x"""
    return f'{MC[sheet][k]}{x}'


# ---------------------------------------------------------------- 首页 selectors
def hidden_names(ws, items, col_label, col_value, row0=2):
    """small helper cells (label / value, hidden columns) that get short names."""
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")
    for c in (col_label, col_value):
        ws.column_dimensions[c].hidden = True


def home_names(ws, r):
    """首页 selectors (B4 年份, D4 月份: empty = the year / month of the last record) and the cells worked out from them."""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    hp = lambda k: r.helper(k)
    s = lambda k: r.setting(k)
    items = [
        ('开账日期', f'=N({hp("开账日")})', DATE),
        ('版块1', f'={hp("版块1名")}&""', None),
        ('版块2', f'={hp("版块2名")}&""', None),
        ('报_卡收入方式', f'=MAX(1,N({hp("卡收入方式")}))', INT),
        ('报_分摊方式码', f'=MAX(1,N({hp("分摊方式码")}))', INT),
        ('报_版块一比例', f'=N({hp("版块一比例")})', '0.0000'),
        ('报_默认账期', f'=N({hp("默认账期")})', INT),
        ('最后记录日期', f'=MAX(开账日期,N({hp("最后记录日")}))', DATE),
        ('最后月序号', f'=MIN({N_MON},MAX(1,(YEAR(最后记录日期)-YEAR(开账日期))*12+MONTH(最后记录日期)-MONTH(开账日期)+1))', INT),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(最后记录日期))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(最后记录日期),MONTH(最后记录日期),12))", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('月序', '=(选年-YEAR(开账日期))*12+选月-MONTH(开账日期)+1', INT),
        ('年初月序', '=月序-选月+1', INT),
        ('本月序', f'=IF(AND(月序>=1,月序<={N_MON}),月序,-1)', INT),            # SUMIFS on 月序 = this (−1 = none)
        ('末序', f'=MAX(0,MIN({N_MON},月序))', INT),                           # cumulative to 月末: 月序 1..末序
        ('初序', f'=MAX(0,MIN({N_MON},年初月序-1))', INT),                     # cumulative to 年初 − 1 (0 = 开账那天)
        ('年起序', '=MAX(1,年初月序)', INT),                                   # 本年：月序 年起序..末序
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f'=IF(TRIM({s("name")}&"")="","{CO} {CO_LABEL}",TRIM({s("name")}&""))', None),
        ('今天', '=TODAY()', DATE),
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


def upto(rng, n):
    """SUMIFS criteria: month number 1..n (n = 0 → nothing)"""
    return f'{rng},">0",{rng},"<="&{n}'


def krange(rng, lo, t):
    """SUMIFS criteria on a key column: lo ≤ key ≤ lo + t (one unit / version, months 0..t)"""
    return f'{rng},">="&({lo}),{rng},"<="&({lo})+{t}'


def at_now(name):
    """value of a 月度底稿 column at the selected month (0 outside the book)"""
    return f'IF(本月序<1,0,INDEX({name},本月序))'


def year_sum(name):
    """sum of a 月度底稿 column over the selected year up to the selected month"""
    return f'SUMIFS({name},ydd_m,">="&年起序,ydd_m,"<="&末序)'


def cum_sum(name, t='末序'):
    """sum of a 月度底稿 column from 开账 to month t"""
    return f'SUMIFS({name},ydd_m,"<="&{t})'


def ym(i):
    """月序 of month i (1..12) of the year picked on 首页"""
    return f'(年初月序+{i - 1})'


def at_m(name, i):
    """value of a 月度底稿 column in month i of the year (0 outside the book's months)"""
    return f'IF(AND({ym(i)}>=1,{ym(i)}<={N_MON}),INDEX({name},{ym(i)}),0)'


def div(a, b):
    return f'IF(ABS({b})<0.000001,"",({a})/({b}))'


def jump(ws, row, col_, text, target):
    c = ws.cell(row, CI(col_), text)
    c.hyperlink = f'#{target}'
    c.font = F_LINK
    return c


def listing(ws, r0, n, cum, hc, specs):
    """k-th row (r0 + k − 1) shows the 底稿 row whose running count `cum` reaches k. specs: (col, fn(idx) → formula body, fmt)."""
    for k in range(1, n + 1):
        x = r0 + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            auto(ws, x, col_, f'=IF({i}=0,"",{fn(i)})', fmt)
    ws.column_dimensions[hc].hidden = True


def lined(ws, rng_, flag):
    """borders on a list block only where the row is in use (flag: formula on the first cell of the row); the empty rows lose their
    static border and grey fill (A091)"""
    from openpyxl.styles import Border, PatternFill
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(rng_)
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for c in row:
            c.border = Border()
            c.fill = PatternFill()
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def table(ws, r0, cols, n, cum, hc, total_row=True, total_label='合计'):
    """a list block: header on r0, rows r0+1..r0+n listing the 底稿 rows by running count `cum`; cols: (col, header, fn(i), fmt, sum?)"""
    for col_, h, fn, fmt, sm in cols:
        head(ws, r0, col_, h)
    ws.row_dimensions[r0].height = 36
    first = r0 + 1
    if total_row:
        total(ws, first, cols[0][0], total_label)
        for col_, h, fn, fmt, sm in cols[1:]:
            if sm:
                total(ws, first, col_, f'=SUM({col_}{first + 1}:{col_}{first + n})', fmt)
            else:
                total(ws, first, col_, None)
        first += 1
    listing(ws, first, n, cum, hc, [(col_, fn, fmt) for col_, h, fn, fmt, sm in cols])
    lined(ws, f'{cols[0][0]}{first}:{cols[-1][0]}{first + n - 1}', f'${hc}{first}>0')
    return first, first + n - 1


def top(ws, text, last, note_text=None, note_h=40):
    title(ws, f'=公司名&" · {text}（"&期间&"）"', last)
    if note_text:
        note(ws, note_text, last, height=note_h)


def mon_hdr(ws, row, col0):
    for i in range(12):
        head(ws, row, col0 + i, f'{i + 1}月')


def seg_label(k):
    """header text of 版块 k (1, 2: the names in 基础资料; 3: 公共; 4: 合计)"""
    return {1: '=版块1', 2: '=版块2', 3: '公共', 4: '合计'}[k]

def cn_int(n):
    """人民币大写 of the integer n (1 ≤ n < 1E12), without TEXT(…,"[DBNum2][$-804]0") (WPS and Excel write that one digit at a time;
    only LibreOffice adds the units): every digit gets its unit (a zero is a space and loses its unit), TRIM merges the spaces, a space
    left before 亿／万 goes, the other spaces become 零 (10100 → 壹万零壹佰, 103600 → 壹拾万叁仟陆佰). Same as 酒源锦程物流 reportwl."""
    T = '" 壹贰叁肆伍陆柒捌玖"'
    dig = lambda k: f'MID({T},INT(MOD({n},{10 ** (13 - k)})/{10 ** (12 - k)})+1,1)'
    unit = {1: '"仟"', 2: '"佰"', 3: '"拾"', 4: f'IF({n}>=100000000,"亿","")', 5: '"仟"', 6: '"佰"', 7: '"拾"',
            8: f'IF(MOD(INT({n}/10000),10000)>0,"万","")', 9: '"仟"', 10: '"佰"', 11: '"拾"'}
    raw = '&'.join(dig(k) + ('&' + unit[k] if k in unit else '') for k in range(1, 13))
    s1 = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({raw}," 仟"," ")," 佰"," ")," 拾"," ")'
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({s1})," 亿","亿")," 万","万")," ","零")'


def cn_upper(x):
    """人民币大写 of x: 捌万肆仟壹佰玖拾玖元伍角整 (负数前面加「负」)"""
    c = f'ROUND(ABS({x})*100,0)'
    yuan, jiao, fen = f'INT({c}/100)', f'INT(MOD({c},100)/10)', f'MOD({c},10)'
    D = lambda v: f'MID("零壹贰叁肆伍陆柒捌玖",{v}+1,1)'
    return (f'IF({c}=0,"零元整",IF({x}<0,"负","")&IF({yuan}>0,{cn_int(yuan)}&"元","")&IF(MOD({c},100)=0,"整",'
            f'IF({jiao}>0,{D(jiao)}&"角",IF({yuan}>0,"零",""))&IF({fen}>0,{D(fen)}&"分","整")))')
