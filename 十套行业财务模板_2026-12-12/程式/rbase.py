"""Shared pieces of the report book (<行业>-2_报表本.xlsx): sheet names, the mirrors of the entry book ([1] 录入本: every number the
report book adds up is copied cell by cell into a hidden 镜像 sheet first, so SUMIFS only run on local ranges — Excel cannot work
SUMIFS out over a closed book), the posting registry (分录：every source row → a few postings 科目 / 明细 / 公司 / 月序 / 金额; Q()
writes the SUMIFS that add one 科目 up), 首页 selectors and list / table helpers."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.formatting.rule import FormulaRule
from common import *
from layout import *
from calc import esc, tr, check_name

HOME, LR, SZ, SZN, ZCB, ZJH, WLG, DZ, FPG, FYM, ZJB, SM = (
    '首页', '利润表', '月度收支表', '收支年表', '资产负债表', '资金汇总', '往来跟进', '往来对账单', '发票跟踪', '费用明细', '固定资产折旧',
    '使用说明')
LR = CFG.get('lr_name', LR)
STM, STB = '货物镜像', CFG.get('store_report', '库存货物')
JXC, XSFX = '进销存', '销售分析'
LB, YDD, WLD, ZHD, CHD, DZD, ZCD = '列表', '月度底稿', '往来底稿', '账户底稿', '存货底稿', '对账底稿', '资产底稿'
ZJM, FYM_, TZM, FPM, ZCM, QCM, DWM, SPM, CGM, XSM, KTM = (
    '资金镜像', '费用镜像', '调整镜像', '发票镜像', '资产镜像', '期初镜像', '单位镜像', '商品镜像', '采购镜像', '销售镜像', '库调镜像')
ACM, CTM, COM, LSM = '账户镜像', '类别镜像', '公司镜像', '清单镜像'
SCM, SCD, CHM, SCB = '生产镜像', '生产底稿', '料价底稿', '生产成本'
PJM, SVM, PJB = '项目镜像', '服务镜像', CFG.get('proj_report', '项目利润')
BJM = '报价镜像'


class FT:
    """a block of 基础资料 seen as a list (for mirror())"""
    def __init__(self, sheet, c, r0, n):
        self.sheet, self.c, self.r0, self.n = sheet, c, r0, n
D0 = 6                   # first data row of the hidden sheets (header on row 5)
DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
NUM = '#,##0.##;[Red]-#,##0.##;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
GEN = 'General'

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

    def rng(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"


# ---------------------------------------------------------------- mirrors
MIRRORS = {}             # mirror sheet -> dict(t=T, prefix=, keys=[...], cols={key: letter}, n=)


def spec(mirror, t, prefix, keys, text=()):
    MIRRORS[mirror] = dict(t=t, prefix=prefix, keys=list(keys), text=list(text), cols={}, n=t.n)


def mirror(ws, r, sheet):
    """one row per entry row: =N('[1]sheet'!$X$row) for every key (text keys: ="…"&""); local extra columns come after them."""
    m = MIRRORS[sheet]
    t, prefix = m['t'], m['prefix']
    n = t.n
    keys = m['keys'] + m['text']
    cols = {k: CL(2 + i) for i, k in enumerate(keys)}
    m['cols'] = cols
    ws['A1'] = f'【{t.sheet}】一行对一行的数（报表本的加总都从这里算；别改）'
    ws['A1'].font = F_NOTE
    helper(ws, 5, 'A', '第几行')
    for k, col_ in cols.items():
        helper(ws, 5, col_, k)
        nm(f'{prefix}_{k}', loc(sheet, col_, D0, D0 + n - 1))
    nm(f'{prefix}_j', loc(sheet, 'A', D0, D0 + n - 1))
    for i in range(n):
        x = D0 + i
        ws.cell(x, 1, i + 1)
        for k in m['keys']:
            ws.cell(x, CI(cols[k]), f"=N({r.cell(t.sheet, t.c[k], t.r0 + i)})")
        for k in m['text']:
            ws.cell(x, CI(cols[k]), f"={r.cell(t.sheet, t.c[k], t.r0 + i)}&\"\"")
    return cols, n


def extra(ws, sheet, specs, fmt=None):
    """local columns after the mirrored ones: specs = [(key, fn(x) → formula of row x)]"""
    m = MIRRORS[sheet]
    n = m['n']
    start = 2 + len(m['cols'])
    for i, (k, fn) in enumerate(specs):
        col_ = CL(start + i)
        m['cols'][k] = col_
        helper(ws, 5, col_, k)
        nm(f'{m["prefix"]}_{k}', loc(sheet, col_, D0, D0 + n - 1))
        for j in range(n):
            x = D0 + j
            c_ = ws.cell(x, CI(col_), fn(x))
            if fmt:
                c_.number_format = fmt


def mc(sheet, k, x):
    """cell of mirror column k on row x"""
    return f'{MIRRORS[sheet]["cols"][k]}{x}'


def mr(sheet, k):
    """name of mirror column k"""
    return f'{MIRRORS[sheet]["prefix"]}_{k}'


# ---------------------------------------------------------------- postings
SLOTS = []               # (sheet, amt, sign, acct, ent, mon, co)
SPREADS = []             # (sheet, monthly, sign, acct, ent, start, end, co, cumE, cumB)


def slot(sheet, amt, acct, ent=None, mon='mi', co='bci', sign=1):
    """acct: int (fixed) or mirror key holding the 科目; ent: mirror key, int or None (no 明细); mon: mirror key or 0 (开账那天)"""
    SLOTS.append(dict(sheet=sheet, amt=amt, acct=acct, ent=ent, mon=mon, co=co, sign=sign))


def spread(sheet, monthly, acct, ent, start, end, co='bci', sign=1, cumE=None, cumB=None):
    """an amount spread over months start..end (monthly each month); cumE / cumB = mirror keys with the sum to 末序 / 初序.
    A 科目 held in a column (费用登记 fk, 资产 zdk) is always a P&L 科目 (41 and up)."""
    SPREADS.append(dict(sheet=sheet, monthly=monthly, acct=acct, ent=ent, start=start, end=end, co=co, sign=sign, cumE=cumE, cumB=cumB))


def _crit_acct(s, acct):
    """acct: a 科目 code or a range ('>=', 52) / ('<=', 74)… (a list of two pairs = both)"""
    rng_ = acct if isinstance(acct, list) else ([acct] if isinstance(acct, tuple) else None)
    if isinstance(s['acct'], int):
        if rng_ is None:
            return None if s['acct'] == acct else False
        ok = all({'<': s['acct'] < v, '>': s['acct'] > v, '<=': s['acct'] <= v, '>=': s['acct'] >= v}[op] for op, v in rng_)
        return None if ok else False
    col_ = mr(s['sheet'], s['acct'])
    if rng_ is None:
        return f'{col_},{acct}'
    return ','.join(f'{col_},"{op}{v}"' for op, v in rng_)


def _crit_ent(s, ent):
    if ent is None:
        return None
    if s['ent'] is None:
        return None if ent == 0 else False
    if isinstance(s['ent'], int):
        if isinstance(ent, int):
            return None if s['ent'] == ent else False
        if isinstance(ent, tuple):
            op, v = ent
            hit = {'<': s['ent'] < v, '>': s['ent'] > v, '<=': s['ent'] <= v, '>=': s['ent'] >= v}[op]
            return None if hit else False
        return f'IF({ent}={s["ent"]},1,0)'          # a formula ent: compare at run time (multiplier)
    if isinstance(ent, tuple):                      # ('<', 900): a range of 明细
        return f'{mr(s["sheet"], s["ent"])},"{ent[0]}"&{ent[1]}'
    return f'{mr(s["sheet"], s["ent"])},{ent}'


def Q(acct, ent=None, m=None, t=None, co=True, t_key=None):
    """sum of the postings on 科目 acct (明细 ent, None = all; ('<',900) = a range) in month m (formula) or up to month t (formula;
    t_key 'E' / 'B' = 末序 / 初序 so spreads use their cumulative columns); co: apply 公司条件 (P&L, cash; not the balance sheet)"""
    assert (m is None) != (t is None)
    terms = []
    for s in SLOTS:
        ca = _crit_acct(s, acct)
        if ca is False:
            continue
        ce = _crit_ent(s, ent)
        if ce is False:
            continue
        mult = None
        crit = []
        if ca:
            crit.append(ca)
        if ce:
            if ce.startswith('IF('):
                mult = ce
            else:
                crit.append(ce)
        if isinstance(s['mon'], int):
            if m is not None:
                continue
        else:
            mon_ = mr(s['sheet'], s['mon'])
            crit.append(f'{mon_},{m}' if m is not None else f'{mon_},"<="&{t}')
        if co and MULTI and s['co']:
            crit.append(f'{mr(s["sheet"], s["co"])},公司条件')
        amt = mr(s['sheet'], s['amt'])
        body = f'SUMIFS({amt},{",".join(crit)})' if crit else f'SUM({amt})'
        if mult:
            body = f'{mult}*{body}'
        terms.append(('-' if s['sign'] < 0 else '+') + body)
    for s in SPREADS:
        if not isinstance(s['acct'], int):
            lo = acct[0][1] if isinstance(acct, list) else (acct[1] if isinstance(acct, tuple) else acct)
            if isinstance(acct, int) and acct < 41:
                continue
        ca = _crit_acct(s, acct)
        if ca is False:
            continue
        ce = _crit_ent(s, ent)
        if ce is False:
            continue
        crit = []
        mult = None
        if ca:
            crit.append(ca)
        if ce:
            if ce.startswith('IF('):
                mult = ce
            else:
                crit.append(ce)
        if co and MULTI and s['co']:
            crit.append(f'{mr(s["sheet"], s["co"])},公司条件')
        if m is not None:
            crit += [f'{mr(s["sheet"], s["start"])},"<="&{m}', f'{mr(s["sheet"], s["end"])},">="&{m}']
            amt = mr(s['sheet'], s['monthly'])
        else:
            assert t_key in ('E', 'B'), ('a spread needs 末序 / 初序', acct, t)
            key = {'E': 'cumE', 'B': 'cumB'}[t_key]
            amt = mr(s['sheet'], s[key])
        body = f'SUMIFS({amt},{",".join(crit)})' if crit else f'SUM({amt})'
        if mult:
            body = f'{mult}*{body}'
        terms.append(('-' if s['sign'] < 0 else '+') + body)
    if not terms:
        return '0'
    out = ''.join(terms)
    return out[1:] if out.startswith('+') else out


def QE(acct, ent=None, co=False):
    """balance of 科目 acct at 末序 (the selected month end)"""
    return Q(acct, ent, t='末序', co=co, t_key='E')


def QB(acct, ent=None, co=False):
    """balance at 初序 (the day before the selected year begins; 开账 day when the year is the 开账 year)"""
    return Q(acct, ent, t='初序', co=co, t_key='B')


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
    """首页 selectors (B4 年, D4 月, F4 公司: empty = the year / month of the last record, all companies)"""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    hv = lambda k: r.cell(JC, JC_H['set_val'], JC0 + SET_HELP.index(k))
    items = [
        ('开账日期', f'=N({hv("开账日")})', DATE),
        ('报_帐套名称', f'={hv("帐套名称")}&""', None),
        ('报_默认账期', f'=N({hv("默认账期")})', INT),
        ('最后记录日期', f'=MAX(开账日期,N({hv("最后记录日")}))', DATE),
        ('最后月序号', f'=MIN({N_MON},MAX(1,(YEAR(最后记录日期)-YEAR(开账日期))*12+MONTH(最后记录日期)-MONTH(开账日期)+1))', INT),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(最后记录日期))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(最后记录日期),MONTH(最后记录日期),12))",
         INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('月序', '=(选年-YEAR(开账日期))*12+选月-MONTH(开账日期)+1', INT),
        ('年初月序', '=月序-选月+1', INT),
        ('本月序', f'=IF(AND(月序>=1,月序<={N_MON}),月序,-1)', INT),
        ('末序', f'=MAX(0,MIN({N_MON},月序))', INT),
        ('初序', f'=MAX(0,MIN({N_MON},年初月序-1))', INT),
        ('上月序', f'=IF(AND(月序-1>=1,月序-1<={N_MON}),月序-1,-1)', INT),
        ('年起序', '=MAX(1,年初月序)', INT),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('今天', '=TODAY()', DATE),
    ]
    if MULTI:
        inp(ws, 4, 'F', None)
        items += [('选公司', f"=IF(TRIM('{HOME}'!$F$4&\"\")=\"\",0,IFERROR(MATCH(TRIM('{HOME}'!$F$4&\"\"),lb_co_name,0),-1))", INT),
                  ('公司条件', '=IF(选公司=0,">0","="&选公司)', None),
                  ('公司名', f'=IF(选公司=0,报_帐套名称&"（{NCO}家合计）",IF(选公司<0,"（公司不对）",INDEX(lb_co_name,选公司)&""))', None)]
    else:
        items += [('公司名', '=报_帐套名称', None)]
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
    """月序 of month i (1..12) of the year picked on 首页"""
    return f'(年初月序+{i - 1})'


def in_book(m):
    return f'AND({m}>=1,{m}<={N_MON})'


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
    static border and grey fill"""
    from openpyxl.styles import Border, PatternFill
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(rng_)
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for c in row:
            c.border = Border()
            c.fill = PatternFill()
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def table(ws, r0, cols, n, cum, hc, total_row=True, total_label='合计'):
    """a list block: header on r0, a 合计 row under it, then rows listing the 底稿 rows by running count `cum`;
    cols: (col, header, fn(i), fmt, sum?)"""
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
    border_only = [(r_, x) for r_, x in rules if x.dxf is not None and x.dxf.border is not None and x.dxf.fill is None and x.dxf.font is None]
    colored = [(r_, x) for r_, x in rules if (r_, x) not in border_only]
    prio = 1
    for r_, x in colored + border_only:
        x.priority = prio
        prio += 1
