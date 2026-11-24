"""Shared pieces of the report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4), 利润表 lines."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layoutyz import *
from calcyz import esc, tr, chooser, check_name, rate_of

HOME, LR, ZC, BKL, XML, XMX, CLF, YS, YF, DZ, PJH, ZJH, FYM, JXC, ZJM, SM = (
    '首页', '利润表', '资产负债表', '版块利润', '项目利润', '项目明细', '车辆设备分析', '应收账款', '应付账款', '往来对账单', '承兑汇票', '资金汇总',
    '费用明细', '进销存', '折旧明细', '使用说明')
LB, WLD, XSD, ZCD, YDD, WLG, PJD, ZHD, XMD, CLD, DZD, MXD = ('列表', '物料底稿', '销售底稿', '资产底稿', '月度底稿', '往来底稿', '票据底稿',
                                                            '账户底稿', '项目底稿', '车辆底稿', '对账底稿', '明细底稿')
VISIBLE = [HOME, LR, ZC, BKL, XML, XMX, CLF, YS, YF, DZ, PJH, ZJH, FYM, JXC, ZJM, SM]
HIDDEN = [LB, WLD, XSD, ZCD, YDD, WLG, PJD, ZHD, XMD, CLD, DZD, MXD]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
DATE_CN = 'yyyy"年"m"月"d"日"'
NUM = '#,##0.##;[Red]-#,##0.##;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
UNIT = '#,##0.00;[Red]-#,##0.00;"-"'
UPRICE = '#,##0.0000;[Red]-#,##0.0000;"-"'
GEN = 'General'
BKS = list(range(1, PUB + 1))            # 1..4 业务版块, 5 公共

# 利润表（公司）：营业收入、营业成本按版块列（内部服务两边抵掉，不列）
PL_LINES = ([(f'r{b}', None) for b in range(1, N_BK + 1)] + [('rro', '其他业务收入'), ('rev', '一、营业收入')]
            + [(f'c{b}', None) for b in range(1, N_BK + 1)] + [('cpub', f'营业成本—{PUB_NAME}（没分到版块的）'), ('cogs', '二、营业成本'),
                                                               ('gp', '三、毛利')]
            + [('et', '税金及附加'), ('es', '销售费用'), ('ea', '管理费用'), ('ef', '财务费用'), ('op', '四、营业利润'),
               ('o1', '加：其他收益（补贴）'), ('o2', '加：营业外收入'), ('o3', '加：资产处置收益（损失为负）'),
               ('o4', '减：信用减值损失（坏账核销）'), ('o5', '减：营业外支出'), ('pbt', '五、利润总额'), ('it', '减：所得税'), ('np', '六、净利润')])
PLK = [k for k, _ in PL_LINES]
SUBT = {'rev', 'cogs', 'gp', 'op', 'pbt', 'np'}

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, selectors)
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
    """ranges of the entry book; each one gets a short defined name (sr_amt, zj_net, …) so the formulas stay small."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def sr(self, k): return self.n('sr', SR, SRc, k, R0, SR1)
    def xs(self, k): return self.n('xs', XS, XSc, k, R0, XS1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def pd(self, k): return self.n('pd', PD, PDc, k, R0, PD1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def tz(self, k): return self.n('tz', TZ, TZc, k, R0, TZ1)
    def pj(self, k): return self.n('pj', PJ, PJc, k, R0, PJ1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def xm(self, k): return self.n('xm', XM, XMc, k, R0, XM1)
    def cl(self, k): return self.n('cl', CLV, CLc, k, R0, CL1)
    def ml(self, k): return self.n('ml', ML, MLc, k, R0, ML1)
    def acc(self, k): return self.n('acc', JC, dict(ACCc, type_i=JCh['acctype'], first=JCh['accfirst']), k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, dict(CATc, type_i=JCh['cattype'], first=JCh['catfirst']), k, CAT0, CAT1)
    def bk(self, k): return self.n('bk', JC, dict(BKc, ok=JCh['bkok']), k, BK0, BK1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (AG5 开账日 …)"""
        return self.cell(JC, HC, 5 + HC_ITEMS.index(name))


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
    """首页 selectors (B4 年份, D4 月份: empty = the year / month of the last row) and derived cells."""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    s = lambda k: r.setting(k)
    items = [
        ('开账日期', f'=N({r.helper("开账日")})', DATE),
        ('报_矿产版块', f'=MAX(1,N({r.helper("矿产版块码")}))', INT),
        ('报_分摊方式', f'=MAX(1,N({r.helper("分摊方式码")}))', INT),
        ('报_提醒天数', f'=N({r.helper("提醒天数")})', INT),
        ('最后记录日期', f'=MAX(开账日期,N({r.helper("最后记录日")}))', DATE),
        ('最后月序号', f'=MAX(1,N({r.helper("最后月序")}))', INT),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(最后记录日期))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(最后记录日期),MONTH(最后记录日期),12))", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('月序', '=(选年-YEAR(开账日期))*12+选月-MONTH(开账日期)+1', INT),
        ('年初月序', '=月序-选月+1', INT),
        ('本月序', f'=IF(AND(月序>=1,月序<={N_MON}),月序,-1)', INT),            # SUMIFS on 月序 = this (−1 = none)
        ('末序', f'=MAX(0,MIN({N_MON},月序))', INT),                           # cumulative to 月末: 月序 1..末序
        ('月初序', f'=MAX(0,MIN({N_MON},月序-1))', INT),                       # cumulative to 月初 − 1
        ('初序', f'=MAX(0,MIN({N_MON},年初月序-1))', INT),                     # cumulative to 年初 − 1 (0 = 开账那天)
        ('年起序', '=MAX(1,年初月序)', INT),                                   # 本年：月序 年起序..末序
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f'=IF(TRIM({s("name")}&"")="","{CO}",TRIM({s("name")}&""))', None),
    ]
    for b in range(1, N_BK + 1):
        items.append((f'版块名{b}', f'=IF(TRIM(INDEX({r.bk("name")},{b})&"")="","版块{b}",TRIM(INDEX({r.bk("name")},{b})&""))', None))
    hidden_names(ws, items, 'Y', 'Z')


def bkname(b):
    return f'版块名{b}' if b <= N_BK else f'"{PUB_NAME}"'


def landscape(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def mrange(rng, lo, hi):
    """SUMIFS / COUNTIFS criteria: month number between lo and hi"""
    return f'{rng},">="&{lo},{rng},"<="&{hi}'


def upto(rng, n):
    """SUMIFS criteria: month number 1..n (n = 0 → nothing)"""
    return f'{rng},">0",{rng},"<="&{n}'


def krange(rng, base, lo, hi):
    """SUMIFS criteria on a key base×100＋月序: 月序 lo..hi"""
    return f'{rng},">="&({base})*100+{lo},{rng},"<="&({base})*100+{hi}'


def at_now(name):
    """value of a 月度底稿 column at the selected month (0 outside the book)"""
    return f'IF(本月序<1,0,INDEX({name},本月序))'


def year_sum(name):
    """sum of a 月度底稿 column over the selected year up to the selected month"""
    return f'SUMIFS({name},ydd_m,">="&年起序,ydd_m,"<="&末序)'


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


def small_list(ws, r0, n, keycol, hc, specs, keyname):
    """k-th row (r0 + k − 1) shows the 底稿 row whose key is the k-th smallest non-zero value of `keyname` (keys are unique, 0 = not
    listed): SMALL(keys, zeros + k) then MATCH; specs: (col, fn(row index) → body, fmt)."""
    zeros = f'COUNTIF({keyname},0)'
    for k in range(1, n + 1):
        x = r0 + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH(SMALL({keyname},{zeros}+{k}),{keyname},0),0)', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            auto(ws, x, col_, f'=IF({i}=0,"",{fn(i)})', fmt)
    ws.column_dimensions[hc].hidden = True


def listing(ws, r0, n, cum, hc, specs):
    """k-th row (r0 + k − 1) shows the 底稿 row whose running count `cum` reaches k. specs: (col, fn(idx) → formula body, fmt)."""
    for k in range(1, n + 1):
        x = r0 + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            auto(ws, x, col_, f'=IF({i}=0,"",{fn(i)})', fmt)
    ws.column_dimensions[hc].hidden = True
