"""Shared pieces of the 商砼 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4),
利润表 lines."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layoutst import *
from calcst import esc, tr, chooser

HOME, LR, ZC, FL, DF, XMM, YJ, WZ, CLF, YS, KDZ, GDZ, YF, GZH, ZJT, ZJH, SM = (
    '首页', '利润表', '资产负债表', '方量统计', '单方成本', '项目毛利', '运距分析', '原材料进销存', '车辆分析', '应收账款', '客户对账单',
    '供应商对账单', '应付账款', '工资汇总', '折旧摊销', '资金汇总', '使用说明')
PBD, WLD, FHD, YDD, XMD, WLG, CLD, ZCD, ZHD, DZD = ('配比底稿', '物料底稿', '发货底稿', '月度底稿', '项目底稿', '往来底稿', '车辆底稿',
                                                    '资产底稿', '账户底稿', '对账底稿')
VISIBLE = [HOME, LR, ZC, FL, DF, XMM, YJ, WZ, CLF, YS, KDZ, GDZ, YF, GZH, ZJT, ZJH, SM]
HIDDEN = [PBD, WLD, FHD, YDD, XMD, WLG, CLD, ZCD, ZHD, DZD]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
DATE_CN = 'yyyy"年"m"月"d"日"'
NUM = '#,##0.##;[Red]-#,##0.##;"-"'
VOLN = '#,##0.0;[Red]-#,##0.0;"-"'
HEADS = '#,##0;[Red]-#,##0;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
UNIT = '#,##0.00;[Red]-#,##0.00;"-"'
GEN = 'General'

# 利润表（利润表、月度底稿都按这个顺序）
PL_LINES = [('r1', '混凝土销售收入'), ('r2', '泵送收入'), ('r3', '超距加价收入'), ('r4', '其他加价收入（抗渗、早强、冬施…）'),
            ('r5', '收入调整（方量差、价差、折让）'), ('r6', '其他业务收入（卖废料…）'), ('rev', '一、营业收入'),
            ('c1', '原材料（按配合比理论消耗）'), ('c2', '原材料盘亏（实际比理论多用的）'), ('c3', '生产成本（搅拌站）'),
            ('c4', '运输成本（罐车）'), ('c5', '泵送成本（泵车）'), ('c6', '其他业务成本'), ('cogs', '二、营业成本'), ('gp', '三、毛利'),
            ('e1', '销售费用'), ('e2', '管理费用'), ('e3', '财务费用'), ('e4', '税金及附加'), ('op', '四、营业利润'),
            ('o1', '加：其他收益（政府补贴）'), ('o2', '加：营业外收入（保险理赔…）'), ('o3', '加：资产处置收益（损失为负）'),
            ('o4', '减：信用减值损失（坏账核销）'), ('o5', '减：营业外支出（含抵债资产减值）'), ('pbt', '五、利润总额'), ('it', '减：所得税'),
            ('np', '六、净利润')]
PLK = [k for k, _ in PL_LINES]
REV = ['r1', 'r2', 'r3', 'r4', 'r5', 'r6']
COGS = ['c1', 'c2', 'c3', 'c4', 'c5', 'c6']
EXP = ['e1', 'e2', 'e3', 'e4']
OTH = ['o1', 'o2', 'o3', 'o4', 'o5']
PL_LEAF = REV + COGS + EXP + OTH + ['it']
PL_SIGN = {k: 1 for k in REV + ['o1', 'o2', 'o3']}
PL_SIGN.update({k: -1 for k in COGS + EXP + ['o4', 'o5', 'it']})
SUBTOTALS = {'rev': REV, 'cogs': COGS, 'gp': REV + COGS, 'op': REV + COGS + EXP, 'pbt': REV + COGS + EXP + OTH, 'np': PL_LEAF}
POS_SUB = {'rev', 'cogs'}          # shown as a plain sum (成本 is a positive number on its own line)

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at
PRINT = {}               # sheet -> print area formula (ends at a row worked out by a formula; written after saving)


def nm(name, ref):
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
    low = {k.lower(): k for k in NAMES}
    assert name.lower() not in low or low[name.lower()] == name, ('名称只差大小写（Excel 当成同一个）', name, low.get(name.lower()))
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


def pl_expr(ref, key, subs=SUBTOTALS):
    """formula body of a P&L line from the leaf lines: ref(k) gives the cell / expression of leaf k"""
    if key not in subs:
        return ref(key)
    if key in POS_SUB:
        return '+'.join(ref(k) for k in subs[key])
    s_ = ''
    for k in subs[key]:
        s_ += ('+' if PL_SIGN[k] > 0 else '-') + ref(k)
    return s_.lstrip('+')


class R:
    """ranges of the entry book; each one gets a short defined name (fh_vol, zj_net, …) so the formulas stay small."""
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

    def fh(self, k): return self.n('fh', FH, FHc, k, R0, FH1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def pd(self, k): return self.n('pd', PD, PDc, k, R0, PD1)
    def cy(self, k): return self.n('cy', CY, CYc, k, R0, CY1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def tz(self, k): return self.n('tz', TZ, TZc, k, R0, TZ1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def xm(self, k): return self.n('xm', XM, XMc, k, R0, XM1)
    def ml(self, k): return self.n('ml', ML, MLc, k, R0, ML1)
    def pb(self, k): return self.n('pb', PB, PBc, k, R0, PB1)
    def cl(self, k): return self.n('cl', CLV, CLc, k, R0, CL1)
    def yg(self, k): return self.n('yg', YG, YGc, k, R0, YG1)
    def gd(self, k): return self.n('gd', GZC, GDc, k, R0, GZC1)
    def tx(self, k): return self.n('tx', TX, TXc, k, R0, TX1)
    def acc(self, k): return self.n('acc', JC, dict(ACCc, type_i=JCh['acctype'], first=JCh['accfirst']), k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, dict(CATc, type_i=JCh['cattype'], gs_i=JCh['catgs'], first=JCh['catfirst']), k, CAT0, CAT1)
    def pm(self, k): return self.n('pm', JC, dict(PMc, flag=JCh['pmflag'], first=JCh['pmfirst']), k, PM0, PM1)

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
        ('报_运输码', f'=MAX(1,N({r.helper("运输依据码")}))', INT),
        ('报_分段1', f'=N({r.helper("分段1")})', '0.##'),
        ('报_分段2', f'=N({r.helper("分段2")})', '0.##'),
        ('报_分段3', f'=N({r.helper("分段3")})', '0.##'),
        ('报_分段4', f'=N({r.helper("分段4")})', '0.##'),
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
        ('公司名', f'=IF(TRIM({s("name")}&"")="","{CO}搅拌站",TRIM({s("name")}&""))', None),
    ]
    hidden_names(ws, items, 'Y', 'Z')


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


def at_now(name):
    """value of a 月度底稿 column at the selected month (0 outside the book)"""
    return f'IF(本月序<1,0,INDEX({name},本月序))'


def year_sum(name):
    """sum of a 月度底稿 column over the selected year up to the selected month"""
    return f'SUMIFS({name},ydd_m,">="&年起序,ydd_m,"<="&末序)'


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
