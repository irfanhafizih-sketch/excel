"""Shared pieces of the A110 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4),
利润表 and 资产负债表 lines."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout110 import *
from calc110 import esc, tr, chooser

HOME, LR, ZC, CBH, PCB, ZCB, FTB, CLT, WZB, ZJT, GZH, XSH, WLY, ZJH, SM = (
    '首页', '利润表', '资产负债表', '成本核算表', '批次成本', '仔猪成本', '制造费用分摊', '存栏统计', '物料进销存', '折旧摊销', '工资汇总',
    '销售汇总', '往来余额', '资金汇总', '使用说明')
WLD, LYD, PDD, XSD, PCD, YDD, ZZD, ZCD, WLG, ZHD = ('物料底稿', '领用底稿', '盘点底稿', '销售底稿', '批次底稿', '月度底稿', '种猪底稿',
                                                    '资产底稿', '往来底稿', '账户底稿')
VISIBLE = [HOME, LR, ZC, CBH, PCB, ZCB, FTB, CLT, WZB, ZJT, GZH, XSH, WLY, ZJH, SM]
HIDDEN = [WLD, LYD, PDD, XSD, PCD, YDD, ZZD, ZCD, WLG, ZHD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
DATE_CN = 'yyyy"年"m"月"d"日"'
NUM = '#,##0.##;[Red]-#,##0.##;"-"'
HEADS = '#,##0;[Red]-#,##0;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
UNIT = '#,##0.00;[Red]-#,##0.00;"-"'
GEN = 'General'

# 利润表（利润表、月度底稿都按这个顺序）
PL_LINES = [('r1', '商品猪销售收入（活猪）'), ('r2', '猪肉销售收入（屠宰）'), ('r3', '副产品收入（头蹄下水…）'), ('r4', '仔猪销售收入'),
            ('r5', '淘汰种猪收入'), ('r6', '其他销售收入（猪粪…）'), ('rev', '一、营业收入'),
            ('c1', '商品猪销售成本'), ('c2', '屠宰猪成本（卖肉）'), ('c3', '仔猪销售成本'), ('c4', '淘汰种猪净值'),
            ('c5', '屠宰加工及其他'), ('c6', '清栏差额（卖完了还剩的成本）'), ('c7', '没分出去的费用（那个月没猪可以分）'),
            ('c8', '猪只死亡损失（选了「计入损失」才有）'), ('cogs', '二、营业成本'), ('gp', '三、毛利'),
            ('e1', '销售费用'), ('e2', '管理费用（含自用猪）'), ('e3', '财务费用'), ('e4', '税金及附加'), ('op', '四、营业利润'),
            ('o1', '加：其他收益（政府补贴）'), ('o2', '加：营业外收入（保险理赔…）'), ('o3', '加：资产处置收益（损失为负）'),
            ('o4', '减：营业外支出（种猪死亡…）'), ('pbt', '五、利润总额'), ('it', '减：所得税'), ('np', '六、净利润')]
PLK = [k for k, _ in PL_LINES]
PL_LEAF = ['r1', 'r2', 'r3', 'r4', 'r5', 'r6', 'c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8', 'e1', 'e2', 'e3', 'e4', 'o1', 'o2',
           'o3', 'o4', 'it']
PL_SIGN = {k: 1 for k in ('r1', 'r2', 'r3', 'r4', 'r5', 'r6', 'o1', 'o2', 'o3')}
PL_SIGN.update({k: -1 for k in ('c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8', 'e1', 'e2', 'e3', 'e4', 'o4', 'it')})
REV = ['r1', 'r2', 'r3', 'r4', 'r5', 'r6']
COGS = ['c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8']
SUBTOTALS = {'rev': REV, 'cogs': COGS, 'gp': REV + COGS, 'op': REV + COGS + ['e1', 'e2', 'e3', 'e4'],
             'pbt': REV + COGS + ['e1', 'e2', 'e3', 'e4', 'o1', 'o2', 'o3', 'o4'], 'np': PL_LEAF}
POS_SUB = {'rev', 'cogs'}          # shown as a plain sum (成本 is a positive number on its own line)

NAMES = {}               # short defined names (entry ranges, hidden-sheet columns, selectors)
ROWS = {}                # row / column positions other sheets (and the test) point at
PRINT = {}               # sheet -> print area formula (ends at a row worked out by a formula; written after saving)


def nm(name, ref):
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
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
    """ranges of the entry book; each one gets a short defined name (cg_amt, zj_net, …) so the formulas stay small."""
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

    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def xs(self, k): return self.n('xs', XS, XSc, k, R0, XS1)
    def bd(self, k): return self.n('bd', BD, BDc, k, R0, BD1)
    def ly(self, k): return self.n('ly', LY, LYc, k, R0, LY1)
    def pd(self, k): return self.n('pd', PD, PDc, k, R0, PD1)
    def gz(self, k): return self.n('gz', GZ, GZc, k, R0, GZ1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def fy(self, k): return self.n('fy', FY, FYc, k, R0, FY1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def ml(self, k): return self.n('ml', ML, MLc, k, R0, ML1)
    def yg(self, k): return self.n('yg', YG, YGc, k, R0, YG1)
    def pc(self, k): return self.n('pc', PC, PCc, k, R0, PC1)
    def zz(self, k): return self.n('zz', ZZ, ZZc, k, R0, ZZ1)
    def gd(self, k): return self.n('gd', GZC, GDc, k, R0, GZC1)
    def tx(self, k): return self.n('tx', TX, TXc, k, R0, TX1)
    def acc(self, k): return self.n('acc', JC, dict(ACCc, type_i=JCh['acctype'], first=JCh['accfirst']), k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, dict(CATc, type_i=JCh['cattype'], gs_i=JCh['catgs'], first=JCh['catfirst']), k, CAT0, CAT1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (AH5 开账日 …)"""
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
        ('报_分摊码B', f'=MAX(1,N({r.helper("分摊码B")}))', INT),
        ('报_分摊码A', f'=MAX(1,N({r.helper("分摊码A")}))', INT),
        ('报_种猪系数', f'=N({r.helper("种猪系数")})', '0.00'),
        ('报_死亡码', f'=MAX(1,N({r.helper("死亡码")}))', INT),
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
        ('公司名', f'=IF(TRIM({s("name")}&"")="","{CO} 养猪场",TRIM({s("name")}&""))', None),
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
