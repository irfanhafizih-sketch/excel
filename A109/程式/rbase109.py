"""Shared pieces of the A109 report book: sheet names, short names for the entry-book ranges, 首页 selectors (年 B4, 月 D4, 主体 F4,
店铺 H4)."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout109 import *
from calc109 import esc, tr, chooser

HOME, LR, DPL, YD, ZC, JXC, SPFX, PDZ, DPD, YF, GYD, FYF, ZB, WHB, FPH, SM = (
    '首页', '利润表', '店铺损益', '月度利润', '资产负债表', '进销存汇总', '商品分析', '平台对账', '店铺对账单', '应付供应商', '供应商对账单',
    '费用分析', '资金汇总', '外币汇兑', '发票汇总', '使用说明')
KCD, WKD, CKD, TZD, HDD, DPG, GSD, WLD, ZHD, DZD = ('库存底稿', '仓库底稿', '出库底稿', '调整底稿', '汇兑底稿', '店铺底稿', '主体底稿',
                                                    '往来底稿', '账户底稿', '对账底稿')
VISIBLE = [HOME, LR, DPL, YD, ZC, JXC, SPFX, PDZ, DPD, YF, GYD, FYF, ZB, WHB, FPH, SM]
HIDDEN = [KCD, WKD, CKD, TZD, HDD, DPG, GSD, WLD, ZHD, DZD]
REPORT_SHEETS = VISIBLE + HIDDEN
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
LIST_ST = 300            # 对账单最多列几行
N_FXL = 100              # 外币汇兑③最多列几笔
DATE_CN = 'yyyy"年"m"月"d"日"'
NUM = '#,##0.##;[Red]-#,##0.##;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
FXF = '0.0000;[Red]-0.0000;"-"'

# 利润表的行（店铺损益、月度利润、主体底稿都按这个顺序）
PL_LINES = [('rev', '一、营业收入（净销售额）'), ('cogs', '减：营业成本'), ('gp', '二、毛利'),
            ('fee', '减：平台扣点（佣金、技术服务费）'), ('ad', '　　推广费'), ('ship', '　　快递物流费'), ('sfee', '　　其他店铺费用（包材、运费险…）'),
            ('pen', '　　平台其他扣款（罚款、违约金…）'), ('pinc', '加：平台其他收入（补贴、奖励…）'), ('contrib', '三、店铺利润'),
            ('loss', '减：存货损失（盘亏、报损；盘盈为负）'), ('wage', '　　工资社保'), ('rent', '　　房租水电'), ('office', '　　办公及其他费用'),
            ('tax', '　　税金'), ('fin', '　　财务费用'), ('fx', '　　汇兑损失（收益为负）'), ('oexp', '　　营业外支出'), ('oinc', '加：其他收入'),
            ('pbt', '四、利润总额'), ('it', '减：所得税'), ('np', '五、净利润')]
PLK = [k for k, _ in PL_LINES]
PL_LEAF = ['rev', 'cogs', 'fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'loss', 'wage', 'rent', 'office', 'tax', 'fin', 'fx', 'oexp', 'oinc', 'it']
PL_SIGN = {'rev': 1, 'cogs': -1, 'fee': -1, 'ad': -1, 'ship': -1, 'sfee': -1, 'pen': -1, 'pinc': 1, 'loss': -1, 'wage': -1, 'rent': -1,
           'office': -1, 'tax': -1, 'fin': -1, 'fx': -1, 'oexp': -1, 'oinc': 1, 'it': -1, 'alloc': -1}
SUBTOTALS = {'gp': ['rev', 'cogs'], 'contrib': ['rev', 'cogs', 'fee', 'ad', 'ship', 'sfee', 'pen', 'pinc'],
             'pbt': ['rev', 'cogs', 'fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'loss', 'wage', 'rent', 'office', 'tax', 'fin', 'fx', 'oexp', 'oinc'],
             'np': PL_LEAF}
# 月度利润：选了店铺的时候多一行「分摊的公共费用」（主体层面的费用、存货损失、汇兑按分摊方式分到这家店的）
YD_LINES = PL_LINES[:PLK.index('pbt')] + [('alloc', '减：分摊的公共费用（选了店铺才有）')] + PL_LINES[PLK.index('pbt'):]
YD_SUB = {'gp': SUBTOTALS['gp'], 'contrib': SUBTOTALS['contrib'], 'pbt': SUBTOTALS['pbt'] + ['alloc'], 'np': PL_LEAF + ['alloc']}
ITEM_OF = {v: k for k, v in ITEM_LINE.items()}           # P&L line → 利润表项目 code (资金台帐「费用」)
BELOW = ['wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it']   # lines under 店铺利润 that a store row in 资金台帐 can also carry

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
    s_ = ''
    for k in subs[key]:
        s_ += ('+' if PL_SIGN[k] > 0 else '-') + ref(k)
    return s_.lstrip('+')


class R:
    """ranges of the entry book; each one gets a short defined name (xs_c_net, zj_eff, …) so the formulas stay small."""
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

    def xs(self, k): return self.n('xs', XS, XSc, k, R0, XS1)
    def ck(self, k): return self.n('ck', CK, CKc, k, R0, CK1)
    def zd(self, k): return self.n('zd', ZD, ZDc, k, R0, ZD1)
    def dr(self, k): return self.n('dr', DR, DRc, k, R0, DR1)
    def cg(self, k): return self.n('cg', CG, CGc, k, R0, CG1)
    def kc(self, k): return self.n('kc', KC, KCc, k, R0, KC1)
    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def dz(self, k): return self.n('dz', DZ, DZc, k, R0, DZ1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def fp(self, k): return self.n('fp', FP, FPc, k, R0, FP1)
    def dp(self, k): return self.n('dp', DP, DPc, k, R0, DP1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def sp(self, k): return self.n('sp', SP, SPc, k, R0, SP1)
    def acc(self, k): return self.n('acc', JC, dict(ACCc, co_i=JCh['accco'], type_i=JCh['acctype'], cur_i=JCh['acccur'], rate_u=JCh['accrate']),
                                    k, ACC0, ACC1)
    def co(self, k): return self.n('co', JC, COc, k, CO0, CO1)
    def wh(self, k): return self.n('wh', JC, dict(WHc, co_i=JCh['whco'], type_i=JCh['whtype']), k, WH0, WH1)
    def pf(self, k): return self.n('pf', JC, dict(PFc, reg=JCh['pfreg']), k, PF0, PF1)
    def cat(self, k): return self.n('cat', JC, dict(CATc, type_i=JCh['cattype']), k, CAT0, CAT1)
    def sc(self, k): return self.n('sc', JC, SCc, k, SC0, SC1)
    def cur(self, k): return self.n('cur', JC, dict(CURc, used=JCh['curused']), k, CUR0, CUR1)

    def hl(self, which):
        """the hidden 记账汇率(用) / 月末汇率(用) blocks of 月度汇率: N_MON rows × N_CUR currencies"""
        cols = HL_BU if which == 'b' else HL_EU
        return nm(f'hl_{which}', f"{self.X(HL)}${cols[1]}${R0}:${cols[N_CUR]}${HL1}")

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, row):
        """the hidden helper cells of 基础资料 (AI5 开账日, AI6 分摊码, AI7 宽限天, AI8 最后记录日, AI9 最后月序, AI10 紧张天数, AI11 滞销月数)"""
        return self.cell(JC, HC, row)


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
    """首页 selectors (B4 年份, D4 月份: empty = the year / month of the last row; F4 主体: empty = 全部; H4 店铺: 月度利润 looks at one store)
    and derived cells."""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    inp(ws, 4, 'F')
    inp(ws, 4, 'H')
    s = lambda k: r.setting(k)
    h = lambda ref: f"TRIM('{HOME}'!${ref[0]}${ref[1:]}&\"\")"
    items = [
        ('开账日期', f'=N({r.helper(5)})', DATE),
        ('分摊方式', f'=IF(N({r.helper(6)})=2,2,1)', INT),
        ('宽限天数', f'=N({r.helper(7)})', INT),
        ('最后记录日期', f'=MAX(开账日期,N({r.helper(8)}))', DATE),
        ('最后月序号', f'=MAX(1,N({r.helper(9)}))', INT),
        ('报_紧张天数', f'=N({r.helper(10)})', INT),
        ('报_滞销月数', f'=MAX(1,N({r.helper(11)}))', INT),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(最后记录日期))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(最后记录日期),MONTH(最后记录日期),12))", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('年初日', '=MAX(年初-1,开账日期-1)', DATE),
        ('月序', '=(选年-YEAR(开账日期))*12+选月-MONTH(开账日期)+1', INT),
        ('年初月序', '=月序-选月+1', INT),
        ('本月序', f'=IF(AND(月序>=1,月序<={N_MON}),月序,-1)', INT),            # SUMIFS on 月序 = this (−1 = none)
        ('末序', f'=MAX(0,MIN({N_MON},月序))', INT),                           # cumulative to 月末: 月序 1..末序
        ('月初序', f'=MAX(0,MIN({N_MON},月序-1))', INT),                       # cumulative to 月初 − 1
        ('初序', f'=MAX(0,MIN({N_MON},年初月序-1))', INT),                     # cumulative to 年初 − 1 (0 = 开账那天)
        ('年起序', '=MAX(1,年初月序)', INT),                                   # 本年：月序 年起序..末序
        ('选主体', f"=IF({h('F4')}=\"\",0,IFERROR(MATCH({h('F4')},gsd_clist,0),0))", INT),
        ('主体准则', '=IF(选主体=0,">=0",选主体)', None),
        ('范围', '=IF(选主体=0,"全部主体",INDEX(gsd_clist,选主体))', None),
        ('选店', f"=IF({h('H4')}=\"\",0,IFERROR(MATCH({h('H4')},dpb_name,0),0))", INT),
        ('月度范围', '=IF(选店>0,INDEX(dpb_name,选店)&"（店铺）",范围)', None),
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f'=IF(TRIM({s("name")}&"")="","{CO}",TRIM({s("name")}&""))', None),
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


def krange(rng, base, lo, hi):
    """SUMIFS criteria on a key = base×1000 + 月序: 月序 between lo and hi"""
    return f'{rng},">="&({base})*1000+{lo},{rng},"<="&({base})*1000+{hi}'
