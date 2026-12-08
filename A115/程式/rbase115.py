"""Shared pieces of the report book: sheet names, short names for the entry-book ranges ([1] 录入本) and the order book ([2] 订单本),
首页 selectors (年 B4, 月 D4), 利润表 lines. 售电 (sd) and 平台统计 (pt) are local sheets now (售电底稿, 订单镜像): the platform orders of
the order book plus the 售电登记 rows of the entry book, laid out like the A096 售电登记 / 平台统计 so the rest of the report is unchanged."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout115 import *
from calc115 import esc, tr, chooser, check_name, rate_of

HOME, LR, ZCB, KB, CD, DJS, DS, DC, ZL, YC, GD_, HTR, FYM, ZJH, ZJM, SM = (
    '首页', '利润表', '资产负债表', '经营看板', '车队对账', '电价计算', '电损分析', '度电成本', '往来账龄', '资金预测', '股东投入', '合同汇总',
    '费用明细', '资金汇总', '折旧摊销', '使用说明')
KMB, MXZ, PZL, PZ, DKM = ('科目余额表', '明细账', '凭证列表', '记账凭证', '贷款明细')
FPG, KHF, QGF, WXD = ('峰平谷月度分析', '客户分析', '充电枪分析', '微信对账')
YDD, WLG, ZCD, ZHD, LBD = ('月度底稿', '往来底稿', '资产底稿', '账户底稿', '类别底稿')
DKD, QCD, KMD, PZD, MXD = ('贷款底稿', '期初底稿', '科目底稿', '凭证底稿', '明细底稿')
SDD, OBM = ('售电底稿', '订单镜像')
VISIBLE = [HOME, LR, ZCB, KMB, MXZ, PZL, PZ, KB, FPG, KHF, QGF, WXD, CD, DJS, DS, DC, ZL, DKM, YC, GD_, HTR, FYM, ZJH, ZJM, SM]
HIDDEN = [OBM, SDD, YDD, WLG, ZCD, ZHD, LBD, DKD, QCD, KMD, PZD, MXD]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)
assert not set(REPORT_SHEETS) & {OG, OJ, OT, OH}
LOCAL = {SDD, OBM}                     # the 'sd' / 'pt' sources are local sheets of the report book
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5)
# ---------------------------------------------------------------- 订单镜像（订单本 [2] 的订单汇总、绑定、充电枪，一格一格照抄；再按开账算月序）
from order115 import (MKEYS as OB_MKEYS, MC as OB_MC, DC as OB_DC, CLC as OB_CLC, GLC as OB_GLC, n_days, D0 as OB_D0, BMEAS, GMEAS)
OB_ND = n_days(OB_START)
OBM_MIRROR = ['md', 'has', 'ok', 'hr', 'hn', 'over', 'nall', 'nsx', 'nwx', 'other', 'kwh', 'kj', 'kp', 'kf', 'kv', 'kd', 'mins', 'amt',
              'disc', 'fe', 'fs', 'amt_sx', 'disc_sx', 'fe_sx', 'fs_sx', 'kwh_sx', 'amt_wx', 'disc_wx', 'fe_wx', 'fs_wx', 'kwh_wx', 'paid_wx',
              'fee', 'ub_n', 'ub_amt', 'ub_disc', 'ub_fe', 'ub_fs', 'ub_kwh', 'ug_n', 'ug_kwh', 'ug_amt', 'oth_n', 'oth_amt']
# 月表：o_* 照抄；mi、ok 按开账算；kj～paid 是 A096 平台统计的栏位（kv＝谷＋深谷）
OBM_MKEYS = ([f'o_{k}' for k in OBM_MIRROR] + ['me', 'mi', 'ok', 'kj', 'kp', 'kf', 'kv', 'kwh', 'fee_e', 'fee_s', 'coupon', 'dother', 'paid'])
OBM_BKEYS = ['bname', 'bunit', 'bok', 'bp']                     # 客户绑定：集团名称、往来单位、有效、往来单位序（报表本找的）
OBM_GKEYS = ['gno', 'gname', 'gtype', 'gkw', 'gok']             # 充电枪
OBM_DKEYS = ['d', 'wx', 'nwx', 'fee', 'mi']                     # 每天的微信
OBM_LKEYS = ['gi', 'md', 'mi'] + GMEAS                          # 充电枪长表
_spec = ([(k, k) for k in OBM_MKEYS] + [('_1', '')] + [(k, k) for k in OBM_BKEYS] + [('_2', '')] + [(k, k) for k in OBM_GKEYS]
         + [('_3', '')] + [(f'd_{k}', k) for k in OBM_DKEYS] + [('_4', '')] + [(f'l_{k}', k) for k in OBM_LKEYS])
OBMc = cols_of(_spec)
# ---------------------------------------------------------------- 售电底稿（跟 A096 售电登记一样的栏位：报表本的凭证、往来、利润表照用）
# 行：① 平台授信（客户长表 N_CL 行）② 微信（每个月一行）③ 微信手续费（每个月一行）④ 没绑定的授信（每个月一行）⑤ 录入本的售电登记
SD_P0 = D0
SD_W0 = SD_P0 + N_CL
SD_F0 = SD_W0 + N_MON
SD_U0 = SD_F0 + N_MON
SD_M0 = SD_U0 + N_MON
N_SDD = N_CL + 3 * N_MON + N_SD
SDD1 = D0 + N_SDD - 1
SDD_KEYS = (['src', 'b', 'bname', 'md', 'mr', 'party', 'period', 'memo', 'kwh', 'order', 'fee_e', 'fee_s', 'disc', 'ae', 'as_', 'bnow', 'du', 'mi',
             'p_i', 'ok', 'sk', 'pk', 'bk', 'vk'] + [f'k{s}' for s in SD_SLOTS] + [f'm{s}' for s in SD_SLOTS] + [f'v{s}' for s in SD_SLOTS]
            + ['wk', 'wfee', 'ck', 'amt', 'rv', 'n_sx', 'n_wx', 'amt_wx', 'kwh_wx', 'fs_wx', 'paid_wx', 'kwh_sx', 'fs_sx'])
SDDc = cols_of([(k, k) for k in SDD_KEYS])
DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
NUM = '#,##0.##;[Red]-#,##0.##;"-"'
KWH = '#,##0.00;[Red]-#,##0.00;"-"'
RATE = '0.00%;[Red]-0.00%;"-"'
UNIT = '#,##0.00;[Red]-#,##0.00;"-"'
UPRICE = '#,##0.0000;[Red]-#,##0.0000;"-"'
PRICE6 = '0.000000;[Red]-0.000000;"-"'
GEN = 'General'

# 利润表（含税：收入、成本都按含税金额，交的增值税记税金及附加）
PL_LINES = [('re', '售电收入—电费'), ('rs', '售电收入—服务费'), ('rm', '主营业务收入—其他（手工凭证）'), ('ro', '其他业务收入（场地租金、服务管理费）'),
            ('rev', '一、营业收入'),
            ('ce', '购电成本—电度电费'), ('cb', '购电成本—基本电费'), ('cd', '折旧摊销（计入营业成本）'),
            ('co', '其他营业成本（运维、高压线路租金、平台软件…）'), ('cogs', '二、营业成本'), ('gp', '三、毛利'),
            ('et', '税金及附加（含交的增值税）'), ('es', '销售费用'), ('ea', '管理费用'), ('ef', '财务费用（手续费、借款利息－利息收入）'), ('op', '四、营业利润'),
            ('o1', '加：其他收益（补贴）'), ('o2', '加：营业外收入'), ('o3', '加：资产处置收益（损失为负）'), ('o5', '减：营业外支出'),
            ('pbt', '五、利润总额'), ('it', '减：所得税费用'), ('np', '六、净利润')]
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
    """ranges of the entry book; each one gets a short defined name (zj_net, sd_re, …) so the formulas stay small."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext and sheet not in LOCAL else f"'{sheet}'!"

    def O(self, sheet):
        """the order book ([2])"""
        return f"'[2]{sheet}'!" if self.ext else f"'{sheet}'!"

    def ocell(self, sheet, col_, row):
        return f"{self.O(sheet)}${col_}${row}"

    def c(self, sheet, col_, r0, r1):
        return f"{self.X(sheet)}${col_}${r0}:${col_}${r1}"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def n(self, prefix, sheet, cols, k, r0, r1):
        return nm(f'{prefix}_{k}', self.c(sheet, cols[k], r0, r1))

    def zj(self, k): return self.n('zj', ZJ, ZJc, k, R0, ZJ1)
    def sd(self, k): return self.n('sd', SDD, SDDc, k, D0, SDD1)            # 售电底稿（平台订单＋售电登记）
    def sdr(self, k): return self.n('sdr', SD, SDc, k, R0, SD1)            # 录入本的售电登记本身
    def pt(self, k): return self.n('pt', OBM, OBMc, k, D0, D0 + N_MON - 1)  # 订单镜像：每个月的平台统计
    def gj(self, k): return self.n('gj', GJ, GJc, k, R0, GJ1)
    def dj(self, k): return self.n('dj', DJ, DJc, k, R0, DJ1)
    def zc(self, k): return self.n('zc', ZC, ZCc, k, R0, ZC1)
    def ht(self, k): return self.n('ht', HT, HTc, k, R0, HT1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def km(self, k): return self.n('km', KM, KMc, k, R0, KM1)
    def ln(self, k): return self.n('ln', LN, LNc, k, R0, LN1)
    def sg(self, k): return self.n('sg', SG, SGc, k, R0, SG1)
    def acc(self, k): return self.n('acc', JC, dict(ACCc, type_i=JCh['acctype'], first=JCh['accfirst'], km=JCh['acckm']), k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, dict(CATc, type_i=JCh['cattype'], first=JCh['catfirst'], lf=JCh['catlf'], kmi=JCh['catkm'],
                                                    pl=JCh['catpl'], gsi=JCh['catgs']), k, CAT0, CAT1)

    def blk(self, sheet, cols, keys, r0, r1, name):
        """a block of adjacent columns (the voucher slots k1..k3 / v1..v3 / m1..m3) under one short name"""
        a, b = cols[keys[0]], cols[keys[-1]]
        assert col_no(b) - col_no(a) == len(keys) - 1, (name, keys)
        return nm(name, f"{self.X(sheet)}${a}${r0}:${b}${r1}")

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (Y5 开账日 …)"""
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
        ('报_总功率', f'=N({r.helper("总功率")})', INT),
        ('报_电损提醒', f'=N({r.helper("电损提醒")})', '0.0000'),
        ('报_桩数', f'=N({s("nf")})+N({s("ns")})', INT),
        ('最后记录日期', f'=MAX(开账日期,N({r.helper("最后记录日")}),obm_last)', DATE),
        ('最后月序号', f'=MIN({N_MON},MAX(1,N({r.helper("最后月序")}),(YEAR(最后记录日期)-YEAR(开账日期))*12+MONTH(最后记录日期)-MONTH(开账日期)+1))', INT),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),YEAR(最后记录日期))", INT),
        ('选月', f"=IF(ISNUMBER('{HOME}'!$D$4),MIN(12,MAX(1,INT('{HOME}'!$D$4))),IF(选年=YEAR(最后记录日期),MONTH(最后记录日期),12))", INT),
        ('年初', '=DATE(选年,1,1)', DATE),
        ('月初', '=DATE(选年,选月,1)', DATE),
        ('月末', '=DATE(选年,选月+1,0)', DATE),
        ('当月天数', '=DAY(月末)', INT),
        ('月序', '=(选年-YEAR(开账日期))*12+选月-MONTH(开账日期)+1', INT),
        ('年初月序', '=月序-选月+1', INT),
        ('本月序', f'=IF(AND(月序>=1,月序<={N_MON}),月序,-1)', INT),            # SUMIFS on 月序 = this (−1 = none)
        ('末序', f'=MAX(0,MIN({N_MON},月序))', INT),                           # cumulative to 月末: 月序 1..末序
        ('月初序', f'=MAX(0,MIN({N_MON},月序-1))', INT),                       # cumulative to 月初 − 1
        ('初序', f'=MAX(0,MIN({N_MON},年初月序-1))', INT),                     # cumulative to 年初 − 1 (0 = 开账那天)
        ('年起序', '=MAX(1,年初月序)', INT),                                   # 本年：月序 年起序..末序
        ('期间', '=选年&"年"&选月&"月"', None),
        ('公司名', f'=IF(TRIM({s("name")}&"")="","充电站",TRIM({s("name")}&""))', None),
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


def cum_sum(name):
    """sum of a 月度底稿 column from 开账 to the selected month"""
    return f'SUMIFS({name},ydd_m,"<="&末序)'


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


SRC = ('zj', 'sd', 'gj', 'zc', 'sg')       # sources of voucher lines (slot blocks in the entry book)


def src_blocks(r):
    """short names of the voucher slot blocks: kz_xx (科目序×1000＋辅助序), mz_xx (月序), vz_xx (金额, 借正贷负)"""
    out = []
    for s_, sheet, cols, slots, r0, r1 in (('zj', ZJ, ZJc, ZJ_SLOTS, R0, ZJ1), ('sd', SDD, SDDc, SD_SLOTS, D0, SDD1),
                                           ('gj', GJ, GJc, GJ_SLOTS, R0, GJ1), ('zc', ZC, ZCc, ZC_SLOTS, R0, ZC1)):
        k = r.blk(sheet, cols, [f'k{x}' for x in slots], r0, r1, f'kz_{s_}')
        m = r.blk(sheet, cols, [f'm{x}' for x in slots], r0, r1, f'mz_{s_}')
        v = r.blk(sheet, cols, [f'v{x}' for x in slots], r0, r1, f'vz_{s_}')
        out.append((k, m, v))
    out.append((nm('kz_sg', r.c(SG, SGc['lk'], R0, SG1)), nm('mz_sg', r.c(SG, SGc['m'], R0, SG1)), nm('vz_sg', r.c(SG, SGc['val'], R0, SG1))))
    return out


def lsum(blocks, lo, hi, mcrit, vcrit=None):
    """sum of the voucher lines whose key is lo..hi and month meets mcrit (one criterion '"<="&n' / 'n', or a list of them),
    optionally only debits (vcrit '>0') / credits ('<0')"""
    mc = mcrit if isinstance(mcrit, (list, tuple)) else [mcrit]
    out = []
    for k, m, v in blocks:
        crit = ''.join(f',{m},{x}' for x in mc) + (f',{v},"{vcrit}"' if vcrit else '')
        out.append(f'SUMIFS({v},{k},">="&{lo},{k},"<="&{hi}{crit})')
    return '+'.join(out)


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
