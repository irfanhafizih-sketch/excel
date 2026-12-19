"""Shared pieces of the report book (A114-3_报表本.xlsx): sheet names, short names for the entry-book ranges ([1] 录入本), cells of the
order book ([2] 订单本, read only through the mirrors of 站点矩阵 / 月度底稿), 首页 selectors (年 B4, 月 D4, 站点报表期间 F4), 利润表 lines."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout114 import *
from calc114 import esc, tr, chooser, check_name, rate_of

HOME, ZLR, LR, ZCB, JY, FS, QK, QS, DF, CDZ, PTD, ZL, ZJH, FYM, ZJM, GD_, SM = (
    '首页', '站点利润表', '利润表', '资产负债表', '站点经营分析', '分时电量分析', '枪口利用率', '站点月度趋势', '电费分析', '场地租金分成', '平台对账',
    '往来账龄', '资金汇总', '费用明细', '折旧摊销', '股东投入', '使用说明')
ZDM, ZDD, YDD, WLG, ZCD, ZHD, LBD = ('站点矩阵', '站点底稿', '月度底稿', '往来底稿', '资产底稿', '账户底稿', '类别底稿')
VISIBLE = [HOME, ZLR, LR, ZCB, JY, FS, QK, QS, DF, CDZ, PTD, ZL, ZJH, FYM, ZJM, GD_, SM]
HIDDEN = [ZDM, ZDD, YDD, WLG, ZCD, ZHD, LBD]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)
assert not set(REPORT_SHEETS) & {OG, OJ, OT, OH}
D0 = 6                   # first data row of the hidden 底稿 sheets (header on row 5); 站点矩阵 row (k, i) = D0 + (k−1)×N_MON + i − 1,
OD0 = 6                  # the same row as 订单本【订单汇总】② (order114.D0 = 6)
DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
NUM = '#,##0.##;[Red]-#,##0.##;"-"'
KWH = '#,##0.00;[Red]-#,##0.00;"-"'
RATE = '0.00%;[Red]-0.00%;"-"'
UPRICE = '#,##0.0000;[Red]-#,##0.0000;"-"'
GEN = 'General'
PERIODS = ['月度', '年度', '累计']           # 首页 F4、电费分析、站点经营分析的期间（以前的写法 本月／本年累计／开账以来 也认）
PERIOD_ALT = {1: ['月度', '本月'], 2: ['年度', '本年累计', '本年'], 3: ['累计', '开账以来']}


def period_code(cell):
    """1 月度 2 年度 3 累计 (the old words 本月 / 本年累计 / 开账以来 too); 0 = empty or a word it does not know"""
    t = f'TRIM({cell}&"")'
    f = '0'
    for k in (3, 2, 1):
        f = 'IF(OR(' + ','.join(f'{t}="{w}"' for w in PERIOD_ALT[k]) + f'),{k},{f})'
    return f

# 利润表（含税内账：收入、成本都按含税金额，交的税记税金及附加）
PL_LINES = [('re', '售电收入（电费，实收）'), ('rs', '服务费收入（实收）'), ('ro', '其他业务收入'), ('rev', '一、营业收入'),
            ('ce', '电费（电费账单）'), ('rent', '场地租金'), ('shr', '场地分成'), ('cd', '折旧摊销（计入营业成本）'),
            ('co', '其他营业成本（运维、材料、平台软件…）'), ('cogs', '二、营业成本'), ('gp', '三、毛利'),
            ('et', '税金及附加'), ('es', '销售费用'), ('ea', '管理费用'), ('ef', '财务费用（手续费－利息收入）'), ('op', '四、营业利润'),
            ('o1', '加：其他收益（补贴）'), ('o2', '加：营业外收入'), ('o3', '加：资产处置收益（损失为负）'), ('o5', '减：营业外支出'),
            ('pbt', '五、利润总额'), ('it', '减：所得税'), ('np', '六、净利润')]
PLK = [k for k, _ in PL_LINES]
SUBT = {'rev', 'cogs', 'gp', 'op', 'pbt', 'np'}
# 利润表每一行（不是小计的）＝站点矩阵、月度底稿的哪几栏（正负）
PL_PARTS = {'re': ['re'], 'rs': ['rs'], 'ro': ['z8'], 'ce': ['ce'], 'rent': ['rent'], 'shr': ['shr'], 'cd': ['d1'], 'co': ['z1'],
            'et': ['z2'], 'es': ['z3', 'd3'], 'ea': ['z4', 'd2'], 'ef': ['z5'], 'o1': ['z9'], 'o2': ['z10'], 'o3': ['gain'], 'o5': ['z6'],
            'it': ['z7']}
PL_SUB = {'rev': '{re}+{rs}+{ro}', 'cogs': '{ce}+{rent}+{shr}+{cd}+{co}', 'gp': '{rev}-{cogs}',
          'op': '{gp}-{et}-{es}-{ea}-{ef}', 'pbt': '{op}+{o1}+{o2}+{o3}-{o5}', 'np': '{pbt}-{it}'}
BASE = ['kwh', 'ord', 'kb', 're', 'rs', 'tot', 'ce', 'rent', 'shr', 'd1', 'd2', 'd3', 'gain'] + [f'z{g}' for g in range(1, 11)]
HRS = '#,##0.0;[Red]-#,##0.0;"-"'
PCT1 = '0.0%;[Red]-0.0%;"-"'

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
    """ranges of the entry book ([1]); each one gets a short defined name (zj_net, gj_amt, …) so the formulas stay small. The order book
    ([2]) is read cell by cell (mirrors)."""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def O(self, sheet):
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
    def sd(self, k): return self.n('sd', SD, SDc, k, R0, SD1)
    def gj(self, k): return self.n('gj', GJ, GJc, k, R0, GJ1)
    def zc(self, k): return self.n('zc', ZC, ZCc, k, R0, ZC1)
    def qc(self, k): return self.n('qc', QC, QCc, k, R0, QC1)
    def dw(self, k): return self.n('dw', DW, DWc, k, R0, DW1)
    def zd(self, k): return self.n('zd', ZD, ZDc, k, R0, ZD1)
    def yw(self, k): return self.n('yw', YW, YWc, k, R0, YW1)
    def acc(self, k): return self.n('acc', JC, dict(ACCc, type_i=JCh['acctype'], first=JCh['accfirst']), k, ACC0, ACC1)
    def cat(self, k): return self.n('cat', JC, dict(CATc, type_i=JCh['cattype'], first=JCh['catfirst'], lf=JCh['catlf'],
                                                    gsi=JCh['catgs']), k, CAT0, CAT1)

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def helper(self, name):
        """the hidden helper cells of 基础资料 (W5 开账日 …)"""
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
    """首页 selectors (B4 年份, D4 月份: empty = the year / month of the last record; F4 站点报表期间: 本月 / 本年累计 / 开账以来, empty =
    本年累计) and the cells worked out from them. 最后记录日期 also counts the last month of the order book that has a list pasted."""
    inp(ws, 4, 'B', None, '0"年"')
    inp(ws, 4, 'D', None, '0"月"')
    inp(ws, 4, 'F', None)
    s = lambda k: r.setting(k)
    hp = lambda k: r.helper(k)
    items = [
        ('开账日期', f'=N({hp("开账日")})', DATE),
        ('报_平台单位序', f'=N({hp("平台单位序")})', INT),
        ('报_分摊方式码', f'=MAX(1,N({hp("分摊方式码")}))', INT),
        ('报_电损提醒', f'=N({hp("电损提醒")})', '0.0000'),
        ('报_默认账期', f'=N({hp("默认账期")})', INT),
        ('订单最后月末', f'=IFERROR(_xlfn.MAXIFS(ydd_ome,ydd_ohas,1),0)', DATE),
        ('订单起始月份', f'=N({r.ocell(OJ, "B", OSET["start"])})', DATE),
        ('最后记录日期', f'=MAX(开账日期,N({hp("最后记录日")}),订单最后月末)', DATE),
        ('最后月序号', f'=MIN({N_MON},MAX(1,(YEAR(最后记录日期)-YEAR(开账日期))*12+MONTH(最后记录日期)-MONTH(开账日期)+1))', INT),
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
        ('选段', f"=IF({period_code(f"'{HOME}'!$F$4")}=0,2,{period_code(f"'{HOME}'!$F$4")})", INT),
        ('段起', '=CHOOSE(选段,IF(本月序<1,1,本月序),年起序,1)', INT),         # 站点报表的期间：月序 段起..段止（段止<段起＝没有）
        ('段止', '=CHOOSE(选段,IF(本月序<1,0,本月序),末序,末序)', INT),
        ('段月数', '=MAX(0,段止-段起+1)', INT),
        ('段天数', f'=IF(段月数=0,0,DATE(YEAR(开账日期),MONTH(开账日期)+段止,1)-DATE(YEAR(开账日期),MONTH(开账日期)+段起-1,1))', INT),
        ('段名', '=CHOOSE(选段,期间,选年&"年1～"&选月&"月",TEXT(开账日期,"yyyy年m月")&"～"&期间)', None),
        ('公司名', f'=IF(TRIM({s("name")}&"")="","{CO_NAME}",TRIM({s("name")}&""))', None),
        ('本年月数', '=MAX(0,末序-年起序+1)', INT),
    ]
    items += [(f'报_{t}价比', f'=N({hp(t + "价比")})', '0.0000') for t in ('尖', '峰', '谷', '深谷')]
    items += [(f'报_{t}时数', f'=N({hp(t + "时数")})', '0.00') for t in ('尖', '峰', '平', '谷')]
    hidden_names(ws, items, 'Y', 'Z')


def local_period(ws, row, prefix, label_col, cell_col, note_col, note_last, name_cols):
    """a yellow cell on a report sheet to pick 月度 / 年度 / 累计 for this sheet only (empty = 首页 F4); the month is 首页 B4 / D4.
    Names: {prefix}段码 段起 段止 段天数 段名 (hidden helper cells in name_cols)."""
    from openpyxl.worksheet.datavalidation import DataValidation
    c = plain(ws, row, label_col, '统计期间（选）：')
    c.font = F_TOTAL
    c.alignment = Alignment(horizontal='right', vertical='center')
    inp(ws, row, cell_col, None)
    d = DataValidation(type='list', formula1='"' + ','.join(PERIODS) + '"', allow_blank=True)
    d.showErrorMessage = True
    d.errorStyle = 'warning'
    d.error = '只能选 月度、年度、累计（空着＝首页 F4 的）'
    ws.add_data_validation(d)
    d.add(f'{cell_col}{row}')
    ref = f"'{ws.title}'!${cell_col}${row}"
    code_ = f'{prefix}段码'
    items = [
        (code_, f'=IF({period_code(ref)}=0,选段,{period_code(ref)})', INT),
        (f'{prefix}段起', f'=CHOOSE({code_},IF(本月序<1,1,本月序),年起序,1)', INT),
        (f'{prefix}段止', f'=CHOOSE({code_},IF(本月序<1,0,本月序),末序,末序)', INT),
        (f'{prefix}段天数', (f'=IF({prefix}段止<{prefix}段起,0,DATE(YEAR(开账日期),MONTH(开账日期)+{prefix}段止,1)'
                          f'-DATE(YEAR(开账日期),MONTH(开账日期)+{prefix}段起-1,1))'), INT),
        (f'{prefix}段名', f'=CHOOSE({code_},期间,选年&"年1～"&选月&"月",TEXT(开账日期,"yyyy年m月")&"～"&期间)', None),
    ]
    hidden_names(ws, items, name_cols[0], name_cols[1])
    t = (f'=IF(AND(TRIM({ref}&"")<>"",{period_code(ref)}=0),"认不出：只能选 月度、年度、累计（现在按首页 F4 的："&{prefix}段名&"）",'
         f'"现在看："&{prefix}段名&"。月度＝首页选的那个月，年度＝那一年 1 月到选的月份，累计＝开账以来；空着＝首页 F4 的。年份、月份在【首页】B4、D4 选。")')
    n = plain(ws, row, note_col, t)
    n.font = F_NOTE
    n.border = Border()
    ws.merge_cells(f'{note_col}{row}:{note_last}{row}')
    cf_bad(ws, f'{note_col}{row}', f'LEFT({note_col}{row},3)="认不出"')
    return code_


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


def seg_sum(name):
    """sum of a 月度底稿 column over the 站点报表期间 (首页 F4)"""
    return f'SUMIFS({name},ydd_m,">="&段起,ydd_m,"<="&段止)'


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
