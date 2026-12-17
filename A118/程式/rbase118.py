"""A118 报表本（第二版）共用的：表名、名称登记、录入本的参照、首页选的年月、黄格、人民币大写、清单。
报表本读录入本只用镜像（隐藏的表一行对录入本一行），计算都在报表本自己的镜像和底稿上。轻量版（她 12-17 的模板）：录入的表（资金流水、
结算单导入…）的镜像按位置读：INDEX(录入本那一栏, ROW()+2)，那一栏用名称 src_<第几张表>_<栏>（录入本插行、删行，位置不会跑掉），
这一行的「有内容」是 0 就不读；基础资料、往来单位这些主档照样一格一格直接参照。"""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.styles import Alignment, Border, Font
from openpyxl.formatting.rule import FormulaRule
from common import *
from layout118 import *
from calc118 import esc, tr, check_name, mon, chooser

HOME, SZ, ZR, SN, LR, ZC, JY, DC, DCM, HK, YSR, KD, YF, GDZ, WJ, GL, TC, GZH, FP, FYM, ZJH, KCB, SM = (
    '首页', '收支明细表', '资金日报', '收支年表', '利润表', '资产负债表', '经营分析', '单车利润', '单车明细', '维修单回款', '应收账款',
    '客户对账单', '应付账款', '供应商对账单', '往来借款', '保险管理费', '员工提成', '工资汇总', '发票跟踪', '费用明细', '资金汇总', '配件库存',
    '使用说明')
LBR, MZJ, MJS, MXB, MFP, MZD, DDG, MDG, GLD, WLD, ZHD, DZD = (
    '列表', '流水镜像', '结算镜像', '小表镜像', '发票镜像', '主档镜像', '维修单底稿', '月度底稿', '管理费底稿', '往来底稿', '账户底稿', '对账底稿')
VISIBLE = [HOME, SZ, ZR, SN, LR, ZC, JY, DC, DCM, HK, YSR, KD, YF, GDZ, WJ, GL, TC, GZH, FP, FYM, ZJH, KCB, SM]
HIDDEN = [LBR, MZJ, MJS, MXB, MFP, MZD, DDG, MDG, GLD, WLD, ZHD, DZD]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)

DATE_CN = 'yyyy"年"m"月"d"日"'
MON_CN = 'yyyy"年"m"月"'
MONEY = '#,##0.00;[Red]-#,##0.00;0.00'
MONEYZ = '#,##0.00;[Red]-#,##0.00;"-"'
MONEYB = '#,##0.00;[Red]-#,##0.00;;@'          # 0 shows nothing
CNT = '#,##0;[Red]-#,##0;"-"'
PCTZ = '0.0%;[Red]-0.0%;"-"'
GEN = 'General'

N_ORD = 150 if SMALL else 4000         # 维修单底稿最多几张单（结算单计入的）
N_OLIST = 100 if SMALL else 2000       # 维修单回款最多列几行
N_STMT = 80 if SMALL else 1500         # 对账单最多列几行
N_MLIST = 80 if SMALL else 1500        # 收支明细表下面最多列几笔流水
N_TLIST = 60 if SMALL else 600         # 员工提成③最多列几张单
N_PLIST = N_DW                         # 应收、应付账款最多列几家
N_INS = 20 if SMALL else 40            # 保险管理费：最多几家保险公司（管理费底稿每家开账起每个月一行）
N_CARL = 80 if SMALL else 1000         # 单车利润①最多几辆车
N_CDL = 30 if SMALL else 100           # 单车利润②③④一辆车最多列几行
N_DLIST = 60 if SMALL else 300         # 资金日报②那一天最多列几笔
N_FPU = 30 if SMALL else 150           # 发票跟踪①②最多几家
N_RLIST = 60 if SMALL else 500         # 发票跟踪③④一家最多列几笔

NAMES = {}
ROWS = {}
PRINT = {}


def nm(name, ref):
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
    low = {k.lower(): k for k in NAMES}
    assert name.lower() not in low or low[name.lower()] == name, ('名称只差大小写（Excel 当成同一个）', name)
    check_name(name)
    NAMES.setdefault(name, ref)
    return name


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


class R:
    """cells of the entry book ('[1]表'! when ext, plain '表'! in the merged check book)"""
    def __init__(self, ext):
        self.ext = ext

    def X(self, sheet):
        return f"'[1]{sheet}'!" if self.ext else f"'{sheet}'!"

    def cell(self, sheet, col_, row):
        return f"{self.X(sheet)}${col_}${row}"

    def src(self, sheet, col_):
        """the defined name of a whole column of a trimmed entry sheet, rows 1 .. the last row the report reads (轻量版：按位置读)"""
        name = f'src_{SHEET_NO[sheet]}_{col_}'
        nm(name, f"{self.X(sheet)}${col_}$1:${col_}${CAP1[sheet]}")
        return name

    def setting(self, k):
        return self.cell(JC, 'B', SET[k])

    def hc(self, name):
        return self.cell(JC, HC, 5 + HC_ITEMS.index(name))


def hidden_names(ws, items, col_label, col_value, row0=2):
    for i, (name, f, fmt) in enumerate(items):
        rr = row0 + i
        helper(ws, rr, col_label, name)
        helper(ws, rr, col_value, f, fmt)
        nm(name, f"'{ws.title}'!${col_value}${rr}")


def jump(ws, row, col_, text, target):
    c = ws.cell(row, CI(col_), text)
    c.hyperlink = f'#{target}'
    c.font = F_LINK
    return c


def section_jumps(ws, col0=6, far=60):
    """long sheets (a later section starts below row `far`): on the first section's title row, links 跳到② 跳到③ … from column col0
    (one per column) to the other sections (titles ①…⑨ in column A)"""
    secs = [(r, ws.cell(r, 1).value) for r in range(3, ws.max_row + 1)          # 第 1、2 行是标题和说明
            if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value[:1] in '①②③④⑤⑥⑦⑧⑨']
    if len(secs) < 2 or secs[-1][0] <= far:
        return
    from openpyxl.cell.cell import MergedCell
    r0, col = secs[0][0], col0
    for r, v in secs[1:]:
        while isinstance(ws.cell(r0, col), MergedCell) or ws.cell(r0, col).value not in (None, ''):
            col += 1                                   # 这一列在这一栏有东西（合并的、说明）：往右找空的格子
        jump(ws, r0, CL(col), '跳到' + v[:1], f"'{ws.title}'!A{r}")
        col += 1


def sel(ws, ref, fmt=None):
    """yellow selector cell"""
    c = ws[ref]
    c.font, c.fill, c.border = F_INPUT, fill('FFFFFF00'), BORDER
    c.alignment = A_VC
    if fmt:
        c.number_format = fmt
    return c


def label(ws, ref, text, bold=False, right=True):
    c = ws[ref]
    c.value = text
    c.font = F_TOTAL if bold else F_PLAIN
    c.alignment = Alignment(horizontal='right' if right else 'left', vertical='center', wrap_text=False)
    return c


NO_BORDER = Border()


def mi_of(year, month):
    """月序 of a year and month (开账那个月＝1)"""
    return f'(({year}-YEAR(报开账日))*12+{month}-MONTH(报开账日)+1)'


def between(rng, a, b):
    """criteria pair: 月序 between a and b"""
    return f'{rng},">="&{a},{rng},"<="&{b}'


def upto(rng, t):
    """criteria pair: 月序 1..t"""
    return f'{rng},">=1",{rng},"<="&{t}'


def lined(ws, cond_col, r0, r1, c0, c1):
    """borders only on the rows a list shows (cond_col of the row is not empty)"""
    ws.conditional_formatting.add(f'{c0}{r0}:{c1}{r1}', FormulaRule(formula=[f'${cond_col}{r0}<>""'], border=BORDER))


def page(ws, landscape=True, rows=None, area=None):
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    if rows:
        ws.print_title_rows = rows
    if area:
        PRINT[ws.title] = area


def div(a, b):
    return f'IF(ABS({b})<0.000001,"",({a})/({b}))'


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


def kth(k, cum):
    """the row whose running count `cum` reaches k (0: none); the count's last cell (name cum_n) skips the MATCH below the list"""
    return f'IF({k}>{cum}_n,0,IFERROR(MATCH({k},{cum},0),0))'


def listing(ws, r0, n, cum, hc, specs):
    """k-th row (r0 + k − 1) shows the row whose running count `cum` reaches k. specs: (col, fn(idx) → formula body, fmt)."""
    for k in range(1, n + 1):
        x = r0 + k - 1
        helper(ws, x, hc, f'={kth(k, cum)}', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            c = ws.cell(x, CI(col_), f'=IF({i}=0,"",{fn(i)})')
            c.number_format = fmt
            c.font = F_AUTO
    ws.column_dimensions[hc].hidden = True


def cf_first(ws):
    """LibreOffice uses only the first conditional format of a cell: the colour rules (added after the list borders) go first.
    Each rule keeps its own range; the order of the list is the priority."""
    cf = ws.conditional_formatting
    rules = []
    for rng_ in list(cf):
        for rule in rng_.rules:
            rules.append((str(rng_.sqref), rule))
    if not rules:
        return
    border_only = [(s_, r_) for s_, r_ in rules if r_.dxf is not None and r_.dxf.border is not None and r_.dxf.fill is None
                   and r_.dxf.font is None]
    others = [(s_, r_) for s_, r_ in rules if (s_, r_) not in border_only]
    from openpyxl.formatting.formatting import ConditionalFormattingList
    ws.conditional_formatting = ConditionalFormattingList()
    for i, (s_, r_) in enumerate(others + border_only, 1):
        r_.priority = i
        ws.conditional_formatting.add(s_, r_)
