"""A112 报表本共用的：表名、名称登记、录入本的参照、首页选的年月和范围、黄格、人民币大写。
报表本读录入本只用镜像（隐藏的表一行对录入本一行，一格一格直接参照：WPS、Excel 在录入本关着时也照快取算；
SUMIFS 直接读关着的录入本会是 #VALUE!），计算都在报表本自己的镜像和底稿上。"""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.styles import Alignment, Border, Font
from openpyxl.formatting.rule import FormulaRule
from common import *
from layout112 import *
from calc112 import esc, tr, check_name, mon, chooser

HOME, LR, YL, ZC, DC, TZB, ZZ, KH, YS, YF, WB, DZ, SJ, ZJR, SM_, FYM, SMS = (
    '首页', '利润表', '月度利润', '资产负债表', '单车利润', '车辆台账', '证照提醒', '客户统计', '应收账款', '应付账款', '外部车结算', '往来对账单',
    '司机汇总', '资金日记账', '商贸汇总', '费用明细', '使用说明')
LB, MLY, MFY, MZJ, MXB, MD, CLD, WLD, RYD, ZHD, TXD, DZD, TZD, HWD = (
    '列表', '拉运镜像', '费用镜像', '资金镜像', '小表镜像', '月度底稿', '车辆底稿', '往来底稿', '人员底稿', '账户底稿', '提醒底稿', '对账底稿',
    '台账底稿', '货物底稿')
VISIBLE = [HOME, LR, YL, ZC, DC, TZB, ZZ, KH, YS, YF, WB, DZ, SJ, ZJR, SM_, FYM, SMS]
HIDDEN = [LB, MLY, MFY, MZJ, MXB, MD, CLD, WLD, RYD, ZHD, TXD, DZD, TZD, HWD]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)

DATE_CN = 'yyyy"年"m"月"d"日"'
MON_CN = 'yyyy"年"m"月"'
MONEY = '#,##0.00;[Red]-#,##0.00;0.00'
MONEYZ = '#,##0.00;[Red]-#,##0.00;"-"'
QTYZ = '#,##0.00;[Red]-#,##0.00;"-"'
CNT = '#,##0;[Red]-#,##0;"-"'
PCTZ = '0.0%;[Red]-0.0%;"-"'
GEN = 'General'
RANGES = ['本月', '本年', '开账以来']

N_LIST = 60 if SMALL else 1500         # 往来对账单最多列几行
N_TLIST = 60 if SMALL else 800         # 车辆台账最多列几行
N_JLIST = 60 if SMALL else 1500        # 资金日记账明细最多几行
N_ZLIST = 40 if SMALL else 300         # 证照提醒最多几行
N_GOODS = 10 if SMALL else 40          # 商贸汇总最多几种货物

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


def listing(ws, r0, n, cum, hc, specs, fmt_rows=None):
    """k-th row (r0 + k − 1) shows the row whose running count `cum` reaches k. specs: (col, fn(idx) → formula body, fmt)."""
    for k in range(1, n + 1):
        x = r0 + k - 1
        helper(ws, x, hc, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hc}{x}'
        for col_, fn, fmt in specs:
            c = ws.cell(x, CI(col_), f'=IF({i}=0,"",{fn(i)})')
            c.number_format = fmt
            c.font = F_AUTO
    ws.column_dimensions[hc].hidden = True
