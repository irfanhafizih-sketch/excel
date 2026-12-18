"""报表本共用的：表名、名称登记、录入本的参照、首页选的年月、黄格、清单。
报表本读录入本只用镜像（隐藏的表一行对录入本一行，按位置读：INDEX(src_<第几张表>_<栏>, ROW()+偏移)），计算都在报表本自己的镜像和底稿上；
单个的设置、规则、红字数读录入本隐藏的【提示文字】D 栏（固定的格子，基础资料插行也不会跑掉）。
每张镜像最后一行是「▲ 到这里为止」：镜像各栏的名称都包含这一行，在它上面插入复制的行，名称跟着变长（报表本扩容）。"""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.styles import Alignment, Border
from openpyxl.formatting.rule import FormulaRule
from common import *
from layoutyc import *
from calcyc import esc, tr, check_name, chooser

HOME, LR, BK, BS, XL, BL, JY, YJ, GZH, JXC, ZLH, WL, ZJH, FYM, KMB, PZL, PZ, SM = (
    '首页', '利润表', '板块利润', '资产负债表', '现金流量表', '财务比率', '经营分析', '员工业绩', '工资汇总', '进销存', '租赁汇总',
    '往来余额', '资金汇总', '费用明细', '科目余额表', '凭证列表', '记账凭证', '使用说明')
LBR, MZD = '列表', '主档镜像'
MIRROR = {ZJ: '资金镜像', XS: '销售镜像', ZL: '租赁镜像', CG: '采购镜像', TZ: '调整镜像', ZC: '资产镜像', FY: '费用镜像',
          WT: '往来调整镜像', GZ: '工资镜像', SG: '手工镜像'}
CHD, YGD, YDD, WLD, ZHD, KMD, PZD = '存货底稿', '员工底稿', '月度底稿', '往来底稿', '账户底稿', '科目底稿', '凭证底稿'
VISIBLE = [HOME, LR, BK, BS, XL, BL, JY, YJ, GZH, JXC, ZLH, WL, ZJH, FYM, KMB, PZL, PZ, SM]
HIDDEN = [LBR, MZD] + [MIRROR[s] for s in LIGHT] + [CHD, YGD, YDD, WLD, ZHD, KMD, PZD]
REPORT_SHEETS = VISIBLE + HIDDEN
assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS)

DATE_CN = 'yyyy"年"m"月"d"日"'
MON_CN = 'yyyy"年"m"月"'
MONEYZ = '#,##0.00;[Red]-#,##0.00;"-"'
MONEYB = '#,##0.00;[Red]-#,##0.00;;@'          # 0 shows nothing
CNT = '#,##0;[Red]-#,##0;"-"'
PCTZ = '0.0%;[Red]-0.0%;"-"'
GEN = 'General'
QTYZ = '#,##0.##;[Red]-#,##0.##;"-"'
SENT = '▲ 到这里为止（要加长：选中上面一行复制，在这一行插入复制的单元格）'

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

    def src(self, sheet, col_):
        """the defined name of a column of an entry sheet, rows 1 .. SRC_N (read by position)"""
        name = f'src_{SHEET_NO[sheet]}_{col_}'
        nm(name, f"{self.X(sheet)}${col_}$1:${col_}${SRC_N}")
        return name

    def exp(self, item):
        from entryyc import EXP
        return f"{self.X(MSG)}$D${EXP[item]}"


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


def top(ws, title_text, last, note_text, note_h=44):
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)


def cf_first(ws):
    """LibreOffice uses only the first conditional format of a cell: the colour rules go before the border-only list rules."""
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


def kmk(key, aux='0'):
    """科目键 of a 科目 key (layoutyc.KM) + an auxiliary number"""
    return f'({K[key]}*{E4}+{aux})' if aux != '0' else str(K[key] * E4)
