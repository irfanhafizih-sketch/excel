"""A076 简单版：版面、容量、名称都在这里。一本活页簿，11 张表。"""
from copy import copy
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

FILE = 'A076拼多多核对和利润表.xlsx'
SZ, ZW, YX, FW, GJ, BY, DZ, PC, XS, FD, ZL = ('设置', '账务明细', '营销活动', '服务费', '管家婆销售出库', '博远销售出库', '到账核对', '营销服务费核对', '线上利润表', '分店铺利润表', '总利润表')
H0, T0 = 3, 4                                   # 粘贴表：表头行、第一行数据
CAP = {ZW: 200000, YX: 30000, FW: 50000, GJ: 50000, BY: 50000}       # 能粘多少行（旧版 1 万、3 千、5 千、5 千）
END = {k: H0 + v for k, v in CAP.items()}
LIST, PCN, FCN = 1000, 5000, 5000               # 到账核对显示行数、营销批次、服务费批次
NSHOP = 20
SHOPS = [('聚星环', '聚星环平台店铺', None), ('炫舞数码', '炫舞数码平台店铺', None), ('遥望技科', '遥望技科平台店铺', None),
         ('华塑数码', '华塑数码平台店铺', None), ('电科数码', None, '电科数码店铺333'), ('御飞电子', None, '御飞电子999')]
FY, SR, HK, ZZ = '费用单', '其他收入单', '收款单', '转款单'
CODES = [  # 代码, 业务描述, 单据, 怎么填
    ('0030002', '技术服务费-基础技术服务费', FY, '费用项目：平台技术服务费'),
    ('0030003', '技术服务费-百亿补贴技术服务费', FY, '费用项目：平台技术服务费'),
    ('0040001', '售后费用-小额打款', FY, '费用项目：平台售后费用'),
    ('0040002', '售后费用-售后补偿消费者', FY, '费用项目：平台售后费用'),
    ('0040003', '售后费用-运费补偿', FY, '费用项目：平台售后费用'),
    ('0050002', '服务支出-消费者体验提升计划', FY, '费用项目：消费者体验提升计划'),
    (None, None, FY, '以后有新的扣费，把代码和名称填在这行'), (None, None, FY, '以后有新的扣费，把代码和名称填在这行'),
    ('0030001', '技术服务费-技术服务费（返还）', SR, '收入项目：技术服务费返还'),
    ('0090001', '平台补贴-补贴汇入', SR, '收入项目：平台补贴'),
    ('0130005', '其他收入-申诉补回', SR, '收入项目：申诉补回'),
    (None, None, SR, '以后有新的收入，把代码和名称填在这行'),
    ('0010002', '交易收入-订单收入', HK, '往来单位选这家店铺，账户选店铺余额'),
    ('0010005', '交易收入-优惠券结算', HK, '跟订单收入合在一张收款单'),
    ('0020002', '交易退款-订单退款', HK, '从收款金额里减掉'),
    ('0020005', '交易退款-优惠券结算', HK, '从收款金额里减掉'),
    ('0080001', '提现-提现申请', ZZ, '店铺余额 → 银行'),
    ('0070001', '转账-店铺保证金', ZZ, '店铺余额 ↔ 店铺保证金'),
    ('0070002', '转账-活动保证金', ZZ, '店铺余额 ↔ 活动保证金'),
    (None, None, ZZ, '以后有新的转账，把代码和名称填在这行'),
]
NF, NS, NH, NZ = 8, 4, 4, 4                    # 费用、收入、货款、转账 各几行
COSTS = ['房租', '水电物业', '工资', '社保公积金', '快递物流', '包装耗材', '多多推广/广告', '办公费', '通讯网络', '交通差旅', '业务招待', '维修费', '银行手续费', '税费', '其他费用', None, None]
INCOME = ['其他收入', None, None, None]

# ---- 设置 表的行号
R_CHK, R_SHOP, R_CODE = 11, 21, 46              # 三块的表头行
S0, S1 = R_SHOP + 1, R_SHOP + NSHOP
C0, C1 = R_CODE + 1, R_CODE + len(CODES)
sz = lambda col, a=S0, b=S1: f'{SZ}!${col}${a}:${col}${b}'
SN, SG, SB, SMIN, SMAX = sz('A'), sz('B'), sz('C'), sz('I'), sz('L')
rg = lambda sh, col, a=H0: f'{sh}!${col}${a}:${col}${END[sh]}'
# 只算到最后一行有资料的地方：预先铺好公式的空行不参加查找（设置 M 列记着每张表算到第几行）
NROW = {k: f'{SZ}!$M${R_CHK+1+i}' for i, k in enumerate((ZW, YX, FW, GJ, BY))}
dy = lambda sh, col: f'{sh}!${col}${H0}:INDEX({rg(sh, col)},{NROW[sh]})'
LA, LB, LC, LD, LF, LG, LH, LI, LJ, LK, LL = (dy(ZW, c) for c in 'ABCDFGHIJKL')      # I 货款、J 年月＋代码、K 净额、L 百亿费：都是数字；拿来配对的只能是粘进来的原始栏或数字栏
GK, GM, GN = dy(GJ, 'P'), dy(GJ, 'M'), dy(GJ, 'N')
BK, BG, BC = dy(BY, 'T'), dy(BY, 'G'), dy(BY, 'S')

FN = '微软雅黑'
fill = lambda c: PatternFill('solid', fgColor='FF' + c)
NAVY, BLUE, GREEN, GREY, NOTE, IN, AUTO, SUB, KEY = (fill(c) for c in ('1F3864', '1F4E79', '30561E', '7F7F7F', 'FFF7E6', 'FFF9DB', 'F2F2F2', 'E8EEF7', 'FFE699'))
_s = Side(style='thin', color='FFBFBFBF')
BOX = Border(left=_s, right=_s, top=_s, bottom=_s)
MON = '#,##0.00;[Red]-#,##0.00;"-"'
CNT = '#,##0;[Red]-#,##0;"-"'
PCT = '0.0%;[Red]-0.0%;"-"'
DAY = 'yyyy-mm-dd;;'
ft = lambda size=10, bold=False, color=None: Font(name=FN, size=size, bold=bold, color='FF' + color if color else None)
al = lambda h='left', wrap=False, indent=0: Alignment(horizontal=h, vertical='center', wrap_text=wrap, indent=indent)


def put(ws, a, v, fmt=None, h='left', bold=False, bg=None, color=None, box=True, size=10, wrap=False, indent=0):
    c = ws[a] if isinstance(a, str) else ws.cell(*a)
    c.value = v; c.font = ft(size, bold, color); c.alignment = al(h, wrap, indent or int(h == 'left' and box))
    if fmt: c.number_format = fmt
    if bg: c.fill = bg
    if box: c.border = BOX
    return c


def head(ws, a, v, bg=BLUE):
    return put(ws, a, v, h='center', bold=True, bg=bg, color='FFFFFF', wrap=True)


class Stamp:
    """同一种样式只做一次，几万格也快"""
    def __init__(self, ws): self.ws, self.k = ws, {}

    def __call__(self, r, c, v, key, **kw):
        cell = self.ws.cell(r, c)
        if key in self.k:
            cell.value = v; cell._style = copy(self.k[key]); return cell
        put(self.ws, (r, c), v, **kw); self.k[key] = copy(cell._style)
        return cell


def sheet(wb, name, title, note, widths, tab, note_h=24, freeze=None):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False; ws.sheet_properties.tabColor = 'FF' + tab
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[CL(i)].width = w
        ws.cell(1, i).fill = NAVY; ws.cell(2, i).fill = NOTE
    put(ws, 'A1', title, bold=True, size=15, color='FFFFFF', box=False)
    put(ws, 'A2', note, size=10, color='8B5E00', box=False)
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 30, note_h
    ws.freeze_panes = freeze
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def dv(ws, rng, src, prompt=None, strict=False):
    d = DataValidation(type='list', formula1=src, allow_blank=True, showErrorMessage=strict)
    if strict: d.errorTitle, d.error = '选一个', '请从下拉里选'
    if prompt: d.showInputMessage, d.promptTitle, d.prompt = True, prompt[0], prompt[1]
    d.add(rng); ws.add_data_validation(d)


def marks(ws, rng):
    """✘ 红、○ 琥珀、✔ 绿"""
    a = rng.split(':')[0].replace('$', '')
    for m, col, bg in (('✘', 'C00000', 'FFD7D7'), ('○', '8B5E00', 'FFF2CC')):
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(FIND("{m}",{a}))'], font=Font(color='FF' + col), fill=PatternFill(bgColor='FF' + bg)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(FIND("✔",{a}))'], font=Font(color='FF30561E')))


def net(code, ym, shop=None):
    """账务明细某个月、某个业务描述的净额（收入－支出）"""
    s = f',{LH},{shop}' if shop else ''
    return f'SUMIFS({LK},{LJ},SUBSTITUTE({ym},"-","")&{code}{s})'


def net_all(d1, d2, shop=None):
    """某段时间全部业务描述的净额"""
    s = f',{LH},{shop}' if shop else ''
    return f'SUMIFS({LK},{LB},">="&{d1},{LB},"<"&{d2}{s})'
