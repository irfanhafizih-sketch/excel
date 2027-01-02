"""版面：颜色、边框（深蓝标题、黄色要填、灰色公式）。"""
from copy import copy
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from lay import FN

fill = lambda c: PatternFill('solid', fgColor='FF' + c)
NAVY, BLUE, GREEN, GOLD, PURPLE = (fill(c) for c in ('1F3864', '1F4E79', '30561E', '806000', '7030A0'))
NOTE, IN, AUTO, SUB, KEY = (fill(c) for c in ('FFF7E6', 'FFFBEA', 'F2F2F2', 'FFF2CC', 'FFE699'))
LINK = fill('D9E2F3')
_s = Side(style='thin', color='FFBFBFBF')
BOX = Border(left=_s, right=_s, top=_s, bottom=_s)
MON = '#,##0.00;[Red]-#,##0.00;"-"'
QTY = '#,##0.####;[Red]-#,##0.####;"-"'
DAY = 'yyyy/mm/dd;;'
DAYIN = 'yyyy/mm/dd'
_F = {}


def ft(size=10, bold=False, color=None, u=None, i=False):
    k = (size, bold, color, u, i)
    if k not in _F:
        _F[k] = Font(name=FN, size=size, bold=bold, color='FF' + color if color else None, underline=u, italic=i)
    return _F[k]


_A = {}


def al(h='left', wrap=False, indent=0):
    k = (h, wrap, indent)
    if k not in _A:
        _A[k] = Alignment(horizontal=h, vertical='center', wrap_text=wrap, indent=indent)
    return _A[k]


def put(ws, a, v, fmt=None, h='left', bold=False, bg=None, color=None, box=True, size=10, wrap=False, indent=0, u=None):
    c = ws[a] if isinstance(a, str) else ws.cell(*a)
    c.value = v
    c.font = ft(size, bold, color, u); c.alignment = al(h, wrap, indent or int(h == 'left' and box))      # 靠左的字离框线一点，不跟左边的数字贴在一起
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = bg
    if box:
        c.border = BOX
    return c


def head(ws, a, v, bg=BLUE, size=10):
    return put(ws, a, v, h='center', bold=True, bg=bg, color='FFFFFF', wrap=True, size=size)


class Stamp:
    """同一种样式的格子只做一次样式，其他的照抄（几万格也快）"""
    def __init__(self, ws):
        self.ws, self.k = ws, {}

    def __call__(self, r, c, v, key, **kw):
        cell = self.ws.cell(r, c)
        if key in self.k:
            cell.value = v
            cell._style = copy(self.k[key])
            return cell
        put(self.ws, (r, c), v, **kw)
        self.k[key] = copy(cell._style)
        return cell


def sheet(wb, name, title, note, widths, tab=None, home=True, note_h=24, land=True):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    if tab:
        ws.sheet_properties.tabColor = 'FF' + tab
    n = len(widths)
    for i, w in enumerate(widths, 1):
        if w:
            ws.column_dimensions[CL(i)].width = w
        ws.cell(1, i).fill = NAVY; ws.cell(2, i).fill = NOTE
    put(ws, 'A1', title, bold=True, size=15, color='FFFFFF', box=False)
    put(ws, 'A2', note, size=9, color='8B5E00', box=False)
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 30, note_h
    if home:
        t = home if isinstance(home, str) else '首页'; c = link(ws, CL(n) + '1', t, '← ' + t, '1F3864'); c.fill = LINK; c.alignment = al('center')
    setup(ws, land)
    return ws


def link(ws, a, to, text, color='1F4E79'):
    c = ws[a]
    c.value = text; c.font = ft(10, True, color, 'single'); c.alignment = al('left')
    c.hyperlink = Hyperlink(ref=a, location=f"'{to}'!A1", display=text)
    return c


def setup(ws, land=True):
    ws.page_setup.orientation = 'landscape' if land else 'portrait'
    ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4; ws.page_margins.top = ws.page_margins.bottom = 0.5


def dv(ws, rng, src, show=False, prompt=None):
    d = DataValidation(type='list', formula1=src, allow_blank=True, showErrorMessage=show)
    if show:
        d.error, d.errorTitle = '请从下拉里选', '选一个'
    if prompt:
        d.showInputMessage, d.promptTitle, d.prompt = True, prompt[0], prompt[1]
    d.add(rng); ws.add_data_validation(d)


def marks(ws, rng):
    """※ 红、△ 琥珀，跟她原来的一样"""
    a = rng.split(':')[0].replace('$', '')
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({a},1)="※"'], font=Font(color='FFC00000'), fill=PatternFill(bgColor='FFFFD7D7')))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({a},1)="△"'], font=Font(color='FF8B5E00')))


def grid(ws, rng, key):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{key}<>""'], border=BOX))


def hide(ws, *cols):
    for c in cols:
        ws.column_dimensions[c].hidden = True


def chain(pairs, last='""'):
    """[(条件, 文字)] → 一层套一层的 IF"""
    out = last
    for cond, t in reversed(pairs):
        out = f'IF({cond},{t},{out})'
    return out
