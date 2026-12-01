"""Helpers of the A089 entry book (inputs, drop-down lists, fills, widths, and the few formulas it has: 销售／购进 金额 and the
资金台帐 余额)."""
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout89 import *
from calc89 import check_name, esc

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_TXT = '@'
GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
PRICE = '#,##0.00##;[Red]-#,##0.00##;0'
QTY0 = '#,##0.##;[Red]-#,##0.##;0'
RATE = '0.0%'
TEXT = '@'


def q(sheet):
    return f"'{sheet}'!"


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


LISTS = {}          # list name -> range in the entry book (drop-downs of every sheet use them)


def add_list(wb, name, sheet, col_, r0, r1):
    ref = rng(sheet, col_, r0, r1)
    LISTS[name] = ref
    check_name(name)
    wb.defined_names[name] = DefinedName(name, attr_text=ref)
    return name


def dv(ws, formula1, sqref, warn=False, prompt=None):
    """drop-down: formula1 = 'a,b,c' (fixed list) or '=Name'. warn=True lets a name that is not in the list through (orange)"""
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.errorTitle = '不在清单里'
        d.error = '不在清单里：先到基础资料、商业、商品、客户、人员、往来单位加上，不然报表找不到它（报表本【数据检查】会列出来）'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, r1, title_text, note_text, widths_, tab, fmts=None, note_h=56, hdr_h=44, freeze='A4'):
    """a plain input table: title row 1, note row 2, header row 3, input cells R0..r1"""
    ws.sheet_properties.tabColor = tab
    last = cmap[spec[-1][0]]
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    ws.freeze_panes = freeze
    for k, h in spec:
        head(ws, 3, cmap[k], h)
    ws.row_dimensions[3].height = hdr_h
    widths(ws, {cmap[k]: w for k, w in widths_.items()})
    fmts = fmts or {}
    for k, _h in spec:
        f = fmts.get(k)
        for r in range(R0, r1 + 1):
            inp(ws, r, cmap[k], None, f)
    ws.auto_filter.ref = f'A3:{last}{r1}'
    return last


def put_rows(ws, cmap, rows, r0=R0, fmts=None):
    """write values (dicts keyed like the spec) from row r0 down"""
    fmts = fmts or {}
    for i, row in enumerate(rows):
        r = r0 + i
        for k, v in row.items():
            if k in cmap and v is not None and v != '':
                c = ws[f'{cmap[k]}{r}']
                c.value = v
                if k in fmts:
                    c.number_format = fmts[k]


FILL_DEF = GOOD_FILL      # 淡绿＝默认公式（可以直接改）


def dflt(ws, row, column, formula, fmt=None):
    """a default formula in an input cell (light green): typing over it is fine"""
    c = ws.cell(row, col(column))
    c.value = formula
    c.font, c.fill, c.border = F_INPUT, FILL_DEF, BORDER
    if fmt:
        c.number_format = fmt
    return c


def price_expr(field, prod, d):
    """the price (cost / gh) of the product named in cell `prod` on the day in cell `d`, the same rule as the report book
    (ledger89a.price_at): the 价格调整 row of that product with that price filled and the latest 起用日期 on or before that day
    (two on the same day: the lower one), else the 商品 table (blank price = 0; a product not in the table = error)"""
    jg = lambda k: rng(JG, JGc[k], R0, JG1)
    sp = lambda k: rng(SP, SPc[k], R0, SP1)
    mx = (f'IF(ISNUMBER({d}),_xlfn.MAXIFS({jg("date")},{jg("prod")},"="&{esc(prod)},{jg("date")},"<"&(INT({d})+1),'
          f'{jg(field)},">-1E+300"),0)')
    hit = f'LOOKUP(2,1/(({jg("prod")}={prod})*(INT({jg("date")})=INT({mx}))*ISNUMBER({jg(field)})),{jg(field)})'
    return f'IF({mx}>0,{hit},INDEX({sp(field)},MATCH({esc(prod)},{sp("name")},0)))'
