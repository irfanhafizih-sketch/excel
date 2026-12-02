"""Build the report book (A096-2_报表本.xlsx): 首页, 利润表, 资产负债表, 经营看板 (report96a), 车队对账, 电价计算, 电损分析, 度电成本
(report96b), 往来账龄, 资金预测, 股东投入, 合同汇总, 费用明细, 资金汇总, 折旧摊销, 使用说明 (report96c), and the hidden 底稿 (ledger96).
ext=True: formulas point at the entry book through an external link ('[1]sheet'!); ext=False: local refs (merged test copy)."""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from rbase96 import *
import ledger96 as LG

TABS = {HOME: TAB_NAVY, LR: TAB_BLUE, ZCB: TAB_BLUE, KB: TAB_BLUE, CD: TAB_GREEN, DJS: TAB_GREEN, DS: TAB_GREEN, DC: TAB_GREEN,
        ZL: TAB_PURPLE, YC: TAB_PURPLE, GD_: TAB_PURPLE, HTR: TAB_PURPLE, FYM: TAB_ORANGE, ZJH: TAB_ORANGE, ZJM: TAB_ORANGE, SM: TAB_GRAY}


def build_report(wb, ext=True):
    import report96a as A
    import report96b as B
    import report96c as C_
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    home_names(s[HOME], r)
    LG.build_ydd(s[YDD], r)
    LG.build_wlg(s[WLG], r)
    LG.build_zcd(s[ZCD], r)
    LG.build_zhd(s[ZHD], r)
    LG.build_lbd(s[LBD], r)
    A.build_lr(s[LR], r)
    A.build_zc(s[ZCB], r)
    B.build_cd(s[CD], r)
    B.build_djs(s[DJS], r)
    B.build_ds(s[DS], r)
    B.build_dc(s[DC], r)
    C_.build_zl(s[ZL], r)
    C_.build_yc(s[YC], r)
    C_.build_gd(s[GD_], r)
    C_.build_htr(s[HTR], r)
    C_.build_fym(s[FYM], r)
    C_.build_zjh(s[ZJH], r)
    C_.build_zjm(s[ZJM], r)
    C_.build_sm(s[SM], r)
    A.build_kb(s[KB], r)
    A.build_home(s[HOME], r)
    for n in VISIBLE:
        if n not in (HOME, SM):
            widen(s[n])
    for n in REPORT_SHEETS:
        cf_first(s[n])
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        check_name(k)
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def widen(ws):
    """money columns at least 15 wide, quantity columns 12: yearly figures run to 8 digits (12,345,678.90), bold totals need one more
    (LibreOffice shows ### otherwise)"""
    need = {}
    for row in ws.iter_rows(min_row=4, max_row=ws.max_row):
        for c in row:
            if c.value is None:
                continue
            nf = c.number_format
            w = 15 if nf in (MONEY, UNIT) else 13 if nf in (NUM, KWH) else 0
            if w:
                need[c.column_letter] = max(need.get(c.column_letter, 0), w)
    for col_, w in need.items():
        d = ws.column_dimensions[col_]
        if not d.hidden and (d.width or 0) < w:
            d.width = w


def lined(ws, rng_, flag):
    """borders on a list block only where the row is in use (flag: formula on the first cell of the row); the empty rows lose their
    static border and grey fill (A091)"""
    from openpyxl.styles import Border, PatternFill
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(rng_)
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for c in row:
            c.border = Border()
            c.fill = PatternFill()
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def cf_first(ws):
    """LibreOffice applies only one conditional format to a cell (the first block that covers it); Excel and WPS apply all of them.
    Put each highlight block that lies inside a border-only block ahead of it, give its rules the border too: every app then shows
    the same thing."""
    items = list(ws.conditional_formatting._cf_rules.items())
    if len(items) < 2:
        return
    border_only = []
    for cf, rules in items:
        if all(getattr(x.dxf, 'border', None) is not None and getattr(x.dxf, 'fill', None) is None and
               getattr(x.dxf, 'font', None) is None for x in rules):
            border_only.append(cf)
    if not border_only:
        return
    hi = [(cf, rules) for cf, rules in items if cf not in border_only]
    bo = [(cf, rules) for cf, rules in items if cf in border_only]
    for cf, rules in hi:
        for x in rules:
            if x.dxf is not None and x.dxf.border is None:
                x.dxf.border = BORDER
    ws.conditional_formatting._cf_rules.clear()
    for cf, rules in hi + bo:
        ws.conditional_formatting._cf_rules[cf] = rules


def top(ws, text, last, note_text=None, note_h=40):
    title(ws, f'=公司名&" · {text}（"&期间&"）"', last)
    if note_text:
        note(ws, note_text, last, height=note_h)


def mon_hdr(ws, row, col0):
    for i in range(12):
        head(ws, row, col0 + i, f'{i + 1}月')


def table(ws, r0, cols, n, cum, hc, total_row=True, total_label='合计'):
    """a list block: header on r0, rows r0+1..r0+n listing the 底稿 rows by running count `cum`; cols: (col, header, fn(i), fmt, sum?)"""
    for col_, h, fn, fmt, sm in cols:
        head(ws, r0, col_, h)
    ws.row_dimensions[r0].height = 36
    first = r0 + 1
    if total_row:
        total(ws, first, cols[0][0], total_label)
        for col_, h, fn, fmt, sm in cols[1:]:
            if sm:
                total(ws, first, col_, f'=SUM({col_}{first + 1}:{col_}{first + n})', fmt)
            else:
                total(ws, first, col_, None)
        first += 1
    listing(ws, first, n, cum, hc, [(col_, fn, fmt) for col_, h, fn, fmt, sm in cols])
    lined(ws, f'{cols[0][0]}{first}:{cols[-1][0]}{first + n - 1}', f'${hc}{first}>0')
    return first, first + n - 1
