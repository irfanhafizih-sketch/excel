"""Build the report book (A116-2_报表本.xlsx): 首页, 利润表, 月度利润, 资产负债表, 版块分析 (report116a), 订单利润, 超市卡余额, 员工报销跟踪,
往来汇总, 往来对账单 (report116b), 发票汇总, 工资汇总, 资金汇总, 费用明细, 使用说明 (report116c), and the hidden mirrors and 底稿 (ledger116,
ledger116b). ext=True: formulas point at the entry book ([1]) through an external link; ext=False: local refs (merged test copy)."""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from rbase116 import *
import ledger116 as LG
import ledger116b as LD

TABS = {HOME: TAB_NAVY, LR: TAB_BLUE, YL: TAB_BLUE, ZCB: TAB_BLUE, BK: TAB_BLUE, DD: TAB_GREEN, KY: TAB_GREEN, BX: TAB_GREEN,
        WL: TAB_PURPLE, DZ: TAB_PURPLE, FP: TAB_PURPLE, GZH: TAB_ORANGE, ZJH: TAB_ORANGE, FYM: TAB_ORANGE, SM: TAB_GRAY}


def build_report(wb, ext=True):
    import report116a as A
    import report116b as B
    import report116c as C_
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    MC.clear()
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    home_names(s[HOME], r)
    LG.build_mirrors(s, r)
    LG.build_lb(s[LB], r)
    LG.build_ydd(s[YDD], r)
    helper(s[YDD], 4, 'A', '开账倒算')
    helper(s[YDD], 4, 'B', A.open_equity(), MONEY)
    nm('开账倒算', f"'{YDD}'!$B$4")
    LD.build_wld(s[WLD], r)
    LD.build_ygd(s[YGD], r)
    LD.build_zhd(s[ZHD], r)
    LD.build_lbd(s[LBD], r)
    LD.build_dzd(s[DZD], r)
    A.build_lr(s[LR], r)
    A.build_yl(s[YL], r)
    A.build_zc(s[ZCB], r)
    A.build_bk(s[BK], r)
    B.build_dd(s[DD], r, s)
    B.build_ky(s[KY], r, s)
    B.build_bx(s[BX], r, s)
    B.build_wl(s[WL], r)
    B.build_dz(s[DZ], r)
    C_.build_fp(s[FP], r)
    C_.build_gzh(s[GZH], r)
    C_.build_zjh(s[ZJH], r)
    C_.build_fym(s[FYM], r)
    C_.build_sm(s[SM], r)
    C_.build_home(s[HOME], r)
    for n in VISIBLE:
        if n not in (HOME, SM):
            widen(s[n])
    for n in REPORT_SHEETS:
        cf_first(s[n])
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    low = {k.lower() for k in wb.defined_names.keys()}
    clash = {k for k in NAMES if k.lower() in low}
    assert not clash, ('报表本的名称跟录入本的一样', clash)
    for k, v in NAMES.items():
        check_name(k)
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def widen(ws):
    """money columns at least 15 wide: yearly figures run to 8 digits (12,345,678.90), bold totals need one more (LibreOffice shows ###)"""
    need = {}
    for row in ws.iter_rows(min_row=4, max_row=ws.max_row):
        for c in row:
            if c.value is None:
                continue
            w = 15 if c.number_format == MONEY else 0
            if w:
                need[c.column_letter] = max(need.get(c.column_letter, 0), w)
    for col_, w in need.items():
        d = ws.column_dimensions[col_]
        if not d.hidden and (d.width or 0) < w:
            d.width = w


def cf_first(ws):
    """LibreOffice applies only one conditional format to a cell (the first block that covers it, by priority); Excel and WPS apply all
    of them. So a highlight (fill / font) added after the list borders (lined) never shows in LibreOffice. Put each highlight block that
    lies inside a border-only block ahead of it, give its rules the border too, repeat the border rule at the end of the block and number
    the priorities in the new order: every app then shows the same thing (A109)."""
    from collections import OrderedDict
    from openpyxl.formula.translate import Translator
    from openpyxl.utils.cell import range_boundaries
    items = list(ws.conditional_formatting._cf_rules.items())
    if len(items) < 2:
        return

    def border_only(rules):
        return all(rl.dxf is not None and rl.dxf.border is not None and rl.dxf.fill is None and rl.dxf.font is None for rl in rules)

    def boxes(cf):
        return [range_boundaries(str(x)) for x in cf.sqref.ranges]

    def inside(h, b):
        return b[0] <= h[0] and b[1] <= h[1] and h[2] <= b[2] and h[3] <= b[3]

    hosts = [(cf, rules) for cf, rules in items if border_only(rules)]
    first, rest = [], []
    for cf, rules in items:
        host = None
        if not border_only(rules):
            for bcf, brules in hosts:
                if all(any(inside(h, b) for b in boxes(bcf)) for h in boxes(cf)):
                    host = (bcf, brules)
                    break
        if host is None:
            rest.append((cf, rules))
            continue
        bcf, brules = host
        for rl in rules:
            if rl.dxf is not None and rl.dxf.border is None:
                rl.dxf.border = BORDER
        b0, h0 = boxes(bcf)[0], boxes(cf)[0]
        org, dst = f'{CL(b0[0])}{b0[1]}', f'{CL(h0[0])}{h0[1]}'
        for brl in brules:
            rules.append(FormulaRule(formula=[Translator('=' + brl.formula[0], origin=org).translate_formula(dst)[1:]], border=BORDER))
        first.append((cf, rules))
    new = OrderedDict()
    pr = 0
    for cf, rules in first + rest:
        for rl in rules:
            pr += 1
            rl.priority = pr
        new[cf] = rules
    ws.conditional_formatting._cf_rules = new
    ws.conditional_formatting.max_priority = pr
