"""Build the report book (A115-3_报表本.xlsx): 首页, 利润表, 资产负债表, 经营看板 (report115a), 车队对账, 电价计算, 电损分析, 度电成本
(report115b), 往来账龄, 资金预测, 股东投入, 合同汇总, 费用明细, 资金汇总, 折旧摊销, 使用说明 (report115c), 科目余额表, 明细账, 凭证列表,
记账凭证, 贷款明细 (report115d), 峰平谷月度分析, 客户分析, 充电枪分析, 微信对账 (report115e), and the hidden 底稿 (ledger115, 115b, 115c:
月度、往来、资产、账户、类别、贷款、期初、科目、凭证、明细; 115d: 订单镜像、售电底稿).
ext=True: formulas point at the entry book ([1] '[1]sheet'!) and the order book ([2]) through external links; ext=False: local refs
(merged test copy: the three books' sheets in one workbook)."""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from rbase115 import *
import ledger115 as LG

TABS = {HOME: TAB_NAVY, LR: TAB_BLUE, ZCB: TAB_BLUE, KMB: TAB_BLUE, MXZ: TAB_BLUE, PZL: TAB_BLUE, PZ: TAB_BLUE, KB: TAB_BLUE,
        CD: TAB_GREEN, DJS: TAB_GREEN, DS: TAB_GREEN, DC: TAB_GREEN, ZL: TAB_PURPLE, DKM: TAB_PURPLE, YC: TAB_PURPLE, GD_: TAB_PURPLE,
        HTR: TAB_PURPLE, FYM: TAB_ORANGE, ZJH: TAB_ORANGE, ZJM: TAB_ORANGE, SM: TAB_GRAY,
        FPG: TAB_GREEN, KHF: TAB_GREEN, QGF: TAB_GREEN, WXD: TAB_GREEN}


def build_report(wb, ext=True):
    import report115a as A
    import report115b as B
    import report115c as C_
    import report115d as D_
    import report115e as E_
    import ledger115b as LB
    import ledger115c as LC
    import ledger115d as LD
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
    LD.build_obm(s[OBM], r)
    LD.build_sdd(s[SDD], r)
    blocks = src_blocks(r)
    LG.build_dkd(s[DKD], r)
    LB.build_qcd(s[QCD], r)
    LG.build_ydd(s[YDD], r, blocks)
    LG.build_wlg(s[WLG], r)
    LG.build_zcd(s[ZCD], r)
    LG.build_zhd(s[ZHD], r)
    LG.build_lbd(s[LBD], r)
    LB.build_kmd(s[KMD], r, blocks)
    LC.build_pzd(s[PZD], r)
    LC.build_mxd(s[MXD], r)
    A.build_lr(s[LR], r)
    A.build_zc(s[ZCB], r)
    D_.build_kmb(s[KMB], r)
    D_.build_mxz(s[MXZ], r)
    D_.build_pzl(s[PZL], r)
    D_.build_pz(s[PZ], r)
    D_.build_dkm(s[DKM], r)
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
    E_.build_fpg(s[FPG], r)
    E_.build_khf(s[KHF], r)
    E_.build_qgf(s[QGF], r)
    E_.build_wxd(s[WXD], r)
    A.build_kb(s[KB], r)
    A.build_home(s[HOME], r)
    for n in VISIBLE:
        if n not in (HOME, SM, PZ):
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
