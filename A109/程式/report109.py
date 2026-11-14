"""Build A109-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 selectors
(年 B4, 月 D4, 主体 F4, 店铺 H4): 本月 / 本年累计 flows, balances at 月末 (and 年初); all in 人民币 except the 原币 columns."""
from collections import OrderedDict
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formula.translate import Translator
from openpyxl.utils import range_boundaries
from openpyxl.styles import Border
from openpyxl.workbook.defined_name import DefinedName
from rbase109 import *
import ledger109
import ledger109b
from ledger109 import KB, WK, HX
from ledger109b import DPA, DPB, GSA, GSB, WLc, ZHc, STATS
import report109b

TABS = {HOME: TAB_NAVY, LR: TAB_GREEN, DPL: TAB_GREEN, YD: TAB_GREEN, ZC: TAB_GREEN, JXC: TAB_BLUE, SPFX: TAB_BLUE, PDZ: TAB_PURPLE,
        DPD: TAB_PURPLE, YF: TAB_ORANGE, GYD: TAB_ORANGE, FYF: TAB_BLUE, ZB: TAB_BLUE, WHB: TAB_BLUE, FPH: TAB_PURPLE, SM: TAB_GRAY}


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS), set(REPORT_SHEETS) & set(ENTRY_SHEETS)
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    home_names(s[HOME], r)
    ledger109.build_kcd(s[KCD], r)
    ledger109.build_wkd(s[WKD], r)
    ledger109.build_ckd(s[CKD], r)
    ledger109.build_tzd(s[TZD], r)
    ledger109.build_hdd(s[HDD], r)
    ledger109b.build_dpg(s[DPG], r)
    ledger109b.build_gsd(s[GSD], r)
    ledger109b.build_wld(s[WLD], r)
    ledger109b.build_zhd(s[ZHD], r)
    report109b.stmt_names(s[DPD], s[GYD])
    ledger109b.build_dzd(s[DZD], r)
    build_lr(s[LR], r)
    build_dpl(s[DPL], r)
    build_yd(s[YD], r)
    build_zc(s[ZC], r)
    build_jxc(s[JXC], r)
    build_spfx(s[SPFX], r)
    report109b.build_pdz(s[PDZ], r)
    report109b.build_dpd(s[DPD], r)
    report109b.build_yf(s[YF], r)
    report109b.build_gyd(s[GYD], r)
    report109b.build_fy(s[FYF], r)
    report109b.build_zb(s[ZB], r)
    report109b.build_whb(s[WHB], r)
    report109b.build_fph(s[FPH], r)
    report109b.build_sm(s[SM], r)
    build_home(s[HOME], r)
    for n in REPORT_SHEETS:
        cf_first(s[n])
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def cf_first(ws):
    """LibreOffice applies only one conditional format to a cell (the first block that covers it); Excel and WPS apply all of them.
    So a highlight (fill / font) added after the list borders (lined) never shows in LibreOffice (平台对账 状态、进销存 负数…). Put each
    highlight block that lies inside a border-only block ahead of it, give its rules the border too and repeat the border rule at the
    end of the block: every app then shows the same thing."""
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


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def period_line(ws, row, last, text='="期间："&期间&"（本月、本年累计；余额是月末的；人民币）　范围："&范围&"（在【首页】改年份、月份、主体）"'):
    ws.merge_cells(f'A{row}:{last}{row}')
    plain(ws, row, 'A', text).font = F_SECTION
    ws[f'A{row}'].border = Border()


def listing(ws, r_head, n, kname, cols, hid, height=36, skip=0):
    """a list under header row r_head (skip = rows left free between the header and the list): row x shows the x-th item
    (MATCH(x, running count)); cols = (letter, header, width, fmt, fn(i, x) -> formula body of item i); returns the last row"""
    heads(ws, r_head, cols[0][0], [c[1] for c in cols], height=height)
    for colx, _, w, _, _ in cols:
        if w:
            ws.column_dimensions[colx].width = w
    r_head += skip
    for x in range(1, n + 1):
        rr = r_head + x
        helper(ws, rr, hid, f'=IFERROR(MATCH({x},{kname},0),0)', INT)
        i = f'${hid}{rr}'
        for colx, _, _, fm, fn in cols:
            body = fn(i, x)
            plain(ws, rr, colx, f'=IF({i}=0,"",{body})', fm).border = Border()
    last = r_head + n
    lined(ws, f'{cols[0][0]}{r_head + 1}:{cols[-1][0]}{last}', f'${hid}{r_head + 1}>0')
    ws.column_dimensions[hid].hidden = True
    return last


def print_rows(ws, hc, top, kname, last_col, last_row):
    """print down to the last listed row: hc2 = the row number"""
    helper(ws, 2, hc, f'={top}+MAX(1,MAX({kname}))', INT)
    ws.column_dimensions[hc].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last_row},'{t}'!${hc}$2)"


def ratio(a, b):
    return f'IF(ABS(N({b}))<0.005,"",N({a})/N({b}))'


CO_COLS = [CL(2 + c) for c in range(N_CO)]          # B..I：每个主体一栏
TOT_COL = CL(2 + N_CO)                                # J：合计


def co_header(ws, row, first='项目'):
    heads(ws, row, 'A', [first] + [''] * N_CO + ['合计'], height=30)
    for c, colx in enumerate(CO_COLS, 1):
        ws[f'{colx}{row}'] = f'=IF(INDEX(gsd_clist,{c})="","（第{c}个）",INDEX(gsd_clist,{c}))'


# ===================================================================================== 利润表（每个主体一栏＋合计）
def pl_block(ws, top, label, mcrit):
    section(ws, top, label)
    co_header(ws, top + 1)
    r0 = top + 2
    for i, (k, lab) in enumerate(PL_LINES):
        rr = r0 + i
        bold = k in ('gp', 'contrib', 'pbt', 'np')
        (total if bold else plain)(ws, rr, 'A', lab)
        for c, colx in enumerate(CO_COLS, 1):
            (total if bold else plain)(ws, rr, colx, f'=SUMIFS(gsd_{k},gsd_c,{c},{mcrit})', MONEY)
        total(ws, rr, TOT_COL, f'=SUM({CO_COLS[0]}{rr}:{CO_COLS[-1]}{rr})', MONEY)
    rv, gp, np_ = (r0 + PLK.index(k) for k in ('rev', 'gp', 'np'))
    for j, (lab, num) in enumerate((('毛利率', gp), ('净利率', np_))):
        rr = r0 + len(PL_LINES) + j
        plain(ws, rr, 'A', lab)
        for colx in CO_COLS + [TOT_COL]:
            plain(ws, rr, colx, f'={ratio(colx + str(num), colx + str(rv))}', PCT)
    return r0


def build_lr(ws, r):
    last = TOT_COL
    title(ws, '="利润表（每个主体一栏，"&期间&"，人民币）"', last)
    note(ws, '收入＝销售汇总的净销售额（含税，内帐口径；外币店铺按那个月的记账汇率折人民币）；营业成本＝销售出库每一行的净出库×那个 SKU 那个月的加权平均单价；'
             '平台扣点、推广费、快递费、其他店铺费用＝销售汇总记的加上资金台帐「费用」选了这些项目的；平台其他扣款、收入＝平台账单和账单导入；存货损失＝库存调整；'
             '汇兑损失＝－（实现＋未实现汇兑，收益为负）；工资、房租、税金…＝资金台帐的「费用」按利润表项目。跨主体的只记内部往来，不影响利润。', last, height=48)
    period_line(ws, 3, last)
    r1 = pl_block(ws, 5, '① 本月', 'gsd_m,选月')
    r2 = pl_block(ws, r1 + len(PL_LINES) + 3, '② 本年累计（1 月～选的月份）', 'gsd_m,"<="&选月')
    ROWS['lr'] = dict(m0=r1, y0=r2)
    widths(ws, dict({'A': 40, TOT_COL: 15}, **{c: 14 for c in CO_COLS}))
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{r2 + len(PL_LINES) + 1}'


# ===================================================================================== 店铺损益（每家店、每个区域、每个平台）
STORE_COLS = [('rev', '净销售额'), ('cogs', '营业成本'), ('gp', '毛利'), ('gpr', '毛利率'), ('fee', '平台扣点'), ('ad', '推广费'),
              ('ship', '快递物流费'), ('sfee', '其他店铺费用'), ('pnet', '平台扣款净额'), ('contrib', '店铺利润'),
              ('cr', '店铺利润率'), ('dir', '其他直接费用'), ('alloc', '分摊公共费用'), ('np', '净利润')]
MC0 = 7                                                # metrics start in column G
NPCOL = CL(MC0 + len(STORE_COLS) - 1)


def store_metric(key, val):
    """formula body of a store metric from val(k) = value of a DPA line"""
    if key == 'gp':
        return f'{val("rev")}-{val("cogs")}'
    if key == 'gpr':
        return ratio(f'({val("rev")}-{val("cogs")})', val('rev'))
    if key == 'pnet':
        return f'{val("pen")}-{val("pinc")}'
    if key == 'cr':
        return ratio(val('contrib'), val('rev'))
    if key == 'dir':
        return f'{val("contrib")}-{val("dnp")}'
    return val(key)


def sum_metric(ws, rr, colx, k, rng0, rng1, cond=None):
    """a total row: ratios from the totals, the rest summed (cond = (criteria range, value) for a subtotal)"""
    if k == 'gpr':
        total(ws, rr, colx, f'={ratio(CL(MC0 + 2) + str(rr), CL(MC0) + str(rr))}', PCT)
    elif k == 'cr':
        total(ws, rr, colx, f'={ratio(CL(MC0 + 9) + str(rr), CL(MC0) + str(rr))}', PCT)
    elif cond:
        total(ws, rr, colx, f'=SUMIFS({colx}{rng0}:{colx}{rng1},{cond[0]}{rng0}:{cond[0]}{rng1},{cond[1]})', MONEY)
    else:
        total(ws, rr, colx, f'=SUM({colx}{rng0}:{colx}{rng1})', MONEY)


def store_table(ws, top, label, month):
    """month=True: the 首页 month; False: 1..选月"""
    section(ws, top, label)
    if month:
        val_i = lambda i: (lambda k: f'INDEX(dpg_{k},(INDEX(dpb_s2,{i})-1)*12+选月)')
    else:
        val_i = lambda i: (lambda k: f'SUMIFS(dpg_{k},dpg_s,INDEX(dpb_s2,{i}),dpg_m,"<="&选月)')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '店铺', 18, None, lambda i, x: f'INDEX(dpb_name,{i})'),
            ('C', '平台', 12, None, lambda i, x: f'INDEX(dpb_pln,{i})'), ('D', '主体', 10, None, lambda i, x: f'INDEX(dpb_con,{i})'),
            ('E', '币种', 6, None, lambda i, x: f'INDEX(dpb_curn,{i})'),
            ('F', '原币\n净销售额', 13, MONEY, lambda i, x: val_i(i)('rev_o'))]
    for j, (k, h) in enumerate(STORE_COLS):
        cols.append((CL(MC0 + j), h, 13, PCT if k in ('gpr', 'cr') else MONEY,
                     (lambda kk: (lambda i, x: store_metric(kk, val_i(i))))(k)))
    hid = CL(MC0 + len(STORE_COLS) + 1)
    regc = CL(MC0 + len(STORE_COLS) + 2)
    last = listing(ws, top + 1, N_DP, 'dpb_kk', cols, hid, height=44, skip=6)
    tr_, dom, crs, un = top + 2, top + 3, top + 4, top + 5
    list0 = top + 8
    for x in range(1, N_DP + 1):
        rr = top + 7 + x
        helper(ws, rr, regc, f'=IF(${hid}{rr}=0,0,INDEX(dpb_reg,${hid}{rr}))', INT)
    ws.column_dimensions[regc].hidden = True
    for rr, lab, cond in ((tr_, '合计', None), (dom, '其中：国内店铺', (regc, 1)), (crs, '其中：跨境店铺', (regc, 2))):
        for colx in 'ACDEF':
            total(ws, rr, colx)
        total(ws, rr, 'B', lab)
        for j, (k, h) in enumerate(STORE_COLS):
            sum_metric(ws, rr, CL(MC0 + j), k, list0, last, cond)
    mc = 'gsd_m,选月' if month else 'gsd_m,"<="&选月'
    plain(ws, un, 'B', '减：没分到店铺的公共费用（主体那个月没有销售）')
    plain(ws, un, NPCOL, f'=SUMIFS(gsd_unalloc,gsd_c,主体准则,{mc})', MONEY)
    plain(ws, un + 1, 'B', '主体净利润（＝利润表）')
    total(ws, un + 1, NPCOL, f'={NPCOL}{tr_}-{NPCOL}{un}', MONEY)
    return dict(list0=list0, last=last, tot=tr_, dom=dom, crs=crs, un=un, hid=hid)


def plat_table(ws, top, label, month, r):
    section(ws, top, label)
    heads(ws, top + 1, 'A', ['序号', '平台', '店铺数', '', '', ''] + [h for _, h in STORE_COLS], height=44)
    mc = '选月' if month else '"<="&选月'
    r0 = top + 2
    for p in range(1, N_PF + 1):
        rr = r0 + p - 1
        val = lambda k: f'SUMIFS(dpg_{k},dpg_pl,{p},dpg_co,主体准则,dpg_m,{mc})'
        plain(ws, rr, 'A', p, INT)
        plain(ws, rr, 'B', f'=INDEX({r.pf("name")},{p})&""')
        plain(ws, rr, 'C', f'=IF(B{rr}="","",COUNTIFS(dpb_act,1,dpb_s2,">0",dpb_pln,B{rr}))', INT)
        for j, (k, h) in enumerate(STORE_COLS):
            plain(ws, rr, CL(MC0 + j), f'=IF(B{rr}="","",{store_metric(k, val)})', PCT if k in ('gpr', 'cr') else MONEY)
    tr_ = r0 + N_PF
    total(ws, tr_, 'B', '合计')
    for j, (k, h) in enumerate(STORE_COLS):
        sum_metric(ws, tr_, CL(MC0 + j), k, r0, tr_ - 1)
    return dict(r0=r0, tot=tr_)


def build_dpl(ws, r):
    last = NPCOL
    title(ws, '="店铺损益（"&期间&"，"&范围&"，人民币）"', last)
    note(ws, '每家店一行（人民币；「原币净销售额」是店铺自己的币种）：净销售额、营业成本（销售出库每一行的成本）、平台扣点、推广费、快递费、其他店铺费用、'
             '平台扣款净额（罚款、运费险－补贴、奖励）＝店铺利润；资金台帐记到这家店的工资、房租等是「其他直接费用」；主体层面的费用（没选店铺的）、存货损失、'
             '汇兑按【基础资料】的分摊方式（按销售额或按权重）每个月分到这个主体的店铺，是「分摊公共费用」。主体那个月没有销售的，分不出去，列在合计下面。'
             '国内、跨境店铺小计；③④按平台汇总。', last, height=48)
    period_line(ws, 3, last)
    t1 = store_table(ws, 5, '① 本月（每家店）', True)
    t2 = store_table(ws, t1['last'] + 2, '② 本年累计（每家店）', False)
    p1 = plat_table(ws, t2['last'] + 2, '③ 本月按平台', True, r)
    p2 = plat_table(ws, p1['tot'] + 3, '④ 本年累计按平台', False, r)
    ROWS['dpl'] = dict(m=t1, y=t2, pm=p1, py=p2)
    ws.freeze_panes = 'C5'
    landscape(ws)
    ws.print_area = f'A1:{last}{p2["tot"]}'


# ===================================================================================== 月度利润
def build_yd(ws, r):
    last = 'N'
    title(ws, '="月度利润（"&选年&"年每个月，"&月度范围&"，人民币）"', last)
    note(ws, '首页选的年份 1～12 月每个月的利润表，最后一栏是 1 月到首页选的月份的累计。范围：首页选了店铺就看这家店（直接的收入费用＋分摊的公共费用：主体层面的'
             '费用、存货损失、汇兑按分摊方式分到这家店的，一行列出），没选店铺就看首页选的主体（空着＝全部主体）。', last, height=36)
    period_line(ws, 3, last, '="期间："&期间&"　范围："&月度范围&"（在【首页】改年份、月份、主体、店铺）"')
    heads(ws, 5, 'A', ['项目'] + [''] * 12 + ['本年累计\n（到选的月份）'], height=30)
    for m in range(1, 13):
        ws.cell(5, 1 + m).value = f'=选年&"年{m}月"'
    r0 = 6
    rows = {k: r0 + i for i, (k, _) in enumerate(YD_LINES)}
    dpg_keys = {'rev', 'cogs', 'fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it', 'oinc', 'alloc'}
    for k, lab in YD_LINES:
        rr = rows[k]
        bold = k in ('gp', 'contrib', 'pbt', 'np')
        (total if bold else plain)(ws, rr, 'A', lab)
        for m in list(range(1, 13)) + ['y']:
            colx = 'N' if m == 'y' else CL(1 + m)
            mc = '"<="&选月' if m == 'y' else m
            if k in YD_SUB:
                f = '=' + pl_expr(lambda kk: f'{colx}{rows[kk]}', k, YD_SUB)
            else:
                st = (f'SUMIFS(dpg_{k},dpg_s,选店,dpg_m,{mc})' if k in dpg_keys else '0')
                co = '0' if k == 'alloc' else f'SUMIFS(gsd_{k},gsd_c,主体准则,gsd_m,{mc})'
                f = f'=IF(选店>0,{st},{co})'
            (total if bold or m == 'y' else plain)(ws, rr, colx, f, MONEY)
    rv, gp, np_ = rows['rev'], rows['gp'], rows['np']
    for j, (lab, num) in enumerate((('毛利率', gp), ('净利率', np_))):
        rr = r0 + len(YD_LINES) + j
        plain(ws, rr, 'A', lab)
        for cc in range(2, 15):
            colx = CL(cc)
            plain(ws, rr, colx, f'={ratio(colx + str(num), colx + str(rv))}', PCT)
    ROWS['yd'] = dict(r0=r0, rows=rows)
    widths(ws, dict({'A': 40, 'N': 15}, **{CL(1 + m): 13 for m in range(1, 13)}))
    ws.freeze_panes = 'B6'
    landscape(ws)
    ws.print_area = f'A1:N{r0 + len(YD_LINES) + 1}'


# ===================================================================================== 资产负债表（每个主体一栏＋合计）
BS_ROWS = [('h', '资产'), ('cash', '货币资金（外币按月末汇率）'), ('rp', '应收平台款（未结算；外币按月末汇率）'), ('apn', '预付账款（供应商）'),
           ('fpos', '预付推广、快递等店铺费用'), ('dep', '平台保证金'), ('op', '其他应收款'), ('qpos', '待查（付出去还没分类的钱）'), ('inv', '存货'),
           ('ipos', '内部往来（别的主体欠的）'), ('ta', '资产合计'), ('h', '负债'), ('app', '应付账款（供应商）'), ('fneg', '应付快递、推广等店铺费用'),
           ('rn', '预收平台款（结算多于销售）'), ('on', '其他应付款'), ('priv', '个人垫付（私户余额是负数）'), ('qneg', '待查（收进来还没分类的钱）'),
           ('ineg', '内部往来（欠别的主体的）'), ('loan', '短期借款'), ('tl', '负债合计'), ('h', '所有者权益'), ('cap', '实收资本'),
           ('ure', '未分配利润（开账倒算＋累计利润－分红取用）'), ('te', '所有者权益合计'), ('tle', '负债和所有者权益合计'),
           ('chk', '核对：资产－负债－所有者权益（应为 0）')]
BS_ASSET = ['cash', 'rp', 'apn', 'fpos', 'dep', 'op', 'qpos', 'inv', 'ipos']
BS_LIAB = ['app', 'fneg', 'rn', 'on', 'priv', 'qneg', 'ineg', 'loan']


def bs_cell(key, c, X):
    v = lambda k: f'INDEX(gsb_{k}_{X},{c})'
    simple = {'cash': 'cash', 'rp': 'rp', 'apn': 'apn', 'dep': 'dep', 'op': 'op', 'inv': 'inv', 'app': 'app', 'rn': 'rn', 'on': 'on',
              'priv': 'priv', 'loan': 'loan', 'cap': 'cap', 'ure': 'ure'}
    if key in simple:
        return v(simple[key])
    return {'fpos': f'MAX(0,{v("fnet")})', 'fneg': f'MAX(0,-{v("fnet")})', 'qpos': f'MAX(0,{v("qnet")})', 'qneg': f'MAX(0,-{v("qnet")})',
            'ipos': f'MAX(0,{v("inet")})', 'ineg': f'MAX(0,-{v("inet")})'}[key]


def bs_block(ws, top, label, X):
    section(ws, top, label)
    co_header(ws, top + 1)
    rows = {}
    rr = top + 2
    for key, lab in BS_ROWS:
        if key == 'h':
            plain(ws, rr, 'A', lab).font = F_SECTION
            rr += 1
            continue
        rows[key] = rr
        rr += 1
    for key, lab in BS_ROWS:
        if key == 'h':
            continue
        x = rows[key]
        bold = key in ('ta', 'tl', 'te', 'tle', 'chk')
        (total if bold else plain)(ws, x, 'A', lab)
        for c, colx in enumerate(CO_COLS + [TOT_COL], 1):
            ref = lambda k: f'{colx}{rows[k]}'
            if key == 'ta':
                f = '=ROUND(' + '+'.join(ref(k) for k in BS_ASSET) + ',2)'
            elif key == 'tl':
                f = '=ROUND(' + '+'.join(ref(k) for k in BS_LIAB) + ',2)'
            elif key == 'te':
                f = f'=ROUND({ref("cap")}+{ref("ure")},2)'
            elif key == 'tle':
                f = f'=ROUND({ref("tl")}+{ref("te")},2)'
            elif key == 'chk':
                f = f'=ROUND({ref("ta")}-{ref("tle")},2)'
            elif colx == TOT_COL:
                if key in ('ipos', 'ineg'):
                    net = f'SUM({CO_COLS[0]}{rows["ipos"]}:{CO_COLS[-1]}{rows["ipos"]})-SUM({CO_COLS[0]}{rows["ineg"]}:{CO_COLS[-1]}{rows["ineg"]})'
                    f = f'=MAX(0,ROUND({net},2))' if key == 'ipos' else f'=MAX(0,-ROUND({net},2))'
                else:
                    f = f'=SUM({CO_COLS[0]}{x}:{CO_COLS[-1]}{x})'
            else:
                f = f'=ROUND({bs_cell(key, c, X)},2)'
            (total if bold or colx == TOT_COL else plain)(ws, x, colx, f, MONEY)
        if key == 'chk':
            cf_bad(ws, f'B{x}:{TOT_COL}{x}', f'ABS(N(B{x}))>0.005')
    return rows


def build_zc(ws, r):
    last = TOT_COL
    title(ws, '="资产负债表（每个主体一栏，"&期间&"末，人民币）"', last)
    note(ws, '每个主体一栏，余额都从录入本算：货币资金＝这个主体的账户（含平台钱包、收款工具），应收平台款＝每家店的未结算（期初＋净销售额－平台扣点－结算到账，'
             '负数算预收），外币的都按月末汇率折人民币（跟账面的差就是累计的未实现汇兑，已经算在利润里）；存货＝仓库所属主体的库存，应付、预付按每个供应商、每个主体分正负，'
             '内部往来＝跨主体的（别的主体仓库发货、调拨、别的主体账户收付、主体之间转账）。未分配利润＝开账倒算＋开账以来的利润（含汇兑）－分红取用。'
             '最后一行核对每个主体都要是 0。合计栏的内部往来是几个主体加起来的净额（应该是 0）。', last, height=60)
    period_line(ws, 3, last, '="月末：' + '"&TEXT(月末,"yyyy年m月d日")&"　年初：' + '"&TEXT(年初日,"yyyy年m月d日")&"（开账那年＝开账那天）　人民币"')
    rows_e = bs_block(ws, 5, '① 月末', 'e')
    note_r = max(rows_e.values()) + 1
    plain(ws, note_r, 'A', '其中外币按月末汇率折算：货币资金、应收平台款（外币账户、外币店铺的未结算）；平台保证金按交的时候的人民币，不重估。').font = F_NOTE
    ws[f'A{note_r}'].border = Border()
    top2 = note_r + 2
    rows_s = bs_block(ws, top2, '② 年初', 's')
    ROWS['zc'] = dict(e=rows_e, s=rows_s)
    widths(ws, dict({'A': 44, TOT_COL: 15}, **{c: 14 for c in CO_COLS}))
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{max(rows_s.values())}'


# ===================================================================================== 进销存汇总（按 SKU）
JXC_COLS = [('code', 'SKU编码'), ('name', '商品名称'), ('catn', '类别'), ('unit', '单位'), ('qb', '月初数量'), ('ab', '月初金额'),
            ('pq', '本月入库\n数量'), ('pa', '本月入库\n金额'), ('sq', '本月出库\n数量'), ('sc', '本月出库\n成本'), ('jq', '本月调整\n数量'),
            ('ja', '本月调整\n金额'), ('qe', '月末数量'), ('ae', '月末金额'), ('ue', '月末单价'), ('pay', '本年入库\n金额'), ('scy', '本年出库\n成本'),
            ('jay', '本年调整\n金额')]
QTY_K = ('qb', 'pq', 'sq', 'jq', 'qe')


def build_jxc(ws, r):
    last = CL(1 + len(JXC_COLS))
    title(ws, '="进销存汇总（按 SKU，"&期间&"，所有仓库一起；人民币）"', last)
    note(ws, '① 每个有数的 SKU 一行：月初＋入库（采购，退货是负数）－出库（销售出库的净出库）＋调整（盘盈盘亏、报损、其他；调拨不改变总数）＝月末。成本按每个 SKU 每月'
             '一次加权平均（所有仓库一起）：单价＝（月初金额＋本月入库金额）÷（月初数量＋本月入库数量），出库成本＝每一行净出库×单价（到分）；调整没填金额的也按这个'
             '单价。月末数量是负数的（红字）＝出库比库存多：查漏记的采购、期初。② 每个 SKU 在每个仓库的月末数量。③ 每个主体的存货金额（资产负债表的存货），'
             '加起来＝①的月末金额。', last, height=60)
    period_line(ws, 3, last, '="期间："&期间&"（本月、本年累计；余额是月末的）　SKU 不分主体（所有仓库一起），③ 按主体"')
    I = lambda key: (lambda i, x: f'INDEX(kcd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x))]
    for j, (k, h) in enumerate(JXC_COLS):
        fm = None if k in ('code', 'name', 'catn', 'unit') else NUM if k in QTY_K else '#,##0.00##' if k == 'ue' else MONEY
        w = 14 if k == 'code' else 20 if k == 'name' else 10 if k == 'catn' else 10 if k == 'unit' else 10 if k in QTY_K else 11 if k == 'ue' \
            else 14
        cols.append((CL(2 + j), h, w, fm, I(k)))
    hid = CL(3 + len(JXC_COLS))
    lst = listing(ws, 5, N_SKU, 'kcd_kk', cols, hid, height=36, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for j, (k, h) in enumerate(JXC_COLS):
        colx = CL(2 + j)
        if k in ('name', 'catn', 'unit', 'ue'):
            total(ws, 6, colx)
        elif k != 'code':
            total(ws, 6, colx, f'=SUM({colx}7:{colx}{lst})', NUM if k in QTY_K else MONEY)
    qe_col = CL(2 + [k for k, _ in JXC_COLS].index('qe'))
    ae_col = CL(2 + [k for k, _ in JXC_COLS].index('ae'))
    cf_bad(ws, f'{qe_col}7:{qe_col}{lst}', f'N({qe_col}7)<-0.000001')
    # ② SKU × 仓库
    t2 = lst + 2
    section(ws, t2, '② 每个 SKU 在每个仓库的月末数量（负数红字）')
    wcols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', 'SKU编码', None, None, I('code')), ('C', '商品名称', None, None, I('name'))]
    for w in range(1, N_WH + 1):
        wcols.append((CL(3 + w), '', None, NUM, (lambda ww: (lambda i, x: f'INDEX(wkd_w{ww},{i})'))(w)))
    wcols.append((CL(4 + N_WH), '合计', None, NUM, lambda i, x: f'INDEX(wkd_tot,{i})'))
    hid2 = CL(4 + len(JXC_COLS))
    lst2 = listing(ws, t2 + 1, N_SKU, 'kcd_kk', wcols, hid2, height=36)
    for w in range(1, N_WH + 1):
        ws[f'{CL(3 + w)}{t2 + 1}'] = f'=IF(INDEX({r.wh("name")},{w})&""="","",INDEX({r.wh("name")},{w})&"")'
    cf_bad(ws, f'D{t2 + 2}:{CL(4 + N_WH)}{lst2}', f'N(D{t2 + 2})<-0.000001')
    # ③ 按主体
    t3 = lst2 + 2
    section(ws, t3, '③ 每个主体的存货（资产负债表的存货：期初＋采购＋调整－出库成本±调拨，按仓库所属的主体）')
    heads(ws, t3 + 1, 'A', ['', '主体', '月末存货金额', '年初存货金额'], height=24)
    for c in range(1, N_CO + 1):
        rr = t3 + 1 + c
        plain(ws, rr, 'B', f'=INDEX(gsd_clist,{c})&""')
        plain(ws, rr, 'C', f'=IF(B{rr}="","",INDEX(gsb_inv_e,{c}))', MONEY)
        plain(ws, rr, 'D', f'=IF(B{rr}="","",INDEX(gsb_inv_s,{c}))', MONEY)
    ct = t3 + 2 + N_CO
    total(ws, ct, 'B', '合计')
    total(ws, ct, 'C', f'=SUM(C{t3 + 2}:C{ct - 1})', MONEY)
    total(ws, ct, 'D', f'=SUM(D{t3 + 2}:D{ct - 1})', MONEY)
    plain(ws, ct + 1, 'B', '跟①月末金额合计的差（应为 0）')
    plain(ws, ct + 1, 'C', f'=ROUND(C{ct}-{ae_col}6,2)', MONEY)
    cf_bad(ws, f'C{ct + 1}', f'ABS(N(C{ct + 1}))>0.005')
    ROWS['jxc'] = dict(list0=7, last=lst, w0=t2 + 2, wlast=lst2, c0=t3 + 2, ct=ct)
    ws.freeze_panes = 'D7'
    landscape(ws)
    ws.print_area = f'A1:{last}{ct + 1}'


# ===================================================================================== 商品分析
SPFX_COLS = [('code', 'SKU编码'), ('name', '商品名称'), ('catn', '类别'), ('sq', '本月出库\n数量'), ('sqy', '本年出库\n数量'), ('scy', '本年销售\n成本'),
             ('qe', '月末库存\n数量'), ('ae', '月末库存\n金额'), ('avg', '近 3 个月\n日均出库'), ('sell', '可卖天数'), ('stat', '状态')]


def build_spfx(ws, r):
    last = CL(1 + len(SPFX_COLS))
    title(ws, '="商品分析（按 SKU，"&期间&"）"', last)
    note(ws, '① 每个有数的 SKU：本月、本年出库数量，本年销售成本，月末库存，近 3 个月（到选的月份）日均出库，可卖天数＝月末数量÷日均出库。状态：缺货＝月末没库存、'
             '近 3 个月有出库；库存紧张＝可卖天数低于【基础资料】设的天数；滞销＝【基础资料】设的月数里没有出库、还有库存；停售＝【商品】状态是停售。'
             '② 按商品类别汇总。', last, height=48)
    period_line(ws, 3, last, '="期间："&期间&"　库存紧张：可卖天数＜"&报_紧张天数&" 天　滞销："&报_滞销月数&" 个月没出库"')
    I = lambda key: (lambda i, x: f'INDEX(kcd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x))]
    for j, (k, h) in enumerate(SPFX_COLS):
        fm = None if k in ('code', 'name', 'catn', 'stat') else NUM if k in ('sq', 'sqy', 'qe') else '#,##0.00' if k == 'avg' else \
            '#,##0' if k == 'sell' else MONEY
        w = 14 if k == 'code' else 22 if k == 'name' else 10 if k in ('catn', 'stat') else 11
        fn = I(k)
        if k == 'sell':
            fn = lambda i, x: f'IF(INDEX(kcd_sell,{i})="","",INDEX(kcd_sell,{i}))'
        cols.append((CL(2 + j), h, w, fm, fn))
    hid = CL(3 + len(SPFX_COLS))
    lst = listing(ws, 5, N_SKU, 'kcd_kk', cols, hid, height=36, skip=1)
    total(ws, 6, 'B', '合计')
    for j, (k, h) in enumerate(SPFX_COLS):
        colx = CL(2 + j)
        if k in ('sq', 'sqy', 'scy', 'qe', 'ae'):
            total(ws, 6, colx, f'=SUM({colx}7:{colx}{lst})', NUM if k in ('sq', 'sqy', 'qe') else MONEY)
        elif k != 'code':
            total(ws, 6, colx)
    stc = CL(2 + [k for k, _ in SPFX_COLS].index('stat'))
    cf_bad(ws, f'{stc}7:{stc}{lst}', f'{stc}7="缺货"')
    cf_remind(ws, f'{stc}7:{stc}{lst}', f'OR({stc}7="库存紧张",{stc}7="滞销")')
    # ② by category
    t2 = lst + 2
    section(ws, t2, '② 按商品类别')
    heads(ws, t2 + 1, 'A', ['类别', 'SKU 数', '本月出库数量', '本年出库数量', '本年销售成本', '月末库存金额', '缺货', '库存紧张', '滞销'], height=30)
    c0 = t2 + 2
    n_c = N_SC + 1
    for k in range(0, N_SC + 1):
        rr = c0 + k
        cond = f'kcd_cat_i,{k},kcd_act,1'
        helper(ws, rr, 'O', f'=IF(COUNTIFS({cond})>0,1,0)', INT)
        helper(ws, rr, 'P', f'=SUM($O${c0}:O{rr})', INT)
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({k + 1},$P${c0}:$P${c0 + n_c - 1},0)-1,-1)', INT)
        kk = f'$Q{rr}'
        g = lambda body: f'=IF({kk}<0,"",{body})'
        cc = f'kcd_cat_i,{kk},kcd_act,1'
        plain(ws, rr, 'A', g(f'IF({kk}=0,"（没选类别）",INDEX({r.sc("name")},MAX(1,{kk}))&"")')).border = Border()
        plain(ws, rr, 'B', g(f'COUNTIFS({cc})'), INT).border = Border()
        plain(ws, rr, 'C', g(f'SUMIFS(kcd_sq,{cc})'), NUM).border = Border()
        plain(ws, rr, 'D', g(f'SUMIFS(kcd_sqy,{cc})'), NUM).border = Border()
        plain(ws, rr, 'E', g(f'SUMIFS(kcd_scy,{cc})'), MONEY).border = Border()
        plain(ws, rr, 'F', g(f'SUMIFS(kcd_ae,{cc})'), MONEY).border = Border()
        for colx, st in (('G', '缺货'), ('H', '库存紧张'), ('I', '滞销')):
            plain(ws, rr, colx, g(f'COUNTIFS({cc},kcd_stat,"{st}")'), INT).border = Border()
    c9 = c0 + n_c - 1
    lined(ws, f'A{c0}:I{c9}', f'$Q{c0}>=0')
    for cc in 'OPQ':
        ws.column_dimensions[cc].hidden = True
    ROWS['spfx'] = dict(list0=7, last=lst, c0=c0)
    ws.freeze_panes = 'D7'
    landscape(ws)
    helper(ws, 2, 'R', f'={c0 - 1}+MAX(1,MAX(P{c0}:P{c9}))', INT)
    ws.column_dimensions['R'].hidden = True
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${c9},'{ws.title}'!$R$2)"


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（主体）', JC, COc['tip'], CO0, CO1), ('基础资料（仓库）', JC, WHc['tip'], WH0, WH1),
              ('基础资料（币种）', JC, CURc['tip'], CUR0, CUR1), ('基础资料（平台）', JC, PFc['tip'], PF0, PF1),
              ('基础资料（商品类别）', JC, SCc['tip'], SC0, SC1), ('基础资料（资金账户）', JC, ACCc['tip'], ACC0, ACC1),
              ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1), ('月度汇率', HL, HL_TIP, R0, HL1), ('商品', SP, SPc['tip'], R0, SP1),
              ('店铺', DP, DPc['tip'], R0, DP1), ('往来单位', DW, DWc['tip'], R0, DW1), ('销售汇总', XS, XSc['tip'], R0, XS1),
              ('销售出库', CK, CKc['tip'], R0, CK1), ('平台账单', ZD, ZDc['tip'], R0, ZD1), ('账单导入', DR, DRc['tip'], R0, DR1),
              ('采购入库', CG, CGc['tip'], R0, CG1), ('库存调整', KC, KCc['tip'], R0, KC1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1),
              ('对账登记', DZ, DZc['tip'], R0, DZ1), ('期初余额', QC, QCc['tip'], R0, QC1), ('发票登记', FP, FPc['tip'], R0, FP1),
              ('账单分类', FL, FLc['tip'], R0, FL1)]
HOME_LEFT = [('净销售额', 'rev'), ('营业成本', 'cogs'), ('毛利', 'gp'), ('毛利率', 'gpr'), ('店铺费用（扣点、推广、快递等）', 'sexp'),
             ('店铺利润', 'contrib'), ('公共费用（工资、房租、存货损失、汇兑等）', 'cexp'), ('净利润', 'np'), ('净利率', 'npr'),
             ('汇兑收益（实现＋未实现；损失为负）', 'fxg')]
HOME_RIGHT = [('资金余额（所有账户，人民币）', 'cash'), ('其中外币账户（按月末汇率）', 'fcash'), ('应收平台款（未结算）', 'rp'),
              ('其中超期没结算', 'over'), ('平台保证金', 'dep'), ('存货', 'inv'), ('应付账款（供应商）', 'app'), ('预付账款（供应商）', 'apn'),
              ('短期借款', 'loan'), ('待查（资金台帐分类不对、导入没分类的，净额）', 'qnet')]
SKU_BAD_MSG = 'SKU 认不出来：编码、别名、商品名称都不在【商品】表（这行不算）'
HL_BAD_MSG = '有在用的外币没有汇率（这个月以前都没填过；用到它的行算不了）'


def build_home(ws, r):
    title(ws, '=公司名&" · 电商财务首页"', 'J', height=30)
    note(ws, '黄格选年份、月份（空着＝最后一笔记账的年月）、主体（空着＝全部主体）和店铺（月度利润看哪一家；空着＝看主体）。天天记的都在录入本：销售汇总、'
             '销售出库、平台账单／账单导入、采购入库、资金台帐…，这本自动出利润表、店铺损益、资产负债表、进销存、商品分析、平台对账、外币汇兑（报表都是人民币）。'
             '两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点名字可以跳过去。', 'J', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:J3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年份（空＝最后记账的年份）').font = F_TOTAL
    plain(ws, 4, 'C', '月份（空＝最后记账的月份）').font = F_TOTAL
    plain(ws, 4, 'E', '主体（空＝全部）').font = F_TOTAL
    plain(ws, 4, 'G', '店铺（月度利润看哪一家）').font = F_TOTAL
    ws.merge_cells('I4:J4')
    plain(ws, 4, 'I', '="期间："&期间&"　"&范围').font = F_SECTION
    from report109b import DataValidation_list
    dv = DataValidation_list(f"='{GSD}'!${GSB['cn']}${D0}:${GSB['cn']}${D0 + N_CO - 1}")
    ws.add_data_validation(dv)
    dv.add('F4')
    dv2 = DataValidation_list(f"='{DPG}'!${DPB['name']}${D0}:${DPB['name']}${D0 + N_DP - 1}")
    ws.add_data_validation(dv2)
    dv2.add('H4')
    widths(ws, {'A': 40, 'B': 15, 'C': 26, 'D': 15, 'E': 42, 'F': 16, 'G': 24, 'H': 18, 'I': 18, 'J': 18})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 利润（范围＝首页选的主体）')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年累计'])
    ROWS['home_left'] = rr + 2
    for i, (label, key) in enumerate(HOME_LEFT):
        x = rr + 2 + i
        sh = DPL if key in ('sexp', 'contrib') else WHB if key == 'fxg' else LR
        cc = plain(ws, x, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        cc.font = F_LINK
        for colx, mc in (('B', 'gsd_m,选月'), ('C', 'gsd_m,"<="&选月')):
            v = lambda k: f'SUMIFS(gsd_{k},gsd_c,主体准则,{mc})'
            if key == 'gpr':
                f = f'={ratio(colx + str(rr + 2 + 2), colx + str(rr + 2))}'
            elif key == 'npr':
                f = f'={ratio(colx + str(rr + 2 + 7), colx + str(rr + 2))}'
            elif key == 'sexp':
                f = f'={v("fee")}+{v("ad")}+{v("ship")}+{v("sfee")}+{v("pen")}-{v("pinc")}'
            elif key == 'cexp':
                f = f'={v("contrib")}-{v("np")}'
            elif key == 'fxg':
                f = f'=-{v("fx")}'
            else:
                f = f'={v(key)}'
            plain(ws, x, colx, f, PCT if key in ('gpr', 'npr') else MONEY)
    section(ws, rr, '② 月末（范围＝首页选的主体；人民币）', 'E')
    heads(ws, rr + 1, 'E', ['项目', '金额'])
    for i, (label, key) in enumerate(HOME_RIGHT):
        x = rr + 2 + i
        sh = {'cash': ZB, 'fcash': WHB, 'rp': PDZ, 'over': PDZ, 'dep': ZC, 'inv': JXC, 'app': YF, 'apn': YF, 'loan': ZC, 'qnet': ZC}[key]
        cc = plain(ws, x, 'E', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        cc.font = F_LINK
        if key == 'over':
            f = '=SUMIFS(dpg_over_c,dpg_co,主体准则,dpg_m,选月)'
        elif key == 'fcash':
            f = '=SUMIFS(hdd_vE,hdd_typ,1,hdd_fo,1,hdd_co,主体准则)'
        else:
            f = f'=SUMIFS(gsb_{key}_e,gsb_c2,主体准则)'
        plain(ws, x, 'F', f, MONEY)
    rr = rr + 2 + max(len(HOME_LEFT), len(HOME_RIGHT)) + 1
    section(ws, rr, '③ 平台对账（本月每家店的状态，范围＝首页选的主体）')
    heads(ws, rr + 1, 'A', ['状态', '店铺数'])
    ROWS['home_stat'] = rr + 2
    for i, st in enumerate(STATS):
        x = rr + 2 + i
        cc = plain(ws, x, 'A', f'=HYPERLINK("#\'{PDZ}\'!A1","{st}")')
        cc.font = F_LINK
        plain(ws, x, 'B', f'=COUNTIFS(dpg_stat,"{st}",dpg_m,选月,dpg_co,主体准则)', INT)
        if st not in ('✓', '待结'):
            cf_bad(ws, f'B{x}', f'B{x}>0')
    section(ws, rr, '④ 要处理的问题（录入表里红字的行数；橙色「注意」看一下就行）', 'C')
    heads(ws, rr + 1, 'C', ['录入表', '红字', '注意'])
    ROWS['home_tips'] = rr + 2
    for i, (label, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        x = rr + 2 + i
        rng_ = r.c(sh, cl, r0, r1)
        cc = plain(ws, x, 'C', f'=HYPERLINK("[{ENTRY_FILE}]\'{sh}\'!A1","{label}")' if r.ext else label)
        if r.ext:
            cc.font = F_LINK
        plain(ws, x, 'D', f'=SUMPRODUCT((LEN({rng_})>0)*(LEFT({rng_},2)<>"注意")*(LEFT({rng_},1)<>"（"))', INT)
        plain(ws, x, 'E', f'=SUMPRODUCT((LEFT({rng_},2)="注意")*1)', INT)
        cf_bad(ws, f'D{x}', f'D{x}>0')
        cf_remind(ws, f'E{x}', f'E{x}>0')
    # ⑤ checks
    cx = rr + 2 + max(len(STATS), len(ENTRY_TIPS)) + 1
    section(ws, cx, '⑤ 检查')
    ck_tip = r.c(CK, CKc['tip'], R0, CK1)
    hl_tip = r.c(HL, HL_TIP, R0, HL1)
    checks = [
        ('资产负债表（月末、年初）每个主体都平',
         '=IF(SUMPRODUCT((ABS(gsb_chk_e)>0.005)+(ABS(gsb_chk_s)>0.005))=0,"✔ 都平","✘ 有主体不平："&SUMPRODUCT((ABS(gsb_chk_e)>0.005)*1)&" 个（看【资产负债表】最后一行）")'),
        ('内部往来几个主体加起来是 0', '=IF(ABS(ROUND(SUM(gsb_inet_e),2))<0.005,"✔ 是 0","✘ 差 "&TEXT(SUM(gsb_inet_e),"#,##0.00")&"（期初余额的内部往来要对平）")'),
        ('库存按主体加起来＝总库存', '=IF(ABS(ROUND(SUM(gsb_inv_e)-SUM(kcd_ae),2))<0.005,"✔ 一样","✘ 差 "&TEXT(SUM(gsb_inv_e)-SUM(kcd_ae),"#,##0.00"))'),
        ('外币都有汇率', f'=IF(COUNTIF({hl_tip},"{HL_BAD_MSG}")=0,"✔ 都有","✘ "&COUNTIF({hl_tip},"{HL_BAD_MSG}")&" 个月有在用的外币没有汇率（看【月度汇率】）")'),
        ('外币店铺都选了币种', f'=IF(SUM({r.dp("nocur")})=0,"✔ 都选了","✘ "&SUM({r.dp("nocur")})&" 家店没选币种（看【店铺】）")'),
        ('账单导入都分了类', f'=IF(COUNTIFS({r.dr("use")},1,{r.dr("pj")},0)=0,"✔ 都分了","✘ "&COUNTIFS({r.dr("use")},1,{r.dr("pj")},0)&" 笔没分类（看【账单导入】橙色，补【账单分类】的关键词）")'),
        ('本月提现、充值跟资金台帐对得上', '=IF(COUNTIFS(dpg_wdbad,1,dpg_m,选月,dpg_co,主体准则)=0,"✔ 对得上","✘ "&COUNTIFS(dpg_wdbad,1,dpg_m,选月,dpg_co,主体准则)&" 家店对不上（看【平台对账】④）")'),
        ('本月没有两边都记的店', '=IF(COUNTIFS(dpg_both,1,dpg_m,选月,dpg_co,主体准则)=0,"✔ 没有","✘ "&COUNTIFS(dpg_both,1,dpg_m,选月,dpg_co,主体准则)&" 家店平台账单和账单导入都记了（会算两次）")'),
        ('销售出库的 SKU 都认得', f'=IF(COUNTIF({ck_tip},"{SKU_BAD_MSG}")=0,"✔ 都认得","✘ "&COUNTIF({ck_tip},"{SKU_BAD_MSG}")&" 行认不出（看【销售出库】红字，【商品】加别名编码）")'),
        ('月末库存数量是负数的 SKU', '=IF(COUNTIFS(kcd_ok,1,kcd_qe,"<-0.000001")=0,"✔ 没有","✘ "&COUNTIFS(kcd_ok,1,kcd_qe,"<-0.000001")&" 个（看【进销存汇总】红字）")'),
        ('出库都有成本（没进价时参考成本要填）', '=IF(COUNTIFS(kcd_nc,">0")=0,"✔ 都有","✘ "&COUNTIFS(kcd_nc,">0")&" 个 SKU 有出库时没有单价（【商品】填参考成本）")'),
        ('待查（资金台帐分类不对、导入没分类的钱，月末净额）', '=IF(ABS(SUM(gsb_qnet_e))<0.005,"✔ 没有","✘ "&TEXT(SUM(gsb_qnet_e),"#,##0.00")&"（看资金台帐红字、账单导入没分类的）")'),
        ('首页的主体、店铺', '=IF(AND(TRIM(\'首页\'!$F$4&"")<>"",选主体=0),"✘ 主体不在主体表，按全部主体算",IF(AND(TRIM(\'首页\'!$H$4&"")<>"",选店=0),"✘ 店铺不在店铺表，月度利润按主体看","✔"))'),
        (f'开账起 {N_MON} 个月以内', f'=IF(最后月序号<{N_MON},"✔ 用到第 "&最后月序号&" 个月","✘ 已经用到第 {N_MON} 个月：要开新账")'),
    ]
    ROWS['home_chk'] = cx + 1
    for i, (lab, f) in enumerate(checks):
        x = cx + 1 + i
        plain(ws, x, 'A', lab)
        ws.merge_cells(f'B{x}:E{x}')
        plain(ws, x, 'B', f)
        cf_bad(ws, f'B{x}', f'LEFT($B${x},1)="✘"')
    ex = cx + 1 + len(checks) + 1
    section(ws, ex, '⑥ 报表目录（点名字跳过去）')
    for i, n in enumerate(VISIBLE[1:]):
        cc = plain(ws, ex + 1 + i, 'A', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        cc.font = F_LINK
    end = ex + len(VISIBLE)
    ws.print_area = f'A1:J{end}'
    landscape(ws)
