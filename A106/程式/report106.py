"""Build A106-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 selectors
(年 B4, 月 D4, 公司 F4): 本月 / 本年累计 flows, balances at 月末 (and 年初)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border
from openpyxl.workbook.defined_name import DefinedName
from rbase106 import *
import ledger106
from ledger106 import DPA, DPB, GSA, GSB, WLc, ZHc, KC_PL, dpa_row, gsa_row
import guide106

TABS = {HOME: TAB_NAVY, LR: TAB_GREEN, DPL: TAB_GREEN, YD: TAB_GREEN, ZC: TAB_GREEN, JXC: TAB_BLUE, PDZ: TAB_PURPLE, DPD: TAB_PURPLE,
        YF: TAB_ORANGE, GYD: TAB_ORANGE, FYF: TAB_BLUE, ZB: TAB_BLUE, FPH: TAB_PURPLE, SM: TAB_GRAY}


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
    ledger106.build_kcd(s[KCD], r)
    ledger106.build_ckd(s[CKD], r)
    ledger106.build_dpg(s[DPG], r)
    ledger106.build_gsd(s[GSD], r)
    ledger106.build_wld(s[WLD], r)
    ledger106.build_zhd(s[ZHD], r)
    stmt_names(s[DPD], s[GYD])
    ledger106.build_dzd(s[DZD], r)
    build_lr(s[LR], r)
    build_dpl(s[DPL], r)
    build_yd(s[YD], r)
    build_zc(s[ZC], r)
    build_jxc(s[JXC], r)
    build_pdz(s[PDZ], r)
    build_dpd(s[DPD], r)
    build_yf(s[YF], r)
    build_gyd(s[GYD], r)
    build_fy(s[FYF], r)
    build_zb(s[ZB], r)
    build_fph(s[FPH], r)
    build_sm(s[SM], r)
    build_home(s[HOME], r)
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


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def period_line(ws, row, last, text='="期间："&期间&"（本月、本年累计；余额是月末的）　范围："&范围&"（在【首页】改年份、月份、公司）"'):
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


CO_COLS = [CL(2 + c) for c in range(N_CO)]          # B..I：每家公司一栏
TOT_COL = CL(2 + N_CO)                                # J：合计


def co_header(ws, row, first='项目'):
    heads(ws, row, 'A', [first] + [''] * N_CO + ['合计'], height=30)
    for c, colx in enumerate(CO_COLS, 1):
        ws[f'{colx}{row}'] = f'=IF(INDEX(gsd_clist,{c})="","（第{c}家）",INDEX(gsd_clist,{c}))'


# ===================================================================================== 利润表（每家公司一栏＋合计）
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
    title(ws, '="利润表（每家公司一栏，"&期间&"）"', last)
    note(ws, '收入＝销售汇总的净销售额（含税，内帐口径）；营业成本＝出库数量×那个仓库、商品类别那个月的加权平均单价；平台扣点、推广费、快递费、其他店铺费用＝销售汇总记的'
             '加上资金台帐「费用」选了这些项目的；平台其他扣款、收入＝平台账单；存货损失＝库存调整；工资、房租、税金…＝资金台帐的「费用」按利润表项目；'
             '跨公司的（别家仓库发货、别家账户付钱）只记内部往来，不影响利润。合计＝几家公司加起来（内部往来不算收入成本，不用抵销）。', last, height=48)
    period_line(ws, 3, last)
    r1 = pl_block(ws, 5, '① 本月', 'gsd_m,选月')
    r2 = pl_block(ws, r1 + len(PL_LINES) + 3, '② 本年累计（1 月～选的月份）', 'gsd_m,"<="&选月')
    ROWS['lr'] = dict(m0=r1, y0=r2)
    widths(ws, dict({'A': 40, TOT_COL: 15}, **{c: 13 for c in CO_COLS}))
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{r2 + len(PL_LINES) + 1}'


# ===================================================================================== 店铺损益（每家店、每个平台）
STORE_COLS = [('rev', '净销售额'), ('cogs', '营业成本'), ('gp', '毛利'), ('gpr', '毛利率'), ('fee', '平台扣点'), ('ad', '推广费'),
              ('ship', '快递物流费'), ('sfee', '其他店铺费用'), ('pnet', '平台扣款净额'), ('contrib', '店铺利润'),
              ('cr', '店铺利润率'), ('dir', '其他直接费用'), ('alloc', '分摊公共费用'), ('np', '净利润')]
SC0 = 5                                                # metrics start in column E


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


def store_table(ws, top, label, month):
    """month=True: the 首页 month; False: 1..选月"""
    section(ws, top, label)
    if month:
        val_i = lambda i: (lambda k: f'INDEX(dpg_{k},(INDEX(dpb_s2,{i})-1)*12+选月)')
    else:
        val_i = lambda i: (lambda k: f'SUMIFS(dpg_{k},dpg_s,INDEX(dpb_s2,{i}),dpg_m,"<="&选月)')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '店铺', 18, None, lambda i, x: f'INDEX(dpb_name,{i})'),
            ('C', '平台', 8, None, lambda i, x: f'INDEX(dpb_pln,{i})'), ('D', '公司', 10, None, lambda i, x: f'INDEX(dpb_con,{i})')]
    for j, (k, h) in enumerate(STORE_COLS):
        cols.append((CL(SC0 + j), h, 12, PCT if k in ('gpr', 'cr') else MONEY,
                     (lambda kk: (lambda i, x: store_metric(kk, val_i(i))))(k)))
    hid = CL(SC0 + len(STORE_COLS) + 1)
    last = listing(ws, top + 1, N_DP, 'dpb_kk', cols, hid, height=44, skip=3)
    tr_, un = top + 2, top + 3
    list0 = top + 5
    total(ws, tr_, 'A')
    total(ws, tr_, 'B', '合计')
    total(ws, tr_, 'C')
    total(ws, tr_, 'D')
    for j, (k, h) in enumerate(STORE_COLS):
        colx = CL(SC0 + j)
        if k == 'gpr':
            total(ws, tr_, colx, f'={ratio(CL(SC0 + 2) + str(tr_), CL(SC0) + str(tr_))}', PCT)
        elif k == 'cr':
            total(ws, tr_, colx, f'={ratio(CL(SC0 + 9) + str(tr_), CL(SC0) + str(tr_))}', PCT)
        else:
            total(ws, tr_, colx, f'=SUM({colx}{list0}:{colx}{last})', MONEY)
    npcol = CL(SC0 + len(STORE_COLS) - 1)
    mc = 'gsd_m,选月' if month else 'gsd_m,"<="&选月'
    plain(ws, un, 'B', '减：没分到店铺的公共费用（公司那个月没有销售）')
    plain(ws, un, npcol, f'=SUMIFS(gsd_unalloc,gsd_c,公司准则,{mc})', MONEY)
    plain(ws, un + 1, 'B', '公司净利润（＝利润表）')
    total(ws, un + 1, npcol, f'={npcol}{tr_}-{npcol}{un}', MONEY)
    return dict(list0=list0, last=last, tot=tr_, un=un, hid=hid)


def plat_table(ws, top, label, month):
    section(ws, top, label)
    heads(ws, top + 1, 'A', ['序号', '平台', '店铺数', ''] + [h for _, h in STORE_COLS], height=44)
    mc = '选月' if month else '"<="&选月'
    r0 = top + 2
    for p in range(1, N_PF + 1):
        rr = r0 + p - 1
        val = lambda k: f'SUMIFS(dpg_{k},dpg_pl,{p},dpg_co,公司准则,dpg_m,{mc})'
        plain(ws, rr, 'A', p, INT)
        plain(ws, rr, 'B', f'=INDEX({R_ext[0].pf("name")},{p})&""')
        plain(ws, rr, 'C', f'=IF(B{rr}="","",COUNTIFS(dpb_act,1,dpb_s2,">0",dpb_pln,B{rr}))', INT)
        for j, (k, h) in enumerate(STORE_COLS):
            plain(ws, rr, CL(SC0 + j), f'=IF(B{rr}="","",{store_metric(k, val)})', PCT if k in ('gpr', 'cr') else MONEY)
    tr_ = r0 + N_PF
    total(ws, tr_, 'B', '合计')
    for j, (k, h) in enumerate(STORE_COLS):
        colx = CL(SC0 + j)
        if k == 'gpr':
            total(ws, tr_, colx, f'={ratio(CL(SC0 + 2) + str(tr_), CL(SC0) + str(tr_))}', PCT)
        elif k == 'cr':
            total(ws, tr_, colx, f'={ratio(CL(SC0 + 9) + str(tr_), CL(SC0) + str(tr_))}', PCT)
        else:
            total(ws, tr_, colx, f'=SUM({colx}{r0}:{colx}{tr_ - 1})', MONEY)
    return dict(r0=r0, tot=tr_)


R_ext = []


def build_dpl(ws, r):
    R_ext[:] = [r]
    last = CL(SC0 + len(STORE_COLS) - 1)
    title(ws, '="店铺损益（"&期间&"，"&范围&"）"', last)
    note(ws, '每家店一行：净销售额、营业成本（出库数量×加权单价）、平台扣点、推广费、快递费、其他店铺费用、平台扣款净额（罚款、运费险－补贴、奖励）＝店铺利润；'
             '平台扣款净额＝平台账单的其他扣款－其他收入；资金台帐记到这家店的工资、房租等是「其他直接费用」；公司层面的费用（没选店铺的）和存货损失按【基础资料】的分摊方式（按销售额或按权重）'
             '每个月分到这家公司的店铺，是「分摊公共费用」。公司那个月没有销售的，分不出去，列在合计下面。③④按平台汇总（同一个平台的店加起来）。', last, height=48)
    period_line(ws, 3, last)
    t1 = store_table(ws, 5, '① 本月（每家店）', True)
    t2 = store_table(ws, t1['last'] + 2, '② 本年累计（每家店）', False)
    p1 = plat_table(ws, t2['last'] + 2, '③ 本月按平台', True)
    p2 = plat_table(ws, p1['tot'] + 3, '④ 本年累计按平台', False)
    ROWS['dpl'] = dict(m=t1, y=t2, pm=p1, py=p2)
    ws.freeze_panes = 'C5'
    landscape(ws)
    ws.print_area = f'A1:{last}{p2["tot"]}'


# ===================================================================================== 月度利润
def build_yd(ws, r):
    last = 'N'
    title(ws, '="月度利润（"&选年&"年每个月，"&范围&"）"', last)
    note(ws, '首页选的年份 1～12 月每个月的利润表（范围＝首页选的公司，空着＝全部公司），最后一栏是 1 月到首页选的月份的累计。数从【利润表】同一个底稿来。',
         last, height=36)
    period_line(ws, 3, last)
    heads(ws, 5, 'A', ['项目'] + [''] * 12 + ['本年累计\n（到选的月份）'], height=30)
    for m in range(1, 13):
        ws.cell(5, 1 + m).value = f'=选年&"年{m}月"'
    r0 = 6
    for i, (k, lab) in enumerate(PL_LINES):
        rr = r0 + i
        bold = k in ('gp', 'contrib', 'pbt', 'np')
        (total if bold else plain)(ws, rr, 'A', lab)
        for m in range(1, 13):
            (total if bold else plain)(ws, rr, CL(1 + m), f'=SUMIFS(gsd_{k},gsd_c,公司准则,gsd_m,{m})', MONEY)
        total(ws, rr, 'N', f'=SUMIFS(gsd_{k},gsd_c,公司准则,gsd_m,"<="&选月)', MONEY)
    rv, gp, np_ = (r0 + PLK.index(k) for k in ('rev', 'gp', 'np'))
    for j, (lab, num) in enumerate((('毛利率', gp), ('净利率', np_))):
        rr = r0 + len(PL_LINES) + j
        plain(ws, rr, 'A', lab)
        for cc in range(2, 15):
            colx = CL(cc)
            plain(ws, rr, colx, f'={ratio(colx + str(num), colx + str(rv))}', PCT)
    ROWS['yd'] = dict(r0=r0)
    widths(ws, dict({'A': 40, 'N': 15}, **{CL(1 + m): 12 for m in range(1, 13)}))
    ws.freeze_panes = 'B6'
    landscape(ws)
    ws.print_area = f'A1:N{r0 + len(PL_LINES) + 1}'


# ===================================================================================== 资产负债表（每家公司一栏＋合计）
BS_ROWS = [('h', '资产'), ('cash', '货币资金'), ('rp', '应收平台款（未结算）'), ('apn', '预付账款（供应商）'), ('fpos', '预付推广、快递等店铺费用'),
           ('dep', '平台保证金'), ('op', '其他应收款'), ('qpos', '待查（付出去还没分类的钱）'), ('inv', '存货'), ('ipos', '内部往来（别的公司欠的）'),
           ('ta', '资产合计'), ('h', '负债'), ('app', '应付账款（供应商）'), ('fneg', '应付快递、推广等店铺费用'), ('rn', '预收平台款（结算多于销售）'),
           ('on', '其他应付款'), ('priv', '个人垫付（私户余额是负数）'), ('qneg', '待查（收进来还没分类的钱）'), ('ineg', '内部往来（欠别的公司的）'),
           ('loan', '短期借款'), ('tl', '负债合计'), ('h', '所有者权益'), ('cap', '实收资本'), ('ure', '未分配利润（开账倒算＋累计利润－分红取用）'),
           ('te', '所有者权益合计'), ('tle', '负债和所有者权益合计'), ('chk', '核对：资产－负债－所有者权益（应为 0）')]
BS_ASSET = ['cash', 'rp', 'apn', 'fpos', 'dep', 'op', 'qpos', 'inv', 'ipos']
BS_LIAB = ['app', 'fneg', 'rn', 'on', 'priv', 'qneg', 'ineg', 'loan']
BS_EQ = ['cap', 'ure']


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
    title(ws, '="资产负债表（每家公司一栏，"&期间&"末）"', last)
    note(ws, '每家公司一栏，余额都从录入本算：货币资金＝这家公司的账户（含平台钱包），应收平台款＝每家店的未结算（期初＋净销售额－平台扣点－结算到账，负数算预收），'
             '存货＝仓库所属公司的库存，应付、预付按每个供应商、每家公司分正负，预付推广／应付快递＝销售汇总记的推广费、快递费、其他费用跟付出去的差，'
             '内部往来＝跨公司的（别家仓库发货、别家账户付钱、公司之间转账）。未分配利润＝开账倒算（期初资产－负债－实收资本）＋开账以来的利润－分红取用。'
             '最后一行核对每家都要是 0。合计栏的内部往来是几家加起来的净额（应该是 0）。', last, height=60)
    period_line(ws, 3, last, '="月末：' + '"&TEXT(月末,"yyyy年m月d日")&"　年初：' + '"&TEXT(年初日,"yyyy年m月d日")&"（开账那年＝开账那天）"')
    rows_e = bs_block(ws, 5, '① 月末', 'e')
    top2 = max(rows_e.values()) + 3
    rows_s = bs_block(ws, top2, '② 年初', 's')
    ROWS['zc'] = dict(e=rows_e, s=rows_s)
    widths(ws, dict({'A': 40, TOT_COL: 15}, **{c: 13 for c in CO_COLS}))
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{max(rows_s.values())}'


# ===================================================================================== 进销存汇总
JXC_COLS = [('whn', '仓库'), ('catn', '商品类别'), ('unit', '单位'), ('qb', '月初数量'), ('ab', '月初金额'), ('pq', '本月入库数量'),
            ('pa', '本月入库金额'), ('sq', '本月出库数量'), ('sc', '本月出库成本'), ('jq', '本月调整数量'), ('ja', '本月调整金额'),
            ('qe', '月末数量'), ('ae', '月末金额'), ('ue', '月末单价'), ('pay', '本年入库金额'), ('scy', '本年出库成本'), ('jay', '本年调整金额')]


def build_jxc(ws, r):
    last = CL(1 + len(JXC_COLS))
    title(ws, '="进销存汇总（仓库×商品类别，"&期间&"，"&范围&"的仓库）"', last)
    note(ws, '每个仓库、商品类别一行：月初＋入库（采购，退货是负数）－出库（销售汇总的出库数量－退货入库数量）＋调整（盘盈盘亏、报损）＝月末。成本按月一次加权平均：'
             '这个月的单价＝（月初金额＋本月入库金额）÷（月初数量＋本月入库数量），出库成本＝出库数量×单价；调整没填金额的也按这个单价。月末数量是负数的（红字）'
             '＝出库比库存多：查有没有漏记采购、期初。', last, height=48)
    period_line(ws, 3, last)
    I = lambda key: (lambda i, x: f'INDEX(kcd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x))]
    for j, (k, h) in enumerate(JXC_COLS):
        fm = None if k in ('whn', 'catn', 'unit') else NUM if k in ('qb', 'pq', 'sq', 'jq', 'qe') else '#,##0.00##' if k == 'ue' else MONEY
        w = 12 if k in ('whn', 'catn') else 6 if k == 'unit' else 10 if k in ('qb', 'pq', 'sq', 'jq', 'qe') else 11 if k == 'ue' else 14
        cols.append((CL(2 + j), h, w, fm, I(k)))
    hid = CL(3 + len(JXC_COLS))
    lst = listing(ws, 5, N_PAIR, 'kcd_kk', cols, hid, height=36, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for j, (k, h) in enumerate(JXC_COLS):
        colx = CL(2 + j)
        if k in ('catn', 'unit', 'ue'):
            total(ws, 6, colx)
        elif k != 'whn':
            total(ws, 6, colx, f'=SUM({colx}7:{colx}{lst})', NUM if k in ('qb', 'pq', 'sq', 'jq', 'qe') else MONEY)
    qe_col = CL(2 + [k for k, _ in JXC_COLS].index('qe'))
    cf_bad(ws, f'{qe_col}7:{qe_col}{lst}', f'N({qe_col}7)<-0.000001')
    ROWS['jxc'] = dict(list0=7, last=lst)
    ws.freeze_panes = 'D7'
    landscape(ws)
    print_rows(ws, CL(4 + len(JXC_COLS)), 6, 'kcd_kk', last, lst)


# ===================================================================================== 平台对账
PDZ_COLS = [('rb', '月初未结算'), ('due', '本月应结\n（净销售额－平台扣点）'), ('settle', '本月结算到账'),
            ('re', '月末未结算'), ('over', '其中超期'), ('feex', '平台扣点\n（销售汇总）'), ('feebill', '平台扣费\n（平台账单）'),
            ('fdiff', '扣点差额'), ('wbe', '结算账户\n月末余额'), ('wthe', '平台显示余额\n（对账登记）'), ('wdiff', '余额差额'),
            ('sthe', '平台显示待结算\n（对账登记）'), ('sdiff', '待结算差额'), ('stat', '状态')]


def build_pdz(ws, r):
    last = CL(4 + len(PDZ_COLS))
    title(ws, '="平台对账（"&期间&"，"&范围&"的店铺）"', last)
    note(ws, '① 每家店这个月：月初未结算＋本月应结（净销售额－平台扣点）－本月结算到账（平台账单的结算货款－平台扣费－售后退款，加上资金台帐的店铺回款）＝月末未结算'
             '（就是应收平台款）。超期＝月末未结算里，比结算周期＋宽限天数还早的销售还没结算的部分。扣点差额＝销售汇总记的平台扣点－平台账单实际扣的（日子不同会有差，'
             '一直累积就要查）。结算账户月末余额跟对账登记里平台显示的余额比，待结算跟平台后台显示的待结算比。状态：✓＝结清，待结＝还在结算周期里，超期、多结'
             '（结算比销售多：漏记销售？）、余额不符要查。② 每家店每个月的状态（最后一笔记账那个月以后空着）。③ 这个月对账登记有差额的（银行、钱包、待结算、供应商）。', last, height=72)
    period_line(ws, 3, last)
    row_of = lambda i: f'(INDEX(dpb_s2,{i})-1)*12+选月'
    src = {'rb': lambda i: f'INDEX(dpb_rb,{i})', 'due': lambda i: f'INDEX(dpg_rev,{row_of(i)})-INDEX(dpg_feex,{row_of(i)})',
           'settle': lambda i: f'INDEX(dpg_settle,{row_of(i)})', 're': lambda i: f'INDEX(dpb_re,{i})',
           'over': lambda i: f'INDEX(dpg_over,{row_of(i)})', 'feex': lambda i: f'INDEX(dpg_feex,{row_of(i)})',
           'feebill': lambda i: f'INDEX(dpg_feebill,{row_of(i)})',
           'fdiff': lambda i: f'INDEX(dpg_feex,{row_of(i)})-INDEX(dpg_feebill,{row_of(i)})',
           'wbe': lambda i: f'INDEX(dpb_wbe,{i})', 'wthe': lambda i: f'INDEX(dpb_wthe,{i})', 'wdiff': lambda i: f'INDEX(dpb_wdiff,{i})',
           'sthe': lambda i: f'INDEX(dpb_sthe,{i})', 'sdiff': lambda i: f'INDEX(dpb_sdiff,{i})',
           'stat': lambda i: f'IF(选月<1,"",INDEX(dpg_stat,{row_of(i)}))'}
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '店铺', 18, None, lambda i, x: f'INDEX(dpb_name,{i})'),
            ('C', '平台', 8, None, lambda i, x: f'INDEX(dpb_pln,{i})'), ('D', '公司', 10, None, lambda i, x: f'INDEX(dpb_con,{i})')]
    for j, (k, h) in enumerate(PDZ_COLS):
        cols.append((CL(5 + j), h, 9 if k == 'stat' else 12, None if k == 'stat' else MONEY, (lambda kk: (lambda i, x: src[kk](i)))(k)))
    section(ws, 5, '① 本月每家店')
    hid = CL(6 + len(PDZ_COLS))
    lst = listing(ws, 6, N_DP, 'dpb_kk', cols, hid, height=58, skip=1)
    total(ws, 7, 'B', '合计')
    for j, (k, h) in enumerate(PDZ_COLS):
        colx = CL(5 + j)
        if k in ('wthe', 'wdiff', 'sthe', 'sdiff', 'stat', 'wbe'):
            total(ws, 7, colx)
        else:
            total(ws, 7, colx, f'=SUM({colx}8:{colx}{lst})', MONEY)
    stc = CL(4 + len(PDZ_COLS))
    cf_bad(ws, f'{stc}8:{stc}{lst}', f'OR({stc}8="超期",{stc}8="余额不符")')
    cf_remind(ws, f'{stc}8:{stc}{lst}', f'{stc}8="多结"')
    for k in ('over', 'wdiff', 'sdiff', 'fdiff'):
        colx = CL(5 + [kk for kk, _ in PDZ_COLS].index(k))
        cf_remind(ws, f'{colx}8:{colx}{lst}', f'ABS(N({colx}8))>0.005')
    # ② 12 months
    top = lst + 2
    section(ws, top, '="② "&选年&"年每家店每个月的状态（✓ 结清、待结、超期、多结、余额不符）"')
    mcols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '店铺', None, None, lambda i, x: f'INDEX(dpb_name,{i})')]
    for m in range(1, 13):
        mcols.append((CL(2 + m), f'{m}月', None, None, (lambda mm: (lambda i, x: f'INDEX(dpg_stat,(INDEX(dpb_s2,{i})-1)*12+{mm})'))(m)))
    hid2 = CL(6 + len(PDZ_COLS) + 1)
    lst2 = listing(ws, top + 1, N_DP, 'dpb_kk', mcols, hid2, height=24)
    cf_bad(ws, f'C{top + 2}:N{lst2}', f'OR(C{top + 2}="超期",C{top + 2}="余额不符")')
    cf_remind(ws, f'C{top + 2}:N{lst2}', f'C{top + 2}="多结"')
    # ③ 对账登记 differences this month
    top3 = lst2 + 2
    section(ws, top3, '③ 这个月对账登记有差额的（银行、钱包、平台待结算、供应商）')
    dz = r.dz
    # same columns as ①: B 名称（账户、店铺、供应商）, C 类别, D 公司; the numbers in the 12-wide columns from E
    kd = lambda i: f'MAX(1,INDEX({dz("kind")},{i}))'
    ai, si, pi = (lambda i: f'MAX(1,INDEX({dz("acc_i")},{i}))'), (lambda i: f'MAX(1,INDEX({dz("s_i")},{i}))'), \
        (lambda i: f'MAX(1,INDEX({dz("p_i")},{i}))')
    aco = lambda i: f'N(INDEX(zhd_co,{ai(i)}))'
    dco = lambda i: f'N(INDEX({dz("co_i")},{i}))'
    dcols = [('A', '序号', None, INT, lambda i, x: str(x)),
             ('B', '对账对象', None, None,
              lambda i, x: f'CHOOSE({kd(i)},INDEX(zhd_name,{ai(i)}),INDEX(dpb_name,{si(i)}),INDEX(wld_name,{pi(i)}))&""'),
             ('C', '类别', None, None, lambda i, x: f'CHOOSE({kd(i)},"账户","待结算","供应商")'),
             ('D', '公司', None, None,
              lambda i, x: (f'CHOOSE({kd(i)},IF({aco(i)}=0,"",INDEX(gsb_cn,MAX(1,{aco(i)}))&""),INDEX(dpb_con,{si(i)})&"",'
                            f'IF({dco(i)}=0,"全部",INDEX(gsb_cn,MAX(1,{dco(i)}))&""))')),
             ('E', '日期', None, DATE, lambda i, x: f'INDEX({dz("date_u")},{i})'),
             ('F', '我方余额', None, MONEY, lambda i, x: f'INDEX({dz("ours")},{i})'),
             ('G', '对方余额', None, MONEY, lambda i, x: f'INDEX({dz("theirs")},{i})'),
             ('H', '差额（我方－对方）', None, MONEY, lambda i, x: f'INDEX({dz("diff")},{i})'),
             ('I', '备注', None, None, lambda i, x: f'INDEX({dz("note")},{i})&""')]
    hid3 = CL(6 + len(PDZ_COLS) + 2)
    lst3 = listing(ws, top3 + 1, 60, 'dzd_kr', dcols, hid3, height=24)
    ROWS['pdz'] = dict(list0=8, last=lst, m0=top + 2, d0=top3 + 2, dlast=lst3)
    ws.freeze_panes = 'C8'
    landscape(ws)
    ws.print_area = f'A1:{last}{lst3}'


# ===================================================================================== 对账单（店铺、供应商）
def stmt_names(ws_d, ws_g):
    """selectors of the two statements and their short names (used by 对账底稿)"""
    q = lambda sh, ref: f"'{sh}'!${ref[0]}${ref[1:]}"
    items = [
        ('单店', f"=IF({tr(q(DPD, 'B3'))}=\"\",0,IFERROR(MATCH({tr(q(DPD, 'B3'))},dpb_name,0),0))", INT),
        ('单起', f"=IF(ISNUMBER({q(DPD, 'E3')}),INT({q(DPD, 'E3')}),月初)", DATE),
        ('单止', f"=IF(ISNUMBER({q(DPD, 'G3')}),INT({q(DPD, 'G3')}),月末)", DATE),
    ]
    hidden_names(ws_d, items, 'Y', 'Z')
    items = [
        ('单商', f"=IF({tr(q(GYD, 'B3'))}=\"\",0,IFERROR(MATCH({tr(q(GYD, 'B3'))},wld_name,0),0))", INT),
        ('单司', f"=IF({tr(q(GYD, 'E3'))}=\"\",0,IFERROR(MATCH({tr(q(GYD, 'E3'))},gsd_clist,0),0))", INT),
        ('单起2', f"=IF(ISNUMBER({q(GYD, 'G3')}),INT({q(GYD, 'G3')}),月初)", DATE),
        ('单止2', f"=IF(ISNUMBER({q(GYD, 'I3')}),INT({q(GYD, 'I3')}),月末)", DATE),
    ]
    hidden_names(ws_g, items, 'Y', 'Z')


def stmt_lines(ws, top, n, kname, cols, hid, open_ref, delta):
    """lines of a statement: key = k-th smallest; delta(key-cells) = the line's change of the balance; last column = running balance"""
    heads(ws, top, 'A', [c[1] for c in cols], height=30)
    for colx, _, w, _, _ in cols:
        if w:
            ws.column_dimensions[colx].width = w
    balc = cols[-1][0]
    for k in range(1, n + 1):
        rr = top + k
        key = f'${hid}{rr}'
        helper(ws, rr, hid, f'=IFERROR(SMALL({kname},{k}),0)', '0')
        for colx, _, _, fm, fn in cols[:-1]:
            plain(ws, rr, colx, f'=IF({key}=0,"",{fn(key, k)})', fm).border = Border()
        prev = open_ref if k == 1 else f'{balc}{rr - 1}'
        plain(ws, rr, balc, f'=IF({key}=0,"",ROUND(N({prev})+{delta(rr)},2))', MONEY).border = Border()
    lined(ws, f'A{top + 1}:{balc}{top + n}', f'${hid}{top + 1}>0')
    ws.column_dimensions[hid].hidden = True
    return top + n


def stmt_head(ws, labels, sel):
    """row 3: selectors (label, cell, fmt, merge-to); row 4 labels / row 5 values of the four totals at B, D, G, I"""
    for lab, ref, fm, mto in sel:
        plain(ws, 3, chr(ord(ref[0]) - 1), lab).font = F_TOTAL
        if mto:
            ws.merge_cells(f'{ref}:{mto}')
        inp(ws, 3, ref[0], None, fm)
    for colx, lab in zip('BDGI', labels):
        plain(ws, 4, colx, lab).font = F_TOTAL


def build_dpd(ws, r):
    last = 'I'
    title(ws, '="店铺对账单（"&IF(单店=0,"选一家店",INDEX(dpb_name,单店)&" · "&INDEX(dpb_pln,单店)&" · "&INDEX(dpb_con,单店))&"）"', last)
    note(ws, '黄格选店铺和起止日期（日期空着＝首页选的那个月）。按日期列出这家店的销售汇总（应结＝净销售额－平台扣点）、平台账单的结算净额（结算货款－平台扣费－售后退款）'
             '和资金台帐的店铺回款，逐行算未结算余额（应收平台款）。期末未结算应该等于平台后台显示的「待结算」，不一样的在【对账登记】登一行就会比较。'
             '最多列 300 行。', last, height=48)
    stmt_head(ws, ['期初未结算', '本期应结', '本期结算到账', '期末未结算'],
              [('店铺', 'B3', None, 'C3'), ('起始日期（空＝首页的月）', 'E3', DATE_CN, None), ('截止日期', 'G3', DATE_CN, None)])
    ws.merge_cells('H3:I3')
    plain(ws, 3, 'H', '=TEXT(单起,"yyyy-m-d")&" ～ "&TEXT(单止,"yyyy-m-d")')
    dv = DataValidation_list(f"='{DPG}'!${DPB['name']}${D0}:${DPB['name']}${D0 + N_DP - 1}")
    ws.add_data_validation(dv)
    dv.add('B3')
    x, d, z = r.xs, r.zd, r.zj
    s_ = '单店'
    open_ = (f'IF({s_}=0,0,ROUND(N(INDEX({r.dp("r0")},{s_}))+SUMIFS({x("net")},{x("s_i")},{s_},{x("mi")},">0",{x("date_u")},"<"&单起)'
             f'-SUMIFS({x("fee")},{x("s_i")},{s_},{x("mi")},">0",{x("date_u")},"<"&单起)'
             f'-SUMIFS({d("snet")},{d("s_i")},{s_},{d("mi")},">0",{d("date_u")},"<"&单起)'
             f'-SUMIFS({z("net")},{z("s_i")},{s_},{z("eff")},{CT["店铺回款"]},{z("date_u")},"<"&单起),2))')
    total(ws, 5, 'B', f'={open_}', MONEY)
    src = lambda key: f'INT(MOD({key},100000)/20000)'
    row_ = lambda key: f'MOD({key},20000)'
    pick = lambda key, a, b, c_: f'CHOOSE({src(key)}+1,{a},{b},{c_})'
    cols = [('A', '序号', 5, INT, lambda key, k: str(k)), ('B', '日期', 13, DATE, lambda key, k: f'INT({key}/100000)'),
            ('C', '类型', 10, None, lambda key, k: pick(key, '"销售汇总"', '"平台账单"', '"店铺回款"')),
            ('D', '摘要／备注', 24, None, lambda key, k: pick(key, f'INDEX({x("note")},{row_(key)})&""', f'INDEX({d("note")},{row_(key)})&""',
                                                           f'INDEX({z("memo")},{row_(key)})&""')),
            ('E', '净销售额', 13, MONEY, lambda key, k: f'IF({src(key)}=0,N(INDEX({x("net")},{row_(key)})),"")'),
            ('F', '平台扣点', 12, MONEY, lambda key, k: f'IF({src(key)}=0,N(INDEX({x("fee")},{row_(key)})),"")'),
            ('G', '应结金额', 13, MONEY, lambda key, k: f'IF({src(key)}=0,N(INDEX({x("net")},{row_(key)}))-N(INDEX({x("fee")},{row_(key)})),"")'),
            ('H', '结算到账', 13, MONEY, lambda key, k: f'IF({src(key)}=1,INDEX({d("snet")},{row_(key)}),IF({src(key)}=2,INDEX({z("net")},{row_(key)}),""))'),
            ('I', '未结算余额', 14, MONEY, None)]
    lst = stmt_lines(ws, 6, LIST_ST, 'dzd_ka', cols, 'K', 'B5', lambda rr: f'N(G{rr})-N(H{rr})')
    total(ws, 5, 'D', f'=ROUND(SUM(G7:G{lst}),2)', MONEY)
    total(ws, 5, 'G', f'=ROUND(SUM(H7:H{lst}),2)', MONEY)
    total(ws, 5, 'I', '=ROUND(B5+D5-G5,2)', MONEY)
    plain(ws, 5, 'E', f'=IF(COUNT(dzd_ka)>{LIST_ST},"✘ 超过 {LIST_ST} 行，只列前 {LIST_ST} 行：起止日期选短一点","")')
    cf_bad(ws, 'E5', 'LEFT($E$5,1)="✘"')
    ws.column_dimensions['A'].width = 6
    ROWS['dpd'] = dict(list0=7, last=lst)
    ws.freeze_panes = 'A7'
    landscape(ws, portrait=True)
    helper(ws, 2, 'L', f'=6+MAX(1,MIN({LIST_ST},COUNT(dzd_ka)))', INT)
    ws.column_dimensions['L'].hidden = True
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$I$1:$I${lst},'{ws.title}'!$L$2)"


def DataValidation_list(formula):
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type='list', formula1=formula[1:] if formula.startswith('=') else formula, allow_blank=True)
    dv.showErrorMessage = True
    return dv


def build_gyd(ws, r):
    last = 'I'
    title(ws, '="供应商对账单（"&IF(单商=0,"选一个供应商",INDEX(wld_name,单商))&"）"', last)
    note(ws, '黄格选供应商、公司（空着＝几家公司合起来）和起止日期（空着＝首页选的那个月）。按日期列出采购入库（退货是负数）和资金台帐的付货款，逐行算应付余额'
             '（负数＝预付）。跟供应商的对账单比，不一样的在【对账登记】登一行。最多列 300 行。', last, height=36)
    stmt_head(ws, ['期初应付', '本期采购', '本期付款', '期末应付'],
              [('供应商', 'B3', None, 'C3'), ('公司（空＝全部）', 'E3', None, None), ('起始日期', 'G3', DATE_CN, None), ('截止日期', 'I3', DATE_CN, None)])
    dv1 = DataValidation_list(f"='{WLD}'!${WLc['name']}${D0}:${WLc['name']}${D0 + N_DW - 1}")
    ws.add_data_validation(dv1)
    dv1.add('B3')
    dv2 = DataValidation_list(f"='{GSD}'!${GSB['cn']}${D0}:${GSB['cn']}${D0 + N_CO - 1}")
    ws.add_data_validation(dv2)
    dv2.add('E3')
    g_, z, q = r.cg, r.zj, r.qc
    p_ = '单商'
    cc = 'IF(单司=0,">=0",单司)'
    open_ = (f'IF({p_}=0,0,ROUND(SUMIFS({q("amt")},{q("it")},1,{q("p_i")},{p_},{q("co_i")},{cc},{q("ok")},1)'
             f'+SUMIFS({g_("amt")},{g_("sup_i")},{p_},{g_("co_i")},{cc},{g_("mi")},">0",{g_("date_u")},"<"&单起2)'
             f'+SUMIFS({z("net")},{z("p_i")},{p_},{z("eff")},{CT["付货款"]},{z("gco_i")},{cc},{z("date_u")},"<"&单起2),2))')
    total(ws, 5, 'B', f'={open_}', MONEY)
    src = lambda key: f'INT(MOD({key},100000)/50000)'
    row_ = lambda key: f'MOD({key},50000)'
    cols = [('A', '序号', 6, INT, lambda key, k: str(k)), ('B', '日期', 13, DATE, lambda key, k: f'INT({key}/100000)'),
            ('C', '类型', 8, None, lambda key, k: f'IF({src(key)}=0,IF(N(INDEX({g_("amt")},{row_(key)}))<0,"退货","采购"),'
                                                f'IF(N(INDEX({z("net")},{row_(key)}))>0,"退款","付款"))'),
            ('D', '公司', 13, None, lambda key, k: f'IF({src(key)}=0,INDEX({g_("co")},{row_(key)})&"",INDEX({z("gco")},{row_(key)})&"")'),
            ('E', '商品类别／摘要', 20, None, lambda key, k: f'IF({src(key)}=0,INDEX({g_("cat")},{row_(key)})&"",INDEX({z("memo")},{row_(key)})&"")'),
            ('F', '数量', 9, NUM, lambda key, k: f'IF({src(key)}=0,N(INDEX({g_("qty")},{row_(key)})),"")'),
            ('G', '采购金额', 13, MONEY, lambda key, k: f'IF({src(key)}=0,N(INDEX({g_("amt")},{row_(key)})),"")'),
            ('H', '付款', 13, MONEY, lambda key, k: f'IF({src(key)}=1,-INDEX({z("net")},{row_(key)}),"")'),
            ('I', '应付余额', 14, MONEY, None)]
    lst = stmt_lines(ws, 6, LIST_ST, 'dzd_kb', cols, 'K', 'B5', lambda rr: f'N(G{rr})-N(H{rr})')
    total(ws, 5, 'D', f'=ROUND(SUM(G7:G{lst}),2)', MONEY)
    total(ws, 5, 'G', f'=ROUND(SUM(H7:H{lst}),2)', MONEY)
    total(ws, 5, 'I', '=ROUND(B5+D5-G5,2)', MONEY)
    plain(ws, 5, 'E', f'=IF(COUNT(dzd_kb)>{LIST_ST},"✘ 超过 {LIST_ST} 行，只列前 {LIST_ST} 行","")')
    cf_bad(ws, 'E5', 'LEFT($E$5,1)="✘"')
    ROWS['gyd'] = dict(list0=7, last=lst)
    ws.freeze_panes = 'A7'
    landscape(ws, portrait=True)
    helper(ws, 2, 'L', f'=6+MAX(1,MIN({LIST_ST},COUNT(dzd_kb)))', INT)
    ws.column_dimensions['L'].hidden = True
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$I$1:$I${lst},'{ws.title}'!$L$2)"


# ===================================================================================== 应付供应商
def build_yf(ws, r):
    last = 'N'
    title(ws, '="应付供应商（"&期间&"，"&范围&"）"', last)
    note(ws, '有往来的往来单位一行（范围＝首页选的公司）：月初应付＋本月采购－本月付款＝月末应付（负数＝预付）；本年＝1 月到选的月份。最近对账＝【对账登记】这个单位'
             '（公司跟首页一样）到月末最后一次登记的对方余额和差额。未收票＝到月末要票的采购－收到的进项发票。每个单位的明细看【供应商对账单】。', last, height=48)
    period_line(ws, 3, last)
    W = lambda key: (lambda i, x: f'INDEX(wld_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '往来单位', 18, None, W('name')),
            ('C', '类型', 8, None, lambda i, x: f'IF(INDEX(wld_type,{i})=0,"",{chooser(DW_TYPES, f"INDEX(wld_type,{i})")})'),
            ('D', '月初应付', 13, MONEY, W('apb')), ('E', '本月采购', 13, MONEY, W('purm')), ('F', '本月付款', 13, MONEY, W('paym')),
            ('G', '月末应付\n（负数＝预付）', 14, MONEY, W('ape')), ('H', '年初应付', 13, MONEY, W('aps')), ('I', '本年采购', 13, MONEY, W('pury')),
            ('J', '本年付款', 13, MONEY, W('payy')), ('K', '最近对账日', 12, DATE, lambda i, x: nz_date(f'INDEX(wld_ld,{i})')),
            ('L', '对方余额', 13, MONEY, W('lthe')), ('M', '差额\n（我方－对方）', 12, MONEY, W('ldiff')), ('N', '未收票', 12, MONEY, W('ninv'))]
    lst = listing(ws, 5, N_DW, 'wld_kk', cols, 'P', height=44, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    for colx in 'DEFGHIJ':
        total(ws, 6, colx, f'=SUM({colx}7:{colx}{lst})', MONEY)
    for colx in 'KLM':
        total(ws, 6, colx)
    total(ws, 6, 'N', f'=SUM(N7:N{lst})', MONEY)
    cf_remind(ws, f'M7:M{lst}', 'ABS(N(M7))>0.005')
    ROWS['yf'] = dict(list0=7, last=lst)
    ws.freeze_panes = 'C7'
    landscape(ws)
    print_rows(ws, 'Q', 6, 'wld_kk', last, lst)


# ===================================================================================== 费用分析
FY_ITEMS = ['fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'loss', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'oinc', 'it']
FY_LABEL = {'fee': '平台扣点', 'ad': '推广费', 'ship': '快递物流费', 'sfee': '其他店铺费用', 'pen': '平台其他扣款', 'pinc': '减：平台其他收入',
            'loss': '存货损失', 'wage': '工资社保', 'rent': '房租水电', 'office': '办公及其他费用', 'tax': '税金', 'fin': '财务费用',
            'oexp': '营业外支出', 'oinc': '减：其他收入', 'it': '所得税'}


def build_fy(ws, r):
    last = 'K'
    title(ws, '="费用分析（"&期间&"）"', last)
    note(ws, '① 本年每家公司的费用（店铺的加公司层面的；平台其他收入、其他收入是减项），费用率＝费用合计÷净销售额。② 公共费用（没选店铺的费用、存货损失减其他收入）'
             '每个月按【基础资料】的分摊方式分到这家公司的店铺：按销售额＝这家店那个月的净销售额÷公司所有店的；按权重＝【店铺】的分摊权重。'
             '③ 资金台帐按收支类别（范围＝首页选的公司）。', last, height=48)
    period_line(ws, 3, last)
    section(ws, 5, '① 本年费用（1 月～选的月份）按公司')
    heads(ws, 6, 'A', ['项目'] + [''] * N_CO + ['合计', '本月合计'], height=30)
    for c, colx in enumerate(CO_COLS, 1):
        ws[f'{colx}6'] = f'=IF(INDEX(gsd_clist,{c})="","（第{c}家）",INDEX(gsd_clist,{c}))'
    r0 = 7
    for i, k in enumerate(FY_ITEMS):
        rr = r0 + i
        sg = '-' if k in ('pinc', 'oinc') else ''
        plain(ws, rr, 'A', FY_LABEL[k])
        for c, colx in enumerate(CO_COLS, 1):
            plain(ws, rr, colx, f'={sg}SUMIFS(gsd_{k},gsd_c,{c},gsd_m,"<="&选月)', MONEY)
        total(ws, rr, TOT_COL, f'=SUM({CO_COLS[0]}{rr}:{CO_COLS[-1]}{rr})', MONEY)
        plain(ws, rr, 'K', f'={sg}SUMIFS(gsd_{k},gsd_m,选月)', MONEY)
    ft = r0 + len(FY_ITEMS)
    total(ws, ft, 'A', '费用合计')
    for colx in CO_COLS + [TOT_COL, 'K']:
        total(ws, ft, colx, f'=SUM({colx}{r0}:{colx}{ft - 1})', MONEY)
    plain(ws, ft + 1, 'A', '净销售额')
    for c, colx in enumerate(CO_COLS, 1):
        plain(ws, ft + 1, colx, f'=SUMIFS(gsd_rev,gsd_c,{c},gsd_m,"<="&选月)', MONEY)
    plain(ws, ft + 1, TOT_COL, f'=SUM({CO_COLS[0]}{ft + 1}:{CO_COLS[-1]}{ft + 1})', MONEY)
    plain(ws, ft + 1, 'K', '=SUMIFS(gsd_rev,gsd_m,选月)', MONEY)
    plain(ws, ft + 2, 'A', '费用率')
    for colx in CO_COLS + [TOT_COL, 'K']:
        plain(ws, ft + 2, colx, f'={ratio(colx + str(ft), colx + str(ft + 1))}', PCT)
    # ② allocation by company
    t2 = ft + 4
    section(ws, t2, '="② 公共费用分摊（"&IF(分摊方式=2,"按权重","按销售额")&"）"')
    heads(ws, t2 + 1, 'A', ['公司', '本月公共费用净额', '本月分到店铺', '本月没分出去', '本年公共费用净额', '本年分到店铺', '本年没分出去'], height=30)
    c0 = t2 + 2
    for c in range(1, N_CO + 1):
        rr = c0 + c - 1
        plain(ws, rr, 'A', f'=INDEX(gsd_clist,{c})&""')
        for colx, key, mc in (('B', 'common', '选月'), ('C', 'salloc', '选月'), ('D', 'unalloc', '选月'), ('E', 'common', '"<="&选月'),
                              ('F', 'salloc', '"<="&选月'), ('G', 'unalloc', '"<="&选月')):
            plain(ws, rr, colx, f'=IF(A{rr}="","",SUMIFS(gsd_{key},gsd_c,{c},gsd_m,{mc}))', MONEY)
    ct = c0 + N_CO
    total(ws, ct, 'A', '合计')
    for colx in 'BCDEFG':
        total(ws, ct, colx, f'=SUM({colx}{c0}:{colx}{ct - 1})', MONEY)
    # per store
    t3 = ct + 2
    section(ws, t3, '③ 每家店分到的公共费用（范围＝首页选的公司）')
    row_of = lambda i: f'(INDEX(dpb_s2,{i})-1)*12+选月'
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '店铺', None, None, lambda i, x: f'INDEX(dpb_name,{i})'),
            ('C', '公司', None, None, lambda i, x: f'INDEX(dpb_con,{i})'),
            ('D', '本月净销售额', None, MONEY, lambda i, x: f'INDEX(dpg_rev,{row_of(i)})'),
            ('E', '本月分摊比例', None, PCT, lambda i, x: f'INDEX(dpg_share,{row_of(i)})'),
            ('F', '本月分摊', None, MONEY, lambda i, x: f'INDEX(dpg_alloc,{row_of(i)})'),
            ('G', '本年分摊', None, MONEY, lambda i, x: f'SUMIFS(dpg_alloc,dpg_s,INDEX(dpb_s2,{i}),dpg_m,"<="&选月)')]
    lst3 = listing(ws, t3 + 1, N_DP, 'dpb_kk', cols, 'M', height=30)
    # ④ categories
    t4 = lst3 + 2
    section(ws, t4, '④ 资金台帐按收支类别（范围＝首页选的公司）')
    heads(ws, t4 + 1, 'A', ['收支类别', '类型', '本月收入', '本月支出', '本年收入', '本年支出', '本年笔数'], height=30)
    z = r.zj
    i1 = t4 + 2
    for jj in range(1, N_CAT + 1):
        rr = i1 + jj - 1
        yr = f'{z("cat_i")},{jj},{z("gco_i")},公司准则,{mrange(z("mi"), "年起序", "末序")}'
        mo = f'{z("cat_i")},{jj},{z("gco_i")},公司准则,{z("mi")},本月序'
        helper(ws, rr, 'O', f'=IF(INDEX({r.cat("name")},{jj})&""="",0,IF(COUNTIFS({yr})>0,1,0))', INT)
        helper(ws, rr, 'P', f'=SUM($O${i1}:O{rr})', INT)
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({jj},$P${i1}:$P${i1 + N_CAT - 1},0),0)', INT)
        it = f'$Q{rr}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        yr2 = f'{z("cat_i")},{it},{z("gco_i")},公司准则,{mrange(z("mi"), "年起序", "末序")}'
        mo2 = f'{z("cat_i")},{it},{z("gco_i")},公司准则,{z("mi")},本月序'
        plain(ws, rr, 'A', g(f'INDEX({r.cat("name")},{it})&""')).border = Border()
        plain(ws, rr, 'B', g(f'INDEX({r.cat("type")},{it})&""')).border = Border()
        plain(ws, rr, 'C', g(f'SUMIFS({z("net")},{mo2},{z("net")},">0")'), MONEY).border = Border()
        plain(ws, rr, 'D', g(f'-SUMIFS({z("net")},{mo2},{z("net")},"<0")'), MONEY).border = Border()
        plain(ws, rr, 'E', g(f'SUMIFS({z("net")},{yr2},{z("net")},">0")'), MONEY).border = Border()
        plain(ws, rr, 'F', g(f'-SUMIFS({z("net")},{yr2},{z("net")},"<0")'), MONEY).border = Border()
        plain(ws, rr, 'G', g(f'COUNTIFS({yr2})'), INT).border = Border()
    i9 = i1 + N_CAT - 1
    lined(ws, f'A{i1}:G{i9}', f'$Q{i1}>0')
    for cc in 'OPQ':
        ws.column_dimensions[cc].hidden = True
    ROWS['fy'] = dict(r0=r0, ft=ft, c0=c0, ct=ct, s0=t3 + 2, slast=lst3, cat0=i1)
    widths(ws, dict({'A': 18, 'B': 13, 'C': 13, 'D': 13, 'E': 13, 'F': 13, 'G': 13, TOT_COL: 14, 'K': 13}, **{c: 13 for c in CO_COLS[7:]}))
    ws.column_dimensions['A'].width = 20
    ws.freeze_panes = 'B5'
    landscape(ws)
    helper(ws, 2, 'R', f'={i1 - 1}+MAX(1,MAX(P{i1}:P{i9}))', INT)
    ws.column_dimensions['R'].hidden = True
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$K$1:$K${i9},'{ws.title}'!$R$2)"


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last = 'O'
    title(ws, '="资金汇总（"&期间&"，"&范围&"的账户）"', last)
    note(ws, '每个资金账户一行：月初余额＋本月收入－本月支出＋转入－转出＋平台账单净额（钱包的结算、扣费）＝月末余额，跟资金台帐那个账户记到月末的余额一样。'
             '最近对账＝【对账登记】这个账户到月末最后一次登记的银行对账单（钱包显示）余额和差额（我方－对方），对不上的要查。下面按公司加总。', last, height=36)
    period_line(ws, 3, last)
    Z = lambda key: (lambda i, x: f'INDEX(zhd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '账户', 16, None, Z('name')),
            ('C', '所属公司', 10, None, lambda i, x: f'IF(INDEX(zhd_co,{i})=0,"",INDEX(gsd_clist,INDEX(zhd_co,{i})))'),
            ('D', '类型', 8, None, lambda i, x: f'IF(INDEX(zhd_type,{i})=0,"",{chooser(ACC_TYPES, f"INDEX(zhd_type,{i})")})'),
            ('E', '月初余额', 13, MONEY, Z('bb')), ('F', '本月收入', 13, MONEY, Z('inc')), ('G', '本月支出', 13, MONEY, Z('out')),
            ('H', '转入', 12, MONEY, Z('tin')), ('I', '转出', 12, MONEY, Z('tout')), ('J', '平台账单净额', 12, MONEY, Z('bill')),
            ('K', '月末余额', 14, MONEY, Z('be')), ('L', '年初余额', 13, MONEY, Z('bs')),
            ('M', '最近对账日', 12, DATE, lambda i, x: nz_date(f'INDEX(zhd_ld,{i})')), ('N', '对账单余额', 13, MONEY, Z('lthe')),
            ('O', '差额\n（我方－对方）', 12, MONEY, Z('ldiff'))]
    lst = listing(ws, 5, N_ACC, 'zhd_kk', cols, 'Q', height=44, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    total(ws, 6, 'D')
    for colx in 'EFGHIJKL':
        total(ws, 6, colx, f'=SUM({colx}7:{colx}{lst})', MONEY)
    for colx in 'MNO':
        total(ws, 6, colx)
    cf_remind(ws, f'O7:O{lst}', 'ABS(N(O7))>0.005')
    t2 = lst + 2
    section(ws, t2, '按公司（所有账户，不管首页选的公司）')
    for colx, h in (('B', '公司'), ('E', '月初余额'), ('F', '本月收入'), ('G', '本月支出'), ('H', '转入'), ('I', '转出'), ('J', '平台账单净额'),
                    ('K', '月末余额')):
        head(ws, t2 + 1, colx, h)
    ws.row_dimensions[t2 + 1].height = 24
    for c in range(1, N_CO + 1):
        rr = t2 + 1 + c
        plain(ws, rr, 'B', f'=INDEX(gsd_clist,{c})&""')
        for colx, key in (('E', 'bb'), ('F', 'inc'), ('G', 'out'), ('H', 'tin'), ('I', 'tout'), ('J', 'bill'), ('K', 'be')):
            plain(ws, rr, colx, f'=IF(B{rr}="","",SUMIFS(zhd_{key},zhd_co,{c}))', MONEY)
    ROWS['zb'] = dict(list0=7, last=lst, c0=t2 + 2)
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_area = f'A1:{last}{t2 + 1 + N_CO}'


# ===================================================================================== 发票汇总
def build_fph(ws, r):
    last = 'K'
    title(ws, '="发票汇总（"&期间&"）"', last)
    note(ws, '① 每家公司本月、本年开出的（销项）、收到的（进项）发票，和本年没开票的收入（净销售额－销项价税合计：网店很多订单不开票，报税时无票收入也要申报）。'
             '② 首页选的公司每个月。③ 供应商到月末要票的采购、收到的进项票、未收票（范围＝首页选的公司）。', last, height=36)
    period_line(ws, 3, last)
    f_ = r.fp
    section(ws, 5, '① 按公司')
    heads(ws, 6, 'A', ['公司', '本月销项\n价税合计', '本月进项\n价税合计', '本年销项金额', '本年销项税额', '本年销项\n价税合计', '本年进项金额',
                       '本年进项税额', '本年进项\n价税合计', '本年净销售额', '本年没开票的收入'], height=36)
    yr = mrange(f_('mi'), '年起序', '末序')
    for c in range(1, N_CO + 1):
        rr = 6 + c
        plain(ws, rr, 'A', f'=INDEX(gsd_clist,{c})&""')
        g = lambda body: f'=IF(A{rr}="","",{body})'
        plain(ws, rr, 'B', g(f'SUMIFS({f_("tot")},{f_("co_i")},{c},{f_("d_i")},1,{f_("mi")},本月序)'), MONEY)
        plain(ws, rr, 'C', g(f'SUMIFS({f_("tot")},{f_("co_i")},{c},{f_("d_i")},2,{f_("mi")},本月序)'), MONEY)
        plain(ws, rr, 'D', g(f'SUMIFS({f_("amt")},{f_("co_i")},{c},{f_("d_i")},1,{yr})'), MONEY)
        plain(ws, rr, 'E', g(f'SUMIFS({f_("tax")},{f_("co_i")},{c},{f_("d_i")},1,{yr})'), MONEY)
        plain(ws, rr, 'F', g(f'SUMIFS({f_("tot")},{f_("co_i")},{c},{f_("d_i")},1,{yr})'), MONEY)
        plain(ws, rr, 'G', g(f'SUMIFS({f_("amt")},{f_("co_i")},{c},{f_("d_i")},2,{yr})'), MONEY)
        plain(ws, rr, 'H', g(f'SUMIFS({f_("tax")},{f_("co_i")},{c},{f_("d_i")},2,{yr})'), MONEY)
        plain(ws, rr, 'I', g(f'SUMIFS({f_("tot")},{f_("co_i")},{c},{f_("d_i")},2,{yr})'), MONEY)
        plain(ws, rr, 'J', g(f'SUMIFS(gsd_rev,gsd_c,{c},gsd_m,"<="&选月)'), MONEY)
        plain(ws, rr, 'K', g(f'ROUND(J{rr}-F{rr},2)'), MONEY)
    ct = 7 + N_CO
    total(ws, ct, 'A', '合计')
    for colx in 'BCDEFGHIJK':
        total(ws, ct, colx, f'=SUM({colx}7:{colx}{ct - 1})', MONEY)
    t2 = ct + 2
    section(ws, t2, '="② "&选年&"年每个月（"&范围&"）"')
    heads(ws, t2 + 1, 'A', ['月份', '销项价税合计', '销项税额', '进项价税合计', '进项税额', '净销售额', '没开票的收入'], height=30)
    m0 = t2 + 2
    for m in range(1, 13):
        rr = m0 + m - 1
        gm = f'IF(OR(年初月序+{m - 1}<1,年初月序+{m - 1}>{N_MON}),-1,年初月序+{m - 1})'
        plain(ws, rr, 'A', f'=选年&"年{m}月"')
        plain(ws, rr, 'B', f'=SUMIFS({f_("tot")},{f_("co_i")},公司准则,{f_("d_i")},1,{f_("mi")},{gm})', MONEY)
        plain(ws, rr, 'C', f'=SUMIFS({f_("tax")},{f_("co_i")},公司准则,{f_("d_i")},1,{f_("mi")},{gm})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({f_("tot")},{f_("co_i")},公司准则,{f_("d_i")},2,{f_("mi")},{gm})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({f_("tax")},{f_("co_i")},公司准则,{f_("d_i")},2,{f_("mi")},{gm})', MONEY)
        plain(ws, rr, 'F', f'=SUMIFS(gsd_rev,gsd_c,公司准则,gsd_m,{m})', MONEY)
        plain(ws, rr, 'G', f'=ROUND(F{rr}-B{rr},2)', MONEY)
    mt = m0 + 12
    total(ws, mt, 'A', '全年')
    for colx in 'BCDEFG':
        total(ws, mt, colx, f'=SUM({colx}{m0}:{colx}{mt - 1})', MONEY)
    t3 = mt + 2
    section(ws, t3, '③ 供应商未收票（到月末，范围＝首页选的公司）')
    W = lambda key: (lambda i, x: f'INDEX(wld_{key},{i})')
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '供应商', None, None, W('name')),
            ('C', '要票的采购（累计）', None, MONEY, W('npur')), ('D', '收到的进项票（累计）', None, MONEY, W('ivd')),
            ('E', '未收票（负数＝多收了）', None, MONEY, W('ninv'))]
    lst = listing(ws, t3 + 1, N_DW, 'wld_kki', cols, 'M', height=40)
    cf_remind(ws, f'E{t3 + 2}:E{lst}', f'N(E{t3 + 2})>0.005')
    ROWS['fph'] = dict(c0=7, ct=ct, m0=m0, mt=mt, s0=t3 + 2, slast=lst)
    widths(ws, {'A': 14, 'B': 14, 'C': 14, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 14, 'K': 15})
    ws.freeze_panes = 'B5'
    landscape(ws)
    print_rows(ws, 'N', t3 + 1, 'wld_kki', last, lst)


# ===================================================================================== 使用说明
def build_sm(ws, r):
    title(ws, f'{CO} · 使用说明（录入本＋报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide106.GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(16, 16 * (1 + len(line) // 70))
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（公司）', JC, COc['tip'], CO0, CO1), ('基础资料（仓库）', JC, WHc['tip'], WH0, WH1),
              ('基础资料（平台）', JC, PFc['tip'], PF0, PF1), ('基础资料（资金账户）', JC, ACCc['tip'], ACC0, ACC1),
              ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1), ('基础资料（商品类别）', JC, SKUc['tip'], SKU0, SKU1),
              ('店铺', DP, DPc['tip'], R0, DP1), ('往来单位', DW, DWc['tip'], R0, DW1), ('销售汇总', XS, XSc['tip'], R0, XS1),
              ('平台账单', ZD, ZDc['tip'], R0, ZD1), ('采购入库', CG, CGc['tip'], R0, CG1), ('库存调整', KC, KCc['tip'], R0, KC1),
              ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('对账登记', DZ, DZc['tip'], R0, DZ1), ('期初余额', QC, QCc['tip'], R0, QC1),
              ('发票登记', FP, FPc['tip'], R0, FP1)]
HOME_LEFT = [('净销售额', 'rev'), ('营业成本', 'cogs'), ('毛利', 'gp'), ('毛利率', 'gpr'), ('店铺费用（扣点、推广、快递等）', 'sexp'),
             ('店铺利润', 'contrib'), ('公共费用（工资、房租、存货损失等）', 'cexp'), ('净利润', 'np'), ('净利率', 'npr')]
HOME_RIGHT = [('资金余额（所有账户）', 'cash'), ('应收平台款（未结算）', 'rp'), ('其中超期没结算', 'over'), ('平台保证金', 'dep'), ('存货', 'inv'),
              ('应付账款（供应商）', 'app'), ('预付账款（供应商）', 'apn'), ('短期借款', 'loan'), ('待查（资金台帐分类不对的，净额）', 'qnet')]
STATS = ['✓', '待结', '超期', '多结', '余额不符']


def build_home(ws, r):
    title(ws, '=公司名&" · 电商财务首页"', 'H', height=30)
    note(ws, '黄格选年份、月份（空着＝最后一笔记账的年月）和公司（空着＝全部公司）。天天记的都在录入本：销售汇总（每家店按日或按月）、平台账单、采购入库、资金台帐…，'
             '这本自动出利润表、店铺损益、资产负债表、进销存、平台对账。两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点名字可以跳过去。',
         'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年份（空＝最后记账的年份）').font = F_TOTAL
    plain(ws, 4, 'C', '月份（空＝最后记账的月份）').font = F_TOTAL
    plain(ws, 4, 'E', '公司（空＝全部）').font = F_TOTAL
    ws.merge_cells('G4:H4')
    plain(ws, 4, 'G', '="期间："&期间&"　"&范围').font = F_SECTION
    dv = DataValidation_list(f"='{GSD}'!${GSB['cn']}${D0}:${GSB['cn']}${D0 + N_CO - 1}")
    ws.add_data_validation(dv)
    dv.add('F4')
    widths(ws, {'A': 40, 'B': 15, 'C': 26, 'D': 15, 'E': 34, 'F': 15, 'G': 16, 'H': 16})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 利润（范围＝首页选的公司）')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年累计'])
    ROWS['home_left'] = rr + 2
    for i, (label, key) in enumerate(HOME_LEFT):
        x = rr + 2 + i
        cc = plain(ws, x, 'A', f'=HYPERLINK("#\'{LR if key not in ("sexp", "contrib") else DPL}\'!A1","{label}")')
        cc.font = F_LINK
        for colx, mc in (('B', 'gsd_m,选月'), ('C', 'gsd_m,"<="&选月')):
            v = lambda k: f'SUMIFS(gsd_{k},gsd_c,公司准则,{mc})'
            if key == 'gpr':
                f = f'={ratio(colx + str(rr + 2 + 2), colx + str(rr + 2))}'
            elif key == 'npr':
                f = f'={ratio(colx + str(rr + 2 + 7), colx + str(rr + 2))}'
            elif key == 'sexp':
                f = f'={v("fee")}+{v("ad")}+{v("ship")}+{v("sfee")}+{v("pen")}-{v("pinc")}'
            elif key == 'cexp':
                f = f'={v("contrib")}-{v("np")}'
            else:
                f = f'={v(key)}'
            plain(ws, x, colx, f, PCT if key in ('gpr', 'npr') else MONEY)
    section(ws, rr, '② 月末（范围＝首页选的公司）', 'E')
    heads(ws, rr + 1, 'E', ['项目', '金额'])
    for i, (label, key) in enumerate(HOME_RIGHT):
        x = rr + 2 + i
        sh = {'cash': ZB, 'rp': PDZ, 'over': PDZ, 'dep': ZC, 'inv': JXC, 'app': YF, 'apn': YF, 'loan': ZC, 'qnet': ZC}[key]
        cc = plain(ws, x, 'E', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        cc.font = F_LINK
        if key == 'over':
            f = '=SUMIFS(dpg_over,dpg_co,公司准则,dpg_m,选月)'
        else:
            f = f'=SUMIFS(gsb_{key}_e,gsb_c2,公司准则)'
        plain(ws, x, 'F', f, MONEY)
    rr = rr + 2 + max(len(HOME_LEFT), len(HOME_RIGHT)) + 1
    section(ws, rr, '③ 平台对账（本月每家店的状态，范围＝首页选的公司）')
    heads(ws, rr + 1, 'A', ['状态', '店铺数'])
    ROWS['home_stat'] = rr + 2
    for i, st in enumerate(STATS):
        x = rr + 2 + i
        cc = plain(ws, x, 'A', f'=HYPERLINK("#\'{PDZ}\'!A1","{st}")')
        cc.font = F_LINK
        plain(ws, x, 'B', f'=COUNTIFS(dpg_stat,"{st}",dpg_m,选月,dpg_co,公司准则)', INT)
    cf_bad(ws, f'B{rr + 4}', f'B{rr + 4}>0')
    cf_bad(ws, f'B{rr + 6}', f'B{rr + 6}>0')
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
    checks = [
        ('资产负债表（月末、年初）每家公司都平',
         '=IF(SUMPRODUCT((ABS(gsb_chk_e)>0.005)+(ABS(gsb_chk_s)>0.005))=0,"✔ 都平","✘ 有公司不平："&SUMPRODUCT((ABS(gsb_chk_e)>0.005)*1)&" 家（看【资产负债表】最后一行）")'),
        ('内部往来几家公司加起来是 0', '=IF(ABS(ROUND(SUM(gsb_inet_e),2))<0.005,"✔ 是 0","✘ 差 "&TEXT(SUM(gsb_inet_e),"#,##0.00")&"（期初余额的内部往来要对平）")'),
        ('仓库×商品类别 组合不超过 120 个', f'=IF(MAX(kcd_run)<={N_PAIR},"✔ 用了 "&MAX(kcd_run)&" 个","✘ 用了 "&MAX(kcd_run)&" 个，超过的不算成本")'),
        ('月末库存数量是负数的', '=IF(COUNTIFS(kcd_pc,">0",kcd_qe,"<-0.000001")=0,"✔ 没有","✘ "&COUNTIFS(kcd_pc,">0",kcd_qe,"<-0.000001")&" 个（看【进销存汇总】红字）")'),
        ('资金台帐待查（分类不对的钱，月末净额）', '=IF(ABS(SUM(gsb_qnet_e))<0.005,"✔ 没有","✘ "&TEXT(SUM(gsb_qnet_e),"#,##0.00")&"（看资金台帐红字）")'),
        ('首页的公司', '=IF(AND(TRIM(\'首页\'!$F$4&"")<>"",选公司=0),"✘ 不在公司表，按全部公司算","✔")'),
    ]
    ROWS['home_chk'] = cx + 1
    for i, (lab, f) in enumerate(checks):
        x = cx + 1 + i
        plain(ws, x, 'A', lab)
        ws.merge_cells(f'B{x}:D{x}')
        plain(ws, x, 'B', f)
        cf_bad(ws, f'B{x}', f'LEFT($B${x},1)="✘"')
    ex = cx + 1 + len(checks) + 1
    section(ws, ex, '⑥ 报表目录（点名字跳过去）')
    for i, n in enumerate(VISIBLE[1:]):
        cc = plain(ws, ex + 1 + i, 'A', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        cc.font = F_LINK
    end = ex + len(VISIBLE)
    ws.print_area = f'A1:H{end}'
    landscape(ws)
