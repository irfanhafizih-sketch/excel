"""Build the A110 report book (A110-2_报表本.xlsx): 首页, 利润表, 资产负债表, 成本核算表, 批次成本, 仔猪成本, 制造费用分摊 (this file),
存栏统计, 物料进销存, 折旧摊销, 工资汇总, 销售汇总, 往来余额, 资金汇总, 使用说明 (report110b), and the hidden 底稿 (ledger110*).
ext=True: formulas point at the entry book through an external link ('[1]sheet'!); ext=False: local refs (merged test copy)."""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from rbase110 import *
import ledger110
import ledger110b
import report110b
from ledger110 import NATK

TABS = {HOME: TAB_NAVY, LR: TAB_BLUE, ZC: TAB_BLUE, CBH: TAB_GREEN, PCB: TAB_GREEN, ZCB: TAB_GREEN, FTB: TAB_GREEN, CLT: TAB_GREEN,
        WZB: TAB_ORANGE, ZJT: TAB_ORANGE, GZH: TAB_ORANGE, XSH: TAB_PURPLE, WLY: TAB_PURPLE, ZJH: TAB_PURPLE, SM: TAB_GRAY}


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
    ledger110.build_wld(s[WLD], r)
    ledger110.build_lyd(s[LYD], r)
    ledger110.build_pdd(s[PDD], r)
    ledger110.build_xsd(s[XSD], r)
    ledger110.build_pcd(s[PCD], r)
    ledger110b.build_ydd(s[YDD], r)
    ledger110b.build_zzd(s[ZZD], r)
    ledger110b.build_zcd(s[ZCD], r)
    ledger110b.build_wlg(s[WLG], r)
    ledger110b.build_zhd(s[ZHD], r)
    build_lr(s[LR], r)
    build_zc(s[ZC], r)
    build_cbh(s[CBH], r)
    build_pcb(s[PCB], r)
    build_zcb(s[ZCB], r)
    build_ftb(s[FTB], r)
    report110b.build_clt(s[CLT], r)
    report110b.build_wzb(s[WZB], r)
    report110b.build_zjt(s[ZJT], r)
    report110b.build_gzh(s[GZH], r)
    report110b.build_xsh(s[XSH], r)
    report110b.build_wly(s[WLY], r)
    report110b.build_zjh(s[ZJH], r)
    report110b.build_sm(s[SM], r)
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
    """12 month headers: 1月 … 12月 of the year picked on 首页"""
    for i in range(12):
        head(ws, row, col0 + i, f'{i + 1}月')


def ym(i):
    """月序 of month i (1..12) of the year picked on 首页"""
    return f'(年初月序+{i - 1})'


def at_m(name, i):
    """value of a 月度底稿 column in month i of the year (0 outside the book's months)"""
    return f'IF(AND({ym(i)}>=1,{ym(i)}<={N_MON}),INDEX({name},{ym(i)}),0)'


def at_now(name):
    return f'IF(本月序<1,0,INDEX({name},本月序))'


def year_sum(name):
    return f'SUMIFS({name},ydd_m,">="&年起序,ydd_m,"<="&末序)'


# ===================================================================== 利润表
def build_lr(ws, r):
    last = 'O'
    top(ws, '利润表', last, '内账口径（养猪免增值税、免所得税，交的税费按实际记）。收入按销售出库的销售类型；营业成本＝卖出去的猪按批次单位成本转出的、屠宰的猪的成本、'
                         '淘汰种猪的净值、屠宰加工费、清栏差额、没分出去的费用；猪的饲料、兽药、人工、水电、折旧都先进批次（种猪群的进自繁仔猪），卖的时候才进成本。'
                         '本年＝1 月到选的月份；右边是选的年份每个月。', note_h=44)
    widths(ws, {'A': 34, 'B': 15, 'C': 15})
    for i in range(12):
        ws.column_dimensions[CL(4 + i)].width = 13
    heads(ws, 4, 'A', ['项目', '本月', '本年累计'], height=30)
    mon_hdr(ws, 4, 4)
    ws.freeze_panes = 'B5'
    for i, (k, lab) in enumerate(PL_LINES):
        rr = 5 + i
        bold = k in SUBTOTALS
        (total if bold else plain)(ws, rr, 'A', lab)
        nmk = f'ydd_{k}'
        cells = {'B': '=' + at_now(nmk), 'C': '=' + year_sum(nmk)}
        for j in range(12):
            cells[CL(4 + j)] = '=' + at_m(nmk, j + 1)
        for col_, v in cells.items():
            (total if bold else auto)(ws, rr, col_, v, MONEY)
        ROWS[f'lr_{k}'] = rr
    landscape(ws)
    ws.print_area = f'A1:{last}{4 + len(PL_LINES)}'


# ===================================================================== 资产负债表
BS_ROWS = [
    ('h', '资产'), ('cash', '货币资金'), ('ar', '应收账款'), ('pre', '预付账款'), ('oar', '其他应收款'), ('chk_a', '待查（资金流水分不了类、付出去的）'),
    ('inv', '存货—饲料、兽药、物料'), ('bio', '消耗性生物资产—商品猪（在栏批次）'), ('carry', '种猪群待转成本（还没断奶转出的）'),
    ('ppd', '待摊费用（费用登记已登记没摊完）'), ('sow_c', '生产性生物资产—种猪原值'), ('sow_a', '　减：种猪累计折旧'), ('sow_n', '　种猪净值'),
    ('fa_c', '固定资产原值'), ('fa_a', '　减：累计折旧'), ('fa_n', '　固定资产净值'), ('ltp', '长期待摊费用'), ('ta', '资产合计'),
    ('h2', '负债'), ('ap', '应付账款'), ('adv', '预收账款'), ('wage', '应付职工薪酬'), ('wh', '代扣社保个税'), ('eqp', '应付设备款'),
    ('loan', '借款'), ('oap', '其他应付款'), ('acc', '预提费用（费用登记先摊了还没登记的）'), ('chk_l', '待查（资金流水分不了类、收进来的）'),
    ('tl', '负债合计'), ('h3', '所有者权益'), ('cap', '实收资本'), ('re', '未分配利润'), ('te', '所有者权益合计'), ('tle', '负债和所有者权益合计'),
    ('chk', '核对（资产－负债－所有者权益，应该是 0）')]
BS_ASSET = ['cash', 'ar', 'pre', 'oar', 'chk_a', 'inv', 'bio', 'carry', 'ppd', 'sow_n', 'fa_n', 'ltp']
BS_LIAB = ['ap', 'adv', 'wage', 'wh', 'eqp', 'loan', 'oap', 'acc', 'chk_l']


def bs_values(r, col_, nref, which, rowof):
    """formulas of every 资产负债表 line for one column: nref = the 月序 cell (0 = 开账), which = '0' / 's' / 'e' (开账、年初、月末
    columns of the 底稿 sheets)"""
    n = nref
    W = lambda k: f'wlg_{k}'
    hcol, ocol = {'0': ('h0', 'o0'), 's': ('hs', 'os'), 'e': ('he', 'oe')}[which]
    zc = {'0': 'b0', 's': 'bs', 'e': 'be'}[which]
    pos = lambda cond, x: f'SUMPRODUCT(({cond})*({x}>0)*{x})'
    neg = lambda cond, x: f'SUMPRODUCT(({cond})*({x}<0)*-{x})'
    qc = lambda it: f'SUMIFS({r.qc("amt")},{r.qc("it")},{it},{r.qc("ok")},1)'
    zjsum = lambda eff: f'SUMIFS({r.zj("net")},{r.zj("eff")},{eff},{upto(r.zj("mi"), n)})'
    pend = f'-SUMIFS({r.zj("net")},{r.zj("eff")},0,{r.zj("ok")},1,{upto(r.zj("mi"), n)})'          # paid out unknown = positive
    noparty = f'-SUMIFS({r.zj("net")},{r.zj("eff")},{CT["往来款"]},{r.zj("p_i")},0,{upto(r.zj("mi"), n)})'
    ppd = (f'SUMIFS({r.fy("ae")},{upto(r.fy("mi"), n)})-IF({n}<1,0,INDEX(ydd_cfy,MIN({n},最后月序号)))')
    fy_np = f'SUMIFS({r.fy("ae")},{r.fy("p_i")},0,{upto(r.fy("mi"), n)})'
    eq = (f'({qc(4)}+SUMPRODUCT((gdd_new=1)*(gdd_acq<={n})*gdd_cost)+SUMPRODUCT((txd_new=1)*(txd_acq<={n})*txd_cost)'
          f'+SUMPRODUCT((zzd_im<={n})*zzd_eqp)-SUMPRODUCT((gdd_di<={n})*gdd_damt)+{zjsum(CT["购置资产"])})')
    acct = f'zhd_{zc}'
    v = {
        'cash': f'SUMIFS({acct},zhd_type,"<>5",zhd_ok,1)+{pos("zhd_type=5", acct)}',
        'ar': pos(f'{W("type")}=1', W(hcol)),
        'pre': pos(f'{W("type")}=2', W(hcol)),
        'chk_a': f'MAX(0,{pend})',
        'inv': {'0': 'SUM(wld_oa)', 's': 'SUM(wld_as)', 'e': 'SUM(wld_ae)'}[which],
        'bio': {'0': 'SUM(pcd_c0)', 's': 'SUM(pcd_C1s)', 'e': 'SUM(pcd_C1e)'}[which],
        'carry': f'IF({n}<1,{qc(7)},INDEX(ydd_carry,{n}))',
        'ppd': f'MAX(0,{ppd})',
        'sow_c': f'SUM(zzd_c{which})',
        'sow_a': f'SUM(zzd_a{which})',
        'fa_c': f'SUM(gdd_k{which})',
        'fa_a': f'SUM(gdd_a{which})',
        'ltp': f'SUM(txd_l{which})',
        'ap': neg(f'{W("type")}=2', W(hcol)),
        'adv': neg(f'{W("type")}=1', W(hcol)),
        'wage': f'{qc(1)}+SUMIFS({r.gz("net")},{upto(r.gz("mi"), n)})+{zjsum(CT["发工资"])}',
        'wh': f'{qc(2)}+SUMIFS({r.gz("wh")},{upto(r.gz("mi"), n)})+{zjsum(CT["缴社保个税"])}',
        'eqp': f'MAX(0,{eq})',
        'loan': f'{qc(3)}+{zjsum(CT["借款"])}',
        'acc': f'MAX(0,-({ppd}))',
        'chk_l': f'MAX(0,-({pend}))',
        'cap': f'{qc(8)}+{zjsum(CT["股东投入"])}',
    }
    v['oar'] = f'{pos("wlg_type>=3", W(hcol))}+{pos("1", W(ocol))}+{qc(5)}+MAX(0,{noparty})+MAX(0,-{eq})'
    v['oap'] = f'{neg("wlg_type>=3", W(hcol))}+{neg("1", W(ocol))}+{qc(6)}+{fy_np}+{neg("zhd_type=5", acct)}+MAX(0,-{noparty})'
    v['sow_n'] = f'{col_}{rowof["sow_c"]}-{col_}{rowof["sow_a"]}'
    v['fa_n'] = f'{col_}{rowof["fa_c"]}-{col_}{rowof["fa_a"]}'
    v['ta'] = '+'.join(f'{col_}{rowof[k]}' for k in BS_ASSET)
    v['tl'] = '+'.join(f'{col_}{rowof[k]}' for k in BS_LIAB)
    v['re'] = (f'开账倒算+IF({n}<1,0,INDEX(ydd_cnp,{n}))+{zjsum(CT["分红取款"])}')
    v['te'] = f'{col_}{rowof["cap"]}+{col_}{rowof["re"]}'
    v['tle'] = f'{col_}{rowof["tl"]}+{col_}{rowof["te"]}'
    v['chk'] = f'ROUND({col_}{rowof["ta"]}-{col_}{rowof["tle"]},2)'
    return v


def build_zc(ws, r):
    last = 'D'
    top(ws, '资产负债表', last, '月末＝选的月份月底；年初＝选的年份 1 月 1 日（开账那一年＝开账那天）；开账＝开账那天（未分配利润按开账那天的资产－负债－实收资本倒算）。'
                            '往来按每个单位分正负：客户欠的＝应收、多收的＝预收；供应商多付的＝预付、欠的＝应付；员工、个人、其他和押金借支＝其他应收应付。'
                            '最后一行核对要是 0。', note_h=44)
    widths(ws, {'A': 42, 'B': 16, 'C': 16, 'D': 16})
    heads(ws, 4, 'A', ['项目', '月末', '年初', '开账那天'], height=30)
    for col_, f in (('B', '=末序'), ('C', '=初序'), ('D', '=0')):
        helper(ws, 3, col_, f, INT)
    rowof = {k: 5 + i for i, (k, _) in enumerate(BS_ROWS)}
    ROWS.update({f'zc_{k}': v for k, v in rowof.items()})
    for col_, which in (('B', 'e'), ('C', 's'), ('D', '0')):
        vals = bs_values(r, col_, f'{col_}$3', which, rowof)
        for k, lab in BS_ROWS:
            rr = rowof[k]
            if k in ('h', 'h2', 'h3'):
                section(ws, rr, lab)
                continue
            bold = k in ('ta', 'tl', 'te', 'tle', 'chk')
            if col_ == 'B':
                (total if bold else plain)(ws, rr, 'A', lab)
            (total if bold else auto)(ws, rr, col_, '=' + vals[k], MONEY)
    # 开账倒算: 开账那天的资产－负债－实收资本
    rr = rowof['chk'] + 2
    plain(ws, rr, 'A', '开账倒算的未分配利润（开账那天资产－负债－实收资本）')
    auto(ws, rr, 'B', f'=D{rowof["ta"]}-D{rowof["tl"]}-D{rowof["cap"]}', MONEY)
    nm('开账倒算', f"'{ws.title}'!$B${rr}")
    cf_bad(ws, f'B{rowof["chk"]}:D{rowof["chk"]}', f'ABS(B{rowof["chk"]})>0.005')
    ws.freeze_panes = 'B5'
    landscape(ws, portrait=True)
    ws.print_area = f'A1:{last}{rr}'


# ===================================================================== 成本核算表
CB_ROWS = ([('h0', '月初（年初）存栏（头）'), ('c0', '月初（年初）成本'), ('ih', '转入／增加（头）'), ('ic', '转入成本（外购、断奶仔猪）')]
           + [(f'n{x}', f'{n_}') for x, n_ in zip(range(1, N_NAT + 1), NATURES)]
           + [('cost', '本期费用合计'), ('alloc', '　其中：分摊来的（制造费用、商品猪共同）'), ('tot', '合计（月初＋转入＋费用）'),
              ('dead', '死亡、盘亏（头）'), ('sold', '出售（头）'), ('sl', '屠宰（头）'), ('selfg', '自用、转种猪（头）'), ('cull', '种猪淘汰（头）'),
              ('wean', '断奶转出仔猪（头）'), ('o_wean', '转出：断奶仔猪成本'), ('o_sold', '转出：出售成本'), ('o_sl', '转出：屠宰成本'),
              ('o_self', '转出：自用成本'), ('o_gilt', '转出：转种猪价值'), ('o_dead', '转出：死亡损失'), ('o_clr', '转出：清栏差额'),
              ('h1', '月末存栏（头）'), ('c1', '月末成本'), ('u1', '月末每头成本'), ('pu', '自繁仔猪单位成本（每头）')])
CB_LIST = ['no', 'src', 'H0m', 'C0m', 'ih', 'ic'] + [f'{x}m' for x in NATK] + ['cost', 'allocm', 'deadl', 'soldm', 'slm', 'oth', 'outc',
                                                                               'H1m', 'C1m', 'um', 'hdm']
CB_LH = ['批次号', '来源', '月初头数', '月初成本', '转入头数', '转入成本'] + NATURES + ['本月费用', '其中分摊', '死亡盘亏', '出售', '屠宰',
                                                                         '自用转种猪', '转出成本', '月末头数', '月末成本', '每头成本', '头日数']


def build_cbh(ws, r):
    last = CL(len(CB_LIST))
    top(ws, '成本核算表', last, '① 选的月份和本年：种猪群（配种、产房、后备的费用＋分到的制造费用＋种猪折旧，全部转给断奶的自繁仔猪）和商品猪（所有批次加起来）。'
                               '每一个性质＝直接记的＋分摊来的。② 本月每一批：月初＋转入＋本月费用＝合计，单位成本＝(合计－转种猪价值)÷(月初＋转入－死亡盘亏－转种猪)'
                               '（死亡选「计入损失」时不减死亡），出售、屠宰、自用按单位成本转出，卖完了还剩的记清栏差额。', note_h=58)
    widths(ws, {'A': 40})
    section(ws, 3, '① 猪群成本汇总', 'A')
    heads(ws, 4, 'A', ['项目', '本月 种猪群', '本月 商品猪', '本月 合计', '本年 种猪群', '本年 商品猪', '本年 合计'], height=36)
    for c_ in 'BCDEFG':
        ws.column_dimensions[c_].width = 15
    Y = lambda k: year_sum(f'ydd_{k}')
    N_ = lambda k: at_now(f'ydd_{k}')
    yfirst = lambda k: f'IF(年起序>{N_MON},0,INDEX(ydd_{k},年起序))'
    yend = lambda k: f'IF(末序<1,0,INDEX(ydd_{k},末序))'
    sow_n = lambda x, f_: f'{f_(f"S{x}")}+{f_(f"sa{x}")}'
    rows = {}
    for i, (k, lab) in enumerate(CB_ROWS):
        rr = 5 + i
        rows[k] = rr
        bold = k in ('cost', 'tot', 'h1', 'c1')
        (total if bold else plain)(ws, rr, 'A', lab)
    for blk, (f_, fs, fe) in enumerate(((N_, N_, N_), (Y, yfirst, yend))):
        cs, cb, ct = ('B', 'C', 'D') if blk == 0 else ('E', 'F', 'G')
        sow = {'h0': fs('sh0'), 'c0': fs('cin'), 'ih': f_('sin'), 'ic': '0', 'cost': f_('scost'), 'alloc': f_('salloc'),
               'dead': f_('ch9'), 'sold': f_('chs'), 'sl': '0', 'selfg': '0', 'cull': f_('ch8'), 'wean': f_('W'), 'o_wean': f_('pout'),
               'o_sold': '0', 'o_sl': '0', 'o_self': '0', 'o_gilt': '0', 'o_dead': '0', 'o_clr': '0', 'h1': fe('sh1'), 'c1': fe('carry'),
               'u1': '""', 'pu': f'IF({f_("W")}>0,{f_("pout")}/{f_("W")},"")'}
        bat = {'h0': fs('bH0'), 'c0': fs('bC0'), 'ih': f'{f_("bbh")}+{f_("bwh")}+{f_("bgh")}', 'ic': f'{f_("bbc")}+{f_("bwc")}',
               'cost': f'{f_("bdir")}+{f_("balloc")}', 'alloc': f_('balloc'), 'dead': f'{f_("bdead")}+{f_("bloss")}', 'sold': f_('bsold'),
               'sl': f_('bsl'), 'selfg': f'{f_("bself")}+{f_("bgilt")}', 'cull': '0', 'wean': '0', 'o_wean': '0', 'o_sold': f_('bsoldc'),
               'o_sl': f_('bslc'), 'o_self': f_('bselfc'), 'o_gilt': f_('bgv'), 'o_dead': f_('bdeadc'), 'o_clr': f_('bclr'),
               'h1': fe('bH1'), 'c1': fe('bC1'), 'u1': f'IF({fe("bH1")}>0,{fe("bC1")}/{fe("bH1")},"")', 'pu': '""'}
        for x in range(1, N_NAT + 1):
            sow[f'n{x}'] = sow_n(x, f_)
            bat[f'n{x}'] = f_(f'bn{x}')
        sow['tot'] = f'{cs}{rows["c0"]}+{cs}{rows["ic"]}+{cs}{rows["cost"]}'
        bat['tot'] = f'{cb}{rows["c0"]}+{cb}{rows["ic"]}+{cb}{rows["cost"]}'
        for k, _ in CB_ROWS:
            rr = rows[k]
            bold = k in ('cost', 'tot', 'h1', 'c1')
            fmt = HEADS if k in ('h0', 'ih', 'dead', 'sold', 'sl', 'selfg', 'cull', 'wean', 'h1') else MONEY
            (total if bold else auto)(ws, rr, cs, '=' + sow[k], fmt)
            (total if bold else auto)(ws, rr, cb, '=' + bat[k], fmt)
            tv = '""' if k in ('u1', 'pu') else f'{cs}{rr}+{cb}{rr}'
            (total if bold else auto)(ws, rr, ct, '=' + tv, fmt)
    ROWS.update({f'cb_{k}': v for k, v in rows.items()})
    # ② 本月批次明细
    r2 = 5 + len(CB_ROWS) + 2
    section(ws, r2, '② 本月每一批的成本（有变动的批次）', 'A')
    heads(ws, r2 + 1, 'A', CB_LH, height=36)
    ROWS['cb_list'] = r2 + 2
    hc = CL(len(CB_LIST) + 2)
    for i in range(N_PC):
        rr = r2 + 2 + i
        idx_ = f'${hc}{rr}'
        helper(ws, rr, hc, f'=IFERROR(MATCH({i + 1},pcd_km,0),0)', INT)
        P = lambda k: f'INDEX(pcd_{k},{idx_})'
        vals = {'no': P('no'), 'src': P('src'), 'H0m': P('H0m'), 'C0m': P('C0m'), 'ih': f'{P("bhm")}+{P("whm")}+{P("ghm")}',
                'ic': f'{P("bcm")}+{P("wcm")}', 'cost': f'{P("dirm")}+{P("allocm")}', 'allocm': P('allocm'),
                'deadl': f'{P("deadm")}+{P("lossm")}', 'soldm': P('soldm'), 'slm': P('slm'), 'oth': f'{P("selfm")}+{P("giltm")}',
                'outc': f'{P("outcm")}+{P("gvm")}+{P("clrm")}', 'H1m': P('H1m'), 'C1m': P('C1m'), 'um': f'IF({P("H1m")}>0,{P("C1m")}/{P("H1m")},"")',
                'hdm': P('hdm')}
        for x in NATK:
            vals[f'{x}m'] = P(f'{x}m')
        for j, k in enumerate(CB_LIST):
            fmt = None if k in ('no', 'src') else HEADS if k in ('H0m', 'ih', 'deadl', 'soldm', 'slm', 'oth', 'H1m', 'hdm') else MONEY
            c = ws.cell(rr, 1 + j, f'=IF({idx_}=0,"",{vals[k]})')
            c.font, c.number_format = F_AUTO, fmt or 'General'
    ws.column_dimensions[hc].hidden = True
    lined(ws, f'A{r2 + 2}:{last}{r2 + 1 + N_PC}', f'${hc}{r2 + 2}>0')
    for j in range(len(CB_LIST)):
        if j >= 1:
            ws.column_dimensions[CL(1 + j)].width = max(ws.column_dimensions[CL(1 + j)].width or 0, 12)
    ws.column_dimensions['A'].width = 40
    ws.freeze_panes = 'B5'
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${r2 + 1 + N_PC},MAX({r2 + 1},{r2 + 1}+MAX(pcd_km)))"


# ===================================================================== 批次成本（全程）
PB_LIST = ['no', 'src', 'din', 'hin', 'cin'] + [f'L{x}' for x in NATK] + ['ctot', 'dead', 'out', 'gilt', 'H1e', 'C1e', 'outkg', 'outc',
                                                                         'uh', 'ukg', 'surv', 'fcr', 'rev', 'state']
PB_LH = ['批次号', '来源', '进栏日期', '进栏头数', '进栏成本'] + NATURES + ['累计成本合计', '死亡盘亏', '出栏头数\n（出售屠宰自用）', '转种猪',
                                                               '现存头数', '现存成本', '出栏重量\n（公斤）', '出栏成本\n（含清栏差额）', '每头成本',
                                                               '每公斤成本', '成活率', '料肉比', '销售收入\n（填了批次的）', '状态']


def build_pcb(ws, r):
    last = CL(len(PB_LIST))
    top(ws, '批次成本', last, '开账起到选的月份，每一批从进栏到现在：进栏的成本（外购、断奶仔猪、期初）＋每个月的费用（直接记的＋分摊来的，按性质），出栏的头数、重量、成本。'
                            '每头成本、每公斤成本＝出栏成本÷出栏头数（重量）；成活率＝1－死亡盘亏÷进栏头数；料肉比＝饲料公斤÷增重（出栏重量＋死亡重量－进栏重量，'
                            '卖完的批次才算；饲料包括分摊来的饲料）。销售收入只算销售出库填了批次的（屠宰卖肉的没有批次）。', note_h=58)
    heads(ws, 4, 'A', PB_LH, height=48)
    hc = CL(len(PB_LIST) + 2)
    for i in range(N_PC):
        rr = 5 + i
        idx_ = f'${hc}{rr}'
        helper(ws, rr, hc, f'=IFERROR(MATCH({i + 1},pcd_kl,0),0)', INT)
        P = lambda k: f'INDEX(pcd_{k},{idx_})'
        hin = f'({P("h0")}+{P("Lbh")}+{P("Lwh")}+{P("Lgh")})'
        cin = f'({P("c0")}+{P("Lbc")}+{P("Lwc")})'
        outh = f'({P("Lsold")}+{P("Lsl")}+{P("Lself")})'
        outc = f'({P("Loutc")}+{P("Lclr")})'
        gain = f'({P("Loutkg")}+{P("Ldkg")}-{P("Linkg")})'
        vals = {'no': P('no'), 'src': P('src'),
                'din': f'INDEX({r.pc("din")},INDEX(pcd_k,{idx_}))',
                'hin': hin, 'cin': cin,
                'ctot': f'{cin}+' + '+'.join(P(f'L{x}') for x in NATK),
                'dead': f'{P("Ldead")}+{P("Lloss")}', 'out': outh, 'gilt': P('Lgilt'), 'H1e': P('H1e'), 'C1e': P('C1e'),
                'outkg': P('Loutkg'), 'outc': outc,
                'uh': f'IF({outh}>0,{outc}/{outh},"")', 'ukg': f'IF({P("Loutkg")}>0,{outc}/{P("Loutkg")},"")',
                'surv': f'IF({hin}>0,1-({P("Ldead")}+{P("Lloss")})/{hin},"")',
                'fcr': f'IF(AND({P("H1e")}<=0,{gain}>0,{P("Lfeed")}>0),{P("Lfeed")}/{gain},"")',
                'rev': P('Lrev'),
                'state': f'IF({P("H1e")}>0,"在栏",IF({P("H1e")}<0,"头数是负数","已清栏"))'}
        for x in NATK:
            vals[f'L{x}'] = P(f'L{x}')
        for j, k in enumerate(PB_LIST):
            fmt = (None if k in ('no', 'src', 'state') else DATE if k == 'din' else HEADS if k in ('hin', 'dead', 'out', 'gilt', 'H1e') else
                   NUM if k == 'outkg' else RATE if k == 'surv' else '0.00;-0.00;""' if k == 'fcr' else MONEY)
            c = ws.cell(rr, 1 + j, f'=IF({idx_}=0,"",{vals[k]})')
            c.font, c.number_format = F_AUTO, fmt or 'General'
    ws.column_dimensions[hc].hidden = True
    lined(ws, f'A5:{last}{4 + N_PC}', f'${hc}5>0')
    cf_bad(ws, f'{CL(PB_LIST.index("state") + 1)}5:{CL(PB_LIST.index("state") + 1)}{4 + N_PC}',
           f'${CL(PB_LIST.index("state") + 1)}5="头数是负数"')
    widths(ws, {CL(1 + j): (14 if k in ('no',) else 11 if k in ('src', 'state') else 12) for j, k in enumerate(PB_LIST)})
    ws.freeze_panes = 'B5'
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${4 + N_PC},MAX(4,4+MAX(pcd_kl)))"


# ===================================================================== 仔猪成本（种猪群，12 个月）
ZC_ROWS = ([('sh0', '种猪月初头数', 'sh0', HEADS), ('sh1', '种猪月末头数', 'sh1', HEADS), ('shd', '种猪头日数', 'shd', HEADS)]
           + [(f'n{x}', f'{n_}（直接记的）', f'S{x}', MONEY) for x, n_ in zip(range(1, N_NAT + 1), NATURES)]
           + [('sdep', '　其中：种猪折旧', 'sdep', MONEY), ('salloc', '分到的制造费用', 'salloc', MONEY),
              ('scost', '本月种猪群费用合计', 'scost', MONEY), ('cin', '上月结转（还没转出的）', 'cin', MONEY), ('W', '断奶仔猪（头）', 'W', HEADS),
              ('unit', '自繁仔猪单位成本（每头）', 'unit', UNIT), ('pout', '转出：断奶仔猪成本', 'pout', MONEY),
              ('carry', '结转下月（没断奶的月份）', 'carry', MONEY)])


def build_zcb(ws, r):
    last = 'N'
    top(ws, '仔猪成本（种猪群）', last, '种猪群（基础母猪、后备母猪、种公猪、产房里还没断奶的仔猪）每个月的费用：直接记到种猪群的（饲料、兽药、配种、工资…）、种猪折旧、分到的'
                                  '制造费用，加上上月结转，除以当月断奶转入批次的头数＝自繁仔猪单位成本；那个月没断奶就整个结转下月。', note_h=44)
    widths(ws, {'A': 32, 'B': 14})
    for i in range(12):
        ws.column_dimensions[CL(3 + i)].width = 12
    heads(ws, 4, 'A', ['项目', '本年'], height=30)
    mon_hdr(ws, 4, 3)
    for i, (k, lab, col_, fmt) in enumerate(ZC_ROWS):
        rr = 5 + i
        bold = k in ('scost', 'unit')
        (total if bold else plain)(ws, rr, 'A', lab)
        nmk = f'ydd_{col_}'
        if k in ('sh0', 'cin'):
            yv = f'IF(年起序>{N_MON},0,INDEX({nmk},年起序))'
        elif k in ('sh1', 'carry'):
            yv = f'IF(末序<1,0,INDEX({nmk},末序))'
        elif k == 'unit':
            yv = f'IF({year_sum("ydd_W")}>0,{year_sum("ydd_pout")}/{year_sum("ydd_W")},"")'
        else:
            yv = year_sum(nmk)
        (total if bold else auto)(ws, rr, 'B', '=' + yv, fmt)
        for j in range(12):
            v = at_m(nmk, j + 1)
            if k == 'unit':
                v = f'IF({at_m("ydd_W", j + 1)}>0,{v},"")'
            (total if bold else auto)(ws, rr, CL(3 + j), '=' + v, fmt)
        ROWS[f'zcb_{k}'] = rr
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{4 + len(ZC_ROWS)}'


# ===================================================================== 制造费用分摊
FT_ROWS = ([(f'B{x}', f'制造费用：{n_}', f'B{x}') for x, n_ in zip(range(1, N_NAT + 1), NATURES)]
           + [('Btot', '制造费用合计', 'Btot'), ('salloc', '　分到种猪群', 'salloc'), ('bb', '　分到商品猪批次', None), ('uaB', '　没分出去（进利润表）', 'uaB')]
           + [(f'A{x}', f'商品猪（共同）：{n_}', f'A{x}') for x, n_ in zip(range(1, N_NAT + 1), NATURES)]
           + [('Atot', '商品猪（共同）合计', 'Atot'), ('ba', '　分到商品猪批次', None), ('uaA', '　没分出去（进利润表）', 'uaA'),
              ('sbB', '分摊依据：种猪群（制造费用）', 'sbB'), ('sumB', '分摊依据：制造费用合计', 'sumB'), ('sumA', '分摊依据：商品猪（共同）合计', 'sumA')])
FT_LIST = ['obj', 'bB', 'shB', 'aB', 'bA', 'shA', 'aA', 'tot']
FT_LH = ['对象', '制造费用的分摊依据', '份额', '分到的制造费用', '商品猪（共同）的分摊依据', '份额', '分到的商品猪（共同）', '分到的合计']


def build_ftb(ws, r):
    last = 'N'
    top(ws, '制造费用分摊', last, '① 每个月的费用池：制造费用（全场共同的：水电、维修、场长技术员工资、猪舍设备折旧…；记到种猪群和商品猪批次）、商品猪（共同）（只给商品猪的：'
                                '保育育肥的饲养员、共同的饲料兽药…；只记到批次）。分摊依据在【基础资料】① 选：头日数（存栏头数×天数，种猪可以乘折算系数）、饲料金额、直接费用。'
                                '那个月没有可以分的（没猪），费用进利润表「没分出去的费用」。② 选的月份每一个对象分到多少。', note_h=58)
    widths(ws, {'A': 34, 'B': 14})
    for i in range(12):
        ws.column_dimensions[CL(3 + i)].width = 14
    section(ws, 3, '① 每个月的费用池和分摊', 'A')
    heads(ws, 4, 'A', ['项目', '本年'], height=30)
    mon_hdr(ws, 4, 3)
    for i, (k, lab, col_) in enumerate(FT_ROWS):
        rr = 5 + i
        bold = k in ('Btot', 'Atot')
        (total if bold else plain)(ws, rr, 'A', lab)
        fmt = HEADS if k in ('sbB', 'sumB', 'sumA') else MONEY
        if col_:
            yv = year_sum(f'ydd_{col_}')
            mv = lambda j: at_m(f'ydd_{col_}', j)
        elif k == 'bb':
            yv = f'{year_sum("ydd_Btot")}-{year_sum("ydd_salloc")}-{year_sum("ydd_uaB")}'
            mv = lambda j: f'{at_m("ydd_Btot", j)}-{at_m("ydd_salloc", j)}-{at_m("ydd_uaB", j)}'
        else:
            yv = f'{year_sum("ydd_Atot")}-{year_sum("ydd_uaA")}'
            mv = lambda j: f'{at_m("ydd_Atot", j)}-{at_m("ydd_uaA", j)}'
        (total if bold else auto)(ws, rr, 'B', '=' + yv, fmt)
        for j in range(12):
            (total if bold else auto)(ws, rr, CL(3 + j), '=' + mv(j + 1), fmt)
        ROWS[f'ft_{k}'] = rr
    # ② 本月明细
    r2 = 5 + len(FT_ROWS) + 2
    section(ws, r2, '② 选的月份：每个对象分到多少（种猪群和这个月在栏的批次）', 'A')
    heads(ws, r2 + 1, 'A', FT_LH, height=36)
    ROWS['ft_list'] = r2 + 2
    sumA, sumB = at_now('ydd_sumA'), at_now('ydd_sumB')
    Atot, Btot = at_now('ydd_Atot'), at_now('ydd_Btot')
    hc = 'P'
    for i in range(N_PC + 1):
        rr = r2 + 2 + i
        if i == 0:
            vals = {'obj': '"种猪群"', 'bB': at_now('ydd_sbB'), 'bA': '0'}
        else:
            helper(ws, rr, hc, f'=IFERROR(MATCH({i},pcd_km,0),0)', INT)
            idx_ = f'${hc}{rr}'
            vals = {'obj': f'INDEX(pcd_no,{idx_})', 'bB': f'INDEX(pcd_bBm,{idx_})', 'bA': f'INDEX(pcd_bAm,{idx_})'}
        vals['shB'] = f'IF({sumB}>0,B{rr}/{sumB},0)'
        vals['aB'] = f'C{rr}*{Btot}'
        vals['shA'] = f'IF({sumA}>0,E{rr}/{sumA},0)'
        vals['aA'] = f'F{rr}*{Atot}'
        vals['tot'] = f'D{rr}+G{rr}'
        for j, k in enumerate(FT_LIST):
            fmt = None if k == 'obj' else RATE if k in ('shB', 'shA') else HEADS if k in ('bB', 'bA') else MONEY
            v = vals[k] if i == 0 else f'IF({f"${hc}{rr}"}=0,"",{vals[k]})'
            c = ws.cell(rr, 1 + j, '=' + v)
            c.font, c.number_format = F_AUTO, fmt or 'General'
    ws.column_dimensions[hc].hidden = True
    lined(ws, f'A{r2 + 2}:H{r2 + 2 + N_PC}', f'OR(ROW()={r2 + 2},${hc}{r2 + 2}>0)')
    for c_ in 'CDEFGH':
        ws.column_dimensions[c_].width = max(ws.column_dimensions[c_].width or 0, 14)
    ws.freeze_panes = 'B5'
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${r2 + 2 + N_PC},{r2 + 2}+MAX(pcd_km))"


# ===================================================================== 首页
def build_home(ws, r):
    last = 'H'
    title(ws, '=公司名&" · 首页（"&期间&"）"', last)
    note(ws, '选年份、月份（空着＝最后一笔记录的月份），所有报表都跟着变。录入本有红字的行不算（改好就算）。这一页的数都是报表本算的，看明细到各张报表。', last, height=30)
    plain(ws, 4, 'A', '年份')
    plain(ws, 4, 'C', '月份')
    plain(ws, 4, 'E', '（空着＝最后一笔记录的月份）')
    widths(ws, {'A': 44, 'B': 16, 'C': 16, 'D': 10, 'E': 32, 'F': 16, 'G': 16, 'H': 16})
    section(ws, 6, '① 经营（本月、本年）', 'A')
    heads(ws, 7, 'A', ['项目', '本月', '本年'], height=24)
    biz = [('营业收入', 'rev'), ('营业成本', 'cogs'), ('毛利', 'gp'), ('期间费用（销售、管理、财务、税金）', None), ('净利润', 'np')]
    for i, (lab, k) in enumerate(biz):
        rr = 8 + i
        plain(ws, rr, 'A', lab)
        if k:
            auto(ws, rr, 'B', '=' + at_now(f'ydd_{k}'), MONEY)
            auto(ws, rr, 'C', '=' + year_sum(f'ydd_{k}'), MONEY)
        else:
            auto(ws, rr, 'B', '=' + '+'.join(at_now(f'ydd_{x}') for x in ('e1', 'e2', 'e3', 'e4')), MONEY)
            auto(ws, rr, 'C', '=' + '+'.join(year_sum(f'ydd_{x}') for x in ('e1', 'e2', 'e3', 'e4')), MONEY)
        ROWS[f'home_biz_{i}'] = rr
    section(ws, 6, '② 存栏和出栏（选的月份）', 'E')
    heads(ws, 7, 'E', ['项目', '数'], height=24)
    stock = [('种猪（月末，头）', f'IF(末序<1,0,INDEX(ydd_sh1,末序))', HEADS),
             ('商品猪（月末，头）', f'IF(末序<1,0,INDEX(ydd_bH1,末序))', HEADS),
             ('在栏批次（月末）', 'SUMPRODUCT((pcd_H1e>0)*1)', HEADS),
             ('本月断奶仔猪（头）', at_now('ydd_W'), HEADS),
             ('本月出栏（出售＋屠宰，头）', f'{at_now("ydd_bsold")}+{at_now("ydd_bsl")}', HEADS),
             ('本月出栏重量（公斤）', at_now('ydd_boutkg'), NUM),
             ('本月商品猪死亡、盘亏（头）', f'{at_now("ydd_bdead")}+{at_now("ydd_bloss")}', HEADS)]
    for i, (lab, f_, fmt) in enumerate(stock):
        rr = 8 + i
        plain(ws, rr, 'E', lab)
        auto(ws, rr, 'F', '=' + f_, fmt)
        ROWS[f'home_stock_{i}'] = rr
    section(ws, 16, '③ 成本（选的月份）', 'A')
    heads(ws, 17, 'A', ['项目', '数'], height=24)
    cost = [('自繁仔猪单位成本（每头）', f'IF({at_now("ydd_W")}>0,{at_now("ydd_unit")},"")', UNIT),
            ('商品猪月末每头成本', f'IF(末序<1,"",IF(INDEX(ydd_bH1,末序)>0,INDEX(ydd_bC1,末序)/INDEX(ydd_bH1,末序),""))', UNIT),
            ('本月制造费用', at_now('ydd_Btot'), MONEY), ('本月商品猪（共同）费用', at_now('ydd_Atot'), MONEY),
            ('本月没分出去的费用', f'{at_now("ydd_uaA")}+{at_now("ydd_uaB")}', MONEY)]
    for i, (lab, f_, fmt) in enumerate(cost):
        rr = 18 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + f_, fmt)
        ROWS[f'home_cost_{i}'] = rr
    section(ws, 16, '④ 资金和往来（月末）', 'E')
    heads(ws, 17, 'E', ['项目', '数'], height=24)
    zr = lambda k: f"'{ZC}'!$B${ROWS['zc_' + k]}"
    money = [('货币资金', zr('cash')), ('应收账款', zr('ar')), ('应付账款', zr('ap')), ('借款', zr('loan')),
             ('资产负债表核对（月末，应该是 0）', zr('chk')), ('资产负债表核对（年初，应该是 0）', f"'{ZC}'!$C${ROWS['zc_chk']}")]
    for i, (lab, f_) in enumerate(money):
        rr = 18 + i
        plain(ws, rr, 'E', lab)
        auto(ws, rr, 'F', '=' + f_, MONEY)
        ROWS[f'home_money_{i}'] = rr
    cf_bad(ws, f'F{18 + 4}:F{18 + 5}', f'ABS(F{18 + 4})>0.005')
    # ⑤ 要处理的问题
    r5 = 25
    section(ws, r5, '⑤ 要处理的问题（录入本红字的行不算，改好就算）', 'A')
    heads(ws, r5 + 1, 'A', ['检查', '数', '说明'], height=24)
    ws.merge_cells(f'C{r5 + 1}:H{r5 + 1}')
    red = lambda sheet, col_, r1, r0=R0: (f'SUMPRODUCT((LEN({r.c(sheet, col_, r0, r1)})>0)*(LEFT({r.c(sheet, col_, r0, r1)},2)<>"注意")'
                                          f'*(LEFT({r.c(sheet, col_, r0, r1)},1)<>"（"))')
    checks = [(f'【{n_}】红字的行', red(sh, cm['tip'], r1), '到那张表看「问题提示」')
              for n_, sh, cm, r1 in ((CG, CG, CGc, CG1), (XS, XS, XSc, XS1), (BD, BD, BDc, BD1), (LY, LY, LYc, LY1), (PD, PD, PDc, PD1),
                                     (GZ, GZ, GZc, GZ1), (ZJ, ZJ, ZJc, ZJ1), (FY, FY, FYc, FY1), (PC, PC, PCc, PC1), (ZZ, ZZ, ZZc, ZZ1),
                                     (GZC, GZC, GDc, GZC1), (TX, TX, TXc, TX1), (ML, ML, MLc, ML1), (DW, DW, DWc, DW1), (YG, YG, YGc, YG1),
                                     (QC, QC, QCc, QC1))]
    checks += [
        ('【基础资料】红字（设置、账户、收支类别、产品）',
         f'{red(JC, ACCc["tip"], ACC1, ACC0)}+{red(JC, CATc["tip"], CAT1, CAT0)}+{red(JC, PRc["tip"], PR1, PR0)}+'
         f'IF(LEN({r.cell(JC, "A", SET["fa_salv"] + 1)})>0,1,0)', '到【基础资料】看提示（① 设置下面的红字、账户、收支类别、产品）'),
        ('资金流水分不了类的（待查）笔数', f'SUMIFS({r.zj("ok")},{r.zj("ok")},1,{r.zj("eff")},0)', '收支类别、往来单位、对方账户、资产编号没选对；钱照样算在账户上'),
        ('物料月末库存是负数的个数', 'SUMPRODUCT((wld_qe<-0.000001)*1)', '领用、盘点比买的多：漏记采购？看【物料进销存】'),
        ('物料领用了却没有单价的个数', 'SUMPRODUCT((wld_nc>0)*1)', '还没采购过、也没有期初金额：成本是 0'),
        ('批次头数是负数的个数', 'SUMPRODUCT((pcd_H1e<0)*1)', '卖的、死的比进的多：看【批次成本】'),
        ('本年没分出去的费用', f'{year_sum("ydd_uaA")}+{year_sum("ydd_uaB")}', '那个月没有在栏的猪可以分（进利润表营业成本）'),
        ('本年清栏差额', year_sum('ydd_bclr'), '批次卖完了还剩的成本（或者进栏超过 ' + str(N_LIFE) + ' 个月强制清掉的）'),
        ('资产负债表核对（月末）', zr('chk'), '应该是 0'),
    ]
    for i, (lab, f_, tip) in enumerate(checks):
        rr = r5 + 2 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + f_, MONEY if '差额' in lab or '没分出去' in lab or '核对' in lab else HEADS)
        c = plain(ws, rr, 'C', tip)
        ws.merge_cells(f'C{rr}:H{rr}')
        cf_bad(ws, f'B{rr}', f'ABS(B{rr})>0.005')
        ROWS[f'home_chk_{i}'] = rr
    ws.freeze_panes = 'A5'
    landscape(ws, portrait=True)
    ws.print_area = f'A1:{last}{r5 + 1 + len(checks)}'
