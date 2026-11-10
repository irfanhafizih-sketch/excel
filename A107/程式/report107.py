"""Build A107-2_报表本.xlsx sheets (ext=True: '[1]Sheet' links to the entry book; ext=False: local refs for the merged test copy).
Every figure comes from the entry book. 门店利润表 and 门店资产负债表 show the 12 stores, 总部 and 合计 side by side (本月 / 本年,
期末 / 年初 one block under the other); the other reports follow the 首页 门店 (合计 = all). 总部's profit or loss is allocated to
the stores every month (分摊底稿), so 总部's 净利润 is 0 once a month's shares add up to 1. A store's 资产负债表 holds its own cash,
待到账营业款, stock and assets; everything owed to or by outsiders is kept at 总部, and 「内部往来」 balances each store against 总部."""
from openpyxl.styles import Alignment, Font, Border
from openpyxl.formatting.rule import FormulaRule
from rbase107 import *
from ledger107 import (build_ad, build_kd, build_ft, build_qd, build_wd, build_md, build_cd, ADc, KDc, FTc, WDc, MDc, PL_LINES, EXPK, INCK,
                       md_col, md_ref, kd_row, kd_sum, kd_at, ft_alloc, qd_col, qd_cc, qd_rng, qd_crng, QD_SLOTS, N_QD, ymc, mic, uc,
                       ad_dep, N_WL)
import guide107

UC0 = 'B'                # first unit column of the side-by-side statements (B..M stores, N 总部, O 合计)
TOTC = ucol(UC0, HQ + 1)
N_SHOW_WL, N_SHOW_AD, N_SHOW_GZ, N_SHOW_FL, N_LIST = 300, 120, 150, 60, 80


def build_report(wb, ext):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    home_names(s[HOME], r)
    build_ad(s[AD], r)
    build_kd(s[KD], r)
    build_ft(s[FT], r)
    build_qd(s[QD], r)
    build_wd(s[WD], r)
    build_md(s[MD], r)
    _zb(s[ZB], r)
    _lr(s[LR])
    _mr(s[MR])
    _bs(s[BSH], r)
    _xs(s[XS], r)
    _jxc(s[JXC], r)
    _fyf(s[FYF], r)
    _dzd(s[DZD], r)
    build_cd(s[CD], r)
    _gzh(s[GZH], r)
    _qdv(s[QDV], r)
    _yf(s[YF], r)
    _zjt(s[ZJT])
    guide107.build_guide(s[SM])
    _home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    names_entry = set(_entry_names())
    clash = names_entry & set(NAMES)
    assert not clash, f'report names that the entry book also has (the merged copy would clash): {sorted(clash)[:10]}'
    return wb


def _entry_names():
    from entry107 import entry_names
    return list(entry_names())


def setup_print(ws, landscape=True, area=None):
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    if area:
        ws.print_area = area


def cf_hide_blank(ws, rr, last_col, label_col='A'):
    """a spare 收支类别 line (no category yet) looks like an empty row"""
    ws.conditional_formatting.add(f'{label_col}{rr}:{last_col}{rr}', FormulaRule(formula=[f'${label_col}${rr}=""'], font=Font(color='FFFFFFFF'),
                                                                              fill=fill('FFFFFFFF'), border=Border()))


def pl_block(ws, r0, put_values, keys=None, label_col='A', last_col='O'):
    """write 利润表 lines from row r0; put_values(row, key, kind) writes the numbers; returns ({key: row}, next row)"""
    rows = {}
    rr = r0
    for key, label, kind in PL_LINES:
        if keys is not None and key not in keys and kind != 'sec':
            continue
        if kind == 'sec':
            if keys is not None:
                continue
            ws.cell(rr, col(label_col), label).font = F_SECTION
            rr += 1
            continue
        if kind == 'slot':
            c = auto(ws, rr, label_col, f"='{MD}'!$B${MDc[key]}&\"\"")
            c.alignment = Alignment(indent=1, vertical='center')
            cf_hide_blank(ws, rr, last_col, label_col)
        elif kind == 'total':
            total(ws, rr, label_col, label)
        else:
            c = auto(ws, rr, label_col, label)
            c.alignment = Alignment(indent=1, vertical='center')
        put_values(rr, key, kind)
        rows[key] = rr
        rr += 1
    return rows, rr


# ===================================================================================== 门店利润表
def _lr(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 门店利润表（12 家店、总部、合计并排；上面本月，下面本年 1 月到首页月份）', 'P')
    note(ws, '营业收入：银豹销售汇总的实收（含联营商品），联营按「基础资料」的总额法或净额法；供应商费用收入来自供应商对账的扣款。营业成本：自营商品销售成本按进销存'
             '（月末库存有登记就倒算，没有按银豹成本、预估毛利率或进货即成本）；联营结算成本＝联营结算的返还金额。费用：资金流水、费用登记的费用类别，工资表的人工成本，'
             '收银到账的手续费，折旧摊销。总部的利润每个月按销售额或按比例分到各店（「总部费用分摊」），所以总部栏的净利润是 0。', 'P', height=72)
    widths(ws, {'A': 36, 'P': 9})
    for u in range(1, HQ + 2):
        ws.column_dimensions[ucol(UC0, u)].width = 14 if u > HQ else 13
    ws.freeze_panes = 'B5'
    out = {}
    r0 = 3
    for p, lab in (('M', '="本月（"&月份名&"）"'), ('Y', '="本年累计（"&选年&"年 1～"&选月&"月）"')):
        c = ws.cell(r0, 1, lab)
        c.font = F_SECTION
        head(ws, r0 + 1, 'A', '项目')
        unit_heads(ws, r0 + 1, UC0)
        head(ws, r0 + 1, 'P', '占收入%\n（合计）')
        ws.row_dimensions[r0 + 1].height = 30

        def put(rr, key, kind, p=p):
            pf = total if kind == 'total' else auto
            for u in UNITS:
                pf(ws, rr, ucol(UC0, u), f'={md_ref(key, u, p)}', MONEY)
            pf(ws, rr, TOTC, f'=SUM({ucol(UC0, 1)}{rr}:{ucol(UC0, HQ)}{rr})', MONEY)
        rows, nxt = pl_block(ws, r0 + 2, put)
        for key, rr in rows.items():
            auto(ws, rr, 'P', f'=IF(N(${TOTC}${rows["rev"]})=0,"",{TOTC}{rr}/${TOTC}${rows["rev"]})', PCT)
        pr = rows['profit']
        cf_bad(ws, f'{ucol(UC0, 1)}{pr}:{TOTC}{pr}', f'N({ucol(UC0, 1)}{pr})<0')
        cf_blank_unit(ws, f'{ucol(UC0, 1)}{r0 + 2}:{ucol(UC0, N_ST)}{nxt - 1}', f'{ucol(UC0, 1)}${r0 + 1}')
        out[p] = rows
        r0 = nxt + 2
    ROWS['lr'] = out
    setup_print(ws)


# ===================================================================================== 月度利润
def _mr(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 月度利润（首页选的门店；合计＝12 家店＋总部）', 'O')
    note(ws, '跟门店利润表同样的项目，按月排开，看首页选的门店（选「合计」看全部加起来，总部费用分摊互相抵掉）。首页月份以后的月份是 0。', 'O', height=30)
    widths(ws, {'A': 36, 'N': 2, 'O': 15})
    ws.freeze_panes = 'B5'
    c = ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年"')
    c.font = F_SECTION
    head(ws, 4, 'A', '项目')
    months_head(ws, 4, 'B')
    head(ws, 4, 'O', '本年累计')
    for m in range(1, 13):
        ws.column_dimensions[CL(1 + m)].width = 13

    def put(rr, key, kind):
        pf = total if kind == 'total' else auto
        for m in range(1, 13):
            pf(ws, rr, CL(1 + m), f'={md_ref(key, "S", m)}', MONEY)
        pf(ws, rr, 'O', f'=SUM(B{rr}:M{rr})', MONEY)
    rows, _ = pl_block(ws, 5, put, last_col='O')
    ROWS['mr'] = rows
    setup_print(ws)


# ===================================================================================== 资金汇总
ZB0 = 6
N_ACC = ACC1 - ACC0 + 1


def _zb(ws, r):
    zj = r.zj
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 资金汇总（每个账户的余额、本月收支；各店、总部的钱）', 'K')
    note(ws, '每个账户：年初、月初、本月收入、本月支出（不含内部转账）、转入、转出、月末。账户属于哪家店或总部看基础资料的「所属」；个人代付账户的余额为负＝公司欠他'
             '（资产负债表算其他应付款）。下面是各店、总部的月末资金和本月资金流向（按资金流水每一笔的门店）。账户名称重复的，流水只算在第一个。', 'K', height=48)
    widths(ws, {'A': 14, 'B': 8, 'C': 9, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 14, 'K': 24})
    ws.freeze_panes = 'B6'
    heads(ws, 5, 'A', ['账户', '类型', '所属', '年初', '月初', '本月收入', '本月支出', '本月转入', '本月转出', '月末', '备注'])
    hcols = {'unit': 'S', 'first': 'T', 'cash': 'U', 'df': 'V'}   # right of the 资金流向 table (D..Q)
    for k, c_ in hcols.items():
        head(ws, 5, c_, k, helper=True)
    last = ZB0 + N_ACC - 1
    tr_ = TC['内部转账']
    for i in range(N_ACC):
        rr = ZB0 + i
        a = i + 1
        jc = lambda key: r.at(JC, f'${ACCc[key]}${ACC0 + i}')
        auto(ws, rr, 'A', f'={jc("name")}&""')
        auto(ws, rr, 'B', f'={jc("type")}&""')
        auto(ws, rr, 'C', f'=IF(A{rr}="","",INDEX(单位名,MAX(1,$S{rr})))')
        helper(ws, rr, 'S', f'=N({jc("unit_i")})', INT)
        helper(ws, rr, 'T', f'=N({jc("first")})', INT)
        helper(ws, rr, 'U', f'=IF(AND(T{rr}=1,B{rr}<>"个人代付"),1,0)', INT)
        helper(ws, rr, 'V', f'=IF(AND(T{rr}=1,B{rr}="个人代付"),1,0)', INT)
        bal = lambda X: (f'$T{rr}*(N({jc("open")})+SUMIFS({zj("net")},{zj("acct_i")},{a},{ymc(zj("ym"), X)})'
                         f'-SUMIFS({zj("net")},{zj("peer_i")},{a},{zj("ct")},{tr_},{ymc(zj("ym"), X)}))')
        auto(ws, rr, 'D', '=' + bal('A'), MONEY)
        auto(ws, rr, 'E', '=' + bal('B'), MONEY)
        mc = ymc(zj('ym'), 'M')
        auto(ws, rr, 'F', f'=$T{rr}*SUMIFS({zj("net")},{zj("acct_i")},{a},{zj("ct")},"<>{tr_}",{zj("net")},">0",{mc})', MONEY)
        auto(ws, rr, 'G', f'=-$T{rr}*SUMIFS({zj("net")},{zj("acct_i")},{a},{zj("ct")},"<>{tr_}",{zj("net")},"<0",{mc})', MONEY)
        auto(ws, rr, 'H', f'=$T{rr}*(SUMIFS({zj("net")},{zj("acct_i")},{a},{zj("ct")},{tr_},{zj("net")},">0",{mc})'
                          f'-SUMIFS({zj("net")},{zj("peer_i")},{a},{zj("ct")},{tr_},{zj("net")},"<0",{mc}))', MONEY)
        auto(ws, rr, 'I', f'=$T{rr}*(-SUMIFS({zj("net")},{zj("acct_i")},{a},{zj("ct")},{tr_},{zj("net")},"<0",{mc})'
                          f'+SUMIFS({zj("net")},{zj("peer_i")},{a},{zj("ct")},{tr_},{zj("net")},">0",{mc}))', MONEY)
        auto(ws, rr, 'J', f'=E{rr}+F{rr}-G{rr}+H{rr}-I{rr}', MONEY)
        auto(ws, rr, 'K', f'=IF(A{rr}="","",IF(T{rr}=0,"名称重复了（流水只算在第一个）",IF(B{rr}="个人代付",IF(J{rr}<0,"公司欠他（其他应付款）",'
                          f'IF(J{rr}>0,"他欠公司（其他应收款）","")),IF(J{rr}<-0.005,"余额为负，请检查",""))))')
    cf_bad(ws, f'K{ZB0}:K{last}', f'OR(LEFT($K{ZB0},2)="名称",LEFT($K{ZB0},2)="余额")')
    t = last + 1
    total(ws, t, 'A', '合计'); total(ws, t, 'B'); total(ws, t, 'C'); total(ws, t, 'K')
    for c_ in 'DEFGHIJ':
        total(ws, t, c_, f'=SUM({c_}{ZB0}:{c_}{last})', MONEY)
    for c_ in hcols.values():
        ws.column_dimensions[c_].hidden = True
    rg = lambda c_: f"'{ZB}'!${c_}${ZB0}:${c_}${last}"
    for k, c_ in (('balA', 'D'), ('balB', 'E'), ('balM', 'J'), ('unit', 'S'), ('first', 'T'), ('cash', 'U'), ('df', 'V'), ('name', 'A')):
        nm(f'zb_{k}', rg(c_))
    ROWS['zb_total'] = t
    # 各店、总部的月末资金
    r1 = t + 2
    section(ws, r1, '各店、总部的钱（月末；按账户所属）')
    heads(ws, r1 + 1, 'A', ['门店', '', '', '年初资金', '月初资金', '', '', '', '', '月末资金', '个人代付（月末）'])
    for u in UNITS + [HQ + 1]:
        rr = r1 + 1 + u
        if u <= HQ:
            plain(ws, rr, 'A', f'={uname(u)}' if u <= N_ST else PUB)
            for c_, k in (('D', 'balA'), ('E', 'balB'), ('J', 'balM')):
                auto(ws, rr, c_, f'=SUMIFS(zb_{k},zb_unit,{u},zb_cash,1)', MONEY)
            auto(ws, rr, 'K', f'=SUMIFS(zb_balM,zb_unit,{u},zb_df,1)', MONEY)
        else:
            total(ws, rr, 'A', TOT)
            for c_ in 'DEJK':
                total(ws, rr, c_, f'=SUM({c_}{r1 + 2}:{c_}{rr - 1})', MONEY)
    ROWS['zb_unit0'] = r1 + 2
    # 本月资金流向（按每一笔的门店）
    r2 = r1 + HQ + 4
    section(ws, r2, '本月资金流向（收入为正、支出为负；按资金流水每一笔的门店，内部转账不算）')
    head(ws, r2 + 1, 'A', '类型')
    ws.merge_cells(f'A{r2 + 1}:C{r2 + 1}')
    types = [t_ for t_ in LB_TYPES if t_ != '内部转账'] + ['待查（类别没选或不对）', '内部转账（对方账户不对）']
    for j in range(HQ + 1):
        head(ws, r2 + 1, CL(4 + j), (f'={uname(j + 1)}' if j < N_ST else PUB) if j < HQ else TOT)
    rr = r2 + 2
    ROWS['zb_flow0'] = rr
    for t_ in types:
        plain(ws, rr, 'A', t_)
        ws.merge_cells(f'A{rr}:C{rr}')
        if t_.startswith('待查'):
            crit = f'{zj("ct")},{DC}'
        elif t_.startswith('内部转账'):
            crit = f'{zj("ct")},{tr_},{zj("peer_i")},0'
        else:
            crit = f'{zj("ct")},{TC[t_]}'
        for j in range(HQ):
            auto(ws, rr, CL(4 + j), f'=SUMIFS({zj("net")},{crit},{zj("st")},{j + 1},{ymc(zj("ym"), "M")})', MONEY)
        auto(ws, rr, CL(4 + HQ), f'=SUM(D{rr}:{CL(3 + HQ)}{rr})', MONEY)
        rr += 1
    total(ws, rr, 'A', '本月资金净增减')
    ws.merge_cells(f'A{rr}:C{rr}')
    for j in range(HQ + 1):
        c_ = CL(4 + j)
        total(ws, rr, c_, f'=SUM({c_}{r2 + 2}:{c_}{rr - 1})', MONEY)
    plain(ws, rr + 1, 'A', '核对：月末－月初－上面合计')
    ws.merge_cells(f'A{rr + 1}:C{rr + 1}')
    cc = CL(4 + HQ)
    auto(ws, rr + 1, cc, f'=ROUND(J{t}-E{t}-{cc}{rr},2)', MONEY)
    cf_bad(ws, f'{cc}{rr + 1}', f'ABS({cc}{rr + 1})>=0.01')
    ROWS['zb_check'] = (rr + 1, cc)
    for j in range(HQ + 1):
        ws.column_dimensions[CL(4 + j)].width = max(ws.column_dimensions[CL(4 + j)].width or 0, 14)
    setup_print(ws)


# ===================================================================================== 门店资产负债表
HCOL0 = 18               # R: hidden calculation (期末 R..AD, 年初 AE..AQ)


def hcol(d, u):
    return CL(HCOL0 + (0 if d == 'M' else HQ) + u - 1)


def _bs(ws, r):
    zj, sk, zf, gz, fy = r.zj, r.sk, r.zf, r.gz, r.fy
    a, w = ADc.nm, WDc.nm
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 门店资产负债表（12 家店、总部、合计；上面期末＝首页月份的月末，下面年初＝上年末，开账那年＝开账时）', 'O')
    note(ws, '门店栏：门店自己的钱（所属门店的账户）、待到账营业款、库存、固定资产、长期待摊、待摊费用；跟供应商、客户、员工、银行的往来，会员储值、借款、实收资本都记在总部栏。'
             '「内部往来」＝门店跟总部之间的差额（门店栏为负债＝门店欠总部：总部替门店付的货款费用、门店的营业款交到总部账户……），合计栏互相抵掉。'
             '未分配利润＝开账倒算＋以前年度利润＋本年利润（都是分摊总部费用以后的）－分红。最下面核对应为 0（门店栏一定是 0，总部、合计栏是真的核对）。', 'O', height=72)
    widths(ws, {'A': 34, 'Q': 30})
    for u in range(1, HQ + 2):
        ws.column_dimensions[ucol(UC0, u)].width = 14 if u > HQ else 13
    ws.freeze_panes = 'B5'
    H = {}
    hr = [5]
    head(ws, 4, 'Q', '计算明细')
    for d in ('M', 'A'):
        for u in UNITS:
            head(ws, 4, hcol(d, u), f'={uname(u)}&"{"期末" if d == "M" else "年初"}"' if u <= N_ST else f'{PUB}{"期末" if d == "M" else "年初"}',
                 helper=True)

    def hv(key, label, fn):
        rr = hr[0]
        plain(ws, rr, 'Q', label)
        for d in ('M', 'A'):
            for u in UNITS:
                helper(ws, rr, hcol(d, u), '=' + fn(u, d), MONEY)
        H[key] = rr
        hr[0] += 1

    hx = lambda key, u, d: f'{hcol(d, u)}{H[key]}'
    X = lambda d: 'E' if d == 'M' else 'A'
    MI = lambda d: '本月序' if d == 'M' else '年初点'
    hq = lambda u, body: body if u == HQ else '0'
    zs = lambda ct, d, extra='': f'SUMIFS({zj("net")},{zj("ct")},{ct}{extra},{ymc(zj("ym"), X(d))})'
    hv('cash', '货币资金（所属这家的账户，个人代付除外）', lambda u, d: f'SUMIFS(zb_bal{"M" if d == "M" else "A"},zb_unit,{u},zb_cash,1)')
    hv('df_pos', '个人代付账户：他欠公司', lambda u, d: f'SUMIFS(zb_bal{d},zb_unit,{u},zb_df,1,zb_bal{d},">0")')
    hv('df_neg', '个人代付账户：公司欠他', lambda u, d: f'-SUMIFS(zb_bal{d},zb_unit,{u},zb_df,1,zb_bal{d},"<0")')
    hv('pend', '待到账营业款（期初＋到账渠道收银－已到账）',
       lambda u, d: (f'N({r.qc("待到账营业款", u)})+SUM({qd_rng(u, "NM" if d == "M" else "NA")})' if u <= N_ST
                     else f'N({r.qc("待到账营业款", u)})+SUM({qd_crng("HM" if d == "M" else "HA")})'))
    for t_, lab in (('ar', '应收'), ('ap', '应付'), ('ot', '其他往来')):
        hv(f'{t_}_pos', f'{lab}（按单位，正数；全公司）', lambda u, d, t_=t_: hq(u, f'SUMIF({w(t_ + d)},">0")'))
        hv(f'{t_}_neg', f'{lab}（按单位，负数取正；全公司）', lambda u, d, t_=t_: hq(u, f'-SUMIF({w(t_ + d)},"<0")'))
    hv('inv', '库存商品（进销存月末）', lambda u, d: ('0' if u == HQ else
                                                   f'IF({MI(d)}<报_开账序,N({r.at(JC, "$" + STc["inv0"] + "$" + str(ST0 + u - 1))}),{kd_at("end", u, MI(d))})'))
    fyp = lambda u, d, ct: (f'SUMPRODUCT(({fy("st")}={u})*({fy("ct")}={ct})*(({fy("dm")}<={MI(d)})*{fy("amt_u")}-{fy("mamt_u")}*'
                            f'(((({fy("e")}-{fy("s")}+1)+({MI(d)}-{fy("s")}+1)-ABS(({fy("e")}-{fy("s")}+1)-({MI(d)}-{fy("s")}+1)))/2'
                            f'+ABS((({fy("e")}-{fy("s")}+1)+({MI(d)}-{fy("s")}+1)-ABS(({fy("e")}-{fy("s")}+1)-({MI(d)}-{fy("s")}+1)))/2))/2)))')
    hv('prep', '费用登记：已登记没摊完的费用（负＝预提）', lambda u, d: fyp(u, d, 2))
    hv('defer', '费用登记：已登记没摊完的收入（负＝应收）', lambda u, d: fyp(u, d, 1))
    held = lambda d: a('held' + d)
    cum = lambda d: a('cum' + d)
    hv('fa_cost', '固定资产原值', lambda u, d: f'SUMIFS({a("cost")},{a("kind")},1,{a("st")},{u},{held(d)},1)')
    hv('fa_acc', '累计折旧', lambda u, d: f'SUMIFS({cum(d)},{a("kind")},1,{a("st")},{u},{held(d)},1)')
    hv('tx_net', '长期待摊（没摊完的）', lambda u, d: f'SUMIFS({a("cost")},{a("kind")},2,{a("st")},{u},{held(d)},1)-SUMIFS({cum(d)},{a("kind")},2,{a("st")},{u},{held(d)},1)')
    hv('clear', '开账后买的资产：原值－已付（正＝应付，负＝预付）', lambda u, d: hq(u, f'SUM({a("new" + d)})+{zs(TC["资产购置"], d)}'))
    hv('dispr', '资产处置款没收完的（负＝多收了）', lambda u, d: hq(u, f'SUM({a("disp" + d)})-{zs(TC["资产处置"], d)}'))
    hv('loan', '借款（期初＋借入－还款）', lambda u, d: hq(u, f'N({r.qc_all("短期借款")})+{zs(TC["借入"], d)}+{zs(TC["还款"], d)}'))
    hv('sv', '会员储值、购物卡余额（期初＋充值＋售卡－用掉的）',
       lambda u, d: hq(u, f'N({r.qc_all("会员储值余额")})+N({r.qc_all("购物卡券余额")})+SUMIFS({sk("topup")},{sk("use")},1,{ymc(sk("ym"), X(d))})'
                          f'+{zs(TC["预收款"], d)}-SUMIFS({zf("amt")},{zf("use")},1,{zf("mode")},2,{ymc(zf("ym"), X(d))})'))
    hv('wage', '应付职工薪酬（期初＋工资表实发－发工资）',
       lambda u, d: hq(u, f'N({r.qc_all("应付职工薪酬")})+SUMIFS({gz("net_u")},{ymc(gz("ym"), X(d))})+{zs(TC["发工资"], d)}'))
    hv('wh', '代扣代缴（期初＋工资表代扣和公司社保公积金－已缴）',
       lambda u, d: hq(u, f'N({r.qc_all("代扣社保个税")})+SUMIFS({gz("wh")},{ymc(gz("ym"), X(d))})+{zs(TC["缴社保个税"], d)}'))
    hv('cap', '实收资本（期初＋股东投入）', lambda u, d: hq(u, f'N({r.qc_all("实收资本")})+{zs(TC["股东投入"], d)}'))
    hv('div', '分红／股东取款（累计）', lambda u, d: hq(u, f'-{zs(TC["分红"], d)}'))
    hv('dc', '待查（类别不对、对方账户不对、往来单位没选）',
       lambda u, d: hq(u, f'-({zs(DC, d)}+{zs(TC["内部转账"], d, "," + zj("peer_i") + ",0")}'
                          + ''.join(f'+{zs(TC[t_], d, "," + zj("party_i") + ",0")}' for t_ in ('付款', '收款', '往来')) + ')'))
    hv('re_open', '未分配利润：开账倒算', lambda u, d: f'N({r.at(QC, "$" + qc_col(u) + "$" + str(QC_RE))})')
    hv('re_prev', '　　以前年度利润（开账到上年末）', lambda u, d: md_ref('profit', u, 'P'))
    hv('re_year', '　　本年利润（1～首页月份）', lambda u, d: md_ref('profit', u, 'Y') if d == 'M' else '0')
    hv('re', '未分配利润', lambda u, d: f'{hx("re_open", u, d)}+{hx("re_prev", u, d)}+{hx("re_year", u, d)}-{hx("div", u, d)}')
    # the statement lines (except 内部往来) as sums of the calculation rows
    pos = lambda k: f'MAX(0,{k})'
    neg = lambda k: f'MAX(0,-{k})'
    LINES = [
        ('sec', '资产'),
        ('cash', '货币资金', lambda u, d: hx('cash', u, d)),
        ('pend', '待到账营业款', lambda u, d: hx('pend', u, d)),
        ('ar', '应收账款', lambda u, d: hx('ar_pos', u, d)),
        ('pre', '预付账款', lambda u, d: hx('ap_neg', u, d)),
        ('or', '其他应收款', lambda u, d: f'{hx("ot_pos", u, d)}+{hx("df_pos", u, d)}+{pos(hx("dispr", u, d))}+{pos(hx("dc", u, d))}+{neg(hx("defer", u, d))}'),
        ('or_dc', '　其中：待查（请处理）', lambda u, d: pos(hx('dc', u, d)), 'info'),
        ('inv', '存货（库存商品）', lambda u, d: hx('inv', u, d)),
        ('prep', '待摊费用', lambda u, d: pos(hx('prep', u, d))),
        ('ic_a', '内部往来：应收总部／门店', None, 'ica'),
        ('ca', '流动资产合计', ['cash', 'pend', 'ar', 'pre', 'or', 'inv', 'prep', 'ic_a'], 'total'),
        ('fa_cost', '固定资产原值', lambda u, d: hx('fa_cost', u, d)),
        ('fa_acc', '减：累计折旧', lambda u, d: hx('fa_acc', u, d)),
        ('fa_net', '固定资产净值', ['fa_cost', '-fa_acc'], 'total'),
        ('tx', '长期待摊费用', lambda u, d: hx('tx_net', u, d)),
        ('fa_pre', '预付设备款', lambda u, d: neg(hx('clear', u, d))),
        ('nca', '非流动资产合计', ['fa_net', 'tx', 'fa_pre'], 'total'),
        ('assets', '资产总计', ['ca', 'nca'], 'total'),
        ('sec', '负债和所有者权益'),
        ('loan', '短期借款', lambda u, d: hx('loan', u, d)),
        ('ap', '应付账款', lambda u, d: hx('ap_pos', u, d)),
        ('adv', '预收账款（含会员储值、购物卡）', lambda u, d: f'{hx("ar_neg", u, d)}+{hx("sv", u, d)}+{pos(hx("defer", u, d))}'),
        ('wage', '应付职工薪酬', lambda u, d: hx('wage', u, d)),
        ('op', '其他应付款（含代扣代缴）', lambda u, d: f'{hx("ot_neg", u, d)}+{hx("df_neg", u, d)}+{hx("wh", u, d)}+{neg(hx("dispr", u, d))}'
                                                f'+{neg(hx("dc", u, d))}+{neg(hx("prep", u, d))}'),
        ('op_dc', '　其中：待查（请处理）', lambda u, d: neg(hx('dc', u, d)), 'info'),
        ('fa_ap', '应付设备款', lambda u, d: pos(hx('clear', u, d))),
        ('ic_l', '内部往来：应付总部／门店', None, 'icl'),
        ('liab', '负债合计', ['loan', 'ap', 'adv', 'wage', 'op', 'fa_ap', 'ic_l'], 'total'),
        ('cap', '实收资本', lambda u, d: hx('cap', u, d)),
        ('re', '未分配利润', lambda u, d: hx('re', u, d)),
        ('eq', '所有者权益合计', ['cap', 're'], 'total'),
        ('le', '负债和所有者权益总计', ['liab', 'eq'], 'total'),
    ]
    # 内部往来 (what a unit owes 总部/门店; stores: balancing figure, 总部: minus the stores')
    ex_a = ['cash', 'pend', 'ar', 'pre', 'or', 'inv', 'prep', 'fa_cost', '-fa_acc', 'tx', 'fa_pre']
    ex_l = ['loan', 'ap', 'adv', 'wage', 'op', 'fa_ap', 'cap', 're']
    fns = {it[0]: it[2] for it in LINES if it[0] != 'sec' and callable(it[2])}

    def ex(u, d, keys):
        return '+'.join((f'-({fns[k[1:]](u, d)})' if k.startswith('-') else f'({fns[k](u, d)})') for k in keys).replace('+-', '-')
    hv('ic_own', '内部往来：这家欠总部（门店＝资产－负债－权益，倒算）',
       lambda u, d: (f'({ex(u, d, ex_a)})-({ex(u, d, ex_l)})' if u <= N_ST else '0'))
    for d in ('M', 'A'):
        helper(ws, H['ic_own'], hcol(d, HQ), '=-(' + '+'.join(hx('ic_own', u, d) for u in range(1, N_ST + 1)) + ')', MONEY)
    out = {}
    r0 = 3
    for d, lab in (('M', '="期末（"&TEXT(月末,"yyyy-mm-dd")&"）"'), ('A', '="年初（"&选年&"年初；开账那年＝开账时）"')):
        ws.cell(r0, 1, lab).font = F_SECTION
        head(ws, r0 + 1, 'A', '项目')
        unit_heads(ws, r0 + 1, UC0)
        rows = {}
        rr = r0 + 2
        for it in LINES:
            if it[0] == 'sec':
                ws.cell(rr, 1, it[1]).font = F_SECTION
                rr += 1
                continue
            rows[it[0]] = rr
            rr += 1
        for it in LINES:
            if it[0] == 'sec':
                continue
            key, label, spec = it[0], it[1], it[2]
            kind = it[3] if len(it) > 3 else 'auto'
            rr = rows[key]
            pf = total if kind == 'total' else auto
            if kind == 'info':
                c = plain(ws, rr, 'A', label)
                c.font = F_NOTE
            else:
                pf(ws, rr, 'A', label)
            for u in UNITS + [HQ + 1]:
                cl = ucol(UC0, u)
                if kind in ('ica', 'icl'):
                    if u <= HQ:
                        f = f'=MAX(0,{"-" if kind == "ica" else ""}{hx("ic_own", u, d)})'
                    else:
                        net = '+'.join(hx('ic_own', x, d) for x in UNITS)
                        f = f'=MAX(0,{"-" if kind == "ica" else ""}({net}))'
                elif callable(spec):
                    f = '=' + spec(u, d) if u <= HQ else f'=SUM({ucol(UC0, 1)}{rr}:{ucol(UC0, HQ)}{rr})'
                else:
                    f = '=' + '+'.join((f'-{cl}{rows[x[1:]]}' if x.startswith('-') else f'{cl}{rows[x]}') for x in spec).replace('+-', '-')
                pf(ws, rr, cl, f, MONEY)
                if kind == 'info':
                    ws[f'{cl}{rr}'].font = F_NOTE
        ck = max(rows.values()) + 1
        plain(ws, ck, 'A', '核对：资产－负债－权益（应为 0）')
        for u in UNITS + [HQ + 1]:
            cl = ucol(UC0, u)
            auto(ws, ck, cl, f'=ROUND({cl}{rows["assets"]}-{cl}{rows["le"]},2)', MONEY)
        cf_bad(ws, f'{ucol(UC0, 1)}{ck}:{TOTC}{ck}', f'ABS({ucol(UC0, 1)}{ck})>=0.01')
        cf_blank_unit(ws, f'{ucol(UC0, 1)}{r0 + 2}:{ucol(UC0, N_ST)}{ck}', f'{ucol(UC0, 1)}${r0 + 1}')
        out[d] = dict(rows, check=ck)
        r0 = ck + 3
    for d in ('M', 'A'):
        for u in UNITS:
            ws.column_dimensions[hcol(d, u)].hidden = True
    ws.column_dimensions['Q'].hidden = True
    ROWS['bs'] = out
    ROWS['bs_h'] = H
    setup_print(ws, area=f'A1:{TOTC}{out["A"]["check"]}')


# ===================================================================================== 销售分析
def _xs(ws, r):
    sk, fl = r.sk, r.fl
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 销售分析（各店对比；首页选的门店：每天、支付方式、商品分类）', 'N')
    note(ws, '来自银豹导入：营业收入＝销售汇总的实收；单数、客单价＝营业收入÷单数；毛利率＝利润表的营业毛利÷营业收入；坪效＝本月营业收入÷营业面积（基础资料填面积）。'
             '每天的表、支付方式、分类看首页选的门店（合计＝全部门店）。支付方式来自支付方式表（没导入的都在「未分渠道」）；分类来自分类销售表。', 'N', height=48)
    widths(ws, {'A': 14, 'B': 14, 'C': 14, 'D': 12, 'E': 14, 'F': 14, 'G': 12, 'H': 14, 'I': 14, 'J': 14, 'K': 10, 'L': 14, 'M': 11, 'N': 10})
    ws.freeze_panes = 'B5'
    ws.cell(3, 1, '="各店对比："&月份名').font = F_SECTION
    heads(ws, 4, 'A', ['门店', '本月营业收入', '单数', '客单价', '毛利率', '营业面积', '坪效（元/㎡）', '上月营业收入', '环比', '去年同月', '同比', '本年营业收入',
                       '本年单数', '本年毛利率'], height=30)
    lr = None
    rev = lambda U, ym_: f'SUMIFS({sk("rev")},{sk("use")},1,{sk("st")},{U},{sk("ym")},{ym_})'
    for u in range(1, N_ST + 2):
        rr = 4 + u
        if u <= N_ST:
            plain(ws, rr, 'A', f'=IF({uname(u)}="","（空）",{uname(u)})')
            U = str(u)
            m = lambda key, p: md_ref(key, u, p)
            area = f'N({r.at(JC, "$" + STc["area"] + "$" + str(ST0 + u - 1))})'
        else:
            total(ws, rr, 'A', '门店合计')
            U = '">0"'
            m = lambda key, p: '(' + '+'.join(md_ref(key, x, p) for x in range(1, N_ST + 1)) + ')'
            area = f'SUM({r.c(JC, STc["area"], ST0, ST1)})'
        pf = total if u > N_ST else auto
        pf(ws, rr, 'B', f'={m("pos", "M")}', MONEY)
        pf(ws, rr, 'C', f'={m("cnt", "M")}', NUM_FMT)
        pf(ws, rr, 'D', f'=IF(N(C{rr})=0,"",B{rr}/C{rr})', MONEY)
        pf(ws, rr, 'E', f'=IF(N({m("rev", "M")})=0,"",{m("gross", "M")}/{m("rev", "M")})', PCT)
        pf(ws, rr, 'F', f'={area}', '#,##0.##')
        pf(ws, rr, 'G', f'=IF(N(F{rr})=0,"",B{rr}/F{rr})', MONEY)
        pf(ws, rr, 'H', f'={rev(U, "上月")}', MONEY)
        pf(ws, rr, 'I', f'=IF(N(H{rr})=0,"",B{rr}/H{rr}-1)', PCT)
        pf(ws, rr, 'J', f'={rev(U, "去年同月")}', MONEY)
        pf(ws, rr, 'K', f'=IF(N(J{rr})=0,"",B{rr}/J{rr}-1)', PCT)
        pf(ws, rr, 'L', f'={m("pos", "Y")}', MONEY)
        pf(ws, rr, 'M', f'={m("cnt", "Y")}', NUM_FMT)
        pf(ws, rr, 'N', f'=IF(N({m("rev", "Y")})=0,"",{m("gross", "Y")}/{m("rev", "Y")})', PCT)
    ROWS['xs_store0'] = 5
    # 每天
    r1 = 5 + N_ST + 2
    ws.cell(r1, 1, '="每天："&选店&"　"&月份名').font = F_SECTION
    heads(ws, r1 + 1, 'A', ['日期', '星期', '销售额', '优惠', '退货', '营业收入', '单数', '客单价', '银豹成本', '毛利', '毛利率'])
    for d in range(1, 32):
        rr = r1 + 1 + d
        dt = f'$A{rr}'
        plain(ws, rr, 'A', f'=IF(DAY(月末)<{d},"",月初+{d - 1})', 'mm-dd')
        plain(ws, rr, 'B', f'=IF({dt}="","",CHOOSE(WEEKDAY({dt},2),"一","二","三","四","五","六","日"))')
        for c_, k in (('C', 'sales'), ('D', 'disc'), ('E', 'ret'), ('F', 'rev'), ('G', 'cnt'), ('I', 'cost')):
            plain(ws, rr, c_, f'=IF({dt}="","",SUMIFS({sk(k)},{sk("use")},1,{sk("st")},选店crit,{sk("date")},{dt}))', NUM_FMT if k == 'cnt' else MONEY)
        plain(ws, rr, 'H', f'=IF(N(G{rr})=0,"",F{rr}/G{rr})', MONEY)
        plain(ws, rr, 'J', f'=IF({dt}="","",F{rr}-I{rr})', MONEY)
        plain(ws, rr, 'K', f'=IF(N(F{rr})=0,"",J{rr}/F{rr})', PCT)
    rt = r1 + 33
    total(ws, rt, 'A', '本月')
    total(ws, rt, 'B')
    for c_ in 'CDEFGIJ':
        total(ws, rt, c_, f'=SUM({c_}{r1 + 2}:{c_}{rt - 1})', NUM_FMT if c_ == 'G' else MONEY)
    total(ws, rt, 'H', f'=IF(N(G{rt})=0,"",F{rt}/G{rt})', MONEY)
    total(ws, rt, 'K', f'=IF(N(F{rt})=0,"",J{rt}/F{rt})', PCT)
    ROWS['xs_day0'] = r1 + 2
    ROWS['xs_day_total'] = rt
    # 支付方式
    r2 = rt + 2
    ws.cell(r2, 1, '="支付方式（收银渠道）："&选店').font = F_SECTION
    heads(ws, r2 + 1, 'A', ['渠道', '处理方式', '本月金额', '占比', '本年金额', '占比'])
    modes = '"到账","冲预收","记费用","记应收"'
    for j in range(1, N_QD + 1):
        rr = r2 + 1 + j
        plain(ws, rr, 'A', f'=INDEX(qd_name,{j})')
        plain(ws, rr, 'B', f'=IFERROR(CHOOSE(INDEX(qd_mode,{j}),{modes}),"")')

        def pick(slot_fn):
            parts = [slot_fn(k) for k in range(1, N_ST + 1)]
            return f'IF(选店序=0,{slot_fn(0)},IF(选店序>{N_ST},0,CHOOSE(选店序,{",".join(parts)})))'
        mo = lambda k: f'INDEX({qd_crng("Pm") if k == 0 else qd_rng(k, "Pm")},{j})'
        yr = lambda k: (f'(INDEX({qd_crng("PB")},{j})+INDEX({qd_crng("Pm")},{j})-INDEX({qd_crng("PA")},{j}))' if k == 0 else
                        f'(INDEX({qd_rng(k, "PB")},{j})+INDEX({qd_rng(k, "Pm")},{j})-INDEX({qd_rng(k, "PA")},{j}))')
        auto(ws, rr, 'C', '=' + pick(mo), MONEY)
        auto(ws, rr, 'E', '=' + pick(yr), MONEY)
    t2 = r2 + 2 + N_QD
    total(ws, t2, 'A', '合计')
    total(ws, t2, 'B')
    for c_ in 'CE':
        total(ws, t2, c_, f'=SUM({c_}{r2 + 2}:{c_}{t2 - 1})', MONEY)
    for j in range(1, N_QD + 1):
        rr = r2 + 1 + j
        auto(ws, rr, 'D', f'=IF(N($C${t2})=0,"",C{rr}/$C${t2})', PCT)
        auto(ws, rr, 'F', f'=IF(N($E${t2})=0,"",E{rr}/$E${t2})', PCT)
    ROWS['xs_ch0'] = r2 + 2
    ROWS['xs_ch_total'] = t2
    # 分类
    r3 = t2 + 2
    ws.cell(r3, 1, '="商品分类（分类销售表）："&选店').font = F_SECTION
    heads(ws, r3 + 1, 'A', ['分类', '本月销售额', '本月成本', '本月毛利', '毛利率', '本年销售额', '本年毛利', '本年毛利率', '本年占比'])
    ROWS['xs_cat0'] = r3 + 2
    for i in range(1, N_SHOW_FL + 1):
        rr = r3 + 1 + i
        helper(ws, rr, 'P', f'=IFERROR(MATCH({i},{fl("ck")},0),"")', INT)
        p_ = f'$P{rr}'
        ci = f'INDEX({fl("cat_i")},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",INDEX({fl("cat")},{p_})&"")')
        sm = lambda k, per: f'SUMIFS({fl(k)},{fl("use")},1,{fl("cat_i")},{ci},{fl("st")},选店crit,{ymc(fl("ym"), per)})'
        plain(ws, rr, 'B', f'=IF({p_}="","",{sm("amt", "M")})', MONEY)
        plain(ws, rr, 'C', f'=IF({p_}="","",{sm("cost", "M")})', MONEY)
        plain(ws, rr, 'D', f'=IF({p_}="","",B{rr}-C{rr})', MONEY)
        plain(ws, rr, 'E', f'=IF(N(B{rr})=0,"",D{rr}/B{rr})', PCT)
        plain(ws, rr, 'F', f'=IF({p_}="","",{sm("amt", "Y")})', MONEY)
        plain(ws, rr, 'G', f'=IF({p_}="","",F{rr}-{sm("cost", "Y")})', MONEY)
        plain(ws, rr, 'H', f'=IF(N(F{rr})=0,"",G{rr}/F{rr})', PCT)
        plain(ws, rr, 'I', f'=IF(N($F${r3 + 2 + N_SHOW_FL})=0,"",IF({p_}="","",F{rr}/$F${r3 + 2 + N_SHOW_FL}))', PCT)
    t3 = r3 + 2 + N_SHOW_FL
    total(ws, t3, 'A', '合计')
    for c_ in 'BCDFG':
        total(ws, t3, c_, f'=SUM({c_}{r3 + 2}:{c_}{t3 - 1})', MONEY)
    total(ws, t3, 'E', f'=IF(N(B{t3})=0,"",D{t3}/B{t3})', PCT)
    total(ws, t3, 'H', f'=IF(N(F{t3})=0,"",G{t3}/F{t3})', PCT)
    ROWS['xs_cat_total'] = t3
    ws.column_dimensions['P'].hidden = True
    setup_print(ws)


NUM_FMT = '#,##0.##;[Red]-#,##0.##;"-"'


# ===================================================================================== 进销存与毛利
HOW = '"月末登记","银豹成本","预估毛利率","进货即成本"'


def _jxc(ws, r):
    ly = r.ly
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 进销存与毛利（自营商品，成本金额）', 'L')
    note(ws, '月初库存＋进货（含退货）＋调入－调出－报损＋库存调整（盘盈、盘亏、漏录、其他）－销售成本＝月末库存。销售成本：月末库存有登记就按登记倒算；没有就用银豹的销售成本；'
             '再没有按门店的预估毛利率（自营销售×(1－毛利率)）；都没有就进货即成本（库存不变）。联营商品不在这里（下面另列）。上面是首页选的门店（合计＝全部门店），'
             '中间是本月各店对比。', 'L', height=60)
    widths(ws, {'A': 10, 'B': 14, 'C': 14, 'D': 12, 'E': 12, 'F': 12, 'G': 12, 'H': 14, 'I': 14, 'J': 11, 'K': 14, 'L': 10})
    ws.freeze_panes = 'B5'
    ws.cell(3, 1, '="门店："&选店&"　　"&选年&"年"').font = F_SECTION
    hd = ['月初库存', '进货', '调入', '调出', '报损', '库存调整', '销售成本', '月末库存', '成本来源', '自营销售', '自营毛利率']
    heads(ws, 4, 'A', ['月份'] + hd, height=30)
    for m in range(1, 13):
        rr = 4 + m
        h = plain(ws, rr, 'A', m)
        h.number_format = MONTH_HDR
        X = f'(选年*12+{m}-1)'
        g = lambda body: f'=IF(OR({m}>选月,{X}<报_开账序,{X}>报_开账序+{WIN - 1}),"",{body})'
        auto(ws, rr, 'B', g(kd_at('start', 'S', X)), MONEY)
        for c_, k in (('C', 'jh'), ('D', 'din'), ('E', 'dout'), ('F', 'loss'), ('G', 'adj'), ('H', 'cogs'), ('I', 'end'), ('K', 'sales')):
            auto(ws, rr, c_, g(kd_at(k, 'S', X)), MONEY)
        auto(ws, rr, 'J', g(f'IF(AND(选店序>=1,选店序<={N_ST}),CHOOSE(MAX(1,{kd_at("how", "S", X)}),{HOW}),IF(选店序=0,"合计","—"))'))
        auto(ws, rr, 'L', f'=IF(N(K{rr})=0,"",(K{rr}-H{rr})/K{rr})', PCT)
    total(ws, 17, 'A', '本年')
    first_m = f'MAX(1,报_开账序-年初序+1)'
    total(ws, 17, 'B', f'=IFERROR(INDEX(B5:B16,{first_m}),"")', MONEY)
    for c_ in 'CDEFGHK':
        total(ws, 17, c_, f'=SUM({c_}5:{c_}16)', MONEY)
    total(ws, 17, 'I', '=IFERROR(INDEX(I5:I16,选月),"")', MONEY)
    total(ws, 17, 'J')
    total(ws, 17, 'L', '=IF(N(K17)=0,"",(K17-H17)/K17)', PCT)
    plain(ws, 18, 'A', '核对：年初＋进货＋调入－调出－报损＋调整－成本－月末（应为 0）')
    ws.merge_cells('A18:H18')
    auto(ws, 18, 'I', '=ROUND(N(B17)+C17+D17-E17-F17+G17-H17-N(I17),2)', MONEY)
    cf_bad(ws, 'I18', 'ABS(I18)>=0.01')
    ROWS['jxc_check'] = 18
    # 各店本月
    r1 = 20
    ws.cell(r1, 1, '="各店本月："&月份名').font = F_SECTION
    heads(ws, r1 + 1, 'A', ['门店'] + hd)
    for u in range(1, N_ST + 2):
        rr = r1 + 1 + u
        pf = total if u > N_ST else auto
        if u <= N_ST:
            plain(ws, rr, 'A', f'=IF({uname(u)}="","（空）",{uname(u)})')
            U = u
        else:
            total(ws, rr, 'A', '门店合计')
            U = '">0"'
        crit = (lambda k: kd_at(k, U, '本月序')) if u <= N_ST else (lambda k: f'SUMIFS({KDc.nm(k)},{KDc.nm("mi")},本月序)')
        gg = lambda body: f'=IF(窗口外=1,"",{body})'
        for c_, k in (('B', 'start'), ('C', 'jh'), ('D', 'din'), ('E', 'dout'), ('F', 'loss'), ('G', 'adj'), ('H', 'cogs'), ('I', 'end'),
                      ('K', 'sales')):
            pf(ws, rr, c_, gg(crit(k)), MONEY)
        pf(ws, rr, 'J', gg(f'CHOOSE(MAX(1,{crit("how")}),{HOW})') if u <= N_ST else '', None)
        pf(ws, rr, 'L', f'=IF(N(K{rr})=0,"",(K{rr}-H{rr})/K{rr})', PCT)
    ROWS['jxc_store0'] = r1 + 2
    # 联营
    r2 = r1 + N_ST + 4
    ws.cell(r2, 1, '="联营专柜（各店）："&月份名').font = F_SECTION
    heads(ws, r2 + 1, 'A', ['门店', '本月联营销售', '本月扣点扣费', '本月返还', '本年联营销售', '本年扣点扣费', '本年返还', '本年联营毛利率'])
    for u in range(1, N_ST + 2):
        rr = r2 + 1 + u
        pf = total if u > N_ST else auto
        if u <= N_ST:
            plain(ws, rr, 'A', f'=IF({uname(u)}="","（空）",{uname(u)})')
            m = lambda key, p, u=u: md_ref(key, u, p)
        else:
            total(ws, rr, 'A', '门店合计')
            m = lambda key, p: '(' + '+'.join(md_ref(key, x, p) for x in range(1, N_ST + 1)) + ')'
        for c_, k, p in (('B', 'ly_sales', 'M'), ('C', 'ly_comm', 'M'), ('D', 'ly_ret', 'M'), ('E', 'ly_sales', 'Y'), ('F', 'ly_comm', 'Y'),
                         ('G', 'ly_ret', 'Y')):
            pf(ws, rr, c_, f'={m(k, p)}', MONEY)
        pf(ws, rr, 'H', f'=IF(N(E{rr})=0,"",(E{rr}-G{rr})/E{rr})', PCT)
    ROWS['jxc_ly0'] = r2 + 2
    setup_print(ws)


# ===================================================================================== 费用分析
FY_KEYS = ['loss', 'count', 'disc', 'wage'] + EXPK + ['exp_x', 'fee', 'cut', 'dep', 'amort', 'opex']


def _fyf(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 费用分析（费用项目 × 门店；总部费用怎么分到各店）', 'O')
    note(ws, '上面：本月、本年每个费用项目在各店、总部的金额（跟门店利润表一样）。下面：总部每个月的利润（分摊以前，负数＝净费用）按销售额或按比例分到各店的金额'
             '（「总部费用分摊」那一行）。要看哪一笔，到录入本资金流水、费用登记按类别、门店筛。', 'O', height=48)
    widths(ws, {'A': 34})
    for u in range(1, HQ + 2):
        ws.column_dimensions[ucol(UC0, u)].width = 14 if u > HQ else 13
    ws.freeze_panes = 'B5'
    out = {}
    r0 = 3
    for p, lab in (('M', '="本月（"&月份名&"）"'), ('Y', '="本年累计（"&选年&"年 1～"&选月&"月）"')):
        ws.cell(r0, 1, lab).font = F_SECTION
        head(ws, r0 + 1, 'A', '费用项目')
        unit_heads(ws, r0 + 1, UC0)

        def put(rr, key, kind, p=p):
            pf = total if kind == 'total' else auto
            for u in UNITS:
                pf(ws, rr, ucol(UC0, u), f'={md_ref(key, u, p)}', MONEY)
            pf(ws, rr, TOTC, f'=SUM({ucol(UC0, 1)}{rr}:{ucol(UC0, HQ)}{rr})', MONEY)
        rows, nxt = pl_block(ws, r0 + 2, put, keys=FY_KEYS)
        cf_blank_unit(ws, f'{ucol(UC0, 1)}{r0 + 2}:{ucol(UC0, N_ST)}{nxt - 1}', f'{ucol(UC0, 1)}${r0 + 1}')
        out[p] = rows
        r0 = nxt + 2
    ROWS['fyf'] = out
    # 总部费用分摊
    ws.cell(r0, 1, '="总部费用分摊（"&选年&"年，按月）"').font = F_SECTION
    head(ws, r0 + 1, 'A', '月份')
    for u in range(1, N_ST + 1):
        head(ws, r0 + 1, ucol(UC0, u), f'=IF({uname(u)}="","（空）",{uname(u)})')
    head(ws, r0 + 1, ucol(UC0, HQ), '总部利润\n（分摊前）')
    head(ws, r0 + 1, TOTC, '分摊方式')
    ws.row_dimensions[r0 + 1].height = 30
    C = FTc.nm
    for m in range(1, 13):
        rr = r0 + 1 + m
        h = plain(ws, rr, 'A', m)
        h.number_format = MONTH_HDR
        X = f'(选年*12+{m}-1)'
        g = lambda body: f'=IF({m}>选月,"",{body})'
        for u in range(1, N_ST + 1):
            auto(ws, rr, ucol(UC0, u), g(f'SUMIFS({C(f"a{u}")},{C("mi")},{X})'), MONEY)
        auto(ws, rr, ucol(UC0, HQ), g(f'SUMIFS({C("hqpa")},{C("mi")},{X})'), MONEY)
        auto(ws, rr, TOTC, g(f'IF(COUNTIFS({C("mi")},{X})=0,"开账以前／以后",IF(AND(报_按销售额=1,SUMIFS({C("RS")},{C("mi")},{X})<>0),"按销售额",'
                             f'IF(SUMIFS({C("rS")},{C("mi")},{X})>0,"按比例","没分（总部自己留着）")))'))
    t = r0 + 14
    total(ws, t, 'A', '本年')
    for u in range(1, HQ + 1):
        total(ws, t, ucol(UC0, u), f'=SUM({ucol(UC0, u)}{r0 + 2}:{ucol(UC0, u)}{t - 1})', MONEY)
    total(ws, t, TOTC)
    ROWS['fyf_alloc0'] = r0 + 2
    setup_print(ws)


# ===================================================================================== 工资汇总
def _gzh(ws, r):
    gz, zj = r.gz, r.zj
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} 工资汇总（各店、总部每个月的人工成本、人数；首页门店本月的工资明细）', 'O')
    note(ws, '人工成本＝应发工资＋公司社保公积金（按工资月份记到门店利润表）。人数＝工资表这个月有效的行数。下面：首页选的门店本月工资合计、全公司欠员工的工资和代扣代缴、'
             '本月工资明细。总部员工的人工成本在总部栏（再按总部费用分摊到各店）。', 'O', height=48)
    widths(ws, {'A': 24, 'N': 2, 'O': 14})
    for m in range(1, 13):
        ws.column_dimensions[CL(1 + m)].width = 12
    ws.freeze_panes = 'B5'
    out = {}
    r0 = 3
    for key, lab, fmt in (('cost', '人工成本', MONEY), ('n', '人数', INT)):
        ws.cell(r0, 1, f'="{lab}（"&选年&"年）"').font = F_SECTION
        head(ws, r0 + 1, 'A', '门店')
        months_head(ws, r0 + 1, 'B')
        head(ws, r0 + 1, 'O', '本年' if key == 'cost' else '本月')
        for u in UNITS + [HQ + 1]:
            rr = r0 + 1 + u
            pf = total if u > HQ else auto
            if u <= HQ:
                plain(ws, rr, 'A', f'=IF({uname(u)}="","（空）",{uname(u)})' if u <= N_ST else PUB)
            else:
                total(ws, rr, 'A', TOT)
            for m in range(1, 13):
                cl = CL(1 + m)
                if u > HQ:
                    pf(ws, rr, cl, f'=IF({m}>选月,"",SUM({cl}{r0 + 2}:{cl}{rr - 1}))', fmt)
                elif key == 'cost':
                    pf(ws, rr, cl, f'=IF({m}>选月,"",SUMIFS({gz("cost")},{gz("st")},{u},{gz("ym")},选年*100+{m}))', fmt)
                else:
                    pf(ws, rr, cl, f'=IF({m}>选月,"",COUNTIFS({gz("ok")},1,{gz("st")},{u},{gz("ym")},选年*100+{m}))', fmt)
            pf(ws, rr, 'O', f'=SUM(B{rr}:M{rr})' if key == 'cost' else f'=INDEX(B{rr}:M{rr},选月)', fmt)
        out[key] = r0 + 2
        r0 = r0 + HQ + 4
    ROWS['gzh'] = out
    # 首页门店本月
    ws.cell(r0, 1, '="本月工资合计："&选店&"　"&月份名').font = F_SECTION
    labels = [('人数', f'COUNTIFS({gz("ok")},1,{gz("st")},选店crit,{gz("ym")},本月)', INT)]
    sm = lambda k: f'SUMIFS({gz(k)},{gz("ok")},1,{gz("st")},选店crit,{gz("ym")},本月)'
    labels += [('应发工资', sm('gross'), MONEY), ('个人社保公积金', f'{sm("soc_p")}+{sm("fund_p")}', MONEY), ('个税', sm('tax'), MONEY),
               ('实发工资', sm('net'), MONEY), ('公司社保公积金', f'{sm("soc_c")}+{sm("fund_c")}', MONEY), ('人工成本', sm('cost'), MONEY)]
    for i, (lab, f, fmt) in enumerate(labels):
        plain(ws, r0 + 1, CL(1 + i), lab)
        auto(ws, r0 + 2, CL(1 + i), '=' + f, fmt)
    ROWS['gzh_month'] = r0 + 2
    r1 = r0 + 4
    ws.cell(r1, 1, '全公司：欠员工的工资、代扣代缴').font = F_SECTION
    heads(ws, r1 + 1, 'A', ['', '月初', '本月计提', '本月支付', '月末'])
    for i, (lab, item, gzk, ct) in enumerate((('应付工资（实发）', '应付职工薪酬', 'net_u', TC['发工资']),
                                             ('代扣代缴（社保公积金个税）', '代扣社保个税', 'wh', TC['缴社保个税']))):
        rr = r1 + 2 + i
        plain(ws, rr, 'A', lab)
        at = lambda X: f'N({r.qc_all(item)})+SUMIFS({gz(gzk)},{ymc(gz("ym"), X)})+SUMIFS({zj("net")},{zj("ct")},{ct},{ymc(zj("ym"), X)})'
        auto(ws, rr, 'B', '=' + at('B'), MONEY)
        auto(ws, rr, 'C', f'=SUMIFS({gz(gzk)},{ymc(gz("ym"), "M")})', MONEY)
        auto(ws, rr, 'D', f'=-SUMIFS({zj("net")},{zj("ct")},{ct},{ymc(zj("ym"), "M")})', MONEY)
        auto(ws, rr, 'E', f'=B{rr}+C{rr}-D{rr}', MONEY)
    ROWS['gzh_liab'] = r1 + 2
    # 明细
    r2 = r1 + 5
    ws.cell(r2, 1, '="本月工资明细："&选店&"　"&月份名').font = F_SECTION
    heads(ws, r2 + 1, 'A', ['序号', '姓名', '门店', '实际出勤', '应发工资', '个人社保公积金', '个税', '实发工资', '公司社保公积金', '人工成本'])
    ROWS['gzh_list0'] = r2 + 2
    for i in range(1, N_SHOW_GZ + 1):
        rr = r2 + 1 + i
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({i},cd_gz,0),"")', INT)
        p_ = f'$Q{rr}'
        ix = lambda k: f'INDEX({gz(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        plain(ws, rr, 'B', f'=IF({p_}="","",{ix("emp")}&"")')
        plain(ws, rr, 'C', f'=IF({p_}="","",INDEX(单位名,{ix("st")}))')
        plain(ws, rr, 'D', f'=IF({p_}="","",N({ix("act")}))', NUM_FMT)
        plain(ws, rr, 'E', f'=IF({p_}="","",N({ix("gross")}))', MONEY)
        plain(ws, rr, 'F', f'=IF({p_}="","",N({ix("soc_p")})+N({ix("fund_p")}))', MONEY)
        plain(ws, rr, 'G', f'=IF({p_}="","",N({ix("tax")}))', MONEY)
        plain(ws, rr, 'H', f'=IF({p_}="","",N({ix("net")}))', MONEY)
        plain(ws, rr, 'I', f'=IF({p_}="","",N({ix("soc_c")})+N({ix("fund_c")}))', MONEY)
        plain(ws, rr, 'J', f'=IF({p_}="","",N({ix("cost")}))', MONEY)
    ws.column_dimensions['Q'].hidden = True
    setup_print(ws)


# ===================================================================================== 收银到账核对
def _qdv(ws, r):
    sk, zj = r.sk, r.zj
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 收银到账核对（每个收银渠道：应到账、已到账、未到账；首页选的门店）', 'O')
    note(ws, '应到账＝支付方式表按渠道的收银（处理方式是「到账」的；未分渠道＝营业收入＋会员充值－支付方式合计）；已到账＝资金流水「收银到账」的实收＋手续费；'
             '月末未到账＝还在路上的（月末一般是最后一两天的）。到账那笔门店选了总部（几家店一起到的），按各店这个渠道还没到账的收银比例分。'
             '未到账跟预计手续费差不多＝手续费没记；差很多＝漏记到账或渠道选错。选「总部」看的是总部收到、分不到门店的部分。'
             '开账时还没到的营业款（期初余额）到账时按实际的渠道记：那个渠道会多出来（负数），跟「开账时待到账」那一行抵掉，看合计。', 'O', height=72)
    widths(ws, {'A': 11, 'B': 9, 'C': 8, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 11})
    ws.freeze_panes = 'A5'
    ws.cell(3, 1, '="门店："&选店&"　　"&月份名').font = F_SECTION
    heads(ws, 4, 'A', ['渠道', '处理方式', '费率', '月初未到账', '本月收银\n（这个渠道）', '本月应到账', '本月已到账\n（含手续费）', '月末未到账', '预计手续费'],
          height=36)
    modes = '"到账","冲预收","记费用","记应收"'

    def sel(fn_store, fn_co, fn_hq):
        parts = [fn_store(k) for k in range(1, N_ST + 1)]
        return f'IF(选店序=0,{fn_co},IF(选店序={HQ},{fn_hq},CHOOSE(MAX(1,选店序),{",".join(parts)})))'
    for j in range(1, N_QD + 1):
        rr = 4 + j
        to = f'(INDEX(qd_mode,{j})=1)'
        plain(ws, rr, 'A', f'=INDEX(qd_name,{j})')
        plain(ws, rr, 'B', f'=IFERROR(CHOOSE(INDEX(qd_mode,{j}),{modes}),"")')
        plain(ws, rr, 'C', f'=INDEX(qd_rate,{j})', '0.00%')
        ix = lambda rng_: f'INDEX({rng_},{j})'
        auto(ws, rr, 'D', '=' + sel(lambda k: ix(qd_rng(k, 'NB')), ix(qd_crng('CB')), ix(qd_crng('HB'))), MONEY)
        auto(ws, rr, 'E', '=' + sel(lambda k: ix(qd_rng(k, 'Pm')), ix(qd_crng('Pm')), '0'), MONEY)
        auto(ws, rr, 'F', f'={to}*E{rr}', MONEY)
        auto(ws, rr, 'H', '=' + sel(lambda k: ix(qd_rng(k, 'NM')), ix(qd_crng('CM')), ix(qd_crng('HM'))), MONEY)
        auto(ws, rr, 'G', f'=D{rr}+F{rr}-H{rr}', MONEY)
        auto(ws, rr, 'I', f'=F{rr}*C{rr}', MONEY)
    ro = 5 + N_QD
    plain(ws, ro, 'A', '开账时待到账（期初余额，不分渠道）')
    ws.merge_cells(f'A{ro}:C{ro}')
    qo = lambda u: f'N({r.qc("待到账营业款", u)})'
    allq = '+'.join(qo(u) for u in UNITS)
    auto(ws, ro, 'D', f'=IF(选店序=0,{allq},CHOOSE(MAX(1,选店序),{",".join(qo(u) for u in UNITS)}))', MONEY)
    for c_ in 'EFGI':
        auto(ws, ro, c_, 0, MONEY)
    auto(ws, ro, 'H', f'=D{ro}', MONEY)
    t = ro + 1
    total(ws, t, 'A', '合计'); total(ws, t, 'B'); total(ws, t, 'C')
    for c_ in 'DEFGHI':
        total(ws, t, c_, f'=SUM({c_}5:{c_}{ro})', MONEY)
    ROWS['qdv_first'] = 5
    ROWS['qdv_total'] = t
    # 各店月末未到账（到账渠道）
    r1 = t + 2
    ws.cell(r1, 1, '各店月末未到账（按渠道）').font = F_SECTION
    head(ws, r1 + 1, 'A', '门店')
    for j in range(1, N_QD + 1):
        head(ws, r1 + 1, CL(1 + j), f'=INDEX(qd_name,{j})')
    head(ws, r1 + 1, CL(2 + N_QD), '开账时')
    head(ws, r1 + 1, CL(3 + N_QD), '合计')
    for u in UNITS + [HQ + 1]:
        rr = r1 + 1 + u
        pf = total if u > HQ else auto
        if u <= HQ:
            plain(ws, rr, 'A', f'=IF({uname(u)}="","（空）",{uname(u)})' if u <= N_ST else PUB)
        else:
            total(ws, rr, 'A', TOT)
        for j in range(1, N_QD + 1):
            cl = CL(1 + j)
            if u <= N_ST:
                f = f'=INDEX({qd_rng(u, "NM")},{j})'
            elif u == HQ:
                f = f'=INDEX({qd_crng("HM")},{j})'
            else:
                f = f'=SUM({cl}{r1 + 2}:{cl}{rr - 1})'
            pf(ws, rr, cl, f, MONEY)
        cl = CL(2 + N_QD)
        pf(ws, rr, cl, f'={qo(u)}' if u <= HQ else f'=SUM({cl}{r1 + 2}:{cl}{rr - 1})', MONEY)
        pf(ws, rr, CL(3 + N_QD), f'=SUM(B{rr}:{cl}{rr})', MONEY)
    for j in range(N_QD + 2):
        ws.column_dimensions[CL(2 + j)].width = max(ws.column_dimensions[CL(2 + j)].width or 0, 11)
    ROWS['qdv_store0'] = r1 + 2
    ROWS['qdv_store_total'] = r1 + 2 + HQ
    # 每天
    r2 = r1 + HQ + 4
    ws.cell(r2, 1, '="本月每天：营业收入、收银到账（含手续费）　门店："&选店').font = F_SECTION
    heads(ws, r2 + 1, 'A', ['日期', '营业收入', '会员充值', '收银到账', '其中手续费'])
    for d in range(1, 32):
        rr = r2 + 1 + d
        dt = f'$A{rr}'
        plain(ws, rr, 'A', f'=IF(DAY(月末)<{d},"",月初+{d - 1})', 'mm-dd')
        plain(ws, rr, 'B', f'=IF({dt}="","",SUMIFS({sk("rev")},{sk("use")},1,{sk("st")},选店crit,{sk("date")},{dt}))', MONEY)
        plain(ws, rr, 'C', f'=IF({dt}="","",SUMIFS({sk("topup")},{sk("use")},1,{sk("st")},选店crit,{sk("date")},{dt}))', MONEY)
        plain(ws, rr, 'D', f'=IF({dt}="","",SUMIFS({zj("gr")},{zj("st")},选店crit,{zj("date")},{dt}))', MONEY)
        plain(ws, rr, 'E', f'=IF({dt}="","",SUMIFS({zj("fee_n")},{zj("st")},选店crit,{zj("date")},{dt}))', MONEY)
    ROWS['qdv_day0'] = r2 + 2
    setup_print(ws)


# ===================================================================================== 应付供应商
def _yf(ws, r):
    zj = r.zj
    w = WDc.nm
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 应付供应商（及应收、其他往来；全公司；本年＝1 月到首页月份）', 'N')
    note(ws, '应付＝期初应付＋进货单（购销）＋漏录进货＋联营结算返还＋费用登记（欠的费用）－供应商对账扣款－付款；应收＝期初应收＋费用登记的收入＋收银赊账－收款；'
             '其他往来＝押金、借支、质保金等（正＝对方欠我们）。逾期＝期末应付减掉账期（往来单位填的天数）以内新增的，还剩的就是过了账期没付的。'
             '期末为负：应付为负＝预付，应收为负＝预收。只列有余额或本年有发生的单位。', 'N', height=60)
    widths(ws, {'A': 5, 'B': 26, 'C': 7, 'D': 8, 'E': 14, 'F': 14, 'G': 13, 'H': 13, 'I': 13, 'J': 14, 'K': 14, 'L': 13, 'M': 13, 'N': 13})
    ws.freeze_panes = 'C6'
    ws.cell(3, 1, '="全公司　　"&选年&"年1～"&选月&"月"').font = F_SECTION
    heads(ws, 4, 'A', ['序号', '单位', '类型', '经营方式', '应付年初', '本年进货\n（含漏录）', '联营返还', '费用登记', '本年扣款', '本年付款', '应付期末',
                       '其中逾期', '应收期末', '其他往来期末'], height=36)
    cols = [('E', 'apA'), ('F', 'jh_y'), ('G', 'ly_y'), ('H', 'fy_y'), ('I', 'ded_y'), ('J', 'pay_y'), ('K', 'apM'), ('L', 'overdue'),
            ('M', 'arM'), ('N', 'otM')]
    total(ws, 5, 'A', ''); total(ws, 5, 'B', '合计（往来单位表里的）'); total(ws, 5, 'C'); total(ws, 5, 'D')
    for c_, k in cols:
        total(ws, 5, c_, f'=SUM({w(k)})', MONEY)
    plain(ws, 6, 'B', '往来单位没选或不在表里（待查，期末）')
    p0 = lambda ct: f'SUMIFS({zj("net")},{zj("ct")},{ct},{zj("party_i")},0,{ymc(zj("ym"), "E")})'
    auto(ws, 6, 'K', f'={p0(TC["付款"])}', MONEY)
    auto(ws, 6, 'M', f'=-{p0(TC["收款"])}', MONEY)
    auto(ws, 6, 'N', f'=-{p0(TC["往来"])}', MONEY)
    cf_bad(ws, 'K6:N6', 'ABS(N(K6))>=0.01')
    S0 = 8
    for i in range(1, N_SHOW_WL + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'P', f'=IFERROR(MATCH({i},{w("cnt")},0),"")', INT)
        p_ = f'$P{rr}'
        plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
        for c_, k in (('B', 'name'), ('C', 'kind'), ('D', 'mode')):
            plain(ws, rr, c_, f'=IF({p_}="","",INDEX({w(k)},{p_})&"")')
        for c_, k in cols:
            plain(ws, rr, c_, f'=IF({p_}="","",INDEX({w(k)},{p_}))', MONEY)
    cf_bad(ws, f'L{S0}:L{S0 + N_SHOW_WL - 1}', f'N(L{S0})>0.005')
    ws.column_dimensions['P'].hidden = True
    ROWS['yf_first'] = S0
    setup_print(ws)


# ===================================================================================== 供应商对账单
def _dzd(ws, r):
    zj, jh, ly, kc, fy, dz = r.zj, r.jh, r.ly, r.kc, r.fy, r.dz
    w = WDc.nm
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 供应商对账单（选供应商和日期）', 'H')
    note(ws, '在 B3 选供应商（往来单位里的），起始日期、截止日期不填＝首页年份的 1 月 1 日（不早于开账）到首页月份的月末。期初应付＋本期进货、联营返还、漏录、费用登记'
             '－本期扣款－本期付款＝期末应付（全公司）。下面列进货单、对账扣款、付款的明细（各最多 80 笔）。', 'H', height=48)
    widths(ws, {'A': 6, 'B': 13, 'C': 13, 'D': 18, 'E': 14, 'F': 13, 'G': 13, 'H': 14, 'I': 13})
    plain(ws, 3, 'A', '供应商')
    inp(ws, 3, 'B')
    ws.merge_cells('B3:C3')
    plain(ws, 3, 'D', '起始日期'); inp(ws, 3, 'E', None, DATE)
    plain(ws, 3, 'F', '截止日期'); inp(ws, 3, 'G', None, DATE)
    dv_list(ws, f"='{WD}'!${WDc['name']}${D0}:${WDc['name']}${D0 + N_WL - 1}", 'B3')
    for i, (n_, f) in enumerate((('对账单位', '=TRIM(B3&"")'),
                                 ('对账序', f'=IF(对账单位="",0,IFERROR(MATCH(对账单位,{w("name")},0),0))'),
                                 ('对账起', '=IF(ISNUMBER(E3),INT(E3),MAX(年初日,报_开账日))'),
                                 ('对账止', '=IF(ISNUMBER(G3),INT(G3),月末)'))):
        helper(ws, 1 + i, 'Z', f, DATE if '起' in n_ or '止' in n_ else None)
        nm(n_, f"'{DZD}'!$Z${1 + i}")
    ws.column_dimensions['Z'].hidden = True
    c = ws.cell(5, 1, '=公司名称&" 供应商对账单　　供应商："&对账单位&"　　期间："&TEXT(对账起,"yyyy-mm-dd")&" 至 "&TEXT(对账止,"yyyy-mm-dd")')
    c.font = F_SECTION
    ws.merge_cells('A5:I5')
    heads(ws, 6, 'A', ['', '期初应付', '本期进货', '联营返还', '漏录进货', '费用登记', '本期扣款', '本期付款', '期末应付'])
    p = '对账序'
    lo = lambda rng: f'{rng},"<"&对账起'
    win = lambda rng: f'{rng},">="&对账起,{rng},"<="&对账止'
    parts = {
        'jh': lambda per: f'SUMIFS({jh("amt")},{jh("use")},1,{jh("party_i")},{p},{per(jh("date"))})',
        'ly': lambda per: f'SUMIFS({ly("r_u")},{ly("party_i")},{p},{per(ly("dd"))})',
        'kc': lambda per: f'SUMIFS({kc("lou")},{kc("party_i")},{p},{per(kc("date"))})',
        'fy': lambda per: f'SUMIFS({fy("amt_u")},{fy("party_i")},{p},{fy("ct")},2,{per(fy("date"))})',
        'dz': lambda per: f'SUMIFS({dz("okt")},{dz("party_i")},{p},{per(dz("date"))})',
        'zj': lambda per: f'-SUMIFS({zj("net")},{zj("party_i")},{p},{zj("ct")},{TC["付款"]},{per(zj("date"))})',
    }
    opening = (f'INDEX({w("ap0")},{p})+{parts["jh"](lo)}+{parts["ly"](lo)}+{parts["kc"](lo)}+{parts["fy"](lo)}-{parts["dz"](lo)}'
               f'-({parts["zj"](lo)})')
    plain(ws, 7, 'A', '金额')
    total(ws, 7, 'B', f'=IF({p}=0,0,{opening})', MONEY)
    for c_, k in (('C', 'jh'), ('D', 'ly'), ('E', 'kc'), ('F', 'fy'), ('G', 'dz'), ('H', 'zj')):
        total(ws, 7, c_, f'=IF({p}=0,0,{parts[k](win)})', MONEY)
    total(ws, 7, 'I', '=B7+C7+D7+E7+F7-G7-H7', MONEY)
    ROWS['dzd_sum'] = 7
    plain(ws, 8, 'A', '="（截止日期是首页月末、起始日期不晚于开账时，期末应付＝应付供应商的期末："&IF(对账序=0,"",TEXT(INDEX(' + w('apM') + ',MAX(1,对账序)),"#,##0.00"))&"）"')
    ws['A8'].font = F_NOTE
    ws.merge_cells('A8:I8')
    row = 10

    def table(title_, headers, cnt, cells):
        nonlocal row
        ws.cell(row, 1, title_).font = F_SECTION
        row += 1
        heads(ws, row, 'A', headers)
        row += 1
        t0 = row
        for i in range(1, N_LIST + 1):
            rr = row
            helper(ws, rr, 'P', f'=IFERROR(MATCH({i},{cnt},0),"")', INT)
            p_ = f'$P{rr}'
            plain(ws, rr, 'A', f'=IF({p_}="","",{i})')
            for c_, f, fmt in cells(p_):
                plain(ws, rr, c_, f'=IF({p_}="","",{f})', fmt)
            row += 1
        row += 1
        return t0
    ix = lambda rng, p_: f'INDEX({rng},{p_})'
    unitname = lambda st: f'INDEX(单位名,MAX(1,{st}))'
    ROWS['dzd_jh0'] = table('一、进货单（购销，退货为负）', ['序号', '日期', '门店', '单号', '金额'], 'cd_jh',
                            lambda p_: [('B', ix(jh('date'), p_), DATE), ('C', unitname(ix(jh('st'), p_)), None), ('D', ix(jh('doc'), p_) + '&""', None),
                                        ('E', ix(jh('amt'), p_), MONEY)])
    ROWS['dzd_dz0'] = table('二、对账扣款', ['序号', '对账日期', '门店', '账期', '扣款合计'], 'cd_dz',
                            lambda p_: [('B', ix(dz('date'), p_), DATE), ('C', unitname(ix(dz('st'), p_)), None),
                                        ('D', ix(dz('period'), p_) + '&""', None), ('E', ix(dz('okt'), p_), MONEY)])
    ROWS['dzd_zj0'] = table('三、付款', ['序号', '日期', '账户', '摘要', '付款金额'], 'cd_zj',
                            lambda p_: [('B', ix(zj('date'), p_), DATE), ('C', ix(zj('acct'), p_) + '&""', None),
                                        ('D', ix(zj('memo'), p_) + '&""', None), ('E', '-' + ix(zj('net'), p_), MONEY)])
    ws.column_dimensions['P'].hidden = True
    ws.freeze_panes = 'A7'
    setup_print(ws, landscape=False)


# ===================================================================================== 折旧摊销
def _zjt(ws):
    a = ADc.nm
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 折旧摊销明细（固定资产、长期待摊；首页月份）', 'M')
    note(ws, '固定资产购置的下个月开始提折旧，长期待摊开始的那个月就摊，提满为止；总部的折旧摊销算总部的费用（再按总部费用分摊到各店）。处置了的列到处置那年。', 'M', height=36)
    widths(ws, {'A': 8, 'B': 8, 'C': 9, 'D': 18, 'E': 10, 'F': 11, 'G': 12, 'H': 11, 'I': 11, 'J': 12, 'K': 12, 'L': 12, 'M': 9})
    heads(ws, 4, 'A', ['种类', '编号', '门店', '名称', '类别', '购置/开始', '原值', '月折旧摊销', '本月', '本年', '累计（月末）', '净值（月末）', '状态'], height=30)
    total(ws, 5, 'A', '合计')
    for c_ in 'BCDEFHM':
        total(ws, 5, c_)
    for c_, k in (('G', 'cost'), ('I', 'dep_m'), ('J', 'dep_y')):
        total(ws, 5, c_, f'=SUMPRODUCT({a("show")},{a(k)})', MONEY)
    total(ws, 5, 'K', f'=SUMPRODUCT({a("heldM")},{a("cumM")})', MONEY)
    total(ws, 5, 'L', f'=SUMPRODUCT({a("heldM")},{a("cost")}-{a("cumM")})', MONEY)
    S0 = 6
    for i in range(1, N_SHOW_AD + 1):
        rr = S0 + i - 1
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({i},{a("cnt")},0),"")', INT)
        p_ = f'$Q{rr}'
        g = lambda k: f'INDEX({a(k)},{p_})'
        plain(ws, rr, 'A', f'=IF({p_}="","",IF({g("kind")}=1,"固定资产","长期待摊"))')
        plain(ws, rr, 'B', f'=IF({p_}="","",{g("no")}&"")')
        plain(ws, rr, 'C', f'=IF({p_}="","",INDEX(单位名,MAX(1,{g("st")})))')
        for c_, k in (('D', 'name'), ('E', 'cat')):
            plain(ws, rr, c_, f'=IF({p_}="","",{g(k)}&"")')
        plain(ws, rr, 'F', f'=IF({p_}="","",{g("buy")})', DATE)
        for c_, k in (('G', 'cost'), ('H', 'mdep'), ('I', 'dep_m'), ('J', 'dep_y')):
            plain(ws, rr, c_, f'=IF({p_}="","",{g(k)})', MONEY)
        plain(ws, rr, 'K', f'=IF({p_}="","",{g("cumM")}*{g("heldM")})', MONEY)
        plain(ws, rr, 'L', f'=IF({p_}="","",({g("cost")}-{g("cumM")})*{g("heldM")})', MONEY)
        plain(ws, rr, 'M', f'=IF({p_}="","",IF({g("heldM")}=0,"已处置",IF(AND({g("n")}>0,{g("last")}<本月序),"已提完",IF({g("dep_m")}=0,"未开始","在用"))))')
    ws.column_dimensions['Q'].hidden = True
    ws.freeze_panes = 'E6'
    setup_print(ws)


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料：门店', JC, STc['tip'], ST0, ST1), ('基础资料：资金账户', JC, ACCc['tip'], ACC0, ACC1),
              ('基础资料：分摊比例', JC, RTc['tip'], RT0, RT1), ('核算设置：支付方式对照', HS, MAPc['tip'], MAP0, MAP1),
              ('收支类别', LB, LBc['tip'], R0, LB1), ('往来单位', WL, WLc['tip'], R0, WL1), ('资金流水', ZJ, ZJc['tip'], R0, ZJ1),
              ('销售汇总', SK, SKc['tip'], R0, SK1), ('支付方式', ZF, ZFc['tip'], R0, ZF1), ('分类销售', FL, FLc['tip'], R0, FL1),
              ('进货单', JH, JHc['tip'], R0, JH1), ('联营结算', LY, LYc['tip'], R0, LY1), ('供应商对账', DZ, DZc['tip'], DZ0, DZ1),
              ('店间调拨', DB, DBc['tip'], R0, DB1), ('商品报损', BS, BSc['tip'], R0, BS1), ('库存调整', KC, KCc['tip'], R0, KC1),
              ('月末库存', YK, YKc['tip'], R0, YK1), ('费用登记', FY, FYc['tip'], R0, FY1), ('员工', YG, YGc['tip'], R0, YG1),
              ('工资表', GZ, GZc['tip'], R0, GZ1), ('固定资产', GD, GDc['tip'], R0, GD1), ('长期待摊', TX, TXc['tip'], R0, TX1)]


def _home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, f'{CO} 九家超市 · 财务报表本（首页）', 'L')
    note(ws, '在 B4 选年份、D4 选月份（空着＝最后一笔记录那个月）、F4 选门店（空着＝合计，总部＝总部自己的），所有报表跟着变。数都来自录入本（A107-1_录入本.xlsx，要放在同一个资料夹；打开时选'
             '「更新链接」）。下面是各店本月、本年的主要数字和要处理的问题（红色＝要改，橙色＝注意）。各表怎么算见「使用说明」。', 'L', height=48)
    widths(ws, {'A': 44, 'B': 14, 'C': 14, 'D': 10, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 14, 'K': 14, 'L': 14})
    plain(ws, 4, 'A', '年份 →')
    plain(ws, 4, 'C', '月份 →')
    plain(ws, 4, 'E', '门店 →')
    for ref_ in ('B4', 'D4', 'F4'):
        ws[ref_].alignment = Alignment(horizontal='center', vertical='center')
    c = ws.cell(3, 1, f'=IFERROR(IF(N({r.at(JC, "$C$" + str(SET["open"]))})>0,"✔ 录入本已连上","✘ 开账日期没填"),"✘ 录入本没连上：先打开录入本，再点「更新链接」")')
    c.font = F_WARN
    ws.merge_cells('A3:D3')
    c = ws.cell(3, 5, '=公司名称&"　　"&月份名&"　"&选店')
    c.font = F_SECTION
    c = ws.cell(4, 7, f'=IF(窗口外=1,"首页月份不在开账起 {WIN} 个月内：库存、总部分摊算不到","")')
    c.font = F_WARN
    ws.merge_cells('G4:L4')
    lr, bs = ROWS['lr'], ROWS['bs']
    heads(ws, 6, 'A', ['门店', '本月营业收入', '本月营业毛利', '毛利率', '本月费用', '分摊前利润', '总部费用分摊', '本月净利润', '本年营业收入',
                       '本年净利润', '月末库存', '月末货币资金'], height=30)
    for u in UNITS + [HQ + 1]:
        rr = 6 + u
        pf = total if u > HQ else auto
        if u <= HQ:
            plain(ws, rr, 'A', f'=IF({uname(u)}="","（空）",{uname(u)})' if u <= N_ST else f'{PUB}（自己的）')
        else:
            total(ws, rr, 'A', TOT)
        cl = ucol(UC0, u)
        L_ = lambda key, p: f"'{LR}'!{cl}{lr[p][key]}"
        B_ = lambda key: f"'{BSH}'!{cl}{bs['M'][key]}"
        pf(ws, rr, 'B', f'={L_("rev", "M")}', MONEY)
        pf(ws, rr, 'C', f'={L_("gross", "M")}', MONEY)
        pf(ws, rr, 'D', f'=IF(N(B{rr})=0,"",C{rr}/B{rr})', PCT)
        pf(ws, rr, 'E', f'={L_("opex", "M")}', MONEY)
        pf(ws, rr, 'F', f'={L_("pre", "M")}', MONEY)
        pf(ws, rr, 'G', f'={L_("alloc", "M")}', MONEY)
        pf(ws, rr, 'H', f'={L_("profit", "M")}', MONEY)
        pf(ws, rr, 'I', f'={L_("rev", "Y")}', MONEY)
        pf(ws, rr, 'J', f'={L_("profit", "Y")}', MONEY)
        pf(ws, rr, 'K', f'={B_("inv")}', MONEY)
        pf(ws, rr, 'L', f'={B_("cash")}', MONEY)
    cf_bad(ws, f'H7:H{7 + HQ}', 'N(H7)<0')
    cf_bad(ws, f'J7:J{7 + HQ}', 'N(J7)<0')
    from openpyxl.styles import Font as _F
    ws.conditional_formatting.add(f'A7:L{6 + N_ST}', FormulaRule(formula=['$A7="（空）"'], font=_F(color='FFBFBFBF')))
    ROWS['home_kpi0'] = 7
    # problems
    r0 = 8 + HQ + 1
    heads(ws, r0, 'A', ['要处理的问题', '红字（要改）', '注意'])
    X = r.X
    rr = r0 + 1
    ROWS['home_tips'] = rr
    for lab, sh, cl, a_, b_ in ENTRY_TIPS:
        rg = f'{X(sh)}${cl}${a_}:${cl}${b_}'
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', f'=SUMPRODUCT(({rg}<>"")*(LEFT({rg},2)<>"注意")*(LEFT({rg},1)<>"（"))', INT)
        auto(ws, rr, 'C', f'=SUMPRODUCT(--(LEFT({rg},2)="注意"))', INT)
        cf_bad(ws, f'B{rr}', f'N(B{rr})>0')
        cf_remind(ws, f'C{rr}', f'N(C{rr})>0')
        rr += 1
    # checks
    bsM, bsA = bs['M'], bs['A']
    zb_row, zb_col = ROWS['zb_check']
    checks = [
        ('资产负债表核对（期末，合计）应为 0', f"=ABS('{BSH}'!{TOTC}{bsM['check']})+ABS('{BSH}'!{ucol(UC0, HQ)}{bsM['check']})", MONEY),
        ('资产负债表核对（年初，合计）应为 0', f"=ABS('{BSH}'!{TOTC}{bsA['check']})+ABS('{BSH}'!{ucol(UC0, HQ)}{bsA['check']})", MONEY),
        ('待查金额（期末，请到资金流水看红字）', f"='{BSH}'!{TOTC}{bsM['or_dc']}+'{BSH}'!{TOTC}{bsM['op_dc']}", MONEY),
        ('收银月末未到账（合计，含开账时的）', f"='{QDV}'!H{ROWS['qdv_total']}", MONEY),
        ('其中未分渠道（没导入支付方式或对不上的）', f"='{QDV}'!H{4 + N_QD}", MONEY),
        ('本月总部费用没分出去的（总部本月净利润）', f"='{LR}'!{ucol(UC0, HQ)}{lr['M']['profit']}", MONEY),
        ('进销存核对（应为 0）', f"='{JXC}'!I{ROWS['jxc_check']}", MONEY),
        ('资金流向核对（应为 0）', f"=ABS('{ZB}'!{zb_col}{zb_row})", MONEY),
        ('往来单位缺「收银赊账」', f'=IF(COUNTIF({WDc.nm("name")},"{POS_AR}")=0,1,0)', INT),
        ('资金账户名称重复', '=SUMPRODUCT((zb_name<>"")*(zb_first=0))', INT),
    ]
    rr += 1
    heads(ws, rr, 'A', ['核对', '金额／个数'])
    rr += 1
    ROWS['home_checks'] = rr
    for lab, f, fmt in checks:
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', f, fmt)
        if '未到账' not in lab and '未分渠道' not in lab:
            cf_bad(ws, f'B{rr}', f'ABS(N(B{rr}))>=0.005')
        rr += 1
    plain(ws, rr, 'A', '开账日期')
    auto(ws, rr, 'B', '=IF(报_开账日=0,"没填",IF(选年<YEAR(报_开账日),"首页年份早于开账",TEXT(报_开账日,"yyyy-mm-dd")))')
    cf_bad(ws, f'B{rr}', f'OR(B{rr}="没填",B{rr}="首页年份早于开账")')
    ROWS['home_open'] = rr
    # sheet list
    r1 = rr + 2
    heads(ws, r1, 'A', ['报表', '内容'])
    ws.merge_cells(f'B{r1}:H{r1}')
    desc = [(LR, '12 家店、总部、合计的收入、成本、毛利、费用、利润（本月、本年），总部费用分摊'), (MR, '首页门店按月的利润表'),
            (BSH, '12 家店、总部、合计的资产负债表（期末、年初）'), (XS, '各店对比（客单价、坪效、环比同比）、每天的销售、支付方式、商品分类'),
            (JXC, '库存：月初、进货、调拨、报损、调整、销售成本、月末；各店对比；联营专柜'), (FYF, '费用项目 × 门店（本月、本年），总部费用每月怎么分'),
            (GZH, '各店每月人工成本、人数，欠员工的工资、代扣代缴，本月工资明细'), (QDV, '收银渠道的应到账、已到账、未到账、手续费'),
            (YF, '每个供应商、客户的应付应收、逾期'), (DZD, '选供应商和日期：期初、进货、联营、扣款、付款、期末和明细'),
            (ZB, '每个账户的余额，各店、总部的钱，本月资金流向'), (ZJT, '固定资产折旧、长期待摊摊销明细'), (SM, '怎么录、银豹怎么导入、怎么算、报表怎么连动')]
    for i, (sh, d) in enumerate(desc):
        rr = r1 + 1 + i
        c = ws.cell(rr, 1, sh)
        c.hyperlink = f"#'{sh}'!A1"
        c.font = F_LINK
        c.border = BORDER
        plain(ws, rr, 'B', d)
        ws.merge_cells(f'B{rr}:H{rr}')
    ws.freeze_panes = 'A5'
    setup_print(ws)
