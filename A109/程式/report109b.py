"""A109 report book, part 2: 平台对账 (原币；账单导入核对；按平台汇总), 店铺对账单, 供应商对账单, 应付供应商, 费用分析, 资金汇总, 外币汇兑,
发票汇总, 使用说明."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border
from rbase109 import *
from ledger109 import HX
from ledger109b import DPA, DPB, GSB, WLc, ZHc, DZDc
import guide109


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def period_line(ws, row, last, text='="期间："&期间&"（本月、本年累计；余额是月末的）　范围："&范围&"（在【首页】改年份、月份、主体）"'):
    ws.merge_cells(f'A{row}:{last}{row}')
    plain(ws, row, 'A', text).font = F_SECTION
    ws[f'A{row}'].border = Border()


def listing(ws, r_head, n, kname, cols, hid, height=36, skip=0):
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
    helper(ws, 2, hc, f'={top}+MAX(1,MAX({kname}))', INT)
    ws.column_dimensions[hc].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last_row},'{t}'!${hc}$2)"


def ratio(a, b):
    return f'IF(ABS(N({b}))<0.005,"",N({a})/N({b}))'


def DataValidation_list(formula):
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type='list', formula1=formula[1:] if formula.startswith('=') else formula, allow_blank=True)
    dv.showErrorMessage = True
    return dv


CO_COLS = [CL(2 + c) for c in range(N_CO)]
TOT_COL = CL(2 + N_CO)


# ===================================================================================== 平台对账
PDZ_COLS = [('rb', '月初未结算'), ('due', '本月应结\n（净销售额－平台扣点）'), ('settle', '本月结算到账'), ('re', '月末未结算'), ('over', '其中超期'),
            ('feex', '平台扣点\n（销售汇总）'), ('feebill', '平台扣费\n（账单、导入）'), ('fdiff', '扣点差额'), ('wbe', '结算账户\n月末余额'),
            ('wthe', '平台显示余额\n（对账登记）'), ('wdiff', '余额差额'), ('sthe', '平台显示待结算\n（对账登记）'), ('sdiff', '待结算差额'), ('stat', '状态')]
IMP_COLS = [('i1', '结算货款'), ('i2', '平台扣费'), ('i3', '售后退款'), ('i4', '推广物流'), ('i5', '其他扣款'), ('i6', '其他收入'), ('i7', '保证金'),
            ('i0', '未分类'), ('wdi', '提现\n（导入）'), ('wdz', '提现\n（资金台帐）'), ('wdd', '提现差额'), ('tpi', '充值\n（导入）'),
            ('tpz', '充值\n（资金台帐）'), ('tpd', '充值差额'), ('ibal', '平台显示余额\n（最后一笔导入）'), ('wbal', '我方钱包\n月末余额'),
            ('bdiff', '余额差额')]
BAD_STATS = ['超期', '多结', '两边都记', '提现不符', '余额不符（导入）', '余额不符']


def build_pdz(ws, r):
    last = CL(5 + len(PDZ_COLS))
    title(ws, '="平台对账（"&期间&"，"&范围&"的店铺）"', last)
    note(ws, '① 每家店这个月（店铺币种的原币）：月初未结算＋本月应结（净销售额－平台扣点）－本月结算到账（平台账单、账单导入的结算货款－平台扣费－售后退款，加上资金台帐的'
             '店铺回款）＝月末未结算（应收平台款）。超期＝月末未结算里，比结算周期＋宽限天数还早的销售还没结算的部分。扣点差额＝销售汇总记的平台扣点－账单实际扣的。'
             '钱包、待结算跟对账登记里平台显示的比。状态：✓＝结清，待结＝还在结算周期里，超期、多结（结算比销售多：漏记销售？）、两边都记（同一个月平台账单和账单导入都有，'
             '会算两次）、提现不符、余额不符要查。② 每家店每个月的状态。③ 这个月对账登记有差额的。④ 账单导入核对（原币；提现、余额按钱包比，几家店共用一个钱包的按钱包）。'
             '⑤ 按平台汇总（人民币）。', last, height=72)
    period_line(ws, 3, last)
    row_of = lambda i: f'(INDEX(dpb_s2,{i})-1)*12+选月'
    src = {'rb': lambda i: f'INDEX(dpb_rb,{i})', 'due': lambda i: f'INDEX(dpg_due_o,{row_of(i)})',
           'settle': lambda i: f'INDEX(dpg_settle_o,{row_of(i)})', 're': lambda i: f'INDEX(dpb_re,{i})',
           'over': lambda i: f'INDEX(dpg_over_o,{row_of(i)})', 'feex': lambda i: f'INDEX(dpg_feex_o,{row_of(i)})',
           'feebill': lambda i: f'INDEX(dpg_feebill_o,{row_of(i)})',
           'fdiff': lambda i: f'INDEX(dpg_feex_o,{row_of(i)})-INDEX(dpg_feebill_o,{row_of(i)})',
           'wbe': lambda i: f'INDEX(dpb_wbe,{i})', 'wthe': lambda i: f'INDEX(dpb_wthe,{i})', 'wdiff': lambda i: f'INDEX(dpb_wdiff,{i})',
           'sthe': lambda i: f'INDEX(dpb_sthe,{i})', 'sdiff': lambda i: f'INDEX(dpb_sdiff,{i})',
           'stat': lambda i: f'INDEX(dpg_stat,{row_of(i)})'}
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '店铺', 18, None, lambda i, x: f'INDEX(dpb_name,{i})'),
            ('C', '平台', 12, None, lambda i, x: f'INDEX(dpb_pln,{i})'), ('D', '主体', 13, None, lambda i, x: f'INDEX(dpb_con,{i})'),
            ('E', '币种', 13, None, lambda i, x: f'INDEX(dpb_curn,{i})')]          # D, E wide enough for ④⑤ below
    for j, (k, h) in enumerate(PDZ_COLS):
        cols.append((CL(6 + j), h, 16 if k == 'stat' else 13, None if k == 'stat' else MONEY, (lambda kk: (lambda i, x: src[kk](i)))(k)))
    section(ws, 5, '① 本月每家店（金额是店铺币种的原币）')
    hid = CL(7 + len(PDZ_COLS))
    lst = listing(ws, 6, N_DP, 'dpb_kk', cols, hid, height=58, skip=1)
    plain(ws, 7, 'B', '（金额是各店铺自己的币种，不加总；人民币合计看⑤）').font = F_NOTE
    stc = CL(5 + len(PDZ_COLS))
    for rr in range(8, lst + 1):
        ws[f'{stc}{rr}'].alignment = Alignment(shrink_to_fit=True)
    cf_bad(ws, f'{stc}8:{stc}{lst}', f'OR({stc}8="超期",{stc}8="余额不符",{stc}8="余额不符（导入）",{stc}8="提现不符",{stc}8="两边都记")')
    cf_remind(ws, f'{stc}8:{stc}{lst}', f'{stc}8="多结"')
    for k in ('over', 'wdiff', 'sdiff', 'fdiff'):
        colx = CL(6 + [kk for kk, _ in PDZ_COLS].index(k))
        cf_remind(ws, f'{colx}8:{colx}{lst}', f'ABS(N({colx}8))>0.005')
    # ② 12 months
    top = lst + 2
    section(ws, top, '="② "&选年&"年每家店每个月的状态（✓ 结清、待结、超期、多结、两边都记、提现不符、余额不符）"')
    mcols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '店铺', None, None, lambda i, x: f'INDEX(dpb_name,{i})')]
    for m in range(1, 13):
        mcols.append((CL(2 + m), f'{m}月', None, None, (lambda mm: (lambda i, x: f'INDEX(dpg_stat,(INDEX(dpb_s2,{i})-1)*12+{mm})'))(m)))
    hid2 = CL(7 + len(PDZ_COLS) + 1)
    lst2 = listing(ws, top + 1, N_DP, 'dpb_kk', mcols, hid2, height=24)
    for rr in range(top + 2, lst2 + 1):          # 「余额不符（导入）」 is wider than a month column: shrink it to fit
        for m in range(1, 13):
            ws.cell(rr, 2 + m).alignment = Alignment(shrink_to_fit=True)
    cf_bad(ws, f'C{top + 2}:N{lst2}', f'OR(C{top + 2}="超期",C{top + 2}="余额不符",C{top + 2}="余额不符（导入）",C{top + 2}="提现不符",C{top + 2}="两边都记")')
    cf_remind(ws, f'C{top + 2}:N{lst2}', f'C{top + 2}="多结"')
    # ③ 对账登记 differences this month
    top3 = lst2 + 2
    section(ws, top3, '③ 这个月对账登记有差额的（银行、钱包、平台待结算、供应商）')
    dz = r.dz
    kd = lambda i: f'MAX(1,INDEX({dz("kind")},{i}))'
    ai, si, pi = (lambda i: f'MAX(1,INDEX({dz("acc_i")},{i}))'), (lambda i: f'MAX(1,INDEX({dz("s_i")},{i}))'), \
        (lambda i: f'MAX(1,INDEX({dz("p_i")},{i}))')
    aco = lambda i: f'N(INDEX(zhd_co,{ai(i)}))'
    dco = lambda i: f'N(INDEX({dz("co_i")},{i}))'
    dcols = [('A', '序号', None, INT, lambda i, x: str(x)),
             ('B', '对账对象', None, None,
              lambda i, x: f'CHOOSE({kd(i)},INDEX(zhd_name,{ai(i)}),INDEX(dpb_name,{si(i)}),INDEX(wld_name,{pi(i)}))&""'),
             ('C', '类别', None, None, lambda i, x: f'CHOOSE({kd(i)},"账户","待结算","供应商")'),
             ('D', '主体', None, None,
              lambda i, x: (f'CHOOSE({kd(i)},IF({aco(i)}=0,"",INDEX(gsb_cn,MAX(1,{aco(i)}))&""),INDEX(dpb_con,{si(i)})&"",'
                            f'IF({dco(i)}=0,"全部",INDEX(gsb_cn,MAX(1,{dco(i)}))&""))')),
             ('E', '币种', None, None, lambda i, x: f'INDEX({dz("cur")},{i})&""'),
             ('F', '日期', None, DATE, lambda i, x: f'INDEX({dz("date_u")},{i})'),
             ('G', '我方余额', None, MONEY, lambda i, x: f'INDEX({dz("ours")},{i})'),
             ('H', '对方余额', None, MONEY, lambda i, x: f'INDEX({dz("theirs")},{i})'),
             ('I', '差额（我方－对方）', None, MONEY, lambda i, x: f'INDEX({dz("diff")},{i})'),
             ('J', '备注', None, None, lambda i, x: f'INDEX({dz("note")},{i})&""')]
    hid3 = CL(7 + len(PDZ_COLS) + 2)
    lst3 = listing(ws, top3 + 1, 60, 'dzd_kr', dcols, hid3, height=24)
    # ④ 账单导入核对
    top4 = lst3 + 2
    section(ws, top4, '④ 账单导入核对（这个月；原币；提现、余额按钱包比）')
    isrc = {k: (lambda kk: (lambda i: f'INDEX(dpg_{kk},{row_of(i)})'))(k) for k in ('i1', 'i6', 'i0', 'wdi', 'wdz', 'tpi', 'tpz', 'wbal')}
    for k in ('i2', 'i3', 'i4', 'i5', 'i7'):
        isrc[k] = (lambda kk: (lambda i: f'-INDEX(dpg_{kk},{row_of(i)})'))(k)
    isrc['wdd'] = lambda i: f'INDEX(dpg_wdi,{row_of(i)})-INDEX(dpg_wdz,{row_of(i)})'
    isrc['tpd'] = lambda i: f'INDEX(dpg_tpi,{row_of(i)})-INDEX(dpg_tpz,{row_of(i)})'
    isrc['ibal'] = lambda i: f'IF(INDEX(dpg_lastk,{row_of(i)})=0,"",INDEX(dpg_ibal,{row_of(i)}))'
    isrc['wbal'] = lambda i: f'IF(INDEX(dpg_lastk,{row_of(i)})=0,"",INDEX(dpg_wbal,{row_of(i)}))'
    isrc['bdiff'] = lambda i: f'IF(INDEX(dpg_lastk,{row_of(i)})=0,"",INDEX(dpg_bdiff,{row_of(i)}))'
    icols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '店铺', None, None, lambda i, x: f'INDEX(dpb_name,{i})'),
             ('C', '币种', None, None, lambda i, x: f'INDEX(dpb_curn,{i})')]
    for j, (k, h) in enumerate(IMP_COLS):
        icols.append((CL(4 + j), h, None, MONEY, (lambda kk: (lambda i, x: isrc[kk](i)))(k)))
    hid4 = CL(7 + len(PDZ_COLS) + 3)
    lst4 = listing(ws, top4 + 1, N_DP, 'dpb_ikk', icols, hid4, height=44)
    for k in ('i0', 'wdd', 'tpd', 'bdiff'):
        colx = CL(4 + [kk for kk, _ in IMP_COLS].index(k))
        cf_remind(ws, f'{colx}{top4 + 2}:{colx}{lst4}', f'ABS(N({colx}{top4 + 2}))>0.005')
    # ⑤ by platform (人民币)
    top5 = lst4 + 2
    section(ws, top5, '⑤ 按平台汇总（人民币；外币按那个月的记账汇率，未结算按月末汇率）')
    heads(ws, top5 + 1, 'A', ['序号', '平台', '店铺数', '本月应结', '本月结算到账', '月末未结算', '其中超期', '要查的店'], height=30)
    p0 = top5 + 2
    for p in range(1, N_PF + 1):
        rr = p0 + p - 1
        sel = f'dpg_pl,{p},dpg_co,主体准则,dpg_m,选月'
        plain(ws, rr, 'A', p, INT)
        plain(ws, rr, 'B', f'=INDEX({r.pf("name")},{p})&""')
        g = lambda body: f'=IF(B{rr}="","",{body})'
        plain(ws, rr, 'C', g(f'COUNTIFS(dpb_act,1,dpb_s2,">0",dpb_pln,B{rr})'), INT)
        plain(ws, rr, 'D', g(f'SUMIFS(dpg_rev,{sel})-SUMIFS(dpg_feex,{sel})'), MONEY)
        plain(ws, rr, 'E', g(f'SUMIFS(dpg_settle_c,{sel})'), MONEY)
        plain(ws, rr, 'F', g(f'SUMIFS(dpg_rend_c,{sel})'), MONEY)
        plain(ws, rr, 'G', g(f'SUMIFS(dpg_over_c,{sel})'), MONEY)
        plain(ws, rr, 'H', g('+'.join(f'COUNTIFS({sel},dpg_stat,"{st}")' for st in BAD_STATS)), INT)
    pt = p0 + N_PF
    total(ws, pt, 'B', '合计')
    for colx in 'CDEFGH':
        total(ws, pt, colx, f'=SUM({colx}{p0}:{colx}{pt - 1})', INT if colx in 'CH' else MONEY)
    cf_bad(ws, f'H{p0}:H{pt - 1}', f'N(H{p0})>0')
    ROWS['pdz'] = dict(list0=8, last=lst, m0=top + 2, d0=top3 + 2, dlast=lst3, i0=top4 + 2, ilast=lst4, p0=p0, pt=pt)
    ws.freeze_panes = 'C8'
    landscape(ws)
    ws.print_area = f'A1:{last}{pt}'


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
    title(ws, ('="店铺对账单（"&IF(单店=0,"选一家店",INDEX(dpb_name,单店)&" · "&INDEX(dpb_pln,单店)&" · "&INDEX(dpb_con,单店)'
               '&" · 币种 "&INDEX(dpb_curn,单店))&"）"'), last)
    note(ws, '黄格选店铺和起止日期（日期空着＝首页选的那个月）。按日期列出这家店的销售汇总（应结＝净销售额－平台扣点）、平台账单的结算净额（结算货款－平台扣费－'
             '售后退款）、账单导入的结算货款、平台扣费、售后退款（一笔一行）和资金台帐的店铺回款，逐行算未结算余额（应收平台款）。金额都是这家店的币种（原币）。'
             '期末未结算应该等于平台后台显示的「待结算」，不一样的在【对账登记】登一行就会比较。最多列 300 行。', last, height=48)
    stmt_head(ws, ['期初未结算', '本期应结', '本期结算到账', '期末未结算'],
              [('店铺', 'B3', None, 'C3'), ('起始日期（空＝首页的月）', 'E3', DATE_CN, None), ('截止日期', 'G3', DATE_CN, None)])
    ws.merge_cells('H3:I3')
    plain(ws, 3, 'H', '=TEXT(单起,"yyyy-m-d")&" ～ "&TEXT(单止,"yyyy-m-d")')
    dv = DataValidation_list(f"='{DPG}'!${DPB['name']}${D0}:${DPB['name']}${D0 + N_DP - 1}")
    ws.add_data_validation(dv)
    dv.add('B3')
    x, d, dr, z = r.xs, r.zd, r.dr, r.zj
    s_ = '单店'
    open_ = (f'IF({s_}=0,0,ROUND(N(INDEX({r.dp("r0")},{s_}))+SUMIFS({x("due")},{x("s_i")},{s_},{x("date_u")},"<"&单起)'
             f'-SUMIFS({d("snet")},{d("s_i")},{s_},{d("date_u")},"<"&单起)'
             f'-SUMIFS({dr("sn")},{dr("st")},{s_},{dr("date")},"<"&单起)'
             f'-SUMIFS({z("samt")},{z("s_i")},{s_},{z("eff")},{CT["店铺回款"]},{z("date_u")},"<"&单起),2))')
    total(ws, 5, 'B', f'={open_}', MONEY)
    k5 = lambda key: f'MOD({key},100000)'
    src = lambda key: f'IF({k5(key)}<10000,0,IF({k5(key)}<20000,1,IF({k5(key)}<40000,2,3)))'
    row_ = lambda key: f'({k5(key)}-CHOOSE({src(key)}+1,0,10000,20000,40000))'
    pick = lambda key, a, b, c_, d_: f'CHOOSE({src(key)}+1,{a},{b},{c_},{d_})'
    cols = [('A', '序号', 5, INT, lambda key, k: str(k)), ('B', '日期', 13, DATE, lambda key, k: f'INT({key}/100000)'),
            ('C', '类型', 10, None, lambda key, k: pick(key, '"销售汇总"', '"平台账单"', '"账单导入"', '"店铺回款"')),
            ('D', '摘要／备注', 26, None, lambda key, k: pick(key, f'INDEX({x("note")},{row_(key)})&""', f'INDEX({d("note")},{row_(key)})&""',
                                                           f'INDEX({dr("txt")},{row_(key)})&""', f'INDEX({z("memo")},{row_(key)})&""')),
            ('E', '净销售额', 13, MONEY, lambda key, k: f'IF({src(key)}=0,N(INDEX({x("net")},{row_(key)})),"")'),
            ('F', '平台扣点', 12, MONEY, lambda key, k: f'IF({src(key)}=0,N(INDEX({x("fee")},{row_(key)})),"")'),
            ('G', '应结金额', 13, MONEY, lambda key, k: f'IF({src(key)}=0,N(INDEX({x("net")},{row_(key)}))-N(INDEX({x("fee")},{row_(key)})),"")'),
            ('H', '结算到账', 13, MONEY, lambda key, k: pick(key, '""', f'INDEX({d("snet")},{row_(key)})', f'INDEX({dr("sn")},{row_(key)})',
                                                          f'INDEX({z("samt")},{row_(key)})')),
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


def build_gyd(ws, r):
    last = 'I'
    title(ws, '="供应商对账单（"&IF(单商=0,"选一个供应商",INDEX(wld_name,单商))&"，人民币）"', last)
    note(ws, '黄格选供应商、主体（空着＝几个主体合起来）和起止日期（空着＝首页选的那个月）。按日期列出采购入库（退货是负数）和资金台帐的付货款，逐行算应付余额'
             '（负数＝预付；外币账户付的按那一行的汇率折人民币）。跟供应商的对账单比，不一样的在【对账登记】登一行。最多列 300 行。', last, height=36)
    stmt_head(ws, ['期初应付', '本期采购', '本期付款', '期末应付'],
              [('供应商', 'B3', None, 'C3'), ('主体（空＝全部）', 'E3', None, None), ('起始日期', 'G3', DATE_CN, None), ('截止日期', 'I3', DATE_CN, None)])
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
             f'+SUMIFS({z("cnet")},{z("p_i")},{p_},{z("eff")},{CT["付货款"]},{z("gco_i")},{cc},{z("date_u")},"<"&单起2),2))')
    total(ws, 5, 'B', f'={open_}', MONEY)
    src = lambda key: f'INT(MOD({key},100000)/50000)'
    row_ = lambda key: f'MOD({key},50000)'
    cols = [('A', '序号', 6, INT, lambda key, k: str(k)), ('B', '日期', 13, DATE, lambda key, k: f'INT({key}/100000)'),
            ('C', '类型', 8, None, lambda key, k: f'IF({src(key)}=0,IF(N(INDEX({g_("amt")},{row_(key)}))<0,"退货","采购"),'
                                                f'IF(N(INDEX({z("cnet")},{row_(key)}))>0,"退款","付款"))'),
            ('D', '主体', 12, None, lambda key, k: f'IF({src(key)}=0,INDEX({g_("co")},{row_(key)})&"",INDEX({z("gco")},{row_(key)})&"")'),
            ('E', 'SKU／摘要', 24, None, lambda key, k: (f'IF({src(key)}=0,TRIM(INDEX({g_("sku")},{row_(key)})&" "&INDEX({g_("skuname")},{row_(key)})),'
                                                        f'INDEX({z("memo")},{row_(key)})&"")')),
            ('F', '数量', 9, NUM, lambda key, k: f'IF({src(key)}=0,N(INDEX({g_("qty")},{row_(key)})),"")'),
            ('G', '采购金额', 13, MONEY, lambda key, k: f'IF({src(key)}=0,N(INDEX({g_("amt")},{row_(key)})),"")'),
            ('H', '付款', 13, MONEY, lambda key, k: f'IF({src(key)}=1,-INDEX({z("cnet")},{row_(key)}),"")'),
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
    title(ws, '="应付供应商（"&期间&"，"&范围&"，人民币）"', last)
    note(ws, '有往来的往来单位一行（范围＝首页选的主体）：月初应付＋本月采购－本月付款＝月末应付（负数＝预付）；本年＝1 月到选的月份。最近对账＝【对账登记】这个单位'
             '（主体跟首页一样）到月末最后一次登记的对方余额和差额。未收票＝到月末要票的采购－收到的进项发票。每个单位的明细看【供应商对账单】。', last, height=48)
    period_line(ws, 3, last)
    W = lambda key: (lambda i, x: f'INDEX(wld_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '往来单位', 18, None, W('name')),
            ('C', '类型', 9, None, lambda i, x: f'IF(INDEX(wld_type,{i})=0,"",{chooser(DW_TYPES, f"INDEX(wld_type,{i})")})'),
            ('D', '月初应付', 14, MONEY, W('apb')), ('E', '本月采购', 14, MONEY, W('purm')), ('F', '本月付款', 14, MONEY, W('paym')),
            ('G', '月末应付\n（负数＝预付）', 14, MONEY, W('ape')), ('H', '年初应付', 14, MONEY, W('aps')), ('I', '本年采购', 14, MONEY, W('pury')),
            ('J', '本年付款', 14, MONEY, W('payy')), ('K', '最近对账日', 12, DATE, lambda i, x: nz_date(f'INDEX(wld_ld,{i})')),
            ('L', '对方余额', 14, MONEY, W('lthe')), ('M', '差额\n（我方－对方）', 13, MONEY, W('ldiff')), ('N', '未收票', 13, MONEY, W('ninv'))]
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
FY_ITEMS = ['fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'loss', 'wage', 'rent', 'office', 'tax', 'fin', 'fx', 'oexp', 'oinc', 'it']
FY_LABEL = {'fee': '平台扣点', 'ad': '推广费', 'ship': '快递物流费', 'sfee': '其他店铺费用', 'pen': '平台其他扣款', 'pinc': '减：平台其他收入',
            'loss': '存货损失', 'wage': '工资社保', 'rent': '房租水电', 'office': '办公及其他费用', 'tax': '税金', 'fin': '财务费用',
            'fx': '汇兑损失（收益为负）', 'oexp': '营业外支出', 'oinc': '减：其他收入', 'it': '所得税'}


def build_fy(ws, r):
    last = 'K'
    title(ws, '="费用分析（"&期间&"，人民币）"', last)
    note(ws, '① 本年每个主体的费用（店铺的加主体层面的；平台其他收入、其他收入是减项），费用率＝费用合计÷净销售额。② 公共费用（没选店铺的费用、存货损失、汇兑减其他收入）'
             '每个月按【基础资料】的分摊方式分到这个主体的店铺：按销售额＝这家店那个月的净销售额÷主体所有店的；按权重＝【店铺】的分摊权重。'
             '③ 资金台帐按收支类别（范围＝首页选的主体；外币按那一行的汇率折人民币）。', last, height=48)
    period_line(ws, 3, last)
    section(ws, 5, '① 本年费用（1 月～选的月份）按主体')
    heads(ws, 6, 'A', ['项目'] + [''] * N_CO + ['合计', '本月合计'], height=30)
    for c, colx in enumerate(CO_COLS, 1):
        ws[f'{colx}6'] = f'=IF(INDEX(gsd_clist,{c})="","（第{c}个）",INDEX(gsd_clist,{c}))'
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
    t2 = ft + 4
    section(ws, t2, '="② 公共费用分摊（"&IF(分摊方式=2,"按权重","按销售额")&"）"')
    heads(ws, t2 + 1, 'A', ['主体', '本月公共费用净额', '本月分到店铺', '本月没分出去', '本年公共费用净额', '本年分到店铺', '本年没分出去'], height=30)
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
    t3 = ct + 2
    section(ws, t3, '③ 每家店分到的公共费用（范围＝首页选的主体）')
    row_of = lambda i: f'(INDEX(dpb_s2,{i})-1)*12+选月'
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '店铺', None, None, lambda i, x: f'INDEX(dpb_name,{i})'),
            ('C', '主体', None, None, lambda i, x: f'INDEX(dpb_con,{i})'),
            ('D', '本月净销售额', None, MONEY, lambda i, x: f'INDEX(dpg_rev,{row_of(i)})'),
            ('E', '本月分摊比例', None, PCT, lambda i, x: f'INDEX(dpg_share,{row_of(i)})'),
            ('F', '本月分摊', None, MONEY, lambda i, x: f'INDEX(dpg_alloc,{row_of(i)})'),
            ('G', '本年分摊', None, MONEY, lambda i, x: f'SUMIFS(dpg_alloc,dpg_s,INDEX(dpb_s2,{i}),dpg_m,"<="&选月)')]
    lst3 = listing(ws, t3 + 1, N_DP, 'dpb_kk', cols, 'M', height=30)
    t4 = lst3 + 2
    section(ws, t4, '④ 资金台帐按收支类别（范围＝首页选的主体；人民币）')
    heads(ws, t4 + 1, 'A', ['收支类别', '类型', '本月收入', '本月支出', '本年收入', '本年支出', '本年笔数'], height=30)
    z = r.zj
    i1 = t4 + 2
    for jj in range(1, N_CAT + 1):
        rr = i1 + jj - 1
        yr = f'{z("cat_i")},{jj},{z("gco_i")},主体准则,{mrange(z("mi"), "年起序", "末序")}'
        helper(ws, rr, 'O', f'=IF(INDEX({r.cat("name")},{jj})&""="",0,IF(COUNTIFS({yr})>0,1,0))', INT)
        helper(ws, rr, 'P', f'=SUM($O${i1}:O{rr})', INT)
        helper(ws, rr, 'Q', f'=IFERROR(MATCH({jj},$P${i1}:$P${i1 + N_CAT - 1},0),0)', INT)
        it = f'$Q{rr}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        yr2 = f'{z("cat_i")},{it},{z("gco_i")},主体准则,{mrange(z("mi"), "年起序", "末序")}'
        mo2 = f'{z("cat_i")},{it},{z("gco_i")},主体准则,{z("mi")},本月序'
        plain(ws, rr, 'A', g(f'INDEX({r.cat("name")},{it})&""')).border = Border()
        plain(ws, rr, 'B', g(f'INDEX({r.cat("type")},{it})&""')).border = Border()
        plain(ws, rr, 'C', g(f'SUMIFS({z("cnet")},{mo2},{z("cnet")},">0")'), MONEY).border = Border()
        plain(ws, rr, 'D', g(f'-SUMIFS({z("cnet")},{mo2},{z("cnet")},"<0")'), MONEY).border = Border()
        plain(ws, rr, 'E', g(f'SUMIFS({z("cnet")},{yr2},{z("cnet")},">0")'), MONEY).border = Border()
        plain(ws, rr, 'F', g(f'-SUMIFS({z("cnet")},{yr2},{z("cnet")},"<0")'), MONEY).border = Border()
        plain(ws, rr, 'G', g(f'COUNTIFS({yr2})'), INT).border = Border()
    i9 = i1 + N_CAT - 1
    lined(ws, f'A{i1}:G{i9}', f'$Q{i1}>0')
    for cc in 'OPQ':
        ws.column_dimensions[cc].hidden = True
    ROWS['fy'] = dict(r0=r0, ft=ft, c0=c0, ct=ct, s0=t3 + 2, slast=lst3, cat0=i1)
    widths(ws, dict({'A': 22, 'B': 14, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, TOT_COL: 15, 'K': 14}, **{c: 14 for c in CO_COLS[6:]}))
    ws.freeze_panes = 'B5'
    landscape(ws)
    helper(ws, 2, 'R', f'={i1 - 1}+MAX(1,MAX(P{i1}:P{i9}))', INT)
    ws.column_dimensions['R'].hidden = True
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$K$1:$K${i9},'{ws.title}'!$R$2)"


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last = 'R'
    title(ws, '="资金汇总（"&期间&"，"&范围&"的账户）"', last)
    note(ws, '每个资金账户一行（账户自己的币种）：月初余额＋本月收入－本月支出＋转入－转出＋平台账单／账单导入净额（钱包的结算、扣费）＝月末余额，跟资金台帐那个账户记到月末的'
             '余额一样；人民币余额＝月末余额×月末汇率（外币重估以后的）。最近对账＝【对账登记】这个账户到月末最后一次登记的余额和差额（我方－对方）。下面按主体加总（人民币）。',
         last, height=36)
    period_line(ws, 3, last)
    Z = lambda key: (lambda i, x: f'INDEX(zhd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '账户', 16, None, Z('name')),
            ('C', '主体', 14, None, lambda i, x: f'IF(INDEX(zhd_co,{i})=0,"",INDEX(gsd_clist,INDEX(zhd_co,{i})))'),
            ('D', '类型', 14, None, lambda i, x: f'IF(INDEX(zhd_type,{i})=0,"",{chooser(ACC_TYPES, f"INDEX(zhd_type,{i})")})'),
            ('E', '币种', 14, None, Z('curn')),                 # C..E also hold the 按主体 amounts below
            ('F', '月初余额', 14, MONEY, Z('bb')), ('G', '本月收入', 14, MONEY, Z('inc')), ('H', '本月支出', 14, MONEY, Z('out')),
            ('I', '转入', 13, MONEY, Z('tin')), ('J', '转出', 13, MONEY, Z('tout')), ('K', '平台账单\n导入净额', 13, MONEY, Z('bill')),
            ('L', '月末余额', 14, MONEY, Z('be')), ('M', '月末汇率', 9, FXF, Z('re')), ('N', '人民币余额\n（月末）', 15, MONEY, Z('ve')),
            ('O', '年初余额', 14, MONEY, Z('bs')),
            ('P', '最近对账日', 12, DATE, lambda i, x: nz_date(f'INDEX(zhd_ld,{i})')), ('Q', '对账单余额', 14, MONEY, Z('lthe')),
            ('R', '差额\n（我方－对方）', 13, MONEY, Z('ldiff'))]
    lst = listing(ws, 5, N_ACC, 'zhd_kk', cols, 'T', height=44, skip=1)
    for colx in 'ACDEFGHIJKLMOPQR':
        total(ws, 6, colx)
    total(ws, 6, 'B', '合计（人民币）')
    total(ws, 6, 'N', f'=SUM(N7:N{lst})', MONEY)
    cf_remind(ws, f'R7:R{lst}', 'ABS(N(R7))>0.005')
    t2 = lst + 2
    section(ws, t2, '按主体（所有账户，不管首页选的主体；人民币，外币按月末汇率）')
    for colx, h in (('B', '主体'), ('C', '月初人民币'), ('D', '月末人民币'), ('E', '其中外币账户')):
        head(ws, t2 + 1, colx, h)
    ws.row_dimensions[t2 + 1].height = 24
    for c in range(1, N_CO + 1):
        rr = t2 + 1 + c
        plain(ws, rr, 'B', f'=INDEX(gsd_clist,{c})&""')
        plain(ws, rr, 'C', f'=IF(B{rr}="","",SUMIFS(zhd_vb,zhd_co,{c}))', MONEY)
        plain(ws, rr, 'D', f'=IF(B{rr}="","",SUMIFS(zhd_ve,zhd_co,{c}))', MONEY)
        plain(ws, rr, 'E', f'=IF(B{rr}="","",SUMIFS(zhd_ve,zhd_co,{c},zhd_cur,">1"))', MONEY)
    ROWS['zb'] = dict(list0=7, last=lst, c0=t2 + 2)
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_area = f'A1:{last}{t2 + 1 + N_CO}'


# ===================================================================================== 外币汇兑
def build_whb(ws, r):
    last = 'K'
    title(ws, '="外币汇兑（"&期间&"，"&范围&"）"', last)
    note(ws, '① 这个月用的汇率（【月度汇率】：记账汇率＝这个月的交易折人民币用的，月末汇率＝月底重估用的）。② 每个外币账户、外币店铺（未结算）：月末原币余额×月末汇率＝'
             '人民币，跟账面人民币（每一笔按它那个月的汇率加起来）的差＝累计的未实现汇兑；本月、本年未实现＝累计的变化。③ 这个月实现的汇兑（资金台帐的结汇、换汇、'
             '跨币种回款）：内部转账＝对方人民币－本行人民币，店铺回款＝本行人民币－冲掉的店铺人民币（收益为正）。④ 每个主体的汇兑合计（收益为正）；利润表「汇兑损失」＝－合计。',
         last, height=60)
    period_line(ws, 3, last)
    section(ws, 5, '① 本月汇率（1 外币＝几元人民币）')
    heads(ws, 6, 'A', ['币种', '名称', '记账汇率', '月末汇率', '在用'], height=24)
    for k in range(2, N_CUR + 1):
        rr = 7 + k - 2
        g = lambda body: f'=IF(INDEX({r.cur("code")},{k})&""="","",{body})'
        plain(ws, rr, 'A', f'=INDEX({r.cur("code")},{k})&""')
        plain(ws, rr, 'B', f'=INDEX({r.cur("name")},{k})&""')
        plain(ws, rr, 'C', g(f'IF(本月序<1,"",N(INDEX({r.hl("b")},本月序,{k})))'), FXF)
        plain(ws, rr, 'D', g(f'IF(本月序<1,"",N(INDEX({r.hl("e")},MIN(本月序,最后月序号),{k})))'), FXF)
        plain(ws, rr, 'E', g(f'IF(N(INDEX({r.cur("used")},{k}))=1,"在用","")'))
    r2 = 7 + N_CUR - 1 + 1
    section(ws, r2, '② 外币账户、外币店铺（未结算）的月末重估')
    H = lambda key: (lambda i, x: f'INDEX(hdd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)),
            ('B', '类型', 10, None, lambda i, x: f'IF(INDEX(hdd_typ,{i})=1,"账户","店铺未结算")'),
            ('C', '名称', 18, None, H('name')),
            ('D', '主体', 10, None, lambda i, x: f'IF(INDEX(hdd_co,{i})=0,"",INDEX(gsd_clist,INDEX(hdd_co,{i}))&"")'),
            ('E', '币种', 7, None, lambda i, x: f'INDEX({r.cur("code")},MAX(1,INDEX(hdd_cur,{i})))&""'),
            ('F', '月末原币余额', 15, MONEY, H('bE')), ('G', '月末汇率', 10, FXF, H('rE')), ('H', '人民币\n（按月末汇率）', 15, MONEY, H('vE')),
            ('I', '账面人民币\n（重估以前）', 15, MONEY, H('kE')), ('J', '本月未实现', 14, MONEY, H('um')), ('K', '本年未实现', 14, MONEY, H('uy'))]
    lst2 = listing(ws, r2 + 1, HX_N(), 'hdd_kk', cols, 'M', height=44, skip=1)
    tr2 = r2 + 2
    for colx in 'ABCDEFG':
        total(ws, tr2, colx)
    total(ws, tr2, 'B', '合计')
    for colx in 'HIJK':
        total(ws, tr2, colx, f'=SUM({colx}{tr2 + 1}:{colx}{lst2})', MONEY)
    r3 = lst2 + 2
    section(ws, r3, f'③ 本月实现的汇兑（资金台帐，最多列 {N_FXL} 笔）')
    z = r.zj
    zc = lambda k: (lambda i, x: f'INDEX({z(k)},{i})')
    xcols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '日期', None, DATE, zc('date_u')),
             ('C', '账户', None, None, lambda i, x: f'INDEX({z("acct")},{i})&""'),
             ('D', '对方（账户或店铺）', None, None, lambda i, x: f'IF(N(INDEX({z("eff")},{i}))=10,INDEX({z("peer")},{i})&"",INDEX({z("store")},{i})&"")'),
             ('E', '摘要', None, None, lambda i, x: f'INDEX({z("memo")},{i})&""'),
             ('F', '原币', None, MONEY, zc('net')),
             ('G', '对方金额', None, MONEY, lambda i, x: f'IF(N(INDEX({z("eff")},{i}))=10,INDEX({z("pnet")},{i}),INDEX({z("samt")},{i}))'),
             ('H', '本行人民币', None, MONEY, zc('cnet')),
             ('I', '对方人民币', None, MONEY, lambda i, x: f'IF(N(INDEX({z("eff")},{i}))=10,INDEX({z("cpeer")},{i}),-INDEX({z("cstore")},{i}))'),
             ('J', '实现汇兑\n（收益为正）', None, MONEY, zc('fx')),
             ('K', '主体', None, None, lambda i, x: f'IF(N(INDEX({z("fxco")},{i}))=0,"",INDEX(gsd_clist,INDEX({z("fxco")},{i}))&"")')]
    lst3 = listing(ws, r3 + 1, N_FXL, 'dzd_kxr', xcols, 'N', height=36)
    r4 = lst3 + 2
    section(ws, r4, '④ 每个主体的汇兑（收益为正；利润表「汇兑损失（收益为负）」＝－合计）')
    heads(ws, r4 + 1, 'A', ['主体', '本月实现', '本月未实现', '本月合计', '本年实现', '本年未实现', '本年合计', '利润表汇兑损失\n（本月）',
                            '利润表汇兑损失\n（本年）'], height=36)
    c0 = r4 + 2
    for c in range(1, N_CO + 1):
        rr = c0 + c - 1
        plain(ws, rr, 'A', f'=INDEX(gsd_clist,{c})&""')
        g = lambda body: f'=IF(A{rr}="","",{body})'
        plain(ws, rr, 'B', g(f'SUMIFS(gsd_cl_fxr,gsd_c,{c},gsd_m,选月)'), MONEY)
        plain(ws, rr, 'C', g(f'SUMIFS(gsd_cl_fxu,gsd_c,{c},gsd_m,选月)'), MONEY)
        plain(ws, rr, 'D', g(f'B{rr}+C{rr}'), MONEY)
        plain(ws, rr, 'E', g(f'SUMIFS(gsd_cl_fxr,gsd_c,{c},gsd_m,"<="&选月)'), MONEY)
        plain(ws, rr, 'F', g(f'SUMIFS(gsd_cl_fxu,gsd_c,{c},gsd_m,"<="&选月)'), MONEY)
        plain(ws, rr, 'G', g(f'E{rr}+F{rr}'), MONEY)
        plain(ws, rr, 'H', g(f'SUMIFS(gsd_fx,gsd_c,{c},gsd_m,选月)'), MONEY)
        plain(ws, rr, 'I', g(f'SUMIFS(gsd_fx,gsd_c,{c},gsd_m,"<="&选月)'), MONEY)
    ct = c0 + N_CO
    total(ws, ct, 'A', '合计')
    for colx in 'BCDEFGHI':
        total(ws, ct, colx, f'=SUM({colx}{c0}:{colx}{ct - 1})', MONEY)
    ROWS['whb'] = dict(c0=7, l2=tr2 + 1, l2last=lst2, l3=r3 + 2, l3last=lst3, c4=c0, ct=ct)
    widths(ws, {'A': 14, 'B': 14, 'C': 20, 'D': 18, 'E': 18, 'F': 15, 'G': 14, 'H': 15, 'I': 15, 'J': 14, 'K': 14})
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:{last}{ct}'


def HX_N():
    return N_ACC + N_DP


# ===================================================================================== 发票汇总
def build_fph(ws, r):
    last = 'K'
    title(ws, '="发票汇总（"&期间&"，人民币）"', last)
    note(ws, '① 每个主体本月、本年开出的（销项）、收到的（进项）发票，和本年没开票的收入（净销售额－销项价税合计：网店很多订单不开票，报税时无票收入也要申报；'
             '跨境店铺的收入一般不开国内发票）。② 首页选的主体每个月。③ 供应商到月末要票的采购、收到的进项票、未收票（范围＝首页选的主体）。', last, height=36)
    period_line(ws, 3, last)
    f_ = r.fp
    section(ws, 5, '① 按主体')
    heads(ws, 6, 'A', ['主体', '本月销项\n价税合计', '本月进项\n价税合计', '本年销项金额', '本年销项税额', '本年销项\n价税合计', '本年进项金额',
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
        plain(ws, rr, 'B', f'=SUMIFS({f_("tot")},{f_("co_i")},主体准则,{f_("d_i")},1,{f_("mi")},{gm})', MONEY)
        plain(ws, rr, 'C', f'=SUMIFS({f_("tax")},{f_("co_i")},主体准则,{f_("d_i")},1,{f_("mi")},{gm})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({f_("tot")},{f_("co_i")},主体准则,{f_("d_i")},2,{f_("mi")},{gm})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({f_("tax")},{f_("co_i")},主体准则,{f_("d_i")},2,{f_("mi")},{gm})', MONEY)
        plain(ws, rr, 'F', f'=SUMIFS(gsd_rev,gsd_c,主体准则,gsd_m,{m})', MONEY)
        plain(ws, rr, 'G', f'=ROUND(F{rr}-B{rr},2)', MONEY)
    mt = m0 + 12
    total(ws, mt, 'A', '全年')
    for colx in 'BCDEFG':
        total(ws, mt, colx, f'=SUM({colx}{m0}:{colx}{mt - 1})', MONEY)
    t3 = mt + 2
    section(ws, t3, '③ 供应商未收票（到月末，范围＝首页选的主体）')
    W = lambda key: (lambda i, x: f'INDEX(wld_{key},{i})')
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '供应商', None, None, W('name')),
            ('C', '要票的采购（累计）', None, MONEY, W('npur')), ('D', '收到的进项票（累计）', None, MONEY, W('ivd')),
            ('E', '未收票（负数＝多收了）', None, MONEY, W('ninv'))]
    lst = listing(ws, t3 + 1, N_DW, 'wld_kki', cols, 'M', height=40)
    cf_remind(ws, f'E{t3 + 2}:E{lst}', f'N(E{t3 + 2})>0.005')
    ROWS['fph'] = dict(c0=7, ct=ct, m0=m0, mt=mt, s0=t3 + 2, slast=lst)
    widths(ws, {'A': 14, 'B': 15, 'C': 15, 'D': 15, 'E': 15, 'F': 15, 'G': 14, 'H': 14, 'I': 14, 'J': 15, 'K': 16})
    ws.freeze_panes = 'B5'
    landscape(ws)
    print_rows(ws, 'N', t3 + 1, 'wld_kki', last, lst)


# ===================================================================================== 使用说明
def build_sm(ws, r):
    title(ws, f'{CO} · 使用说明（录入本＋报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide109.GUIDE:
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
