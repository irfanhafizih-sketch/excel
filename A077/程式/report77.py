"""Build A077-2_报表本.xlsx sheets (ext=True: '[1]Sheet' links to the entry book; ext=False: local refs for testing)."""
from openpyxl.worksheet.hyperlink import Hyperlink
from rbase77 import *
from ledger77 import ROWS, build_ledger, _bs, km, km_month
import guide77

N_CUST, N_SUP = 400, 150             # helper rows: all customers / suppliers
N_SHOW_C, N_SHOW_S = 150, 100        # shown on the monthly summaries (only the ones with balances or activity)
N_EMP = 80
YM_M = lambda m: f'选年*100+{m}'
NEXT_JAN = '选年*100+101'


def build_report(wb, ext):
    NAMES.clear()
    ROWS.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    home_names(wb, s[HOME], r)
    build_ledger(s, r)
    _lr(s[LR], r)
    _fy(s[FY], r)
    _sum_ar(s[YS], r)
    _sum_ap(s[YF], r)
    _jkb(s[JKB], r)
    _bs(s[BS], r)
    _stmt(s[KD], r, 'c')
    _stmt(s[GDD], r, 's')
    _fp(s[FP], r)
    _xz(s[XZ], r)
    _zc(s[ZC], r)
    _cx(s[CX], r)
    _zy(s[ZY], r)
    guide77.build_guide(s[SM])
    _home(s[HOME], r)
    for n in (YJ, FL):
        s[n].sheet_state = 'hidden'
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def kth(r, key_expr, field):
    """value of 科目表 column `field` at the row whose 属性键 equals key_expr."""
    return f'IFERROR(INDEX({r.sub(field)},MATCH({key_expr},{r.sub("attrkey")},0))&"","")'


# ===================================================================================== 利润表
N_INC, N_COGS, N_MFG, N_EXP, N_TAX = 10, 10, 10, 40, 6


def _lr(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    title(ws, f'{CO} 利润表（利润分配汇总表格式，按月；年份见首页）', 'R')
    note(ws, '数来自科目余额表（资金台帐的凭证＋每月自动转账凭证）。收入：主营业务收入（销售对账：不开票、开票、开票税点）＋营业外收入。'
             '成本：主营业务成本（有成本明细的月份按成本明细，没有就按本月采购＋直接付的生产成本；年度盘点差额也在这）＋制造费用（工资表计提的工资、水电、房租、生产设备折旧）。'
             '费用：管理、财务、交通、车间、业务费用和税金。本月利润＝收入－成本－费用（已经扣了折旧）；最下面是原来利润分配汇总表的算法（加回折旧、扣买设备付款）做参考。', 'R', height=60)
    widths(ws, {'A': 6, 'B': 14, 'C': 22, 'P': 13, 'Q': 9, 'R': 4})
    for c in MONTHS:
        ws.column_dimensions[c].width = 11
    ws.freeze_panes = 'D5'
    heads(ws, 4, 'A', ['类', '科目', '明细'])
    months_head(ws, 4, 'D')
    head(ws, 4, 'P', '本年累计'); head(ws, 4, 'Q', '占收入%')
    ws.row_dimensions[4].height = 30
    row = 5
    inc_row = 5 + N_INC + 1           # 收入合计 row

    def line(label_a, b, c_, fn, kind='auto', pct=True):
        nonlocal row
        put = total if kind == 'total' else auto
        if kind == 'total':
            total(ws, row, 'A', label_a); total(ws, row, 'B', b); total(ws, row, 'C', c_)
        else:
            plain(ws, row, 'A', label_a); auto(ws, row, 'B', b); auto(ws, row, 'C', c_)
        for m, cl in enumerate(MONTHS, 1):
            put(ws, row, cl, fn(cl, m), MONEY)
        put(ws, row, 'P', f'=SUM(D{row}:O{row})', MONEY)
        put(ws, row, 'Q', f'=IF(N($P${inc_row})=0,"",P{row}/$P${inc_row})' if pct else None, PCT)
        row += 1
        return row - 1

    def by_key(label, attr, n, sign):
        for k in range(1, n + 1):
            key = f'"{attr}#{k}"'
            rr = row
            helper(ws, rr, 'S', f'=IFERROR(MATCH({kth(r, key, "key")},{km("P", 2)},0),"")', INT)
            line(label if k == 1 else '', f'={kth(r, key, "gl")}', f'={kth(r, key, "det")}',
                 lambda c, m, rr=rr: f'=IF($S{rr}="",0,{"-" if sign < 0 else ""}INDEX({km_month(m)},$S{rr}))')

    nodet = lambda attrs, sign: (lambda c, m: '=' + ('-(' if sign < 0 else '(') + '+'.join(
        f'SUMIFS({zj("out")},{zj("attr")},"{a}",{zj("peer_det")},"",{zj("ym")},{YM_M(m)})'
        f'-SUMIFS({zj("inc")},{zj("attr")},"{a}",{zj("peer_det")},"",{zj("ym")},{YM_M(m)})' for a in attrs) + ')')
    r0 = row
    by_key('收入', '收入', N_INC, -1)
    line('', '（只选了科目）', '没选明细的收入', nodet(['收入'], -1))
    ROWS['lr_inc'] = line('收入合计', '', '', lambda c, m: f'=SUM({c}{r0}:{c}{row - 1})', 'total')
    assert ROWS['lr_inc'] == inc_row
    r1 = row
    by_key('成本', '营业成本', N_COGS, 1)
    by_key('', '制造费用', N_MFG, 1)
    line('', '（只选了科目）', '没选明细的制造费用', nodet(['制造费用'], 1))
    ROWS['lr_cost'] = line('成本合计', '', '', lambda c, m: f'=SUM({c}{r1}:{c}{row - 1})', 'total')
    ROWS['lr_gross'] = line('毛利', '', '收入合计－成本合计', lambda c, m: f'={c}{ROWS["lr_inc"]}-{c}{ROWS["lr_cost"]}', 'total')
    r2 = row
    by_key('费用', '费用', N_EXP, 1)
    by_key('', '税费', N_TAX, 1)
    line('', '（只选了科目）', '没选明细的费用、税费', nodet(['费用', '税费'], 1))
    ROWS['lr_exp'] = line('费用合计', '', '', lambda c, m: f'=SUM({c}{r2}:{c}{row - 1})', 'total')
    ROWS['lr_profit'] = line('本月利润', '', '毛利－费用合计（净利润）', lambda c, m: f'={c}{ROWS["lr_gross"]}-{c}{ROWS["lr_exp"]}', 'total')
    cf_bad(ws, f'D{ROWS["lr_profit"]}:P{ROWS["lr_profit"]}', f'D{ROWS["lr_profit"]}<0')
    row += 1
    section(ws, row, '参考（不计入上面的利润）')
    row += 1
    dep_key = lambda gl: f'IFERROR(INDEX({{m}},MATCH("{gl}|折旧摊销",{km("P", 2)},0)),0)'
    ROWS['lr_dep'] = line('参考', '折旧摊销', '本月计提（已含在成本费用）',
                          lambda c, m: '=' + '+'.join(dep_key(g).format(m=km_month(m)) for g in ('制造费用', '管理费用')), pct=False)
    ROWS['lr_asset'] = line('', '买设备付款', '资金台帐（现金流量＝资产）',
                            lambda c, m: f'=-SUMIFS({zj("cash")},{zj("cf")},"资产",{zj("cash")},"<0",{zj("ym")},{YM_M(m)})', pct=False)
    ROWS['lr_old'] = line('', '原来的算法', '本月利润＋折旧摊销－买设备付款',
                          lambda c, m: f'={c}{ROWS["lr_profit"]}+{c}{ROWS["lr_dep"]}-{c}{ROWS["lr_asset"]}', pct=False)
    ROWS['lr_purchase'] = line('核对', '采购入账', '本月采购（应付，含退货调整）',
                               lambda c, m: f'=SUMIFS({r.cg("amt")},{r.cg("ym")},{YM_M(m)})', pct=False)
    ROWS['lr_cb'] = line('', '成本明细', '本月录的成本（没录＝按采购结转）',
                         lambda c, m: f'=SUMIFS({r.cb("amt")},{r.cb("ym")},{YM_M(m)})', pct=False)
    row += 1
    ws.merge_cells(f'A{row}:C{row}')
    plain(ws, row, 'A', '="核对：1～"&选月&"月利润－科目余额表本年利润（应为 0）"')
    auto(ws, row, 'D', f'=ROUND(SUM(OFFSET($D${ROWS["lr_profit"]},0,0,1,选月))+SUMIFS({km("AA", 1)},{km("S", 1)},1),2)', MONEY)
    cf_bad(ws, f'D{row}', f'ABS(D{row})>=0.01')
    ROWS['lr_check'] = row
    ws.column_dimensions['S'].hidden = True


# ===================================================================================== 费用汇总
def _fy(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    title(ws, f'{CO} 费用汇总（按明细科目、总帐科目 × 月，年份见首页）', 'Q')
    note(ws, '来自科目余额表：属性是制造费用、费用、税费的科目每月发生额（含工资表计提的工资、折旧摊销、计提的利息）。'
             '制造费用在利润表算进成本，费用、税费算费用，这里分开小计。只选了科目没选明细的单独一行。新增科目只要在基础资料科目表加一行、选好属性，这里自动多一行。', 'Q', height=48)
    widths(ws, {'A': 8, 'B': 14, 'C': 22, 'P': 13, 'Q': 9, 'S': 4})
    for c in MONTHS:
        ws.column_dimensions[c].width = 11
    ws.freeze_panes = 'D5'
    section(ws, 3, '一、按明细科目')
    heads(ws, 4, 'A', ['属性', '总帐科目', '明细科目'])
    months_head(ws, 4, 'D'); head(ws, 4, 'P', '全年'); head(ws, 4, 'Q', '占比')
    blocks = [('制造费用', N_MFG, ['制造费用']), ('费用', N_EXP, None), ('税费', N_TAX, ['费用', '税费'])]
    row, subtotals = 5, []
    for attr, n, nodet in blocks:
        for k in range(1, n + 1):
            key = f'"{attr}#{k}"'
            auto(ws, row, 'A', attr if k == 1 else '')
            auto(ws, row, 'B', f'={kth(r, key, "gl")}')
            auto(ws, row, 'C', f'={kth(r, key, "det")}')
            helper(ws, row, 'S', f'=IFERROR(MATCH({kth(r, key, "key")},{km("P", 2)},0),"")', INT)
            for m, c in enumerate(MONTHS, 1):
                auto(ws, row, c, f'=IF($S{row}="",0,INDEX({km_month(m)},$S{row}))', MONEY)
            row += 1
        if nodet:
            plain(ws, row, 'A'); plain(ws, row, 'B', '（只选了科目）')
            plain(ws, row, 'C', '没选明细的' + '、'.join(nodet))
            for m, c in enumerate(MONTHS, 1):
                auto(ws, row, c, '=' + '+'.join(f'SUMIFS({zj("out")},{zj("attr")},"{a}",{zj("peer_det")},"",{zj("ym")},{YM_M(m)})'
                                                 f'-SUMIFS({zj("inc")},{zj("attr")},"{a}",{zj("peer_det")},"",{zj("ym")},{YM_M(m)})'
                                                 for a in nodet), MONEY)
            row += 1
        if attr == '费用':
            continue
        label = '制造费用小计（利润表算进成本）' if attr == '制造费用' else '费用、税费小计（利润表的费用合计）'
        subtotals.append((row, label))
        row += 1
    s1, s2 = subtotals[0][0], subtotals[1][0]
    grand = s2 + 1
    for rr in range(5, s2):
        if rr == s1:
            continue
        auto(ws, rr, 'P', f'=SUM(D{rr}:O{rr})', MONEY)
        auto(ws, rr, 'Q', f'=IF(N($P${grand})=0,"",P{rr}/$P${grand})', PCT)
    for (rr, label), lo in ((subtotals[0], 5), (subtotals[1], s1 + 1)):
        total(ws, rr, 'A'); total(ws, rr, 'B', label); total(ws, rr, 'C')
        for c in MONTHS + ['P']:
            total(ws, rr, c, f'=SUM({c}{lo}:{c}{rr - 1})', MONEY)
        total(ws, rr, 'Q', f'=IF(N($P${grand})=0,"",P{rr}/$P${grand})', PCT)
    total(ws, grand, 'A'); total(ws, grand, 'B', '合计'); total(ws, grand, 'C')
    for c in MONTHS + ['P']:
        total(ws, grand, c, f'={c}{s1}+{c}{s2}', MONEY)
    total(ws, grand, 'Q', f'=IF(N($P${grand})=0,"",1)', PCT)
    ROWS['fy_mfg'], ROWS['fy_exp'], ROWS['fy_total'] = s1, s2, grand
    # ---- 二、按总帐科目
    t = grand + 2
    section(ws, t, '二、按总帐科目')
    heads(ws, t + 1, 'A', ['', '总帐科目', ''])
    months_head(ws, t + 1, 'D'); head(ws, t + 1, 'P', '全年'); head(ws, t + 1, 'Q', '占比')
    g0, n_gl = t + 2, 20
    g_tot = g0 + n_gl
    for k in range(1, n_gl + 1):
        rr = g0 + k - 1
        auto(ws, rr, 'A', '')
        auto(ws, rr, 'B', f'=IFERROR(INDEX({r.sub("gl")},MATCH({k},{r.sub("expglseq")},0))&"","")')
        auto(ws, rr, 'C', '')
        for m, c in enumerate(MONTHS, 1):
            auto(ws, rr, c, f'=IF($B{rr}="",0,SUMIFS({km_month(m)},{km("N", 2)},$B{rr})'
                            f'+SUMIFS({zj("out")},{zj("gl")},$B{rr},{zj("peer_det")},"",{zj("ym")},{YM_M(m)})'
                            f'-SUMIFS({zj("inc")},{zj("gl")},$B{rr},{zj("peer_det")},"",{zj("ym")},{YM_M(m)}))', MONEY)
        auto(ws, rr, 'P', f'=SUM(D{rr}:O{rr})', MONEY)
        auto(ws, rr, 'Q', f'=IF(N($P${g_tot})=0,"",P{rr}/$P${g_tot})', PCT)
    total(ws, g_tot, 'A'); total(ws, g_tot, 'B', '合计'); total(ws, g_tot, 'C')
    for c in MONTHS + ['P']:
        total(ws, g_tot, c, f'=SUM({c}{g0}:{c}{g_tot - 1})', MONEY)
    total(ws, g_tot, 'Q')
    plain(ws, g_tot + 1, 'B', '核对：跟一相差'); plain(ws, g_tot + 1, 'C', '（应为 0）')
    for c in MONTHS + ['P']:
        auto(ws, g_tot + 1, c, f'=ROUND({c}{g_tot}-{c}{grand},2)', MONEY)
    cf_bad(ws, f'D{g_tot + 1}:P{g_tot + 1}', f'ABS(D{g_tot + 1})>=0.01')
    ROWS['fy_check'] = g_tot + 1
    ws.column_dimensions['S'].hidden = True


# ===================================================================================== 应收／应付汇总表（按月份）
def _party_helper(ws, r, kind, n, c0):
    """hidden helper block (all customers / suppliers): name, 年初余额, 月末余额, active, running index.
    returns dict of column letters."""
    cols = {k: get_column_letter(col(c0) + i) for i, k in enumerate(('name', 'start', 'end', 'act', 'seq', 'open'))}
    zj = r.zj
    seq = r.pty('cseq' if kind == 'c' else 'sseq')
    for k, t in (('name', '单位'), ('start', '年初余额'), ('end', '月末余额'), ('act', '本年有数'), ('seq', '序'), ('open', '期初（基础资料）')):
        head(ws, 5, cols[k], t, helper=True)
    for k in range(1, n + 1):
        row = 5 + k
        C = lambda key: f'{cols[key]}{row}'
        pos = f'MATCH({k},{seq},0)'
        helper(ws, row, cols['name'], f'=IFERROR(INDEX({r.pty("name")},{pos})&"","")')
        nmref = C('name')
        if kind == 'c':
            helper(ws, row, cols['open'], f'=IF({nmref}="",0,N(INDEX({r.pty("ar0")},{pos})))', MONEY)
            bal = lambda crit, zcrit: (f'{C("open")}+SUMIFS({r.xs("amt")},{r.xs("cust")},{nmref}{crit})+SUMIFS({r.xs("taxpt")},{r.xs("cust")},{nmref}{crit})'
                                       f'-SUMIFS({zj("inc")},{zj("party")},{nmref},{zj("gl")},"应收账款"{zcrit})+SUMIFS({zj("out")},{zj("party")},{nmref},{zj("gl")},"应收账款"{zcrit})')
            xym = r.xs('ym')
            act = (f'COUNTIFS({r.xs("cust")},{nmref},{xym},c_ge,{xym},"<="&({NEXT_JAN}))'
                   f'+COUNTIFS({zj("party")},{nmref},{zj("gl")},"应收账款",{zj("ym")},c_ge,{zj("ym")},"<="&({NEXT_JAN}))')
        else:
            helper(ws, row, cols['open'], f'=IF({nmref}="",0,N(INDEX({r.pty("ap0")},{pos})))', MONEY)
            bal = lambda crit, zcrit: (f'{C("open")}+SUMIFS({r.cg("amt")},{r.cg("sup")},{nmref}{crit})'
                                       f'-SUMIFS({zj("out")},{zj("party")},{nmref},{zj("gl")},"应付账款"{zcrit})+SUMIFS({zj("inc")},{zj("party")},{nmref},{zj("gl")},"应付账款"{zcrit})')
            cym = r.cg('ym')
            act = (f'COUNTIFS({r.cg("sup")},{nmref},{cym},c_ge,{cym},"<="&({NEXT_JAN}))'
                   f'+COUNTIFS({zj("party")},{nmref},{zj("gl")},"应付账款",{zj("ym")},c_ge,{zj("ym")},"<="&({NEXT_JAN}))')
        src_ym = r.xs('ym') if kind == 'c' else r.cg('ym')
        helper(ws, row, cols['start'], f'=IF({nmref}="",0,{bal(f",{src_ym},c_lty", f",{zj("ym")},c_lty")})', MONEY)
        helper(ws, row, cols['end'], f'=IF({nmref}="",0,{bal(f",{src_ym},c_le", f",{zj("ym")},c_le")})', MONEY)
        helper(ws, row, cols['act'], f'=IF({nmref}="",0,IF(OR(ABS({C("start")})>=0.005,ABS({C("end")})>=0.005,{act}>0),1,0))', INT)
        helper(ws, row, cols['seq'], f'=IF({C("act")}=1,COUNTIF(${cols["act"]}$6:{cols["act"]}{row},1),"")', INT)
    for c in cols.values():
        ws.column_dimensions[c].hidden = True
    rng = {k: f'${c}$6:${c}${5 + n}' for k, c in cols.items()}
    return rng


def _sum_ar(ws, r):
    _sum_party(ws, r, 'c')


def _sum_ap(ws, r):
    _sum_party(ws, r, 's')


def _sum_party(ws, r, kind):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    is_c = kind == 'c'
    n_all, n_show = (N_CUST, N_SHOW_C) if is_c else (N_SUP, N_SHOW_S)
    who = '客户' if is_c else '供应商'
    last_col = 'W' if is_c else 'V'
    ws.merge_cells(f'A1:{last_col}1')
    c = ws['A1']
    c.value = f'=选年&"年 "&公司名&" {"应收账款" if is_c else "供应商应付"}汇总表（按月份）"'
    c.font, c.fill, c.alignment = F_TITLE, FILL_TITLE, A_VC
    ws.row_dimensions[1].height = 26
    if is_c:
        note(ws, '每个客户三行：应收产值（销售对账的销售，含开票税点；期初＝年初还欠的）、已开发票（销项发票价税合计）、已收款（收到公帐账户的）。'
                 '少收累计＝本年的退货、调整（让价、少收）；个人已收＝收到私帐、个人代付账户的。未收金额＝本年合计－已收款－少收－个人已收（到年底）；'
                 '次年1月单独一列，最后一列是算上次年1月的未收。只列有余额或本年有数的客户；更细的看「客户对帐单」。', last_col, height=60)
        heads(ws, 4, 'A', ['客户名称', '项目', '期初'])
    else:
        note(ws, '每个供应商三行：应付（采购入账，上年未付＝年初还欠的）、已收发票（进项发票价税合计）、已付（资金台帐付的）。'
                 '少付和调帐＝本年的退货、调整；未付＝本年合计－已付－少付和调帐（到年底）；次年1月单独一列，最后是算上次年1月的未付。'
                 '已收发票那行最后一列是「未收票」（要开票的采购－已收发票，累计）。只列有余额或本年有数的供应商；更细的看「供应商对帐单」。', last_col, height=60)
        heads(ws, 4, 'A', ['供应商', '项目', '上年未付'])
    plain(ws, 3, 'A', '单位：RMB')
    months_head(ws, 4, 'D')
    head(ws, 4, 'P', '="次年1月"&CHAR(10)&"（"&(选年+1)&"年1月）"')
    if is_c:
        heads(ws, 4, 'Q', ['本年合计', '少收累计', '个人已收', '未收金额\n（到年底）', '算上次年1月\n的未收', '未开票\n（累计）', '状态'], height=36)
    else:
        heads(ws, 4, 'Q', ['本年合计', '少付和调帐', '未付\n（到年底）', '算上次年1月\n的未付', '未收票\n（累计）', '状态'], height=36)
    widths(ws, {'A': 16, 'B': 9, 'C': 12, 'P': 11, 'Q': 13, 'R': 11, 'S': 11, 'T': 13, 'U': 13, 'V': 12, 'W': 9})
    for c in MONTHS:
        ws.column_dimensions[c].width = 10.5
    ws.freeze_panes = 'C6'
    H = _party_helper(ws, r, kind, n_all, 'AA')
    labels = ['应收产值', '已开发票', '已收款'] if is_c else ['应付', '已收发票', '已付']
    # totals block rows 6..8
    tot0 = 6
    for i, lab in enumerate(labels):
        row = tot0 + i
        total(ws, row, 'A', '合计' if i == 0 else ''); total(ws, row, 'B', lab)
        for c in ['C'] + MONTHS + ['P', 'Q']:
            total(ws, row, c, f'=SUMIFS({c}$10:{c}${9 + 3 * n_show},$B$10:$B${9 + 3 * n_show},"{lab}")', MONEY)
        for c in (['R', 'S', 'T', 'U', 'V'] if is_c else ['R', 'S', 'T', 'U']):
            total(ws, row, c, f'=SUM({c}$10:{c}${9 + 3 * n_show})' if i == 0 else None, MONEY)
        total(ws, row, last_col)
    c = ws.cell(9, 1, f'=IF(MAX({H["seq"]})>{n_show},"有 "&MAX({H["seq"]})&" 家，这里只列前 {n_show} 家","共 "&N(MAX({H["seq"]}))&" 家")')
    c.font = F_WARN
    # blocks
    pub = lambda p: f',{zj("pub")},"{p}"'
    for k in range(1, n_show + 1):
        r1 = 10 + 3 * (k - 1)
        rows3 = (r1, r1 + 1, r1 + 2)
        ws.merge_cells(f'A{r1}:A{r1 + 2}')
        nm_ = f'$A${r1}'
        auto(ws, r1, 'A', f'=IFERROR(INDEX({H["name"]},MATCH({k},{H["seq"]},0)),"")')
        auto(ws, r1 + 1, 'A'); auto(ws, r1 + 2, 'A')
        for i, lab in enumerate(labels):
            auto(ws, rows3[i], 'B', f'=IF({nm_}="","","{lab}")')
        g = f'{nm_}=""'
        pos = f'MATCH({nm_},{H["name"]},0)'
        mcols = [(c, YM_M(m)) for m, c in enumerate(MONTHS, 1)] + [('P', NEXT_JAN)]
        if is_c:
            for c, ym in mcols:
                ymc = f',{r.xs("ym")},{ym}'
                auto(ws, r1, c, f'=IF({g},0,SUMIFS({r.xs("amt")},{r.xs("cust")},{nm_},{r.xs("knd")},"销售"{ymc})+SUMIFS({r.xs("taxpt")},{r.xs("cust")},{nm_}{ymc}))', MONEY)
                auto(ws, r1 + 1, c, f'=IF({g},0,SUMIFS({r.fx("gross")},{r.fx("party")},{nm_},{r.fx("counted")},"是",{r.fx("ym")},{ym}))', MONEY)
                zc = f',{zj("party")},{nm_},{zj("gl")},"应收账款",{zj("ym")},{ym}'
                auto(ws, r1 + 2, c, f'=IF({g},0,SUMIFS({zj("inc")}{zc}{pub("公帐")})-SUMIFS({zj("out")}{zc}{pub("公帐")}))', MONEY)
            auto(ws, r1, 'C', f'=IF({g},0,INDEX({H["start"]},{pos}))', MONEY)
            auto(ws, r1 + 1, 'C'); auto(ws, r1 + 2, 'C')
            yr = f',{r.xs("ym")},c_ge,{r.xs("ym")},"<="&(选年*100+12)'
            zyr = f',{zj("party")},{nm_},{zj("gl")},"应收账款",{zj("ym")},c_ge,{zj("ym")},"<="&(选年*100+12)'
            auto(ws, r1, 'Q', f'=C{r1}+SUM(D{r1}:O{r1})', MONEY)
            auto(ws, r1 + 1, 'Q', f'=SUM(D{r1 + 1}:O{r1 + 1})', MONEY)
            auto(ws, r1 + 2, 'Q', f'=SUM(D{r1 + 2}:O{r1 + 2})', MONEY)
            less = lambda yc: (f'-SUMIFS({r.xs("amt")},{r.xs("cust")},{nm_},{r.xs("knd")},"退货"{yc})'
                               f'-SUMIFS({r.xs("amt")},{r.xs("cust")},{nm_},{r.xs("knd")},"调整"{yc})')
            auto(ws, r1, 'R', f'=IF({g},0,{less(yr)})', MONEY)
            auto(ws, r1, 'S', f'=IF({g},0,SUMIFS({zj("inc")}{zyr}{pub("私帐")})-SUMIFS({zj("out")}{zyr}{pub("私帐")}))', MONEY)
            auto(ws, r1, 'T', f'=IF({g},0,Q{r1}-Q{r1 + 2}-R{r1}-S{r1})', MONEY)
            nj = f',{r.xs("ym")},{NEXT_JAN}'
            znj = f',{zj("party")},{nm_},{zj("gl")},"应收账款",{zj("ym")},{NEXT_JAN},{zj("pub")},"私帐"'
            auto(ws, r1, 'U', f'=IF({g},0,T{r1}+P{r1}-P{r1 + 2}{less(nj)}-(SUMIFS({zj("inc")}{znj})-SUMIFS({zj("out")}{znj})))', MONEY)
            end_ = f',{r.xs("ym")},"<="&(选年*100+12)'
            auto(ws, r1, 'V', f'=IF({g},0,N(INDEX({r.pty("uninv_s0")},MATCH({nm_},{r.pty("name")},0)))+SUMIFS({r.xs("amt")},{r.xs("cust")},{nm_},{r.xs("inv")},"是"{end_})'
                              f'-SUMIFS({r.fx("gross")},{r.fx("party")},{nm_},{r.fx("counted")},"是",{r.fx("ym")},"<="&(选年*100+12)))', MONEY)
            auto(ws, r1, 'W', f'=IF({g},"",IF(T{r1}>0.005,"欠款",IF(T{r1}<-0.005,"多收／预收","结清")))')
            for c in 'RSTUVW':
                ws.merge_cells(f'{c}{r1}:{c}{r1 + 2}')
                auto(ws, r1 + 1, c); auto(ws, r1 + 2, c)
        else:
            for c, ym in mcols:
                ymc = f',{r.cg("ym")},{ym}'
                auto(ws, r1, c, f'=IF({g},0,SUMIFS({r.cg("amt")},{r.cg("sup")},{nm_},{r.cg("knd")},"采购"{ymc}))', MONEY)
                auto(ws, r1 + 1, c, f'=IF({g},0,SUMIFS({r.jx("gross")},{r.jx("party")},{nm_},{r.jx("counted")},"是",{r.jx("ym")},{ym}))', MONEY)
                zc = f',{zj("party")},{nm_},{zj("gl")},"应付账款",{zj("ym")},{ym}'
                auto(ws, r1 + 2, c, f'=IF({g},0,SUMIFS({zj("out")}{zc})-SUMIFS({zj("inc")}{zc}))', MONEY)
            auto(ws, r1, 'C', f'=IF({g},0,INDEX({H["start"]},{pos}))', MONEY)
            auto(ws, r1 + 1, 'C'); auto(ws, r1 + 2, 'C')
            yr = f',{r.cg("ym")},c_ge,{r.cg("ym")},"<="&(选年*100+12)'
            auto(ws, r1, 'Q', f'=C{r1}+SUM(D{r1}:O{r1})', MONEY)
            auto(ws, r1 + 1, 'Q', f'=SUM(D{r1 + 1}:O{r1 + 1})', MONEY)
            auto(ws, r1 + 2, 'Q', f'=SUM(D{r1 + 2}:O{r1 + 2})', MONEY)
            less = lambda yc: (f'-SUMIFS({r.cg("amt")},{r.cg("sup")},{nm_},{r.cg("knd")},"退货"{yc})'
                               f'-SUMIFS({r.cg("amt")},{r.cg("sup")},{nm_},{r.cg("knd")},"调整"{yc})')
            auto(ws, r1, 'R', f'=IF({g},0,{less(yr)})', MONEY)
            auto(ws, r1, 'S', f'=IF({g},0,Q{r1}-Q{r1 + 2}-R{r1})', MONEY)
            nj = f',{r.cg("ym")},{NEXT_JAN}'
            auto(ws, r1, 'T', f'=IF({g},0,S{r1}+P{r1}-P{r1 + 2}{less(nj)})', MONEY)
            end_ = f',{r.cg("ym")},"<="&(选年*100+12)'
            auto(ws, r1, 'U', f'=IF({g},0,N(INDEX({r.pty("uninv_p0")},MATCH({nm_},{r.pty("name")},0)))+SUMIFS({r.cg("amt")},{r.cg("sup")},{nm_},{r.cg("inv")},"是"{end_})'
                              f'-SUMIFS({r.jx("gross")},{r.jx("party")},{nm_},{r.jx("counted")},"是",{r.jx("ym")},"<="&(选年*100+12)))', MONEY)
            auto(ws, r1, 'V', f'=IF({g},"",IF(S{r1}>0.005,"欠款",IF(S{r1}<-0.005,"多付／预付","结清")))')
            for c in 'RSTUV':
                ws.merge_cells(f'{c}{r1}:{c}{r1 + 2}')
                auto(ws, r1 + 1, c); auto(ws, r1 + 2, c)
        for rr in rows3:
            for cc in range(1, col(last_col) + 1):
                ws.cell(rr, cc).border = BORDER
    # BS parts (all parties, at 月末 and 年初): Σ positive, Σ negative, Σ all
    base = 3 + 0
    key = 'ys' if is_c else 'yf'
    head(ws, 2, 'AH', 'BS', helper=True)
    for i, (part, when, f) in enumerate((('pos', 'end', f'=SUMIF({H["end"]},">0")'), ('neg', 'end', f'=SUMIF({H["end"]},"<0")'),
                                         ('all', 'end', f'=SUM({H["end"]})'), ('pos', 'start', f'=SUMIF({H["start"]},">0")'),
                                         ('neg', 'start', f'=SUMIF({H["start"]},"<0")'), ('all', 'start', f'=SUM({H["start"]})'))):
        rr = 6 + i
        helper(ws, rr, 'AI', f'{part}_{when}'); helper(ws, rr, 'AJ', f, MONEY)
        ROWS[f'{key}_{part}_{when}'] = f'$AJ${rr}'
    for c in ('AH', 'AI', 'AJ'):
        ws.column_dimensions[c].hidden = True
    ROWS[f'{key}_tot'] = tot0


# ===================================================================================== 客户／供应商对帐单
N_SL, N_SZ = 400, 100


def _stmt(ws, r, kind):
    ws.sheet_properties.tabColor = TAB_GREEN
    ws.sheet_view.showGridLines = False
    is_c = kind == 'c'
    zj, xs, cg = r.zj, r.xs, r.cg
    widths(ws, {'A': 12, 'B': 12, 'C': 12, 'D': 22, 'E': 10, 'F': 11, 'G': 10, 'H': 12, 'I': 12, 'J': 12, 'K': 2})
    ws.merge_cells('A1:J1'); ws.merge_cells('A2:J2')
    c = ws['A1']; c.value = '=公司名'; c.font = Font(name=FONT, size=14, bold=True); c.alignment = Alignment(horizontal='center')
    c = ws['A2']; c.value = '对帐清单'; c.font = Font(name=FONT, size=13, bold=True); c.alignment = Alignment(horizontal='center')
    plain(ws, 3, 'A', '客户：' if is_c else '供应商：')
    ws.merge_cells('B3:D3')
    inp(ws, 3, 'B'); inp(ws, 3, 'C'); inp(ws, 3, 'D')
    dv_list(ws, '=L_选客户' if is_c else '=L_选供应商', 'B3')
    ppos = f'MATCH($B$3,{r.pty("name")},0)'
    rate_txt = f'"（税点 "&TEXT(N(INDEX({r.pty("rate")},{ppos})),"0%")&"）"' if is_c else '""'
    plain(ws, 3, 'E', f'=IF($B$3="","",IFERROR(IF(INDEX({r.pty("inv")},{ppos})="是","开票"&{rate_txt},""),"不在往来单位"))')
    plain(ws, 3, 'G', '期间：从'); inp(ws, 3, 'H', '=DATE(选年,1,1)', DATE); plain(ws, 3, 'I', '到'); inp(ws, 3, 'J', '=DATE(选年,12,31)', DATE)
    sel, d0, d1 = '$B$3', '$H$3', '$J$3'
    gl = '应收账款' if is_c else '应付账款'
    rec = lambda crit: (f'SUMIFS({zj("inc")},{zj("party")},{sel},{zj("gl")},"{gl}"{crit})-SUMIFS({zj("out")},{zj("party")},{sel},{zj("gl")},"{gl}"{crit})')
    before = lambda rng: f',{rng},"<"&{d0}'
    within = lambda rng: f',{rng},">="&{d0},{rng},"<="&{d1}'
    pos = f'MATCH({sel},{r.pty("name")},0)'
    if is_c:
        boxes = [('期初欠款（开始日前）', f'=IF({sel}="",0,IFERROR(N(INDEX({r.pty("ar0")},{pos})),0)+SUMIFS({xs("amt")},{xs("cust")},{sel}{before(xs("date"))})'
                                         f'+SUMIFS({xs("taxpt")},{xs("cust")},{sel}{before(xs("date"))})-({rec(before(zj("date")))}))'),
                 ('本期销售（含退货调整）', f'=IF({sel}="",0,SUMIFS({xs("amt")},{xs("cust")},{sel}{within(xs("date"))}))'),
                 ('本期应收税点', f'=IF({sel}="",0,SUMIFS({xs("taxpt")},{xs("cust")},{sel}{within(xs("date"))}))'),
                 ('本期收款', f'=IF({sel}="",0,{rec(within(zj("date")))})'),
                 ('期末欠款', '=A5+C5+E5-G5')]
    else:
        pay = lambda crit: f'-({rec(crit)})'
        boxes = [('期初欠款（开始日前）', f'=IF({sel}="",0,IFERROR(N(INDEX({r.pty("ap0")},{pos})),0)+SUMIFS({cg("amt")},{cg("sup")},{sel}{before(cg("date"))}){pay(before(zj("date")))})'),
                 ('本期采购（含退货调整）', f'=IF({sel}="",0,SUMIFS({cg("amt")},{cg("sup")},{sel}{within(cg("date"))}))'),
                 ('', None),
                 ('本期付款', f'=IF({sel}="",0,-({rec(within(zj("date")))}))'),
                 ('期末欠款', '=A5+C5-G5')]
    for i, (lab, f) in enumerate(boxes):
        a, b = get_column_letter(1 + 2 * i), get_column_letter(2 + 2 * i)
        ws.merge_cells(f'{a}4:{b}4'); ws.merge_cells(f'{a}5:{b}5')
        last = i == len(boxes) - 1
        cc = (total if last else plain)(ws, 4, a, lab or None); (total if last else plain)(ws, 4, b)
        cc.alignment = A_HEAD
        if f:
            (total if last else auto)(ws, 5, a, f, MONEY, **({} if last else {'big': True}))
        else:
            plain(ws, 5, a)
        (total if last else plain)(ws, 5, b)
    ws.row_dimensions[4].height = 30; ws.row_dimensions[5].height = 22
    plain(ws, 6, 'A', '只列未对账的：'); inp(ws, 6, 'B', '否'); dv_list(ws, '是,否', 'B6')
    if is_c:
        plain(ws, 6, 'D', '（销售对账 Q 列「已对账」空着的才列）')
    # hidden helpers: running counts over the source rows
    src_n = (XS1 - R0 + 1) if is_c else (CG1 - R0 + 1)
    zj_n = ZJ1 - R0 + 1
    head(ws, 8, 'X', '明细序', helper=True); head(ws, 8, 'Z', '收付序', helper=True)
    for i in range(1, max(src_n, zj_n) + 1):
        hr = 8 + i
        if i <= src_n:
            if is_c:
                cond = (f'AND({sel}<>"",INDEX({xs("cust")},{i})={sel},INDEX({xs("cnt")},{i})=1,INDEX({xs("date")},{i})>={d0},INDEX({xs("date")},{i})<={d1},'
                        f'OR($B$6<>"是",INDEX({xs("recon")},{i})&""=""))')
            else:
                cond = f'AND({sel}<>"",INDEX({cg("sup")},{i})={sel},INDEX({cg("date")},{i})>={d0},INDEX({cg("date")},{i})<={d1})'
            helper(ws, hr, 'X', f'=N(X{hr - 1})+{cond}' if i > 1 else f'={cond}*1', INT)
        if i <= zj_n:
            cz = f'AND({sel}<>"",INDEX({zj("party")},{i})={sel},INDEX({zj("date")},{i})>={d0},INDEX({zj("date")},{i})<={d1})'
            helper(ws, hr, 'Z', f'=N(Z{hr - 1})+{cz}' if i > 1 else f'={cz}*1', INT)
    for c_ in 'XZ':
        ws.column_dimensions[c_].hidden = True
    hx = f'$X$9:$X${8 + src_n}'
    hz = f'$Z$9:$Z${8 + zj_n}'

    def listing(r0, title_text, headers, cnt_rng, n, fields, sums=None):
        section(ws, r0, title_text)
        c = ws.cell(r0, 4, f'=IF({sel}="","","共 "&MAX({cnt_rng})&" 笔"&IF(MAX({cnt_rng})>{n},"，这里只列前 {n} 笔，请缩短期间分几次看",""))')
        c.font = F_WARN
        if sums:
            for c_, lab, f in sums:
                cc = ws.cell(r0, col(c_) - 1, lab); cc.font = F_PLAIN; cc.alignment = Alignment(horizontal='right')
                auto(ws, r0, c_, f, MONEY if lab != '数量' else QTY)
        heads(ws, r0 + 1, 'A', headers)
        for k in range(1, n + 1):
            row = r0 + 1 + k
            p = f'MATCH({k},{cnt_rng},0)'
            for j, (rng, fmt) in enumerate(fields):
                if not rng:
                    f = None
                elif fmt is None:
                    f = f'=IFERROR(INDEX({rng},{p})&"","")'
                elif fmt == 'kind':
                    f = f'=IFERROR(IF(INDEX({xs("knd")},{p})="销售",INDEX({xs("kind")},{p})&"",INDEX({xs("knd")},{p})),"")'
                    fmt = None
                else:
                    f = f'=IFERROR(IF(INDEX({rng},{p})="","",INDEX({rng},{p})),"")'
                plain(ws, row, 1 + j, f, fmt)
        return r0 + 1 + n

    if is_c:
        cond_sum = (f'{xs("cust")},{sel},{xs("date")},">="&{d0},{xs("date")},"<="&{d1}' +
                    '')
        sums = [('H', '金额', f'=IF({sel}="",0,SUMIFS({xs("amt")},{cond_sum}))')]
        end1 = listing(7, '一、销售（应收）明细', ['生产单号', '出库单号', '版号/款号', '品名', '规格', '数量', '单价', '金额', '日期', '种类'],
                       hx, N_SL, [(xs('po'), None), (xs('dn'), None), (xs('plate'), None), (xs('item'), None), (xs('spec'), None),
                                  (xs('qty'), QTY), (xs('price'), 'General'), (xs('amt'), MONEY), (xs('date'), DATE), (xs('knd'), 'kind')], sums)
    else:
        sums = [('G', '金额', f'=IF({sel}="",0,SUMIFS({cg("amt")},{cg("sup")},{sel},{cg("date")},">="&{d0},{cg("date")},"<="&{d1}))')]
        end1 = listing(7, '一、采购（应付）明细', ['日期', '对账单号', '品名／摘要', '备注', '数量', '单价', '金额', '要开票', '', '类型'],
                       hx, N_SL, [(cg('date'), DATE), (cg('doc'), None), (cg('item'), None), (cg('note'), None), (cg('qty'), QTY),
                                  (cg('price'), 'General'), (cg('amt'), MONEY), (cg('inv'), None), ('', None), (cg('knd'), None)], sums)
    listing(end1 + 2, '三、收付款明细（资金台帐）', ['日期', '账户', '科目', '摘要', '收入', '支出', '凭证号', '经办人', '', ''],
            hz, N_SZ, [(zj('date'), DATE), (zj('acct'), None), (zj('gl'), None), (zj('memo'), None), (zj('inc'), MONEY),
                       (zj('out'), MONEY), (zj('vno'), None), (zj('handler'), None)])
    ROWS[f'stmt_{kind}'] = 5


# ===================================================================================== 发票管理
def _fp(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    fx, jx, xs, cg = r.fx, r.jx, r.xs, r.cg
    title(ws, f'{CO} 发票管理（开出去的销项、收进来的进项）', 'K')
    note(ws, '发票数来自两张粘贴表（电子税务局导出，作废的不算）。「需开票」＝销售对账里开票＝是的金额；「要开票采购」＝采购入账里要开票＝是的金额。'
             '未开票＝期初未开票＋需开票－已开票（价税合计）；未收票同理。对方名字对不上往来单位的发票不会算进各单位，最下面有合计，去粘贴表问题提示列看。', 'K', height=48)
    widths(ws, {'A': 8, 'B': 16, 'C': 12, 'D': 12, 'E': 13, 'F': 12, 'G': 12, 'H': 12, 'I': 13, 'J': 13, 'K': 13})
    ws.freeze_panes = 'C5'
    section(ws, 3, '一、按月（年份见首页）')
    heads(ws, 4, 'A', ['月份', '销项张数', '销项金额', '销项税额', '销项价税合计', '进项张数', '进项金额', '进项税额',
                       '进项价税合计', '需开票销售', '要开票采购'])
    for m in range(1, 13):
        row = 4 + m
        c = auto(ws, row, 'A', m); c.number_format = MONTH_HDR
        ym = f'选年*100+$A{row}'
        auto(ws, row, 'B', f'=COUNTIFS({fx("ym")},{ym},{fx("counted")},"是")', INT)
        for cl, k in (('C', 'net'), ('D', 'tax'), ('E', 'gross')):
            auto(ws, row, cl, f'=SUMIFS({fx(k)},{fx("ym")},{ym},{fx("counted")},"是")', MONEY)
        auto(ws, row, 'F', f'=COUNTIFS({jx("ym")},{ym},{jx("counted")},"是")', INT)
        for cl, k in (('G', 'net'), ('H', 'tax'), ('I', 'gross')):
            auto(ws, row, cl, f'=SUMIFS({jx(k)},{jx("ym")},{ym},{jx("counted")},"是")', MONEY)
        auto(ws, row, 'J', f'=SUMIFS({xs("amt")},{xs("ym")},{ym},{xs("inv")},"是")', MONEY)
        auto(ws, row, 'K', f'=SUMIFS({cg("amt")},{cg("ym")},{ym},{cg("inv")},"是")', MONEY)
    total(ws, 17, 'A', '全年')
    for c in 'BCDEFGHIJK':
        total(ws, 17, c, f'=SUM({c}5:{c}16)', INT if c in 'BF' else MONEY)
    section(ws, 19, '二、对方名字对不上往来单位的发票（不会算进下面各单位）')
    heads(ws, 20, 'A', ['', '类别', '张数', '价税合计', '处理'])
    for i, (lab, rr) in enumerate((('销项', fx), ('进项', jx))):
        row = 21 + i
        auto(ws, row, 'B', lab)
        auto(ws, row, 'C', f'=COUNTIFS({rr("counted")},"是",{rr("party")},"")', INT)
        auto(ws, row, 'D', f'=SUMIFS({rr("gross")},{rr("counted")},"是",{rr("party")},"")', MONEY)
        auto(ws, row, 'E', f'去「粘贴_{lab}发票」问题提示列看，把全称填进基础资料往来单位')
    cf_bad(ws, 'C21:D22', 'C21<>0')
    s3 = 24
    section(ws, s3, '三、供应商收票（进项）')
    heads(ws, s3 + 1, 'A', ['编号', '供应商', '期初未收票', '要开票采购\n（累计）', '已收发票\n（累计）', '未收票', '本年要开票采购', '本年已收票'])
    total(ws, s3 + 2, 'B', '合计'); total(ws, s3 + 2, 'A')
    for c in 'CDEFGH':
        total(ws, s3 + 2, c, f'=SUM({c}{s3 + 3}:{c}{s3 + 2 + N_SUP})', MONEY)
    yr = lambda rng: f',{rng},c_ge,{rng},"<="&(选年*100+12)'
    for k in range(1, N_SUP + 1):
        row = s3 + 2 + k
        p = f'MATCH({k},{r.pty("sseq")},0)'
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.pty("code")},{p})&"","")')
        auto(ws, row, 'B', f'=IFERROR(INDEX({r.pty("name")},{p})&"","")')
        g = f'$B{row}=""'
        auto(ws, row, 'C', f'=IF({g},0,N(INDEX({r.pty("uninv_p0")},{p})))', MONEY)
        auto(ws, row, 'D', f'=IF({g},0,SUMIFS({cg("amt")},{cg("sup")},$B{row},{cg("inv")},"是"))', MONEY)
        auto(ws, row, 'E', f'=IF({g},0,SUMIFS({jx("gross")},{jx("party")},$B{row},{jx("counted")},"是"))', MONEY)
        auto(ws, row, 'F', f'=C{row}+D{row}-E{row}', MONEY)
        auto(ws, row, 'G', f'=IF({g},0,SUMIFS({cg("amt")},{cg("sup")},$B{row},{cg("inv")},"是"{yr(cg("ym"))}))', MONEY)
        auto(ws, row, 'H', f'=IF({g},0,SUMIFS({jx("gross")},{jx("party")},$B{row},{jx("counted")},"是"{yr(jx("ym"))}))', MONEY)
    s4 = s3 + 3 + N_SUP + 1
    section(ws, s4, '四、客户开票（销项）')
    heads(ws, s4 + 1, 'A', ['编号', '客户', '开票设定', '期初未开票', '需开票\n（累计）', '已开票\n（累计）', '未开票', '本年需开票',
                            '本年已开票', '本年应收税点'])
    total(ws, s4 + 2, 'B', '合计'); total(ws, s4 + 2, 'A'); total(ws, s4 + 2, 'C')
    for c in 'DEFGHIJ':
        total(ws, s4 + 2, c, f'=SUM({c}{s4 + 3}:{c}{s4 + 2 + N_CUST})', MONEY)
    for k in range(1, N_CUST + 1):
        row = s4 + 2 + k
        p = f'MATCH({k},{r.pty("cseq")},0)'
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.pty("code")},{p})&"","")')
        auto(ws, row, 'B', f'=IFERROR(INDEX({r.pty("name")},{p})&"","")')
        g = f'$B{row}=""'
        auto(ws, row, 'C', f'=IF({g},"",IFERROR(INDEX({r.pty("inv")},{p})&"",""))')
        auto(ws, row, 'D', f'=IF({g},0,N(INDEX({r.pty("uninv_s0")},{p})))', MONEY)
        auto(ws, row, 'E', f'=IF({g},0,SUMIFS({xs("amt")},{xs("cust")},$B{row},{xs("inv")},"是"))', MONEY)
        auto(ws, row, 'F', f'=IF({g},0,SUMIFS({fx("gross")},{fx("party")},$B{row},{fx("counted")},"是"))', MONEY)
        auto(ws, row, 'G', f'=D{row}+E{row}-F{row}', MONEY)
        auto(ws, row, 'H', f'=IF({g},0,SUMIFS({xs("amt")},{xs("cust")},$B{row},{xs("inv")},"是"{yr(xs("ym"))}))', MONEY)
        auto(ws, row, 'I', f'=IF({g},0,SUMIFS({fx("gross")},{fx("party")},$B{row},{fx("counted")},"是"{yr(fx("ym"))}))', MONEY)
        auto(ws, row, 'J', f'=IF({g},0,SUMIFS({xs("taxpt")},{xs("cust")},$B{row}{yr(xs("ym"))}))', MONEY)
    ROWS['fp_sup_total'] = s3 + 2
    ROWS['fp_cust_total'] = s4 + 2


# ===================================================================================== 薪资汇总表
XZ_TYPES = ['公帐应付（申报）', '私卡应付', '应付合计', '公帐已付', '私卡已付']


def _xz(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    gz, zj, yg, yc = r.gz, r.zj, r.yg, r.yc
    title(ws, f'{CO} 薪资汇总表（年份见首页；公帐＝申报工资，私卡＝泰隆银行尾号 8796 等私人账户）', 'Z')
    note(ws, '每个员工五行：公帐应付（申报工资）、私卡应付（实发－申报）、应付合计（按工资月份）；公帐已付、私卡已付（按发薪日期的月份，来自工资明细的发放登记）。'
             '期初未付＝年初还欠的（开账那年是员工名册的期初未付）。未付款＝累计应付－已付；欠薪从几月起＝按先发先还算，最早还没发清的工资月份。'
             '上面「核对」：工资明细合计、申报工资跟个税系统、资金台帐实际付出去的工资跟登记的发放比对，差额不是 0 的就要查；漏登＝员工名册在职、那个月却没登工资的人数（右边列名字）。', 'Z', height=60)
    widths(ws, {'A': 10, 'B': 15, 'C': 12, 'P': 13, 'Q': 13, 'R': 13, 'S': 12, 'T': 12, 'U': 10, 'V': 2, 'W': 10, 'X': 12, 'Y': 12,
                'Z': 12, 'AA': 10})
    for c in MONTHS:
        ws.column_dimensions[c].width = 10.5
    ws.freeze_panes = 'C6'
    heads(ws, 4, 'A', ['员工', '明细', '期初未付'])
    months_head(ws, 4, 'D')
    heads(ws, 4, 'P', ['本年合计', '累计', '未付款', '公帐未付', '私卡未付', '欠薪\n从几月起'], height=36)
    open_ym = '">="&开账月'
    # ---- totals rows 6..10
    T0 = 6
    E0 = 40                          # first employee block row
    E1 = E0 + 5 * N_EMP - 1
    for i, lab in enumerate(XZ_TYPES):
        row = T0 + i
        total(ws, row, 'A', '总计' if i == 0 else ''); total(ws, row, 'B', lab)
        for c in ['C'] + MONTHS + ['P', 'Q']:
            total(ws, row, c, f'=SUMIFS({c}${E0}:{c}${E1},$B${E0}:$B${E1},"{lab}")', MONEY)
        for c in 'RST':
            total(ws, row, c, f'=SUM({c}${E0}:{c}${E1})' if i == 0 else None, MONEY)
        total(ws, row, 'U')
    # ---- 核对 rows
    c0 = T0 + 6
    section(ws, c0, '核对（按月，差额不是 0 的要查；个税系统、手工合计没填的月份不比；人数只算开账月到首页的月份）')
    pay = lambda p: (lambda ym: f'SUMIFS({zj("out")},{zj("gl")},"应付职工薪酬",{zj("pub")},"{p}",{zj("ym")},{ym})'
                                f'-SUMIFS({zj("inc")},{zj("gl")},"应付职工薪酬",{zj("pub")},"{p}",{zj("ym")},{ym})')
    # (label, kind, spec): kind 'v' = value per month (summed in 本年合计), 'n' = count (not summed), 't' = from totals row,
    # 'd' = difference of two earlier lines
    checks = [
        ('工资明细：实发合计', 'v', lambda ym: f'SUMIFS({gz("net")},{gz("ym")},{ym})'),
        ('汇总表：应付合计（员工名册里的人）', 't', T0 + 2),
        (f'差额（名册外的人，或超过 {N_EMP} 人）', 'd', (0, 1)),
        ('工资明细：申报工资合计', 'v', lambda ym: f'SUMIFS({gz("decl")},{gz("ym")},{ym})'),
        ('个税系统：申报工资总额（员工名册右边填）', 'v', lambda ym: f'SUMIFS({yc("decl")},{yc("ym")},{ym})'),
        ('差额（申报－个税系统）', 'd', (3, 4, 'decl')),
        ('工资明细：个税合计', 'v', lambda ym: f'SUMIFS({gz("tax")},{gz("ym")},{ym})'),
        ('个税系统：个税合计', 'v', lambda ym: f'SUMIFS({yc("tax")},{yc("ym")},{ym})'),
        ('差额（个税）', 'd', (6, 7, 'tax')),
        ('工资表手工合计（参考，员工名册右边填）', 'v', lambda ym: f'SUMIFS({yc("ref")},{yc("ym")},{ym})'),
        ('差额（实发合计－手工合计）', 'd', (0, 9, 'ref')),
        ('资金台帐：公帐账户付工资', 'v', pay('公帐')),
        ('汇总表：公帐已付', 't', T0 + 3),
        ('差额（公帐：银行－登记）', 'd', (11, 12)),
        ('资金台帐：私帐账户付工资（含个人代付）', 'v', pay('私帐')),
        ('汇总表：私卡已付', 't', T0 + 4),
        ('差额（私卡：银行－登记）', 'd', (14, 15)),
        ('员工名册：这个月在职人数', 'n', 'emp'),
        ('工资明细：名册外的人（登了工资的行数）', 'n', 'out'),
        ('漏登：在职却没登工资的人数', 'n', 'miss'),
    ]
    crow = {}
    for i, (lab, kind, spec) in enumerate(checks):
        row = c0 + 1 + i
        crow[i] = row
        is_diff = kind in ('d', 'dn')
        put = total if is_diff else auto
        (total if is_diff else plain)(ws, row, 'A', lab)
        ws.merge_cells(f'A{row}:C{row}')
        fmt = INT if kind in ('n', 'dn') else MONEY
        for m, c in enumerate(MONTHS, 1):
            ym = YM_M(m)
            if is_diff:
                a, b = spec[:2]
                v = f'=ROUND({c}{crow[a]}-{c}{crow[b]},2)'
                if len(spec) > 2:          # only when that month's 个税系统／手工 number is filled in (员工名册 right side)
                    v = f'=IF(SUMPRODUCT(({yc("ym")}={ym})*({yc(spec[2])}<>""))=0,0,ROUND({c}{crow[a]}-{c}{crow[b]},2))'
            elif kind == 't':
                v = f'={c}{spec}'
            elif spec in ('emp', 'miss', 'out'):
                ms, me = f'DATE(选年,{m},1)', f'EOMONTH(DATE(选年,{m},1),0)'
                reg = f'COUNTIFS({gz("name")},{yg("name")},{gz("ym")},{ym},{gz("has")},1)'
                if spec == 'emp':
                    v = f'=SUMPRODUCT(({yg("name")}<>"")*({yg("start")}<={me})*((({yg("end")}="")+({yg("end")}>={ms}))>0))'
                elif spec == 'miss':
                    v = (f'=SUMPRODUCT(({yg("name")}<>"")*({yg("start")}<={me})*((({yg("end")}="")+({yg("end")}>={ms}))>0)'
                         f'*({reg}=0))')
                else:
                    v = f'=COUNTIFS({gz("ym")},{ym},{gz("has")},1)-SUMPRODUCT({reg}*({yg("name")}<>""))'
                v = f'=IF(AND({ym}<=本月,{ym}>=开账月),{v[1:]},"")'      # only 开账月 … 首页 month
            else:
                v = '=' + spec(ym)
            put(ws, row, c, v, fmt)
        put(ws, row, 'P', None if kind in ('n', 'dn') else f'=SUM(D{row}:O{row})', fmt)
        if is_diff or spec in ('miss', 'out'):
            cf_bad(ws, f'D{row}:P{row}', f'ABS(D{row})>=0.01')
    ROWS['xz_checks'] = (c0 + 1, c0 + len(checks))
    ROWS['xz_miss'] = crow[19]
    ROWS['xz_t'] = T0
    # ---- employee blocks
    section(ws, E0 - 1, '各员工（员工名册的顺序）')
    for e in range(1, N_EMP + 1):
        r1 = E0 + 5 * (e - 1)
        ws.merge_cells(f'A{r1}:A{r1 + 4}')
        name = f'$A${r1}'
        auto(ws, r1, 'A', f'=IFERROR(INDEX({yg("name")},{e})&"","")')
        ws.cell(r1, 1).alignment = A_HEAD
        g = f'{name}=""'
        nmc = f'{gz("name")},{name}'
        for i, lab in enumerate(XZ_TYPES):
            row = r1 + i
            if i:
                auto(ws, row, 'A')
            auto(ws, row, 'B', f'=IF({g},"","{lab}")')
            for m, c in enumerate(MONTHS, 1):
                ym = YM_M(m)
                if i == 0:
                    v = f'SUMIFS({gz("decl")},{nmc},{gz("ym")},{ym},{gz("ym")},{open_ym})'
                elif i == 1:
                    v = f'SUMIFS({gz("pri")},{nmc},{gz("ym")},{ym},{gz("ym")},{open_ym})'
                elif i == 2:
                    v = f'{c}{r1}+{c}{r1 + 1}'
                elif i == 3:
                    v = f'SUMIFS({gz("pub_paid")},{nmc},{gz("pub_ym")},{ym},{gz("pub_ym")},{open_ym})'
                else:
                    v = f'SUMIFS({gz("pri_paid")},{nmc},{gz("pri_ym")},{ym},{gz("pri_ym")},{open_ym})'
                auto(ws, row, c, f'=IF({g},0,{v})', MONEY)
            if i == 0:
                cv = (f'N(INDEX({yg("open_pub")},{e}))+SUMIFS({gz("decl")},{nmc},{gz("ym")},{open_ym},{gz("ym")},c_lty)'
                      f'-SUMIFS({gz("pub_paid")},{nmc},{gz("pub_ym")},{open_ym},{gz("pub_ym")},c_lty)')
            elif i == 1:
                cv = (f'N(INDEX({yg("open_pri")},{e}))+SUMIFS({gz("pri")},{nmc},{gz("ym")},{open_ym},{gz("ym")},c_lty)'
                      f'-SUMIFS({gz("pri_paid")},{nmc},{gz("pri_ym")},{open_ym},{gz("pri_ym")},c_lty)')
            elif i == 2:
                cv = f'C{r1}+C{r1 + 1}'
            else:
                cv = None
            auto(ws, row, 'C', f'=IF({g},0,{cv})' if cv else None, MONEY)
            auto(ws, row, 'P', f'=SUM(D{row}:O{row})', MONEY)
            auto(ws, row, 'Q', f'=C{row}+P{row}', MONEY)
            for c in range(1, col('U') + 1):
                ws.cell(row, c).border = BORDER
        auto(ws, r1, 'R', f'=IF({g},0,Q{r1 + 2}-Q{r1 + 3}-Q{r1 + 4})', MONEY, big=True)
        auto(ws, r1, 'S', f'=IF({g},0,Q{r1}-Q{r1 + 3})', MONEY)
        auto(ws, r1, 'T', f'=IF({g},0,Q{r1 + 1}-Q{r1 + 4})', MONEY)
        paid = f'(Q{r1 + 3}+Q{r1 + 4})'
        chain = '""'
        for m in range(12, 0, -1):
            cols_ = '+'.join(f'{MONTHS[k]}{r1 + 2}' for k in range(m))
            chain = f'IF(C{r1 + 2}+{cols_}>{paid}+0.005,"{m}月",{chain})'
        auto(ws, r1, 'U', f'=IF(OR({g},R{r1}<0.005),"",IF(C{r1 + 2}>{paid}+0.005,"上年",{chain}))')
        for c in 'RSTU':
            ws.merge_cells(f'{c}{r1}:{c}{r1 + 4}')
            for k in range(1, 5):
                auto(ws, r1 + k, c)
            ws.cell(r1, col(c)).alignment = A_HEAD
        # hidden: 本月 expected but missing (for the list on the right)
        ms, me = 'DATE(选年,选月,1)', 'EOMONTH(DATE(选年,选月,1),0)'
        st, en = f'INDEX({yg("start")},{e})', f'INDEX({yg("end")},{e})'
        helper(ws, r1, 'AC', f'=IF({g},0,IF(AND(OR(NOT(ISNUMBER({st})),{st}<={me}),OR(NOT(ISNUMBER({en})),{en}>={ms}),'
                             f'COUNTIFS({nmc},{gz("ym")},本月,{gz("has")},1)=0),1,0))', INT)
        helper(ws, r1, 'AD', f'=IF(ABS(R{r1})>=0.005,1,0)', INT)
    # running counts for the lists (AE: 欠薪, AF: 漏登)
    for e in range(1, N_EMP + 1):
        r1 = E0 + 5 * (e - 1)
        helper(ws, r1, 'AE', f'=IF(AD{r1}=1,SUM($AD${E0}:AD{r1}),"")', INT)
        helper(ws, r1, 'AF', f'=IF(AC{r1}=1,SUM($AC${E0}:AC{r1}),"")', INT)
    for c in ('AC', 'AD', 'AE', 'AF'):
        ws.column_dimensions[c].hidden = True
    rngE = lambda c: f'${c}${E0}:${c}${E1}'
    # ---- right side lists
    section(ws, 3, '欠薪清单（未付款不是 0 的）', 'W')
    heads(ws, 4, 'W', ['员工', '未付款', '公帐未付', '私卡未付', '从几月起'])
    for k in range(1, 31):
        row = 4 + k
        p = f'MATCH({k},{rngE("AE")},0)'
        for j, (c_src, fmt) in enumerate((('A', None), ('R', MONEY), ('S', MONEY), ('T', MONEY), ('U', None))):
            f = f'=IFERROR(INDEX({rngE(c_src)},{p}),"")' if fmt else f'=IFERROR(INDEX({rngE(c_src)},{p})&"","")'
            auto(ws, row, get_column_letter(col('W') + j), f, fmt)
    total(ws, 35, 'W', '合计'); total(ws, 35, 'X', f'=R{T0}', MONEY); total(ws, 35, 'Y', f'=S{T0}', MONEY); total(ws, 35, 'Z', f'=T{T0}', MONEY)
    total(ws, 35, 'AA')
    section(ws, 37, '="本月（"&选月&"月）在职却没登工资的员工"', 'W')
    for k in range(1, 21):
        row = 37 + k
        auto(ws, row, 'W', f'=IFERROR(INDEX({rngE("A")},MATCH({k},{rngE("AF")},0))&"","")')
    ROWS['xz_E0'] = E0


# ===================================================================================== 固定资产折旧表
def _zc(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    gd = r.gd
    title(ws, f'{CO} 固定资产折旧表（月份见首页）', 'N')
    note(ws, '每项资产的本月折旧、本年折旧、累计折旧、净值（到首页所选月份的月末）。上面按类别合计，并跟科目余额表核对（应为 0）。'
             '资产在录入本「固定资产」表登记；折旧每月自动记账（转-06）。', 'N', height=36)
    widths(ws, {'A': 8, 'B': 22, 'C': 12, 'D': 7, 'E': 11, 'F': 13, 'G': 7, 'H': 11, 'I': 11, 'J': 12, 'K': 13, 'L': 13, 'M': 9, 'N': 4})
    ws.freeze_panes = 'C14'
    heads(ws, 3, 'A', ['类别', '', '', '', '', '原值（在用）', '', '', '本月折旧', '本年折旧', '累计折旧', '净值', '科目余额表核对'])
    cats = FA_CATS
    D0 = 14
    D1 = D0 + (GD1 - R0)
    rng = lambda c: f'${c}${D0}:${c}${D1}'
    for i, cat_ in enumerate(cats):
        row = 4 + i
        plain(ws, row, 'A', cat_)
        ws.merge_cells(f'A{row}:E{row}')
        for c in ('F', 'I', 'J', 'K', 'L'):
            auto(ws, row, c, f'=SUMIFS({rng(c)},{rng("C")},"{cat_}",{rng("M")},"<>已处置")' if c in 'FKL' else f'=SUMIFS({rng(c)},{rng("C")},"{cat_}")', MONEY)
    total(ws, 7, 'A', '合计'); ws.merge_cells('A7:E7')
    for c in ('F', 'I', 'J', 'K', 'L'):
        total(ws, 7, c, f'=SUM({c}4:{c}6)', MONEY)
    S1 = lambda c_: km(c_, 1)
    it = lambda name: f'SUMIFS({S1("AA")},{S1("R")},"{name}")'
    auto(ws, 4, 'M', f'=ROUND({it("固定资产")}-F4,2)&"／"&ROUND(-{it("累计折旧")}-K4,2)')
    auto(ws, 5, 'M', f'=ROUND({it("无形资产")}-F5,2)&"／"&ROUND(-{it("累计摊销")}-K5,2)')
    auto(ws, 6, 'M', f'=ROUND({it("长期待摊费用")}-L6,2)&""')
    plain(ws, 8, 'A', '核对格：原值差／累计差（0／0 才对；不是 0 的看固定资产表问题提示）')
    ws.merge_cells('A8:L8')
    heads(ws, 13, 'A', ['编号', '名称', '类别', '归属', '取得日期', '原值', '月数', '月折旧额', '本月折旧', '本年折旧', '累计折旧', '净值', '状态'])
    M_, Y_ = '本月序', '(年初序-1)'

    def cumf(x, row):
        G = lambda k: f'INDEX({gd(k)},{row - D0 + 1})'
        return (f'({G("base")}+{G("mdep")}*MAX(0,MIN({x},{G("end")})-{G("s0")}+1)'
                f'+IF(AND({G("n")}>0,{G("last")}<={x},{G("last")}<={G("disp")}),{G("last_adj")},0))')
    for i in range(GD1 - R0 + 1):
        row = D0 + i
        G = lambda k: f'INDEX({gd(k)},{i + 1})'
        g = f'$B{row}=""'
        auto(ws, row, 'A', f'={G("no")}&""')
        auto(ws, row, 'B', f'={G("name")}&""')
        auto(ws, row, 'C', f'={G("cat")}&""')
        auto(ws, row, 'D', f'=IF({g},"",IF({G("grp")}&""="","制造",{G("grp")}&""))')
        auto(ws, row, 'E', f'=IF(ISNUMBER({G("date")}),{G("date")},"")', DATE)
        auto(ws, row, 'F', f'=IF({g},0,N({G("cost")}))', MONEY)
        auto(ws, row, 'G', f'=IF({g},"",{G("months")})', INT)
        auto(ws, row, 'H', f'=IF({g},0,{G("mdep")})', MONEY)
        exists = f'AND({G("acq")}>0,{G("acq")}<={M_},{G("disp")}>=开账序)'
        auto(ws, row, 'I', f'=IF(OR({g},NOT({exists})),0,IF(AND({G("s0")}<={M_},{M_}<={G("end")}),{G("mdep")}+IF({G("last")}={M_},{G("last_adj")},0),0))', MONEY)
        auto(ws, row, 'J', f'=IF(OR({g},NOT({exists})),0,{cumf(M_, row)}-IF({G("acq")}<=(年初序-1),{cumf(Y_, row)},{G("base")}))', MONEY)
        auto(ws, row, 'K', f'=IF(OR({g},NOT({exists})),0,{cumf(M_, row)})', MONEY)
        auto(ws, row, 'L', f'=IF(OR({g},NOT({exists}),{G("disp")}<={M_}),0,F{row}-K{row})', MONEY)
        auto(ws, row, 'M', f'=IF({g},"",IF({G("disp")}<开账序,"开账前处置",IF({G("acq")}>{M_},"未取得",IF({G("disp")}<={M_},"已处置",'
                           f'IF(K{row}>=F{row}-{G("salv")}-0.005,"已提满","在用")))))')
    ws.auto_filter.ref = f'A13:M{D1}'


# ===================================================================================== 借款汇总
def _jkb(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    jk, zj = r.jk, r.zj
    title(ws, f'{CO} 借款汇总（长、短期借款；年份、月份见首页）', 'P')
    note(ws, '每笔借款：年初余额、本年借入、本年还本、月末余额（到首页所选月份）、本月按余额计提的利息、本年已付利息；长期借款一年内到期的单独列出（资产负债表放在一年内到期的非流动负债）。'
             '最上面跟科目余额表核对（应为 0）。借款在录入本「借款」表登记，借入、还本、付利息在资金台帐记（借款编号要填）。', 'P', height=48)
    widths(ws, {'A': 8, 'B': 16, 'C': 10, 'D': 11, 'E': 11, 'F': 8, 'G': 6, 'H': 13, 'I': 13, 'J': 13, 'K': 13, 'L': 11, 'M': 12, 'N': 13, 'O': 8, 'P': 13})
    heads(ws, 3, 'A', ['类型', '', '', '', '', '', '', '年初余额', '本年借入', '本年还本', '月末余额', '本月利息', '本年已付利息', '一年内到期', '核对', ''])
    D0 = 10
    D1 = D0 + (JK1 - R0)
    rng = lambda c: f'${c}${D0}:${c}${D1}'
    for i, k in enumerate(LOAN_KINDS):
        row = 4 + i
        plain(ws, row, 'A', k); ws.merge_cells(f'A{row}:G{row}')
        for c in 'HIJKLMN':
            auto(ws, row, c, f'=SUMIFS({rng(c)},{rng("C")},"{k}")', MONEY)
        S1 = lambda c_: km(c_, 1)
        auto(ws, row, 'O', f'=ROUND(-SUMIFS({S1("AA")},{S1("R")},"{k}")-K{row},2)', MONEY)
    total(ws, 6, 'A', '合计'); ws.merge_cells('A6:G6')
    for c in 'HIJKLMN':
        total(ws, 6, c, f'=SUM({c}4:{c}5)', MONEY)
    total(ws, 6, 'O', '=O4+O5', MONEY)
    cf_bad(ws, 'O4:O6', 'ABS(O4)>=0.01')
    heads(ws, 9, 'A', ['编号', '贷款方', '类型', '借入日期', '到期日期', '年利率', '计提', '年初余额', '本年借入', '本年还本', '月末余额',
                       '本月计提利息', '本年已付利息', '一年内到期', '状态', '年初一年内到期'])
    for i in range(JK1 - R0 + 1):
        row = D0 + i
        J = lambda k: f'INDEX({jk(k)},{i + 1})'
        g = f'$A{row}=""'
        auto(ws, row, 'A', f'={J("no")}&""')
        auto(ws, row, 'B', f'={J("lender")}&""')
        auto(ws, row, 'C', f'={J("kind")}&""')
        auto(ws, row, 'D', f'=IF(ISNUMBER({J("date")}),{J("date")},"")', DATE)
        auto(ws, row, 'E', f'=IF(ISNUMBER({J("due")}),{J("due")},"")', DATE)
        auto(ws, row, 'F', f'=IF({g},"",N({J("rate")}))', '0.00%')
        auto(ws, row, 'G', f'={J("accrue")}&""')
        zc = lambda crit: f',{zj("ref")},$A{row},{zj("gl")},$C{row}{crit}'
        before = f',{zj("ym")},c_lty'
        auto(ws, row, 'H', f'=IF({g},0,N({J("open")})+SUMIFS({zj("inc")}{zc(before)})-SUMIFS({zj("out")}{zc(before)}))', MONEY)
        yr = f',{zj("ym")},c_ge,{zj("ym")},c_le'
        auto(ws, row, 'I', f'=IF({g},0,SUMIFS({zj("inc")}{zc(yr)}))', MONEY)
        auto(ws, row, 'J', f'=IF({g},0,SUMIFS({zj("out")}{zc(yr)}))', MONEY)
        auto(ws, row, 'K', f'=H{row}+I{row}-J{row}', MONEY)
        auto(ws, row, 'L', f'=IF(G{row}="是",ROUND(K{row}*N(F{row})/12,2),0)', MONEY)
        ip = lambda g_, col_: f'SUMIFS({zj(col_)},{zj("ref")},$A{row},{zj("gl")},"{g_}"{yr})'
        auto(ws, row, 'M', f'=IF({g},0,{ip("财务费用", "out")}+{ip("应付利息", "out")}-{ip("财务费用", "inc")}-{ip("应付利息", "inc")})', MONEY)
        auto(ws, row, 'N', f'=IF(AND(C{row}="长期借款",ISNUMBER(E{row})),IF(E{row}<=一年后,K{row},0),0)', MONEY)
        auto(ws, row, 'O', f'=IF({g},"",IF(ABS(K{row})<0.005,"已还清",IF(AND(ISNUMBER(E{row}),E{row}<=月末),"已到期","未还清")))')
        auto(ws, row, 'P', f'=IF(AND(C{row}="长期借款",ISNUMBER(E{row})),IF(E{row}<=EDATE(年初日-1,12),H{row},0),0)', MONEY)
    total(ws, 7, 'A', '一年内到期（长期借款）'); ws.merge_cells('A7:G7')
    total(ws, 7, 'N', f'=SUM({rng("N")})', MONEY)
    total(ws, 7, 'P', f'=SUM({rng("P")})', MONEY)
    ROWS['jk_due_end'] = '$N$7'
    ROWS['jk_due_start'] = '$P$7'


# ===================================================================================== 收支查询
def _cx(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    title(ws, f'{CO} 收支查询（按账户、科目、往来单位、明细科目、关键字、日期筛选资金台帐）', 'L')
    note(ws, '淡黄格是条件，不填＝不限。可以只选一个（例如往来单位选某个供应商，就列出付给他的所有款）。摘要关键字是「包含」就算。'
             '最多列 500 笔，上面有笔数和合计；更细的也可以直接在录入本资金台帐用表头筛选。', 'L', height=36)
    widths(ws, {'A': 11, 'B': 9, 'C': 12, 'D': 11, 'E': 14, 'F': 14, 'G': 30, 'H': 12, 'I': 12, 'J': 8, 'K': 16, 'L': 9})
    labels = [('A3', '账户'), ('A4', '科目'), ('A5', '往来单位'), ('D3', '明细科目'), ('D4', '摘要关键字'), ('D5', '收／支'),
              ('G3', '日期从'), ('G4', '日期到')]
    for ref, lab in labels:
        plain(ws, int(ref[1:]), ref[0], lab)
    for ref, dv in (('B3', '=L_选账户'), ('B4', '=L_选科目'), ('B5', '=L_选往来'), ('E3', '=L_选明细')):
        inp(ws, int(ref[1:]), ref[0])
        dv_list(ws, dv, ref)
    ws.merge_cells('B3:C3'); ws.merge_cells('B4:C4'); ws.merge_cells('B5:C5')
    inp(ws, 4, 'E'); inp(ws, 5, 'E', '全部')
    dv_list(ws, '全部,收入,支出', 'E5')
    inp(ws, 3, 'H', None, DATE); inp(ws, 4, 'H', None, DATE)
    n = ZJ1 - R0 + 1
    plain(ws, 6, 'A', '笔数'); auto(ws, 6, 'B', f'=MAX($X$12:$X${11 + n})', INT)
    c = ws.cell(7, 1, '=IF(B6>500,"超过 500 笔，下面只列前 500 笔（上面的笔数、合计是全部的），请加条件缩小范围","")')
    c.font = F_WARN
    plain(ws, 6, 'D', '收入合计'); auto(ws, 6, 'E', f'=SUM($Y$12:$Y${11 + n})', MONEY)
    plain(ws, 6, 'F', '支出合计'); auto(ws, 6, 'G', f'=SUM($Z$12:$Z${11 + n})', MONEY)
    plain(ws, 6, 'H', '净额'); auto(ws, 6, 'I', '=E6-G6', MONEY)
    head(ws, 11, 'X', '序', helper=True); head(ws, 11, 'Y', '收入', helper=True); head(ws, 11, 'Z', '支出', helper=True)
    for i in range(1, n + 1):
        hr = 11 + i
        ix = lambda k: f'INDEX({zj(k)},{i})'
        cond = (f'AND({ix("date")}<>"",OR($B$3="",{ix("acct")}=$B$3),OR($B$4="",{ix("gl")}=$B$4),OR($B$5="",{ix("party")}=$B$5),'
                f'OR($E$3="",{ix("det")}=$E$3),OR($E$4="",ISNUMBER(SEARCH($E$4,{ix("memo")}&""))),'
                f'OR($E$5="全部",$E$5="",AND($E$5="收入",N({ix("inc")})<>0),AND($E$5="支出",N({ix("out")})<>0)),'
                f'OR($H$3="",N({ix("date")})>=$H$3),OR($H$4="",N({ix("date")})<=$H$4))')
        helper(ws, hr, 'X', f'=N(X{hr - 1})+{cond}')
        helper(ws, hr, 'Y', f'=IF(X{hr}>N(X{hr - 1}),N({ix("inc")}),0)')
        helper(ws, hr, 'Z', f'=IF(X{hr}>N(X{hr - 1}),N({ix("out")}),0)')
    for c in 'XYZ':
        ws.column_dimensions[c].hidden = True
    heads(ws, 8, 'A', ['日期', '凭证号', '账户', '科目', '往来单位', '明细科目', '摘要', '收入', '支出', '经办人', '备注', '凭证字号'])
    fields = [('date', DATE), ('voucher', None), ('acct', None), ('gl', None), ('party', None), ('det', None), ('memo', None),
              ('inc', MONEY), ('out', MONEY), ('handler', None), ('note', None), ('vno', None)]
    for k in range(1, 501):
        row = 8 + k
        p = f'MATCH({k},$X$12:$X${11 + n},0)'
        for j, (f, fmt) in enumerate(fields):
            auto(ws, row, 1 + j, f'=IFERROR(INDEX({zj(f)},{p})&"","")' if fmt is None else f'=IFERROR(INDEX({zj(f)},{p}),"")', fmt)


# ===================================================================================== 资金月报
def _zy(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    zym = zj('ym')
    title(ws, f'{CO} 资金月报（当月交帐单：各账户月初、收入、支出、月末，月份见首页）', 'G')
    note(ws, '跟原来的「当月交帐单」一样：每个账户的月初余额、本月收入、本月支出、月末余额（自己账户之间的转账两边都算）。个人代付账户是负数＝公司还欠他的报销款。'
             '下面是本月按总帐科目汇总的收入、支出（相当于原来的数据透视表）。', 'G', height=36)
    widths(ws, {'A': 16, 'B': 10, 'C': 8, 'D': 14, 'E': 14, 'F': 14, 'G': 14})
    heads(ws, 4, 'A', ['账户', '类型', '公/私', '月初余额', '本月收入', '本月支出', '月末余额'])
    for i in range(ACC1 - ACC0 + 1):
        row = 5 + i
        k = i + 1
        auto(ws, row, 'A', f'=INDEX({r.acc("name")},{k})&""')
        auto(ws, row, 'B', f'=IF(A{row}="","",INDEX({r.acc("type")},{k})&"")')
        auto(ws, row, 'C', f'=IF(A{row}="","",INDEX({r.acc("pub")},{k})&"")')
        g = f'A{row}=""'
        tr = f',{zj("attr")},"内部转账"'
        flow = lambda crit: (f'SUMIFS({zj("inc")},{zj("acct")},$A{row}{crit})-SUMIFS({zj("out")},{zj("acct")},$A{row}{crit})'
                             f'+SUMIFS({zj("out")},{zj("peer")},$A{row}{crit}{tr})-SUMIFS({zj("inc")},{zj("peer")},$A{row}{crit}{tr})')
        auto(ws, row, 'D', f'=IF({g},0,N(INDEX({r.acc("open")},{k}))+{flow(f",{zym},c_lt")})', MONEY)
        auto(ws, row, 'E', f'=IF({g},0,SUMIFS({zj("inc")},{zj("acct")},$A{row},{zym},本月)+SUMIFS({zj("out")},{zj("peer")},$A{row},{zym},本月{tr}))', MONEY)
        auto(ws, row, 'F', f'=IF({g},0,SUMIFS({zj("out")},{zj("acct")},$A{row},{zym},本月)+SUMIFS({zj("inc")},{zj("peer")},$A{row},{zym},本月{tr}))', MONEY)
        auto(ws, row, 'G', f'=D{row}+E{row}-F{row}', MONEY)
    last = 5 + ACC1 - ACC0
    tot = last + 1
    total(ws, tot, 'A', '合计'); total(ws, tot, 'B'); total(ws, tot, 'C')
    for c in 'DEFG':
        total(ws, tot, c, f'=SUM({c}5:{c}{last})', MONEY)
    for i, (lab, crit) in enumerate((('其中：公帐', '"公帐"'), ('其中：私帐（含个人代付）', '"私帐"'), ('其中：个人代付（待报销）', None))):
        row = tot + 1 + i
        plain(ws, row, 'A', lab)
        for c in 'DEFG':
            f = f'=SUMIFS({c}5:{c}{last},$C$5:$C${last},{crit})' if crit else f'=SUMIFS({c}5:{c}{last},$B$5:$B${last},"个人代付")'
            auto(ws, row, c, f, MONEY)
    s0 = tot + 5
    section(ws, s0, '本月按总帐科目汇总')
    heads(ws, s0 + 1, 'A', ['总帐科目', '属性', '', '本月收入', '本月支出', '净额（收－支）'])
    for k in range(1, 41):
        row = s0 + 1 + k
        auto(ws, row, 'A', f'=IFERROR(INDEX({r.sub("gllist")},{k})&"","")')
        auto(ws, row, 'B', f'=IF(A{row}="","",IFERROR(INDEX({r.sub("attr")},MATCH(A{row},{r.sub("gl")},0))&"",""))')
        auto(ws, row, 'C')
        auto(ws, row, 'D', f'=IF(A{row}="",0,SUMIFS({zj("inc")},{zj("gl")},$A{row},{zym},本月))', MONEY)
        auto(ws, row, 'E', f'=IF(A{row}="",0,SUMIFS({zj("out")},{zj("gl")},$A{row},{zym},本月))', MONEY)
        auto(ws, row, 'F', f'=D{row}-E{row}', MONEY)
    t2 = s0 + 42
    total(ws, t2, 'A', '合计'); total(ws, t2, 'B'); total(ws, t2, 'C')
    for c in 'DEF':
        total(ws, t2, c, f'=SUM({c}{s0 + 2}:{c}{t2 - 1})', MONEY)
    plain(ws, t2 + 1, 'A', '没填科目的')
    auto(ws, t2 + 1, 'D', f'=SUMIFS({zj("inc")},{zj("gl")},"",{zym},本月)', MONEY)
    auto(ws, t2 + 1, 'E', f'=SUMIFS({zj("out")},{zj("gl")},"",{zym},本月)', MONEY)
    cf_bad(ws, f'D{t2 + 1}:E{t2 + 1}', f'D{t2 + 1}<>0')


# ===================================================================================== 首页
def _home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 商标辅料财务帐套 · 首页（报表本）', 'F', height=28)
    plain(ws, 2, 'A', '录入本连接：')
    ws.merge_cells('B2:F2')
    plain(ws, 2, 'B', f'=IF(ISERROR(COUNTIF({r.c(JC, "A", 4, 5)},"?*")),"请先打开 {ENTRY_FILE}，再在这本按 F9／更新","录入本已连上（数取自 {ENTRY_FILE}）")')
    cf_bad(ws, 'B2', 'LEFT($B$2,2)="请先"'); cf_good(ws, 'B2', 'LEFT($B$2,2)<>"请先"')
    note(ws, '用法：先开录入本（资金台帐、销售对账、采购入账、成本明细、工资明细、固定资产、借款、发票粘贴都在那本），再开这本看报表。两本放同一个文件夹，文件名别改。下面年份、月份可以改（淡黄格），所有报表跟着变。', 'F', row=3, height=32)
    widths(ws, {'A': 30, 'B': 16, 'C': 12, 'D': 34, 'E': 16, 'F': 40, 'G': 4})
    ws.freeze_panes = 'A5'
    plain(ws, 4, 'A', '年份'); plain(ws, 4, 'D', '月份（本月）')
    heads(ws, 6, 'A', ['资金账户', '当前余额', '类型', '本月（见上面月份）', '金额', '说明'])
    for i in range(24):
        row = 7 + i
        k = i + 1
        auto(ws, row, 'A', f'=INDEX({r.acc("name")},{k})&""')
        auto(ws, row, 'B', f'=IF(A{row}="","",INDEX({r.acc("bal")},{k}))', MONEY, big=True)
        auto(ws, row, 'C', f'=IF(A{row}="","",INDEX({r.acc("type")},{k})&"")')
    total(ws, 31, 'A', '合计（不含个人代付）'); total(ws, 31, 'B', '=SUMIFS(B7:B30,C7:C30,"<>个人代付")', MONEY); total(ws, 31, 'C')
    lr = lambda key: f"INDEX('{LR}'!$D${ROWS[key]}:$O${ROWS[key]},选月)"
    bsr = ROWS['bs_rows']
    bs = lambda no: f"'{BS}'!$C${bsr[no]}"
    xz_t = ROWS['xz_t']
    metrics = [
        ('本月收入', f'={lr("lr_inc")}', '主营业务收入（含税点）＋营业外收入'),
        ('本月成本', f'={lr("lr_cost")}', '结转的生产成本＋制造费用（工资、水电、房租、折旧）'),
        ('本月费用', f'={lr("lr_exp")}', '管理、财务、交通、车间、业务费用和税金'),
        ('本月利润', f'={lr("lr_profit")}', '收入－成本－费用'),
        ('资产总计', f'={bs(13)}', '看「资产负债表」'),
        ('负债合计', f"='{BS}'!$G${bsr[25]}", ''),
        ('所有者权益', f"='{BS}'!$G${bsr[30]}", '实收资本＋未分配利润'),
        ('应收账款（客户欠）', f'={bs(2)}', '看「应收账款汇总表」'),
        ('应付账款（欠供应商）', f"='{BS}'!$G${bsr[15]}", '看「应付账款汇总表」'),
        ('借款余额', f"='{BS}'!$G${bsr[14]}+'{BS}'!$G${bsr[21]}+'{BS}'!$G${bsr[23]}", '看「借款汇总」'),
        ('欠员工工资', f"='{XZ}'!$R${xz_t}", '看「薪资汇总表」'),
        ('本月现金净增加', f"='{CF}'!$C${ROWS['cf_rows'][20]}", '看「现金流量表」'),
        ('客户还没开的发票', f"='{FP}'!$G${ROWS['fp_cust_total']}", '看「发票管理」四'),
        ('供应商还没给的发票', f"='{FP}'!$F${ROWS['fp_sup_total']}", '看「发票管理」三'),
        ('个人代付还没报销', '=-SUMIFS(B7:B30,C7:C30,"个人代付")', '公司欠垫付人的钱'),
    ]
    for i, (lab, f, desc) in enumerate(metrics):
        row = 7 + i
        plain(ws, row, 'D', lab); auto(ws, row, 'E', f, MONEY, big=True); plain(ws, row, 'F', desc, wrap=True)
    a0 = 33
    heads(ws, a0, 'A', ['提示', '笔数', '金额'])
    ws.merge_cells(f'D{a0}:F{a0}'); head(ws, a0, 'D', '看哪里／怎么处理'); head(ws, a0, 'E', None); head(ws, a0, 'F', None)
    zj, xs, cg, cb, fx, jx, gz, gd, jk, qc = r.zj, r.xs, r.cg, r.cb, r.fx, r.jx, r.gz, r.gd, r.jk, r.qc
    # no wildcard criteria on the entry-book ranges (LibreOffice does not apply them through an external link)
    red = lambda rng: f'SUMPRODUCT(({rng}<>"")*(LEFT({rng},2)<>"注意")*(LEFT({rng},1)<>"（")*(LEFT({rng},2)<>"重复"))'
    starts = lambda rng, t: f'SUMPRODUCT(--(LEFT({rng},{len(t)})="{t}"))'
    alerts = [
        ('资产负债表不平', f"=IF(ABS('{BS}'!$C${ROWS['bs_check']})>=0.01,1,0)", f"='{BS}'!$C${ROWS['bs_check']}", '看科目余额表合计行，通常是科目表报表项目没选、或基础资料有问题'),
        ('待查：资金台帐科目没选对', f"=IF(ABS('{BS}'!$C${ROWS['bs_pending']})>=0.01,1,0)", f"='{BS}'!$C${ROWS['bs_pending']}", '资金台帐问题提示列，科目选对就没了'),
        ('资金台帐：问题提示', f'={red(zj("tip"))}', None, '录入本资金台帐「问题提示」列筛选红字的行'),
        ('资金台帐：注意（橙色）', f'={starts(zj("tip"), "注意")}', None, '没选明细、余额为负等，看一下就好'),
        ('销售对账：问题提示', f'={red(xs("tip"))}', None, '录入本销售对账「问题提示」列'),
        ('销售对账：重复粘贴（不算）', f'={starts(xs("tip"), "重复")}', None, '同一批粘了两次，后面那批不算；确定是重复的可以删掉'),
        ('采购入账：问题提示', f'={red(cg("tip"))}', None, '录入本采购入账「问题提示」列'),
        ('成本明细：问题提示', f'={red(cb("tip"))}', None, '录入本成本明细「问题提示」列'),
        ('工资明细：问题提示', f'={red(gz("tip"))}', None, '录入本工资明细「问题提示」列（小计、实发对不对，名册里有没有这个人）'),
        ('工资：本月在职没登工资（漏登）', f"=MAX(0,INDEX('{XZ}'!$D${ROWS['xz_miss']}:$O${ROWS['xz_miss']},选月))", None, '看「薪资汇总表」右边的名单'),
        ('固定资产：问题提示', f'={red(gd("tip"))}', None, '录入本固定资产「问题提示」列'),
        ('借款：问题提示', f'={red(jk("tip"))}', None, '录入本借款「问题提示」列'),
        ('期初余额：问题提示', f'={red(qc("tip"))}', None, '录入本期初余额「问题提示」列'),
        ('本月成本明细没录（按采购结转）', f'=IF(SUMIFS({cb("amt")},{cb("ym")},本月)=0,1,0)', None, '没录也行：成本按本月采购＋直接付的生产成本结转'),
        ('销项发票：对方对不上客户', f'=COUNTIFS({fx("counted")},"是",{fx("party")},"")', f'=SUMIFS({fx("gross")},{fx("counted")},"是",{fx("party")},"")', '基础资料往来单位填「开票全称」'),
        ('进项发票：对方对不上供应商', f'=COUNTIFS({jx("counted")},"是",{jx("party")},"")', f'=SUMIFS({jx("gross")},{jx("counted")},"是",{jx("party")},"")', '基础资料往来单位填「开票全称」'),
    ]
    for i, (lab, fb, fc, desc) in enumerate(alerts):
        row = a0 + 1 + i
        plain(ws, row, 'A', lab, wrap=True)
        auto(ws, row, 'B', fb, INT)
        auto(ws, row, 'C', fc, MONEY)
        ws.merge_cells(f'D{row}:F{row}')
        plain(ws, row, 'D', desc, wrap=True)
    last = a0 + len(alerts)
    cf_bad(ws, f'B{a0 + 1}:C{last}', f'AND(ISNUMBER(B{a0 + 1}),B{a0 + 1}<>0)')
    cap_row = last + 1
    cap = (f'MAX(COUNT({zj("date")})/{ZJ1 - 3},COUNTA({xs("cust")})/{XS1 - 3},COUNTA({cg("sup")})/{CG1 - 3},'
           f'COUNTA({cb("cat")})/{CB1 - 3},COUNTA({gz("name")})/{GZ1 - G0 + 1},SUMPRODUCT(--({fx("no")}<>""))/{FP1 - 3},SUMPRODUCT(--({jx("no")}<>""))/{FP1 - 3})')
    plain(ws, cap_row, 'A', '录入本最满的表用了（行数）', wrap=True)
    auto(ws, cap_row, 'B'); auto(ws, cap_row, 'C', f'={cap}', '0%')
    ws.merge_cells(f'D{cap_row}:F{cap_row}')
    plain(ws, cap_row, 'D', f'=IF({cap}>0.8,"快满了：要另开一本（一年一本）","还够用（资金台帐 {ZJ1 - 3} 行、销售对账 {XS1 - 3} 行、工资明细 {GZ1 - G0 + 1} 行）")', wrap=True)
    cf_bad(ws, f'C{cap_row}', f'C{cap_row}>0.8')
    win_row = cap_row + 1
    plain(ws, win_row, 'A', '自动凭证的月份范围', wrap=True)
    auto(ws, win_row, 'B', f'=开账月', INT)
    auto(ws, win_row, 'C', f"='{YJ}'!${'B'}${4 + N_MONTHS}", INT)
    ws.merge_cells(f'D{win_row}:F{win_row}')
    plain(ws, win_row, 'D', f'从开账月起 {N_MONTHS} 个月自动生成转账凭证（一年一本就够用）', wrap=True)
    nav = win_row + 2
    section(ws, nav, '跳转')
    sheets = [BS, LR, CF, KM, PZ, FY, YS, YF, KD, GDD, FP, XZ, ZC, JKB, CX, ZY, SM]
    for i, sh in enumerate(sheets):
        c = ws.cell(nav + 1 + i // 2, 1 + 3 * (i % 2), f'→ {sh}')
        c.font = F_LINK
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{sh}'!A1")
    c = ws.cell(nav + 1 + (len(sheets) + 1) // 2, 1, f'→ 打开录入本 {ENTRY_FILE}（同一文件夹）')
    c.font = F_LINK
    c.hyperlink = ENTRY_FILE
    # hidden lists for the selectors (H..M)
    lists = [('H', '往来', N_CUST + N_SUP, r.pty('name'), None), ('I', '账户', 24, r.acc('name'), None),
             ('J', '科目', 80, r.sub('gllist'), None), ('K', '明细', 100, r.sub('det'), None),
             ('L', '客户', N_CUST, r.pty('name'), r.pty('cseq')), ('M', '供应商', N_SUP, r.pty('name'), r.pty('sseq'))]
    for colname, lab, n, src, seq in lists:
        helper(ws, 5, colname, f'（{lab}，下拉用）')
        for k in range(1, n + 1):
            f = f'=IFERROR(INDEX({src},MATCH({k},{seq},0))&"","")' if seq else f'=IFERROR(INDEX({src},{k})&"","")'
            helper(ws, 5 + k, colname, f)
        ws.column_dimensions[colname].hidden = True
        nm(f'L_选{lab}', f"OFFSET('{HOME}'!${colname}$6,0,0,MAX(1,COUNTIF('{HOME}'!${colname}$6:${colname}${5 + n},\"?*\")),1)")
