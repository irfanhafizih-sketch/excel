"""Build A102-甲公司-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or
local references when ext=False (merged copy for the LibreOffice check and the tests). The 首页 picks the year and month (and
本月／本年): flows are 起日～止日, balances are at 止日 (the month end)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font
from openpyxl.workbook.defined_name import DefinedName
from rbase102j import *
import ledger102j as L
import stmt102j as S
import guide102j

TABS = {HOME: TAB_NAVY, LR: TAB_GREEN, ZC: TAB_GREEN, YJ: TAB_ORANGE, CJ: TAB_ORANGE, JD: TAB_PURPLE, XH: TAB_GREEN, YS: TAB_GREEN,
        YF: TAB_GREEN, DZ: TAB_PURPLE, ZB: TAB_BLUE, FH: TAB_PURPLE, LS: TAB_ORANGE, SM: TAB_GRAY}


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
    L.build_dy(s[DY], r)
    L.build_ls(s[LS], r)
    L.build_kd(s[KD], r)
    L.build_yd(s[YD], r)
    L.build_sd(s[SD], r)
    L.build_wd(s[WD], r)
    L.build_zd(s[ZD], r)
    L.build_jdd(s[JDD], r)
    build_zb(s[ZB], r)
    build_lr(s[LR], r)
    build_zc(s[ZC], r)
    build_inv(s[YJ], r, 1)
    build_inv(s[CJ], r, 2)
    S.build_jd(s[JD], r)
    build_xh(s[XH], r)
    build_party(s[YS], r, 'kh')
    build_party(s[YF], r, 'gy')
    S.build_dz(s[DZ], r)
    build_fh(s[FH], r)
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


def period_line(ws, row, last, text='="期间："&期间&"（在【首页】改年份、月份、本月／本年；余额都是月末的）"'):
    ws.merge_cells(f'A{row}:{last}{row}')
    plain(ws, row, 'A', text).font = F_SECTION
    ws[f'A{row}'].border = Border()


def listing(ws, r_head, n, kname, cols, hid, height=36, skip=0):
    """a list under header row r_head (skip = rows left free between the header and the list, e.g. a totals row): row x shows the
    x-th item (MATCH(x, running count)); cols = (letter, header, width, fmt, fn(i, x) -> formula body of item i); returns the last row"""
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


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last_col = 'J'
    title(ws, '资金汇总（每个账户的收支、余额；期间在【首页】改）', last_col)
    note(ws, '① 每个账户：期初余额（起始日以前，含【基础资料】的期初余额）＋本期收入－本期支出＋转入－转出＝期末余额（月末），跟资金台帐那个账户记到月末的余额一样；'
             '最右边是记到最后的余额。内部转账（账户之间倒钱）只算转入、转出。私户负数＝老板垫的钱（资产负债表算其他应付）。'
             '② 本期每个收支类别的收入、支出。这不是利润表：付货款、股东投入、借款都在里面。', last_col, height=48)
    period_line(ws, 3, last_col)
    z = r.zj
    pz_ = per(z('date_u'))
    section(ws, 5, '① 账户')
    heads(ws, 6, 'A', ['账户', '类型', '期初余额', '本期收入', '本期支出', '转入（内部转账）', '转出（内部转账）', '期末余额（月末）',
                       '记到最后', '账号'], height=36)
    at = 7
    a0 = at + 1
    bal = lambda j, d: (f'ROUND(N(INDEX({r.acc("open")},{j}))+SUMIFS({z("net")},{z("acct_i")},{j},{z("date_u")},"<="&{d})'
                        f'-SUMIFS({z("net")},{z("peer_u")},{j},{z("date_u")},"<="&{d}),2)')
    for jj in range(1, N_ACC + 1):
        x = a0 + jj - 1
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'=TRIM(INDEX({r.acc("name")},{jj})&"")').border = Border()
        plain(ws, x, 'B', g(f'IF(TRIM(INDEX({r.acc("type")},{jj})&"")="","公户",TRIM(INDEX({r.acc("type")},{jj})&""))')).border = Border()
        plain(ws, x, 'C', g(bal(jj, '起前')), MONEY).border = Border()
        plain(ws, x, 'D', g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_u")},0,{z("net")},">0",{pz_})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_u")},0,{z("net")},"<0",{pz_})'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_u")},">0",{z("net")},">0",{pz_})'
                            f'-SUMIFS({z("net")},{z("peer_u")},{jj},{z("net")},"<0",{pz_})'), MONEY).border = Border()
        plain(ws, x, 'G', g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_u")},">0",{z("net")},"<0",{pz_})'
                            f'+SUMIFS({z("net")},{z("peer_u")},{jj},{z("net")},">0",{pz_})'), MONEY).border = Border()
        plain(ws, x, 'H', g(f'ROUND(C{x}+D{x}-E{x}+F{x}-G{x},2)'), MONEY).border = Border()
        plain(ws, x, 'I', g(bal(jj, '99999')), MONEY).border = Border()
        plain(ws, x, 'J', g(f'INDEX({r.acc("no")},{jj})&""')).border = Border()
        helper(ws, x, 'L', g(bal(jj, '(年初-1)')), MONEY)
    a1 = a0 + N_ACC - 1
    lined(ws, f'A{a0}:J{a1}', f'$A{a0}<>""')
    total(ws, at, 'A', '合计')
    total(ws, at, 'B')
    for cc in 'CDEFGHI':
        total(ws, at, cc, f'=SUM({cc}{a0}:{cc}{a1})', MONEY)
    total(ws, at, 'J')
    nm('zb_type', loc(ZB, 'B', a0, a1))
    nm('zb_m1', loc(ZB, 'H', a0, a1))
    nm('zb_y0', loc(ZB, 'L', a0, a1))
    ws.column_dimensions['L'].hidden = True
    # ② 收支类别
    s0 = a1 + 2
    section(ws, s0, '② 本期收支类别（有收支的）')
    heads(ws, s0 + 1, 'A', ['收支类别', '类型', '收入', '支出', '收入－支出', '笔数'], height=24)
    i1 = s0 + 2
    for jj in range(1, N_CAT + 1):
        x = i1 + jj - 1
        e = lambda k: r.cell(JC, CATc[k], CAT0 + jj - 1)
        helper(ws, x, 'N', f'=IF(TRIM({e("name")}&"")="",0,IF(COUNTIFS({z("cat_i")},{jj},{z("ok")},1,{pz_})>0,1,0))', INT)
        helper(ws, x, 'O', f'=SUM($N${i1}:N{x})', INT)
        helper(ws, x, 'P', f'=IFERROR(MATCH({jj},$O${i1}:$O${i1 + N_CAT - 1},0),0)', INT)
        it = f'$P{x}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        plain(ws, x, 'A', g(f'INDEX({r.cat("name")},{it})&""')).border = Border()
        plain(ws, x, 'B', g(f'INDEX({r.cat("type")},{it})&""')).border = Border()
        plain(ws, x, 'C', g(f'SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},">0",{z("peer_u")},0,{pz_})'), MONEY).border = Border()
        plain(ws, x, 'D', g(f'-SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},"<0",{z("peer_u")},0,{pz_})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'ROUND(C{x}-D{x},2)'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'COUNTIFS({z("cat_i")},{it},{z("ok")},1,{pz_})'), INT).border = Border()
    i9 = i1 + N_CAT - 1
    lined(ws, f'A{i1}:F{i9}', f'$P{i1}>0')
    for cc in 'NOP':
        ws.column_dimensions[cc].hidden = True
    ROWS['zb'] = dict(a0=a0, at=at, cat0=i1)
    widths(ws, {'A': 18, 'B': 10, 'C': 14, 'D': 14, 'E': 14, 'F': 15, 'G': 15, 'H': 15, 'I': 15, 'J': 20})
    helper(ws, 2, 'Q', f'={i1 - 1}+MAX(1,MAX(O{i1}:O{i9}))', INT)
    ws.column_dimensions['Q'].hidden = True
    ws.freeze_panes = 'B5'
    landscape(ws)
    PRINT[ZB] = f"'{ZB}'!$A$1:INDEX('{ZB}'!$J$1:$J${i9},'{ZB}'!$Q$2)"


# ===================================================================================== 利润表
LR_LINES = [
    ('一、营业收入（不含税）', 'rev', True, '销售明细的金额－销项税额（不开票的也算）'),
    ('　　销售吨数', 's_qty', False, None),
    ('二、营业成本', 'cogs', True, None),
    ('　　销售成本（移动加权平均）', 'c_sale', False, '库存流水：卖出去的砂石的成本（原石＋加工费）'),
    ('　　送货运费', 'c_frt', False, '送到的运费（一般计税时专票的税额不算）'),
    ('　　存货盘亏（盘盈为负）', 'c_adj', False, '库存盘点：实盘比账面少的'),
    ('　　加工没填产出', 'c_noout', False, '委外加工只填了投料、没填产出的（投料成本＋加工费）'),
    ('　　其他营业成本', 'c_oth', False, '资金台帐、费用登记里利润表项目＝营业成本的（场地费、装车费等）'),
    ('三、毛利', 'gross', True, None),
    ('　　毛利率', 'RATE', False, None),
    ('　　税金及附加', 'e5', False, '附加税、印花税等（增值税不算费用）'),
    ('　　销售费用', 'e2', False, None),
    ('　　管理费用', 'e3', False, None),
    ('　　财务费用', 'e4', False, None),
    ('　　其他收入', 'e8', False, None),
    ('四、营业利润', 'op', True, None),
    ('　　营业外收入', 'e9', False, None),
    ('　　营业外支出', 'e6', False, None),
    ('五、利润总额', 'pbt', True, None),
    ('　　所得税', 'e7', False, None),
    ('六、净利润', 'net', True, None),
    (None, None, False, None),
    ('参考：采购原石吨数', 'q_buy', False, None),
    ('参考：加工投料吨数', 'q_in', False, None),
    ('参考：加工产出吨数', 'q_out', False, None),
    ('参考：加工费（含税）', 'fee', False, None),
    ('参考：销项税额', 'vat_out', False, None),
    ('参考：可抵扣的进项税额', 'vat_in', False, '一般计税：采购、运费、加工费、费用登记票种是专票的税额'),
    ('参考：交的增值税', 'vat_paid', False, '资金台帐「增值税」类'),
    ('参考：资金收入（不含内部转账）', 'cash_in', False, None),
    ('参考：资金支出（不含内部转账）', 'cash_out', False, None),
]
TON_KEYS = ('s_qty', 'q_buy', 'q_in', 'q_out')


def build_lr(ws, r):
    title(ws, '利润表（按月，年份在【首页】改；不含税）', 'P')
    note(ws, '每个月的收入、成本、费用：销售按销售明细的日期，成本按库存流水（移动加权平均），费用按资金台帐、费用登记的日期。'
             '营业收入、成本都不含税：一般计税时销项税额、专票的进项税额进应交税费，不算收入、成本；简易计税、小规模的进项税不能抵扣，算成本。'
             '本年合计＝1 月到首页选的月份（后面的月份灰色）。', 'P', height=40)
    period_line(ws, 3, 'P', '="年份："&选年&"年（本年合计到 "&选月&" 月）；计税方式："&计税方式')
    heads(ws, 5, 'A', ['项目'] + [f'{m}月' for m in range(1, 13)] + ['本年合计', '说明'], height=24)
    ws.column_dimensions['A'].width = 30
    for m in range(1, 13):
        ws.column_dimensions[CL(1 + m)].width = 11
    ws.column_dimensions['N'].width = 13
    ws.column_dimensions['O'].width = 40
    ws.column_dimensions['P'].width = 2
    row = 6
    pos = {}
    for label, key, bold, note_ in LR_LINES:
        if label is None:
            row += 1
            continue
        pos[key] = row
        cell = plain(ws, row, 'A', label)
        if bold:
            cell.font = F_TOTAL
        fm = PCT if key == 'RATE' else TONF if key in TON_KEYS else MONEY
        for m in range(1, 13):
            col_ = CL(1 + m)
            if key == 'RATE':
                f = f'=IF(N({col_}{pos["rev"]})=0,"",{col_}{pos["gross"]}/{col_}{pos["rev"]})'
            else:
                f = f'=INDEX(yd_{key},{m + 1})'
            (total if bold else plain)(ws, row, col_, f, fm)
        if key == 'RATE':
            fN = f'=IF(N(N{pos["rev"]})=0,"",N{pos["gross"]}/N{pos["rev"]})'
        else:
            fN = f'=SUMPRODUCT((COLUMN(B{row}:M{row})-1<=选月)*B{row}:M{row})'
        (total if bold else plain)(ws, row, 'N', fN, fm)
        plain(ws, row, 'O', note_ or '').font = F_HELPER
        row += 1
    ws.conditional_formatting.add(f'B6:M{row}', FormulaRule(formula=['COLUMN(B6)-1>选月'], font=Font(color='FFA6A6A6')))
    ws.freeze_panes = 'B6'
    landscape(ws)
    ROWS['lr'] = pos
    PRINT[LR] = f"'{LR}'!$A$1:$O${row - 1}"


# ===================================================================================== 资产负债表
def build_zc(ws, r):
    title(ws, '资产负债表（管理口径，月末；月份在【首页】改）', 'D')
    note(ws, '每一行都从录入本算：货币资金＝资金汇总的账户余额（私户负数算其他应付）；应收、应付按每个往来单位分正负（客户多付的算预收，我们多付的算预付）；'
             '存货＝放在加工厂的原石、成品（库存流水的移动加权平均成本）；应交税费＝期初＋销项税－可抵扣进项税－交的增值税（负数＝留抵）；'
             '未分配利润＝开账时倒算＋开账以后的利润。待查＝资金台帐类别、往来单位、对方账户没选对的（改好就没了）。最后一行核对应该是 0。', 'D', height=56)
    period_line(ws, 3, 'D', '="月末："&TEXT(月末,"yyyy年m月d日")&"；年初栏＝"&TEXT(MAX(年初-1,开账日期-1),"yyyy年m月d日")'
                            '&IF(年初<=开账日期,"（开账时）","")')
    heads(ws, 5, 'A', ['项目', '月末', '年初', '说明'], height=24)
    for c, w in zip('ABCD', [34, 16, 16, 50]):
        ws.column_dimensions[c].width = w
    z = r.zj
    tbd = lambda d: f'SUMIFS({z("tbd")},{z("date_u")},"<="&{d})'
    cap = lambda d: f'期初实收资本+SUMIFS({z("cap")},{z("date_u")},"<="&{d})'
    inv = lambda cat, d: f'SUMIFS({r.qk("amt_u")},{r.qk("cat")},{cat})+SUMIFS(ls_dv,ls_cat,{cat},ls_date,"<="&{d})'
    vat0 = 'INDEX(yd_vat_out,1)-INDEX(yd_vat_in,1)-INDEX(yd_vat_paid,1)'
    vat_m = 'SUMPRODUCT((yd_m>=1)*(yd_m<=选月)*(yd_vat_out-yd_vat_in-yd_vat_paid))'
    mk = lambda col_: dict(
        cash=f'SUMIFS({col_["zb"]},zb_type,"<>私户")+SUMIFS({col_["zb"]},zb_type,"私户",{col_["zb"]},">0")',
        ar=f'SUMIFS({col_["h"]},wd_type_i,1,{col_["h"]},">0")',
        pre=f'SUMIFS({col_["h"]},wd_type_i,"<>1",{col_["h"]},">0")',
        oth_r=f'SUMIF({col_["o"]},">0")',
        tbd_r=f'MAX(0,{tbd(col_["d"])})',
        inv_r=inv(1, col_['d']),
        inv_f=inv(2, col_['d']),
        ap=f'-SUMIFS({col_["h"]},wd_type_i,"<>1",{col_["h"]},"<0")',
        adv=f'-SUMIFS({col_["h"]},wd_type_i,1,{col_["h"]},"<0")',
        oth_p=f'-SUMIF({col_["o"]},"<0")',
        own=f'-SUMIFS({col_["zb"]},zb_type,"私户",{col_["zb"]},"<0")',
        tbd_p=f'MAX(0,-{tbd(col_["d"])})',
        vat=f'期初税费+{vat0}+{col_["vat"]}',
        cap=cap(col_['d']),
        re=f'开账倒算+INDEX(yd_net,1)+{col_["ytd"]}',
    )
    month = mk(dict(zb='zb_m1', h='wd_h_e', o='wd_o_e', d='月末', vat=vat_m, ytd='SUMPRODUCT((yd_m>=1)*(yd_m<=选月)*yd_net)'))
    year0 = mk(dict(zb='zb_y0', h='wd_h_y0', o='wd_o_y0', d='(年初-1)', vat='0', ytd='0'))
    lines = [
        ('资产', None, True, None),
        ('货币资金', 'cash', False, '公户、现金、微信等＋私户的正数'),
        ('应收账款', 'ar', False, '客户欠我们的（按客户，正数加起来）'),
        ('预付账款', 'pre', False, '我们多付给矿场、加工厂、车队等的'),
        ('其他应收款', 'oth_r', False, '借出、押金保证金（资金台帐往来类，正数）'),
        ('其他应收款（待查）', 'tbd_r', False, '资金台帐类别、往来单位、对方账户没选对的支出'),
        ('存货：原石（在加工厂）', 'inv_r', False, '原石进销存的期末金额'),
        ('存货：成品（砂石）', 'inv_f', False, '成品进销存的期末金额'),
        ('资产合计', 'SUMA', True, None),
        (None, None, False, None),
        ('负债', None, True, None),
        ('应付账款', 'ap', False, '欠矿场、加工厂、车队等的'),
        ('预收账款', 'adv', False, '客户多付的'),
        ('其他应付款', 'oth_p', False, '借入、押金（资金台帐往来类，负数）'),
        ('其他应付款（私户垫付）', 'own', False, '老板个人账户替公司付多了（私户余额负数）'),
        ('其他应付款（待查）', 'tbd_p', False, '资金台帐类别、往来单位、对方账户没选对的收入'),
        ('应交税费（增值税；负数＝留抵）', 'vat', False, '期初＋销项税－可抵扣的进项税－交的增值税'),
        ('负债合计', 'SUML', True, None),
        (None, None, False, None),
        ('所有者权益', None, True, None),
        ('实收资本', 'cap', False, '期初实收资本＋股东投入－股东取回'),
        ('未分配利润', 're', False, '开账时倒算＋以前年度利润＋本年利润（1 月到选的月份）'),
        ('所有者权益合计', 'SUME', True, None),
        ('负债和所有者权益合计', 'SUMLE', True, None),
        (None, None, False, None),
        ('核对（资产－负债－权益，应为 0）', 'CHK', True, None),
    ]
    row = 6
    pos = {}
    for label, key, bold, note_ in lines:
        if label is None:
            row += 1
            continue
        pos[key or label] = row
        if key is None:
            section(ws, row, label)
            row += 1
            continue
        plain(ws, row, 'A', label).font = F_TOTAL if bold else F_PLAIN
        for col_, src in (('B', month), ('C', year0)):
            if key == 'SUMA':
                f = f'=SUM({col_}{pos["cash"]}:{col_}{pos["inv_f"]})'
            elif key == 'SUML':
                f = f'=SUM({col_}{pos["ap"]}:{col_}{pos["vat"]})'
            elif key == 'SUME':
                f = f'={col_}{pos["cap"]}+{col_}{pos["re"]}'
            elif key == 'SUMLE':
                f = f'={col_}{pos["SUML"]}+{col_}{pos["SUME"]}'
            elif key == 'CHK':
                f = f'=ROUND({col_}{pos["SUMA"]}-{col_}{pos["SUMLE"]},2)'
            else:
                f = '=' + src[key]
            (total if bold else plain)(ws, row, col_, f, MONEY)
        plain(ws, row, 'D', note_ or '').font = F_HELPER
        row += 1
    chk = pos['CHK']
    cf_bad(ws, f'B{chk}:C{chk}', f'ABS(B{chk})>0.005')
    helper(ws, 2, 'F', '开账倒算')
    helper(ws, 3, 'F', f'=ROUND(SUM({r.acc("open")})+SUM(wd_h0)+SUM(wd_o0)+SUM({r.qk("amt_u")})-期初税费-期初实收资本,2)', MONEY)
    nm('开账倒算', f"'{ZC}'!$F$3")
    ws.column_dimensions['F'].hidden = True
    ws.freeze_panes = 'B6'
    landscape(ws, portrait=True)
    ROWS['zc'] = pos
    nm('zc_check', f"'{ZC}'!$B${chk}")
    PRINT[ZC] = f"'{ZC}'!$A$1:$D${row - 1}"


# ===================================================================================== 原石进销存 / 成品进销存
def build_inv(ws, r, cat):
    raw = cat == 1
    last_col = 'P'
    title(ws, f'{"原石" if raw else "成品"}进销存（按加工厂、品种；数量是吨，金额是成本；期间在【首页】改）', last_col)
    note(ws, ('每个加工厂的每个原石品种一行：期初＋采购入库－加工投料－销售出库±盘点＝期末。金额按移动加权平均成本（库存流水），'
              '采购入库＝金额＋运费（一般计税时专票的税额不算），投料、销售按出库那天的均价。' if raw else
              '每个加工厂的每个成品规格一行：期初＋加工产出＋外购入库－销售出库±盘点＝期末。加工产出的成本＝那一批投料的原石成本＋加工费，'
              '按产出吨数×分摊系数分；销售按出库那天的均价（库存流水）。') + '盘点＝实盘－账面（正＝盘盈，负＝盘亏）。', last_col, height=48)
    period_line(ws, 3, last_col)
    kname = 'kd_kr' if raw else 'kd_kf'
    K = lambda key: (lambda i, x: f'INDEX(kd_{key},{i})')
    neg = lambda key: (lambda i, x: f'-INDEX(kd_{key},{i})')
    mid = ([('F', '采购入库（吨）', 11, TONF, K('q1')), ('G', '采购入库金额', 13, MONEY, K('v1')),
            ('H', '加工投料（吨）', 11, TONF, neg('q2')), ('I', '加工投料金额', 13, MONEY, neg('v2'))] if raw else
           [('F', '加工产出（吨）', 11, TONF, K('q3')), ('G', '加工产出金额', 13, MONEY, K('v3')),
            ('H', '外购入库（吨）', 11, TONF, K('q1')), ('I', '外购入库金额', 13, MONEY, K('v1'))])
    cols = ([('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '加工厂', 11, None, K('yname')), ('C', '品种／规格', 14, None, K('pname')),
             ('D', '期初（吨）', 11, TONF, K('qo')), ('E', '期初金额', 13, MONEY, K('vo'))] + mid +
            [('J', '销售出库（吨）', 11, TONF, neg('q4')), ('K', '销售出库金额', 13, MONEY, neg('v4')),
             ('L', '盘盈盘亏（吨）', 10, TONF, K('q5')), ('M', '盘盈盘亏金额', 12, MONEY, K('v5')),
             ('N', '期末（吨）', 11, TONF, K('qc')), ('O', '期末金额', 13, MONEY, K('vc')), ('P', '期末均价', 9, UNIT, K('avg'))])
    last = listing(ws, 5, ROWS['kd_n'], kname, cols, 'R', height=36, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    sums = {'D': 'qo', 'E': 'vo', 'J': 'q4', 'K': 'v4', 'L': 'q5', 'M': 'v5', 'N': 'qc', 'O': 'vc'}
    sums.update({'F': 'q1', 'G': 'v1', 'H': 'q2', 'I': 'v2'} if raw else {'F': 'q3', 'G': 'v3', 'H': 'q1', 'I': 'v1'})
    for colx, key in sums.items():
        sign = '-' if key in ('q2', 'v2', 'q4', 'v4') else ''
        total(ws, 6, colx, f'={sign}SUMIFS(kd_{key},kd_cat,{cat},kd_act,1)', MONEY if key.startswith('v') else TONF)
    total(ws, 6, 'P', f'=IF(N6>0.0005,O6/N6,"")', UNIT)
    cf_bad(ws, f'N7:N{last}', 'N(N7)<-0.0005')
    ws.freeze_panes = 'D7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'S', 6, kname, last_col, last)
    ROWS['inv' + str(cat)] = dict(list0=7, tot=6)


# ===================================================================================== 销售汇总
def build_xh(ws, r):
    last_col = 'L'
    title(ws, '销售汇总（按客户、按品种；期间在【首页】改）', last_col)
    note(ws, '本期的销售：吨数、含税金额、不含税收入、销售成本（库存流水的移动加权平均）、送货运费（送到的）、毛利＝不含税收入－销售成本－送货运费。'
             '均价＝含税金额÷吨数。每一车的明细看录入本【销售明细】，客户的欠款看【应收账款】【往来对账单】。', last_col, height=36)
    period_line(ws, 3, last_col)
    section(ws, 5, '① 按客户')
    W = lambda key: (lambda i, x: f'INDEX(wd_{key},{i})')
    gp = lambda i, x: f'INDEX(wd_s_net,{i})-INDEX(wd_s_cost,{i})-INDEX(wd_s_frt,{i})'
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '客户', 16, None, W('name')), ('C', '车数', 7, INT, W('s_n')),
            ('D', '吨数', 11, TONF, W('s_qty')), ('E', '含税金额', 14, MONEY, W('s_amt')), ('F', '不含税收入', 14, MONEY, W('s_net')),
            ('G', '销售成本', 14, MONEY, W('s_cost')), ('H', '送货运费', 12, MONEY, W('s_frt')), ('I', '毛利', 13, MONEY, gp),
            ('J', '毛利率', 8, PCT, lambda i, x: f'IF(INDEX(wd_s_net,{i})=0,"",({gp(i, x)})/INDEX(wd_s_net,{i}))'),
            ('K', '含税均价', 10, UNIT, lambda i, x: f'IF(INDEX(wd_s_qty,{i})=0,"",INDEX(wd_s_amt,{i})/INDEX(wd_s_qty,{i}))')]
    last1 = listing(ws, 6, N_DW, 'wd_k_s', cols, 'N', height=30, skip=1)
    total(ws, 7, 'A')
    total(ws, 7, 'B', '合计')
    for colx, key in (('C', 's_n'), ('D', 's_qty'), ('E', 's_amt'), ('F', 's_net'), ('G', 's_cost'), ('H', 's_frt')):
        total(ws, 7, colx, f'=SUM(wd_{key})', INT if key == 's_n' else TONF if key == 's_qty' else MONEY)
    total(ws, 7, 'I', '=F7-G7-H7', MONEY)
    total(ws, 7, 'J', '=IF(F7=0,"",I7/F7)', PCT)
    total(ws, 7, 'K', '=IF(D7=0,"",E7/D7)', UNIT)
    # ② 按品种
    top = last1 + 2
    section(ws, top, '② 按品种／规格')
    heads(ws, top + 1, 'A', ['序号', '品种／规格', '车数', '吨数', '含税金额', '不含税收入', '销售成本', '送货运费', '毛利', '毛利率', '含税均价',
                             '每吨成本'], height=30)
    tr2 = top + 2
    l0 = tr2 + 1
    sd = lambda k, j: f'SUMIFS(sd_{k},sd_pz,{j},{per("sd_date")})'
    for j in range(1, N_PZ + 1):
        x = l0 + j - 1
        helper(ws, x, 'P', f'=IF(COUNTIFS(sd_pz,{j},sd_ok,1,{per("sd_date")})>0,1,0)', INT)
        helper(ws, x, 'Q', f'=SUM($P${l0}:P{x})', INT)
        helper(ws, x, 'R', f'=IFERROR(MATCH({j},$Q${l0}:$Q${l0 + N_PZ - 1},0),0)', INT)
        it = f'$R{x}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        vals = {'A': (g(str(j)), INT), 'B': (g(f'INDEX({r.pz("name")},{it})&""'), None),
                'C': (g(f'COUNTIFS(sd_pz,{it},sd_ok,1,{per("sd_date")})'), INT), 'D': (g(sd('qty', it)), TONF),
                'E': (g(sd('amt', it)), MONEY), 'F': (g(sd('net', it)), MONEY), 'G': (g(sd('cost', it)), MONEY),
                'H': (g(sd('fcost', it)), MONEY), 'I': (g(f'F{x}-G{x}-H{x}'), MONEY), 'J': (g(f'IF(F{x}=0,"",I{x}/F{x})'), PCT),
                'K': (g(f'IF(D{x}=0,"",E{x}/D{x})'), UNIT), 'L': (g(f'IF(D{x}=0,"",G{x}/D{x})'), UNIT)}
        for cc, (f, fm) in vals.items():
            plain(ws, x, cc, f, fm).border = Border()
    l9 = l0 + N_PZ - 1
    lined(ws, f'A{l0}:L{l9}', f'$R{l0}>0')
    total(ws, tr2, 'A')
    total(ws, tr2, 'B', '合计')
    for cc in 'CDEFGHI':
        total(ws, tr2, cc, f'=SUM({cc}{l0}:{cc}{l9})', INT if cc == 'C' else TONF if cc == 'D' else MONEY)
    total(ws, tr2, 'J', f'=IF(F{tr2}=0,"",I{tr2}/F{tr2})', PCT)
    total(ws, tr2, 'K', f'=IF(D{tr2}=0,"",E{tr2}/D{tr2})', UNIT)
    total(ws, tr2, 'L', f'=IF(D{tr2}=0,"",G{tr2}/D{tr2})', UNIT)
    for cc in 'PQR':
        ws.column_dimensions[cc].hidden = True
    ws.column_dimensions['L'].width = 10
    ROWS['xh'] = dict(list0=8, tot=7, pz0=l0, pztot=tr2)
    ws.freeze_panes = 'C5'
    landscape(ws)
    helper(ws, 2, 'S', f'={l0 - 1}+MAX(1,MAX(Q{l0}:Q{l9}))', INT)
    ws.column_dimensions['S'].hidden = True
    PRINT[XH] = f"'{XH}'!$A$1:INDEX('{XH}'!$L$1:$L${l9},'{XH}'!$S$2)"


# ===================================================================================== 应收账款 / 应付账款
def build_party(ws, r, kind):
    kh = kind == 'kh'
    who, k = ('客户', 'wd_k_ar') if kh else ('供应商（矿场、加工厂、车队等）', 'wd_k_ap')
    v, od = ('收', '逾期') if kh else ('付', '到期没付')
    sg = '' if kh else '-'
    W = lambda key, sign='': (lambda i, x: f'{sign}INDEX(wd_{key},{i})')
    goods = lambda i, x: (f'{sg}(INDEX(wd_sale,{i})+INDEX(wd_fyr,{i})-(INDEX(wd_buy,{i})+INDEX(wd_bfrt,{i})+INDEX(wd_sfrt,{i})'
                          f'+INDEX(wd_fee,{i})+INDEX(wd_fyp,{i})))')
    types = ','.join(f'"{t}"' for t in DW_TYPES)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '单位', 16, None, W('name')),
            ('C', '类型', 9, None, lambda i, x: f'IF(INDEX(wd_type_i,{i})=0,"",CHOOSE(INDEX(wd_type_i,{i}),{types}))'),
            ('D', f'期初应{v}', 13, MONEY, W('h_s0', sg)),
            ('E', '本期销售' if kh else '本期应付\n（采购、运费、加工费、费用）', 15, MONEY, goods),
            ('F', f'本期{v}款', 13, MONEY, lambda i, x: f'{"-" if kh else ""}INDEX(wd_cash,{i})'),
            ('G', f'期末应{v}\n（负数＝预{v}）', 14, MONEY, W('h_e', sg)), ('H', '还没到期', 13, MONEY, W('nd')),
            ('I', f'{od}\n3 个月内', 12, MONEY, lambda i, x: f'INDEX(wd_u0,{i})-INDEX(wd_u3,{i})'),
            ('J', f'{od}\n3～6 个月', 12, MONEY, lambda i, x: f'INDEX(wd_u3,{i})-INDEX(wd_u6,{i})'),
            ('K', f'{od}\n6～12 个月', 12, MONEY, lambda i, x: f'INDEX(wd_u6,{i})-INDEX(wd_u12,{i})'),
            ('L', f'{od}\n1 年以上', 12, MONEY, W('u12')),
            ('M', f'最近一次{v}款', 12, DATE, lambda i, x: nz_date(f'INDEX(wd_last_cash,{i})')),
            ('N', '账期\n（月）', 6, INT, W('term')), ('O', '联系人', 10, None, W('contact')), ('P', '电话', 13, None, W('phone'))]
    last_col = 'P'
    title(ws, f'{"应收" if kh else "应付"}账款（按{who}；期间在【首页】改）', last_col)
    note(ws, (f'每个有往来的{who}一行。期初＝起始日以前{"欠我们" if kh else "我们欠他"}的（含【往来单位】的期初），本期'
              f'{"销售＝销售明细的金额" if kh else "应付＝原石采购的金额、运费、加工费、费用登记"}，本期{v}款＝资金台帐收付货款，'
              f'期末＝期初＋本期－{v}款（月末）。{od}按账期算（往来单位的账期，空着＝默认账期；到期日＝日期＋账期），'
              f'这家所有的{v}款先冲最早到期的。每一笔的明细看【往来对账单】。'), last_col, height=48)
    period_line(ws, 3, last_col)
    ws.merge_cells(f'A4:{last_col}4')
    act = f'wd_act_{"ar" if kh else "ap"}'
    owe = f'SUMIFS(wd_owed,{act},1,wd_owed,">0")'
    plain(ws, 4, 'A', f'="共 "&MAX({k})&" 个；期末{"客户欠我们" if kh else "我们欠"} "&{money_text(owe)}'
                      f'&"，其中{od} "&{money_text(f"SUMIFS(wd_u0,{act},1)")}'
                      f'&"，{od} 3 个月以上 "&{money_text(f"SUMIFS(wd_u3,{act},1)")}').font = F_PLAIN
    ws['A4'].border = Border()
    last = listing(ws, 5, N_DW, k, cols, 'R', height=60, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    for colx in 'DEFGHIJKL':
        total(ws, 6, colx, f'=SUM({colx}7:{colx}{last})', MONEY)
    for colx in 'MNOP':
        total(ws, 6, colx)
    cf_remind(ws, f'I7:L{last}', 'N(I7)>0.005')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'S', 6, k, last_col, last)
    ROWS[f'party_{kind}'] = dict(list0=7, tot=6)


# ===================================================================================== 发票汇总
RATE_LABELS = ['13%', '9%', '6%', '3%', '1%', '0%', '其他']


def build_fh(ws, r):
    last_col = 'J'
    title(ws, '发票汇总（开出、收到的发票；期间在【首页】改）', last_col)
    note(ws, '把电子税务局导出的发票整张贴到录入本【销项发票】【进项发票】，这里自动汇总。① 本期按税率：张数、金额、税额、价税合计（作废的不算，红字照算）。'
             '② 选的年份每个月。③④ 按客户、供应商：未开票（未收票）＝期初＋票种是专票、普票的销售（采购、运费、加工费、费用）－已开（收）的发票；'
             '票种是不开票（无票）的不算。', last_col, height=48)
    period_line(ws, 3, last_col)
    x, j = r.xx, r.jx
    ws.merge_cells(f'A4:{last_col}4')
    unk = (f'COUNTIFS({x("use")},1,{x("party_i")},0,{per(x("date_u"))})+COUNTIFS({j("use")},1,{j("party_i")},0,{per(j("date_u"))})')
    plain(ws, 4, 'A', f'=IF({unk}=0,"✔ 本期的发票都对上了往来单位","✘ 有 "&{unk}&" 张发票没对上往来单位：到录入本发票表看红字，手选「对应单位」")')
    ws['A4'].border = Border()
    cf_bad(ws, 'A4', 'LEFT($A$4,1)="✘"')
    section(ws, 6, '① 本期按税率')
    heads(ws, 7, 'A', ['税率', '销项张数', '销项金额', '销项税额', '销项价税合计', '进项张数', '进项金额', '进项税额', '进项价税合计',
                       '销项税额－进项税额'], height=30)
    for b in range(1, 8):
        rr = 7 + b
        xc = lambda F: f'{F("rb")},{b},{per(F("date_u"))}'
        plain(ws, rr, 'A', RATE_LABELS[b - 1])
        plain(ws, rr, 'B', f'=COUNTIFS({x("first")},1,{xc(x)})', INT)
        plain(ws, rr, 'C', f'=SUMIFS({x("amt")},{x("use")},1,{xc(x)})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({x("tax")},{x("use")},1,{xc(x)})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({x("total")},{x("use")},1,{xc(x)})', MONEY)
        plain(ws, rr, 'F', f'=COUNTIFS({j("first")},1,{xc(j)})', INT)
        plain(ws, rr, 'G', f'=SUMIFS({j("amt")},{j("use")},1,{xc(j)})', MONEY)
        plain(ws, rr, 'H', f'=SUMIFS({j("tax")},{j("use")},1,{xc(j)})', MONEY)
        plain(ws, rr, 'I', f'=SUMIFS({j("total")},{j("use")},1,{xc(j)})', MONEY)
        plain(ws, rr, 'J', f'=ROUND(D{rr}-H{rr},2)', MONEY)
    tr_ = 15
    total(ws, tr_, 'A', '合计')
    for cc in 'BCDEFGHIJ':
        total(ws, tr_, cc, f'=SUM({cc}8:{cc}14)', INT if cc in 'BF' else MONEY)
    m_sec = tr_ + 2
    section(ws, m_sec, '="② 按月（"&选年&" 年）"')
    heads(ws, m_sec + 1, 'A', ['月份', '销项价税合计', '销项税额', '进项价税合计', '进项税额', '销项税额－进项税额', '销项张数', '进项张数'], height=30)
    m0 = m_sec + 2
    for m in range(1, 13):
        rr = m0 + m - 1
        helper(ws, rr, 'W', f'=DATE(选年,{m},1)', DATE)
        helper(ws, rr, 'X', f'=DATE(选年,{m + 1},1)-1', DATE)
        inm = lambda rng_: f'{rng_},">="&$W{rr},{rng_},"<="&$X{rr}'
        plain(ws, rr, 'A', f'=选年&"年{m}月"')
        plain(ws, rr, 'B', f'=SUMIFS({x("total")},{x("use")},1,{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'C', f'=SUMIFS({x("tax")},{x("use")},1,{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({j("total")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({j("tax")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'F', f'=ROUND(C{rr}-E{rr},2)', MONEY)
        plain(ws, rr, 'G', f'=COUNTIFS({x("first")},1,{inm(x("date_u"))})', INT)
        plain(ws, rr, 'H', f'=COUNTIFS({j("first")},1,{inm(j("date_u"))})', INT)
    mt = m0 + 12
    total(ws, mt, 'A', '全年')
    for cc in 'BCDEFGH':
        total(ws, mt, cc, f'=SUM({cc}{m0}:{cc}{mt - 1})', INT if cc in 'GH' else MONEY)
    ws.column_dimensions['W'].hidden = True
    ws.column_dimensions['X'].hidden = True
    sec = []
    top = mt + 2
    for kind, label, verb, kn in (('kh', '③ 按客户（要开票的、或者开了票的）', '开', 'wd_k_ic'), ('gy', '④ 按供应商（要收票的、或者收了票的）', '收', 'wd_k_is')):
        section(ws, top, label)
        P = lambda key: (lambda i, xx: f'INDEX(wd_{key},{i})')
        cols = [('A', '序号', None, INT, lambda i, xx: str(xx)), ('B', '客户' if kind == 'kh' else '供应商', 16, None, P('name')),
                ('C', f'期初未{verb}票', 13, MONEY, P('ninv0')), ('D', f'本期应{verb}票', 13, MONEY, P('needp')),
                ('E', f'本期已{verb}票', 13, MONEY, P('invd')), ('F', f'期末未{verb}票', 13, MONEY, P('ninv1')),
                ('G', '状态', 16, None, lambda i, xx: (f'IF(ABS(INDEX(wd_ninv1,{i}))<0.005,"已{verb}齐",IF(INDEX(wd_ninv1,{i})>0,"还要{verb} "&'
                                                         f'{money_text(f"INDEX(wd_ninv1,{i})")},"多{verb}了 "&{money_text(f"-INDEX(wd_ninv1,{i})")}))'))]
        last = listing(ws, top + 1, N_DW, kn, cols, 'N' if kind == 'kh' else 'O')
        cf_remind(ws, f'G{top + 2}:G{last}', f'LEFT(G{top + 2},2)="还要"')
        cf_bad(ws, f'G{top + 2}:G{last}', f'LEFT(G{top + 2},1)="多"')
        sec.append(dict(top=top, list0=top + 2, last=last))
        top = last + 2
    ROWS['fh'] = dict(r0=8, tot=tr_, m0=m0, mt=mt, sec=sec)
    widths(ws, {'A': 12, 'B': 16, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 16})
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'P', f'={sec[1]["list0"] - 1}+MAX(1,MAX(wd_k_is))', INT)
    ws.column_dimensions['P'].hidden = True
    PRINT[FH] = f"'{FH}'!$A$1:INDEX('{FH}'!$J$1:$J${sec[1]['last']},'{FH}'!$P$2)"


# ===================================================================================== 使用说明
def build_sm(ws, r):
    title(ws, f'{CO} · 使用说明（录入本＋报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide102j.GUIDE:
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
ENTRY_TIPS = [('基础资料（设置）', JC, 'C', SET['name'], SET['stmt_note']), ('基础资料（账户）', JC, ACCc['tip'], ACC0, ACC1),
              ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1), ('往来单位', DW, DWc['tip'], R0, DW1), ('品种', PZ, PZc['tip'], R0, PZ1),
              ('期初库存', PZ, QKc['tip'], QK0, QK1), ('加工价格', JJ, JJc['tip'], R0, JJ1), ('原石采购', CG, CGc['tip'], R0, CG1),
              ('委外加工', JG, JGc['tip'], R0, JG1), ('销售明细', XS, XSc['tip'], R0, XS1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1),
              ('费用登记', FY, FYc['tip'], R0, FY1), ('库存盘点', PD, PDc['tip'], R0, PD1), ('销项发票', XX, FPc['tip'], R0, XX1),
              ('进项发票', JX, FPc['tip'], R0, JX1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页"', 'H', height=30)
    note(ws, '黄格选年份、月份（空着＝最后一笔记录的月份）和范围（本月或本年 1 月到选的月份）：本期的收入、成本、进销存、销售、收付按这个期间，'
             '余额、库存、应收应付都算到选的月份月底。天天记的都在录入本：原石采购、委外加工、销售明细、资金台帐，发票从电子税务局导出整张贴进去。'
             '两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点名字可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"，计税方式："&计税方式&"）",{no_link}),'
                       f'{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年份（空＝最后一笔的年份）').font = F_TOTAL
    plain(ws, 4, 'C', '月份（空＝最后一笔的月份）').font = F_TOTAL
    plain(ws, 4, 'E', '范围').font = F_TOTAL
    plain(ws, 4, 'G', '="期间："&期间').font = F_SECTION
    ws.merge_cells('G4:H4')
    dv_list(ws, '本月,本年', 'F4')
    widths(ws, {'A': 34, 'B': 15, 'C': 26, 'D': 9, 'E': 32, 'F': 15, 'G': 15, 'H': 10})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 本期经营')
    heads(ws, rr + 1, 'A', ['项目', '金额'])
    lr = ROWS['lr']
    ysum = lambda key: f'SUMPRODUCT((yd_m>=IF(本年=1,1,选月))*(yd_m<=选月)*yd_{key})'
    left = [('营业收入（不含税）', ysum('rev'), LR, MONEY), ('营业成本', ysum('cogs'), LR, MONEY), ('毛利', ysum('gross'), LR, MONEY),
            ('净利润', ysum('net'), LR, MONEY), ('销售吨数', ysum('s_qty'), XH, TONF), ('采购原石吨数', ysum('q_buy'), YJ, TONF),
            ('加工投料吨数', ysum('q_in'), JD, TONF), ('加工产出吨数', ysum('q_out'), JD, TONF), ('加工费（含税）', ysum('fee'), JD, MONEY),
            ('收客户货款', f'-SUMIFS(wd_cash,wd_type_i,1)', YS, MONEY), ('付供应商货款', f'SUMIFS(wd_cash,wd_type_i,"<>1")', YF, MONEY)]
    for i, (label, f, sh, fm) in enumerate(left):
        c_ = plain(ws, rr + 2 + i, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'B', '=' + f, fm)
    zc = ROWS['zc']
    section(ws, rr, '② 月末', 'E')
    heads(ws, rr + 1, 'E', ['项目', '金额'])
    right = [('资金余额（所有账户）', f"='{ZB}'!H{ROWS['zb']['at']}", ZB, MONEY), ('应收账款（客户欠我们）', f"='{ZC}'!B{zc['ar']}", YS, MONEY),
             ('预收账款（客户先付的）', f"='{ZC}'!B{zc['adv']}", YS, MONEY), ('应付账款（我们欠的）', f"='{ZC}'!B{zc['ap']}", YF, MONEY),
             ('预付账款', f"='{ZC}'!B{zc['pre']}", YF, MONEY), ('原石库存（吨）', f"='{YJ}'!N6", YJ, TONF),
             ('原石库存金额', f"='{ZC}'!B{zc['inv_r']}", YJ, MONEY), ('成品库存（吨）', f"='{CJ}'!N6", CJ, TONF),
             ('成品库存金额', f"='{ZC}'!B{zc['inv_f']}", CJ, MONEY), ('应交增值税（负数＝留抵）', f"='{ZC}'!B{zc['vat']}", ZC, MONEY),
             ('资产负债表核对（应为 0）', f"='{ZC}'!B{zc['CHK']}", ZC, MONEY)]
    for i, (label, f, sh, fm) in enumerate(right):
        c_ = plain(ws, rr + 2 + i, 'E', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'F', f, fm)
    chk_row = rr + 2 + len(right) - 1
    cf_bad(ws, f'F{chk_row}', f'ABS(F{chk_row})>0.005')
    ROWS['home_left'] = rr + 2
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    section(ws, rr, '③ 要处理的问题（录入表里红字的行数；橙色「注意」看一下就行）')
    heads(ws, rr + 1, 'A', ['录入表', '红字', '注意'])
    ROWS['home_tips'] = rr + 2
    for i, (label, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        x = rr + 2 + i
        rng_ = r.c(sh, cl, r0, r1)
        c_ = plain(ws, x, 'A', f'=HYPERLINK("[{ENTRY_FILE}]\'{sh}\'!A1","{label}")' if r.ext else label)
        if r.ext:
            c_.font = F_LINK
        plain(ws, x, 'B', f'=SUMPRODUCT((LEN({rng_})>0)*(LEFT({rng_},2)<>"注意")*(LEFT({rng_},1)<>"（"))', INT)
        plain(ws, x, 'C', f'=SUMPRODUCT((LEFT({rng_},2)="注意")*1)', INT)
        cf_bad(ws, f'B{x}', f'B{x}>0')
        cf_remind(ws, f'C{x}', f'C{x}>0')
    x = rr + 2 + len(ENTRY_TIPS)
    c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{LS}\'!A1","库存流水（负库存、按进价算的）")')
    c_.font = F_LINK
    plain(ws, x, 'B', f'=SUMPRODUCT((LEFT(ls_tip,3)="负库存")*1)', INT)
    plain(ws, x, 'C', f'=SUMPRODUCT((LEFT(ls_tip,2)="注意")*1)', INT)
    cf_bad(ws, f'B{x}', f'B{x}>0')
    cf_remind(ws, f'C{x}', f'C{x}>0')
    ROWS['home_ls'] = x
    ws.merge_cells(f'A{x + 1}:C{x + 1}')
    c_ = plain(ws, x + 1, 'A', f'=IF(动账数>{NL},"✘ 库存流水只能放 {NL} 行，现在有 "&动账数&" 个进出：后面的没算，要开新的一本（或者把一天的几车合成一行记）",'
                               f'"库存流水用了 "&动账数&" 行（最多 {NL} 行）")')
    c_.border = Border()
    cf_bad(ws, f'A{x + 1}', f'LEFT($A${x + 1},1)="✘"')
    ROWS['home_cap'] = x + 1
    section(ws, rr, '④ 资金账户（月末余额）', 'E')
    heads(ws, rr + 1, 'E', ['账户', '余额', '类型'])
    a0 = ROWS['zb']['a0']
    ROWS['home_acc'] = rr + 2
    for jj in range(N_ACC):
        x = rr + 2 + jj
        plain(ws, x, 'E', f"='{ZB}'!A{a0 + jj}&\"\"").border = Border()
        plain(ws, x, 'F', f"=IF(E{x}=\"\",\"\",'{ZB}'!H{a0 + jj})", MONEY).border = Border()
        plain(ws, x, 'G', f"=IF(E{x}=\"\",\"\",'{ZB}'!B{a0 + jj})").border = Border()
    lined(ws, f'E{rr + 2}:G{rr + 1 + N_ACC}', f'$E{rr + 2}<>""')
    rr2 = max(rr + 3 + len(ENTRY_TIPS), rr + 2 + N_ACC) + 1
    section(ws, rr2, '⑤ 报表目录（点名字跳过去）')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr2 + 1 + i // 2, 'A' if i % 2 == 0 else 'C', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = rr2 + 1 + (len(VISIBLE) - 1) // 2 + 1
    ws.print_area = f'A1:H{end}'
    landscape(ws)
