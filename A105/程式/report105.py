"""Build A105-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 year / month
(B4 年份, D4 月份): 本月 = that month, 本年 = January to that month, balances are as of its last day (月末)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font
from openpyxl.workbook.defined_name import DefinedName
from rbase105 import *
from calc105 import esc, choose
import ledger105
import stmt105
import guide105

TABS = {HOME: TAB_NAVY, LR: TAB_BLUE, ZC: TAB_BLUE, XL: TAB_GREEN, JH: TAB_GREEN, HG: TAB_ORANGE, YS: TAB_GREEN, DZK: TAB_GREEN,
        YF: TAB_GREEN, DZG: TAB_GREEN, GZH: TAB_GREEN, ZB: TAB_BLUE, FPH: TAB_PURPLE, SM: TAB_GRAY}
SET_TIP_ROW = SET['stmt'] + 2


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
    ledger105.build_htd(s[HTD], r)
    ledger105.build_pd(s[KD], r, 'kh')
    ledger105.build_pd(s[GD], r, 'gy')
    ledger105.build_yd(s[YD], r)
    ledger105.build_jd(s[JD], r)
    ledger105.build_hdd(s[HDD], r)
    ledger105.build_ygd(s[YGD], r)
    ledger105.build_cpd(s[CPD], r)
    ledger105.build_dzd(s[DZD], r)
    build_zb(s[ZB], r)
    build_lr(s[LR], r)
    build_zc(s[ZC], r)
    build_xl(s[XL], r)
    build_jh(s[JH], r)
    build_hg(s[HG], r)
    build_party(s[YS], r, 'kh')
    build_party(s[YF], r, 'gy')
    stmt105.build_st(s[DZK], r, 'kh')
    stmt105.build_st(s[DZG], r, 'gy')
    build_gzh(s[GZH], r)
    build_fph(s[FPH], r)
    build_sm(s[SM])
    build_home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================================== helpers
def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def period_line(ws, row, last, text='="期间："&期间&"（在【首页】改年份、月份；本年＝1 月到选的月份，余额都是月底的）"'):
    ws.merge_cells(f'A{row}:{last}{row}')
    plain(ws, row, 'A', text).font = F_SECTION
    ws[f'A{row}'].border = Border()


def listing(ws, r_head, n, kname, cols, hid, height=36, skip=0):
    """a list under header row r_head (skip = rows left free between the header and the list, e.g. a totals row): row x shows the
    x-th item (MATCH(x, running count)); cols = (letter, header, width, fmt, fn(i, x) -> formula body); returns the last row"""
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
            plain(ws, rr, colx, f'=IF({i}=0,"",{fn(i, x)})', fm).border = Border()
    last = r_head + n
    lined(ws, f'{cols[0][0]}{r_head + 1}:{cols[-1][0]}{last}', f'${hid}{r_head + 1}>0')
    ws.column_dimensions[hid].hidden = True
    return last


def tot_row(ws, row, cols, sums, label='合计', label_col='B'):
    """a totals row over a listing: sums = {letter: formula or None (SUM of the column below)}"""
    for colx, *_ in cols:
        total(ws, row, colx)
    total(ws, row, label_col, label)
    for colx, f in sums.items():
        fm = [c[3] for c in cols if c[0] == colx][0]
        total(ws, row, colx, f, fm)


def print_to(ws, hc, top, kname, last_col, last_row):
    helper(ws, 2, hc, f'={top}+MAX(1,MAX({kname}))', INT)
    ws.column_dimensions[hc].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last_row},'{t}'!${hc}$2)"


YSUM = lambda key: f'SUMIFS(ydd_{key},ydd_m,">=1",ydd_m,"<="&选月)'


# ===================================================================================== 利润表
LR_LINES = [  # label, key in 月度底稿 (or keys joined by +), bold, note
    ('一、营业收入（服务费，不含税）', 'rev', True, '确认金额÷(1＋税率)，算在服务月份；没确认的先按计算金额暂估'),
    ('　　其中：药企已确认', 'rev_c', False, '【服务费结算】状态「已确认」的'),
    ('　　　　　待确认（暂估）', 'rev_p', False, '待确认、有异议的'),
    ('二、营业成本', 'cogs', True, None),
    ('　　推广服务费', 'c_pr', False, '推广服务商、个体户、灵活用工平台（成本登记＋资金台帐）'),
    ('　　活动会议费', 'c_act', False, '学术会议、科室会、市场调研'),
    ('　　其他直接成本', 'c_oth', False, '推广差旅、物料'),
    ('　　推广人员工资社保', 'c_wage', False, '员工「工资计入」选营业成本的：工资（不含提成）＋公司社保公积金'),
    ('　　提成佣金', 'c_comm', False, '【佣金提成】'),
    ('　　减：可抵扣的进项税额', 'ded', False, '一般纳税人收到的专票：抵扣的进项税不是成本'),
    ('三、毛利', 'gross', True, None),
    ('　　毛利率', 'RATE', False, None),
    ('　　加：其他收益', 'oi', False, '政府补助、增值税减免'),
    ('四、期间费用', 'e_sell+e_admin+e_fin', True, None),
    ('　　销售费用', 'e_sell', False, '＋工资计入销售费用的员工工资社保'),
    ('　　管理费用', 'e_admin', False, '房租、办公、招待、专业服务＋管理人员工资社保'),
    ('　　财务费用', 'e_fin', False, '手续费、利息（利息收入冲减）'),
    ('税金及附加', 'e_tax', False, '附加税费按（销项税额－可抵扣进项税）×附加税费率估算，加印花税等'),
    ('五、营业利润', 'op', True, None),
    ('　　营业外收入', 'nin', False, None),
    ('　　营业外支出', 'nout', False, None),
    ('六、利润总额', 'pbt', True, None),
    ('　　所得税', 'e_it', False, '资金台帐交的企业所得税'),
    ('七、净利润', 'net', True, None),
    (None, None, False, None),
    ('参考：确认金额（含税）', 'amt', False, '收入＋销项税额'),
    ('参考：销项税额（按结算）', 'vat', False, '记在应交税费'),
    ('参考：附加税费（估算）', 'sur', False, '已经算在税金及附加里'),
    ('参考：服务费结算笔数', 'n_set', False, None),
    ('参考：推广活动次数', 'n_act', False, None),
    ('参考：收委托方款', 'recv', False, None),
    ('参考：付供应商款', 'paid', False, None),
    ('参考：资金收入（不含内部转账）', 'cash_in', False, None),
    ('参考：资金支出（不含内部转账）', 'cash_out', False, None),
]
COUNTS = ('n_set', 'n_act')


def build_lr(ws, r):
    title(ws, '利润表（按月，年份在【首页】改；收入按服务月份，成本费用按发生）', 'O')
    note(ws, '营业收入＝【服务费结算】的确认金额（含税）÷(1＋税率)，算在服务月份；销项税额记应交税费。成本：【成本登记】按日期、【资金台帐】成本类'
             '按付款日期、工资按工资月份、提成按月份。一般纳税人收到的专票可以抵扣的进项税冲减成本。附加税费按（销项税额－可抵扣进项税）×附加税费率'
             '估算（不分月留抵）。本年合计＝1 月到首页选的月份（后面的月份灰色，只是参考）。', 'O', height=48)
    period_line(ws, 3, 'O', '="年份："&选年&"年（本年合计到 "&选月&" 月）"')
    heads(ws, 5, 'A', ['项目'] + [f'{m}月' for m in range(1, 13)] + ['本年合计', '说明'], height=24)
    ws.column_dimensions['A'].width = 30
    for m in range(1, 13):
        ws.column_dimensions[CL(1 + m)].width = 11.5
    ws.column_dimensions['N'].width = 13
    ws.column_dimensions['O'].width = 48
    row = 6
    pos = {}
    for label, key, bold, note_ in LR_LINES:
        if label is None:
            row += 1
            continue
        pos[label] = row
        cell = plain(ws, row, 'A', label)
        if bold:
            cell.font = F_TOTAL
        fm = PCT if key == 'RATE' else INT if key in COUNTS else MONEY
        for m in range(1, 13):
            col_ = CL(1 + m)
            if key == 'RATE':
                f = f'=IF(N({col_}{pos["一、营业收入（服务费，不含税）"]})=0,"",{col_}{pos["三、毛利"]}/{col_}{pos["一、营业收入（服务费，不含税）"]})'
            else:
                f = '=' + '+'.join(f'INDEX(ydd_{k},{m + 1})' for k in key.split('+'))
            (total if bold else plain)(ws, row, col_, f, fm)
        if key == 'RATE':
            fN = f'=IF(N(N{pos["一、营业收入（服务费，不含税）"]})=0,"",N{pos["三、毛利"]}/N{pos["一、营业收入（服务费，不含税）"]})'
        else:
            fN = f'=SUMPRODUCT((COLUMN(B{row}:M{row})-1<=选月)*B{row}:M{row})'
        (total if bold else plain)(ws, row, 'N', fN, fm)
        plain(ws, row, 'O', note_ or '').font = F_HELPER
        row += 1
    ws.conditional_formatting.add(f'B6:M{row}', FormulaRule(formula=['COLUMN(B6)-1>选月'], font=Font(color='FFA6A6A6')))
    ws.freeze_panes = 'B6'
    landscape(ws)
    ROWS['lr'] = pos
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$O${row - 1}"


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last_col = 'I'
    title(ws, '资金汇总（每个账户的收支、余额；月份在【首页】改）', last_col)
    note(ws, '① 每个账户本月：月初余额＋本月收入－本月支出＋转入－转出＝月末余额，跟资金台帐那个账户记到月底的余额一样（内部转账只算转入、转出）。'
             '② 本月每个收支类别的收入、支出。③ 首页年份每个月的收支（不含内部转账）和月底所有账户的余额。这不是利润表：付供应商、股东投入、'
             '借款都算在里面。', last_col, height=36)
    period_line(ws, 3, last_col)
    z = r.zj
    win = per(z('date_u'), '(月初日+1)', '月末')
    section(ws, 5, '① 账户（本月）')
    heads(ws, 6, 'A', ['账户', '类型', '月初余额', '本月收入', '本月支出', '转入（内部转账）', '转出（内部转账）', '月末余额', '账号'], height=36)
    at = 7
    a0 = at + 1
    bal = lambda jj, d: (f'ROUND(N(INDEX({r.acc("open")},{jj}))+SUMIFS({z("net")},{z("acct_i")},{jj},{z("date_u")},"<="&{d})'
                         f'-SUMIFS({z("net")},{z("peer_u")},{jj},{z("date_u")},"<="&{d}),2)')
    for jj in range(1, N_ACC + 1):
        x = a0 + jj - 1
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'=TRIM(INDEX({r.acc("name")},{jj})&"")').border = Border()
        plain(ws, x, 'B', g(f'TRIM(INDEX({r.acc("type")},{jj})&"")')).border = Border()
        plain(ws, x, 'C', g(bal(jj, '月初日')), MONEY).border = Border()
        plain(ws, x, 'D', g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_u")},0,{z("net")},">0",{win})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_u")},0,{z("net")},"<0",{win})'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_u")},">0",{z("net")},">0",{win})'
                            f'-SUMIFS({z("net")},{z("peer_u")},{jj},{z("net")},"<0",{win})'), MONEY).border = Border()
        plain(ws, x, 'G', g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_u")},">0",{z("net")},"<0",{win})'
                            f'+SUMIFS({z("net")},{z("peer_u")},{jj},{z("net")},">0",{win})'), MONEY).border = Border()
        plain(ws, x, 'H', g(f'ROUND(C{x}+D{x}-E{x}+F{x}-G{x},2)'), MONEY).border = Border()
        plain(ws, x, 'I', g(f'INDEX({r.acc("no")},{jj})&""')).border = Border()
        helper(ws, x, 'K', f'=IF($A{x}="",0,N(INDEX({r.acc("tcode")},{jj})))', INT)
        helper(ws, x, 'L', f'=IF($A{x}="",0,{bal(jj, "年初日")})', MONEY)
        helper(ws, x, 'M', f'=IF($A{x}="",0,H{x})', MONEY)
    a1 = a0 + N_ACC - 1
    lined(ws, f'A{a0}:I{a1}', f'$A{a0}<>""')
    total(ws, at, 'A', '合计')
    total(ws, at, 'B')
    for cc in 'CDEFGH':
        total(ws, at, cc, f'=SUM({cc}{a0}:{cc}{a1})', MONEY)
    total(ws, at, 'I')
    nm('zb_type', loc(ws.title, 'K', a0, a1))
    nm('zb_y0', loc(ws.title, 'L', a0, a1))
    nm('zb_m1', loc(ws.title, 'M', a0, a1))
    helper(ws, a0 - 1, 'K', '类型码')
    helper(ws, a0 - 1, 'L', '年初余额')
    helper(ws, a0 - 1, 'M', '月末余额')
    # ② 收支类别
    s0 = a1 + 2
    section(ws, s0, '② 本月收支类别（有收支的）')
    heads(ws, s0 + 1, 'A', ['收支类别', '类型', '收入', '支出', '收入－支出', '笔数'], height=24)
    i1 = s0 + 2
    for jj in range(1, N_CAT + 1):
        x = i1 + jj - 1
        e = lambda k: r.cell(JC, CATc[k], CAT0 + jj - 1)
        helper(ws, x, 'N', f'=IF(TRIM({e("name")}&"")="",0,IF(COUNTIFS({z("cat_i")},{jj},{z("ok")},1,{win})>0,1,0))', INT)
        helper(ws, x, 'O', f'=SUM($N${i1}:N{x})', INT)
        helper(ws, x, 'P', f'=IFERROR(MATCH({jj},$O${i1}:$O${i1 + N_CAT - 1},0),0)', INT)
        it = f'$P{x}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        plain(ws, x, 'A', g(f'INDEX({r.cat("name")},{it})&""')).border = Border()
        plain(ws, x, 'B', g(f'INDEX({r.cat("type")},{it})&""')).border = Border()
        plain(ws, x, 'C', g(f'SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},">0",{z("peer_u")},0,{win})'), MONEY).border = Border()
        plain(ws, x, 'D', g(f'-SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},"<0",{z("peer_u")},0,{win})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'ROUND(C{x}-D{x},2)'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'COUNTIFS({z("cat_i")},{it},{z("ok")},1,{win})'), INT).border = Border()
    i9 = i1 + N_CAT - 1
    lined(ws, f'A{i1}:F{i9}', f'$P{i1}>0')
    # ③ 每个月
    m0 = i9 + 2
    section(ws, m0, '="③ "&选年&"年每个月（不含内部转账）"')
    heads(ws, m0 + 1, 'A', ['月份', '收入', '支出', '收入－支出', '月底资金余额（所有账户）'], height=32)
    mr = m0 + 2
    for m in range(1, 13):
        x = mr + m - 1
        ms, me = f'DATE(选年,{m},1)', f'DATE(选年,{m + 1},0)'
        wm = per(z('date_u'), ms, me)
        plain(ws, x, 'A', f'=选年&"年{m}月"')
        plain(ws, x, 'B', f'=SUMIFS({z("net")},{z("net")},">0",{z("peer_u")},0,{wm})', MONEY)
        plain(ws, x, 'C', f'=-SUMIFS({z("net")},{z("net")},"<0",{z("peer_u")},0,{wm})', MONEY)
        plain(ws, x, 'D', f'=ROUND(B{x}-C{x},2)', MONEY)
        plain(ws, x, 'E', f'=IF({me}<开账日期,"",ROUND(SUM({r.acc("open")})+SUMIFS({z("net")},{z("peer_u")},0,{z("date_u")},"<="&{me}),2))',
              MONEY)
    total(ws, mr + 12, 'A', '全年')
    for cc in 'BCD':
        total(ws, mr + 12, cc, f'=SUM({cc}{mr}:{cc}{mr + 11})', MONEY)
    total(ws, mr + 12, 'E')
    for cc in 'KLMNOP':
        ws.column_dimensions[cc].hidden = True
    ROWS['zb'] = dict(a0=a0, at=at, cat0=i1, m0=mr)
    widths(ws, {'A': 18, 'B': 12, 'C': 14, 'D': 14, 'E': 14, 'F': 15, 'G': 15, 'H': 15, 'I': 22})
    ws.freeze_panes = 'B5'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$I${mr + 12}"


# ===================================================================================== 资产负债表
def build_zc(ws, r):
    title(ws, '资产负债表（管理口径，月底；月份在【首页】改）', 'D')
    note(ws, '每一行都从录入本算：货币资金＝资金汇总的账户余额（老板私户是负数的算其他应付）；应收、预收按每个委托方分正负，应付、预付按每个供应商分；'
             '应交税费＝期初＋按结算算的销项税额－可抵扣进项税＋附加税费（估算）－资金台帐交的增值税及附加；未分配利润＝开账时倒算＋以前年度利润＋'
             '本年利润。待查＝资金台帐类别、委托方、供应商、对方账户没选对的（改好就没了）。最后一行核对应该是 0。', 'D', height=56)
    period_line(ws, 3, 'D', '="月末："&TEXT(月末,"yyyy年m月d日")&"；年初栏＝"&TEXT(年初日,"yyyy年m月d日")&IF(年初<=开账日期,"（开账时）","")')
    heads(ws, 5, 'A', ['项目', '月末', '年初', '说明'], height=24)
    for c, w in zip('ABCD', [40, 16, 16, 56]):
        ws.column_dimensions[c].width = w
    z, gz = r.zj, r.gz
    zs = lambda col_, d, *crit: f'SUMIFS({z(col_)},{"".join(c_ + "," for c_ in crit)}{upto(z("date_u"), d)})'
    wl = lambda it, d: f'SUMIFS({z("wl")},{z("item_i")},{it},{upto(z("date_u"), d)})'
    mk = lambda c: dict(
        cash=f'SUMIFS({c["zb"]},zb_type,"<>2")+SUMIFS({c["zb"]},zb_type,2,{c["zb"]},">0")',
        ar=f'SUMIF({c["kh"]},">0")',
        pre=f'-SUMIF({c["gy"]},"<0")',
        oth_r=f'期初其他应收-{wl(12, c["d"])}',
        tbd_r=f'MAX(0,SUMIFS({z("tbd")},{upto(z("date_u"), c["d"])}))',
        loan=f'期初短期借款+{wl(14, c["d"])}',
        ap=f'SUMIF({c["gy"]},">0")',
        adv=f'-SUMIF({c["kh"]},"<0")',
        wage=(f'期初应付薪酬+SUMIFS({gz("net")},{gz("ok")},1,{upto(gz("mu"), c["d"])})+SUMIFS({r.tc("amt_u")},{r.tc("inpay")},0,'
              f'{upto(r.tc("mu"), c["d"])})-SUMIFS({z("wage")},{upto(z("date_u"), c["d"])})'),
        tax=(f'期初应交税费+SUMIFS({r.js("tax_u")},{upto(r.js("rd"), c["d"])})-SUMIFS({r.jx("dtax")},{upto(r.jx("date_u"), c["d"])})'
             f'+{c["sur"]}-SUMIFS({z("taxp")},{upto(z("date_u"), c["d"])})'),
        wh=f'期初代扣代缴+SUMIFS({gz("wh")},{upto(gz("mu"), c["d"])})-SUMIFS({z("whp")},{upto(z("date_u"), c["d"])})',
        oth_p=f'期初其他应付+{wl(13, c["d"])}',
        own=f'-SUMIFS({c["zb"]},zb_type,2,{c["zb"]},"<0")',
        tbd_p=f'MAX(0,-SUMIFS({z("tbd")},{upto(z("date_u"), c["d"])}))',
        cap=f'期初实收资本+{wl(15, c["d"])}',
        re=f'开账倒算+INDEX(ydd_net,1)+{c["ytd"]}',
    )
    month = mk(dict(zb='zb_m1', kh='khd_b_m1', gy='gyd_b_m1', d='月末', sur=f'INDEX(ydd_sur,1)+{YSUM("sur")}', ytd=YSUM('net')))
    year0 = mk(dict(zb='zb_y0', kh='khd_b_y0', gy='gyd_b_y0', d='年初日', sur='INDEX(ydd_sur,1)', ytd='0'))
    lines = [
        ('资产', None, True, None),
        ('货币资金', 'cash', False, '所有账户的余额（老板私户是负数的不算，算在其他应付）'),
        ('应收账款', 'ar', False, '药企欠的服务费（按委托方，正数加起来；含待确认的）'),
        ('预付账款', 'pre', False, '先付给供应商的（按供应商，负数）'),
        ('其他应收款', 'oth_r', False, '押金保证金、员工借支（期初＋资金台帐往来类）'),
        ('其他应收款（待查）', 'tbd_r', False, '资金台帐类别、委托方、供应商、对方账户没选对的支出'),
        ('资产合计', 'SUMA', True, None),
        (None, None, False, None),
        ('负债', None, True, None),
        ('短期借款', 'loan', False, '期初＋银行贷款到账－还本'),
        ('应付账款', 'ap', False, '欠供应商的（成本登记－付款，按供应商，正数加起来）'),
        ('预收账款', 'adv', False, '药企多付、先付的（按委托方，负数）'),
        ('应付职工薪酬', 'wage', False, '工资表实发＋工资表外的提成－发工资'),
        ('应交税费（增值税及附加）', 'tax', False, '期初＋销项税额（按结算）－可抵扣进项税＋附加税费（估算）－已交'),
        ('其他应付款（代扣代缴社保公积金个税）', 'wh', False, '工资表扣的和公司交的社保公积金、个税－已交'),
        ('其他应付款', 'oth_p', False, '借入款、股东借款（期初＋资金台帐往来类）'),
        ('其他应付款（老板私户垫付）', 'own', False, '老板个人卡替公司付多了（私户余额是负数）'),
        ('其他应付款（待查）', 'tbd_p', False, '资金台帐类别、委托方、供应商、对方账户没选对的收入'),
        ('负债合计', 'SUML', True, None),
        (None, None, False, None),
        ('所有者权益', None, True, None),
        ('实收资本', 'cap', False, '期初＋股东投入－撤资'),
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
        pos[label] = row
        if key is None:
            section(ws, row, label)
            row += 1
            continue
        plain(ws, row, 'A', label).font = F_TOTAL if bold else F_PLAIN
        for col_, src in (('B', month), ('C', year0)):
            if key == 'SUMA':
                f = f'=SUM({col_}{pos["货币资金"]}:{col_}{pos["其他应收款（待查）"]})'
            elif key == 'SUML':
                f = f'=SUM({col_}{pos["短期借款"]}:{col_}{pos["其他应付款（待查）"]})'
            elif key == 'SUME':
                f = f'={col_}{pos["实收资本"]}+{col_}{pos["未分配利润"]}'
            elif key == 'SUMLE':
                f = f'={col_}{pos["负债合计"]}+{col_}{pos["所有者权益合计"]}'
            elif key == 'CHK':
                f = f'=ROUND({col_}{pos["资产合计"]}-{col_}{pos["负债和所有者权益合计"]},2)'
            else:
                f = '=' + src[key]
            (total if bold else plain)(ws, row, col_, f, MONEY)
        plain(ws, row, 'D', note_ or '').font = F_HELPER
        row += 1
    chk = pos['核对（资产－负债－权益，应为 0）']
    cf_bad(ws, f'B{chk}:C{chk}', f'ABS(B{chk})>0.005')
    helper(ws, 2, 'F', '开账倒算')
    helper(ws, 3, 'F', (f'=ROUND(SUM({r.acc("open")})+SUM({r.kh("open")})-SUM({r.gy("open")})+期初其他应收-期初其他应付-期初短期借款'
                        f'-期初应付薪酬-期初代扣代缴-期初应交税费-期初实收资本,2)'), MONEY)
    nm('开账倒算', f"'{ws.title}'!$F$3")
    ws.column_dimensions['F'].hidden = True
    ws.freeze_panes = 'B6'
    landscape(ws, portrait=True)
    ROWS['zc'] = pos
    nm('zc_check', f"'{ws.title}'!$B${chk}")
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$D${row - 1}"


# ===================================================================================== 项目利润
def build_xl(ws, r):
    last_col = 'P'
    title(ws, '项目利润（每个服务合同：收入、直接成本、提成、毛利）', last_col)
    note(ws, '收入＝服务费结算的不含税金额；直接成本＝【成本登记】【资金台帐】填了这个合同号的成本类（推广服务费、活动会议费、其他直接成本，含税金额），'
             '提成＝【佣金提成】填了这个合同号的。本年＝1 月到首页选的月份，累计＝开账到月底。上面的小表跟利润表对：没填合同号的成本、提成算公共；'
             '利润表的毛利还要减推广人员工资、加回可抵扣进项税。', last_col, height=48)
    period_line(ws, 3, last_col)
    heads(ws, 5, 'A', ['本年（1 月～选的月份）', None, None, None, '收入（不含税）', '推广服务费', '活动会议费', '其他直接成本', '提成佣金', '毛利'],
          height=30)
    ws.merge_cells('A5:D5')
    keys = [('E', 'y_rev', 'rev'), ('F', 'y_pr', 'c_pr'), ('G', 'y_act', 'c_act'), ('H', 'y_oth', 'c_oth'), ('I', 'y_comm', 'c_comm')]
    for rr, lab in ((6, '各合同合计'), (7, '没填合同号的（公共）'), (8, '利润表（本年）')):
        ws.merge_cells(f'A{rr}:D{rr}')
        for cc in 'ABCD':
            plain(ws, rr, cc)
        plain(ws, rr, 'A', lab)
    for colx, hk, yk in keys:
        plain(ws, 6, colx, f'=SUM(htd_{hk})', MONEY)
        plain(ws, 8, colx, f'={YSUM(yk)}', MONEY)
        plain(ws, 7, colx, f'=ROUND({colx}8-{colx}6,2)', MONEY)
    for rr in (6, 7, 8):
        plain(ws, rr, 'J', f'=ROUND(E{rr}-F{rr}-G{rr}-H{rr}-I{rr},2)', MONEY)
    for cc in 'AEFGHIJ':
        ws[f'{cc}8'].font = F_TOTAL
    H = lambda key: (lambda i, x: f'INDEX(htd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '合同号', 14, None, H('no')), ('C', '委托方', 14, None, H('cus')),
            ('D', '服务区域', 15, None, H('region')), ('E', '本年收入\n（不含税）', 13, MONEY, H('y_rev')),
            ('F', '推广服务费', 12, MONEY, H('y_pr')), ('G', '活动会议费', 12, MONEY, H('y_act')), ('H', '其他直接成本', 12, MONEY, H('y_oth')),
            ('I', '提成佣金', 11, MONEY, H('y_comm')), ('J', '本年毛利', 13, MONEY, H('y_gp')),
            ('K', '毛利率', 8, PCT, lambda i, x: f'IF(INDEX(htd_y_rev,{i})=0,"",INDEX(htd_y_gp,{i})/INDEX(htd_y_rev,{i}))'),
            ('L', '累计收入', 13, MONEY, H('c_rev')), ('M', '累计直接成本', 13, MONEY, H('c_cost')), ('N', '累计提成', 12, MONEY, H('c_comm')),
            ('O', '累计毛利', 13, MONEY, H('c_gp')),
            ('P', '状态\n（月底）', 10, None, lambda i, x: f'IF(INDEX(htd_S,{i})>月末,"未开始",IF(INDEX(htd_E,{i})<月末,"已到期","执行中"))')]
    section(ws, 10, '="合同（本年有收入、成本或在服务期内的）：共 "&MAX(htd_k_xl)&" 个"')
    last = listing(ws, 11, N_HT, 'htd_k_xl', cols, 'R', height=44, skip=1)
    tot_row(ws, 12, cols, {c: f'=SUM({c}13:{c}{last})' for c in 'EFGHIJLMNO'})
    total(ws, 12, 'K', '=IF(E12=0,"",J12/E12)', PCT)
    cf_bad(ws, f'J13:J{last}', 'N(J13)<-0.005')
    ws.freeze_panes = 'C13'
    ws.auto_filter.ref = f'A11:{last_col}{last}'
    landscape(ws)
    ws.print_title_rows = '11:11'
    print_to(ws, 'S', 12, 'htd_k_xl', last_col, last)
    ROWS['xl'] = dict(list0=13, tot=12, last=last)


# ===================================================================================== 服务费结算汇总
def build_jh(ws, r):
    last_col = 'R'
    title(ws, '服务费结算汇总（本月结算、按委托方、按产品、应结未结）', last_col)
    note(ws, '① 首页选的月份的每一笔结算：流向、活动、固定月费算出来的金额、调整、确认金额、状态，开票、收款按先后冲到这个月（到月底）。'
             '② 首页年份每个委托方每个月的确认金额（含税）。③ 每个产品每个月按流向算的服务费、全年数量和销售金额。'
             '④ 应结未结：这个月有流向、按活动计费的活动或者固定月费，【服务费结算】却没有登这个合同这个月的（年份 1 月到选的月份）。', last_col,
         height=48)
    period_line(ws, 3, last_col)
    J = lambda k: (lambda i, x: f'INDEX({r.js(k)},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '结算单号', 18, None, lambda i, x: f'INDEX({r.js("no")},{i})&""'),
            ('C', '合同号', 14, None, lambda i, x: f'INDEX({r.js("con")},{i})&""'),
            ('D', '委托方', 14, None, lambda i, x: f'INDEX({r.js("cus")},{i})&""'),
            ('E', '流向服务费', 12, MONEY, lambda i, x: f'N(INDEX({r.js("f_flow")},{i}))'),
            ('F', '活动服务费', 11, MONEY, lambda i, x: f'N(INDEX({r.js("f_act")},{i}))'),
            ('G', '固定月费', 11, MONEY, lambda i, x: f'N(INDEX({r.js("f_fix")},{i}))'),
            ('H', '调整', 10, MONEY, lambda i, x: f'N(INDEX({r.js("adj")},{i}))'), ('I', '确认金额\n（含税）', 13, MONEY, J('amt_u')),
            ('J', '状态', 8, None, lambda i, x: f'IF(INDEX({r.js("status")},{i})&""="","待确认",INDEX({r.js("status")},{i})&"")'),
            ('K', '不含税收入', 13, MONEY, J('net_u')), ('L', '税额', 10, MONEY, J('tax_u')),
            ('M', '已开票', 12, MONEY, lambda i, x: f'IF(INDEX(jd_need,{i})=0,"不要票",INDEX(jd_inv,{i}))'),
            ('N', '已收', 12, MONEY, lambda i, x: f'INDEX(jd_recv,{i})'),
            ('O', '未收', 12, MONEY, lambda i, x: f'ROUND(INDEX(jd_amt,{i})-INDEX(jd_recv,{i}),2)'),
            ('P', '活动次数', 8, INT, lambda i, x: f'N(INDEX({r.js("nact")},{i}))')]
    section(ws, 5, '="① "&期间&"的结算：共 "&MAX(jd_k_m)&" 笔"')
    last1 = listing(ws, 6, N_HT, 'jd_k_m', cols, 'T', height=36, skip=1)
    tot_row(ws, 7, cols, {c: f'=SUM({c}8:{c}{last1})' for c in 'EFGHIKLMNO'})
    cf_remind(ws, f'J8:J{last1}', 'OR(J8="待确认",J8="有异议")')
    cf_remind(ws, f'P8:P{last1}', 'AND($T8>0,N(P8)=0)')
    sec = dict(s1=dict(list0=8, tot=7, last=last1))
    # ② by 委托方
    top = last1 + 2
    section(ws, top, '="② "&选年&"年每个委托方每个月的确认金额（含税）"')
    K = lambda k: (lambda i, x: f'INDEX(khd_{k},{i})')
    cols2 = ([('A', '序号', None, INT, lambda i, x: str(x)), ('B', '委托方', None, None, K('name'))]
             + [(CL(2 + m), f'{m}月', None, MONEY, K(f's{m}')) for m in range(1, 13)]
             + [('O', '全年', None, MONEY, K('s_y')), ('P', '其中待确认', None, MONEY, K('s_pend'))])
    last2 = listing(ws, top + 1, N_KH, 'khd_k_s', cols2, 'U', height=24, skip=1)
    tot_row(ws, top + 2, cols2, {c: f'=SUM({c}{top + 3}:{c}{last2})' for c in [CL(2 + m) for m in range(1, 13)] + ['O', 'P']})
    sec['s2'] = dict(list0=top + 3, tot=top + 2, last=last2)
    # ③ by 产品
    top = last2 + 2
    section(ws, top, '="③ "&选年&"年每个产品按流向算的服务费"')
    P_ = lambda k: (lambda i, x: f'INDEX(cpd_{k},{i})')
    cols3 = ([('A', '序号', None, INT, lambda i, x: str(x)), ('B', '产品', None, None, P_('name')), ('C', '规格', None, None, P_('spec'))]
             + [(CL(3 + m), f'{m}月', None, MONEY, P_(f'f{m}')) for m in range(1, 13)]
             + [('P', '全年服务费', None, MONEY, P_('y_fee')), ('Q', '全年数量', None, '#,##0.##', P_('y_qty')),
                ('R', '全年销售金额', 14, MONEY, P_('y_amt'))])
    last3 = listing(ws, top + 1, N_CP, 'cpd_k', cols3, 'V', height=24, skip=1)
    tot_row(ws, top + 2, cols3, {c: f'=SUM({c}{top + 3}:{c}{last3})' for c in [CL(3 + m) for m in range(1, 13)] + ['P', 'R']})
    sec['s3'] = dict(list0=top + 3, tot=top + 2, last=last3)
    # ④ 应结未结
    top = last3 + 2
    section(ws, top, '="④ 应结未结（"&选年&"年 1 月到 "&选月&" 月）：共 "&MAX(htd_k_un)&" 个合同"')
    H = lambda key: (lambda i, x: f'INDEX(htd_{key},{i})')
    cols4 = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '合同号', None, None, H('no')), ('C', '委托方', None, None, H('cus')),
             ('D', '没登结算的月份', None, None, H('utext')), ('E', '月数', None, INT, H('n_un'))]
    last4 = listing(ws, top + 1, N_HT, 'htd_k_un', cols4, 'W', height=24)
    sec['s4'] = dict(list0=top + 2, last=last4)
    ROWS['jh'] = sec
    widths(ws, {'A': 6, 'B': 18, 'C': 14, 'D': 16, 'O': 13, 'P': 13})    # O, P: ① 未收 / 活动次数, ②③ 全年 (money)
    for cc in 'TUVW':
        ws.column_dimensions[cc].hidden = True
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'X', f'={top + 1}+MAX(1,MAX(htd_k_un))', INT)
    ws.column_dimensions['X'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last4},'{t}'!$X$2)"


# ===================================================================================== 合规检查
HD_LIST = 300


def build_hg(ws, r):
    last_col = 'M'
    title(ws, '推广活动汇总与合规检查（服务费要有真实的推广活动、资料和费用发票支撑）', last_col)
    note(ws, '① 本月、本年每种推广活动的次数、参加人数、活动费用、资料不全的次数。② 每个合同：服务费、活动次数、活动费用、资料不全；有服务费没有活动记录的'
             '标红。③ 有服务费、这个合同这个月却没有推广活动记录的结算（本年）。④ 资料不全的活动（本年，要哪些资料在录入本【基础资料】活动类型设）。'
             '活动费用＝成本登记、资金台帐填了这次活动编号的费用。', last_col, height=48)
    period_line(ws, 3, last_col)
    h = r.hd
    section(ws, 5, '① 按活动类型')
    heads(ws, 6, 'A', ['活动类型', '本月次数', '本月参加人数', '本月活动费用', '本月资料不全', '本年次数', '本年参加人数', '本年活动费用',
                       '本年资料不全'], height=30)
    t0 = 7
    for j in range(1, N_AT + 1):
        x = t0 + j - 1
        mon = f'{h("ai")},{j},{h("ok")},1,{h("mi")},选月序'
        yr = f'{h("ai")},{j},{h("ok")},1,{h("mi")},">="&(选年*12+1),{h("mi")},"<="&选月序'
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'=TRIM(INDEX({r.at("name")},{j})&"")').border = Border()
        for cc, ff, fm in (('B', f'COUNTIFS({mon})', INT), ('C', f'SUMIFS({h("people")},{mon})', INT),
                           ('D', f'SUMIFS({h("cost")},{mon})', MONEY), ('E', f'COUNTIFS({mon},{h("nmiss")},">0")', INT),
                           ('F', f'COUNTIFS({yr})', INT), ('G', f'SUMIFS({h("people")},{yr})', INT),
                           ('H', f'SUMIFS({h("cost")},{yr})', MONEY), ('I', f'COUNTIFS({yr},{h("nmiss")},">0")', INT)):
            plain(ws, x, cc, g(ff), fm).border = Border()
    t1 = t0 + N_AT - 1
    lined(ws, f'A{t0}:I{t1}', f'$A{t0}<>""')
    tt = t1 + 1
    total(ws, tt, 'A', '合计')
    for cc in 'BCDEFGHI':
        total(ws, tt, cc, f'=SUM({cc}{t0}:{cc}{t1})', MONEY if cc in 'DH' else INT)
    cf_remind(ws, f'E{t0}:E{t1}', f'N(E{t0})>0')
    cf_remind(ws, f'I{t0}:I{t1}', f'N(I{t0})>0')
    # ② 按合同
    top = tt + 2
    section(ws, top, '="② 按合同：本年有服务费或活动的 "&MAX(htd_k_hg)&" 个"')
    H = lambda key: (lambda i, x: f'INDEX(htd_{key},{i})')
    status = lambda i, x: (f'IF(INDEX(htd_y_noact,{i})>0,"✘ 有服务费没有活动记录（"&INDEX(htd_y_noact,{i})&" 个月）",'
                           f'IF(INDEX(htd_y_miss,{i})>0,"注意：资料不全 "&INDEX(htd_y_miss,{i})&" 次","✔"))')
    cols2 = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '合同号', None, None, H('no')), ('C', '委托方', None, None, H('cus')),
             ('D', '本月服务费\n（含税）', None, MONEY, H('m_amt')), ('E', '本月活动次数', None, INT, H('m_nact')),
             ('F', '本月活动费用', None, MONEY, H('m_acost')), ('G', '本月资料不全', None, INT, H('m_miss')),
             ('H', '本年服务费\n（含税）', None, MONEY, H('y_amt')), ('I', '本年活动次数', None, INT, H('y_nact')),
             ('J', '本年活动费用', None, MONEY, H('y_acost')), ('K', '本年资料不全', None, INT, H('y_miss')),
             ('L', '本年没活动的结算', None, INT, H('y_noact')), ('M', '情况', 30, None, status)]
    last2 = listing(ws, top + 1, N_HT, 'htd_k_hg', cols2, 'O', height=36)
    cf_bad(ws, f'M{top + 2}:M{last2}', f'LEFT(M{top + 2},1)="✘"')
    cf_remind(ws, f'M{top + 2}:M{last2}', f'LEFT(M{top + 2},2)="注意"')
    sec = dict(t0=t0, tt=tt, s2=dict(list0=top + 2, last=last2))
    # ③ 没有活动支撑的结算
    top = last2 + 2
    section(ws, top, '="③ 有服务费、这个月没有推广活动记录的结算（本年）：共 "&MAX(jd_k_na)&" 笔"')
    cols3 = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '结算单号', None, None, lambda i, x: f'INDEX({r.js("no")},{i})&""'),
             ('C', '合同号', None, None, lambda i, x: f'INDEX({r.js("con")},{i})&""'),
             ('D', '委托方', None, None, lambda i, x: f'INDEX({r.js("cus")},{i})&""'),
             ('E', '服务月份', None, 'yyyy"年"m"月"', lambda i, x: f'INDEX({r.js("rd")},{i})'),
             ('F', '确认金额', None, MONEY, lambda i, x: f'INDEX({r.js("amt_u")},{i})'),
             ('G', '状态', None, None, lambda i, x: f'IF(INDEX({r.js("status")},{i})&""="","待确认",INDEX({r.js("status")},{i})&"")')]
    last3 = listing(ws, top + 1, N_HT, 'jd_k_na', cols3, 'P', height=24)
    sec['s3'] = dict(list0=top + 2, last=last3)
    # ④ 资料不全的活动
    top = last3 + 2
    section(ws, top, f'="④ 资料不全的推广活动（本年，最多列 {HD_LIST} 条）：共 "&MAX(hdd_k)&" 次"')
    A = lambda k: (lambda i, x: f'INDEX({h(k)},{i})&""')
    cols4 = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '活动编号', None, None, A('no')),
             ('C', '日期', None, DATE_CN, lambda i, x: f'INDEX({h("date_u")},{i})'), ('D', '合同号', None, None, A('con')),
             ('E', '委托方', None, None, A('cus')), ('F', '活动类型', None, None, A('atype')), ('G', '主题／内容', None, None, A('topic')),
             ('H', '缺的资料', None, None, A('miss')), ('I', '活动费用', None, MONEY, lambda i, x: f'N(INDEX({h("cost")},{i}))')]
    last4 = listing(ws, top + 1, HD_LIST, 'hdd_k', cols4, 'Q', height=24)
    cf_remind(ws, f'H{top + 2}:H{last4}', f'H{top + 2}<>""')
    sec['s4'] = dict(list0=top + 2, last=last4)
    ROWS['hg'] = sec
    widths(ws, {'A': 12, 'B': 16, 'C': 16, 'D': 13, 'E': 12, 'F': 12, 'G': 20, 'H': 18, 'I': 12, 'J': 12, 'K': 12, 'L': 12, 'M': 34})
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'R', f'={top + 1}+MAX(1,MIN({HD_LIST},MAX(hdd_k)))', INT)
    ws.column_dimensions['R'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last4},'{t}'!$R$2)"


# ===================================================================================== 应收账款 / 应付账款
def build_party(ws, r, kind):
    kh = kind == 'kh'
    who, p = ('委托方', 'khd') if kh else ('供应商', 'gyd')
    v, od = ('收', '逾期') if kh else ('付', '到期没付')
    I = lambda key: (lambda i, x: f'INDEX({p}_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', who, 16, None, I('name')),
            ('C', f'月初应{v}', 13, MONEY, I('b_m0')), ('D', '本月结算\n（应收）' if kh else '本月成本\n（应付）', 14, MONEY, I('m_bill')),
            ('E', f'本月{v}款', 13, MONEY, I('m_recv' if kh else 'm_paid')), ('F', f'月末应{v}\n（负数＝预{v}）', 14, MONEY, I('b_m1')),
            ('G', '还没到期', 13, MONEY, I('nd')), ('H', f'{od}\n3 个月内', 12, MONEY, lambda i, x: f'INDEX({p}_u0,{i})-INDEX({p}_u3,{i})'),
            ('I', f'{od}\n3～6 个月', 12, MONEY, lambda i, x: f'INDEX({p}_u3,{i})-INDEX({p}_u6,{i})'),
            ('J', f'{od}\n6～12 个月', 12, MONEY, lambda i, x: f'INDEX({p}_u6,{i})-INDEX({p}_u12,{i})'),
            ('K', f'{od}\n1 年以上', 12, MONEY, I('u12'))]
    if kh:
        cols.append(('L', '其中待确认\n（结算没确认）', 13, MONEY, I('pend')))
    else:
        cols.append(('L', '类型', 12, None, I('type')))
    cols += [('M', f'最近一次{v}款', 13, DATE, lambda i, x: nz_date(f'INDEX({p}_last,{i})')), ('N', '联系人', 10, None, I('contact'))]
    last_col = 'N'
    title(ws, f'{"应收" if kh else "应付"}账款（按{who}；月份在【首页】改）', last_col)
    note(ws, (f'每个有往来的{who}一行：月初＋本月{"结算的服务费（含税，算在服务月份）" if kh else "【成本登记】的成本"}－本月{v}款＝月末。'
              f'{od}按账期算（{"结算的服务月份月底" if kh else "成本登记的日期"}＋账期），这家所有的{v}款先冲最早到期的。'
              + ('其中待确认＝药企还没确认的结算（含在应收里）。' if kh else '')
              + f'对账打印用【{who}对账单】。'), last_col, height=36)
    period_line(ws, 3, last_col)
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', f'="共 "&MAX({p}_k)&" 个{who}；月末{"委托方欠我们" if kh else "我们欠供应商"} "&{money_text(f"SUMIF({p}_b_m1,{chr(34)}>0{chr(34)})")}'
                      f'&"，其中{od} "&{money_text(f"SUM({p}_u0)")}&"，{od} 3 个月以上 "&{money_text(f"SUM({p}_u3)")}').font = F_PLAIN
    ws['A4'].border = Border()
    n = N_KH if kh else N_GY
    last = listing(ws, 5, n, f'{p}_k', cols, 'P', height=48, skip=1)
    sums = {'C': f'=SUM({p}_b_m0)', 'D': f'=SUM({p}_m_bill)', 'E': f'=SUM({p}_{"m_recv" if kh else "m_paid"})', 'F': f'=SUM({p}_b_m1)',
            'G': f'=SUM({p}_nd)', 'H': f'=SUM({p}_u0)-SUM({p}_u3)', 'I': f'=SUM({p}_u3)-SUM({p}_u6)', 'J': f'=SUM({p}_u6)-SUM({p}_u12)',
            'K': f'=SUM({p}_u12)'}
    if kh:
        sums['L'] = f'=SUM({p}_pend)'
    tot_row(ws, 6, cols, sums)
    cf_remind(ws, f'H7:K{last}', 'N(H7)>0.005')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_to(ws, 'Q', 6, f'{p}_k', last_col, last)
    ROWS[f'party_{kind}'] = dict(list0=7, tot=6)


# ===================================================================================== 工资佣金汇总
def build_gzh(ws, r):
    last_col = 'R'
    title(ws, '工资佣金汇总（本月工资、本年每月应发、提成按合同）', last_col)
    note(ws, '① 首页选的月份每个人的工资（【工资表】）；上面是本月合计、发工资、月底还欠的工资和代扣代缴。② 首页年份每个人每个月的应发，本年＝1 月到选的月份；'
             '工资表外提成＝【佣金提成】这个月工资表没有他的。③ 本年提成按合同（佣金提成填了合同号的）。', last_col, height=36)
    period_line(ws, 3, last_col)
    zc = ROWS['zc']
    z = r.zj
    win = per(z('date_u'), '(月初日+1)', '月末')
    items = [('本月应发合计', '=SUM(ygd_m_gross)'), ('本月实发合计', '=SUM(ygd_m_net)'),
             ('本月发工资（资金台帐）', f'=SUMIFS({z("wage")},{win})'),
             ('月底应付职工薪酬', f"='{ZC}'!B{zc['应付职工薪酬']}"),
             ('本月代扣代缴（社保公积金、个税）', '=SUM(ygd_m_socp)+SUM(ygd_m_tax)+SUM(ygd_m_socc)'),
             ('本月缴社保公积金个税（资金台帐）', f'=SUMIFS({z("whp")},{win})'),
             ('月底代扣代缴未交', f"='{ZC}'!B{zc['其他应付款（代扣代缴社保公积金个税）']}"),
             ('本年提成合计（1 月到选的月份）', f'={YSUM("c_comm")}')]
    for k, (lab, f) in enumerate(items):
        x = 5 + k // 2
        cl, cv = ('A', 'D') if k % 2 == 0 else ('F', 'I')
        ws.merge_cells(f'{cl}{x}:{CL(CI(cv) - 1)}{x}')
        plain(ws, x, cl, lab)
        plain(ws, x, cv, f, MONEY)
    ROWS['gzh_top'] = 5
    top = 10
    section(ws, top, '="① "&期间&"的工资：共 "&MAX(ygd_k_m)&" 人"')
    Y = lambda k: (lambda i, x: f'INDEX(ygd_{k},{i})')
    cols = [('A', '序号', 6, INT, lambda i, x: str(x)), ('B', '姓名', 10, None, Y('name')), ('C', '部门／岗位', 15, None, Y('dept')),
            ('D', '工资计入', 10, None, Y('line')), ('E', '基本工资', 11, MONEY, Y('m_base')), ('F', '绩效奖金', 11, MONEY, Y('m_perf')),
            ('G', '补贴', 10, MONEY, Y('m_allow')), ('H', '提成佣金', 11, MONEY, Y('m_comm')), ('I', '应发', 12, MONEY, Y('m_gross')),
            ('J', '个人社保公积金', 12, MONEY, Y('m_socp')), ('K', '个税', 10, MONEY, Y('m_tax')), ('L', '实发', 12, MONEY, Y('m_net')),
            ('M', '公司社保公积金', 12, MONEY, Y('m_socc'))]
    last1 = listing(ws, top + 1, N_YG, 'ygd_k_m', cols, 'T', height=30, skip=1)
    tot_row(ws, top + 2, cols, {c: f'=SUM({c}{top + 3}:{c}{last1})' for c in 'EFGHIJKLM'})
    sec = dict(s1=dict(list0=top + 3, tot=top + 2, last=last1))
    top = last1 + 2
    section(ws, top, '="② "&选年&"年每个人每个月的应发"')
    cols2 = ([('A', '序号', None, INT, lambda i, x: str(x)), ('B', '姓名', None, None, Y('name'))]
             + [(CL(2 + m), f'{m}月', None, MONEY, Y(f'g{m}')) for m in range(1, 13)]
             + [('O', '本年应发', 12, MONEY, Y('y_gross')), ('P', '本年提成', 11, MONEY, Y('y_comm')), ('Q', '本年实发', 12, MONEY, Y('y_net')),
                ('R', '工资表外提成', 12, MONEY, Y('y_out'))])
    last2 = listing(ws, top + 1, N_YG, 'ygd_k_y', cols2, 'U', height=30, skip=1)
    tot_row(ws, top + 2, cols2, {c: f'=SUM({c}{top + 3}:{c}{last2})' for c in [CL(2 + m) for m in range(1, 13)] + ['O', 'P', 'Q', 'R']})
    sec['s2'] = dict(list0=top + 3, tot=top + 2, last=last2)
    top = last2 + 2
    section(ws, top, '="③ 本年提成按合同：没填合同号的 "&TEXT(' + YSUM('c_comm') + '-SUM(htd_y_comm),"#,##0.00")')
    H = lambda key: (lambda i, x: f'INDEX(htd_{key},{i})')
    cols3 = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '合同号', None, None, H('no')), ('C', '委托方', None, None, H('cus')),
             ('D', '本年服务费\n（含税）', None, MONEY, H('y_amt')), ('E', '本年提成', None, MONEY, H('y_comm')),
             ('F', '提成占服务费', None, PCT, lambda i, x: f'IF(INDEX(htd_y_amt,{i})=0,"",INDEX(htd_y_comm,{i})/INDEX(htd_y_amt,{i}))')]
    last3 = listing(ws, top + 1, N_HT, 'htd_k_cm', cols3, 'V', height=30)
    sec['s3'] = dict(list0=top + 2, last=last3)
    ROWS['gzh'] = sec
    for cc in 'TUV':
        ws.column_dimensions[cc].hidden = True
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'W', f'={top + 1}+MAX(1,MAX(htd_k_cm))', INT)
    ws.column_dimensions['W'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last3},'{t}'!$W$2)"


# ===================================================================================== 发票汇总
def build_fph(ws, r):
    last_col = 'L'
    title(ws, '发票汇总（开出、收到的发票，增值税估算；年份在【首页】改）', last_col)
    note(ws, '把电子税务局导出的发票整张贴到录入本【销项发票】【进项发票】，这里自动汇总（作废的不算，红字发票照算）。① 首页年份每个月：销项、进项、'
             '可抵扣的进项税（一般纳税人的专票）、应纳增值税估算＝销项税额－可抵扣进项税（小规模纳税人不抵扣；季度销售额 30 万以下免税的要自己看）、'
             '附加税费估算，最后一栏是按服务费结算算的销项税额（利润表、资产负债表用这个）。② 每个委托方：要开票的结算－已开的票＝未开票。'
             '③ 每个供应商：成本登记和直接付的费用（要票的）－收到的票＝未收票（推广费没有票，税务检查不认）。', last_col, height=60)
    period_line(ws, 3, last_col)
    x_, j_ = r.xx, r.jx
    yr_ = lambda F: f'{F("use")},1,{F("party_i")},0,{per(F("date_u"), "年初", "月末")}'
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', f'=IF(COUNTIFS({yr_(x_)})+COUNTIFS({yr_(j_)})=0,"✔ 本年的发票都对上了委托方、供应商",'
                      f'"✘ 本年有 "&(COUNTIFS({yr_(x_)})+COUNTIFS({yr_(j_)}))&" 行发票没对上委托方或供应商：到录入本发票表看红字，手选「对应委托方／供应商」")')
    ws['A4'].border = Border()
    cf_bad(ws, 'A4', 'LEFT($A$4,1)="✘"')
    section(ws, 6, '="① "&选年&"年每个月"')
    heads(ws, 7, 'A', ['月份', '销项张数', '销项金额', '销项税额', '销项价税合计', '进项张数', '进项价税合计', '进项税额', '可抵扣进项税',
                       '应纳增值税\n（估算）', '附加税费\n（估算）', '按结算的销项税额'], height=36)
    m0 = 8
    for m in range(1, 13):
        rr = m0 + m - 1
        ms, me = f'DATE(选年,{m},1)', f'DATE(选年,{m + 1},0)'
        inm = lambda rng_: per(rng_, ms, me)
        plain(ws, rr, 'A', f'=选年&"年{m}月"')
        plain(ws, rr, 'B', f'=COUNTIFS({x_("first")},1,{inm(x_("date_u"))})', INT)
        plain(ws, rr, 'C', f'=SUMIFS({x_("amt")},{x_("use")},1,{inm(x_("date_u"))})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({x_("tax")},{x_("use")},1,{inm(x_("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({x_("total")},{x_("use")},1,{inm(x_("date_u"))})', MONEY)
        plain(ws, rr, 'F', f'=COUNTIFS({j_("first")},1,{inm(j_("date_u"))})', INT)
        plain(ws, rr, 'G', f'=SUMIFS({j_("total")},{j_("use")},1,{inm(j_("date_u"))})', MONEY)
        plain(ws, rr, 'H', f'=SUMIFS({j_("tax")},{j_("use")},1,{inm(j_("date_u"))})', MONEY)
        plain(ws, rr, 'I', f'=SUMIFS({j_("dtax")},{inm(j_("date_u"))})', MONEY)
        plain(ws, rr, 'J', f'=ROUND(D{rr}-I{rr},2)', MONEY)
        plain(ws, rr, 'K', f'=ROUND(J{rr}*附加率,2)', MONEY)
        plain(ws, rr, 'L', f'=INDEX(ydd_vat,{m + 1})', MONEY)
    mt = m0 + 12
    total(ws, mt, 'A', '全年')
    for cc in 'BCDEFGHIJKL':
        total(ws, mt, cc, f'=SUM({cc}{m0}:{cc}{mt - 1})', INT if cc in 'BF' else MONEY)
    sec = []
    top = mt + 2
    for kind, label, verb in (('kh', '② 按委托方（要开票的、或者开了票的）', '开'), ('gy', '③ 按供应商（要收票的、或者收了票的）', '收')):
        p = 'khd' if kind == 'kh' else 'gyd'
        section(ws, top, label)
        P = lambda key: (lambda i, xx: f'INDEX({p}_{key},{i})')
        cols = [('A', '序号', None, INT, lambda i, xx: str(xx)), ('B', '委托方' if kind == 'kh' else '供应商', 16, None, P('name')),
                ('C', f'年初未{verb}票', 13, MONEY, P('n_y0')), ('D', f'本年应{verb}票', 13, MONEY, P('y_need')),
                ('E', f'本年已{verb}票', 13, MONEY, P('y_inv')), ('F', f'月末未{verb}票', 13, MONEY, P('n_m1')),
                ('G', '状态', 16, None, lambda i, xx: (f'IF(ABS(INDEX({p}_n_m1,{i}))<0.005,"已{verb}齐",IF(INDEX({p}_n_m1,{i})>0,"还要{verb} "&'
                                                         f'{money_text(f"INDEX({p}_n_m1,{i})")},"多{verb}了 "&{money_text(f"-INDEX({p}_n_m1,{i})")}))'))]
        n = N_KH if kind == 'kh' else N_GY
        last = listing(ws, top + 1, n, f'{p}_k_i', cols, 'N' if kind == 'kh' else 'O')
        cf_remind(ws, f'G{top + 2}:G{last}', f'LEFT(G{top + 2},2)="还要"')
        cf_bad(ws, f'G{top + 2}:G{last}', f'LEFT(G{top + 2},1)="多"')
        sec.append(dict(top=top, list0=top + 2, last=last))
        top = last + 2
    ROWS['fph'] = dict(m0=m0, mt=mt, sec=sec)
    widths(ws, {'A': 12, 'B': 16, 'C': 13, 'D': 13, 'E': 13, 'F': 13, 'G': 19, 'H': 12, 'I': 12, 'J': 12, 'K': 12, 'L': 14})
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'P', f'={sec[1]["list0"] - 1}+MAX(1,MAX(gyd_k_i))', INT)
    ws.column_dimensions['P'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${sec[1]['last']},'{t}'!$P$2)"


# ===================================================================================== 使用说明
def build_sm(ws):
    title(ws, f'{CO} · 使用说明（录入本＋报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide105.GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(1.8 if ord(ch) > 0x2E80 else 1.0 for ch in line)      # width B 120 ≈ 115 units a line
            ws.row_dimensions[x].height = 16 * max(1, -(-int(units) // 112))
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（设置）', JC, 'B', SET_TIP_ROW, SET_TIP_ROW), ('基础资料（账户）', JC, ACCc['tip'], ACC0, ACC1),
              ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1), ('基础资料（活动类型）', JC, ATc['tip'], AT0, AT1),
              ('委托方', KH, KHc['tip'], R0, KH1), ('供应商', GY, GYc['tip'], R0, GY1), ('员工', YG, YGc['tip'], R0, YG1),
              ('产品', CP, CPc['tip'], R0, CP1), ('服务合同', HT, HTc['tip'], R0, HT1), ('费率表', FL, FLc['tip'], R0, FL1),
              ('流向明细', LX, LXc['tip'], R0, LX1), ('服务费结算', JS, JSc['tip'], R0, JS1), ('推广活动', HD, HDc['tip'], R0, HD1),
              ('成本登记', CB, CBc['tip'], R0, CB1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('佣金提成', TC, TCc['tip'], R0, TC1),
              ('工资表', GZ, GZc['tip'], R0, GZ1), ('销项发票', XX, XXc['tip'], R0, XX1), ('进项发票', JX, JXc['tip'], R0, JX1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页"', 'H', height=30)
    note(ws, '黄格改年份、月份（空着＝录入本【基础资料】截止日期那个月，那里也空着＝这个月）：本月＝选的月份，本年＝1 月到选的月份，余额都是那个月底的。'
             '天天记的都在录入本：流向、服务费结算、推广活动、成本登记、资金台帐、工资，发票从电子税务局导出整张贴进去。'
             '两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点表名可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年份（空着＝截止日期那年）').font = F_TOTAL
    plain(ws, 4, 'C', '月份（空着＝那个月）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="期间："&期间&"（月底 "&TEXT(月末,"yyyy-mm-dd")&"）"').font = F_SECTION
    widths(ws, {'A': 34, 'B': 16, 'C': 21, 'D': 12, 'E': 3, 'F': 34, 'G': 16, 'H': 12})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 本月、本年')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年'])
    left = [('服务费收入（不含税）', 'rev', LR), ('营业成本', 'cogs', LR), ('毛利', 'gross', LR), ('期间费用', 'e_sell+e_admin+e_fin', LR),
            ('净利润', 'net', LR), ('收委托方款', 'recv', ZB), ('付供应商款', 'paid', ZB), ('推广活动次数', 'n_act', HG)]
    for k, (label, key, sh) in enumerate(left):
        x = rr + 2 + k
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        fm = INT if key == 'n_act' else MONEY
        plain(ws, x, 'B', '=' + '+'.join(f'INDEX(ydd_{k_},选月+1)' for k_ in key.split('+')), fm)
        plain(ws, x, 'C', '=' + '+'.join(YSUM(k_) for k_ in key.split('+')), fm)
    zc, zb = ROWS['zc'], ROWS['zb']
    section(ws, rr, '② 月底', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    right = [('应收账款（药企欠的）', '=SUMIF(khd_b_m1,">0")', YS), ('其中逾期', '=SUM(khd_u0)', YS), ('其中待确认的结算', '=SUM(khd_pend)', YS),
             ('预收账款', '=-SUMIF(khd_b_m1,"<0")', YS), ('应付账款（欠供应商的）', '=SUMIF(gyd_b_m1,">0")', YF),
             ('其中到期没付', '=SUM(gyd_u0)', YF), ('资金余额（所有账户）', f"='{ZB}'!H{zb['at']}", ZB),
             ('应交税费（增值税及附加）', f"='{ZC}'!B{zc['应交税费（增值税及附加）']}", ZC),
             ('应付职工薪酬', f"='{ZC}'!B{zc['应付职工薪酬']}", ZC), ('还没开的票', '=SUMIF(khd_n_m1,">0")', FPH),
             ('还没收到的票（成本）', '=SUMIF(gyd_n_m1,">0")', FPH),
             ('资产负债表核对（应为 0）', f"='{ZC}'!B{zc['核对（资产－负债－权益，应为 0）']}", ZC)]
    for k, (label, f, sh) in enumerate(right):
        x = rr + 2 + k
        c_ = plain(ws, x, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x, 'G', f, MONEY)
    chk = rr + 2 + len(right) - 1
    cf_bad(ws, f'G{chk}', f'ABS(N(G{chk}))>0.005')
    ROWS['home_left'] = rr + 2
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    section(ws, rr, '③ 合规（本年：1 月到选的月份）')
    heads(ws, rr + 1, 'A', ['项目', '数'])
    comp = [('有服务费、没有活动记录的结算（笔）', '=SUM(jd_act_na)'), ('其中本月的（笔）', '=SUM(htd_m_noact)'),
            ('资料不全的推广活动（次）', '=MAX(hdd_k)'), ('应结未结的合同（个）', '=MAX(htd_k_un)'),
            ('待确认的结算（月底，含税）', '=SUM(khd_pend)')]
    for k, (lab, f) in enumerate(comp):
        x = rr + 2 + k
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{HG if k < 3 else JH}\'!A1","{lab}")')
        c_.font = F_LINK
        plain(ws, x, 'B', f, MONEY if k == 4 else INT)
        cf_bad(ws, f'B{x}', f'N(B{x})>0') if k in (0, 1) else cf_remind(ws, f'B{x}', f'N(B{x})>0')
    ROWS['home_comp'] = rr + 2
    section(ws, rr, '④ 要处理的问题（录入表里红字的行数；橙色「注意」看一下就行）', 'F')
    heads(ws, rr + 1, 'F', ['录入表', '红字', '注意'])
    ROWS['home_tips'] = rr + 2
    for i, (label, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        x = rr + 2 + i
        rng_ = r.c(sh, cl, r0, r1)
        c_ = plain(ws, x, 'F', f'=HYPERLINK("[{ENTRY_FILE}]\'{sh}\'!A1","{label}")' if r.ext else label)
        if r.ext:
            c_.font = F_LINK
        plain(ws, x, 'G', f'=SUMPRODUCT((LEN({rng_})>0)*(LEFT({rng_},2)<>"注意")*(LEFT({rng_},1)<>"（"))', INT)
        plain(ws, x, 'H', f'=SUMPRODUCT((LEFT({rng_},2)="注意")*1)', INT)
        cf_bad(ws, f'G{x}', f'G{x}>0')
        cf_remind(ws, f'H{x}', f'H{x}>0')
    rr2 = rr + 2 + len(comp) + 1
    section(ws, rr2, '⑤ 资金账户（月底余额）')
    heads(ws, rr2 + 1, 'A', ['账户', '余额', '类型'], height=18)    # this row is also a row of the ④ list on the right
    a0 = zb['a0']
    ROWS['home_acc'] = rr2 + 2
    for j in range(N_ACC):
        x = rr2 + 2 + j
        plain(ws, x, 'A', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, x, 'B', f"=IF(A{x}=\"\",\"\",'{ZB}'!H{a0 + j})", MONEY).border = Border()
        plain(ws, x, 'C', f"=IF(A{x}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
    lined(ws, f'A{rr2 + 2}:C{rr2 + 1 + N_ACC}', f'$A{rr2 + 2}<>""')
    rr3 = rr + 2 + len(ENTRY_TIPS) + 1
    section(ws, rr3, '⑥ 报表目录（点名字跳过去）', 'F')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr3 + 1 + i, 'F', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = max(rr2 + 1 + N_ACC, rr3 + len(VISIBLE))
    ws.print_area = f'A1:H{end}'
    landscape(ws)
