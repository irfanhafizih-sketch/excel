"""A013 门窗业 report book: 往来跟进, 费用明细, 进货汇总, 销售汇总, 固定资产折旧, 投资汇总."""
from openpyxl.styles import Border, Alignment
from rbasemc import *
from reportmc import listing, lined, period_line, landscape, BOLD, cf_status
from ledgermc import md, EXP_ITEMS, PCOL, MD

MON_LO = lambda m: f'DATE(选年,{m},0)'
MON_HI = lambda m: f'DATE(选年,{m}+1,0)'


def run_count(ws, col_flag, col_cum, n, flag, name, row0=8):
    """hidden helper: flag(j) per item j = 1..n and its running count (named) — for a list made by MATCH(x, running count)"""
    for j in range(1, n + 1):
        rr = row0 + j - 1
        helper(ws, rr, col_flag, f'={flag(j)}', INT)
        helper(ws, rr, col_cum, f'={"0" if j == 1 else col_cum + str(rr - 1)}+{col_flag}{rr}', INT)
    ws.column_dimensions[col_flag].hidden = True
    ws.column_dimensions[col_cum].hidden = True
    nm(name, loc(ws.title, col_cum, row0, row0 + n - 1))


# ===================================================================================== 往来跟进
def build_wg(ws, r):
    last = 'J'
    title(ws, '="往来跟进（客户、供应商、个人）· "&公司名', last)
    note(ws, '到【首页】选的月末：①客户（销售、收款、应收、预收订金、最早没收清的那一笔、状态：已结清、未收清、要跟进＝最早一笔超过跟进天数、预收订金）；'
             '②供应商（进货、付款、应付、预付）；③个人往来（押金、借支、借款）；④账户里的个人的钱（待报销、管钱人垫付、备用金）。累计＝开账以来到月末，'
             '现款销售、现付进货在销售和收款（进货和付款）里都算，余额不变。点下面的名字跳到那一块。', last, height=52)
    period_line(ws, 3, last)
    blocks = {}
    r1 = 6
    blocks['c'] = r1
    r2 = r1 + 3 + L_CUS + 2
    blocks['s'] = r2
    r3 = r2 + 3 + L_SUP + 2
    blocks['p'] = r3
    r4 = r3 + 3 + L_PER + 2
    blocks['a'] = r4
    for k, (lab, key) in enumerate((('① 客户', 'c'), ('② 供应商', 's'), ('③ 个人往来', 'p'), ('④ 账户里的个人的钱', 'a'))):
        c_ = plain(ws, 4, CL(1 + 2 * k), f'=HYPERLINK("#\'{WG}\'!A{blocks[key]}","{lab}")')
        c_.font = F_LINK
        c_.border = Border()
    I = lambda key: lambda i, x: f'INDEX(wd_{key},{i})'
    # ① 客户
    section(ws, r1, '① 客户（货款）')
    cols = [('A', '客户', 16, None, I('name')), ('B', '项目／地址', 18, None, I('proj')),
            ('C', '开账时余额\n（正＝他欠我们）', 14, MONEY, I('h0')), ('D', '累计销售', 14, MONEY, I('sale')),
            ('E', '累计收款', 14, MONEY, I('recv')), ('F', '应收余额', 14, MONEY, lambda i, x: f'MAX(0,INDEX(wd_h_me,{i}))'),
            ('G', '预收订金', 14, MONEY, lambda i, x: f'MAX(0,-INDEX(wd_h_me,{i}))'),
            ('H', '最早没收清\n的那一笔', 16, DATE_CN, lambda i, x: f'IF(INDEX(wd_old,{i})>0,INDEX(wd_old,{i}),"")'),
            ('I', '到月末\n（天）', 9, INT, I('days')), ('J', '状态', 12, None, I('st'))]
    end = listing(ws, r1 + 2, L_CUS, 'wd_kc', cols, 'L', height=40, border_to='I')
    tot = r1 + 1
    total(ws, tot, 'A', '合计')
    for col_ in 'CDEFG':
        total(ws, tot, col_, f'=SUM({col_}{r1 + 3}:{col_}{end})', MONEY)
    total(ws, tot, 'H', f'="共 "&MAX(wd_kc)&" 个"')
    ROWS['wg_c'] = (r1 + 3, tot)
    cf_status(ws, f'J{r1 + 3}:J{end}', f'$J{r1 + 3}="要跟进"', BAD_FILL, BAD_FONT)
    cf_status(ws, f'J{r1 + 3}:J{end}', f'$J{r1 + 3}="未收清"', FILL_REMIND, FONT_REMIND)
    cf_status(ws, f'J{r1 + 3}:J{end}', f'$J{r1 + 3}="已结清"', GOOD_FILL, GOOD_FONT)
    cf_status(ws, f'J{r1 + 3}:J{end}', f'$L{r1 + 3}>0', None, None)
    # the header of ① sits on row r1+2, the totals on r1+1 (above the header, so the list can grow)
    # ② 供应商
    section(ws, r2, '② 供应商（货款）')
    cols = [('A', '供应商', None, None, I('name')), ('B', '项目／地址', None, None, I('proj')),
            ('C', '开账时欠他\n（负数＝预付）', None, MONEY, lambda i, x: f'-INDEX(wd_h0,{i})'),
            ('D', '累计进货', None, MONEY, I('buy')), ('E', '累计付款', None, MONEY, I('paid')),
            ('F', '应付余额', None, MONEY, lambda i, x: f'MAX(0,-INDEX(wd_h_me,{i}))'),
            ('G', '预付', None, MONEY, lambda i, x: f'MAX(0,INDEX(wd_h_me,{i}))'), ('H', '状态', None, None, I('st'))]
    end = listing(ws, r2 + 2, L_SUP, 'wd_ks', cols, 'M', height=40, border_to='G')
    tot = r2 + 1
    total(ws, tot, 'A', '合计')
    for col_ in 'CDEFG':
        total(ws, tot, col_, f'=SUM({col_}{r2 + 3}:{col_}{end})', MONEY)
    total(ws, tot, 'H', f'="共 "&MAX(wd_ks)&" 个"')
    ROWS['wg_s'] = (r2 + 3, tot)
    cf_status(ws, f'H{r2 + 3}:H{end}', f'$H{r2 + 3}="未付清"', FILL_REMIND, FONT_REMIND)
    cf_status(ws, f'H{r2 + 3}:H{end}', f'$H{r2 + 3}="已结清"', GOOD_FILL, GOOD_FONT)
    cf_status(ws, f'H{r2 + 3}:H{end}', f'$M{r2 + 3}>0', None, None)
    # ③ 个人往来
    section(ws, r3, '③ 个人往来（往来款：押金、借支等；借款）')
    expl = lambda i, x: (f'IF(INDEX(wd_o_me,{i})>0.005,"他欠我们 "&TEXT(INDEX(wd_o_me,{i}),"#,##0.00"),IF(INDEX(wd_o_me,{i})<-0.005,'
                         f'"我们欠他 "&TEXT(-INDEX(wd_o_me,{i}),"#,##0.00"),""))&IF(ABS(INDEX(wd_l_me,{i}))>0.005,'
                         f'IF(ABS(INDEX(wd_o_me,{i}))>0.005,"；","")&"借款还欠 "&TEXT(INDEX(wd_l_me,{i}),"#,##0.00"),"")')
    types = ','.join(chr(34) + t + chr(34) for t in PARTY_TYPES)
    cols = [('A', '名称', None, None, I('name')),
            ('B', '类型', None, None, lambda i, x: f'IF(INDEX(wd_type,{i})=0,"",CHOOSE(INDEX(wd_type,{i}),{types}))'),
            ('C', '开账时往来款\n（正＝他欠我们）', None, MONEY, I('o0')), ('D', '往来款余额\n（正＝他欠我们）', None, MONEY, I('o_me')),
            ('E', '开账时借款\n（我们欠他）', None, MONEY, I('l0')), ('F', '借款余额\n（我们欠他）', None, MONEY, I('l_me')),
            ('G', '说明', None, None, expl)]
    end = listing(ws, r3 + 2, L_PER, 'wd_kp', cols, 'N', height=40)
    ws.merge_cells(f'G{r3 + 2}:J{r3 + 2}')
    tot = r3 + 1
    total(ws, tot, 'A', '合计')
    for col_ in 'CDEF':
        total(ws, tot, col_, f'=SUM({col_}{r3 + 3}:{col_}{end})', MONEY)
    ROWS['wg_p'] = (r3 + 3, tot)
    # ④ 账户里的个人的钱
    section(ws, r4, '④ 账户里的个人的钱（管钱人保管、代垫报销人垫付）')
    atypes = ','.join(chr(34) + t + chr(34) for t in ACC_TYPES)
    say = lambda i, x: (f'IF(INDEX(zd_type,{i})={AT["个人垫付"]},IF(INDEX(zd_b_me,{i})<-0.005,"待报销 "&TEXT(-INDEX(zd_b_me,{i}),"#,##0.00")'
                        f'&"（要管钱人转款报销）",IF(INDEX(zd_b_me,{i})>0.005,"手上还有备用金 "&TEXT(INDEX(zd_b_me,{i}),"#,##0.00"),"已报销清")),'
                        f'IF(INDEX(zd_b_me,{i})<-0.005,"管钱人自己垫了 "&TEXT(-INDEX(zd_b_me,{i}),"#,##0.00"),"管钱人手上的钱 "'
                        f'&TEXT(INDEX(zd_b_me,{i}),"#,##0.00")))')
    cols = [('A', '账户', None, None, lambda i, x: f'INDEX(zd_name,{i})'),
            ('B', '类型', None, None, lambda i, x: f'IF(INDEX(zd_type,{i})=0,"",CHOOSE(INDEX(zd_type,{i}),{atypes}))'),
            ('C', '保管人', None, None, lambda i, x: f'INDEX(zd_holder,{i})'),
            ('D', '月初余额', None, MONEY, lambda i, x: f'INDEX(zd_b_mb,{i})'),
            ('E', '本月收入\n（含报销转款）', None, MONEY, lambda i, x: f'INDEX(zd_in_m,{i})'),
            ('F', '本月支出', None, MONEY, lambda i, x: f'INDEX(zd_out_m,{i})'),
            ('G', '月末余额', None, MONEY, lambda i, x: f'INDEX(zd_b_me,{i})'), ('H', '说明', None, None, say)]
    end = listing(ws, r4 + 2, N_ACCR, 'zd_kpp', cols, 'O', height=40)
    ws.merge_cells(f'H{r4 + 2}:J{r4 + 2}')
    ROWS['wg_a'] = (r4 + 3, end)
    ws.print_area = f'A1:{last}{end}'
    ws.freeze_panes = 'B5'
    landscape(ws)


# ===================================================================================== 费用明细
FY_PERIODS = ['本月', '本年'] + [f'{m}月' for m in range(1, 13)] + ['开账以来']


def build_fy(ws, r):
    last = CL(1 + len(FY_PERIODS))
    title(ws, '="费用明细（每一项、每个月）· "&公司名', last)
    note(ws, '①按利润表项目（收支类别的「利润表项目」）：资金台帐里费用类的收支（退回来的冲减），加上固定资产折旧；人工、安装外包、其他成本在利润表算营业成本。'
             '②按收支类别。本月、本年累计、每个月是【首页】选的年月，开账以来＝开账日到选的月末；还没到的月份空着。', last, height=40)
    period_line(ws, 3, last)
    hdr_ = ['项目'] + ['本月', '本年累计'] + [f'{m}月' for m in range(1, 13)] + ['开账以来']
    section(ws, 5, '① 按利润表项目')
    heads(ws, 6, 'A', hdr_, height=22)
    ws.column_dimensions['A'].width = 30
    for j in range(2, 2 + len(FY_PERIODS)):
        ws.column_dimensions[CL(j)].width = 13
    x = 7
    first = x
    items = [(f'it{k}', PL_ITEMS[k - 1][0] + f'（{PL_ITEMS[k - 1][1]}）') for k in EXP_ITEMS] + [('dep', '折旧（管理费用）')]
    for key, lab in items:
        plain(ws, x, 'A', lab)
        for j, p in enumerate(FY_PERIODS):
            col_ = CL(2 + j)
            v = md(key, p)
            f = f'=IF({int(p[:-1])}>选月,"",{v})' if p.endswith('月') and p != '本月' else '=' + v
            plain(ws, x, col_, f, MONEY)
        x += 1
    total(ws, x, 'A', '合计')
    for j, p in enumerate(FY_PERIODS):
        col_ = CL(2 + j)
        total(ws, x, col_, f'=IF(COUNT({col_}{first}:{col_}{x - 1})=0,"",SUM({col_}{first}:{col_}{x - 1}))', MONEY)
    ROWS['fy1'] = (first, x)
    x += 2
    section(ws, x, '② 按收支类别（费用类）')
    x += 1
    run_count(ws, 'S', 'T', N_CATR, lambda j: f'IF(AND(INDEX({r.cat("type_i")},{j})={CT["费用"]},INDEX({r.cat("first")},{j})=1),1,0)', 'fy_kc')
    zj = r.zj
    cols = [('A', '收支类别', None, None, lambda i, x_: f'INDEX({r.cat("name")},{i})&""')]
    for j, p in enumerate(FY_PERIODS):
        col_ = CL(2 + j)
        lo, hi = f"'{MD}'!{PCOL[p]}$5", f"'{MD}'!{PCOL[p]}$6"
        body = (lambda lo_, hi_, p_: lambda i, x_: (
            (f'IF({int(p_[:-1])}>选月,"",' if p_.endswith('月') and p_ != '本月' else '(') +
            f'ROUND(SUMIFS({zj("plv")},{zj("cat_i")},{i},{per(zj("date_u"), lo_, hi_)}),2))'))(lo, hi, p)
        cols.append((col_, hdr_[1 + j], None, MONEY, body))
    end = listing(ws, x, N_CATR, 'fy_kc', cols, 'R', height=22)
    ROWS['fy2'] = (x + 1, end)
    ws.print_area = f'A1:{last}{end}'
    ws.freeze_panes = 'B5'
    landscape(ws)


# ===================================================================================== 进货汇总 / 销售汇总
def _month_table(ws, x, rows_spec, lab_cols, kname, n, hid, val):
    """a listing with 1..12 月 and 本年累计 after the label columns; val(i, m) = the formula of item i, month m"""
    cols = list(lab_cols)
    c0 = len(lab_cols)
    for m in range(1, 13):
        cols.append((CL(c0 + m), f'{m}月', 13, MONEY, (lambda mm: lambda i, x_: f'IF({mm}>选月,"",{val(i, mm)})')(m)))
    cols.append((CL(c0 + 13), '本年累计', 14, MONEY,
                 lambda i, x_: '+'.join(f'IF({m}>选月,0,{val(i, m)})' for m in range(1, 13))))
    return listing(ws, x, n, kname, cols, hid, height=22)


def build_jhh(ws, r):
    last = 'N'
    title(ws, '="进货汇总（供应商 × 月）· "&公司名', last)
    note(ws, '选的那一年每个月向每个供应商进的货：进货登记（赊的）＋资金台帐的现付进货（填了往来单位的）。没写供应商的现付进货单独一行。'
             '合计就是利润表的进货（材料成本还要减库存增加）。', last, height=40)
    period_line(ws, 3, last)
    j_, z = r.jh, r.zj
    val = lambda i, m: (f'ROUND(SUMIFS({j_("amt_u")},{j_("sup_i")},{i},{per(j_("date_u"), MON_LO(m), MON_HI(m))})'
                        f'+SUMIFS({z("buy")},{z("party_i")},{i},{per(z("date_u"), MON_LO(m), MON_HI(m))}),2)')
    end = _month_table(ws, 5, None, [('A', '供应商', 18, None, lambda i, x_: 'INDEX(wd_name,{0})'.format(i))], 'wd_ksy', L_SUP, 'P', val)
    x = end + 1
    plain(ws, x, 'A', '（现付进货没写供应商、或供应商不在表里）')
    for m in range(1, 14):
        col_ = CL(1 + m)
        if m <= 12:
            body = f'ROUND(SUMIFS({z("buy")},{z("party_i")},0,{per(z("date_u"), MON_LO(m), MON_HI(m))}),2)'
            plain(ws, x, col_, f'=IF({m}>选月,"",{body})', MONEY)
        else:
            plain(ws, x, col_, f'=SUM(B{x}:M{x})', MONEY)
    x += 1
    total(ws, x, 'A', '合计（＝利润表的进货）')
    for m in range(1, 14):
        col_ = CL(1 + m)
        p = f'{m}月' if m <= 12 else '本年'
        v = f'{md("buy_cash", p)}+{md("buy_credit", p)}'
        total(ws, x, col_, f'=IF({m}>选月,"",{v})' if m <= 12 else '=' + v, MONEY)
    ROWS['jhh'] = (6, end, x)
    ws.print_area = f'A1:{last}{x}'
    ws.freeze_panes = 'B5'
    landscape(ws)


def build_xsh(ws, r):
    last = 'O'
    title(ws, '="销售汇总（客户、项目 × 月）· "&公司名', last)
    note(ws, '选的那一年每个月：销售登记（赊的）＋资金台帐的现款销售（退货、退款冲减）。①按客户（现款销售没写客户的单独一行），②按项目（销售登记、'
             '资金台帐的项目写到【基础资料】的项目名称就归进去）。合计就是利润表的营业收入。', last, height=40)
    period_line(ws, 3, last)
    x_, z = r.xs, r.zj
    section(ws, 5, '① 按客户')
    val = lambda i, m: (f'ROUND(SUMIFS({x_("amt_u")},{x_("cus_i")},{i},{per(x_("date_u"), MON_LO(m), MON_HI(m))})'
                        f'+SUMIFS({z("rev")},{z("party_i")},{i},{per(z("date_u"), MON_LO(m), MON_HI(m))}),2)')
    end = _month_table(ws, 6, None, [('A', '客户', 16, None, lambda i, x0: f'INDEX(wd_name,{i})'),
                                     ('B', '项目／地址', 16, None, lambda i, x0: f'INDEX(wd_proj,{i})')], 'wd_kcy', L_CUS, 'Q', val)
    x = end + 1
    plain(ws, x, 'A', '（现款销售没写客户、或客户不在表里）')
    for m in range(1, 14):
        col_ = CL(2 + m)
        if m <= 12:
            body = f'ROUND(SUMIFS({z("rev")},{z("party_i")},0,{per(z("date_u"), MON_LO(m), MON_HI(m))}),2)'
            plain(ws, x, col_, f'=IF({m}>选月,"",{body})', MONEY)
        else:
            plain(ws, x, col_, f'=SUM(C{x}:N{x})', MONEY)
    x += 1
    total(ws, x, 'A', '合计（＝利润表的营业收入）')
    for m in range(1, 14):
        col_ = CL(2 + m)
        p = f'{m}月' if m <= 12 else '本年'
        total(ws, x, col_, f'=IF({m}>选月,"",{md("rev", p)})' if m <= 12 else '=' + md('rev', p), MONEY)
    ROWS['xsh1'] = (7, end, x)
    x += 2
    section(ws, x, '② 按项目')
    x += 1
    run_count(ws, 'S', 'T', N_XMR, lambda j: f'IF(INDEX({r.xm("first")},{j})=1,1,0)', 'xsh_kp')
    pval = lambda i, m: (f'ROUND(SUMIFS({x_("amt_u")},{x_("proj_i")},{i},{per(x_("date_u"), MON_LO(m), MON_HI(m))})'
                         f'+SUMIFS({z("rev")},{z("proj_i")},{i},{per(z("date_u"), MON_LO(m), MON_HI(m))}),2)')
    end2 = _month_table(ws, x, None, [('A', '项目', None, None, lambda i, x0: f'INDEX({r.xm("name")},{i})&""'),
                                      ('B', '说明', None, None, lambda i, x0: f'INDEX({r.xm("note")},{i})&""')], 'xsh_kp', N_XMR, 'R', pval)
    y = end2 + 1
    plain(ws, y, 'A', '（没对上项目的）')
    for m in range(1, 14):
        col_ = CL(2 + m)
        if m <= 12:
            body = (f'ROUND(SUMIFS({x_("amt_u")},{x_("proj_i")},0,{per(x_("date_u"), MON_LO(m), MON_HI(m))})'
                    f'+SUMIFS({z("rev")},{z("proj_i")},0,{per(z("date_u"), MON_LO(m), MON_HI(m))}),2)')
            plain(ws, y, col_, f'=IF({m}>选月,"",{body})', MONEY)
        else:
            plain(ws, y, col_, f'=SUM(C{y}:N{y})', MONEY)
    y += 1
    total(ws, y, 'A', '合计')
    for m in range(1, 14):
        col_ = CL(2 + m)
        p = f'{m}月' if m <= 12 else '本年'
        total(ws, y, col_, f'=IF({m}>选月,"",{md("rev", p)})' if m <= 12 else '=' + md('rev', p), MONEY)
    ROWS['xsh2'] = (x + 1, end2, y)
    ws.print_area = f'A1:{last}{y}'
    ws.freeze_panes = 'C5'
    landscape(ws)


# ===================================================================================== 固定资产折旧
def build_zjb(ws, r):
    last = 'M'
    title(ws, '="固定资产折旧 · "&公司名', last)
    note(ws, '【固定资产】每一项到【首页】选的月末：直线法，开账那天已经有的从开账那个月起提，开账以后买的从下一个月起提，提满为止（尾差放最后一个月），'
             '处置那个月照提。累计折旧含开账前已提；应付设备款＝开账时还欠的＋开账以后买的原值－付的－处置价款（负数＝预付或价款没收到）。', last, height=40)
    period_line(ws, 3, last)
    srcs = ','.join(chr(34) + t + chr(34) for t in GD_SRC)
    A = lambda k: lambda i, x: f'INDEX(ad_{k},{i})'
    me = '月末日'
    state = lambda i, x: (f'IF(AND(INDEX(ad_src,{i})=2,INDEX(ad_rd,{i})>{me}),"月末以后买的",IF(AND(INDEX(ad_dd,{i})>0,INDEX(ad_dd,{i})<={me}),'
                          f'"已处置",IF(OR(INDEX(ad_R,{i})=0,选月序>=INDEX(ad_last,{i})),"已提足",IF(选月序<INDEX(ad_s0,{i}),"还没开始提","在用"))))')
    cols = [('A', '编号', 9, None, lambda i, x: f'INDEX({r.gd("no")},{i})&""'), ('B', '名称', 24, None, lambda i, x: f'INDEX({r.gd("name")},{i})&""'),
            ('C', '来源', 9, None, lambda i, x: f'CHOOSE(MAX(1,INDEX(ad_src,{i})),{srcs})'),
            ('D', '购置日期', 16, DATE_CN, lambda i, x: f'IF(N(INDEX({r.gd("date_u")},{i}))>0,INDEX({r.gd("date_u")},{i}),"")'),
            ('E', '原值', 14, MONEY, A('cost')), ('F', '月折旧额', 12, MONEY, lambda i, x: f'IF(INDEX(ad_R,{i})>0,INDEX(ad_D,{i}),0)'),
            ('G', '开账前已提', 13, MONEY, A('pu')), ('H', '本月折旧', 12, MONEY, A('dep_m')), ('I', '本年折旧', 13, MONEY, A('dep_y')),
            ('J', '累计折旧\n（月末）', 14, MONEY, A('acc_me')),
            ('K', '净值\n（月末）', 14, MONEY, lambda i, x: f'INDEX(ad_cost_me,{i})-INDEX(ad_acc_me,{i})'),
            ('L', '应付设备款\n（月末）', 14, MONEY, A('pay_me')), ('M', '状态\n（月末）', 12, None, state)]
    end = listing(ws, 5, N_GDR, 'ad_kk', cols, 'O', height=40)
    tot = end + 1
    total(ws, tot, 'A', '合计')
    for col_ in 'EGHIJKL':
        total(ws, tot, col_, f'=SUM({col_}6:{col_}{end})', MONEY)
    ROWS['zjb'] = (6, tot)
    ws.print_area = f'A1:{last}{tot}'
    ws.freeze_panes = 'C6'
    landscape(ws)


# ===================================================================================== 投资汇总
def build_tzh(ws, r):
    last = 'L'
    title(ws, '="投资汇总（出资人、实收资本、前期投资）· "&公司名', last)
    note(ws, '①每个出资人：资料金额、实缴（前期投资）、开账以后投入和取款（资金台帐，到【首页】选的月末）、实收资本、持股比例（按权重，只是显示）。'
             '②前期投资明细（【投资登记】②，「算不算」＝算不算进实收资本）。③开账那天：投资总额不等于开账的资金余额，开账那天的资产－负债－实收资本＝倒算的'
             '未分配利润。', last, height=52)
    period_line(ws, 3, last)
    z, t = r.zj, r.tz
    section(ws, 5, '① 出资人')
    cols = [('A', '出资人', 12, None, lambda i, x: f'INDEX(inv_name,{i})&""'),
            ('B', '持股权重', 10, GEN, lambda i, x: f'IF(ISNUMBER(INDEX({r.inv("w")},{i})),INDEX({r.inv("w")},{i}),"")'),
            ('C', '持股比例', 10, PCT, lambda i, x: f'IF(ISNUMBER(INDEX({r.inv("ratio")},{i})),INDEX({r.inv("ratio")},{i}),"")'),
            ('D', '资料金额', 14, MONEY, lambda i, x: f'ROUND(SUMIFS({t("doc_u")},{t("inv_i")},{i},{t("ok")},1),2)'),
            ('E', '实缴\n（前期投资）', 14, MONEY, lambda i, x: f'ROUND(SUMIFS({t("paid_u")},{t("inv_i")},{i},{t("ok")},1),2)'),
            ('F', '开账以后投入\n（到月末）', 14, MONEY,
             lambda i, x: f'ROUND(SUMIFS({z("cap")},{z("inv_i")},{i},{z("cls")},{CT["股东投入"]},{upto(z("date_u"), "月末日")}),2)'),
            ('G', '开账以后取款\n（到月末）', 18, MONEY,
             lambda i, x: f'ROUND(-SUMIFS({z("cap")},{z("inv_i")},{i},{z("cls")},{CT["股东取款"]},{upto(z("date_u"), "月末日")}),2)'),
            ('H', '实收资本\n（月末）', 14, MONEY, lambda i, x: f'ROUND({CL(5)}{{row}}+F{{row}}-G{{row}},2)'),
            ('I', '状态', 12, None, lambda i, x: f'INDEX({r.inv("state")},{i})&""')]
    end = listing(ws, 6, N_INV, 'inv_lk', cols, 'N', height=36)
    for x in range(7, end + 1):
        ws[f'H{x}'] = ws[f'H{x}'].value.replace('{row}', str(x))
    tot = end + 1
    total(ws, tot, 'A', '合计')
    for col_ in 'DEFGH':
        total(ws, tot, col_, f'=SUM({col_}7:{col_}{end})', MONEY)
    total(ws, tot, 'B', f'=SUM(B7:B{end})', GEN)
    ROWS['tzh1'] = (7, tot)
    x = tot + 2
    section(ws, x, '② 前期投资明细（录入本【投资登记】②）')
    x += 1
    run_count(ws, 'Q', 'R', N_TZ_R(), lambda j: (f'IF(OR(INDEX({t("inv")},{j})&""<>"",INDEX({t("no")},{j})&""<>"",'
                                                f'INDEX({t("doc")},{j})&""<>"",INDEX({t("paid")},{j})&""<>""),1,0)'), 'tzh_kr')
    T = lambda k: lambda i, x_: f'INDEX({t(k)},{i})&""'
    ways = ','.join(chr(34) + w + chr(34) for w in INV_WAYS)
    cols2 = [('A', '编号', None, None, T('no')), ('B', '出资人', None, None, T('inv')), ('C', '阶段', None, None, T('stage')),
             ('D', '资料金额', None, MONEY, lambda i, x_: f'IF(ISNUMBER(INDEX({t("doc")},{i})),INDEX({t("doc")},{i}),"")'),
             ('E', '实缴金额', None, MONEY, lambda i, x_: f'IF(ISNUMBER(INDEX({t("paid")},{i})),INDEX({t("paid")},{i}),"")'),
             ('F', '方式', None, None, T('way')), ('G', '记入', None, None, T('to')),
             ('H', '日期', None, DATE_CN, lambda i, x_: f'IF(N(INDEX({t("date_u")},{i}))>0,INDEX({t("date_u")},{i}),"开账前")'),
             ('I', '状态', None, None, T('state')), ('J', '来源', None, None, T('src')), ('K', '说明', 40, None, T('note')),
             ('L', '算不算', 10, None, lambda i, x_: f'IF(N(INDEX({t("ok")},{i}))=1,IF(N(INDEX({t("paid_u")},{i}))<>0,"算","只记资料"),"不算")')]
    end2 = listing(ws, x, N_TZ_R(), 'tzh_kr', cols2, 'P', height=22)
    tot2 = end2 + 1
    total(ws, tot2, 'A', '合计（算的）')
    total(ws, tot2, 'D', f'=ROUND(SUMIFS({t("doc_u")},{t("ok")},1),2)', MONEY)
    total(ws, tot2, 'E', f'=ROUND(SUMIFS({t("paid_u")},{t("ok")},1),2)', MONEY)
    ROWS['tzh2'] = (x + 1, tot2)
    y = tot2 + 2
    section(ws, y, '③ 开账那天（录入本【基础资料】）')
    y += 1
    opening = [('开账时的资产（资金、应收预付、固定资产净值、库存…）', '报_开账资产'), ('开账时的负债（应付、预收订金、借款、还欠的设备款…）', '报_开账负债'),
               ('开账时的实收资本（前期投资的实缴）', '报_开账资本'), ('倒算的未分配利润（资产－负债－实收资本）', '报_倒算')]
    ROWS['tzh3'] = y
    for k, (lab, n_) in enumerate(opening):
        ws.merge_cells(f'A{y + k}:E{y + k}')
        plain(ws, y + k, 'A', lab)
        plain(ws, y + k, 'F', '=' + n_, MONEY)
    end_all = y + len(opening) - 1
    ws.print_area = f'A1:{last}{end_all}'
    ws.freeze_panes = 'B5'
    landscape(ws)


def N_TZ_R():
    return TZ1 - TZ0 + 1
