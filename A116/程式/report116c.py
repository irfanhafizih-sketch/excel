"""Report book, part C: 发票汇总 (each 往来单位: invoices to issue / issued by 版块, invoices to receive / received; the 12 months),
工资汇总 (each employee this month and this year; the 12 months), 资金汇总 (each account; money in / out by kind of 收支类别), 费用明细
(the costs worked out automatically and each 收支类别 of 资金台帐 by 归属月份), 使用说明 and 首页."""
from rbase116 import *
import guide116

FY_N = 30 if SMALL else N_CAT
ACC_TYPE_TXT = 'CHOOSE(MAX(1,MIN(6,{t})),' + ','.join(f'"{t}"' for t in ACC_TYPES) + ')'
DW_TYPE_TXT = 'IF({t}=0,"",CHOOSE(MAX(1,MIN(4,{t})),' + ','.join(f'"{t}"' for t in DW_TYPES) + '))'
GS_TXT = 'IF({g}=0,"",CHOOSE(MAX(1,MIN(10,{g})),' + ','.join(f'"{GS_NAMES[k]}"' for k in range(1, 11)) + '))'


def seg_txt(code):
    return f'IF({code}=1,版块1,IF({code}=2,版块2,"公共"))'


# ===================================================================== 发票汇总
def build_fp(ws, r):
    top(ws, '发票汇总', 'K', '到月末：① 每个往来单位：应开票（礼品卡要票的订单按交付、超市卡按售卡的开票金额）、已开票（销项发票），应收票（要票的采购）、已收票'
                           '（进项发票），按版块分；版块没对上的票（两个版块都有的单位没手选）单列。② 选的那一年每个月的销项、进项发票。', note_h=40)
    widths(ws, {'A': 26, 'B': 12, **{CL(c): 14 for c in range(3, 12)}})
    section(ws, 3, '① 每个往来单位（到月末）')
    w = lambda k, i: f'INDEX(wl_{k},{i})'
    issued = lambda i: f'({w("xi0", i)}+{w("xi1", i)}+{w("xi2", i)})'
    got = lambda i: f'({w("ji0", i)}+{w("ji1", i)}+{w("ji2", i)})'
    cols = [('A', '往来单位', lambda i: w('name', i), None, False),
            ('B', '类型', lambda i: DW_TYPE_TXT.format(t=w('type', i)), None, False),
            ('C', '="应开票·"&版块1', lambda i: w('iv1', i), MONEY, True),
            ('D', '="应开票·"&版块2', lambda i: w('iv2', i), MONEY, True),
            ('E', '已开票', issued, MONEY, True),
            ('F', '其中版块没对上', lambda i: w('xi0', i), MONEY, True),
            ('G', '未开票', lambda i: f'{w("iv1", i)}+{w("iv2", i)}-{issued(i)}', MONEY, True),
            ('H', '应收票（要票的采购）', lambda i: f'{w("ai1", i)}+{w("ai2", i)}', MONEY, True),
            ('I', '已收票', got, MONEY, True),
            ('J', '其中版块没对上', lambda i: w('ji0', i), MONEY, True),
            ('K', '未收票', lambda i: f'{w("ai1", i)}+{w("ai2", i)}-{got(i)}', MONEY, True)]
    a, b = table(ws, 4, cols, N_DW, 'wl_ci', 'N')
    ROWS['fp1'] = (a, b)
    cf_remind(ws, f'G{a}:G{b}', f'N(G{a})>0.005')
    cf_remind(ws, f'K{a}:K{b}', f'N(K{a})>0.005')
    x = b + 2
    section(ws, x, '② 选的那一年每个月（开票日期）')
    x += 1
    head(ws, x, 'A', '项目')
    mon_hdr(ws, x, 2)
    head(ws, x, 'N', '本年')
    x += 1
    rows = {}
    m = lambda i: ym(i)
    lines = [('xa', '销项·金额', 'xxm_amt'), ('xt', '销项·税额', 'xxm_tax'), ('xs', '销项·价税合计', 'xxm_total'),
             ('ja', '进项·金额', 'jxm_amt'), ('jt', '进项·税额', 'jxm_tax'), ('js', '进项·价税合计', 'jxm_total')]
    for k, label, nm_ in lines:
        rows[k] = x
        plain(ws, x, 'A', label)
        p = nm_.split('_')[0]
        for i in range(1, 13):
            auto(ws, x, CL(1 + i), f'=IF(AND({m(i)}>=1,{m(i)}<={N_MON}),SUMIFS({nm_},{p}_use,1,{p}_mi,{m(i)}),0)', MONEY)
        total(ws, x, 'N', f'=SUMPRODUCT((COLUMN(B{x}:M{x})-1<=选月)*B{x}:M{x})', MONEY)
        x += 1
    ROWS['fp2'] = rows
    ws.freeze_panes = 'B4'
    landscape(ws)
    ws.print_area = f'A1:N{x}'
    ws.column_dimensions['L'].width = 14
    ws.column_dimensions['M'].width = 14


# ===================================================================== 工资汇总
def build_gzh(ws, r):
    top(ws, '工资汇总', 'O', '① 每个员工这个月、本年的应发、个人社保公积金、个税、实发、公司社保公积金、人工成本（工资表，按工资月份）；② 选的那一年每个月。'
                           '月末还没发的工资、还没交的社保个税看资产负债表。', note_h=34)
    widths(ws, {'A': 12, 'B': 10, **{CL(c): 13 for c in range(3, 16)}})
    section(ws, 3, '① 每个员工')
    y = lambda k, i: f'INDEX(yg_{k},{i})'
    cols = [('A', '员工', lambda i: y('name', i), None, False),
            ('B', '版块', lambda i: seg_txt(y('seg', i)), None, False),
            ('C', '本月应发', lambda i: y('m_gross', i), MONEY, True),
            ('D', '个人社保', lambda i: y('m_ssme', i), MONEY, True),
            ('E', '个人公积金', lambda i: y('m_hfme', i), MONEY, True),
            ('F', '个税', lambda i: y('m_tax', i), MONEY, True),
            ('G', '本月实发', lambda i: y('m_netu', i), MONEY, True),
            ('H', '公司社保', lambda i: y('m_ssco', i), MONEY, True),
            ('I', '公司公积金', lambda i: y('m_hfco', i), MONEY, True),
            ('J', '本月人工成本', lambda i: y('m_costu', i), MONEY, True),
            ('K', '本年应发', lambda i: y('y_gross', i), MONEY, True),
            ('L', '本年个税', lambda i: y('y_tax', i), MONEY, True),
            ('M', '本年实发', lambda i: y('y_netu', i), MONEY, True),
            ('N', '本年人工成本', lambda i: y('y_costu', i), MONEY, True)]
    a, b = table(ws, 4, cols, N_YG, 'yg_cg', 'Q')
    ROWS['gz1'] = (a, b)
    x = b + 2
    section(ws, x, '② 选的那一年每个月')
    x += 1
    head(ws, x, 'A', '项目')
    ws.merge_cells(f'A{x}:B{x}')
    for i in range(12):
        head(ws, x, CL(3 + i), f'{i + 1}月')
    head(ws, x, 'O', '本年')
    x += 1
    rows = {}
    lines = [('gross', '应发工资'), ('ssme', '个人社保'), ('hfme', '个人公积金'), ('tax', '个税'), ('netu', '实发工资'), ('ssco', '公司社保'),
             ('hfco', '公司公积金'), ('costu', '人工成本'), ('paid', '资金台帐发的工资'), ('sv', '资金台帐交的社保公积金个税')]
    for k, label in lines:
        rows[k] = x
        plain(ws, x, 'A', label)
        ws.merge_cells(f'A{x}:B{x}')
        for i in range(1, 13):
            mi = ym(i)
            if k == 'paid':
                f = f'IF(AND({mi}>=1,{mi}<={N_MON}),SUMIFS(zjm_wv,zjm_mi,{mi}),0)'
            elif k == 'sv':
                f = f'IF(AND({mi}>=1,{mi}<={N_MON}),SUMIFS(zjm_sv,zjm_mi,{mi}),0)'
            else:
                f = f'IF(AND({mi}>=1,{mi}<={N_MON}),SUMIFS(gzm_{k},gzm_mi,{mi},gzm_ok,1),0)'
            auto(ws, x, CL(2 + i), '=' + f, MONEY)
        total(ws, x, 'O', f'=SUMPRODUCT((COLUMN(C{x}:N{x})-2<=选月)*C{x}:N{x})', MONEY)
        x += 1
    ROWS['gz2'] = rows
    ws.freeze_panes = 'C4'
    landscape(ws)
    ws.print_area = f'A1:O{x}'


# ===================================================================== 资金汇总
FLOW_TYPES = [t for t in CAT_TYPES if t != '内部转账']


def build_zjh(ws, r):
    top(ws, '资金汇总', 'I', '① 每个资金账户：年初、月初、本月收入、本月支出、月末，本年收入、支出（内部转账两边都算）。个人卡负数＝公司欠他（资产负债表算其他应付）。'
                           '② 本月、本年的钱按收支类别的类型（内部转账不算）；类别没选对的钱是「待查」。', note_h=40)
    widths(ws, {'A': 22, 'B': 10, **{CL(c): 15 for c in range(3, 10)}})
    section(ws, 3, '① 每个账户')
    A_ = lambda k, i: f'INDEX(zh_{k},{i})'
    cols = [('A', '账户', lambda i: A_('name', i), None, False),
            ('B', '类型', lambda i: ACC_TYPE_TXT.format(t=A_('type', i)), None, False),
            ('C', '年初', lambda i: A_('bB', i), MONEY, True),
            ('D', '月初', lambda i: A_('bM0', i), MONEY, True),
            ('E', '本月收入', lambda i: A_('min', i), MONEY, True),
            ('F', '本月支出', lambda i: A_('mout', i), MONEY, True),
            ('G', '月末', lambda i: A_('bE', i), MONEY, True),
            ('H', '本年收入', lambda i: A_('yin', i), MONEY, True),
            ('I', '本年支出', lambda i: A_('yout', i), MONEY, True)]
    a, b = table(ws, 4, cols, N_ACC, 'zh_c', 'K')
    ROWS['zj1'] = (a, b)
    cf_bad(ws, f'G{a}:G{b}', f'AND(N(G{a})<-0.005,$B{a}<>"个人卡")')
    x = b + 2
    section(ws, x, '② 按收支类别的类型（内部转账不算）')
    x += 1
    for col_, h in zip('ABCDE', ('类型', '本月收入', '本月支出', '本年收入', '本年支出')):
        head(ws, x, col_, h)
    x += 1
    rows = {}
    mon_ = 'zjm_mi,本月序'
    year_ = 'zjm_mi,">="&年起序,zjm_mi,"<="&末序'
    for t in FLOW_TYPES + ['待查']:
        code = 0 if t == '待查' else CT[t]
        rows[t] = x
        plain(ws, x, 'A', t)
        base = f'zjm_eff,{code},zjm_ok,1' if code == 0 else f'zjm_eff,{code}'
        auto(ws, x, 'B', f'=SUMIFS(zjm_net,{base},zjm_net,">0",{mon_})', MONEY)
        auto(ws, x, 'C', f'=-SUMIFS(zjm_net,{base},zjm_net,"<0",{mon_})', MONEY)
        auto(ws, x, 'D', f'=SUMIFS(zjm_net,{base},zjm_net,">0",{year_})', MONEY)
        auto(ws, x, 'E', f'=-SUMIFS(zjm_net,{base},zjm_net,"<0",{year_})', MONEY)
        x += 1
    rows['sum'] = x
    total(ws, x, 'A', '合计')
    for col_ in 'BCDE':
        total(ws, x, col_, f'=SUM({col_}{rows[FLOW_TYPES[0]]}:{col_}{x - 1})', MONEY)
    ROWS['zj2'] = rows
    cf_bad(ws, f'B{rows["待查"]}:E{rows["待查"]}', f'ABS(N(B{rows["待查"]}))>0.005')
    ws.freeze_panes = 'B4'
    landscape(ws)
    ws.print_area = f'A1:I{x}'


# ===================================================================== 费用明细
def tzsum(t, m):
    return '+'.join(f'SUMIF(tzm_ak,({t}*10+{s})*1000+{m},tzm_amtu)' for s in (1, 2))


def build_fym(ws, r):
    last = 'P'
    top(ws, '费用明细', last, '上面是自动算的（工资表的人工成本、采购、税点、库存、返利、售卡折扣、往来调整），下面是资金台帐每个费用、收入类别（按归属月份）。'
                            '费用正数＝花的钱，退回的是负数；收入正数＝收到的；利息收入是负的财务费用。', note_h=40)
    widths(ws, {'A': 30, 'B': 16, 'C': 14, 'D': 15})
    for i in range(12):
        ws.column_dimensions[CL(5 + i)].width = 12
    heads(ws, 4, 'A', ['项目', '利润表项目', '本月', '本年'], height=30)
    mon_hdr(ws, 4, 5)
    auto_rows = [('人工成本（工资表）', '人工成本', 'ydd_t_e1', None), ('商品采购成本', '营业成本', 'ydd_t_c1', None),
                 ('开票税点', '营业成本', 'ydd_t_c3', None), ('库存增加（月末盘点）', '营业成本（减）', 'ydd_t_c2', None),
                 ('采购返利', '营业成本（减）', 'ydd_t_c4', None), ('售卡折扣（面值－售价）', '营业收入（减）', 'ydd_t_r3', None),
                 ('销售折让', '营业收入（减）', 'ydd_t_r5', None), ('坏账核销', '营业外支出', None, TT['坏账核销']),
                 ('应付核销', '营业外收入', None, TT['应付核销'])]
    rows = {}
    for i, (lab, gname, k, t) in enumerate(auto_rows):
        rr = 5 + i
        rows[lab] = rr
        plain(ws, rr, 'A', lab)
        plain(ws, rr, 'B', gname)
        if k:
            auto(ws, rr, 'C', '=' + at_now(k), MONEY)
            auto(ws, rr, 'D', '=' + year_sum(k), MONEY)
            for j in range(12):
                auto(ws, rr, CL(5 + j), '=' + at_m(k, j + 1), MONEY)
        else:
            auto(ws, rr, 'C', f'=IF(本月序<1,0,{tzsum(t, "本月序")})', MONEY)
            for j in range(12):
                mi = ym(j + 1)
                auto(ws, rr, CL(5 + j), f'=IF(AND({mi}>=1,{mi}<={N_MON}),{tzsum(t, mi)},0)', MONEY)
            auto(ws, rr, 'D', f'=SUMPRODUCT((COLUMN(E{rr}:P{rr})-4<=选月)*E{rr}:P{rr})', MONEY)
    ROWS['fy_auto'] = rows
    x = 5 + len(auto_rows) + 1
    section(ws, x, '资金台帐的费用、收入（按类别、按归属月份）', 'A')
    L_ = lambda k: lambda i: f'INDEX(lbd_{k},{i})'
    cols = [('A', '收支类别', L_('name'), None, False),
            ('B', '利润表项目', lambda i: GS_TXT.format(g=f'INDEX(lbd_gs,{i})'), None, False),
            ('C', '本月', L_('now'), MONEY, False), ('D', '本年', L_('year'), MONEY, False)]
    cols += [(CL(5 + j), f'{j + 1}月', L_(f'm{j + 1}'), MONEY, False) for j in range(12)]
    first = x + 2
    for col_, h, fn, fmt, sm in cols:
        head(ws, x + 1, col_, h)
    listing(ws, first, FY_N, 'lbd_c', 'S', [(col_, fn, fmt) for col_, h, fn, fmt, sm in cols])
    lined(ws, f'A{first}:{last}{first + FY_N - 1}', f'$S{first}>0')
    ROWS['fy_list'] = (first, first + FY_N - 1)
    warn_cell(ws, 3, 'E', f'=IF(MAX(lbd_c)>{FY_N},"收支类别比 {FY_N} 个多，下面只列前 {FY_N} 个","")')
    ws.freeze_panes = 'C5'
    landscape(ws)
    ws.print_area = f'A1:{last}{first + FY_N - 1}'


# ===================================================================== 使用说明
def build_sm(ws, r):
    title(ws, '=公司名&" · 使用说明（报表本）"', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide116.REPORT_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'


# ===================================================================== 首页
def build_home(ws, r):
    last = 'H'
    title(ws, '=公司名&" · 首页（"&期间&"）"', last)
    note(ws, '在 B4 填年份、D4 填月份（空着＝最后一笔记录的那个月），所有报表跟着变。数字从录入本取：两本放在同一个文件夹，打开报表本时选「更新链接」。',
         last, height=34)
    widths(ws, {'A': 40, 'B': 16, 'C': 16, 'D': 30, 'E': 4, 'F': 34, 'G': 16, 'H': 30})
    plain(ws, 4, 'A', '选年份（空＝最后记账的年份）')
    plain(ws, 4, 'C', '月份')
    auto(ws, 5, 'A', '="报表期间："&期间&"（开账 "&TEXT(开账日期,"yyyy-mm-dd")&"，最后一笔记录 "&TEXT(最后记录日期,"yyyy-mm-dd")&"）"', None)
    ws.merge_cells(f'A5:{last}5')
    lr = ROWS['lr']
    bs = ROWS['bs']
    L_ = lambda k, col_: f"'{LR}'!${col_}${lr[k]}"
    B_ = lambda k, col_='E': f"'{ZCB}'!${col_}${bs[k]}"
    section(ws, 7, '① 本月和本年', 'A')
    heads(ws, 8, 'A', ['项目', '本月', '本年累计'], height=24)
    items = [('="营业收入·"&版块1', 'rev', 'B', 'F'), ('="营业收入·"&版块2', 'rev', 'C', 'G'), ('营业收入（合计）', 'rev', 'E', 'I'),
             ('毛利（合计）', 'gp', 'E', 'I'), ('="净利润·"&版块1', 'np', 'B', 'F'), ('="净利润·"&版块2', 'np', 'C', 'G'),
             ('净利润·公共（费用为负）', 'np', 'D', 'H'), ('净利润（合计）', 'np', 'E', 'I')]
    for i, (lab, k, c1, c2) in enumerate(items):
        rr = 9 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + L_(k, c1), MONEY)
        auto(ws, rr, 'C', '=' + L_(k, c2), MONEY)
    ROWS['home_pl0'] = 9
    section(ws, 7, '② 月末余额', 'F')
    heads(ws, 8, 'F', ['项目', '月末'], height=24)
    bal = [('货币资金', B_('a1')), ('应收账款', B_('a2')), ('预收账款', B_('l2')), ('应付账款', B_('l1')),
           ('预收卡款（超市卡未兑换余额）', B_('l3')), ('应付员工垫付款（还没报销的）', B_('l4')), ('未交付订单的采购', B_('a5')),
           ('资产负债表核对（应该是 0）', B_('chk'))]
    for i, (lab, f) in enumerate(bal):
        plain(ws, 9 + i, 'F', lab)
        auto(ws, 9 + i, 'G', '=' + f, MONEY)
    ROWS['home_bal0'] = 9
    chk = 9 + len(bal) - 1
    cf_bad(ws, f'G{chk}', f'ABS(G{chk})>0.005')
    # 录入本的问题
    x = 19
    section(ws, x, '③ 录入本要处理的（红字的行不算；资金台帐红字的钱算待查）', 'A')
    heads(ws, x + 1, 'A', ['表', '红字', '注意', '说明'], height=24)
    red = lambda rng_: f'SUMPRODUCT((LEN({rng_})>0)*(LEFT({rng_},2)<>"注意")*(LEFT({rng_},1)<>"（"))'
    warn = lambda rng_: f'SUMPRODUCT((LEFT({rng_},2)="注意")*1)'
    tc = lambda sh, cmap, r1_: r.c(sh, cmap['tip'], R0, r1_)
    checks = [(ZJ, tc(ZJ, ZJc, ZJ1), '钱照样算在账户上，分类算待查'), (LP, tc(LP, LPc, LP1), ''), (SK, tc(SK, SKc, SK1), ''),
              (DH, tc(DH, DHc, DH1), ''), (CG, tc(CG, CGc, CG1), ''), (GZ, tc(GZ, GZc, GZ1), ''), (TZ, tc(TZ, TZc, TZ1), ''),
              (KU, tc(KU, KUc, KU1), ''), (QC, tc(QC, QCc, QC1), ''), (DW, tc(DW, DWc, DW1), '那个单位不算'), (YG, tc(YG, YGc, YG1), ''),
              (f'{JC}（资金账户）', r.c(JC, ACCc['tip'], ACC0, ACC1), ''), (f'{JC}（收支类别）', r.c(JC, CATc['tip'], CAT0, CAT1), ''),
              (f'{JC}（电商平台）', r.c(JC, PTc['tip'], PT0, PT1), ''),
              (f'{JC}（设置）', r.c(JC, 'A', max(SET.values()) + 1, max(SET.values()) + 1), '开账日期、版块名称、比例这些'),
              (XX, r.c(XX, FPc['tip'], R0, XX1), '对不上往来单位的票不算'), (JX, r.c(JX, FPc['tip'], R0, JX1), '对不上往来单位的票不算')]
    for i, (sh, rng_, txt) in enumerate(checks):
        rr = x + 2 + i
        plain(ws, rr, 'A', sh)
        auto(ws, rr, 'B', '=' + red(rng_), INT)
        auto(ws, rr, 'C', '=' + warn(rng_), INT)
        plain(ws, rr, 'D', txt)
        cf_bad(ws, f'B{rr}', f'B{rr}>0')
        cf_remind(ws, f'C{rr}', f'C{rr}>0')
    ROWS['home_red0'] = x + 2
    ROWS['home_red1'] = x + 1 + len(checks)
    y = x + 2 + len(checks) + 1
    section(ws, y, '④ 提醒（到月末；员工报销、超市卡按今天，收款按录入本记到最后）', 'A')
    rem = [('待查的钱（资金台帐类别没选对的）', 'SUMIFS(zjm_dq,zjm_mi,"<="&末序)', MONEY),
           ('员工垫付过了还款日还没报销的', 'SUM(yg_late)', MONEY),
           ('超市卡过了有效期还有余额的批次',
            'SUMPRODUCT((skm_rk>0)*(skm_expu>0)*(skm_expu<今天)*((skm_fu-skm_preu-skm_spec-skm_alloc-skm_xexp)>0.005))', INT),
           ('客户欠款超过账期的', 'SUM(wl_over)', MONEY),
           ('礼品卡月末还没交付的订单（单）', 'COUNTIFS(lpm_ok,1,lpm_du,"<="&月末,lpm_dmi,">"&末序)', INT),
           ('礼品卡已交付还没收齐的钱', 'SUMIFS(lpm_unpaid,lpm_dmi,">0",lpm_dmi,"<="&末序)', MONEY),
           ('未开票（应开票－已开票）', 'SUM(wl_iv1)+SUM(wl_iv2)-SUM(wl_xi0)-SUM(wl_xi1)-SUM(wl_xi2)', MONEY),
           ('未收票（要票的采购－已收票）', 'SUM(wl_ai1)+SUM(wl_ai2)-SUM(wl_ji0)-SUM(wl_ji1)-SUM(wl_ji2)', MONEY),
           ('首页选的月份超过这套账的月份（要开新账）', f'IF(月序>{N_MON},1,0)', INT)]
    for i, (lab, f, fmt) in enumerate(rem):
        rr = y + 1 + i
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', '=' + f, fmt)
        cf_remind(ws, f'B{rr}', f'ABS(N(B{rr}))>0.005')
    ROWS['home_rem0'] = y + 1
    # 目录
    z = 19
    section(ws, z, '⑤ 报表目录（点名字跳过去）', 'F')
    toc = [(LR, '本月、本年，两个版块、公共、合计'), (YL, '选的那一年每个月（选版块）'), (ZCB, '月末、年初，每个版块一栏'),
           (BK, '两个版块并排、每个月的趋势'), (DD, '礼品卡每一单的毛利、收款、开票'), (KY, '每个客户、每一批卡的兑换和余额'),
           (BX, '员工垫付、报销、逾期没报的'), (WL, '客户、供应商、其他往来、借款'), (DZ, '选一个往来单位出对账单'), (FP, '应开票、已开票、应收票、已收票'),
           (GZH, '每个员工的工资、社保、个税'), (ZJH, '每个账户的收支和余额'), (FYM, '每个费用、收入类别每个月'), (SM, '怎么看')]
    for i, (sh, txt) in enumerate(toc):
        jump(ws, z + 1 + i, 'F', sh, f"'{sh}'!A1")
        plain(ws, z + 1 + i, 'G', txt)
        ws.merge_cells(f'G{z + 1 + i}:H{z + 1 + i}')
    landscape(ws)
    ws.print_area = f'A1:{last}{max(y + len(rem), z + len(toc)) + 1}'
