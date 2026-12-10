"""Report book, part B: 订单利润 (礼品卡: the orders delivered in the month with their purchases, 税点, profit, money, invoices; the
orders not delivered yet), 超市卡余额 (each customer's cards at 月末, each batch as recorded so far, the 12 months), 员工报销跟踪 (each
employee's advances and what is still owed, the lines not reimbursed, one employee's detail), 往来汇总 (customers, suppliers, other 往来
and loans), 往来对账单 (one unit's statement for the dates picked)."""
from rbase116 import *
import ledger116b as LB

DD_N1 = 30 if SMALL else 300
DD_N2 = 20 if SMALL else 200
KY_N1 = 20 if SMALL else 100
BX_N2 = 40 if SMALL else 300


def _txt(r, sheet, cmap, key, r0, r1, i):
    return f'INDEX({r.c(sheet, cmap[key], r0, r1)},{i})&""'


def _num(r, sheet, cmap, key, r0, r1, i):
    return f'N(INDEX({r.c(sheet, cmap[key], r0, r1)},{i}))'


def flags(ws, sheet, specs):
    """list flags and running counts after a mirror's columns: specs = [(flag key, fn(x) → condition)]"""
    from rbase116 import mirror_extra, MIRROR_SPEC
    out = []
    for k, cond in specs:
        out.append((k, lambda x, cond=cond: f'=IF({cond(x)},1,0)'))
        ck = 'c' + k
        out.append((ck, lambda x, k=k, ck=ck: f'={MC[sheet][k]}{x}' if x == D0 else f'={MC[sheet][ck]}{x - 1}+{MC[sheet][k]}{x}'))
    mirror_extra(ws, sheet, out)


# ===================================================================== 订单利润
def build_dd(ws, r, mws):
    flags(mws[LPM], LPM, [('fd', lambda x: f'AND(本月序>0,{mref(LPM, "rmo", x)}=本月序)'),
                          ('fo', lambda x: f'AND({mref(LPM, "ok", x)}=1,{mref(LPM, "du", x)}<=月末,{mref(LPM, "dmi", x)}>末序)')])
    top(ws, '礼品卡订单利润', 'O', '① 这个月交付的订单：收入、跟着这一单的采购和税点、毛利，钱收了没有、票开了没有；② 月末还没交付的订单：已经收的钱（预收）、'
                               '已经买的货（挂在未交付订单的采购）。采购、已收、已开票按录入本记到最后的算（客户的钱、开的票按订单先后分）。', note_h=40)
    widths(ws, {'A': 16, 'B': 13, 'C': 20, 'D': 22, 'E': 13, 'F': 13, 'G': 13, 'H': 11, 'I': 13, 'J': 9, 'K': 13, 'L': 13, 'M': 13,
                'N': 13, 'O': 12})
    T = lambda k, i: _txt(r, LP, LPc, k, R0, LP1, i)
    cost = lambda i: f'SUMIF(cgm_oi,{i},cgm_amtu)'
    tp = lambda i: f'SUMIF(cgm_oi,{i},cgm_tpu)'
    cu = lambda i: f'INDEX(lpm_cu,{i})'
    inv = lambda i: (f'MIN(INDEX(lpm_iv,{i}),MAX(0,INDEX(wl_xia1,MAX(1,{cu(i)}))-(INDEX(lpm_ivc,{i})-INDEX(lpm_iv,{i}))))')
    section(ws, 3, '① 这个月交付的订单')
    cols = [('A', '订单号', lambda i: T('no', i), None, False),
            ('B', '订单日期', lambda i: f'INDEX(lpm_du,{i})', DATE, False),
            ('C', '客户', lambda i: f'INDEX(lb_dw,MAX(1,{cu(i)}))&""', None, False),
            ('D', '商品', lambda i: T('item', i), None, False),
            ('E', '金额（收入）', lambda i: f'INDEX(lpm_amtu,{i})', MONEY, True),
            ('F', '交付日期', lambda i: f'INDEX(lpm_dd,{i})', DATE, False),
            ('G', '采购成本', cost, MONEY, True),
            ('H', '开票税点', tp, MONEY, True),
            ('I', '毛利', lambda i: f'INDEX(lpm_amtu,{i})-{cost(i)}-{tp(i)}', MONEY, True),
            ('J', '毛利率', lambda i: div(f'INDEX(lpm_amtu,{i})-{cost(i)}-{tp(i)}', f'INDEX(lpm_amtu,{i})'), RATE, False),
            ('K', '已收', lambda i: f'INDEX(lpm_paid,{i})', MONEY, True),
            ('L', '未收', lambda i: f'INDEX(lpm_unpaid,{i})', MONEY, True),
            ('M', '应开票', lambda i: f'INDEX(lpm_iv,{i})', MONEY, True),
            ('N', '已开票', inv, MONEY, True),
            ('O', '未开票', lambda i: f'INDEX(lpm_iv,{i})-{inv(i)}', MONEY, True)]
    a, b = table(ws, 4, cols, DD_N1, 'lpm_cfd', 'Q')
    ROWS['dd1'] = (a, b)
    x = b + 2
    section(ws, x, '② 月末还没交付的订单')
    cols2 = [('A', '订单号', lambda i: T('no', i), None, False),
             ('B', '订单日期', lambda i: f'INDEX(lpm_du,{i})', DATE, False),
             ('C', '客户', lambda i: f'INDEX(lb_dw,MAX(1,{cu(i)}))&""', None, False),
             ('D', '商品', lambda i: T('item', i), None, False),
             ('E', '金额', lambda i: f'INDEX(lpm_amtu,{i})', MONEY, True),
             ('F', '已收（预收）', lambda i: f'INDEX(lpm_paid,{i})', MONEY, True),
             ('G', '已采购', cost, MONEY, True),
             ('H', '开票税点', tp, MONEY, True),
             ('I', '下单几天', lambda i: f'月末-INDEX(lpm_du,{i})', INT, False)]
    a2, b2 = table(ws, x + 1, cols2, DD_N2, 'lpm_cfo', 'R')
    ROWS['dd2'] = (a2, b2)
    jump(ws, 3, 'H', f'→ 跳到 ② 月末还没交付的订单（第 {x} 行）', f"'{ws.title}'!A{x}")
    warn_cell(ws, 3, 'D', f'=IF(MAX(lpm_cfd)>{DD_N1},"这个月交付的订单比 {DD_N1} 单多，下面只列前 {DD_N1} 单","")')
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:O{b2}'


# ===================================================================== 超市卡余额
def build_ky(ws, r, mws):
    flags(mws[SKM], SKM, [('fb', lambda x: f'{mref(SKM, "rk", x)}>0')])
    top(ws, '超市卡余额', 'N', '① 每个客户到月末卖出的面值、兑换的、过期转收入的、还没兑换的余额（收入按兑换算时，就是资产负债表的预收卡款）；② 每一批卡（按录入本记到'
                             '最后的），C3 填看到哪天（空＝今天）算过期、快到期；③ 选的那一年每个月。', note_h=40)
    plain(ws, 3, 'B', '看到哪天：')
    inp(ws, 3, 'C', None, DATE_CN)
    helper(ws, 1, 'AA', f"=IF(ISNUMBER($C$3),INT($C$3),今天)", DATE)
    nm('卡看到哪天', f"'{KY}'!$AA$1")
    ws.column_dimensions['AA'].hidden = True
    widths(ws, {'A': 22, 'B': 16, 'C': 16, 'D': 14, 'E': 14, 'F': 16, 'G': 14, 'H': 13, 'I': 14, 'J': 9, 'K': 16, 'L': 13, 'M': 13, 'N': 13})
    section(ws, 4, '① 每个客户（到月末）')
    w = lambda k, i: f'INDEX(wl_{k},{i})'
    cols = [('A', '客户', lambda i: w('name', i), None, False),
            ('B', '卖出的面值', lambda i: w('kfE', i), MONEY, True),
            ('C', '已兑换', lambda i: w('krE', i), MONEY, True),
            ('D', '过期转收入', lambda i: w('kxE', i), MONEY, True),
            ('E', '未兑换余额', lambda i: w('kbE', i), MONEY, True),
            ('F', '兑换率', lambda i: div(f'{w("krE", i)}', f'{w("kfE", i)}'), RATE, False),
            ('G', '欠我们的卡款', lambda i: f'MAX(0,{w("h2E", i)})', MONEY, True)]
    a, b = table(ws, 5, cols, KY_N1, 'wl_ckk', 'P')
    ROWS['ky1'] = (a, b)
    x = b + 2
    section(ws, x, '② 每一批卡（录入本记到最后的）')
    S = lambda k, i: f'INDEX(skm_{k},{i})'
    bal = lambda i: f'({S("fu", i)}-{S("preu", i)}-{S("spec", i)}-{S("alloc", i)}-{S("xexp", i)})'
    stat = lambda i: (f'IF({bal(i)}<-0.005,"兑换超了",IF({bal(i)}<=0.005,"已兑完",IF(AND({S("expu", i)}>0,{S("expu", i)}<卡看到哪天),"过期还有余额",'
                      f'IF(AND({S("expu", i)}>0,{S("expu", i)}-卡看到哪天<=30),"30天内到期",IF({S("fu", i)}-{bal(i)}>0.005,"兑换中","未兑换")))))')
    cols2 = [('A', '客户', lambda i: f'INDEX(lb_dw,MAX(1,{S("rk", i)}))&""', None, False),
             ('B', '批次号', lambda i: _txt(r, SK, SKc, 'no', R0, SK1, i), None, False),
             ('C', '售卡日期', lambda i: S('du', i), DATE, False),
             ('D', '面值合计', lambda i: S('fu', i), MONEY, True),
             ('E', '售价合计', lambda i: S('pu', i), MONEY, True),
             ('F', '有效期至', lambda i: S('expu', i), DATE, False),
             ('G', '已兑换', lambda i: f'{S("preu", i)}+{S("spec", i)}+{S("alloc", i)}', MONEY, True),
             ('H', '过期转收入', lambda i: S('xexp', i), MONEY, True),
             ('I', '未兑换余额', lambda i: bal(i), MONEY, True),
             ('J', '兑换率', lambda i: div(f'{S("fu", i)}-{bal(i)}-{S("xexp", i)}', S('fu', i)), RATE, False),
             ('K', '状态', stat, None, False),
             ('L', '已收', lambda i: S('paid', i), MONEY, True),
             ('M', '未收', lambda i: S('unpaid', i), MONEY, True)]
    a2, b2 = table(ws, x + 1, cols2, N_SK, 'skm_cfb', 'Q')
    ROWS['ky2'] = (a2, b2)
    jump(ws, 4, 'D', f'→ 跳到 ② 每一批卡（第 {x} 行）', f"'{ws.title}'!A{x}")
    jump(ws, 4, 'H', f'→ 跳到 ③ 每个月（第 {b2 + 2} 行）', f"'{ws.title}'!A{b2 + 2}")
    cf_bad(ws, f'K{a2}:K{b2}', f'OR(K{a2}="过期还有余额",K{a2}="兑换超了")')
    cf_remind(ws, f'K{a2}:K{b2}', f'K{a2}="30天内到期"')
    x = b2 + 2
    section(ws, x, '③ 选的那一年每个月')
    x += 1
    head(ws, x, 'A', '项目')
    mon_hdr(ws, x, 2)
    head(ws, x, 'N', '本年')
    x += 1
    rows = {}
    m = lambda i: ym(i)
    lines = [('sold', '卖出的面值', lambda i: f'IF(AND({m(i)}>=1,{m(i)}<={N_MON}),SUMIF(skm_mi,{m(i)},skm_fu),0)'),
             ('red', '兑换的面值', lambda i: f'IF(AND({m(i)}>=1,{m(i)}<={N_MON}),SUMIF(dhm_mi,{m(i)},dhm_amtu),0)'),
             ('exp', '过期转收入', lambda i: f'IF(AND({m(i)}>=1,{m(i)}<={N_MON}),SUMIF(tzm_ak,{TT["超市卡过期转收入"] * 10 + 2}*1000+{m(i)},tzm_amtu),0)'),
             ('bal', '月末未兑换余额', lambda i: f'IF({m(i)}<1,开账卡余额,开账卡余额+SUMIFS(ydd_kbal,ydd_m,"<="&MIN({N_MON},{m(i)})))')]
    for k, label, fn in lines:
        rows[k] = x
        plain(ws, x, 'A', label)
        for i in range(1, 13):
            auto(ws, x, CL(1 + i), f'={fn(i)}', MONEY)
        if k == 'bal':
            total(ws, x, 'N', f'=INDEX(B{x}:M{x},选月)', MONEY)
        else:
            total(ws, x, 'N', f'=SUMPRODUCT((COLUMN(B{x}:M{x})-1<=选月)*B{x}:M{x})', MONEY)
        x += 1
    ROWS['ky3'] = rows
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:N{x}'


# ===================================================================== 员工报销跟踪
def build_bx(ws, r, mws):
    flags(mws[CGM], CGM, [('fun', lambda x: f'AND({mref(CGM, "ek", x)}>0,{mref(CGM, "unre", x)}>0.005)')])
    top(ws, '员工报销跟踪', 'L', '员工在电商平台先买后用垫的采购款：① 每个员工垫付、已报销、还没报销的，过了还款日还没报的（C3 填看到哪天，空＝今天）；② 还没报销的每一笔；'
                               '③ 选一个员工（③ 下面的 C 格，空＝①的第一个）看他的明细（垫付、报销按日期，余额＝还欠他的）。按录入本记到最后的算，月末还欠他的跟资产负债表一样。', note_h=40)
    plain(ws, 3, 'B', '看到哪天：')
    inp(ws, 3, 'C', None, DATE_CN)
    helper(ws, 1, 'AA', f"=IF(ISNUMBER($C$3),INT($C$3),今天)", DATE)
    nm('报销看到哪天', f"'{BX}'!$AA$1")
    ws.column_dimensions['AA'].hidden = True
    widths(ws, {'A': 12, 'B': 14, 'C': 26, 'D': 16, 'E': 16, 'F': 13, 'G': 13, 'H': 16, 'I': 13, 'J': 13, 'K': 16, 'L': 14})
    section(ws, 4, '① 每个员工')
    y = lambda k, i: f'INDEX(yg_{k},{i})'
    cols = [('A', '员工', lambda i: y('name', i), None, False),
            ('B', '垫付合计', lambda i: y('adv', i), MONEY, True),
            ('C', '已报销', lambda i: y('reimb', i), MONEY, True),
            ('D', '还没报销', lambda i: y('unre', i), MONEY, True),
            ('E', '其中过了还款日', lambda i: y('late', i), MONEY, True),
            ('F', '没报的笔数', lambda i: y('nun', i), INT, True),
            ('G', '最早的还款日', lambda i: f'IF({y("first", i)}=0,"",{y("first", i)})', DATE, False),
            ('H', '月末还欠他', lambda i: f'{y("E1E", i)}+{y("E2E", i)}', MONEY, True),
            ('I', '借支、备用金', lambda i: y('oE', i), MONEY, True)]
    a, b = table(ws, 5, cols, N_YG, 'yg_cb', 'N')
    ROWS['bx1'] = (a, b)
    cf_bad(ws, f'E{a}:E{b}', f'N(E{a})>0.005')
    x = b + 2
    section(ws, x, '② 还没报销的每一笔')
    C_ = lambda k, i: f'INDEX(cgm_{k},{i})'
    late = lambda i: f'IF(AND({C_("dueu", i)}>0,{C_("dueu", i)}<报销看到哪天),报销看到哪天-{C_("dueu", i)},0)'
    cols2 = [('A', '员工', lambda i: f'INDEX(lb_yg,MAX(1,{C_("ek", i)}))&""', None, False),
             ('B', '采购日期', lambda i: C_('du', i), DATE, False),
             ('C', '电商平台', lambda i: _txt(r, CG, CGc, 'plat', R0, CG1, i), None, False),
             ('D', '平台订单号', lambda i: _txt(r, CG, CGc, 'pno', R0, CG1, i), None, False),
             ('E', '商品', lambda i: _txt(r, CG, CGc, 'item', R0, CG1, i), None, False),
             ('F', '金额', lambda i: C_('amtu', i), MONEY, True),
             ('G', '已报销', lambda i: C_('reimb', i), MONEY, True),
             ('H', '还没报销', lambda i: C_('unre', i), MONEY, True),
             ('I', '还款日', lambda i: f'IF({C_("dueu", i)}=0,"",{C_("dueu", i)})', DATE, False),
             ('J', '过了几天', late, INT, False),
             ('K', '对应订单号', lambda i: _txt(r, CG, CGc, 'ord', R0, CG1, i), None, False)]
    a2, b2 = table(ws, x + 1, cols2, BX_N2, 'cgm_cfun', 'O')
    ROWS['bx2'] = (a2, b2)
    jump(ws, 4, 'D', f'→ 跳到 ② 还没报销的每一笔（第 {x} 行）', f"'{ws.title}'!A{x}")
    jump(ws, 4, 'H', f'→ 跳到 ③ 一个员工的明细（第 {b2 + 2} 行）', f"'{ws.title}'!A{b2 + 2}")
    cf_bad(ws, f'J{a2}:J{b2}', f'N(J{a2})>0')
    x = b2 + 2
    section(ws, x, '③ 一个员工的明细')
    x += 1
    plain(ws, x, 'B', '员工：')
    inp(ws, x, 'C', None)
    ws.cell(x, 4, '（空＝①的第一个）').font = F_NOTE
    ROWS['bx3_sel'] = x
    helper(ws, 2, 'AA', f"=IF(TRIM($C${x}&\"\")=\"\",IFERROR(MATCH(1,yg_cb,0),0),IFERROR(MATCH(TRIM($C${x}&\"\"),lb_yg,0),0))", INT)
    nm('明细员工序', f"'{BX}'!$AA$2")
    helper(ws, 3, 'AA', '=1', INT)
    nm('员工起键', f"'{BX}'!$AA$3")
    helper(ws, 4, 'AA', '=9E+15', INT)
    nm('员工止键', f"'{BX}'!$AA$4")
    dv_list(ws, '=lb_yg', f'C{x}')
    x += 1
    for col_, h in zip('ABCDEF', ('日期', '类型', '摘要／商品', '垫付', '报销', '还欠他')):
        head(ws, x, col_, h)
    x += 1
    plain(ws, x, 'A', '开账时')
    total(ws, x, 'F', f'=IF(明细员工序=0,0,SUMIFS(qcm_ev,qcm_ek,">="&明细员工序*10000,qcm_ek,"<"&(明细员工序+1)*10000))', MONEY)
    x0 = x
    ROWS['bx3'] = (x0 + 1, x0 + LB.DZ_N)
    for k in range(1, LB.DZ_N + 1):
        xx = x0 + k
        key, src, row, ev = (f'INDEX(dze_{n},{k})' for n in ('key', 'src', 'row', 'ev'))
        auto(ws, xx, 'A', f'=IF({key}=0,"",INT({key}/100000))', DATE)
        auto(ws, xx, 'B', f'=IF({key}=0,"",IF({src}=3,IF({ev}<0,"退回","垫付"),"报销"))', None)
        auto(ws, xx, 'C', (f'=IF({key}=0,"",IF({src}=3,INDEX({r.c(CG, CGc["item"], R0, CG1)},{row})&"",'
                           f'INDEX({r.c(ZJ, ZJc["memo"], R0, ZJ1)},{row})&""))'), None)
        auto(ws, xx, 'D', f'=IF({key}=0,"",IF({ev}>0,{ev},""))', MONEY)
        auto(ws, xx, 'E', f'=IF({key}=0,"",IF({ev}<0,-{ev},""))', MONEY)
        auto(ws, xx, 'F', f'=IF({key}=0,"",F{xx - 1}+{ev})', MONEY)
    lined(ws, f'A{x0 + 1}:F{x0 + LB.DZ_N}', f'$A{x0 + 1}<>""')
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:L{x0 + LB.DZ_N}'


# ===================================================================== 往来汇总
def build_wl(ws, r):
    top(ws, '往来汇总', 'M', '到月末：① 客户（两个版块的欠款，正＝他欠我们、负＝预收；账龄按最近的订单、售卡往回算，超过账期按往来单位的账期）；② 供应商（正＝我们欠他、'
                           '负＝预付；未收票＝要票的采购－已收的票）；③ 其他往来、借款。', note_h=40)
    widths(ws, {'A': 26, **{CL(c): 13 for c in range(2, 14)}})
    w = lambda k, i: f'INDEX(wl_{k},{i})'
    section(ws, 3, '① 客户')
    cols = [('A', '客户', lambda i: w('name', i), None, False),
            ('B', '="欠款·"&版块1', lambda i: w('h1E', i), MONEY, True),
            ('C', '="欠款·"&版块2', lambda i: w('h2E', i), MONEY, True),
            ('D', '合计', lambda i: f'{w("h1E", i)}+{w("h2E", i)}', MONEY, True),
            ('E', '本年应收（交付、售卡）', lambda i: w('ych', i), MONEY, True),
            ('F', '本年收款', lambda i: w('yrc', i), MONEY, True),
            ('G', '30天以内', lambda i: w('a30', i), MONEY, True),
            ('H', '31～60天', lambda i: w('a60', i), MONEY, True),
            ('I', '61～90天', lambda i: w('a90', i), MONEY, True),
            ('J', '90天以上', lambda i: w('a90p', i), MONEY, True),
            ('K', '超过账期', lambda i: w('over', i), MONEY, True),
            ('L', '超市卡未兑换', lambda i: w('kbE', i), MONEY, True)]
    a, b = table(ws, 4, cols, N_DW, 'wl_cc', 'O')
    ROWS['wl1'] = (a, b)
    cf_bad(ws, f'K{a}:K{b}', f'N(K{a})>0.005')
    x = b + 2
    section(ws, x, '② 供应商')
    cols2 = [('A', '供应商', lambda i: w('name', i), None, False),
             ('B', '="欠他·"&版块1', lambda i: f'-{w("h1E", i)}', MONEY, True),
             ('C', '="欠他·"&版块2', lambda i: f'-{w("h2E", i)}', MONEY, True),
             ('D', '合计', lambda i: f'-{w("h1E", i)}-{w("h2E", i)}', MONEY, True),
             ('E', '本年采购（含税点）', lambda i: w('ypu', i), MONEY, True),
             ('F', '本年付款', lambda i: w('ypy', i), MONEY, True),
             ('G', '要票的采购', lambda i: f'{w("ai1", i)}+{w("ai2", i)}', MONEY, True),
             ('H', '已收票', lambda i: f'{w("ji0", i)}+{w("ji1", i)}+{w("ji2", i)}', MONEY, True),
             ('I', '未收票', lambda i: f'{w("ai1", i)}+{w("ai2", i)}-{w("ji0", i)}-{w("ji1", i)}-{w("ji2", i)}', MONEY, True)]
    a2, b2 = table(ws, x + 1, cols2, N_DW, 'wl_cs', 'P')
    ROWS['wl2'] = (a2, b2)
    jump(ws, 3, 'D', f'→ 跳到 ② 供应商（第 {x} 行）', f"'{ws.title}'!A{x}")
    jump(ws, 3, 'H', f'→ 跳到 ③ 其他往来、借款（第 {b2 + 2} 行）', f"'{ws.title}'!A{b2 + 2}")
    x = b2 + 2
    section(ws, x, '③ 其他往来、借款')
    cols3 = [('A', '往来单位', lambda i: w('name', i), None, False),
             ('B', '其他往来（正＝他欠我们）', lambda i: w('oE', i), MONEY, True),
             ('C', '借款（我们借他的）', lambda i: w('lE', i), MONEY, True),
             ('D', '其他欠款（正＝他欠我们）', lambda i: f'IF({w("type", i)}={DT["其他"]},{w("h1E", i)}+{w("h2E", i)},0)', MONEY, True)]
    a3, b3 = table(ws, x + 1, cols3, N_DW, 'wl_co', 'Q')
    ROWS['wl3'] = (a3, b3)
    ws.freeze_panes = 'B4'
    landscape(ws)
    ws.print_area = f'A1:M{b3}'


# ===================================================================== 往来对账单
def build_dz(ws, r):
    top(ws, '往来对账单', 'H', 'B3 选往来单位（空＝往来汇总的第一个客户），D3、F3 填起止日期（空＝首页那一年的 1 月 1 日到月末）。订单交付、售卡、采购（含税点）、调整、收付款按日期排，余额＝他欠我们'
                             '（负数＝我们欠他），两个版块合在一起。', note_h=34)
    widths(ws, {'A': 16, 'B': 22, 'C': 10, 'D': 16, 'E': 30, 'F': 17, 'G': 15, 'H': 16})
    plain(ws, 3, 'A', '往来单位：')
    inp(ws, 3, 'B', None)
    plain(ws, 3, 'C', '起：')
    inp(ws, 3, 'D', None, DATE_CN)
    plain(ws, 3, 'E', '止：')
    inp(ws, 3, 'F', None, DATE_CN)
    dv_list(ws, '=lb_dw', 'B3')
    items = [('对账单位序', "=IF(TRIM($B$3&\"\")=\"\",IFERROR(MATCH(1,wl_cc,0),IFERROR(MATCH(1,wl_cs,0),0)),IFERROR(MATCH(TRIM($B$3&\"\"),lb_dw,0),0))", INT),
             ('对账起', '=IF(ISNUMBER($D$3),INT($D$3),MAX(年初,开账日期))', DATE),
             ('对账止', '=IF(ISNUMBER($F$3),INT($F$3),月末)', DATE),
             ('对账起键', '=对账起*100000', INT),
             ('对账止键', '=(对账止+1)*100000', INT)]
    hidden_names(ws, items, 'Y', 'Z')
    auto(ws, 4, 'A', '=IF(对账单位序=0,"（选往来单位）",INDEX(lb_dw,对账单位序)&"  "&TEXT(对账起,"yyyy-mm-dd")&" ～ "&TEXT(对账止,"yyyy-mm-dd"))', None)
    ws.merge_cells('A4:H4')
    for col_, h in zip('ABCDEFGH', ('日期', '类型', '版块', '单号', '摘要', '增加（他欠我们）', '减少', '余额')):
        head(ws, 5, col_, h)
    plain(ws, 6, 'A', '期初')
    u = '对账单位序'
    before = '+'.join(f'SUMIFS({p}_hv,{p}_hu,{u},{p}_sk,">0",{p}_sk,"<"&对账起键)' for p in ('lpm', 'skm', 'cgm', 'tzm', 'zjm'))
    total(ws, 6, 'H', f'=IF({u}=0,0,SUMIFS(qcm_hv,qcm_hk,">="&{u}*10000,qcm_hk,"<"&({u}+1)*10000)+{before})', MONEY)
    x0 = 6
    T = lambda sheet, cmap, key, r1_, i: f'INDEX({r.c(sheet, cmap[key], R0, r1_)},{i})&""'
    for k in range(1, LB.DZ_N + 1):
        x = x0 + k
        key, src, row, hv = (f'INDEX(dz_{n},{k})' for n in ('key', 'src', 'row', 'hv'))
        hk = f'CHOOSE({src},INDEX(lpm_hk,{row}),INDEX(skm_hk,{row}),INDEX(cgm_hk,{row}),INDEX(tzm_hk,{row}),INDEX(zjm_hk,{row}))'
        auto(ws, x, 'A', f'=IF({key}=0,"",INT({key}/100000))', DATE)
        auto(ws, x, 'B', f'=IF({key}=0,"",CHOOSE({src},"订单交付","售卡","采购","调整","收付款"))', None)
        auto(ws, x, 'C', f'=IF({key}=0,"",INDEX(版块清单报,MOD(INT({hk}/1000),10))&"")', None)
        auto(ws, x, 'D', (f'=IF({key}=0,"",CHOOSE({src},{T(LP, LPc, "no", LP1, row)},{T(SK, SKc, "no", SK1, row)},{T(CG, CGc, "pno", CG1, row)},'
                          f'{T(TZ, TZc, "no", TZ1, row)},{T(ZJ, ZJc, "no", ZJ1, row)}))'), None)
        auto(ws, x, 'E', (f'=IF({key}=0,"",CHOOSE({src},{T(LP, LPc, "item", LP1, row)},"面值"&TEXT(INDEX(skm_fu,{row}),"#,##0"),'
                          f'{T(CG, CGc, "item", CG1, row)},{T(TZ, TZc, "type", TZ1, row)},{T(ZJ, ZJc, "memo", ZJ1, row)}))'), None)
        auto(ws, x, 'F', f'=IF({key}=0,"",IF({hv}>0,{hv},""))', MONEY)
        auto(ws, x, 'G', f'=IF({key}=0,"",IF({hv}<0,-{hv},""))', MONEY)
        auto(ws, x, 'H', f'=IF({key}=0,"",H{x - 1}+{hv})', MONEY)
    x1 = x0 + LB.DZ_N
    lined(ws, f'A{x0 + 1}:H{x1}', f'$A{x0 + 1}<>""')
    ROWS['dz'] = (x0, x1)
    s = x1 + 1
    plain(ws, s, 'A', '本期合计')
    total(ws, s, 'F', f'=SUM(F{x0 + 1}:F{x1})', MONEY)
    total(ws, s, 'G', f'=SUM(G{x0 + 1}:G{x1})', MONEY)
    total(ws, s, 'H', f'=H{x0}+F{s}-G{s}', MONEY)
    plain(ws, s + 1, 'A', '期末余额大写')
    auto(ws, s + 1, 'B', f'={cn_upper(f"H{s}")}', None)
    ws.merge_cells(f'B{s + 1}:H{s + 1}')
    plain(ws, s + 3, 'A', '对方确认（签章）：')
    plain(ws, s + 3, 'E', '我方（签章）：')
    ROWS['dz_sum'] = s
    warn_cell(ws, 3, 'H', f'=IF(INDEX(dz_key,{LB.DZ_N})>0,"只列前 {LB.DZ_N} 笔","")')
    ws.freeze_panes = 'A6'
    landscape(ws, portrait=True)
    ws.print_area = f'A1:H{s + 3}'
