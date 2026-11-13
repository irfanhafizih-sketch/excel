"""A100 report book, the hidden 底稿 behind the 2026-11-13 reports:
列表底稿: accounts (balances at 起前 / 止日 / 年初前), 收支类别 (往来款 balances), 人员 (维保提成), the party list of 合同对账单 and the
承兑汇票 numbers;  损益底稿: every 利润表 line × 本期 / 本年 / 1～12 月 / 累计 (to 止日, to 年初前) / 本期没挂合同的;
项目底稿: one row per 销售安装 project (slot of its first contract) and per 维保合同, lined up with 合同底稿 (row s = slot s)."""
from rbase100 import *
from ledger100 import HDc

# ---------------------------------------------------------------- 列表底稿
LA_COLS = [('j', '序'), ('name', '账户'), ('typ', '类型码'), ('tname', '类型'), ('co', '所属'), ('open', '期初'), ('b', '起前余额'),
           ('e', '止日余额'), ('y', '年初余额'), ('inc', '本期收'), ('out', '本期付'), ('act', '有'), ('k', '累计'), ('lst', '清单')]
LK_COLS = [('j', '序'), ('name', '类别'), ('ct', '类型码'), ('ic', '报表项目码'), ('item', '报表项目'), ('b0', '期初(带方向)'), ('b', '起前'),
           ('e', '止日'), ('y', '年初'), ('inc', '本期转入'), ('out', '本期转出'), ('act', '列'), ('k', '累计'), ('lst', '清单')]
LR_COLS = [('j', '序'), ('name', '姓名'), ('amt', '本期收费'), ('cost', '本期采购金额'), ('tax', '本期减税费'), ('profit', '本期利润'),
           ('tc', '本期提成'), ('paidp', '本期已付提成'), ('acc', '累计提成'), ('paid', '累计已付'), ('un', '未付提成'), ('act', '列'),
           ('k', '累计'), ('lst', '清单')]
LP_COLS = [('x', '序'), ('name', '单位'), ('side', '方'), ('pi', '单位序'), ('act', '有'), ('k', '累计'), ('lst', '清单')]
N_BILL = 30 if SMALL else 200
LB_COLS = [('k', '票序'), ('row', '台帐位置'), ('date', '收到日期'), ('act', '列'), ('cum', '累计')]
LAc = cols_of(LA_COLS, 1)
LKc = cols_of(LK_COLS, 1 + len(LA_COLS) + 1)
LRc = cols_of(LR_COLS, CI(LKc['lst']) + 2)
LPc = cols_of(LP_COLS, CI(LRc['lst']) + 2)
LBc = cols_of(LB_COLS, CI(LPc['lst']) + 2)
N_LP = N_KH + N_GY


def build_ld(ws, r):
    ws['A1'] = '列表底稿（隐藏）：账户、收支类别（往来款）、人员（提成）、合同对账单的单位清单、承兑汇票'
    z = r.zj
    pz = per(z('date_u'))
    for spec, C in ((LA_COLS, LAc), (LK_COLS, LKc), (LR_COLS, LRc), (LP_COLS, LPc), (LB_COLS, LBc)):
        for k, h in spec:
            head(ws, 5, C[k], h, helper=True)
    # accounts
    C = LAc
    for j in range(1, N_ACC + 1):
        rr = D0 + j - 1
        c = lambda k: f'{C[k]}{rr}'
        bal = lambda x: (f'ROUND({c("open")}+SUMIFS({z("net")},{z("acct_i")},{j},{z("date_u")},"<="&{x})'
                         f'-SUMIFS({z("net")},{z("peer_i")},{j},{z("date_u")},"<="&{x}),2)')
        f = {'j': j, 'name': f'=TRIM(INDEX({r.acc("name")},{j})&"")', 'typ': f'=N(INDEX({r.acc_h("acc_type")},{j}))',
             'tname': f'=TRIM(INDEX({r.acc("type")},{j})&"")', 'co': f'=TRIM(INDEX({r.acc("co")},{j})&"")',
             'open': f'=N(INDEX({r.acc("open")},{j}))', 'b': f'={bal("起前")}', 'e': f'={bal("止日")}', 'y': f'={bal("年初前")}',
             'inc': (f'=SUMIFS({z("net")},{z("acct_i")},{j},{z("net")},">0",{pz})-SUMIFS({z("net")},{z("peer_i")},{j},{z("net")},"<0",{pz})'),
             'out': (f'=-SUMIFS({z("net")},{z("acct_i")},{j},{z("net")},"<0",{pz})+SUMIFS({z("net")},{z("peer_i")},{j},{z("net")},">0",{pz})'),
             'act': f'=IF({c("name")}<>"",1,0)',
             'k': f'={"0" if j == 1 else C["k"] + str(rr - 1)}+{c("act")}'}
        f['lst'] = f'=IFERROR(INDEX(${C["name"]}${D0}:${C["name"]}${D0 + N_ACC - 1},MATCH({j},${C["k"]}${D0}:${C["k"]}${D0 + N_ACC - 1},0)),"")'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in ('name', 'tname', 'co', 'lst') else INT if k in ('j', 'typ', 'act', 'k') else MONEY)
    for k, _ in LA_COLS:
        nm(f'la_{k}', loc(ws.title, C[k], D0, D0 + N_ACC - 1))
    nm('L_账户本', f"OFFSET('{ws.title}'!${C['lst']}${D0},0,0,MAX(1,MAX(la_k)),1)")
    # 收支类别 (往来款)
    C = LKc
    for j in range(1, N_CAT + 1):
        rr = D0 + j - 1
        c = lambda k: f'{C[k]}{rr}'
        wl = lambda x: f'ROUND({c("b0")}+SUMIFS({z("wl")},{z("cat_i")},{j},{z("date_u")},"<="&{x}),2)'
        f = {'j': j, 'name': f'=TRIM(INDEX({r.cat("name")},{j})&"")', 'ct': f'=N(INDEX({r.cat_h("cat_type")},{j}))',
             'ic': f'=N(INDEX({r.cat_h("cat_item")},{j}))', 'item': f'=TRIM(INDEX({r.cat("item")},{j})&"")',
             'b0': f'=IF({c("ct")}=6,N(INDEX({r.cat_h("cat_sign")},{j}))*N(INDEX({r.cat("open")},{j})),0)',
             'b': f'={wl("起前")}', 'e': f'={wl("止日")}', 'y': f'={wl("年初前")}',
             'inc': f'=SUMIFS({z("net")},{z("cat_i")},{j},{z("ct")},6,{z("peer_i")},0,{z("net")},">0",{pz})',
             'out': f'=-SUMIFS({z("net")},{z("cat_i")},{j},{z("ct")},6,{z("peer_i")},0,{z("net")},"<0",{pz})',
             'act': (f'=IF(AND({c("ct")}=6,OR(ABS({c("b")})>0.005,ABS({c("e")})>0.005,ABS({c("inc")})>0.005,ABS({c("out")})>0.005)),1,0)'),
             'k': f'={"0" if j == 1 else C["k"] + str(rr - 1)}+{c("act")}'}
        f['lst'] = f'=IFERROR(INDEX(${C["name"]}${D0}:${C["name"]}${D0 + N_CAT - 1},MATCH({j},${C["k"]}${D0}:${C["k"]}${D0 + N_CAT - 1},0)),"")'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in ('name', 'item', 'lst') else INT if k in ('j', 'ct', 'ic', 'act', 'k') else MONEY)
    for k, _ in LK_COLS:
        nm(f'lk_{k}', loc(ws.title, C[k], D0, D0 + N_CAT - 1))
    nm('L_往来类别', f"OFFSET('{ws.title}'!${C['lst']}${D0},0,0,MAX(1,MAX(lk_k)),1)")
    # 人员 (维保提成)
    C = LRc
    s_ = r.sf
    ps = per(s_('date_u'))
    for j in range(1, N_RY + 1):
        rr = D0 + j - 1
        c = lambda k: f'{C[k]}{rr}'
        sl = lambda col_: f'SUMIFS({s_(col_)},{s_("wr_i")},{j},{s_("ok")},1,{ps})'
        f = {'j': j, 'name': f'=TRIM(INDEX({r.ry("name")},{j})&"")', 'amt': f'={sl("amt_u")}', 'cost': f'={sl("cost")}',
             'tax': f'={sl("tax")}', 'profit': f'={sl("profit")}', 'tc': f'={sl("tc_u")}',
             'paidp': f'=SUMIFS({z("tp")},{z("hand_i")},{j},{pz})',
             'acc': f'=SUMIFS({s_("tc_u")},{s_("wr_i")},{j},{s_("date_u")},"<="&止日)',
             'paid': f'=SUMIFS({z("tp")},{z("hand_i")},{j},{z("date_u")},"<="&止日)',
             'un': f'=ROUND({c("acc")}-{c("paid")},2)',
             'act': (f'=IF(AND({c("name")}<>"",OR(ABS({c("amt")})>0.005,ABS({c("tc")})>0.005,ABS({c("paidp")})>0.005,'
                     f'ABS({c("un")})>0.005)),1,0)'),
             'k': f'={"0" if j == 1 else C["k"] + str(rr - 1)}+{c("act")}'}
        f['lst'] = f'=IFERROR(INDEX(${C["name"]}${D0}:${C["name"]}${D0 + N_RY - 1},MATCH({j},${C["k"]}${D0}:${C["k"]}${D0 + N_RY - 1},0)),"")'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in ('name', 'lst') else INT if k in ('j', 'act', 'k') else MONEY)
    for k, _ in LR_COLS:
        nm(f'lr_{k}', loc(ws.title, C[k], D0, D0 + N_RY - 1))
    # all the 人员 names (for the dropdown of 维保人提成: anyone, not only the ones with 提成)
    helper(ws, 3, C['name'], '人员清单')
    nm('L_人员本', f"OFFSET('{ws.title}'!${C['name']}${D0},0,0,MAX(1,COUNTIF('{ws.title}'!${C['name']}${D0}:${C['name']}${D0 + N_RY - 1},\"?*\")),1)")
    # parties of 合同对账单: customers, then suppliers
    C = LPc
    for x in range(1, N_LP + 1):
        rr = D0 + x - 1
        c = lambda k: f'{C[k]}{rr}'
        kh = x <= N_KH
        i = x if kh else x - N_KH
        f = {'x': x, 'name': f'=TRIM(INDEX({r.kh("name") if kh else r.gy("name")},{i})&"")', 'side': 1 if kh else 2, 'pi': i,
             'act': f'=IF({c("name")}<>"",1,0)', 'k': f'={"0" if x == 1 else C["k"] + str(rr - 1)}+{c("act")}'}
        f['lst'] = f'=IFERROR(INDEX(${C["name"]}${D0}:${C["name"]}${D0 + N_LP - 1},MATCH({x},${C["k"]}${D0}:${C["k"]}${D0 + N_LP - 1},0)),"")'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in ('name', 'lst') else INT)
    for k, _ in LP_COLS:
        nm(f'lp_{k}', loc(ws.title, C[k], D0, D0 + N_LP - 1))
    nm('L_对账单位', f"OFFSET('{ws.title}'!${C['lst']}${D0},0,0,MAX(1,MAX(lp_k)),1)")
    # 承兑汇票: one row per bill number (票序 on 资金台帐)
    C = LBc
    for k_ in range(1, N_BILL + 1):
        rr = D0 + k_ - 1
        c = lambda k: f'{C[k]}{rr}'
        f = {'k': k_, 'row': f'=IFERROR(MATCH({k_},{z("bno")},0),0)',
             'date': f'=IF({c("row")}=0,0,N(INDEX({z("date_u")},{c("row")})))',
             'act': f'=IF(AND({c("row")}>0,{c("date")}<=止日),1,0)',
             'cum': f'={"0" if k_ == 1 else C["cum"] + str(rr - 1)}+{c("act")}'}
        for k, v in f.items():
            helper(ws, rr, C[k], v, DATE if k == 'date' else INT)
    for k, _ in LB_COLS:
        nm(f'lb_{k}', loc(ws.title, C[k], D0, D0 + N_BILL - 1))


# ---------------------------------------------------------------- 损益底稿: 利润表 line × window
PD_COLS = ([('line', '行'), ('name', '项目'), ('p', '本期'), ('y', '本年'), ] + [(f'm{k}', f'{k}月') for k in range(1, 13)]
           + [('ce', '开账到止日'), ('cy', '开账到年初前'), ('p0', '本期没挂合同的')])
PDc = cols_of(PD_COLS)
# which entry-book sources can carry each line (the 合同底稿 rows carry 1, 2, 8, 9, 10, 13)
SRC_LINES = {'hd': {1, 2, 8, 9, 10, 13}, 'sf': {1, 3, 4}, 'pj': {8, 9, 10, 13}, 'tz': {1, 2, 3, 4, 5, 7, 8, 9, 10, 11, 13, 14, 19, 20},
             'zj': {6, 8, 9, 10, 13, 15, 16, 17, 18, 19, 20, 21}, 'pc': {8}}


def window(col_):
    """(lower, upper) bounds of a window column; the months after 止日's month are left empty"""
    if col_ == 'p':
        return '起前', '止日'
    if col_ == 'y':
        return '年初前', '止日'
    if col_ == 'ce':
        return '0', '止日'
    if col_ == 'cy':
        return '0', '年初前'
    if col_ == 'p0':
        return '起前', '止日'
    k = int(col_[1:])
    lo = '去年末' if k == 1 else MONTH_ENDS[k - 2]
    hi = '止日' if k == 12 else f'IF({k}<选月,{MONTH_ENDS[k - 1]},止日)'
    return lo, hi


def line_sum(r, L, col_):
    """the amount of 利润表 line L in window col_, from every source that can carry it"""
    lo, hi = window(col_)
    w = lambda rd: f'{rd},">"&{lo},{rd},"<="&{hi}'
    s0 = col_ == 'p0'
    hdcol = {'p': 'dp', 'p0': 'dp', 'y': 'dy', 'ce': 'rec_e', 'cy': 'rec_y'}.get(col_, f'dm{col_[1:]}' if col_.startswith('m') else None)
    parts = []
    if L in SRC_LINES['hd']:
        parts.append(f'SUMIFS(hd_{hdcol},hd_lc,{L}{",hd_slot,0" if s0 else ""})')
    if L in SRC_LINES['sf']:
        parts.append(f'SUMIFS({r.sf("amt_u")},{r.sf("lc")},{L},{w(r.sf("rd"))}{"," + r.sf("slot") + ",0" if s0 else ""})')
    if L in SRC_LINES['pj']:
        parts.append(f'SUMIFS({r.pj("amt_u")},{r.pj("lc")},{L},{w(r.pj("rd"))}{"," + r.pj("slot") + ",0" if s0 else ""})')
    if L in SRC_LINES['tz']:
        parts.append(f'SUMIFS({r.tz("pa")},{r.tz("lc")},{L},{w(r.tz("rd"))}{"," + r.tz("slot") + ",0" if s0 else ""})')
    if L in SRC_LINES['zj']:
        parts.append(f'SUMIFS({r.zj("pa")},{r.zj("lc")},{L},{w(r.zj("rd"))}{"," + r.zj("slot") + ",0" if s0 else ""})')
    if L in SRC_LINES['pc']:
        parts.append(f'SUMIFS({r.xa("pcu")},{r.xa("p_lc")},{L},{w(r.xa("p_rd"))}{"," + r.xa("p_slot") + ",0" if s0 else ""})')
    if L == 5:
        parts.append(f'SUMIFS({r.jy("rec_u")},{r.jy("ok")},1,{w(r.jy("date_u"))}{"," + r.jy("slot") + ",0" if s0 else ""})')
    if L == 11:
        parts.append(f'SUMIFS({r.jy("pay_u")},{r.jy("ok")},1,{w(r.jy("date_u"))}{"," + r.jy("slot") + ",0" if s0 else ""})')
    if L == 12:
        parts.append(f'SUMIFS({r.sf("tc_u")},{r.sf("ok")},1,{w(r.sf("date_u"))}{"," + r.sf("slot") + ",0" if s0 else ""})')
    body = '+'.join(parts) if parts else '0'
    f = f'ROUND({body},2)'
    if col_.startswith('m') and col_ != 'm12':
        return f'=IF({col_[1:]}>选月,"",{f})'
    if col_ == 'm12':
        return f'=IF(12>选月,"",{f})'
    return '=' + f


def build_pl_base(ws, r):
    C = PDc
    ws['A1'] = '损益底稿（隐藏）：利润表每一行 × 本期、本年、1～12 月（截止日那一年；截止日以后的月份空着）、开账到止日、开账到年初前'
    for k, h in PD_COLS:
        head(ws, 5, C[k], h, helper=True)
    for L, name in PL:
        rr = D0 + L - 1
        helper(ws, rr, C['line'], L, INT)
        helper(ws, rr, C['name'], name)
        for k, _ in PD_COLS[2:]:
            if k == 'p0' and L > 14:
                helper(ws, rr, C[k], 0, MONEY)
                continue
            helper(ws, rr, C[k], line_sum(r, L, k), MONEY)
    for k, _ in PD_COLS:
        nm(f'pd_{k}', loc(ws.title, C[k], D0, D0 + len(PL) - 1))
    ROWS['pd'] = dict(r0=D0, cols={k: C[k] for k, _ in PD_COLS})


# ---------------------------------------------------------------- 项目底稿: per 销售安装 project / 维保合同
XD_COLS = [('s', '槽'), ('typ', '类'), ('on', '有'), ('name', '名称'), ('party', '客户'), ('nct', '合同数'), ('xtypes', '合同类型'),
           ('total', '合同额'), ('pc', '确认日'), ('stat', '状态'), ('wr', '维保人'), ('units', '台数'), ('sdate', '签订'),
           ('rev_p', '本期收入'), ('cost_p', '本期成本'), ('exp_p', '本期期间费用'), ('rev_c', '累计收入'), ('cost_c', '累计成本'),
           ('exp_c', '累计期间费用'), ('gp_p', '本期毛利'), ('gp_c', '累计毛利'), ('gm', '毛利率'), ('net_p', '本期项目利润'),
           ('net_c', '累计项目利润'), ('wip', '在建成本'), ('adv', '预收'), ('est', '预计毛利'), ('got', '已收'), ('due', '未收'),
           ('paid', '已付'), ('upaid', '未付'), ('act', '列'), ('k', '累计'), ('lst', '清单')]
XDc = cols_of(XD_COLS)
XD_TEXT = {'name', 'party', 'xtypes', 'stat', 'wr', 'lst'}


def build_xd(ws, r):
    C = XDc
    H = HDc
    ws['A1'] = (f'项目底稿（隐藏）：第 1～{N_XA} 行＝销售安装项目（项目第一个合同的位置），第 {N_XA + 1}～{N_PRJ} 行＝维保合同；'
                '跟合同底稿同一行')
    for k, h in XD_COLS:
        head(ws, 5, C[k], h, helper=True)
    hd = lambda k, rr: f"'{HD}'!{H[k]}{rr}"
    for s in range(1, N_PRJ + 1):
        rr = D0 + s - 1
        sales = s <= N_XA
        c = lambda k: f'{C[k]}{rr}'
        on = c('on')
        g = lambda body: f'=IF({on}=0,0,{body})'
        wp = lambda rd: f'{rd},">"&起前,{rd},"<="&止日'
        wc = lambda rd: f'{rd},">"&0,{rd},"<="&止日'

        def rev(w, hdcol):
            return (f'SUMIFS(hd_{hdcol},hd_slot,{s},hd_lc,"<=7")+SUMIFS({r.sf("amt_u")},{r.sf("slot")},{s},{w(r.sf("rd"))})'
                    f'+SUMIFS({r.tz("pa")},{r.tz("slot")},{s},{r.tz("lc")},"<=7",{w(r.tz("rd"))})'
                    f'+SUMIFS({r.zj("pa")},{r.zj("slot")},{s},{r.zj("lc")},"<=7",{w(r.zj("rd"))})'
                    + (f'+SUMIFS({r.jy("rec_u")},{r.jy("slot")},{s},{r.jy("ok")},1,{w(r.jy("date_u"))})' if not sales else ''))

        def cost(w, hdcol):
            return (f'SUMIFS(hd_{hdcol},hd_slot,{s},hd_lc,">=8")+SUMIFS({r.pj("amt_u")},{r.pj("slot")},{s},{w(r.pj("rd"))})'
                    f'+SUMIFS({r.tz("pa")},{r.tz("slot")},{s},{r.tz("lc")},">=8",{r.tz("lc")},"<=14",{w(r.tz("rd"))})'
                    f'+SUMIFS({r.zj("pa")},{r.zj("slot")},{s},{r.zj("lc")},">=8",{r.zj("lc")},"<=14",{w(r.zj("rd"))})'
                    f'+SUMIFS({r.sf("tc_u")},{r.sf("slot")},{s},{r.sf("ok")},1,{w(r.sf("date_u"))})'
                    + (f'+SUMIFS({r.xa("pcu")},{r.xa("p_slot")},{s},{w(r.xa("p_rd"))})' if sales else
                       f'+SUMIFS({r.jy("pay_u")},{r.jy("slot")},{s},{r.jy("ok")},1,{w(r.jy("date_u"))})'))

        def exp(w):
            return (f'SUMIFS({r.zj("pa")},{r.zj("slot")},{s},{r.zj("lc")},">=15",{r.zj("lc")},"<>19",{w(r.zj("rd"))})'
                    f'-SUMIFS({r.zj("pa")},{r.zj("slot")},{s},{r.zj("lc")},19,{w(r.zj("rd"))})')
        dfr_left = lambda amt, slot, dfr, date, rd, okc: (f'SUMIFS({amt},{slot},{s},{dfr},1,{okc},1,{date},"<="&止日)'
                                                         f'-SUMIFS({amt},{slot},{s},{dfr},1,{okc},1,{rd},">0",{rd},"<="&止日)')
        f = {'s': s, 'typ': 1 if sales else 2,
             'on': f'=N({hd("phead" if sales else "ok", rr)})',
             'party': f'=IF({on}=0,"",{hd("party", rr)}&"")',
             'rev_p': g(f'ROUND({rev(wp, "dp")},2)'), 'cost_p': g(f'ROUND({cost(wp, "dp")},2)'), 'exp_p': g(f'ROUND({exp(wp)},2)'),
             'rev_c': g(f'ROUND({rev(wc, "rec_e")},2)'), 'cost_c': g(f'ROUND({cost(wc, "rec_e")},2)'), 'exp_c': g(f'ROUND({exp(wc)},2)'),
             'gp_p': f'=ROUND({c("rev_p")}-{c("cost_p")},2)', 'gp_c': f'=ROUND({c("rev_c")}-{c("cost_c")},2)',
             'gm': f'=IF(ABS({c("rev_c")})<0.005,"",{c("gp_c")}/{c("rev_c")})',
             'net_p': f'=ROUND({c("gp_p")}-{c("exp_p")},2)', 'net_c': f'=ROUND({c("gp_c")}-{c("exp_c")},2)'}
        if sales:
            cnt_t = lambda t: f'COUNTIFS(hd_slot,{s},hd_typ,1,hd_xtype,"{t}")'
            f.update({
                'name': f'=IF({on}=0,"",IF(TRIM({hd("proj", rr)}&"")<>"",TRIM({hd("proj", rr)}&""),{hd("no", rr)}&""))',
                'nct': g(f'COUNTIFS(hd_slot,{s},hd_typ,1)'),
                'xtypes': f'=IF({on}=0,"",MID(IF({cnt_t("设备＋安装")}>0,"、设备＋安装","")&IF({cnt_t("设备")}>0,"、设备","")&IF({cnt_t("安装")}>0,"、安装",""),2,30))',
                'total': g(f'SUMIFS(hd_total,hd_slot,{s},hd_typ,1)'),
                'pc': f'=IF({on}=0,0,N({hd("pc", rr)}))',
                'stat': f'=IF({on}=0,"",IF(OR({c("pc")}=0,{c("pc")}>止日),"未验收","已验收"))',
                'wr': '', 'units': g(f'SUMIFS({r.xa("units")},{r.xa("pf")},{s},{r.xa("ok")},1)'),
                'sdate': g(f'_xlfn.MINIFS(hd_sdate,hd_slot,{s},hd_typ,1)'),
                'wip': g(f'ROUND(SUMIFS(hd_posE,hd_slot,{s},hd_typ,3)+'
                         f'{dfr_left(r.pj("amt_u"), r.pj("slot"), r.pj("dfr"), r.pj("date_u"), r.pj("rd"), r.pj("ok"))}+'
                         f'SUMIFS({r.tz("pa")},{r.tz("slot")},{s},{r.tz("dfr")},1,{r.tz("lc")},">=8",{r.tz("date_u")},"<="&止日)'
                         f'-SUMIFS({r.tz("pa")},{r.tz("slot")},{s},{r.tz("dfr")},1,{r.tz("lc")},">=8",{r.tz("rd")},">0",{r.tz("rd")},"<="&止日)+'
                         f'{dfr_left(r.zj("pa"), r.zj("slot"), r.zj("dfr"), r.zj("date_u"), r.zj("rd"), r.zj("ok"))}+'
                         f'SUMIFS({r.xa("pcu")},{r.xa("p_slot")},{s})-SUMIFS({r.xa("pcu")},{r.xa("p_slot")},{s},{r.xa("p_rd")},">0",'
                         f'{r.xa("p_rd")},"<="&止日),2)'),
                'adv': g(f'ROUND(SUMIFS(hd_posE,hd_slot,{s},hd_typ,1)+'
                         f'{dfr_left(r.sf("amt_u"), r.sf("slot"), r.sf("dfr"), r.sf("date_u"), r.sf("rd"), r.sf("ok"))}+'
                         f'SUMIFS({r.tz("pa")},{r.tz("slot")},{s},{r.tz("dfr")},1,{r.tz("lc")},"<=7",{r.tz("date_u")},"<="&止日)'
                         f'-SUMIFS({r.tz("pa")},{r.tz("slot")},{s},{r.tz("dfr")},1,{r.tz("lc")},"<=7",{r.tz("rd")},">0",{r.tz("rd")},"<="&止日),2)'),
                'est': g(f'ROUND({c("total")}+SUMIFS(hd_ext1,hd_slot,{s},hd_typ,1)-SUMIFS(hd_total,hd_slot,{s},hd_typ,3)'
                         f'-SUMIFS(hd_ext1,hd_slot,{s},hd_typ,3)'
                         f'-SUMIFS({r.pj("amt_u")},{r.pj("slot")},{s},{r.pj("lt")},0,{r.pj("ok")},1,{r.pj("date_u")},"<="&止日)'
                         f'-SUMIFS({r.zj("pa")},{r.zj("slot")},{s},{r.zj("lc")},8,{r.zj("date_u")},"<="&止日)'
                         f'-SUMIFS({r.xa("pcu")},{r.xa("p_slot")},{s}),2)'),
                'got': g(f'SUMIFS(hd_r1,hd_slot,{s},hd_typ,1)'),
                'due': g(f'SUMIFS(hd_bal1,hd_slot,{s},hd_typ,1)'),
                'paid': g(f'ROUND(SUMIFS(hd_r1,hd_slot,{s},hd_typ,3)+SUMIFS({r.zj("paid")},{r.zj("slot")},{s},{r.zj("islot")},0,'
                          f'{r.zj("date_u")},"<="&止日),2)'),
                'upaid': g(f'ROUND(SUMIFS(hd_bal1,hd_slot,{s},hd_typ,3)+SUMIFS({r.pj("amt_u")},{r.pj("slot")},{s},{r.pj("lt")},0,'
                           f'{r.pj("ok")},1,{r.pj("date_u")},"<="&止日)-SUMIFS({r.zj("paid")},{r.zj("slot")},{s},{r.zj("islot")},0,'
                           f'{r.zj("date_u")},"<="&止日),2)'),
                'act': f'=IF(AND({on}=1,COUNTIFS(hd_slot,{s},hd_typ,1,hd_sdate,"<="&止日)>0),1,0)',
            })
            f['k'] = f'={"0" if s == 1 else C["k"] + str(rr - 1)}+{c("act")}'
            f['lst'] = (f'=IFERROR(INDEX(${C["name"]}${D0}:${C["name"]}${D0 + N_XA - 1},MATCH({s},${C["k"]}${D0}:${C["k"]}${D0 + N_XA - 1},0)),"")')
        else:
            f.update({
                'name': f'=IF({on}=0,"",{hd("no", rr)}&"")', 'nct': g('1'), 'xtypes': '',
                'total': g(f'N({hd("total", rr)})'), 'pc': 0, 'stat': f'=IF({on}=0,"",{hd("state", rr)}&"")',
                'wr': f'=IF({on}=0,"",{hd("wr", rr)}&"")', 'units': g(f'N({hd("units", rr)})'), 'sdate': g(f'N({hd("sdate", rr)})'),
                'wip': 0, 'adv': 0, 'est': 0,
                'got': g(f'N({hd("r1", rr)})'), 'due': g(f'N({hd("bal1", rr)})'),
                'paid': g(f'ROUND(SUMIFS(hd_r1,hd_slot,{s},hd_typ,3)+SUMIFS({r.zj("paid")},{r.zj("slot")},{s},{r.zj("islot")},0,'
                          f'{r.zj("date_u")},"<="&止日),2)'),
                'upaid': g(f'ROUND(SUMIFS(hd_bal1,hd_slot,{s},hd_typ,3)+SUMIFS({r.pj("amt_u")},{r.pj("slot")},{s},{r.pj("lt")},0,'
                           f'{r.pj("ok")},1,{r.pj("date_u")},"<="&止日)+SUMIFS({r.jy("pay_u")},{r.jy("slot")},{s},{r.jy("date_u")},"<="&止日)'
                           f'-SUMIFS({r.zj("paid")},{r.zj("slot")},{s},{r.zj("islot")},0,{r.zj("date_u")},"<="&止日),2)'),
                'act': (f'=IF(AND({on}=1,{c("sdate")}<=止日,OR(N({hd("act_c", rr)})=1,ABS({c("rev_p")})>0.005,ABS({c("cost_p")})>0.005,'
                        f'ABS({c("exp_p")})>0.005)),1,0)'),
                'lst': '',
            })
            f['k'] = f'={"0" if s == N_XA + 1 else C["k"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            fm = None if k in XD_TEXT else INT if k in ('s', 'typ', 'on', 'nct', 'units', 'act', 'k') else DATE if k in ('pc', 'sdate') else \
                PCT if k == 'gm' else MONEY
            helper(ws, rr, C[k], v, fm)
    last = D0 + N_PRJ - 1
    for k, _ in XD_COLS:
        nm(f'xd_{k}', loc(ws.title, C[k], D0, last))
    nm('xd_k_s', loc(ws.title, C['k'], D0, D0 + N_XA - 1))
    nm('xd_k_w', loc(ws.title, C['k'], D0 + N_XA, last))
    nm('L_项目', f"OFFSET('{ws.title}'!${C['lst']}${D0},0,0,MAX(1,MAX(xd_k_s)),1)")
