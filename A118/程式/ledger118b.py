"""A118 report book, hidden sheets part 2: 维修单底稿 (one row per repair order: 产值、配件成本、收了多少、还欠多少、账龄), 月度底稿
(利润表每一行 × 开账起每个月), 往来底稿 (每个往来单位：应收应付 h、其他往来 o、未退管理费 m，账龄、清单), 账户底稿 (每个账户的余额、收支),
对账底稿 (客户对账单、供应商对账单要列的行)."""
from rbase118 import *
from ledger118 import M, local, colof, cum

T = CT
BIG = 9E15


def mref(prefix, k, i):
    """the cell of a mirror / 底稿 column in row i (the mirrors and the 底稿 that list one row per item share the row numbers)"""
    rng_ = M[(prefix, k)]
    sheet = rng_.split('!')[0]
    return f"{sheet}!${colof(prefix, k)}{i}"


# ===================================================================== 维修单底稿
def sheet_dd(ws):
    ws.sheet_state = 'hidden'
    n = N_ORD
    p = 'dd_'
    col = 1
    A = lambda k, i: f'{colof(p, k)}{i}'
    col = local(ws, p, 'xi', col, n, lambda i: f'=IFERROR(MATCH({i - 1},xs_ocum,0),0)', INT)
    x = lambda i: A('xi', i)
    g = lambda nm_, i, txt=False: f'IF({x(i)}=0,{chr(34) * 2 if txt else 0},INDEX({nm_},{x(i)}){"&" + chr(34) * 2 if txt else ""})'
    col = local(ws, p, 'du', col, n, lambda i: '=' + g('xs_date', i), DATE)
    col = local(ws, p, 'mi', col, n, lambda i: '=' + g('xs_mi', i), INT)
    col = local(ws, p, 'pu', col, n, lambda i: '=' + g('xs_pu', i), INT)
    col = local(ws, p, 'tc', col, n, lambda i: '=' + g('xs_tc', i), INT)
    col = local(ws, p, 'amt', col, n, lambda i: '=' + g('xs_otot', i), MONEY)
    col = local(ws, p, 'pk', col, n, lambda i: '=' + g('xs_pk', i, True), GEN)
    col = local(ws, p, 'dk', col, n, lambda i: '=' + g('xs_dk', i, True), GEN)
    col = local(ws, p, 'pkd', col, n, lambda i: f'=IF({x(i)}=0,"",{A("pk", i)}&"|"&{A("du", i)})', GEN)
    col = local(ws, p, 'owner', col, n, lambda i: '=' + g('xs_owner', i, True), GEN)
    col = local(ws, p, 'kind', col, n, lambda i: (f'=IF({x(i)}=0,0,IF(N(INDEX(dw_type_i,MAX(1,{A("pu", i)})))=3,1,'
                                                f'IF(N(INDEX(dw_type_i,MAX(1,{A("pu", i)})))=2,2,3)))'), INT)
    col = local(ws, p, 'cost', col, n, lambda i: f'=IF({x(i)}=0,0,SUMIFS(ll_cost,ll_oid,{i - 1}))', MONEY)
    col = local(ws, p, 'spec', col, n, lambda i: f'=IF({x(i)}=0,0,SUMIFS(zj_rcv,zj_oid,{i - 1},zj_du,"<="&月末日))', MONEY)
    col = local(ws, p, 'inper', col, n, lambda i: f'=IF(AND({x(i)}>0,{A("du", i)}<=月末日),1,0)', INT)
    col = local(ws, p, 'rem', col, n, lambda i: f'=IF({A("inper", i)}=1,MAX(0,{A("amt", i)}-{A("spec", i)}),0)', MONEY)
    col = local(ws, p, 'okey', col, n, lambda i: f'=IF({x(i)}=0,0,{A("du", i)}*100000+{i - 1})', '0')
    col = local(ws, p, 'before', col, n, lambda i: (f'=IF({A("rem", i)}>0,SUMIFS(dd_rem,dd_pu,{A("pu", i)},dd_okey,"<"&{A("okey", i)}),0)'),
                MONEY)
    col = local(ws, p, 'alloc', col, n, lambda i: (f'=IF({A("rem", i)}>0,MIN({A("rem", i)},MAX(0,N(INDEX(wl_pool,MAX(1,{A("pu", i)})))'
                                                 f'-{A("before", i)})),0)'), MONEY)
    col = local(ws, p, 'got', col, n, lambda i: f'=IF({A("inper", i)}=1,ROUND({A("spec", i)}+{A("alloc", i)},2),0)', MONEY)
    col = local(ws, p, 'due', col, n, lambda i: f'=IF({A("inper", i)}=1,ROUND({A("amt", i)}-{A("got", i)},2),0)', MONEY)
    col = local(ws, p, 'age', col, n, lambda i: f'=IF({A("inper", i)}=1,月末日-{A("du", i)},0)', INT)
    col = local(ws, p, 'wq', col, n, lambda i: f'=IF({x(i)}=0,"",IFERROR(INDEX(wb_emp,MATCH({A("dk", i)},wb_mdocf,0))&"",""))', GEN)
    for k, u, a, b in (('ks', '客_单位序', '客_起', '客_止'), ('gs', '供_单位序', '供_起', '供_止')):
        col = local(ws, p, k, col, n, lambda i, u=u, a=a, b=b: (f'=IF(AND({x(i)}>0,{A("pu", i)}={u},{A("du", i)}>={a},{A("du", i)}<={b}),'
                                                               f'{A("du", i)}*100000+{SK_OFF["xs"]}+{x(i)},0)'), '0')
    owe = lambda i: f'ABS({A("due", i)})>0.005'
    cum(ws, p, 'hkc', col, n, lambda i: (f'IF(AND({A("inper", i)}=1,OR(回_单位序=0,{A("pu", i)}=回_单位序),'
                                        f'IF(回_只看欠=1,{owe(i)},OR({owe(i)},{A("mi", i)}>=年起序))),1,0)'))


# ===================================================================== 月度底稿（开账起每个月一行）
MD_COLS = ['r1', 'r2', 'r3', 'r4', 'r5', 'sdisc', 'oth', 'parts', 'direct', 'adj', 'lab1', 'lab2', 'lab3', 'ex2', 'ex3', 'ex4', 'ex5', 'ex6',
           'nonop', 'pdisc', 'intr', 'rev', 'cost', 'gross', 'sell', 'admin', 'fin', 'tax', 'opp', 'np', 'cnt', 'cash']


def sheet_md(ws):
    ws.sheet_state = 'hidden'
    n = N_MON
    p = 'md_'
    col = 1
    A = lambda k, i: f'{colof(p, k)}{i}'
    m = lambda i: i - 1
    for t in range(1, 6):
        col = local(ws, p, f'r{t}', col, n, lambda i, t=t: f'=SUMIFS(xs_amt,xs_tc,{t},xs_mi,{m(i)})', MONEY)
    col = local(ws, p, 'sdisc', col, n, lambda i: f'=SUMIFS(zj_dsc,zj_eff,{T["收款"]},zj_mi,{m(i)})', MONEY)
    plsum = lambda k, i: f'(SUMIFS(zj_pl,zj_plc,{k},zj_mi,{m(i)})+SUMIFS(ys_hamt,ys_plc,{k},ys_mi,{m(i)}))'
    col = local(ws, p, 'oth', col, n, lambda i: '=' + plsum(1, i), MONEY)
    col = local(ws, p, 'parts', col, n, lambda i: f'=SUMIFS(ll_cost,ll_mi,{m(i)})', MONEY)
    col = local(ws, p, 'direct', col, n, lambda i: f'=SUMIFS(cg_amt,cg_mi,{m(i)},cg_mode_i,2)+SUMIFS(bl_cost,bl_mi,{m(i)},bl_kind_i,2)', MONEY)
    col = local(ws, p, 'adj', col, n, lambda i: f'=SUMIFS(bl_cost,bl_mi,{m(i)},bl_kind_i,">=3")', MONEY)
    for k in (1, 2, 3):
        col = local(ws, p, f'lab{k}', col, n, lambda i, k=k: f'=SUMIFS(gz_cost,gz_mi,{m(i)},gz_to_i,{k})', MONEY)
    for k in (2, 3, 4, 5, 6):
        col = local(ws, p, f'ex{k}', col, n, lambda i, k=k: '=-' + plsum(k, i), MONEY)
    col = local(ws, p, 'nonop', col, n, lambda i: '=' + plsum(7, i), MONEY)
    col = local(ws, p, 'pdisc', col, n, lambda i: f'=SUMIFS(zj_dsc,zj_eff,{T["付款"]},zj_mi,{m(i)})', MONEY)
    col = local(ws, p, 'intr', col, n, lambda i: f'=SUMIFS(zj_intr,zj_eff,{T["还贷款"]},zj_mi,{m(i)})', MONEY)
    col = local(ws, p, 'rev', col, n, lambda i: (f'=ROUND({A("r1", i)}+{A("r2", i)}+{A("r3", i)}+{A("r4", i)}+{A("r5", i)}-{A("sdisc", i)}'
                                               f'+{A("oth", i)},2)'), MONEY)
    col = local(ws, p, 'cost', col, n, lambda i: (f'=ROUND({A("parts", i)}+{A("direct", i)}+{A("adj", i)}+{A("lab1", i)}+{A("ex2", i)}'
                                                f'-{A("pdisc", i)},2)'), MONEY)
    col = local(ws, p, 'gross', col, n, lambda i: f'=ROUND({A("rev", i)}-{A("cost", i)},2)', MONEY)
    col = local(ws, p, 'sell', col, n, lambda i: f'=ROUND({A("ex3", i)}+{A("lab2", i)},2)', MONEY)
    col = local(ws, p, 'admin', col, n, lambda i: f'=ROUND({A("ex4", i)}+{A("lab3", i)},2)', MONEY)
    col = local(ws, p, 'fin', col, n, lambda i: f'=ROUND({A("ex5", i)}+{A("intr", i)},2)', MONEY)
    col = local(ws, p, 'tax', col, n, lambda i: f'=ROUND({A("ex6", i)},2)', MONEY)
    col = local(ws, p, 'opp', col, n, lambda i: (f'=ROUND({A("gross", i)}-{A("sell", i)}-{A("admin", i)}-{A("fin", i)}-{A("tax", i)},2)'),
                MONEY)
    col = local(ws, p, 'np', col, n, lambda i: f'=ROUND({A("opp", i)}+{A("nonop", i)},2)', MONEY)
    col = local(ws, p, 'cnt', col, n, lambda i: f'=COUNTIFS(dd_mi,{m(i)})', INT)
    local(ws, p, 'cash', col, n, lambda i: f'=SUMIFS(zj_net,zj_eff,{T["收款"]},zj_mi,{m(i)})', MONEY)
    nm('md_mi', loc(ws.title, CL(len(MD_COLS) + 2), 2, n + 1))
    for i in range(2, n + 2):
        ws.cell(i, len(MD_COLS) + 2, i - 1)


def md_sum(k, a, b):
    """sum of a 月度底稿 column over months a..b"""
    return f'SUMIFS(md_{k},md_mi,">="&{a},md_mi,"<="&{b})'


# ===================================================================== 往来底稿（每个往来单位一行）
def sheet_wl(ws):
    ws.sheet_state = 'hidden'
    n = N_DW
    p = 'wl_'
    col = 1
    A = lambda k, i: f'{colof(p, k)}{i}'
    d = lambda k, i: mref('dw_', k, i)
    K = lambda i: i - 1
    col = local(ws, p, 'h0', col, n, lambda i: f'=IF({d("ok", i)}=1,ROUND({d("ar0", i)}-{d("ap0", i)},2),0)', MONEY)
    col = local(ws, p, 'o0', col, n, lambda i: f'=IF({d("ok", i)}=1,{d("o0", i)},0)', MONEY)
    col = local(ws, p, 'm0', col, n, lambda i: f'=IF({d("ok", i)}=1,{d("m0", i)},0)', MONEY)

    def h_at(i, t):
        k = K(i)
        return (f'ROUND({A("h0", i)}+SUMIFS(xs_amt,xs_pu,{k},{upto("xs_mi", t)})+SUMIFS(ys_hamt,ys_p,{k},{upto("ys_mi", t)})'
                f'-SUMIFS(cg_amt,cg_p,{k},{upto("cg_mi", t)})-SUMIFS(bl_ap,bl_p,{k},{upto("bl_mi", t)})'
                f'-SUMIFS(zj_hn,zj_pu,{k},{upto("zj_mi", t)}),2)')
    for key, t in (('hE', '末序'), ('hY', '年初序'), ('hP', '上月末序')):
        col = local(ws, p, key, col, n, lambda i, t=t: f'=IF({d("ok", i)}<>1,0,{h_at(i, t)})', MONEY)
    for key, t in (('oE', '末序'), ('oY', '年初序')):
        col = local(ws, p, key, col, n, lambda i, t=t: f'=IF({d("ok", i)}<>1,0,ROUND({A("o0", i)}-SUMIFS(zj_on,zj_pu,{K(i)},{upto("zj_mi", t)}),2))',
                    MONEY)
    for key, t in (('mE', '末序'), ('mY', '年初序'), ('mP', '上月末序')):
        col = local(ws, p, key, col, n, lambda i, t=t: f'=IF({d("ok", i)}<>1,0,ROUND({A("m0", i)}+SUMIFS(zj_mn,zj_pu,{K(i)},{upto("zj_mi", t)}),2))',
                    MONEY)
    yr = lambda rg: between(rg, '年起序', '末序')
    mo = lambda rg: f'{rg},本月序'
    for key, crit in (('sm', mo), ('sy', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=SUMIFS(xs_amt,xs_pu,{K(i)},{crit("xs_mi")})', MONEY)
    for key, crit in (('ym', mo), ('yy', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=SUMIFS(ys_hamt,ys_p,{K(i)},{crit("ys_mi")})', MONEY)
    for key, crit in (('bm', mo), ('by', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: (f'=SUMIFS(cg_amt,cg_p,{K(i)},{crit("cg_mi")})'
                                                              f'+SUMIFS(bl_ap,bl_p,{K(i)},{crit("bl_mi")})'), MONEY)
    for key, crit in (('rm', mo), ('ry', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=SUMIFS(zj_hn,zj_pu,{K(i)},zj_eff,{T["收款"]},{crit("zj_mi")})', MONEY)
    for key, crit in (('pm', mo), ('py', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=-SUMIFS(zj_hn,zj_pu,{K(i)},zj_eff,{T["付款"]},{crit("zj_mi")})', MONEY)
    for key, crit in (('gim', mo), ('giy', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=SUMIFS(zj_gin,zj_pu,{K(i)},{crit("zj_mi")})', MONEY)
    for key, crit in (('gom', mo), ('goy', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=SUMIFS(zj_gout,zj_pu,{K(i)},{crit("zj_mi")})', MONEY)
    # 维修单先欠先还：没填车牌、单号的收款（先冲期初应收）
    pooled = lambda i: f'SUMIFS(zj_rcv,zj_pu,{K(i)},zj_oid,0,{upto("zj_mi", "末序")})'
    col = local(ws, p, 'pool', col, n, lambda i: f'=IF({d("ok", i)}<>1,0,MAX(0,ROUND({pooled(i)}-{A("h0", i)},2)))', MONEY)
    col = local(ws, p, 'unp0', col, n, lambda i: f'=IF({d("ok", i)}<>1,0,MAX(0,ROUND({A("h0", i)}-{pooled(i)},2)))', MONEY)
    ages = [('a1', '">=0"', '"<=30"'), ('a2', '">30"', '"<=60"'), ('a3', '">60"', '"<=90"'), ('a4', '">90"', None)]
    for key, lo, hi in ages:
        col = local(ws, p, key, col, n, lambda i, lo=lo, hi=hi: (f'=SUMIFS(dd_due,dd_pu,{K(i)},dd_inper,1,dd_age,{lo}'
                                                                 + (f',dd_age,{hi})' if hi else ')')), MONEY)
    col = local(ws, p, 'over', col, n, lambda i: (f'=SUMIFS(dd_due,dd_pu,{K(i)},dd_inper,1,dd_age,">"&{d("days_u", i)})'
                                                f'+IF(月末日-报开账日+1>{d("days_u", i)},{A("unp0", i)},0)'), MONEY)
    act_ar = lambda i: (f'OR(ABS({A("hE", i)})>0.005,ABS({A("hY", i)})>0.005,{A("sy", i)}<>0,{A("ry", i)}<>0,{A("yy", i)}<>0)')
    act_ap = lambda i: (f'OR(ABS({A("hE", i)})>0.005,ABS({A("hY", i)})>0.005,{A("by", i)}<>0,{A("py", i)}<>0,{A("yy", i)}<>0)')
    col = cum(ws, p, 'arc', col, n, lambda i: f'IF(AND({d("ok", i)}=1,{d("side", i)}=1,{act_ar(i)}),1,0)')
    col = cum(ws, p, 'apc', col, n, lambda i: f'IF(AND({d("ok", i)}=1,{d("side", i)}=2,{act_ap(i)}),1,0)')
    col = cum(ws, p, 'oc', col, n, lambda i: f'IF(AND({d("ok", i)}=1,OR(ABS({A("oE", i)})>0.005,ABS({A("oY", i)})>0.005)),1,0)')
    col = cum(ws, p, 'mc', col, n, lambda i: (f'IF(AND({d("ok", i)}=1,{d("type_i", i)}=3,OR(ABS({A("mE", i)})>0.005,ABS({A("mY", i)})>0.005,'
                                             f'{A("giy", i)}<>0,{A("goy", i)}<>0)),1,0)'))
    # 对账单单位的下拉（有效的往来单位）
    col = cum(ws, p, 'vc', col, n, lambda i: f'IF({d("ok", i)}=1,1,0)')
    local(ws, p, 'vl', col, n, lambda i: f'=IFERROR(INDEX(dw_name,MATCH({i - 1},wl_vc,0))&"","")', GEN)
    helper(ws, n + 3, 'A', '=MAX(1,MAX(wl_vc))', INT)
    nm('L_报单位', f"OFFSET('{ws.title}'!${colof(p, 'vl')}$2,0,0,'{ws.title}'!$A${n + 3},1)")
    helper(ws, n + 4, 'A', '=IFERROR(MATCH(1,wl_arc,0),0)', INT)
    helper(ws, n + 5, 'A', '=IFERROR(MATCH(1,wl_apc,0),0)', INT)
    nm('报客默认', f"'{ws.title}'!$A${n + 4}")
    nm('报供默认', f"'{ws.title}'!$A${n + 5}")


# ===================================================================== 账户底稿（每个账户一行）
def sheet_zh(ws):
    ws.sheet_state = 'hidden'
    n = N_ACC
    p = 'zh_'
    col = 1
    A = lambda k, i: f'{colof(p, k)}{i}'
    a = lambda k, i: mref('ac_', k, i)
    K = lambda i: i - 1

    def bal(i, t):
        return (f'IF({a("acc_ok", i)}<>1,0,ROUND({a("open", i)}+SUMIFS(zj_net,zj_acc_i,{K(i)},{upto("zj_mi", t)})'
                f'-SUMIFS(zj_net,zj_peer_i,{K(i)},{upto("zj_mi", t)}),2))')
    for key, t in (('bE', '末序'), ('bY', '年初序'), ('bP', '上月末序')):
        col = local(ws, p, key, col, n, lambda i, t=t: '=' + bal(i, t), MONEY)
    mo = '本月序'
    col = local(ws, p, 'inm', col, n, lambda i: f'=SUMIFS(zj_net,zj_acc_i,{K(i)},zj_eff,"<>{T["内部调账"]}",zj_net,">0",zj_mi,{mo})', MONEY)
    col = local(ws, p, 'outm', col, n, lambda i: f'=-SUMIFS(zj_net,zj_acc_i,{K(i)},zj_eff,"<>{T["内部调账"]}",zj_net,"<0",zj_mi,{mo})', MONEY)
    col = local(ws, p, 'tinm', col, n, lambda i: (f'=SUMIFS(zj_net,zj_acc_i,{K(i)},zj_eff,{T["内部调账"]},zj_net,">0",zj_mi,{mo})'
                                                f'-SUMIFS(zj_net,zj_peer_i,{K(i)},zj_net,"<0",zj_mi,{mo})'), MONEY)
    col = local(ws, p, 'toutm', col, n, lambda i: (f'=-SUMIFS(zj_net,zj_acc_i,{K(i)},zj_eff,{T["内部调账"]},zj_net,"<0",zj_mi,{mo})'
                                                 f'+SUMIFS(zj_net,zj_peer_i,{K(i)},zj_net,">0",zj_mi,{mo})'), MONEY)
    for mm in range(1, 13):
        col = local(ws, p, f'b{mm}', col, n, lambda i, mm=mm: f'=IF(年基序+{mm}>末序,"",{bal(i, f"(年基序+{mm})")})', MONEY)
    cum(ws, p, 'ac', col, n, lambda i: f'IF({a("acc_ok", i)}=1,1,0)')


# ===================================================================== 对账底稿：一行接一行找下一个键（几个来源取最小的）
KD_SRC = [('dd_ks', 'xs'), ('ys_ks', 'ys'), ('cg_ks', 'cg'), ('bl_ks', 'bl'), ('zj_ks', 'zj')]
GD_SRC = [('dd_gs', 'xs'), ('ys_gs', 'ys'), ('cg_gs', 'cg'), ('bl_gs', 'bl'), ('zj_gs', 'zj')]
D0 = 6


def _chain(ws, srcs, n, prefix, c0):
    c0 = CI(c0)
    heads_ = ['第几行'] + [f'来源{i}' for i in range(1, len(srcs) + 1)] + ['键', '来源', '行']
    for i, h in enumerate(heads_):
        head(ws, 5, CL(c0 + i), h, helper=True)
    helper(ws, 2, CL(c0), '有没有')
    for i, (rng_, _) in enumerate(srcs, 1):
        helper(ws, 2, CL(c0 + i), f'=IF(COUNTIF({rng_},">0")>0,1,0)', INT)
    nsrc = len(srcs)
    kc, sc, rc = CL(c0 + 1 + nsrc), CL(c0 + 2 + nsrc), CL(c0 + 3 + nsrc)
    order = sorted(range(nsrc), key=lambda i: SK_OFF[srcs[i][1]])
    for k in range(1, n + 1):
        rr = D0 + k - 1
        prev = '0' if k == 1 else f'{kc}{rr - 1}'
        stop = 'FALSE' if k == 1 else f'{prev}=0'
        ws.cell(rr, c0, k)
        for i, (rng_, _) in enumerate(srcs, 1):
            cc = CL(c0 + i)
            ws.cell(rr, c0 + i, f'=IF(OR(${cc}$2=0,{stop}),0,_xlfn.MINIFS({rng_},{rng_},">"&{prev}))').number_format = '0'
        mn = 'MIN(' + ','.join(f'IF({CL(c0 + i)}{rr}>0,{CL(c0 + i)}{rr},{BIG})' for i in range(1, nsrc + 1)) + ')'
        ws.cell(rr, c0 + 1 + nsrc, f'=IF({mn}={BIG},0,{mn})').number_format = '0'
        off = f'({kc}{rr}-INT({kc}{rr}/100000)*100000)'
        src = '0'
        for i in order:
            src = f'IF({off}>{SK_OFF[srcs[i][1]]},{i + 1},{src})'
        ws.cell(rr, c0 + 2 + nsrc, f'=IF({kc}{rr}=0,0,{src})')
        ws.cell(rr, c0 + 3 + nsrc, (f'=IF({kc}{rr}=0,0,{off}-CHOOSE({sc}{rr},' + ','.join(str(SK_OFF[s[1]]) for s in srcs) + '))'))
    for col_, k in ((kc, 'key'), (sc, 'src'), (rc, 'row')):
        nm(f'{prefix}_{k}', loc(ws.title, col_, D0, D0 + n - 1))


def sheet_dz(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = (f'对账底稿（隐藏）：客户对账单（维修单、应收应付登记、收付款）、供应商对账单（入库单、补录、应收应付登记、收付款）要列的行：'
                f'每一行找下一个对账键（日期×100000＋来源偏移＋行号），最多 {N_STMT} 行')
    _chain(ws, KD_SRC, N_STMT, 'kd', 'A')
    _chain(ws, GD_SRC, N_STMT, 'gd', 'J')
