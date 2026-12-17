"""A118 report book (第二版), hidden sheets part 2: 维修单底稿 (one row per counted settlement: 产值、成本、提成、收了多少、还欠多少、账龄、
单车), 月度底稿 (利润表每一行 × 开账起每个月), 管理费底稿 (每家保险公司 × 每个月：计提、另外转来、实付、上个月计提跟实付的差额转收入、月末要付的),
往来底稿 (每个往来单位：应收应付 h、其他往来 o、管理费，账龄、发票、清单), 账户底稿 (每个账户的余额、收支、选的那一天),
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


# ===================================================================== 维修单底稿（结算单计入的，一张一行）
def sheet_dd(ws):
    ws.sheet_state = 'hidden'
    n = N_ORD
    p = 'dd_'
    col = 1
    A = lambda k, i: f'{colof(p, k)}{i}'
    col = local(ws, p, 'xi', col, n, lambda i: f'={kth(i - 1, "js_ocum")}', INT)
    x = lambda i: A('xi', i)
    g = lambda nm_, i, txt=False: f'IF({x(i)}=0,{chr(34) * 2 if txt else 0},INDEX({nm_},{x(i)}){"&" + chr(34) * 2 if txt else ""})'
    col = local(ws, p, 'du', col, n, lambda i: '=' + g('js_rd', i), DATE)
    col = local(ws, p, 'mi', col, n, lambda i: '=' + g('js_mi', i), INT)
    col = local(ws, p, 'pu', col, n, lambda i: '=' + g('js_pa', i), INT)
    col = local(ws, p, 'tc', col, n, lambda i: '=' + g('js_tc', i), INT)
    col = local(ws, p, 'amt', col, n, lambda i: '=' + g('js_amt', i), MONEY)
    col = local(ws, p, 'cost', col, n, lambda i: '=' + g('js_cost', i), MONEY)
    col = local(ws, p, 'c', col, n, lambda i: f'=IF({x(i)}=0,0,INDEX(js_c1,{x(i)})+INDEX(js_c2,{x(i)}))', MONEY)
    col = local(ws, p, 'pk', col, n, lambda i: '=' + g('js_pkc', i, True), GEN)
    col = local(ws, p, 'pkd', col, n, lambda i: f'=IF({x(i)}=0,"",{A("pk", i)}&"|"&{A("du", i)})', GEN)
    for k in ('plate', 'model', 'cust', 'er', 'itxt'):
        col = local(ws, p, k, col, n, lambda i, k=k: '=' + g(f'js_{k}', i, True), GEN)
    col = local(ws, p, 'kind', col, n, lambda i: (f'=IF({x(i)}=0,0,IF(N(INDEX(dw_type_i,MAX(1,{A("pu", i)})))=3,1,'
                                                f'IF(N(INDEX(dw_type_i,MAX(1,{A("pu", i)})))=2,2,3)))'), INT)
    # 保险管理费（估）：这张单的产值×付款方的管理费比例（单车利润用）
    col = local(ws, p, 'mf', col, n, lambda i: f'=IF({x(i)}=0,0,ROUND({A("amt", i)}*N(INDEX(dw_mrate_u,MAX(1,{A("pu", i)}))),2))', MONEY)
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
    owe = lambda i: f'ABS({A("due", i)})>0.005'
    col = cum(ws, p, 'hkc', col, n, lambda i: (f'IF(AND({A("inper", i)}=1,OR(回_单位序=0,{A("pu", i)}=回_单位序),'
                                              f'IF(回_只看欠=1,{owe(i)},OR({owe(i)},{A("mi", i)}>=年起序))),1,0)'))
    # 单车利润：选的期间里的单；每辆车第一次出现的那一行（①一辆一行），选的那辆车的单（②）
    col = local(ws, p, 'inp', col, n, lambda i: f'=IF(AND({x(i)}>0,{A("du", i)}>=车_起,{A("du", i)}<=车_止),1,0)', INT)
    PK, INP = colof(p, 'pk'), colof(p, 'inp')
    col = cum(ws, p, 'pfc', col, n, lambda i: (f'IF({A("inp", i)}=1,IF(COUNTIFS(${PK}$2:{PK}{i},{PK}{i},${INP}$2:{INP}{i},1)=1,1,0),0)'))
    col = cum(ws, p, 'cdo', col, n, lambda i: f'IF(AND({A("inp", i)}=1,{A("pk", i)}=车_车牌键),1,0)')
    # 单车明细选车牌的下拉：单车利润①的车（期间里的）
    local(ws, p, 'pl', col, n, lambda i: f'=IF({i - 1}>dd_pfc_n,"",IFERROR(INDEX(dd_plate,MATCH({i - 1},dd_pfc,0))&"",""))', GEN)
    helper(ws, n + 3, 'A', '=MAX(1,dd_pfc_n)', INT)
    nm('L_报车牌', f"OFFSET('{ws.title}'!${colof(p, 'pl')}$2,0,0,'{ws.title}'!$A${n + 3},1)")


# ===================================================================== 月度底稿（开账起每个月一行）
MD_COLS = ['r1', 'r2', 'r3', 'r4', 'r5', 'sdisc', 'oth', 'mfx', 'parts', 'direct', 'adj', 'lab1', 'lab2', 'mfee', 'ex2', 'ex3', 'ex4',
           'ex5', 'nonop', 'pdisc', 'intr', 'rev', 'cost', 'gross', 'admin', 'fin', 'tax', 'opp', 'np', 'cnt', 'cash', 'comm', 'ded']


def sheet_md(ws):
    ws.sheet_state = 'hidden'
    n = N_MON
    p = 'md_'
    col = 1
    A = lambda k, i: f'{colof(p, k)}{i}'
    m = lambda i: i - 1
    for t in range(1, 6):
        col = local(ws, p, f'r{t}', col, n, lambda i, t=t: f'=SUMIFS(js_amt,js_tc,{t},js_mi,{m(i)})', MONEY)
    col = local(ws, p, 'sdisc', col, n, lambda i: f'=SUMIFS(zj_dsc,zj_eff,{T["收款"]},zj_mi,{m(i)})', MONEY)
    plsum = lambda k, i: f'(SUMIFS(zj_pl,zj_plc,{k},zj_mi,{m(i)})+SUMIFS(ys_hamt,ys_plc,{k},ys_mi,{m(i)}))'
    col = local(ws, p, 'oth', col, n, lambda i: '=' + plsum(1, i), MONEY)
    col = local(ws, p, 'mfx', col, n, lambda i: f'=SUMIFS(gl_T,gl_m,{m(i)})', MONEY)
    col = local(ws, p, 'parts', col, n, lambda i: f'=SUMIFS(js_cost,js_mi,{m(i)})', MONEY)
    col = local(ws, p, 'direct', col, n, lambda i: f'=SUMIFS(bl_cost,bl_mi,{m(i)},bl_kind_i,2)', MONEY)
    col = local(ws, p, 'adj', col, n, lambda i: f'=SUMIFS(bl_cost,bl_mi,{m(i)},bl_kind_i,">=3")', MONEY)
    for k in (1, 2):
        col = local(ws, p, f'lab{k}', col, n, lambda i, k=k: f'=SUMIFS(gz_cost,gz_mi,{m(i)},gz_to_i,{k})', MONEY)
    col = local(ws, p, 'mfee', col, n, lambda i: f'=SUMIFS(gl_A,gl_m,{m(i)})', MONEY)
    for k in (2, 3, 4, 5):
        col = local(ws, p, f'ex{k}', col, n, lambda i, k=k: '=-' + plsum(k, i), MONEY)
    col = local(ws, p, 'nonop', col, n, lambda i: '=' + plsum(6, i), MONEY)
    col = local(ws, p, 'pdisc', col, n, lambda i: f'=SUMIFS(zj_dsc,zj_eff,{T["付款"]},zj_mi,{m(i)})', MONEY)
    col = local(ws, p, 'intr', col, n, lambda i: f'=SUMIFS(zj_intr,zj_eff,{T["还贷款"]},zj_mi,{m(i)})', MONEY)
    col = local(ws, p, 'rev', col, n, lambda i: (f'=ROUND({A("r1", i)}+{A("r2", i)}+{A("r3", i)}+{A("r4", i)}+{A("r5", i)}-{A("sdisc", i)}'
                                               f'+{A("oth", i)}+{A("mfx", i)},2)'), MONEY)
    col = local(ws, p, 'cost', col, n, lambda i: (f'=ROUND({A("parts", i)}+{A("direct", i)}+{A("adj", i)}+{A("lab1", i)}+{A("mfee", i)}'
                                                f'+{A("ex2", i)}-{A("pdisc", i)},2)'), MONEY)
    col = local(ws, p, 'gross', col, n, lambda i: f'=ROUND({A("rev", i)}-{A("cost", i)},2)', MONEY)
    col = local(ws, p, 'admin', col, n, lambda i: f'=ROUND({A("ex3", i)}+{A("lab2", i)},2)', MONEY)
    col = local(ws, p, 'fin', col, n, lambda i: f'=ROUND({A("ex4", i)}+{A("intr", i)},2)', MONEY)
    col = local(ws, p, 'tax', col, n, lambda i: f'=ROUND({A("ex5", i)},2)', MONEY)
    col = local(ws, p, 'opp', col, n, lambda i: f'=ROUND({A("gross", i)}-{A("admin", i)}-{A("fin", i)}-{A("tax", i)},2)', MONEY)
    col = local(ws, p, 'np', col, n, lambda i: f'=ROUND({A("opp", i)}+{A("nonop", i)},2)', MONEY)
    col = local(ws, p, 'cnt', col, n, lambda i: f'=COUNTIFS(js_mi,{m(i)})', INT)
    col = local(ws, p, 'cash', col, n, lambda i: f'=SUMIFS(zj_net,zj_eff,{T["收款"]},zj_mi,{m(i)})', MONEY)
    col = local(ws, p, 'comm', col, n, lambda i: f'=SUMIFS(js_c1,js_pm,{m(i)})+SUMIFS(js_c2,js_pm,{m(i)})', MONEY)
    local(ws, p, 'ded', col, n, lambda i: f'=SUMIFS(zj_dza,zj_mi,{m(i)})+SUMIFS(ys_dza,ys_mi,{m(i)})', MONEY)
    nm('md_mi', loc(ws.title, CL(len(MD_COLS) + 2), 2, n + 1))
    for i in range(2, n + 2):
        ws.cell(i, len(MD_COLS) + 2, i - 1)


def md_sum(k, a, b):
    """sum of a 月度底稿 column over months a..b"""
    return f'SUMIFS(md_{k},md_mi,">="&{a},md_mi,"<="&{b})'


# ===================================================================== 管理费底稿（每家保险公司 × 开账起每个月一行）
def sheet_gl(ws):
    """L(m)＝那个月计提的（管理费计提有填的按那里，没填＝收款或产值×比例）＋另外转来的；下个月实付 P；T(m)＝L(m−1)－P(m) 转收入（付多了为负）；
    月末要付的＝L(m)。最后记账那个月以后的月份不再算（L 照上个月的，T＝0）。L(0)＝往来单位期初未付管理费。"""
    ws.sheet_state = 'hidden'
    n = N_INS * N_MON
    p = 'gl_'
    heads_ = ['k', 'm', 'u', 'rate', 'base', 'ovn', 'ova', 'A', 'I', 'P', 'Lp', 'L', 'T']
    C = {h: CL(1 + j) for j, h in enumerate(heads_)}
    for h in heads_:
        head(ws, 1, C[h], f'gl_{h}', helper=True)
    for j in range(n):
        i = 2 + j
        k, m_ = j // N_MON + 1, j % N_MON + 1
        ws.cell(i, 1, k)
        ws.cell(i, 2, m_)
        c = lambda h: f'{C[h]}{i}'
        u = c('u')
        base = (f'IF(报管理费基数码=2,SUMIFS(js_amt,js_pa,{u},js_mi,{m_}),SUMIFS(zj_rcvn,zj_pu,{u},zj_mi,{m_}))')
        lp = f'N(INDEX(wl_m0,{u}))' if m_ == 1 else f'{C["L"]}{i - 1}'
        f = {'u': f'=IF({m_}>1,{C["u"]}{i - 1},{kth(k, "wl_insc")})',
             'rate': f'=IF({u}=0,0,N(INDEX(dw_mrate_u,{u})))',
             'base': f'=IF({u}=0,0,{base})',
             'ovn': f'=IF({u}=0,0,COUNTIFS(gf_p,{u},gf_mi,{m_},gf_ok,1))',
             'ova': f'=IF({c("ovn")}=0,0,SUMIFS(gf_amt,gf_p,{u},gf_mi,{m_},gf_ok,1))',
             'A': f'=IF({u}=0,0,IF({c("ovn")}>0,ROUND({c("ova")},2),ROUND({c("base")}*{c("rate")},2)))',
             'I': f'=IF({u}=0,0,SUMIFS(zj_gin,zj_pu,{u},zj_mi,{m_}))',
             'P': f'=IF({u}=0,0,SUMIFS(zj_gout,zj_pu,{u},zj_mi,{m_}))',
             'Lp': f'=IF({u}=0,0,{lp})',
             'L': f'=IF({u}=0,0,IF({m_}<=报最后月序,ROUND({c("A")}+{c("I")},2),{c("Lp")}))',
             'T': f'=IF({u}=0,0,IF({m_}<=报最后月序,ROUND({c("Lp")}-{c("P")},2),0))'}
        for h, fx in f.items():
            ws[c(h)] = fx
            ws[c(h)].number_format = INT if h in ('u', 'ovn') else (RATE_F if h == 'rate' else MONEY)
    for h in heads_:
        nm(f'gl_{h}', loc(ws.title, C[h], 2, n + 1))


RATE_F = '0.00%'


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
        return (f'ROUND({A("h0", i)}+SUMIFS(js_amt,js_pa,{k},{upto("js_mi", t)})+SUMIFS(ys_hamt,ys_p,{k},{upto("ys_mi", t)})'
                f'-SUMIFS(bl_ap,bl_p,{k},{upto("bl_mi", t)})-SUMIFS(zj_hn,zj_pu,{k},{upto("zj_mi", t)}),2)')
    for key, t in (('hE', '末序'), ('hY', '年初序'), ('hP', '上月末序')):
        col = local(ws, p, key, col, n, lambda i, t=t: f'=IF({d("ok", i)}<>1,0,{h_at(i, t)})', MONEY)
    for key, t in (('oE', '末序'), ('oY', '年初序')):
        col = local(ws, p, key, col, n, lambda i, t=t: (f'=IF({d("ok", i)}<>1,0,ROUND({A("o0", i)}'
                                                       f'-SUMIFS(zj_on,zj_pu,{K(i)},{upto("zj_mi", t)}),2))'), MONEY)
    # 保险管理费：月末要付的（管理费底稿那个月的 L；开账以前＝期初未付）
    for key, t in (('mE', '末序'), ('mY', '年初序')):
        col = local(ws, p, key, col, n, lambda i, t=t: (f'=IF({d("ok", i)}<>1,0,IF({t}<1,{A("m0", i)},'
                                                       f'SUMIFS(gl_L,gl_u,{K(i)},gl_m,{t})))'), MONEY)
    yr = lambda rg: between(rg, '年起序', '末序')
    mo = lambda rg: f'{rg},本月序'
    for key, crit in (('sm', mo), ('sy', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=SUMIFS(js_amt,js_pa,{K(i)},{crit("js_mi")})', MONEY)
    for key, crit in (('ym', mo), ('yy', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=SUMIFS(ys_hamt,ys_p,{K(i)},{crit("ys_mi")})', MONEY)
    col = local(ws, p, 'pjy', col, n, lambda i: f'=SUMIFS(ys_pj,ys_p,{K(i)},{yr("ys_mi")})', MONEY)
    col = local(ws, p, 'bly', col, n, lambda i: f'=SUMIFS(bl_ap,bl_p,{K(i)},{yr("bl_mi")})', MONEY)
    for key, crit in (('rm', mo), ('ry', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=SUMIFS(zj_hn,zj_pu,{K(i)},zj_eff,{T["收款"]},{crit("zj_mi")})', MONEY)
    for key, crit in (('pm', mo), ('py', yr)):
        col = local(ws, p, key, col, n, lambda i, crit=crit: f'=-SUMIFS(zj_hn,zj_pu,{K(i)},zj_eff,{T["付款"]},{crit("zj_mi")})', MONEY)
    # 维修单先欠先还：没对上维修单的收款（先冲期初应收）
    pooled = lambda i: f'SUMIFS(zj_rcv,zj_pu,{K(i)},zj_oid,0,{upto("zj_mi", "末序")})'
    col = local(ws, p, 'pool', col, n, lambda i: f'=IF({d("ok", i)}<>1,0,MAX(0,ROUND({pooled(i)}-{A("h0", i)},2)))', MONEY)
    col = local(ws, p, 'unp0', col, n, lambda i: f'=IF({d("ok", i)}<>1,0,MAX(0,ROUND({A("h0", i)}-{pooled(i)},2)))', MONEY)
    ages = [('a1', '">=0"', '"<=30"'), ('a2', '">30"', '"<=60"'), ('a3', '">60"', '"<=90"'), ('a4', '">90"', None)]
    for key, lo, hi in ages:
        col = local(ws, p, key, col, n, lambda i, lo=lo, hi=hi: (f'=SUMIFS(dd_due,dd_pu,{K(i)},dd_inper,1,dd_age,{lo}'
                                                                 + (f',dd_age,{hi})' if hi else ')')), MONEY)
    col = local(ws, p, 'over', col, n, lambda i: (f'=SUMIFS(dd_due,dd_pu,{K(i)},dd_inper,1,dd_age,">"&{d("days_u", i)})'
                                                f'+IF(月末日-报开账日+1>{d("days_u", i)},{A("unp0", i)},0)'), MONEY)
    # 发票：开账以来（到月末）收的钱、开的票；付的钱、收的票；本年的
    up = lambda rg: upto(rg, '末序')
    col = local(ws, p, 'rcvE', col, n, lambda i: f'=SUMIFS(zj_rcv,zj_pu,{K(i)},{up("zj_mi")})', MONEY)
    col = local(ws, p, 'rcvYr', col, n, lambda i: f'=SUMIFS(zj_rcv,zj_pu,{K(i)},{yr("zj_mi")})', MONEY)
    col = local(ws, p, 'xivE', col, n, lambda i: f'=SUMIFS(xf_total,xf_party_i,{K(i)},xf_use,1,{up("xf_mi")})', MONEY)
    col = local(ws, p, 'xivYr', col, n, lambda i: f'=SUMIFS(xf_total,xf_party_i,{K(i)},xf_use,1,{yr("xf_mi")})', MONEY)
    col = local(ws, p, 'payE', col, n, lambda i: f'=SUMIFS(zj_pay,zj_pu,{K(i)},{up("zj_mi")})', MONEY)
    col = local(ws, p, 'payYr', col, n, lambda i: f'=SUMIFS(zj_pay,zj_pu,{K(i)},{yr("zj_mi")})', MONEY)
    col = local(ws, p, 'jivE', col, n, lambda i: f'=SUMIFS(jf_total,jf_party_i,{K(i)},jf_use,1,{up("jf_mi")})', MONEY)
    col = local(ws, p, 'jivYr', col, n, lambda i: f'=SUMIFS(jf_total,jf_party_i,{K(i)},jf_use,1,{yr("jf_mi")})', MONEY)
    # 已收没开票（销项：要开票的、开了票的应收边单位）、已付没收票（进项：应付边单位）
    col = local(ws, p, 'xgap', col, n, lambda i: (f'=IF(AND({d("ok", i)}=1,{d("side", i)}=1),IF(OR({d("inv_i", i)}=1,{A("xivE", i)}<>0),'
                                                f'ROUND({d("iv0", i)}+{A("rcvE", i)}-{A("xivE", i)},2),0),0)'), MONEY)
    col = local(ws, p, 'jgap', col, n, lambda i: (f'=IF(AND({d("ok", i)}=1,{d("side", i)}=2),'
                                                f'ROUND({d("iv0", i)}+{A("payE", i)}-{A("jivE", i)},2),0)'), MONEY)
    act_ar = lambda i: (f'OR(ABS({A("hE", i)})>0.005,ABS({A("hY", i)})>0.005,{A("sy", i)}<>0,{A("ry", i)}<>0,{A("yy", i)}<>0)')
    act_ap = lambda i: (f'OR(ABS({A("hE", i)})>0.005,ABS({A("hY", i)})>0.005,{A("bly", i)}<>0,{A("py", i)}<>0,{A("yy", i)}<>0)')
    col = cum(ws, p, 'arc', col, n, lambda i: f'IF(AND({d("ok", i)}=1,{d("side", i)}=1,{act_ar(i)}),1,0)')
    col = cum(ws, p, 'apc', col, n, lambda i: f'IF(AND({d("ok", i)}=1,{d("side", i)}=2,{act_ap(i)}),1,0)')
    col = cum(ws, p, 'oc', col, n, lambda i: f'IF(AND({d("ok", i)}=1,OR(ABS({A("oE", i)})>0.005,ABS({A("oY", i)})>0.005)),1,0)')
    # 保险管理费：保险公司、填了管理费比例的、有期初未付、管理费收付、管理费计提的单位（管理费底稿每家一块）
    ins = lambda i: (f'OR({d("type_i", i)}=3,{d("mrate_u", i)}>0,{d("m0", i)}<>0,COUNTIFS(zj_pu,{K(i)},zj_eff,{T["保险管理费"]})>0,'
                     f'COUNTIFS(gf_p,{K(i)},gf_ok,1)>0)')
    col = cum(ws, p, 'insc', col, n, lambda i: f'IF({d("ok", i)}=1,IF({ins(i)},1,0),0)')
    # 发票跟踪：①销项（应收边、要开票或开了票的）②进项（应付边）
    xact = lambda i: f'OR({A("rcvE", i)}<>0,{A("xivE", i)}<>0,{d("iv0", i)}<>0)'
    col = cum(ws, p, 'xlc', col, n, lambda i: (f'IF(AND({d("ok", i)}=1,{d("side", i)}=1),IF(AND({xact(i)},'
                                              f'OR({d("inv_i", i)}=1,{A("xivE", i)}<>0)),1,0),0)'))
    jact = lambda i: f'OR({A("payE", i)}<>0,{A("jivE", i)}<>0,{d("iv0", i)}<>0)'
    col = cum(ws, p, 'jlc', col, n, lambda i: f'IF(AND({d("ok", i)}=1,{d("side", i)}=2),IF({jact(i)},1,0),0)')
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
    # 资金日报：选的那一天（日_日）
    def dbal(i, op):
        return (f'IF({a("acc_ok", i)}<>1,0,ROUND({a("open", i)}+SUMIFS(zj_net,zj_acc_i,{K(i)},zj_du,"{op}"&日_日)'
                f'-SUMIFS(zj_net,zj_peer_i,{K(i)},zj_du,"{op}"&日_日),2))')
    col = local(ws, p, 'dB', col, n, lambda i: '=' + dbal(i, '<'), MONEY)
    col = local(ws, p, 'din', col, n, lambda i: f'=SUMIFS(zj_net,zj_acc_i,{K(i)},zj_eff,"<>{T["内部调账"]}",zj_net,">0",zj_du,日_日)', MONEY)
    col = local(ws, p, 'dout', col, n, lambda i: f'=-SUMIFS(zj_net,zj_acc_i,{K(i)},zj_eff,"<>{T["内部调账"]}",zj_net,"<0",zj_du,日_日)', MONEY)
    col = local(ws, p, 'dtin', col, n, lambda i: (f'=SUMIFS(zj_net,zj_acc_i,{K(i)},zj_eff,{T["内部调账"]},zj_net,">0",zj_du,日_日)'
                                                f'-SUMIFS(zj_net,zj_peer_i,{K(i)},zj_net,"<0",zj_du,日_日)'), MONEY)
    col = local(ws, p, 'dtout', col, n, lambda i: (f'=-SUMIFS(zj_net,zj_acc_i,{K(i)},zj_eff,{T["内部调账"]},zj_net,"<0",zj_du,日_日)'
                                                 f'+SUMIFS(zj_net,zj_peer_i,{K(i)},zj_net,">0",zj_du,日_日)'), MONEY)
    col = local(ws, p, 'dE', col, n, lambda i: '=' + dbal(i, '<='), MONEY)
    cum(ws, p, 'ac', col, n, lambda i: f'IF({a("acc_ok", i)}=1,1,0)')


# ===================================================================== 对账底稿：一行接一行找下一个键（几个来源取最小的）
KD_SRC = [('js_ks', 'js'), ('ys_ks', 'ys'), ('bl_ks', 'bl'), ('zj_ks', 'zj')]
GD_SRC = [('js_gs', 'js'), ('ys_gs', 'ys'), ('bl_gs', 'bl'), ('zj_gs', 'zj')]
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
    ws['A1'] = (f'对账底稿（隐藏）：客户对账单、供应商对账单要列的行（结算单、应收应付登记、补录、收付款）：每一行找下一个对账键'
                f'（日期×100000＋来源偏移＋行号），最多 {N_STMT} 行')
    _chain(ws, KD_SRC, N_STMT, 'kd', 'A')
    _chain(ws, GD_SRC, N_STMT, 'gd', 'I')
