"""Calculation sheets (hidden) of the A080 report book.
  进货底稿 — every 油品进货 row (A: entry order, rank by time) and the same rows sorted by time (B): stock in the tank just before the
             delivery (opening + earlier deliveries − earlier sales + earlier dip corrections), moving weighted average after it.
             Sorted rows only look at rows above (no circular references).
  日报底稿 — every 加油日报 row: the tank's average cost in force at that time (latest delivery before it), cost = litres × average.
  盘点底稿 — every 油罐盘点 row: book litres (last dip + deliveries − sales in between), 损溢 = measured − book, at the average in force.
  商品底稿 — 商品进出 rows (A: entry order + rank) and sorted (B): running quantity and moving average per item.
  月度底稿 — per month from 开账 (60 months): every 利润表 line, cash-flow line, tax estimate, balance-sheet movement.
  往来底稿 — every 往来单位: 货款 (h) and 其他往来 (o) balance at the 首页 month end and at 年初.
  查询底稿 — running counts for the lists (挂账对账, 摊销明细, 进油成本, 盘点, 往来余额)."""
from rbase80 import *

TYPE_CODE = {t: i + 1 for i, t in enumerate(SPJ_TYPES)}      # 进货 1, 销售 2, 赠送领用 3, 报损 4, 盘点 5
KIND_SELF = WL_KINDS.index('自用') + 1
KIND_INV = WL_KINDS.index('投资人') + 1


def N_(x):
    return f'N({x})'


# ===================================================================================== 进货底稿
JDc = Cols(JD, 'jd', N_JH)
JSc = Cols(JD, 'js', N_JH, start=20)
JTc = Cols(JD, 'jt', N_TK, start=40)


def build_jd(ws, r):
    A, B, T = JDc, JSc, JTc
    for C in (A, B, T):
        C.reset()
    ws['A1'] = ('进货底稿（隐藏）：A 段＝油品进货每一行（录入顺序）和按卸油时间的名次；B 段＝按时间排好的进货：卸油前罐里的账面升数'
                '（开账＋前面的进油－前面卖的＋前面盘点的损溢）、卸油后的平均成本（移动加权平均）。T 段＝每个罐的开账升数、金额、单价。')
    for k, h in [('ok', '有效'), ('key', '排序键'), ('tank', '罐序'), ('ym', '年月'), ('lit', '实收升数'), ('share', '成本'), ('rank', '名次')]:
        head(ws, 5, A.add(k), h, helper=True)
    for k, h in [('src', '行'), ('key', '排序键'), ('tank', '罐序'), ('ym', '年月'), ('lit', '升数'), ('share', '成本'), ('qb', '卸油前账面升数'),
                 ('avgp', '卸油前单价'), ('avg', '卸油后单价'), ('date', '日期')]:
        head(ws, 5, B.add(k), h, helper=True)
    for k, h in [('q0', '开账升数'), ('v0', '开账金额'), ('p0', '开账单价')]:
        head(ws, 5, T.add(k), h, helper=True)
    a = lambda k, rr: f'{A[k]}{rr}'
    keyA = A.rng('key')
    for i in range(1, N_JH + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        e = lambda k: r.cell(JH, JHc[k], er)
        f = {'ok': f'=N({e("ok")})', 'key': f'=IF({a("ok", rr)}=1,N({e("key")}),"")', 'tank': f'=N({e("tank_i")})', 'ym': f'=N({e("ym")})',
             'lit': f'=IF({a("ok", rr)}=1,N({e("lit")}),0)', 'share': f'=IF({a("ok", rr)}=1,N({e("share")}),0)',
             'rank': f'=IF({a("ok", rr)}=1,COUNTIF({keyA},"<"&{a("key", rr)})+1,"")'}
        for k, v in f.items():
            helper(ws, rr, A[k], v)
    for k in A.m:
        A.nm(k)
    for t in range(1, N_TK + 1):
        rr = D0 + t - 1
        helper(ws, rr, T['q0'], f'=N(INDEX({r.tk("q0")},{t}))')
        helper(ws, rr, T['v0'], f'=N(INDEX({r.tk("v0")},{t}))')
        helper(ws, rr, T['p0'], f'=IF({T["q0"]}{rr}>0,{T["v0"]}{rr}/{T["q0"]}{rr},0)')
    for k in T.m:
        T.nm(k)
    for p in range(1, N_JH + 1):
        rr = D0 + p - 1
        b = lambda k: f'{B[k]}{rr}'
        above = lambda k: f'${B[k]}${D0}:${B[k]}{rr - 1}'
        g = lambda body: f'=IF({b("src")}="","",{body})'
        f = {'src': f'=IFERROR(MATCH({p},jd_rank,0),"")'}
        for k in ('key', 'tank', 'ym', 'lit', 'share'):
            f[k] = g(f'INDEX(jd_{k},{b("src")})')
        f['date'] = g(f'INT({b("key")}/1E9)+40000')
        t = b('tank')
        prior_lit = '0' if p == 1 else f'SUMIFS({above("lit")},{above("tank")},{t})'
        f['qb'] = g(f'INDEX(jt_q0,{t})+{prior_lit}-SUMIFS(rd_qty,rd_tank,{t},rd_key,"<"&{b("key")})'
                    f'+SUMIFS(pdd_adj,pdd_tank,{t},pdd_key,"<"&{b("key")})')
        f['avgp'] = g('INDEX(jt_p0,{0})'.format(t) if p == 1 else
                      f'IFERROR(LOOKUP(2,1/({above("tank")}={t}),{above("avg")}),INDEX(jt_p0,{t}))')
        f['avg'] = g(f'IF({b("qb")}+{b("lit")}>0.0001,({b("qb")}*{b("avgp")}+{b("share")})/({b("qb")}+{b("lit")}),'
                     f'IF({b("lit")}>0,{b("share")}/{b("lit")},{b("avgp")}))')
        for k, v in f.items():
            helper(ws, rr, B[k], v)
    for k in B.m:
        B.nm(k)


def avg_at(tank, key):
    """average cost of `tank` in force just before sort key `key` (latest delivery before it, else the opening average)"""
    lk = f'_xlfn.MAXIFS(js_key,js_tank,{tank},js_key,"<"&{key})'
    return f'IF({lk}=0,INDEX(jt_p0,{tank}),INDEX(js_avg,MATCH({lk},js_key,0)))'


# ===================================================================================== 日报底稿
RDc = Cols(RD, 'rd', N_RB)


def build_rd(ws, r):
    C = RDc
    C.reset()
    ws['A1'] = '日报底稿（隐藏）：加油日报每一行：这个罐当时的平均成本（这一行之前最后一次进油后的单价），成本＝销售升数×单价'
    for k, h in [('ok', '有效'), ('key', '排序键'), ('tank', '罐序'), ('prod', '油品序'), ('kind', '油类序'), ('ym', '年月'), ('date', '日期'),
                 ('qty', '销售升数'), ('amt', '销售金额'), ('disc', '优惠'), ('ret', '回罐升数'), ('retamt', '回罐金额'), ('avg', '单价'),
                 ('cost', '成本')]:
        head(ws, 5, C.add(k), h, helper=True)
    for i in range(1, N_RB + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        e = lambda k: r.cell(RB, RBc[k], er)
        c = lambda k: f'{C[k]}{rr}'
        ok = c('ok')
        f = {'ok': f'=N({e("ok")})', 'key': f'=IF({ok}=1,N({e("key")}),"")', 'tank': f'=IF({ok}=1,N({e("tank_i")}),0)',
             'prod': f'=IF({ok}=1,N({e("prod_i")}),0)', 'kind': f'=IF({ok}=1,N({e("kind")}),0)', 'ym': f'=IF({ok}=1,N({e("ym")}),0)',
             'date': f'=IF({ok}=1,INT(N({e("date")})),0)', 'qty': f'=IF({ok}=1,N({e("qty")}),0)', 'amt': f'=IF({ok}=1,N({e("amt")}),0)',
             'disc': f'=IF({ok}=1,N({e("disc")}),0)', 'ret': f'=IF({ok}=1,N({e("ret")}),0)', 'retamt': f'=IF({ok}=1,N({e("ret_amt")}),0)',
             'avg': f'=IF({ok}=1,{avg_at(c("tank"), c("key"))},0)', 'cost': f'={c("qty")}*{c("avg")}'}
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)


# ===================================================================================== 盘点底稿
PDc_ = Cols(PDD, 'pdd', N_PD)


def build_pdd(ws, r):
    C = PDc_
    C.reset()
    ws['A1'] = ('盘点底稿（隐藏）：油罐盘点每一行：账面升数＝上一次盘点的实测（没有＝开账升数）＋中间进的油－中间卖的油；损溢＝实测－账面；'
                '金额＝损溢×当时的平均成本')
    for k, h in [('ok', '有效'), ('key', '排序键'), ('tank', '罐序'), ('ym', '年月'), ('date', '日期'), ('qty', '实测'), ('pk', '上次盘点键'),
                 ('base', '上次实测'), ('rin', '中间进油'), ('sout', '中间销售'), ('book', '账面升数'), ('adj', '损溢升数'), ('avg', '单价'),
                 ('adjval', '损溢金额')]:
        head(ws, 5, C.add(k), h, helper=True)
    keyr, tankr, qtyr = C.rng('key'), C.rng('tank'), C.rng('qty')
    for i in range(1, N_PD + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        e = lambda k: r.cell(PD, PDc[k], er)
        c = lambda k: f'{C[k]}{rr}'
        ok = c('ok')
        g = lambda body: f'=IF({ok}=1,{body},0)'
        f = {'ok': f'=N({e("ok")})', 'key': f'=IF({ok}=1,N({e("key")}),"")', 'tank': g(f'N({e("tank_i")})'), 'ym': g(f'N({e("ym")})'),
             'date': g(f'INT(N({e("date")}))'), 'qty': g(f'N({e("qty")})'),
             'pk': g(f'_xlfn.MAXIFS({keyr},{tankr},{c("tank")},{keyr},"<"&{c("key")})'),
             'base': g(f'IF({c("pk")}=0,INDEX(jt_q0,{c("tank")}),INDEX({qtyr},MATCH({c("pk")},{keyr},0)))'),
             'rin': g(f'SUMIFS(jd_lit,jd_tank,{c("tank")},jd_key,">"&{c("pk")},jd_key,"<"&{c("key")})'),
             'sout': g(f'SUMIFS(rd_qty,rd_tank,{c("tank")},rd_key,">"&{c("pk")},rd_key,"<"&{c("key")})'),
             'book': g(f'{c("base")}+{c("rin")}-{c("sout")}'), 'adj': g(f'{c("qty")}-{c("book")}'),
             'avg': g(avg_at(c('tank'), c('key'))), 'adjval': f'={c("adj")}*{c("avg")}'}
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)


# ===================================================================================== 商品底稿
SDc = Cols(SD, 'sd', N_SPJ)
SSc = Cols(SD, 'ss', N_SPJ, start=14)
STc = Cols(SD, 'st', N_SPZ, start=34)


def build_sd(ws, r):
    A, B, T = SDc, SSc, STc
    for C in (A, B, T):
        C.reset()
    ws['A1'] = ('商品底稿（隐藏）：A 段＝商品进出每一行和按日期的名次；B 段＝排好的：每种商品的结存数量、移动加权平均单价，销售、赠送、报损的成本，'
                '盘点的盘盈盘亏；T 段＝每种商品的开账数量、金额、单价')
    for k, h in [('ok', '有效'), ('key', '排序键'), ('item', '商品序'), ('ym', '年月'), ('t', '类型'), ('qty', '数量'), ('amt', '金额'),
                 ('rank', '名次'), ('date', '日期')]:
        head(ws, 5, A.add(k), h, helper=True)
    for k, h in [('src', '行'), ('key', '排序键'), ('item', '商品序'), ('ym', '年月'), ('t', '类型'), ('qty', '数量'), ('amt', '金额'),
                 ('qb', '之前结存'), ('avgp', '之前单价'), ('dq', '数量变动'), ('qa', '结存数量'), ('avg', '结存单价'), ('cost', '出库成本'),
                 ('adjval', '盘盈亏金额'), ('date', '日期')]:
        head(ws, 5, B.add(k), h, helper=True)
    for k, h in [('q0', '开账数量'), ('v0', '开账金额'), ('p0', '开账单价')]:
        head(ws, 5, T.add(k), h, helper=True)
    keyA = A.rng('key')
    tc = 'IFERROR(MATCH({0},{1},0),0)'
    for i in range(1, N_SPJ + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        e = lambda k: r.cell(SPJ, SPJc[k], er)
        a = lambda k: f'{A[k]}{rr}'
        f = {'ok': f'=N({e("ok")})', 'key': f'=IF({a("ok")}=1,N({e("key")}),"")', 'item': f'=IF({a("ok")}=1,N({e("item_i")}),0)',
             'ym': f'=IF({a("ok")}=1,N({e("ym")}),0)',
             't': f'=IF({a("ok")}=1,{tc.format(e("type"), "{" + ",".join(chr(34) + t + chr(34) for t in SPJ_TYPES) + "}")},0)',
             'qty': f'=IF({a("ok")}=1,N({e("qty")}),0)', 'amt': f'=IF({a("ok")}=1,N({e("amt")}),0)',
             'rank': f'=IF({a("ok")}=1,COUNTIF({keyA},"<"&{a("key")})+1,"")',
             'date': f'=IF({a("ok")}=1,INT(N({e("date")})),0)'}
        for k, v in f.items():
            helper(ws, rr, A[k], v)
    for k in A.m:
        A.nm(k)
    for t in range(1, N_SPZ + 1):
        rr = D0 + t - 1
        helper(ws, rr, T['q0'], f'=N(INDEX({r.spz("q0")},{t}))')
        helper(ws, rr, T['v0'], f'=N(INDEX({r.spz("v0")},{t}))')
        helper(ws, rr, T['p0'], f'=IF({T["q0"]}{rr}>0,{T["v0"]}{rr}/{T["q0"]}{rr},0)')
    for k in T.m:
        T.nm(k)
    for p in range(1, N_SPJ + 1):
        rr = D0 + p - 1
        b = lambda k: f'{B[k]}{rr}'
        above = lambda k: f'${B[k]}${D0}:${B[k]}{rr - 1}'
        g = lambda body: f'=IF({b("src")}="","",{body})'
        it = b('item')
        f = {'src': f'=IFERROR(MATCH({p},sd_rank,0),"")'}
        for k in ('key', 'item', 'ym', 't', 'qty', 'amt'):
            f[k] = g(f'INDEX(sd_{k},{b("src")})')
        f['date'] = g(f'INT({b("key")}/1E9)+40000')
        if p == 1:
            f['qb'] = g(f'INDEX(st_q0,{it})')
            f['avgp'] = g(f'INDEX(st_p0,{it})')
        else:
            f['qb'] = g(f'IFERROR(LOOKUP(2,1/({above("item")}={it}),{above("qa")}),INDEX(st_q0,{it}))')
            f['avgp'] = g(f'IFERROR(LOOKUP(2,1/({above("item")}={it}),{above("avg")}),INDEX(st_p0,{it}))')
        t = b('t')
        f['dq'] = g(f'IF({t}=1,{b("qty")},IF({t}=5,{b("qty")}-{b("qb")},-{b("qty")}))')
        f['qa'] = g(f'{b("qb")}+{b("dq")}')
        f['avg'] = g(f'IF({t}<>1,{b("avgp")},IF({b("qa")}>0.0001,({b("qb")}*{b("avgp")}+{b("amt")})/{b("qa")},'
                     f'IF({b("qty")}>0,{b("amt")}/{b("qty")},{b("avgp")})))')
        f['cost'] = g(f'IF(AND({t}>=2,{t}<=4),{b("qty")}*{b("avgp")},0)')
        f['adjval'] = g(f'IF({t}=5,{b("dq")}*{b("avgp")},0)')
        for k, v in f.items():
            helper(ws, rr, B[k], v)
    for k in B.m:
        B.nm(k)


# ===================================================================================== 月度底稿
MDc = Cols(MD, 'md', NM)
DTH = 'DT'                 # 期初待摊 helper block placed after the month columns


def build_md(ws, r):
    C = MDc
    C.reset()
    ws['A1'] = '月度底稿（隐藏）：从开账月起每个月一行（60 个月）：利润表每一行、现金流量、税费测算、资产负债表的变动'
    keys = ['j', 'seq', 'ym', 'y', 'm', 'd1', 'd2',
            'g_qty', 'd_qty', 'ret', 'g_amt', 'd_amt', 'disc_rb', 'disc_ga', 'sp_amt', 'rev',
            'g_cost', 'd_cost', 'loss', 'sp_cost', 'sp_loss', 'gift', 'cogs', 'gp']
    keys += [f'a{i}' for i in range(len(TAX_KINDS))]
    keys += ['sb_sales', 'sb_out', 'sb_in', 'sb_xfer', 'sb_vat', 'sb_sur', 'f_sales', 'f_out', 'f_in', 'f_vat', 'f_sur',
             'e_taxable', 'e_out', 'e_in', 'e_xfer', 'e_cp', 'e_vat', 'e_cr', 'e_sur',
             't_vat', 't_sur', 't_stamp', 't_prop', 't_union', 't_other', 't_tot', 't_cit', 'wage_acc']
    keys += [f'i{i}' for i in range(len(PL_ITEMS))]
    keys += [f'x{i}' for i in range(len(EXP_ITEMS))]
    keys += ['fin', 'exp_tot', 'op', 'oth_inc', 'op_inc', 'op_exp', 'profit', 'net',
             'am_all', 'am_ast', 'am_exp', 'exp_paid', 'ast_paid', 'new_paid', 'wage_paid', 'tax_paid',
             'cf_sale', 'cf_oin', 'cf_buy', 'cf_staff', 'cf_tax', 'cf_oout', 'cf_new', 'cf_ast', 'cf_iin', 'cf_iout', 'cf_lin', 'cf_lout', 'cf_x',
             'cf_net', 'cash', 'ga_amt', 'ga_due', 'ga_self', 'yyk', 'fee', 'dk', 'ck', 'hx', 'yf', 'ohx', 'oyf', 'dzh', 'pend', 'jh_in', 'jh_vat',
             'sp_in', 'oil_v', 'sp_v']
    for k in keys:
        head(ws, 5, C.add(k), k, helper=True)
    dt0 = C.i + 1                                     # 期初待摊 block: one row per 期初待摊 line
    dtc = {k: CL(dt0 + n) for n, k in enumerate(['amt', 'item', 's', 'e', 'mon', 'tail'])}
    for k, cl in dtc.items():
        head(ws, 5, cl, 'dt_' + k, helper=True)
    for i in range(N_DT):
        rr = D0 + i
        amt = f'N(INDEX({r.dt("amt")},{i + 1}))'
        mo = f'MAX(1,ROUND(N(INDEX({r.dt("months")},{i + 1})),0))'
        helper(ws, rr, dtc['amt'], f'={amt}')
        helper(ws, rr, dtc['item'], f'=INDEX({r.dt("item")},{i + 1})&""')
        helper(ws, rr, dtc['s'], f'=IF({dtc["amt"]}{rr}=0,0,开账序)')
        helper(ws, rr, dtc['e'], f'=IF({dtc["amt"]}{rr}=0,0,开账序+{mo}-1)')
        helper(ws, rr, dtc['mon'], f'=IF({dtc["amt"]}{rr}=0,0,ROUND({dtc["amt"]}{rr}/{mo},2))')
        helper(ws, rr, dtc['tail'], f'=IF({dtc["amt"]}{rr}=0,0,{dtc["amt"]}{rr}-{mo}*{dtc["mon"]}{rr})')
    dtr = lambda k: f'${dtc[k]}${D0}:${dtc[k]}${D0 + N_DT - 1}'
    for k in ('amt', 's', 'e', 'mon', 'tail'):
        nm(f'mdt_{k}', loc(MD, dtc[k], D0, D0 + N_DT - 1))
    zj, fy, ga, jh, spj, tz, sb = r.zj, r.fy, r.ga, r.jh, r.spj, r.tz, r.sb
    for j in range(NM):
        rr = mrow(j)
        c = lambda k: f'{C[k]}{rr}'
        ym = c('ym')
        sq = c('seq')
        zym = f'{zj("ym")},{ym},{zj("ok")},1'
        f = {'j': j, 'seq': f'=开账序+{j}', 'ym': f'=INT({sq}/12)*100+MOD({sq},12)+1', 'y': f'=INT({sq}/12)', 'm': f'=MOD({sq},12)+1',
             'd1': f'=DATE({c("y")},{c("m")},1)', 'd2': f'=EOMONTH({c("d1")},0)',
             'g_qty': f'=SUMIFS(rd_qty,rd_ym,{ym},rd_kind,1)', 'd_qty': f'=SUMIFS(rd_qty,rd_ym,{ym},rd_kind,2)',
             'ret': f'=SUMIFS(rd_ret,rd_ym,{ym})', 'g_amt': f'=SUMIFS(rd_amt,rd_ym,{ym},rd_kind,1)', 'd_amt': f'=SUMIFS(rd_amt,rd_ym,{ym},rd_kind,2)',
             'disc_rb': f'=SUMIFS(rd_disc,rd_ym,{ym})', 'disc_ga': f'=SUMIFS({ga("disc")},{ga("ym")},{ym},{ga("ok")},1)',
             'sp_amt': f'=SUMIFS(sd_amt,sd_ym,{ym},sd_t,2)',
             'rev': f'={c("g_amt")}+{c("d_amt")}+{c("sp_amt")}-{c("disc_rb")}-{c("disc_ga")}',
             'g_cost': f'=SUMIFS(rd_cost,rd_ym,{ym},rd_kind,1)', 'd_cost': f'=SUMIFS(rd_cost,rd_ym,{ym},rd_kind,2)',
             'loss': f'=-SUMIFS(pdd_adjval,pdd_ym,{ym})', 'sp_cost': f'=SUMIFS(ss_cost,ss_ym,{ym},ss_t,2)',
             'sp_loss': f'=SUMIFS(ss_cost,ss_ym,{ym},ss_t,4)-SUMIFS(ss_adjval,ss_ym,{ym},ss_t,5)',
             'gift': f'=SUMIFS(ss_cost,ss_ym,{ym},ss_t,3)',
             'cogs': f'={c("g_cost")}+{c("d_cost")}+{c("loss")}+{c("sp_cost")}+{c("sp_loss")}', 'gp': f'={c("rev")}-{c("cogs")}'}
        for i, kd in enumerate(TAX_KINDS):
            f[f'a{i}'] = (f'=SUMIFS({zj("out")},{zj("type")},"税费",{zj("tax")},"{kd}",{zj("bym")},{ym},{zj("ok")},1)'
                          f'-SUMIFS({zj("inc")},{zj("type")},"税费",{zj("tax")},"{kd}",{zj("bym")},{ym},{zj("ok")},1)')
        for k, src in (('sb_sales', 'sales'), ('sb_out', 'out_tax'), ('sb_in', 'in_tax'), ('sb_xfer', 'xfer'), ('sb_vat', 'vat'),
                       ('sb_sur', 'sur'), ('f_sales', 'f_sales'), ('f_out', 'f_out'), ('f_in', 'f_in'), ('f_vat', 'f_vat'), ('f_sur', 'f_sur')):
            f[k] = f'=SUMIFS({sb(src)},{sb("ym")},{ym})'
        f['e_taxable'] = f'=IF({c("f_sales")}>0,{c("sb_sales")},IF(未申报计税=1,ROUND({c("rev")}/(1+税率),2),0))'
        f['e_out'] = f'=IF({c("f_out")}>0,{c("sb_out")},ROUND({c("e_taxable")}*税率,2))'
        f['e_in'] = f'=IF({c("f_in")}>0,{c("sb_in")},SUMIFS({jh("vat")},{jh("ym")},{ym},{jh("ok")},1))'
        f['e_xfer'] = f'={c("sb_xfer")}'
        f['e_cp'] = '=期初留抵' if j == 0 else f'={C["e_cr"]}{rr - 1}'
        f['e_vat'] = f'=IF({c("f_vat")}>0,{c("sb_vat")},MAX(0,{c("e_out")}-{c("e_in")}+{c("e_xfer")}-{c("e_cp")}))'
        f['e_cr'] = f'=MAX(0,{c("e_cp")}+{c("e_in")}-{c("e_xfer")}-{c("e_out")}+{c("e_vat")})'
        f['e_sur'] = f'=IF({c("f_sur")}>0,{c("sb_sur")},ROUND({c("e_vat")}*附加率,2))'
        ti = lambda kd: c(f'a{TAX_KINDS.index(kd)}')
        f['t_vat'] = f'=IF(估算口径=1,{c("e_vat")},{ti("增值税")})'
        f['t_sur'] = f'=IF(估算口径=1,{c("e_sur")},{ti("附加税费")})'
        f['t_stamp'] = f'={ti("印花税")}'
        f['t_prop'] = f'={ti("房产税土地使用税")}'
        f['t_union'] = f'={ti("工会经费")}'
        f['t_other'] = f'={ti("其他税费")}+{ti("个人所得税")}'
        f['t_tot'] = '=' + '+'.join(c(k) for k in ('t_vat', 't_sur', 't_stamp', 't_prop', 't_union', 't_other'))
        f['t_cit'] = f'={ti("企业所得税")}'
        f['wage_acc'] = f'=SUMIFS({r.emp("wage")},{r.emp("s")},"<="&{sq},{r.emp("e")},">="&{sq})'
        for i, it in enumerate(PL_ITEMS):
            am = (f'SUMIFS({zj("mon")},{zj("item")},"{it}",{zj("s")},"<="&{sq},{zj("e")},">="&{sq})'
                  f'+SUMIFS({zj("tail")},{zj("item")},"{it}",{zj("e")},{sq})'
                  f'+SUMIFS({fy("mon")},{fy("item")},"{it}",{fy("s")},"<="&{sq},{fy("e")},">="&{sq})'
                  f'+SUMIFS({fy("tail")},{fy("item")},"{it}",{fy("e")},{sq})'
                  f'+SUMIFS({dtr("mon")},{dtr("item")},"{it}",{dtr("s")},"<="&{sq},{dtr("e")},">="&{sq})'
                  f'+SUMIFS({dtr("tail")},{dtr("item")},"{it}",{dtr("e")},{sq})')
            inc = (f'SUMIFS({zj("inc")},{zj("type")},"其他收入",{zj("item")},"{it}",{zym})'
                   f'-SUMIFS({zj("out")},{zj("type")},"其他收入",{zj("item")},"{it}",{zym})')
            f[f'i{i}'] = f'={am}-({inc})'
        pi = lambda it: c(f'i{PL_ITEMS.index(it)}')
        for i, it in enumerate(EXP_ITEMS):
            v = pi(it)
            if it == '人工工资':
                v += f'+{c("wage_acc")}'
            elif it == '赠品促销':
                v += f'+{c("gift")}'
            elif it == '本站自用油':
                v += f'+{c("ga_self")}'
            f[f'x{i}'] = '=' + v
        f['fin'] = f'={pi("手续费")}+{c("fee")}+{pi("利息收入")}'
        f['exp_tot'] = '=' + '+'.join(c(f'x{i}') for i in range(len(EXP_ITEMS))) + f'+{c("fin")}'
        f['op'] = f'={c("gp")}-{c("t_tot")}-{c("exp_tot")}'
        f['oth_inc'] = f'=-{pi("其他收入")}'
        tzs = lambda ti_: f'SUMIFS({tz("amt")},{tz("t_i")},{ti_},{tz("ym")},{ym},{tz("ok")},1)'
        f['op_inc'] = f'=-{pi("营业外收入")}+{c("ck")}+{c("yf")}+{c("oyf")}'
        f['op_exp'] = f'={pi("营业外支出")}+{c("dk")}+{c("hx")}+{c("ohx")}'
        f['profit'] = f'={c("op")}+{c("oth_inc")}+{c("op_inc")}-{c("op_exp")}'
        f['net'] = f'={c("profit")}-{c("t_cit")}'
        f['am_all'] = (f'=SUMIFS({zj("mon")},{zj("s")},"<="&{sq},{zj("e")},">="&{sq})+SUMIFS({zj("tail")},{zj("e")},{sq})'
                       f'+SUMIFS({fy("mon")},{fy("s")},"<="&{sq},{fy("e")},">="&{sq})+SUMIFS({fy("tail")},{fy("e")},{sq})'
                       f'+SUMIFS({dtr("mon")},{dtr("s")},"<="&{sq},{dtr("e")},">="&{sq})+SUMIFS({dtr("tail")},{dtr("e")},{sq})')
        f['am_ast'] = (f'=SUMIFS({zj("mon")},{zj("type")},"资产购置",{zj("s")},"<="&{sq},{zj("e")},">="&{sq})'
                       f'+SUMIFS({zj("tail")},{zj("type")},"资产购置",{zj("e")},{sq})'
                       f'+SUMIFS({fy("mon")},{fy("type")},"资产购置",{fy("s")},"<="&{sq},{fy("e")},">="&{sq})'
                       f'+SUMIFS({fy("tail")},{fy("type")},"资产购置",{fy("e")},{sq})')
        f['am_exp'] = f'={c("am_all")}-{c("am_ast")}'
        zt = lambda t, col_: f'SUMIFS({zj(col_)},{zj("type")},"{t}",{zym})'
        fyt = lambda t: f'SUMIFS({fy("amt")},{fy("type")},"{t}",{fy("ym")},{ym},{fy("ok")},1)'
        f['exp_paid'] = f'={zt("费用", "out")}-{zt("费用", "inc")}+{fyt("费用")}'
        f['ast_paid'] = f'={zt("资产购置", "out")}-{zt("资产购置", "inc")}+{fyt("资产购置")}'
        f['new_paid'] = f'={zt("新站项目", "out")}-{zt("新站项目", "inc")}+{fyt("新站项目")}'
        f['wage_paid'] = f'={zt("发工资", "out")}-{zt("发工资", "inc")}'
        f['tax_paid'] = f'={zt("税费", "out")}-{zt("税费", "inc")}'
        zc = lambda g, col_: f'SUMIFS({zj(col_)},{zj("cf")},"{g}",{zym})'
        f['cf_sale'] = f'={zc("销售", "inc")}-{zc("销售", "out")}'
        f['cf_oin'] = f'={zc("其他", "inc")}'
        f['cf_buy'] = f'={zc("采购", "out")}-{zc("采购", "inc")}'
        f['cf_staff'] = f'={zc("职工", "out")}-{zc("职工", "inc")}'
        f['cf_tax'] = f'={zc("税费", "out")}-{zc("税费", "inc")}'
        f['cf_oout'] = f'={zc("其他", "out")}'
        f['cf_new'] = f'={zc("新站", "out")}-{zc("新站", "inc")}'
        f['cf_ast'] = f'={zc("资产", "out")}-{zc("资产", "inc")}'
        f['cf_iin'] = f'={zc("投资人", "inc")}'
        f['cf_iout'] = f'={zc("投资人", "out")}'
        f['cf_lin'] = f'={zc("借款", "inc")}'
        f['cf_lout'] = f'={zc("借款", "out")}'
        f['cf_x'] = (f'=SUMIFS({zj("inc")},{zj("type")},"内部转款",{zj("peer_i")},0,{zym})'
                     f'-SUMIFS({zj("out")},{zj("type")},"内部转款",{zj("peer_i")},0,{zym})')
        f['cf_net'] = (f'={c("cf_sale")}+{c("cf_oin")}-{c("cf_buy")}-{c("cf_staff")}-{c("cf_tax")}-{c("cf_oout")}-{c("cf_new")}'
                       f'-{c("cf_ast")}+{c("cf_iin")}-{c("cf_iout")}+{c("cf_lin")}-{c("cf_lout")}+{c("cf_x")}')
        f['cash'] = f'=账户期初合计+{c("cf_net")}' if j == 0 else f'={C["cash"]}{rr - 1}+{c("cf_net")}'
        f['ga_amt'] = f'=SUMIFS({ga("amt")},{ga("ym")},{ym},{ga("ok")},1)'
        f['ga_due'] = f'=SUMIFS({ga("due")},{ga("ym")},{ym},{ga("ok")},1)'
        f['ga_self'] = f'=SUMIFS({ga("due")},{ga("ym")},{ym},{ga("ok")},1,{ga("ckind")},{KIND_SELF})'
        f['yyk'] = f'={zt("营业款", "inc")}-{zt("营业款", "out")}+{c("fee")}'
        f['fee'] = f'={zt("营业款", "fee")}'
        f['dk'] = '=' + tzs(1)
        f['ck'] = '=' + tzs(2)
        f['hx'] = '=' + tzs(3)
        f['yf'] = '=' + tzs(4)
        f['ohx'] = '=' + tzs(5)
        f['oyf'] = '=' + tzs(6)
        f['dzh'] = (f'={c("g_amt")}+{c("d_amt")}-{c("disc_rb")}+{c("sp_amt")}-{c("ga_amt")}-{c("yyk")}-{c("dk")}+{c("ck")}')
        jhu = lambda col_, crit: f'SUMIFS({jh(col_)},{jh(crit)},0,{jh("ym")},{ym},{jh("ok")},1)'
        f['pend'] = (f'=SUMIFS({zj("pend")},{zj("ym")},{ym})+SUMIFS({ga("due")},{ga("ym")},{ym},{ga("ok")},1,{ga("cus_i")},0)'
                     f'-{jhu("oil", "sup_i")}-{jhu("other", "sup_i")}-{jhu("frt", "frt_i")}-{jhu("wb", "wb_i")}'
                     f'-SUMIFS({spj("amt")},{spj("type")},"进货",{spj("sup_i")},0,{spj("ym")},{ym},{spj("ok")},1)'
                     f'-SUMIFS({fy("amt")},{fy("party_i")},0,{fy("ym")},{ym},{fy("ok")},1)-{c("cf_x")}')
        f['jh_in'] = f'=SUMIFS(jd_share,jd_ym,{ym})'
        f['jh_vat'] = f'=SUMIFS({jh("vat")},{jh("ym")},{ym},{jh("ok")},1)'
        f['sp_in'] = f'=SUMIFS(sd_amt,sd_ym,{ym},sd_t,1)'
        f['oil_v'] = f'={c("jh_in")}-{c("g_cost")}-{c("d_cost")}-{c("loss")}'
        f['sp_v'] = f'={c("sp_in")}-{c("sp_cost")}-{c("sp_loss")}-{c("gift")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)


# ===================================================================================== 往来底稿
WDc = Cols(WD, 'wd', N_WL)


def party_bal(r, p, T, which):
    """h (货款、挂账) or o (其他往来) balance of 往来单位 p (index expression) at date T"""
    zj, ga, jh, spj, fy, tz = r.zj, r.ga, r.jh, r.spj, r.fy, r.tz
    if which == 'h':
        zt = lambda t, col_: f'SUMIFS({zj(col_)},{zj("party_i")},{p},{zj("type")},"{t}",{zj("date")},"<="&{T},{zj("ok")},1)'
        jhp = lambda col_, crit: f'SUMIFS({jh(col_)},{jh(crit)},{p},{jh("date")},"<="&{T},{jh("ok")},1)'
        tzp = lambda ti: f'SUMIFS({tz("amt")},{tz("party_i")},{p},{tz("t_i")},{ti},{tz("date")},"<="&{T},{tz("ok")},1)'
        return (f'SUMIFS({ga("due")},{ga("cus_i")},{p},{ga("date")},"<="&{T},{ga("ok")},1)'
                f'-SUMIFS({ga("due")},{ga("cus_i")},{p},{ga("date")},"<="&{T},{ga("ok")},1,{ga("ckind")},{KIND_SELF})'
                f'-({zt("收款", "inc")}-{zt("收款", "out")})+({zt("付款", "out")}-{zt("付款", "inc")})'
                f'-{jhp("oil", "sup_i")}-{jhp("other", "sup_i")}-{jhp("frt", "frt_i")}-{jhp("wb", "wb_i")}'
                f'-SUMIFS({spj("amt")},{spj("sup_i")},{p},{spj("type")},"进货",{spj("date")},"<="&{T},{spj("ok")},1)'
                f'-SUMIFS({fy("amt")},{fy("party_i")},{p},{fy("date")},"<="&{T},{fy("ok")},1)-{tzp(3)}+{tzp(4)}')
    zt = lambda col_: f'SUMIFS({zj(col_)},{zj("party_i")},{p},{zj("type")},"往来",{zj("date")},"<="&{T},{zj("ok")},1)'
    tzp = lambda ti: f'SUMIFS({tz("amt")},{tz("party_i")},{p},{tz("t_i")},{ti},{tz("date")},"<="&{T},{tz("ok")},1)'
    return f'{zt("out")}-{zt("inc")}-{tzp(5)}+{tzp(6)}'


def build_wd(ws, r):
    C = WDc
    C.reset()
    ws['A1'] = '往来底稿（隐藏）：每个往来单位：货款、挂账（h，正＝对方欠我们）和其他往来（o）在首页月末、年初的余额'
    for k, h in [('name', '名称'), ('kind', '类型序'), ('h0', '年初货款'), ('o0', '年初其他'), ('h1', '月末货款'), ('o1', '月末其他'),
                 ('act', '有发生')]:
        head(ws, 5, C.add(k), h, helper=True)
    for i in range(1, N_WL + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        e = lambda k: r.cell(WL, WLc[k], er)
        c = lambda k: f'{C[k]}{rr}'
        first = f'IFERROR(MATCH({c("name")},{r.wl("name")},0),0)={i}'           # duplicate names: only the first one counts
        g = lambda body: f'=IF({c("name")}="",0,IF(NOT({first}),0,{body}))'
        h_open = f'N({e("ar0")})-N({e("ap0")})'
        o_open = f'N({e("oar0")})-N({e("oap0")})'
        f = {'name': f'={e("name")}&""', 'kind': f'=N({e("kind_i")})',
             'h0': g(f'{h_open}+{party_bal(r, i, "年初点末", "h")}'), 'o0': g(f'{o_open}+{party_bal(r, i, "年初点末", "o")}'),
             'h1': g(f'{h_open}+{party_bal(r, i, "月末", "h")}'), 'o1': g(f'{o_open}+{party_bal(r, i, "月末", "o")}'),
             'act': f'=IF(AND(ABS({c("h0")})<0.005,ABS({c("o0")})<0.005,ABS({c("h1")})<0.005,ABS({c("o1")})<0.005),0,1)'}
        for k, v in f.items():
            helper(ws, rr, C[k], v, MONEY if k in ('h0', 'o0', 'h1', 'o1') else None)
    for k in C.m:
        C.nm(k)


def wd_sum(which, cls, sign):
    """sum over parties of a balance class: which h0/o0/h1/o1, cls = list of 往来类型 indexes, sign +1 = positive part, -1 = negative part"""
    parts = []
    for k in cls:
        crit = '">0"' if sign > 0 else '"<0"'
        parts.append(f'SUMIFS(wd_{which},wd_kind,{k},wd_{which},{crit})')
    s = '+'.join(parts)
    return s if sign > 0 else f'-({s})'


# ===================================================================================== 查询底稿
CXc = Cols(CXD, 'cx', max(N_ZJ, N_GA, N_FY))


def build_cx(ws, r):
    """running counts (k-th matching row = MATCH(k, count, 0)) for the lists; 挂账对账 selections come from that sheet (选客户序, 对账起, 对账止)"""
    C = CXc
    C.reset()
    ws['A1'] = '查询底稿（隐藏）：清单用的累计计数（第 k 个＝MATCH(k,累计,0)）'
    keys = ['ga', 'zj', 'tz', 'amz', 'amf', 'jd', 'pd', 'wd', 'lb']
    for k in keys:
        head(ws, 5, C.add(k), k, helper=True)
    ga, zj, tz, fy = r.ga, r.zj, r.tz, r.fy
    for i in range(1, max(N_ZJ, N_GA, N_FY) + 1):
        rr = D0 + i - 1
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        c = lambda k: f'{C[k]}{rr}'
        er = R0 + i - 1
        if i <= N_GA:
            e = lambda k: r.cell(GA, GAc[k], er)
            helper(ws, rr, C['ga'], f'={prev("ga")}+IF(AND(选客户序>0,N({e("ok")})=1,N({e("cus_i")})=选客户序,N({e("date")})>=对账起,'
                                    f'N({e("date")})<=对账止),1,0)')
        if i <= N_ZJ:
            e = lambda k: r.cell(ZJ, ZJc[k], er)
            helper(ws, rr, C['zj'], f'={prev("zj")}+IF(AND(选客户序>0,N({e("ok")})=1,N({e("party_i")})=选客户序,'
                                    f'OR({e("type")}="收款",{e("type")}="付款"),N({e("date")})>=对账起,N({e("date")})<=对账止),1,0)')
            helper(ws, rr, C['amz'], f'={prev("amz")}+IF(OR(N({e("am")})>1,AND(N({e("am")})>0,{e("type")}="资产购置")),1,0)')
        if i <= N_TZ:
            e = lambda k: r.cell(TZ, TZc[k], er)
            helper(ws, rr, C['tz'], f'={prev("tz")}+IF(AND(选客户序>0,N({e("ok")})=1,N({e("party_i")})=选客户序,N({e("t_i")})>=3,'
                                    f'N({e("t_i")})<=4,N({e("date")})>=对账起,N({e("date")})<=对账止),1,0)')
        if i <= N_FY:
            e = lambda k: r.cell(FY, FYc[k], er)
            helper(ws, rr, C['amf'], f'={prev("amf")}+IF(OR(N({e("am")})>1,AND(N({e("am")})>0,{e("type")}="资产购置")),1,0)')
        if i <= N_JH:
            helper(ws, rr, C['jd'], f'={prev("jd")}+IF(AND(INDEX(jd_ok,{i})=1,INT(INDEX(jd_ym,{i})/100)=选年),1,0)')
        if i <= N_PD:
            helper(ws, rr, C['pd'], f'={prev("pd")}+IF(AND(INDEX(pdd_ok,{i})=1,INT(INDEX(pdd_ym,{i})/100)=选年),1,0)')
        if i <= N_WL:
            helper(ws, rr, C['wd'], f'={prev("wd")}+IF(INDEX(wd_act,{i})=1,1,0)')
        if i <= N_LB:
            helper(ws, rr, C['lb'], f'={prev("lb")}+IF({r.cell(LB, LBc["typ_u"], er)}="营业款",1,0)')
    for k in keys:
        n = {'ga': N_GA, 'zj': N_ZJ, 'tz': N_TZ, 'amz': N_ZJ, 'amf': N_FY, 'jd': N_JH, 'pd': N_PD, 'wd': N_WL, 'lb': N_LB}[k]
        nm(f'cx_{k}', loc(CXD, C[k], D0, D0 + n - 1))
