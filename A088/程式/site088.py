"""A088 report book: 工地1..工地12 (each one site in the format of her 「泉惠工地费用」 sheet = the 挂靠单位's settlement for the site:
一、销售额 (each contract's invoices, received / not received) 二、应交税金 三、管理费 四、代垫费用 五、收到销售货款 六、应扣款项 七、应收销售款
八、实际应收款, plus 九、挂靠单位还欠我们 十、工地成本费用 (by 成本分类) 十一、工地毛利; columns 本月数, 本年累计数, 开账以来) and 工地汇总.
Every 工地 sheet has its own picks (工地: empty = the k-th site; 挂靠单位: empty = all of the site; 年 / 月: empty = 首页's). The lines
stack: 一 has two lines per contract (at most 20, the rest in one pair), 十 one line per 成本分类 used; the visible grid works out
which line each row is (a hidden table holds every possible line: label, 栏次, three values)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase088 import *
from ledger088 import site_cost

NSL = 20                    # contract slots per site sheet (the rest go in one pair of lines)
FIX = [('h2', '二、应交税金'), ('vat', '其中：应交增值税'), ('fj', '　　　应交附加税'), ('yh', '　　　应交印花税'), ('qs', '　　　应交企业所得税'),
       ('yj', '　　　预缴企业所得税'), ('sl', '　　　其他应交税费-水利基金'),
       ('h3', '三、管理费'), ('gl', '其中：挂靠管理费'), ('qt', '　　　其他费用'),
       ('h4', '四、代垫费用'), ('d1', '其中：代垫成本费用'), ('d2', '　　　代垫税金'), ('d3', '　　　代垫其他费用'),
       ('h5', '五、收到销售货款'), ('r1', '其中：银行存款收本期销售额'), ('r2', '　　　银行存款收上期销售额'),
       ('h6', '六、应扣款项'), ('k1', '其中：管理费'), ('k2', '　　　其他应扣款（应交税金＋代垫费用）'),
       ('h7', '七、应收销售款'), ('s1', '其中：本期应收销售款'), ('s2', '　　　上期应收销售款'), ('s3', '　　　本期收回上期销售款'),
       ('h8', '八、实际应收款'),
       ('h9', '九、挂靠单位还欠我们（这个工地，八＋转入－转回＋其他）'), ('t1', '其中：我方转入'), ('t2', '　　　已转回我方'),
       ('t3', '　　　其他（业主付给我们、业主代付、挂靠单位其他收支）')]
FIXK = [k for k, _ in FIX]
NF = len(FIX)
T_SLOT0 = 2                                 # table row of the first contract line
T_FIX0 = T_SLOT0 + 2 * (NSL + 1)            # table row of the first fixed line
T_H10 = T_FIX0 + NF
T_CAT0 = T_H10 + 1
T_FEE = T_CAT0 + NK
T_H11 = T_FEE + 1
NT = T_H11 + 2                              # table rows (毛利, 毛利率, 开工累计毛利 at T_H11..T_H11+2)
PMAX = NT                                   # grid rows
G0 = 7                                      # first grid row
TBL = 'P'                                   # hidden table: P label, Q 栏次, R S T values
LOC = 'J'                                   # local cells: J label, K value


def build_site(ws, r, k):
    x, z, w, y = r.xx, r.zj, r.wt, r.yf
    t = ws.title
    loc_rows = {}
    items = []

    def L(name):
        return f'$K${loc_rows[name]}'

    def add(name, f, fmt=INT):
        loc_rows[name] = 2 + len(items)
        items.append((name, f, fmt))
    add('s_raw', f'=IF(TRIM($H$3&"")="",IFERROR(MATCH({k},sd_kn,0),0),IFERROR(MATCH({esc_(tr_("$H$3"))},sd_name,0),-1))')
    add('h', f'=IF(TRIM($H$4&"")="",0,IFERROR(MATCH({esc_(tr_("$H$4"))},kd_name,0),-1))')
    add('s', f'=IF(OR({L("s_raw")}<=0,{L("h")}<0),0,{L("s_raw")})')
    add('y', '=IF(ISNUMBER($H$5),INT($H$5),年份)')
    add('m', f'=IF(ISNUMBER($H$6),MAX(1,MIN(12,INT($H$6))),IF({L("y")}=年份,月份,12))')
    add('m1', f'=EOMONTH(DATE({L("y")},{L("m")},1),0)', DATE)
    add('m0', f'=MAX(DATE({L("y")},{L("m")},1)-1,开账前)', DATE)
    add('y0', f'=MAX(DATE({L("y")},1,1)-1,开账前)', DATE)
    add('o0', '=开账前', DATE)
    add('hc', f'=IF({L("h")}>0,{L("h")},">=0")', GEN)
    add('hacc', f'=IF({L("h")}>0,{HOFF}+{L("h")},">{HOFF}")', GEN)
    add('hhh', f'=IF({L("h")}>0,{L("h")},">0")', GEN)
    s, h = L('s'), L('h')
    add('nc', f'=IF({s}=0,0,IF({h}>0,COUNTIFS(hd_site_i,{s},hd_host_i,{h},hd_ok,1),COUNTIFS(hd_site_i,{s},hd_ok,1)))')
    add('nh', f'=IF({s}=0,0,COUNTIFS(hd_site_i,{s},hd_pf,1))')
    add('ncs', f'=MIN({L("nc")},{NSL})')
    add('L1', f'=1+2*{L("ncs")}+IF({L("nc")}>{NSL},2,0)')
    add('nk', '=0')                                    # set below (needs the category block)
    add('A', f'={L("L1")}+{NF}')
    add('Bend', f'={L("A")}+1+{L("nk")}+1')
    add('C', f'={L("Bend")}+3')
    hcrit, hacc, hhh = L('hc'), L('hacc'), L('hhh')
    starts = [L('m0'), L('y0'), L('o0')]
    e1 = L('m1')
    # ---- the contract slots (rows G0.., columns from W): c, name, I/R/W at m0 y0 m1, the opening I/R; per period 已收 未收 收上期 Rc
    SL = ['c', 'nm', 'I0', 'I1', 'I2', 'Ie', 'R0', 'R1', 'R2', 'Re', 'W0', 'W1', 'W2', 'We',
          'rec0', 'rec1', 'rec2', 'unr0', 'unr1', 'unr2', 'prv0', 'prv1', 'prv2', 'rc0', 'rc1', 'rc2']
    SC = {kk: CL(CI('W') + j) for j, kk in enumerate(SL)}
    for kk in SL:
        head(ws, G0 - 1, SC[kk], kk, helper=True)
    I_d = lambda ci, d: f'SUMIFS({x("total")},{x("c_i")},{ci},{x("use")},1,{upto(x("date_u"), d)})'
    R_d = lambda ci, d: (f'SUMIFS({z("net")},{z("cls")},1,{z("c_i")},{ci},{upto(z("date_u"), d)})'
                         f'+SUMIFS({w("e_rcv")},{w("c_i")},{ci},{upto(w("date_u"), d)})')
    W_d = lambda ci, d: f'SUMIFS({w("e_wo")},{w("c_i")},{ci},{upto(w("date_u"), d)})'
    dates = [L('m0'), L('y0'), L('o0')]                 # I0 / R0 / W0 = at m0, I1.. at y0, I2.. at o0 (= the opening), Ie.. at m1
    tot_row = G0 + NSL + 1                              # totals of the selection
    for j in range(1, NSL + 2):
        rr = G0 + j - 1
        c = lambda kk: f'{SC[kk]}{rr}'
        ci = c('c')
        if j <= NSL:
            key = f'IF({h}>0,MATCH(({s}*100+{h})*1000+{j},hd_ksh,0),MATCH({s}*1000+{j},hd_ks,0))'
            f = {'c': f'=IF({j}>{L("nc")},0,IFERROR({key},0))',
                 'nm': f'=IF({ci}=0,"",INDEX(hd_name,{ci}))'}
            io, ro = f'INDEX(hd_i0,MAX(1,{ci}))', f'INDEX(hd_rc0,MAX(1,{ci}))'
            g = lambda body: f'=IF({ci}=0,0,ROUND({body},2))'
            for tag, d in zip(('0', '1', '2'), dates):
                f['I' + tag] = g(f'{io}+{I_d(ci, d)}')
                f['R' + tag] = g(f'{ro}+{R_d(ci, d)}')
                f['W' + tag] = g(W_d(ci, d))
            f['Ie'] = g(f'{io}+{I_d(ci, e1)}')
            f['Re'] = g(f'{ro}+{R_d(ci, e1)}')
            f['We'] = g(W_d(ci, e1))
        else:                                           # the rest (contracts beyond the slots): totals minus the slots
            f = {'c': f'=IF({L("nc")}>{NSL},-1,0)', 'nm': f'=IF({ci}=0,"","其余"&({L("nc")}-{NSL})&"份合同")'}
            for kk in ('I0', 'I1', 'I2', 'Ie', 'R0', 'R1', 'R2', 'Re', 'W0', 'W1', 'W2', 'We'):
                f[kk] = (f'=IF({ci}=0,0,ROUND({SC[kk]}{tot_row}-SUM({SC[kk]}{G0}:{SC[kk]}{G0 + NSL - 1}),2))')
        for p_ in range(3):
            Is, Rs, Ws = c(f'I{p_}'), c(f'R{p_}'), c(f'W{p_}')
            Ie, Re, We = c('Ie'), c('Re'), c('We')
            f[f'rec{p_}'] = f'=ROUND(MAX(0,MIN({Ie},{Re}+{We})-{Is}),2)'
            f[f'unr{p_}'] = f'=ROUND({Ie}-{Is}-{c(f"rec{p_}")},2)'
            f[f'prv{p_}'] = f'=ROUND(MIN({Re}-{Rs},MAX(0,{Is}-{Rs}-{Ws})),2)'
            f[f'rc{p_}'] = f'=ROUND({Re}-{Rs},2)'
        for kk, v in f.items():
            helper(ws, rr, SC[kk], v, None if kk == 'nm' else (INT if kk == 'c' else MONEY))
    # totals of the selection (site s, 挂靠单位 h or all)
    rr = tot_row
    i0s = f'SUMIFS(hd_i0,hd_site_i,{s},hd_host_i,{hcrit},hd_ok,1)'
    r0s = f'SUMIFS(hd_rc0,hd_site_i,{s},hd_host_i,{hcrit},hd_ok,1)'
    It = lambda d: f'{i0s}+SUMIFS({x("total")},{x("s_i")},{s},{x("ch")},{hcrit},{x("use")},1,{upto(x("date_u"), d)})'
    Rt = lambda d: (f'{r0s}+SUMIFS({z("net")},{z("cls")},1,{z("s_i")},{s},{z("ch")},{hcrit},{upto(z("date_u"), d)})'
                    f'+SUMIFS({w("e_rcv")},{w("s_i")},{s},{w("ch")},{hcrit},{upto(w("date_u"), d)})')
    Wt = lambda d: f'SUMIFS({w("e_wo")},{w("s_i")},{s},{w("ch")},{hcrit},{upto(w("date_u"), d)})'
    gt = lambda body: f'=IF({s}=0,0,ROUND({body},2))'
    helper(ws, rr, SC['nm'], '合计')
    for tag, d in zip(('0', '1', '2', 'e'), dates + [e1]):
        helper(ws, rr, SC['I' + tag], gt(It(d)), MONEY)
        helper(ws, rr, SC['R' + tag], gt(Rt(d)), MONEY)
        helper(ws, rr, SC['W' + tag], gt(Wt(d)), MONEY)
    T = lambda kk: f'${SC[kk]}${tot_row}'
    sl_sum = lambda kk: f'SUM(${SC[kk]}${G0}:${SC[kk]}${G0 + NSL})'
    # ---- categories (one per 成本分类, positional): 3 period values for the whole site, flag, running count; then the listed ones
    CA = {kk: CL(CI('W') + len(SL) + 1 + j) for j, kk in enumerate(['kn', 'v0', 'v1', 'v2', 'fl', 'cu', 'li', 'lv0', 'lv1', 'lv2'])}
    for kk, cl in CA.items():
        head(ws, G0 - 1, cl, 'cat_' + kk, helper=True)
    pr = lambda rg, p_: per(rg, starts[p_], e1)
    for q in range(1, NK + 1):
        rr = G0 + q - 1
        c = lambda kk: f'{CA[kk]}{rr}'
        helper(ws, rr, CA['kn'], f'=INDEX(lb_kc_all,{q})&""', None)
        for p_ in range(3):
            v = (f'SUMIFS({y("amt_u")},{y("s_i")},{s},{y("k_i")},{q},{pr(y("date_u"), p_)})'
                 f'-SUMIFS({z("net")},{z("cls")},3,{z("s_i")},{s},{z("k_i")},{q},{pr(z("date_u"), p_)})'
                 f'+SUMIFS({w("e_cost")},{w("s_i")},{s},{w("k_i")},{q},{pr(w("date_u"), p_)})')
            helper(ws, rr, CA[f'v{p_}'], f'=IF(OR({s}=0,{c("kn")}=""),0,ROUND({v},2))', MONEY)
        helper(ws, rr, CA['fl'], f'=IF(OR(ABS({c("v0")})>0.005,ABS({c("v1")})>0.005,ABS({c("v2")})>0.005),1,0)', INT)
        helper(ws, rr, CA['cu'], f'={"0" if q == 1 else CA["cu"] + str(rr - 1)}+{c("fl")}', INT)
        cr = f'${CA["cu"]}${G0}:${CA["cu"]}${G0 + NK - 1}'
        helper(ws, rr, CA['li'], f'=IFERROR(MATCH({q},{cr},0),0)', INT)
        for p_ in range(3):
            helper(ws, rr, CA[f'lv{p_}'], f'=IF({c("li")}=0,0,INDEX(${CA[f"v{p_}"]}${G0}:${CA[f"v{p_}"]}${G0 + NK - 1},{c("li")}))', MONEY)
    items[loc_rows['nk'] - 2] = ('nk', f'=MAX(${CA["cu"]}${G0}:${CA["cu"]}${G0 + NK - 1})', INT)
    # ---- the line table: P label, Q 栏次, R S T values
    TB = {'lab': TBL, 'no': CL(CI(TBL) + 1), 'v0': CL(CI(TBL) + 2), 'v1': CL(CI(TBL) + 3), 'v2': CL(CI(TBL) + 4)}
    for kk, cl in TB.items():
        head(ws, G0 - 1, cl, 'tbl_' + kk, helper=True)
    trow = lambda tt: G0 + tt - 1
    TV = lambda tt, p_: f'${TB["v" + str(p_)]}${trow(tt)}'
    fixrow = {kk: T_FIX0 + i for i, kk in enumerate(FIXK)}
    FV = lambda kk, p_: TV(fixrow[kk], p_)
    nL1 = L('L1')
    nfix = lambda kk: f'({nL1}+{FIXK.index(kk) + 1})'
    rows = {}
    # 一 header
    rows[1] = dict(lab='"一、销售额"',
                   no=f'IF({nL1}=1,"1",IF({nL1}=2,"1=2",IF({nL1}=3,"1=2+3","1=2+…+"&{nL1})))',
                   v=[f'ROUND({T("Ie")}-{T("I" + str(p_))},2)' for p_ in range(3)])
    for j in range(1, NSL + 2):
        sr = G0 + j - 1
        for part, word, key in ((0, '已收款', 'rec'), (1, '未收款', 'unr')):
            tt = T_SLOT0 + 2 * (j - 1) + part
            rows[tt] = dict(lab=f'IF(${SC["nm"]}${sr}="","",IF({part}=0,"其中：","　　　")&${SC["nm"]}${sr}&"开具发票销售额（{word}）")',
                            no=f'{tt}', v=[f'${SC[key + str(p_)]}${sr}' for p_ in range(3)])
    prv_tot = lambda p_: f'{sl_sum("prv" + str(p_))}'
    fx_code = {kk: i + 1 for i, kk in enumerate(FX_KEYS)}
    for kk, lab in FIX:
        tt = fixrow[kk]
        v = []
        for p_ in range(3):
            P_ = lambda rg: pr(rg, p_)
            if kk in FX_KEYS:
                v.append(f'ROUND(SUMIFS({x(kk)},{x("s_i")},{s},{x("ch")},{hcrit},{x("use")},1,{P_(x("date_u"))})'
                         f'+SUMIFS({w("e_fee")},{w("s_i")},{s},{w("ch")},{hcrit},{w("fxc")},{fx_code[kk]},{P_(w("date_u"))}),2)')
            elif kk == 'h2':
                v.append('+'.join(FV(t_, p_) for t_ in TAX_FX))
            elif kk == 'h3':
                v.append(f'{FV("gl", p_)}+{FV("qt", p_)}')
            elif kk in ('d1', 'd2', 'd3'):
                v.append(f'ROUND(-SUMIFS({z("net")},{z("acct_i")},{hacc},{z("s_i")},{s},{z("dz")},{kk[1]},{P_(z("date_u"))}),2)')
            elif kk == 'h4':
                v.append(f'{FV("d1", p_)}+{FV("d2", p_)}+{FV("d3", p_)}')
            elif kk == 'r2':
                v.append(f'ROUND({prv_tot(p_)},2)')
            elif kk == 'r1':
                v.append(f'ROUND({T("Re")}-{T("R" + str(p_))}-{FV("r2", p_)},2)')
            elif kk == 'h5':
                v.append(f'{FV("r1", p_)}+{FV("r2", p_)}')
            elif kk == 'k1':
                v.append(FV('h3', p_))
            elif kk == 'k2':
                v.append(f'{FV("h2", p_)}+{FV("h4", p_)}')
            elif kk == 'h6':
                v.append(f'{FV("k1", p_)}+{FV("k2", p_)}')
            elif kk == 's1':
                v.append(f'ROUND({TV(1, p_)}-{FV("r1", p_)}-({T("We")}-{T("W" + str(p_))}),2)')
            elif kk == 's2':
                v.append(f'ROUND({T("I" + str(p_))}-{T("R" + str(p_))}-{T("W" + str(p_))},2)')
            elif kk == 's3':
                v.append(FV('r2', p_))
            elif kk == 'h7':
                v.append(f'{FV("s1", p_)}+{FV("s2", p_)}-{FV("s3", p_)}')
            elif kk == 'h8':
                v.append(f'{FV("h5", p_)}-{FV("h6", p_)}')
            elif kk == 't1':
                v.append(f'ROUND(SUMIFS({z("hx")},{z("hh")},{hhh},{z("s_i")},{s},{z("hx")},">0",{P_(z("date_u"))}),2)')
            elif kk == 't2':
                v.append(f'ROUND(-SUMIFS({z("hx")},{z("hh")},{hhh},{z("s_i")},{s},{z("hx")},"<0",{P_(z("date_u"))}),2)')
            elif kk == 'h9':
                flow = (f'SUMIFS({z("net")},{z("acct_i")},{hacc},{z("s_i")},{s},{P_(z("date_u"))})'
                        f'-SUMIFS({z("net")},{z("peer_i")},{hacc},{z("s_i")},{s},{P_(z("date_u"))})')
                ded = f'-SUMIFS({z("net")},{z("cls")},5,{z("gh")},{hhh},{z("s_i")},{s},{P_(z("date_u"))})'
                v.append(f'ROUND({flow}-({FV("h2", p_)}+{FV("h3", p_)})+({ded}),2)')
            elif kk == 't3':
                v.append(f'ROUND({FV("h9", p_)}-({FV("h8", p_)}+{FV("t1", p_)}-{FV("t2", p_)}),2)')
            else:
                raise KeyError(kk)
        n = nfix(kk)
        sub = lambda d: f'({nL1}+{FIXK.index(kk) + 1 + d})'
        txt = {
            'h2': f'{n}&"="&{sub(1)}&"+…+"&{sub(6)}', 'h3': f'{n}&"="&{sub(1)}&"+"&{sub(2)}', 'h4': f'{n}&"="&{sub(1)}&"+"&{sub(2)}&"+"&{sub(3)}',
            'h5': f'{n}&"="&{sub(1)}&"+"&{sub(2)}', 'h6': f'{n}&"="&{sub(1)}&"+"&{sub(2)}', 'k1': f'{n}&"="&{nfix("h3")}',
            'k2': f'{n}&"="&{nfix("h2")}&"+"&{nfix("h4")}', 'h7': f'{n}&"="&{sub(1)}&"+"&{sub(2)}&"-"&{sub(3)}', 's3': f'{n}&"="&{nfix("r2")}',
            'h8': f'{n}&"="&{nfix("h5")}&"-"&{nfix("h6")}', 'h9': f'{n}&"="&{nfix("h8")}&"+"&{sub(1)}&"-"&{sub(2)}&"+"&{sub(3)}',
        }.get(kk, f'{n}&""')
        rows[tt] = dict(lab=f'"{lab}"', no=txt, v=v)
    # 十 (whole site): header, categories, the fees and taxes the 挂靠单位 work out
    nk_ = L('nk')
    n10 = f'({L("A")}+1)'
    fee_v = [f'ROUND(SUMIFS({x("fee")},{x("s_i")},{s},{x("use")},1,{pr(x("date_u"), p_)})+SUMIFS({w("e_fee")},{w("s_i")},{s},{pr(w("date_u"), p_)}),2)'
             for p_ in range(3)]
    rows[T_H10] = dict(lab='"十、工地成本费用（整个工地，不分挂靠单位）"', no=f'{n10}&"="&({n10}+1)&IF({nk_}>0,"+…+","")&IF({nk_}>0,({n10}+{nk_}+1),"")',
                       v=[f'ROUND(SUM(${CA[f"lv{p_}"]}${G0}:${CA[f"lv{p_}"]}${G0 + NK - 1})+{TV(T_FEE, p_)},2)' for p_ in range(3)])
    for q in range(1, NK + 1):
        cr = G0 + q - 1
        rows[T_CAT0 + q - 1] = dict(lab=f'IF(${CA["li"]}${cr}=0,"",IF({q}=1,"其中：","　　　")&INDEX(lb_kc_all,${CA["li"]}${cr}))',
                                    no=f'({n10}+{q})&""', v=[f'${CA[f"lv{p_}"]}${cr}' for p_ in range(3)])
    rows[T_FEE] = dict(lab=f'IF({nk_}=0,"其中：","　　　")&"管理费、税费（挂靠单位按开票额算的）"', no=f'({n10}+{nk_}+1)&""', v=fee_v)
    whole = [f'ROUND(SUMIFS({x("total")},{x("s_i")},{s},{x("use")},1,{pr(x("date_u"), p_)}),2)' for p_ in range(3)]
    n11 = f'({n10}+{nk_}+2)'
    rows[T_H11] = dict(lab='"十一、工地毛利（整个工地：销售额－成本费用）"', no=f'{n11}&""',
                       v=[f'ROUND({whole[p_]}-{TV(T_H10, p_)},2)' for p_ in range(3)])
    rows[T_H11 + 1] = dict(lab='"　　　毛利率"', no='""',
                           v=[f'IF(ABS({whole[p_]})<0.005,"",TEXT({TV(T_H11, p_)}/({whole[p_]}),"0.0%"))' for p_ in range(3)])
    cost0 = f'INDEX(sd_cost0,MAX(1,{s}))'
    i0all = f'SUMIFS(hd_i0,hd_site_i,{s},hd_ok,1)'
    rows[T_H11 + 2] = dict(lab='"　　　开工累计毛利（含开账前的开票和成本）"', no=f'({n11}+2)&""',
                           v=['""', '""', f'ROUND({i0all}+{whole[2]}-{TV(T_H10, 2)}-{cost0},2)'])
    for tt in range(1, NT + 1):
        rr = trow(tt)
        d_ = rows[tt]
        helper(ws, rr, TB['lab'], f'=IF({s}=0,"",{d_["lab"]})', None)
        helper(ws, rr, TB['no'], f'=IF({s}=0,"",{d_["no"]})', None)
        for p_ in range(3):
            helper(ws, rr, TB[f'v{p_}'], f'=IF({s}=0,0,{d_["v"][p_]})', None if tt == T_H11 + 1 else MONEY)
    # ---- the local cells
    hidden_names_local(ws, items)
    # ---- the head
    last = 'E'
    title(ws, f'=IF({s}=0,"（还没有第 {k} 个工地：在录入本【工地】加，或者在 H3 选工地）",INDEX(sd_name,{s})&"工地运营情况")', last)
    hostlab = (f'IF({h}>0,INDEX(kd_name,{h}),IF({L("nh")}=0,"（这个工地还没有合同）",IF({L("nh")}=1,'
               f'INDEX(kd_name,MAX(1,INDEX(hd_host_i,MAX(1,IFERROR(MATCH({s}*1000+1,hd_ks,0),1))))),"全部挂靠单位（"&{L("nh")}&" 家）")))')
    for rr_, a_, b_, f_ in ((2, 'A', 'B', f'"挂靠单位名称："&IF({s}=0,"",{hostlab})'),
                            (2, 'C', 'E', f'"项目名称："&IF({s}=0,"",IF(INDEX(sd_full,{s})="",INDEX(sd_name,{s}),INDEX(sd_full,{s})))'),
                            (3, 'A', 'B', f'"甲方："&IF({s}=0,"",INDEX(sd_owner,{s}))'),
                            (3, 'C', 'E', f'IF({h}<0,"✘ H4 选的挂靠单位不在【挂靠单位】表",IF({L("s_raw")}<0,"✘ H3 选的工地不在【工地】表",'
                                          f'IF({s}=0,"","合同 "&{L("nc")}&" 份"&IF({L("nc")}>{NSL},"（只列前 {NSL} 份，其余合在一起）",""))))'),
                            (4, 'A', 'B', f'"结算所属时间："&{L("y")}&"年"&TEXT({L("m")},"00")&"月"')):
        ws.merge_cells(f'{a_}{rr_}:{b_}{rr_}')
        c_ = plain(ws, rr_, a_, '=' + f_)
        c_.border = Border()
        c_.font = F_TOTAL
    plain(ws, 4, 'C', '制单日期：').font = F_TOTAL
    ws['C4'].border = Border()
    ws.merge_cells('D4:E4')
    inp(ws, 4, 'D', None, DATE_CN)
    cf_bad(ws, 'C3', 'LEFT($C$3,1)="✘"')
    heads(ws, 5, 'A', ['项目', '栏次', '本月数', '本年累计数', '开账以来'], height=22)
    ws.merge_cells('A6:E6')
    c_ = plain(ws, 6, 'A', '（本月数＝选的那个月；本年累计数＝那一年 1 月到那个月；开账以来＝开账到那个月底。挂靠单位空着＝这个工地所有挂靠单位的合计）')
    c_.font, c_.border = F_HELPER, Border()
    # the selectors (not printed)
    plain(ws, 2, 'G', '黄格选（不打印）').font = F_SECTION
    ws['G2'].border = Border()
    for rr_, lab, lst, fm in ((3, '工地（空＝第 %d 个工地）' % k, 'lb_site', None), (4, '挂靠单位（空＝全部）', 'lb_host', None),
                              (5, '年（空＝首页的）', None, '0'), (6, '月（空＝首页的）', None, '0')):
        plain(ws, rr_, 'G', lab).font = F_TOTAL
        inp(ws, rr_, 'H', None, fm)
        if lst:
            dv_list(ws, f'={lst}', f'H{rr_}')
    # ---- the grid
    for p in range(1, PMAX + 1):
        rr = G0 + p - 1
        Lv = lambda nm_: L(nm_)
        tt = (f'IF({s}=0,0,IF({p}=1,1,IF({p}<={Lv("L1")},{p},IF({p}<={Lv("A")},{T_FIX0 - 1}+({p}-{Lv("L1")}),IF({p}={Lv("A")}+1,{T_H10},'
              f'IF({p}<={Lv("A")}+1+{Lv("nk")},{T_CAT0 - 1}+({p}-{Lv("A")}-1),IF({p}={Lv("A")}+{Lv("nk")}+2,{T_FEE},'
              f'IF({p}<={Lv("C")},{T_H11}+({p}-{Lv("A")}-{Lv("nk")}-3),0))))))))')
        helper(ws, rr, 'L', f'={tt}', INT)
        t_ = f'$L{rr}'
        hdr = (f'IF({t_}=0,0,IF(OR({t_}=1,AND({t_}>={T_FIX0},{t_}<{T_H10},LEFT(INDEX(${TB["lab"]}${G0}:${TB["lab"]}${G0 + NT - 1},{t_}),1)<>"其",'
               f'LEFT(INDEX(${TB["lab"]}${G0}:${TB["lab"]}${G0 + NT - 1},{t_}),1)<>"　"),{t_}={T_H10},{t_}={T_H11}),2,1))')
        helper(ws, rr, 'M', f'={hdr}', INT)
        for colx, key, fm in (('A', 'lab', None), ('B', 'no', None), ('C', 'v0', MONEY), ('D', 'v1', MONEY), ('E', 'v2', MONEY)):
            rng_ = f'${TB[key]}${G0}:${TB[key]}${G0 + NT - 1}'
            val = f'INDEX({rng_},{t_})'
            c_ = plain(ws, rr, colx, f'=IF({t_}=0,"",{val})', fm)
            c_.border = Border()
            if colx == 'B':
                c_.alignment = Alignment(horizontal='center', vertical='center', shrink_to_fit=True)
            elif colx != 'A':
                c_.alignment = Alignment(horizontal='right', vertical='center')
    end = G0 + PMAX - 1
    rng_ = f'A{G0}:E{end}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'$M{G0}=2'], border=BORDER, fill=FILL_TOTAL, font=Font(bold=True)))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'$M{G0}=1'], border=BORDER))
    widths(ws, {'A': 50, 'B': 17, 'C': 16, 'D': 16, 'E': 16, 'F': 3, 'G': 24, 'H': 18})
    for cl in ['J', 'K', 'L', 'M'] + list(TB.values()) + list(SC.values()) + list(CA.values()):
        ws.column_dimensions[cl].hidden = True
    ws.freeze_panes = f'C{G0}'
    ws.print_title_rows = '5:5'
    landscape(ws)
    ws.page_setup.orientation = 'portrait'
    helper(ws, 1, 'L', f'={G0 - 1}+MAX(1,{L("C")})', INT)
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$E$1:$E${end},'{t}'!$L$1)"
    ROWS[f'site_{k}'] = dict(g0=G0, end=end, loc=loc_rows, tbl=TB, slots=SC, cats=CA, tot_row=tot_row, fixrow=fixrow)


def hidden_names_local(ws, items):
    for i, (name, f, fmt) in enumerate(items):
        rr = 2 + i
        helper(ws, rr, LOC, name)
        helper(ws, rr, CL(CI(LOC) + 1), f, fmt)


# ===================================================================================== 工地汇总
def build_gh(ws, r):
    last_col = 'S'
    title(ws, '工地汇总（每个工地一行；下面是每个工地按成本分类的成本费用）', last_col)
    note(ws, '每个工地一行：合同、确认产值、开票（本月、本年、累计含开账前）、收款、欠款（按开票）、成本费用（含挂靠单位按开票额算的管理费税费）、毛利（本月、本年、开账以来）、'
             '开工累计毛利（含开账前的开票和【工地】表填的开账前累计成本）。② 每个成本分类（行）× 工地（列）的成本费用，黄格选期间（本月／本年／开账以来，空着＝开账以来）。'
             '每个工地的详细表看「工地1」～「工地12」，逐笔看【工地成本明细】。', last_col, height=48)
    period_line(ws, 3, last_col, '每个工地的明细看工地1～工地12')
    S = lambda key: (lambda i, x_: f'INDEX(sd_{key},{i})')
    gpr = lambda i, x_: f'IF(ABS(INDEX(sd_Ic,{i}))<0.005,"",INDEX(sd_gpc,{i})/INDEX(sd_Ic,{i}))'
    cols = [('A', '序号', 5, INT, lambda i, x_: str(x_)), ('B', '工地', 14, None, S('name')), ('C', '状态', 6, None, S('status')),
            ('D', '合同数', 6, INT, S('nct')), ('E', '合同金额', 14, MONEY, S('camt')), ('F', '累计确认产值', 14, MONEY, S('Qm1')),
            ('G', '本月开票', 13, MONEY, S('Im')), ('H', '本年开票', 13, MONEY, S('Iy')), ('I', '累计开票\n（含开账前）', 14, MONEY, S('Im1')),
            ('J', '累计收款\n（含开账前）', 14, MONEY, S('Rm1')), ('K', '欠款\n（按开票）', 13, MONEY, S('owe_i')),
            ('L', '本月成本费用', 13, MONEY, S('costm')), ('M', '本年成本费用', 13, MONEY, S('costy')), ('N', '开账以来\n成本费用', 14, MONEY, S('costc')),
            ('O', '其中管理费税费\n（开账以来）', 14, MONEY, S('feec')), ('P', '本月毛利', 12, MONEY, S('gpm')), ('Q', '本年毛利', 12, MONEY, S('gpy')),
            ('R', '开账以来毛利', 13, MONEY, S('gpc')), ('S', '开工累计毛利', 13, MONEY, S('gpt'))]
    from report088 import listing, print_rows
    last = listing(ws, 5, NS, 'sd_k', cols, 'U', height=44, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    for colx, key in (('D', 'nct'), ('E', 'camt'), ('F', 'Qm1'), ('G', 'Im'), ('H', 'Iy'), ('I', 'Im1'), ('J', 'Rm1'), ('K', 'owe_i'), ('L', 'costm'),
                      ('M', 'costy'), ('N', 'costc'), ('O', 'feec'), ('P', 'gpm'), ('Q', 'gpy'), ('R', 'gpc'), ('S', 'gpt')):
        total(ws, 6, colx, f'=SUM(sd_{key})', INT if key == 'nct' else MONEY)
    # ② categories × sites
    top = last + 2
    section(ws, top, '② 成本费用：成本分类 × 工地（前 12 个工地；期间在右边黄格选）')
    plain(ws, top, 'Q', '期间：').font = F_TOTAL
    ws[f'Q{top}'].border = Border()
    inp(ws, top, 'R')
    dv_list(ws, '本月,本年,开账以来', f'R{top}')
    hidden_names(ws, [('汇总期前', f'=IF(TRIM($R${top}&"")="本月",月初前,IF(TRIM($R${top}&"")="本年",年初前,开账前))', DATE)], 'X', 'Y', row0=2)
    hr = top + 1
    head(ws, hr, 'A', '序号')
    head(ws, hr, 'B', '成本分类')
    NSC = 12
    scol = [CL(3 + j) for j in range(NSC)]             # C..N: the first 12 sites
    for j, cl in enumerate(scol):
        head(ws, hr, cl, f'=IFERROR(INDEX(sd_name,MATCH({j + 1},sd_k,0)),"")')
    head(ws, hr, CL(3 + NSC), '其他工地')
    head(ws, hr, CL(4 + NSC), '合计')
    ws.row_dimensions[hr].height = 30
    y, z, w = r.yf, r.zj, r.wt
    pr = lambda rg: per(rg, '汇总期前', '月末')
    tot_c = CL(4 + NSC)
    oth_c = CL(3 + NSC)
    for q in range(1, NK + 2):                          # 40 categories + the fees and taxes
        rr = hr + q
        fee = q == NK + 1
        helper(ws, rr, 'Z', (f'=INDEX(lb_kc_all,{q})&""' if not fee else '管理费、税费（按开票算）'), None)
        for j, cl in enumerate(scol + [oth_c, tot_c]):
            if cl == tot_c:
                sel = '">0"'
            elif cl == oth_c:
                sel = None
            else:
                sel = f'IFERROR(MATCH({j + 1},sd_k,0),-1)'
            if fee:
                v = lambda sv: (f'SUMIFS({r.xx("fee")},{r.xx("s_i")},{sv},{r.xx("use")},1,{pr(r.xx("date_u"))})'
                                f'+SUMIFS({w("e_fee")},{w("s_i")},{sv},{pr(w("date_u"))})')
            else:
                v = lambda sv: (f'SUMIFS({y("amt_u")},{y("s_i")},{sv},{y("k_i")},{q},{pr(y("date_u"))})'
                                f'-SUMIFS({z("net")},{z("cls")},3,{z("s_i")},{sv},{z("k_i")},{q},{pr(z("date_u"))})'
                                f'+SUMIFS({w("e_cost")},{w("s_i")},{sv},{w("k_i")},{q},{pr(w("date_u"))})')
            if cl == oth_c:
                f = f'=ROUND({v(chr(34) + ">0" + chr(34))}-SUM({CL(27)}{rr}:{CL(26 + NSC)}{rr}),2)'
            else:
                f = f'=ROUND({v(sel)},2)'
            helper(ws, rr, CL(27 + j), f, MONEY)          # hidden values from AA on
        helper(ws, rr, 'AZ', f'=IF(AND($Z{rr}<>"",ABS({CL(27 + NSC + 1)}{rr})>0.005),1,0)', INT)
        helper(ws, rr, 'BA', f'={"0" if q == 1 else "BA" + str(rr - 1)}+AZ{rr}', INT)
    nrow = NK + 1
    for q in range(1, nrow + 1):
        rr = hr + q
        helper(ws, rr, 'BB', f'=IFERROR(MATCH({q},$BA${hr + 1}:$BA${hr + nrow},0),0)', INT)
        ix = f'$BB{rr}'
        plain(ws, rr, 'A', f'=IF({ix}=0,"",{q})', INT).border = Border()
        plain(ws, rr, 'B', f'=IF({ix}=0,"",INDEX($Z${hr + 1}:$Z${hr + nrow},{ix}))').border = Border()
        for j, cl in enumerate(scol + [oth_c, tot_c]):
            src = CL(27 + j)
            plain(ws, rr, cl, f'=IF({ix}=0,"",INDEX(${src}${hr + 1}:${src}${hr + nrow},{ix}))', MONEY).border = Border()
    tr_ = hr + nrow + 1
    total(ws, tr_, 'A')
    total(ws, tr_, 'B', '合计')
    for j, cl in enumerate(scol + [oth_c, tot_c]):
        total(ws, tr_, cl, f'=ROUND(SUM({CL(27 + j)}{hr + 1}:{CL(27 + j)}{hr + nrow}),2)', MONEY)
    from report088 import lined
    lined(ws, f'A{hr + 1}:{tot_c}{hr + nrow}', f'$BB{hr + 1}>0')
    for cl in ['Z', 'AZ', 'BA', 'BB'] + [CL(27 + j) for j in range(NSC + 2)]:
        ws.column_dimensions[cl].hidden = True
    widths(ws, {'A': 5, 'B': 22, 'C': 14, 'D': 14, 'E': 16, 'F': 15, 'G': 14, 'H': 14, 'I': 15, 'J': 15, 'K': 15, 'L': 14, 'M': 14,
                'N': 15, 'O': 14, 'P': 14, 'Q': 14, 'R': 15, 'S': 15})
    ws.freeze_panes = 'C7'
    landscape(ws)
    helper(ws, 2, 'V', f'={tr_}', INT)
    ws.column_dimensions['V'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$S${tr_}"
    ROWS['gh'] = dict(list0=7, tot=6, top=top, hr=hr, tr=tr_, scol=scol, oth=oth_c, totc=tot_c, nrow=nrow)
