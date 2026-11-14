"""A109 report book, hidden 底稿 sheets (part 1).
库存底稿: A 区＝每个 SKU 一行：期初、年初、月初、月末的数量金额，本月、本年的进出，商品分析（近 3 个月出库、可卖天数、状态）；
  C 区＝每个 SKU 开账起 N_MON 个月的月度一次加权平均（所有仓库一起）：月初＋采购＝加权单价（数量 ≤ 0 按本月采购单价，再没有沿用上个月的，
  再没有用参考成本），出库成本＝出库底稿每一行加起来，调整＝调整底稿每一行加起来，月末接下个月。
仓库底稿: 每个 SKU × 每个仓库的月末数量（首页选的月份）。
出库底稿: 销售出库一行对一行：成本＝ROUND(净出库×那个 SKU 那个月的单价, 2)，店铺的主体、仓库的主体。
调整底稿: 库存调整一行对一行：期初金额、盘盈盘亏报损其他的金额（没填按单价）、调拨的金额（数量×单价，跨主体记内部往来）。
汇兑底稿: 每个资金账户、每家店铺（未结算）在 13 个时点（年初前一天、选的年份每个月末）的原币余额 B、账面人民币 K、月末汇率 R、累计重估
  A＝ROUND(B×R,2)－K（人民币项目、开账以前、没有汇率的＝0；最后记账那个月以后按最后那个月的汇率），每个月的未实现汇兑＝A 的差。"""
from rbase109 import *

GENERAL_NUM = '#,##0.00;[Red]-#,##0.00;"-"'

# ===================================================================================== 库存底稿
KB_SPEC = [('j', 'SKU'), ('ok', '有效'), ('code', '编码'), ('name', '名称'), ('catn', '类别'), ('cat_i', '类别序'), ('unit', '单位'),
           ('ref', '参考成本'), ('state', '状态(录入)'), ('oq', '期初数量'), ('oa', '期初金额'), ('qs', '年初数量'), ('as', '年初金额'),
           ('qb', '月初数量'), ('ab', '月初金额'), ('qe', '月末数量'), ('ae', '月末金额'), ('pq', '本月入库数量'), ('pa', '本月入库金额'),
           ('sq', '本月出库数量'), ('sc', '本月出库成本'), ('jq', '本月调整数量'), ('ja', '本月调整金额'), ('pqy', '本年入库数量'),
           ('pay', '本年入库金额'), ('sqy', '本年出库数量'), ('scy', '本年出库成本'), ('jqy', '本年调整数量'), ('jay', '本年调整金额'),
           ('ue', '月末单价'), ('q3', '近3月出库'), ('d3', '近3月天数'), ('avg', '日均出库'), ('sell', '可卖天数'), ('qsl', '滞销月内出库'),
           ('stat', '状态'), ('nc', '没成本的月'), ('act', '列'), ('kk', '累计')]
KB = cols_of(KB_SPEC)
KR_SPEC = [('rj', 'SKU'), ('rm', '月序'), ('pk', '键'), ('g', '要算'), ('q0', '月初数量'), ('a0', '月初金额'), ('qp', '采购数量'),
           ('ap', '采购金额'), ('qs', '净出库数量'), ('qa', '调整数量'), ('u', '加权单价'), ('cs', '出库成本'), ('aadj', '调整金额'),
           ('q1', '月末数量'), ('a1', '月末金额'), ('nc', '没成本')]
KR = cols_of(KR_SPEC, start=len(KB_SPEC) + 2)
RF_N = N_SKU * N_MON
SKU_STATS = ['缺货', '库存紧张', '滞销', '正常', '无库存', '停售']


def rf_row(j, m):
    return D0 + (j - 1) * N_MON + (m - 1)


def build_kcd(ws, r):
    ws['A1'] = (f'库存底稿（隐藏）：A 区＝每个 SKU 一行（期初、年初、月初、月末，本月、本年进出，商品分析）；C 区＝每个 SKU 开账起 {N_MON} 个月的'
                '月度一次加权平均（所有仓库一起算）')
    for k, h in KB_SPEC:
        head(ws, 5, KB[k], h, helper=True)
    for k, h in KR_SPEC:
        head(ws, 5, KR[k], h, helper=True)
    rf = lambda k: loc(ws.title, KR[k], D0, D0 + RF_N - 1)
    for j in range(1, N_SKU + 1):
        rr = D0 + j - 1
        c = lambda x: f'{KB[x]}{rr}'
        ok = c('ok')
        at = lambda col_, X: f'IF({ok}=0,0,IF({X}=0,{c("o" + col_)},INDEX({rf(col_ + "1")},{(j - 1) * N_MON}+{X})))'
        mon_ = lambda col_: f'IF(OR({ok}=0,本月序<1),0,INDEX({rf(col_)},{(j - 1) * N_MON}+本月序))'
        yr = lambda col_: f'IF({ok}=0,0,SUMIFS({rf(col_)},{rf("rj")},{j},{mrange(rf("rm"), "年起序", "末序")}))'
        last_k = lambda col_, n: (f'IF(OR({ok}=0,末序<1),0,SUMIFS({rf(col_)},{rf("rj")},{j},{rf("rm")},">="&MAX(1,末序-{n}+1),'
                                  f'{rf("rm")},"<="&末序))')
        f = {
            'j': j,
            'ok': f'=N(INDEX({r.sp("ok")},{j}))',
            'code': f'=IF({ok}=0,"",INDEX({r.sp("code")},{j})&"")',
            'name': f'=IF({ok}=0,"",INDEX({r.sp("name")},{j})&"")',
            'catn': f'=IF({ok}=0,"",INDEX({r.sp("cat")},{j})&"")',
            'cat_i': f'=IF({ok}=0,0,N(INDEX({r.sp("cat_i")},{j})))',
            'unit': f'=IF({ok}=0,"",IF(TRIM(INDEX({r.sp("unit")},{j})&"")="","件",TRIM(INDEX({r.sp("unit")},{j})&"")))',
            'ref': f'=IF({ok}=0,0,N(INDEX({r.sp("ref_u")},{j})))',
            'state': f'=IF({ok}=0,"",TRIM(INDEX({r.sp("state")},{j})&""))',
            'oq': f'=IF({ok}=0,0,SUMIFS({r.kc("sq")},{r.kc("pk")},{j * 1000},{r.kc("typ_i")},1))',
            'oa': f'=IF({ok}=0,0,SUMIFS({r.kc("sa")},{r.kc("pk")},{j * 1000},{r.kc("typ_i")},1))',
            'qs': '=' + at('q', '初序'), 'as': '=' + at('a', '初序'),
            'qb': '=' + at('q', '月初序'), 'ab': '=' + at('a', '月初序'),
            'qe': '=' + at('q', '末序'), 'ae': '=' + at('a', '末序'),
            'pq': '=' + mon_('qp'), 'pa': '=' + mon_('ap'), 'sq': '=' + mon_('qs'), 'sc': '=' + mon_('cs'),
            'jq': '=' + mon_('qa'), 'ja': '=' + mon_('aadj'),
            'pqy': '=' + yr('qp'), 'pay': '=' + yr('ap'), 'sqy': '=' + yr('qs'), 'scy': '=' + yr('cs'),
            'jqy': '=' + yr('qa'), 'jay': '=' + yr('aadj'),
            'ue': f'=IF(ABS({c("qe")})<0.000001,"",{c("ae")}/{c("qe")})',
            'q3': '=' + last_k('qs', 3),
            'd3': '=MAX(0,月末-MAX(DATE(选年,选月-2,1),开账日期)+1)',
            'avg': f'=IF({c("d3")}>0,{c("q3")}/{c("d3")},0)',
            'sell': f'=IF({c("avg")}>0,{c("qe")}/{c("avg")},"")',
            'qsl': '=' + last_k("qs", "报_滞销月数"),
            'nc': f'=IF({ok}=0,0,SUMIFS({rf("nc")},{rf("rj")},{j},{rf("rm")},"<="&末序))',
        }
        f['stat'] = (f'=IF({ok}=0,"",IF({c("state")}="停售","停售",IF({c("qe")}<=0.000001,IF({c("q3")}>0,"缺货","无库存"),'
                     f'IF(AND({c("avg")}>0,N({c("sell")})<报_紧张天数),"库存紧张",IF(AND({c("qsl")}<=0,末序>=1),"滞销","正常")))))')
        f['act'] = (f'=IF(AND({ok}=1,OR(ABS({c("qs")})>0.000001,ABS({c("as")})>0.005,ABS({c("qe")})>0.000001,'
                    f'ABS({c("ae")})>0.005,ABS({c("pqy")})>0.000001,ABS({c("pay")})>0.005,ABS({c("sqy")})>0.000001,ABS({c("jqy")})>0.000001,'
                    f'ABS({c("jay")})>0.005)),1,0)')
        f['kk'] = f'={"0" if j == 1 else KB["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, KB[k], v, None if k in ('code', 'name', 'catn', 'unit', 'state', 'stat') else
                   INT if k in ('j', 'ok', 'cat_i', 'act', 'kk', 'nc', 'd3') else '#,##0.0000' if k in ('ue', 'avg') else
                   '0.0' if k == 'sell' else MONEY)
    last_b = D0 + N_SKU - 1
    for k, _ in KB_SPEC:
        nm(f'kcd_{k}', loc(ws.title, KB[k], D0, last_b))
    # ---------------- C: roll-forward
    F = KR
    for j in range(1, N_SKU + 1):
        brow = D0 + j - 1
        for m in range(1, N_MON + 1):
            rr = rf_row(j, m)
            c = lambda x: f'{F[x]}{rr}'
            up = lambda x: f'{F[x]}{rr - 1}'
            pk = c('pk')
            sm = lambda rng_, key_rng: f'IF({c("g")}=0,0,SUMIFS({rng_},{key_rng},{pk}))'
            prev_u = (f'IF(${KB["oq"]}${brow}>0.000001,${KB["oa"]}${brow}/${KB["oq"]}${brow},0)' if m == 1 else up('u'))
            f = {
                'rj': j, 'rm': m, 'pk': j * 1000 + m,
                'g': f'=IF(OR(${KB["ok"]}${brow}=0,{m}>最后月序号),0,1)',
                'q0': f'=${KB["oq"]}${brow}' if m == 1 else f'={up("q1")}',
                'a0': f'=${KB["oa"]}${brow}' if m == 1 else f'={up("a1")}',
                'qp': '=' + sm(r.cg('qty'), r.cg('pk')),
                'ap': '=' + sm(r.cg('amt'), r.cg('pk')),
                'qs': '=' + sm(r.ck('qn'), r.ck('pk')),
                'qa': '=' + sm(r.kc('sq'), r.kc('pk')),
                'u': (f'=IF({c("q0")}+{c("qp")}>0.000001,({c("a0")}+{c("ap")})/({c("q0")}+{c("qp")}),IF({c("qp")}>0.000001,{c("ap")}/{c("qp")},'
                      f'IF({prev_u}<>0,{prev_u},${KB["ref"]}${brow})))'),
                'cs': '=' + sm('ckd_cost', 'ckd_pk'),
                'aadj': '=' + sm('tzd_lamt', 'tzd_pk'),
                'q1': f'={c("q0")}+{c("qp")}-{c("qs")}+{c("qa")}',
                'a1': f'={c("a0")}+{c("ap")}-{c("cs")}+{c("aadj")}',
                'nc': f'=IF(AND({c("g")}=1,{c("u")}=0,OR({c("qs")}<>0,{c("qa")}<>0)),1,0)',
            }
            for k, v in f.items():
                helper(ws, rr, F[k], v, INT if k in ('rj', 'rm', 'pk', 'g', 'nc') else '0.0000' if k == 'u' else GENERAL_NUM)
    for k, _ in KR_SPEC:
        nm(f'rf_{k}', rf(k))
    ROWS['kcd'] = dict(b0=D0, rf0=D0)


# ===================================================================================== 仓库底稿
WK_SPEC = [('j', 'SKU'), ('act', '有数')] + [(f'w{w}', f'仓库{w}') for w in range(1, N_WH + 1)] + [('tot', '合计')]
WK = cols_of(WK_SPEC)


def build_wkd(ws, r):
    ws['A1'] = '仓库底稿（隐藏）：每个 SKU × 每个仓库的月末数量（首页选的月份）＝期初＋采购＋调整（调拨出去是负数）＋调入－出库'
    for k, h in WK_SPEC:
        head(ws, 5, WK[k], h, helper=True)
    cut = '"<="&末序'
    for j in range(1, N_SKU + 1):
        rr = D0 + j - 1
        c = lambda x: f'{WK[x]}{rr}'
        helper(ws, rr, WK['j'], j, INT)
        helper(ws, rr, WK['act'], f'=N(INDEX(kcd_act,{j}))', INT)
        for w in range(1, N_WH + 1):
            key = j * 100 + w
            helper(ws, rr, WK[f'w{w}'], (f'=IF({c("act")}=0,0,SUMIFS({r.kc("sqw")},{r.kc("wk")},{key},{r.kc("mi")},{cut})'
                                         f'+SUMIFS({r.kc("tq")},{r.kc("twk")},{key},{r.kc("mi")},{cut})'
                                         f'+SUMIFS({r.cg("qty")},{r.cg("wk")},{key},{r.cg("mi")},{cut})'
                                         f'-SUMIFS({r.ck("qn")},{r.ck("wk")},{key},{r.ck("mi")},{cut}))'), NUM)
        helper(ws, rr, WK['tot'], f'=SUM({WK["w1"]}{rr}:{WK[f"w{N_WH}"]}{rr})', NUM)
    for k, _ in WK_SPEC:
        nm(f'wkd_{k}', loc(ws.title, WK[k], D0, D0 + N_SKU - 1))


# ===================================================================================== 出库底稿
CKS = cols_of([('pk', '库存键'), ('mi', '月序'), ('smk', '店月键'), ('co', '店铺主体'), ('wco', '仓库主体'), ('cost', '成本')])


def build_ckd(ws, r):
    ws['A1'] = '出库底稿（隐藏）：销售出库一行对一行：出库成本＝ROUND(净出库×那个 SKU 那个月的加权单价, 2)；库存底稿的出库成本就是这些加起来'
    for k, h in [('pk', '库存键'), ('mi', '月序'), ('smk', '店月键'), ('co', '店铺主体'), ('wco', '仓库主体'), ('cost', '成本')]:
        head(ws, 5, CKS[k], h, helper=True)
    for i in range(1, N_CK + 1):
        rr = D0 + i - 1
        c = lambda x: f'{CKS[x]}{rr}'
        e = lambda k: f'INDEX({r.ck(k)},{i})'
        pk = c('pk')
        f = {
            'pk': f'=N({e("pk")})',
            'mi': f'=MOD({pk},1000)',
            'smk': f'=IF({pk}=0,0,N({e("smk")}))',
            'co': f'=IF({pk}=0,0,N({e("co_i")}))',
            'wco': f'=IF({pk}=0,0,N({e("wco_i")}))',
            'cost': f'=IF({pk}=0,0,ROUND(N({e("qn")})*INDEX(rf_u,(INT({pk}/1000)-1)*{N_MON}+{c("mi")}),2))',
        }
        for k, v in f.items():
            helper(ws, rr, CKS[k], v, GENERAL_NUM if k == 'cost' else INT)
    for k in CKS:
        nm(f'ckd_{k}', loc(ws.title, CKS[k], D0, D0 + N_CK - 1))


# ===================================================================================== 调整底稿
TZS = cols_of([('pk', '库存键'), ('mi', '月序'), ('t', '类型'), ('wco', '仓库主体'), ('tco', '调入主体'), ('oamt', '期初金额'),
               ('lamt', '调整金额'), ('xamt', '调拨金额')])


def build_tzd(ws, r):
    ws['A1'] = ('调整底稿（隐藏）：库存调整一行对一行：期初金额；盘盈、盘亏、报损、其他的金额（填了按填的，没填＝ROUND(数量×当月单价, 2)）；'
                '调拨的金额（数量×当月单价，跨主体记内部往来）')
    for k in TZS:
        head(ws, 5, TZS[k], k, helper=True)
    for i in range(1, N_KC + 1):
        rr = D0 + i - 1
        c = lambda x: f'{TZS[x]}{rr}'
        e = lambda k: f'INDEX({r.kc(k)},{i})'
        pk, t = c('pk'), c('t')
        u = f'INDEX(rf_u,(INT({pk}/1000)-1)*{N_MON}+{c("mi")})'
        f = {
            'pk': f'=N({e("pk")})',
            'mi': f'=MOD({pk},1000)',
            't': f'=IF({pk}=0,0,N({e("typ_i")}))',
            'wco': f'=IF({pk}=0,0,N({e("co_i")}))',
            'tco': f'=IF({t}=5,N({e("tco_i")}),0)',
            'oamt': f'=IF({t}=1,N({e("sa")}),0)',
            'lamt': f'=IF(AND({t}>1,{t}<>5),IF(N({e("hasamt")})=1,N({e("sa")}),ROUND(N({e("sq")})*{u},2)),0)',
            'xamt': f'=IF({t}=5,ROUND(N({e("tq")})*{u},2),0)',
        }
        for k, v in f.items():
            helper(ws, rr, TZS[k], v, INT if k in ('pk', 'mi', 't', 'wco', 'tco') else GENERAL_NUM)
    for k in TZS:
        nm(f'tzd_{k}', loc(ws.title, TZS[k], D0, D0 + N_KC - 1))


# ===================================================================================== 汇兑底稿
NP = 13                                       # time points: 0 = 年初前一天, 1..12 = 选的年份每个月末
HX_SPEC = ([('typ', '类型'), ('i', '序'), ('name', '名称'), ('co', '主体'), ('cur', '币种序'), ('ok', '有效'), ('fo', '外币'), ('bo', '期初原币'),
            ('ko', '期初人民币')]
           + [(f'B{k}', f'原币{k}') for k in range(NP)] + [(f'K{k}', f'账面{k}') for k in range(NP)]
           + [(f'R{k}', f'汇率{k}') for k in range(NP)] + [(f'A{k}', f'累计重估{k}') for k in range(NP)]
           + [(f'U{m}', f'未实现{m}') for m in range(1, 13)]
           + [('um', '本月未实现'), ('uy', '本年未实现'), ('adjS', '重估(年初)'), ('adjB', '重估(月初)'), ('adjE', '重估(月末)'),
              ('vS', '人民币(年初)'), ('vB', '人民币(月初)'), ('vE', '人民币(月末)'), ('bS', '原币(年初)'), ('bB', '原币(月初)'),
              ('bE', '原币(月末)'), ('kE', '账面(月末)'), ('rE', '月末汇率'), ('act', '列'), ('kk', '累计')])
HX = cols_of(HX_SPEC)
HX_ROWS = N_ACC + N_DP


def hx_row(typ, i):
    return D0 + (i - 1) if typ == 1 else D0 + N_ACC + (i - 1)


def build_hdd(ws, r):
    ws['A1'] = ('汇兑底稿（隐藏）：每个资金账户、每家店铺（未结算）在 13 个时点（年初前一天、选的年份每个月末）：原币余额 B、账面人民币 K、月末汇率 R、'
                '累计重估 A＝ROUND(B×R,2)－K；每个月的未实现汇兑＝A 的差')
    head(ws, 3, HX['typ'], '时点', helper=True)
    head(ws, 4, HX['typ'], '月序(截到)', helper=True)
    for k in range(NP):
        for g in ('B', 'K', 'R', 'A'):
            helper(ws, 3, HX[f'{g}{k}'], k, INT)
            helper(ws, 4, HX[f'{g}{k}'], '=初序' if k == 0 else f'=MAX(0,MIN({N_MON},年初月序+{k - 1}))', INT)
    for k, h in HX_SPEC:
        head(ws, 5, HX[k], h, helper=True)
    last = D0 + HX_ROWS - 1
    grp = lambda g, rr: f'${HX[g + "0"]}{rr}:${HX[g + str(NP - 1)]}{rr}'
    for rr in range(D0, last + 1):
        acct = rr < D0 + N_ACC
        i = rr - D0 + 1 if acct else rr - D0 - N_ACC + 1
        c = lambda x: f'{HX[x]}{rr}'
        ok = c('ok')
        if acct:
            f = {'typ': 1, 'i': i, 'name': f'=INDEX({r.acc("name")},{i})&""', 'co': f'=N(INDEX({r.acc("co_i")},{i}))',
                 'cur': f'=N(INDEX({r.acc("cur_i")},{i}))', 'ok': f'=IF(AND({c("name")}<>"",{c("co")}>0),1,0)',
                 'bo': f'=IF({ok}=0,0,N(INDEX({r.acc("open")},{i})))',
                 'ko': f'=IF({ok}=0,0,ROUND({c("bo")}*N(INDEX({r.acc("rate_u")},{i})),2))'}
            z, d, x = r.zj, r.zd, r.dr
            B = lambda cut: (f'{c("bo")}+SUMIFS({z("net")},{z("acc_i")},{i},{z("mi")},"<="&{cut})+SUMIFS({z("pnet")},{z("peer_i")},{i},{z("mi")},"<="&{cut})'
                             f'+SUMIFS({d("wv")},{d("acc_i")},{i},{d("mi")},"<="&{cut})+SUMIFS({x("wchg")},{x("acc_i")},{i},{x("mi")},"<="&{cut})')
            K = lambda cut: (f'{c("ko")}+SUMIFS({z("cnet")},{z("acc_i")},{i},{z("mi")},"<="&{cut})+SUMIFS({z("cpeer")},{z("peer_i")},{i},{z("mi")},"<="&{cut})'
                             f'+SUMIFS({d("c_wchg")},{d("acc_i")},{i},{d("mi")},"<="&{cut})+SUMIFS({x("cwchg")},{x("acc_i")},{i},{x("mi")},"<="&{cut})')
        else:
            f = {'typ': 2, 'i': i, 'name': f'=IF(N(INDEX({r.dp("ok")},{i}))=0,"",INDEX({r.dp("name")},{i})&"")',
                 'co': f'=N(INDEX({r.dp("co_i")},{i}))', 'cur': f'=N(INDEX({r.dp("cur_i")},{i}))',
                 'ok': f'=N(INDEX({r.dp("ok")},{i}))',
                 'bo': f'=IF({ok}=0,0,N(INDEX({r.dp("r0")},{i})))',
                 'ko': f'=IF({ok}=0,0,ROUND({c("bo")}*N(INDEX({r.dp("orate")},{i})),2))'}
            x, d, dr, z = r.xs, r.zd, r.dr, r.zj
            kr = lambda rng_, cut: krange(rng_, i, 1, cut)
            B = lambda cut: (f'{c("bo")}+SUMIFS({x("due")},{kr(x("smk"), cut)})-SUMIFS({d("snet")},{kr(d("smk"), cut)})'
                             f'-SUMIFS({dr("sn")},{kr(dr("smk"), cut)})-SUMIFS({z("samt")},{kr(z("smk"), cut)},{z("eff")},{CT["店铺回款"]})')
            K = lambda cut: (f'{c("ko")}+SUMIFS({x("c_due")},{kr(x("smk"), cut)})-SUMIFS({d("c_snet")},{kr(d("smk"), cut)})'
                             f'-SUMIFS({dr("csn")},{kr(dr("smk"), cut)})-SUMIFS({z("cstore")},{kr(z("smk"), cut)})')
        f['fo'] = f'=IF(AND({ok}=1,{c("cur")}>1),1,0)'
        for k in range(NP):
            cut = f'{HX["B" + str(k)]}$4'
            f[f'B{k}'] = f'=IF({ok}=0,0,ROUND({B(cut)},2))'
            f[f'K{k}'] = f'=IF({ok}=0,0,ROUND({K(cut)},2))'
            f[f'R{k}'] = f'=IF(OR({c("fo")}=0,{cut}<1),0,N(INDEX({r.hl("e")},MIN({cut},最后月序号),{c("cur")})))'
            f[f'A{k}'] = (f'=IF(OR({c("fo")}=0,{cut}<1,{c(f"R{k}")}=0),0,ROUND(ROUND({c(f"B{k}")}*{c(f"R{k}")},2)-{c(f"K{k}")},2))')
        for m in range(1, 13):
            f[f'U{m}'] = f'=ROUND({c(f"A{m}")}-{c(f"A{m - 1}")},2)'
        ug = f'${HX["U1"]}{rr}:${HX["U12"]}{rr}'
        f.update({
            'um': f'=INDEX({ug},1,选月)', 'uy': f'=ROUND(INDEX({grp("A", rr)},1,选月+1)-{c("A0")},2)',
            'adjS': f'={c("A0")}', 'adjB': f'=INDEX({grp("A", rr)},1,选月)', 'adjE': f'=INDEX({grp("A", rr)},1,选月+1)',
            'vS': f'=ROUND({c("K0")}+{c("A0")},2)', 'vB': f'=ROUND(INDEX({grp("K", rr)},1,选月)+{c("adjB")},2)',
            'vE': f'=ROUND(INDEX({grp("K", rr)},1,选月+1)+{c("adjE")},2)',
            'bS': f'={c("B0")}', 'bB': f'=INDEX({grp("B", rr)},1,选月)', 'bE': f'=INDEX({grp("B", rr)},1,选月+1)',
            'kE': f'=INDEX({grp("K", rr)},1,选月+1)',
            'rE': f'=IF({c("cur")}=1,1,INDEX({grp("R", rr)},1,选月+1))',
            'act': (f'=IF(AND({c("fo")}=1,OR(选主体=0,{c("co")}=选主体),OR(ABS({c("bE")})>0.005,ABS({c("vE")})>0.005,ABS({c("uy")})>0.005,'
                    f'ABS({c("bS")})>0.005)),1,0)'),
            'kk': f'={"0" if rr == D0 else HX["kk"] + str(rr - 1)}+{c("act")}',
        })
        for k, v in f.items():
            fm = None if k == 'name' else INT if k in ('typ', 'i', 'co', 'cur', 'ok', 'fo', 'act', 'kk') else FXF if k.startswith('R') or k == 'rE' \
                else MONEY
            helper(ws, rr, HX[k], v, fm)
    for k, _ in HX_SPEC:
        if not (k[0] in 'BKRA' and k[1:].isdigit()):
            nm(f'hdd_{k}', loc(ws.title, HX[k], D0, last))
    for g in ('B', 'K', 'A'):
        nm(f'hdd_{g}grid', f"'{ws.title}'!${HX[g + '0']}${D0}:${HX[g + str(NP - 1)]}${last}")
    ROWS['hdd'] = dict(d0=D0, last=last)
