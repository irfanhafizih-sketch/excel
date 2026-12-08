"""Entry book, part 2: 资金台帐 (all accounts mixed, a running balance on every row; 收支类别 drives what a row means). Every row is
one 记账凭证 (记-001 numbered by month in row order): slot A = the account (科目 of its type, 辅助＝账户), slot B = the other side (by the
类型 of the 收支类别); an expense / income whose 归属月份 is another month goes through 预付费用（跨月） / 预提费用（跨月）, and slots C, D
are the 转账凭证 in the 归属 month (费用／收入 against the 预付／预提)."""
from ebase115 import *


def _prev(col_, r, val):
    """row number of the last row above r whose column col_ equals val (window first, then the whole column; 0 = none)"""
    if r == R0:
        return '0'
    a = max(R0, r - ZJ_WIN)
    if a == R0:
        return f'IFERROR(LOOKUP(2,1/(${col_}${R0}:{col_}{r - 1}={val}),ROW(${col_}${R0}:{col_}{r - 1})),0)'
    win = f'LOOKUP(2,1/({col_}{a}:{col_}{r - 1}={val}),ROW({col_}{a}:{col_}{r - 1}))'
    full = f'LOOKUP(2,1/(${col_}${R0}:{col_}{a - 1}={val}),ROW(${col_}${R0}:{col_}{a - 1}))'
    return f'IFERROR({win},IFERROR({full},0))'


def build_zj(ws):
    C = ZJc
    T = CT
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT + ZJ_CALC, ZJ_HIDDEN, ZJ1, f'{CO} 绿意达鑫充电站 · 资金台帐（所有账户收支混合登记，一笔一行，余额即时算）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。收支类别从下拉选，'
                      '类型决定怎么记：收款、付款选往来单位（客户预存＝收充电款，财付通转来的微信钱＝收微信到账、往来单位选微信小程序；供电局、设备商、施工方、供应商＝付款），'
                      '费用、收入按「归属月份」进利润表（空着＝日期那个月；'
                      '5 月发生 6 月才付的报销填 5 月），借款、借款利息填贷款编号，购置资产填资产编号，内部转账填对方账户。每一行是一张记账凭证（凭证号自动按月编：记-001…），'
                      '报表本可以看凭证、科目余额表、明细账。可以按往来单位、收支类别、账户筛选（第 3 行的筛选按钮）。红字的行钱照样算在账户上，分类算「待查」'
                      '（资产负债表一行，首页有提示）。可以在下面接着记，不要在中间插行。',
                      {'date': 15, 'acct': 13, 'memo': 30, 'inc': 13, 'out': 13, 'bal': 14, 'party': 22, 'cat': 16, 'gm': 14, 'peer': 13,
                       'asset': 11, 'loan': 10, 'ht': 12, 'inv': 8, 'note': 22, 'vno': 9, 'tip': 44},
                      'D4', TAB_GREEN, note_h=100, hdr_h=58,
                      fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'gm': MONTH_CN, 'asset': TEXT, 'loan': TEXT, 'ht': TEXT})
    L_, M_, K_, P_ = C['key'], C['pkey'], C['bal'], C['pbal']

    def prev_row(key, r):
        if r == R0:
            return '0'
        a = max(R0, r - ZJ_WIN)
        if a == R0:
            return f'IFERROR(LOOKUP(2,1/((${L_}${R0}:{L_}{r - 1}={key})+(${M_}${R0}:{M_}{r - 1}={key})),ROW(${L_}${R0}:{L_}{r - 1})),0)'
        win = f'LOOKUP(2,1/(({L_}{a}:{L_}{r - 1}={key})+({M_}{a}:{M_}{r - 1}={key})),ROW({L_}{a}:{L_}{r - 1}))'
        full = f'LOOKUP(2,1/((${L_}${R0}:{L_}{a - 1}={key})+(${M_}${R0}:{M_}{a - 1}={key})),ROW(${L_}${R0}:{L_}{a - 1}))'
        return f'IFERROR({win},IFERROR({full},0))'

    def prev_bal(key, prow, r):
        opening = f'N(INDEX(账户期初,{key}))'
        if r == R0:
            return opening
        i = f'{prow}-{R0 - 1}'
        return (f'IF({prow}=0,{opening},IF(INDEX(${L_}${R0}:{L_}{r - 1},{i})={key},N(INDEX(${K_}${R0}:{K_}{r - 1},{i})),'
                f'N(INDEX(${P_}${R0}:{P_}{r - 1},{i}))))')

    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        p, ct, gs, cat_i, eff, lni, ckm = c('p_i'), c('ct'), c('gs'), c('cat_i'), c('eff'), c('ln_i'), c('ckm')
        content = (f'OR({tr(c("date"))}<>"",N({c("inc")})<>0,N({c("out")})<>0,{tr(c("memo"))}<>"",{tr(c("party"))}<>"",'
                   f'{tr(c("peer"))}<>"",{tr(c("asset"))}<>"",{tr(c("loan"))}<>"")')
        du = c('date_u')
        md = mon(du)
        pi = idx(c('peer'), '账户')
        pl = f'OR({ct}={T["费用"]},{ct}={T["收入"]})'
        lf = f'N(INDEX(类别末级,MAX(1,{cat_i})))'
        gmv = f'IF(ISNUMBER({c("gm")}),{mon(c("gm"))},0)'
        needp = (f'OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["往来款"]},{ct}={T["股东投入"]},{ct}={T["股东取款"]},'
                 f'AND({ct}={T["指定科目"]},{kx("科目辅助", ckm)}={AX["往来单位"]}))')
        loanct = f'OR({ct}={T["借款"]},{ct}={T["借款利息"]})'
        intx = f'AND({ct}={T["借款利息"]},{c("lacc")}=0)'
        bad = (f'OR({cat_i}=0,AND({tr(c("party"))}<>"",NOT({pv(p)})),AND({needp},NOT({pv(p)})),'
               f'AND(OR({pl},{intx}),{lf}=0),AND({pl},{tr(c("gm"))}<>"",OR({gmv}<1,{gmv}>{N_MON})),'
               f'AND({ct}={T["购置资产"]},NOT({av(c("as_i"))})),'
               f'AND({ct}={T["内部转账"]},{c("peer_i")}=0),AND({ct}<>{T["内部转账"]},{c("peer_i")}>0),AND({tr(c("peer"))}<>"",{c("peer_i")}=0),'
               f'AND({loanct},NOT({lnv(lni)})),'
               f'AND({ct}={T["往来款"]},OR(NOT({kv(ckm)}),{kx("科目组", ckm)}=0)),'
               f'AND({ct}={T["指定科目"]},OR(NOT({kv(ckm)}),{kx("科目手工", ckm)}<>1)))')
        okr = f'{c("ok")}=1'
        plx = f'OR({eff}={T["费用"]},{eff}={T["收入"]},AND({eff}={T["借款利息"]},{c("lacc")}=0))'
        f = {
            'date_u': '=' + dval(c('date')),
            'acc_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)&""<>"",1,0),{idx(c("acct"), "账户")})',
            'ok': (f'=IF(AND({du}>=开账日,{md}<={N_MON},{c("acc_i")}>0,{numok(c("inc"), c("out"))},OR(N({c("inc")})<>0,N({c("out")})<>0),'
                   f'OR(N({c("inc")})=0,N({c("out")})=0)),1,0)'),
            'mi': f'=IF({okr},{md},0)',
            'acc_t': f'=IF({c("acc_i")}=0,0,INDEX(账户类型码,{c("acc_i")}))',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({cat_i}=0,0,INDEX(类别类型码,{cat_i}))',
            'gs': f'=IF({cat_i}=0,0,{lf})',
            'cg': f'=IF({cat_i}=0,0,N(INDEX(类别分组码,{cat_i})))',
            'p_i': '=' + idx(c('party'), '单位'),
            'p_t': f'=IF({p}=0,0,INDEX(单位类型码,{p}))',
            'peer_i': f'=IF({pi}={c("acc_i")},0,{pi})',
            'as_i': '=' + asset_of(c('asset')),
            'ln_i': '=' + loan_of(c('loan')),
            'lacc': f'=IF({lni}>0,IF(N(INDEX(贷款计提,{lni}))=1,1,0),0)',
            'ckm': f'=IF({cat_i}=0,0,N(INDEX(类别科目,{cat_i})))',
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad},0,{ct}))',
            'gi': f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),IF({tr(c("gm"))}="",{c("mi")},{gmv}),{c("mi")})',
            'net': f'=IF({okr},ROUND(N({c("inc")})-N({c("out")}),2),0)',
            'amt': (f'=IF(OR({eff}={T["费用"]},AND({eff}={T["借款利息"]},{c("lacc")}=0)),-{c("net")},'
                    f'IF({eff}={T["收入"]},IF({gs}=5,-{c("net")},{c("net")}),0))'),
            'k': f'=IF({plx},{gs}*1000+{c("gi")},0)',
            'ck': f'=IF({plx},{cat_i}*1000+{c("gi")},0)',
            'gk': f'=IF(AND({plx},{gs}<=5,{c("cg")}>0,{eff}<>{T["收入"]}),{c("cg")}*1000+{c("gi")},0)',
            'htk': f'=IF({tr(c("ht"))}="",0,IFERROR(MATCH({esc(skey(c("ht")))},合同键,0),-1))',
            'sk': f'=IF(AND(OR({eff}={T["收款"]},{eff}={T["付款"]}),{p}>0),{du}*100000+{SK_OFF["zj"] + j},0)',
            'key': f'=IF({okr},{c("acc_i")},0)',
            'pkey': f'=IF({eff}={T["内部转账"]},{c("peer_i")},0)',
        }
        mi, gi = c('mi'), c('gi')
        f['vprev'] = f'=IF({mi}=0,0,{_prev(C["mi"], r, mi)})'
        vn_above = f'${C["vn"]}${R0}:{C["vn"]}{max(R0, r - 1)}'
        f['vn'] = f'=IF({mi}=0,0,IF({c("vprev")}=0,1,N(INDEX({vn_above},{c("vprev")}-{R0 - 1}))+1))' if r > R0 else f'=IF({mi}=0,0,1)'
        f['vk'] = f'=IF({mi}=0,0,{mi}*100000+{j})'
        f['cross'] = f'=IF(AND({plx},{gi}<>{mi}),1,0)'
        catpl = f'N(INDEX(类别损益科目,MAX(1,{cat_i})))'
        cross_side = f'IF({gi}>{mi},{SYS["ppx"]},{SYS["acr"]})'
        pkm = f'N(INDEX(单位科目,MAX(1,{p})))'
        bkm = (f'CHOOSE({eff}+1,{SYS["chk"]},{pkm},{pkm},IF({gi}={mi},{catpl},{cross_side}),IF({gi}={mi},{catpl},{cross_side}),{ckm},'
               f'N(INDEX(贷款科目,MAX(1,{lni}))),IF({c("lacc")}=1,{SYS["int"]},{SYS["fin"]}),{SYS["cap"]},{SYS["div"]},{SYS["eqp"]},'
               f'N(INDEX(账户科目,MAX(1,{c("peer_i")}))),{ckm})')
        aux_ckm = f'IF({kx("科目辅助", ckm)}={AX["往来单位"]},{p},0)'
        baux = (f'CHOOSE({eff}+1,0,{p},{p},IF({gi}={mi},{AUX_CAT0}+{cat_i},0),IF({gi}={mi},{AUX_CAT0}+{cat_i},0),{aux_ckm},{lni},'
                f'IF({c("lacc")}=1,{lni},{AUX_CAT0}+{cat_i}),{p},{p},{c("as_i")},{c("peer_i")},{aux_ckm})')
        f['bkm'] = f'=IF({okr},{bkm},0)'
        f['baux'] = f'=IF({okr},{baux},0)'
        f['kA'] = f'=IF({okr},N(INDEX(账户科目,{c("acc_i")}))*1000+{c("acc_i")},0)'
        f['kB'] = f'=IF({okr},{c("bkm")}*1000+{c("baux")},0)'
        f['kC'] = f'=IF({c("cross")}=1,{catpl}*1000+{AUX_CAT0}+{cat_i},0)'
        f['kD'] = f'=IF({c("cross")}=1,{cross_side}*1000,0)'
        f['mA'] = f'={mi}'
        f['mB'] = f'={mi}'
        f['mC'] = f'=IF({c("cross")}=1,{gi},0)'
        f['mD'] = f'=IF({c("cross")}=1,{gi},0)'
        f['vA'] = f'={c("net")}'
        f['vB'] = f'=-{c("net")}'
        f['vC'] = f'=IF({c("cross")}=1,-{c("net")},0)'
        f['vD'] = f'=IF({c("cross")}=1,{c("net")},0)'
        bgrp = f'N(INDEX(科目组,MAX(1,{c("bkm")})))'
        f['pk'] = (f'=IF(AND({okr},{p}>0,OR({eff}={T["收款"]},{eff}={T["付款"]},{eff}={T["往来款"]},{eff}={T["指定科目"]}),'
                   f'{c("baux")}={p},{bgrp}>0),{bgrp}*1000+{p},0)')
        f['lk2'] = f'=IF({eff}={T["借款"]},{lni}*1000+{mi},0)'
        f['lk3'] = f'=IF({eff}={T["借款利息"]},{lni}*1000+{mi},0)'
        f['vkC'] = f'=IF({c("cross")}=1,{gi}*100000+{j},0)'
        key, pkey = f'{L_}{r}', f'{M_}{r}'
        f['prow'] = f'=IF({key}=0,0,{prev_row(key, r)})'
        f['pprow'] = f'=IF({pkey}=0,0,{prev_row(pkey, r)})'
        f['bal'] = f'=IF({key}=0,"",ROUND({prev_bal(key, c("prow"), r)}+N({c("inc")})-N({c("out")}),2))'
        f['pbal'] = f'=IF({pkey}=0,"",ROUND({prev_bal(pkey, c("pprow"), r)}-N({c("inc")})+N({c("out")}),2))'
        f['vno'] = f'=IF({c("vn")}=0,"","记-"&TEXT({c("vn")},"000"))'
        loan_party = f'N(INDEX(贷款单位序,MAX(1,{lni})))'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acc_i")}=0)', '账户不在【基础资料】② 资金账户'),
            (f'{c("acc_i")}=0', '【基础资料】还没有账户'),
            (f'NOT({numok(c("inc"), c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({tr(c("peer"))}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、办公费、收充电款、付款…从下拉选）'),
            (f'{cat_i}=0', '收支类别不在【基础资料】③'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({needp},{p}=0)', '收款、付款、往来款、股东投入取款的要选往来单位'),
            (f'AND(OR({pl},{intx}),{lf}=0)', '这个类别没设好利润表项目（【基础资料】③）'),
            (f'AND({pl},{tr(c("gm"))}<>"",NOT(ISNUMBER({c("gm")})))', '归属月份要填日期（那个月哪天都可以）'),
            (f'AND({pl},ISNUMBER({c("gm")}),{gmv}<1)', '归属月份在开账以前'),
            (f'AND({pl},ISNUMBER({c("gm")}),{gmv}>{N_MON})', MON_MSG),
            (f'AND({ct}={T["购置资产"]},{tr(c("asset"))}="")', '购置资产要填资产编号（【资产登记】的编码）'),
            (f'AND({ct}={T["购置资产"]},{c("as_i")}<=0)', '资产编号不在【资产登记】'),
            (f'AND({ct}={T["购置资产"]},NOT({av(c("as_i"))}))', '【资产登记】这个资产那一行有问题'),
            (f'AND({loanct},{tr(c("loan"))}="")', '借款、借款利息要填贷款编号（【贷款登记】）'),
            (f'AND({loanct},{lni}<=0)', '贷款编号不在【贷款登记】'),
            (f'AND({loanct},NOT({lnv(lni)}))', '【贷款登记】这笔贷款那一行有问题'),
            (f'AND({ct}={T["往来款"]},OR(NOT({kv(ckm)}),{kx("科目组", ckm)}=0))', '这个往来款类别的对应科目不对（【基础资料】③）'),
            (f'AND({ct}={T["指定科目"]},OR(NOT({kv(ckm)}),{kx("科目手工", ckm)}<>1))', '这个类别的对应科目不对（【基础资料】③）'),
            (f'AND({ct}={T["内部转账"]},{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({ct}<>{T["内部转账"]},{c("peer_i")}>0)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}={T["内部转账"]},{tr(c("party"))}<>"")', '注意：内部转账不用填往来单位（不算）'),
            (f'AND({tr(c("asset"))}<>"",{ct}<>{T["购置资产"]})', '注意：只有「购置资产」才用资产编号（这个不算）'),
            (f'AND({tr(c("loan"))}<>"",NOT({loanct}))', '注意：只有借款、借款利息才用贷款编号（这个不算）'),
            (f'AND({loanct},{lni}>0,{p}>0,{loan_party}<>{p})', '注意：往来单位跟【贷款登记】的贷款单位不一样（按贷款登记算）'),
            (f'AND({tr(c("gm"))}<>"",NOT({pl}))', '注意：只有费用、收入才用归属月份（这个不算）'),
            (f'{c("htk")}<0', '注意：合同编码不在【合同台账】（合同台账算不到这一笔）'),
            (f'AND({ct}={T["收款"]},{p}>0,{c("p_t")}>3)', '注意：收款的单位不是客户类型'),
            (f'AND({ct}={T["付款"]},{p}>0,OR({c("p_t")}<4,{c("p_t")}>7))', '注意：付款的单位不是供应商类型'),
            (f'AND(OR({ct}={T["股东投入"]},{ct}={T["股东取款"]}),{p}>0,{c("p_t")}<>{DT["股东"]})', '注意：股东投入、取款的单位不是股东类型'),
            (f'AND({c("ok")}=1,N({K_}{r})<-0.005,{c("acc_t")}<>6)', '注意：这个账户的余额是负数'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        fm = {'date_u': DATE, 'net': MONEY, 'amt': MONEY, 'bal': MONEY, 'pbal': MONEY, 'sk': '0', 'vno': None, 'vkC': '0', 'vk': '0'}
        fm.update({f'v{s}': MONEY for s in ZJ_SLOTS})
        put(ws, r, C, f, ZJ_HIDDEN, fm)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')
    dv(ws, '=L_资产', f'{C["asset"]}{R0}:{C["asset"]}{ZJ1}', warn=True)
    dv(ws, '=L_贷款', f'{C["loan"]}{R0}:{C["loan"]}{ZJ1}', warn=True)
    dv(ws, '有,无,往来', f'{C["inv"]}{R0}:{C["inv"]}{ZJ1}', warn=True)
