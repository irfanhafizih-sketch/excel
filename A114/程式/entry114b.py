"""Entry book, part 2: 资金台帐 (all accounts mixed, a running balance on every row; 收支类别 drives what a row means; 站点 tells which
station an expense / income belongs to, blank = 公共)."""
from ebase114 import *


def _first(t):
    """the first 收支类别 of a type (淡绿 default)"""
    return f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'


def build_zj(ws):
    C = ZJc
    T = CT
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT + ZJ_CALC, ZJ_HIDDEN, ZJ1, f'{CO} 充电站 · 资金台帐（所有账户收支混合登记，一笔一行，余额即时算）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。收支类别（淡绿）'
                      '自动带：填了对方账户＝内部转账，填了资产编号＝购置资产（站点建设的线材、安装费分不到哪一项的，类别选购置资产、编号空着），填了往来单位按单位的类型（平台待结算款＝平台结算到账，电费单位＝付电费，房东＝付场地租金，'
                      '设备商、施工方、供应商＝付款，员工＝工资），股东的要自己选（股东借款或股东投资款），别的从下拉选。站点（淡绿）：房东只有一个站点的自动带，'
                      '费用、收入是哪个站点的就填哪个（站点利润表按这个算），公司的费用空着＝公共。费用、收入按「归属月份」进利润表（空着＝日期那个月；'
                      '8 月份工资 9 月发的填 8 月），钱照日期算。付电费填站点，自动分到【电费账单】那个站点的账单（显示已付款、未付款）：'
                      '「电费账单月份」（淡绿＝付的金额跟这个站点某一张账单的本期电费一样，就是那张的月份）指定付哪个月的账单，空着＝按先欠先还分。'
                      '红字的行钱照样算在账户上，分类算「待查」（资产负债表一行，首页有提示）。'
                      '可以在下面接着记，不要在中间插行；可以按账户、往来单位、类别、站点筛选。',
                      {'date': 16, 'acct': 12, 'memo': 34, 'inc': 13, 'out': 13, 'bal': 14, 'party': 30, 'cat': 15, 'st': 22, 'gm': 14,
                       'bm': 15, 'peer': 12, 'asset': 11, 'inv': 8, 'note': 22, 'tip': 44},
                      'D4', TAB_GREEN, note_h=116, hdr_h=72,
                      fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'gm': MONTH_CN, 'asset': TEXT})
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
        p, ct, gs, cat_i, sti = c('p_i'), c('ct'), c('gs'), c('cat_i'), c('st_i')
        content = (f'OR({tr(c("date"))}<>"",N({c("inc")})<>0,N({c("out")})<>0,{tr(c("memo"))}<>"",{tr(c("party"))}<>"",'
                   f'{tr(c("peer"))}<>"",{tr(c("asset"))}<>"")')
        ptype = f'INDEX(单位类型码,MAX(1,{p}))'
        named = lambda nm_, t: f'IFERROR(INDEX(类别,MATCH("{nm_}",类别,0))&"",{_first(T[t]) if t else chr(34) * 2})'
        bytype = (f'CHOOSE(MAX(1,{ptype}),{named("平台结算到账", "收款")},{named("收其他客户款", "收款")},{named("付电费", "付款")},'
                  f'{named("付场地租金", "付款")},{named("付设备款", "付款")},{named("付工程款", "付款")},{named("付其他供应商款", "付款")},'
                  f'"",{named("工资", None)},{_first(T["往来款"])})')
        calc_cell(ws, r, C['cat'], (f'=IF(NOT({content}),"",IF({tr(c("peer"))}<>"",{_first(T["内部转账"])},IF({tr(c("asset"))}<>"",'
                                    f'{_first(T["购置资产"])},IF(AND({p}>0,{ptype}>0),{bytype},""))))'), GEN)
        calc_cell(ws, r, C['st'], (f'=IF(NOT({content}),"",IF(AND({p}>0,N(INDEX(单位房东站点数,MAX(1,{p})))=1),'
                                   f'INDEX(站点,MAX(1,N(INDEX(单位房东第一站,MAX(1,{p})))))&"",""))'), GEN)
        du = c('date_u')
        md = mon(du)
        pi = idx(c('peer'), '账户')
        eff = c('eff')
        pl = f'OR({ct}={T["费用"]},{ct}={T["收入"]})'
        lf = f'N(INDEX(类别末级,MAX(1,{cat_i})))'
        gmv = f'IF(ISNUMBER({c("gm")}),{mon(c("gm"))},0)'
        needp = f'OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["往来款"]},{ct}={T["借款"]},{ct}={T["股东投入"]},{ct}={T["股东取款"]})'
        bad = (f'OR({cat_i}=0,AND({tr(c("party"))}<>"",NOT({pv(p)})),AND({needp},NOT({pv(p)})),'
               f'AND({pl},{lf}=0),AND({pl},{tr(c("gm"))}<>"",OR({gmv}<1,{gmv}>{N_MON})),'
               f'AND({tr(c("st"))}<>"",NOT({sv(sti)})),'
               f'AND({ct}={T["购置资产"]},{tr(c("asset"))}<>"",NOT({av(c("as_i"))})),'
               f'AND({ct}={T["内部转账"]},{c("peer_i")}=0),AND({ct}<>{T["内部转账"]},{c("peer_i")}>0),AND({tr(c("peer"))}<>"",{c("peer_i")}=0))')
        okr = f'{c("ok")}=1'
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
            'p_i': '=' + idx(c('party'), '单位'),
            'p_t': f'=IF({p}=0,0,INDEX(单位类型码,{p}))',
            'st_i': '=' + st_of(c('st')),
            'peer_i': f'=IF({pi}={c("acc_i")},0,{pi})',
            'as_i': '=' + asset_of(c('asset')),
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad},0,{ct}))',
            'gi': f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),IF({tr(c("gm"))}="",{c("mi")},{gmv}),{c("mi")})',
            'net': f'=IF({okr},ROUND(N({c("inc")})-N({c("out")}),2),0)',
            'amt': f'=IF({eff}={T["费用"]},-{c("net")},IF({eff}={T["收入"]},IF({gs}=5,-{c("net")},{c("net")}),0))',
            'k': f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),{gs}*1000+{c("gi")},0)',
            'stk': f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),(MAX(0,{sti})*100+{gs})*1000+{c("gi")},0)',
            'smk': f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),MAX(0,{sti})*1000+{c("gi")},0)',
            'stg': (f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),(MAX(0,{sti})*10+CHOOSE(MAX(1,{gs}),{",".join(str(TG[g]) for g in range(1, 11))}))'
                    f'*1000+{c("gi")},0)'),
            'ck': f'=IF(OR({eff}={T["费用"]},{eff}={T["收入"]}),{cat_i}*1000+{c("gi")},0)',
            'hu': f'=IF(OR({eff}={T["收款"]},{eff}={T["付款"]}),{p},0)',
            'ou': f'=IF({eff}={T["往来款"]},{p},0)',
            'lu': f'=IF({eff}={T["借款"]},{p},0)',
            'su': f'=IF(OR({eff}={T["股东投入"]},{eff}={T["股东取款"]}),{p},0)',
            'lk': f'=IF(AND({eff}={T["付款"]},{c("p_t")}={DT["房东"]},{sti}>0),{sti},0)',
            'sk': f'=IF(AND(OR({eff}={T["收款"]},{eff}={T["付款"]}),{p}>0),{du}*100000+{SK_OFF["zj"] + r - R0 + 1},0)',
            'key': f'=IF({okr},{c("acc_i")},0)',
            'pkey': f'=IF({eff}={T["内部转账"]},{c("peer_i")},0)',
            # 付电费（类别名称有「电费」的付款）：电费组＝站点（有合并电费账单名的＝那一组的第一个站点），付的钱分到这一组的电费账单
            'isel': f'=IF({eff}={T["付款"]},IF(ISNUMBER(SEARCH("电费",{c("cat")})),1,0),0)',
            'eg': (f'=IF(AND({c("isel")}=1,{sti}>0),IF(N(INDEX(站点合并组首,{sti}))>0,N(INDEX(站点合并组首,{sti})),{sti}),0)'),
            'ep': f'=IF({c("eg")}>0,-{c("net")},0)',
            'bmv': f'=IF(ISNUMBER({c("bm")}),DATE(YEAR({c("bm")}),MONTH({c("bm")}),1),0)',
            'pm': (f'=IF(AND({c("eg")}>0,{c("bmv")}>0),IF(COUNTIFS(账单电费组,{c("eg")},账单月份,{c("bmv")})>0,{c("bmv")},0),0)'),
        }
        amt_ = f'ABS({c("net")})'
        calc_cell(ws, r, C['bm'], (f'=IF(NOT({content}),"",IF(AND({c("eg")}>0,{amt_}>0),IF(COUNTIFS(账单电费组,{c("eg")},账单金额两位,{amt_})=1,'
                                   f'_xlfn.MINIFS(账单月份,账单电费组,{c("eg")},账单金额两位,{amt_}),""),""))'), MONTH_CN)
        key, pkey = f'{L_}{r}', f'{M_}{r}'
        f['prow'] = f'=IF({key}=0,0,{prev_row(key, r)})'
        f['pprow'] = f'=IF({pkey}=0,0,{prev_row(pkey, r)})'
        f['bal'] = f'=IF({key}=0,"",ROUND({prev_bal(key, c("prow"), r)}+N({c("inc")})-N({c("out")}),2))'
        f['pbal'] = f'=IF({pkey}=0,"",ROUND({prev_bal(pkey, c("pprow"), r)}-N({c("inc")})+N({c("out")}),2))'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acc_i")}=0)', '账户不在【基础资料】② 资金账户'),
            (f'{c("acc_i")}=0', '【基础资料】还没有账户'),
            (f'NOT({numok(c("inc"), c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({tr(c("peer"))}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、办公费、平台结算到账、付电费…从下拉选）'),
            (f'{cat_i}=0', '收支类别不在【基础资料】③'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({needp},{p}=0)', '收款、付款、往来款、借款、股东的要选往来单位'),
            (f'AND({tr(c("st"))}<>"",{sti}<0)', '站点不在【站点信息】'),
            (f'AND({tr(c("st"))}<>"",NOT({sv(sti)}))', '【站点信息】这个站点那一行有问题'),
            (f'AND({pl},{lf}=0)', '这个类别没设好利润表项目（【基础资料】③）'),
            (f'AND({pl},{tr(c("gm"))}<>"",NOT(ISNUMBER({c("gm")})))', '归属月份要填日期（那个月哪天都可以）'),
            (f'AND({pl},ISNUMBER({c("gm")}),{gmv}<1)', '归属月份在开账以前'),
            (f'AND({pl},ISNUMBER({c("gm")}),{gmv}>{N_MON})', MON_MSG),
            (f'AND({ct}={T["购置资产"]},{tr(c("asset"))}<>"",{c("as_i")}<=0)', '资产编号不在【资产登记】'),
            (f'AND({ct}={T["购置资产"]},{tr(c("asset"))}<>"",NOT({av(c("as_i"))}))', '【资产登记】这个资产那一行有问题'),
            (f'AND({ct}={T["内部转账"]},{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({ct}<>{T["内部转账"]},{c("peer_i")}>0)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}={T["内部转账"]},{tr(c("party"))}<>"")', '注意：内部转账不用填往来单位（不算）'),
            (f'AND({tr(c("asset"))}<>"",{ct}<>{T["购置资产"]})', '注意：只有「购置资产」才用资产编号（这个不算）'),
            (f'AND({ct}={T["购置资产"]},{tr(c("asset"))}="")', '注意：没填资产编号（冲应付资产款合计，不分到哪一项资产）'),
            (f'AND({tr(c("gm"))}<>"",NOT({pl}))', '注意：只有费用、收入才用归属月份（这个不算）'),
            (f'AND({ct}={T["收款"]},{p}>0,{c("p_t")}>2)', '注意：收款的单位不是平台、客户类型'),
            (f'AND({ct}={T["付款"]},{p}>0,OR({c("p_t")}<3,{c("p_t")}>7))', '注意：付款的单位不是电费单位、房东、供应商类型'),
            (f'AND(OR({ct}={T["股东投入"]},{ct}={T["股东取款"]}),{p}>0,{c("p_t")}<>{DT["股东"]})', '注意：股东投入、取款的单位不是股东类型'),
            (f'AND({ct}={T["付款"]},{c("p_t")}={DT["房东"]},{tr(c("st"))}="")', '注意：付房东的钱没填站点（租金分成表算不到哪个站）'),
            (f'AND({tr(c("st"))}<>"",OR({ct}={T["往来款"]},{ct}={T["借款"]},{ct}={T["股东投入"]},{ct}={T["股东取款"]},{ct}={T["内部转账"]}))',
             '注意：这个类别不分站点（站点不算）'),
            (f'AND({c("isel")}=1,{tr(c("st"))}="")', '注意：付电费没填站点（这笔钱分不到电费账单；冲正、退回的一对可以不管）'),
            (f'AND({c("isel")}=1,{c("eg")}>0,COUNTIF(账单电费组,{c("eg")})=0)', '注意：这个站点还没有电费账单（付款先挂着，记了账单自动分）'),
            (f'AND({tr(c("bm"))}<>"",NOT(ISNUMBER({c("bm")})))', '注意：电费账单月份要填日期（那个月哪天都可以；这一笔先按先欠先还分）'),
            (f'AND({c("eg")}>0,{c("bmv")}>0,{c("pm")}=0)', '注意：这个站点那个月没有电费账单（这一笔先按先欠先还分）'),
            (f'AND({tr(c("bm"))}<>"",{c("isel")}=0)', '注意：只有付电费（填了站点）才用电费账单月份（这个不算）'),
            (f'AND({c("ok")}=1,N({K_}{r})<-0.005,{c("acc_t")}<>5)', '注意：这个账户的余额是负数'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'amt': MONEY, 'bal': MONEY, 'pbal': MONEY, 'sk': '0', 'stk': '0', 'smk': '0',
                                     'stg': '0', 'ep': MONEY, 'bmv': DATE, 'pm': DATE})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_站点', f'{C["st"]}{R0}:{C["st"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')
    dv(ws, '=L_资产', f'{C["asset"]}{R0}:{C["asset"]}{ZJ1}', warn=True)
    dv(ws, '有,无,往来', f'{C["inv"]}{R0}:{C["inv"]}{ZJ1}', warn=True)
