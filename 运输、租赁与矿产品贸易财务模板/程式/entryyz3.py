"""Entry book, part 3: 资金台帐 (mixed entry, running balance), 费用登记, 往来调整, 承兑汇票台帐, 期初余额."""
from ebaseyz import *


def vg_of(lf):
    """车辆设备分析的费用组 of a 利润表末级 (性质 → 组，其余＝其他)"""
    out = '7'
    for nat, g in sorted(VG_OF_NAT.items(), reverse=True):
        out = f'IF({lf}={nat_leaf(nat)},{g},{out})'
    return out


def _content(*cells):
    return 'OR(' + ','.join(f'{tr(x)}<>""' for x in cells) + ')'


def _bk_default(x, v, cat_i):
    """版块 of a 费用／其他收入 row: 项目 → 车辆设备 → 收支类别的默认版块 → 公共"""
    return (f'IF({x}>0,INDEX(项目版块码,{x}),IF({v}>0,INDEX(车辆版块码,{v}),IF(N(INDEX(类别版块码,MAX(1,{cat_i})))>0,'
            f'INDEX(类别版块码,MAX(1,{cat_i})),{PUB})))')


# ===================================================================== 资金台帐
def build_zj(ws):
    C = ZJc
    T = CT
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT + ZJ_CALC, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行，余额即时算）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。收支类别（淡绿）'
                      '自动带：填了对方账户＝内部转账，填了票据号＝承兑汇票到账／兑付，填了资产编号＝买卖车辆设备，填了往来单位按单位的类型（客户＝收款、供应商和员工＝付款、'
                      '别的＝往来款），别的从下拉选（燃油费、路桥费、维修费、工资、税费、借款…）。费用、其他收入按收支类别的利润表项目记；版块淡绿＝项目的→车辆设备的→'
                      '收支类别的默认版块→公共（可以改）；营业成本填了项目的算这个项目的成本，填了车辆设备的算到那台车。红字的行钱照样算在账户上，分类算「待查」（资产负债表一行，'
                      '首页有提示）。可以在下面接着记，不要在中间插行。',
                      {'date': 15, 'acct': 12, 'memo': 22, 'inc': 13, 'out': 13, 'bal': 14, 'party': 16, 'cat': 15, 'proj': 16, 'bk': 11,
                       'veh': 11, 'peer': 12, 'bill': 13, 'asset': 11, 'note': 14, 'tip': 44},
                      'D4', TAB_GREEN, note_h=100, hdr_h=58, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'bill': TEXT, 'asset': TEXT})
    first = lambda t: f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'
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
        p, ct, gs, x, v, cat_i = c('p_i'), c('ct'), c('gs'), c('x'), c('v'), c('cat_i')
        content = (f'OR({tr(c("date"))}<>"",N({c("inc")})<>0,N({c("out")})<>0,{tr(c("memo"))}<>"",{tr(c("party"))}<>"",'
                   f'{tr(c("peer"))}<>"",{tr(c("bill"))}<>"",{tr(c("asset"))}<>"")')
        ptype = f'INDEX(单位类型码,MAX(1,{p}))'
        wage = f'IFERROR(INDEX(类别,MATCH("发工资",类别,0))&"",{first(T["付款"])})'
        bytype = (f'CHOOSE(MAX(1,{ptype}),{first(T["收款"])},{first(T["付款"])},IF(N({c("inc")})>0,{first(T["收款"])},{first(T["付款"])}),'
                  f'{wage},{first(T["往来款"])},{first(T["往来款"])})')
        calc_cell(ws, r, C['cat'], (f'=IF(NOT({content}),"",IF({tr(c("peer"))}<>"",{first(T["内部转账"])},IF({tr(c("bill"))}<>"",'
                                    f'IF(N({c("inc")})>0,{first(T["票据兑现"])},{first(T["票据兑付"])}),IF({tr(c("asset"))}<>"",{first(T["购置资产"])},'
                                    f'IF(AND({p}>0,{ptype}>0),{bytype},"")))))'), GEN)
        calc_cell(ws, r, C['bk'], (f'=IF(NOT({content}),"",IF(OR({ct}={T["费用"]},{ct}={T["其他收入"]}),'
                                   f'{bk_name(_bk_default(x, v, cat_i))},""))'), GEN)
        du = c('date_u')
        md = mon(du)
        pi = idx(c('peer'), '账户')
        typed = bk_code(c('bk'))
        bku, lf, eff = c('bk_u'), c('lf'), c('eff')
        bill_ok = f'AND({c("bl_i")}>0,INDEX(票据有效,MAX(1,{c("bl_i")}))=1)'
        bill_dir = f'INDEX(票据方向码,MAX(1,{c("bl_i")}))'
        pl = f'OR({ct}={T["费用"]},{ct}={T["其他收入"]})'
        bad = (f'OR({cat_i}=0,AND({tr(c("party"))}<>"",NOT({pv(p)})),AND({tr(c("proj"))}<>"",NOT({xv(x)})),'
               f'AND(OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["往来款"]}),NOT({pv(p)})),'
               f'AND({pl},OR({lf}=0,{bku}<1)),'
               f'AND({ct}={T["购置资产"]},NOT({vv(c("as_i"))})),'
               f'AND({ct}={T["内部转账"]},{c("peer_i")}=0),AND({ct}<>{T["内部转账"]},{c("peer_i")}>0),'
               f'AND(OR({ct}={T["票据兑现"]},{ct}={T["票据兑付"]}),NOT({bill_ok})),'
               f'AND({ct}={T["票据兑现"]},{bill_dir}<>1),AND({ct}={T["票据兑付"]},{bill_dir}<>2))')
        okr = f'{c("ok")}=1'
        f = {
            'date_u': '=' + dval(c('date')),
            'acc_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)&""<>"",1,0),{idx(c("acct"), "账户")})',
            'ok': (f'=IF(AND({du}>=开账日,{md}<={N_MON},{c("acc_i")}>0,{numok(c("inc"), c("out"))},OR(N({c("inc")})<>0,N({c("out")})<>0),'
                   f'OR(N({c("inc")})=0,N({c("out")})=0)),1,0)'),
            'mi': f'=IF({okr},{md},0)',
            'acc_t': f'=IF({c("acc_i")}=0,0,INDEX(账户类型码,{c("acc_i")}))',
            'x': '=' + idx(c('proj'), '项目'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({cat_i}=0,0,INDEX(类别类型码,{cat_i}))',
            'gs': f'=IF({cat_i}=0,0,INDEX(类别项目码,{cat_i}))',
            'nat': f'=IF({cat_i}=0,0,INDEX(类别性质码,{cat_i}))',
            'p_i': '=' + idx(c('party'), '单位'),
            'p_t': f'=IF({p}=0,0,INDEX(单位类型码,{p}))',
            'v': '=' + veh_of(c('veh')),
            'peer_i': f'=IF({pi}={c("acc_i")},0,{pi})',
            'as_i': '=' + veh_of(c('asset')),
            'bl_i': f'=IF({tr(c("bill"))}="",0,IFERROR(MATCH({esc(skey(c("bill")))},票据键,0),-1))',
            'bk_u': f'=IF({pl},IF({x}>0,INDEX(项目版块码,{x}),IF({typed}>0,{typed},IF({typed}<0,-1,{_bk_default(x, v, cat_i)}))),0)',
            'lf': f'=IF({pl},N(INDEX(类别末级,MAX(1,{cat_i}))),0)',
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad},0,{ct}))',
            'net': f'=IF({okr},ROUND(N({c("inc")})-N({c("out")}),2),0)',
            'amt': f'=IF({eff}={T["费用"]},-{c("net")},IF({eff}={T["其他收入"]},IF({gs}=5,-{c("net")},{c("net")}),0))',
            'k': f'=IF(OR({eff}={T["费用"]},{eff}={T["其他收入"]}),({bku}*100+{lf})*100+{c("mi")},0)',
            'xk': f'=IF(AND({eff}={T["费用"]},{x}>0,{gs}=1),{x}*100+{c("mi")},0)',
            'vk': f'=IF(AND({eff}={T["费用"]},{v}>0),{v}*100+{c("mi")},0)',
            'vg': f'=IF(AND({eff}={T["费用"]},{v}>0),{vg_of(lf)},0)',
            'ck': f'=IF(OR({eff}={T["费用"]},{eff}={T["其他收入"]}),{cat_i}*100+{c("mi")},0)',
            'hu': f'=IF(OR({eff}={T["收款"]},{eff}={T["付款"]},{eff}={T["往来款"]}),{p},0)',
            'sk': f'=IF(AND(OR({eff}={T["收款"]},{eff}={T["付款"]}),{p}>0),{du}*100000+{SK_OFF["zj"] + r - R0 + 1},0)',
            'dk': f'=IF({okr},{du}*100000+{SK_OFF["zj"] + r - R0 + 1},0)',
            'key': f'=IF({okr},{c("acc_i")},0)',
            'pkey': f'=IF({eff}={T["内部转账"]},{c("peer_i")},0)',
        }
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
            (f'{tr(c("cat"))}=""', '收支类别没选（燃油费、路桥费、工资、收款、付款…从下拉选）'),
            (f'{cat_i}=0', '收支类别不在【基础资料】③'),
            (f'AND({tr(c("proj"))}<>"",{x}=0)', '项目不在【项目】表'),
            (f'AND({tr(c("proj"))}<>"",NOT({xv(x)}))', '【项目】表这个项目那一行有问题'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND(OR({ct}={T["收款"]},{ct}={T["付款"]}),{p}=0)', '收款、付款要选往来单位'),
            (f'AND({ct}={T["往来款"]},{p}=0)', '往来款（押金、借支）要选往来单位'),
            (f'AND({pl},{lf}=0)', '这个类别没设利润表项目（【基础资料】③）'),
            (f'AND({pl},{bku}=-1)', '版块要填 ④ 的版块名称或「公共」'),
            (f'AND({ct}={T["购置资产"]},{tr(c("asset"))}="")', '买卖车辆设备要填资产编号（【车辆设备】的编号）'),
            (f'AND({ct}={T["购置资产"]},{c("as_i")}<=0)', '资产编号不在【车辆设备】表'),
            (f'AND({ct}={T["购置资产"]},NOT({vv(c("as_i"))}))', '【车辆设备】表那个资产那一行有问题'),
            (f'AND({ct}={T["内部转账"]},{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({ct}<>{T["内部转账"]},{c("peer_i")}>0)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND(OR({ct}={T["票据兑现"]},{ct}={T["票据兑付"]}),{tr(c("bill"))}="")', '承兑汇票到账、兑付要填票据号'),
            (f'AND(OR({ct}={T["票据兑现"]},{ct}={T["票据兑付"]}),{c("bl_i")}<=0)', '票据号不在【承兑汇票台帐】'),
            (f'AND(OR({ct}={T["票据兑现"]},{ct}={T["票据兑付"]}),NOT({bill_ok}))', '【承兑汇票台帐】这张票那一行有问题'),
            (f'AND({ct}={T["票据兑现"]},{bill_dir}<>1)', '到账的票要是「收到」的票（开出的到期付款选承兑汇票兑付）'),
            (f'AND({ct}={T["票据兑付"]},{bill_dir}<>2)', '兑付的票要是「开出」的票（收到的贴现、托收到账选承兑汇票到账）'),
            (f'{v}<0', '注意：车辆设备不在【车辆设备】表（车辆设备分析算不到它）'),
            (f'AND({tr(c("veh"))}<>"",NOT({pl}))', '注意：只有费用、其他收入才用车辆设备（这个不算）'),
            (f'AND({x}>0,NOT({pl}))', '注意：只有费用、其他收入才用项目（这个不算）'),
            (f'AND({x}>0,{pl},{gs}<>1)', '注意：只有营业成本才算到项目（这个按项目的版块算，不进项目利润）'),
            (f'AND({x}>0,{pl},{typed}<>0,{typed}<>INDEX(项目版块码,MAX(1,{x})))', '注意：版块跟项目的不一样（按项目的版块算）'),
            (f'AND({pl},{gs}=1,{bku}={PUB})', '注意：营业成本没分到版块（填项目、车辆设备或版块）'),
            (f'AND({tr(c("bk"))}<>"",NOT({pl}))', '注意：只有费用、其他收入才用版块（这个不算）'),
            (f'AND({ct}={T["内部转账"]},{tr(c("party"))}<>"")', '注意：内部转账不用填往来单位（不算）'),
            (f'AND({tr(c("asset"))}<>"",{ct}<>{T["购置资产"]})', '注意：只有「买卖车辆设备」才用资产编号（这个不算）'),
            (f'AND({tr(c("bill"))}<>"",{ct}<>{T["票据兑现"]},{ct}<>{T["票据兑付"]})', '注意：只有承兑汇票到账、兑付才用票据号（这个不算）'),
            (f'AND({ct}={T["收款"]},{p}>0,{c("p_t")}<>1,{c("p_t")}<>3)', '注意：收款的单位不是客户类型'),
            (f'AND({c("ok")}=1,N({K_}{r})<-0.005,{c("acc_t")}<>5)', '注意：这个账户的余额是负数'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'amt': MONEY, 'bal': MONEY, 'pbal': MONEY, 'k': '0', 'vk': '0', 'sk': '0',
                                    'dk': '0'})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{ZJ1}', warn=True)
    dv(ws, '=L_版块', f'{C["bk"]}{R0}:{C["bk"]}{ZJ1}', warn=True)
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 费用登记
def build_fy(ws):
    C = FYc
    T = CT
    fm = {'date': DATE_CN, 'amt': MONEY, 'months': INT, 'start': MONTH_CN}
    last = list_sheet(ws, FY_SPEC, C, FY_INPUT + FY_CALC, FY_HIDDEN, FY1, f'{CO} · 费用登记（发生了还没付的：加油站挂账、修理厂月结、司机工资计提…；可以分几个月摊）',
                      '费用发生了、钱还没付（或者一次付了好几个月要分摊的）记一行：欠谁（往来单位）、收支类别（费用类）、金额。按收支类别的利润表项目记；版块淡绿＝项目→车辆设备'
                      '→收支类别的默认版块→公共（可以改）；营业成本填了项目的算这个项目的成本（只能当月）。摊销月数空着＝当月全算；一年的车辆保险、场地租金填 12（每月金额＝'
                      '金额÷月数，最后一个月补尾差；起始月份空着＝日期那个月）。工资按月计提：欠谁选员工，发工资在资金台帐记「付款」。开账以前已经付了、开账以后才摊的'
                      '（期初待摊）：「开账前已付」填「是」，欠谁不用填。付钱的时候资金台帐记「付款」选这个单位。',
                      {'date': 15, 'party': 16, 'cat': 15, 'amt': 13, 'proj': 16, 'bk': 11, 'veh': 11, 'months': 9, 'start': 12, 'pre': 9, 'memo': 18,
                       'note': 14, 'mamt': 12, 'tip': 40}, 'C4', TAB_GREEN, note_h=86, hdr_h=72, fmts=fm)
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ct, gs, p, x, v, cat_i = c('ct'), c('gs'), c('p_i'), c('x'), c('v'), c('cat_i')
        content = _content(c('date'), c('party'), c('cat'), c('amt'))
        calc_cell(ws, r, C['bk'], f'=IF(NOT({content}),"",IF({ct}={T["费用"]},{bk_name(_bk_default(x, v, cat_i))},""))', GEN)
        du = c('date_u')
        typed = bk_code(c('bk'))
        ispre, rm, n, s = c('ispre'), c('rm'), c('n'), c('s')
        okc = (f'AND({du}>0,OR(AND({ispre}=1,{du}<=开账日),AND({ispre}=0,{du}>=开账日,{rm}<={N_MON})),{ct}={T["费用"]},{c("lf")}>0,'
               f'{numok(c("amt"), c("months"))},N({c("amt")})<>0,OR({ispre}=1,{pv(p)}),OR({tr(c("proj"))}="",{xv(x)}),OR({x}=0,{n}=1),'
               f'OR({tr(c("start"))}="",ISNUMBER({c("start")})),{s}>=MAX(1,{rm}),{s}<={N_MON},{c("bk_u")}>=1,OR({tr(c("pre"))}="",{ispre}=1))')
        okr = f'{c("ok")}=1'
        f = {
            'date_u': '=' + dval(c('date')),
            'ispre': f'=IF({tr(c("pre"))}="是",1,0)',
            'rm': f'=IF(OR({ispre}=1,{du}=0),0,{mon(du)})',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({cat_i}=0,0,INDEX(类别类型码,{cat_i}))',
            'gs': f'=IF({cat_i}=0,0,INDEX(类别项目码,{cat_i}))',
            'nat': f'=IF({cat_i}=0,0,INDEX(类别性质码,{cat_i}))',
            'lf': f'=IF({ct}={T["费用"]},N(INDEX(类别末级,MAX(1,{cat_i}))),0)',
            'p_i': '=' + idx(c('party'), '单位'),
            'x': '=' + idx(c('proj'), '项目'),
            'v': '=' + veh_of(c('veh')),
            'bk_u': f'=IF({ct}={T["费用"]},IF({x}>0,INDEX(项目版块码,{x}),IF({typed}>0,{typed},IF({typed}<0,-1,{_bk_default(x, v, cat_i)}))),0)',
            'n': f'=IF({tr(c("months"))}="",1,MAX(1,INT(N({c("months")}))))',
            's': f'=IF(ISNUMBER({c("start")}),{mon(c("start"))},IF({ispre}=1,1,{rm}))',
            'e': f'={s}+{n}-1',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{rm},0)',
            'tot': f'=IF({okr},ROUND(N({c("amt")}),2),0)',
            'mamt_u': f'=IF({okr},ROUND({c("tot")}/{n},2),0)',
            'lamt': f'=IF({okr},{c("tot")}-{c("mamt_u")}*({n}-1),0)',
            'smamt': f'=IF({okr},{s}*{c("mamt_u")},0)',
            'bl': f'=IF({okr},{c("bk_u")}*100+{c("lf")},0)',
            'mamt': f'=IF(AND({okr},{n}>1),{c("mamt_u")},"")',
            'xk': f'=IF(AND({okr},{x}>0,{gs}=1,{n}=1),{x}*100+{s},0)',
            'sk': f'=IF(AND({okr},{ispre}=0),{du}*100000+{SK_OFF["fy"] + r - R0 + 1},0)',
            'dk': f'=IF({okr},{du}*100000+{SK_OFF["fy"] + r - R0 + 1},0)',
            'vg': f'=IF(AND({okr},{v}>0),{vg_of(c("lf"))},0)',
        }
        f['tip'] = codechain([
            (f'AND({tr(c("date"))}<>"",{du}=0)', DATE_BAD),
            (f'{du}=0', '没填日期'),
            (f'AND({tr(c("pre"))}<>"",{ispre}=0)', '开账前已付只填「是」'),
            (f'AND({ispre}=1,{du}>开账日)', '开账前已付的，日期要在开账以前'),
            (f'AND({ispre}=0,{du}<开账日)', '（开账以前的，不算：开账时欠的填在【往来单位】期初应付；开账前付了、开账以后才摊的，开账前已付填「是」）'),
            (f'AND({ispre}=0,{rm}>{N_MON})', MON_MSG),
            (f'{tr(c("cat"))}=""', '收支类别没选'),
            (f'{cat_i}=0', '收支类别不在【基础资料】③'),
            (f'{ct}<>{T["费用"]}', '只能登记「费用」类的收支类别'),
            (f'{c("lf")}=0', '这个类别没设利润表项目（【基础资料】③）'),
            (f'NOT({numok(c("amt"), c("months"))})', '金额、摊销月数要填数字'),
            (f'N({c("amt")})=0', '没填金额'),
            (f'AND({ispre}=0,{tr(c("party"))}="")', '没填欠谁（往来单位）'),
            (f'AND({ispre}=0,{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({ispre}=0,NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({tr(c("proj"))}<>"",{x}=0)', '项目不在【项目】表'),
            (f'AND({tr(c("proj"))}<>"",NOT({xv(x)}))', '【项目】表这个项目那一行有问题'),
            (f'AND({x}>0,{n}<>1)', '填了项目的只能当月（摊销月数空着）'),
            (f'{c("bk_u")}=-1', '版块要填 ④ 的版块名称或「公共」'),
            (f'AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")})))', '起始月份要填日期（那个月哪天都可以）'),
            (f'{s}<1', '起始月份在开账以前'),
            (f'{s}<{rm}', '起始月份不能早于日期那个月（先摊了再登记的，日期填早一点）'),
            (f'{s}>{N_MON}', MON_MSG),
            (f'{v}<0', '注意：车辆设备不在【车辆设备】表（车辆设备分析算不到它）'),
            (f'AND({ispre}=1,{tr(c("party"))}<>"")', '注意：开账前已付的不用填欠谁（不算）'),
            (f'AND({x}>0,{gs}<>1)', '注意：只有营业成本才算到项目（这个按项目的版块算，不进项目利润）'),
            (f'AND({x}>0,{typed}<>0,{typed}<>INDEX(项目版块码,MAX(1,{x})))', '注意：版块跟项目的不一样（按项目的版块算）'),
            (f'AND({gs}=1,{c("bk_u")}={PUB})', '注意：营业成本没分到版块（填项目、车辆设备或版块）'),
            (f'{c("e")}>{N_MON}', f'注意：摊到开账起 {N_MON} 个月以后（以后的月份这套账不算）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FY_HIDDEN, {'date_u': DATE, 'mamt': MONEY, 'tot': MONEY, 'mamt_u': MONEY, 'lamt': MONEY, 'smamt': MONEY, 'sk': '0',
                                    'dk': '0'})
    finish(ws, C, FY_HIDDEN, C['tip'], FY1, last)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{FY1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{FY1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{FY1}', warn=True)
    dv(ws, '=L_版块', f'{C["bk"]}{R0}:{C["bk"]}{FY1}', warn=True)
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{FY1}', warn=True)
    dv(ws, '是', f'{C["pre"]}{R0}:{C["pre"]}{FY1}')


# ===================================================================== 往来调整
def build_tz(ws):
    C = TZc
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT + TZ_CALC, TZ_HIDDEN, TZ1, f'{CO} · 往来调整（折让、坏账核销、往来抵账）',
                      '往来单位的余额不是收付钱、也不是收入登记、销售、采购、费用登记来的，记在这里（金额填正数）：收入折让（给客户让的：冲应收、冲减那个版块（项目）的收入）；'
                      '成本折让（供应商让的：冲应付、冲减成本）；坏账核销（确定收不回来的：信用减值损失，版块空着＝公共）；往来抵账（往来单位欠我们的，用来抵我们欠对方单位的：'
                      '两家的余额一减一加）。',
                      {'date': 15, 'party': 18, 'type': 11, 'amt': 13, 'proj': 16, 'bk': 11, 'peer': 18, 'memo': 18, 'note': 14, 'tip': 40},
                      'C4', TAB_GREEN, note_h=58, hdr_h=58, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        x, t, p, q_ = c('x'), c('typ'), c('p_i'), c('q_i')
        content = _content(c('date'), c('party'), c('type'), c('amt'))
        calc_cell(ws, r, C['bk'], (f'=IF(NOT({content}),"",IF({t}=4,"",IF({x}>0,{bk_name(f"INDEX(项目版块码,{x})")},'
                                   f'IF({t}=3,"{PUB_NAME}",""))))'), GEN)
        du = c('date_u')
        md = mon(du)
        typed = bk_code(c('bk'))
        bku = c('bk_u')
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{t}>0,{pv(p)},ISNUMBER({c("amt")}),N({c("amt")})<>0,OR({tr(c("proj"))}="",{xv(x)}),'
               f'IF({t}=1,AND({bku}>=1,{bku}<={N_BK}),IF({t}<=3,{bku}>=1,AND({pv(q_)},{q_}<>{p}))))')
        okr = f'{c("ok")}=1'
        amt = f'N({c("amt")})'
        f = {
            'date_u': '=' + dval(c('date')),
            'p_i': '=' + idx(c('party'), '单位'),
            'typ': f'=IF({tr(c("type"))}="",0,{code_of(c("type"), TZ_TYPES)})',
            'x': '=' + idx(c('proj'), '项目'),
            'bk_u': f'=IF(OR({t}=0,{t}=4),0,IF({x}>0,INDEX(项目版块码,{x}),IF({typed}<>0,{typed},IF({t}=3,{PUB},0))))',
            'q_i': '=' + idx(c('peer'), '单位'),
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'dh': f'=IF({okr},CHOOSE({t},-{amt},{amt},-{amt},-{amt}),0)',
            'dq': f'=IF(AND({okr},{t}=4),{amt},0)',
            'k': f'=IF(AND({okr},{t}<=3),({bku}*100+CHOOSE({t},{LF["rx"]},{nat_leaf(9)},{LF["o4"]}))*100+{c("mi")},0)',
            'kamt': f'=IF(AND({okr},{t}<=3),CHOOSE({t},-{amt},-{amt},{amt}),0)',
            'xk': f'=IF(AND({okr},{x}>0,{t}<=2),{x}*100+{c("mi")},0)',
            'sk': f'=IF({okr},{du}*100000+{SK_OFF["tz"] + r - R0 + 1},0)',
            'qsk': f'=IF(AND({okr},{t}=4),{du}*100000+{SK_OFF["tzq"] + r - R0 + 1},0)',
            'dk': f'=IF({okr},{du}*100000+{SK_OFF["tz"] + r - R0 + 1},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("type"))}=""', '类型没选'),
            (f'{t}=0', '类型只选 ' + '、'.join(TZ_TYPES)),
            (f'{tr(c("party"))}=""', '没填往来单位'),
            (f'{p}=0', '往来单位不在【往来单位】表'),
            (f'NOT({pv(p)})', '【往来单位】表这个单位那一行有问题'),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'),
            (f'N({c("amt")})=0', '金额是 0'),
            (f'AND({tr(c("proj"))}<>"",{x}=0)', '项目不在【项目】表'),
            (f'AND({tr(c("proj"))}<>"",NOT({xv(x)}))', '【项目】表这个项目那一行有问题'),
            (f'AND({t}<=2,{x}=0,{tr(c("bk"))}="")', '折让要填项目或版块（冲减哪个版块）'),
            (f'AND({t}<=3,{bku}<0)', '版块要填 ④ 的版块名称或「公共」'),
            (f'AND({t}=1,{bku}={PUB})', f'收入折让要记到业务版块（不能是{PUB_NAME}）'),
            (f'AND({t}=4,{tr(c("peer"))}="")', '往来抵账要填对方单位（我们欠的那家）'),
            (f'AND({t}=4,{q_}=0)', '对方单位不在【往来单位】表'),
            (f'AND({t}=4,NOT({pv(q_)}))', '【往来单位】表对方单位那一行有问题'),
            (f'AND({t}=4,{q_}={p})', '往来抵账的两家是同一家（不用记）'),
            (f'AND({t}<4,{tr(c("peer"))}<>"")', '注意：只有往来抵账才用对方单位（不算）'),
            (f'AND({t}=4,{tr(c("proj"))}<>"")', '注意：往来抵账不用填项目（不算）'),
            (f'N({c("amt")})<0', '注意：金额是负数（一般填正数）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TZ_HIDDEN, {'date_u': DATE, 'dh': MONEY, 'dq': MONEY, 'kamt': MONEY, 'k': '0', 'sk': '0', 'qsk': '0', 'dk': '0'})
    finish(ws, C, TZ_HIDDEN, C['tip'], TZ1, last)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{TZ1}', warn=True)
    dv(ws, ','.join(TZ_TYPES), f'{C["type"]}{R0}:{C["type"]}{TZ1}')
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{TZ1}', warn=True)
    dv(ws, '=L_版块', f'{C["bk"]}{R0}:{C["bk"]}{TZ1}', warn=True)
    dv(ws, '=L_单位', f'{C["peer"]}{R0}:{C["peer"]}{TZ1}', warn=True)


# ===================================================================== 承兑汇票台帐
def build_pj(ws):
    C = PJc
    fm = {'no': TEXT, 'amt': MONEY, 'issue': DATE_CN, 'due': DATE_CN, 'got': DATE_CN, 'out_d': DATE_CN, 'fee': MONEY}
    last = list_sheet(ws, PJ_SPEC, C, PJ_INPUT, PJ_HIDDEN, PJ1, f'{CO} · 承兑汇票台帐（一张票一行：收到的、开出的）',
                      '收到的票：票据号码、票面金额、到期日期、收到日期、从谁收到（往来单位：冲他欠我们的款）。去向：背书转让（填背书给谁：冲我们欠他的款）、贴现（填贴现利息：'
                      '记财务费用）、托收、退回（还给前手：加回他欠我们的）；空着＝还在手上。贴现、托收的钱到了，在资金台帐记一行「承兑汇票到账」填票据号（到账金额＝票面－贴现利息）。'
                      '开出的票（我们开给供应商的）：方向选开出、开给谁（冲我们欠他的款），到期付款在资金台帐记「承兑汇票兑付」填票据号。开账那天手上的票、没兑付的开出票也记在这里'
                      '（收到／开出日期填开账以前的）：算期初，不冲往来。',
                      {'no': 22, 'kind': 13, 'dir': 8, 'amt': 14, 'issue': 15, 'due': 15, 'drawer': 16, 'acceptor': 16, 'got': 15, 'from': 18,
                       'out': 10, 'out_d': 15, 'to': 16, 'fee': 11, 'note': 14, 'state': 15, 'days': 10, 'cash': 13, 'tip': 40},
                      'B4', TAB_PURPLE, note_h=86, hdr_h=72, fmts=fm)
    for r in range(R0, PJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        d, o, f_, t_ = c('dir_i'), c('out_i'), c('f_i'), c('t_i')
        gu, ou = c('got_u'), c('outd_u')
        content = _content(c('no'), c('amt'), c('got'), c('from'))
        amt = f'N({c("amt")})'
        okc = (f'AND({c("key")}<>"",{c("first")}=1,{d}>0,ISNUMBER({c("amt")}),{amt}>0,ISNUMBER({c("due")}),{gu}>0,{mon(gu)}<={N_MON},{pv(f_)},'
               f'{numok(c("fee"))},OR({tr(c("issue"))}="",ISNUMBER({c("issue")})),'
               f'IF({d}=1,IF({tr(c("out"))}="",TRUE,AND({o}>0,{ou}>0,{ou}>={gu},{ou}>=开账日,{mon(ou)}<={N_MON},IF({o}=1,{pv(t_)},TRUE))),'
               f'{tr(c("out"))}=""))')
        okr = f'{c("ok")}=1'
        cash = c('cash')
        f = {
            'key': f'=IF({tr(c("no"))}="","",{skey(c("no"))})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${PJ1},0)={j},1,0))',
            'dir_i': f'=IF({tr(c("dir"))}="",0,{code_of(c("dir"), PJ_DIRS)})',
            'out_i': f'=IF({tr(c("out"))}="",0,{code_of(c("out"), PJ_OUTS)})',
            'got_u': '=' + dval(c('got')),
            'outd_u': '=' + dval(c('out_d')),
            'f_i': '=' + idx(c('from'), '单位'),
            't_i': '=' + idx(c('to'), '单位'),
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mg': f'=IF({okr},MAX(0,{mon(gu)}),-1)',
            'mo': f'=IF(AND({okr},{o}>0),{mon(ou)},{FAR})',
            'open': f'=IF(AND({okr},{gu}<开账日),1,0)',
            'hg': f'=IF(AND({okr},{c("open")}=0),IF({d}=1,-{amt},{amt}),0)',
            'ho_i': f'=IF(AND({okr},{o}=1),{t_},IF(AND({okr},{o}=4),{f_},0))',
            'ho': f'=IF({c("ho_i")}>0,{amt},0)',
            'tr': f'=IF(AND({okr},OR({o}=2,{o}=3)),{amt}-IF({o}=2,N({c("fee")}),0),0)',
            'fk': f'=IF(AND({okr},{o}=2,N({c("fee")})<>0),({PUB}*100+{LF["ef"]})*100+{c("mo")},0)',
            'gsk': f'=IF(AND({okr},{c("open")}=0),{gu}*100000+{SK_OFF["pjg"] + j},0)',
            'osk': f'=IF({c("ho_i")}>0,{ou}*100000+{SK_OFF["pjo"] + j},0)',
            'dk': f'=IF({okr},INT({c("due")})*10000+{j},0)',
            'cash': f'=IF({okr},ABS(SUMIFS({zj_("net")},{zj_("bl_i")},{j},{zj_("eff")},">={CT["票据兑现"]}")),"")',
        }
        due_passed = f'INT(N({c("due")}))<最后记录日'
        f['state'] = (f'=IF({c("ok")}=0,"",IF({d}=2,IF(N({cash})>={amt}-0.005,"已兑付",IF({due_passed},"到期未付","未兑付")),'
                      f'CHOOSE({o}+1,IF({due_passed},"在手（已到期）","在手"),"已背书",IF(N({cash})>={c("tr")}-0.005,"已贴现·钱到了","已贴现·钱没到"),'
                      f'IF(N({cash})>={c("tr")}-0.005,"已托收·钱到了","已托收·钱没到"),"已退回")))')
        f['days'] = (f'=IF(AND({okr},OR(AND({d}=1,{o}=0),AND({d}=2,N({cash})<{amt}-0.005))),INT(N({c("due")}))-最后记录日,"")')
        f['tip'] = codechain([
            (f'{tr(c("no"))}=""', '没填票据号码'),
            (f'{c("first")}=0', '票据号码重复（只认第一个）'),
            (f'{tr(c("dir"))}=""', '收到还是开出没选'),
            (f'{d}=0', '只选 收到 或 开出'),
            (f'NOT(ISNUMBER({c("amt")}))', '票面金额要填数字'),
            (f'{amt}<=0', '票面金额要大于 0'),
            (f'NOT(ISNUMBER({c("due")}))', '没填到期日期（要填日期）'),
            (f'AND({tr(c("issue"))}<>"",NOT(ISNUMBER({c("issue")})))', '出票日期要填日期'),
            (f'AND({tr(c("got"))}<>"",{gu}=0)', DATE_BAD),
            (f'{gu}=0', '没填收到／开出日期'),
            (f'{mon(gu)}>{N_MON}', MON_MSG),
            (f'{tr(c("from"))}=""', '没填从谁收到／开给谁'),
            (f'{f_}=0', '从谁收到／开给谁不在【往来单位】表'),
            (f'NOT({pv(f_)})', '【往来单位】表这个单位那一行有问题'),
            (f'NOT({numok(c("fee"))})', '贴现利息要填数字'),
            (f'AND({d}=2,{tr(c("out"))}<>"")', '开出的票不用填去向（到期付款记在资金台帐）'),
            (f'AND({tr(c("out"))}<>"",{o}=0)', '去向只选 ' + '、'.join(PJ_OUTS)),
            (f'AND({o}>0,{tr(c("out_d"))}<>"",{ou}=0)', DATE_BAD),
            (f'AND({o}>0,{ou}=0)', '填了去向要填去向日期'),
            (f'AND({o}>0,{ou}<{gu})', '去向日期早于收到日期'),
            (f'AND({o}>0,{gu}<开账日,{ou}<开账日)', '（开账以前就处理掉了，不算）'),
            (f'AND({o}>0,{ou}<开账日)', '去向日期在开账以前（收到日期在开账以后）'),
            (f'AND({o}>0,{mon(ou)}>{N_MON})', MON_MSG),
            (f'AND({o}=1,{tr(c("to"))}="")', '背书转让要填背书给谁'),
            (f'AND({o}=1,{t_}=0)', '背书给谁不在【往来单位】表'),
            (f'AND({o}=1,NOT({pv(t_)}))', '【往来单位】表背书给的那个单位那一行有问题'),
            (f'AND({o}<>1,{tr(c("to"))}<>"")', '注意：只有背书转让才用背书给谁（不算）'),
            (f'AND({o}<>2,N({c("fee")})<>0)', '注意：只有贴现才用贴现利息（不算）'),
            (f'AND(ISNUMBER({c("due")}),INT(N({c("due")}))<{gu})', '注意：到期日期早于收到日期'),
            (f'AND({okr},OR({o}=2,{o}=3),N({cash})=0,{ou}<最后记录日-10)', '注意：贴现、托收十天了，资金台帐还没记到账（填票据号）'),
            (f'AND({okr},OR({o}=2,{o}=3),N({cash})<>0,ABS(N({cash})-{c("tr")})>0.005)', '注意：到账金额跟票面－贴现利息不一样'),
            (f'AND({okr},{d}=1,{o}=0,N({cash})<>0)', '注意：资金台帐记了到账，这张票的去向还没填（贴现、托收）'),
            (f'AND({okr},OR(AND({d}=1,{o}=0),AND({d}=2,N({cash})<{amt}-0.005)),INT(N({c("due")}))<最后记录日)', '注意：已经到期了'),
            (f'AND({okr},OR(AND({d}=1,{o}=0),AND({d}=2,N({cash})<{amt}-0.005)),INT(N({c("due")}))-最后记录日<=提醒天数)', '注意：快到期了'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, PJ_HIDDEN, {'got_u': DATE, 'outd_u': DATE, 'hg': MONEY, 'ho': MONEY, 'tr': MONEY, 'cash': MONEY, 'fk': '0', 'gsk': '0',
                                    'osk': '0', 'dk': '0', 'days': '0;[Red]-0;0'})
    finish(ws, C, PJ_HIDDEN, C['tip'], PJ1, last)
    print_to_last(ws, [C['no'], C['amt']], C['err'], last, PJ1)
    dv(ws, ','.join(PJ_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{PJ1}')
    dv(ws, ','.join(PJ_DIRS), f'{C["dir"]}{R0}:{C["dir"]}{PJ1}')
    dv(ws, '=L_单位', f'{C["from"]}{R0}:{C["from"]}{PJ1}', warn=True)
    dv(ws, ','.join(PJ_OUTS), f'{C["out"]}{R0}:{C["out"]}{PJ1}')
    dv(ws, '=L_单位', f'{C["to"]}{R0}:{C["to"]}{PJ1}', warn=True)


# ===================================================================== 期初余额
def build_qc(ws):
    C = QCc
    names = [n_ for n_, _ in QC_ITEMS]
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开账那天：上面几张表以外的）',
                      '开账那天的余额，资金账户（【基础资料】②）、往来单位的应收应付和其他往来（【往来单位】）、矿产品库存（【矿产品】）、车辆设备（【车辆设备】）、'
                      '手上的承兑汇票和没兑付的开出票（【承兑汇票台帐】）、开账前已付开账以后才摊的费用（【费用登记】开账前已付）以外的，在这里填：借款、应交税费、'
                      '没有往来单位的其他应收应付和应付工资、开账前买的车辆设备还没付清的、实收资本。金额都填正数。未分配利润＝开账那天的资产－负债－实收资本（自动倒算）。',
                      {'item': 40, 'amt': 14, 'note': 30, 'tip': 30}, 'B4', TAB_GREEN, note_h=58, hdr_h=36, fmts={'amt': MONEY})
    for i, n_ in enumerate(names):
        ws[f'{C["item"]}{R0 + i}'] = n_
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {
            'it': f'=IF({tr(c("item"))}="",0,{code_of(c("item"), names)})',
            'ok': f'=IF(AND({c("it")}>0,ISNUMBER({c("amt")})),1,0)',
            'tip': codechain([
                (f'{c("it")}=0', '项目只选 ' + '、'.join(names)),
                (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
                (f'N({c("amt")})<0', '注意：金额是负数（一般填正数）'),
            ], empty_if=f'AND({tr(c("item"))}="",{tr(c("amt"))}="")'),
        }
        put(ws, r, C, f, QC_HIDDEN)
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    dv(ws, ','.join(names), f'{C["item"]}{R0}:{C["item"]}{QC1}')
