"""Entry book, part 3: 资金台帐 (mixed entry, running balance), 工资表, 商贸进货, 商贸销售, 商贸库存, 往来调整, 发票登记, 期初余额."""
from ebase112 import *

T = CT


def _content(*cells):
    return 'OR(' + ','.join(f'{tr(x)}<>""' for x in cells) + ')'


def _first(t):
    return f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'


def _named(name, t):
    """the category with this name, or the first category of type t"""
    return f'IFERROR(INDEX(类别,MATCH("{name}",类别,0))&"",{_first(t)})'


# ===================================================================== 资金台帐
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT + ZJ_CALC, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行，余额即时算）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、对方（往来单位或人员）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。收支类别'
                      '（淡绿）自动带：填了对方账户＝内部转账；对方是人员：支出＝司机预支（不是驾驶员的＝发工资），收入＝司机还款；对方是往来单位：客户收钱＝收运费，付加气站＝付加气款、'
                      '修理厂＝付修车款、外部车主＝付外部车运费、供应商＝付进货款；别的从下拉选。车辆费用类（直接付的加气、修车、保险…）填车号算到那台车（外部车按它的结算方式从运费扣）；'
                      '费用、其他收入按板块（淡绿＝类别的，可以改）；司机往来进司机的备用金；发工资冲应付工资；缴税冲应交税费。红字的行钱照样算在账户上，分类算「待查」（资产负债表一行，'
                      '首页有提示）。可以在下面接着记，不要在中间插行。',
                      {'date': 15, 'acct': 14, 'party': 14, 'veh': 10, 'cat': 13, 'bk': 7, 'memo': 22, 'inc': 13, 'out': 13, 'bal': 14, 'peer': 13,
                       'inv': 7, 'note': 14, 'tip': 44},
                      'D4', TAB_GREEN, note_h=100, hdr_h=58, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'veh': TEXT})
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
        p, d, v, ct, cat_i, own, q_ = c('p'), c('d'), c('v'), c('ct'), c('cat_i'), c('own'), c('q')
        content = (f'OR({tr(c("date"))}<>"",N({c("inc")})<>0,N({c("out")})<>0,{tr(c("memo"))}<>"",{tr(c("party"))}<>"",'
                   f'{tr(c("veh"))}<>"",{tr(c("peer"))}<>"")')
        inc_pos = f'N({c("inc")})>0'
        ptype = f'N(INDEX(单位类型码,MAX(1,{p})))'
        out_by = (f'CHOOSE(MAX(1,{ptype}),{_first(T["付款"])},{_named("付进货款", T["付款"])},{_named("付外部车运费", T["付款"])},'
                  f'{_named("付加气款", T["付款"])},{_named("付修车款", T["付款"])},{_named("付其他欠款", T["付款"])})')
        in_by = f'IF({ptype}=1,{_first(T["收款"])},{_named("其他收款", T["收款"])})'
        unit_cat = f'IF(AND({ptype}=1,{inc_pos}),{_first(T["收款"])},IF({ptype}=1,{_first(T["付款"])},IF({inc_pos},{in_by},{out_by})))'
        post = f'N(INDEX(人员岗位码,MAX(1,{d})))'
        person_cat = (f'IF({inc_pos},{_named("司机还款", T["司机往来"])},IF({post}=1,{_named("司机预支", T["司机往来"])},'
                      f'{_first(T["发工资"])}))')
        calc_cell(ws, r, C['cat'], (f'=IF(NOT({content}),"",IF({tr(c("peer"))}<>"",{_first(T["内部转账"])},'
                                    f'IF(AND({d}>0,{p}<=0),{person_cat},IF({p}>0,{unit_cat},""))))'), GEN)
        cbk = f'N(INDEX(类别板块码,MAX(1,{cat_i})))'
        calc_cell(ws, r, C['bk'], (f'=IF(NOT({content}),"",IF(OR({ct}={T["车辆费用"]},{ct}={T["费用"]},{ct}={T["其他收入"]}),'
                                   f'{bk_name(cbk)},""))'), GEN)
        du = c('du')
        md = mon(du)
        pi = idx(c('peer'), '账户')
        typed = bk_code(c('bk'))
        bku, eff = c('bk_u'), c('eff')
        pl = f'OR({ct}={T["费用"]},{ct}={T["其他收入"]})'
        cat_ok = f'AND({cat_i}>0,INDEX(类别有效,MAX(1,{cat_i}))=1)'
        veh_bad = f'AND({tr(c("veh"))}<>"",NOT({vv(v)}))'
        bad = (f'OR(NOT({cat_ok}),AND(OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["往来款"]}),NOT({pv(p)})),'
               f'AND(OR({ct}={T["司机往来"]},{ct}={T["发工资"]}),NOT({dvv(d)})),'
               f'AND({pl},{bku}<1),AND({ct}={T["车辆费用"]},{veh_bad}),AND({ct}={T["车辆费用"]},{c("ded")}=1,NOT({pv(q_)})),'
               f'AND({ct}={T["购车"]},NOT({vv(v)})),AND({ct}={T["内部转账"]},{c("peer_i")}=0),AND({ct}<>{T["内部转账"]},{c("peer_i")}>0))')
        okr = f'{c("ok")}=1'
        f = {
            'du': '=' + dval(c('date')),
            'acc_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户有效,1)=1,1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'ok': (f'=IF(AND({du}>=开账日,{md}<={N_MON},{c("acc_i")}>0,INDEX(账户有效,MAX(1,{c("acc_i")}))=1,{numok(c("inc"), c("out"))},'
                   f'OR(N({c("inc")})<>0,N({c("out")})<>0),OR(N({c("inc")})=0,N({c("out")})=0)),1,0)'),
            'mi': f'=IF({okr},{md},0)',
            'acc_t': f'=IF({c("acc_i")}=0,0,N(INDEX(账户类型码,{c("acc_i")})))',
            'cat_i': '=' + idx_or_bad(c('cat'), '类别'),
            'ct': f'=IF({cat_i}<=0,0,N(INDEX(类别类型码,{cat_i})))',
            'grp': f'=IF({ct}={T["车辆费用"]},N(INDEX(类别组,MAX(1,{cat_i}))),0)',
            'p': '=' + idx_or_bad(c('party'), '单位'),
            'd': '=' + idx_or_bad(c('party'), '人员'),
            'v': '=' + veh_main(c('veh')),
            'own': f'=IF({v}>0,N(INDEX(车辆类别码,{v})),0)',
            'q': f'=IF({own}=2,N(INDEX(车辆结算单位,MAX(1,{v}))),0)',
            'ded': f'=IF(AND({ct}={T["车辆费用"]},{own}=2,N(INDEX(车辆结算方式码,MAX(1,{v})))<>2),1,0)',
            'peer_i': f'=IF({pi}={c("acc_i")},0,{pi})',
            'bk_u': (f'=IF({ct}={T["车辆费用"]},{B_YS},IF({pl},IF({typed}>0,{typed},IF({typed}<0,-1,IF({cbk}>0,{cbk},{B_GG}))),0))'),
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad},0,{ct}))',
            'net': f'=IF({okr},ROUND(N({c("inc")})-N({c("out")}),2),0)',
            'su': f'=IF(OR({eff}={T["收款"]},{eff}={T["付款"]}),{p},IF(AND({eff}={T["车辆费用"]},{c("ded")}=1),{q_},0))',
            'sk': f'=IF({c("su")}>0,{du}*100000+{SK_OFF["zj"] + j},0)',
            'vk': f'=IF(AND({eff}={T["车辆费用"]},{v}>0),{du}*100000+{VK_OFF["zj"] + j},0)',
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
            (f'INDEX(账户有效,MAX(1,{c("acc_i")}))<>1', '【基础资料】② 这个账户那一行有问题'),
            (f'NOT({numok(c("inc"), c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({tr(c("peer"))}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（从下拉选）'),
            (f'{cat_i}<0', '收支类别不在【基础资料】③'),
            (f'NOT({cat_ok})', '【基础资料】③ 这个类别那一行有问题'),
            (f'AND(OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["往来款"]}),{tr(c("party"))}="")', '收款、付款、往来款要填对方（往来单位）'),
            (f'AND(OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["往来款"]}),{p}<0)', '对方不在【往来单位】'),
            (f'AND(OR({ct}={T["收款"]},{ct}={T["付款"]},{ct}={T["往来款"]}),NOT({pv(p)}))', '【往来单位】这个单位那一行有问题'),
            (f'AND(OR({ct}={T["司机往来"]},{ct}={T["发工资"]}),{tr(c("party"))}="")', '司机往来、发工资要填对方（人员）'),
            (f'AND(OR({ct}={T["司机往来"]},{ct}={T["发工资"]}),{d}<0)', '对方不在【人员】'),
            (f'AND(OR({ct}={T["司机往来"]},{ct}={T["发工资"]}),NOT({dvv(d)}))', '【人员】这个人那一行有问题'),
            (f'AND({pl},{bku}=-1)', '板块只填 运输、商贸、公共'),
            (f'AND({ct}={T["车辆费用"]},{tr(c("veh"))}<>"",{v}<0)', '车号不在【车辆信息】'),
            (f'AND({ct}={T["车辆费用"]},{veh_bad})', '【车辆信息】这台车那一行有问题'),
            (f'AND({ct}={T["车辆费用"]},{c("ded")}=1,{q_}=0)', '外部车没设结算单位（扣不了运费）'),
            (f'AND({ct}={T["车辆费用"]},{c("ded")}=1,NOT({pv(q_)}))', '外部车的结算单位那一行有问题'),
            (f'AND({ct}={T["购车"]},{tr(c("veh"))}="")', '购车款要填车号（【车辆信息】的车）'),
            (f'AND({ct}={T["购车"]},NOT({vv(v)}))', '车号不在【车辆信息】，或者那一行有问题'),
            (f'AND({ct}={T["内部转账"]},{c("peer_i")}=0)', '内部转账要填对方账户'),
            (f'AND({ct}<>{T["内部转账"]},{c("peer_i")}>0)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}={T["车辆费用"]},{tr(c("veh"))}="")', '注意：车辆费用没填车号（算运输的，不分车）'),
            (f'AND({ct}={T["购车"]},{own}=1,N(INDEX({cl_("cost")},MAX(1,{v})))=0)', '注意：这台车没填原值（车款算不到车上）'),
            (f'AND({tr(c("veh"))}<>"",{ct}<>{T["车辆费用"]},{ct}<>{T["购车"]})', '注意：只有车辆费用、购车款才用车号（这个不算）'),
            (f'AND({tr(c("bk"))}<>"",NOT({pl}),{ct}<>{T["车辆费用"]})', '注意：只有费用、其他收入才用板块（这个不算）'),
            (f'AND({ct}={T["内部转账"]},{tr(c("party"))}<>"")', '注意：内部转账不用填对方（不算）'),
            (f'AND({ct}={T["收款"]},{p}>0,N(INDEX(单位类型码,MAX(1,{p})))<>1,{inc_pos})', '注意：收款的单位不是客户（算预付冲回）'),
            (f'AND({c("ok")}=1,N({K_}{r})<-0.005,{c("acc_t")}<>2)', '注意：这个账户的余额是负数'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'du': DATE, 'net': MONEY, 'bal': MONEY, 'pbal': MONEY, 'sk': '0', 'vk': '0'})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_对方', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', stop=False)
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, ','.join(BKS), f'{C["bk"]}{R0}:{C["bk"]}{ZJ1}')
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{ZJ1}', stop=False)


# ===================================================================== 工资表
def build_gz(ws):
    C = GZc
    fm = {'month': MONTH_CN, 'base': MONEY, 'allow': MONEY, 'deduct': MONEY, 'adj': MONEY, 'total': MONEY_Z, 'veh': TEXT}
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT + GZ_CALC, GZ_HIDDEN, GZ1, f'{CO} · 工资表（基本工资、补贴、扣款；提成按拉运登记自动算）',
                      '一个人一个月一行：月份★（填那个月任一天）、姓名★（【人员】）。自有车司机每一趟的提成在拉运登记就算好了（按线路的提成单价），这里只填基本工资（淡绿＝【人员】的月基本工资；'
                      '只拿提成的空着）、补贴、扣款，提成要调整的填提成调整（例如抹零少给 40 填 −40）。车号淡绿＝人员的常开车号，基本工资、补贴、扣款算到这台车的单车利润。应发、已发、'
                      '还欠多少看报表本【司机汇总】；发工资在资金台帐记「发工资」（对方选这个人）。',
                      {'month': 13, 'name': 12, 'veh': 11, 'base': 12, 'allow': 11, 'deduct': 11, 'adj': 11, 'total': 12, 'note': 18, 'tip': 36},
                      'C4', TAB_GREEN, note_h=72, hdr_h=58, fmts=fm)
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        content = _content(c('month'), c('name'), c('allow'), c('deduct'), c('adj'), c('note'))
        d, du = c('d'), c('du')
        nc = lambda body: f'=IF(NOT({content}),"",{body})'
        calc_cell(ws, r, C['veh'], nc(f'IF({d}>0,INDEX(人员车号,{d})&"","")'), TEXT)
        calc_cell(ws, r, C['base'], nc(f'IF(AND({d}>0,N(INDEX(人员基本工资,MAX(1,{d})))<>0),INDEX(人员基本工资,MAX(1,{d})),"")'), MONEY)
        md = mon(du)
        nums = numok(c('base'), c('allow'), c('deduct'), c('adj'))
        okr = f'{c("ok")}=1'
        f = {
            'du': '=' + dval(c('month')),
            'd': '=' + idx_or_bad(c('name'), '人员'),
            'v': '=' + veh_main(c('veh')),
            'bk': f'=IF({d}>0,N(INDEX(人员板块码,{d})),0)',
            'total': nc(f'ROUND(N({c("base")})+N({c("allow")})-N({c("deduct")})+N({c("adj")}),2)'),
            'ok': f'=IF(AND({du}>=DATE(YEAR(开账日),MONTH(开账日),1),{md}<={N_MON},{dvv(d)},{nums}),1,0)',
            'mi': f'=IF({okr},{md},0)',
            'vk': f'=IF(AND({okr},{c("bk")}={B_YS},{c("v")}>0),DATE(YEAR({du}),MONTH({du})+1,0)*100000+{VK_OFF["gz"] + j},0)',
        }
        f['tip'] = codechain([(f'AND({tr(c("month"))}<>"",{du}=0)', DATE_BAD), (f'{du}=0', '没填月份'),
                              (f'{du}<DATE(YEAR(开账日),MONTH(开账日),1)', '（开账以前的月份，不算）'), (f'{md}>{N_MON}', MON_MSG),
                              (f'{tr(c("name"))}=""', '没填姓名'),
                              (f'{d}<0', '姓名不在【人员】'),
                              (f'NOT({dvv(d)})', '【人员】这个人那一行有问题'),
                              (f'NOT({nums})', '工资要填数字'),
                              (f'{c("v")}<0', '注意：车号不在【车辆信息】（不算到车上）')], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GZ_HIDDEN, {'du': DATE, 'total': MONEY_Z, 'vk': '0'})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    print_to_last(ws, [C['month'], C['name']], C['err'], last, GZ1, portrait=True)
    dv(ws, '=L_人员', f'{C["name"]}{R0}:{C["name"]}{GZ1}', warn=True)
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{GZ1}', warn=True)


# ===================================================================== 商贸进货
def build_cg(ws):
    C = CGc
    fm = {'date': DATE_CN, 'gross': QTY, 'tare': QTY, 'net': QTY, 'price': '#,##0.00##', 'amt': MONEY, 'fee': MONEY, 'veh': TEXT}
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT + CG_CALC, CG_HIDDEN, CG1, f'{CO} · 商贸进货（煤炭、砂石料、粉煤灰…一车一行）',
                      '每进一车（或一批）记一行：日期★、供应商★（往来单位）、货物★、车号、毛重、皮重 → 净重（淡绿，可以改）、单价 → 金额（淡绿＝净重×单价，可以直接改）。运费：外雇车拉的、'
                      '另外付的运费填这里（算进商贸成本），运费付给谁填往来单位（空着＝供应商包运，跟货款一起欠供应商）；自己的车拉的不填运费，在拉运登记记一车「商贸自运」。购买方：'
                      '这一车是给哪个客户进的（填了算那个客户的商贸利润）。付款在资金台帐记「付进货款」。',
                      {'date': 15, 'party': 16, 'goods': 9, 'veh': 10, 'gross': 8, 'tare': 8, 'net': 8, 'price': 9, 'amt': 12, 'fee': 10,
                       'fpay': 13, 'buyer': 14, 'inv': 6, 'note': 16, 'tip': 36}, 'C4', TAB_PURPLE, note_h=86, hdr_h=58, fmts=fm)
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        content = _content(c('date'), c('party'), c('goods'), c('veh'), c('gross'), c('tare'), c('price'), c('fee'), c('fpay'), c('buyer'),
                           c('note'))
        nc = lambda body: f'=IF(NOT({content}),"",{body})'
        calc_cell(ws, r, C['net'], nc(f'IF(AND(ISNUMBER({c("gross")}),ISNUMBER({c("tare")})),ROUND({c("gross")}-{c("tare")},2),"")'), QTY)
        calc_cell(ws, r, C['amt'], nc(f'IF(AND(ISNUMBER({c("net")}),ISNUMBER({c("price")})),ROUND({c("net")}*{c("price")},2),"")'), MONEY)
        du, p, fp, b = c('du'), c('p'), c('fp'), c('b')
        md = mon(du)
        nums = numok(c('gross'), c('tare'), c('net'), c('price'), c('amt'), c('fee'))
        fpu = c('fp_u')
        okr = f'{c("ok")}=1'
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{pv(p)},{tr(c("goods"))}<>"",{nums},OR(N({c("amt")})<>0,N({c("fee")})<>0),'
               f'OR(N({c("fee")})=0,{pv(fpu)}),OR({tr(c("buyer"))}="",{pv(b)}))')
        f = {
            'du': '=' + dval(c('date')),
            'p': '=' + idx_or_bad(c('party'), '单位'),
            'fp': '=' + idx_or_bad(c('fpay'), '单位'),
            'b': '=' + idx_or_bad(c('buyer'), '单位'),
            'fp_u': f'=IF(N({c("fee")})=0,0,IF({tr(c("fpay"))}="",{p},{fp}))',
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({okr},{md},0)',
            'cost': f'=IF({okr},ROUND(N({c("amt")})+N({c("fee")}),2),0)',
            'sk': f'=IF({okr},{du}*100000+{SK_OFF["cg"] + j},0)',
            'fsk': f'=IF(AND({okr},N({c("fee")})<>0,{fpu}<>{p}),{du}*100000+{SK_OFF["cgf"] + j},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("party"))}=""', '没填供应商'),
            (f'{p}<0', '供应商不在【往来单位】'),
            (f'NOT({pv(p)})', '【往来单位】这个供应商那一行有问题'),
            (f'{tr(c("goods"))}=""', '没填货物'),
            (f'NOT({nums})', '重量、单价、金额、运费要填数字'),
            (f'AND(N({c("amt")})=0,N({c("fee")})=0)', '没填金额'),
            (f'AND(N({c("fee")})<>0,{fp}<0)', '运费付给的单位不在【往来单位】'),
            (f'AND(N({c("fee")})<>0,NOT({pv(fpu)}))', '运费付给的单位那一行有问题'),
            (f'{b}<0', '购买方不在【往来单位】'),
            (f'AND({tr(c("buyer"))}<>"",NOT({pv(b)}))', '购买方那一行有问题'),
            (f'N({c("net")})>200', '注意：净重超过 200，是不是填成公斤了？'),
            (f'AND(ISNUMBER({c("net")}),ISNUMBER({c("gross")}),ISNUMBER({c("tare")}),ABS({c("net")}-({c("gross")}-{c("tare")}))>0.005)',
             '注意：净重跟毛重－皮重不一样'),
            (f'AND(N({c("fee")})=0,{tr(c("fpay"))}<>"")', '注意：没填运费，运费付给不算'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'du': DATE, 'cost': MONEY, 'sk': '0', 'fsk': '0'})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['party'], C['amt']], C['err'], last, CG1)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{CG1}', warn=True)
    dv(ws, '=L_单位', f'{C["fpay"]}{R0}:{C["fpay"]}{CG1}', warn=True)
    dv(ws, '=L_单位', f'{C["buyer"]}{R0}:{C["buyer"]}{CG1}', warn=True)
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{CG1}', stop=False)
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{CG1}', stop=False)


# ===================================================================== 商贸销售
def build_xs(ws):
    C = XSc
    fm = {'date': DATE_CN, 'gross': QTY, 'tare': QTY, 'net': QTY, 'price': '#,##0.00##', 'amt': MONEY, 'fee': MONEY, 'rate': RATE,
          'tax': MONEY, 'veh': TEXT}
    last = list_sheet(ws, XS_SPEC, C, XS_INPUT + XS_CALC, XS_HIDDEN, XS1, f'{CO} · 商贸销售（煤炭、砂石料…卖给客户，一车一行）',
                      '每卖一车（或一批）记一行：日期★、客户★、货物★、车号、毛重、皮重 → 净重、单价（含票价） → 金额（淡绿，可以直接改）。运费：另外向客户收的运费填这里（算商贸收入）。'
                      '开票：开票的填「是」，税款淡绿＝金额÷(1＋税点)×税点（税点淡绿＝客户的开票税点，没填按【基础资料】的默认税点），记商贸的税金、应交税费；交税时资金台帐记「缴纳增值税」。'
                      '自己的车送的，另外在拉运登记记一车「商贸自运」（算运输的收入、商贸的运费成本）。收钱在资金台帐记「收货款」。',
                      {'date': 15, 'party': 16, 'goods': 9, 'veh': 10, 'gross': 8, 'tare': 8, 'net': 8, 'price': 9, 'amt': 12, 'fee': 10, 'inv': 6,
                       'rate': 7, 'tax': 10, 'contract': 9, 'note': 16, 'tip': 36}, 'C4', TAB_PURPLE, note_h=86, hdr_h=72, fmts=fm)
    for r in range(R0, XS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        content = _content(c('date'), c('party'), c('goods'), c('veh'), c('gross'), c('tare'), c('price'), c('fee'), c('inv'), c('contract'),
                           c('note'))
        p, du = c('p'), c('du')
        nc = lambda body: f'=IF(NOT({content}),"",{body})'
        calc_cell(ws, r, C['net'], nc(f'IF(AND(ISNUMBER({c("gross")}),ISNUMBER({c("tare")})),ROUND({c("gross")}-{c("tare")},2),"")'), QTY)
        calc_cell(ws, r, C['amt'], nc(f'IF(AND(ISNUMBER({c("net")}),ISNUMBER({c("price")})),ROUND({c("net")}*{c("price")},2),"")'), MONEY)
        calc_cell(ws, r, C['rate'], nc(f'IF(AND({p}>0,N(INDEX(单位税点,MAX(1,{p})))>=0),INDEX(单位税点,MAX(1,{p})),默认税点)'), RATE)
        rt = f'IF({rate_of(c("rate"))}="",0,{rate_of(c("rate"))})'
        calc_cell(ws, r, C['tax'], nc(f'IF({tr(c("inv"))}="是",ROUND(N({c("amt")})/(1+{rt})*{rt},2),0)'), MONEY)
        md = mon(du)
        nums = numok(c('gross'), c('tare'), c('net'), c('price'), c('amt'), c('fee'), c('tax'))
        inv_ok = f'OR({tr(c("inv"))}="",{tr(c("inv"))}="是",{tr(c("inv"))}="否")'
        okr = f'{c("ok")}=1'
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{pv(p)},{tr(c("goods"))}<>"",{nums},OR(N({c("amt")})<>0,N({c("fee")})<>0),{inv_ok},'
               f'OR({tr(c("rate"))}="",{rate_of(c("rate"))}<>""))')
        f = {
            'du': '=' + dval(c('date')),
            'p': '=' + idx_or_bad(c('party'), '单位'),
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({okr},{md},0)',
            'rv': f'=IF({okr},ROUND(N({c("amt")})+N({c("fee")}),2),0)',
            'sk': f'=IF({okr},{du}*100000+{SK_OFF["xs"] + j},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("party"))}=""', '没填客户'),
            (f'{p}<0', '客户不在【往来单位】'),
            (f'NOT({pv(p)})', '【往来单位】这个客户那一行有问题'),
            (f'{tr(c("goods"))}=""', '没填货物'),
            (f'NOT({nums})', '重量、单价、金额、运费、税款要填数字'),
            (f'AND(N({c("amt")})=0,N({c("fee")})=0)', '没填金额'),
            (f'NOT({inv_ok})', '开票只填 是、否'),
            (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '税点要填数字（13% 这样）'),
            (f'AND({p}>0,N(INDEX(单位类型码,MAX(1,{p})))<>1)', '注意：这个单位不是客户类型'),
            (f'N({c("net")})>200', '注意：净重超过 200，是不是填成公斤了？'),
            (f'AND(ISNUMBER({c("net")}),ISNUMBER({c("gross")}),ISNUMBER({c("tare")}),ABS({c("net")}-({c("gross")}-{c("tare")}))>0.005)',
             '注意：净重跟毛重－皮重不一样'),
            (f'AND({tr(c("inv"))}<>"是",N({c("tax")})<>0)', '注意：没开票，税款不是 0'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, XS_HIDDEN, {'du': DATE, 'rv': MONEY, 'sk': '0'})
    finish(ws, C, XS_HIDDEN, C['tip'], XS1, last)
    print_to_last(ws, [C['date'], C['party'], C['amt']], C['err'], last, XS1)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{XS1}', warn=True)
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{XS1}', stop=False)
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{XS1}')


# ===================================================================== 商贸库存
def build_kc(ws):
    C = KCc
    last = list_sheet(ws, KC_SPEC, C, KC_INPUT, KC_HIDDEN, KC1, f'{CO} · 商贸库存（月底盘点煤场、料场还剩多少）',
                      '月底量一次还剩的货：盘点日期★（算那个月）、货物、数量、库存金额★（按进价）。同一个月几种货就几行（加起来）。有盘点的月份：商贸进货成本＝上次的库存＋这个月进货－这次的库存；'
                      '没盘点的月份当进货都用掉了（库存跟上次一样）。开账那天的库存填在【基础资料】① 。',
                      {'date': 15, 'goods': 14, 'qty': 10, 'amt': 14, 'note': 24, 'tip': 34}, 'B4', TAB_PURPLE, note_h=58, hdr_h=58,
                      fmts={'date': DATE_CN, 'qty': QTY, 'amt': MONEY})
    for r in range(R0, KC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        content = _content(c('date'), c('goods'), c('qty'), c('amt'), c('note'))
        du = c('du')
        md = mon(du)
        okr = f'{c("ok")}=1'
        f = {'du': '=' + dval(c('date')),
             'ok': f'=IF(AND({du}>=开账日,{md}<={N_MON},{numok(c("qty"), c("amt"))},ISNUMBER({c("amt")})),1,0)',
             'mi': f'=IF({okr},{md},0)',
             'tip': codechain(datechk(c('date'), du, '没填盘点日期', '（开账以前的，不算：开账那天的库存填在【基础资料】①）') + [
                 (f'NOT({numok(c("qty"), c("amt"))})', '数量、金额要填数字'),
                 (f'NOT(ISNUMBER({c("amt")}))', '没填库存金额（没有了填 0）')], empty_if=f'NOT({content})')}
        put(ws, r, C, f, KC_HIDDEN, {'du': DATE})
    finish(ws, C, KC_HIDDEN, C['tip'], KC1, last)
    print_to_last(ws, [C['date'], C['amt']], C['mi'], last, KC1, portrait=True)


# ===================================================================== 往来调整
def build_tz(ws):
    C = TZc
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT + TZ_CALC, TZ_HIDDEN, TZ1, f'{CO} · 往来调整（折让、坏账、抵账、外部车扣款、备用金抵工资）',
                      '不经过账户的往来调整记一行：收入折让＝客户少给的（冲应收、减收入）；成本折让＝供应商、修理厂少要的（冲应付、减成本）；坏账核销＝收不回来的（冲应收，记公共费用）；'
                      '往来抵账＝对象欠我们的跟我们欠「对方单位」的抵掉；外部车扣款＝从外部车运费里扣的罚款、管理费（冲应付外部车主，算运输的其他收入）；备用金抵工资＝司机手上的备用金'
                      '抵他的工资（对象填人员）。板块淡绿：折让、外部车扣款＝运输（商贸的折让改成商贸）。车号填了算到那台车。',
                      {'date': 15, 'type': 12, 'party': 16, 'amt': 12, 'bk': 8, 'veh': 10, 'peer': 16, 'memo': 22, 'note': 14, 'tip': 36},
                      'C4', TAB_PURPLE, note_h=72, hdr_h=72, fmts={'date': DATE_CN, 'amt': MONEY, 'veh': TEXT})
    for r in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        content = _content(c('date'), c('type'), c('party'), c('amt'), c('veh'), c('peer'), c('memo'))
        typ, du, p, d, q_, v = c('typ'), c('du'), c('p'), c('d'), c('q'), c('v')
        calc_cell(ws, r, C['bk'], f'=IF(NOT({content}),"",IF(OR({typ}=1,{typ}=2,{typ}=5),"运输",IF({typ}=3,"公共","")))', GEN)
        md = mon(du)
        typed = bk_code(c('bk'))
        okr = f'{c("ok")}=1'
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{typ}>0,{numok(c("amt"))},N({c("amt")})>0,OR({typ}=6,{pv(p)}),OR({typ}<>6,{dvv(d)}),'
               f'OR({typ}<>4,AND({pv(q_)},{q_}<>{p})),OR({c("bk_u")}>0,{typ}=4,{typ}=6),OR({tr(c("veh"))}="",{vv(v)}))')
        f = {
            'du': '=' + dval(c('date')),
            'typ': f'={code_of(c("type"), TZ_TYPES)}',
            'p': f'=IF({typ}=6,0,{idx_or_bad(c("party"), "单位")})',
            'd': f'=IF({typ}=6,{idx_or_bad(c("party"), "人员")},0)',
            'q': f'=IF({typ}=4,{idx_or_bad(c("peer"), "单位")},0)',
            'v': '=' + veh_main(c('veh')),
            'bk_u': (f'=IF(OR({typ}=1,{typ}=2),IF({typed}>0,IF({typed}=3,-1,{typed}),IF({typed}<0,-1,{B_YS})),IF({typ}=5,{B_YS},'
                     f'IF({typ}=3,{B_GG},0)))'),
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({okr},{md},0)',
            'sk': f'=IF(AND({okr},{typ}<>6),{du}*100000+{SK_OFF["tz"] + j},0)',
            'qsk': f'=IF(AND({okr},{typ}=4),{du}*100000+{SK_OFF["tzq"] + j},0)',
            'vk': f'=IF(AND({okr},{v}>0,OR({typ}=5,AND(OR({typ}=1,{typ}=2),{c("bk_u")}={B_YS}))),{du}*100000+{VK_OFF["tz"] + j},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("type"))}=""', '没选类型'),
            (f'{typ}<1', '类型只选 ' + '、'.join(TZ_TYPES)),
            (f'NOT({numok(c("amt"))})', '金额要填数字'),
            (f'N({c("amt")})<=0', '金额填正数'),
            (f'{tr(c("party"))}=""', '没填对象'),
            (f'AND({typ}<>6,{p}<0)', '对象不在【往来单位】'),
            (f'AND({typ}<>6,NOT({pv(p)}))', '【往来单位】这个单位那一行有问题'),
            (f'AND({typ}=6,{d}<0)', '备用金抵工资的对象要填【人员】的姓名'),
            (f'AND({typ}=6,NOT({dvv(d)}))', '【人员】这个人那一行有问题'),
            (f'AND({typ}=4,{tr(c("peer"))}="")', '往来抵账要填对方单位'),
            (f'AND({typ}=4,{q_}<0)', '对方单位不在【往来单位】'),
            (f'AND({typ}=4,{q_}={p})', '对方单位跟对象是同一个'),
            (f'AND({typ}=4,NOT({pv(q_)}))', '对方单位那一行有问题'),
            (f'AND(OR({typ}=1,{typ}=2),{c("bk_u")}<0)', '折让的板块只填 运输、商贸'),
            (f'AND({tr(c("veh"))}<>"",NOT({vv(v)}))', '车号不在【车辆信息】，或者那一行有问题'),
            (f'AND({tr(c("peer"))}<>"",{typ}<>4)', '注意：只有往来抵账才用对方单位（不算）'),
            (f'AND({tr(c("veh"))}<>"",{typ}<>1,{typ}<>2,{typ}<>5)', '注意：只有折让、外部车扣款才用车号（不算）'),
            (f'AND({tr(c("veh"))}<>"",OR({typ}=1,{typ}=2),{c("bk_u")}={B_SM})', '注意：商贸的折让不算到车上（车号不算）'),
            (f'AND({typ}=5,{p}>0,N(INDEX(单位类型码,MAX(1,{p})))<>3)', '注意：外部车扣款的对象不是外部车主类型'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TZ_HIDDEN, {'du': DATE, 'sk': '0', 'qsk': '0', 'vk': '0'})
    finish(ws, C, TZ_HIDDEN, C['tip'], TZ1, last)
    print_to_last(ws, [C['date'], C['party'], C['amt']], C['err'], last, TZ1)
    dv(ws, ','.join(TZ_TYPES), f'{C["type"]}{R0}:{C["type"]}{TZ1}')
    dv(ws, '=L_对方', f'{C["party"]}{R0}:{C["party"]}{TZ1}', stop=False)
    dv(ws, '=L_单位', f'{C["peer"]}{R0}:{C["peer"]}{TZ1}', warn=True)
    dv(ws, '运输,商贸', f'{C["bk"]}{R0}:{C["bk"]}{TZ1}')
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{TZ1}', warn=True)


# ===================================================================== 发票登记
def build_fp(ws):
    C = FPc
    last = list_sheet(ws, FP_SPEC, C, FP_INPUT, FP_HIDDEN, FP1, f'{CO} · 发票登记（开给客户的、收到供应商的）',
                      '开了一张发票、收到一张发票记一行：日期★、单位★、开出／收到★、金额★（价税合计）。报表本【应收账款】【应付账款】看每个单位开了多少票、还有多少没开（应开＝运费、料款、'
                      '货款；应收票＝进货、挂账的费用、外部车运费）。',
                      {'date': 15, 'party': 18, 'dir': 9, 'amt': 13, 'no': 16, 'content': 14, 'note': 18, 'tip': 32}, 'B4', TAB_PURPLE,
                      note_h=58, hdr_h=44, fmts={'date': DATE_CN, 'amt': MONEY, 'no': TEXT})
    for r in range(R0, FP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        content = _content(c('date'), c('party'), c('dir'), c('amt'), c('no'))
        du, p = c('du'), c('p')
        md = mon(du)
        okr = f'{c("ok")}=1'
        f = {'du': '=' + dval(c('date')),
             'p': '=' + idx_or_bad(c('party'), '单位'),
             'dir_i': f'={code_of(c("dir"), FP_DIRS)}',
             'ok': f'=IF(AND({du}>=开账日,{md}<={N_MON},{pv(p)},{c("dir_i")}>0,{numok(c("amt"))},N({c("amt")})<>0),1,0)',
             'mi': f'=IF({okr},{md},0)',
             'tip': codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
                 (f'{tr(c("party"))}=""', '没填单位'), (f'{p}<0', '单位不在【往来单位】'), (f'NOT({pv(p)})', '【往来单位】这个单位那一行有问题'),
                 (f'{c("dir_i")}<1', '开出／收到没选'), (f'NOT({numok(c("amt"))})', '金额要填数字'), (f'N({c("amt")})=0', '没填金额')],
                 empty_if=f'NOT({content})')}
        put(ws, r, C, f, FP_HIDDEN, {'du': DATE})
    finish(ws, C, FP_HIDDEN, C['tip'], FP1, last)
    print_to_last(ws, [C['date'], C['party'], C['amt']], C['mi'], last, FP1, portrait=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{FP1}', warn=True)
    dv(ws, ','.join(FP_DIRS), f'{C["dir"]}{R0}:{C["dir"]}{FP1}')


# ===================================================================== 期初余额
def build_qc(ws):
    C = QCc
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开账那天，别的表没有的）',
                      '开账那天的余额：账户的填【基础资料】②，往来单位的填【往来单位】，司机的备用金和欠的工资填【人员】，车辆填【车辆信息】的原值，煤场库存填【基础资料】①，开账以前付的保险'
                      '填【车辆费用】。这里只填别的：借款、实收资本、应交税费、没有往来单位的其他应收应付、开账前买车还欠的车款。都填正数；开账那天的未分配利润自动倒算。',
                      {'item': 34, 'amt': 15, 'note': 30, 'tip': 30}, 'B4', TAB_PURPLE, note_h=58, hdr_h=36, fmts={'amt': MONEY})
    items = [t for t, _ in QC_ITEMS]
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        content = _content(c('item'), c('amt'), c('note'))
        f = {'it': f'={code_of(c("item"), items)}',
             'ok': f'=IF(AND({c("it")}>0,{numok(c("amt"))},N({c("amt")})<>0),1,0)',
             'tip': codechain([(f'{tr(c("item"))}=""', '没选项目'), (f'{c("it")}<1', '项目从下拉选'),
                               (f'NOT({numok(c("amt"))})', '金额要填数字'), (f'N({c("amt")})=0', '没填金额')], empty_if=f'NOT({content})')}
        put(ws, r, C, f, QC_HIDDEN)
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    dv(ws, ','.join(items), f'{C["item"]}{R0}:{C["item"]}{QC1}')
