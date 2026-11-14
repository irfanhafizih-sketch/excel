"""A109 entry book, part 3: 采购入库 (按 SKU), 库存调整 (期初、盘盈、盘亏、报损、调拨、其他), 资金台帐 (所有账户混合登记；外币账户记原币，
汇率、对方金额、实现汇兑), 对账登记, 期初余额, 发票登记."""
from ebase109 import *


def _chain_of(ref, items):
    out = '0'
    for n_, t in reversed(list(enumerate(items, 1))):
        out = f'IF({tr(ref)}="{t}",{n_},{out})'
    return out


# ===================================================================== 采购入库
def build_cg(ws):
    C = CGc
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 采购入库（按 SKU，按日或按月汇总一行；人民币）',
                      '进货一行：日期、仓库（空着＝【基础资料】第一个仓库；库存和应付都算仓库所属的主体）、供应商、SKU（SKU编码、别名编码或商品名称都可以）、数量、金额'
                      '（含税，人民币）。一批货几个 SKU 的分几行；按月汇总的日期填月底。退货给供应商：数量、金额填负数。每一行都要有数量（成本按每个 SKU 每月加权平均，'
                      '运费等只有金额的记资金台帐的费用，例如「跨境物流头程」）。要发票空着按【往来单位】的设置。付款在资金台帐记「付货款」。不要在中间插行。',
                      {'date': 16, 'wh': 11, 'sup': 16, 'sku': 14, 'skuname': 18, 'qty': 9, 'amt': 13, 'price': 10, 'co': 10, 'need': 8, 'note': 14,
                       'tip': 40},
                      'C4', TAB_BLUE, note_h=64, fmts={'date': DATE_CN, 'qty': GEN, 'amt': MONEY, 'sku': '@'})
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        w = c('wh_i')
        k_ = c('sku_i')
        empty = (f'AND({tr(c("date"))}="",{tr(c("wh"))}="",{tr(c("sup"))}="",{tr(c("sku"))}="",{tr(c("qty"))}="",{tr(c("amt"))}="")')
        f = {
            'skuname': f'=IF({k_}>0,INDEX(商品名称,{k_})&"","")',
            'price': f'=IF(AND(ISNUMBER({c("qty")}),N({c("qty")})<>0,ISNUMBER({c("amt")})),ROUND({c("amt")}/{c("qty")},4),"")',
            'co': f'=IF(OR({c("co_i")}=0,{empty}),"",INDEX(主体,{c("co_i")})&"")',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'wh_i': f'=IF({tr(c("wh"))}="",IF(INDEX(仓库,1)&""<>"",1,0),{idx(c("wh"), "仓库")})',
            'co_i': f'=IF({w}=0,0,INDEX(仓库主体序,{w}))',
            'sup_i': '=' + idx(c('sup'), '单位'),
            'sku_i': f'=IF({tr(c("sku"))}="",0,{sku_one(c("sku"))})',
            'need_u': (f'=IF({tr(c("need"))}="是",1,IF({tr(c("need"))}="否",0,IF({c("sup_i")}>0,INDEX(单位要票,{c("sup_i")}),1)))'),
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON},{c("err")}=0,ISNUMBER({c("amt")}),'
                   f'ISNUMBER({c("qty")}),N({c("qty")})<>0),1,0)'),
            'mi': f'=IF({c("ok")}=1,{mon(c("date_u"), "开账日")},0)',
            'pk': f'=IF({c("ok")}=1,{k_}*1000+{c("mi")},0)',
            'wk': f'=IF({c("ok")}=1,{k_}*100+{w},0)',
            'lk': f'=IF(AND({c("ok")}=1,N({c("qty")})>0,N({c("amt")})>0),{c("date_u")}*100000+{r - R0 + 1},0)',
        }
        sup_t = f'INDEX(单位类型码,MAX(1,{c("sup_i")}))'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的库存在【库存调整】填期初）') + [
            (f'AND({tr(c("wh"))}<>"",{w}=0)', '仓库不在【基础资料】③ 仓库'),
            (f'{w}=0', '【基础资料】还没有仓库'),
            (f'{c("co_i")}=0', '这个仓库没设所属主体（【基础资料】③）'),
            (f'{tr(c("sup"))}=""', '没填供应商'),
            (f'{c("sup_i")}=0', '供应商不在【往来单位】表'),
            (f'INDEX(单位有效,{c("sup_i")})=0', '【往来单位】表这个单位那一行有问题'),
            (f'{tr(c("sku"))}=""', '没填 SKU'),
            (f'{k_}=0', 'SKU 不在【商品】表（编码、别名、商品名称都对不上）'),
            (f'NOT({kv(k_)})', '【商品】表这个 SKU 那一行有问题'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填金额（要填数字）'),
            (f'AND({tr(c("qty"))}<>"",NOT(ISNUMBER({c("qty")})))', '数量要填数字'),
            (f'N({c("qty")})=0', '要填数量（按 SKU 算成本；运费等只有金额的，记资金台帐的费用）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND({sup_t}<>1,{sup_t}<>2)', '注意：这个单位的类型不是供应商'),
            (f'N({c("qty")})*N({c("amt")})<0', '注意：数量、金额一正一负'),
        ], empty_if=empty)
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'price': '#,##0.00##', 'co': None, 'skuname': None, 'date_u': DATE, 'lk': '0'})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup'], C['amt']], C['err'], last, CG1)
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{CG1}')
    dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, '=L_SKU', f'{C["sku"]}{R0}:{C["sku"]}{CG1}', warn=True)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{CG1}')


# ===================================================================== 库存调整
def build_kc(ws):
    C = KCc
    last = list_sheet(ws, KC_SPEC, C, KC_INPUT, KC_HIDDEN, KC1, f'{CO} · 库存调整（开账期初、盘盈、盘亏、报损、调拨、其他；按 SKU）',
                      '期初：开账那天每个仓库、每个 SKU 的库存一行（数量、金额都要填，日期不用填）。盘点有差、报损：日期、仓库、SKU、类型（盘盈／盘亏／报损）、数量（填正数，'
                      '盘亏、报损自动算减少），金额空着＝按那个月这个 SKU 的加权平均单价算，也可以自己填。调拨：数量从「仓库」搬到「调入仓库」，总库存和成本不变；两个仓库是'
                      '不同主体的，按数量×当月加权单价自动记两个主体的内部往来。「其他」按填的正负数算（正＝入、负＝出）。盘盈盘亏、报损、其他的成本记利润表「存货损失」'
                      '（盘盈是负数）。仓库空着＝【基础资料】第一个仓库。不要在中间插行。',
                      {'date': 16, 'wh': 11, 'sku': 14, 'skuname': 18, 'type': 8, 'qty': 9, 'amt': 13, 'towh': 11, 'co': 10, 'note': 16, 'tip': 40},
                      'D4', TAB_BLUE, note_h=78, fmts={'date': DATE_CN, 'qty': GEN, 'amt': MONEY, 'sku': '@'})
    for r in range(R0, KC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        w, t, k_ = c('wh_i'), c('typ_i'), c('sku_i')
        isq, isa = f'ISNUMBER({c("qty")})', f'ISNUMBER({c("amt")})'
        content = f'OR({tr(c("qty"))}<>"",{tr(c("amt"))}<>"")'
        empty = (f'AND({tr(c("date"))}="",{tr(c("wh"))}="",{tr(c("sku"))}="",{tr(c("type"))}="",{tr(c("qty"))}="",'
                 f'{tr(c("amt"))}="",{tr(c("towh"))}="")')
        qq, aa = c('qty'), c('amt')
        f = {
            'skuname': f'=IF({k_}>0,INDEX(商品名称,{k_})&"","")',
            'co': f'=IF(OR({c("co_i")}=0,{empty}),"",INDEX(主体,{c("co_i")})&"")',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'wh_i': f'=IF({tr(c("wh"))}="",IF(INDEX(仓库,1)&""<>"",1,0),{idx(c("wh"), "仓库")})',
            'co_i': f'=IF({w}=0,0,INDEX(仓库主体序,{w}))',
            'sku_i': f'=IF({tr(c("sku"))}="",0,{sku_one(c("sku"))})',
            'typ_i': f'={_chain_of(c("type"), KC_TYPES)}',
            'tw_i': '=' + idx(c('towh'), '仓库'),
            'tco_i': f'=IF({c("tw_i")}=0,0,INDEX(仓库主体序,{c("tw_i")}))',
            'ok': (f'=IF(AND({c("err")}=0,{content},{t}>0,OR({t}=1,AND({c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON}))),1,0)'),
            'mi': f'=IF(AND({c("ok")}=1,{t}>1),{mon(c("date_u"), "开账日")},0)',
            'sq': f'=IF({c("ok")}=0,0,CHOOSE({t},ABS({qq}),ABS({qq}),-ABS({qq}),-ABS({qq}),0,{qq}))',
            'sqw': f'=IF({c("ok")}=0,0,CHOOSE({t},ABS({qq}),ABS({qq}),-ABS({qq}),-ABS({qq}),-ABS({qq}),{qq}))',
            'tq': f'=IF(AND({c("ok")}=1,{t}=5),ABS({qq}),0)',
            'sa': (f'=IF(OR({c("ok")}=0,NOT({isa}),{t}=5),0,CHOOSE({t},ABS({aa}),ABS({aa}),-ABS({aa}),-ABS({aa}),0,{aa}))'),
            'hasamt': f'=IF(AND({c("ok")}=1,{isa},{t}<>5),1,0)',
            'pk': f'=IF({c("ok")}=1,{k_}*1000+{c("mi")},0)',
            'wk': f'=IF({c("ok")}=1,{k_}*100+{w},0)',
            'twk': f'=IF(AND({c("ok")}=1,{t}=5),{k_}*100+{c("tw_i")},0)',
        }
        f['tip'] = codechain([
            (f'{tr(c("type"))}=""', '类型没选（期初、盘盈、盘亏、报损、调拨、其他）'),
            (f'{t}=0', '类型只选 ' + '、'.join(KC_TYPES)),
            (f'AND({t}>1,{tr(c("date"))}<>"",{c("date_u")}=0)', DATE_BAD),
            (f'AND({t}>1,{c("date_u")}=0)', '没填日期'),
            (f'AND({t}>1,{c("date_u")}<开账日)', '（开账以前的，不算：开账那天的库存记「期初」）'),
            (f'AND({t}>1,{mon(c("date_u"), "开账日")}>{N_MON})', MON_MSG),
            (f'AND({tr(c("wh"))}<>"",{w}=0)', '仓库不在【基础资料】③ 仓库'),
            (f'{w}=0', '【基础资料】还没有仓库'),
            (f'{c("co_i")}=0', '这个仓库没设所属主体（【基础资料】③）'),
            (f'{tr(c("sku"))}=""', '没填 SKU'),
            (f'{k_}=0', 'SKU 不在【商品】表（编码、别名、商品名称都对不上）'),
            (f'NOT({kv(k_)})', '【商品】表这个 SKU 那一行有问题'),
            (f'NOT({isq})', '数量要填数字'),
            (f'AND({tr(aa)}<>"",NOT({isa}))', '金额要填数字'),
            (f'AND({t}=1,NOT({isa}))', '期初要填金额'),
            (f'AND({t}=5,{tr(c("towh"))}="")', '调拨要填调入仓库'),
            (f'AND({t}=5,{c("tw_i")}=0)', '调入仓库不在【基础资料】③ 仓库'),
            (f'AND({t}=5,{c("tw_i")}={w})', '调入仓库跟仓库一样'),
            (f'AND({t}=5,{c("tco_i")}=0)', '调入仓库没设所属主体（【基础资料】③）'),
            (f'AND({t}<>5,{tr(c("towh"))}<>"")', '注意：只有调拨才填调入仓库（这个不算）'),
            (f'AND({t}=1,{tr(c("date"))}<>"")', '（期初：日期不用填，算在开账那天）'),
            (f'AND({t}=5,{tr(aa)}<>"")', '（调拨按当月加权单价算成本，填的金额不算）'),
        ], empty_if=empty)
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, KC_HIDDEN, {'co': None, 'skuname': None, 'date_u': DATE, 'sq': GEN, 'sqw': GEN, 'tq': GEN, 'sa': MONEY})
    finish(ws, C, KC_HIDDEN, C['tip'], KC1, last)
    print_to_last(ws, [C['sku'], C['type'], C['qty']], C['err'], last, KC1)
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{KC1}')
    dv(ws, '=L_仓库', f'{C["towh"]}{R0}:{C["towh"]}{KC1}')
    dv(ws, '=L_SKU', f'{C["sku"]}{R0}:{C["sku"]}{KC1}', warn=True)
    dv(ws, ','.join(KC_TYPES), f'{C["type"]}{R0}:{C["type"]}{KC1}')


# ===================================================================== 资金台帐
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行；外币账户记原币）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边，是这个账户的币种），余额自动接着算（这个账户记到这一行；'
                      '平台钱包含平台账单、账单导入记到这一天的）。汇率（淡绿）＝【月度汇率】这个月的记账汇率，实际结汇的汇率不一样可以直接改。收支类别（淡绿）自动带：'
                      '填了对方账户＝内部转账，填了店铺又是收入＝店铺回款，填了往来单位按单位的类型，别的从下拉选。币种不一样的内部转账（钱包提现结汇、美元转林吉特）'
                      '要填「对方金额」＝对方账户收到的原币；跨币种的店铺回款、保证金填店铺那边的原币金额：实现汇兑损益自动算。归属主体（淡绿）＝店铺的主体，'
                      '没店铺按往来单位的默认主体，再没有＝账户的主体。红字的行钱照样算在账户上，分类算「待查」。不要在中间插行。',
                      {'date': 16, 'acct': 14, 'memo': 22, 'inc': 13, 'out': 13, 'bal': 14, 'cur': 6, 'rate': 9, 'cat': 14, 'store': 14,
                       'party': 14, 'gco': 11, 'peer': 14, 'pamt': 12, 'note': 14, 'tip': 44},
                      'D4', TAB_BLUE, note_h=118, hdr_h=60, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'pamt': MONEY})
    first = lambda t: f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'
    lastc = lambda t: f'IFERROR(LOOKUP(2,1/(类别类型码={t}),类别)&"","")'
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        s, p = c('s_i'), c('p_i')
        content = f'OR({tr(c("date"))}<>"",N({c("inc")})<>0,N({c("out")})<>0)'
        out_ = f'N({c("out")})>0'
        ptype = f'INDEX(单位类型码,MAX(1,{p}))'
        bychoice = (f'CHOOSE({ptype}+1,"",{first(2)},{first(5)},IF({out_},{lastc(9)},{first(9)}),{first(7)},'
                    f'IF({out_},{lastc(8)},{first(8)}),{first(7)})')
        mm = mon(c('date_u'), '开账日')
        inmon = f'AND({c("date_u")}>=开账日,{mm}<={N_MON})'
        calc_cell(ws, r, C['cat'], (f'=IF(NOT({content}),"",IF({tr(c("peer"))}<>"",{first(10)},IF(AND({tr(c("store"))}<>"",N({c("inc")})>0),'
                                    f'{first(1)},IF({p}>0,{bychoice},""))))'), GEN)
        dco = f'INDEX(单位默认主体序,MAX(1,{p}))'
        calc_cell(ws, r, C['gco'], (f'=IF(NOT({content}),"",IF({sv(s)},INDEX(主体,INDEX(店铺主体序,{s}))&"",IF(AND({p}>0,{dco}>0),'
                                    f'INDEX(主体,{dco})&"",IF({c("aco_i")}>0,INDEX(主体,{c("aco_i")})&"",""))))'), GEN)
        calc_cell(ws, r, C['rate'], (f'=IF(NOT({content}),"",IF({c("cur_i")}<=1,1,IF({inmon},'
                                     f'N(INDEX(汇率_记账,{mm},{c("cur_i")})),"")))'), FX)
        pi = idx(c('peer'), '账户')
        gt = idx(c('gco'), '主体')
        ct = c('ct')
        srt = f'IF({inmon},{rate_at(mm, c("scur_i"))},0)'
        prt = f'IF({inmon},{rate_at(mm, c("pcur_i"))},0)'
        pamt, net = c('pamt'), c('net')
        pamt_ok = f'OR({tr(pamt)}="",ISNUMBER({pamt}))'
        x_t = f'AND({ct}={CT["内部转账"]},{c("peer_i")}>0,{c("pcur_i")}<>{c("cur_i")})'
        x_s = f'AND(OR({ct}={CT["店铺回款"]},{ct}={CT["保证金"]}),{s}>0,{c("scur_i")}<>{c("cur_i")})'
        no_p = f'OR(NOT(ISNUMBER({pamt})),N({pamt})=0)'
        same_bad = (f'AND({ct}={CT["内部转账"]},{c("peer_i")}>0,{c("pcur_i")}={c("cur_i")},{tr(pamt)}<>"",'
                    f'ABS(ABS(N({pamt}))-ABS({net}))>0.005)')
        bad_cur = (f'OR(NOT({pamt_ok}),AND({x_t},{no_p}),AND({x_t},{c("pcur_i")}>1,{prt}=0),{same_bad},AND({x_s},{no_p}),'
                   f'AND({ct}={CT["店铺回款"]},{x_s},{c("scur_i")}>1,{srt}=0))')
        bad_cls = (f'OR(AND({tr(c("store"))}<>"",NOT({sv(s)})),AND({tr(c("party"))}<>"",NOT({pv(p)})),'
                   f'AND(OR({ct}={CT["店铺回款"]},{ct}={CT["保证金"]}),NOT({sv(s)})),AND(OR({ct}={CT["付货款"]},{ct}={CT["往来"]}),NOT({pv(p)})),'
                   f'AND({ct}={CT["费用"]},{c("item")}=0),AND({ct}={CT["内部转账"]},OR({c("peer_i")}=0,{c("pco_i")}=0)),'
                   f'AND({ct}<>{CT["内部转账"]},{tr(c("peer"))}<>""),AND({ct}<>{CT["内部转账"]},{tr(c("gco"))}<>"",{gt}=0),{bad_cur})')
        eff = c('eff')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acc_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)&""<>"",1,0),{idx(c("acct"), "账户")})',
            'aco_i': f'=IF({c("acc_i")}=0,0,INDEX(账户主体序,{c("acc_i")}))',
            'cur_i': f'=IF({c("acc_i")}=0,0,INDEX(账户币种序,{c("acc_i")}))',
            'cur': f'=IF(OR(NOT({content}),{c("cur_i")}=0),"",INDEX(币种代码,{c("cur_i")})&"")',
            'rt': f'=IF({c("cur_i")}<=1,1,IF(ISNUMBER({c("rate")}),{c("rate")},0))',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            's_i': '=' + idx(c('store'), '店铺'),
            'scur_i': f'=IF({s}=0,0,INDEX(店铺币种序,{s}))',
            'p_i': '=' + idx(c('party'), '单位'),
            'peer_i': f'=IF({pi}={c("acc_i")},0,{pi})',
            'pco_i': f'=IF({c("peer_i")}=0,0,INDEX(账户主体序,{c("peer_i")}))',
            'pcur_i': f'=IF({c("peer_i")}=0,0,INDEX(账户币种序,{c("peer_i")}))',
            'ok': (f'=IF(AND({inmon},{c("acc_i")}>0,{c("aco_i")}>0,{numok(c("inc"), c("out"))},OR(N({c("inc")})<>0,N({c("out")})<>0),'
                   f'OR(N({c("inc")})=0,N({c("out")})=0),{c("rt")}>0),1,0)'),
            'mi': f'=IF({c("ok")}=1,{mm},0)',
            'net': f'=IF({c("ok")}=1,ROUND(N({c("inc")})-N({c("out")}),2),0)',
            'cnet': f'=IF({c("ok")}=1,ROUND({net}*{c("rt")},2),0)',
            'item': f'=IF(AND({ct}={CT["费用"]},{c("cat_i")}>0),INDEX(类别项目码,{c("cat_i")}),0)',
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad_cls},0,{ct}))',
            'gco_i': (f'=IF(OR({eff}=0,{eff}={CT["内部转账"]}),{c("aco_i")},IF({sv(s)},INDEX(店铺主体序,{s}),'
                      f'IF({gt}>0,{gt},{c("aco_i")})))'),
            'pnet': f'=IF({eff}={CT["内部转账"]},IF({c("pcur_i")}={c("cur_i")},-{net},-SIGN({net})*ABS(N({pamt}))),0)',
            'cpeer': f'=IF({eff}={CT["内部转账"]},IF({c("pcur_i")}={c("cur_i")},-{c("cnet")},ROUND({c("pnet")}*{prt},2)),0)',
            'samt': (f'=IF(OR({eff}={CT["店铺回款"]},{eff}={CT["保证金"]}),IF({c("scur_i")}={c("cur_i")},{net},'
                     f'SIGN({net})*ABS(N({pamt}))),0)'),
            'cstore': f'=IF({eff}={CT["店铺回款"]},IF({c("scur_i")}={c("cur_i")},{c("cnet")},ROUND({c("samt")}*{srt},2)),0)',
            'fx': (f'=IF({eff}={CT["内部转账"]},IF({c("pcur_i")}={c("cur_i")},0,{c("cnet")}+{c("cpeer")}),'
                   f'IF({eff}={CT["店铺回款"]},{c("cnet")}-{c("cstore")},0))'),
            'fxco': f'=IF({eff}={CT["内部转账"]},IF({net}<0,{c("aco_i")},{c("pco_i")}),IF({eff}={CT["店铺回款"]},{c("gco_i")},0))',
            'tq': f'=IF({eff}={CT["内部转账"]},IF({net}<0,{c("cpeer")},-{c("cnet")}),0)',
            'fa': f'=IF({eff}={CT["内部转账"]},IF({net}<0,{c("acc_i")},{c("peer_i")}),0)',
            'ta': f'=IF({eff}={CT["内部转账"]},IF({net}<0,{c("peer_i")},{c("acc_i")}),0)',
            'fo': f'=IF({eff}={CT["内部转账"]},IF({net}<0,-{net},-{c("pnet")}),0)',
            'ti': f'=IF({eff}={CT["内部转账"]},IF({net}<0,{c("pnet")},{net}),0)',
            'smk': f'=IF(AND({c("ok")}=1,{s}>0),{s}*1000+{c("mi")},0)',
        }
        stco = f'INDEX(店铺主体序,MAX(1,{s}))'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】⑥ 期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acc_i")}=0)', '账户不在【基础资料】⑥ 资金账户'),
            (f'{c("acc_i")}=0', '【基础资料】还没有账户'),
            (f'{c("aco_i")}=0', '这个账户没设所属主体（【基础资料】⑥）'),
            (f'NOT({numok(c("inc"), c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({tr(c("rate"))}<>"",NOT(ISNUMBER({c("rate")})))', '汇率要填数字'),
            (f'{c("rt")}=0', '没有汇率：【月度汇率】这个月这个币种还没填过，也可以在「汇率」栏直接填（这行不算）'),
            (f'AND({tr(c("peer"))}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、房租、税费…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】⑦'),
            (f'AND({tr(c("store"))}<>"",{s}=0)', '店铺不在【店铺】表'),
            (f'AND({tr(c("store"))}<>"",NOT({sv(s)}))', '【店铺】表这家店那一行有问题'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({ct}={CT["内部转账"]},{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({ct}<>{CT["内部转账"]},{c("peer_i")}>0)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}={CT["内部转账"]},{c("pco_i")}=0)', '对方账户没设所属主体（【基础资料】⑥）'),
            (f'AND(OR({ct}={CT["店铺回款"]},{ct}={CT["保证金"]}),{tr(c("store"))}="")', '店铺回款、保证金要选店铺'),
            (f'AND(OR({ct}={CT["付货款"]},{ct}={CT["往来"]}),{tr(c("party"))}="")', '付货款、往来要选往来单位'),
            (f'AND({ct}={CT["费用"]},{c("item")}=0)', '这个类别是「费用」却没设利润表项目（【基础资料】⑦）'),
            (f'AND({ct}<>{CT["内部转账"]},{tr(c("gco"))}<>"",{gt}=0)', '归属主体不在【基础资料】② 主体'),
            (f'NOT({pamt_ok})', '对方金额要填数字'),
            (f'AND({x_t},{no_p})', '对方账户的币种不一样，要填对方金额（对方账户收到的原币；这一行算待查）'),
            (f'AND({x_t},{c("pcur_i")}>1,{prt}=0)', '对方账户的币种这个月没有汇率（【月度汇率】；这一行算待查）'),
            (same_bad, '币种一样，对方金额应该等于金额（不用填；这一行算待查）'),
            (f'AND({x_s},{no_p})', '店铺的币种跟账户不一样，要填对方金额（店铺那边的原币；这一行算待查）'),
            (f'AND({ct}={CT["店铺回款"]},{x_s},{c("scur_i")}>1,{srt}=0)', '店铺的币种这个月没有汇率（【月度汇率】；这一行算待查）'),
            (f'AND({ct}={CT["内部转账"]},OR({tr(c("store"))}<>"",{tr(c("party"))}<>""))', '注意：内部转账不用填店铺、往来单位（不算）'),
            (f'AND({sv(s)},{gt}>0,{gt}<>{stco})', '注意：店铺是别的主体的，归属主体按店铺的主体算'),
            (f'AND({ct}={CT["付货款"]},INDEX(单位类型码,MAX(1,{p}))<>1,INDEX(单位类型码,MAX(1,{p}))<>2)', '注意：付货款的单位不是供应商类型'),
            (f'AND({ct}={CT["店铺回款"]},N({c("out")})>0)', '注意：店铺回款记在支出栏（退回平台的？）'),
            (f'AND({tr(pamt)}<>"",NOT({x_t}),NOT({x_s}),NOT(AND({ct}={CT["内部转账"]},{c("peer_i")}>0)))',
             '注意：对方金额只有币种不一样的内部转账、店铺回款、保证金才用（这个不算）'),
            (f'AND({eff}={CT["内部转账"]},{c("pco_i")}<>{c("aco_i")})', '（转到别的主体的账户：自动记两个主体的内部往来）'),
            (f'AND({eff}>0,{c("gco_i")}<>{c("aco_i")})', '（用别的主体的账户收付：自动记两个主体的内部往来）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("memo"))}="",N({c("inc")})=0,N({c("out")})=0,'
                     f'{tr(c("store"))}="",{tr(c("party"))}="",{tr(c("peer"))}="")'))
        f['err'] = err_flag(c('tip'))
        a = c('acc_i')
        f['bal'] = (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acc_i"]}${R0}:{C["acc_i"]}{r},{a})'
                    f'+SUMIFS(${C["pnet"]}${R0}:{C["pnet"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a})'
                    f'+SUMIFS({zd_("wv")},{zd_("acc_i")},{a},{zd_("date_u")},"<="&{c("date_u")})'
                    f'+SUMIFS({dr_("wchg")},{dr_("acc_i")},{a},{dr_("date")},"<="&{c("date_u")}),2))')
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'cnet': MONEY, 'bal': MONEY, 'cur': None, 'rt': FX, 'pnet': MONEY,
                                     'cpeer': MONEY, 'samt': MONEY, 'cstore': MONEY, 'fx': MONEY, 'tq': MONEY, 'fo': MONEY, 'ti': MONEY})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{ZJ1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_主体', f'{C["gco"]}{R0}:{C["gco"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 对账登记
def build_dz(ws):
    C = DZc
    last = list_sheet(ws, DZ_SPEC, C, DZ_INPUT, DZ_HIDDEN, DZ1, f'{CO} · 对账登记（银行、钱包余额，平台待结算，供应商对账单）',
                      '拿到对账单、看到平台显示的余额就登一行，跟账上记到那一天的数比：① 账户：银行对账单余额、平台钱包、收款工具显示的余额（账户的币种）；'
                      '② 店铺：平台后台显示的「待结算」金额（店铺的币种），跟这家店的未结算（应收平台款）比；③ 供应商：供应商对账单上我们欠他的（人民币；主体空着＝几个主体合起来）。'
                      '账户、店铺、供应商一行只填一个。差额＝我方－对方，对不上的橙色提示：查漏记、重复记（平台对账、资金汇总、应付供应商表也会列出来）。',
                      {'date': 16, 'acct': 16, 'store': 16, 'party': 14, 'co': 12, 'theirs': 14, 'note': 16, 'obj': 26, 'ours': 14,
                       'diff': 13, 'cur': 6, 'tip': 44},
                      'B4', TAB_PURPLE, note_h=64, fmts={'date': DATE_CN, 'theirs': MONEY})
    for r in range(R0, DZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        a, s, p, co, d = c('acc_i'), c('s_i'), c('p_i'), c('co_i'), c('date_u')
        n_obj = f'(({tr(c("acct"))}<>"")+({tr(c("store"))}<>"")+({tr(c("party"))}<>""))'
        ap_all = party_ap(p, None, d)
        ap_co = party_ap(p, co, d)
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acc_i': '=' + idx(c('acct'), '账户'),
            's_i': '=' + idx(c('store'), '店铺'),
            'p_i': '=' + idx(c('party'), '单位'),
            'co_i': '=' + idx(c('co'), '主体'),
            'kind': f'=IF({n_obj}<>1,0,IF({tr(c("acct"))}<>"",1,IF({tr(c("store"))}<>"",2,3)))',
            'ok': (f'=IF(AND({d}>0,{d}>=开账日-1,{mon(d, "开账日")}<={N_MON},{c("kind")}>0,IF({c("kind")}=1,{a}>0,IF({c("kind")}=2,{sv(s)},{pv(p)})),'
                   f'ISNUMBER({c("theirs")}),OR({tr(c("co"))}="",{co}>0)),1,0)'),
            'mi': f'=IF(AND({c("ok")}=1,{d}>=开账日),{mon(d, "开账日")},0)',
            'obj': (f'=IF({c("kind")}=1,"账户："&{tr(c("acct"))},IF({c("kind")}=2,"店铺待结算："&{tr(c("store"))},IF({c("kind")}=3,'
                    f'"供应商："&{tr(c("party"))}&IF({tr(c("co"))}<>""," · "&{tr(c("co"))},""),"")))'),
            'ours': (f'=IF({c("ok")}=0,"",ROUND(IF({c("kind")}=1,{acct_bal(f"MAX(1,{a})", d)},IF({c("kind")}=2,{store_unset(f"MAX(1,{s})", d)},'
                     f'IF({co}>0,{ap_co},{ap_all}))),2))'),
            'diff': f'=IF({c("ok")}=0,"",ROUND({c("ours")}-{c("theirs")},2))',
            'bad': f'=IF(AND({c("ok")}=1,ABS(N({c("diff")}))>0.005),1,0)',
            'cur': (f'=IF({c("ok")}=0,"",IF({c("kind")}=1,INDEX(币种代码,MAX(1,INDEX(账户币种序,MAX(1,{a}))))&"",IF({c("kind")}=2,'
                    f'INDEX(币种代码,MAX(1,INDEX(店铺币种序,MAX(1,{s}))))&"","CNY")))'),
        }
        f['tip'] = codechain(datechk(c('date'), d, '没填日期') + [
            (f'{d}<开账日-1', '（开账前一天以前的，不算）'),
            (f'{mon(d, "开账日")}>{N_MON}', MON_MSG),
            (f'{n_obj}=0', '账户、店铺、供应商要填一个'),
            (f'{n_obj}>1', '账户、店铺、供应商只填一个'),
            (f'AND({tr(c("acct"))}<>"",{a}=0)', '账户不在【基础资料】⑥ 资金账户'),
            (f'AND({tr(c("store"))}<>"",{s}=0)', '店铺不在【店铺】表'),
            (f'AND({tr(c("store"))}<>"",NOT({sv(s)}))', '【店铺】表这家店那一行有问题'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '供应商不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({tr(c("co"))}<>"",{co}=0)', '主体不在【基础资料】② 主体'),
            (f'{tr(c("theirs"))}=""', '没填对方余额'),
            (f'NOT(ISNUMBER({c("theirs")}))', '对方余额要填数字'),
            (f'AND({tr(c("co"))}<>"",{c("kind")}<>3)', '注意：主体只有供应商才用（不算）'),
            (f'ABS(N({c("diff")}))>0.005', '注意：跟对方余额对不上（看差额，查漏记、重复记）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("store"))}="",{tr(c("party"))}="",{tr(c("theirs"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DZ_HIDDEN, {'date_u': DATE, 'obj': None, 'ours': MONEY, 'diff': MONEY, 'cur': None})
    finish(ws, C, DZ_HIDDEN, C['tip'], DZ1, last)
    print_to_last(ws, [C['date'], C['theirs']], C['err'], last, DZ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{DZ1}')
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{DZ1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{DZ1}', warn=True)
    dv(ws, '=L_主体', f'{C["co"]}{R0}:{C["co"]}{DZ1}')
    cf_remind(ws, f'{C["diff"]}{R0}:{C["diff"]}{DZ1}', f'ABS(N(${C["diff"]}{R0}))>0.005')


# ===================================================================== 期初余额
def build_qc(ws):
    C = QCc
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开账那天的应付、往来、借款、实收资本；人民币）',
                      '开账那天的余额一项一行（人民币；账户余额在【基础资料】⑥，店铺的未结算、保证金在【店铺】，库存在【库存调整】填「期初」）：'
                      '应付账款＝欠供应商的（预付填负数，要选往来单位）；其他往来＝对方欠我们的填正数、我们欠对方的填负数（要选往来单位）；短期借款＝欠的本金；'
                      '店铺费用＝预付的推广费填正数、欠快递公司的填负数；内部往来＝别的主体欠这个主体的填正数（几个主体加起来要是 0）；实收资本。'
                      '每个主体开账的未分配利润＝资产－负债－实收资本，自动倒算。',
                      {'item': 12, 'co': 12, 'party': 16, 'amt': 14, 'note': 24, 'tip': 40},
                      'B4', TAB_GRAY, note_h=64, fmts={'amt': MONEY})
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        it, p = c('it'), c('p_i')
        f = {
            'it': f'={_chain_of(c("item"), QC_ITEMS)}',
            'co_i': '=' + idx(c('co'), '主体'),
            'p_i': '=' + idx(c('party'), '单位'),
            'ok': f'=IF(AND({c("err")}=0,{tr(c("item"))}<>""),1,0)',
        }
        f['tip'] = codechain([
            (f'{tr(c("item"))}=""', '项目没选'),
            (f'{it}=0', '项目只选 ' + '、'.join(QC_ITEMS)),
            (f'{tr(c("co"))}=""', '主体没选'),
            (f'{c("co_i")}=0', '主体不在【基础资料】② 主体'),
            (f'AND(OR({it}=1,{it}=2),{tr(c("party"))}="")', '应付账款、其他往来要选往来单位'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'),
            (f'AND({it}>2,{tr(c("party"))}<>"")', '（往来单位只是备注：这一项按主体算）'),
        ], empty_if=f'AND({tr(c("item"))}="",{tr(c("co"))}="",{tr(c("party"))}="",{tr(c("amt"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, QC_HIDDEN)
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    print_to_last(ws, [C['item'], C['amt']], C['err'], last, QC1)
    dv(ws, ','.join(QC_ITEMS), f'{C["item"]}{R0}:{C["item"]}{QC1}')
    dv(ws, '=L_主体', f'{C["co"]}{R0}:{C["co"]}{QC1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{QC1}', warn=True)


# ===================================================================== 发票登记
def build_fp(ws):
    C = FPc
    last = list_sheet(ws, FP_SPEC, C, FP_INPUT, FP_HIDDEN, FP1, f'{CO} · 发票登记（一张一行，或者一个月汇总一行；人民币）',
                      '开出去的（销项）、收到的（进项）发票登一行，也可以一个月按主体汇总一行（张数、金额、税额填合计）。主体空着＝按店铺（销项）、往来单位的默认主体（进项）。'
                      '进项要填供应商（往来单位）：往来单位的「未收票」＝要票的采购－收到的票。价税合计（淡绿）＝金额＋税额，可以直接改填。'
                      '发票汇总按主体、按月统计，并算出「没开票的收入」（净销售额－销项价税合计，报税时无票收入也要申报）。不要在中间插行。',
                      {'date': 16, 'dir': 7, 'co': 11, 'store': 14, 'party': 14, 'no': 16, 'cnt': 6, 'amt': 13, 'tax': 11, 'total': 13,
                       'note': 14, 'tip': 40},
                      'C4', TAB_PURPLE, note_h=64, fmts={'date': DATE_CN, 'cnt': GEN, 'amt': MONEY, 'tax': MONEY, 'no': '@'})
    for r in range(R0, FP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        s, p, dd = c('s_i'), c('p_i'), c('d_i')
        calc_cell(ws, r, C['total'], f'=IF(AND({tr(c("amt"))}="",{tr(c("tax"))}=""),"",ROUND(N({c("amt")})+N({c("tax")}),2))', MONEY)
        dco = f'INDEX(单位默认主体序,MAX(1,{p}))'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'd_i': f'=IF({tr(c("dir"))}="销项",1,IF({tr(c("dir"))}="进项",2,0))',
            's_i': '=' + idx(c('store'), '店铺'),
            'p_i': '=' + idx(c('party'), '单位'),
            'co_i': (f'=IF({tr(c("co"))}<>"",{idx(c("co"), "主体")},IF({sv(s)},INDEX(店铺主体序,{s}),IF(AND({pv(p)},{dco}>0),{dco},0)))'),
            'ok': (f'=IF(AND({c("err")}=0,{c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON},'
                   f'OR(N({c("amt")})<>0,N({c("tax")})<>0,N({c("total")})<>0)),1,0)'),
            'mi': f'=IF({c("ok")}=1,{mon(c("date_u"), "开账日")},0)',
            'tot': f'=IF({c("ok")}=1,N({c("total")}),0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("dir"))}=""', '方向没选（销项、进项）'),
            (f'{dd}=0', '方向只选 销项 或 进项'),
            (f'AND({tr(c("store"))}<>"",{s}=0)', '店铺不在【店铺】表'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', '主体不在【基础资料】② 主体'),
            (f'{c("co_i")}=0', '主体没选（店铺、往来单位也看不出是哪个主体）'),
            (f'NOT({numok(c("cnt"), c("amt"), c("tax"), c("total"))})', '张数、金额要填数字'),
            (f'AND(N({c("amt")})=0,N({c("tax")})=0,N({c("total")})=0)', '没填金额'),
            (f'AND({dd}=2,{tr(c("party"))}="")', '注意：进项没填供应商（往来单位的未收票算不到）'),
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("dir"))}="",{tr(c("co"))}="",{tr(c("store"))}="",{tr(c("party"))}="",'
                     f'{tr(c("amt"))}="",{tr(c("tax"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FP_HIDDEN, {'date_u': DATE, 'tot': MONEY})
    finish(ws, C, FP_HIDDEN, C['tip'], FP1, last)
    print_to_last(ws, [C['date'], C['amt'], C['total']], C['err'], last, FP1)
    dv(ws, '销项,进项', f'{C["dir"]}{R0}:{C["dir"]}{FP1}')
    dv(ws, '=L_主体', f'{C["co"]}{R0}:{C["co"]}{FP1}')
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{FP1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{FP1}', warn=True)
