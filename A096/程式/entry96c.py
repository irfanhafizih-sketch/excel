"""Entry book, part 3: 售电登记 (the charging system's statement, one fleet one period a row), 平台统计 (the platform's monthly figures by
time of use), 购电登记 (the power company's monthly bill), 电价表 (the power price build-up ①～⑦ and the platform's prices)."""
from ebase96 import *


def _content(*cells):
    return 'OR(' + ','.join(f'{tr(x)}<>""' for x in cells) + ')'


def _sum_if_any(cells):
    """sum of the cells when at least one is a number ("" otherwise)"""
    anyn = 'OR(' + ','.join(f'ISNUMBER({x})' for x in cells) + ')'
    return f'IF({anyn},ROUND({"+".join(f"N({x})" for x in cells)},4),"")'


# ===================================================================== 售电登记
SEPS = [('～', '~'), ('至', '~'), ('—', '~'), ('－', '~'), ('-', '~'), ('/', '.'), ('年', '.'), ('月', '.'), ('日', '')]


def _pnorm(x):
    """对账期间 → "2026.10.1~2026.10.31" (2026/10/1～…, 2026年10月1日-… too)"""
    f = f'TRIM({x}&"")'
    for a, b in SEPS:
        f = f'SUBSTITUTE({f},"{a}","{b}")'
    return f


def _pdate(x):
    """"2026.10.1" → the date ("" when it is not y.m.d)"""
    f1 = f'FIND(".",{x})'
    f2 = f'FIND(".",{x},{f1}+1)'
    y = f'VALUE(LEFT({x},{f1}-1))'
    m = f'VALUE(MID({x},{f1}+1,{f2}-{f1}-1))'
    d = f'VALUE(MID({x},{f2}+1,9))'
    return f'IFERROR(IF(AND({y}>=2000,{y}<=2100,{m}>=1,{m}<=12,{d}>=1,{d}<=31),DATE({y},{m},{d}),""),"")'


def build_sd(ws):
    C = SDc
    fm = {k: MONEY for k in ('order', 'fee_e', 'fee_s', 'pre', 'recv', 'bnow', 'bprev')}
    fm.update({'kwh': KWH, 'kp': KWH, 'kf': KWH, 'kv': KWH})
    last = list_sheet(ws, SD_SPEC, C, SD_INPUT + SD_CALC, SD_HIDDEN, SD1, f'{CO} 宁夏鸿途充电站 · 售电登记（照充电系统导出的格式：一个车队一个对账期间一行）',
                      'A～K 跟充电系统导出的车队充电汇总一样（车队、对账期间、充电量、订单总额、充电电费、充电服务费、平台预存、公户收款、本期／上期平台余额、备注），'
                      '导出的可以整块贴到 A4 起（接着上次的往下贴）。起始、截止日期（淡绿）从对账期间拆出来（2026.10.1-2026.10.31、2026/10/1～2026/10/31、'
                      '2026年10月1日-2026年10月31日 都认得；拆不出来的自己填），收入记在截止日期那个月。拉卡拉、散客没有车队的，一个月一行（车队填「拉卡拉」这种散客渠道），'
                      '订单总额填平台的实收。峰平谷电量有就填（右边）。优惠（淡绿）＝充电电费＋充电服务费－订单总额（先冲服务费）。收入按订单总额（含税）记，'
                      '分电费实收、服务费实收两项（每一行是一张转账凭证：借车队、贷主营业务收入）。车队的钱以资金台帐为准（收车队的钱记「收充电款」），这里的公户收款只是对账用。上期平台余额＋平台预存－订单总额 应该等于'
                      '本期平台余额（不等有橙色提示）。',
                      {'party': 26, 'period': 20, 'kwh': 14, 'order': 14, 'fee_e': 14, 'fee_s': 14, 'pre': 13, 'recv': 14, 'bnow': 13, 'bprev': 13,
                       'note': 20, 'd1': 15, 'd2': 16, 'kp': 12, 'kf': 12, 'kv': 12, 'disc': 13, 'tip': 40},
                      'B4', TAB_BLUE, note_h=100, hdr_h=72, fmts=fm)
    for r in range(R0, SD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        p, du = c('p_i'), c('du')
        calc_cell(ws, r, C['d1'], f'=IF({tr(c("period"))}="","",{_pdate(c("pa"))})', DATE_CN)
        calc_cell(ws, r, C['d2'], f'=IF({tr(c("period"))}="","",{_pdate(c("pb"))})', DATE_CN)
        content = _content(c('party'), c('period'), c('order'), c('kwh'), c('fee_e'), c('fee_s'))
        calc_cell(ws, r, C['disc'], (f'=IF(AND(ISNUMBER({c("order")}),OR(ISNUMBER({c("fee_e")}),ISNUMBER({c("fee_s")}))),'
                                     f'ROUND(N({c("fee_e")})+N({c("fee_s")})-{c("order")},2),"")'), MONEY)
        md = mon(du)
        nums = (c('kwh'), c('kp'), c('kf'), c('kv'), c('order'), c('fee_e'), c('fee_s'), c('disc'), c('pre'), c('recv'), c('bnow'), c('bprev'))
        okc = (f'AND({pv(p)},{du}>=开账日,{md}<={N_MON},ISNUMBER({c("order")}),{numok(*nums)},'
               f'OR({tr(c("d1"))}="",AND(ISNUMBER({c("d1")}),INT(N({c("d1")}))<={du})))')
        okr = f'{c("ok")}=1'
        f = {
            'ps': '=' + _pnorm(c('period')),
            'pa': f'=IFERROR(TRIM(LEFT({c("ps")},FIND("~",{c("ps")})-1)),"")',
            'pb': f'=IFERROR(TRIM(MID({c("ps")},FIND("~",{c("ps")})+1,99)),"")',
            'du': '=' + dval(c('d2')),
            'p_i': '=' + idx(c('party'), '单位'),
            'p_t': f'=IF({p}=0,0,INDEX(单位类型码,{p}))',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'as_': f'=IF(AND({okr},ISNUMBER({c("fee_s")})),MAX(0,ROUND({c("fee_s")}-N({c("disc")}),2)),0)',
            'ae': f'=IF({okr},ROUND(N({c("order")})-{c("as_")},2),0)',
            'sk': f'=IF({okr},{du}*100000+{SK_OFF["sd"] + r - R0 + 1},0)',
            'pk': f'=IF({okr},{p}*1000+{c("mi")},0)',
            'bk': f'=IF(AND({okr},ISNUMBER({c("bnow")})),{c("sk")},0)',
            'vk': f'=IF({okr},{c("mi")}*100000+{r - R0 + 1},0)',
            'k1': f'=IF({okr},N(INDEX(单位科目,MAX(1,{p})))*1000+{p},0)',
            'k2': f'=IF({okr},{SYS["rev"] * 1000 + 1},0)',
            'k3': f'=IF({okr},{SYS["rev"] * 1000 + 2},0)',
            'm1': f'=IF({okr},{c("mi")},0)', 'm2': f'=IF({okr},{c("mi")},0)', 'm3': f'=IF({okr},{c("mi")},0)',
            'v1': f'=IF({okr},ROUND(N({c("order")}),2),0)', 'v2': f'=-{c("ae")}', 'v3': f'=-{c("as_")}',
            'wk': f'=IF(AND({okr},N(INDEX(单位组,MAX(1,{p})))>0),N(INDEX(单位组,MAX(1,{p})))*1000+{p},0)',
        }
        tou = f'OR(ISNUMBER({c("kp")}),ISNUMBER({c("kf")}),ISNUMBER({c("kv")}))'
        bal_ok = f'AND(ISNUMBER({c("bnow")}),ISNUMBER({c("order")}),OR(ISNUMBER({c("pre")}),ISNUMBER({c("bprev")})))'
        f['tip'] = codechain([
            (f'{tr(c("party"))}=""', '没填车队（往来单位）'),
            (f'{p}=0', '车队不在【往来单位】表'),
            (f'NOT({pv(p)})', '【往来单位】表这个单位那一行有问题'),
            (f'AND({tr(c("d2"))}<>"",{du}=0)', DATE_BAD),
            (f'{du}=0', '没填截止日期（对账期间拆不出来的要自己填；收入记在截止日期那个月）'),
            (f'{du}<开账日', '（开账以前的，不算：开账那天的车队余额填在【往来单位】期初）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'AND({tr(c("d1"))}<>"",NOT(ISNUMBER({c("d1")})))', '起始日期要填日期'),
            (f'AND(ISNUMBER({c("d1")}),INT(N({c("d1")}))>{du})', '起始日期晚于截止日期'),
            (f'NOT(ISNUMBER({c("order")}))', '没填订单总额（实收）'),
            (f'NOT({numok(*nums)})', '电量、金额要填数字'),
            (f'AND({p}>0,{c("p_t")}>3)', '注意：这个单位不是客户类型（车队客户、散客渠道、其他客户）'),
            (f'AND(NOT(ISNUMBER({c("fee_e")})),NOT(ISNUMBER({c("fee_s")})))', '注意：没拆充电电费、服务费（订单总额全部算电费收入）'),
            (f'N({c("disc")})<-0.005', '注意：优惠是负数（电费＋服务费比订单总额少）'),
            (f'AND(ISNUMBER({c("fee_s")}),N({c("disc")})>N({c("fee_s")})+0.005)', '注意：优惠比服务费多（多的部分冲电费）'),
            (f'AND({tou},ISNUMBER({c("kwh")}),ABS(N({c("kp")})+N({c("kf")})+N({c("kv")})-{c("kwh")})>0.01)', '注意：峰平谷电量加起来跟充电量不一样'),
            (f'AND({bal_ok},ABS(N({c("bprev")})+N({c("pre")})-{c("order")}-{c("bnow")})>0.01)',
             '注意：上期平台余额＋平台预存－订单总额 跟本期平台余额不一样'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, SD_HIDDEN, {'du': DATE, 'ae': MONEY, 'as_': MONEY, 'sk': '0', 'pk': '0', 'bk': '0', 'vk': '0',
                                     'v1': MONEY, 'v2': MONEY, 'v3': MONEY, 'ps': GEN, 'pa': GEN, 'pb': GEN})
    finish(ws, C, SD_HIDDEN, C['tip'], SD1, last)
    print_to_last(ws, [C['party'], C['period'], C['order']], C['err'], last, SD1)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{SD1}', warn=True)


# ===================================================================== 平台统计
def build_pt(ws):
    C = PTc
    fm = {k: KWH for k in ('kj', 'kp', 'kf', 'kv')}
    fm.update({k: MONEY for k in ('fee_e', 'fee_s', 'coupon', 'dother', 'paid')})
    fm['month'] = MONTH_CN
    last = list_sheet(ws, PT_SPEC, C, PT_INPUT + PT_CALC, PT_HIDDEN, PT1, f'{CO} 宁夏鸿途充电站 · 平台统计（充电平台每个月的周期统计）',
                      '充电平台「周期统计」一个月一行：分时充电量（尖、峰、平、谷）、充电电费原价、充电服务费原价、优惠券减免、其他优惠（白名单、站点、车队优惠）、充电费实收。'
                      '这是整个站的数（含车队和散客），电损率、平均售价、峰平谷结构都用这里的；没填的月份按售电登记的充电量算。同一个月只认第一行。',
                      {'month': 14, 'kj': 12, 'kp': 14, 'kf': 14, 'kv': 14, 'kwh': 15, 'fee_e': 14, 'fee_s': 14, 'coupon': 12, 'dother': 14,
                       'paid': 14, 'note': 22, 'tip': 36}, 'B4', TAB_BLUE, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, PT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        content = _content(c('month'), c('kwh'), c('kp'), c('kf'), c('kv'), c('paid'))
        calc_cell(ws, r, C['kwh'], '=' + _sum_if_any([c('kj'), c('kp'), c('kf'), c('kv')]), KWH)
        mu = f'IF(ISNUMBER({c("month")}),INT({c("month")}),0)'
        md = mon(mu)
        nums = (c('kj'), c('kp'), c('kf'), c('kv'), c('kwh'), c('fee_e'), c('fee_s'), c('coupon'), c('dother'), c('paid'))
        okc = f'AND({mu}>=开账日,{md}<={N_MON},{numok(*nums)},N({c("kwh")})>0)'
        mi = c('mi')
        f = {
            'mi': f'=IF(AND({content},{okc}),{md},0)',
            'first': f'=IF({mi}=0,0,IF(COUNTIF(${C["mi"]}${R0}:{C["mi"]}{r},{mi})=1,1,0))',
            'ok': f'=IF(AND({mi}>0,{c("first")}=1),1,0)',
        }
        f['tip'] = codechain([
            (f'AND({tr(c("month"))}<>"",NOT(ISNUMBER({c("month")})))', '月份要填日期（那个月哪天都可以）'),
            (f'{tr(c("month"))}=""', '没填月份'),
            (f'{mu}<开账日', '（开账以前的，不算）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'NOT({numok(*nums)})', '电量、金额要填数字'),
            (f'N({c("kwh")})<=0', '没填充电量'),
            (f'{c("first")}=0', '这个月已经有一行了（只认第一行）'),
            (f'AND(ISNUMBER({c("paid")}),OR(ISNUMBER({c("fee_e")}),ISNUMBER({c("fee_s")})),'
             f'ABS(N({c("fee_e")})+N({c("fee_s")})-N({c("coupon")})-N({c("dother")})-{c("paid")})>0.01)',
             '注意：电费＋服务费－优惠券－其他优惠 跟实收不一样'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, PT_HIDDEN)
    finish(ws, C, PT_HIDDEN, C['tip'], PT1, last)


# ===================================================================== 购电登记
def build_gj(ws):
    C = GJc
    money = ('agent', 'loss', 'trans', 's1', 's2', 's3', 's4', 's5', 'fund', 'other', 'pf', 'basic', 'total', 'btotal', 'prebal')
    fm = {k: MONEY for k in money}
    fm.update({'month': MONTH_CN, 'd1': DATE_CN, 'd2': DATE_CN, 'kp': KWH, 'kf': KWH, 'kv': KWH, 'kwh': KWH, 'demand': GEN, 'maxd': GEN,
               'pfv': GEN})
    last = list_sheet(ws, GJ_SPEC, C, GJ_INPUT + GJ_CALC, GJ_HIDDEN, GJ1, f'{CO} 宁夏鸿途充电站 · 购电登记（供电局电费账单：一个月一行）',
                      '供电局的电费账单照填：用电月份、峰平谷计费电量（本期电量淡绿＝加起来）、电费明细 (1)～(7)（系统运行费填五个小项）、基本电费（两部制按需量或容量，'
                      '账单上没有就空着）。本期电费合计（淡绿）＝各项加起来，跟账单上的合计不一样有提示。成本记在用电月份：电度电费（合计－基本电费）、基本电费，'
                      '都按含税金额（每一张账单是一张转账凭证：借主营业务成本、贷供电局）。向供电局预存电费在资金台帐记「付电费（预存）」选供电局，账单冲预存（往来单位：预付电费）。供电局空着＝往来单位里第一个供电局。',
                      {'month': 13, 'd1': 15, 'd2': 15, 'party': 18, 'kp': 13, 'kf': 13, 'kv': 13, 'kwh': 14, 'agent': 13, 'loss': 12,
                       'trans': 12, 's1': 12, 's2': 12, 's3': 12, 's4': 12, 's5': 12, 'fund': 12, 'other': 11, 'pf': 12, 'basic': 12,
                       'demand': 12, 'total': 14, 'btotal': 14, 'prebal': 13, 'maxd': 10, 'pfv': 9, 'note': 20, 'tip': 36},
                      'B4', TAB_BLUE, note_h=72, hdr_h=86, fmts=fm)
    first_sup = f'IFERROR(MATCH({DT["供电局"]},单位类型码,0),0)'
    for r in range(R0, GJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        p = c('p_i')
        content = _content(c('month'), c('kwh'), c('kp'), c('agent'), c('btotal'))
        calc_cell(ws, r, C['kwh'], '=' + _sum_if_any([c('kp'), c('kf'), c('kv')]), KWH)
        parts = [c(k) for k in ('agent', 'loss', 'trans', 's1', 's2', 's3', 's4', 's5', 'fund', 'other', 'pf', 'basic')]
        anyn = 'OR(' + ','.join(f'ISNUMBER({x})' for x in parts) + ')'
        calc_cell(ws, r, C['total'], f'=IF({anyn},ROUND({"+".join(f"N({x})" for x in parts)},2),"")', MONEY)
        mu = c('mu')
        md = mon(mu)
        nums = [c(k) for k in ('kp', 'kf', 'kv', 'kwh', 'demand', 'maxd', 'pfv')] + parts + [c('total'), c('btotal'), c('prebal')]
        okc = f'AND({mu}>=开账日,{md}<={N_MON},{pv(p)},{numok(*nums)},ISNUMBER({c("total")}),OR({tr(c("d1"))}="",ISNUMBER({c("d1")})),OR({tr(c("d2"))}="",ISNUMBER({c("d2")})))'
        okr = f'{c("ok")}=1'
        mi = c('mi')
        f = {
            'mu': f'=IF(ISNUMBER({c("month")}),INT({c("month")}),0)',
            'p_i': f'=IF({tr(c("party"))}="",{first_sup},{idx(c("party"), "单位")})',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'sys': f'=IF({okr},ROUND({"+".join(f"N({c(k)})" for k in ("s1", "s2", "s3", "s4", "s5"))},2),0)',
            'energy': f'=IF({okr},ROUND(N({c("total")})-N({c("basic")}),2),0)',
            'vk': f'=IF({okr},{c("mi")}*100000+{r - R0 + 1},0)',
            'k1': f'=IF({okr},{SYS["cogs"] * 1000 + 3},0)',
            'k2': f'=IF({okr},{SYS["cogs"] * 1000 + 4},0)',
            'k3': f'=IF({okr},N(INDEX(单位科目,MAX(1,{p})))*1000+{p},0)',
            'm1': f'=IF({okr},{c("mi")},0)', 'm2': f'=IF({okr},{c("mi")},0)', 'm3': f'=IF({okr},{c("mi")},0)',
            'v1': f'={c("energy")}', 'v2': f'=IF({okr},ROUND(N({c("basic")}),2),0)',
            'v3': f'=IF({okr},-ROUND(N({c("total")}),2),0)',
            'wk': f'=IF(AND({okr},N(INDEX(单位组,MAX(1,{p})))>0),N(INDEX(单位组,MAX(1,{p})))*1000+{p},0)',
            'first': f'=IF({mi}=0,0,IF(COUNTIF(${C["mi"]}${R0}:{C["mi"]}{r},{mi})=1,1,0))',
            'du': f'=IF({okr},IF(ISNUMBER({c("d2")}),INT({c("d2")}),EOMONTH({mu},0)),0)',
        }
        f['sk'] = f'=IF({okr},{c("du")}*100000+{SK_OFF["gj"] + r - R0 + 1},0)'
        f['tip'] = codechain([
            (f'AND({tr(c("month"))}<>"",NOT(ISNUMBER({c("month")})))', '用电月份要填日期（那个月哪天都可以）'),
            (f'{tr(c("month"))}=""', '没填用电月份'),
            (f'{mu}<开账日', '（开账以前的，不算）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'AND({tr(c("party"))}="",{p}=0)', '往来单位里没有供电局（类型选「供电局」）'),
            (f'{p}=0', '供电局不在【往来单位】表'),
            (f'NOT({pv(p)})', '【往来单位】表这个单位那一行有问题'),
            (f'NOT({numok(*nums)})', '电量、金额要填数字'),
            (f'OR(AND({tr(c("d1"))}<>"",NOT(ISNUMBER({c("d1")}))),AND({tr(c("d2"))}<>"",NOT(ISNUMBER({c("d2")}))))', '账单周期要填日期'),
            (f'NOT(ISNUMBER({c("total")}))', '没填电费金额'),
            (f'AND({p}>0,INDEX(单位类型码,MAX(1,{p}))<>{DT["供电局"]})', '注意：这个单位不是供电局类型'),
            (f'AND(ISNUMBER({c("btotal")}),ABS(N({c("total")})-{c("btotal")})>0.01)', '注意：各项加起来跟账单上的合计不一样'),
            (f'AND(ISNUMBER({c("kwh")}),OR(ISNUMBER({c("kp")}),ISNUMBER({c("kf")}),ISNUMBER({c("kv")})),'
             f'ABS(N({c("kp")})+N({c("kf")})+N({c("kv")})-{c("kwh")})>0.5)', '注意：峰平谷电量加起来跟本期电量不一样'),
            (f'N({c("kwh")})<=0', '注意：没填电量（电损率、平均电价算不了）'),
            (f'{c("first")}=0', '注意：这个月已经有一张账单了（都算）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GJ_HIDDEN, {'mu': DATE, 'du': DATE, 'sys': MONEY, 'energy': MONEY, 'sk': '0', 'vk': '0', 'v1': MONEY, 'v2': MONEY,
                                     'v3': MONEY})
    finish(ws, C, GJ_HIDDEN, C['tip'], GJ1, last)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{GJ1}', warn=True)


# ===================================================================== 电价表
def build_dj(ws):
    C = DJc
    fm = {k: PRICE for k in DJ_P + ['tp', 'tf', 'tv']}
    fm.update({'month': MONTH_CN, 'pd': '0.00', 'pc': '0.00'})
    last = list_sheet(ws, DJ_SPEC, C, DJ_INPUT, DJ_HIDDEN, DJ1, f'{CO} 宁夏鸿途充电站 · 电价表（供电局分时电价的构成、平台的分时单价）',
                      '供电局每个月公布的代理购电工商业用户电价表，按本站的电压等级（35kV、两部制）照抄一行：① 代理购电价格（峰、平、谷）、④ 上网环节线损电价、⑤ 电度输配电价、'
                      '⑥ 政府性基金及附加、⑦ 系统运行费折价，分时电度电价（灰）＝①（或②③）＋④＋⑤＋⑥＋⑦；需量电价、容量电价是两部制的基本电费单价。右边是平台对客户的'
                      '分时电费单价和服务费单价（调价的时候再加一行）。起用月份起一直用到下一行的月份；报表本的电价计算表按选的月份找最近的一行。',
                      {'month': 13, 'volt': 10, 'p1': 11, 'p2': 11, 'p3': 11, 'p4': 11, 'p5': 11, 'p6': 12, 'p7': 12, 'tp': 15, 'tf': 15, 'tv': 15,
                       'pd': 11, 'pc': 11, 'ep': 13, 'ef': 12, 'ev': 12, 'sp': 13, 'sf': 12, 'sv': 12, 'note': 22, 'tip': 36},
                      'B4', TAB_BLUE, note_h=72, hdr_h=72, fmts=fm)
    for r in range(R0, DJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        content = _content(c('month'), c('p1'), c('p2'), c('p3'), c('ep'), c('sp'))
        base = f'N({c("p4")})+N({c("p5")})+N({c("p6")})+N({c("p7")})'
        for k, a in (('tp', 'p1'), ('tf', 'p2'), ('tv', 'p3')):
            auto(ws, r, C[k], f'=IF(ISNUMBER({c(a)}),ROUND({c(a)}+{base},6),"")', PRICE)
        mu = f'IF(ISNUMBER({c("month")}),INT({c("month")}),0)'
        md = mon(mu)
        nums = [c(k) for k in DJ_P]
        mi = c('mi')
        f = {
            'mi': f'=IF(AND({content},{mu}>0,{numok(*nums)},{md}<={N_MON}),{md},-99999)',
            'first': f'=IF({mi}=-99999,0,IF(COUNTIF(${C["mi"]}${R0}:{C["mi"]}{r},{mi})=1,1,0))',
            'ok': f'=IF(AND({mi}>-99999,{c("first")}=1),1,0)',
        }
        f['tip'] = codechain([
            (f'AND({tr(c("month"))}<>"",NOT(ISNUMBER({c("month")})))', '起用月份要填日期（那个月哪天都可以）'),
            (f'{tr(c("month"))}=""', '没填起用月份'),
            (f'NOT({numok(*nums)})', '电价要填数字'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'{c("first")}=0', '这个月已经有一行了（只认第一行）'),
            (f'AND(OR(ISNUMBER({c("p1")}),ISNUMBER({c("p2")}),ISNUMBER({c("p3")})),NOT(AND(ISNUMBER({c("p4")}),ISNUMBER({c("p5")}),'
             f'ISNUMBER({c("p6")}),ISNUMBER({c("p7")}))))', '注意：④～⑦ 没填全（分时电度电价少算了）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DJ_HIDDEN)
    finish(ws, C, DJ_HIDDEN, C['tip'], DJ1, last)
