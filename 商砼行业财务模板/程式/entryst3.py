"""商砼 entry book, part 3: 工资表, 资金流水 (all accounts mixed, one money movement a row), 费用登记 (incurred, not paid yet;
can be spread over months), 应收调整 (方量差、价差、折让、以房抵款、坏账…), 期初余额."""
from ebasest import *


def _exp_inc(gs):
    exp_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_EXP) + ')'
    inc_ok = 'OR(' + ','.join(f'{gs}={x}' for x in GS_INC) + ')'
    return exp_ok, inc_ok


USE_MSG = '成本中心认不出来（填 生产（搅拌站）、运输（罐车）、泵送（泵车）、管理费用、销售费用）'


# ===================================================================== 工资表
def build_gz(ws):
    C = GZc
    fm = {'month': MONTH_CN, 'bonus': MONEY, 'ded': MONEY}
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT + GZ_CALC, GZ_HIDDEN, GZ1, f'{CO} · 工资表（一人一月一行；月底计提，资金流水「发工资」付）',
                      '一个人一个月一行：工资月份填那个月哪天都可以。归属、基本工资、补贴、社保（淡绿）从【员工】带出来，计件工资（淡绿）＝【车辆月报】这个司机这个月的计件工资，'
                      '这个月不一样直接改；个税（淡绿）按每月 5000 起征估算（不含专项附加扣除），按实际扣的改。人工成本＝应发＋公司社保，按归属记：生产、运输、泵送是营业成本'
                      '（性质「人工」），管理费用、销售费用进利润表。实发记应付职工薪酬（资金流水「发工资」冲），个人社保、个税、公司社保记代扣代缴（资金流水「缴社保、个税」冲）。',
                      {'month': 12, 'emp': 10, 'use': 14, 'base': 11, 'allow': 10, 'piece': 11, 'bonus': 10, 'ded': 10, 'gross': 11,
                       'soc_p': 10, 'tax': 10, 'net': 11, 'soc_c': 10, 'note': 14, 'tip': 36}, 'C4', TAB_GREEN, note_h=72, hdr_h=58, fmts=fm)
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        content = f'OR({tr(c("month"))}<>"",{tr(c("emp"))}<>"")'
        e = c('emp_i')
        has = f'AND({content},{e}>0)'
        md = f'IF(ISNUMBER({c("month")}),{mon(c("month"))},0)'
        calc_cell(ws, r, C['use'], f'=IF({has},INDEX(员工归属,{e})&"","")', GEN)
        calc_cell(ws, r, C['base'], f'=IF({has},N(INDEX(员工基本,{e})),"")', MONEY)
        calc_cell(ws, r, C['allow'], f'=IF({has},N(INDEX(员工补贴,{e})),"")', MONEY)
        calc_cell(ws, r, C['piece'], f'=IF({has},SUMIFS({cy_("piece")},{cy_("em")},{e}*100+{md}),"")', MONEY)
        calc_cell(ws, r, C['soc_p'], f'=IF({has},N(INDEX(员工个人社保,{e})),"")', MONEY)
        calc_cell(ws, r, C['soc_c'], f'=IF({has},N(INDEX(员工公司社保,{e})),"")', MONEY)
        x = f'(N({c("gross")})-N({c("soc_p")})-{TAX_FREE})'
        steps = ','.join(f'{x}*{rt}-{qd}' for _, rt, qd in TAX_BRACKETS)
        calc_cell(ws, r, C['tax'], f'=IF({content},ROUND(MAX(0,{steps}),2),"")', MONEY)
        prev = (f'COUNTIFS(${C["emp_i"]}${R0}:{C["emp_i"]}{r - 1},{e},${C["mi"]}${R0}:{C["mi"]}{r - 1},{md})' if r > R0 else '0')
        nums = numok(c('base'), c('allow'), c('piece'), c('bonus'), c('ded'), c('soc_p'), c('tax'), c('soc_c'))
        okc = f'AND(ISNUMBER({c("month")}),{md}>=1,{md}<={N_MON},{ev(e)},{c("use_i")}>0,{nums},{prev}=0)'
        f = {
            'emp_i': '=' + idx(c('emp'), '员工'),
            'use_i': f'=IF({content},{code_of(c("use"), USES, USE_ALIAS)},0)',
            'gross': (f'=IF({content},N({c("base")})+N({c("allow")})+N({c("piece")})+N({c("bonus")})-N({c("ded")}),"")'),
            'net': f'=IF({content},N({c("gross")})-N({c("soc_p")})-N({c("tax")}),"")',
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'cost': f'=IF({c("ok")}=1,N({c("gross")})+N({c("soc_c")}),0)',
            'wh': f'=IF({c("ok")}=1,N({c("soc_p")})+N({c("tax")})+N({c("soc_c")}),0)',
            'onk': f'=IF({c("ok")}=1,({c("use_i")}*10+1)*100+{c("mi")},0)',
            'gk': f'=IF({c("ok")}=1,{c("use_i")}*100+{c("mi")},0)',
            'tip': codechain([
                (f'NOT(ISNUMBER({c("month")}))', '工资月份要填日期（那个月哪天都可以）'),
                (f'{md}<1', '（开账以前的工资，不算：开账时欠的工资填【期初余额】应付职工薪酬）'),
                (f'{md}>{N_MON}', MON_MSG),
                (f'{tr(c("emp"))}=""', '姓名没填'),
                (f'{e}=0', '姓名不在【员工】表'),
                (f'NOT({ev(e)})', '【员工】表这个人那一行有问题'),
                (f'{c("use_i")}=0', '归属只选 ' + '、'.join(USES)),
                (f'NOT({nums})', '工资、社保、个税要填数字'),
                (f'{prev}>0', '这个人这个月上面已经有一行了（只认第一行）'),
                (f'N({c("net")})<0', '注意：实发是负数'),
            ], empty_if=f'NOT({content})'),
        }
        put(ws, r, C, f, GZ_HIDDEN, {'gross': MONEY, 'net': MONEY, 'cost': MONEY, 'wh': MONEY})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{GZ1}', warn=True)
    dv(ws, ','.join(USES), f'{C["use"]}{R0}:{C["use"]}{GZ1}')


# ===================================================================== 资金流水
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT + ZJ_CALC, ZJ_HIDDEN, ZJ1, f'{CO} · 资金流水（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。收工程款填项目'
                      '（往来单位淡绿＝项目的客户；客户一次付好几个工地的、还没分的，项目空着只填客户）。收支类别（淡绿）自动带：填了对方账户＝内部转账，填了资产编号＝买设备，'
                      '填了往来单位按单位的类型（客户＝收工程款、供应商＝付材料款、别的＝往来），别的从下拉选（电费、油费、工资、利息…）。「费用」按收支类别的归属记，'
                      '成本中心可以改；填了项目的算这个项目的直接费用，填了车号的算到那台车。客户给的承兑汇票：在承兑汇票账户记收入；背书给供应商记支出；贴现记内部转账。'
                      '红字的行钱照样算在账户上，分类算「待查」（资产负债表一行，首页有提示）。不要在中间插行。',
                      {'date': 15, 'acct': 13, 'memo': 22, 'inc': 12, 'out': 12, 'bal': 13, 'proj': 18, 'party': 16, 'cat': 16, 'use_in': 13,
                       'veh': 10, 'peer': 13, 'asset': 11, 'note': 14, 'tip': 44},
                      'D4', TAB_GREEN, note_h=100, hdr_h=58, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    first = lambda t: f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        p, ct, gs, ut, x, v = c('p_i'), c('ct'), c('gs'), c('ut'), c('x'), c('v')
        content = f'OR({tr(c("date"))}<>"",N({c("inc")})<>0,N({c("out")})<>0)'
        calc_cell(ws, r, C['party'], (f'=IF(AND({content},{x}>0,N({c("inc")})>0),IF(N(INDEX(项目客户序,MAX(1,{x})))>0,'
                                      f'INDEX(单位,N(INDEX(项目客户序,MAX(1,{x}))))&"",""),"")'), GEN)
        ptype = f'INDEX(单位类型码,MAX(1,{p}))'
        bytype = f'CHOOSE(MAX(1,{ptype}),{first(CT["收客户款"])},{first(CT["付供应商款"])},{first(CT["往来款"])},{first(CT["往来款"])},{first(CT["往来款"])})'
        calc_cell(ws, r, C['cat'], (f'=IF(NOT({content}),"",IF({tr(c("peer"))}<>"",{first(CT["内部转账"])},IF({tr(c("asset"))}<>"",'
                                    f'{first(CT["购置资产"])},IF(AND({p}>0,{ptype}>0),{bytype},""))))'), GEN)
        md = mon(c('date_u'))
        inmon = f'AND({c("date_u")}>=开账日,{md}<={N_MON})'
        pi = idx(c('peer'), '账户')
        ak = esc(skey(c('asset')))
        fa, tx_ = (f'IFERROR(MATCH({ak},{n_},0),0)' for n_ in ('资产键', '待摊键'))
        av = f'CHOOSE(MAX(1,{c("as_t")}),INDEX(资产有效,MAX(1,{c("as_i")})),INDEX(待摊有效,MAX(1,{c("as_i")})))'
        exp_ok, inc_ok = _exp_inc(gs)
        proj_bad = f'AND({tr(c("proj"))}<>"",NOT({xv(x)}))'
        bad = (f'OR({c("cat_i")}=0,AND({tr(c("party"))}<>"",NOT({pv(p)})),{proj_bad},'
               f'AND({ct}={CT["收客户款"]},{x}=0,{p}=0),AND(OR({ct}={CT["付供应商款"]},{ct}={CT["往来款"]}),{p}=0),'
               f'AND({ct}={CT["费用"]},NOT({exp_ok})),AND({ct}={CT["费用"]},{ut}=-1),'
               f'AND({ct}={CT["其他收入"]},NOT({inc_ok})),AND({ct}={CT["购置资产"]},OR({c("as_t")}<=0,{av}<>1)),'
               f'AND({ct}={CT["内部转账"]},{c("peer_i")}=0),AND({ct}<>{CT["内部转账"]},{c("peer_i")}>0))')
        eff, ot = c('eff'), c('ot')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acc_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)&""<>"",1,0),{idx(c("acct"), "账户")})',
            'acc_t': f'=IF({c("acc_i")}=0,0,INDEX(账户类型码,{c("acc_i")}))',
            'x': f'=IF({tr(c("proj"))}="",0,{idx(c("proj"), "项目")})',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'gs': f'=IF({c("cat_i")}=0,0,INDEX(类别归属码,{c("cat_i")}))',
            'nat': f'=IF({c("cat_i")}=0,0,INDEX(类别性质码,{c("cat_i")}))',
            'p_i': '=' + idx(c('party'), '单位'),
            'p_t': f'=IF({p}=0,0,INDEX(单位类型码,{p}))',
            'ut': '=' + use_code(c('use_in')),
            'v': f'=IF({tr(c("veh"))}="",0,IFERROR(MATCH({esc(skey(c("veh")))},车辆键,0),-1))',
            'peer_i': f'=IF({pi}={c("acc_i")},0,{pi})',
            'as_t': f'=IF({tr(c("asset"))}="",0,IF({fa}>0,1,IF({tx_}>0,2,-1)))',
            'as_i': f'=IF({c("as_t")}=1,{fa},IF({c("as_t")}=2,{tx_},0))',
            'ok': (f'=IF(AND({inmon},{c("acc_i")}>0,{numok(c("inc"), c("out"))},OR(N({c("inc")})<>0,N({c("out")})<>0),'
                   f'OR(N({c("inc")})=0,N({c("out")})=0)),1,0)'),
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'net': f'=IF({c("ok")}=1,ROUND(N({c("inc")})-N({c("out")}),2),0)',
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad},0,{ct}))',
            'hu': (f'=IF({eff}={CT["收客户款"]},IF({x}>0,N(INDEX(项目客户序,{x})),{p}),'
                   f'IF(OR({eff}={CT["付供应商款"]},{eff}={CT["往来款"]}),{p},0))'),
            'ot': f'=IF({eff}={CT["费用"]},IF({ut}>=1,{ut},{gs}),IF({eff}={CT["其他收入"]},{gs},0))',
            'amt': f'=IF(OR({eff}={CT["费用"]},{eff}={CT["其他收入"]}),-{c("net")},0)',
            'dx': f'=IF(AND({eff}={CT["费用"]},{x}>0,{ot}>=1,{ot}<=5),({x}*100+{c("mi")})*10+{ot},0)',
            'vk': f'=IF(AND({eff}={CT["费用"]},{v}>0),({v}*100+{c("mi")})*10+{c("nat")},0)',
            'sk': f'=IF({c("ok")}=1,{c("date_u")}*100000+{SK_OFF["zj"] + r - R0 + 1},0)',
        }
        f['onk'] = f'=IF({ot}>=1,({ot}*10+{c("nat")})*100+{c("mi")},0)'
        f['gk'] = f'=IF({ot}>=1,{ot}*100+{c("mi")},0)'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acc_i")}=0)', '账户不在【基础资料】② 资金账户'),
            (f'{c("acc_i")}=0', '【基础资料】还没有账户'),
            (f'NOT({numok(c("inc"), c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({tr(c("peer"))}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工程款、材料款、电费、油费…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】③'),
            (f'AND({tr(c("proj"))}<>"",{x}=0)', '项目不在【工程项目】表'),
            (proj_bad, '【工程项目】表这个项目那一行有问题'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({ct}={CT["收客户款"]},{x}=0,{p}=0)', '收工程款要填项目（或者客户）'),
            (f'AND({ct}={CT["付供应商款"]},{p}=0)', '付材料款要选往来单位（供应商）'),
            (f'AND({ct}={CT["往来款"]},{p}=0)', '往来（押金、借支）要选往来单位'),
            (f'AND({ct}={CT["费用"]},NOT({exp_ok}))', '这个类别是「费用」却没设归属（【基础资料】③）'),
            (f'AND({ct}={CT["其他收入"]},NOT({inc_ok}))', '这个类别是「其他收入」却没设利润表项目（【基础资料】③）'),
            (f'AND({ct}={CT["费用"]},{ut}=-1)', USE_MSG),
            (f'AND({ct}={CT["购置资产"]},{tr(c("asset"))}="")', '买设备、车辆、待摊要填资产编号（【固定资产】【长期待摊】的编号）'),
            (f'AND({ct}={CT["购置资产"]},{c("as_t")}<=0)', '资产编号不在【固定资产】【长期待摊】'),
            (f'AND({ct}={CT["购置资产"]},{av}<>1)', '那个资产那一行有问题'),
            (f'AND({ct}={CT["内部转账"]},{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({ct}<>{CT["内部转账"]},{c("peer_i")}>0)', '填了对方账户的，收支类别要选内部转账'),
            (f'{v}<0', '注意：车号不在【车辆】表（车辆分析算不到这台车）'),
            (f'AND({tr(c("use_in"))}<>"",{ct}<>{CT["费用"]})', '注意：只有「费用」才用成本中心（这个不算）'),
            (f'AND({tr(c("asset"))}<>"",{ct}<>{CT["购置资产"]})', '注意：只有「买设备、车辆、待摊」才用资产编号（这个不算）'),
            (f'AND({tr(c("veh"))}<>"",{ct}<>{CT["费用"]})', '注意：只有「费用」才用车号（这个不算）'),
            (f'AND({x}>0,{ct}<>{CT["收客户款"]},{ct}<>{CT["费用"]})', '注意：只有收工程款、费用才用项目（这个不算）'),
            (f'AND({ct}={CT["费用"]},{x}>0,{ot}>5)', '注意：财务费用、税费这些不算项目的直接费用（项目不算）'),
            (f'AND({ct}={CT["内部转账"]},{tr(c("party"))}<>"")', '注意：内部转账不用填往来单位（不算）'),
            (f'AND({ct}={CT["收客户款"]},{x}>0,{p}>0,{p}<>N(INDEX(项目客户序,MAX(1,{x}))))', '注意：往来单位不是这个项目的客户（按项目的客户算）'),
            (f'AND({ct}={CT["收客户款"]},{p}>0,{c("p_t")}<>1)', '注意：收工程款的单位不是客户类型'),
            (f'AND({ct}={CT["付供应商款"]},{c("p_t")}<>2)', '注意：付材料款的单位不是供应商类型'),
            (f'AND({c("ok")}=1,N({c("bal")})<-0.005,{c("acc_t")}<>6)', '注意：这个账户的余额是负数'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("memo"))}="",N({c("inc")})=0,N({c("out")})=0,'
                     f'{tr(c("proj"))}="",{tr(c("peer"))}="",{tr(c("asset"))}="")'))
        f['err'] = err_flag(c('tip'))
        a = c('acc_i')
        f['bal'] = (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acc_i"]}${R0}:{C["acc_i"]}{r},{a})'
                    f'-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a},${C["eff"]}${R0}:{C["eff"]}{r},'
                    f'{CT["内部转账"]}),2))')
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'amt': MONEY, 'bal': MONEY, 'sk': '0'})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{ZJ1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, ','.join(USES), f'{C["use_in"]}{R0}:{C["use_in"]}{ZJ1}', warn=True)
    dv(ws, '=L_车号', f'{C["veh"]}{R0}:{C["veh"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 费用登记
def build_fy(ws):
    C = FYc
    fm = {'date': DATE_CN, 'amt': MONEY, 'months': INT, 'start': MONTH_CN}
    last = list_sheet(ws, FY_SPEC, C, FY_INPUT, FY_HIDDEN, FY1, f'{CO} · 费用登记（发生了还没付的：电费、外雇运费、修理、保险…；可以分几个月摊）',
                      '费用发生了、钱还没付（或者一次付了好几个月的）记一行：收支类别（费用或其他收入）、金额、欠谁（往来单位；空着＝其他应付）。按收支类别的归属记，'
                      '成本中心可以改；填了车号算到那台车（罐车保险分 12 个月摊也可以），填了项目算这个项目的直接费用（只能当月）。摊销月数空着＝当月全算；一年的保险、租金填 12'
                      '（每月金额＝金额÷月数，最后一个月补尾差）。外雇罐车、泵车按月跟车队结算的运费也记这里。付钱的时候资金流水记「付材料款」选这个单位。',
                      {'date': 15, 'cat': 16, 'amt': 12, 'party': 16, 'use_in': 13, 'veh': 10, 'proj': 16, 'months': 9, 'start': 12, 'memo': 20,
                       'note': 14, 'mamt': 12, 'tip': 40}, 'C4', TAB_GREEN, note_h=72, hdr_h=58, fmts=fm)
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ct, gs, ut, p, x, v = c('ct'), c('gs'), c('ut'), c('p_i'), c('x'), c('v')
        md = f'IF(ISNUMBER({c("date")}),{mon(c("date"))},0)'
        exp_ok, inc_ok = _exp_inc(gs)
        okc = (f'AND(ISNUMBER({c("date")}),{c("date")}>=开账日,{md}<={N_MON},OR(AND({ct}={CT["费用"]},{exp_ok}),AND({ct}={CT["其他收入"]},{inc_ok})),'
               f'{numok(c("amt"), c("months"))},N({c("amt")})<>0,OR({tr(c("party"))}="",{pv(p)}),{ut}>=0,'
               f'OR({tr(c("proj"))}="",{xv(x)}),OR({x}=0,{c("n")}=1),'
               f'OR({tr(c("start"))}="",ISNUMBER({c("start")})),{c("s")}>=1,{c("s")}<={N_MON})')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'gs': f'=IF({c("cat_i")}=0,0,INDEX(类别归属码,{c("cat_i")}))',
            'nat': f'=IF({c("cat_i")}=0,0,INDEX(类别性质码,{c("cat_i")}))',
            'p_i': '=' + idx(c('party'), '单位'),
            'ut': f'=IF({ct}={CT["费用"]},{use_code(c("use_in"))},0)',
            'ot': f'=IF({ct}={CT["费用"]},IF({ut}>=1,{ut},{gs}),IF({ct}={CT["其他收入"]},{gs},0))',
            'v': f'=IF({tr(c("veh"))}="",0,IFERROR(MATCH({esc(skey(c("veh")))},车辆键,0),-1))',
            'x': f'=IF({tr(c("proj"))}="",0,{idx(c("proj"), "项目")})',
            'n': f'=IF({tr(c("months"))}="",1,MAX(1,INT(N({c("months")}))))',
            's': f'=IF(ISNUMBER({c("start")}),{mon(c("start"))},{md})',
            'e': f'={c("s")}+{c("n")}-1',
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({c("ok")}=1,{md},0)',
            'ae': f'=IF({c("ok")}=0,0,IF({ct}={CT["费用"]},N({c("amt")}),-N({c("amt")})))',
            'mamt_u': f'=IF({c("ok")}=0,0,ROUND({c("ae")}/{c("n")},2))',
            'lamt': f'=IF({c("ok")}=0,0,{c("ae")}-{c("mamt_u")}*({c("n")}-1))',
            'mamt': f'=IF({c("ok")}=0,"",ABS({c("mamt_u")}))',
            'dx': f'=IF(AND({c("ok")}=1,{ct}={CT["费用"]},{x}>0,{c("ot")}>=1,{c("ot")}<=5),({x}*100+{c("s")})*10+{c("ot")},0)',
            'sk': f'=IF({c("ok")}=1,{c("date_u")}*100000+{SK_OFF["fy"] + r - R0 + 1},0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账时欠的填在【往来单位】期初应付）') + [
            (f'{tr(c("cat"))}=""', '收支类别没选'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】③'),
            (f'AND({ct}<>{CT["费用"]},{ct}<>{CT["其他收入"]})', '只能登记「费用」或「其他收入」类的'),
            (f'AND({ct}={CT["费用"]},NOT({exp_ok}))', '这个类别是「费用」却没设归属（【基础资料】③）'),
            (f'AND({ct}={CT["其他收入"]},NOT({inc_ok}))', '这个类别是「其他收入」却没设利润表项目（【基础资料】③）'),
            (f'NOT({numok(c("amt"), c("months"))})', '金额、摊销月数要填数字'),
            (f'N({c("amt")})=0', '没填金额'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'{ut}=-1', USE_MSG),
            (f'AND({tr(c("proj"))}<>"",{x}=0)', '项目不在【工程项目】表'),
            (f'AND({tr(c("proj"))}<>"",NOT({xv(x)}))', '【工程项目】表这个项目那一行有问题'),
            (f'AND({x}>0,{c("n")}<>1)', '填了项目的只能当月（摊销月数空着）'),
            (f'AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")})))', '起始月份要填日期（那个月哪天都可以）'),
            (f'{c("s")}<1', '起始月份在开账以前'),
            (f'{c("s")}>{N_MON}', MON_MSG),
            (f'{v}<0', '注意：车号不在【车辆】表（车辆分析算不到这台车）'),
            (f'AND({tr(c("use_in"))}<>"",{ct}<>{CT["费用"]})', '注意：只有「费用」才用成本中心（这个不算）'),
            (f'AND({x}>0,OR({ct}<>{CT["费用"]},{c("ot")}>5))', '注意：只有生产、运输、泵送、管理、销售费用才算项目的直接费用（项目不算）'),
            (f'{c("e")}>{N_MON}', f'注意：摊到开账起 {N_MON} 个月以后（以后的月份这套账不算）'),
            (f'{tr(c("party"))}=""', '注意：没填欠谁（算其他应付）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("cat"))}="",{tr(c("amt"))}="")')
        put(ws, r, C, f, FY_HIDDEN, {'date_u': DATE, 'mamt': MONEY, 'ae': MONEY, 'mamt_u': MONEY, 'lamt': MONEY, 'sk': '0'})
    finish(ws, C, FY_HIDDEN, C['tip'], FY1, last)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{FY1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{FY1}', warn=True)
    dv(ws, ','.join(USES), f'{C["use_in"]}{R0}:{C["use_in"]}{FY1}', warn=True)
    dv(ws, '=L_车号', f'{C["veh"]}{R0}:{C["veh"]}{FY1}', warn=True)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{FY1}', warn=True)


# ===================================================================== 应收调整
def build_tz(ws):
    C = TZc
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT, TZ_HIDDEN, TZ1, f'{CO} · 应收调整（方量差、价差、折让、以房抵款、坏账核销…）',
                      '工地的应收不是收钱减少、也不是发货增加的，记在这里（金额是减少应收的填正数）：方量差、价差、折让（结算时扣的方量、单价差、让利：冲减收入；'
                      '结算比发货多要补收的填负数）；以房抵款、以物抵款（开发商拿房子、车位、材料抵混凝土款：应收转成抵债资产）；坏账核销（确定收不回来的：信用减值损失）。'
                      '抵债资产卖掉在资金流水记「抵债房产变现」；卖得比抵的价少，差额记「抵债资产减值」（营业外支出；卖得多填负数）；拿抵债的房子抵欠供应商的货款，'
                      '记「抵债资产抵付供应商」选供应商。',
                      {'date': 15, 'proj': 20, 'type': 16, 'amt': 13, 'party': 16, 'what': 18, 'note': 18, 'tip': 40}, 'C4', TAB_GREEN,
                      note_h=86, hdr_h=58, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        x, t, p = c('x'), c('typ'), c('p_i')
        content = f'OR({tr(c("date"))}<>"",{tr(c("proj"))}<>"",{tr(c("type"))}<>"",{tr(c("amt"))}<>"")'
        du = c('date_u')
        md = mon(du)
        need_x = f'{t}<=6'
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{t}>0,ISNUMBER({c("amt")}),N({c("amt")})<>0,'
               f'IF({need_x},{xv(x)},TRUE),IF({t}=8,{pv(p)},TRUE))')
        okr = f'{c("ok")}=1'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'x': f'=IF({tr(c("proj"))}="",0,{idx(c("proj"), "项目")})',
            'typ': f'=IF({tr(c("type"))}="",0,{code_of(c("type"), TZ_TYPES)})',
            'p_i': '=' + idx(c('party'), '单位'),
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'c': f'=IF(AND({okr},{need_x}),N(INDEX(项目客户序,{x})),0)',
            'ar': f'=IF(AND({okr},{need_x}),N({c("amt")}),0)',
            'rv': f'=IF(AND({okr},{t}<=3),N({c("amt")}),0)',
            'off': f'=IF({okr},IF(OR({t}=4,{t}=5),N({c("amt")}),IF(OR({t}=7,{t}=8),-N({c("amt")}),0)),0)',
            'ap': f'=IF(AND({okr},{t}=8),N({c("amt")}),0)',
            'xm': f'=IF(AND({okr},{need_x}),{x}*100+{c("mi")},0)',
            'sk': f'=IF({okr},{du}*100000+{SK_OFF["tz"] + r - R0 + 1},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("type"))}=""', '类型没选'),
            (f'{t}=0', '类型只选 ' + '、'.join(TZ_TYPES)),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'),
            (f'N({c("amt")})=0', '金额是 0'),
            (f'AND({need_x},{tr(c("proj"))}="")', '这个类型要填项目'),
            (f'AND({need_x},{x}=0)', '项目不在【工程项目】表'),
            (f'AND({need_x},NOT({xv(x)}))', '【工程项目】表这个项目那一行有问题'),
            (f'AND({t}=8,{tr(c("party"))}="")', '抵付供应商要选供应商'),
            (f'AND({t}=8,{p}=0)', '供应商不在【往来单位】表'),
            (f'AND({t}=8,NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({t}>=7,{tr(c("proj"))}<>"")', '注意：这个类型不用填项目（不算）'),
            (f'AND({t}<8,{tr(c("party"))}<>"")', '注意：只有抵付供应商才用供应商（不算）'),
            (f'AND({t}>=4,{t}<>7,N({c("amt")})<0)', '注意：金额是负数'),
            (f'AND({t}=7,N({c("amt")})<0)', '注意：负数＝抵债资产卖得比抵的价多（营业外支出是负数）'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, TZ_HIDDEN, {'date_u': DATE, 'ar': MONEY, 'rv': MONEY, 'off': MONEY, 'ap': MONEY, 'sk': '0'})
    finish(ws, C, TZ_HIDDEN, C['tip'], TZ1, last)
    dv(ws, '=L_项目', f'{C["proj"]}{R0}:{C["proj"]}{TZ1}', warn=True)
    dv(ws, ','.join(TZ_TYPES), f'{C["type"]}{R0}:{C["type"]}{TZ1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{TZ1}', warn=True)


# ===================================================================== 期初余额
def build_qc(ws):
    C = QCc
    names = [n_ for n_, _ in QC_ITEMS]
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开账那天：上面几张表以外的）',
                      '开账那天的余额，资金账户（【基础资料】②）、工地的期初应收（【工程项目】）、往来单位的应付和其他往来（【往来单位】）、原材料库存（【原材料】）、'
                      '固定资产、长期待摊以外的，在这里填：欠员工的工资、代扣的社保个税、借款、欠的设备款、别的其他应收应付、抵债资产（以房抵款拿到还没卖的房子、车位）、'
                      '实收资本。金额都填正数。未分配利润＝开账那天的资产－负债－实收资本（自动倒算）。',
                      {'item': 34, 'amt': 14, 'note': 30, 'tip': 30}, 'B4', TAB_GREEN, note_h=58, hdr_h=36, fmts={'amt': MONEY})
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
