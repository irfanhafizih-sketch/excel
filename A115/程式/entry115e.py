"""Entry book, part 5: 会计科目 (the system 科目 in fixed rows, the user's own after them), 贷款登记 (one loan a row; borrowing,
repaying and interest go in 资金台帐 with the 贷款编号), 手工凭证 (one line a row; the rows of a month with the same number are one voucher
and must balance), 期初余额 (开账那天的科目余额, other than accounts, parties, assets and loans)."""
from ebase115 import *


def _content(*cells):
    return 'OR(' + ','.join(f'{tr(x)}<>""' for x in cells) + ')'


def _in(x, keys):
    return 'OR(' + ','.join(f'{x}={SYS[k]}' for k in keys) + ')'


def _list_cols(ws, C, r, j, flag, cum, lst):
    """running count of the rows where `flag` is 1, and the compacted list of their 「代码 名称」 (dropdowns)"""
    prev = '0' if r == R0 else f'{C[cum]}{r - 1}'
    helper(ws, r, C[cum], f'={prev}+IF({C[flag]}{r}=1,1,0)', INT)
    helper(ws, r, C[lst], f'=IFERROR(INDEX(${C["full"]}${R0}:${C["full"]}${KM1},MATCH({j},${C[cum]}${R0}:${C[cum]}${KM1},0))&"","")', GEN)


# ===================================================================== 会计科目
def build_km(ws):
    C = KMc
    last = list_sheet(ws, KM_SPEC, C, [], KM_HIDDEN, KM1, f'{CO} 绿意达鑫充电站 · 会计科目（系统科目在前面，自己加的接在后面）',
                      f'前 {N_SYS} 行是系统科目（资金台帐、售电、购电、资产、贷款、结转损益自动记账用），代码不要改，名称可以改。手工凭证、期初余额要用的科目'
                      '可以在下面自己加：4 位是一级科目，6 位是明细（例如 222101 应交税费—应交增值税，前 4 位 2221 要在表里）。自己加的只能是资产、负债、'
                      '所有者权益类（代码 1、2、3 开头），损益类用【基础资料】的收支类别分；辅助核算选「无」或「往来单位」（往来科目下面的明细也是往来单位）；'
                      '资产负债表项目从下拉选（明细空着＝上级的）。往来单位的「记账科目」、收支类别的「对应科目」、手工凭证、期初余额都从这里选。',
                      {'code': 11, 'name': 30, 'cls': 11, 'dir': 6, 'aux': 13, 'bs': 20, 'note': 44, 'tip': 44}, 'C4', TAB_GRAY,
                      note_h=72, hdr_h=58, fmts={'code': TEXT})
    rows = [('sys',) + x for x in SYS_KM] + [('own', None) + x for x in KM_PRESET]
    for r in range(R0, KM1 + 1):
        j = r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        p = rows[j - 1] if j <= len(rows) else None
        is_sys = p is not None and p[0] == 'sys'
        if p is not None:
            _, key, code_, name_, aux_, bs_, note_ = p
        else:
            key = code_ = name_ = aux_ = bs_ = note_ = None
        inp(ws, r, C['code'], code_, TEXT)
        inp(ws, r, C['name'], name_)
        nc = inp(ws, r, C['note'], note_ or None)
        nc.alignment = A_WRAP
        if is_sys:
            auto(ws, r, C['aux'], aux_, None)
            auto(ws, r, C['bs'], bs_, None)
        else:
            inp(ws, r, C['aux'], aux_ if aux_ != '无' else None)
            inp(ws, r, C['bs'], bs_)
        code, name, aux, bs = c('code'), c('name'), c('aux'), c('bs')
        t = tr(code)
        cnf = f'IF(AND(ISNUMBER(--{t}),OR(LEN({t})=4,LEN({t})=6)),--{t}*IF(LEN({t})=4,100,1),0)'
        rng_ = lambda k: f'${C[k]}${R0}:${C[k]}${KM1}'
        cn, lvl, par, first, ci, ax, bsi = c('cn'), c('lvl'), c('par'), c('first'), c('ci'), c('ax'), c('bsi')
        g1 = 'OR(' + ','.join(f'{bsi}={x}' for x in G1_BS) + ')'
        g2 = 'OR(' + ','.join(f'{bsi}={x}' for x in G2_BS) + ')'
        bs_ok = 'OR(' + ','.join(f'{bsi}={BI[x]}' for x in BS_CUSTOM) + ')'
        f = {
            'cn': f'=IF(ISNUMBER(--{t}),{cnf},0)',
            'lvl': f'=IF({cn}=0,0,IF(LEN({t})=4,1,2))',
            'par': f'=IF({lvl}=2,IFERROR(MATCH(INT({cn}/100)*100,{rng_("cn")},0),0),0)',
            'first': f'=IF({cn}=0,0,IF(MATCH({cn},{rng_("cn")},0)={j},1,0))',
            'ci': f'=IF({cn}=0,0,INT({cn}/100000))',
            'dr': f'=IF({ci}=1,1,IF(OR({ci}=2,{ci}=3),-1,IF({ci}=5,IF(INT({cn}/10000)<=53,-1,1),0)))',
            'sys': j if is_sys else 0,
            'hasch': f'=IF({cn}=0,0,IF(COUNTIFS({rng_("par")},{j},{rng_("ok")},1)>0,1,0))',     # 有能用的明细科目
            'full': f'=IF({c("ok")}=1,{t}&" "&TRIM({name}&""),"")',
        }
        if is_sys:
            f['ax'] = AX[aux_]
            f['bsi'] = BI[bs_]
            want = int(code_) * (100 if len(code_) == 4 else 1)
            f['ok'] = f'=IF(AND({cn}={want},{first}=1,TRIM({name}&"")<>"",NOT({wild(name)})),1,0)'
        else:
            f['ax'] = f'=IF({tr(aux)}="",IF({par}>0,INDEX({rng_("ax")},{par}),0),{code_of(aux, AUX_TYPES)}-1)'
            f['bsi'] = f'=IF({tr(bs)}="",IF({par}>0,INDEX({rng_("bsi")},{par}),0),{code_of(bs, BS_ITEMS)})'
            f['ok'] = (f'=IF(AND(TRIM({name}&"")<>"",NOT({wild(name)}),{cn}>0,{first}=1,OR({ci}=1,{ci}=2,{ci}=3),'
                       f'OR({lvl}=1,AND({par}>0,MOD({cn},100)<>0,INDEX({rng_("kid")},MAX(1,{par}))=1)),OR({ax}=0,{ax}=1),'
                       f'OR({lvl}=1,{ax}=INDEX({rng_("ax")},MAX(1,{par}))),{bs_ok}),1,0)')
        f['grp'] = f'=IF({ax}=1,IF({g1},1,IF({g2},2,0)),0)'
        sysj = c('sys')
        okr = f'{c("ok")}=1'
        f['man'] = f'=IF(AND({okr},OR({sysj}=0,{_in(sysj, MAN_SYS)})),1,0)'
        f['oq'] = f'=IF(AND({okr},OR(AND({sysj}=0,{ci}<=3),{_in(sysj, OQ_SYS)})),1,0)'
        f['kid'] = f'=IF(AND({okr},OR(AND({sysj}=0,{lvl}=1),{_in(sysj, KID_SYS)})),1,0)'
        auto(ws, r, C['cls'], f'=IF({ci}=0,"",{chooser(["资产", "负债", "所有者权益", "成本", "损益"], f"MAX(1,MIN(5,{ci}))")})', None)
        auto(ws, r, C['dir'], f'=IF({c("dr")}=1,"借",IF({c("dr")}=-1,"贷",""))', None)
        content = _content(code, name)
        tips = [(wild(name), WILD_MSG)]
        if is_sys:
            tips += [(f'{cn}<>{want}', f'系统科目的代码不能改（改回 {code_}）'),
                     (f'TRIM({name}&"")=""', '没填科目名称'),
                     (f'{first}=0', '科目代码重复（只认第一个）')]
        else:
            tips += [(f'TRIM({name}&"")=""', '没填科目名称'),
                     (f'{cn}=0', '科目代码要填 4 位或 6 位数字'),
                     (f'AND({lvl}=2,MOD({cn},100)=0)', '6 位明细代码的最后两位不能是 00'),
                     (f'{first}=0', '科目代码重复（只认第一个）'),
                     (f'OR({ci}<1,{ci}>3)', '自己加的科目只能是资产、负债、所有者权益类（1、2、3 开头）；损益用收支类别分'),
                     (f'AND({lvl}=2,{par}=0)', '明细科目的上级（前 4 位）不在表里'),
                     (f'AND({lvl}=2,INDEX({rng_("kid")},MAX(1,{par}))<>1)', '这个上级科目下面不能加明细（系统自动记账用的，或上级那一行有问题）'),
                     (f'{ax}<0', '辅助核算只选 无、往来单位'),
                     (f'AND({ax}<>0,{ax}<>1)', '辅助核算只选 无、往来单位'),
                     (f'AND({lvl}=2,INDEX({rng_("ax")},MAX(1,{par}))=1,{ax}<>1)', '往来科目的明细，辅助核算也要选往来单位'),
                     (f'AND({lvl}=2,INDEX({rng_("ax")},MAX(1,{par}))<>1,{ax}=1)', '上级科目没有往来单位辅助核算，明细也不能选往来单位'),
                     (f'AND({tr(bs)}="",{bsi}=0)', '没选资产负债表项目'),
                     (f'NOT({bs_ok})', '资产负债表项目只选 ' + '、'.join(BS_CUSTOM))]
        f['tip'] = codechain(tips, empty_if=f'NOT({content})')
        f = {k: v for k, v in f.items() if v is not None}
        put(ws, r, C, f, KM_HIDDEN)
        _list_cols(ws, C, r, j, 'man', 'cm', 'lm')
        _list_cols(ws, C, r, j, 'oq', 'cq', 'lq')
        helper(ws, r, C['cg'], f'={"0" if r == R0 else C["cg"] + str(r - 1)}+IF(AND({okr},{c("grp")}>0),1,0)', INT)
        helper(ws, r, C['lg'], f'=IFERROR(INDEX(${C["full"]}${R0}:${C["full"]}${KM1},MATCH({j},${C["cg"]}${R0}:${C["cg"]}${KM1},0))&"","")', GEN)
        helper(ws, r, C['cl'], f'={"0" if r == R0 else C["cl"] + str(r - 1)}+IF(AND({okr},{_in(sysj, LOAN_SYS)}),1,0)', INT)
        helper(ws, r, C['ll'], f'=IFERROR(INDEX(${C["full"]}${R0}:${C["full"]}${KM1},MATCH({j},${C["cl"]}${R0}:${C["cl"]}${KM1},0))&"","")', GEN)
        if is_sys:
            for k in ('code', 'name'):
                ws[f'{C[k]}{r}'].font = F_TOTAL
    finish(ws, C, KM_HIDDEN, C['tip'], KM1, last)
    dv(ws, '无,往来单位', f'{C["aux"]}{R0 + len(SYS_KM)}:{C["aux"]}{KM1}')
    dv(ws, ','.join(BS_CUSTOM), f'{C["bs"]}{R0 + len(SYS_KM)}:{C["bs"]}{KM1}')


# ===================================================================== 贷款登记
def build_ln(ws):
    C = LNc
    fm = {'no': TEXT, 'd1': DATE_CN, 'd2': DATE_CN, 'amt': MONEY, 'rate': '0.00%', 'p0': MONEY, 'i0': MONEY}
    last = list_sheet(ws, LN_SPEC, C, LN_INPUT + LN_CALC, LN_HIDDEN, LN1, f'{CO} 绿意达鑫充电站 · 贷款登记（一笔贷款一行；借钱、还本、付息记在资金台帐）',
                      '一笔贷款（或一个股东借给公司的钱）一行：贷款编号（自己编，例如 DK001）、贷款单位（要在往来单位表里）、类型、借款日期、到期日期、合同金额、年利率'
                      '（空＝不计息）。利息怎么记（淡绿）：有利率的「按月计提」（报表本每个月按月末本金×年利率÷12 计提，借财务费用、贷应付利息；付利息的时候资金台帐'
                      '选「借款利息」冲应付利息）；没有利率或者选「付息时记费用」的，付利息的时候直接记财务费用。借款科目（淡绿）：股东借款记「股东借款」，借期一年以上'
                      '记长期借款，其他记短期借款。资金台帐借进来、还本金选「借款」类的收支类别（股东借款、银行借款、其他借款），付利息选「借款利息」，都要填贷款编号。'
                      '开账以前借的，期初本金、期初应付利息填开账那天的。已借入、已还本金、本金余额、已付利息按资金台帐算（记到最后）；计提的利息看报表本【贷款明细】。',
                      {'no': 11, 'party': 22, 'type': 11, 'd1': 15, 'd2': 15, 'amt': 14, 'rate': 9, 'how': 12, 'km': 16, 'p0': 14, 'i0': 13,
                       'repay': 14, 'note': 22, 'got': 14, 'back': 14, 'bal': 14, 'ipaid': 13, 'state': 9, 'tip': 40},
                      'C4', TAB_ORANGE, note_h=100, hdr_h=72, fmts=fm)
    for r in range(R0, LN1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        p, ti, hi, ki, ru = c('p_i'), c('type_i'), c('how_i'), c('km_i'), c('rate_u')
        content = _content(c('no'), c('party'), c('type'), c('amt'), c('p0'))
        calc_cell(ws, r, C['how'], f'=IF(NOT({content}),"",IF({ru}>0,"{LN_HOW[0]}","{LN_HOW[1]}"))', GEN)
        long_ = f'AND(ISNUMBER({c("d1")}),ISNUMBER({c("d2")}),INT(N({c("d2")}))>EDATE(INT(N({c("d1")})),12))'
        full = lambda key: f'INDEX(科目全名,{SYS[key]})&""'
        calc_cell(ws, r, C['km'], f'=IF(NOT({content}),"",IF({ti}={LN_TYPES.index("股东借款") + 1},{full("loan_h")},IF({long_},{full("loan_l")},'
                                  f'{full("loan_s")})))', GEN)
        loan_km = _in(ki, LOAN_SYS)
        okc = (f'AND({c("key")}<>"",{c("first")}=1,{pv(p)},OR({tr(c("type"))}="",{ti}>0),{hi}>0,{loan_km},{kv(ki)},'
               f'{numok(c("amt"), c("p0"), c("i0"))},OR({tr(c("rate"))}="",{rate_of(c("rate"))}<>""),'
               f'OR({tr(c("d1"))}="",ISNUMBER({c("d1")})),OR({tr(c("d2"))}="",ISNUMBER({c("d2")})))')
        okr = f'{c("ok")}=1'
        zj_l = f'{zj_("ln_i")},{j}'
        f = {
            'key': f'=IF({tr(c("no"))}="","",{skey(c("no"))})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${LN1},0)={j},1,0))',
            'p_i': '=' + idx(c('party'), '单位'),
            'type_i': f'=IF({tr(c("type"))}="",0,{code_of(c("type"), LN_TYPES)})',
            'rate_u': f'=IF({rate_of(c("rate"))}="",0,{rate_of(c("rate"))})',
            'how_i': f'=IF({tr(c("how"))}="",IF({ru}>0,1,2),{code_of(c("how"), LN_HOW)})',
            'km_i': '=' + km_of(c('km')),
            's': f'=IF(ISNUMBER({c("d1")}),MAX(1,{mon(c("d1"))}),1)',
            'd2u': '=' + dval(c('d2')),
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'got': f'=IF({okr},SUMIFS({zj_("net")},{zj_l},{zj_("eff")},{CT["借款"]},{zj_("net")},">0"),"")',
            'back': f'=IF({okr},-SUMIFS({zj_("net")},{zj_l},{zj_("eff")},{CT["借款"]},{zj_("net")},"<0"),"")',
            'ipaid': f'=IF({okr},-SUMIFS({zj_("net")},{zj_l},{zj_("eff")},{CT["借款利息"]}),"")',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{c("ok")}',
        }
        f['bal'] = f'=IF({okr},ROUND(N({c("p0")})+{c("got")}-{c("back")},2),"")'
        d2u = c('d2u')
        f['state'] = (f'=IF({okr},IF(AND({c("bal")}<=0.005,OR({c("got")}>0,N({c("p0")})>0)),"已还清",IF(AND({d2u}>0,{d2u}<最后记录日),"已到期",'
                      f'IF(AND({d2u}>0,{d2u}-最后记录日<=30),"快到期","正常"))),"")')
        f['tip'] = codechain([
            (f'{tr(c("no"))}=""', '没填贷款编号'),
            (f'{c("first")}=0', '贷款编号重复（只认第一个）'),
            (f'{tr(c("party"))}=""', '没填贷款单位'),
            (f'{p}=0', '贷款单位不在【往来单位】表'),
            (f'NOT({pv(p)})', '【往来单位】表这个单位那一行有问题'),
            (f'AND({tr(c("type"))}<>"",{ti}=0)', '贷款类型只选 ' + '、'.join(LN_TYPES)),
            (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '年利率要填数字（4.35% 这样）'),
            (f'{hi}=0', '利息怎么记只选 ' + '、'.join(LN_HOW)),
            (f'OR(NOT({kv(ki)}),NOT({loan_km}))', '借款科目只选 短期借款、股东借款、长期借款'),
            (f'NOT({numok(c("amt"), c("p0"), c("i0"))})', '合同金额、期初本金、期初应付利息要填数字'),
            (f'AND({tr(c("d1"))}<>"",NOT(ISNUMBER({c("d1")})))', '借款日期要填日期'),
            (f'AND({tr(c("d2"))}<>"",NOT(ISNUMBER({c("d2")})))', '到期日期要填日期'),
            (f'AND({hi}=1,{ru}=0)', '注意：选了按月计提但是没有年利率（不会计提）'),
            (f'AND({ti}={LN_TYPES.index("股东借款") + 1},{p}>0,INDEX(单位类型码,MAX(1,{p}))<>{DT["股东"]})', '注意：贷款单位不是股东类型，类型选了股东借款'),
            (f'AND({okr},{c("state")}="已到期")', '注意：已经到期还没还清'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, LN_HIDDEN, {'got': MONEY, 'back': MONEY, 'bal': MONEY, 'ipaid': MONEY, 'rate_u': '0.0000', 'd2u': DATE, 'state': None})
    finish(ws, C, LN_HIDDEN, C['tip'], LN1, last)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{LN1}', warn=True)
    dv(ws, ','.join(LN_TYPES), f'{C["type"]}{R0}:{C["type"]}{LN1}')
    dv(ws, ','.join(LN_HOW), f'{C["how"]}{R0}:{C["how"]}{LN1}')
    dv(ws, '=L_贷款科目', f'{C["km"]}{R0}:{C["km"]}{LN1}')


# ===================================================================== 手工凭证
def build_sg(ws):
    C = SGc
    fm = {'date': DATE_CN, 'no': GEN, 'dr': MONEY, 'cr': MONEY, 'km': TEXT}
    last = list_sheet(ws, SG_SPEC, C, SG_INPUT, SG_HIDDEN, SG1, f'{CO} 绿意达鑫充电站 · 手工凭证（系统不会自动做的分录：计提所得税、更正、重分类…）',
                      '一行一个分录：日期、凭证号（每个月从 1 编；同一个月、同一个号的几行是一张凭证）、摘要、科目（填代码，或从下拉选「5801 所得税费用」这样）、'
                      '往来单位（科目是往来科目的要填）、收支类别（损益科目可以选，费用明细按它分）、借方或贷方（一行只填一边）。一张凭证借方合计要等于贷方合计，'
                      '不平的整张不算（红字）。资金账户、资产、贷款、跨月、本年利润这些系统自动记的科目不能用（钱的进出记资金台帐）。例：计提企业所得税：借 5801 '
                      '所得税费用、贷 222106 应交税费—应交企业所得税；交税的时候资金台帐记「缴已计提的所得税」。报表本的记账凭证里是「转」字，排在系统的转账凭证后面。',
                      {'date': 15, 'no': 10, 'memo': 30, 'km': 28, 'party': 22, 'cat': 14, 'dr': 14, 'cr': 14, 'note': 20, 'tip': 44},
                      'D4', TAB_ORANGE, note_h=86, hdr_h=58, fmts=fm)
    rng_ = lambda k: f'${C[k]}${R0}:${C[k]}${SG1}'
    pl0 = SYS['rev']
    assert [SYS[k] for k in PL_SYS] == list(range(pl0, pl0 + len(PL_SYS)))
    for r in range(R0, SG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        du, mi, nn, ki, ax, p, ci = c('du'), c('mi'), c('nn'), c('km_i'), c('ax'), c('p_i'), c('cat_i')
        content = _content(c('date'), c('no'), c('memo'), c('km'), c('party'), c('dr'), c('cr'))
        nums_ok = numok(c('dr'), c('cr'))
        catgs = f'IF({ci}>0,N(INDEX(类别项目码,{ci})),0)'
        okr = f'{c("ok")}=1'
        gs_chain = ','.join(('IF(' + catgs + '=9,9,10)') if k == 'nrev' else str(KM_GS[k]) for k in PL_SYS)
        f = {
            'du': '=' + dval(c('date')),
            'mi': f'=IF({du}=0,0,{mon(du)})',
            'nn': f'=IF(AND(ISNUMBER({c("no")}),N({c("no")})=INT(N({c("no")})),N({c("no")})>=1,N({c("no")})<=999),N({c("no")}),0)',
            'km_i': '=' + km_of(c('km')),
            'ax': f'=IF({ki}>0,N(INDEX(科目辅助,{ki})),0)',
            'p_i': '=' + idx(c('party'), '单位'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'v': f'=IF({nums_ok},ROUND(N({c("dr")})-N({c("cr")}),2),0)',
            'gk': f'=IF(AND({du}>=开账日,{mi}>=1,{mi}<={N_MON},{nn}>0),{mi}*1000+{nn},0)',
        }
        gk = c('gk')
        f['rok'] = (f'=IF(AND({gk}>0,{kv(ki)},N(INDEX(科目手工,MAX(1,{ki})))=1,{nums_ok},OR(N({c("dr")})=0,N({c("cr")})=0),{c("v")}<>0,'
                    f'IF({ax}=1,{pv(p)},OR({tr(c("party"))}="",{p}>0)),OR({tr(c("cat"))}="",{ci}>0)),1,0)')
        f['gsum'] = f'=IF({gk}=0,0,ROUND(SUMIFS({rng_("v")},{rng_("gk")},{gk}),2))'
        f['gbad'] = f'=IF({gk}=0,0,COUNTIFS({rng_("gk")},{gk},{rng_("rok")},0))'
        f['gn'] = f'=IF({gk}=0,0,COUNTIF({rng_("gk")},{gk}))'
        f['gfirst'] = f'=IF({gk}=0,0,IF(MATCH({gk},{rng_("gk")},0)={j},1,0))'
        f['ok'] = f'=IF(AND({c("rok")}=1,ABS({c("gsum")})<0.005,{c("gbad")}=0,{c("gn")}>=2),1,0)'
        f['aux'] = f'=IF({ax}={AX["往来单位"]},{p},IF(AND({ax}={AX["收支类别"]},{ci}>0),{AUX_CAT0}+{ci},0))'
        f['lk'] = f'=IF({okr},{ki}*1000+{c("aux")},0)'
        f['m'] = f'=IF({okr},{mi},0)'
        f['val'] = f'=IF({okr},{c("v")},0)'
        f['pk'] = f'=IF(AND({okr},{ax}={AX["往来单位"]},N(INDEX(科目组,MAX(1,{ki})))>0),N(INDEX(科目组,MAX(1,{ki})))*1000+{p},0)'
        f['gs'] = f'=IF(OR({c("ok")}=0,{ki}<{pl0},{ki}>{pl0 + len(PL_SYS) - 1}),0,CHOOSE({ki}-{pl0 - 1},{gs_chain}))'
        gs = c('gs')
        f['amt'] = f'=IF({gs}=0,0,IF({gs}<=7,{c("val")},-{c("val")}))'
        f['k'] = f'=IF({gs}=0,0,{gs}*1000+{mi})'
        f['ck'] = f'=IF(AND({gs}>=1,{gs}<=10,{ci}>0),{ci}*1000+{mi},0)'
        f['cgk'] = f'=IF(AND({gs}>=1,{gs}<=5,{ci}>0),IF(N(INDEX(类别分组码,MAX(1,{ci})))>0,N(INDEX(类别分组码,MAX(1,{ci})))*1000+{mi},0),0)'
        f['vk'] = f'=IF(AND({okr},{c("gfirst")}=1),{mi}*100000+{nn},0)'
        f['vl'] = f'=IF({okr},{gk}*10000+{j},0)'
        f['sk'] = f'=IF(AND({okr},{ax}={AX["往来单位"]},{p}>0),{du}*100000+{SK_OFF["sg"] + j},0)'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天的余额填【期初余额】）') + [
            (f'{nn}=0', '凭证号要填 1～999 的整数'),
            (f'{tr(c("km"))}=""', '没填科目'),
            (f'{ki}<=0', '科目不在【会计科目】表（填代码，例如 5801）'),
            (f'NOT({kv(ki)})', '【会计科目】表这个科目那一行有问题'),
            (f'N(INDEX(科目手工,MAX(1,{ki})))<>1', '这个科目是系统自动记账用的，手工凭证不能用（钱的进出记资金台帐，资产、贷款记它们的表）'),
            (f'AND({ax}={AX["往来单位"]},{tr(c("party"))}="")', '这个科目要填往来单位'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({ax}={AX["往来单位"]},NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({tr(c("cat"))}<>"",{ci}=0)', '收支类别不在【基础资料】③'),
            (f'NOT({nums_ok})', '借方、贷方要填数字'),
            (f'AND(N({c("dr")})<>0,N({c("cr")})<>0)', '一行只填借方或贷方一边'),
            (f'{c("v")}=0', '没填金额'),
            (f'{c("gn")}<2', '一张凭证至少要两行（同一个月、同一个凭证号）'),
            (f'ABS({c("gsum")})>=0.005', '这张凭证借贷不平（借方合计跟贷方合计不一样），整张不算'),
            (f'{c("gbad")}>0', '这张凭证有别的行是红字，整张不算'),
            (f'AND({ax}<>{AX["往来单位"]},{tr(c("party"))}<>"")', '注意：这个科目不用填往来单位（不算）'),
            (f'AND({ax}<>{AX["收支类别"]},{tr(c("cat"))}<>"")', '注意：收支类别只有损益科目才用（不算）'),
            (f'AND({ci}>0,{ax}={AX["收支类别"]},N(INDEX(类别损益科目,MAX(1,{ci})))<>{ki})', '注意：收支类别的利润表项目跟科目不一样（利润表按科目算）'),
            (f'N(INDEX(科目有明细,MAX(1,{ki})))=1', '注意：这个科目有明细科目，最好记到明细'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, SG_HIDDEN, {'du': DATE, 'v': MONEY, 'val': MONEY, 'gsum': MONEY, 'amt': MONEY, 'vk': '0', 'vl': '0', 'sk': '0'})
    finish(ws, C, SG_HIDDEN, C['tip'], SG1, last)
    print_to_last(ws, [C['date'], C['km'], C['dr'], C['cr']], C['err'], last, SG1)
    dv(ws, '=L_手工科目', f'{C["km"]}{R0}:{C["km"]}{SG1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{SG1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{SG1}', warn=True)


# ===================================================================== 期初余额
def build_qc(ws):
    C = QCc
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} 绿意达鑫充电站 · 期初余额（开账那天的科目余额：账户、往来单位、资产、贷款以外的）',
                      '开账那天还有余额的科目才填：资金账户的余额填【基础资料】②，往来单位的应收应付、其他往来填【往来单位】，资产填【资产登记】（入账日期填开账以前的），'
                      '贷款填【贷款登记】的期初本金、期初应付利息；这些以外的填这里：实收资本（往来单位填股东）、应交税费、其他应收应付、自己加的科目。'
                      '科目填代码或从下拉选，往来科目要填往来单位，借方或贷方填一边。开账那天的未分配利润自动倒算（资产－负债－实收资本）。',
                      {'km': 28, 'party': 22, 'dr': 15, 'cr': 15, 'note': 30, 'tip': 40}, 'B4', TAB_GRAY, note_h=72, hdr_h=44,
                      fmts={'dr': MONEY, 'cr': MONEY, 'km': TEXT})
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ki, ax, p = c('km_i'), c('ax'), c('p_i')
        content = _content(c('km'), c('party'), c('dr'), c('cr'))
        nums_ok = numok(c('dr'), c('cr'))
        okr = f'{c("ok")}=1'
        f = {
            'km_i': '=' + km_of(c('km')),
            'ax': f'=IF({ki}>0,N(INDEX(科目辅助,{ki})),0)',
            'p_i': '=' + idx(c('party'), '单位'),
            'aux': f'=IF({ax}={AX["往来单位"]},{p},0)',
            'v': f'=IF({nums_ok},ROUND(N({c("dr")})-N({c("cr")}),2),0)',
        }
        f['ok'] = (f'=IF(AND({kv(ki)},N(INDEX(科目期初,MAX(1,{ki})))=1,{nums_ok},OR(N({c("dr")})=0,N({c("cr")})=0),{c("v")}<>0,'
                   f'IF({ax}=1,{pv(p)},OR({tr(c("party"))}="",{p}>0))),1,0)')
        f['lk'] = f'=IF({okr},{ki}*1000+{c("aux")},0)'
        f['pk'] = f'=IF(AND({okr},{ax}={AX["往来单位"]},N(INDEX(科目组,MAX(1,{ki})))>0),N(INDEX(科目组,MAX(1,{ki})))*1000+{p},0)'
        f['tip'] = codechain([
            (f'{tr(c("km"))}=""', '没填科目'),
            (f'{ki}<=0', '科目不在【会计科目】表（填代码，例如 3001）'),
            (f'NOT({kv(ki)})', '【会计科目】表这个科目那一行有问题'),
            (f'N(INDEX(科目期初,MAX(1,{ki})))<>1', '这个科目的期初不填这里（账户、资产、贷款、未分配利润各有地方填，损益类没有期初）'),
            (f'AND({ax}={AX["往来单位"]},{tr(c("party"))}="")', '这个科目要填往来单位'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({ax}={AX["往来单位"]},NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'NOT({nums_ok})', '借方、贷方要填数字'),
            (f'AND(N({c("dr")})<>0,N({c("cr")})<>0)', '一行只填借方或贷方一边'),
            (f'{c("v")}=0', '没填金额'),
            (f'AND({ax}<>{AX["往来单位"]},{tr(c("party"))}<>"")', '注意：这个科目不用填往来单位（不算）'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, QC_HIDDEN, {'v': MONEY})
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    dv(ws, '=L_期初科目', f'{C["km"]}{R0}:{C["km"]}{QC1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{QC1}', warn=True)
