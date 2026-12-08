"""Entry book, part 4: 资产登记 (fixed assets with depreciation, 长期待摊费用 and 待摊费用 amortized by month; 入账 and 处置 are
转账凭证: slots A..F), 合同台账."""
from ebase115 import *


def _content(*cells):
    return 'OR(' + ','.join(f'{tr(x)}<>""' for x in cells) + ')'


# ===================================================================== 资产登记
def build_zc(ws):
    C = ZCc
    fm = {'cost': MONEY, 'buy': DATE_CN, 'book': DATE_CN, 'start': MONTH_CN, 'pre': MONEY, 'disp': DATE_CN, 'dprice': MONEY,
          'no': TEXT, 'months': INT, 'salv': RATE}
    last = list_sheet(ws, ZC_SPEC, C, ZC_INPUT + ZC_CALC, ZC_HIDDEN, ZC1, f'{CO} 绿意达鑫充电站 · 资产登记（固定资产、长期待摊费用、待摊费用）',
                      '一项一行。固定资产（充电设备、办公、电子、运输设备…）入账次月起按月折旧（原值×(1－残值率)÷月数，最后一个月补尾差）；长期待摊费用（租的场地上的工程、'
                      '装修、大门、硬化）、待摊费用（一次付一年的租金、一次付几个月的暖气费）开始月份起按月摊、没有残值。月数、残值率、计入（营业成本／管理费用／销售费用）'
                      '淡绿＝按类别，可以改。填了供应商的：入账日期那天记欠他的（原值，含税），付钱在资金台帐记「付款」选他（先付的是预付）；没填供应商的：资金台帐记'
                      '「购置资产」填这里的编码。开账以前就有的资产：入账日期填开账以前的，开账前已提空着＝按月数自动算。卖掉、报废填处置日期和价款（处置那个月照提）。',
                      {'no': 10, 'name': 30, 'kind': 13, 'qty': 6, 'party': 22, 'cost': 14, 'buy': 15, 'book': 15, 'start': 13,
                       'months': 9, 'salv': 9, 'pre': 12, 'pl': 10, 'disp': 15, 'dprice': 12, 'note': 26, 'mdep': 12, 'accum': 14, 'net': 14,
                       'tip': 40}, 'C4', TAB_ORANGE, note_h=86, hdr_h=86, fmts=fm)
    months_chain = 'CHOOSE(MAX(1,{k}),' + ','.join(str(ZC_MONTHS[x]) for x in ZC_KINDS) + ')'
    for r in range(R0, ZC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        ki, grp, p = c('kind_i'), c('grp'), c('p_i')
        content = _content(c('no'), c('name'), c('kind'), c('cost'), c('book'))
        calc_cell(ws, r, C['months'], f'=IF(OR(NOT({content}),{ki}=0),"",{months_chain.format(k=ki)})', INT)
        calc_cell(ws, r, C['salv'], f'=IF(OR(NOT({content}),{ki}=0),"",IF({grp}=1,固资残值率,0))', RATE)
        pld = 'IF(OR(' + ','.join(f'{ki}={ZK[x]}' for x in ZC_PL_DEFAULT) + f'),"{ZC_PL[0]}","{ZC_PL[1]}")'
        calc_cell(ws, r, C['pl'], f'=IF(OR(NOT({content}),{ki}=0),"",{pld})', GEN)
        bdu, bi, s, n, sv, cap = c('bdu'), c('bi'), c('s'), c('n'), c('sv'), c('cap')
        mdep, base, s1, lastm, adj, di, end, adjm = c('mdep'), c('base'), c('s1'), c('last'), c('adj'), c('di'), c('end'), c('adjm')
        okc = (f'AND({c("key")}<>"",{c("first")}=1,{tr(c("name"))}<>"",{ki}>0,ISNUMBER({c("cost")}),N({c("cost")})>0,{bdu}>0,{bi}<={N_MON},'
               f'{n}>0,{sv}<>"",{c("pl_i")}>0,{numok(c("qty"), c("pre"), c("dprice"))},'
               f'OR({tr(c("party"))}="",{pv(p)}),OR({tr(c("buy"))}="",ISNUMBER({c("buy")})),OR({tr(c("start"))}="",ISNUMBER({c("start")})),'
               f'OR({tr(c("disp"))}="",AND(ISNUMBER({c("disp")}),INT(N({c("disp")}))>={bdu})))')
        okr = f'{c("ok")}=1'
        elapsed = f'MAX(0,MIN({n},1-{s}))'
        upto_last = f'MIN({end},最后月序)'
        f = {
            'key': f'=IF({tr(c("no"))}="","",{skey(c("no"))})',
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${ZC1},0)={j},1,0))',
            'kind_i': f'=IF({tr(c("kind"))}="",0,{code_of(c("kind"), ZC_KINDS)})',
            'grp': f'=IF({ki}=0,0,IF({ki}<={len(ZC_FA)},1,IF({ki}={ZK["长期待摊费用"]},2,3)))',
            'p_i': '=' + idx(c('party'), '单位'),
            'pl_i': f'=IF({tr(c("pl"))}="",0,{code_of(c("pl"), ZC_PL)})',
            'bdu': '=' + dval(c('book')),
            'bi': f'=IF({bdu}=0,0,{mon(bdu)})',
            's': f'=IF(ISNUMBER({c("start")}),{mon(c("start"))},IF({grp}=1,{bi}+1,{bi}))',
            'n': f'=IF(ISNUMBER({c("months")}),MAX(0,INT({c("months")})),0)',
            'sv': f'=IF({rate_of(c("salv"))}="",IF({tr(c("salv"))}="",0,""),{rate_of(c("salv"))})',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'cap': f'=IF({okr},ROUND(N({c("cost")})*(1-{sv}),2),0)',
            'mdep': f'=IF(AND({okr},{n}>0),ROUND({cap}/{n},2),0)',
            'base': f'=IF({okr},IF(ISNUMBER({c("pre")}),{c("pre")},IF({elapsed}>={n},{cap},{mdep}*{elapsed})),0)',
            's1': f'=MAX(1,{s})',
            'last': f'={s}+{n}-1',
            'di': f'=IF(AND({okr},ISNUMBER({c("disp")})),{mon(c("disp"))},{FAR})',
            'end': f'=MIN({lastm},{di})',
            'adjm': f'=IF(AND({okr},{lastm}>={s1},{lastm}<={di}),{lastm},0)',
            'adj': f'=IF({adjm}>0,ROUND({cap}-{base}-{mdep}*({lastm}-{s1}+1),2),0)',
            'cumd': f'=IF({okr},{base}+{mdep}*MAX(0,{end}-{s1}+1)+IF(AND({adjm}>0,{adjm}<={end}),{adj},0),0)',
            'gain': f'=IF(AND({okr},{di}<{FAR}),ROUND(N({c("dprice")})-(N({c("cost")})-{c("cumd")}),2),0)',
            'isnew': f'=IF(AND({okr},{bdu}>=开账日),1,0)',
            'hd': f'=IF(AND({c("isnew")}=1,{p}>0),-ROUND(N({c("cost")}),2),0)',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{c("ok")}',
        }
        f['sk'] = f'=IF({c("hd")}<>0,{bdu}*100000+{SK_OFF["zc"] + j},0)'
        f['gk'] = f'=IF(AND({okr},{di}<{FAR}),{di},0)'
        isn = f'{c("isnew")}=1'
        dsp = f'AND({okr},{di}<{FAR},{di}>=1)'
        dfa = f'AND({dsp},{grp}=1)'
        akm = c('akm')
        f['akm'] = f'=IF({okr},CHOOSE({grp},{SYS["fa"]}*1000+{ki},{SYS["lt"]}*1000,{SYS["ppd"]}*1000),0)'
        f['dd'] = f'=IF({dsp},INT(N({c("disp")})),0)'
        f['vkA'] = f'=IF({isn},{bi}*100000+{j},0)'
        f['vkC'] = f'=IF({dsp},{di}*100000+{j},0)'
        f['kA'] = f'=IF({isn},{akm},0)'
        f['kB'] = f'=IF({isn},IF({p}>0,N(INDEX(单位科目,{p}))*1000+{p},{SYS["eqp"]}*1000+{j}),0)'
        f['kC'] = f'=IF({dsp},{SYS["eqp"]}*1000+{j},0)'
        f['kD'] = f'=IF({dfa},{SYS["accd"]}*1000+{ki},0)'
        f['kE'] = f'=IF({dsp},{akm},0)'
        f['kF'] = f'=IF({dsp},{SYS["gain"] * 1000 + 9},0)'
        f['mA'] = f'=IF({isn},{bi},0)'
        f['mB'] = f'=IF({isn},{bi},0)'
        for s_ in ('C', 'E', 'F'):
            f['m' + s_] = f'=IF({dsp},{di},0)'
        f['mD'] = f'=IF({dfa},{di},0)'
        f['vA'] = f'=IF({isn},ROUND(N({c("cost")}),2),0)'
        f['vB'] = f'=-{c("vA")}'
        f['vC'] = f'=IF({dsp},ROUND(N({c("dprice")}),2),0)'
        f['vD'] = f'=IF({dfa},ROUND({c("cumd")},2),0)'
        f['vE'] = f'=IF({dsp},-ROUND(N({c("cost")})-IF({grp}=1,0,{c("cumd")}),2),0)'
        f['vF'] = f'=IF({dsp},-{c("gain")},0)'
        f['wk'] = f'=IF(AND({isn},{p}>0),IF(N(INDEX(单位组,{p}))>0,N(INDEX(单位组,{p}))*1000+{p},0),0)'
        f['tip'] = codechain([
            (f'{tr(c("no"))}=""', '没填编码'),
            (f'{c("first")}=0', '编码重复（只认第一个）'),
            (f'{tr(c("name"))}=""', '没填资产名称'),
            (f'{tr(c("kind"))}=""', '类别没选'),
            (f'{ki}=0', '类别只选 ' + '、'.join(ZC_KINDS)),
            (f'NOT(ISNUMBER({c("cost")}))', '原值／金额要填数字'),
            (f'N({c("cost")})<=0', '原值／金额要大于 0'),
            (f'AND({tr(c("book"))}<>"",{bdu}=0)', '入账日期要填日期'),
            (f'{bdu}=0', '没填入账日期'),
            (f'{bi}>{N_MON}', MON_MSG),
            (f'AND({tr(c("buy"))}<>"",NOT(ISNUMBER({c("buy")})))', '购入日期要填日期'),
            (f'AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")})))', '开始月份要填日期（那个月哪天都可以）'),
            (f'{n}=0', '折旧／摊销月数要填大于 0 的数'),
            (f'{sv}=""', '残值率要填数字（5% 这样）'),
            (f'{c("pl_i")}=0', '计入只选 ' + '、'.join(ZC_PL)),
            (f'NOT({numok(c("qty"), c("pre"), c("dprice"))})', '数量、开账前已提、处置价款要填数字'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '供应商不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({tr(c("disp"))}<>"",NOT(ISNUMBER({c("disp")})))', '处置日期要填日期'),
            (f'AND(ISNUMBER({c("disp")}),INT(N({c("disp")}))<{bdu})', '处置日期早于入账日期'),
            (f'AND({c("isnew")}=0,{tr(c("party"))}<>"")', '注意：开账以前入账的不记欠供应商（开账那天欠的填【往来单位】期初应付）'),
            (f'AND({grp}=1,{s}<={bi})', '注意：固定资产一般入账次月才开始折旧'),
            (f'AND(ISNUMBER({c("pre")}),N({c("pre")})>{cap}+0.005)', '注意：开账前已提比可提总额多'),
        ], empty_if=f'NOT({content})')
        f['accum'] = (f'=IF({okr},ROUND({base}+{mdep}*MAX(0,{upto_last}-{s1}+1)+IF(AND({adjm}>0,{adjm}<={upto_last}),{adj},0),2),"")')
        f['net'] = f'=IF({okr},IF({di}<=最后月序,0,ROUND(N({c("cost")})-{c("accum")},2)),"")'
        f['mdep'] = f'=IF(AND({okr},{n}>0),ROUND({cap}/{n},2),"")'
        fmts = {k: MONEY for k in ('cap', 'base', 'adj', 'cumd', 'gain', 'hd', 'accum', 'net', 'mdep')}
        fmts.update({'bdu': DATE, 'dd': DATE, 'sv': '0.0000', 'sk': '0', 'vkA': '0', 'vkC': '0'})
        fmts.update({f'v{s_}': MONEY for s_ in ZC_SLOTS})
        put(ws, r, C, f, ZC_HIDDEN, fmts)
    finish(ws, C, ZC_HIDDEN, C['tip'], ZC1, last)
    dv(ws, ','.join(ZC_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{ZC1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZC1}', warn=True)
    dv(ws, ','.join(ZC_PL), f'{C["pl"]}{R0}:{C["pl"]}{ZC1}')


# ===================================================================== 合同台账
def build_ht(ws):
    C = HTc
    fm = {'date': DATE_CN, 'amt': MONEY, 'invoiced': MONEY, 'no': TEXT, 'copies': INT}
    last = list_sheet(ws, HT_SPEC, C, HT_INPUT, HT_HIDDEN, HT1, f'{CO} 绿意达鑫充电站 · 合同台账（采购合同、销售合同）',
                      '一份合同一行：合同编码、签订日期、合同名称、类型（采购／销售）、合同金额、对方单位（要跟往来单位的名称一样）、份数、履行情况、期限、开票金额。'
                      '已付（采购）、已收（销售）在报表本【合同台账】按资金台帐算：资金台帐填了合同编码的算那份合同；没填的，这家单位只有一份同类合同就算它。',
                      {'no': 16, 'date': 15, 'name': 32, 'type': 10, 'amt': 14, 'party': 28, 'copies': 8, 'state': 10, 'term': 22,
                       'invoiced': 13, 'note': 24, 'tip': 36}, 'C4', TAB_ORANGE, note_h=58, hdr_h=44, fmts=fm)
    for r in range(R0, HT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ti, p = c('type_i'), c('p_i')
        content = _content(c('no'), c('name'), c('type'), c('amt'), c('party'))
        okc = f'AND({tr(c("name"))}<>"",{ti}>0,{tr(c("party"))}<>"",{numok(c("amt"), c("invoiced"), c("copies"))},OR({tr(c("date"))}="",ISNUMBER({c("date")})))'
        f = {
            'key': f'=IF({tr(c("no"))}="","",{skey(c("no"))})',
            'p_i': '=' + idx(c('party'), '单位'),
            'type_i': f'=IF({tr(c("type"))}="",0,{code_of(c("type"), HT_TYPES)})',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'one': (f'=IF(AND({c("ok")}=1,{p}>0),IF(COUNTIFS(${C["p_i"]}${R0}:${C["p_i"]}${HT1},{p},${C["type_i"]}${R0}:${C["type_i"]}${HT1},{ti},'
                    f'${C["ok"]}${R0}:${C["ok"]}${HT1},1)=1,1,0),0)'),
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{c("ok")}',
        }
        f['tip'] = codechain([
            (f'{tr(c("name"))}=""', '没填合同名称'),
            (f'{tr(c("type"))}=""', '合同类型没选'),
            (f'{ti}=0', '合同类型只选 采购、销售'),
            (f'{tr(c("party"))}=""', '没填对方单位'),
            (f'NOT({numok(c("amt"), c("invoiced"), c("copies"))})', '合同金额、开票金额、份数要填数字'),
            (f'AND({tr(c("date"))}<>"",NOT(ISNUMBER({c("date")})))', '签订日期要填日期'),
            (f'AND({tr(c("no"))}<>"",COUNTIF(${C["key"]}${R0}:{C["key"]}{r},{esc(c("key"))})>1)', '注意：合同编码重复（资金台帐按编码算到第一份）'),
            (f'{p}=0', '注意：对方单位不在【往来单位】表（收付款对不上）'),
        ], empty_if=f'NOT({content})')
        put(ws, r, C, f, HT_HIDDEN)
    finish(ws, C, HT_HIDDEN, C['tip'], HT1, last)
    dv(ws, ','.join(HT_TYPES), f'{C["type"]}{R0}:{C["type"]}{HT1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{HT1}', warn=True)
    dv(ws, '正常履行,到期终止,变更,解除', f'{C["state"]}{R0}:{C["state"]}{HT1}', warn=True)
