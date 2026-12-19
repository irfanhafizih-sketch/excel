"""Entry book, part 3: 电费账单 (one power bill a row: station or 合并电费账单名, period, 户号, kWh, amount; the cost goes to the 用电月份,
owed to 付给) and 其他售电 (charging income from outside the platform: one station one month a row)."""
from ebase114 import *


def _content(*cells):
    return 'OR(' + ','.join(f'{tr(x)}<>""' for x in cells) + ')'


# ===================================================================== 电费账单
def build_gj(ws):
    C = GJc
    fm = {'d1': DATE_CN, 'd2': DATE_CN, 'kwh': KWH, 'fee': MONEY, 'pf': MONEY, 'amt': MONEY, 'price': '0.0000', 'mon': MONTH_CN,
          'hh': TEXT, **{f'j{j}': KWH2 for j in range(1, 6)}, 'iamt': MONEY, 'idate': DATE_CN, 'ino': TEXT}
    last = list_sheet(ws, GJ_SPEC, C, GJ_INPUT + GJ_CALC, GJ_HIDDEN, GJ1, f'{CO} 充电站 · 电费账单（一张账单一行）',
                      '每张电费账单（供电局的、物业代收的、酒店分摊的）记一行：站点、账期开始、账期结束、用电户号、本期电量、尖峰平谷深谷五段电量（账单「峰谷比例」'
                      '那里的度数，空着＝没填，0＝真的是 0；报表跟平台对账时谷段＝谷＋深谷）、工商业电费、功率因数调整电费、本期电费'
                      '（淡绿＝前两项加起来，账单上有合计就照填）、原始账单的文件名。成本记在用电月份（淡绿＝账期开始那个月，所属期不清楚的自己填），欠「付给」的单位'
                      '（淡绿＝站点信息的电费付给，没填＝往来单位第一个电费单位），付钱在资金台帐记「付电费」选他。几个站点共用一张账单（例如梅林古镇慢充、快充三块表一起）：'
                      '站点填【站点信息】的「合并电费账单名」，按那个月平台电量分到这几个站点。站点空着的算公共（不分到站点）。'
                      '开票：收到电费发票就填开票金额、开票日期、发票号码（分几次开的，开票金额填加起来的、号码用、隔开），未开票金额＝本期电费－开票金额。'
                      '付款不用在这里填：资金台帐记的付电费（填站点）自动分到这个站点的账单，显示已付款、未付款；资金台帐那一行的「电费账单月份」指定付哪个月的账单'
                      '（淡绿＝金额跟这个站点某一张账单一样就是那张），没指定的按用电月份从最早没付清的账单分（先欠先还）。开票和付款分开算。',
                      {'st': 34, 'd1': 16, 'd2': 16, 'hh': 16, 'kwh': 13, 'j1': 11, 'j2': 11, 'j3': 11, 'j4': 11, 'j5': 11, 'fee': 13, 'pf': 13,
                       'amt': 15, 'src': 36, 'price': 11, 'note': 40, 'mon': 13, 'party': 32, 'iamt': 14, 'idate': 16, 'ino': 22, 'uninv': 14,
                       'paid': 14, 'unpaid': 14, 'tip': 40},
                      'B4', TAB_BLUE, note_h=130, hdr_h=58, fmts=fm)
    Cg = lambda k: f'${C[k]}${R0}:${C[k]}${GJ1}'
    first_sup = f'IFERROR(MATCH({DT["电费单位"]},单位类型码,0),0)'
    for r in range(R0, GJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        p, sti, gk = c('p_i'), c('st_i'), c('gk')
        content = _content(c('st'), c('d1'), c('kwh'), c('fee'), c('amt'), c('src'), c('iamt'), c('ino'))
        calc_cell(ws, r, C['amt'], (f'=IF(OR(ISNUMBER({c("fee")}),ISNUMBER({c("pf")})),ROUND(N({c("fee")})+N({c("pf")}),2),"")'), MONEY)
        calc_cell(ws, r, C['mon'], f'=IF(ISNUMBER({c("d1")}),DATE(YEAR({c("d1")}),MONTH({c("d1")}),1),"")', MONTH_CN)
        pay = f'IF({sti}>0,N(INDEX(站点电费单位序,{sti})),IF({gk}>0,N(INDEX(站点电费单位序,{gk})),0))'
        calc_cell(ws, r, C['party'], (f'=IF(NOT({content}),"",IF({pay}>0,INDEX(单位,MAX(1,{pay}))&"",'
                                      f'IF({first_sup}>0,INDEX(单位,MAX(1,{first_sup}))&"","")))'), GEN)
        auto(ws, r, C['price'], f'=IF(AND(ISNUMBER({c("amt")}),N({c("kwh")})>0),{c("amt")}/{c("kwh")},"")', '0.0000')
        mu = c('mu')
        md = mon(mu)
        js = [c(f'j{j}') for j in range(1, 6)]
        nums = (c('kwh'), c('fee'), c('pf'), c('amt')) + tuple(js)
        stok = f'OR({tr(c("st"))}="",{sv(sti)},{gk}>0)'
        okc = (f'AND(ISNUMBER({c("amt")}),{mu}>=开账日,{md}<={N_MON},{numok(*nums)},{stok},OR({tr(c("party"))}="",{pv(p)}),'
               f'OR({tr(c("d1"))}="",ISNUMBER({c("d1")})),OR({tr(c("d2"))}="",ISNUMBER({c("d2")})))')
        okr = f'{c("ok")}=1'
        f = {
            'st_i': f'=IF({tr(c("st"))}="",0,IFERROR(MATCH({esc(tr(c("st")))},站点,0),0))',
            'gk': (f'=IF(OR({tr(c("st"))}="",{sti}>0),0,IFERROR(N(INDEX(站点合并组首,MATCH({esc(tr(c("st")))},站点合并账单名,0))),0))'),
            'mu': f'=IF(ISNUMBER({c("mon")}),DATE(YEAR({c("mon")}),MONTH({c("mon")}),1),0)',
            'p_i': '=' + idx(c('party'), '单位'),
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'du': f'=IF({okr},EOMONTH({mu},0),0)',
            'stk': f'=IF(AND({okr},{sti}>0),{sti}*1000+{c("mi")},0)',
            'pub': f'=IF(AND({okr},{sti}=0,{gk}=0),1,0)',
            'sk': f'=IF(AND({okr},{p}>0),{c("du")}*100000+{SK_OFF["gj"] + r - R0 + 1},0)',
            'jn': '=' + '+'.join(f'IF(ISNUMBER({x}),1,0)' for x in js),
            'jsum': '=' + '+'.join(f'N({x})' for x in js),
        }
        # 付款：资金台帐的付电费按电费组（站点；有合并电费账单名的整组）分到账单。先给指定这个月的（同月几张按行的先后，最后一张收多出来的），
        # 没指定的按用电月份的先后先欠先还（全组分完还多的算在最后一张）。
        gp, o = c('gp'), c('o')
        f.update({
            'gp': (f'=IF({okr},IF({sti}>0,IF(N(INDEX(站点合并组首,{sti}))>0,N(INDEX(站点合并组首,{sti})),{sti}),{gk}),0)'),
            'amt2': f'=IF({gp}>0,ROUND(N({c("amt")}),2),0)',
            'o': f'=IF({gp}>0,{mu}*10000+{r - R0 + 1},0)',
            'pp': f'=IF({gp}>0,SUMIFS(付电费金额,付电费组,{gp},付电费指定月,{mu}),0)',
            'ap': f'=IF({gp}>0,SUMIFS({Cg("amt2")},{Cg("gp")},{gp},{Cg("mu")},{mu},{Cg("o")},"<"&{o}),0)',
            'lm': f'=IF({gp}>0,IF(COUNTIFS({Cg("gp")},{gp},{Cg("mu")},{mu},{Cg("o")},">"&{o})=0,1,0),0)',
            'e': (f'=IF({gp}>0,IF({c("lm")}=1,MAX(0,{c("pp")}-{c("ap")}),MIN({c("amt2")},MAX(0,{c("pp")}-{c("ap")}))),0)'),
            'rem': f'=IF({gp}>0,MAX(0,{c("amt2")}-{c("e")}),0)',
            'ff': f'=IF({gp}>0,SUMIFS(付电费金额,付电费组,{gp},付电费指定月,0),0)',
            'fp': f'=IF({gp}>0,SUMIFS({Cg("rem")},{Cg("gp")},{gp},{Cg("o")},"<"&{o}),0)',
            'lg': f'=IF({gp}>0,IF(COUNTIFS({Cg("gp")},{gp},{Cg("o")},">"&{o})=0,1,0),0)',
            'fifo': (f'=IF({gp}>0,IF({c("lg")}=1,MAX(0,{c("ff")}-{c("fp")}),MIN({c("rem")},MAX(0,{c("ff")}-{c("fp")}))),0)'),
            'ivn': f'=IF(ISNUMBER({c("iamt")}),{c("iamt")},0)',
            'paid': f'=IF(NOT({content}),"",IF({okr},ROUND({c("e")}+{c("fifo")},2),""))',
            'unpaid': f'=IF(NOT({content}),"",IF({okr},ROUND(ROUND(N({c("amt")}),2)-N({c("paid")}),2),""))',
            'uninv': f'=IF(NOT({content}),"",IF(ISNUMBER({c("amt")}),ROUND(ROUND(N({c("amt")}),2)-{c("ivn")},2),""))',
        })
        f['tip'] = codechain([
            (f'AND({tr(c("st"))}<>"",{sti}=0,{gk}=0)', '站点不在【站点信息】（也不是合并电费账单名）'),
            (f'AND({sti}>0,NOT({sv(sti)}))', '【站点信息】这个站点那一行有问题'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填本期电费'),
            (f'NOT({numok(*nums)})', '电量、电费要填数字'),
            (f'AND({tr(c("d1"))}<>"",NOT(ISNUMBER({c("d1")})))', '账期开始要填日期'),
            (f'AND({tr(c("d2"))}<>"",NOT(ISNUMBER({c("d2")})))', '账期结束要填日期'),
            (f'AND({tr(c("mon"))}<>"",NOT(ISNUMBER({c("mon")})))', '用电月份要填日期（那个月哪天都可以）'),
            (f'{mu}=0', '没填用电月份（账期开始也空着）'),
            (f'{mu}<开账日', '（开账以前的，不算：开账那天欠的电费填在【往来单位】期初应付）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '付给的单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'{tr(c("party"))}=""', '注意：没有付给的单位（往来单位里还没有电费单位），电费记不进往来'),
            (f'{tr(c("st"))}=""', '注意：站点空着（算公共，不分到站点）'),
            (f'AND({p}>0,INDEX(单位类型码,MAX(1,{p}))<>{DT["电费单位"]},INDEX(单位类型码,MAX(1,{p}))<>{DT["房东"]})', '注意：付给的单位不是电费单位、房东类型'),
            (f'AND(ISNUMBER({c("amt")}),OR(ISNUMBER({c("fee")}),ISNUMBER({c("pf")})),ABS(N({c("fee")})+N({c("pf")})-{c("amt")})>0.01)',
             '注意：本期电费跟工商业电费＋功率因数调整电费不一样'),
            (f'AND({c("jn")}>0,{c("jn")}<5)', '注意：五段电量只填了几段（空着的当 0；真的是 0 的填 0）'),
            (f'AND({c("jn")}>0,ABS({c("jsum")}-N({c("kwh")}))>0.01)', '注意：尖峰平谷深谷加起来跟本期电量不一样'),
            (f'AND(ISNUMBER({c("d1")}),ISNUMBER({c("d2")}),INT(N({c("d2")}))<INT(N({c("d1")})))', '注意：账期结束早于账期开始'),
            (f'AND(ISNUMBER({c("d1")}),ISNUMBER({c("d2")}),OR(YEAR({c("d2")})<>YEAR({c("d1")}),MONTH({c("d2")})<>MONTH({c("d1")})))',
             '注意：账期跨月（全部算在用电月份）'),
            (f'AND({tr(c("iamt"))}<>"",NOT(ISNUMBER({c("iamt")})))', '注意：开票金额要填数字（不算）'),
            (f'AND({tr(c("idate"))}<>"",NOT(ISNUMBER({c("idate")})))', '注意：开票日期要填日期'),
            (f'AND(ISNUMBER({c("iamt")}),ISNUMBER({c("amt")}),{c("ivn")}>ROUND(N({c("amt")}),2)+0.005)', '注意：开票金额比本期电费多'),
            (f'AND({okr},N({c("paid")})>ROUND(N({c("amt")}),2)+0.005)',
             '注意：已付款比本期电费多（多付或预付，未付款是负数）'),
            (f'AND({okr},{c("fifo")}>0.005,N({c("unpaid")})>0.005)',
             '注意：只付了一部分（按先欠先还分的；要指定的话在资金台帐填电费账单月份）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GJ_HIDDEN, {'mu': DATE, 'du': DATE, 'stk': '0', 'sk': '0', 'paid': MONEY, 'unpaid': MONEY, 'uninv': MONEY,
                                     'amt2': MONEY, 'o': '0', 'pp': MONEY, 'ap': MONEY, 'e': MONEY, 'rem': MONEY, 'ff': MONEY, 'fp': MONEY,
                                     'fifo': MONEY, 'ivn': MONEY})
    finish(ws, C, GJ_HIDDEN, C['tip'], GJ1, last)
    print_to_last(ws, [C['st'], C['amt'], C['kwh']], C['err'], last, GJ1)
    dv(ws, '=L_站点', f'{C["st"]}{R0}:{C["st"]}{GJ1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{GJ1}', warn=True)


# ===================================================================== 其他售电（平台以外）
def build_sd(ws):
    C = SDc
    fm = {'mon': MONTH_CN, 'kwh': KWH, 'fe': MONEY, 'fs': MONEY, 'amt': MONEY}
    last = list_sheet(ws, SD_SPEC, C, SD_INPUT + SD_CALC, SD_HIDDEN, SD1, f'{CO} 充电站 · 其他售电（平台以外的充电收入：一个站点一个月一行）',
                      '平台订单本以外的充电收入（例如重卡站用别的平台、线下结算的）记这里：站点、月份、充电量、电费、服务费、收入合计（淡绿＝电费＋服务费，有优惠的照实收填）、'
                      '欠款方（往来单位，空着＝基础资料的平台收入单位）。收入记在那个月，算到那个站点；收钱在资金台帐记收款选欠款方。平台上的收入不要在这里重复记。',
                      {'st': 26, 'mon': 13, 'kwh': 14, 'fe': 14, 'fs': 14, 'amt': 15, 'party': 24, 'note': 30, 'tip': 40},
                      'B4', TAB_BLUE, note_h=58, hdr_h=58, fmts=fm)
    for r in range(R0, SD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        p, sti = c('p_i'), c('st_i')
        content = _content(c('st'), c('mon'), c('kwh'), c('fe'), c('fs'), c('amt'))
        calc_cell(ws, r, C['amt'], f'=IF(OR(ISNUMBER({c("fe")}),ISNUMBER({c("fs")})),ROUND(N({c("fe")})+N({c("fs")}),2),"")', MONEY)
        mu = c('mu')
        md = mon(mu)
        nums = (c('kwh'), c('fe'), c('fs'), c('amt'))
        okc = (f'AND({sv(sti)},ISNUMBER({c("amt")}),{mu}>=开账日,{md}<={N_MON},{numok(*nums)},{pv(p)})')
        okr = f'{c("ok")}=1'
        disc = f'MAX(0,N({c("fe")})+N({c("fs")})-N({c("amt")}))'
        f = {
            'st_i': '=' + st_of(c('st')),
            'mu': f'=IF(ISNUMBER({c("mon")}),DATE(YEAR({c("mon")}),MONTH({c("mon")}),1),0)',
            'p_i': f'=IF({tr(c("party"))}="",平台单位序,{idx(c("party"), "单位")})',
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'mi': f'=IF({okr},{md},0)',
            'rs': f'=IF(AND({okr},ISNUMBER({c("fs")})),MIN(N({c("amt")}),MAX(0,ROUND({c("fs")}-{disc},2))),0)',
            're': f'=IF({okr},ROUND(N({c("amt")})-{c("rs")},2),0)',
            'stk': f'=IF({okr},{sti}*1000+{c("mi")},0)',
            'sk': f'=IF({okr},EOMONTH({mu},0)*100000+{SK_OFF["sd"] + r - R0 + 1},0)',
        }
        f['tip'] = codechain([
            (f'{tr(c("st"))}=""', '没填站点'),
            (f'{sti}<0', '站点不在【站点信息】'),
            (f'NOT({sv(sti)})', '【站点信息】这个站点那一行有问题'),
            (f'AND({tr(c("mon"))}<>"",NOT(ISNUMBER({c("mon")})))', '月份要填日期（那个月哪天都可以）'),
            (f'{mu}=0', '没填月份'),
            (f'{mu}<开账日', '（开账以前的，不算）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'NOT(ISNUMBER({c("amt")}))', '没填收入合计'),
            (f'NOT({numok(*nums)})', '电量、金额要填数字'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '欠款方不在【往来单位】表'),
            (f'{p}=0', '基础资料的平台收入单位不在【往来单位】表'),
            (f'NOT({pv(p)})', '【往来单位】表欠款方那一行有问题'),
            (f'AND(ISNUMBER({c("fs")}),ISNUMBER({c("fe")}),N({c("fe")})+N({c("fs")})<N({c("amt")})-0.005)', '注意：收入合计比电费＋服务费多'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, SD_HIDDEN, {'mu': DATE, 'rs': MONEY, 're': MONEY, 'stk': '0', 'sk': '0'})
    finish(ws, C, SD_HIDDEN, C['tip'], SD1, last)
    print_to_last(ws, [C['st'], C['amt']], C['err'], last, SD1)
    dv(ws, '=L_站点', f'{C["st"]}{R0}:{C["st"]}{SD1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{SD1}', warn=True)
