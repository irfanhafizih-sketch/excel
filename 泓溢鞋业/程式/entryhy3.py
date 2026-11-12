"""泓溢鞋业 entry book, part 3: 资金台帐 (every account mixed; one row = one 记账凭证; running balance per account in its own
currency), 按合同分配 (one receipt or freight payment split over several declarations), 工资表 (one row per employee per month;
month-end 计提), 手工凭证."""
from ebasehy import *
from presetshy import SYS
from calchy import esc, tr, key_of, idx, ym_of, code_of, batch_code, month_in
from entryhy import S, WR, CR, ZR, PR, KR, JR, DR, GR, SR
from entryhy2 import contract_of, zcount

SUBJ_TYPES = ','.join(str(x) for x in CT_SUBJ)


def _in(x, codes):
    return 'OR(' + ','.join(f'{x}={k}' for k in codes) + ')'


# ===================================================================== 资金台帐
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（公账、美元账户、私账、现金混合登记；一笔一行＝一张记账凭证）',
                      '每一笔钱记一行：日期、账户（空着＝第一个账户）、摘要、收入或支出（账户的币种，一行只填一边），余额自动接着算（每个账户自己的余额）。'
                      '收汇时银行扣的手续费填「手续费」（收入填实际到账的，客户按到账＋手续费冲）。美元账户的汇率（淡绿）＝【月度汇率】这个月的记账汇率。'
                      '收支类别（淡绿）按往来单位自动带（客户＝收货款、工厂＝付货款、货代＝运杂费…），可以改。收货款：几张报关单一起收的，到【按合同分配】按单号分，'
                      '只收一张的填出口合同号，都没填的按先后冲最早没收的报关单。付货款：填付款批次（例如 2026-05上），空着＝按到期先后冲。'
                      '运杂费：每次出柜付的填出口合同号或装柜日期（几个柜一起付的到【按合同分配】分），月结的填所属月份（3 月运费），归属月份（淡绿）就是费用算在哪个月，'
                      '跟付款月份不一样的自动记预提、预付。结汇：美元账户记支出，对方账户选人民币账户，对方金额填收到的人民币，差额记汇兑损益。不要在中间插行。',
                      {'date': 12, 'acct': 10, 'memo': 24, 'inc': 12, 'out': 12, 'fee': 9, 'bal': 14, 'rate': 8, 'cat': 11, 'party': 10,
                       'cno': 9, 'ref': 9, 'batch': 10, 'box': 12, 'load': 11, 'bm': 10, 'am': 10, 'peer': 10, 'xamt': 12, 'note': 18,
                       'cny': 13, 'vno': 14, 'tip': 44},
                      'D4', TAB_BLUE, note_h=118, hdr_h=58,
                      fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'fee': MONEY, 'xamt': MONEY, 'load': DATE, 'bm': MONTH_CN,
                            'ref': '@', 'box': '@', 'batch': '@'})
    for r in range(R0, ZJ1 + 1):
        i = r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        top = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        P_ = tr(c('peer'))
        inc, out, fee = f'N({c("inc")})', f'N({c("out")})', f'N({c("fee")})'
        ct = c('ctype')
        # ---- light green defaults
        calc_cell(ws, r, C['rate'], f'=IF(AND({c("cur_i")}=2,{c("date_u")}>0),{c("mrate")},"")', FX)
        dt = (f'CHOOSE(MAX(1,{c("pkind")}),{CT["收货款"]},IF({inc}>0,{CT["收回代垫运费"]},{CT["付货款"]}),{CT["运杂费"]},{CT["费用"]},'
              f'IF({inc}>0,{CT["往来"]},{CT["发工资"]}),{CT["借款"]},0)')
        calc_cell(ws, r, C['cat'], (f'=IF({P_}<>"",INDEX(类别首个,{CT["内部转账"]})&"",IF({c("party_i")}=0,"",'
                                    f'IF(INDEX(单位默认类别,{c("party_i")})>0,INDEX(类别名,INDEX(单位默认类别,{c("party_i")}))&"",'
                                    f'IF({dt}=0,"",INDEX(类别首个,MAX(1,{dt}))&""))))'), GEN)
        bmv = f'N({month_in(c("bm"))})'
        am0 = (f'IF({c("did")}>0,DATE(YEAR(INDEX(合同入账日,{c("did")})),MONTH(INDEX(合同入账日,{c("did")})),1),'
               f'IF({c("load_u")}>0,DATE(YEAR({c("load_u")}),MONTH({c("load_u")}),1),IF({bmv}>0,{bmv},'
               f'DATE(YEAR({c("date_u")}),MONTH({c("date_u")}),1))))')
        calc_cell(ws, r, C['am'], f'=IF(OR({c("ok")}=0,AND({ct}<>{CT["运杂费"]},{ct}<>{CT["费用"]})),"",{am0})', MONTH_CN)
        pi = f'IF({P_}="",0,IFERROR(MATCH({esc(P_)},账户名,0),0))'
        subj_ok = f'AND({c("csub")}>0,INDEX(科目用途,MAX(1,{c("csub")}))={USE_NORMAL})'
        f = {
            'date_u': date_u(c('date')),
            'ym': f'=IF({c("date_u")}=0,0,{ym_of(c("date_u"))})',
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户名,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户名,0),0))',
            'cur_i': f'=IF({c("acct_i")}=0,0,INDEX(账户币种码,{c("acct_i")}))',
            'atype': f'=IF({c("acct_i")}=0,0,INDEX(账户类型码,{c("acct_i")}))',
            's1': f'=IF({c("acct_i")}=0,0,INDEX(账户科目序,{c("acct_i")}))',
            'party_i': '=' + idx(c('party'), '单位名'),
            'pkind': f'=IF({c("party_i")}=0,0,INDEX(单位类型码,{c("party_i")}))',
            'cat_i': '=' + idx(c('cat'), '类别名'),
            'ctype': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'csub': f'=IF({c("cat_i")}=0,0,INDEX(类别科目序,{c("cat_i")}))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'curb': f'=IF({c("peer_i")}=0,0,INDEX(账户币种码,{c("peer_i")}))',
            'mrate': f'=IF({c("date_u")}=0,0,IFERROR(INDEX(记账汇率用,MATCH({c("ym")},汇率年月,0)),0))',
            'rate_u': f'=IF({c("cur_i")}=1,1,IF(AND(ISNUMBER({c("rate")}),N({c("rate")})>0),{c("rate")},0))',
            'rateb': f'=IF({c("peer_i")}=0,0,IF({c("curb")}={c("cur_i")},{c("rate_u")},IF({c("curb")}=1,1,{c("mrate")})))',
            'xb': (f'=IF({c("peer_i")}=0,0,IF(ISNUMBER({c("xamt")}),ABS({c("xamt")}),IF({c("curb")}={c("cur_i")},ABS({inc}-{out}),0)))'),
            'net': f'=ROUND({inc}-{out},2)',
            'gross': f'=ROUND({c("net")}+{fee},2)',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR({inc}<>0,{out}<>0),NOT(AND({inc}<>0,{out}<>0)),'
                   f'NOT({notnum(c("inc"))}),NOT({notnum(c("out"))}),NOT({notnum(c("fee"))}),{c("rate_u")}>0),1,0)'),
            'did': '=' + contract_of(c('cno')),
            'dcus': f'=IF({c("did")}=0,0,INDEX(合同客户序,{c("did")}))',
            'load_u': f'=IF(ISNUMBER({c("load")}),INT({c("load")}),0)',
            'am_u': f'=IF({tr(c("am"))}="",0,N({month_in(c("am"))}))',
            'aym': f'=IF({c("am_u")}>0,{ym_of(c("am_u"))},{c("ym")})',
            # 记法: 1 内部转账, 2 一般, 9 待查 (类别、往来单位、科目、对方账户没选对)
            'kind': (f'=IF({c("ok")}=0,0,IF({ct}={CT["内部转账"]},IF(AND({c("peer_i")}>0,{c("xb")}>0,{fee}=0),1,9),'
                     f'IF(OR({c("peer_i")}>0,{P_}<>"",{c("cat_i")}=0,{ct}=0),9,'
                     f'IF(AND({_in(ct, CT_PARTY)},{c("party_i")}=0),9,'
                     f'IF(AND({ct}={CT["收货款"]},{c("pkind")}<>{PK["客户"]}),9,'
                     f'IF(AND({_in(ct, CT_SUBJ)},NOT({subj_ok})),9,2))))))'),
            'acr': (f'=IF(AND({c("kind")}=2,OR({ct}={CT["运杂费"]},{ct}={CT["费用"]})),IF({c("aym")}<{c("ym")},1,'
                    f'IF({c("aym")}>{c("ym")},2,0)),0)'),
        }
        x = f'IF({c("acr")}=1,{S("accrued")},IF({c("acr")}=2,{S("prepaid")},{c("csub")}))'
        chooser = ','.join([str(S('ar')), str(S('ap')), x, x, c('csub'), c('csub'), str(S('wage')), c('csub'), c('csub'), c('csub'),
                            str(S('adv')), str(S('supded')), f'IF(退税估算=1,{S("refund")},退税记入)', '退税记入', '0', c('csub')])
        f.update({
            's2': (f'=IF({c("kind")}=0,0,IF({c("kind")}=9,{S("pending")},IF({c("kind")}=1,INDEX(账户科目序,{c("peer_i")}),'
                   f'CHOOSE({ct},{chooser}))))'),
            'a2': f'=IF({c("kind")}=1,{c("peer_i")},{c("party_i")})',
            'v1': f'=IF({c("ok")}=1,ROUND({c("net")}*{c("rate_u")},2),0)',
            'v3': f'=IF(AND({c("ok")}=1,{c("kind")}<>1),ROUND({fee}*{c("rate_u")},2),0)',
            'oa': f'=IF({c("ok")}=1,{c("net")},0)',
            'ob': f'=IF({c("kind")}=1,-SIGN({c("net")})*{c("xb")},0)',
            'v2': f'=IF({c("kind")}=0,0,IF({c("kind")}=1,ROUND({c("ob")}*{c("rateb")},2),-({c("v1")}+{c("v3")})))',
            'v4': f'=IF({c("kind")}=1,ROUND(-({c("v1")}+{c("v2")}),2),0)',
            'as1': f'=IF({c("acr")}>0,{c("csub")},0)',
            'a1v': f'=IF({c("acr")}>0,{c("v2")},0)',
            'a2v': f'=-{c("a1v")}',
            'as2': f'=IF({c("acr")}>0,{c("s2")},0)',
            # receipts and freight that can be split over declarations (按合同分配, by 单号)
            'amtc': f'=IF({c("kind")}<>2,0,IF({ct}={CT["收货款"]},{c("gross")},IF({ct}={CT["运杂费"]},-{c("gross")},0)))',
            'ref_k': '=' + key_of(c('ref')),
            'ref1': f'=IF({c("ref_k")}="","",IF(COUNTIF({top("ref_k")},{esc(c("ref_k"))})=1,{c("ref_k")},""))',
            'alloc': f'=IF({c("ref1")}="",0,ROUND(SUMIFS({PR("amt_u")},{PR("zrow")},{i},{PR("ok")},1),2))',
            'rem': f'=ROUND({c("amtc")}-{c("alloc")},2)',
            'rusd': (f'=IF(AND({c("kind")}=2,{ct}={CT["收货款"]}),IF({c("cur_i")}=2,{c("gross")},IF({c("mrate")}>0,'
                     f'ROUND({c("gross")}/{c("mrate")},2),0)),0)'),
            'rspec': (f'=IF(AND({c("rusd")}<>0,{c("did")}>0,{c("dcus")}={c("party_i")}),IF({c("cur_i")}=2,{c("rem")},IF({c("mrate")}>0,'
                      f'ROUND({c("rem")}/{c("mrate")},2),0)),0)'),
            'frt': f'=IF(AND({c("kind")}=2,{ct}={CT["运杂费"]}),ROUND({c("rem")}*{c("rate_u")},2),0)',
            'boxid': f'=IF({key_of(c("box"))}="",0,IFERROR(MATCH({esc(key_of(c("box")))},{CR("e_box")},0),0))',
            'fym': f'={c("aym")}',
        })
        base_box = f'SUMIFS({CR("dw")},{CR("e_box")},{esc(key_of(c("box")))})'
        base_load = f'SUMIFS({CR("dw")},{CR("e_load")},{c("load_u")})'
        base_mon = f'SUMIFS({CR("dw")},{CR("ym")},{c("fym")})'
        f.update({
            'fmode': (f'=IF({c("frt")}=0,0,IF({c("did")}>0,1,IF(AND({c("boxid")}>0,{base_box}>0),2,'
                      f'IF(AND({c("load_u")}>0,{base_load}>0),3,IF({base_mon}>0,4,5)))))'),
            'fbase': f'=CHOOSE({c("fmode")}+1,0,0,{base_box},{base_load},{base_mon},0)',
            'frate': f'=IF({c("fbase")}>0,{c("frt")}/{c("fbase")},0)',
            'bcode': f'={batch_code(c("batch"))}',
            'bkey': (f'=IF(AND({c("kind")}=2,{ct}={CT["付货款"]},{c("party_i")}>0,{c("bcode")}>0),'
                     f'IF(COUNTIF({CR("bkey")},{c("party_i")}*10000000+{c("bcode")})>0,{c("party_i")}*10000000+{c("bcode")},0),0)'),
            'pay': f'=IF(AND({c("kind")}=2,{ct}={CT["付货款"]}),{c("v2")},0)',
            'vn': f'=IF({c("ok")}=1,COUNTIFS({top("ym")},{c("ym")},{top("ok")},1),0)',
            'vkey': f'=IF({c("ok")}=1,{c("ym")}*100000+20000+{c("vn")},0)',
            'avn': f'=IF({c("acr")}>0,{zcount(["ck", "kk", "dd", "gz"], c("aym"))}+COUNTIFS({top("aym")},{c("aym")},{top("acr")},">0"),0)',
            'avkey': f'=IF({c("acr")}>0,{c("aym")}*100000+10000+{c("avn")},0)',
        })
        ranks = cum_rank([c('v1'), c('v2'), c('v3'), c('v4')])
        f['r1'], f['r2'], f['r3'] = ranks[:3]
        f['nl'] = f'=IF({c("ok")}=1,{ranks[3][1:]},0)'
        f['cny'] = f'=IF({c("ok")}=0,"",{c("v1")})'
        f['vno'] = f'=IF({c("ok")}=0,"","记-"&TEXT({c("vn")},"000")&IF({c("acr")}>0," 转-"&TEXT({c("avn")},"000"),""))'
        a = c('acct_i')
        f['bal'] = (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS({top("oa")},{top("acct_i")},{a})'
                    f'+SUMIFS({top("ob")},{top("peer_i")},{a}),2))')
        over = f'OR(AND({c("amtc")}>=0,{c("rem")}<-0.005),AND({c("amtc")}<0,{c("rem")}>0.005))'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (f'OR({notnum(c("inc"))},{notnum(c("out"))},{notnum(c("fee"))},{notnum(c("xamt"))})', '金额要填数字'),
            (f'AND({inc}<>0,{out}<>0)', '一行只填收入或支出一边'),
            (f'AND({inc}=0,{out}=0)', '没填金额'),
            (notnum(c('rate')), '汇率要填数字（1 美元换多少人民币）'),
            (f'AND({c("cur_i")}=2,{c("rate_u")}=0)', '没有汇率（【月度汇率】填这个月的记账汇率，或者这一行填汇率）'),
            (f'AND({P_}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'AND({c("peer_i")}>0,{c("curb")}<>{c("cur_i")},NOT(ISNUMBER({c("xamt")})))', '转到别的币种的账户（结汇），要填对方金额（实际收到多少）'),
            (f'AND({c("peer_i")}>0,{c("curb")}=2,{c("mrate")}=0)', '没有汇率（【月度汇率】填这个月的记账汇率）'),
            (f'AND({c("peer_i")}>0,{fee}<>0)', '内部转账不填手续费（手续费另记一行，类别选银行手续费）'),
            (f'AND({c("peer_i")}>0,{ct}<>{CT["内部转账"]})', '填了对方账户，收支类别要选内部转账（现在记到待查）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（选了往来单位会自动带；现在记到待查）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别里（现在记到待查）'),
            (f'{ct}=0', '【基础资料】这个收支类别没选类型（现在记到待查）'),
            (f'AND({ct}={CT["内部转账"]},{c("peer_i")}=0)', '内部转账要填对方账户（现在记到待查）'),
            (f'AND({_in(ct, CT_SUBJ)},NOT({subj_ok}))', '【基础资料】这个收支类别的科目没选对（现在记到待查）'),
            (f'AND({_in(ct, CT_PARTY)},{tr(c("party"))}="")', '这个类别要填往来单位（现在记到待查）'),
            (f'AND({tr(c("party"))}<>"",{c("party_i")}=0)', '往来单位不在【往来单位】（新单位先加进去）'),
            (f'AND({ct}={CT["收货款"]},{c("party_i")}>0,{c("pkind")}<>{PK["客户"]})', '收货款的往来单位要是客户（现在记到待查）'),
            (f'{c("bcode")}<0', '付款批次要写成 2026-05上（1～15 日装柜）或 2026-05下（16 日～月底）'),
            (f'AND({c("ref_k")}<>"",{c("ref1")}="")', '单号重复（【按合同分配】只认第一行）'),
            (f'AND({c("ok")}=1,{c("alloc")}<>0,{over})', '【按合同分配】分的比这一笔还多（改好以前报关单的收汇、运杂费不对）'),
            (f'AND({tr(c("am"))}<>"",{c("am_u")}=0)', '归属月份要填日期（例如 2026-3-1，算那个月）'),
            (f'AND({tr(c("cno"))}<>"",{c("did")}=0)', '注意：出口合同号在【出口明细】找不到（或者那张报关单有错）'),
            (f'AND({ct}={CT["收货款"]},{c("did")}>0,{c("dcus")}<>{c("party_i")})', '注意：出口合同号是别的客户的（这笔按先后冲）'),
            (f'AND({c("bcode")}>0,{c("bkey")}=0,{ct}={CT["付货款"]},{c("kind")}=2)', '注意：这一批没有这家的货（按到期先后冲）'),
            (f'AND({c("fmode")}=5)', '注意：运杂费分不到报关单（合同号、柜号、装柜日期、归属月份都对不上报关单）'),
            (f'AND({tr(c("batch"))}<>"",{ct}<>{CT["付货款"]})', '注意：付款批次只对付货款有用'),
            (f'AND({c("ref_k")}<>"",{c("ref1")}<>"",{c("alloc")}=0,OR({ct}={CT["收货款"]},{ct}={CT["运杂费"]}),'
             f'COUNTIF({PR("zrow")},{i})=0)', '注意：填了单号，【按合同分配】还没分'),
            (f'AND({c("kind")}=2,{c("cur_i")}=1,{ct}={CT["收货款"]})', '注意：人民币账户收美元客户的钱，按当月记账汇率折成美元冲应收'),
            (f'AND({c("kind")}=1,{c("curb")}={c("cur_i")},ABS({c("xb")}-ABS({c("net")}))>=0.005)',
             '注意：同币种转账金额不一样，差额记了汇兑损益（手续费最好另记一行）'),
            (f'AND(N({c("bal")})<-0.005,{c("atype")}<>2)', '注意：余额是负数（期初没填或者漏记了收入）'),
            (f'{c("acr")}=1', '（归属月份在前：那个月预提，付款冲预提费用）'),
            (f'{c("acr")}=2', '（归属月份在后：先记预付，到那个月转费用）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("memo"))}="",{inc}=0,{out}=0,{tr(c("party"))}="",'
                     f'{P_}="",{tr(c("xamt"))}="")'))
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('net', 'gross', 'v1', 'v2', 'v3', 'v4', 'oa', 'ob', 'a1v', 'a2v', 'amtc', 'alloc', 'rem', 'rusd', 'rspec',
                                 'frt', 'fbase', 'pay', 'xb', 'cny', 'bal')}
        fm.update({'ref_k': None, 'ref1': None, 'vno': None, 'mrate': FX, 'rate_u': FX, 'rateb': FX, 'date_u': DATE, 'am_u': DATE,
                   'load_u': DATE, 'frate': '0.000000'})
        put(ws, r, C, f, ZJ_HIDDEN, fm)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_往来', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 按合同分配
def build_fp(ws):
    C = FPc
    last = list_sheet(ws, FP_SPEC, C, FP_INPUT, FP_HIDDEN, FP1, f'{CO} · 按合同分配（一笔收汇或运费分到几张报关单）',
                      '资金台帐那一行先填个单号（例如 SH-01），这里一行一张报关单：单号、出口合同号、分到的金额（那一行的币种：收汇是美元、运费是人民币）。'
                      '收汇（收货款）：分到的就是那张报关单收到的（按到账＋手续费算），没分完的按先后冲最早没收的报关单；运杂费：分到的就是那张报关单的运杂费，'
                      '没分完的按那一行的合同号、柜号、装柜日期、归属月份再分。加起来不能比那一笔多。',
                      {'ref': 14, 'cno': 12, 'amt': 14, 'note': 24, 'date': 12, 'acct': 12, 'cat': 12, 'party': 12, 'tip': 44},
                      'C4', TAB_BLUE, note_h=52, fmts={'ref': '@', 'amt': MONEY})
    zr = lambda k, z: f'INDEX({ZR(k)},{z})'
    for r in range(R0, FP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        z = c('zrow')
        rk = key_of(c('ref'))
        did = c('did')
        good_ct = f'OR({c("ctype")}={CT["收货款"]},{c("ctype")}={CT["运杂费"]})'
        cus_ok = f'IF({c("ctype")}={CT["收货款"]},INDEX(合同客户序,MAX(1,{did}))={zr("party_i", f"MAX(1,{z})")},TRUE)'
        f = {
            'zrow': f'=IF({rk}="",0,IFERROR(MATCH({esc(rk)},{ZR("ref1")},0),0))',
            'did': '=' + contract_of(c('cno')),
            'ctype': f'=IF({z}=0,0,IF({zr("kind", z)}=2,{zr("ctype", z)},0))',
            'date_u': f'=IF({z}=0,0,{zr("date_u", z)})',
            'amt_u': f'=IF(ISNUMBER({c("amt")}),ROUND({c("amt")},2),0)',
            'ok': f'=IF(AND({z}>0,{good_ct},{did}>0,{c("amt_u")}<>0,{cus_ok}),1,0)',
            'usd': (f'=IF(AND({c("ok")}=1,{c("ctype")}={CT["收货款"]}),IF({zr("cur_i", z)}=2,{c("amt_u")},'
                    f'IF({zr("mrate", z)}>0,ROUND({c("amt_u")}/{zr("mrate", z)},2),0)),0)'),
            'cny': f'=IF(AND({c("ok")}=1,{c("ctype")}={CT["运杂费"]}),ROUND({c("amt_u")}*{zr("rate_u", z)},2),0)',
            'cus': f'=IF(AND({c("ok")}=1,{c("ctype")}={CT["收货款"]}),INDEX(合同客户序,{did}),0)',
            'date': f'=IF({z}=0,"",{zr("date_u", z)})',
            'acct': f'=IF({z}=0,"",INDEX(账户名,MAX(1,{zr("acct_i", z)}))&"")',
            'cat': f'=IF({z}=0,"",{zr("cat", z)}&"")',
            'party': f'=IF({z}=0,"",{zr("party", z)}&"")',
        }
        over = (f'ABS(SUMIFS({PR("amt_u")},{PR("zrow")},{z},{PR("ok")},1))>ABS({zr("amtc", f"MAX(1,{z})")})+0.005')
        f['tip'] = codechain([
            (f'{rk}=""', '没填单号（资金台帐那一行的单号）'),
            (f'{z}=0', '单号在【资金台帐】找不到'),
            (f'{zr("ok", z)}=0', '资金台帐那一行有错'),
            (f'{zr("kind", z)}<>2', '资金台帐那一行的类别、往来单位没选对（看那一行的提示）'),
            (f'NOT({good_ct})', '只有收货款、运杂费可以按合同分配'),
            (f'{tr(c("cno"))}=""', '没填出口合同号'),
            (f'{did}=0', '出口合同号在【出口明细】找不到（或者那张报关单有错）'),
            (f'NOT({cus_ok})', '这张报关单是别的客户的'),
            (notnum(c('amt')), '金额要填数字'),
            (f'{c("amt_u")}=0', '没填金额'),
            (over, '这个单号分的加起来比那一笔还多'),
            (f'COUNTIFS({PR("zrow")},{z},{PR("did")},{did})>1', '注意：同一个单号、同一张报关单分了几行（加起来算）'),
        ], empty_if=f'AND({tr(c("ref"))}="",{tr(c("cno"))}="",{tr(c("amt"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FP_HIDDEN, {'amt_u': MONEY, 'usd': MONEY, 'cny': MONEY, 'date': DATE_CN, 'acct': None, 'cat': None,
                                     'party': None, 'date_u': DATE})
    finish(ws, C, FP_HIDDEN, C['tip'], FP1, last)
    print_to_last(ws, [C['ref'], C['cno'], C['amt']], C['err'], last, FP1)


# ===================================================================== 工资表
def build_gz(ws):
    C = GZc
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT, GZ_HIDDEN, GZ1, f'{CO} · 工资表（照原来的每月工资表：一人一月一行）',
                      '每个月每个员工一行：月份、姓名、应勤和出勤天数、其他（加或减）、社保、个税、其他扣款。基本工资（淡绿）＝【员工】的，应发工资（淡绿）＝'
                      '基本工资÷应勤×出勤＋其他，都可以直接改；实发＝应发－社保－个税－其他扣款。每个月自动记一张计提凭证（月底：管理费用—工资／应付职工薪酬（实发）、'
                      '其他应付款—代扣社保个税（扣的））；发工资在资金台帐记「发工资」，交社保个税记「个人所得税」「代扣社保」。',
                      {'month': 11, 'name': 10, 'base': 11, 'due': 8, 'att': 8, 'other': 10, 'gross': 12, 'social': 10, 'iit': 9, 'oded': 10,
                       'net': 12, 'note': 24, 'vno': 8, 'tip': 40},
                      'C4', TAB_BLUE, note_h=64,
                      fmts={'month': MONTH_CN, 'due': QTY0, 'att': QTY0, 'other': MONEY, 'social': MONEY, 'iit': MONEY, 'oded': MONEY})
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        top = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        mi = f'N({month_in(c("month"))})'
        calc_cell(ws, r, C['base'], f'=IF({c("emp_i")}=0,"",IF(ISNUMBER(INDEX(员工基本工资,{c("emp_i")})),INDEX(员工基本工资,{c("emp_i")}),""))',
                  MONEY)
        calc_cell(ws, r, C['gross'], (f'=IF(NOT(ISNUMBER({c("base")})),"",IF(AND(ISNUMBER({c("due")}),ISNUMBER({c("att")}),N({c("due")})>0),'
                                      f'ROUND({c("base")}/{c("due")}*{c("att")}+N({c("other")}),2),ROUND({c("base")}+N({c("other")}),2)))'),
                  MONEY)
        f = {
            'ym': f'=IF({mi}>0,{ym_of(mi)},0)',
            'emp_i': '=' + idx(c('name'), '员工名'),
            'dup': f'=IF(AND({c("ym")}>0,{c("emp_i")}>0),IF(COUNTIFS({top("ym")},{c("ym")},{top("emp_i")},{c("emp_i")})>1,1,0),0)',
            'ok': (f'=IF(AND({c("ym")}>=开账年月,{c("emp_i")}>0,{c("dup")}=0,ISNUMBER({c("gross")}),NOT({notnum(c("social"))}),'
                   f'NOT({notnum(c("iit"))}),NOT({notnum(c("oded"))}),NOT({notnum(c("due"))}),NOT({notnum(c("att"))}),'
                   f'NOT({notnum(c("other"))})),1,0)'),
            'g_u': f'=IF({c("ok")}=1,ROUND(N({c("gross")}),2),0)',
            'd_u': f'=IF({c("ok")}=1,ROUND(N({c("social")})+N({c("iit")})+N({c("oded")}),2),0)',
            'n_u': f'=ROUND({c("g_u")}-{c("d_u")},2)',
            'mfirst': f'=IF({c("ok")}=1,IF(COUNTIFS({top("ym")},{c("ym")},{top("ok")},1)=1,1,0),0)',
            'v1': f'=IF({c("mfirst")}=1,ROUND(SUMIFS({GR("g_u")},{GR("ym")},{c("ym")},{GR("ok")},1),2),0)',
            'v2': f'=IF({c("mfirst")}=1,-ROUND(SUMIFS({GR("n_u")},{GR("ym")},{c("ym")},{GR("ok")},1),2),0)',
            'v3': f'=IF({c("mfirst")}=1,-ROUND({c("v1")}+{c("v2")},2),0)',
            'vn': f'=IF({c("mfirst")}=1,{zcount(["ck", "kk", "dd"], c("ym"))}+1,0)',
            'vkey': f'=IF({c("mfirst")}=1,{c("ym")}*100000+10000+{c("vn")},0)',
        }
        f['net'] = f'=IF({c("ok")}=0,"",{c("n_u")})'
        f['vno'] = f'=IF({c("mfirst")}=1,"转-"&TEXT({c("vn")},"000"),"")'
        f['tip'] = codechain([
            (f'{tr(c("month"))}=""', '没填月份'),
            (f'{c("ym")}=0', '月份要填日期（例如 2026-10-1，算 10 月）'),
            (f'{c("ym")}<开账年月', '（开账以前的月份不算）'),
            (f'{tr(c("name"))}=""', '没填姓名'),
            (f'{c("emp_i")}=0', '姓名不在【员工】（新员工先加进去）'),
            (f'{c("dup")}=1', '这个人这个月上面已经有一行（只算上面那行）'),
            (f'OR({notnum(c("social"))},{notnum(c("iit"))},{notnum(c("oded"))},{notnum(c("due"))},{notnum(c("att"))},{notnum(c("other"))})',
             '天数、金额要填数字'),
            (f'NOT(ISNUMBER({c("gross")}))', '没有应发工资（【员工】填基本工资，或者这一行直接填应发）'),
            (f'AND({c("ok")}=1,{c("n_u")}<0)', '注意：实发是负数'),
            (f'AND({c("ok")}=1,ISNUMBER({c("att")}),ISNUMBER({c("due")}),N({c("att")})>N({c("due")}))', '注意：出勤天数比应勤多'),
        ], empty_if=f'AND({tr(c("month"))}="",{tr(c("name"))}="",{tr(c("gross"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GZ_HIDDEN, {'g_u': MONEY, 'd_u': MONEY, 'n_u': MONEY, 'v1': MONEY, 'v2': MONEY, 'v3': MONEY, 'net': MONEY,
                                     'vno': None})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    print_to_last(ws, [C['month'], C['name']], C['err'], last, GZ1)
    dv(ws, '=L_员工', f'{C["name"]}{R0}:{C["name"]}{GZ1}', warn=True)


# ===================================================================== 手工凭证
def build_sg(ws):
    C = SGc
    last = list_sheet(ws, SG_SPEC, C, SG_INPUT, SG_HIDDEN, SG1, f'{CO} · 手工凭证（调账、折旧、冲退税差额…）',
                      '资金台帐、出口明细、扣款、代垫运费、工资表以外要记的账在这里记：一张凭证几行，凭证号填一样的（同一个月里同一个号就是同一张），每行一个科目、'
                      '借方或贷方。一张凭证借方合计要等于贷方合计，不平的整张不算（红字）。应收、应付、代垫运费这些分单位的科目要填往来单位；填了出口合同号的算进那张'
                      '报关单的利润（收入、成本、费用科目）。银行存款、现金、内部转账、待查不能在这里记（收付钱记资金台帐）。转字号自动按月编在自动凭证后面。',
                      {'date': 12, 'no': 10, 'memo': 26, 'subj': 22, 'party': 12, 'cno': 10, 'dr': 13, 'cr': 13, 'note': 16, 'vno': 8,
                       'tip': 40},
                      'D4', TAB_BLUE, note_h=64, fmts={'date': DATE_CN, 'dr': MONEY, 'cr': MONEY})
    for r in range(R0, SG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${SG1}'
        up = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        use = c('use')
        pty = f'INDEX(科目辅助,MAX(1,{c("s1")}))=2'
        f = {
            'date_u': date_u(c('date')),
            'ym': f'=IF({c("date_u")}=0,0,{ym_of(c("date_u"))})',
            's1': '=' + idx(c('subj'), '科目全称'),
            'use': f'=IF({c("s1")}=0,-1,IF(INDEX(科目有效,{c("s1")})=0,-1,INDEX(科目用途,{c("s1")})))',
            'aux': '=' + idx(c('party'), '单位名'),
            'did': '=' + contract_of(c('cno')),
            'v': f'=ROUND(N({c("dr")})-N({c("cr")}),2)',
            'pre': (f'=IF(AND({c("date_u")}>=开账日,{tr(c("no"))}<>"",OR({use}={USE_SYS},{use}={USE_NORMAL},'
                    f'AND(OR({use}={USE_AR},{use}={USE_AP}),{c("aux")}>0)),NOT(AND(N({c("dr")})<>0,N({c("cr")})<>0)),{c("v")}<>0,'
                    f'OR({tr(c("party"))}="",{c("aux")}>0),OR({tr(c("cno"))}="",{c("did")}>0)),1,0)'),
            'gk': f'=IF(OR({c("date_u")}=0,{tr(c("no"))}=""),"",{c("ym")}&"|"&{tr(c("no"))})',
            'bal': f'=IF({c("gk")}="",0,ROUND(SUMIFS({rr("v")},{rr("gk")},{c("gk")},{rr("pre")},1),2))',
            'ok': f'=IF(AND({c("pre")}=1,ABS({c("bal")})<0.005),1,0)',
            'gko': f'=IF({c("ok")}=1,{c("gk")},"")',
            'first': f'=IF({c("ok")}=0,0,IF(COUNTIFS({up("gko")},{c("gk")})=1,1,0))',
            'ln': f'=IF({c("ok")}=0,0,COUNTIFS({up("gko")},{c("gk")}))',
            'vn': f'=IF({c("ok")}=0,0,{zcount(["ck", "kk", "dd", "gz", "ac"], c("ym"))}+{c("k")})',
            'vkey': f'=IF({c("first")}=1,{c("ym")}*100000+10000+{c("vn")},0)',
            'lk': f'=IF({c("ok")}=0,0,({c("ym")}*100000+10000+{c("vn")})*100+{c("ln")})',
            'nl': f'=IF({c("first")}=1,COUNTIFS({rr("gko")},{c("gk")}),0)',
            'vno': f'=IF({c("ok")}=0,"","转-"&TEXT({c("vn")},"000"))',
            # profit of the declaration: the 损益 lines that name an 出口合同号 (收入 +, 成本费用 −)
            'pl': f'=IF(AND({c("ok")}=1,{c("did")}>0),IF(INDEX(科目类,MAX(1,{c("s1")}))>=4,-{c("v")},0),0)',
        }
        if r == R0:
            f['k'] = f'=IF({c("ok")}=0,0,1)'
        else:
            f['k'] = (f'=IF({c("ok")}=0,0,IF({c("first")}=1,COUNTIFS({up("ym")},{c("ym")},{up("first")},1),'
                      f'INDEX(${C["k"]}${R0}:{C["k"]}{r - 1},MATCH({c("gk")},${C["gko"]}${R0}:{C["gko"]}{r - 1},0))))')
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的不算）') + [
            (f'{tr(c("no"))}=""', '没填凭证号（同一张凭证的几行填一样的号）'),
            (f'{tr(c("subj"))}=""', '科目没选'),
            (f'{c("s1")}=0', '科目不在【科目表】'),
            (f'{use}=-1', '【科目表】这个科目那一行有错'),
            (f'{use}={USE_ACC}', '银行存款、现金、私户不能在手工凭证记（收付钱记资金台帐）'),
            (f'OR({use}={USE_TR},{use}={USE_PEND})', '内部转账、待查不能在手工凭证记'),
            (f'AND(OR({use}={USE_AR},{use}={USE_AP}),{c("aux")}=0)', '应收、应付要填往来单位'),
            (f'AND({tr(c("party"))}<>"",{c("aux")}=0)', '往来单位不在【往来单位】'),
            (f'AND({tr(c("cno"))}<>"",{c("did")}=0)', '出口合同号在【出口明细】找不到'),
            (f'AND(N({c("dr")})<>0,N({c("cr")})<>0)', '借方、贷方只填一边'),
            (f'OR({notnum(c("dr"))},{notnum(c("cr"))})', '金额要填数字'),
            (f'{c("v")}=0', '没填金额'),
            (f'AND({c("pre")}=1,ABS({c("bal")})>=0.005)', '这张凭证借贷不平（同一个凭证号的几行借方合计≠贷方合计），整张不算'),
            (f'AND({c("ok")}=1,{pty},{c("aux")}=0)', '注意：这个科目最好填往来单位（报表按单位分）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("no"))}="",{tr(c("memo"))}="",{tr(c("subj"))}="",N({c("dr")})=0,N({c("cr")})=0)')
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('v', 'bal', 'pl')}
        fm.update({'gk': None, 'gko': None, 'vno': None, 'date_u': DATE, 'lk': '0', 'vkey': '0'})
        put(ws, r, C, f, SG_HIDDEN, fm)
    finish(ws, C, SG_HIDDEN, C['tip'], SG1, last)
    print_to_last(ws, [C['date'], C['no'], C['subj']], C['err'], last, SG1)
    dv(ws, '=L_科目全', f'{C["subj"]}{R0}:{C["subj"]}{SG1}', warn=True)
    dv(ws, '=L_往来', f'{C["party"]}{R0}:{C["party"]}{SG1}', warn=True)
