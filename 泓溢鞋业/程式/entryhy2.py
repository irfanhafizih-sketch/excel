"""泓溢鞋业 entry book, part 2: 出口明细 (the export list: one row per goods line; a declaration = the rows from its 报关单号 down to
the next one; declaration-level cells are typed on its first row and the light-green formulas carry them down), 扣款登记 (客户扣我们、
我们扣供应商), 发票登记 (供应商的发票), 代垫运费 (替供应商垫的柜运费)."""
from ebasehy import *
from presetshy import SYS
from calchy import esc, tr, key_of, idx, ym_of, code_of, batch_code, batch_of_date, batch_text, batch_due
from entryhy import S, WR, CR, ZR, PR, KR, JR, DR, GR, SR


def contract_of(x):
    """出口合同号 typed in x → the row (1..) of the declaration's first row in 出口明细 (0 when blank, not there or not valid)"""
    k = key_of(x)
    return f'IF({k}="",0,IFERROR(IF(INDEX(合同有效,MATCH({esc(k)},合同首行键,0))=1,MATCH({esc(k)},合同首行键,0),0),0))'


def contract_raw(x):
    """the row of the declaration even when it has an error (to say so)"""
    k = key_of(x)
    return f'IF({k}="",0,IFERROR(MATCH({esc(k)},合同首行键,0),0))'


def zcount(srcs, ym):
    """number of 转 vouchers of the sources in srcs in month ym (sources are numbered in the order 出口、扣款、代垫、工资、计提、手工)"""
    parts = {'ck': f'COUNTIFS({CR("ym")},{ym},{CR("dp")},1,{CR("nl")},">0")', 'kk': f'COUNTIFS({KR("ym")},{ym},{KR("ok")},1)',
             'dd': f'COUNTIFS({DR("ym")},{ym},{DR("ok")},1)', 'gz': f'COUNTIFS({GR("ym")},{ym},{GR("mfirst")},1)',
             'ac': f'COUNTIFS({ZR("aym")},{ym},{ZR("acr")},">0")'}
    return '+'.join(parts[s] for s in srcs) or '0'


# ===================================================================== 出口明细
CARRY = ['cdate', 'cno', 'sdate', 'sno', 'sup', 'cus', 'post', 'rate']


def build_ck(ws):
    C = CKc
    last = list_sheet(ws, CK_SPEC, C, CK_INPUT, CK_HIDDEN, CK1, f'{CO} · 出口明细（每次收到报关单登记：一个货号一行；一张报关单＝一份出口合同，核算成本利润的单位）',
                      '一张报关单几行：装柜日期、报关单号只在第一行填（下面几行空着＝同一张报关单）。出口合同签订日期＝装柜日期往前 85 天、出口合同协议号＝'
                      '前缀＋年＋第几张（HY2601…）、供应商签订日期＝出口合同日期往后 5 天、供应商合同号＝前缀＋年月＋当月第几份（HY260101…）都是淡绿的预设，'
                      '可以直接改（天数、前缀在【基础资料】改），改了下面几行跟着变。G～N 照原来的出口清单填：订单号、货号、产品、规格、数量、单价、金额（美元）。'
                      '供应商（一家几行的，第一行填，下面跟着）、客户（空＝默认客户）、入账日期（收到报关单确认收入和应付的日子，淡绿＝装柜日期）、汇率（淡绿＝当月）。'
                      '报关报错（数量、单价跟实际出货不一样）：照报关单填 K～M，实际的填在「实际数量」「实际单价」，应收、收入按实际算（实际金额人民币＝实际金额美元×汇率）；'
                      '报关了但不是我们的货，实际数量填 0。采购单价＝跟供应商的含税单价；开票数量＝供应商发票上的数量（空着＝实际数量；供应商按报关数量开票、比实际多开的，'
                      '填开票数量，差额在【扣款登记】记一笔「多开票差额」，退回私账）；采购金额（淡绿）＝开票数量×采购单价，就是应付和发票。'
                      '付款批次：1～15 日装柜＝「上」、16 日～月底＝「下」，到期日按付款规则。不要在中间插行，在下面空行接着登。',
                      {'load': 12, 'dno': 19, 'cdate': 12, 'cno': 10, 'sdate': 12, 'sno': 11, 'ord': 26, 'item': 13, 'prod': 11,
                       'spec': 8, 'qty': 9, 'price': 8, 'amt': 11, 'note': 16, 'sup': 9, 'cus': 10, 'post': 12, 'rate': 8, 'box': 12,
                       'aqty': 10, 'aprice': 9, 'aamt': 11, 'acny': 13, 'iqty': 10, 'bprice': 10, 'bamt': 12, 'trate': 7, 'batch': 10,
                       'due': 12, 'rebate': 11,
                       'vno': 8, 'tip': 44},
                      'C4', TAB_BLUE, note_h=118, hdr_h=58,
                      fmts={'load': DATE, 'dno': '@', 'ord': '@', 'item': '@', 'qty': QTY0, 'price': PRICE, 'box': '@', 'aqty': QTY0,
                            'aprice': PRICE, 'iqty': QTY0, 'bprice': PRICE})
    top = lambda k, r: f'${C[k]}${R0}:{C[k]}{r}'
    for r in range(R0, CK1 + 1):
        i = r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        p = lambda k: f'{C[k]}{r - 1}'
        first = r == R0
        B = tr(c('dno'))
        has = (f'OR(ISNUMBER({c("qty")}),ISNUMBER({c("aqty")}),ISNUMBER({c("price")}),ISNUMBER({c("bprice")}),ISNUMBER({c("iqty")}),'
               f'{tr(c("ord"))}<>"",{tr(c("item"))}<>"",{tr(c("prod"))}<>"")')
        did = c('did')
        dl = f'{c("dline")}=1'
        # rows without goods (and not a 报关单号 row) show nothing; the carried values come from the last row with content (h_*)
        hide = f'OR({did}=0,AND({c("dline")}=0,NOT({has})))'
        h = lambda k: f'{C["h_" + k]}{r - 1}'
        # ---- light green defaults (declaration level on the first row, then carried down)
        n_decl = f'COUNTIFS({top("dline", r)},1,{top("yy", r)},{c("yy")})'
        cd0 = f'IF({c("e_load")}>0,{c("e_load")}-合同提前,"")'
        calc_cell(ws, r, C['cdate'], (f'=IF({hide},"",IF({dl},{cd0},{h("cdate")}))' if not first else f'=IF({hide},"",{cd0})'), DATE)
        cno0 = f'IF({c("e_load")}>0,前缀&TEXT(MOD(YEAR({c("e_load")}),100),"00")&TEXT({n_decl},"00"),"")'
        calc_cell(ws, r, C['cno'], (f'=IF({hide},"",IF({dl},{cno0},{h("cno")}))' if not first else f'=IF({hide},"",{cno0})'), GEN)
        sd0 = f'IF(ISNUMBER({c("cdate")}),{c("cdate")}+内销晚,"")'
        calc_cell(ws, r, C['sdate'], (f'=IF({hide},"",IF({c("gs")}=1,{sd0},{h("sdate")}))' if not first else f'=IF({hide},"",{sd0})'),
                  DATE)
        su = c('sdate_u')
        k_grp = (f'COUNTIFS({top("gs", r)},1,{top("sdate_u", r)},">="&DATE(YEAR({su}),MONTH({su}),1),'
                 f'{top("sdate_u", r)},"<"&DATE(YEAR({su}),MONTH({su})+1,1))')
        sno0 = f'IF({su}>0,前缀&TEXT(MOD(YEAR({su}),100),"00")&TEXT(MONTH({su}),"00")&TEXT({k_grp},"00"),"")'
        calc_cell(ws, r, C['sno'], (f'=IF({hide},"",IF({c("gs")}=1,{sno0},{h("sno")}))' if not first else f'=IF({hide},"",{sno0})'), GEN)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        calc_cell(ws, r, C['sup'], (f'=IF(OR({hide},{dl}),"",{h("sup")}&"")' if not first else '=""'), GEN)
        cus0 = 'IF(默认客户>0,INDEX(单位名,默认客户)&"","")'
        calc_cell(ws, r, C['cus'], (f'=IF({hide},"",IF({dl},{cus0},{h("cus")}&""))' if not first else f'=IF({hide},"",{cus0})'), GEN)
        post0 = f'IF({c("e_load")}>0,{c("e_load")},"")'
        calc_cell(ws, r, C['post'], (f'=IF({hide},"",IF({dl},{post0},{h("post")}))' if not first else f'=IF({hide},"",{post0})'), DATE)
        rate0 = f'IF({c("mrate")}>0,{c("mrate")},"")'
        calc_cell(ws, r, C['rate'], (f'=IF({hide},"",IF({dl},{rate0},{h("rate")}))' if not first else f'=IF({hide},"",{rate0})'), FX)
        aq = f'IF(ISNUMBER({c("aqty")}),{c("aqty")},N({c("qty")}))'
        ap = f'IF(ISNUMBER({c("aprice")}),{c("aprice")},N({c("price")}))'
        calc_cell(ws, r, C['aamt'], (f'=IF({did}=0,"",IF(OR(ISNUMBER({c("aqty")}),ISNUMBER({c("aprice")})),ROUND({aq}*{ap},2),'
                                     f'IF(ISNUMBER({c("amt")}),{c("amt")},"")))'), MONEY)
        iq = f'IF(ISNUMBER({c("iqty")}),{c("iqty")},{aq})'
        calc_cell(ws, r, C['bamt'], f'=IF(OR({did}=0,NOT(ISNUMBER({c("bprice")}))),"",ROUND({iq}*{c("bprice")},2))', MONEY)
        calc_cell(ws, r, C['trate'], f'=IF({hide},"",默认退税率)', RATE)
        calc_cell(ws, r, C['batch'], f'=IF(OR({hide},{c("e_load")}=0),"",{batch_text(batch_of_date(c("e_load")))})', GEN)
        # ---- hidden
        f = {
            'e_dno': (f'=IF({B}<>"",{B},{p("e_dno")}&"")' if not first else f'={B}'),
            'dline': (f'=IF(AND({B}<>"",{B}<>{p("e_dno")}&""),1,0)' if not first else f'=IF({B}<>"",1,0)'),
            'did': (f'=IF({c("e_dno")}="",0,IF({dl},{i},{p("did")}))' if not first else f'=IF({c("e_dno")}="",0,{i})'),
            'e_load': (f'=IF({did}=0,0,IF({dl},IF(ISNUMBER({c("load")}),INT({c("load")}),0),{p("e_load")}))' if not first
                       else f'=IF({did}=0,0,IF(ISNUMBER({c("load")}),INT({c("load")}),0))'),
            'yy': f'=IF(AND({dl},{c("e_load")}>0),YEAR({c("e_load")}),0)',
            'dseq': f'=IF({c("dok")}=1,COUNTIF({top("dok", r)},1),0)',
            'dkey1': f'=IF({dl},{key_of(c("cno"))},"")',
            'sup_i': '=' + idx(c('sup'), '单位名'),
            'cus_i': '=' + idx(c('cus'), '单位名'),
            'gs': (f'=IF({hide},0,IF(OR({dl},{tr(c("sup"))}<>{tr(h("sup"))}),1,0))' if not first else f'=IF({hide},0,1)'),
            'cg': (f'=IF({hide},0,IF(OR({c("gs")}=1,{tr(c("sno"))}<>{tr(h("sno"))}),1,0))' if not first else f'=IF({hide},0,1)'),
            'gn': (f'=IF({did}=0,0,IF({dl},1,{p("gn")}+{c("cg")}))' if not first else f'=IF({did}=0,0,1)'),
            'gid': f'=IF({did}=0,0,{did}*100+{c("gn")})',
            'skey1': f'=IF({c("cg")}=1,{key_of(c("sno"))},"")',
            'sdate_u': f'=IF(ISNUMBER({c("sdate")}),INT({c("sdate")}),0)',
            'post_u': f'=IF(ISNUMBER({c("post")}),INT({c("post")}),0)',
            'ym': f'=IF({c("post_u")}=0,0,{ym_of(c("post_u"))})',
            'mrate': f'=IF({c("ym")}=0,0,IFERROR(INDEX(记账汇率用,MATCH({c("ym")},汇率年月,0)),0))',
            'rate_u': f'=IF(AND(ISNUMBER({c("rate")}),N({c("rate")})>0),{c("rate")},0)',
            'e_box': f'=IF({dl},{key_of(c("box"))},"")',
            'boxid': f'=IF({c("e_box")}="",0,IFERROR(MATCH({esc(c("e_box"))},{CR("e_box")},0),0))',
            # the declaration is good: 装柜日期, a unique 出口合同号, a customer, an 入账日期 and a rate (on its first row)
            'dok': (f'=IF(AND({dl},{c("e_load")}>0,{c("dkey1")}<>"",{c("cus_i")}>0,{c("post_u")}>0,{c("rate_u")}>0),'
                    f'IF(MATCH({esc(c("dkey1"))},合同首行键,0)={i},1,0),0)'),
            'dp': f'=IF(AND({c("dok")}=1,{c("post_u")}>=开账日),1,0)',
            'ok': (f'=IF(AND({did}>0,{has},{c("sup_i")}>0,NOT({notnum(c("qty"))}),NOT({notnum(c("price"))}),NOT({notnum(c("aqty"))}),'
                   f'NOT({notnum(c("aprice"))}),NOT({notnum(c("bprice"))}),NOT({notnum(c("iqty"))}),OR(ISNUMBER({c("qty")}),ISNUMBER({c("aqty")})),'
                   f'{batch_code(c("batch"))}>0),IF(INDEX({CR("dok")},{did})=1,1,0),0)'),
            'pst': f'=IF(AND({c("ok")}=1,{c("post_u")}>=开账日),1,0)',
            'aqty_u': f'=IF({c("ok")}=1,{aq},0)',
            'iqty_u': f'=IF({c("ok")}=1,{iq},0)',
            # 多开票差额 of this line (开票数量 typed and different from the actual) and of this supplier on this declaration, against the
            # 多开票差额 rows of 扣款登记 (the amount there is what really came back; only "none at all" gets a 注意)
            'xinv': (f'=IF(AND({c("ok")}=1,ISNUMBER({c("iqty")}),ISNUMBER({c("bprice")})),'
                     f'ROUND(({c("iqty")}-{aq})*{c("bprice")},2),0)'),
            'xsum': f'=IF({c("xinv")}=0,0,ROUND(SUMIFS({CR("xinv")},{CR("did")},{did},{CR("sup_i")},{c("sup_i")}),2))',
            'xrec': (f'=IF({c("xinv")}=0,0,ROUND(SUMIFS({KR("scny_u")},{KR("did")},{did},{KR("sup_i")},{c("sup_i")},'
                     f'{KR("type_i")},{KK_XINV},{KR("ok")},1),2))'),
            'aamt_u': f'=IF({c("ok")}=1,N({c("aamt")}),0)',
            'bamt_u': f'=IF({c("ok")}=1,N({c("bamt")}),0)',
            'trate_u': f'=IF(AND({c("ok")}=1,ISNUMBER({c("trate")})),IF({c("trate")}>=1,{c("trate")}/100,{c("trate")}),0)',
            'reb_u': f'=IF({c("ok")}=1,ROUND({c("bamt_u")}/(1+增值税率)*{c("trate_u")},2),0)',
            'diff': (f'=IF({c("ok")}=0,0,IF(OR(ABS(N({c("qty")})-{aq})>=0.005,ABS(N({c("price")})-{ap})>=0.00005,'
                     f'ABS(N({c("amt")})-{c("aamt_u")})>=0.005),1,0))'),
            'bcode': f'=IF({c("ok")}=1,{batch_code(c("batch"))},0)',
            'bkey': f'=IF(OR({c("bcode")}=0,{c("sup_i")}=0,{c("pst")}=0),0,{c("sup_i")}*10000000+{c("bcode")})',
            'bfirst': f'=IF({c("bkey")}=0,0,IF(COUNTIF({top("bkey", r)},{c("bkey")})=1,1,0))',
            'bseq': f'=IF({c("bfirst")}=1,COUNTIF({top("bfirst", r)},1),0)',
            'due_u': f'=IF({c("bcode")}>0,{batch_due(c("bcode"))},0)',
            # 代垫运费收回 of this line: the 代垫运费 rows matched to the declaration (and supplier) are split by the purchase amounts
            'adv': (f'=IF({c("pst")}=0,0,ROUND({c("bamt_u")}*(SUMIFS({DR("rate")},{DR("mode")},1,{DR("did")},{did},{DR("sup_i")},{c("sup_i")})'
                    f'+SUMIFS({DR("rate")},{DR("mode")},2,{DR("did")},{did})'
                    f'+SUMIFS({DR("rate")},{DR("mode")},3,{DR("date_u")},{c("e_load")},{DR("sup_i")},{c("sup_i")})),2))'),
            # declaration totals on the first row
            'dqty': f'=IF({c("dok")}=0,0,SUMIFS({CR("aqty_u")},{CR("did")},{i},{CR("ok")},1))',
            'dusd': f'=IF({c("dok")}=0,0,ROUND(SUMIFS({CR("aamt_u")},{CR("did")},{i},{CR("ok")},1),2))',
            'dcost': f'=IF({c("dok")}=0,0,ROUND(SUMIFS({CR("bamt_u")},{CR("did")},{i},{CR("ok")},1),2))',
            'dreb': f'=IF({c("dok")}=0,0,ROUND(SUMIFS({CR("reb_u")},{CR("did")},{i},{CR("ok")},1),2))',
            'drev': f'=IF({c("dok")}=0,0,ROUND({c("dusd")}*{c("rate_u")},2))',
            'dw': f'=IF({c("dp")}=0,0,CHOOSE(分摊依据,{c("dusd")},{c("dqty")},1))',
            # 内销合同 groups: the purchase of each group sits on its first row; groups with a purchase get a rank in the declaration
            'gcost': f'=IF({c("cg")}=0,0,ROUND(SUMIFS({CR("bamt_u")},{CR("gid")},{c("gid")}),2))',
            'gnz': f'=IF(AND({c("cg")}=1,ABS({c("gcost")})>=0.005),1,0)',
            'gr': f'=IF({c("gnz")}=1,COUNTIFS({top("did", r)},{did},{top("gnz", r)},1),0)',
            'gkey': f'=IF({c("gnz")}=1,{did}*100+{c("gr")},0)',
            'cgv': f'=IF(AND({c("cg")}=1,INDEX({CR("dok")},MAX(1,{did}))=1),1,0)',
            'gseq': f'=IF({c("cgv")}=1,COUNTIF({top("cgv", r)},1),0)',
            'ngrp': f'=IF({c("dp")}=0,0,COUNTIFS({CR("did")},{i},{CR("gnz")},1))',
            # the declaration's voucher (转, 入账日期): 应收／收入, 成本, 应收出口退税／退税收入 (估算), 应付 per 内销合同 group
            'v1': f'=IF({c("dp")}=1,{c("drev")},0)',
            'v2': f'=-{c("v1")}',
            'v3': f'=IF({c("dp")}=1,{c("dcost")},0)',
            'v4': f'=IF(AND({c("dp")}=1,退税估算=1),{c("dreb")},0)',
            'v5': f'=-{c("v4")}',
            'v6': f'=IF(AND({c("gnz")}=1,INDEX({CR("dp")},MAX(1,{did}))=1),-{c("gcost")},0)',
            'nl': '=0',
            # a declaration with nothing to post (no valid line) gets no voucher number
            'vn': f'=IF(AND({c("dp")}=1,{c("nl")}>0),COUNTIFS({top("ym", r)},{c("ym")},{top("dp", r)},1,{top("nl", r)},">0"),0)',
            'vkey': f'=IF(AND({c("dp")}=1,{c("nl")}>0),{c("ym")}*100000+10000+{c("vn")},0)',
            'lno': f'=IF({c("ok")}=1,{did}*1000+COUNTIFS({top("did", r)},{did},{top("ok", r)},1),0)',
        }
        for k_ in CARRY:
            f['h_' + k_] = (f'=IF(OR({c("dline")}=1,{has}),{c(k_)},{h(k_)})' if not first else f'={c(k_)}')
        ranks = cum_rank([c('v1'), c('v2'), c('v3'), c('v4'), c('v5')])
        for k_, fr in zip(['r1', 'r2', 'r3', 'r4'], ranks[:4]):
            f[k_] = fr
        f['nl'] = f'=IF({c("dp")}=1,{ranks[4][1:]}+{c("ngrp")},0)'
        f['due'] = f'=IF(OR({c("ok")}=0,{c("due_u")}=0),"",{c("due_u")})'
        f['rebate'] = f'=IF({c("ok")}=0,"",{c("reb_u")})'
        f['acny'] = f'=IF(OR({did}=0,NOT(ISNUMBER({c("aamt")})),{c("rate_u")}=0),"",ROUND({c("aamt")}*{c("rate_u")},2))'
        f['vno'] = f'=IF({c("vn")}>0,"转-"&TEXT({c("vn")},"000"),"")'
        pk = f'INDEX(单位类型码,MAX(1,{c("sup_i")}))'
        lead = f'AND({did}=0,{has})'
        f['tip'] = codechain([
            (lead, '前面还没有报关单号（每张报关单第一行要填报关单号）'),
            (f'AND({dl},{tr(c("load"))}="")', '报关单第一行要填装柜日期'),
            (f'AND({dl},{c("e_load")}=0)', '装柜日期不对（要填真的日期，例如 2026-10-8）'),
            (f'AND({dl},{c("dkey1")}="")', '没有出口合同协议号'),
            (f'AND({dl},{c("dkey1")}<>"",IFERROR(MATCH({esc(c("dkey1"))},合同首行键,0),0)<>{i})', '出口合同号重复（跟上面的报关单一样，这张不算）'),
            (f'AND({dl},{tr(c("cus"))}="")', '没有客户（这一行填，或者【基础资料】填默认客户）'),
            (f'AND({dl},{c("cus_i")}=0)', '客户不在【往来单位】（新客户先加进去）'),
            (f'AND({dl},{c("post_u")}=0)', '入账日期不对'),
            (f'AND({dl},{c("rate_u")}=0)', '没有汇率（【月度汇率】填这个月的记账汇率，或者这一行填汇率）'),
            (f'AND({did}>0,{has},INDEX({CR("dok")},MAX(1,{did}))=0,{c("dline")}=0)', '这张报关单的第一行有错（看第一行的提示），这一行不算'),
            (f'AND({did}>0,{has},{tr(c("sup"))}="")', '没填供应商'),
            (f'AND({did}>0,{has},{c("sup_i")}=0)', '供应商不在【往来单位】（新工厂先加进去）'),
            (f'AND({did}>0,{has},OR({notnum(c("qty"))},{notnum(c("price"))},{notnum(c("aqty"))},{notnum(c("aprice"))},{notnum(c("bprice"))},'
             f'{notnum(c("iqty"))}))',
             '数量、单价要填数字'),
            (f'AND({did}>0,{has},NOT(ISNUMBER({c("qty")})),NOT(ISNUMBER({c("aqty")})))', '没填数量'),
            (f'AND({did}>0,{has},{batch_code(c("batch"))}<=0)', '付款批次要写成 2026-05上（1～15 日装柜）或 2026-05下（16 日～月底）'),
            (f'AND({c("ok")}=1,NOT(ISNUMBER({c("bprice")})),{c("aqty_u")}<>0)', '注意：没填采购单价（这一行没有应付和成本）'),
            (f'AND({c("ok")}=1,{pk}<>{PK["工厂"]})', '注意：供应商在【往来单位】的类型不是工厂'),
            (f'AND({c("ok")}=1,{c("dline")}=0,ISNUMBER({c("load")}),INT(N({c("load")}))<>{c("e_load")})',
             '注意：装柜日期只认报关单第一行的（这一行的不算）'),
            (f'AND({c("ok")}=1,{c("dline")}=0,{tr(c("box"))}<>"")', '注意：柜号只认报关单第一行的'),
            (f'AND({c("ok")}=1,{c("trate_u")}=0,{c("bamt_u")}<>0)', '注意：退税率是 0（不算退税）'),
            (f'AND({c("xinv")}<>0,ABS({c("xsum")})>=0.005,{c("xrec")}=0)',
             '注意：开票数量跟实际数量不一样，这家这张报关单多开（少开）票的差额还没在【扣款登记】记「多开票差额」'),
            (f'AND({c("ok")}=1,{c("skey1")}<>"",COUNTIF(内销合同键,{esc(c("skey1"))})>1)', '注意：供应商合同号跟别的报关单重复（发票按合同号找批次会对不上）'),
            (f'AND({c("ok")}=1,{c("bcode")}<>{batch_of_date(c("e_load"))})', '注意：付款批次改过（跟装柜日期的批次不一样）'),
            (f'AND({c("ok")}=1,{c("post_u")}<开账日)', '（开账以前入账的：不再记收入、应付，钱在往来单位的期初里）'),
            (f'AND({c("ok")}=1,{c("aqty_u")}=0)', '（实际数量 0：报关了但不是我们的货，不算应收、应付）'),
            (f'{c("diff")}=1', '（报关和实际不一样：应收、收入按实际算，看【报关差异】）'),
        ], empty_if=f'AND({did}=0,NOT({has}),{tr(c("load"))}="")')
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('aamt_u', 'bamt_u', 'reb_u', 'adv', 'dusd', 'dcost', 'dreb', 'drev', 'dw', 'gcost', 'acny', 'xinv', 'xsum',
                                 'xrec') + tuple(CK_V)}
        fm.update({'h_cdate': DATE, 'h_cno': None, 'h_sdate': DATE, 'h_sno': None, 'h_sup': None, 'h_cus': None, 'h_post': DATE,
                   'h_rate': FX})
        fm.update({'e_dno': None, 'dkey1': None, 'skey1': None, 'e_box': None, 'batch': None, 'vno': None, 'rate_u': FX, 'mrate': FX,
                   'trate_u': PCT1, 'due': DATE, 'rebate': MONEY, 'e_load': DATE, 'sdate_u': DATE, 'post_u': DATE, 'due_u': DATE,
                   'aqty_u': QTY0, 'iqty_u': QTY0, 'dqty': QTY0})
        put(ws, r, C, f, CK_HIDDEN, fm)
    finish(ws, C, CK_HIDDEN, C['tip'], CK1, last)
    print_to_last(ws, [C['dno'], C['ord'], C['item'], C['qty']], C['err'], last, CK1)
    dv(ws, '=L_工厂', f'{C["sup"]}{R0}:{C["sup"]}{CK1}', warn=True)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{CK1}', warn=True)
    # a light line between declarations
    from openpyxl.styles import Border, Side
    ws.conditional_formatting.add(f'A{R0}:{last}{CK1}', FormulaRule(formula=[f'${C["dline"]}{R0}=1'],
                                                                   border=Border(top=Side(style='medium', color='FF2F75B5'))))


# ===================================================================== 扣款登记
def build_kk(ws):
    C = KKc
    last = list_sheet(ws, KK_SPEC, C, KK_INPUT, KK_HIDDEN, KK1,
                      f'{CO} · 扣款登记（客户扣我们的；我们扣供应商的、供应商多开票退回私账的：质量扣款、退货、折扣、客户机票等费用、多开票差额）',
                      '一笔一行，填是哪张报关单的（出口合同号），客户扣的（美元）和供应商那边的（人民币）可以写在同一行。客户扣款：冲减那张报关单的应收'
                      '（类型＝客户机票等费用的记销售费用—客户费用，其他的冲减主营业务收入）；客户扣款没填合同号的按先后冲最早没收的报关单。供应商这边都冲减成本，'
                      '处理方式：抵货款（空着就是）＝扣款后开票、少付货款（冲应付，那一批少付；发票和预计退税都按扣款后的金额）；退私账、现金退回＝按原价开票、公账付全额，'
                      '供应商另外把钱退回来（记其他应收款—供应商退款，退回来的时候资金台帐记「收回供应商退款」；退税按发票不变）。供应商按报关数量多开发票、公账多付、'
                      '差额退回私账的，类型选「多开票差额」（处理方式空着＝退私账），金额填实际退回来的。供应商要是那张报关单上有的工厂，付款批次自动带。',
                      {'date': 12, 'type': 13, 'cno': 10, 'cus': 10, 'cusd': 11, 'rate': 8, 'sup': 10, 'scny': 13, 'mode': 10, 'note': 24,
                       'batch': 10, 'vno': 8, 'tip': 44},
                      'C4', TAB_BLUE, note_h=104, fmts={'date': DATE_CN, 'cusd': MONEY, 'scny': MONEY})
    for r in range(R0, KK1 + 1):
        c = lambda k: f'{C[k]}{r}'
        top = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        did = c('did')
        calc_cell(ws, r, C['cus'], f'=IF({did}>0,INDEX(单位名,INDEX(合同客户序,{did}))&"","")', GEN)
        calc_cell(ws, r, C['rate'], (f'=IF(AND(ISNUMBER({c("cusd")}),{c("date_u")}>0),IFERROR(INDEX(记账汇率用,MATCH({c("ym")},'
                                     f'汇率年月,0)),""),"")'), FX)
        in_c = f'COUNTIFS({CR("did")},{did},{CR("sup_i")},{c("sup_i")},{CR("pst")},1)>0'
        f = {
            'date_u': date_u(c('date')),
            'ym': f'=IF({c("date_u")}=0,0,{ym_of(c("date_u"))})',
            'type_i': f'={code_of(c("type"), KK_TYPES)}',
            'did': '=' + contract_of(c('cno')),
            'cus_i': '=' + idx(c('cus'), '单位名'),
            'sup_i': '=' + idx(c('sup'), '单位名'),
            'mode_i': f'=IF({tr(c("mode"))}="",IF({c("type_i")}={KK_XINV},2,1),{code_of(c("mode"), KK_MODES)})',
            'rate_u': f'=IF(AND(ISNUMBER({c("rate")}),N({c("rate")})>0),{c("rate")},0)',
            'cusd_u': f'=IF(ISNUMBER({c("cusd")}),ROUND({c("cusd")},2),0)',
            'scny_u': f'=IF(ISNUMBER({c("scny")}),ROUND({c("scny")},2),0)',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("type_i")}>0,OR({c("cusd_u")}<>0,{c("scny_u")}<>0),'
                   f'OR({c("cusd_u")}=0,AND({c("cus_i")}>0,{c("rate_u")}>0)),OR({c("scny_u")}=0,{c("sup_i")}>0),{c("mode_i")}>0,'
                   f'OR({tr(c("cno"))}="",{did}>0),NOT({notnum(c("cusd"))}),NOT({notnum(c("scny"))}),'
                   f'NOT(AND({c("type_i")}={KK_XINV},{c("cusd_u")}<>0))),1,0)'),
            's1': f'=IF({c("type_i")}={KK_FEE},{S("cusexp")},{S("rev")})',
            's3': f'=IF({c("mode_i")}=1,{S("ap")},{S("supded")})',
            'v1': f'=IF({c("ok")}=1,ROUND({c("cusd_u")}*{c("rate_u")},2),0)',
            'v2': f'=-{c("v1")}',
            'v3': f'=IF({c("ok")}=1,{c("scny_u")},0)',
            'v4': f'=-{c("v3")}',
            'bkey': (f'=IF(AND({c("ok")}=1,{c("scny_u")}<>0,{c("mode_i")}=1,{did}>0),IF({in_c},{c("sup_i")}*10000000+'
                     f'_xlfn.MAXIFS({CR("bcode")},{CR("did")},{did},{CR("sup_i")},{c("sup_i")},{CR("pst")},1),0),0)'),
            # 抵货款＝扣款后开票: the 预计退税 of the declaration goes down by the deduction ÷ (1＋增值税率) × 退税率 (the rate of this
            # supplier's lines on it, else of the whole declaration); posted (退税收入／应收出口退税) only when 退税估算
            'rr': (f'=IF(AND({c("ok")}=1,{c("mode_i")}=1,{did}>0,{c("scny_u")}<>0),ROUND({c("scny_u")}*IF({in_c},'
                   f'IFERROR(SUMIFS({CR("reb_u")},{CR("did")},{did},{CR("sup_i")},{c("sup_i")},{CR("pst")},1)'
                   f'/SUMIFS({CR("bamt_u")},{CR("did")},{did},{CR("sup_i")},{c("sup_i")},{CR("pst")},1),0),'
                   f'IFERROR(INDEX(合同退税,{did})/INDEX(合同采购,{did}),0)),2),0)'),
            'v5': f'=IF(退税估算=1,{c("rr")},0)',
            'v6': f'=-{c("v5")}',
            'vn': f'=IF({c("ok")}=1,{zcount(["ck"], c("ym"))}+COUNTIFS({top("ym")},{c("ym")},{top("ok")},1),0)',
            'vkey': f'=IF({c("ok")}=1,{c("ym")}*100000+10000+{c("vn")},0)',
        }
        ranks = cum_rank([c('v1'), c('v2'), c('v3'), c('v4'), c('v5'), c('v6')])
        f['r1'], f['r2'], f['r3'], f['r4'], f['r5'] = ranks[:5]
        f['nl'] = f'=IF({c("ok")}=1,{ranks[5][1:]},0)'
        bt = batch_text(f'MOD({c("bkey")},10000000)')
        f['batch'] = f'=IF({c("bkey")}=0,"",{bt})'
        f['vno'] = f'=IF({c("ok")}=1,"转-"&TEXT({c("vn")},"000"),"")'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的不算）') + [
            (f'{tr(c("type"))}=""', '类型没选'),
            (f'{c("type_i")}=0', '类型只选 ' + '、'.join(KK_TYPES)),
            (f'OR({notnum(c("cusd"))},{notnum(c("scny"))})', '金额要填数字'),
            (f'AND({c("cusd_u")}=0,{c("scny_u")}=0)', '没填金额（客户扣款美元、供应商扣款人民币，至少填一个）'),
            (f'AND({c("type_i")}={KK_XINV},{c("cusd_u")}<>0)', '多开票差额只填供应商这一边（人民币）'),
            (f'AND({tr(c("cno"))}<>"",{did}=0)', '出口合同号在【出口明细】找不到（或者那张报关单有错）'),
            (f'AND({c("cusd_u")}<>0,{tr(c("cus"))}="")', '客户扣款要有客户（填出口合同号就自动带）'),
            (f'AND({c("cusd_u")}<>0,{c("cus_i")}=0)', '客户不在【往来单位】'),
            (f'AND({c("cusd_u")}<>0,{c("rate_u")}=0)', '没有汇率（【月度汇率】填这个月的记账汇率）'),
            (f'AND({c("scny_u")}<>0,{tr(c("sup"))}="")', '供应商扣款要填供应商'),
            (f'AND({c("scny_u")}<>0,{c("sup_i")}=0)', '供应商不在【往来单位】'),
            (f'{c("mode_i")}=0', '处理方式只选 抵货款、退私账、现金退回（空着＝抵货款）'),
            (f'AND({c("cusd_u")}<>0,{did}>0,{c("cus_i")}<>INDEX(合同客户序,MAX(1,{did})))', '注意：客户跟那张报关单的客户不一样'),
            (f'AND({c("cusd_u")}<>0,{did}=0)', '注意：客户扣款没填出口合同号（按先后冲最早没收的报关单）'),
            (f'AND({c("scny_u")}<>0,{did}>0,NOT({in_c}))', '注意：那张报关单上没有这家供应商（扣款按先后冲他的货款）'),
            (f'AND({c("type_i")}={KK_FEE},{c("scny_u")}<>0)', '注意：客户机票等费用一般不扣供应商'),
            (f'AND({c("type_i")}={KK_XINV},{c("mode_i")}=1)', '注意：多开票差额一般是退私账（公账按发票付全额，差额退回私账）'),
            (f'AND({c("type_i")}={KK_XINV},{c("scny_u")}<>0,{did}=0)', '注意：多开票差额最好填出口合同号（算进那张报关单的成本）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("type"))}="",{tr(c("cno"))}="",N({c("cusd")})=0,N({c("scny")})=0,{tr(c("sup"))}="")')
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('cusd_u', 'scny_u', 'v1', 'v2', 'v3', 'v4', 'rr', 'v5', 'v6')}
        fm.update({'batch': None, 'vno': None, 'rate_u': FX, 'date_u': DATE})
        put(ws, r, C, f, KK_HIDDEN, fm)
    finish(ws, C, KK_HIDDEN, C['tip'], KK1, last)
    print_to_last(ws, [C['date'], C['type'], C['cno']], C['err'], last, KK1)
    dv(ws, ','.join(KK_TYPES), f'{C["type"]}{R0}:{C["type"]}{KK1}')
    dv(ws, ','.join(KK_MODES), f'{C["mode"]}{R0}:{C["mode"]}{KK1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{KK1}', warn=True)
    dv(ws, '=L_工厂', f'{C["sup"]}{R0}:{C["sup"]}{KK1}', warn=True)


# ===================================================================== 发票登记
def build_fj(ws):
    C = FJc
    last = list_sheet(ws, FJ_SPEC, C, FJ_INPUT, FJ_HIDDEN, FJ1, f'{CO} · 发票登记（供应商开来的发票：一张一行）',
                      '收到供应商的发票就登一行：收票日期、供应商、金额（价税合计）。是哪一批货的：填付款批次（例如 2026-05上），或者填内销合同号（出口明细的'
                      '「供应商合同号」，自动找到那一批）；都空着＝按批次的先后冲（最早欠票的先冲）。一张票开了几批的，拆成几行。发票跟踪、付款计划的「已收票」从这里算'
                      '（付款前要先收到发票）。',
                      {'date': 12, 'sup': 10, 'batch': 12, 'sno': 12, 'ino': 22, 'amt': 13, 'note': 24, 'to': 12, 'tip': 44},
                      'C4', TAB_BLUE, note_h=52, fmts={'date': DATE_CN, 'ino': '@', 'amt': MONEY})
    for r in range(R0, FJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        sk = key_of(c('sno'))
        nmatch = f'COUNTIFS(内销合同键,{esc(sk)},{CR("sup_i")},{c("sup_i")})'
        f = {
            'date_u': date_u(c('date')),
            'sup_i': '=' + idx(c('sup'), '单位名'),
            'bcode': f'={batch_code(c("batch"))}',
            # 内销合同号 → that supplier's batch (the number is not always unique: two declarations with the same number = ambiguous)
            'gb': (f'=IF(OR({sk}="",{c("bcode")}<>0),0,IF(COUNTIF(内销合同键,{esc(sk)})=0,-1,IF({nmatch}=0,-2,IF({nmatch}>1,-3,'
                   f'{c("sup_i")}*10000000+_xlfn.MAXIFS({CR("bcode")},内销合同键,{esc(sk)},{CR("sup_i")},{c("sup_i")})))))'),
            'amt_u': f'=IF(ISNUMBER({c("amt")}),ROUND({c("amt")},2),0)',
            'ok': (f'=IF(AND(OR({tr(c("date"))}="",{c("date_u")}>=开账日),{c("sup_i")}>0,{c("amt_u")}<>0,{c("bcode")}>=0,'
                   f'NOT({notnum(c("amt"))})),1,0)'),
        }
        bk = f'{c("sup_i")}*10000000+{c("bcode")}'
        f['bkey'] = (f'=IF({c("ok")}=0,0,IF({c("bcode")}>0,IF(COUNTIF({CR("bkey")},{bk})>0,{bk},0),IF({c("gb")}>0,{c("gb")},0)))')
        bt = batch_text(f'MOD({c("bkey")},10000000)')
        f['to'] = f'=IF({c("ok")}=0,"",IF({c("bkey")}>0,{bt},"按先后冲"))'
        # the date the invoice is listed at (供应商明细): 收票日期; without one, the end of its batch (or 开账日)
        bc = f'MOD({c("bkey")},10000000)'
        f['date_e'] = (f'=IF({c("ok")}=0,0,IF({c("date_u")}>0,{c("date_u")},IF({c("bkey")}>0,IF(MOD({bc},10)=1,'
                       f'DATE(INT({bc}/1000),MOD(INT({bc}/10),100),15),DATE(INT({bc}/1000),MOD(INT({bc}/10),100)+1,0)),开账日)))')
        f['tip'] = codechain([
            (f'AND({tr(c("date"))}<>"",{c("date_u")}=0)', '收票日期不对（要填真的日期，例如 2026-10-8）'),
            (f'AND({c("date_u")}>0,{c("date_u")}<开账日)', '（开账以前收的不算：开账时没开票的填【往来单位】期初未开票）'),
            (f'{tr(c("sup"))}=""', '没填供应商'),
            (f'{c("sup_i")}=0', '供应商不在【往来单位】'),
            (notnum(c('amt')), '金额要填数字'),
            (f'{c("amt_u")}=0', '没填金额'),
            (f'{c("bcode")}<0', '付款批次要写成 2026-05上（1～15 日装柜）或 2026-05下（16 日～月底）'),
            (f'{tr(c("date"))}=""', '注意：收票日期没填（算已经收到）'),
            (f'AND({c("bcode")}>0,{c("bkey")}=0)', '注意：这一批没有这家的货（按先后冲）'),
            (f'{c("gb")}=-1', '注意：内销合同号在【出口明细】找不到（按先后冲）'),
            (f'{c("gb")}=-2', '注意：内销合同号是别家供应商的（按先后冲）'),
            (f'{c("gb")}=-3', '注意：这个内销合同号有几张报关单都用了（按先后冲；填付款批次就对了）'),
            (f'AND({tr(c("ino"))}<>"",COUNTIFS({JR("ino")},{c("ino")},{JR("sup_i")},{c("sup_i")})>1)', '注意：发票号重复（同一家供应商）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("sup"))}="",{tr(c("batch"))}="",{tr(c("sno"))}="",{tr(c("ino"))}="",{tr(c("amt"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FJ_HIDDEN, {'amt_u': MONEY, 'to': None, 'date_u': DATE, 'date_e': DATE})
    finish(ws, C, FJ_HIDDEN, C['tip'], FJ1, last)
    print_to_last(ws, [C['date'], C['sup'], C['amt']], C['err'], last, FJ1)
    dv(ws, '=L_工厂', f'{C["sup"]}{R0}:{C["sup"]}{FJ1}', warn=True)


# ===================================================================== 代垫运费
def build_dd(ws):
    C = DDc
    last = list_sheet(ws, DD_SPEC, C, DD_INPUT, DD_HIDDEN, DD1, f'{CO} · 代垫运费（替供应商垫的柜运费，向供应商收回；一般退私账）',
                      '装柜那天替工厂垫的柜运费登一行：出货日期、供应商、方数，单价（淡绿＝【往来单位】的每方代垫运费单价，例如 75）、金额（淡绿＝方数×单价，可以改）。'
                      '每一行自动记一张转账凭证（其他应收款—代垫运费／销售费用—代垫运费收回，冲减出口运杂费），算进那张报关单的利润：填了出口合同号的算那一张，'
                      '没填的按同一天装柜、有这家供应商的报关单分。供应商退回来的钱在资金台帐记「收回代垫运费」（一般是私账收的）。',
                      {'date': 12, 'sup': 10, 'cno': 10, 'cbm': 9, 'price': 11, 'amt': 12, 'note': 26, 'vno': 8, 'tip': 44},
                      'C4', TAB_BLUE, note_h=64, fmts={'date': DATE_CN, 'cbm': QTY0})
    for r in range(R0, DD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        top = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        did = c('did')
        calc_cell(ws, r, C['price'], f'=IF({c("sup_i")}=0,"",IF(N(INDEX(单位代垫单价,{c("sup_i")}))=0,"",INDEX(单位代垫单价,{c("sup_i")})))', MONEY)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("cbm")}),ISNUMBER({c("price")})),ROUND({c("cbm")}*{c("price")},2),"")', MONEY)
        in_c = f'COUNTIFS({CR("did")},{did},{CR("sup_i")},{c("sup_i")},{CR("pst")},1)>0'
        base3 = f'SUMIFS({CR("bamt_u")},{CR("e_load")},{c("date_u")},{CR("sup_i")},{c("sup_i")},{CR("pst")},1)'
        f = {
            'date_u': date_u(c('date')),
            'ym': f'=IF({c("date_u")}=0,0,{ym_of(c("date_u"))})',
            'sup_i': '=' + idx(c('sup'), '单位名'),
            'did': '=' + contract_of(c('cno')),
            'amt_u': f'=IF(ISNUMBER({c("amt")}),ROUND({c("amt")},2),0)',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("sup_i")}>0,{c("amt_u")}<>0,OR({tr(c("cno"))}="",{did}>0),'
                   f'NOT({notnum(c("cbm"))})),1,0)'),
            'mode': (f'=IF({c("ok")}=0,0,IF({did}>0,IF(AND({in_c},SUMIFS({CR("bamt_u")},{CR("did")},{did},{CR("sup_i")},{c("sup_i")},'
                     f'{CR("pst")},1)<>0),1,IF(INDEX(合同采购,{did})<>0,2,0)),IF({base3}<>0,3,0)))'),
            'base': (f'=CHOOSE({c("mode")}+1,0,SUMIFS({CR("bamt_u")},{CR("did")},{did},{CR("sup_i")},{c("sup_i")},{CR("pst")},1),'
                     f'INDEX(合同采购,MAX(1,{did})),{base3})'),
            'rate': f'=IF(OR({c("mode")}=0,{c("base")}=0),0,{c("amt_u")}/{c("base")})',
            'v1': f'=IF({c("ok")}=1,{c("amt_u")},0)',
            'v2': f'=-{c("v1")}',
            'vn': f'=IF({c("ok")}=1,{zcount(["ck", "kk"], c("ym"))}+COUNTIFS({top("ym")},{c("ym")},{top("ok")},1),0)',
            'vkey': f'=IF({c("ok")}=1,{c("ym")}*100000+10000+{c("vn")},0)',
        }
        f['vno'] = f'=IF({c("ok")}=1,"转-"&TEXT({c("vn")},"000"),"")'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填出货日期', '（开账以前的不算：开账时没收回的填【往来单位】期初代垫运费）') + [
            (f'{tr(c("sup"))}=""', '没填供应商'),
            (f'{c("sup_i")}=0', '供应商不在【往来单位】'),
            (f'OR({notnum(c("cbm"))},{notnum(c("amt"))})', '方数、金额要填数字'),
            (f'{c("amt_u")}=0', '没有金额（填方数，【往来单位】要有每方单价；或者直接填金额）'),
            (f'AND({tr(c("cno"))}<>"",{did}=0)', '出口合同号在【出口明细】找不到（或者那张报关单有错）'),
            (f'AND({c("ok")}=1,{c("mode")}=0)', '注意：对不上报关单（这天没有这家供应商的货）：只记其他应收，报关单利润里没有'),
            (f'AND({c("ok")}=1,{c("mode")}=2)', '注意：那张报关单上没有这家供应商（按整张报关单的采购分）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("sup"))}="",{tr(c("cno"))}="",{tr(c("cbm"))}="",{tr(c("amt"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DD_HIDDEN, {'amt_u': MONEY, 'base': MONEY, 'rate': '0.000000', 'v1': MONEY, 'v2': MONEY, 'vno': None,
                                     'date_u': DATE})
    finish(ws, C, DD_HIDDEN, C['tip'], DD1, last)
    print_to_last(ws, [C['date'], C['sup'], C['amt']], C['err'], last, DD1)
    dv(ws, '=L_工厂', f'{C["sup"]}{R0}:{C["sup"]}{DD1}', warn=True)
