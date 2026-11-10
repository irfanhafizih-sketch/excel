"""A105 entry book, part 3: 资金台帐 (every account mixed, running balance) and the 销项 / 进项 invoice sheets (the 电子税务局
export pasted as it is)."""
from ebase105 import *
from calc105 import esc, tr, key_of, idx, rate_of, code_index, choose


# ===================================================================== 资金台帐
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      '收药企的服务费填「委托方」，付供应商（推广服务商、个体户、会务酒店）填「供应商」；收支类别（淡绿）自动带：填了委托方＝收委托方款、'
                      '填了供应商＝付供应商款、填了对方账户＝内部转账，别的（工资、房租、税费、会议费…）从下拉选。'
                      '合同号（淡绿）：收款填合同号或结算单号，钱就记在那个合同上（按先后冲结算），这家只有一个合同的自动带；'
                      '成本类的支出填合同号就算到那个合同，填活动编号就挂到那次推广活动（合同号自动带）。'
                      '药企退款记支出、供应商退款记收入，照样填委托方、供应商。账户之间倒钱：转出的账户记一行支出，「对方账户」选转进去的账户，不用记两行。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'acct': 12, 'memo': 30, 'inc': 13, 'out': 13, 'bal': 14, 'cus': 14, 'sup': 14, 'cat': 16, 'con': 16,
                       'act': 13, 'peer': 12, 'note': 16, 'tip': 42},
                      'D4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ct, ok, net, du = c('ct'), c('ok'), c('net'), c('date_u')
        calc_cell(ws, r, C['cat'], (f'=IF({tr(c("peer"))}<>"","内部转账",IF({tr(c("cus"))}<>"","收委托方款",'
                                    f'IF({tr(c("sup"))}<>"","付供应商款","")))'), GEN)
        calc_cell(ws, r, C['con'], (f'=IF(AND({ct}=1,{c("cus_i")}>0),IF(INDEX(委托方合同数,{c("cus_i")})=1,INDEX(委托方唯一合同,{c("cus_i")}),""),'
                                    f'IF(AND({ct}=3,{c("act_i")}>0),INDEX(活动合同号,{c("act_i")})&"",""))'), GEN)
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        ckr = c('ckr')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'atype': f'=IF({c("acct_i")}=0,0,INDEX(账户类型码,{c("acct_i")}))',
            'cus_i': '=' + idx(c('cus'), '委托方'),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'item_i': f'=IF({c("cat_i")}=0,0,INDEX(类别项目码,{c("cat_i")}))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'peer_u': f'=IF({ct}=10,{c("peer_i")},0)',
            'akey': '=' + key_of(c('act')),
            'act_i': f'={pos(c("akey"), "活动键")}',
            'key': '=' + key_of(c('con')),
            'ckr': '=' + contract_of(c('key')),
            'ck': (f'=IF({ckr}=0,0,IF(INDEX(合同有效,{ckr})=0,0,IF({ct}=1,IF(INDEX(合同委托方序,{ckr})={c("cus_i")},{ckr},0),'
                   f'IF({ct}=3,{ckr},0))))'),
            'ok': f'=IF(AND({du}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0)),1,0)',
            'net': f'=IF({ok}=1,N({c("inc")})-N({c("out")}),0)',
            'recv': f'=IF(AND({ct}=1,{c("cus_i")}>0),{net},0)',
            'paid': f'=IF(AND({ct}=2,{c("sup_i")}>0),-{net},0)',
            'pl': f'=IF(OR({ct}=3,{ct}=4,{ct}=5),-{net},0)',
            'wage': f'=IF({ct}=6,-{net},0)',
            'whp': f'=IF({ct}=7,-{net},0)',
            'taxp': f'=IF({ct}=8,-{net},0)',
            'wl': f'=IF(AND({ct}=9,{c("item_i")}>=12),{net},0)',
            'tbd': (f'=IF({ok}=0,0,IF(OR({ct}=0,AND({ct}=1,{c("cus_i")}=0),AND({ct}=2,{c("sup_i")}=0),AND({ct}=9,{c("item_i")}<12),'
                    f'AND({ct}=10,{c("peer_u")}=0)),-{net},0))'),
            'dneed': f'=IF(AND(OR({ct}=3,{ct}=4),{c("sup_i")}>0),IF(INDEX(供应商要票,MAX(1,{c("sup_i")}))=1,-{net},0),0)',
        }
        g, h, j, k_ = tr(c('cus')), tr(c('sup')), tr(c('peer')), c('key')
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (f'OR({nonnum(c("inc"))},{nonnum(c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({j}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、房租、税费、会议费…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({ct}=10,{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({c("peer_i")}>0,{ct}<>10)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}=10,OR({g}<>"",{h}<>""))', '内部转账不要填委托方、供应商'),
            (f'AND({g}<>"",{h}<>"")', '委托方、供应商只填一个'),
            (f'AND({ct}=1,{g}="")', '收委托方款要填委托方'),
            (f'AND({ct}=2,{h}="")', '付供应商款要填供应商'),
            (f'AND({g}<>"",{c("cus_i")}=0)', '委托方不在【委托方】表（应收没有冲）'),
            (f'AND({h}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表'),
            (f'AND({ct}=1,{h}<>"")', '收委托方款填了供应商：类别选错了？'),
            (f'AND({ct}=2,{g}<>"")', '付供应商款填了委托方：类别选错了？'),
            (f'AND({ct}=9,{c("item_i")}<12)', '往来类别没选报表项目（到【基础资料】收支类别选）'),
            (f'AND({c("akey")}<>"",{c("act_i")}=0)', '活动编号在【推广活动】里找不到'),
            (f'AND({ct}=1,{k_}<>"",{ckr}>0,{c("ck")}=0)', '合同号是别的委托方的（或者合同那一行有问题）：这笔钱没记在合同上'),
            (f'AND({ct}=3,{k_}<>"",{ckr}>0,{c("ck")}=0)', '合同那一行有问题（看【服务合同】的提示）'),
            (f'AND({k_}<>"",{ckr}=0,OR({ct}=1,{ct}=3))', '注意：合同号／结算单号找不到（没记在合同上）'),
            (f'AND({k_}<>"",{ct}<>1,{ct}<>3)', '注意：只有收委托方款、成本才用合同号'),
            (f'AND({c("akey")}<>"",{ct}<>3,{ct}<>4)', '注意：只有成本、费用才挂活动编号'),
            (f'AND({ct}=1,{k_}="",{c("cus_i")}>0,INDEX(委托方合同数,MAX(1,{c("cus_i")}))>1)',
             '注意：这家委托方有几个合同，合同号填一下，合同上才看得到这笔钱'),
            (f'AND({ct}=3,{k_}="")', '注意：没填合同号（算公共成本，不算到合同）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("memo"))}="",{tr(c("inc"))}="",{tr(c("out"))}="",{g}="",{h}="",'
                     f'{j}="",{tr(c("act"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'akey': None, 'key': None, 'net': MONEY, 'recv': MONEY, 'paid': MONEY, 'pl': MONEY,
                                     'wage': MONEY, 'whp': MONEY, 'taxp': MONEY, 'wl': MONEY, 'tbd': MONEY, 'dneed': MONEY})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({ok}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_u"]}${R0}:{C["peer_u"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_委托方', f'{C["cus"]}{R0}:{C["cus"]}{ZJ1}', warn=True)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 销项发票、进项发票（电子税务局导出的整张表贴进来）
def build_fp(ws, kind):
    xx = kind == '销项'
    C = XXc if xx else JXc
    spec, hidden = (XX_SPEC, XX_HIDDEN) if xx else (JX_SPEC, JX_HIDDEN)
    r1 = XX1 if xx else JX1
    party = '委托方' if xx else '供应商'
    other = 'buy' if xx else 'sell'
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'在电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表整张复制（带表头），'
             '贴到这张表 A4，下一次接着往下贴（重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算基础信息）。'
             f'右边自动认出开票日期、金额、税额、税率，按{"购方" if xx else "销方"}名称对到{party}；对不上的在「对应{party}」手选。'
             + (f'「对应合同号／结算单号」填这张票是哪个合同（或哪个月的结算）的，这家只有一个合同的自动带（淡绿，可改）：结算的已开票按先后冲。'
                if xx else '「可抵扣」（淡绿）：一般纳税人收到的专用发票默认是，抵扣的进项税冲减成本、少交增值税；小规模纳税人都不能抵扣。')
             + '作废的票不算，红字发票（负数）照算。', C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, column_index_from_string(FP_LAST) + 1):
        ws.column_dimensions[get_column_letter(cc)].width = 11
    ws.column_dimensions[get_column_letter(column_index_from_string(FP_LAST) + 1)].width = 2
    for k, h in spec:
        head(ws, 3, C[k], h, helper=k in hidden)
    ws.row_dimensions[3].height = 58
    w = {'pick': 13, 'ref': 16, 'ded': 13, 'party': 13, 'date_u': 16, 'amt': 12, 'tax': 11, 'total': 13, 'rate': 7, 'use': 6, 'dtax': 11,
         'tip': 44}
    widths(ws, {C[k]: v for k, v in w.items() if k in C})
    for r in range(R0, r1 + 1):
        inp(ws, r, C['pick'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    lst, nml = party, party + '开票名'
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        if xx:
            calc_cell(ws, r, C['ref'], f'=IF({c("party_i")}=0,"",IF(INDEX(委托方合同数,{c("party_i")})=1,INDEX(委托方唯一合同,{c("party_i")}),""))',
                      GEN)
        else:
            calc_cell(ws, r, C['ded'], f'=IF({c("data")}=0,"",IF(AND(一般纳税人=1,ISNUMBER(FIND("专用",{c("kind")}))),"是","否"))', GEN)
        f = {'is_hdr': f'=IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),1,0)'}
        for k in ('date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'kind', 'goods', 'rate'):
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            prev = str(FP_DEFAULT[k]) if r == R0 else f'{C["p_" + k]}{r - 1}'
            f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
        v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row(r)},1,{c("p_" + k)}))'
        f.update({
            'no': (f'=IF({c("is_hdr")}=1,"",IF(TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))="","",'
                   f'"#"&TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))))'),
            'other': f'=IF({c("is_hdr")}=1,"",TRIM({v(other)}&""))',
            'amt': f'=IF({c("data")}=0,"",{num(v("amt"))})',
            'tax': f'=IF({c("data")}=0,"",{num(v("tax"))})',
            'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
            'kind': f'=IF({c("is_hdr")}=1,"",TRIM({v("kind")}&""))',
            'goods': f'=IF({c("is_hdr")}=1,"",TRIM({v("goods")}&""))',
            'rtxt': f'=IF({c("is_hdr")}=1,"",TRIM({v("rate")}&""))',
            'fmt': f'=IF({c("p_goods")}>0,"明细","基础")',
            'data': (f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"",OR({num(v("amt"))}<>0,{num(v("tax"))}<>0,{num(v("total"))}<>0)),1,0))'),
            'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
            'total': f'=IF({c("data")}=0,"",IF({c("p_total")}>0,{num(v("total"))},{num(v("amt"))}+{num(v("tax"))}))',
            'dkey': (f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT(N({c("amt")}),"0.00")&"|"&TEXT(N({c("tax")}),"0.00"))'),
        })
        dup = f'COUNTIF(${C["dkey"]}$3:{C["dkey"]}{r - 1},{esc(c("dkey"))})>0'
        basic = (f'AND({c("fmt")}="明细",COUNTIFS(${C["no"]}${R0}:${C["no"]}${r1},{esc(c("no"))},${C["fmt"]}${R0}:${C["fmt"]}${r1},"基础",'
                 f'${C["data"]}${R0}:${C["data"]}${r1},1)>0)')
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        f['use'] = (f'=IF({c("data")}=0,0,IF(NOT(ISNUMBER({c("date_u")})),0,IF({c("date_u")}<开账日,0,IF({void},0,IF({dup},0,'
                    f'IF({basic},0,1))))))')
        pk = tr(c('pick'))
        contain = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH({lst},{c("other")}))*(LEN({lst})>=2)),ROW({lst})-{R0 - 1}),0)'
        f['party_i'] = (f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},{lst},0),0),IF({c("other")}="",0,'
                        f'IFERROR(MATCH({esc(c("other"))},{nml},0),IFERROR(MATCH({esc(c("other"))},{lst},0),{contain})))))')
        f['party'] = f'=IF({c("party_i")}=0,"",INDEX({lst},{c("party_i")})&"")'
        rt = c('rtxt')
        f['rate_u'] = (f'=IF({c("data")}=0,"",IF(ISNUMBER({rate_of(rt)}),{rate_of(rt)},IF(N({c("amt")})=0,"",ROUND(N({c("tax")})/N({c("amt")}),3))))')
        f['rate'] = f'={c("rate_u")}'
        f['first'] = (f'=IF({c("use")}=0,0,IF(COUNTIFS(${C["no"]}$3:{C["no"]}{r - 1},{esc(c("no"))},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))')
        pre = [
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<开账日', '（开账以前开的票，不算：开账那天还没' + ('开的票填在【委托方】期初未开票）' if xx else '来的票填在【供应商】期初未收票）')),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'AND({pk}<>"",{c("party_i")}=0)', f'手选的{party}不在【{party}】表'),
            (f'{c("party_i")}=0', f'{"购方" if xx else "销方"}名称对不上{party}：在「对应{party}」手选，或者在【{party}】表填开票名称'),
        ]
        if xx:
            k_ = c('rkey')
            f['rkey'] = '=' + key_of(c('ref'))
            f['ckr'] = '=' + contract_of(k_)
            f['ck'] = (f'=IF({c("ckr")}=0,0,IF(AND(INDEX(合同有效,{c("ckr")})=1,INDEX(合同委托方序,{c("ckr")})={c("party_i")}),{c("ckr")},0))')
            post = [
                (f'AND({k_}<>"",{c("ckr")}>0,{c("ck")}=0)', '对应合同是别的委托方的（或者合同那一行有问题）：没算进那个合同'),
                (f'AND({k_}<>"",{c("ckr")}=0)', '注意：对应合同号／结算单号找不到（只算这家的总账）'),
                (f'AND({k_}="",INDEX(委托方合同数,MAX(1,{c("party_i")}))>1)', '注意：这家有几个合同：对应合同号填一下，合同的已开票才算得到'),
            ]
        else:
            dd = tr(c('ded'))
            f['ded_u'] = f'=IF(AND({c("use")}=1,一般纳税人=1,{dd}="是"),1,0)'
            f['dtax'] = f'=IF({c("data")}=0,"",IF({c("ded_u")}=1,N({c("tax")}),0))'
            post = [
                (f'AND({dd}<>"",{dd}<>"是",{dd}<>"否")', '可抵扣填 是 或 否'),
                (f'AND({dd}="是",一般纳税人=0)', '注意：小规模纳税人的进项税不能抵扣（不算）'),
            ]
        post += [
            (f'INDEX({party}要票,MAX(1,{c("party_i")}))=0', f'注意：这家在【{party}】表设的是不要发票'),
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ]
        chain = codechain(pre + post)[1:]
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{chain}))'
        f['err'] = err_flag(c('tip'))
        text_keys = ('no', 'other', 'status', 'kind', 'goods', 'rtxt', 'fmt', 'dkey', 'rkey')
        for k, val in f.items():
            if k in hidden:
                helper(ws, r, C[k], val, None if k in text_keys else (RATE2 if k == 'rate_u' else INT))
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': USE_FMT, 'rate': RATE2,
                                        'dtax': MONEY}.get(k))
    tip_rules(ws, C['tip'], R0, r1)
    # rows with nothing pasted: the 0 of 计入 would show 「不算」 all the way down; show it in the fill colour instead
    ws.conditional_formatting.add(f'{C["use"]}{R0}:{C["use"]}{r1}',
                                  FormulaRule(formula=[f'${C["data"]}{R0}=0'], font=Font(color='FFF2F2F2')))
    for k in hidden:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, f'=L_{party}', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    if xx:
        dv(ws, '=L_合同', f'{C["ref"]}{R0}:{C["ref"]}{r1}', warn=True)
    else:
        dv(ws, '是,否', f'{C["ded"]}{R0}:{C["ded"]}{r1}')
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
