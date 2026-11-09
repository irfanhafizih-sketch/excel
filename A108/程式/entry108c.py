"""A108 entry book: 资金台帐 (all accounts mixed, running balance), 往来调整 (moves between a party's 货款 / 代购 / 往来款 and
write-offs, no money moves) and 销项发票 / 进项发票 (the 电子税务局 export pasted as it is)."""
from openpyxl.utils import get_column_letter as CL
from ebase108 import *
from calc108 import esc, tr, idx, pct, rate_of, num, datev, code_of


# ===================================================================== 资金台帐
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      '对方填一个：客户、供应商、或者其他单位（老板、股东、员工、个人）。收支类别（淡绿）自动带：填了客户＝收货款、供应商＝付货款、'
                      '其他单位＝其他往来、对方账户＝内部转账，不对就从下拉改：客户付的代购款选「收代购款」、退给客户的代购余款选「退代购余款」，'
                      '借出借入、押金、员工借支选往来款的类别，工资、房租、运费、税费、银行借款、股东投入等从下拉选。一次收、付好几笔的记一行就行。'
                      '客户退货款记支出、供应商退款记收入，照样填客户、供应商。红字的行要改：类别、单位没对上的先算「待查」（资产负债表单独一行）。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 15, 'acct': 12, 'memo': 24, 'inc': 13, 'out': 13, 'bal': 14, 'cus': 14, 'sup': 14, 'oth': 11, 'cat': 13,
                       'peer': 12, 'note': 16, 'tip': 40},
                      'D4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        calc_cell(ws, r, C['cat'], (f'=IF({tr(c("peer"))}<>"","内部转账",IF({tr(c("cus"))}<>"","收货款",IF({tr(c("sup"))}<>"","付货款",'
                                    f'IF({tr(c("oth"))}<>"","其他往来",""))))'), GEN)
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        ct, cls, np_ = c('ct'), c('cls'), c('np')
        f = {
            'date_u': date_u(c('date')),
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'oth_i': '=' + idx(c('oth'), '其他单位'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'item': f'=IF({c("cat_i")}=0,0,INDEX(类别项目码,{c("cat_i")}))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0),'
                   f'OR(N({c("inc")})=0,N({c("out")})=0)),1,0)'),
            'net': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
            'cls': (f'=IF({c("ok")}=0,0,IF({c("peer_i")}>0,10,IF(AND({ct}=1,{np_}=1,{c("cus_i")}>0),1,IF(AND({ct}=2,{np_}=1,{c("sup_i")}>0),2,'
                    f'IF(AND({ct}=3,{np_}=1,{c("cus_i")}>0),3,IF(AND({ct}=4,{np_}=1,{c("pi")}>0),4,IF(AND({ct}>=5,{ct}<=9),{ct},0)))))))'),
            'recv': f'=IF({cls}=1,{c("net")},0)',
            'paid': f'=IF({cls}=2,-{c("net")},0)',
            'dgk': f'=IF({cls}=3,{c("net")},0)',
            'wl': f'=IF({cls}=4,-{c("net")},0)',
            'plc': f'=IF(OR({cls}=7,{cls}=8),{c("item")},0)',
            'plv': f'=IF(OR({cls}=7,{cls}=8),-{c("net")},0)',
            'zs': f'=IF(OR({cls}=1,{cls}=2),1,IF({cls}=3,2,IF({cls}=4,3,0)))',
            'zkey': f'=IF({c("zs")}>0,{c("date_u")}*{SKM}+{OFF_CASH}+{i},0)',
        }
        f.update(party_cols(c))
        g, h, o, j = tr(c('cus')), tr(c('sup')), tr(c('oth')), tr(c('peer'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (f'OR(AND({c("inc")}<>"",NOT(ISNUMBER({c("inc")}))),AND({c("out")}<>"",NOT(ISNUMBER({c("out")}))))', '金额要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({j}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、房租、运费、税费…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({ct}=10,{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({c("peer_i")}>0,{ct}<>10)', '填了对方账户的，收支类别要选内部转账'),
            (f'{np_}>1', '客户、供应商、其他单位只填一个'),
            (f'AND({g}<>"",{c("cus_i")}=0)', '客户不在【客户】表'),
            (f'AND({h}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表'),
            (f'AND({o}<>"",{c("oth_i")}=0)', '其他单位不在【基础资料】的其他往来单位表'),
            (f'AND({ct}=1,{g}="")', '收货款要填客户'),
            (f'AND({ct}=2,{h}="")', '付货款要填供应商'),
            (f'AND({ct}=3,{g}="")', '代购款要填客户（谁的代购款）'),
            (f'AND({ct}=4,{np_}=0)', '往来款要填对方（客户、供应商或其他单位）'),
            (f'AND({ct}=10,{np_}>0)', '注意：内部转账不用填单位'),
            (f'AND({ct}>=5,{ct}<=9,{np_}>0)', '注意：这个类别不记在单位的账上（要记的话类别选收货款、付货款、代购款或往来款）'),
            (f'AND({cls}=1,{c("net")}<0)', '（退给客户的货款：应收加回去）'),
            (f'AND({cls}=2,{c("net")}>0)', '（供应商退回的钱：应付加回去）'),
            (f'AND({cls}=3,{c("net")}<0)', '（退还客户的代购余款）'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{c("memo")}="",{c("inc")}="",{c("out")}="",{g}="",{h}="",{o}="",{j}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'recv': MONEY, 'paid': MONEY, 'dgk': MONEY, 'wl': MONEY, 'plv': MONEY,
                                    'zkey': GEN})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{ZJ1}', warn=True)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZJ1}', warn=True)
    dv(ws, '=L_其他单位', f'{C["oth"]}{R0}:{C["oth"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 往来调整
def build_wt(ws):
    C = WTc
    last = list_sheet(ws, WT_SPEC, C, WT_INPUT, WT_HIDDEN, WT1, f'{CO} · 往来调整（不动钱的转账、抵账、核销）',
                      '不经过账户、只在一个单位的几块账之间挪的，在这里登一行（单位填一个：客户、供应商或其他单位）。'
                      '代购余款抵货款（客户）：客户的代购余款拿来付他的货款——代购余款、应收货款都减少；'
                      '货款转代购款（客户）：客户多付的货款（预收）转成代购款——应收货款、代购余款都增加；'
                      '往来款抵货款：客户借给我们的钱（往来款负数）抵他欠的货款——应收减少、往来款增加，供应商欠我们的往来款（押金等）抵我们欠他的货款——'
                      '应付减少、往来款减少；坏账核销（客户）：收不回来的货款——应收减少，记营业外支出；往来款核销：收不回来的往来款——往来款减少，记营业外支出。'
                      '金额填正数（反方向的填负数）。',
                      {'date': 15, 'cus': 14, 'sup': 14, 'oth': 12, 'typ': 15, 'amt': 13, 'note': 30, 'tip': 40},
                      'B4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, WT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        tc, pt, X, ok = c('tc'), c('pt'), c('amt_u'), c('ok')
        on = f'OR({ok}=0,{tc}=0)'
        f = {
            'date_u': date_u(c('date')),
            'tc': '=' + code_of(c('typ'), WT_TYPES),
            'cus_i': '=' + idx(c('cus'), '客户'),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'oth_i': '=' + idx(c('oth'), '其他单位'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'amt_u': f'=IF({ok}=1,N({c("amt")}),0)',
            'd_ar': f'=IF(OR({on},{pt}<>1),0,CHOOSE({tc},-{X},{X},-{X},-{X},0))',
            'd_dg': f'=IF(OR({on},{pt}<>1),0,CHOOSE({tc},-{X},{X},0,0,0))',
            'd_ap': f'=IF(OR({on},{pt}<>2),0,CHOOSE({tc},0,0,-{X},0,0))',
            'd_wl': f'=IF({on},0,CHOOSE({tc},0,0,IF({pt}=1,{X},IF({pt}=2,-{X},0)),0,-{X}))',
            'd_pl': f'=IF({on},0,CHOOSE({tc},0,0,0,{X},{X}))',
            'f_ar': f'=IF(AND({ok}=1,{pt}=1,{tc}>=1,{tc}<=4),1,0)',
            'f_dg': f'=IF(AND({ok}=1,{pt}=1,OR({tc}=1,{tc}=2)),1,0)',
            'f_ap': f'=IF(AND({ok}=1,{pt}=2,{tc}=3),1,0)',
            'f_wl': f'=IF(AND({ok}=1,OR({tc}=3,{tc}=5)),1,0)',
            'wkey': f'=IF({ok}=1,{c("date_u")}*{SKM}+{OFF_ADJ}+{i},0)',
        }
        f.update(party_cols(c))
        g, h, o = tr(c('cus')), tr(c('sup')), tr(c('oth'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的数填在客户、供应商的期初）') + [
            (f'{tr(c("typ"))}=""', '调整类型没选'),
            (f'{tc}=0', '调整类型只选 代购余款抵货款、货款转代购款、往来款抵货款、坏账核销、往来款核销'),
            (f'{c("np")}=0', '没填单位（客户、供应商或其他单位填一个）'),
            (f'{c("np")}>1', '客户、供应商、其他单位只填一个'),
            (f'AND({g}<>"",{c("cus_i")}=0)', '客户不在【客户】表'),
            (f'AND({h}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表'),
            (f'AND({o}<>"",{c("oth_i")}=0)', '其他单位不在【基础资料】的其他往来单位表'),
            (f'AND(OR({tc}=1,{tc}=2,{tc}=4),{pt}<>1)', '这个调整类型只用于客户'),
            (f'AND({tc}=3,{pt}=3)', '往来款抵货款只用于客户、供应商'),
            (f'AND({c("amt")}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
            (f'N({c("amt")})=0', '没填金额'),
            (f'N({c("amt")})<0', '注意：金额是负数（反方向调整）'),
        ], empty_if=f'AND({c("date")}="",{g}="",{h}="",{o}="",{tr(c("typ"))}="",{c("amt")}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, WT_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'd_ar': MONEY, 'd_dg': MONEY, 'd_ap': MONEY, 'd_wl': MONEY,
                                    'd_pl': MONEY, 'wkey': GEN})
    finish(ws, C, WT_HIDDEN, C['tip'], WT1, last)
    print_to_last(ws, [C['date'], C['typ'], C['amt']], C['err'], last, WT1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{WT1}', warn=True)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{WT1}', warn=True)
    dv(ws, '=L_其他单位', f'{C["oth"]}{R0}:{C["oth"]}{WT1}', warn=True)
    dv(ws, ','.join(WT_TYPES), f'{C["typ"]}{R0}:{C["typ"]}{WT1}')


# ===================================================================== 销项发票、进项发票（电子税务局导出的整张表贴进来）
def build_fp(ws, kind):
    xx = kind == '销项'
    C = FPc
    r1 = XX1 if xx else JX1
    party = '客户' if xx else '供应商'
    other = 'buy' if xx else 'sell'
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表整张复制（带表头），'
             '贴到这张表 A4，下一次接着往下贴（重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算基础信息）。'
             f'右边自动认出开票日期、金额、税额、税率，按{"购方" if xx else "销方"}名称对到{party}（先对开票名称、再对简称、再看全称里有没有简称），'
             f'对不上的在「对应{party}」手选。作废的票不算，红字发票（负数）照算。'
             + ('给代购客户开的票也贴在这里（按客户算已开票）。' if xx else '代购采购收到的票也贴在这里（按供应商算已收票）。'),
         C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    labels = {'pick': f'对应{party}（手选；空＝自动）', 'party': f'对应{party}'}
    for k, h in FP_SPEC:
        head(ws, 3, C[k], labels.get(k, h), helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C['pick']: 14, C['party']: 14, C['date_u']: 14, C['amt']: 12, C['tax']: 11, C['total']: 13, C['rate']: 7, C['use']: 6,
                C['tip']: 44})
    for r in range(R0, r1 + 1):
        inp(ws, r, C['pick'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    lst, nml = party, party + '开票名'
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {'is_hdr': f'=IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),1,0)'}
        for k in ('date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'goods', 'rate'):
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            prev = str(FP_DEFAULT[k]) if r == R0 else f'{C["p_" + k]}{r - 1}'
            f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
        v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row(r)},1,{c("p_" + k)}))'
        no_t = f'TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))'
        f.update({
            'no': f'=IF({c("is_hdr")}=1,"",IF({no_t}="","","#"&{no_t}))',
            'other': f'=IF({c("is_hdr")}=1,"",TRIM({v(other)}&""))',
            'amt': f'=IF({c("data")}=0,"",{num(v("amt"))})',
            'tax': f'=IF({c("data")}=0,"",{num(v("tax"))})',
            'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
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
        ru = c('rate_u')
        rb = '7'
        for n_, rv in reversed(list(enumerate(RATES, 1))):
            rb = f'IF(ROUND({ru},2)={rv},{n_},{rb})'
        f['rb'] = f'=IF({ru}="",7,{rb})'
        f['rate'] = f'={ru}'
        f['first'] = (f'=IF({c("use")}=0,0,IF(COUNTIFS(${C["no"]}$3:{C["no"]}{r - 1},{esc(c("no"))},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))')
        no_want = (f'INDEX(客户要票,MAX(1,{c("party_i")}))=0', '注意：这家在【客户】表设的是不要发票') if xx else \
            (f'INDEX(供应商票种,MAX(1,{c("party_i")}))="无票"', '注意：这家在【供应商】表设的是无票')
        chain = codechain([
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<开账日', '（开账以前开的票，不算：开账那天还没' + ('开的票填在【客户】期初未开票）' if xx else '来的票填在【供应商】期初未收票）')),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'AND({pk}<>"",{c("party_i")}=0)', f'手选的{party}不在【{party}】表'),
            (f'{c("party_i")}=0', f'{"购方" if xx else "销方"}名称对不上{party}：在「对应{party}」手选，或者在【{party}】表填开票名称'),
            no_want,
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ])[1:]
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{chain}))'
        f['err'] = err_flag(c('tip'))
        text_keys = ('no', 'other', 'status', 'goods', 'rtxt', 'fmt', 'dkey')
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in text_keys else (RATE if k == 'rate_u' else INT))
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': USE_FMT, 'rate': RATE}.get(k))
    tip_rules(ws, C['tip'], R0, r1)
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, f'=L_{party}', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
