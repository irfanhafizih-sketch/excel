"""A101 entry book: 资金台帐 (all accounts mixed, running balance), 固定资产 (straight-line depreciation) and 销项发票 / 进项发票
(the 电子税务局 export pasted as it is)."""
from openpyxl.utils import get_column_letter as CL
from ebase101 import *
from calc101 import esc, tr, idx, pct, rate_of, num, datev, accd


# ===================================================================== 资金台帐
def build_zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      '收客户的货款填「客户」，付供应商（农户、厂家、物流）的钱填「供应商」：收支类别（淡绿）自动带收客户款、付供应商款，冲应收应付'
                      '（一次收、付好几笔的记一行就行，不用一笔对一笔）。填了对方账户＝内部转账（转出的账户记一行支出，对方账户选转进去的，不用记两行）。'
                      '别的（运费、工资、房租、税费、借款、股东投入……）从下拉选收支类别。客户退款记支出、供应商退款记收入，照样填客户、供应商。'
                      '红字的行要改：类别没选对的先算「待查」（资产负债表单独一行）。不要在中间插行，在下面空行接着填。',
                      {'date': 15, 'acct': 12, 'memo': 24, 'inc': 13, 'out': 13, 'bal': 14, 'cus': 14, 'sup': 14, 'cat': 13, 'peer': 12,
                       'note': 16, 'tip': 40},
                      'D4', TAB_BLUE, note_h=80, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['cat'], f'=IF({tr(c("peer"))}<>"","内部转账",IF({tr(c("cus"))}<>"","收客户款",IF({tr(c("sup"))}<>"","付供应商款","")))',
                  GEN)
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        ct, cls = c('ct'), c('cls')
        f = {
            'date_u': date_u(c('date')),
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'item': f'=IF({c("cat_i")}=0,0,INDEX(类别项目码,{c("cat_i")}))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0),'
                   f'OR(N({c("inc")})=0,N({c("out")})=0)),1,0)'),
            'net': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
            'cls': (f'=IF({c("ok")}=0,0,IF({c("peer_i")}>0,6,IF({ct}=1,IF({c("cus_i")}>0,1,0),IF({ct}=2,IF({c("sup_i")}>0,2,0),'
                    f'IF(OR({ct}=3,{ct}=4,{ct}=5,{ct}=7,{ct}=8),{ct},0)))))'),
            'recv': f'=IF({cls}=1,{c("net")},0)',
            'paid': f'=IF({cls}=2,-{c("net")},0)',
            'plc': f'=IF(OR({cls}=3,{cls}=4,{cls}=7),{c("item")},0)',
            'plv': f'=IF(OR({cls}=3,{cls}=4),-{c("net")},0)',
        }
        g, h, j = tr(c('cus')), tr(c('sup')), tr(c('peer'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (f'OR(AND({c("inc")}<>"",NOT(ISNUMBER({c("inc")}))),AND({c("out")}<>"",NOT(ISNUMBER({c("out")}))))', '金额要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({j}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（运费、工资、房租、税费…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({ct}=6,{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({c("peer_i")}>0,{ct}<>6)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({g}<>"",{h}<>"")', '客户、供应商只填一个'),
            (f'AND({ct}=1,{g}="")', '收客户款要填客户'),
            (f'AND({ct}=2,{h}="")', '付供应商款要填供应商'),
            (f'AND({g}<>"",{c("cus_i")}=0)', '客户不在【客户】表（应收没有冲）'),
            (f'AND({h}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表（应付没有冲）'),
            (f'AND({ct}=6,OR({g}<>"",{h}<>""))', '注意：内部转账不用填客户、供应商'),
            (f'AND({ct}>=3,{ct}<>6,OR({g}<>"",{h}<>""))', '注意：这个类别不冲应收应付（要冲的话类别选收客户款或付供应商款）'),
            (f'AND({cls}=1,{c("net")}<0)', '（退给客户的钱：应收加回去）'),
            (f'AND({cls}=2,{c("net")}>0)', '（供应商退回的钱：应付加回去）'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{c("memo")}="",{c("inc")}="",{c("out")}="",{g}="",{h}="",{j}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'recv': MONEY, 'paid': MONEY, 'plv': MONEY})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{ZJ1}', warn=True)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 固定资产
def build_gd(ws):
    C = GDc
    last = list_sheet(ws, GD_SPEC, C, GD_INPUT, GD_HIDDEN, GD1, f'{CO} · 固定资产（一项一行，按月提折旧）',
                      '仓库、车辆、烘干机、叉车、地磅等一项一行：名称、购入日期、原值。折旧按直线法：月折旧＝原值×(1－残值率)÷折旧月数，购入的下个月开始提，'
                      '提满为止（最后一个月放尾差）；折旧月数、残值率空着＝【基础资料】的默认（60 个月、5%）。开账以前买的照样登：开账前已提折旧填开账那天'
                      '已经提了多少（空着＝按月自动算），从开账那个月接着提。卖掉、报废了填处置日期：那个月起不再提，净值记营业外支出，卖的钱在资金台帐记'
                      '「处置资产收入」。买资产付的钱在资金台帐记「购置设备车辆」（没付完的算应付设备款）。折旧进管理费用。红字的行先不算。',
                      {'name': 18, 'kind': 10, 'date': 15, 'cost': 13, 'life': 9, 'salv': 8, 'pre': 14, 'dd': 15, 'note': 16, 'mdep': 11,
                       'acc': 13, 'nbv': 13, 'state': 9, 'tip': 40},
                      'B4', TAB_BLUE, note_h=80, fmts={'date': DATE_CN, 'cost': MONEY, 'salv': PCT1, 'pre': MONEY, 'dd': DATE_CN})
    for r in range(R0, GD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        S, D = c('s_u'), c('d_u')
        mopen = '(YEAR(开账日)*12+MONTH(开账日))'
        f = {
            's_u': date_u(c('date')),
            'ms': f'=IF({S}>0,YEAR({S})*12+MONTH({S}),0)',
            'n_u': f'=IF(AND(ISNUMBER({c("life")}),N({c("life")})>0),INT({c("life")}),默认月数)',
            'salv_u': f'=IF(ISNUMBER({c("salv")}),{pct(c("salv"))},默认残值率)',
            'cap': f'=ROUND(N({c("cost")})*(1-{c("salv_u")}),2)',
            'd_u': date_u(c('dd')),
            'md': f'=IF({D}>0,YEAR({D})*12+MONTH({D}),999999)',
            'ok': f'=IF(AND({c("err")}=0,{S}>0,OR({D}=0,{D}>=开账日)),1,0)',
            'mdep': f'=IF({c("ok")}=1,ROUND({c("cap")}/{c("n_u")},2),"")',
            'p0': (f'=IF(AND({c("ok")}=1,{S}<开账日),IF(ISNUMBER({c("pre")}),{c("pre")},MIN({c("cap")},N({c("mdep")})*MAX(0,'
                   f'MIN({mopen}-1,{c("md")}-1)-{c("ms")}))),0)'),
            'bm': f'=MAX({c("ms")},{mopen}-1)',
        }
        a = accd('截止', c('ok'), c('cap'), c('p0'), f'N({c("mdep")})', c('md'), c('bm'))
        f.update({
            'acc': f'=IF({c("ok")}=1,ROUND({a},2),"")',
            'nbv': f'=IF({c("ok")}=1,IF(AND({D}>0,{D}<=截止),0,ROUND(N({c("cost")})-{c("acc")},2)),"")',
            'state': (f'=IF({c("ok")}=0,"",IF(AND({D}>0,{D}<=截止),"已处置",IF({S}>截止,"还没买",IF(N({c("acc")})>={c("cap")}-0.005,'
                      f'"已提完","在用"))))'),
        })
        nm_, pre, sv = tr(c('name')), c('pre'), c('salv')
        f['tip'] = codechain([
            (f'{nm_}=""', '资产名称没填'),
        ] + datechk(c('date'), S, '没填购入日期') + [
            (f'OR(NOT(ISNUMBER({c("cost")})),N({c("cost")})<=0)', '原值要填正数'),
            (f'AND({c("life")}<>"",NOT(AND(ISNUMBER({c("life")}),N({c("life")})>0)))', '折旧月数填正数（例如 60）'),
            (f'AND({sv}<>"",NOT(AND(ISNUMBER({sv}),N({sv})>=0,{pct(sv)}<1)))', '残值率填 0%～99%'),
            (f'AND({pre}<>"",{S}>=开账日)', '开账以后买的不用填开账前已提折旧'),
            (f'AND({pre}<>"",OR(NOT(ISNUMBER({pre})),N({pre})<0))', '开账前已提折旧要填数字'),
            (f'N({pre})>{c("cap")}+0.005', '开账前已提折旧比可提总额（原值×(1－残值率)）还多'),
            (f'AND({tr(c("dd"))}<>"",{D}=0)', '处置日期不对'),
            (f'AND({D}>0,{D}<{S})', '处置日期比购入日期早'),
            (f'AND({D}>0,{D}<开账日)', '（开账以前已经处置了，不算）'),
        ], empty_if=f'AND({nm_}="",{c("date")}="",{c("cost")}="",{tr(c("dd"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GD_HIDDEN, {'s_u': DATE, 'd_u': DATE, 'salv_u': PCT1, 'cap': MONEY, 'p0': MONEY, 'mdep': MONEY, 'acc': MONEY,
                                    'nbv': MONEY})
    finish(ws, C, GD_HIDDEN, C['tip'], GD1, last)
    print_to_last(ws, [C['name']], C['err'], last, GD1)
    dv(ws, GD_KINDS, f'{C["kind"]}{R0}:{C["kind"]}{GD1}', stop=False)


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
             f'对不上的在「对应{party}」手选。作废的票不算，红字发票（负数）照算，开账以前开的不算。'
             + ('' if xx else '抵扣方式：专用发票按票上的税额，农产品收购发票（我们开给农户的，也贴在这里）和免税农产品发票按金额×扣除率，'
                              '其他不抵扣；认得不对的在「抵扣方式」手选。小规模纳税人不抵扣。'),
         C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    labels = {'pick': f'对应{party}\n（手选；空＝自动）', 'party': f'对应{party}'}
    for k, h in FP_SPEC:
        head(ws, 3, C[k], labels.get(k, h), helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C['pick']: 13, C['dkp']: 12, C['party']: 13, C['date_u']: 14, C['amt']: 12, C['tax']: 11, C['total']: 13, C['rate']: 7,
                C['dk']: 12, C['ded']: 12, C['use']: 6, C['tip']: 44})
    for r in range(R0, r1 + 1):
        inp(ws, r, C['pick'])
        if not xx:
            inp(ws, r, C['dkp'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    lst, nml = party, party + '开票名'
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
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
            'data': f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"",OR({num(v("amt"))}<>0,{num(v("tax"))}<>0,{num(v("total"))}<>0)),1,0))',
            'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
            'total': f'=IF({c("data")}=0,"",IF({c("p_total")}>0,{num(v("total"))},{num(v("amt"))}+{num(v("tax"))}))',
            'dkey': f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT(N({c("amt")}),"0.00")&"|"&TEXT(N({c("tax")}),"0.00"))',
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
        f['rate_u'] = (f'=IF({c("data")}=0,"",IF(ISNUMBER({rate_of(rt)}),{rate_of(rt)},IF(N({c("amt")})=0,"",'
                       f'ROUND(N({c("tax")})/N({c("amt")}),3))))')
        f['rate'] = f'={c("rate_u")}'
        f['first'] = f'=IF({c("use")}=0,0,IF(COUNTIFS(${C["no"]}$3:{C["no"]}{r - 1},{esc(c("no"))},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))'
        dkp = tr(c('dkp'))
        if xx:
            dk_checks = []
        else:
            auto_dk = (f'IF(ISNUMBER(FIND("专用",{c("kind")})),1,IF(OR(ISNUMBER(FIND("收购",{c("kind")})),ISNUMBER(FIND("收购",{c("goods")})),'
                       f'{rt}="免税"),2,3))')
            pick = code_of(c('dkp'), DK_TYPES)
            f['dkc'] = f'=IF({c("data")}=0,0,IF(一般纳税人=0,3,IF({pick}>0,{pick},{auto_dk})))'
            f['dk'] = f'=IF({c("data")}=0,"",CHOOSE({c("dkc")},"专票抵扣","农产品计算抵扣","不抵扣"))'
            f['ded'] = (f'=IF({c("use")}=0,"",IF({c("dkc")}=1,N({c("tax")}),IF({c("dkc")}=2,ROUND(N({c("amt")})*扣除率,2),0)))')
            dk_checks = [(f'AND({dkp}<>"",{code_of(c("dkp"), DK_TYPES)}=0)', '抵扣方式只选 专票抵扣、农产品计算抵扣、不抵扣')]
        chain = codechain([
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<开账日', '（开账以前开的票，不算：开账那天还没' + ('开的票填在【客户】期初未开票）' if xx else '来的票填在【供应商】期初未收票）')),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'AND({pk}<>"",{c("party_i")}=0)', f'手选的{party}不在【{party}】表'),
            (f'{c("party_i")}=0', f'{"购方" if xx else "销方"}名称对不上{party}：在「对应{party}」手选，或者在【{party}】表填开票名称'),
        ] + dk_checks + [
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ] + ([(f'INDEX({party}要票,MAX(1,{c("party_i")}))=0', '注意：这家在【客户】表设的是不要发票')] if xx else
             [(f'INDEX({party}要票,MAX(1,{c("party_i")}))="无票"', '注意：这家在【供应商】表设的是无票')]))[1:]
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{chain}))'
        f['err'] = err_flag(c('tip'))
        text_keys = ('no', 'other', 'status', 'kind', 'goods', 'rtxt', 'fmt', 'dkey')
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in text_keys else (RATE if k == 'rate_u' else INT))
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': USE_FMT, 'rate': RATE,
                                        'ded': MONEY}.get(k))
    tip_rules(ws, C['tip'], R0, r1)
    hide = list(FP_HIDDEN) + (['dkp', 'dk', 'ded'] if xx else [])
    for k in hide:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, f'=L_{party}', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    if not xx:
        dv(ws, ','.join(DK_TYPES), f'{C["dkp"]}{R0}:{C["dkp"]}{r1}')
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
