"""Entry book, part 4: 往来调整 (bad debts, allowances, expired card balances, payables written off, rebates), 月末库存, 期初余额,
销项发票 / 进项发票 (the 电子税务局 export pasted whole: headers found on any row, duplicates and void invoices left out, each invoice
matched to a 往来单位 by name and to a 版块 by 单号 or the unit's 常用版块; both can be picked by hand)."""
from ebase116 import *
from calc116 import num, datev


def _noi(no):
    """单号 → 1 礼品卡订单号, 2 超市卡批次号, 0 blank, −1 neither"""
    return (f'IF({tr(no)}="",0,IF(ISNUMBER(MATCH({skey(no)},订单键,0)),1,IF(ISNUMBER(MATCH({skey(no)},批次键,0)),2,-1)))')


# ===================================================================== 往来调整
def build_tz(ws):
    C = TZc
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT + TZ_CALC, TZ_HIDDEN, TZ1, f'{CO} {CO_LABEL} · 往来调整（不经过账户的：坏账、折让、过期卡余额、应付核销、返利）',
                      '没有钱进出、只改往来余额的记这里，金额都填正数（类型决定加还是减）：坏账核销＝客户的欠款收不回来（记营业外支出）；销售折让＝给客户少收的（冲减收入）；'
                      '超市卡过期转收入＝过期没兑换的卡余额转收入（要填批次号，往来单位空着＝那一批的客户；收入按售卡时算的只减余额）；应付核销＝欠供应商的不用付了'
                      '（记营业外收入）；采购返利＝供应商返的、少付的（冲减营业成本）。版块（淡绿）按单号、往来单位的常用版块自动带。',
                      {'date': 16, 'type': 14, 'party': 24, 'seg': 9, 'no': 16, 'amt': 13, 'note': 30, 'tip': 40},
                      'C4', TAB_GREEN, note_h=72, hdr_h=58, fmts={'date': DATE_CN, 'amt': MONEY, 'no': TEXT})
    for r in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        du, p, ti, si, bi, ok, noi = c('du'), c('p_i'), c('t_i'), c('seg_i'), c('bi'), c('ok'), c('noi')
        content = f'OR({tr(c("date"))}<>"",{tr(c("type"))}<>"",{tr(c("party"))}<>"",{tr(c("no"))}<>"",N({c("amt")})<>0)'
        useg = f'INDEX(单位版块码,MAX(1,{p}))'
        calc_cell(ws, r, C['seg'], (f'=IF(NOT({content}),"",IF({ti}=3,版块2名,IF({noi}>0,{seg_name(noi)},IF(AND({p}>0,{useg}>0),'
                                    f'{seg_name(useg)},""))))'), GEN)
        bcust = f'INDEX(批次客户序,MAX(1,{bi}))'
        bok = f'AND({bi}>0,INDEX(批次有效,MAX(1,{bi}))=1)'
        okc = (f'AND({du}>=开账日,{mon(du)}<={N_MON},{ti}>0,ISNUMBER({c("amt")}),N({c("amt")})>0,{pv(p)},OR({si}=1,{si}=2),'
               f'OR({ti}<>3,AND({bok},{bcust}={p},{si}=2)))')
        sign = 'CHOOSE(' + ti + ',' + ','.join(str(TZ_SIGN[k]) for k in range(1, len(TZ_TYPES) + 1)) + ')'
        f = {
            'du': '=' + dval(c('date')),
            'mi': f'=IF({du}>0,{mon(du)},0)',
            't_i': f'=IF({tr(c("type"))}="",0,{code_of(c("type"), TZ_TYPES)})',
            'noi': '=' + _noi(c('no')),
            'bi': '=' + key_of(c('no'), '批次键'),
            'p_i': f'=IF({tr(c("party"))}="",IF(AND({ti}=3,{bi}>0),{bcust},0),{unit_of(c("party"))})',
            'seg_i': '=' + seg_code(c('seg'), allow_pub=False),
            'ok': f'=IF({du}=0,0,IF({okc},1,0))',
            'amtu': f'=IF({ok}=1,ROUND({c("amt")},2),0)',
            'hk': f'=IF(AND({ok}=1,{ti}<>3),({p}*10+{si})*1000+{c("mi")},0)',
            'hv': f'=IF({c("hk")}>0,{sign}*{c("amtu")},0)',
            'hr': f'=IF(OR({ti}=1,{ti}=2),{c("hv")},0)',
            'xb': f'=IF(AND({ok}=1,{ti}=3),{bi},0)',
            'xv': f'=IF({c("xb")}>0,{c("amtu")},0)',
            'ak': f'=IF({ok}=1,({ti}*10+{si})*1000+{c("mi")},0)',
            'sk': f'=IF({c("hk")}>0,{du}*100000+{SK_OFF["tz"] + j},0)',
        }
        ptype = f'INDEX(单位类型码,MAX(1,{p}))'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的调整不算：直接按调整以后的余额填【期初余额】）') + [
            (f'{tr(c("type"))}=""', '没选类型'),
            (f'{ti}=0', '类型只选 ' + '、'.join(TZ_TYPES)),
            (f'OR(NOT(ISNUMBER({c("amt")})),N({c("amt")})<=0)', '金额填正数（类型决定加还是减）'),
            (f'AND({ti}=3,{tr(c("no"))}="")', '超市卡过期转收入要填批次号'),
            (f'AND({ti}=3,{bi}<0)', '批次号不在【超市卡销售】'),
            (f'AND({ti}=3,{bi}>0,NOT({bok}))', '【超市卡销售】这个批次那一行有问题'),
            (f'AND({tr(c("party"))}="",{p}=0)', '没填往来单位'),
            (f'{p}<0', '往来单位不在【往来单位】表'),
            (f'NOT({pv(p)})', '【往来单位】表这个单位那一行有问题'),
            (f'AND({ti}=3,{bcust}<>{p})', '这个批次是别的客户的'),
            (f'{si}=0', '版块没选（选两个业务版块的哪一个）'),
            (f'{si}<0', '版块只选两个业务版块的名称'),
            (f'AND({ti}=3,{si}<>2)', '超市卡过期转收入的版块要选版块二（' + SEGS[1] + '）'),
            (f'AND(OR({ti}=1,{ti}=2),{ptype}={DT["供应商"]})', '注意：坏账核销、销售折让是客户用的（这个单位是供应商）'),
            (f'AND(OR({ti}=4,{ti}=5),{ptype}={DT["客户"]})', '注意：应付核销、采购返利是供应商用的（这个单位是客户）'),
            (f'AND({c("no")}<>"",{noi}<0)', '注意：单号不是礼品卡订单号，也不是超市卡批次号'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TZ_HIDDEN, {'du': DATE, 'amtu': MONEY, 'hv': MONEY, 'hr': MONEY, 'xv': MONEY, 'hk': '0', 'ak': '0', 'sk': '0'})
    finish(ws, C, TZ_HIDDEN, C['tip'], TZ1, last)
    print_to_last(ws, [C['date'], C['amt']], C['err'], last, TZ1)
    dv(ws, ','.join(TZ_TYPES), f'{C["type"]}{R0}:{C["type"]}{TZ1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{TZ1}', warn=True)
    dv(ws, '=业务版块', f'{C["seg"]}{R0}:{C["seg"]}{TZ1}')


# ===================================================================== 月末库存
def build_ku(ws):
    C = KUc
    last = list_sheet(ws, KU_SPEC, C, KU_INPUT, KU_HIDDEN, KU1, f'{CO} {CO_LABEL} · 月末库存（盘点的月份填）',
                      '月底盘点还有没用掉（没交付、没兑换出去）的货，按版块填库存金额（按买进来的价）。有填的月份：这个月的商品成本＝上次库存＋这个月采购－这次库存；'
                      '没填的月份当买进来的都用掉了（库存跟上次一样）。礼品卡订单的采购跟着订单算，不用盘。开账那天的库存填在【期初余额】。',
                      {'mon': 14, 'seg': 10, 'amt': 15, 'note': 30, 'tip': 36}, 'A4', TAB_GREEN, note_h=58, hdr_h=58,
                      fmts={'mon': MONTH_CN, 'amt': MONEY})
    for r in range(R0, KU1 + 1):
        c = lambda k: f'{C[k]}{r}'
        mi, si, ok = c('mi'), c('seg_i'), c('ok')
        content = f'OR({tr(c("mon"))}<>"",{tr(c("seg"))}<>"",{tr(c("amt"))}<>"")'
        if r == R0:
            above = 'TRUE'
        else:
            above = (f'COUNTIFS(${C["seg_i"]}${R0}:{C["seg_i"]}{r - 1},{si},${C["mi"]}${R0}:{C["mi"]}{r - 1},{mi},'
                     f'${C["ok"]}${R0}:{C["ok"]}{r - 1},1)=0')
        okc = f'AND({mi}>=1,{mi}<={N_MON},OR({si}=1,{si}=2),ISNUMBER({c("amt")}),N({c("amt")})>=0)'
        f = {
            'mi': f'=IF(ISNUMBER({c("mon")}),{mon(c("mon"))},0)',
            'seg_i': '=' + seg_code(c('seg'), allow_pub=False),
            'ok': f'=IF({mi}=0,0,IF({okc},IF({above},1,0),0))',
            'key': f'=IF({ok}=1,{si}*1000+{mi},0)',
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({c("mon")}))', '月份没填或不是日期（那个月哪天都可以）'),
            (f'{mi}<1', '（开账以前的月份不算：开账那天的库存填【期初余额】）'),
            (f'{mi}>{N_MON}', MON_MSG),
            (f'{si}=0', '版块没选'),
            (f'{si}<0', '版块只选两个业务版块的名称'),
            (f'OR(NOT(ISNUMBER({c("amt")})),N({c("amt")})<0)', '库存金额要填数字（没有库存填 0）'),
            (f'NOT({above})', '这个版块这个月上面已经填了（只算第一行）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, KU_HIDDEN)
    finish(ws, C, KU_HIDDEN, C['tip'], KU1, last)
    dv(ws, '=业务版块', f'{C["seg"]}{R0}:{C["seg"]}{KU1}')


# ===================================================================== 期初余额
def build_qc(ws):
    C = QCc
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} {CO_LABEL} · 期初余额（开账那天）',
                      '开账那天还没结清的都填这里（金额都填正数，项目决定在哪一边）：应收账款、预收账款、应付账款、预付账款要填往来单位和版块；应付员工垫付款＝员工先付了、'
                      '还没报销给他的（填员工和版块）；其他应收款、其他应付款＝押金、借支、备用金（填往来单位或员工）；借款、实收资本、应付职工薪酬、应交代扣社保个税、'
                      '其他资产、其他负债不用填单位；库存商品按版块。资金账户的余额填【基础资料】②，开账以前卖的超市卡还没兑换的在【超市卡销售】登（填开账时已兑换）。'
                      '开账那天的未分配利润自动倒算。',
                      {'item': 16, 'party': 24, 'emp': 10, 'seg': 9, 'amt': 15, 'note': 30, 'tip': 40}, 'A4', TAB_GRAY, note_h=72, hdr_h=40,
                      fmts={'amt': MONEY})
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        it, p, e, si, ok = c('it'), c('p_i'), c('e_i'), c('seg_i'), c('ok')
        content = f'OR({tr(c("item"))}<>"",{tr(c("party"))}<>"",{tr(c("emp"))}<>"",{tr(c("amt"))}<>"")'
        h = f'AND({it}>=1,{it}<=4)'
        o = f'OR({it}={QI["其他应收款"]},{it}={QI["其他应付款"]})'
        biz = f'OR({h},{it}={QI["应付员工垫付款"]},{it}={QI["库存商品"]})'
        okc = (f'AND({it}>0,ISNUMBER({c("amt")}),N({c("amt")})<>0,OR(NOT({h}),{pv(p)}),OR({it}<>{QI["应付员工垫付款"]},{yv(e)}),'
               f'OR(NOT({o}),{pv(p)},AND({tr(c("party"))}="",{yv(e)})),OR({it}<>{QI["借款"]},{tr(c("party"))}="",{pv(p)}),'
               f'OR(NOT({biz}),{si}=1,{si}=2))')
        sign = 'CHOOSE(' + it + ',' + ','.join(str(QC_H.get(k, 0)) for k in range(1, 5)) + ')'
        f = {
            'it': f'=IF({tr(c("item"))}="",0,{code_of(c("item"), QC_ITEMS)})',
            'p_i': '=' + unit_of(c('party')),
            'e_i': '=' + emp_of(c('emp')),
            'seg_i': '=' + seg_code(c('seg')),
            'ok': f'=IF({it}=0,0,IF({okc},1,0))',
            'amtu': f'=IF({ok}=1,ROUND({c("amt")},2),0)',
            'hk': f'=IF(AND({ok}=1,{h}),({p}*10+{si})*1000,0)',
            'hv': f'=IF({c("hk")}>0,{sign}*{c("amtu")},0)',
            'hr': f'=IF(AND({c("hk")}>0,{it}<=2),{c("hv")},0)',
            'ek': f'=IF(AND({ok}=1,{it}={QI["应付员工垫付款"]}),({e}*10+{si})*1000,0)',
            'ev': f'=IF({c("ek")}>0,{c("amtu")},0)',
            'ok2': f'=IF(AND({ok}=1,{o}),IF({p}>0,{p},500+{e})*1000,0)',
            'ov': f'=IF({c("ok2")}>0,IF({it}={QI["其他应收款"]},1,-1)*{c("amtu")},0)',
        }
        f['tip'] = codechain([
            (f'{tr(c("item"))}=""', '没选项目'),
            (f'{it}=0', '项目只选下拉里的（应收账款、应付账款、应付员工垫付款、借款、实收资本…）'),
            (f'OR(NOT(ISNUMBER({c("amt")})),N({c("amt")})=0)', '没填金额'),
            (f'AND({h},{tr(c("party"))}="")', '应收应付、预收预付要填往来单位'),
            (f'AND(OR({h},{o},{it}={QI["借款"]}),{tr(c("party"))}<>"",{p}<0)', '往来单位不在【往来单位】表'),
            (f'AND(OR({h},{o},{it}={QI["借款"]}),{tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({it}={QI["应付员工垫付款"]},{tr(c("emp"))}="")', '应付员工垫付款要填员工'),
            (f'AND(OR({it}={QI["应付员工垫付款"]},AND({o},{tr(c("party"))}="")),{tr(c("emp"))}<>"",{e}<0)', '员工不在【员工】表'),
            (f'AND(OR({it}={QI["应付员工垫付款"]},AND({o},{tr(c("party"))}="")),{tr(c("emp"))}<>"",NOT({yv(e)}))', '【员工】表这个员工那一行有问题'),
            (f'AND({o},{tr(c("party"))}="",{tr(c("emp"))}="")', '其他应收应付要填往来单位或员工'),
            (f'AND({biz},{si}<>1,{si}<>2)', '这个项目要选两个业务版块的哪一个'),
            (f'AND(N({c("amt")})<0,{it}>0)', '注意：金额是负数（一般填正数，项目决定方向）'),
            (f'AND(NOT({h}),NOT({o}),{it}<>{QI["借款"]},{tr(c("party"))}<>"")', '注意：这个项目不用填往来单位（不算）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, QC_HIDDEN, {'amtu': MONEY, 'hv': MONEY, 'hr': MONEY, 'ev': MONEY, 'ov': MONEY, 'hk': '0', 'ek': '0', 'ok2': '0'})
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    dv(ws, ','.join(QC_ITEMS), f'{C["item"]}{R0}:{C["item"]}{QC1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{QC1}', warn=True)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{QC1}', warn=True)
    dv(ws, '=业务版块', f'{C["seg"]}{R0}:{C["seg"]}{QC1}')


# ===================================================================== 销项发票、进项发票（电子税务局导出的整张表贴进来）
def build_fp(ws, kind):
    xx = kind == '销项'
    C = FPc
    r1 = XX1 if xx else JX1
    other = 'buy' if xx else 'sell'
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} {CO_LABEL} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表整张复制（带表头），'
             '贴到这张表 A4，下一次接着往下贴（重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算基础信息）。'
             f'右边自动认出开票日期、金额、税额、税率，按{"购方" if xx else "销方"}名称对到往来单位（先对开票名称、再对名称、再看全称里有没有名称），对不上的在'
             '「往来单位」手选；版块按单号（订单号、批次号）或往来单位的常用版块，两个版块都有的单位在「版块」手选。作废的票不算，红字发票（负数）照算。'
             + ('超市卡开的米面粮油的票按客户、版块二对，不用对到哪一批卡。' if xx else '超市卡找的进项票按供应商、版块二对。'),
         C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    for k, h in FP_SPEC:
        head(ws, 3, C[k], h, helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 58
    widths(ws, {C['pick']: 16, C['segp']: 9, C['nop']: 16, C['party']: 22, C['seg']: 9, C['date_u']: 16, C['amt']: 12, C['tax']: 11,
                C['total']: 13, C['rate']: 7, C['use']: 6, C['tip']: 44})
    for r in range(R0, r1 + 1):
        for k in FP_INPUT:
            inp(ws, r, C[k], None, TEXT if k == 'nop' else None)
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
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
                    f'IF({basic},0,IF({mon(c("date_u"))}>{N_MON},0,1)))))))')
        pk = tr(c('pick'))
        contain = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH(单位,{c("other")}))*(LEN(单位)>=2)),ROW(单位)-{R0 - 1}),0)'
        f['party_i'] = (f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},单位,0),0),IF({c("other")}="",0,'
                        f'IFERROR(MATCH({esc(c("other"))},单位开票名,0),IFERROR(MATCH({esc(c("other"))},单位,0),{contain})))))')
        f['party'] = f'=IF({c("party_i")}=0,"",INDEX(单位,{c("party_i")})&"")'
        f['noi'] = '=' + _noi(c('nop'))
        sp = tr(c('segp'))
        f['seg_i'] = (f'=IF({c("data")}=0,0,IF({sp}<>"",{seg_code(c("segp"), allow_pub=False)},IF({c("noi")}>0,{c("noi")},'
                      f'IF({c("party_i")}>0,MAX(0,INDEX(单位版块码,{c("party_i")})),0))))')
        f['seg'] = f'=IF({c("seg_i")}>0,{seg_name(c("seg_i"))},"")'
        f['rate'] = (f'=IF({c("data")}=0,"",IF(ISNUMBER({rate_of(c("rtxt"))}),{rate_of(c("rtxt"))},IF(N({c("amt")})=0,"",'
                     f'ROUND(N({c("tax")})/N({c("amt")}),3))))')
        f['mi'] = f'=IF({c("use")}=1,{mon(c("date_u"))},0)'
        f['ik'] = f'=IF(AND({c("use")}=1,{c("party_i")}>0),({c("party_i")}*10+MAX(0,{c("seg_i")}))*1000+{c("mi")},0)'
        f['first'] = (f'=IF({c("use")}=0,0,IF(COUNTIFS(${C["no"]}$3:{C["no"]}{r - 1},{esc(c("no"))},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))')
        chain = codechain([
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<开账日', '（开账以前开的票，不算）'),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'{mon(c("date_u"))}>{N_MON}', MON_MSG),
            (f'AND({pk}<>"",{c("party_i")}=0)', '手选的往来单位不在【往来单位】表'),
            (f'{c("party_i")}=0', f'{"购方" if xx else "销方"}名称对不上往来单位：在「往来单位」手选，或者在【往来单位】填开票名称'),
            (f'AND({sp}<>"",{c("seg_i")}<0)', '版块只选两个业务版块的名称'),
            (f'AND({c("party_i")}>0,{c("seg_i")}=0)', '注意：版块没对上（两个版块都有的单位在「版块」手选）'),
            (f'{c("noi")}<0', '注意：单号不是礼品卡订单号，也不是超市卡批次号'),
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ])[1:]
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{chain}))'
        f['err'] = err_flag(c('tip'))
        text_keys = ('no', 'other', 'status', 'goods', 'rtxt', 'fmt', 'dkey')
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in text_keys else INT)
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': USE_FMT, 'rate': PCT}.get(k))
    tip_rules(ws, C['tip'], R0, r1)
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, '=L_单位', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    dv(ws, '=业务版块', f'{C["segp"]}{R0}:{C["segp"]}{r1}')
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
