"""Entry book, part 2: 礼品卡订单 (customers order first; revenue on the delivery day; first-in-first-out 已收), 超市卡销售 (one batch of
cards one row: the customer owes the price, the face value waits to be redeemed), 超市卡兑换 (redemptions: a batch named, or spread over
the customer's batches in sale order), 采购登记 (both 版块; goods an employee bought first are owed to the employee, reimbursed in 资金台帐
first-in-first-out)."""
from ebase116 import *


def _no_default(du, content, prefix, col_du, r, win=400):
    """订单号／批次号 default: prefix & yymmdd & "-" & the n-th of that day (counted in the rows above, a window of `win` rows)"""
    if r == R0:
        n = '1'
    else:
        a = max(R0, r - win)
        n = f'COUNTIF(${col_du}${a}:{col_du}{r - 1},{du})+1' if a == R0 else f'COUNTIF({col_du}{a}:{col_du}{r - 1},{du})+1'
    # du > 0 only when the date is filled, so the row has content: the number depends on the date alone (not on the quantity, the
    # amount…), otherwise every edit of the row would change the key list and re-run every lookup of it in 资金台帐 and 采购登记
    return f'=IF({du}=0,"",{{pre}}&TEXT({du},"yymmdd")&"-"&TEXT({n},"00"))'.replace('{pre}', prefix)


def _dup(nk, col_nk, r, win=400):
    """the key already used in the rows above (a window of `win` rows)"""
    if r == R0:
        return 'FALSE'
    a = max(R0, r - win)
    rng_ = f'${col_nk}${a}:{col_nk}{r - 1}' if a == R0 else f'{col_nk}{a}:{col_nk}{r - 1}'
    return f'IF({nk}="",FALSE,COUNTIF({rng_},{nk})>0)'


# ===================================================================== 礼品卡订单
def build_lp(ws):
    C = LPc
    last = list_sheet(ws, LP_SPEC, C, LP_INPUT + LP_CALC, LP_HIDDEN, LP1, f'{CO} {CO_LABEL} · 礼品卡订单（客户先下单，一单一行）',
                      '客户下单就记一行：订单日期、客户、商品、数量、单价（金额淡绿＝数量×单价，可以直接填金额）。订单号（淡绿）＝前缀＋年月日＋当天第几单，自己的单号直接改；'
                      '【采购登记】的「对应订单号」填这个号，采购成本就跟着这一单。交付给客户那天填交付日期：那天算收入、记客户应收，跟着这一单的采购那个月算成本；'
                      '没交付的订单收的钱是预收，采购挂在「未交付订单的采购」。已收（按先后分）＝这个客户收的钱（资金台帐版块一的收款，减坏账、折让的调整，先冲期初）'
                      '按订单的先后分到每一单。要票（淡绿＝客户默认的）＝要开发票的，报表本按客户比已开票。退货、少收的钱在【往来调整】记销售折让。',
                      {'date': 16, 'cust': 24, 'no': 16, 'item': 24, 'spec': 10, 'qty': 8, 'price': 11, 'amt': 13, 'deliv': 16, 'inv': 7,
                       'sales': 9, 'note': 18, 'paid': 13, 'unpaid': 12, 'stat': 16, 'tip': 40},
                      'D4', TAB_GREEN, note_h=86, hdr_h=58,
                      fmts={'date': DATE_CN, 'qty': GEN, 'price': MONEY, 'amt': MONEY, 'deliv': DATE_CN, 'no': TEXT})
    for r in range(R0, LP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        du, dd, cu, ok = c('du'), c('dd'), c('cu'), c('ok')
        content0 = (f'OR({tr(c("date"))}<>"",{tr(c("cust"))}<>"",{tr(c("item"))}<>"",N({c("qty")})<>0,N({c("price")})<>0,'
                    f'{tr(c("deliv"))}<>"")')
        content = f'OR({content0},N({c("amt")})<>0)'
        calc_cell(ws, r, C['no'], _no_default(du, content0, '订单前缀', C['du'], r), TEXT)
        calc_cell(ws, r, C['amt'], (f'=IF(NOT({content0}),"",IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),'
                                    f'ROUND({c("qty")}*{c("price")},2),""))'), MONEY)
        calc_cell(ws, r, C['inv'], f'=IF(OR(NOT({content0}),{cu}<=0),"",IF(INDEX(单位要票,MAX(1,{cu}))=1,"是","否"))', GEN)
        amt = c('amt')
        dup = _dup(c('nkey'), C['nkey'], r)
        okc = (f'AND({du}>0,{mon(du)}<={N_MON},{pv(cu)},ISNUMBER({amt}),N({amt})>0,{numok(c("qty"), c("price"))},{c("nkey")}<>"",'
               f'NOT({dup}),OR({tr(c("deliv"))}="",{dd}>0),OR({dd}=0,{mon(dd)}<={N_MON}),'
               f'OR({tr(c("inv"))}="",{code_of(c("inv"), YESNO)}>0))')
        ck = c('ck')
        f = {
            'du': '=' + dval(c('date')),
            'dd': '=' + dval(c('deliv')),
            'cu': '=' + unit_of(c('cust')),
            'nkey': f'=IF({tr(c("no"))}="","",{skey(c("no"))})',
            'first': f'=IF({dup},0,1)',
            'mi': f'=IF({du}>0,{mon(du)},0)',
            'dmi': f'=IF({dd}>0,{mon(dd)},{FAR})',
            'ok': f'=IF({du}=0,0,IF({okc},1,0))',
            'amtu': f'=IF({ok}=1,ROUND({amt},2),0)',
            'invu': f'=IF(AND({ok}=1,{tr(c("inv"))}="是"),1,0)',
            'ck': f'=IF(AND({ok}=1,OR({dd}=0,{dd}>=开账日)),{cu},0)',
            'hk': f'=IF(AND({ok}=1,{c("dmi")}>=1,{c("dmi")}<={N_MON}),({cu}*10+1)*1000+{c("dmi")},0)',
            'hv': f'=IF({c("hk")}>0,{c("amtu")},0)',
            'ik': f'=IF(AND({c("invu")}=1,{c("mi")}>=1),({cu}*10+1)*1000+{c("mi")},0)',
            'iv': f'=IF({c("ik")}>0,{c("amtu")},0)',
            'sk': f'=IF({c("hk")}>0,{dd}*100000+{SK_OFF["lp"] + j},0)',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{ok}',
        }
        ivk = c('ivk')
        f['ivk'] = f'=IF({c("ik")}>0,{cu},0)'
        f['ivp'] = f'=IF({ivk}=0,0,{prev_row([C["ivk"]], ivk, r)})'
        f['ivc'] = f'=IF({ivk}=0,0,{at_row(C["ivc"], c("ivp"), r)}+{c("iv")})'
        f['prow'] = f'=IF({ck}=0,0,{prev_row([C["ck"]], ck, r)})'
        f['cum'] = f'=IF({ck}=0,0,{at_row(C["cum"], c("prow"), r)}+{c("amtu")})'
        f['paid'] = f'=IF({ck}=0,"",MIN({c("amtu")},MAX(0,INDEX(单位礼品可冲,{ck})-({c("cum")}-{c("amtu")}))))'
        f['unpaid'] = f'=IF({ck}=0,"",ROUND({c("amtu")}-{c("paid")},2))'
        f['stat'] = (f'=IF({ok}=0,"",IF({ck}=0,"开账前交付",IF({dd}=0,IF({c("unpaid")}<=0.005,"已收款·待交付",IF({c("paid")}>0,"收了部分·待交付",'
                     f'"待交付")),IF({c("unpaid")}<=0.005,"已结清",IF({c("paid")}>0,"部分收款","未收款")))))')
        f['tip'] = codechain(datechk(c('date'), du, '没填订单日期') + [
            (f'{tr(c("cust"))}=""', '没填客户'),
            (f'{cu}<0', '客户不在【往来单位】表'),
            (f'NOT({pv(cu)})', '【往来单位】表这个客户那一行有问题'),
            (f'OR(NOT(ISNUMBER({amt})),N({amt})=0)', '没填金额（填数量、单价，或者直接填金额）'),
            (f'N({amt})<0', '金额要大于 0（退货、少收的记【往来调整】销售折让）'),
            (f'NOT({numok(c("qty"), c("price"))})', '数量、单价要填数字'),
            (f'{c("nkey")}=""', '没有订单号'),
            (dup, '订单号跟上面的重复（只认上面那个）'),
            (f'AND({tr(c("deliv"))}<>"",{dd}=0)', '交付日期要填日期'),
            (f'AND({dd}>0,{mon(dd)}>{N_MON})', MON_MSG),
            (f'AND({tr(c("inv"))}<>"",{code_of(c("inv"), YESNO)}=0)', '要票只选 是、否'),
            (f'AND({dd}>0,{dd}<{du})', '注意：交付日期早于订单日期'),
            (f'AND({cu}>0,INDEX(单位类型码,MAX(1,{cu}))={DT["供应商"]})', '注意：这个单位在【往来单位】是供应商'),
            (f'AND({dd}>0,{dd}<开账日)', '（开账以前交付的订单不算收入：开账那天还欠的钱填【期初余额】）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, LP_HIDDEN, {'paid': MONEY, 'unpaid': MONEY, 'du': DATE, 'dd': DATE, 'nkey': GEN, 'amtu': MONEY, 'cum': MONEY,
                                     'hv': MONEY, 'iv': MONEY, 'ivc': MONEY, 'hk': '0', 'ik': '0', 'sk': '0'})
    finish(ws, C, LP_HIDDEN, C['tip'], LP1, last)
    print_to_last(ws, [C['date'], C['cust']], C['err'], last, LP1)
    dv(ws, '=L_单位', f'{C["cust"]}{R0}:{C["cust"]}{LP1}', warn=True)
    dv(ws, ','.join(YESNO), f'{C["inv"]}{R0}:{C["inv"]}{LP1}')
    dv(ws, '=L_员工', f'{C["sales"]}{R0}:{C["sales"]}{LP1}', warn=True)


# ===================================================================== 超市卡销售
def build_sk(ws):
    C = SKc
    last = list_sheet(ws, SK_SPEC, C, SK_INPUT + SK_CALC, SK_HIDDEN, SK1, f'{CO} {CO_LABEL} · 超市卡销售（一个客户买一批卡一行）',
                      '公司客户买一批超市卡记一行：售卡日期、客户、面值、张数（面值合计淡绿＝面值×张数），售价合计（淡绿＝面值合计，打折卖的填实际售价）＝应收客户的。批次号'
                      '（淡绿）＝前缀＋年月日＋当天第几批；有效期至（淡绿）＝售卡日期＋【基础资料】的有效期月数。已兑换＝【超市卡兑换】填了这个批次号的，加上没填批次号的按售卡'
                      '先后分到这个客户的批次（先卖的先兑完）；未兑换余额＝面值合计－已兑换－过期转收入（过期的在【往来调整】记「超市卡过期转收入」）。已收（按先后分）＝这个客户'
                      '收的钱（资金台帐版块二的收款）按批次的先后分。开账以前卖的、还没兑换完的批次也登在这里，填「开账时已兑换」（只算余额，欠款填【期初余额】）。'
                      '状态按记到最后的日期看过期。',
                      {'date': 16, 'cust': 24, 'no': 16, 'face': 9, 'n': 8, 'facet': 13, 'price': 13, 'exp': 16, 'inv': 7, 'invamt': 13,
                       'pre': 12, 'note': 16, 'red': 13, 'xexp': 11, 'bal': 13, 'rate': 8, 'stat': 16, 'paid': 13, 'unpaid': 12, 'tip': 40},
                      'D4', TAB_GREEN, note_h=86, hdr_h=58,
                      fmts={'date': DATE_CN, 'face': MONEY, 'n': GEN, 'facet': MONEY, 'price': MONEY, 'exp': DATE_CN, 'invamt': MONEY,
                            'pre': MONEY, 'no': TEXT})
    for r in range(R0, SK1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        du, cu, ok = c('du'), c('cu'), c('ok')
        content0 = f'OR({tr(c("date"))}<>"",{tr(c("cust"))}<>"",N({c("face")})<>0,N({c("n")})<>0,N({c("pre")})<>0)'
        content = f'OR({content0},N({c("facet")})<>0)'
        calc_cell(ws, r, C['no'], _no_default(du, content0, '批次前缀', C['du'], r), TEXT)
        calc_cell(ws, r, C['facet'], (f'=IF(NOT({content0}),"",IF(AND(ISNUMBER({c("face")}),ISNUMBER({c("n")})),'
                                      f'ROUND({c("face")}*{c("n")},2),""))'), MONEY)
        calc_cell(ws, r, C['price'], f'=IF(NOT({content0}),"",IF(ISNUMBER({c("facet")}),{c("facet")},""))', MONEY)
        calc_cell(ws, r, C['exp'], f'=IF({du}=0,"",DATE(YEAR({du}),MONTH({du})+卡有效月数,DAY({du}))-1)', DATE_CN)
        calc_cell(ws, r, C['inv'], f'=IF(NOT({content0}),"","是")', GEN)
        calc_cell(ws, r, C['invamt'], f'=IF({tr(c("inv"))}="是",IF(ISNUMBER({c("price")}),{c("price")},""),"")', MONEY)
        dup = _dup(c('nkey'), C['nkey'], r, win=N_SK)
        okc = (f'AND({du}>0,{mon(du)}<={N_MON},{pv(cu)},ISNUMBER({c("facet")}),N({c("facet")})>0,ISNUMBER({c("price")}),N({c("price")})>=0,'
               f'{numok(c("face"), c("n"), c("pre"), c("invamt"))},{c("nkey")}<>"",NOT({dup}),OR({tr(c("exp"))}="",ISNUMBER({c("exp")})),'
               f'OR({tr(c("inv"))}="",{code_of(c("inv"), YESNO)}>0),N({c("pre")})<=N({c("facet")})+0.005)')
        ck, rk = c('ck'), c('rk')
        f = {
            'du': '=' + dval(c('date')),
            'cu': '=' + unit_of(c('cust')),
            'nkey': f'=IF({tr(c("no"))}="","",{skey(c("no"))})',
            'first': f'=IF({dup},0,1)',
            'mi': f'=IF({du}>0,{mon(du)},0)',
            'expu': '=' + dval(c('exp')),
            'ok': f'=IF({du}=0,0,IF({okc},1,0))',
            'fu': f'=IF({ok}=1,ROUND({c("facet")},2),0)',
            'pu': f'=IF({ok}=1,ROUND({c("price")},2),0)',
            'preu': f'=IF(AND({ok}=1,{du}<开账日),ROUND(N({c("pre")}),2),0)',
            'ck': f'=IF(AND({ok}=1,{c("mi")}>=1),{cu},0)',
            'rk': f'=IF({ok}=1,{cu},0)',
            'spec': f'=IF({rk}=0,0,SUMIF({dh_("bi")},{j},{dh_("amtu")}))',
            'xexp': f'=IF({rk}=0,"",SUMIF({tz_("xb")},{j},{tz_("xv")}))',
            'invu': f'=IF(AND({ok}=1,{tr(c("inv"))}="是",{c("mi")}>=1),ROUND(N({c("invamt")}),2),0)',
            'hk': f'=IF(AND({ok}=1,{c("mi")}>=1),({cu}*10+2)*1000+{c("mi")},0)',
            'hv': f'=IF({c("hk")}>0,{c("pu")},0)',
            'ik': f'=IF({c("invu")}<>0,({cu}*10+2)*1000+{c("mi")},0)',
            'sk': f'=IF({c("hk")}>0,{du}*100000+{SK_OFF["sk"] + j},0)',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{ok}',
        }
        ivk = c('ivk')
        f['ivk'] = f'=IF({c("ik")}>0,{cu},0)'
        f['ivp'] = f'=IF({ivk}=0,0,{prev_row([C["ivk"]], ivk, r, win=N_SK)})'
        f['ivc'] = f'=IF({ivk}=0,0,{at_row(C["ivc"], c("ivp"), r)}+{c("invu")})'
        f['cap'] = f'=IF({rk}=0,0,MAX(0,{c("fu")}-{c("preu")}-{c("spec")}-N({c("xexp")})))'
        f['prow'] = f'=IF({ck}=0,0,{prev_row([C["ck"]], ck, r, win=N_SK)})'
        f['cum'] = f'=IF({ck}=0,0,{at_row(C["cum"], c("prow"), r)}+{c("pu")})'
        f['paid'] = f'=IF({ck}=0,"",MIN({c("pu")},MAX(0,INDEX(单位卡可冲,{ck})-({c("cum")}-{c("pu")}))))'
        f['unpaid'] = f'=IF({ck}=0,"",ROUND({c("pu")}-{c("paid")},2))'
        f['rprow'] = f'=IF({rk}=0,0,{prev_row([C["rk"]], rk, r, win=N_SK)})'
        f['cumcap'] = f'=IF({rk}=0,0,{at_row(C["cumcap"], c("rprow"), r)}+{c("cap")})'
        f['alloc'] = f'=IF({rk}=0,0,MIN({c("cap")},MAX(0,INDEX(单位未分兑换,{rk})-({c("cumcap")}-{c("cap")}))))'
        f['red'] = f'=IF({rk}=0,"",ROUND({c("preu")}+{c("spec")}+{c("alloc")},2))'
        f['bal'] = f'=IF({rk}=0,"",ROUND({c("fu")}-{c("red")}-N({c("xexp")}),2))'
        f['rate'] = f'=IF(OR({rk}=0,{c("fu")}=0),"",{c("red")}/{c("fu")})'
        f['stat'] = (f'=IF({rk}=0,"",IF({c("bal")}<-0.005,"兑换超了",IF({c("bal")}<=0.005,IF(N({c("xexp")})>0,"已兑完（含过期）","已兑完"),'
                     f'IF(AND({c("expu")}>0,{c("expu")}<最后记录日),"过期还有余额",IF({c("red")}>0,"兑换中","未兑换")))))')
        f['tip'] = codechain(datechk(c('date'), du, '没填售卡日期') + [
            (f'{tr(c("cust"))}=""', '没填客户'),
            (f'{cu}<0', '客户不在【往来单位】表'),
            (f'NOT({pv(cu)})', '【往来单位】表这个客户那一行有问题'),
            (f'OR(NOT(ISNUMBER({c("facet")})),N({c("facet")})<=0)', '没填面值合计（填面值、张数，或者直接填面值合计）'),
            (f'OR(NOT(ISNUMBER({c("price")})),N({c("price")})<0)', '售价合计要填数字'),
            (f'NOT({numok(c("face"), c("n"), c("pre"), c("invamt"))})', '面值、张数、开账时已兑换、开票金额要填数字'),
            (f'{c("nkey")}=""', '没有批次号'),
            (dup, '批次号跟上面的重复（只认上面那个）'),
            (f'AND({tr(c("exp"))}<>"",NOT(ISNUMBER({c("exp")})))', '有效期至要填日期'),
            (f'AND({tr(c("inv"))}<>"",{code_of(c("inv"), YESNO)}=0)', '要票只选 是、否'),
            (f'N({c("pre")})>N({c("facet")})+0.005', '开账时已兑换比面值合计多'),
            (f'AND({du}>=开账日,N({c("pre")})<>0)', '注意：开账以后卖的批次不用填开账时已兑换（不算）'),
            (f'AND({rk}>0,N({c("bal")})<-0.005)', '注意：兑换的比面值合计多（看【超市卡兑换】填这个批次的）'),
            (f'AND({rk}>0,{c("expu")}>0,{c("expu")}<最后记录日,N({c("bal")})>0.005)',
             '注意：过期了还有余额（要转收入在【往来调整】记「超市卡过期转收入」）'),
            (f'AND({c("pu")}>{c("fu")}+0.005,{ok}=1)', '注意：售价比面值合计多（多的算收入）'),
            (f'AND({du}>0,{du}<开账日)', '（开账以前卖的批次：只算没兑换完的余额，那时还欠的钱填【期初余额】）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, SK_HIDDEN, {'red': MONEY, 'xexp': MONEY, 'bal': MONEY, 'rate': PCT, 'paid': MONEY, 'unpaid': MONEY, 'du': DATE,
                                     'nkey': GEN, 'expu': DATE, 'fu': MONEY, 'pu': MONEY, 'preu': MONEY, 'cum': MONEY, 'spec': MONEY,
                                     'cap': MONEY, 'cumcap': MONEY, 'alloc': MONEY, 'invu': MONEY, 'ivc': MONEY, 'hv': MONEY, 'hk': '0', 'ik': '0', 'sk': '0'})
    finish(ws, C, SK_HIDDEN, C['tip'], SK1, last)
    print_to_last(ws, [C['date'], C['cust']], C['err'], last, SK1)
    dv(ws, '=L_单位', f'{C["cust"]}{R0}:{C["cust"]}{SK1}', warn=True)
    dv(ws, ','.join(YESNO), f'{C["inv"]}{R0}:{C["inv"]}{SK1}')


# ===================================================================== 超市卡兑换
def build_dh(ws):
    C = DHc
    last = list_sheet(ws, DH_SPEC, C, DH_INPUT, DH_HIDDEN, DH1, f'{CO} {CO_LABEL} · 超市卡兑换（商城后台的兑换）',
                      '员工在商城兑换超市卡记在这里：兑换日期、客户（哪家公司的卡）、兑换金额（按面值）。商城后台导出的兑换明细可以一笔一行贴，也可以一天一个客户合成一行。'
                      '知道是哪一批卡的填批次号（客户空着＝那一批的客户）；没填批次号的按售卡先后分到这个客户还没兑完的批次。收入按【基础资料】①：兑换时（默认）＝兑换的'
                      '面值算超市卡收入；售卡时＝这里只算余额。开账以前的兑换不用登（算在【超市卡销售】那一批的「开账时已兑换」）。',
                      {'date': 16, 'cust': 24, 'no': 16, 'amt': 13, 'n': 9, 'mall': 22, 'note': 18, 'tip': 40},
                      'C4', TAB_GREEN, note_h=72, hdr_h=58, fmts={'date': DATE_CN, 'amt': MONEY, 'n': GEN, 'no': TEXT})
    for r in range(R0, DH1 + 1):
        c = lambda k: f'{C[k]}{r}'
        du, cu, bi, ok = c('du'), c('cu'), c('bi'), c('ok')
        content = f'OR({tr(c("date"))}<>"",{tr(c("cust"))}<>"",{tr(c("no"))}<>"",N({c("amt")})<>0)'
        bcust = f'INDEX(批次客户序,MAX(1,{bi}))'
        bok = f'AND({bi}>0,INDEX(批次有效,MAX(1,{bi}))=1)'
        okc = (f'AND({du}>=开账日,{mon(du)}<={N_MON},{pv(cu)},ISNUMBER({c("amt")}),N({c("amt")})<>0,{numok(c("n"))},'
               f'OR({bi}=0,AND({bok},{bcust}={cu})))')
        f = {
            'du': '=' + dval(c('date')),
            'mi': f'=IF({du}>0,{mon(du)},0)',
            'bi': '=' + key_of(c('no'), '批次键'),
            'cu': f'=IF({tr(c("cust"))}="",IF({bi}>0,{bcust},0),{unit_of(c("cust"))})',
            'ok': f'=IF({du}=0,0,IF({okc},1,0))',
            'amtu': f'=IF({ok}=1,ROUND({c("amt")},2),0)',
            'ucu': f'=IF(AND({ok}=1,{bi}=0),{cu},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填兑换日期', '（开账以前的兑换不算：算在【超市卡销售】那一批的「开账时已兑换」）') + [
            (f'AND({tr(c("cust"))}="",{tr(c("no"))}="")', '没填客户（或批次号）'),
            (f'{cu}<0', '客户不在【往来单位】表'),
            (f'NOT({pv(cu)})', '【往来单位】表这个客户那一行有问题'),
            (f'OR(NOT(ISNUMBER({c("amt")})),N({c("amt")})=0)', '没填兑换金额'),
            (f'NOT({numok(c("n"))})', '兑换单数要填数字'),
            (f'{bi}<0', '批次号不在【超市卡销售】'),
            (f'AND({bi}>0,NOT({bok}))', '【超市卡销售】这个批次那一行有问题'),
            (f'AND({bi}>0,{bcust}<>{cu})', '这个批次是别的客户的'),
            (f'AND({bi}>0,{du}>0,{du}<INDEX(批次售卡日,MAX(1,{bi})))', '注意：兑换日期早于这一批的售卡日期'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DH_HIDDEN, {'du': DATE, 'amtu': MONEY})
    finish(ws, C, DH_HIDDEN, C['tip'], DH1, last)
    print_to_last(ws, [C['date'], C['cust'], C['amt']], C['err'], last, DH1)
    dv(ws, '=L_单位', f'{C["cust"]}{R0}:{C["cust"]}{DH1}', warn=True)
    dv(ws, '=L_批次号', f'{C["no"]}{R0}:{C["no"]}{DH1}', warn=True)


# ===================================================================== 采购登记
def build_cg(ws):
    C = CGc
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT + CG_CALC, CG_HIDDEN, CG1, f'{CO} {CO_LABEL} · 采购登记（两个版块的采购，员工垫付的也在这里）',
                      '买进来的货一笔一行：采购日期、供应商（开发票的单位，电商平台的店铺也行）、商品、金额。礼品卡订单的采购填「对应订单号」（成本跟着那一单交付的月份算），'
                      '版块（淡绿）跟着订单、供应商的常用版块自动带。员工在电商平台先买的（先买后用，次月还款）填「垫付员工」：这笔钱欠员工，还款日（淡绿）＝次月几号'
                      '（【基础资料】④ 平台的、没填按 ①），资金台帐「员工报销」付给他的按先后冲，右边看已报销、未报销（过了还款日没报的橙字）；没填垫付员工的欠供应商，'
                      '付款在资金台帐「付款」。要票（淡绿＝供应商默认的）、开票金额（淡绿＝金额）给报表本比已收票；税点率（淡绿＝供应商的）×开票金额＝税点，记欠供应商、'
                      '算营业成本「开票税点」。退货填负数。',
                      {'date': 16, 'seg': 9, 'supp': 22, 'plat': 9, 'pno': 18, 'item': 20, 'qty': 8, 'amt': 13, 'ord': 16, 'emp': 10, 'bnpl': 8,
                       'due': 16, 'sub': 16, 'inv': 7, 'invamt': 12, 'rate': 8, 'tp': 11, 'note': 16, 'owe': 20, 'reimb': 12, 'unre': 12,
                       'rstat': 14, 'tip': 40},
                      'D4', TAB_GREEN, note_h=100, hdr_h=58,
                      fmts={'date': DATE_CN, 'qty': GEN, 'amt': MONEY, 'due': DATE_CN, 'sub': DATE_CN, 'invamt': MONEY, 'rate': RATE, 'tp': MONEY,
                            'pno': TEXT, 'ord': TEXT})
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        du, su, ei, oi, ok, si = c('du'), c('su'), c('ei'), c('oi'), c('ok'), c('seg_i')
        content0 = (f'OR({tr(c("date"))}<>"",{tr(c("supp"))}<>"",{tr(c("item"))}<>"",N({c("amt")})<>0,{tr(c("ord"))}<>"",'
                    f'{tr(c("emp"))}<>"",{tr(c("plat"))}<>"",{tr(c("pno"))}<>"")')
        useg = f'INDEX(单位版块码,MAX(1,{su}))'
        eseg = f'INDEX(员工版块码,MAX(1,{ei}))'
        calc_cell(ws, r, C['seg'], (f'=IF(NOT({content0}),"",IF({oi}>0,版块1名,IF(AND({su}>0,{useg}>0),{seg_name(useg)},'
                                    f'IF(AND({ei}>0,{eseg}>0,{eseg}<3),{seg_name(eseg)},""))))'), GEN)
        calc_cell(ws, r, C['bnpl'], f'=IF(AND({content0},{tr(c("emp"))}<>""),"是","")', GEN)
        day = f'IF({c("pt")}>0,INDEX(平台还款日,{c("pt")}),默认还款日)'
        calc_cell(ws, r, C['due'], (f'=IF({du}=0,"",IF({tr(c("bnpl"))}="是",DATE(YEAR({du}),MONTH({du})+1,MIN({day},DAY(DATE(YEAR({du}),'
                                    f'MONTH({du})+2,0)))),IF({tr(c("emp"))}<>"",{du},"")))'), DATE_CN)
        calc_cell(ws, r, C['inv'], f'=IF(NOT({content0}),"",IF(AND({su}>0,INDEX(单位要票,MAX(1,{su}))=1),"是","否"))', GEN)
        calc_cell(ws, r, C['invamt'], f'=IF({tr(c("inv"))}="是",IF(ISNUMBER({c("amt")}),{c("amt")},""),"")', MONEY)
        calc_cell(ws, r, C['rate'], (f'=IF(AND({tr(c("inv"))}="是",{su}>0),IF(INDEX(单位税点率,MAX(1,{su}))>0,'
                                     f'INDEX(单位税点率,MAX(1,{su})),""),"")'), RATE)
        rt = rate_of(c('rate'))
        calc_cell(ws, r, C['tp'], f'=IF(AND(ISNUMBER({c("invamt")}),{rt}<>""),ROUND({c("invamt")}*{rt},2),"")', MONEY)
        oval = f'AND({oi}>0,INDEX(订单有效,MAX(1,{oi}))=1)'
        bad_tp = f'AND(N({c("tp")})<>0,{su}<=0)'
        okc = (f'AND({du}>0,{mon(du)}<={N_MON},ISNUMBER({c("amt")}),N({c("amt")})<>0,OR({si}=1,{si}=2),OR({su}>0,{ei}>0),'
               f'OR({tr(c("supp"))}="",{pv(su)}),OR({tr(c("emp"))}="",{yv(ei)}),OR({tr(c("ord"))}="",{oval}),NOT(AND({oi}>0,{si}<>1)),'
               f'OR({tr(c("plat"))}="",{c("pt")}>0),{numok(c("qty"), c("invamt"), c("tp"))},OR({tr(c("due"))}="",ISNUMBER({c("due")})),'
               f'OR({tr(c("sub"))}="",ISNUMBER({c("sub")})),OR({tr(c("inv"))}="",{code_of(c("inv"), YESNO)}>0),'
               f'OR({tr(c("bnpl"))}="",{code_of(c("bnpl"), YESNO)}>0),OR({tr(c("rate"))}="",{rt}<>""),NOT({bad_tp}))')
        ek = c('ek')
        f = {
            'du': '=' + dval(c('date')),
            'mi': f'=IF({du}>0,{mon(du)},0)',
            'seg_i': '=' + seg_code(c('seg'), allow_pub=False),
            'su': '=' + unit_of(c('supp')),
            'ei': '=' + emp_of(c('emp')),
            'oi': '=' + key_of(c('ord'), '订单键'),
            'pt': '=' + idx(c('plat'), '平台'),
            'om': f'=IF({oi}>0,INDEX(订单交付月序,{oi}),0)',
            'rm': f'=IF({oi}>0,MAX({c("mi")},{c("om")}),{c("mi")})',
            'ok': f'=IF({du}=0,0,IF({okc},1,0))',
            'amtu': f'=IF({ok}=1,ROUND({c("amt")},2),0)',
            'tpu': f'=IF({ok}=1,ROUND(N({c("tp")}),2),0)',
            'invu': f'=IF(AND({ok}=1,{tr(c("inv"))}="是"),ROUND(N({c("invamt")}),2),0)',
            'dueu': '=' + dval(c('due')),
            'ek': f'=IF(AND({ok}=1,{c("mi")}>=1,{ei}>0,{c("amtu")}>0),{ei},0)',
            'hk': (f'=IF(AND({ok}=1,{c("mi")}>=1,{su}>0,IF({ei}>0,0,{c("amtu")})+{c("tpu")}<>0),({su}*10+{si})*1000+{c("mi")},0)'),
            'hv': f'=IF({c("hk")}>0,-(IF({ei}>0,0,{c("amtu")})+{c("tpu")}),0)',
            'ek2': f'=IF(AND({ok}=1,{c("mi")}>=1,{ei}>0),({ei}*10+{si})*1000+{c("mi")},0)',
            'ev': f'=IF({c("ek2")}>0,{c("amtu")},0)',
            'gk': f'=IF(AND({ok}=1,{c("rm")}>=1,{c("rm")}<={N_MON}),{si}*1000+{c("rm")},0)',
            'ak': f'=IF(AND({c("invu")}<>0,{c("mi")}>=1,{su}>0),({su}*10+{si})*1000+{c("mi")},0)',
            'sk': f'=IF({c("hk")}>0,{du}*100000+{SK_OFF["cg"] + j},0)',
            'cnt': f'={"0" if r == R0 else C["cnt"] + str(r - 1)}+{ok}',
        }
        f['prow'] = f'=IF({ek}=0,0,{prev_row([C["ek"]], ek, r)})'
        f['cum'] = f'=IF({ek}=0,0,{at_row(C["cum"], c("prow"), r)}+{c("amtu")})'
        f['reimb'] = f'=IF({ek}=0,"",MIN({c("amtu")},MAX(0,INDEX(员工报销可冲,{ek})-({c("cum")}-{c("amtu")}))))'
        f['unre'] = f'=IF({ek}=0,"",ROUND({c("amtu")}-{c("reimb")},2))'
        late = f'AND({c("dueu")}>0,{c("dueu")}<最后记录日)'
        f['rstat'] = (f'=IF({ek}=0,IF({c("ek2")}>0,"退回（冲他的垫付）",""),IF({c("unre")}<=0.005,"已报销",IF({late},"过了还款日没报",IF({c("reimb")}>0,"部分报销","未报销"))))')
        f['owe'] = (f'=IF({ok}=0,"",IF({ei}>0,"员工 "&{tr(c("emp"))}&IF({c("tpu")}<>0,"；税点欠 "&{tr(c("supp"))},""),{tr(c("supp"))}))')
        f['tip'] = codechain(datechk(c('date'), du, '没填采购日期') + [
            (f'OR(NOT(ISNUMBER({c("amt")})),N({c("amt")})=0)', '没填金额'),
            (f'{si}=0', '版块没选（选两个业务版块的哪一个）'),
            (f'{si}<0', '版块只选两个业务版块的名称'),
            (f'AND({su}=0,{ei}=0)', '供应商、垫付员工至少填一个（这笔钱欠谁的）'),
            (f'{su}<0', '供应商不在【往来单位】表'),
            (f'AND({su}>0,NOT({pv(su)}))', '【往来单位】表这个供应商那一行有问题'),
            (f'{ei}<0', '垫付员工不在【员工】表'),
            (f'AND({ei}>0,NOT({yv(ei)}))', '【员工】表这个员工那一行有问题'),
            (f'{oi}<0', '对应订单号不在【礼品卡订单】'),
            (f'AND({oi}>0,NOT({oval}))', '【礼品卡订单】这个订单那一行有问题'),
            (f'AND({oi}>0,{si}<>1)', '对应了礼品卡订单，版块要选版块一（' + SEGS[0] + '）'),
            (f'AND({tr(c("plat"))}<>"",{c("pt")}=0)', '电商平台不在【基础资料】④'),
            (f'NOT({numok(c("qty"), c("invamt"), c("tp"))})', '数量、开票金额、税点要填数字'),
            (f'AND({tr(c("due"))}<>"",NOT(ISNUMBER({c("due")})))', '还款日要填日期'),
            (f'AND({tr(c("sub"))}<>"",NOT(ISNUMBER({c("sub")})))', '报销提交日期要填日期'),
            (f'AND({tr(c("inv"))}<>"",{code_of(c("inv"), YESNO)}=0)', '要票只选 是、否'),
            (f'AND({tr(c("bnpl"))}<>"",{code_of(c("bnpl"), YESNO)}=0)', '先买后用只选 是、否'),
            (f'AND({tr(c("rate"))}<>"",{rt}="")', '税点率要填数字（3% 这样）'),
            (bad_tp, '有税点要填供应商（税点欠供应商的）'),
            (f'AND({ek}>0,N({c("unre")})>0.005,{late})', '注意：过了还款日还没报销给员工'),
            (f'AND({tr(c("bnpl"))}="是",{ei}=0)', '注意：先买后用要填垫付员工（不然算欠供应商）'),
            (f'AND({du}>0,{du}<开账日,{oi}>0,{c("om")}>=1)', '（开账以前的采购：成本跟着订单交付算，那时还欠的钱填【期初余额】）'),
            (f'AND({du}>0,{du}<开账日)', '（开账以前的采购不算：那时还欠的钱填【期初余额】）'),
        ], empty_if=f'NOT({content0})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'reimb': MONEY, 'unre': MONEY, 'owe': GEN, 'du': DATE, 'amtu': MONEY, 'tpu': MONEY, 'invu': MONEY,
                                     'dueu': DATE, 'cum': MONEY, 'hv': MONEY, 'ev': MONEY, 'hk': '0', 'ek2': '0', 'gk': '0', 'ak': '0', 'sk': '0'})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['amt']], C['err'], last, CG1)
    dv(ws, '=业务版块', f'{C["seg"]}{R0}:{C["seg"]}{CG1}')
    dv(ws, '=L_单位', f'{C["supp"]}{R0}:{C["supp"]}{CG1}', warn=True)
    dv(ws, '=L_平台', f'{C["plat"]}{R0}:{C["plat"]}{CG1}', warn=True)
    dv(ws, '=L_订单号', f'{C["ord"]}{R0}:{C["ord"]}{CG1}', warn=True)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{CG1}', warn=True)
    dv(ws, ','.join(YESNO), f'{C["bnpl"]}{R0}:{C["bnpl"]}{CG1}')
    dv(ws, ','.join(YESNO), f'{C["inv"]}{R0}:{C["inv"]}{CG1}')
