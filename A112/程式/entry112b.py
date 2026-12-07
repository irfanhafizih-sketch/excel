"""Entry book, part 2: 拉运登记 (one row per truck load; 线路运价 gives the defaults) and 车辆费用 (加气、修车、信息费、保险…)."""
from ebase112 import *


def _content(*cells):
    return 'OR(' + ','.join(f'{tr(x)}<>""' for x in cells) + ')'


# ===================================================================== 拉运登记
def build_ly(ws):
    C = LYc
    fm = {'date': DATE_CN, 'gross': QTY, 'tare': QTY, 'net': QTY, 'coef': GEN, 'vol': QTY, 'price': '#,##0.00##', 'fee': MONEY,
          'disc': MONEY, 'mprice': '#,##0.00##', 'mat': MONEY, 'eprice': '#,##0.00##', 'efee': MONEY, 'cprice': '#,##0.00##', 'comm': MONEY,
          'veh': TEXT, 'no': TEXT}
    last = list_sheet(ws, LY_SPEC, C, LY_INPUT + LY_CALC, LY_HIDDEN, LY1, f'{CO} · 拉运登记（一车一行：运费、外部车运费、提成）',
                      '每拉一车记一行：日期★、车号★（自有车、外部车都要先在【车辆信息】登记）、线路（从下拉选，带出结账单位、货物、起运地、目的地、系数、计价方式、单价；淡绿格都可以'
                      '直接改，没有线路的直接填）。毛重、皮重 → 净重；按方的方数＝净重÷系数（不四舍五入，跟道创的表一样）；应收运费＝计价数量（吨、方或 1 车）×运费单价，扣款优惠填少收的。外部车：外部车运费＝数量×'
                      '外部车单价（付给车辆信息的结算单位）；自有车：提成＝数量×提成单价（记给驾驶员，名字要跟【人员】一样）。料＋运的（四标那种）：料款＝净重（或方数）×料单价，'
                      '向结账单位收，算商贸收入。商贸自运＝自己的车拉自己卖的货（煤卖给宏顺…）：填「是」，运费不向客户收，算运输的内部收入、商贸的运费成本。可以在下面接着记，'
                      '不要在中间插行。',
                      {'date': 15, 'veh': 11, 'drv': 14, 'route': 18, 'cust': 14, 'goods': 8, 'from': 14, 'to': 14, 'no': 14, 'gross': 8, 'tare': 8,
                       'net': 8, 'coef': 6, 'vol': 8, 'way': 7, 'price': 9, 'fee': 11, 'disc': 9, 'inner': 8, 'mprice': 8, 'mat': 10, 'eprice': 9,
                       'efee': 11, 'cprice': 8, 'comm': 10, 'note': 14, 'tip': 40},
                      'C4', TAB_GREEN, note_h=100, hdr_h=72, fmts=fm)
    for r in range(R0, LY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        content = _content(c('date'), c('veh'), c('route'), c('no'), c('gross'), c('tare'), c('disc'), c('inner'))
        du, v, own, rr, rf = c('du'), c('v'), c('own'), c('rr'), c('rf')
        rl = f'MAX(1,{rr})'
        has_r = f'{rr}>0'
        R = lambda name: f'INDEX({name},{rl})'
        nc = lambda body: f'=IF(NOT({content}),"",{body})'
        calc_cell(ws, r, C['drv'], nc(f'IF({v}>0,INDEX(车辆驾驶员,{v})&"","")'), GEN)
        calc_cell(ws, r, C['cust'], nc(f'IF({has_r},{R("线路客户")}&"","")'), GEN)
        calc_cell(ws, r, C['goods'], nc(f'IF({has_r},{R("线路货物")}&"","")'), GEN)
        calc_cell(ws, r, C['from'], nc(f'IF({has_r},{R("线路起运地")}&"","")'), GEN)
        calc_cell(ws, r, C['to'], nc(f'IF({has_r},{R("线路目的地")}&"","")'), GEN)
        calc_cell(ws, r, C['net'], nc(f'IF(AND(ISNUMBER({c("gross")}),ISNUMBER({c("tare")})),ROUND({c("gross")}-{c("tare")},2),"")'), QTY)
        calc_cell(ws, r, C['coef'], nc(f'IF(AND({has_r},N({R("线路系数")})>0),{R("线路系数")},"")'), GEN)
        calc_cell(ws, r, C['vol'], nc(f'IF(AND(ISNUMBER({c("net")}),N({c("coef")})>0),{c("net")}/{c("coef")},"")'), QTY)
        calc_cell(ws, r, C['way'], nc(f'IF(AND({has_r},N({R("线路计价码")})>0),{chooser(WAYS, R("线路计价码"))},"")'), GEN)
        calc_cell(ws, r, C['price'], nc(f'IF(AND({has_r},ISNUMBER({R("线路运价")})),{R("线路运价")},"")'), '#,##0.00##')
        calc_cell(ws, r, C['fee'], nc(f'IF(ISNUMBER({c("price")}),ROUND({c("qty")}*{c("price")},2),"")'), MONEY)
        calc_cell(ws, r, C['mprice'], nc(f'IF(AND({has_r},ISNUMBER({R("线路料单价")})),{R("线路料单价")},"")'), '#,##0.00##')
        calc_cell(ws, r, C['mat'], nc(f'IF(ISNUMBER({c("mprice")}),ROUND({c("mqty")}*{c("mprice")},2),"")'), MONEY)
        calc_cell(ws, r, C['eprice'], nc(f'IF(AND({own}=2,{has_r},ISNUMBER({R("线路外部车运价")})),'
                                         f'{R("线路外部车运价")}-N(INDEX(车辆扣减,MAX(1,{v}))),"")'), '#,##0.00##')
        calc_cell(ws, r, C['efee'], nc(f'IF(AND({own}=2,ISNUMBER({c("eprice")})),ROUND({c("qty")}*{c("eprice")},2),"")'), MONEY)
        calc_cell(ws, r, C['cprice'], nc(f'IF(AND({own}=1,{has_r},ISNUMBER({R("线路提成单价")})),{R("线路提成单价")},"")'), '#,##0.00##')
        calc_cell(ws, r, C['comm'], nc(f'IF(AND({own}=1,ISNUMBER({c("cprice")})),ROUND({c("cqty")}*{c("cprice")},2),"")'), MONEY)
        md = mon(du)
        nums = numok(c('gross'), c('tare'), c('net'), c('coef'), c('vol'), c('price'), c('fee'), c('disc'), c('mprice'), c('mat'),
                     c('eprice'), c('efee'), c('cprice'), c('comm'))
        p, d, q_ = c('p'), c('d'), c('q')
        isin = c('isin')
        inner_ok = f'OR({tr(c("inner"))}="",{tr(c("inner"))}="是",{tr(c("inner"))}="否")'
        route_ok = f'OR({tr(c("route"))}="",AND({rr}>0,INDEX(线路有效,{rl})=1))'
        amt_any = f'OR(N({c("fee")})<>0,N({c("disc")})<>0,N({c("mat")})<>0)'
        okc = (f'AND({du}>=开账日,{md}<={N_MON},{vv(v)},{nums},{c("way_i")}>0,{inner_ok},{route_ok},'
               f'OR({isin}=1,NOT({amt_any}),{pv(p)}),OR({tr(c("cust"))}="",{p}>0),NOT(AND({isin}=1,N({c("mat")})<>0)),'
               f'OR({own}<>2,N({c("efee")})=0,{pv(q_)}),OR({own}<>1,N({c("comm")})=0,{dvv(d)}))')
        okr = f'{c("ok")}=1'
        key = f'{du}*100000+{j}'
        f = {
            'du': '=' + dval(c('date')),
            'v': '=' + veh_main(c('veh')),
            'own': f'=IF({v}>0,N(INDEX(车辆类别码,{v})),0)',
            'rf': f'=IF({tr(c("route"))}="",0,IFERROR(MATCH({esc(tr(c("route")))},线路名键,0),-1))',
            'rr': (f'=IF({rf}<=0,{rf},IF(_xlfn.MAXIFS(线路版本键,线路版本键,">="&{rf}*100000,线路版本键,"<="&({rf}*100000+{du}))=0,{rf},'
                   f'MATCH(_xlfn.MAXIFS(线路版本键,线路版本键,">="&{rf}*100000,线路版本键,"<="&({rf}*100000+{du})),线路版本键,0)))'),
            'way_i': f'=IF({tr(c("way"))}="",1,{code_of(c("way"), WAYS)})',
            'qty': f'=IF({c("way_i")}=1,N({c("net")}),IF({c("way_i")}=2,N({c("vol")}),IF({c("way_i")}=3,1,0)))',
            'cway_i': f'=IF({has_r},N({R("线路提成码")}),MAX(1,{c("way_i")}))',
            'cqty': f'=IF({c("cway_i")}=1,N({c("net")}),IF({c("cway_i")}=2,N({c("vol")}),IF({c("cway_i")}=3,1,0)))',
            'mway_i': f'=IF({has_r},N({R("线路料计价码")}),1)',
            'mqty': f'=IF({c("mway_i")}=2,N({c("vol")}),N({c("net")}))',
            'isin': f'=IF({tr(c("inner"))}="是",1,0)',
            'd': '=' + idx_or_bad(c('drv'), '人员'),
            'p': '=' + idx_or_bad(c('cust'), '单位'),
            'q': f'=IF({own}=2,N(INDEX(车辆结算单位,MAX(1,{v}))),0)',
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF({okr},{md},0)',
            'fnet': f'=IF({okr},ROUND(N({c("fee")})-N({c("disc")}),2),0)',
            'cu': f'=IF(AND({okr},{own}=1,{d}>0),N({c("comm")}),0)',
            'eu': f'=IF(AND({okr},{own}=2,{q_}>0),N({c("efee")}),0)',
            'mu': f'=IF(AND({okr},{isin}=0),N({c("mat")}),0)',
            'ftax': (f'=IF(AND({okr},{isin}=0,{p}>0),ROUND({c("fnet")}/(1+N(INDEX(单位运费税点,MAX(1,{p}))))'
                     f'*N(INDEX(单位运费税点,MAX(1,{p}))),2),0)'),
            'mtax': (f'=IF(AND({okr},{c("mu")}<>0,{p}>0),IF(N(INDEX(单位税点,MAX(1,{p})))>0,ROUND({c("mu")}/(1+INDEX(单位税点,{p}))'
                     f'*INDEX(单位税点,{p}),2),0),0)'),
            'sk': f'=IF(AND({okr},{isin}=0,{p}>0),{du}*100000+{SK_OFF["ly"] + j},0)',
            'ske': f'=IF(AND({okr},{own}=2,{q_}>0),{du}*100000+{SK_OFF["lye"] + j},0)',
            'vk': f'=IF({okr},{du}*100000+{VK_OFF["ly"] + j},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("veh"))}=""', '没填车号'),
            (f'{v}<0', '车号不在【车辆信息】（外部车也要先登记）'),
            (f'NOT({vv(v)})', '【车辆信息】这台车那一行有问题'),
            (f'AND({tr(c("route"))}<>"",{rf}<0)', '线路不在【线路运价】'),
            (f'NOT({route_ok})', '【线路运价】这条线路那一行有问题'),
            (f'NOT({nums})', '重量、单价、金额要填数字'),
            (f'{c("way_i")}<1', '计价方式只选 按吨、按方、按车'),
            (f'NOT({inner_ok})', '商贸自运只填「是」（不是的空着）'),
            (f'AND({isin}=0,{amt_any},{tr(c("cust"))}="")', '没填结账单位（运费向谁收）'),
            (f'{p}<0', '结账单位不在【往来单位】'),
            (f'AND({p}>0,NOT({pv(p)}))', '【往来单位】这个单位那一行有问题'),
            (f'AND({isin}=1,N({c("mat")})<>0)', '商贸自运的不填料款（货款记在商贸销售）'),
            (f'AND({own}=2,N({c("efee")})<>0,{q_}=0)', '外部车没设结算单位（【车辆信息】）'),
            (f'AND({own}=2,N({c("efee")})<>0,NOT({pv(q_)}))', '外部车的结算单位那一行有问题'),
            (f'AND({own}=1,N({c("comm")})<>0,{tr(c("drv"))}="")', '有提成要填驾驶员'),
            (f'AND({own}=1,N({c("comm")})<>0,{d}<0)', '驾驶员不在【人员】（提成算不到人）'),
            (f'AND({own}=1,N({c("comm")})<>0,NOT({dvv(d)}))', '【人员】这个驾驶员那一行有问题'),
            (f'AND({own}=2,N({c("comm")})<>0)', '注意：外部车不算提成（这个不算）'),
            (f'AND({own}=1,N({c("efee")})<>0)', '注意：自有车不用外部车运费（这个不算）'),
            (f'AND({isin}=0,N({c("fee")})=0,N({c("mat")})=0)', '注意：没有运费（单价或数量没填）'),
            (f'N({c("net")})>200', '注意：净重超过 200，是不是填成公斤了？'),
            (f'AND(ISNUMBER({c("net")}),ISNUMBER({c("gross")}),ISNUMBER({c("tare")}),ABS({c("net")}-({c("gross")}-{c("tare")}))>0.005)',
             '注意：净重跟毛重－皮重不一样'),
            (f'AND({c("way_i")}=2,N({c("vol")})=0)', '注意：按方计价，方数是 0（系数或净重没填）'),
            (f'AND({own}=1,{tr(c("drv"))}<>"",{d}<0)', '注意：驾驶员不在【人员】'),
            (f'AND({own}=2,N({c("efee")})=0)', '注意：外部车没有外部车运费'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, LY_HIDDEN, {'du': DATE, 'qty': '0.00', 'cqty': '0.00', 'mqty': '0.00', 'fnet': MONEY, 'cu': MONEY, 'eu': MONEY,
                                    'mu': MONEY, 'ftax': MONEY, 'mtax': MONEY, 'sk': '0', 'ske': '0', 'vk': '0'})
    finish(ws, C, LY_HIDDEN, C['tip'], LY1, last)
    print_to_last(ws, [C['date'], C['veh'], C['gross']], C['err'], last, LY1)
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{LY1}', warn=True)
    dv(ws, '=L_人员', f'{C["drv"]}{R0}:{C["drv"]}{LY1}', stop=False)
    dv(ws, '=L_线路', f'{C["route"]}{R0}:{C["route"]}{LY1}', warn=True)
    dv(ws, '=L_单位', f'{C["cust"]}{R0}:{C["cust"]}{LY1}', warn=True)
    dv(ws, ','.join(WAYS), f'{C["way"]}{R0}:{C["way"]}{LY1}')
    dv(ws, '是', f'{C["inner"]}{R0}:{C["inner"]}{LY1}')


# ===================================================================== 车辆费用
def build_fy(ws):
    C = FYc
    fm = {'date': DATE_CN, 'qty': QTY, 'uprice': '#,##0.00##', 'amt': MONEY, 'months': INT, 'km': GEN, 'veh': TEXT}
    last = list_sheet(ws, FY_SPEC, C, FY_INPUT + FY_CALC, FY_HIDDEN, FY1, f'{CO} · 车辆费用（加气、修车、轮胎、信息费、罚款、保险…一笔一行）',
                      '每一笔车辆的费用记一行：日期★、车号★（挂车的费用算到它的主车）、费用类别★（从下拉选，类别在【基础资料】③ 类型＝车辆费用的）、金额★（加气填加气量、单价，金额自动＝'
                      '数量×单价）。付款方式淡绿：填了单位＝挂账（欠加气站、修理厂的，付钱时资金台帐记付款），没填单位＝司机垫付（冲他的备用金；司机报销拿的钱在资金台帐记司机往来）。'
                      '外部车的费用：从运费扣淡绿＝车辆的结算方式（扣费用＝是：从它的运费里扣，不算我们的成本）。保险这种一次付一年的：摊销月数淡绿＝类别的（保险 12），每个月算一份。'
                      '开账以前付的保险还没摊完的：照样记一行（日期填付的那天），只算开账以后摊的部分。公司直接付、不欠单位也不是司机垫的，记资金台帐（类别选车辆费用、填车号），不用在这里再记。',
                      {'date': 15, 'veh': 11, 'drv': 14, 'cat': 12, 'unit': 16, 'memo': 22, 'qty': 9, 'uprice': 8, 'amt': 11, 'pay': 9, 'ded': 8,
                       'months': 8, 'km': 9, 'inv': 7, 'note': 16, 'tip': 40}, 'C4', TAB_GREEN, note_h=100, hdr_h=72, fmts=fm)
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        content = _content(c('date'), c('veh'), c('cat'), c('unit'), c('memo'), c('qty'), c('uprice'), c('note'))
        du, v, own, cat_i, p, d, q_ = c('du'), c('v'), c('own'), c('cat_i'), c('p'), c('d'), c('q')
        nc = lambda body: f'=IF(NOT({content}),"",{body})'
        calc_cell(ws, r, C['drv'], nc(f'IF({v}>0,INDEX(车辆驾驶员,{v})&"","")'), GEN)
        calc_cell(ws, r, C['amt'], nc(f'IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("uprice")})),ROUND({c("qty")}*{c("uprice")},2),"")'), MONEY)
        calc_cell(ws, r, C['pay'], nc(f'IF({tr(c("unit"))}<>"","挂账","司机垫付")'), GEN)
        calc_cell(ws, r, C['ded'], nc(f'IF({own}=2,IF(N(INDEX(车辆结算方式码,MAX(1,{v})))=2,"否","是"),"")'), GEN)
        calc_cell(ws, r, C['months'], nc(f'IF(AND({cat_i}>0,N(INDEX(类别月数,MAX(1,{cat_i})))>1),INDEX(类别月数,MAX(1,{cat_i})),"")'), INT)
        md = mon(du)
        nums = numok(c('qty'), c('uprice'), c('amt'), c('months'), c('km'))
        ctype = f'N(INDEX(类别类型码,MAX(1,{cat_i})))'
        cat_ok = f'AND({cat_i}>0,INDEX(类别有效,MAX(1,{cat_i}))=1,{ctype}={CT["车辆费用"]})'
        pre, pay_i, ded_i = c('pre'), c('pay_i'), c('ded_i')
        okc = (f'AND({du}>0,OR(AND({pre}=1,{c("e")}>=1),AND({pre}=0,{md}<={N_MON})),{vv(v)},{cat_ok},{nums},N({c("amt")})<>0,'
               f'{pay_i}>0,{ded_i}>=0,OR({pre}=1,{pay_i}<>1,{pv(p)}),OR({pre}=1,{pay_i}<>2,{dvv(d)}),OR({own}<>2,{ded_i}<>1,{pre}=1,{pv(q_)}))')
        okr = f'{c("ok")}=1'
        f = {
            'du': '=' + dval(c('date')),
            'v': '=' + veh_main(c('veh')),
            'own': f'=IF({v}>0,N(INDEX(车辆类别码,{v})),0)',
            'd': '=' + idx_or_bad(c('drv'), '人员'),
            'p': '=' + idx_or_bad(c('unit'), '单位'),
            'cat_i': '=' + idx_or_bad(c('cat'), '类别'),
            'grp': f'=IF({cat_i}>0,N(INDEX(类别组,{cat_i})),0)',
            'pay_i': f'=IF({tr(c("pay"))}="",IF({tr(c("unit"))}<>"",1,2),{code_of(c("pay"), PAYS)})',
            'ded_i': (f'=IF({own}<>2,0,IF({tr(c("ded"))}="",IF(N(INDEX(车辆结算方式码,MAX(1,{v})))=2,0,1),'
                      f'IF({tr(c("ded"))}="是",1,IF({tr(c("ded"))}="否",0,-1))))'),
            'q': f'=IF({own}=2,N(INDEX(车辆结算单位,MAX(1,{v}))),0)',
            'pre': f'=IF(AND({du}>0,{du}<开账日),1,0)',
            'n': f'=IF(ISNUMBER({c("months")}),MAX(1,INT({c("months")})),1)',
            's': f'=IF({du}>0,{md},0)',
            'e': f'={c("s")}+{c("n")}-1',
            'ok': f'=IF({okc},1,0)',
            'mi': f'=IF(AND({okr},{pre}=0),{md},0)',
            'mamt': f'=IF({okr},ROUND(N({c("amt")})/{c("n")},2),0)',
            'last': f'=IF({okr},ROUND(N({c("amt")})-{c("mamt")}*({c("n")}-1),2),0)',
            'costf': f'=IF({okr},IF(AND({own}=2,{ded_i}=1),0,1),0)',
            'post': f'=IF(AND({okr},{pre}=0),1,0)',
            'sk': f'=IF(AND({c("post")}=1,{pay_i}=1,{p}>0),{du}*100000+{SK_OFF["fy"] + j},0)',
            'skd': f'=IF(AND({c("post")}=1,{own}=2,{ded_i}=1,{q_}>0),{du}*100000+{SK_OFF["fyd"] + j},0)',
            'vk': f'=IF({c("post")}=1,{du}*100000+{VK_OFF["fy"] + j},0)',
        }
        f['tip'] = codechain(datechk(c('date'), du, '没填日期') + [
            (f'AND({pre}=0,{md}>{N_MON})', MON_MSG),
            (f'AND({pre}=1,{c("e")}<1)', '（开账以前的，已经摊完，不算）'),
            (f'{tr(c("veh"))}=""', '没填车号（不分车的费用记资金台帐）'),
            (f'{v}<0', '车号不在【车辆信息】'),
            (f'NOT({vv(v)})', '【车辆信息】这台车那一行有问题'),
            (f'{tr(c("cat"))}=""', '没选费用类别'),
            (f'{cat_i}<0', '费用类别不在【基础资料】③'),
            (f'{ctype}<>{CT["车辆费用"]}', '费用类别要选「车辆费用」类型的（加气、修车…）'),
            (f'NOT({cat_ok})', '【基础资料】③ 这个类别那一行有问题'),
            (f'NOT({nums})', '数量、单价、金额、摊销月数要填数字'),
            (f'N({c("amt")})=0', '没填金额'),
            (f'{pay_i}<1', '付款方式只选 挂账、司机垫付'),
            (f'{ded_i}<0', '从运费扣只填 是、否'),
            (f'AND({pre}=0,{pay_i}=1,{tr(c("unit"))}="")', '挂账要填单位（欠谁）'),
            (f'AND({pre}=0,{pay_i}=1,{p}<0)', '单位不在【往来单位】'),
            (f'AND({pre}=0,{pay_i}=1,NOT({pv(p)}))', '【往来单位】这个单位那一行有问题'),
            (f'AND({pre}=0,{pay_i}=2,{tr(c("drv"))}="")', '司机垫付要填驾驶员'),
            (f'AND({pre}=0,{pay_i}=2,{d}<0)', '驾驶员不在【人员】（备用金算不到人）'),
            (f'AND({pre}=0,{pay_i}=2,NOT({dvv(d)}))', '【人员】这个驾驶员那一行有问题'),
            (f'AND({pre}=0,{own}=2,{ded_i}=1,{q_}=0)', '外部车没设结算单位（扣不了运费）'),
            (f'AND({pre}=0,{own}=2,{ded_i}=1,NOT({pv(q_)}))', '外部车的结算单位那一行有问题'),
            (f'{pre}=1', '（开账以前付的：只算开账以后摊的部分）'),
            (f'AND({own}=1,{tr(c("ded"))}<>"")', '注意：自有车不用填从运费扣（不算）'),
            (f'AND({pay_i}=2,{tr(c("unit"))}<>"")', '注意：司机垫付的，单位只是备注（不记欠单位）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FY_HIDDEN, {'du': DATE, 'mamt': MONEY, 'last': MONEY, 'sk': '0', 'skd': '0', 'vk': '0'})
    finish(ws, C, FY_HIDDEN, C['tip'], FY1, last)
    print_to_last(ws, [C['date'], C['veh'], C['amt']], C['err'], last, FY1)
    dv(ws, '=L_车辆', f'{C["veh"]}{R0}:{C["veh"]}{FY1}', warn=True)
    dv(ws, '=L_人员', f'{C["drv"]}{R0}:{C["drv"]}{FY1}', stop=False)
    dv(ws, '=L_车费类别', f'{C["cat"]}{R0}:{C["cat"]}{FY1}', warn=True)
    dv(ws, '=L_单位', f'{C["unit"]}{R0}:{C["unit"]}{FY1}', warn=True)
    dv(ws, ','.join(PAYS), f'{C["pay"]}{R0}:{C["pay"]}{FY1}')
    dv(ws, ','.join(YESNO), f'{C["ded"]}{R0}:{C["ded"]}{FY1}')
    dv(ws, '已开,未开', f'{C["inv"]}{R0}:{C["inv"]}{FY1}', stop=False)
