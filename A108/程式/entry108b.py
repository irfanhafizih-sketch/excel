"""A108 entry book: 采购 (own stock and 代购 purchases), 销售, 代购单, 库存调整. Rows with a red tip do not count (fix them and they
do); the hidden columns give the report book everything it needs per row (有效, 动库存, 排序键, 对账键, 成本／收入, 税额)."""
from ebase108 import *
from calc108 import esc, tr, idx, mkey, midx, pct, rate_of, code_of


def _key(c, i, order):
    return f'=IF({c("mv")}=1,{c("date_u")}*{KEYMUL}+{order * ORDMUL}+{i},"")'


# ===================================================================== 采购
def build_cg(ws):
    C = CGc
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 采购（自营进货和代购采购，一个型号一行）',
                      '从供应商买进来的货一个型号一行：日期、单号、供应商、型号（自营进货的从下拉选【商品】里的型号）、数量、单价（含税），金额（淡绿）＝数量×单价，'
                      '可以直接改。发票（淡绿）按供应商带：专票（一般纳税人：成本＝金额÷(1＋税率)，税额抵扣）、普票和无票（全额算成本）。'
                      '替客户代购的：「代购单号」填【代购单】的单号，这一行不进库存，钱算在那个客户的代购余款里（型号可以不在【商品】表，随便写）。'
                      '退货给供应商：数量、金额填负数。型号空着、只填金额＝折让、返利、价保补差（不动库存，冲减营业成本）。付款在【资金台帐】记。'
                      '红字的行先不算，改好了就算。不要在中间插行，在下面空行接着填。',
                      {'date': 15, 'no': 11, 'sup': 13, 'model': 16, 'name': 18, 'qty': 8, 'price': 10, 'amt': 12, 'kind': 7, 'rate': 7,
                       'dg': 12, 'note': 14, 'cost': 13, 'tax': 10, 'uc': 10, 'tip': 40},
                      'D4', TAB_BLUE, note_h=80, hdr_h=48,
                      fmts={'date': DATE_CN, 'model': '@', 'qty': QTY3, 'price': NUM4, 'dg': '@'})
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        calc_cell(ws, r, C['name'], f'=IF({c("prod_i")}>0,INDEX(商品名,{c("prod_i")})&"","")', GEN)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        calc_cell(ws, r, C['kind'], f'=IF({c("sup_i")}>0,INDEX(供应商票种,{c("sup_i")})&"","")', GEN)
        calc_cell(ws, r, C['rate'], f'=IF({c("kc")}=1,默认税率,"")', RATE)
        dgk = tr(c('dg'))
        f = {
            'date_u': date_u(c('date')),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'prod_i': '=' + midx(c('model'), '商品键'),
            'dg_i': f'=IF({dgk}="",0,IFERROR(MATCH({esc(mkey(c("dg")))},代购单键,0),0))',
            'dcus': f'=IF(AND({c("ok")}=1,{c("dg_i")}>0),INDEX(代购单客户序,{c("dg_i")}),0)',
            'amt_u': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
            'kc': '=' + code_of(c('kind'), KINDS),
            'rate_u': '=' + rate_of(c('rate')),
            'net': (f'=IF({c("ok")}=0,0,IF({c("dg_i")}>0,{c("amt_u")},IF(AND(一般纳税人=1,{c("kc")}=1),'
                    f'ROUND({c("amt_u")}/(1+N({c("rate_u")})),2),{c("amt_u")})))'),
            'own': f'=IF(AND({c("ok")}=1,{c("dg_i")}=0),1,0)',
            'mv': f'=IF(AND({c("own")}=1,{c("prod_i")}>0,N({c("qty")})<>0),1,0)',
            'key': _key(c, i, 1),
            'need': f'=IF(AND({c("ok")}=1,{c("kc")}>=1,{c("kc")}<=2),1,0)',
            'dneed': f'=IF(AND({c("ok")}=1,{c("dg_i")}>0),INDEX(代购单要票,{c("dg_i")}),0)',
            'skey': f'=IF({c("ok")}=1,{c("date_u")}*{SKM}+{i},0)',
            'dkey': f'=IF(AND({c("ok")}=1,{c("dg_i")}>0),{c("date_u")}*{SKM}+{i},0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'cost': f'=IF({c("ok")}=1,{c("net")},"")',
            'tax': f'=IF({c("ok")}=1,ROUND({c("amt_u")}-{c("net")},2),"")',
            'uc': f'=IF({c("mv")}=1,ROUND({c("net")}/{c("qty")},4),"")',
        }
        md, qn, an = tr(c('model')), f'ISNUMBER({c("qty")})', f'ISNUMBER({c("amt")})'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的库存填在【商品】期初，欠款填在【供应商】期初）') + [
            (f'{tr(c("sup"))}=""', '供应商没填'),
            (f'{c("sup_i")}=0', '供应商不在【供应商】表'),
            (f'AND({dgk}<>"",{c("dg_i")}=0)', '代购单号在【代购单】里找不到（先登代购单）'),
            (f'AND({c("dg_i")}>0,INDEX(代购单可用,MAX(1,{c("dg_i")}))=0)', '这张代购单那一行有问题（先看【代购单】的红字）'),
            (f'AND({dgk}="",{md}<>"",{c("prod_i")}=0)', '型号不在【商品】表（自营进货要先加；替客户代购的填代购单号）'),
            (f'AND({md}<>"",NOT({qn}))', '有型号要填数量'),
            (f'AND({md}="",{qn})', '填了数量要填型号（只记金额的行，数量、单价空着）'),
            (f'AND(OR({md}<>"",{qn}),NOT({an}))', '没有金额（填单价或者金额）'),
            (f'AND({md}="",NOT({qn}),N({c("amt")})=0)', '没填金额'),
            (f'{c("kc")}=0', '发票只选 专票、普票、无票'),
            (f'AND({c("kc")}=1,NOT(ISNUMBER({c("rate_u")})))', '专票要有税率（13% 这样）'),
            (f'AND({qn},ISNUMBER({c("price")}),{an},ABS(N({c("amt")})-ROUND(N({c("qty")})*N({c("price")}),2))>0.05)',
             '注意：金额≠数量×单价（金额是手填的？）'),
            (f'AND(一般纳税人=0,{c("kc")}=1)', '注意：小规模纳税人不抵扣进项，按全额算成本'),
            (f'AND({dgk}="",{c("prod_i")}>0,{qn},N({c("qty")})=0)', '注意：数量是 0（不动库存，金额冲减或增加营业成本）'),
            (f'AND({c("dg_i")}>0,{c("date_u")}>0,{c("date_u")}<N(INDEX({rng(DG, DGc["date_u"], R0, DG1)},MAX(1,{c("dg_i")}))))',
             '注意：采购日期早于代购单的下单日期'),
            (f'{c("dg_i")}>0', '（代购：不进库存，算在代购单那个客户的代购余款里）'),
            (f'N({c("qty")})<0', '（退货给供应商：按退货金额冲减库存成本）'),
            (f'{md}=""', '（只记金额：折让、返利等，不动库存，冲减或增加营业成本）'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("no"))}="",{tr(c("sup"))}="",{md}="",NOT({qn}),{c("price")}="",{dgk}="",'
                     f'NOT({an}))'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'rate_u': RATE, 'net': MONEY, 'key': GEN, 'skey': GEN, 'dkey': GEN,
                                    'cost': MONEY, 'tax': MONEY, 'uc': NUM4})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup'], C['model']], C['err'], last, CG1)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, '=L_商品', f'{C["model"]}{R0}:{C["model"]}{CG1}', stop=False)
    dv(ws, KIND_TXT, f'{C["kind"]}{R0}:{C["kind"]}{CG1}')
    dv(ws, '13%,9%,6%,3%,1%', f'{C["rate"]}{R0}:{C["rate"]}{CG1}', stop=False)
    dv(ws, '=L_代购单', f'{C["dg"]}{R0}:{C["dg"]}{CG1}', warn=True)


# ===================================================================== 销售
def build_xs(ws):
    C = XSc
    last = list_sheet(ws, XS_SPEC, C, XS_INPUT, XS_HIDDEN, XS1, f'{CO} · 销售（自营的货卖给客户，一个型号一行）',
                      '卖出去的货一个型号一行：日期、单号、客户、型号、数量。单价（淡绿）＝【商品】的参考售价（可以改），金额（淡绿）＝数量×单价，可以直接改。'
                      '税率（淡绿）＝默认销售税率（小规模按征收率）。要发票空着＝按【客户】的设置。客户退货：数量填负数（按当时的平均成本退回库存）。'
                      '型号空着、只填金额＝折让（负数）、代收运费等（不动库存，算营业收入）。成本按移动加权平均在报表本算（库存流水、销售毛利）。'
                      '收款在【资金台帐】记。替客户代购的不记在这里（记【代购单】和【采购】）。红字的行先不算，改好了就算。',
                      {'date': 15, 'no': 11, 'cus': 14, 'model': 16, 'name': 18, 'qty': 8, 'price': 10, 'amt': 12, 'rate': 7, 'need': 8,
                       'note': 16, 'net': 12, 'tax': 10, 'tip': 40},
                      'D4', TAB_BLUE, note_h=80, hdr_h=48, fmts={'date': DATE_CN, 'model': '@', 'qty': QTY3})
    for r in range(R0, XS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'OR({tr(c("cus"))}<>"",{tr(c("model"))}<>"")'
        calc_cell(ws, r, C['name'], f'=IF({c("prod_i")}>0,INDEX(商品名,{c("prod_i")})&"","")', GEN)
        calc_cell(ws, r, C['price'], f'=IF({c("prod_i")}>0,INDEX(商品售价,{c("prod_i")}),"")', NUM4)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        calc_cell(ws, r, C['rate'], f'=IF({used},IF(一般纳税人=0,征收率,默认税率),"")', RATE)
        nd = tr(c('need'))
        f = {
            'date_u': date_u(c('date')),
            'cus_i': '=' + idx(c('cus'), '客户'),
            'prod_i': '=' + midx(c('model'), '商品键'),
            'amt_u': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
            'rate_u': '=' + rate_of(c('rate')),
            'need_u': f'=IF({nd}="是",1,IF({nd}="否",0,IF({c("cus_i")}>0,INDEX(客户要票,{c("cus_i")}),0)))',
            'mv': f'=IF(AND({c("ok")}=1,{c("prod_i")}>0,N({c("qty")})<>0),1,0)',
            'key': _key(c, i, 3),
            'skey': f'=IF({c("ok")}=1,{c("date_u")}*{SKM}+{i},0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'net': f'=IF({c("ok")}=1,ROUND({c("amt_u")}/(1+N({c("rate_u")})),2),"")',
            'tax': f'=IF({c("ok")}=1,ROUND({c("amt_u")}-{c("net")},2),"")',
        }
        md, qn, an = tr(c('model')), f'ISNUMBER({c("qty")})', f'ISNUMBER({c("amt")})'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的欠款填在【客户】期初）') + [
            (f'{tr(c("cus"))}=""', '客户没填'),
            (f'{c("cus_i")}=0', '客户不在【客户】表'),
            (f'AND({md}<>"",{c("prod_i")}=0)', '型号不在【商品】表（先加上；替客户代购的记【代购单】）'),
            (f'AND({md}<>"",NOT({qn}))', '有型号要填数量'),
            (f'AND({md}="",{qn})', '填了数量要填型号（只记金额的行，数量、单价空着）'),
            (f'AND({md}<>"",NOT({an}))', '没有金额（填单价或者金额）'),
            (f'AND({md}="",N({c("amt")})=0)', '没填金额'),
            (f'NOT(ISNUMBER({c("rate_u")}))', '税率要填数字（13% 这样）'),
            (f'AND({nd}<>"",{nd}<>"是",{nd}<>"否")', '要发票填 是 或 否'),
            (f'AND({qn},ISNUMBER({c("price")}),{an},ABS(N({c("amt")})-ROUND(N({c("qty")})*N({c("price")}),2))>0.05)',
             '注意：金额≠数量×单价（金额是手填的？）'),
            (f'AND({c("prod_i")}>0,{qn},N({c("qty")})=0)', '注意：数量是 0（不动库存，金额算营业收入）'),
            (f'N({c("qty")})<0', '（客户退货：按当时的平均成本退回库存）'),
            (f'{md}=""', '（只记金额：不动库存，算营业收入）'),
        ], empty_if=f'AND({c("date")}="",{tr(c("no"))}="",{tr(c("cus"))}="",{md}="",NOT({qn}),NOT({an}),{nd}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, XS_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'rate_u': RATE, 'key': GEN, 'skey': GEN, 'net': MONEY,
                                    'tax': MONEY})
    finish(ws, C, XS_HIDDEN, C['tip'], XS1, last)
    print_to_last(ws, [C['date'], C['cus'], C['model']], C['err'], last, XS1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{XS1}', warn=True)
    dv(ws, '=L_商品', f'{C["model"]}{R0}:{C["model"]}{XS1}', warn=True)
    dv(ws, '13%,9%,6%,3%,1%,0%', f'{C["rate"]}{R0}:{C["rate"]}{XS1}', stop=False)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{XS1}')


# ===================================================================== 代购单
def build_dg(ws):
    C = DGc
    last = list_sheet(ws, DG_SPEC, C, DG_INPUT, DG_HIDDEN, DG1, f'{CO} · 代购单（客户先付钱、委托我们代买的；一张单一行）',
                      '客户委托我们代买东西，一张代购单登一行：单号、下单日期、客户、代购内容。计费方式（淡绿）：服务费＝按代购采购金额×服务费率收'
                      '（或者直接填服务费金额），差价＝跟客户约定一个总价（约定售价合计），我们赚总价－采购成本的差价。买的时候在【采购】填这个代购单号'
                      '（不进库存）；客户付的代购款、退还的余款在【资金台帐】选「收代购款」「退代购余款」并填客户。交货了填交付日期：那天起收益算进利润表'
                      '（不含税：收益÷(1＋税率)），应扣客户款＝已采购＋收益。客户的代购款按单的先后扣（先登的单先扣），扣不够的显示「待客户补」，'
                      '客户还剩多少代购款看【客户】的「代购余款」。不做了选「取消」（不算收益，已经买了的照样算在客户账上）。',
                      {'no': 12, 'date': 15, 'cus': 14, 'content': 20, 'mode': 8, 'frate': 8, 'fee': 11, 'price': 12, 'rate': 7, 'dd': 15,
                       'status': 7, 'need': 7, 'note': 14, 'cost': 12, 'inc': 11, 'chg': 12, 'paid': 12, 'due': 11, 'state': 14, 'tip': 40},
                      'D4', TAB_BLUE, note_h=92, hdr_h=48,
                      fmts={'no': '@', 'date': DATE_CN, 'fee': MONEY, 'price': MONEY, 'dd': DATE_CN})
    cg = lambda k: rng(CG, CGc[k], R0, CG1)
    for r in range(R0, DG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'OR({tr(c("no"))}<>"",{tr(c("cus"))}<>"")'
        calc_cell(ws, r, C['mode'], f'=IF({used},IF(代购方式=2,"差价","服务费"),"")', GEN)
        calc_cell(ws, r, C['frate'], f'=IF(AND({used},{c("mc")}=1),代购费率,"")', PCT1)
        calc_cell(ws, r, C['rate'], f'=IF({used},IF(一般纳税人=0,征收率,IF({c("mc")}=2,默认税率,代购服务税率)),"")', RATE)
        nd = tr(c('need'))
        st = tr(c('status'))
        prev = '0' if r == R0 else (f'SUMIFS(${C["chg"]}${R0}:{C["chg"]}{r - 1},${C["cus_i"]}${R0}:{C["cus_i"]}{r - 1},{c("cus_i")},'
                                    f'${C["ok"]}${R0}:{C["ok"]}{r - 1},1)')
        f = {
            'key': '=' + mkey(c('no')),
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${DG1},0)={i},1,0))',
            'date_u': date_u(c('date')),
            'cus_i': '=' + idx(c('cus'), '客户'),
            'bv': f'=IF(AND({c("key")}<>"",{c("first")}=1,{c("date_u")}>0,{c("cus_i")}>0),1,0)',
            'mc': '=' + code_of(c('mode'), DG_MODES),
            'fr_u': f'={pct(c("frate"))}',
            'rate_u': '=' + rate_of(c('rate')),
            'need_u': f'=IF({nd}="是",1,IF({nd}="否",0,IF({c("cus_i")}>0,INDEX(客户要票,{c("cus_i")}),0)))',
            'd_u': date_u(c('dd')),
            'tc': f'=SUMIFS({cg("amt_u")},{cg("dg_i")},{i},{cg("ok")},1)',
            'incf': (f'=IF(OR({c("ok")}=0,{st}="取消",{c("d_u")}<开账日),0,IF({c("mc")}=1,IF(ISNUMBER({c("fee")}),{c("fee")},'
                     f'ROUND({c("tc")}*{c("fr_u")},2)),IF(ISNUMBER({c("price")}),ROUND({c("price")}-{c("tc")},2),0)))'),
            'incn': f'=IF({c("incf")}=0,0,ROUND({c("incf")}/(1+N({c("rate_u")})),2))',
            'inct': f'=ROUND({c("incf")}-{c("incn")},2)',
            'i_as': f'=IF(AND({c("d_u")}>0,{c("d_u")}<=截止),{c("incf")},0)',
            'prev': f'={prev}',
            'ikey': f'=IF(AND({c("ok")}=1,{c("incf")}<>0),{c("d_u")}*{SKM}+{OFF_ORDER}+{i},0)',
            'ok': f'=IF(AND({c("bv")}=1,{c("err")}=0),1,0)',
            'cost': f'=IF({c("ok")}=0,"",SUMIFS({cg("amt_u")},{cg("dg_i")},{i},{cg("ok")},1,{cg("date_u")},"<="&截止))',
            'inc': f'=IF({c("ok")}=0,"",{c("i_as")})',
            'chg': f'=IF({c("ok")}=0,"",ROUND({c("cost")}+{c("inc")},2))',
            'paid': (f'=IF({c("ok")}=0,"",IF({c("chg")}<=0,0,ROUND(MAX(0,MIN({c("chg")},INDEX(客户代购可扣,{c("cus_i")})-{c("prev")})),2)))'),
            'due': f'=IF({c("ok")}=0,"",ROUND({c("chg")}-{c("paid")},2))',
            'state': (f'=IF({c("ok")}=0,"",IF({st}="取消","已取消",IF(AND({c("d_u")}>0,{c("d_u")}<=截止),"已交付"&IF({c("due")}>0.005,"，待客户补款",""),'
                      f'IF(N({c("cost")})<>0,"采购中","还没采购"))))'),
        }
        fee, price = c('fee'), c('price')
        f['tip'] = codechain([
            (f'{tr(c("no"))}=""', '没填代购单号'),
            (f'{c("first")}=0', '代购单号重复（只算第一个）'),
        ] + datechk(c('date'), c('date_u'), '没填下单日期') + [
            (f'{tr(c("cus"))}=""', '没填客户'),
            (f'{c("cus_i")}=0', '客户不在【客户】表（新客户先加进去）'),
            (f'{c("mc")}=0', '计费方式只选 服务费、差价'),
            (f'AND({tr(c("frate"))}<>"",NOT(ISNUMBER({c("frate")})))', '服务费率要填数字（3% 这样）'),
            (f'AND({tr(fee)}<>"",NOT(ISNUMBER({fee})))', '服务费金额要填数字'),
            (f'AND({tr(price)}<>"",NOT(ISNUMBER({price})))', '约定售价要填数字'),
            (f'AND({tr(c("rate"))}<>"",NOT(ISNUMBER({c("rate_u")})))', '收益税率要填数字（6% 这样）'),
            (f'AND({tr(c("dd"))}<>"",{c("d_u")}=0)', '交付日期不对（要填真的日期）'),
            (f'AND({st}<>"",{st}<>"取消")', '状态只填 取消（空着＝正常）'),
            (f'AND({nd}<>"",{nd}<>"是",{nd}<>"否")', '要发票填 是 或 否'),
            (f'AND({c("mc")}=2,NOT(ISNUMBER({price})))', '注意：差价方式没填约定售价（收益按 0 算）'),
            (f'AND({c("mc")}=1,ISNUMBER({price}))', '注意：服务费方式用不到约定售价（差价方式才用）'),
            (f'AND({c("mc")}=2,ISNUMBER({fee}))', '注意：差价方式用不到服务费金额'),
            (f'AND({c("d_u")}>0,{c("d_u")}<{c("date_u")})', '注意：交付日期早于下单日期'),
            (f'AND({c("d_u")}>0,{st}<>"取消",ABS({c("tc")})<0.005)', '注意：交付了还没有采购（【采购】的「代购单号」填这张单）'),
            (f'AND({st}="取消",ABS({c("tc")})>=0.005)', '注意：取消了还有代购采购（买了的钱照样算在客户的代购余款里）'),
            (f'{c("date_u")}<开账日', '（开账以前的代购单：开账以前的采购、收益不算，已经在客户的期初代购余款里）'),
        ], empty_if=f'AND({tr(c("no"))}="",{c("date")}="",{tr(c("cus"))}="",{tr(c("content"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DG_HIDDEN, {'key': None, 'date_u': DATE, 'fr_u': PCT1, 'rate_u': RATE, 'd_u': DATE, 'tc': MONEY, 'incf': MONEY,
                                    'incn': MONEY, 'inct': MONEY, 'i_as': MONEY, 'prev': MONEY, 'ikey': GEN, 'cost': MONEY, 'inc': MONEY,
                                    'chg': MONEY, 'paid': MONEY, 'due': MONEY, 'state': None})
    finish(ws, C, DG_HIDDEN, C['tip'], DG1, last)
    print_to_last(ws, [C['no'], C['date'], C['cus']], C['err'], last, DG1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{DG1}', warn=True)
    dv(ws, ','.join(DG_MODES), f'{C["mode"]}{R0}:{C["mode"]}{DG1}')
    dv(ws, '13%,6%,3%,1%', f'{C["rate"]}{R0}:{C["rate"]}{DG1}', stop=False)
    dv(ws, '取消', f'{C["status"]}{R0}:{C["status"]}{DG1}')
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{DG1}')
    cf_remind(ws, f'{C["due"]}{R0}:{C["due"]}{DG1}', f'N(${C["due"]}{R0})>0.005')


# ===================================================================== 库存调整
def build_tz(ws):
    C = TZc
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT, TZ_HIDDEN, TZ1, f'{CO} · 库存调整（盘点、损坏报废、其他出入库）',
                      '盘点：一个型号一行，数量填实盘数量（盘出来是 0 就填 0），右边自动算当时的账面数量和盘盈盘亏（按当时的平均成本记，盘点算在当天所有进出之后）。'
                      '损坏报废、其他出库（自用、样品、送人）：填正数，按平均成本出库。其他入库（不是买的，例如厂商送的、找到的）：填数量和金额（成本；空着按平均成本）。'
                      '盘盈盘亏、损坏报废、其他出入库都进利润表「盘点盘亏、损坏报废及其他出入库」。红字的行先不算，改好了就算。',
                      {'date': 15, 'typ': 9, 'model': 16, 'name': 18, 'qty': 11, 'amt': 13, 'note': 22, 'book': 11, 'diff': 13, 'tip': 40},
                      'D4', TAB_BLUE, note_h=64, hdr_h=48, fmts={'date': DATE_CN, 'model': '@', 'qty': QTY3, 'amt': MONEY})
    T = lambda k: f'${C[k]}${R0}:${C[k]}${TZ1}'
    cg = lambda k: rng(CG, CGc[k], R0, CG1)
    xs = lambda k: rng(XS, XSc[k], R0, XS1)
    for r in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        f = {
            'name': f'=IF({c("prod_i")}>0,INDEX(商品名,{c("prod_i")})&"","")',
            'date_u': date_u(c('date')),
            'tc': '=' + code_of(c('typ'), TZ_TYPES),
            'prod_i': '=' + midx(c('model'), '商品键'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'cq': f'=IF(AND({c("ok")}=1,{c("tc")}=1),{c("qty")},0)',
            'isck': f'=IF(AND({c("ok")}=1,{c("tc")}=1),1,0)',
            'key': (f'=IF({c("ok")}=1,{c("date_u")}*{KEYMUL}+CHOOSE({c("tc")},{",".join(str(TZ_ORDER[t]) for t in range(1, 5))})*{ORDMUL}'
                    f'+{i},"")'),
            'kp': (f'=IF({c("isck")}=1,_xlfn.MAXIFS({T("key")},{T("prod_i")},{c("prod_i")},{T("isck")},1,{T("key")},"<"&{c("key")}),"")'),
            'dqn': f'=IF({c("ok")}=0,0,IF(OR({c("tc")}=2,{c("tc")}=4),-{c("qty")},IF({c("tc")}=3,{c("qty")},0)))',
            'amt_u': f'=IF(AND({c("tc")}=3,ISNUMBER({c("amt")})),{c("amt")},"")',
        }
        p, k, lo = c('prod_i'), c('key'), f'N({c("kp")})'
        between = lambda rk: f'{rk},">"&{lo},{rk},"<"&{k}'
        moves = (f'SUMIFS({cg("qty")},{cg("prod_i")},{p},{cg("mv")},1,{between(cg("key"))})'
                 f'-SUMIFS({xs("qty")},{xs("prod_i")},{p},{xs("mv")},1,{between(xs("key"))})'
                 f'+SUMIFS({T("dqn")},{T("prod_i")},{p},{between(T("key"))})')
        base = f'IF({lo}>0,SUMIFS({T("cq")},{T("key")},{lo}),N(INDEX(商品期初,{p})))'
        f['book'] = f'=IF({c("isck")}=1,ROUND({base}+{moves},4),"")'
        f['diff'] = f'=IF({c("isck")}=1,ROUND({c("cq")}-{c("book")},4),"")'
        f['dq'] = f'=IF({c("ok")}=0,0,IF({c("tc")}=1,{c("diff")},{c("dqn")}))'
        t_, qn = tr(c('typ')), f'ISNUMBER({c("qty")})'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的库存填在【商品】期初）') + [
            (f'{t_}=""', '类型没选（盘点、损坏报废、其他入库、其他出库）'),
            (f'{c("tc")}=0', '类型只选 盘点、损坏报废、其他入库、其他出库'),
            (f'{tr(c("model"))}=""', '型号没填'),
            (f'{c("prod_i")}=0', '型号不在【商品】表'),
            (f'AND({c("tc")}=1,NOT({qn}))', '实盘数量没填（盘出来是 0 就填 0）'),
            (f'NOT({qn})', '数量没填'),
            (f'AND({c("tc")}=1,N({c("qty")})<0)', '实盘数量不能是负数'),
            (f'AND({c("tc")}<>1,N({c("qty")})<=0)', '数量填正数（损坏报废、出入库都填正数）'),
            (f'AND({c("tc")}=3,{c("amt")}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
            (f'AND({c("tc")}=3,N({c("amt")})<0)', '金额不能是负数'),
            (f'AND({c("tc")}<>3,{c("amt")}<>"")', '注意：金额只有其他入库才用（这一行按平均成本算）'),
        ], empty_if=f'AND({c("date")}="",{t_}="",{tr(c("model"))}="",{c("qty")}="",{c("amt")}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TZ_HIDDEN, {'name': None, 'date_u': DATE, 'cq': GEN, 'key': GEN, 'kp': GEN, 'book': QTY3, 'diff': QTY3,
                                    'dqn': GEN, 'dq': GEN, 'amt_u': MONEY})
    finish(ws, C, TZ_HIDDEN, C['tip'], TZ1, last)
    print_to_last(ws, [C['date'], C['typ'], C['model']], C['err'], last, TZ1)
    dv(ws, ','.join(TZ_TYPES), f'{C["typ"]}{R0}:{C["typ"]}{TZ1}')
    dv(ws, '=L_商品', f'{C["model"]}{R0}:{C["model"]}{TZ1}', warn=True)
