"""A101 entry book: 采购入库, 销售出库, 库存调整. Rows with a red tip do not count (fix them and they do); the hidden columns give
the report book everything it needs per row (有效, 动库存, 排序键, 基本单位数量, 成本／收入, 税额)."""
from ebase101 import *
from calc101 import esc, tr, idx, pct, rate_of


def _common(c, sheet_key, party, plist):
    """formulas every goods row has: 日期, 单位, 仓库, 商品, 换算"""
    return {
        'date_u': date_u(c('date')),
        sheet_key: '=' + idx(c(party), plist),
        'wh_i': f'=IF({tr(c("wh"))}="",IF(INDEX(仓库,1)<>"",1,0),{idx(c("wh"), "仓库")})',
        'prod_i': '=' + idx(c('prod'), '商品'),
        'fac': '=' + unit_fac(c('prod_i'), c('unit')),
    }


def _wh_checks(c):
    return [(f'AND({tr(c("wh"))}="",{c("wh_i")}=0)', '【基础资料】还没有仓库'),
            (f'{c("wh_i")}=0', '仓库不在【基础资料】的仓库表')]


# ===================================================================== 采购入库
def build_cg(ws):
    C = CGc
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 采购入库（一个商品一行）',
                      '买进来的货一个商品记一行：日期、单号、供应商、仓库（空着＝第一个）、商品。收粮的：称重数量（净重）填上，扣水%、扣杂%有就填，'
                      '结算数量（淡绿）＝称重×(1－扣水－扣杂)；不用扣的直接填结算数量。单位空着＝商品的基本单位（填吨、斤、袋……按【商品】的换算变成基本单位）。'
                      '金额（淡绿）＝结算数量×单价。发票类型（淡绿）按供应商带：专票（成本＝金额÷(1＋税率)，税额抵扣）、农产品收购发票（买价×扣除率 9% 抵扣）、'
                      '普票和无票（全额算成本）。运杂费（运费、装卸）算进这批货的成本；运杂费付给别人（物流公司、司机）的填「运杂费付给」，空着＝跟货款一起欠这个供应商。'
                      '退货给供应商：数量、金额填负数。商品空着、只填金额＝折让、扣款（不动库存，冲减营业成本）。付款在【资金台帐】记。红字的行先不算，改好了就算。',
                      {'date': 15, 'no': 11, 'sup': 13, 'wh': 9, 'prod': 16, 'wq': 10, 'dw': 7, 'di': 7, 'qty': 11, 'unit': 7, 'price': 9,
                       'amt': 12, 'kind': 13, 'rate': 8, 'fee': 10, 'fee_to': 11, 'note': 14, 'bq': 11, 'cost': 12, 'tax': 10, 'uc': 10,
                       'tip': 40},
                      'D4', TAB_BLUE, note_h=92, hdr_h=48,
                      fmts={'date': DATE_CN, 'wq': QTY3, 'dw': PCT1, 'di': PCT1, 'price': NUM4, 'fee': MONEY})
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        calc_cell(ws, r, C['qty'], f'=IF(ISNUMBER({c("wq")}),ROUND({c("wq")}*(1-{pct(c("dw"))}-{pct(c("di"))}),3),"")', QTY3)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        calc_cell(ws, r, C['kind'], f'=IF({c("sup_i")}>0,INDEX(供应商要票,{c("sup_i")})&"","")', GEN)
        calc_cell(ws, r, C['rate'], (f'=IF({c("kc")}=1,IF({c("prod_i")}>0,INDEX(商品税率,{c("prod_i")}),默认税率),'
                                     f'IF({c("kc")}=2,扣除率,""))'), RATE)
        f = _common(c, 'sup_i', 'sup', '供应商')
        f.update({
            'amt_u': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
            'kc': '=' + code_of(c('kind'), KINDS),
            'rate_u': '=' + rate_of(c('rate')),
            'fee_u': f'=IF(ISNUMBER({c("fee")}),{c("fee")},0)',
            'net': (f'=IF(一般纳税人=0,{c("amt_u")},IF({c("kc")}=1,ROUND({c("amt_u")}/(1+N({c("rate_u")})),2),'
                    f'IF({c("kc")}=2,ROUND({c("amt_u")}-ROUND({c("amt_u")}*N({c("rate_u")}),2),2),{c("amt_u")})))'),
            'fpi': f'=IF({tr(c("fee_to"))}="",{c("sup_i")},{idx(c("fee_to"), "供应商")})',
            'fpu': f'=IF({c("fpi")}=0,{c("sup_i")},{c("fpi")})',
            'own': f'=IF({c("ok")}=1,{c("amt_u")}+IF({c("fpu")}={c("sup_i")},{c("fee_u")},0),0)',
            'oth': f'=IF(AND({c("ok")}=1,{c("fpu")}<>{c("sup_i")}),{c("fee_u")},0)',
            'mv': f'=IF(AND({c("ok")}=1,{c("prod_i")}>0,N({c("bq")})<>0),1,0)',
            'key': f'=IF({c("mv")}=1,{c("date_u")}*{KEYMUL}+{ORDMUL}+{i},"")',
            'need': f'=IF(AND({c("ok")}=1,{c("kc")}>=1,{c("kc")}<=3),1,0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'bq': f'=IF(AND({c("prod_i")}>0,ISNUMBER({c("qty")}),{c("fac")}>0),ROUND({c("qty")}*{c("fac")},4),"")',
            'cost': f'=IF({c("ok")}=1,ROUND({c("net")}+{c("fee_u")},2),"")',
            'tax': f'=IF({c("ok")}=1,ROUND({c("amt_u")}-{c("net")},2),"")',
            'uc': f'=IF(AND({c("ok")}=1,N({c("bq")})<>0),ROUND({c("cost")}/{c("bq")},4),"")',
        })
        pd_, qn, an = tr(c('prod')), f'ISNUMBER({c("qty")})', f'ISNUMBER({c("amt")})'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的库存填在【商品】期初，欠款填在【供应商】期初）') + [
            (f'{tr(c("sup"))}=""', '供应商没填'),
            (f'{c("sup_i")}=0', '供应商不在【供应商】表'),
        ] + _wh_checks(c) + [
            (f'AND({pd_}<>"",{c("prod_i")}=0)', '商品不在【商品】表'),
            (f'AND({c("prod_i")}>0,NOT({qn}))', '有商品要填数量（称重数量或者结算数量）'),
            (f'AND({c("prod_i")}>0,{c("fac")}=0)', '单位不是这个商品的单位（看【商品】的基本单位、单位2、单位3）'),
            (f'AND({pd_}="",{qn})', '填了数量要选商品（只记金额的行，数量、单价空着）'),
            (f'AND({c("prod_i")}>0,NOT({an}))', '没有金额（填单价或者金额）'),
            (f'AND({pd_}="",N({c("amt")})=0,N({c("fee")})=0)', '没填金额'),
            (f'{c("kc")}=0', '发票类型只选 专票、农产品收购发票、普票、无票'),
            (f'AND(OR({c("kc")}=1,{c("kc")}=2),NOT(ISNUMBER({c("rate_u")})))', '税率不对（专票填票上的税率，农产品收购发票填扣除率 9%）'),
            (f'AND({c("fee")}<>"",NOT(ISNUMBER({c("fee")})))', '运杂费要填数字'),
            (f'AND({tr(c("fee_to"))}<>"",{c("fpi")}=0)', '运杂费付给的单位不在【供应商】表'),
            (f'AND({qn},ISNUMBER({c("price")}),{an},ABS(N({c("amt")})-ROUND(N({c("qty")})*N({c("price")}),2))>0.05)',
             '注意：金额≠数量×单价（金额是手填的？）'),
            (f'AND(ISNUMBER({c("wq")}),{qn},N({c("qty")})>N({c("wq")}))', '注意：结算数量比称重数量还多'),
            (f'AND(一般纳税人=0,OR({c("kc")}=1,{c("kc")}=2))', '注意：小规模纳税人不抵扣进项，按全额算成本'),
            (f'AND({c("prod_i")}>0,N({c("bq")})=0)', '注意：数量是 0（不动库存，金额算营业成本）'),
            (f'N({c("bq")})<0', '（退货给供应商：按退货金额冲减库存成本）'),
            (f'{pd_}=""', '（只记金额：不动库存，冲减或增加营业成本）'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("no"))}="",{tr(c("sup"))}="",{tr(c("wh"))}="",{pd_}="",{c("wq")}="",NOT({qn}),'
                     f'NOT({an}),{c("fee")}="",{tr(c("fee_to"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'date_u': DATE, 'fac': GEN, 'amt_u': MONEY, 'rate_u': RATE, 'net': MONEY, 'fee_u': MONEY,
                                    'own': MONEY, 'oth': MONEY, 'key': GEN, 'bq': QTY3, 'cost': MONEY, 'tax': MONEY, 'uc': NUM4})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup'], C['prod']], C['err'], last, CG1)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, '=L_供应商', f'{C["fee_to"]}{R0}:{C["fee_to"]}{CG1}', warn=True)
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{CG1}', warn=True)
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{CG1}', warn=True)
    dv(ws, UNITS, f'{C["unit"]}{R0}:{C["unit"]}{CG1}', stop=False)
    dv(ws, KIND_TXT, f'{C["kind"]}{R0}:{C["kind"]}{CG1}')
    dv(ws, '9%,13%,6%,3%,1%', f'{C["rate"]}{R0}:{C["rate"]}{CG1}', stop=False)


# ===================================================================== 销售出库
def build_xs(ws):
    C = XSc
    last = list_sheet(ws, XS_SPEC, C, XS_INPUT, XS_HIDDEN, XS1, f'{CO} · 销售出库（一个商品一行）',
                      '卖出去的货一个商品记一行：日期、单号、客户、仓库（空着＝第一个）、商品、数量、单位（空着＝基本单位，填吨、斤、袋……自动换算）。'
                      '单价（淡绿）＝【商品】的参考售价（按单位换算，可以改），金额（淡绿）＝数量×单价，可以直接改。税率（淡绿）按商品（小规模按征收率）。'
                      '要发票空着＝按【客户】的设置。客户退货：数量填负数（按当时的平均成本退回库存）。商品空着、只填金额＝折让（负数）、代收运费等'
                      '（不动库存，算营业收入）。成本按移动加权平均在报表本算（库存流水、销售毛利）。收款在【资金台帐】记。零售散客可以一天一个商品记一行。'
                      '红字的行先不算，改好了就算。',
                      {'date': 15, 'no': 11, 'cus': 14, 'wh': 9, 'prod': 18, 'qty': 10, 'unit': 7, 'price': 10, 'amt': 12, 'rate': 7,
                       'need': 8, 'note': 16, 'bq': 11, 'net': 12, 'tax': 10, 'tip': 40},
                      'D4', TAB_BLUE, note_h=80, hdr_h=48, fmts={'date': DATE_CN, 'qty': QTY3})
    for r in range(R0, XS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'OR({tr(c("cus"))}<>"",{tr(c("prod"))}<>"")'
        calc_cell(ws, r, C['price'], (f'=IF(AND({c("prod_i")}>0,{c("fac")}>0),IF(ISNUMBER(INDEX(商品售价,{c("prod_i")})),'
                                      f'ROUND(INDEX(商品售价,{c("prod_i")})*{c("fac")},4),""),"")'), NUM4)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        calc_cell(ws, r, C['rate'], f'=IF({used},IF(一般纳税人=0,征收率,IF({c("prod_i")}>0,INDEX(商品税率,{c("prod_i")}),默认税率)),"")', RATE)
        f = _common(c, 'cus_i', 'cus', '客户')
        nd = tr(c('need'))
        f.update({
            'amt_u': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
            'rate_u': '=' + rate_of(c('rate')),
            'need_u': f'=IF({nd}="是",1,IF({nd}="否",0,IF({c("cus_i")}>0,INDEX(客户要票,{c("cus_i")}),0)))',
            'mv': f'=IF(AND({c("ok")}=1,{c("prod_i")}>0,N({c("bq")})<>0),1,0)',
            'key': f'=IF({c("mv")}=1,{c("date_u")}*{KEYMUL}+{3 * ORDMUL}+{i},"")',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'bq': f'=IF(AND({c("prod_i")}>0,ISNUMBER({c("qty")}),{c("fac")}>0),ROUND({c("qty")}*{c("fac")},4),"")',
            'net': f'=IF({c("ok")}=1,ROUND({c("amt_u")}/(1+N({c("rate_u")})),2),"")',
            'tax': f'=IF({c("ok")}=1,ROUND({c("amt_u")}-{c("net")},2),"")',
        })
        pd_, qn, an = tr(c('prod')), f'ISNUMBER({c("qty")})', f'ISNUMBER({c("amt")})'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的欠款填在【客户】期初）') + [
            (f'{tr(c("cus"))}=""', '客户没填'),
            (f'{c("cus_i")}=0', '客户不在【客户】表'),
        ] + _wh_checks(c) + [
            (f'AND({pd_}<>"",{c("prod_i")}=0)', '商品不在【商品】表'),
            (f'AND({c("prod_i")}>0,NOT({qn}))', '有商品要填数量'),
            (f'AND({c("prod_i")}>0,{c("fac")}=0)', '单位不是这个商品的单位（看【商品】的基本单位、单位2、单位3）'),
            (f'AND({pd_}="",{qn})', '填了数量要选商品（只记金额的行，数量、单价空着）'),
            (f'AND({c("prod_i")}>0,NOT({an}))', '没有金额（填单价或者金额）'),
            (f'AND({pd_}="",N({c("amt")})=0)', '没填金额'),
            (f'NOT(ISNUMBER({c("rate_u")}))', '税率要填数字（9% 这样）'),
            (f'AND({nd}<>"",{nd}<>"是",{nd}<>"否")', '要发票填 是 或 否'),
            (f'AND({qn},ISNUMBER({c("price")}),{an},ABS(N({c("amt")})-ROUND(N({c("qty")})*N({c("price")}),2))>0.05)',
             '注意：金额≠数量×单价（金额是手填的？）'),
            (f'AND({c("prod_i")}>0,N({c("bq")})=0)', '注意：数量是 0（不动库存，金额算营业收入）'),
            (f'N({c("bq")})<0', '（客户退货：按当时的平均成本退回库存）'),
            (f'{pd_}=""', '（只记金额：不动库存，算营业收入）'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("no"))}="",{tr(c("cus"))}="",{tr(c("wh"))}="",{pd_}="",NOT({qn}),NOT({an}),'
                     f'{nd}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, XS_HIDDEN, {'date_u': DATE, 'fac': GEN, 'amt_u': MONEY, 'rate_u': RATE, 'key': GEN, 'bq': QTY3, 'net': MONEY,
                                    'tax': MONEY})
    finish(ws, C, XS_HIDDEN, C['tip'], XS1, last)
    print_to_last(ws, [C['date'], C['cus'], C['prod']], C['err'], last, XS1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{XS1}', warn=True)
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{XS1}', warn=True)
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{XS1}', warn=True)
    dv(ws, UNITS, f'{C["unit"]}{R0}:{C["unit"]}{XS1}', stop=False)
    dv(ws, '9%,13%,6%,3%,1%,0%', f'{C["rate"]}{R0}:{C["rate"]}{XS1}', stop=False)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{XS1}')


# ===================================================================== 库存调整
def build_tz(ws):
    C = TZc
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT, TZ_HIDDEN, TZ1, f'{CO} · 库存调整（盘点、损耗、调拨、其他出入库）',
                      '盘点：一个仓库一个商品一行，数量填实盘数量（盘出来是 0 就填 0），右边自动算这个仓库当时的账面数量和盘盈盘亏（按当时的平均成本记，'
                      '盘点算在当天所有进出之后）。损耗（晾晒、霉变、破损、短少）、其他出库（自用、送人）：填正数，按平均成本出库。'
                      '其他入库（不是买的，例如赠送、找到的）：填数量和金额（成本；空着按平均成本）。调拨：从「仓库」调到「调入仓库」，只挪仓库、不影响成本。'
                      '盘盈盘亏、损耗、其他出入库都进利润表「库存盘亏、损耗及其他出入库」。红字的行先不算，改好了就算。',
                      {'date': 15, 'typ': 9, 'wh': 11, 'prod': 18, 'qty': 11, 'unit': 7, 'amt': 13, 'wh2': 11, 'note': 22, 'bq': 11,
                       'book': 13, 'diff': 14, 'tip': 40},
                      'D4', TAB_BLUE, note_h=72, hdr_h=48, fmts={'date': DATE_CN, 'qty': QTY3, 'amt': MONEY})
    T = lambda k: f'${C[k]}${R0}:${C[k]}${TZ1}'
    cg = lambda k: rng(CG, CGc[k], R0, CG1)
    xs = lambda k: rng(XS, XSc[k], R0, XS1)
    for r in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        f = {
            'date_u': date_u(c('date')),
            'tc': '=' + code_of(c('typ'), TZ_TYPES),
            'wh_i': f'=IF({tr(c("wh"))}="",IF(INDEX(仓库,1)<>"",1,0),{idx(c("wh"), "仓库")})',
            'wh2_i': '=' + idx(c('wh2'), '仓库'),
            'prod_i': '=' + idx(c('prod'), '商品'),
            'fac': '=' + unit_fac(c('prod_i'), c('unit')),
            'bq': f'=IF(AND({c("prod_i")}>0,ISNUMBER({c("qty")}),{c("fac")}>0),ROUND({c("qty")}*{c("fac")},4),"")',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("err")}=0),1,0)',
            'dqn': f'=IF({c("ok")}=0,0,IF(OR({c("tc")}=2,{c("tc")}=3,{c("tc")}=5),-{c("bq")},IF({c("tc")}=4,{c("bq")},0)))',
            'q2': f'=IF(AND({c("ok")}=1,{c("tc")}=3),{c("bq")},0)',
            'cq': f'=IF(AND({c("ok")}=1,{c("tc")}=1),{c("bq")},0)',
            'isck': f'=IF(AND({c("ok")}=1,{c("tc")}=1),1,0)',
            'key': (f'=IF({c("ok")}=1,{c("date_u")}*{KEYMUL}+CHOOSE({c("tc")},{",".join(str(TZ_ORDER[t]) for t in range(1, 6))})*{ORDMUL}'
                    f'+{i},"")'),
            'kp': (f'=IF({c("isck")}=1,_xlfn.MAXIFS({T("key")},{T("prod_i")},{c("prod_i")},{T("wh_i")},{c("wh_i")},{T("isck")},1,'
                   f'{T("key")},"<"&{c("key")}),"")'),
            'amt_u': f'=IF(AND({c("tc")}=4,ISNUMBER({c("amt")})),{c("amt")},"")',
        }
        p, w, k, lo = c('prod_i'), c('wh_i'), c('key'), f'N({c("kp")})'
        between = lambda rk: f'{rk},">"&{lo},{rk},"<"&{k}'
        moves = (f'SUMIFS({cg("bq")},{cg("prod_i")},{p},{cg("wh_i")},{w},{between(cg("key"))})'
                 f'-SUMIFS({xs("bq")},{xs("prod_i")},{p},{xs("wh_i")},{w},{between(xs("key"))})'
                 f'+SUMIFS({T("dqn")},{T("prod_i")},{p},{T("wh_i")},{w},{between(T("key"))})'
                 f'+SUMIFS({T("q2")},{T("prod_i")},{p},{T("wh2_i")},{w},{between(T("key"))})')
        base = f'IF({lo}>0,SUMIFS({T("cq")},{T("key")},{lo}),IF(INDEX(商品期初仓库,{p})={w},N(INDEX(商品期初,{p})),0))'
        f['book'] = f'=IF({c("isck")}=1,ROUND({base}+{moves},4),"")'
        f['diff'] = f'=IF({c("isck")}=1,ROUND({c("cq")}-{c("book")},4),"")'
        f['dqw'] = f'=IF({c("ok")}=0,0,{c("dqn")}+IF({c("isck")}=1,{c("diff")},0))'
        f['dq'] = (f'=IF({c("ok")}=0,0,IF({c("tc")}=1,{c("diff")},IF(OR({c("tc")}=2,{c("tc")}=5),-{c("bq")},'
                   f'IF({c("tc")}=4,{c("bq")},0))))')
        t_, qn = tr(c('typ')), f'ISNUMBER({c("qty")})'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的库存填在【商品】期初）') + [
            (f'{t_}=""', '类型没选（盘点、损耗、调拨、其他入库、其他出库）'),
            (f'{c("tc")}=0', '类型只选 盘点、损耗、调拨、其他入库、其他出库'),
        ] + [(x.replace('wh_i', 'wh_i'), m) for x, m in _wh_checks(c)] + [
            (f'{tr(c("prod"))}=""', '商品没填'),
            (f'{c("prod_i")}=0', '商品不在【商品】表'),
            (f'AND({c("tc")}=1,NOT({qn}))', '实盘数量没填（盘出来是 0 就填 0）'),
            (f'NOT({qn})', '数量没填'),
            (f'{c("fac")}=0', '单位不是这个商品的单位（看【商品】的基本单位、单位2、单位3）'),
            (f'AND({c("tc")}=1,N({c("qty")})<0)', '实盘数量不能是负数'),
            (f'AND({c("tc")}<>1,N({c("qty")})<=0)', '数量填正数（损耗、调拨、出入库都填正数）'),
            (f'AND({c("tc")}=3,{tr(c("wh2"))}="")', '调拨要填调入仓库'),
            (f'AND({c("tc")}=3,{c("wh2_i")}=0)', '调入仓库不在【基础资料】的仓库表'),
            (f'AND({c("tc")}=3,{c("wh2_i")}={c("wh_i")})', '调入仓库跟调出仓库一样'),
            (f'AND({c("tc")}=4,{c("amt")}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
            (f'AND({c("tc")}=4,N({c("amt")})<0)', '金额不能是负数'),
            (f'AND({c("tc")}<>3,{tr(c("wh2"))}<>"")', '注意：只有调拨才填调入仓库（这一行用不到）'),
            (f'AND({c("tc")}<>4,{c("amt")}<>"")', '注意：金额只有其他入库才用（这一行按平均成本算）'),
            (f'{c("tc")}=3', '（调拨：只在仓库之间挪，不影响成本）'),
        ], empty_if=(f'AND({c("date")}="",{t_}="",{tr(c("wh"))}="",{tr(c("prod"))}="",{c("qty")}="",{c("amt")}="",'
                     f'{tr(c("wh2"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TZ_HIDDEN, {'date_u': DATE, 'fac': GEN, 'bq': QTY3, 'dqn': GEN, 'q2': GEN, 'cq': GEN, 'key': GEN, 'kp': GEN,
                                    'book': QTY3, 'diff': QTY3, 'dqw': GEN, 'dq': GEN, 'amt_u': MONEY})
    finish(ws, C, TZ_HIDDEN, C['tip'], TZ1, last)
    print_to_last(ws, [C['date'], C['typ'], C['prod']], C['err'], last, TZ1)
    dv(ws, ','.join(TZ_TYPES), f'{C["typ"]}{R0}:{C["typ"]}{TZ1}')
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{TZ1}', warn=True)
    dv(ws, '=L_仓库', f'{C["wh2"]}{R0}:{C["wh2"]}{TZ1}', warn=True)
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{TZ1}', warn=True)
    dv(ws, UNITS, f'{C["unit"]}{R0}:{C["unit"]}{TZ1}', stop=False)
