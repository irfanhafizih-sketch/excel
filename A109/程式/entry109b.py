"""A109 entry book, part 2: 销售汇总 (原币, 每家店按日／周／月一行), 销售出库 (按 SKU；ERP、平台导出整张贴), 平台账单 (手填),
账单导入 (平台资金流水整张贴，按关键词分类)."""
from ebase109 import *


# ===================================================================== 销售汇总
def build_xs(ws):
    C = XSc
    last = list_sheet(ws, XS_SPEC, C, XS_INPUT + XS_CALC, XS_HIDDEN, XS1, f'{CO} · 销售汇总（每家店按日、按周或按月一行；金额是店铺币种的原币）',
                      '每家店按日或按月汇总一行（店铺后台、ERP 的报表抄过来），不用一单一行：按月汇总的日期填那个月最后一天。金额都是这家店的币种（跨境店铺填美元、'
                      '林吉特…，报表按【月度汇率】那个月的记账汇率折成人民币）。销售额＝成交金额，优惠折扣＝商家自己出的券、满减（平台补贴不算），退款＝退货退款、仅退款；'
                      '净销售额（灰）＝销售额－优惠－退款，就是收入。平台扣点（淡绿）＝净销售额×扣点率，平台实际扣的不一样就直接改填。推广费、快递物流费、其他费用'
                      '（包材、运费险…）是这家店的费用，付钱时资金台帐记「店铺费用结算」。出库数量记在【销售出库】（按 SKU）。最多 6000 行，不要在中间插行。',
                      {'date': 16, 'store': 16, 'orders': 8, 'pcs': 8, 'gmv': 13, 'disc': 11, 'refund': 11, 'net': 13, 'fee': 12, 'ad': 12,
                       'ship': 11, 'oth': 11, 'cur': 6, 'note': 14, 'tip': 40},
                      'C4', TAB_BLUE, note_h=104, hdr_h=60, fmts={'date': DATE_CN, 'orders': GEN, 'pcs': GEN, 'gmv': MONEY, 'disc': MONEY,
                                                        'refund': MONEY, 'ad': MONEY, 'ship': MONEY, 'oth': MONEY})
    for r in range(R0, XS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        s = c('s_i')
        calc_cell(ws, r, C['fee'], f'=IF(OR({c("net")}="",{s}=0),"",ROUND({c("net")}*INDEX(店铺扣点,{s}),2))', MONEY)
        nums = (c('orders'), c('pcs'), c('gmv'), c('disc'), c('refund'), c('fee'), c('ad'), c('ship'), c('oth'))
        has = 'OR(' + ','.join(f'N({x})<>0' for x in nums[2:]) + ')'
        cr = lambda k: f'IF({c("ok")}=1,ROUND(N({c(k)})*{c("rate")},2),0)'
        f = {
            'net': (f'=IF(AND({tr(c("gmv"))}="",{tr(c("disc"))}="",{tr(c("refund"))}=""),"",'
                    f'ROUND(N({c("gmv")})-N({c("disc")})-N({c("refund")}),2))'),
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            's_i': '=' + idx(c('store'), '店铺'),
            'co_i': f'=IF({s}=0,0,INDEX(店铺主体序,{s}))',
            'cur_i': f'=IF({s}=0,0,INDEX(店铺币种序,{s}))',
            'cur': f'=IF(OR({s}=0,{c("cur_i")}=0),"",INDEX(币种代码,{c("cur_i")})&"")',
            'mr': f'=IF(AND({c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON}),{mon(c("date_u"), "开账日")},0)',
            'rate': f'=IF(OR({c("mr")}=0,{c("cur_i")}=0),0,{rate_at(c("mr"), c("cur_i"))})',
            'ok': f'=IF(AND({c("mr")}>0,{c("err")}=0,{has}),1,0)',
            'mi': f'=IF({c("ok")}=1,{c("mr")},0)',
            'smk': f'=IF({c("ok")}=1,{s}*1000+{c("mi")},0)',
            'c_net': '=' + cr('net'), 'c_fee': '=' + cr('fee'), 'c_ad': '=' + cr('ad'), 'c_ship': '=' + cr('ship'), 'c_oth': '=' + cr('oth'),
            'due': f'=IF({c("ok")}=1,N({c("net")})-N({c("fee")}),0)',
            'c_due': f'={c("c_net")}-{c("c_fee")}',
            'c_pl': f'={c("c_net")}-{c("c_fee")}-{c("c_ad")}-{c("c_ship")}-{c("c_oth")}',
            'c_sf': f'={c("c_ad")}+{c("c_ship")}+{c("c_oth")}',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天平台还没结的填在【店铺】期初未结算）') + [
            (f'{tr(c("store"))}=""', '没填店铺'),
            (f'{s}=0', '店铺不在【店铺】表'),
            (f'INDEX(店铺有效,{s})=0', '【店铺】表这家店那一行有问题（看那边的红字）'),
            (f'NOT({numok(*nums)})', '金额、数量要填数字'),
            (f'NOT({has})', '没填金额'),
            (f'AND({c("cur_i")}>1,{c("rate")}=0)', NO_RATE),
            (f'N({c("disc")})+N({c("refund")})>N({c("gmv")})', '注意：优惠、退款比销售额还多'),
            (f'AND(N({c("net")})>0,N({c("fee")})>N({c("net")}))', '注意：平台扣点比净销售额还多'),
            (f'{tr("INDEX(" + rng(DP, DPc["state"], R0, DP1) + "," + s + ")")}="停用"', '注意：这家店已经停用'),
            (f'AND(ISNUMBER(INDEX({rng(DP, DPc["opend"], R0, DP1)},{s})),{c("date_u")}<INDEX({rng(DP, DPc["opend"], R0, DP1)},{s}))',
             '注意：日期早于这家店的开店日期'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("store"))}="",' + ','.join(f'{tr(x)}=""' for x in nums if x != c('fee')) + ')'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, XS_HIDDEN, {'net': MONEY, 'cur': None, 'date_u': DATE, 'rate': FX, 'c_net': MONEY, 'c_fee': MONEY, 'c_ad': MONEY,
                                     'c_ship': MONEY, 'c_oth': MONEY, 'due': MONEY, 'c_due': MONEY, 'c_pl': MONEY, 'c_sf': MONEY})
    finish(ws, C, XS_HIDDEN, C['tip'], XS1, last)
    print_to_last(ws, [C['date'], C['store'], C['gmv']], C['err'], last, XS1)
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{XS1}', warn=True)


# ===================================================================== 销售出库（贴上）
def build_ck(ws):
    C, H = CKc, CKh
    P = paste_sheet(ws, C, H, CK_HSPEC, CK_HDR, CK_ANCHORS, CK_LAST, CK_MISS, CK1, N_HDR_CK, CK_SPEC, CK_SHOW, CK_INPUT,
                    f'{CO} · 销售出库（按 SKU；ERP、平台的商品销售／出库导出整张贴在 A4，往下接着贴；也可以照第 4 行的表头手填）',
                    '一行一个 SKU 的出库：ERP、平台导出的商品销售明细（或出库单）从 A4 开始整张贴（标题、表头、合计一起贴也可以），下一次接着往下贴；第 4 行是我们自己的表头，'
                    '也可以在下面照着手填。每一批按表头认栏位（SKU编码／商家编码／货号…、商品名称、出库数量／发货数量／销量…、退货数量、日期、店铺、仓库）；'
                    'SKU 先按编码（含【商品】的别名编码）对，对不上再按商品名称。导出没有店铺、日期、仓库栏的，在右边「店铺」「日期」「仓库」填这一批的（填在表头那一行'
                    '或第一行，往下沿用到下一个表头）；仓库都没有＝店铺的发货仓库。同一家店、同一天、同一个 SKU 第二次贴的整批不算（灰字）。成本按每个 SKU 每月加权平均自动算。',
                    {'st_in': 13, 'd_in': 12, 'w_in': 11, 'code_x': 13, 'name_x': 18, 'st_x': 15, 'date': 12, 'wh_x': 11, 'qn': 9, 'use': 5, 'tip': 50},
                    prefill=CK_PREFILL)
    for r in range(R0, CK1 + 1):
        inp(ws, r, C['st_in'])
        inp(ws, r, C['d_in'], None, DATE)
        inp(ws, r, C['w_in'])
        g = lambda k: P.g(k, r)
        v = lambda k: P.v(k, r)
        t = lambda k: P.t(k, r)
        d0 = f'AND({P.data(r)},COUNTA({P.row(r)})>0)'
        f = P.base(r)
        f.update({
            'st_c': P.carry('st_c', 'st_in', r), 'd_c': P.carry('d_c', 'd_in', r, date=True), 'w_c': P.carry('w_c', 'w_in', r),
            'code': f'=IF({d0},{t("sku")},"")',
            'pname': f'=IF({d0},{t("name")},"")',
            'q': f'=IF({d0},{num(v("qty"))},0)',
            'r': f'=IF({d0},ABS({num(v("ret"))}),0)',
            'nok': f'=IF({d0},IF(AND({isnumtxt(v("qty"))},{isnumtxt(v("ret"))}),1,0),1)',
            'stn': f'=IF({d0},IF({t("store")}<>"",{t("store")},{g("st_c")}),"")',
            'd_raw': f'=IF({d0},IF(ISNUMBER({v("date")}),{v("date")},{t("date")}),"")',
        })
        has_sku = f'OR({g("code")}<>"",{g("pname")}<>"")'
        f.update({
            'date': f'=IF(NOT({d0}),"",IF({g("d_raw")}<>"",{datev(g("d_raw"))},IF(ISNUMBER({g("d_c")}),{g("d_c")},"")))',
            'st': f'=IF({g("stn")}="",0,IFERROR(MATCH({esc(g("stn"))},店铺,0),0))',
            'sku': f'=IF(AND({d0},{has_sku}),{sku_of(g("code"), g("pname"))},0)',
            'wtx': f'=IF({d0},IF({t("wh")}<>"",{t("wh")},{g("w_c")}),"")',
        })
        sw = f'INDEX(店铺仓库序,MAX(1,{g("st")}))'
        dflt = f'IF(INDEX(仓库,1)&""<>"",1,0)'
        f.update({
            'wh': (f'=IF(NOT(AND({d0},{has_sku})),0,IF({g("wtx")}<>"",IFERROR(MATCH({esc(g("wtx"))},仓库,0),0),'
                   f'IF(AND({g("st")}>0,{sw}>0),{sw},{dflt})))'),
            'co_i': f'=IF({g("st")}>0,INDEX(店铺主体序,{g("st")}),0)',
            'wco_i': f'=IF({g("wh")}>0,INDEX(仓库主体序,{g("wh")}),0)',
            'key': f'=IF(AND({d0},{g("st")}>0,{g("sku")}>0,ISNUMBER({g("date")})),{g("st")}*1000000000+{g("date")}*1000+{g("sku")},0)',
        })
        md = mon(g('date'), '开账日')
        ok_all = (f'AND({has_sku},{g("nok")}=1,OR({g("q")}<>0,{g("r")}<>0),{g("date")}>=开账日,{md}<={N_MON},{sv(g("st"))},'
                  f'{kv(g("sku"))},{g("wh")}>0,{g("wco_i")}>0,{P.first(r)})')
        f.update({
            'use': f'=IF(NOT({d0}),0,IF(NOT(ISNUMBER({g("date")})),0,IF({ok_all},1,0)))',
            'mi': f'=IF({g("use")}=1,{md},0)',
            'pk': f'=IF({g("use")}=1,{g("sku")}*1000+{g("mi")},0)',
            'wk': f'=IF({g("use")}=1,{g("sku")}*100+{g("wh")},0)',
            'smk': f'=IF({g("use")}=1,{g("st")}*1000+{g("mi")},0)',
            'qn': f'=IF(AND({d0},{has_sku}),{g("q")}-{g("r")},"")',
            'code_x': f'=IF({g("sku")}>0,INDEX(商品编码,{g("sku")})&"",IF({d0},{g("code")},""))',
            'name_x': f'=IF({g("sku")}>0,INDEX(商品名称,{g("sku")})&"",IF({d0},{g("pname")},""))',
            'st_x': f'=IF({g("st")}>0,INDEX(店铺,{g("st")})&"",IF({d0},{g("stn")},""))',
            'wh_x': f'=IF({g("wh")}>0,INDEX(仓库,{g("wh")})&"",IF(AND({d0},{has_sku}),{g("wtx")},""))',
        })
        state = f'TRIM(INDEX({rng(DP, DPc["state"], R0, DP1)},MAX(1,{g("st")}))&"")'
        f['tip'] = codechain(P.head_tips(r) + [
            (f'NOT({has_sku})', '（没有 SKU 的行：标题、空行等，不算）'),
            (f'{g("nok")}=0', '数量认不出来（要是数字；这行不算）'),
            (f'AND({g("q")}=0,{g("r")}=0)', '（没有数量的行，不算）'),
            (f'AND({g("d_raw")}="",NOT(ISNUMBER({g("d_c")})),NOT({P.has("date", r)}))', '导出没有日期栏：在右边「日期」填这一批的日期（这行不算）'),
            (f'AND({g("d_raw")}<>"",NOT(ISNUMBER({g("date")})))', '日期认不出来（要像 2026-01-05 这样；这行不算）'),
            (f'NOT(ISNUMBER({g("date")}))', '没有日期（这行不算）'),
            (f'{g("date")}<开账日', '（开账以前的，不算：开账那天的库存在【库存调整】填期初）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'AND({g("stn")}="",NOT({P.has("store", r)}))', '导出没有店铺栏：在右边「店铺」填这一批是哪家店（这行不算）'),
            (f'{g("stn")}=""', '没有店铺（这行不算）'),
            (f'{g("st")}=0', '店铺认不出来：不在【店铺】表（这行不算）'),
            (f'NOT({sv(g("st"))})', '【店铺】表这家店那一行有问题（这行不算）'),
            (f'{g("sku")}=0', 'SKU 认不出来：编码、别名、商品名称都不在【商品】表（这行不算）'),
            (f'NOT({kv(g("sku"))})', '【商品】表这个 SKU 那一行有问题（这行不算）'),
            (f'AND({g("wtx")}<>"",{g("wh")}=0)', '仓库认不出来：不在【基础资料】③ 仓库（这行不算）'),
            (f'{g("wh")}=0', '【基础资料】还没有仓库'),
            (f'{g("wco_i")}=0', '这个仓库没设所属主体（【基础资料】③）'),
            (f'NOT({P.first(r)})', '（同一家店、同一天、同一个 SKU 上面另一批已经贴过，这行不算）'),
            (f'{g("q")}-{g("r")}<0', '注意：退货比出库多（净出库是负数）'),
            (f'{state}="停用"', '注意：这家店已经停用'),
        ], empty_if=f'AND(COUNTA({P.row(r)})=0,{tr(g("st_in"))}="",{g("d_in")}="",{tr(g("w_in"))}="")')
        fm = {'st_c': None, 'd_c': DATE, 'w_c': None, 'code': None, 'pname': None, 'q': GEN, 'r': GEN, 'stn': None, 'd_raw': None,
              'date': DATE, 'wtx': None, 'key': '0', 'qn': GEN, 'code_x': None, 'name_x': None, 'st_x': None, 'wh_x': None, 'use': USE_FMT,
              'tip': None}
        for k, val in f.items():
            if k in CK_SHOW:
                auto(ws, r, C[k], val, fm.get(k))
            else:
                helper(ws, r, C[k], val, fm.get(k, INT))
    tip_rules(ws, C['tip'], R0, CK1)
    dv(ws, '=L_店铺', f'{C["st_in"]}{R0}:{C["st_in"]}{CK1}', warn=True)
    dv(ws, '=L_仓库', f'{C["w_in"]}{R0}:{C["w_in"]}{CK1}', warn=True)


# ===================================================================== 平台账单
def build_zd(ws):
    C = ZDc
    last = list_sheet(ws, ZD_SPEC, C, ZD_INPUT, ZD_HIDDEN, ZD1, f'{CO} · 平台账单（手填：店铺结算账户（钱包）的流水，按日或按月汇总一行；原币）',
                      '照平台的账单／资金流水按日或按月汇总一行（金额是店铺币种的原币）：结算货款＝订单结算进钱包的（扣费以前），平台扣费＝佣金、技术服务费，'
                      '售后退款＝结算以后又退给买家、从钱包扣回的，推广充值／扣费＝从钱包付的推广费、快递费（销售汇总记了消耗的），其他扣款（罚款、违约金、运费险）、'
                      '其他收入（平台补贴、奖励、赔付）直接算利润，保证金：交进去填正数、退回来填负数。钱包变动（灰）自动记在这家店的结算账户上。结算净额（结算货款－'
                      '平台扣费－售后退款）冲应收平台款（未结算）。钱包提现到银行在资金台帐记一行内部转账（不要记在这里）。平台的资金流水能导出的，直接贴【账单导入】'
                      '（一家店一个月只用一种：两边都有会算两次，橙色提醒）。',
                      {'date': 16, 'store': 16, 'settle': 13, 'pfee': 12, 'refund': 11, 'adpay': 13, 'pen': 12, 'pinc': 12, 'dep': 12,
                       'wchg': 13, 'wallet': 14, 'cur': 6, 'note': 14, 'tip': 40},
                      'C4', TAB_BLUE, note_h=104, hdr_h=60, fmts=dict({'date': DATE_CN}, **{k: MONEY for k in ZD_MONEY}))
    for r in range(R0, ZD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        s = c('s_i')
        nums = [c(k) for k in ZD_MONEY]
        has = 'OR(' + ','.join(f'N({x})<>0' for x in nums) + ')'
        cr = lambda k: f'IF({c("ok")}=1,ROUND(N({c(k)})*{c("rate")},2),0)'
        f = {
            'wchg': (f'=IF(AND({",".join(tr(x) + chr(61) + chr(34) * 2 for x in nums)}),"",ROUND(N({c("settle")})-N({c("pfee")})'
                     f'-N({c("refund")})-N({c("adpay")})-N({c("pen")})+N({c("pinc")})-N({c("dep")}),2))'),
            'wallet': f'=IF({s}=0,"",IF({c("acc_i")}=0,"（没设）",INDEX(账户,{c("acc_i")})&""))',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            's_i': '=' + idx(c('store'), '店铺'),
            'co_i': f'=IF({s}=0,0,INDEX(店铺主体序,{s}))',
            'acc_i': f'=IF({s}=0,0,INDEX(店铺钱包序,{s}))',
            'aco_i': f'=IF({c("acc_i")}=0,0,INDEX(账户主体序,{c("acc_i")}))',
            'cur_i': f'=IF({s}=0,0,INDEX(店铺币种序,{s}))',
            'cur': f'=IF(OR({s}=0,{c("cur_i")}=0),"",INDEX(币种代码,{c("cur_i")})&"")',
            'mr': (f'=IF(AND({c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON},{s}>0,{has}),'
                   f'{mon(c("date_u"), "开账日")},0)'),
            'rate': f'=IF(OR({c("mr")}=0,{c("cur_i")}=0),0,{rate_at(c("mr"), c("cur_i"))})',
            'ok': f'=IF(AND({c("mr")}>0,{c("err")}=0),1,0)',
            'mi': f'=IF({c("ok")}=1,{c("mr")},0)',
            'smk': f'=IF({c("ok")}=1,{s}*1000+{c("mi")},0)',
            'snet': f'=IF({c("ok")}=1,ROUND(N({c("settle")})-N({c("pfee")})-N({c("refund")}),2),0)',
            'wv': f'=IF({c("ok")}=1,N({c("wchg")}),0)',
        }
        for k in ZD_MONEY:
            f['c_' + k] = '=' + cr(k)
        f['c_snet'] = f'={c("c_settle")}-{c("c_pfee")}-{c("c_refund")}'
        f['c_wchg'] = f'={c("c_settle")}-{c("c_pfee")}-{c("c_refund")}-{c("c_adpay")}-{c("c_pen")}+{c("c_pinc")}-{c("c_dep")}'
        f['c_pl'] = f'={c("c_pinc")}-{c("c_pen")}'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的钱包余额填在【基础资料】⑥ 期初余额）') + [
            (f'{tr(c("store"))}=""', '没填店铺'),
            (f'{s}=0', '店铺不在【店铺】表'),
            (f'INDEX(店铺有效,{s})=0', '【店铺】表这家店那一行有问题（看那边的红字）'),
            (f'{c("acc_i")}=0', '这家店没设结算账户：先到【店铺】填（回款直接进银行的，在资金台帐记「店铺回款」）'),
            (f'{c("aco_i")}=0', '结算账户在【基础资料】⑥ 没设所属主体'),
            (f'NOT({numok(*nums)})', '金额要填数字'),
            (f'NOT({has})', '没填金额'),
            (f'AND({c("cur_i")}>1,{c("rate")}=0)', NO_RATE),
            (f'N({c("refund")})>N({c("settle")})', '注意：售后退款比结算货款还多'),
            (f'N({c("pfee")})>N({c("settle")})', '注意：平台扣费比结算货款还多'),
            (f'AND({c("mr")}>0,COUNTIFS({dr_("st")},{s},{dr_("mr")},{c("mr")})>0)', '注意：这个月【账单导入】也有这家店的流水，两边都会算（会算两次）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("store"))}="",' + ','.join(f'{tr(x)}=""' for x in nums) + ')')
        f['err'] = err_flag(c('tip'))
        fm = {'wchg': MONEY, 'wallet': None, 'cur': None, 'date_u': DATE, 'snet': MONEY, 'wv': MONEY, 'rate': FX}
        fm.update({k: MONEY for k in f if k.startswith('c_')})
        put(ws, r, C, f, ZD_HIDDEN, fm)
    finish(ws, C, ZD_HIDDEN, C['tip'], ZD1, last)
    print_to_last(ws, [C['date'], C['store'], C['settle']], C['err'], last, ZD1)
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{ZD1}', warn=True)


# ===================================================================== 账单导入（贴上）
def build_dr(ws):
    C, H = DRc, DRh
    P = paste_sheet(ws, C, H, DR_HSPEC, DR_HDR, DR_ANCHORS, DR_LAST, DR_MISS, DR1, N_HDR_DR, DR_SPEC, DR_SHOW, DR_INPUT,
                    f'{CO} · 账单导入（平台后台的资金流水／账务明细整张贴在 A4，往下接着贴；一行一笔钱）',
                    '抖店资金流水、京东账单明细、支付宝账务明细、拼多多账务明细、微信小店资金流水、TikTok Shop／Shopee／速卖通的 transaction（income）明细：从 A4 开始'
                    '整张贴（标题、表头、合计一起贴也可以），下一次接着往下贴。每一批按表头认栏位（日期／入账时间、类型／业务类型、金额（带正负，或收入、支出两栏，或'
                    '金额＋方向）、余额、流水号、备注、店铺、币种）；导出没有店铺栏的在右边「店铺」填（往下沿用到下一个表头）。每一笔按【账单分类】的关键词自动分到项目'
                    '（结算货款、平台扣费、售后退款、推广物流扣费、其他扣款、其他收入、保证金、提现、充值转入、不计），对不上的橙色「没分类」：去【账单分类】补关键词，'
                    '或在右边「项目」手选。金额是店铺币种的原币，进钱包为正。同一个流水号（没有流水号就是同一个时间、类型、金额、余额）第二次贴的不算。',
                    {'st_in': 13, 'pj_in': 11, 'st_x': 15, 'date': 12, 'txt': 24, 'amt': 12, 'bal': 12, 'pj_x': 11, 'use': 5, 'tip': 50})
    for r in range(R0, DR1 + 1):
        inp(ws, r, C['st_in'])
        inp(ws, r, C['pj_in'])
        g = lambda k: P.g(k, r)
        v = lambda k: P.v(k, r)
        t = lambda k: P.t(k, r)
        d0 = f'AND({P.data(r)},COUNTA({P.row(r)})>0)'
        f = P.base(r)
        blank_amt = f'AND({t("inc")}="",{t("out")}="",{t("amt")}="")'
        has_io = f'OR({P.has("inc", r)},{P.has("out", r)})'
        dirt = t('dir')
        dout = 'OR(' + ','.join(f'ISNUMBER(SEARCH("{w}",{dirt}))' for w in DIR_OUT) + ')'
        din = 'OR(' + ','.join(f'ISNUMBER(SEARCH("{w}",{dirt}))' for w in DIR_IN) + ')'
        a_ = num(v('amt'))
        amt_raw = (f'IF({has_io},{num(v("inc"))}-ABS({num(v("out"))}),IF({P.has("dir", r)},IF({dout},-ABS({a_}),IF({din},ABS({a_}),{a_})),{a_}))')
        f.update({
            'st_c': P.carry('st_c', 'st_in', r),
            'stn': f'=IF({d0},IF({t("store")}<>"",{t("store")},{g("st_c")}),"")',
            'd_raw': f'=IF({d0},IF(ISNUMBER({v("date")}),{v("date")},{t("date")}),"")',
        })
        f.update({
            'dt': f'=IF({g("d_raw")}="","",{dtv(g("d_raw"))})',
            'st': f'=IF({g("stn")}="",0,IFERROR(MATCH({esc(g("stn"))},店铺,0),0))',
            'txt': f'=IF({d0},TRIM({t("type")}&" "&{t("note")}),"")',
            'aok': f'=IF({d0},IF(AND({isnumtxt(v("inc"))},{isnumtxt(v("out"))},{isnumtxt(v("amt"))}),1,0),1)',
            'amt': f'=IF(OR(NOT({d0}),{blank_amt}),"",IF({g("aok")}=0,"",ROUND({amt_raw},2)))',
            'xcur': f'=IF({d0},{t("cur")},"")',
            'txid': f'=IF({d0},{t("txid")},"")',
            'bv': f'=IF(AND({d0},{P.has("bal", r)},{t("bal")}<>"",{isnumtxt(v("bal"))}),{num(v("bal"))},"")',
        })
        st = g('st')
        f.update({
            'date': f'=IF(ISNUMBER({g("dt")}),INT({g("dt")}),"")',
            'co_i': f'=IF({st}>0,INDEX(店铺主体序,{st}),0)',
            'pl_i': f'=IF({st}>0,INDEX(店铺平台序,{st}),0)',
            'cur_i': f'=IF({st}>0,INDEX(店铺币种序,{st}),0)',
            'acc_i': f'=IF({st}>0,INDEX(店铺钱包序,{st}),0)',
            'aco_i': f'=IF({g("acc_i")}>0,INDEX(账户主体序,{g("acc_i")}),0)',
            'key': (f'=IF(OR(NOT({d0}),{st}=0,{g("amt")}=""),"",IF({g("txid")}<>"",{st}&"|"&{g("txid")},'
                    f'IF({P.has("bal", r)},{st}&"|"&{g("d_raw")}&"|"&{t("type")}&"|"&{g("amt")}&"|"&{g("bv")},"")))'),
        })
        md = mon(f'INT({g("dt")})', '开账日')
        man = tr(g('pj_in'))
        auto_pj = (f'IFERROR(LOOKUP(2,1/((分类关键词<>"")*ISNUMBER(SEARCH(分类关键词,{t("type")}&" "&{t("note")}))'
                   f'*((分类平台序=0)+(分类平台序={g("pl_i")}))),分类项目码),0)')
        man_ok = f'OR({man}="",ISNUMBER(MATCH({man},项目名,0)))'
        xcur_ok = f'OR({g("xcur")}="",{g("xcur")}=INDEX(币种代码,MAX(1,{g("cur_i")}))&"")'
        f.update({
            'mr': f'=IF(AND({d0},{st}>0,{g("amt")}<>""),IF(ISNUMBER({g("dt")}),IF(AND(INT({g("dt")})>=开账日,{md}<={N_MON}),{md},0),0),0)',
            'pj': f'=IF(OR(NOT({d0}),{g("amt")}=""),0,IF({man}<>"",IFERROR(MATCH({man},项目名,0),0),{auto_pj}))',
        })
        f.update({
            'rate': f'=IF(OR({g("mr")}=0,{g("cur_i")}=0),0,{rate_at(g("mr"), g("cur_i"))})',
            'use': (f'=IF(AND({d0},{g("amt")}<>"",{g("aok")}=1,{g("mr")}>0,{sv(st)},{xcur_ok},{g("acc_i")}>0,{g("aco_i")}>0,{g("rate")}>0,'
                    f'{man_ok},{P.first(r, text_key=True)}),1,0)'),
        })
        u = f'{g("use")}=1'
        f.update({
            'mi': f'=IF({u},{g("mr")},0)',
            'smk': f'=IF({u},{st}*1000+{g("mi")},0)',
            'camt': f'=IF({u},ROUND({g("amt")}*{g("rate")},2),0)',
            'wchg': f'=IF(AND({u},{g("pj")}<=7),{g("amt")},0)',
            'cwchg': f'=IF(AND({u},{g("pj")}<=7),{g("camt")},0)',
            'cwk': f'=IF(AND({u},{g("pj")}>=1,{g("pj")}<=7),{g("camt")},0)',
            'sn': f'=IF(AND({u},{g("pj")}>=1,{g("pj")}<=3),{g("amt")},0)',
            'csn': f'=IF(AND({u},{g("pj")}>=1,{g("pj")}<=3),{g("camt")},0)',
            'dp': f'=IF(AND({u},{g("pj")}=7),-{g("amt")},0)',
            'cpl': f'=IF(AND({u},OR({g("pj")}=5,{g("pj")}=6)),{g("camt")},0)',
            'sk': f'=IF({u},ROUND({g("dt")}*86400,0)*100000+{r - R0 + 1},0)',
            'hasbal': f'=IF(AND({u},{g("bv")}<>""),1,0)',
            'bal': f'={g("bv")}',
            'pj_x': f'=IF(OR(NOT({d0}),{g("amt")}=""),"",IF({g("pj")}=0,"未分类",INDEX(项目名,{g("pj")})&""))',
            'st_x': f'=IF({st}>0,INDEX(店铺,{st})&"",IF({d0},{g("stn")},""))',
        })
        f['tip'] = codechain([(f'AND({g("is_hdr")}=1,NOT({P.has("txid", r)}),NOT({P.has("bal", r)}))', '注意：这一批没有流水号和余额栏，重复贴会算两次')]
                             + P.head_tips(r) + [
            (blank_amt, '（没有金额的行：标题、空行等，不算）'),
            (f'{g("aok")}=0', '金额认不出来（要是数字；这行不算）'),
            (f'AND({g("d_raw")}="",NOT({P.has("date", r)}))', '导出没有日期栏（这行不算）'),
            (f'{g("d_raw")}=""', '没有日期（这行不算）'),
            (f'NOT(ISNUMBER({g("dt")}))', '日期认不出来（要像 2026-01-05 10:00:00 这样；这行不算）'),
            (f'INT({g("dt")})<开账日', '（开账以前的，不算：开账那天的钱包余额填在【基础资料】⑥ 期初余额）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'AND({g("stn")}="",NOT({P.has("store", r)}))', '导出没有店铺栏：在右边「店铺」填这一批是哪家店（这行不算）'),
            (f'{g("stn")}=""', '没有店铺（这行不算）'),
            (f'{st}=0', '店铺认不出来：不在【店铺】表（这行不算）'),
            (f'NOT({sv(st)})', '【店铺】表这家店那一行有问题（这行不算）'),
            (f'NOT({xcur_ok})', '币种跟店铺不一样（这行不算）'),
            (f'{g("acc_i")}=0', '这家店没设结算账户（钱包）：先到【店铺】填（这行不算）'),
            (f'{g("aco_i")}=0', '结算账户在【基础资料】⑥ 没设所属主体（这行不算）'),
            (f'{g("rate")}=0', NO_RATE),
            (f'NOT({man_ok})', '项目只选 ' + '、'.join(PJ_NAMES) + '（这行不算）'),
            (f'NOT({P.first(r, text_key=True)})', '（重复贴的：上面另一批已经有这一笔（同一个流水号，或同一个时间、类型、金额、余额），这行不算）'),
            (f'{g("pj")}=0', '注意：没分类（【账单分类】没有对得上的关键词；这笔钱算在钱包上，另一边记「待查」）'),
            (f'AND({g("mr")}>0,COUNTIFS({zd_("s_i")},{st},{zd_("mr")},{g("mr")})>0)', '注意：这个月【平台账单】也有这家店，两边都会算（会算两次）'),
            (f'{g("pj")}=8', '（提现：不算钱包变动，跟资金台帐的内部转账核对）'),
            (f'{g("pj")}=9', '（充值转入：不算钱包变动，跟资金台帐的内部转账核对）'),
            (f'{g("pj")}=10', '（不计：钱包里面倒的，不算钱进出）'),
        ], empty_if=f'AND(COUNTA({P.row(r)})=0,{tr(g("st_in"))}="",{man}="")')
        fm = {'st_c': None, 'stn': None, 'd_raw': None, 'dt': 'yyyy-mm-dd hh:mm:ss', 'date': DATE, 'txt': None, 'amt': MONEY_Z,
              'xcur': None, 'txid': None, 'bv': MONEY, 'bal': MONEY, 'key': None, 'rate': FX, 'camt': MONEY, 'wchg': MONEY, 'cwchg': MONEY,
              'cwk': MONEY, 'sn': MONEY, 'csn': MONEY, 'dp': MONEY, 'cpl': MONEY, 'sk': '0', 'pj_x': None, 'st_x': None, 'use': USE_FMT, 'tip': None}
        for k, val in f.items():
            if k in DR_SHOW:
                auto(ws, r, C[k], val, fm.get(k))
            else:
                helper(ws, r, C[k], val, fm.get(k, INT))
    tip_rules(ws, C['tip'], R0, DR1)
    dv(ws, '=L_店铺', f'{C["st_in"]}{R0}:{C["st_in"]}{DR1}', warn=True)
    dv(ws, '=项目名', f'{C["pj_in"]}{R0}:{C["pj_in"]}{DR1}')
    cf_remind(ws, f'{C["pj_x"]}{R0}:{C["pj_x"]}{DR1}', f'${C["pj_x"]}{R0}="未分类"')
