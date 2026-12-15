"""录入本 (both versions): 资金流水、费用登记、库存调整、固定资产."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout_wd import *
from calc_wd import esc, tr, idx, rate_of, mon, numok, code_of, wild, dval, skey
from ebase_wd import *

NOTE_ZJ = ('所有账户（银行、现金、微信、支付宝…）的钱都记在这里，一笔一行，按发生的先后往下记；「余额」是这个账户记到这一行的余额。收支类别淡绿会按填的东西'
           '自动带（填了对方账户＝内部转账，填了订单号的收入＝客户收款，往来单位是供应商＝付供应商货款），也可以自己选。客户的订金、尾款、退款都填订单号（同一单'
           '几个品牌、分几批交货也只填订单号，按订单算，不会重复）；国补平台打来的钱选「国补到账」，能对到订单就填订单号，一笔打了好几单的可以不填（按订单先后分）。'
           '费用：能确定店铺、品牌、订单就填（填订单号＝算那一单的门店），都不填＝公共费用；上个月的费用这个月才付，归属月份填上个月；一次付几个月的（房租）填分摊月数。'
           '分不了类的钱（类别没选、要填的没填）照样算在账户上，报表算「待查」。')


# ---------------------------------------------------------------- 资金流水
def build_zj(ws):
    t = ZJ_T
    C = t.c
    CUR[0] = ZJ
    inputs = ['d', 'acc', 'inc', 'exp', 'no', 'unit', 'shop', 'brand', 'to', 'pm', 'sm', 'memo']
    list_sheet(t, ws, f'{VER_NAME} · 资金流水（所有账户的收支，每一行即时算这个账户的余额）', NOTE_ZJ,
               dict(d=12, acc=12, inc=13, exp=13, cat=14, no=12, unit=14, shop=8, brand=10, to=12, pm=12, sm=8, memo=24, bal=14, tip=36),
               inputs, 'C4', TAB_GREEN, note_h=96, hdr_h=58,
               fmts=dict(d=DATE, inc=MONEY, exp=MONEY, no=TEXT, pm=MONTH_CN))
    A_, PE, BAL, PB = C['aq'], C['tq'], C['bal'], C['bal2']
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('d'))
        f['mi'] = f'=IF({g("du")}=0,0,{mon(g("du"))})'
        f['aq'] = '=' + acc_of(g('acc'))
        nums = numok(g('inc'), g('exp'))
        f['net'] = f'=IF({nums},N({g("inc")})-N({g("exp")}),0)'
        f['ok'] = (f'=IF(AND({g("du")}>=开账日,{g("mi")}>=1,{g("mi")}<={N_MON},{g("aq")}>0,{nums},OR({tr(g("inc"))}="",{tr(g("exp"))}=""),'
                   f'COUNT({g("inc")}:{g("exp")})=1,N({g("inc")})>=0,N({g("exp")})>=0),1,0)')
        f['cq'] = '=' + cat_of(g('cat'))
        f['ct'] = f'=IF({g("cq")}>0,INDEX(类别类型码,{g("cq")}),0)'
        f['pl'] = f'=IF({g("cq")}>0,INDEX(类别利润表码,{g("cq")}),0)'
        f['oq'] = '=' + order_of(g('no'))
        f['ok_o'] = f'=IF({g("oq")}>0,1,0)'
        f['uq'] = '=' + unit_of(g('unit'))
        f['sq'] = '=' + shop_of(g('shop'))
        f['bq'] = '=' + brand_raw(g('brand'))
        to_raw = acc_of(g('to'))
        f['tq'] = f'=IF(AND({g("ct")}={T_NZ},{to_raw}>0,{to_raw}<>{g("aq")}),{to_raw},0)'
        f['pmi'] = f'=IF(ISNUMBER({g("pm")}),{mon(g("pm"))},IF({tr(g("pm"))}="",{g("mi")},-1))'
        f['smn'] = f'=IF({tr(g("sm"))}="",1,IF(AND(ISNUMBER({g("sm")}),N({g("sm")})>=1,N({g("sm")})<=120,N({g("sm")})=INT(N({g("sm")}))),{g("sm")},-1))'
        fee = f'OR({g("ct")}={T_FY},{g("ct")}={T_QS})'
        bad_fee = (f'OR({g("sq")}<0,{g("bq")}<0,{g("oq")}<0,{g("pmi")}<1,{g("pmi")}>{N_MON},{g("smn")}<1,'
                   f'{g("pmi")}+{g("smn")}-1>{N_MON})')
        f['sus'] = (f'=IF({g("ok")}=0,0,IF(OR({g("cq")}<=0,AND({g("ct")}={T_KS},{g("oq")}<=0),AND({g("ct")}={T_GB},{g("oq")}<0),'
                    f'AND(OR({g("ct")}={T_GF},{g("ct")}={T_WL}),{g("uq")}<=0),AND({fee},{bad_fee}),AND({g("ct")}={T_NZ},{g("tq")}=0)),1,0))')
        # running balance: the last row above that touches this account (as 账户 or as 对方账户 of a transfer)
        f['prow'] = f'=IF({g("aq")}<=0,0,{prev_row([A_, PE], g("aq"), r)})'
        f['prow2'] = f'=IF({g("tq")}<=0,0,{prev_row([A_, PE], g("tq"), r)})'
        start = lambda a: f'INDEX(账户期初,{a})'
        prev_of = lambda acc_i, prow: (f'IF({prow}=0,N({start(acc_i)}),IF({at_row(A_, prow, r)}={acc_i},'
                                       f'{at_row(BAL, prow, r)},{at_row(PB, prow, r)}))') if r > R0 else f'N({start(acc_i)})'
        f['bal2'] = f'=IF({g("tq")}<=0,"",ROUND({prev_of(g("tq"), g("prow2"))}-IF({g("ok")}=1,{g("net")},0),2))'
        put(ws, t, r, f, fmts=dict(du=DATE, net=MONEY, bal2=MONEY))
        auto(ws, r, C['bal'], f'=IF({g("aq")}<=0,"",ROUND({prev_of(g("aq"), g("prow"))}+IF({g("ok")}=1,{g("net")},0),2))', MONEY)
        unit_def = f'IF({g("uq")}>0,IF(INDEX(单位类型码,{g("uq")})=1,{catname(T_GF)},{catname(T_WL)}),'
        gb_def = (f'IF(AND({g("aq")}>0,N({g("inc")})>0),IF(INDEX(账户类型码,MAX(1,{g("aq")}))={ACC_TYPES.index("国补结算") + 1},'
                  f'{catname(T_GB)},""),""))')
        calc_cell(ws, r, C['cat'], f'=IF({tr(g("to"))}<>"",{catname(T_NZ)},IF(AND({tr(g("no"))}<>"",N({g("inc")})>0),{catname(T_KS)},'
                                   f'{unit_def}{gb_def}))', GEN)
        need = lambda what: f'这个类别要填{what}（这笔钱先算待查）'
        chain = [(f'AND({tr(g("d"))}<>"",{g("du")}=0)', DATE_BAD),
                 (f'AND({g("du")}=0,COUNTA({g("acc")}:{g("exp")})>0)', '没填日期'),
                 (f'AND({g("du")}>0,{g("du")}<开账日)', '（开账以前的，不算：开账那天的余额填在基础资料④）'),
                 (f'{g("mi")}>{N_MON}', MON_MSG),
                 (f'NOT({nums})', '收入、支出要填数字'),
                 (f'AND({tr(g("inc"))}<>"",{tr(g("exp"))}<>"")', '收入、支出只填一个（一笔一行）'),
                 (f'OR(N({g("inc")})<0,N({g("exp")})<0)', '收入、支出都填正数（退款：同一个类别填另一栏）'),
                 (f'AND({g("du")}>0,{tr(g("acc"))}="")', '没选账户'),
                 (f'{g("aq")}<0', '账户不在【基础资料】④里'),
                 (f'AND({g("du")}>0,COUNT({g("inc")}:{g("exp")})=0)', '没填金额'),
                 (f'AND({g("ok")}=1,{tr(g("cat"))}="")', '没选收支类别（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{g("cq")}<0)', '收支类别不在【基础资料】⑤里（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{g("ct")}={T_KS},{tr(g("no"))}="")', '客户收款要填订单号（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{g("oq")}<0)', ('订单号在【销售订单】里找不到' if A else '订单号在【导入-订单】【订单补充】里都找不到')
                  + '（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,OR({g("ct")}={T_GF},{g("ct")}={T_WL}),{g("uq")}=0)', need('往来单位')),
                 (f'AND({g("ok")}=1,{g("uq")}<0)', '往来单位不在【往来单位】表里（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{g("ct")}={T_NZ},{tr(g("to"))}="")', '内部转账要填对方账户（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{g("ct")}={T_NZ},{to_raw}<0)', '对方账户不在【基础资料】④里（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{g("ct")}={T_NZ},{to_raw}={g("aq")})', '对方账户跟账户一样（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{fee},{g("sq")}<0)', '店铺不在【基础资料】②里（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{fee},{g("bq")}<0)', '品牌不在【基础资料】③里（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{fee},{g("pmi")}<0)', '归属月份要填日期（例如 2027-3-1）（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{fee},{g("pmi")}>=0,{g("pmi")}<1)', '归属月份在开账以前（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{fee},{g("pmi")}>{N_MON})', MON_MSG),
                 (f'AND({g("ok")}=1,{fee},{g("smn")}<1)', '分摊月数填 1～120 的整数（这笔钱先算待查）'),
                 (f'AND({g("ok")}=1,{fee},{g("pmi")}+{g("smn")}-1>{N_MON})', f'分摊到开账 {N_MON} 个月以后了（这笔钱先算待查）'),
                 (f'AND({tr(g("to"))}<>"",{g("ct")}>0,{g("ct")}<>{T_NZ})', '注意：填了对方账户，类别却不是内部转账（对方账户不算）'),
                 (f'AND({tr(g("no"))}<>"",{g("ct")}>0,{g("ct")}<>{T_KS},{g("ct")}<>{T_GB},{g("ct")}<>{T_FY},{g("ct")}<>{T_QS})',
                  '注意：这个类别不按订单算（订单号不算）'),
                 (f'AND(COUNTA({g("shop")}:{g("brand")})>0,{g("ct")}>0,NOT({fee}))', '注意：只有费用、其他收入才按店铺、品牌算'),
                 (f'AND(OR({tr(g("pm"))}<>"",{tr(g("sm"))}<>""),{g("ct")}>0,NOT({fee}))', '注意：只有费用、其他收入才看归属月份、分摊月数'),
                 (f'AND({g("aq")}>0,ISNUMBER({g("bal")}),N({g("bal")})<-0.005,INDEX(账户类型码,MAX(1,{g("aq")}))<>{ACC_TYPES.index("个人卡") + 1})',
                  '注意：记到这一行余额是负数（查一下有没有漏记收入）'),
                 (f'AND({g("ok")}=1,{g("ct")}={T_GB},{g("oq")}=0)', '（国补没填订单号：按订单的先后分）')]
        # an empty line stops at the first test (no message), so a new order number does not redo every empty line
        empty = f'AND(COUNTA({g("d")}:{g("exp")})+COUNTA({g("no")}:{g("memo")})=0,LEN({g("cat")}&"")=0)'
        auto(ws, r, C['tip'], codechain(chain, empty_if=empty))
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
    dv(ws, '=账户名单', f'{C["acc"]}{t.r0}:{C["acc"]}{t.r1}')
    dv(ws, '=账户名单', f'{C["to"]}{t.r0}:{C["to"]}{t.r1}')
    dv(ws, '=类别名单', f'{C["cat"]}{t.r0}:{C["cat"]}{t.r1}', stop=False)
    dv(ws, '=单位名单', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    dv(ws, '=店铺名单', f'{C["shop"]}{t.r0}:{C["shop"]}{t.r1}')
    dv(ws, '=品牌名单', f'{C["brand"]}{t.r0}:{C["brand"]}{t.r1}')
    finish(ws, t, err=False)
    print_to_last(ws, t, ['d', 'acc'])
    nm('账户期初', f"'{JC}'!${JC_H['acc_open']}${JC0}:${JC_H['acc_open']}${ACC1}")


# ---------------------------------------------------------------- 费用登记
def build_fy(ws):
    t = FY_T
    C = t.c
    CUR[0] = FY
    inputs = ['d', 'cat', 'amt', 'unit', 'shop', 'brand', 'no', 'pm', 'sm', 'memo']
    list_sheet(t, ws, f'{VER_NAME} · 费用登记（发生了还没付的费用：记欠谁，付的时候在资金流水记）',
               '计提的工资、提成，月底还没付的物业费、运费…：记在这里（欠谁＝往来单位，员工的记「员工」）。付的时候在【资金流水】记「付欠的费用」（往来单位填同一个）。'
               '其他收入类的（例如应收的安装费）＝对方欠我们的。金额填正数，冲减填负数。店铺、品牌、订单号、归属月份、分摊月数跟资金流水一样。',
               dict(d=12, cat=14, amt=13, unit=14, shop=8, brand=10, no=12, pm=12, sm=8, memo=24, tip=34),
               inputs, 'C4', TAB_GREEN, note_h=54, hdr_h=44, fmts=dict(d=DATE, amt=MONEY, no=TEXT, pm=MONTH_CN))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['du'] = '=' + dval(g('d'))
        f['mi'] = f'=IF({g("du")}=0,0,{mon(g("du"))})'
        f['cq'] = '=' + cat_of(g('cat'))
        f['ct'] = f'=IF({g("cq")}>0,INDEX(类别类型码,{g("cq")}),0)'
        f['pl'] = f'=IF({g("cq")}>0,INDEX(类别利润表码,{g("cq")}),0)'
        f['uq'] = '=' + unit_of(g('unit'))
        f['sq'] = '=' + shop_of(g('shop'))
        f['bq'] = '=' + brand_raw(g('brand'))
        f['oq'] = '=' + order_of(g('no'))
        f['pmi'] = f'=IF(ISNUMBER({g("pm")}),{mon(g("pm"))},IF({tr(g("pm"))}="",{g("mi")},-1))'
        f['smn'] = f'=IF({tr(g("sm"))}="",1,IF(AND(ISNUMBER({g("sm")}),N({g("sm")})>=1,N({g("sm")})<=120,N({g("sm")})=INT(N({g("sm")}))),{g("sm")},-1))'
        put(ws, t, r, f, fmts=dict(du=DATE))
        filled = f'COUNTA({g("d")}:{g("sm")})>0'
        chain = [(f'AND({tr(g("d"))}<>"",{g("du")}=0)', DATE_BAD),
                 (f'AND({filled},{g("du")}=0)', '没填日期'),
                 (f'AND({g("du")}>0,{g("du")}<开账日)', '开账以前的不用记（开账时欠的填在往来单位的期初）'),
                 (f'{g("mi")}>{N_MON}', MON_MSG),
                 (f'AND({g("du")}>0,{g("cq")}=0)', '没选收支类别'),
                 (f'{g("cq")}<0', '收支类别不在【基础资料】⑤里'),
                 (f'AND({g("cq")}>0,{g("ct")}<>{T_FY},{g("ct")}<>{T_QS})', '只能选费用、其他收入类的收支类别'),
                 (f'AND({g("du")}>0,NOT(ISNUMBER({g("amt")})))', '金额要填数字'),
                 (f'AND({g("du")}>0,{g("uq")}=0)', '要填欠谁（往来单位）'),
                 (f'{g("uq")}<0', '往来单位不在【往来单位】表里'),
                 (f'{g("sq")}<0', '店铺不在【基础资料】②里'),
                 (f'{g("bq")}<0', '品牌不在【基础资料】③里'),
                 (f'{g("oq")}<0', '订单号找不到'),
                 (f'{g("pmi")}<0', '归属月份要填日期（例如 2027-3-1）'),
                 (f'AND({g("du")}>0,{g("pmi")}>=0,{g("pmi")}<1)', '归属月份在开账以前'),
                 (f'{g("pmi")}>{N_MON}', MON_MSG),
                 (f'{g("smn")}<1', '分摊月数填 1～120 的整数'),
                 (f'AND({g("du")}>0,{g("pmi")}+{g("smn")}-1>{N_MON})', f'分摊到开账 {N_MON} 个月以后了')]
        auto(ws, r, C['tip'], codechain(chain, empty_if=f'COUNTA({g("d")}:{g("memo")})=0'))
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
        helper(ws, r, C['ok'], f'=IF(AND({g("du")}>0,{g("err")}=0),1,0)', INT)
    dv(ws, '=类别名单', f'{C["cat"]}{t.r0}:{C["cat"]}{t.r1}', stop=False)
    dv(ws, '=单位名单', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    dv(ws, '=店铺名单', f'{C["shop"]}{t.r0}:{C["shop"]}{t.r1}')
    dv(ws, '=品牌名单', f'{C["brand"]}{t.r0}:{C["brand"]}{t.r1}')
    finish(ws, t, err=False)
    print_to_last(ws, t, ['d', 'cat'])


# ---------------------------------------------------------------- 库存调整
def build_kt(ws):
    t = KT_T
    C = t.c
    CUR[0] = KT
    list_sheet(t, ws, f'{VER_NAME} · 库存调整（盘点、报损、赠品…按成本金额记）',
               '月底两个仓库盘点以后，跟【报表本】的品牌库存比，有差额才记：盘盈（多出来）、盘亏（少了）、报损、赠品（送给顾客的、没算在销售成本里的）都算费用'
               '（盘盈冲减），能确定是哪个店的填店铺。「更正增加／更正减少」只改库存、不算费用（例如开账时期初库存填错了），算进所有者权益。金额都填正数。',
               dict(d=12, brand=10, shop=10, type=10, amt=13, why=26, tip=30),
               ['d', 'brand', 'shop', 'type', 'amt', 'why'], 'C4', TAB_GREEN, note_h=54, hdr_h=44, fmts=dict(d=DATE, amt=MONEY))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {'du': '=' + dval(g('d')),
             'mi': f'=IF({g("du")}=0,0,{mon(g("du"))})',
             'bq': '=' + brand_raw(g('brand')),
             'sq': '=' + shop_of(g('shop')),
             'tc': f'={code_of(g("type"), KT_TYPES)}'}
        dirs = 'CHOOSE(MAX(1,{0}),{1})'.format(g('tc'), ','.join(str(x) for x in KT_DIR))
        pls = 'CHOOSE(MAX(1,{0}),{1})'.format(g('tc'), ','.join(str(x) for x in KT_PL))
        put(ws, t, r, f, fmts=dict(du=DATE))
        filled = f'COUNTA({g("d")}:{g("why")})>0'
        chain = [(f'AND({tr(g("d"))}<>"",{g("du")}=0)', DATE_BAD),
                 (f'AND({filled},{g("du")}=0)', '没填日期'),
                 (f'AND({g("du")}>0,{g("du")}<开账日)', '开账以前的不用记（改期初库存）'),
                 (f'{g("mi")}>{N_MON}', MON_MSG),
                 (f'AND({g("du")}>0,{g("bq")}=0)', '没填品牌'),
                 (f'{g("bq")}<0', '品牌不在【基础资料】③里'),
                 (f'{g("sq")}<0', '店铺不在【基础资料】②里'),
                 (f'AND({g("du")}>0,{g("tc")}=0)', '没选类型'),
                 (f'{g("tc")}<0', '类型要从下拉选'),
                 (f'AND({g("du")}>0,NOT(ISNUMBER({g("amt")})))', '金额要填数字'),
                 (f'N({g("amt")})<0', '金额填正数（增加还是减少看类型）'),
                 (f'AND({g("du")}>0,{tr(g("why"))}="")', '注意：没写原因、凭证')]
        auto(ws, r, C['tip'], codechain(chain))
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
        helper(ws, r, C['ok'], f'=IF(AND({g("du")}>0,{g("err")}=0),1,0)', INT)
        helper(ws, r, C['dv'], f'=IF({g("ok")}=1,{dirs}*N({g("amt")}),0)', MONEY)
        helper(ws, r, C['pl'], f'=IF({g("ok")}=1,{pls},0)', INT)
        helper(ws, r, C['cost'], f'=IF({g("pl")}>0,-{g("dv")},0)', MONEY)
    dv(ws, '=品牌名单', f'{C["brand"]}{t.r0}:{C["brand"]}{t.r1}')
    dv(ws, '=店铺名单', f'{C["shop"]}{t.r0}:{C["shop"]}{t.r1}')
    dv(ws, ','.join(KT_TYPES), f'{C["type"]}{t.r0}:{C["type"]}{t.r1}')
    finish(ws, t, err=False)
    print_to_last(ws, t, ['d', 'brand'])


# ---------------------------------------------------------------- 固定资产
def build_zc(ws):
    t = ZC_T
    C = t.c
    CUR[0] = ZC
    cats = ','.join(c for c, _ in FA_CATS)
    list_sheet(t, ws, f'{VER_NAME} · 固定资产（装修、展具、车辆、电脑…：按月折旧摊销）',
               '入账的下个月起每月平均折旧（原值×(1－残值率)÷折旧月数），提满为止；店铺填了＝算那个店的销售费用，空着＝公共的管理费用。开账以前就有的：入账日期照实际填，'
               '「开账前已提」淡绿＝按月数算到开账前一个月，可以改成实际的。开账以后买的：入账那天记欠「应付设备款」，付钱在资金流水记「购置资产」。'
               '卖掉、报废：填处置日期和价款（收的钱在资金流水「购置资产」记收入），净值和价款的差算营业外收支。',
               dict(no=8, name=18, cat=10, shop=10, d=12, orig=13, life=10, salv=9, pre=13, dd=12, price=12, note=16, tip=30),
               ['no', 'name', 'cat', 'shop', 'd', 'orig', 'salv', 'dd', 'price', 'note'], 'C4', TAB_GREEN, note_h=66, hdr_h=58,
               fmts=dict(d=DATE, orig=MONEY, salv='0%', dd=DATE, price=MONEY))
    life_of = 'CHOOSE(MAX(1,{0}),{1})'
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        cat_i = code_of(g('cat'), [c for c, _ in FA_CATS])
        f = {'du': '=' + dval(g('d')), 'ddu': '=' + dval(g('dd')),
             'mi': f'=IF({g("du")}=0,0,{mon(g("du"))})',
             'sq': '=' + shop_of(g('shop'))}
        f['pl'] = f'=IF({g("sq")}>0,{P_SELL},{P_ADM})'
        f['post'] = f'=IF(AND({g("du")}>0,{g("du")}>=开账日),1,0)'
        f['ms'] = f'=IF({g("post")}=1,{g("mi")}+1,1)'
        f['me'] = f'=IF({g("ddu")}>0,{mon(g("ddu"))},{FAR})'
        put(ws, t, r, f, fmts=dict(du=DATE, ddu=DATE))
        calc_cell(ws, r, C['life'], f'=IF({cat_i}>0,{life_of.format(cat_i, ",".join(str(m) for _, m in FA_CATS))},"")', '0')
        salv = f'N({g("salv")})'
        dep_total = f'ROUND(N({g("orig")})*(1-{salv}),2)'
        monthly = f'IF(N({g("life")})>0,ROUND({dep_total}/N({g("life")}),2),0)'
        pre_n = f'MAX(0,1-{g("mi")}-1)'          # months between 入账 and 开账 (入账 month excluded): 月序 of 开账 is 1
        calc_cell(ws, r, C['pre'], f'=IF(AND({g("du")}>0,{g("post")}=0,ISNUMBER({g("orig")})),MIN({dep_total},{monthly}*{pre_n}),"")',
                  MONEY)
        helper(ws, r, C['mon'], f'={monthly}', MONEY)
        filled = f'COUNTA({g("no")}:{g("orig")})+COUNTA({g("dd")}:{g("price")})>0'
        prior = '0' if r == t.r0 else f'IFERROR(MATCH({esc(tr(g("no")))},${C["no"]}${t.r0}:{C["no"]}{r - 1},0),0)'
        chain = [(f'AND({filled},{tr(g("no"))}="")', '没填编号'),
                 (f'AND({tr(g("no"))}<>"",{prior}>0)', '编号跟上面重复'),
                 (f'AND({tr(g("d"))}<>"",{g("du")}=0)', DATE_BAD),
                 (f'AND({tr(g("no"))}<>"",{g("du")}=0)', '没填入账日期'),
                 (f'{g("mi")}>{N_MON}', MON_MSG),
                 (f'AND({tr(g("no"))}<>"",{cat_i}<=0)', '类别要从下拉选'),
                 (f'{g("sq")}<0', '店铺不在【基础资料】②里'),
                 (f'AND({tr(g("no"))}<>"",OR(NOT(ISNUMBER({g("orig")})),N({g("orig")})<=0))', '原值要填正数'),
                 (f'AND({tr(g("no"))}<>"",OR(NOT(ISNUMBER({g("life")})),N({g("life")})<1,N({g("life")})<>INT(N({g("life")}))))',
                  '折旧月数要填正整数'),
                 (f'OR(NOT({numok(g("salv"))}),N({g("salv")})<0,N({g("salv")})>=1)', '残值率填 0～99%'),
                 (f'AND({tr(g("pre"))}<>"",NOT(ISNUMBER({g("pre")})))', '开账前已提要填数字'),
                 (f'AND({g("post")}=1,N({g("pre")})<>0)', '开账以后买的不用填开账前已提'),
                 (f'N({g("pre")})>{dep_total}+0.005', '开账前已提比可提的总额大'),
                 (f'AND({tr(g("dd"))}<>"",{g("ddu")}=0)', '处置日期不对'),
                 (f'AND({g("ddu")}>0,{g("ddu")}<{g("du")})', '处置日期比入账日期早'),
                 (f'AND({g("ddu")}>0,{g("ddu")}<开账日)', '开账以前处置的不用记'),
                 (f'AND({g("ddu")}>0,{mon(g("ddu"))}>{N_MON})', MON_MSG),
                 (f'NOT({numok(g("price"))})', '处置价款要填数字'),
                 (f'AND({tr(g("price"))}<>"",{g("ddu")}=0)', '填了处置价款要填处置日期')]
        auto(ws, r, C['tip'], codechain(chain))
        helper(ws, r, C['err'], '=' + red_of(g('tip')), INT)
        helper(ws, r, C['ok'], f'=IF(AND({tr(g("no"))}<>"",{g("err")}=0),1,0)', INT)
        helper(ws, r, C['tot'], f'=IF({g("ok")}=1,MAX(0,{dep_total}-N({g("pre")})),0)', MONEY)
    dv(ws, cats, f'{C["cat"]}{t.r0}:{C["cat"]}{t.r1}')
    dv(ws, '=店铺名单', f'{C["shop"]}{t.r0}:{C["shop"]}{t.r1}')
    finish(ws, t, err=False)
    print_to_last(ws, t, ['no', 'name'])
