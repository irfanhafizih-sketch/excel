"""A099 entry book, part 4: the paste sheets 平台订单, 平台流水, 平台退款 (各平台后台导出整张贴；抖店、视频号、淘宝的格式都认得)."""
from ebase99 import *
from entry99 import code_of


def has_word(x, words):
    return 'OR(' + ','.join(f'ISNUMBER(SEARCH("{w}",{x}))' for w in words) + ')'


def store_tips(P, r, g):
    return [(f'{tr(g("st_c"))}=""', '没填店铺（在右边「店铺」栏、这一批的表头那一行填，往下沿用）'),
            (f'{g("st")}=-1', '店铺不在【基础资料】②（或那一行有红字）')]


# ===================================================================== 平台订单
def sheet_dd(ws):
    c, h = DDc, DDh
    P = paste_sheet(ws, c, h, DD_HSPEC, DD_HDR, DD_ANCHORS, DD_LAST, DD_MISS, DD1, N_HDR_DD, DD_SPEC, DD_SHOW, DD_INPUT,
                    '平台订单（各平台后台订单导出整张贴：抖店、视频号、淘宝）',
                    '后台导出的订单（含表头）整张从 A4 贴上，下一次接着往下贴；每贴一批，在右边「店铺」栏这一批的表头那一行填是哪家店（往下沿用到下一个表头；'
                    '导出里有店铺名称、而且【基础资料】②填了后台店铺名称的可以不填）。按表头认栏位：订单号（抖店用主订单编号）、下单时间、商品、金额'
                    '（抖店＝商品单价×数量）、订单状态；关闭、取消、没付款的不算。同一批里同一个订单的几个商品照算，第二次贴的同一个订单不算。'
                    '这张表只拿来核对：【销售开单】的「后台金额」从这里拉，报表本列出后台有、开单没有的订单。商品名有【基础资料】①「不用开单」那几个字的'
                    '（预设「勿拍」：直播福袋等）不列进核对，它们的平台到账算收入。',
                    {'st_in': 10, 'st_x': 9, 'ono_x': 21, 'time': 17, 'goods': 26, 'amt': 11, 'stat': 9, 'use': 5, 'tip': 34})
    for r in range(R0, DD1 + 1):
        g = lambda k: P.g(k, r)
        inp(ws, r, c['st_in'], None)
        for k, v in P.base(r).items():
            helper(ws, r, c[k], v, INT)
        data = P.data(r)
        helper(ws, r, c['st_c'], P.carry('st_c', 'st_in', r), GEN)
        helper(ws, r, c['stn'], f'=IF({P.has("shop", r)},{P.t("shop", r)},"")', GEN)
        stn = g('stn')
        bystn = f'IF({stn}="",0,IFERROR(MATCH({esc(stn)},店铺后台名,0),IFERROR(MATCH({esc(stn)},店铺,0),0)))'
        helper(ws, r, c['st'], (f'=IF(NOT({data}),0,IF({tr(g("st_c"))}<>"",{lookup_pos("店铺", "店铺有效", tr(g("st_c")))},'
                                f'IF({bystn}=0,0,IF(INDEX(店铺有效,MAX(1,{bystn}))=1,{bystn},-1))))'), INT)
        auto(ws, r, c['st_x'], f'=IF({g("st")}>0,INDEX(店铺,{g("st")})&"","")', GEN)
        helper(ws, r, c['ka'], f'=IF(NOT({data}),"",{okey(P.v("ono", r))})', GEN)
        helper(ws, r, c['kb'], f'=IF(OR(NOT({data}),NOT({P.has("sub", r)})),"",{okey(P.v("sub", r))})', GEN)
        auto(ws, r, c['ono_x'], f'=IF({g("ka")}="","",MID({g("ka")},2,40))', GEN)
        helper(ws, r, c['d_raw'], f'=IF({data},{P.v("time", r)},"")', GEN)
        helper(ws, r, c['du'], f'=N({datev(g("d_raw"))})', INT)
        helper(ws, r, c['mi'], f'={mi_of(g("du"))}', INT)
        auto(ws, r, c['time'], f'=IF(NOT({data}),"",{dtv(g("d_raw"))})', DATETIME_M)
        auto(ws, r, c['goods'], f'=IF(NOT({data}),"",{P.t("goods", r)})', GEN)
        helper(ws, r, c['q'], f'=IF(NOT({data}),0,IF({P.has("qty", r)},{num(P.v("qty", r))},1))', GEN)
        helper(ws, r, c['pr'], f'=IF(NOT({data}),0,{num(P.v("price", r))})', GEN)
        auto(ws, r, c['amt'], f'=IF(NOT({data}),"",IF({P.has("amt", r)},{num(P.v("amt", r))},{g("pr")}*{g("q")}))', MONEYZ)
        auto(ws, r, c['stat'], f'=IF(NOT({data}),"",{P.t("stat", r)})', GEN)
        helper(ws, r, c['shipt'], f'=IF(NOT({data}),"",{dtv(P.v("ship", r))})', GEN)
        stat = g('stat')
        helper(ws, r, c['v'], f'=IF(AND({data},{stat}<>"",NOT({has_word(stat, DD_BAD_STAT)})),1,0)', INT)
        helper(ws, r, c['key'], f'=IF(AND({data},{g("ka")}<>""),{g("st")}&"|"&{g("ka")}&"|"&{g("kb")},"")', GEN)
        helper(ws, r, c['first'], f'=IF({P.first(r)},1,0)', INT)
        helper(ws, r, c['skip'], f'=IF(AND({data},不开单词<>""),IF(ISNUMBER(SEARCH(不开单词,{g("goods")})),1,0),0)', INT)
        helper(ws, r, c['kskip'], f'=IF(AND({g("skip")}=1,{g("ka")}<>""),{g("ka")},"")', GEN)
        helper(ws, r, c['sv'], f'=IF(AND({g("v")}=1,{g("first")}=1,{g("st")}>0,{g("ka")}<>"",{g("du")}>0,{g("skip")}=0),1,0)', INT)
        helper(ws, r, c['smk'], f'=IF({g("sv")}=1,{g("st")}*1000+{g("mi")},0)', INT)
        # 开单按订单号加「算的」：先在这里把不算的行变成空的，开单那边一个条件就够（LibreOffice 少扫一遍）
        helper(ws, r, c['ks'], f'=IF({g("sv")}=1,{g("ka")},"")', GEN)
        auto(ws, r, c['use'], f'=IF({g("sv")}=1,"✓","")', GEN)
        pairs = P.head_tips(r) + store_tips(P, r, g) + [
            (f'{g("ka")}=""', '（这一行没有订单号，不算：导出下面的合计行之类的）'),
            (f'{g("first")}=0', '（这一批以前贴过同一个订单，这行不算）'),
            (f'{g("v")}=0', '（订单关闭、取消或没付款，不算）'),
            (f'{g("du")}=0', '下单时间认不出来（这行不算）'),
            (f'{g("skip")}=1', '（不用开单的：商品名有【基础资料】①写的字（直播福袋等）；不列进核对，平台到账算收入）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'COUNTA({P.row(r)},{c["st_in"]}{r})=0'), GEN)
    tip_rules(ws, c['tip'], R0, DD1)
    dv(ws, '=L_店铺', f'{c["st_in"]}{R0}:{c["st_in"]}{DD1}')


# ===================================================================== 平台流水
def sheet_ls(ws):
    c, h = LSc, LSh
    P = paste_sheet(ws, c, h, LS_HSPEC, LS_HDR, LS_ANCHORS, LS_LAST, LS_MISS, LS1, N_HDR_LS, LS_SPEC, LS_SHOW, LS_INPUT,
                    '平台流水（各平台资金流水、账务明细整张贴：一行一笔钱）',
                    '各店铺后台的资金流水（含表头）整张从 A4 贴上，下一次接着往下贴；每贴一批，在右边「店铺」栏这一批的表头那一行填是哪家店（往下沿用）。'
                    '按表头认栏位：时间、方向（入账／出账、收入／支出）、金额、场景／类型、订单号、余额、流水号。每一笔按【基础资料】⑤的关键词归类'
                    '（对上好几个取最下面那一行）：货款到账、订单退款按订单号对到【销售开单】；提现跟资金台帐的「平台提现到账」对；推广、服务费、运费险、'
                    '赔付、补贴、贴息进利润表；没对上关键词的先算待查（可以在左边「归类」手选）。有流水号的按流水号查重（贴两次的不算）；'
                    '这家店的钱包余额＝【基础资料】③期初＋这里的流水。',
                    {'st_in': 10, 'cl_in': 9, 'st_x': 9, 'time': 17, 'scene': 18, 'amt': 12, 'ono_x': 21, 'bal': 12, 'cl_x': 9, 'use': 5,
                     'tip': 34})
    kw_hit = ('IFERROR(LOOKUP(2,1/((关键词有效=1)*ISNUMBER(SEARCH(关键词,{s}))*((关键词平台码=0)+(关键词平台码={p}))),关键词归类码),0)')
    item_of = 'CHOOSE({cl},' + ','.join(str(CLS_ITEM.get(k, 0)) for k in range(1, len(LS_CLS) + 1)) + ')'
    for r in range(R0, LS1 + 1):
        g = lambda k: P.g(k, r)
        inp(ws, r, c['st_in'], None)
        inp(ws, r, c['cl_in'], None)
        for k, v in P.base(r).items():
            helper(ws, r, c[k], v, INT)
        data = P.data(r)
        helper(ws, r, c['st_c'], P.carry('st_c', 'st_in', r), GEN)
        helper(ws, r, c['st'], f'=IF(NOT({data}),0,{lookup_pos("店铺", "店铺有效", tr(g("st_c")))})', INT)
        st = g('st')
        helper(ws, r, c['stp'], f'=IF({st}>0,INDEX(店铺类型码,{st}),0)', INT)
        helper(ws, r, c['acc_i'], f'=IF({st}>0,MAX(0,INDEX(店铺账户序,{st})),0)', INT)
        auto(ws, r, c['st_x'], f'=IF({st}>0,INDEX(店铺,{st})&"","")', GEN)
        helper(ws, r, c['d_raw'], f'=IF({data},{P.v("time", r)},"")', GEN)
        helper(ws, r, c['dt'], f'=N({dtv(g("d_raw"))})', GEN)
        helper(ws, r, c['du'], f'=INT({g("dt")})', INT)
        helper(ws, r, c['mi'], f'={mi_of(g("du"))}', INT)
        auto(ws, r, c['time'], f'=IF(OR(NOT({data}),{g("dt")}=0),"",{g("dt")})', DATETIME_M)
        helper(ws, r, c['a_raw'], f'=IF(NOT({data}),0,{num(P.v("amt", r))})', GEN)
        helper(ws, r, c['aok'], f'=IF(AND({data},{P.has("amt", r)},{isnumtxt(P.v("amt", r))},{tr(P.v("amt", r))}<>""),1,0)', INT)
        helper(ws, r, c['dir'], f'=IF(AND({data},{P.has("dir", r)}),{P.t("dir", r)},"")', GEN)
        d_ = g('dir')
        sign = f'IF({has_word(d_, DIR_IN)},1,IF({has_word(d_, DIR_OUT)},-1,0))'
        auto(ws, r, c['amt'], f'=IF(NOT({data}),"",IF({d_}="",{g("a_raw")},IF({sign}=0,{g("a_raw")},ABS({g("a_raw")})*{sign})))', MONEYZ)
        auto(ws, r, c['scene'], f'=IF(NOT({data}),"",{P.t("scene", r)})', GEN)
        helper(ws, r, c['ka'], f'=IF(NOT({data}),"",{okey(P.v("ono", r))})', GEN)
        helper(ws, r, c['kb'], f'=IF(OR(NOT({data}),NOT({P.has("sub", r)})),"",{okey(P.v("sub", r))})', GEN)
        auto(ws, r, c['ono_x'], f'=IF({g("ka")}="","",MID({g("ka")},2,40))', GEN)
        helper(ws, r, c['hasbal'], f'=IF(AND({data},{P.has("bal", r)},{tr(P.v("bal", r))}<>"",{isnumtxt(P.v("bal", r))}),1,0)', INT)
        helper(ws, r, c['bv'], f'=IF({g("hasbal")}=1,{num(P.v("bal", r))},0)', GEN)
        auto(ws, r, c['bal'], f'=IF({g("hasbal")}=1,{g("bv")},"")', MONEYZ)
        helper(ws, r, c['txid'], f'=IF(AND({data},{P.has("txid", r)}),SUBSTITUTE(SUBSTITUTE({P.t("txid", r)},"\'",""),"`",""),"")', GEN)
        helper(ws, r, c['key'], (f'=IF(NOT({data}),"",IF({g("txid")}<>"",{st}&"|"&{g("txid")},IF({g("hasbal")}=1,{st}&"|"&TEXT({g("dt")},"0.00000")'
                                 f'&"|"&{g("scene")}&"|"&N({g("amt")})&"|"&{g("bv")},"")))'), GEN)
        helper(ws, r, c['first'], f'=IF({P.first(r, strict=True)},1,0)', INT)
        hit = kw_hit.format(s=g('scene'), p=g('stp'))
        helper(ws, r, c['cl'], f'=IF(NOT({data}),0,IF({tr(g("cl_in"))}<>"",{code_of(g("cl_in"), LS_CLS)},{hit}))', INT)
        cl = g('cl')
        auto(ws, r, c['cl_x'], f'=IF(NOT({data}),"",IF({cl}>0,INDEX(归类名,{cl})&"","未归类"))', GEN)
        ok_ = (f'AND({data},{g("first")}=1,{st}>0,{g("acc_i")}>0,{g("du")}>=开账日,{g("mi")}<={N_MON},{g("aok")}=1,'
               f'{cl}<>{LC["不计"]},OR({tr(g("cl_in"))}="",{cl}>0))')
        helper(ws, r, c['sv'], f'=IF({ok_},1,0)', INT)
        sv = g('sv')
        helper(ws, r, c['wv'], f'=IF({sv}=1,N({g("amt")}),0)', MONEY0)
        helper(ws, r, c['rc'], f'=IF(AND({sv}=1,OR({cl}={LC["货款到账"]},{cl}={LC["订单退款"]})),1,0)', INT)
        helper(ws, r, c['rcp'], f'=IF(AND({sv}=1,{cl}={LC["货款到账"]}),1,0)', INT)
        helper(ws, r, c['kr'], f'=IF({g("rc")}=1,{g("ka")},"")', GEN)
        helper(ws, r, c['krp'], f'=IF({g("rcp")}=1,{g("ka")},"")', GEN)
        helper(ws, r, c['it'], f'=IF(AND({sv}=1,{cl}>0),{item_of.format(cl=cl)},0)', INT)
        helper(ws, r, c['kit'], f'=IF({g("it")}>0,{g("it")}*1000+{g("mi")},0)', INT)
        helper(ws, r, c['smk'], f'=IF({sv}=1,{st}*1000+{g("mi")},0)', INT)
        helper(ws, r, c['scl'], f'=IF({sv}=1,({st}*100+{cl})*1000+{g("mi")},0)', INT)
        helper(ws, r, c['sk'], f'=IF(AND({sv}=1,{g("hasbal")}=1),ROUND({g("dt")}*100000,0)*100000+ROW(),0)', GEN)
        helper(ws, r, c['od'], f'=IF(AND({data},{P.has("otime", r)}),N({datev(P.v("otime", r))}),0)', INT)
        helper(ws, r, c['old'], f'=IF(AND({g("rc")}=1,{g("od")}>0,{g("od")}<开账日),1,0)', INT)
        auto(ws, r, c['use'], f'=IF({sv}=1,"✓","")', GEN)
        pairs = P.head_tips(r) + store_tips(P, r, g) + [
            (f'{g("acc_i")}=0', '这家店在【基础资料】②没有结算账户（这行不算）'),
            (f'{g("dt")}=0', '时间认不出来（这行不算）'),
            (f'{g("du")}<开账日', '（开账以前的流水，不算）'),
            (f'{g("mi")}>{N_MON}', MON_MSG),
            (f'{g("aok")}=0', '金额认不出来（这行不算）'),
            (f'{g("first")}=0', '（上面已经贴过同一笔，这行不算）'),
            (f'AND({tr(g("cl_in"))}<>"",{cl}=0)', '左边的归类要从下拉选'),
            (f'{cl}={LC["不计"]}', '（归类是「不计」，不算）'),
            (f'{cl}=0', '注意：没对上关键词（先算待查；可以在左边「归类」手选，或在【基础资料】⑤加关键词）'),
            (f'{g("old")}=1', '（开账以前下单的订单，算店铺的期初待结算）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'COUNTA({P.row(r)},{c["st_in"]}{r}:{c["cl_in"]}{r})=0'), GEN)
    tip_rules(ws, c['tip'], R0, LS1)
    dv(ws, '=L_店铺', f'{c["st_in"]}{R0}:{c["st_in"]}{LS1}')
    dv(ws, ','.join(LS_CLS), f'{c["cl_in"]}{R0}:{c["cl_in"]}{LS1}')


# ===================================================================== 平台退款
def sheet_tk(ws):
    c, h = TKc, TKh
    P = paste_sheet(ws, c, h, TK_HSPEC, TK_HDR, TK_ANCHORS, TK_LAST, TK_MISS, TK1, N_HDR_TK, TK_SPEC, TK_SHOW, TK_INPUT,
                    '平台退款（各平台售后、退款订单导出整张贴）',
                    '后台导出的售后／退款订单（含表头）整张从 A4 贴上，下一次接着往下贴；每贴一批，在右边「店铺」栏这一批的表头那一行填是哪家店。'
                    '按表头认栏位：售后单号、订单号、退款时间（商家退款时间、用户到账时间、售后完结时间，哪个有用哪个）、退款金额（抖店＝退商品金额＋退运费）、'
                    '售后状态；只算「退款成功」的。同一个售后单号贴两次只算一次。退款按订单号对到【销售开单】：已经发货的订单，记在 MAX(退款日期, 发货日期) '
                    '那个月扣收入；没发货的不算收入（也不扣）。',
                    {'st_in': 10, 'st_x': 9, 'ono_x': 21, 'time': 12, 'amt': 11, 'stat': 16, 'use': 5, 'tip': 34})
    for r in range(R0, TK1 + 1):
        g = lambda k: P.g(k, r)
        inp(ws, r, c['st_in'], None)
        for k, v in P.base(r).items():
            helper(ws, r, c[k], v, INT)
        data = P.data(r)
        helper(ws, r, c['st_c'], P.carry('st_c', 'st_in', r), GEN)
        helper(ws, r, c['st'], f'=IF(NOT({data}),0,{lookup_pos("店铺", "店铺有效", tr(g("st_c")))})', INT)
        st = g('st')
        auto(ws, r, c['st_x'], f'=IF({st}>0,INDEX(店铺,{st})&"","")', GEN)
        helper(ws, r, c['ka'], f'=IF(NOT({data}),"",{okey(P.v("ono", r))})', GEN)
        auto(ws, r, c['ono_x'], f'=IF({g("ka")}="","",MID({g("ka")},2,40))', GEN)
        helper(ws, r, c['asid'], f'=IF(AND({data},{P.has("as", r)}),SUBSTITUTE({P.t("as", r)},"\'",""),"")', GEN)
        for k in ('t1', 't2', 't3', 't4'):
            helper(ws, r, c[k], f'=IF(AND({data},{P.has(k, r)}),N({datev(P.v(k, r))}),0)', INT)
        helper(ws, r, c['du'], f'=IF({g("t1")}>0,{g("t1")},IF({g("t2")}>0,{g("t2")},IF({g("t3")}>0,{g("t3")},{g("t4")})))', INT)
        helper(ws, r, c['mi'], f'={mi_of(g("du"))}', INT)
        auto(ws, r, c['time'], f'=IF(OR(NOT({data}),{g("du")}=0),"",{g("du")})', DATE)
        helper(ws, r, c['a1'], f'=IF(NOT({data}),0,{num(P.v("a1", r))})', GEN)
        helper(ws, r, c['a2'], f'=IF(AND({data},{P.has("a2", r)}),{num(P.v("a2", r))},0)', GEN)
        auto(ws, r, c['amt'], f'=IF(NOT({data}),"",{g("a1")}+{g("a2")})', MONEYZ)
        auto(ws, r, c['stat'], f'=IF(NOT({data}),"",{P.t("stat", r)})', GEN)
        helper(ws, r, c['ok_s'], f'=IF(AND({data},ISNUMBER(SEARCH("{TK_OK_WORD}",{g("stat")}))),1,0)', INT)
        helper(ws, r, c['key'], f'=IF(AND({data},{g("asid")}<>""),{st}&"|"&{g("asid")},"")', GEN)
        helper(ws, r, c['first'], f'=IF({P.first(r, strict=True)},1,0)', INT)
        ok_ = (f'AND({data},{g("first")}=1,{st}>0,{g("ok_s")}=1,{g("ka")}<>"",{g("du")}>=开账日,{g("mi")}<={N_MON},'
               f'{isnumtxt(P.v("a1", r))})')
        helper(ws, r, c['sv'], f'=IF({ok_},1,0)', INT)
        helper(ws, r, c['smk'], f'=IF({g("sv")}=1,{st}*1000+{g("mi")},0)', INT)
        helper(ws, r, c['ks'], f'=IF({g("sv")}=1,{g("ka")},"")', GEN)
        auto(ws, r, c['use'], f'=IF({g("sv")}=1,"✓","")', GEN)
        pairs = P.head_tips(r) + store_tips(P, r, g) + [
            (f'{g("ok_s")}=0', '（售后没有退款成功（关闭、取消、换货…），不算）'),
            (f'{g("ka")}=""', '（这一行没有订单号，不算：导出下面的合计行之类的）'),
            (f'{g("du")}=0', '退款时间认不出来（这行不算）'),
            (f'{g("du")}<开账日', '（开账以前的退款，不算）'),
            (f'{g("mi")}>{N_MON}', MON_MSG),
            (f'NOT({isnumtxt(P.v("a1", r))})', '退款金额认不出来（这行不算）'),
            (f'{g("first")}=0', '（上面已经贴过同一个售后单，这行不算）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'COUNTA({P.row(r)},{c["st_in"]}{r})=0'), GEN)
    tip_rules(ws, c['tip'], R0, TK1)
    dv(ws, '=L_店铺', f'{c["st_in"]}{R0}:{c["st_in"]}{TK1}')
