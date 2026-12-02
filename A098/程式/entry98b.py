"""A098 录入本（二）：销货登记、进货登记、库存调整、往来调整。
每一行的公式只看自己这一行、上一行和主档（商品、客户、供应商、位置），录一笔、改一格都很快。"""
from ebase98 import *
from presets98 import RETAIL


def pre(name, default):
    return f'IF(TRIM({name}&"")="","{default}",TRIM({name}&""))'


def chain(ws, c, r, pk, party_expr, prefix):
    """du / party key / nw / sq / bn and the 淡绿 单据编号 of a row; the date blank = the row above; party_expr gives the party
    (销货：客户空着＝零售客户；进货：供应商空着＝上一行)"""
    B = lambda k: f'{c[k]}{r}'
    P = lambda k: f'{c[k]}{r - 1}'
    first = r == R0
    helper(ws, r, c['du'], ('=' + dateval(B('date'))) if first else f'=IF({tr(B("date"))}="",{P("du")},{dateval(B("date"))})', INT)
    helper(ws, r, c[pk], '=' + party_expr(first))
    helper(ws, r, c['nw'], '=1' if first else f'=IF(OR({B("du")}<>{P("du")},{B(pk)}<>{P(pk)}),1,0)', INT)
    helper(ws, r, c['sq'], '=1' if first else f'=IF({B("nw")}=1,IF({B("du")}={P("du")},{P("sq")}+1,1),{P("sq")})', INT)
    newno = f'IF({B("du")}>0,{prefix}&"-"&TEXT({B("du")},"yyyymmdd")&"-"&TEXT({B("sq")},"000"),"")'
    f = (f'=IF({B("ctt")}=1,{newno},"")' if first else
         f'=IF({B("ctt")}=1,IF({B("nw")}=1,{newno},{P("bn")}),"")')
    calc_cell(ws, r, c['no'], f, TEXT)
    helper(ws, r, c['bn'], f'=IF({tr(B("no"))}<>"",{tr(B("no"))},"")' if first else
           f'=IF({tr(B("no"))}<>"",{tr(B("no"))},{P("bn")})')
    return B('du'), B(pk)


def loc_index(cell, default_name):
    """位置 → its row in 【基础资料】④ (blank = the default; -1 = not there)"""
    t = tr(cell)
    return f'IF({t}="",{default_name},IF(IFERROR(INDEX(位置有效,MATCH({esc(t)},位置,0)),0)=1,MATCH({esc(t)},位置,0),-1))'


STOP = lambda pi: f'IF({pi}>0,TRIM(INDEX(商品停用,{pi})&"")="{YES}",FALSE)'


# ───────────────────────────── 销货登记
def sheet_xs(ws):
    c = XSc
    last = list_sheet(ws, XS_SPEC, c, XS_HIDDEN, XS1, '销货登记',
                      f'一行一个型号。日期空着＝跟上一行一样；客户空着＝{RETAIL}（批发客户要填）。★ 要填：日期、金额（填型号、数量就自动带品名、单价，'
                      '金额＝数量×单价，淡绿格都可以直接改）。类型（空着＝销售）决定正负，数量、金额都填正数：退货、退款自动算负的；补差价、退款只填金额。'
                      '出库位置空着＝【基础资料】的销货默认位置（门店）。国补选「是」：国补补贴（淡绿＝金额×国补比例，单件封顶）记在「国补补贴」的应收，'
                      '客户实付＝金额－补贴记在这个客户。钱不记在这里：当场收的、后来收的、国补到账都记【资金台帐】（收货款、收国补补贴）。'
                      '红字的行不算，改好就算。不要在中间插行，在下面空行接着填。',
                      {'date': 12, 'no': 17, 'cust': 16, 'type': 8, 'code': 20, 'name': 14, 'cat': 8, 'brand': 8, 'loc': 9, 'qty': 8,
                       'price': 10, 'amt': 12, 'gb': 10, 'sub': 11, 'pay': 12, 'note': 20, 'tip': 44, **{k: 8 for k in XS_HIDDEN}},
                      'D4', TAB_ORANGE, note_h=74, hdr_h=62)
    B = lambda k, r: f'{c[k]}{r}'
    fm = {'date': DATE, 'code': TEXT, 'qty': NUM}
    prefix = pre('前缀_销', 'XS')
    for r in range(R0, XS1 + 1):
        for k in XS_INPUT:
            inp(ws, r, c[k], None, fm.get(k))
        b = lambda k: B(k, r)
        helper(ws, r, c['ctt'], f'=IF(LEN({b("date")}&{b("cust")}&{b("type")}&{b("code")}&{b("qty")}&{b("amt")}&{b("gb")}'
                                f'&{b("note")})>0,1,0)', INT)
        du, cu = chain(ws, c, r, 'cu', lambda first: f'IF({tr(b("cust"))}="","{RETAIL}",{tr(b("cust"))})', prefix)
        pi, ci, tc, K, L, M, S = b('pi'), b('ci'), b('tc'), b('qty'), b('price'), b('amt'), b('sub')
        helper(ws, r, c['ci'], f'=MAX(0,{lookup_pos("客户键", "客户有效", cu)})', INT)
        helper(ws, r, c['tc'], f'=IF({tr(b("type"))}="",1,IFERROR(MATCH({tr(b("type"))},销货类型清单,0),0))', INT)
        helper(ws, r, c['sg'], f'=IF(OR({tc}=2,{tc}=4),-1,1)', INT)
        helper(ws, r, c['pi'], '=' + lookup_pos('商品键', '商品有效', tr(b('code'))), INT)
        helper(ws, r, c['li'], '=' + loc_index(b('loc'), '销货位置序'), INT)
        for k, n_ in (('name', '商品品名'), ('cat', '商品品类'), ('brand', '商品品牌')):
            calc_cell(ws, r, c[k], f'=IF({pi}>0,INDEX({n_},{pi})&"","")')
        calc_cell(ws, r, c['price'], f'=IF({pi}>0,IF({tc}<={QTY_TYPES},IF(N(INDEX(商品售价,{pi}))<>0,INDEX(商品售价,{pi}),""),""),"")', PRICE)
        calc_cell(ws, r, c['amt'], f'=IF(AND(ISNUMBER({K}),ISNUMBER({L})),ROUND({K}*{L},2),"")', MONEY0)
        isgb = f'TRIM({b("gb")}&"")="{YES}"'
        rate = f'IF({pi}>0,INDEX(商品国补比例,{pi}),国补比例)'
        raw = f'ROUND(ABS({M})*{rate},2)'
        calc_cell(ws, r, c['sub'], f'=IF(AND({isgb},ISNUMBER({M})),IF(国补上限>0,MIN({raw},国补上限*MAX(1,ABS(N({K})))),{raw}),"")', MONEY0)
        helper(ws, r, c['q'], f'=IF(AND(ISNUMBER({K}),{tc}>=1,{tc}<={QTY_TYPES}),{b("sg")}*ABS({K}),0)', NUM)
        helper(ws, r, c['a'], f'=IF(ISNUMBER({M}),{b("sg")}*ABS({M}),0)', MONEY0)
        helper(ws, r, c['sb'], f'=IF(AND({isgb},ISNUMBER({S})),{b("sg")}*ABS({S}),0)', MONEY0)
        auto(ws, r, c['pay'], f'=IF({b("ctt")}=1,IF(ISNUMBER({M}),{b("a")}-{b("sb")},""),"")', MONEYZ)
        tip = b('tip')
        pairs = [(f'AND({tr(b("date"))}<>"",{dateval(b("date"))}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填日期（第一行要填，下面可以空着）'),
                 (f'{du}<N(开账日)', '（开账以前的不算）'),
                 (f'{tc}=0', '类型不认得（从下拉选：销售、退货、补差价、退款）'),
                 (f'{pi}=-1', '型号不在【商品资料】里（先加上；那一行有红字的也不算）'),
                 (f'{b("li")}=-1', '出库位置不在【基础资料】④ 的位置清单里'),
                 (f'NOT({numok(K, L, M, S)})', '数量、单价、金额、国补补贴要填数字'),
                 (f'NOT(ISNUMBER({M}))', '没有金额（填单价，或直接填金额；送的填 0）'),
                 (f'AND(TRIM({b("gb")}&"")<>"",NOT({isgb}))', f'国补填「{YES}」或空着'),
                 (f'AND({isgb},ISNUMBER({S}),ISNUMBER({M}),ABS(N({S}))>ABS(N({M}))+0.005)', '国补补贴比金额还多'),
                 (f'AND(NOT({isgb}),{tr(S)}<>"")', f'注意：国补没选「{YES}」，填的补贴不算'),
                 (f'AND({isgb},国补单位序=0)', '注意：【基础资料】的国补往来单位不在【客户】表里（补贴算在「其他客户」）'),
                 (f'AND({tc}>={QTY_TYPES + 1},ISNUMBER({K}))', '注意：补差价、退款只算钱，数量不算'),
                 (f'AND({pi}>0,{tc}<={QTY_TYPES},NOT(ISNUMBER({K})))', '注意：没填数量（只算钱，不出库）'),
                 (f'AND({pi}=0,{tc}<={QTY_TYPES},ISNUMBER({K}))', '注意：没有型号（只算钱，不算库存和成本）'),
                 (STOP(pi), '注意：这个型号停用了'),
                 (f'AND({tr(b("cust"))}<>"",{ci}=0)', '注意：客户不在【客户】表里（应收汇总算在「其他客户」）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'{b("ctt")}=0'))
        helper(ws, r, c['ok'], f'=IF(AND({b("ctt")}=1,{du}>0,{du}>=N(开账日),NOT({red_of(tip)})),1,0)', INT)
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
    dv(ws, '=客户下拉', f'{c["cust"]}{R0}:{c["cust"]}{XS1}', warn=True, error='不在【客户】表里（照样可以用，应收汇总算在「其他客户」）')
    dv(ws, '=销货类型清单', f'{c["type"]}{R0}:{c["type"]}{XS1}')
    dv(ws, '=商品下拉', f'{c["code"]}{R0}:{c["code"]}{XS1}', warn=True, error='不在【商品资料】里（先加上，不然这一行不算）')
    dv(ws, '=位置下拉', f'{c["loc"]}{R0}:{c["loc"]}{XS1}')
    dv(ws, '=是清单', f'{c["gb"]}{R0}:{c["gb"]}{XS1}')
    finish(ws, c, XS_HIDDEN, c['tip'], XS1, last)
    print_to_last(ws, [c['date'], c['cust'], c['code'], c['amt']], 'BA', last, XS1)


# ───────────────────────────── 进货登记
def sheet_jh(ws):
    c = JHc
    last = list_sheet(ws, JH_SPEC, c, JH_HIDDEN, JH1, '进货登记',
                      '一行一个型号（照送货单）。日期、供应商空着＝跟上一行一样（同一张单第二行起可以不填）。★ 要填：日期、供应商、金额（填型号、数量就'
                      '自动带品名、单价，金额＝数量×单价，淡绿格都可以直接改）。类型（空着＝进货）决定正负，数量、金额都填正数：退货（退给供应商）、退款'
                      '（供应商退钱、让价）自动算负的；补差价、退款只填金额。入库位置空着＝【基础资料】的进货默认位置。付给供应商的钱记【资金台帐】（付货款），'
                      '厂家返利、价保抵货款的记【往来调整】。红字的行不算，改好就算。',
                      {'date': 12, 'no': 17, 'sup': 18, 'type': 8, 'code': 20, 'name': 14, 'cat': 8, 'brand': 8, 'loc': 9, 'qty': 8,
                       'price': 10, 'amt': 12, 'note': 20, 'tip': 44, **{k: 8 for k in JH_HIDDEN}},
                      'D4', TAB_ORANGE, note_h=62, hdr_h=62)
    B = lambda k, r: f'{c[k]}{r}'
    fm = {'date': DATE, 'code': TEXT, 'qty': NUM}
    prefix = pre('前缀_进', 'JH')
    for r in range(R0, JH1 + 1):
        for k in JH_INPUT:
            inp(ws, r, c[k], None, fm.get(k))
        b = lambda k: B(k, r)
        helper(ws, r, c['ctt'], f'=IF(LEN({b("date")}&{b("sup")}&{b("type")}&{b("code")}&{b("qty")}&{b("amt")}&{b("note")})>0,1,0)',
               INT)
        prev_su = f'{c["su"]}{r - 1}'
        du, su = chain(ws, c, r, 'su', lambda first: tr(b('sup')) if first else f'IF({tr(b("sup"))}="",{prev_su},{tr(b("sup"))})',
                       prefix)
        pi, si, tc, K, L, M = b('pi'), b('si'), b('tc'), b('qty'), b('price'), b('amt')
        helper(ws, r, c['si'], f'=IF({su}="",0,MAX(0,{lookup_pos("供应商键", "供应商有效", su)}))', INT)
        helper(ws, r, c['tc'], f'=IF({tr(b("type"))}="",1,IFERROR(MATCH({tr(b("type"))},进货类型清单,0),0))', INT)
        helper(ws, r, c['sg'], f'=IF(OR({tc}=2,{tc}=4),-1,1)', INT)
        helper(ws, r, c['pi'], '=' + lookup_pos('商品键', '商品有效', tr(b('code'))), INT)
        helper(ws, r, c['li'], '=' + loc_index(b('loc'), '进货位置序'), INT)
        for k, n_ in (('name', '商品品名'), ('cat', '商品品类'), ('brand', '商品品牌')):
            calc_cell(ws, r, c[k], f'=IF({pi}>0,INDEX({n_},{pi})&"","")')
        calc_cell(ws, r, c['price'], f'=IF({pi}>0,IF({tc}<={QTY_TYPES},IF(N(INDEX(商品进价,{pi}))<>0,INDEX(商品进价,{pi}),""),""),"")', PRICE)
        calc_cell(ws, r, c['amt'], f'=IF(AND(ISNUMBER({K}),ISNUMBER({L})),ROUND({K}*{L},2),"")', MONEY0)
        helper(ws, r, c['q'], f'=IF(AND(ISNUMBER({K}),{tc}>=1,{tc}<={QTY_TYPES}),{b("sg")}*ABS({K}),0)', NUM)
        helper(ws, r, c['a'], f'=IF(ISNUMBER({M}),{b("sg")}*ABS({M}),0)', MONEY0)
        tip = b('tip')
        pairs = [(f'AND({tr(b("date"))}<>"",{dateval(b("date"))}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填日期（一张单的第一行要填，下面可以空着）'),
                 (f'{du}<N(开账日)', '（开账以前的不算）'),
                 (f'{su}=""', '没填供应商（一张单的第一行要填，下面可以空着）'),
                 (f'{tc}=0', '类型不认得（从下拉选：进货、退货、补差价、退款）'),
                 (f'{pi}=-1', '型号不在【商品资料】里（先加上；那一行有红字的也不算）'),
                 (f'{b("li")}=-1', '入库位置不在【基础资料】④ 的位置清单里'),
                 (f'NOT({numok(K, L, M)})', '数量、单价、金额要填数字'),
                 (f'NOT(ISNUMBER({M}))', '没有金额（填单价，或直接填金额）'),
                 (f'AND({tc}>={QTY_TYPES + 1},ISNUMBER({K}))', '注意：补差价、退款只算钱，数量不算'),
                 (f'AND({pi}>0,{tc}<={QTY_TYPES},NOT(ISNUMBER({K})))', '注意：没填数量（只算钱，不入库）'),
                 (f'AND({pi}=0,{tc}<={QTY_TYPES},ISNUMBER({K}))', '注意：没有型号（只算钱，不算库存）'),
                 (STOP(pi), '注意：这个型号停用了'),
                 (f'AND({su}<>"",{si}=0)', '注意：供应商不在【供应商】表里（应付汇总算在「其他供应商」）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'{b("ctt")}=0'))
        helper(ws, r, c['ok'], f'=IF(AND({b("ctt")}=1,{du}>0,{du}>=N(开账日),NOT({red_of(tip)})),1,0)', INT)
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
    dv(ws, '=供应商下拉', f'{c["sup"]}{R0}:{c["sup"]}{JH1}', warn=True, error='不在【供应商】表里（照样可以用，应付汇总算在「其他供应商」）')
    dv(ws, '=进货类型清单', f'{c["type"]}{R0}:{c["type"]}{JH1}')
    dv(ws, '=商品下拉', f'{c["code"]}{R0}:{c["code"]}{JH1}', warn=True, error='不在【商品资料】里（先加上，不然这一行不算）')
    dv(ws, '=位置下拉', f'{c["loc"]}{R0}:{c["loc"]}{JH1}')
    finish(ws, c, JH_HIDDEN, c['tip'], JH1, last)
    print_to_last(ws, [c['date'], c['sup'], c['code'], c['amt']], 'BA', last, JH1)


# ───────────────────────────── 库存调整
def sheet_tz(ws):
    c = TZc
    last = list_sheet(ws, TZ_SPEC, c, TZ_HIDDEN, TZ1, '库存调整（调拨、盘盈、盘亏、报损）',
                      '调拨＝门店、仓库之间挪货（位置填调出的、调入位置填调进去的；只挪位置，不影响成本）。盘点时实际数量跟报表本【进销存】的结存不一样，'
                      '或者商品坏了报损，一笔一行，数量填差多少（正数）：盘盈＝多出来的（按当时的平均成本入库，没有平均成本的可以填金额），盘亏、报损＝少掉的'
                      '（按当时的平均成本出库）。盘盈盘亏、报损算进利润表的营业成本。位置空着＝【基础资料】的销货默认位置。',
                      {'date': 12, 'type': 12, 'code': 20, 'name': 16, 'loc': 14, 'loc2': 11, 'qty': 8, 'amt': 16, 'note': 24, 'tip': 44,
                       **{k: 8 for k in TZ_HIDDEN}},
                      'D4', TAB_ORANGE, note_h=48, hdr_h=66)
    B = lambda k, r: f'{c[k]}{r}'
    for r in range(R0, TZ1 + 1):
        for k in TZ_INPUT:
            inp(ws, r, c[k], None, {'date': DATE, 'code': TEXT, 'qty': NUM, 'amt': MONEY0}.get(k))
        b = lambda k: B(k, r)
        du, tc, pi, K, A = b('du'), b('tc'), b('pi'), b('qty'), b('amt')
        li, l2 = b('li'), b('l2')
        helper(ws, r, c['du'], '=' + dateval(b('date')), INT)
        helper(ws, r, c['tc'], f'=IF({tr(b("type"))}="",0,IFERROR(MATCH({tr(b("type"))},调整类型清单,0),0))', INT)
        helper(ws, r, c['sg'], f'=IF({tc}=2,1,IF(OR({tc}=3,{tc}=4),-1,0))', INT)
        helper(ws, r, c['pi'], '=' + lookup_pos('商品键', '商品有效', tr(b('code'))), INT)
        helper(ws, r, c['li'], '=' + loc_index(b('loc'), '销货位置序'), INT)
        helper(ws, r, c['l2'], f'=IF({tr(b("loc2"))}="",0,{loc_index(b("loc2"), "0")})', INT)
        calc_cell(ws, r, c['name'], f'=IF({pi}>0,INDEX(商品品名,{pi})&"","")')
        helper(ws, r, c['q'], f'=IF(ISNUMBER({K}),IF({tc}=1,ABS({K}),{b("sg")}*ABS({K})),0)', NUM)
        helper(ws, r, c['av'], f'=IF(AND({tc}=2,ISNUMBER({A})),ABS({A}),-1)', MONEY0)
        tip = b('tip')
        blank = 'LEN(' + '&'.join(b(k) for k in TZ_INPUT) + ')=0'
        pairs = [(f'AND({tr(b("date"))}<>"",{du}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填日期'),
                 (f'{du}<N(开账日)', '（开账以前的不算）'),
                 (f'{tc}=0', '没选类型（调拨、盘盈、盘亏、报损）'),
                 (f'{tr(b("code"))}=""', '没填型号'),
                 (f'{pi}=-1', '型号不在【商品资料】里（先加上；那一行有红字的也不算）'),
                 (f'{li}=-1', '位置不在【基础资料】④ 的位置清单里'),
                 (f'AND({tc}=1,{tr(b("loc2"))}="")', '调拨要填调入位置'),
                 (f'AND({tc}=1,{l2}=-1)', '调入位置不在【基础资料】④ 的位置清单里'),
                 (f'AND({tc}=1,{l2}={li})', '调入位置跟调出位置一样'),
                 (f'NOT({numok(K, A)})', '数量、金额要填数字'),
                 (f'N({K})=0', '没填数量'),
                 (f'AND({tc}<>1,{tr(b("loc2"))}<>"")', '注意：只有调拨才看调入位置'),
                 (f'AND({tc}<>2,ISNUMBER({A}))', '注意：只有盘盈才看金额（盘亏、报损按当时的平均成本）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
        helper(ws, r, c['ok'], f'=IF(AND({du}>0,{du}>=N(开账日),{pi}>0,NOT({red_of(tip)}),NOT({blank})),1,0)', INT)
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
    dv(ws, '=调整类型清单', f'{c["type"]}{R0}:{c["type"]}{TZ1}')
    dv(ws, '=商品下拉', f'{c["code"]}{R0}:{c["code"]}{TZ1}', warn=True, error='不在【商品资料】里（先加上，不然这一行不算）')
    dv(ws, '=位置下拉', f'{c["loc"]}{R0}:{c["loc2"]}{TZ1}')
    finish(ws, c, TZ_HIDDEN, c['tip'], TZ1, last)
    print_to_last(ws, [c['date'], c['code'], c['qty']], 'Z', last, TZ1)


# ───────────────────────────── 往来调整
def sheet_wt(ws):
    c = WTc
    last = list_sheet(ws, WT_SPEC, c, WT_HIDDEN, WT1, '往来调整（不经过账户的冲帐）',
                      '不经过账户的往来冲帐一笔一行，金额填正数：返利抵货款、价保补差＝厂家的返利、价保直接抵我们欠他的货款（填供应商；冲应付、冲减营业成本）；'
                      '销售折让＝事后给客户的让价（填客户；冲应收、冲减营业收入）；坏账核销＝收不回来的（填客户；冲应收，记营业外支出；国补被驳回、'
                      '顾客又不补的也记这里，客户填国补补贴）。厂家打钱的返利记【资金台帐】（厂家返利）。',
                      {'date': 12, 'type': 12, 'cust': 18, 'sup': 18, 'amt': 13, 'note': 30, 'tip': 40, **{k: 8 for k in WT_HIDDEN}},
                      'C4', TAB_ORANGE, note_h=48, hdr_h=46)
    B = lambda k, r: f'{c[k]}{r}'
    for r in range(R0, WT1 + 1):
        for k in WT_INPUT:
            inp(ws, r, c[k], None, {'date': DATE, 'amt': MONEY0}.get(k))
        b = lambda k: B(k, r)
        du, tc, ci, si, A = b('du'), b('tc'), b('ci'), b('si'), b('amt')
        cu, su = tr(b('cust')), tr(b('sup'))
        helper(ws, r, c['du'], '=' + dateval(b('date')), INT)
        helper(ws, r, c['tc'], f'=IF({tr(b("type"))}="",0,IFERROR(MATCH({tr(b("type"))},往来调整类型清单,0),0))', INT)
        helper(ws, r, c['ci'], f'=IF({cu}="",-1,MAX(0,{lookup_pos("客户键", "客户有效", cu)}))', INT)
        helper(ws, r, c['si'], f'=IF({su}="",-1,MAX(0,{lookup_pos("供应商键", "供应商有效", su)}))', INT)
        helper(ws, r, c['a'], f'=IF(ISNUMBER({A}),ABS({A}),0)', MONEY0)
        tip = b('tip')
        blank = 'LEN(' + '&'.join(b(k) for k in WT_INPUT) + ')=0'
        sup_t = f'OR({tc}=1,{tc}=2)'
        cus_t = f'OR({tc}=3,{tc}=4)'
        pairs = [(f'AND({tr(b("date"))}<>"",{du}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填日期'),
                 (f'{du}<N(开账日)', '（开账以前的不算）'),
                 (f'{tc}=0', '没选类型（返利抵货款、价保补差、销售折让、坏账核销）'),
                 (f'AND({sup_t},{su}="")', '返利抵货款、价保补差要填供应商'),
                 (f'AND({cus_t},{cu}="")', '销售折让、坏账核销要填客户'),
                 (f'AND({sup_t},{cu}<>"")', '返利抵货款、价保补差只填供应商（客户不用填）'),
                 (f'AND({cus_t},{su}<>"")', '销售折让、坏账核销只填客户（供应商不用填）'),
                 (f'OR(NOT(ISNUMBER({A})),N({A})=0)', '金额要填数字（正数）'),
                 (f'AND({sup_t},{si}=0)', '注意：供应商不在【供应商】表里（应付汇总算在「其他供应商」）'),
                 (f'AND({cus_t},{ci}=0)', '注意：客户不在【客户】表里（应收汇总算在「其他客户」）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
        helper(ws, r, c['ok'], f'=IF(AND({du}>0,{du}>=N(开账日),{tc}>0,NOT({red_of(tip)}),NOT({blank})),1,0)', INT)
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
    dv(ws, '=往来调整类型清单', f'{c["type"]}{R0}:{c["type"]}{WT1}')
    dv(ws, '=客户下拉', f'{c["cust"]}{R0}:{c["cust"]}{WT1}', warn=True)
    dv(ws, '=供应商下拉', f'{c["sup"]}{R0}:{c["sup"]}{WT1}', warn=True)
    finish(ws, c, WT_HIDDEN, c['tip'], WT1, last)
    print_to_last(ws, [c['date'], c['amt']], 'Z', last, WT1)
