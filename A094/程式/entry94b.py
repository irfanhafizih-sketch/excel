"""A094 录入本（二）：销货登记、进货登记、收款登记、付款登记、库存调整、预订登记。
一张单第二行起日期、客户（供应商）可以空着（跟上一行一样）；单据编号淡绿＝前缀-日期-当天第几张（日期或客户换了就是新的一张）。
每一行的公式只看自己这一行、上一行和主档（商品、客户、供应商、预订），录一笔、改一格都很快。"""
from ebase94 import *


def pre(name, default):
    return f'IF(TRIM({name}&"")="","{default}",TRIM({name}&""))'


def chain(ws, c, r, party_col, prefix):
    """du / cu (or su) / nw / sq / bn and the 淡绿 单据编号 of a slip-style table row; returns the cell refs"""
    B = lambda k: f'{c[k]}{r}'
    P = lambda k: f'{c[k]}{r - 1}'
    first = r == R0
    pk = 'cu' if 'cu' in c else 'su'
    helper(ws, r, c['du'], ('=' + dateval(B('date'))) if first else f'=IF({tr(B("date"))}="",{P("du")},{dateval(B("date"))})', INT)
    helper(ws, r, c[pk], f'={tr(B(party_col))}' if first else f'=IF({tr(B(party_col))}="",{P(pk)},{tr(B(party_col))})')
    helper(ws, r, c['nw'], '=1' if first else f'=IF(OR({B("du")}<>{P("du")},{B(pk)}<>{P(pk)}),1,0)', INT)
    helper(ws, r, c['sq'], '=1' if first else f'=IF({B("nw")}=1,IF({B("du")}={P("du")},{P("sq")}+1,1),{P("sq")})', INT)
    newno = f'IF({B("du")}>0,{prefix}&"-"&TEXT({B("du")},"yyyy-mm-dd")&"-"&TEXT({B("sq")},"00000"),"")'
    f = (f'=IF({B("ctt")}=1,{newno},"")' if first else
         f'=IF({B("ctt")}=1,IF({B("nw")}=1,{newno},{P("bn")}),"")')
    calc_cell(ws, r, c['no'], f, TEXT)
    helper(ws, r, c['bn'], f'=IF({tr(B("no"))}<>"",{tr(B("no"))},"")' if first else
           f'=IF({tr(B("no"))}<>"",{tr(B("no"))},{P("bn")})')
    return B('du'), B(pk)


# ───────────────────────────── 销货登记
def sheet_xs(ws):
    c = XSc
    last = list_sheet(ws, XS_SPEC, c, XS_HIDDEN, XS1, '销货登记',
                      '一行一个商品（照销售单：日期、单据编号、客户、地址、电话，品名、规格、单位、数量、单价、金额、件数、备注）。同一张单第二行起，'
                      '日期、客户可以空着（跟上一行一样）。★ 要填：日期、客户、金额（填产品编码、数量就自动带品名、单价，金额＝数量×单价）。'
                      '类型（空着＝销售）决定正负，数量、金额、已收都填正数：退货、换货退回、退款自动算负的；换货＝同一张单两行（退回的那件「换货退回」、'
                      '换出去的那件「换货发出」）；补差价、退款只填金额。送货费、安装费这种不填产品编码，只填品名和金额。已收＝当时收的钱（后来收的记'
                      '【收款登记】）。淡绿格是自动带的，可以直接改。红字的行不算，改好就算。打印销售单到【销售单】。',
                      {'date': 12, 'no': 22, 'cust': 20, 'addr': 22, 'phone': 13, 'type': 9, 'code': 12, 'name': 22, 'spec': 14,
                       'unit': 6, 'qty': 8, 'price': 10, 'amt': 12, 'pcs': 6, 'rcv': 11, 'unpaid': 11, 'way': 9, 'note': 18, 'tip': 44,
                       **{k: 8 for k in XS_HIDDEN}},
                      'D4', TAB_ORANGE, note_h=74, hdr_h=62)
    B = lambda k, r: f'{c[k]}{r}'
    fm = {'date': DATE, 'code': TEXT, 'qty': NUM, 'rcv': MONEY0}
    prefix = pre('前缀_销', 'XSD')
    for r in range(R0, XS1 + 1):
        for k in XS_INPUT:
            inp(ws, r, c[k], None, fm.get(k))
        b = lambda k: B(k, r)
        helper(ws, r, c['ctt'], f'=IF(LEN({b("date")}&{b("cust")}&{b("type")}&{b("code")}&{b("name")}&{b("qty")}&{b("amt")}'
                                f'&{b("rcv")}&{b("note")})>0,1,0)', INT)
        du, cu = chain(ws, c, r, 'cust', prefix)
        pi, ci, tc, K, L, M = b('pi'), b('ci'), b('tc'), b('qty'), b('price'), b('amt')
        helper(ws, r, c['ci'], f'=IF({cu}="",0,MAX(0,{lookup_pos("客户键", "客户有效", cu)}))', INT)
        helper(ws, r, c['tc'], f'=IF({tr(b("type"))}="",1,IFERROR(MATCH({tr(b("type"))},销货类型,0),0))', INT)
        helper(ws, r, c['sg'], f'=IF(OR({tc}=2,{tc}=3,{tc}=6),-1,1)', INT)
        helper(ws, r, c['pi'], '=' + lookup_pos('商品键', '商品有效', tr(b('code'))), INT)
        calc_cell(ws, r, c['addr'], f'=IF(AND({b("ctt")}=1,{ci}>0),INDEX(客户地址,MAX(1,{ci}))&"","")')
        calc_cell(ws, r, c['phone'], f'=IF(AND({b("ctt")}=1,{ci}>0),INDEX(客户电话,MAX(1,{ci}))&"","")', TEXT)
        for k, n_ in (('name', '商品品名'), ('spec', '商品规格'), ('unit', '商品单位')):
            calc_cell(ws, r, c[k], f'=IF({pi}>0,INDEX({n_},{pi})&"","")')
        yk = esc(f'{cu}&"|"&{tr(b("code"))}')
        ypos = f'MATCH({yk},预订键,0)'
        ref = f'IF(N(INDEX(商品售价,{pi}))<>0,INDEX(商品售价,{pi}),"")'
        calc_cell(ws, r, c['price'], f'=IF({pi}>0,IF({tc}<={QTY_TYPES},IFERROR(IF(N(INDEX(预订单价,{ypos}))>0,'
                                     f'INDEX(预订单价,{ypos}),{ref}),{ref}),""),"")', PRICE)
        calc_cell(ws, r, c['amt'], f'=IF(AND(ISNUMBER({K}),ISNUMBER({L})),ROUND({K}*{L},2),"")', MONEY0)
        calc_cell(ws, r, c['pcs'], f'=IF({pi}>0,IF(AND(ISNUMBER({K}),N(INDEX(商品件数,{pi}))>0),ABS({K})*INDEX(商品件数,{pi}),""),"")', NUM)
        helper(ws, r, c['q'], f'=IF(AND(ISNUMBER({K}),{tc}>=1,{tc}<={QTY_TYPES}),{b("sg")}*ABS({K}),0)', NUM)
        helper(ws, r, c['a'], f'=IF(ISNUMBER({M}),{b("sg")}*ABS({M}),0)', MONEY0)
        helper(ws, r, c['rv'], f'=IF(ISNUMBER({b("rcv")}),{b("sg")}*ABS({b("rcv")}),0)', MONEY0)
        auto(ws, r, c['unpaid'], f'=IF({b("ctt")}=1,IF(ISNUMBER({M}),{b("a")}-{b("rv")},""),"")', MONEYZ)
        tip = b('tip')
        stop = f'IF({pi}>0,TRIM(INDEX(商品停用,{pi})&"")="是",FALSE)'
        pairs = [(f'AND({tr(b("date"))}<>"",{dateval(b("date"))}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填日期（一张单的第一行要填，下面可以空着）'),
                 (f'{du}<N(开账日)', '（开账以前的不算）'),
                 (f'{cu}=""', '没填客户（一张单的第一行要填，下面可以空着）'),
                 (f'{tc}=0', '类型不认得（从下拉选：销售、退货、换货退回、换货发出、补差价、退款）'),
                 (f'{pi}=-1', '产品编码不在【商品资料】里（先加上；那一行有红字的也不算）'),
                 (f'NOT({numok(K, L, M, b("rcv"))})', '数量、单价、金额、已收要填数字'),
                 (f'NOT(ISNUMBER({M}))', '没有金额（填单价，或直接填金额；送的填 0）'),
                 (f'AND({tc}>={QTY_TYPES + 1},ISNUMBER({K}))', '注意：补差价、退款只算钱，数量不算'),
                 (f'AND({pi}>0,{tc}<={QTY_TYPES},NOT(ISNUMBER({K})))', '注意：没填数量（只算钱，不出库）'),
                 (f'AND({pi}=0,{tc}<={QTY_TYPES},ISNUMBER({K}))', '注意：没有产品编码（只算钱，不算库存和成本）'),
                 (stop, '注意：这个商品停用了'),
                 (f'AND({cu}<>"",{ci}=0)', '注意：客户不在【客户】表里（应收汇总算在「其他客户」）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'{b("ctt")}=0'))
        helper(ws, r, c['ok'], f'=IF(AND({b("ctt")}=1,{du}>0,{du}>=N(开账日),NOT({red_of(tip)})),1,0)', INT)
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
        helper(ws, r, c['mf'], f'=IF({b("ok")}=1,IF(单_号<>"",IF({b("bn")}=单_号,1,0),IF(AND({cu}=单_客户,{du}>=单_起,{du}<=单_止),1,0)),0)',
               INT)
        helper(ws, r, c['mc'], f'={b("mf")}' if r == R0 else f'={c["mc"]}{r - 1}+{b("mf")}', INT)
    dv(ws, '=客户下拉', f'{c["cust"]}{R0}:{c["cust"]}{XS1}', warn=True, error='不在【客户】表里（照样可以用，应收汇总算在「其他客户」）')
    dv(ws, '=销货类型', f'{c["type"]}{R0}:{c["type"]}{XS1}')
    dv(ws, '=商品下拉', f'{c["code"]}{R0}:{c["code"]}{XS1}', warn=True, error='不在【商品资料】里（先加上，不然这一行不算）')
    dv(ws, '=结算方式下拉', f'{c["way"]}{R0}:{c["way"]}{XS1}', warn=True)
    finish(ws, c, XS_HIDDEN, c['tip'], XS1, last)
    print_to_last(ws, [c['date'], c['cust'], c['code'], c['amt']], 'BA', last, XS1)


# ───────────────────────────── 进货登记
def sheet_jh(ws):
    c = JHc
    last = list_sheet(ws, JH_SPEC, c, JH_HIDDEN, JH1, '进货登记',
                      '一行一个商品（照送货单）。同一张单第二行起，日期、供应商可以空着（跟上一行一样）。★ 要填：日期、供应商、金额（填产品编码、数量'
                      '就自动带品名、单价，金额＝数量×单价）。类型（空着＝进货）决定正负，数量、金额、已付都填正数：退货（退给供应商）、换货退回、退款'
                      '（供应商退钱、让价）自动算负的；补差价、退款只填金额。已付＝当时付的钱（后来付的记【付款登记】）。'
                      '厂家返货（客户预订的货到了）：「预订客户」填是哪个客户预订的，就自动核销那个客户的预订（只有一个客户预订这个产品的，不填也会核销）。',
                      {'date': 12, 'no': 22, 'sup': 20, 'type': 9, 'code': 12, 'name': 22, 'spec': 14, 'unit': 6, 'qty': 8, 'price': 10,
                       'amt': 12, 'pcs': 6, 'paid': 11, 'unpaid': 11, 'way': 9, 'tag': 16, 'note': 18, 'tip': 44,
                       **{k: 8 for k in JH_HIDDEN}},
                      'D4', TAB_ORANGE, note_h=70, hdr_h=62)
    B = lambda k, r: f'{c[k]}{r}'
    fm = {'date': DATE, 'code': TEXT, 'qty': NUM, 'paid': MONEY0}
    prefix = pre('前缀_进', 'JHD')
    for r in range(R0, JH1 + 1):
        for k in JH_INPUT:
            inp(ws, r, c[k], None, fm.get(k))
        b = lambda k: B(k, r)
        helper(ws, r, c['ctt'], f'=IF(LEN({b("date")}&{b("sup")}&{b("type")}&{b("code")}&{b("name")}&{b("qty")}&{b("amt")}'
                                f'&{b("paid")}&{b("tag")}&{b("note")})>0,1,0)', INT)
        du, su = chain(ws, c, r, 'sup', prefix)
        pi, si, tc, K, L, M = b('pi'), b('si'), b('tc'), b('qty'), b('price'), b('amt')
        helper(ws, r, c['si'], f'=IF({su}="",0,MAX(0,{lookup_pos("供应商键", "供应商有效", su)}))', INT)
        helper(ws, r, c['tc'], f'=IF({tr(b("type"))}="",1,IFERROR(MATCH({tr(b("type"))},进货类型,0),0))', INT)
        helper(ws, r, c['sg'], f'=IF(OR({tc}=2,{tc}=3,{tc}=6),-1,1)', INT)
        helper(ws, r, c['pi'], '=' + lookup_pos('商品键', '商品有效', tr(b('code'))), INT)
        for k, n_ in (('name', '商品品名'), ('spec', '商品规格'), ('unit', '商品单位')):
            calc_cell(ws, r, c[k], f'=IF({pi}>0,INDEX({n_},{pi})&"","")')
        calc_cell(ws, r, c['price'], f'=IF({pi}>0,IF({tc}<={QTY_TYPES},IF(N(INDEX(商品进价,{pi}))<>0,INDEX(商品进价,{pi}),""),""),"")', PRICE)
        calc_cell(ws, r, c['amt'], f'=IF(AND(ISNUMBER({K}),ISNUMBER({L})),ROUND({K}*{L},2),"")', MONEY0)
        calc_cell(ws, r, c['pcs'], f'=IF({pi}>0,IF(AND(ISNUMBER({K}),N(INDEX(商品件数,{pi}))>0),ABS({K})*INDEX(商品件数,{pi}),""),"")', NUM)
        helper(ws, r, c['q'], f'=IF(AND(ISNUMBER({K}),{tc}>=1,{tc}<={QTY_TYPES}),{b("sg")}*ABS({K}),0)', NUM)
        helper(ws, r, c['a'], f'=IF(ISNUMBER({M}),{b("sg")}*ABS({M}),0)', MONEY0)
        helper(ws, r, c['pd'], f'=IF(ISNUMBER({b("paid")}),{b("sg")}*ABS({b("paid")}),0)', MONEY0)
        helper(ws, r, c['tg'], f'={tr(b("tag"))}')
        auto(ws, r, c['unpaid'], f'=IF({b("ctt")}=1,IF(ISNUMBER({M}),{b("a")}-{b("pd")},""),"")', MONEYZ)
        tip = b('tip')
        tg = b('tg')
        stop = f'IF({pi}>0,TRIM(INDEX(商品停用,{pi})&"")="是",FALSE)'
        tagkey = tg + '&"|"&' + tr(b('code'))
        pairs = [(f'AND({tr(b("date"))}<>"",{dateval(b("date"))}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填日期（一张单的第一行要填，下面可以空着）'),
                 (f'{du}<N(开账日)', '（开账以前的不算）'),
                 (f'{su}=""', '没填供应商（一张单的第一行要填，下面可以空着）'),
                 (f'{tc}=0', '类型不认得（从下拉选：进货、退货、换货退回、换货收货、补差价、退款）'),
                 (f'{pi}=-1', '产品编码不在【商品资料】里（先加上；那一行有红字的也不算）'),
                 (f'NOT({numok(K, L, M, b("paid"))})', '数量、单价、金额、已付要填数字'),
                 (f'NOT(ISNUMBER({M}))', '没有金额（填单价，或直接填金额）'),
                 (f'AND({tc}>={QTY_TYPES + 1},ISNUMBER({K}))', '注意：补差价、退款只算钱，数量不算'),
                 (f'AND({pi}>0,{tc}<={QTY_TYPES},NOT(ISNUMBER({K})))', '注意：没填数量（只算钱，不入库）'),
                 (f'AND({pi}=0,{tc}<={QTY_TYPES},ISNUMBER({K}))', '注意：没有产品编码（只算钱，不算库存）'),
                 (f'AND({tg}<>"",OR({pi}<=0,{tc}=2,{tc}=3,{tc}>={QTY_TYPES + 1}))', '注意：退货、补差价、退款、没有产品编码的不核销预订'),
                 (f'AND({tg}<>"",ISNA(MATCH({esc(tagkey)},预订键,0)))',
                  '注意：这个客户没有预订这个产品（不会核销）'),
                 (stop, '注意：这个商品停用了'),
                 (f'AND({su}<>"",{si}=0)', '注意：供应商不在【供应商】表里（应付汇总算在「其他供应商」）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'{b("ctt")}=0'))
        helper(ws, r, c['ok'], f'=IF(AND({b("ctt")}=1,{du}>0,{du}>=N(开账日),NOT({red_of(tip)})),1,0)', INT)
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
    dv(ws, '=供应商下拉', f'{c["sup"]}{R0}:{c["sup"]}{JH1}', warn=True, error='不在【供应商】表里（照样可以用，应付汇总算在「其他供应商」）')
    dv(ws, '=进货类型', f'{c["type"]}{R0}:{c["type"]}{JH1}')
    dv(ws, '=商品下拉', f'{c["code"]}{R0}:{c["code"]}{JH1}', warn=True, error='不在【商品资料】里（先加上，不然这一行不算）')
    dv(ws, '=结算方式下拉', f'{c["way"]}{R0}:{c["way"]}{JH1}', warn=True)
    dv(ws, '=客户下拉', f'{c["tag"]}{R0}:{c["tag"]}{JH1}', warn=True, error='不在【客户】表里（照样可以用，要跟预订登记的客户名称一样）')
    finish(ws, c, JH_HIDDEN, c['tip'], JH1, last)
    print_to_last(ws, [c['date'], c['sup'], c['code'], c['amt']], 'BA', last, JH1)


# ───────────────────────────── 收款登记、付款登记
def sheet_pay(ws, kind):
    sk = kind == 'sk'
    c = SKc if sk else FKc
    spec = SK_SPEC if sk else FK_SPEC
    hidden = SK_HIDDEN if sk else FK_HIDDEN
    inputs = SK_INPUT if sk else FK_INPUT
    r1 = SK1 if sk else FK1
    who = '客户' if sk else '供应商'
    pcol = 'cust' if sk else 'sup'
    txt = (f'后来收的钱（客户回款、补的尾款）一笔一行；退钱给客户填负数。销货时当场收的填在【销货登记】的「已收」，预订收的定金填在【预订登记】，'
           f'都不要再记在这里。' if sk else
           '后来付给供应商的钱一笔一行；供应商退钱给我们填负数。进货时当场付的填在【进货登记】的「已付」，不要再记在这里。')
    last = list_sheet(ws, spec, c, hidden, r1, '收款登记' if sk else '付款登记', txt,
                      {'date': 12, pcol: 22, 'amt': 13, 'way': 10, 'ref': 20, 'note': 26, 'tip': 40, **{k: 8 for k in hidden}},
                      'C4', TAB_ORANGE, note_h=34, hdr_h=44)
    B = lambda k, r: f'{c[k]}{r}'
    pk = 'cu' if sk else 'su'
    ik = 'ci' if sk else 'si'
    for r in range(R0, r1 + 1):
        for k in inputs:
            inp(ws, r, c[k], None, {'date': DATE, 'amt': MONEY0, 'ref': TEXT}.get(k))
        b = lambda k: B(k, r)
        du, pu, amt = b('du'), b(pk), b('amt')
        helper(ws, r, c['du'], '=' + dateval(b('date')), INT)
        helper(ws, r, c[pk], f'={tr(b(pcol))}')
        keyn, okn = ('客户键', '客户有效') if sk else ('供应商键', '供应商有效')
        helper(ws, r, c[ik], f'=IF({pu}="",0,MAX(0,{lookup_pos(keyn, okn, pu)}))', INT)
        tip = b('tip')
        blank = 'LEN(' + '&'.join(b(k) for k in inputs) + ')=0'
        pairs = [(f'AND({tr(b("date"))}<>"",{du}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填日期'),
                 (f'{du}<N(开账日)', '（开账以前的不算）'),
                 (f'{pu}=""', f'没填{who}'),
                 (f'NOT(ISNUMBER({amt}))', '没填金额（要填数字）'),
                 (f'AND({pu}<>"",{b(ik)}=0)', f'注意：{who}不在【{who}】表里（汇总算在「其他{who}」）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
        helper(ws, r, c['ok'], f'=IF(AND({du}>0,{du}>=N(开账日),NOT({red_of(tip)}),NOT({blank})),1,0)', INT)
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
    dv(ws, '=客户下拉' if sk else '=供应商下拉', f'{c[pcol]}{R0}:{c[pcol]}{r1}', warn=True,
       error=f'不在【{who}】表里（照样可以用）')
    dv(ws, '=结算方式下拉', f'{c["way"]}{R0}:{c["way"]}{r1}', warn=True)
    finish(ws, c, hidden, c['tip'], r1, last)
    print_to_last(ws, [c['date'], c[pcol], c['amt']], 'Z', last, r1)


# ───────────────────────────── 库存调整
def sheet_tz(ws):
    c = TZc
    last = list_sheet(ws, TZ_SPEC, c, TZ_HIDDEN, TZ1, '库存调整（盘盈、盘亏、报损）',
                      '盘点时实际数量跟报表本【库存结存】的结存数量不一样，或者商品坏了报损，一笔一行：数量填差多少（正数）。盘盈＝多出来的（按当时的'
                      '平均成本入库，没有平均成本的可以填金额），盘亏、报损＝少掉的（按当时的平均成本出库）。盘盈盘亏算进利润（报表本【利润汇总】）。',
                      {'date': 12, 'type': 14, 'code': 12, 'name': 22, 'spec': 14, 'unit': 6, 'qty': 10, 'amt': 16, 'note': 24, 'tip': 44,
                       **{k: 8 for k in TZ_HIDDEN}},
                      'D4', TAB_ORANGE, note_h=40, hdr_h=60)
    B = lambda k, r: f'{c[k]}{r}'
    for r in range(R0, TZ1 + 1):
        for k in TZ_INPUT:
            inp(ws, r, c[k], None, {'date': DATE, 'code': TEXT, 'qty': NUM, 'amt': MONEY0}.get(k))
        b = lambda k: B(k, r)
        du, tc, pi, K, A = b('du'), b('tc'), b('pi'), b('qty'), b('amt')
        helper(ws, r, c['du'], '=' + dateval(b('date')), INT)
        helper(ws, r, c['tc'], f'=IF({tr(b("type"))}="",0,IFERROR(MATCH({tr(b("type"))},调整类型,0),0))', INT)
        helper(ws, r, c['sg'], f'=IF({tc}=1,1,-1)', INT)
        helper(ws, r, c['pi'], '=' + lookup_pos('商品键', '商品有效', tr(b('code'))), INT)
        for k, n_ in (('name', '商品品名'), ('spec', '商品规格'), ('unit', '商品单位')):
            calc_cell(ws, r, c[k], f'=IF({pi}>0,INDEX({n_},{pi})&"","")')
        helper(ws, r, c['q'], f'=IF(AND(ISNUMBER({K}),{tc}>0),{b("sg")}*ABS({K}),0)', NUM)
        helper(ws, r, c['av'], f'=IF(AND({tc}=1,ISNUMBER({A})),ABS({A}),"")', MONEY0)
        tip = b('tip')
        blank = 'LEN(' + '&'.join(b(k) for k in TZ_INPUT) + ')=0'
        pairs = [(f'AND({tr(b("date"))}<>"",{du}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填日期'),
                 (f'{du}<N(开账日)', '（开账以前的不算）'),
                 (f'{tc}=0', '没选类型（盘盈、盘亏、报损）'),
                 (f'{tr(b("code"))}=""', '没填产品编码'),
                 (f'{pi}=-1', '产品编码不在【商品资料】里（先加上；那一行有红字的也不算）'),
                 (f'NOT({numok(K, A)})', '数量、金额要填数字'),
                 (f'N({K})=0', '没填数量'),
                 (f'AND({tc}>1,ISNUMBER({A}))', '注意：盘亏、报损按当时的平均成本算，金额不用填（不算）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
        helper(ws, r, c['ok'], f'=IF(AND({du}>0,{du}>=N(开账日),{pi}>0,NOT({red_of(tip)}),NOT({blank})),1,0)', INT)
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
    dv(ws, '=调整类型', f'{c["type"]}{R0}:{c["type"]}{TZ1}')
    dv(ws, '=商品下拉', f'{c["code"]}{R0}:{c["code"]}{TZ1}', warn=True, error='不在【商品资料】里（先加上，不然这一行不算）')
    finish(ws, c, TZ_HIDDEN, c['tip'], TZ1, last)
    print_to_last(ws, [c['date'], c['code'], c['qty']], 'Z', last, TZ1)


# ───────────────────────────── 预订登记
def sheet_yd(ws):
    c = YDc
    last = list_sheet(ws, YD_SPEC, c, YD_HIDDEN, YD1, '预订登记（预订单）',
                      '客户预订（店里没货，要向厂家订）一行一个商品。同一张单第二行起，预订日期、客户名称可以空着（跟上一行一样）。★ 要填：预订日期、'
                      '客户名称、产品编码、预订数量。定金＝客户交的钱（算收款，不要再记收款登记）。向厂家订了货填「向厂家订货日期」。'
                      '自动核销：厂家来货在【进货登记】填「预订客户」（只有一个客户预订这个产品的，不填也会核销）＝到货；卖给这个客户（同一个产品）＝出库；'
                      '到货、出库、还差多少到报表本【预订跟踪】看。客户不要了选「作废」（定金退给客户记收款登记负数）。',
                      {'date': 12, 'no': 20, 'cust': 20, 'phone': 13, 'code': 12, 'name': 22, 'spec': 14, 'unit': 6, 'qty': 9,
                       'price': 10, 'amt': 12, 'dep': 11, 'sup': 20, 'odate': 14, 'ddate': 13, 'void': 8, 'note': 18, 'tip': 44,
                       **{k: 8 for k in YD_HIDDEN}},
                      'D4', TAB_ORANGE, note_h=72, hdr_h=62)
    B = lambda k, r: f'{c[k]}{r}'
    fm = {'date': DATE, 'code': TEXT, 'qty': NUM, 'dep': MONEY0, 'odate': DATE, 'ddate': DATE}
    prefix = pre('前缀_订', 'YD')
    for r in range(R0, YD1 + 1):
        for k in YD_INPUT:
            inp(ws, r, c[k], None, fm.get(k))
        b = lambda k: B(k, r)
        helper(ws, r, c['ctt'], f'=IF(LEN({b("date")}&{b("cust")}&{b("code")}&{b("qty")}&{b("dep")}&{b("odate")}&{b("ddate")}'
                                f'&{b("void")}&{b("note")})>0,1,0)', INT)
        du, cu = chain(ws, c, r, 'cust', prefix)
        pi, ci, K, L, M = b('pi'), b('ci'), b('qty'), b('price'), b('amt')
        helper(ws, r, c['ci'], f'=IF({cu}="",0,MAX(0,{lookup_pos("客户键", "客户有效", cu)}))', INT)
        helper(ws, r, c['pi'], '=' + lookup_pos('商品键', '商品有效', tr(b('code'))), INT)
        calc_cell(ws, r, c['phone'], f'=IF(AND({b("ctt")}=1,{ci}>0),INDEX(客户电话,MAX(1,{ci}))&"","")', TEXT)
        for k, n_ in (('name', '商品品名'), ('spec', '商品规格'), ('unit', '商品单位'), ('sup', '商品供应商')):
            calc_cell(ws, r, c[k], f'=IF({pi}>0,INDEX({n_},{pi})&"","")')
        calc_cell(ws, r, c['price'], f'=IF({pi}>0,IF(N(INDEX(商品售价,{pi}))<>0,INDEX(商品售价,{pi}),""),"")', PRICE)
        calc_cell(ws, r, c['amt'], f'=IF(AND(ISNUMBER({K}),ISNUMBER({L})),ROUND({K}*{L},2),"")', MONEY0)
        helper(ws, r, c['gk'], f'=IF(AND({cu}<>"",{tr(b("code"))}<>""),{cu}&"|"&{tr(b("code"))},"")')
        tip = b('tip')
        void = f'{tr(b("void"))}="{VOID}"'
        pairs = [(f'AND({tr(b("date"))}<>"",{dateval(b("date"))}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填预订日期（一张单的第一行要填，下面可以空着）'),
                 (f'{du}<N(开账日)', '（开账以前的不算）'),
                 (f'{cu}=""', '没填客户名称（一张单的第一行要填，下面可以空着）'),
                 (f'{tr(b("code"))}=""', '没填产品编码'),
                 (f'{pi}=-1', '产品编码不在【商品资料】里（先加上；那一行有红字的也不算）'),
                 (f'NOT({numok(K, L, M, b("dep"))})', '数量、单价、金额、定金要填数字'),
                 (f'N({K})<=0', '预订数量要填（正数）'),
                 (f'OR(AND({tr(b("odate"))}<>"",{dateval(b("odate"))}=0),AND({tr(b("ddate"))}<>"",{dateval(b("ddate"))}=0))',
                  '订货日期、交货日期不对（例如 2026-12-01）'),
                 (f'AND({tr(b("void"))}<>"",NOT({void}))', f'作废栏只能选「{VOID}」'),
                 (void, '（作废了，不核销；定金照样算收款，退给客户记收款登记负数）'),
                 (f'AND({cu}<>"",{ci}=0)', '注意：客户不在【客户】表里（要跟销货登记的客户名称一样才会核销）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'{b("ctt")}=0'))
        red = red_of(tip)
        helper(ws, r, c['ok'], f'=IF(AND({b("ctt")}=1,{du}>0,{du}>=N(开账日),{pi}>0,NOT({red}),NOT({void})),1,0)', INT)
        helper(ws, r, c['dp'], f'=IF(AND({b("ctt")}=1,{du}>0,{du}>=N(开账日),NOT({red}),ISNUMBER({b("dep")})),{b("dep")},0)', MONEY0)
        helper(ws, r, c['err'], f'=IF({red},1,0)', INT)
        helper(ws, r, c['od'], '=' + dateval(b('odate')), INT)
        helper(ws, r, c['dd'], '=' + dateval(b('ddate')), INT)
        helper(ws, r, c['vd'], f'=IF(AND({b("ctt")}=1,{du}>=N(开账日),{du}>0,NOT({red}),{void}),1,0)', INT)
    dv(ws, '=客户下拉', f'{c["cust"]}{R0}:{c["cust"]}{YD1}', warn=True, error='不在【客户】表里（照样可以用）')
    dv(ws, '=商品下拉', f'{c["code"]}{R0}:{c["code"]}{YD1}', warn=True, error='不在【商品资料】里（先加上，不然这一行不算）')
    dv(ws, '=供应商下拉', f'{c["sup"]}{R0}:{c["sup"]}{YD1}', warn=True)
    dv(ws, f"='{JC}'!$Q$5", f'{c["void"]}{R0}:{c["void"]}{YD1}')
    finish(ws, c, YD_HIDDEN, c['tip'], YD1, last)
    print_to_last(ws, [c['date'], c['cust'], c['code']], 'BA', last, YD1)
    nm('预订键', yd_('gk'))
    nm('预订单价', yd_('price'))
