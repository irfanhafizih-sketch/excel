"""A099 entry book, part 2: 销售开单 (一单一行；平台的后台金额、退款、到账用 SUMIFS 从贴上的表拉过来), 改价登记, 应付登记."""
from ebase99 import *
from entry99 import code_of

KD_NOTE = ('一单一行（线上线下都在这里）：开单日期、店铺／渠道、订单号（平台订单填后台的订单号，一单拆成几个平台订单的，第二、三个填订单号2、3；'
           '线下淡绿自动编号，也可以自己填）、客户、配置、'
           '成交金额、销售员、主播。线下收的定金、尾款填在这一行（金额、账户；日期淡绿＝开单日、发货日），资金台帐照银行流水记「销售收款」，'
           '报表核对两边的差。发货日期那天算收入（没发货的不算）；发货以前改价直接改成交金额，发货以后（特别是跨月）的改价记【改价登记】，'
           '平台的退款贴【平台退款】自动扣。预估成本开单时填，工厂对账单来了填对账成本（对账优先）。右边灰格：后台金额、平台退款、平台到账'
           '从贴上的表自动拉（贴了以后才有），平台订单结算了以后，没收到的差额算平台扣点。撤单的填「撤单」（不算收入）。不要在中间插行。')


def sheet_kd(ws):
    c = KDc
    last = list_sheet(ws, KD_SPEC, c, KD_HIDDEN, KD1, '销售开单（一单一行，线上线下都在这里）', KD_NOTE,
                      {'date': 11, 'store': 9, 'ono': 21, 'ono2': 19, 'ono3': 19, 'cust': 9, 'info': 18, 'goods': 22, 'amt': 11, 'kind': 8, 'sales': 8,
                       'anchor': 8, 'dep': 10, 'depd': 11, 'depa': 9, 'bal': 10, 'bald': 11, 'bala': 9, 'ship': 11, 'maker': 11,
                       'ecost': 10, 'efrt': 9, 'acost': 10, 'amon': 10, 'cancel': 6, 'note': 14, 'adj': 9, 'ref': 10, 'bk': 10, 'bkd': 10,
                       'pin': 11, 'rcv': 11, 'due': 11, 'cost': 10, 'gp': 10, 'st': 10, 'tip': 40, **{k: 7 for k in KD_HIDDEN}},
                      'F4', TAB_ORANGE, note_h=96, hdr_h=66)
    money = ('amt', 'dep', 'bal', 'ecost', 'efrt', 'acost')
    for r in range(R0, KD1 + 1):
        g = lambda k: f'{c[k]}{r}'
        for k in KD_INPUT:
            fmt = MONEY0 if k in money else (DATE if k in ('date', 'ship') else (TEXT if k in ('ono2', 'ono3') else None))
            inp(ws, r, c[k], None, fmt)
        du, stp, sd = g('du'), g('stp'), g('sd')
        # only the columns she types (the green default columns ono, kind, depd, bald, amon hold formulas: COUNTA would count them)
        filled = (f'COUNTA({c["date"]}{r}:{c["store"]}{r},{c["ono2"]}{r}:{c["amt"]}{r},{c["sales"]}{r}:{c["dep"]}{r},{c["depa"]}{r}:{c["bal"]}{r},'
                  f'{c["bala"]}{r}:{c["acost"]}{r},{c["cancel"]}{r}:{c["note"]}{r})>0')
        helper(ws, r, c['du'], f'=N({datev(g("date"))})', INT)
        helper(ws, r, c['om'], f'={mi_of(du)}', INT)
        helper(ws, r, c['s_i'], f'={lookup_pos("店铺", "店铺有效", tr(g("store")))}', INT)
        helper(ws, r, c['stp'], f'=IF({g("s_i")}>0,INDEX(店铺类型码,{g("s_i")}),0)', INT)
        helper(ws, r, c['pf'], f'=IF(AND({stp}>=1,{stp}<=4),1,0)', INT)
        # 线下单号：这一天的第几张线下单（往上看 400 行；不用照日期顺序录）
        lo_ = max(R0, r - KD_WIN)
        if r == R0:
            prev_seq = '1'
        else:
            rng_ = lambda col: (f'${c[col]}${lo_}:{c[col]}{r - 1}' if lo_ == R0 else f'{c[col]}{lo_}:{c[col]}{r - 1}')
            prev_seq = f'COUNTIFS({rng_("du")},{du},{rng_("stp")},">=5")+1'
        helper(ws, r, c['seq'], f'=IF(OR({du}=0,{stp}<5),0,{prev_seq})', INT)
        calc_cell(ws, r, c['ono'], f'=IF(AND({du}>0,{stp}>=5),单号前缀&TEXT({du},"yymmdd")&"-"&TEXT({g("seq")},"00"),"")', TEXT)
        helper(ws, r, c['k1'], f'={okey(g("ono"))}', GEN)
        helper(ws, r, c['k2'], f'={okey(g("ono2"))}', GEN)
        helper(ws, r, c['k3'], f'={okey(g("ono3"))}', GEN)
        k1, k2, k3 = g('k1'), g('k2'), g('k3')
        lo = max(R0, r - KD_WIN)
        if r == R0:
            helper(ws, r, c['dup'], '=0', INT)
        else:
            above = lambda col: f'${c[col]}${lo}:{c[col]}{r - 1}' if lo == R0 else f'{c[col]}{lo}:{c[col]}{r - 1}'
            cnt = lambda k: f'COUNTIF({above("k1")},{k})+COUNTIF({above("k2")},{k})+COUNTIF({above("k3")},{k})'
            helper(ws, r, c['dup'], (f'=IF({k1}="",0,IF({cnt(k1)}+IF({k2}="",0,{cnt(k2)})+IF({k3}="",0,{cnt(k3)})>0,1,0))'), INT)
        helper(ws, r, c['sd'], f'=N({datev(g("ship"))})', INT)
        helper(ws, r, c['sm'], f'={mi_of(sd)}', INT)
        helper(ws, r, c['mk_i'], f'={lookup_pos("单位", "单位有效", tr(g("maker")))}', INT)
        helper(ws, r, c['sl_i'], f'={lookup_pos("员工", "员工有效", tr(g("sales")))}', INT)
        helper(ws, r, c['an_i'], f'={lookup_pos("员工", "员工有效", tr(g("anchor")))}', INT)
        calc_cell(ws, r, c['kind'], f'=IF({tr(g("store"))}="","",IF({stp}=6,"经销商","零售"))', GEN)
        helper(ws, r, c['kd_i'], f'=IF({tr(g("kind"))}="",1,{code_of(g("kind"), KINDS)})', INT)
        calc_cell(ws, r, c['depd'], f'=IF({tr(g("dep"))}="","",IF({du}>0,{du},""))', DATE)
        calc_cell(ws, r, c['bald'], f'=IF({tr(g("bal"))}="","",IF({sd}>0,{sd},IF({du}>0,{du},"")))', DATE)
        for d_, ddk, a_, ai_, mm_, amt_ in (('d1', 'depd', 'depa', 'a1', 'm1', 'dep'), ('d2', 'bald', 'bala', 'a2', 'm2', 'bal')):
            helper(ws, r, c[d_], f'=IF({tr(g(amt_))}="",0,N({datev(g(ddk))}))', INT)
            helper(ws, r, c[ai_], f'={lookup_pos("账户", "账户有效", tr(g(a_)))}', INT)
            helper(ws, r, c[mm_], f'={mi_of(g(d_))}', INT)
        calc_cell(ws, r, c['amon'], f'=IF({tr(g("acost"))}="","",IF({sd}>0,DATE(YEAR({sd}),MONTH({sd})+1,1),""))', MON_CN)
        helper(ws, r, c['acm'], f'=IF({tr(g("acost"))}="",0,{mi_of("N(" + datev(g("amon")) + ")")})', INT)
        cancel = f'{tr(g("cancel"))}="撤单"'
        reds = [(f'{tr(g("date"))}=""', '没填开单日期'), (f'{du}=0', DATE_BAD), (f'{g("om")}>{N_MON}', MON_MSG),
                (f'{tr(g("store"))}=""', '没填店铺／渠道'), (f'{g("s_i")}=-1', '店铺／渠道不在【基础资料】②（或那一行有红字）'),
                (f'NOT(ISNUMBER({g("amt")}))', '成交金额要填数字'),
                (f'AND({g("pf")}=1,{k1}="")', '平台订单要填订单号（后台的订单号，报表才对得上后台、到账、退款）'),
                (f'{g("dup")}=1', '订单号重复（上面已经有这个订单号或单号，这行不算）'),
                (f'OR(AND({k2}<>"",{k2}={k1}),AND({k3}<>"",OR({k3}={k1},{k3}={k2})))', '订单号2、订单号3跟前面的订单号一样'),
                (f'{g("kd_i")}=0', '类型只认：零售、经销商、回购'),
                (f'AND({tr(g("ship"))}<>"",{sd}=0)', '发货日期不对（要填真的日期）'),
                (f'AND({sd}>0,{sd}<开账日)', '发货日期在开账以前（开账前发货的订单记在店铺的期初待结算，不要再记）'),
                (f'{g("sm")}>{N_MON}', MON_MSG),
                (f'AND({tr(g("cancel"))}<>"",NOT({cancel}))', '撤单栏只认「撤单」'),
                (f'NOT({numok(g("dep"), g("bal"), g("ecost"), g("efrt"), g("acost"))})', '定金、尾款、成本、运费要填数字'),
                (f'OR(AND({tr(g("dep"))}<>"",{g("d1")}=0),AND({tr(g("bal"))}<>"",{g("d2")}=0))', '定金、尾款的日期不对'),
                (f'OR({g("a1")}=-1,{g("a2")}=-1)', '定金、尾款的账户不在【基础资料】③（或那一行有红字）'),
                (f'{g("mk_i")}=-1', '发货方不在【往来单位】（或那一行有红字）'),
                (f'AND({tr(g("acost"))}<>"",{g("acm")}=0)', '对账月份不对（填那个月 1 号）')]
        helper(ws, r, c['err'], f'=IF(NOT({filled}),0,{codenum(reds)})', INT)
        helper(ws, r, c['ok'], f'=IF(AND({filled},{g("err")}=0),1,0)', INT)
        ok = g('ok')
        helper(ws, r, c['shp'], f'=IF(AND({ok}=1,{sd}>0,NOT({cancel})),1,0)', INT)
        helper(ws, r, c['cu'], f'=IF({ok}<>1,0,IF(ISNUMBER({g("acost")}),{g("acost")},N({g("ecost")})))', MONEY0)
        helper(ws, r, c['cu_e'], f'=IF(AND({g("shp")}=1,NOT(ISNUMBER({g("acost")}))),1,0)', INT)
        helper(ws, r, c['rev'], f'=IF({g("shp")}=1,N({g("amt")}),0)', MONEY0)
        helper(ws, r, c['pull'], f'=IF(AND({ok}=1,{k1}<>"",OR({g("pf")}=1,ISNUMBER(-MID({k1},2,1)))),1,0)', INT)
        pull = g('pull')

        def two(f1):
            """the same lookup for 订单号, 订单号2, 订单号3 (an empty key would match the empty cells: left out)"""
            return f'IF({k1}="",0,{f1(k1)})+IF({k2}="",0,{f1(k2)})+IF({k3}="",0,{f1(k3)})'
        # 那几张表先把「不算的行」的订单号变成空的（kok、ks、kr、krp），这里一个条件就够：LibreOffice 每个条件要把整栏扫一遍，
        # 贴平台流水、订单时开单每一行都要重算这些（改价登记看它自己没错就算，不看开单那边，录开单才不会牵动整张改价登记）
        GJA, GJK = gj_('amt'), gj_('kok')
        TKA, TKK = tk_('amt'), tk_('ks')
        DDA, DDK = dd_('amt'), dd_('ks')
        LSA, LSK = ls_('amt'), ls_('kr')
        auto(ws, r, c['adj'], f'=IF({ok}<>1,"",{two(lambda k: f"SUMIF({GJK},{k},{GJA})")})', MONEYZ)
        auto(ws, r, c['ref'], f'=IF({pull}<>1,"",{two(lambda k: f"SUMIF({TKK},{k},{TKA})")})', MONEYZ)
        auto(ws, r, c['bk'], f'=IF({pull}<>1,"",{two(lambda k: f"SUMIF({DDK},{k},{DDA})")})', MONEYZ)
        helper(ws, r, c['bkn'], f'=IF({pull}<>1,0,{two(lambda k: f"COUNTIF({DDK},{k})")})', INT)
        helper(ws, r, c['bkok'], f'=IF({g("bkn")}>0,1,0)', INT)
        auto(ws, r, c['bkd'], f'=IF({g("bkn")}=0,"",N({g("amt")})-N({g("bk")}))', MONEYZ)
        auto(ws, r, c['pin'], f'=IF({pull}<>1,"",{two(lambda k: f"SUMIF({LSK},{k},{LSA})")})', MONEYZ)
        mx = lambda k: f'_xlfn.MAXIFS({ls_("du")},{ls_("krp")},{k})'
        helper(ws, r, c['setd'], f'=IF({pull}<>1,0,MAX({mx(k1)},IF({k2}="",0,{mx(k2)}),IF({k3}="",0,{mx(k3)})))', INT)
        helper(ws, r, c['stm'], f'={mi_of(g("setd"))}', INT)
        auto(ws, r, c['rcv'], f'=IF({ok}<>1,"",N({g("dep")})+N({g("bal")})+N({g("pin")}))', MONEYZ)
        net_due = f'(N({g("amt")})+N({g("adj")})-N({g("ref")}))'
        helper(ws, r, c['f'], f'=IF(AND({g("shp")}=1,{g("setd")}>0,{g("pf")}=1),{net_due}-N({g("rcv")}),0)', MONEY0)
        auto(ws, r, c['due'], f'=IF({ok}<>1,"",IF({g("shp")}=1,{net_due},0)-N({g("rcv")})-N({g("f")}))', MONEYZ)
        auto(ws, r, c['cost'], f'=IF({ok}<>1,"",{g("cu")})', MONEYZ)
        auto(ws, r, c['gp'], f'=IF({ok}<>1,"",{net_due}-{g("cu")}-N({g("efrt")}))', MONEYZ)
        due = f'N({g("due")})'
        auto(ws, r, c['st'], (f'=IF({ok}<>1,"",IF({cancel},"撤单",IF({g("shp")}=0,"未发货",IF(ABS({due})<0.005,"已结清",'
                              f'IF({due}<0,"多收",IF(AND({g("pf")}=1,{g("setd")}=0),"平台待结算","未收清"))))))'), GEN)
        notes = [(f'AND({g("shp")}=1,NOT(ISNUMBER({g("acost")})),NOT(ISNUMBER({g("ecost")})))', '注意：没填成本（毛利、利润表的成本都是 0）'),
                 (f'AND({g("shp")}=1,{g("mk_i")}=0)', '注意：没填发货方（成本记在「未指定发货方」的应付）'),
                 (f'AND({cancel},ABS(N({g("rcv")}))>=0.005)', '注意：撤单了还有已收的钱（退了要记资金台帐「退客户款」或贴平台退款）'),
                 (f'AND({g("shp")}=0,NOT({cancel}),N({g("ref")})>=N({g("amt")}),N({g("amt")})>0)', '注意：平台已经全额退款；没发货的话在撤单栏填「撤单」'),
                 (f'AND({pull}=1,{g("bkn")}=0,INDEX(店铺后台行数,MAX(1,{g("s_i")}))>0)', '注意：【平台订单】里没找到这个订单号（还没贴、或订单号填错）'),
                 (f'AND({g("bkn")}>0,ABS(N({g("bkd")}))>=0.005)', '注意：成交金额跟后台金额不一样（差额见左边）'),
                 (f'AND({g("shp")}=1,{due}<=-0.005)', '注意：收的钱比应收多（多收）'),
                 (f'AND({g("sl_i")}=-1)', '注意：销售员不在【员工】里（算不到业绩）'),
                 (f'AND({g("an_i")}=-1)', '注意：主播不在【员工】里（算不到业绩）'),
                 (f'AND({sd}>0,{du}>0,{sd}<{du})', '注意：发货日期比开单日期早'),
                 (f'AND({du}>0,{du}<开账日)', '注意：开单日期在开账以前（开账以后才发货的照算；开账前收的定金算在店铺的期初待结算里，不要填在这里）')]
        auto(ws, r, c['tip'], tip_of(filled, g('err'), notes), GEN)
        helper(ws, r, c['f_up'], f'=IF(AND({g("shp")}=1,{due}>=0.005),1,0)', INT)
        helper(ws, r, c['f_us'], f'=IF(AND({ok}=1,{g("shp")}=0,NOT({cancel})),1,0)', INT)
        helper(ws, r, c['f_ur'], f'=IF(AND({g("shp")}=1,NOT(ISNUMBER({g("acost")}))),1,0)', INT)
        for f_, c_ in (('f_up', 'c_up'), ('f_us', 'c_us'), ('f_ur', 'c_ur')):
            helper(ws, r, c[c_], f'={g(f_)}' if r == R0 else f'={c[c_]}{r - 1}+{g(f_)}', INT)
        live = f'AND({ok}=1,NOT({cancel}),{g("om")}>0)'
        helper(ws, r, c['kp1'], f'=IF(AND({live},{g("sl_i")}>0),{g("sl_i")}*100000+{g("om")}*10+{g("kd_i")},0)', INT)
        helper(ws, r, c['kp2'], f'=IF(AND({live},{g("an_i")}>0),{g("an_i")}*100000+{g("om")}*10,0)', INT)
    dv(ws, '=L_店铺', f'{c["store"]}{R0}:{c["store"]}{KD1}')
    dv(ws, ','.join(KINDS), f'{c["kind"]}{R0}:{c["kind"]}{KD1}')
    dv(ws, '=L_员工', f'{c["sales"]}{R0}:{c["sales"]}{KD1}', warn=True)
    dv(ws, '=L_员工', f'{c["anchor"]}{R0}:{c["anchor"]}{KD1}', warn=True)
    dv(ws, '=L_账户', f'{c["depa"]}{R0}:{c["depa"]}{KD1}')
    dv(ws, '=L_账户', f'{c["bala"]}{R0}:{c["bala"]}{KD1}')
    dv(ws, '=L_单位', f'{c["maker"]}{R0}:{c["maker"]}{KD1}', warn=True)
    dv(ws, '撤单', f'{c["cancel"]}{R0}:{c["cancel"]}{KD1}')
    finish(ws, c, KD_HIDDEN, c['tip'], KD1, last)
    cf_remind(ws, f'{c["st"]}{R0}:{c["st"]}{KD1}', f'OR(${c["st"]}{R0}="平台待结算",${c["st"]}{R0}="未收清",${c["st"]}{R0}="多收")')
    print_to_last(ws, [c['date'], c['store'], c['amt']], 'ZZ', c['tip'], KD1)


# ===================================================================== 改价登记
def sheet_gj(ws):
    c = GJc
    last = list_sheet(ws, GJ_SPEC, c, GJ_HIDDEN, GJ1, '改价登记（开单以后改价：加价正数、减价负数）',
                      '发货以前改价可以直接改【销售开单】的成交金额；发货以后（特别是已经过了月）的改价记在这里：日期、订单号或单号、调整金额。'
                      '算在 MAX(改价日期, 发货日期) 那个月，已经出的月报不会变（还没发货的，发货那个月才算）。平台的退款、退差不用记在这里（贴【平台退款】自动扣）。',
                      {'date': 11, 'ono': 22, 'amt': 12, 'why': 26, 'cust': 10, 'store': 9, 'ship': 11, 'rm': 12, 'tip': 36,
                       **{k: 7 for k in GJ_HIDDEN}}, 'C4', TAB_ORANGE, note_h=52)
    for r in range(R0, GJ1 + 1):
        g = lambda k: f'{c[k]}{r}'
        for k in GJ_INPUT:
            inp(ws, r, c[k], None, MONEY0 if k == 'amt' else (DATE if k == 'date' else (TEXT if k == 'ono' else None)))
        filled = f'COUNTA({c["date"]}{r}:{c["why"]}{r})>0'
        helper(ws, r, c['du'], f'=N({datev(g("date"))})', INT)
        helper(ws, r, c['key'], f'={okey(g("ono"))}', GEN)
        key, kr = g('key'), g('kd_r')
        helper(ws, r, c['kd_r'], (f'=IF({key}="",0,IFERROR(MATCH({key},{kd_("k1")},0),IFERROR(MATCH({key},{kd_("k2")},0),'
                                  f'IFERROR(MATCH({key},{kd_("k3")},0),0))))'), INT)
        kv = lambda col: f'INDEX({kd_(col)},MAX(1,{kr}))'
        reds = [(f'{tr(g("date"))}=""', '没填日期'), (f'{g("du")}=0', DATE_BAD), (f'{g("du")}<开账日', '日期在开账以前（不算）'),
                (f'{mi_of(g("du"))}>{N_MON}', MON_MSG),
                (f'{key}=""', '没填订单号／单号'), (f'{kr}=0', '【销售开单】里没有这个订单号／单号'),
                (f'{kv("ok")}<>1', '那一行开单有红字（改好以前这行不算）'),
                (f'OR(NOT(ISNUMBER({g("amt")})),N({g("amt")})=0)', '调整金额要填数字（加价正数、减价负数）')]
        helper(ws, r, c['err'], f'=IF(NOT({filled}),0,{codenum(reds)})', INT)
        helper(ws, r, c['ok'], f'=IF(AND({filled},{g("err")}=0),1,0)', INT)
        # 只看这张表自己的格子（开单那边对不对不管）：开单的「改价」按订单号加这一栏是 1 的
        own = [f'{tr(g("date"))}=""', f'{g("du")}=0', f'{g("du")}<开账日', f'{mi_of(g("du"))}>{N_MON}', f'{key}=""',
               f'OR(NOT(ISNUMBER({g("amt")})),N({g("amt")})=0)']
        helper(ws, r, c['aok'], f'=IF(AND({filled},NOT(OR({",".join(own)}))),1,0)', INT)
        helper(ws, r, c['kok'], f'=IF({g("aok")}=1,{key},"")', GEN)
        ok = g('ok')
        helper(ws, r, c['s_i'], f'=IF({kr}>0,{kv("s_i")},0)', INT)
        helper(ws, r, c['sl_i'], f'=IF({kr}>0,{kv("sl_i")},0)', INT)
        helper(ws, r, c['rd'], f'=IF(AND({ok}=1,{kv("shp")}=1),MAX({g("du")},{kv("sd")}),0)', INT)
        helper(ws, r, c['rmi'], f'={mi_of(g("rd"))}', INT)
        auto(ws, r, c['cust'], f'=IF({kr}=0,"",INDEX({kd_("cust")},{kr})&"")', GEN)
        auto(ws, r, c['store'], f'=IF({kr}=0,"",INDEX({kd_("store")},{kr})&"")', GEN)
        auto(ws, r, c['ship'], f'=IF({kr}=0,"",IF({kv("sd")}>0,{kv("sd")},""))', DATE)
        auto(ws, r, c['rm'], f'=IF({ok}<>1,"",IF({g("rd")}>0,{g("rd")},"发货才算"))', MON_CN)
        notes = [(f'AND({kr}>0,{kv("shp")}=0,{tr(kv("cancel"))}<>"撤单")', '注意：订单还没发货（发货那个月才算收入）'),
                 (f'AND({kr}>0,{tr(kv("cancel"))}="撤单")', '注意：订单撤单了（不算）')]
        auto(ws, r, c['tip'], tip_of(filled, g('err'), notes), GEN)
    finish(ws, c, GJ_HIDDEN, c['tip'], GJ1, last)
    print_to_last(ws, [c['date'], c['ono'], c['amt']], 'Z', c['tip'], GJ1, landscape=False)


# ===================================================================== 应付登记
def sheet_yf(ws):
    c = YFc
    last = list_sheet(ws, YF_SPEC, c, YF_HIDDEN, YF1, '应付登记（发生了还没付的：物流月结运费、工厂补件费、房租…）',
                      '费用、成本发生了还没付钱的记在这里：日期（费用属于哪天）、欠谁（往来单位）、收支类别（现付成本、费用、税费类）、金额。'
                      '算进那个月的利润表，记欠那个单位的应付；付钱的时候在资金台帐记「付工厂货款／付外购货款」并选同一个往来单位（冲应付）。'
                      '开单的货款不用记在这里（开单的成本自动记欠发货方）。',
                      {'date': 11, 'party': 14, 'cat': 16, 'amt': 12, 'memo': 26, 'note': 14, 'item': 20, 'tip': 36,
                       **{k: 7 for k in YF_HIDDEN}}, 'C4', TAB_ORANGE, note_h=52)
    for r in range(R0, YF1 + 1):
        g = lambda k: f'{c[k]}{r}'
        for k in YF_INPUT:
            inp(ws, r, c[k], None, MONEY0 if k == 'amt' else (DATE if k == 'date' else None))
        filled = f'COUNTA({c["date"]}{r}:{c["note"]}{r})>0'
        helper(ws, r, c['du'], f'=N({datev(g("date"))})', INT)
        helper(ws, r, c['mi'], f'={mi_of(g("du"))}', INT)
        helper(ws, r, c['p_i'], f'={lookup_pos("单位", "单位有效", tr(g("party")))}', INT)
        helper(ws, r, c['cat_i'], f'={lookup_pos("类别", "类别有效", tr(g("cat")))}', INT)
        ct = f'IF({g("cat_i")}>0,INDEX(类别类型码,{g("cat_i")}),0)'
        reds = [(f'{tr(g("date"))}=""', '没填日期'), (f'{g("du")}=0', DATE_BAD), (f'{g("du")}<开账日', '日期在开账以前（开账前欠的记在【往来单位】期初应付）'),
                (f'{g("mi")}>{N_MON}', MON_MSG),
                (f'{tr(g("party"))}=""', '没填往来单位'), (f'{g("p_i")}=-1', '往来单位不在【往来单位】（或那一行有红字）'),
                (f'{tr(g("cat"))}=""', '没填收支类别'), (f'{g("cat_i")}=-1', '收支类别不在【基础资料】④（或那一行有红字）'),
                (f'AND({ct}<>{CT["现付成本"]},{ct}<>{CT["费用"]},{ct}<>{CT["税费"]})', '收支类别要选现付成本、费用、税费类的'),
                (f'NOT(ISNUMBER({g("amt")}))', '金额要填数字')]
        helper(ws, r, c['err'], f'=IF(NOT({filled}),0,{codenum(reds)})', INT)
        helper(ws, r, c['ok'], f'=IF(AND({filled},{g("err")}=0),1,0)', INT)
        helper(ws, r, c['it'], f'=IF({g("ok")}=1,INDEX(类别项目码,{g("cat_i")}),0)', INT)
        helper(ws, r, c['kit'], f'=IF({g("ok")}=1,{g("it")}*1000+{g("mi")},0)', INT)
        auto(ws, r, c['item'], f'=IF({g("it")}>0,INDEX(项目清单,{g("it")})&"","")', GEN)
        auto(ws, r, c['tip'], tip_of(filled, g('err'), []), GEN)
    dv(ws, '=L_单位', f'{c["party"]}{R0}:{c["party"]}{YF1}', warn=True)
    dv(ws, '=L_类别', f'{c["cat"]}{R0}:{c["cat"]}{YF1}')
    finish(ws, c, YF_HIDDEN, c['tip'], YF1, last)
    print_to_last(ws, [c['date'], c['party'], c['amt']], 'Z', c['tip'], YF1, landscape=False)
