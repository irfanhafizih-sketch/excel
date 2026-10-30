"""A087 report book, hidden 底稿 sheets.
月度底稿: block A = 共同费用 pool and its split to the four 业务线, month by month for 60 months from 开账; block B = every P&L line for
  every bucket (家纺、非主营、家具、窗帘、共同、待分配): 年前 (开账 → 选年 start) and the 12 months of 选年.
订单底稿: one row per 订单号 (first line in 订单明细): sums of its lines, its money, 应收 at 月末 / 年初, profit, status, list flags.
往来底稿: one row per 往来单位 (row 0 = 未指定单位): 应付 and 其他往来 per 核算单位 at 月末 and 年初, 借款.
单位底稿: 资产负债表 lines per 核算单位 at 月末 and 年初.
客户底稿: 客户×店铺 pairs and customers for the 客户分析 period.
资金底稿: every account: balance at 月初 / 年初 / 月末 and the month / year movements."""
from rbase87 import *

PL_LINES = [('rev_full', '订单收入（全额）'), ('rev_net', '订单收入（净额：过单留下的）'), ('rev_ic', '内部收入（店铺扣点、业务费）'),
            ('rev_oth', '其他业务收入'),
            ('c1', '货物成本（布款）'), ('c2', '加工费'), ('c3', '人工安装费'), ('c4', '物流费'), ('c5', '辅料轨道'),
            ('c6', '其他直接费用'), ('c7', '平台费'), ('c8', '过单费'), ('ic', '内部扣点（付给店铺所属业务线）'),
            ('gp', '毛利'), ('tax', '税费'), ('sell', '销售费用'), ('admin', '管理费用'), ('fin', '财务费用'),
            ('share', '共同费用分摊（办公室）'), ('op', '营业利润'), ('nin', '营业外收入'), ('nout', '营业外支出'), ('np', '净利润')]
PLK = [k for k, _ in PL_LINES]
NB = len(BUCKETS)                       # 6
NL = len(PL_LINES)
MCOLS = ['年前'] + [f'{m}月' for m in range(1, 13)]
# 月度底稿 block B columns: A bucket, B line key, C label, D 年前, E..P months 1..12
MB_COL = {m: CL(4 + m) for m in range(0, 13)}          # 0 → D (年前), 1..12 → E..P
MB0 = D0 + N_MON + 4                                   # first row of block B


def mb_row(b, key):
    """row of bucket b (1..6) / P&L line key in block B"""
    return MB0 + (b - 1) * NL + PLK.index(key)


# block A columns
MA = dict(i='A', d='B', ym='C', mend='D', pool='E', r1='F', r2='G', r3='H', r4='I', a1='J', a2='K', a3='L', a4='M', ok='N')


def mcrit(rng, m):
    """SUMIFS criteria on a 月份码 range: m = 1..12 → that month of 选年; m = 0 → every month before 选年 (after 开账)"""
    if m == 0:
        return f'{rng},">0",{rng},"<"&年初码'
    return f'{rng},年初码+{m - 1}'


def bval(b, zero_for_6=True):
    return 0 if b == 6 else b


def build_md(ws, r):
    ws['A1'] = '月度底稿（隐藏）：A 区＝开账起 60 个月的共同费用和分摊；B 区＝每个 bucket（四条业务线、共同、待分配）每一行利润表，年前和选年 12 个月'
    # ---------------- block A
    heads_a = ['月序', '月份', '月份码', '月末', '共同净费用', '比例·家纺', '比例·非主营', '比例·家具', '比例·窗帘', '分摊·家纺', '分摊·非主营',
               '分摊·家具', '分摊·窗帘', '有比例']
    for j, h in enumerate(heads_a):
        head(ws, 5, CL(1 + j), h, helper=True)
    z, f_, y = r.zj, r.fp, r.fy
    for i in range(1, N_MON + 1):
        rr = D0 + i - 1
        c = lambda k: f'{MA[k]}{rr}'
        ym = c('ym')
        pnl_k = [K['订单费用'], K['费用'], K['其他收入']]
        zsum = '+'.join(f'SUMIFS({z("own")},{z("own_l")},5,{z("mi")},{ym},{z("kind")},{k})' for k in pnl_k)
        fsum = '+'.join(f'SUMIFS({f_("cash")},{f_("l_i")},5,{f_("mi")},{ym},{f_("kind")},{k})' for k in pnl_k)
        taxz = f'SUMIFS({z("own")},{z("own_l")},5,{z("mi")},{ym},{z("kind")},{K["税费"]})+SUMIFS({f_("cash")},{f_("l_i")},5,{f_("mi")},{ym},{f_("kind")},{K["税费"]})'
        fyc = (f'SUMIFS({y("amt_u")},{y("line_i")},5,{y("mi")},{ym},{y("kind")},{K["订单费用"]})'
               f'+SUMIFS({y("amt_u")},{y("line_i")},5,{y("mi")},{ym},{y("kind")},{K["费用"]})'
               f'-SUMIFS({y("amt_u")},{y("line_i")},5,{y("mi")},{ym},{y("kind")},{K["其他收入"]})')
        key = r.ft('key')
        best = f'_xlfn.MAXIFS({key},{key},"<="&{c("d")})'
        f = {
            'i': i,
            'd': f'=DATE(YEAR(开账日期),MONTH(开账日期)+{i - 1},1)',
            'ym': f'=YEAR({c("d")})*100+MONTH({c("d")})',
            'mend': f'=EOMONTH({c("d")},0)',
            'pool': f'=ROUND(-({zsum}+{fsum})+{fyc}-IF(税费口径=2,{taxz},0),2)',
            'ok': f'=IF({best}>0,MATCH({best},{key},0),0)',
        }
        for b in range(1, 5):
            f[f'r{b}'] = f'=IF({c("ok")}=0,0,N(INDEX({r.ft("l" + str(b))},{c("ok")})))'
        for b in range(1, 4):
            f[f'a{b}'] = f'=ROUND({c("pool")}*{c("r" + str(b))},2)'
        f['a4'] = f'=IF({c("r1")}+{c("r2")}+{c("r3")}+{c("r4")}=0,0,ROUND({c("pool")}-{c("a1")}-{c("a2")}-{c("a3")},2))'
        for k, v in f.items():
            helper(ws, rr, MA[k], v, DATE if k in ('d', 'mend') else MONEY if k in ('pool', 'a1', 'a2', 'a3', 'a4') else
                   '0.0%' if k.startswith('r') else INT)
    a_last = D0 + N_MON - 1
    for k in MA:
        nm(f'md_{k}', loc(ws.title, MA[k], D0, a_last))
    # ---------------- block B
    head(ws, MB0 - 1, 'A', 'bucket', helper=True)
    head(ws, MB0 - 1, 'B', '行', helper=True)
    head(ws, MB0 - 1, 'C', '项目', helper=True)
    for m in range(0, 13):
        head(ws, MB0 - 1, MB_COL[m], MCOLS[m], helper=True)
        if m:
            helper(ws, MB0 - 2, MB_COL[m], m, INT)
    nm('md_mon', f"'{ws.title}'!${MB_COL[1]}${MB0 - 2}:${MB_COL[12]}${MB0 - 2}")
    nm('md_B', f"'{ws.title}'!${MB_COL[1]}${MB0}:${MB_COL[12]}${MB0 + NB * NL - 1}")
    d = r.dd
    for b in range(1, NB + 1):
        for key, label in PL_LINES:
            rr = mb_row(b, key)
            helper(ws, rr, 'A', BUCKETS[b - 1])
            helper(ws, rr, 'B', key)
            helper(ws, rr, 'C', label)
            for m in range(0, 13):
                col = MB_COL[m]
                ref = lambda kk: f'{col}{mb_row(b, kk)}'
                helper(ws, rr, col, _pl_cell(r, b, key, m, ref), MONEY)
    nm('md_b_first', f"'{ws.title}'!$A${MB0}")
    widths(ws, {'C': 26})


def _flow(r, kind, item, b, m, sign=1):
    """资金流水 own part + 资金分配 + nothing else; sign=-1 turns cash out into a positive cost"""
    z, f_ = r.zj, r.fp
    it = f',{z("item_i")},{item}' if item else ''
    itf = f',{f_("item_i")},{item}' if item else ''
    e = (f'SUMIFS({z("own")},{z("kind")},{kind}{it},{z("own_l")},{bval(b)},{mcrit(z("mi"), m)})'
         f'+SUMIFS({f_("cash")},{f_("kind")},{kind}{itf},{f_("l_i")},{bval(b)},{mcrit(f_("mi"), m)})')
    return e if sign == 1 else f'-({e})'


def _fy(r, kind, item, b, m):
    y = r.fy
    if b == 6:
        return '0'
    it = f',{y("item_i")},{item}' if item else ''
    return f'SUMIFS({y("amt_u")},{y("kind")},{kind}{it},{y("line_i")},{b},{mcrit(y("mi"), m)})'


def _pl_cell(r, b, key, m, ref):
    d = r.dd
    dmi = mcrit(d('mi'), m)
    order = b <= 4
    cost_items = {f'c{i}': i for i in range(1, 9)}
    if key == 'rev_full':
        return f'=SUMIFS({d("rev")},{d("line_i")},{b},{d("net")},0,{dmi})' if order else '=0'
    if key == 'rev_net':
        return f'=SUMIFS({d("rev")},{d("line_i")},{b},{d("net")},1,{dmi})' if order else '=0'
    if key == 'rev_ic':
        return f'=SUMIFS({d("ic_u")},{d("icl")},{b},{dmi})' if order else '=0'
    if key == 'rev_oth':
        return f'={_flow(r, K["其他收入"], PLI["其他业务收入"], b, m)}+{_fy(r, K["其他收入"], PLI["其他业务收入"], b, m)}'
    if key in cost_items:
        i = cost_items[key]
        line = ''
        if order:
            line = (f'SUMIFS({d("c1")},{d("line_i")},{b},{d("net")},0,{dmi})+' if i == 1 else f'SUMIFS({d(key)},{d("line_i")},{b},{dmi})+')
        return f'={line}{_flow(r, K["订单费用"], i, b, m, -1)}+{_fy(r, K["订单费用"], i, b, m)}'
    if key == 'ic':
        return f'=SUMIFS({d("ic_u")},{d("line_i")},{b},{dmi})' if order else '=0'
    if key == 'gp':
        return '=' + '+'.join(ref(k) for k in ('rev_full', 'rev_net', 'rev_ic', 'rev_oth')) + '-' + \
            '-'.join(ref(k) for k in ('c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8', 'ic'))
    if key == 'tax':
        est = f'SUMIFS({d("tax_u")},{d("line_i")},{b},{dmi})' if order else '0'
        return f'=IF(税费口径=1,{est},{_flow(r, K["税费"], None, b, m, -1)})'
    if key in ('sell', 'admin', 'nout'):
        it = PLI[{'sell': '销售费用', 'admin': '管理费用', 'nout': '营业外支出'}[key]]
        return f'={_flow(r, K["费用"], it, b, m, -1)}+{_fy(r, K["费用"], it, b, m)}'
    if key == 'fin':
        it = PLI['财务费用']
        return (f'={_flow(r, K["费用"], it, b, m, -1)}+{_flow(r, K["其他收入"], it, b, m, -1)}+{_fy(r, K["费用"], it, b, m)}'
                f'-{_fy(r, K["其他收入"], it, b, m)}')
    if key == 'nin':
        it = PLI['营业外收入']
        return f'={_flow(r, K["其他收入"], it, b, m)}+{_fy(r, K["其他收入"], it, b, m)}'
    if key == 'share':
        if b <= 4:
            a = f'md_a{b}'
        elif b == 5:
            a = 'md_pool'
        else:
            return '=0'
        s = f'SUMIFS({a},md_ym,"<"&年初码)' if m == 0 else f'SUMIFS({a},md_ym,年初码+{m - 1})'
        return f'={s}' if b <= 4 else f'=-{s}'
    if key == 'op':
        return f'={ref("gp")}-{ref("tax")}-{ref("sell")}-{ref("admin")}-{ref("fin")}-{ref("share")}'
    if key == 'np':
        return f'={ref("op")}+{ref("nin")}-{ref("nout")}'
    raise KeyError(key)


# ===================================================================================== 订单底稿
OD_COLS = [('k', '序'), ('r', '首行'), ('no', '订单号'), ('line', '业务线码'), ('unit', '单位码'), ('date', '确认日'), ('ym', '月份码'),
           ('cus', '客户'), ('shop', '店铺'), ('btype', '业务类型'), ('pair', '客户店铺键'), ('cus_i', '客户序'), ('sel', '在订单利润期间'),
           ('amt', '订单金额'), ('rev', '收入'), ('c1', '货物成本'), ('c2', '加工费'), ('c3', '人工安装费'), ('c4', '物流费'),
           ('c5', '辅料轨道'), ('c6', '其他直接'), ('c7', '平台费'), ('c8', '过单费'), ('ic', '内部扣点'), ('xc', '另付订单费用'),
           ('cost', '直接成本合计'), ('gp', '毛利'), ('tax', '税费(暂估)'), ('oe', '订单专属费用'), ('op', '订单利润'),
           ('share', '分摊共同费用'), ('mp', '管理净利'), ('rcv', '已收(全部)'), ('ar0', '期初应收'), ('arx', '应收(扣平台费)'),
           ('arx_e', '应收到月末'), ('rcv_e', '收到月末'), ('ar_e', '月末未收'), ('arx_s', '应收到年初'), ('rcv_s', '收到年初'),
           ('ar_s', '年初未收'), ('nd', '没齐行数'), ('oest', '未冲暂估'), ('status', '状态'), ('kl', '累计·订单利润'), ('fa', '应收列表'),
           ('ka', '累计·应收')]
ODc = cols_of(OD_COLS)


def build_od(ws, r):
    ws['A1'] = '订单底稿（隐藏）：一个订单号一行（订单明细里第一次出现的那一行），应收按订单分正负；成本、利润只算订单利润表那个期间的'
    for k, h in OD_COLS:
        head(ws, 5, ODc[k], h, helper=True)
    d, z, f_, y, q = r.dd, r.zj, r.fp, r.fy, r.qc
    last = D0 + N_ORD - 1
    for j in range(1, N_ORD + 1):
        rr = D0 + j - 1
        c = lambda k: f'{ODc[k]}{rr}'
        R_ = c('r')
        sel = c('sel')
        o = lambda k: f'INDEX({d(k)},{R_})'
        ok_lines = f'{d("okey")},{R_}'
        S = lambda k: f'SUMIFS({d(k)},{ok_lines})'
        lazy = lambda e: f'=IF({sel}=1,{e},0)'
        mbi = lambda key: f'INDEX(md_B,({c("line")}-1)*{NL}+{PLK.index(key) + 1},{c("ym")}-年初码+1)'
        def rcv(D=None):
            dz = f',{z("date_u")},"<="&{D}' if D else ''
            dp = f',{f_("date_u")},"<="&{D}' if D else ''
            return (f'SUMIFS({z("own")},{z("kind")},{K["收货款"]},{z("okey")},{R_}{dz})'
                    f'+SUMIFS({f_("cash")},{f_("kind")},{K["收货款"]},{f_("okey")},{R_}{dp})')
        So = lambda k: f'SUMIFS({d(k)},{ok_lines},{d("ok")},1)'
        xcost = (f'-SUMIFS({z("own")},{z("kind")},{K["订单费用"]},{z("okey")},{R_})-SUMIFS({f_("cash")},{f_("kind")},{K["订单费用"]},{f_("okey")},{R_})'
                 f'+SUMIFS({y("amt_u")},{y("kind")},{K["订单费用"]},{y("okey")},{R_})')
        oexp = (f'-SUMIFS({z("own")},{z("kind")},{K["费用"]},{z("okey")},{R_})-SUMIFS({f_("cash")},{f_("kind")},{K["费用"]},{f_("okey")},{R_})'
                f'+SUMIFS({y("amt_u")},{y("kind")},{K["费用"]},{y("okey")},{R_})')
        f = {
            'k': j,
            'r': f'=IFERROR(MATCH({j},{d("ko")},0),0)',
            'no': f'=IF({R_}=0,"",{o("no")}&"")',
            'line': f'=IF({R_}=0,0,{o("line_i")})',
            'unit': f'=IF({R_}=0,0,{o("unit_i")})',
            'date': f'=IF({R_}=0,0,{o("date_u")})',
            'ym': f'=IF({c("date")}=0,0,YEAR({c("date")})*100+MONTH({c("date")}))',
            'cus': f'=IF({R_}=0,"",{o("cus_u")}&"")',
            'shop': f'=IF({R_}=0,"",{o("shop")}&"")',
            'btype': f'=IF({R_}=0,"",{o("btype")}&"")',
            'pair': f'=IF({R_}=0,0,{o("pair")})',
            'cus_i': f'=IF({R_}=0,0,{o("cus_i")})',
            'sel': (f'=IF(OR({R_}=0,{c("date")}<开账日期),0,IF({c("date")}>月末,0,IF(订单期间=2,IF({c("date")}>=年初,1,0),'
                    f'IF({c("date")}>=月初,1,0))))'),
            'amt': lazy(f'SUMIFS({d("amt")},{ok_lines},{d("ok")},1)'),
            'rev': lazy(S('rev')),
            'c1': lazy(f'SUMIFS({d("c1")},{ok_lines},{d("ok")},1)'),
            'xc': lazy(xcost),
            'ic': lazy(S('ic_u')),
            'cost': lazy(f'{S("cost")}+{c("xc")}'),
            'gp': f'=ROUND({c("rev")}-{c("cost")},2)',
            'tax': lazy(S('tax_u')),
            'oe': lazy(oexp),
            'op': f'=ROUND({c("gp")}-{c("tax")}-{c("oe")},2)',
            'share': (f'=IF(OR({sel}=0,{c("line")}=0),0,IFERROR(ROUND({c("rev")}/({mbi("rev_full")}+{mbi("rev_net")})*{mbi("share")},2),0))'),
            'mp': f'=ROUND({c("op")}-{c("share")},2)',
            'rcv': f'=IF({R_}=0,0,{rcv()})',
            'ar0': f'=IF({R_}=0,0,SUMIFS({q("ar")},{q("okey")},{R_}))',
            'arx': f'=IF({R_}=0,0,{S("arx")})',
            'arx_e': f'=IF({R_}=0,0,SUMIFS({d("arx")},{ok_lines},{d("date_u")},"<="&月末))',
            'rcv_e': f'=IF({R_}=0,0,{rcv("月末")})',
            'ar_e': f'=ROUND({c("arx_e")}+{c("ar0")}-{c("rcv_e")},2)',
            'arx_s': f'=IF({R_}=0,0,SUMIFS({d("arx")},{ok_lines},{d("date_u")},"<="&年初日))',
            'rcv_s': f'=IF({R_}=0,0,{rcv("年初日")})',
            'ar_s': f'=ROUND({c("arx_s")}+{c("ar0")}-{c("rcv_s")},2)',
            'nd': lazy(f'COUNTIFS({ok_lines},{d("ok")},1,{d("done")},"<>是")'),
            'oest': lazy(f'COUNTIFS({y("okey")},{R_},{y("est")},1,{y("live")},1)'),
            'status': (f'=IF({sel}=0,"",IF(ROUND({c("cost")},2)=0,"待核",IF(OR({c("nd")}>0,{c("oest")}>0),"暂估","已确认")))'),
            'kl': f'={"0" if j == 1 else ODc["kl"] + str(rr - 1)}+{sel}',
            'fa': f'=IF(AND({R_}>0,ABS({c("ar_e")})>0.005),1,0)',
            'ka': f'={"0" if j == 1 else ODc["ka"] + str(rr - 1)}+{c("fa")}',
        }
        for i in range(2, 9):
            f[f'c{i}'] = lazy(So(f'c{i}'))
        for k, v in f.items():
            helper(ws, rr, ODc[k], v, DATE if k == 'date' else None if k in ('no', 'cus', 'shop', 'btype', 'status') else
                   INT if k in ('k', 'r', 'line', 'unit', 'ym', 'pair', 'cus_i', 'sel', 'nd', 'oest', 'kl', 'fa', 'ka') else MONEY)
    for k, _ in OD_COLS:
        nm(f'od_{k}', loc(ws.title, ODc[k], D0, last))
    widths(ws, {ODc['no']: 20, ODc['cus']: 20})


# ===================================================================================== 往来底稿
WD_KEYS = ['p', 'name', 'type', 'one']
for _kind in ('ap', 'o'):
    for _d in ('e', 's'):
        WD_KEYS += [f'{_kind}{u}{_d}' for u in (1, 2, 3, 4)] + [f'{_kind}T{_d}', f'{_kind}5{_d}']
WD_KEYS += ['loanTe', 'loanTs', 'apin', 'apout', 'act', 'kw']
WDc = dict(zip(WD_KEYS, [CL(i + 1) for i in range(len(WD_KEYS))]))


def build_wd(ws, r):
    ws['A1'] = '往来底稿（隐藏）：第 6 行＝未指定单位，第 7 行起＝往来单位表的每一行；应付（正＝我们欠他）、其他往来（正＝他欠我们）按核算单位，月末（e）和年初（s）'
    for k in WD_KEYS:
        head(ws, 5, WDc[k], k, helper=True)
    d, z, f_, y, q, w = r.dd, r.zj, r.fp, r.fy, r.qc, r.dw
    last = D0 + N_DW
    for p in range(0, N_DW + 1):
        rr = D0 + p
        c = lambda k: f'{WDc[k]}{rr}'
        live = '1' if p == 0 else c('one')
        lz = lambda e: f'=IF({live}=0,0,{e})'

        def ap(u, D):
            uc = lambda rng: f',{rng},{u}' if u else ''
            if p == 0:
                line = f'SUMIFS({d("apx")}{uc(d("unit_i"))},{d("date_u")},"<="&{D})'
            else:
                line = f'SUMIFS({d("aps")},{d("sup_i")},{p}{uc(d("unit_i"))},{d("date_u")},"<="&{D})'
            return (f'{line}+SUMIFS({y("apv")},{y("party_i")},{p}{uc(y("unit_i"))},{y("rd")},"<="&{D})'
                    f'+SUMIFS({q("ap")},{q("party_i")},{p}{uc(q("unit_i"))})'
                    f'+SUMIFS({z("own")},{z("kind")},{K["付应付款"]},{z("party_i")},{p}{uc(z("own_u"))},{z("date_u")},"<="&{D})'
                    f'+SUMIFS({f_("cash")},{f_("kind")},{K["付应付款"]},{f_("party_i")},{p}{uc(f_("unit_i"))},{f_("date_u")},"<="&{D})')

        def oth(u, D, kind='往来', sign=-1):
            uc = lambda rng: f',{rng},{u}' if u else ''
            flow = (f'SUMIFS({z("own")},{z("kind")},{K[kind]},{z("party_i")},{p}{uc(z("own_u"))},{z("date_u")},"<="&{D})'
                    f'+SUMIFS({f_("cash")},{f_("kind")},{K[kind]},{f_("party_i")},{p}{uc(f_("unit_i"))},{f_("date_u")},"<="&{D})')
            q0 = f'SUMIFS({q("o" if kind == "往来" else "loan")},{q("party_i")},{p}{uc(q("unit_i"))})'
            return f'{q0}-({flow})' if sign == -1 else f'{q0}+{flow}'
        f = {
            'p': p,
            'name': '="（未指定单位）"' if p == 0 else f'=IF(INDEX({w("one")},{p})=1,INDEX({w("name")},{p})&"","")',
            'type': '=""' if p == 0 else f'=IF({c("one")}=0,"",INDEX({w("type")},{p})&"")',
            'one': '=1' if p == 0 else f'=INDEX({w("one")},{p})',
        }
        for kind in ('ap', 'o'):
            fn = ap if kind == 'ap' else oth
            for dk, D in (('e', '月末'), ('s', '年初日')):
                for u in (1, 2, 3, 4):
                    f[f'{kind}{u}{dk}'] = lz(f'ROUND({fn(u, D)},2)')
                f[f'{kind}T{dk}'] = lz(f'ROUND({fn(0, D)},2)')
                f[f'{kind}5{dk}'] = (f'=ROUND({c(kind + "T" + dk)}-' + '-'.join(c(f'{kind}{u}{dk}') for u in (1, 2, 3, 4)) + ',2)')
        for dk, D in (('e', '月末'), ('s', '年初日')):
            f[f'loanT{dk}'] = lz(f'ROUND({oth(0, D, "借款", 1)},2)')
        # 本年 (年初日 → 月末) movements of 应付: accrued and paid
        f['apin'] = lz(f'ROUND({ap(0, "月末")}-({ap(0, "年初日")})+{c("apout")},2)')
        f['apout'] = lz(f'ROUND(-(SUMIFS({z("own")},{z("kind")},{K["付应付款"]},{z("party_i")},{p},{z("date_u")},">"&年初日,{z("date_u")},"<="&月末)'
                        f'+SUMIFS({f_("cash")},{f_("kind")},{K["付应付款"]},{f_("party_i")},{p},{f_("date_u")},">"&年初日,{f_("date_u")},"<="&月末)),2)')
        f['act'] = (f'=IF(AND({live}=1,OR(ABS({c("apTe")})>0.005,ABS({c("apTs")})>0.005,ABS({c("apin")})>0.005,ABS({c("apout")})>0.005,'
                    f'ABS({c("oTe")})>0.005,ABS({c("oTs")})>0.005,ABS({c("loanTe")})>0.005,ABS({c("loanTs")})>0.005)),1,0)')
        f['kw'] = f'={"0" if p == 0 else WDc["kw"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, WDc[k], v, None if k in ('name', 'type') else INT if k in ('p', 'one', 'act', 'kw') else MONEY)
    for k in WD_KEYS:
        nm(f'wd_{k}', loc(ws.title, WDc[k], D0, last))


# ===================================================================================== 单位底稿（资产负债表）
BS_LINES = [('cash', '货币资金（本单位的账户）'), ('ar', '应收账款'), ('pre', '预付账款'), ('oar', '其他应收款'),
            ('tpre', '待摊／预付费用（时间差）'), ('icr', '板块往来（别的单位欠我们）'), ('ta', '资产合计'),
            ('ap', '应付账款'), ('adv', '预收账款'), ('oap', '其他应付款'), ('loan', '借款'), ('taxp', '应交税费'),
            ('tacc', '预提费用（时间差）'), ('icp', '板块往来（欠别的单位）'), ('tl', '负债合计'),
            ('cap', '股东投入'), ('re0', '开账未分配利润（倒算）'), ('re', '开账以后累计利润'), ('te', '所有者权益合计'),
            ('tle', '负债和所有者权益合计'), ('chk', '核对（资产－负债－权益，应为 0）')]
BS_HELP = [('own', '归属资金'), ('icn', '板块往来净额'), ('ich', '内部扣点·分摊净额'), ('oth', '没对上订单的回款·期初应收'), ('tnet', '时间差净额')]
BSK = [k for k, _ in BS_LINES] + [k for k, _ in BS_HELP]
# columns: A key, B label, then per unit u (1..5) 2 columns (月末, 年初), then 合计 (月末, 年初)
UD_COL = {(u, dk): CL(3 + (u - 1) * 2 + (0 if dk == 'e' else 1)) for u in range(1, 7) for dk in ('e', 's')}


def ud_row(key):
    return D0 + BSK.index(key)


def build_ud(ws, r):
    ws['A1'] = '单位底稿（隐藏）：资产负债表每一行，每个核算单位（家纺非主营、家具、窗帘、办公室、待分配）和合计，月末（e）、年初（s）'
    head(ws, 5, 'A', '行', helper=True)
    head(ws, 5, 'B', '项目', helper=True)
    for u in range(1, 7):
        for dk in ('e', 's'):
            head(ws, 5, UD_COL[(u, dk)], f'{(UNITS + ["合计"])[u - 1]}·{"月末" if dk == "e" else "年初"}', helper=True)
    d, z, f_, y, q, a = r.dd, r.zj, r.fp, r.fy, r.qc, r.acc
    for key in BSK:
        rr = ud_row(key)
        helper(ws, rr, 'A', key)
        helper(ws, rr, 'B', dict(BS_LINES + BS_HELP)[key])
        for u in range(1, 7):
            for dk, D in (('e', '月末'), ('s', '年初日')):
                ref = lambda k: f'{UD_COL[(u, dk)]}{ud_row(k)}'
                helper(ws, rr, UD_COL[(u, dk)], _bs_cell(r, key, u, dk, D, ref), MONEY)
    widths(ws, {'B': 28})
    ROWS['ud'] = {k: ud_row(k) for k in BSK}


def _units_of(u):
    return {1: (1, 2), 2: (3,), 3: (4,), 4: (5,), 5: (6,)}[u]


def _bs_cell(r, key, u, dk, D, ref):
    d, z, f_, y, q, a = r.dd, r.zj, r.fp, r.fy, r.qc, r.acc
    if u == 6:                                           # 合计 = sum of the five units (板块往来 net, should be 0)
        if key in ('icr', 'icp'):
            net = '+'.join(f'{UD_COL[(v, dk)]}{ud_row("icn")}' for v in range(1, 6))
            return f'=MAX(0,ROUND({net},2))' if key == 'icr' else f'=MAX(0,-ROUND({net},2))'
        if key in ('ta', 'tl', 'te', 'tle', 'chk'):
            return _totals(key, ref)
        return '=' + '+'.join(f'{UD_COL[(v, dk)]}{ud_row(key)}' for v in range(1, 6))
    le = lambda rng: f'{rng},"<="&{D}'
    if key == 'cash':
        if u == 5:
            return '=0'
        return (f'=ROUND(SUMIFS({a("open")},{a("unit_i")},{u})+SUMIFS({z("gross")},{z("holder")},{u},{le(z("date_u"))})'
                f'+SUMIFS({z("xfer")},{z("peer_h")},{u},{le(z("date_u"))}),2)')
    if key == 'own':
        acc = f'SUMIFS({a("open")},{a("unit_i")},{u})+' if u <= 4 else ''
        return (f'=ROUND({acc}SUMIFS({z("own")},{z("own_u")},{u},{le(z("date_u"))})'
                f'+SUMIFS({f_("cash")},{f_("unit_i")},{u},{le(f_("date_u"))}),2)')
    if key == 'ich':
        e = (f'SUMIFS({q("ic")},{q("unit_i")},{u})+SUMIFS({d("ic_u")},{d("icu")},{u},{le(d("date_u"))})'
             f'-SUMIFS({d("ic_u")},{d("unit_i")},{u},{le(d("date_u"))})')
        if u == 4:
            e += '+SUMIFS(md_pool,md_mend,"<="&' + D + ')'
        elif u <= 3:
            for b in _units_of(u):
                e += f'-SUMIFS(md_a{b},md_mend,"<="&{D})'
        return f'=ROUND({e},2)'
    if key == 'icn':
        return f'=ROUND({ref("own")}-{ref("cash")}+{ref("ich")},2)'
    if key == 'icr':
        return f'=MAX(0,{ref("icn")})'
    if key == 'icp':
        return f'=MAX(0,-{ref("icn")})'
    if key == 'oth':
        return (f'=ROUND(SUMIFS({q("ar")},{q("okey")},0,{q("unit_i")},{u})'
                f'-SUMIFS({z("own")},{z("kind")},{K["收货款"]},{z("okey")},0,{z("own_u")},{u},{le(z("date_u"))})'
                f'-SUMIFS({f_("cash")},{f_("kind")},{K["收货款"]},{f_("okey")},0,{f_("unit_i")},{u},{le(f_("date_u"))}),2)')
    if key in ('ar', 'adv'):
        arc = f'od_ar_{dk}'
        if key == 'ar':
            return f'=ROUND(SUMIFS({arc},od_unit,{u},{arc},">0")+MAX(0,{ref("oth")}),2)'
        return f'=ROUND(-SUMIFS({arc},od_unit,{u},{arc},"<0")+MAX(0,-{ref("oth")}),2)'
    if key in ('ap', 'pre', 'oar', 'oap'):
        kind = 'ap' if key in ('ap', 'pre') else 'o'
        colr = f'wd_{kind}{u}{dk}'
        pos = key in ('ap', 'oar')
        return f'=ROUND({"" if pos else "-"}SUMIFS({colr},{colr},"{">" if pos else "<"}0"),2)'
    if key == 'loan':
        return (f'=ROUND(SUMIFS({q("loan")},{q("unit_i")},{u})+SUMIFS({z("own")},{z("kind")},{K["借款"]},{z("own_u")},{u},{le(z("date_u"))})'
                f'+SUMIFS({f_("cash")},{f_("kind")},{K["借款"]},{f_("unit_i")},{u},{le(f_("date_u"))}),2)')
    if key == 'taxp':
        return (f'=IF(税费口径=2,0,ROUND(SUMIFS({q("taxv")},{q("unit_i")},{u})+SUMIFS({d("tax_u")},{d("unit_i")},{u},{le(d("date_u"))})'
                f'+SUMIFS({z("own")},{z("kind")},{K["税费"]},{z("own_u")},{u},{le(z("date_u"))})'
                f'+SUMIFS({f_("cash")},{f_("kind")},{K["税费"]},{f_("unit_i")},{u},{le(f_("date_u"))}),2))')
    if key == 'tnet':
        parts = []
        for kind in ('订单费用', '费用', '其他收入', '税费'):
            e = (f'SUMIFS({z("own")},{z("kind")},{K[kind]},{z("own_u")},{u},{le(z("rd"))})'
                 f'-SUMIFS({z("own")},{z("kind")},{K[kind]},{z("own_u")},{u},{le(z("date_u"))})'
                 f'+SUMIFS({f_("cash")},{f_("kind")},{K[kind]},{f_("unit_i")},{u},{le(f_("rd"))})'
                 f'-SUMIFS({f_("cash")},{f_("kind")},{K[kind]},{f_("unit_i")},{u},{le(f_("date_u"))})')
            parts.append(f'IF(税费口径=2,{e},0)' if kind == '税费' else e)
        return f'=ROUND({"+".join(parts)},2)'
    if key == 'tpre':
        return f'=MAX(0,{ref("tnet")})'
    if key == 'tacc':
        return f'=MAX(0,-{ref("tnet")})'
    if key == 'cap':
        return (f'=ROUND(SUMIFS({q("cap")},{q("unit_i")},{u})+SUMIFS({z("own")},{z("kind")},{K["股东"]},{z("own_u")},{u},{le(z("date_u"))})'
                f'+SUMIFS({f_("cash")},{f_("kind")},{K["股东"]},{f_("unit_i")},{u},{le(f_("date_u"))}),2)')
    if key == 're0':
        acc = f'SUMIFS({a("open")},{a("unit_i")},{u})' if u <= 4 else '0'
        return (f'=ROUND({acc}+SUMIFS({q("ar")},{q("unit_i")},{u})-SUMIFS({q("ap")},{q("unit_i")},{u})+SUMIFS({q("o")},{q("unit_i")},{u})'
                f'-SUMIFS({q("loan")},{q("unit_i")},{u})-IF(税费口径=1,SUMIFS({q("taxv")},{q("unit_i")},{u}),0)'
                f'+SUMIFS({q("ic")},{q("unit_i")},{u})-SUMIFS({q("cap")},{q("unit_i")},{u}),2)')
    if key == 're':
        rows = [mb_row(b, 'np') for b in _units_of(u)]
        pre = '+'.join(f'{MB_COL[0]}{x}' for x in rows)
        if dk == 's':
            return f"=ROUND({_mdref(pre)},2)"
        months = '+'.join(f'SUMIFS({_md()}{MB_COL[1]}{x}:{MB_COL[12]}{x},md_mon,"<="&选月)' for x in rows)
        return f"=ROUND({_mdref(pre)}+{months},2)"
    if key in ('ta', 'tl', 'te', 'tle', 'chk'):
        return _totals(key, ref)
    raise KeyError(key)


def _md():
    return f"'{MDG}'!"


def _mdref(expr):
    return '+'.join(_md() + t for t in expr.split('+'))


def _totals(key, ref):
    if key == 'ta':
        return '=' + '+'.join(ref(k) for k in ('cash', 'ar', 'pre', 'oar', 'tpre', 'icr'))
    if key == 'tl':
        return '=' + '+'.join(ref(k) for k in ('ap', 'adv', 'oap', 'loan', 'taxp', 'tacc', 'icp'))
    if key == 'te':
        return '=' + '+'.join(ref(k) for k in ('cap', 're0', 're'))
    if key == 'tle':
        return f'={ref("tl")}+{ref("te")}'
    if key == 'chk':
        return f'=ROUND({ref("ta")}-{ref("tle")},2)'


# ===================================================================================== 客户底稿
KD_P = [('k', '序'), ('r', '首行'), ('pair', '键'), ('cus', '客户'), ('shop', '店铺'), ('plat', '平台'), ('n', '订单数'),
        ('sales', '销售额'), ('ref', '退款'), ('rev', '收入'), ('gp', '毛利'), ('ar', '月末未收'), ('act', '有数'), ('kk', '累计')]
KDc = cols_of(KD_P)
KD_C = [(k, h) for k, h in KD_P if k not in ('shop', 'plat')]
KDCc = cols_of(KD_C, start=len(KD_P) + 2)


def build_kd(ws, r):
    ws['A1'] = '客户底稿（隐藏）：左边＝客户×店铺，右边＝客户合计；期间＝客户分析表选的本月或本年'
    for k, h in KD_P:
        head(ws, 5, KDc[k], h, helper=True)
    for k, h in KD_C:
        head(ws, 5, KDCc[k], '客户·' + h, helper=True)
    d = r.dd
    p0, p1 = '客户起', '客户止'
    for side, cmap, N, keyname, kcol in (('p', KDc, N_PAIR, 'pair', 'kp'), ('c', KDCc, N_CUS, 'cus_i', 'kc')):
        last = D0 + N - 1
        for j in range(1, N + 1):
            rr = D0 + j - 1
            c = lambda k: f'{cmap[k]}{rr}'
            R_ = c('r')
            key = c('pair')
            inper = f'{d("date_u")},">="&{p0},{d("date_u")},"<="&{p1}'
            lz = lambda e: f'=IF({R_}=0,0,{e})'
            f = {
                'k': j,
                'r': f'=IFERROR(MATCH({j},{d(kcol)},0),0)',
                'pair': f'=IF({R_}=0,0,INDEX({d(keyname)},{R_}))',
                'cus': f'=IF({R_}=0,"",INDEX({d("cus_u")},{R_})&"")',
                'n': lz(f'COUNTIFS({d(keyname)},{key},{d("first")},1,{inper})'),
                'sales': lz(f'SUMIFS({d("amt")},{d(keyname)},{key},{d("amt")},">0",{inper})'),
                'ref': lz(f'-SUMIFS({d("amt")},{d(keyname)},{key},{d("amt")},"<0",{inper})'),
                'rev': lz(f'SUMIFS({d("rev")},{d(keyname)},{key},{inper})'),
                'gp': lz(f'ROUND(SUMIFS({d("rev")},{d(keyname)},{key},{inper})-SUMIFS({d("cost")},{d(keyname)},{key},{inper})'
                         f'-SUMIFS({d("tax_u")},{d(keyname)},{key},{inper}),2)'),
                'ar': lz(f'SUMIFS(od_ar_e,od_{"pair" if side == "p" else "cus_i"},{key})'),
                'act': f'=IF(AND({R_}>0,OR({c("n")}>0,ABS({c("sales")})+ABS({c("ref")})>0.005,ABS({c("ar")})>0.005)),1,0)',
                'kk': f'={"0" if j == 1 else cmap["kk"] + str(rr - 1)}+{c("act")}',
            }
            if side == 'p':
                f['shop'] = f'=IF({R_}=0,"",INDEX({d("shop")},{R_})&"")'
                f['plat'] = f'=IF({R_}=0,"",IF(INDEX({d("plat_i")},{R_})=0,"",INDEX({r.pf("name")},INDEX({d("plat_i")},{R_}))&""))'
            for k, v in f.items():
                helper(ws, rr, cmap[k], v, None if k in ('cus', 'shop', 'plat') else INT if k in ('k', 'r', 'pair', 'n', 'act', 'kk')
                       else MONEY)
        for k in cmap:
            nm(f'kd{side}_{k}', loc(ws.title, cmap[k], D0, last))


# ===================================================================================== 资金底稿
ZD_KEYS = ['j', 'name', 'unit', 'b_y', 'b_m', 'b_e', 'inc_m', 'out_m', 'tin_m', 'tout_m', 'inc_y', 'out_y', 'tin_y', 'tout_y']
ZDc = dict(zip(ZD_KEYS, [CL(i + 1) for i in range(len(ZD_KEYS))]))


def build_zd(ws, r):
    ws['A1'] = '资金底稿（隐藏）：每个账户 年初、月初、月末余额，本月、本年的收入、支出、转入、转出'
    for k in ZD_KEYS:
        head(ws, 5, ZDc[k], k, helper=True)
    z, a = r.zj, r.acc
    last = D0 + N_ACC - 1
    for j in range(1, N_ACC + 1):
        rr = D0 + j - 1
        c = lambda k: f'{ZDc[k]}{rr}'
        bal = lambda D, op='<=': (f'ROUND(N(INDEX({a("open")},{j}))+SUMIFS({z("gross")},{z("acct_i")},{j},{z("date_u")},"{op}"&{D})'
                                  f'+SUMIFS({z("xfer")},{z("peer_i")},{j},{z("date_u")},"{op}"&{D}),2)')
        mv = lambda lo, kind_ok, sign: (f'SUMIFS({z("gross")},{z("acct_i")},{j},{z("kind")},"{kind_ok}",{z("gross")},"{sign}0",'
                                        f'{z("date_u")},">="&{lo},{z("date_u")},"<="&月末)')
        xf = lambda lo, sign: (f'SUMIFS({z("xfer")},{z("peer_i")},{j},{z("xfer")},"{sign}0",{z("date_u")},">="&{lo},{z("date_u")},"<="&月末)')
        tr_ = f'{K["内部转账"]}'
        f = {
            'j': j,
            'name': f'=INDEX({a("name")},{j})&""',
            'unit': f'=INDEX({a("unit_i")},{j})',
        }
        live = f'{c("name")}<>""'
        f['b_y'] = f'=IF({live},{bal("年初", "<")},0)'
        f['b_m'] = f'=IF({live},{bal("月初", "<")},0)'
        f['b_e'] = f'=IF({live},{bal("月末")},0)'
        for suf, lo in (('m', '月初'), ('y', '年初')):
            f[f'inc_{suf}'] = f'=IF({live},{mv(lo, "<>" + tr_, ">")},0)'
            f[f'out_{suf}'] = f'=IF({live},-{mv(lo, "<>" + tr_, "<")},0)'
            f[f'tin_{suf}'] = f'=IF({live},{mv(lo, tr_, ">")}+{xf(lo, ">")},0)'
            f[f'tout_{suf}'] = f'=IF({live},-({mv(lo, tr_, "<")}+{xf(lo, "<")}),0)'
        for k, v in f.items():
            helper(ws, rr, ZDc[k], v, None if k == 'name' else INT if k in ('j', 'unit') else MONEY)
    for k in ZD_KEYS:
        nm(f'zd_{k}', loc(ws.title, ZDc[k], D0, last))
