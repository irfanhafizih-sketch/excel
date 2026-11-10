"""Hidden calculation sheets of the A107 report book (units 1..12 = stores, 13 = 总部):
  渠道底稿 — every 收银渠道 × store: 收银 by the 支付方式 sheet (未分渠道 = 营业收入＋会员充值－支付方式合计), 收银到账 tagged to the store,
             to 总部 (split over the stores by what each still has pending in the channel), 待到账 before the year / month and at the
             month end
  库存底稿 — each store, the 36 months from 开账: 进销存 (月末库存 registered → 倒算; else 银豹成本; else 预估毛利率; else 进货即成本)
  分摊底稿 — the 36 months from 开账: 总部's profit or loss (all its lines), allocated to the stores by sales or by the ratio table
  资产底稿 — fixed assets and 长期待摊: depreciation / amortisation, held cost and accumulated amounts, disposals
  往来底稿 — every 往来单位 (company level): 应收／应付／其他往来 at 年初 and 月末, this year's flows, overdue
  月度底稿 — every 利润表 line × unit × {本月, 本年, 年前}, and the 首页 unit × the 12 months
  查询底稿 — running counts that list the rows of the 供应商对账单 and of the 工资汇总 employee list"""
from rbase107 import *

N_QD = N_CH
EXPK = [f'exp_{i}' for i in range(1, N_EXP + 1)]
INCK = [f'inc_{i}' for i in range(1, N_INC + 1)]


# ===================================================================================== period helpers
def ymc(rng, p):
    """SUMIFS criteria on a 年月 column: M 本月, Y 本年 (1..本月), P before the year, A up to the year start, B before the month,
    E up to the month end, int m = month m of the 首页 year"""
    return {'M': f'{rng},本月', 'Y': f'{rng},c_gey,{rng},c_le', 'P': f'{rng},c_lty', 'A': f'{rng},c_lty', 'B': f'{rng},c_ltm',
            'E': f'{rng},c_le'}.get(p, f'{rng},选年*100+{p}')


def mic(rng, p):
    """SUMIFS criteria on a month-index column (年*12+月-1)"""
    return {'M': f'{rng},本月序', 'Y': f'{rng},">="&年初序,{rng},"<="&本月序', 'P': f'{rng},"<"&年初序'}.get(p, f'{rng},选年*12+{p}-1')


def mi_bounds(p):
    return {'M': ('本月序', '本月序'), 'Y': ('年初序', '本月序'), 'P': ('报_开账序', '(年初序-1)')}.get(p, (f'(选年*12+{p}-1)', f'(选年*12+{p}-1)'))


def uc(U):
    """SUMIFS criteria value of a unit: 1..13, or 'S' = the 首页 unit (合计 = all)"""
    return '选店crit' if U == 'S' else str(U)


def ucond(U, rng):
    """SUMPRODUCT condition of a unit"""
    return f'(({rng}=选店序)+(选店序=0))' if U == 'S' else f'({rng}={U})'


def clamp_overlap(s, e, lo, hi):
    """elementwise MAX(0, MIN(e,hi) − MAX(s,lo) + 1) for SUMPRODUCT"""
    d = f'(({e}+{hi}-ABS({e}-{hi}))/2-({s}+{lo}+ABS({s}-{lo}))/2+1)'
    return f'(({d}+ABS({d}))/2)'


# ===================================================================================== 资产底稿
N_GD, N_TX = GD1 - R0 + 1, TX1 - R0 + 1
ADc = Cols(AD, 'ad', N_GD + N_TX)


def build_ad(ws, r):
    C = ADc
    C.reset()
    ws['A1'] = '资产底稿（隐藏）：固定资产（种类 1）和长期待摊（种类 2）的折旧摊销、月末和年初在账的金额、处置'
    keys = [('kind', '种类'), ('st', '店序'), ('no', '编号'), ('name', '名称'), ('cat', '类别'), ('buy', '购置/开始'), ('cost', '原值'),
            ('mdep', '月折旧摊销'), ('s1', '开账后起提'), ('n', '月数'), ('last', '末月序'), ('adj', '末月差额'), ('end', '止提序'), ('di', '处置序'),
            ('base', '开账已提'), ('cum_disp', '处置时累计'), ('acq', '发生序'), ('disp_amt', '处置价款'), ('act', '计入'),
            ('cumA', '年初累计'), ('cumM', '月末累计'), ('dep_m', '本月'), ('dep_y', '本年'), ('pre', '年前（开账后）'),
            ('heldA', '年初在账'), ('heldM', '月末在账'), ('disp_ym', '处置年月'), ('disp_pl', '处置损益'), ('dispA', '处置款(年初)'),
            ('dispM', '处置款(月末)'), ('newA', '开账后发生(年初)'), ('newM', '开账后发生(月末)'), ('show', '列出'), ('cnt', '列出序')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    for i in range(N_GD + N_TX):
        rr = D0 + i
        c = lambda k: f'${C[k]}{rr}'
        if i < N_GD:
            er = R0 + i
            g = lambda k: r.at(GD, f'${GDc[k]}${er}')
            f = {'kind': 1, 'no': f'={g("no")}&""', 'name': f'={g("name")}&""', 'cat': f'={g("kind")}&""',
                 'buy': f'=IF(ISNUMBER({g("buy")}),{g("buy")},"")', 'cost': f'=N({g("cost")})', 'disp_amt': f'=N({g("disp_amt")})'}
            for k in ('st', 'mdep', 's1', 'n', 'last', 'adj', 'end', 'di', 'base', 'cum_disp', 'acq'):
                f[k] = f'=N({g(k)})'
            f['act'] = f'=IF(AND({c("name")}<>"",{c("cost")}>0,{c("acq")}>0,{c("st")}>0,{c("di")}>=报_开账序),1,0)'
        else:
            er = R0 + i - N_GD
            g = lambda k: r.at(TX, f'${TXc[k]}${er}')
            f = {'kind': 2, 'no': f'={g("no")}&""', 'name': f'={g("name")}&""', 'cat': '长期待摊',
                 'buy': f'=IF(ISNUMBER({g("start")}),{g("start")},"")', 'cost': f'=N({g("cost")})',
                 'mdep': f'=N({g("mamt")})', 'end': f'=N({g("last")})', 'di': FAR, 'cum_disp': 0, 'disp_amt': 0}
            for k in ('st', 's1', 'n', 'last', 'adj', 'base', 'acq'):
                f[k] = f'=N({g(k)})'
            f['act'] = f'=IF(AND({c("name")}<>"",{c("cost")}>0,{c("acq")}>0,{c("st")}>0),1,0)'

        def cumf(X):
            return (f'=IF({c("act")}=0,0,{c("base")}+{c("mdep")}*MAX(0,MIN({X},{c("end")})-{c("s1")}+1)*({c("n")}>0)'
                    f'+IF(AND({c("n")}>0,{c("last")}<={X},{c("last")}<={c("di")}),{c("adj")},0))')
        f.update({
            'cumA': cumf('年初点'), 'cumM': cumf('本月序'),
            'dep_m': f'=IF({c("act")}=0,0,IF(AND({c("n")}>0,{c("s1")}<=本月序,{c("end")}>=本月序),{c("mdep")},0)'
                     f'+IF(AND({c("n")}>0,{c("last")}=本月序,{c("last")}<={c("di")}),{c("adj")},0))',
            'dep_y': f'={c("cumM")}-{c("cumA")}',
            'pre': f'=IF({c("act")}=0,0,{c("cumA")}-{c("base")})',
            'heldA': f'=IF(AND({c("act")}=1,{c("acq")}<=年初点,{c("di")}>年初点),1,0)',
            'heldM': f'=IF(AND({c("act")}=1,{c("acq")}<=本月序,{c("di")}>本月序),1,0)',
            'disp_ym': f'=IF(AND({c("act")}=1,{c("di")}<{FAR}),INT({c("di")}/12)*100+MOD({c("di")},12)+1,0)',
            'disp_pl': f'=IF({c("disp_ym")}=0,0,{c("disp_amt")}-({c("cost")}-{c("cum_disp")}))',
            'dispA': f'=IF(AND({c("act")}=1,{c("di")}<=年初点),{c("disp_amt")},0)',
            'dispM': f'=IF(AND({c("act")}=1,{c("di")}<=本月序),{c("disp_amt")},0)',
            'newA': f'=IF(AND({c("act")}=1,{c("acq")}>=报_开账序,{c("acq")}<=年初点),{c("cost")},0)',
            'newM': f'=IF(AND({c("act")}=1,{c("acq")}>=报_开账序,{c("acq")}<=本月序),{c("cost")},0)',
            'show': f'=IF(AND({c("act")}=1,{c("di")}>=年初序,{c("acq")}<=本月序),1,0)',
            'cnt': f'={c("show")}' if i == 0 else f'=${C["cnt"]}{rr - 1}+{c("show")}',
        })
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)


def ad_dep(kind, U, X):
    """depreciation (kind 1) or amortisation (kind 2) of month index X for unit U"""
    a = ADc.nm
    u = ucond(U, a('st'))
    return (f'SUMPRODUCT(({a("kind")}={kind})*{u}*{a("act")}*{a("mdep")}*({a("n")}>0)*({a("s1")}<={X})*({a("end")}>={X}))'
            f'+SUMPRODUCT(({a("kind")}={kind})*{u}*{a("act")}*{a("adj")}*({a("n")}>0)*({a("last")}={X})*({a("last")}<={a("di")}))')


# ===================================================================================== 库存底稿 (36-month window per store)
KDc = Cols(KD, 'kd', N_ST * WIN)


def kd_row(k, i):
    return D0 + (k - 1) * WIN + i


def build_kd(ws, r):
    C = KDc
    C.reset()
    jh, db, bs, kc, sk, ly, yk = r.jh, r.db, r.bs, r.kc, r.sk, r.ly, r.yk
    ws['A1'] = f'库存底稿（隐藏）：每家店从开账起 {WIN} 个月的进销存（自营商品，成本金额）'
    keys = [('k', '店序'), ('i', '第几月'), ('mi', '月序'), ('ym', '年月'), ('jh', '进货'), ('din', '调入'), ('dout', '调出'), ('loss', '报损'),
            ('adj', '库存调整'), ('lou', '其中漏录'), ('net', '净流入'), ('sales', '自营销售'), ('pcost', '银豹成本'), ('reg', '有登记'),
            ('regamt', '登记库存'), ('start', '月初库存'), ('cogs', '销售成本'), ('end', '月末库存'), ('how', '成本来源')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    for k in range(1, N_ST + 1):
        margin = r.at(JC, f'${STc["margin"]}${ST0 + k - 1}')
        inv0 = r.at(JC, f'${STc["inv0"]}${ST0 + k - 1}')
        for i in range(WIN):
            rr = kd_row(k, i)
            c = lambda x: f'${C[x]}{rr}'
            ym_ = c('ym')
            f = {
                'k': k, 'i': i, 'mi': f'=报_开账序+{i}', 'ym': f'=INT({c("mi")}/12)*100+MOD({c("mi")},12)+1',
                'jh': f'=SUMIFS({jh("amt")},{jh("use")},1,{jh("st")},{k},{jh("ym")},{ym_})',
                'din': f'=SUMIFS({db("val")},{db("in_st")},{k},{db("ym")},{ym_})',
                'dout': f'=SUMIFS({db("val")},{db("out_st")},{k},{db("ym")},{ym_})',
                'loss': f'=SUMIFS({bs("val")},{bs("st")},{k},{bs("ym")},{ym_})',
                'adj': f'=SUMIFS({kc("delta")},{kc("st")},{k},{kc("ym")},{ym_})',
                'lou': f'=SUMIFS({kc("lou")},{kc("st")},{k},{kc("ym")},{ym_})',
                'net': f'={c("jh")}+{c("din")}-{c("dout")}-{c("loss")}+{c("adj")}',
                'sales': f'=SUMIFS({sk("rev")},{sk("use")},1,{sk("st")},{k},{sk("ym")},{ym_})-SUMIFS({ly("s_u")},{ly("st")},{k},{ly("ym")},{ym_})',
                'pcost': f'=IF({r.setting("poscost", "C")}=1,SUMIFS({sk("cost")},{sk("use")},1,{sk("st")},{k},{sk("ym")},{ym_}),0)',
                'reg': f'=IF(COUNTIFS({yk("st")},{k},{yk("ym")},{ym_},{yk("use")},1)>0,1,0)',
                'regamt': f'=SUMIFS({yk("amt_u")},{yk("st")},{k},{yk("ym")},{ym_})',
                'start': f'=N({inv0})' if i == 0 else f'=${C["end"]}{rr - 1}',
                'cogs': (f'=IF({c("reg")}=1,{c("start")}+{c("net")}-{c("regamt")},IF({c("pcost")}<>0,{c("pcost")},'
                         f'IF(ISNUMBER({margin}),{c("sales")}*(1-{margin}),{c("net")})))'),
                'end': f'={c("start")}+{c("net")}-{c("cogs")}',
                'how': f'=IF({c("reg")}=1,1,IF({c("pcost")}<>0,2,IF(ISNUMBER({margin}),3,4)))',
            }
            for x, v in f.items():
                helper(ws, rr, C[x], v, INT if x in ('k', 'i', 'mi', 'ym', 'reg', 'how') else MONEY)
    for x in C.m:
        C.nm(x)


def kd_sum(key, U, p):
    """sum of a 库存底稿 column over the months of period p for unit U (stores only; 总部 has none)"""
    return f'SUMIFS({KDc.nm(key)},{KDc.nm("k")},{uc(U)},{mic(KDc.nm("mi"), p)})'


def kd_at(key, U, X):
    """a 库存底稿 column at month index X (month-end values: start / end) for unit U"""
    return f'SUMIFS({KDc.nm(key)},{KDc.nm("k")},{uc(U)},{KDc.nm("mi")},{X})'


# ===================================================================================== 分摊底稿 (36-month window)
FTc = Cols(FT, 'ft', WIN)


def build_ft(ws, r):
    C = FTc
    C.reset()
    zj, fy, gz, dz, sk = r.zj, r.fy, r.gz, r.dz, r.sk
    a = ADc.nm
    ws['A1'] = f'分摊底稿（隐藏）：从开账起 {WIN} 个月，总部每个月的利润（分摊前，一般是负数＝净费用）按销售额或按比例分到各店'
    keys = [('i', '第几月'), ('mi', '月序'), ('ym', '年月'), ('zj', '资金流水收入费用'), ('fy', '费用登记'), ('wage', '人工成本'), ('fee', '手续费'),
            ('dz', '供应商对账'), ('dep', '折旧'), ('amort', '摊销'), ('disp', '处置损益'), ('hqpa', '总部利润（分摊前）')]
    keys += [(f'R{k}', f'店{k}营业收入') for k in range(1, N_ST + 1)] + [('RS', '营业收入合计'), ('lt', '比例表起用')]
    keys += [(f'r{k}', f'店{k}比例') for k in range(1, N_ST + 1)] + [('rS', '比例合计')]
    keys += [(f's{k}', f'店{k}份额') for k in range(1, N_ST + 1)]
    keys += [(f'a{k}', f'店{k}分摊') for k in range(1, N_ST + 1)] + [('ahq', '总部分出去（负）')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    for i in range(WIN):
        rr = D0 + i
        c = lambda x: f'${C[x]}{rr}'
        ym_, mi_ = c('ym'), c('mi')
        f = {
            'i': i, 'mi': f'=报_开账序+{i}', 'ym': f'=INT({mi_}/12)*100+MOD({mi_},12)+1',
            'zj': (f'=SUMIFS({zj("net")},{zj("st")},{HQ},{zj("ym")},{ym_},{zj("ct")},1)'
                   f'+SUMIFS({zj("net")},{zj("st")},{HQ},{zj("ym")},{ym_},{zj("ct")},2)'),
            'fy': (f'=SUMIFS({fy("mamt_u")},{fy("st")},{HQ},{fy("ct")},1,{fy("s")},"<="&{mi_},{fy("e")},">="&{mi_})'
                   f'-SUMIFS({fy("mamt_u")},{fy("st")},{HQ},{fy("ct")},2,{fy("s")},"<="&{mi_},{fy("e")},">="&{mi_})'),
            'wage': f'=-SUMIFS({gz("cost")},{gz("st")},{HQ},{gz("ym")},{ym_})',
            'fee': f'=-SUMIFS({zj("fee_n")},{zj("st")},{HQ},{zj("ym")},{ym_})',
            'dz': '=' + '+'.join(f'SUMIFS({dz(x)},{dz("st")},{HQ},{dz("ym")},{ym_})' for x in ('cost', 'other', 'exp', 'oinc')),
            'dep': f'=-({ad_dep(1, HQ, mi_)})',
            'amort': f'=-({ad_dep(2, HQ, mi_)})',
            'disp': f'=SUMIFS({a("disp_pl")},{a("kind")},1,{a("st")},{HQ},{a("disp_ym")},{ym_})',
            'hqpa': f'=SUM({c("zj")}:{c("disp")})',
        }
        for k in range(1, N_ST + 1):
            f[f'R{k}'] = f'=SUMIFS({sk("rev")},{sk("use")},1,{sk("st")},{k},{sk("ym")},{ym_})'
            f[f'r{k}'] = f'=IF({c("lt")}<0,N(门店权重{k}),SUMIFS({r.rt(k)},{r.rt("mi")},{c("lt")}))'
            f[f's{k}'] = f'=IF(AND(报_按销售额=1,{c("RS")}<>0),{c(f"R{k}")}/{c("RS")},IF({c("rS")}>0,{c(f"r{k}")}/{c("rS")},0))'
            f[f'a{k}'] = f'=-{c("hqpa")}*{c(f"s{k}")}'
        f['RS'] = f'=SUM({c("R1")}:{c(f"R{N_ST}")})'
        f['lt'] = f'=_xlfn.MAXIFS({r.rt("mi")},{r.rt("mi")},"<="&{mi_})'
        f['rS'] = f'=SUM({c("r1")}:{c(f"r{N_ST}")})'
        f['ahq'] = f'=-SUM({c("a1")}:{c(f"a{N_ST}")})'
        for x, v in f.items():
            helper(ws, rr, C[x], v, '0.0000' if x[0] == 's' and x[1:].isdigit() else (INT if x in ('i', 'mi', 'ym', 'lt') else MONEY))
    for x in C.m:
        C.nm(x)
    nm('ft_amat', f"'{FT}'!${C['a1']}${D0}:${C['ahq']}${D0 + WIN - 1}")
    for k in range(1, N_ST + 1):
        nm(f'门店权重{k}', r.at(JC, f'${STc["w_u"]}${ST0 + k - 1}'))


def ft_alloc(U, p):
    """总部费用分摊 charged to unit U in period p (stores: positive = expense; 总部: minus what it gave out)"""
    m = mic(FTc.nm('mi'), p)
    if U == 'S':
        return f'IF(选店序=0,0,SUMIFS(INDEX(ft_amat,0,选店序),{m}))'
    key = 'ahq' if U == HQ else f'a{U}'
    return f'SUMIFS({FTc.nm(key)},{m})'


# ===================================================================================== 渠道底稿
QD_SLOTS = ['PA', 'PB', 'Pm', 'TA', 'TB', 'Tm', 'RA', 'RB', 'RM', 'NA', 'NB', 'NM']        # per store
QD_CO = ['PA', 'PB', 'Pm', 'TA', 'TB', 'Tm', 'UA', 'UB', 'Um', 'SA', 'SB', 'SM', 'CA', 'CB', 'CM', 'HA', 'HB', 'HM']   # company


def qd_col(k, slot):
    return CL(5 + (k - 1) * len(QD_SLOTS) + QD_SLOTS.index(slot))


def qd_cc(slot):
    return CL(5 + N_ST * len(QD_SLOTS) + QD_CO.index(slot))


def qd_rng(k, slot):
    return loc(QD, qd_col(k, slot), D0, D0 + N_QD - 1)


def qd_crng(slot):
    return loc(QD, qd_cc(slot), D0, D0 + N_QD - 1)


def build_qd(ws, r):
    zj, zf, sk = r.zj, r.zf, r.sk
    ws['A1'] = ('渠道底稿（隐藏）：每个收银渠道 × 每家店：收银（P）、记到这家店的收银到账（T）、还没到的（R＝收银－已到，负数算 0）、待到账（N）；'
                '年初前（A）、本月前（B）、本月（m）、月末（M）；总部收到的（U）按各店这个渠道还没到的比例分（S＝各店 R 合计）')
    heads(ws, 5, 'A', ['序', '渠道', '方式码', '费率'])
    for k in range(1, N_ST + 1):
        for s_ in QD_SLOTS:
            head(ws, 5, qd_col(k, s_), f'{k}{s_}', helper=True)
    for s_ in QD_CO:
        head(ws, 5, qd_cc(s_), f'全{s_}', helper=True)
    last = D0 + N_QD - 1
    for j in range(1, N_QD + 1):
        rr = D0 + j - 1
        hs = lambda c_: r.at(HS, f'${c_}${CH0 + j - 1}')
        helper(ws, rr, 'A', j, INT)
        helper(ws, rr, 'B', f'={hs(CHc["name"])}&""')
        helper(ws, rr, 'C', f'=N({hs(CHc["mode_i"])})', INT)
        helper(ws, rr, 'D', f'=N({hs(CHc["rate"])})', '0.00%')
        to = f'($C{rr}=1)'
        for k in range(1, N_ST + 1):
            c = lambda s_: f'{qd_col(k, s_)}{rr}'
            if j < N_QD:
                pos = lambda p: f'SUMIFS({zf("amt")},{zf("use")},1,{zf("st")},{k},{zf("ch_i")},{j},{ymc(zf("ym"), p)})'
            else:          # 未分渠道 = 营业收入 + 会员充值 − 支付方式合计
                pos = lambda p, k=k: (f'SUMIFS({sk("rev")},{sk("use")},1,{sk("st")},{k},{ymc(sk("ym"), p)})'
                                      f'+SUMIFS({sk("topup")},{sk("use")},1,{sk("st")},{k},{ymc(sk("ym"), p)})')
            tag = lambda p: f'SUMIFS({zj("gr")},{zj("ch_i")},{j},{zj("st")},{k},{ymc(zj("ym"), p)})'
            for s_, p in (('PA', 'A'), ('PB', 'B'), ('Pm', 'M')):
                body = pos(p)
                if j == N_QD:          # to the cent: a channel with nothing left must be exactly 0 (the shares divide by it)
                    col_ = qd_col(k, s_)
                    body = f'ROUND({body}-SUM({col_}{D0}:{col_}{rr - 1}),2)'
                helper(ws, rr, qd_col(k, s_), '=' + body, MONEY)
            for s_, p in (('TA', 'A'), ('TB', 'B'), ('Tm', 'M')):
                helper(ws, rr, qd_col(k, s_), '=' + tag(p), MONEY)
            for s_, R_, P_, T_ in (('A', 'RA', c('PA'), c('TA')), ('B', 'RB', c('PB'), c('TB')),
                                   ('M', 'RM', f'({c("PB")}+{c("Pm")})', f'({c("TB")}+{c("Tm")})')):
                helper(ws, rr, qd_col(k, R_), f'=MAX(0,{to}*{P_}-{T_})', MONEY)
            for s_, R_, P_, T_, U_, S_ in (('NA', 'RA', c('PA'), c('TA'), qd_cc('UA') + str(rr), qd_cc('SA') + str(rr)),
                                           ('NB', 'RB', c('PB'), c('TB'), qd_cc('UB') + str(rr), qd_cc('SB') + str(rr)),
                                           ('NM', 'RM', f'({c("PB")}+{c("Pm")})', f'({c("TB")}+{c("Tm")})',
                                            f'({qd_cc("UB")}{rr}+{qd_cc("Um")}{rr})', qd_cc('SM') + str(rr))):
                helper(ws, rr, qd_col(k, s_), f'={to}*{P_}-{T_}-IF({S_}=0,0,{U_}*{c(R_)}/{S_})', MONEY)
        cc = lambda s_: f'{qd_cc(s_)}{rr}'
        for s_ in ('PA', 'PB', 'Pm', 'TA', 'TB', 'Tm'):
            helper(ws, rr, qd_cc(s_), '=' + '+'.join(f'{qd_col(k, s_)}{rr}' for k in range(1, N_ST + 1)), MONEY)
        for s_ in ('A', 'B', 'M'):
            helper(ws, rr, qd_cc('S' + s_), '=' + '+'.join(f'{qd_col(k, "R" + s_)}{rr}' for k in range(1, N_ST + 1)), MONEY)
        for s_, p in (('UA', 'A'), ('UB', 'B'), ('Um', 'M')):
            helper(ws, rr, qd_cc(s_), f'=SUMIFS({zj("gr")},{zj("ch_i")},{j},{zj("st")},{HQ},{ymc(zj("ym"), p)})', MONEY)
        for s_, P_, T_, U_ in (('A', cc('PA'), cc('TA'), cc('UA')), ('B', cc('PB'), cc('TB'), cc('UB')),
                               ('M', f'({cc("PB")}+{cc("Pm")})', f'({cc("TB")}+{cc("Tm")})', f'({cc("UB")}+{cc("Um")})')):
            helper(ws, rr, qd_cc('C' + s_), f'={to}*{P_}-{T_}-{U_}', MONEY)
            helper(ws, rr, qd_cc('H' + s_), f'=IF({cc("S" + s_)}=0,-{U_},0)', MONEY)
    nm('qd_name', loc(QD, 'B', D0, last))
    nm('qd_mode', loc(QD, 'C', D0, last))
    nm('qd_rate', loc(QD, 'D', D0, last))


# ===================================================================================== 往来底稿 (company level)
N_WL = WL1 - R0 + 1
WDc = Cols(WD, 'wd', N_WL)
WD_FLOWS = [('jh_y', '本年进货（含漏录）'), ('ly_y', '本年联营返还'), ('fy_y', '本年费用登记'), ('ded_y', '本年扣款'), ('pay_y', '本年付款')]


def build_wd(ws, r):
    C = WDc
    C.reset()
    zj, jh, ly, kc, fy, dz, wl, zf = r.zj, r.jh, r.ly, r.kc, r.fy, r.dz, r.wl, r.zf
    ws['A1'] = '往来底稿（隐藏）：每个往来单位（全公司）的应收、应付、其他往来（年初、月末），本年发生，逾期；名称重复的只算第一个'
    keys = [('p', '序号'), ('name', '名称'), ('kind', '类型'), ('mode', '经营方式'), ('days', '账期'), ('first', '第一个'), ('ar0', '期初应收'),
            ('ap0', '期初应付'), ('ot0', '期初其他'), ('arA', '应收年初'), ('arM', '应收月末'), ('apA', '应付年初'), ('apM', '应付月末'),
            ('otA', '其他年初'), ('otM', '其他月末')] + WD_FLOWS + [('recent', '账期内新增'), ('overdue', '逾期应付'), ('show', '列出'),
                                                                    ('cnt', '列出序')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    for i in range(1, N_WL + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        c = lambda k: f'${C[k]}{rr}'
        w = lambda k: r.at(WL, f'${WLc[k]}${er}')
        fo = c('first')
        f = {'p': i, 'name': f'={w("name")}&""', 'kind': f'={w("kind")}&""', 'mode': f'={w("mode")}&""', 'days': f'=N({w("days")})',
             'first': f'=N({w("first")})', 'ar0': f'={fo}*N({w("ar0")})', 'ap0': f'={fo}*N({w("ap0")})', 'ot0': f'={fo}*N({w("ot0")})'}
        for d in ('A', 'M'):
            X = 'A' if d == 'A' else 'E'
            f[f'ap{d}'] = (f'=IF({fo}=0,0,{c("ap0")}+SUMIFS({jh("amt")},{jh("use")},1,{jh("party_i")},{i},{ymc(jh("ym"), X)})'
                           f'+SUMIFS({ly("r_u")},{ly("party_i")},{i},{ymc(ly("ym"), X)})+SUMIFS({kc("lou")},{kc("party_i")},{i},{ymc(kc("ym"), X)})'
                           f'+SUMIFS({fy("amt_u")},{fy("party_i")},{i},{fy("ct")},2,{ymc(fy("ym"), X)})'
                           f'-SUMIFS({dz("okt")},{dz("party_i")},{i},{ymc(dz("ym"), X)})'
                           f'+SUMIFS({zj("net")},{zj("party_i")},{i},{zj("ct")},{TC["付款"]},{ymc(zj("ym"), X)}))')
            posar = f'IF(AND({c("name")}="{POS_AR}"),SUMIFS({zf("amt")},{zf("use")},1,{zf("mode")},4,{ymc(zf("ym"), X)}),0)'
            f[f'ar{d}'] = (f'=IF({fo}=0,0,{c("ar0")}+SUMIFS({fy("amt_u")},{fy("party_i")},{i},{fy("ct")},1,{ymc(fy("ym"), X)})'
                           f'-SUMIFS({zj("net")},{zj("party_i")},{i},{zj("ct")},{TC["收款"]},{ymc(zj("ym"), X)})+{posar})')
            f[f'ot{d}'] = (f'=IF({fo}=0,0,{c("ot0")}-SUMIFS({zj("net")},{zj("party_i")},{i},{zj("ct")},{TC["往来"]},{ymc(zj("ym"), X)})'
                           f'-SUMIFS({dz("dep")},{dz("party_i")},{i},{ymc(dz("ym"), X)}))')
        y = lambda rng: ymc(rng, 'Y')
        g = lambda body: f'=IF({fo}=0,0,{body})'
        f['jh_y'] = g(f'SUMIFS({jh("amt")},{jh("use")},1,{jh("party_i")},{i},{y(jh("ym"))})+SUMIFS({kc("lou")},{kc("party_i")},{i},{y(kc("ym"))})')
        f['ly_y'] = g(f'SUMIFS({ly("r_u")},{ly("party_i")},{i},{y(ly("ym"))})')
        f['fy_y'] = g(f'SUMIFS({fy("amt_u")},{fy("party_i")},{i},{fy("ct")},2,{y(fy("ym"))})')
        f['ded_y'] = g(f'SUMIFS({dz("okt")},{dz("party_i")},{i},{y(dz("ym"))})')
        f['pay_y'] = g(f'-SUMIFS({zj("net")},{zj("party_i")},{i},{zj("ct")},{TC["付款"]},{y(zj("ym"))})')
        win = lambda rng: f'{rng},">"&(月末-{c("days")}),{rng},"<="&月末'
        f['recent'] = g(f'SUMIFS({jh("amt")},{jh("use")},1,{jh("party_i")},{i},{win(jh("date"))})'
                        f'+SUMIFS({ly("r_u")},{ly("party_i")},{i},{win(ly("dd"))})+SUMIFS({kc("lou")},{kc("party_i")},{i},{win(kc("date"))})'
                        f'+SUMIFS({fy("amt_u")},{fy("party_i")},{i},{fy("ct")},2,{win(fy("date"))})')
        f['overdue'] = f'=IF(OR({fo}=0,{c("days")}<=0,{c("apM")}<=0.005),0,MAX(0,{c("apM")}-{c("recent")}))'
        f['show'] = ('=IF(OR(' + ','.join(f'ABS({c(k)})>0.005' for k in ('apA', 'apM', 'arA', 'arM', 'otA', 'otM', 'jh_y', 'pay_y', 'ded_y'))
                     + '),1,0)')
        f['cnt'] = f'={c("show")}' if i == 1 else f'=${C["cnt"]}{rr - 1}+{c("show")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in ('name', 'kind', 'mode') else (INT if k in ('p', 'first', 'show', 'cnt', 'days') else MONEY))
    for k in C.m:
        C.nm(k)


# ===================================================================================== 月度底稿
MDc = {}
MD_U0 = 4                # D: unit 1 本月
MD_S0 = MD_U0 + HQ * 3   # the 首页 unit × 12 months


def md_col(U, p):
    if U == 'S':
        return CL(MD_S0 + p - 1)
    return CL(MD_U0 + (U - 1) * 3 + 'MYP'.index(p))


def md_ref(key, U, p):
    return f"'{MD}'!${md_col(U, p)}${MDc[key]}"


PL_KEYS = []             # (key, label, kind) in 利润表 order; kind: 'auto' / 'total' / 'slot' / 'sec'


def _pl_lines():
    out = [('sec', '一、营业收入', 'sec'), ('pos', '收银营业收入（银豹实收，含联营商品）', 'auto'), ('ly_net', '减：联营结算款（净额法才有）', 'auto'),
           ('oth_biz', '供应商费用收入（新品、堆头、节庆等）', 'auto'), ('rev', '营业收入合计', 'total'),
           ('sec', '二、营业成本', 'sec'), ('cogs', '自营商品销售成本', 'auto'), ('ly_cost', '联营商品结算成本（总额法）', 'auto'),
           ('rebate', '减：供应商返利、负毛利冲平', 'auto'), ('cost', '营业成本合计', 'total'), ('gross', '三、营业毛利', 'total'),
           ('sec', '四、费用', 'sec'), ('loss', '商品报损', 'auto'), ('count', '盘亏（盘盈为负）及库存调整', 'auto'),
           ('disc', '销售折扣（积分、优惠券）', 'auto'), ('wage', '人工成本（工资表：应发＋公司社保公积金）', 'auto')]
    out += [(k, None, 'slot') for k in EXPK]
    out += [('exp_x', '其他费用类别（超出上面的）', 'auto'), ('fee', '支付手续费（收银到账扣的）', 'auto'), ('cut', '减：供应商承担的费用（水电等）', 'auto'),
            ('dep', '固定资产折旧', 'auto'), ('amort', '长期待摊费用摊销', 'auto'), ('opex', '费用合计', 'total'),
            ('op', '五、经营利润（毛利－费用）', 'total'), ('sec', '六、其他收支', 'sec')]
    out += [(k, None, 'slot') for k in INCK]
    out += [('inc_x', '其他收入类别（超出上面的）', 'auto'), ('oinc', '供应商付款抹零等', 'auto'), ('disp', '资产处置损益', 'auto'),
            ('other', '其他收支合计', 'total'), ('pre', '七、利润（分摊总部费用以前）', 'total'),
            ('alloc', '减：总部费用分摊（总部栏＝分出去的）', 'auto'), ('profit', '八、净利润', 'total'),
            ('sec', '参考（不重复计入）', 'sec'), ('ly_sales', '其中：联营商品销售额', 'auto'), ('ly_comm', '　　　联营扣点及扣费', 'auto'),
            ('ly_ret', '　　　联营结算款（返还给专柜）', 'auto'), ('self_sales', '　　　自营商品销售额', 'auto'), ('sales_g', '银豹销售额（优惠退货前）', 'auto'),
            ('disc_g', '　　　优惠', 'auto'), ('ret_g', '　　　退货', 'auto'), ('cnt', '单数（客流）', 'auto')]
    return out


PL_LINES = _pl_lines()


def build_md(ws, r):
    zj, sk, ly, dz, kc, bs, zf, gz, fy, lb = r.zj, r.sk, r.ly, r.dz, r.kc, r.bs, r.zf, r.gz, r.fy, r.lb
    a = ADc.nm
    MDc.clear()
    ws['A1'] = '月度底稿（隐藏）：利润表每一行 × 每家店、总部（本月、本年 1～首页月份、年前＝开账到上年末），和首页选的门店（合计＝全部）的 12 个月'
    heads(ws, 5, 'A', ['行', '项目', '类别'])
    for u in UNITS:
        for p, t in zip('MYP', ('本月', '本年', '年前')):
            head(ws, 5, md_col(u, p), t, helper=True)
        ws.cell(4, col(md_col(u, 'M')), f'={uname(u)}' if u <= N_ST else PUB).font = F_SECTION
    for m in range(1, 13):
        h = head(ws, 5, md_col('S', m), m, helper=True)
        h.number_format = MONTH_HDR
    ws.cell(4, col(md_col('S', 1)), '=选店').font = F_SECTION
    rows = [x for x in PL_LINES if x[0] != 'sec']
    for i, (key, label, kind) in enumerate(rows):
        MDc[key] = D0 + i
    ref = lambda key, U, p: f'{md_col(U, p)}{MDc[key]}'

    def fyam(L, U, p):
        if p in ('M',) or isinstance(p, int):
            X = '本月序' if p == 'M' else f'(选年*12+{p}-1)'
            return f'SUMIFS({fy("mamt_u")},{fy("line")},{L},{fy("st")},{uc(U)},{fy("s")},"<="&{X},{fy("e")},">="&{X})'
        lo, hi = mi_bounds(p)
        return f'SUMPRODUCT({fy("mamt_u")}*({fy("line")}={L})*{ucond(U, fy("st"))}*{clamp_overlap(fy("s"), fy("e"), lo, hi)})'

    def zline(L, U, p, sign=''):
        return f'{sign}SUMIFS({zj("net")},{zj("line")},{L},{zj("st")},{uc(U)},{ymc(zj("ym"), p)})'

    def dep(kind, U, p):
        if p == 'M':
            return f'SUMIFS({a("dep_m")},{a("kind")},{kind},{a("st")},{uc(U)})'
        if p == 'Y':
            return f'SUMIFS({a("dep_y")},{a("kind")},{kind},{a("st")},{uc(U)})'
        if p == 'P':
            return f'SUMIFS({a("pre")},{a("kind")},{kind},{a("st")},{uc(U)})'
        return ad_dep(kind, U, f'(选年*12+{p}-1)')

    def line(key, U, p):
        y = lambda rng: ymc(rng, p)
        s = lambda k: ref(k, U, p)
        if key.startswith('exp_') and key != 'exp_x':
            L = int(key[4:])
            return f'{zline(L, U, p, "-")}+{fyam(L, U, p)}'
        if key.startswith('inc_') and key != 'inc_x':
            L = 100 + int(key[4:])
            return f'{zline(L, U, p)}+{fyam(L, U, p)}'
        F = {
            'pos': f'SUMIFS({sk("rev")},{sk("use")},1,{sk("st")},{uc(U)},{y(sk("ym"))})',
            'ly_net': f'IF(报_联营总额=1,0,{s("ly_ret")})',
            'oth_biz': f'SUMIFS({dz("other")},{dz("st")},{uc(U)},{y(dz("ym"))})',
            'rev': f'{s("pos")}-{s("ly_net")}+{s("oth_biz")}',
            'cogs': kd_sum('cogs', U, p),
            'ly_cost': f'IF(报_联营总额=1,{s("ly_ret")},0)',
            'rebate': f'SUMIFS({dz("cost")},{dz("st")},{uc(U)},{y(dz("ym"))})',
            'cost': f'{s("cogs")}+{s("ly_cost")}-{s("rebate")}',
            'gross': f'{s("rev")}-{s("cost")}',
            'loss': f'SUMIFS({bs("val")},{bs("st")},{uc(U)},{y(bs("ym"))})',
            'count': f'-(SUMIFS({kc("delta")},{kc("st")},{uc(U)},{y(kc("ym"))})-SUMIFS({kc("lou")},{kc("st")},{uc(U)},{y(kc("ym"))}))',
            'disc': f'SUMIFS({zf("amt")},{zf("use")},1,{zf("mode")},3,{zf("st")},{uc(U)},{y(zf("ym"))})',
            'wage': f'SUMIFS({gz("cost")},{gz("st")},{uc(U)},{y(gz("ym"))})',
            'exp_x': f'{zline(N_EXP + 1, U, p, "-")}+{fyam(N_EXP + 1, U, p)}',
            'fee': f'SUMIFS({zj("fee_n")},{zj("st")},{uc(U)},{y(zj("ym"))})',
            'cut': f'SUMIFS({dz("exp")},{dz("st")},{uc(U)},{y(dz("ym"))})',
            'dep': dep(1, U, p),
            'amort': dep(2, U, p),
            'opex': '+'.join(s(k) for k in ['loss', 'count', 'disc', 'wage'] + EXPK + ['exp_x', 'fee']) + f'-{s("cut")}+{s("dep")}+{s("amort")}',
            'op': f'{s("gross")}-{s("opex")}',
            'inc_x': f'{zline(100 + N_INC + 1, U, p)}+{fyam(100 + N_INC + 1, U, p)}',
            'oinc': f'SUMIFS({dz("oinc")},{dz("st")},{uc(U)},{y(dz("ym"))})',
            'disp': f'SUMIFS({a("disp_pl")},{a("kind")},1,{a("st")},{uc(U)},{ymc(a("disp_ym"), p)})',
            'other': '+'.join(s(k) for k in INCK + ['inc_x', 'oinc', 'disp']),
            'pre': f'{s("op")}+{s("other")}',
            'alloc': ft_alloc(U, p),
            'profit': f'{s("pre")}-{s("alloc")}',
            'ly_sales': f'SUMIFS({ly("s_u")},{ly("st")},{uc(U)},{y(ly("ym"))})',
            'ly_comm': f'SUMIFS({ly("c_u")},{ly("st")},{uc(U)},{y(ly("ym"))})',
            'ly_ret': f'SUMIFS({ly("r_u")},{ly("st")},{uc(U)},{y(ly("ym"))})',
            'self_sales': f'{s("pos")}-{s("ly_sales")}',
            'sales_g': f'SUMIFS({sk("sales")},{sk("use")},1,{sk("st")},{uc(U)},{y(sk("ym"))})',
            'disc_g': f'SUMIFS({sk("disc")},{sk("use")},1,{sk("st")},{uc(U)},{y(sk("ym"))})',
            'ret_g': f'SUMIFS({sk("ret")},{sk("use")},1,{sk("st")},{uc(U)},{y(sk("ym"))})',
            'cnt': f'SUMIFS({sk("cnt")},{sk("use")},1,{sk("st")},{uc(U)},{y(sk("ym"))})',
        }
        return F[key]

    for key, label, kind in rows:
        rr = MDc[key]
        helper(ws, rr, 'A', key)
        if kind == 'slot':
            L = int(key[4:]) + (100 if key.startswith('inc') else 0)
            helper(ws, rr, 'C', f'=IFERROR(INDEX({lb("name")},MATCH({L},{lb("line")},0))&"","")')
            helper(ws, rr, 'B', f'=$C{rr}')
        else:
            helper(ws, rr, 'B', label)
        for u in UNITS:
            for p in 'MYP':
                helper(ws, rr, md_col(u, p), '=' + line(key, u, p), MONEY)
        for m in range(1, 13):
            helper(ws, rr, md_col('S', m), f'=IF({m}>选月,0,{line(key, "S", m)})', MONEY)
    ws.column_dimensions['B'].width = 30


# ===================================================================================== 查询底稿
def build_cd(ws, r):
    """running counts (one column per source) of the rows the 供应商对账单 / 工资汇总 list; set up after the selectors exist"""
    ws['A1'] = '查询底稿（隐藏）：供应商对账单要列的进货单、对账扣款、付款，工资汇总要列的工资表行（累计个数）'
    heads(ws, 5, 'A', ['进货累计', '扣款累计', '付款累计', '工资累计'])
    X = r.X
    n_jh, n_dz, n_zj, n_gz = JH1 - R0 + 1, DZ1 - DZ0 + 1, ZJ1 - R0 + 1, GZ1 - R0 + 1
    win = lambda d: f'AND(ISNUMBER({d}),{d}>=对账起,{d}<=对账止)'
    for i in range(max(n_jh, n_dz, n_zj, n_gz)):
        rr = D0 + i
        prev = lambda c_: '0' if i == 0 else f'{c_}{rr - 1}'
        if i < n_jh:
            e = lambda k: f"{X(JH)}${JHc[k]}${R0 + i}"
            helper(ws, rr, 'A', f'={prev("A")}+IF(AND(对账序>0,{e("use")}=1,{e("party_i")}=对账序,{win(e("date"))}),1,0)', INT)
        if i < n_dz:
            e = lambda k: f"{X(DZ)}${DZc[k]}${DZ0 + i}"
            helper(ws, rr, 'B', f'={prev("B")}+IF(AND(对账序>0,{e("party_i")}=对账序,{e("okt")}<>0,{win(e("date"))}),1,0)', INT)
        if i < n_zj:
            e = lambda k: f"{X(ZJ)}${ZJc[k]}${R0 + i}"
            helper(ws, rr, 'C', f'={prev("C")}+IF(AND(对账序>0,{e("ct")}={TC["付款"]},{e("party_i")}=对账序,{e("net")}<>0,{win(e("date"))}),1,0)', INT)
        if i < n_gz:
            e = lambda k: f"{X(GZ)}${GZc[k]}${R0 + i}"
            helper(ws, rr, 'D', f'={prev("D")}+IF(AND({e("ok")}=1,{e("ym")}=本月,OR(选店序=0,{e("st")}=选店序)),1,0)', INT)
    for k, c_, n_ in (('jh', 'A', n_jh), ('dz', 'B', n_dz), ('zj', 'C', n_zj), ('gz', 'D', n_gz)):
        nm(f'cd_{k}', loc(CD, c_, D0, D0 + n_ - 1))
