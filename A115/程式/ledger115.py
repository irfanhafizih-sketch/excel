"""Report book, hidden 底稿 sheets (part 1).
月度底稿: 开账起 N_MON 个月一行：售电（电量、订单总额、电费、服务费，含税）、平台统计、购电（电量、各项电费，含税）、折旧摊销（大类×计入、
  固定资产按类别）、资金台帐和手工凭证的利润表项目、度电成本分组、资产处置损益、计提的借款利息，再算利润表每一行和净利润累计；
  凭证用的：损益科目每月的净额（结转损益）、股东取款分红、本年利润和利润分配的年末结转。折旧、摊销、利息只算到最后记录那个月。
往来底稿: 往来单位一行对一行：货款余额 h（记账科目是应收、预付、应付、预收、应付职工薪酬那一组）、其他往来 o（其他应收、其他应付那一组），
  开账、年初、月初、月末；借款（贷款登记按贷款单位加起来）、实收资本、股东取款；本月本年的收付、消费、电量，最新的平台余额，账龄。
资产底稿: 资产登记一行对一行：开账、年初、月末在不在账、累计折旧（摊销）、本月本年折旧、应付资产款（没填供应商的）。
账户底稿: 每个资金账户：开账、年初、月初、月末余额，本月本年收入支出（内部转账两边都算）。
类别底稿: 每个收支类别（费用、收入）：本月、本年、1～12 月的金额（资金台帐＋手工凭证，费用明细用）。"""
from rbase115 import *

G = lambda m: f'{m}>最后月序号'


def guard(flag, body):
    return f'IF({flag}=0,0,{body})'


# ===================================================================== 月度底稿
PL_LO, PL_HI = SYS['rev'] * 1000, SYS['itax'] * 1000 + 999          # 损益科目的科目键范围
YKEYS = (['m', 'md', 'cm', 'ksd', 'kpt', 'kpp', 'kpf', 'kpv', 'kout', 'kbuy', 'kbx', 'kbp', 'kbf', 'kbv', 'order', 'disc', 're', 'rs', 'wfee',
          'pfe', 'pfs', 'pcp', 'pdo', 'ppaid', 'bill', 'ce', 'cb', 'agent', 'lossf', 'trans', 'te', 'tdk', 'sys', 'fund', 'other', 'pf', 'basic']
         + [f'd{g}{k}' for g in (1, 2, 3) for k in (1, 2, 3)] + [f'dk{k}' for k in ZC_FA] + [f'z{g}' for g in range(1, 13)]
         + [f'g{g}' for g in range(1, N_CG + 1)]
         + ['gain', 'intx', 'dep', 'amo', 'ppd', 'rm', 'ro', 'rev', 'cd', 'co', 'cogs', 'gp', 'et', 'es', 'ea', 'ef', 'op', 'o1', 'o2', 'o3', 'o5',
            'pbt', 'it', 'np', 'cnp', 'fix', 'zexp', 'plnet', 'plchk', 'dist', 'ytdpl', 'ytddist', 'b3103', 'l3101', 'l3102', 'd3103', 'c3103',
            'cdep', 'camo', 'cppd'] + [f'cdk{k}' for k in ZC_FA] + ['c3101', 'c3102', 'pld', 'plc', 'yt', 'yd'])
YC = cols_of([(k, k) for k in YKEYS])


def build_ydd(ws, r, blocks):
    ws['A1'] = (f'月度底稿（隐藏）：开账起 {N_MON} 个月一行：售电、平台统计、购电、折旧摊销、资金台帐和手工凭证的利润表项目、度电成本分组、计提利息，'
                f'利润表每一行，结转损益和年末结转用的数')
    for k in YKEYS:
        head(ws, 5, YC[k], k, helper=True)
    r1 = D0 + N_MON - 1
    for m in range(1, N_MON + 1):
        rr = D0 + m - 1
        Y = lambda k: f'{YC[k]}{rr}'
        prev = lambda k: f'+{YC[k]}{rr - 1}' if m > 1 else ''
        g = G(m)
        f = {'m': m, 'md': f'=DATE(YEAR(开账日期),MONTH(开账日期)+{m - 1},1)', 'cm': f'=MONTH({Y("md")})'}
        f['ksd'] = f'=SUMIFS({r.sd("kwh")},{r.sd("mi")},{m},{r.sd("src")},5)'           # 录入本售电登记（平台以外）的电量
        for k, src in (('kpt', 'kwh'), ('kpp', 'kp'), ('kpf', 'kf'), ('kpv', 'kv'), ('pfe', 'fee_e'), ('pfs', 'fee_s'), ('pcp', 'coupon'),
                       ('pdo', 'dother'), ('ppaid', 'paid')):
            f[k] = f'=SUMIFS({r.pt(src)},{r.pt("mi")},{m},{r.pt("ok")},1)'
        f['kout'] = f'={Y("kpt")}+{Y("ksd")}'                                              # 平台全部完成的订单＋售电登记
        for k, src in (('kbuy', 'kwh'), ('bill', 'total'), ('ce', 'v1'), ('cb', 'v2'),
                       ('agent', 'agent'), ('lossf', 'loss'), ('trans', 'trans'), ('te', 'te'), ('tdk', 'tdk'), ('sys', 'sys'), ('fund', 'fund'),
                       ('other', 'other'),
                       ('pf', 'pf'), ('basic', 'basic')):
            f[k] = f'=SUMIF({r.gj("mi")},{m},{r.gj(src)})'
        # 分时购电量：有比例的账单照比例；没填比例的按这个月平台售电量的比例估（尖并进峰、深谷并进谷）
        f['kbx'] = f'=SUMIFS({r.gj("kwh")},{r.gj("mi")},{m},{r.gj("hasr")},0)'
        est = lambda part: f'IF({Y("kpt")}>0,{Y("kbx")}*({part})/{Y("kpt")},0)'
        f['kbp'] = f'=SUMIF({r.gj("mi")},{m},{r.gj("kp")})+' + est(f'{Y("kpt")}-{Y("kpf")}-{Y("kpv")}')
        f['kbf'] = f'=SUMIF({r.gj("mi")},{m},{r.gj("kf")})+' + est(Y('kpf'))
        f['kbv'] = f'=SUMIF({r.gj("mi")},{m},{r.gj("kv")})+' + est(Y('kpv'))
        f['wfee'] = f'=SUMIF({r.sd("mi")},{m},{r.sd("wfee")})'
        for k, src in (('order', 'order'), ('disc', 'disc'), ('re', 'ae'), ('rs', 'as_')):
            f[k] = f'=SUMIF({r.sd("mi")},{m},{r.sd(src)})'
        for gr in (1, 2, 3):
            for k in (1, 2, 3):
                f[f'd{gr}{k}'] = (f'=IF({g},0,SUMIFS({r.zc("mdep")},{r.zc("grp")},{gr},{r.zc("pl_i")},{k},{r.zc("s1")},"<="&{m},'
                                  f'{r.zc("end")},">="&{m})+SUMIFS({r.zc("adj")},{r.zc("grp")},{gr},{r.zc("pl_i")},{k},{r.zc("adjm")},{m}))')
        for k in ZC_FA:
            f[f'dk{k}'] = (f'=IF({g},0,SUMIFS({r.zc("mdep")},{r.zc("grp")},1,{r.zc("kind_i")},{k},{r.zc("s1")},"<="&{m},'
                           f'{r.zc("end")},">="&{m})+SUMIFS({r.zc("adj")},{r.zc("grp")},1,{r.zc("kind_i")},{k},{r.zc("adjm")},{m}))')
        for gs in range(1, 13):
            zjp = f'SUMIF({r.zj("k")},{gs * 1000 + m},{r.zj("amt")})+' if gs <= 10 else ''
            f[f'z{gs}'] = f'={zjp}SUMIF({r.sg("k")},{gs * 1000 + m},{r.sg("amt")})'
        for gr in range(1, N_CG + 1):
            f[f'g{gr}'] = f'=SUMIF({r.zj("gk")},{gr * 1000 + m},{r.zj("amt")})+SUMIF({r.sg("cgk")},{gr * 1000 + m},{r.sg("amt")})'
        f['gain'] = f'=SUMIF({r.zc("gk")},{m},{r.zc("gain")})'
        f['intx'] = f"=SUM('{DKD}'!{DKC['a' + str(m)]}{D0}:{DKC['a' + str(m)]}{D0 + N_LN - 1})"
        f['dep'] = f'={Y("d11")}+{Y("d12")}+{Y("d13")}'
        f['amo'] = f'={Y("d21")}+{Y("d22")}+{Y("d23")}'
        f['ppd'] = f'={Y("d31")}+{Y("d32")}+{Y("d33")}'
        f['rm'] = f'={Y("z11")}'
        f['ro'] = f'={Y("z8")}'
        f['rev'] = f'={Y("re")}+{Y("rs")}+{Y("rm")}+{Y("ro")}'
        f['cd'] = f'={Y("d11")}+{Y("d21")}+{Y("d31")}'
        f['co'] = f'={Y("z1")}'
        f['cogs'] = f'={Y("ce")}+{Y("cb")}+{Y("cd")}+{Y("co")}'
        f['gp'] = f'={Y("rev")}-{Y("cogs")}'
        f['et'] = f'={Y("z2")}'
        f['es'] = f'={Y("z3")}+{Y("d13")}+{Y("d23")}+{Y("d33")}'
        f['ea'] = f'={Y("z4")}+{Y("d12")}+{Y("d22")}+{Y("d32")}'
        f['ef'] = f'={Y("z5")}+{Y("intx")}+{Y("wfee")}'
        f['op'] = f'={Y("gp")}-{Y("et")}-{Y("es")}-{Y("ea")}-{Y("ef")}'
        f['o1'] = f'={Y("z9")}'
        f['o2'] = f'={Y("z10")}'
        f['o3'] = f'={Y("gain")}+{Y("z12")}'
        f['o5'] = f'={Y("z6")}'
        f['pbt'] = f'={Y("op")}+{Y("o1")}+{Y("o2")}+{Y("o3")}-{Y("o5")}'
        f['it'] = f'={Y("z7")}'
        f['np'] = f'={Y("pbt")}-{Y("it")}'
        f['cnp'] = f'={Y("np")}{prev("cnp")}'
        f['fix'] = f'={Y("cd")}+{Y("co")}+{Y("et")}+{Y("es")}+{Y("ea")}+{Y("ef")}'
        f['zexp'] = '=' + '+'.join(f'SUMIF({r.zj("k")},{gs * 1000 + m},{r.zj("amt")})' for gs in range(1, 6))
        # 凭证：损益科目这个月的净额（借正）＝结转损益转进本年利润的数；应该等于 －净利润
        f['plnet'] = (f'=ROUND({lsum(blocks, PL_LO, PL_HI, m)}+{Y("dep")}+{Y("amo")}+{Y("ppd")}+{Y("intx")},2)')
        f['plchk'] = f'=ROUND({Y("plnet")}+{Y("np")},2)'
        f['dist'] = f'=ROUND({lsum(blocks, SYS["div"] * 1000, SYS["div"] * 1000 + 999, m)},2)'
        first_of_year = f'OR({m}=1,{Y("cm")}=1)'
        f['ytdpl'] = f'=IF({first_of_year},0,{YC["ytdpl"]}{rr - 1 if m > 1 else rr})+{Y("plnet")}' if m > 1 else f'={Y("plnet")}'
        f['ytddist'] = f'=IF({first_of_year},0,{YC["ytddist"]}{rr - 1 if m > 1 else rr})+{Y("dist")}' if m > 1 else f'={Y("dist")}'
        dec = f'{Y("cm")}=12'
        f['b3103'] = f'=IF({dec},0,{Y("ytdpl")})'
        f['l3101'] = f'=IF({dec},{Y("ytdpl")}+{Y("ytddist")},0)'
        f['l3102'] = f'=IF({dec},-{Y("ytddist")},0)'
        f['d3103'] = f'=MAX(0,{Y("plnet")})+IF({dec},MAX(0,-{Y("ytdpl")}),0)'
        f['c3103'] = f'=MAX(0,-{Y("plnet")})+IF({dec},MAX(0,{Y("ytdpl")}),0)'
        f['cdep'] = f'={Y("dep")}{prev("cdep")}'
        f['camo'] = f'={Y("amo")}{prev("camo")}'
        f['cppd'] = f'={Y("ppd")}{prev("cppd")}'
        for k in ZC_FA:
            f[f'cdk{k}'] = f'={Y("dk" + str(k))}{prev("cdk" + str(k))}'
        # 结转损益凭证有没有：损益科目这个月的借方、贷方合计（含折旧摊销、计提利息）
        f['pld'] = f'=ROUND({lsum(blocks, PL_LO, PL_HI, m, ">0")}+{Y("dep")}+{Y("amo")}+{Y("ppd")}+{Y("intx")},2)'
        f['plc'] = f'=ROUND(-({lsum(blocks, PL_LO, PL_HI, m, "<0")}),2)'
        # 年末结转的两笔：本年利润转未分配利润（yt＝本年利润借方余额）、股东取款分红转未分配利润（yd＝310402 借方余额）
        f['yt'] = f'=IF({dec},{Y("ytdpl")},0)'
        f['yd'] = f'=IF({dec},{Y("ytddist")},0)'
        f['c3101'] = f'={Y("l3101")}{prev("c3101")}'
        f['c3102'] = f'={Y("l3102")}{prev("c3102")}'
        assert set(f) == set(YKEYS), set(YKEYS) ^ set(f)
        for k, v in f.items():
            fmt = INT if k in ('m', 'cm') else DATE if k == 'md' else KWH if k.startswith('k') else MONEY
            helper(ws, rr, YC[k], v, fmt)
    for k in YKEYS:
        nm(f'ydd_{k}', loc(ws.title, YC[k], D0, r1))


# ===================================================================== 贷款底稿
DKEYS = (['i', 'ok', 'no', 'p', 'km', 'how', 'rate', 's', 'p0', 'i0', 'b0', 'bs', 'bb', 'be', 'cs', 'cb', 'ce', 'am', 'ay', 'ps', 'pb', 'pe',
          'pm', 'py', 'gm', 'gy', 'rm_', 'ry', 'is_', 'ib', 'ie', 'act', 'kk']
         + [f'f{m}' for m in range(1, N_MON + 1)] + [f'b{m}' for m in range(1, N_MON + 1)] + [f'a{m}' for m in range(1, N_MON + 1)])
DKC = cols_of([(k, k) for k in DKEYS])


def build_dkd(ws, r):
    ws['A1'] = (f'贷款底稿（隐藏）：贷款登记一行对一行：每个月借进来还出去的本金 f、月末本金 b、计提的利息 a（按月计提的：月末本金×年利率÷12，'
                f'从借款那个月算到最后记录那个月）；开账、年初、月初、月末的本金、累计计提、累计付息、应付利息')
    for k in DKEYS:
        head(ws, 5, DKC[k], k, helper=True)
    X = lambda k, row: r.cell(LN, LNc[k], row)
    for i in range(1, N_LN + 1):
        rr = D0 + i - 1
        er = R0 + i - 1
        c = lambda k: f'{DKC[k]}{rr}'
        ok = c('ok')
        f = {
            'i': i,
            'ok': f'=N({X("ok", er)})',
            'no': f'=IF({ok}=0,"",{X("no", er)}&"")',
            'p': f'=IF({ok}=0,0,N({X("p_i", er)}))',
            'km': f'=IF({ok}=0,0,N({X("km_i", er)}))',
            'how': f'=IF({ok}=0,0,N({X("how_i", er)}))',
            'rate': f'=IF({ok}=0,0,N({X("rate_u", er)}))',
            's': f'=IF({ok}=0,{FAR},N({X("s", er)}))',
            'p0': f'=IF({ok}=0,0,N({X("p0", er)}))',
            'i0': f'=IF({ok}=0,0,N({X("i0", er)}))',
        }
        for m in range(1, N_MON + 1):
            f[f'f{m}'] = '=' + guard(ok, f'SUMIF({r.zj("lk2")},{i * 1000 + m},{r.zj("net")})')
            f[f'b{m}'] = f'={c("p0") if m == 1 else c("b" + str(m - 1))}+{c("f" + str(m))}'
            f[f'a{m}'] = (f'=IF(AND({ok}=1,{c("how")}=1,{m}>={c("s")},{m}<=最后月序号),ROUND({c("b" + str(m))}*{c("rate")}/12,2),0)')
        brow = f'{DKC["b1"]}{rr}:{DKC["b" + str(N_MON)]}{rr}'
        arow = f'{DKC["a1"]}{rr}:{DKC["a" + str(N_MON)]}{rr}'
        hdr = f'${DKC["a1"]}$4:${DKC["a" + str(N_MON)]}$4'
        bal = lambda n: f'IF({n}<1,{c("p0")},INDEX({brow},{n}))'
        cacc = lambda n: f'IF({n}<1,0,SUMIFS({arow},{hdr},"<="&{n}))'
        paid = lambda n: guard(ok, f'-SUMIFS({r.zj("net")},{r.zj("lk3")},">="&{i * 1000 + 1},{r.zj("lk3")},"<="&{i * 1000}+{n})')
        f.update({'b0': f'={c("p0")}', 'bs': '=' + bal('初序'), 'bb': '=' + bal('月初序'), 'be': '=' + bal('末序'),
                  'cs': '=' + cacc('初序'), 'cb': '=' + cacc('月初序'), 'ce': '=' + cacc('末序'),
                  'ps': '=' + paid('初序'), 'pb': '=' + paid('月初序'), 'pe': '=' + paid('末序')})
        f['am'] = f'={c("ce")}-{c("cb")}'
        f['ay'] = f'={c("ce")}-{c("cs")}'
        f['pm'] = f'={c("pe")}-{c("pb")}'
        f['py'] = f'={c("pe")}-{c("ps")}'
        mflow = lambda sign: guard(ok, f'SUMIFS({r.zj("net")},{r.zj("lk2")},{i * 1000}+本月序,{r.zj("net")},"{sign}0")')
        yflow = lambda sign: guard(ok, f'SUMIFS({r.zj("net")},{r.zj("lk2")},">="&{i * 1000}+年起序,{r.zj("lk2")},"<="&{i * 1000}+末序,'
                                       f'{r.zj("net")},"{sign}0")')
        f['gm'] = '=' + mflow('>')
        f['gy'] = '=' + yflow('>')
        f['rm_'] = '=-' + mflow('<')
        f['ry'] = '=-' + yflow('<')
        intp = lambda pt, cc: f'{c("i0")}+{c(cc)}-IF({c("how")}=1,{c(pt)},0)'
        f['is_'] = '=' + intp('ps', 'cs')
        f['ib'] = '=' + intp('pb', 'cb')
        f['ie'] = '=' + intp('pe', 'ce')
        f['act'] = (f'=IF(AND({ok}=1,OR(ABS({c("be")})>0.005,ABS({c("bs")})>0.005,ABS({c("ie")})>0.005,ABS({c("gy")})>0.005,'
                    f'ABS({c("ry")})>0.005,ABS({c("ay")})>0.005,ABS({c("py")})>0.005)),1,0)')
        f['kk'] = f'={"0" if i == 1 else DKC["kk"] + str(rr - 1)}+{c("act")}'
        assert set(f) == set(DKEYS), set(DKEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, rr, DKC[k], v, None if k == 'no' else INT if k in ('i', 'ok', 'p', 'km', 'how', 's', 'act', 'kk') else
                   '0.0000' if k == 'rate' else MONEY)
    for m in range(1, N_MON + 1):
        helper(ws, 4, DKC[f'a{m}'], m, INT)
    for k in DKEYS:
        nm(f'dkd_{k}', loc(ws.title, DKC[k], D0, D0 + N_LN - 1))
    nm('dkd_ablk', f"'{ws.title}'!${DKC['a1']}${D0}:${DKC['a' + str(N_MON)]}${D0 + N_LN - 1}")   # 贷款 × 月：计提的利息
    nm('dkd_bblk', f"'{ws.title}'!${DKC['b1']}${D0}:${DKC['b' + str(N_MON)]}${D0 + N_LN - 1}")   # 贷款 × 月：月末本金


# ===================================================================== 往来底稿
WKEYS = ['j', 'ok', 'name', 't', 'kmi', 'kg', 'share', 'days', 'h0', 'hs', 'hb', 'he', 'o0', 'os', 'oe', 'l0', 'ls', 'le', 'cs', 'ce', 'ds', 'de',
         'rcvm', 'rcvy', 'conm', 'cony', 'kwm', 'kwy', 'revm', 'revy', 'billm', 'billy', 'pk', 'pbal', 'a30', 'a90', 'a180', 'a365', 'aterm',
         'fc', 'cc', 'far', 'arc', 'fap', 'apc', 'fs', 'sc', 'fo', 'oc']
WC = cols_of([(k, k) for k in WKEYS])
# 往来键的来源：(金额, 往来键, 月序)
PSRC = [('zj', 'vB', 'pk', 'mB'), ('sd', 'v1', 'wk', 'm1'), ('gj', 'v3', 'wk', 'm3'), ('zc', 'vB', 'wk', 'mB'), ('sg', 'val', 'pk', 'm')]


def build_wlg(ws, r):
    ws['A1'] = ('往来底稿（隐藏）：往来单位一行对一行：货款余额 h（应收、预付、应付、预收、应付职工薪酬那一组科目，正＝对方欠我们）、其他往来 o（其他应收、'
                '其他应付那一组）、借款 L（贷款登记，正＝我们欠他）、实收资本、股东取款，本月本年的收付、消费，账龄')
    for k in WKEYS:
        head(ws, 5, WC[k], k, helper=True)
    X = lambda k, row: r.cell(DW, DWc[k], row)
    S = {'zj': r.zj, 'sd': r.sd, 'gj': r.gj, 'zc': r.zc, 'sg': r.sg}
    cust = lambda t: f'AND({t}>=1,{t}<=3)'
    supp = lambda t: f'AND({t}>=4,{t}<=7)'
    for j in range(1, N_DW + 1):
        rr = D0 + j - 1
        er = R0 + j - 1
        c = lambda k: f'{WC[k]}{rr}'
        ok, t = c('ok'), c('t')

        def grp_bal(g, n):
            key = g * 1000 + j
            parts = [f'SUMIFS(qcd_v,qcd_pk,{key})'] + [f'SUMIFS({S[s](v)},{S[s](pk)},{key},{upto(S[s](m), n)})' for s, v, pk, m in PSRC]
            return guard(ok, '+'.join(parts))

        def kmsum(key, n):
            return (f'SUMIFS(qcd_v,qcd_k,{key})+SUMIFS({r.zj("vB")},{r.zj("kB")},{key},{upto(r.zj("mB"), n)})'
                    f'+SUMIFS({r.sg("val")},{r.sg("lk")},{key},{upto(r.sg("m"), n)})')

        def capn(n):
            return guard(ok, f'-({kmsum(SYS["cap"] * 1000 + j, n)})')

        def divn(n):
            return guard(ok, f'-({kmsum(SYS["div"] * 1000 + j, n)})')

        def inc(d):
            sdp = (f'SUMIFS({r.sd("order")},{r.sd("p_i")},{j},{r.sd("mi")},">0",{r.sd("du")},">"&(月末-{d}),{r.sd("du")},"<="&月末)')
            sup = (f'SUMIFS({r.gj("total")},{r.gj("p_i")},{j},{r.gj("mi")},">0",{r.gj("du")},">"&(月末-{d}),{r.gj("du")},"<="&月末)'
                   f'-SUMIFS({r.zc("hd")},{r.zc("p_i")},{j},{r.zc("bi")},">0",{r.zc("bdu")},">"&(月末-{d}),{r.zc("bdu")},"<="&月末)')
            return guard(ok, f'IF({cust(t)},{sdp},IF({supp(t)},{sup},0))')
        mon_ = lambda rng_, key, val: guard(ok, f'SUMIFS({val},{key},{j},{rng_},本月序)')
        yr_ = lambda rng_, key, val: guard(ok, f'SUMIFS({val},{key},{j},{mrange(rng_, "年起序", "末序")})')
        rcv_m = guard(ok, f'SUMIFS({r.zj("net")},{r.zj("pk")},{1000 + j},{r.zj("mi")},本月序)')
        rcv_y = guard(ok, f'SUMIFS({r.zj("net")},{r.zj("pk")},{1000 + j},{mrange(r.zj("mi"), "年起序", "末序")})')
        f = {
            'j': j,
            'ok': f'=N({X("ok", er)})',
            'name': f'=IF({ok}=0,"",{X("name", er)}&"")',
            't': f'=IF({ok}=0,0,N({X("type_i", er)}))',
            'kmi': f'=IF({ok}=0,0,N({X("km_i", er)}))',
            'kg': f'=IF({ok}=0,0,N({X("kgrp", er)}))',
            'share': f'=IF({ok}=0,0,IF(ISNUMBER({X("share", er)}),IF({X("share", er)}>=1,{X("share", er)}/100,{X("share", er)}),0))',
            'days': f'=IF({ok}=0,0,N({X("days_u", er)}))',
            'h0': '=' + grp_bal(1, '0'), 'hs': '=' + grp_bal(1, '初序'), 'hb': '=' + grp_bal(1, '月初序'), 'he': '=' + grp_bal(1, '末序'),
            'o0': '=' + grp_bal(2, '0'), 'os': '=' + grp_bal(2, '初序'), 'oe': '=' + grp_bal(2, '末序'),
            'l0': '=' + guard(ok, f'SUMIF(dkd_p,{j},dkd_b0)'), 'ls': '=' + guard(ok, f'SUMIF(dkd_p,{j},dkd_bs)'),
            'le': '=' + guard(ok, f'SUMIF(dkd_p,{j},dkd_be)'),
            'cs': '=' + capn('初序'), 'ce': '=' + capn('末序'),
            'ds': '=' + divn('初序'), 'de': '=' + divn('末序'),
            'rcvm': '=' + rcv_m, 'rcvy': '=' + rcv_y,
            'conm': '=' + mon_(r.sd('mi'), r.sd('p_i'), r.sd('order')), 'cony': '=' + yr_(r.sd('mi'), r.sd('p_i'), r.sd('order')),
            'kwm': '=' + mon_(r.sd('mi'), r.sd('p_i'), r.sd('kwh')), 'kwy': '=' + yr_(r.sd('mi'), r.sd('p_i'), r.sd('kwh')),
            'revm': '=' + mon_(r.sd('mi'), r.sd('p_i'), r.sd('rv')), 'revy': '=' + yr_(r.sd('mi'), r.sd('p_i'), r.sd('rv')),
            'billm': '=' + mon_(r.gj('mi'), r.gj('p_i'), r.gj('total')), 'billy': '=' + yr_(r.gj('mi'), r.gj('p_i'), r.gj('total')),
            'pk': '=' + guard(ok, f'_xlfn.MAXIFS({r.sd("bk")},{r.sd("p_i")},{j},{r.sd("mi")},">0",{r.sd("mi")},"<="&末序)'),
            'a30': '=' + inc(30), 'a90': '=' + inc(90), 'a180': '=' + inc(180), 'a365': '=' + inc(365), 'aterm': '=' + inc(c('days')),
        }
        f['pbal'] = f'=IF({c("pk")}<=0,"",INDEX({r.sd("bnow")},MATCH({c("pk")},{r.sd("sk")},0)))'
        f['fc'] = (f'=IF(AND({ok}=1,{cust(t)},OR(ABS({c("he")})>0.005,ABS({c("hs")})>0.005,ABS({c("rcvy")})>0.005,ABS({c("cony")})>0.005,'
                   f'ABS({c("kwy")})>0.0001)),1,0)')
        f['far'] = f'=IF(AND({ok}=1,{cust(t)},{c("he")}>0.005),1,0)'
        f['fap'] = f'=IF(AND({ok}=1,{supp(t)},{c("he")}<-0.005),1,0)'
        f['fs'] = f'=IF(AND({ok}=1,{t}={DT["股东"]}),1,0)'
        f['fo'] = (f'=IF(AND({ok}=1,OR(ABS({c("oe")})>0.005,ABS({c("le")})>0.005,AND({t}>=8,ABS({c("he")})>0.005))),1,0)')
        for flag, cnt in (('fc', 'cc'), ('far', 'arc'), ('fap', 'apc'), ('fs', 'sc'), ('fo', 'oc')):
            f[cnt] = f'={"0" if j == 1 else WC[cnt] + str(rr - 1)}+{c(flag)}'
        assert set(f) == set(WKEYS), set(WKEYS) ^ set(f)
        for k, v in f.items():
            fmt = None if k == 'name' else INT if k in ('j', 'ok', 't', 'kmi', 'kg', 'days', 'pk', 'fc', 'cc', 'far', 'arc', 'fap', 'apc', 'fs', 'sc', 'fo',
                                                         'oc') else '0.0000' if k == 'share' else KWH if k in ('kwm', 'kwy') else MONEY
            helper(ws, rr, WC[k], v, fmt)
    for k in WKEYS:
        nm(f'wlg_{k}', loc(ws.title, WC[k], D0, D0 + N_DW - 1))


# ===================================================================== 资产底稿
ZKEYS = ['i', 'ok', 'grp', 'pl', 'no', 'name', 'kind', 'ki', 'cost', 'bi', 's1', 'end', 'mdep', 'adj', 'adjm', 'base', 'di', 'isnew', 'p',
         'dprice', 'gain', 'n', 'in0', 'ins', 'ine', 'cas', 'cab', 'cae', 'acc0', 'accs', 'acce', 'depm', 'depy', 'eq0', 'eqs', 'eqe',
         'gm', 'gy', 'state', 'act', 'kk']
ZK_ = cols_of([(k, k) for k in ZKEYS])


def build_zcd(ws, r):
    ws['A1'] = '资产底稿（隐藏）：资产登记一行对一行：开账、年初、月末在不在账，累计折旧（摊销），应付资产款（没填供应商的），本月、本年折旧摊销'
    for k in ZKEYS:
        head(ws, 5, ZK_[k], k, helper=True)
    X = lambda k, row: r.cell(ZC, ZCc[k], row)
    for i in range(1, N_ZC + 1):
        rr = D0 + i - 1
        er = R0 + i - 1
        c = lambda k: f'{ZK_[k]}{rr}'
        ok = c('ok')

        def ca(M):              # 开账以后提到第 M 个月的折旧（M 不超过最后记录那个月）
            n_ = f'MIN({M},最后月序号)'
            return (f'IF({ok}=0,0,{c("mdep")}*MAX(0,MIN({c("end")},{n_})-{c("s1")}+1)'
                    f'+IF(AND({c("adjm")}>0,{c("adjm")}<={n_}),{c("adj")},0))')

        def inb(M):
            return f'IF(AND({ok}=1,{c("bi")}<={M},{c("di")}>{M}),1,0)'

        def eq(M):
            return (f'IF({ok}=0,0,IF(AND({c("isnew")}=1,{c("p")}=0,{c("bi")}<={M}),{c("cost")},0)'
                    f'-IF(AND({c("di")}>=1,{c("di")}<={M}),{c("dprice")},0)'
                    f'+SUMIFS({r.zj("net")},{r.zj("as_i")},{i},{r.zj("eff")},{CT["购置资产"]},{upto(r.zj("mi"), M)}))')
        f = {
            'i': i,
            'ok': f'=N({X("ok", er)})',
            'grp': f'=IF({ok}=0,0,N({X("grp", er)}))',
            'pl': f'=IF({ok}=0,0,N({X("pl_i", er)}))',
            'no': f'=IF({ok}=0,"",{X("no", er)}&"")',
            'name': f'=IF({ok}=0,"",{X("name", er)}&"")',
            'kind': f'=IF({ok}=0,"",{X("kind", er)}&"")',
            'ki': f'=IF({ok}=0,0,N({X("kind_i", er)}))',
            'cost': f'=IF({ok}=0,0,N({X("cost", er)}))',
            'bi': f'=IF({ok}=0,0,N({X("bi", er)}))',
            's1': f'=IF({ok}=0,{FAR},N({X("s1", er)}))',
            'end': f'=IF({ok}=0,0,N({X("end", er)}))',
            'mdep': f'=IF({ok}=0,0,N({X("mdep", er)}))',
            'adj': f'=IF({ok}=0,0,N({X("adj", er)}))',
            'adjm': f'=IF({ok}=0,0,N({X("adjm", er)}))',
            'base': f'=IF({ok}=0,0,N({X("base", er)}))',
            'di': f'=IF({ok}=0,{FAR},N({X("di", er)}))',
            'isnew': f'=IF({ok}=0,0,N({X("isnew", er)}))',
            'p': f'=IF({ok}=0,0,N({X("p_i", er)}))',
            'dprice': f'=IF({ok}=0,0,N({X("dprice", er)}))',
            'gain': f'=IF({ok}=0,0,N({X("gain", er)}))',
            'n': f'=IF({ok}=0,0,N({X("n", er)}))',
            'in0': '=' + inb('0'), 'ins': '=' + inb('初序'), 'ine': '=' + inb('末序'),
            'cas': '=' + ca('初序'), 'cab': '=' + ca('月初序'), 'cae': '=' + ca('末序'),
        }
        f['acc0'] = f'={c("base")}'
        f['accs'] = f'={c("base")}+{c("cas")}'
        f['acce'] = f'={c("base")}+{c("cae")}'
        f['depm'] = f'={c("cae")}-{c("cab")}'
        f['depy'] = f'={c("cae")}-{c("cas")}'
        f['eq0'] = '=' + eq('0')
        f['eqs'] = '=' + eq('初序')
        f['eqe'] = '=' + eq('末序')
        f['gm'] = f'=IF(AND({ok}=1,{c("di")}=本月序),{c("gain")},0)'
        f['gy'] = f'=IF(AND({ok}=1,{c("di")}>=年起序,{c("di")}<=末序),{c("gain")},0)'
        f['state'] = (f'=IF({ok}=0,"",IF({c("di")}<=末序,"已处置",IF({c("bi")}>末序,"还没入账",'
                      f'IF(AND({c("end")}>0,{c("end")}<=末序),IF({c("grp")}=1,"已提足","已摊完"),"在用"))))')
        f['act'] = (f'=IF(AND({ok}=1,OR({c("ine")}=1,{c("ins")}=1,ABS({c("depy")})>0.005,ABS({c("gy")})>0.005)),1,0)')
        f['kk'] = f'={"0" if i == 1 else ZK_["kk"] + str(rr - 1)}+{c("act")}'
        assert set(f) == set(ZKEYS), set(ZKEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, rr, ZK_[k], v, None if k in ('no', 'name', 'kind', 'state') else INT if k in (
                'i', 'ok', 'grp', 'pl', 'ki', 'bi', 's1', 'end', 'adjm', 'di', 'isnew', 'p', 'n', 'in0', 'ins', 'ine', 'act', 'kk') else MONEY)
    for k in ZKEYS:
        nm(f'zcd_{k}', loc(ws.title, ZK_[k], D0, D0 + N_ZC - 1))


# ===================================================================== 账户底稿
AKEYS = ['i', 'ok', 'name', 'type', 'tname', 'open', 'b0', 'bs', 'bb', 'be', 'inm', 'outm', 'iny', 'outy', 'act', 'kk']
AC_ = cols_of([(k, k) for k in AKEYS])


def build_zhd(ws, r):
    ws['A1'] = '账户底稿（隐藏）：每个资金账户：开账、年初、月初、月末余额，本月本年收入支出（内部转账两边都算）'
    for k in AKEYS:
        head(ws, 5, AC_[k], k, helper=True)
    for i in range(1, N_ACC + 1):
        rr = D0 + i - 1
        c = lambda k: f'{AC_[k]}{rr}'
        ok = c('ok')
        X = lambda k: f'INDEX({r.acc(k)},{i})'

        def bal(M):
            return guard(ok, f'N({X("open")})+SUMIFS({r.zj("net")},{r.zj("acc_i")},{i},{upto(r.zj("mi"), M)})'
                             f'-SUMIFS({r.zj("net")},{r.zj("peer_i")},{i},{r.zj("eff")},{CT["内部转账"]},{upto(r.zj("mi"), M)})')

        def flow(own, other, cond):
            return guard(ok, f'SUMIFS({r.zj(own)},{r.zj("acc_i")},{i},{cond})'
                             f'+SUMIFS({r.zj(other)},{r.zj("peer_i")},{i},{r.zj("eff")},{CT["内部转账"]},{cond})')
        mc = f'{r.zj("mi")},本月序'
        yc = mrange(r.zj('mi'), '年起序', '末序')
        f = {
            'i': i,
            'ok': f'=IF(AND(TRIM({X("name")}&"")<>"",N({X("first")})=1),1,0)',
            'name': f'=IF({ok}=0,"",{X("name")}&"")',
            'type': f'=IF({ok}=0,0,N({X("type_i")}))',
            'tname': f'=IF({ok}=0,"",{chooser(ACC_TYPES, f"MAX(1,{c(chr(116) + chr(121) + chr(112) + chr(101))})")})',
            'open': f'=IF({ok}=0,0,N({X("open")}))',
            'b0': '=' + bal('0'), 'bs': '=' + bal('初序'), 'bb': '=' + bal('月初序'), 'be': '=' + bal('末序'),
            'inm': '=' + flow('inc', 'out', mc), 'outm': '=' + flow('out', 'inc', mc),
            'iny': '=' + flow('inc', 'out', yc), 'outy': '=' + flow('out', 'inc', yc),
        }
        f['act'] = f'=IF(AND({ok}=1,OR(ABS({c("be")})>0.005,ABS({c("bs")})>0.005,ABS({c("iny")})>0.005,ABS({c("outy")})>0.005)),1,0)'
        f['kk'] = f'={"0" if i == 1 else AC_["kk"] + str(rr - 1)}+{c("act")}'
        assert set(f) == set(AKEYS), set(AKEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, rr, AC_[k], v, None if k in ('name', 'tname') else INT if k in ('i', 'ok', 'type', 'act', 'kk') else MONEY)
    for k in AKEYS:
        nm(f'zhd_{k}', loc(ws.title, AC_[k], D0, D0 + N_ACC - 1))


# ===================================================================== 类别底稿
LKEYS = ['i', 'ok', 'name', 'ct', 'gs', 'gname', 'cm', 'cy'] + [f'm{k}' for k in range(1, 13)] + ['act', 'kk']
LC_ = cols_of([(k, k) for k in LKEYS])


def build_lbd(ws, r):
    ws['A1'] = ('类别底稿（隐藏）：每个收支类别（费用、收入、借款利息）：本月、本年、1～12 月的利润表金额（资金台帐＋手工凭证；费用正数＝花了钱，'
                '收入正数＝收到；利息收入是负的财务费用）')
    for k in LKEYS:
        head(ws, 5, LC_[k], k, helper=True)
    for i in range(1, N_CAT + 1):
        rr = D0 + i - 1
        c = lambda k: f'{LC_[k]}{rr}'
        ok = c('ok')
        X = lambda k: f'INDEX({r.cat(k)},{i})'

        def one(key_expr):
            return (f'SUMIF({r.zj("ck")},{key_expr},{r.zj("amt")})+SUMIF({r.sg("ck")},{key_expr},{r.sg("amt")})'
                    f'+SUMIF({r.sd("ck")},{key_expr},{r.sd("amt")})')

        def rng_(lo, hi):
            return (f'SUMIFS({r.zj("amt")},{r.zj("ck")},">="&({lo}),{r.zj("ck")},"<="&({hi}))'
                    f'+SUMIFS({r.sg("amt")},{r.sg("ck")},">="&({lo}),{r.sg("ck")},"<="&({hi}))'
                    f'+SUMIFS({r.sd("amt")},{r.sd("ck")},">="&({lo}),{r.sd("ck")},"<="&({hi}))')
        f = {
            'i': i,
            'ok': f'=IF(N({X("lf")})>0,1,0)',
            'name': f'=IF({ok}=0,"",{X("name")}&"")',
            'ct': f'=IF({ok}=0,0,N({X("type_i")}))',
            'gs': f'=IF({ok}=0,0,N({X("lf")}))',
            'gname': f'=IF({ok}=0,"",{chooser([GS_NAMES[g] for g in range(1, 11)], f"MAX(1,{c(chr(103) + chr(115))})")})',
            'cm': '=' + guard(ok, f'IF(本月序<1,0,{one(f"{i}*1000+本月序")})'),
            'cy': '=' + guard(ok, rng_(f'{i}*1000+年起序', f'{i}*1000+末序')),
        }
        for k in range(1, 13):
            f[f'm{k}'] = '=' + guard(ok, f'IF(AND({ym(k)}>=1,{ym(k)}<={N_MON}),{one(f"{i}*1000+{ym(k)}")},0)')
        f['act'] = f'=IF(AND({ok}=1,OR(ABS({c("cy")})>0.005,{",".join("ABS(" + c(f"m{k}") + ")>0.005" for k in range(1, 13))})),1,0)'
        f['kk'] = f'={"0" if i == 1 else LC_["kk"] + str(rr - 1)}+{c("act")}'
        assert set(f) == set(LKEYS), set(LKEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, rr, LC_[k], v, None if k in ('name', 'gname') else INT if k in ('i', 'ok', 'ct', 'gs', 'act', 'kk') else MONEY)
    for k in LKEYS:
        nm(f'lbd_{k}', loc(ws.title, LC_[k], D0, D0 + N_CAT - 1))
