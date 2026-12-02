"""Report book, hidden 底稿 sheets.
月度底稿: 开账起 N_MON 个月一行：售电（电量、订单总额、不含税收入、销项税）、平台统计（分时电量、金额）、购电（电量、各项电费、不含税成本、进项税）、
  折旧摊销（大类×计入）、资金台帐的利润表项目、度电成本分组、资产处置损益，再算利润表每一行和净利润累计。折旧、摊销只算到最后记录那个月。
往来底稿: 往来单位一行对一行：货款余额 h（开账、年初、月初、月末）、其他往来 o、借款 L、股东投入，本月本年的收付、消费、电量，最新的平台余额，账龄。
资产底稿: 资产登记一行对一行：开账、年初、月末在不在账、累计折旧（摊销）、本月本年折旧、应付资产款（没填供应商的）、可抵扣进项税。
账户底稿: 每个资金账户：开账、年初、月初、月末余额，本月本年收入支出（内部转账两边都算）。
类别底稿: 每个收支类别（费用、收入）：本月、本年、1～12 月的金额（费用明细用）。"""
from rbase96 import *

G = lambda m: f'{m}>最后月序号'


def guard(flag, body):
    return f'IF({flag}=0,0,{body})'


# ===================================================================== 月度底稿
YKEYS = (['m', 'md', 'ksd', 'kpt', 'kpp', 'kpf', 'kpv', 'kout', 'kbuy', 'kbp', 'kbf', 'kbv', 'order', 'disc', 're', 'rs', 'vo',
          'pfe', 'pfs', 'pcp', 'pdo', 'ppaid', 'bill', 'ce', 'cb', 'vi', 'agent', 'lossf', 'trans', 'sys', 'fund', 'other', 'pf', 'basic']
         + [f'd{g}{k}' for g in (1, 2, 3) for k in (1, 2, 3)] + [f'z{g}' for g in range(1, 11)] + [f'g{g}' for g in range(1, N_CG + 1)]
         + ['gain', 'dep', 'amo', 'ppd', 'ro', 'rev', 'cd', 'co', 'cogs', 'gp', 'et', 'es', 'ea', 'ef', 'op', 'o1', 'o2', 'o3', 'o5', 'pbt',
            'it', 'np', 'cnp', 'cvat', 'fix', 'zexp'])
YC = cols_of([(k, k) for k in YKEYS])


def build_ydd(ws, r):
    ws['A1'] = (f'月度底稿（隐藏）：开账起 {N_MON} 个月一行：售电、平台统计、购电、折旧摊销、资金台帐的利润表项目、度电成本分组，利润表每一行')
    for k in YKEYS:
        head(ws, 5, YC[k], k, helper=True)
    r1 = D0 + N_MON - 1
    for m in range(1, N_MON + 1):
        rr = D0 + m - 1
        Y = lambda k: f'{YC[k]}{rr}'
        g = G(m)
        f = {'m': m, 'md': f'=DATE(YEAR(开账日期),MONTH(开账日期)+{m - 1},1)'}
        f['ksd'] = f'=SUMIF({r.sd("mi")},{m},{r.sd("kwh")})'
        for k, src in (('kpt', 'kwh'), ('kpp', 'kp'), ('kpf', 'kf'), ('kpv', 'kv'), ('pfe', 'fee_e'), ('pfs', 'fee_s'), ('pcp', 'coupon'),
                       ('pdo', 'dother'), ('ppaid', 'paid')):
            f[k] = f'=SUMIFS({r.pt(src)},{r.pt("mi")},{m},{r.pt("ok")},1)'
        f['kout'] = f'=IF({Y("kpt")}>0,{Y("kpt")},{Y("ksd")})'
        for k, src in (('kbuy', 'kwh'), ('kbp', 'kp'), ('kbf', 'kf'), ('kbv', 'kv'), ('bill', 'total'), ('ce', 'ce'), ('cb', 'cb'),
                       ('vi', 'vat'), ('agent', 'agent'), ('lossf', 'loss'), ('trans', 'trans'), ('sys', 'sys'), ('fund', 'fund'),
                       ('other', 'other'), ('pf', 'pf'), ('basic', 'basic')):
            f[k] = f'=SUMIF({r.gj("mi")},{m},{r.gj(src)})'
        for k, src in (('order', 'order'), ('disc', 'disc'), ('re', 're'), ('rs', 'rs'), ('vo', 'vat')):
            f[k] = f'=SUMIF({r.sd("mi")},{m},{r.sd(src)})'
        for gr in (1, 2, 3):
            for k in (1, 2, 3):
                f[f'd{gr}{k}'] = (f'=IF({g},0,SUMIFS({r.zc("mdep")},{r.zc("grp")},{gr},{r.zc("pl_i")},{k},{r.zc("s1")},"<="&{m},'
                                  f'{r.zc("end")},">="&{m})+SUMIFS({r.zc("adj")},{r.zc("grp")},{gr},{r.zc("pl_i")},{k},{r.zc("adjm")},{m}))')
        for gs in range(1, 11):
            f[f'z{gs}'] = f'=SUMIF({r.zj("k")},{gs * 1000 + m},{r.zj("amt")})'
        for gr in range(1, N_CG + 1):
            f[f'g{gr}'] = f'=SUMIF({r.zj("gk")},{gr * 1000 + m},{r.zj("amt")})'
        f['gain'] = f'=SUMIF({r.zc("gk")},{m},{r.zc("gain")})'
        f['dep'] = f'={Y("d11")}+{Y("d12")}+{Y("d13")}'
        f['amo'] = f'={Y("d21")}+{Y("d22")}+{Y("d23")}'
        f['ppd'] = f'={Y("d31")}+{Y("d32")}+{Y("d33")}'
        f['ro'] = f'={Y("z8")}'
        f['rev'] = f'={Y("re")}+{Y("rs")}+{Y("ro")}'
        f['cd'] = f'={Y("d11")}+{Y("d21")}+{Y("d31")}'
        f['co'] = f'={Y("z1")}'
        f['cogs'] = f'={Y("ce")}+{Y("cb")}+{Y("cd")}+{Y("co")}'
        f['gp'] = f'={Y("rev")}-{Y("cogs")}'
        f['et'] = f'={Y("z2")}'
        f['es'] = f'={Y("z3")}+{Y("d13")}+{Y("d23")}+{Y("d33")}'
        f['ea'] = f'={Y("z4")}+{Y("d12")}+{Y("d22")}+{Y("d32")}'
        f['ef'] = f'={Y("z5")}'
        f['op'] = f'={Y("gp")}-{Y("et")}-{Y("es")}-{Y("ea")}-{Y("ef")}'
        f['o1'] = f'={Y("z9")}'
        f['o2'] = f'={Y("z10")}'
        f['o3'] = f'={Y("gain")}'
        f['o5'] = f'={Y("z6")}'
        f['pbt'] = f'={Y("op")}+{Y("o1")}+{Y("o2")}+{Y("o3")}-{Y("o5")}'
        f['it'] = f'={Y("z7")}'
        f['np'] = f'={Y("pbt")}-{Y("it")}'
        f['cnp'] = f'={Y("np")}' + (f'+{YC["cnp"]}{rr - 1}' if m > 1 else '')
        f['cvat'] = f'={Y("vo")}-{Y("vi")}' + (f'+{YC["cvat"]}{rr - 1}' if m > 1 else '')
        f['fix'] = f'={Y("cd")}+{Y("co")}+{Y("et")}+{Y("es")}+{Y("ea")}+{Y("ef")}'
        f['zexp'] = f'={Y("z1")}+{Y("z2")}+{Y("z3")}+{Y("z4")}+{Y("z5")}'
        assert set(f) == set(YKEYS), set(YKEYS) ^ set(f)
        for k, v in f.items():
            fmt = INT if k == 'm' else DATE if k == 'md' else KWH if k.startswith('k') else MONEY
            helper(ws, rr, YC[k], v, fmt)
    for k in YKEYS:
        nm(f'ydd_{k}', loc(ws.title, YC[k], D0, r1))


# ===================================================================== 往来底稿
WKEYS = ['j', 'ok', 'name', 't', 'share', 'days', 'h0', 'hs', 'hb', 'he', 'o0', 'os', 'oe', 'l0', 'ls', 'le', 'cs', 'ce', 'ds', 'de',
         'rcvm', 'rcvy', 'conm', 'cony', 'kwm', 'kwy', 'revm', 'revy', 'billm', 'billy', 'pk', 'pbal', 'a30', 'a90', 'a180', 'a365', 'aterm',
         'fc', 'cc', 'far', 'arc', 'fap', 'apc', 'fs', 'sc', 'fo', 'oc']
WC = cols_of([(k, k) for k in WKEYS])


def build_wlg(ws, r):
    ws['A1'] = '往来底稿（隐藏）：往来单位一行对一行：货款余额 h（正＝对方欠我们）、其他往来 o、借款 L（正＝我们欠他）、股东投入，本月本年的收付、消费，账龄'
    for k in WKEYS:
        head(ws, 5, WC[k], k, helper=True)
    X = lambda k, row: r.cell(DW, DWc[k], row)
    cust = lambda t: f'AND({t}>=1,{t}<=3)'
    supp = lambda t: f'AND({t}>=4,{t}<=7)'
    for j in range(1, N_DW + 1):
        rr = D0 + j - 1
        er = R0 + j - 1
        c = lambda k: f'{WC[k]}{rr}'
        ok, t = c('ok'), c('t')

        def h(n):
            return guard(ok, f'N({X("ar0", er)})-N({X("ap0", er)})+SUMIFS({r.sd("order")},{r.sd("p_i")},{j},{upto(r.sd("mi"), n)})'
                             f'-SUMIFS({r.zj("net")},{r.zj("hu")},{j},{upto(r.zj("mi"), n)})'
                             f'-SUMIFS({r.gj("total")},{r.gj("p_i")},{j},{upto(r.gj("mi"), n)})'
                             f'+SUMIFS({r.zc("hd")},{r.zc("p_i")},{j},{upto(r.zc("bi"), n)})')

        def o(n):
            return guard(ok, f'N({X("o0", er)})-SUMIFS({r.zj("net")},{r.zj("ou")},{j},{upto(r.zj("mi"), n)})')

        def l(n):
            return guard(ok, f'N({X("l0", er)})+SUMIFS({r.zj("net")},{r.zj("lu")},{j},{upto(r.zj("mi"), n)})')

        def capn(n, eff):
            return guard(ok, f'SUMIFS({r.zj("net")},{r.zj("su")},{j},{r.zj("eff")},{eff},{upto(r.zj("mi"), n)})')

        def inc(d):
            sdp = (f'SUMIFS({r.sd("order")},{r.sd("p_i")},{j},{r.sd("mi")},">0",{r.sd("du")},">"&(月末-{d}),{r.sd("du")},"<="&月末)')
            sup = (f'SUMIFS({r.gj("total")},{r.gj("p_i")},{j},{r.gj("mi")},">0",{r.gj("du")},">"&(月末-{d}),{r.gj("du")},"<="&月末)'
                   f'-SUMIFS({r.zc("hd")},{r.zc("p_i")},{j},{r.zc("bi")},">0",{r.zc("bdu")},">"&(月末-{d}),{r.zc("bdu")},"<="&月末)')
            return guard(ok, f'IF({cust(t)},{sdp},IF({supp(t)},{sup},0))')
        mon_ = lambda rng_, key, val: guard(ok, f'SUMIFS({val},{key},{j},{rng_},本月序)')
        yr_ = lambda rng_, key, val: guard(ok, f'SUMIFS({val},{key},{j},{mrange(rng_, "年起序", "末序")})')
        f = {
            'j': j,
            'ok': f'=N({X("ok", er)})',
            'name': f'=IF({ok}=0,"",{X("name", er)}&"")',
            't': f'=IF({ok}=0,0,N({X("type_i", er)}))',
            'share': f'=IF({ok}=0,0,IF(ISNUMBER({X("share", er)}),IF({X("share", er)}>=1,{X("share", er)}/100,{X("share", er)}),0))',
            'days': f'=IF({ok}=0,0,N({X("days_u", er)}))',
            'h0': '=' + h('0'), 'hs': '=' + h('初序'), 'hb': '=' + h('月初序'), 'he': '=' + h('末序'),
            'o0': '=' + o('0'), 'os': '=' + o('初序'), 'oe': '=' + o('末序'),
            'l0': '=' + l('0'), 'ls': '=' + l('初序'), 'le': '=' + l('末序'),
            'cs': '=' + capn('初序', CT['股东投入']), 'ce': '=' + capn('末序', CT['股东投入']),
            'ds': '=' + capn('初序', CT['股东取款']), 'de': '=' + capn('末序', CT['股东取款']),
            'rcvm': '=' + mon_(r.zj('mi'), r.zj('hu'), r.zj('net')), 'rcvy': '=' + yr_(r.zj('mi'), r.zj('hu'), r.zj('net')),
            'conm': '=' + mon_(r.sd('mi'), r.sd('p_i'), r.sd('order')), 'cony': '=' + yr_(r.sd('mi'), r.sd('p_i'), r.sd('order')),
            'kwm': '=' + mon_(r.sd('mi'), r.sd('p_i'), r.sd('kwh')), 'kwy': '=' + yr_(r.sd('mi'), r.sd('p_i'), r.sd('kwh')),
            'revm': '=' + guard(ok, f'SUMIFS({r.sd("re")},{r.sd("p_i")},{j},{r.sd("mi")},本月序)+SUMIFS({r.sd("rs")},{r.sd("p_i")},{j},{r.sd("mi")},本月序)'),
            'revy': '=' + guard(ok, f'SUMIFS({r.sd("re")},{r.sd("p_i")},{j},{mrange(r.sd("mi"), "年起序", "末序")})'
                                    f'+SUMIFS({r.sd("rs")},{r.sd("p_i")},{j},{mrange(r.sd("mi"), "年起序", "末序")})'),
            'billm': '=' + mon_(r.gj('mi'), r.gj('p_i'), r.gj('total')), 'billy': '=' + yr_(r.gj('mi'), r.gj('p_i'), r.gj('total')),
            'pk': '=' + guard(ok, f'_xlfn.MAXIFS({r.sd("sk")},{r.sd("p_i")},{j},{r.sd("mi")},">0",{r.sd("mi")},"<="&末序,{r.sd("bnow")},"<>")'),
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
            fmt = None if k == 'name' else INT if k in ('j', 'ok', 't', 'days', 'pk', 'fc', 'cc', 'far', 'arc', 'fap', 'apc', 'fs', 'sc', 'fo',
                                                         'oc') else '0.0000' if k == 'share' else KWH if k in ('kwm', 'kwy') else MONEY
            helper(ws, rr, WC[k], v, fmt)
    for k in WKEYS:
        nm(f'wlg_{k}', loc(ws.title, WC[k], D0, D0 + N_DW - 1))


# ===================================================================== 资产底稿
ZKEYS = ['i', 'ok', 'grp', 'pl', 'no', 'name', 'kind', 'cost', 'tax', 'bi', 's1', 'end', 'mdep', 'adj', 'adjm', 'base', 'di', 'isnew', 'p',
         'dprice', 'gain', 'n', 'in0', 'ins', 'ine', 'cas', 'cab', 'cae', 'acc0', 'accs', 'acce', 'depm', 'depy', 'eq0', 'eqs', 'eqe', 'tx0',
         'txs', 'txe', 'gm', 'gy', 'state', 'act', 'kk']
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
            return (f'IF({ok}=0,0,IF(AND({c("isnew")}=1,{c("p")}=0,{c("bi")}<={M}),{c("cost")}+{c("tax")},0)'
                    f'-IF(AND({c("di")}>=1,{c("di")}<={M}),{c("dprice")},0)'
                    f'+SUMIFS({r.zj("net")},{r.zj("as_i")},{i},{r.zj("eff")},{CT["购置资产"]},{upto(r.zj("mi"), M)}))')

        def tx(M):
            return f'IF(AND({ok}=1,{c("isnew")}=1,{c("bi")}<={M}),{c("tax")},0)'
        f = {
            'i': i,
            'ok': f'=N({X("ok", er)})',
            'grp': f'=IF({ok}=0,0,N({X("grp", er)}))',
            'pl': f'=IF({ok}=0,0,N({X("pl_i", er)}))',
            'no': f'=IF({ok}=0,"",{X("no", er)}&"")',
            'name': f'=IF({ok}=0,"",{X("name", er)}&"")',
            'kind': f'=IF({ok}=0,"",{X("kind", er)}&"")',
            'cost': f'=IF({ok}=0,0,N({X("cost", er)}))',
            'tax': f'=IF({ok}=0,0,N({X("tax", er)}))',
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
        f['tx0'] = '=' + tx('0')
        f['txs'] = '=' + tx('初序')
        f['txe'] = '=' + tx('末序')
        f['gm'] = f'=IF(AND({ok}=1,{c("di")}=本月序),{c("gain")},0)'
        f['gy'] = f'=IF(AND({ok}=1,{c("di")}>=年起序,{c("di")}<=末序),{c("gain")},0)'
        f['state'] = (f'=IF({ok}=0,"",IF({c("di")}<=末序,"已处置",IF({c("bi")}>末序,"还没入账",'
                      f'IF(AND({c("end")}>0,{c("end")}<=末序),IF({c("grp")}=1,"已提足","已摊完"),"在用"))))')
        f['act'] = (f'=IF(AND({ok}=1,OR({c("ine")}=1,{c("ins")}=1,ABS({c("depy")})>0.005,ABS({c("gy")})>0.005)),1,0)')
        f['kk'] = f'={"0" if i == 1 else ZK_["kk"] + str(rr - 1)}+{c("act")}'
        assert set(f) == set(ZKEYS), set(ZKEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, rr, ZK_[k], v, None if k in ('no', 'name', 'kind', 'state') else INT if k in (
                'i', 'ok', 'grp', 'pl', 'bi', 's1', 'end', 'adjm', 'di', 'isnew', 'p', 'n', 'in0', 'ins', 'ine', 'act', 'kk') else MONEY)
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
    ws['A1'] = '类别底稿（隐藏）：每个收支类别（费用、收入）：本月、本年、1～12 月的利润表金额（费用正数＝花了钱，收入正数＝收到；利息收入是负的财务费用）'
    for k in LKEYS:
        head(ws, 5, LC_[k], k, helper=True)
    for i in range(1, N_CAT + 1):
        rr = D0 + i - 1
        c = lambda k: f'{LC_[k]}{rr}'
        ok = c('ok')
        X = lambda k: f'INDEX({r.cat(k)},{i})'
        f = {
            'i': i,
            'ok': f'=IF(N({X("lf")})>0,1,0)',
            'name': f'=IF({ok}=0,"",{X("name")}&"")',
            'ct': f'=IF({ok}=0,0,N({X("type_i")}))',
            'gs': f'=IF({ok}=0,0,N({X("lf")}))',
            'gname': f'=IF({ok}=0,"",{chooser([GS_NAMES[g] for g in range(1, 11)], f"MAX(1,{c(chr(103) + chr(115))})")})',
            'cm': '=' + guard(ok, f'IF(本月序<1,0,SUMIF({r.zj("ck")},{i}*1000+本月序,{r.zj("amt")}))'),
            'cy': '=' + guard(ok, f'SUMIFS({r.zj("amt")},{r.zj("ck")},">="&({i}*1000+年起序),{r.zj("ck")},"<="&({i}*1000+末序))'),
        }
        for k in range(1, 13):
            f[f'm{k}'] = '=' + guard(ok, f'IF(AND({ym(k)}>=1,{ym(k)}<={N_MON}),SUMIF({r.zj("ck")},{i}*1000+{ym(k)},{r.zj("amt")}),0)')
        f['act'] = f'=IF(AND({ok}=1,OR(ABS({c("cy")})>0.005,{" ,".join("ABS(" + c(f"m{k}") + ")>0.005" for k in range(1, 13))})),1,0)'
        f['kk'] = f'={"0" if i == 1 else LC_["kk"] + str(rr - 1)}+{c("act")}'
        assert set(f) == set(LKEYS), set(LKEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, rr, LC_[k], v, None if k in ('name', 'gname') else INT if k in ('i', 'ok', 'ct', 'gs', 'act', 'kk') else MONEY)
    for k in LKEYS:
        nm(f'lbd_{k}', loc(ws.title, LC_[k], D0, D0 + N_CAT - 1))
