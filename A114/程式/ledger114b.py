"""Report book, hidden 底稿 (part 2): 往来底稿, 资产底稿, 账户底稿, 类别底稿.
往来底稿: 往来单位一行对一行：货款余额 h（正＝对方欠我们：应收、预付；负＝我们欠对方：应付、预收），开账、年初、月初、月末；其他往来 o（押金、
  备用金、借支）；借款 L（正＝我们欠他）；股东投入、取款；本月本年的收付、电费账单、计提的场地费；新欠的（最近 1、3、6、12 个月、账期内）算账龄。
  h ＝ 期初应收－期初应付＋平台收入（基础资料选的平台单位：订单本每个月的总费用）＋其他售电－资金台帐收付款净额－电费账单
      ＋资产（开账后入账、填了供应商的，记欠他的）－计提的场地租金和分成（这个单位是房东的站点）。
资产底稿: 资产登记一行对一行：开账、年初、月末在不在账，累计折旧（摊销），应付资产款（没填供应商的），本月、本年折旧摊销。
账户底稿: 每个资金账户：开账、年初、月初、月末余额，本月本年收入支出（内部转账两边都算）。
类别底稿: 每个收支类别（费用、收入）：本月、本年、1～12 月的金额（费用明细用）。"""
from rbase114 import *


def guard(flag, body):
    return f'IF({flag}=0,0,{body})'


# ===================================================================== 往来底稿
WKEYS = ['j', 'ok', 'name', 't', 'share', 'days', 'mterm', 'nst', 'h0', 'hs', 'hb', 'he', 'o0', 'os', 'oe', 'l0', 'ls', 'le', 'cs', 'ce',
         'ds', 'de', 'rcvm', 'rcvy', 'billm', 'billy', 'leasem', 'leasey', 'revm', 'revy', 'a1', 'a3', 'a6', 'a12', 'aterm', 'newy',
         'fc', 'cc', 'far', 'arc', 'fap', 'apc', 'fs', 'sc', 'fo', 'oc']
WC = cols_of([(k, k) for k in WKEYS])
CUST = (1, 2)
SUPP = (3, 4, 5, 6, 7)


def build_wlg(ws, r):
    ws['A1'] = ('往来底稿（隐藏）：往来单位一行对一行：货款余额 h（正＝对方欠我们）、其他往来 o、借款 L（正＝我们欠他）、股东投入，本月本年的收付、'
                '电费账单、计提的场地费，账龄（最近几个月新欠的）')
    for k in WKEYS:
        head(ws, 5, WC[k], k, helper=True)
    X = lambda k, row: r.cell(DW, DWc[k], row)
    cust = lambda t: f'OR({t}=1,{t}=2)'
    supp = lambda t: f'AND({t}>=3,{t}<=7)'
    for j in range(1, N_DW + 1):
        rr = D0 + j - 1
        er = R0 + j - 1
        c = lambda k: f'{WC[k]}{rr}'
        ok, t = c('ok'), c('t')

        def h(n):
            return guard(ok, f'N({X("ar0", er)})-N({X("ap0", er)})+IF(AND({j}=报_平台单位序,{n}>=1),INDEX(ydd_cptot,{n}),0)'
                             f'+SUMIFS({r.sd("amt")},{r.sd("p_i")},{j},{upto(r.sd("mi"), n)})'
                             f'-SUMIFS({r.zj("net")},{r.zj("hu")},{j},{upto(r.zj("mi"), n)})'
                             f'-SUMIFS({r.gj("amt")},{r.gj("p_i")},{j},{upto(r.gj("mi"), n)})'
                             f'+SUMIFS({r.zc("hd")},{r.zc("p_i")},{j},{upto(r.zc("bi"), n)})'
                             f'-IF({c("nst")}=0,0,SUMIFS(zdm_lease,zdm_own,{j},{upto("zdm_i", n)}))')

        def o(n):
            return guard(ok, f'N({X("o0", er)})-SUMIFS({r.zj("net")},{r.zj("ou")},{j},{upto(r.zj("mi"), n)})')

        def l(n):
            return guard(ok, f'N({X("l0", er)})+SUMIFS({r.zj("net")},{r.zj("lu")},{j},{upto(r.zj("mi"), n)})')

        def capn(n, eff):
            return guard(ok, f'SUMIFS({r.zj("net")},{r.zj("su")},{j},{r.zj("eff")},{eff},{upto(r.zj("mi"), n)})')

        def new(lo):
            """new debts from month lo to 末序: customers = revenue (platform, other sales); suppliers = bills, assets, site fees"""
            cr = (f'IF({j}=报_平台单位序,SUMIFS(ydd_ptot,{mrange("ydd_m", lo, "末序")}),0)'
                  f'+SUMIFS({r.sd("amt")},{r.sd("p_i")},{j},{mrange(r.sd("mi"), lo, "末序")})')
            sp = (f'SUMIFS({r.gj("amt")},{r.gj("p_i")},{j},{mrange(r.gj("mi"), lo, "末序")})'
                  f'-SUMIFS({r.zc("hd")},{r.zc("p_i")},{j},{r.zc("bi")},">0",{mrange(r.zc("bi"), lo, "末序")})'
                  f'+IF({c("nst")}=0,0,SUMIFS(zdm_lease,zdm_own,{j},{mrange("zdm_i", lo, "末序")}))')
            return guard(ok, f'IF({cust(t)},{cr},IF({supp(t)},{sp},0))')
        mon_ = lambda rng_, key, val: guard(ok, f'SUMIFS({val},{key},{j},{rng_},本月序)')
        yr_ = lambda rng_, key, val: guard(ok, f'SUMIFS({val},{key},{j},{mrange(rng_, "年起序", "末序")})')
        f = {
            'j': j,
            'ok': f'=N({X("ok", er)})',
            'name': f'=IF({ok}=0,"",{X("name", er)}&"")',
            't': f'=IF({ok}=0,0,N({X("type_i", er)}))',
            'share': f'=IF({ok}=0,0,IF(ISNUMBER({X("share", er)}),IF({X("share", er)}>=1,{X("share", er)}/100,{X("share", er)}),0))',
            'days': f'=IF({ok}=0,0,N({X("days_u", er)}))',
            'nst': f'=IF({ok}=0,0,COUNTIF(zdd_own,{j}))',
            'h0': '=' + h('0'), 'hs': '=' + h('初序'), 'hb': '=' + h('月初序'), 'he': '=' + h('末序'),
            'o0': '=' + o('0'), 'os': '=' + o('初序'), 'oe': '=' + o('末序'),
            'l0': '=' + l('0'), 'ls': '=' + l('初序'), 'le': '=' + l('末序'),
            'cs': '=' + capn('初序', CT['股东投入']), 'ce': '=' + capn('末序', CT['股东投入']),
            'ds': '=' + capn('初序', CT['股东取款']), 'de': '=' + capn('末序', CT['股东取款']),
            'rcvm': '=' + mon_(r.zj('mi'), r.zj('hu'), r.zj('net')), 'rcvy': '=' + yr_(r.zj('mi'), r.zj('hu'), r.zj('net')),
            'billm': '=' + mon_(r.gj('mi'), r.gj('p_i'), r.gj('amt')), 'billy': '=' + yr_(r.gj('mi'), r.gj('p_i'), r.gj('amt')),
            'leasem': '=' + guard(ok, f'IF({c("nst")}=0,0,SUMIFS(zdm_lease,zdm_own,{j},zdm_i,本月序))'),
            'leasey': '=' + guard(ok, f'IF({c("nst")}=0,0,SUMIFS(zdm_lease,zdm_own,{j},{mrange("zdm_i", "年起序", "末序")}))'),
            'revm': '=' + guard(ok, f'IF({j}=报_平台单位序,{at_now("ydd_ptot")},0)+SUMIFS({r.sd("amt")},{r.sd("p_i")},{j},{r.sd("mi")},本月序)'),
            'revy': '=' + guard(ok, f'IF({j}=报_平台单位序,{year_sum("ydd_ptot")},0)'
                                    f'+SUMIFS({r.sd("amt")},{r.sd("p_i")},{j},{mrange(r.sd("mi"), "年起序", "末序")})'),
        }
        f['mterm'] = f'=MAX(1,ROUNDUP({c("days")}/30,0))'
        f['a1'] = '=' + new('末序')
        f['a3'] = '=' + new('(末序-2)')
        f['a6'] = '=' + new('(末序-5)')
        f['a12'] = '=' + new('(末序-11)')
        f['aterm'] = '=' + new(f'(末序-{c("mterm")}+1)')
        f['newy'] = '=' + new('年起序')
        f['fc'] = (f'=IF(AND({ok}=1,{cust(t)},OR(ABS({c("he")})>0.005,ABS({c("hs")})>0.005,ABS({c("rcvy")})>0.005,ABS({c("revy")})>0.005)),1,0)')
        f['far'] = f'=IF(AND({ok}=1,{cust(t)},{c("he")}>0.005),1,0)'
        f['fap'] = f'=IF(AND({ok}=1,{supp(t)},{c("he")}<-0.005),1,0)'
        f['fs'] = f'=IF(AND({ok}=1,{t}={DT["股东"]}),1,0)'
        f['fo'] = (f'=IF(AND({ok}=1,OR(ABS({c("oe")})>0.005,ABS({c("le")})>0.005,AND({t}>=8,ABS({c("he")})>0.005))),1,0)')
        for flag, cnt in (('fc', 'cc'), ('far', 'arc'), ('fap', 'apc'), ('fs', 'sc'), ('fo', 'oc')):
            f[cnt] = f'={"0" if j == 1 else WC[cnt] + str(rr - 1)}+{c(flag)}'
        assert set(f) == set(WKEYS), set(WKEYS) ^ set(f)
        for k, v in f.items():
            fmt = (None if k == 'name' else INT if k in ('j', 'ok', 't', 'days', 'mterm', 'nst', 'fc', 'cc', 'far', 'arc', 'fap', 'apc', 'fs',
                                                         'sc', 'fo', 'oc') else '0.0000' if k == 'share' else MONEY)
            helper(ws, rr, WC[k], v, fmt)
    for k in WKEYS:
        nm(f'wlg_{k}', loc(ws.title, WC[k], D0, D0 + N_DW - 1))


# ===================================================================== 资产底稿
ZKEYS = ['i', 'ok', 'grp', 'pl', 'st', 'no', 'name', 'kind', 'cost', 'bi', 's1', 'end', 'mdep', 'adj', 'adjm', 'base', 'di', 'isnew', 'p',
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
            'st': f'=IF({ok}=0,0,MAX(0,N({X("st_i", er)})))',
            'no': f'=IF({ok}=0,"",{X("no", er)}&"")',
            'name': f'=IF({ok}=0,"",{X("name", er)}&"")',
            'kind': f'=IF({ok}=0,"",{X("kind", er)}&"")',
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
                'i', 'ok', 'grp', 'pl', 'st', 'bi', 's1', 'end', 'adjm', 'di', 'isnew', 'p', 'n', 'in0', 'ins', 'ine', 'act', 'kk') else MONEY)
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
            return guard(ok, f'SUMIFS({r.zj(own)},{r.zj("acc_i")},{i},{r.zj("ok")},1,{cond})'
                             f'+SUMIFS({r.zj(other)},{r.zj("peer_i")},{i},{r.zj("eff")},{CT["内部转账"]},{cond})')
        mc = f'{r.zj("mi")},本月序'
        yc = mrange(r.zj('mi'), '年起序', '末序')
        f = {
            'i': i,
            'ok': f'=IF(AND(TRIM({X("name")}&"")<>"",N({X("first")})=1),1,0)',
            'name': f'=IF({ok}=0,"",{X("name")}&"")',
            'type': f'=IF({ok}=0,0,N({X("type_i")}))',
            'open': f'=IF({ok}=0,0,N({X("open")}))',
            'b0': '=' + bal('0'), 'bs': '=' + bal('初序'), 'bb': '=' + bal('月初序'), 'be': '=' + bal('末序'),
            'inm': '=' + flow('inc', 'out', mc), 'outm': '=' + flow('out', 'inc', mc),
            'iny': '=' + flow('inc', 'out', yc), 'outy': '=' + flow('out', 'inc', yc),
        }
        f['tname'] = f'=IF({ok}=0,"",{chooser(ACC_TYPES, "MAX(1," + c("type") + ")")})'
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
            'cm': '=' + guard(ok, f'IF(本月序<1,0,SUMIF({r.zj("ck")},{i}*1000+本月序,{r.zj("amt")}))'),
            'cy': '=' + guard(ok, f'SUMIFS({r.zj("amt")},{r.zj("ck")},">="&({i}*1000+年起序),{r.zj("ck")},"<="&({i}*1000+末序))'),
        }
        f['gname'] = f'=IF({ok}=0,"",{chooser([GS_NAMES[g] for g in range(1, 11)], "MAX(1," + c("gs") + ")")})'
        for k in range(1, 13):
            f[f'm{k}'] = '=' + guard(ok, f'IF(AND({ym(k)}>=1,{ym(k)}<={N_MON}),SUMIF({r.zj("ck")},{i}*1000+{ym(k)},{r.zj("amt")}),0)')
        f['act'] = f'=IF(AND({ok}=1,OR(ABS({c("cy")})>0.005,{",".join("ABS(" + c(f"m{k}") + ")>0.005" for k in range(1, 13))})),1,0)'
        f['kk'] = f'={"0" if i == 1 else LC_["kk"] + str(rr - 1)}+{c("act")}'
        assert set(f) == set(LKEYS), set(LKEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, rr, LC_[k], v, None if k in ('name', 'gname') else INT if k in ('i', 'ok', 'ct', 'gs', 'act', 'kk') else MONEY)
    for k in LKEYS:
        nm(f'lbd_{k}', loc(ws.title, LC_[k], D0, D0 + N_CAT - 1))
