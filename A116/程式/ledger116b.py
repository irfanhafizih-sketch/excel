"""Report book, hidden part 2: 往来底稿 (每个往来单位: the balance of each 版块 at 月末 and at 年初, other 往来, loans, invoices, ageing,
the card balance, list flags), 员工底稿 (each employee's unpaid advances, reimbursement status, other 往来, pay), 账户底稿, 类别底稿, 对账底稿
(the rows of the selected unit's statement and of the selected employee's advances, in date order)."""
from rbase116 import *

SRC_H = ('qcm', 'lpm', 'skm', 'cgm', 'zjm', 'tzm')          # every source of 往来余额 h
SRC_E = (('qcm', 'ek'), ('cgm', 'ek2'), ('zjm', 'ek'))        # every source of 员工垫付 E


def hsum(lo, t, srcs=SRC_H):
    """往来余额 h of the key range [lo, lo + t] (one unit, one 版块, months 0..t) over the sources"""
    return '+'.join(f'SUMIFS({p}_hv,{p}_hk,">="&({lo}),{p}_hk,"<="&({lo})+{t})' for p in srcs)


def esum(lo, t):
    return '+'.join(f'SUMIFS({p}_ev,{p}_{k},">="&({lo}),{p}_{k},"<="&({lo})+{t})' for p, k in SRC_E)


# ===================================================================== 往来底稿
WC = {}


def build_wld(ws, r):
    keys = ['j', 'name', 'ok', 'type', 'seg', 'days',
            'h1E', 'h2E', 'h1B', 'h2B', 'oE', 'oB', 'lE', 'lB',
            'iv1', 'iv2', 'xi0', 'xi1', 'xi2', 'ai1', 'ai2', 'ji0', 'ji1', 'ji2', 'xia1', 'xia2',
            'hpos', 's30', 's60', 's90', 'sdays', 'a30', 'a60', 'a90', 'a90p', 'over',
            'ych', 'yrc', 'ypu', 'ypy', 'kbE', 'kfE', 'krE', 'kxE',
            'fc', 'cc', 'fs', 'cs', 'fo', 'co', 'fi', 'ci', 'fk', 'ckk']
    WC.clear()
    WC.update({k: CL(1 + i) for i, k in enumerate(keys)})
    C = WC
    ws['A1'] = '往来底稿：每个往来单位一行（两个版块的余额、其他往来、借款、发票、账龄、超市卡余额；别改）'
    ws['A1'].font = F_NOTE
    for k, col_ in C.items():
        helper(ws, 5, col_, k)
        nm(f'wl_{k}', loc(WLD, col_, D0, D0 + N_DW - 1))
    for i in range(N_DW):
        j = i + 1
        x = D0 + i
        c = lambda k: f'{C[k]}{x}'
        ok = c('ok')
        g = lambda f: f'=IF({ok}=0,0,{f})'
        lo = lambda s: f'{j * 10 + s}000'
        cust = f'OR({c("type")}={DT["客户"]},{c("type")}={DT["客户兼供应商"]})'
        supp = f'OR({c("type")}={DT["供应商"]},{c("type")}={DT["客户兼供应商"]})'
        rng_ = lambda p, k, s, t: f'{p}_{k},">="&{lo(s)},{p}_{k},"<="&{lo(s)}+{t}'
        f = {
            'j': j,
            'name': f'=INDEX(lb_dw,{j})&""',
            'ok': f'=INDEX(lb_dwok,{j})',
            'type': f'=INDEX(lb_dwt,{j})',
            'seg': f'=INDEX(lb_dws,{j})',
            'days': f'=INDEX(lb_days,{j})',
            'h1E': g(hsum(lo(1), '末序')), 'h2E': g(hsum(lo(2), '末序')),
            'h1B': g(hsum(lo(1), '初序')), 'h2B': g(hsum(lo(2), '初序')),
            'oE': g(f'SUMIFS(zjm_ov,zjm_ok2,">="&{j}000,zjm_ok2,"<="&{j}000+末序)+SUMIFS(qcm_ov,qcm_ok2,{j}000)'),
            'oB': g(f'SUMIFS(zjm_ov,zjm_ok2,">="&{j}000,zjm_ok2,"<="&{j}000+初序)+SUMIFS(qcm_ov,qcm_ok2,{j}000)'),
            'lE': g(f'SUMIFS(qcm_amtu,qcm_it,{QI["借款"]},qcm_p_i,{j})+SUMIFS(zjm_lv,zjm_p_i,{j},zjm_mi,"<="&末序)'),
            'lB': g(f'SUMIFS(qcm_amtu,qcm_it,{QI["借款"]},qcm_p_i,{j})+SUMIFS(zjm_lv,zjm_p_i,{j},zjm_mi,"<="&初序)'),
            'iv1': g(f'SUMIFS(lpm_iv,{rng_("lpm", "ik", 1, "末序")})'),
            'iv2': g(f'SUMIFS(skm_invu,{rng_("skm", "ik", 2, "末序")})'),
            'xi0': g(f'SUMIFS(xxm_total,{rng_("xxm", "ik", 0, "末序")})'),
            'xi1': g(f'SUMIFS(xxm_total,{rng_("xxm", "ik", 1, "末序")})'),
            'xi2': g(f'SUMIFS(xxm_total,{rng_("xxm", "ik", 2, "末序")})'),
            'ai1': g(f'SUMIFS(cgm_invu,{rng_("cgm", "ak", 1, "末序")})'),
            'ai2': g(f'SUMIFS(cgm_invu,{rng_("cgm", "ak", 2, "末序")})'),
            'ji0': g(f'SUMIFS(jxm_total,{rng_("jxm", "ik", 0, "末序")})'),
            'ji1': g(f'SUMIFS(jxm_total,{rng_("jxm", "ik", 1, "末序")})'),
            'ji2': g(f'SUMIFS(jxm_total,{rng_("jxm", "ik", 2, "末序")})'),
            'xia1': g(f'SUMIFS(xxm_total,xxm_ik,">="&{lo(1)},xxm_ik,"<"&{lo(1)}+1000)'),
            'xia2': g(f'SUMIFS(xxm_total,xxm_ik,">="&{lo(2)},xxm_ik,"<"&{lo(2)}+1000)'),
            'hpos': f'=IF(AND({ok}=1,{cust}),MAX(0,{c("h1E")}+{c("h2E")}),0)',
        }
        charges = lambda d: (f'SUMIFS(lpm_hv,lpm_hu,{j},lpm_dd,">"&(月末-{d}),lpm_dd,"<="&月末,lpm_rmo,"<="&末序)'
                             f'+SUMIFS(skm_hv,skm_hu,{j},skm_du,">"&(月末-{d}),skm_du,"<="&月末,skm_mi,"<="&末序)')
        hp = c('hpos')
        f.update({
            's30': f'=IF({hp}=0,0,{charges(30)})', 's60': f'=IF({hp}=0,0,{charges(60)})', 's90': f'=IF({hp}=0,0,{charges(90)})',
            'sdays': f'=IF({hp}=0,0,{charges(c("days"))})',
            'a30': f'=MIN({hp},{c("s30")})', 'a60': f'=MIN({hp},{c("s60")})-MIN({hp},{c("s30")})',
            'a90': f'=MIN({hp},{c("s90")})-MIN({hp},{c("s60")})', 'a90p': f'={hp}-MIN({hp},{c("s90")})',
            'over': f'=MAX(0,{hp}-{c("sdays")})',
            'ych': g(f'SUMIFS(lpm_hv,lpm_hu,{j},lpm_rmo,">="&年起序,lpm_rmo,"<="&末序)+SUMIFS(skm_hv,skm_hu,{j},skm_mi,">="&年起序,skm_mi,"<="&末序)'),
            'yrc': g(f'-SUMIFS(zjm_hv,zjm_hu,{j},zjm_eff,{CT["收款"]},zjm_mi,">="&年起序,zjm_mi,"<="&末序)'),
            'ypu': g(f'-SUMIFS(cgm_hv,cgm_hu,{j},cgm_mi,">="&年起序,cgm_mi,"<="&末序)'),
            'ypy': g(f'SUMIFS(zjm_hv,zjm_hu,{j},zjm_eff,{CT["付款"]},zjm_mi,">="&年起序,zjm_mi,"<="&末序)'),
            'kfE': g(f'SUMIFS(skm_fu,skm_rk,{j},skm_mi,"<="&末序)'),
            'krE': g(f'SUMIFS(skm_preu,skm_rk,{j})+SUMIFS(dhm_amtu,dhm_cu,{j},dhm_mi,"<="&末序)'),
            'kxE': g(f'SUMIFS(tzm_amtu,tzm_p_i,{j},tzm_t_i,{TT["超市卡过期转收入"]},tzm_mi,"<="&末序)'),
            'kbE': f'={c("kfE")}-{c("krE")}-{c("kxE")}',
        })
        anyh = f'OR(ABS({c("h1E")})+ABS({c("h2E")})+ABS({c("h1B")})+ABS({c("h2B")})>0.005)'
        f.update({
            'fc': f'=IF(AND({ok}=1,{cust},OR({anyh},{c("ych")}<>0,{c("yrc")}<>0)),1,0)',
            'fs': f'=IF(AND({ok}=1,{supp},OR({anyh},{c("ypu")}<>0,{c("ypy")}<>0)),1,0)',
            'fo': (f'=IF(AND({ok}=1,OR(AND({c("type")}={DT["其他"]},{anyh}),ABS({c("oE")})+ABS({c("oB")})>0.005,'
                   f'ABS({c("lE")})+ABS({c("lB")})>0.005)),1,0)'),
            'fi': (f'=IF(AND({ok}=1,ABS({c("iv1")})+ABS({c("iv2")})+ABS({c("xi0")})+ABS({c("xi1")})+ABS({c("xi2")})+ABS({c("ai1")})'
                   f'+ABS({c("ai2")})+ABS({c("ji0")})+ABS({c("ji1")})+ABS({c("ji2")})>0.005),1,0)'),
            'fk': f'=IF(AND({ok}=1,{c("kfE")}>0.005),1,0)',
        })
        for fl, cn in (('fc', 'cc'), ('fs', 'cs'), ('fo', 'co'), ('fi', 'ci'), ('fk', 'ckk')):
            f[cn] = f'={c(fl)}' if i == 0 else f'={C[cn]}{x - 1}+{c(fl)}'
        for k, v in f.items():
            ws[f'{C[k]}{x}'] = v
            ws[f'{C[k]}{x}'].number_format = '0.00'


# ===================================================================== 员工底稿
EC = {}


def build_ygd(ws, r):
    pay = ['gross', 'ssme', 'hfme', 'tax', 'netu', 'ssco', 'hfco', 'costu']
    keys = (['j', 'name', 'ok', 'seg', 'E1E', 'E2E', 'E1B', 'E2B', 'oE', 'oB', 'adv', 'reimb', 'unre', 'late', 'nun', 'first', 'fb', 'cb']
            + [f'm_{k}' for k in pay] + [f'y_{k}' for k in pay] + ['fg', 'cg'])
    EC.clear()
    EC.update({k: CL(1 + i) for i, k in enumerate(keys)})
    C = EC
    ws['A1'] = '员工底稿：每个员工一行（垫付没报销的、报销情况、借支、工资；别改）'
    ws['A1'].font = F_NOTE
    for k, col_ in C.items():
        helper(ws, 5, col_, k)
        nm(f'yg_{k}', loc(YGD, col_, D0, D0 + N_YG - 1))
    for i in range(N_YG):
        e = i + 1
        x = D0 + i
        c = lambda k: f'{C[k]}{x}'
        ok = c('ok')
        g = lambda f: f'=IF({ok}=0,0,{f})'
        lo = lambda s: f'{e * 10 + s}000'
        f = {
            'j': e,
            'name': f'=INDEX(lb_yg,{e})&""',
            'ok': f'=INDEX(lb_ygok,{e})',
            'seg': f'=INDEX(lb_ygs,{e})',
            'E1E': g(esum(lo(1), '末序')), 'E2E': g(esum(lo(2), '末序')),
            'E1B': g(esum(lo(1), '初序')), 'E2B': g(esum(lo(2), '初序')),
            'oE': g(f'SUMIFS(zjm_ov,zjm_ok2,">="&{500 + e}000,zjm_ok2,"<="&{500 + e}000+末序)+SUMIFS(qcm_ov,qcm_ok2,{500 + e}000)'),
            'oB': g(f'SUMIFS(zjm_ov,zjm_ok2,">="&{500 + e}000,zjm_ok2,"<="&{500 + e}000+初序)+SUMIFS(qcm_ov,qcm_ok2,{500 + e}000)'),
            'adv': g(f'SUMIF(cgm_ek,{e},cgm_amtu)'),
            'reimb': g(f'SUMIF(cgm_ek,{e},cgm_reimb)'),
            'unre': g(f'SUMIF(cgm_ek,{e},cgm_unre)'),
            'late': g(f'SUMIFS(cgm_unre,cgm_ek,{e},cgm_dueu,">0",cgm_dueu,"<"&报销看到哪天)'),
            'nun': g(f'COUNTIFS(cgm_ek,{e},cgm_unre,">0.005")'),
            'first': f'=IF({c("nun")}=0,0,_xlfn.MINIFS(cgm_dueu,cgm_ek,{e},cgm_unre,">0.005",cgm_dueu,">0"))',
            'fb': (f'=IF(AND({ok}=1,OR({c("adv")}<>0,ABS({c("E1E")})+ABS({c("E2E")})+ABS({c("E1B")})+ABS({c("E2B")})>0.005)),1,0)'),
        }
        f['cb'] = f'={c("fb")}' if i == 0 else f'={C["cb"]}{x - 1}+{c("fb")}'
        for k in pay:
            f[f'm_{k}'] = g(f'SUMIFS(gzm_{k},gzm_ei,{e},gzm_mi,本月序,gzm_ok,1)')
            f[f'y_{k}'] = g(f'SUMIFS(gzm_{k},gzm_ei,{e},gzm_mi,">="&年起序,gzm_mi,"<="&末序,gzm_ok,1)')
        f['fg'] = f'=IF(AND({ok}=1,OR({c("y_gross")}<>0,{c("y_costu")}<>0)),1,0)'
        f['cg'] = f'={c("fg")}' if i == 0 else f'={C["cg"]}{x - 1}+{c("fg")}'
        for k, v in f.items():
            ws[f'{C[k]}{x}'] = v
            ws[f'{C[k]}{x}'].number_format = DATE if k == 'first' else '0.00'


# ===================================================================== 账户底稿
AC = {}


def build_zhd(ws, r):
    keys = ['j', 'name', 'type', 'open', 'bE', 'bB', 'bM0', 'min', 'mout', 'yin', 'yout', 'f', 'c']
    AC.clear()
    AC.update({k: CL(1 + i) for i, k in enumerate(keys)})
    C = AC
    ws['A1'] = '账户底稿：每个资金账户一行（年初、月初、月末余额，本月、本年收支；别改）'
    ws['A1'].font = F_NOTE
    for k, col_ in C.items():
        helper(ws, 5, col_, k)
        nm(f'zh_{k}', loc(ZHD, col_, D0, D0 + N_ACC - 1))
    for i in range(N_ACC):
        a = i + 1
        x = D0 + i
        c = lambda k: f'{C[k]}{x}'
        bal = lambda t: (f'{c("open")}+SUMIFS(zjm_net,zjm_acc_i,{a},zjm_mi,"<="&{t})'
                         f'-SUMIFS(zjm_net,zjm_peer_i,{a},zjm_eff,{CT["内部转账"]},zjm_mi,"<="&{t})')
        flow_in = lambda cond: (f'SUMIFS(zjm_net,zjm_acc_i,{a},zjm_net,">0",{cond})'
                                f'-SUMIFS(zjm_net,zjm_peer_i,{a},zjm_eff,{CT["内部转账"]},zjm_net,"<0",{cond})')
        flow_out = lambda cond: (f'-SUMIFS(zjm_net,zjm_acc_i,{a},zjm_net,"<0",{cond})'
                                 f'+SUMIFS(zjm_net,zjm_peer_i,{a},zjm_eff,{CT["内部转账"]},zjm_net,">0",{cond})')
        mon_ = 'zjm_mi,本月序'
        year_ = 'zjm_mi,">="&年起序,zjm_mi,"<="&末序'
        named = f'{c("name")}<>""'
        f = {
            'j': a,
            'name': f'=INDEX(lb_acc,{a})&""',
            'type': f'=INDEX(lb_acct,{a})',
            'open': f'=INDEX(lb_acco,{a})',
            'bE': f'=IF({named},{bal("末序")},0)',
            'bB': f'=IF({named},{bal("初序")},0)',
            'bM0': f'=IF({named},{bal("MAX(0,末序-1)")},0)',
            'min': f'=IF({named},{flow_in(mon_)},0)',
            'mout': f'=IF({named},{flow_out(mon_)},0)',
            'yin': f'=IF({named},{flow_in(year_)},0)',
            'yout': f'=IF({named},{flow_out(year_)},0)',
            'f': f'=IF({named},1,0)',
        }
        f['c'] = f'={c("f")}' if i == 0 else f'={C["c"]}{x - 1}+{c("f")}'
        for k, v in f.items():
            ws[f'{C[k]}{x}'] = v
            ws[f'{C[k]}{x}'].number_format = '0.00'


# ===================================================================== 类别底稿
BC = {}


def build_lbd(ws, r):
    keys = ['j', 'name', 'type', 'gs'] + [f'm{i}' for i in range(1, 13)] + ['now', 'year', 'f', 'c']
    BC.clear()
    BC.update({k: CL(1 + i) for i, k in enumerate(keys)})
    C = BC
    ws['A1'] = '类别底稿：每个收支类别一行（选的那一年每个月的费用、收入；别改）'
    ws['A1'].font = F_NOTE
    for k, col_ in C.items():
        helper(ws, 5, col_, k)
        nm(f'lbd_{k}', loc(LBD, col_, D0, D0 + N_CAT - 1))
    pl = f'OR({{t}}={CT["费用"]},{{t}}={CT["收入"]})'
    for i in range(N_CAT):
        k_ = i + 1
        x = D0 + i
        c = lambda k: f'{C[k]}{x}'
        isp = pl.replace('{t}', c('type'))
        f = {'j': k_, 'name': f'=INDEX(lb_cat,{k_})&""', 'type': f'=INDEX(lb_catt,{k_})', 'gs': f'=INDEX(lb_catg,{k_})'}
        for m in range(1, 13):
            f[f'm{m}'] = f'=IF(AND({isp},{ym(m)}>=1,{ym(m)}<={N_MON}),SUMIF(zjm_ck,{k_}*1000+{ym(m)},zjm_pa),0)'
        f['now'] = f'=IF(AND({isp},本月序>0),SUMIF(zjm_ck,{k_}*1000+本月序,zjm_pa),0)'
        f['year'] = '=' + '+'.join(f'IF({m}<=选月,{C[f"m{m}"]}{x},0)' for m in range(1, 13))
        f['f'] = f'=IF(AND({isp},OR({c("year")}<>0,{c("now")}<>0)),1,0)'
        f['c'] = f'={c("f")}' if i == 0 else f'={C["c"]}{x - 1}+{c("f")}'
        for k, v in f.items():
            ws[f'{C[k]}{x}'] = v
            ws[f'{C[k]}{x}'].number_format = '0.00'


# ===================================================================== 对账底稿（往来对账单、员工明细要列的行，按日期排）
DZ_N = 40 if SMALL else 300
DQ = {'lp': ('lpm', 'hu', 'sk'), 'sk': ('skm', 'hu', 'sk'), 'cg': ('cgm', 'hu', 'sk'), 'tz': ('tzm', 'hu', 'sk'), 'zj': ('zjm', 'hu', 'sk')}
EQ = {'cg': ('cgm', 'eu', 'esk'), 'zj': ('zjm', 'eu', 'esk')}


def next_key(srcs, who, prev, hi):
    """the smallest statement key above prev (and below hi) of the rows whose unit / employee column is `who`"""
    parts = [f'IFERROR(_xlfn.MINIFS({p}_{k},{p}_{u},{who},{p}_{k},">"&{prev},{p}_{k},"<"&{hi}),0)' for p, u, k in srcs.values()]
    return f'MIN(' + ','.join(f'IF({x}=0,9E+99,{x})' for x in parts) + ')'


def build_dzd(ws, r):
    """A..: the unit statement (往来对账单 B3 单位, D3／F3 起止); M..: the employee detail (员工报销跟踪 B 列选的员工)"""
    ws['A1'] = '对账底稿：往来对账单（左边）、员工明细（右边）要列的行，按日期排（别改）'
    ws['A1'].font = F_NOTE
    for col_, h in zip('ABCDE', ('k', 'key', 'src', 'row', 'hv')):
        helper(ws, 5, col_, h)
    for col_, h in zip('MNOPQ', ('k', 'key', 'src', 'row', 'ev')):
        helper(ws, 5, col_, h)
    for i in range(DZ_N):
        x = D0 + i
        ws[f'A{x}'] = i + 1
        prev = '对账起键-1' if i == 0 else f'IF(B{x - 1}=0,9E+99,B{x - 1})'
        nk = next_key(DQ, '对账单位序', prev, '对账止键')
        ws[f'B{x}'] = f'=IF(对账单位序=0,0,IF({nk}>=9E+99,0,{nk}))'
        ws[f'C{x}'] = f'=IF(B{x}=0,0,INT(MOD(B{x},100000)/10000)+1)'
        ws[f'D{x}'] = f'=IF(B{x}=0,0,MOD(B{x},10000))'
        ws[f'E{x}'] = (f'=IF(B{x}=0,0,CHOOSE(C{x},INDEX(lpm_hv,D{x}),INDEX(skm_hv,D{x}),INDEX(cgm_hv,D{x}),INDEX(tzm_hv,D{x}),'
                       f'INDEX(zjm_hv,D{x})))')
        ws[f'M{x}'] = i + 1
        prev = '员工起键-1' if i == 0 else f'IF(N{x - 1}=0,9E+99,N{x - 1})'
        nk = next_key(EQ, '明细员工序', prev, '员工止键')
        ws[f'N{x}'] = f'=IF(明细员工序=0,0,IF({nk}>=9E+99,0,{nk}))'
        ws[f'O{x}'] = f'=IF(N{x}=0,0,INT(MOD(N{x},100000)/10000)+1)'
        ws[f'P{x}'] = f'=IF(N{x}=0,0,MOD(N{x},10000))'
        ws[f'Q{x}'] = f'=IF(N{x}=0,0,IF(O{x}=3,INDEX(cgm_ev,P{x}),INDEX(zjm_ev,P{x})))'
        for col_ in 'ABCDEMNOPQ':
            ws[f'{col_}{x}'].number_format = '0.00'
    for col_, k in zip('BCDE', ('key', 'src', 'row', 'hv')):
        nm(f'dz_{k}', loc(DZD, col_, D0, D0 + DZ_N - 1))
    for col_, k in zip('NOPQ', ('key', 'src', 'row', 'ev')):
        nm(f'dze_{k}', loc(DZD, col_, D0, D0 + DZ_N - 1))
