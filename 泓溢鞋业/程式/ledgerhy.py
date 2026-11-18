"""泓溢鞋业 report book, hidden 底稿 sheets for the accounts (everything for the year / month picked on the 首页: 选年, 选月).
汇兑底稿: every 美元 item (fund accounts, then customers) at the 13 month ends Dec(年−1), Jan … Dec: balance in 美元 (B), book value
in 人民币 before revaluation (K), and the revaluation to date cum = ROUND(B × 月末汇率, 2) − K (0 before 开账 or without a rate); the
month's 汇兑损益 of an item = cum(m) − cum(m−1).
余额底稿: one row per 科目表 row, fund account, customer (应收) and supplier (应付): 开账, 年前 (开账 … Dec of 年−1), 1～12 月, 本月借/贷,
本年借/贷, month-end balances — summed from the voucher lines the entry book keeps in hidden columns (fixed subjects, or a 科目序
column for the chosen ones) plus the revaluation lines."""
from rbasehy import *
from calchy import esc

MONTHS = list(range(1, 13))

# voucher-line columns of the entry book: (source, value column, subject column, aux column, 年月 column, extra criteria)
VAR = [('zj', 'v1', 's1', 'acct_i', 'ym', ''), ('zj', 'v2', 's2', 'a2', 'ym', ''), ('zj', 'a1v', 'as1', 'party_i', 'aym', ''),
       ('zj', 'a2v', 'as2', 'party_i', 'aym', ''), ('kk', 'v1', 's1', None, 'ym', ''), ('kk', 'v3', 's3', 'sup_i', 'ym', ''),
       ('sg', 'v', 's1', 'aux', 'ym', 'ok')]
FIXED = {'fee': [('zj', 'v3', 'ym')], 'fx': [('zj', 'v4', 'ym')], 'ar': [('ck', 'v1', 'ym'), ('kk', 'v2', 'ym')],
         'rev': [('ck', 'v2', 'ym')], 'cogs': [('ck', 'v3', 'ym'), ('kk', 'v4', 'ym')], 'refund': [('ck', 'v4', 'ym'), ('kk', 'v6', 'ym')],
         'ap': [('ck', 'v6', 'ym')], 'adv': [('dd', 'v1', 'ym')], 'advrec': [('dd', 'v2', 'ym')], 'salary': [('gz', 'v1', 'ym')],
         'wage': [('gz', 'v2', 'ym')], 'wh': [('gz', 'v3', 'ym')]}
DYN = [('ck', 'v5', 'ym'), ('kk', 'v5', 'ym')]   # subject = 退税科目 (其他收益 or 营业外收入, a setting); kk v5 = 抵货款 cuts the 退税


def src(r, s):
    return {'zj': r.zj, 'ck': r.ck, 'kk': r.kk, 'dd': r.dd, 'gz': r.gz, 'sg': r.sg, 'fp': r.fp, 'fj': r.fj}[s]


# ===================================================================================== 汇兑底稿
HX_A0 = D0                                  # accounts
HX_C0 = D0 + N_ACCR                         # parties (only customers count)
HX_LAST = HX_C0 + N_WL - 1
HX_TOT = HX_LAST + 1
HX_FXR = HX_LAST + 2
HXc = {k: c for k, c in zip(['typ', 'i', 'name', 'cur', 's', 'bo', 'ko'], 'ABCDEFG')}
_c = CI('H')
for g in ('B', 'K', 'cum'):
    for m in range(13):
        HXc[f'{g}{m}'] = CL(_c)
        _c += 1
for m in MONTHS:
    HXc[f'adj{m}'] = CL(_c)
    _c += 1
for k in ('pre', 'adjM', 'mdr', 'mcr', 'ydr', 'ycr', 'bM', 'kM', 'kpre', 'b0', 'k0', 'rM', 'nz', 'rc', 'hb', 'hbrc'):
    HXc[k] = CL(_c)
    _c += 1


def hx_rng(k, r0=HX_A0, r1=HX_LAST):
    return f"'{HX}'!${HXc[k]}${r0}:${HXc[k]}${r1}"


def build_hx(ws, r):
    C = HXc
    ws['A1'] = '汇兑底稿（隐藏）：美元账户、美元客户在 13 个月末（去年 12 月、今年 1～12 月）的原币余额、调汇前账面人民币、累计调汇'
    for m in range(13):
        e = '年前末' if m == 0 else f'DATE(选年,{m + 1},1)-1'
        helper(ws, 4, C[f'B{m}'], f'={e}', DATE)
        helper(ws, 5, C[f'B{m}'], f'=YEAR({C[f"B{m}"]}4)*100+MONTH({C[f"B{m}"]}4)', INT)
        helper(ws, 6, C[f'B{m}'], f'=IFERROR(INDEX({r.hl("eom_u")},MATCH({C[f"B{m}"]}5,{r.hl("ym")},0)),0)', FXF)
        helper(ws, 3, C[f'B{m}'], m, INT)
    for m in MONTHS:
        helper(ws, 5, C[f'adj{m}'], m, INT)
    plain(ws, 4, 'A', '月末日'); plain(ws, 5, 'A', '年月'); plain(ws, 6, 'A', '月末汇率')
    for k in C:
        head(ws, 7, C[k], k, helper=True)
    e = lambda m: f'{C[f"B{m}"]}$4'
    rate = lambda m: f'{C[f"B{m}"]}$6'
    zj, ck, kk, sg = r.zj, r.ck, r.kk, r.sg
    for row in range(HX_A0, HX_LAST + 1):
        acct = row < HX_C0
        j = row - (HX_A0 if acct else HX_C0) + 1
        c = lambda k: f'{C[k]}{row}'
        if acct:
            f = {'typ': 1, 'i': j, 'name': f'=IFERROR(INDEX({r.acc("name")},{j})&"","")',
                 'cur': f'=N(INDEX({r.acc("cur_i")},{j}))', 's': f'=N(INDEX({r.acc("s")},{j}))',
                 'bo': f'=IF({c("name")}="",0,N(INDEX({r.acc("open")},{j})))',
                 'ko': f'=IF({c("name")}="",0,N(INDEX({r.acc("open_c")},{j})))'}
            B = lambda m: (f'{c("bo")}+SUMIFS({zj("oa")},{zj("acct_i")},{j},{zj("date_u")},"<="&{e(m)})'
                           f'+SUMIFS({zj("ob")},{zj("peer_i")},{j},{zj("date_u")},"<="&{e(m)})')
            K = lambda m: (f'{c("ko")}+SUMIFS({zj("v1")},{zj("acct_i")},{j},{zj("date_u")},"<="&{e(m)})'
                           f'+SUMIFS({zj("v2")},{zj("kind")},1,{zj("a2")},{j},{zj("date_u")},"<="&{e(m)})')
        else:
            f = {'typ': 2, 'i': j, 'name': f'=IF(N(INDEX({r.wl("kind_i")},{j}))={PK["客户"]},INDEX({r.wl("name")},{j})&"","")',
                 'cur': f'=IF({c("name")}="",0,2)', 's': SYS['ar'],
                 'bo': f'=IF({c("name")}="",0,N(INDEX({r.wl("open_ar")},{j})))',
                 'ko': f'=IF({c("name")}="",0,N(INDEX({r.wl("open_arc")},{j})))'}
            B = lambda m: (f'{c("bo")}+SUMIFS({ck("dusd")},{ck("cus_i")},{j},{ck("dp")},1,{ck("post_u")},"<="&{e(m)})'
                           f'-SUMIFS({kk("cusd_u")},{kk("cus_i")},{j},{kk("ok")},1,{kk("date_u")},"<="&{e(m)})'
                           f'-SUMIFS({zj("rusd")},{zj("party_i")},{j},{zj("date_u")},"<="&{e(m)})')
            K = lambda m: (f'{c("ko")}+SUMIFS({ck("v1")},{ck("cus_i")},{j},{ck("post_u")},"<="&{e(m)})'
                           f'+SUMIFS({kk("v2")},{kk("cus_i")},{j},{kk("date_u")},"<="&{e(m)})'
                           f'+SUMIFS({zj("v2")},{zj("s2")},{SYS["ar"]},{zj("a2")},{j},{zj("date_u")},"<="&{e(m)})'
                           f'+SUMIFS({sg("v")},{sg("s1")},{SYS["ar"]},{sg("aux")},{j},{sg("ok")},1,{sg("date_u")},"<="&{e(m)})')
        fm = {'name': None}
        for m in range(13):
            f[f'B{m}'] = f'=IF({c("name")}="",0,ROUND({B(m)},2))'
            f[f'K{m}'] = f'=IF({c("name")}="",0,ROUND({K(m)},2))'
            f[f'cum{m}'] = (f'=IF(OR({c("cur")}<>2,{e(m)}<开账日期,{rate(m)}=0),0,'
                            f'ROUND(ROUND({c(f"B{m}")}*{rate(m)},2)-{c(f"K{m}")},2))')
            fm[f'B{m}'] = fm[f'K{m}'] = fm[f'cum{m}'] = MONEY
        for m in MONTHS:
            f[f'adj{m}'] = f'=ROUND({c(f"cum{m}")}-{c(f"cum{m - 1}")},2)'
            fm[f'adj{m}'] = MONEY
        grp = lambda g: f'${C[g + "0"]}{row}:${C[g + "12"]}{row}'
        adjs = f'${C["adj1"]}{row}:${C["adj12"]}{row}'
        months = f'${C["adj1"]}$5:${C["adj12"]}$5'
        f.update({
            'pre': f'={c("cum0")}',
            'adjM': f'=INDEX({adjs},1,选月)',
            'mdr': f'=MAX({c("adjM")},0)',
            'mcr': f'=MAX(-{c("adjM")},0)',
            'ydr': f'=SUMPRODUCT(({months}<=选月)*({adjs}>0)*{adjs})',
            'ycr': f'=-SUMPRODUCT(({months}<=选月)*({adjs}<0)*{adjs})',
            'bM': f'=INDEX({grp("B")},1,选月+1)',
            'kM': f'=ROUND(INDEX({grp("K")},1,选月+1)+INDEX({grp("cum")},1,选月+1),2)',
            'kpre': f'=ROUND(INDEX({grp("K")},1,选月+1)+INDEX({grp("cum")},1,选月),2)',
            'b0': f'={c("B0")}',
            'k0': f'=ROUND({c("K0")}+{c("cum0")},2)',
            'rM': f'=IF({c("cur")}=2,INDEX(${C["B0"]}$6:${C["B12"]}$6,1,选月+1),1)',
            'nz': f'=IF(ABS({c("adjM")})>=0.005,1,0)',
            'rc': f'=IF({c("nz")}=0,"",SUM(${C["nz"]}${HX_A0}:{C["nz"]}{row}))',
            'hb': f'=IF(AND({c("name")}<>"",{c("cur")}=2,OR(ABS({c("bM")})>=0.005,ABS({c("adjM")})>=0.005,ABS({c("kpre")})>=0.005)),1,0)',
            'hbrc': f'=IF({c("hb")}=0,"",SUM(${C["hb"]}${HX_A0}:{C["hb"]}{row}))',
        })
        fm.update({k: MONEY for k in ('bo', 'ko', 'pre', 'adjM', 'mdr', 'mcr', 'ydr', 'ycr', 'bM', 'kM', 'kpre', 'b0', 'k0')})
        fm['rM'] = FXF
        for k, v in f.items():
            helper(ws, row, C[k], v, fm.get(k, INT))
    helper(ws, HX_TOT, 'C', '合计')
    helper(ws, HX_FXR, 'C', '汇兑损益（借＋）')
    for k in ['pre'] + [f'adj{m}' for m in MONTHS]:
        helper(ws, HX_TOT, C[k], f'=ROUND(SUM({C[k]}{HX_A0}:{C[k]}{HX_LAST}),2)', MONEY)
        helper(ws, HX_FXR, C[k], f'=-{C[k]}{HX_TOT}', MONEY)
    fxr = f'${C["adj1"]}${HX_FXR}:${C["adj12"]}${HX_FXR}'
    months = f'${C["adj1"]}$5:${C["adj12"]}$5'
    fx = {
        'adjM': f'=INDEX({fxr},1,选月)',
        'mdr': f'=MAX({C["adjM"]}{HX_FXR},0)',
        'mcr': f'=MAX(-{C["adjM"]}{HX_FXR},0)',
        'ydr': f'=SUMPRODUCT(({months}<=选月)*({fxr}>0)*{fxr})',
        'ycr': f'=-SUMPRODUCT(({months}<=选月)*({fxr}<0)*{fxr})',
    }
    for k, v in fx.items():
        helper(ws, HX_FXR, C[k], v, MONEY)
    helper(ws, HX_TOT, C['nz'], f'=SUM({C["nz"]}{HX_A0}:{C["nz"]}{HX_LAST})', INT)
    for k in ('typ', 'i', 's', 'name', 'cur', 'pre', 'mdr', 'mcr', 'ydr', 'ycr', 'bM', 'kM', 'kpre', 'b0', 'k0', 'rM', 'adjM', 'rc',
              'hbrc', 'nz'):
        nm(f'hx_{k}', hx_rng(k))
    for m in MONTHS:
        nm(f'hx_m{m}', hx_rng(f'adj{m}'))
        nm(f'hxf_m{m}', f"'{HX}'!${C[f'adj{m}']}${HX_FXR}")
    for k in ('pre', 'mdr', 'mcr', 'ydr', 'ycr', 'adjM'):
        nm(f'hxf_{k}', f"'{HX}'!${C[k]}${HX_FXR}")
    nm('hx_nfx', f"'{HX}'!${C['nz']}${HX_TOT}")
    nm('hx_rate_m', f"'{HX}'!${C['B0']}$6:${C['B12']}$6")
    ws.freeze_panes = 'D8'


# ===================================================================================== 余额底稿
YD_A0 = D0                                  # 科目表 rows
YD_B0 = YD_A0 + N_KMR                       # fund accounts
YD_C0 = YD_B0 + N_ACCR                      # parties as 应收 (customers)
YD_D0 = YD_C0 + N_WL                        # parties as 应付 (suppliers)
YD_LAST = YD_D0 + N_WL - 1
PERIODS = ['pre'] + [f'm{m}' for m in MONTHS] + ['mdr', 'mcr', 'ydr', 'ycr']
YD_KEYS = (['typ', 'i', 'name', 'code', 'glc', 'item', 'cls', 's', 'skey', 'frt', 'open'] + PERIODS +
           ['y0', 'mq'] + [f'e{m}' for m in MONTHS] + ['bm', 'be', 'mnet', 'ynet', 'nz', 'det', 'dname', 'show', 'g1', 'glnz', 'gln',
                                                         'dirn', 'ok', 'aux', 'kg', 'kd', 'rg', 'rd', 'plk'])
# 利润表 detail rows: the subjects of these 报表项目 are listed under their line (财务费用 without 汇兑损益, which has its own line)
PL_DET = ['税金及附加', '销售费用', '管理费用', '财务费用']
YDc = cols_of([(k, k) for k in YD_KEYS])


def crit(ym, p):
    """SUMIFS criteria pairs for a period: ym = the entry book's 年月 column"""
    if p == 'pre':
        return f',{ym},"<"&c_y0'
    if p in ('mdr', 'mcr'):
        return f',{ym},c_ym'
    if p in ('ydr', 'ycr'):
        return f',{ym},">="&c_y0,{ym},"<="&c_ym'
    return f',{ym},c_y0+{int(p[1:]) - 1}'


def sumifs(v, conds, ym, p):
    """SUMIFS of a voucher-line column v (signed: + 借, − 贷) for period p; conds = ',crit_range,value' pairs"""
    sign = {'mdr': f',{v},">0"', 'ydr': f',{v},">0"', 'mcr': f',{v},"<0"', 'ycr': f',{v},"<0"'}.get(p, '')
    s = f'SUMIFS({v}{conds}{crit(ym, p)}{sign})'
    return f'-{s}' if p in ('mcr', 'ycr') else s


def build_yd(ws, r):
    C = YDc
    ws['A1'] = ('余额底稿（隐藏）：科目表每一行、每个资金账户、每个客户（应收）、每个供应商（应付）的 开账、年前（开账～去年底）、1～12 月、本月借贷、'
                '本年借贷、月末余额；借方＋、贷方－')
    for k in YD_KEYS:
        head(ws, 7, C[k], k, helper=True)
    for m in MONTHS:
        helper(ws, 6, C[f'm{m}'], m, INT)
    key_of_row = {v: k for k, v in SYS.items()}
    hx_subjects = {SYS[k] for k in ('cash', 'bank', 'private', 'ar')}
    A = lambda k: f'${C[k]}${YD_A0}:${C[k]}${YD_B0 - 1}'
    mrow = f'${C["m1"]}$6:${C["m12"]}$6'
    for row in range(YD_A0, YD_LAST + 1):
        c = lambda k: f'{C[k]}{row}'
        f = {}
        if row < YD_B0:                                          # ---- 科目表 row i
            i = row - YD_A0 + 1
            key = key_of_row.get(i)
            ok = c('ok')
            f.update({'typ': 1, 'i': i, 'ok': f'=N(INDEX({r.km("ok")},{i}))',
                      'name': f'=IF({ok}=0,"",INDEX({r.km("full")},{i})&"")',
                      'code': f'=IF({ok}=0,"",TRIM(INDEX({r.km("code")},{i})&""))',
                      'glc': f'=IF({ok}=0,0,N(INDEX({r.km("glc")},{i})))',
                      'item': f'=IF({ok}=0,0,N(INDEX({r.km("item_i")},{i})))',
                      'cls': f'=IF({ok}=0,0,N(INDEX({r.km("cls")},{i})))',
                      'frt': f'=IF({ok}=0,0,N(INDEX({r.km("fr")},{i})))',
                      's': i, 'skey': f'=IF({ok}=0,"",INDEX({r.km("skey")},{i}))',
                      'det': f'=IF({ok}=0,0,IF(TRIM(INDEX({r.km("det")},{i})&"")="",0,1))',
                      'dname': f'=IF({ok}=0,"",TRIM(INDEX({r.km("det")},{i})&""))',
                      'gln': f'=IF({ok}=0,"",TRIM(INDEX({r.km("gl")},{i})&""))',
                      'dirn': f'=IF({ok}=0,"",INDEX({r.km("dirn")},{i})&"")', 'aux': ''})
            op = [f'SUMIFS({r.qc("net")},{r.qc("s")},{i},{r.qc("ok")},1)']
            if key in ('cash', 'bank', 'private'):
                op.append(f'SUMIFS({r.acc("open_c")},{r.acc("s")},{i})')
            elif key == 'ar':
                op.append(f'SUM({r.wl("open_arc")})')
            elif key == 'ap':
                op.append(f'-SUM({r.wl("open_ap")})')
            elif key == 'adv':
                op.append(f'SUM({r.wl("open_adv")})')
            elif key == 're':
                op.append(f'-(SUM({r.acc("open_c")})+SUM({r.wl("open_arc")})-SUM({r.wl("open_ap")})+SUM({r.wl("open_adv")})'
                          f'+SUMIFS({r.qc("net")},{r.qc("ok")},1))')
            f['open'] = f'=IF({ok}=0,0,ROUND({"+".join(op)},2))'
            for p in PERIODS:
                parts = []
                for s_, v, sc, _aux, ym, extra in VAR:
                    S_ = src(r, s_)
                    ex = f',{S_(extra)},1' if extra else ''
                    parts.append(sumifs(S_(v), f',{S_(sc)},{i}{ex}', S_(ym), p))
                for s_, v, ym in FIXED.get(key, []):
                    S_ = src(r, s_)
                    parts.append(sumifs(S_(v), '', S_(ym), p))
                dyn = '+'.join(sumifs(src(r, s_)(v), '', src(r, s_)(ym), p) for s_, v, ym in DYN)
                parts.append(f'IF({i}=退税科目,{dyn},0)')
                if i in hx_subjects:
                    parts.append(f'SUMIFS({"hx_" + p if p != "pre" else "hx_pre"},hx_s,{i})' if p in ('pre', 'mdr', 'mcr', 'ydr', 'ycr')
                                 else f'SUMIFS(hx_{p},hx_s,{i})')
                if key == 'fx':
                    parts.append(f'hxf_{p}')
                body = '+'.join(parts).replace('+-', '-')
                f[p] = f'=IF({ok}=0,0,ROUND({body},2))'
            if key == 're':
                f['y0'] = f'=ROUND({c("open")}+{c("pre")}+SUMIFS({A("pre")},{A("cls")},">=4"),2)'
            else:
                f['y0'] = f'=IF({c("cls")}>=4,0,ROUND({c("open")}+{c("pre")},2))'
            f['show'] = f'=IF(AND({ok}=1,{c("det")}=1,{c("nz")}=1),1,0)'
            f['kd'] = f'=IF({c("show")}=0,"",{c("skey")})'
            f['g1'] = f'=IF(OR({ok}=0,{c("glc")}=0),0,IF(COUNTIFS(${C["glc"]}${YD_A0}:{C["glc"]}{row},{c("glc")},${C["ok"]}${YD_A0}:{C["ok"]}{row},1)=1,1,0))'
            f['glnz'] = f'=IF({c("g1")}=0,0,IF(COUNTIFS({A("glc")},{c("glc")},{A("nz")},1)>0,1,0))'
            f['kg'] = f'=IF({c("glnz")}=1,{c("glc")}*10000000,"")'
            # 利润表 detail key: 报表项目 × 1000 + the subject's number among the ones of that 报表项目 (in 科目表 order)
            its = 'OR(' + ','.join(f'{c("item")}={ITEM_I[n]}' for n in PL_DET) + ')'
            f['plk'] = (f'=IF(AND({ok}=1,{its},{i}<>{SYS["fx"]}),{c("item")}*1000+COUNTIFS(${C["item"]}${YD_A0}:{C["item"]}{row},'
                        f'{c("item")},${C["ok"]}${YD_A0}:{C["ok"]}{row},1,${C["s"]}${YD_A0}:{C["s"]}{row},"<>{SYS["fx"]}"),0)')
        else:
            if row < YD_C0:                                      # ---- fund account j
                j, typ = row - YD_B0 + 1, 2
                hxrow = HX_A0 + j - 1
                f.update({'name': f'=IFERROR(INDEX({r.acc("name")},{j})&"","")', 's': f'=N(INDEX({r.acc("s")},{j}))',
                          'open': f'=IF({c("name")}="",0,N(INDEX({r.acc("open_c")},{j})))', 'aux': f'={c("name")}'})
                srcs = [(r.zj('v1'), f',{r.zj("acct_i")},{j}', r.zj('ym')), (r.zj('v2'), f',{r.zj("kind")},1,{r.zj("a2")},{j}', r.zj('ym'))]
            elif row < YD_D0:                                    # ---- customer j (应收)
                j, typ = row - YD_C0 + 1, 3
                hxrow = HX_C0 + j - 1
                f.update({'name': f'=IF(N(INDEX({r.wl("kind_i")},{j}))={PK["客户"]},INDEX({r.wl("name")},{j})&"","")', 's': SYS['ar'],
                          'open': f'=IF({c("name")}="",0,N(INDEX({r.wl("open_arc")},{j})))', 'aux': f'={c("name")}'})
                srcs = [(r.ck('v1'), f',{r.ck("cus_i")},{j}', r.ck('ym')), (r.kk('v2'), f',{r.kk("cus_i")},{j}', r.kk('ym')),
                        (r.zj('v2'), f',{r.zj("s2")},{SYS["ar"]},{r.zj("a2")},{j}', r.zj('ym')),
                        (r.sg('v'), f',{r.sg("s1")},{SYS["ar"]},{r.sg("aux")},{j},{r.sg("ok")},1', r.sg('ym'))]
            else:                                                # ---- supplier j (应付)
                j, typ = row - YD_D0 + 1, 4
                hxrow = None
                k_ = f'N(INDEX({r.wl("kind_i")},{j}))'
                f.update({'name': f'=IF(AND({k_}>0,{k_}<>{PK["客户"]}),INDEX({r.wl("name")},{j})&"","")', 's': SYS['ap'],
                          'open': f'=IF({c("name")}="",0,-N(INDEX({r.wl("open_ap")},{j})))', 'aux': f'={c("name")}'})
                srcs = [(r.ck('v6'), f',{r.ck("sup_i")},{j}', r.ck('ym')),
                        (r.kk('v3'), f',{r.kk("s3")},{SYS["ap"]},{r.kk("sup_i")},{j}', r.kk('ym')),
                        (r.zj('v2'), f',{r.zj("s2")},{SYS["ap"]},{r.zj("a2")},{j}', r.zj('ym')),
                        (r.sg('v'), f',{r.sg("s1")},{SYS["ap"]},{r.sg("aux")},{j},{r.sg("ok")},1', r.sg('ym'))]
            s_ = c('s')
            f.update({'typ': typ, 'i': j, 'ok': f'=IF({c("name")}="",0,1)',
                      'code': f'=IF({s_}=0,"",TRIM(INDEX({r.km("code")},{s_})&""))',
                      'glc': f'=IF({s_}=0,0,N(INDEX({r.km("glc")},{s_})))',
                      'item': f'=IF({s_}=0,0,N(INDEX({r.km("item_i")},{s_})))',
                      'cls': f'=IF({s_}=0,0,N(INDEX({r.km("cls")},{s_})))', 'frt': 0,
                      'skey': '', 'det': 0, 'gln': '', 'dname': '',
                      'dirn': f'=IF({s_}=0,"",INDEX({r.km("dirn")},{s_})&"")'})
            for p in PERIODS:
                parts = [sumifs(v, cond, ym, p) for v, cond, ym in srcs]
                if hxrow:
                    parts.append(f"'{HX}'!{HXc[p] if p in HXc else HXc['adj' + p[1:]]}{hxrow}")
                body = '+'.join(parts).replace('+-', '-')
                f[p] = f'=IF({c("ok")}=0,0,ROUND({body},2))'
            f['y0'] = f'=ROUND({c("open")}+{c("pre")},2)'
            f['show'] = f'=IF(AND({c("ok")}=1,{c("nz")}=1),1,0)'
            sk = f'N(INDEX({r.km("skey")},{s_}))'
            f['kd'] = f'=IF(OR({c("show")}=0,{s_}=0),"",IF({sk}>0,{sk}+{j}/1000,""))'
            f['g1'] = 0
            f['glnz'] = 0
            f['kg'] = ''
            f['plk'] = 0
        allk = lambda k: f'${C[k]}${YD_A0}:${C[k]}${YD_LAST}'
        mm = f'${C["m1"]}{row}:${C["m12"]}{row}'
        f['rg'] = f'=IF({c("kg")}="","",COUNTIF({allk("kg")},"<"&{c("kg")})+COUNTIF({allk("kd")},"<"&{c("kg")})+1)'
        f['rd'] = f'=IF({c("kd")}="","",COUNTIF({allk("kg")},"<"&{c("kd")})+COUNTIF({allk("kd")},"<"&{c("kd")})+1)'
        f['mq'] = f'=ROUND(SUMPRODUCT(({mrow}<选月)*{mm}),2)'
        for m in MONTHS:
            prev = c('y0') if m == 1 else c(f'e{m - 1}')
            f[f'e{m}'] = f'=ROUND({prev}+{c(f"m{m}")},2)'
        f['bm'] = f'=ROUND({c("y0")}+{c("mq")},2)'
        f['be'] = f'=ROUND({c("bm")}+{c("mdr")}-{c("mcr")},2)'
        f['mnet'] = f'=ROUND({c("mdr")}-{c("mcr")},2)'
        f['ynet'] = f'=ROUND({c("ydr")}-{c("ycr")},2)'
        f['nz'] = (f'=IF(OR(ABS({c("bm")})>=0.005,ABS({c("mdr")})>=0.005,ABS({c("mcr")})>=0.005,ABS({c("ydr")})>=0.005,'
                   f'ABS({c("ycr")})>=0.005,ABS({c("be")})>=0.005,ABS({c("y0")})>=0.005),1,0)')
        fm = {k: MONEY for k in ['open', 'y0', 'mq', 'bm', 'be', 'mnet', 'ynet'] + PERIODS + [f'e{m}' for m in MONTHS]}
        fm.update({k: None for k in ('name', 'code', 'gln', 'dname', 'dirn', 'aux')})
        fm.update({k: '0.000' for k in ('skey', 'kg', 'kd')})
        for k, v in f.items():
            helper(ws, row, C[k], v, fm.get(k, INT))
    for k in YD_KEYS:
        nm(f'yd_{k}', loc(YD, C[k], YD_A0, YD_LAST))
    ws.freeze_panes = 'D8'


def yd_row(key):
    """余额底稿 row of a system subject"""
    return YD_A0 + SYS[key] - 1
