"""A104 report book, hidden 底稿 sheets (everything for the year / month picked on the 首页: 选年, 选月).
汇兑底稿: every 美元 item (fund accounts, then customers) at the 13 month ends Dec(年−1), Jan … Dec: balance in 美元 (B), book value
in 人民币 before revaluation (K), and the revaluation to date cum = ROUND(B × 月末汇率, 2) − K (0 for 人民币 items, before 开账, or
without a rate); the month's 汇兑损益 of an item = cum(m) − cum(m−1).
余额底稿: one row per 科目表 row, fund account, customer and supplier: 开账, 年前 (开账 … Dec of 年−1), 月前 (Jan … month−1),
本月借/贷, 本年借/贷 and, for 损益 rows, the 12 months — summed from the voucher lines the entry book keeps in hidden columns (fixed
subjects, or a 科目序 column for the chosen ones) plus the revaluation lines. 订单底稿: each order as of the month end.
往来底稿: customers and suppliers (年初, 本年, 期末, aging). 对账底稿: the sort keys of the two statements."""
from rbase104 import *
from calc104 import esc

D0 = 8                    # first data row of the 底稿 sheets (header on row 7)
MONTHS = list(range(1, 13))


# ===================================================================================== 汇兑底稿
HX_A0 = D0                                  # accounts
HX_C0 = D0 + N_ACC                          # customers
HX_LAST = HX_C0 + N_KH - 1
HX_TOT = HX_LAST + 1                        # Σ items
HX_FXR = HX_LAST + 2                        # 汇兑损益 line (−Σ)
HXc = {k: c for k, c in zip(['typ', 'i', 'name', 'cur', 's', 'bo', 'ko'], 'ABCDEFG')}
_c = CI('H')
for g in ('B', 'K', 'cum'):
    for m in range(13):
        HXc[f'{g}{m}'] = CL(_c)
        _c += 1
for m in MONTHS:
    HXc[f'adj{m}'] = CL(_c)
    _c += 1
for k in ('pre', 'mq', 'adjM', 'mdr', 'mcr', 'ydr', 'ycr', 'bM', 'kM', 'kpre', 'b0', 'k0', 'rM', 'nz', 'rc', 'hb', 'hbrc'):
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
    zj, dd = r.zj, r.dd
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
                           f'+SUMIFS({zj("v2")},{zj("t2")},1,{zj("a2")},{j},{zj("date_u")},"<="&{e(m)})')
        else:
            f = {'typ': 2, 'i': j, 'name': f'=IFERROR(INDEX({r.kh("name")},{j})&"","")',
                 'cur': f'=N(INDEX({r.kh("cur_i")},{j}))', 's': SYS['ar'],
                 'bo': f'=IF({c("name")}="",0,N(INDEX({r.kh("open")},{j})))',
                 'ko': f'=IF({c("name")}="",0,N(INDEX({r.kh("open_c")},{j})))'}
            B = lambda m: (f'{c("bo")}+SUMIFS({dd("base_o")},{dd("cus_i")},{j},{dd("post")},1,{dd("ship_e")},"<="&{e(m)})'
                           f'+SUMIFS({zj("aro")},{zj("t2")},2,{zj("a2")},{j},{zj("date_u")},"<="&{e(m)})')
            K = lambda m: (f'{c("ko")}+SUMIFS({dd("v1")},{dd("cus_i")},{j},{dd("ship_e")},"<="&{e(m)})'
                           f'+SUMIFS({zj("v2")},{zj("t2")},2,{zj("a2")},{j},{zj("date_u")},"<="&{e(m)})')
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
            'mq': f'=ROUND(INDEX({grp("cum")},1,选月)-{c("cum0")},2)',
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
        fm.update({k: MONEY for k in ('bo', 'ko', 'pre', 'mq', 'adjM', 'mdr', 'mcr', 'ydr', 'ycr', 'bM', 'kM', 'kpre', 'b0', 'k0')})
        fm['rM'] = FXF
        for k, v in f.items():
            helper(ws, row, C[k], v, fm.get(k, INT))
    # totals and the 汇兑损益 line (−Σ of the items)
    helper(ws, HX_TOT, 'C', '合计')
    helper(ws, HX_FXR, 'C', '汇兑损益（借＋）')
    for k in ['pre'] + [f'adj{m}' for m in MONTHS]:
        helper(ws, HX_TOT, C[k], f'=ROUND(SUM({C[k]}{HX_A0}:{C[k]}{HX_LAST}),2)', MONEY)
        helper(ws, HX_FXR, C[k], f'=-{C[k]}{HX_TOT}', MONEY)
    fxr = f'${C["adj1"]}${HX_FXR}:${C["adj12"]}${HX_FXR}'
    months = f'${C["adj1"]}$5:${C["adj12"]}$5'
    fx = {
        'mq': f'=SUMPRODUCT(({months}<选月)*{fxr})',
        'adjM': f'=INDEX({fxr},1,选月)',
        'mdr': f'=MAX({C["adjM"]}{HX_FXR},0)',
        'mcr': f'=MAX(-{C["adjM"]}{HX_FXR},0)',
        'ydr': f'=SUMPRODUCT(({months}<=选月)*({fxr}>0)*{fxr})',
        'ycr': f'=-SUMPRODUCT(({months}<=选月)*({fxr}<0)*{fxr})',
    }
    for k, v in fx.items():
        helper(ws, HX_FXR, C[k], v, MONEY)
    helper(ws, HX_TOT, C['nz'], f'=SUM({C["nz"]}{HX_A0}:{C["nz"]}{HX_LAST})', INT)
    for k in ('typ', 's', 'name', 'cur', 'pre', 'mq', 'mdr', 'mcr', 'ydr', 'ycr', 'bM', 'kM', 'kpre', 'b0', 'k0', 'rM', 'adjM', 'rc',
              'hbrc'):
        nm(f'hx_{k}', hx_rng(k))
    for m in MONTHS:
        nm(f'hx_m{m}', hx_rng(f'adj{m}'))
    for k in ('pre', 'mq', 'mdr', 'mcr', 'ydr', 'ycr', 'adjM'):
        nm(f'hxf_{k}', f"'{HX}'!${C[k]}${HX_FXR}")
    for m in MONTHS:
        nm(f'hxf_m{m}', f"'{HX}'!${C[f'adj{m}']}${HX_FXR}")
    nm('hx_nfx', f"'{HX}'!${C['nz']}${HX_TOT}")
    nm('hx_rate_m', f"'{HX}'!${C['B0']}$6:${C['B12']}$6")
    ws.freeze_panes = 'D8'


# ===================================================================================== 余额底稿
YD_A0 = D0                                  # 科目表 rows
YD_B0 = YD_A0 + N_KM                        # fund accounts
YD_C0 = YD_B0 + N_ACC                       # customers
YD_D0 = YD_C0 + N_KH                        # suppliers
YD_LAST = YD_D0 + N_GY - 1
YD_KEYS = ['typ', 'i', 'name', 'code', 'glc', 'item', 'cls', 's', 'skey', 'open', 'pre', 'mq', 'mdr', 'mcr', 'ydr', 'ycr'] + \
          [f'm{m}' for m in MONTHS] + ['y0', 'bm', 'be', 'mnet', 'ynet', 'nz', 'det', 'dname', 'show', 'g1', 'glnz', 'gln', 'dirn',
                                       'ok', 'aux', 'kg', 'kd', 'rg', 'rd']
YDc = cols_of([(k, k) for k in YD_KEYS])
PERIODS = ['pre', 'mq', 'mdr', 'mcr', 'ydr', 'ycr'] + [f'm{m}' for m in MONTHS]


def crit(ym, p):
    """SUMIFS criteria pairs for a period: ym = the entry book's 年月 column"""
    if p == 'pre':
        return f',{ym},"<"&c_y0'
    if p == 'mq':
        return f',{ym},">="&c_y0,{ym},"<"&c_ym'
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


def fixed_slots(r):
    """system key -> [(value column, 年月 column)] of the voucher lines whose subject is always that row"""
    zj, dd, cg, fy = r.zj, r.dd, r.cg, r.fy
    out = {}
    for v, k in zip(DD_V, DD_SUBJ):
        out.setdefault(k, []).append((dd(v), dd('sym')))
    for v, k in zip(CG_V, CG_SUBJ):
        out.setdefault(k, []).append((cg(v), cg('ym')))
    out.setdefault('ap', []).append((fy('v2'), fy('ym')))
    out.setdefault('fx', []).append((zj('v3'), zj('ym')))
    return out


def build_yd(ws, r):
    C = YDc
    ws['A1'] = ('余额底稿（隐藏）：科目表每一行、每个资金账户、客户、供应商的 开账、年前（开账～去年底）、月前（1 月～上个月）、本月借贷、本年借贷、'
                '损益类每个月；借方＋、贷方－')
    for k in YD_KEYS:
        head(ws, 7, C[k], k, helper=True)
    zj, dd, cg, fy, sg = r.zj, r.dd, r.cg, r.fy, r.sg
    key_of_row = {v: k for k, v in SYS.items()}
    fixed = fixed_slots(r)
    free = [(zj('s1'), zj('v1'), zj('ym'), ''), (zj('s2'), zj('v2'), zj('ym'), ''), (fy('s1'), fy('v1'), fy('ym'), ''),
            (sg('s1'), sg('v'), sg('ym'), f',{sg("ok")},1')]
    hx_subjects = {SYS[k] for k in ('cash', 'bank', 'omf', 'pcard', 'ar')}
    A = lambda k: f'${C[k]}${YD_A0}:${C[k]}${YD_B0 - 1}'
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
                      's': i, 'skey': f'=IF({ok}=0,"",INDEX({r.km("skey")},{i}))',
                      'det': f'=IF({ok}=0,0,IF(TRIM(INDEX({r.km("det")},{i})&"")="",0,1))',
                      'dname': f'=IF({ok}=0,"",TRIM(INDEX({r.km("det")},{i})&""))',
                      'gln': f'=IF({ok}=0,"",TRIM(INDEX({r.km("gl")},{i})&""))',
                      'dirn': f'=IF({ok}=0,"",INDEX({r.km("dirn")},{i})&"")', 'aux': ''})
            op = [f'SUMIFS({r.qc("net")},{r.qc("s")},{i},{r.qc("ok")},1)']
            if key in ('cash', 'bank', 'omf', 'pcard'):
                op.append(f'SUMIFS({r.acc("open_c")},{r.acc("s")},{i})')
            elif key == 'ar':
                op.append(f'SUM({r.kh("open_c")})')
            elif key == 'ap':
                op.append(f'-SUM({r.gy("open")})')
            elif key == 'inv':
                op.append(f'SUM({r.dd("pre_c")})')
            elif key == 're':
                op.append(f'-(SUM({r.acc("open_c")})+SUM({r.kh("open_c")})-SUM({r.gy("open")})+SUM({r.dd("pre_c")})'
                          f'+SUMIFS({r.qc("net")},{r.qc("ok")},1))')
            f['open'] = f'=IF({ok}=0,0,ROUND({"+".join(op)},2))'
            for p in PERIODS:
                parts = [sumifs(v, f',{s},{i}{extra}', ym, p) for s, v, ym, extra in free]
                for v, ym in fixed.get(key, []):
                    parts.append(sumifs(v, '', ym, p))
                hxk = p
                if i in hx_subjects:
                    parts.append(f'SUMIFS(hx_{hxk},hx_s,{i})')
                if key == 'fx':
                    parts.append(f'hxf_{hxk}')
                body = '+'.join(parts).replace('+-', '-')
                if p.startswith('m') and p not in ('mq', 'mdr', 'mcr'):
                    f[p] = f'=IF({c("cls")}<4,0,ROUND({body},2))'
                else:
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
        else:
            if row < YD_C0:                                      # ---- fund account j
                j, typ = row - YD_B0 + 1, 2
                hxrow = HX_A0 + j - 1
                f.update({'name': f'=IFERROR(INDEX({r.acc("name")},{j})&"","")', 's': f'=N(INDEX({r.acc("s")},{j}))',
                          'open': f'=IF({c("name")}="",0,N(INDEX({r.acc("open_c")},{j})))', 'aux': f'=IFERROR(INDEX({r.acc("name")},{j})&"","")'})
                srcs = [(zj('v1'), f',{zj("acct_i")},{j}', zj('ym')), (zj('v2'), f',{zj("t2")},1,{zj("a2")},{j}', zj('ym'))]
            elif row < YD_D0:                                    # ---- customer j
                j, typ = row - YD_C0 + 1, 3
                hxrow = HX_C0 + j - 1
                f.update({'name': f'=IFERROR(INDEX({r.kh("name")},{j})&"","")', 's': SYS['ar'],
                          'open': f'=IF({c("name")}="",0,N(INDEX({r.kh("open_c")},{j})))', 'aux': f'={c("name")}'})
                srcs = [(dd('v1'), f',{dd("cus_i")},{j}', dd('sym')), (zj('v2'), f',{zj("t2")},2,{zj("a2")},{j}', zj('ym'))]
            else:                                                # ---- supplier j
                j, typ = row - YD_D0 + 1, 4
                hxrow = None
                f.update({'name': f'=IFERROR(INDEX({r.gy("name")},{j})&"","")', 's': SYS['ap'],
                          'open': f'=IF({c("name")}="",0,-N(INDEX({r.gy("open")},{j})))', 'aux': f'={c("name")}'})
                srcs = [(cg('v7'), f',{cg("sup_i")},{j}', cg('ym')), (fy('v2'), f',{fy("sup_i")},{j}', fy('ym')),
                        (zj('v2'), f',{zj("t2")},3,{zj("a2")},{j}', zj('ym'))]
            s_ = c('s')
            f.update({'typ': typ, 'i': j, 'ok': f'=IF({c("name")}="",0,1)',
                      'code': f'=IF({s_}=0,"",TRIM(INDEX({r.km("code")},{s_})&""))',
                      'glc': f'=IF({s_}=0,0,N(INDEX({r.km("glc")},{s_})))',
                      'item': f'=IF({s_}=0,0,N(INDEX({r.km("item_i")},{s_})))',
                      'cls': f'=IF({s_}=0,0,N(INDEX({r.km("cls")},{s_})))',
                      'skey': '', 'det': 0, 'gln': '', 'dname': '',
                      'dirn': f'=IF({s_}=0,"",INDEX({r.km("dirn")},{s_})&"")'})
            for p in PERIODS:
                if p.startswith('m') and p not in ('mq', 'mdr', 'mcr'):
                    f[p] = 0
                    continue
                parts = [sumifs(v, cond, ym, p) for v, cond, ym in srcs]
                if hxrow:
                    parts.append(f"'{HX}'!{HXc[p]}{hxrow}")
                body = '+'.join(parts).replace('+-', '-')
                f[p] = f'=IF({c("ok")}=0,0,ROUND({body},2))'
            f['y0'] = f'=ROUND({c("open")}+{c("pre")},2)'
            f['show'] = f'=IF(AND({c("ok")}=1,{c("nz")}=1),1,0)'
            sk = f'N(INDEX({r.km("skey")},{s_}))'
            f['kd'] = f'=IF(OR({c("show")}=0,{s_}=0),"",IF({sk}>0,{sk}+{j}/1000,""))'
            f['g1'] = 0
            f['glnz'] = 0
            f['kg'] = ''
        allk = lambda k: f'${C[k]}${YD_A0}:${C[k]}${YD_LAST}'
        f['rg'] = f'=IF({c("kg")}="","",COUNTIF({allk("kg")},"<"&{c("kg")})+COUNTIF({allk("kd")},"<"&{c("kg")})+1)'
        f['rd'] = f'=IF({c("kd")}="","",COUNTIF({allk("kg")},"<"&{c("kd")})+COUNTIF({allk("kd")},"<"&{c("kd")})+1)'
        f['bm'] = f'=ROUND({c("y0")}+{c("mq")},2)'
        f['be'] = f'=ROUND({c("bm")}+{c("mdr")}-{c("mcr")},2)'
        f['mnet'] = f'=ROUND({c("mdr")}-{c("mcr")},2)'
        f['ynet'] = f'=ROUND({c("ydr")}-{c("ycr")},2)'
        f['nz'] = (f'=IF(OR(ABS({c("bm")})>=0.005,ABS({c("mdr")})>=0.005,ABS({c("mcr")})>=0.005,ABS({c("ydr")})>=0.005,'
                   f'ABS({c("ycr")})>=0.005,ABS({c("be")})>=0.005,ABS({c("y0")})>=0.005),1,0)')
        fm = {k: MONEY for k in ['open', 'y0', 'bm', 'be', 'mnet', 'ynet'] + PERIODS}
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


# ===================================================================================== 订单底稿
DG_KEYS = ['i', 'ok', 'canc', 'no', 'cus', 'mode', 'cur', 'goods', 'date_u', 'ship_e', 'post', 'shipped', 'base', 'rate', 'rev', 'cost',
           'exp', 'vout', 'gp', 'gpr', 'recv', 'left', 'depleft', 'due', 'state', 'list', 'rc']
DGc = cols_of([(k, k) for k in DG_KEYS])
DG_LAST = D0 + N_DD - 1


def build_dg(ws, r):
    C = DGc
    ws['A1'] = '订单底稿（隐藏）：每个订单到所选月末的收入、成本、费用、毛利、已收、状态；列表＝还没出货的和今年出货的'
    for k in DG_KEYS:
        head(ws, 7, C[k], k, helper=True)
    zj, dd, cg, fy = r.zj, r.dd, r.cg, r.fy
    for row in range(D0, DG_LAST + 1):
        i = row - D0 + 1
        c = lambda k: f'{C[k]}{row}'
        e = lambda k: f'INDEX({dd(k)},{i})'
        ok = c('ok')
        canc = f'{c("canc")}=1'
        f = {
            'i': i, 'ok': f'=N({e("ok")})', 'canc': f'=IF({ok}=0,0,N({e("canc")}))',
            'no': f'=IF({ok}=0,"",{e("no")}&"")', 'cus': f'=IF({ok}=0,"",{e("cus")}&"")',
            'mode': f'=IF({ok}=0,0,N({e("mode_i")}))', 'cur': f'=IF({ok}=0,0,N({e("cur_i")}))',
            'goods': f'=IF({ok}=0,"",{e("goods")}&"")',
            'date_u': f'=IF({ok}=0,0,N({e("date_u")}))', 'ship_e': f'=IF({ok}=0,0,N({e("ship_e")}))', 'post': f'=IF({ok}=0,0,N({e("post")}))',
            'shipped': f'=IF(AND({c("ship_e")}>0,{c("ship_e")}<=月末日),1,0)',
            'base': f'=IF({ok}=0,0,N({e("base_o")}))', 'rate': f'=IF({c("post")}=0,0,N({e("rate_u")}))',
            'rev': f'=IF(AND({c("post")}=1,{c("shipped")}=1),N({e("rev_c")}),0)',
            'cost': (f'=IF(OR({ok}=0,{c("mode")}=2),0,ROUND(N({e("pre_c")})+SUMIFS({cg("ex")},{cg("ord_i")},{i},{cg("ok")},1,'
                     f'{cg("date_u")},"<="&月末日),2))'),
            'exp': (f'=IF({ok}=0,0,ROUND(SUMIFS({zj("oexp")},{zj("ord_i")},{i},{zj("date_u")},"<="&月末日)'
                    f'+SUMIFS({fy("oexp")},{fy("ord_i")},{i},{fy("date_u")},"<="&月末日),2))'),
            'vout': (f'=IF({ok}=0,0,ROUND(IF(AND({c("post")}=1,{c("shipped")}=1),N({e("tz")}),0)'
                     f'+SUMIFS({cg("v6")},{cg("ord_i")},{i},{cg("date_u")},"<="&月末日),2))'),
            'gp': f'=IF(AND({c("post")}=1,{c("shipped")}=1),ROUND({c("rev")}-{c("cost")}-{c("exp")}-{c("vout")},2),"")',
            'gpr': f'=IF(OR({c("gp")}="",{c("rev")}=0),"",{c("gp")}/{c("rev")})',
            'recv': (f'=IF({ok}=0,0,ROUND(N({e("precv_u")})+SUMIFS({zj("orecv")},{zj("ord_i")},{i},{zj("date_u")},"<="&月末日),2))'),
            'left': f'=IF({ok}=0,0,ROUND(IF({canc},0,{c("base")})-{c("recv")},2))',
            'depleft': (f'=IF(OR({ok}=0,{canc},{c("mode")}=2,{c("shipped")}=1),0,MAX(0,ROUND({c("base")}*N({e("dep_u")})-{c("recv")},2)))'),
            'due': f'=IF({ok}=0,0,N({e("due_u")}))',
            'list': f'=IF(AND({ok}=1,{c("canc")}=0,{c("date_u")}<=月末日,OR({c("shipped")}=0,{c("ship_e")}>=期初日)),1,0)',
            'rc': f'=IF({c("list")}=0,"",SUM(${C["list"]}${D0}:{C["list"]}{row}))',
        }
        f['state'] = (f'=IF({ok}=0,"",IF({canc},"取消",IF({c("shipped")}=0,IF({c("depleft")}>0.005,"未出货，定金未到","未出货"),'
                      f'IF(ABS({c("left")})<=0.005,"已收清",IF({c("left")}<0,"多收了",IF(AND({c("due")}>0,{c("due")}<月末日),'
                      f'"逾期 "&(月末日-{c("due")})&" 天","已出货，未收清"))))))')
        fm = {k: MONEY for k in ('base', 'rev', 'cost', 'exp', 'vout', 'gp', 'recv', 'left', 'depleft')}
        fm.update({k: None for k in ('no', 'cus', 'goods', 'state')})
        fm.update({'rate': FXF, 'gpr': PCT, 'date_u': DATE, 'ship_e': DATE, 'due': DATE})
        for k, v in f.items():
            helper(ws, row, C[k], v, fm.get(k, INT))
    for k in DG_KEYS:
        nm(f'dg_{k}', loc(DG, C[k], D0, DG_LAST))
    ws.freeze_panes = 'E8'


# ===================================================================================== 往来底稿
WC_KEYS = ['i', 'name', 'cur', 'term', 'bo', 'b0', 'ship', 'recv', 'bM', 'kM', 'rM', 'paid', 'd0', 'd30', 'd90', 'od0', 'od30', 'od90',
           'notdue', 'last', 'list', 'rc']
WS_KEYS = ['i', 'name', 'term', 'open', 'y0', 'buy', 'pay', 'bE', 'paid', 'd0', 'd30', 'd90', 'od0', 'od30', 'od90', 'notdue', 'last',
           'list', 'rc']
WCc = cols_of([(k, k) for k in WC_KEYS])
WSc = cols_of([(k, k) for k in WS_KEYS], start=len(WC_KEYS) + 2)
WC_LAST = D0 + N_KH - 1
WS_LAST = D0 + N_GY - 1


def build_wl(ws, r):
    ws['A1'] = '往来底稿（隐藏）：左边客户（原币），右边供应商（人民币）：年初、本年、期末、账龄（这家所有的收付款先冲最早到期的）'
    zj, dd, cg, fy = r.zj, r.dd, r.cg, r.fy
    C = WCc
    for k in WC_KEYS:
        head(ws, 7, C[k], 'c_' + k, helper=True)
    for row in range(D0, WC_LAST + 1):
        j = row - D0 + 1
        hxr = HX_C0 + j - 1
        c = lambda k: f'{C[k]}{row}'
        hx = lambda k: f"'{HX}'!{HXc[k]}{hxr}"
        n = c('name')
        due = lambda x: (f'IF(AND({c("bo")}>0,开账日期-1+{c("term")}<={x}),{c("bo")},0)+SUMIFS({dd("base_o")},{dd("cus_i")},{j},'
                         f'{dd("post")},1,{dd("ship_e")},"<="&月末日,{dd("due_u")},"<="&{x})')
        f = {
            'i': j, 'name': f'=IFERROR(INDEX({r.kh("name")},{j})&"","")', 'cur': f'=N(INDEX({r.kh("cur_i")},{j}))',
            'term': f'=N(INDEX({r.kh("term_u")},{j}))', 'bo': f'=IF({n}="",0,N(INDEX({r.kh("open")},{j})))',
            'b0': f'={hx("b0")}', 'bM': f'={hx("bM")}', 'kM': f'={hx("kM")}', 'rM': f'={hx("rM")}',
            'ship': (f'=IF({n}="",0,SUMIFS({dd("base_o")},{dd("cus_i")},{j},{dd("post")},1,{dd("sym")},">="&c_y0,{dd("sym")},"<="&c_ym))'),
            'recv': f'=IF({n}="",0,-SUMIFS({zj("aro")},{zj("t2")},2,{zj("a2")},{j},{zj("ym")},">="&c_y0,{zj("ym")},"<="&c_ym))',
            'paid': f'=IF({n}="",0,MAX(0,-{c("bo")})-SUMIFS({zj("aro")},{zj("t2")},2,{zj("a2")},{j},{zj("date_u")},"<="&月末日))',
            'd0': f'=IF({n}="",0,{due("月末日")})', 'd30': f'=IF({n}="",0,{due("(月末日-30)")})', 'd90': f'=IF({n}="",0,{due("(月末日-90)")})',
            'od0': f'=ROUND(MAX(0,{c("d0")}-{c("paid")}),2)', 'od30': f'=ROUND(MAX(0,{c("d30")}-{c("paid")}),2)',
            'od90': f'=ROUND(MAX(0,{c("d90")}-{c("paid")}),2)',
            'notdue': f'=ROUND(MAX(0,{c("bM")}-{c("od0")}),2)',
            'last': (f'=IF({n}="",0,_xlfn.MAXIFS({zj("date_u")},{zj("t2")},2,{zj("a2")},{j},{zj("aro")},"<0",{zj("date_u")},"<="&月末日))'),
            'list': (f'=IF(AND({n}<>"",OR(ABS({c("b0")})>=0.005,ABS({c("ship")})>=0.005,ABS({c("recv")})>=0.005,'
                     f'ABS({c("bM")})>=0.005)),1,0)'),
            'rc': f'=IF({c("list")}=0,"",SUM(${C["list"]}${D0}:{C["list"]}{row}))',
        }
        fm = {k: MONEY for k in ('bo', 'b0', 'ship', 'recv', 'bM', 'kM', 'paid', 'd0', 'd30', 'd90', 'od0', 'od30', 'od90', 'notdue')}
        fm.update({'name': None, 'rM': FXF, 'last': DATE})
        for k, v in f.items():
            helper(ws, row, C[k], v, fm.get(k, INT))
    for k in WC_KEYS:
        nm(f'wc_{k}', loc(WL, C[k], D0, WC_LAST))
    C = WSc
    for k in WS_KEYS:
        head(ws, 7, C[k], 's_' + k, helper=True)
    for row in range(D0, WS_LAST + 1):
        j = row - D0 + 1
        ydr = YD_D0 + j - 1
        c = lambda k: f'{C[k]}{row}'
        n = c('name')
        due = lambda x: (f'IF(AND({c("open")}>0,开账日期-1+{c("term")}<={x}),{c("open")},0)'
                         f'-SUMIFS({cg("v7")},{cg("sup_i")},{j},{cg("date_u")},"<="&月末日,{cg("due")},"<="&{x})'
                         f'-SUMIFS({fy("v2")},{fy("sup_i")},{j},{fy("date_u")},"<="&月末日,{fy("due")},"<="&{x})')
        ytd = lambda ym: f',{ym},">="&c_y0,{ym},"<="&c_ym'
        f = {
            'i': j, 'name': f'=IFERROR(INDEX({r.gy("name")},{j})&"","")', 'term': f'=N(INDEX({r.gy("term_u")},{j}))',
            'open': f'=IF({n}="",0,N(INDEX({r.gy("open")},{j})))',
            'y0': f"=-'{YD}'!{YDc['y0']}{ydr}", 'bE': f"=-'{YD}'!{YDc['be']}{ydr}",
            'buy': (f'=IF({n}="",0,-SUMIFS({cg("v7")},{cg("sup_i")},{j}{ytd(cg("ym"))})-SUMIFS({fy("v2")},{fy("sup_i")},{j}{ytd(fy("ym"))}))'),
            'pay': f'=IF({n}="",0,SUMIFS({zj("v2")},{zj("t2")},3,{zj("a2")},{j}{ytd(zj("ym"))}))',
            'paid': f'=IF({n}="",0,MAX(0,-{c("open")})+SUMIFS({zj("v2")},{zj("t2")},3,{zj("a2")},{j},{zj("date_u")},"<="&月末日))',
            'd0': f'=IF({n}="",0,{due("月末日")})', 'd30': f'=IF({n}="",0,{due("(月末日-30)")})', 'd90': f'=IF({n}="",0,{due("(月末日-90)")})',
            'od0': f'=ROUND(MAX(0,{c("d0")}-{c("paid")}),2)', 'od30': f'=ROUND(MAX(0,{c("d30")}-{c("paid")}),2)',
            'od90': f'=ROUND(MAX(0,{c("d90")}-{c("paid")}),2)',
            'notdue': f'=ROUND(MAX(0,{c("bE")}-{c("od0")}),2)',
            'last': (f'=IF({n}="",0,_xlfn.MAXIFS({zj("date_u")},{zj("t2")},3,{zj("a2")},{j},{zj("v2")},">0",{zj("date_u")},"<="&月末日))'),
            'list': (f'=IF(AND({n}<>"",OR(ABS({c("y0")})>=0.005,ABS({c("buy")})>=0.005,ABS({c("pay")})>=0.005,'
                     f'ABS({c("bE")})>=0.005)),1,0)'),
            'rc': f'=IF({c("list")}=0,"",SUM(${C["list"]}${D0}:{C["list"]}{row}))',
        }
        fm = {k: MONEY for k in ('open', 'y0', 'buy', 'pay', 'bE', 'paid', 'd0', 'd30', 'd90', 'od0', 'od30', 'od90', 'notdue')}
        fm.update({'name': None, 'last': DATE})
        for k, v in f.items():
            helper(ws, row, C[k], v, fm.get(k, INT))
    for k in WS_KEYS:
        nm(f'ws_{k}', loc(WL, C[k], D0, WS_LAST))
    ws.freeze_panes = 'C8'


# ===================================================================================== 对账底稿
N_ST = 300                                 # lines on a statement
DZ_C1 = D0 + N_DD + N_ZJ - 1               # client keys: orders, then 资金台帐
DZ_S1 = D0 + N_CG + N_FY + N_ZJ - 1        # supplier keys: 采购, 费用登记, 资金台帐


def build_dz(ws, r, kdz, gdz):
    """kdz / gdz: (name cell, from cell, to cell) on the two statement sheets"""
    ws['A1'] = '对账底稿（隐藏）：客户对账单（订单出货、收款）和供应商对账单（采购、费用登记、付款）要列的行的排序键＝日期×100000＋来源行'
    zj, dd, cg, fy = r.zj, r.dd, r.cg, r.fy
    kn, kf, kt = kdz
    sn, sf, st = gdz
    items = [
        ('dz_kc', f'=IF(TRIM({kn}&"")="",IFERROR(MATCH(1,wc_rc,0),0),IFERROR(MATCH({esc(f"TRIM({kn}&{chr(34)}{chr(34)})")},wc_name,0),0))', INT),
        ('dz_k0', f'=IF(ISNUMBER({kf}),INT({kf}),期初日)', DATE),
        ('dz_k1', f'=IF(ISNUMBER({kt}),INT({kt}),月末日)', DATE),
        ('dz_ks', f'=IF(TRIM({sn}&"")="",IFERROR(MATCH(1,ws_rc,0),0),IFERROR(MATCH({esc(f"TRIM({sn}&{chr(34)}{chr(34)})")},ws_name,0),0))', INT),
        ('dz_s0', f'=IF(ISNUMBER({sf}),INT({sf}),期初日)', DATE),
        ('dz_s1', f'=IF(ISNUMBER({st}),INT({st}),月末日)', DATE),
    ]
    for i, (name, f_, fm) in enumerate(items):
        helper(ws, 2 + i, 'F', name)
        helper(ws, 2 + i, 'G', f_, fm)
        nm(name, f"'{DZ}'!$G${2 + i}")
    items2 = [
        ('dz_kopen', (f'=IF(dz_kc=0,0,ROUND(INDEX(wc_bo,dz_kc)+SUMIFS({dd("base_o")},{dd("cus_i")},dz_kc,{dd("post")},1,{dd("ship_e")},"<"&dz_k0)'
                      f'+SUMIFS({zj("aro")},{zj("t2")},2,{zj("a2")},dz_kc,{zj("date_u")},"<"&dz_k0),2))'), MONEY),
        ('dz_sopen', (f'=IF(dz_ks=0,0,ROUND(INDEX(ws_open,dz_ks)-SUMIFS({cg("v7")},{cg("sup_i")},dz_ks,{cg("date_u")},"<"&dz_s0)'
                      f'-SUMIFS({fy("v2")},{fy("sup_i")},dz_ks,{fy("date_u")},"<"&dz_s0)'
                      f'-SUMIFS({zj("v2")},{zj("t2")},3,{zj("a2")},dz_ks,{zj("date_u")},"<"&dz_s0),2))'), MONEY),
    ]
    for i, (name, f_, fm) in enumerate(items2):
        helper(ws, 2 + len(items) + i, 'F', name)
        helper(ws, 2 + len(items) + i, 'G', f_, fm)
        nm(name, f"'{DZ}'!$G${2 + len(items) + i}")
    head(ws, 7, 'A', '客户行', helper=True)
    head(ws, 7, 'B', '客户键', helper=True)
    head(ws, 7, 'C', '供应商行', helper=True)
    head(ws, 7, 'D', '供应商键', helper=True)
    # client keys: orders (i ≤ N_DD < 2000), then 资金台帐 (2000 + i)
    for k in range(N_DD + N_ZJ):
        row = D0 + k
        if k < N_DD:
            i = k + 1
            helper(ws, row, 'A', i, INT)
            d = f'INDEX({dd("ship_e")},{i})'
            helper(ws, row, 'B', (f'=IF(dz_kc=0,"",IF(AND(INDEX({dd("post")},{i})=1,INDEX({dd("cus_i")},{i})=dz_kc,{d}>=dz_k0,{d}<=dz_k1),'
                                  f'{d}*100000+{i},""))'), '0')
        else:
            i = k - N_DD + 1
            helper(ws, row, 'A', 2000 + i, INT)
            d = f'INDEX({zj("date_u")},{i})'
            helper(ws, row, 'B', (f'=IF(dz_kc=0,"",IF(AND(INDEX({zj("t2")},{i})=2,INDEX({zj("a2")},{i})=dz_kc,{d}>=dz_k0,{d}<=dz_k1),'
                                  f'{d}*100000+{2000 + i},""))'), '0')
    # supplier keys: 采购 (i ≤ N_CG < 4000), 费用登记 (4000 + i), 资金台帐 (6000 + i)
    for k in range(N_CG + N_FY + N_ZJ):
        row = D0 + k
        if k < N_CG:
            i = k + 1
            off, d, cond = i, f'INDEX({cg("date_u")},{i})', f'INDEX({cg("ok")},{i})=1,INDEX({cg("sup_i")},{i})=dz_ks'
        elif k < N_CG + N_FY:
            i = k - N_CG + 1
            off, d, cond = 4000 + i, f'INDEX({fy("date_u")},{i})', f'INDEX({fy("ok")},{i})=1,INDEX({fy("sup_i")},{i})=dz_ks'
        else:
            i = k - N_CG - N_FY + 1
            off, d, cond = 6000 + i, f'INDEX({zj("date_u")},{i})', f'INDEX({zj("t2")},{i})=3,INDEX({zj("a2")},{i})=dz_ks'
        helper(ws, row, 'C', off, INT)
        helper(ws, row, 'D', f'=IF(dz_ks=0,"",IF(AND({cond},{d}>=dz_s0,{d}<=dz_s1),{d}*100000+{off},""))', '0')
    nm('dz_kkey', loc(DZ, 'B', D0, DZ_C1))
    nm('dz_skey', loc(DZ, 'D', D0, DZ_S1))
    for c in 'ABCDFG':
        ws.column_dimensions[c].width = 14
