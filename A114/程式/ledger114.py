"""Report book, hidden 底稿 (part 1): 站点参数 + 站点底稿, 站点矩阵, 月度底稿.

站点底稿: 站点信息一行对一行。左边是参数（有效、合作方式、房东、分成比例、每月租金、起止月序、合并账单组、有没有资金台帐／资产／电费账单／
  其他售电的行…，只看录入本，不看矩阵）；右边是首页 F4 选的期间（本月／本年累计／开账以来）每个站点的利润表每一行、电量、开账以来净利润。
站点矩阵: 站点 × 月（N_ST × N_MON 行，第 (k, i) 行＝D0 + (k−1)×N_MON + i − 1，跟订单本【订单汇总】② 同一行）：订单本的电量、订单数、
  电费实收、服务费实收、总费用照抄（o*），加上其他售电；枪数、尖峰平谷电量、充电总时长、可用枪时（照抄）；电费账单（直接的＋合并账单按那个月
  平台电量分的）的电量、电费和五段电量；场地租金、场地分成、折旧摊销（计入营业成本／管理／销售）、处置损益、资金台帐的费用收入（净利润用，
  再按单站盈利趋势分五组）；每个月的营业收入、毛利；每一栏再往下累计（c_*），站点底稿、站点经营分析按累计相减取期间。
月度底稿: 开账起 N_MON 个月一行（全公司）：订单本每个月的合计（含对不上站点的）、其他售电、电费账单、场地费、折旧摊销、资金台帐的利润表项目，
  利润表每一行，净利润和平台收入的累计。"""
from rbase114 import *
from order114 import SC as OB_SC, MC as OB_MC, m_row as ob_m_row, s_row as ob_s_row

assert OD0 == D0


def mrow(k, i):
    return D0 + (k - 1) * N_MON + i - 1


# ===================================================================== 站点底稿（参数＋期间）
PARAMS = ['k', 'ok', 'name', 'mtext', 'mi', 'owner', 'own', 'rate', 'renty', 'mrent', 'smi', 'emi', 'bi', 'grp', 'gn', 'hzj', 'hzc',
          'hsd', 'hgj', 'inv', 'kw', 'piles', 'done', 'start', 'kind', 'r0', 's0']
TOUK = ['k1', 'k2', 'k3', 'k4']                       # 平台四段电量
BILLK = ['b1', 'b2', 'b3', 'b4', 'b5']               # 电费单五段电量（直接的＋合并账单分的）
PB = (['kwh', 'ord', 'kb', 're', 'rs', 'ce', 'rent', 'shr', 'd1', 'd2', 'd3', 'gain'] + TOUK + ['hrs', 'ghrs'] + BILLK)   # 期间取累计相减的
PZ = [f'z{g}' for g in range(1, 11)]                                                     # 资金台帐（站点、利润表项目）
PL_D = [k for k, _ in PL_LINES if k not in PB]                                          # 利润表其他各行（ro、cd、co…、np）
DKEYS = PARAMS + [f'p_{b}' for b in PB + PZ] + [f'p_{x}' for x in PL_D] + ['c_np', 'c_kwh', 'c_lease', 'c_paid', 'ab', 'act', 'cnt']
DC_ = cols_of([(k, k) for k in DKEYS])
assert len(set(DKEYS)) == len(DKEYS), [k for k in DKEYS if DKEYS.count(k) > 1]


def P(k, key):
    """the 站点底稿 parameter cell of station k (direct reference: the matrix rows read their station's parameters)"""
    return f"'{ZDD}'!${DC_[key]}${D0 + k - 1}"


def build_zdd(ws, r):
    ws['A1'] = ('站点底稿（隐藏）：站点信息一行对一行：参数（只看录入本）；首页 F4 选的期间每个站点的利润表每一行、电量、购电量，开账以来净利润、'
                '计提的场地费、已付房东的钱')
    for k in DKEYS:
        head(ws, 5, DC_[k], k, helper=True)
    Z = lambda key, er: r.cell(ZD, ZDc[key], er)
    for k in range(1, N_ST + 1):
        rr = D0 + k - 1
        er = R0 + k - 1
        c = lambda key: f'{DC_[key]}{rr}'
        ok = c('ok')
        g0 = lambda body: f'=IF({ok}=0,0,{body})'
        f = {
            'k': k,
            'ok': f'=N({Z("ok", er)})',
            'name': f'=IF({ok}=0,"",{Z("name", er)}&"")',
            'mtext': f'=IF({ok}=0,"",TRIM({Z("mode", er)}&""))',
            'mi': g0(f'N({Z("mode_i", er)})'),
            'owner': f'=IF({ok}=0,"",TRIM({Z("owner", er)}&""))',
            'own': g0(f'N({Z("own_i", er)})'),
            'rate': g0(f'N({Z("rate_u", er)})'),
            'renty': g0(f'IF(ISNUMBER({Z("rent", er)}),{Z("rent", er)},0)'),
            'mrent': g0(f'N({Z("mrent", er)})'),
            'smi': g0(f'N({Z("s_mi", er)})'),
            'emi': g0(f'N({Z("e_mi", er)})'),
            'bi': g0(f'MAX(1,N({Z("base_i", er)}))'),
            'grp': g0(f'N({Z("grpf", er)})'),
            'hzj': g0(f'IF(COUNTIFS({r.zj("stk")},">="&{k * 100000},{r.zj("stk")},"<"&{(k + 1) * 100000})>0,1,0)'),
            'hzc': g0(f'IF(COUNTIFS({r.zc("st_i")},{k},{r.zc("ok")},1)>0,1,0)'),
            'hsd': g0(f'IF(COUNTIFS({r.sd("stk")},">"&{k * 1000},{r.sd("stk")},"<"&{(k + 1) * 1000})>0,1,0)'),
            'hgj': g0(f'IF(COUNTIFS({r.gj("stk")},">"&{k * 1000},{r.gj("stk")},"<"&{(k + 1) * 1000})>0,1,0)'),
            'inv': g0(f'N({Z("inv", er)})'),
            'kw': g0(f'N({Z("kw_u", er)})'),
            'piles': g0(f'IF(ISNUMBER({Z("piles", er)}),{Z("piles", er)},0)'),
            'done': g0(f'N({Z("done_u", er)})'),
            'start': g0(f'N({Z("start_u", er)})'),
            'kind': f'=IF({ok}=0,"",IF(N({Z("kind_i", er)})=2,"{ST_KINDS[1]}","{ST_KINDS[0]}"))',
            'r0': (k - 1) * N_MON,
            # 开始运营的月份：竣工那个月（开账以前竣工的＝1）；没填竣工日期＝第一个有电量的月份
            's0': (f'=IF({ok}=0,0,IF(N({Z("done_u", er)})>0,MAX(1,(YEAR({Z("done_u", er)})-YEAR(开账日期))*12+MONTH({Z("done_u", er)})'
                   f'-MONTH(开账日期)+1),IFERROR(_xlfn.MINIFS(zdm_i,zdm_k,{k},zdm_kwh,">0"),0)))'),
        }
        f['gn'] = f'=IF({c("grp")}=0,0,COUNTIF(${DC_["grp"]}${D0}:${DC_["grp"]}${D0 + N_ST - 1},{c("grp")}))'
        live = f'OR({ok}=0,段止<段起)'
        for b in PB:
            cb = f'zdm_c_{b}'
            f[f'p_{b}'] = (f'=IF({live},0,INDEX({cb},{c("r0")}+段止)-IF(段起>1,INDEX({cb},{c("r0")}+段起-1),0))')
        for g in range(1, 11):
            lo, hi = f'(({k * 100 + g})*1000+段起)', f'(({k * 100 + g})*1000+段止)'
            f[f'p_z{g}'] = (f'=IF(OR({live},{c("hzj")}=0),0,SUMIFS({r.zj("amt")},{r.zj("stk")},">="&{lo},{r.zj("stk")},"<="&{hi}))')
        pv = {x: c(f'p_{x}') for x in PB + PZ}
        for line, parts in PL_PARTS.items():
            if line in PB:
                continue
            f[f'p_{line}'] = '=' + '+'.join(pv[x] for x in parts)
        cur = {x: c(f'p_{x}') for x, _ in PL_LINES}
        for line, expr in PL_SUB.items():
            f[f'p_{line}'] = '=' + expr.format(**cur)
        endc = lambda name: f'IF(OR({ok}=0,末序<1),0,INDEX({name},{c("r0")}+末序))'
        f['c_np'] = '=' + endc('zdm_c_np')
        f['c_kwh'] = '=' + endc('zdm_c_kwh')
        f['c_lease'] = f'={endc("zdm_c_rent")}+{endc("zdm_c_shr")}'
        f['c_paid'] = g0(f'-SUMIFS({r.zj("net")},{r.zj("lk")},{k},{upto(r.zj("mi"), "末序")})')
        f['ab'] = f'=IF({ok}=0,0,CHOOSE(报_分摊方式码,0,MAX(0,{c("p_re")}+{c("p_rs")}),MAX(0,{c("p_kwh")})))'
        f['act'] = f'=IF({ok}=1,1,0)'
        f['cnt'] = f'={"0" if k == 1 else DC_["cnt"] + str(rr - 1)}+{c("act")}'
        assert set(f) == set(DKEYS), set(DKEYS) ^ set(f)
        for key, v in f.items():
            fmt = (None if key in ('name', 'mtext', 'owner', 'kind') else
                   INT if key in ('k', 'ok', 'mi', 'own', 'smi', 'emi', 'bi', 'grp', 'gn', 'hzj', 'hzc', 'hsd', 'hgj', 'piles', 'r0', 'act',
                                  'cnt', 's0') else
                   DATE if key in ('done', 'start') else '0.0000' if key == 'rate' else
                   KWH if key in ('p_kwh', 'p_kb', 'c_kwh', 'kw') or key[2:] in TOUK + BILLK else HRS if key in ('p_hrs', 'p_ghrs') else
                   INT if key == 'p_ord' else MONEY)
            helper(ws, rr, DC_[key], v, fmt)
    for key in DKEYS:
        nm(f'zdd_{key}', loc(ws.title, DC_[key], D0, D0 + N_ST - 1))


# ===================================================================== 站点矩阵（站点 × 月）
MIRROR = {'okwh': 'kwh', 'oord': 'n', 'ore': 're', 'ors': 'rs', 'otot': 'tot'}      # 订单本【订单汇总】② 的栏
OPLAT = ['guns'] + TOUK + ['hrs', 'ghrs']                                          # 订单本照抄（没有其他售电的部分）
ZG = ['zv', 'zo', 'zf', 'zr', 'zc']             # 资金台帐填了站点的费用收入（净额）按 layout114.TG 分五组
MBASE = ['kwh', 'ord', 'kb', 'kwhb', 're', 'rs', 'tot', 'ce', 'rent', 'shr', 'd1', 'd2', 'd3', 'gain', 'zn'] + OPLAT + BILLK + ZG
MCUM = PB + ['np', 'mrev', 'mgp']
MKEYS_ = ['k', 'i', 'g', 'grp', 'own'] + list(MIRROR) + MBASE + ['lease', 'np', 'mrev', 'mgp'] + [f'c_{x}' for x in MCUM]
MXC = cols_of([(k, k) for k in MKEYS_])


def build_zdm(ws, r):
    ws['A1'] = (f'站点矩阵（隐藏）：站点 × 月（{N_ST} 个站点 × {N_MON} 个月，跟订单本订单汇总 ② 同一行）：订单本照抄（o*）＋其他售电、电费账单（合并账单按'
                '平台电量分）、场地租金、分成、折旧摊销、处置损益、资金台帐费用收入（zn），再往下累计（c_*）')
    for k in MKEYS_:
        head(ws, 5, MXC[k], k, helper=True)
    n1 = D0 + N_ST * N_MON - 1
    for k in range(1, N_ST + 1):
        for i in range(1, N_MON + 1):
            rr = mrow(k, i)
            c = lambda key: f'{MXC[key]}{rr}'
            p = lambda key: P(k, key)
            g = c('g')
            key_ = k * 1000 + i
            f = {'k': k, 'i': i, 'g': f'=IF(AND({p("ok")}=1,{i}<=最后月序号),1,0)', 'grp': f'={p("grp")}', 'own': f'={p("own")}'}
            orow = ob_s_row(k, i)
            assert orow == rr
            for mk, src in MIRROR.items():
                cell = r.ocell(OH, OB_SC[src], orow)
                f[mk] = f'=N({cell})'
            sd_ = lambda col_: f'IF({p("hsd")}=0,0,SUMIF({r.sd("stk")},{key_},{r.sd(col_)}))'
            f['kwh'] = f'=IF({g}=0,0,{c("okwh")}+{sd_("kwh")})'
            f['ord'] = f'=IF({g}=0,0,{c("oord")})'
            f['re'] = f'=IF({g}=0,0,{c("ore")}+{sd_("re")})'
            f['rs'] = f'=IF({g}=0,0,{c("ors")}+{sd_("rs")})'
            f['tot'] = f'=IF({g}=0,0,{c("otot")}+{sd_("amt")})'
            gsum = f'SUMIFS(zdm_kwh,zdm_grp,{c("grp")},zdm_i,{i})'
            w = f'IF({gsum}>0.0005,{c("kwh")}/{gsum},1/MAX(1,{p("gn")}))'
            gpart = lambda col_: f'IF({c("grp")}=0,0,SUMIFS({r.gj(col_)},{r.gj("gk")},{c("grp")},{r.gj("mi")},{i})*{w})'
            direct = lambda col_: f'IF({p("hgj")}=0,0,SUMIF({r.gj("stk")},{key_},{r.gj(col_)}))'
            f['ce'] = f'=IF({g}=0,0,{direct("amt")}+{gpart("amt")})'
            f['kb'] = f'=IF({g}=0,0,{direct("kwh")}+{gpart("kwh")})'
            f['kwhb'] = f'=IF({c("kb")}>0.005,{c("kwh")},0)'          # 那个月有电费账单才算的充电量（线损率用）
            for j, bk in enumerate(BILLK, 1):
                f[bk] = f'=IF({g}=0,0,{direct(f"j{j}")}+{gpart(f"j{j}")})'
            for x in OPLAT:
                f[x] = f'=IF({g}=0,0,N({r.ocell(OH, OB_SC[x], orow)}))'
            f['rent'] = (f'=IF(AND({g}=1,{p("mrent")}>0,{p("smi")}>0,{i}>={p("smi")},{i}<={p("emi")}),{p("mrent")},0)')
            f['shr'] = (f'=IF(AND({g}=1,{p("mi")}=2,{p("rate")}>0,{i}>=MAX(1,{p("smi")}),{i}<={p("emi")}),'
                        f'{p("rate")}*IF({p("bi")}=1,{c("rs")},{c("tot")}),0)')
            zc = r.zc
            for pl in (1, 2, 3):
                f[f'd{pl}'] = (f'=IF(OR({g}=0,{p("hzc")}=0),0,SUMIFS({zc("mdep")},{zc("st_i")},{k},{zc("pl_i")},{pl},{zc("ok")},1,'
                               f'{zc("s1")},"<="&{i},{zc("end")},">="&{i})+SUMIFS({zc("adj")},{zc("st_i")},{k},{zc("pl_i")},{pl},{zc("ok")},1,'
                               f'{zc("adjm")},{i}))')
            f['gain'] = f'=IF(OR({g}=0,{p("hzc")}=0),0,SUMIFS({zc("gain")},{zc("st_i")},{k},{zc("gk")},{i}))'
            f['zn'] = f'=IF(OR({g}=0,{p("hzj")}=0),0,SUMIF({r.zj("smk")},{key_},{r.zj("net")}))'
            for t, zg in enumerate(ZG, 1):
                f[zg] = f'=IF(OR({g}=0,{p("hzj")}=0),0,SUMIF({r.zj("stg")},{(k * 10 + t) * 1000 + i},{r.zj("net")}))'
            f['lease'] = f'={c("rent")}+{c("shr")}'
            f['np'] = (f'={c("re")}+{c("rs")}-{c("ce")}-{c("rent")}-{c("shr")}-{c("d1")}-{c("d2")}-{c("d3")}+{c("gain")}+{c("zn")}')
            f['mrev'] = f'={c("re")}+{c("rs")}+{c("zr")}'
            f['mgp'] = f'={c("mrev")}-{c("ce")}-{c("rent")}-{c("shr")}-{c("d1")}+{c("zc")}'
            for x in MCUM:
                f[f'c_{x}'] = f'={c(x)}' if i == 1 else f'={MXC["c_" + x]}{rr - 1}+{c(x)}'
            assert set(f) == set(MKEYS_), set(MKEYS_) ^ set(f)
            for key, v in f.items():
                fmt = (INT if key in ('k', 'i', 'g', 'grp', 'own', 'oord', 'ord', 'c_ord', 'guns') else
                       KWH if key.replace('c_', '') in ['okwh', 'kwh', 'kb', 'kwhb'] + TOUK + BILLK else
                       HRS if key.replace('c_', '') in ('hrs', 'ghrs') else MONEY)
                helper(ws, rr, MXC[key], v, fmt)
    for key in MKEYS_:
        nm(f'zdm_{key}', loc(ws.title, MXC[key], D0, n1))


# ===================================================================== 月度底稿（全公司）
OMIR = {'ohas': 'has', 'omd': 'md', 'okwh': 'kwh', 'oord': 'n', 'otot': 'tot', 'ufe': 'u_fe', 'ufs': 'u_fs', 'utot': 'u_tot',
        'ukwh': 'u_kwh', 'un': 'u_n', 'uro': 'u_rows'}
YKEYS = (['m', 'md', 'me'] + list(OMIR) + ['ome', 'mre', 'mrs', 'rsu', 'reu', 'sre', 'srs', 'skwh', 'samt', 'kb', 'ce', 'rent', 'shr', 'd1', 'd2',
                                      'd3', 'gain'] + [f'z{g}' for g in range(1, 11)]
         + ['re', 'rs', 'ro', 'rev', 'cd', 'co', 'cogs', 'gp', 'et', 'es', 'ea', 'ef', 'op', 'o1', 'o2', 'o3', 'o5', 'pbt', 'it', 'np', 'cnp',
            'kwh', 'ord', 'tot', 'ptot', 'cptot', 'stkwh', 'sttot', 'stkb', 'stkwhb'])
YC = cols_of([(k, k) for k in YKEYS])
assert len(set(YKEYS)) == len(YKEYS)


def build_ydd(ws, r):
    ws['A1'] = (f'月度底稿（隐藏）：开账起 {N_MON} 个月一行（全公司）：订单本每个月的合计（含对不上站点的）、其他售电、电费账单、场地费、折旧摊销、'
                '资金台帐的利润表项目，利润表每一行')
    for k in YKEYS:
        head(ws, 5, YC[k], k, helper=True)
    r1 = D0 + N_MON - 1
    for m in range(1, N_MON + 1):
        rr = D0 + m - 1
        Y = lambda k: f'{YC[k]}{rr}'
        orow = ob_m_row(m)
        f = {'m': m, 'md': f'=DATE(YEAR(开账日期),MONTH(开账日期)+{m - 1},1)', 'me': f'=DATE(YEAR(开账日期),MONTH(开账日期)+{m},0)'}
        for k, src in OMIR.items():
            f[k] = f'=N({r.ocell(OH, OB_MC[src], orow)})'
        f['ome'] = f'=IF({Y("ohas")}=1,EOMONTH({Y("omd")},0),0)'
        f['mre'] = f'=SUMIF(zdm_i,{m},zdm_ore)'
        f['mrs'] = f'=SUMIF(zdm_i,{m},zdm_ors)'
        disc = f'MAX(0,{Y("ufe")}+{Y("ufs")}-{Y("utot")})'
        f['rsu'] = f'=MAX(0,MIN({Y("utot")},ROUND({Y("ufs")}-{disc},2)))'
        f['reu'] = f'=ROUND({Y("utot")}-{Y("rsu")},2)'
        for k, src in (('sre', 're'), ('srs', 'rs'), ('skwh', 'kwh'), ('samt', 'amt')):
            f[k] = f'=SUMIF({r.sd("mi")},{m},{r.sd(src)})'
        f['kb'] = f'=SUMIF({r.gj("mi")},{m},{r.gj("kwh")})'
        f['ce'] = f'=SUMIF({r.gj("mi")},{m},{r.gj("amt")})'
        f['rent'] = f'=SUMIF(zdm_i,{m},zdm_rent)'
        f['shr'] = f'=SUMIF(zdm_i,{m},zdm_shr)'
        zc = r.zc
        for pl in (1, 2, 3):
            f[f'd{pl}'] = (f'=IF({m}>最后月序号,0,SUMIFS({zc("mdep")},{zc("pl_i")},{pl},{zc("ok")},1,{zc("s1")},"<="&{m},{zc("end")},">="&{m})'
                           f'+SUMIFS({zc("adj")},{zc("pl_i")},{pl},{zc("ok")},1,{zc("adjm")},{m}))')
        f['gain'] = f'=SUMIF({zc("gk")},{m},{zc("gain")})'
        for gs in range(1, 11):
            f[f'z{gs}'] = f'=SUMIF({r.zj("k")},{gs * 1000 + m},{r.zj("amt")})'
        f['re'] = f'={Y("mre")}+{Y("reu")}+{Y("sre")}'
        f['rs'] = f'={Y("mrs")}+{Y("rsu")}+{Y("srs")}'
        cur = {'re': Y('re'), 'rs': Y('rs'), 'ce': Y('ce'), 'rent': Y('rent'), 'shr': Y('shr')}
        for line, parts in PL_PARTS.items():
            if line in cur:
                continue
            f[line] = '=' + '+'.join(Y(x) for x in parts)
            cur[line] = Y(line)
        for line, expr in PL_SUB.items():
            cur[line] = Y(line)
        for line, expr in PL_SUB.items():
            f[line] = '=' + expr.format(**cur)
        f['cnp'] = f'={Y("np")}' + (f'+{YC["cnp"]}{rr - 1}' if m > 1 else '')
        f['kwh'] = f'={Y("okwh")}+{Y("skwh")}'
        f['ord'] = f'={Y("oord")}'
        f['tot'] = f'={Y("otot")}+{Y("samt")}'
        f['ptot'] = f'={Y("otot")}'
        f['cptot'] = f'={Y("ptot")}' + (f'+{YC["cptot"]}{rr - 1}' if m > 1 else '')
        f['stkwh'] = f'=SUMIF(zdm_i,{m},zdm_kwh)'
        f['sttot'] = f'=SUMIF(zdm_i,{m},zdm_tot)'
        f['stkb'] = f'=SUMIF(zdm_i,{m},zdm_kb)'               # 站点的购电量（不含公共的电费账单）
        f['stkwhb'] = f'=SUMIF(zdm_i,{m},zdm_kwhb)'           # 那个月有电费账单的站点的充电量（电损率用）
        assert set(f) == set(YKEYS), set(YKEYS) ^ set(f)
        for k, v in f.items():
            fmt = (INT if k in ('m', 'ohas', 'oord', 'un', 'uro', 'ord') else MONTH_CN if k in ('md', 'omd') else DATE if k in ('ome', 'me') else
                   KWH if k in ('okwh', 'ukwh', 'skwh', 'kb', 'kwh', 'stkwh', 'stkb', 'stkwhb') else MONEY)
            helper(ws, rr, YC[k], v, fmt)
    for k in YKEYS:
        nm(f'ydd_{k}', loc(ws.title, YC[k], D0, r1))
