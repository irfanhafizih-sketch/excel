"""商砼 report book, hidden 底稿 sheets (part 1).
配比底稿: 上面每个强度等级一行：每方材料用量（配合比的本地副本）、开账起每个月的发货方量（V 区）、每个月的单方理论材料成本（U 区：
  Σ 用量÷每单位公斤×那个材料那个月的加权单价）；下面每个材料栏一行：是哪个材料、每单位几公斤、每个月的理论消耗（Σ 方量×用量÷每单位公斤）。
物料底稿: A 区＝每个材料一行：期初、年初、月初、月末的数量金额，本月、本年的采购、理论消耗、盘亏；C 区＝每个材料开账起 N_MON 个月的
  月度一次加权平均：单价＝(月初金额＋本月采购金额)÷(月初数量＋本月采购数量)（数量 ≤ 0 按本月采购单价，再没有沿用上个月的），
  理论消耗、盘亏的成本＝数量×单价（不四舍五入），盘了的月份 盘亏＝月初＋采购－理论－实盘，月末＝实盘。
发货底稿: 发货汇总一行对一行：理论材料成本＝发货方量×那个等级那个月的单方材料成本；盘亏按理论材料成本分，生产按发货方量分，运输按方公里
  （或方量）分，泵送按泵送方量分（那个月的费用池÷那个月的合计×这一行的）。
月度底稿: 开账起 N_MON 个月一行：收入、方量、材料、5 个成本中心×6 个性质、项目直接费用、费用池、分出去的和没分出去的、利润表每一行。
折旧、摊销、费用登记的摊销只算到最后记录那个月（以后的月份不先算）。"""
from rbasest import *

# ===================================================================== 配比底稿
PK0 = 4                                  # column D: kg of slot 1 (D..K)
PV0 = PK0 + N_MIX + 1                    # V 区 month 1
PU0 = PV0 + N_MON + 1                    # U 区 month 1
PS0 = D0 + N_PR + 2                      # slot rows (8)


def pcol(base, m):
    return CL(base + m - 1)


def build_pbd(ws, r):
    ws['A1'] = (f'配比底稿（隐藏）：上面每个强度等级一行（每方用量、开账起 {N_MON} 个月的发货方量 V、单方理论材料成本 U）；'
                f'下面第 {PS0} 行起每个材料栏一行（材料序、每单位公斤、每个月的理论消耗）')
    head(ws, 5, 'A', '等级', helper=True)
    head(ws, 5, 'B', '有效', helper=True)
    head(ws, 5, 'C', '名称', helper=True)
    for s in range(1, N_MIX + 1):
        head(ws, 5, CL(PK0 + s - 1), f'用量{s}', helper=True)
    for m in range(1, N_MON + 1):
        helper(ws, 5, pcol(PV0, m), m, INT)
        helper(ws, 5, pcol(PU0, m), m, INT)
    helper(ws, 4, pcol(PV0, 1), 'V：发货方量（月序）')
    helper(ws, 4, pcol(PU0, 1), 'U：单方理论材料成本（月序）')
    jcol, kcol = 'B', 'C'
    for g in range(1, N_PR + 1):
        rr = D0 + g - 1
        er = R0 + g - 1
        helper(ws, rr, 'A', g, INT)
        helper(ws, rr, 'B', f'=N({r.cell(PB, PBc["ok"], er)})', INT)
        helper(ws, rr, 'C', f'=IF($B{rr}=0,"",{r.cell(PB, PBc["name"], er)}&"")', GEN)
        for s in range(1, N_MIX + 1):
            helper(ws, rr, CL(PK0 + s - 1), f'=IF($B{rr}=0,0,N({r.cell(PB, PBc["m" + str(s)], er)}))', '0.##')
        for m in range(1, N_MON + 1):
            helper(ws, rr, pcol(PV0, m), f'=IF(OR($B{rr}=0,{m}>最后月序号),0,SUMIF(fhd_pkm,{g * 100 + m},fhd_vol))', VOLN)
            terms = []
            for s in range(1, N_MIX + 1):
                sr = PS0 + s - 1
                k = f'{CL(PK0 + s - 1)}{rr}'
                terms.append(f'IF(${jcol}${sr}>0,{k}/${kcol}${sr}*INDEX(wld_ru,(${jcol}${sr}-1)*{N_MON}+{m}),0)')
            helper(ws, rr, pcol(PU0, m), f'=IF($B{rr}=0,0,{"+".join(terms)})', UNIT)
    head(ws, PS0 - 1, 'A', '材料栏', helper=True)
    head(ws, PS0 - 1, 'B', '材料序', helper=True)
    head(ws, PS0 - 1, 'C', '每单位公斤', helper=True)
    head(ws, PS0 - 1, 'D', '填了名称', helper=True)
    g0, g1 = D0, D0 + N_PR - 1
    for s in range(1, N_MIX + 1):
        sr = PS0 + s - 1
        kc = CL(PK0 + s - 1)
        helper(ws, sr, 'A', s, INT)
        helper(ws, sr, 'B', f'=N({r.cell(PB, PBc["m" + str(s)], PB_IDX)})', INT)
        helper(ws, sr, 'C', f'=IF($B{sr}>0,N(INDEX({r.ml("kg")},$B{sr})),0)', '0.###')
        hdr = r.cell(PB, PBc['m' + str(s)], 3)
        helper(ws, sr, 'D', f'=IF(AND(TRIM({hdr}&"")<>"",TRIM({hdr}&"")<>"水"),1,0)', INT)
        for m in range(1, N_MON + 1):
            vc = pcol(PV0, m)
            helper(ws, sr, vc, f'=IF(OR($B{sr}=0,$C{sr}<=0),0,SUMPRODUCT(${vc}${g0}:${vc}${g1},${kc}${g0}:${kc}${g1})/$C{sr})', '#,##0.000')
    ya, yk = CL(PU0 + N_MON + 1), CL(PU0 + N_MON + 2)
    head(ws, 5, ya, '本年有方量', helper=True)
    head(ws, 5, yk, '累计', helper=True)
    for g in range(1, N_PR + 1):
        rr = D0 + g - 1
        vrow = f'${pcol(PV0, 1)}{rr}:${pcol(PV0, N_MON)}{rr}'
        helper(ws, rr, ya, f'=IF(AND($B{rr}=1,SUMIFS({vrow},pbd_hdr,">="&年起序,pbd_hdr,"<="&末序)<>0),1,0)', INT)
        helper(ws, rr, yk, f'={"0" if g == 1 else yk + str(rr - 1)}+{ya}{rr}', INT)
    nm('pbd_act', loc(ws.title, ya, g0, g1))
    nm('pbd_kk', loc(ws.title, yk, g0, g1))
    nm('pbd_U', f"'{ws.title}'!${pcol(PU0, 1)}${g0}:${pcol(PU0, N_MON)}${g1}")
    nm('pbd_V', f"'{ws.title}'!${pcol(PV0, 1)}${g0}:${pcol(PV0, N_MON)}${g1}")
    nm('pbd_hdr', f"'{ws.title}'!${pcol(PV0, 1)}$5:${pcol(PV0, N_MON)}$5")
    nm('pbd_js', f"'{ws.title}'!$B${PS0}:$B${PS0 + N_MIX - 1}")
    nm('pbd_hn', f"'{ws.title}'!$D${PS0}:$D${PS0 + N_MIX - 1}")
    nm('pbd_ok', loc(ws.title, 'B', g0, g1))
    nm('pbd_name', loc(ws.title, 'C', g0, g1))
    ROWS['pbd'] = dict(PK0=PK0, PV0=PV0, PU0=PU0, PS0=PS0)


# ===================================================================== 物料底稿
MB_SPEC = [('j', '材料'), ('ok', '有效'), ('name', '名称'), ('unit', '单位'), ('cat_i', '类别'), ('oq', '期初数量'), ('oa', '期初金额'),
           ('qs', '年初数量'), ('as', '年初金额'), ('qb', '月初数量'), ('ab', '月初金额'), ('qe', '月末数量'), ('ae', '月末金额'),
           ('pq', '本月采购数量'), ('pa', '本月采购金额'), ('tq', '本月理论消耗'), ('tc', '本月理论成本'), ('lq', '本月盘亏'), ('lc', '本月盘亏成本'),
           ('pqy', '本年采购数量'), ('pay', '本年采购金额'), ('tqy', '本年理论消耗'), ('tcy', '本年理论成本'), ('lqy', '本年盘亏'),
           ('lcy', '本年盘亏成本'), ('ue', '月末单价'), ('ub', '本月单价'), ('nc', '没单价的月'), ('hcm', '本月盘了'), ('act', '列'), ('kk', '累计')]
MB = cols_of(MB_SPEC)
MR_SPEC = [('rj', '材料'), ('rm', '月序'), ('pk', '键'), ('g', '要算'), ('q0', '月初数量'), ('a0', '月初金额'), ('qp', '采购数量'),
           ('ap', '采购金额'), ('qt', '理论消耗'), ('hc', '盘了'), ('cnt', '实盘'), ('u', '加权单价'), ('ct', '理论成本'), ('ql', '盘亏数量'),
           ('cl', '盘亏成本'), ('q1', '月末数量'), ('a1', '月末金额'), ('nc', '没单价')]
MR = cols_of(MR_SPEC, start=len(MB_SPEC) + 2)
MR_N = N_ML * N_MON


def mr_row(j, m):
    return D0 + (j - 1) * N_MON + (m - 1)


def build_wld(ws, r):
    ws['A1'] = (f'物料底稿（隐藏）：A 区＝每个材料一行（期初、年初、月初、月末，本月、本年的采购、理论消耗、盘亏）；C 区＝每个材料开账起 {N_MON} 个月的'
                '月度一次加权平均')
    for k, h in MB_SPEC:
        head(ws, 5, MB[k], h, helper=True)
    for k, h in MR_SPEC:
        head(ws, 5, MR[k], h, helper=True)
    rf = lambda k: loc(ws.title, MR[k], D0, D0 + MR_N - 1)
    for j in range(1, N_ML + 1):
        rr = D0 + j - 1
        c = lambda x: f'{MB[x]}{rr}'
        ok = c('ok')
        at = lambda col_, X: f'IF({ok}=0,0,IF({X}=0,{c("o" + col_)},INDEX({rf(col_ + "1")},{(j - 1) * N_MON}+{X})))'
        mon_ = lambda col_: f'IF(OR({ok}=0,本月序<1),0,INDEX({rf(col_)},{(j - 1) * N_MON}+本月序))'
        yr = lambda col_: f'IF({ok}=0,0,SUMIFS({rf(col_)},{rf("rj")},{j},{mrange(rf("rm"), "年起序", "末序")}))'
        f = {
            'j': j,
            'ok': f'=N(INDEX({r.ml("ok")},{j}))',
            'name': f'=IF({ok}=0,"",INDEX({r.ml("name")},{j})&"")',
            'unit': f'=IF({ok}=0,"",IF(TRIM(INDEX({r.ml("unit")},{j})&"")="","吨",TRIM(INDEX({r.ml("unit")},{j})&"")))',
            'cat_i': f'=IF({ok}=0,0,N(INDEX({r.ml("cat_i")},{j})))',
            'oq': f'=IF({ok}=0,0,N(INDEX({r.ml("q0")},{j})))',
            'oa': f'=IF({ok}=0,0,N(INDEX({r.ml("a0")},{j})))',
            'qs': '=' + at('q', '初序'), 'as': '=' + at('a', '初序'),
            'qb': '=' + at('q', '月初序'), 'ab': '=' + at('a', '月初序'),
            'qe': '=' + at('q', '末序'), 'ae': '=' + at('a', '末序'),
            'pq': '=' + mon_('qp'), 'pa': '=' + mon_('ap'), 'tq': '=' + mon_('qt'), 'tc': '=' + mon_('ct'),
            'lq': '=' + mon_('ql'), 'lc': '=' + mon_('cl'),
            'pqy': '=' + yr('qp'), 'pay': '=' + yr('ap'), 'tqy': '=' + yr('qt'), 'tcy': '=' + yr('ct'), 'lqy': '=' + yr('ql'),
            'lcy': '=' + yr('cl'),
            'ue': f'=IF(ABS({c("qe")})<0.000001,"",{c("ae")}/{c("qe")})',
            'ub': '=' + mon_('u'),
            'nc': f'=IF({ok}=0,0,SUMIFS({rf("nc")},{rf("rj")},{j},{rf("rm")},"<="&末序))',
            'hcm': '=' + mon_('hc'),
        }
        f['act'] = (f'=IF(AND({ok}=1,OR(ABS({c("qs")})>0.000001,ABS({c("as")})>0.005,ABS({c("qe")})>0.000001,ABS({c("ae")})>0.005,'
                    f'ABS({c("pqy")})>0.000001,ABS({c("pay")})>0.005,ABS({c("tqy")})>0.000001,ABS({c("lqy")})>0.000001)),1,0)')
        f['kk'] = f'={"0" if j == 1 else MB["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, MB[k], v, None if k in ('name', 'unit') else INT if k in ('j', 'ok', 'cat_i', 'act', 'kk', 'nc', 'hcm') else
                   '#,##0.0000' if k in ('ue', 'ub') else MONEY)
    for k, _ in MB_SPEC:
        nm(f'wld_{k}', loc(ws.title, MB[k], D0, D0 + N_ML - 1))
    F = MR
    js = 'pbd_js'
    for j in range(1, N_ML + 1):
        brow = D0 + j - 1
        for m in range(1, N_MON + 1):
            rr = mr_row(j, m)
            c = lambda x: f'{F[x]}{rr}'
            up = lambda x: f'{F[x]}{rr - 1}'
            pk = c('pk')
            sm = lambda rng_, key_rng: f'IF({c("g")}=0,0,SUMIF({key_rng},{pk},{rng_}))'
            prev_u = (f'IF(${MB["oq"]}${brow}>0.000001,${MB["oa"]}${brow}/${MB["oq"]}${brow},0)' if m == 1 else up('u'))
            vc = pcol(PV0, m)
            f = {
                'rj': j, 'rm': m, 'pk': j * 100 + m,
                'g': f'=IF(OR(${MB["ok"]}${brow}=0,{m}>最后月序号),0,1)',
                'q0': f'=${MB["oq"]}${brow}' if m == 1 else f'={up("q1")}',
                'a0': f'=${MB["oa"]}${brow}' if m == 1 else f'={up("a1")}',
                'qp': '=' + sm(r.cg('qx'), r.cg('pk')),
                'ap': '=' + sm(r.cg('amt'), r.cg('pk')),
                'qt': (f"=IF({c('g')}=0,0,SUMPRODUCT(({js}={j})*'{PBD}'!${vc}${PS0}:${vc}${PS0 + N_MIX - 1}))"),
                'hc': f'=IF({c("g")}=0,0,COUNTIF({r.pd("pk")},{pk}))',
                'cnt': '=' + sm(r.pd('count'), r.pd('pk')),
                'u': (f'=IF({c("q0")}+{c("qp")}>0.000001,({c("a0")}+{c("ap")})/({c("q0")}+{c("qp")}),IF({c("qp")}>0.000001,{c("ap")}/{c("qp")},'
                      f'{prev_u}))'),
                'ct': f'={c("qt")}*{c("u")}',
                'ql': f'=IF({c("hc")}>0,{c("q0")}+{c("qp")}-{c("qt")}-{c("cnt")},0)',
                'cl': f'={c("ql")}*{c("u")}',
                'q1': f'={c("q0")}+{c("qp")}-{c("qt")}-{c("ql")}',
                'a1': f'={c("a0")}+{c("ap")}-{c("ct")}-{c("cl")}',
                'nc': f'=IF(AND({c("g")}=1,{c("u")}=0,OR({c("qt")}<>0,{c("ql")}<>0)),1,0)',
            }
            for k, v in f.items():
                helper(ws, rr, F[k], v, INT if k in ('rj', 'rm', 'pk', 'g', 'nc', 'hc') else '#,##0.0000' if k == 'u' else MONEY)
    for k in ('rm', 'u', 'ct', 'cl', 'q1', 'a1'):
        nm(f'wld_r{k}', rf(k))


# ===================================================================== 发货底稿
FD_SPEC = [('i', '行'), ('xm', '项目键'), ('pkm', '产品键'), ('vol', '发货方量'), ('km', '运距'), ('pv', '泵送方量'), ('m', '月序'),
           ('x', '项目'), ('p', '等级'), ('basis', '运输依据'), ('mc', '理论材料成本'), ('ls', '盘亏分摊'), ('pr', '生产分摊'),
           ('tr', '运输分摊'), ('pu', '泵送分摊')]
FD = cols_of(FD_SPEC)


def build_fhd(ws, r):
    ws['A1'] = '发货底稿（隐藏）：【发货汇总】一行对一行：理论材料成本、盘亏、生产、运输、泵送的分摊'
    for k, h in FD_SPEC:
        head(ws, 5, FD[k], h, helper=True)
    X = lambda k, row: r.cell(FH, FHc[k], row)
    for i in range(N_FH):
        rr = D0 + i
        er = R0 + i
        c = lambda k: f'{FD[k]}{rr}'
        m = c('m')
        share = lambda pool, tot, base: (f'=IF({m}>0,IF(INDEX(ydd_{tot},{m})<>0,INDEX(ydd_{pool},{m})*{base}/INDEX(ydd_{tot},{m}),0),0)')
        f = {
            'i': i + 1,
            'xm': f'=N({X("xm", er)})',
            'pkm': f'=N({X("pkm", er)})',
            'vol': f'=IF({c("pkm")}>0,N({X("vol", er)}),0)',
            'km': f'=IF({c("pkm")}>0,N({X("km", er)}),0)',
            'pv': f'=IF({c("pkm")}>0,N({X("pv", er)}),0)',
            'm': f'=MOD({c("pkm")},100)',
            'x': f'=INT({c("xm")}/100)',
            'p': f'=INT({c("pkm")}/100)',
            'basis': f'=IF(报_运输码=1,{c("vol")}*{c("km")},{c("vol")})',
            'mc': f'=IF({m}>0,{c("vol")}*INDEX(pbd_U,{c("p")},{m}),0)',
            'ls': share('ML', 'MC', c('mc')),
            'pr': share('P1', 'V', c('vol')),
            'tr': share('P2', 'B', c('basis')),
            'pu': share('P3', 'PV', c('pv')),
        }
        for k, v in f.items():
            helper(ws, rr, FD[k], v, MONEY if k in ('mc', 'ls', 'pr', 'tr', 'pu') else GEN)
    for k, _ in FD_SPEC:
        nm(f'fhd_{k}', loc(ws.title, FD[k], D0, D0 + N_FH - 1))


# ===================================================================== 月度底稿
CS = range(1, 6)                         # 成本中心
NS = range(1, N_NAT + 1)                 # 性质
GSP = (7, 8, 9, 10, 11, 12, 13, 14)      # 进利润表的归属码（成本中心以外）
YD_SPEC = ([('m', '月序'), ('act', '要算'), ('ms', '月初'), ('me', '月末'), ('RV1', '混凝土收入'), ('RV2', '泵送收入'), ('RV3', '超距收入'),
            ('RV4', '其他加价'), ('RV5', '收入调整'), ('V', '发货方量'), ('SV', '结算方量'), ('TR', '车数'), ('FK', '方公里'), ('B', '运输依据'),
            ('PV', '泵送方量'), ('MC', '理论材料（发货）'), ('MT', '理论材料（材料）'), ('ML', '盘亏')]
           + [(f'K{c}{n}', f'{USES[c - 1]}{NATURES[n - 1]}') for c in CS for n in NS]
           + [(f'CC{c}', USES[c - 1]) for c in CS]
           + [(f'D{c}', f'{USES[c - 1]}直接') for c in (1, 2, 3)]
           + [(f'P{c}', f'{USES[c - 1]}费用池') for c in (1, 2, 3)]
           + [(f'AL{c}', f'{USES[c - 1]}分出去') for c in (1, 2, 3)]
           + [('LA', '盘亏分出去'), ('UA', '没分出去')]
           + [(f'g{g}', GS_NAMES[g]) for g in GSP]
           + [('DISP', '资产处置收益'), ('BAD', '坏账核销'), ('IMP', '抵债资产减值'), ('FA', '费用登记摊到这个月'), ('cFA', '费用登记累计')]
           + [(k, h) for k, h in PL_LINES] + [('cnp', '累计净利润')])
YD = cols_of(YD_SPEC)


def fy_month(r, crit, m):
    """费用登记 amortised into month m (crit: extra SUMIFS criteria, e.g. fy_ot,1,fy_nat,2)"""
    return (f'SUMIFS({r.fy("mamt_u")},{crit},{r.fy("s")},"<="&{m},{r.fy("e")},">"&{m})'
            f'+SUMIFS({r.fy("lamt")},{crit},{r.fy("e")},{m})')


def dep_month(r, crit_gd, crit_tx, m):
    return (f'SUMIFS({r.gd("mdep")},{crit_gd},{r.gd("s1")},"<="&{m},{r.gd("end")},">="&{m},{r.gd("ok")},1)'
            f'+SUMIFS({r.gd("adj")},{crit_gd},{r.gd("adjm")},{m},{r.gd("ok")},1)'
            + (f'+SUMIFS({r.tx("mamt")},{crit_tx},{r.tx("s1")},"<="&{m},{r.tx("last")},">="&{m},{r.tx("ok")},1)'
               f'+SUMIFS({r.tx("adj")},{crit_tx},{r.tx("last")},{m},{r.tx("ok")},1)' if crit_tx else ''))


def build_ydd(ws, r):
    ws['A1'] = f'月度底稿（隐藏）：开账起 {N_MON} 个月一行：收入、方量、材料、成本中心×性质、费用池和分摊、利润表'
    for k, h in YD_SPEC:
        head(ws, 5, YD[k], h, helper=True)
    for m in range(1, N_MON + 1):
        rr = D0 + m - 1
        c = lambda x: f'{YD[x]}{rr}'
        act = c('act')
        g = lambda body: f'=IF({act}=0,0,{body})'

        def src(o, x):
            k_ = f'{(o * 10 + x) * 100 + m}'
            parts = [f'SUMIF({r.zj("onk")},{k_},{r.zj("amt")})',
                     fy_month(r, f'{r.fy("ot")},{o},{r.fy("nat")},{x}', m)]
            if x == 1:
                parts.append(f'SUMIF({r.gz("onk")},{k_},{r.gz("cost")})')
            if x == 4:
                parts.append(dep_month(r, f'{r.gd("use_i")},{o}', f'{r.tx("use_i")},{o}', m))
            return '+'.join(parts)

        def period(gc):
            return f'SUMIF({r.zj("gk")},{gc * 100 + m},{r.zj("amt")})+' + fy_month(r, f'{r.fy("ot")},{gc}', m)

        f = {
            'm': m,
            'act': f'=IF({m}<=最后月序号,1,0)',
            'ms': f'=DATE(YEAR(开账日期),MONTH(开账日期)+{m - 1},1)',
            'me': f'=EOMONTH({c("ms")},0)',
            'RV1': g(f'SUMIF({r.fh("mi")},{m},{r.fh("rv1")})'),
            'RV2': g(f'SUMIF({r.fh("mi")},{m},{r.fh("rv2")})'),
            'RV3': g(f'SUMIF({r.fh("mi")},{m},{r.fh("rv3")})'),
            'RV4': g(f'SUMIF({r.fh("mi")},{m},{r.fh("rv4")})'),
            'RV5': g(f'-SUMIF({r.tz("mi")},{m},{r.tz("rv")})'),
            'V': g(f'SUMIF({r.fh("mi")},{m},{r.fh("vol")})'),
            'SV': g(f'SUMIF({r.fh("mi")},{m},{r.fh("svol")})'),
            'TR': g(f'SUMIF({r.fh("mi")},{m},{r.fh("trips")})'),
            'FK': g(f'SUMIF({r.fh("mi")},{m},{r.fh("fk")})'),
            'B': f'=IF(报_运输码=1,{c("FK")},{c("V")})',
            'PV': g(f'SUMIF({r.fh("mi")},{m},{r.fh("pv")})'),
            'MC': g(f'SUMIF(fhd_m,{m},fhd_mc)'),
            'MT': g(f'SUMIF(wld_rrm,{m},wld_rct)'),
            'ML': g(f'SUMIF(wld_rrm,{m},wld_rcl)'),
        }
        for o in CS:
            for x in NS:
                f[f'K{o}{x}'] = g(src(o, x))
            f[f'CC{o}'] = '=' + '+'.join(c(f'K{o}{x}') for x in NS)
        for o in (1, 2, 3):
            f[f'D{o}'] = g(f'SUMIFS({r.zj("amt")},{r.zj("dx")},">0",{r.zj("gk")},{o * 100 + m})'
                           f'+SUMIFS({r.fy("ae")},{r.fy("dx")},">0",{r.fy("s")},{m},{r.fy("ot")},{o})')
            f[f'P{o}'] = f'={c("CC" + str(o))}-{c("D" + str(o))}'
        f['AL1'] = f'=IF({c("V")}<>0,{c("P1")},0)'
        f['AL2'] = f'=IF({c("B")}<>0,{c("P2")},0)'
        f['AL3'] = f'=IF({c("PV")}<>0,{c("P3")},0)'
        f['LA'] = f'=IF({c("MC")}<>0,{c("ML")},0)'
        f['UA'] = f'={c("P1")}-{c("AL1")}+{c("P2")}-{c("AL2")}+{c("P3")}-{c("AL3")}+{c("ML")}-{c("LA")}'
        for gc in GSP:
            f[f'g{gc}'] = g(period(gc))
        f['DISP'] = g(f'SUMIFS({r.gd("damt")},{r.gd("di")},{m},{r.gd("ok")},1)-SUMIFS({r.gd("cost")},{r.gd("di")},{m},{r.gd("ok")},1)'
                      f'+SUMIFS({r.gd("cumd")},{r.gd("di")},{m},{r.gd("ok")},1)')
        f['BAD'] = g(f'SUMIFS({r.tz("ar")},{r.tz("typ")},6,{r.tz("mi")},{m})')
        f['IMP'] = g(f'-SUMIFS({r.tz("off")},{r.tz("typ")},7,{r.tz("mi")},{m})')
        f['FA'] = g(fy_month(r, f'{r.fy("ok")},1', m))
        f['cFA'] = f'={c("FA")}' if m == 1 else f'={YD["cFA"]}{rr - 1}+{c("FA")}'
        leaf = {'r1': c('RV1'), 'r2': c('RV2'), 'r3': c('RV3'), 'r4': c('RV4'), 'r5': c('RV5'), 'r6': f'-{c("g14")}',
                'c1': c('MT'), 'c2': c('ML'), 'c3': c('CC1'), 'c4': c('CC2'), 'c5': c('CC3'), 'c6': c('g9'),
                'e1': c('CC5'), 'e2': c('CC4'), 'e3': c('g7'), 'e4': c('g8'),
                'o1': f'-{c("g12")}', 'o2': f'-{c("g13")}', 'o3': c('DISP'), 'o4': c('BAD'), 'o5': f'{c("g10")}+{c("IMP")}', 'it': c('g11')}
        for k in PLK:
            f[k] = '=' + (leaf[k] if k in leaf else pl_expr(lambda x: c(x), k))
        f['cnp'] = f'={c("np")}' if m == 1 else f'={YD["cnp"]}{rr - 1}+{c("np")}'
        for k, v in f.items():
            helper(ws, rr, YD[k], v, DATE if k in ('ms', 'me') else INT if k in ('m', 'act') else MONEY)
    for k, _ in YD_SPEC:
        nm(f'ydd_{k}', loc(ws.title, YD[k], D0, D0 + N_MON - 1))
