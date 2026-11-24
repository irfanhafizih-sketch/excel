"""Report book, hidden 底稿 sheets (part 1).
列表: 下拉清单的本地副本（往来单位、项目），版块名称。
物料底稿: A 区＝每个品种一行（期初、年初、月初、月末，本月、本年的入库、出库、盘亏、销售收入）；C 区＝每个品种开账起 N_MON 个月的
  月度一次加权平均：单价＝(月初金额＋本月入库金额)÷(月初数量＋本月入库数量)（数量 ≤ 0 按本月入库单价，再没有沿用上个月的，再没有用参考成本单价），
  出库、盘亏的成本＝数量×单价（不四舍五入），盘了的月份 盘亏＝月初＋入库－出库－实盘，月末＝实盘。
销售底稿: 销售出库一行对一行：成本＝数量×那个品种那个月的单价；版块键、项目键。
资产底稿: 车辆设备一行对一行：开账、年初、月末在不在账、累计折旧、设备款；本月、本年的折旧。
月度底稿: 开账起 N_MON 个月一行：每个版块（1..4 业务版块、5 公共）每个利润表末级项目一栏，公司合计，利润表每一行，公共费用分到版块，
  费用登记的摊销、净利润的累计。折旧、费用登记的摊销只算到最后记录那个月（以后的月份不先算）。"""
from rbaseyz import *

# ===================================================================== 列表
N_LB = max(N_DW, N_XM)


def build_lb(ws, r):
    ws['A1'] = '列表（隐藏）：报表本黄格下拉清单用的本地副本：往来单位、项目（名称、在录入本第几行）'
    for c_, h in (('A', '往来单位'), ('B', '项目'), ('C', '单位行'), ('E', '项目行')):
        head(ws, 5, c_, h, helper=True)
    for i in range(1, N_LB + 1):
        rr = D0 + i - 1
        if i <= N_DW:
            helper(ws, rr, 'C', f'=IFERROR(MATCH({i},{r.dw("cnt")},0),0)', INT)
            helper(ws, rr, 'A', f'=IF($C{rr}=0,"",INDEX({r.dw("name")},$C{rr})&"")', GEN)
        if i <= N_XM:
            helper(ws, rr, 'E', f'=IFERROR(MATCH({i},{r.xm("cnt")},0),0)', INT)
            helper(ws, rr, 'B', f'=IF($E{rr}=0,"",INDEX({r.xm("name")},$E{rr})&"")', GEN)
    nm('lb_dw', loc(ws.title, 'A', D0, D0 + N_DW - 1))
    nm('lb_xm', loc(ws.title, 'B', D0, D0 + N_XM - 1))
    nm('lb_dwi', loc(ws.title, 'C', D0, D0 + N_DW - 1))
    nm('lb_xmi', loc(ws.title, 'E', D0, D0 + N_XM - 1))
    helper(ws, 2, 'D', f'=MAX(1,MAX({r.dw("cnt")}))', INT)
    helper(ws, 3, 'D', f'=MAX(1,MAX({r.xm("cnt")}))', INT)
    nm('lb_dwn', f"'{ws.title}'!$D$2")
    nm('lb_xmn', f"'{ws.title}'!$D$3")
    nm('L_报单位', f"OFFSET('{ws.title}'!$A${D0},0,0,lb_dwn,1)")
    nm('L_报项目', f"OFFSET('{ws.title}'!$B${D0},0,0,lb_xmn,1)")


# ===================================================================== 物料底稿
MB_SPEC = [('j', '品种'), ('ok', '有效'), ('name', '名称'), ('unit', '单位'), ('oq', '期初数量'), ('oa', '期初金额'), ('ref', '参考单价'),
           ('qs', '年初数量'), ('as', '年初金额'), ('qb', '月初数量'), ('ab', '月初金额'), ('qe', '月末数量'), ('ae', '月末金额'),
           ('pq', '本月入库数量'), ('pa', '本月入库金额'), ('sq', '本月出库数量'), ('sc', '本月出库成本'), ('lq', '本月盘亏'), ('lc', '本月盘亏成本'),
           ('rv', '本月销售收入'), ('pqy', '本年入库数量'), ('pay', '本年入库金额'), ('sqy', '本年出库数量'), ('scy', '本年出库成本'),
           ('lqy', '本年盘亏'), ('lcy', '本年盘亏成本'), ('rvy', '本年销售收入'), ('ue', '月末单价'), ('ub', '本月单价'), ('nc', '没单价的月'),
           ('hcm', '本月盘了'), ('neg', '月末负数'), ('act', '列'), ('kk', '累计')]
MB = cols_of(MB_SPEC)
MR_SPEC = [('rj', '品种'), ('rm', '月序'), ('pk', '键'), ('g', '要算'), ('q0', '月初数量'), ('a0', '月初金额'), ('qp', '入库数量'),
           ('ap', '入库金额'), ('qs', '出库数量'), ('hc', '盘了'), ('cnt', '实盘'), ('u', '加权单价'), ('cs', '出库成本'), ('ql', '盘亏数量'),
           ('cl', '盘亏成本'), ('q1', '月末数量'), ('a1', '月末金额'), ('nc', '没单价')]
MR = cols_of(MR_SPEC, start=len(MB_SPEC) + 2)
MR_N = N_ML * N_MON


def mr_row(j, m):
    return D0 + (j - 1) * N_MON + (m - 1)


def build_wld(ws, r):
    ws['A1'] = (f'物料底稿（隐藏）：A 区＝每个品种一行（期初、年初、月初、月末，本月、本年的入库、出库、盘亏）；C 区＝每个品种开账起 {N_MON} 个月的'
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
            'oq': f'=IF({ok}=0,0,N(INDEX({r.ml("q0")},{j})))',
            'oa': f'=IF({ok}=0,0,N(INDEX({r.ml("a0")},{j})))',
            'ref': f'=IF({ok}=0,0,N(INDEX({r.ml("ref")},{j})))',
            'qs': '=' + at('q', '初序'), 'as': '=' + at('a', '初序'),
            'qb': '=' + at('q', '月初序'), 'ab': '=' + at('a', '月初序'),
            'qe': '=' + at('q', '末序'), 'ae': '=' + at('a', '末序'),
            'pq': '=' + mon_('qp'), 'pa': '=' + mon_('ap'), 'sq': '=' + mon_('qs'), 'sc': '=' + mon_('cs'),
            'lq': '=' + mon_('ql'), 'lc': '=' + mon_('cl'),
            'rv': f'=IF(OR({ok}=0,本月序<1),0,SUMIF({r.xs("pk")},{j}*100+本月序,{r.xs("amt")}))',
            'pqy': '=' + yr('qp'), 'pay': '=' + yr('ap'), 'sqy': '=' + yr('qs'), 'scy': '=' + yr('cs'), 'lqy': '=' + yr('ql'),
            'lcy': '=' + yr('cl'),
            'rvy': f'=IF({ok}=0,0,SUMIFS({r.xs("amt")},{r.xs("pk")},">="&({j}*100+年起序),{r.xs("pk")},"<="&({j}*100+末序)))',
            'ue': f'=IF(ABS({c("qe")})<0.000001,"",{c("ae")}/{c("qe")})',
            'ub': '=' + mon_('u'),
            'nc': f'=IF({ok}=0,0,SUMIFS({rf("nc")},{rf("rj")},{j},{rf("rm")},"<="&末序))',
            'hcm': '=' + mon_('hc'),
            'neg': f'=IF(AND({ok}=1,{c("qe")}<-0.0001),1,0)',
        }
        f['act'] = (f'=IF(AND({ok}=1,OR(ABS({c("qs")})>0.000001,ABS({c("as")})>0.005,ABS({c("qe")})>0.000001,ABS({c("ae")})>0.005,'
                    f'ABS({c("pqy")})>0.000001,ABS({c("pay")})>0.005,ABS({c("sqy")})>0.000001,ABS({c("lqy")})>0.000001)),1,0)')
        f['kk'] = f'={"0" if j == 1 else MB["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, MB[k], v, None if k in ('name', 'unit') else INT if k in ('j', 'ok', 'act', 'kk', 'nc', 'hcm', 'neg') else
                   UPRICE if k in ('ue', 'ub', 'ref') else MONEY)
    for k, _ in MB_SPEC:
        nm(f'wld_{k}', loc(ws.title, MB[k], D0, D0 + N_ML - 1))
    F = MR
    for j in range(1, N_ML + 1):
        brow = D0 + j - 1
        for m in range(1, N_MON + 1):
            rr = mr_row(j, m)
            c = lambda x: f'{F[x]}{rr}'
            up = lambda x: f'{F[x]}{rr - 1}'
            pk = c('pk')
            sm = lambda rng_, key_rng: f'IF({c("g")}=0,0,SUMIF({key_rng},{pk},{rng_}))'
            ref = f'${MB["ref"]}${brow}'
            prev_u = (f'IF(${MB["oq"]}${brow}>0.000001,${MB["oa"]}${brow}/${MB["oq"]}${brow},{ref})' if m == 1
                      else f'IF({up("u")}<>0,{up("u")},{ref})')
            f = {
                'rj': j, 'rm': m, 'pk': j * 100 + m,
                'g': f'=IF(OR(${MB["ok"]}${brow}=0,{m}>最后月序号),0,1)',
                'q0': f'=${MB["oq"]}${brow}' if m == 1 else f'={up("q1")}',
                'a0': f'=${MB["oa"]}${brow}' if m == 1 else f'={up("a1")}',
                'qp': '=' + sm(r.cg('qty'), r.cg('pk')),
                'ap': '=' + sm(r.cg('cost'), r.cg('pk')),
                'qs': '=' + sm(r.xs('qty'), r.xs('pk')),
                'hc': f'=IF({c("g")}=0,0,COUNTIFS({r.pd("pk")},{pk},{r.pd("ok")},1))',
                'cnt': f'=IF({c("g")}=0,0,SUMIFS({r.pd("count")},{r.pd("pk")},{pk},{r.pd("ok")},1))',
                'u': (f'=IF({c("q0")}+{c("qp")}>0.000001,({c("a0")}+{c("ap")})/({c("q0")}+{c("qp")}),IF({c("qp")}>0.000001,{c("ap")}/{c("qp")},'
                      f'{prev_u}))'),
                'cs': f'={c("qs")}*{c("u")}',
                'ql': f'=IF({c("hc")}>0,{c("q0")}+{c("qp")}-{c("qs")}-{c("cnt")},0)',
                'cl': f'={c("ql")}*{c("u")}',
                'q1': f'={c("q0")}+{c("qp")}-{c("qs")}-{c("ql")}',
                'a1': f'={c("a0")}+{c("ap")}-{c("cs")}-{c("cl")}',
                'nc': f'=IF(AND({c("g")}=1,{c("u")}=0,OR({c("qs")}<>0,{c("ql")}<>0)),1,0)',
            }
            for k, v in f.items():
                helper(ws, rr, F[k], v, INT if k in ('rj', 'rm', 'pk', 'g', 'nc', 'hc') else UPRICE if k == 'u' else MONEY)
    for k in ('rm', 'pk', 'u', 'cs', 'cl', 'q1', 'a1'):
        nm(f'wld_r{k}', rf(k))


# ===================================================================== 销售底稿
XD_SPEC = [('i', '行'), ('ok', '有效'), ('j', '品种'), ('m', '月序'), ('qty', '数量'), ('u', '单价'), ('cost', '成本'), ('k', '版块键'),
           ('xk', '项目键'), ('dk', '明细键')]
XD = cols_of(XD_SPEC)


def build_xsd(ws, r):
    ws['A1'] = '销售底稿（隐藏）：【销售出库】一行对一行：成本＝数量×那个品种那个月的加权平均单价'
    for k, h in XD_SPEC:
        head(ws, 5, XD[k], h, helper=True)
    X = lambda k, row: r.cell(XS, XSc[k], row)
    for i in range(1, N_XS + 1):
        rr = D0 + i - 1
        er = R0 + i - 1
        c = lambda k: f'{XD[k]}{rr}'
        f = {
            'i': i,
            'ok': f'=N({X("ok", er)})',
            'j': f'=IF({c("ok")}=0,0,N({X("j", er)}))',
            'm': f'=IF({c("ok")}=0,0,N({X("mi", er)}))',
            'qty': f'=IF({c("ok")}=0,0,N({X("qty", er)}))',
            'u': f'=IF(OR({c("j")}<1,{c("m")}<1),0,INDEX(wld_ru,({c("j")}-1)*{N_MON}+{c("m")}))',
            'cost': f'={c("qty")}*{c("u")}',
            'k': f'=IF({c("ok")}=0,0,(N({X("bk_i", er)})*100+{LF["cg"]})*100+{c("m")})',
            'xk': f'=IF({c("ok")}=0,0,N({X("xk", er)}))',
            'dk': f'=IF({c("ok")}=0,0,N({X("dk", er)}))',
        }
        for k, v in f.items():
            helper(ws, rr, XD[k], v, UPRICE if k == 'u' else MONEY if k in ('cost', 'qty') else '0')
    for k, _ in XD_SPEC:
        nm(f'xsd_{k}', loc(ws.title, XD[k], D0, D0 + N_XS - 1))


# ===================================================================== 资产底稿
ZS_SPEC = [('i', '行'), ('ok', '有效'), ('fa', '折旧'), ('no', '编号'), ('name', '名称'), ('kind', '类型'), ('bk', '版块'), ('cost', '原值'),
           ('acq', '购置月序'), ('di', '处置月序'), ('s1', '起提'), ('end', '止提'), ('mdep', '月折旧'), ('adj', '末月差额'), ('adjm', '差额月'),
           ('base', '开账时已提'), ('isnew', '开账后买的'), ('damt', '处置价款'), ('gain', '处置损益'),
           ('in0', '开账在账'), ('ins', '年初在账'), ('ine', '月末在账'), ('acc0', '开账累计折旧'), ('accs', '年初累计折旧'), ('acce', '月末累计折旧'),
           ('ca_s', '年初开账后已提'), ('ca_b', '月初开账后已提'), ('ca_e', '月末开账后已提'), ('depm', '本月折旧'), ('depy', '本年折旧'),
           ('eq0', '开账设备款'), ('eqs', '年初设备款'), ('eqe', '月末设备款'), ('gm', '本月处置损益'), ('gy', '本年处置损益'),
           ('state', '状态'), ('act', '列'), ('kk', '累计')]
ZS = cols_of(ZS_SPEC)


def build_zcd(ws, r):
    ws['A1'] = '资产底稿（隐藏）：【车辆设备】一行对一行：开账、年初、月末在不在账，累计折旧，设备款（正＝我们还欠），本月、本年折旧'
    for k, h in ZS_SPEC:
        head(ws, 5, ZS[k], h, helper=True)
    X = lambda k, row: r.cell(CLV, CLc[k], row)
    for i in range(1, N_CL + 1):
        rr = D0 + i - 1
        er = R0 + i - 1
        c = lambda k: f'{ZS[k]}{rr}'
        ok, fa = c('ok'), c('fa')

        def ca(M):              # 开账以后提到第 M 个月的折旧（M 不超过最后记录那个月）
            n_ = f'MIN({M},最后月序号)'
            return (f'IF({fa}=0,0,N({c("mdep")})*MAX(0,MIN({c("end")},{n_})-{c("s1")}+1)'
                    f'+IF(AND({c("adjm")}>0,{c("adjm")}<={n_}),{c("adj")},0))')

        def inb(M):
            return f'IF(AND({ok}=1,{fa}=1,{c("acq")}<={M},{c("di")}>{M}),1,0)'

        def eq(M):
            return (f'IF({ok}=0,0,IF(AND({c("isnew")}=1,{c("acq")}<={M}),{c("cost")},0)-IF({c("di")}<={M},{c("damt")},0)'
                    f'+SUMIFS({r.zj("net")},{r.zj("as_i")},{i},{r.zj("eff")},{CT["购置资产"]},{upto(r.zj("mi"), M)}))')
        f = {
            'i': i,
            'ok': f'=N({X("ok", er)})',
            'fa': f'=IF({ok}=0,0,N({X("fa", er)}))',
            'no': f'=IF({ok}=0,"",{X("no", er)}&"")',
            'name': f'=IF({ok}=0,"",{X("name", er)}&"")',
            'kind': f'=IF({ok}=0,"",{X("kind", er)}&"")',
            'bk': f'=IF({ok}=0,0,N({X("bk_i", er)}))',
            'cost': f'=IF({ok}=0,0,N({X("cost", er)}))',
            'acq': f'=IF({ok}=0,0,N({X("acq", er)}))',
            'di': f'=IF({ok}=0,{FAR},N({X("di", er)}))',
            's1': f'=IF({ok}=0,{FAR},N({X("s1", er)}))',
            'end': f'=IF({ok}=0,0,N({X("end", er)}))',
            'mdep': f'=IF({ok}=0,0,N({X("mdep", er)}))',
            'adj': f'=IF({ok}=0,0,N({X("adj", er)}))',
            'adjm': f'=IF({ok}=0,0,N({X("adjm", er)}))',
            'base': f'=IF({ok}=0,0,N({X("base", er)}))',
            'isnew': f'=IF({ok}=0,0,N({X("isnew", er)}))',
            'damt': f'=IF({ok}=0,0,N({X("damt", er)}))',
            'gain': f'=IF({ok}=0,0,N({X("gain", er)}))',
            'in0': '=' + inb('0'), 'ins': '=' + inb('初序'), 'ine': '=' + inb('末序'),
            'ca_s': '=' + ca('初序'), 'ca_b': '=' + ca('月初序'), 'ca_e': '=' + ca('末序'),
        }
        f['acc0'] = f'={c("base")}'
        f['accs'] = f'={c("base")}+{c("ca_s")}'
        f['acce'] = f'={c("base")}+{c("ca_e")}'
        f['depm'] = f'={c("ca_e")}-{c("ca_b")}'
        f['depy'] = f'={c("ca_e")}-{c("ca_s")}'
        f['eq0'] = '=' + eq('0')
        f['eqs'] = '=' + eq('初序')
        f['eqe'] = '=' + eq('末序')
        f['gm'] = f'=IF(AND({ok}=1,{c("di")}=本月序),{c("gain")},0)'
        f['gy'] = f'=IF(AND({ok}=1,{c("di")}>=年起序,{c("di")}<=末序),{c("gain")},0)'
        f['state'] = (f'=IF({ok}=0,"",IF({c("di")}<=末序,"已处置",IF({c("acq")}>末序,"还没买",IF({fa}=0,"不折旧",'
                      f'IF(AND({c("end")}>0,{c("end")}<=末序),"已提足","在用")))))')
        f['act'] = (f'=IF(AND({ok}=1,OR({c("ine")}=1,{c("ins")}=1,ABS({c("depy")})>0.005,ABS({c("gy")})>0.005,'
                    f'AND({fa}=0,{c("di")}>末序))),1,0)')
        f['kk'] = f'={"0" if i == 1 else ZS["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, ZS[k], v, None if k in ('no', 'name', 'kind', 'state') else INT if k in (
                'i', 'ok', 'fa', 'bk', 'acq', 'di', 's1', 'end', 'adjm', 'isnew', 'in0', 'ins', 'ine', 'act', 'kk') else MONEY)
    for k, _ in ZS_SPEC:
        nm(f'zcd_{k}', loc(ws.title, ZS[k], D0, D0 + N_CL - 1))


# ===================================================================== 月度底稿
LKEYS = [k for k, _ in LEAVES]
BLK0 = 2                                  # column B: 版块 1 的第一个末级


def bcol(b, k):
    return CL(BLK0 + (b - 1) * N_LF + LF[k] - 1)


T0 = BLK0 + PUB * N_LF                    # 公司合计（每个末级）
EXTRA = (['fyr', 'cfy'] + [f'op{b}' for b in BKS] + [f'bs{b}' for b in range(1, N_BK + 1)] + ['bsum']
         + [f'al{b}' for b in BKS] + [f'rv{b}' for b in BKS] + [f'gc{b}' for b in BKS] + [f'np{b}' for b in BKS]
         + [k for k in PLK if k not in LF] + ['cnp'])
YC = {k: CL(T0 + i) for i, k in enumerate(LKEYS)}
YC.update({k: CL(T0 + N_LF + i) for i, k in enumerate(EXTRA)})
OP_LEAVES = ['rx', 'ro', 'ri'] + LF_COGS + ['ci', 'et', 'es', 'ea', 'ef']


def build_ydd(ws, r):
    ws['A1'] = (f'月度底稿（隐藏）：开账起 {N_MON} 个月一行：每个版块（1..{N_BK} 业务版块、{PUB} 公共）每个利润表末级项目一栏（B 起，每个版块 {N_LF} 栏），'
                '公司合计，利润表每一行，公共费用分到版块')
    head(ws, 5, 'A', '月序', helper=True)
    for b in BKS:
        for k, lab in LEAVES:
            head(ws, 5, bcol(b, k), f'{b}·{lab}', helper=True)
    for k, lab in LEAVES:
        head(ws, 5, YC[k], f'合计·{lab}', helper=True)
    for k in EXTRA:
        head(ws, 5, YC[k], k, helper=True)
    r1 = D0 + N_MON - 1
    zj = lambda: (r.zj('k'), r.zj('amt'))
    for m in range(1, N_MON + 1):
        rr = D0 + m - 1
        helper(ws, rr, 'A', m, INT)
        g = f'{m}>最后月序号'
        for b in BKS:
            for k in LKEYS:
                lf = LF[k]
                K = (b * 100 + lf) * 100 + m
                bl = b * 100 + lf
                parts = []
                if k == 'rx':
                    parts += [f'SUMIF({r.sr("kr")},{K},{r.sr("amt")})', f'SUMIF({r.xs("kr")},{K},{r.xs("amt")})',
                              f'SUMIF({r.tz("k")},{K},{r.tz("kamt")})']
                elif k == 'ri':
                    parts += [f'SUMIF({r.sr("kr")},{K},{r.sr("amt")})']
                elif k == 'ci':
                    parts += [f'SUMIF({r.sr("kc")},{K},{r.sr("amt")})']
                elif k == 'cg':
                    parts += [f'SUMIF(xsd_k,{K},xsd_cost)']
                elif k == 'cl':
                    parts += [f'IF(报_矿产版块={b},SUMIF(wld_rrm,{m},wld_rcl),0)']
                elif k == 'o3':
                    parts += [f'SUMIF({r.cl("gk")},{K},{r.cl("gain")})']
                elif k == 'o4':
                    parts += [f'SUMIF({r.tz("k")},{K},{r.tz("kamt")})']
                else:
                    parts.append(f'SUMIF({r.zj("k")},{K},{r.zj("amt")})')
                    if k not in ('ro', 'o1', 'o2'):
                        parts.append(f'SUMIFS({r.fy("mamt_u")},{r.fy("bl")},{bl},{r.fy("s")},"<="&{m},{r.fy("e")},">"&{m})'
                                     f'+SUMIFS({r.fy("lamt")},{r.fy("bl")},{bl},{r.fy("e")},{m})')
                    if (k == 'n6' and b <= N_BK) or (k == 'ea' and b == PUB):
                        parts.append(f'SUMIFS({r.cl("mdep")},{r.cl("bk_i")},{b},{r.cl("s1")},"<="&{m},{r.cl("end")},">="&{m})'
                                     f'+SUMIFS({r.cl("adj")},{r.cl("bk_i")},{b},{r.cl("adjm")},{m})')
                    if k == 'n8':
                        parts.append(f'SUMIF({r.xs("kf")},{K},{r.xs("fee")})')
                    if k == 'n9':
                        parts.append(f'SUMIF({r.tz("k")},{K},{r.tz("kamt")})')
                    if k == 'ef' and b == PUB:
                        parts.append(f'SUMIF({r.pj("fk")},{K},{r.pj("fee")})')
                helper(ws, rr, bcol(b, k), f'=IF({g},0,{"+".join(parts)})', MONEY)
        for k in LKEYS:
            helper(ws, rr, YC[k], '=' + '+'.join(f'{bcol(b, k)}{rr}' for b in BKS), MONEY)
        Y = lambda k: f'{YC[k]}{rr}'
        e = {}
        e['fyr'] = (f'=IF({g},0,SUMIFS({r.fy("mamt_u")},{r.fy("ok")},1,{r.fy("s")},"<="&{m},{r.fy("e")},">"&{m})'
                    f'+SUMIFS({r.fy("lamt")},{r.fy("ok")},1,{r.fy("e")},{m}))')
        e['cfy'] = f'={Y("fyr")}' + (f'+{YC["cfy"]}{rr - 1}' if m > 1 else '')
        for b in BKS:
            B = lambda k: f'{bcol(b, k)}{rr}'
            e[f'op{b}'] = ('=' + '+'.join(B(k) for k in ('rx', 'ro', 'ri')) + '-(' + '+'.join(B(k) for k in LF_COGS + ['ci'])
                           + ')-(' + '+'.join(B(k) for k in ('et', 'es', 'ea', 'ef')) + ')')
        for b in range(1, N_BK + 1):
            B = lambda k: f'{bcol(b, k)}{rr}'
            e[f'bs{b}'] = (f'=IF(报_分摊方式=2,MAX(0,{B("rx")}+{B("ro")}),IF(报_分摊方式=3,'
                           f'IF(ISNUMBER(INDEX({r.bk("ratio")},{b})),MAX(0,IF(INDEX({r.bk("ratio")},{b})>=1,INDEX({r.bk("ratio")},{b})/100,'
                           f'INDEX({r.bk("ratio")},{b}))),0),0))')
        e['bsum'] = '=' + '+'.join(f'{YC[f"bs{b}"]}{rr}' for b in range(1, N_BK + 1))
        for b in range(1, N_BK + 1):
            e[f'al{b}'] = f'=IF(OR(报_分摊方式=1,{Y("bsum")}<=0),0,{YC[f"op{PUB}"]}{rr}*{YC[f"bs{b}"]}{rr}/{Y("bsum")})'
        e[f'al{PUB}'] = '=-(' + '+'.join(f'{YC[f"al{b}"]}{rr}' for b in range(1, N_BK + 1)) + ')'
        for b in BKS:
            B = lambda k: f'{bcol(b, k)}{rr}'
            e[f'rv{b}'] = f'={B("rx")}+{B("ro")}+{B("ri")}'
            e[f'gc{b}'] = '=' + '+'.join(B(k) for k in LF_COGS + ['ci'])
            e[f'np{b}'] = (f'={YC[f"op{b}"]}{rr}+{YC[f"al{b}"]}{rr}+{B("o1")}+{B("o2")}+{B("o3")}-{B("o4")}-{B("o5")}-{B("it")}')
        for b in range(1, N_BK + 1):
            e[f'r{b}'] = f'={bcol(b, "rx")}{rr}'
            e[f'c{b}'] = '=' + '+'.join(f'{bcol(b, k)}{rr}' for k in LF_COGS)
        e['rro'] = f'={Y("ro")}'
        e['rev'] = f'={Y("rx")}+{Y("ro")}'
        e['cpub'] = '=' + '+'.join(f'{bcol(PUB, k)}{rr}' for k in LF_COGS)
        e['cogs'] = '=' + '+'.join(Y(k) for k in LF_COGS)
        e['gp'] = f'={Y("rev")}-{Y("cogs")}'
        e['op'] = f'={Y("gp")}-{Y("et")}-{Y("es")}-{Y("ea")}-{Y("ef")}'
        e['pbt'] = f'={Y("op")}+{Y("o1")}+{Y("o2")}+{Y("o3")}-{Y("o4")}-{Y("o5")}'
        e['np'] = f'={Y("pbt")}-{Y("it")}'
        e['cnp'] = f'={Y("np")}' + (f'+{YC["cnp"]}{rr - 1}' if m > 1 else '')
        assert set(e) == set(EXTRA), set(EXTRA) ^ set(e)
        for k, v in e.items():
            helper(ws, rr, YC[k], v, MONEY)
    nm('ydd_m', loc(ws.title, 'A', D0, r1))
    for b in BKS:
        for k in LKEYS:
            nm(f'yb{b}_{k}', loc(ws.title, bcol(b, k), D0, r1))
    for k in LKEYS + EXTRA:
        nm(f'ydd_{k}', loc(ws.title, YC[k], D0, r1))
    ROWS['ydd'] = dict(T0=T0)
