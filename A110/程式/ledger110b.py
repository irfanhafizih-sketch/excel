"""A110 report book, hidden 底稿 sheets (part 2).
月度底稿: 开账起 N_MON 个月一行：种猪群的直接费用（6 个性质）、商品猪（共同）和制造费用两个费用池（6 个性质）、分摊依据的合计、种猪群分到的
  制造费用、自繁仔猪单位成本（＝(上月结转＋本月种猪群费用)÷本月断奶头数；没断奶就结转下月）、没分出去的费用；所有批次加起来的进出；
  按销售类型的收入成本；期间费用、其他收益、营业外收支；利润表每一行和开账以来的累计净利润。
种猪底稿: 每个种猪台账行：开账、年初、月末的头数、原值、累计折旧，本月折旧、淘汰。
资产底稿: 每项固定资产、长期待摊：开账、年初、月末的原值、累计折旧（已摊），本月、本年的折旧（摊销）。
往来底稿: 每个往来单位：开账、年初、月末的货款余额（正＝对方欠我们）、其他往来余额，本月、本年的发生。
账户底稿: 每个资金账户：开账、年初、月初、月末余额，本月、本年的收支。
折旧、摊销、费用登记的摊销只算到最后记录那个月（以后的月份不先算）。"""
from rbase110 import *
from ledger110 import PRC, PR_N

PS = list(range(1, N_NAT + 1))
GSP = (4, 5, 7, 8, 9, 10, 11, 12, 13)          # 进利润表的归属码
YD_SPEC = ([('m', '月序'), ('act', '要算'), ('days', '天数'), ('ms', '月初'), ('me', '月末')]
           + [(f'S{x}', f'种猪群{n_}') for x, n_ in zip(PS, NATURES)]
           + [(f'A{x}', f'商品猪共同{n_}') for x, n_ in zip(PS, NATURES)]
           + [(f'B{x}', f'制造费用{n_}') for x, n_ in zip(PS, NATURES)]
           + [('AK', '共同饲料公斤'), ('BK', '制造饲料公斤'), ('SK', '种猪饲料公斤'), ('sdep', '种猪折旧'), ('sh0', '种猪月初头数'),
              ('sin', '种猪增加'), ('sout', '种猪减少'), ('sh1', '种猪月末头数'), ('shd', '种猪头日'), ('sdir', '种猪群直接费用'),
              ('sbB', '种猪群依据'), ('sumA', '依据A合计'), ('sumB', '依据B合计'), ('Atot', '共同合计'), ('Btot', '制造合计'), ('ssB', '种猪群份额')]
           + [(f'sa{x}', f'种猪群分到{n_}') for x, n_ in zip(PS, NATURES)]
           + [('salloc', '种猪群分到'), ('scost', '种猪群费用'), ('cin', '上月结转'), ('W', '断奶头数'), ('unit', '仔猪单位成本'),
              ('pout', '转出仔猪成本'), ('carry', '结转下月'), ('uaA', '共同没分出去'), ('uaB', '制造没分出去'),
              ('bH0', '批次月初头数'), ('bC0', '批次月初成本'), ('bbh', '外购头数'), ('bbc', '外购成本'), ('bwh', '断奶转入头数'),
              ('bwc', '断奶转入成本'), ('bgh', '盘盈头数')]
           + [(f'bn{x}', f'批次{n_}') for x, n_ in zip(PS, NATURES)]
           + [('bdir', '批次直接'), ('balloc', '批次分摊'), ('bdead', '死亡头数'), ('bloss', '盘亏头数'), ('bsold', '出售头数'),
              ('bsl', '屠宰头数'), ('bself', '自用头数'), ('bgilt', '转种猪头数'), ('bgv', '转种猪价值'), ('bsoldc', '出售成本'),
              ('bslc', '屠宰成本'), ('bselfc', '自用成本'), ('bdeadc', '死亡损失'), ('bclr', '清栏差额'), ('bH1', '批次月末头数'),
              ('bC1', '批次月末成本'), ('binkg', '进栏公斤'), ('boutkg', '出栏公斤'), ('bdkg', '死亡公斤'), ('bhd', '批次头日'),
              ('chs', '卖掉的种猪'), ('cvs', '卖掉的种猪净值'), ('ch8', '淘汰的种猪'), ('cv8', '淘汰净值'), ('ch9', '死亡的种猪'),
              ('cv9', '死亡净值')]
           + [(f'rv{t}', f'收入{n_}') for t, n_ in zip(range(1, 7), SALE_TYPES)]
           + [(f'cs{t}', f'成本{n_}') for t, n_ in zip(range(1, 7), SALE_TYPES)]
           + [(f'hs{t}', f'头数{n_}') for t, n_ in zip(range(1, 7), SALE_TYPES)]
           + [(f'ks{t}', f'公斤{n_}') for t, n_ in zip(range(1, 7), SALE_TYPES)]
           + [(f'g{g}', GS_NAMES[g]) for g in GSP]
           + [('dg', '资产处置收益'), ('fyall', '费用登记摊到这个月'), ('cfy', '费用登记累计')]
           + [(k, h) for k, h in PL_LINES] + [('cnp', '累计净利润')])
YD = cols_of(YD_SPEC)


def build_ydd(ws, r):
    ws['A1'] = f'月度底稿（隐藏）：开账起 {N_MON} 个月一行：费用池、种猪群、自繁仔猪成本、批次合计、利润表'
    for k, h in YD_SPEC:
        head(ws, 5, YD[k], h, helper=True)
    pr = lambda k: loc(PCD, PRC[k], D0, D0 + PR_N - 1)
    for m in range(1, N_MON + 1):
        rr = D0 + m - 1
        c = lambda x: f'{YD[x]}{rr}'
        up = lambda x: f'{YD[x]}{rr - 1}'
        act = c('act')
        g = lambda body: f'=IF({act}=0,0,{body})'

        def src(o, x):
            k_ = f'{(o * 10 + x) * 100 + m}'
            parts = [f'SUMIF(lyd_onk,{k_},lyd_cost)', f'SUMIF(pdd_onk,{k_},pdd_cost)', f'SUMIF({r.cg("onk")},{k_},{r.cg("dm")})',
                     f'SUMIF({r.zj("onk")},{k_},{r.zj("amt")})',
                     f'SUMIFS({r.fy("mamt_u")},{r.fy("ot")},{o},{r.fy("nat")},{x},{r.fy("s")},"<="&{m},{r.fy("e")},">"&{m})',
                     f'SUMIFS({r.fy("lamt")},{r.fy("ot")},{o},{r.fy("nat")},{x},{r.fy("e")},{m})']
            if x == 3:
                parts.append(f'SUMIF({r.gz("onk")},{k_},{r.gz("cost")})')
            if x == 5:
                parts += [f'SUMIFS({r.gd("mdep")},{r.gd("use_i")},{o},{r.gd("s1")},"<="&{m},{r.gd("end")},">="&{m},{r.gd("ok")},1)',
                          f'SUMIFS({r.gd("adj")},{r.gd("use_i")},{o},{r.gd("adjm")},{m},{r.gd("ok")},1)',
                          f'SUMIFS({r.tx("mamt")},{r.tx("use_i")},{o},{r.tx("s1")},"<="&{m},{r.tx("last")},">="&{m},{r.tx("ok")},1)',
                          f'SUMIFS({r.tx("adj")},{r.tx("use_i")},{o},{r.tx("last")},{m},{r.tx("ok")},1)']
            if o == 1 and x == 5:
                parts.append(c('sdep'))
            return '+'.join(parts)

        def period(gc):
            k_ = f'{gc * 100 + m}'
            parts = [f'SUMIF({r.zj("gk")},{k_},{r.zj("amt")})',
                     f'SUMIFS({r.fy("mamt_u")},{r.fy("ot")},{gc},{r.fy("s")},"<="&{m},{r.fy("e")},">"&{m})',
                     f'SUMIFS({r.fy("lamt")},{r.fy("ot")},{gc},{r.fy("e")},{m})']
            if gc in (4, 5):
                parts += [f'SUMIF(lyd_gk,{k_},lyd_cost)', f'SUMIF(pdd_gk,{k_},pdd_cost)', f'SUMIF({r.cg("gk")},{k_},{r.cg("dm")})',
                          f'SUMIF({r.gz("gk")},{k_},{r.gz("cost")})',
                          f'SUMIFS({r.gd("mdep")},{r.gd("use_i")},{gc},{r.gd("s1")},"<="&{m},{r.gd("end")},">="&{m},{r.gd("ok")},1)',
                          f'SUMIFS({r.gd("adj")},{r.gd("use_i")},{gc},{r.gd("adjm")},{m},{r.gd("ok")},1)',
                          f'SUMIFS({r.tx("mamt")},{r.tx("use_i")},{gc},{r.tx("s1")},"<="&{m},{r.tx("last")},">="&{m},{r.tx("ok")},1)',
                          f'SUMIFS({r.tx("adj")},{r.tx("use_i")},{gc},{r.tx("last")},{m},{r.tx("ok")},1)']
            return '+'.join(parts)

        kgsrc = lambda o: (f'SUMIFS({r.ly("kg")},{r.ly("ut")},{o},{r.ly("mi")},{m})+SUMIFS({r.pd("kg")},{r.pd("ut")},{o},{r.pd("mi")},{m})'
                           f'+SUMIFS({r.cg("kg")},{r.cg("ut")},{o},{r.cg("nat")},1,{r.cg("mi")},{m})')
        f = {
            'm': m,
            'act': f'=IF({m}<=最后月序号,1,0)',
            'ms': f'=DATE(YEAR(开账日期),MONTH(开账日期)+{m - 1},1)',
            'me': f'=EOMONTH({c("ms")},0)',
            'days': f'=DAY({c("me")})',
            'sdep': g(f'SUMIFS(zzd_dh,zzd_s1,"<="&{m},zzd_e,">="&{m})'
                      f'-SUMIFS({r.bd("sdh")},{r.bd("mi")},"<"&{m},{r.bd("mi")},">0",{r.bd("ss1")},"<="&{m},{r.bd("se")},">="&{m})'
                      f'-SUMIFS({r.xs("sdh")},{r.xs("mi")},"<"&{m},{r.xs("mi")},">0",{r.xs("ss1")},"<="&{m},{r.xs("se")},">="&{m})'),
            'AK': g(kgsrc(2)), 'BK': g(kgsrc(3)), 'SK': g(kgsrc(1)),
        }
        for o, pre in ((1, 'S'), (2, 'A'), (3, 'B')):
            for x in PS:
                f[f'{pre}{x}'] = g(src(o, x))
        cull = lambda col_, n_: (f'SUMIFS({r.bd(col_)},{r.bd("typ")},">=8",{upto(r.bd("mi"), n_)})'
                                 f'+SUMIFS({r.xs(col_)},{r.xs("sw")},">0",{upto(r.xs("mi"), n_)})')
        f.update({
            'sh0': f'=SUMIFS(zzd_h,zzd_im,"<"&{m})-({cull("heads", m - 1)})',
            'sin': f'=SUMIFS(zzd_h,zzd_im,{m})',
            'sout': (f'=SUMIFS({r.bd("heads")},{r.bd("typ")},">=8",{r.bd("mi")},{m})'
                     f'+SUMIFS({r.xs("heads")},{r.xs("sw")},">0",{r.xs("mi")},{m})'),
            'sh1': f'={c("sh0")}+{c("sin")}-{c("sout")}',
            'shd': g(f'MAX(0,{c("sh0")}*{c("days")}+SUMIFS(zzd_hdin,zzd_im,{m})+SUMIFS({r.bd("shd")},{r.bd("mi")},{m})'
                     f'+SUMIFS({r.xs("shd")},{r.xs("mi")},{m}))'),
            'sdir': '=' + '+'.join(c(f'S{x}') for x in PS),
            'sbB': g(f'CHOOSE(报_分摊码B,{c("shd")}*报_种猪系数,{c("S1")},{c("sdir")})'),
            'sumA': g(f'SUMIF({pr("cm")},{m},{pr("bA")})'),
            'sumB': g(f'SUMIF({pr("cm")},{m},{pr("bB")})+{c("sbB")}'),
            'Atot': '=' + '+'.join(c(f'A{x}') for x in PS),
            'Btot': '=' + '+'.join(c(f'B{x}') for x in PS),
            'ssB': f'=IF({c("sumB")}>0,{c("sbB")}/{c("sumB")},0)',
        })
        for x in PS:
            f[f'sa{x}'] = f'={c("ssB")}*{c(f"B{x}")}'
        f.update({
            'salloc': '=' + '+'.join(c(f'sa{x}') for x in PS),
            'scost': f'={c("sdir")}+{c("salloc")}',
            'cin': f'=SUMIFS({r.qc("amt")},{r.qc("it")},7,{r.qc("ok")},1)' if m == 1 else f'={up("carry")}',
            'W': f'=SUMIFS({r.bd("heads")},{r.bd("typ")},1,{r.bd("mi")},{m})',
            'unit': f'=IF({c("W")}>0,({c("cin")}+{c("scost")})/{c("W")},0)',
            'pout': f'=IF({c("W")}>0,{c("cin")}+{c("scost")},0)',
            'carry': f'={c("cin")}+{c("scost")}-{c("pout")}',
            'uaA': f'=IF({c("sumA")}>0,0,{c("Atot")})',
            'uaB': f'=IF({c("sumB")}>0,0,{c("Btot")})',
        })
        bsum = lambda col_: f'=SUMIF({pr("cm")},{m},{pr(col_)})'
        for kk, col_ in (('bH0', 'H0'), ('bC0', 'C0'), ('bbh', 'bh'), ('bbc', 'bc'), ('bwh', 'wh'), ('bwc', 'wc'), ('bgh', 'gh'),
                         ('bdir', 'dir'), ('balloc', 'alloc'), ('bdead', 'dead'), ('bloss', 'loss'), ('bsold', 'sold'), ('bsl', 'sl'),
                         ('bself', 'self'), ('bgilt', 'gilt'), ('bgv', 'gv'), ('bsoldc', 'soldc'), ('bslc', 'slc'), ('bselfc', 'selfc'),
                         ('bdeadc', 'deadc'), ('bclr', 'clr'), ('bH1', 'H1'), ('bC1', 'C1'), ('binkg', 'inkg'), ('boutkg', 'outkg'),
                         ('bdkg', 'dkg'), ('bhd', 'hd')):
            f[kk] = bsum(col_)
        for x in PS:
            f[f'bn{x}'] = f'=SUMIF({pr("cm")},{m},{pr(f"d{x}")})+SUMIF({pr("cm")},{m},{pr(f"a{x}")})'
        f.update({
            'chs': f'=SUMIFS({r.xs("heads")},{r.xs("sw")},">0",{r.xs("mi")},{m})',
            'cvs': f'=SUMIFS({r.xs("nv")},{r.xs("mi")},{m})',
            'ch8': f'=SUMIFS({r.bd("heads")},{r.bd("typ")},8,{r.bd("mi")},{m})',
            'cv8': f'=SUMIFS({r.bd("nv")},{r.bd("typ")},8,{r.bd("mi")},{m})',
            'ch9': f'=SUMIFS({r.bd("heads")},{r.bd("typ")},9,{r.bd("mi")},{m})',
            'cv9': f'=SUMIFS({r.bd("nv")},{r.bd("typ")},9,{r.bd("mi")},{m})',
        })
        for t in range(1, 7):
            k_ = t * 100 + m
            f[f'rv{t}'] = f'=SUMIF({r.xs("tk")},{k_},{r.xs("amt")})'
            f[f'cs{t}'] = f'=SUMIF(xsd_tk,{k_},xsd_cost)'
            f[f'hs{t}'] = f'=SUMIF(xsd_tk,{k_},xsd_h)'
            f[f'ks{t}'] = f'=SUMIF(xsd_tk,{k_},xsd_kg)'
        for gc in GSP:
            f[f'g{gc}'] = g(period(gc))
        f['dg'] = (f'=SUMIFS({r.gd("damt")},{r.gd("di")},{m},{r.gd("ok")},1)-SUMIFS({r.gd("cost")},{r.gd("di")},{m},{r.gd("ok")},1)'
                   f'+SUMIFS({r.gd("cumd")},{r.gd("di")},{m},{r.gd("ok")},1)')
        f['fyall'] = g(f'SUMIFS({r.fy("mamt_u")},{r.fy("s")},"<="&{m},{r.fy("e")},">"&{m})+SUMIFS({r.fy("lamt")},{r.fy("e")},{m})')
        f['cfy'] = f'={"" if m == 1 else up("cfy") + "+"}{c("fyall")}'
        leaf = {'r1': c('rv1'), 'r2': c('rv2'), 'r3': c('rv3'), 'r4': c('rv4'), 'r5': c('rv5'), 'r6': c('rv6'),
                'c1': f'{c("cs1")}+{c("cs5")}+{c("cs6")}', 'c2': f'{c("cs2")}+{c("cs3")}+{c("bslc")}', 'c3': c('cs4'),
                'c4': f'{c("cvs")}+{c("cv8")}', 'c5': c('g9'), 'c6': c('bclr'), 'c7': f'{c("uaA")}+{c("uaB")}', 'c8': c('bdeadc'),
                'e1': c('g5'), 'e2': f'{c("g4")}+{c("bselfc")}', 'e3': c('g7'), 'e4': c('g8'), 'o1': f'-{c("g12")}', 'o2': f'-{c("g13")}',
                'o3': c('dg'), 'o4': f'{c("g10")}+{c("cv9")}', 'it': c('g11')}
        for k, _ in PL_LINES:
            f[k] = '=' + (leaf[k] if k in leaf else pl_expr(lambda x: c(x), k))
        f['cnp'] = f'={"" if m == 1 else up("cnp") + "+"}{c("np")}'
        for k, v in f.items():
            helper(ws, rr, YD[k], v, INT if k in ('m', 'act', 'days') else DATE if k in ('ms', 'me') else
                   '0.000000' if k == 'ssB' else '#,##0.0000' if k == 'unit' else MONEY)
    for k, _ in YD_SPEC:
        nm(f'ydd_{k}', loc(ws.title, YD[k], D0, D0 + N_MON - 1))


# ===================================================================== 种猪底稿
ZB_SPEC = [('i', '行'), ('ok', '有效'), ('no', '编号'), ('typ', '类型'), ('src', '来源'), ('h', '头数'), ('ph', '每头原值'), ('pa', '每头已提'),
           ('d', '每头月折旧'), ('s1', '起提'), ('L', '要提月数'), ('e', '止提'), ('im', '入群月序'), ('dh', '每月折旧(全群)'),
           ('hdin', '入群头日'), ('eqp', '设备款'), ('r0', '开账头数'), ('rs', '年初头数'), ('rb', '月初头数'), ('re', '月末头数'),
           ('c0', '开账原值'), ('cs', '年初原值'), ('ce', '月末原值'), ('a0', '开账累计折旧'), ('as', '年初累计折旧'), ('ae', '月末累计折旧'),
           ('dm', '本月折旧'), ('chm', '本月淘汰死亡头数'), ('cnm', '本月淘汰死亡净值'), ('act', '列'), ('kk', '累计')]
ZB = cols_of(ZB_SPEC)


def build_zzd(ws, r):
    ws['A1'] = '种猪底稿（隐藏）：每个种猪台账行：开账、年初、月末的头数、原值、累计折旧，本月折旧、淘汰'
    for k, h in ZB_SPEC:
        head(ws, 5, ZB[k], h, helper=True)
    for i in range(1, N_ZZ + 1):
        rr = D0 + i - 1
        c = lambda x: f'{ZB[x]}{rr}'
        ok = c('ok')
        E = lambda k: f'N(INDEX({r.zz(k)},{i}))'
        cull = lambda n_: (f'SUMIFS({r.bd("heads")},{r.bd("sw")},{i},{r.bd("typ")},">=8",{upto(r.bd("mi"), n_)})'
                           f'+SUMIFS({r.xs("heads")},{r.xs("sw")},{i},{upto(r.xs("mi"), n_)})')
        rem = lambda n_: f'IF({ok}=0,0,IF({c("im")}<={n_},{c("h")},0)-({cull(n_)}))'
        nn = lambda n_: f'MIN({c("L")},MAX(0,MIN({n_},最后月序号)-{c("s1")}+1))'
        f = {
            'i': i,
            'ok': f'=IF(AND({E("ok")}=1,{E("h")}>0),1,0)',
            'no': f'=IF({ok}=0,"",INDEX({r.zz("no")},{i})&"")',
            'typ': f'=IF({ok}=0,"",INDEX({r.zz("type")},{i})&"")',
            'src': f'=IF({ok}=0,0,{E("src_i")})',
            'h': f'=IF({ok}=0,0,{E("h")})', 'ph': f'=IF({ok}=0,0,{E("ph")})', 'pa': f'=IF({ok}=0,0,{E("pa")})',
            'd': f'=IF({ok}=0,0,{E("d")})', 's1': f'=IF({ok}=0,{FAR},{E("s1")})', 'L': f'=IF({ok}=0,0,{E("L")})',
            'e': f'=IF({ok}=0,0,{E("e")})', 'im': f'=IF({ok}=0,{FAR},{E("im")})', 'dh': f'={c("d")}*{c("h")}',
            'hdin': (f'=IF(AND({ok}=1,{c("im")}>=1,ISNUMBER(INDEX({r.zz("din")},{i}))),{c("h")}*'
                     f'(DAY(EOMONTH(INDEX({r.zz("din")},{i}),0))-DAY(INDEX({r.zz("din")},{i}))+1),0)'),
            'eqp': f'=IF(AND({ok}=1,{c("src")}=1,{E("bh")}=0),{c("h")}*{c("ph")},0)',
            'r0': '=' + rem('0'), 'rs': '=' + rem('初序'), 'rb': '=' + rem('月初序'), 're': '=' + rem('末序'),
            'c0': f'={c("r0")}*{c("ph")}', 'cs': f'={c("rs")}*{c("ph")}', 'ce': f'={c("re")}*{c("ph")}',
            'a0': f'={c("r0")}*({c("pa")}+{c("d")}*{nn("0")})', 'as': f'={c("rs")}*({c("pa")}+{c("d")}*{nn("初序")})',
            'ae': f'={c("re")}*({c("pa")}+{c("d")}*{nn("末序")})',
            'dm': f'=IF(AND({ok}=1,本月序>=1,本月序<=最后月序号,本月序>={c("s1")},本月序<={c("e")}),{c("d")}*{c("rb")},0)',
            'chm': (f'=IF({ok}=0,0,SUMIFS({r.bd("heads")},{r.bd("sw")},{i},{r.bd("typ")},">=8",{r.bd("mi")},本月序)'
                    f'+SUMIFS({r.xs("heads")},{r.xs("sw")},{i},{r.xs("mi")},本月序))'),
            'cnm': (f'=IF({ok}=0,0,SUMIFS({r.bd("nv")},{r.bd("sw")},{i},{r.bd("typ")},">=8",{r.bd("mi")},本月序)'
                    f'+SUMIFS({r.xs("nv")},{r.xs("sw")},{i},{r.xs("mi")},本月序))'),
            'act': f'=IF(AND({ok}=1,{c("im")}<=末序,OR({c("re")}>0,{c("chm")}>0)),1,0)',
        }
        f['kk'] = f'={"0" if i == 1 else ZB["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, ZB[k], v, None if k in ('no', 'typ') else '0.0000' if k in ('d', 'dh') else
                   INT if k in ('i', 'ok', 'src', 'h', 's1', 'L', 'e', 'im', 'r0', 'rs', 'rb', 're', 'chm', 'act', 'kk') else MONEY)
    for k, _ in ZB_SPEC:
        nm(f'zzd_{k}', loc(ws.title, ZB[k], D0, D0 + N_ZZ - 1))


# ===================================================================== 资产底稿
GB_SPEC = [('i', '行'), ('ok', '有效'), ('no', '编号'), ('name', '名称'), ('use', '用途'), ('cost', '原值'), ('acq', '购置月序'), ('di', '处置月序'),
           ('s1', '起提'), ('end', '止提'), ('mdep', '月折旧'), ('adjm', '差额月'), ('adj', '差额'), ('base', '开账时已提'), ('new', '开账后买的'),
           ('damt', '处置价款'), ('h0', '开账在用'), ('hs', '年初在用'), ('he', '月末在用'), ('k0', '开账原值'), ('ks', '年初原值'), ('ke', '月末原值'),
           ('a0', '开账累计'), ('as', '年初累计'), ('ae', '月末累计'), ('dm', '本月折旧'), ('dy', '本年折旧'), ('act', '列'), ('kk', '累计')]
GB = cols_of(GB_SPEC)
TB_SPEC = [('i', '行'), ('ok', '有效'), ('no', '编号'), ('name', '名称'), ('use', '用途'), ('cost', '金额'), ('acq', '开始月序'), ('s1', '起摊'),
           ('last', '末月'), ('mamt', '月摊销'), ('adj', '差额'), ('base', '开账时已摊'), ('new', '开账后的'), ('h0', '开账有'), ('hs', '年初有'),
           ('he', '月末有'), ('l0', '开账未摊'), ('ls', '年初未摊'), ('le', '月末未摊'), ('dm', '本月摊销'), ('dy', '本年摊销'), ('act', '列'),
           ('kk', '累计')]
TB = cols_of(TB_SPEC, start=len(GB_SPEC) + 2)


def build_zcd(ws, r):
    ws['A1'] = '资产底稿（隐藏）：左边＝固定资产，右边＝长期待摊；开账、年初、月末的原值、累计折旧（已摊），本月、本年'
    for k, h in GB_SPEC:
        head(ws, 5, GB[k], h, helper=True)
    for k, h in TB_SPEC:
        head(ws, 5, TB[k], h, helper=True)
    ye = 'MIN(末序,最后月序号)'
    for i in range(1, N_GZC + 1):
        rr = D0 + i - 1
        c = lambda x: f'{GB[x]}{rr}'
        ok = c('ok')
        E = lambda k: f'N(INDEX({r.gd(k)},{i}))'
        held = lambda n_: f'IF(AND({ok}=1,{c("acq")}<={n_},{c("di")}>{n_}),1,0)'
        acc = lambda n_: (f'{c("base")}+{c("mdep")}*MAX(0,MIN({c("end")},MIN({n_},最后月序号))-{c("s1")}+1)'
                          f'+IF(AND({c("adjm")}>0,{c("adjm")}<=MIN({n_},最后月序号)),{c("adj")},0)')
        f = {
            'i': i,
            'ok': f'={E("ok")}',
            'no': f'=IF({ok}=0,"",INDEX({r.gd("no")},{i})&"")',
            'name': f'=IF({ok}=0,"",INDEX({r.gd("name")},{i})&"")',
            'use': f'=IF({ok}=0,0,{E("use_i")})',
            'cost': f'=IF({ok}=0,0,{E("cost")})', 'acq': f'=IF({ok}=0,{FAR},{E("acq")})', 'di': f'=IF({ok}=0,{FAR},{E("di")})',
            's1': f'=IF({ok}=0,{FAR},{E("s1")})', 'end': f'=IF({ok}=0,0,{E("end")})', 'mdep': f'=IF({ok}=0,0,{E("mdep")})',
            'adjm': f'=IF({ok}=0,0,{E("adjm")})', 'adj': f'=IF({ok}=0,0,{E("adj")})', 'base': f'=IF({ok}=0,0,{E("base")})',
            'new': f'=IF({ok}=0,0,{E("isnew")})', 'damt': f'=IF({ok}=0,0,{E("damt")})',
            'h0': '=' + held('0'), 'hs': '=' + held('初序'), 'he': '=' + held('末序'),
            'k0': f'={c("h0")}*{c("cost")}', 'ks': f'={c("hs")}*{c("cost")}', 'ke': f'={c("he")}*{c("cost")}',
            'a0': f'={c("h0")}*({acc("0")})', 'as': f'={c("hs")}*({acc("初序")})', 'ae': f'={c("he")}*({acc("末序")})',
            'dm': (f'=IF(OR({ok}=0,本月序<1,本月序>最后月序号),0,IF(AND(本月序>={c("s1")},本月序<={c("end")}),{c("mdep")},0)'
                   f'+IF(本月序={c("adjm")},{c("adj")},0))'),
            'dy': (f'=IF({ok}=0,0,{c("mdep")}*MAX(0,MIN({c("end")},{ye})-MAX({c("s1")},年起序)+1)'
                   f'+IF(AND({c("adjm")}>=年起序,{c("adjm")}<={ye},{c("adjm")}>0),{c("adj")},0))'),
            'act': f'=IF(AND({ok}=1,{c("acq")}<=末序,{c("di")}>=年起序),1,0)',
        }
        f['kk'] = f'={"0" if i == 1 else GB["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, GB[k], v, None if k in ('no', 'name') else INT if k in ('i', 'ok', 'use', 'acq', 'di', 's1', 'end', 'adjm', 'new',
                                                                                    'h0', 'hs', 'he', 'act', 'kk') else MONEY)
    for k, _ in GB_SPEC:
        nm(f'gdd_{k}', loc(ws.title, GB[k], D0, D0 + N_GZC - 1))
    for i in range(1, N_TX + 1):
        rr = D0 + i - 1
        c = lambda x: f'{TB[x]}{rr}'
        ok = c('ok')
        E = lambda k: f'N(INDEX({r.tx(k)},{i}))'
        held = lambda n_: f'IF(AND({ok}=1,{c("acq")}<={n_}),1,0)'
        done = lambda n_: (f'{c("base")}+{c("mamt")}*MAX(0,MIN({c("last")},MIN({n_},最后月序号))-{c("s1")}+1)'
                           f'+IF(AND({c("last")}>0,{c("last")}<=MIN({n_},最后月序号)),{c("adj")},0)')
        f = {
            'i': i,
            'ok': f'={E("ok")}',
            'no': f'=IF({ok}=0,"",INDEX({r.tx("no")},{i})&"")',
            'name': f'=IF({ok}=0,"",INDEX({r.tx("name")},{i})&"")',
            'use': f'=IF({ok}=0,0,{E("use_i")})',
            'cost': f'=IF({ok}=0,0,{E("cost")})', 'acq': f'=IF({ok}=0,{FAR},{E("acq")})', 's1': f'=IF({ok}=0,{FAR},{E("s1")})',
            'last': f'=IF({ok}=0,0,{E("last")})', 'mamt': f'=IF({ok}=0,0,{E("mamt")})', 'adj': f'=IF({ok}=0,0,{E("adj")})',
            'base': f'=IF({ok}=0,0,{E("base")})', 'new': f'=IF({ok}=0,0,{E("isnew")})',
            'h0': '=' + held('0'), 'hs': '=' + held('初序'), 'he': '=' + held('末序'),
            'l0': f'={c("h0")}*({c("cost")}-({done("0")}))', 'ls': f'={c("hs")}*({c("cost")}-({done("初序")}))',
            'le': f'={c("he")}*({c("cost")}-({done("末序")}))',
            'dm': (f'=IF(OR({ok}=0,本月序<1,本月序>最后月序号),0,IF(AND(本月序>={c("s1")},本月序<={c("last")}),{c("mamt")},0)'
                   f'+IF(本月序={c("last")},{c("adj")},0))'),
            'dy': (f'=IF({ok}=0,0,{c("mamt")}*MAX(0,MIN({c("last")},{ye})-MAX({c("s1")},年起序)+1)'
                   f'+IF(AND({c("last")}>=年起序,{c("last")}<={ye},{c("last")}>0),{c("adj")},0))'),
            'act': f'=IF(AND({ok}=1,{c("acq")}<=末序,OR({c("le")}>0.005,{c("dy")}<>0)),1,0)',
        }
        f['kk'] = f'={"0" if i == 1 else TB["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, TB[k], v, None if k in ('no', 'name') else INT if k in ('i', 'ok', 'use', 'acq', 's1', 'last', 'new', 'h0', 'hs',
                                                                                    'he', 'act', 'kk') else MONEY)
    for k, _ in TB_SPEC:
        nm(f'txd_{k}', loc(ws.title, TB[k], D0, D0 + N_TX - 1))


# ===================================================================== 往来底稿
WB_SPEC = [('p', '单位'), ('ok', '有效'), ('name', '名称'), ('type', '类型'), ('h0', '开账货款'), ('o0', '开账其他'), ('hs', '年初货款'),
           ('os', '年初其他'), ('he', '月末货款'), ('oe', '月末其他'), ('sm', '本月销售'), ('pm', '本月采购'), ('fm', '本月费用登记'),
           ('rm', '本月收款'), ('qm', '本月付款'), ('sy', '本年销售'), ('py', '本年采购'), ('fy', '本年费用登记'), ('ry', '本年收款'),
           ('qy', '本年付款'), ('oy', '本年其他往来'), ('act', '列'), ('kk', '累计')]
WB = cols_of(WB_SPEC)
SIDES = [('ar', '应收账款'), ('adv', '预收账款'), ('pre', '预付账款'), ('ap', '应付账款'), ('oar', '其他应收'), ('oap', '其他应付')]


def build_wlg(ws, r):
    ws['A1'] = '往来底稿（隐藏）：每个往来单位：货款余额（正＝对方欠我们）、其他往来余额，开账、年初、月末；本月、本年的发生'
    for k, h in WB_SPEC:
        head(ws, 5, WB[k], h, helper=True)
    for p in range(1, N_DW + 1):
        rr = D0 + p - 1
        c = lambda x: f'{WB[x]}{rr}'
        ok = c('ok')
        E = lambda k: f'N(INDEX({r.dw(k)},{p}))'

        def hb(n_):
            return (f'{c("h0")}+SUMIFS({r.xs("amt")},{r.xs("cp")},{p},{upto(r.xs("mi"), n_)})'
                    f'-SUMIFS({r.cg("a")},{r.cg("sp")},{p},{upto(r.cg("mi"), n_)})'
                    f'-SUMIFS({r.fy("ae")},{r.fy("p_i")},{p},{upto(r.fy("mi"), n_)})'
                    f'-SUMIFS({r.zj("net")},{r.zj("p_i")},{p},{r.zj("eff")},{CT["收客户款"]},{upto(r.zj("mi"), n_)})'
                    f'-SUMIFS({r.zj("net")},{r.zj("p_i")},{p},{r.zj("eff")},{CT["付供应商款"]},{upto(r.zj("mi"), n_)})')

        def ob(n_):
            return f'{c("o0")}-SUMIFS({r.zj("net")},{r.zj("p_i")},{p},{r.zj("eff")},{CT["往来款"]},{upto(r.zj("mi"), n_)})'

        def flow(rng_, val, key, lo, hi, extra=''):
            return f'SUMIFS({val},{rng_},{p}{extra},{mrange(key, lo, hi)})'
        mm = ('本月序', '本月序')
        yy = ('年起序', '末序')
        f = {
            'p': p,
            'ok': f'={E("ok")}',
            'name': f'=IF({ok}=0,"",INDEX({r.dw("name")},{p})&"")',
            'type': f'=IF({ok}=0,0,{E("type_i")})',
            'h0': f'=IF({ok}=0,0,{E("ar0")}-{E("ap0")})',
            'o0': f'=IF({ok}=0,0,{E("o0")})',
            'hs': f'=IF({ok}=0,0,{hb("初序")})', 'os': f'=IF({ok}=0,0,{ob("初序")})',
            'he': f'=IF({ok}=0,0,{hb("末序")})', 'oe': f'=IF({ok}=0,0,{ob("末序")})',
        }
        for sfx, (lo, hi) in (('m', mm), ('y', yy)):
            f['s' + sfx] = f'=IF({ok}=0,0,{flow(r.xs("cp"), r.xs("amt"), r.xs("mi"), lo, hi)})'
            f['p' + sfx] = f'=IF({ok}=0,0,{flow(r.cg("sp"), r.cg("a"), r.cg("mi"), lo, hi)})'
            f['f' + sfx] = f'=IF({ok}=0,0,{flow(r.fy("p_i"), r.fy("ae"), r.fy("mi"), lo, hi)})'
            f['r' + sfx] = f'=IF({ok}=0,0,{flow(r.zj("p_i"), r.zj("net"), r.zj("mi"), lo, hi, ","+r.zj("eff")+","+str(CT["收客户款"]))})'
            f['q' + sfx] = f'=IF({ok}=0,0,-{flow(r.zj("p_i"), r.zj("net"), r.zj("mi"), lo, hi, ","+r.zj("eff")+","+str(CT["付供应商款"]))})'
        f['oy'] = f'=IF({ok}=0,0,{c("oe")}-{c("os")})'
        f['act'] = (f'=IF(AND({ok}=1,OR(ABS({c("hs")})>0.005,ABS({c("he")})>0.005,ABS({c("os")})>0.005,ABS({c("oe")})>0.005,'
                    f'ABS({c("sy")})+ABS({c("py")})+ABS({c("fy")})+ABS({c("ry")})+ABS({c("qy")})>0.005)),1,0)')
        f['kk'] = f'={"0" if p == 1 else WB["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, WB[k], v, None if k == 'name' else INT if k in ('p', 'ok', 'type', 'act', 'kk') else MONEY)
    for k, _ in WB_SPEC:
        nm(f'wlg_{k}', loc(ws.title, WB[k], D0, D0 + N_DW - 1))


# ===================================================================== 账户底稿
ZH_SPEC = [('a', '账户'), ('ok', '有效'), ('name', '名称'), ('type', '类型'), ('b0', '开账余额'), ('bs', '年初余额'), ('bb', '月初余额'),
           ('be', '月末余额'), ('im', '本月收入'), ('om', '本月支出'), ('iy', '本年收入'), ('oy', '本年支出')]
ZH = cols_of(ZH_SPEC)


def build_zhd(ws, r):
    ws['A1'] = '账户底稿（隐藏）：每个资金账户：开账、年初、月初、月末余额，本月、本年的收入、支出（内部转账也算）'
    for k, h in ZH_SPEC:
        head(ws, 5, ZH[k], h, helper=True)
    for a in range(1, N_ACC + 1):
        rr = D0 + a - 1
        c = lambda x: f'{ZH[x]}{rr}'
        ok = c('ok')

        def bal(n_):
            return (f'{c("b0")}+SUMIFS({r.zj("net")},{r.zj("acc_i")},{a},{upto(r.zj("mi"), n_)})'
                    f'-SUMIFS({r.zj("net")},{r.zj("peer_i")},{a},{r.zj("eff")},{CT["内部转账"]},{upto(r.zj("mi"), n_)})')

        def io(sign, lo, hi):
            own = f'SUMIFS({r.zj("net")},{r.zj("acc_i")},{a},{r.zj("net")},"{sign}0",{mrange(r.zj("mi"), lo, hi)})'
            peer = (f'SUMIFS({r.zj("net")},{r.zj("peer_i")},{a},{r.zj("eff")},{CT["内部转账"]},{r.zj("net")},"{"<" if sign == ">" else ">"}0",'
                    f'{mrange(r.zj("mi"), lo, hi)})')
            return f'{own}-{peer}' if sign == '>' else f'-({own})+{peer}'
        f = {
            'a': a,
            'ok': f'=IF(AND(TRIM(INDEX({r.acc("name")},{a})&"")<>"",N(INDEX({r.acc("first")},{a}))=1),1,0)',
            'name': f'=IF({ok}=0,"",INDEX({r.acc("name")},{a})&"")',
            'type': f'=IF({ok}=0,0,N(INDEX({r.acc("type_i")},{a})))',
            'b0': f'=IF({ok}=0,0,N(INDEX({r.acc("open")},{a})))',
            'bs': f'=IF({ok}=0,0,{bal("初序")})', 'bb': f'=IF({ok}=0,0,{bal("月初序")})', 'be': f'=IF({ok}=0,0,{bal("末序")})',
            'im': f'=IF({ok}=0,0,{io(">", "本月序", "本月序")})', 'om': f'=IF({ok}=0,0,{io("<", "本月序", "本月序")})',
            'iy': f'=IF({ok}=0,0,{io(">", "年起序", "末序")})', 'oy': f'=IF({ok}=0,0,{io("<", "年起序", "末序")})',
        }
        for k, v in f.items():
            helper(ws, rr, ZH[k], v, None if k == 'name' else INT if k in ('a', 'ok', 'type') else MONEY)
    for k, _ in ZH_SPEC:
        nm(f'zhd_{k}', loc(ws.title, ZH[k], D0, D0 + N_ACC - 1))
