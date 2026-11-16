"""商砼 report book, hidden 底稿 sheets (part 2).
项目底稿: 每个工程项目一行：本月、本年的方量、收入、理论材料、盘亏、生产、运输、泵送分摊、直接费用、毛利；月末、年初的应收，
  账龄（按发货先后：收款先冲最早的）、按合同该收的和逾期、超信用额度、回款率。
往来底稿: 每个往来单位：开账、年初、月末的货款余额（正＝对方欠我们）、其他往来余额，本月、本年的发生。
车辆底稿: 每台车：本月、本年的趟数、方量、里程、加油、计件工资，资金流水按性质的费用，费用登记（按月摊）和折旧（选的那一年每个月）。
资产底稿: 每项固定资产、长期待摊：开账、年初、月初、月末的累计折旧（已摊）、在不在账上。
账户底稿: 每个资金账户：开账、年初、月初、月末余额，本月、本年的收支和转入转出。
对账底稿: 客户对账单、供应商对账单要列的行（按对账键：日期×100000＋来源＋行号，一行接一行用 MINIFS 找下一个）。"""
from rbasest import *

N_DZ = 120 if SMALL else 400            # 对账单最多列几行


# ===================================================================== 项目底稿
XS_SPEC = ([('p', '项目'), ('ok', '有效'), ('name', '名称'), ('cust', '客户'), ('cust_i', '客户序'), ('state_i', '状态'), ('ratio', '付款比例'),
            ('days', '账期'), ('limit', '信用额度'), ('ar0', '期初应收'), ('pre', '开账前供货')]
           + [(f'{k}{t}', f'{h}（{"本月" if t == "m" else "本年"}）') for t in ('m', 'y') for k, h in
              (('v', '发货方量'), ('sv', '结算方量'), ('a', '结算金额'), ('rv', '收入调整'), ('rev', '收入'), ('mc', '理论材料'), ('ls', '盘亏'),
               ('pr', '生产'), ('tr', '运输'), ('pu', '泵送'), ('d1', '直接成本'), ('gp', '毛利'), ('d2', '直接期间费用'), ('np', '项目利润'),
               ('ad', '应收调整'), ('got', '收款'))]
           + [('ars', '年初应收'), ('are', '月末应收'), ('billc', '累计结算'), ('adjc', '累计调整'), ('gotc', '累计收款'),
              ('s30', '30天内送货'), ('s90', '90天内'), ('s180', '180天内'), ('s365', '365天内'),
              ('b1', '30天以内'), ('b2', '31～90天'), ('b3', '91～180天'), ('b4', '181～365天'), ('b5', '一年以上'),
              ('due', '按合同该收'), ('od', '逾期'), ('olim', '超出信用额度'), ('rate', '回款率'), ('act', '列'), ('kk', '累计')])
XS = cols_of(XS_SPEC)


def build_xmd(ws, r):
    ws['A1'] = '项目底稿（隐藏）：每个工程项目一行：本月、本年的毛利，月末的应收、账龄、逾期'
    for k, h in XS_SPEC:
        head(ws, 5, XS[k], h, helper=True)
    for p in range(1, N_XM + 1):
        rr = D0 + p - 1
        c = lambda k: f'{XS[k]}{rr}'
        ok = c('ok')
        f = {
            'p': p,
            'ok': f'=N(INDEX({r.xm("ok")},{p}))',
            'name': f'=IF({ok}=0,"",INDEX({r.xm("name")},{p})&"")',
            'cust_i': f'=IF({ok}=0,0,N(INDEX({r.xm("cust_i")},{p})))',
            'cust': f'=IF({c("cust_i")}=0,"",INDEX({r.dw("name")},{c("cust_i")})&"")',
            'state_i': f'=IF({ok}=0,0,N(INDEX({r.xm("state_i")},{p})))',
            'ratio': f'=IF({ok}=0,0,N(INDEX({r.xm("ratio_u")},{p})))',
            'days': f'=IF({ok}=0,0,N(INDEX({r.xm("days_u")},{p})))',
            'limit': f'=IF({ok}=0,0,N(INDEX({r.xm("limit")},{p})))',
            'ar0': f'=IF({ok}=0,0,N(INDEX({r.xm("ar0")},{p})))',
            'pre': f'=IF({ok}=0,0,N(INDEX({r.xm("pre")},{p})))',
        }
        for t, crit in (('m', lambda rg: f'{rg},本月序'), ('y', lambda rg: mrange(rg, '年起序', '末序'))):
            G = lambda body: f'=IF({ok}=0,0,{body})'
            loc_ = lambda k: f'SUMIFS(fhd_{k},fhd_x,{p},{crit("fhd_m")})'
            f[f'v{t}'] = G(f'SUMIFS({r.fh("vol")},{r.fh("x")},{p},{crit(r.fh("mi"))})')
            f[f'sv{t}'] = G(f'SUMIFS({r.fh("svol")},{r.fh("x")},{p},{crit(r.fh("mi"))})')
            f[f'a{t}'] = G(f'SUMIFS({r.fh("amt")},{r.fh("x")},{p},{crit(r.fh("mi"))})')
            f[f'rv{t}'] = G(f'SUMIFS({r.tz("rv")},{r.tz("x")},{p},{crit(r.tz("mi"))})')
            f[f'rev{t}'] = f'={c("a" + t)}-{c("rv" + t)}'
            for k in ('mc', 'ls', 'pr', 'tr', 'pu'):
                f[f'{k}{t}'] = G(loc_(k))
            dz = lambda op: (f'SUMIFS({r.zj("amt")},{r.zj("x")},{p},{r.zj("dx")},">0",{r.zj("ot")},"{op}",{crit(r.zj("mi"))})'
                             f'+SUMIFS({r.fy("ae")},{r.fy("x")},{p},{r.fy("dx")},">0",{r.fy("ot")},"{op}",{crit(r.fy("s"))})')
            f[f'd1{t}'] = G(dz('<=3'))
            f[f'd2{t}'] = G(dz('>=4'))
            f[f'gp{t}'] = (f'={c("rev" + t)}-{c("mc" + t)}-{c("ls" + t)}-{c("pr" + t)}-{c("tr" + t)}-{c("pu" + t)}-{c("d1" + t)}')
            f[f'np{t}'] = f'={c("gp" + t)}-{c("d2" + t)}'
            f[f'ad{t}'] = G(f'SUMIFS({r.tz("ar")},{r.tz("x")},{p},{crit(r.tz("mi"))})')
            f[f'got{t}'] = G(f'SUMIFS({r.zj("net")},{r.zj("x")},{p},{r.zj("eff")},{CT["收客户款"]},{crit(r.zj("mi"))})')
        ar_at = lambda M: (f'IF({ok}=0,0,{c("ar0")}+SUMIFS({r.fh("amt")},{r.fh("x")},{p},{upto(r.fh("mi"), M)})'
                           f'-SUMIFS({r.tz("ar")},{r.tz("x")},{p},{upto(r.tz("mi"), M)})'
                           f'-SUMIFS({r.zj("net")},{r.zj("x")},{p},{r.zj("eff")},{CT["收客户款"]},{upto(r.zj("mi"), M)}))')
        f['ars'] = '=' + ar_at('初序')
        f['are'] = '=' + ar_at('末序')
        f['billc'] = f'=IF({ok}=0,0,SUMIFS({r.fh("amt")},{r.fh("x")},{p},{upto(r.fh("mi"), "末序")}))'
        f['adjc'] = f'=IF({ok}=0,0,SUMIFS({r.tz("ar")},{r.tz("x")},{p},{upto(r.tz("mi"), "末序")}))'
        f['gotc'] = f'=IF({ok}=0,0,SUMIFS({r.zj("net")},{r.zj("x")},{p},{r.zj("eff")},{CT["收客户款"]},{upto(r.zj("mi"), "末序")}))'
        for d in (30, 90, 180, 365):
            f[f's{d}'] = (f'=IF({ok}=0,0,SUMIFS({r.fh("amt")},{r.fh("x")},{p},{r.fh("mi")},">0",{r.fh("date_u")},">"&(月末-{d}),'
                          f'{r.fh("date_u")},"<="&月末)+IF(开账日期-1>月末-{d},{c("ar0")},0))')
        pos = f'MAX(0,{c("are")})'
        mn = lambda d: f'MIN({pos},{c("s" + str(d))})'
        f['b1'] = f'={mn(30)}'
        f['b2'] = f'={mn(90)}-{mn(30)}'
        f['b3'] = f'={mn(180)}-{mn(90)}'
        f['b4'] = f'={mn(365)}-{mn(180)}'
        f['b5'] = f'={pos}-{mn(365)}'
        f['due'] = (f'=IF({ok}=0,0,ROUND({c("ratio")}*({c("ar0")}+SUMIFS({r.fh("amt")},{r.fh("x")},{p},{r.fh("mi")},">0",'
                    f'{r.fh("date_u")},"<="&(月末-{c("days")}))),2)-{c("adjc")}-{c("gotc")})')
        f['od'] = f'=MIN({pos},MAX(0,{c("due")}))'
        f['olim'] = f'=IF(AND({c("limit")}>0,{c("are")}>{c("limit")}),{c("are")}-{c("limit")},0)'
        f['rate'] = (f'=IF({ok}=0,"",IFERROR((IF({c("pre")}>0,{c("pre")}-{c("ar0")},0)+{c("gotc")})'
                     f'/(IF({c("pre")}>0,{c("pre")},{c("ar0")})+{c("billc")}-{c("adjc")}),""))')
        f['act'] = (f'=IF(AND({ok}=1,OR({c("vy")}<>0,{c("ay")}<>0,{c("rvy")}<>0,{c("d1y")}<>0,{c("d2y")}<>0,ABS({c("are")})>0.005,'
                    f'ABS({c("ars")})>0.005,{c("goty")}<>0,{c("ady")}<>0)),1,0)')
        f['kk'] = f'={"0" if p == 1 else XS["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, XS[k], v, None if k in ('name', 'cust') else INT if k in ('p', 'ok', 'cust_i', 'state_i', 'days', 'act', 'kk')
                   else RATE if k in ('ratio', 'rate') else MONEY)
    for k, _ in XS_SPEC:
        nm(f'xmd_{k}', loc(ws.title, XS[k], D0, D0 + N_XM - 1))


# ===================================================================== 往来底稿
WS_SPEC = [('j', '单位'), ('ok', '有效'), ('name', '名称'), ('type_i', '类型'), ('ap0', '期初应付'), ('o0', '期初其他往来'), ('ar0s', '项目期初应收'),
           ('h0', '开账货款'), ('hs', '年初货款'), ('he', '月末货款'), ('oo', '开账其他往来'), ('os', '年初其他往来'), ('oe', '月末其他往来'),
           ('billm', '本月结算'), ('adjm', '本月调整'), ('gotm', '本月收款'), ('billy', '本年结算'), ('adjy', '本年调整'), ('goty', '本年收款'),
           ('buym', '本月采购费用'), ('paym', '本月付款'), ('offm', '本月抵付'), ('buyy', '本年采购费用'), ('payy', '本年付款'), ('offy', '本年抵付'),
           ('oinm', '本月其他往来'), ('oiny', '本年其他往来'), ('actc', '客户列'), ('kc', '客户累计'), ('acts', '供应商列'), ('ks', '供应商累计')]
WS = cols_of(WS_SPEC)


def build_wlg(ws, r):
    ws['A1'] = '往来底稿（隐藏）：每个往来单位：开账、年初、月末的货款余额（正＝对方欠我们）、其他往来，本月、本年的发生'
    for k, h in WS_SPEC:
        head(ws, 5, WS[k], h, helper=True)
    for j in range(1, N_DW + 1):
        rr = D0 + j - 1
        c = lambda k: f'{WS[k]}{rr}'
        ok = c('ok')

        def h_at(M):
            return (f'IF({ok}=0,0,{c("h0")}+SUMIFS({r.fh("amt")},{r.fh("c")},{j},{upto(r.fh("mi"), M)})'
                    f'-SUMIFS({r.tz("ar")},{r.tz("c")},{j},{upto(r.tz("mi"), M)})+SUMIFS({r.tz("ap")},{r.tz("p_i")},{j},{upto(r.tz("mi"), M)})'
                    f'-SUMIFS({r.zj("net")},{r.zj("hu")},{j},{r.zj("eff")},{CT["收客户款"]},{upto(r.zj("mi"), M)})'
                    f'-SUMIFS({r.zj("net")},{r.zj("hu")},{j},{r.zj("eff")},{CT["付供应商款"]},{upto(r.zj("mi"), M)})'
                    f'-SUMIFS({r.cg("amt")},{r.cg("sp")},{j},{upto(r.cg("mi"), M)})-SUMIFS({r.fy("ae")},{r.fy("p_i")},{j},{upto(r.fy("mi"), M)}))')

        def o_at(M):
            return f'IF({ok}=0,0,{c("oo")}-SUMIFS({r.zj("net")},{r.zj("hu")},{j},{r.zj("eff")},{CT["往来款"]},{upto(r.zj("mi"), M)}))'
        f = {
            'j': j,
            'ok': f'=N(INDEX({r.dw("ok")},{j}))',
            'name': f'=IF({ok}=0,"",INDEX({r.dw("name")},{j})&"")',
            'type_i': f'=IF({ok}=0,0,N(INDEX({r.dw("type_i")},{j})))',
            'ap0': f'=IF({ok}=0,0,N(INDEX({r.dw("ap0")},{j})))',
            'o0': f'=IF({ok}=0,0,N(INDEX({r.dw("o0")},{j})))',
            'ar0s': f'=IF({ok}=0,0,SUMIFS({r.xm("ar0")},{r.xm("cust_i")},{j},{r.xm("ok")},1))',
            'h0': f'=-{c("ap0")}+{c("ar0s")}',
            'hs': '=' + h_at('初序'), 'he': '=' + h_at('末序'),
            'oo': f'={c("o0")}',
            'os': '=' + o_at('初序'), 'oe': '=' + o_at('末序'),
        }
        for t, crit in (('m', lambda rg: f'{rg},本月序'), ('y', lambda rg: mrange(rg, '年起序', '末序'))):
            G = lambda body: f'=IF({ok}=0,0,{body})'
            f[f'bill{t}'] = G(f'SUMIFS({r.fh("amt")},{r.fh("c")},{j},{crit(r.fh("mi"))})')
            f[f'adj{t}'] = G(f'SUMIFS({r.tz("ar")},{r.tz("c")},{j},{crit(r.tz("mi"))})')
            f[f'got{t}'] = G(f'SUMIFS({r.zj("net")},{r.zj("hu")},{j},{r.zj("eff")},{CT["收客户款"]},{crit(r.zj("mi"))})')
            f[f'buy{t}'] = G(f'SUMIFS({r.cg("amt")},{r.cg("sp")},{j},{crit(r.cg("mi"))})+SUMIFS({r.fy("ae")},{r.fy("p_i")},{j},{crit(r.fy("mi"))})')
            f[f'pay{t}'] = G(f'-SUMIFS({r.zj("net")},{r.zj("hu")},{j},{r.zj("eff")},{CT["付供应商款"]},{crit(r.zj("mi"))})')
            f[f'off{t}'] = G(f'SUMIFS({r.tz("ap")},{r.tz("p_i")},{j},{crit(r.tz("mi"))})')
            f[f'oin{t}'] = G(f'-SUMIFS({r.zj("net")},{r.zj("hu")},{j},{r.zj("eff")},{CT["往来款"]},{crit(r.zj("mi"))})')
        any_ = lambda *ks: 'OR(' + ','.join(f'ABS({c(k)})>0.005' for k in ks) + ')'
        f['actc'] = f'=IF(AND({ok}=1,{c("type_i")}=1,{any_("hs", "he", "billy", "adjy", "goty")}),1,0)'
        f['kc'] = f'={"0" if j == 1 else WS["kc"] + str(rr - 1)}+{c("actc")}'
        f['acts'] = f'=IF(AND({ok}=1,{c("type_i")}<>1,{any_("hs", "he", "buyy", "payy", "offy")}),1,0)'
        f['ks'] = f'={"0" if j == 1 else WS["ks"] + str(rr - 1)}+{c("acts")}'
        for k, v in f.items():
            helper(ws, rr, WS[k], v, None if k == 'name' else INT if k in ('j', 'ok', 'type_i', 'actc', 'kc', 'acts', 'ks') else MONEY)
    for k, _ in WS_SPEC:
        nm(f'wlg_{k}', loc(ws.title, WS[k], D0, D0 + N_DW - 1))


# ===================================================================== 车辆底稿
CV_SPEC = ([('v', '车辆'), ('ok', '有效'), ('no', '车号'), ('kind_i', '类型'), ('own_i', '归属')]
           + [(f'{k}{t}', f'{h}（{"本月" if t == "m" else "本年"}）') for t in ('m', 'y') for k, h in
              (('t', '趟数'), ('vo', '方量'), ('km', '里程'), ('fu', '加油'), ('pc', '计件工资'), ('zf', '燃料动力'), ('zr', '维修配件'),
               ('zo', '其他费用'), ('fy', '费用登记'), ('dp', '折旧'), ('tot', '合计'))]
           + [(f'F{k}', f'费用登记{k}月') for k in range(1, 13)] + [(f'P{k}', f'折旧{k}月') for k in range(1, 13)]
           + [('act', '列'), ('kk', '累计')])
CV = cols_of(CV_SPEC)


def build_cld(ws, r):
    ws['A1'] = '车辆底稿（隐藏）：每台车：本月、本年的趟数、方量、里程、加油、费用；费用登记和折旧按选的那一年每个月算'
    for k, h in CV_SPEC:
        head(ws, 5, CV[k], h, helper=True)
    for k in range(1, 13):
        helper(ws, 4, CV[f'F{k}'], k, INT)
        helper(ws, 4, CV[f'P{k}'], k, INT)
    fk0, fk1 = CV['F1'], CV['F12']
    pk0, pk1 = CV['P1'], CV['P12']
    for v in range(1, N_CL + 1):
        rr = D0 + v - 1
        c = lambda k: f'{CV[k]}{rr}'
        ok = c('ok')
        f = {
            'v': v,
            'ok': f'=N(INDEX({r.cl("ok")},{v}))',
            'no': f'=IF({ok}=0,"",INDEX({r.cl("no")},{v})&"")',
            'kind_i': f'=IF({ok}=0,0,N(INDEX({r.cl("kind_i")},{v})))',
            'own_i': f'=IF({ok}=0,0,N(INDEX({r.cl("own_i")},{v})))',
        }
        for k in range(1, 13):
            mi = f'(年初月序+{k - 1})'
            gate = f'OR({ok}=0,{mi}<1,{mi}>{N_MON},{mi}>最后月序号)'
            f[f'F{k}'] = (f'=IF({gate},0,SUMIFS({r.fy("mamt_u")},{r.fy("v")},{v},{r.fy("s")},"<="&{mi},{r.fy("e")},">"&{mi})'
                          f'+SUMIFS({r.fy("lamt")},{r.fy("v")},{v},{r.fy("e")},{mi}))')
            f[f'P{k}'] = (f'=IF({gate},0,SUMIFS({r.gd("mdep")},{r.gd("veh_i")},{v},{r.gd("s1")},"<="&{mi},{r.gd("end")},">="&{mi},{r.gd("ok")},1)'
                          f'+SUMIFS({r.gd("adj")},{r.gd("veh_i")},{v},{r.gd("adjm")},{mi},{r.gd("ok")},1))')
        for t, crit in (('m', lambda rg: f'{rg},本月序'), ('y', lambda rg: mrange(rg, '年起序', '末序'))):
            G = lambda body: f'=IF({ok}=0,0,{body})'
            cy = lambda k: G(f'SUMIFS({r.cy(k)},{r.cy("v")},{v},{crit(r.cy("mi"))})')
            f[f't{t}'] = cy('trips')
            f[f'vo{t}'] = cy('vol')
            f[f'km{t}'] = cy('km')
            f[f'fu{t}'] = cy('fuel')
            f[f'pc{t}'] = cy('piece')
            zn = lambda n_: f'SUMIFS({r.zj("amt")},{r.zj("v")},{v},{r.zj("nat")},{n_},{crit(r.zj("mi"))})'
            f[f'zf{t}'] = G(zn(2))
            f[f'zr{t}'] = G(zn(3))
            f[f'zo{t}'] = G(f'SUMIFS({r.zj("amt")},{r.zj("v")},{v},{crit(r.zj("mi"))})-{zn(2)}-{zn(3)}')
            if t == 'm':
                f['fym'] = f'=IF(OR({ok}=0,本月序<1),0,INDEX(${fk0}{rr}:${fk1}{rr},选月))'
                f['dpm'] = f'=IF(OR({ok}=0,本月序<1),0,INDEX(${pk0}{rr}:${pk1}{rr},选月))'
            else:
                f['fyy'] = f'=SUMIF(${fk0}$4:${fk1}$4,"<="&选月,${fk0}{rr}:${fk1}{rr})'
                f['dpy'] = f'=SUMIF(${pk0}$4:${pk1}$4,"<="&选月,${pk0}{rr}:${pk1}{rr})'
            f[f'tot{t}'] = '=' + '+'.join(c(k + t) for k in ('pc', 'zf', 'zr', 'zo', 'fy', 'dp'))
        f['act'] = (f'=IF(AND({ok}=1,OR({c("ty")}<>0,{c("voy")}<>0,{c("kmy")}<>0,{c("fuy")}<>0,ABS({c("toty")})>0.005)),1,0)')
        f['kk'] = f'={"0" if v == 1 else CV["kk"] + str(rr - 1)}+{c("act")}'
        for k, val in f.items():
            helper(ws, rr, CV[k], val, None if k == 'no' else INT if k in ('v', 'ok', 'kind_i', 'own_i', 'act', 'kk', 'tm', 'ty') else MONEY)
    for k, _ in CV_SPEC:
        nm(f'cld_{k}', loc(ws.title, CV[k], D0, D0 + N_CL - 1))


# ===================================================================== 资产底稿
ZS_SPEC = [('i', '行'), ('src', '来源'), ('ok', '有效'), ('no', '编号'), ('name', '名称'), ('use_i', '归属'), ('veh', '车号'), ('cost', '原值'),
           ('acq', '购置月序'), ('di', '处置月序'), ('s1', '起提'), ('md', '月额'), ('base', '开账时已提'), ('endm', '止提'), ('adjm', '差额月'),
           ('adj', '差额'), ('damt', '处置价款'), ('acc0', '开账累计'), ('accs', '年初累计'), ('accb', '月初累计'), ('acce', '月末累计'),
           ('in0', '开账在账'), ('ins', '年初在账'), ('ine', '月末在账'), ('depm', '本月'), ('depy', '本年'), ('isnew', '开账后的'),
           ('dsp', '本年处置'), ('act', '列'), ('kk', '累计')]
ZS = cols_of(ZS_SPEC)
N_ZC = N_GZC + N_TX


def build_zcd(ws, r):
    ws['A1'] = '资产底稿（隐藏）：上面是固定资产，下面接长期待摊：开账、年初、月初、月末的累计折旧（已摊），在不在账上，本月、本年的折旧（摊销）'
    for k, h in ZS_SPEC:
        head(ws, 5, ZS[k], h, helper=True)
    for i in range(1, N_ZC + 1):
        rr = D0 + i - 1
        c = lambda k: f'{ZS[k]}{rr}'
        gd = i <= N_GZC
        er = R0 + (i - 1 if gd else i - 1 - N_GZC)
        X = (lambda k: r.cell(GZC, GDc[k], er)) if gd else (lambda k: r.cell(TX, TXc[k], er))
        ok = c('ok')
        acc = lambda M: (f'IF({ok}=0,0,{c("base")}+{c("md")}*MAX(0,MIN({c("endm")},{M})-{c("s1")}+1)'
                         f'+IF(AND({c("adjm")}>0,{c("adjm")}<={M}),{c("adj")},0))')
        inb = lambda M: f'IF(AND({ok}=1,{c("acq")}<={M},{c("di")}>{M}),1,0)'
        f = {
            'i': i, 'src': 1 if gd else 2,
            'ok': f'=N({X("ok")})',
            'no': f'=IF({ok}=0,"",{X("no")}&"")',
            'name': f'=IF({ok}=0,"",{X("name")}&"")',
            'use_i': f'=IF({ok}=0,0,N({X("use_i")}))',
            'veh': f'=IF({ok}=0,"",{X("veh")}&"")' if gd else '=""',
            'cost': f'=IF({ok}=0,0,N({X("cost")}))',
            'acq': f'=IF({ok}=0,0,N({X("acq")}))',
            'di': f'=IF({ok}=0,{FAR},N({X("di")}))' if gd else f'={FAR}',
            's1': f'=IF({ok}=0,{FAR},N({X("s1")}))',
            'md': f'=IF({ok}=0,0,N({X("mdep" if gd else "mamt")}))',
            'base': f'=IF({ok}=0,0,N({X("base")}))',
            'endm': f'=IF({ok}=0,0,N({X("end" if gd else "last")}))',
            'adjm': f'=IF({ok}=0,0,N({X("adjm")}))' if gd else f'=IF({ok}=0,0,IF(N({X("n")})>0,N({X("last")}),0))',
            'adj': f'=IF({ok}=0,0,N({X("adj")}))',
            'damt': f'=IF(OR({ok}=0,{c("di")}>={FAR}),0,N({X("damt")}))' if gd else '=0',
            'acc0': '=' + acc('0'), 'accs': '=' + acc('初序'), 'accb': '=' + acc('月初序'), 'acce': '=' + acc('末序'),
            'in0': '=' + inb('0'), 'ins': '=' + inb('初序'), 'ine': '=' + inb('末序'),
            'depm': f'=IF(本月序<1,0,{c("acce")}-{c("accb")})',
            'depy': f'={c("acce")}-{c("accs")}',
            'isnew': f'=IF(AND({ok}=1,{c("acq")}>=1),1,0)',
            'dsp': f'=IF(AND({ok}=1,{c("di")}>=年起序,{c("di")}<=末序),1,0)',
        }
        f['act'] = f'=IF(AND({ok}=1,OR({c("ine")}=1,{c("ins")}=1,{c("dsp")}=1)),1,0)'
        f['kk'] = f'={"0" if i == 1 else ZS["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, ZS[k], v, None if k in ('no', 'name', 'veh') else
                   MONEY if k in ('cost', 'md', 'base', 'adj', 'damt', 'acc0', 'accs', 'accb', 'acce', 'depm', 'depy') else INT)
    for k, _ in ZS_SPEC:
        nm(f'zcd_{k}', loc(ws.title, ZS[k], D0, D0 + N_ZC - 1))
    ROWS['zcd_tx0'] = D0 + N_GZC


# ===================================================================== 账户底稿
ZH_SPEC = [('a', '账户'), ('ok', '有效'), ('name', '名称'), ('type_i', '类型'), ('open', '期初'), ('bs', '年初余额'), ('bb', '月初余额'),
           ('be', '月末余额'), ('inm', '本月收入'), ('outm', '本月支出'), ('tim', '本月转入'), ('tom', '本月转出'),
           ('iny', '本年收入'), ('outy', '本年支出'), ('tiy', '本年转入'), ('toy', '本年转出'), ('act', '列'), ('kk', '累计')]
ZH = cols_of(ZH_SPEC)


def build_zhd(ws, r):
    ws['A1'] = '账户底稿（隐藏）：每个资金账户：年初、月初、月末余额，本月、本年的收支和内部转账'
    for k, h in ZH_SPEC:
        head(ws, 5, ZH[k], h, helper=True)
    T = CT['内部转账']
    for a in range(1, N_ACC + 1):
        rr = D0 + a - 1
        c = lambda k: f'{ZH[k]}{rr}'
        ok = c('ok')
        bal = lambda M: (f'IF({ok}=0,0,{c("open")}+SUMIFS({r.zj("net")},{r.zj("acc_i")},{a},{upto(r.zj("mi"), M)})'
                         f'-SUMIFS({r.zj("net")},{r.zj("peer_i")},{a},{r.zj("eff")},{T},{upto(r.zj("mi"), M)}))')
        f = {
            'a': a,
            'ok': f'=IF(AND(TRIM(INDEX({r.acc("name")},{a})&"")<>"",N(INDEX({r.acc("first")},{a}))=1),1,0)',
            'name': f'=IF({ok}=0,"",INDEX({r.acc("name")},{a})&"")',
            'type_i': f'=IF({ok}=0,0,N(INDEX({r.acc("type_i")},{a})))',
            'open': f'=IF({ok}=0,0,N(INDEX({r.acc("open")},{a})))',
            'bs': '=' + bal('初序'), 'bb': '=' + bal('月初序'), 'be': '=' + bal('末序'),
        }
        for t, crit in (('m', lambda rg: f'{rg},本月序'), ('y', lambda rg: mrange(rg, '年起序', '末序'))):
            G = lambda body: f'=IF({ok}=0,0,{body})'
            z = lambda cond: f'SUMIFS({r.zj("net")},{cond},{crit(r.zj("mi"))})'
            f[f'in{t}'] = G(z(f'{r.zj("acc_i")},{a},{r.zj("net")},">0",{r.zj("eff")},"<>{T}"'))
            f[f'out{t}'] = G('-' + z(f'{r.zj("acc_i")},{a},{r.zj("net")},"<0",{r.zj("eff")},"<>{T}"'))
            f[f'ti{t}'] = G(z(f'{r.zj("acc_i")},{a},{r.zj("net")},">0",{r.zj("eff")},{T}') + '-'
                            + z(f'{r.zj("peer_i")},{a},{r.zj("net")},"<0",{r.zj("eff")},{T}'))
            f[f'to{t}'] = G('-' + z(f'{r.zj("acc_i")},{a},{r.zj("net")},"<0",{r.zj("eff")},{T}') + '+'
                            + z(f'{r.zj("peer_i")},{a},{r.zj("net")},">0",{r.zj("eff")},{T}'))
        f['act'] = f'={ok}'
        f['kk'] = f'={"0" if a == 1 else ZH["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, ZH[k], v, None if k == 'name' else INT if k in ('a', 'ok', 'type_i', 'act', 'kk') else MONEY)
    for k, _ in ZH_SPEC:
        nm(f'zhd_{k}', loc(ws.title, ZH[k], D0, D0 + N_ACC - 1))


# ===================================================================== 对账底稿
DK_SPEC = [('k', '第几行'), ('a', '发货'), ('b', '调整'), ('c', '收款'), ('key', '对账键'), ('src', '来源'), ('row', '行'),
           ('sa', '采购'), ('sb', '费用登记'), ('sc', '抵付'), ('sd', '付款'), ('skey', '供应商对账键'), ('ssrc', '供应商来源'), ('srow', '供应商行')]
DK = cols_of(DK_SPEC)
BIG = '9E+15'


def build_dzd(ws, r):
    ws['A1'] = (f'对账底稿（隐藏）：客户对账单（A～G）、供应商对账单（H～N）要列的行：每一行找下一个对账键（日期×100000＋来源＋行号），'
                f'最多 {N_DZ} 行')
    for k, h in DK_SPEC:
        head(ws, 5, DK[k], h, helper=True)
    for k in range(1, N_DZ + 1):
        rr = D0 + k - 1
        c = lambda x: f'{DK[x]}{rr}'
        prev = '0' if k == 1 else f'{DK["key"]}{rr - 1}'
        sprev = '0' if k == 1 else f'{DK["skey"]}{rr - 1}'
        stop = 'FALSE' if k == 1 else f'{prev}=0'
        sstop = 'FALSE' if k == 1 else f'{sprev}=0'
        dates = lambda rng: f'{rng},">="&对_起,{rng},"<="&对_止'
        sdates = lambda rng: f'{rng},">="&供_起,{rng},"<="&供_止'

        def two(rk, rx, rc, extra=''):
            ex = ',' + extra if extra else ''
            return (f'=IF(OR(对_模式=0,{stop}),0,IF(对_模式=1,_xlfn.MINIFS({rk},{rk},">"&{prev},{rx},对_项目序{ex},{dates(rk.replace("_sk", "_date_u"))}),'
                    f'_xlfn.MINIFS({rk},{rk},">"&{prev},{rc},对_客户序{ex},{dates(rk.replace("_sk", "_date_u"))})))')
        f = {
            'k': k,
            'a': two(r.fh('sk'), r.fh('x'), r.fh('c')),
            'b': two(r.tz('sk'), r.tz('x'), r.tz('c'), f'{r.tz("typ")},"<=6"'),
            'c': two(r.zj('sk'), r.zj('x'), r.zj('hu'), f'{r.zj("eff")},{CT["收客户款"]}'),
        }
        r.fh('date_u'), r.tz('date_u'), r.zj('date_u')
        mn = f'MIN(IF({c("a")}>0,{c("a")},{BIG}),IF({c("b")}>0,{c("b")},{BIG}),IF({c("c")}>0,{c("c")},{BIG}))'
        f['key'] = f'=IF({mn}={BIG},0,{mn})'
        off = f'MOD({c("key")},100000)'
        f['src'] = f'=IF({c("key")}=0,0,IF({off}<{SK_OFF["tz"]},1,IF({off}<{SK_OFF["zj"]},2,3)))'
        f['row'] = f'=IF({c("key")}=0,0,{off}-CHOOSE({c("src")},{SK_OFF["fh"]},{SK_OFF["tz"]},{SK_OFF["zj"]}))'
        gate = f'OR(供_单位序=0,{sstop})'
        f['sa'] = f'=IF({gate},0,_xlfn.MINIFS({r.cg("sk")},{r.cg("sk")},">"&{sprev},{r.cg("sp")},供_单位序,{sdates(r.cg("date_u"))}))'
        f['sb'] = f'=IF({gate},0,_xlfn.MINIFS({r.fy("sk")},{r.fy("sk")},">"&{sprev},{r.fy("p_i")},供_单位序,{sdates(r.fy("date_u"))}))'
        f['sc'] = (f'=IF({gate},0,_xlfn.MINIFS({r.tz("sk")},{r.tz("sk")},">"&{sprev},{r.tz("p_i")},供_单位序,{r.tz("typ")},8,'
                   f'{sdates(r.tz("date_u"))}))')
        f['sd'] = (f'=IF({gate},0,_xlfn.MINIFS({r.zj("sk")},{r.zj("sk")},">"&{sprev},{r.zj("hu")},供_单位序,{r.zj("eff")},{CT["付供应商款"]},'
                   f'{sdates(r.zj("date_u"))}))')
        smn = (f'MIN(IF({c("sa")}>0,{c("sa")},{BIG}),IF({c("sb")}>0,{c("sb")},{BIG}),IF({c("sc")}>0,{c("sc")},{BIG}),'
               f'IF({c("sd")}>0,{c("sd")},{BIG}))')
        f['skey'] = f'=IF({smn}={BIG},0,{smn})'
        soff = f'MOD({c("skey")},100000)'
        f['ssrc'] = (f'=IF({c("skey")}=0,0,IF({soff}<{SK_OFF["fy"]},1,IF({soff}<{SK_OFF["tz"]},2,IF({soff}<{SK_OFF["zj"]},3,4))))')
        f['srow'] = f'=IF({c("skey")}=0,0,{soff}-CHOOSE({c("ssrc")},{SK_OFF["cg"]},{SK_OFF["fy"]},{SK_OFF["tz"]},{SK_OFF["zj"]}))'
        for x, v in f.items():
            helper(ws, rr, DK[x], v, '0' if x in ('a', 'b', 'c', 'key', 'sa', 'sb', 'sc', 'sd', 'skey') else INT)
    for x, _ in DK_SPEC:
        nm(f'dzd_{x}', loc(ws.title, DK[x], D0, D0 + N_DZ - 1))
