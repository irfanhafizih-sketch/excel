"""Hidden calculation sheets of the A083 report book (all per store; 店1..店3 = the three stores in 基础资料):
  配件底稿 — 配件精品 进销存 per store per month of the 首页 year (月末 = 盘点登记的 or rolled forward; 盘点差异), year start
  资产底稿 — fixed assets and 长期待摊: depreciation / amortisation, held cost and accumulated amounts, disposals
  车辆底稿 — every vehicle: in stock / 试驾车 at 年初 and 月末, 库龄, 试驾车 accumulated depreciation, list flags (单车核算, 整车库存)
  往来底稿 — every 往来单位: 货款／返利返佣／其他往来／融资借款 per store at 年初 and 月末, the 首页 store's 本年借方、贷方
  月度底稿 — every 利润表 line per store per month (and before the year, for 未分配利润)"""
from rbase83 import *

N_SLOT = {'销售费用': 12, '管理费用': 16, '财务费用': 5, '税金及附加': 3, '收入': 6}   # 利润表 lines per 归属 (more go to an 其他 line)


def ymcrit(m):
    return 'c_lty' if m == 'pre' else f'(选年*100+{m})'


def guard(m, body):
    return '=' + body if m == 'pre' else f'=IF({m}>选月,0,{body})'


# ===================================================================================== 配件底稿
def kd_row(k, m):
    return D0 + (k - 1) * 13 + m


def build_kd(ws, r):
    pj, sh, pt, pd = r.pj, r.sh, r.pt, r.pd
    ws['A1'] = '配件底稿（隐藏）：每家店每个月的配件精品进销存（成本）；第 0 月＝年初'
    heads(ws, 5, 'A', ['店序', '月', '门店', '年月', '入库', '售后领用', '配套领用', '', '', '', '净流入', '', '有登记', '登记库存', '', '月末库存', '盘点差异',
                       '上次登记', '基数', '期间净流入', '', '年前净流入', '年前盘点差异'])
    for k in range(1, N_ST + 1):
        inv0 = r.at(JC, f'${STc["inv0"]}${ST0 + k - 1}')

        def flows(crit):
            y = lambda rng: ','.join(f'{rng},{c_}' for c_ in crit)
            return (f'SUMIFS({pj("amt")},{pj("ok")},1,{pj("store")},$C{{rr}},{y(pj("ym"))})'
                    f'-SUMIFS({sh("pcost")},{sh("ok")},1,{sh("store")},$C{{rr}},{y(sh("ym"))})'
                    f'-SUMIFS({pt("cost")},{pt("ok")},1,{pt("stock")},1,{pt("store_u")},$C{{rr}},{y(pt("ym"))})')
        for m in range(0, 13):
            rr = kd_row(k, m)
            helper(ws, rr, 'A', k)
            helper(ws, rr, 'B', m)
            helper(ws, rr, 'C', f'={st(k)}')
            helper(ws, rr, 'D', 0 if m == 0 else f'=选年*100+{m}', INT)
            if m == 0:
                helper(ws, rr, 'R', f'=SUMPRODUCT(MAX(({pd("store")}=$C{rr})*({pd("dup")}=0)*({pd("ym")}<年初月)*({pd("ym")}>=开账月)*{pd("ym")}))', INT)
                helper(ws, rr, 'S', f'=IF($R{rr}>0,SUMIFS({pd("amt")},{pd("store")},$C{rr},{pd("ym")},$R{rr},{pd("dup")},0),N({inv0}))', MONEY)
                helper(ws, rr, 'T', '=' + flows([f'">"&$R{rr}', 'c_lty']).replace('{rr}', str(rr)), MONEY)
                helper(ws, rr, 'P', f'=$S{rr}+$T{rr}', MONEY)
                helper(ws, rr, 'V', '=' + flows(['c_lty']).replace('{rr}', str(rr)), MONEY)
                helper(ws, rr, 'W', f'=N({inv0})+$V{rr}-$P{rr}', MONEY)
                helper(ws, rr, 'Q', 0, MONEY)
                continue
            g = lambda body: f'=IF({m}>选月,0,{body})'
            helper(ws, rr, 'E', g(f'SUMIFS({pj("amt")},{pj("ok")},1,{pj("store")},$C{rr},{pj("ym")},$D{rr})'), MONEY)
            helper(ws, rr, 'F', g(f'SUMIFS({sh("pcost")},{sh("ok")},1,{sh("store")},$C{rr},{sh("ym")},$D{rr})'), MONEY)
            helper(ws, rr, 'G', g(f'SUMIFS({pt("cost")},{pt("ok")},1,{pt("stock")},1,{pt("store_u")},$C{rr},{pt("ym")},$D{rr})'), MONEY)
            helper(ws, rr, 'K', f'=$E{rr}-$F{rr}-$G{rr}', MONEY)
            helper(ws, rr, 'M', g(f'IF(AND($D{rr}>=开账月,COUNTIFS({pd("store")},$C{rr},{pd("ym")},$D{rr},{pd("dup")},0)>0),1,0)'), INT)
            helper(ws, rr, 'N', f'=IF($M{rr}=1,SUMIFS({pd("amt")},{pd("store")},$C{rr},{pd("ym")},$D{rr},{pd("dup")},0),0)', MONEY)
            helper(ws, rr, 'P', f'=IF({m}>选月,$P{rr - 1},IF($M{rr}=1,$N{rr},$P{rr - 1}+$K{rr}))', MONEY)
            helper(ws, rr, 'Q', f'=IF({m}>选月,0,$P{rr - 1}+$K{rr}-$P{rr})', MONEY)


# ===================================================================================== 资产底稿（固定资产、长期待摊）
ADc = Cols(AD, 'ad', (GD1 - R0 + 1) + (TX1 - R0 + 1))


def build_ad(ws, r):
    C = ADc
    C.reset()
    ws['A1'] = '资产底稿（隐藏）：固定资产（种类 1）和长期待摊（种类 2）的折旧摊销、月末和年初在账的金额、处置'
    keys = [('kind', '种类'), ('no', '编号'), ('store', '门店'), ('name', '名称'), ('cat', '类别'), ('buy', '购置/开始'), ('cost', '原值'),
            ('mdep', '月折旧摊销'), ('s0', '起提序'), ('n', '月数'), ('last', '末月序'), ('adj', '末月差额'), ('end', '止提序'), ('di', '处置序'),
            ('base', '开账已提'), ('cum_disp', '处置时累计'), ('acq', '发生序'), ('disp_amt', '处置价款'), ('act', '计入'),
            ('p1', '份额1'), ('p2', '份额2'), ('p3', '份额3'), ('cumA', '年初累计'), ('cumM', '月末累计'), ('dep_m', '本月'), ('dep_y', '本年'),
            ('heldA', '年初在账'), ('heldM', '月末在账'), ('disp_ym', '处置年月'), ('disp_pl', '处置损益'), ('dispA', '处置款(年初)'),
            ('dispM', '处置款(月末)'), ('newA', '开账后发生(年初)'), ('newM', '开账后发生(月末)'), ('show', '列出'), ('cnt', '列出序')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    nfa = GD1 - R0 + 1
    for i in range(nfa + TX1 - R0 + 1):
        rr = D0 + i
        c = lambda k: f'${C[k]}{rr}'
        if i < nfa:
            er = R0 + i
            g = lambda col_: r.at(GD, f'{col_}{er}')
            f = {'kind': 1, 'no': f'={g("A")}&""', 'store': f'={g("B")}&""', 'name': f'={g("C")}&""', 'cat': f'={g("D")}&""',
                 'buy': f'=IF(ISNUMBER({g("E")}),{g("E")},"")', 'cost': f'=N({g("F")})'}
            for k, ek in (('mdep', 'mdep'), ('s0', 's0'), ('n', 'n'), ('last', 'last'), ('adj', 'last_adj'), ('end', 'end'), ('di', 'disp_i'),
                          ('base', 'base'), ('cum_disp', 'cum_disp'), ('acq', 'acq'), ('p1', 'p1'), ('p2', 'p2'), ('p3', 'p3')):
                f[k] = f'=N({g(GDc[ek])})'
            f['disp_amt'] = f'=N({g("K")})'
            f['act'] = f'=IF(AND({c("name")}<>"",{c("cost")}>0,{c("acq")}>0,{c("di")}>=开账月序),1,0)'
        else:
            er = R0 + i - nfa
            g = lambda col_: r.at(TX, f'{col_}{er}')
            f = {'kind': 2, 'no': f'={g("A")}&""', 'store': f'={g("B")}&""', 'name': f'={g("C")}&""', 'cat': '长期待摊',
                 'buy': f'=IF(ISNUMBER({g("E")}),{g("E")},"")', 'cost': f'=N({g("D")})'}
            for k, ek in (('mdep', 'mamt'), ('s0', 's0'), ('n', 'n'), ('last', 'last'), ('adj', 'last_adj'), ('end', 'last'), ('base', 'base'),
                          ('acq', 'acq'), ('p1', 'p1'), ('p2', 'p2'), ('p3', 'p3')):
                f[k] = f'=N({g(TXc[ek])})'
            f.update({'di': FAR, 'cum_disp': 0, 'disp_amt': 0})
            f['act'] = f'=IF(AND({c("name")}<>"",{c("cost")}>0,{c("acq")}>0),1,0)'

        def cumf(X):
            return (f'=IF({c("act")}=0,0,{c("base")}+{c("mdep")}*MAX(0,MIN({X},{c("end")})-{c("s0")}+1)*({c("n")}>0)'
                    f'+IF(AND({c("n")}>0,{c("last")}<={X},{c("last")}<={c("di")}),{c("adj")},0))')
        f.update({
            'cumA': cumf('年初点'), 'cumM': cumf('本月序'),
            'dep_m': f'=IF({c("act")}=0,0,IF(AND({c("n")}>0,{c("s0")}<=本月序,{c("end")}>=本月序),{c("mdep")},0)'
                     f'+IF(AND({c("n")}>0,{c("last")}=本月序,{c("last")}<={c("di")}),{c("adj")},0))',
            'dep_y': f'={c("cumM")}-{c("cumA")}',
            'heldA': f'=IF(AND({c("act")}=1,{c("acq")}<=年初点,{c("di")}>年初点),1,0)',
            'heldM': f'=IF(AND({c("act")}=1,{c("acq")}<=本月序,{c("di")}>本月序),1,0)',
            'disp_ym': f'=IF(AND({c("act")}=1,{c("di")}<{FAR}),INT({c("di")}/12)*100+MOD({c("di")},12)+1,0)',
            'disp_pl': f'=IF({c("disp_ym")}=0,0,{c("disp_amt")}-({c("cost")}-{c("cum_disp")}))',
            'dispA': f'=IF(AND({c("act")}=1,{c("di")}<=年初点),{c("disp_amt")},0)',
            'dispM': f'=IF(AND({c("act")}=1,{c("di")}<=本月序),{c("disp_amt")},0)',
            'newA': f'=IF(AND({c("act")}=1,{c("acq")}>=开账月序,{c("acq")}<=年初点),{c("cost")},0)',
            'newM': f'=IF(AND({c("act")}=1,{c("acq")}>=开账月序,{c("acq")}<=本月序),{c("cost")},0)',
            'show': f'=IF(AND({c("act")}=1,{c("di")}>=年初序,{c("acq")}<=本月序),1,0)',
            'cnt': f'={c("show")}' if i == 0 else f'=${C["cnt"]}{rr - 1}+{c("show")}',
        })
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)


def ad_dep(k, X, kind):
    """depreciation (kind 1) or amortisation (kind 2) of month index X for store k"""
    a = ADc.nm
    return (f'SUMPRODUCT(({a("kind")}={kind})*{a("act")}*{a("p" + str(k))}*{a("mdep")}*({a("n")}>0)*({a("s0")}<={X})*({a("end")}>={X}))'
            f'+SUMPRODUCT(({a("kind")}={kind})*{a("act")}*{a("p" + str(k))}*{a("adj")}*({a("n")}>0)*({a("last")}={X})*({a("last")}<={a("di")}))')


def demo_dep(r, k, X):
    """试驾车 depreciation of month index X for store k (straight from 车辆台账)"""
    v = r.vh
    return (f'SUMPRODUCT(({v("st_i")}={k})*{v("is_demo")}*{v("dmdep")}*({v("dm_n")}>0)*({v("dm_s0")}<={X})*({v("dm_end")}>={X}))'
            f'+SUMPRODUCT(({v("st_i")}={k})*{v("is_demo")}*{v("dm_adj")}*({v("dm_n")}>0)*({v("dm_last")}={X})*({v("dm_last")}<={v("sale_mi")}))')


# ===================================================================================== 车辆底稿
VDc = Cols(VD, 'vd', VH1 - R0 + 1)


def build_vd(ws, r):
    C = VDc
    C.reset()
    v = lambda k, er: r.at(VH, f'{VHc[k]}{er}')
    ws['A1'] = '车辆底稿（隐藏）：每台车年初、月末在不在库存、是不是试驾车，库龄，试驾车累计折旧；单车核算、整车库存要列的车'
    keys = [('k', '序号'), ('ok', '有效'), ('st', '店序'), ('ym', '入库年月'), ('date', '入库日期'), ('sym', '销售年月'), ('demo_ym', '试驾年月'),
            ('is_demo', '是试驾车'), ('cost', '成本'), ('stockA', '年初在库'), ('stockM', '月末在库'), ('demoA', '年初试驾车'), ('demoM', '月末试驾车'),
            ('accA', '试驾累计折旧(年初)'), ('accM', '试驾累计折旧(月末)'), ('age', '库龄(月末)'), ('sel', '选店'), ('newsale', '新车销售'),
            ('dc', '单车核算列出'), ('dc_cnt', '单车核算序'), ('kc', '库存列出'), ('kc_cnt', '库存序'), ('dm', '试驾车列出'), ('dm_cnt', '试驾车序')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    for i in range(VH1 - R0 + 1):
        rr, er = D0 + i, R0 + i
        c = lambda k: f'${C[k]}{rr}'
        vv = lambda k: v(k, er)

        def acc(X):
            return (f'IF({c("is_demo")}=0,0,{vv("dbase")}+{vv("dmdep")}*MAX(0,MIN({X},{vv("dm_end")})-{vv("dm_s0")}+1)*({vv("dm_n")}>0)'
                    f'+IF(AND({vv("dm_n")}>0,{vv("dm_last")}<={X},{vv("dm_last")}<={vv("sale_mi")}),{vv("dm_adj")},0))')
        f = {'k': i + 1, 'ok': f'=N({vv("ok")})', 'st': f'=N({vv("st_i")})', 'ym': f'=N({vv("ym")})', 'date': f'=IF({c("ok")}=1,{vv("date")},"")',
             'sym': f'=N({vv("sym")})', 'demo_ym': f'=N({vv("demo_ym")})', 'is_demo': f'=N({vv("is_demo")})', 'cost': f'=N({vv("cost")})',
             'stockA': f'=IF(AND({c("ok")}=1,{c("ym")}<=年初点月,OR({c("sym")}=0,{c("sym")}>年初点月),OR({c("is_demo")}=0,{c("demo_ym")}>年初点月)),1,0)',
             'stockM': f'=IF(AND({c("ok")}=1,{c("ym")}<=本月,OR({c("sym")}=0,{c("sym")}>本月),OR({c("is_demo")}=0,{c("demo_ym")}>本月)),1,0)',
             'demoA': f'=IF(AND({c("is_demo")}=1,{c("demo_ym")}<=年初点月,OR({c("sym")}=0,{c("sym")}>年初点月)),1,0)',
             'demoM': f'=IF(AND({c("is_demo")}=1,{c("demo_ym")}<=本月,OR({c("sym")}=0,{c("sym")}>本月)),1,0)',
             'accA': '=' + acc('年初点'), 'accM': '=' + acc('本月序'),
             'age': f'=IF({c("stockM")}=1,月末-{c("date")},0)',
             'sel': f'=IF(OR(选店序=0,{c("st")}=选店序),1,0)',
             'newsale': f'=IF(AND({c("ok")}=1,{c("sym")}>0,{c("is_demo")}=0),1,0)',
             'dc': f'=IF(AND({c("newsale")}=1,{c("sel")}=1,{c("sym")}>=dc_from,{c("sym")}<=dc_to),1,0)',
             'kc': f'=IF(AND({c("stockM")}=1,{c("sel")}=1),1,0)',
             'dm': f'=IF(AND({c("is_demo")}=1,{c("sel")}=1,{c("demo_ym")}<=本月,OR({c("sym")}=0,{c("sym")}>=年初月)),1,0)'}
        for flag, cnt in (('dc', 'dc_cnt'), ('kc', 'kc_cnt'), ('dm', 'dm_cnt')):
            f[cnt] = f'={c(flag)}' if i == 0 else f'=${C[cnt]}{rr - 1}+{c(flag)}'
        for k, val in f.items():
            helper(ws, rr, C[k], val, DATE if k == 'date' else None)
    for k in C.m:
        C.nm(k)


# ===================================================================================== 往来底稿
WDc = Cols(WD, 'wd', WL1 - R0 + 1)
DIMS = ('h', 'r', 'o', 'l')                  # 货款、返利返佣、其他往来、融资借款
BAL = [(t, k, d) for t in DIMS for k in range(1, N_ST + 1) for d in ('A', 'M')]
PAYABLE_KINDS = ['厂家', '供应商', '服务方']


def party_flows(r, t, k, p, X, win=None):
    """balance contributions of dimension t (h r o l) for store k and party p (None = every row, for the totals) up to ym criterion X;
    win=(lo, hi) instead gives the 借方 / 贷方 flows of the window (returns (dr, cr) for t='h')."""
    zj, vh, xs, pt, sh, pj, fl, fy, qw = r.zj, r.vh, r.xs, r.pt, r.sh, r.pj, r.fl, r.fy, r.qw
    S, ak = st(k), f'a{k}'
    P = lambda col_: f',{col_},{p}' if p else ''
    Y = lambda rng: f',{rng},{X}' + (f',{rng},">="&年初月' if win else '')
    if t == 'h':
        plus = [f'SUMIFS({xs("price")},{xs("ok")},1,{xs("store")},{S}{P(xs("payer_u"))}{Y(xs("ym"))})',
                f'-SUMIFS({xs("loan")},{xs("ok")},1,{xs("store")},{S}{P(xs("payer_u"))}{Y(xs("ym"))})',
                f'SUMIFS({xs("loan")},{xs("ok")},1,{xs("store")},{S}{P(xs("loan_org"))}{Y(xs("ym"))})',
                f'SUMIFS({pt("rev")},{pt("ok")},1,{pt("store_u")},{S}{P(pt("payer_u"))}{Y(pt("ym"))})',
                f'SUMIFS({sh("total")},{sh("ok")},1,{sh("inner")},0,{sh("store")},{S}{P(sh("payer_u"))}{Y(sh("ym"))})',
                f'SUMIFS({fy(ak)},{fy("type")},"收入"{P(fy("party"))}{Y(fy("ym"))})',
                f'SUMIFS({vh("fin_amt")},{vh("fpost")},1,{vh("st_i")},{k}{P(vh("maker_u"))}{Y(vh("fin_ym"))})',
                f'SUMIFS({fl("c" + str(k))}{P(fl("maker"))}{Y(fl("cym"))})']
        minus = [f'SUMIFS({vh("price")},{vh("post")},1,{vh("st_i")},{k}{P(vh("maker_u"))}{Y(vh("ym"))})',
                 f'SUMIFS({vh("extra")},{vh("post")},1,{vh("st_i")},{k}{P(vh("extra_u"))}{Y(vh("ym"))})',
                 f'SUMIFS({pt("cost")},{pt("ok")},1,{pt("stock")},0,{pt("store_u")},{S}{P(pt("vendor"))}{Y(pt("ym"))})',
                 f'SUMIFS({sh("ocost")},{sh("ok")},1,{sh("store")},{S}{P(sh("vendor"))}{Y(sh("ym"))})',
                 f'SUMIFS({pj("amt")},{pj("ok")},1,{pj("store")},{S}{P(pj("vendor"))}{Y(pj("ym"))})',
                 f'SUMIFS({fy(ak)},{fy("type")},"费用"{P(fy("party"))}{Y(fy("ym"))})']
        zjs = [f'SUMIFS({zj(ak)},{zj("type")},"{ty}"{P(zj("party"))}{Y(zj("ym"))}' for ty in ('收款', '付款')]
        if win:
            out_ = '+'.join(f'{z},{zj(ak)},"<0")' for z in zjs)          # 我们付出去的（含退款）：对方欠的增加
            in_ = '+'.join(f'{z},{zj(ak)},">0")' for z in zjs)           # 对方付来的
            dr = '+'.join(plus).replace('+-', '-') + f'-({out_})'
            cr = '+'.join(minus) + f'+{in_}'
            return dr, cr
        opening = f'SUMIFS({qw("h")},{qw("store")},{S}{P(qw("party"))})'
        return opening + '+' + '+'.join(plus).replace('+-', '-') + '-' + '-'.join(minus) + '-' + '-'.join(z + ')' for z in zjs)
    if t == 'r':
        return (f'SUMIFS({qw("r")},{qw("store")},{S}{P(qw("party"))})+SUMIFS({fl(ak)}{P(fl("maker"))}{Y(fl("ym"))})'
                f'-SUMIFS({fl("c" + str(k))}{P(fl("maker"))}{Y(fl("cym"))})'
                f'+SUMIFS({pt("reb")},{pt("ok")},1,{pt("store_u")},{S}{P(pt("reb_org"))}{Y(pt("ym"))})'
                f'-SUMIFS({zj(ak)},{zj("type")},"收返利返佣"{P(zj("party"))}{Y(zj("ym"))})')
    if t == 'o':
        return f'SUMIFS({qw("o")},{qw("store")},{S}{P(qw("party"))})-SUMIFS({zj(ak)},{zj("type")},"往来"{P(zj("party"))}{Y(zj("ym"))})'
    return (f'SUMIFS({qw("l")},{qw("store")},{S}{P(qw("party"))})'
            f'+SUMIFS({vh("fin_amt")},{vh("fpost")},1,{vh("st_i")},{k}{P(vh("fin_org"))}{Y(vh("fin_ym"))})'
            f'+SUMIFS({zj(ak)},{zj("type")},"借入"{P(zj("party"))}{Y(zj("ym"))})+SUMIFS({zj(ak)},{zj("type")},"还款"{P(zj("party"))}{Y(zj("ym"))})')


def build_wd(ws, r):
    C = WDc
    C.reset()
    zj, vh, xs, pt, sh, pj, fl, fy, qw = r.zj, r.vh, r.xs, r.pt, r.sh, r.pj, r.fl, r.fy, r.qw
    ws['A1'] = '往来底稿（隐藏）：每个往来单位每家店的货款、返利返佣、其他往来、融资借款（年初、月末），首页门店的本年借方贷方；名称重复的只算第一个'
    lab = {'h': '货款', 'r': '返利', 'o': '其他', 'l': '融资'}
    keys = [('k', '序号'), ('name', '名称'), ('kind', '类型'), ('cls', '分类'), ('first', '第一个'), ('act', '有发生')]
    keys += [(f'{t}{k}{d}', f'{lab[t]}{k}{"年初" if d == "A" else "月末"}') for t, k, d in BAL]
    keys += [(f'sel_{t}{d}', f'选店{lab[t]}{"年初" if d == "A" else "月末"}') for t in DIMS for d in ('A', 'M')]
    keys += [(f'{x}{k}', f'{"借方" if x == "dr" else "贷方"}{k}') for x in ('dr', 'cr') for k in range(1, N_ST + 1)]
    keys += [('dr_y', '本年借方'), ('cr_y', '本年贷方'), ('show', '列出'), ('cnt', '列出序')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    sources = [qw('party'), vh('maker_u'), vh('extra_u'), vh('fin_org'), xs('payer_u'), xs('loan_org'), pt('payer_u'), pt('vendor'), pt('reb_org'),
               sh('payer_u'), sh('vendor'), pj('vendor'), fl('maker'), fy('party'), zj('party')]
    for i in range(1, WL1 - R0 + 2):
        rr, er = D0 + i - 1, R0 + i - 1
        c = lambda k: f'${C[k]}{rr}'
        w = lambda col_: r.at(WL, f'{col_}{er}')
        p = c('name')
        f = {'k': i, 'name': f'={w(WLc["name"])}&""', 'kind': f'={w(WLc["kind"])}&""',
             'cls': f'=IF(ISNUMBER(MATCH({c("kind")},{{"客户","二级网点","金融机构","保险公司"}},0)),1,IF(ISNUMBER(MATCH({c("kind")},{{"厂家","供应商","服务方"}},0)),2,'
                    f'IF({c("kind")}="员工",3,4)))',
             'first': f'=IF({p}="",0,IF(COUNTIF(${C["name"]}$5:{C["name"]}{rr - 1},{p})=0,1,0))'}
        cnts = '+'.join(f'COUNTIF({x},{p})' for x in sources)
        f['act'] = f'=IF({c("first")}=0,0,IF({cnts}>0,1,0))'
        for t, k, d in BAL:
            f[f'{t}{k}{d}'] = f'=IF({c("act")}=0,0,{party_flows(r, t, k, p, "c_lty" if d == "A" else "c_le")})'
        for t in DIMS:
            for d in ('A', 'M'):
                f[f'sel_{t}{d}'] = '=' + sel3([c(f'{t}{k}{d}') for k in range(1, N_ST + 1)])
        # 本年的借方贷方：期末－年初的拆分（借方＝对方欠的增加／我们付出去的；贷方＝对方付来的／我们欠的增加）
        for k in range(1, N_ST + 1):
            dr, cr = party_flows(r, 'h', k, p, '"<="&本月', win=True)
            f[f'dr{k}'] = f'=IF({c("act")}=0,0,{dr})'
            f[f'cr{k}'] = f'=IF({c("act")}=0,0,{cr})'
        f['dr_y'] = '=' + sel3([c(f'dr{k}') for k in range(1, N_ST + 1)])
        f['cr_y'] = '=' + sel3([c(f'cr{k}') for k in range(1, N_ST + 1)])
        f['show'] = (f'=IF(OR(ABS({c("sel_hA")})>0.005,ABS({c("sel_hM")})>0.005,ABS({c("dr_y")})>0.005,ABS({c("cr_y")})>0.005,ABS({c("sel_rM")})>0.005,'
                     f'ABS({c("sel_oM")})>0.005,ABS({c("sel_lM")})>0.005),1,0)')
        f['cnt'] = f'={c("show")}' if i == 1 else f'=${C["cnt"]}{rr - 1}+{c("show")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)
    # totals per store (every row, also those whose 往来单位 is blank / not in the list) → the difference is 待查
    w_ = C.nm
    col0 = C.i + 1
    for j, (t, k, d) in enumerate(BAL):
        body = party_flows(r, t, k, None, 'c_lty' if d == 'A' else 'c_le')
        cl = CL(col0 + j)
        helper(ws, 3, cl, f'tot_{t}{k}{d}')
        helper(ws, 4, cl, '=' + body, MONEY)
        nm(f'tot_{t}{k}{d}', f"'{WD}'!${cl}$4")
        cu = CL(col0 + len(BAL) + j)
        helper(ws, 3, cu, f'u_{t}{k}{d}')
        helper(ws, 4, cu, f'=tot_{t}{k}{d}-SUM({w_(f"{t}{k}{d}")})', MONEY)
        nm(f'u_{t}{k}{d}', f"'{WD}'!${cu}$4")


# ===================================================================================== 月度底稿
MDc = {}                 # key -> row
MD_COL0 = 5              # E: store 1 month 1


def md_col(k, m):
    return CL(MD_COL0 + 36 + k - 1) if m == 'pre' else CL(MD_COL0 + (k - 1) * 12 + m - 1)


def slot_keys(grp):
    return [f's_{grp}_{i}' for i in range(1, N_SLOT[grp] + 1)]


SLOT_GROUPS = ['销售费用', '管理费用', '财务费用', '税金及附加']


def build_md(ws, r):
    zj, xs, pt, sh, fl, fy, lb, vh = r.zj, r.xs, r.pt, r.sh, r.fl, r.fy, r.lb, r.vh
    a = ADc.nm
    MDc.clear()
    ws['A1'] = '月度底稿（隐藏）：利润表每一行、每家店、首页年份的每个月（月份以后为 0），最后三栏是年前累计（开账到上年末）'
    heads(ws, 5, 'A', ['行', '项目', '类别', '部门'])
    for k in range(1, N_ST + 1):
        for m in range(1, 13):
            h = head(ws, 5, md_col(k, m), m, helper=True)
            h.number_format = MONTH_HDR
        head(ws, 5, md_col(k, 'pre'), '年前', helper=True)
        ws.cell(4, col(md_col(k, 1)), f'=店名{k}').font = F_SECTION
        ws.cell(4, col(md_col(k, 'pre')), f'=店名{k}').font = F_SECTION
    rows = []

    def add(key, label, fn, slot=None):
        rows.append((key, label, fn, slot))
    S = st
    Y = ymcrit
    add('car_rev', '新车销售收入', lambda k, m: f'SUMIFS({xs("price")},{xs("newsale")},1,{xs("store")},{S(k)},{xs("ym")},{Y(m)})')
    add('pt_rev', '配套业务收入（精品、装潢、保险、上牌、金融…）', lambda k, m: f'SUMIFS({pt("rev")},{pt("ok")},1,{pt("store_u")},{S(k)},{pt("ym")},{Y(m)})')
    add('pt_reb', '保险、金融返佣收入', lambda k, m: f'SUMIFS({pt("reb")},{pt("ok")},1,{pt("store_u")},{S(k)},{pt("ym")},{Y(m)})')
    add('sh_rev', '售后维修收入', lambda k, m: f'SUMIFS({sh("total")},{sh("ok")},1,{sh("inner")},0,{sh("store")},{S(k)},{sh("ym")},{Y(m)})')
    add('rev', '营业收入合计', lambda k, m: '+'.join(ref(x, k, m) for x in ('car_rev', 'pt_rev', 'pt_reb', 'sh_rev')))
    add('car_cost', '新车销售成本', lambda k, m: f'SUMIFS({xs("cost")},{xs("newsale")},1,{xs("store")},{S(k)},{xs("ym")},{Y(m)})')
    add('rebate', '减：厂家返利', lambda k, m: f'SUMIFS({fl("a" + str(k))},{fl("ym")},{Y(m)})')
    add('pt_cost', '配套业务成本', lambda k, m: f'SUMIFS({pt("cost")},{pt("ok")},1,{pt("store_u")},{S(k)},{pt("ym")},{Y(m)})')
    add('sh_cost', '售后成本（配件、外协）', lambda k, m: f'SUMIFS({sh("pcost")},{sh("ok")},1,{sh("inner")},0,{sh("store")},{S(k)},{sh("ym")},{Y(m)})'
                                                     f'+SUMIFS({sh("ocost")},{sh("ok")},1,{sh("inner")},0,{sh("store")},{S(k)},{sh("ym")},{Y(m)})')
    add('pj_diff', '配件盘点差异', lambda k, m: (f"'{KD}'!$W${kd_row(k, 0)}" if m == 'pre' else f"'{KD}'!$Q${kd_row(k, m)}"))
    add('cost', '营业成本合计', lambda k, m: f'{ref("car_cost", k, m)}-{ref("rebate", k, m)}+{ref("pt_cost", k, m)}+{ref("sh_cost", k, m)}+{ref("pj_diff", k, m)}')
    add('gross', '毛利', lambda k, m: f'{ref("rev", k, m)}-{ref("cost", k, m)}')
    add('gp_car', '新车毛利（含返利）', lambda k, m: f'{ref("car_rev", k, m)}-{ref("car_cost", k, m)}+{ref("rebate", k, m)}')
    add('gp_pt', '配套毛利（含返佣）', lambda k, m: f'{ref("pt_rev", k, m)}+{ref("pt_reb", k, m)}-{ref("pt_cost", k, m)}')
    add('gp_sh', '售后毛利', lambda k, m: f'{ref("sh_rev", k, m)}-{ref("sh_cost", k, m)}-{ref("pj_diff", k, m)}')

    def slot_fn(key):
        return lambda k, m: (f'IF($C{MDc[key]}="",0,-SUMIFS({zj("a" + str(k))},{zj("cat")},$C{MDc[key]},{zj("type")},"费用",{zj("ym")},{Y(m)})'
                             f'+SUMIFS({fy("a" + str(k))},{fy("cat")},$C{MDc[key]},{fy("type")},"费用",{fy("ym")},{Y(m)}))')
    for key in slot_keys('销售费用'):
        add(key, None, slot_fn(key), slot=('销售费用', int(key.rsplit('_', 1)[1])))
    add('demo_dep', '试驾车折旧', lambda k, m: (f'SUMPRODUCT(({VDc.nm("st")}={k})*{VDc.nm("is_demo")}*({VDc.nm("accA")}-{vh("dbase")}))' if m == 'pre'
                                              else demo_dep(r, k, f'(选年*12+{m - 1})')))
    add('inner', '内部维修整备（配件、外协）', lambda k, m: f'SUMIFS({sh("pcost")},{sh("ok")},1,{sh("inner")},1,{sh("store")},{S(k)},{sh("ym")},{Y(m)})'
                                                       f'+SUMIFS({sh("ocost")},{sh("ok")},1,{sh("inner")},1,{sh("store")},{S(k)},{sh("ym")},{Y(m)})')
    add('exp_s', '销售费用合计', lambda k, m: f'SUM({rng_md(slot_keys("销售费用"), k, m)})+{ref("demo_dep", k, m)}+{ref("inner", k, m)}')
    for key in slot_keys('管理费用'):
        add(key, None, slot_fn(key), slot=('管理费用', int(key.rsplit('_', 1)[1])))
    all_slots = [x for g in SLOT_GROUPS for x in slot_keys(g)]
    add('exp_x', '其他费用类别（超出上面的）', lambda k, m: (f'-SUMIFS({zj("a" + str(k))},{zj("type")},"费用",{zj("ym")},{Y(m)})'
                                                    f'+SUMIFS({fy("a" + str(k))},{fy("type")},"费用",{fy("ym")},{Y(m)})-('
                                                    + '+'.join(f'SUM({rng_md(slot_keys(g), k, m)})' for g in SLOT_GROUPS) + ')'))
    add('fa_dep', '固定资产折旧', lambda k, m: (f'SUMPRODUCT(({a("kind")}=1)*{a("act")}*{a("p" + str(k))}*({a("cumA")}-{a("base")}))' if m == 'pre'
                                             else ad_dep(k, f'(选年*12+{m - 1})', 1)))
    add('tx_amort', '长期待摊摊销', lambda k, m: (f'SUMPRODUCT(({a("kind")}=2)*{a("act")}*{a("p" + str(k))}*({a("cumA")}-{a("base")}))' if m == 'pre'
                                              else ad_dep(k, f'(选年*12+{m - 1})', 2)))
    add('exp_g', '管理费用合计', lambda k, m: f'SUM({rng_md(slot_keys("管理费用"), k, m)})+{ref("exp_x", k, m)}+{ref("fa_dep", k, m)}+{ref("tx_amort", k, m)}')
    for key in slot_keys('财务费用'):
        add(key, None, slot_fn(key), slot=('财务费用', int(key.rsplit('_', 1)[1])))
    add('exp_f', '财务费用合计', lambda k, m: f'SUM({rng_md(slot_keys("财务费用"), k, m)})')
    for key in slot_keys('税金及附加'):
        add(key, None, slot_fn(key), slot=('税金及附加', int(key.rsplit('_', 1)[1])))
    add('exp_t', '税金及附加合计', lambda k, m: f'SUM({rng_md(slot_keys("税金及附加"), k, m)})')
    add('opex', '期间费用合计', lambda k, m: '+'.join(ref(x, k, m) for x in ('exp_s', 'exp_g', 'exp_f', 'exp_t')))
    add('op', '营业利润', lambda k, m: f'{ref("gross", k, m)}-{ref("opex", k, m)}')

    def inc_fn(key):
        return lambda k, m: (f'IF($C{MDc[key]}="",0,SUMIFS({zj("a" + str(k))},{zj("cat")},$C{MDc[key]},{zj("type")},"收入",{zj("ym")},{Y(m)})'
                             f'+SUMIFS({fy("a" + str(k))},{fy("cat")},$C{MDc[key]},{fy("type")},"收入",{fy("ym")},{Y(m)}))')
    for key in slot_keys('收入'):
        add(key, None, inc_fn(key), slot=('收入', int(key.rsplit('_', 1)[1])))
    add('inc_x', '其他收入类别（超出上面的）', lambda k, m: (f'SUMIFS({zj("a" + str(k))},{zj("type")},"收入",{zj("ym")},{Y(m)})'
                                                    f'+SUMIFS({fy("a" + str(k))},{fy("type")},"收入",{fy("ym")},{Y(m)})-SUM({rng_md(slot_keys("收入"), k, m)})'))
    add('disp_fa', '固定资产处置损益', lambda k, m: (f'SUMPRODUCT(({a("kind")}=1)*{a("p" + str(k))}*{a("disp_pl")}*({a("disp_ym")}<年初月)*({a("disp_ym")}>0))'
                                               if m == 'pre' else f'SUMPRODUCT(({a("kind")}=1)*{a("p" + str(k))}*{a("disp_pl")}*({a("disp_ym")}=选年*100+{m}))'))
    add('disp_demo', '试驾车处置损益', lambda k, m: f'SUMIFS({vh("demo_pl")},{vh("st_i")},{k},{vh("sym")},{Y(m)})')
    add('other', '营业外收支合计', lambda k, m: f'SUM({rng_md(slot_keys("收入"), k, m)})+{ref("inc_x", k, m)}+{ref("disp_fa", k, m)}+{ref("disp_demo", k, m)}')
    add('profit', '利润', lambda k, m: f'{ref("op", k, m)}+{ref("other", k, m)}')
    add('units', '新车销量（台）', lambda k, m: f'COUNTIFS({xs("newsale")},1,{xs("store")},{S(k)},{xs("ym")},{Y(m)})')
    add('sh_cnt', '售后台次', lambda k, m: f'SUMIFS({sh("cnt_u")},{sh("ok")},1,{sh("inner")},0,{sh("store")},{S(k)},{sh("ym")},{Y(m)})')
    first_exp, last_exp = None, None
    for i, (key, label, fn, slot) in enumerate(rows):
        MDc[key] = D0 + i
    first_exp, last_exp = MDc[slot_keys('销售费用')[0]], MDc[slot_keys('税金及附加')[-1]]
    dept = lambda dname: (lambda k, m: f'SUMIF($D${first_exp}:$D${last_exp},"{dname}",{md_col(k, m)}{first_exp}:{md_col(k, m)}{last_exp})')
    rows.append(('dept_s', '销售部费用', lambda k, m: dept('销售')(k, m) + f'+{ref("demo_dep", k, m)}+{ref("inner", k, m)}', None))
    rows.append(('dept_a', '售后部费用', dept('售后'), None))
    rows.append(('dept_p', '公共费用', lambda k, m: f'{ref("opex", k, m)}-{ref("dept_s", k, m)}-{ref("dept_a", k, m)}', None))
    for i, (key, label, fn, slot) in enumerate(rows):
        MDc[key] = D0 + i
    for key, label, fn, slot in rows:
        rr = MDc[key]
        helper(ws, rr, 'A', key)
        if slot:
            typ, n = slot
            helper(ws, rr, 'C', f'=IFERROR(INDEX({lb("name")},MATCH("{typ}#{n}",{lb("key")},0))&"","")')
            helper(ws, rr, 'B', f'=$C{rr}')
            helper(ws, rr, 'D', f'=IF($C{rr}="","",IFERROR(INDEX({lb("dept_u")},MATCH($C{rr},{lb("name")},0))&"","公共"))')
        else:
            helper(ws, rr, 'B', label)
        for k in range(1, N_ST + 1):
            for m in list(range(1, 13)) + ['pre']:
                helper(ws, rr, md_col(k, m), guard(m, fn(k, m)), MONEY)
    ws.column_dimensions['B'].width = 30


def ref(key, k, m):
    return f'{md_col(k, m)}{MDc[key]}'


def rng_md(keys, k, m):
    return f'{md_col(k, m)}{MDc[keys[0]]}:{md_col(k, m)}{MDc[keys[-1]]}'
