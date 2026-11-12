"""Hidden calculation sheets of the A079 report book (all per store; 店1..店3 = the three stores in 基础资料):
  渠道底稿 — each 结算渠道: 收银 amounts by month, 到账 (gross: 实收＋手续费) and 手续费 before the year / before the month / this month
  库存底稿 — 进销存 per store per month of the 首页 year (月末库存 = 登记的 or rolled forward; 销售成本 = 倒算), year-start stock
  资产底稿 — fixed assets and 长期待摊: depreciation / amortisation, held cost and accumulated amounts, disposals
  往来底稿 — every 往来单位: 应收／应付／其他往来 per store at 年初 and 月末, flows for the 首页 store
  月度底稿 — every 利润表 line per store per month (and before the year, for 未分配利润)"""
from rbase79 import *

QD_COLS = 18             # per store: 12 months, POS<年初, POS<本月, 到账<年初, 到账<本月, 到账本月, 手续费本月
N_EXP, N_INC = 24, 6     # 利润表 slots per 收支类别 type: the preset categories + a few spare (more go to an 其他 line)
EXPK = ['exp_' + str(i) for i in range(1, N_EXP + 1)]
INCK = ['inc_' + str(i) for i in range(1, N_INC + 1)]


def st(k):
    return f'店名{k}'


def ymcrit(m):
    return 'c_lty' if m == 'pre' else f'(选年*100+{m})'


def ymcond(rng, m):
    return f'({rng}<年初月)' if m == 'pre' else f'({rng}=选年*100+{m})'


def guard(m, body):
    return '=' + body if m == 'pre' else f'=IF({m}>选月,0,{body})'


# ===================================================================================== 渠道底稿
def qd_col(k, j):
    """column of store k, slot j (0..11 = months, 12 POS<年初, 13 POS<本月, 14 到账<年初, 15 到账<本月, 16 到账本月, 17 手续费本月)"""
    return CL(5 + (k - 1) * QD_COLS + j)


def qd_rng(k, j):
    return loc(QD, qd_col(k, j), D0, D0 + N_CH - 1)


def build_qd(ws, r):
    zj, sk = r.zj, r.sk
    ws['A1'] = '渠道底稿（隐藏）：每个结算渠道、每家店的收银金额（按月）和到账（实收＋手续费）'
    heads(ws, 5, 'A', ['序', '渠道', '处理方式', '费率'])
    for k in range(1, N_ST + 1):
        for m in range(1, 13):
            h = head(ws, 5, qd_col(k, m - 1), m, helper=True)
            h.number_format = MONTH_HDR
        for j, t in enumerate(['收银<年初', '收银<本月', '到账<年初', '到账<本月', '到账本月', '手续费本月'], 12):
            head(ws, 5, qd_col(k, j), t, helper=True)
        c = ws.cell(4, col(qd_col(k, 0)), f'=店名{k}')
        c.font = F_SECTION
    for i in range(1, N_CH + 1):
        rr = D0 + i - 1
        hs = lambda c_: r.at(HS, f'${c_}${CH0 + i - 1}')
        helper(ws, rr, 'A', i)
        helper(ws, rr, 'B', f'={hs(CHc["name"])}&""')
        helper(ws, rr, 'C', f'={hs(CHc["mode"])}&""')
        helper(ws, rr, 'D', f'=N({hs(CHc["rate"])})', '0.00%')
        g = sk(f'g{i}')
        for k in range(1, N_ST + 1):
            for m in range(1, 13):
                helper(ws, rr, qd_col(k, m - 1), f'=IF({m}>选月,0,SUMIFS({g},{sk("store")},{st(k)},{sk("ym")},选年*100+{m}))', MONEY)
            helper(ws, rr, qd_col(k, 12), f'=SUMIFS({g},{sk("store")},{st(k)},{sk("ym")},c_lty)', MONEY)
            helper(ws, rr, qd_col(k, 13), f'=SUMIFS({g},{sk("store")},{st(k)},{sk("ym")},c_ltm)', MONEY)
            cond = f'({zj("type")}="收银到账")*({zj("ch")}=$B{rr})'
            fee = lambda ymc: f'SUMPRODUCT({zj("fee_n")},{zj("s" + str(k))},{cond}*{ymc})'
            arr = lambda crit, ymc: f'SUMIFS({zj("a" + str(k))},{zj("type")},"收银到账",{zj("ch")},$B{rr},{zj("ym")},{crit})+{fee(ymc)}'
            helper(ws, rr, qd_col(k, 14), '=' + arr('c_lty', f'({zj("ym")}<年初月)'), MONEY)
            helper(ws, rr, qd_col(k, 15), '=' + arr('c_ltm', f'({zj("ym")}<本月)'), MONEY)
            helper(ws, rr, qd_col(k, 16), '=' + arr('本月', f'({zj("ym")}=本月)'), MONEY)
            helper(ws, rr, qd_col(k, 17), '=' + fee(f'({zj("ym")}=本月)'), MONEY)
    nm('qd_name', loc(QD, 'B', D0, D0 + N_CH - 1))
    nm('qd_mode', loc(QD, 'C', D0, D0 + N_CH - 1))
    nm('qd_rate', loc(QD, 'D', D0, D0 + N_CH - 1))


# ===================================================================================== 库存底稿
KDL = dict(st='A', m='B', store='C', ym='D', pur='E', din='F', dout='G', loss='H', py='I', kc='J', miss='K', lq='L', net='M', self='N',
           reg='O', reg_amt='P', est='Q', end='R', cogs='S', last='T', base='U', p_net='V', p_sales='W', pre_net='X', pre_cogs='Y')
KD_HEAD = ['店序', '月', '门店', '年月', '进货', '调入', '调出', '损耗', '盘盈盘亏', '库存调整', '其中漏录', '领用', '净流入', '自营销售', '有登记',
           '登记库存', '预估成本', '月末库存', '销售成本', '上次登记', '基数', '期间净流入', '期间自营销售', '年前净流入', '年前销售成本']


def kd_row(k, m):
    return D0 + (k - 1) * 13 + m


def build_kd(ws, r):
    jh, db, bs, kc, sk, ly, yk, py, lq = r.jh, r.db, r.bs, r.kc, r.sk, r.ly, r.yk, r.py, r.lq
    K = KDL
    ws['A1'] = ('库存底稿（隐藏）：每家店每个月的进销存（自营商品，成本）；第 0 月＝年初。净流入＝进货＋调入－调出－损耗＋盘盈盘亏＋库存调整－领用')
    heads(ws, 5, 'A', KD_HEAD)
    for k in range(1, N_ST + 1):
        margin = r.at(JC, f'${STc["margin"]}${ST0 + k - 1}')
        inv0 = r.at(JC, f'${STc["inv0"]}${ST0 + k - 1}')
        for m in range(0, 13):
            rr = kd_row(k, m)
            c = lambda key: f'${K[key]}{rr}'
            helper(ws, rr, K['st'], k)
            helper(ws, rr, K['m'], m)
            helper(ws, rr, K['store'], f'={st(k)}')
            helper(ws, rr, K['ym'], 0 if m == 0 else f'=选年*100+{m}', INT)
            S = c('store')
            if m == 0:
                lo, hi = f'">"&{c("last")}', 'c_lty'

                def flows(lo):
                    y = lambda rng: (f'{rng},{lo},{rng},{hi}' if lo else f'{rng},{hi}')
                    return (f'SUMIFS({jh("a" + str(k))},{y(jh("ym"))})'
                            f'+SUMIFS({db("val")},{db("in_u")},{S},{y(db("ym"))},{db("use")},1)'
                            f'-SUMIFS({db("val")},{db("out_u")},{S},{y(db("ym"))},{db("use")},1)'
                            f'-SUMIFS({bs("val")},{bs("st_u")},{S},{y(bs("ym"))},{bs("use")},1)'
                            f'+SUMIFS({py("val")},{py("st_u")},{S},{y(py("ym"))},{py("use")},1)'
                            f'+SUMIFS({kc("delta")},{kc("store")},{S},{y(kc("ym"))})'
                            f'-SUMIFS({lq("val")},{lq("st_u")},{S},{y(lq("ym"))},{lq("use")},1)')
                helper(ws, rr, K['last'], f'=SUMPRODUCT(MAX(({yk("store")}={S})*({yk("dup")}=0)*({yk("ym")}<年初月)*({yk("ym")}>=开账月)*{yk("ym")}))', INT)
                helper(ws, rr, K['base'], f'=IF({c("last")}>0,SUMIFS({yk("amt")},{yk("store")},{S},{yk("ym")},{c("last")},{yk("dup")},0),N({inv0}))', MONEY)
                helper(ws, rr, K['p_net'], '=' + flows(lo), MONEY)
                helper(ws, rr, K['p_sales'], f'=SUMIFS({sk("rev")},{sk("store")},{S},{sk("ym")},{lo},{sk("ym")},{hi})'
                                             f'-SUMIFS({ly("sales")},{ly("store")},{S},{ly("ym")},{lo},{ly("ym")},{hi})', MONEY)
                helper(ws, rr, K['end'], f'={c("base")}+IF(ISNUMBER({margin}),{c("p_net")}-{c("p_sales")}*(1-{margin}),0)', MONEY)
                helper(ws, rr, K['pre_net'], '=' + flows(None), MONEY)
                helper(ws, rr, K['pre_cogs'], f'=N({inv0})+{c("pre_net")}-{c("end")}', MONEY)
                helper(ws, rr, K['cogs'], 0, MONEY)
                continue
            g = lambda body: f'=IF({m}>选月,0,{body})'
            ym = c('ym')
            helper(ws, rr, K['pur'], g(f'SUMIFS({jh("a" + str(k))},{jh("ym")},{ym})'), MONEY)
            helper(ws, rr, K['din'], g(f'SUMIFS({db("val")},{db("in_u")},{S},{db("ym")},{ym},{db("use")},1)'), MONEY)
            helper(ws, rr, K['dout'], g(f'SUMIFS({db("val")},{db("out_u")},{S},{db("ym")},{ym},{db("use")},1)'), MONEY)
            helper(ws, rr, K['loss'], g(f'SUMIFS({bs("val")},{bs("st_u")},{S},{bs("ym")},{ym},{bs("use")},1)'), MONEY)
            helper(ws, rr, K['py'], g(f'SUMIFS({py("val")},{py("st_u")},{S},{py("ym")},{ym},{py("use")},1)'), MONEY)
            helper(ws, rr, K['kc'], g(f'SUMIFS({kc("delta")},{kc("store")},{S},{kc("ym")},{ym})'), MONEY)
            helper(ws, rr, K['miss'], g(f'SUMIFS({kc("delta")},{kc("store")},{S},{kc("kind")},"{KT_MISSED}",{kc("ym")},{ym})'), MONEY)
            helper(ws, rr, K['lq'], g(f'SUMIFS({lq("val")},{lq("st_u")},{S},{lq("ym")},{ym},{lq("use")},1)'), MONEY)
            helper(ws, rr, K['net'], f'={c("pur")}+{c("din")}-{c("dout")}-{c("loss")}+{c("py")}+{c("kc")}-{c("lq")}', MONEY)
            helper(ws, rr, K['self'], g(f'SUMIFS({sk("rev")},{sk("store")},{S},{sk("ym")},{ym})-SUMIFS({ly("sales")},{ly("store")},{S},{ly("ym")},{ym})'), MONEY)
            helper(ws, rr, K['reg'], g(f'IF(AND({ym}>=开账月,COUNTIFS({yk("store")},{S},{yk("ym")},{ym},{yk("dup")},0)>0),1,0)'), INT)
            helper(ws, rr, K['reg_amt'], f'=IF({c("reg")}=1,SUMIFS({yk("amt")},{yk("store")},{S},{yk("ym")},{ym},{yk("dup")},0),0)', MONEY)
            helper(ws, rr, K['est'], f'=IF(ISNUMBER({margin}),{c("self")}*(1-{margin}),{c("net")})', MONEY)
            prev = f'${K["end"]}{rr - 1}'
            helper(ws, rr, K['end'], f'=IF({m}>选月,{prev},IF({c("reg")}=1,{c("reg_amt")},{prev}+{c("net")}-{c("est")}))', MONEY)
            helper(ws, rr, K['cogs'], f'=IF({m}>选月,0,{prev}+{c("net")}-{c("end")})', MONEY)


# ===================================================================================== 资产底稿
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


# ===================================================================================== 往来底稿
WDc = Cols(WD, 'wd', WL1 - R0 + 1)
BAL = [(t, k, d) for t in ('ar', 'ap', 'ot') for k in range(1, N_ST + 1) for d in ('A', 'M')]
SEL_FLOWS = [('ap_add_y', '本年应付增加'), ('ap_ded_y', '本年扣款'), ('ap_pay_y', '本年付款'), ('ar_add_y', '本年应收增加'), ('ar_rec_y', '本年收款'),
             ('ot_chg_y', '本年其他往来'), ('ap_add_m', '本月应付增加'), ('ap_pay_m', '本月付款'), ('ar_add_m', '本月应收增加'), ('ar_rec_m', '本月收款'),
             ('exp_y', '本年报销'), ('exp_m', '本月报销'), ('ly_sales_y', '本年联营销售'), ('ly_comm_y', '本年扣点'), ('ly_ret_y', '本年返还'),
             ('ly_rent_y', '本年租金'), ('ly_fees_y', '本年手续费'), ('ly_sales_m', '本月联营销售'), ('ly_ret_m', '本月返还'), ('ly_n_y', '本年结算次数')]


def sel_sum(prefix_fn, crit):
    """SUMIFS over the per-store amount columns a1..a3 of a source, for the 首页 store (合计 = all three)"""
    s = lambda k: f'SUMIFS({prefix_fn("a" + str(k))},{crit})'
    return f'IF(选店序=1,{s(1)},IF(选店序=2,{s(2)},IF(选店序=3,{s(3)},{s(1)}+{s(2)}+{s(3)})))'


def sel_store(sum_rng, crit, store_rng):
    """SUMIFS over a source that has a 门店 column, for the 首页 store"""
    return f'IF(选店序=0,SUMIFS({sum_rng},{crit}),SUMIFS({sum_rng},{crit},{store_rng},选店))'


def build_wd(ws, r):
    C = WDc
    C.reset()
    zj, jh, ly, kc, gz, dz, qw = r.zj, r.jh, r.ly, r.kc, r.gz, r.dz, r.qw
    ws['A1'] = '往来底稿（隐藏）：每个往来单位每家店的应收、应付、其他往来（年初、月末），首页选的门店的本年本月发生；名称重复的只算第一个'
    keys = [('k', '序号'), ('name', '名称'), ('kind', '类型'), ('mode', '经营方式'), ('days', '账期'), ('first', '第一个'), ('act', '有发生')]
    keys += [(f'{t}{k}{d}', f'{ {"ar": "应收", "ap": "应付", "ot": "其他"}[t]}{k}{"年初" if d == "A" else "月末"}') for t, k, d in BAL]
    keys += [('sel_arA', '选店应收年初'), ('sel_arM', '选店应收月末'), ('sel_apA', '选店应付年初'), ('sel_apM', '选店应付月末'), ('sel_otA', '选店其他年初'),
             ('sel_otM', '选店其他月末')] + SEL_FLOWS + [('overdue', '逾期应付'), ('show', '应收应付列出'), ('cnt', '应收应付序'),
                                                         ('show_ly', '联营列出'), ('cnt_ly', '联营序'), ('show_emp', '报销列出'), ('cnt_emp', '报销序')]
    for k, h in keys:
        head(ws, 5, C.add(k), h, helper=True)
    for i in range(1, WL1 - R0 + 2):
        rr, er = D0 + i - 1, R0 + i - 1
        c = lambda k: f'${C[k]}{rr}'
        w = lambda col_: r.at(WL, f'{col_}{er}')
        p = c('name')
        f = {'k': i, 'name': f'={w(WLc["name"])}&""', 'kind': f'={w(WLc["kind"])}&""', 'mode': f'={w(WLc["mode"])}&""',
             'days': f'=N({w(WLc["days"])})',
             'first': f'=IF({p}="",0,IF(COUNTIF(${C["name"]}$5:{C["name"]}{rr - 1},{p})=0,1,0))'}
        cnts = '+'.join(f'COUNTIFS({x},{p})' for x in (qw('party'), jh('sup'), ly('sup'), kc('party'), gz('party'), dz('sup'), zj('party'), zj('person'), gz('person')))
        f['act'] = f'=IF({c("first")}=0,0,IF(({cnts}+({p}="收银赊账"))>0,1,0))'
        for t, k, d in BAL:
            X = 'c_lty' if d == 'A' else 'c_le'
            S = st(k)
            if t == 'ap':
                body = (f'SUMIFS({qw("ap")},{qw("store")},{S},{qw("party")},{p})+SUMIFS({jh("a" + str(k))},{jh("sup")},{p},{jh("ym")},{X})'
                        f'+SUMIFS({ly("ret")},{ly("sup")},{p},{ly("store")},{S},{ly("ym")},{X})'
                        f'+SUMIFS({kc("delta")},{kc("party")},{p},{kc("store")},{S},{kc("kind")},"漏录进货",{kc("ym")},{X})'
                        f'+SUMIFS({gz("a" + str(k))},{gz("party")},{p},{gz("type")},"费用",{gz("ym")},{X})'
                        f'-SUMIFS({dz("okt")},{dz("sup")},{p},{dz("store")},{S},{dz("ym")},{X})'
                        f'+SUMIFS({zj("a" + str(k))},{zj("party")},{p},{zj("type")},"付款",{zj("ym")},{X})')
            elif t == 'ar':
                body = (f'SUMIFS({qw("ar")},{qw("store")},{S},{qw("party")},{p})+SUMIFS({gz("a" + str(k))},{gz("party")},{p},{gz("type")},"收入",{gz("ym")},{X})'
                        f'-SUMIFS({zj("a" + str(k))},{zj("party")},{p},{zj("type")},"收款",{zj("ym")},{X})'
                        f'+IF({p}="收银赊账",{posar_expr(k, d)},0)')
            else:
                body = (f'SUMIFS({qw("ot")},{qw("store")},{S},{qw("party")},{p})-SUMIFS({zj("a" + str(k))},{zj("party")},{p},{zj("type")},"往来",{zj("ym")},{X})'
                        f'-SUMIFS({dz("dep")},{dz("sup")},{p},{dz("store")},{S},{dz("ym")},{X})')
            f[f'{t}{k}{d}'] = f'=IF({c("act")}=0,0,{body})'
        for t in ('ar', 'ap', 'ot'):
            for d in ('A', 'M'):
                f[f'sel_{t}{d}'] = f'=IF(选店序=0,' + '+'.join(c(f'{t}{k}{d}') for k in range(1, N_ST + 1)) + \
                                   ',CHOOSE(MAX(1,选店序),' + ','.join(c(f'{t}{k}{d}') for k in range(1, N_ST + 1)) + '))'
        yc = lambda rng: f'{rng},c_gey,{rng},c_le'
        mc = lambda rng: f'{rng},本月'
        g = lambda body: f'=IF({c("act")}=0,0,{body})'
        ap_add = lambda per: (sel_sum(jh, f'{jh("sup")},{p},{per(jh("ym"))}') + '+' + sel_store(ly('ret'), f'{ly("sup")},{p},{per(ly("ym"))}', ly('store'))
                              + '+' + sel_store(kc('delta'), f'{kc("party")},{p},{kc("kind")},"漏录进货",{per(kc("ym"))}', kc('store'))
                              + '+' + sel_sum(gz, f'{gz("party")},{p},{gz("type")},"费用",{per(gz("ym"))}'))
        f['ap_add_y'] = g(ap_add(yc))
        f['ap_add_m'] = g(ap_add(mc))
        f['ap_ded_y'] = g(sel_store(dz('okt'), f'{dz("sup")},{p},{yc(dz("ym"))}', dz('store')))
        f['ap_pay_y'] = g('-(' + sel_sum(zj, f'{zj("party")},{p},{zj("type")},"付款",{yc(zj("ym"))}') + ')')
        f['ap_pay_m'] = g('-(' + sel_sum(zj, f'{zj("party")},{p},{zj("type")},"付款",{mc(zj("ym"))}') + ')')
        f['ar_add_y'] = g(f'{c("sel_arM")}-{c("sel_arA")}+{c("ar_rec_y")}')
        f['ar_rec_y'] = g('-(' + sel_sum(zj, f'{zj("party")},{p},{zj("type")},"收款",{yc(zj("ym"))}') + ')')
        f['ar_rec_m'] = g('-(' + sel_sum(zj, f'{zj("party")},{p},{zj("type")},"收款",{mc(zj("ym"))}') + ')')
        f['ar_add_m'] = g(sel_sum(gz, f'{gz("party")},{p},{gz("type")},"收入",{mc(gz("ym"))}'))
        f['ot_chg_y'] = g(f'{c("sel_otM")}-{c("sel_otA")}')
        f['exp_y'] = g('-(' + sel_sum(zj, f'{zj("person")},{p},{zj("type")},"费用",{yc(zj("ym"))}') + ')+' +
                       sel_sum(gz, f'{gz("person")},{p},{gz("type")},"费用",{yc(gz("ym"))}'))
        f['exp_m'] = g('-(' + sel_sum(zj, f'{zj("person")},{p},{zj("type")},"费用",{mc(zj("ym"))}') + ')+' +
                       sel_sum(gz, f'{gz("person")},{p},{gz("type")},"费用",{mc(gz("ym"))}'))
        for key, col_ in (('ly_sales_y', 'sales'), ('ly_comm_y', 'comm'), ('ly_ret_y', 'ret'), ('ly_rent_y', 'rent'), ('ly_fees_y', 'fees')):
            f[key] = g(sel_store(ly(col_), f'{ly("sup")},{p},{yc(ly("ym"))}', ly('store')))
        f['ly_sales_m'] = g(sel_store(ly('sales'), f'{ly("sup")},{p},{mc(ly("ym"))}', ly('store')))
        f['ly_ret_m'] = g(sel_store(ly('ret'), f'{ly("sup")},{p},{mc(ly("ym"))}', ly('store')))
        f['ly_n_y'] = g(f'IF(选店序=0,COUNTIFS({ly("sup")},{p},{ly("use")},1,{yc(ly("ym"))}),COUNTIFS({ly("sup")},{p},{ly("use")},1,{yc(ly("ym"))},{ly("store")},选店))')
        recent = lambda d_rng, extra: f'{extra}{d_rng},">"&(月末-{c("days")}),{d_rng},"<="&月末'
        inc = (sel_sum(jh, recent(jh('d'), f'{jh("sup")},{p},')) + '+' +
               sel_store(ly('ret'), recent(ly('d1'), f'{ly("sup")},{p},'), ly('store')) + '+' +
               sel_store(kc('delta'), recent(kc('date'), f'{kc("party")},{p},{kc("kind")},"漏录进货",'), kc('store')) + '+' +
               sel_sum(gz, recent(gz('date'), f'{gz("party")},{p},{gz("type")},"费用",')))
        f['overdue'] = f'=IF(OR({c("act")}=0,{c("days")}<=0,{c("sel_apM")}<=0.005),0,MAX(0,{c("sel_apM")}-({inc})))'
        f['show'] = (f'=IF(OR(ABS({c("sel_arA")})>0.005,ABS({c("sel_arM")})>0.005,ABS({c("sel_apA")})>0.005,ABS({c("sel_apM")})>0.005,'
                     f'ABS({c("sel_otM")})>0.005,ABS({c("ap_add_y")})>0.005,ABS({c("ap_pay_y")})>0.005,ABS({c("ar_rec_y")})>0.005),1,0)')
        f['show_ly'] = f'=IF(OR(ABS({c("ly_sales_y")})>0.005,ABS({c("ly_ret_y")})>0.005),1,0)'
        f['show_emp'] = f'=IF(OR(ABS({c("exp_y")})>0.005,ABS({c("exp_m")})>0.005),1,0)'
        for sk_, ck in (('show', 'cnt'), ('show_ly', 'cnt_ly'), ('show_emp', 'cnt_emp')):
            f[ck] = f'={c(sk_)}' if i == 1 else f'=${C[ck]}{rr - 1}+{c(sk_)}'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in C.m:
        C.nm(k)
    # totals per store (everything, also rows whose 往来单位 is blank / not in the list) → the difference is 待查
    w = C.nm
    col0 = C.i + 1
    for j, (t, k, d) in enumerate(BAL):
        X = 'c_lty' if d == 'A' else 'c_le'
        S = st(k)
        if t == 'ap':
            body = (f'SUMIFS({qw("ap")},{qw("store")},{S})+SUMIFS({jh("a" + str(k))},{jh("ym")},{X})+SUMIFS({ly("ret")},{ly("store")},{S},{ly("ym")},{X})'
                    f'+SUMIFS({kc("delta")},{kc("store")},{S},{kc("kind")},"漏录进货",{kc("ym")},{X})+SUMIFS({gz("a" + str(k))},{gz("type")},"费用",{gz("ym")},{X})'
                    f'-SUMIFS({dz("okt")},{dz("store")},{S},{dz("ym")},{X})+SUMIFS({zj("a" + str(k))},{zj("type")},"付款",{zj("ym")},{X})')
        elif t == 'ar':
            body = (f'SUMIFS({qw("ar")},{qw("store")},{S})+SUMIFS({gz("a" + str(k))},{gz("type")},"收入",{gz("ym")},{X})'
                    f'-SUMIFS({zj("a" + str(k))},{zj("type")},"收款",{zj("ym")},{X})+{posar_expr(k, d)}')
        else:
            body = (f'SUMIFS({qw("ot")},{qw("store")},{S})-SUMIFS({zj("a" + str(k))},{zj("type")},"往来",{zj("ym")},{X})'
                    f'-SUMIFS({dz("dep")},{dz("store")},{S},{dz("ym")},{X})')
        cl = CL(col0 + j)
        helper(ws, 3, cl, f'tot_{t}{k}{d}')
        helper(ws, 4, cl, '=' + body, MONEY)
        nm(f'tot_{t}{k}{d}', f"'{WD}'!${cl}$4")
        cu = CL(col0 + len(BAL) + j)
        helper(ws, 3, cu, f'u_{t}{k}{d}')
        helper(ws, 4, cu, f'=tot_{t}{k}{d}-SUM({w(f"{t}{k}{d}")})', MONEY)
        nm(f'u_{t}{k}{d}', f"'{WD}'!${cu}$4")


def posar_expr(k, d):
    """收银赊账 (渠道处理方式＝记应收) of store k before the year (A) or up to the month end (M)"""
    if d == 'A':
        return f'SUMPRODUCT((qd_mode="记应收")*{qd_rng(k, 12)})'
    return f'SUMPRODUCT((qd_mode="记应收")*({qd_rng(k, 13)}+{qd_month_sum(k)}))'


def qd_month_sum(k):
    """this month's 收银 of store k by channel (column of the month)"""
    return f'CHOOSE(选月,' + ','.join(qd_rng(k, m) for m in range(12)) + ')'


# ===================================================================================== 月度底稿
MDc = {}                 # key -> row
MD_COL0 = 5              # E: store 1 month 1


def md_col(k, m):
    return CL(MD_COL0 + 36 + k - 1) if m == 'pre' else CL(MD_COL0 + (k - 1) * 12 + m - 1)


def build_md(ws, r):
    zj, sk, ly, dz, kc, bs, gz, lb, py, lq = r.zj, r.sk, r.ly, r.dz, r.kc, r.bs, r.gz, r.lb, r.py, r.lq
    a = ADc.nm
    MDc.clear()
    ws['A1'] = '月度底稿（隐藏）：利润表每一行、每家店、首页年份的每个月（月份以后为 0），最后三栏是年前累计（开账到上年末）'
    heads(ws, 5, 'A', ['行', '项目', '类别', ''])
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
    add('pos', '收银销售收入', lambda k, m: f'SUMIFS({sk("rev")},{sk("store")},{S(k)},{sk("ym")},{ymcrit(m)})')
    add('ly_sales', '其中联营商品销售', lambda k, m: f'SUMIFS({ly("sales")},{ly("store")},{S(k)},{ly("ym")},{ymcrit(m)})')
    add('ly_ret', '联营结算款（返还给专柜）', lambda k, m: f'SUMIFS({ly("ret")},{ly("store")},{S(k)},{ly("ym")},{ymcrit(m)})')
    add('ly_net', '减：联营结算款（净额法）', lambda k, m: f'IF(联营总额=1,0,{ref("ly_ret", k, m)})')
    add('oth_biz', '供应商费用收入（新品、堆头、节庆等）', lambda k, m: f'SUMIFS({dz("other")},{dz("store")},{S(k)},{dz("ym")},{ymcrit(m)})')
    add('rev', '营业收入合计', lambda k, m: f'{ref("pos", k, m)}-{ref("ly_net", k, m)}+{ref("oth_biz", k, m)}')
    add('cogs', '普通商品销售成本', lambda k, m: (f"'{KD}'!${KDL['pre_cogs']}${kd_row(k, 0)}" if m == 'pre' else f"'{KD}'!${KDL['cogs']}${kd_row(k, m)}"))
    add('ly_cost', '联营商品结算成本（总额法）', lambda k, m: f'IF(联营总额=1,{ref("ly_ret", k, m)},0)')
    add('rebate', '减：供应商返利、负毛利冲平', lambda k, m: f'SUMIFS({dz("cost")},{dz("store")},{S(k)},{dz("ym")},{ymcrit(m)})')
    add('cost', '营业成本合计', lambda k, m: f'{ref("cogs", k, m)}+{ref("ly_cost", k, m)}-{ref("rebate", k, m)}')
    add('gross', '营业毛利', lambda k, m: f'{ref("rev", k, m)}-{ref("cost", k, m)}')
    add('loss', '商品报损（损耗）', lambda k, m: f'SUMIFS({bs("val")},{bs("st_u")},{S(k)},{bs("ym")},{ymcrit(m)},{bs("use")},1)')
    add('count', '盘亏（盘盈为负）及库存调整', lambda k, m: f'-(SUMIFS({py("val")},{py("st_u")},{S(k)},{py("ym")},{ymcrit(m)},{py("use")},1)'
                                               f'+SUMIFS({kc("delta")},{kc("store")},{S(k)},{kc("ym")},{ymcrit(m)})'
                                               f'-SUMIFS({kc("delta")},{kc("store")},{S(k)},{kc("kind")},"{KT_MISSED}",{kc("ym")},{ymcrit(m)}))')
    add('use', '商品领用（领用出库的成本）', lambda k, m: f'SUMIFS({lq("val")},{lq("st_u")},{S(k)},{lq("ym")},{ymcrit(m)},{lq("use")},1)')
    add('disc', '销售折扣（积分抵扣等）', lambda k, m: (f'SUMPRODUCT((qd_mode="记费用")*{qd_rng(k, 12)})' if m == 'pre'
                                                 else f'SUMPRODUCT((qd_mode="记费用")*{qd_rng(k, m - 1)})'))
    for i, key in enumerate(EXPK, 1):
        add(key, f'费用#{i}', lambda k, m, key=key: f'IF($C{MDc[key]}="",0,-SUMIFS({zj("a" + str(k))},{zj("cat")},$C{MDc[key]},{zj("type")},"费用",{zj("ym")},{ymcrit(m)})'
                                                  f'+SUMIFS({gz("a" + str(k))},{gz("cat")},$C{MDc[key]},{gz("type")},"费用",{gz("ym")},{ymcrit(m)}))', slot=('费用', i))
    add('exp_x', '其他费用类别（超出上面的）', lambda k, m: (f'-SUMIFS({zj("a" + str(k))},{zj("type")},"费用",{zj("ym")},{ymcrit(m)})'
                                                    f'+SUMIFS({gz("a" + str(k))},{gz("type")},"费用",{gz("ym")},{ymcrit(m)})-SUM({rng_md(EXPK, k, m)})'))
    add('fee', '支付手续费（收银到账扣的）', lambda k, m: f'SUMPRODUCT({zj("fee_n")},{zj("s" + str(k))},({zj("type")}="收银到账")*{ymcond(zj("ym"), m)})')
    add('cut', '减：供应商承担的费用（水电等）', lambda k, m: f'SUMIFS({dz("exp")},{dz("store")},{S(k)},{dz("ym")},{ymcrit(m)})')
    add('dep', '固定资产折旧', lambda k, m: (f'SUMPRODUCT(({a("kind")}=1)*{a("act")}*{a("p" + str(k))}*({a("cumA")}-{a("base")}))' if m == 'pre'
                                        else ad_dep(k, f'(选年*12+{m - 1})', 1)))
    add('amort', '长期待摊费用摊销', lambda k, m: (f'SUMPRODUCT(({a("kind")}=2)*{a("act")}*{a("p" + str(k))}*({a("cumA")}-{a("base")}))' if m == 'pre'
                                           else ad_dep(k, f'(选年*12+{m - 1})', 2)))
    add('opex', '费用合计', lambda k, m: '+'.join(ref(x, k, m) for x in ['loss', 'count', 'use', 'disc'] + EXPK + ['exp_x', 'fee']) +
        f'-{ref("cut", k, m)}+{ref("dep", k, m)}+{ref("amort", k, m)}')
    add('op', '经营利润', lambda k, m: f'{ref("gross", k, m)}-{ref("opex", k, m)}')
    for i, key in enumerate(INCK, 1):
        add(key, f'收入#{i}', lambda k, m, key=key: f'IF($C{MDc[key]}="",0,SUMIFS({zj("a" + str(k))},{zj("cat")},$C{MDc[key]},{zj("type")},"收入",{zj("ym")},{ymcrit(m)})'
                                                  f'+SUMIFS({gz("a" + str(k))},{gz("cat")},$C{MDc[key]},{gz("type")},"收入",{gz("ym")},{ymcrit(m)}))', slot=('收入', i))
    add('inc_x', '其他收入类别（超出上面的）', lambda k, m: (f'SUMIFS({zj("a" + str(k))},{zj("type")},"收入",{zj("ym")},{ymcrit(m)})'
                                                    f'+SUMIFS({gz("a" + str(k))},{gz("type")},"收入",{gz("ym")},{ymcrit(m)})-SUM({rng_md(INCK, k, m)})'))
    add('oinc', '供应商付款抹零等', lambda k, m: f'SUMIFS({dz("oinc")},{dz("store")},{S(k)},{dz("ym")},{ymcrit(m)})')
    add('disp', '资产处置损益', lambda k, m: (f'SUMPRODUCT(({a("kind")}=1)*{a("p" + str(k))}*{a("disp_pl")}*({a("disp_ym")}<年初月)*({a("disp_ym")}>0))' if m == 'pre'
                                        else f'SUMPRODUCT(({a("kind")}=1)*{a("p" + str(k))}*{a("disp_pl")}*({a("disp_ym")}=选年*100+{m}))'))
    add('other', '其他收支合计', lambda k, m: '+'.join(ref(x, k, m) for x in INCK + ['inc_x', 'oinc', 'disp']))
    add('profit', '利润', lambda k, m: f'{ref("op", k, m)}+{ref("other", k, m)}')
    add('self_sales', '自营商品销售（收银－联营）', lambda k, m: f'{ref("pos", k, m)}-{ref("ly_sales", k, m)}')
    add('pend_add', '本期收银应到账（到账渠道）', lambda k, m: (f'SUMPRODUCT((qd_mode="到账")*{qd_rng(k, 12)})' if m == 'pre'
                                                     else f'SUMPRODUCT((qd_mode="到账")*{qd_rng(k, m - 1)})'))
    for i, (key, label, fn, slot) in enumerate(rows):
        MDc[key] = D0 + i
    for key, label, fn, slot in rows:
        rr = MDc[key]
        helper(ws, rr, 'A', key)
        if slot:
            typ, n = slot
            helper(ws, rr, 'C', f'=IFERROR(INDEX({lb("name")},MATCH("{typ}#{n}",{lb("key")},0))&"","")')
            helper(ws, rr, 'B', f'=$C{rr}')
        else:
            helper(ws, rr, 'B', label)
        for k in range(1, N_ST + 1):
            for m in list(range(1, 13)) + ['pre']:
                body = fn(k, m)
                helper(ws, rr, md_col(k, m), guard(m, body), MONEY)
    ws.column_dimensions['B'].width = 30


def ref(key, k, m):
    return f'{md_col(k, m)}{MDc[key]}'


def rng_md(keys, k, m):
    return f'{md_col(k, m)}{MDc[keys[0]]}:{md_col(k, m)}{MDc[keys[-1]]}'
