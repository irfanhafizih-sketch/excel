"""A106 report book, hidden 底稿 sheets.
库存底稿: A 区＝仓库×商品类别 编码槽（有没有用到）；B 区＝用到的组合（最多 120 个）：期初、年初、月初、月末的数量金额，本月、本年的进出；
  C 区＝每个组合开账起 60 个月的月度一次加权平均：月初＋采购＝加权单价，出库成本＝净出库×单价，调整没填金额的按单价，月末接下个月。
出库底稿: 销售汇总一行对一行：那一行出库的成本（净出库数量×那个仓库、类别、月份的单价），店铺的公司、仓库的公司。
店铺底稿: A 区＝每家店×首页年份 12 个月：利润表每一行（店铺直接的）、公共费用分摊、平台对账（结算、未结算、超期、状态）；
  B 区＝每家店一行：年初、月初、月末的未结算和保证金，结算账户余额，本月的对账登记，列表旗标。
公司底稿: A 区＝每家公司×12 个月：利润表每一行（店铺的加公司层面的）、公共费用和分到店铺的；B 区＝每家公司一行：资产负债表每一行（年初、月末）。
往来底稿: 每个往来单位一行：每家公司的应付、其他往来（年初、月末），首页选的公司的应付（月初、月末、年初、本月本年采购付款）、未收票、最近对账。
账户底稿: 每个资金账户一行：年初、月初、月末余额，本月收支、转入转出、平台账单，最近一次对账登记。
对账底稿: 店铺对账单、供应商对账单要列的行（排序键＝日期×100000＋来源＋行号），本月对账登记有差额的。"""
from rbase106 import *

KC_SL = cols_of([('code', '编码'), ('used', '用到'), ('run', '累计')])
KC_PL_SPEC = [('j', '组合'), ('pc', '编码'), ('w', '仓库序'), ('k', '类别序'), ('wco', '仓库公司'), ('whn', '仓库'), ('catn', '商品类别'),
              ('unit', '单位'), ('oq', '期初数量'), ('oa', '期初金额'), ('qs', '年初数量'), ('as', '年初金额'), ('qb', '月初数量'),
              ('ab', '月初金额'), ('qe', '月末数量'), ('ae', '月末金额'), ('pq', '本月入库数量'), ('pa', '本月入库金额'), ('sq', '本月出库数量'),
              ('sc', '本月出库成本'), ('jq', '本月调整数量'), ('ja', '本月调整金额'), ('pqy', '本年入库数量'), ('pay', '本年入库金额'),
              ('sqy', '本年出库数量'), ('scy', '本年出库成本'), ('jqy', '本年调整数量'), ('jay', '本年调整金额'), ('ue', '月末单价'),
              ('act', '列'), ('kk', '累计')]
KC_PL = cols_of(KC_PL_SPEC, start=5)
KC_RF_SPEC = [('rj', '组合'), ('rm', '月序'), ('rpc', '编码'), ('rwco', '仓库公司'), ('g', '要算'), ('q0', '月初数量'), ('a0', '月初金额'),
              ('qp', '采购数量'), ('ap', '采购金额'), ('qs', '净出库数量'), ('qa', '调整数量(按单价)'), ('qe', '调整数量(有金额)'),
              ('ae', '调整金额(填的)'), ('u', '加权单价'), ('cs', '出库成本'), ('aadj', '调整金额'), ('q1', '月末数量'), ('a1', '月末金额')]
KC_RF = cols_of(KC_RF_SPEC, start=5 + len(KC_PL_SPEC) + 1)
RF_N = N_PAIR * N_MON


def rf_row(j, m):
    return D0 + (j - 1) * N_MON + (m - 1)


def build_kcd(ws, r):
    ws['A1'] = ('库存底稿（隐藏）：A 区＝仓库×类别编码槽；B 区＝用到的组合（最多 120 个）的期初、年初、月初、月末和本月、本年进出；'
                'C 区＝每个组合开账起 60 个月的月度一次加权平均')
    for k, h in [('code', '编码'), ('used', '用到'), ('run', '累计')]:
        head(ws, 5, KC_SL[k], h, helper=True)
    for k, h in KC_PL_SPEC:
        head(ws, 5, KC_PL[k], h, helper=True)
    for k, h in KC_RF_SPEC:
        head(ws, 5, KC_RF[k], h, helper=True)
    # ---------------- A: slots
    rr = D0
    for w in range(1, N_WH + 1):
        for k in range(1, N_SKU + 1):
            c = lambda x: f'{KC_SL[x]}{rr}'
            helper(ws, rr, KC_SL['code'], w * 100 + k, INT)
            helper(ws, rr, KC_SL['used'], f'=IF(COUNTIFS({r.xs("pc")},{c("code")})+COUNTIFS({r.cg("pc")},{c("code")})'
                                          f'+COUNTIFS({r.kc("pc")},{c("code")})>0,1,0)', INT)
            helper(ws, rr, KC_SL['run'], f'={"0" if rr == D0 else KC_SL["run"] + str(rr - 1)}+{c("used")}', INT)
            rr += 1
    sl_last = rr - 1
    nm('kcd_code', loc(ws.title, KC_SL['code'], D0, sl_last))
    nm('kcd_run', loc(ws.title, KC_SL['run'], D0, sl_last))
    ROWS['kcd_slots'] = (D0, sl_last)
    # ---------------- B: pair list
    P = KC_PL
    rf = lambda k: loc(ws.title, KC_RF[k], D0, D0 + RF_N - 1)
    for j in range(1, N_PAIR + 1):
        rr = D0 + j - 1
        c = lambda x: f'{P[x]}{rr}'
        pc = c('pc')
        at = lambda col_, X: f'IF({pc}=0,0,IF({X}=0,{c("o" + col_)},INDEX({rf(col_ + "1")},{(j - 1) * N_MON}+{X})))'
        mon_ = lambda col_: f'IF(OR({pc}=0,本月序<1),0,INDEX({rf(col_)},{(j - 1) * N_MON}+本月序))'
        yr = lambda col_: f'IF({pc}=0,0,SUMIFS({rf(col_)},{rf("rj")},{j},{mrange(rf("rm"), "年起序", "末序")}))'
        f = {
            'j': j,
            'pc': f'=IFERROR(INDEX(kcd_code,MATCH({j},kcd_run,0)),0)',
            'w': f'=INT({pc}/100)', 'k': f'=MOD({pc},100)',
            'wco': f'=IF({c("w")}=0,0,N(INDEX({r.wh("co_i")},{c("w")})))',
            'whn': f'=IF({c("w")}=0,"",INDEX({r.wh("name")},{c("w")})&"")',
            'catn': f'=IF({c("k")}=0,"",INDEX({r.sku("name")},{c("k")})&"")',
            'unit': f'=IF({c("k")}=0,"",INDEX({r.sku("unit")},{c("k")})&"")',
            'oq': f'=IF({pc}=0,0,SUMIFS({r.kc("sq")},{r.kc("pc")},{pc},{r.kc("typ_i")},1))',
            'oa': f'=IF({pc}=0,0,SUMIFS({r.kc("sa")},{r.kc("pc")},{pc},{r.kc("typ_i")},1))',
            'qs': '=' + at('q', '初序'), 'as': '=' + at('a', '初序'),
            'qb': '=' + at('q', '月初序'), 'ab': '=' + at('a', '月初序'),
            'qe': '=' + at('q', '末序'), 'ae': '=' + at('a', '末序'),
            'pq': '=' + mon_('qp'), 'pa': '=' + mon_('ap'), 'sq': '=' + mon_('qs'), 'sc': '=' + mon_('cs'),
            'jq': f'={mon_("qa")}+{mon_("qe")}', 'ja': '=' + mon_('aadj'),
            'pqy': '=' + yr('qp'), 'pay': '=' + yr('ap'), 'sqy': '=' + yr('qs'), 'scy': '=' + yr('cs'),
            'jqy': f'={yr("qa")}+{yr("qe")}', 'jay': '=' + yr('aadj'),
            'ue': f'=IF(ABS({c("qe")})<0.000001,"",{c("ae")}/{c("qe")})',
        }
        f['act'] = (f'=IF(AND({pc}>0,OR(选公司=0,{c("wco")}=选公司),OR(ABS({c("qs")})>0.000001,ABS({c("as")})>0.005,ABS({c("qe")})>0.000001,'
                    f'ABS({c("ae")})>0.005,ABS({c("pqy")})>0.000001,ABS({c("pay")})>0.005,ABS({c("sqy")})>0.000001,ABS({c("jqy")})>0.000001,'
                    f'ABS({c("jay")})>0.005)),1,0)')
        f['kk'] = f'={"0" if j == 1 else P["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, P[k], v, None if k in ('whn', 'catn', 'unit') else INT if k in ('j', 'pc', 'w', 'k', 'wco', 'act', 'kk')
                   else '#,##0.0000' if k == 'ue' else MONEY)
    last_p = D0 + N_PAIR - 1
    for k, _ in KC_PL_SPEC:
        nm(f'kcd_{k}', loc(ws.title, P[k], D0, last_p))
    # ---------------- C: roll-forward
    F = KC_RF
    for j in range(1, N_PAIR + 1):
        prow = D0 + j - 1
        for m in range(1, N_MON + 1):
            rr = rf_row(j, m)
            c = lambda x: f'{F[x]}{rr}'
            up = lambda x: f'{F[x]}{rr - 1}'
            pc = c('rpc')
            sm = lambda rng_, pcr, extra='': f'IF({c("g")}=0,0,SUMIFS({rng_},{pcr},{pc},{extra}))'
            f = {
                'rj': j, 'rm': m,
                'rpc': f'=${P["pc"]}${prow}',
                'rwco': f'=${P["wco"]}${prow}',
                'g': f'=IF(OR({pc}=0,{m}>最后月序号),0,1)',
                'q0': f'=${P["oq"]}${prow}' if m == 1 else f'={up("q1")}',
                'a0': f'=${P["oa"]}${prow}' if m == 1 else f'={up("a1")}',
                'qp': '=' + sm(r.cg('qty'), r.cg('pc'), f'{r.cg("mi")},{m}'),
                'ap': '=' + sm(r.cg('amt'), r.cg('pc'), f'{r.cg("mi")},{m}'),
                'qs': '=' + sm(r.xs('qn'), r.xs('pc'), f'{r.xs("mi")},{m}'),
                'qa': '=' + sm(r.kc('sq'), r.kc('pc'), f'{r.kc("mi")},{m},{r.kc("hasamt")},0'),
                'qe': '=' + sm(r.kc('sq'), r.kc('pc'), f'{r.kc("mi")},{m},{r.kc("hasamt")},1'),
                'ae': '=' + sm(r.kc('sa'), r.kc('pc'), f'{r.kc("mi")},{m},{r.kc("hasamt")},1'),
            }
            prev_u = (f'IF(${P["oq"]}${prow}>0.000001,${P["oa"]}${prow}/${P["oq"]}${prow},0)' if m == 1 else up('u'))
            f['u'] = (f'=IF({pc}=0,0,IF({c("q0")}+{c("qp")}>0.000001,({c("a0")}+{c("ap")})/({c("q0")}+{c("qp")}),'
                      f'IF({c("qp")}>0.000001,{c("ap")}/{c("qp")},{prev_u})))')
            f.update({
                'cs': f'=IF({c("g")}=0,0,SUMIFS(ckd_cost,ckd_j,{j},ckd_mi,{m}))',
                'aadj': f'=ROUND({c("qa")}*{c("u")},2)+{c("ae")}',
                'q1': f'={c("q0")}+{c("qp")}-{c("qs")}+{c("qa")}+{c("qe")}',
                'a1': f'={c("a0")}+{c("ap")}-{c("cs")}+{c("aadj")}',
            })
            for k, v in f.items():
                helper(ws, rr, F[k], v, INT if k in ('rj', 'rm', 'rpc', 'rwco', 'g') else '0.0000' if k == 'u' else GENERAL_NUM)
    for k, _ in KC_RF_SPEC:
        nm(f'rf_{k}', rf(k))
    ROWS['kcd'] = dict(pl0=D0, rf0=D0)


GENERAL_NUM = '#,##0.00;[Red]-#,##0.00;"-"'

# ===================================================================================== 出库底稿
CK = cols_of([('mi', '月序'), ('s', '店铺'), ('co', '店铺公司'), ('j', '组合'), ('cost', '成本'), ('wco', '仓库公司')])


def build_ckd(ws, r):
    ws['A1'] = '出库底稿（隐藏）：销售汇总一行对一行：出库成本＝净出库数量×那个仓库、商品类别、月份的加权单价（到分）；库存底稿的出库成本就是这些加起来'
    for k, h in [('mi', '月序'), ('s', '店铺'), ('co', '店铺公司'), ('j', '组合'), ('cost', '成本'), ('wco', '仓库公司')]:
        head(ws, 5, CK[k], h, helper=True)
    for i in range(1, N_XS + 1):
        rr = D0 + i - 1
        c = lambda x: f'{CK[x]}{rr}'
        e = lambda k: f'INDEX({r.xs(k)},{i})'
        f = {
            'mi': f'=N({e("mi")})',
            's': f'=IF({c("mi")}=0,0,N({e("s_i")}))',
            'co': f'=IF({c("mi")}=0,0,N({e("co_i")}))',
            'j': f'=IF(N({e("pc")})=0,0,IFERROR(MATCH({e("pc")},kcd_pc,0),0))',
            'cost': f'=IF({c("j")}=0,0,ROUND(N({e("qn")})*INDEX(rf_u,({c("j")}-1)*{N_MON}+{c("mi")}),2))',
            'wco': f'=IF({c("j")}=0,0,INDEX(kcd_wco,{c("j")}))',
        }
        for k, v in f.items():
            helper(ws, rr, CK[k], v, GENERAL_NUM if k == 'cost' else INT)
    for k in CK:
        nm(f'ckd_{k}', loc(ws.title, CK[k], D0, D0 + N_XS - 1))


# ===================================================================================== 店铺底稿
DP_A_SPEC = [('s', '店铺'), ('m', '月'), ('g', '月序'), ('ok', '有效'), ('co', '公司'), ('pl', '平台'), ('acc', '钱包'), ('me', '月末'),
             ('cyc', '周期'), ('w', '权重'),
             ('rev', '净销售额'), ('feex', '销售汇总扣点'), ('cogs', '成本'), ('fee', '平台扣点'), ('ad', '推广费'), ('ship', '快递物流费'), ('sfee', '其他店铺费用'),
             ('pen', '平台其他扣款'), ('pinc', '平台其他收入'), ('contrib', '店铺利润'), ('wage', '工资社保'), ('rent', '房租水电'),
             ('office', '办公及其他'), ('tax', '税金'), ('fin', '财务费用'), ('oexp', '营业外支出'), ('it', '所得税'), ('oinc', '其他收入'),
             ('dnp', '直接利润'), ('spos', '正的销售额'), ('share', '分摊比例'), ('alloc', '分摊公共费用'), ('np', '净利润'),
             ('settle', '本月结算到账'), ('feebill', '账单平台扣费'), ('rend', '月末未结算'), ('over', '超期'), ('wbad', '钱包对不上'),
             ('sbad', '待结算对不上'), ('nact', '有数'), ('stat', '状态')]
DPA = cols_of(DP_A_SPEC)
DP_B_SPEC = [('s2', '店铺'), ('ok2', '有效'), ('co2', '公司'), ('name', '店铺名'), ('pln', '平台'), ('con', '公司名'), ('acc2', '钱包'),
             ('rs', '年初未结算'), ('rb', '月初未结算'), ('re', '月末未结算'), ('ds', '年初保证金'), ('de', '月末保证金'),
             ('wbe', '钱包月末余额'), ('wdd', '钱包对账日'), ('wthe', '钱包对方余额'), ('wdiff', '钱包差额'),
             ('sdd', '待结算对账日'), ('sthe', '待结算对方'), ('sdiff', '待结算差额'), ('act', '列'), ('kk', '累计')]
DPB = cols_of(DP_B_SPEC, start=len(DP_A_SPEC) + 2)
DPA_LINES = ['rev', 'cogs', 'fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'contrib', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it',
             'oinc', 'dnp', 'alloc', 'np']


def dpa_row(s, m):
    return D0 + (s - 1) * 12 + (m - 1)


def build_dpg(ws, r):
    ws['A1'] = ('店铺底稿（隐藏）：A 区＝每家店×首页年份 12 个月（利润表、公共费用分摊、平台对账）；B 区＝每家店一行（未结算、保证金、钱包、本月对账登记、列表）')
    for k, h in DP_A_SPEC:
        head(ws, 5, DPA[k], h, helper=True)
    for k, h in DP_B_SPEC:
        head(ws, 5, DPB[k], h, helper=True)
    x, z, d = r.xs, r.zj, r.zd
    for s in range(1, N_DP + 1):
        for m in range(1, 13):
            rr = dpa_row(s, m)
            c = lambda k: f'{DPA[k]}{rr}'
            g, ok = c('g'), c('ok')
            zitem = lambda it: f'SUMIFS({z("net")},{z("s_i")},{s},{z("mi")},{g},{z("eff")},{CT["费用"]},{z("item")},{it})'
            xsum = lambda k: f'SUMIFS({x(k)},{x("s_i")},{s},{x("mi")},{g})'
            G = lambda body: f'=IF({ok}=0,0,{body})'
            gc = f'MAX(0,MIN({N_MON},年初月序+{m - 1}))'
            f = {
                's': s, 'm': m,
                'g': f'=IF(OR(年初月序+{m - 1}<1,年初月序+{m - 1}>{N_MON}),-1,年初月序+{m - 1})',
                'ok': f'=N(INDEX({r.dp("ok")},{s}))',
                'co': f'=IF({ok}=0,0,N(INDEX({r.dp("co_i")},{s})))',
                'pl': f'=IF({ok}=0,0,N(INDEX({r.dp("pl_i")},{s})))',
                'acc': f'=IF({ok}=0,0,N(INDEX({r.dp("acc_i")},{s})))',
                'me': f'=DATE(选年,{m + 1},0)',
                'cyc': f'=IF({ok}=0,0,N(INDEX({r.dp("cyc_u")},{s})))',
                'w': f'=IF({ok}=0,0,N(INDEX({r.dp("w_u")},{s})))',
                'rev': G(xsum('net')),
                'feex': G(xsum('fee')),
                'cogs': G(f'SUMIFS(ckd_cost,ckd_s,{s},ckd_mi,{g})'),
                'fee': G(f'{c("feex")}-{zitem(1)}'),
                'ad': G(f'{xsum("ad")}-{zitem(2)}'),
                'ship': G(f'{xsum("ship")}-{zitem(3)}'),
                'sfee': G(f'{xsum("oth")}-{zitem(4)}'),
                'pen': G(f'SUMIFS({d("pen")},{d("s_i")},{s},{d("mi")},{g})'),
                'pinc': G(f'SUMIFS({d("pinc")},{d("s_i")},{s},{d("mi")},{g})'),
            }
            for key in BELOW:
                f[key] = G(f'-{zitem(ITEM_OF[key])}')
            f['oinc'] = G(f'SUMIFS({z("net")},{z("s_i")},{s},{z("mi")},{g},{z("eff")},{CT["其他收入"]})')
            f['contrib'] = '=' + pl_expr(c, 'contrib')
            f['dnp'] = f'={c("contrib")}-{c("wage")}-{c("rent")}-{c("office")}-{c("tax")}-{c("fin")}-{c("oexp")}-{c("it")}+{c("oinc")}'
            f['spos'] = f'=MAX(0,{c("rev")})'
            co, crow = c('co'), f'(({c("co")}-1)*12+{m})'
            sw, ss = f'INDEX(gsd_sw,MAX(1,{co}))', f'INDEX(gsd_spos,MAX(1,{crow}))'
            f['share'] = (f'=IF(OR({ok}=0,{co}=0),0,IF(AND(分摊方式=2,{sw}>0),{c("w")}/{sw},IF({ss}>0,{c("spos")}/{ss},0)))')
            f['alloc'] = f'=IF({c("share")}=0,0,INDEX(gsd_common,{crow})*{c("share")})'
            f['np'] = f'={c("dnp")}-{c("alloc")}'
            f['settle'] = G(f'SUMIFS({d("snet")},{d("s_i")},{s},{d("mi")},{g})+SUMIFS({z("net")},{z("s_i")},{s},{z("eff")},{CT["店铺回款"]},{z("mi")},{g})')
            f['feebill'] = G(f'SUMIFS({d("pfee")},{d("s_i")},{s},{d("mi")},{g})')
            f['rend'] = G(f'N(INDEX({r.dp("r0")},{s}))+SUMIFS({x("net")},{x("s_i")},{s},{mrange(x("mi"), "1", gc)})'
                          f'-SUMIFS({x("fee")},{x("s_i")},{s},{mrange(x("mi"), "1", gc)})'
                          f'-SUMIFS({d("snet")},{d("s_i")},{s},{mrange(d("mi"), "1", gc)})'
                          f'-SUMIFS({z("net")},{z("s_i")},{s},{z("eff")},{CT["店铺回款"]},{mrange(z("mi"), "1", gc)})')
            win = (f'{x("s_i")},{s},{x("mi")},">0",{x("date_u")},">"&({c("me")}-{c("cyc")}-宽限天数),{x("date_u")},"<="&{c("me")}')
            f['over'] = f'=IF(OR({ok}=0,{g}<1),0,MAX(0,{c("rend")}-(SUMIFS({x("net")},{win})-SUMIFS({x("fee")},{win}))))'
            f['wbad'] = (f'=IF(OR({ok}=0,{c("acc")}=0,{g}<1),0,COUNTIFS({r.dz("acc_i")},{c("acc")},{r.dz("kind")},1,{r.dz("mi")},{g},'
                         f'{r.dz("bad")},1))')
            f['sbad'] = f'=IF(OR({ok}=0,{g}<1),0,COUNTIFS({r.dz("s_i")},{s},{r.dz("kind")},2,{r.dz("mi")},{g},{r.dz("bad")},1))'
            f['nact'] = (f'=IF(OR(ABS({c("rev")})>0.005,ABS({c("settle")})>0.005,ABS({c("rend")})>0.005,{c("wbad")}+{c("sbad")}>0),1,0)')
            f['stat'] = (f'=IF(OR({ok}=0,{g}<1,{g}>最后月序号,{c("nact")}=0),"",IF({c("wbad")}+{c("sbad")}>0,"余额不符",IF({c("over")}>0.005,"超期",'
                         f'IF({c("rend")}<-0.005,"多结",IF({c("rend")}>0.005,"待结","✓")))))')
            for k, v in f.items():
                fm = INT if k in ('s', 'm', 'g', 'ok', 'co', 'pl', 'acc', 'cyc', 'wbad', 'sbad', 'nact') else DATE if k == 'me' \
                    else None if k == 'stat' else '0.0000' if k in ('share', 'w') else MONEY
                helper(ws, rr, DPA[k], v, fm)
    last_a = dpa_row(N_DP, 12)
    for k, _ in DP_A_SPEC:
        nm(f'dpg_{k}', loc(ws.title, DPA[k], D0, last_a))
    # ---------------- B: one row per store
    for s in range(1, N_DP + 1):
        rr = D0 + s - 1
        c = lambda k: f'{DPB[k]}{rr}'
        ok = c('ok2')
        R_at = lambda X: (f'IF({ok}=0,0,N(INDEX({r.dp("r0")},{s}))+SUMIFS({x("net")},{x("s_i")},{s},{mrange(x("mi"), "1", X)})'
                          f'-SUMIFS({x("fee")},{x("s_i")},{s},{mrange(x("mi"), "1", X)})'
                          f'-SUMIFS({d("snet")},{d("s_i")},{s},{mrange(d("mi"), "1", X)})'
                          f'-SUMIFS({z("net")},{z("s_i")},{s},{z("eff")},{CT["店铺回款"]},{mrange(z("mi"), "1", X)}))')
        D_at = lambda X: (f'IF({ok}=0,0,N(INDEX({r.dp("d0")},{s}))+SUMIFS({d("dep")},{d("s_i")},{s},{mrange(d("mi"), "1", X)})'
                          f'-SUMIFS({z("net")},{z("s_i")},{s},{z("eff")},{CT["保证金"]},{mrange(z("mi"), "1", X)}))')
        acc = c('acc2')
        dz = r.dz
        wsel = f'{dz("acc_i")},{acc},{dz("kind")},1,{dz("mi")},本月序'
        ssel = f'{dz("s_i")},{s},{dz("kind")},2,{dz("mi")},本月序'
        f = {
            's2': s,
            'ok2': f'=N(INDEX({r.dp("ok")},{s}))',
            'co2': f'=IF({ok}=0,0,N(INDEX({r.dp("co_i")},{s})))',
            'name': f'=IF({ok}=0,"",INDEX({r.dp("name")},{s})&"")',
            'pln': f'=IF({ok}=0,"",INDEX({r.dp("plat")},{s})&"")',
            'con': f'=IF({ok}=0,"",INDEX({r.dp("co")},{s})&"")',
            'acc2': f'=IF({ok}=0,0,N(INDEX({r.dp("acc_i")},{s})))',
            'rs': '=' + R_at('初序'), 'rb': '=' + R_at('月初序'), 're': '=' + R_at('末序'),
            'ds': '=' + D_at('初序'), 'de': '=' + D_at('末序'),
            'wbe': f'=IF({acc}=0,"",INDEX(zhd_be,{acc}))',
            'wdd': f'=IF(OR({acc}=0,本月序<1),0,_xlfn.MAXIFS({dz("date_u")},{wsel}))',
            'wthe': f'=IF({c("wdd")}=0,"",SUMIFS({dz("theirs")},{wsel},{dz("date_u")},{c("wdd")})/COUNTIFS({wsel},{dz("date_u")},{c("wdd")}))',
            'wdiff': f'=IF({c("wdd")}=0,"",SUMIFS({dz("diff")},{wsel},{dz("date_u")},{c("wdd")})/COUNTIFS({wsel},{dz("date_u")},{c("wdd")}))',
            'sdd': f'=IF(OR({ok}=0,本月序<1),0,_xlfn.MAXIFS({dz("date_u")},{ssel}))',
            'sthe': f'=IF({c("sdd")}=0,"",SUMIFS({dz("theirs")},{ssel},{dz("date_u")},{c("sdd")})/COUNTIFS({ssel},{dz("date_u")},{c("sdd")}))',
            'sdiff': f'=IF({c("sdd")}=0,"",SUMIFS({dz("diff")},{ssel},{dz("date_u")},{c("sdd")})/COUNTIFS({ssel},{dz("date_u")},{c("sdd")}))',
            'act': f'=IF(AND({ok}=1,OR(选公司=0,{c("co2")}=选公司)),1,0)',
            'kk': f'={"0" if s == 1 else DPB["kk"] + str(rr - 1)}+{c("act")}',
        }
        for k, v in f.items():
            fm = INT if k in ('s2', 'ok2', 'co2', 'acc2', 'act', 'kk') else None if k in ('name', 'pln', 'con') else \
                DATE if k in ('wdd', 'sdd') else MONEY
            helper(ws, rr, DPB[k], v, fm)
    last_b = D0 + N_DP - 1
    for k, _ in DP_B_SPEC:
        nm(f'dpb_{k}', loc(ws.title, DPB[k], D0, last_b))
    widths(ws, {DPB['name']: 16})


# ===================================================================================== 公司底稿
CL_ITEMS = [(key, ITEM_OF[key]) for key in ('fee', 'ad', 'ship', 'sfee', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it')]
GS_A_SPEC = ([('c', '公司'), ('m', '月'), ('g', '月序')] + [(f'cl_{k}', f'公司层面·{k}') for k, _ in CL_ITEMS]
             + [('cl_oinc', '公司层面·其他收入'), ('cl_loss', '存货损失')] + [(k, h) for k, h in PL_LINES]
             + [('common', '公共费用净额'), ('spos', '店铺正销售额'), ('salloc', '分到店铺'), ('unalloc', '没分出去')])
GSA = cols_of(GS_A_SPEC)
BS_KEYS = ['npc', 'cash', 'priv', 'rp', 'rn', 'dep', 'inv', 'app', 'apn', 'op', 'on', 'loan', 'fnet', 'inet', 'qnet', 'cap', 'div', 'ure',
           'ta', 'tl', 'te', 'chk']
GS_B_SPEC = ([('c2', '公司'), ('cn', '公司名'), ('ok', '有效'), ('sw', '权重合计'), ('plug', '开账倒算'), ('o_acc', '期初账户'), ('o_st', '期初店铺'),
              ('o_inv', '期初库存'), ('o_ap', '期初应付'), ('o_o', '期初往来'), ('o_l', '期初借款'), ('o_f', '期初店铺费用'), ('o_i', '期初内部往来'),
              ('o_k', '期初实收资本')]
             + [(f'{k}_{X}', f'{k}·{X}') for X in ('s', 'e') for k in BS_KEYS])
GSB = cols_of(GS_B_SPEC, start=len(GS_A_SPEC) + 2)


def gsa_row(c, m):
    return D0 + (c - 1) * 12 + (m - 1)


def build_gsd(ws, r):
    ws['A1'] = '公司底稿（隐藏）：A 区＝每家公司×首页年份 12 个月的利润表（店铺的加公司层面的）；B 区＝每家公司的资产负债表（年初 s、月末 e）'
    for k, h in GS_A_SPEC:
        head(ws, 5, GSA[k], h, helper=True)
    for k, h in GS_B_SPEC:
        head(ws, 5, GSB[k], h, helper=True)
    z = r.zj
    for co in range(1, N_CO + 1):
        for m in range(1, 13):
            rr = gsa_row(co, m)
            c = lambda k: f'{GSA[k]}{rr}'
            g = c('g')
            f = {'c': co, 'm': m, 'g': f'=IF(OR(年初月序+{m - 1}<1,年初月序+{m - 1}>{N_MON}),-1,年初月序+{m - 1})'}
            for key, it in CL_ITEMS:
                f[f'cl_{key}'] = (f'=-SUMIFS({z("net")},{z("gco_i")},{co},{z("s_i")},0,{z("mi")},{g},{z("eff")},{CT["费用"]},'
                                  f'{z("item")},{it})')
            f['cl_oinc'] = f'=SUMIFS({z("net")},{z("gco_i")},{co},{z("s_i")},0,{z("mi")},{g},{z("eff")},{CT["其他收入"]})'
            f['cl_loss'] = f'=-SUMIFS(rf_aadj,rf_rwco,{co},rf_rm,{g})'
            st = lambda key: f'SUMIFS(dpg_{key},dpg_co,{co},dpg_m,{m})'
            for key in PL_LEAF:
                if key == 'loss':
                    f[key] = f'={c("cl_loss")}'
                elif key in ('rev', 'cogs', 'pen', 'pinc'):
                    f[key] = '=' + st(key)
                elif key == 'oinc':
                    f[key] = f'={st(key)}+{c("cl_oinc")}'
                else:
                    f[key] = f'={st(key)}+{c("cl_" + key)}'
            for key in ('gp', 'contrib', 'pbt', 'np'):
                f[key] = '=' + pl_expr(c, key)
            f['common'] = '=' + '+'.join(c(f'cl_{k}') for k, _ in CL_ITEMS) + f'+{c("cl_loss")}-{c("cl_oinc")}'
            f['spos'] = f'={st("spos")}'
            f['salloc'] = f'={st("alloc")}'
            f['unalloc'] = f'={c("common")}-{c("salloc")}'
            for k, v in f.items():
                helper(ws, rr, GSA[k], v, INT if k in ('c', 'm', 'g') else MONEY)
    last_a = gsa_row(N_CO, 12)
    for k, _ in GS_A_SPEC:
        nm(f'gsd_{k}', loc(ws.title, GSA[k], D0, last_a))
    # ---------------- B: balance sheet per company
    x, d, q = r.xs, r.zd, r.qc
    for co in range(1, N_CO + 1):
        rr = D0 + co - 1
        c = lambda k: f'{GSB[k]}{rr}'
        qsum = lambda it: f'SUMIFS({q("amt")},{q("it")},{it},{q("co_i")},{co},{q("ok")},1)'
        f = {
            'c2': co,
            'cn': f'=INDEX({r.co("name")},{co})&""',
            'ok': f'=IF({c("cn")}="",0,1)',
            'sw': f'=SUMIFS({r.dp("w_u")},{r.dp("co_i")},{co},{r.dp("ok")},1)',
            'o_acc': f'=SUMIFS({r.acc("open")},{r.acc("co_i")},{co})',
            'o_st': f'=SUMIFS({r.dp("r0")},{r.dp("co_i")},{co},{r.dp("ok")},1)+SUMIFS({r.dp("d0")},{r.dp("co_i")},{co},{r.dp("ok")},1)',
            'o_inv': f'=SUMIFS(kcd_oa,kcd_wco,{co})',
            'o_ap': '=' + qsum(1), 'o_o': '=' + qsum(2), 'o_l': '=' + qsum(3), 'o_f': '=' + qsum(4), 'o_i': '=' + qsum(5), 'o_k': '=' + qsum(6),
        }
        f['plug'] = (f'=ROUND({c("o_acc")}+{c("o_st")}+{c("o_inv")}-{c("o_ap")}+{c("o_o")}-{c("o_l")}+{c("o_f")}+{c("o_i")}-{c("o_k")},2)')
        for X, cut in (('s', '初序'), ('e', '末序')):
            mr = lambda rng_: mrange(rng_, '1', cut)
            v = lambda k: c(f'{k}_{X}')
            f[f'npc_{X}'] = (f'=ROUND(SUMIFS({x("net")},{x("co_i")},{co},{mr(x("mi"))})-SUMIFS({x("fee")},{x("co_i")},{co},{mr(x("mi"))})'
                             f'-SUMIFS({x("ad")},{x("co_i")},{co},{mr(x("mi"))})-SUMIFS({x("ship")},{x("co_i")},{co},{mr(x("mi"))})'
                             f'-SUMIFS({x("oth")},{x("co_i")},{co},{mr(x("mi"))})-SUMIFS(ckd_cost,ckd_co,{co},{mr("ckd_mi")})'
                             f'-SUMIFS({d("pen")},{d("co_i")},{co},{mr(d("mi"))})+SUMIFS({d("pinc")},{d("co_i")},{co},{mr(d("mi"))})'
                             f'+SUMIFS(rf_aadj,rf_rwco,{co},{mr("rf_rm")})'
                             f'+SUMIFS({z("net")},{z("gco_i")},{co},{z("eff")},{CT["费用"]},{mr(z("mi"))})'
                             f'+SUMIFS({z("net")},{z("gco_i")},{co},{z("eff")},{CT["其他收入"]},{mr(z("mi"))}),2)')
            f[f'cash_{X}'] = f'=ROUND(SUMIFS(zhd_p{X},zhd_co,{co}),2)'
            f[f'priv_{X}'] = f'=ROUND(SUMIFS(zhd_n{X},zhd_co,{co}),2)'
            f[f'rp_{X}'] = f'=ROUND(SUMIFS(dpb_r{X},dpb_co2,{co},dpb_r{X},">0"),2)'
            f[f'rn_{X}'] = f'=ROUND(-SUMIFS(dpb_r{X},dpb_co2,{co},dpb_r{X},"<0"),2)'
            f[f'dep_{X}'] = f'=ROUND(SUMIFS(dpb_d{X},dpb_co2,{co}),2)'
            f[f'inv_{X}'] = f'=ROUND(SUMIFS(kcd_a{X},kcd_wco,{co}),2)'
            f[f'app_{X}'] = f'=ROUND(SUMIF(wld_ap{co}{X},">0"),2)'
            f[f'apn_{X}'] = f'=ROUND(-SUMIF(wld_ap{co}{X},"<0"),2)'
            f[f'op_{X}'] = f'=ROUND(SUMIF(wld_o{co}{X},">0"),2)'
            f[f'on_{X}'] = f'=ROUND(-SUMIF(wld_o{co}{X},"<0"),2)'
            f[f'loan_{X}'] = f'=ROUND({c("o_l")}+SUMIFS({z("net")},{z("gco_i")},{co},{z("eff")},{CT["借款"]},{mr(z("mi"))}),2)'
            f[f'fnet_{X}'] = (f'=ROUND({c("o_f")}-SUMIFS({z("net")},{z("gco_i")},{co},{z("eff")},{CT["店铺费用结算"]},{mr(z("mi"))})'
                              f'+SUMIFS({d("adpay")},{d("co_i")},{co},{mr(d("mi"))})-SUMIFS({x("ad")},{x("co_i")},{co},{mr(x("mi"))})'
                              f'-SUMIFS({x("ship")},{x("co_i")},{co},{mr(x("mi"))})-SUMIFS({x("oth")},{x("co_i")},{co},{mr(x("mi"))}),2)')
            ne = f'"<>"&{co}'
            f[f'inet_{X}'] = (f'=ROUND({c("o_i")}'
                              f'-SUMIFS({z("net")},{z("eff")},{CT["内部转账"]},{z("aco_i")},{co},{z("pco_i")},{ne},{mr(z("mi"))})'
                              f'+SUMIFS({z("net")},{z("eff")},{CT["内部转账"]},{z("pco_i")},{co},{z("aco_i")},{ne},{mr(z("mi"))})'
                              f'-SUMIFS({z("net")},{z("aco_i")},{co},{z("gco_i")},{ne},{mr(z("mi"))})'
                              f'+SUMIFS({z("net")},{z("gco_i")},{co},{z("aco_i")},{ne},{mr(z("mi"))})'
                              f'-SUMIFS({d("wchg")},{d("aco_i")},{co},{d("co_i")},{ne},{mr(d("mi"))})'
                              f'+SUMIFS({d("wchg")},{d("co_i")},{co},{d("aco_i")},{ne},{mr(d("mi"))})'
                              f'+SUMIFS(ckd_cost,ckd_wco,{co},ckd_co,{ne},{mr("ckd_mi")})'
                              f'-SUMIFS(ckd_cost,ckd_co,{co},ckd_wco,{ne},{mr("ckd_mi")}),2)')
            f[f'qnet_{X}'] = f'=ROUND(-SUMIFS({z("net")},{z("aco_i")},{co},{z("eff")},0,{mr(z("mi"))}),2)'
            f[f'cap_{X}'] = (f'=ROUND({c("o_k")}+SUMIFS({z("net")},{z("gco_i")},{co},{z("eff")},{CT["股东"]},{z("net")},">0",{mr(z("mi"))}),2)')
            f[f'div_{X}'] = (f'=ROUND(-SUMIFS({z("net")},{z("gco_i")},{co},{z("eff")},{CT["股东"]},{z("net")},"<0",{mr(z("mi"))}),2)')
            f[f'ure_{X}'] = f'=ROUND({c("plug")}+{v("npc")}-{v("div")},2)'
            f[f'ta_{X}'] = (f'=ROUND({v("cash")}+{v("rp")}+{v("apn")}+MAX(0,{v("fnet")})+{v("dep")}+{v("op")}+MAX(0,{v("qnet")})+{v("inv")}'
                            f'+MAX(0,{v("inet")}),2)')
            f[f'tl_{X}'] = (f'=ROUND({v("app")}+MAX(0,-{v("fnet")})+{v("rn")}+{v("on")}+{v("priv")}+MAX(0,-{v("qnet")})+MAX(0,-{v("inet")})'
                            f'+{v("loan")},2)')
            f[f'te_{X}'] = f'=ROUND({v("cap")}+{v("ure")},2)'
            f[f'chk_{X}'] = f'=ROUND({v("ta")}-{v("tl")}-{v("te")},2)'
        for k, v in f.items():
            helper(ws, rr, GSB[k], v, INT if k in ('c2', 'ok') else None if k == 'cn' else MONEY)
    last_b = D0 + N_CO - 1
    for k, _ in GS_B_SPEC:
        nm(f'gsb_{k}', loc(ws.title, GSB[k], D0, last_b))
    nm('gsd_clist', loc(ws.title, GSB['cn'], D0, last_b))
    nm('gsd_sw', loc(ws.title, GSB['sw'], D0, last_b))
    widths(ws, {GSB['cn']: 14})


# ===================================================================================== 往来底稿
WL_SPEC = ([('p', '序'), ('name', '名称'), ('type', '类型'), ('ok', '有效'), ('has', '有往来')]
           + [(f'ap{co}{X}', f'应付·{co}·{X}') for co in range(1, N_CO + 1) for X in ('s', 'e')]
           + [(f'o{co}{X}', f'其他往来·{co}·{X}') for co in range(1, N_CO + 1) for X in ('s', 'e')]
           + [('apb', '月初应付'), ('ape', '月末应付'), ('aps', '年初应付'), ('purm', '本月采购'), ('paym', '本月付款'), ('pury', '本年采购'),
              ('payy', '本年付款'), ('npur', '要票采购累计'), ('ivd', '收票累计'), ('ninv', '未收票'), ('ld', '最近对账日'), ('lthe', '对方余额'),
              ('ldiff', '差额'), ('act', '列'), ('kk', '累计'), ('acti', '列票'), ('kki', '累计票')])
WLc = cols_of(WL_SPEC)


def build_wld(ws, r):
    ws['A1'] = '往来底稿（隐藏）：每个往来单位一行：每家公司的应付、其他往来（年初 s、月末 e）；首页选的公司的应付、采购、付款、未收票、最近对账'
    for k, h in WL_SPEC:
        head(ws, 5, WLc[k], h, helper=True)
    z, g_, q, dz, fp = r.zj, r.cg, r.qc, r.dz, r.fp
    for p in range(1, N_DW + 1):
        rr = D0 + p - 1
        c = lambda k: f'{WLc[k]}{rr}'
        has = c('has')
        f = {
            'p': p,
            'name': f'=INDEX({r.dw("name")},{p})&""',
            'type': f'=N(INDEX({r.dw("type_i")},{p}))',
            'ok': f'=N(INDEX({r.dw("ok")},{p}))',
            'has': (f'=IF({c("ok")}=0,0,IF(COUNTIFS({q("p_i")},{p},{q("ok")},1)+COUNTIFS({g_("sup_i")},{p},{g_("mi")},">0")'
                    f'+COUNTIFS({z("p_i")},{p},{z("mi")},">0")>0,1,0))'),
        }
        for co in range(1, N_CO + 1):
            for X, cut in (('s', '初序'), ('e', '末序')):
                mr = lambda rng_: mrange(rng_, '1', cut)
                f[f'ap{co}{X}'] = (f'=IF({has}=0,0,SUMIFS({q("amt")},{q("it")},1,{q("p_i")},{p},{q("co_i")},{co},{q("ok")},1)'
                                   f'+SUMIFS({g_("amt")},{g_("sup_i")},{p},{g_("co_i")},{co},{mr(g_("mi"))})'
                                   f'+SUMIFS({z("net")},{z("p_i")},{p},{z("eff")},{CT["付货款"]},{z("gco_i")},{co},{mr(z("mi"))}))')
                f[f'o{co}{X}'] = (f'=IF({has}=0,0,SUMIFS({q("amt")},{q("it")},2,{q("p_i")},{p},{q("co_i")},{co},{q("ok")},1)'
                                  f'-SUMIFS({z("net")},{z("p_i")},{p},{z("eff")},{CT["往来"]},{z("gco_i")},{co},{mr(z("mi"))}))')
        ap_at = lambda cut: (f'IF({has}=0,0,SUMIFS({q("amt")},{q("it")},1,{q("p_i")},{p},{q("co_i")},公司准则,{q("ok")},1)'
                             f'+SUMIFS({g_("amt")},{g_("sup_i")},{p},{g_("co_i")},公司准则,{mrange(g_("mi"), "1", cut)})'
                             f'+SUMIFS({z("net")},{z("p_i")},{p},{z("eff")},{CT["付货款"]},{z("gco_i")},公司准则,{mrange(z("mi"), "1", cut)}))')
        pur = lambda a, b: f'IF({has}=0,0,SUMIFS({g_("amt")},{g_("sup_i")},{p},{g_("co_i")},公司准则,{mrange(g_("mi"), a, b)}))'
        pay = lambda a, b: (f'IF({has}=0,0,-SUMIFS({z("net")},{z("p_i")},{p},{z("eff")},{CT["付货款"]},{z("gco_i")},公司准则,'
                            f'{mrange(z("mi"), a, b)}))')
        dsel = f'{dz("p_i")},{p},{dz("kind")},3,{dz("ok")},1,{dz("co_i")},选公司,{dz("date_u")},"<="&月末'
        f.update({
            'apb': '=' + ap_at('月初序'), 'ape': '=' + ap_at('末序'), 'aps': '=' + ap_at('初序'),
            'purm': '=' + pur('本月序', '本月序'), 'paym': '=' + pay('本月序', '本月序'),
            'pury': '=' + pur('年起序', '末序'), 'payy': '=' + pay('年起序', '末序'),
            'npur': f'=IF({has}=0,0,SUMIFS({g_("amt")},{g_("sup_i")},{p},{g_("need_u")},1,{g_("co_i")},公司准则,{mrange(g_("mi"), "1", "末序")}))',
            'ivd': (f'=IF({c("ok")}=0,0,SUMIFS({fp("tot")},{fp("p_i")},{p},{fp("d_i")},2,{fp("co_i")},公司准则,{mrange(fp("mi"), "1", "末序")}))'),
            'ninv': f'=ROUND({c("npur")}-{c("ivd")},2)',
            'ld': f'=IF({c("ok")}=0,0,_xlfn.MAXIFS({dz("date_u")},{dsel}))',
        })
        same = f'{dz("p_i")},{p},{dz("kind")},3,{dz("ok")},1,{dz("co_i")},选公司,{dz("date_u")},{c("ld")}'
        f['lthe'] = f'=IF({c("ld")}=0,"",SUMIFS({dz("theirs")},{same})/COUNTIFS({same}))'
        f['ldiff'] = f'=IF({c("ld")}=0,"",SUMIFS({dz("diff")},{same})/COUNTIFS({same}))'
        f['act'] = (f'=IF(AND({has}=1,OR(ABS({c("apb")})>0.005,ABS({c("ape")})>0.005,ABS({c("aps")})>0.005,ABS({c("pury")})>0.005,'
                    f'ABS({c("payy")})>0.005,{c("ld")}>0)),1,0)')
        f['kk'] = f'={"0" if p == 1 else WLc["kk"] + str(rr - 1)}+{c("act")}'
        f['acti'] = f'=IF(AND({c("ok")}=1,OR(ABS({c("npur")})>0.005,ABS({c("ivd")})>0.005)),1,0)'
        f['kki'] = f'={"0" if p == 1 else WLc["kki"] + str(rr - 1)}+{c("acti")}'
        for k, v in f.items():
            helper(ws, rr, WLc[k], v, INT if k in ('p', 'type', 'ok', 'has', 'act', 'kk', 'acti', 'kki') else None if k == 'name' else
                   DATE if k == 'ld' else MONEY)
    last = D0 + N_DW - 1
    for k, _ in WL_SPEC:
        nm(f'wld_{k}', loc(ws.title, WLc[k], D0, last))
    widths(ws, {WLc['name']: 16})


# ===================================================================================== 账户底稿
ZH_SPEC = [('a', '序'), ('name', '账户'), ('co', '公司'), ('type', '类型'), ('open', '期初'), ('ok', '有效'),
           ('bs', '年初余额'), ('bb', '月初余额'), ('be', '月末余额'), ('ps', '年初(资产)'), ('ns', '年初(个人垫付)'), ('pe', '月末(资产)'),
           ('ne', '月末(个人垫付)'), ('inc', '本月收入'), ('out', '本月支出'), ('tin', '本月转入'), ('tout', '本月转出'), ('bill', '本月平台账单'),
           ('ld', '最近对账日'), ('lthe', '对账单余额'), ('ldiff', '差额'), ('act', '列'), ('kk', '累计')]
ZHc = cols_of(ZH_SPEC)


def build_zhd(ws, r):
    ws['A1'] = '账户底稿（隐藏）：每个资金账户一行：年初、月初、月末余额（含平台账单），本月收支、转入转出，最近一次对账登记'
    for k, h in ZH_SPEC:
        head(ws, 5, ZHc[k], h, helper=True)
    z, d, dz = r.zj, r.zd, r.dz
    for a in range(1, N_ACC + 1):
        rr = D0 + a - 1
        c = lambda k: f'{ZHc[k]}{rr}'
        bal = lambda cut: (f'IF({c("ok")}=0,0,ROUND(N({c("open")})+SUMIFS({z("net")},{z("acc_i")},{a},{mrange(z("mi"), "1", cut)})'
                           f'-SUMIFS({z("net")},{z("peer_i")},{a},{z("eff")},{CT["内部转账"]},{mrange(z("mi"), "1", cut)})'
                           f'+SUMIFS({d("wchg")},{d("acc_i")},{a},{mrange(d("mi"), "1", cut)}),2))')
        m_ = f'{z("mi")},本月序'
        tr_ = f'{z("eff")},{CT["内部转账"]}'
        dsel = f'{dz("acc_i")},{a},{dz("kind")},1,{dz("ok")},1,{dz("date_u")},"<="&月末'
        f = {
            'a': a,
            'name': f'=INDEX({r.acc("name")},{a})&""',
            'co': f'=N(INDEX({r.acc("co_i")},{a}))',
            'type': f'=N(INDEX({r.acc("type_i")},{a}))',
            'open': f'=N(INDEX({r.acc("open")},{a}))',
            'ok': f'=IF(AND({c("name")}<>"",{c("co")}>0),1,0)',
            'bs': '=' + bal('初序'), 'bb': '=' + bal('月初序'), 'be': '=' + bal('末序'),
            'ps': f'=IF({c("type")}=2,MAX(0,{c("bs")}),{c("bs")})', 'ns': f'=IF({c("type")}=2,MAX(0,-{c("bs")}),0)',
            'pe': f'=IF({c("type")}=2,MAX(0,{c("be")}),{c("be")})', 'ne': f'=IF({c("type")}=2,MAX(0,-{c("be")}),0)',
            'inc': f'=SUMIFS({z("net")},{z("acc_i")},{a},{z("eff")},"<>{CT["内部转账"]}",{z("net")},">0",{m_})',
            'out': f'=-SUMIFS({z("net")},{z("acc_i")},{a},{z("eff")},"<>{CT["内部转账"]}",{z("net")},"<0",{m_})',
            'tin': (f'=SUMIFS({z("net")},{z("acc_i")},{a},{tr_},{z("net")},">0",{m_})'
                    f'-SUMIFS({z("net")},{z("peer_i")},{a},{tr_},{z("net")},"<0",{m_})'),
            'tout': (f'=-SUMIFS({z("net")},{z("acc_i")},{a},{tr_},{z("net")},"<0",{m_})'
                     f'+SUMIFS({z("net")},{z("peer_i")},{a},{tr_},{z("net")},">0",{m_})'),
            'bill': f'=SUMIFS({d("wchg")},{d("acc_i")},{a},{d("mi")},本月序)',
            'ld': f'=IF({c("ok")}=0,0,_xlfn.MAXIFS({dz("date_u")},{dsel}))',
        }
        same = f'{dz("acc_i")},{a},{dz("kind")},1,{dz("ok")},1,{dz("date_u")},{c("ld")}'
        f['lthe'] = f'=IF({c("ld")}=0,"",SUMIFS({dz("theirs")},{same})/COUNTIFS({same}))'
        f['ldiff'] = f'=IF({c("ld")}=0,"",SUMIFS({dz("diff")},{same})/COUNTIFS({same}))'
        f['act'] = f'=IF(AND({c("ok")}=1,OR(选公司=0,{c("co")}=选公司)),1,0)'
        f['kk'] = f'={"0" if a == 1 else ZHc["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, ZHc[k], v, INT if k in ('a', 'co', 'type', 'ok', 'act', 'kk') else None if k == 'name' else
                   DATE if k == 'ld' else MONEY)
    last = D0 + N_ACC - 1
    for k, _ in ZH_SPEC:
        nm(f'zhd_{k}', loc(ws.title, ZHc[k], D0, last))
    widths(ws, {ZHc['name']: 16})


# ===================================================================================== 对账底稿
DZ_A0 = D0                                   # 店铺对账单: 销售汇总 + 平台账单 + 资金台帐
DZ_B0 = D0                                   # 供应商对账单: 采购入库 + 资金台帐
N_DA = N_XS + N_ZD + N_ZJ
N_DB = N_CG + N_ZJ
DZDc = dict(ka='A', kb='C', kf='E', kr='F')
SRC_A = (0, 20000, 40000)                    # 排序键＝日期×100000＋来源＋行号
SRC_B = (0, 50000)


def build_dzd(ws, r):
    ws['A1'] = ('对账底稿（隐藏）：A 列＝店铺对账单要列的行，C 列＝供应商对账单要列的行（排序键＝日期×100000＋来源＋行号），'
                'E、F 列＝本月对账登记有差额的')
    for k, h in (('ka', '店铺单·键'), ('kb', '供应商单·键'), ('kf', '本月有差额'), ('kr', '累计')):
        head(ws, 5, DZDc[k], h, helper=True)
    x, d, z, g_, dz = r.xs, r.zd, r.zj, r.cg, r.dz
    rr = DZ_A0
    inrange = lambda dd, a, b: f'{dd}>={a},{dd}<={b}'
    for src, n_, fn in ((0, N_XS, x), (1, N_ZD, d), (2, N_ZJ, z)):
        for i in range(1, n_ + 1):
            e = lambda k: f'INDEX({fn(k)},{i})'
            du = e('date_u')
            if src == 0:
                cond = f'AND({e("s_i")}=单店,N({e("mi")})>0,{inrange(du, "单起", "单止")},OR(N({e("net")})<>0,N({e("fee")})<>0))'
            elif src == 1:
                cond = f'AND({e("s_i")}=单店,N({e("mi")})>0,{inrange(du, "单起", "单止")},N({e("snet")})<>0)'
            else:
                cond = f'AND({e("s_i")}=单店,{e("eff")}={CT["店铺回款"]},{inrange(du, "单起", "单止")})'
            helper(ws, rr, DZDc['ka'], f'=IF(单店=0,"",IF({cond},{du}*100000+{SRC_A[src] + i},""))', '0')
            rr += 1
    nm('dzd_ka', loc(ws.title, DZDc['ka'], DZ_A0, DZ_A0 + N_DA - 1))
    rr = DZ_B0
    for src, n_, fn in ((0, N_CG, g_), (1, N_ZJ, z)):
        for i in range(1, n_ + 1):
            e = lambda k: f'INDEX({fn(k)},{i})'
            du = e('date_u')
            if src == 0:
                cond = f'AND({e("sup_i")}=单商,N({e("mi")})>0,OR(单司=0,{e("co_i")}=单司),{inrange(du, "单起2", "单止2")})'
            else:
                cond = f'AND({e("p_i")}=单商,{e("eff")}={CT["付货款"]},OR(单司=0,{e("gco_i")}=单司),{inrange(du, "单起2", "单止2")})'
            helper(ws, rr, DZDc['kb'], f'=IF(单商=0,"",IF({cond},{du}*100000+{SRC_B[src] + i},""))', '0')
            rr += 1
    nm('dzd_kb', loc(ws.title, DZDc['kb'], DZ_B0, DZ_B0 + N_DB - 1))
    for i in range(1, N_DZ + 1):
        rr = D0 + i - 1
        helper(ws, rr, DZDc['kf'], f'=IF(AND(本月序>0,N(INDEX({dz("mi")},{i}))=本月序,N(INDEX({dz("bad")},{i}))=1),1,0)', INT)
        helper(ws, rr, DZDc['kr'], f'={"0" if i == 1 else DZDc["kr"] + str(rr - 1)}+{DZDc["kf"]}{rr}', INT)
    nm('dzd_kr', loc(ws.title, DZDc['kr'], D0, D0 + N_DZ - 1))
