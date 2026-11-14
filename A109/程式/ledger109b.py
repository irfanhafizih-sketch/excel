"""A109 report book, hidden 底稿 sheets (part 2).
店铺底稿: A 区＝每家店×首页年份 12 个月：利润表每一行（人民币，店铺直接的）、公共费用分摊、平台对账（原币：应结、结算、未结算、超期、
  账单导入每个项目、提现充值核对、余额核对、状态）；B 区＝每家店一行：年初、月初、月末的未结算（原币、人民币）和保证金，钱包、本月对账登记、列表旗标。
主体底稿: A 区＝每个主体×12 个月：利润表每一行（店铺的加主体层面的，汇兑＝实现＋未实现）、公共费用（分到店铺的、没分出去的）；
  B 区＝每个主体一行：资产负债表每一行（年初 s、月末 e）。
往来底稿: 每个往来单位一行：每个主体的应付、其他往来（年初、月末），首页选的主体的应付（月初、月末、年初、本月本年采购付款）、未收票、最近对账。
账户底稿: 每个资金账户一行：年初、月初、月末余额（原币和人民币），本月收支、转入转出、平台账单／导入，最近一次对账登记。
对账底稿: 店铺对账单、供应商对账单要列的行（排序键＝日期×100000＋来源＋行号），本月对账登记有差额的，本月有实现汇兑的资金台帐行。"""
from rbase109 import *
from ledger109 import NP

# ===================================================================================== 店铺底稿
IMP = ['i1', 'i2', 'i3', 'i4', 'i5', 'i6', 'i7', 'i0']
DP_A_SPEC = ([('s', '店铺'), ('m', '月'), ('g', '月序'), ('ok', '有效'), ('co', '主体'), ('pl', '平台'), ('acc', '钱包'), ('cur', '币种'),
              ('me', '月末'), ('cyc', '周期'), ('w', '权重'), ('key', '店月键'),
              ('rev', '净销售额'), ('feex', '销售汇总扣点'), ('cogs', '成本'), ('fee', '平台扣点'), ('ad', '推广费'), ('ship', '快递物流费'),
              ('sfee', '其他店铺费用'), ('pen', '平台其他扣款'), ('pinc', '平台其他收入'), ('contrib', '店铺利润'), ('wage', '工资社保'),
              ('rent', '房租水电'), ('office', '办公及其他'), ('tax', '税金'), ('fin', '财务费用'), ('oexp', '营业外支出'), ('it', '所得税'),
              ('oinc', '其他收入'), ('dnp', '直接利润'), ('spos', '正的销售额'), ('share', '分摊比例'), ('alloc', '分摊公共费用'), ('np', '净利润'),
              ('rev_o', '净销售额(原币)'), ('feex_o', '扣点(原币)'), ('due_o', '应结(原币)'), ('settle_o', '结算到账(原币)'),
              ('settle_c', '结算到账(人民币)'), ('feebill_o', '账单扣费(原币)'), ('rend_o', '月末未结算(原币)'), ('rend_c', '月末未结算(人民币)'),
              ('over_o', '超期(原币)'), ('over_c', '超期(人民币)'), ('wbad', '钱包对不上'), ('sbad', '待结算对不上')]
             + [(k, f'导入项目{k[1]}') for k in IMP]
             + [('wdi', '导入提现'), ('wdz', '资金台帐转出'), ('tpi', '导入充值'), ('tpz', '资金台帐转入'), ('nimp', '导入笔数'), ('nzd', '账单笔数'),
                ('both', '两边都记'), ('lastk', '最后一笔键'), ('ibal', '平台显示余额'), ('wbal', '钱包月末余额'), ('bdiff', '余额差'),
                ('bbad', '余额不符(导入)'), ('wdbad', '提现不符'), ('nact', '有数'), ('stat', '状态')])
DPA = cols_of(DP_A_SPEC)
DP_B_SPEC = [('s2', '店铺'), ('ok2', '有效'), ('co2', '主体'), ('name', '店铺名'), ('pln', '平台'), ('con', '主体名'), ('curn', '币种'),
             ('reg', '区域'), ('acc2', '钱包'), ('rs', '年初未结算'), ('rb', '月初未结算'), ('re', '月末未结算'), ('rsc', '年初未结算(人民币)'),
             ('rbc', '月初未结算(人民币)'), ('rec', '月末未结算(人民币)'), ('d0c', '期初保证金(人民币)'), ('ds', '年初保证金'), ('de', '月末保证金'),
             ('dso', '年初保证金(原币)'), ('deo', '月末保证金(原币)'), ('wbe', '钱包月末余额'), ('wdd', '钱包对账日'), ('wthe', '钱包对方余额'),
             ('wdiff', '钱包差额'), ('sdd', '待结算对账日'), ('sthe', '待结算对方'), ('sdiff', '待结算差额'), ('act', '列'), ('kk', '累计'),
             ('iact', '导入列'), ('ikk', '导入累计')]
DPB = cols_of(DP_B_SPEC, start=len(DP_A_SPEC) + 2)
STATS = ['✓', '待结', '超期', '多结', '两边都记', '提现不符', '余额不符（导入）', '余额不符']


def dpa_row(s, m):
    return D0 + (s - 1) * 12 + (m - 1)


def build_dpg(ws, r):
    ws['A1'] = ('店铺底稿（隐藏）：A 区＝每家店×首页年份 12 个月（利润表、公共费用分摊、平台对账、账单导入核对）；B 区＝每家店一行（未结算、保证金、钱包、'
                '本月对账登记、列表）')
    for k, h in DP_A_SPEC:
        head(ws, 5, DPA[k], h, helper=True)
    for k, h in DP_B_SPEC:
        head(ws, 5, DPB[k], h, helper=True)
    x, z, d, dr, dz = r.xs, r.zj, r.zd, r.dr, r.dz
    for s in range(1, N_DP + 1):
        for m in range(1, 13):
            rr = dpa_row(s, m)
            c = lambda k: f'{DPA[k]}{rr}'
            g, ok, key, acc = c('g'), c('ok'), c('key'), c('acc')
            zitem = lambda it: f'SUMIFS({z("cnet")},{z("smk")},{key},{z("eff")},{CT["费用"]},{z("item")},{it})'
            xsum = lambda k: f'SUMIFS({x(k)},{x("smk")},{key})'
            f = {
                's': s, 'm': m,
                'g': f'=IF(OR(年初月序+{m - 1}<1,年初月序+{m - 1}>{N_MON}),-1,年初月序+{m - 1})',
                'ok': f'=N(INDEX({r.dp("ok")},{s}))',
                'co': f'=IF({ok}=0,0,N(INDEX({r.dp("co_i")},{s})))',
                'pl': f'=IF({ok}=0,0,N(INDEX({r.dp("pl_i")},{s})))',
                'acc': f'=IF({ok}=0,0,N(INDEX({r.dp("acc_i")},{s})))',
                'cur': f'=IF({ok}=0,0,N(INDEX({r.dp("cur_i")},{s})))',
                'me': f'=DATE(选年,{m + 1},0)',
                'cyc': f'=IF({ok}=0,0,N(INDEX({r.dp("cyc_u")},{s})))',
                'w': f'=IF({ok}=0,0,N(INDEX({r.dp("w_u")},{s})))',
                'key': f'=IF(OR({ok}=0,{g}<1),-1,{s * 1000}+{g})',
                'rev': '=' + xsum('c_net'),
                'feex': '=' + xsum('c_fee'),
                'cogs': f'=SUMIFS(ckd_cost,ckd_smk,{key})',
                'fee': f'={c("feex")}-{zitem(1)}',
                'ad': f'={xsum("c_ad")}-{zitem(2)}',
                'ship': f'={xsum("c_ship")}-{zitem(3)}',
                'sfee': f'={xsum("c_oth")}-{zitem(4)}',
                'pen': f'=SUMIFS({d("c_pen")},{d("smk")},{key})-SUMIFS({dr("camt")},{dr("smk")},{key},{dr("pj")},5)',
                'pinc': f'=SUMIFS({d("c_pinc")},{d("smk")},{key})+SUMIFS({dr("camt")},{dr("smk")},{key},{dr("pj")},6)',
            }
            for kk_ in BELOW:
                f[kk_] = f'=-{zitem(ITEM_OF[kk_])}'
            f['oinc'] = f'=SUMIFS({z("cnet")},{z("smk")},{key},{z("eff")},{CT["其他收入"]})'
            f['contrib'] = '=' + pl_expr(c, 'contrib')
            f['dnp'] = f'={c("contrib")}-{c("wage")}-{c("rent")}-{c("office")}-{c("tax")}-{c("fin")}-{c("oexp")}-{c("it")}+{c("oinc")}'
            f['spos'] = f'=MAX(0,{c("rev")})'
            co, crow = c('co'), f'(({c("co")}-1)*12+{m})'
            sw, ss = f'INDEX(gsd_sw,MAX(1,{co}))', f'INDEX(gsd_spos,MAX(1,{crow}))'
            f['share'] = (f'=IF(OR({ok}=0,{co}=0),0,IF(AND(分摊方式=2,{sw}>0),{c("w")}/{sw},IF({ss}>0,{c("spos")}/{ss},0)))')
            f['alloc'] = f'=IF({c("share")}=0,0,INDEX(gsd_common,{crow})*{c("share")})'
            f['np'] = f'={c("dnp")}-{c("alloc")}'
            f['rev_o'] = '=' + xsum('net')
            f['feex_o'] = '=' + xsum('fee')
            f['due_o'] = '=' + xsum('due')
            f['settle_o'] = (f'=SUMIFS({d("snet")},{d("smk")},{key})+SUMIFS({dr("sn")},{dr("smk")},{key})'
                             f'+SUMIFS({z("samt")},{z("smk")},{key},{z("eff")},{CT["店铺回款"]})')
            f['settle_c'] = f'=SUMIFS({d("c_snet")},{d("smk")},{key})+SUMIFS({dr("csn")},{dr("smk")},{key})+SUMIFS({z("cstore")},{z("smk")},{key})'
            f['feebill_o'] = f'=SUMIFS({d("pfee")},{d("smk")},{key})-SUMIFS({dr("amt")},{dr("smk")},{key},{dr("pj")},2)'
            hrow = N_ACC + s
            f['rend_o'] = f'=IF({ok}=0,0,INDEX(hdd_Bgrid,{hrow},{m + 1}))'
            f['rend_c'] = f'=IF({ok}=0,0,ROUND(INDEX(hdd_Kgrid,{hrow},{m + 1})+INDEX(hdd_Agrid,{hrow},{m + 1}),2))'
            win = (f'{x("s_i")},{s},{x("mi")},">0",{x("date_u")},">"&({c("me")}-{c("cyc")}-宽限天数),{x("date_u")},"<="&{c("me")}')
            f['over_o'] = f'=IF(OR({ok}=0,{g}<1),0,MAX(0,{c("rend_o")}-SUMIFS({x("due")},{win})))'
            f['over_c'] = f'=IF(ABS({c("rend_o")})<0.005,0,ROUND({c("over_o")}*{c("rend_c")}/{c("rend_o")},2))'
            f['wbad'] = (f'=IF(OR({ok}=0,{acc}=0,{g}<1),0,COUNTIFS({dz("acc_i")},{acc},{dz("kind")},1,{dz("mi")},{g},{dz("bad")},1))')
            f['sbad'] = f'=IF(OR({ok}=0,{g}<1),0,COUNTIFS({dz("s_i")},{s},{dz("kind")},2,{dz("mi")},{g},{dz("bad")},1))'
            for k_ in IMP:
                f[k_] = f'=SUMIFS({dr("amt")},{dr("smk")},{key},{dr("pj")},{k_[1]})'
            f.update({
                'wdi': f'=IF({acc}=0,0,-SUMIFS({dr("amt")},{dr("acc_i")},{acc},{dr("mi")},{g},{dr("pj")},8))',
                'wdz': f'=IF({acc}=0,0,SUMIFS({z("fo")},{z("fa")},{acc},{z("mi")},{g}))',
                'tpi': f'=IF({acc}=0,0,SUMIFS({dr("amt")},{dr("acc_i")},{acc},{dr("mi")},{g},{dr("pj")},9))',
                'tpz': f'=IF({acc}=0,0,SUMIFS({z("ti")},{z("ta")},{acc},{z("mi")},{g}))',
                'nimp': f'=COUNTIFS({dr("smk")},{key})',
                'nzd': f'=COUNTIFS({d("smk")},{key})',
                'both': f'=IF(AND({c("nimp")}>0,{c("nzd")}>0),1,0)',
                'lastk': f'=IF(OR({ok}=0,{g}<1,{acc}=0),0,_xlfn.MAXIFS({dr("sk")},{dr("st")},{s},{dr("hasbal")},1,{dr("mi")},"<="&{g}))',
                'ibal': f'=IF({c("lastk")}=0,0,SUMIFS({dr("bv")},{dr("sk")},{c("lastk")}))',
                'wbal': f'=IF({acc}=0,0,INDEX(hdd_Bgrid,{acc},{m + 1}))',
                'bdiff': f'=IF({c("lastk")}=0,0,ROUND({c("wbal")}-{c("ibal")},2))',
                'bbad': f'=IF(AND({c("lastk")}>0,ABS({c("bdiff")})>0.005),1,0)',
                'wdbad': f'=IF(AND({c("nimp")}>0,OR(ABS({c("wdi")}-{c("wdz")})>0.005,ABS({c("tpi")}-{c("tpz")})>0.005)),1,0)',
                'nact': (f'=IF(OR(ABS({c("rev_o")})>0.005,ABS({c("settle_o")})>0.005,ABS({c("rend_o")})>0.005,{c("wbad")}+{c("sbad")}>0,'
                         f'{c("nimp")}>0),1,0)'),
            })
            f['stat'] = (f'=IF(OR({ok}=0,{g}<1,{g}>最后月序号,{c("nact")}=0),"",IF({c("wbad")}+{c("sbad")}>0,"余额不符",IF({c("bbad")}=1,"余额不符（导入）",'
                         f'IF({c("wdbad")}=1,"提现不符",IF({c("both")}=1,"两边都记",IF({c("over_o")}>0.005,"超期",IF({c("rend_o")}<-0.005,"多结",'
                         f'IF({c("rend_o")}>0.005,"待结","✓"))))))))')
            ints = ('s', 'm', 'g', 'ok', 'co', 'pl', 'acc', 'cur', 'cyc', 'key', 'wbad', 'sbad', 'nimp', 'nzd', 'both', 'bbad', 'wdbad', 'nact')
            for k, v in f.items():
                fm = INT if k in ints else DATE if k == 'me' else None if k == 'stat' else '0.0000' if k in ('share', 'w') else \
                    '0' if k == 'lastk' else MONEY
                helper(ws, rr, DPA[k], v, fm)
    last_a = dpa_row(N_DP, 12)
    for k, _ in DP_A_SPEC:
        nm(f'dpg_{k}', loc(ws.title, DPA[k], D0, last_a))
    # ---------------- B: one row per store
    for s in range(1, N_DP + 1):
        rr = D0 + s - 1
        c = lambda k: f'{DPB[k]}{rr}'
        ok = c('ok2')
        hrow = N_ACC + s
        dep = lambda cut: (f'{c("d0c")}+SUMIFS({d("c_dep")},{krange(d("smk"), s, 1, cut)})-SUMIFS({dr("camt")},{krange(dr("smk"), s, 1, cut)},'
                           f'{dr("pj")},7)-SUMIFS({z("cnet")},{krange(z("smk"), s, 1, cut)},{z("eff")},{CT["保证金"]})')
        depo = lambda cut: (f'N(INDEX({r.dp("d0")},{s}))+SUMIFS({d("dep")},{krange(d("smk"), s, 1, cut)})+SUMIFS({dr("dp")},{krange(dr("smk"), s, 1, cut)})'
                            f'-SUMIFS({z("samt")},{krange(z("smk"), s, 1, cut)},{z("eff")},{CT["保证金"]})')
        acc = c('acc2')
        wsel = f'{dz("acc_i")},{acc},{dz("kind")},1,{dz("mi")},本月序'
        ssel = f'{dz("s_i")},{s},{dz("kind")},2,{dz("mi")},本月序'
        f = {
            's2': s,
            'ok2': f'=N(INDEX({r.dp("ok")},{s}))',
            'co2': f'=IF({ok}=0,0,N(INDEX({r.dp("co_i")},{s})))',
            'name': f'=IF({ok}=0,"",INDEX({r.dp("name")},{s})&"")',
            'pln': f'=IF({ok}=0,"",INDEX({r.dp("plat")},{s})&"")',
            'con': f'=IF({ok}=0,"",INDEX({r.dp("co")},{s})&"")',
            'curn': f'=IF({ok}=0,"",INDEX({r.dp("curx")},{s})&"")',
            'reg': f'=IF({ok}=0,0,N(INDEX({r.dp("reg")},{s})))',
            'acc2': f'=IF({ok}=0,0,N(INDEX({r.dp("acc_i")},{s})))',
            'rs': f'=IF({ok}=0,0,INDEX(hdd_Bgrid,{hrow},1))',
            'rb': f'=IF({ok}=0,0,INDEX(hdd_Bgrid,{hrow},选月))',
            're': f'=IF({ok}=0,0,INDEX(hdd_Bgrid,{hrow},选月+1))',
            'rsc': f'=IF({ok}=0,0,INDEX(hdd_vS,{hrow}))',
            'rbc': f'=IF({ok}=0,0,INDEX(hdd_vB,{hrow}))',
            'rec': f'=IF({ok}=0,0,INDEX(hdd_vE,{hrow}))',
            'd0c': f'=IF({ok}=0,0,ROUND(N(INDEX({r.dp("d0")},{s}))*N(INDEX({r.dp("orate")},{s})),2))',
            'ds': f'=IF({ok}=0,0,ROUND({dep("初序")},2))',
            'de': f'=IF({ok}=0,0,ROUND({dep("末序")},2))',
            'dso': f'=IF({ok}=0,0,ROUND({depo("初序")},2))',
            'deo': f'=IF({ok}=0,0,ROUND({depo("末序")},2))',
            'wbe': f'=IF({acc}=0,"",INDEX(hdd_Bgrid,{acc},选月+1))',
            'wdd': f'=IF(OR({acc}=0,本月序<1),0,_xlfn.MAXIFS({dz("date_u")},{wsel}))',
            'wthe': f'=IF({c("wdd")}=0,"",SUMIFS({dz("theirs")},{wsel},{dz("date_u")},{c("wdd")})/COUNTIFS({wsel},{dz("date_u")},{c("wdd")}))',
            'wdiff': f'=IF({c("wdd")}=0,"",SUMIFS({dz("diff")},{wsel},{dz("date_u")},{c("wdd")})/COUNTIFS({wsel},{dz("date_u")},{c("wdd")}))',
            'sdd': f'=IF(OR({ok}=0,本月序<1),0,_xlfn.MAXIFS({dz("date_u")},{ssel}))',
            'sthe': f'=IF({c("sdd")}=0,"",SUMIFS({dz("theirs")},{ssel},{dz("date_u")},{c("sdd")})/COUNTIFS({ssel},{dz("date_u")},{c("sdd")}))',
            'sdiff': f'=IF({c("sdd")}=0,"",SUMIFS({dz("diff")},{ssel},{dz("date_u")},{c("sdd")})/COUNTIFS({ssel},{dz("date_u")},{c("sdd")}))',
            'act': f'=IF(AND({ok}=1,OR(选主体=0,{c("co2")}=选主体)),1,0)',
            'kk': f'={"0" if s == 1 else DPB["kk"] + str(rr - 1)}+{c("act")}',
            'iact': (f'=IF(AND({c("act")}=1,选月>=1,OR(INDEX(dpg_nimp,{(s - 1) * 12}+选月)>0,INDEX(dpg_lastk,{(s - 1) * 12}+选月)>0)),1,0)'),
            'ikk': f'={"0" if s == 1 else DPB["ikk"] + str(rr - 1)}+{c("iact")}',
        }
        for k, v in f.items():
            fm = INT if k in ('s2', 'ok2', 'co2', 'reg', 'acc2', 'act', 'kk', 'iact', 'ikk') else None if k in ('name', 'pln', 'con', 'curn') else \
                DATE if k in ('wdd', 'sdd') else MONEY
            helper(ws, rr, DPB[k], v, fm)
    last_b = D0 + N_DP - 1
    for k, _ in DP_B_SPEC:
        nm(f'dpb_{k}', loc(ws.title, DPB[k], D0, last_b))
    widths(ws, {DPB['name']: 16})


# ===================================================================================== 主体底稿
CL_ITEMS = [(key, ITEM_OF[key]) for key in ('fee', 'ad', 'ship', 'sfee', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it')]
GS_A_SPEC = ([('c', '主体'), ('m', '月'), ('g', '月序')] + [(f'cl_{k}', f'主体层面·{k}') for k, _ in CL_ITEMS]
             + [('cl_oinc', '主体层面·其他收入'), ('cl_loss', '存货损失'), ('cl_fxr', '实现汇兑'), ('cl_fxu', '未实现汇兑')]
             + [(k, h) for k, h in PL_LINES]
             + [('common', '公共费用净额'), ('spos', '店铺正销售额'), ('salloc', '分到店铺'), ('unalloc', '没分出去')])
GSA = cols_of(GS_A_SPEC)
BS_KEYS = ['npc', 'cash', 'priv', 'rp', 'rn', 'dep', 'inv', 'app', 'apn', 'op', 'on', 'loan', 'fnet', 'inet', 'qnet', 'cap', 'div', 'ure',
           'ta', 'tl', 'te', 'chk']
GS_B_SPEC = ([('c2', '主体'), ('cn', '主体名'), ('ok', '有效'), ('sw', '权重合计'), ('plug', '开账倒算'), ('o_acc', '期初账户'), ('o_st', '期初店铺'),
              ('o_inv', '期初库存'), ('o_ap', '期初应付'), ('o_o', '期初往来'), ('o_l', '期初借款'), ('o_f', '期初店铺费用'), ('o_i', '期初内部往来'),
              ('o_k', '期初实收资本')]
             + [(f'{k}_{X}', f'{k}·{X}') for X in ('s', 'e') for k in BS_KEYS])
GSB = cols_of(GS_B_SPEC, start=len(GS_A_SPEC) + 2)


def gsa_row(c, m):
    return D0 + (c - 1) * 12 + (m - 1)


def build_gsd(ws, r):
    ws['A1'] = '主体底稿（隐藏）：A 区＝每个主体×首页年份 12 个月的利润表（店铺的加主体层面的）；B 区＝每个主体的资产负债表（年初 s、月末 e）'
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
                f[f'cl_{key}'] = (f'=-SUMIFS({z("cnet")},{z("gco_i")},{co},{z("s_i")},0,{z("mi")},{g},{z("eff")},{CT["费用"]},'
                                  f'{z("item")},{it})')
            f['cl_oinc'] = f'=SUMIFS({z("cnet")},{z("gco_i")},{co},{z("s_i")},0,{z("mi")},{g},{z("eff")},{CT["其他收入"]})'
            f['cl_loss'] = f'=-SUMIFS(tzd_lamt,tzd_wco,{co},tzd_mi,{g})'
            f['cl_fxr'] = f'=SUMIFS({z("fx")},{z("fxco")},{co},{z("mi")},{g})'
            f['cl_fxu'] = f'=SUMIFS(hdd_U{m},hdd_co,{co})'
            st = lambda key: f'SUMIFS(dpg_{key},dpg_co,{co},dpg_m,{m})'
            for key in PL_LEAF:
                if key == 'loss':
                    f[key] = f'={c("cl_loss")}'
                elif key == 'fx':
                    f[key] = f'=-({c("cl_fxr")}+{c("cl_fxu")})'
                elif key in ('rev', 'cogs', 'pen', 'pinc'):
                    f[key] = '=' + st(key)
                elif key == 'oinc':
                    f[key] = f'={st(key)}+{c("cl_oinc")}'
                else:
                    f[key] = f'={st(key)}+{c("cl_" + key)}'
            for key in ('gp', 'contrib', 'pbt', 'np'):
                f[key] = '=' + pl_expr(c, key)
            f['common'] = '=' + '+'.join(c(f'cl_{k}') for k, _ in CL_ITEMS) + f'+{c("cl_loss")}+{c("fx")}-{c("cl_oinc")}'
            f['spos'] = f'={st("spos")}'
            f['salloc'] = f'={st("alloc")}'
            f['unalloc'] = f'={c("common")}-{c("salloc")}'
            for k, v in f.items():
                helper(ws, rr, GSA[k], v, INT if k in ('c', 'm', 'g') else MONEY)
    last_a = gsa_row(N_CO, 12)
    for k, _ in GS_A_SPEC:
        nm(f'gsd_{k}', loc(ws.title, GSA[k], D0, last_a))
    # ---------------- B: balance sheet per 主体
    x, d, q, dr = r.xs, r.zd, r.qc, r.dr
    for co in range(1, N_CO + 1):
        rr = D0 + co - 1
        c = lambda k: f'{GSB[k]}{rr}'
        qsum = lambda it: f'SUMIFS({q("amt")},{q("it")},{it},{q("co_i")},{co},{q("ok")},1)'
        f = {
            'c2': co,
            'cn': f'=INDEX({r.co("name")},{co})&""',
            'ok': f'=IF({c("cn")}="",0,1)',
            'sw': f'=SUMIFS({r.dp("w_u")},{r.dp("co_i")},{co},{r.dp("ok")},1)',
            'o_acc': f'=SUMIFS(hdd_ko,hdd_typ,1,hdd_co,{co})',
            'o_st': f'=SUMIFS(hdd_ko,hdd_typ,2,hdd_co,{co})+SUMIFS(dpb_d0c,dpb_co2,{co})',
            'o_inv': f'=SUMIFS(tzd_oamt,tzd_wco,{co})',
            'o_ap': '=' + qsum(1), 'o_o': '=' + qsum(2), 'o_l': '=' + qsum(3), 'o_f': '=' + qsum(4), 'o_i': '=' + qsum(5), 'o_k': '=' + qsum(6),
        }
        f['plug'] = (f'=ROUND({c("o_acc")}+{c("o_st")}+{c("o_inv")}-{c("o_ap")}+{c("o_o")}-{c("o_l")}+{c("o_f")}+{c("o_i")}-{c("o_k")},2)')
        for X, cut, P in (('s', '初序', 'S'), ('e', '末序', 'E')):
            le = f'"<="&{cut}'
            v = lambda k: c(f'{k}_{X}')
            ne = f'"<>"&{co}'
            f[f'npc_{X}'] = (f'=ROUND(SUMIFS({x("c_pl")},{x("co_i")},{co},{x("mi")},{le})-SUMIFS(ckd_cost,ckd_co,{co},ckd_mi,{le})'
                             f'+SUMIFS({d("c_pl")},{d("co_i")},{co},{d("mi")},{le})+SUMIFS({dr("cpl")},{dr("co_i")},{co},{dr("mi")},{le})'
                             f'+SUMIFS(tzd_lamt,tzd_wco,{co},tzd_mi,{le})'
                             f'+SUMIFS({z("cnet")},{z("gco_i")},{co},{z("eff")},{CT["费用"]},{z("mi")},{le})'
                             f'+SUMIFS({z("cnet")},{z("gco_i")},{co},{z("eff")},{CT["其他收入"]},{z("mi")},{le})'
                             f'+SUMIFS({z("fx")},{z("fxco")},{co},{z("mi")},{le})+SUMIFS(hdd_adj{P},hdd_co,{co}),2)')
            f[f'cash_{X}'] = f'=ROUND(SUMIFS(zhd_p{X},zhd_co,{co}),2)'
            f[f'priv_{X}'] = f'=ROUND(SUMIFS(zhd_n{X},zhd_co,{co}),2)'
            f[f'rp_{X}'] = f'=ROUND(SUMIFS(dpb_r{X}c,dpb_co2,{co},dpb_r{X}c,">0"),2)'
            f[f'rn_{X}'] = f'=ROUND(-SUMIFS(dpb_r{X}c,dpb_co2,{co},dpb_r{X}c,"<0"),2)'
            f[f'dep_{X}'] = f'=ROUND(SUMIFS(dpb_d{X},dpb_co2,{co}),2)'
            f[f'inv_{X}'] = (f'=ROUND(SUMIFS(tzd_oamt,tzd_wco,{co})+SUMIFS({r.cg("amt")},{r.cg("co_i")},{co},{r.cg("mi")},">=1",{r.cg("mi")},{le})'
                             f'+SUMIFS(tzd_lamt,tzd_wco,{co},tzd_mi,{le})-SUMIFS(ckd_cost,ckd_wco,{co},ckd_mi,{le})'
                             f'-SUMIFS(tzd_xamt,tzd_wco,{co},tzd_mi,{le})+SUMIFS(tzd_xamt,tzd_tco,{co},tzd_mi,{le}),2)')
            f[f'app_{X}'] = f'=ROUND(SUMIF(wld_ap{co}{X},">0"),2)'
            f[f'apn_{X}'] = f'=ROUND(-SUMIF(wld_ap{co}{X},"<0"),2)'
            f[f'op_{X}'] = f'=ROUND(SUMIF(wld_o{co}{X},">0"),2)'
            f[f'on_{X}'] = f'=ROUND(-SUMIF(wld_o{co}{X},"<0"),2)'
            f[f'loan_{X}'] = f'=ROUND({c("o_l")}+SUMIFS({z("cnet")},{z("gco_i")},{co},{z("eff")},{CT["借款"]},{z("mi")},{le}),2)'
            f[f'fnet_{X}'] = (f'=ROUND({c("o_f")}-SUMIFS({z("cnet")},{z("gco_i")},{co},{z("eff")},{CT["店铺费用结算"]},{z("mi")},{le})'
                              f'+SUMIFS({d("c_adpay")},{d("co_i")},{co},{d("mi")},{le})-SUMIFS({dr("camt")},{dr("co_i")},{co},{dr("pj")},4,{dr("mi")},{le})'
                              f'-SUMIFS({x("c_sf")},{x("co_i")},{co},{x("mi")},{le}),2)')
            f[f'inet_{X}'] = (f'=ROUND({c("o_i")}'
                              f'+SUMIFS({z("tq")},{z("aco_i")},{co},{z("pco_i")},{ne},{z("mi")},{le})'
                              f'-SUMIFS({z("tq")},{z("pco_i")},{co},{z("aco_i")},{ne},{z("mi")},{le})'
                              f'-SUMIFS({z("cnet")},{z("aco_i")},{co},{z("gco_i")},{ne},{z("mi")},{le})'
                              f'+SUMIFS({z("cnet")},{z("gco_i")},{co},{z("aco_i")},{ne},{z("mi")},{le})'
                              f'-SUMIFS({d("c_wchg")},{d("aco_i")},{co},{d("co_i")},{ne},{d("mi")},{le})'
                              f'+SUMIFS({d("c_wchg")},{d("co_i")},{co},{d("aco_i")},{ne},{d("mi")},{le})'
                              f'-SUMIFS({dr("cwk")},{dr("aco_i")},{co},{dr("co_i")},{ne},{dr("mi")},{le})'
                              f'+SUMIFS({dr("cwk")},{dr("co_i")},{co},{dr("aco_i")},{ne},{dr("mi")},{le})'
                              f'+SUMIFS(ckd_cost,ckd_wco,{co},ckd_co,{ne},ckd_mi,{le})'
                              f'-SUMIFS(ckd_cost,ckd_co,{co},ckd_wco,{ne},ckd_mi,{le})'
                              f'+SUMIFS(tzd_xamt,tzd_wco,{co},tzd_tco,{ne},tzd_mi,{le})'
                              f'-SUMIFS(tzd_xamt,tzd_tco,{co},tzd_wco,{ne},tzd_mi,{le}),2)')
            f[f'qnet_{X}'] = (f'=ROUND(-SUMIFS({z("cnet")},{z("aco_i")},{co},{z("eff")},0,{z("mi")},{le})'
                              f'-SUMIFS({dr("camt")},{dr("aco_i")},{co},{dr("pj")},0,{dr("mi")},{le}),2)')
            f[f'cap_{X}'] = (f'=ROUND({c("o_k")}+SUMIFS({z("cnet")},{z("gco_i")},{co},{z("eff")},{CT["股东"]},{z("cnet")},">0",{z("mi")},{le}),2)')
            f[f'div_{X}'] = (f'=ROUND(-SUMIFS({z("cnet")},{z("gco_i")},{co},{z("eff")},{CT["股东"]},{z("cnet")},"<0",{z("mi")},{le}),2)')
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
    ws['A1'] = '往来底稿（隐藏）：每个往来单位一行：每个主体的应付、其他往来（年初 s、月末 e）；首页选的主体的应付、采购、付款、未收票、最近对账'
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
                                   f'+SUMIFS({z("cnet")},{z("p_i")},{p},{z("eff")},{CT["付货款"]},{z("gco_i")},{co},{mr(z("mi"))}))')
                f[f'o{co}{X}'] = (f'=IF({has}=0,0,SUMIFS({q("amt")},{q("it")},2,{q("p_i")},{p},{q("co_i")},{co},{q("ok")},1)'
                                  f'-SUMIFS({z("cnet")},{z("p_i")},{p},{z("eff")},{CT["往来"]},{z("gco_i")},{co},{mr(z("mi"))}))')
        ap_at = lambda cut: (f'IF({has}=0,0,SUMIFS({q("amt")},{q("it")},1,{q("p_i")},{p},{q("co_i")},主体准则,{q("ok")},1)'
                             f'+SUMIFS({g_("amt")},{g_("sup_i")},{p},{g_("co_i")},主体准则,{mrange(g_("mi"), "1", cut)})'
                             f'+SUMIFS({z("cnet")},{z("p_i")},{p},{z("eff")},{CT["付货款"]},{z("gco_i")},主体准则,{mrange(z("mi"), "1", cut)}))')
        pur = lambda a, b: f'IF({has}=0,0,SUMIFS({g_("amt")},{g_("sup_i")},{p},{g_("co_i")},主体准则,{mrange(g_("mi"), a, b)}))'
        pay = lambda a, b: (f'IF({has}=0,0,-SUMIFS({z("cnet")},{z("p_i")},{p},{z("eff")},{CT["付货款"]},{z("gco_i")},主体准则,'
                            f'{mrange(z("mi"), a, b)}))')
        dsel = f'{dz("p_i")},{p},{dz("kind")},3,{dz("ok")},1,{dz("co_i")},选主体,{dz("date_u")},"<="&月末'
        f.update({
            'apb': '=' + ap_at('月初序'), 'ape': '=' + ap_at('末序'), 'aps': '=' + ap_at('初序'),
            'purm': '=' + pur('本月序', '本月序'), 'paym': '=' + pay('本月序', '本月序'),
            'pury': '=' + pur('年起序', '末序'), 'payy': '=' + pay('年起序', '末序'),
            'npur': f'=IF({has}=0,0,SUMIFS({g_("amt")},{g_("sup_i")},{p},{g_("need_u")},1,{g_("co_i")},主体准则,{mrange(g_("mi"), "1", "末序")}))',
            'ivd': (f'=IF({c("ok")}=0,0,SUMIFS({fp("tot")},{fp("p_i")},{p},{fp("d_i")},2,{fp("co_i")},主体准则,{mrange(fp("mi"), "1", "末序")}))'),
            'ninv': f'=ROUND({c("npur")}-{c("ivd")},2)',
            'ld': f'=IF({c("ok")}=0,0,_xlfn.MAXIFS({dz("date_u")},{dsel}))',
        })
        same = f'{dz("p_i")},{p},{dz("kind")},3,{dz("ok")},1,{dz("co_i")},选主体,{dz("date_u")},{c("ld")}'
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
ZH_SPEC = [('a', '序'), ('name', '账户'), ('co', '主体'), ('type', '类型'), ('cur', '币种序'), ('curn', '币种'), ('ok', '有效'),
           ('bs', '年初余额'), ('bb', '月初余额'), ('be', '月末余额'), ('vs', '年初(人民币)'), ('vb', '月初(人民币)'), ('ve', '月末(人民币)'),
           ('ps', '年初(资产)'), ('ns', '年初(个人垫付)'), ('pe', '月末(资产)'), ('ne', '月末(个人垫付)'), ('re', '月末汇率'),
           ('inc', '本月收入'), ('out', '本月支出'), ('tin', '本月转入'), ('tout', '本月转出'), ('bill', '本月平台账单'),
           ('ld', '最近对账日'), ('lthe', '对账单余额'), ('ldiff', '差额'), ('act', '列'), ('kk', '累计')]
ZHc = cols_of(ZH_SPEC)


def build_zhd(ws, r):
    ws['A1'] = '账户底稿（隐藏）：每个资金账户一行：年初、月初、月末余额（原币，和按月末汇率的人民币），本月收支、转入转出、平台账单和账单导入，最近一次对账登记'
    for k, h in ZH_SPEC:
        head(ws, 5, ZHc[k], h, helper=True)
    z, d, dr, dz = r.zj, r.zd, r.dr, r.dz
    for a in range(1, N_ACC + 1):
        rr = D0 + a - 1
        c = lambda k: f'{ZHc[k]}{rr}'
        m_ = f'{z("mi")},本月序'
        dsel = f'{dz("acc_i")},{a},{dz("kind")},1,{dz("ok")},1,{dz("date_u")},"<="&月末'
        f = {
            'a': a,
            'name': f'=INDEX({r.acc("name")},{a})&""',
            'co': f'=N(INDEX({r.acc("co_i")},{a}))',
            'type': f'=N(INDEX({r.acc("type_i")},{a}))',
            'cur': f'=N(INDEX({r.acc("cur_i")},{a}))',
            'curn': f'=IF({c("cur")}=0,"",INDEX({r.cur("code")},{c("cur")})&"")',
            'ok': f'=IF(AND({c("name")}<>"",{c("co")}>0),1,0)',
            'bs': f'=IF({c("ok")}=0,0,INDEX(hdd_bS,{a}))', 'bb': f'=IF({c("ok")}=0,0,INDEX(hdd_bB,{a}))',
            'be': f'=IF({c("ok")}=0,0,INDEX(hdd_bE,{a}))',
            'vs': f'=IF({c("ok")}=0,0,INDEX(hdd_vS,{a}))', 'vb': f'=IF({c("ok")}=0,0,INDEX(hdd_vB,{a}))',
            've': f'=IF({c("ok")}=0,0,INDEX(hdd_vE,{a}))',
            'ps': f'=IF({c("type")}=2,MAX(0,{c("vs")}),{c("vs")})', 'ns': f'=IF({c("type")}=2,MAX(0,-{c("vs")}),0)',
            'pe': f'=IF({c("type")}=2,MAX(0,{c("ve")}),{c("ve")})', 'ne': f'=IF({c("type")}=2,MAX(0,-{c("ve")}),0)',
            're': f'=IF({c("ok")}=0,0,INDEX(hdd_rE,{a}))',
            'inc': f'=SUMIFS({z("net")},{z("acc_i")},{a},{z("eff")},"<>{CT["内部转账"]}",{z("net")},">0",{m_})',
            'out': f'=-SUMIFS({z("net")},{z("acc_i")},{a},{z("eff")},"<>{CT["内部转账"]}",{z("net")},"<0",{m_})',
            'tin': f'=SUMIFS({z("ti")},{z("ta")},{a},{m_})',
            'tout': f'=SUMIFS({z("fo")},{z("fa")},{a},{m_})',
            'bill': f'=SUMIFS({d("wv")},{d("acc_i")},{a},{d("mi")},本月序)+SUMIFS({dr("wchg")},{dr("acc_i")},{a},{dr("mi")},本月序)',
            'ld': f'=IF({c("ok")}=0,0,_xlfn.MAXIFS({dz("date_u")},{dsel}))',
        }
        same = f'{dz("acc_i")},{a},{dz("kind")},1,{dz("ok")},1,{dz("date_u")},{c("ld")}'
        f['lthe'] = f'=IF({c("ld")}=0,"",SUMIFS({dz("theirs")},{same})/COUNTIFS({same}))'
        f['ldiff'] = f'=IF({c("ld")}=0,"",SUMIFS({dz("diff")},{same})/COUNTIFS({same}))'
        f['act'] = f'=IF(AND({c("ok")}=1,OR(选主体=0,{c("co")}=选主体)),1,0)'
        f['kk'] = f'={"0" if a == 1 else ZHc["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, ZHc[k], v, INT if k in ('a', 'co', 'type', 'cur', 'ok', 'act', 'kk') else None if k in ('name', 'curn') else
                   DATE if k == 'ld' else FXF if k == 're' else MONEY)
    last = D0 + N_ACC - 1
    for k, _ in ZH_SPEC:
        nm(f'zhd_{k}', loc(ws.title, ZHc[k], D0, last))
    widths(ws, {ZHc['name']: 16})


# ===================================================================================== 对账底稿
N_DA = N_XS + N_ZD + N_DR + N_ZJ
N_DB = N_CG + N_ZJ
DZDc = dict(ka='A', kb='C', kf='E', kr='F', kx='H', kxr='I')
SRC_A = (0, 10000, 20000, 40000)             # 排序键＝日期×100000＋来源＋行号：销售汇总、平台账单、账单导入、资金台帐
SRC_B = (0, 50000)


def build_dzd(ws, r):
    ws['A1'] = ('对账底稿（隐藏）：A 列＝店铺对账单要列的行，C 列＝供应商对账单要列的行（排序键＝日期×100000＋来源＋行号），'
                'E、F 列＝本月对账登记有差额的，H、I 列＝本月有实现汇兑的资金台帐行')
    for k, h in (('ka', '店铺单·键'), ('kb', '供应商单·键'), ('kf', '本月有差额'), ('kr', '累计'), ('kx', '本月实现汇兑'), ('kxr', '累计')):
        head(ws, 5, DZDc[k], h, helper=True)
    x, d, dr, z, g_, dz = r.xs, r.zd, r.dr, r.zj, r.cg, r.dz
    rr = D0
    inrange = lambda dd, a, b: f'{dd}>={a},{dd}<={b}'
    for src, n_, fn in ((0, N_XS, x), (1, N_ZD, d), (2, N_DR, dr), (3, N_ZJ, z)):
        for i in range(1, n_ + 1):
            e = lambda k: f'INDEX({fn(k)},{i})'
            if src == 0:
                du = e('date_u')
                cond = f'AND({e("s_i")}=单店,N({e("mi")})>0,{inrange(du, "单起", "单止")},OR(N({e("net")})<>0,N({e("fee")})<>0))'
            elif src == 1:
                du = e('date_u')
                cond = f'AND({e("s_i")}=单店,N({e("mi")})>0,{inrange(du, "单起", "单止")},N({e("snet")})<>0)'
            elif src == 2:
                du = f'N({e("date")})'
                cond = f'AND({e("st")}=单店,N({e("mi")})>0,{inrange(du, "单起", "单止")},N({e("sn")})<>0)'
            else:
                du = e('date_u')
                cond = f'AND({e("s_i")}=单店,{e("eff")}={CT["店铺回款"]},{inrange(du, "单起", "单止")})'
            helper(ws, rr, DZDc['ka'], f'=IF(单店=0,"",IF({cond},{du}*100000+{SRC_A[src] + i},""))', '0')
            rr += 1
    nm('dzd_ka', loc(ws.title, DZDc['ka'], D0, D0 + N_DA - 1))
    rr = D0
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
    nm('dzd_kb', loc(ws.title, DZDc['kb'], D0, D0 + N_DB - 1))
    for i in range(1, N_DZ + 1):
        rr = D0 + i - 1
        helper(ws, rr, DZDc['kf'], f'=IF(AND(本月序>0,N(INDEX({dz("mi")},{i}))=本月序,N(INDEX({dz("bad")},{i}))=1),1,0)', INT)
        helper(ws, rr, DZDc['kr'], f'={"0" if i == 1 else DZDc["kr"] + str(rr - 1)}+{DZDc["kf"]}{rr}', INT)
    nm('dzd_kr', loc(ws.title, DZDc['kr'], D0, D0 + N_DZ - 1))
    for i in range(1, N_ZJ + 1):
        rr = D0 + i - 1
        e = lambda k: f'INDEX({z(k)},{i})'
        helper(ws, rr, DZDc['kx'], f'=IF(AND(本月序>0,N({e("mi")})=本月序,ABS(N({e("fx")}))>0.0001,OR(选主体=0,N({e("fxco")})=选主体)),1,0)', INT)
        helper(ws, rr, DZDc['kxr'], f'={"0" if i == 1 else DZDc["kxr"] + str(rr - 1)}+{DZDc["kx"]}{rr}', INT)
    nm('dzd_kxr', loc(ws.title, DZDc['kxr'], D0, D0 + N_ZJ - 1))
