"""A112 report book, hidden 底稿 part 2: 月度底稿 (每个月一行：利润表每一项、商贸库存), 车辆底稿 (每台车：本段的趟数、收入、费用、
利润，月末和年初在不在账、累计折旧), 往来底稿 (每个往来单位：月末、年初的余额 h，本段每一类的发生额，其他往来 o), 人员底稿 (备用金 b、
应付工资 w), 账户底稿, 提醒底稿 (证照到期清单), 对账底稿 (往来对账单的行), 台账底稿 (车辆台账的行), 货物底稿 (商贸汇总的货物)."""
from rbase112 import *
from ledger112 import M, colof

T = CT
D0 = 6          # first data row of the 底稿 sheets (header on row 5)


def rngm(prefix, k):
    return M[(prefix, k)]


def S(prefix, k):
    return f'{prefix}{k}'           # the defined name of a mirror column


# ===================================================================== 月度底稿
# (key, label): every month m one row; formulas are written in build_md
MD_ITEMS = [
    ('m', '月序'), ('ok', '要算'),
    ('n_trip', '趟数'), ('n_wt', '净重'), ('n_vol', '方数'),
    ('t_rx', '运费收入（对外）'), ('t_ri', '内部运费收入（商贸自运）'), ('t_disc', '收入折让（运输）'), ('t_oi', '其他收入（运输）'),
    ('t_xk', '外部车扣款收入'), ('t_ext', '外部车运费'), ('g1', '加气'), ('g2', '维修保养'), ('g3', '路桥过磅信息费'), ('g4', '保险审验'),
    ('g5', '其他车辆费用'), ('t_comm', '司机提成'), ('t_gz', '工资表（运输）'), ('t_dep', '车辆折旧'), ('t_ftax', '运费税金'),
    ('t_fee', '其他费用（运输）'), ('t_cd', '成本折让（运输）'), ('t_disp', '车辆处置收益'),
    ('s_rv', '商贸销售（销售表）'), ('s_mat', '料款（拉运登记）'), ('s_disc', '收入折让（商贸）'), ('s_oi', '其他收入（商贸）'),
    ('s_buy', '商贸进货（含运费）'), ('s_stock', '月末库存'), ('s_cogs', '商贸进货成本'), ('s_tax', '商贸税金'), ('s_gz', '工资表（商贸）'),
    ('s_fee', '其他费用（商贸）'), ('s_cd', '成本折让（商贸）'),
    ('p_oi', '其他收入（公共）'), ('p_fee', '公共费用'), ('p_gz', '工资表（公共）'), ('p_bad', '坏账核销'),
    ('t_inc', '运输收入'), ('t_cost', '运输成本费用'), ('t_pro', '运输利润'),
    ('s_inc', '商贸收入'), ('s_cost', '商贸成本费用'), ('s_pro', '商贸利润'),
    ('p_inc', '公共收入'), ('p_cost', '公共费用合计'), ('p_pro', '公共利润'),
    ('c_inc', '公司收入'), ('c_cost', '公司成本费用'), ('c_pro', '公司利润'),
    ('x_t', '运输对外收入（分摊用）'), ('x_s', '商贸对外收入（分摊用）'), ('a_t', '公共分到运输'), ('a_s', '公共分到商贸')]
MDc = cols_of(MD_ITEMS)


def md_name(k):
    return f'md_{k}'


def md_sum(k, a, b):
    """sum of a 月度底稿 column over months a..b"""
    return f'SUMIFS(md_{k},md_m,">="&{a},md_m,"<="&{b})'


def md_at(k, m):
    return f'IF(AND({m}>=1,{m}<={N_MON}),INDEX(md_{k},{m}),0)'


def build_md(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = f'月度底稿（隐藏）：开账起 {N_MON} 个月，每个月一行：利润表每一项（运输、商贸、公共），商贸库存'
    for k, h in MD_ITEMS:
        head(ws, 5, MDc[k], h, helper=True)
    for i in range(1, N_MON + 1):
        rr = D0 + i - 1
        c = lambda k: f'{MDc[k]}{rr}'
        m = c('m')
        ly = lambda k, extra='': f'SUMIFS(ly_{k},ly_mi,{m}{extra})'
        fy_g = lambda g: (f'SUMIFS(fy_mamt,fy_s,"<="&{m},fy_e,">"&{m},fy_costf,1,fy_grp,{g})+SUMIFS(fy_last,fy_e,{m},fy_costf,1,fy_grp,{g})')
        zj_g = lambda g: f'SUMIFS(zj_vc,zj_mi,{m},zj_grp,{g})'
        zj_e = lambda eff, b, sign='-': f'{sign}SUMIFS(zj_net,zj_mi,{m},zj_eff,{eff},zj_bk_u,{b})'
        tzs = lambda typ, b: f'SUMIFS(tz_amt,tz_mi,{m},tz_typ,{typ},tz_bk_u,{b})'
        gz = lambda b: f'SUMIFS(gz_total,gz_mi,{m},gz_bk,{b})'
        f = {
            'm': i,
            'ok': f'=IF({i}<=报最后月序,1,0)',
            'n_trip': f'=COUNTIFS(ly_mi,{m})',
            'n_wt': '=' + ly('net'),
            'n_vol': '=' + ly('vol'),
            't_rx': '=' + ly('fnet', ',ly_isin,0'),
            't_ri': '=' + ly('fnet', ',ly_isin,1'),
            't_disc': '=' + tzs(1, B_YS),
            't_oi': '=' + zj_e(T['其他收入'], B_YS, ''),
            't_xk': f'=SUMIFS(tz_amt,tz_mi,{m},tz_typ,5)',
            't_ext': '=' + ly('eu'),
            't_comm': '=' + ly('cu'),
            't_gz': '=' + gz(B_YS),
            't_dep': (f'=IF({i}>报最后月序,0,SUMIFS(cl_mdep,cl_s1,"<="&{m},cl_end,">="&{m},cl_ok,1)+SUMIFS(cl_adj,cl_adjm,{m},cl_ok,1))'),
            't_ftax': '=' + ly('ftax'),
            't_fee': '=' + zj_e(T['费用'], B_YS),
            't_cd': '=' + tzs(2, B_YS),
            't_disp': f'=SUMIFS(cl_gain,cl_di,{m},cl_ok,1)',
            's_rv': f'=SUMIFS(xs_rv,xs_mi,{m})',
            's_mat': '=' + ly('mu'),
            's_disc': '=' + tzs(1, B_SM),
            's_oi': '=' + zj_e(T['其他收入'], B_SM, ''),
            's_buy': f'=SUMIFS(cg_cost,cg_mi,{m})',
            's_stock': (f'=IF(COUNTIFS(kc_mi,{m})>0,SUMIFS(kc_amt,kc_mi,{m}),{"报开账库存" if i == 1 else MDc["s_stock"] + str(rr - 1)})'),
            's_cogs': f'={c("s_buy")}+{"报开账库存" if i == 1 else MDc["s_stock"] + str(rr - 1)}-{c("s_stock")}',
            's_tax': f'=SUMIFS(xs_tax,xs_mi,{m})+' + ly('mtax'),
            's_gz': '=' + gz(B_SM),
            's_fee': '=' + zj_e(T['费用'], B_SM),
            's_cd': '=' + tzs(2, B_SM),
            'p_oi': '=' + zj_e(T['其他收入'], B_GG, ''),
            'p_fee': '=' + zj_e(T['费用'], B_GG),
            'p_gz': '=' + gz(B_GG),
            'p_bad': f'=SUMIFS(tz_amt,tz_mi,{m},tz_typ,3)',
        }
        for g in range(1, N_VG + 1):
            f[f'g{g}'] = f'={fy_g(g)}+{zj_g(g)}'
        f['t_inc'] = f'={c("t_rx")}+{c("t_ri")}-{c("t_disc")}+{c("t_oi")}+{c("t_xk")}'
        f['t_cost'] = ('=' + '+'.join(c(k) for k in ['t_ext', 'g1', 'g2', 'g3', 'g4', 'g5', 't_comm', 't_gz', 't_dep', 't_ftax', 't_fee'])
                       + f'-{c("t_cd")}-{c("t_disp")}')
        f['t_pro'] = f'={c("t_inc")}-{c("t_cost")}'
        f['s_inc'] = f'={c("s_rv")}+{c("s_mat")}-{c("s_disc")}+{c("s_oi")}'
        f['s_cost'] = f'={c("s_cogs")}+{c("t_ri")}+{c("s_tax")}+{c("s_gz")}+{c("s_fee")}-{c("s_cd")}'
        f['s_pro'] = f'={c("s_inc")}-{c("s_cost")}'
        f['p_inc'] = f'={c("p_oi")}'
        f['p_cost'] = f'={c("p_fee")}+{c("p_gz")}+{c("p_bad")}'
        f['p_pro'] = f'={c("p_inc")}-{c("p_cost")}'
        f['c_inc'] = f'={c("t_inc")}+{c("s_inc")}+{c("p_inc")}-{c("t_ri")}'
        f['c_cost'] = f'={c("t_cost")}+{c("s_cost")}+{c("p_cost")}-{c("t_ri")}'
        f['c_pro'] = f'={c("c_inc")}-{c("c_cost")}'
        f['x_t'] = f'=MAX(0,{c("t_rx")})'
        f['x_s'] = f'=MAX(0,{c("s_rv")}+{c("s_mat")})'
        tot = f'({c("x_t")}+{c("x_s")})'
        f['a_t'] = f'=IF(OR(报分摊<>2,{tot}=0),0,ROUND({c("p_pro")}*{c("x_t")}/{tot},2))'
        f['a_s'] = f'=IF(OR(报分摊<>2,{tot}=0),0,{c("p_pro")}-{c("a_t")})'
        for k, v in f.items():
            helper(ws, rr, MDc[k], v, INT if k in ('m', 'ok', 'n_trip') else MONEY)
    for k, _ in MD_ITEMS:
        nm(md_name(k), loc(ws.title, MDc[k], D0, D0 + N_MON - 1))


# ===================================================================== 车辆底稿（每台车一行；本段＝首页选的范围）
CV_ITEMS = [('j', '行'), ('ok', '有效'), ('main', '主车'), ('own', '类别'), ('no', '车号'), ('drv', '驾驶员'),
            ('n', '趟数'), ('wt', '净重'), ('vol', '方数'), ('rev', '运费收入'), ('ext', '外部车运费'), ('g1', '加气'), ('g2', '维修保养'),
            ('g3', '路桥过磅信息费'), ('g4', '保险审验'), ('g5', '其他'), ('wage', '工资'), ('dep', '折旧'), ('adj', '折让扣款'), ('pro', '利润'),
            ('act', '本段有数'), ('lo', '列自有'), ('le', '列外部'), ('co', '自有累计'), ('ce', '外部累计'),
            ('inb_y', '年初在账'), ('inb_e', '月末在账'), ('cost', '原值'), ('acc_y', '年初累计折旧'), ('acc_e', '月末累计折旧'),
            ('nbv_y', '年初净值'), ('nbv_e', '月末净值'), ('isnew_e', '月末前买的'), ('isnew_y', '年初前买的'), ('disp_e', '月末前处置价款'),
            ('disp_y', '年初前处置价款'), ('dc_a', '段前累计'), ('dc_b', '段止累计'), ('cm', '主车累计'), ('lst', '主车清单')]
CVc = cols_of(CV_ITEMS)


def build_cld(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = '车辆底稿（隐藏）：每台车一行：本段（首页选的范围）的趟数、收入、费用、利润；年初、月末在不在账、累计折旧、净值'
    for k, h in CV_ITEMS:
        head(ws, 5, CVc[k], h, helper=True)
    for j in range(1, N_CL + 1):
        rr = D0 + j - 1
        c = lambda k: f'{CVc[k]}{rr}'
        at = lambda k: f'INDEX(cl_{k},{j})'
        ok = c('ok')
        bt = lambda rng: between(rng, '段起', '段止')
        lyv = lambda k: f'SUMIFS(ly_{k},ly_v,{j},{bt("ly_mi")})'
        dcum = lambda t: (f'IF(OR({at("fa")}=0,{t}<{at("s1")}),0,{at("mdep")}*(MIN({at("end")},{t})-{at("s1")}+1)'
                          f'+IF(AND({at("adjm")}>0,{at("adjm")}<={t}),{at("adj")},0))')
        f = {
            'j': j,
            'ok': f'=N({at("ok")})',
            'main': f'=IF(AND({ok}=1,{at("kind_i")}=1),1,0)',
            'own': f'=N({at("own_i")})',
            'no': f'=IF({ok}=0,"",{at("no")}&"")',
            'drv': f'=IF({ok}=0,"",{at("drv")}&"")',
            'n': f'=IF({c("main")}=0,0,COUNTIFS(ly_v,{j},{bt("ly_mi")}))',
            'wt': f'=IF({c("main")}=0,0,{lyv("net")})',
            'vol': f'=IF({c("main")}=0,0,{lyv("vol")})',
            'rev': f'=IF({c("main")}=0,0,{lyv("fnet")})',
            'ext': f'=IF({c("main")}=0,0,{lyv("eu")})',
            'wage': f'=IF({c("main")}=0,0,{lyv("cu")}+SUMIFS(gz_total,gz_v,{j},gz_bk,{B_YS},{bt("gz_mi")}))',
            'dc_a': '=' + dcum('MIN(段起-1,报最后月序)'),
            'dc_b': '=' + dcum('MIN(段止,报最后月序)'),
            'dep': f'=IF({c("main")}=0,0,MAX(0,{c("dc_b")}-{c("dc_a")}))',
            'adj': (f'=IF({c("main")}=0,0,SUMIFS(tz_amt,tz_v,{j},tz_typ,5,{bt("tz_mi")})-SUMIFS(tz_amt,tz_v,{j},tz_typ,1,tz_bk_u,{B_YS},'
                    f'{bt("tz_mi")})+SUMIFS(tz_amt,tz_v,{j},tz_typ,2,tz_bk_u,{B_YS},{bt("tz_mi")}))'),
        }
        for g in range(1, N_VG + 1):
            f[f'g{g}'] = f'=IF({c("main")}=0,0,SUMIFS(fy_amr,fy_v,{j},fy_grp,{g})+SUMIFS(zj_vc,zj_v,{j},zj_grp,{g},{bt("zj_mi")}))'
        costs = '+'.join(c(k) for k in ['ext', 'g1', 'g2', 'g3', 'g4', 'g5', 'wage', 'dep'])
        f['pro'] = f'={c("rev")}-({costs})+{c("adj")}'
        f['act'] = (f'=IF(AND({c("main")}=1,OR({c("n")}<>0,ABS({c("rev")})>0.005,ABS({costs})>0.005,ABS({c("adj")})>0.005)),1,0)')
        f['lo'] = f'=IF(AND({c("main")}=1,{c("own")}=1),1,0)'
        f['le'] = f'=IF(AND({c("main")}=1,{c("own")}=2,{c("act")}=1),1,0)'
        f['co'] = f'={c("lo")}' if j == 1 else f'={CVc["co"]}{rr - 1}+{c("lo")}'
        f['ce'] = f'={c("le")}' if j == 1 else f'={CVc["ce"]}{rr - 1}+{c("le")}'
        inb = lambda t: f'IF(AND({ok}=1,{at("fa")}=1,OR({at("acq")}<1,{at("acq")}<={t}),{at("di")}>{t}),1,0)'
        f['inb_y'] = '=' + inb('年初序')
        f['inb_e'] = '=' + inb('末序')
        f['cost'] = f'=IF({ok}=1,N({at("cost")}),0)'
        f['acc_y'] = f'=IF({c("inb_y")}=0,0,{at("base")}+{dcum("MIN(年初序,报最后月序)")})'
        f['acc_e'] = f'=IF({c("inb_e")}=0,0,{at("base")}+{dcum("MIN(末序,报最后月序)")})'
        f['nbv_y'] = f'=IF({c("inb_y")}=0,0,{c("cost")}-{c("acc_y")})'
        f['nbv_e'] = f'=IF({c("inb_e")}=0,0,{c("cost")}-{c("acc_e")})'
        f['isnew_e'] = f'=IF(AND({at("isnew")}=1,{at("acq")}<=末序),{c("cost")},0)'
        f['isnew_y'] = f'=IF(AND({at("isnew")}=1,{at("acq")}<=年初序),{c("cost")},0)'
        f['disp_e'] = f'=IF(AND({ok}=1,{at("di")}<=末序),N({at("damt")}),0)'
        f['disp_y'] = f'=IF(AND({ok}=1,{at("di")}<=年初序),N({at("damt")}),0)'
        f['cm'] = f'={c("main")}' if j == 1 else f'={CVc["cm"]}{rr - 1}+{c("main")}'
        f['lst'] = f'=IFERROR(INDEX(cl_no,MATCH({j},${CVc["cm"]}${D0}:${CVc["cm"]}${D0 + N_CL - 1},0))&"","")'
        for k, v in f.items():
            helper(ws, rr, CVc[k], v, GEN if k in ('no', 'drv', 'lst') else INT if k in ('j', 'ok', 'main', 'own', 'n', 'act', 'lo', 'le', 'co',
                                                                                          'ce', 'inb_y', 'inb_e', 'cm') else MONEY)
    for k, _ in CV_ITEMS:
        nm(f'cv_{k}', loc(ws.title, CVc[k], D0, D0 + N_CL - 1))
    helper(ws, 2, CVc['lst'], f'=MAX(1,MAX(cv_cm))', INT)
    nm('L_报车辆', f"OFFSET('{ws.title}'!${CVc['lst']}${D0},0,0,'{ws.title}'!${CVc['lst']}$2,1)")


# ===================================================================== 往来底稿（每个往来单位一行）
H_SRC = [('ly_hc', 'ly_p', 'ly_mi'), ('ly_he', 'ly_q', 'ly_mi'), ('fy_hp', 'fy_p', 'fy_mi'), ('fy_hd', 'fy_q', 'fy_mi'),
         ('cg_hs', 'cg_p', 'cg_mi'), ('cg_hf', 'cg_fp_u', 'cg_mi'), ('xs_rv', 'xs_p', 'xs_mi'), ('zj_hs', 'zj_su', 'zj_mi'),
         ('tz_dh', 'tz_p', 'tz_mi'), ('tz_dq', 'tz_q', 'tz_mi')]
WL_ITEMS = [('j', '行'), ('ok', '有效'), ('type', '类型码'), ('name', '名称'), ('contact', '联系人'), ('h0', '期初（开账）'),
            ('he', '月末余额'), ('hy', '年初余额'), ('oe', '月末其他往来'), ('oy', '年初其他往来'),
            ('p_fee', '本段运费'), ('p_mat', '本段料款'), ('p_xs', '本段销售'), ('p_rec', '本段收款'), ('p_pay', '本段付款'),
            ('p_ext', '本段外部车运费'), ('p_fy', '本段挂账费用'), ('p_ded', '本段扣款'), ('p_dg1', '扣加气'), ('p_dg2', '扣维修'),
            ('p_dgo', '扣其他'), ('p_xk', '外部车扣款'), ('p_buy', '本段进货'), ('p_adj', '本段调整'), ('p_disc', '本段折让'),
            ('p_net', '本段合计'), ('hb', '段初余额'), ('n_trip', '本段趟数'), ('n_wt', '本段净重'), ('n_vol', '本段方数'),
            ('n_veh', '外部车数'), ('inv_o', '累计开票'), ('inv_i', '累计收票'), ('bill_o', '累计应开票'), ('bill_i', '累计应收票'),
            ('lastr', '最近收款日'), ('lastp', '最近付款日'), ('k_tax', '本段税金'), ('k_buy', '本段进货（购买方）'), ('k_in', '本段内部运费'),
            ('k_comm', '本段提成'), ('k_ext', '本段外部车运费（它的车次）'),
            ('s_tax', '本段商贸税金'), ('lr', '列应收'), ('lp', '列应付'), ('lx', '列外部车'), ('lk', '列客户'), ('ls', '列商贸'),
            ('cr', '应收累计'), ('cp', '应付累计'), ('cx', '外部车累计'), ('ck', '客户累计'), ('cs2', '商贸累计')]
WLc = cols_of(WL_ITEMS)


def build_wld(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = '往来底稿（隐藏）：每个往来单位一行：余额 h（正＝对方欠我们），本段（首页选的范围）每一类的发生额，其他往来 o，开票'
    for k, h in WL_ITEMS:
        head(ws, 5, WLc[k], h, helper=True)
    for j in range(1, N_DW + 1):
        rr = D0 + j - 1
        c = lambda k: f'{WLc[k]}{rr}'
        at = lambda k: f'INDEX(dw_{k},{j})'
        ok = c('ok')
        hsum = lambda crit: '+'.join(f'SUMIFS({d},{u},{j}{crit(mcol)})' for d, u, mcol in H_SRC)
        upto_ = lambda t: (lambda mcol: f',{upto(mcol, t)}')
        bt = lambda mcol: f',{between(mcol, "段起", "段止")}'
        btw = lambda d, u, mcol, extra='': f'SUMIFS({d},{u},{j},{between(mcol, "段起", "段止")}{extra})'
        g = lambda i: f'IF({ok}=0,0,{i})'
        f = {
            'j': j,
            'ok': f'=N({at("ok")})',
            'type': f'=N({at("type_i")})',
            'name': f'=IF({ok}=0,"",{at("name")}&"")',
            'contact': f'=IF({ok}=0,"",{at("contact")}&"")',
            'h0': f'=IF({ok}=0,0,{at("ar0")}-{at("ap0")})',
            'he': f'=IF({ok}=0,0,ROUND({c("h0")}+{hsum(upto_("末序"))},2))',
            'hy': f'=IF({ok}=0,0,ROUND({c("h0")}+{hsum(upto_("年初序"))},2))',
            'oe': f'=IF({ok}=0,0,ROUND({at("o0")}+SUMIFS(zj_od,zj_p,{j},{upto("zj_mi", "末序")}),2))',
            'oy': f'=IF({ok}=0,0,ROUND({at("o0")}+SUMIFS(zj_od,zj_p,{j},{upto("zj_mi", "年初序")}),2))',
            'p_fee': '=' + g(f'SUMIFS(ly_fnet,ly_p,{j},ly_isin,0,ly_ok,1,{between("ly_mi", "段起", "段止")})'),
            'p_mat': '=' + g(btw('ly_mu', 'ly_p', 'ly_mi')),
            'p_xs': '=' + g(btw('xs_rv', 'xs_p', 'xs_mi')),
            'p_rec': '=' + g(f'SUMIFS(zj_net,zj_su,{j},zj_eff,"<3",zj_net,">0",{between("zj_mi", "段起", "段止")})'),
            'p_pay': '=' + g(f'-SUMIFS(zj_net,zj_su,{j},zj_eff,"<3",zj_net,"<0",{between("zj_mi", "段起", "段止")})'),
            'p_ext': '=' + g(btw('ly_eu', 'ly_q', 'ly_mi')),
            'p_fy': '=' + g('-' + btw('fy_hp', 'fy_p', 'fy_mi')),
            'p_dg1': '=' + g(btw('fy_hd', 'fy_q', 'fy_mi', ',fy_grp,1') + f'+SUMIFS(zj_hs,zj_su,{j},zj_eff,{T["车辆费用"]},zj_grp,1,'
                                                                          f'{between("zj_mi", "段起", "段止")})'),
            'p_dg2': '=' + g(btw('fy_hd', 'fy_q', 'fy_mi', ',fy_grp,2') + f'+SUMIFS(zj_hs,zj_su,{j},zj_eff,{T["车辆费用"]},zj_grp,2,'
                                                                          f'{between("zj_mi", "段起", "段止")})'),
            'p_ded': '=' + g(btw('fy_hd', 'fy_q', 'fy_mi') + f'+SUMIFS(zj_hs,zj_su,{j},zj_eff,{T["车辆费用"]},{between("zj_mi", "段起", "段止")})'),
            'p_xk': '=' + g(f'SUMIFS(tz_amt,tz_p,{j},tz_typ,5,{between("tz_mi", "段起", "段止")})'),
            'p_buy': '=' + g(btw('cg_sa', 'cg_p', 'cg_mi') + '+' + btw('cg_fa', 'cg_fp_u', 'cg_mi')),
            'p_disc': '=' + g(f'SUMIFS(tz_amt,tz_p,{j},tz_typ,1,{between("tz_mi", "段起", "段止")})'),
            'p_net': f'=IF({ok}=0,0,ROUND({hsum(bt)},2))',
        }
        f['p_dgo'] = f'={c("p_ded")}-{c("p_dg1")}-{c("p_dg2")}'
        # 调整＝本段合计里，运费、料款、销售、收付款、外部车运费、挂账费用、扣款、进货、折让以外的（成本折让、坏账、抵账、外部车扣款）
        f['p_adj'] = (f'=ROUND({c("p_net")}-({c("p_fee")}+{c("p_mat")}+{c("p_xs")}-{c("p_rec")}+{c("p_pay")}-{c("p_ext")}-{c("p_fy")}'
                      f'+{c("p_ded")}+{c("p_xk")}-{c("p_buy")}-{c("p_disc")}),2)')
        f['hb'] = f'=ROUND({c("he")}-{c("p_net")},2)'
        f['n_trip'] = '=' + g(f'COUNTIFS(ly_p,{j},ly_isin,0,{between("ly_mi", "段起", "段止")})')
        f['n_wt'] = '=' + g(f'SUMIFS(ly_net,ly_p,{j},ly_isin,0,{between("ly_mi", "段起", "段止")})')
        f['n_vol'] = '=' + g(f'SUMIFS(ly_vol,ly_p,{j},ly_isin,0,{between("ly_mi", "段起", "段止")})')
        f['n_veh'] = '=' + g(f'COUNTIFS(cl_q,{j},cl_own_i,2,cl_kind_i,1,cl_ok,1)')
        f['inv_o'] = '=' + g(f'SUMIFS(fp_amt,fp_p,{j},fp_dir_i,1,{upto("fp_mi", "末序")})')
        f['inv_i'] = '=' + g(f'SUMIFS(fp_amt,fp_p,{j},fp_dir_i,2,{upto("fp_mi", "末序")})')
        f['bill_o'] = '=' + g(f'SUMIFS(ly_hc,ly_p,{j},{upto("ly_mi", "末序")})+SUMIFS(xs_rv,xs_p,{j},{upto("xs_mi", "末序")})')
        f['bill_i'] = '=' + g(f'-SUMIFS(fy_hp,fy_p,{j},{upto("fy_mi", "末序")})+SUMIFS(cg_sa,cg_p,{j},{upto("cg_mi", "末序")})+SUMIFS(cg_fa,cg_fp_u,{j},{upto("cg_mi", "末序")})'
                              f'+SUMIFS(ly_eu,ly_q,{j},{upto("ly_mi", "末序")})')
        f['lastr'] = '=' + g(f'_xlfn.MAXIFS(zj_du,zj_su,{j},zj_eff,"<3",zj_net,">0",{upto("zj_mi", "末序")})')
        f['lastp'] = '=' + g(f'_xlfn.MAXIFS(zj_du,zj_su,{j},zj_eff,"<3",zj_net,"<0",{upto("zj_mi", "末序")})')
        f['k_tax'] = '=' + g(btw('ly_ftax', 'ly_p', 'ly_mi') + '+' + btw('ly_mtax', 'ly_p', 'ly_mi') + '+' + btw('xs_tax', 'xs_p', 'xs_mi'))
        f['k_buy'] = '=' + g(btw('cg_cost', 'cg_b', 'cg_mi'))
        f['k_in'] = '=' + g(f'SUMIFS(ly_fnet,ly_p,{j},ly_isin,1,{between("ly_mi", "段起", "段止")})')
        f['k_comm'] = '=' + g(f'SUMIFS(ly_cu,ly_p,{j},ly_isin,0,{between("ly_mi", "段起", "段止")})')
        f['k_ext'] = '=' + g(f'SUMIFS(ly_eu,ly_p,{j},ly_isin,0,{between("ly_mi", "段起", "段止")})')
        act = (f'OR(ABS({c("hb")})>0.005,ABS({c("he")})>0.005,ABS({c("p_net")})>0.005,{c("p_rec")}<>0,{c("p_pay")}<>0,{c("n_trip")}>0,'
               f'{c("p_fee")}<>0,{c("p_ext")}<>0)')
        f['lr'] = f'=IF(AND({ok}=1,{c("type")}=1,{act}),1,0)'
        f['lp'] = f'=IF(AND({ok}=1,{c("type")}<>1,{act}),1,0)'
        f['lx'] = (f'=IF(AND({ok}=1,OR({c("type")}=3,{c("n_veh")}>0),OR({act},{c("n_veh")}>0)),1,0)')
        f['lk'] = (f'=IF(AND({ok}=1,OR({c("n_trip")}>0,{c("p_fee")}<>0,{c("p_mat")}<>0,{c("p_xs")}<>0,{c("p_rec")}<>0,{c("k_in")}<>0,'
                   f'{c("k_buy")}<>0,AND({c("type")}=1,ABS({c("he")})>0.005))),1,0)')
        f['s_tax'] = '=' + g(btw('ly_mtax', 'ly_p', 'ly_mi') + '+' + btw('xs_tax', 'xs_p', 'xs_mi'))
        f['ls'] = (f'=IF(AND({ok}=1,OR({c("p_xs")}<>0,{c("p_mat")}<>0,{c("k_buy")}<>0,{c("k_in")}<>0)),1,0)')
        for x, y in (('cr', 'lr'), ('cp', 'lp'), ('cx', 'lx'), ('ck', 'lk'), ('cs2', 'ls')):
            f[x] = f'={c(y)}' if j == 1 else f'={WLc[x]}{rr - 1}+{c(y)}'
        for k, v in f.items():
            helper(ws, rr, WLc[k], v, GEN if k in ('name', 'contact') else DATE if k in ('lastr', 'lastp') else
                   INT if k in ('j', 'ok', 'type', 'n_trip', 'n_veh', 'lr', 'lp', 'lx', 'lk', 'ls', 'cr', 'cp', 'cx', 'ck', 'cs2') else MONEY)
    for k, _ in WL_ITEMS:
        nm(f'wl_{k}', loc(ws.title, WLc[k], D0, D0 + N_DW - 1))


# ===================================================================== 人员底稿
RY_ITEMS = [('j', '行'), ('ok', '有效'), ('name', '姓名'), ('post', '岗位码'), ('bk', '板块码'), ('veh', '常开车号'),
            ('be', '月末备用金'), ('by', '年初备用金'), ('we', '月末应付工资'), ('wy', '年初应付工资'),
            ('n', '本段趟数'), ('wt', '本段净重'), ('vol', '本段方数'), ('comm', '本段提成'), ('gz', '本段工资表'), ('gross', '本段应发'),
            ('paid', '本段已发'), ('dk', '本段抵工资'), ('give', '本段给的'), ('back', '本段还回'), ('spend', '本段垫付'), ('bb', '段初备用金'),
            ('wb', '段初应付工资'), ('act', '列'), ('cnt', '累计')]
RYDc = cols_of(RY_ITEMS)


def build_ryd(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = '人员底稿（隐藏）：每个人一行：备用金 b（正＝他手上有公司的钱）、应付工资 w，本段（首页选的范围）的提成、工资、发的、给的、垫付的'
    for k, h in RY_ITEMS:
        head(ws, 5, RYDc[k], h, helper=True)
    for j in range(1, N_RY + 1):
        rr = D0 + j - 1
        c = lambda k: f'{RYDc[k]}{rr}'
        at = lambda k: f'INDEX(ry_{k},{j})'
        ok = c('ok')
        g = lambda x: f'IF({ok}=0,0,{x})'
        bt = lambda rng: between(rng, '段起', '段止')
        bsum = lambda t: (f'{at("b0")}+SUMIFS(zj_bd,zj_d,{j},{upto("zj_mi", t)})+SUMIFS(fy_bf,fy_d,{j},{upto("fy_mi", t)})'
                          f'-SUMIFS(tz_amt,tz_d,{j},tz_typ,6,{upto("tz_mi", t)})')
        wsum = lambda t: (f'{at("w0")}+SUMIFS(ly_cu,ly_d,{j},{upto("ly_mi", t)})+SUMIFS(gz_total,gz_d,{j},{upto("gz_mi", t)})'
                          f'+SUMIFS(zj_wd,zj_d,{j},{upto("zj_mi", t)})-SUMIFS(tz_amt,tz_d,{j},tz_typ,6,{upto("tz_mi", t)})')
        f = {
            'j': j, 'ok': f'=N({at("ok")})', 'name': f'=IF({ok}=0,"",{at("name")}&"")', 'post': f'=N({at("post_i")})',
            'bk': f'=N({at("bk_i")})', 'veh': f'=IF({ok}=0,"",{at("veh")}&"")',
            'be': '=' + g(f'ROUND({bsum("末序")},2)'), 'by': '=' + g(f'ROUND({bsum("年初序")},2)'),
            'we': '=' + g(f'ROUND({wsum("末序")},2)'), 'wy': '=' + g(f'ROUND({wsum("年初序")},2)'),
            'n': '=' + g(f'COUNTIFS(ly_d,{j},ly_own,1,{bt("ly_mi")})'),
            'wt': '=' + g(f'SUMIFS(ly_net,ly_d,{j},ly_own,1,{bt("ly_mi")})'),
            'vol': '=' + g(f'SUMIFS(ly_vol,ly_d,{j},ly_own,1,{bt("ly_mi")})'),
            'comm': '=' + g(f'SUMIFS(ly_cu,ly_d,{j},{bt("ly_mi")})'),
            'gz': '=' + g(f'SUMIFS(gz_total,gz_d,{j},{bt("gz_mi")})'),
            'paid': '=' + g(f'-SUMIFS(zj_wd,zj_d,{j},{bt("zj_mi")})'),
            'dk': '=' + g(f'SUMIFS(tz_amt,tz_d,{j},tz_typ,6,{bt("tz_mi")})'),
            'give': '=' + g(f'SUMIFS(zj_bd,zj_d,{j},zj_bd,">0",{bt("zj_mi")})'),
            'back': '=' + g(f'-SUMIFS(zj_bd,zj_d,{j},zj_bd,"<0",{bt("zj_mi")})'),
            'spend': '=' + g(f'-SUMIFS(fy_bf,fy_d,{j},{bt("fy_mi")})'),
        }
        f['gross'] = f'={c("comm")}+{c("gz")}'
        f['bb'] = f'=ROUND({c("be")}-({c("give")}-{c("back")}-{c("spend")}-{c("dk")}),2)'
        f['wb'] = f'=ROUND({c("we")}-({c("gross")}-{c("paid")}-{c("dk")}),2)'
        f['act'] = (f'=IF(AND({ok}=1,OR(INDEX(ry_state,{j})<>"离职",ABS({c("be")})>0.005,ABS({c("we")})>0.005,{c("n")}>0,'
                    f'ABS({c("gross")})>0.005,ABS({c("paid")})>0.005,ABS({c("give")})>0.005)),1,0)')
        f['cnt'] = f'={c("act")}' if j == 1 else f'={RYDc["cnt"]}{rr - 1}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, RYDc[k], v, GEN if k in ('name', 'veh') else INT if k in ('j', 'ok', 'post', 'bk', 'n', 'act', 'cnt') else MONEY)
    for k, _ in RY_ITEMS:
        nm(f'rd_{k}', loc(ws.title, RYDc[k], D0, D0 + N_RY - 1))


# ===================================================================== 账户底稿
ZH_ITEMS = [('j', '行'), ('ok', '有效'), ('name', '账户'), ('type', '类型码'), ('open', '期初'), ('be', '月末余额'), ('by', '年初余额'),
            ('d0', '日记账期初'), ('din', '日记账收入'), ('dout', '日记账支出'), ('d1', '日记账期末')]
ZHc = cols_of(ZH_ITEMS)


def build_zhd(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = '账户底稿（隐藏）：每个账户一行：年初、月末余额；资金日记账选的日期的期初、收入、支出、期末'
    for k, h in ZH_ITEMS:
        head(ws, 5, ZHc[k], h, helper=True)
    for j in range(1, N_ACC + 1):
        rr = D0 + j - 1
        c = lambda k: f'{ZHc[k]}{rr}'
        at = lambda k: f'INDEX(ac_{k},{j})'
        ok = c('ok')
        bal = lambda crit: (f'SUMIFS(zj_net,zj_acc_i,{j}{crit})-SUMIFS(zj_net,zj_peer_i,{j},zj_eff,{T["内部转账"]}{crit})')
        f = {
            'j': j, 'ok': f'=N({at("accok")})', 'name': f'=IF({ok}=0,"",{at("name")}&"")', 'type': f'=N({at("acctype")})',
            'open': f'=IF({ok}=0,0,{at("open")})',
            'be': f'=IF({ok}=0,0,ROUND({c("open")}+{bal(",zj_mi,\"<=\"&末序")},2))',
            'by': f'=IF({ok}=0,0,ROUND({c("open")}+{bal(",zj_mi,\"<=\"&年初序")},2))',
            'd0': f'=IF({ok}=0,0,ROUND({c("open")}+{bal(",zj_du,\"<\"&日_起")},2))',
            'din': (f'=IF({ok}=0,0,SUMIFS(zj_net,zj_acc_i,{j},zj_net,">0",zj_du,">="&日_起,zj_du,"<="&日_止)'
                    f'-SUMIFS(zj_net,zj_peer_i,{j},zj_eff,{T["内部转账"]},zj_net,"<0",zj_du,">="&日_起,zj_du,"<="&日_止))'),
            'dout': (f'=IF({ok}=0,0,-SUMIFS(zj_net,zj_acc_i,{j},zj_net,"<0",zj_du,">="&日_起,zj_du,"<="&日_止)'
                     f'+SUMIFS(zj_net,zj_peer_i,{j},zj_eff,{T["内部转账"]},zj_net,">0",zj_du,">="&日_起,zj_du,"<="&日_止))'),
        }
        f['d1'] = f'=ROUND({c("d0")}+{c("din")}-{c("dout")},2)'
        for k, v in f.items():
            helper(ws, rr, ZHc[k], v, GEN if k == 'name' else INT if k in ('j', 'ok', 'type') else MONEY)
    for k, _ in ZH_ITEMS:
        nm(f'zh_{k}', loc(ws.title, ZHc[k], D0, D0 + N_ACC - 1))


# ===================================================================== 提醒底稿（证照）
TX_N = N_CL * len(DUE_ITEMS) + N_RY * 2


def build_txd(ws):
    ws.sheet_state = 'hidden'
    ws['A1'] = '提醒底稿（隐藏）：每台车 6 样（行驶证、营运证、加气本、交强险、商业险、意外险）、每个人 2 样（驾驶证、从业资格证）：到期日、还有几天'
    for col_, h in zip('ABCDEFGH', ['种类', '行', '项目', '到期日', '名称', '还有几天', '要提醒', '排序键']):
        head(ws, 5, col_, h, helper=True)
    rr = D0
    for j in range(1, N_CL + 1):
        for i_, (k, lab) in enumerate(DUE_ITEMS, 1):
            ws.cell(rr, 1, 1)
            ws.cell(rr, 2, j)
            ws.cell(rr, 3, lab)
            ws.cell(rr, 4, f'=IF(INDEX(cl_ok,{j})=1,INDEX(cl_e{i_},{j}),0)').number_format = DATE
            ws.cell(rr, 5, f'=IF(D{rr}=0,"",INDEX(cl_no,{j})&"")')
            rr += 1
    for j in range(1, N_RY + 1):
        for i_, lab in enumerate(['驾驶证', '从业资格证'], 1):
            ws.cell(rr, 1, 2)
            ws.cell(rr, 2, j)
            ws.cell(rr, 3, lab)
            ws.cell(rr, 4, f'=IF(AND(INDEX(ry_ok,{j})=1,INDEX(ry_state,{j})<>"离职"),INDEX(ry_e{i_},{j}),0)').number_format = DATE
            ws.cell(rr, 5, f'=IF(D{rr}=0,"",INDEX(ry_name,{j})&"")')
            rr += 1
    for x in range(D0, D0 + TX_N):
        ws.cell(x, 6, f'=IF(D{x}=0,"",D{x}-报提醒日)')
        ws.cell(x, 7, f'=IF(D{x}=0,0,IF(D{x}-报提醒日<=报提醒天数,1,0))')
        ws.cell(x, 8, f'=IF(G{x}=1,D{x}*10000+{x - D0 + 1},0)').number_format = '0'
    for col_, k in zip('ABCDEFGH', ['kind', 'j', 'item', 'due', 'name', 'days', 'flag', 'key']):
        nm(f'tx_{k}', loc(ws.title, col_, D0, D0 + TX_N - 1))


# ===================================================================== 对账底稿、台账底稿：一行接一行找下一个键（几个来源取最小的）
DZ_SRC = [('ly_cs', 'ly'), ('ly_es', 'lye'), ('fy_cs', 'fy'), ('fy_ds', 'fyd'), ('cg_cs', 'cg'), ('cg_fs', 'cgf'), ('xs_cs', 'xs'),
          ('tz_cs', 'tz'), ('tz_qs', 'tzq'), ('zj_cs', 'zj')]
TZ_SRC = [('ly_tk', 'ly'), ('fy_tk', 'fy'), ('zj_tk', 'zj'), ('gz_tk', 'gz'), ('tz_tk', 'tz')]
BIG = 9E15


def _chain(ws, title_text, srcs, offsets, n, prefix):
    ws.sheet_state = 'hidden'
    ws['A1'] = title_text
    heads_ = ['第几行'] + [f'来源{i}' for i in range(1, len(srcs) + 1)] + ['键', '来源', '行']
    for i, h in enumerate(heads_):
        head(ws, 5, CL(1 + i), h, helper=True)
    helper(ws, 2, 'A', '有没有')
    for i, (rng, _) in enumerate(srcs, 1):
        helper(ws, 2, CL(1 + i), f'=IF(COUNTIF({rng},">0")>0,1,0)', INT)
    nsrc = len(srcs)
    kc, sc, rc = CL(2 + nsrc), CL(3 + nsrc), CL(4 + nsrc)
    order = sorted(range(nsrc), key=lambda i: offsets[srcs[i][1]])
    for k in range(1, n + 1):
        rr = D0 + k - 1
        prev = '0' if k == 1 else f'{kc}{rr - 1}'
        stop = 'FALSE' if k == 1 else f'{prev}=0'
        ws.cell(rr, 1, k)
        for i, (rng, _) in enumerate(srcs, 1):
            ws.cell(rr, 1 + i, f'=IF(OR(${CL(1 + i)}$2=0,{stop}),0,_xlfn.MINIFS({rng},{rng},">"&{prev}))').number_format = '0'
        mn = 'MIN(' + ','.join(f'IF({CL(1 + i)}{rr}>0,{CL(1 + i)}{rr},{BIG})' for i in range(1, nsrc + 1)) + ')'
        ws.cell(rr, 2 + nsrc, f'=IF({mn}={BIG},0,{mn})').number_format = '0'
        off = f'MOD({kc}{rr},100000)'
        # source = the band the offset falls in (bands sorted by offset)
        src = '0'
        for i in order:
            src = f'IF({off}>{offsets[srcs[i][1]]},{i + 1},{src})'
        ws.cell(rr, 3 + nsrc, f'=IF({kc}{rr}=0,0,{src})')
        ws.cell(rr, 4 + nsrc, (f'=IF({kc}{rr}=0,0,{off}-CHOOSE({sc}{rr},' + ','.join(str(offsets[s[1]]) for s in srcs) + '))'))
    for col_, k in ((kc, 'key'), (sc, 'src'), (rc, 'row')):
        nm(f'{prefix}_{k}', loc(ws.title, col_, D0, D0 + n - 1))


def build_dzd(ws):
    _chain(ws, f'对账底稿（隐藏）：往来对账单要列的行：每一行找下一个对账键（日期×100000＋来源偏移＋行号；{len(DZ_SRC)} 个来源），最多 {N_LIST} 行',
           DZ_SRC, SK_OFF, N_LIST, 'dk')


def build_tzd(ws):
    _chain(ws, f'台账底稿（隐藏）：车辆台账要列的行（拉运、车辆费用、资金台帐的车辆费用、工资表、往来调整），最多 {N_TLIST} 行',
           TZ_SRC, VK_OFF, N_TLIST, 'tk')


# ===================================================================== 货物底稿（商贸汇总：销售、进货出现过的货物）
def build_hwd(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '货物底稿（隐藏）：商贸销售、商贸进货出现过的货物（先销售的、再进货有销售没有的；只认没有红字的行，名称去掉前后空格）'
    xg, cg_ = M[('xs_', 'gk')], M[('cg_', 'gk')]
    n_x, n_c = N_XS, N_CG
    for col_, h in zip('ABCDE', ['销售第一个', '销售累计', '进货第一个', '进货累计', '货物']):
        head(ws, 5, col_, h, helper=True)
    xs_gk = colof('xs_', 'gk')
    cg_gk = colof('cg_', 'gk')
    mx = f"'{MXB}'!"
    for i in range(1, max(n_x, n_c) + 1):
        rr = D0 + i - 1
        if i <= n_x:
            g = f'{mx}${xs_gk}${1 + i}'
            ws.cell(rr, 1, f'=IF({g}="",0,IF(MATCH({esc(g)},{xg},0)={i},1,0))')
            ws.cell(rr, 2, f'=A{rr}' if i == 1 else f'=B{rr - 1}+A{rr}')
        if i <= n_c:
            g = f'{mx}${cg_gk}${1 + i}'
            ws.cell(rr, 3, f'=IF({g}="",0,IF(AND(MATCH({esc(g)},{cg_},0)={i},ISNA(MATCH({esc(g)},{xg},0))),1,0))')
            ws.cell(rr, 4, f'=C{rr}' if i == 1 else f'=D{rr - 1}+C{rr}')
    nx_end, nc_end = D0 + n_x - 1, D0 + n_c - 1
    nm('hw_xc', loc(ws.title, 'B', D0, nx_end))
    nm('hw_cc', loc(ws.title, 'D', D0, nc_end))
    helper(ws, 2, 'B', f'=MAX(hw_xc)', INT)
    nm('hw_nx', f"'{ws.title}'!$B$2")
    # 货物清单：先列销售的，再列只在进货的
    for k in range(1, N_GOODS + 1):
        rr = D0 + k - 1
        ws.cell(rr, 5, (f'=IF({k}<=hw_nx,INDEX({xg},MATCH({k},hw_xc,0))&"",IFERROR(INDEX({cg_},MATCH({k}-hw_nx,hw_cc,0))&"",""))'))
    nm('hw_list', loc(ws.title, 'E', D0, D0 + N_GOODS - 1))
