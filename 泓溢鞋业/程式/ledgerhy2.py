"""泓溢鞋业 report book, hidden 底稿 of the business side:
往来底稿: every 往来单位 — customer (美元): receipts and the pool of money not tied to a declaration (先收先抵), balances, aging;
supplier (人民币): payments and invoices not tied to a 付款批次 (the pools of the 批次底稿, at 月末日 and at the day before 付款日),
the year's 货款／扣款／付款／开票 and 1～12 月, 代垫运费.
报关单底稿: every valid declaration (row of its first line in 出口明细): 报关 and 实际 amounts, 收入, 采购, 退税, 运杂费 (direct and
shared), 代垫运费收回, 扣款, 毛利, 合同利润, 分摊的期间费用, 管理净利; 收汇 at 月末日 (指定 + 先收先抵 by 入账日期).
批次底稿: every supplier × 付款批次 (1～15 日＝上、16 日～月底＝下): 应付, 已付 (指定批次的先算，没指定的按到期先后冲), 已收票, 未付, 欠票,
状态 — at 月末日 (应付跟踪) and at the day before 付款日 (付款计划).
内销底稿: every 内销合同 group (one supplier in one declaration): its purchases and the unpaid part (from its batch)."""
from rbasehy import *
from ledgerhy import YD_D0, YDc, HX_C0, HXc, src
from calchy import esc

MONTHS = list(range(1, 13))
ITM = ITEM_I


def put_row(ws, row, cmap, f, fm):
    for k, v in f.items():
        helper(ws, row, cmap[k], v, fm.get(k, INT))


# ===================================================================================== 往来底稿
WD_KEYS = (['i', 'name', 'kind', 'oar', 'oarc', 'oap', 'oni', 'oadv',
            # customer (美元)
            'rtot', 'rsp', 'dnc', 'pool', 'y0b', 'ship', 'ded', 'rec', 'bM', 'kM', 'rM', 'a30', 'a60', 'a90', 'a90p', 'adec', 'aoth',
            'lastr', 'lc', 'rc',
            # supplier (人民币): pools at 月末日 (1) and the day before 付款日 (2)
            'ptot1', 'psp1', 'dnb1', 'sgp1', 'pool1', 'itot1', 'isp1', 'ipool1', 'ptot2', 'psp2', 'dnb2', 'sgp2', 'pool2', 'itot2', 'isp2',
            'ipool2',
            'y0', 'buy', 'sded', 'pay', 'oth', 'be', 'noinv', 'pni', 'lastp'] +
           [f'b{m}' for m in MONTHS] + [f'p{m}' for m in MONTHS] +
           ['av0', 'avy', 'rvy', 'avb'] + [f'av{m}' for m in MONTHS] + [f'rv{m}' for m in MONTHS] +
           ['ls', 'rs', 'la', 'ra', 'lf', 'rf', 'lcf', 'rcf', 'lsm', 'rsm', 'lcm', 'rcm'])
WDc = cols_of([(k, k) for k in WD_KEYS])
WD_LAST = D0 + N_WL - 1


def build_wd(ws, r):
    C = WDc
    ws['A1'] = '往来底稿（隐藏）：每个往来单位：客户（美元）的收汇、先收先抵的钱、余额、账龄；供应商（人民币）没指定批次的付款和发票、本年货款付款开票、1～12 月；代垫运费'
    for k in WD_KEYS:
        head(ws, 7, C[k], k, helper=True)
    zj, ck, kk, fj, dd, fp, sg = r.zj, r.ck, r.kk, r.fj, r.dd, r.fp, r.sg
    yr = lambda col: f',{col},">="&年初日,{col},"<="&月末日'
    upto = lambda col, t: f',{col},"<="&{t}'
    for row in range(D0, WD_LAST + 1):
        j = row - D0 + 1
        c = lambda k: f'{C[k]}{row}'
        n = c('name')
        kind = c('kind')
        cus = f'{kind}={PK["客户"]}'
        sup = f'AND({kind}>0,{kind}<>{PK["客户"]})'
        hxr = HX_C0 + j - 1
        ap_row = YD_D0 + j - 1
        f = {
            'i': j, 'name': f'=IFERROR(INDEX({r.wl("name")},{j})&"","")', 'kind': f'=IF({n}="",0,N(INDEX({r.wl("kind_i")},{j})))',
            'oar': f'=IF({n}="",0,N(INDEX({r.wl("open_ar")},{j})))', 'oarc': f'=IF({n}="",0,N(INDEX({r.wl("open_arc")},{j})))',
            'oap': f'=IF({n}="",0,N(INDEX({r.wl("open_ap")},{j})))', 'oni': f'=IF({n}="",0,N(INDEX({r.wl("open_ni")},{j})))',
            'oadv': f'=IF({n}="",0,N(INDEX({r.wl("open_adv")},{j})))',
            # ---- customer: money not tied to a declaration pays the oldest declarations first (先收先抵)
            'rtot': f'=IF(NOT({cus}),0,SUMIFS({zj("rusd")},{zj("party_i")},{j}{upto(zj("date_u"), "月末日")}))',
            'rsp': (f'=IF(NOT({cus}),0,SUMIFS({zj("rspec")},{zj("party_i")},{j}{upto(zj("date_u"), "月末日")})'
                    f'+SUMIFS({fp("usd")},{fp("cus")},{j}{upto(fp("date_u"), "月末日")}))'),
            'dnc': f'=IF(NOT({cus}),0,SUMIFS({kk("cusd_u")},{kk("cus_i")},{j},{kk("did")},0,{kk("ok")},1{upto(kk("date_u"), "月末日")}))',
            'pool': f'=ROUND({c("rtot")}-{c("rsp")}+{c("dnc")}-{c("oar")},2)',
            'y0b': f"=IF(NOT({cus}),0,'{HX}'!{HXc['b0']}{hxr})",
            'ship': f'=IF(NOT({cus}),0,SUMIFS({ck("dusd")},{ck("cus_i")},{j},{ck("dp")},1{yr(ck("post_u"))}))',
            'ded': f'=IF(NOT({cus}),0,SUMIFS({kk("cusd_u")},{kk("cus_i")},{j},{kk("ok")},1{yr(kk("date_u"))}))',
            'rec': f'=IF(NOT({cus}),0,SUMIFS({zj("rusd")},{zj("party_i")},{j}{yr(zj("date_u"))}))',
            'bM': f"=IF(NOT({cus}),0,'{HX}'!{HXc['bM']}{hxr})",
            'kM': f"=IF(NOT({cus}),0,'{HX}'!{HXc['kM']}{hxr})",
            'rM': f"=IF(NOT({cus}),0,'{HX}'!{HXc['rM']}{hxr})",
            'a30': f'=IF(NOT({cus}),0,SUMIFS(bg_left,bg_cus,{j},bg_post,">="&(月末日-30)))',
            'a60': f'=IF(NOT({cus}),0,SUMIFS(bg_left,bg_cus,{j},bg_post,"<"&(月末日-30),bg_post,">="&(月末日-60)))',
            'a90': f'=IF(NOT({cus}),0,SUMIFS(bg_left,bg_cus,{j},bg_post,"<"&(月末日-60),bg_post,">="&(月末日-90)))',
            'a90p': f'=IF(NOT({cus}),0,SUMIFS(bg_left,bg_cus,{j},bg_post,"<"&(月末日-90)))',
            'adec': f'=ROUND({c("a30")}+{c("a60")}+{c("a90")}+{c("a90p")},2)',
            'aoth': f'=ROUND({c("bM")}-{c("adec")},2)',
            'lastr': f'=IF(NOT({cus}),0,_xlfn.MAXIFS({zj("date_u")},{zj("party_i")},{j},{zj("rusd")},">0"{upto(zj("date_u"), "月末日")}))',
            'lc': f'=IF(AND({cus},OR(ABS({c("y0b")})>=0.005,ABS({c("ship")})>=0.005,ABS({c("rec")})>=0.005,ABS({c("bM")})>=0.005,ABS({c("ded")})>=0.005)),1,0)',
            'rc': f'=IF({c("lc")}=0,0,SUM(${C["lc"]}${D0}:{C["lc"]}{row}))',
        }
        for t, T in ((1, '月末日'), (2, '付款前日')):
            f.update({
                f'ptot{t}': f'=IF(NOT({sup}),0,SUMIFS({zj("pay")},{zj("party_i")},{j}{upto(zj("date_u"), T)}))',
                f'psp{t}': f'=IF(NOT({sup}),0,SUMIFS({zj("pay")},{zj("party_i")},{j},{zj("bkey")},">0"{upto(zj("date_u"), T)}))',
                f'dnb{t}': (f'=IF(NOT({sup}),0,SUMIFS({kk("v3")},{kk("sup_i")},{j},{kk("mode_i")},1,{kk("bkey")},0,{kk("ok")},1'
                            f'{upto(kk("date_u"), T)}))'),
                # 手工凭证 on 应付账款 (让价…) works like a payment and like an invoice received
                f'sgp{t}': (f'=IF(NOT({sup}),0,SUMIFS({sg("v")},{sg("s1")},{SYS["ap"]},{sg("aux")},{j},{sg("ok")},1'
                            f'{upto(sg("date_u"), T)}))'),
                f'pool{t}': f'=ROUND({c(f"ptot{t}")}-{c(f"psp{t}")}+{c(f"dnb{t}")}+{c(f"sgp{t}")}-{c("oap")},2)',
                f'itot{t}': f'=IF(NOT({sup}),0,SUMIFS({fj("amt_u")},{fj("sup_i")},{j},{fj("ok")},1{upto(fj("date_u"), T)}))',
                f'isp{t}': f'=IF(NOT({sup}),0,SUMIFS({fj("amt_u")},{fj("sup_i")},{j},{fj("ok")},1,{fj("bkey")},">0"{upto(fj("date_u"), T)}))',
                f'ipool{t}': f'=ROUND({c(f"itot{t}")}-{c(f"isp{t}")}+{c(f"dnb{t}")}+{c(f"sgp{t}")}-{c("oni")},2)',
            })
        mrng = lambda col, m: f',{col},">="&DATE(选年,{m},1),{col},"<="&MIN(月末日,DATE(选年,{m + 1},1)-1)'
        recv = lambda crit: (f'-SUMIFS({zj("v2")},{zj("party_i")},{j},{zj("ctype")},{CT["收回代垫运费"]},{zj("kind")},2{crit})')
        pre_crit = f',{zj("date_u")},"<"&年初日'
        f.update({
            'y0': f"=IF(NOT({sup}),0,-'{YD}'!{YDc['y0']}{ap_row})",
            'buy': f'=IF(NOT({sup}),0,SUMIFS({ck("bamt_u")},{ck("sup_i")},{j},{ck("pst")},1{yr(ck("post_u"))}))',
            'sded': f'=IF(NOT({sup}),0,SUMIFS({kk("v3")},{kk("sup_i")},{j},{kk("mode_i")},1,{kk("ok")},1{yr(kk("date_u"))}))',
            'pay': f'=IF(NOT({sup}),0,SUMIFS({zj("pay")},{zj("party_i")},{j}{yr(zj("date_u"))}))',
            'oth': f'=IF(NOT({sup}),0,-SUMIFS({sg("v")},{sg("s1")},{SYS["ap"]},{sg("aux")},{j},{sg("ok")},1{yr(sg("date_u"))}))',
            'be': f"=IF(NOT({sup}),0,-'{YD}'!{YDc['be']}{ap_row})",
            # 未开票 = 期初未开票 + 货款 - 抵货款的扣款 - 手工凭证 (应付账款) - 已收的发票
            'noinv': (f'=IF(NOT({sup}),0,ROUND({c("oni")}+SUMIFS({ck("bamt_u")},{ck("sup_i")},{j},{ck("pst")},1{upto(ck("post_u"), "月末日")})'
                      f'-SUMIFS({kk("v3")},{kk("sup_i")},{j},{kk("mode_i")},1,{kk("ok")},1{upto(kk("date_u"), "月末日")})'
                      f'-{c("sgp1")}-{c("itot1")},2))'),
            'pni': f'=IF(NOT({sup}),0,ROUND(MAX(0,{c("ptot1")}-{c("itot1")}-({c("oap")}-{c("oni")})),2))',
            'lastp': f'=IF(NOT({sup}),0,_xlfn.MAXIFS({zj("date_u")},{zj("party_i")},{j},{zj("pay")},">0"{upto(zj("date_u"), "月末日")}))',
            'av0': (f'=IF(NOT({sup}),0,ROUND({c("oadv")}+SUMIFS({dd("amt_u")},{dd("sup_i")},{j},{dd("ok")},1,{dd("date_u")},"<"&年初日)'
                    f'-({recv(pre_crit)}),2))'),
            'avy': f'=IF(NOT({sup}),0,SUMIFS({dd("amt_u")},{dd("sup_i")},{j},{dd("ok")},1{yr(dd("date_u"))}))',
            'rvy': f'=IF(NOT({sup}),0,{recv(yr(zj("date_u")))})',
            'avb': f'=ROUND({c("av0")}+{c("avy")}-{c("rvy")},2)',
        })
        for m in MONTHS:
            f[f'b{m}'] = f'=IF(OR(NOT({sup}),{m}>选月),0,SUMIFS({ck("bamt_u")},{ck("sup_i")},{j},{ck("pst")},1{mrng(ck("post_u"), m)}))'
            f[f'p{m}'] = f'=IF(OR(NOT({sup}),{m}>选月),0,SUMIFS({zj("pay")},{zj("party_i")},{j}{mrng(zj("date_u"), m)}))'
            f[f'av{m}'] = f'=IF(OR(NOT({sup}),{m}>选月),0,SUMIFS({dd("amt_u")},{dd("sup_i")},{j},{dd("ok")},1{mrng(dd("date_u"), m)}))'
            f[f'rv{m}'] = f'=IF(OR(NOT({sup}),{m}>选月),0,{recv(mrng(zj("date_u"), m))})'
        f.update({
            'ls': f'=IF(AND({sup},OR(ABS({c("y0")})>=0.005,ABS({c("buy")})>=0.005,ABS({c("pay")})>=0.005,ABS({c("be")})>=0.005,ABS({c("sded")})>=0.005,ABS({c("oth")})>=0.005)),1,0)',
            'rs': f'=IF({c("ls")}=0,0,SUM(${C["ls"]}${D0}:{C["ls"]}{row}))',
            'la': f'=IF(AND({sup},OR(ABS({c("av0")})>=0.005,ABS({c("avy")})>=0.005,ABS({c("rvy")})>=0.005,ABS({c("avb")})>=0.005)),1,0)',
            'ra': f'=IF({c("la")}=0,0,SUM(${C["la"]}${D0}:{C["la"]}{row}))',
            'lf': f'=IF(AND({sup},OR(ABS({c("itot1")})>=0.005,ABS({c("noinv")})>=0.005,ABS({c("ptot1")})>=0.005)),1,0)',
            'rf': f'=IF({c("lf")}=0,0,SUM(${C["lf"]}${D0}:{C["lf"]}{row}))',
            # 应收账款 (the customer picked on it, 空＝all), 应付月表 and 应收月表 (suppliers with batches, customers with declarations)
            'lcf': f'=IF(AND({c("lc")}=1,OR(ys_c=0,ys_c={j})),1,0)',
            'rcf': f'=IF({c("lcf")}=0,0,SUM(${C["lcf"]}${D0}:{C["lcf"]}{row}))',
            'lsm': f'=IF(AND({sup},OR(yy_s=0,yy_s={j}),COUNTIFS(pc_sup,{j},pc_l1,1)>0),1,0)',
            'rsm': f'=IF({c("lsm")}=0,0,SUM(${C["lsm"]}${D0}:{C["lsm"]}{row}))',
            'lcm': f'=IF(AND({cus},OR(yr_c=0,yr_c={j}),COUNTIFS(bg_cus,{j},bg_al,1)>0),1,0)',
            'rcm': f'=IF({c("lcm")}=0,0,SUM(${C["lcm"]}${D0}:{C["lcm"]}{row}))',
        })
        fm = {k: MONEY for k in WD_KEYS if k not in ('i', 'name', 'kind', 'lastr', 'lastp', 'lc', 'rc', 'ls', 'rs', 'la', 'ra', 'lf', 'rf',
                                                      'lcf', 'rcf', 'lsm', 'rsm', 'lcm', 'rcm')}
        fm.update({'name': None, 'rM': FXF, 'lastr': DATE, 'lastp': DATE})
        put_row(ws, row, C, f, fm)
    for k in WD_KEYS:
        nm(f'wd_{k}', loc(WD, C[k], D0, WD_LAST))
    ws.freeze_panes = 'C8'


# ===================================================================================== 报关单底稿
BG_KEYS = (['k', 'p', 'cno', 'dno', 'load', 'post', 'ym', 'cus', 'cname', 'rate', 'dq', 'da', 'aq', 'au', 'rev', 'cost', 'reb', 'dw',
            'boxid', 'fdir', 'fbox', 'fday', 'fmon', 'fa', 'fm', 'adv', 'kded', 'kfee', 'kusd', 'sd1', 'sd2', 'sded', 'rbk', 'adj', 'gp',
            'cp', 'mexp', 'np', 'mg', 'ar', 'spec', 'need', 'sk', 'cumb', 'fifo', 'recv', 'left', 'days', 'lastr', 'apl', 'dif', 'ok', 'yl',
            'rc', 'al', 'arc', 'alf', 'arcf'])
BGc = cols_of([(k, k) for k in BG_KEYS])
BG_LAST = D0 + N_BG - 1


def build_bg(ws, r):
    C = BGc
    ws['A1'] = '报关单底稿（隐藏）：每张报关单（出口明细的第一行）：报关、实际、收入、采购、退税、运杂费、代垫运费收回、扣款、利润；收汇算到选的月末（指定的先算，没指定的按入账先后冲）'
    for k in BG_KEYS:
        head(ws, 7, C[k], k, helper=True)
    zj, ck, kk, fp, sg = r.zj, r.ck, r.kk, r.fp, r.sg
    # ---- the year's 期间费用 and export value per month (rows 3–4, columns of m1..m12 = the first 12 keys after 'k'), for the share
    # of the period costs: 税金及附加、管理费用、财务费用、销售费用 (without 出口运杂费 and 客户费用, which sit on the declarations)
    hc = [CL(CI('C') + m - 1) for m in MONTHS]
    plain(ws, 2, 'A', '月份')
    plain(ws, 3, 'A', '期间费用')
    plain(ws, 4, 'A', '出口美元')
    for m, col in zip(MONTHS, hc):
        helper(ws, 2, col, m, INT)
        mk = f'yd_m{m}'
        exp = (f'SUMIFS({mk},yd_typ,1,yd_item,{ITM["税金及附加"]})+SUMIFS({mk},yd_typ,1,yd_item,{ITM["管理费用"]})'
               f'+SUMIFS({mk},yd_typ,1,yd_item,{ITM["财务费用"]})+SUMIFS({mk},yd_typ,1,yd_item,{ITM["销售费用"]},yd_frt,0)'
               f'-SUMIFS({mk},yd_typ,1,yd_s,{SYS["cusexp"]})')
        helper(ws, 3, col, f'=ROUND({exp},2)', MONEY)
        helper(ws, 4, col, f'=ROUND(SUMIFS(${C["au"]}${D0}:${C["au"]}${BG_LAST},${C["ym"]}${D0}:${C["ym"]}${BG_LAST},c_y0+{m - 1}),2)', MONEY)
    nm('bg_mexpm', f"'{BG}'!${hc[0]}$3:${hc[-1]}$3")
    nm('bg_musdm', f"'{BG}'!${hc[0]}$4:${hc[-1]}$4")
    for row in range(D0, BG_LAST + 1):
        k = row - D0 + 1
        c = lambda key: f'{C[key]}{row}'
        p = c('p')
        e = lambda key: f'INDEX({ck(key)},{p})'
        ok = c('ok')
        f = {
            'k': k, 'p': f'=IFERROR(MATCH({k},{ck("dseq")},0),0)', 'ok': f'=IF({p}>0,N({e("dp")}),0)',
            'cno': f'=IF({p}=0,"",{e("cno")}&"")', 'dno': f'=IF({p}=0,"",{e("e_dno")}&"")',
            'load': f'=IF({p}=0,0,N({e("e_load")}))', 'post': f'=IF({p}=0,0,N({e("post_u")}))', 'ym': f'=IF({ok}=0,0,N({e("ym")}))',
            'cus': f'=IF({p}=0,0,N({e("cus_i")}))', 'cname': f'=IF({p}=0,"",{e("cus")}&"")', 'rate': f'=IF({p}=0,0,N({e("rate_u")}))',
            'dq': f'=IF({p}=0,0,SUMIFS({ck("qty")},{ck("did")},{p},{ck("ok")},1))',
            'da': f'=IF({p}=0,0,ROUND(SUMIFS({ck("amt")},{ck("did")},{p},{ck("ok")},1),2))',
            'aq': f'=IF({p}=0,0,N({e("dqty")}))', 'au': f'=IF({p}=0,0,N({e("dusd")}))', 'rev': f'=IF({ok}=0,0,N({e("drev")}))',
            # 预计退税: 抵货款 deductions (扣款后才开票) lower it (kk rr)
            'cost': f'=IF({ok}=0,0,N({e("dcost")}))', 'reb': f'=IF({p}=0,0,ROUND(N({e("dreb")})-{c("rbk")},2))',
            'rbk': f'=IF({p}=0,0,ROUND(SUMIFS({kk("rr")},{kk("did")},{p}),2))', 'dw': f'=IF({ok}=0,0,N({e("dw")}))',
            'boxid': f'=IF({p}=0,0,N({e("boxid")}))',
            # 运杂费: 指定合同（含按合同分配）、同一个柜号、同一天装柜（按分摊依据），月结的按归属月份分
            'fdir': (f'=IF({ok}=0,0,ROUND(SUMIFS({zj("frt")},{zj("fmode")},1,{zj("did")},{p})+SUMIFS({fp("cny")},{fp("did")},{p}),2))'),
            'fbox': f'=IF(OR({ok}=0,{c("boxid")}=0),0,ROUND({c("dw")}*SUMIFS({zj("frate")},{zj("fmode")},2,{zj("boxid")},{c("boxid")}),2))',
            'fday': f'=IF({ok}=0,0,ROUND({c("dw")}*SUMIFS({zj("frate")},{zj("fmode")},3,{zj("load_u")},{c("load")}),2))',
            'fmon': f'=IF({ok}=0,0,ROUND({c("dw")}*SUMIFS({zj("frate")},{zj("fmode")},4,{zj("fym")},{c("ym")}),2))',
            'fa': f'=ROUND({c("fdir")}+{c("fbox")}+{c("fday")},2)',
            'fm': f'={c("fmon")}',
            'adv': f'=IF({ok}=0,0,ROUND(SUMIFS({ck("adv")},{ck("did")},{p}),2))',
            'kded': f'=IF({ok}=0,0,ROUND(SUMIFS({kk("v1")},{kk("did")},{p},{kk("s1")},{SYS["rev"]}),2))',
            'kfee': f'=IF({ok}=0,0,ROUND(SUMIFS({kk("v1")},{kk("did")},{p},{kk("s1")},{SYS["cusexp"]}),2))',
            'kusd': f'=IF({ok}=0,0,ROUND(SUMIFS({kk("cusd_u")},{kk("did")},{p},{kk("ok")},1),2))',
            # 供应商扣款 抵货款 (扣款后开票、少付) / 退私账、现金退回 (多开票差额 and deductions paid back in cash)
            'sd1': f'=IF({ok}=0,0,ROUND(SUMIFS({kk("v3")},{kk("did")},{p},{kk("mode_i")},1),2))',
            'sd2': f'=IF({ok}=0,0,ROUND(SUMIFS({kk("v3")},{kk("did")},{p},{kk("mode_i")},">1"),2))',
            'sded': f'=ROUND({c("sd1")}+{c("sd2")},2)',
            'adj': f'=IF({ok}=0,0,ROUND(SUMIFS({sg("pl")},{sg("did")},{p}),2))',
            'gp': (f'=IF({ok}=0,0,ROUND({c("rev")}-{c("kded")}-{c("kfee")}-{c("cost")}+{c("sded")}-{c("fa")}-{c("fm")}+{c("adv")}'
                   f'+{c("adj")},2))'),
            'cp': f'=IF({ok}=0,0,ROUND({c("gp")}+{c("reb")},2))',
            'mexp': (f'=IF(OR({ok}=0,YEAR({c("post")})<>选年),0,IF(INDEX(bg_musdm,1,MONTH({c("post")}))=0,0,'
                     f'ROUND(INDEX(bg_mexpm,1,MONTH({c("post")}))*{c("au")}/INDEX(bg_musdm,1,MONTH({c("post")})),2)))'),
            'np': f'=ROUND({c("cp")}-{c("mexp")},2)',
            'mg': f'=IF({c("rev")}=0,0,{c("cp")}/{c("rev")})',
            # 收汇 at 月末日: 指定的（资金台帐的合同号、按合同分配），再按入账先后冲（这个客户先收先抵的钱）
            'ar': (f'=IF(OR({ok}=0,{c("post")}>月末日),0,ROUND({c("au")}-SUMIFS({kk("cusd_u")},{kk("did")},{p},{kk("ok")},1,'
                   f'{kk("date_u")},"<="&月末日),2))'),
            'spec': (f'=IF(OR({ok}=0,{c("post")}>月末日),0,ROUND(SUMIFS({zj("rspec")},{zj("did")},{p},{zj("date_u")},"<="&月末日)'
                     f'+SUMIFS({fp("usd")},{fp("did")},{p},{fp("date_u")},"<="&月末日),2))'),
            'need': f'=ROUND(MAX(0,{c("ar")}-{c("spec")}),2)',
            'sk': f'=IF({ok}=0,0,{c("post")}*10000+{p})',
            'cumb': f'=IF({c("need")}=0,0,SUMIFS(${C["need"]}${D0}:${C["need"]}${BG_LAST},${C["cus"]}${D0}:${C["cus"]}${BG_LAST},{c("cus")},'
                    f'${C["sk"]}${D0}:${C["sk"]}${BG_LAST},"<"&{c("sk")}))',
            'fifo': f'=IF({c("need")}=0,0,ROUND(MAX(0,MIN({c("need")},INDEX(wd_pool,{c("cus")})-{c("cumb")})),2))',
            'recv': f'=ROUND({c("spec")}+{c("fifo")},2)',
            'left': f'=ROUND({c("ar")}-{c("recv")},2)',
            'days': f'=IF(OR({ok}=0,{c("post")}>月末日),0,月末日-{c("post")})',
            # 最近收汇日: the latest receipt that went to it — 指定的, or the 先收先抵 one that reached its share of the pool
            'lastr': (f'=IF(OR({ok}=0,{c("post")}>月末日),0,MAX(_xlfn.MAXIFS({zj("date_u")},{zj("did")},{p},{zj("rspec")},">0",'
                      f'{zj("date_u")},"<="&月末日),_xlfn.MAXIFS({fp("date_u")},{fp("did")},{p},{fp("usd")},">0",{fp("date_u")},"<="&月末日),'
                      f'IF({c("fifo")}>0,_xlfn.MINIFS(dz_rd,dz_rp,{c("cus")},dz_rcu,">="&({c("cumb")}+{c("fifo")}-0.005),dz_ru,">0",'
                      f'dz_rd,"<="&月末日),0)))'),
            'apl': f'=IF({ok}=0,0,ROUND(SUMIFS(nx_left,nx_did,{p}),2))',
            'dif': f'=ROUND({c("da")}-{c("au")},2)',
            'yl': f'=IF(AND({ok}=1,YEAR({c("post")})=选年,{c("post")}<=月末日),1,0)',
            'rc': f'=IF({c("yl")}=0,0,SUM(${C["yl"]}${D0}:{C["yl"]}{row}))',
            # 应收账款 list: this year's, and older ones not received yet
            'al': f'=IF(AND({ok}=1,{c("post")}<=月末日,OR(YEAR({c("post")})=选年,ABS({c("left")})>=0.005)),1,0)',
            'arc': f'=IF({c("al")}=0,0,SUM(${C["al"]}${D0}:{C["al"]}{row}))',
            'alf': f'=IF(AND({c("al")}=1,OR(ys_c=0,ys_c={c("cus")})),1,0)',
            'arcf': f'=IF({c("alf")}=0,0,SUM(${C["alf"]}${D0}:{C["alf"]}{row}))',
        }
        fm = {kk_: MONEY for kk_ in ('da', 'au', 'rev', 'cost', 'reb', 'dw', 'fdir', 'fbox', 'fday', 'fmon', 'fa', 'fm', 'adv', 'kded',
                                     'kfee', 'kusd', 'sd1', 'sd2', 'sded', 'rbk', 'adj', 'gp', 'cp', 'mexp', 'np', 'ar', 'spec', 'need',
                                     'cumb', 'fifo', 'recv', 'left', 'apl', 'dif')}
        fm.update({'cno': None, 'dno': None, 'cname': None, 'load': DATE, 'post': DATE, 'rate': FXF, 'mg': PCT, 'sk': '0', 'lastr': DATE,
                   'dq': QTY, 'aq': QTY})
        put_row(ws, row, C, f, fm)
    for k in BG_KEYS:
        nm(f'bg_{k}', loc(BG, C[k], D0, BG_LAST))
    ws.freeze_panes = 'D8'


# ===================================================================================== 批次底稿
PC_KEYS = (['k', 'p', 'bkey', 'sup', 'sname', 'bcode', 'label', 'from', 'to', 'due'] +
           [f'{x}{t}' for t in (1, 2) for x in ('ap', 'sp', 'need', 'cumb', 'fifo', 'paid', 'left', 'iap', 'isp', 'ineed', 'icumb', 'ififo',
                                                'inv', 'owe')] +
           ['payd', 'can', 'st', 'od', 'ist', 'l1', 'r1', 'l2', 'k2', 'qty', 'bym', 'pni1', 'lastp', 'l1f', 'r1f'])
PCc = cols_of([(k, k) for k in PC_KEYS])
PC_LAST = D0 + N_PC - 1


def build_pc(ws, r):
    C = PCc
    ws['A1'] = ('批次底稿（隐藏）：每个供应商 × 付款批次：应付（入账的采购减抵货款的扣款）、付款（指定批次的先算，没指定的按到期先后冲）、'
                '发票（同样），1＝到选的月末，2＝到付款日的前一天')
    for k in PC_KEYS:
        head(ws, 7, C[k], k, helper=True)
    zj, ck, kk, fj = r.zj, r.ck, r.kk, r.fj
    col = lambda k: f'${C[k]}${D0}:${C[k]}${PC_LAST}'
    for row in range(D0, PC_LAST + 1):
        k = row - D0 + 1
        c = lambda key: f'{C[key]}{row}'
        p = c('p')
        bk = c('bkey')
        f = {
            'k': k, 'p': f'=IFERROR(MATCH({k},{ck("bseq")},0),0)',
            'bkey': f'=IF({p}=0,0,N(INDEX({ck("bkey")},{p})))',
            'sup': f'=IF({bk}=0,0,INT({bk}/10000000))', 'bcode': f'=IF({bk}=0,0,MOD({bk},10000000))',
            'sname': f'=IF({bk}=0,"",INDEX({r.wl("name")},{c("sup")})&"")',
            'label': f'=IF({bk}=0,"",{batch_txt(c("bcode"))})',
            'from': f'={batch_from(c("bcode"))}', 'to': f'={batch_to(c("bcode"))}', 'due': f'={batch_due(c("bcode"))}',
            'qty': f'=IF({bk}=0,0,SUMIFS({ck("iqty_u")},{ck("bkey")},{bk}))',
            'bym': f'=IF({bk}=0,0,INT({c("bcode")}/10))',
        }
        for t, T in ((1, '月末日'), (2, '付款前日')):
            g = lambda x: c(f'{x}{t}')
            live = f'{bk}=0' if t == 1 else f'OR({bk}=0,{c("due")}>付款日)'
            f.update({
                f'ap{t}': (f'=IF({live},0,ROUND(SUMIFS({ck("bamt_u")},{ck("bkey")},{bk},{ck("post_u")},"<="&{T})'
                           f'-SUMIFS({kk("v3")},{kk("bkey")},{bk},{kk("date_u")},"<="&{T}),2))'),
                f'sp{t}': f'=IF({live},0,ROUND(SUMIFS({zj("pay")},{zj("bkey")},{bk},{zj("date_u")},"<="&{T}),2))',
                f'need{t}': f'=ROUND(MAX(0,{g("ap")}-{g("sp")}),2)',
                f'cumb{t}': (f'=IF({g("need")}=0,0,SUMIFS({col(f"need{t}")},{col("sup")},{c("sup")},{col("bcode")},"<"&{c("bcode")}))'),
                f'fifo{t}': f'=IF({g("need")}=0,0,ROUND(MAX(0,MIN({g("need")},INDEX(wd_pool{t},{c("sup")})-{g("cumb")})),2))',
                f'paid{t}': f'=ROUND({g("sp")}+{g("fifo")},2)',
                f'left{t}': f'=ROUND({g("ap")}-{g("paid")},2)',
                f'iap{t}': f'={g("ap")}',
                f'isp{t}': f'=IF({live},0,ROUND(SUMIFS({fj("amt_u")},{fj("bkey")},{bk},{fj("ok")},1,{fj("date_u")},"<="&{T}),2))',
                f'ineed{t}': f'=ROUND(MAX(0,{g("iap")}-{g("isp")}),2)',
                f'icumb{t}': (f'=IF({g("ineed")}=0,0,SUMIFS({col(f"ineed{t}")},{col("sup")},{c("sup")},{col("bcode")},"<"&{c("bcode")}))'),
                f'ififo{t}': f'=IF({g("ineed")}=0,0,ROUND(MAX(0,MIN({g("ineed")},INDEX(wd_ipool{t},{c("sup")})-{g("icumb")})),2))',
                f'inv{t}': f'=ROUND({g("isp")}+{g("ififo")},2)',
                f'owe{t}': f'=ROUND({g("iap")}-{g("inv")},2)',
            })
        f.update({
            'payd': f'=IF(OR({bk}=0,{c("due")}>付款日),0,ROUND(SUMIFS({zj("pay")},{zj("bkey")},{bk},{zj("date_u")},付款日),2))',
            # 可付 (付款计划)：没付的，最多到收到的发票
            'can': f'=ROUND(MAX(0,MIN({c("left2")},{c("inv2")}-{c("paid2")})),2)',
            'st': (f'=IF({bk}=0,"",IF({c("left1")}<-0.005,"多付",IF({c("left1")}<=0.005,"已付清",IF({c("due")}<月末日,"逾期",'
                   f'IF({c("due")}<=月末日+报_待付天数,"待付","未到期")))))'),
            'od': f'=IF(AND({bk}<>0,{c("left1")}>0.005,{c("due")}<月末日),月末日-{c("due")},0)',
            'ist': f'=IF({bk}=0,"",IF({c("owe1")}<=0.005,"已收齐",IF({c("inv1")}<=0.005,"没收票","欠票")))',
            'l1': (f'=IF(AND({bk}<>0,OR(INT({c("bcode")}/1000)=选年,ABS({c("left1")})>=0.005,ABS({c("owe1")})>=0.005),'
                   f'{c("from")}<=月末日),1,0)'),
            'r1': f'=IF({c("l1")}=0,0,SUM(${C["l1"]}${D0}:{C["l1"]}{row}))',
            'l2': f'=IF(AND({bk}<>0,{c("due")}<=付款日,OR({c("left2")}>0.005,{c("payd")}>0.005)),1,0)',
            'k2': f'=IF({c("l2")}=0,"",{c("sup")}*10000000+{c("bcode")})',
            'pni1': f'=ROUND(MAX(0,{c("paid1")}-{c("inv1")}),2)',
            # 最近付款日: the latest payment that went to this batch — 指定的, or the one (没指定批次的) that reached its share of the pool
            'lastp': (f'=IF({bk}=0,0,MAX(_xlfn.MAXIFS({zj("date_u")},{zj("bkey")},{bk},{zj("pay")},">0",{zj("date_u")},"<="&月末日),'
                      f'IF({c("fifo1")}>0,_xlfn.MINIFS(dz_pd,dz_pp,{c("sup")},dz_pcu,">="&({c("cumb1")}+{c("fifo1")}-0.005),dz_pv,">0",'
                      f'dz_pd,"<="&月末日),0)))'),
            # 应付跟踪 shows the supplier picked on it (空＝all)
            'l1f': f'=IF(AND({c("l1")}=1,OR(yg_s=0,yg_s={c("sup")})),1,0)',
            'r1f': f'=IF({c("l1f")}=0,0,SUM(${C["l1f"]}${D0}:{C["l1f"]}{row}))',
        })
        fm = {kk_: MONEY for kk_ in PC_KEYS if kk_[:-1] in ('ap', 'sp', 'need', 'cumb', 'fifo', 'paid', 'left', 'iap', 'isp', 'ineed',
                                                           'icumb', 'ififo', 'inv', 'owe')}
        fm.update({'payd': MONEY, 'can': MONEY, 'sname': None, 'label': None, 'st': None, 'ist': None, 'from': DATE, 'to': DATE,
                   'due': DATE, 'k2': '0', 'bkey': '0', 'qty': QTY, 'pni1': MONEY, 'lastp': DATE})
        put_row(ws, row, C, f, fm)
    for k in PC_KEYS:
        nm(f'pc_{k}', loc(PC, C[k], D0, PC_LAST))
    ws.freeze_panes = 'D8'


# ===================================================================================== 内销底稿
NX_KEYS = ['k', 'p', 'gid', 'did', 'sup', 'sname', 'sno', 'sdate', 'cno', 'post', 'qty', 'cost', 'ded', 'dcs', 'bkey', 'label', 'pr', 'left',
           'yl', 'rc']
NXc = cols_of([(k, k) for k in NX_KEYS])
NX_LAST = D0 + N_NX - 1


def build_nx(ws, r):
    C = NXc
    ws['A1'] = '内销底稿（隐藏）：每份内销合同（一张报关单里的一家供应商）：数量、采购金额、付款批次、按批次算的没付的部分'
    for k in NX_KEYS:
        head(ws, 7, C[k], k, helper=True)
    ck = r.ck
    for row in range(D0, NX_LAST + 1):
        k = row - D0 + 1
        c = lambda key: f'{C[key]}{row}'
        p = c('p')
        e = lambda key: f'INDEX({ck(key)},{p})'
        bt = batch_txt(f'MOD({c("bkey")},10000000)')
        f = {
            'k': k, 'p': f'=IFERROR(MATCH({k},{ck("gseq")},0),0)',
            'gid': f'=IF({p}=0,0,N({e("gid")}))', 'did': f'=IF({p}=0,0,N({e("did")}))', 'sup': f'=IF({p}=0,0,N({e("sup_i")}))',
            'sname': f'=IF({p}=0,"",{e("sup")}&"")', 'sno': f'=IF({p}=0,"",{e("sno")}&"")', 'sdate': f'=IF({p}=0,0,N({e("sdate_u")}))',
            'cno': f'=IF({c("did")}=0,"",INDEX({ck("cno")},{c("did")})&"")', 'post': f'=IF({c("did")}=0,0,N(INDEX({ck("post_u")},{c("did")})))',
            'qty': f'=IF({p}=0,0,SUMIFS({ck("iqty_u")},{ck("gid")},{c("gid")}))',
            'cost': f'=IF({p}=0,0,N({e("gcost")}))',
            # 抵货款 deductions of this supplier on this declaration (they lower the batch payable): this contract's share
            'ded': (f'=IF({p}=0,0,SUMIFS({r.kk("v3")},{r.kk("did")},{c("did")},{r.kk("sup_i")},{c("sup")},{r.kk("mode_i")},1,'
                    f'{r.kk("ok")},1))'),
            'dcs': f'=IF({p}=0,0,SUMIFS({ck("bamt_u")},{ck("did")},{c("did")},{ck("sup_i")},{c("sup")}))',
            'bkey': f'=IF({p}=0,0,_xlfn.MAXIFS({ck("bkey")},{ck("gid")},{c("gid")}))',
            'label': f'=IF({c("bkey")}=0,"",{bt})',
            'pr': f'=IF({c("bkey")}=0,0,IFERROR(MATCH({c("bkey")},pc_bkey,0),0))',
            'left': (f'=IF(OR({c("pr")}=0,{c("cost")}=0),0,IF(INDEX(pc_ap1,{c("pr")})=0,0,'
                     f'ROUND(({c("cost")}-IF({c("dcs")}=0,0,{c("ded")}*{c("cost")}/{c("dcs")}))*INDEX(pc_left1,{c("pr")})'
                     f'/INDEX(pc_ap1,{c("pr")}),2)))'),
            'yl': f'=IF(AND({p}>0,OR(YEAR({c("post")})=选年,YEAR({c("sdate")})=选年),{c("post")}<=月末日),1,0)',
            'rc': f'=IF({c("yl")}=0,0,SUM(${C["yl"]}${D0}:{C["yl"]}{row}))',
        }
        fm = {'sname': None, 'sno': None, 'cno': None, 'label': None, 'sdate': DATE, 'post': DATE, 'cost': MONEY, 'left': MONEY,
              'ded': MONEY, 'dcs': MONEY,
              'qty': QTY, 'bkey': '0'}
        put_row(ws, row, C, f, fm)
    for k in NX_KEYS:
        nm(f'nx_{k}', loc(NX, C[k], D0, NX_LAST))
    ws.freeze_panes = 'D8'
