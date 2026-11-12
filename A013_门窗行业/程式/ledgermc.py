"""Calculation sheets (hidden 底稿) of the A013 门窗业 report book.
  账户底稿 — every 资金账户: balance at 开账、年初、月初、月末 and each month end of the year, 本月 / 本年 收入支出 (内部转账 included),
             and how the balance shows on the 资产负债表 (货币资金, 备用金, 待报销, 管钱人垫付)
  往来底稿 — every 往来单位: 货款 h, 往来款 o, 借款 l at 月末 / 年初 / 开账, split by sign for the 资产负债表; 累计销售、收款、进货、付款;
             最早没收清的那笔, 状态, the lists (客户、供应商、个人) by running count
  销售底稿 — every 销售登记 row: how much of it is paid at 月末 (先欠先还, the customer's money pool from 往来底稿)
  资产底稿 — every 固定资产: depreciation taken after 开账 up to each month end of the year, 原值 / 累计折旧 / 设备款 at 月末 / 年初 / 开账
  月度底稿 — 利润表 and 收支对比 lines × 本月、本年、1～12 月、开账以来、年前 (开账到上年末)."""
from rbasemc import *
from calcmc import cum_after

BIG = '9E+15'


def hdr(ws, cols, text):
    ws['A1'] = text
    for k, (col_, h) in cols.items():
        head(ws, D0 - 1, col_, h, helper=True)


# ===================================================================================== 账户底稿
ZD_KEYS = ['j', 'name', 'type', 'holder', 'first', 'open', 'b_y0', 'b_mb', 'b_me', 'in_m', 'out_m', 'in_y', 'out_y'] + \
          [f'm{m}' for m in range(1, 13)] + ['cash_me', 'recv_me', 'dz_me', 'gq_me', 'cash_y0', 'recv_y0', 'dz_y0', 'gq_y0',
                                             'cash_e0', 'recv_e0', 'dz_e0', 'gq_e0', 'k', 'lk', 'yp', 'kpp']
ZDc = dict(zip(ZD_KEYS, [CL(i + 1) for i in range(len(ZD_KEYS))]))


def build_zd(ws, r):
    C = ZDc
    hdr(ws, {k: (C[k], k) for k in ZD_KEYS}, '账户底稿（隐藏）：每个资金账户的余额（开账、年初、月初、月末、每个月末）、本月本年收支（含内部转账）、在资产负债表怎么算')
    z = r.zj
    bal = lambda j, d: (f'ROUND(INDEX(acc_open_u,{j})+SUMIFS({z("net")},{z("acct_i")},{j},{z("date_u")},"<="&{d})'
                        f'-SUMIFS({z("net")},{z("peer_t")},{j},{z("date_u")},"<="&{d}),2)')
    r.acc('open_u'); r.acc('name'); r.acc('type_i'); r.acc('holder'); r.acc('first')
    for j in range(1, N_ACCR + 1):
        rr = D0 + j - 1
        c = lambda k: f'{C[k]}{rr}'
        first = c('first')
        g = lambda body: f'=IF({first}=0,0,{body})'
        inn = lambda lo, hi: (f'ROUND(SUMIFS({z("net")},{z("acct_i")},{j},{z("net")},">0",{per(z("date_u"), lo, hi)})'
                              f'-SUMIFS({z("net")},{z("peer_t")},{j},{z("net")},"<0",{per(z("date_u"), lo, hi)}),2)')
        outt = lambda lo, hi: (f'ROUND(-SUMIFS({z("net")},{z("acct_i")},{j},{z("net")},"<0",{per(z("date_u"), lo, hi)})'
                               f'+SUMIFS({z("net")},{z("peer_t")},{j},{z("net")},">0",{per(z("date_u"), lo, hi)}),2)')
        f = {
            'j': j,
            'name': f'=INDEX(acc_name,{j})&""',
            'type': f'=N(INDEX(acc_type_i,{j}))',
            'holder': f'=INDEX(acc_holder,{j})&""',
            'first': f'=N(INDEX(acc_first,{j}))',
            'open': g(f'N(INDEX(acc_open_u,{j}))'),
            'b_y0': g(bal(j, '年初点')),
            'b_mb': g(bal(j, 'MAX(月初前,报_开账前)')),
            'b_me': g(bal(j, '月末日')),
            'in_m': g(inn('月初前', '月末日')),
            'out_m': g(outt('月初前', '月末日')),
            'in_y': g(inn('年初点', '月末日')),
            'out_y': g(outt('年初点', '月末日')),
        }
        for m in range(1, 13):
            f[f'm{m}'] = g(bal(j, f'DATE(选年,{m + 1},0)'))
        t = c('type')
        for p, b in (('me', c('b_me')), ('y0', c('b_y0')), ('e0', c('open'))):
            f[f'cash_{p}'] = f'=IF({t}={AT["个人保管"]},MAX(0,{b}),IF({t}={AT["个人垫付"]},0,{b}))'
            f[f'recv_{p}'] = f'=IF({t}={AT["个人垫付"]},MAX(0,{b}),0)'
            f[f'dz_{p}'] = f'=IF({t}={AT["个人垫付"]},MAX(0,-{b}),0)'
            f[f'gq_{p}'] = f'=IF({t}={AT["个人保管"]},MAX(0,-{b}),0)'
        f['k'] = f'=IF({first}=1,1,0)'
        f['lk'] = f'={"0" if j == 1 else C["lk"] + str(rr - 1)}+{c("k")}'
        f['yp'] = f'=IF(AND({first}=1,OR({t}={AT["个人保管"]},{t}={AT["个人垫付"]})),1,0)'
        f['kpp'] = f'={"0" if j == 1 else C["kpp"] + str(rr - 1)}+{c("yp")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in ('name', 'holder') else MONEY)
    last = D0 + N_ACCR - 1
    for k in ZD_KEYS:
        nm(f'zd_{k}', loc(ZD, C[k], D0, last))


# ===================================================================================== 往来底稿
WD_KEYS = ['i', 'name', 'type', 'first', 'proj', 'h0', 'o0', 'l0', 'h_me', 'o_me', 'l_me', 'h_y0', 'o_y0', 'l_y0',
           'sale', 'recv', 'buy', 'paid', 'spos', 'pool', 'old', 'days', 'st', 'act',
           'ar_me', 'dep_me', 'pre_me', 'ap_me', 'orc_me', 'opy_me', 'loan_me',
           'ar_y0', 'dep_y0', 'pre_y0', 'ap_y0', 'orc_y0', 'opy_y0', 'loan_y0',
           'ar_e0', 'dep_e0', 'pre_e0', 'ap_e0', 'orc_e0', 'opy_e0', 'loan_e0',
           'yc', 'kc', 'ys', 'ks', 'yp', 'kp', 'ycy', 'kcy', 'ysy', 'ksy', 'ysale', 'ybuy',
           'ac', 'kac', 'as_', 'kas', 'lc', 'ls']
WDc = dict(zip(WD_KEYS, [CL(i + 1) for i in range(len(WD_KEYS))]))


def build_wd(ws, r):
    C = WDc
    hdr(ws, {k: (C[k], k) for k in WD_KEYS}, '往来底稿（隐藏）：每个往来单位的货款 h（正＝他欠我们）、往来款 o、借款 l，月末、年初、开账；累计销售收款进货付款；状态；清单')
    x, j_, z = r.xs, r.jh, r.zj
    for k in ('name', 'type_i', 'first', 'proj', 'h0', 'o0', 'l0'):
        r.wl(k)
    h = lambda i, d: (f'ROUND(N(INDEX(wl_h0,{i}))+SUMIFS({x("amt_u")},{x("cus_i")},{i},{upto(x("date_u"), d)})'
                      f'-SUMIFS({j_("amt_u")},{j_("sup_i")},{i},{upto(j_("date_u"), d)})+SUMIFS({z("hf")},{z("pid")},{i},{upto(z("date_u"), d)}),2)')
    o = lambda i, d: f'ROUND(N(INDEX(wl_o0,{i}))+SUMIFS({z("of")},{z("pid")},{i},{upto(z("date_u"), d)}),2)'
    l_ = lambda i, d: f'ROUND(N(INDEX(wl_l0,{i}))+SUMIFS({z("lf")},{z("pid")},{i},{upto(z("date_u"), d)}),2)'
    ye = 'DATE(选年,12,31)'
    for i in range(1, N_WLR + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        first, t = c('first'), c('type')
        g = lambda body, z0='0': f'=IF({first}=0,{z0},{body})'
        sup = f'{t}={PT["供应商"]}'
        me = '月末日'
        f = {
            'i': i,
            'name': f'=INDEX(wl_name,{i})&""',
            'type': f'=N(INDEX(wl_type_i,{i}))',
            'first': f'=N(INDEX(wl_first,{i}))',
            'proj': f'=INDEX(wl_proj,{i})&""',
            'h0': g(f'N(INDEX(wl_h0,{i}))'),
            'o0': g(f'N(INDEX(wl_o0,{i}))'),
            'l0': g(f'N(INDEX(wl_l0,{i}))'),
            'h_me': g(h(i, me)), 'o_me': g(o(i, me)), 'l_me': g(l_(i, me)),
            'h_y0': g(h(i, '年初点')), 'o_y0': g(o(i, '年初点')), 'l_y0': g(l_(i, '年初点')),
            'sale': g(f'ROUND(SUMIFS({x("amt_u")},{x("cus_i")},{i},{upto(x("date_u"), me)})'
                      f'+SUMIFS({z("rev")},{z("party_i")},{i},{upto(z("date_u"), me)}),2)'),
            'recv': g(f'ROUND(-SUMIFS({z("hf")},{z("pid")},{i},{z("sts")},1,{upto(z("date_u"), me)})'
                      f'+SUMIFS({z("rev")},{z("party_i")},{i},{upto(z("date_u"), me)}),2)'),
            'buy': g(f'ROUND(SUMIFS({j_("amt_u")},{j_("sup_i")},{i},{upto(j_("date_u"), me)})'
                     f'+SUMIFS({z("buy")},{z("party_i")},{i},{upto(z("date_u"), me)}),2)'),
            'paid': g(f'ROUND(SUMIFS({z("hf")},{z("pid")},{i},{z("sts")},2,{upto(z("date_u"), me)})'
                      f'+SUMIFS({z("buy")},{z("party_i")},{i},{upto(z("date_u"), me)}),2)'),
            'spos': g(f'ROUND(SUMIFS({x("pos")},{x("cus_i")},{i},{upto(x("date_u"), me)}),2)'),
            'pool': g(f'ROUND({c("spos")}-{c("h_me")},2)'),
            'old': g(f'IF(OR({sup},{c("h_me")}<=0.005),0,IF({c("pool")}<-0.005,报_开账日,_xlfn.MINIFS(xd_date,xd_cus,{i},xd_left,">0.005")))'),
            'days': f'=IF({c("old")}>0,月末日-{c("old")},"")',
            'act': g(f'IF(OR({c("h0")}<>0,{c("o0")}<>0,{c("l0")}<>0,COUNTIFS({x("cus_i")},{i},{x("ok")},1,{upto(x("date_u"), me)})>0,'
                     f'COUNTIFS({j_("sup_i")},{i},{j_("ok")},1,{upto(j_("date_u"), me)})>0,'
                     f'COUNTIFS({z("party_i")},{i},{z("ok")},1,{upto(z("date_u"), me)})>0),1,0)'),
        }
        hm = c('h_me')
        f['st'] = g(f'IF({sup},IF({hm}<-0.005,"未付清",IF({hm}>0.005,"预付",IF({c("act")}=1,"已结清",""))),'
                    f'IF({hm}>0.005,IF(AND({c("old")}>0,{c("days")}>报_跟进天数),"要跟进","未收清"),'
                    f'IF({hm}<-0.005,"预收订金",IF({c("act")}=1,"已结清",""))))', '""')
        for p, hh, oo, ll in (('me', c('h_me'), c('o_me'), c('l_me')), ('y0', c('h_y0'), c('o_y0'), c('l_y0')),
                              ('e0', c('h0'), c('o0'), c('l0'))):
            f[f'ar_{p}'] = f'=IF({sup},0,MAX(0,{hh}))'
            f[f'dep_{p}'] = f'=IF({sup},0,MAX(0,-{hh}))'
            f[f'pre_{p}'] = f'=IF({sup},MAX(0,{hh}),0)'
            f[f'ap_{p}'] = f'=IF({sup},MAX(0,-{hh}),0)'
            f[f'orc_{p}'] = f'=MAX(0,{oo})+MAX(0,-{ll})'
            f[f'opy_{p}'] = f'=MAX(0,-{oo})'
            f[f'loan_{p}'] = f'=MAX(0,{ll})'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        cus_act = f'OR({c("h0")}<>0,ABS({c("sale")})>0.005,ABS({c("recv")})>0.005,ABS({hm})>0.005)'
        sup_act = f'OR({c("h0")}<>0,ABS({c("buy")})>0.005,ABS({c("paid")})>0.005,ABS({hm})>0.005)'
        per_act = (f'OR({c("o0")}<>0,{c("l0")}<>0,ABS({c("o_me")})>0.005,ABS({c("l_me")})>0.005,'
                   f'COUNTIFS({z("pid")},{i},{z("hf")},0,{z("ok")},1,{upto(z("date_u"), me)})>0)')
        f['yc'] = f'=IF(AND({first}=1,NOT({sup}),{cus_act}),1,0)'
        f['kc'] = f'={prev("kc")}+{c("yc")}'
        f['ys'] = f'=IF(AND({first}=1,{sup},{sup_act}),1,0)'
        f['ks'] = f'={prev("ks")}+{c("ys")}'
        f['yp'] = f'=IF(AND({first}=1,{per_act}),1,0)'
        f['kp'] = f'={prev("kp")}+{c("yp")}'
        f['ysale'] = g(f'ROUND(SUMIFS({x("amt_u")},{x("cus_i")},{i},{per(x("date_u"), "年初前", ye)})'
                       f'+SUMIFS({z("rev")},{z("party_i")},{i},{per(z("date_u"), "年初前", ye)}),2)')
        f['ybuy'] = g(f'ROUND(SUMIFS({j_("amt_u")},{j_("sup_i")},{i},{per(j_("date_u"), "年初前", ye)})'
                      f'+SUMIFS({z("buy")},{z("party_i")},{i},{per(z("date_u"), "年初前", ye)}),2)')
        f['ycy'] = f'=IF(AND({first}=1,ABS({c("ysale")})>0.005),1,0)'
        f['kcy'] = f'={prev("kcy")}+{c("ycy")}'
        f['ysy'] = f'=IF(AND({first}=1,ABS({c("ybuy")})>0.005),1,0)'
        f['ksy'] = f'={prev("ksy")}+{c("ysy")}'
        # statement drop-downs: every party that has a 货款 row at all (any date)
        f['ac'] = (f'=IF(AND({first}=1,NOT({sup}),OR({c("h0")}<>0,COUNTIFS({x("cus_i")},{i},{x("ok")},1)>0,'
                   f'COUNTIFS({z("party_i")},{i},{z("sts")},1)>0)),1,0)')
        f['kac'] = f'={prev("kac")}+{c("ac")}'
        f['as_'] = (f'=IF(AND({first}=1,{sup},OR({c("h0")}<>0,COUNTIFS({j_("sup_i")},{i},{j_("ok")},1)>0,'
                    f'COUNTIFS({z("party_i")},{i},{z("sts")},2)>0)),1,0)')
        f['kas'] = f'={prev("kas")}+{c("as_")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, {'name': None, 'proj': None, 'st': None, 'old': DATE}.get(k, MONEY))
    last = D0 + N_WLR - 1
    for k in WD_KEYS:
        nm(f'wd_{k}', loc(WD, C[k], D0, last))
    # the statement drop-down lists (local copies: a drop-down cannot point into another workbook)
    for k in range(1, N_WLR + 1):
        rr = D0 + k - 1
        helper(ws, rr, C['lc'], f'=IFERROR(INDEX(wd_name,MATCH({k},wd_kac,0)),"")')
        helper(ws, rr, C['ls'], f'=IFERROR(INDEX(wd_name,MATCH({k},wd_kas,0)),"")')


# ===================================================================================== 销售底稿
XD_KEYS = ['k', 'cus', 'date', 'pos', 'ear', 'inn', 'pool', 'alloc', 'left']
XDc = dict(zip(XD_KEYS, [CL(i + 1) for i in range(len(XD_KEYS))]))


def build_xd(ws, r):
    C = XDc
    hdr(ws, {k: (C[k], k) for k in XD_KEYS}, '销售底稿（隐藏）：销售登记每一行到月末收了多少（先欠先还：客户的钱先冲开账时欠的，再按日期冲最早的销售）')
    for k in range(1, N_XSR + 1):
        rr = D0 + k - 1
        er = R0 + k - 1
        e = lambda key: r.e(XS, XSc, key, er)
        c = lambda key: f'{C[key]}{rr}'
        f = {
            'k': k,
            'cus': f'=N({e("cus_i")})',
            'date': f'=N({e("date_u")})',
            'pos': f'=N({e("pos")})',
            'ear': f'=N({e("ear")})',
            'inn': f'=IF(AND({c("pos")}>0,{c("cus")}>0,{c("date")}<=月末日),1,0)',
            'pool': f'=IF({c("inn")}=1,INDEX(wd_pool,{c("cus")}),0)',
            'alloc': f'=IF({c("inn")}=1,ROUND(MAX(0,MIN({c("pos")},{c("pool")}-{c("ear")})),2),0)',
            'left': f'=IF({c("inn")}=1,ROUND({c("pos")}-{c("alloc")},2),0)',
        }
        for key, v in f.items():
            helper(ws, rr, C[key], v, DATE if key == 'date' else MONEY)
    last = D0 + N_XSR - 1
    for key in XD_KEYS:
        nm(f'xd_{key}', loc(XD, C[key], D0, last))


# ===================================================================================== 资产底稿
AD_KEYS = ['k', 'ok', 'src', 'rd', 'dd', 'cost', 'pu', 'D', 's0', 'last', 'dm', 'R', 'adj', 'dval', 'due0'] + \
          [f'cm{m}' for m in range(13)] + \
          ['ob_me', 'cost_me', 'acc_me', 'pay_me', 'ob_y0', 'cost_y0', 'acc_y0', 'pay_y0', 'cost_e0', 'acc_e0', 'pay_e0',
           'apay_me', 'aprc_me', 'apay_y0', 'aprc_y0', 'apay_e0', 'aprc_e0', 'dep_m', 'dep_y', 'kk']
ADc = dict(zip(AD_KEYS, [CL(i + 1) for i in range(len(AD_KEYS))]))
CM_ROW = 6                         # totals of cm0..cm12


def build_ad(ws, r):
    C = ADc
    hdr(ws, {k: (C[k], k) for k in AD_KEYS}, '资产底稿（隐藏）：每项固定资产开账以后提的折旧（选的年份上年末、1～12 月末），月末、年初、开账时的原值、累计折旧、设备款')
    z = r.zj
    for k in range(1, N_GDR + 1):
        rr = D0 + k - 1
        er = R0 + k - 1
        e = lambda key: r.e(GZ, GDc, key, er)
        c = lambda key: f'{C[key]}{rr}'
        ok = c('ok')
        f = {'k': k, 'ok': f'=N({e("ok")})'}
        for key, ek in (('src', 'src_i'), ('rd', 'rd'), ('dd', 'dd_u'), ('cost', 'cost_u'), ('pu', 'pu'), ('D', 'D'), ('s0', 's0'),
                        ('last', 'last'), ('dm', 'dm'), ('R', 'R'), ('adj', 'adj'), ('due0', 'due0')):
            f[key] = f'=IF({ok}=1,N({e(ek)}),0)'
        f['dval'] = f'=IF(AND({ok}=1,{c("dd")}>0),N({e("dval")}),0)'
        cum = lambda x: cum_after(x, c('D'), c('s0'), c('last'), c('dm'), c('R'), c('adj'))
        for m in range(13):
            f[f'cm{m}'] = f'=IF({ok}=1,{cum(f"(选年*12+{m})")},0)'
        cms = f'{C["cm0"]}{rr}:{C["cm12"]}{rr}'
        cm_me = f'INDEX({cms},选月+1)'
        cm_y0 = f'IF(年初前>=报_开账前,{c("cm0")},0)'
        paid = lambda d: f'SUMIFS({z("af")},{z("asset_i")},{k},{upto(z("date_u"), d)})'
        for p, d, cm in (('me', '月末日', cm_me), ('y0', '年初点', cm_y0)):
            f[f'ob_{p}'] = f'=IF(AND({ok}=1,OR({c("src")}<>2,{c("rd")}<={d}),OR({c("dd")}=0,{c("dd")}>{d})),1,0)'
            f[f'cost_{p}'] = f'={c("ob_" + p)}*{c("cost")}'
            f[f'acc_{p}'] = f'={c("ob_" + p)}*ROUND({c("pu")}+{cm},2)'
            f[f'pay_{p}'] = (f'=IF({ok}=1,ROUND({c("due0")}+IF(AND({c("src")}=2,{c("rd")}<={d}),{c("cost")},0)'
                             f'-IF(AND({c("dd")}>0,{c("dd")}<={d}),{c("dval")},0)-{paid(d)},2),0)')
        f['cost_e0'] = f'=IF(AND({ok}=1,{c("src")}<>2),{c("cost")},0)'
        f['acc_e0'] = f'=IF(AND({ok}=1,{c("src")}<>2),{c("pu")},0)'
        f['pay_e0'] = f'=IF({ok}=1,{c("due0")},0)'
        for p in ('me', 'y0', 'e0'):
            f[f'apay_{p}'] = f'=MAX(0,{c("pay_" + p)})'
            f[f'aprc_{p}'] = f'=MAX(0,-{c("pay_" + p)})'
        f['dep_m'] = f'=ROUND({cm_me}-INDEX({cms},选月),2)'
        f['dep_y'] = f'=ROUND({cm_me}-{c("cm0")},2)'
        f['kk'] = f'={"0" if k == 1 else C["kk"] + str(rr - 1)}+{ok}'
        for key, v in f.items():
            helper(ws, rr, C[key], v, DATE if key in ('rd', 'dd') else MONEY)
    last = D0 + N_GDR - 1
    for key in AD_KEYS:
        nm(f'ad_{key}', loc(AD, C[key], D0, last))
    helper(ws, CM_ROW - 1, 'A', 'cm 合计')
    for m in range(13):
        col_ = C[f'cm{m}']
        helper(ws, CM_ROW, col_, f'=ROUND(SUM({col_}{D0}:{col_}{last}),2)', MONEY)
    nm('ad_cmtot', f"'{AD}'!${C['cm0']}${CM_ROW}:${C['cm12']}${CM_ROW}")


# ===================================================================================== 月度底稿
EXP_ITEMS = [k for k in PL_EXP]                         # 费用可以选的利润表项目
MD_LINES = (['rev_cash', 'rev_credit', 'rev', 'buy_cash', 'buy_credit', 'st_lo', 'st_hi', 'dst', 'mat'] +
            [f'it{k}' for k in range(1, len(PL_ITEMS) + 1)] +
            ['dep', 'gain', 'loss', 'cost', 'gp', 'gpr', 'sales_exp', 'admin_exp', 'fin', 'op', 'oi', 'oe', 'tp', 'tax', 'np',
             'c_buy_cash', 'c_buy_credit'] + [f'c_exp{k}' for k in EXP_ITEMS] +
            ['c_exp_other', 'c_exp', 'c_fa', 'c_refund', 'c_left', 'c_cash_sale', 'c_credit', 'c_paid', 'c_unpaid', 'c_sales', 'c_oi',
             'c_right', 'c_diff', 'c_diff_oi', 'c_pend_in', 'c_pend_out', 'c_rc_cash', 'c_rc_bank', 'c_rc_none', 'c_rc'])
MD_ROW = {k: D0 + i for i, k in enumerate(MD_LINES)}


def md(key, period):
    """the 月度底稿 cell of a line and a period"""
    return f"'{MD}'!${PCOL[period]}${MD_ROW[key]}"


def build_md(ws, r):
    ws['A1'] = '月度底稿（隐藏）：利润表、收支对比的每一行 × 本月、本年、1～12 月、开账以来、年前（开账到上年末）；第 5 行起、第 6 行止（起是前一天）'
    x, j_, z, g_, k_ = r.xs, r.jh, r.zj, r.gd, r.kc
    helper(ws, 5, 'A', '起（不含）')
    helper(ws, 6, 'A', '止')
    for p, col_ in PCOL.items():
        head(ws, D0 - 1, col_, p, helper=True)
        if p == '本月':
            lo, hi = '月初前', '月末日'
        elif p == '本年':
            lo, hi = '年初前', '月末日'
        elif p == '开账以来':
            lo, hi = '报_开账前', '月末日'
        elif p == '年前':
            lo, hi = '报_开账前', 'MAX(年初前,报_开账前)'
        else:
            m = int(p[:-1])
            lo, hi = f'DATE(选年,{m},0)', f'DATE(选年,{m + 1},0)'
        helper(ws, 5, col_, '=' + lo, DATE)
        helper(ws, 6, col_, '=' + hi, DATE)
    head(ws, D0 - 1, 'A', 'line', helper=True)
    head(ws, D0 - 1, 'B', '说明', helper=True)
    pi = {n: i + 1 for i, (n, _g) in enumerate(PL_ITEMS)}
    kkey = k_('key')
    stock = lambda d: (f'IF(_xlfn.MAXIFS({kkey},{kkey},"<="&(YEAR({d})*100+MONTH({d})))=0,报_期初库存,'
                       f'SUMIFS({k_("amt")},{kkey},_xlfn.MAXIFS({kkey},{kkey},"<="&(YEAR({d})*100+MONTH({d})))))')
    for p, col_ in PCOL.items():
        lo, hi = f'{col_}$5', f'{col_}$6'
        P = lambda rg: per(rg, lo, hi)
        v = lambda key: f'{col_}{MD_ROW[key]}'
        sm = lambda keys: '+'.join(v(k) for k in keys)
        f = {
            'rev_cash': f'ROUND(SUMIFS({z("rev")},{P(z("date_u"))}),2)',
            'rev_credit': f'ROUND(SUMIFS({x("amt_u")},{P(x("date_u"))}),2)',
            'rev': f'{v("rev_cash")}+{v("rev_credit")}',
            'buy_cash': f'ROUND(SUMIFS({z("buy")},{P(z("date_u"))}),2)',
            'buy_credit': f'ROUND(SUMIFS({j_("amt_u")},{P(j_("date_u"))}),2)',
            'st_lo': stock(lo),
            'st_hi': stock(hi),
            'dst': f'ROUND({v("st_hi")}-{v("st_lo")},2)',
            'mat': f'ROUND({v("buy_cash")}+{v("buy_credit")}-{v("dst")},2)',
        }
        for k in range(1, len(PL_ITEMS) + 1):
            f[f'it{k}'] = f'ROUND(SUMIFS({z("plv")},{z("pli")},{k},{P(z("date_u"))}),2)'
        if p == '本月':
            dep = 'INDEX(ad_cmtot,选月+1)-INDEX(ad_cmtot,选月)'
        elif p == '本年':
            dep = 'INDEX(ad_cmtot,选月+1)-INDEX(ad_cmtot,1)'
        elif p == '开账以来':
            dep = 'INDEX(ad_cmtot,选月+1)'
        elif p == '年前':
            dep = 'INDEX(ad_cmtot,1)'
        else:
            m = int(p[:-1])
            dep = f'INDEX(ad_cmtot,{m + 1})-INDEX(ad_cmtot,{m})'
        f['dep'] = f'ROUND({dep},2)'
        f['gain'] = f'ROUND(SUMIFS({g_("gain")},{g_("gain")},">0",{P(g_("dd_u"))}),2)'
        f['loss'] = f'ROUND(-SUMIFS({g_("gain")},{g_("gain")},"<0",{P(g_("dd_u"))}),2)'
        it = lambda n: v(f'it{pi[n]}')
        f.update({
            'cost': f'{v("mat")}+{it("人工（工资）")}+{it("安装外包")}+{it("其他成本")}',
            'gp': f'{v("rev")}-{v("cost")}',
            'gpr': f'IF(ABS({v("rev")})<0.005,"",{v("gp")}/{v("rev")})',
            'sales_exp': f'{it("运费物流")}+{it("销售返利")}+{it("广告宣传")}',
            'admin_exp': '+'.join(it(n) for n in ('伙食生活', '房租', '水电', '通讯网费', '办公', '招待', '差旅交通', '维修', '证照税费',
                                                  '其他管理费用')) + f'+{v("dep")}',
            'fin': it('财务费用'),
            'op': f'{v("gp")}-{v("sales_exp")}-{v("admin_exp")}-{v("fin")}',
            'oi': f'-{it("卖废料")}-{it("其他收入")}+{v("gain")}',
            'oe': f'{it("营业外支出")}+{v("loss")}',
            'tp': f'{v("op")}+{v("oi")}-{v("oe")}',
            'tax': it('所得税费用'),
            'np': f'{v("tp")}-{v("tax")}',
            'c_buy_cash': f'ROUND(SUMIFS({z("cmp")},{z("dbk")},{DB["进货"]},{P(z("date_u"))}),2)',
            'c_buy_credit': v('buy_credit'),
        })
        for k in EXP_ITEMS:
            f[f'c_exp{k}'] = f'ROUND(SUMIFS({z("cmp")},{z("dbk")},{DB["支出"]},{z("pli")},{k},{P(z("date_u"))}),2)'
        f.update({
            'c_exp_other': f'ROUND(SUMIFS({z("cmp")},{z("dbk")},{DB["支出"]},{P(z("date_u"))})-({sm(f"c_exp{k}" for k in EXP_ITEMS)}),2)',
            'c_exp': f'{sm(f"c_exp{k}" for k in EXP_ITEMS)}+{v("c_exp_other")}',
            'c_fa': (f'IF(报_设备原值=1,ROUND(SUMIFS({g_("cnew")},{P(g_("rd"))}),2),'
                     f'ROUND(SUMIFS({z("cmp")},{z("dbk")},{DB["设备"]},{P(z("date_u"))}),2))'),
            'c_refund': f'ROUND(SUMIFS({z("refd")},{P(z("date_u"))})+SUMIFS({x("neg")},{P(x("date_u"))}),2)',
            'c_left': f'{v("c_buy_cash")}+{v("c_buy_credit")}+{v("c_exp")}+{v("c_fa")}+{v("c_refund")}',
            'c_cash_sale': f'ROUND(SUMIFS({z("revg")},{P(z("date_u"))}),2)',
            'c_credit': f'ROUND(SUMIFS({x("pos")},{P(x("date_u"))}),2)',
            'c_paid': f'ROUND(SUMIFS(xd_alloc,{P("xd_date")}),2)',
            'c_unpaid': f'ROUND({v("c_credit")}-{v("c_paid")},2)',
            'c_sales': f'{v("c_cash_sale")}+{v("c_credit")}',
            'c_oi': f'ROUND(SUMIFS({z("cmp")},{z("dbk")},{DB["其他收入"]},{P(z("date_u"))}),2)',
            'c_right': f'{v("c_sales")}+IF(报_其他算进=1,{v("c_oi")},0)',
            'c_diff': f'ROUND({v("c_right")}-{v("c_left")},2)',
            'c_diff_oi': f'ROUND({v("c_sales")}+{v("c_oi")}-{v("c_left")},2)',
            'c_pend_in': f'ROUND(SUMIFS({z("pend")},{z("pend")},">0",{P(z("date_u"))}),2)',
            'c_pend_out': f'ROUND(-SUMIFS({z("pend")},{z("pend")},"<0",{P(z("date_u"))}),2)',
            'c_rc_cash': f'ROUND(SUMIFS({z("crc")},{z("way_i")},1,{P(z("date_u"))}),2)',
            'c_rc_bank': f'ROUND(SUMIFS({z("crc")},{z("way_i")},2,{P(z("date_u"))}),2)',
            'c_rc_none': f'ROUND(SUMIFS({z("crc")},{z("way_i")},0,{P(z("date_u"))}),2)',
            'c_rc': f'{v("c_rc_cash")}+{v("c_rc_bank")}+{v("c_rc_none")}',
        })
        for key, body in f.items():
            helper(ws, MD_ROW[key], col_, '=' + body, PCT if key == 'gpr' else MONEY)
    for key, row in MD_ROW.items():
        helper(ws, row, 'A', key)
    for p, col_ in PCOL.items():
        nm(f'md_{"m" if p == "本月" else "y" if p == "本年" else "all" if p == "开账以来" else "pre" if p == "年前" else "p" + p[:-1]}_np',
           f"'{MD}'!${col_}${MD_ROW['np']}")
