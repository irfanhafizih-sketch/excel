"""A102 A公司 report book, hidden 底稿 sheets (as of the 首页 年／月).
月度底稿: row 0 = from 开账 to the day before 年初, rows 1..12 = the months of the 首页 year: every line of the 利润表, the
          production totals and the 月末库存 of each 成本要素 at the start and the end of the row.
客户底稿 / 供应商底稿: one row per customer / supplier: 年初、月初、月末 balances, this month / this year, aging (all of this party's
          money against everything due, oldest first), 未开票, 原石结存, list flags + running counts (k-th listed = MATCH(k, 累计, 0)).
资产底稿: one row per 固定资产: depreciation taken after 开账 up to the end of each month of the 首页 year (A0 = the December before),
          on the books at 月末 / 年初.
员工底稿: one row per employee: 工资 of the 首页 month and year.
结算底稿: the rows on the 加工结算单 (key = date×100000 + source offset + row; 生产日报 0, 收入调整 10000, 资金台帐 20000)."""
from rbase102a import *
from calc102a import acc_after

JD_OFF = {'sc': 0, 'tz': 10000, 'zj': 20000}
assert N_SC < 10000 and N_TZ < 10000 and 20000 + N_ZJ < 100000

YD_COLS = ([('m', '月'), ('d0', '起'), ('d1', '止'), ('rev', '加工收入'), ('adj', '加工收入调整'), ('oi', '其他业务收入'), ('sales', '营业收入')]
           + [(f'e{k}', e) for k, e in enumerate(ELEM, 1)]
           + [('cogs', '营业成本'), ('gross', '毛利'), ('wage1', '工资·生产'), ('wage2', '工资·管理'), ('dep1', '折旧·生产'),
              ('dep2', '折旧·管理'), ('admin', '管理费用'), ('sell', '销售费用'), ('fin', '财务费用'), ('taxs', '税金及附加'),
              ('op', '营业利润'), ('nin', '营业外收入'), ('nout', '营业外支出'), ('disp', '资产处置损益'), ('pbt', '利润总额'),
              ('it', '所得税'), ('net', '净利润'), ('stone', '原石进场'), ('feed', '投料'), ('out', '产量合计')]
           + [(f'o{k}', f'产品{k}') for k in range(1, NP + 1)]
           + [('hours', '运行小时'), ('down', '停机小时'), ('kwh', '用电'), ('oil', '柴油'), ('recv', '收客户款'), ('paid', '付供应商款'),
              ('decl', '宣告分红')]
           + [(f'sa{k}', f'止日库存{k}') for k in KC_IDX] + [(f'sb{k}', f'起前库存{k}') for k in KC_IDX])
YDc = cols_of(YD_COLS)
YD_N = 13


def build_yd(ws, r):
    C = YDc
    ws['A1'] = '月度底稿（隐藏）：第一行＝开账到首页年份年初前一天，下面 12 行＝首页年份每个月；利润表、生产统计、单位成本都从这里取'
    for k, h in YD_COLS:
        head(ws, 5, C[k], h, helper=True)
    zj, cg = r.zj, r.cg
    for n_ in range(YD_N):
        rr = D0 + n_
        c = lambda k: f'{C[k]}{rr}'
        d0, d1 = c('d0'), c('d1')
        P = lambda rng: per(rng, d0, d1)
        zpl = lambda code: f'-SUMIFS({zj("net")},{zj("pl")},{code},{P(zj("date_u"))})'
        cpl = lambda code: f'SUMIFS({cg("amt_u")},{cg("pl")},{code},{P(cg("date_u"))})'
        sc = lambda k: f'SUMIFS({r.sc(k)},{r.sc("ok")},1,{P(r.sc("date_u"))})'
        f = {
            'm': n_,
            'd0': '=开账日期' if n_ == 0 else f'=MAX(开账日期,DATE(选年,{n_},1))',
            'd1': '=年初-1' if n_ == 0 else f'=DATE(选年,{n_ + 1},0)',
            'rev': f'=SUMIFS({r.sc("fee_u")},{P(r.sc("date_u"))})',
            'adj': f'=SUMIFS({r.tz("amt_u")},{r.tz("bad")},0,{P(r.tz("date_u"))})',
            'oi': f'=SUMIFS({zj("net")},{zj("pl")},21,{P(zj("date_u"))})',
            'sales': f'={c("rev")}+{c("adj")}+{c("oi")}',
            'wage1': f'=SUMIFS({r.gz("cost")},{r.gz("line_i")},1,{P(r.gz("mu"))})',
            'wage2': f'=SUMIFS({r.gz("cost")},{r.gz("line_i")},2,{P(r.gz("mu"))})',
            'dep1': '=SUMIFS(ad_A0,ad_line,1)' if n_ == 0 else
                    f'=IF(DATE(选年,{n_},1)>计提到,0,SUMIFS(ad_A{n_},ad_line,1)-SUMIFS(ad_A{n_ - 1},ad_line,1))',
            'dep2': '=SUMIFS(ad_A0,ad_line,2)' if n_ == 0 else
                    f'=IF(DATE(选年,{n_},1)>计提到,0,SUMIFS(ad_A{n_},ad_line,2)-SUMIFS(ad_A{n_ - 1},ad_line,2))',
        }
        for k in range(1, len(ELEM) + 1):
            e = f'{zpl(k)}+{cpl(k)}'
            if k in KC_IDX:
                e += f'-IF({d1}<{d0},0,{c("sa" + str(k))}-{c("sb" + str(k))})'
                f[f'sa{k}'] = '=' + stock_at(r, k, d1)
                f[f'sb{k}'] = '=' + stock_at(r, k, f'({d0}-1)')
            if k == 1:
                e += f'+{c("wage1")}'
            if k == 8:
                e += f'+{c("dep1")}'
            f[f'e{k}'] = '=' + e
        f.update({
            'cogs': '=' + '+'.join(c(f'e{k}') for k in range(1, len(ELEM) + 1)),
            'gross': f'={c("sales")}-{c("cogs")}',
            'admin': f'={zpl(11)}+{cpl(11)}+{c("wage2")}+{c("dep2")}',
            'sell': f'={zpl(12)}+{cpl(12)}',
            'fin': f'={zpl(13)}+{cpl(13)}-SUMIFS({zj("net")},{zj("pl")},23,{P(zj("date_u"))})',
            'taxs': f'={zpl(14)}+{cpl(14)}',
            'op': f'={c("gross")}-{c("admin")}-{c("sell")}-{c("fin")}-{c("taxs")}',
            'nin': f'=SUMIFS({zj("net")},{zj("pl")},22,{P(zj("date_u"))})',
            'nout': f'={zpl(15)}+{cpl(15)}-SUMIFS({r.tz("amt_u")},{r.tz("bad")},1,{P(r.tz("date_u"))})',
            'disp': f'=SUMIFS({r.zc("dg")},{P(r.zc("dd"))})',
            'pbt': f'={c("op")}+{c("nin")}-{c("nout")}+{c("disp")}',
            'it': f'={zpl(16)}+{cpl(16)}',
            'net': f'={c("pbt")}-{c("it")}',
            'stone': '=' + sc('recv'), 'feed': '=' + sc('feed'), 'out': '=' + sc('qsum'),
            'hours': '=' + sc('hours'), 'down': '=' + sc('down'), 'kwh': '=' + sc('kwh'), 'oil': '=' + sc('oil'),
            'recv': f'=SUMIFS({zj("recv")},{P(zj("date_u"))})',
            'paid': f'=SUMIFS({zj("paid")},{P(zj("date_u"))})',
            'decl': f'=SUMIFS({r.fh("amt_u")},{P(r.fh("date_u"))})',
        })
        for k, q in enumerate(QK, 1):
            f[f'o{k}'] = '=' + sc(q)
        for k, v in f.items():
            helper(ws, rr, C[k], v, INT if k == 'm' else DATE if k in ('d0', 'd1') else MONEY)
    for k, _ in YD_COLS:
        nm(f'yd_{k}', loc(ws.title, C[k], D0, D0 + YD_N - 1))


# ---------------------------------------------------------------- 客户底稿
KD_COLS = [('i', '序'), ('name', '名称'), ('open', '期初'), ('term', '账期'), ('need', '要票'), ('inv0', '期初未开票'), ('stone0', '期初原石'),
           ('contact', '联系人'),
           ('f_y0', '加工费·年初'), ('f_m0', '加工费·月初前'), ('f_m1', '加工费·月末'), ('a_y0', '调整·年初'), ('a_m0', '调整·月初前'),
           ('a_m1', '调整·月末'), ('an_y0', '调整(不含坏账)·年初'), ('an_m1', '调整(不含坏账)·月末'),
           ('r_y0', '收款·年初'), ('r_m0', '收款·月初前'), ('r_m1', '收款·月末'),
           ('bal_y0', '年初应收'), ('bal_m0', '月初应收'), ('bal_m1', '月末应收'),
           ('fee_m', '本月加工费'), ('adj_m', '本月调整'), ('rcv_m', '本月收款'), ('fee_y', '本年加工费'), ('adj_y', '本年调整'),
           ('rcv_y', '本年收款'), ('feed_m', '本月投料'), ('out_m', '本月产量'), ('stone_m', '本月进场'), ('feed_y', '本年投料'),
           ('out_y', '本年产量'), ('stone_y', '本年进场'), ('stone_m1', '月末原石结存'),
           ('x0', '到期·月末'), ('x3', '到期·3'), ('x6', '到期·6'), ('x12', '到期·12'),
           ('u0', '逾期'), ('u3', '逾期3'), ('u6', '逾期6'), ('u12', '逾期12'), ('nd', '未到期'),
           ('v_y0', '已开票·年初'), ('v_m1', '已开票·月末'), ('ni_y0', '年初未开票'), ('need_y', '本年应开票'), ('inv_y', '本年已开票'),
           ('ni_m1', '月末未开票'), ('last', '最近收款'),
           ('act', '列对账'), ('k', '累计·对账'), ('act_i', '列发票'), ('k_i', '累计·发票'), ('act_p', '列本月生产'), ('k_p', '累计·生产'),
           ('ka', '累计·名称'), ('dd', '下拉')]
KDc = cols_of(KD_COLS)
KD_TEXT = {'name', 'contact', 'dd'}
KD_INT = {'i', 'term', 'need', 'act', 'k', 'act_i', 'k_i', 'act_p', 'k_p', 'ka'}
KD_DATE = {'last'}


def aging(cuts, due_sum, open_, term, got):
    """overdue amounts at each cut: everything due by then (opening balance due EOMONTH(开账−1, 账期)) minus all the money"""
    out = {}
    for tag, x in cuts.items():
        out['x' + tag] = f'=IF(EOMONTH(开账日期-1,{term})<={x},{open_},0)+{due_sum(x)}'
        out['u' + tag] = f'=ROUND(MAX(0,{{x{tag}}}-{got}),2)'
    return out


CUTS = {'0': '月末', '3': 'EDATE(月末,-3)', '6': 'EDATE(月末,-6)', '12': 'EDATE(月末,-12)'}


def build_kd(ws, r):
    C = KDc
    ws['A1'] = '客户底稿（隐藏）：每个客户一行；年初＝首页年份年初前一天（不早于开账前一天），月份看首页'
    for k, h in KD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_KH - 1
    sc, tz, zj, xx = r.sc, r.tz, r.zj, r.xx
    for i in range(1, N_KH + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        x = lambda k: f'INDEX({r.kh(k)},{i})'
        fee = lambda d: f'SUMIFS({sc("fee_u")},{sc("cus_i")},{i},{upto(sc("date_u"), d)})'
        adj = lambda d: f'SUMIFS({tz("amt_u")},{tz("cus_i")},{i},{upto(tz("date_u"), d)})'
        adjn = lambda d: f'SUMIFS({tz("amt_u")},{tz("cus_i")},{i},{tz("bad")},0,{upto(tz("date_u"), d)})'
        got = lambda d: f'SUMIFS({zj("recv")},{zj("cus_i")},{i},{upto(zj("date_u"), d)})'
        inv = lambda d: f'SUMIFS({xx("total")},{xx("party_i")},{i},{xx("use")},1,{upto(xx("date_u"), d)})'
        ton = lambda k, lo, hi: f'SUMIFS({sc(k)},{sc("cus_i")},{i},{sc("ok")},1,{per(sc("date_u"), lo, hi)})'
        f = {
            'i': i,
            'name': f'={tr(x("name"))}',
            'open': f'=N({x("open")})', 'term': f'=N({x("term_u")})', 'need': f'=N({x("need_u")})', 'inv0': f'=N({x("inv0")})',
            'stone0': f'=N({x("stone0")})', 'contact': f'={tr(x("contact"))}',
            'f_y0': '=' + fee('年初日'), 'f_m0': '=' + fee('(月初-1)'), 'f_m1': '=' + fee('月末'),
            'a_y0': '=' + adj('年初日'), 'a_m0': '=' + adj('(月初-1)'), 'a_m1': '=' + adj('月末'),
            'an_y0': '=' + adjn('年初日'), 'an_m1': '=' + adjn('月末'),
            'r_y0': '=' + got('年初日'), 'r_m0': '=' + got('(月初-1)'), 'r_m1': '=' + got('月末'),
            'bal_y0': f'=ROUND({c("open")}+{c("f_y0")}+{c("a_y0")}-{c("r_y0")},2)',
            'bal_m0': f'=ROUND({c("open")}+{c("f_m0")}+{c("a_m0")}-{c("r_m0")},2)',
            'bal_m1': f'=ROUND({c("open")}+{c("f_m1")}+{c("a_m1")}-{c("r_m1")},2)',
            'fee_m': f'={c("f_m1")}-{c("f_m0")}', 'adj_m': f'={c("a_m1")}-{c("a_m0")}', 'rcv_m': f'={c("r_m1")}-{c("r_m0")}',
            'fee_y': f'={c("f_m1")}-{c("f_y0")}', 'adj_y': f'={c("a_m1")}-{c("a_y0")}', 'rcv_y': f'={c("r_m1")}-{c("r_y0")}',
            'feed_m': '=' + ton('feed', '月初', '月末'), 'out_m': '=' + ton('qsum', '月初', '月末'), 'stone_m': '=' + ton('recv', '月初', '月末'),
            'feed_y': '=' + ton('feed', '(年初日+1)', '月末'), 'out_y': '=' + ton('qsum', '(年初日+1)', '月末'),
            'stone_y': '=' + ton('recv', '(年初日+1)', '月末'),
            'stone_m1': (f'=ROUND({c("stone0")}+SUMIFS({sc("recv")},{sc("cus_i")},{i},{sc("ok")},1,{upto(sc("date_u"), "月末")})'
                         f'-SUMIFS({sc("feed")},{sc("cus_i")},{i},{sc("ok")},1,{upto(sc("date_u"), "月末")}),2)'),
        }
        due = lambda xx_: (f'SUMIFS({sc("fee_u")},{sc("cus_i")},{i},{upto(sc("due"), xx_)})'
                           f'+SUMIFS({tz("amt_u")},{tz("cus_i")},{i},{upto(tz("due"), xx_)})')
        for k, v in aging(CUTS, due, c('open'), c('term'), c('r_m1')).items():
            f[k] = v.replace('{x0}', c('x0')).replace('{x3}', c('x3')).replace('{x6}', c('x6')).replace('{x12}', c('x12'))
        f.update({
            'nd': f'=ROUND(MAX(0,{c("bal_m1")}-{c("u0")}),2)',
            'v_y0': '=' + inv('年初日'), 'v_m1': '=' + inv('月末'),
            'ni_y0': f'=ROUND({c("inv0")}+IF({c("need")}=1,{c("f_y0")}+{c("an_y0")},0)-{c("v_y0")},2)',
            'need_y': f'=IF({c("need")}=1,ROUND({c("f_m1")}-{c("f_y0")}+{c("an_m1")}-{c("an_y0")},2),0)',
            'inv_y': f'=ROUND({c("v_m1")}-{c("v_y0")},2)',
            'ni_m1': f'=ROUND({c("ni_y0")}+{c("need_y")}-{c("inv_y")},2)',
            'last': f'=_xlfn.MAXIFS({zj("date_u")},{zj("cus_i")},{i},{zj("ct")},{CT["收客户款"]},{upto(zj("date_u"), "月末")})',
            'act': (f'=IF(AND({c("name")}<>"",OR(ABS({c("bal_m0")})>0.005,ABS({c("bal_m1")})>0.005,ABS({c("fee_y")})>0.005,'
                    f'ABS({c("rcv_y")})>0.005,ABS({c("adj_y")})>0.005,ABS({c("stone_m1")})>0.005,{c("feed_y")}<>0,{c("out_y")}<>0)),1,0)'),
            'act_i': (f'=IF(AND({c("name")}<>"",OR(ABS({c("ni_y0")})>0.005,ABS({c("need_y")})>0.005,ABS({c("inv_y")})>0.005,'
                      f'ABS({c("ni_m1")})>0.005)),1,0)'),
            'act_p': (f'=IF(AND({c("name")}<>"",OR({c("feed_m")}<>0,{c("out_m")}<>0,{c("stone_m")}<>0,ABS({c("fee_m")})>0.005)),1,0)'),
        })
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        f['k'] = f'={prev("k")}+{c("act")}'
        f['k_i'] = f'={prev("k_i")}+{c("act_i")}'
        f['k_p'] = f'={prev("k_p")}+{c("act_p")}'
        f['ka'] = f'={prev("ka")}+IF({c("name")}<>"",1,0)'
        f['dd'] = f'=IFERROR(INDEX(${C["name"]}${D0}:${C["name"]}${last},MATCH({i},${C["ka"]}${D0}:${C["ka"]}${last},0))&"","")'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in KD_TEXT else INT if k in KD_INT else DATE if k in KD_DATE else MONEY)
    for k, _ in KD_COLS:
        nm(f'kd_{k}', loc(ws.title, C[k], D0, last))
    nm('kd_list', f"OFFSET('{ws.title}'!${C['dd']}${D0},0,0,MAX(1,MAX('{ws.title}'!${C['ka']}${D0}:${C['ka']}${last})),1)")
    widths(ws, {C['name']: 16})


# ---------------------------------------------------------------- 供应商底稿
GYD_COLS = [('i', '序'), ('name', '名称'), ('open', '期初'), ('term', '账期'), ('need', '要票'), ('inv0', '期初未收票'), ('contact', '联系人'),
            ('p_y0', '采购·年初'), ('p_m0', '采购·月初前'), ('p_m1', '采购·月末'), ('y_y0', '付款·年初'), ('y_m0', '付款·月初前'),
            ('y_m1', '付款·月末'),
            ('bal_y0', '年初应付'), ('bal_m0', '月初应付'), ('bal_m1', '月末应付'), ('buy_m', '本月采购'), ('pay_m', '本月付款'),
            ('buy_y', '本年采购'), ('pay_y', '本年付款'),
            ('x0', '到期·月末'), ('x3', '到期·3'), ('x6', '到期·6'), ('x12', '到期·12'),
            ('u0', '到期没付'), ('u3', '到期3'), ('u6', '到期6'), ('u12', '到期12'), ('nd', '未到期'),
            ('n_y0', '要票·年初'), ('n_m1', '要票·月末'), ('v_y0', '已收票·年初'), ('v_m1', '已收票·月末'),
            ('ni_y0', '年初未收票'), ('need_y', '本年应收票'), ('inv_y', '本年已收票'), ('ni_m1', '月末未收票'), ('last', '最近付款'),
            ('act', '列'), ('k', '累计'), ('act_i', '列发票'), ('k_i', '累计·发票')]
GYDc = cols_of(GYD_COLS)


def build_gyd(ws, r):
    C = GYDc
    ws['A1'] = '供应商底稿（隐藏）：每个供应商一行（采购费用登记＋开账后买的设备记应付的）；月份看首页'
    for k, h in GYD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_GY - 1
    cg, zc, zj, jx = r.cg, r.zc, r.zj, r.jx
    for i in range(1, N_GY + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        x = lambda k: f'INDEX({r.gy(k)},{i})'
        buy = lambda d: (f'SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{upto(cg("date_u"), d)})'
                         f'+SUMIFS({zc("ap_u")},{zc("sup_i")},{i},{upto(zc("bdate"), d)})')
        pay = lambda d: f'SUMIFS({zj("paid")},{zj("sup_i")},{i},{upto(zj("date_u"), d)})'
        need = lambda d: (f'SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{cg("need_u")},1,{upto(cg("date_u"), d)})'
                          f'+IF({c("need")}=1,SUMIFS({zc("ap_u")},{zc("sup_i")},{i},{upto(zc("bdate"), d)}),0)')
        inv = lambda d: f'SUMIFS({jx("total")},{jx("party_i")},{i},{jx("use")},1,{upto(jx("date_u"), d)})'
        f = {
            'i': i,
            'name': f'={tr(x("name"))}',
            'open': f'=N({x("open")})', 'term': f'=N({x("term_u")})', 'need': f'=N({x("need_u")})', 'inv0': f'=N({x("inv0")})',
            'contact': f'={tr(x("contact"))}',
            'p_y0': '=' + buy('年初日'), 'p_m0': '=' + buy('(月初-1)'), 'p_m1': '=' + buy('月末'),
            'y_y0': '=' + pay('年初日'), 'y_m0': '=' + pay('(月初-1)'), 'y_m1': '=' + pay('月末'),
            'bal_y0': f'=ROUND({c("open")}+{c("p_y0")}-{c("y_y0")},2)',
            'bal_m0': f'=ROUND({c("open")}+{c("p_m0")}-{c("y_m0")},2)',
            'bal_m1': f'=ROUND({c("open")}+{c("p_m1")}-{c("y_m1")},2)',
            'buy_m': f'={c("p_m1")}-{c("p_m0")}', 'pay_m': f'={c("y_m1")}-{c("y_m0")}',
            'buy_y': f'={c("p_m1")}-{c("p_y0")}', 'pay_y': f'={c("y_m1")}-{c("y_y0")}',
        }
        due = lambda xx_: (f'SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{upto(cg("due"), xx_)})'
                           f'+SUMIFS({zc("ap_u")},{zc("sup_i")},{i},{upto(zc("due"), xx_)})')
        for k, v in aging(CUTS, due, c('open'), c('term'), c('y_m1')).items():
            f[k] = v.replace('{x0}', c('x0')).replace('{x3}', c('x3')).replace('{x6}', c('x6')).replace('{x12}', c('x12'))
        f.update({
            'nd': f'=ROUND(MAX(0,{c("bal_m1")}-{c("u0")}),2)',
            'n_y0': '=' + need('年初日'), 'n_m1': '=' + need('月末'), 'v_y0': '=' + inv('年初日'), 'v_m1': '=' + inv('月末'),
            'ni_y0': f'=ROUND({c("inv0")}+{c("n_y0")}-{c("v_y0")},2)',
            'need_y': f'=ROUND({c("n_m1")}-{c("n_y0")},2)',
            'inv_y': f'=ROUND({c("v_m1")}-{c("v_y0")},2)',
            'ni_m1': f'=ROUND({c("ni_y0")}+{c("need_y")}-{c("inv_y")},2)',
            'last': f'=_xlfn.MAXIFS({zj("date_u")},{zj("sup_i")},{i},{zj("ct")},{CT["付供应商款"]},{upto(zj("date_u"), "月末")})',
            'act': (f'=IF(AND({c("name")}<>"",OR(ABS({c("bal_m0")})>0.005,ABS({c("bal_m1")})>0.005,ABS({c("buy_y")})>0.005,'
                    f'ABS({c("pay_y")})>0.005)),1,0)'),
            'act_i': (f'=IF(AND({c("name")}<>"",OR(ABS({c("ni_y0")})>0.005,ABS({c("need_y")})>0.005,ABS({c("inv_y")})>0.005,'
                      f'ABS({c("ni_m1")})>0.005)),1,0)'),
        })
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        f['k'] = f'={prev("k")}+{c("act")}'
        f['k_i'] = f'={prev("k_i")}+{c("act_i")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in ('name', 'contact') else INT if k in ('i', 'term', 'need', 'act', 'k', 'act_i', 'k_i')
                   else DATE if k == 'last' else MONEY)
    for k, _ in GYD_COLS:
        nm(f'gyd_{k}', loc(ws.title, C[k], D0, last))
    widths(ws, {C['name']: 16})


# ---------------------------------------------------------------- 资产底稿
AD_COLS = ([('i', '序'), ('ok', '有效'), ('no', '编号'), ('name', '名称'), ('cat', '类别'), ('bdate', '购置日期'), ('dd', '处置日'),
            ('cost', '原值'), ('years', '年限'), ('line', '计入码'), ('md', '月折旧额'), ('capv', '可提总额'), ('pre', '开账前已提'),
            ('f', '起提月序'), ('nm', '要提月数'), ('rem', '开账后要提'), ('E', '止提月序')]
           + [(f'A{m}', f'到{m}月末已提' if m else '到上年末已提') for m in range(13)]
           + [('acc_m1', '累计折旧（月末）'), ('acc_y0', '累计折旧（年初）'), ('in_m1', '月末在册'), ('in_y0', '年初在册'),
              ('cost_m1', '原值（月末在册）'), ('cost_y0', '原值（年初在册）'), ('accm1', '累计（月末在册）'), ('accy0', '累计（年初在册）'),
              ('dep_m', '本月折旧'), ('dep_y', '本年折旧'), ('state', '状态'), ('act', '列'), ('k', '累计')])
ADc = cols_of(AD_COLS)
AD_TEXT = {'no', 'name', 'cat', 'state'}
AD_INT = {'i', 'ok', 'line', 'f', 'nm', 'E', 'in_m1', 'in_y0', 'act', 'k', 'years'}
AD_DATE = {'bdate', 'dd'}


def build_ad(ws, r):
    C = ADc
    ws['A1'] = '资产底稿（隐藏）：每台固定资产一行；A0～A12＝开账以后提到首页年份上年末、1～12 月末的折旧'
    for k, h in AD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_ZC - 1
    for i in range(1, N_ZC + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        x = lambda k: f'INDEX({r.zc(k)},{i})'
        ok = c('ok')
        f = {
            'i': i, 'ok': f'=N({x("ok")})',
            'no': f'=IF({ok}=0,"",{tr(x("no"))})', 'name': f'=IF({ok}=0,"",{tr(x("name"))})', 'cat': f'=IF({ok}=0,"",{tr(x("cat"))})',
            'bdate': f'=IF({ok}=0,0,INT(N({x("bdate")})))', 'dd': f'=IF({ok}=0,0,N({x("dd")}))',
            'cost': f'=N({x("cost_u")})', 'years': f'=IF({ok}=0,0,N({x("years")}))', 'line': f'=IF({ok}=0,0,N({x("line_i")}))',
            'md': f'=IF({ok}=0,0,N({x("md")}))', 'capv': f'=N({x("capv")})', 'pre': f'=N({x("pre_u")})', 'f': f'=N({x("f")})',
            'nm': f'=N({x("nm")})', 'rem': f'=N({x("rem")})', 'E': f'=N({x("E")})',
        }
        for m in range(13):
            f[f'A{m}'] = '=' + acc_after(f'(选年*12+{m})', c('md'), c('f'), c('nm'), c('rem'), c('E'))
        am = f'CHOOSE(选月,{",".join(c(f"A{m}") for m in range(1, 13))})'
        amp = f'CHOOSE(选月,{",".join(c(f"A{m}") for m in range(0, 12))})'
        dd = c('dd')
        f.update({
            'acc_m1': f'=ROUND({c("pre")}+{am},2)',
            'acc_y0': f'=ROUND({c("pre")}+{c("A0")},2)',
            'in_m1': f'=IF(AND({ok}=1,{c("bdate")}<=月末,OR({dd}=0,{dd}>月末)),1,0)',
            'in_y0': f'=IF(AND({ok}=1,{c("bdate")}<=年初日,OR({dd}=0,{dd}>年初日)),1,0)',
            'cost_m1': f'={c("cost")}*{c("in_m1")}', 'cost_y0': f'={c("cost")}*{c("in_y0")}',
            'accm1': f'={c("acc_m1")}*{c("in_m1")}', 'accy0': f'={c("acc_y0")}*{c("in_y0")}',
            'dep_m': f'=ROUND({am}-{amp},2)',
            'dep_y': f'=ROUND({am}-{c("A0")},2)',
            'state': (f'=IF({ok}=0,"",IF({c("bdate")}>月末,"还没买",IF(AND({dd}>0,{dd}<=月末),"已处置",IF({c("acc_m1")}>={c("capv")}-0.005,'
                      f'"已提足","在用"))))'),
            'act': f'=IF(AND({ok}=1,{c("bdate")}<=月末,OR({dd}=0,{dd}>=年初)),1,0)',
        })
        f['k'] = f'={"0" if i == 1 else C["k"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in AD_TEXT else INT if k in AD_INT else DATE if k in AD_DATE else MONEY)
    for k, _ in AD_COLS:
        nm(f'ad_{k}', loc(ws.title, C[k], D0, last))
    widths(ws, {C['name']: 16})


# ---------------------------------------------------------------- 员工底稿
ED_COLS = [('i', '序'), ('name', '姓名'), ('post', '岗位'), ('line', '计入'), ('days_m', '本月出勤'), ('gross_m', '本月应发'),
           ('socp_m', '本月个人社保'), ('tax_m', '本月个税'), ('net_m', '本月实发'), ('socc_m', '本月公司社保'), ('gross_y', '本年应发'),
           ('net_y', '本年实发'), ('cost_y', '本年工资费用'), ('n_y', '本年月数'), ('act', '列'), ('k', '累计')]
EDc = cols_of(ED_COLS)


def build_ed(ws, r):
    C = EDc
    ws['A1'] = '员工底稿（隐藏）：每个员工一行，首页选的月份和年份（1 月到选的月份）的工资'
    for k, h in ED_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_YG - 1
    gz = r.gz
    for i in range(1, N_YG + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        x = lambda k: f'INDEX({r.yg(k)},{i})'
        m = lambda k: f'SUMIFS({gz(k)},{gz("emp_i")},{i},{gz("ok")},1,{gz("mu")},月末)'
        y = lambda k: f'SUMIFS({gz(k)},{gz("emp_i")},{i},{gz("ok")},1,{per(gz("mu"), "年初", "月末")})'
        f = {
            'i': i, 'name': f'={tr(x("name"))}', 'post': f'={tr(x("post"))}',
            'line': f'=IF({c("name")}="","",IF(N({x("line_i")})=2,"管理","生产"))',
            'days_m': '=' + m('days'), 'gross_m': '=' + m('gross'), 'socp_m': '=' + m('soc_p'), 'tax_m': '=' + m('tax'),
            'net_m': '=' + m('net'), 'socc_m': '=' + m('soc_c'), 'gross_y': '=' + y('gross'), 'net_y': '=' + y('net'),
            'cost_y': '=' + y('cost'),
            'n_y': f'=COUNTIFS({gz("emp_i")},{i},{gz("ok")},1,{per(gz("mu"), "年初", "月末")})',
            'act': f'=IF(AND({c("name")}<>"",{c("n_y")}>0),1,0)',
        }
        f['k'] = f'={"0" if i == 1 else C["k"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in ('name', 'post', 'line') else INT if k in ('i', 'n_y', 'act', 'k') else MONEY)
    for k, _ in ED_COLS:
        nm(f'ed_{k}', loc(ws.title, C[k], D0, last))


# ---------------------------------------------------------------- 结算底稿
def build_jd(ws, r):
    """one column of keys: the 生产日报, 收入调整 and 资金台帐（收款） rows of the customer and the dates picked on the 加工结算单"""
    ws['A1'] = '结算底稿（隐藏）：加工结算单要列的行（排序键＝日期×100000＋来源＋行号；同一天先生产、再调整、再收款）'
    head(ws, 5, 'A', '加工结算单', helper=True)
    sel, d0, d1 = '结算客户序', '结算起', '结算止'
    row = D0
    for src, nrows in (('sc', N_SC), ('tz', N_TZ), ('zj', N_ZJ)):
        off = JD_OFF[src]
        g = getattr(r, src)
        for j in range(1, nrows + 1):
            I = lambda k: f'INDEX({g(k)},{j})'
            du = I('date_u')
            if src == 'sc':
                cond = (f'AND({I("ok")}=1,{du}>={d0},{du}<={d1},OR(N({I("fee_u")})<>0,N({I("feed")})<>0,N({I("qsum")})<>0,'
                        f'N({I("recv")})<>0))')
            elif src == 'tz':
                cond = f'AND({I("ok")}=1,{du}>={d0},{du}<={d1},{I("amt_u")}<>0)'
            else:
                cond = f'AND({I("recv")}<>0,{du}>={d0},{du}<={d1})'
            f = f'=IF({I("cus_i")}<>{sel},"",IF({cond},{du}*100000+{off + j},""))'
            helper(ws, row, 'A', f, '0')
            row += 1
    nm('jd_key', loc(ws.title, 'A', D0, row - 1))
    widths(ws, {'A': 16})
