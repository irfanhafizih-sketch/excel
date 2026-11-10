"""A105 report book, hidden 底稿 sheets (everything as of the 首页 year / month: 选年, 选月, 月末):
合同底稿: one row per 服务合同 slot: 本月 / 本年 / 累计 revenue, direct costs by kind, commissions, activities (次数、费用、资料不全),
          settlements without activities, receipts / invoices to 月末, months with flows / activities / fixed fees but no settlement.
委托方底稿 / 供应商底稿: one row per party: 年初 / 月初 / 月末 balances, this month / year, overdue buckets (all of the party's money
          against everything due, oldest first), 未开票 / 未收票, the monthly settlements, list flags, the statement dropdown list.
月度底稿: row 0 = 开账 to the day before 年初, rows 1..12 = the months of 选年: every line of the 利润表.
结算底稿: one row per 服务费结算 row: receipts and invoices of its contract to 月末 put on the settlements in order (先收先冲).
活动底稿: the activities of 选年 (to 月末) whose papers are not complete.  员工底稿, 产品底稿: payroll / flows by month.
对账底稿: sort keys (date×100000 + row; money rows +50000) of the rows on the two 对账单."""
from rbase105 import *


def emit(ws, row, C, f, text=(), dates=(), ints=(), dflt=MONEY):
    for k, v in f.items():
        helper(ws, row, C[k], v, None if k in text else DATE if k in dates else INT if k in ints else dflt)


def headers(ws, cols, C, title_text):
    ws['A1'] = title_text
    for k, h in cols:
        head(ws, 5, C[k], h, helper=True)


def names_of(ws, prefix, cols, C, last):
    for k, _ in cols:
        nm(f'{prefix}_{k}', loc(ws.title, C[k], D0, last))


Y1 = '(选年*12+1)'          # 月序 of January of 选年


# ---------------------------------------------------------------- 合同底稿
HTD_COLS = ([('i', '序'), ('ok', '有效'), ('no', '合同号'), ('cus', '委托方'), ('cus_i', '委托方序'), ('region', '服务区域'),
             ('S', '起'), ('E', '止'), ('need', '要票'), ('term', '账期'), ('ocu', '开账未收'), ('oiu', '开账未开票'),
             ('m_amt', '本月确认含税'), ('m_rev', '本月收入'), ('y_amt', '本年确认含税'), ('y_rev', '本年收入'), ('y_pend', '本年待确认'),
             ('y_pr', '本年推广服务费'), ('y_act', '本年活动会议费'), ('y_oth', '本年其他直接成本'), ('y_comm', '本年提成'),
             ('y_gp', '本年毛利'), ('c_rev', '累计收入'), ('c_cost', '累计直接成本'), ('c_comm', '累计提成'), ('c_gp', '累计毛利'),
             ('m_nact', '本月活动次数'), ('m_acost', '本月活动费用'), ('m_miss', '本月资料不全'), ('y_nact', '本年活动次数'),
             ('y_acost', '本年活动费用'), ('y_miss', '本年资料不全'), ('y_noact', '本年没活动的结算'), ('m_noact', '本月没活动的结算'),
             ('recv_m1', '已收到月末'), ('inv_m1', '已开票到月末')]
            + [(f'u{m}', f'{m}月未结算') for m in range(1, 13)]
            + [('n_un', '未结算月数'), ('utext', '未结算月份'), ('act_xl', '列项目利润'), ('k_xl', '累计·项目利润'),
               ('act_hg', '列合规'), ('k_hg', '累计·合规'), ('act_un', '列未结算'), ('k_un', '累计·未结算'), ('act_cm', '列提成'),
               ('k_cm', '累计·提成')])
HTDc = cols_of(HTD_COLS)
HTD_TEXT = {'no', 'cus', 'region', 'utext'}
HTD_DATE = {'S', 'E'}
HTD_INT = {'i', 'ok', 'cus_i', 'need', 'term', 'm_nact', 'm_miss', 'y_nact', 'y_miss', 'y_noact', 'm_noact', 'n_un', 'act_xl', 'k_xl',
           'act_hg', 'k_hg', 'act_un', 'k_un', 'act_cm', 'k_cm'} | {f'u{m}' for m in range(1, 13)}


def build_htd(ws, r):
    C = HTDc
    headers(ws, HTD_COLS, C, '合同底稿（隐藏）：每份服务合同一行；本月＝首页选的月份，本年＝1 月到选的月份，累计＝开账到月末')
    last = D0 + N_HT - 1
    js, cb, zj, hd, lx, fl, tc = r.js, r.cb, r.zj, r.hd, r.lx, r.fl, r.tc
    for i in range(1, N_HT + 1):
        row = D0 + i - 1
        c = lambda k: f'{C[k]}{row}'
        e = lambda k: f'INDEX({r.ht(k)},{i})'
        ok = c('ok')
        yr = lambda rng_: f'{rng_},">="&{Y1},{rng_},"<="&选月序'
        items = lambda it, lo, hi: (f'SUMIFS({cb("amt_u")},{cb("ck")},{i},{cb("item_i")},{it},{per(cb("date_u"), lo, hi)})'
                                    f'+SUMIFS({zj("pl")},{zj("ck")},{i},{zj("item_i")},{it},{per(zj("date_u"), lo, hi)})')
        f = {
            'i': i,
            'ok': f'=N({e("ok")})',
            'no': f'=IF({ok}=0,"",{e("no")}&"")',
            'cus': f'=IF({ok}=0,"",{e("cus")}&"")',
            'cus_i': f'=IF({ok}=0,0,N({e("cus_i")}))',
            'region': f'=IF({ok}=0,"",{e("region")}&"")',
            'S': f'=IF({ok}=0,0,N({e("S")}))',
            'E': f'=IF({ok}=0,0,N({e("E")}))',
            'need': f'=IF({ok}=0,0,N({e("need_u")}))',
            'term': f'=IF({ok}=0,0,N({e("term_u")}))',
            'ocu': f'=IF({ok}=0,0,N({e("ocu")}))',
            'oiu': f'=IF({ok}=0,0,N({e("oiu")}))',
            'm_amt': f'=SUMIFS({js("amt_u")},{js("ck")},{i},{js("mi")},选月序)',
            'm_rev': f'=SUMIFS({js("net_u")},{js("ck")},{i},{js("mi")},选月序)',
            'y_amt': f'=SUMIFS({js("amt_u")},{js("ck")},{i},{yr(js("mi"))})',
            'y_rev': f'=SUMIFS({js("net_u")},{js("ck")},{i},{yr(js("mi"))})',
            'y_pend': f'=SUMIFS({js("pend_u")},{js("ck")},{i},{yr(js("mi"))})',
            'y_pr': f'={items(1, "年初", "月末")}',
            'y_act': f'={items(2, "年初", "月末")}',
            'y_oth': f'={items(3, "年初", "月末")}',
            'y_comm': f'=SUMIFS({tc("amt_u")},{tc("ck")},{i},{per(tc("mu"), "年初", "月末")})',
            'y_gp': f'=ROUND({c("y_rev")}-{c("y_pr")}-{c("y_act")}-{c("y_oth")}-{c("y_comm")},2)',
            'c_rev': f'=SUMIFS({js("net_u")},{js("ck")},{i},{upto(js("rd"), "月末")})',
            'c_cost': (f'=SUMIFS({cb("amt_u")},{cb("ck")},{i},{upto(cb("date_u"), "月末")})'
                       f'+SUMIFS({zj("pl")},{zj("ck")},{i},{upto(zj("date_u"), "月末")})'),
            'c_comm': f'=SUMIFS({tc("amt_u")},{tc("ck")},{i},{upto(tc("mu"), "月末")})',
            'c_gp': f'=ROUND({c("c_rev")}-{c("c_cost")}-{c("c_comm")},2)',
            'm_nact': f'=COUNTIFS({hd("ck")},{i},{hd("ok")},1,{hd("mi")},选月序)',
            'm_acost': f'=SUMIFS({hd("cost")},{hd("ck")},{i},{hd("ok")},1,{hd("mi")},选月序)',
            'm_miss': f'=COUNTIFS({hd("ck")},{i},{hd("ok")},1,{hd("mi")},选月序,{hd("nmiss")},">0")',
            'y_nact': f'=COUNTIFS({hd("ck")},{i},{hd("ok")},1,{yr(hd("mi"))})',
            'y_acost': f'=SUMIFS({hd("cost")},{hd("ck")},{i},{hd("ok")},1,{yr(hd("mi"))})',
            'y_miss': f'=COUNTIFS({hd("ck")},{i},{hd("ok")},1,{yr(hd("mi"))},{hd("nmiss")},">0")',
            'y_noact': f'=SUMIFS({js("noact")},{js("ck")},{i},{yr(js("mi"))})',
            'm_noact': f'=SUMIFS({js("noact")},{js("ck")},{i},{js("mi")},选月序)',
            'recv_m1': f'=SUMIFS({zj("recv")},{zj("ck")},{i},{upto(zj("date_u"), "月末")})',
            'inv_m1': f'=SUMIFS({r.xx("total")},{r.xx("ck")},{i},{r.xx("use")},1,{upto(r.xx("date_u"), "月末")})',
        }
        for m in range(1, 13):
            mm, ms, me = f'(选年*12+{m})', f'DATE(选年,{m},1)', f'DATE(选年,{m + 1},0)'
            src = (f'COUNTIFS({lx("ck")},{i},{lx("mi")},{mm},{lx("ok")},1)+COUNTIFS({hd("ck")},{i},{hd("mi")},{mm},{hd("fee_u")},">0")'
                   f'+COUNTIFS({fl("ck")},{i},{fl("mode_i")},3,{fl("ok")},1,{fl("eff_u")},"<="&{me},{fl("until")},">="&{ms})')
            f[f'u{m}'] = (f'=IF(OR({ok}=0,{m}>选月,{me}<开账日期),0,IF(AND({src}>0,COUNTIFS({js("ck")},{i},{js("mi")},{mm},{js("ok")},1)=0),1,0))')
        f['n_un'] = '=' + '+'.join(c(f'u{m}') for m in range(1, 13))
        f['utext'] = ('=IF(' + c('n_un') + '=0,"",SUBSTITUTE(TRIM(' + '&'.join(f'IF({c(f"u{m}")}=1,"{m}月 ","")' for m in range(1, 13))
                      + '),"' + ' ' + '","、"))')
        f['act_xl'] = (f'=IF(AND({ok}=1,OR(ABS({c("y_rev")})>0.005,ABS({c("y_pr")}+{c("y_act")}+{c("y_oth")})>0.005,ABS({c("y_comm")})>0.005,'
                       f'AND({c("S")}<=月末,{c("E")}>=年初))),1,0)')
        f['act_hg'] = f'=IF(AND({ok}=1,OR(ABS({c("y_amt")})>0.005,{c("y_nact")}>0)),1,0)'
        f['act_un'] = f'=IF({c("n_un")}>0,1,0)'
        f['act_cm'] = f'=IF(AND({ok}=1,ABS({c("y_comm")})>0.005),1,0)'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{row - 1}'
        for a_, k_ in (('act_xl', 'k_xl'), ('act_hg', 'k_hg'), ('act_un', 'k_un'), ('act_cm', 'k_cm')):
            f[k_] = f'={prev(k_)}+{c(a_)}'
        emit(ws, row, C, f, HTD_TEXT, HTD_DATE, HTD_INT)
    names_of(ws, 'htd', HTD_COLS, C, last)
    widths(ws, {C['no']: 14, C['cus']: 14})


# ---------------------------------------------------------------- 委托方底稿 / 供应商底稿
KD_COLS = ([('i', '序'), ('name', '名称'), ('open', '期初'), ('term', '账期'), ('need', '要票'), ('inv0', '期初未开票'),
            ('contact', '联系人'), ('b_y0', '年初余额'), ('b_m0', '月初余额'), ('b_m1', '月末余额'), ('m_bill', '本月应收'),
            ('m_recv', '本月收款'), ('y_bill', '本年应收'), ('y_recv', '本年收款'), ('r_m1', '收款到月末'), ('u0', '逾期'),
            ('u3', '逾期3'), ('u6', '逾期6'), ('u12', '逾期12'), ('nd', '未到期'), ('pend', '待确认'), ('n_y0', '年初未开票'),
            ('y_need', '本年应开票'), ('y_inv', '本年已开票'), ('n_m1', '月末未开票'), ('last', '最近收款')]
           + [(f's{m}', f'{m}月确认') for m in range(1, 13)]
           + [('s_y', '全年确认'), ('s_pend', '全年待确认'), ('act', '列应收'), ('k', '累计·应收'), ('act_i', '列发票'),
              ('k_i', '累计·发票'), ('act_s', '列结算'), ('k_s', '累计·结算'), ('kx', '累计·名称'), ('dd', '下拉')])
KDc = cols_of(KD_COLS)
GD_COLS = [('i', '序'), ('name', '名称'), ('type', '类型'), ('open', '期初'), ('term', '账期'), ('need', '要票'), ('inv0', '期初未收票'),
           ('contact', '联系人'), ('b_y0', '年初余额'), ('b_m0', '月初余额'), ('b_m1', '月末余额'), ('m_bill', '本月成本'),
           ('m_paid', '本月付款'), ('y_bill', '本年成本'), ('y_paid', '本年付款'), ('p_m1', '付款到月末'), ('u0', '到期没付'),
           ('u3', '到期3'), ('u6', '到期6'), ('u12', '到期12'), ('nd', '未到期'), ('n_y0', '年初未收票'), ('y_need', '本年应收票'),
           ('y_inv', '本年已收票'), ('n_m1', '月末未收票'), ('last', '最近付款'), ('act', '列应付'), ('k', '累计·应付'),
           ('act_i', '列发票'), ('k_i', '累计·发票'), ('kx', '累计·名称'), ('dd', '下拉')]
GDc = cols_of(GD_COLS)
PD_TEXT = {'name', 'contact', 'type', 'dd'}
PD_INT = {'i', 'term', 'need', 'act', 'k', 'act_i', 'k_i', 'act_s', 'k_s', 'kx'}
PD_DATE = {'last'}


def build_pd(ws, r, kind):
    kh = kind == 'kh'
    C, cols = (KDc, KD_COLS) if kh else (GDc, GD_COLS)
    P = r.kh if kh else r.gy
    n_ = N_KH if kh else N_GY
    js, zj, cb = r.js, r.zj, r.cb
    if kh:
        bill = lambda d: f'SUMIFS({js("amt_u")},{js("cus_i")},{{i}},{upto(js("rd"), d)})'
        cash = lambda d: f'SUMIFS({zj("recv")},{zj("cus_i")},{{i}},{upto(zj("date_u"), d)})'
        dues = lambda x: f'SUMIFS({js("amt_u")},{js("cus_i")},{{i}},{upto(js("due"), x)})'
        need = lambda d: f'SUMIFS({js("amt_u")},{js("cus_i")},{{i}},{js("need_u")},1,{upto(js("rd"), d)})'
        F = r.xx
        ct, mc, cc = 1, 'm_recv', 'r_m1'
    else:
        bill = lambda d: f'SUMIFS({cb("amt_u")},{cb("sup_i")},{{i}},{upto(cb("date_u"), d)})'
        cash = lambda d: f'SUMIFS({zj("paid")},{zj("sup_i")},{{i}},{upto(zj("date_u"), d)})'
        dues = lambda x: f'SUMIFS({cb("amt_u")},{cb("sup_i")},{{i}},{upto(cb("due"), x)})'
        need = lambda d: (f'(SUMIFS({cb("amt_u")},{cb("sup_i")},{{i}},{cb("need_u")},1,{upto(cb("date_u"), d)})'
                          f'+SUMIFS({zj("dneed")},{zj("sup_i")},{{i}},{upto(zj("date_u"), d)}))')
        F = r.jx
        ct, mc, cc = 2, 'm_paid', 'p_m1'
    yc = 'y_recv' if kh else 'y_paid'
    inv = lambda d: f'SUMIFS({F("total")},{F("party_i")},{{i}},{F("use")},1,{upto(F("date_u"), d)})'
    headers(ws, cols, C, f'{"委托方" if kh else "供应商"}底稿（隐藏）：每个{"委托方" if kh else "供应商"}一行；月末＝首页选的月份的最后一天')
    last = D0 + n_ - 1
    for i in range(1, n_ + 1):
        row = D0 + i - 1
        c = lambda k: f'{C[k]}{row}'
        q = lambda s_: s_.replace('{i}', str(i))
        nmx = c('name')
        g = lambda body: f'=IF({nmx}="",0,{body})'
        opd = lambda x: f'IF(EDATE(开账日期-1,{c("term")})<={x},{c("open")},0)'
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({P("name")},{i})&"")',
            'open': f'=N(INDEX({P("open")},{i}))',
            'term': f'=N(INDEX({P("term_u")},{i}))',
            'need': f'=N(INDEX({P("need_u")},{i}))',
            'inv0': f'=N(INDEX({P("inv0")},{i}))',
            'contact': f'=TRIM(INDEX({P("contact")},{i})&"")',
            'b_y0': g(f'ROUND({c("open")}+{q(bill("年初日"))}-{q(cash("年初日"))},2)'),
            'b_m0': g(f'ROUND({c("open")}+{q(bill("月初日"))}-{q(cash("月初日"))},2)'),
            'b_m1': g(f'ROUND({c("open")}+{q(bill("月末"))}-{q(cash("月末"))},2)'),
            'm_bill': g(f'ROUND({q(bill("月末"))}-{q(bill("月初日"))},2)'),
            mc: g(f'ROUND({q(cash("月末"))}-{q(cash("月初日"))},2)'),
            'y_bill': g(f'ROUND({q(bill("月末"))}-{q(bill("年初日"))},2)'),
            yc: g(f'ROUND({q(cash("月末"))}-{q(cash("年初日"))},2)'),
            cc: g(q(cash('月末'))),
            'n_y0': g(f'ROUND({c("inv0")}+{q(need("年初日"))}-{q(inv("年初日"))},2)'),
            'n_m1': g(f'ROUND({c("inv0")}+{q(need("月末"))}-{q(inv("月末"))},2)'),
            'y_need': g(f'ROUND({q(need("月末"))}-{q(need("年初日"))},2)'),
            'y_inv': g(f'ROUND({q(inv("月末"))}-{q(inv("年初日"))},2)'),
            'last': f'=IF({nmx}="","",IF(_xlfn.MAXIFS({zj("date_u")},{zj("cus_i" if kh else "sup_i")},{i},{zj("ct")},{ct},'
                    f'{upto(zj("date_u"), "月末")})=0,"",_xlfn.MAXIFS({zj("date_u")},{zj("cus_i" if kh else "sup_i")},{i},{zj("ct")},{ct},'
                    f'{upto(zj("date_u"), "月末")})))',
        }
        for tag, x in (('0', '月末'), ('3', 'EDATE(月末,-3)'), ('6', 'EDATE(月末,-6)'), ('12', 'EDATE(月末,-12)')):
            f['u' + tag] = g(f'ROUND(MAX(0,{opd(x)}+{q(dues(x))}-{c(cc)}),2)')
        f['nd'] = g(f'ROUND(MAX(0,{c("b_m1")}-{c("u0")}),2)')
        if kh:
            f['pend'] = g(f'SUMIFS({js("pend_u")},{js("cus_i")},{i},{upto(js("rd"), "月末")})')
            for m in range(1, 13):
                f[f's{m}'] = g(f'SUMIFS({js("amt_u")},{js("cus_i")},{i},{js("mi")},选年*12+{m})')
            f['s_y'] = '=' + '+'.join(c(f's{m}') for m in range(1, 13))
            f['s_pend'] = g(f'SUMIFS({js("pend_u")},{js("cus_i")},{i},{js("mi")},">="&{Y1},{js("mi")},"<="&(选年*12+12))')
            f['act_s'] = f'=IF(AND({nmx}<>"",OR(ABS({c("s_y")})>0.005,ABS({c("s_pend")})>0.005)),1,0)'
        else:
            f['type'] = f'=TRIM(INDEX({P("type")},{i})&"")'
        f['act'] = (f'=IF(AND({nmx}<>"",OR(ABS({c("b_m0")})>0.005,ABS({c("m_bill")})>0.005,ABS({c(mc)})>0.005,ABS({c("b_m1")})>0.005)),1,0)')
        f['act_i'] = (f'=IF(AND({nmx}<>"",OR(ABS({c("n_y0")})>0.005,ABS({c("y_need")})>0.005,ABS({c("y_inv")})>0.005,'
                      f'ABS({c("n_m1")})>0.005)),1,0)')
        prev = lambda k: '0' if i == 1 else f'{C[k]}{row - 1}'
        f['k'] = f'={prev("k")}+{c("act")}'
        f['k_i'] = f'={prev("k_i")}+{c("act_i")}'
        if kh:
            f['k_s'] = f'={prev("k_s")}+{c("act_s")}'
        f['kx'] = f'={prev("kx")}+IF({nmx}<>"",1,0)'
        f['dd'] = f'=IFERROR(INDEX(${C["name"]}${D0}:${C["name"]}${last},MATCH({i},${C["kx"]}${D0}:${C["kx"]}${last},0))&"","")'
        emit(ws, row, C, f, PD_TEXT, PD_DATE, PD_INT)
    names_of(ws, 'khd' if kh else 'gyd', cols, C, last)
    widths(ws, {C['name']: 16, C['dd']: 16})


# ---------------------------------------------------------------- 月度底稿 (利润表每一行)
YD_COLS = [('m', '月'), ('d0', '起'), ('d1', '止'), ('rev', '营业收入（不含税）'), ('rev_c', '其中已确认'), ('rev_p', '其中待确认'),
           ('amt', '确认金额（含税）'), ('vat', '销项税额（结算）'), ('c_pr', '推广服务费'), ('c_act', '活动会议费'), ('c_oth', '其他直接成本'),
           ('c_wage', '推广人员工资社保'), ('c_comm', '提成佣金'), ('ded', '可抵扣进项税'), ('cogs', '营业成本'), ('gross', '毛利'),
           ('oi', '其他收益'), ('w_sell', '工资·销售费用'), ('w_admin', '工资·管理费用'), ('e_sell', '销售费用'), ('e_admin', '管理费用'),
           ('e_fin', '财务费用'), ('sur', '附加税费（估算）'), ('e_tax', '税金及附加'), ('op', '营业利润'), ('nin', '营业外收入'),
           ('nout', '营业外支出'), ('pbt', '利润总额'), ('e_it', '所得税'), ('net', '净利润'), ('n_set', '结算笔数'), ('recv', '收委托方款'),
           ('paid', '付供应商款'), ('cash_in', '资金收入'), ('cash_out', '资金支出'), ('n_act', '推广活动次数')]
YDc = cols_of(YD_COLS)


def build_yd(ws, r):
    C = YDc
    headers(ws, YD_COLS, C, '月度底稿（隐藏）：第一行＝开账到首页年份年初前一天，下面 12 行＝首页年份每个月；利润表每一行')
    js, cb, zj, gz, tc = r.js, r.cb, r.zj, r.gz, r.tc
    for n_ in range(YD_N):
        row = D0 + n_
        c = lambda k: f'{C[k]}{row}'
        d0, d1 = c('d0'), c('d1')
        P = lambda rng_: per(rng_, d0, d1)
        item = lambda it: f'SUMIFS({cb("amt_u")},{cb("item_i")},{it},{P(cb("date_u"))})+SUMIFS({zj("pl")},{zj("item_i")},{it},{P(zj("date_u"))})'
        zitem = lambda it: f'SUMIFS({zj("pl")},{zj("item_i")},{it},{P(zj("date_u"))})'
        wage = lambda ln: f'SUMIFS({gz("cost")},{gz("line_i")},{ln},{P(gz("mu"))})'
        f = {
            'm': n_,
            'd0': '=开账日期' if n_ == 0 else f'=MAX(开账日期,DATE(选年,{n_},1))',
            'd1': '=年初-1' if n_ == 0 else f'=DATE(选年,{n_ + 1},0)',
            'rev': f'=SUMIFS({js("net_u")},{P(js("rd"))})',
            'rev_c': f'=SUMIFS({js("conf_u")},{P(js("rd"))})',
            'rev_p': f'={c("rev")}-{c("rev_c")}',
            'amt': f'=SUMIFS({js("amt_u")},{P(js("rd"))})',
            'vat': f'=SUMIFS({js("tax_u")},{P(js("rd"))})',
            'c_pr': f'={item(1)}',
            'c_act': f'={item(2)}',
            'c_oth': f'={item(3)}',
            'c_wage': f'={wage(1)}',
            'c_comm': f'=SUMIFS({tc("amt_u")},{P(tc("mu"))})',
            'ded': f'=SUMIFS({r.jx("dtax")},{P(r.jx("date_u"))})',
            'cogs': f'={c("c_pr")}+{c("c_act")}+{c("c_oth")}+{c("c_wage")}+{c("c_comm")}-{c("ded")}',
            'gross': f'={c("rev")}-{c("cogs")}',
            'oi': f'=-{zitem(10)}',
            'w_sell': f'={wage(2)}',
            'w_admin': f'={wage(3)}',
            'e_sell': f'={item(4)}+{c("w_sell")}',
            'e_admin': f'={item(5)}+{c("w_admin")}',
            'e_fin': f'={item(6)}',
            'sur': f'=({c("vat")}-{c("ded")})*附加率',
            'e_tax': f'={item(7)}+{c("sur")}',
            'op': f'={c("gross")}+{c("oi")}-{c("e_sell")}-{c("e_admin")}-{c("e_fin")}-{c("e_tax")}',
            'nin': f'=-{zitem(11)}',
            'nout': f'={item(8)}',
            'pbt': f'={c("op")}+{c("nin")}-{c("nout")}',
            'e_it': f'={item(9)}',
            'net': f'={c("pbt")}-{c("e_it")}',
            'n_set': f'=COUNTIFS({js("ok")},1,{P(js("rd"))})',
            'recv': f'=SUMIFS({zj("recv")},{P(zj("date_u"))})',
            'paid': f'=SUMIFS({zj("paid")},{P(zj("date_u"))})',
            'cash_in': f'=SUMIFS({zj("net")},{zj("net")},">0",{zj("ct")},"<>10",{P(zj("date_u"))})',
            'cash_out': f'=-SUMIFS({zj("net")},{zj("net")},"<0",{zj("ct")},"<>10",{P(zj("date_u"))})',
            'n_act': f'=COUNTIFS({r.hd("ok")},1,{P(r.hd("date_u"))})',
        }
        emit(ws, row, C, f, (), {'d0', 'd1'}, {'m', 'n_set', 'n_act'})
    names_of(ws, 'ydd', YD_COLS, C, D0 + YD_N - 1)


# ---------------------------------------------------------------- 结算底稿
JD_COLS = [('i', '序'), ('ok', '有效'), ('ck', '合同序'), ('mi', '月序'), ('amt', '确认金额'), ('cb', '前面的合计'), ('need', '要票'),
           ('recv', '已收（到月末）'), ('inv', '已开票（到月末）'), ('noact', '没活动'), ('act_m', '列本月'), ('k_m', '累计·本月'),
           ('act_na', '列没活动'), ('k_na', '累计·没活动')]
JDc = cols_of(JD_COLS)


def build_jd(ws, r):
    C = JDc
    headers(ws, JD_COLS, C, '结算底稿（隐藏）：每行结算一行；合同到月末的收款、开票按先后冲到这个合同的每个月')
    js = r.js
    last = D0 + N_JS - 1
    for i in range(1, N_JS + 1):
        row = D0 + i - 1
        c = lambda k: f'{C[k]}{row}'
        e = lambda k: f'INDEX({js(k)},{i})'
        ok, ck = c('ok'), c('ck')
        f = {
            'i': i,
            'ok': f'=N({e("ok")})',
            'ck': f'=IF({ok}=0,0,N({e("ck")}))',
            'mi': f'=N({e("mi")})',
            'amt': f'=N({e("amt_u")})',
            'cb': f'=N({e("cb")})',
            'need': f'=N({e("need_u")})',
            'recv': f'=IF({ok}=0,0,ROUND(MAX(0,MIN({c("amt")},INDEX(htd_recv_m1,{ck})-INDEX(htd_ocu,{ck})-{c("cb")})),2))',
            'inv': (f'=IF(OR({ok}=0,{c("need")}=0),0,ROUND(MAX(0,MIN({c("amt")},INDEX(htd_inv_m1,{ck})-INDEX(htd_oiu,{ck})-{c("cb")})),2))'),
            'noact': f'=N({e("noact")})',
            'act_m': f'=IF(AND({ok}=1,{c("mi")}=选月序),1,0)',
            'act_na': f'=IF(AND({c("noact")}=1,{c("mi")}>={Y1},{c("mi")}<=选月序),1,0)',
        }
        prev = lambda k: '0' if i == 1 else f'{C[k]}{row - 1}'
        f['k_m'] = f'={prev("k_m")}+{c("act_m")}'
        f['k_na'] = f'={prev("k_na")}+{c("act_na")}'
        emit(ws, row, C, f, (), (), {'i', 'ok', 'ck', 'mi', 'need', 'noact', 'act_m', 'k_m', 'act_na', 'k_na'})
    names_of(ws, 'jd', JD_COLS, C, last)


# ---------------------------------------------------------------- 活动底稿: 资料不全的活动 (选年 1 月 ～ 月末)
def build_hdd(ws, r):
    ws['A1'] = '活动底稿（隐藏）：首页年份 1 月到选的月份、资料不全的推广活动'
    head(ws, 5, 'A', '列', helper=True)
    head(ws, 5, 'B', '累计', helper=True)
    hd = r.hd
    for i in range(1, N_HD + 1):
        row = D0 + i - 1
        helper(ws, row, 'A', (f'=IF(AND(N(INDEX({hd("ok")},{i}))=1,N(INDEX({hd("nmiss")},{i}))>0,N(INDEX({hd("mi")},{i}))>={Y1},'
                              f'N(INDEX({hd("mi")},{i}))<=选月序),1,0)'), INT)
        helper(ws, row, 'B', f'={"0" if i == 1 else "B" + str(row - 1)}+A{row}', INT)
    last = D0 + N_HD - 1
    nm('hdd_act', loc(ws.title, 'A', D0, last))
    nm('hdd_k', loc(ws.title, 'B', D0, last))


# ---------------------------------------------------------------- 员工底稿
YGD_COLS = ([('i', '序'), ('name', '姓名'), ('dept', '部门'), ('line', '计入')]
            + [(f'g{m}', f'{m}月应发') for m in range(1, 13)]
            + [('y_gross', '本年应发'), ('y_comm', '本年提成'), ('y_net', '本年实发'), ('y_socc', '本年公司社保'), ('y_tax', '本年个税'),
               ('y_out', '工资表外提成'), ('m_base', '本月基本'), ('m_perf', '本月绩效'), ('m_allow', '本月补贴'), ('m_comm', '本月提成'),
               ('m_gross', '本月应发'), ('m_socp', '本月个人社保'), ('m_tax', '本月个税'), ('m_net', '本月实发'), ('m_socc', '本月公司社保'),
               ('act_m', '列本月'), ('k_m', '累计·本月'), ('act_y', '列本年'), ('k_y', '累计·本年')])
YGDc = cols_of(YGD_COLS)


def build_ygd(ws, r):
    C = YGDc
    headers(ws, YGD_COLS, C, '员工底稿（隐藏）：每个员工一行；首页年份每个月的应发，本年＝1 月到选的月份，本月＝选的月份')
    last = D0 + N_YG - 1
    for i in range(1, N_YG + 1):
        row = D0 + i - 1
        c = lambda k: f'{C[k]}{row}'
        nmx = c('name')
        lix = f'INDEX({r.yg("line_i")},{i})'
        g = lambda body: f'=IF({nmx}="",0,{body})'
        ym = lambda k: f'SUMIFS({r.gz(k)},{r.gz("emp_i")},{i},{r.gz("ok")},1,{r.gz("mi")},">="&{Y1},{r.gz("mi")},"<="&选月序)'
        mm = lambda k: f'SUMIFS({r.gz(k)},{r.gz("emp_i")},{i},{r.gz("ok")},1,{r.gz("mi")},选月序)'
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({r.yg("name")},{i})&"")',
            'dept': f'=TRIM(INDEX({r.yg("dept")},{i})&"")',
            # not CHOOSE: over the link LibreOffice gives #VALUE! for CHOOSE(INDEX('[1]…'),…); comparisons work
            'line': '=IF(' + nmx + '="","",' + ''.join(f'IF({lix}={k},"{t}",' for k, t in enumerate(WAGE_LINES, 1)) + '""' + ')' * len(WAGE_LINES) + ')',
        }
        for m in range(1, 13):
            f[f'g{m}'] = g(f'SUMIFS({r.gz("gross")},{r.gz("emp_i")},{i},{r.gz("ok")},1,{r.gz("mi")},选年*12+{m})')
        f.update({
            'y_gross': g(ym('gross')), 'y_comm': g(ym('comm')), 'y_net': g(ym('net')), 'y_socc': g(ym('soc_c')), 'y_tax': g(ym('tax')),
            'y_out': g(f'SUMIFS({r.tc("amt_u")},{r.tc("emp_i")},{i},{r.tc("inpay")},0,{r.tc("mi")},">="&{Y1},{r.tc("mi")},"<="&选月序)'),
            'm_base': g(mm('base')), 'm_perf': g(mm('perf')), 'm_allow': g(mm('allow')), 'm_comm': g(mm('comm')), 'm_gross': g(mm('gross')),
            'm_socp': g(mm('soc_p')), 'm_tax': g(mm('tax')), 'm_net': g(mm('net')), 'm_socc': g(mm('soc_c')),
            'act_m': f'=IF({nmx}="",0,IF(COUNTIFS({r.gz("emp_i")},{i},{r.gz("ok")},1,{r.gz("mi")},选月序)>0,1,0))',
            'act_y': (f'=IF({nmx}="",0,IF(OR(COUNTIFS({r.gz("emp_i")},{i},{r.gz("ok")},1,{r.gz("mi")},">="&{Y1},{r.gz("mi")},"<="&(选年*12+12))>0,'
                      f'ABS({c("y_out")})>0.005),1,0))'),
        })
        prev = lambda k: '0' if i == 1 else f'{C[k]}{row - 1}'
        f['k_m'] = f'={prev("k_m")}+{c("act_m")}'
        f['k_y'] = f'={prev("k_y")}+{c("act_y")}'
        emit(ws, row, C, f, {'name', 'dept', 'line'}, (), {'i', 'act_m', 'k_m', 'act_y', 'k_y'})
    names_of(ws, 'ygd', YGD_COLS, C, last)


# ---------------------------------------------------------------- 产品底稿
CPD_COLS = ([('i', '序'), ('name', '产品'), ('spec', '规格'), ('unit', '单位')] + [(f'f{m}', f'{m}月服务费') for m in range(1, 13)]
            + [('y_qty', '全年数量'), ('y_amt', '全年销售金额'), ('y_fee', '全年服务费'), ('act', '列'), ('k', '累计')])
CPDc = cols_of(CPD_COLS)


def build_cpd(ws, r):
    C = CPDc
    headers(ws, CPD_COLS, C, '产品底稿（隐藏）：每个产品一行；首页年份每个月流向算的服务费、全年数量和销售金额')
    lx = r.lx
    last = D0 + N_CP - 1
    for i in range(1, N_CP + 1):
        row = D0 + i - 1
        c = lambda k: f'{C[k]}{row}'
        nmx = c('name')
        g = lambda body: f'=IF({nmx}="",0,{body})'
        yr = f'{lx("mi")},">="&{Y1},{lx("mi")},"<="&(选年*12+12)'
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({r.cp("name")},{i})&"")',
            'spec': f'=TRIM(INDEX({r.cp("spec")},{i})&"")',
            'unit': f'=TRIM(INDEX({r.cp("unit")},{i})&"")',
        }
        for m in range(1, 13):
            f[f'f{m}'] = g(f'SUMIFS({lx("fee_u")},{lx("pi")},{i},{lx("mi")},选年*12+{m})')
        f.update({
            'y_qty': g(f'SUMIFS({lx("qty")},{lx("pi")},{i},{lx("ok")},1,{yr})'),
            'y_amt': g(f'SUMIFS({lx("amt")},{lx("pi")},{i},{lx("ok")},1,{yr})'),
            'y_fee': '=' + '+'.join(c(f'f{m}') for m in range(1, 13)),
        })
        f['act'] = (f'=IF(AND({nmx}<>"",OR(ABS({c("y_fee")})>0.005,ABS({c("y_qty")})>0.005,ABS({c("y_amt")})>0.005)),1,0)')
        f['k'] = f'={"0" if i == 1 else C["k"] + str(row - 1)}+{c("act")}'
        emit(ws, row, C, f, {'name', 'spec', 'unit'}, (), {'i', 'act', 'k'})
    names_of(ws, 'cpd', CPD_COLS, C, last)


# ---------------------------------------------------------------- 对账底稿
def build_dzd(ws, r):
    """A = 委托方对账单 rows, B = 供应商对账单 rows. Rows 1..N_DOC take the 服务费结算 / 成本登记 row of the same number, the next
    N_ZJ rows the 资金台帐 rows. Key = date×100000 + row (+50000 for money), "" when the row is not on the statement."""
    ws['A1'] = '对账底稿（隐藏）：对账单要列的行（排序键＝日期×100000＋行号，收付款＋50000；同一天先列结算／成本、再列钱）'
    head(ws, 5, 'A', '委托方对账单', helper=True)
    head(ws, 5, 'B', '供应商对账单', helper=True)
    n_doc = max(N_JS, N_CB)
    assert N_ZJ < 50000 and n_doc < 50000
    for i in range(1, n_doc + 1):
        rr = D0 + i - 1
        if i <= N_JS:
            e = lambda k: r.cell(JS, JSc[k], R0 + i - 1)
            helper(ws, rr, 'A', f'=IF(AND(选委托方序>0,N({e("ok")})=1,N({e("cus_i")})=选委托方序,N({e("rd")})>=委托方对账起,'
                                f'N({e("rd")})<=委托方对账止),{e("rd")}*100000+{i},"")', INT)
        if i <= N_CB:
            e = lambda k: r.cell(CB, CBc[k], R0 + i - 1)
            helper(ws, rr, 'B', f'=IF(AND(选供应商序>0,N({e("ok")})=1,N({e("sup_i")})=选供应商序,N({e("date_u")})>=供应商对账起,'
                                f'N({e("date_u")})<=供应商对账止),{e("date_u")}*100000+{i},"")', INT)
    for j in range(1, N_ZJ + 1):
        rr = D0 + n_doc + j - 1
        e = lambda k: r.cell(ZJ, ZJc[k], R0 + j - 1)
        for colx, ct, pi, p, d0, d1 in (('A', 1, 'cus_i', '选委托方序', '委托方对账起', '委托方对账止'),
                                         ('B', 2, 'sup_i', '选供应商序', '供应商对账起', '供应商对账止')):
            helper(ws, rr, colx, f'=IF(AND({p}>0,N({e("ok")})=1,N({e("ct")})={ct},N({e(pi)})={p},N({e("date_u")})>={d0},'
                                 f'N({e("date_u")})<={d1}),{e("date_u")}*100000+50000+{j},"")', INT)
    last = D0 + n_doc + N_ZJ - 1
    nm('dz_kh', loc(ws.title, 'A', D0, last))
    nm('dz_gy', loc(ws.title, 'B', D0, last))
    widths(ws, {'A': 14, 'B': 14})
