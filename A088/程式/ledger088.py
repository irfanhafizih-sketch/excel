"""Hidden calculation sheets of the A088 report book (everything for the 首页 month: 月初前 / 月末 / 年初前 / 开账前):
  列表     — local copies of the names for the report book's drop-downs (a drop-down cannot point into the other book)
  合同底稿 — one row per contract: invoiced, received, written off, progress, retentions, fees, aging, reminders, rank within the site
             (and site × 挂靠单位, for the 工地 sheets), the 挂靠单位 × 工地 pairs
  挂靠底稿 — one row per 挂靠单位: balance on its account, 应扣 / 已扣, what it owes us; flows of the 挂靠单位往来 period
  单位底稿 — one row per 往来单位: payables (paid by us / by a 挂靠单位 / by the owner), 往来款, loans, invoices, the site views;
             at the right one row per 借款
  工地底稿 — one row per 工地: contracts, invoiced, received, costs, fees, profit
  月度底稿 — 利润表 lines and month-end balances for the 12 months of the year, 本月, 本年, 开账以来, 开账至年初"""
from rbase088 import *

LIST_COLS = dict(acc='A', site='B', host='C', unit='D', cost='E')
LIST_N = dict(acc=NALL, site=NS, host=NH, unit=NU, cost=NK + 1)


def _sheet(ws, text, spec):
    ws['A1'] = text
    C = cols_of(spec)
    for k, h in spec:
        head(ws, 5, C[k], h, helper=True)
    return C


def _put(ws, rr, C, f, text=(), ints=(), dates=()):
    for k, v in f.items():
        helper(ws, rr, C[k], v, None if k in text else INT if k in ints else DATE if k in dates else MONEY)


def _names(prefix, sheet, C, last):
    for k in C:
        nm(f'{prefix}_{k}', loc(sheet, C[k], D0, last))


def cum(C, k_flag, k_cum, rr, first):
    return f'={"0" if rr == first else C[k_cum] + str(rr - 1)}+{C[k_flag]}{rr}'


# ===================================================================================== 列表
def build_lb(ws, r):
    ws['A1'] = '列表（隐藏）：报表本下拉清单用的本地副本（下拉不能指到另一本）'
    for k, h in (('acc', '账户（自己的＋挂靠单位）'), ('site', '工地'), ('host', '挂靠单位'), ('unit', '往来单位'), ('cost', '成本分类')):
        head(ws, 1, LIST_COLS[k], h, helper=True)
    for k in range(1, NALL + 1):
        helper(ws, 1 + k, 'A', f'={r.cell(JC, HX["comp"], 4 + k)}&""', None)
    for key, base in (('site', 'sd'), ('host', 'kd'), ('unit', 'dd')):
        for k in range(1, LIST_N[key] + 1):
            helper(ws, 1 + k, LIST_COLS[key], f'=IFERROR(INDEX({base}_name,MATCH({k},{base}_kn,0))&"","")', None)
    # 成本分类 (compact) and one extra line for the fees and taxes the 挂靠单位 work out from the invoices
    for k in range(1, NK + 1):
        helper(ws, 1 + k, 'H', f'=TRIM(INDEX({r.kc("name")},{k})&"")', None)
        helper(ws, 1 + k, 'I', f'={"0" if k == 1 else "I" + str(k)}+IF(H{1 + k}<>"",1,0)', INT)
    for k in range(1, NK + 2):
        helper(ws, 1 + k, 'E', f'=IFERROR(INDEX($H$2:$H${NK + 1},MATCH({k},$I$2:$I${NK + 1},0))&"",IF({k}=MAX($I$2:$I${NK + 1})+1,"管理费、税费",""))', None)
    # positional lists (the index = the entry book's number): every account (own 1..NA, 挂靠单位 after), its opening, the 成本分类;
    # J = the account has 资金台帐 rows (账户明细 shows the first such account when nothing is picked)
    z = r.zj
    for k in range(1, NALL + 1):
        helper(ws, 1 + k, 'F', f'=TRIM({r.cell(JC, HX["all_name"], 4 + k)}&"")', None)
        helper(ws, 1 + k, 'G', f'=N({r.cell(JC, HX["all_open"], 4 + k)})', MONEY)
        helper(ws, 1 + k, 'J', f'=IF(F{1 + k}="",0,IF(COUNTIF({z("acct_i")},{k})+COUNTIF({z("peer_i")},{k})>0,1,0))', INT)
    head(ws, 1, 'F', '账户（按序号）', helper=True)
    head(ws, 1, 'G', '期初', helper=True)
    head(ws, 1, 'H', '成本分类（按序号）', helper=True)
    head(ws, 1, 'J', '有收支', helper=True)
    for key, c_ in LIST_COLS.items():
        nm(f'lb_{key}', loc(LB, c_, 2, 1 + LIST_N[key]))
    nm('lb_acc_all', loc(LB, 'F', 2, 1 + NALL))
    nm('lb_acc_open', loc(LB, 'G', 2, 1 + NALL))
    nm('lb_kc_all', loc(LB, 'H', 2, 1 + NK))
    nm('zm_has', loc(LB, 'J', 2, 1 + NALL))
    ws.column_dimensions['I'].hidden = True


# ===================================================================================== 合同底稿
HD_COLS = [('i', '序'), ('ok', '有效'), ('name', '合同简称'), ('no', '合同编号'), ('cname', '合同名称'), ('site_i', '工地序'), ('host_i', '挂靠序'),
           ('own_i', '业主序'), ('amt', '合同金额'), ('samt', '结算金额(−1=没结算)'), ('i0', '开账时已开票'), ('rc0', '开账时已收'), ('q0', '开账时产值'),
           ('t0', '开账时暂扣'), ('rel', '保证金到期'), ('due', '截止日'), ('acc', '竣工验收日'), ('accb', '验收表领回'), ('setb', '结算书领回'),
           ('Im0', '开票月初前'), ('Im1', '开票月末'), ('Iy0', '开票年初前'), ('Rm0', '已收月初前'), ('Rm1', '已收月末'), ('Ry0', '已收年初前'),
           ('Wm1', '核销月末'), ('Wy0', '核销年初前'), ('Qm1', '产值月末'), ('Xm1', '扣除月末'), ('Tm1', '暂扣月末'), ('Pm1', '应收进度款'),
           ('Fm1', '应扣管理费税费'), ('wq', '应收农民工资'), ('wp', '业主代付'), ('owe_p', '欠款按进度'), ('owe_i', '欠款按开票'), ('oy', '欠款按开票年初'),
           ('rni', '已收未开票'), ('ani', '已开未收'), ('invm', '本月开票'), ('invy', '本年开票'), ('rcvm', '本月收款'), ('rcvy', '本年收款'),
           ('ratio', '回款比例'), ('a30', '账龄30'), ('a90', '账龄90'), ('a180', '账龄180'), ('a365', '账龄365'), ('remind', '提醒'), ('state', '状态'),
           ('rs', '工地内序'), ('ks', '工地键'), ('rsh', '工地挂靠内序'), ('ksh', '工地挂靠键'), ('pf', '组首'), ('kp', '组累计'), ('k', '累计'),
           ('act_ar', '列应收'), ('k_ar', '累计应收'), ('act_inv', '列发票'), ('k_inv', '累计发票'),
           ('p_n', '组合同数'), ('p_inv', '组开票'), ('p_rcv', '组收款'), ('p_own', '组业主付到挂靠'), ('p_fee', '组应扣'), ('p_ded', '组已扣'),
           ('p_dz', '组代付'), ('p_in', '组我方转入'), ('p_out', '组转回'), ('p_bal', '组账上'), ('p_undue', '组应扣未扣'), ('p_net', '组还欠')]
HD_TEXT = {'name', 'no', 'cname', 'remind', 'state'}
HD_INT = {'i', 'ok', 'site_i', 'host_i', 'own_i', 'accb', 'setb', 'rs', 'ks', 'rsh', 'ksh', 'pf', 'kp', 'k', 'act_ar', 'k_ar', 'act_inv',
          'k_inv', 'p_n'}
HD_DATE = {'rel', 'due', 'acc'}


def build_hd(ws, r):
    C = _sheet(ws, '合同底稿（隐藏）：每份合同一行，首页那个月底（月末）、月初前、年初前的开票、已收、核销、产值、暂扣、应扣管理费税费，'
                   '账龄、提醒，工地内的序号（工地表用），挂靠单位×工地的组（挂靠单位往来用）', HD_COLS)
    last = D0 + NC - 1
    x, z, w, cz = r.xx, r.zj, r.wt, r.cz
    col = lambda k: f'${C[k]}${D0}:${C[k]}${last}'
    rem = r.helper('提醒天数')
    for i in range(1, NC + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        e = lambda k: f'INDEX({r.ht(k)},{i})'
        ok = c('ok')
        g = lambda body, z_='0': f'=IF({ok}=0,{z_},{body})'
        I = lambda d: f'ROUND({c("i0")}+SUMIFS({x("total")},{x("c_i")},{i},{x("use")},1,{upto(x("date_u"), d)}),2)'
        R = lambda d: (f'ROUND({c("rc0")}+SUMIFS({z("net")},{z("cls")},1,{z("c_i")},{i},{upto(z("date_u"), d)})'
                       f'+SUMIFS({w("e_rcv")},{w("c_i")},{i},{upto(w("date_u"), d)}),2)')
        W = lambda d: f'ROUND(SUMIFS({w("e_wo")},{w("c_i")},{i},{upto(w("date_u"), d)}),2)'
        f = {
            'i': i,
            'ok': f'=N({e("first")})',
            'name': g(f'{e("name")}&""', '""'), 'no': g(f'{e("no")}&""', '""'), 'cname': g(f'{e("cname")}&""', '""'),
            'site_i': g(f'N({e("site_i")})'), 'host_i': g(f'N({e("host_i")})'), 'own_i': g(f'N({e("own_i")})'),
            'amt': g(f'N({e("amt")})'), 'samt': g(f'N({e("samt_u")})', '-1'),
            'i0': g(f'N({e("i0")})'), 'rc0': g(f'N({e("rc0")})'), 'q0': g(f'N({e("q0")})'), 't0': g(f'N({e("t0")})'),
            'rel': g(f'N({e("rel")})'), 'due': g(f'N({e("due_u")})'), 'acc': g(f'N({e("acc_u")})'),
            'accb': g(f'N({e("accb_u")})'), 'setb': g(f'N({e("setb_u")})'),
            'Im0': g(I('月初前')), 'Im1': g(I('月末')), 'Iy0': g(I('年初前')),
            'Rm0': g(R('月初前')), 'Rm1': g(R('月末')), 'Ry0': g(R('年初前')),
            'Wm1': g(W('月末')), 'Wy0': g(W('年初前')),
            'Qm1': g(f'ROUND({c("q0")}+SUMIFS({cz("q_u")},{cz("c_i")},{i},{upto(cz("date_u"), "月末")}),2)'),
            'Xm1': g(f'ROUND(SUMIFS({cz("x_u")},{cz("c_i")},{i},{upto(cz("date_u"), "月末")}),2)'),
            'Tm1': g(f'IF(AND({c("rel")}>0,{c("rel")}<=月末),0,ROUND(MAX(0,{c("t0")}+SUMIFS({cz("t_u")},{cz("c_i")},{i},{upto(cz("date_u"), "月末")})'
                     f'-SUMIFS({w("e_rel")},{w("c_i")},{i},{upto(w("date_u"), "月末")})),2))'),
            'Fm1': g(f'ROUND(SUMIFS({x("fee")},{x("c_i")},{i},{x("use")},1,{upto(x("date_u"), "月末")})'
                     f'+SUMIFS({w("e_fee")},{w("c_i")},{i},{upto(w("date_u"), "月末")}),2)'),
            'wq': g(f'ROUND(SUMIFS({cz("w_u")},{cz("c_i")},{i},{upto(cz("date_u"), "月末")}),2)'),
            'wp': g(f'ROUND(SUMIFS({w("e_rcv")},{w("c_i")},{i},{upto(w("date_u"), "月末")}),2)'),
        }
        f['Pm1'] = g(f'ROUND({c("Qm1")}-{c("Xm1")}-{c("Tm1")},2)')
        f['owe_p'] = g(f'ROUND({c("Pm1")}-{c("Rm1")}-{c("Wm1")},2)')
        f['owe_i'] = g(f'ROUND({c("Im1")}-{c("Rm1")}-{c("Wm1")},2)')
        f['oy'] = g(f'ROUND({c("Iy0")}-{c("Ry0")}-{c("Wy0")},2)')
        f['rni'] = g(f'ROUND(MAX(0,{c("Rm1")}-{c("Im1")}),2)')
        f['ani'] = g(f'ROUND(MAX(0,{c("Im1")}-{c("Rm1")}-{c("Wm1")}),2)')
        for k, a_, b_ in (('invm', 'Im1', 'Im0'), ('invy', 'Im1', 'Iy0'), ('rcvm', 'Rm1', 'Rm0'), ('rcvy', 'Rm1', 'Ry0')):
            f[k] = g(f'ROUND({c(a_)}-{c(b_)},2)')
        base = f'IF({c("samt")}>=0,{c("samt")},{c("amt")})'
        f['ratio'] = g(f'IF({base}>0,{c("Rm1")}/{base},"")', '""')
        for t in (30, 90, 180, 365):
            cut = f'(月末-{t})'
            f[f'a{t}'] = g(f'ROUND(MAX(0,MIN({c("owe_i")},IF(开账前<={cut},{c("i0")},0)+SUMIFS({x("total")},{x("c_i")},{i},{x("use")},1,'
                           f'{upto(x("date_u"), cut)})-{c("Rm1")}-{c("Wm1")})),2)')
        owe = f'MAX({c("owe_p")},{c("owe_i")})'
        du = c('due')
        p1 = (f'IF(AND({du}>0,{owe}>0.005),IF(月末>{du},"已过截止日"&(月末-{du})&"天",IF({du}-月末<=N({rem}),"还有"&({du}-月末)&"天到截止日","")),"")')
        p2 = f'IF(AND({c("acc")}>0,{c("accb")}=0),"竣工验收表没领回","")'
        p3 = f'IF(AND({c("samt")}>=0,{c("setb")}=0),"结算书没领回","")'
        p4 = f'IF(AND({c("rel")}>月末,{c("rel")}-月末<=N({rem}),{c("Tm1")}>0.005),"保证金"&TEXT({c("rel")},"yyyy-m-d")&"到期","")'
        f['remind'] = g('MID(' + '&'.join(f'IF({p}="","","；"&{p})' for p in (p1, p2, p3, p4)) + ',2,200)', '""')
        st = c('samt')
        f['state'] = g(f'IF(AND({st}>=0,{c("Rm1")}+{c("Wm1")}>={st}-0.005),"已收齐",IF({st}>=0,"已结算",IF({c("acc")}>0,"已竣工",'
                       f'IF(OR({c("Qm1")}<>0,{c("Im1")}<>0,{c("Rm1")}<>0),"施工中","未开工"))))', '""')
        above = lambda k: f'${C[k]}${D0}:{C[k]}{rr - 1}'
        if i == 1:
            f['rs'] = f'=IF({ok}=0,0,1)'
            f['rsh'] = f'=IF({ok}=0,0,1)'
        else:
            f['rs'] = f'=IF({ok}=0,0,COUNTIFS({above("site_i")},{c("site_i")},{above("ok")},1)+1)'
            f['rsh'] = f'=IF({ok}=0,0,COUNTIFS({above("site_i")},{c("site_i")},{above("host_i")},{c("host_i")},{above("ok")},1)+1)'
        f['ks'] = f'=IF(AND({ok}=1,{c("site_i")}>0),{c("site_i")}*1000+{c("rs")},0)'
        f['ksh'] = f'=IF(AND({ok}=1,{c("site_i")}>0,{c("host_i")}>0),({c("site_i")}*100+{c("host_i")})*1000+{c("rsh")},0)'
        f['pf'] = f'=IF(AND({c("ksh")}>0,{c("rsh")}=1),1,0)'
        f['kp'] = cum(C, 'pf', 'kp', rr, D0)
        f['k'] = cum(C, 'ok', 'k', rr, D0)
        nz = lambda k: f'ABS({c(k)})>0.005'
        f['act_ar'] = f'=IF(AND({ok}=1,OR({nz("owe_p")},{nz("owe_i")},{nz("Im1")},{nz("Rm1")})),1,0)'
        f['k_ar'] = cum(C, 'act_ar', 'k_ar', rr, D0)
        f['act_inv'] = f'=IF(AND({ok}=1,OR({nz("Im1")},{nz("Rm1")})),1,0)'
        f['k_inv'] = cum(C, 'act_inv', 'k_inv', rr, D0)
        pf = c('pf')
        s_, h_ = c('site_i'), c('host_i')
        loc_ = lambda k: f'SUMIFS({col(k)},{col("site_i")},{s_},{col("host_i")},{h_},{col("ok")},1)'
        gp = lambda body: f'=IF({pf}=0,0,{body})'
        acct = HOFF
        f.update({
            'p_n': gp(f'COUNTIFS({col("site_i")},{s_},{col("host_i")},{h_},{col("ok")},1)'),
            'p_inv': gp(f'ROUND({loc_("Im1")},2)'), 'p_rcv': gp(f'ROUND({loc_("Rm1")},2)'), 'p_fee': gp(f'ROUND({loc_("Fm1")},2)'),
            'p_own': gp(f'ROUND(SUMIFS({z("net")},{z("acct_i")},{acct}+{h_},{z("cls")},1,{z("s_i")},{s_},{upto(z("date_u"), "月末")}),2)'),
            'p_ded': gp(f'ROUND(-SUMIFS({z("net")},{z("cls")},5,{z("gh")},{h_},{z("s_i")},{s_},{upto(z("date_u"), "月末")}),2)'),
            'p_dz': gp(f'ROUND(-SUMIFS({z("net")},{z("acct_i")},{acct}+{h_},{z("dz")},">0",{z("s_i")},{s_},{upto(z("date_u"), "月末")}),2)'),
            'p_in': gp(f'ROUND(SUMIFS({z("hx")},{z("hh")},{h_},{z("s_i")},{s_},{z("hx")},">0",{upto(z("date_u"), "月末")}),2)'),
            'p_out': gp(f'ROUND(-SUMIFS({z("hx")},{z("hh")},{h_},{z("s_i")},{s_},{z("hx")},"<0",{upto(z("date_u"), "月末")}),2)'),
            'p_bal': gp(f'ROUND(SUMIFS({z("net")},{z("acct_i")},{acct}+{h_},{z("s_i")},{s_},{upto(z("date_u"), "月末")})'
                        f'-SUMIFS({z("net")},{z("peer_i")},{acct}+{h_},{z("s_i")},{s_},{upto(z("date_u"), "月末")}),2)'),
        })
        f['p_undue'] = gp(f'ROUND({c("p_fee")}-{c("p_ded")},2)')
        f['p_net'] = gp(f'ROUND({c("p_bal")}-{c("p_undue")},2)')
        _put(ws, rr, C, f, HD_TEXT, HD_INT, HD_DATE)
    _names('hd', HD, C, last)
    ws.column_dimensions[C['name']].width = 14


# ===================================================================================== 挂靠底稿
KD_COLS = [('h', '序'), ('name', '名称'), ('open', '期初余额'), ('Bm0', '账上月初前'), ('Bm1', '账上月末'), ('By0', '账上年初前'),
           ('Fm0', '应扣月初前'), ('Fm1', '应扣月末'), ('Fy0', '应扣年初前'), ('Km0', '已扣月初前'), ('Km1', '已扣月末'), ('Ky0', '已扣年初前'),
           ('Nm0', '还欠月初前'), ('Nm1', '还欠月末'), ('Ny0', '还欠年初前'), ('nct', '合同数'), ('ns', '工地数'), ('bal0', '没分工地的账上'),
           ('Blo', '账上期初'), ('Flo', '应扣期初'), ('Klo', '已扣期初'), ('own', '业主付款'), ('tin', '我方转入'), ('dz', '代付'), ('tout', '转回'),
           ('fgl', '应扣管理费'), ('ftax', '应扣税费'), ('fadj', '调整'), ('ded', '已扣'), ('op', '期初还欠'), ('cl', '期末还欠'), ('oth', '其他'),
           ('act', '列'), ('k', '累计'), ('kn', '名称累计')]
KD_TEXT = {'name'}
KD_INT = {'h', 'nct', 'ns', 'act', 'k', 'kn'}


def build_kd(ws, r):
    C = _sheet(ws, '挂靠底稿（隐藏）：每家挂靠单位一行：它账上替我们存着的钱（资金台帐）、按开票应扣的管理费税费、已扣的、还欠我们的；'
                   '挂靠单位往来那张表选的期间（挂期前～挂期末）的收支', KD_COLS)
    last = D0 + NH - 1
    x, z, w = r.xx, r.zj, r.wt
    for h in range(1, NH + 1):
        rr = D0 + h - 1
        c = lambda k: f'{C[k]}{rr}'
        a = HOFF + h
        B = lambda d: (f'ROUND({c("open")}+SUMIFS({z("net")},{z("acct_i")},{a},{upto(z("date_u"), d)})'
                       f'-SUMIFS({z("net")},{z("peer_i")},{a},{upto(z("date_u"), d)}),2)')
        F = lambda d: (f'ROUND(SUMIFS({x("fee")},{x("ch")},{h},{x("use")},1,{upto(x("date_u"), d)})'
                       f'+SUMIFS({w("e_fee")},{w("ch")},{h},{upto(w("date_u"), d)}),2)')
        K = lambda d: f'ROUND(-SUMIFS({z("net")},{z("cls")},5,{z("gh")},{h},{upto(z("date_u"), d)}),2)'
        pr = lambda rg: per(rg, '挂期前', '挂期末')
        f = {
            'h': h,
            'name': f'=TRIM(INDEX({r.gk("name")},{h})&"")',
            'open': f'=IF({c("name")}="",0,N(INDEX({r.gk("open")},{h})))',
            'Bm0': '=' + B('月初前'), 'Bm1': '=' + B('月末'), 'By0': '=' + B('年初前'),
            'Fm0': '=' + F('月初前'), 'Fm1': '=' + F('月末'), 'Fy0': '=' + F('年初前'),
            'Km0': '=' + K('月初前'), 'Km1': '=' + K('月末'), 'Ky0': '=' + K('年初前'),
            'Blo': '=' + B('挂期前'), 'Flo': '=' + F('挂期前'), 'Klo': '=' + K('挂期前'),
            'nct': f'=COUNTIFS(hd_host_i,{h},hd_ok,1)',
            'ns': f'=COUNTIFS(hd_host_i,{h},hd_pf,1)',
            'bal0': (f'=ROUND({c("open")}+SUMIFS({z("net")},{z("acct_i")},{a},{z("s_i")},0,{upto(z("date_u"), "月末")})'
                     f'-SUMIFS({z("net")},{z("peer_i")},{a},{z("s_i")},0,{upto(z("date_u"), "月末")}),2)'),
            'own': f'=ROUND(SUMIFS({z("net")},{z("acct_i")},{a},{z("cls")},1,{pr(z("date_u"))}),2)',
            'tin': f'=ROUND(SUMIFS({z("hx")},{z("hh")},{h},{z("hx")},">0",{pr(z("date_u"))}),2)',
            'dz': f'=ROUND(-SUMIFS({z("net")},{z("acct_i")},{a},{z("dz")},">0",{pr(z("date_u"))}),2)',
            'tout': f'=ROUND(-SUMIFS({z("hx")},{z("hh")},{h},{z("hx")},"<0",{pr(z("date_u"))}),2)',
            'fgl': (f'=ROUND(SUMIFS({x("gl")},{x("ch")},{h},{x("use")},1,{pr(x("date_u"))})'
                    f'+SUMIFS({x("qt")},{x("ch")},{h},{x("use")},1,{pr(x("date_u"))}),2)'),
            'ftax': f'=ROUND(SUMIFS({x("fee")},{x("ch")},{h},{x("use")},1,{pr(x("date_u"))})-{c("fgl")},2)',
            'fadj': f'=ROUND(SUMIFS({w("e_fee")},{w("ch")},{h},{pr(w("date_u"))}),2)',
        }
        for p_ in ('m0', 'm1', 'y0'):
            f['N' + p_] = f'=ROUND({c("B" + p_)}-{c("F" + p_)}+{c("K" + p_)},2)'
        f['ded'] = f'=ROUND({K("挂期末")}-{c("Klo")},2)'
        f['op'] = f'=ROUND({c("Blo")}-{c("Flo")}+{c("Klo")},2)'
        f['cl'] = f'=ROUND({B("挂期末")}-{F("挂期末")}+{K("挂期末")},2)'
        f['oth'] = (f'=ROUND({c("cl")}-({c("op")}+{c("own")}+{c("tin")}-{c("dz")}-{c("tout")}-{c("fgl")}-{c("ftax")}-{c("fadj")}),2)')
        f['act'] = f'=IF({c("name")}<>"",1,0)'
        f['k'] = cum(C, 'act', 'k', rr, D0)
        f['kn'] = cum(C, 'act', 'kn', rr, D0)
        _put(ws, rr, C, f, KD_TEXT, KD_INT)
    _names('kd', KD, C, last)


# ===================================================================================== 单位底稿 (+ 借款)
DD_COLS = [('u', '序'), ('name', '名称'), ('tc', '类型码'), ('typ', '类型'), ('need', '要票'), ('term', '账期'), ('ap0', '期初应付'), ('wl0', '期初往来'),
           ('ln0', '期初借款'), ('inv0', '期初未收票'), ('contact', '联系人'), ('phone', '电话'),
           ('APm0', '应付月初前'), ('APm1', '应付月末'), ('APy0', '应付年初前'), ('reg_m', '本月应付'), ('reg_y', '本年应付'),
           ('pus_m', '本月我们付'), ('pus_y', '本年我们付'), ('pho_m', '本月挂靠付'), ('pho_y', '本年挂靠付'), ('pow_m', '本月业主代付'),
           ('pow_y', '本年业主代付'), ('padj_m', '本月其他抵扣'), ('padj_y', '本年其他抵扣'), ('paid_c', '累计付'), ('u0', '到期没付'),
           ('u30', '到期30'), ('u90', '到期90'), ('last', '最近付款'),
           ('WLm1', '往来月末'), ('WLy0', '往来年初前'), ('wl_up', '本年往来付出'), ('wl_dn', '本年往来收回'), ('wl_adj', '本年往来调整'),
           ('LNm1', '借款月末'), ('LNy0', '借款年初前'), ('ln_lent', '本年借出'), ('ln_back', '本年收回'), ('ln_borrow', '本年借入'),
           ('ln_repay', '本年归还'), ('ln_off', '本年抵扣'), ('ln_wo', '本年核销'), ('ln_due', '最早约定还款日'), ('ln_state', '借款状态'),
           ('need_c', '要票的应付'), ('invd_c', '已收票'), ('ninv', '未收票'), ('pni', '已付未收票'), ('invm', '本月收票'), ('invy', '本年收票'),
           ('s_reg', '工地应付'), ('s_pus', '工地我们付'), ('s_pho', '工地挂靠付'), ('s_pow', '工地业主代付'), ('s_padj', '工地其他抵扣'),
           ('s_bal', '工地余额'), ('t_need', '工地要票'), ('t_invd', '工地已收票'), ('t_paid', '工地已付'), ('t_ninv', '工地未收票'),
           ('t_pni', '工地已付未收票'),
           ('o_n', '业主合同数'), ('o_inv', '业主已开票'), ('o_rcv', '业主已收'), ('o_oi', '业主欠款按开票'), ('o_op', '业主欠款按进度'),
           ('o_rni', '业主已收未开票'), ('o_a30', '业主账龄30'), ('o_a90', '业主账龄90'), ('o_a180', '业主账龄180'), ('o_a365', '业主账龄365'),
           ('act_o', '列业主'), ('k_o', '累计业主'),
           ('act_ap', '列应付'), ('k_ap', '累计应付'), ('act_inv', '列发票'), ('k_inv', '累计发票'), ('act_wl', '列往来'), ('k_wl', '累计往来'),
           ('act_ln', '列借款'), ('k_ln', '累计借款'), ('act_s', '列工地应付'), ('k_s', '累计工地应付'), ('act_t', '列工地发票'),
           ('k_t', '累计工地发票'), ('kn', '名称累计')]
DD_TEXT = {'name', 'typ', 'contact', 'phone', 'ln_state'}
DD_INT = {'u', 'tc', 'need', 'term', 'act_ap', 'k_ap', 'act_inv', 'k_inv', 'act_wl', 'k_wl', 'act_ln', 'k_ln', 'act_s', 'k_s', 'act_t', 'k_t',
          'kn', 'o_n', 'act_o', 'k_o'}
DD_DATE = {'last', 'ln_due'}
JD_COLS = [('j', '序'), ('ok', '有效'), ('no', '编号'), ('u_i', '单位序'), ('who', '对方'), ('tc', '类型码'), ('typ', '类型'), ('date', '借款日'),
           ('amt', '约定金额'), ('rate', '年利率'), ('due', '约定还款日'), ('lent', '借出借入'), ('back', '已还'), ('off', '抵扣核销'), ('bal', '没还的'),
           ('state', '状态'), ('note', '备注'), ('k', '累计')]
JD_START = None                       # set after DD_COLS: two columns right of the last unit column


def build_dd(ws, r):
    C = _sheet(ws, '单位底稿（隐藏）：每个往来单位一行：应付（我们付的、挂靠单位付的、业主代付的、抵扣的）、到期没付、往来款、借款、发票；'
                   f'应付工地、发票工地是应付账款、发票跟踪选的工地；右边（{CL(len(DD_COLS) + 3)} 起）每笔借款一行', DD_COLS)
    last = D0 + NU - 1
    y, z, w, j = r.yf, r.zj, r.wt, r.jx
    yr = lambda rg: per(rg, '年初前', '月末')
    mo = lambda rg: per(rg, '月初前', '月末')
    to = lambda rg: upto(rg, '月末')
    for u in range(1, NU + 1):
        rr = D0 + u - 1
        c = lambda k: f'{C[k]}{rr}'
        e = lambda k: f'INDEX({r.dw(k)},{u})'
        nmv = c('name')
        AP = lambda d: (f'ROUND({c("ap0")}+SUMIFS({y("amt_u")},{y("u_i")},{u},{upto(y("date_u"), d)})'
                        f'+SUMIFS({z("net")},{z("cls")},2,{z("u_i")},{u},{upto(z("date_u"), d)})+SUMIFS({w("e_ap")},{w("u_i")},{u},{upto(w("date_u"), d)}),2)')
        pay = lambda acct, p: f'ROUND(-SUMIFS({z("net")},{z("cls")},2,{z("u_i")},{u},{z("acct_i")},"{acct}",{p(z("date_u"))}),2)'
        f = {
            'u': u,
            'name': f'=TRIM({e("name")}&"")',
            'tc': f'=IF({nmv}="",0,N({e("tc")}))',
            'typ': f'=TRIM({e("typ")}&"")',
            'need': f'=IF({nmv}="",0,N({e("need_u")}))',
            'term': f'=IF({nmv}="",0,N({e("term_u")}))',
            'ap0': f'=IF({nmv}="",0,N({e("ap0")}))', 'wl0': f'=IF({nmv}="",0,N({e("wl0")}))', 'ln0': f'=IF({nmv}="",0,N({e("ln0")}))',
            'inv0': f'=IF({nmv}="",0,N({e("inv0")}))',
            'contact': f'=TRIM({e("contact")}&"")', 'phone': f'=TRIM({e("phone")}&"")',
            'APm0': '=' + AP('月初前'), 'APm1': '=' + AP('月末'), 'APy0': '=' + AP('年初前'),
            'reg_m': f'=ROUND(SUMIFS({y("amt_u")},{y("u_i")},{u},{mo(y("date_u"))}),2)',
            'reg_y': f'=ROUND(SUMIFS({y("amt_u")},{y("u_i")},{u},{yr(y("date_u"))}),2)',
            'pus_m': '=' + pay(f'<={HOFF}', mo), 'pus_y': '=' + pay(f'<={HOFF}', yr),
            'pho_m': '=' + pay(f'>{HOFF}', mo), 'pho_y': '=' + pay(f'>{HOFF}', yr),
            'pow_m': f'=ROUND(-SUMIFS({w("e_ap")},{w("u_i")},{u},{w("tc")},1,{mo(w("date_u"))}),2)',
            'pow_y': f'=ROUND(-SUMIFS({w("e_ap")},{w("u_i")},{u},{w("tc")},1,{yr(w("date_u"))}),2)',
            'padj_m': f'=ROUND(-SUMIFS({w("e_ap")},{w("u_i")},{u},{w("tc")},"<>1",{mo(w("date_u"))}),2)',
            'padj_y': f'=ROUND(-SUMIFS({w("e_ap")},{w("u_i")},{u},{w("tc")},"<>1",{yr(w("date_u"))}),2)',
            'paid_c': (f'=ROUND(-SUMIFS({z("net")},{z("cls")},2,{z("u_i")},{u},{to(z("date_u"))})'
                       f'-SUMIFS({w("e_ap")},{w("u_i")},{u},{to(w("date_u"))}),2)'),
            'last': f'=_xlfn.MAXIFS({z("date_u")},{z("u_i")},{u},{z("cls")},2,{to(z("date_u"))})',
        }
        for t, key in ((0, 'u0'), (30, 'u30'), (90, 'u90')):
            cut = f'(月末-{t}-{c("term")})'
            f[key] = (f'=ROUND(MAX(0,MIN({c("APm1")},IF(开账前+{c("term")}<=月末-{t},{c("ap0")},0)+SUMIFS({y("amt_u")},{y("u_i")},{u},'
                      f'{upto(y("date_u"), cut)})-{c("paid_c")})),2)')
        WL = lambda d: (f'ROUND({c("wl0")}-SUMIFS({z("net")},{z("cls")},11,{z("u_i")},{u},{upto(z("date_u"), d)})'
                        f'+SUMIFS({w("e_wl")},{w("u_i")},{u},{upto(w("date_u"), d)}),2)')
        LN = lambda d: (f'ROUND({c("ln0")}-SUMIFS({z("net")},{z("cls")},">=7",{z("cls")},"<=10",{z("u_i")},{u},{upto(z("date_u"), d)})'
                        f'+SUMIFS({w("e_ln")},{w("u_i")},{u},{upto(w("date_u"), d)}),2)')
        zc = lambda cls, sign, p: f'ROUND({sign}SUMIFS({z("net")},{z("cls")},{cls},{z("u_i")},{u},{p(z("date_u"))}),2)'
        f.update({
            'WLm1': '=' + WL('月末'), 'WLy0': '=' + WL('年初前'),
            'wl_up': f'=ROUND(-SUMIFS({z("net")},{z("cls")},11,{z("u_i")},{u},{z("net")},"<0",{yr(z("date_u"))}),2)',
            'wl_dn': f'=ROUND(SUMIFS({z("net")},{z("cls")},11,{z("u_i")},{u},{z("net")},">0",{yr(z("date_u"))}),2)',
            'wl_adj': f'=ROUND(SUMIFS({w("e_wl")},{w("u_i")},{u},{yr(w("date_u"))}),2)',
            'LNm1': '=' + LN('月末'), 'LNy0': '=' + LN('年初前'),
            'ln_lent': '=' + zc(7, '-', yr), 'ln_back': '=' + zc(8, '', yr), 'ln_borrow': '=' + zc(9, '', yr), 'ln_repay': '=' + zc(10, '-', yr),
            'ln_off': f'=ROUND(SUMIFS({w("X")},{w("u_i")},{u},{w("tc")},3,{yr(w("date_u"))}),2)',
            'ln_wo': f'=ROUND(SUMIFS({w("X")},{w("u_i")},{u},{w("tc")},6,{yr(w("date_u"))}),2)',
            'need_c': f'=ROUND({c("inv0")}+SUMIFS({y("amt_u")},{y("u_i")},{u},{y("need_u")},1,{to(y("date_u"))}),2)',
            'invd_c': f'=ROUND(SUMIFS({j("total")},{j("u_i")},{u},{j("use")},1,{to(j("date_u"))}),2)',
            'invm': f'=ROUND(SUMIFS({j("total")},{j("u_i")},{u},{j("use")},1,{mo(j("date_u"))}),2)',
            'invy': f'=ROUND(SUMIFS({j("total")},{j("u_i")},{u},{j("use")},1,{yr(j("date_u"))}),2)',
        })
        jd = lambda k: f'${JDc[k]}${D0}:${JDc[k]}${D0 + NJ - 1}'
        f['ln_due'] = f'=_xlfn.MINIFS({jd("due")},{jd("u_i")},{u},{jd("bal")},">0.005",{jd("due")},">0")'
        f['ln_state'] = f'=IF({c("ln_due")}=0,"",IF({c("ln_due")}<月末,"逾期","未到期"))'
        f['ninv'] = f'=ROUND({c("need_c")}-{c("invd_c")},2)'
        f['pni'] = f'=IF({c("need")}=0,0,ROUND(MAX(0,{c("inv0")}+{c("paid_c")}-{c("invd_c")}),2))'
        # the site views (应付账款 ② picks 应付工地, 发票跟踪 ③ picks 票工地; 0 = nothing picked)
        sv = lambda rg_s, s_: f'{rg_s},{s_}'
        f.update({
            's_reg': f'=IF(应付工地=0,0,ROUND(SUMIFS({y("amt_u")},{y("u_i")},{u},{sv(y("s_i"), "应付工地")},{to(y("date_u"))}),2))',
            's_pus': (f'=IF(应付工地=0,0,ROUND(-SUMIFS({z("net")},{z("cls")},2,{z("u_i")},{u},{sv(z("s_i"), "应付工地")},{z("acct_i")},"<={HOFF}",'
                      f'{to(z("date_u"))}),2))'),
            's_pho': (f'=IF(应付工地=0,0,ROUND(-SUMIFS({z("net")},{z("cls")},2,{z("u_i")},{u},{sv(z("s_i"), "应付工地")},{z("acct_i")},">{HOFF}",'
                      f'{to(z("date_u"))}),2))'),
            's_pow': f'=IF(应付工地=0,0,ROUND(-SUMIFS({w("e_ap")},{w("u_i")},{u},{sv(w("s_i"), "应付工地")},{w("tc")},1,{to(w("date_u"))}),2))',
            's_padj': f'=IF(应付工地=0,0,ROUND(-SUMIFS({w("e_ap")},{w("u_i")},{u},{sv(w("s_i"), "应付工地")},{w("tc")},"<>1",{to(w("date_u"))}),2))',
            't_need': f'=IF(票工地=0,0,ROUND(SUMIFS({y("amt_u")},{y("u_i")},{u},{y("need_u")},1,{sv(y("s_i"), "票工地")},{to(y("date_u"))}),2))',
            't_invd': f'=IF(票工地=0,0,ROUND(SUMIFS({j("total")},{j("u_i")},{u},{j("use")},1,{sv(j("s_i"), "票工地")},{to(j("date_u"))}),2))',
            't_paid': (f'=IF(票工地=0,0,ROUND(-SUMIFS({z("net")},{z("cls")},2,{z("u_i")},{u},{sv(z("s_i"), "票工地")},{to(z("date_u"))})'
                       f'-SUMIFS({w("e_ap")},{w("u_i")},{u},{sv(w("s_i"), "票工地")},{to(w("date_u"))}),2))'),
        })
        f['s_bal'] = f'=ROUND({c("s_reg")}-{c("s_pus")}-{c("s_pho")}-{c("s_pow")}-{c("s_padj")},2)'
        f['t_ninv'] = f'=ROUND({c("t_need")}-{c("t_invd")},2)'
        f['t_pni'] = f'=IF({c("need")}=0,0,ROUND(MAX(0,{c("t_paid")}-{c("t_invd")}),2))'
        f['o_n'] = f'=COUNTIFS(hd_own_i,{u},hd_ok,1)'
        for k_, src in (('o_inv', 'Im1'), ('o_rcv', 'Rm1'), ('o_oi', 'owe_i'), ('o_op', 'owe_p'), ('o_rni', 'rni'), ('o_a30', 'a30'),
                        ('o_a90', 'a90'), ('o_a180', 'a180'), ('o_a365', 'a365')):
            f[k_] = f'=IF({c("o_n")}=0,0,ROUND(SUMIFS(hd_{src},hd_own_i,{u},hd_ok,1),2))'
        nz = lambda k: f'ABS({c(k)})>0.005'
        f['act_o'] = f'=IF(AND({nmv}<>"",{c("o_n")}>0),1,0)'
        f['act_ap'] = (f'=IF(AND({nmv}<>"",OR({nz("APy0")},{nz("reg_y")},{nz("pus_y")},{nz("pho_y")},{nz("pow_y")},{nz("padj_y")},'
                       f'{nz("APm1")})),1,0)')
        f['act_inv'] = (f'=IF(AND({nmv}<>"",OR({c("need")}=1,{nz("invd_c")}),OR({nz("need_c")},{nz("invd_c")},{nz("pni")},{nz("ninv")})),1,0)')
        f['act_wl'] = f'=IF(AND({nmv}<>"",OR({nz("WLy0")},{nz("wl_up")},{nz("wl_dn")},{nz("wl_adj")},{nz("WLm1")})),1,0)'
        f['act_ln'] = (f'=IF(AND({nmv}<>"",OR({nz("LNy0")},{nz("ln_lent")},{nz("ln_back")},{nz("ln_borrow")},{nz("ln_repay")},{nz("ln_off")},'
                       f'{nz("ln_wo")},{nz("LNm1")})),1,0)')
        f['act_s'] = f'=IF(AND({nmv}<>"",OR({nz("s_reg")},{nz("s_pus")},{nz("s_pho")},{nz("s_pow")},{nz("s_padj")})),1,0)'
        f['act_t'] = f'=IF(AND({nmv}<>"",OR({c("need")}=1,{nz("t_invd")}),OR({nz("t_need")},{nz("t_invd")},{nz("t_paid")})),1,0)'
        for a_, k_ in (('act_ap', 'k_ap'), ('act_inv', 'k_inv'), ('act_wl', 'k_wl'), ('act_ln', 'k_ln'), ('act_s', 'k_s'), ('act_t', 'k_t'),
                       ('act_o', 'k_o')):
            f[k_] = cum(C, a_, k_, rr, D0)
        f['kn'] = f'={"0" if rr == D0 else C["kn"] + str(rr - 1)}+IF({nmv}<>"",1,0)'
        _put(ws, rr, C, f, DD_TEXT, DD_INT, DD_DATE)
    _names('dd', DD, C, last)
    # ---- 借款 (one row per registered loan), from column CD
    for k, h in JD_COLS:
        head(ws, 5, JDc[k], h, helper=True)
    for jj in range(1, NJ + 1):
        rr = D0 + jj - 1
        c = lambda k: f'{JDc[k]}{rr}'
        e = lambda k: f'INDEX({r.jk(k)},{jj})'
        ok = c('ok')
        g = lambda body, z_='0': f'=IF({ok}=0,{z_},{body})'
        zs = lambda cls: f'SUMIFS({z("net")},{z("l_i")},{jj},{z("cls")},{cls},{to(z("date_u"))})'
        f = {
            'j': jj, 'ok': f'=N({e("first")})',
            'no': g(f'{e("no")}&""', '""'), 'u_i': g(f'N({e("u_i")})'), 'who': g(f'{e("who")}&""', '""'),
            'tc': g(f'N({e("tc")})'), 'typ': g(f'{e("typ")}&""', '""'), 'date': g(f'N({e("date_u")})'), 'amt': g(f'N({e("amt")})'),
            'rate': g(f'IF(ISNUMBER({e("rate")}),{e("rate")},"")', '""'), 'due': g(f'N({e("due_u")})'), 'note': g(f'{e("note")}&""', '""'),
        }
        pre = f'IF(AND({c("date")}>0,{c("date")}<开账日期),{c("amt")},0)'
        f['lent'] = g(f'ROUND({pre}+IF({c("tc")}=2,{zs(9)},-{zs(7)}),2)')
        f['back'] = g(f'ROUND(IF({c("tc")}=2,-{zs(10)},{zs(8)}),2)')
        f['off'] = g(f'ROUND(SUMIFS({w("X")},{w("l_i")},{jj},{w("tc")},3,{to(w("date_u"))})+SUMIFS({w("X")},{w("l_i")},{jj},{w("tc")},6,{to(w("date_u"))}),2)')
        f['bal'] = g(f'ROUND({c("lent")}-{c("back")}-{c("off")},2)')
        du = c('due')
        f['state'] = g(f'IF({c("bal")}<=0.005,IF({c("lent")}>0.005,"已还清","还没借"),IF(AND({du}>0,{du}<月末),"逾期"&(月末-{du})&"天",'
                       f'IF({du}>0,"还有"&({du}-月末)&"天到期","没约定还款日")))', '""')
        f['k'] = f'={"0" if jj == 1 else JDc["k"] + str(rr - 1)}+{ok}'
        for k, v in f.items():
            helper(ws, rr, JDc[k], v, None if k in ('no', 'who', 'typ', 'state', 'note') else INT if k in ('j', 'ok', 'u_i', 'tc', 'k')
                   else DATE if k in ('date', 'due') else PCT2 if k == 'rate' else MONEY)
    for k in JDc:
        nm(f'jd_{k}', loc(DD, JDc[k], D0, D0 + NJ - 1))


JD_START = CL(len(DD_COLS) + 3)
JDc = cols_of(JD_COLS, start=CI(JD_START))


# ===================================================================================== 工地底稿
SD_COLS = [('s', '序'), ('name', '名称'), ('full', '全称'), ('owner', '甲方'), ('status', '状态'), ('cost0', '开账前成本'), ('nct', '合同数'),
           ('camt', '合同金额'), ('Qm1', '确认产值'), ('Im1', '已开票月末'), ('i0', '开账时已开票'), ('Im', '本月开票'), ('Iy', '本年开票'),
           ('Ic', '开账以来开票'), ('Rm1', '已收月末'), ('Rm', '本月收款'), ('Ry', '本年收款'), ('owe_i', '欠款按开票'), ('owe_p', '欠款按进度'),
           ('Tm1', '暂扣保证金'), ('Cm0', '成本月初前'), ('Cm1', '成本月末'), ('Cy0', '成本年初前'), ('Fm0', '费税月初前'), ('Fm1', '费税月末'),
           ('Fy0', '费税年初前'), ('costm', '本月成本'), ('costy', '本年成本'), ('costc', '开账以来成本'), ('feem', '本月费税'), ('feey', '本年费税'),
           ('feec', '开账以来费税'), ('gpm', '本月毛利'), ('gpy', '本年毛利'), ('gpc', '开账以来毛利'), ('gpt', '开工累计毛利'),
           ('act', '列'), ('k', '累计'), ('kn', '名称累计')]
SD_TEXT = {'name', 'full', 'owner', 'status'}
SD_INT = {'s', 'nct', 'act', 'k', 'kn'}


def site_cost(r, s, d):
    """all costs of site s up to day d (registered payables, 工地费用 paid, 往来调整 costs, the fees and taxes of the invoices)"""
    y, z, w, x = r.yf, r.zj, r.wt, r.xx
    return (f'SUMIFS({y("amt_u")},{y("s_i")},{s},{upto(y("date_u"), d)})-SUMIFS({z("net")},{z("cls")},3,{z("s_i")},{s},{upto(z("date_u"), d)})'
            f'+SUMIFS({w("e_cost")},{w("s_i")},{s},{upto(w("date_u"), d)})+{site_fee(r, s, d)}')


def site_fee(r, s, d):
    x, w = r.xx, r.wt
    return f'SUMIFS({x("fee")},{x("s_i")},{s},{x("use")},1,{upto(x("date_u"), d)})+SUMIFS({w("e_fee")},{w("s_i")},{s},{upto(w("date_u"), d)})'


def build_sd(ws, r):
    C = _sheet(ws, '工地底稿（隐藏）：每个工地一行：合同、确认产值、开票、收款、欠款，成本费用（含挂靠单位按开票算的管理费税费）、毛利', SD_COLS)
    last = D0 + NS - 1
    hc = lambda k: f'hd_{k}'
    for s in range(1, NS + 1):
        rr = D0 + s - 1
        c = lambda k: f'{C[k]}{rr}'
        e = lambda k: f'INDEX({r.gd(k)},{s})'
        hs = lambda k: f'ROUND(SUMIFS({hc(k)},hd_site_i,{s},hd_ok,1),2)'
        f = {
            's': s,
            'name': f'=TRIM({e("name")}&"")', 'full': f'=TRIM({e("full")}&"")', 'owner': f'=TRIM({e("owner")}&"")',
            'status': f'=IF({c("name")}="","",IF(TRIM({e("status")}&"")="","在建",TRIM({e("status")}&"")))',
            'cost0': f'=IF({c("name")}="",0,N({e("cost0")}))',
            'nct': f'=COUNTIFS(hd_site_i,{s},hd_ok,1)', 'camt': '=' + hs('amt'), 'Qm1': '=' + hs('Qm1'), 'Im1': '=' + hs('Im1'),
            'i0': '=' + hs('i0'), 'Im': '=' + hs('invm'), 'Iy': '=' + hs('invy'), 'Rm1': '=' + hs('Rm1'), 'Rm': '=' + hs('rcvm'),
            'Ry': '=' + hs('rcvy'), 'owe_i': '=' + hs('owe_i'), 'owe_p': '=' + hs('owe_p'), 'Tm1': '=' + hs('Tm1'),
        }
        f['Ic'] = f'=ROUND({c("Im1")}-{c("i0")},2)'
        for p_, d in (('m0', '月初前'), ('m1', '月末'), ('y0', '年初前')):
            f['C' + p_] = f'=ROUND({site_cost(r, s, d)},2)'
            f['F' + p_] = f'=ROUND({site_fee(r, s, d)},2)'
        f.update({
            'costm': f'=ROUND({c("Cm1")}-{c("Cm0")},2)', 'costy': f'=ROUND({c("Cm1")}-{c("Cy0")},2)', 'costc': f'={c("Cm1")}',
            'feem': f'=ROUND({c("Fm1")}-{c("Fm0")},2)', 'feey': f'=ROUND({c("Fm1")}-{c("Fy0")},2)', 'feec': f'={c("Fm1")}',
            'gpm': f'=ROUND({c("Im")}-{c("costm")},2)', 'gpy': f'=ROUND({c("Iy")}-{c("costy")},2)', 'gpc': f'=ROUND({c("Ic")}-{c("costc")},2)',
            'gpt': f'=ROUND({c("Im1")}-{c("costc")}-{c("cost0")},2)',
        })
        f['act'] = f'=IF({c("name")}<>"",1,0)'
        f['k'] = cum(C, 'act', 'k', rr, D0)
        f['kn'] = cum(C, 'act', 'kn', rr, D0)
        _put(ws, rr, C, f, SD_TEXT, SD_INT)
    _names('sd', SD, C, last)


# ===================================================================================== 月度底稿
MD_PERIODS = ([(f'{m}月', f'月界{m - 1}', f'月界{m}') for m in range(1, 13)]
              + [('本月', '月初前', '月末'), ('本年', '年初前', '月末'), ('开账以来', '开账前', '月末'), ('开账至年初', '开账前', '年初前')])
PL = [('inv', '一、工程收入（开票，含税）'), ('c_site', '  减：工地成本（材料、机械、人工、分包等）'), ('c_tax', '      工地税费'),
      ('fee_tax', '      挂靠单位按开票算的税金'), ('fee_gl', '      挂靠单位的管理费、其他费用'), ('gp', '二、工地毛利'),
      ('gpr', '  毛利率'), ('c_co', '  减：公司费用'), ('bad', '      坏账损失'), ('oi', '  加：其他收入'), ('np', '三、净利润'),
      ('rcv', '收到工程款（含业主代付）'), ('pay', '付供应商、班组款'), ('cash', '月底：自己账户的资金'), ('hostnet', '月底：挂靠单位还欠我们'),
      ('ar', '月底：应收工程款（按开票）'), ('ap', '月底：应付供应商、班组'), ('wl', '月底：往来款（对方欠我们为正）'),
      ('ln', '月底：借款（借出为正、借入为负）')]
PL_ROW = {k: 6 + i for i, (k, _) in enumerate(PL)}
BAL_KEYS = ('cash', 'hostnet', 'ar', 'ap', 'wl', 'ln')


def md_col(j):
    """column of period j (0-based) in 月度底稿"""
    return CL(2 + j)


def build_md(ws, r):
    ws['A1'] = '月度底稿（隐藏）：利润表每一行、收付款、月底余额 × 每一期（1～12 月、本月、本年、开账以来、开账至年初）；第 4、5 行是这一期的头尾（不含头、含尾）'
    head(ws, 3, 'A', '期间', helper=True)
    head(ws, 4, 'A', '从（不含）', helper=True)
    head(ws, 5, 'A', '到（含）', helper=True)
    x, y, z, w = r.xx, r.yf, r.zj, r.wt
    for j, (lab, lo, hi) in enumerate(MD_PERIODS):
        cl = md_col(j)
        head(ws, 3, cl, lab, helper=True)
        helper(ws, 4, cl, f'={lo}', DATE)
        helper(ws, 5, cl, f'={hi}', DATE)
        L_, H_ = f'{cl}$4', f'{cl}$5'
        pr = lambda rng_: per(rng_, L_, H_)
        to = lambda rng_: upto(rng_, H_)
        c = lambda k: f'{cl}{PL_ROW[k]}'
        site_c = lambda kk: (f'SUMIFS({y("amt_u")},{y("s_i")},">0",{y("kk")},"{kk}",{pr(y("date_u"))})'
                             f'-SUMIFS({z("net")},{z("cls")},3,{z("kk")},"{kk}",{pr(z("date_u"))})'
                             f'+SUMIFS({w("e_cost")},{w("s_i")},">0",{w("kk")},"{kk}",{pr(w("date_u"))})')
        gl = (f'SUMIFS({x("gl")},{x("use")},1,{pr(x("date_u"))})+SUMIFS({x("qt")},{x("use")},1,{pr(x("date_u"))})'
              f'+SUMIFS({w("e_fee")},{w("fxc")},">=7",{pr(w("date_u"))})')
        f = {
            'inv': f'=ROUND(SUMIFS({x("total")},{x("c_i")},">0",{x("use")},1,{pr(x("date_u"))}),2)',
            'c_site': f'=ROUND({site_c("<>2")},2)',
            'c_tax': f'=ROUND({site_c("2")},2)',
            'fee_gl': f'=ROUND({gl},2)',
            'fee_tax': (f'=ROUND(SUMIFS({x("fee")},{x("use")},1,{pr(x("date_u"))})+SUMIFS({w("e_fee")},{pr(w("date_u"))})-{c("fee_gl")},2)'),
            'c_co': (f'=ROUND(SUMIFS({y("amt_u")},{y("s_i")},0,{pr(y("date_u"))})-SUMIFS({z("net")},{z("cls")},4,{pr(z("date_u"))})'
                     f'+SUMIFS({w("e_cost")},{w("s_i")},0,{pr(w("date_u"))}),2)'),
            'bad': f'=ROUND(SUMIFS({w("e_bad")},{pr(w("date_u"))}),2)',
            'oi': f'=ROUND(SUMIFS({z("net")},{z("cls")},12,{pr(z("date_u"))}),2)',
            'rcv': f'=ROUND(SUMIFS({z("net")},{z("cls")},1,{pr(z("date_u"))})+SUMIFS({w("e_rcv")},{pr(w("date_u"))}),2)',
            'pay': f'=ROUND(-SUMIFS({z("net")},{z("cls")},2,{pr(z("date_u"))}),2)',
            'cash': (f'=ROUND(SUM({r.acc("open")})+SUMIFS({z("net")},{z("acct_i")},"<={NA}",{to(z("date_u"))})'
                     f'-SUMIFS({z("net")},{z("peer_i")},">0",{z("peer_i")},"<={NA}",{to(z("date_u"))}),2)'),
            'hostnet': (f'=ROUND(SUM(kd_open)+SUMIFS({z("net")},{z("acct_i")},">{NA}",{to(z("date_u"))})'
                        f'-SUMIFS({z("net")},{z("peer_i")},">{NA}",{to(z("date_u"))})-SUMIFS({x("fee")},{x("use")},1,{to(x("date_u"))})'
                        f'-SUMIFS({w("e_fee")},{to(w("date_u"))})-SUMIFS({z("net")},{z("cls")},5,{to(z("date_u"))}),2)'),
            'ar': (f'=ROUND(SUM(hd_i0)-SUM(hd_rc0)+SUMIFS({x("total")},{x("c_i")},">0",{x("use")},1,{to(x("date_u"))})'
                   f'-SUMIFS({z("net")},{z("cls")},1,{to(z("date_u"))})-SUMIFS({w("e_rcv")},{to(w("date_u"))})-SUMIFS({w("e_wo")},{to(w("date_u"))}),2)'),
            'ap': (f'=ROUND(SUM(dd_ap0)+SUMIFS({y("amt_u")},{to(y("date_u"))})+SUMIFS({z("net")},{z("cls")},2,{to(z("date_u"))})'
                   f'+SUMIFS({w("e_ap")},{to(w("date_u"))}),2)'),
            'wl': f'=ROUND(SUM(dd_wl0)-SUMIFS({z("net")},{z("cls")},11,{to(z("date_u"))})+SUMIFS({w("e_wl")},{to(w("date_u"))}),2)',
            'ln': (f'=ROUND(SUM(dd_ln0)-SUMIFS({z("net")},{z("cls")},">=7",{z("cls")},"<=10",{to(z("date_u"))})'
                   f'+SUMIFS({w("e_ln")},{to(w("date_u"))}),2)'),
        }
        f['gp'] = f'=ROUND({c("inv")}-{c("c_site")}-{c("c_tax")}-{c("fee_tax")}-{c("fee_gl")},2)'
        f['gpr'] = f'=IF(ABS({c("inv")})<0.005,"",{c("gp")}/{c("inv")})'
        f['np'] = f'=ROUND({c("gp")}-{c("c_co")}-{c("bad")}+{c("oi")},2)'
        for k, v in f.items():
            helper(ws, PL_ROW[k], cl, v, PCT if k == 'gpr' else MONEY)
    for k, lab in PL:
        helper(ws, PL_ROW[k], 'A', lab.strip())
        nm(f'md_{k}', f"'{MD}'!$B${PL_ROW[k]}:${md_col(len(MD_PERIODS) - 1)}${PL_ROW[k]}")
    ws.column_dimensions['A'].width = 30
