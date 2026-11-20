"""库存底稿, 商业底稿, 往来底稿, 人员底稿, 月度底稿 (and the account balances) of the A089 report book."""
from rbase89 import *
from ledger89a import price_at
import plitems89 as PI


# ===================================================================================== 库存底稿
def build_kd(ws, r):
    """A: every 商品 × month from 开账 (加权平均); B: every 商品 × 商业 quantity at 月末 (columns), avg of the selected month"""
    def row(i, rr, c):
        a = c
        p = (i - 1) // NM + 1
        k = (i - 1) % NM
        prev = lambda key: f'{KDC[key]}{rr - 1}'
        f = {'p': p, 'k': k, 'mi': f'=报_开账mi+{k}', 'mend': f'=EOMONTH(报_开账日,{k})'}
        f['qo'] = f'=SUMIFS(qk_q,qk_p,{p},qk_ok,1)' if k == 0 else f'={prev("qc")}'
        f['vo'] = f'=SUMIFS(qk_amt,qk_p,{p},qk_ok,1)' if k == 0 else f'={prev("vc")}'
        f['qin'] = f'=SUMIFS(gd_q,gd_p,{p},gd_tr,1,gd_k,{k})'
        f['vin'] = f'=SUMIFS(gd_amt,gd_p,{p},gd_tr,1,gd_k,{k})'
        back = f'{prev("avg")}' if k > 0 else '0'
        f['avg'] = (f'=IF({a("qo")}+{a("qin")}>0,({a("vo")}+{a("vin")})/({a("qo")}+{a("qin")}),IF({a("qin")}>0,{a("vin")}/{a("qin")},'
                    f'IF({back}>0,{back},{price_at("cost", str(p), a("mend"))})))')
        f['qout'] = f'=SUMIFS(xd_oq,xd_p,{p},xd_k,{k})'
        f['vout'] = f'={a("qout")}*{a("avg")}'
        f['qc'] = f'={a("qo")}+{a("qin")}-{a("qout")}'
        f['vc'] = f'={a("vo")}+{a("vin")}-{a("vout")}'
        return f
    keys = ['p', 'k', 'mi', 'mend', 'qo', 'vo', 'qin', 'vin', 'avg', 'qout', 'vout', 'qc', 'vc']
    global KDC
    KDC = {k: CL(j + 1) for j, k in enumerate(keys)}
    table(ws, 'kd', keys, N_SP * NM, row, fmts={'mend': 'yyyy-mm-dd'},
          title_text='库存底稿（隐藏）：A 每个商品每个月的一次加权平均（所有商业一起）；B 每个商品在每个商业月末的数量')
    c0 = len(keys) + 2
    def brow(i, rr, c):
        a = c
        f = {'p': i,
             'avg': f'=IF(AND(选k>=0,选k<{NM}),INDEX(kd_avg,({i}-1)*{NM}+选k+1),{price_at("cost", str(i), "月末日")})',
             'res': f'=IF(AND(选k>=0,选k<{NM}),INDEX(kd_vc,({i}-1)*{NM}+选k+1)-INDEX(kd_qc,({i}-1)*{NM}+选k+1)*{a("avg")},0)'}
        for b in range(1, N_SY + 1):
            bp = b * 1000 + i
            f[f'q{b}'] = (f'=SUMIFS(qk_q,qk_bp,{bp})+SUMIFS(gd_q,gd_bp,{bp},gd_d,"<="&月末日)-SUMIFS(xd_q,xd_bp,{bp},xd_d,"<="&月末日)'
                          f'+SUMIFS(xd_q,xd_tbp,{bp},xd_d,"<="&月末日)')
        return f
    bkeys = ['p', 'avg', 'res'] + [f'q{b}' for b in range(1, N_SY + 1)]
    table(ws, 'kb', bkeys, N_SP, brow, c0=c0)


# ===================================================================================== 商业底稿
def build_sd(ws, r):
    def row(i, rr, c):
        a = c
        b = (i - 1) // NM + 1
        k = (i - 1) % NM
        S = lambda key: f'INDEX(sy_{key},{b})'
        f = {'b': b, 'k': k, 'mi': f'=报_开账mi+{k}', 'mend': f'=EOMONTH(报_开账日,{k})',
             'bt': f'={S("type")}'}
        for n in ('b1', 'b2', 'b3', 'b4'):
            f[n] = f'=SUMIFS(xd_{n},xd_biz,{b},xd_k,{k})'
        f['np'] = f'=SUMIFS(xd_pf,xd_biz,{b},xd_k,{k})'
        f['f1'] = f'={S("r1")}*{a("b1")}'
        f['f2'] = f'={S("r2")}*{a("b2")}'
        f['f3'] = f'=MIN(MAX(0,{a("b3")}),{S("t3")})*{S("r3a")}+MAX(0,MAX(0,{a("b3")})-{S("t3")})*{S("r3b")}'
        f['f4'] = f'={S("r4")}*{a("b4")}'
        f['f6'] = f'={S("paper")}*{a("np")}'
        f['calc'] = f'={a("f1")}+{a("f2")}+{a("f3")}+{a("f4")}+{a("f6")}'
        f['er3'] = f'=IF({a("b3")}>0,{a("f3")}/{a("b3")},0)'
        key = b * 1000 + k
        for n in FY_FEES:
            f['y' + n] = f'=SUMIFS(fy_{n},fy_bk,{key})'
        f['bill'] = f'=COUNTIFS(fy_bk,{key})'
        f['ytot'] = '=' + '+'.join(a('y' + n) for n in FY_FEES)
        f['fee'] = f'=ROUND(IF({a("bill")}>0,{a("ytot")},{a("calc")}),2)'      # in cents: 利润表 by month and 应付 add up the same
        f['factor'] = f'=IF({a("calc")}>0,{a("fee")}/{a("calc")},0)'
        f['unal'] = f'=IF({a("calc")}>0,0,{a("fee")})'
        f['burden'] = f'=SUMIFS(xd_burden,xd_biz,{b},xd_k,{k},xd_blk,2)'
        f['sales'] = f'=SUMIFS(xd_amt,xd_biz,{b},xd_k,{k},xd_blk,2)'
        return f
    keys = (['b', 'k', 'mi', 'mend', 'bt', 'b1', 'b2', 'b3', 'b4', 'np', 'f1', 'f2', 'f3', 'f4', 'f6', 'calc', 'er3']
            + ['y' + n for n in FY_FEES] + ['bill', 'ytot', 'fee', 'factor', 'unal', 'burden', 'sales'])
    table(ws, 'sd', keys, N_SY * NM, row, fmts={'mend': 'yyyy-mm-dd'},
          title_text='商业底稿（隐藏）：每个商业每个月的费用基数、测算的费用、登记的费用单、用哪个、分摊系数')


# ===================================================================================== 往来底稿
def build_wd(ws, r):
    def T(i, j, t, X):
        """货款 balance of party row i (type t, index j) at day X (positive = they owe us)"""
        pur = f'-SUMIFS(gd_amt,gd_sup,{j},gd_bal,1,gd_d,"<="&{X})' if t == 4 else ''
        return (f'ROUND({{t0}}+SUMIFS(xd_ar,xd_prow,{i},xd_blk,2,xd_d,"<="&{X}){pur}+SUMIFS(zd_tf,zd_prow,{i},zd_d,"<="&{X})'
                f'+SUMIFS(tz_t,tz_prow,{i},tz_d,"<="&{X}),2)')

    def POOL(i, X):
        return (f'ROUND(-SUMIFS(zd_tf,zd_prow,{i},zd_d,"<="&{X})+SUMIFS(tz_credit,tz_prow,{i},tz_d,"<="&{X})'
                f'+SUMIFS(xd_arneg,xd_prow,{i},xd_d,"<="&{X}),2)')

    def row(i, rr, c):
        a = c
        if i <= POFF[2]:
            t, j = 1, i
        elif i <= POFF[3]:
            t, j = 2, i - POFF[2]
        elif i <= POFF[4]:
            t, j = 3, i - POFF[3]
        else:
            t, j = 4, i - POFF[4]
        lst = {1: 'kh', 2: 'sy', 3: 'ry', 4: 'wl'}[t]
        f = {'pid': t * PIDM + j, 't': t, 'j': j, 'name': f'=INDEX({lst}_name,{j})&""', 'first': f'=INDEX({lst}_first,{j})'}
        if t == 1:
            f['dept'] = f'=IF(INDEX(kh_sp,{j})>0,INDEX(ry_dept,INDEX(kh_sp,{j})),0)'
            f['grp'] = f'=INDEX(kh_reg,{j})'
        elif t == 3:
            f['dept'] = f'=INDEX(ry_dept,{j})'
            f['grp'] = f'=INDEX(ry_rtype,{j})'
        elif t == 2:
            f['dept'] = '=0'
            f['grp'] = f'=INDEX(sy_type,{j})'
        else:
            f['dept'] = '=0'
            f['grp'] = f'=INDEX(wl_wtype,{j})'
        g = lambda body: f'=IF({a("first")}=0,0,{body})'
        f['t0'] = g(f'ROUND(SUMIFS(xd_ar,xd_prow,{i},xd_blk,1)+SUMIFS(qy_t,qy_prow,{i}),2)')
        t0 = a('t0')
        for key, X in (('te', '月末日'), ('tq', '区间止'), ('tq0', '区间前')):
            f[key] = g(T(i, j, t, X).replace('{t0}', t0))
        for key, X in (('poole', '月末日'), ('pools', '月初前'), ('poolq', '区间止')):
            f[key] = g(POOL(i, X))
        # 本期 (区间) of the 货款: 应收增加 (销售), 购进, 收付款, 调整
        f['qsale'] = g(f'ROUND(SUMIFS(xd_ar,xd_prow,{i},xd_blk,2,{per("xd_d", "区间前", "区间止")}),2)')
        f['qpur'] = g(f'ROUND(SUMIFS(gd_amt,gd_sup,{j},gd_bal,1,{per("gd_d", "区间前", "区间止")}),2)') if t == 4 else '=0'
        f['qcash'] = g(f'ROUND(SUMIFS(zd_tf,zd_prow,{i},{per("zd_d", "区间前", "区间止")}),2)')
        f['qadj'] = g(f'ROUND(SUMIFS(tz_t,tz_prow,{i},{per("tz_d", "区间前", "区间止")}),2)')
        f['qopen'] = g(f'ROUND(SUMIFS(xd_openq,xd_prow,{i}),2)')
        f['qod'] = g(f'ROUND(SUMIFS(xd_odq,xd_prow,{i}),2)')
        for key, lo, hi in (('a1', -1, 30), ('a2', 30, 90), ('a3', 90, 180), ('a4', 180, 100000)):
            f[key] = g(f'ROUND(SUMIFS(xd_openq,xd_prow,{i},xd_age,">"&{lo},xd_age,"<="&{hi}),2)')
        # other balances at 月末 (and 区间 start/end for the 应付汇总)
        def bal(dim, X):
            if dim == 'f':
                return (f'ROUND(SUMIFS(qy_f,qy_prow,{i})+SUMIFS(sd_fee,sd_b,{j},sd_mend,"<="&{X})+SUMIFS(tz_f,tz_prow,{i},tz_d,"<="&{X})'
                        f'+SUMIFS(zd_ff,zd_prow,{i},zd_d,"<="&{X}),2)')
            if dim == 'w1':
                return (f'ROUND(SUMIFS(qy_w1,qy_prow,{i})+SUMIFS(xd_net,xd_sp,{j},xd_blk,1)+SUMIFS(xd_net,xd_sp,{j},xd_blk,2,xd_d,"<="&{X})+SUMIFS(xd_tc,xd_sp,{j},xd_d,"<="&{X})'
                        f'+SUMIFS(tz_w1,tz_prow,{i},tz_d,"<="&{X})+SUMIFS(zd_w1f,zd_prow,{i},zd_d,"<="&{X}),2)')
            if dim == 'w2':
                return (f'ROUND(SUMIFS(qy_w2,qy_prow,{i})+SUMIFS(gz_pay,gz_prow,{i},gz_mend,"<="&{X})'
                        f'+SUMIFS(zd_w2f,zd_prow,{i},zd_d,"<="&{X}),2)')
            if dim == 'h':
                return (f'ROUND(SUMIFS(qy_h,qy_prow,{i})+SUMIFS(hb_amt,hb_prow,{i},hb_mend,"<="&{X})'
                        f'+SUMIFS(zd_hf,zd_prow,{i},zd_d,"<="&{X}),2)')
            if dim == 'o':
                return (f'ROUND(SUMIFS(qy_o,qy_prow,{i})+SUMIFS(zd_of,zd_prow,{i},zd_d,"<="&{X})'
                        f'-SUMIFS(gz_adv,gz_prow,{i},gz_mend,"<="&{X}),2)')
            return f'ROUND(SUMIFS(qy_{dim},qy_prow,{i})+SUMIFS(zd_{dim}f,zd_prow,{i},zd_d,"<="&{X}),2)'
        dims_of = {1: ['h', 'o', 'dd'], 2: ['f', 'o', 'du', 'dd'], 3: ['w1', 'w2', 'o'], 4: ['o', 'du', 'dd', 'l']}[t]
        for dim in ('f', 'w1', 'w2', 'h', 'o', 'du', 'dd', 'l'):
            for suf, X in (('e', '月末日'), ('q', '区间止'), ('q0', '区间前')):
                f[f'{dim}{suf}'] = g(bal(dim, X)) if dim in dims_of else '=0'
        f['inv0'] = g(f'ROUND(SUMIFS(qy_inv,qy_prow,{i}),2)') if t == 2 else '=0'
        f['eqe'] = g(f'ROUND(SUMIFS(zd_eqf,zd_prow,{i},zd_d,"<="&月末日),2)') if t == 4 else '=0'
        f['hold'] = g(f'ROUND(SUMIFS(xd_unrel,xd_sp,{j}),2)') if t == 3 else '=0'
        # list flags (1/0) and running counts for the reports
        act = (f'OR(ABS({a("tq0")})>=0.005,ABS({a("tq")})>=0.005,ABS({a("qsale")})>=0.005,ABS({a("qcash")})>=0.005,'
               f'ABS({a("qpur")})>=0.005,ABS({a("qadj")})>=0.005)')
        f['ar_l'] = f'=IF(AND({a("first")}=1,{act},{t}<>4),1,0)' if t != 4 else f'=IF(AND({a("first")}=1,{act},{a("tq")}>0.005),1,0)'
        f['ap_l'] = (f'=IF(AND({a("first")}=1,OR({act},ABS({a("fq")})+ABS({a("fq0")})+ABS({a("w1q")})+ABS({a("w1q0")})+ABS({a("w2q")})'
                     f'+ABS({a("w2q0")})+ABS({a("hq")})+ABS({a("hq0")})>=0.005)),1,0)')
        return f
    keys = (['pid', 't', 'j', 'name', 'first', 'dept', 'grp', 't0', 'te', 'tq', 'tq0', 'poole', 'pools', 'poolq',
             'qsale', 'qpur', 'qcash', 'qadj', 'qopen', 'qod', 'a1', 'a2', 'a3', 'a4']
            + [f'{dim}{suf}' for dim in ('f', 'w1', 'w2', 'h', 'o', 'du', 'dd', 'l') for suf in ('e', 'q', 'q0')]
            + ['inv0', 'eqe', 'hold', 'ar_l', 'ap_l'])
    table(ws, 'wd', keys, N_PARTY, row, text_keys=('name',),
          title_text='往来底稿（隐藏）：每个对象（客户、商业、人员、往来单位）的货款（正＝欠我们）、先欠先还的钱、商业费用、高开提成、工资、'
                     '红包、其他往来、保证金、借款（e＝月末、q＝区间止、q0＝区间起前一天）')


# ===================================================================================== 人员底稿 (业务员工资 of the selected month)
def build_rd(ws, r):
    def row(i, rr, c):
        a = c
        inm = per('xd_d', '月初前', '月末日')
        f = {'j': i, 'name': f'=INDEX(ry_name,{i})&""', 'first': f'=INDEX(ry_first,{i})', 'rt': f'=INDEX(ry_rtype,{i})',
             'mode': f'=INDEX(ry_mode,{i})', 'dept': f'=INDEX(ry_dept,{i})'}
        g = lambda body: f'=IF({a("first")}=0,0,{body})'
        f['sales'] = g(f'ROUND(SUMIFS(xd_amt,xd_sp,{i},xd_blk,2,{inm}),2)')
        f['dj'] = g(f'ROUND(SUMIFS(xd_djamt,xd_sp,{i},xd_blk,2,xd_rt,1,{inm}),2)')
        f['gk'] = g(f'ROUND(SUMIFS(xd_gk,xd_sp,{i},xd_blk,2,{inm}),2)')
        f['bur'] = g(f'ROUND(SUMIFS(xd_burden,xd_sp,{i},xd_blk,2,{inm}),2)')
        f['due'] = g(f'ROUND(SUMIFS(xd_due,xd_sp,{i}),2)')
        f['hold'] = g(f'ROUND(SUMIFS(xd_hold,xd_sp,{i}),2)')
        f['back'] = g(f'ROUND(SUMIFS(xd_back,xd_sp,{i}),2)')
        f['adj'] = g(f'ROUND(SUMIFS(tz_w1,tz_prow,{POFF[3] + i},{per("tz_d", "月初前", "月末日")}),2)')
        f['tc'] = g(f'ROUND(SUMIFS(xd_tc,xd_sp,{i},{inm}),2)')
        f['tcb'] = g(f'ROUND(SUMIFS(xd_djamt,xd_sp,{i},xd_tc,"<>0",{inm}),2)')
        f['pay'] = f'={a("due")}-{a("hold")}+{a("back")}+{a("adj")}'
        f['m3ar'] = g(f'ROUND(SUMIFS(xd_ar,xd_sp,{i},xd_st,3,xd_blk,2,{inm}),2)')
        f['paid'] = g(f'ROUND(-SUMIFS(zd_w1f,zd_prow,{POFF[3] + i},{per("zd_d", "月初前", "月末日")}),2)')
        f['act'] = (f'=IF(AND({a("first")}=1,{a("rt")}={RT["业务员"]},OR(ABS({a("sales")})+ABS({a("due")})+ABS({a("hold")})+ABS({a("back")})'
                    f'+ABS({a("adj")})+ABS({a("tc")})+ABS({a("m3ar")})>=0.005)),1,0)')
        f['ck'] = f'={"0" if i == 1 else RDC["ck"] + str(rr - 1)}+{a("act")}'
        return f
    keys = ['j', 'name', 'first', 'rt', 'mode', 'dept', 'sales', 'dj', 'gk', 'bur', 'due', 'hold', 'back', 'adj', 'tc', 'tcb', 'pay',
            'm3ar', 'paid', 'act', 'ck']
    global RDC
    RDC = {k: CL(j + 1) for j, k in enumerate(keys)}
    table(ws, 'rd', keys, N_RY, row, text_keys=('name',),
          title_text='人员底稿（隐藏）：首页选的月份每个业务员的销售、底价、高开、承担、应发、暂扣、补发、调整、提成、实发')


# ===================================================================================== 月度底稿 (+ accounts)
def build_md(ws, r):
    E = {n: f'e{i + 1}' for i, n in enumerate(PL_EXP_ITEMS)}
    def row(i, rr, c):
        a = c
        k = i - 1
        m = a('mi')
        zpl = lambda item, ct: f'SUMIFS(zd_plx,zd_pli,{PLI[item]},zd_mi,{m},zd_cls,{CT[ct]})'
        tzs = lambda t: f'SUMIFS(tz_amt,tz_at,{TT[t]},tz_mi,{m},tz_ok,1)'
        f = {'k': k, 'mi': f'=报_开账mi+{k}', 'y': f'=INT(({a("mi")}-1)/12)', 'm': f'=MOD({a("mi")}-1,12)+1'}
        f['sales'] = f'=ROUND(SUMIFS(xd_amt,xd_blk,2,xd_k,{k})-{tzs("客户折让")},2)'
        f['rebate'] = f'=ROUND({zpl("营业返利", "其他收入")}+{tzs("厂家返利")},2)'
        f['oinc'] = f'=ROUND({zpl("其他收入", "其他收入")},2)'
        f['mat'] = f'=ROUND(SUMIFS(xd_cost,xd_blk,2,xd_k,{k}),2)'
        f['dist'] = (f'=ROUND(SUMIFS(sd_fee,sd_k,{k})+{zpl("配送成本", "费用")}+{tzs("商业费用调整")}'
                     f'-SUMIFS(xd_burden,xd_blk,2,xd_k,{k}),2)')
        f['rpt'] = (f'=ROUND(SUMIFS(xd_gk,xd_blk,2,xd_k,{k})+SUMIFS(xd_tc,xd_k,{k})+SUMIFS(hb_amt,hb_mi,{m},hb_ok,1)'
                    f'+{zpl("返点成本", "费用")}+{tzs("业务员补发")}-{tzs("业务员扣款")},2)')
        for n, key in E.items():
            extra = ''
            if n == '薪酬':
                extra = f'+SUMIFS(gz_exp,gz_mi,{m},gz_ok,1)'
            if n == '坏账损失':
                extra = f'+{tzs("坏账核销")}'
            f[key] = f'=ROUND({zpl(n, "费用")}{extra},2)'
        f['rev'] = f'={a("sales")}+{a("rebate")}+{a("oinc")}'
        f['cost'] = f'={a("mat")}+{a("dist")}+{a("rpt")}'
        f['exp'] = '=' + '+'.join(a(key) for key in E.values())
        f['gp'] = f'={a("rev")}-{a("cost")}'
        f['profit'] = f'={a("gp")}-{a("exp")}'
        f['eq'] = f'=ROUND(SUMIFS(zd_eqf,zd_mi,{m}),2)'
        f['unal'] = f'=ROUND(SUMIFS(sd_unal,sd_k,{k}),2)'
        f['gk'] = f'=ROUND(SUMIFS(xd_gk,xd_blk,2,xd_k,{k}),2)'
        f['tc'] = f'=ROUND(SUMIFS(xd_tc,xd_k,{k}),2)'
        f['dj'] = f'=ROUND(SUMIFS(xd_djamt,xd_blk,2,xd_k,{k}),2)'
        return f
    keys = ['k', 'mi', 'y', 'm', 'sales', 'rebate', 'oinc', 'mat', 'dist', 'rpt'] + list(E.values()) + \
           ['rev', 'cost', 'exp', 'gp', 'profit', 'eq', 'unal', 'gk', 'tc', 'dj']
    table(ws, 'md', keys, NM, row, title_text='月度底稿（隐藏）：开账起每个月的营业利润表各行；右边：每个资金账户的余额和收支')
    c0 = len(keys) + 2
    def arow(i, rr, c):
        a = c
        bal = lambda X: (f'ROUND(INDEX(acc_open,{i})+SUMIFS(zd_net,zd_acct,{i},zd_ok,1,zd_d,"<="&{X})'
                         f'-SUMIFS(zd_net,zd_peer_t2,{i},zd_d,"<="&{X}),2)')
        # a 内部转账 row of another account with 对方账户 = this one: its 支出 comes in here, its 收入 goes out from here
        inn = lambda lo, hi: (f'ROUND(SUMIFS(zd_inc,zd_acct,{i},zd_ok,1,{per("zd_d", lo, hi)})'
                              f'+SUMIFS(zd_out,zd_peer_t2,{i},{per("zd_d", lo, hi)}),2)')
        out = lambda lo, hi: (f'ROUND(SUMIFS(zd_out,zd_acct,{i},zd_ok,1,{per("zd_d", lo, hi)})'
                              f'+SUMIFS(zd_inc,zd_peer_t2,{i},{per("zd_d", lo, hi)}),2)')
        f = {'j': i, 'name': f'=INDEX(acc_name,{i})&""', 'first': f'=INDEX(acc_first,{i})', 'type': f'=INDEX(acc_type,{i})'}
        g = lambda body: f'=IF({a("first")}=0,0,{body})'
        f['open'] = g(f'INDEX(acc_open,{i})')
        f['be'] = g(bal('月末日'))
        f['bs'] = g(bal('月初前'))
        f['bq0'] = g(bal('区间前'))
        f['bq'] = g(bal('区间止'))
        f['ine'] = g(inn('月初前', '月末日'))
        f['oute'] = g(out('月初前', '月末日'))
        f['inq'] = g(inn('区间前', '区间止'))
        f['outq'] = g(out('区间前', '区间止'))
        return f
    akeys = ['j', 'name', 'first', 'type', 'open', 'be', 'bs', 'bq0', 'bq', 'ine', 'oute', 'inq', 'outq']
    table(ws, 'ac', akeys, N_ACC, arow, text_keys=('name',), c0=c0)
