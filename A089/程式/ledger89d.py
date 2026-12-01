"""库存底稿, 商业底稿, 往来底稿, 排序底稿, 人员底稿, 月度底稿 (and the account balances) of the A089 report book (第三版)."""
from rbase89 import *
import fparse89 as BK
from ledger89a import price_at
import plitems89 as PI


# ===================================================================================== 库存底稿
def build_kd(ws, r):
    """A: every 商品 × month from 开账 (一次加权平均, all 商业 together); B: every 商品 × 商业 quantity at 月末 (columns)"""
    def row(i, rr, c):
        a = c
        p = (i - 1) // NM + 1
        k = (i - 1) % NM
        prev = lambda key: f'{KDC[key]}{rr - 1}'
        f = {'p': p, 'k': k, 'mi': f'=报_开账mi+{k}', 'mend': f'=EOMONTH(报_开账日,{k})'}
        # only products with a 期初库存／购进／销售 row, and only months up to the last 购进／销售 month, sum anything
        act = f'INDEX(kb_act,{p})=1'
        f['qo'] = f'=IF({act},SUMIFS(qk_q,qk_p,{p},qk_ok,1),0)' if k == 0 else f'={prev("qc")}'
        f['vo'] = f'=IF({act},SUMIFS(qk_amt,qk_p,{p},qk_ok,1),0)' if k == 0 else f'={prev("vc")}'
        f['qin'] = f'=IF(AND({act},{k}<=报_gdk),SUMIFS(gd_q,gd_p,{p},gd_tr,1,gd_ik,{k}),0)'
        f['vin'] = f'=IF(AND({act},{k}<=报_gdk),SUMIFS(gd_net,gd_p,{p},gd_tr,1,gd_ik,{k}),0)'
        back = f'{prev("avg")}' if k > 0 else '0'
        f['avg'] = (f'=IF({a("qo")}+{a("qin")}>0,({a("vo")}+{a("vin")})/({a("qo")}+{a("qin")}),IF({a("qin")}>0,{a("vin")}/{a("qin")},'
                    f'IF({back}>0,{back},{price_at("cost", str(p), a("mend"))})))')
        f['qout'] = f'=IF(AND({act},{k}<=报_xdk),SUMIFS(xd_oq,xd_p,{p},xd_k,{k}),0)'
        f['vout'] = f'={a("qout")}*{a("avg")}'
        f['qc'] = f'={a("qo")}+{a("qin")}-{a("qout")}'
        f['vc'] = f'={a("vo")}+{a("vin")}-{a("vout")}'
        return f
    keys = ['p', 'k', 'mi', 'mend', 'qo', 'vo', 'qin', 'vin', 'avg', 'qout', 'vout', 'qc', 'vc']
    global KDC
    KDC = {k: CL(j + 1) for j, k in enumerate(keys)}
    table(ws, 'kd', keys, N_SP * NM, row, fmts={'mend': 'yyyy-mm-dd'},
          title_text='库存底稿（隐藏）：A 每个商品每个月的一次加权平均（所有商业一起，按入库日期进、销售日期出）；B 每个商品在每个商业月末的数量')
    c0 = len(keys) + 2
    def brow(i, rr, c):
        a = c
        f = {'p': i,
             'act': (f'=IF(INDEX(sp_first,{i})=0,0,IF(COUNTIFS(gd_p,{i},gd_tr,1)+COUNTIF(xd_p,{i})+COUNTIFS(qk_p,{i},qk_ok,1)>0,1,0))'),
             'avg': f'=IF(AND(选k>=0,选k<{NM}),INDEX(kd_avg,({i}-1)*{NM}+选k+1),{price_at("cost", str(i), "月末日")})'}
        for b in range(1, N_SY + 1):
            bp = b * 1000 + i
            f[f'q{b}'] = (f'=IF(AND({a("act")}=1,INDEX(sy_first,{b})=1),SUMIFS(qk_q,qk_bp,{bp})+SUMIFS(gd_q,gd_bp,{bp},gd_idu,"<="&月末日)'
                          f'-SUMIFS(xd_q,xd_bp,{bp},xd_d,"<="&月末日),0)')
        return f
    bkeys = ['p', 'avg'] + [f'q{b}' for b in range(1, N_SY + 1)] + ['act']
    table(ws, 'kb', bkeys, N_SP, brow, c0=c0)


# ===================================================================================== 商业底稿
SD_FEES = ['f1', 'f2', 'f3a', 'f3b', 'f5', 'f6']          # = 商业费用 (FY_FEES): 管理费、发票费、高开费1、高开费2、快递费、纸张费
assert SD_FEES == FY_FEES


def build_sd(ws, r):
    def row(i, rr, c):
        a = c
        b = (i - 1) // NM + 1
        k = (i - 1) % NM
        S = lambda key: f'INDEX(sy_{key},{b})'
        f = {'b': b, 'k': k, 'mi': f'=报_开账mi+{k}', 'mend': f'=EOMONTH(报_开账日,{k})', 'bt': f'={S("type")}'}
        # 商业 in the list, months up to the last record
        f['on'] = f'=IF(AND(INDEX(sy_first,{b})=1,{a("mend")}<=EOMONTH(报_最后日,0)),1,0)'
        on = f'{a("on")}=1'
        xs = lambda col_: f'SUMIFS(xd_{col_},xd_biz,{b},xd_k,{k})'
        # 管理费基数: 出库金额 (销售的票面) / 进货金额 (采购，按发货日期) / 提款金额 (这个商业打给我们的货款)
        f['b1'] = (f'=IF({on},CHOOSE({S("b1")},{xs("b1")},SUMIFS(gd_net,gd_biz,{b},gd_k,{k},gd_bal,1),'
                   f'SUMIFS(zd_poolx,zd_prow,{POFF[2] + b},zd_mi,{a("mi")})),0)')
        f['b2'] = f'=IF({on},{xs("b2")},0)'
        f['b3'] = f'=IF({on},{xs("b3")},0)'
        f['np'] = f'=IF({on},{xs("pf")},0)'
        f['ex'] = f'=IF({on},{xs("exp")},0)'
        f['f1'] = f'={S("r1")}*{a("b1")}'
        f['f2'] = f'={S("r2")}*{a("b2")}'
        b3 = f'MAX(0,{a("b3")})'
        # 高开费: up to the 阈值 at 费率1, the rest at 费率2; no 阈值: all at 费率2 (or 费率1 when 费率2 is blank)
        f['f3a'] = f'=IF({S("t3")}>0,MIN({b3},{S("t3")})*{S("r3a")},IF({S("r3b")}>0,0,{b3}*{S("r3a")}))'
        f['f3b'] = f'=IF({S("t3")}>0,MAX(0,{b3}-{S("t3")})*{S("r3b")},{b3}*{S("r3b")})'
        f['f5'] = f'={a("ex")}'
        f['f6'] = f'={S("paper")}*{a("np")}'
        f['calc'] = '=' + '+'.join(a(x) for x in SD_FEES)
        f['er3'] = f'=IF({a("b3")}>0,({a("f3a")}+{a("f3b")})/{a("b3")},0)'
        key = b * 1000 + k
        for n in SD_FEES:
            f['y' + n] = f'=SUMIFS(fy_{n},fy_bk,{key})'
        f['bill'] = f'=COUNTIFS(fy_bk,{key})'
        f['ytot'] = '=' + '+'.join(a('y' + n) for n in SD_FEES)
        f['fee'] = f'=ROUND(IF({a("bill")}>0,{a("ytot")},{a("calc")}),2)'      # in cents: 利润表 by month and 应付 add up the same
        # spread over the month's sales rows of this 商业 by what each row brings (feec)
        f['xcalc'] = f'=IF({on},{xs("feec")},0)'
        f['factor'] = f'=IF({a("xcalc")}>0,{a("fee")}/{a("xcalc")},0)'
        f['unal'] = f'=IF({a("xcalc")}>0,0,{a("fee")})'
        f['burden'] = f'=IF({on},SUMIFS(xd_burp,xd_biz,{b},xd_k,{k},xd_blk,2),0)'
        f['sales'] = f'=IF({on},SUMIFS(xd_amt,xd_biz,{b},xd_k,{k},xd_blk,2),0)'
        return f
    keys = (['b', 'k', 'mi', 'mend', 'bt', 'on', 'b1', 'b2', 'b3', 'np', 'ex'] + SD_FEES + ['calc', 'er3']
            + ['y' + n for n in SD_FEES] + ['bill', 'ytot', 'fee', 'xcalc', 'factor', 'unal', 'burden', 'sales'])
    table(ws, 'sd', keys, N_SY * NM, row, fmts={'mend': 'yyyy-mm-dd'},
          title_text='商业底稿（隐藏）：每个商业每个月的费用基数、测算的费用、登记的费用单、用哪个、分到每一笔销售的系数')


# ===================================================================================== 往来底稿
class _Guard:
    """wraps SUMIFS(…, crit_range, value, …) as IF(flag=1, SUMIFS(…), 0) for the (crit_range, value) pairs that have a flag"""
    def __init__(self, flags):
        self.flags = {k: v for k, v in flags.items() if v}
        self.calls = 0

    def expand(self, func, args):
        if func != 'SUMIFS':
            return None
        for k in range(1, len(args) - 1, 2):
            fl = self.flags.get((args[k].strip(), args[k + 1].strip()))
            if fl:
                return f'IF({fl}=1,SUMIFS({",".join(args)}),0)'
        return None


def XC(col, p):
    """the 排序底稿 running total `col` at sorted position p (0 before the first row)"""
    return f'IF({p}=0,0,INDEX(xs_{col},{p}))'


def XD_(col, p1, p0):
    """sum of 销售底稿 `col` over the sorted positions p0+1..p1 (one party's rows, optionally up to a day)"""
    return f'({XC(col, p1)}-{XC(col, p0)})'


AGE_BUCKETS = {'a1': (-1, 30), 'a2': (30, 90), 'a3': (90, 180), 'a4': (180, 100000)}      # 帐龄 (days) of what is still open
WD_DIMS = ('f', 'w1', 'w2', 'h', 'o', 'du', 'dd', 'l')
DIMS_OF = {1: ['h', 'o', 'dd'], 2: ['f', 'o', 'du', 'dd'], 3: ['w1', 'w2', 'o', 'dd'], 4: ['o', 'du', 'dd', 'l']}   # 代理 (人员) pay 下游保证金


def build_wd(ws, r):
    # 销售底稿 sums of one party come from 排序底稿 (the party's rows are together there, by date): two looked-up positions each
    def T(i, j, t, X, pX, ps0, t0):
        """货款 balance of party row i (type t, index j) at day X (positive = they owe us)"""
        pur = f'-SUMIFS(gd_net,gd_sup,{j},gd_bal,1,gd_d,"<="&{X})' if t == 4 else ''
        return (f'ROUND({t0}+{XD_("ar2", pX, ps0)}{pur}+SUMIFS(zd_tf,zd_prow,{i},zd_d,"<="&{X})'
                f'+SUMIFS(tz_t,tz_prow,{i},tz_d,"<="&{X}),2)')

    def POOL(i, X, pX, ps0):
        return (f'ROUND(-SUMIFS(zd_tf,zd_prow,{i},zd_d,"<="&{X})+SUMIFS(tz_credit,tz_prow,{i},tz_d,"<="&{X})'
                f'+{XD_("arneg", pX, ps0)},2)')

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
            f['sp'] = f'=INDEX(kh_sp,{j})'
        elif t == 3:
            f['sp'] = f'={j}'
        else:
            f['sp'] = '=0'
        f['dept'] = f'=IF({a("sp")}>0,INDEX(ry_dept,{a("sp")}),0)'
        g = lambda body: f'=IF({a("first")}=0,0,{body})'
        # does this party have rows in the big tables at all (one COUNTIF each; the sums below only run where it does)
        f['ax'] = g(f'IF(COUNTIF(xd_prow,{i})>0,1,0)')
        f['az'] = g(f'IF(COUNTIFS(zd_prow,{i},zd_ok,1)>0,1,0)')       # 开账以前的 rows (statistics only) do not count
        f['at'] = g(f'IF(COUNTIF(tz_prow,{i})>0,1,0)')
        f['ag'] = g(f'IF(COUNTIF(gd_sup,{j})>0,1,0)') if t == 4 else '=0'
        f['asp'] = g(f'IF(COUNTIF(xd_sp,{j})>0,1,0)') if t == 3 else '=0'
        # positions in 排序底稿 (sorted by 往来底稿 row, then date): before this party, its last row, its last row up to a day
        pos = lambda lookup: g(f'IF({a("ax")}=1,IFERROR(MATCH({lookup},xs_spk,1),0),0)')
        f['ps0'] = pos(f'{i * SKEYM - 1}')
        f['pe0'] = pos(f'{(i + 1) * SKEYM - 1}')
        for key, X in (('pxe', '月末日'), ('pxq', '区间止'), ('pxq0', '区间前'), ('pxs', '月初前')):
            f[key] = pos(f'{i * SKEYM + SKM - 1}+{X}*{SKM}')
        ps0, pe0 = a('ps0'), a('pe0')
        f['t0'] = g(f'ROUND({XD_("ar1", pe0, ps0)}+SUMIFS(qy_t,qy_prow,{i}),2)')
        t0 = a('t0')
        for key, X, px in (('te', '月末日', 'pxe'), ('tq', '区间止', 'pxq'), ('tq0', '区间前', 'pxq0')):
            f[key] = g(T(i, j, t, X, a(px), ps0, t0))
        for key, X, px in (('poole', '月末日', 'pxe'), ('pools', '月初前', 'pxs'), ('poolq', '区间止', 'pxq')):
            f[key] = g(POOL(i, X, a(px), ps0))
        # 本期 (区间) of the 货款: 应收增加 (销售), 购进, 收付款, 调整
        f['qsale'] = g(f'ROUND({XD_("ar2", a("pxq"), a("pxq0"))},2)')
        f['qpur'] = g(f'ROUND(SUMIFS(gd_net,gd_sup,{j},gd_bal,1,{per("gd_d", "区间前", "区间止")}),2)') if t == 4 else '=0'
        f['qcash'] = g(f'ROUND(SUMIFS(zd_tf,zd_prow,{i},{per("zd_d", "区间前", "区间止")}),2)')
        f['qadj'] = g(f'ROUND(SUMIFS(tz_t,tz_prow,{i},{per("tz_d", "区间前", "区间止")}),2)')
        f['qopen'] = g(f'ROUND({XD_("oq", pe0, ps0)},2)')
        f['qod'] = g(f'ROUND({XD_("od", pe0, ps0)},2)')
        for key in AGE_BUCKETS:
            f[key] = g(f'ROUND({XD_(key, pe0, ps0)},2)')
        # other balances at 月末 (and 区间 start/end for the 应付汇总)
        def bal(dim, X):
            if dim == 'f':
                return (f'ROUND(SUMIFS(qy_f,qy_prow,{i})+SUMIFS(sd_fee,sd_b,{j},sd_mend,"<="&{X})+SUMIFS(tz_f,tz_prow,{i},tz_d,"<="&{X})'
                        f'+SUMIFS(zd_ff,zd_prow,{i},zd_d,"<="&{X}),2)')
            if dim == 'w1':
                return (f'ROUND(SUMIFS(qy_w1,qy_prow,{i})+SUMIFS(xd_net,xd_sp,{j},xd_blk,2,xd_d,"<="&{X})'
                        f'+SUMIFS(tz_w1,tz_prow,{i},tz_d,"<="&{X})+SUMIFS(zd_w1f,zd_prow,{i},zd_d,"<="&{X}),2)')
            if dim == 'w2':
                return (f'ROUND(SUMIFS(qy_w2,qy_prow,{i})+SUMIFS(gz_pay,gz_prow,{i},gz_mend,"<="&{X})'
                        f'+SUMIFS(zd_w2f,zd_prow,{i},zd_d,"<="&{X}),2)')
            if dim == 'h':
                return (f'ROUND(SUMIFS(qy_h,qy_prow,{i})+SUMIFS(hb_amt,hb_prow,{i},hb_mend,"<="&{X})'
                        f'+SUMIFS(zd_hf,zd_prow,{i},zd_d,"<="&{X}),2)')
            return f'ROUND(SUMIFS(qy_{dim},qy_prow,{i})+SUMIFS(zd_{dim}f,zd_prow,{i},zd_d,"<="&{X}),2)'
        for dim in WD_DIMS:
            for suf, X in (('e', '月末日'), ('q', '区间止'), ('q0', '区间前')):
                f[f'{dim}{suf}'] = g(bal(dim, X)) if dim in DIMS_OF[t] else '=0'
        f['inv0'] = g(f'ROUND(SUMIFS(qy_inv,qy_prow,{i}),2)') if t == 2 else '=0'
        f['eqe'] = g(f'ROUND(SUMIFS(zd_eqf,zd_prow,{i},zd_d,"<="&月末日),2)') if t == 4 else '=0'
        f['hold'] = g(f'ROUND(SUMIFS(xd_unrel,xd_sp,{j},xd_blk,2),2)') if t == 3 else '=0'
        # list flags (1/0) for the reports
        act = (f'OR(ABS({a("tq0")})>=0.005,ABS({a("tq")})>=0.005,ABS({a("qsale")})>=0.005,ABS({a("qcash")})>=0.005,'
               f'ABS({a("qpur")})>=0.005,ABS({a("qadj")})>=0.005)')
        f['ar_l'] = f'=IF(AND({a("first")}=1,{act}),1,0)' if t != 4 else f'=IF(AND({a("first")}=1,{act},{a("tq")}>0.005),1,0)'
        f['ap_l'] = (f'=IF(AND({a("first")}=1,OR({act},ABS({a("fq")})+ABS({a("fq0")})+ABS({a("w1q")})+ABS({a("w1q0")})+ABS({a("w2q")})'
                     f'+ABS({a("w2q0")})+ABS({a("hq")})+ABS({a("hq0")})>=0.005)),1,0)')
        guard = _Guard({('zd_prow', str(i)): a('az'), ('tz_prow', str(i)): a('at'),
                        ('gd_sup', str(j)): a('ag') if t == 4 else None, ('xd_sp', str(j)): a('asp') if t == 3 else None})
        for key, v in f.items():
            if key not in ('ax', 'az', 'at', 'ag', 'asp') and isinstance(v, str) and 'SUMIFS(' in v:
                f[key] = '=' + BK.rewrite_formula(v[1:], guard)
        return f
    keys = (['pid', 't', 'j', 'name', 'first', 'sp', 'dept', 'ax', 'az', 'at', 'ag', 'asp', 'ps0', 'pe0', 'pxe', 'pxq', 'pxq0', 'pxs',
             't0', 'te', 'tq', 'tq0', 'poole', 'pools', 'poolq',
             'qsale', 'qpur', 'qcash', 'qadj', 'qopen', 'qod'] + list(AGE_BUCKETS)
            + [f'{dim}{suf}' for dim in WD_DIMS for suf in ('e', 'q', 'q0')]
            + ['inv0', 'eqe', 'hold', 'ar_l', 'ap_l'])
    table(ws, 'wd', keys, N_PARTY, row, text_keys=('name',),
          title_text='往来底稿（隐藏）：每个对象（客户、商业、人员、往来单位）的货款（正＝欠我们）、先欠先还的钱、商业费用、高开提成、工资、'
                     '红包、其他往来、保证金、借款（e＝月末、q＝区间止、q0＝区间起前一天）')


# ===================================================================================== 排序底稿
def build_xs(ws, r):
    """销售底稿 rows that have an 应收 party, sorted by (往来底稿 row, date, row) — xd_pk; xd_rk is each row's place here.
    Running totals down the sorted rows: one party's sum (up to a day) = the total at its last row (up to that day) minus the
    total just before the party, so 往来底稿 needs no conditional sum over 销售底稿 (it looks two positions up, by MATCH)."""
    hidden_names(ws, [('报_xdz', '=COUNTIF(xd_pk,0)', '0'), ('报_xdn', f'={NXD}-报_xdz', '0')], 'A', 'B', row0=2)
    def row(t, rr, c):
        a = c
        prev = lambda key: '0' if t == 1 else f'{XSC[key]}{rr - 1}'
        src = a('src')
        v = lambda col: f'IF({src}=0,0,INDEX(xd_{col},{src}))'
        f = {'src': f'=IF({t}>报_xdn,0,IFERROR(MATCH({t},xd_rk,0),0))',
             'spk': f'=IF({src}=0,{BIG},INDEX(xd_pk,{src}))',
             'ar1': f'={prev("ar1")}+IF({src}=0,0,IF(INDEX(xd_blk,{src})=1,INDEX(xd_ar,{src}),0))',
             'ar2': f'={prev("ar2")}+IF({src}=0,0,IF(INDEX(xd_blk,{src})=2,INDEX(xd_ar,{src}),0))',
             'arneg': f'={prev("arneg")}+{v("arneg")}', 'arpos': f'={prev("arpos")}+{v("arpos")}',
             'oq': f'={prev("oq")}+{v("openq")}', 'od': f'={prev("od")}+{v("odq")}'}
        for key, (lo, hi) in AGE_BUCKETS.items():
            f[key] = (f'={prev(key)}+IF({src}=0,0,IF(AND(INDEX(xd_age,{src})>{lo},INDEX(xd_age,{src})<={hi}),'
                      f'INDEX(xd_openq,{src}),0))')
        return f
    keys = ['src', 'spk', 'ar1', 'ar2', 'arneg', 'arpos', 'oq', 'od'] + list(AGE_BUCKETS)
    global XSC
    XSC = {k: CL(j + 4) for j, k in enumerate(keys)}
    table(ws, 'xs', keys, NXD, row, c0=4,
          title_text='排序底稿（隐藏）：销售底稿有应收对象的行，按（往来底稿行、日期、行）排好；往下累计，往来底稿取两个位置相减')


# ===================================================================================== 人员底稿 (业务员工资 of the selected month)
def build_rd(ws, r):
    def row(i, rr, c):
        a = c
        inm = per('xd_d', '月初前', '月末日')
        f = {'j': i, 'name': f'=INDEX(ry_name,{i})&""', 'first': f'=INDEX(ry_first,{i})', 'rt': f'=INDEX(ry_rtype,{i})',
             'rule': f'=INDEX(ry_rule,{i})&""', 'dept': f'=INDEX(ry_dept,{i})'}
        on = f'AND({a("first")}=1,{a("rt")}={RT["业务员"]},COUNTIF(xd_sp,{i})+COUNTIF(tz_prow,{POFF[3] + i})+COUNTIF(zd_prow,{POFF[3] + i})>0)'
        f['on'] = f'=IF({on},1,0)'
        g = lambda body: f'=IF({a("on")}=0,0,{body})'
        f['sales'] = g(f'ROUND(SUMIFS(xd_amt,xd_sp,{i},xd_blk,2,{inm}),2)')
        f['dj'] = g(f'ROUND(SUMIFS(xd_djamt,xd_sp,{i},xd_blk,2,xd_rt,{RT["业务员"]},{inm}),2)')
        f['gk'] = g(f'ROUND(SUMIFS(xd_gkp,xd_sp,{i},xd_blk,2,{inm}),2)')
        f['bur'] = g(f'ROUND(SUMIFS(xd_burp,xd_sp,{i},xd_blk,2,{inm}),2)')
        f['due'] = g(f'ROUND(SUMIFS(xd_due,xd_sp,{i}),2)')
        f['hold'] = g(f'ROUND(SUMIFS(xd_hold,xd_sp,{i}),2)')
        f['back'] = g(f'ROUND(SUMIFS(xd_back,xd_sp,{i}),2)')
        f['adj'] = g(f'ROUND(SUMIFS(tz_w1,tz_prow,{POFF[3] + i},{per("tz_d", "月初前", "月末日")}),2)')
        f['pay'] = f'={a("due")}-{a("hold")}+{a("back")}+{a("adj")}'
        f['self'] = g(f'ROUND(SUMIFS(xd_self,xd_sp,{i},xd_blk,2,{inm}),2)')
        f['m3ar'] = g(f'ROUND(SUMIFS(xd_ar,xd_pid,{3 * PIDM + i},xd_blk,2,{inm}),2)')
        f['paid'] = g(f'ROUND(-SUMIFS(zd_w1f,zd_prow,{POFF[3] + i},{per("zd_d", "月初前", "月末日")}),2)')
        f['act'] = (f'=IF(AND({a("on")}=1,ABS({a("sales")})+ABS({a("due")})+ABS({a("hold")})+ABS({a("back")})+ABS({a("adj")})'
                    f'+ABS({a("self")})+ABS({a("m3ar")})+ABS({a("paid")})>=0.005),1,0)')
        f['ck'] = f'={"0" if i == 1 else RDC["ck"] + str(rr - 1)}+{a("act")}'
        return f
    keys = ['j', 'name', 'first', 'rt', 'rule', 'dept', 'on', 'sales', 'dj', 'gk', 'bur', 'due', 'hold', 'back', 'adj', 'pay',
            'self', 'm3ar', 'paid', 'act', 'ck']
    global RDC
    RDC = {k: CL(j + 1) for j, k in enumerate(keys)}
    table(ws, 'rd', keys, N_RY, row, text_keys=('name', 'rule'),
          title_text='人员底稿（隐藏）：首页选的月份每个业务员的销售、底价、高开、扣点、应发、暂扣、补发、调整、实发、业务结算自留、应交')


# ===================================================================================== 月度底稿 (+ accounts)
def build_md(ws, r):
    E = PI.EXP_KEY
    def row(i, rr, c):
        a = c
        k = i - 1
        m = a('mi')
        zpl = lambda item, ct: f'SUMIFS(zd_plx,zd_pli,{PLI[item]},zd_mi,{m},zd_cls,{CT[ct]})'
        tzs = lambda t: f'SUMIFS(tz_amt,tz_at,{TT[t]},tz_mi,{m},tz_ok,1)'
        f = {'k': k, 'mi': f'=报_开账mi+{k}', 'y': f'=INT(({a("mi")}-1)/12)', 'm': f'=MOD({a("mi")}-1,12)+1'}
        f['on'] = f'=IF(EOMONTH(报_开账日,{k})<=EOMONTH(报_最后日,0),1,0)'
        on = f'{a("on")}=1'
        x = lambda col_: f'SUMIFS(xd_{col_},xd_blk,2,xd_k,{k})'
        f['sales'] = f'=IF({on},ROUND({x("amt")}-{tzs("客户折让")},2),0)'
        f['rebate'] = f'=IF({on},ROUND({zpl("营业返利", "其他收入")}+{tzs("厂家返利")},2),0)'
        f['oinc'] = f'=IF({on},ROUND({zpl("其他收入", "其他收入")},2),0)'
        f['mat'] = f'=IF({on},ROUND({x("cost")},2),0)'
        f['dist'] = f'=IF({on},ROUND(SUMIFS(sd_fee,sd_k,{k})+{zpl("配送成本", "费用")}+{tzs("商业费用调整")}-{x("burp")},2),0)'
        f['hb'] = f'=IF({on},ROUND(SUMIFS(hb_amt,hb_mi,{m},hb_ok,1),2),0)'
        f['rpt'] = (f'=IF({on},ROUND({x("gkp")}+{a("hb")}+{zpl("返点成本", "费用")}+{tzs("业务员补发")}-{tzs("业务员扣款")},2),0)')
        for n, key in E.items():
            extra = ''
            if n == '薪酬':
                extra = f'+SUMIFS(gz_exp,gz_mi,{m},gz_ok,1)'
            if n == '坏账损失':
                extra = f'+{tzs("坏账核销")}'
            f[key] = f'=IF({on},ROUND({zpl(n, "费用")}{extra},2),0)'
        f['rev'] = f'={a("sales")}+{a("rebate")}+{a("oinc")}'
        f['cost'] = f'={a("mat")}+{a("dist")}+{a("rpt")}'
        f['exp'] = '=' + '+'.join(a(key) for key in E.values())
        f['gp'] = f'={a("rev")}-{a("cost")}'
        f['profit'] = f'={a("gp")}-{a("exp")}'
        f['eq'] = f'=IF({on},ROUND(SUMIFS(zd_eqf,zd_mi,{m}),2),0)'
        f['unal'] = f'=IF({on},ROUND(SUMIFS(sd_unal,sd_k,{k}),2),0)'
        f['gk'] = f'=IF({on},ROUND({x("gkp")},2),0)'
        f['dj'] = f'=IF({on},ROUND({x("djamt")},2),0)'
        f['fee'] = f'=IF({on},ROUND({x("fee")},2),0)'
        f['bur'] = f'=IF({on},ROUND({x("burp")},2),0)'
        return f
    keys = (['k', 'mi', 'y', 'm', 'on', 'sales', 'rebate', 'oinc', 'mat', 'dist', 'hb', 'rpt'] + list(E.values())
            + ['rev', 'cost', 'exp', 'gp', 'profit', 'eq', 'unal', 'gk', 'dj', 'fee', 'bur'])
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
        f = {'j': i, 'name': f'=INDEX(acc_name,{i})&""', 'first': f'=INDEX(acc_first,{i})'}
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
    akeys = ['j', 'name', 'first', 'open', 'be', 'bs', 'bq0', 'bq', 'ine', 'oute', 'inq', 'outq']
    table(ws, 'ac', akeys, N_ACC, arow, text_keys=('name',), c0=c0)
