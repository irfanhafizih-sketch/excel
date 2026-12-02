"""Expected values of the report book (from tmodel96.Model) put on the cells they belong to: checks(wb, M) yields (label, got, want, tol)
for every report cell and every 底稿 cell the tests compare."""
import datetime as dt
from openpyxl.utils import get_column_letter as CL
from layout96 import *
from rbase96 import PL_LINES, PLK, ROWS, HOME, LR, ZCB, KB, CD, DJS, DS, DC, ZL, YC as YCS, GD_, HTR, FYM, ZJH, ZJM, YDD, WLG, ZCD, ZHD, LBD
import ledger96 as LG
import report96a as RA
from tmodel96 import rnd, div, serial, N, tr, isnum

EPOCH = dt.datetime(1899, 12, 30)


def val(ws, ref):
    v = ws[ref].value
    if isinstance(v, dt.datetime):
        return (v - EPOCH).days + (v - EPOCH).seconds / 86400
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, dt.time):
        return 0
    return v


def same(got, want, tol=0.005):
    if isinstance(want, (int, float)) and not isinstance(want, bool):
        if got in (None, ''):
            return abs(want) < tol
        if isinstance(got, bool):
            got = int(got)
        try:
            return abs(float(got) - want) < tol
        except (TypeError, ValueError):
            return False
    return (got if got is not None else '') == (want if want is not None else '')


def text_dec(x, lo, hi):
    """TEXT(x,"0.0000##"): at least lo decimals, up to hi"""
    s = f'{x:.{hi}f}'
    if '.' in s:
        head_, dec = s.split('.')
        dec = dec.rstrip('0')
        dec = dec + '0' * max(0, lo - len(dec))
        return head_ + '.' + dec
    return s


def num4(x):
    x4 = rnd(x, 4)
    return f'{x4:,.0f}' if x4 == int(x4) else f'{x:,.4f}'


class Checker:
    def __init__(self, wb):
        self.wb = wb
        self.out = []

    def eq(self, label, sheet, ref, want, tol=0.005):
        self.out.append((f'{sheet}!{ref} {label}', val(self.wb[sheet], ref), want, tol))


def checks(wb, M):
    C = Checker(wb)
    W = M.wlg_all()
    Z = M.zcd_all()
    A = M.zhd_all()
    L = M.lbd_all()
    Y = M.Y
    # ---------------------------------------------------------------- 底稿
    for m in range(1, N_MON + 1):
        rr = LG.D0 + m - 1
        for k in LG.YKEYS:
            if k == 'md':
                continue
            C.eq(f'ydd {k} m={m}', YDD, f'{LG.YC[k]}{rr}', Y[m][k], tol=0.0006 if k.startswith('k') else 0.005)
    for w in W + [None]:
        j = w['j'] if w else len(W) + 1
        rr = LG.D0 + j - 1
        for k in LG.WKEYS:
            want = w[k] if w else ('' if k in ('name', 'pbal') else j if k == 'j' else W[-1][k] if k in ('cc', 'arc', 'apc', 'sc', 'oc') else 0)
            C.eq(f'wlg {k} j={j}', WLG, f'{LG.WC[k]}{rr}', want, tol=0.0006 if k in ('kwm', 'kwy') else 0.005)
    for z in Z + [None]:
        i = z['i'] if z else len(Z) + 1
        rr = LG.D0 + i - 1
        for k in LG.ZKEYS:
            if z:
                want = z[k]
            else:
                want = ('' if k in ('no', 'name', 'kind', 'state') else i if k == 'i' else LG.FAR if k in ('s1', 'di') else Z[-1]['kk'] if k == 'kk'
                        else 0)
            C.eq(f'zcd {k} i={i}', ZCD, f'{LG.ZK_[k]}{rr}', want)
    for a in A + [None]:
        i = a['i'] if a else len(A) + 1
        rr = LG.D0 + i - 1
        for k in LG.AKEYS:
            want = a[k] if a else ('' if k in ('name', 'tname') else i if k == 'i' else A[-1]['kk'] if k == 'kk' else 0)
            C.eq(f'zhd {k} i={i}', ZHD, f'{LG.AC_[k]}{rr}', want)
    for c in L + [None]:
        i = c['i'] if c else len(L) + 1
        rr = LG.D0 + i - 1
        for k in LG.LKEYS:
            want = c[k] if c else ('' if k in ('name', 'gname') else i if k == 'i' else L[-1]['kk'] if k == 'kk' else 0)
            C.eq(f'lbd {k} i={i}', LBD, f'{LG.LC_[k]}{rr}', want)
    # ---------------------------------------------------------------- 利润表
    cols3 = [('B', M.at_now), ('C', M.year_sum), ('D', M.cum_sum)]
    for k in PLK:
        rr = ROWS[f'lr_{k}']
        for col_, f in cols3:
            C.eq(f'{k}', LR, f'{col_}{rr}', f(k))
        for j in range(12):
            C.eq(f'{k} {j + 1}月', LR, f'{CL(5 + j)}{rr}', M.at_m(k, j + 1))
    colv = {}
    for idx_, col_ in enumerate(['B', 'C', 'D'] + [CL(5 + j) for j in range(12)]):
        g = (lambda k: M.at_now(k)) if idx_ == 0 else (lambda k: M.year_sum(k)) if idx_ == 1 else (lambda k: M.cum_sum(k)) if idx_ == 2 else \
            (lambda k, i_=idx_: M.at_m(k, i_ - 2))
        colv[col_] = g
    for k, lab, fmt in RA.EXTRA_LR:
        rr = ROWS[f'lr_{k}']
        for col_, g in colv.items():
            if k in ('kout', 'kbuy'):
                want = g(k)
            elif k == 'avgp':
                want = div(g('re') + g('rs'), g('kout'))
            elif k == 'avgc':
                want = div(g('ce') + g('cb'), g('kout'))
            elif k == 'gpr':
                want = div(g('gp'), g('rev'))
            else:
                want = div(g('np'), g('rev'))
            C.eq(f'{k}', LR, f'{col_}{rr}', want, tol=0.0006 if k in ('kout', 'kbuy') else 0.000002 if fmt != KWH else 0.005)
    # ---------------------------------------------------------------- 资产负债表
    bsv = {}
    for col_, n, which in (('B', M.e, 'e'), ('C', M.s, 's'), ('D', 0, '0')):
        v = M.bs(n, which, W, Z, A)
        bsv[which] = v
        for k, _ in RA.BS_ROWS:
            if k in v:
                C.eq(f'{k} n={n}', ZCB, f'{col_}{ROWS["zc_" + k]}', v[k])
    BE = bsv['e']
    # ---------------------------------------------------------------- 经营看板
    kpi = [M.at_now('kout'), M.at_now('rev'), M.at_now('gp'), M.at_now('np'), M.year_sum('rev'), M.year_sum('np'),
           div(M.at_now('re') + M.at_now('rs'), M.at_now('kout')),
           div(M.at_now('ce') + M.at_now('cb') + M.at_now('fix'), M.at_now('kout')),
           div(M.at_now('kbuy') - M.at_now('kout'), M.at_now('kbuy')), div(M.at_now('kout'), M.power * 24 * M.days_in)]
    for i, wv in enumerate(kpi):
        C.eq(f'kpi{i}', KB, f'B{ROWS[f"kb_kpi{i}"]}', wv, tol=0.000002 if i >= 6 else 0.005)
    for j in range(12):
        rr = ROWS['kb_m0'] + j
        e_, f_ = M.at_m('kout', j + 1), M.at_m('kbuy', j + 1)
        for col_, wv in (('D', f'{j + 1}月'), ('E', e_), ('F', f_), ('G', M.at_m('rev', j + 1)), ('H', M.at_m('cogs', j + 1)),
                         ('I', M.at_m('gp', j + 1)), ('J', M.at_m('np', j + 1)), ('K', 0 if f_ <= 0 else (f_ - e_) / f_)):
            C.eq(f'看板 {j + 1}月', KB, f'{col_}{rr}', wv, tol=0.000002 if col_ == 'K' else 0.005)
    parts = [M.year_sum('ce'), M.year_sum('cb'), M.year_sum('dep'), M.year_sum('amo'), M.year_sum('ppd')] + \
        [M.year_sum(f'g{g}') for g in range(1, N_CG + 1)]
    for i, wv in enumerate(parts):
        C.eq(f'成本结构{i}', KB, f'N{ROWS["kb_c0"] + i}', max(0, wv))
    # ---------------------------------------------------------------- 首页
    for nmk in ('kout', 'rev', 'gp', 'np', 'kbuy'):
        rr = ROWS[f'home_ydd_{nmk}']
        C.eq(f'首页 {nmk}', HOME, f'B{rr}', M.at_now(nmk))
        C.eq(f'首页 {nmk} 本年', HOME, f'C{rr}', M.year_sum(nmk))
    loss_b = div(M.at_now('kbuy') - M.at_now('kout'), M.at_now('kbuy'))
    C.eq('首页 电损', HOME, f'B{ROWS["home_loss"]}', loss_b, tol=0.000002)
    C.eq('首页 电损 本年', HOME, f'C{ROWS["home_loss"]}', div(M.year_sum('kbuy') - M.year_sum('kout'), M.year_sum('kbuy')), tol=0.000002)
    bal = [BE['cash'], BE['adv'], BE['pre'], BE['ap'], BE['loan_s'] + BE['loan_o'], BE['fa_n'], BE['chk']]
    for i, wv in enumerate(bal):
        C.eq(f'首页 余额{i}', HOME, f'G{ROWS[f"home_bal{i}"]}', wv)
    reds = []
    for key in ('zj', 'sd', 'pt', 'gj', 'dj', 'zc', 'ht', 'units', 'qc'):
        rows = M.d[key]
        tips = [x['tip'] if isinstance(x, dict) else x[-1] for x in rows]
        reds.append(sum(1 for t in tips if t and not t.startswith('注意') and not t.startswith('（')))
    for i, wv in enumerate(reds):
        C.eq(f'首页 红字{i}', HOME, f'B{ROWS["home_red0"] + i}', wv)
    pdj = 1 if M.cur >= 1 and not any(r['ok'] and r['mi'] == M.cur for r in M.dj) else 0
    ppt = 1 if M.cur >= 1 and not any(r['ok'] and r['mi'] == M.cur for r in M.pt) else 0
    pgj = 1 if M.cur >= 1 and not any(g['mi'] == M.cur for g in M.gj) else 0
    rem = [BE['chk_a'] + BE['chk_l'], pdj, ppt, pgj, 1 if isnum(loss_b) and loss_b > M.loss_alert else 0]
    for i, wv in enumerate(rem):
        C.eq(f'首页 提醒{i}', HOME, f'B{ROWS["home_rem0"] + i}', wv)
    period = f'{M.y}年{M.mo}月'
    C.eq('首页 期间', HOME, 'A5', f'报表期间：{period}（开账 {M.open:%Y-%m-%d}，最后记账 {M.last_date:%Y-%m-%d}）')
    # ---------------------------------------------------------------- 车队对账
    fc = [w for w in W if w['fc']]
    f1 = ROWS['cd_first']
    tot = {}
    for k_, w in enumerate(fc):
        rr = f1 + k_
        row = {'A': w['name'], 'B': DW_TYPES[w['t'] - 1], 'C': -w['hb'], 'D': w['rcvm'], 'E': w['conm'], 'F': -w['he'], 'G': w['pbal'],
               'H': '' if w['pbal'] == '' else -w['he'] - w['pbal'], 'I': w['kwm'], 'J': w['revm'], 'K': w['rcvy'], 'L': w['cony'],
               'M': w['kwy'], 'N': w['revy'], 'O': div(w['cony'], w['kwy'])}
        for col_, wv in row.items():
            C.eq(f'车队 {w["name"]}', CD, f'{col_}{rr}', wv, tol=0.000002 if col_ == 'O' else 0.005)
            if col_ not in ('A', 'B', 'O'):
                tot[col_] = tot.get(col_, 0) + (wv if isnum(wv) else 0)
    C.eq('车队 空行', CD, f'A{f1 + len(fc)}', '')
    for col_, wv in tot.items():
        C.eq('车队 合计', CD, f'{col_}{f1 - 1}', wv)
    C.eq('车队 合计单价', CD, f'O{f1 - 1}', div(tot.get('L', 0), tot.get('M', 0)), tol=0.000002)
    # ---------------------------------------------------------------- 电价计算
    pr, before = M.price_row()
    P = {k: (N(pr[k]) if pr else 0) for k in ('p1', 'p2', 'p3', 'p4', 'p5', 'p6', 'p7', 'tp', 'tf', 'tv', 'pd', 'pc', 'ep', 'ef', 'ev', 'sp',
                                              'sf', 'sv')}
    if pr is None:
        a3 = '电价表还没有电价（先填【电价表】）'
    elif before:
        a3 = f'用的电价表：起用月份 {pr["month"].year}年{pr["month"].month}月'
    else:
        a3 = f'选的月份以前没有电价表，先用以后月份的（起用 {pr["month"].year}年{pr["month"].month}月）：按单价算跟账单的差，有一部分是两个月电价不一样'
    C.eq('电价 A3', DJS, 'A3', a3)
    t0 = ROWS['djs_tou']
    rows1 = [('p1', 'p2', 'p3'), ('p4', 'p4', 'p4'), ('p5', 'p5', 'p5'), ('p6', 'p6', 'p6'), ('p7', 'p7', 'p7')]
    sums = [0, 0, 0]
    for i, ks in enumerate(rows1):
        for j, k in enumerate(ks):
            C.eq(f'电价① {k}', DJS, f'{"BCD"[j]}{t0 - 5 + i}', P[k], tol=1e-7)
            sums[j] += P[k]
    for j in range(3):
        C.eq('电价① 合计', DJS, f'{"BCD"[j]}{t0}', sums[j], tol=1e-7)
    C.eq('电价① 说明', DJS, f'G{t0}', '峰＝' + '＋'.join(text_dec(P[k], 4, 6) for k in ('p1', 'p4', 'p5', 'p6', 'p7')) + '＝' + text_dec(sums[0], 4, 6))
    C.eq('电价 需量', DJS, f'B{t0 + 1}', P['pd'], tol=1e-7)
    C.eq('电价 容量', DJS, f'D{t0 + 1}', P['pc'], tol=1e-7)
    r0 = ROWS['djs_bill'] - 11
    Mn = M.at_now
    dd = {}
    for i, (q_, pk) in enumerate((('kbp', 'p1'), ('kbf', 'p2'), ('kbv', 'p3'))):
        rr = r0 + i
        C.eq('电价② 电量', DJS, f'B{rr}', Mn(q_), tol=0.0006)
        C.eq('电价② 单价', DJS, f'C{rr}', P[pk], tol=1e-7)
        dd[rr] = rnd(Mn(q_) * P[pk])
        C.eq('电价② 按单价', DJS, f'D{rr}', dd[rr])
    rr = r0 + 3
    dd[rr] = dd[r0] + dd[r0 + 1] + dd[r0 + 2]
    C.eq('电价② (1)', DJS, f'D{rr}', dd[rr])
    C.eq('电价② (1) 账单', DJS, f'E{rr}', Mn('agent'))
    C.eq('电价② (1) 差', DJS, f'F{rr}', Mn('agent') - dd[rr])
    for i, (pk, bk) in enumerate((('p4', 'lossf'), ('p5', 'trans'), ('p7', 'sys'), ('p6', 'fund'))):
        rr = r0 + 4 + i
        dd[rr] = rnd(Mn('kbuy') * P[pk])
        C.eq('电价② 电量', DJS, f'B{rr}', Mn('kbuy'), tol=0.0006)
        C.eq('电价② 单价', DJS, f'C{rr}', P[pk], tol=1e-7)
        C.eq('电价② 按单价', DJS, f'D{rr}', dd[rr])
        C.eq('电价② 账单', DJS, f'E{rr}', Mn(bk))
        C.eq('电价② 差', DJS, f'F{rr}', Mn(bk) - dd[rr])
    for i, bk in enumerate(('other', 'pf', 'basic')):
        rr = r0 + 8 + i
        dd[rr] = Mn(bk)
        C.eq('电价② 按单价', DJS, f'D{rr}', dd[rr])
        C.eq('电价② 账单', DJS, f'E{rr}', Mn(bk))
        C.eq('电价② 差', DJS, f'F{rr}', 0)
    C.eq('电价② 需量单价', DJS, f'C{r0 + 10}', P['pd'], tol=1e-7)
    rr = r0 + 11
    dt_ = sum(dd[k] for k in range(r0 + 3, r0 + 11))
    C.eq('电价② 合计', DJS, f'D{rr}', dt_)
    C.eq('电价② 合计账单', DJS, f'E{rr}', Mn('bill'))
    C.eq('电价② 合计差', DJS, f'F{rr}', Mn('bill') - dt_)
    avg = [div(Mn('bill'), Mn('kbuy')), div(Mn('bill'), Mn('kbuy') * (1 + M.tax_p)), div(Mn('ce'), Mn('kbuy')), div(Mn('cb'), Mn('kbuy')),
           rnd(Mn('kbp') * P['tp'] + Mn('kbf') * P['tf'] + Mn('kbv') * P['tv'])]
    for i, wv in enumerate(avg):
        C.eq(f'电价② 平均{i}', DJS, f'D{ROWS["djs_avg"] + i}', wv, tol=0.000002 if i < 4 else 0.005)
    p0 = ROWS['djs_plat']
    sb = se = sf = 0
    for i, (q_, pe, ps) in enumerate((('kpp', 'ep', 'sp'), ('kpf', 'ef', 'sf'), ('kpv', 'ev', 'sv'))):
        rr = p0 - 3 + i
        b_ = Mn(q_)
        e_, f_ = rnd(b_ * P[pe]), rnd(b_ * P[ps])
        for col_, wv in (('B', b_), ('C', P[pe]), ('D', P[ps]), ('E', e_), ('F', f_)):
            C.eq('电价③', DJS, f'{col_}{rr}', wv, tol=1e-7 if col_ in 'CD' else 0.0006 if col_ == 'B' else 0.005)
        sb, se, sf = sb + b_, se + e_, sf + f_
    C.eq('电价③ 合计电量', DJS, f'B{p0}', sb, tol=0.0006)
    C.eq('电价③ 合计电费', DJS, f'E{p0}', se)
    C.eq('电价③ 合计服务费', DJS, f'F{p0}', sf)
    plat = [(Mn('pfe'), Mn('pfs')), (Mn('pcp') + Mn('pdo'), None), (Mn('ppaid'), None), (Mn('order'), None), (Mn('ksd'), None)]
    for i, (a_, b_) in enumerate(plat):
        C.eq(f'电价③ 平台{i}', DJS, f'E{p0 + 1 + i}', a_, tol=0.0006)
        if b_ is not None:
            C.eq(f'电价③ 平台{i}F', DJS, f'F{p0 + 1 + i}', b_)
    q0 = ROWS['djs_per']
    kout = Mn('kout')
    per = [kout, div(Mn('re') + Mn('rs'), kout), div(Mn('re'), kout), div(Mn('rs'), kout), div(Mn('ce') + Mn('cb'), kout)]
    per.append('' if per[1] == '' or per[4] == '' else per[1] - per[4])
    for i, wv in enumerate(per):
        C.eq(f'电价④ {i}', DJS, f'B{q0 + i}', wv, tol=0.0006 if i == 0 else 0.000002)
    # ---------------------------------------------------------------- 电损分析
    d0 = ROWS['ds_first']
    for j in range(13):
        rr = d0 + j
        if j < 12:
            b_, c_, h_ = M.at_m('kbuy', j + 1), M.at_m('kout', j + 1), M.at_m('ce', j + 1)
        else:
            b_, c_, h_ = M.year_sum('kbuy'), M.year_sum('kout'), M.year_sum('ce')
        d_ = 0 if b_ <= 0 else b_ - c_
        e_ = '' if b_ <= 0 else d_ / b_
        f_ = '' if b_ <= 0 else h_ / b_
        g_ = 0 if b_ <= 0 else rnd(d_ * N(f_))
        i_ = '没有输出电量（平台统计、售电登记都没填）' if b_ > 0 and c_ <= 0 else '没有供电局账单' if b_ <= 0 < c_ else ''
        for col_, wv in (('B', b_), ('C', c_), ('D', d_), ('E', e_), ('F', f_), ('G', g_), ('H', h_), ('I', i_)):
            C.eq(f'电损 {j + 1}', DS, f'{col_}{rr}', wv, tol=0.0006 if col_ in 'BCD' else 0.000002 if col_ in 'EF' else 0.005)
    c0 = ROWS['ds_calc']
    b20, b21 = Mn('kbuy'), Mn('kout')
    b23 = '' if b20 <= 0 else (b20 - b21) / b20
    for i, wv in enumerate((b20, b21, b20 - b21, b23)):
        C.eq(f'电损算法{i}', DS, f'B{c0 + i}', wv, tol=0.0006 if i < 3 else 0.000002)
    C.eq('电损算法文字', DS, f'A{c0 + 4}', f'电损率：{num4(b20 - b21)}÷{num4(b20)}×100%＝{N(b23) * 100:.2f}%')
    # ---------------------------------------------------------------- 度电成本
    ro = ROWS['dc_rows']
    blocks = {}
    for col_, F in (('B', M.at_now), ('D', M.year_sum)):
        v = {}
        for k in ('kout', 'kbuy', 'ce', 'cb', 'dep', 'amo', 'ppd', 'fix') + tuple(f'g{g}' for g in range(1, N_CG + 1)):
            v[k] = F(k)
        v['REV'] = F('re') + F('rs')
        v['LOSS'] = 0 if F('kbuy') <= 0 else max(0, F('kbuy') - F('kout')) * F('ce') / F('kbuy')
        v['INT'] = sum(F(f'z{g}') for g in range(1, 6)) - sum(F(f'g{g}') for g in range(1, N_CG + 1))
        v['TOT'] = v['ce'] + v['cb'] + v['fix']
        v['PROFIT'] = v['REV'] + F('ro') - v['TOT']
        v['order'] = F('order')
        blocks[col_] = v
        pcol = 'C' if col_ == 'B' else 'E'
        for k, rr in ro.items():
            C.eq(f'度电 {k}', DC, f'{col_}{rr}', v[k], tol=0.0006 if k in ('kout', 'kbuy') else 0.005)
            if k not in ('kout', 'kbuy'):
                C.eq(f'度电每度 {k}', DC, f'{pcol}{rr}', div(v[k], v['kout']), tol=0.000002)
    x0 = ROWS['dc_bep']
    util0 = ROWS['dc_util']
    sc0 = ROWS['dc_scale']
    pr0 = ROWS['dc_price']
    for col_, v in blocks.items():
        p27 = div(v['REV'], v['kout'])
        p28 = div(v['ce'], v['kout'])
        p29 = '' if p27 == '' or p28 == '' else p27 - p28
        p30 = '' if N(p29) <= 0 else (v['cb'] + v['fix']) / p29
        p31 = div(v['TOT'], v['kout'])
        p32 = '' if p31 == '' else p31 * (1 if v['REV'] == 0 else v['order'] / v['REV'])
        p33 = '' if p30 == '' or N(v['kout']) == 0 else (v['kout'] - p30) / v['kout']
        for i, wv in enumerate((p27, p28, p29, p30, p31, p32, p33)):
            C.eq(f'量本利 {col_}{i}', DC, f'{col_}{x0 + i}', wv, tol=0.0006 if i == 3 else 0.000002)
        v['p28'], v['p29'], v['p30'] = p28, p29, p30
    vb = blocks['B']
    full = M.power * 24 * M.days_in
    ul = [M.power, M.days_in, full, div(vb['kout'], full), div(vb['kout'], M.piles * M.days_in),
          '' if vb['p30'] == '' or N(full) == 0 else vb['p30'] / full]
    for i, wv in enumerate(ul):
        C.eq(f'利用率{i}', DC, f'B{util0 + i}', wv, tol=0.000002 if i in (3, 5) else 0.0006)
    for i, k in enumerate((0.5, 0.75, 1, 1.25, 1.5, 2, 3)):
        rr = sc0 + i
        b_ = vb['kout'] * k
        C.eq('规模', DC, f'A{rr}', f'{int(k * 100)}%')
        C.eq('规模电量', DC, f'B{rr}', b_, tol=0.0006)
        C.eq('规模成本', DC, f'C{rr}', '' if b_ <= 0 else N(vb['p28']) + (vb['cb'] + vb['fix']) / b_, tol=0.000002)
        C.eq('规模利润', DC, f'D{rr}', '' if b_ <= 0 else b_ * N(vb['p29']) - (vb['cb'] + vb['fix']))
    ctot = div(vb['TOT'], vb['kout'])
    b55 = '' if ctot == '' else ctot / (1 - 0.2)
    b56 = '' if b55 == '' else b55 * (1 if vb['REV'] == 0 else vb['order'] / vb['REV'])
    b57 = '' if vb['kout'] == 0 else vb['ce'] / vb['kout'] * (1 + M.tax_p)
    b58 = '' if b56 == '' or b57 == '' else b56 - b57
    for i, wv in enumerate((0.2, b55, b56, b57, b58)):
        C.eq(f'定价{i}', DC, f'B{pr0 + i}', wv, tol=0.000002)
    # ---------------------------------------------------------------- 往来账龄
    def aging(rows_, first, sign, label):
        tot_ = {}
        for k_, w in enumerate(rows_):
            rr = first + k_
            bal_ = sign * w['he']
            mn = lambda d: min(bal_, w[f'a{d}'])
            row = {'A': w['name'], 'B': DW_TYPES[w['t'] - 1], 'C': bal_, 'D': mn(30), 'E': mn(90) - mn(30), 'F': mn(180) - mn(90),
                   'G': mn(365) - mn(180), 'H': bal_ - mn(365), 'I': w['days'], 'J': max(0, bal_ - w['aterm'])}
            for col_, wv in row.items():
                C.eq(f'{label} {w["name"]}', ZL, f'{col_}{rr}', wv)
                if col_ not in ('A', 'B', 'I'):
                    tot_[col_] = tot_.get(col_, 0) + wv
        C.eq(f'{label} 空行', ZL, f'A{first + len(rows_)}', '')
        for col_ in 'CDEFGHJ':
            C.eq(f'{label} 合计', ZL, f'{col_}{first - 1}', tot_.get(col_, 0))
    aging([w for w in W if w['far']], ROWS['zl_ar'], 1, '应收')
    aging([w for w in W if w['fap']], ROWS['zl_ap'], -1, '应付')
    fo = [w for w in W if w['fo']]
    tot = {}
    for k_, w in enumerate(fo):
        rr = ROWS['zl_o'] + k_
        row = {'A': w['name'], 'B': DW_TYPES[w['t'] - 1], 'C': w['oe'], 'D': w['le'], 'E': w['he'] if w['t'] >= 8 else 0}
        for col_, wv in row.items():
            C.eq(f'其他往来 {w["name"]}', ZL, f'{col_}{rr}', wv)
            if col_ in 'CDE':
                tot[col_] = tot.get(col_, 0) + wv
    for col_ in 'CDE':
        C.eq('其他往来 合计', ZL, f'{col_}{ROWS["zl_o"] - 1}', tot.get(col_, 0))
    # ---------------------------------------------------------------- 资金预测
    yr = ROWS['yc_rows']
    e = M.e
    zexp = 0 if e < 1 else (Y[e]['zexp'] + (Y[e - 1]['zexp'] if e >= 2 else 0) + (Y[e - 2]['zexp'] if e >= 3 else 0)) / min(3, e)
    base = dict(kwh=Mn('kout'), price=div(Mn('order'), Mn('ksd')), loss=div(Mn('kbuy') - Mn('kout'), Mn('kbuy')),
                bprice=div(Mn('bill'), Mn('kbuy')), fixed=zexp)
    beg = BE['cash']
    for i in range(6):
        col_ = CL(2 + i)
        mo = M.mo + i + 1
        yy = M.y + (mo - 1) // 12
        C.eq('预测 月份', YCS, f'{col_}4', f'{yy}年{(mo - 1) % 12 + 1}月')
        rcv = rnd(N(base['kwh']) * N(base['price']))
        buy = 0 if N(base['loss']) >= 1 else rnd(N(base['kwh']) / (1 - N(base['loss'])) * N(base['bprice']))
        net = rcv - buy - N(base['fixed'])
        vals = dict(base, rcv=rcv, buy=buy, net=net, beg=beg, end=beg + net)
        for k, wv in vals.items():
            C.eq(f'预测 {k} {i}', YCS, f'{col_}{yr[k]}', wv, tol=0.0006 if k == 'kwh' else 0.000002 if k in ('price', 'loss', 'bprice') else 0.005)
        beg = beg + net
    ref = [BE['cash'], BE['adv'], BE['ap'], BE['pre'], BE['loan_s'] + BE['loan_o']]
    for i, wv in enumerate(ref):
        C.eq(f'预测 参考{i}', YCS, f'B{yr["end"] + 3 + i}', wv)
    # ---------------------------------------------------------------- 股东投入
    fs = [w for w in W if w['fs']]
    allt = sum(w['ce'] + w['le'] for w in fs)
    tot = {}
    for k_, w in enumerate(fs):
        rr = ROWS['gd_first'] + k_
        t_ = w['ce'] + w['le']
        row = {'A': w['name'], 'B': w['share'], 'C': w['ce'], 'D': w['le'], 'E': t_, 'F': div(t_, allt), 'G': allt * w['share'],
               'H': t_ - allt * w['share'], 'I': w['ce'] - w['cs'], 'J': w['le'] - w['ls']}
        for col_, wv in row.items():
            C.eq(f'股东 {w["name"]}', GD_, f'{col_}{rr}', wv, tol=0.000002 if col_ in 'BF' else 0.005)
            if col_ != 'A':
                tot[col_] = tot.get(col_, 0) + (wv if isnum(wv) else 0)
    for col_, wv in tot.items():
        C.eq('股东 合计', GD_, f'{col_}{ROWS["gd_first"] - 1}', wv, tol=0.000002 if col_ in 'BF' else 0.005)
    # ---------------------------------------------------------------- 合同汇总
    hs = [h for h in M.ht if h['ok']]
    tot = {}
    for k_, h in enumerate(hs):
        rr = ROWS['htr_first'] + k_
        paid = M.ht_paid(h)
        amt = N(h['amt'])
        row = {'A': tr(h['no']) if h['no'] is not None else '', 'B': serial(h['date']) if h['date'] else '', 'C': h['name'] or '',
               'D': h['type'] or '', 'E': amt, 'F': h['party'] or '', 'G': paid, 'H': N(h['inv']), 'I': paid - N(h['inv']),
               'J': '' if amt == 0 else amt - paid, 'K': h['state'] or '', 'L': h['term'] or '', 'M': ''}
        for col_, wv in row.items():
            C.eq(f'合同 {h["name"]}', HTR, f'{col_}{rr}', wv)
            if col_ in 'EGHIJ':
                tot[col_] = tot.get(col_, 0) + (wv if isnum(wv) else 0)
    for col_ in 'EGHIJ':
        C.eq('合同 合计', HTR, f'{col_}{ROWS["htr_first"] - 1}', tot.get(col_, 0))
    # ---------------------------------------------------------------- 费用明细
    auto_k = ['ce', 'cb', 'd11', 'd12', 'd13', 'd21', 'd22', 'd23', 'd31', 'd32', 'd33', 'gain']
    for i, k in enumerate(auto_k):
        rr = 5 + i
        C.eq(f'费用 {k}', FYM, f'C{rr}', M.at_now(k))
        C.eq(f'费用 {k} 本年', FYM, f'D{rr}', M.year_sum(k))
        for j in range(12):
            C.eq(f'费用 {k} {j + 1}月', FYM, f'{CL(5 + j)}{rr}', M.at_m(k, j + 1))
    act = [c for c in L if c['act']]
    for k_, c in enumerate(act):
        rr = ROWS['fym_first'] + k_
        row = {'A': c['name'], 'B': c['gname'], 'C': c['cm'], 'D': c['cy']}
        row.update({CL(5 + j): c[f'm{j + 1}'] for j in range(12)})
        for col_, wv in row.items():
            C.eq(f'费用类别 {c["name"]}', FYM, f'{col_}{rr}', wv)
    C.eq('费用类别 空行', FYM, f'A{ROWS["fym_first"] + len(act)}', '')
    # ---------------------------------------------------------------- 资金汇总
    acts = [a for a in A if a['act']]
    tot = {}
    for k_, a in enumerate(acts):
        rr = ROWS['zjh_first'] + k_
        row = {'A': a['name'], 'B': a['tname'], 'C': a['bs'], 'D': a['bb'], 'E': a['inm'], 'F': a['outm'], 'G': a['be'], 'H': a['iny'],
               'I': a['outy']}
        for col_, wv in row.items():
            C.eq(f'资金 {a["name"]}', ZJH, f'{col_}{rr}', wv)
            if col_ not in 'AB':
                tot[col_] = tot.get(col_, 0) + wv
    for col_, wv in tot.items():
        C.eq('资金 合计', ZJH, f'{col_}{ROWS["zjh_first"] - 1}', wv)
    # ---------------------------------------------------------------- 折旧摊销
    za = [z for z in Z if z['act']]
    tot = {}
    for k_, z in enumerate(za):
        rr = ROWS['zjm_first'] + k_
        row = {'A': z['no'], 'B': z['name'], 'C': z['kind'], 'D': z['cost'], 'E': z['n'], 'F': z['mdep'], 'G': z['depm'], 'H': z['depy'],
               'I': z['acce'], 'J': z['cost'] - z['acce'] if z['ine'] == 1 else 0, 'K': z['state'], 'L': ZC_PL[max(1, z['pl']) - 1]}
        for col_, wv in row.items():
            C.eq(f'折旧 {z["no"]}', ZJM, f'{col_}{rr}', wv)
            if col_ in 'DGHIJ':
                tot[col_] = tot.get(col_, 0) + wv
    for col_ in 'DGHIJ':
        C.eq('折旧 合计', ZJM, f'{col_}{ROWS["zjm_first"] - 1}', tot.get(col_, 0))
    return C.out
