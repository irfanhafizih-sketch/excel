"""Expected values of the report book (from tmodel115b.Model) put on the cells they belong to: checks(wb, M) yields (label, got, want, tol)
for every report cell and every 底稿 cell the tests compare."""
import datetime as dt
from openpyxl.utils import get_column_letter as CL
from layout115 import *
from rbase115 import (PLK, ROWS, HOME, LR, ZCB, KB, CD, DJS, DS, DC, ZL, YC as YCS, GD_, HTR, FYM, ZJH, ZJM, YDD, WLG, ZCD, ZHD, LBD, DKD, QCD,
                     KMD, PZD, MXD, KMB, MXZ, PZL, PZ, DKM)
import ledger115 as LG
import ledger115b as LB
import ledger115c as LC
import report115a as RA
from report115d import N_PZL, N_PZV, N_MXL
from tmodel115 import rnd, div, serial, N, tr, isnum, from_serial
from tmodel115b import cn_upper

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


def name_ref(wb, name):
    t = wb.defined_names[name].attr_text
    sh, ref = t.rsplit('!', 1)
    return sh.strip("'"), ref.replace('$', '')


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


def dirn(b):
    return '平' if abs(b) < 0.005 else '借' if b > 0 else '贷'


class Checker:
    def __init__(self, wb):
        self.wb = wb
        self.out = []

    def eq(self, label, sheet, ref, want, tol=0.005):
        self.out.append((f'{sheet}!{ref} {label}', val(self.wb[sheet], ref), want, tol))

    def nm(self, label, name, want, tol=0.005):
        sh, ref = name_ref(self.wb, name)
        self.eq(f'{label} ({name})', sh, ref, want, tol)


def qcd_rows(M):
    """期初底稿 every row (k, v, pk) in sheet order"""
    out = []
    for i in range(1, N_ACC + 1):
        a = M.accounts[i - 1] if i <= len(M.accounts) else None
        out.append((a['km'] * 1000 + i, a['open'], 0) if a else (0, 0, 0))
    for j in range(1, N_DW + 1):
        u = M.units[j - 1] if j <= len(M.units) else None
        out.append((u['km'] * 1000 + j, rnd(u['ar0'] - u['ap0']), u['kgrp'] * 1000 + j) if u and u['ok'] else (0, 0, 0))
    for j in range(1, N_DW + 1):
        u = M.units[j - 1] if j <= len(M.units) else None
        out.append((SYS['oar'] * 1000 + j, rnd(u['o0']), 2000 + j) if u and u['ok'] else (0, 0, 0))
    for blk in ('a', 'b'):
        for i in range(1, N_ZC + 1):
            a = M.zca[i - 1] if i <= len(M.zca) else None
            in0 = a and a['ok'] and a['bi'] <= 0 and a['di'] > 0
            if blk == 'a':
                out.append((a['akm'], rnd(a['cost'] - (0 if a['grp'] == 1 else a['base'])), 0) if in0 else (0, 0, 0))
            else:
                out.append((SYS['accd'] * 1000 + a['kind_i'], -rnd(a['base']), 0) if in0 and a['grp'] == 1 else (0, 0, 0))
    for blk in ('p', 'i'):
        for i in range(1, N_LN + 1):
            x = M.ln[i - 1] if i <= len(M.ln) else None
            if x and x['ok']:
                out.append((x['km'] * 1000 + i, -rnd(x['p0']), 0) if blk == 'p' else (SYS['int'] * 1000 + i, -rnd(x['i0']), 0))
            else:
                out.append((0, 0, 0))
    for i in range(1, N_QC + 1):
        q = M.qc[i - 1] if i <= len(M.qc) else None
        out.append((q['lk'], q['v'], q['pk']) if q and q['ok'] else (0, 0, 0))
    out.append((SYS['re'] * 1000, M.re_open, 0))
    return out


def checks(wb, M):
    C = Checker(wb)
    W, Z, A, L, Y = M.W, M.Z, M.A, M.LB, M.Y
    MN, YS = M.at_now, M.year_sum
    # ---------------------------------------------------------------- 月度底稿
    for m in range(1, N_MON + 1):
        rr = LG.D0 + m - 1
        for k in LG.YKEYS:
            if k == 'md':
                continue
            C.eq(f'ydd {k} m={m}', YDD, f'{LG.YC[k]}{rr}', Y[m][k], tol=0.0006 if k.startswith('k') else 0.005)
    # ---------------------------------------------------------------- 贷款底稿
    for i in range(1, N_LN + 1):
        rr = LG.D0 + i - 1
        dk = M.DK[i - 1] if i <= len(M.DK) else None
        for k in LG.DKEYS:
            if dk is None:
                want = i if k == 'i' else '' if k == 'no' else FAR if k == 's' else M.DK[-1]['kk'] if k == 'kk' else 0
            elif k[0] in 'fba' and k[1:].isdigit() and int(k[1:]) >= 1:
                want = dk[k[0]][int(k[1:])]
            else:
                want = dk.get(k, None)
                if k == 'i':
                    want = i
            C.eq(f'dkd {k} i={i}', DKD, f'{LG.DKC[k]}{rr}', want, tol=0.00001 if k == 'rate' else 0.005)
    # ---------------------------------------------------------------- 期初底稿
    for n_, (k, v, pk) in enumerate(qcd_rows(M)):
        rr = LG.D0 + n_
        C.eq(f'qcd k #{n_}', QCD, f'{LB.QC_["k"]}{rr}', k)
        C.eq(f'qcd v #{n_}', QCD, f'{LB.QC_["v"]}{rr}', v)
        C.eq(f'qcd pk #{n_}', QCD, f'{LB.QC_["pk"]}{rr}', pk)
    # ---------------------------------------------------------------- 往来、资产、账户、类别底稿
    for w in W:
        rr = LG.D0 + w['j'] - 1
        for k in LG.WKEYS:
            C.eq(f'wlg {k} j={w["j"]}', WLG, f'{LG.WC[k]}{rr}', w[k], tol=0.0006 if k in ('kwm', 'kwy') else 0.00001 if k == 'share' else 0.005)
    for z in Z:
        rr = LG.D0 + z['i'] - 1
        for k in LG.ZKEYS:
            C.eq(f'zcd {k} i={z["i"]}', ZCD, f'{LG.ZK_[k]}{rr}', z[k])
    for a in A:
        rr = LG.D0 + a['i'] - 1
        for k in LG.AKEYS:
            C.eq(f'zhd {k} i={a["i"]}', ZHD, f'{LG.AC_[k]}{rr}', a[k])
    for c in L:
        rr = LG.D0 + c['i'] - 1
        for k in LG.LKEYS:
            C.eq(f'lbd {k} i={c["i"]}', LBD, f'{LG.LC_[k]}{rr}', c[k])
    # ---------------------------------------------------------------- 科目底稿
    for n_, r in enumerate(M.KD):
        rr = LG.D0 + n_
        for k in LB.KKEYS:
            if k in ('j', 'lo', 'hi', 'pl') and not r['act'] and r['typ'] in (2, 4, 6):
                continue
            want = r.get(k)
            if k == 'name' and r['typ'] in (3, 5):
                want = r['name']
            if k == 'ks':
                want = r['sk'] if r['shw'] else ''
            C.eq(f'kmd {k} #{n_ + 1} typ{r["typ"]}.{r["n"]}', KMD, f'{LB.KC[k]}{rr}', want)
    # ---------------------------------------------------------------- 凭证底稿 ① ② ③
    for m in range(1, N_MON + 1):
        rr = LG.D0 + m - 1
        for k in LC.MKEYS:
            C.eq(f'pzm {k} m={m}', PZD, f'{LC.MC[k]}{rr}', M.PM[m][k])
    for n_, p in enumerate(M.PS):
        rr = LG.D0 + n_
        for k in LC.SKEYS:
            C.eq(f'pzs {k} #{n_ + 1}', PZD, f'{LC.SC_[k]}{rr}', p[k])
    for n_, h in enumerate(M.H):
        rr = LG.D0 + n_
        for k in LC.HKEYS:
            C.eq(f'pzh {k} t{h["t"]}.{h["k"]}', PZD, f'{LC.HC_[k]}{rr}', h[k])
    C.nm('凭月', '凭月', M.vm)
    # ---------------------------------------------------------------- 明细底稿
    mx = M.mx
    for k in ('km', 'ax', 'aux', 'pl', 's', 'e', 'ok', 'ms', 'me', 'mst'):
        C.nm(f'明细 {k}', f'mx_{k}', mx[k])
    keyof = {(x['src'], x['row'], x['q']): key_ for key_, x in M.mx_src}
    for x in M.L:
        if x['src'] == 'sg' and x['row'] > len(M.sg):
            continue
        col_ = CL(LC.MX_COL[x['src']] + x['q'] - 1)
        C.eq(f'mxd {x["src"]}{x["row"]}.{x["q"]}', MXD, f'{col_}{LG.D0 + x["row"] - 1}', keyof.get((x['src'], x['row'], x['q']), ''))
    for m in range(1, N_MON + 1):
        rr = LG.D0 + m - 1
        v = M.mxv[m]
        C.eq(f'mxv srcm m={m}', MXD, f'{LC.MV_["srcm"]}{rr}', v['srcm'])
        for vt in range(1, LC.VT_N + 1):
            C.eq(f'mxv v{vt} m={m}', MXD, f'{LC.MV_["v" + str(vt)]}{rr}', v['v'][vt - 1])
            want = v['me'] * 100000 + 90000 + vt if abs(v['v'][vt - 1]) > 0.005 else ''
            C.eq(f'mxv key{vt} m={m}', MXD, f'{CL(LC.MX_COL["vt"] + vt - 1)}{rr}', want)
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
            C.eq(f'{k}', LR, f'{col_}{rr}', want, tol=0.0006 if k in ('kout', 'kbuy') else 0.000002)
    # ---------------------------------------------------------------- 资产负债表
    for col_, which in (('B', 'e'), ('C', 's'), ('D', '0')):
        v = M.BSV[which]
        for k, _ in RA.BS_ROWS:
            if k in v:
                C.eq(f'{k} {which}', ZCB, f'{col_}{ROWS["zc_" + k]}', v[k])
    BE = M.BSV['e']
    # ---------------------------------------------------------------- 经营看板
    kpi = [MN('kout'), MN('rev'), MN('gp'), MN('np'), YS('rev'), YS('np'), div(MN('re') + MN('rs'), MN('kout')),
           div(MN('ce') + MN('cb') + MN('fix'), MN('kout')), div(MN('kbuy') - MN('kout'), MN('kbuy')), div(MN('kout'), M.power * 24 * M.days_in)]
    for i, wv in enumerate(kpi):
        C.eq(f'kpi{i}', KB, f'B{ROWS[f"kb_kpi{i}"]}', wv, tol=0.000002 if i >= 6 else 0.005)
    for j in range(12):
        rr = ROWS['kb_m0'] + j
        e_, f_ = M.at_m('kout', j + 1), M.at_m('kbuy', j + 1)
        for col_, wv in (('D', f'{j + 1}月'), ('E', e_), ('F', f_), ('G', M.at_m('rev', j + 1)), ('H', M.at_m('cogs', j + 1)),
                         ('I', M.at_m('gp', j + 1)), ('J', M.at_m('np', j + 1)), ('K', 0 if f_ <= 0 else (f_ - e_) / f_)):
            C.eq(f'看板 {j + 1}月', KB, f'{col_}{rr}', wv, tol=0.000002 if col_ == 'K' else 0.005)
    parts = [YS('ce'), YS('cb'), YS('dep'), YS('amo'), YS('ppd')] + [YS(f'g{g}') for g in range(1, N_CG + 1)]
    for i, wv in enumerate(parts):
        C.eq(f'成本结构{i}', KB, f'N{ROWS["kb_c0"] + i}', max(0, wv))
    # ---------------------------------------------------------------- 首页
    for nmk in ('kout', 'rev', 'gp', 'np', 'kbuy'):
        rr = ROWS[f'home_ydd_{nmk}']
        C.eq(f'首页 {nmk}', HOME, f'B{rr}', MN(nmk), tol=0.0006)
        C.eq(f'首页 {nmk} 本年', HOME, f'C{rr}', YS(nmk), tol=0.0006)
    loss_b = div(MN('kbuy') - MN('kout'), MN('kbuy'))
    C.eq('首页 电损', HOME, f'B{ROWS["home_loss"]}', loss_b, tol=0.000002)
    C.eq('首页 电损 本年', HOME, f'C{ROWS["home_loss"]}', div(YS('kbuy') - YS('kout'), YS('kbuy')), tol=0.000002)
    bal = [BE['cash'], BE['adv'], BE['pre'], BE['ap'], BE['loan_s'] + BE['loan_h'] + BE['loan_l'], BE['fa_n'], BE['chk']]
    for i, wv in enumerate(bal):
        C.eq(f'首页 余额{i}', HOME, f'G{ROWS[f"home_bal{i}"]}', wv)
    reds = []
    for key in ('zj', 'sd', 'gj', 'dj', 'zc', 'ht', 'units', 'qc', 'km', 'ln', 'sg'):
        rows = M.d[key]
        tips = [x['tip'] if isinstance(x, dict) else x[-1] for x in rows]
        reds.append(sum(1 for t in tips if t and not t.startswith('注意') and not t.startswith('（')))
    ored = lambda tips: sum(1 for t in tips if t and not t.startswith('注意'))
    reds.append(ored([M.ob.stats(x)['tip'] for x in M.ob.M]))
    reds.append(ored([b['tip'] for b in M.ob.B]) + ored([g['tip'] for g in M.ob.G]))
    for i, wv in enumerate(reds):
        C.eq(f'首页 红字{i}', HOME, f'B{ROWS["home_red0"] + i}', wv)
    pdj = 1 if M.cur >= 1 and not any(r['ok'] and r['mi'] == M.cur for r in M.dj) else 0
    pno = 1 if M.cur >= 1 and not any(r['ok'] and r['mi'] == M.cur for r in M.pt) else 0
    pub = sum(r['order'] for r in M.sd if r['src'] == 4 and r['mi'] == M.cur and r['mi'] > 0)
    pwx = W[M.wxp - 1]['he'] if M.wxp > 0 else 0
    pgj = 1 if M.cur >= 1 and not any(g['mi'] == M.cur for g in M.gj) else 0
    rem = [BE['chk_a'] + BE['chk_l'], pdj, pno, pub, pwx, pgj, 1 if isnum(loss_b) and loss_b > M.loss_alert else 0,
           1 if M.KB_a3.startswith('借贷不平') else 0, MN('plchk')]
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
            C.eq(f'车队 {w["name"]}', CD, f'{col_}{rr}', wv, tol=0.000002 if col_ == 'O' else 0.0006 if col_ in 'IM' else 0.005)
            if col_ not in ('A', 'B', 'O'):
                tot[col_] = tot.get(col_, 0) + (wv if isnum(wv) else 0)
    C.eq('车队 空行', CD, f'A{f1 + len(fc)}', '')
    for col_, wv in tot.items():
        C.eq('车队 合计', CD, f'{col_}{f1 - 1}', wv, tol=0.0006 if col_ in 'IM' else 0.005)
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
    dd = {}
    for i, (q_, pk) in enumerate((('kbp', 'p1'), ('kbf', 'p2'), ('kbv', 'p3'))):
        rr = r0 + i
        C.eq('电价② 电量', DJS, f'B{rr}', MN(q_), tol=0.0006)
        C.eq('电价② 单价', DJS, f'C{rr}', P[pk], tol=1e-7)
        dd[rr] = rnd(MN(q_) * P[pk])
        C.eq('电价② 按单价', DJS, f'D{rr}', dd[rr])
    rr = r0 + 3
    dd[rr] = dd[r0] + dd[r0 + 1] + dd[r0 + 2]
    C.eq('电价② (1)', DJS, f'D{rr}', dd[rr])
    C.eq('电价② (1) 账单', DJS, f'E{rr}', MN('agent'))
    C.eq('电价② (1) 差', DJS, f'F{rr}', MN('agent') - dd[rr])
    for i, (pk, bk) in enumerate((('p4', 'lossf'), ('p5', 'te'), ('p7', 'sys'), ('p6', 'fund'))):
        rr = r0 + 4 + i
        dd[rr] = rnd(MN('kbuy') * P[pk])
        C.eq('电价② 电量', DJS, f'B{rr}', MN('kbuy'), tol=0.0006)
        C.eq('电价② 单价', DJS, f'C{rr}', P[pk], tol=1e-7)
        C.eq('电价② 按单价', DJS, f'D{rr}', dd[rr])
        C.eq('电价② 账单', DJS, f'E{rr}', MN(bk))
        C.eq('电价② 差', DJS, f'F{rr}', MN(bk) - dd[rr])
    for i, bk in enumerate(('other', 'pf')):
        rr = r0 + 8 + i
        dd[rr] = MN(bk)
        C.eq('电价② 按单价', DJS, f'D{rr}', dd[rr])
        C.eq('电价② 账单', DJS, f'E{rr}', MN(bk))
        C.eq('电价② 差', DJS, f'F{rr}', 0)
    rr = r0 + 10
    dd[rr] = rnd(MN('tdk') * P['pd'])
    C.eq('电价② 需量', DJS, f'B{rr}', MN('tdk'), tol=0.0006)
    C.eq('电价② 需量单价', DJS, f'C{rr}', P['pd'], tol=1e-7)
    C.eq('电价② 基本电费按单价', DJS, f'D{rr}', dd[rr])
    C.eq('电价② 基本电费账单', DJS, f'E{rr}', MN('basic'))
    C.eq('电价② 基本电费差', DJS, f'F{rr}', MN('basic') - dd[rr])
    rr = r0 + 11
    dt_ = sum(dd[k] for k in range(r0 + 3, r0 + 11))
    C.eq('电价② 合计', DJS, f'D{rr}', dt_)
    C.eq('电价② 合计账单', DJS, f'E{rr}', MN('bill'))
    C.eq('电价② 合计差', DJS, f'F{rr}', MN('bill') - dt_)
    avg = [div(MN('bill'), MN('kbuy')), div(MN('ce'), MN('kbuy')), div(MN('cb'), MN('kbuy')),
           rnd(MN('kbp') * P['tp'] + MN('kbf') * P['tf'] + MN('kbv') * P['tv'])]
    for i, wv in enumerate(avg):
        C.eq(f'电价② 平均{i}', DJS, f'D{ROWS["djs_avg"] + i}', wv, tol=0.000002 if i < 3 else 0.005)
    p0 = ROWS['djs_plat']
    sb = se = sf = 0
    for i, (q_, pe, ps) in enumerate((('kpp', 'ep', 'sp'), ('kpf', 'ef', 'sf'), ('kpv', 'ev', 'sv'))):
        rr = p0 - 3 + i
        b_ = MN(q_)
        e_, f_ = rnd(b_ * P[pe]), rnd(b_ * P[ps])
        for col_, wv in (('B', b_), ('C', P[pe]), ('D', P[ps]), ('E', e_), ('F', f_)):
            C.eq('电价③', DJS, f'{col_}{rr}', wv, tol=1e-7 if col_ in 'CD' else 0.0006 if col_ == 'B' else 0.005)
        sb, se, sf = sb + b_, se + e_, sf + f_
    C.eq('电价③ 合计电量', DJS, f'B{p0}', sb, tol=0.0006)
    C.eq('电价③ 合计电费', DJS, f'E{p0}', se)
    C.eq('电价③ 合计服务费', DJS, f'F{p0}', sf)
    plat = [(MN('pfe'), MN('pfs')), (MN('pcp') + MN('pdo'), None), (MN('ppaid'), None), (MN('order'), None), (MN('kout'), None)]
    for i, (a_, b_) in enumerate(plat):
        C.eq(f'电价③ 平台{i}', DJS, f'E{p0 + 1 + i}', a_, tol=0.0006)
        if b_ is not None:
            C.eq(f'电价③ 平台{i}F', DJS, f'F{p0 + 1 + i}', b_)
    q0 = ROWS['djs_per']
    kout = MN('kout')
    per = [kout, div(MN('re') + MN('rs'), kout), div(MN('re'), kout), div(MN('rs'), kout), div(MN('ce') + MN('cb'), kout)]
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
            b_, c_, h_ = YS('kbuy'), YS('kout'), YS('ce')
        d_ = 0 if b_ <= 0 else b_ - c_
        e_ = '' if b_ <= 0 else d_ / b_
        f_ = '' if b_ <= 0 else h_ / b_
        g_ = 0 if b_ <= 0 else rnd(d_ * N(f_))
        i_ = '没有输出电量（订单本、售电登记都没有）' if b_ > 0 and c_ <= 0 else '没有供电局账单' if b_ <= 0 < c_ else ''
        for col_, wv in (('B', b_), ('C', c_), ('D', d_), ('E', e_), ('F', f_), ('G', g_), ('H', h_), ('I', i_)):
            C.eq(f'电损 {j + 1}', DS, f'{col_}{rr}', wv, tol=0.0006 if col_ in 'BCD' else 0.000002 if col_ in 'EF' else 0.005)
    c0 = ROWS['ds_calc']
    b20, b21 = MN('kbuy'), MN('kout')
    b23 = '' if b20 <= 0 else (b20 - b21) / b20
    for i, wv in enumerate((b20, b21, b20 - b21, b23)):
        C.eq(f'电损算法{i}', DS, f'B{c0 + i}', wv, tol=0.0006 if i < 3 else 0.000002)
    C.eq('电损算法文字', DS, f'A{c0 + 4}', f'电损率：{num4(b20 - b21)}÷{num4(b20)}×100%＝{N(b23) * 100:.2f}%')
    # ---------------------------------------------------------------- 度电成本
    ro = ROWS['dc_rows']
    blocks = {}
    for col_, F in (('B', MN), ('D', YS)):
        v = {}
        for k in ('kout', 'kbuy', 'ce', 'cb', 'dep', 'amo', 'ppd', 'fix', 'intx') + tuple(f'g{g}' for g in range(1, N_CG + 1)):
            v[k] = F(k)
        v['REV'] = F('re') + F('rs')
        v['LOSS'] = 0 if F('kbuy') <= 0 else max(0, F('kbuy') - F('kout')) * F('ce') / F('kbuy')
        v['INT'] = sum(F(f'z{g}') for g in range(1, 6)) - sum(F(f'g{g}') for g in range(1, N_CG + 1))
        v['TOT'] = v['ce'] + v['cb'] + v['fix']
        v['PROFIT'] = v['REV'] + F('ro') - v['TOT']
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
        p33 = '' if p30 == '' or N(v['kout']) == 0 else (v['kout'] - p30) / v['kout']
        for i, wv in enumerate((p27, p28, p29, p30, p31, p33)):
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
    b56 = '' if vb['kout'] == 0 else vb['ce'] / vb['kout']
    b57 = '' if b55 == '' or b56 == '' else b55 - b56
    for i, wv in enumerate((0.2, b55, b56, b57)):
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
    base = dict(kwh=MN('kout'), price=div(MN('order'), MN('kout')), loss=div(MN('kbuy') - MN('kout'), MN('kbuy')),
                bprice=div(MN('bill'), MN('kbuy')), fixed=zexp)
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
    ref = [BE['cash'], BE['adv'], BE['ap'], BE['pre'], BE['loan_s'] + BE['loan_h'] + BE['loan_l'], BE['int']]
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
    auto_k = ['ce', 'cb', 'd11', 'd12', 'd13', 'd21', 'd22', 'd23', 'd31', 'd32', 'd33', 'gain', 'intx']
    for i, k in enumerate(auto_k):
        rr = 5 + i
        C.eq(f'费用 {k}', FYM, f'C{rr}', MN(k))
        C.eq(f'费用 {k} 本年', FYM, f'D{rr}', YS(k))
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
    # ---------------------------------------------------------------- 科目余额表
    C.eq('余额表 A3', KMB, 'A3', M.KB_a3)
    for col_, wv in M.KB_tot.items():
        C.eq('余额表 合计', KMB, f'{col_}6', wv)
    k0 = ROWS['kmb_r0']
    for k_, r in enumerate(M.KB_rows):
        rr = k0 + k_
        row = {'A': r['code'], 'B': r['name'], 'C': max(0, r['tb']), 'D': max(0, -r['tb']), 'E': r['xdm'], 'F': r['xcm'], 'G': r['xdy'],
               'H': r['xcy'], 'I': max(0, r['te']), 'J': max(0, -r['te'])}
        for col_, wv in row.items():
            C.eq(f'余额表 {r["code"] or r["name"]}', KMB, f'{col_}{rr}', wv)
    C.eq('余额表 空行', KMB, f'B{k0 + len(M.KB_rows)}', '')
    # ---------------------------------------------------------------- 明细账
    mx = M.mx
    t = mx['t']
    if t == '':
        a4 = '先在 B3 选科目'
    elif mx['km'] < 0:
        a4 = 'B3 的科目不在【会计科目】表'
    elif mx['aux'] < 0:
        a4 = '这个科目没有辅助核算，D3 要空着' if mx['ax'] == 0 else 'D3 的辅助项对不上（从下拉选）'
    elif mx['s'] > mx['e']:
        a4 = '起始日期晚于截止日期'
    else:
        kr = M.KD[mx['km'] - 1]
        a4 = (f'{kr["code"]} {kr["name"]}' + ('' if mx['d3'] == '' else '—' + mx['d3']) + f'　{from_serial(mx["s"]):%Y-%m-%d} 至 '
              f'{from_serial(mx["e"]):%Y-%m-%d}　共 {mx["n"]} 行' + (f'（只列前 {N_MXL} 行，缩短日期范围看后面的）' if mx['n'] > N_MXL else ''))
    C.eq('明细 A4', MXZ, 'A4', a4)
    okm = mx['ok'] == 1
    C.eq('明细 期初日期', MXZ, 'A6', mx['s'] if okm else '')
    sd_ = from_serial(mx['s'])
    C.eq('明细 期初', MXZ, 'C6', ('上年结转' if sd_.month == 1 and sd_.day == 1 else '期初余额') if okm else '')
    C.eq('明细 期初方向', MXZ, 'G6', dirn(mx['op']) if okm else '')
    C.eq('明细 期初余额', MXZ, 'H6', abs(mx['op']) if okm else '')
    m0 = ROWS['mxz_r0']
    for k_, x in enumerate(M.mx_rows):
        rr = m0 + k_
        row = {'A': x['dt'], 'B': x['vno'], 'C': x['memo'], 'D': M.kname(x['kk']), 'E': x['amt'] if x['amt'] > 0 else '',
               'F': -x['amt'] if x['amt'] < 0 else '', 'G': dirn(x['bal']), 'H': abs(x['bal'])}
        for col_, wv in row.items():
            C.eq(f'明细 {k_ + 1}', MXZ, f'{col_}{rr}', wv)
    if okm:
        rr = m0 + len(M.mx_rows)
        endb = mx['op'] + mx['dr'] - mx['cr']
        for col_, wv in (('C', '本期合计'), ('E', mx['dr']), ('F', mx['cr'])):
            C.eq('明细 本期合计', MXZ, f'{col_}{rr}', wv)
        for col_, wv in (('C', '期末余额'), ('G', dirn(endb)), ('H', abs(endb))):
            C.eq('明细 期末余额', MXZ, f'{col_}{rr + 1}', wv)
        C.eq('明细 空行', MXZ, f'C{rr + 2}', '')
    else:
        C.eq('明细 空', MXZ, f'C{m0}', '')
    # ---------------------------------------------------------------- 凭证列表
    VL = M.voucher_lines()
    nvz = M.pm('nzh')
    nl = len(VL)
    caps = ''
    for t_, s_, n in LC.HDR:
        if t_ <= 7 and M.vc[s_] > n:
            caps += f'；{ {1: "记账凭证", 2: "售电", 3: "购电", 4: "资产入账", 5: "资产处置", 6: "跨月费用", 7: "手工凭证"}[t_] }超过 {n} 张，只列前 {n} 张'
    if M.vm == 0:
        a3 = '首页选的月份不在这套账的期间里'
    else:
        a3 = (f'{M.y}年{M.mo}月：记账凭证 {M.vc["zj"]} 张，转账凭证 {nvz} 张，分录 {nl} 行' + (f'（只列前 {N_PZL} 行）' if nl > N_PZL else '')
              + caps)
    C.eq('凭证列表 A3', PZL, 'A3', a3)
    lst = VL[:N_PZL]
    C.eq('凭证列表 借方合计', PZL, 'F3', sum(x['vv'] for x in lst if x['vv'] > 0))
    C.eq('凭证列表 贷方合计', PZL, 'G3', sum(-x['vv'] for x in lst if x['vv'] < 0))
    p0 = ROWS['pzl_r0']
    for i, x in enumerate(lst):
        rr = p0 + i
        h = M.H[x['h']]
        row = {'A': h['vno'] if x['l'] == 1 else '', 'B': h['dt'] if x['l'] == 1 else '', 'C': x['memo'], 'D': M.kcode(x['kk']),
               'E': M.kname(x['kk']), 'F': x['vv'] if x['vv'] > 0 else '', 'G': -x['vv'] if x['vv'] < 0 else ''}
        for col_, wv in row.items():
            C.eq(f'凭证列表 {i + 1}', PZL, f'{col_}{rr}', wv)
    if len(lst) < N_PZL:
        C.eq('凭证列表 空行', PZL, f'C{p0 + len(lst)}', '')
    # ---------------------------------------------------------------- 记账凭证
    pick = M.pz_pick()
    th2 = tr(M.sel.get('h2'))
    if pick is None:
        C.eq('凭证 抬头', PZ, 'A1', '记 账 凭 证')
    else:
        h = M.H[pick]
        C.eq('凭证 抬头', PZ, 'A1', '记 账 凭 证' if h['zi'] == 1 else '转 账 凭 证')
        C.eq('凭证 日期', PZ, 'C2', '日期：' + (lambda d: f'{d.year}年{d.month}月{d.day}日')(from_serial(h['dt'])))
        C.eq('凭证 凭证号', PZ, 'E2', '凭证号：' + h['vno'])
    if M.vm == 0:
        g3 = '首页选的月份不在这套账的期间里'
    elif pick is None:
        g3 = '这个月没有凭证' if th2 == '' else '这个月没有这个凭证号：' + th2
    else:
        g3 = f'{M.y}年{M.mo}月共 {M.vc["zj"] + nvz} 张凭证（记 {M.vc["zj"]} 张、转 {nvz} 张），这是第 {M.H[pick]["cum"]} 张'
    C.eq('凭证 G3', PZ, 'G3', g3)
    z0 = ROWS['pz_r0']
    lines = M.H[pick]['lines'] if pick is not None else []
    nshow = min(len(lines), N_PZV)
    dsum = sum(v for _k, v, _m in lines[:nshow] if v > 0)
    csum = -sum(v for _k, v, _m in lines[:nshow] if v < 0)
    for l in range(1, N_PZV + 3):
        rr = z0 + l - 1
        if pick is not None and l <= nshow:
            kk, vv, memo = lines[l - 1]
            row = {'A': memo, 'B': M.kcode(kk), 'C': M.kname(kk), 'D': vv if vv > 0 else '', 'E': -vv if vv < 0 else ''}
        elif pick is not None and l == nshow + 1:
            row = {'A': '合　计', 'B': '', 'C': '人民币（大写）：' + cn_upper(dsum), 'D': dsum, 'E': csum}
        elif pick is not None and l == nshow + 2:
            row = {'A': '会计主管：', 'B': '记账：', 'C': '审核：　　　　　　出纳：', 'D': '制单：', 'E': ''}
        else:
            row = {'A': '', 'B': '', 'C': '', 'D': '', 'E': ''}
        for col_, wv in row.items():
            C.eq(f'凭证 {l}', PZ, f'{col_}{rr}', wv)
    # ---------------------------------------------------------------- 贷款明细
    dks = [dk for dk in M.DK if dk['act']]
    f0 = ROWS['dkm_first']
    tot = {}
    for k_, dk in enumerate(dks):
        rr = f0 + k_
        x = M.ln[dk['i'] - 1]
        km = M.KD[dk['km'] - 1] if dk['km'] > 0 else None
        row = {'A': dk['no'], 'B': W[dk['p'] - 1]['name'] if dk['p'] > 0 else '', 'C': tr(x['type']),
               'D': f'{km["code"]} {km["name"]}' if km else '', 'E': dk['rate'], 'F': '按月计提' if dk['how'] == 1 else '付息时记费用',
               'G': dk['bs'], 'H': dk['gy'], 'I': dk['ry'], 'J': dk['be'], 'K': dk['ay'], 'L': dk['py'], 'M': dk['ie'],
               'N': x['d2u'] if x['d2u'] else '', 'O': x['state']}
        for col_, wv in row.items():
            C.eq(f'贷款 {dk["no"]}', DKM, f'{col_}{rr}', wv, tol=0.00001 if col_ == 'E' else 0.005)
            if col_ in 'GHIJKLM':
                tot[col_] = tot.get(col_, 0) + wv
    C.eq('贷款 空行', DKM, f'A{f0 + len(dks)}', '')
    for col_ in 'GHIJKLM':
        C.eq('贷款 合计', DKM, f'{col_}{f0 - 1}', tot.get(col_, 0))
    lb3 = tr(M.sel.get('lb3'))
    if lb3 == '':
        pick = next((dk['i'] for dk in M.DK if dk['kk'] == 1), 0)
    else:
        pick = next((dk['i'] for dk in M.DK if dk['no'] == lb3), 0)
    if pick == 0:
        msg = '没有这个贷款编号（B3 从下拉选）'
    else:
        dk = M.DK[pick - 1]
        rate_txt = '不计息' if not dk['rate'] else f'年利率 {dk["rate"] * 100:.2f}%'
        msg = (f'{dk["no"]}　{W[dk["p"] - 1]["name"] if dk["p"] > 0 else ""}　{rate_txt}　'
               + ('按月计提利息' if dk['how'] == 1 else '付息时记费用'))
    C.eq('贷款 选', DKM, f'A{ROWS["dkm_msg"]}', msg)
    g0 = ROWS['dkm_m0']
    sb = sc = se = sf = 0
    run_e = run_f = 0
    for i in range(1, 13):
        rr = g0 + i - 1
        m = M.ym(i)
        ok = pick > 0 and 1 <= m <= N_MON
        if ok:
            dk = M.DK[pick - 1]
            b_ = sum(r['net'] for r in M.zj if r['lk2'] == pick * 1000 + m and r['net'] > 0)
            c_ = -sum(r['net'] for r in M.zj if r['lk2'] == pick * 1000 + m and r['net'] < 0)
            e_ = dk['a'][m]
            f_ = -sum(r['net'] for r in M.zj if r['lk3'] == pick * 1000 + m)
            run_e += e_
            run_f += f_
            g_ = rnd(dk['is_'] + run_e - (run_f if dk['how'] == 1 else 0))
            row = {'B': b_, 'C': c_, 'D': dk['b'][m], 'E': e_, 'F': f_, 'G': g_}
            sb, sc, se, sf = sb + b_, sc + c_, se + e_, sf + f_
        else:
            row = {'B': '', 'C': '', 'D': '', 'E': '', 'F': '', 'G': ''}
        for col_, wv in row.items():
            C.eq(f'贷款月 {i}', DKM, f'{col_}{rr}', wv)
    for col_, wv in (('B', sb), ('C', sc), ('E', se), ('F', sf)):
        C.eq('贷款月 合计', DKM, f'{col_}{g0 + 12}', wv)
    return C.out
