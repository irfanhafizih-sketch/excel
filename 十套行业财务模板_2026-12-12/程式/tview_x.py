"""Checks of the optional pieces (出成率、客户毛利、损耗分析、报价表、下浮率) against the independent model: the model columns are worked out
here from tmodel / tmodel_r rows (from the rules), then every cell of the mirrors' extra columns and of the three reports is compared."""
from openpyxl.utils import get_column_letter as CL
from layout import *
import rbase as RB
from tmodel import T, N, num, serial
from tview import ncell, listing

R_MODS = CFG.get('report_modules', [])


def _div(a, b):
    return '' if abs(b) < 0.000001 else a / b


# ===================================================================== entry book
def entry_x(C, M):
    if YIELD:
        t = SP_T
        for i, it in enumerate(M.item):
            if i >= len(M.b['items']) + 2:
                break
            x = t.r0 + i
            for k in ('kgv', 'ytc', 'stdv'):
                C.eq(SP, f'{t.c[k]}{x}', it[k], f'sp{i + 1} {k}')
            C.eq(SP, f'{t.c["kgu"]}{x}', it['kgu'], f'sp{i + 1} kgu')
            C.eq(SP, f'{t.c["ytype"]}{x}', it['ytype'], f'sp{i + 1} ytype')
    if DISC:
        t = DW_T
        for i, u in enumerate(M.unit):
            if i >= len(M.b['units']) + 2:
                break
            C.eq(DW, f'{t.c["discu"]}{t.r0 + i}', u['discu'], f'dw{i + 1} discu')
    if QUOTE:
        t = BJ_T
        rows = M.rows['bj']
        for i, r in enumerate(rows):
            x = t.r0 + i
            g = lambda k: f'{t.c[k]}{x}'
            C.eq(BJ, g('tip'), r['tip'], f'bj{i + 1} tip')
            C.eq(BJ, g('du'), serial(r['du']) if r['du'] else 0, f'bj{i + 1} du')
            for k in ('ii', 'key', 'pu', 'ok', 'err', 'iname', 'iunit'):
                C.eq(BJ, g(k), r[k], f'bj{i + 1} {k}')
        for i in range(len(rows), min(len(rows) + 3, t.n)):
            C.eq(BJ, f'{t.c["tip"]}{t.r0 + i}', '', f'bj{i + 1} empty tip')
            C.eq(BJ, f'{t.c["err"]}{t.r0 + i}', 0, f'bj{i + 1} empty err')


# ===================================================================== model of the mirror extras
def catix(M, ii):
    """spm catix: the item's 类别 in the 商品类别 list (0 when not valid or not there)"""
    if ii <= 0:
        return 0
    it = M.item[ii - 1]
    if it['ok'] != 1:
        return 0
    c = it['cat']
    s = '' if c is None else (str(int(c)) if isinstance(c, float) and c.is_integer() else str(c))
    if s == '':
        return 0
    for k, n_ in enumerate(M.icat, 1):
        if n_ is not None and str(n_).lower() == s.lower():
            return k
    return 0


def model_x(Rm):
    M = Rm.m
    R = M.rows
    if YIELD:
        sc = R['sc']
        bt_prev = None
        for i, r in enumerate(sc, 1):
            it = M.item[r['ii'] - 1] if r['ok'] else None
            r['kg'] = r['qu'] * it['kgv'] * (-1 if r['tc'] == 3 else 1) if r['ok'] else 0
            if not r['ok']:
                r['yk'] = 0
            elif r['tc'] == 2:
                r['yk'] = 3 if it['ytc'] == 3 else 0
            else:
                r['yk'] = it['ytc'] if it['ytc'] in (1, 2) else 0
            r['okg'] = r['kg'] if (r['ok'] and r['tc'] == 2) else 0
            r['sd'] = (r['kg'] / it['stdv'] if it['stdv'] > 0 else 0) if r['yk'] == 3 else 0
            r['ks'] = r['kg'] if r['sd'] != 0 else 0
            r['mvm'] = r['mv'] if r['yk'] == 1 else 0
            r['bt'] = T(r['batch'])
        for i, r in enumerate(sc, 1):
            bt = r['bt']
            if bt == '':
                r['bk'] = 0
            elif i == 1:
                r['bk'] = 1
            elif bt.lower() == sc[i - 2]['bt'].lower():
                r['bk'] = sc[i - 2]['bk']
            else:
                r['bk'] = next((j for j, q in enumerate(sc[:i - 1], 1) if q['bt'].lower() == bt.lower()), i)
            r['bf'] = 1 if (r['bk'] > 0 and r['bk'] == i) else 0
            r['bo'] = r['bk'] if (r['ok'] and r['tc'] == 2 and r['bk'] > 0) else 0
        for i, r in enumerate(sc, 1):
            if r['bf']:
                ms = [q['mi'] for q in sc if q['bk'] == r['bk'] and q['ok'] == 1]
                r['bm'] = min(ms) if ms else 0
            else:
                r['bm'] = 0
            if r['bf'] and r['bm'] == Rm.cur:
                main = sum(q['kg'] for q in sc if q['bk'] == r['bk'] and q['yk'] == 1)
                out = sum(q['kg'] for q in sc if q['bk'] == r['bk'] and q['yk'] == 3)
                r['bs'] = 1 if (main != 0 or out != 0) else 0
            else:
                r['bs'] = 0
        c = 0
        for r in sc:
            c += r['bs']
            r['bc'] = c
    if CFG.get('loss'):
        lt_of = {KT_TYPES.index('报损') + 1: 1, KT_TYPES.index('盘亏') + 1: 2, KT_TYPES.index('盘盈') + 1: 3}
        for r in R['kt']:
            r['lt'] = lt_of.get(r['tc'], 0) if r['ok'] else 0
            r['lv'] = -r['kval'] if r['lt'] > 0 else 0
            r['lq'] = 0 if r['lt'] == 0 else (-r['qu'] if r['lt'] == 3 else r['qu'])
            r['lcat'] = catix(M, r['ii']) if r['lt'] > 0 else 0
        for r in R['cg']:
            r['pa'] = r['amtu'] if r['ok'] else 0
            r['pqx'] = r['qu'] if (r['ok'] and not r.get('pi', 0) > 0) else 0
            r['ikmx'] = (r['ii'] * 100 + r['mi']) if (r['ok'] and r['ii'] > 0 and not r.get('pi', 0) > 0) else 0
            r['gcat'] = catix(M, r['ii']) if r['ikmx'] > 0 else 0
        if HAS_PROD:
            for r in R['sc']:
                r['pcat'] = catix(M, r['ii']) if r['pkm'] > 0 else 0


def hidden_x(C, Rm):
    R = Rm.m.rows
    if YIELD:
        for i, r in enumerate(R['sc'], 1):
            for k in ('kg', 'yk', 'okg', 'sd', 'ks', 'mvm', 'bt', 'bk', 'bf', 'bo', 'bm', 'bs', 'bc'):
                C.eq(*ncell(f'scm_{k}', i), r[k], f'scm {i} {k}')
    if CFG.get('loss'):
        for i, r in enumerate(R['kt'], 1):
            for k in ('lt', 'lv', 'lq', 'lcat'):
                C.eq(*ncell(f'ktm_{k}', i), r[k], f'ktm {i} {k}')
        for i, r in enumerate(R['cg'], 1):
            C.eq(*ncell('cgm_gcat', i), r['gcat'], f'cgm {i} gcat')
        if HAS_PROD:
            for i, r in enumerate(R['sc'], 1):
                C.eq(*ncell('scm_pcat', i), r['pcat'], f'scm {i} pcat')


# ===================================================================== reports
def _months(Rm):
    """(i, month number) of 1..12 of the selected year"""
    return [(i, Rm.ym(i)) for i in range(1, 13)]


def yld(C, Rm):
    sh = '出成率'
    rows = RB.ROWS['yld']
    M = Rm.m
    sc = M.rows['sc']
    inb = lambda m: 1 <= m <= N_MON
    yr = lambda r: Rm.ys <= r['mi'] <= Rm.E
    S = lambda key, cond, sel: sum(r[key] for r in sc if cond(r) and sel(r))
    by_m = lambda m: (lambda r: r['mi'] == m)
    cols = [('B', None)] + [(CL(2 + i), m) for i, m in _months(Rm)]
    vals = {}
    for c_, m in cols:
        sel = yr if m is None else by_m(m)
        ok_m = True if m is None else inb(m)
        v = {}
        v['main'] = S('kg', lambda r: r['yk'] == 1, sel) if ok_m else 0
        v['out'] = S('kg', lambda r: r['yk'] == 3, sel) if ok_m else 0
        v['rate'] = _div(v['out'], v['main'])
        v['std'] = _div(S('ks', lambda r: True, sel), S('sd', lambda r: True, sel)) if ok_m else 0
        v['diff'] = v['rate'] - v['std'] if (num(v['rate']) and num(v['std'])) else ''
        v['oil'] = S('kg', lambda r: r['yk'] == 2, sel) if ok_m else 0
        v['oilt'] = '' if v['out'] == 0 else v['oil'] / v['out'] * 1000
        v['mcost'] = S('mvm', lambda r: True, sel) if ok_m else 0
        v['mck'] = _div(v['mcost'], v['out'])
        v['allkg'] = S('okg', lambda r: True, sel) if ok_m else 0
        if m is None:
            v['pool'] = sum(Rm.scd[k]['pool'] for k in range(1, N_MON + 1) if Rm.ys <= k <= Rm.E)
        else:
            v['pool'] = Rm.scd[m]['pool'] if inb(m) else 0
        v['pck'] = _div(v['pool'], v['allkg'])
        vals[c_] = (m, v)
    for key in ('main', 'out', 'rate', 'std', 'diff', 'oil', 'oilt', 'mcost', 'mck', 'allkg', 'pool', 'pck'):
        x = rows[key]
        for i, (c_, (m, v)) in enumerate(vals.items()):
            exp = v[key]
            if c_ != 'B' and Rm.month < i:
                exp = ''
            C.eq(sh, f'{c_}{x}', exp, f'yld {key} {c_}', tol=1e-6 if key in ('rate', 'std', 'diff') else 0.006)
    # ② batches
    bats = [r for r in sc if r['bs'] == 1]
    agg = lambda bk, key, cond=lambda r: True: sum(r[key] for r in sc if r['bk'] == bk and cond(r))

    def bv(r):
        bk = r['bk']
        dates = [q['du'] for q in sc if q['bk'] == bk and q['ok'] == 1]
        first_out = next((q for q in sc if q['bo'] == bk), None)
        d_ = agg(bk, 'kg', lambda q: q['yk'] == 1)
        e_ = agg(bk, 'kg', lambda q: q['yk'] == 3)
        f_ = _div(e_, d_)
        g_ = _div(agg(bk, 'ks'), agg(bk, 'sd'))
        i_ = agg(bk, 'kg', lambda q: q['yk'] == 2)
        return dict(A=r['bt'], B=serial(min(dates)) if dates else 0, C=M.item[first_out['ii'] - 1]['name'] if first_out else '', D=d_, E=e_,
                    F=f_, G=g_, H=(f_ - g_) if (num(f_) and num(g_)) else '', I=i_, J='' if e_ == 0 else i_ / e_ * 1000)
    bvs = [bv(r) for r in bats]
    from r_yield import NB
    listing(C, sh, rows['bat0'], bvs, [(c_, (lambda cc: lambda d: d[cc])(c_), c_ in 'DEI') for c_ in 'ABCDEFGHIJ'], NB, 'yld bat',
            total_row=rows['bat_tot'])
    t = rows['bat_tot']
    tot = {c_: sum(d[c_] for d in bvs[:NB]) for c_ in 'DEI'}
    C.eq(sh, f'F{t}', _div(tot['E'], tot['D']), 'yld bat tot F', tol=1e-6)
    C.eq(sh, f'J{t}', '' if tot['E'] == 0 else tot['I'] / tot['E'] * 1000, 'yld bat tot J')
    # ③ products
    cur = Rm.cur
    at = lambda i, key: sum(r[key] for r in sc if r['ii'] == i and r['mi'] == cur)
    outs = [i for i in range(1, SP_T.n + 1) if at(i, 'pq') > 0]
    it = lambda i: M.item[i - 1]
    cols = [('A', lambda i: it(i)['name'], False), ('B', lambda i: it(i)['unit'], False),
            ('C', lambda i: it(i)['kgv'] if it(i)['kgv'] > 0 else '', False), ('D', lambda i: at(i, 'pq'), False),
            ('E', lambda i: at(i, 'okg'), True), ('F', lambda i: '算' if it(i)['ytc'] == 3 else '不算', False),
            ('G', lambda i: it(i)['stdv'] if it(i)['stdv'] > 0 else '', False), ('H', lambda i: at(i, 'pv'), True),
            ('I', lambda i: _div(at(i, 'pv'), at(i, 'okg')), False), ('J', lambda i: _div(at(i, 'pv'), at(i, 'pq')), False)]
    listing(C, sh, rows['out0'], outs, cols, SP_T.n, 'yld out', total_row=rows['out_tot'])
    t = rows['out_tot']
    C.eq(sh, f'I{t}', _div(sum(at(i, 'pv') for i in outs), sum(at(i, 'okg') for i in outs)), 'yld out tot I')


def cust(C, Rm):
    sh = '客户毛利'
    rows = RB.ROWS['cust']
    M = Rm.m
    kw = CFG['cust']['kw']
    xs = M.rows['xs']
    cur, ys, E = Rm.cur, Rm.ys, Rm.E
    sa = lambda r: r['amtu'] if r['ok'] else 0
    dM = sum(d['accM'] for d in Rm.lbd if d['type'] == T_FY and kw in d['name'])
    dY = sum(d['accY'] for d in Rm.lbd if d['type'] == T_FY and kw in d['name'])
    tM = sum(sa(r) for r in xs if r['mi'] == cur)
    tY = sum(sa(r) for r in xs if ys <= r['mi'] <= E)
    x = rows['top']
    C.eq(sh, f'B{x}', dM, 'cust dM')
    C.eq(sh, f'D{x}', '' if tM == 0 else dM / tM, 'cust dM%', tol=1e-6)
    C.eq(sh, f'G{x}', dY, 'cust dY')
    C.eq(sh, f'I{x}', '' if tY == 0 else dY / tY, 'cust dY%', tol=1e-6)
    lst = []
    for j, w in enumerate(Rm.wld, 1):
        isc = 1 if (w['act'] == 1 and w['tc'] in (1, 3)) else 0
        sM = sum(sa(r) for r in xs if r['ui'] == j and r['mi'] == cur) if isc else 0
        cM = sum(r['cost'] for r in xs if r['ui'] == j and r['mi'] == cur) if isc else 0
        sY = sum(sa(r) for r in xs if r['ui'] == j and ys <= r['mi'] <= E) if isc else 0
        cY = sum(r['cost'] for r in xs if r['ui'] == j and ys <= r['mi'] <= E) if isc else 0
        if isc and (sM != 0 or sY != 0 or abs(w['hE']) > 0.005):
            u = M.unit[j - 1]
            d = dict(A=w['name'], B=(T(M.ch[u['chi'] - 1]) if u['chi'] > 0 else ''), C=sM, D=cM, E=sM - cM, F=_div(sM - cM, sM),
                     G=0 if tM == 0 else dM * sM / tM, I=sY, J=cY, K=sY - cY, L=_div(sY - cY, sY), M=0 if tY == 0 else dY * sY / tY,
                     O=w['yrec'], P=w['hE'], Q=w['over'], j=j)
            d['H'] = d['E'] - d['G']
            d['N'] = d['K'] - d['M']
            lst.append(d)
    sums = 'CDEGHIJKMNOPQ'
    listing(C, sh, rows['l0'], lst, [(c_, (lambda cc: lambda d: d[cc])(c_), c_ in sums) for c_ in 'ABCDEFGHIJKLMNOPQ'], DW_T.n, 'cust',
            total_row=rows['tot1'])
    t = rows['tot1']
    tot = {c_: sum(d[c_] for d in lst) for c_ in sums}
    C.eq(sh, f'F{t}', _div(tot['E'], tot['C']), 'cust tot F', tol=1e-6)
    C.eq(sh, f'L{t}', _div(tot['K'], tot['I']), 'cust tot L', tol=1e-6)
    # ② months
    mcols = [('A', lambda d: d['A'], False)]
    for k in range(1, 13):
        m = Rm.ym(k)
        mcols.append((CL(1 + k), (lambda kk, mm: lambda d: '' if Rm.month < kk else (
            sum(sa(r) for r in xs if r['ui'] == d['j'] and r['mi'] == mm) if 1 <= mm <= N_MON else 0))(k, m), True))
    mcols.append(('N', lambda d: sum(v for v in (fn(d) for c_, fn, s_ in mcols[1:13]) if v != ''), True))
    listing(C, sh, rows['m0'], lst, mcols, DW_T.n, 'cust m', total_row=rows['tot2'])


def loss(C, Rm):
    sh = '损耗分析'
    rows = RB.ROWS['loss']
    M = Rm.m
    R = M.rows
    kt, cg = R['kt'], R['cg']
    sc = R['sc'] if HAS_PROD else []
    inb = lambda m: 1 <= m <= N_MON
    yr = lambda mi: Rm.ys <= mi <= Rm.E
    vals = []
    for c_, m in [('B', None)] + [(CL(2 + i), mm) for i, mm in _months(Rm)]:
        sel = (lambda mi: yr(mi)) if m is None else (lambda mi, mm=m: mi == mm)
        okm = True if m is None else inb(m)
        v = {}
        v['buy'] = sum(r['pa'] for r in cg if r['ikmx'] > 0 and sel(r['mi'])) if okm else 0
        if HAS_PROD:
            v['prod'] = sum(r['pv'] for r in sc if r['pkm'] > 0 and sel(r['mi'])) if okm else 0
        v['inq'] = v['buy'] + v.get('prod', 0)
        for key, t in (('bs', 1), ('pk', 2), ('py', 3)):
            v[key] = sum(r['lv'] for r in kt if r['lt'] == t and sel(r['mi'])) if okm else 0
        v['loss'] = v['bs'] + v['pk'] + v['py']
        v['rate'] = _div(v['loss'], v['inq'])
        v['cogs'] = Rm.ydy('cogs') if m is None else Rm.ydm('cogs', m)
        v['rc'] = _div(v['loss'], v['cogs'])
        vals.append((c_, v))
    for key in ('buy',) + (('prod',) if HAS_PROD else ()) + ('inq', 'bs', 'pk', 'py', 'loss', 'rate', 'cogs', 'rc'):
        x = rows[key]
        for i, (c_, v) in enumerate(vals):
            exp = v[key] if (c_ == 'B' or Rm.month >= i) else ''
            C.eq(sh, f'{c_}{x}', exp, f'loss {key} {c_}', tol=1e-6 if key in ('rate', 'rc') else 0.006)
    # ② categories: the filled-in ones in order, then 没分类的商品 (商品类别 0)
    cur = Rm.cur
    cats = [(k, str(M.icat[k - 1])) for k in range(1, N_LST + 1) if M.icat[k - 1] not in (None, '')] + [(0, '没分类的商品')]

    def cat_vals(kk):
        ins = lambda sel: (sum(r['pa'] for r in cg if r['ikmx'] > 0 and r['gcat'] == kk and sel(r['mi']))
                           + sum(r['pv'] for r in sc if r['pkm'] > 0 and r['pcat'] == kk and sel(r['mi'])))
        lv = lambda t, sel: sum(r['lv'] for r in kt if (r['lt'] == t if t else r['lt'] > 0) and r['lcat'] == kk and sel(r['mi']))
        b_ = ins(lambda mi: mi == cur)
        c3 = [lv(t, lambda mi: mi == cur) for t in (1, 2, 3)]
        f_ = sum(c3)
        h_ = ins(yr)
        i_ = lv(0, yr)
        return dict(zip('BCDEFGHIJ', [b_] + c3 + [f_, _div(f_, b_), h_, i_, _div(i_, h_)]))
    cv = [dict(cat_vals(kk), A=name) for kk, name in cats]
    listing(C, sh, rows['cat0'], cv, [(c_, (lambda d, c_=c_: d[c_]), c_ in 'BCDEFHI') for c_ in 'ABCDEFGHIJ'],
            N_LST + 1, 'loss cat', total_row=rows['cat_tot'])
    t = rows['cat_tot']
    sb, sf, sh_, si = (sum(d[c_] for d in cv) for c_ in 'BFHI')
    C.eq(sh, f'G{t}', _div(sf, sb), 'loss cat total G', tol=1e-6)
    C.eq(sh, f'J{t}', _div(si, sh_), 'loss cat total J', tol=1e-6)
    # ③ items with a loss this month
    it = lambda i: M.item[i - 1]
    items = [i for i in range(1, SP_T.n + 1) if any(r['ii'] == i and r['lt'] > 0 and r['mi'] == cur for r in kt)]
    lq = lambda i: sum(r['lq'] for r in kt if r['ii'] == i and r['mi'] == cur)
    lvv = lambda i: sum(r['lv'] for r in kt if r['ii'] == i and r['mi'] == cur)
    inq = lambda i: (sum(r['pqx'] for r in cg if r['ii'] == i and r['mi'] == cur) + sum(r['pq'] for r in sc if r['ii'] == i and r['mi'] == cur))
    catname = lambda i: '' if it(i)['cat'] is None else str(it(i)['cat'])
    cols = [('A', lambda i: it(i)['name'], False), ('B', catname, False), ('C', lambda i: it(i)['unit'], False),
            ('D', lq, False), ('E', lvv, True), ('F', inq, False), ('G', lambda i: _div(lq(i), inq(i)), False)]
    listing(C, sh, rows['it0'], items, cols, SP_T.n, 'loss it', total_row=rows['it_tot'])


def run(C, Rm):
    model_x(Rm)
    hidden_x(C, Rm)
    if 'r_yield' in R_MODS:
        yld(C, Rm)
    if 'r_cust' in R_MODS:
        cust(C, Rm)
    if 'r_loss' in R_MODS:
        loss(C, Rm)
