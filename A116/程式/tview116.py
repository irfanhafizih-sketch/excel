"""Compare the recalculated merged book (entry + report sheets) with the independent model (tmodel116 / tmodel116b), cell by cell."""
import datetime as dt
from layout116 import *
from tmodel116 import ser, isnum, tx, N, rnd, is_red
import tmodel116b as MB

TOL = 0.005


def norm(x):
    if isinstance(x, dt.datetime):
        if x.hour or x.minute or x.second:
            return (x - dt.datetime(1899, 12, 30)).total_seconds() / 86400
        return ser(x.date())
    if isinstance(x, dt.date):
        return ser(x)
    if isinstance(x, dt.time):
        return (x.hour * 3600 + x.minute * 60 + x.second) / 86400
    if x is None:
        return ''
    return x


class Cmp:
    def __init__(self, wb):
        self.wb = wb
        self.res = []

    def val(self, sheet, ref):
        return norm(self.wb[sheet][ref].value)

    @staticmethod
    def eq(a, b):
        a, b = norm(a), norm(b)
        if a == '' and b == '':
            return True
        if isnum(a) and isnum(b):
            return abs(a - b) <= TOL * max(1, abs(b) * 1e-9)
        if isinstance(a, bool) or isinstance(b, bool):
            return a == b
        return str(a) == str(b)

    def check(self, sheet, ref, want, what=''):
        got = self.val(sheet, ref)
        self.res.append((f'{sheet}!{ref}({what})', got, norm(want), self.eq(got, want)))


# ===================================================================== entry book
def _rows(C, sh, cmap, rows, keys, blank_after=2, blank_keys=('tip',)):
    for r in rows:
        rr = R0 + r.j - 1
        for k in keys:
            v = r.get(k, '')
            C.check(sh, f'{cmap[k]}{rr}', '' if v is None else v, k)
    for i in range(blank_after):                     # the empty rows below the data: nothing shown, nothing counted
        rr = R0 + len(rows) + i
        for k in blank_keys:
            C.check(sh, f'{cmap[k]}{rr}', 0 if k in ZERO_KEYS else '', f'{k} (empty row)')


ZERO_KEYS = ('ok', 'hk', 'use', 'data')


def entry(C, E):
    C.check(JC, f'A{max(SET.values()) + 1}', E.set_tip, 'set tip')
    hc = [E.open, E.seg1, E.seg2, E.cardrec_c, E.card_months, E.bnpl_day, E.days, E.alloc_c, E.ratio, E.ssco, E.ssme, E.hfco, E.hfme,
          E.taxfree, E.lpre, E.kpre, E.last, E.last_m]
    for i, v in enumerate(hc):
        C.check(JC, f'{HC}{5 + i}', v, HC_ITEMS[i])
    for i, v in enumerate((E.seg1, E.seg2, PUB)):
        C.check(JC, f'{SEGL}{5 + i}', v, 'seg list')
    for a in E.acc:
        rr = ACC0 + a.j - 1
        C.check(JC, f'{JCh["acctype"]}{rr}', a.acctype, 'acctype')
        C.check(JC, f'{JCh["accfirst"]}{rr}', a.accfirst, 'accfirst')
        C.check(JC, f'{ACCc["bal"]}{rr}', a.bal, 'acc bal')
        C.check(JC, f'{ACCc["tip"]}{rr}', a.tip, 'acc tip')
    for c in E.cat:
        rr = CAT0 + c.j - 1
        for k in ('cattype', 'catgs', 'catseg', 'catfirst', 'catlf'):
            C.check(JC, f'{JCh[k]}{rr}', c[k], k)
        C.check(JC, f'{CATc["tip"]}{rr}', c.tip, 'cat tip')
    for p in E.pt:
        rr = PT0 + p.j - 1
        C.check(JC, f'{JCh["ptfirst"]}{rr}', p.ptfirst, 'ptfirst')
        C.check(JC, f'{JCh["ptday"]}{rr}', p.ptday, 'ptday')
        C.check(JC, f'{PTc["tip"]}{rr}', p.tip, 'pt tip')
    _rows(C, DW, DWc, E.dw, ['h1', 'h2', 'cardbal', 'tip', 'ok', 'type_i', 'seg_i', 'first', 'days_u', 'inv_u', 'rate_u', 'ikey', 'q1', 'q2',
                             'c1', 'c2', 's1', 's2', 'p1', 'p2', 'f1', 'f2', 'gpool', 'kpool', 'dpool', 'kcap'])
    _rows(C, YG, YGc, E.yg, ['adv', 'reimb', 'owe', 'tip', 'ok', 'first', 'seg_i', 'q', 'rb', 'neg', 'epool', 'advt'])
    _rows(C, LP, LPc, E.lp, ['no', 'amt', 'inv', 'paid', 'unpaid', 'stat', 'tip', 'ok', 'du', 'dd', 'cu', 'nkey', 'first', 'mi', 'dmi', 'ck',
                             'cum', 'amtu', 'invu', 'hk', 'hv', 'ik', 'iv', 'ivk', 'ivc', 'sk', 'err'], blank_keys=('no', 'amt', 'tip', 'ok', 'hk'))
    _rows(C, SK, SKc, E.sk, ['no', 'facet', 'price', 'exp', 'inv', 'invamt', 'red', 'xexp', 'bal', 'rate', 'stat', 'paid', 'unpaid', 'tip', 'ok',
                             'du', 'cu', 'nkey', 'first', 'mi', 'expu', 'fu', 'pu', 'preu', 'ck', 'cum', 'rk', 'spec', 'cap', 'cumcap',
                             'alloc', 'invu', 'hk', 'hv', 'ik', 'ivk', 'ivc', 'sk', 'err'], blank_keys=('no', 'facet', 'tip', 'ok', 'hk'))
    _rows(C, DH, DHc, E.dhr, ['tip', 'ok', 'du', 'mi', 'cu', 'bi', 'ucu', 'amtu', 'err'], blank_keys=('tip', 'ok'))
    _rows(C, CG, CGc, E.cg, ['seg', 'bnpl', 'due', 'inv', 'invamt', 'rate', 'tp', 'owe', 'reimb', 'unre', 'rstat', 'tip', 'ok', 'du', 'mi',
                             'seg_i', 'su', 'ei', 'oi', 'om', 'rm', 'pt', 'amtu', 'tpu', 'invu', 'dueu', 'ek', 'cum', 'hk', 'hv', 'ek2', 'ev',
                             'gk', 'ak', 'sk', 'err'], blank_keys=('seg', 'inv', 'tip', 'ok', 'hk'))
    _rows(C, ZJ, ZJc, E.zjr, ['cat', 'seg', 'bal', 'tip', 'key', 'pkey', 'pbal', 'ok', 'du', 'mi', 'gi', 'acc_i', 'acc_t', 'cat_i', 'ct', 'gs',
                              'p_i', 'p_t', 'e_i', 'seg_i', 'noi', 'peer_i', 'eff', 'net', 'pk', 'pa', 'hk', 'hv', 'hr', 'ek', 'ev', 'ok2',
                              'ov', 'lv', 'wv', 'sv', 'cap', 'draw', 'dq', 'ck', 'sk', 'err'], blank_keys=('cat', 'seg', 'bal', 'tip', 'ok'))
    _rows(C, GZ, GZc, E.gzr, ['seg', 'base', 'allow', 'gross', 'ssme', 'hfme', 'tax', 'net', 'ssco', 'hfco', 'cost', 'tip', 'ok', 'mi', 'ei',
                              'seg_i', 'wk', 'costu', 'netu', 'wh', 'err'], blank_keys=('seg', 'gross', 'tip', 'ok'))
    _rows(C, TZ, TZc, E.tzr, ['seg', 'tip', 'ok', 'du', 'mi', 't_i', 'p_i', 'seg_i', 'noi', 'bi', 'amtu', 'hk', 'hv', 'hr', 'xb', 'xv', 'ak',
                              'sk', 'err'], blank_keys=('seg', 'tip', 'ok'))
    _rows(C, KU, KUc, E.kur, ['tip', 'ok', 'mi', 'seg_i', 'key', 'err'])
    _rows(C, QC, QCc, E.qcr, ['tip', 'ok', 'it', 'p_i', 'e_i', 'seg_i', 'amtu', 'hk', 'hv', 'hr', 'ek', 'ev', 'ok2', 'ov', 'err'])
    fpk = ['party', 'seg', 'date_u', 'amt', 'tax', 'total', 'rate', 'use', 'tip', 'is_hdr', 'no', 'other', 'status', 'goods', 'rtxt', 'fmt',
           'data', 'dkey', 'party_i', 'seg_i', 'noi', 'mi', 'ik', 'first', 'err']
    _rows(C, XX, FPc, E.xx, fpk, blank_keys=('tip', 'use', 'data'))
    _rows(C, JX, FPc, E.jx, fpk, blank_keys=('tip', 'use', 'data'))
    hints(C, E)


def hints(C, E):
    """every row of the test data with a hint shows that problem; the rows without one show no red"""
    sets = [(LP, LPc, E.lp), (SK, SKc, E.sk), (DH, DHc, E.dhr), (CG, CGc, E.cg), (ZJ, ZJc, E.zjr), (GZ, GZc, E.gzr), (TZ, TZc, E.tzr),
            (KU, KUc, E.kur), (QC, QCc, E.qcr), (DW, DWc, E.dw), (YG, YGc, E.yg), (XX, FPc, E.xx), (JX, FPc, E.jx)]
    for sh, cmap, rows in sets:
        for r in rows:
            rr = R0 + r.j - 1
            got = tx(C.wb[sh][f'{cmap["tip"]}{rr}'].value)
            h = r.get('hint')
            if h:
                ok = h in got
            else:
                ok = not is_red(got)
            C.res.append((f'{sh}!{cmap["tip"]}{rr}(hint {h or "无"})', got, h or '', ok))


# ===================================================================== report book
def report(C, R, view):
    import rbase116 as RB
    from rbase116 import ROWS
    import report116a as RA
    E = R.E
    # 利润表
    for k, label in RA.PL_LINES + RA.EXTRA:
        x = ROWS['lr'][k]
        for i, s in enumerate((1, 2, 3, 4)):
            for col0, fn in ((2, R.at_now), (6, R.year_sum)):
                col_ = RB.CL(col0 + i)
                if k in ('gm', 'nm'):
                    num_ = 'gp' if k == 'gm' else 'np'
                    want = MB.div(R.pl_cell(num_, s, fn), R.pl_cell('rev', s, fn))
                else:
                    want = R.pl_cell(k, s, fn)
                C.check(RB.LR, f'{col_}{x}', want, f'利润表 {k} s{s}')
    # 月度利润
    sel = {'': 0, E.seg1: 1, E.seg2: 2, '公共': 3}.get(tx(R.sel.get('yl')), 0)
    for k, label in RA.PL_LINES + RA.EXTRA:
        x = ROWS['yl'][k]
        vals = []
        for i in range(1, 13):
            if k in ('gm', 'nm'):
                continue
            s = 4 if sel == 0 else sel
            v = R.pl_cell(k, s, lambda nm_: R.at_m(nm_, i))
            vals.append(v)
            C.check(RB.YL, f'{RB.CL(1 + i)}{x}', v, f'月度 {k} {i}')
        if k not in ('gm', 'nm'):
            C.check(RB.YL, f'N{x}', sum(vals), f'月度 {k} 本年')
    # 资产负债表
    bs = R.balance_sheet()
    for k, label in RA.BS_LINES:
        if k.startswith('h_'):
            continue
        x = ROWS['bs'][k]
        for b, col0 in ((0, 2), (1, 6)):
            for i, s in enumerate((1, 2, 3, 4)):
                want = bs.get((k, b, s))
                C.check(RB.ZCB, f'{RB.CL(col0 + i)}{x}', '' if want is None else want, f'资产负债表 {k} {b} s{s}')
    bk(C, R, bs)
    lists(C, R)
    home(C, R, bs)


def bk(C, R, bs):
    import rbase116 as RB
    from rbase116 import ROWS
    E = R.E
    rows = ROWS['bk']
    for i, s in enumerate((1, 2, 3, 4)):
        for col0, fn, now in ((2, R.at_now, True), (6, R.year_sum, False)):
            col_ = RB.CL(col0 + i)
            lo, hi = (R.now, R.now) if now else (R.ystart, R.end)
            pl = lambda k: R.pl_cell(k, s, fn)
            vals = {'rev': pl('rev'), 'cogs': pl('cogs'), 'gp': pl('gp'), 'exp': sum(pl(k) for k in ('e1', 'e2', 'e3', 'e4', 'e5')),
                    'np': pl('np'), 'al': pl('al'), 'npa': pl('npa')}
            vals['gm'] = MB.div(vals['gp'], vals['rev'])
            n_ord = sum(1 for r in E.lp if r.rmo and lo <= r.rmo <= hi and r.rmo > 0)
            n_open = sum(1 for r in E.lp if r.ok == 1 and r.du <= R.m1 and r.dmi > R.end)
            v_open = sum(r.amtu for r in E.lp if r.ok == 1 and r.du <= R.m1 and r.dmi > R.end)
            k_sold = sum(r.fu for r in E.sk if (r.mi == R.now if now else lo <= r.mi <= hi))
            k_red = sum(r.amtu for r in E.dhr if (r.mi == R.now if now else lo <= r.mi <= hi))
            k_bal = R.card0 + R.cum_sum('kbal', R.end)
            vals['n_ord'] = n_ord if s in (1, 4) else 0
            vals['n_open'] = n_open if s in (1, 4) else 0
            vals['v_open'] = v_open if s in (1, 4) else 0
            vals['k_sold'] = k_sold if s in (2, 4) else 0
            vals['k_red'] = k_red if s in (2, 4) else 0
            vals['k_bal'] = k_bal if s in (2, 4) else 0
            flow = lambda eff, ss: -sum(r.net for r in E.zjr if r.eff == eff and r.seg_i == ss and (r.mi == R.now if now else lo <= r.mi <= hi))
            for key, eff, sign in (('rc', CT['收款'], -1), ('py', CT['付款'], 1), ('rb', CT['员工报销'], 1)):
                if s in (1, 2):
                    vals[key] = sign * flow(eff, s)
                elif s == 3:
                    vals[key] = 0
                else:
                    vals[key] = sum(sign * flow(eff, ss) for ss in (1, 2))
            for key, v in vals.items():
                C.check(RB.BK, f'{col_}{rows[key]}', v, f'版块 {key} s{s} {"本月" if now else "本年"}')
    for key, f in (('ar', lambda s: N(bs[('a2', 0, s)]) - N(bs[('l2', 0, s)])), ('ap', lambda s: N(bs[('l1', 0, s)]) - N(bs[('a3', 0, s)])),
                   ('eo', lambda s: N(bs[('l4', 0, s)])), ('pend', lambda s: N(bs[('a5', 0, s)]))):
        vs = [f(s) if s in (1, 2) else None for s in (1, 2, 3)]
        for i, v in enumerate(vs):
            C.check(RB.BK, f'{RB.CL(2 + i)}{rows[key]}', '' if v is None else v, f'版块 {key} s{i + 1}')
        C.check(RB.BK, f'E{rows[key]}', sum(N(v) for v in vs), f'版块 {key} 合计')
    for key, name in (('t_rev1', 'rev_1'), ('t_np1', 'np_1'), ('t_rev2', 'rev_2'), ('t_np2', 'np_2'), ('t_np3', 'np_3'), ('t_np', 't_np')):
        vals = [R.at_m(name, i) for i in range(1, 13)]
        for i, v in enumerate(vals):
            C.check(RB.BK, f'{RB.CL(2 + i)}{rows[key]}', v, f'版块趋势 {key} {i + 1}')
        C.check(RB.BK, f'N{rows[key]}', sum(vals[:R.m]), f'版块趋势 {key} 本年')


def table(C, sheet, pos, items, cols, what):
    """a list block: total row on pos[0] − 1, rows pos[0]..; cols: (col, fn(item) → value, summed?)"""
    a, b = pos
    for i, it in enumerate(items[:b - a + 1]):
        for col_, fn, sm in cols:
            C.check(sheet, f'{col_}{a + i}', fn(it), f'{what} {i + 1} {col_}')
    if len(items) < b - a + 1:
        C.check(sheet, f'{cols[0][0]}{a + len(items)}', '', f'{what} after the last')
    for col_, fn, sm in cols:
        if sm:
            C.check(sheet, f'{col_}{a - 1}', sum(N(fn(it)) for it in items[:b - a + 1]), f'{what} 合计 {col_}')


def lists(C, R):
    import rbase116 as RB
    from rbase116 import ROWS
    E = R.E
    uname = lambda j: tx(E.dw[max(1, j) - 1].name) if E.dw else ''
    # 订单利润
    def dd1(r):
        cost, tp = R.order_cost(r)
        inv = R.order_inv(r)
        return {'A': r.no, 'B': r.du, 'C': uname(r.cu), 'D': tx(r.item), 'E': r.amtu, 'F': r.dd, 'G': cost, 'H': tp,
                'I': r.amtu - cost - tp, 'J': MB.div(r.amtu - cost - tp, r.amtu), 'K': N(r.paid), 'L': N(r.unpaid), 'M': r.iv, 'N': inv,
                'O': r.iv - inv}
    sums = set('EGHIKLMNO')
    table(C, RB.DD, ROWS['dd1'], R.dd1, [(c, (lambda r, c=c: dd1(r)[c]), c in sums) for c in 'ABCDEFGHIJKLMNO'], '订单利润①')

    def dd2(r):
        cost, tp = R.order_cost(r)
        return {'A': r.no, 'B': r.du, 'C': uname(r.cu), 'D': tx(r.item), 'E': r.amtu, 'F': N(r.paid), 'G': cost, 'H': tp, 'I': R.m1 - r.du}
    table(C, RB.DD, ROWS['dd2'], R.dd2, [(c, (lambda r, c=c: dd2(r)[c]), c in 'EFGH') for c in 'ABCDEFGHI'], '订单利润②')
    # 超市卡余额
    ky1 = lambda w: {'A': w.name, 'B': w.kfE, 'C': w.krE, 'D': w.kxE, 'E': w.kbE, 'F': MB.div(w.krE, w.kfE), 'G': max(0, w.h2E)}
    table(C, RB.KY, ROWS['ky1'], R.ky1, [(c, (lambda w, c=c: ky1(w)[c]), c in 'BCDEG') for c in 'ABCDEFG'], '超市卡①')

    def ky2(r):
        bal, stat = R.card_stat(r)
        return {'A': uname(r.rk), 'B': r.no, 'C': r.du, 'D': r.fu, 'E': r.pu, 'F': r.expu, 'G': r.preu + r.spec + r.alloc, 'H': N(r.xexp),
                'I': bal, 'J': MB.div(r.fu - bal - N(r.xexp), r.fu), 'K': stat, 'L': N(r.paid), 'M': N(r.unpaid)}
    table(C, RB.KY, ROWS['ky2'], R.ky2, [(c, (lambda r, c=c: ky2(r)[c]), c in 'DEGHILM') for c in 'ABCDEFGHIJKLM'], '超市卡②')
    rows = ROWS['ky3']
    yr = lambda i: R.ymo + i - 1
    inmon = lambda i: 1 <= yr(i) <= N_MON
    ky3 = {'sold': lambda i: sum(r.fu for r in E.sk if r.mi == yr(i)) if inmon(i) else 0,
           'red': lambda i: sum(r.amtu for r in E.dhr if r.mi == yr(i)) if inmon(i) else 0,
           'exp': lambda i: sum(r.amtu for r in E.tzr if r.ak == (TT['超市卡过期转收入'] * 10 + 2) * 1000 + yr(i)) if inmon(i) else 0,
           'bal': lambda i: R.card0 if yr(i) < 1 else R.card0 + R.cum_sum('kbal', min(N_MON, yr(i)))}
    for k, fn in ky3.items():
        vals = [fn(i) for i in range(1, 13)]
        for i, v in enumerate(vals):
            C.check(RB.KY, f'{RB.CL(2 + i)}{rows[k]}', v, f'超市卡③ {k} {i + 1}')
        C.check(RB.KY, f'N{rows[k]}', vals[R.m - 1] if k == 'bal' else sum(vals[:R.m]), f'超市卡③ {k} 本年')
    # 员工报销跟踪
    bx1 = lambda y: {'A': y.name, 'B': y.adv, 'C': y.reimb, 'D': y.unre, 'E': y.late, 'F': y.nun, 'G': y.first or '', 'H': y.E1E + y.E2E,
                     'I': y.oE}
    table(C, RB.BX, ROWS['bx1'], R.bx1, [(c, (lambda y, c=c: bx1(y)[c]), c in 'BCDEFHI') for c in 'ABCDEFGHI'], '员工报销①')

    def bx2(r):
        late = R.bx_day - r.dueu if r.dueu > 0 and r.dueu < R.bx_day else 0
        return {'A': tx(E.yg[max(1, r.ek) - 1].name), 'B': r.du, 'C': tx(r.plat), 'D': tx(r.pno), 'E': tx(r.item), 'F': r.amtu,
                'G': N(r.reimb), 'H': N(r.unre), 'I': r.dueu or '', 'J': late, 'K': tx(r.ord)}
    table(C, RB.BX, ROWS['bx2'], R.bx2, [(c, (lambda r, c=c: bx2(r)[c]), c in 'FGH') for c in 'ABCDEFGHIJK'], '员工报销②')
    e, opening, erows = R.emp_detail(R.sel.get('bx_emp'))
    a, b = ROWS['bx3']
    C.check(RB.BX, f'F{a - 1}', opening, '员工明细 开账时')
    run = opening
    for i, (key, src, r) in enumerate(erows[:b - a + 1]):
        x = a + i
        ev = r.ev
        run += ev
        memo = tx(r.item) if src == 3 else tx(r.memo)
        typ = ('退回' if ev < 0 else '垫付') if src == 3 else '报销'
        for col_, v in (('A', key // 100000), ('B', typ), ('C', memo), ('D', ev if ev > 0 else ''), ('E', -ev if ev < 0 else ''), ('F', run)):
            C.check(RB.BX, f'{col_}{x}', v, f'员工明细 {i + 1} {col_}')
    if len(erows) < b - a + 1:
        C.check(RB.BX, f'A{a + len(erows)}', '', '员工明细 after the last')
    # 往来汇总
    wl1 = lambda w: {'A': w.name, 'B': w.h1E, 'C': w.h2E, 'D': w.h1E + w.h2E, 'E': w.ych, 'F': w.yrc, 'G': w.a30, 'H': w.a60, 'I': w.a90,
                     'J': w.a90p, 'K': w.over, 'L': w.kbE}
    table(C, RB.WL, ROWS['wl1'], R.wl1, [(c, (lambda w, c=c: wl1(w)[c]), c != 'A') for c in 'ABCDEFGHIJKL'], '往来①')
    wl2 = lambda w: {'A': w.name, 'B': -w.h1E, 'C': -w.h2E, 'D': -w.h1E - w.h2E, 'E': w.ypu, 'F': w.ypy, 'G': w.ai1 + w.ai2,
                     'H': w.ji0 + w.ji1 + w.ji2, 'I': w.ai1 + w.ai2 - w.ji0 - w.ji1 - w.ji2}
    table(C, RB.WL, ROWS['wl2'], R.wl2, [(c, (lambda w, c=c: wl2(w)[c]), c != 'A') for c in 'ABCDEFGHI'], '往来②')
    wl3 = lambda w: {'A': w.name, 'B': w.oE, 'C': w.lE, 'D': w.h1E + w.h2E if w.type == DT['其他'] else 0}
    table(C, RB.WL, ROWS['wl3'], R.wl3, [(c, (lambda w, c=c: wl3(w)[c]), c != 'A') for c in 'ABCD'], '往来③')
    statement(C, R)
    # 发票汇总
    def fp1(w):
        issued = w.xi0 + w.xi1 + w.xi2
        got = w.ji0 + w.ji1 + w.ji2
        return {'A': w.name, 'B': DW_TYPES[w.type - 1] if w.type else '', 'C': w.iv1, 'D': w.iv2, 'E': issued, 'F': w.xi0,
                'G': w.iv1 + w.iv2 - issued, 'H': w.ai1 + w.ai2, 'I': got, 'J': w.ji0, 'K': w.ai1 + w.ai2 - got}
    table(C, RB.FP, ROWS['fp1'], R.fp1, [(c, (lambda w, c=c: fp1(w)[c]), c not in 'AB') for c in 'ABCDEFGHIJK'], '发票①')
    rows = ROWS['fp2']
    for k, src, fld in (('xa', E.xx, 'amt'), ('xt', E.xx, 'tax'), ('xs', E.xx, 'total'), ('ja', E.jx, 'amt'), ('jt', E.jx, 'tax'),
                        ('js', E.jx, 'total')):
        vals = [sum(N(r[fld]) for r in src if r.use == 1 and r.mi == yr(i)) if inmon(i) else 0 for i in range(1, 13)]
        for i, v in enumerate(vals):
            C.check(RB.FP, f'{RB.CL(2 + i)}{rows[k]}', v, f'发票② {k} {i + 1}')
        C.check(RB.FP, f'N{rows[k]}', sum(vals[:R.m]), f'发票② {k} 本年')
    # 工资汇总
    segt = lambda s: E.seg1 if s == 1 else E.seg2 if s == 2 else '公共'
    gz1 = lambda y: {'A': y.name, 'B': segt(y.seg), 'C': y.m_gross, 'D': y.m_ssme, 'E': y.m_hfme, 'F': y.m_tax, 'G': y.m_netu,
                     'H': y.m_ssco, 'I': y.m_hfco, 'J': y.m_costu, 'K': y.y_gross, 'L': y.y_tax, 'M': y.y_netu, 'N': y.y_costu}
    table(C, RB.GZH, ROWS['gz1'], R.gz1, [(c, (lambda y, c=c: gz1(y)[c]), c not in 'AB') for c in 'ABCDEFGHIJKLMN'], '工资①')
    rows = ROWS['gz2']
    for k in ('gross', 'ssme', 'hfme', 'tax', 'netu', 'ssco', 'hfco', 'costu', 'paid', 'sv'):
        def mval(i, k=k):
            if not inmon(i):
                return 0
            if k == 'paid':
                return sum(r.wv for r in E.zjr if r.mi == yr(i))
            if k == 'sv':
                return sum(r.sv for r in E.zjr if r.mi == yr(i))
            return sum(N(r.get(k)) for r in E.gzr if r.mi == yr(i) and r.ok == 1)
        vals = [mval(i) for i in range(1, 13)]
        for i, v in enumerate(vals):
            C.check(RB.GZH, f'{RB.CL(3 + i)}{rows[k]}', v, f'工资② {k} {i + 1}')
        C.check(RB.GZH, f'O{rows[k]}', sum(vals[:R.m]), f'工资② {k} 本年')
    # 资金汇总
    zj1 = lambda z: {'A': z.name, 'B': ACC_TYPES[max(1, min(6, z.type)) - 1], 'C': z.bB, 'D': z.bM0, 'E': z.min, 'F': z.mout, 'G': z.bE,
                     'H': z.yin, 'I': z.yout}
    table(C, RB.ZJH, ROWS['zj1'], R.zj1, [(c, (lambda z, c=c: zj1(z)[c]), c not in 'AB') for c in 'ABCDEFGHI'], '资金①')
    rows = ROWS['zj2']
    tot = [0, 0, 0, 0]
    for t in MB.FLOW_TYPES + ['待查']:
        code = 0 if t == '待查' else CT[t]
        sel = [r for r in E.zjr if r.eff == code and (r.ok == 1 if code == 0 else True)]
        mon_ = [r for r in sel if r.mi == R.now]
        yr_ = [r for r in sel if R.ystart <= r.mi <= R.end]
        vals = [sum(r.net for r in mon_ if r.net > 0), -sum(r.net for r in mon_ if r.net < 0), sum(r.net for r in yr_ if r.net > 0),
                -sum(r.net for r in yr_ if r.net < 0)]
        for i, v in enumerate(vals):
            C.check(RB.ZJH, f'{"BCDE"[i]}{rows[t]}', v, f'资金② {t} {i}')
            tot[i] += v
    for i, v in enumerate(tot):
        C.check(RB.ZJH, f'{"BCDE"[i]}{rows["sum"]}', v, f'资金② 合计 {i}')
    # 费用明细
    rows = ROWS['fy_auto']
    auto = {'人工成本（工资表）': 't_e1', '商品采购成本': 't_c1', '开票税点': 't_c3', '库存增加（月末盘点）': 't_c2', '采购返利': 't_c4',
            '售卡折扣（面值－售价）': 't_r3', '销售折让': 't_r5'}
    for lab, x in rows.items():
        if lab in auto:
            k = auto[lab]
            C.check(RB.FYM, f'C{x}', R.at_now(k), f'费用 {lab} 本月')
            C.check(RB.FYM, f'D{x}', R.year_sum(k), f'费用 {lab} 本年')
            for i in range(1, 13):
                C.check(RB.FYM, f'{RB.CL(4 + i)}{x}', R.at_m(k, i), f'费用 {lab} {i}')
        else:
            t = TT['坏账核销'] if lab == '坏账核销' else TT['应付核销']
            tzm = lambda mi: sum(r.amtu for r in E.tzr if r.ak in ((t * 10 + 1) * 1000 + mi, (t * 10 + 2) * 1000 + mi))
            vals = [tzm(yr(i)) if inmon(i) else 0 for i in range(1, 13)]
            C.check(RB.FYM, f'C{x}', tzm(R.now) if R.now >= 1 else 0, f'费用 {lab} 本月')
            for i, v in enumerate(vals):
                C.check(RB.FYM, f'{RB.CL(5 + i)}{x}', v, f'费用 {lab} {i + 1}')
            C.check(RB.FYM, f'D{x}', sum(vals[:R.m]), f'费用 {lab} 本年')
    gst = lambda g: GS_NAMES.get(g, '') if g else ''
    a, b = ROWS['fy_list']
    for i, bb in enumerate(R.fy1[:b - a + 1]):
        x = a + i
        C.check(RB.FYM, f'A{x}', bb.name, f'费用类别 {i + 1}')
        C.check(RB.FYM, f'B{x}', gst(bb.gs), f'费用类别 {i + 1} 项目')
        C.check(RB.FYM, f'C{x}', bb.now, f'费用类别 {i + 1} 本月')
        C.check(RB.FYM, f'D{x}', bb.year, f'费用类别 {i + 1} 本年')
        for m in range(1, 13):
            C.check(RB.FYM, f'{RB.CL(4 + m)}{x}', bb[f'm{m}'], f'费用类别 {i + 1} {m}月')
    if len(R.fy1) < b - a + 1:
        C.check(RB.FYM, f'A{a + len(R.fy1)}', '', '费用类别 after the last')


def statement(C, R):
    import rbase116 as RB
    from rbase116 import ROWS
    E = R.E
    u, start, stop, opening, rows = R.statement(R.sel.get('dz_unit'), R.sel.get('dz_d0'), R.sel.get('dz_d1'))
    x0, x1 = ROWS['dz']
    C.check(RB.DZ, f'H{x0}', opening, '对账单 期初')
    run = opening
    inc = dec = 0
    for i, (key, src, r) in enumerate(rows[:x1 - x0]):
        x = x0 + 1 + i
        hv = r.hv
        run += hv
        seg = (r.hk // 1000) % 10
        no = {1: tx(r.no), 2: tx(r.no), 3: tx(r.pno), 4: tx(r.no), 5: tx(r.no)}[src]
        if src == 2:
            memo = f'面值{int(round(r.fu)):,}'
        else:
            memo = {1: tx(r.item), 3: tx(r.item), 4: tx(r.type), 5: tx(r.memo)}[src]
        typ = {1: '订单交付', 2: '售卡', 3: '采购', 4: '调整', 5: '收付款'}[src]
        for col_, v in (('A', key // 100000), ('B', typ), ('C', {1: E.seg1, 2: E.seg2, 3: '公共'}[seg]), ('D', no), ('E', memo),
                        ('F', hv if hv > 0 else ''), ('G', -hv if hv < 0 else ''), ('H', run)):
            C.check(RB.DZ, f'{col_}{x}', v, f'对账单 {i + 1} {col_}')
        inc += hv if hv > 0 else 0
        dec += -hv if hv < 0 else 0
    if len(rows) < x1 - x0:
        C.check(RB.DZ, f'A{x0 + 1 + len(rows)}', '', '对账单 after the last')
    s = ROWS['dz_sum']
    C.check(RB.DZ, f'F{s}', inc, '对账单 增加合计')
    C.check(RB.DZ, f'G{s}', dec, '对账单 减少合计')
    C.check(RB.DZ, f'H{s}', opening + inc - dec, '对账单 期末')
    C.check(RB.DZ, f'B{s + 1}', cn_upper(opening + inc - dec), '对账单 大写')


def cn_upper(v):
    """人民币大写 the bank way (a zero inside writes 零 once)"""
    c = round(abs(v) * 100)
    if c == 0:
        return '零元整'
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10
    D = '零壹贰叁肆伍陆柒捌玖'
    out = '负' if v < 0 else ''
    if yuan:
        out += _int_cn(yuan) + '元'
    if c % 100 == 0:
        return out + '整'
    out += (D[jiao] + '角') if jiao else ('零' if yuan else '')
    out += (D[fen] + '分') if fen else '整'
    return out


def _int_cn(n):
    D = '零壹贰叁肆伍陆柒捌玖'
    units = ['', '拾', '佰', '仟']
    def four(x):
        s, zero = '', False
        for i in range(3, -1, -1):
            d = (x // 10 ** i) % 10
            if d:
                if zero:
                    s += '零'
                    zero = False
                s += D[d] + units[i]
            elif s:
                zero = True
        return s
    parts = [(n // 100000000) % 10000, (n // 10000) % 10000, n % 10000]
    names = ['亿', '万', '']
    out = ''
    pending_zero = False
    for p, nm_ in zip(parts, names):
        if p == 0:
            if out:
                pending_zero = True
            continue
        if out and (pending_zero or p < 1000):
            out += '零'
        out += four(p) + nm_
        pending_zero = False
    return out


def home(C, R, bs):
    import rbase116 as RB
    from rbase116 import ROWS
    E = R.E
    x0 = ROWS['home_pl0']
    items = [('rev', 1), ('rev', 2), ('rev', 4), ('gp', 4), ('np', 1), ('np', 2), ('np', 3), ('np', 4)]
    for i, (k, s) in enumerate(items):
        C.check(RB.HOME, f'B{x0 + i}', R.pl_cell(k, s, R.at_now), f'首页 {k} s{s} 本月')
        C.check(RB.HOME, f'C{x0 + i}', R.pl_cell(k, s, R.year_sum), f'首页 {k} s{s} 本年')
    x0 = ROWS['home_bal0']
    for i, k in enumerate(('a1', 'a2', 'l2', 'l1', 'l3', 'l4', 'a5', 'chk')):
        C.check(RB.HOME, f'G{x0 + i}', N(bs[(k, 0, 4)]), f'首页 {k}')
    x0 = ROWS['home_red0']
    from tmodel116 import Row
    tips = [E.zjr, E.lp, E.sk, E.dhr, E.cg, E.gzr, E.tzr, E.kur, E.qcr, E.dw, E.yg, E.acc, E.cat, E.pt, [Row(tip=E.set_tip)], E.xx, E.jx]
    for i, rows in enumerate(tips):
        ts = [tx(r.tip) for r in rows]
        C.check(RB.HOME, f'B{x0 + i}', sum(1 for t in ts if is_red(t)), f'首页 红字 {i}')
        C.check(RB.HOME, f'C{x0 + i}', sum(1 for t in ts if t.startswith('注意')), f'首页 注意 {i}')
    x0 = ROWS['home_rem0']
    exp = sum(1 for r in E.sk if r.rk > 0 and r.expu > 0 and r.expu < R.today and (r.fu - r.preu - r.spec - r.alloc - N(r.xexp)) > 0.005)
    rem = [R.dq(R.end), sum(y.late for y in R.yg), exp, sum(w.over for w in R.wl),
           sum(1 for r in E.lp if r.ok == 1 and r.du <= R.m1 and r.dmi > R.end),
           sum(N(r.unpaid) for r in E.lp if 0 < r.dmi <= R.end),
           sum(w.iv1 + w.iv2 - w.xi0 - w.xi1 - w.xi2 for w in R.wl), sum(w.ai1 + w.ai2 - w.ji0 - w.ji1 - w.ji2 for w in R.wl),
           1 if R.mo > N_MON else 0]
    for i, v in enumerate(rem):
        C.check(RB.HOME, f'B{x0 + i}', v, f'首页 提醒 {i}')


def compare(wb, model, view, entry_only=False):
    C = Cmp(wb)
    entry(C, model.E)
    if not entry_only:
        sel = dict(view[4]) if len(view) > 4 else {}
        for k, v in list(sel.items()):
            if isinstance(v, dt.date):
                sel[k] = ser(v)
        R = model.report(view[0], view[1], sel)
        report(C, R, view)
    return C.res
