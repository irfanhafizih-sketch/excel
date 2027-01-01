"""经营分析、各矿对比、折算报表的独立算法：直接从每一笔资料加，不看表格、不抄公式。ob：0 全部矿山、矿名、None 公共的；cy：第几种外币，0＝本位币；k：启用后第几个月"""
import datetime as dt, collections as Co, calendar
from lay import *
from km import r2, N, YM, eom, rows_of
ALLOC = (C_TAX, C_SELL, C_ADM, C_FIN); REVS = (31, 32, 33); CSTS = (34, 35, 36)
D1 = dt.timedelta(1)


class Ana:
    def __init__(s, m):
        s.m = m; s.F = Co.Counter(); s.T = Co.Counter(); s.memo = {}; J = m.J
        for d, k, a, src, ob in J:
            if d is not None and k in PLC or d is not None and k in (CK_, XK_):
                q = m.mi(d); s.T[q] += src == '汇' and k == 50 and a
                if not (src == '汇' and k == 50):
                    s.F[q, k, None if k == 50 and src == '资' else ob] += a
        s.lx = {x['类别']: x for x in reversed(rows_of(m.d, '类别'))}; s.good = {x['货品']: x for x in rows_of(m.d, '货品')}; s.min = {x['对象']: x for x in m.obx}; s.plan = [x for x in rows_of(m.d, '计划')]; K = Co.defaultdict(list)
        for z in m.S:
            K['S', z['k'], z['ob']].append(z); z['fd'] and K['E', m.mi(z['fd']), z['ob']].append(z)
        for z in m.Q: K['Q', z['k'], z['ob']].append(z)
        for z in m.E: K['C', m.mi(z['day']), z['ob']].append(z)
        for z in m.M: K['M', m.mi(z['day']), z['ob']].append(z)
        for z in m.G: z['day'] and K['G', m.mi(z['day']), z['ob']].append(z)
        for z in m.W: K['W', m.mi(z['end']), z['ob']].append(z)
        for z in m.F: K['F', m.mi(z['day']), s.fob(z)].append(z)
        for z in m.A:
            for ym, v in z['mon'].items(): K['A', m.mi(dt.date(ym // 100, ym % 100, 1)), z['ob']].append((z, v))
        s.K = K; s.fen()

    def fob(s, z):
        o = s.m.T[FL][z['i']].get('对象'); return o if o in s.m.obs else None

    def ym(s, k):
        q = s.m.start.year * 12 + s.m.start.month - 2 + k; return q // 12, q % 12 + 1

    def avg(s, c, k):
        """当月平均汇率：没登记用最近的；登一次就用它；两次以上照每天的汇率平均（月初到第一次之前用上个月留下来的，没有就从第一次那天算起）"""
        if not c: return 1
        if (c, k) not in s.memo:
            y, mo = s.ym(k); a, b = dt.date(y, mo, 1), eom(y, mo); n = sum(a <= d <= b for d, _ in s.m.fxr.get(c, ())); day = [s.m.rate(c, a + D1 * i) for i in range(b.day)]; day = [x for x in day if x]; s.memo[c, k] = s.m.rate(c, b) if n < 2 else sum(day) / len(day)
        return s.memo[c, k]

    def fen(s):
        """公共费用每个月怎么分"""
        s.al = Co.Counter(); how = s.m.par.get('分摊') or FENS[0]; obs = s.m.obs
        for k in range(1, N_YUE + 1):
            base = {o: max(0, -r2(sum(s.F[k, c, o] for c in REVS))) if how == FENS[0] else sum(z['yk'] for z in s.K['Q', k, o]) if how == FENS[1] else max(0, N(s.min[o].get('矿比'))) if how == FENS[2] else 0 for o in obs}; tot = sum(base.values())
            for c in ALLOC:
                pub, cum, was = r2(s.F[k, c, None]), 0, 0
                if tot > 0 and pub:
                    for o in obs:
                        cum += base[o]; x = r2(pub * cum / tot); s.al[k, c, o] = r2(x - was); was = x
                    s.al[k, c, None] = -pub

    def who(s, ob): return [*s.m.obs, None] if ob == 0 else [ob]
    def get(s, t, k, ob): return [z for o in s.who(ob) for z in s.K[t, k, o]]
    def fl(s, k, codes, ob): return r2(sum(s.F[k, c, o] for o in s.who(ob) for c in codes))

    def base(s, k, ob):
        """一个月、一个矿（或全部）：吨数、本位币的收入成本费用"""
        key = ('b', k, ob)
        if key in s.memo: return s.memo[key]
        m = s.m; Q, S = s.get('Q', k, ob), s.get('S', k, ob); obs = [o for o in s.who(ob) if o]; al = lambda c: r2(sum(s.al[k, c, o] for o in s.who(ob))); mm = [m.mm[k, o] for o in obs if (k, o) in m.mm]; pm = [m.pm[k, o, p] for o in obs for p in m.pds if (k, o, p) in m.pm]; f = lambda *c: s.fl(k, c, ob)
        x = dict(yk=sum(z['yk'] for z in Q), jm=sum(z['jm'] for z in Q), bl=sum(z['bl'] for z in Q), rx=sum(z['rx'] for z in Q), cl=sum(t for z in Q for _, t, _ in z['out']), xs=sum(z['n'] for z in S if m.israw(z['p'])), xq=sum(z['n'] for z in S if not m.israw(z['p'])), gy=sum(z['yk'] * z['pw'] for z in Q), gk=sum(z['yk'] for z in Q if z['pw'] > 0), gr=sum(z['rx'] * z['pw'] for z in Q), gc=sum(t * g for z in Q if z['pw'] > 0 for _, t, g in z['out']), q1=sum(z['q1'] for z in mm), qp=sum(z['q1'] for z in pm))
        x['xl'] = x['xs'] + x['xq']; x['sr'] = -f(*REVS); x['cb'] = f(*CSTS); x['ts'] = f(K_TC); x['pk'] = f(K_PK); x['k'] = {c: r2(f(c) + al(c)) for c in ALLOC}; x['own'] = {c: f(c) for c in ALLOC}; x['al'] = {c: al(c) for c in ALLOC}; x['h5'] = f(50); x['sd'] = f(45); x['qq'] = -f(*[c for c in PLC if c not in (*REVS, *CSTS, K_TC, K_PK, 50, *ALLOC)]); x['tz'] = -r2(s.T[k]) if ob == 0 else 0
        x['wq'] = r2(x['cb'] + x['ts'] + x['pk'] + sum(x['k'].values())); x['jl'] = r2(x['sr'] - x['wq'] + x['qq'] - x['h5'] + x['tz']); s.memo[key] = x; return x

    def elem(s, k, ob):
        """成本要素（本位币）：{(1 采矿/2 选矿, 第几类): 金额}，数量 {(…): 数}"""
        key = ('e', k, ob)
        if key in s.memo: return s.memo[key]
        A, U = Co.Counter(), Co.Counter(); st = {CK_: 1, XK_: 2}; m = s.m; ys = lambda c: YS.index(s.lx[c]['类要']) + 1 if c in s.lx and s.lx[c].get('类要') in YS else len(YS)
        for z in s.get('C', k, ob):
            if z['g'] in st:
                q = st[z['g']], ys(z['cat']); A[q] += z['amt']; U[q] += N(z.get('数量'))
        for z in s.get('M', k, ob):
            if z['other'] in st: A[st[z['other']], ys(z['cat'])] -= z['jb']
        for z in s.get('G', k, ob):
            if z['code'] in st:
                g = s.good[z['g']].get('货要'); q = st[z['code']], YS.index(g) + 1 if g in YS else 5; A[q] += z['cx']; U[q] += z['n'] if z['t'] == 4 else 0
        for z in s.get('W', k, ob):
            if z['k'] in st: A[st[z['k']], 8] += z['zc']
        for z in s.get('Q', k, ob): A[1, 9] += z['fe']
        for z, v in s.get('A', k, ob):
            if z['ut'] in st: A[st[z['ut']], 10] += v
        for o in s.who(ob):
            if o and (k, o) in m.mm: A[1, 11] += sum(m.mm[k, o][c] for c in ('a1', 'a2', 'a3'))
        for z in s.get('F', k, ob):
            for c, g in ((z['a'], 1), (z['b'], -1)):
                if c in st: A[st[c], len(YS)] += g * z['m']
        s.memo[key] = A, U; return A, U

    def vari(s, k, ob):
        """（生产成本里变动的，当月费用里变动的）本位币"""
        m = s.m; one = two = 0; bd = lambda c: c in s.lx and s.lx[c].get('类变') == '变动'
        for z in s.get('C', k, ob):
            if bd(z['cat']): one += z['amt'] * (z['g'] in (CK_, XK_)); two += z['amt'] * (z['g'] in ALLOC)
        for z in s.get('M', k, ob):
            if bd(z['cat']): one -= z['jb'] * (z['other'] in (CK_, XK_)); two -= z['jb'] * (z['other'] in ALLOC)
        one += sum(z['cx'] for z in s.get('G', k, ob) if z['code'] in (CK_, XK_)) + sum(z['fe'] for z in s.get('Q', k, ob)) + sum(m.mm[k, o][c] for o in s.who(ob) if o and (k, o) in m.mm for c in ('a1', 'a2', 'a3')) + sum(v for z, v in s.get('A', k, ob) if z['cl'] and z['ut'] in (CK_, XK_))
        for z in s.get('W', k, ob): one += z['jz'] * (z['k'] in (CK_, XK_)); two += z['jz'] * (z['k'] in ALLOC)
        two += sum(z['s1'] + z['yf'] for z in s.get('S', k, ob)) + sum(z['s2'] for z in s.get('E', k, ob)); return one, two

    def curr(s, k, ob):
        """每种币的收入（原币、本位币）"""
        O, B_ = Co.Counter(), Co.Counter()
        for z in s.get('S', k, ob): O[z['cy']] += z['zg']; B_[z['cy']] += z['je']
        for z in s.get('E', k, ob): O[z['cy']] += z['dj']; B_[z['cy']] += z['ds']
        return O, B_

    def plans(s, k, ob):
        y, mo = s.ym(k); return [x for x in s.plan if x.get('计月') == y * 100 + mo and x.get('计矿') in s.m.obs and (ob == 0 or x['计矿'] == ob)]

    def month(s, k, ob, cy):
        """第 k 个月折成 cy 以后的数"""
        key = ('m', k, ob, cy)
        if key in s.memo: return s.memo[key]
        b = s.base(k, ob); r = s.avg(cy, k); cv = lambda v: r2(v / r) if r else 0; x = {q: b[q] for q in 'yk jm bl rx cl xs xq gy gk gr gc q1 qp xl'.split()}; x.update({c: cv(b[c]) for c in ('sr', 'cb', 'ts', 'pk', 'qq', 'h5', 'tz')}); x['k'] = {c: cv(b['k'][c]) for c in ALLOC}; x['wq'] = r2(x['cb'] + x['ts'] + x['pk'] + sum(x['k'].values())); x['ml'] = r2(x['sr'] - x['cb'] - x['ts'] - x['pk']); x['jl'] = r2(x['sr'] - x['wq'] + x['qq'] - x['h5'] + x['tz'])
        A, U = s.elem(k, ob); x['e'] = Co.Counter({q: cv(r2(v)) for q, v in A.items()}); x['u'] = Co.Counter(U)
        for g in (1, 2): x['e'][g, 0] = r2(sum(x['e'][g, e] for e in range(1, len(YS) + 1)))
        v1, v2 = s.vari(k, ob); x['v1'], x['v2'] = cv(r2(v1)), cv(r2(v2)); O, B_ = s.curr(k, ob); x['o'], x['b'], x['x'] = O, B_, Co.Counter({c: cv(r2(v)) for c, v in B_.items()}); x['rs'] = sum(1 for z in s.get('W', k, ob) if z['ob'])
        P = s.plans(k, ob); x['p'] = dict(产=sum(N(z.get('计产')) for z in P), 销=sum(N(z.get('计销')) for z in P), 收=cv(sum(N(z.get('计收')) for z in P)), 利=cv(sum(N(z.get('计利')) for z in P)), a=cv(sum(N(z.get('计本')) * N(z.get('计销')) for z in P)), b=sum(N(z.get('计销')) for z in P if N(z.get('计本')) > 0), c=cv(sum(N(z.get('计本')) for z in P)), d=sum(N(z.get('计本')) > 0 for z in P), 几=len(P))
        q = s.get('Q', k, ob); x['jf'] = cv(r2(sum(z['fe'] for z in q if z.get('计价') == CBJ[1]))); x['jn'] = sum(z['jm'] for z in q if z.get('计价') == CBJ[1] and z['fe']); x['bf'] = cv(r2(sum(z['fe'] for z in q if z.get('计价') == CBJ[2]))); x['bn'] = sum(z['bl'] for z in q if z.get('计价') == CBJ[2] and z['fe']); s.memo[key] = x; return x


def add(L):
    """几个月加起来（库存用最后一个月的）"""
    if not L: return None
    o = {}
    for q, v in L[0].items():
        if isinstance(v, dict):
            c = Co.Counter()
            for x in L:
                for a, b in x[q].items(): c[a] += b
            o[q] = c
        else:
            o[q] = sum(x[q] for x in L)
    o['q1'], o['qp'] = L[-1]['q1'], L[-1]['qp']; return o


class Look:
    """看哪一年、哪一月、哪个矿、哪种币：五个期间的合计"""
    def __init__(s, A, w, ob, cy):
        s.A, s.m, s.w, s.ob, s.cy = A, A.m, w, ob, cy; k = s.k = A.m.mi(w.end); r = lambda a, b: list(range(a, b + 1)); s.ks = dict(月=[k], 上=[k - 1], 同=[k - 12], 年=[q for q in r(k - w.mo + 1, k) if q >= 1], 去=r(k - w.mo - 11, k - 12)); s.ok = {q: bool(L) and L[0] >= 1 and L[-1] <= N_YUE for q, L in s.ks.items()}
        s.x = {q: add([A.month(i, ob, cy) for i in L]) if s.ok[q] else None for q, L in s.ks.items()}; s.zero = add([A.month(1, ob, cy)]); s.zero = {q: Co.Counter() if isinstance(v, dict) else 0 for q, v in s.zero.items()}

    def f(s, q, fn):
        return fn(s.x[q] or s.zero)


def moves(A, ob, now, was):
    """利润变动（本位币）：now、was 是第几个月的清单"""
    m = A.m; X = {}
    for i, ks in enumerate((now, was)):
        for k in ks:
            for z in A.get('S', k, ob):
                q = X.setdefault((z['ob'], z['p'] if not m.israw(z['p']) else 0), [[0, 0, 0], [0, 0, 0], Co.Counter()]); q[i][0] += z['n']; q[i][1] += z['je']; i or q[2].update({z['cy']: z['zg']})
            for z in A.get('E', k, ob):
                q = X.setdefault((z['ob'], z['p'] if not m.israw(z['p']) else 0), [[0, 0, 0], [0, 0, 0], Co.Counter()]); q[i][1] += z['ds']; i or q[2].update({z['cy']: z['dj']})
            for o in A.who(ob):
                if o and (k, o) in m.mm:
                    for key, c in [((o, 0), m.mm[k, o]['vx'])] + [((o, p), m.pm[k, o, p]['vx']) for p in m.pds if (k, o, p) in m.pm]:
                        if c: X.setdefault(key, [[0, 0, 0], [0, 0, 0], Co.Counter()])[i][2] += c
    ct = [[Co.Counter(), Co.Counter()] for _ in 'ab']
    for i, ks in enumerate((now, was)):
        for k in ks:
            O, B_ = A.curr(k, ob); ct[i][0].update(O); ct[i][1].update(B_)
    dr = {c: ct[0][1][c] / ct[0][0][c] - ct[1][1][c] / ct[1][0][c] for c in range(1, NOCY) if abs(ct[0][0][c]) > 1e-9 and abs(ct[1][0][c]) > 1e-9}; out = Co.Counter(); dR = dK = 0
    for (q1, r1, k1), (q0, r0, k0), oc in X.values():
        q0, q1 = r2(q0, 4), r2(q1, 4); dR += r1 - r0; dK += k1 - k0
        if q0 <= 0:
            out['销量'] += (r1 - k1) - (r0 - k0); continue
        fx = sum(v * dr.get(c, 0) for c, v in oc.items()); out['汇率'] += fx; out['售价'] += q1 * (r1 / q1 - r0 / q0) - fx if q1 else r1 - fx; out['销量'] += (q1 - q0) * (r0 - k0) / q0; out['单位成本'] += q1 * k0 / q0 - k1
    S_ = lambda ks, fn: sum(fn(A.base(k, ob)) for k in ks); d = lambda fn: S_(now, fn) - S_(was, fn); out['税费'] = -d(lambda x: x['k'][C_TAX]); out['费用'] = -d(lambda x: x['k'][C_SELL] + x['k'][C_ADM] + x['k'][C_FIN]); out['汇率'] += d(lambda x: x['tz'] - x['h5']); out['停产损失'] = -d(lambda x: x['ts']); out['所得税'] = -d(lambda x: x['sd']); out['其他'] = d(lambda x: x['qq'] + x['sd'] - x['pk']) + d(lambda x: x['sr']) - dR - (d(lambda x: x['cb']) - dK); return out, d(lambda x: x['jl'])
