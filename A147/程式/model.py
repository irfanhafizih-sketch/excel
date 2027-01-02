"""独立算法：不看公式，直接从资料（dict）算出报表该是多少，拿来跟报表本逐格比。"""
import calendar, collections as Co, datetime as dt, re
from lay import *
EP = dt.date(1899, 12, 30)
MAXD = dt.date(2050, 12, 31)
def r2(x):
    """跟试算表一样：四舍五入，不是银行家舍入"""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(repr(round(float(x), 9))).quantize(Decimal('0.01'), ROUND_HALF_UP))
N = lambda v: float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0
T = lambda v: '' if v is None else re.sub(' +', ' ', str(v)).strip(' ')                       # TRIM
norm = lambda v: str(v or '').replace(' ', '').replace('(', '（').replace(')', '）')
isday = lambda v: isinstance(v, dt.date)
blank = lambda x: all(v is None for v in x.values())


class Model:
    def __init__(s, dat):
        s.d, s.start = dat, dat['启用']; t = dat['表']; s.cats = [(T(a), b) for a, b, _ in dat['类别']]; s.accs = [(T(a), b, N(c), e) for a, b, c, e in dat['账户']]; s.oth = [(T(a), b, N(c), T(e)) for a, b, c, e in dat['其他']]
        s.nm = {1: [T(x.get('名')) for x in t[KH]], 2: [T(x.get('名')) for x in t[GY]]}; s.pt = {1: t[KH], 2: t[GY]}; s.ours = norm(T(dat.get('票名')) and dat['票名'] or dat['公司'])
        s.fn = {i: [norm(x.get('票名') if T(x.get('票名')) else x.get('名')) for x in s.pt[i]] for i in (1, 2)}
        s.goods = {1: s._goods(t[XS], 1), 2: s._goods(t[CG], 2)}; s.fund = s._fund(t[ZJ]); s.hand = {1: s._hand(t[XP], 1), 2: s._hand(t[JP], 2)}; s.tax = s._tax(t[SJ])
        s.fp = {i: [z for z in s.hand[i] if z['ok']] + [z for z in s.tax if z['ok'] and z['v'] == i] for i in (1, 2)}
        days = [z['d'] for x in (s.goods[1], s.goods[2], s.fund, s.fp[1], s.fp[2]) for z in x if z['ok']]; s.last = max([s.start] + days)

    def ok(s, d):
        return isday(d) and s.start <= d < MAXD

    def find(s, v, names):
        """第几个（1 起）；找不到 0。不分大小写，跟 MATCH 一样"""
        v = T(v).lower(); return next((i for i, n in enumerate(names, 1) if n.lower() == v), 0) if v else 0

    def raw(s, v, key):
        """账户、类别、其他往来：跟【基础资料】里原样比（或去掉自己前后的空格再比）"""
        L = [str(x[0]).lower() if x[0] is not None else None for x in s.d[key]]; return next((L.index(w) + 1 for w in (str(v or '').lower(), T(v).lower()) if w and w in L), 0)

    def _goods(s, rows, side):
        out = []; yes, no = ('开票', '不开票') if side == 1 else ('收票', '不收票')
        for i, x in enumerate(rows):
            if blank(x):
                out.append(dict(i=i, ok=False, have=False)); continue
            dx = s.find(x.get('单位名'), s.nm[side]); ok = s.ok(x.get('日期')); je = N(x['金额']) if x.get('金额') is not None else r2(N(x.get('数量')) * N(x.get('单价'))); a = r2(je) if ok else 0.0; t = x.get('票')
            need = a if t == yes else 0.0 if t == no else 0.0 if dx and s.pt[side][dx - 1].get('默票') == no else a
            out.append(dict(i=i, ok=ok, have=True, d=x.get('日期'), dx=dx, a=a, need=need, shown=je, no=T(x.get('单号')), q=N(x.get('数量')), p=N(x.get('单价')), pm=T(x.get('品名')), gg=T(x.get('规格')), dw=T(x.get('单位'))))
        return out

    def _fund(s, rows):
        out = []; run = Co.defaultdict(float)
        for i, x in enumerate(rows):
            if blank(x):
                out.append(dict(i=i, ok=False, have=False)); continue
            z = s.raw(x.get('账户'), '账户'); c = s.raw(x.get('类别'), '类别'); ok = bool(z) and s.ok(x.get('日期')); k = {'收入': 1, '支出': 2, '内部转账': 3}.get(s.cats[c - 1][1], 0) if c else 0
            a, b = (r2(N(x.get(q))) if ok else 0.0 for q in ('收入', '支出')); run[z] += a - b
            out.append(dict(i=i, ok=ok, have=True, d=x.get('日期'), z=z, c=c, k=k, a=a, b=b, kh=s.find(x.get('客户'), s.nm[1]), gy=s.find(x.get('供应商'), s.nm[2]), he=s.raw(x.get('他'), '其他'), dz=s.raw(x.get('对方'), '账户'), zy=T(x.get('摘要')), bm=T(x.get('部门')), bz=T(x.get('备')), bal=r2(s.accs[z - 1][2] + run[z]) if z else ''))
        return out

    def _hand(s, rows, side):
        out, seen = [], set()
        for i, x in enumerate(rows):
            if blank(x):
                out.append(dict(i=i, ok=False, have=False)); continue
            no = T(x.get('号')); dup = bool(no) and no in seen; no and seen.add(no); ok = s.ok(x.get('日期')) and not dup
            out.append(dict(i=i, ok=ok, have=True, d=x.get('日期'), dx=s.find(x.get('单位名'), s.nm[side]), no=no, a=r2(N(x.get('合计'))) if ok else 0.0, t=r2(N(x.get('税额'))) if ok else 0.0, n=int(ok), dup=dup, net=r2(N(x.get('合计')) - N(x.get('税额')))))
        return out

    def _tax(s, rows):
        """照着表头找栏位；同一个号码只算第一片连着的"""
        out = []; cols = lambda R: {k: next((R.index(t) for t in FP_KEY[k] if t in R), None) for k in FP_KEY}; at = cols(FP_HEAD); first, block = {}, {}; manual = {i: {z['no'] for z in s.hand[i] if z['have'] and z['no']} for i in (1, 2)}; prev = None
        def num(v):
            if isinstance(v, (int, float)): return float(v)
            try: return float(T(v).replace(',', ''))
            except ValueError: return 0.0
        for i, x in enumerate(rows):
            R = [x.get(f'p{k}') for k in range(1, N_FP + 1)]; z = dict(i=i, ok=False, have=not blank(x), head=False, v=0, no='', a=0.0, t=0.0, n=0, dx=0); out.append(z)
            if '开票日期' in R and ('金额' in R or any(isinstance(v, str) and v.startswith('价税合计') for v in R)):
                at = cols(R); z['head'] = True; prev = None; continue
            g = lambda k: R[at[k]] if at[k] is not None else None
            if not z['have']:
                prev = None; continue
            no = T(g('pn')) or T(T(g('pc')) + T(g('po'))); old = T(g('po')); z['no'] = no
            if not no:
                prev = None; continue
            z['v'] = v = 0 if not s.ours else 1 if norm(g('ps')) == s.ours else 2 if norm(g('pb')) == s.ours else 0
            if no not in first:
                first[no] = i; block[no] = True
            elif prev != no:
                block[no] = False
            prev = no; z['first'] = first[no] == i
            if not v:
                continue
            who = norm(g('pb') if v == 1 else g('ps')); z['who'] = who
            if T(x.get('手选')):
                z['dx'] = s.find(x['手选'], s.nm[v])
            else:
                fn = [f.lower() for f in s.fn[v]]; z['dx'] = (fn.index(who.lower()) + 1 if who and who.lower() in fn else 0) or max([j for j, n in enumerate(s.nm[v], 1) if len(n) > 1 and who and n in who], default=0)
            d = g('pd')
            if not isday(d):
                try: d = dt.date.fromisoformat(T(d).split(' ')[0])
                except ValueError: d = None
            z['why'] = '作废' if '作废' in T(g('pz')) else '重贴' if not block[no] else '手工' if no in manual[v] or (old and old in manual[v]) else '日期' if d is None else '太早' if not s.ok(d) else ''
            if z['why']:
                continue
            z.update(ok=True, d=d, a=r2(num(g('ph'))) if at['ph'] is not None else r2(num(g('pj')) + num(g('pt'))), t=r2(num(g('pt'))), n=int(z['first']))
        return out

    # ---------- 合计 ----------
    def flow(s, lo, hi, z=None, k=None, **w):
        """资金：(收, 支)；k 1、2、3 属性，'x' 不含内部转账"""
        a = b = 0.0
        for q in s.fund:
            if q['ok'] and lo <= q['d'] <= hi and (z is None or q['z'] == z) and (k is None or (q['k'] != 3 if k == 'x' else q['k'] == k)) and all(q[m] == v for m, v in w.items()):
                a += q['a']; b += q['b']
        return r2(a), r2(b)

    def before(s, z, lo, hi):
        """第 z 个账户在 lo 那天开始时的余额；期间内才启用的，期初算在这里"""
        a = s.accs[z - 1]; op = a[2] if a[3] is None or a[3] <= hi else 0.0; x = s.flow(EP, lo - dt.timedelta(1), z); return r2(op + x[0] - x[1])

    def party(s, side, i, lo, hi):
        """一个客户（供应商）：i＝0 是没登记的"""
        g = s.goods[side]; key = 'kh' if side == 1 else 'gy'; x = s.pt[side][i - 1] if i else {}; PRE = EP, lo - dt.timedelta(1); CUR = lo, hi
        G = lambda r, c='a': sum(z[c] for z in g if z['ok'] and z['dx'] == i and r[0] <= z['d'] <= r[1]); fee = side == 2 and not i; I = lambda r, c='a': sum(z[c] for z in s.fp[side] if not fee and z['dx'] == i and r[0] <= z['d'] <= r[1])
        def P(r):
            if not i: return 0.0
            a, b = s.flow(*r, **{key: i}); return a - b if side == 1 else b - a
        o = dict(名=s.nm[side][i - 1] if i else '', 期初=N(x.get('期初')), 期票=N(x.get('期票'))); o['初'] = r2(o['期初'] + G(PRE) - P(PRE)); o['增'] = r2(G(CUR)); o['收'] = r2(P(CUR)); o['末'] = r2(o['初'] + o['增'] - o['收'])
        left = max(0.0, o['末']); day = lambda n: hi - dt.timedelta(n)
        for k, (a, b) in zip(('b1', 'b2', 'b3'), ((30, 0), (60, 30), (90, 60))):
            o[k] = r2(max(0.0, min(left, r2(G((day(a) + dt.timedelta(1), day(b))))))); left = r2(left - o[k])
        o['b4'] = left; zq = x.get('账期'); o['账期'] = '' if zq is None else zq; o['超'] = '' if not isinstance(zq, (int, float)) else r2(max(0.0, o['末'] - max(0.0, G((day(zq) + dt.timedelta(1), hi)))))
        last = lambda L: max(L, default=None); o['近增'] = last([z['d'] for z in g if z['ok'] and z['dx'] == i and z['d'] <= hi]) if r2(G(PRE)) or o['增'] else None; o['近收'] = last([z['d'] for z in s.fund if z['ok'] and z[key] == i and z['d'] <= hi]) if i and (r2(P(PRE)) or o['收']) else None
        o['票初'] = r2(o['期票'] + G(PRE, 'need') - I(PRE)); o['票需'] = r2(G(CUR, 'need')); o['票开'] = r2(I(CUR)); o['票末'] = r2(o['票初'] + o['票需'] - o['票开']); o['不票'] = r2(o['增'] - o['票需']); o['张'] = I(CUR, 'n')
        o['近票'] = last([z['d'] for z in s.fp[side] if z['dx'] == i and z['d'] <= hi]) if r2(I(PRE)) or o['票开'] else None; o['人'], o['话'] = T(x.get('人')), T(x.get('话')); return o

    def parties(s, side, lo, hi):
        L = [(i, s.party(side, i, lo, hi)) for i in range(1, len(s.nm[side]) + 1) if s.nm[side][i - 1]]; return L + [(0, s.party(side, 0, lo, hi))]

    def month(s, y, m):
        """某年某月的合计；月底余额"""
        lo, hi = dt.date(y, m, 1), dt.date(y, m, calendar.monthrange(y, m)[1]); IN = lambda z: z['ok'] and lo <= z['d'] <= hi; TO = lambda z: z['ok'] and z['d'] <= hi; o = {}
        for side, a, b, n in ((1, '销额', '销票', '销笔'), (2, '购额', '购票', '购笔')):
            o[a], o[b], o[n] = r2(sum(z['a'] for z in s.goods[side] if IN(z))), r2(sum(z['need'] for z in s.goods[side] if IN(z))), sum(IN(z) for z in s.goods[side])
        recv = lambda f, k, g: r2(sum((z['a'] - z['b']) * g for z in s.fund if f(z) and z[k])); o['客收'], o['供付'] = recv(IN, 'kh', 1), recv(IN, 'gy', -1); o['收入'], o['支出'] = s.flow(lo, hi, k='x'); o['转入'], o['转出'] = s.flow(lo, hi, k=3)
        o['资金'] = r2(sum(a[2] for a in s.accs if a[0] and (a[3] is None or a[3] <= hi)) + sum(z['a'] - z['b'] for z in s.fund if TO(z)))
        for side, e, x, n in ((1, '开额', '开税', '开张'), (2, '进额', '进税', '进张')):
            o[e], o[x], o[n] = (r2(sum(z[c] for z in s.fp[side] if IN(z))) for c in 'atn')
        o['费额'] = r2(sum(z['a'] for z in s.fp[2] if IN(z) and not z['dx'])); o['进额'] = r2(sum(z['a'] for z in s.fp[2] if IN(z) and z['dx']))
        ini = lambda side, k: sum(N(x.get(k)) for x in s.pt[side] if not blank(x))
        o['应收'] = r2(ini(1, '期初') + sum(z['a'] for z in s.goods[1] if TO(z)) - recv(TO, 'kh', 1)); o['应付'] = r2(ini(2, '期初') + sum(z['a'] for z in s.goods[2] if TO(z)) - recv(TO, 'gy', -1))
        o['未开'] = r2(ini(1, '期票') + sum(z['need'] for z in s.goods[1] if TO(z)) - sum(z['a'] for z in s.fp[1] if TO(z))); o['未收'] = r2(ini(2, '期票') + sum(z['need'] for z in s.goods[2] if TO(z)) - sum(z['a'] for z in s.fp[2] if TO(z) and z['dx'])); return o

    def rank(s, side, lo, hi):
        """产品排行：品名、规格、单位都一样才算同一种"""
        g = {}; clean = lambda v: v.replace('*', '×').replace('?', '？').replace('~', '～').lower()
        for z in s.goods[side]:
            if z['ok']:
                e = g.setdefault(tuple(map(clean, (z['pm'], z['gg'], z['dw']))), dict(pm=z['pm'], gg=z['gg'], dw=z['dw'], q=0.0, a=0.0, n=0, i=z['i']))
                if lo <= z['d'] <= hi:
                    e['q'] += z['q']; e['a'] += z['a']; e['n'] += 1
        return sorted((e for e in g.values() if e['n']), key=lambda e: (-r2(e['a']), e['i']))

    def unit_rank(s, side, lo, hi):
        """收支报表：客户收款、供应商付款（只算收入、支出），从大到小"""
        k, c = ('kh', 'a') if side == 1 else ('gy', 'b'); S = Co.defaultdict(float); seen = set()
        for z in s.fund:
            if z['ok'] and z[k] and z['k'] != 3 and lo <= z['d'] <= hi and z[c]:
                S[z[k]] += z[c]; seen.add(z[k])
        return sorted(((i, r2(S[i])) for i in seen if s.nm[side][i - 1]), key=lambda e: (-e[1], e[0]))


if __name__ == '__main__':
    import demo
    m = Model(demo.make()); lo, hi = m.start, m.last; print(lo, hi)
    for mo in (1, 2, 3):
        x = m.month(2027, mo); print(mo, {k: x[k] for k in ('销额', '购额', '客收', '供付', '收入', '支出', '资金', '应收', '应付', '开额', '进额', '未开', '未收')})
    for side in (1, 2):
        for i, p in m.parties(side, lo, hi):
            print(side, i, p['名'], [p[k] for k in ('初', '增', '收', '末', 'b1', 'b2', 'b3', 'b4', '超', '票初', '票需', '票开', '票末')])
    for a in range(1, len(m.accs) + 1):
        print(m.accs[a - 1][0], m.before(a, hi + dt.timedelta(1), hi), min([z['bal'] for z in m.fund if z['have'] and z['z'] == a], default=''))
