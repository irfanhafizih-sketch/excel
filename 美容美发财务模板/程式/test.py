"""逐格对数：python3 test.py <暂存夹> [nice|hard|big|few] [第几组 …]"""
import sys, os, datetime as dt, collections as Co, time
import openpyxl
from tkit import *
import demo, check, build, view

D = dt.date
#      年   月   利润表   资产负债表 经营分析 会员余额 对账单(第几个会员, 到) 业绩        项目          工资    进销存           供应商   资金汇总        账户明细(第几个, 从, 到)  折旧
VIEWS_ = [
    (None, None, None, None, None, None, (0, None), (None, '本月'), (None, '本月'), None, (0, '本月'), 0, ('本月', None), (1, None, None), None),
    (2026, 12, 0, 1, 1, 0, (3, D(2026, 12, 10)), (1, '本年累计'), (0, '本年累计'), 0, (1, '本年累计'), 1, ('本年累计', 1), (3, D(2026, 11, 20), D(2027, 1, 5)), 1),
    (2027, 1, 1, 0, 0, 1, (7, None), (0, '本月'), (1, '本年累计'), 1, (1, '本月'), 0, ('本月', 0), (2, None, None), 0),
]


def last_day(m):
    ds = [x['day'] for L in (m.X, m.K, m.M, m.F) for x in L if x['day']] + [w['end'] for w in m.W] + [x['日期'] for x in m.d['表'][JH] if m.ok(x.get('日期'))]
    return max(ds + [m.start])


def caps_of(dat):
    T = dat['表']; c = {k: len(T[k]) + 25 for k in T}; c['库'] = len(T[XF]) + 3 * len(T[JH]) + 60; return c


def book(path, dat, v, tmp):
    T = dat['表']; co = [x[0] for x in dat['公司']]; nm = lambda i: '合计' if i is None else co[i]
    def pick(wb):
        def put(sh, a, x):
            wb[sh][a].value = x
        put('首页', 'C4', v[0]); put('首页', 'C5', v[1])
        for sh, i in (('利润表', 2), ('资产负债表', 3), ('经营分析', 4), ('会员余额', 5), ('工资汇总', 9), ('资产折旧', 14)):
            put(sh, 'B3', nm(v[i]))
        put('会员对账单', 'B3', T[HY][v[6][0]]['会员']); put('会员对账单', 'E3', v[6][1]); put('员工业绩', 'B3', nm(v[7][0])); put('员工业绩', 'D3', v[7][1]); put('项目分析', 'B3', nm(v[8][0])); put('项目分析', 'D3', v[8][1])
        put('进销存', 'B3', co[v[10][0]]); put('进销存', 'E3', v[10][1]); put('供应商往来', 'B3', co[v[11]]); put('资金汇总', 'B3', v[12][0]); put('资金汇总', 'D3', nm(v[12][1])); put('账户明细', 'B3', dat['账户'][v[13][0]][1]); put('账户明细', 'E3', v[13][1]); put('账户明细', 'F3', v[13][2])
    os.makedirs(tmp, exist_ok=True); os.environ['CW_TMP'] = tmp; build._merged(path, lambda wb: demo.write(wb, dat), pick, {k: len(T[k]) + 5 for k in T}, caps_of(dat))


def check_view(path, dat, m, v, tag, bk):
    wb = openpyxl.load_workbook(path, data_only=True) if isinstance(path, str) else path; c = Cmp(wb, tag); L = last_day(m); y = v[0] or L.year; mo = v[1] or (L.month if y == L.year else 12); w = View(m, y, mo); X, K, W = m.X, m.K, m.W; al = lambda i, co: i is None or i == co
    # 卡、欠款
    def left(vip, times, k, day=None):
        day = day or w.end; g = lambda x: x['v'] == vip and (x['day'] is None or x['day'] <= day)
        return sum(x[k] for x in K if g(x) and (x['t'] in (2, 4)) == times) - sum(x['q' if k == 'f' else 'v0'] for x in X if g(x) and x['w'] in ((3, 7) if times else (2, 6)))
    owe = lambda vip, day=None: sum(x['qk'] for x in K if x['v'] == vip and (x['day'] is None or x['day'] <= (day or w.end))) + sum(x['gz'] for x in X if x['v'] == vip and x['day'] <= (day or w.end)) - sum(x['amt'] for x in m.M if x['v'] == vip and x['k'] == AR and x['day'] <= (day or w.end)) + sum(x['ar'] for x in m.F if x['v'] == vip and x['day'] <= (day or w.end))
    b = lambda k: lambda w, co, day: r2(w.bal(co, k, day)); extra = lambda w, co, day: {'应收账款（会员欠款）': r2(w.bal(co, AR, day)), '预收账款（会员卡余额）': -r2(w.bal(co, CARD, day))}
    S = balance_sheet(c, w, v[3], bk, extra); income(c, w, v[2], bk)
    biz = [('会员开卡、充值', [(x['day'], m.d['表'][KK][x['i']].get('账户'), x['co'], x['sr']) for x in K if x['day'] and m.d['表'][KK][x['i']].get('账户') in m.acc]), ('到店付款、退卡', [(x['day'], m.d['表'][XF][x['i']].get('账户'), x['co'], x['xj']) for x in X if m.d['表'][XF][x['i']].get('账户') in m.acc])]
    biz = [(t[2], L_[1]) for t, L_ in zip(bk.biz, biz)]; funds(c, w, v[12][1], v[12][0], biz)
    a = v[13]; acc = dat['账户'][a[0]][1]; rows = [(z['day'], z['sr'], z['zc_']) for z in m.M if z['a'] == acc] + [(z['day'], z['zc_'], z['sr']) for z in m.M if z['k'] == XFER and z['o'] == acc] + [(d, max(0, q), max(0, -q)) for _, L_ in biz for d, x, _, q in L_ if x == acc and q]
    lo = max(m.start, a[1] or w.beg); account(c, w, acc, lo, a[2] or max(w.end, lo), rows); stock(c, w, v[10][0], v[10][1], [10, 21, 30, 20]); party(c, w, '供应商往来', v[11], 2); assets(c, w, v[14])
    # 经营分析
    def an(r, who, a, b, skip=False, day=None):
        k = [x for x in K if x['day'] and a <= x['day'] <= b and al(who, x['co']) and x['t'] <= 2]; x_ = [x for x in X if a <= x['day'] <= b and al(who, x['co'])]; pl = lambda d: w.pl(who, d, a, b); C_ = sum(x['sr'] for x in k); D_ = sum(x['xj'] for x in x_); E_ = sum(x['amt'] for x in m.M if x['k'] == AR and a <= x['day'] <= b and al(who, x['co'])); u = [x for x in x_ if x['w'] < 6]; F_ = sum(x['rev'] for x in u); G_ = sum(x['rev'] for x in u if x['ml'] == 1); I_ = sum(x['ft'] for x in u); inc = pl(31) + pl(32) + pl(33); q = lambda n: n / inc if abs(inc) > .004 else 0; net = inc - sum(pl(z) for z in (34, 35, 36, 37, 38, 39, 40, 41, 44, 45)) + pl(42) + pl(43)
        for z, val in zip('BCDEFGHIJKLMNOPQR', (C_ + D_ + E_, C_, D_, E_, F_, G_, F_ - G_, I_, r2(F_ / I_) if I_ else 0, pl(36), q(pl(36)), q(pl(34) + pl(35)), q(inc - pl(34) - pl(35) - pl(36) - pl(37)), net, q(net), -w.bal(who, CARD, b), len(k))):
            c.eq('经营分析', f'{z}{r}', 0 if skip else val, f'{z} {r}', .0002 if z in 'LMNP' else .06)
    for k in range(1, 13):
        an(4 + k, v[4], *w.month(k), k > mo)
    an(17, v[4], w.y0, w.end)
    for i in range(NC + 1):
        an(21 + i, i if i < NC else None, w.beg, w.end); an(27 + i, i if i < NC else None, w.y0, w.end)
    # 会员余额
    names = [x.get('会员') for x in dat['表'][HY]]; first = {}; [first.setdefault(n, i) for i, n in enumerate(names)]; R = []
    for i, n in enumerate(names, 1):
        if not n or first[n] != i - 1:
            continue
        h = m.vip.get(n); z = [r2(left(n, *q)) for q in ((0, 'f'), (0, 'a'), (1, 'f'), (1, 'a'))] + [r2(owe(n))]
        if (al(v[5], h) or v[5] is None) and any(z):
            R.append((z[1] + z[3] - i / 1e6, n, h, z, max([x['day'] for x in X if x['v'] == n and x['day'] <= w.end], default=None)))
    R.sort(key=lambda q: -q[0])
    for k, (_, n, h, z, ld) in enumerate(R):
        r = 6 + k; c.eq('会员余额', f'B{r}', n); c.eq('会员余额', f'C{r}', '没选公司' if h is None else m.co[h])
        for q, val in zip('EFGHIJ', (z[0], z[1], z[2], z[3], z[1] + z[3], z[4])):
            c.eq('会员余额', f'{q}{r}', val, f'{n} {q}')
        c.eq('会员余额', f'K{r}', ld or '还没来过', n + ' 末日'); ld and c.eq('会员余额', f'L{r}', (min(w.end, L) - ld).days, n + ' 几天')
    c.eq('会员余额', f'B{6 + len(R)}', '', '多出来的行')
    for q, z in zip('EFGHJ', range(5)):
        c.eq('会员余额', f'{q}5', sum(x[3][z] for x in R), f'合计 {q}', .03)
    # 会员对账单
    vip, to = names[v[6][0]], v[6][1] or w.end; ws = '会员对账单'; ev = []
    for x in K:
        if x['v'] == vip and (x['day'] is None or x['day'] <= to):
            t = x['t'] in (2, 4); ev.append((x['day'] or '期初', 0 if t else x['f'], 0, x['f'] if t else 0, 0, x['qk'], x['sr']))
    for x in X:
        if x['v'] == vip and x['day'] <= to:
            t = x['w'] in (3, 7); s_ = x['w'] in (2, 6); ev.append((x['day'], 0, x['q'] if s_ else 0, 0, x['q'] if t else 0, x['gz'], x['xj']))
    ev += [(x['day'], 0, 0, 0, 0, -x['amt'], x['amt']) for x in m.M if x['v'] == vip and x['k'] == AR and x['day'] <= to] + [(x['day'], 0, 0, 0, 0, x['ar'], 0) for x in m.F if x['v'] == vip and x['day'] <= to]; got, bal, r = [], [0, 0, 0], 7
    while c.v(ws, f'A{r}') not in (None, ''):
        g = [c.v(ws, f'{q}{r}') for q in 'BEFHIKM']; g = [g[0]] + [r2(N(q)) for q in g[1:]]; got.append(tuple(g)); bal = [bal[0] + g[1] - g[2], bal[1] + g[3] - g[4], bal[2] + g[5]]
        for q, z in zip('GJL', bal):
            c.eq(ws, f'{q}{r}', z, '还剩')
        r += 1
    key = lambda q: (D(1900, 1, 1) if q[0] == '期初' else q[0],) + tuple(q[1:]); c.n += len(ev)
    s6 = lambda i: sum(r2(q[i]) for q in ev); c.eq(ws, 'A4', f'{to.year}年{to.month}月{to.day}日止　储值卡还剩 {s6(1) - s6(2) + 0:,.2f} 元　次卡还剩 {s6(3) - s6(4) + 0:.2f}'.rstrip('0').rstrip('.') + f' 次　还欠我们 {s6(5) + 0:,.2f} 元', '最上面那句', 0) if ev else 0
    if short(list(map(key, got)), [key((q[0],) + tuple(r2(z) for z in q[1:])) for q in ev], view.N_HYD):
        c.bad.append((c.tag, ws, 'A7', vip, len(got), len(ev)))
    T_ = Co.Counter()
    for x in K:
        if x['v'] == vip and x['t'] in (2, 4) and (x['day'] is None or x['day'] <= to): T_[x['g']] += x['f']
    for x in X:
        if x['v'] == vip and x['w'] in (3, 7) and x['day'] <= to: T_[x['g']] -= x['q']
    I_ = [(x['货品'], T_[x['货品']]) for x in dat['货品'] if abs(T_[x['货品']]) > .004]
    for k in range(15):
        c.eq(ws, f'O{7 + k}', I_[k][0] if k < len(I_) else ''); c.eq(ws, f'P{7 + k}', I_[k][1] if k < len(I_) else '')
    # 员工业绩
    ws = '员工业绩'; sel, per = v[7]; a_, b_ = w.span(per); R = []; ins = lambda d: a_ <= d <= b_
    for i, x in enumerate(dat['员工'], 1):
        n = x['员工']; h = m.co.index(x['员公司']); P = [p for p in m.perf if p[1] == n and ins(p[0])]; s_ = lambda ks: sum(p[3] for p in P if p[2] in ks); G = lambda k: sum(q[3] for q in m.com if q[1] == n and q[2] == k and ins(q[0])); gz = sum(sum(q['c'].values()) for q in W if q['w'] == n and ins(q['end'])); z = [s_((1,)), s_((2,)), s_((3,)), sum(p[5] for p in P if p[2] != 3), sum(p[4] for p in P if p[2] != 3), G(1), G(2), G(3), gz]
        if al(sel, h) and any(abs(q) > .001 for q in z):
            R.append((z[0] + z[1] + z[2] - i / 1e6, n, h, x['岗位'], z))
    R.sort(key=lambda q: -q[0]); tot = sum(q[4][0] + q[4][1] for q in R)
    for k, (_, n, h, gw, z) in enumerate(R):
        r = 6 + k; c.eq(ws, f'B{r}', n); c.eq(ws, f'C{r}', m.co[h]); c.eq(ws, f'D{r}', gw)
        for q, val in zip('EFGHIJKLMNOP', (z[0] + z[1] + z[2], z[0], z[1], z[2], (z[0] + z[1]) / tot if tot else 0, z[3], z[4], z[5], z[6], z[7], z[5] + z[6] + z[7], z[8])):
            c.eq(ws, f'{q}{r}', val, f'{n} {q}', .0002 if q == 'I' else .03)
    c.eq(ws, f'B{6 + len(R)}', '', '多出来的行')
    # 项目分析
    ws = '项目分析'; sel, per = v[8]; a_, b_ = w.span(per); R = []; com = Co.Counter()
    for i, x in enumerate(dat['货品'], 1):
        g = x['货品']; Y = [y for y in X if y['g'] == g and ins2(y['day'], a_, b_) and al(sel, y['co'])]; U = [y for y in Y if y['w'] < 6]; rv = sum(y['rev'] for y in U); t = sum(comm(m, y) for y in U); cb = sum(y['c'] for y in m.S if y['g'] == g and y['t'] == 30 and ins2(y['day'], a_, b_) and al(sel, y['co'])); z = [sum(y['n'] for y in U), rv, t, cb, sum(y['rev'] for y in U if y['w'] in (1, 4)), sum(y['rev'] for y in U if y['w'] in (2, 3)), sum(y['n'] for y in U if y['w'] == 5)]
        if any(abs(q) > .001 for q in z):
            R.append((rv - i / 1e6, g, x.get('货类'), z))
    R.sort(key=lambda q: -q[0]); tot = sum(q[3][1] for q in R)
    for k, (_, g, ty, z) in enumerate(R):
        r = 6 + k; c.eq(ws, f'B{r}', g); c.eq(ws, f'C{r}', ty); ml = r2(z[1]) - r2(z[2]) - r2(z[3])
        for q, val in zip('EFGHIJKLMNO', (z[0], z[1], z[1] / tot if tot else 0, z[2], z[3], ml, ml / z[1] if abs(z[1]) > .004 else 0, r2(r2(z[1]) / z[0]) if z[0] else 0, z[4], z[5], z[6])):
            c.eq(ws, f'{q}{r}', val, f'{g} {q}', .0002 if q in 'GK' else .02)
    c.eq(ws, f'B{6 + len(R)}', '', '多出来的行')
    # 工资汇总
    ws = '工资汇总'; R = [x for x in W if x['ym'] == y * 100 + mo and al(v[9], x['co'])]
    for k, x in enumerate(R):
        r = 7 + k; c.eq(ws, f'B{r}', x['w'])
        for q, val in zip('EFGHIJKLMNOPQR', (x['底'], x['c'][1], x['c'][2], x['c'][3], x['奖'], x['保补'], x['补贴'], x['扣款'], x['应发'], x['个'], x['个税'], x['实发'], x['公'], x['总'])):
            c.eq(ws, f'{q}{r}', val, f"{x['w']} {q}")
    c.eq(ws, f'B{7 + len(R)}', '', '多出来的行'); wage_months(c, w, v[9], 10 + N_YG)
    # 首页
    ws = '首页'; g = lambda i, t: S[i, 1][t]
    for i in range(NC + 1):
        co = i if i < NC else None; q = 9 + i; k = [x for x in K if x['day'] and w.beg <= x['day'] <= w.end and al(co, x['co']) and x['t'] <= 2]
        cash = sum(x['sr'] for x in k) + sum(x['xj'] for x in X if w.beg <= x['day'] <= w.end and al(co, x['co'])) + sum(x['amt'] for x in m.M if x['k'] == AR and w.beg <= x['day'] <= w.end and al(co, x['co'])); rv, net = PL[0][1], PL[-1][1]
        for z, val in zip('CDEFGHIJKL', (g(i, '货币资金') + g(i, '平台待结算款'), cash, w.pl(co, rv, w.beg, w.end), w.pl(co, net, w.beg, w.end), w.pl(co, rv, w.y0, w.end), w.pl(co, net, w.y0, w.end), g(i, '预收账款（会员卡余额）'), g(i, '应收账款（会员欠款）'), g(i, '存货'), g(i, '应付账款'))):
            c.eq(ws, f'{z}{q}', val, f'首页 {z} {i}', .08)
    r = 15
    while c.v(ws, f'B{r}'):
        c.info = getattr(c, 'info', []) + [f"{c.v(ws, f'B{r}')}：{c.v(ws, f'E{r}')}"]; r += 1
    return c


ins2 = lambda d, a, b: d is not None and a <= d <= b
def comm(m, y):
    """这一行消费的提成（三个人）"""
    if not hasattr(m, '_cm'):
        m._cm = Co.Counter(); it = iter([z for z in m.com if z[2] != 3])
        for x in m.X:
            for p in x['t']:
                if p in m.staff:
                    d, q, k, a = next(it); assert d == x['day'] and q == p; m._cm[x['i']] += a
    return m._cm[y['i']]


def entry(c, m, dat):
    """录入本自动算的栏"""
    T = dat['表']; now = max(d for d, *_ in [(j[0],) for j in m.J if j[0]])
    def row(sh, i, k, want, tol=.011):
        c.eq(sh, f'{C[sh][k]}{T0 + i}', want, k, tol)
    for x in m.X:
        for k, val in (('应收', x['due']), ('收入', x['rev']), ('q', x['q']), ('xj', x['xj']), ('gz', x['gz'])):
            row(XF, x['i'], k, val)
        cs = []; it = [z for z in m.com if z[2] != 3]
    k = 0; L = [z for z in m.com if z[2] != 3]
    for x in m.X:
        for j, p in enumerate(x['t'], 1):
            if p in m.staff:
                row(XF, x['i'], f'提{j}', L[k][3]); k += 1
    for x in m.K:
        row(KK, x['i'], '到账', x['f']); row(KK, x['i'], 'a', x['a'])
    for x in m.W:
        for k, val in (('底', x['底']), ('项提', x['c'][1]), ('产提', x['c'][2]), ('卡提', x['c'][3]), ('奖', x['奖']), ('保补', x['保补']), ('应发', x['应发']), ('实发', x['实发']), ('总额', x['总']), ('业绩', x['业绩'])):
            row(GZ, x['i'], k, val)
    run = {a[1]: a[3] for a in dat['账户']}; far = dt.date(2099, 1, 1)
    bal_ = lambda n, t, k: sum(x[k] for x in m.K if x['v'] == n and (x['t'] in (2, 4)) == t) - sum(x['q'] for x in m.X if x['v'] == n and x['w'] in ((3, 7) if t else (2, 6)))
    seen = set()
    for i, x in enumerate(T[HY]):
        n = x.get('会员')
        if n and n not in seen and m.vip.get(n) is not None:
            seen.add(n); row(HY, i, '储额', bal_(n, False, 'f')); row(HY, i, '次额', bal_(n, True, 'f')); row(HY, i, '欠额', sum(z['qk'] for z in m.K if z['v'] == n) + sum(z['gz'] for z in m.X if z['v'] == n) - sum(z['amt'] for z in m.M if z['v'] == n and z['k'] == AR) + sum(z['ar'] for z in m.F if z['v'] == n))


def one(k, kind, out):
    if kind == 'few':                                                       # 清单故意只留几行：列不下的时候合计还是要对
        kit_v.N_ZM, view.N_HYD = 4, 3
    if kind == 'big':
        dat = demo.make(seed=11, start=D(2026, 1, 1), last=D(2027, 2, 24), per=1.4)
    else:
        dat = demo.make(hard=kind in ('hard', 'few'), nice=kind == 'nice')
    v = VIEWS_[k]; f = f'{out}/{kind}{k}/m.xlsx'; m = check.Model(dat); os.makedirs(os.path.dirname(f), exist_ok=True)
    t = time.time(); '--reuse' in sys.argv or book(f, dat, v, os.path.dirname(f)); build.report(False, None); bk = build.report.bk; c = check_view(f, dat, m, v, f'{kind}{k}', bk); entry(c, m, dat)
    print(f'{kind} 第 {k} 组：比了 {c.n} 个，不一样 {len(c.bad)} 个，{time.time() - t:.0f} 秒'); g = Co.Counter(x[1] for x in c.bad); g and print(' ', dict(g)); [print('  ', *x) for x in c.bad[:14]]; print('   ' + '｜'.join(c.info)[:420] if k == 0 or c.bad else ''); return len(c.bad)


if __name__ == '__main__':
    a = [x for x in sys.argv[1:] if not x.startswith('--')]; ks = [int(x) for x in a[2:]] or range(len(VIEWS_)); sys.exit(1 if sum(one(k, a[1], a[0]) for k in ks) else 0)
