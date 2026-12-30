"""逐格对数：python3 test.py <暂存夹> [nice|hard|big|max|few] [第几组 …] [--reuse]"""
import sys, os, datetime as dt, collections as Co, time
import openpyxl
from tkit import *
import demo, check, build, view, test2

D = dt.date; PA, PB, BUS, ELEC = demo.PA, demo.PB, demo.BUS, demo.ELEC
# 最后一栏给 test2：(科目余额表公司, 凭证公司, 矿山期间, 第几个矿, 从第几页印)
#    年   月   利润表 资产负债 经营 站点            平台对账(公司, 期间, 哪个平台)  应收应付(公司, 边)  对账单(公司, 单位, 边, 从, 到)                        工资  进销存          资金汇总          账户明细(第几个, 从, 到)                 折旧
VIEWS_ = [
    (None, None, None, None, None, (None, '本月'), (None, '本月', PA), (0, 1), (0, PA, 1, None, None), None, (0, '本月'), ('本月', None), (0, None, None), None, (None, 2, '本月', 0, 1)),
    (2026, 12, 0, 1, 1, (2, '本年累计'), (0, '本年累计', PB), (2, 2), (2, BUS[2][0], 1, D(2026, 11, 20), D(2027, 1, 25)), 0, (1, '本年累计'), ('本年累计', 1), (12, D(2026, 11, 20), D(2027, 1, 5)), 2, (2, 0, '本年累计', 1, 14)),
    (2027, 1, 2, 0, 0, (0, '本年累计'), (1, '本月', PB), (1, 1), (1, ELEC, 2, None, None), 1, (2, '本月'), ('本月', 0), (5, None, None), 0, (0, 1, '本年累计', 0, 2)),
]


def last_day(m):
    return max([x['day'] for L in (m.P, m.H, m.E, m.M, m.F) for x in L] + [w['end'] for w in m.W] + m.GX + [m.start])


def caps_of(dat):
    T = dat['表']; c = {k: len(T[k]) + 25 for k in T}; c['库'] = 3 * len(T[JH]) + 60; return c


def book(path, dat, v, tmp):
    T = dat['表']; co = [x[0] for x in dat['公司']]; nm = lambda i: '合计' if i is None else co[i]
    def pick(wb):
        def put(sh, a, x):
            wb[sh][a].value = x
        put('首页', 'C4', v[0]); put('首页', 'C5', v[1])
        for sh, i in (('利润表', 2), ('资产负债表', 3), ('经营分析', 4), ('工资汇总', 9), ('资产折旧', 13)):
            put(sh, 'B3', nm(v[i]))
        for sh, i in (('站点分析', 5), ('平台对账', 6)):
            put(sh, 'B3', nm(v[i][0])); put(sh, 'D3', v[i][1])
        put('平台对账', 'B28', v[6][2]); put('应收应付', 'B3', co[v[7][0]]); put('应收应付', 'D3', ('应收', '应付')[v[7][1] - 1]); z = v[8]; put('对账单', 'B3', co[z[0]]); put('对账单', 'E3', z[1]); put('对账单', 'H3', ('应收', '应付')[z[2] - 1]); put('对账单', 'J3', z[3]); put('对账单', 'J4', z[4])
        put('进销存', 'B3', co[v[10][0]]); put('进销存', 'E3', v[10][1]); put('资金汇总', 'B3', v[11][0]); put('资金汇总', 'D3', nm(v[11][1])); put('账户明细', 'B3', dat['账户'][v[12][0]][1]); put('账户明细', 'E3', v[12][1]); put('账户明细', 'F3', v[12][2]); [put(*k, x) for k, x in test2.picks(v[14], co, dat).items()]
    os.makedirs(tmp, exist_ok=True); os.environ['CW_TMP'] = tmp; build._merged(path, lambda wb: demo.write(wb, dat), pick, {k: len(T[k]) + 5 for k in T}, caps_of(dat))


def check_view(path, dat, m, v, tag, bk):
    wb = openpyxl.load_workbook(path, data_only=True) if isinstance(path, str) else path; c = Cmp(wb, tag); L = last_day(m); y = v[0] or L.year; mo = v[1] or (L.month if y == L.year else 12); w = View(m, y, mo); al = lambda i, co: i is None or i == co; ins = lambda d, a, b: d is not None and a <= d <= b; P, H, E, M = m.P, m.H, m.E, m.M; div = lambda a, b: a / b if abs(b) > .004 else 0
    def extra(w, co, day):
        o = Co.Counter()
        for k in ([co] if co is not None else range(NC)):
            for u, x in w.party(k, 1, day).items():
                x = r2(x); o['应收账款'] += max(0, x); o['预收账款（客户预存）'] += max(0, -x)
        b = lambda k: r2(w.bal(co, k, day)); return {'应收账款': r2(o['应收账款']), '预收账款（客户预存）': r2(o['预收账款（客户预存）']), '平台钱包': b(PLAT), '预收套餐款': -b(CARD), '用户押金': -b(DEP_)}
    S = balance_sheet(c, w, v[3], bk, extra); income(c, w, v[2], bk)
    biz = [('换', [(x['day'], x['a'], x['co'], x['amt']) for x in H if x['a']]), ('费', [(x['day'], x['a'], x['co'], -x['amt']) for x in E if x['a']])]; biz = [(t[2], q[1]) for t, q in zip(bk.biz, biz)]; funds(c, w, v[11][1], v[11][0], biz)
    a = v[12]; acc = dat['账户'][a[0]][1]; rows = [(z['day'], z['sr'], z['zc_']) for z in M if z['a'] == acc] + [(z['day'], z['zc_'], z['sr']) for z in M if z['k'] == XFER and z['o'] == acc] + [(d, max(0, q), max(0, -q)) for _, q_ in biz for d, x, _, q in q_ if x == acc and q]
    lo = max(m.start, a[1] or w.beg); account(c, w, acc, lo, a[2] or max(w.end, lo), rows); stock(c, w, v[10][0], v[10][1], [10, 21, 20]); party(c, w, '应收应付', v[7][0], v[7][1]); assets(c, w, v[13])
    # 经营分析
    ws = '经营分析'
    def an(r, who, a, b, skip=False):
        f = lambda T, k: sum(x[k] for x in T if a <= x['day'] <= b and al(who, x['co'])); pl = lambda d: w.pl(who, d, a, b); ci, du = f(P, 'ci') + f(H, 'ci'), f(P, 'du') + f(H, 'du'); inc = pl(31) + pl(32) + pl(33); q = lambda n: n / inc if abs(inc) > .004 else 0; ml = inc - sum(pl(z) for z in (34, 35, 36, 37, 46, 47, 48, 49)); net = ml - sum(pl(z) for z in (38, 39, 40, 41, 44, 45)) + pl(42) + pl(43)
        for z, val in zip('BCDEFGHIJKLMNOPQR', (inc, pl(31), pl(32), pl(33), ci, du, r2((pl(31) + pl(32)) / ci) if ci else 0, pl(34), q(pl(34)), pl(47), pl(36), pl(46), pl(35) + pl(48) + pl(49) + pl(37), q(ml), net, q(net), -w.bal(who, DEP_, b))):
            c.eq(ws, f'{z}{r}', 0 if skip else val, f'{z} {r}', .0002 if z in 'JOQ' else .06)
    for k in range(1, 13):
        an(4 + k, v[4], *w.month(k), k > mo)
    an(17, v[4], w.y0, w.end)
    for i in range(NC + 1):
        an(21 + i, i if i < NC else None, w.beg, w.end); an(28 + i, i if i < NC else None, w.y0, w.end)
    # 站点分析
    ws = '站点分析'; sel, per = v[5]; a_, b_ = w.span(per); R = []; days = max(1, (min(w.end, max(L, w.beg)) - max(m.start, a_)).days + 1); pk = [sum(-j[3] for j in m.J if j[1] == k and j[2] == 32 and j[4] == '套' and a_ <= j[0] <= b_) for k in range(NC)]; un = [sum(x['ci'] for x in P if x['co'] == k and x['ty'] == 6 and x['zn'] is not None and ins(x['day'], a_, b_)) for k in range(NC)]
    dep = lambda n, A: sum(q for ym, q in A['mon'].items() if A['zd'] == n and a_ <= D(ym // 100, ym % 100, 28) <= b_); used = {i for i, x in enumerate(dat['表'][JH])}; JT_ = dat['表'][JH]
    for i, st in enumerate(dat['站点']):
        n = st[0]; k = m.co.index(st[1])
        if not al(sel, k):
            continue
        f = lambda T, q, g=lambda x: True: sum(x[q] for x in T if x['zn'] == i and ins(x['day'], a_, b_) and g(x)); ci = f(P, 'ci') + f(H, 'ci'); sr = f(P, 'e', lambda x: x['ty'] in (1, 5)) + f(H, 'amt'); ft = r2(pk[k] * f(P, 'ci', lambda x: x['ty'] == 6) / un[k]) if un[k] else 0; el, ld = f(E, 'amt', lambda x: x['g'] == 34), f(E, 'amt', lambda x: x['g'] == 47); qt = f(E, 'amt', lambda x: x['g'] not in (34, 47)); fee = f(P, 'fee'); pj = sum(x['c'] for x in m.S if x['t'] == 20 and x['i'] is not None and ins(x['day'], a_, b_) and JT_[x['i']].get('类型') in ('领用', '盘点') and JT_[x['i']].get('站点') == n) + sum(dep(n, A) for A in m.A)
        du, ds = f(P, 'du') + f(H, 'du'), f(E, 'du'); z = [ci, r2(ci / days, 1), du, sr, ft, sr + ft, ds, (ds - du) / ds if du > 0 and ds > 0 else 0, el, ld, qt, fee, pj]; net = sr + ft - el - ld - qt - fee - pj
        if any(abs(q) > .004 for q in z):
            R.append((sr + ft - i / 1e6, n, k, z + [net, div(net, sr + ft)]))
    R.sort(key=lambda q: -q[0])
    for j, (_, n, k, z) in enumerate(R):
        r = 6 + j; c.eq(ws, f'B{r}', n); c.eq(ws, f'C{r}', m.co[k])
        for q, val in zip('DEFGHIJKLMNOPQR', z):
            c.eq(ws, f'{q}{r}', val, f'{n} {q}', .0002 if q in 'KR' else .02)
    c.eq(ws, f'B{6 + len(R)}', '', '多出来的行'); T_ = [sum(q[3][j] for q in R) for j in range(15)]; T_[1] = r2(T_[0] / days, 1); T_[14] = div(T_[13], T_[5])
    for q, j in zip('DEFGHIJLMNOPQR', (0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13, 14)):
        c.eq(ws, f'{q}5', T_[j], f'合计 {q}', .0002 if q == 'R' else .05)
    # 平台对账
    ws = '平台对账'; sel, per, who = v[6]; a_, b_ = w.span(per); plats = [x for x in dat['单位'] if x[1] == '平台']
    def plat(u, a, b):
        p = [x for x in P if x['u'] == u and al(sel, x['co'])]; f = lambda k, g=lambda x: True: sum(x[k] for x in p if ins(x['day'], a, b) and g(x)); lst = [z for (k, n), q in m.AR_.items() if n == u and al(sel, k) for z in q]; net = f('net'); paid = sum(x['amt'] for x in M if x['k'] == AR and x['u'] == u and al(sel, x['co']) and ins(x['day'], a, b)); op = sum(z[1] for z in lst if z[0] is None or z[0] < a); ed = sum(z[1] for z in lst if z[0] is None or z[0] <= b); je, yj, fee = f('e'), f('e', lambda x: x['ty'] in (3, 4)), f('fee')
        return dict(B=op, C=je, D=yj, E=fee, F=div(fee, je - yj), G=net, H=ed - op - net + paid, I=paid, J=ed, ci=f('ci'), du=f('du'), p=p)
    tot = Co.Counter()
    for j, (u, _, _, ts) in enumerate(plats):
        r = 6 + j; z = plat(u, a_, b_); c.eq(ws, f'A{r}', u); J = r2(z['J']); late = max(0, r2(J - sum(x['net'] for x in z['p'] if min(w.end, L) - dt.timedelta(ts) < x['day'] <= w.end))); ld = max([x['day'] for x in M if x['k'] == AR and x['u'] == u and al(sel, x['co']) and x['day'] <= w.end], default=None)
        for q in 'BCDEFGHIJ':
            c.eq(ws, f'{q}{r}', z[q], f'{u} {q}', .0002 if q == 'F' else .02); tot[q] += z[q]
        c.eq(ws, f'K{r}', ts); c.eq(ws, f'L{r}', late, f'{u} 该到没到', .02); tot['L'] += late; c.eq(ws, f'M{r}', ld or '没有'); c.text(ws, f'N{r}', '※ 该到没到' if late > .004 else '※ 多到了' if J < -.004 else '✔' if J < .005 else '○', u)
    for q in 'BCDEGHIJL':
        c.eq(ws, f'{q}5', tot[q], f'合计 {q}', .05)
    for k in range(1, 14):
        z = plat(who, *(w.month(k) if k < 13 else (w.y0, w.end)))
        for q, key in zip('BCDEFGHIJKL', ('B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'ci', 'du')):
            c.eq(ws, f'{q}{29 + k}', 0 if mo < k < 13 else z[key], f'{who} {k}月 {q}', .0002 if q == 'F' else .03)
    # 对账单
    ws = '对账单'; k, u, sd, a_, b_ = v[8]; a_, b_ = a_ or max(m.start, w.y0), b_ or w.end; lst = (m.AR_ if sd == 1 else m.AP)[k, u]; bal = r2(sum(z[1] for z in lst if z[0] is None or z[0] < a_)); c.eq(ws, 'I6', bal, '期初'); ev = sorted((z[0], r2(z[1]) if z[2] == 0 else 0, 0 if z[2] == 0 else r2(-z[1])) for z in lst if z[0] and a_ <= z[0] <= b_ and r2(z[1])); got = []; r = 7
    c.eq(ws, 'G6', sum(z[1] for z in ev), '增加合计', .03); c.eq(ws, 'H6', sum(z[2] for z in ev), '减少合计', .03)
    while c.v(ws, f'A{r}') not in (None, '') and r < 7 + view.N_DZ:
        g = (c.v(ws, f'B{r}'), r2(N(c.v(ws, f'G{r}'))), r2(N(c.v(ws, f'H{r}')))); bal += g[1] - g[2]; c.eq(ws, f'I{r}', bal, '余额', .02); (g[1] or g[2]) and got.append(g); r += 1
    c.n += len(ev)
    if short(got, ev, view.N_DZ):
        c.bad.append((c.tag, ws, 'A7', u, len(got), len(ev), sorted(set(got) - set(ev))[:2], sorted(set(ev) - set(got))[:2]))
    # 工资汇总
    ws = '工资汇总'; R = [x for x in m.W if x['ym'] == y * 100 + mo and al(v[9], x['co'])]
    for j, x in enumerate(R):
        r = 7 + j; c.eq(ws, f'B{r}', x['w'])
        for q, val in zip('EFGHIJKLMN', (x['底'], x['计件'], x['补贴'], x['扣款'], x['应发'], x['个'], x['个税'], x['实发'], x['公'], x['总'])):
            c.eq(ws, f'{q}{r}', val, f"{x['w']} {q}")
    c.eq(ws, f'B{7 + len(R)}', '', '多出来的行'); wage_months(c, w, v[9], 10 + N_YG)
    test2.check_new(c, w, m, dat, v[14], y, mo)
    # 首页
    ws = '首页'; g = lambda i, t: S[i, 1][t]; rv, net = PL[0][1], PL[-1][1]
    for i in range(NC + 1):
        co = i if i < NC else None; ci = sum(x['ci'] for T in (P, H) for x in T if w.beg <= x['day'] <= w.end and al(co, x['co']))
        for z, val in zip('CDEFGHIJKL', (g(i, '货币资金'), ci, w.pl(co, rv, w.beg, w.end), w.pl(co, net, w.beg, w.end), w.pl(co, rv, w.y0, w.end), w.pl(co, net, w.y0, w.end), g(i, '应收账款'), g(i, '应付账款'), g(i, '用户押金'), g(i, '预收套餐款'))):
            c.eq(ws, f'{z}{9 + i}', val, f'首页 {z} {i}', .08)
    r = 15
    while c.v(ws, f'B{r}'):
        c.info = getattr(c, 'info', []) + [f"{c.v(ws, f'B{r}')}：{c.v(ws, f'E{r}')}"]; r += 1
    return c


def entry(c, m, dat):
    """录入本自动算的栏"""
    def row(sh, i, k, want, tol=.011):
        c.eq(sh, f'{C[sh][k]}{T0 + i}', want, k, tol)
    for i, x in m.PX.items():
        for k, val in (('次', x['ci']), ('度', x['du']), ('额', x['e']), ('费', x['fee']), ('结', x['net'])):
            row(PT, i, k, val)
        x['ty'] < 7 and row(PT, i, '型', SF[x['ty'] - 1]); x['day'] and row(PT, i, '日期', x['day'])
    for x in m.H:
        row(HD, x['i'], '用价', x['p']); row(HD, x['i'], '金额', x['amt'])
    for x in m.W:
        for k, val in (('底', x['底']), ('应发', x['应发']), ('实发', x['实发']), ('总额', x['总'])):
            row(GZ, x['i'], k, val)
    op = {a[1]: a[3] for a in dat['账户']}
    for x in m.M:
        row(ZJ, x['i'], '余额', op[x['a']] + sum(z[1] for z in m.cash[x['a']] if (z[3] <= x['i'] if z[2] in 'MX' else z[0] <= x['day'])))


def one(k, kind, out):
    if kind == 'few':                                                       # 清单故意只留几行：列不下的时候合计还是要对
        test2.pz.NV = 10
        kit_v.N_ZM, view.N_DZ = 4, 5
    dat = demo.make(seed=11, start=D(2026, 1, 1), last=D(2027, 2, 24), per=12 if kind == 'max' else 1.4) if kind in ('big', 'max') else demo.make(hard=kind in ('hard', 'few'), nice=kind == 'nice')
    v = VIEWS_[k]; f = f'{out}/{kind}{k}/m.xlsx'; m = check.Model(dat); os.makedirs(os.path.dirname(f), exist_ok=True)
    t = time.time(); '--reuse' in sys.argv or book(f, dat, v, os.path.dirname(f)); build.report(False, None); bk = build.report.bk; c = check_view(f, dat, m, v, f'{kind}{k}', bk); entry(c, m, dat)
    print(f'{kind} 第 {k} 组：比了 {c.n} 个，不一样 {len(c.bad)} 个，{time.time() - t:.0f} 秒'); g = Co.Counter(x[1] for x in c.bad); g and print(' ', dict(g)); [print('  ', *x) for x in c.bad[:14]]; print('   ' + '｜'.join(c.info)[:420] if k == 0 or c.bad else ''); return len(c.bad)


if __name__ == '__main__':
    a = [x for x in sys.argv[1:] if not x.startswith('--')]; ks = [int(x) for x in a[2:]] or range(len(VIEWS_)); sys.exit(1 if sum(one(k, a[1], a[0]) for k in ks) else 0)
