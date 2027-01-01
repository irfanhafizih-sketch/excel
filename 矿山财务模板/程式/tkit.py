"""对数：把算好的活页簿（或开着的 LibreOffice 文件）每一格跟 km.Model 独立算的比。标准几张都在这里；行业的表在 model.compare(c, w, m, sel)。"""
import datetime as dt, collections as Co, calendar
from lay import *
from km import r2, N, YM, eom, nil
import kit_v, pz

as_day = lambda x: x.date() if isinstance(x, dt.datetime) else dt.date(1899, 12, 30) + dt.timedelta(int(x)) if isinstance(x, (int, float)) and x > 20000 else x
NAMES = {k: (c, n) for k, c, n in KMB}


class Cmp:
    def __init__(s, wb, tag=''):
        s.wb, s.tag, s.n, s.bad = wb, tag, 0, []

    def v(s, sh, a):
        x = s.wb[sh][a].value; return x.date() if isinstance(x, dt.datetime) else x

    def eq(s, sh, a, want, what='', tol=.011):
        got = s.v(sh, a); s.n += 1
        if isinstance(want, dt.date):
            ok = as_day(got) == want
        elif isinstance(want, (int, float)) and not isinstance(want, bool):
            ok = abs(N(got) - want) <= tol and not (isinstance(got, str) and got not in ('', '-'))
        else:
            ok = (got or '') == (want or '') or (got in (None, '', 0) and want in (None, '', 0))
        ok or s.bad.append((s.tag, sh, a, what, got, want)); return ok

    def text(s, sh, a, head, what=''):
        got = str(s.v(sh, a) or ''); s.n += 1; got.startswith(head) or s.bad.append((s.tag, sh, a, what, got, head + '…'))


class View:
    """看哪一年哪一月"""
    def __init__(s, m, y, mo):
        s.m, s.y, s.mo = m, y, mo; s.end = eom(y, mo); s.beg = dt.date(y, mo, 1); s.y0 = dt.date(y, 1, 1); s.prev = s.y0 - dt.timedelta(1)

    def bal(s, k, day=None):
        return s.m.bal(k, day or s.end)

    def flow(s, k, a, b, ob=0):
        return s.m.flow(k, a, b, ob)

    def month(s, k):
        return dt.date(s.y, k, 1), eom(s.y, k)

    def span(s, p):
        return (s.beg if p == '本月' else s.y0), s.end

    def pl(s, d, a, b, ob=0):
        """利润表一行（d＝一个码，或 ['+31', '-34'…]），收入费用都是正数"""
        one = lambda k: s.flow(k, a, b, ob) * (-1 if k in INC else 1); return one(d) if isinstance(d, int) else sum((1 if x[0] == '+' else -1) * r2(one(int(x[1:]))) for x in d)

    def party(s, i, day):
        """每个单位折本位币（外币的含月底调汇）"""
        o = {u: s.m.worth((i, u), day) if s.m.ucy[u] else r2(sum(z[3] for z in L if z[0] is None or z[0] <= day)) for u, L in s.m.P[i].items()}; o['（单位没登记）'] = r2(sum(z[3] for z in s.m.lost[i] if z[0] is None or z[0] <= day)); return o

    def orig(s, i, day):
        o = {u: r2(sum(z[1] for z in L if z[0] is None or z[0] <= day)) for u, L in s.m.P[i].items()}; o['（单位没登记）'] = r2(sum(z[1] for z in s.m.lost[i] if z[0] is None or z[0] <= day)); return o

    def rev(s, a, b, on):
        """a～b 之间的月底调汇（那一户的差：资产多了、负债多了都是正数）"""
        return r2(sum(d for e, k, q, sg, d in s.m.rv if a <= e <= b and on(k)))


def balance_items(w, day):
    b = lambda k: r2(w.bal(k, day)); x = Co.Counter(); x['货币资金'] = sum(b(k) for k in CASHES)
    for i, z in SIDES.items():
        P = w.party(i, day).values()
        if z.get('neg'):
            x[z['pos']] += sum(v for v in P if v > 0); x[z['neg']] += -sum(v for v in P if v < 0)
        else:
            x[z['pos']] += sum(P)
    if STOCK:
        x['存货'] = b(STK)
    if WIPS:
        x['在产品（加工中）'] = b(WIP)
    for z in XBS:
        x[z['t']] = z['s'] * b(z['k'])
    o1, o2, tx = b(OR_), b(OP_), b(TX); x['固定资产原价'], x['减：累计折旧'], x['长期待摊费用'] = b(FA), -b(AD), b(LT); x['无形资产'] = b(IA)
    x['其他应收款'] = max(0, o1) + max(0, o2); x['其他应付款'] = max(0, -o1) + max(0, -o2); x['其他流动资产（预缴税费）'], x['应交税费'] = max(0, tx), max(0, -tx); x['短期借款'], x['应付职工薪酬'], x['长期借款'], x['实收资本'] = -b(SB), -b(WG), -b(LB_), -b(CAP_)
    x['未分配利润'] = sum(j[2] for j in w.m.J if j[0] is None) - sum(w.bal(k, day) for k in PLC) - b(DIV)
    for t in ASSETS_ + LIABS:
        if t in SUMS_:
            x[t] = r2(eval(SUMS_[t](lambda q: f'({r2(x[q])!r})')))
    return x


def balance_sheet(c, w):
    ws = '资产负债表'; X = [balance_items(w, d) for d in (w.end, w.prev)]; L = 4 + max(len(ASSETS_), len(LIABS))
    for items, cols in ((ASSETS_, 'ABC'), (LIABS, 'DEF')):
        for k, t in enumerate(items):
            r = L if k == len(items) - 1 else 5 + k; c.eq(ws, f'{cols[0]}{r}', t); c.eq(ws, f'{cols[1]}{r}', X[0][t], t + ' 期末', .021); c.eq(ws, f'{cols[2]}{r}', X[1][t], t + ' 年初', .021)
    c.text(ws, f'A{L + 1}', '✔ 期末平衡　✔ 年初平衡'); return X


def income(c, w):
    ws = '利润表'
    for k, (t, d, _) in enumerate(PL):
        r = 5 + k; c.eq(ws, f'B{r}', w.pl(d, w.beg, w.end), t + ' 本月', .06); c.eq(ws, f'C{r}', w.pl(d, w.y0, w.end), t + ' 本年', .06)
        for m in range(1, 13):
            c.eq(ws, f'{CL(4 + m)}{r}', w.pl(d, *w.month(m)) if m <= w.mo else 0, f'{t} {m}月', .06)
    c.text(ws, f'A{5 + len(PL) + 2}', '✔')


def objects(c, w, bk, per, one, more=None):
    """对象损益：每个对象一行＋公共＋合计；选一个看 12 个月"""
    m, O = w.m, bk.objrow; ws, at = O['sheet'], O['at']; a, b = w.span(per); rest = [k for k in PLC if k not in REV + COST + [C_SELL, C_ADM]]
    def row(ob):
        v = {k: r2(w.pl(k, a, b, ob)) for k in PLC}; inc = r2(sum(v[k] for k in REV)); v['收'] = inc; v['毛'] = r2(inc - sum(v[k] for k in COST)); v['率'] = v['毛'] / inc if inc else 0; v['他'] = r2(sum(v[k] * (-1 if k in INC else 1) for k in rest)); v['利'] = r2(v['毛'] - v[C_SELL] - v[C_ADM] - v['他']); return v
    tot, pub, R = row(0), row(None), [(n, row(o)) for n, o in enumerate(m.obs)]; inc = r2(sum(v['收'] for _, v in R)); fen = m.par.get('分摊') == FEN[0]
    for n, v in R:
        v['摊'] = r2(-pub['利'] * v['收'] / inc) if fen and inc else 0; v['净'] = r2(v['利'] - v['摊'])
        for i, x in enumerate(more(m.obs[n], a, b) if more else ()):
            v['加', i] = x
    extra = [k for k in at if isinstance(k, tuple)]; R = [z for z in R if any(abs(z[1][k]) > .004 for k in list(PLC) + extra)]; R.sort(key=lambda z: -(z[1]['收'] + (z[1]['收'] - sum(z[1][k] for k in COST)) / 1e4 - (z[0] + 1) / 1e6)); s = r2(sum(v['摊'] for _, v in R)); pub['摊'], pub['净'] = -s, r2(pub['利'] + s); tot['摊'], tot['净'] = 0, tot['利']
    for r, nm, v in [(O['a'] + i, m.obs[n], v) for i, (n, v) in enumerate(R)] + [(O['pub'], None, pub), (O['tot'], None, tot)]:
        nm and c.eq(ws, f'A{r}', nm)
        for k, q in at.items():
            k in v and c.eq(ws, f'{q}{r}', v[k], f'{nm or r} {k}', .0002 if k == '率' else .06)
    len(R) < N_OB and c.eq(ws, f'A{O["a"] + len(R)}', '', '多出来的行'); c.text(ws, bk.obj_ok.split('!')[1].replace('$', ''), '✔')
    for t, d, _ in PL:
        r = bk.objone[t]
        for k in range(1, 13):
            c.eq(ws, f'{CL(2 + k)}{r}', w.pl(d, *w.month(k), one) if one and k <= w.mo else 0, f'{one} {t} {k}月', .06)
        c.eq(ws, f'B{r}', w.pl(d, w.y0, w.end, one) if one else 0, f'{one} {t} 本年', .06)


def funds(c, w, bk, per):
    """第一段每个账户自己的币种，第二、三段折本位币"""
    m, ws = w.m, '资金汇总'; a, b = w.span(per); F0 = bk.fund; out = {x[2] for x in bk.biz if len(x) > 3 and x[3] == '支'}; recs = [(d, x, o, v, 'B', None, nm) for d, x, o, nm, v in m.biz_]; LOST = '没登记的类别、转账没选对方'
    for z in m.M:
        recs.append((z['day'], z['a'], z['ys'] - z['yz'], z['amt'], {None: 1, 0: 1, 1: 2, 2: 3}[z['sx']], z, '转' if z['o'] else LOST if not z['cat'] or z['k'] == XFER else z['cat'])); z['o'] and recs.append((z['day'], z['o'], z['cz'], -z['jb'], 4, z, None))
    def line(r, on, a, b, op, base, skip=False, rv=0):
        F = Co.Counter(); g = 3 if base else 2; F['B'] = op + sum(q[g] for q in recs if on(q[1]) and q[0] < a)
        for q in recs:
            (d, x), v, sx, z, nm = q[:2], q[g], *q[4:]
            if not (on(x) and a <= d <= b):
                continue
            if sx == 'B':
                F['D' if nm in out else 'C'] += -v if nm in out else v
            elif sx == 4:
                F['H'] += max(0, v); F['I'] += max(0, -v)
            else:
                p, s = {1: 'CD', 2: 'FG', 3: 'HI'}[sx]; F[p] += z['sr' if base else 'ys']; F[s] += z['zc' if base else 'yz']
        F['E'] = F['C'] - F['D']; F['J'] = F['B'] + F['E'] + F['F'] - F['G'] + F['H'] - F['I'] + rv
        if base: F['K'] = rv
        for q in 'BCDEFGHIJ' + 'K' * base:
            c.eq(ws, f'{q}{r}', 0 if skip else F[q], f'第{r}行 {q}', .02)
        return F
    val = lambda n, day: m.worth(('账', n), day) if m.acc[n]['cy'] else r2(m.acc[n]['op'] + sum(q[3] for q in recs if q[1] == n and q[0] <= day)); T = [0, 0]; day0 = a - dt.timedelta(1)
    for i, n in enumerate(m.accs):
        r = F0['a'] + i; q = m.acc[n]; c.eq(ws, f'A{r}', n); line(r, lambda x: x == n, a, b, q['oy'], False); c.eq(ws, f'K{r}', m.cyn(q['cy'])); c.eq(ws, f'L{r}', m.rate(q['cy'], w.end), n + ' 汇率')
        for j, (x, d) in enumerate((('M', day0), ('N', w.end))):
            v = val(n, d); T[j] += v; c.eq(ws, f'{x}{r}', v, n + ' 折')
    c.eq(ws, f'A{F0["a"] + len(m.accs)}', ''); c.eq(ws, f'M{F0["tot"]}', T[0], '期初合计', .05); c.eq(ws, f'N{F0["tot"]}', T[1], '期末合计', .05); allop = sum(x['op'] for x in m.acc.values()); cash = lambda k: k[0] == '账'; r0 = w.rev(dt.date(1900, 1, 1), w.prev, cash)
    for k in range(1, 13):
        x, y = w.month(k); line(F0['m'] + k - 1, lambda x: True, x, y, allop + w.rev(dt.date(1900, 1, 1), x - dt.timedelta(1), cash), True, k > w.mo, w.rev(x, y, cash))
    by = Co.Counter(); seen = Co.Counter(); r = F0['cat']; HH, TH = '换汇的差额', '月底调汇（外币账户的汇率变动）'
    for d, x, _, v, sx, z, nm in recs:
        if a <= d <= b:
            by[HH if sx == 4 or nm == '转' else nm] += v
    by[TH] = w.rev(a, b, cash)
    while r < F0['end']:
        t = c.v(ws, f'A{r}')
        if t:
            c.eq(ws, f'C{r}', r2(by[t]), f'类别 {t}'); seen[t] += 1
        r += 1
    [c.bad.append((c.tag, ws, '三', '没列出来的类别', nm, v)) for nm, v in by.items() if abs(v) > .004 and not seen[nm]]; c.text(ws, f'D{F0["end"]}', '✔'); c.text(ws, 'F3', '✔')


def short(got, want, n, day=lambda x: x[0]):
    """清单跟该有的不一样＝True。超过 n 笔的只列最早的 n 笔：天数要对，每一笔都要是真的"""
    return len(got) != min(n, len(want)) or [day(x) for x in got] != sorted(map(day, want))[:n] or bool(Co.Counter(got) - Co.Counter(want))


def account(c, w, acc, a, b):
    ws, m = '账户明细', w.m; a = max(m.start, a or w.beg); b = b or max(w.end, a); rows = [(z['day'], z['ys'] - z['yz'], z['amt']) for z in m.M if z['a'] == acc] + [(z['day'], z['cz'], -z['jb']) for z in m.M if z['o'] == acc] + [(d, o, v) for d, x, o, nm, v in m.biz_ if x == acc]
    bal = m.acc[acc]['oy'] + sum(z[1] for z in rows if z[0] < a); L = sorted([x for x in rows if a <= x[0] <= b], key=lambda x: x[0]); c.eq(ws, 'H6', bal, '期初'); got = []; r = 7; g = lambda q: N(c.v(ws, f'{q}{r}')); c.text(ws, 'F5', f'收入（{m.cyn(m.acc[acc]["cy"])}）')
    while c.v(ws, f'A{r}') not in (None, ''):
        got.append((as_day(c.v(ws, f'B{r}')), r2(g('F') - g('G')), r2(g('I') - g('J')))); bal += g('F') - g('G'); c.eq(ws, f'H{r}', bal, '余额'); r += 1
    want = [(d, r2(o), r2(v)) for d, o, v in L]; c.n += len(want)
    if short(got, want, N_ZM):
        c.bad.append((c.tag, ws, 'A7', f'{acc} 明细', len(got), len(want), list(Co.Counter(want) - Co.Counter(got))[:3], list(Co.Counter(got) - Co.Counter(want))[:3]))
    r = 6; c.eq(ws, 'F6', g('G') + sum(x[1] for x in want), '收入减支出合计', .02); c.eq(ws, 'I6', g('J') + sum(x[2] for x in want), '折本位币合计', .02)


OUT_ = {'费用登记付的钱'}


def stock(c, w, bk, per, wh):
    ws, m = '进销存', w.m; a, b = w.span(per); G = bk.stk['G']; W = 3 + 2 * len(G) + 3; k = -1; low = 0
    for g in m.items:
        X = [z for z in m.G if z['g'] == g and z['t'] != 10 and (z['day'] is None or z['day'] <= b)]; O = [z for z in m.SO if z['g'] == g and z['day'] <= b and (wh is None or z['w'] == wh)]; i1, i2 = (lambda z: wh is None or z['w1'] == wh), (lambda z: z['t'] == 6 and (wh is None or z['w2'] == wh))
        sg = {1: 1, 2: 1, 3: -1, 4: -1, 5: 1, 6: -1, 7: 0, 8: -1, 9: 1}; every = sum(sg[z['t']] * z['n'] for z in X) + sum(z['n'] for z in X if z['t'] == 6) - sum(z['n'] for z in m.SO if z['g'] == g and z['day'] <= b); lo_ = N(m.items[g].get('货低')); low += lo_ > 0 and r2(lo_ - every, 4) > 0
        if not (any(i1(z) or i2(z) for z in X) or O):
            continue
        k += 1; r = 7 + k; S = lambda L, f: sum(f(z) for z in L); bef = lambda L: [z for z in L if z['day'] is None or z['day'] < a]; now = lambda L: [z for z in L if z['day'] is not None and z['day'] >= a]; P = [z for z in X if i1(z)]; Q = [z for z in X if i2(z)]; iv = lambda z: -z['yk'] if z['t'] == 6 else z['je'] + z['fe'] + z['lz'] - z['cx']; t = lambda *k: [z for z in now(P) if z['t'] in k]
        v = {'op': (S(bef(P), lambda z: sg[z['t']] * z['n']) + S(bef(Q), lambda z: z['n']) - S(bef(O), lambda z: z['n']), S(bef(P), iv) + S(bef(Q), lambda z: z['yk'] + z['fe'] - z['cx']) - S(bef(O), lambda z: z['c'])), 'in': (S(t(2), lambda z: z['n']) - S(t(3), lambda z: z['n']), S(t(2, 3), lambda z: z['je'] + z['fe'])), 'mk': (S(t(9), lambda z: z['n']), S(t(9), lambda z: z['fe'] + z['lz'])),
             'ti': (S(now(Q), lambda z: z['n']), S(now(Q), lambda z: z['yk'] + z['fe'])), 'to': (S(t(6), lambda z: z['n']), S(t(6), lambda z: z['yk'])), 'use': (S(t(4, 8), lambda z: z['n']), S(t(4, 8), lambda z: z['cx'])), 'sell': (S(now(O), lambda z: z['n']), S(now(O), lambda z: z['c'])), 'adj': (S(t(5), lambda z: z['n']), -S(t(2, 3, 5, 7, 9), lambda z: z['cx']) - S(now(Q), lambda z: z['cx']))}
        c.eq(ws, f'A{r}', g); q = e = 0
        for i, z in enumerate(G[:-1]):
            s = -1 if z in ('use', 'sell', 'to') else 1; q += s * v[z][0]; e += s * v[z][1]; c.eq(ws, f'{CL(4 + 2 * i)}{r}', v[z][0], f'{g} {z} 数'); c.eq(ws, f'{CL(5 + 2 * i)}{r}', v[z][1], f'{g} {z} 额', .02)
        c.eq(ws, f'{CL(W - 4)}{r}', q, g + ' 期末数'); c.eq(ws, f'{CL(W - 3)}{r}', e, g + ' 期末额', .02); c.eq(ws, f'{CL(W - 2)}{r}', 0 if q <= .00001 else e / q, g + ' 均价', .02)
    c.eq(ws, f'A{8 + k}', '', '多出来的行'); wh is None and c.eq(ws, f'{CL(W - 3)}6', w.bal(STK), '期末额合计', .05); return low


def party(c, w, i):
    m, name = w.m, '应收应付'; R = []; p0, p1, v1 = w.orig(i, w.prev), w.orig(i, w.end), w.party(i, w.end); units = m.units + ['（单位没登记）']; T = 0
    for n, u in enumerate(units, 1):
        L = m.P[i].get(u, []) if u != units[-1] else m.lost[i]; up = lambda a, b, f: sum((-v if f else v) for d, v, g, _ in L if d and a <= d <= b and g == f); x0, x1 = p0.get(u, 0), p1.get(u, 0); inc = r2(up(w.y0, w.end, 0)); pay = r2(x0 + inc - x1); mi, mp = r2(up(w.beg, w.end, 0)), r2(up(w.beg, w.end, 1))
        if not (x0 or x1 or inc or pay):
            continue
        rec = lambda k: 0 if x1 <= 0 else sum(v for d, v, g, _ in L if d and g == 0 and w.end - dt.timedelta(k) < d <= w.end); a3 = r2(max(0, min(x1, rec(30)))); a6 = r2(max(0, min(x1, rec(60)) - a3)); a9 = r2(max(0, min(x1, rec(90)) - a3 - a6)); q = N(m.unit[u].get('单期')) if u in m.unit else 0; late = r2(max(0, x1 - max(0, rec(q)))) if i == 1 and q > 0 and x1 > 0 else 0; z = r2(v1.get(u, 0)); T += z
        R.append((z - (n if u != units[-1] else N_DW + 1) / 1e6, u, [x0, inc, pay, x1, mi, mp, a3, a6, a9, r2(max(0, x1) - a3 - a6 - a9), late, z]))
    R.sort(key=lambda z: -z[0])
    for k, (_, u, v) in enumerate(R):
        c.eq(name, f'B{6 + k}', u); c.eq(name, f'C{6 + k}', m.cyn(m.ucy.get(u, 0)))
        for q, x in zip('DEFGHIJKLMNO', v):
            c.eq(name, f'{q}{6 + k}', x, f'{u} {q}')
    c.eq(name, f'B{6 + len(R)}', '', '多出来的行'); c.eq(name, 'O5', T, '折本位币合计', .05); return R


def big_money(x):
    """金额大写（照念法写，跟表格的公式没关系）"""
    c = int(round(abs(x) * 100)); D_, U = '零壹贰叁肆伍陆柒捌玖', ['', '拾', '佰', '仟']; y, f = divmod(c, 100); s = ''
    if not c: return '零元整'
    if y:
        g = []; n = y
        while n: n, k = divmod(n, 10000); g.append(k)
        z = False
        for i in range(len(g) - 1, -1, -1):
            k = g[i]
            if not k: z = bool(s); continue
            if s and (z or k < 1000): s += '零'
            t, zero = '', False
            for j in range(3, -1, -1):
                q = k // 10 ** j % 10
                if q: t += ('零' if zero and t else '') + D_[q] + U[j]; zero = False
                else: zero = True
            s += t + ['', '万', '亿', '万亿'][i]; z = False
        s += '元'
    if not f: s += '整'
    elif f % 10 == 0: s += D_[f // 10] + '角整'
    elif f < 10: s += ('零' if y else '') + D_[f] + '分'
    else: s += D_[f // 10] + '角' + D_[f % 10] + '分'
    return ('负' if x < 0 else '') + s


def statement(c, w, bk, u, i, a, b):
    ws, m, Z = '对账单', w.m, bk.dzc; a, b = max(m.start, a or w.y0), b or w.end; L = m.P[i].get(u, []); bal = r2(sum(z[1] for z in L if z[0] is None or z[0] < a)); c.eq(ws, f'{Z["BL"]}6', bal, '期初'); ev = [(z[0], r2(z[1]) if z[2] == 0 else 0, 0 if z[2] == 0 else r2(-z[1]), r2(z[3])) for z in L if z[0] and a <= z[0] <= b]; got = []; r = 7; end = r2(bal + sum(z[1] - z[2] for z in ev))
    c.eq(ws, f'{Z["U"]}6', sum(z[1] for z in ev), '增加合计', .03); c.eq(ws, f'{Z["D"]}6', sum(z[2] for z in ev), '减少合计', .03); c.eq(ws, f'{Z["ZB"]}6', sum(z[3] for z in ev), '折合计', .05); t = str(c.v(ws, 'A2')); c.n += 1; cy = m.cyn(m.ucy[u]); want = f'{cy} {end:,.2f}（大写：{cy}{big_money(end)}）'; t.endswith(want) or c.bad.append((c.tag, ws, 'A2', t, want))
    while r < 7 + N_DZ and c.v(ws, f'A{r}') not in (None, ''):
        g = (as_day(c.v(ws, f'B{r}')), *(r2(N(c.v(ws, f'{Z[q]}{r}'))) for q in ('U', 'D', 'ZB'))); bal += g[1] - g[2]; c.eq(ws, f'{Z["BL"]}{r}', bal, '余额', .02); got.append(g); r += 1
    net = lambda L: [(d, r2(p - q), z) for d, p, q, z in L]; c.n += len(ev)
    if short(net(got), net(ev), N_DZ):
        c.bad.append((c.tag, ws, 'A7', u, len(got), len(ev), list(Co.Counter(net(got)) - Co.Counter(net(ev)))[:3], list(Co.Counter(net(ev)) - Co.Counter(net(got)))[:3]))


def assets(c, w):
    ws = '资产折旧'; A = [x for x in w.m.A if x['day'] <= w.end and (x['zp'] is None or YM(x['zp']) >= w.y * 100 + 1)]
    for k, x in enumerate(A):
        r = 6 + k; cum = lambda ym: x['y0'] + sum(v for y, v in x['mon'].items() if y <= ym); gone = x['zp'] is not None and YM(x['zp']) <= YM(w.end); d0, d1, dp = cum(w.y * 100), cum(YM(w.end)), cum(YM(w.end) - (1 if w.mo > 1 else 89)); c.eq(ws, f'B{r}', x['mc'])
        for q, v in zip('EGHIJK', (0 if gone else x['bp'], d0, d1 - dp, d1 - d0, 0 if gone else d1, 0 if gone else x['bp'] - d1)):
            c.eq(ws, f'{q}{r}', v, f'{x["mc"]} {q}')
    c.eq(ws, f'B{6 + len(A)}', '', '多出来的行')


def wages(c, w, bk):
    ws = '工资汇总'; R = [x for x in w.m.W if x['ym'] == w.y * 100 + w.mo]; ks = ['底', '计件'] + (['自提'] if WAGE['auto'] else []) + ['补贴', '扣款', '应发', '个', '个税', '实发', '公', '总', 'zc']
    for j, x in enumerate(R):
        c.eq(ws, f'B{7 + j}', x['w']); [c.eq(ws, f'{CL(4 + n)}{7 + j}', x[k], f"{x['w']} {k}") for n, k in enumerate(ks)]
    c.eq(ws, f'B{7 + len(R)}', '', '多出来的行')
    for k in range(1, 13):
        r = bk.wgm + k - 1; a, b = w.month(k); L = [x for x in w.m.W if x['ym'] == w.y * 100 + k] if k <= w.mo else []; s = lambda q: sum(x[q] for x in L)
        t = w.rev(a, b, lambda k: k[0] == '薪') if k <= w.mo else 0
        for q, v in zip('CDEFGHIJ', (len(L), s('su'), s('bu'), s('tu'), s('zc'), w.flow(WG, a, b) + s('zc') - s('tu') + t if k <= w.mo else 0, t, -w.bal(WG, b) if k <= w.mo else 0)):
            c.eq(ws, f'{q}{r}', v, f'{k}月 {q}', .03)


def invoices(c, w, bk, e):
    ws, m = '发票跟进', w.m; R = []
    for n, u in enumerate(m.units + [None], 1):
        n = n if u else N_DW + 1; D_ = [(d, v) for d, x, v in m.dues[e] if x == u]; F = [(z['day'], z['tot']) for z in m.fp[e] if z['u'] == u]; s = lambda L, a, b: r2(sum(v for d, v in L if (d is None or d < w.y0) if a is None) if a is None else sum(v for d, v in L if d and a <= d <= b)); v = [r2(s(D_, None, 0) - s(F, None, 0)), s(D_, w.y0, w.end), s(F, w.y0, w.end)]
        if any(v):
            R.append(((abs(v[0] + v[1] - v[2]) if u else -1) - n / 1e6, u, [*v, r2(v[0] + v[1] - v[2]), s(D_, w.beg, w.end), s(F, w.beg, w.end)]))
    R.sort(key=lambda z: -z[0])
    for k, (_, u, v) in enumerate(R):
        c.eq(ws, f'B{6 + k}', u or '（没写单位、没登记的）'); [c.eq(ws, f'{q}{6 + k}', x, f'{u} {q}') for q, x in zip('CDEFGH', v)]
    c.eq(ws, f'B{6 + len(R)}', '', '多出来的行')
    for k in range(1, 13):
        r = bk.fpm + k - 1; a, b = w.month(k); f = lambda e, q: sum(z[q] for z in m.fp[e] if a <= z['day'] <= b) if k <= w.mo else 0
        for q, v in zip('CDEFGH', [f(e, q) for e in (1, 2) for q in ('net', 'tax', 'tot')]):
            c.eq(ws, f'{q}{r}', v, f'{k}月 {q}')
        for q, e2 in (('J', 1), ('K', 2)):
            c.eq(ws, f'{q}{r}', sum(v for d, x, v in m.dues[e2] if d and a <= d <= b) if k <= w.mo else 0, f'{k}月 {q}', .03)


def turn(w, m, y, mo):
    """一个月每个科目的借方、贷方合计（含结转）"""
    d, c = Co.Counter(), Co.Counter(); one, tail = m.vouchers(y, mo)
    for _, L in one + tail:
        for k, _, a, b in L:
            d[k] += a; c[k] += b
    return d, c, one, tail


def books(c, w, page0):
    """科目余额表、记账凭证、凭证打印"""
    m, y, mo = w.m, w.y, w.mo; first = (m.start.year, m.start.month); ws = '科目余额表'; beg = w.beg - dt.timedelta(1); T = {k: turn(w, m, y, k) for k in range(1, mo + 1) if (y, k) >= first}; zero = (Co.Counter(), Co.Counter(), [], [])
    def bal(k, day, closed):
        pl = lambda a, b: sum(m.flow(q, a, b) for q in PLC) if a <= b else 0; y1 = dt.date(day.year, 1, 1)
        if k == BNL:
            return 0 if closed else pl(y1, day)
        if k == DIV:
            return m.bal(DIV, day) - sum(j[2] for j in m.J if j[0] is None) + pl(dt.date(1900, 1, 1), day if closed else y1 - dt.timedelta(1))
        return 0 if k in PLC else m.bal(k, day)
    tot = Co.Counter()
    for i, (k, code, name) in enumerate(KMB):
        r = 6 + i; c.eq(ws, f'A{r}', code); c.eq(ws, f'B{r}', name); a, b = bal(k, beg, beg.month == 12), bal(k, w.end, mo == 12); g = lambda q, s: sum(T.get(x, zero)[s][k] for x in q); yr = range(1, mo + 1)
        for q, v in zip('CDEFGHIJ', (max(0, a), max(0, -a), g([mo], 0), g([mo], 1), g(yr, 0), g(yr, 1), max(0, b), max(0, -b))):
            c.eq(ws, f'{q}{r}', v, f'{name} {q}', .03); tot[q] += v
    r = 6 + len(KMB); [c.eq(ws, f'{q}{r}', tot[q], f'合计 {q}', .1) for q in 'CDEFGHIJ']; c.text(ws, f'A{r + 1}', '✔', '借贷平衡')
    ws = '记账凭证'; _, _, one, tail = T.get(mo, zero); rows, r = [], 6
    while c.v(ws, f'B{r}') not in (None, '') and str(c.v(ws, f'B{r}')).startswith('记'):
        rows.append(tuple(c.v(ws, f'{q}{r}') for q in 'ABCDEFGHI')); r += 1
    key = lambda q: (q[3], q[4], '' if q[5] is None else q[5], r2(N(q[6])), r2(N(q[7]))); full_ = one + tail; cut = len(one) > NV; one = one[:NV]; want = lambda l: (*NAMES[l[0]], l[1], r2(l[2]), r2(l[3])); at = 0; page = []; mg = lambda L: sorted((a, b, r2(sum(z[3] for z in G)), r2(sum(z[4] for z in G))) for a, b in {(z[0], z[1]) for z in L} for G in [[z for z in L if (z[0], z[1]) == (a, b)]])
    for n, (day, L) in enumerate(one + tail, 1):
        num = f'记-{n:03d}'; got = []
        while at < len(rows) and rows[at][1] == num:
            got.append(rows[at]); at += 1
        c.n += 5 * len(L); W, H = [want(l) for l in L], [key(q) for q in got]
        if n <= len(one):
            ok = W == H
        else:                                                       # 汇总的：不管先后；有明细的单位、账户合起来比，再比明细（尾差 1 分以内）
            f = lambda Z: {(a, b): (d, e) for a, b, d, e in mg(Z)}; A, B_ = f(W), f(H); ok = set(A) == set(B_) and all(abs(A[q][z] - B_[q][z]) < .025 for q in A for z in (0, 1)); X, Y = Co.Counter(), Co.Counter()
            for q in W: X[q[2]] += q[3] - q[4]
            for q in H: Y[q[2]] += q[3] - q[4]
            ok = ok and all(abs(X[q] - Y[q]) < .025 for q in X | Y if q)
        d0 = {as_day(q[0]) for q in got}; ok and d0 == {day} or c.bad.append((c.tag, ws, n, day, d0, H[:6], W[:6])); page += [(n, day, got[i:i + pz.LP], i // pz.LP + 1, -(-len(got) // pz.LP), got) for i in range(0, len(got), pz.LP)]
    len(rows) == at or c.bad.append((c.tag, ws, '行数', len(rows), at)); c.text(ws, 'A4', '※' if cut else '✔', '凭证合计')
    if cut:
        c.n += 1; '只列得下' in str(c.v(ws, 'G3')) or c.bad.append((c.tag, ws, '没提醒列不下'))
    c.eq(ws, 'G4', sum(l[2] for _, L in full_ for l in L), '借方合计', .08); c.eq(ws, 'H4', sum(l[3] for _, L in full_ for l in L), '贷方合计', .08); ws = '凭证打印'
    for k in range(min(NP, 8)):
        r = 5 + 14 * k; p = page0 + k
        if p > len(page):
            c.eq(ws, f'D{r + 1}', ''); c.eq(ws, f'A{r + 3}', ''); continue
        n, day, L, i, all_, full = page[p - 1]; c.eq(ws, f'C{r + 1}', day); c.eq(ws, f'D{r + 1}', f'记字第 {n:03d} 号' + (f'（{i}/{all_}）' if all_ > 1 else ''))
        for t in range(pz.LP):
            q = L[t] if t < len(L) else None; c.eq(ws, f'A{r + 3 + t}', q[2] if q else ''); c.eq(ws, f'B{r + 3 + t}', q[3] if q else ''); c.eq(ws, f'C{r + 3 + t}', q[4] + (f'／{q[5]}' if q[5] else '') if q else ''); c.eq(ws, f'D{r + 3 + t}', q[6] if q else ''); c.eq(ws, f'E{r + 3 + t}', q[7] if q else '')
        c.eq(ws, f'D{r + 11}', sum(N(q[6]) for q in full) if i == all_ else 0, '本张合计', .05)


def entry(c, m):
    """录入本自动算的栏"""
    row = lambda sh, i, k, want, tol=.011: c.eq(sh, f'{C[sh][k]}{T0 + i}', want, k, tol)
    for x in m.W:
        [row(GZ, x['i'], k, v) for k, v in (('底', x['底']), ('应发', x['应发']), ('实发', x['实发']), ('总额', x['总']))]
    run = Co.defaultdict(float)
    for x in m.M:
        run[x['a']] += x['ys'] - x['yz']
        if x['o']:
            run[x['o']] += x['cz']
        row(ZJ, x['i'], '余额', m.acc[x['a']]['oy'] + run[x['a']] + sum(o for d, a, o, _, _ in m.biz_ if a == x['a'] and d <= x['day'])); row(ZJ, x['i'], '本收', x['sr']); row(ZJ, x['i'], '本支', x['zc']); row(ZJ, x['i'], '汇差', x['hc'])
    for z in m.G:
        if z['t'] == 10:
            row(JH, z['i'], '金额', z['je']); continue
        k = (z['w1'], z['g']); row(JH, z['i'], '金额', z['je']); row(JH, z['i'], '结数', z['结']); row(JH, z['i'], '成本', z['yk'] if z['t'] == 6 else z['cx'])
    for sh, L in m.ent.items():
        for r in L:
            row(sh, r['i'], '计', r['tot']); row(sh, r['i'], '税', r['tax']); c.n += 1; r['day'] and row(sh, r['i'], '日期', r['day'])


def last_day(m):
    L = [z['day'] for L in (m.M, m.E, m.F, m.G) for z in L if z.get('day')] + [w['end'] for w in m.W] + [q[2] for q in m.outs_] + list(getattr(m, 'days', [])); return max(L + [m.start])


def kind_(s):
    """'hard:3' → ('hard', 3)：同一种资料换别的随机数"""
    a, _, b = s.partition(':'); return a, int(b or 0)


# 每一组怎么选：年、月（None＝自动）、期间、对象第几个、往来（第几边, 第几个单位, 从, 到）、账户（第几个, 从, 到）、仓库第几个、发票 1/2、凭证从第几页
def check(wb, m, sel, tag, bk, compare):
    c = Cmp(wb, tag); L = last_day(m); y = sel['年'] or L.year; mo = sel['月'] or (L.month if y == L.year else 12); w = View(m, y, mo); per = sel['期间']; c.w = w
    X = balance_sheet(c, w); income(c, w); hasattr(bk, 'objrow') and objects(c, w, bk, per, sel['对象'], getattr(m, 'obj_more', None)); funds(c, w, bk, per); account(c, w, sel['账户'], sel['账从'], sel['账到']); STOCK and stock(c, w, bk, per, sel['仓库']); party(c, w, sel['边']); statement(c, w, bk, sel['单位'], sel['边'], sel['从'], sel['到']); assets(c, w); wages(c, w, bk); INV and invoices(c, w, bk, sel['票']); books(c, w, sel['页']); compare(c, w, m, sel, bk)
    ws = '首页'; s = {}
    for r in range(bk.chk[0], bk.chk[1] + 1):
        s[c.v(ws, f'B{r}')] = str(c.v(ws, f'D{r}')); '查' in getattr(m, 'show', '') and print('     ', c.v(ws, f'B{r}'), c.v(ws, f'D{r}'))
    c.checks = s
    for t in ('资金汇总跟总账', '矿产品库存跟总账', '采矿、选矿成本结转完了没', '利润变动原因加起来对不对', '折算报表平不平', '取数对不对得上', '资产负债表平不平', '十二个月加起来等于本年', '科目余额表平不平', '库存金额跟总账', f'每个{OBJ}加起来等于公司'):
        t in s and (s[t].startswith('✔') or c.bad.append((c.tag, ws, t, s[t]))); c.n += 1
    return c


def cells(sel, bk):
    """选择的格子：{(表, 格): 值}"""
    o = {('首页', 'C4'): sel['年'], ('首页', 'C5'): sel['月'], ('资金汇总', 'B3'): sel['期间'], ('账户明细', 'B3'): sel['账户'], ('账户明细', 'E3'): sel['账从'], ('账户明细', 'F3'): sel['账到'], ('应收应付', 'B3'): SIDES[sel['边']]['t'], ('对账单', 'B3'): sel['单位'], ('对账单', 'B4'): SIDES[sel['边']]['t'], ('对账单', f'{bk.dzc["BZ"]}3'): sel['从'], ('对账单', f'{bk.dzc["BZ"]}4'): sel['到'], ('凭证打印', 'B3'): sel['页']}
    if hasattr(bk, 'objrow'):
        o[(OBJV, bk.objrow['sel'])] = sel['期间']; o[(OBJV, bk.objone['sel'])] = sel['对象']
    if STOCK:
        o['进销存', 'B3'] = sel['期间']
        if N_WH:
            o['进销存', 'E3'] = sel['仓库']
    if INV:
        o['发票跟进', 'B3'] = ['开给客户的', '供应商给我们的'][sel['票'] - 1]
    return o


def default_sels(m):
    """四组选法：最近一个月、去年 12 月、有上个年度的 1 月、中间一个月"""
    L = last_day(m); D_ = dt.date; busy = lambda i: [u for u, q in sorted(m.P[i].items(), key=lambda z: -len(z[1])) if u] or [m.units[0]]; pick = lambda L, k: L[k % len(L)] if L else None; big = busy(1); sup = busy(2); y = L.year; out = []
    for k, (yy, mm, per, side) in enumerate([(None, None, '本月', 1), (y - 1 if y > m.start.year else y, 12 if y > m.start.year else m.start.month, '本年累计', 2), (y, 1 if y > m.start.year else L.month, '本年累计', 1), (y, max(1, L.month - 1), '本月', max(SIDES))]):
        us = busy(side); s = dict(年=yy, 月=mm, 期间=per, 对象=pick(m.obs, k), 账户=pick(m.accs, k), 账从=None if k != 1 else D_(y - 1, 11, 20) if y > m.start.year else None, 账到=None if k != 1 else D_(y, 1, 5) if y > m.start.year else None, 边=side, 单位=pick(us, k // 2), 从=None if k != 2 else m.start + dt.timedelta(20), 到=None if k != 2 else L, 仓库=None if k in (0, 2) else pick(m.whs, k), 票=1 + k % 2, 页=[1, 3, 9, 2][k]); out.append(s)
    return out
