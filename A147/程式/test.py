"""逐格对数：python3 test.py <暂存夹> [nice|hard|few|big|none] [第几组 …] [--reuse]　报表本、录入本每一格跟 model.Model 独立算的比"""
import calendar, collections as Co, datetime as dt, os, sys, time
import openpyxl
from openpyxl.utils import column_index_from_string as CI
import build, demo, model, view
from dat import write
from lay import *
from model import EP, N as Nn, Model, r2
D = dt.date; one = dt.timedelta(1)
#   每一组是一种看法；None＝不动，用预设
VS = [dict(),
      dict(y=2026, rb=(D(2026, 11, 20), D(2026, 12, 20)), rd=D(2026, 12, 3), rm=D(2026, 12, 1), yb=D(2026, 11, 1), ry=(D(2026, 11, 15), D(2027, 1, 20)), zh=('建行', D(2026, 11, 15), D(2027, 2, 10)), dk=('恒盛玩具', D(2026, 12, 1), D(2027, 1, 31)), dg=('华源塑料', D(2026, 12, 1), D(2027, 2, 28))),
      dict(y=2027, lo=D(2027, 1, 10), hi=D(2027, 2, 9), rb=(D(2027, 1, 5), D(2027, 1, 9)), rd=D(2027, 1, 20), rm=D(2027, 1, 15), yb=D(2027, 1, 31), ry=(D(2027, 2, 1), D(2027, 2, 3)), zh=('微信', None, D(2027, 1, 31)), dk=('宏图车品', D(2027, 1, 20), None), dg=('彩虹色母', None, D(2027, 1, 15))),
      dict(y=2028, rb=(D(2027, 2, 1), D(2027, 3, 10)), zh=('工行', D(2027, 2, 25), D(2027, 1, 1)), dk=('顺达五金', D(2027, 2, 15), D(2027, 2, 20)), dg=('利民机电', D(2026, 1, 1), D(2028, 1, 31)))]
CELLS = dict(y=(HOME, 'C4'), lo=(HOME, 'C5'), hi=(HOME, 'C6'), rd=(RB, 'B41'), rm=(RB, 'K41'), yb=(YB, 'B20'))
TRI = dict(rb=(RB, 'B3', 'E3'), ry=(RY, 'B3', 'B4'), zh=(ZH, 'B3', 'E3', 'F3'), dk=(DK, 'B3', 'E3', 'G3'), dg=(DG, 'B3', 'E3', 'G3'))


def picks(v):
    """{(表, 格): 值}，只放要改的"""
    out = {CELLS[k]: x for k, x in v.items() if k in CELLS and x is not None}
    for k, (sh, *cs) in TRI.items():
        for c, x in zip(cs, v.get(k) or ()):
            if x is not None:
                out[sh, c] = x
    return out


class Cmp:
    def __init__(s, wb, tag=''):
        s.wb, s.tag, s.n, s.bad, s.info = wb, tag, 0, [], []

    def v(s, sh, a):
        x = s.wb[sh][a].value; return x.date() if isinstance(x, dt.datetime) else 0 if isinstance(x, dt.time) else x

    def eq(s, sh, a, want, what='', tol=.011):
        got = s.v(sh, a); s.n += 1
        if isinstance(got, (int, float)) and isinstance(want, D):
            got = EP + dt.timedelta(int(got))
        if isinstance(want, (int, float)) and not isinstance(want, bool):
            ok = not isinstance(got, (str, D)) and abs(Nn(got) - want) <= tol or (got in ('', '-') and abs(want) <= tol)
        else:
            ok = (got or '') == (want or '') or (got in (None, '', 0) and want in (None, '', 0))
        ok or s.bad.append((s.tag, sh, a, what, got, want)); return ok

    def text(s, sh, a, head, what=''):
        got = str(s.v(sh, a) or ''); s.n += 1; got.startswith(head) or s.bad.append((s.tag, sh, a, what, got, head + '…'))

    def row(s, sh, r, cols, wants, what='', tol=.011):
        for c, w in zip(cols, wants):
            s.eq(sh, f'{c}{r}', w, f'{what} {c}', tol)


eom = lambda d: d.replace(day=calendar.monthrange(d.year, d.month)[1])
bom = lambda d: d.replace(day=1)
cs = lambda a, n: [CL(CI(a) + i) for i in range(n)]


class Ctx:
    def __init__(s, m, v):
        L = m.last; s.y = v.get('y') or L.year; s.lo = v.get('lo') or max(m.start, D(s.y, 1, 1)); s.hi = max(s.lo, v.get('hi') or (L if s.y == L.year else D(s.y, 12, 31))); s.m = m; s.ms = [m.month(s.y, k) for k in range(1, 13)]
        s.p = {1: m.parties(1, s.lo, s.hi), 2: m.parties(2, s.lo, s.hi)}; s.late = lambda k: (s.y, k) > (L.year, L.month)


def money(c, x, v):
    m = x.m; A = range(1, len(m.accs) + 1); acc = lambda i: m.accs[i - 1][0] if i <= len(m.accs) else ''
    lo, hi = v.get('rb') or (None, None); lo = lo or bom(x.hi); hi = hi or eom(lo); n = (hi - lo).days + 1; good = 1 <= n <= 31; days = [lo + k * one for k in range(n)] if good else []; tot = Co.defaultdict(float)
    c.eq(RB, 'H3', n) if good else c.text(RB, 'H3', '※')
    for i in range(1, N_ACC + 1):
        r = 7 + i; nm = acc(i); c.eq(RB, f'A{r}', nm, '账户'); w = [m.before(i, lo, hi) if nm and good else '']; w += [q for k in range(31) for q in (m.flow(days[k], days[k], i) if nm and k < len(days) else ('', ''))]; a, b = m.flow(lo, hi, i) if nm and good else (0, 0); w += [a, b, r2(Nn(w[0]) + a - b)] if nm else ['', '', '']
        cols = cs('B', 66); c.row(RB, r, cols, w, '①')
        for q, z in zip(cols, w): tot[q] += Nn(z)
    c.row(RB, 38, cs('B', 66), [r2(tot[q]) for q in cs('B', 66)], '① 合计'); c.row(RB, 4, 'BDFH', [r2(tot[q]) for q in ('B', 'BM', 'BN', 'BO')], '① 上面四格')
    day = v.get('rd') or x.hi; mo = v.get('rm') or bom(x.hi); yb = v.get('yb') or bom(x.hi)
    def table(sh, r0, a, lo, hi, last, per=False):
        cols = cs(a, 7); T_ = [0.0] * 6; W = []
        for i in range(1, N_ACC + 1):
            nm = acc(i); w = [nm] + [''] * 6
            if nm:
                o = m.before(i, lo, hi); p = m.flow(lo, hi, i, 'x'); q = m.flow(lo, hi, i, 3); w = [nm, o, *p, *q, r2(o + p[0] - p[1] + q[0] - q[1])]
            W.append(w); T_ = [g + Nn(h) for g, h in zip(T_, w[1:])]
        for i, w in enumerate(W):
            c.row(sh, r0 + i, cols, w, last); per and c.eq(sh, f'{CL(CI(a) + 7)}{r0 + i}', w[6] / r2(T_[5]) if w[0] and r2(T_[5]) else '', '比重', .0002)
        c.row(sh, r0 + N_ACC, cols[1:], [r2(z) for z in T_], last + ' 合计')
    table(RB, 43, 'B', day, day, '②'); table(RB, 43, 'K', bom(mo), eom(mo), '③'); table(YB, 22, 'A', bom(yb), eom(yb), '二', True)
    for k, q in enumerate(x.ms):
        g = r2(q['转入'] - q['转出']); c.row(YB, 5 + k, 'BCDEFG', [q['收入'], q['支出'], r2(q['收入'] - q['支出']), q['转入'], q['转出'], 0 if x.late(k + 1) else q['资金']], '按月'); c.text(YB, f'H{5 + k}', '' if abs(g) < .005 else '※内部转入比转出多' if g > 0 else '※内部转出比转入多')
    S = lambda k: r2(sum(q[k] for q in x.ms)); c.row(YB, 17, 'BCDEFG', [S('收入'), S('支出'), r2(S('收入') - S('支出')), S('转入'), S('转出'), x.ms[-1]['资金']], '全年')


def classes(c, x):
    m = x.m; mon = [(D(x.y, k, 1), eom(D(x.y, k, 1))) for k in range(1, 13)]; W = []; per = {}
    for i, (n, s) in enumerate(m.cats, 1):
        w = [(-1 if s == '支出' else 1) * r2(a - b) if n else '' for a, b in (m.flow(*q, c=i) for q in mon)]; W.append((n, s, w)); per[i] = w
    T_ = {s: [r2(sum(w[k] for n, t, w in W if n and t == s)) for k in range(12)] for s in SX}; T_['净'] = [r2(a - b) for a, b in zip(T_['收入'], T_['支出'])]
    for r, s in ((5, '收入'), (6, '支出'), (7, '内部转账'), (8, '净')):
        c.row(FL, r, cs('C', 13), T_[s] + [r2(sum(T_[s]))], s)
    y = {s: r2(sum(T_[s])) for s in T_}
    for i in range(1, N_LB + 1):
        n, s, w = W[i - 1] if i <= len(W) else ('', '', [''] * 12); r = 11 + i; t = r2(sum(w)) if n else ''; c.row(FL, r, ['A', 'B'] + cs('C', 13), [n, (s or '') if n else ''] + w + [t], '类别'); c.eq(FL, f'P{r}', t / y['收入' if s == '收入' else '支出'] if n and s in ('收入', '支出') and y['收入' if s == '收入' else '支出'] else '', '占比', .0002)
    inc, out = ([q[k] for q in x.ms] for k in ('收入', '支出')); gap = r2(sum(inc) - sum(out) - y['净']); c.text(FL, 'A9', '※ 内部转账净额不是 0' if abs(y['内部转账']) > .004 else '※ 有 ' if abs(gap) > .004 else '✔ 内部转账两边对得上')
    c.row(SZ, 3, cs('C', 13), [r2(a - b) for a, b in zip(inc, out)] + [r2(sum(inc) - sum(out))], '盈亏'); c.row(SZ, 4, cs('C', 13), inc + [r2(sum(inc))], '收入总额'); [c.row(SZ, r, cs('C', 13), out + [r2(sum(out))], '支出总额') for r in (49, 93)]
    def block(r0, n, L, tot):
        """L：[(名, 12 个月)]"""
        s = [0.0] * 12; ty = r2(sum(tot))
        for k in range(n):
            nm, w = L[k] if k < len(L) else ('', [''] * 12); r = r0 + k; c.row(SZ, r, ['A', 'B'] + cs('C', 13), [k + 1 if nm else '', nm] + w + [r2(sum(w)) if nm else ''], '名单'); c.eq(SZ, f'P{r}', r2(sum(w)) / ty if nm and ty else '', '占比', .0002); s = [a + Nn(b) for a, b in zip(s, w)]
        rest = [r2(a - b) for a, b in zip(tot, s)]; c.row(SZ, r0 - 1, cs('C', 13), rest + [r2(sum(rest))], '未列示')
    yr = D(x.y, 1, 1), D(x.y, 12, 31); who = lambda side, k, j: [(m.nm[side][i - 1], [m.flow(*q, k='x', **{k: i})[j] for q in mon]) for i, _ in m.unit_rank(side, *yr)]; outs = [(i, n) for i, (n, s) in enumerate(m.cats, 1) if s == '支出' and n]
    block(7, 41, who(1, 'kh', 0), inc); block(52, 40, [(n, [m.flow(*q, k='x', c=i)[1] for q in mon]) for i, n in outs], out); block(96, 40, who(2, 'gy', 1), out)
    return outs


def anytime(c, x, v, outs):
    m = x.m; lo, hi = v.get('ry') or (x.lo, x.hi); a, b = m.flow(lo, hi, k='x'); t = m.flow(lo, hi, k=3); c.row(RY, 3, 'DGJ', [a, b, r2(a - b)], '上面'); c.eq(RY, 'D4', r2(t[0] - t[1])); cnt = sum(z['ok'] and lo <= z['d'] <= hi for z in m.fund); c.eq(RY, 'E4', f'共 {(hi - lo).days + 1} 天，{cnt} 笔')
    for q, tot, L in (('A', a, [(m.nm[1][i - 1], w) for i, w in m.unit_rank(1, lo, hi)]), ('E', b, [(n, m.flow(lo, hi, k='x', c=i)[1]) for i, n in outs]), ('I', b, [(m.nm[2][i - 1], w) for i, w in m.unit_rank(2, lo, hi)])):
        K = cs(q, 4); s = 0.0
        for k in range(41):
            n, w = L[k] if k < len(L) else ('', ''); c.row(RY, 8 + k, K[:3], [k + 1 if n else '', n, w], '名单'); c.eq(RY, f'{K[3]}{8 + k}', w / tot if n and tot else '', '占比', .0002); s += Nn(w)
        c.eq(RY, f'{K[2]}7', r2(tot - s), '未列示')


def account(c, x, v):
    m = x.m; n, lo, hi = v.get('zh') or (m.accs[0][0], None, None); i = m.find(n, [a[0] for a in m.accs]); lo = lo or x.lo; hi = max(lo, hi or x.hi); op = m.before(i, lo, hi); p, q = m.flow(lo, hi, i, 'x'), m.flow(lo, hi, i, 3); end = r2(op + p[0] - p[1] + q[0] - q[1])
    L = sorted((z for z in m.fund if z['ok'] and z['z'] == i and lo <= z['d'] <= hi), key=lambda z: (z['d'], z['i'])); c.row(ZH, 5, 'BCDEFG', [op, *p, *q, end], '上面'); bal = op; n_ = view.N_ZM; c.info.append(f'账户明细 {n} {len(L)} 笔')
    c.eq(ZH, 'G3', f'{lo.year}/{lo.month}/{lo.day} ～ {hi.year}/{hi.month}/{hi.day}　共 {len(L)} 笔' + (f'　※ 只列前 {n_} 笔（合计是全部的），请把日期分短一点' if len(L) > n_ else '')); nm = lambda t, k: t[k - 1] if k else ''
    for k in range(min(n_, len(L) + 3)):
        if k < len(L):
            z = L[k]; bal = r2(bal + z['a'] - z['b']); w = [k + 1, z['d'], nm([a for a, _ in m.cats], z['c']), z['zy'], z['a'], z['b'], bal, nm(m.nm[1], z['kh']), nm(m.nm[2], z['gy']), nm([o[0] for o in m.oth], z['he']), nm([a[0] for a in m.accs], z['dz']), z['bm'], z['bz']]
        else:
            w = [''] * 13
        c.row(ZH, 7 + k, cs('A', 13), w, '明细')
    len(L) <= n_ and abs(bal - end) > .005 and c.bad.append((c.tag, ZH, '自己对不上', bal, end))


def owe(c, x, side):
    sh = YS if side == 1 else YF; n = CAPS[KH if side == 1 else GY] + 1; L = sorted(((i or n, p) for i, p in x.p[side] if p['初'] or p['增'] or p['收'] or p['末']), key=lambda q: (-q[1]['末'], q[0])); ks = ('初', '增', '收', '末', 'b1', 'b2', 'b3', 'b4')
    for k in range(min(n, len(L) + 2)):
        i, p = L[k] if k < len(L) else (0, None); w = [k + 1, p['名'] or f'※没登记的{"客户" if side == 1 else "供应商"}'] + [p[q] for q in ks] + [p['账期'] if isinstance(p['账期'], str) else str(p['账期']), p['超'], p['近增'], p['近收'], p['人'], p['话']] if p else [''] * 16
        if p and c.v(sh, f'K{6 + k}') is not None: w[10] = type(c.v(sh, f'K{6 + k}'))(w[10]) if w[10] != '' and not isinstance(c.v(sh, f'K{6 + k}'), str) else w[10]
        c.row(sh, 6 + k, cs('A', 16), w, '单位')
    S = lambda q: r2(sum(Nn(p[q]) for _, p in L)); c.eq(sh, 'B5', f'{len(L)} 个'); c.row(sh, 5, list('CDEFGHIJL'), [S(q) for q in ks + ('超',)], '合计')


def others(c, x):
    m = x.m; E = dict(lo=EP, hi=x.lo - one); N_ = dict(lo=x.lo, hi=x.hi); T_ = [0.0] * 4; plus = minus = 0.0
    for i in range(1, N_QT + 1):
        o = m.oth[i - 1] if i <= len(m.oth) else ('',) * 4; w = [''] * 10
        if o[0]:
            a, b = m.flow(E['lo'], E['hi'], he=i); p, q = m.flow(N_['lo'], N_['hi'], he=i); op = r2(o[2] + b - a); end = r2(op + q - p); ds = [z['d'] for z in m.fund if z['ok'] and z['he'] == i and z['d'] <= x.hi]
            w = [i, o[0], o[1], op, q, p, end, '他欠我们' if end > 0 else '我们欠他' if end < 0 else '清了', max(ds, default=None), o[3]]; T_ = [g + h for g, h in zip(T_, (op, q, p, end))]; plus += max(0, end); minus += max(0, -end)
        c.row(QT, 5 + i, cs('A', 10), w, '往来')
    c.row(QT, 5, 'DEFG', [r2(z) for z in T_], '合计'); c.eq(QT, 'B5', f'他欠我们 {plus:,.2f}'); c.eq(QT, 'H5', f'我们欠 {minus:,.2f}'); return r2(plus), r2(minus)


def upper(v):
    f = round(abs(v) * 100); D_ = '零壹贰叁肆伍陆柒捌玖'; y, j, n = f // 100, f // 10 % 10, f % 10
    if not f: return '零元整'
    s = ''; t = str(y)
    for g in range(-(-len(t) // 4), 0, -1):
        q = t[max(0, len(t) - 4 * g):len(t) - 4 * (g - 1)]; z = ''.join(('零' if d == '0' else D_[int(d)] + ('', '拾', '佰', '仟')[len(q) - 1 - k]) for k, d in enumerate(q)); z = __import__('re').sub('零+', '零', z).rstrip('零'); s += z + (('', '万', '亿')[g - 1] if z else '零' if s and not s.endswith('零') else '')
    s = __import__('re').sub('零+', '零', s).rstrip('零'); return (s + '元' if y else '') + ('整' if not j and not n else (D_[j] + '角' if j else '零' if y else '') + (D_[n] + '分' if n else '整'))


def statement(c, x, v, side):
    m = x.m; ar = side == 1; sh, key = (DK, 'dk') if ar else (DG, 'dg'); names = [n for n in m.nm[side]]; who, lo, hi = v.get(key) or (names[0], None, None); i = m.find(who, names); lo = lo or max(m.start, bom(x.hi)); hi = max(lo, hi or eom(x.hi)); p = m.party(side, i, lo, hi); q = m.pt[side][i - 1]; w1, w2 = ('送货', '收款') if ar else ('进货', '付款')
    G = sorted((z for z in m.goods[side] if z['ok'] and z['dx'] == i and lo <= z['d'] <= hi), key=lambda z: (z['d'], z['i'])); P = sorted((z for z in m.fund if z['ok'] and z['kh' if ar else 'gy'] == i and lo <= z['d'] <= hi), key=lambda z: (z['d'], z['i'])); lim = view.N_DZ - 20; G_, P_2 = G[:lim], P[:max(0, lim - len(G))]
    c.row(sh, 9, 'ACEG', [p['初'], p['增'], p['收'], p['末']], '上面'); c.eq(sh, 'A10', f'期末欠款（大写）：人民币{"负" if p["末"] < 0 else ""}{upper(p["末"])}'); c.eq(sh, 'A5', f'{model.T(m.d["公司"])}　{"客户" if ar else "供应商"}对账单'); c.eq(sh, 'A6', f'{"客户" if ar else "供应商"}：{model.T(q.get("票名")) or model.T(q.get("名"))}'); c.info.append(f'{sh} {who} {len(G)}+{len(P)} 笔')
    c.text(sh, 'A4', f'※ 有 {len(G) + len(P)} 笔' if len(G) + len(P) > lim else ''); R = [['', '', '上期结欠', '', '', '', '', p['初']]] + [[z['d'], z['no'], z['pm'], z['gg'], z['dw'], z['q'], z['p'], z['a']] for z in G_] + [['', '', f'本期{w1}合计', '', '', '', '', p['增']]]
    R += [[z['d'], '', w2 + (f'：{z["zy"]}' if z['zy'] else ''), m.accs[z['z'] - 1][0], '', '', '', r2(z['b'] - z['a']) if ar else r2(z['a'] - z['b'])] for z in P_2] + [['', '', f'本期{w2}合计', '', '', '', '', -p['收']], ['', '', '期末欠款', '', '', '', '', p['末']], [''] * 8, ['', '', ('供货方' if ar else '我方') + '（盖章）：', '', '', ('客户' if ar else '供应商') + '（盖章）：', '', ''], ['', '', '日期：', '', '', '日期：', '', ''], [''] * 8, [''] * 8]
    for k, w in enumerate(R):
        c.row(sh, 13 + k, 'ABCDEFGH', w, f'第 {k + 1} 行')


def invoices(c, x, side):
    xs = side == 1; sh = XF if xs else JF; A, T_, E_, X_, Z_, W_ = ('销额', '销票', '开额', '开税', '开张', '未开') if xs else ('购额', '购票', '进额', '进税', '进张', '未收'); tot = Co.defaultdict(float)
    for k, q in enumerate(x.ms):
        w = [q[A], r2(q[A] - q[T_]), q[T_], q[E_], r2(q[T_] - q[E_]), 0 if x.late(k + 1) else q[W_], q[X_], q[Z_]] + ([] if xs else [q['费额']]); cols = 'CDEFGHIJ' + ('' if xs else 'K'); c.row(sh, 5 + k, cols, w, '按月')
        for a, b in zip(cols, w): tot[a] += b
    c.row(sh, 17, 'CDEFGIJ' + ('' if xs else 'K'), [r2(tot[a]) for a in 'CDEFGIJ' + ('' if xs else 'K')], '全年'); n = CAPS[KH if xs else GY] + 1; ks = ('票初', '票需', '票开', '票末', '不票', '张'); v = '开' if xs else '收'
    L = sorted(((i or n, p) for i, p in x.p[side] if any(p[k] for k in ks[:5])), key=lambda q: (-q[1]['票末'], q[0])); c.eq(sh, 'B21', f'{len(L)} 个'); c.row(sh, 21, 'CDEFGH', [r2(sum(p[k] for _, p in L)) for k in ks], '合计')
    for k in range(min(n, len(L) + 2)):
        i, p = L[k] if k < len(L) else (0, None); c.row(sh, 22 + k, 'ABCDEFGHI', [k + 1, p['名'] or ('※没对上客户的' if xs else '※没登记的供应商')] + [p[q] for q in ks] + [p['近票']] if p else [''] * 9, '单位')
        p and c.text(sh, f'J{22 + k}', '到录入本看红字' if i == n else f'还要{v}' if p['票末'] > .004 else f'不用{v}票' if not (p['票初'] or p['票需'] or p['票开']) else '△' if p['票末'] < -.004 else '✔')
    if not xs:
        f = r2(sum(z['a'] for z in x.m.fp[2] if not z['dx'] and x.lo <= z['d'] <= x.hi)); c.eq(sh, 'J21', f'另有费用发票 {f:,.2f}' if f else '')


def trade(c, x):
    T_ = Co.defaultdict(float)
    for k, q in enumerate(x.ms):
        w = [q['销笔'], q['销额'], q['客收'], q['购笔'], q['购额'], q['供付'], r2(q['销额'] - q['购额'])]; c.row(GX, 5 + k, 'CDFGJLM', w, '按月'); c.eq(GX, f'O{5 + k}', q['购额'] / q['销额'] if q['销额'] else '', '占', .0002)
        for a, b in zip('CDFGJLM', w): T_[a] += b
    c.row(GX, 17, 'CDFGJLM', [r2(T_[a]) for a in 'CDFGJLM'], '全年'); n = view.N_CPPH
    for a, side in (('A', 1), ('J', 2)):
        L = x.m.rank(side, x.lo, x.hi); K = cs(a, 8); tot = r2(sum(z['a'] for z in x.m.goods[side] if z['ok'] and x.lo <= z['d'] <= x.hi)); c.eq(GX, f'{K[1]}22', f'{len(L)} 种' + (f'，只列前 {n} 种' if len(L) > n else '')); c.eq(GX, f'{K[5]}22', tot)
        for k in range(min(n, len(L) + 2)):
            e = L[k] if k < len(L) else None; c.row(GX, 23 + k, K[:6], [k + 1, e['pm'], e['gg'], e['dw'], e['q'], r2(e['a'])] if e else [''] * 6, '排行'); e and (c.eq(GX, f'{K[6]}{23 + k}', r2(e['a']) / e['q'] if round(e['q'], 4) else '', '均价', .0002), c.eq(GX, f'{K[7]}{23 + k}', r2(e['a']) / tot if tot else '', '占比', .0002))


def home(c, x, oth, clean):
    m = x.m; P = lambda side, k, s=1: r2(sum(max(0.0, s * Nn(p[k])) for _, p in x.p[side])); bal = [m.before(i, x.hi + one, x.hi) for i in range(1, len(m.accs) + 1)]
    c.row(HOME, 10, 'BCDEFGHIJKL', [r2(sum(b for b, a in zip(bal, m.accs) if a[0])), P(1, '末'), P(1, '超'), P(1, '末', -1), P(2, '末'), P(2, '超'), P(2, '末', -1), P(1, '票末'), P(2, '票末'), *oth], '上面')
    ks = ['销额', '客收', '应收', '购额', '供付', '应付', '开额', '进', '收入', '支出', '资金']; S = [0.0] * 11
    for k, q in enumerate(x.ms):
        q = dict(q, 进=r2(q['进额'] + q['费额'])); w = [0 if z in ('应收', '应付', '资金') and x.late(k + 1) else q[z] for z in ks]; c.row(HOME, 14 + k, cs('C', 11), w, '按月'); S = [a + b for a, b in zip(S, w)]
    c.row(HOME, 26, cs('C', 11), [None if z in ('应收', '应付', '资金') else r2(s) for z, s in zip(ks, S)], '全年')
    un = lambda side: [p for i, p in x.p[side] if not i][0]; t = m.flow(EP, model.MAXD, k=3); nb = sum(r2(b) < 0 for b, a in zip(bal, m.accs) if a[0]); u1, u2 = un(1), un(2); g = lambda side: any(z['ok'] and not z['dx'] and z['a'] and z['d'] <= x.hi for z in m.goods[side]); fp = [z for z in m.fp[1] if not z['dx'] and z['a'] and z['d'] <= x.hi]
    want = {'取数对不对得上': '✔', '账户互转两边对不对得上': '✔' if abs(t[0] - t[1]) < .005 else '※', '账户余额有没有负数': '✔' if not nb else f'※ 有 {nb} 个', '购销有没有没登记的单位': '※' if g(1) or g(2) else '✔', '开票的客户都对上了没有': '※' if fp else '✔'}; seen = {}
    for r in range(31, 37):
        seen[c.v(HOME, f'B{r}')] = r
    for k, w in want.items():
        c.text(HOME, f'E{seen[k]}', w, k)
    if clean:
        c.text(HOME, f'E{seen["录入本有没有要改的行"]}', '✔')
    c.info = [f'{k[:8]}：{c.v(HOME, f"E{r}")}' for k, r in seen.items()] + c.info


def entry(c, m):
    """录入本自动算的栏"""
    for side, sh in ((1, KH), (2, GY)):
        for i, q in enumerate(m.pt[side], 1):
            if not model.blank(q):
                p = m.party(side, i, m.start, model.MAXD); c.eq(sh, f'{C[sh]["现欠"]}{T0 + i - 1}', p['末'], '现欠'); c.eq(sh, f'{C[sh]["现票"]}{T0 + i - 1}', p['票末'], '现票')
        g = XS if side == 1 else CG; h = XP if side == 1 else JP
        for z in m.goods[side]:
            if z['have']: c.eq(g, f'{C[g]["金额"]}{T0 + z["i"]}', z['shown'], '金额'); c.eq(g, f'{C[g]["票额"]}{T0 + z["i"]}', z['need'], '票额'); c.eq(g, f'{C[g]["dx"]}{T0 + z["i"]}', z['dx'], '单位序')
        for z in m.hand[side]:
            if z['have']: c.eq(h, f'{C[h]["额"]}{T0 + z["i"]}', z['a'], '额')
    for z in m.fund:
        if z['have']: c.row(ZJ, T0 + z['i'], [C[ZJ][k] for k in ('余额', 'kx', 'gx', 'tx', 'dz', 'sx', '收', '支')], [z['bal'], z['kh'], z['gy'], z['he'], z['dz'], z['k'], z['a'], z['b']], '资金')
    for z in m.tax:
        if z['have'] and not z['head']: c.row(SJ, T0 + z['i'], [C[SJ][k] for k in ('vx', 'dx', '额', '税', '张')], [z['v'], z['dx'], z['a'], z['t'], z['n']], f'税局 {z.get("why", "")}')
    for i, a in enumerate(m.accs, 1):
        if a[0]: c.eq(JC, f'{B["账余"]}{T0 + i - 1}', r2(a[2] + sum(z['a'] - z['b'] for z in m.fund if z['ok'] and z['z'] == i)), '账户余额')
    for i, o in enumerate(m.oth, 1):
        if o[0]: c.eq(JC, f'{B["他余"]}{T0 + i - 1}', r2(o[2] - sum(z['a'] - z['b'] for z in m.fund if z['ok'] and z['he'] == i)), '其他往来余额')


CAPS = dict(CAP)


def check_all(wb, m, v, tag='', clean=False):
    c = Cmp(wb, tag); x = Ctx(m, v); money(c, x, v); outs = classes(c, x); anytime(c, x, v, outs); account(c, x, v); owe(c, x, 1); owe(c, x, 2); oth = others(c, x); statement(c, x, v, 1); statement(c, x, v, 2); invoices(c, x, 1); invoices(c, x, 2); trade(c, x); home(c, x, oth, clean); return c


def data(kind):
    if kind == 'big': return demo.make(D(2026, 1, 1), 14, (13, 9, 5), 11)
    if kind == 'none':
        d = demo.make(); d['表'] = {k: [] for k in d['表']}; d['其他'] = []; return d
    return demo.hard() if kind == 'hard' else demo.make()


def main(k, kind, out):
    if kind == 'few':                                                        # 名单故意只留几行：列不下的时候合计还是要对
        view.N_ZM, view.N_DZ, view.N_CPPH = 5, 26, 4
    dat = data(kind); v = dict(VS[k]); m = Model(dat); f = f'{out}/{kind}{k}/m.xlsx'; os.makedirs(os.path.dirname(f), exist_ok=True); CAPS.update({s: max(20, len(x) + 15) for s, x in dat['表'].items()}); laid = {s: len(x) + 6 for s, x in dat['表'].items()}; t = time.time()
    if kind == 'none':
        v.update(dk=None, dg=None)
    def pick(wb):
        for (sh, a), q in picks(v).items():
            wb[sh][a].value = dt.datetime.combine(q, dt.time()) if isinstance(q, D) else q
    '--reuse' in sys.argv or build._merged(f, lambda wb: write(wb, dat), pick, laid, CAPS); wb = openpyxl.load_workbook(f, data_only=True)
    if kind == 'none':
        c = Cmp(wb, 'none'); x = Ctx(m, v); [fn() for fn in (lambda: money(c, x, v), lambda: owe(c, x, 1), lambda: owe(c, x, 2), lambda: invoices(c, x, 1), lambda: invoices(c, x, 2), lambda: trade(c, x), lambda: home(c, x, others(c, x), True))]
    else:
        c = check_all(wb, m, v, f'{kind}{k}', kind in ('nice', 'big')); entry(c, m)
    print(f'{kind} 第 {k} 组：比了 {c.n:,} 个，不一样 {len(c.bad)} 个，{time.time() - t:.0f} 秒'); g = Co.Counter(str(q[1]) for q in c.bad); g and print('  ', dict(g)); [print('   ', *[str(y)[:110] for y in q[1:]]) for q in c.bad[:int(os.environ.get('SHOW', 12))]]; print('   ' + '｜'.join(c.info)[:600], flush=True); return len(c.bad)


if __name__ == '__main__':
    a = [x for x in sys.argv[1:] if not x.startswith('--')]; ks = [int(x) for x in a[2:]] or range(len(VS)); sys.exit(1 if sum(main(k, a[1], a[0]) for k in ks) else 0)
