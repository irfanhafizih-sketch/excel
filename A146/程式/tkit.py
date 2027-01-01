"""汽修厂：报表本每一格跟 check.Model 独立算的比。"""
import calendar, collections as Co, datetime as dt
import openpyxl
from lay import *
from check import r2, N, YM, eom
from core import ASSETS_, LIABS, INNER, FS, SHC
import kit_v, view


KMD = dict(KM)


class Cmp:
    def __init__(s, wb, tag=''):
        s.wb, s.tag, s.n, s.bad = wb, tag, 0, []

    def v(s, sh, a):
        x = s.wb[sh][a].value
        return x.date() if isinstance(x, dt.datetime) else x

    def eq(s, sh, a, want, what='', tol=.011):
        got = s.v(sh, a); s.n += 1
        num = isinstance(want, (int, float)) and not isinstance(want, bool)
        ok = (abs(N(got) - want) <= tol and not (isinstance(got, str) and got not in ('', '-'))) if num else ((got or '') == (want or '') or (got in (None, '', 0) and want in (None, '', 0)))
        if not ok:
            s.bad.append((s.tag, sh, a, what, got, want))
        return ok

    def text(s, sh, a, head, what=''):
        got = str(s.v(sh, a) or ''); s.n += 1; got.startswith(head) or s.bad.append((s.tag, sh, a, what, got, head + '…'))


class View:
    """看哪一年哪一月"""
    def __init__(s, m, y, mo):
        s.m, s.y, s.mo = m, y, mo; s.end = dt.date(y, mo, calendar.monthrange(y, mo)[1]); s.beg = dt.date(y, mo, 1); s.y0 = dt.date(y, 1, 1); s.prev = s.y0 - dt.timedelta(1); s.cache = {}
        s.J = Co.defaultdict(list)
        for d, c, k, a, _ in m.J:
            s.J[c, k].append((d, a))

    def cs(s, co):
        return range(NC) if co is None else [co]

    def bal(s, co, k, day=None):
        day = day or s.end
        return sum(a for c in s.cs(co) for d, a in s.J.get((c, k), ()) if d is None or d <= day)

    def flow(s, co, k, a, b):
        return sum(v for c in s.cs(co) for d, v in s.J.get((c, k), ()) if d is not None and a <= d <= b)

    def month(s, k):
        return dt.date(s.y, k, 1), dt.date(s.y, k, calendar.monthrange(s.y, k)[1])

    def span(s, p):
        return (s.beg if p == '本月' else s.y0), s.end

    def pl(s, co, d, a, b):
        """利润表一行（d＝一个码，或 ['+31', '-34'…]）"""
        one = lambda k: s.flow(co, k, a, b) * (-1 if k in INC else 1)
        return one(d) if isinstance(d, int) else sum((1 if x[0] == '+' else -1) * r2(one(int(x[1:]))) for x in d)

    def party(s, co, side, day):
        """每个单位的余额；最后一个是没登记的"""
        key = AP if side == 2 else AR; src = s.m.AP if side == 2 else s.m.AR_; sg = -1 if side == 2 else 1
        o = {u: r2(sum(a for d, a, f in L if d is None or d <= day)) for (c, u), L in src.items() if c == co}
        o['（单位没登记）'] = r2(sg * s.bal(co, key, day) - sum(o.values())); return o


LOST_ = '没登记的类别、转账没选对方'
PLC_ = [x for t, x, _ in PL if isinstance(x, int)]
al = lambda who, co: who is None or who == co


def balance_items(w, co, day):
    """资产负债表每一项（co＝None 合计：两家互相欠的抵掉）"""
    if co is None:
        x = Co.Counter()
        for c in range(NC):
            for k, v in balance_items(w, c, day).items():
                x[k] += 0 if k in INNER else v
        return x
    b = lambda k: r2(w.bal(co, k, day)); ap = w.party(co, 2, day).values(); ar = w.party(co, 1, day).values(); x = Co.Counter(); p = w.m.peer(co, day)
    x['货币资金'], x['存货（配件）'], x['固定资产原价'], x['减：累计折旧'], x['长期待摊费用'] = sum(b(k) for k in kit_v.CASHES), b(STK), b(FA), -b(AD), b(LT); x[INNER[0]], x[INNER[1]] = max(0, p), max(0, -p)
    x['预付账款'], x['应付账款'] = -sum(v for v in ap if v < 0), sum(v for v in ap if v > 0); x['应收账款'], x['预收账款（客户预存）'] = sum(v for v in ar if v > 0), -sum(v for v in ar if v < 0); o1, o2, tx = b(OR_), b(OP_), b(TX)
    x['其他应收款'] = max(0, o1) + max(0, o2); x['其他应付款'] = max(0, -o1) + max(0, -o2); x['其他流动资产（预缴税费）'], x['应交税费'] = max(0, tx), max(0, -tx)
    x['短期借款'], x['应付职工薪酬'], x['长期借款'], x['实收资本'] = -b(SB), -b(WG), -b(LB_), -b(CAP_)
    x['未分配利润'] = sum(a for d, c, k, a, _ in w.m.J if d is None and c == co) - sum(w.bal(co, k, day) for k in PLC_) - b(DIV); return x


def balance_sheet(c, w, sel, bk):
    X = {}
    for e, day in ((1, w.end), (0, w.prev)):
        for i in range(NC + 1):
            x = balance_items(w, i if i < NC else None, day); sm = lambda L: sum(r2(x[t]) for t in L); A, B_ = ASSETS_, LIABS; q = A.index('流动资产合计'); x['流动资产合计'] = sm(A[:q]); x['固定资产净值'] = r2(x['固定资产原价']) - r2(x['减：累计折旧'])
            x['非流动资产合计'] = sm(['固定资产净值', '长期待摊费用']); x['资产总计'] = x['流动资产合计'] + x['非流动资产合计']; q = B_.index('流动负债合计'); x['流动负债合计'] = sm(B_[:q]); x['负债合计'] = x['流动负债合计'] + x['长期借款']; x['所有者权益合计'] = sm(['实收资本', '未分配利润']); x['负债和所有者权益总计'] = x['负债合计'] + x['所有者权益合计']; X[i, e] = x
    ws = '资产负债表'; i = sel if sel is not None else NC; L = 4 + max(len(ASSETS_), len(LIABS))
    for items, cols in ((ASSETS_, 'ABC'), (LIABS, 'DEF')):
        for k, t in enumerate(items):
            r = L if k == len(items) - 1 else 5 + k; c.eq(ws, f'{cols[0]}{r}', t); c.eq(ws, f'{cols[1]}{r}', X[i, 1][t], t + ' 期末', .021); c.eq(ws, f'{cols[2]}{r}', X[i, 0][t], t + ' 年初', .021)
    for k, t in enumerate(ASSETS_ + LIABS):
        for z in range(NC + 1):
            c.eq(ws, f'{CL(9 + z)}{5 + k}', X[z, 1][t], f'对照 {t} {z}', .021)
    c.text(ws, f'A{L + 1}', '✔ 期末平衡　✔ 年初平衡'); return X


def income(c, w, sel, bk):
    ws = '利润表'; m0 = 5 + 2 * (NC + 1) + 1
    for k, (t, d, _) in enumerate(PL):
        r = 5 + k; c.eq(ws, f'B{r}', w.pl(sel, d, w.beg, w.end), t + ' 本月', .06); c.eq(ws, f'C{r}', w.pl(sel, d, w.y0, w.end), t + ' 本年', .06)
        for i in range(NC + 1):
            co = i if i < NC else None; c.eq(ws, f'{CL(5 + i)}{r}', w.pl(co, d, w.beg, w.end), f'{t} 本月 {i}', .06); c.eq(ws, f'{CL(6 + NC + i)}{r}', w.pl(co, d, w.y0, w.end), f'{t} 本年 {i}', .06)
        for m in range(1, 13):
            c.eq(ws, f'{CL(m0 + m - 1)}{r}', w.pl(sel, d, *w.month(m)) if m <= w.mo else 0, f'{t} {m}月', .06)
    c.text(ws, f'A{5 + len(PL) + 2}', '✔')


def funds(c, w, sel, per, biz):
    """biz：[(名称, [(日期, 账户, 哪家的业绩, 金额)])]——不经过资金流水的收款"""
    m, ws = w.m, '资金汇总'; a, b = w.span(per); recs = [(d, x, co, v, 1, None, nm) for nm, L in biz for d, x, co, v in L]; sg = {nm: 1 if i == 0 else -1 for i, (nm, _) in enumerate(biz)}
    for z in m.M:
        recs.append((z['day'], z['a'], z['co'], z['v'], {None: 1, 0: 1, 1: 2, 2: 3}[z['sx']], z, LOST_ if not z['cat'] or z['k'] == XFER and not z['o'] else z['cat']))
        if z['o']:
            recs.append((z['day'], z['o'], None, -z['v'], 4, z, None))
    def line(r, on, a, b, op, skip=False):
        """on(账户名) → 算不算"""
        F = Co.Counter()
        F['B'] = op + sum(v for d, x, _, v, *_ in recs if on(x) and d < a)
        for d, x, _, v, sx, z, nm in recs:
            if not (on(x) and a <= d <= b):
                continue
            sr, zc = (z['sr'], z['zo']) if z else (v, 0) if sg[nm] > 0 else (0, -v)
            if sx == 1: F['C'] += sr; F['D'] += zc
            elif sx == 2: F['F'] += sr; F['G'] += zc
            elif sx == 3: F['H'] += sr; F['I'] += zc
            else: F['H'] += zc; F['I'] += sr
        F['E'] = F['C'] - F['D']; F['J'] = F['B'] + F['E'] + F['F'] - F['G'] + F['H'] - F['I']
        for q in 'BCDEFGHIJ':
            c.eq(ws, f'{q}{r}', 0 if skip else F[q], f'第{r}行 {q}', .02)
        return F
    own = dict(zip(m.acc, m.acco)); opn = {x[1]: N(x[3]) for x in m.d['账户']}; tot = lambda q: sum(opn[x] for x in m.acc if q(x))
    for i in range(NC + 1):
        on = (lambda x, i=i: own[x] == i) if i < NC else (lambda x: True); line(5 + i, on, a, b, tot(on))
    r = 5 + NC + 3 + 2; mine = [x for x in m.acc if sel is None or own[x] == sel]
    for k in range(N_ACC):
        if k < len(mine):
            c.eq(ws, f'A{r + k}', mine[k]); line(r + k, lambda x, q=mine[k]: x == q, a, b, opn[mine[k]])
        elif k < len(mine) + 3:
            c.eq(ws, f'A{r + k}', ''); c.eq(ws, f'J{r + k}', 0)
    r += N_ACC; on = lambda x: x in mine; line(r, on, a, b, tot(on)); r += 2 + 2
    for k in range(1, 13):
        line(r + k - 1, on, *w.month(k), tot(on), k > w.mo)
    r += 12 + 2 + 2; names = [nm for nm, _ in biz] + [None] * N_LB + [LOST_]; cats = [x[0] for x in CATS]; 
    by = Co.Counter()
    for d, x, co, v, sx, z, nm in recs:
        if a <= d <= b and sx != 4 and not (z and z['k'] == XFER and nm != LOST_) and co is not None:
            by[nm, co] += v
    seen = Co.Counter()
    while True:
        t = c.v(ws, f'A{r}')
        if t and str(t).startswith('合计'):
            break
        if t:
            for i in range(GY):
                c.eq(ws, f'{CL(3 + i)}{r}', r2(by[t, i]), f'类别 {t} {i}')
            c.eq(ws, f'{CL(3 + GY)}{r}', r2(sum(by[t, i] for i in range(GY))), f'类别 {t} 合计', .02)
            seen[t] += 1
        r += 1
    for (nm, i), v in by.items():
        if abs(v) > .004 and not seen[nm]:
            c.bad.append((c.tag, ws, '三', '没列出来的类别', nm, v))
    c.text(ws, f'{CL(4 + GY)}{r}', '✔')


def short(got, want, n, day=lambda x: x[0]):
    """清单跟该有的不一样＝True。超过 n 笔的只列最早的 n 笔：天数要对，每一笔都要是真的"""
    return len(got) != min(n, len(want)) or [day(x) for x in got] != sorted(map(day, want))[:n] or bool(Co.Counter(got) - Co.Counter(want))


def account(c, w, acc, a, b, rows):
    """rows：[(日期, 收入, 支出)] 这个账户所有的"""
    ws, m = '账户明细', w.m; opn = {x[1]: N(x[3]) for x in m.d['账户']}[acc]; bal = opn + sum(p - q for d, p, q in rows if d < a); L = sorted([x for x in rows if a <= x[0] <= b], key=lambda x: x[0]); c.eq(ws, 'H6', bal, '期初')
    got = []; r = 7
    while c.v(ws, f'A{r}') not in (None, ''):
        got.append((c.v(ws, f'B{r}'), r2(N(c.v(ws, f'F{r}'))), r2(N(c.v(ws, f'G{r}'))))); bal += N(c.v(ws, f'F{r}')) - N(c.v(ws, f'G{r}')); c.eq(ws, f'H{r}', bal, '余额'); r += 1
    want = [(d, r2(p), r2(q)) for d, p, q in L]; c.n += len(want)
    if short(got, want, kit_v.N_ZM):
        c.bad.append((c.tag, ws, 'A7', f'{acc} 明细', len(got), len(want)))
    c.eq(ws, 'F6', sum(x[1] for x in want), '收入合计'); c.eq(ws, 'G6', sum(x[2] for x in want), '支出合计')


def party(c, w, name, co, side):
    m = w.m; src = m.AP if side == 2 else m.AR_; R = []; one = lambda v: r2(v); O = {}
    p0, p1 = w.party(co, side, w.prev), w.party(co, side, w.end)
    units = m.units + ['（单位没登记）']
    for i, u in enumerate(units, 1):
        L = src.get((co, u), []) if u != units[-1] else m.lost.get((co, side), []); up = lambda a, b, f: sum((-v if side == 2 and f else v) if not f else -v for d, v, g in L if d and a <= d <= b and g == f)
        x0, x1 = p0.get(u, 0), p1.get(u, 0); inc = r2(up(w.y0, w.end, 0)); pay = r2(x0 + inc - x1); mi, mp = r2(up(w.beg, w.end, 0)), r2(up(w.beg, w.end, 1))
        if not (x0 or x1 or inc or pay):
            continue
        rec = lambda n: 0 if x1 <= 0 else sum(v for d, v, g in L if d and g == 0 and w.end - dt.timedelta(n) < d <= w.end); s3, s6, s9 = rec(30), rec(60), rec(90)
        a3 = r2(max(0, min(x1, s3))); a6 = r2(max(0, min(x1, s6) - a3)); a9 = r2(max(0, min(x1, s9) - a3 - a6)); R.append((x1 - i / 1e6, u, [x0, inc, pay, x1, mi, mp, a3, a6, a9, r2(max(0, x1) - a3 - a6 - a9)]))
    R.sort(key=lambda z: -z[0])
    for k, (_, u, v) in enumerate(R):
        c.eq(name, f'B{6 + k}', u)
        for q, x in zip('CDEFGHIJKL', v):
            c.eq(name, f'{q}{6 + k}', x, f'{u} {q}')
    c.eq(name, f'B{6 + len(R)}', '', '多出来的行'); return R


def assets(c, w, sel):
    ws = '资产折旧'; A = [x for x in w.m.A if (sel is None or x['co'] == sel) and x['day'] <= w.end and (x['zp'] is None or YM(x['zp']) >= w.y * 100 + 1)]
    for k, x in enumerate(A):
        r = 6 + k; cum = lambda ym: x['y0'] + sum(v for y, v in x['mon'].items() if y <= ym); gone = x['zp'] is not None and YM(x['zp']) <= YM(w.end); d0, d1, dp = cum(w.y * 100), cum(YM(w.end)), cum(YM(w.end) - (1 if w.mo > 1 else 89)); zz = x['zp']
        if zz and YM(zz) <= YM(w.end):
            pass
        c.eq(ws, f'B{r}', x['mc']); c.eq(ws, f'F{r}', 0 if gone else x['bp'], x['mc'] + ' 原值'); c.eq(ws, f'H{r}', d0, x['mc'] + ' 年初已提'); c.eq(ws, f'I{r}', d1 - dp, x['mc'] + ' 本月'); c.eq(ws, f'J{r}', d1 - d0, x['mc'] + ' 本年'); c.eq(ws, f'K{r}', 0 if gone else d1, x['mc'] + ' 累计'); c.eq(ws, f'L{r}', 0 if gone else x['bp'] - d1, x['mc'] + ' 净值')
    c.eq(ws, f'B{6 + len(A)}', '', '多出来的行')



def wages(c, w, sel):
    """sel：0、1 两家，2 共用，3 全部"""
    m, ws = w.m, '工资汇总'; on = lambda z: sel == 3 or z['co'] == sel; L = [z for z in m.G if z['ym'] == w.y * 100 + w.mo and (on(z) or sel < 2 and z['co'] == 2)] if False else [z for z in m.G if z['ym'] == w.y * 100 + w.mo and on(z)]
    for k, z in enumerate(L):
        r = 7 + k; c.eq(ws, f'B{r}', z['w']); c.eq(ws, f'C{r}', m.co[z['co']])
        for q, t in zip('EFGHIJKLMNO', '底业提补扣应个税实公总'):
            c.eq(ws, f'{q}{r}', z[t], f"{z['w']} {t}")
    c.eq(ws, f'B{7 + len(L)}', '', '多出来的行'); m0 = 8 + N_YG + 2
    for k in range(1, 13):
        r = m0 + k - 1; a, b = w.month(k); G = [z for z in m.G if z['ym'] == w.y * 100 + k and on(z)] if k <= w.mo else []; s = lambda t: sum(z[t] for z in G); every = [z for z in m.G if z['ym'] == w.y * 100 + k]
        for q, v in zip('CEFGHIJK', (len(G), s('应'), s('提'), s('个'), s('税'), s('实'), s('公'), s('总'))):
            c.eq(ws, f'{q}{r}', v, f'{k}月 {q}')
        c.eq(ws, f'M{r}', -w.bal(None, WG, b) if k <= w.mo else 0, f'{k}月 还没付'); c.eq(ws, f'L{r}', w.flow(None, WG, a, b) + sum(z['总'] - z['税'] for z in every) if k <= w.mo else 0, f'{k}月 已付')


def analysis(c, w, sel, per):
    m, ws = w.m, '经营分析'; div = lambda a, b: a / b if abs(b) > .004 else 0; W = m.W
    def line(r, who, a, b, skip=False):
        p = lambda k: w.pl(who, k, a, b); inc = p(31) + p(32) + p(33); n = sum(1 for z in W if a <= z['day'] <= b and al(who, z['co'])); ml = inc - sum(p(k) for k in (34, 35, 36, 47, 48, 46, 37)); net = ml - sum(p(k) for k in (38, 39, 40, 41, 44, 45)) + p(42) + p(43)
        for q, v in zip('BCDEFGHIJKLMNOP', (inc, p(31), p(32), p(33), n, r2(div(p(31) + p(32), n)), p(34), div(p(32) - p(34), p(32)), ml, div(ml, inc), p(36), p(48), p(38) + p(39) + p(40) + p(41), net, div(net, inc))):
            c.eq(ws, f'{q}{r}', 0 if skip else v, f'第{r}行 {q}', .0002 if q in 'IKP' else .03)
        return inc, n
    for k in range(1, 13):
        line(4 + k, sel, *w.month(k), k > w.mo)
    line(17, sel, w.y0, w.end)
    for r0, (a, b) in ((21, (w.beg, w.end)), (27, (w.y0, w.end))):
        for i in range(NC + 1):
            line(r0 + i, i if i < NC else None, a, b)
    # 三、收入来源
    ly = lambda z: DWL.index(m.kind[z['u']]) if z['u'] else 5; T = {}
    for p, (a, b) in enumerate(((w.beg, w.end), (w.y0, w.end))):
        for i in range(6):
            L = [z for z in W if a <= z['day'] <= b and al(sel, z['co']) and min(ly(z), 4) == i] if i < 5 else []; je = sum(z['je'] for z in L) if i < 5 else w.pl(sel, 33, a, b); T[p, i] = (len(L), je, sum(z['cc'] + z['zw'] for z in L))
        tot = [sum(T[p, i][q] for i in range(6)) for q in range(3)]; C_ = 'BCDEFG' if p == 0 else 'HIJKLM'
        for i in range(7):
            n, je, cb = T[p, i] if i < 6 else tot; r = 33 + i
            for q, v in zip(C_, (n, je, div(je, tot[1]), cb, je - cb, div(je - cb, je))):
                c.eq(ws, f'{q}{r}', v, f'来源 {i} {q}', .0002 if q in 'DGJM' else .03)
            p and c.eq(ws, f'N{r}', r2(div(je if i < 6 else sum(T[p, z][1] for z in range(5)), n)), f'来源 {i} 平均每台', .03)
    bal = {i: w.party(i, 1, w.end) for i in range(NC)}
    for i in range(5):
        c.eq(ws, f'O{33 + i}', sum(v for j in range(NC) if al(sel, j) for u, v in bal[j].items() if (min(DWL.index(m.kind[u]), 4) if u in m.kind else 4) == i), f'来源 {i} 还欠')
    # 四、保本
    mon = max(1, w.mo - (m.start.month - 1 if m.start.year == w.y else 0))
    for i in range(NC + 1):
        who = i if i < NC else None; p = lambda k: w.pl(who, k, w.y0, w.end); inc = p(31) + p(32) + p(33); fx = r2(sum(p(k) for k in (36, 48, 46, 37, 38, 39, 40, 41)) / mon); rt = r2(div(100 * (inc - p(34) - p(35) - p(47)), inc)); be = r2(fx / rt * 100) if rt > 0 else 0
        for q, v in zip('BCDEF', (r2(inc / mon), fx, rt, be, r2(r2(inc / mon) - be) if be else 0)):
            c.eq(ws, f'{q}{59 + i}', v, f'保本 {i} {q}', .03 if q != 'E' else .5)
    # 排名
    a, b = w.span(per); L = [z for z in W if a <= z['day'] <= b and al(sel, z['co'])]; tot = sum(z['je'] for z in L); r = 63
    def block(r, n, rows, bare=False):
        """rows：[(名称, 几台, 工时, 配件, 成本, 右1, 右2, 先后)]"""
        rows = sorted(rows, key=lambda x: (-r2(x[7]), x[8]))[:n]
        for k, x in enumerate(rows):
            q = r + 2 + k; c.eq(ws, f'B{q}', x[0], f'第 {k + 1} 名'); inc = r2(x[2]) + r2(x[3])
            for col, v in zip('DEFGHIJK', (x[1], x[2], x[3], inc, div(inc, tot), x[4], 0 if bare else inc - r2(x[4]), 0 if bare else div(inc - r2(x[4]), inc))):
                c.eq(ws, f'{col}{q}', v, f'{x[0]} {col}', .0002 if col in 'HK' else .03)
            x[5] is not None and c.eq(ws, f'L{q}', x[5], f'{x[0]} L', .03); x[6] is not None and c.eq(ws, f'M{q}', x[6], f'{x[0]} M', .03)
        len(rows) < n and c.eq(ws, f'B{r + 2 + len(rows)}', '', '多出来的名次'); return r + 2 + n + 1
    G = lambda f: Co.OrderedDict((k, [z for z in L if f(z) == k]) for k in dict.fromkeys(f(z) for z in W if f(z) is not None and f(z) != '') if any(f(z) == k for z in L)); S = lambda Z, k: sum(z[k] for z in Z); r = 64
    un = G(lambda z: z['u'] or '（没登记的）'); rows = [(u, len(Z), S(Z, 'g'), S(Z, 'p'), S(Z, 'cc') + S(Z, 'zw'), sum(bal[j].get(u if u in m.units else '（单位没登记）', 0) for j in range(NC) if al(sel, j)), m.kind.get(u, ''), S(Z, 'je'), m.units.index(u) if u in m.units else 999) for u, Z in un.items()]; r = block(r, 15, rows)
    first = {}; [first.setdefault(z['cp'], z['i']) for z in W]; kh = {}; [kh.setdefault(z['cp'], z['kh']) for z in W]; rows = [(u, len(Z), S(Z, 'g'), S(Z, 'p'), S(Z, 'cc') + S(Z, 'zw'), r2(S(Z, 'je') / len(Z)), kh[u], S(Z, 'je'), first[u]) for u, Z in G(lambda z: z['cp']).items() if r2(S(Z, 'je')) > 0]; r = block(r, 15, rows)
    P = [z for z in m.L if a <= z['w']['day'] <= b and al(sel, z['w']['co']) and z['nm']]; seq = {}; [seq.setdefault(z['nm'].upper(), (i, z['nm'])) for i, z in enumerate(m.L)]; by = Co.defaultdict(list); [by[z['nm'].upper()].append(z) for z in P]; rows = []
    for k, Z in by.items():
        q, je, cb = S(Z, 'q'), r2(S(Z, 'je')), r2(S(Z, 'cb')); je > 0 and rows.append((seq[k][1], q, 0, je, cb, r2(je / q) if q else 0, r2(cb / q) if q else 0, je, seq[k][0]))
    r = block(r, 20, rows); rows = []
    for i, x in enumerate(m.d['员工']):
        Z = [z for z in L if x['员工'] in z['men']]; Z and rows.append((x['员工'], len(Z), S(Z, 'rn'), 0, 0, r2(S(Z, 'rn') / len(Z)), x['岗位'], S(Z, 'rn'), i))
    block(r, 10, rows, True)


def orders(c, w, sel, per, kw, no):
    m, ws = w.m, '工单毛利'; a = w.y0 if per == '本年累计' else w.beg; kw = (kw or '').strip().upper(); L = [z for z in m.W if a <= z['day'] <= w.end and al(sel, z['co']) and kw in f"{z['cp']}|{z['kh']}|{z['no']}"]
    for q, k in zip('GHIJKLP', ('g', 'p', 'je', 'cc', 'zw', 'ml', 'gs')):
        c.eq(ws, f'{q}5', sum(z[k] for z in L), f'合计 {k}', .03)
    c.eq(ws, 'O5', sum(z['ge'] for z in L if z['fs'] >= 4), '合计 估的', .03)
    for k, z in enumerate(L[:view.N_GD]):
        r = 6 + k; c.eq(ws, f'B{r}', z['day']); c.eq(ws, f'D{r}', z['no']); c.eq(ws, f'E{r}', z['cp']); c.eq(ws, f'F{r}', z['kh']); c.eq(ws, f'N{r}', FS[z['fs'] - 1] if z['fs'] else '', z['no'])
        for q, v in zip('GHIJKLMOP', (z['g'], z['p'], z['je'], z['cc'], z['zw'], z['ml'], z['ml'] / z['je'] if z['je'] else 0, z['ge'] if z['fs'] >= 4 else 0, z['gs'])):
            c.eq(ws, f'{q}{r}', v, f"{z['no']} {q}", .0002 if q == 'M' else .011)
    len(L) < view.N_GD and c.eq(ws, f'B{6 + len(L)}', '', '多出来的行'); z = next((z for z in m.W if z['no'] == no), None)
    for k in range(view.N_MX):
        r = 5 + k; p = z['parts'][k] if z and k < len(z['parts']) else None; c.eq(ws, f'R{r}', p['nm'] if p else '')
        if p:
            for q, v in zip('STUV', (p['q'], p['je'], p['uj'], p['cb'])):
                c.eq(ws, f'{q}{r}', v, f"{no} {p['nm']} {q}", .0001 if q == 'U' else .011)
            c.eq(ws, f'W{r}', ('采购明细', '参考进价', '按售价估的', '辅料，已进费用')[p['fs'] - 1]); c.eq(ws, f'X{r}', f"{p['pr']['sh']}　{p['pr']['nm']}" if p['pr'] else '')


def parts(c, w, sel, bk):
    m, ws = w.m, '配件核对'; div = lambda a, b: a / b if abs(b) > .004 else 0; tot = Co.Counter(); run = 0; cos = [i for i in range(NC) if al(sel, i)]
    for k in range(1, 13):
        r = 5 + k; M = m.MO.get(w.y * 100 + k); live = k <= w.mo; a, b = w.month(k); g = lambda t: sum(M['st'][i][t] for i in cos) if live and M else 0
        if live and not M:                                                  # 还没有资料的月份：结存照样带下去
            g = lambda t, k=k: (sum(m.MO[max(m.MO)]['st'][i]['e'] for i in cos) if t in 'be' and m.MO and w.y * 100 + k > max(m.MO) else 0)
        ge = sum(z['ge'] for z in m.W if a <= z['day'] <= b and z['fs'] >= 4 and al(sel, z['co'])) if live else 0; lx = lambda *q: sum(z['je'] for z in m.B if z['good'] and a <= z['day'] <= b and z['co'] in cos + ([2] if sel is None else []) and z['lx'] in q) if live else 0; run += g('m') - g('u') if live else 0
        for q, v in zip('CDEFGHIJKLMN', (g('b'), g('m'), g('c'), g('e'), g('u'), g('m') - g('u'), run if live else 0, ge, div(ge, g('u')), lx(2, 3), lx(4), lx(5))):
            c.eq(ws, f'{q}{r}', v, f'{k}月 {q}', .0002 if q == 'K' else .03)
        sel is not None and M and live and c.eq(ws, f'B{r}', M['st'][sel]['by'])
    # 二、查不到进价的
    by = Co.OrderedDict(); [by.setdefault(z['nm'].upper(), []).append(z) for z in m.L if z['fs'] == 3 and z['nm']]; seq = {}; [seq.setdefault(z['nm'].upper(), i) for i, z in enumerate(m.L) if z['fs'] == 3]; S = lambda Z, k: sum(z[k] for z in Z); R = sorted(by.items(), key=lambda x: (-r2(S(x[1], 'je')), seq[x[0]])); u0 = bk.pt['un']
    for k, (nm, Z) in enumerate(R[:view.N_WP_]):
        r = u0 + k; c.eq(ws, f'B{r}', Z[0]['nm'])
        for q, v in zip('CDEF', (len(Z), S(Z, 'q'), r2(S(Z, 'je')), r2(S(Z, 'cb')))):
            c.eq(ws, f'{q}{r}', v, f'{nm} {q}')
    len(R) < view.N_WP_ and c.eq(ws, f'B{u0 + len(R)}', '', '多出来的配件')
    # 三、买过的
    on = lambda z, co: w.y0 <= z <= w.end and co in cos + ([2] if sel is None else []); buy = Co.OrderedDict(); first = {}; [first.setdefault(z['id'], (i, z['nm'])) for i, z in enumerate(m.P)]
    for z in m.P:
        if z['good'] and on(z['day'], z['co']):
            buy.setdefault(z['id'], []).append(z)
    R = sorted(((k, Z) for k, Z in buy.items() if r2(S(Z, 'je')) > 0), key=lambda x: (-r2(S(x[1], 'je')), first[x[0]][0])); b0 = bk.pt['by']
    for k, (d, Z) in enumerate(R[:view.N_BY]):
        r = b0 + k; U = [z for z in m.L if z['id'] == d and on(z['w']['day'], z['w']['co'])]; q1, v1, q2 = r2(S(Z, 'q')), r2(S(Z, 'je')), r2(S(U, 'sq')); c.eq(ws, f'B{r}', first[d][1]); av = r2(v1 / q1) if q1 else 0
        for q, v in zip('CDEFGHJ', (q1, v1, q2, r2(S(U, 'je')), r2(S(U, 'cb')), q1 - q2, av)):
            c.eq(ws, f'{q}{r}', v, f'{first[d][1]} {q}')
    len(R) < view.N_BY and c.eq(ws, f'B{b0 + len(R)}', '', '多出来的配件')


def dues(c, w, per):
    m, ws = w.m, '代收代付'; pair = {}
    R = []                                                                  # (日期, 表, 第几行, 钱在哪家, 业务哪家, 代收, 代付, 使第二家多欠)
    for z in m.W:
        if z['acc'] and z['ss'] and (pc := m.acco[m.acc.index(z['acc'])]) != z['co']:
            R.append((z['day'], 1, z['i'], pc, z['co'], z['ss'], 0, z['ss'] if pc == 1 else -z['ss'], 'C' if pc == 1 else 'E'))
    for t, L in ((2, [z for z in m.B if z['good']]), (3, m.E)):
        R += [(z['day'], t, z['i'], z['zc'], z['co'], 0, z['je'], z['je'] if z['zc'] == 0 else -z['je'], 'D' if z['zc'] == 0 else 'F') for z in L if z['co'] != 2 and z['zc'] != z['co']]
    for z in m.M:
        if z['c2'] != 2 and z['c2'] != z['zc']:
            e = -z['v'] if z['zc'] == 0 else z['v']
            if z['o']:
                R.append((z['day'], 4, z['i'], z['zc'], z['c2'], 0, abs(z['v']), e, 'G'))
            else:
                R += [(z['day'], 4, z['i'], z['zc'], z['c2'], z['sr'], z['zo'], e, None)]
    for k in range(1, 13):
        a, b = w.month(k); live = k <= w.mo; now = [x for x in R if a <= x[0] <= b] if live else []; F = Co.Counter()
        for x in now:
            if x[8]: F[x[8]] += x[7]
            else:
                F['C' if x[3] == 1 else 'E'] += x[5] * (1 if x[3] == 1 else -1); F['D' if x[3] == 0 else 'F'] += x[6] * (1 if x[3] == 0 else -1)
        M = m.MO.get(w.y * 100 + k); F['H'] = M['paid'][0] - M['h1'] if live and M else 0
        for q in 'CDEFGH':
            c.eq(ws, f'{q}{5 + k}', F[q], f'{k}月 {q}', .03)
        c.eq(ws, f'B{5 + k}', m.peer(0, a - dt.timedelta(1)) if live else 0, f'{k}月初欠', .03); c.eq(ws, f'I{5 + k}', m.peer(0, b) if live else 0, f'{k}月底欠', .03); r = 22 + k
        for q, v in zip('BDEFHI', (M['hz'], M['bl'] if M['hz'] else 0, M['h1'], M['hz'] - M['h1'], M['paid'][0], M['paid'][1]) if live and M else (0,) * 6):
            c.eq(ws, f'{q}{r}', v, f'共用 {k}月 {q}', .0001 if q == 'D' else .03)
    c.text(ws, 'A19', '✔'); a = w.y0 if per == '本年累计' else w.beg; L = sorted(x for x in [x[:8] for x in R] if a <= x[0] <= w.end)
    for k, x in enumerate(L[:view.N_DD]):
        r = 40 + k; c.eq(ws, f'B{r}', x[0]); c.eq(ws, f'F{r}', m.co[x[3]]); c.eq(ws, f'G{r}', m.co[x[4]])
        for q, v in zip('HIJ', x[5:]):
            c.eq(ws, f'{q}{r}', v, f'第 {k + 1} 笔 {q}')
    len(L) < view.N_DD and c.eq(ws, f'B{40 + len(L)}', '', '多出来的行')


def expense(c, w, sel):
    """sel：0、1、2 共用、3 全部"""
    m, ws = w.m, '费用明细'; cost = [k for k in PLC if k not in INC]; cats = {x[0]: KMD[x[2]] for x in CATS}; on = lambda co: sel == 3 or co == sel; got = {}
    for r in range(9, 90):
        t = c.v(ws, f'A{r}')
        if t: got[t] = r
    def line(t, f):
        r = got.get(t); V = [r2(f(*w.month(k))) if k <= w.mo else 0 for k in range(1, 13)]
        if r is None:
            any(V) and c.bad.append((c.tag, ws, '', '没列出来', t, V)); return V
        for k, v in enumerate(V):
            c.eq(ws, f'{CL(3 + k)}{r}', v, f'{t} {k + 1}月', .03)
        c.eq(ws, f'B{r}', sum(V), t + ' 本年', .05); return V
    bt = lambda q: lambda a, b: sum(z['je'] for z in m.B if z['good'] and a <= z['day'] <= b and on(z['co']) and z['lx'] == q); dep = lambda a, b: sum(z['mon'].get(YM(a), 0) for z in m.A if on(z['co']))
    def part(a, b):
        M = m.MO.get(YM(a)); return (sum(M['st'][i]['c'] for i in range(NC) if on(i)) if M else 0) + sum(0 for _ in ())
    sh = lambda a, b: sum(z['je'] for z in m.B if z['good'] and a <= z['day'] <= b and z['co'] == 2 and z['lx'] == 1) if on(2) else 0; V = [line('配件成本', lambda a, b: part(a, b) + sh(a, b))] + [line(t, bt(q)) for t, q in (('辅料（采购明细里的）', 2), ('工具（采购明细里的）', 3), ('外协、运费（采购明细里的）', 4), ('伙食（采购明细里的）', 5))]
    V += [line('工资、单位社保（工资表）', lambda a, b: sum(z['总'] for z in m.G if a <= z['day'] <= b and on(z['co']))), line('设备折旧、装修摊销（固定资产）', dep), line('卖掉、报废资产的损失', lambda a, b: sum(z['bp'] - z['y0'] - sum(z['mon'].values()) for z in m.A if z['zp'] and a <= z['zp'] <= b and on(z['co'])))]
    isc = lambda k: 34 <= k <= 48 and k not in (42, 43); V += [line('其他分录', lambda a, b: sum(z['m'] * (isc(z['a']) - isc(z['b'])) for z in m.F if a <= z['day'] <= b and on(z['co']))), line('没登记、选错的（算直接成本）', lambda a, b: sum(z['je'] for z in m.E if a <= z['day'] <= b and on(z['co']) and not isc(cats.get(z['cat'], 0))))]
    for t, k in cats.items():
        if isc(k):
            V.append(line(t, lambda a, b: sum(z['je'] for z in m.E if z['cat'] == t and a <= z['day'] <= b and on(z['co'])) - sum(z['v'] for z in m.M if z['cat'] == t and a <= z['day'] <= b and on(z['c2']))))
    S = [sum(x) for x in zip(*V)]; mine = [0] * 12
    for k in range(12):
        M = m.MO.get(w.y * 100 + k + 1); mine[k] = sum(v for q, v in (M['a'] if sel == 0 else M['b']).items() if q not in INC) if M and sel < 2 and k < w.mo else 0
        c.eq(ws, f'{CL(3 + k)}5', S[k], f'合计 {k + 1}月', .05); c.eq(ws, f'{CL(3 + k)}6', mine[k], f'分到 {k + 1}月', .05); c.eq(ws, f'{CL(3 + k)}7', S[k] + mine[k], f'一共 {k + 1}月', .05)
    sel != 2 and c.text(ws, 'A8', '✔')


def invoices(c, w, sel, e, bk):
    m, ws = w.m, '发票跟进'; us = m.units + [None]; cos = [i for i in range(NC) if al(sel, i)]; due = [(z['day'], z['u'], z['je']) for z in m.W if z['co'] in cos] if e == 1 else [(z['day'], z['u'], z['je']) for z in m.B if z['good'] and z['zc'] in cos] + [(z['day'], z['u'], z['je']) for z in m.E if z['zc'] in cos] + [(z['day'], z['u'], z['bp']) for z in m.A if z['co'] in cos and not z['old']]; got = [(z['day'], z['u'], z['je']) for z in m.V if z['e'] == e and z['co'] in cos]; R = []
    o = Co.Counter(); [o.update({u: v}) for j, u, s_, v in m.d['往来期初'] if j in cos and s_ == QW[e - 1]]; q = lambda L, u, a, b: r2(sum(v for d, x, v in L if x == u and (a is None or d >= a) and d <= b))
    for i, u in enumerate(us, 1):
        a0 = r2(o[u] + q(due, u, None, w.prev) - q(got, u, None, w.prev)); d1, g1 = q(due, u, w.y0, w.end), q(got, u, w.y0, w.end)
        if a0 or d1 or g1:
            R.append(((abs(a0 + d1 - g1) if u else -1) - i / 1e6, u, (a0, d1, g1, a0 + d1 - g1, q(due, u, w.beg, w.end), q(got, u, w.beg, w.end))))
    R.sort(key=lambda x: -x[0])
    for k, (_, u, V) in enumerate(R):
        c.eq(ws, f'B{bk.fpl + k}', u or '（单位没登记）')
        for x, v in zip('CDEFGH', V):
            c.eq(ws, f'{x}{bk.fpl + k}', v, f'{u} {x}', .03)
    c.eq(ws, f'B{bk.fpl + len(R)}', '', '多出来的行')
    for k in range(1, 13):
        r = bk.fpm + k - 1; a, b = w.month(k); live = k <= w.mo; iv = lambda z_, t: sum(z[t] for z in m.V if z['e'] == z_ and z['co'] in cos and a <= z['day'] <= b) if live else 0
        for x, v in zip('CDEFGHI', (iv(1, 'je') - iv(1, 'se'), iv(1, 'se'), iv(1, 'je'), iv(2, 'je') - iv(2, 'se'), iv(2, 'se'), iv(2, 'je'), iv(1, 'se') - iv(2, 'se'))):
            c.eq(ws, f'{x}{r}', v, f'发票 {k}月 {x}', .03)
        live_ = lambda L: sum(v for d, x, v in L if a <= d <= b) if live else 0; buy = [(z['day'], z['u'], z['je']) for z in m.B if z['good'] and z['zc'] in cos] + [(z['day'], z['u'], z['je']) for z in m.E if z['zc'] in cos] + [(z['day'], z['u'], z['bp']) for z in m.A if z['co'] in cos and not z['old']]; c.eq(ws, f'J{r}', live_([(z['day'], z['u'], z['je']) for z in m.W if z['co'] in cos]), f'应开 {k}月', .03); c.eq(ws, f'K{r}', live_(buy), f'应收票 {k}月', .03)


def statement(c, w, co, u, e, lo, hi):
    m, ws = w.m, '对账单'; lo, hi = max(m.start, lo or w.y0), hi or w.end; L = (m.AR_ if e == 1 else m.AP).get((co, u), []); bal = sum(v for d, v, f in L if d is None or d < lo); c.eq(ws, 'I6', bal, '期初'); now = sorted([x for x in L if x[0] and lo <= x[0] <= hi], key=lambda x: x[0]); up, dn = sum(v for _, v, f in now if f == 0), -sum(v for _, v, f in now if f == 1)
    c.eq(ws, 'G6', up, '增加合计', .02); c.eq(ws, 'H6', dn, '收付合计', .02); got = []; r = 7
    while c.v(ws, f'A{r}') not in (None, ''):
        g, h = N(c.v(ws, f'G{r}')), N(c.v(ws, f'H{r}')); got.append((c.v(ws, f'B{r}'), r2(g - h))); bal += g - h; c.eq(ws, f'I{r}', bal, '余额', .02); r += 1
    want = [(d, r2(v)) for d, v, f in now]; c.n += len(want); short(got, want, view.N_DZ) and c.bad.append((c.tag, ws, 'A7', f'{u} 明细', got[:5], want[:5])); c.text(ws, 'C2', f'{hi.year}年{hi.month}月{hi.day}日止')


def trial(c, w, sel, bk):
    """月初、本月借贷、本年借贷、月底；损益每月结转"""
    m, ws = w.m, '科目余额表'; cos = [i for i in range(NC) if al(sel, i)]; gross = lambda k, e, a, b: sum(x[4] for x in m.JV if x[1] in cos and x[2] == k and x[3] == e and a <= x[0] <= b); pre = w.beg - dt.timedelta(1); inc = [k for k in PLC_ if k in INC]; cost = [k for k in PLC_ if k not in INC]; fl = lambda k, a, b: w.flow(sel, k, a, b); dec = w.mo == 12
    P = {i: -sum(w.flow(i, k, w.y0, w.end) for k in PLC_) for i in cos}; up, dn = (sum(max(0, v) for v in P.values()), sum(max(0, -v) for v in P.values())) if dec else (0, 0); eq0 = -sum(a for d, co, k, a, _ in m.J if d is None and co in cos)
    for n_, k in enumerate([x[0] for x in KMB]):
        r = 6 + n_; md, mc, yd, yc = gross(k, '借', w.beg, w.end), gross(k, '贷', w.beg, w.end), gross(k, '借', w.y0, w.end), gross(k, '贷', w.y0, w.end)
        if k in PLC_:
            b0 = b1 = 0; md = mc = gross(k, '贷', w.beg, w.end) - gross(k, '借', w.beg, w.end) if k in INC else gross(k, '借', w.beg, w.end) - gross(k, '贷', w.beg, w.end); yd = yc = gross(k, '贷', w.y0, w.end) - gross(k, '借', w.y0, w.end) if k in INC else gross(k, '借', w.y0, w.end) - gross(k, '贷', w.y0, w.end)
            if k in INC: md = mc = max(gross(k, '贷', w.beg, w.end), md) if False else mc
        elif k == BNL:
            i1, c1, i2, c2 = (-sum(fl(z, w.beg, w.end) for z in inc), sum(fl(z, w.beg, w.end) for z in cost), -sum(fl(z, w.y0, w.end) for z in inc), sum(fl(z, w.y0, w.end) for z in cost)); md, mc, yd, yc = c1 + up, i1 + dn, c2 + up, i2 + dn; b0 = sum(w.flow(sel, z, w.y0, pre) for z in PLC_) if w.mo > 1 else 0; b1 = 0 if dec else -sum(P.values())
        elif k == DIV:
            was = eq0 + sum(w.bal(sel, z, w.prev) for z in PLC_); b0 = w.bal(sel, DIV, pre) + was; b1 = w.bal(sel, DIV) + was - (sum(P.values()) if dec else 0); md += dn; mc += up; yd += dn; yc += up
        else:
            b0, b1 = w.bal(sel, k, pre), w.bal(sel, k)
        for q, v in zip('CDEFGHIJ', (max(0, b0), max(0, -b0), md, mc, yd, yc, max(0, b1), max(0, -b1))):
            c.eq(ws, f'{q}{r}', v, f'科目 {k} {q}', .05)
    c.text(ws, f'A{6 + len(KMB) + 1}', '✔')


def voucher_list(c, w, co):
    """凭证清单：每个科目的借贷加起来要等于独立记的；每张凭证借贷相等；凭证号连续"""
    m, ws = w.m, '记账凭证'; S = Co.defaultdict(Co.Counter); by = Co.Counter(); r = 6; name = {x[1]: x[0] for x in KMB}; last = 0; n1 = 0
    while c.v(ws, f'B{r}') not in (None, ''):
        no = int(str(c.v(ws, f'B{r}'))[2:]); k = name.get(str(c.v(ws, f'D{r}'))); d, e = N(c.v(ws, f'G{r}')), N(c.v(ws, f'H{r}')); S[k]['借'] += d; S[k]['贷'] += e; by[no] += d - e; (no in (last, last + 1)) or c.bad.append((c.tag, ws, f'B{r}', '凭证号跳号', no, last)); last = no; r += 1
    c.n += len(by); [c.bad.append((c.tag, ws, '', f'第 {no} 号借贷不平', v, 0)) for no, v in by.items() if abs(v) > .011]; on = [x for x in m.JV if x[1] == co and w.beg <= x[0] <= w.end]
    for k in [x[0] for x in KMB]:
        d, e = (sum(x[4] for x in on if x[2] == k and x[3] == z) for z in ('借', '贷'))
        if k in PLC_ or k in (BNL, DIV):
            net = (S[k]['借'] - S[k]['贷']); want = 0 if k in PLC_ else None
            if k == BNL: want = sum(w.flow(co, z, w.beg, w.end) for z in PLC_) - (sum(w.flow(co, z, w.y0, w.end) for z in PLC_) if w.mo == 12 else 0)
            if k == DIV: want = d - e + (sum(w.flow(co, z, w.y0, w.end) for z in PLC_) if w.mo == 12 else 0)
            c.n += 1; abs(net - want) > .05 and c.bad.append((c.tag, ws, '', f'凭证 {k} 净额', net, want)); continue
        for z, v in (('借', d), ('贷', e)):
            c.n += 1; abs(S[k][z] - v) > .05 and c.bad.append((c.tag, ws, '', f'凭证 {k} {z}', r2(S[k][z]), r2(v)))
    c.text(ws, 'A4', '✔'); one = len([z for z in m.M if w.beg <= z['day'] <= w.end and z['v'] and co in (z['zc'], z['c2'])]) + len([z for z in m.E if w.beg <= z['day'] <= w.end and z['je'] and co in (z['co'], z['zc'])]) + len([z for z in m.A if w.beg <= z['day'] <= w.end and not z['old'] and z['co'] == co]) + len([z for z in m.F if w.beg <= z['day'] <= w.end and z['m'] and z['co'] == co]); c.eq('_凭证', 'B2', one, '逐笔几张'); return last


def home(c, w, X):
    ws, m = '首页', w.m
    for i in range(NC + 1):
        co = i if i < NC else None; r = 9 + i; x = X[i, 1]; n = sum(1 for z in m.W if w.beg <= z['day'] <= w.end and al(co, z['co'])); inc = lambda a, b: sum(w.pl(co, k, a, b) for k in (31, 32, 33)); net = lambda a, b: w.pl(co, PL[-1][1], a, b)
        for q, v in zip('CDEFGHIJKL', (x['货币资金'], n, inc(w.beg, w.end), net(w.beg, w.end), inc(w.y0, w.end), net(w.y0, w.end), x['应收账款'], x['应付账款'], x[INNER[0]] - x[INNER[1]], x['存货（配件）'])):
            c.eq(ws, f'{q}{r}', v, f'首页 {i} {q}', .06)


def totals(c, bk):
    """合计那一行＝下面（上面）各行加起来"""
    def t(ws, r, cols, a, b):
        for q in cols:
            c.eq(ws, f'{q}{r}', sum(N(c.v(ws, f'{q}{i}')) for i in range(a, b + 1)), f'{ws} 合计行 {q}', .05)
    t('应收应付', 5, 'CDEFGHIJKL', 6, 6 + N_DW); t('工资汇总', 6, 'EFGHIJKLMNO', 7, 6 + N_YG); t('工资汇总', 8 + N_YG + 14, 'CEFGHIJKL', 8 + N_YG + 2, 8 + N_YG + 13); t('资产折旧', 5, 'FGHIJKL', 6, 5 + bk.caps_gd); t('配件核对', 18, 'DEGHJLMN', 6, 17); t('代收代付', 18, 'CDEFGH', 6, 17); t('代收代付', 35, 'BEFHI', 23, 34)
    t('发票跟进', bk.fpl - 1, 'CDEFGH', bk.fpl, bk.fpl + N_DW); t('发票跟进', bk.fpm + 12, 'CDEFGHIJK', bk.fpm, bk.fpm + 11); t('科目余额表', 6 + len(KMB), 'CDEFGHIJ', 6, 5 + len(KMB)); t('经营分析', 39, 'BCEFHIKLO', 33, 38)
