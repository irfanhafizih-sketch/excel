"""两套模板共用的对数：报表本每一格跟 check.Model 独立算的比。"""
import datetime as dt, collections as Co, calendar
import openpyxl
from lay import *
from check import r2, N, YM
import kit_v
import build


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


def balance_items(w, co, day, both=False):
    """资产负债表每一项（co＝None 合计：公司之间互相欠的抵掉）"""
    if co is None:
        x = Co.Counter()
        for c in range(NC):
            for k, v in balance_items(w, c, day, both).items():
                x[k] += 0 if k in ('应收内部公司', '应付内部公司') else v
        return x
    b = lambda k: r2(w.bal(co, k, day)); ap = w.party(co, 2, day).values(); x = Co.Counter()
    x['货币资金'], x['平台待结算款'], x['存货'], x['固定资产原价'], x['减：累计折旧'], x['长期待摊费用'] = sum(b(k) for k in kit_v.CASHES if k != PLAT), b(PLAT), b(STK), b(FA), -b(AD), b(LT)
    x['预付账款'], x['应付账款'] = -sum(v for v in ap if v < 0), sum(v for v in ap if v > 0); o1, o2, tx = b(OR_), b(OP_), b(TX)
    x['其他应收款'] = max(0, o1) + max(0, o2); x['其他应付款'] = max(0, -o1) + max(0, -o2); x['其他流动资产（预缴税费）'], x['应交税费'] = max(0, tx), max(0, -tx)
    x['短期借款'], x['应付职工薪酬'], x['长期借款'], x['实收资本'] = -b(SB), -b(WG), -b(LB_), -b(CAP_)
    peers = w.m.peer(co, day); x['应收内部公司'], x['应付内部公司'] = sum(max(0, v) for v in peers), sum(max(0, -v) for v in peers)
    op = sum(a for c, k, a in ((c, k, a) for d, c, k, a, _ in w.m.J if d is None and c == co)); x['未分配利润'] = op_equity(w.m, co) - sum(w.bal(co, k, day) for k in PLC_) - b(DIV)
    return x


LOST_ = '没登记的类别、转账没选对方'
PLC_ = [x for t, x, _ in PL if isinstance(x, int)]


def op_equity(m, co):
    """期初未分配利润：期初资产－负债－实收资本"""
    return sum(a for d, c, k, a, _ in m.J if d is None and c == co)


def balance_sheet(c, w, sel, bk, extra):
    """extra(w, co, day) → 这一套自己的项目"""
    X = {}
    for e, day in ((1, w.end), (0, w.prev)):
        for i in range(NC + 1):
            co = i if i < NC else None; x = balance_items(w, co, day)
            for k, v in extra(w, co, day).items():
                x[k] = v
            sm = lambda L: sum(r2(x[t]) for t in L); A, B_ = bk.bs_a, bk.bs_l; q = A.index('流动资产合计'); x['流动资产合计'] = sm(A[:q]); x['固定资产净值'] = r2(x['固定资产原价']) - r2(x['减：累计折旧'])
            x['非流动资产合计'] = sm(A[A.index('固定资产净值'):A.index('非流动资产合计')]); x['资产总计'] = x['流动资产合计'] + x['非流动资产合计']
            q = B_.index('流动负债合计'); x['流动负债合计'] = sm(B_[:q]); x['负债合计'] = x['流动负债合计'] + sm(B_[q + 1:B_.index('负债合计')]); x['所有者权益合计'] = sm(['实收资本', '未分配利润']); x['负债和所有者权益总计'] = x['负债合计'] + x['所有者权益合计']
            X[i, e] = x
    ws = '资产负债表'; i = sel if sel is not None else NC; L = 4 + max(len(bk.bs_a), len(bk.bs_l))
    for items, cols in ((bk.bs_a, 'ABC'), (bk.bs_l, 'DEF')):
        for k, t in enumerate(items):
            r = L if k == len(items) - 1 else 5 + k; c.eq(ws, f'{cols[0]}{r}', t); c.eq(ws, f'{cols[1]}{r}', X[i, 1][t], t + ' 期末', .021); c.eq(ws, f'{cols[2]}{r}', X[i, 0][t], t + ' 年初', .021)
    for k, t in enumerate(bk.bs_a + bk.bs_l):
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
    m, ws = w.m, '资金汇总'; a, b = w.span(per); recs = [(d, x, co, v, 1, None, nm) for nm, L in biz for d, x, co, v in L]
    for z in m.M:
        recs.append((z['day'], z['a'], z['co'], z['amt'], {None: 1, 0: 1, 1: 2, 2: 3}[z['sx']], z, LOST_ if not z['cat'] or z['k'] == XFER and z['o'] not in m.acc else z['cat']))
        if z['k'] == XFER and z['o'] in m.acc:
            recs.append((z['day'], z['o'], None, -z['amt'], 4, z, None))
    def line(r, on, a, b, op, skip=False):
        """on(账户名) → 算不算"""
        F = Co.Counter()
        F['B'] = op + sum(v for d, x, _, v, *_ in recs if on(x) and d < a)
        for d, x, _, v, sx, z, nm in recs:
            if not (on(x) and a <= d <= b):
                continue
            sr, zc = (z['sr'], z['zc_']) if z else (v, 0)
            if sx == 1: F['C'] += sr; F['D'] += zc
            elif sx == 2: F['F'] += sr; F['G'] += zc
            elif sx == 3: F['H'] += sr; F['I'] += zc
            else: F['H'] += zc; F['I'] += sr
        F['E'] = F['C'] - F['D']; F['J'] = F['B'] + F['E'] + F['F'] - F['G'] + F['H'] - F['I']
        for q in 'BCDEFGHIJ':
            c.eq(ws, f'{q}{r}', 0 if skip else F[q], f'第{r}行 {q}', .02)
        return F
    own = dict(zip(m.acc, m.acco)); opn = {x[1]: x[3] for x in m.d['账户']}; tot = lambda q: sum(opn[x] for x in m.acc if q(x))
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
    r += 12 + 2 + 2; names = [nm for nm, _ in biz] + [None] * N_LB + [LOST_]; cats = [x[0] for x in CATS]; T = [0] * (NC + 1)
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
            for i in range(NC):
                c.eq(ws, f'{CL(3 + i)}{r}', r2(by[t, i]), f'类别 {t} {i}')
            seen[t] += 1
        r += 1
    for (nm, i), v in by.items():
        if abs(v) > .004 and not seen[nm]:
            c.bad.append((c.tag, ws, '三', '没列出来的类别', nm, v))
    c.text(ws, f'{CL(4 + NC)}{r}', '✔')


def short(got, want, n, day=lambda x: x[0]):
    """清单跟该有的不一样＝True。超过 n 笔的只列最早的 n 笔：天数要对，每一笔都要是真的"""
    return len(got) != min(n, len(want)) or [day(x) for x in got] != sorted(map(day, want))[:n] or bool(Co.Counter(got) - Co.Counter(want))


def account(c, w, acc, a, b, rows):
    """rows：[(日期, 收入, 支出)] 这个账户所有的"""
    ws, m = '账户明细', w.m; opn = {x[1]: x[3] for x in m.d['账户']}[acc]; bal = opn + sum(p - q for d, p, q in rows if d < a); L = sorted([x for x in rows if a <= x[0] <= b], key=lambda x: x[0]); c.eq(ws, 'H6', bal, '期初')
    got = []; r = 7
    while c.v(ws, f'A{r}') not in (None, ''):
        got.append((c.v(ws, f'B{r}'), r2(N(c.v(ws, f'F{r}'))), r2(N(c.v(ws, f'G{r}'))))); bal += N(c.v(ws, f'F{r}')) - N(c.v(ws, f'G{r}')); c.eq(ws, f'H{r}', bal, '余额'); r += 1
    want = [(d, r2(p), r2(q)) for d, p, q in L]; c.n += len(want)
    if short(got, want, kit_v.N_ZM):
        c.bad.append((c.tag, ws, 'A7', f'{acc} 明细', len(got), len(want)))
    c.eq(ws, 'F6', sum(x[1] for x in want), '收入合计'); c.eq(ws, 'G6', sum(x[2] for x in want), '支出合计')


def stock(c, w, co, per, kinds):
    ws, m = '进销存', w.m; a, b = w.span(per); names = [x['货品'] for x in m.d['货品']]; use = [g for g in names if any(x['co'] == co and x['g'] == g and (x['day'] is None or x['day'] <= b) for x in m.S)]; W = 4 + 2 * (len(kinds) + 2)
    for k, g in enumerate(use):
        r = 7 + k; c.eq(ws, f'A{r}', g); X = [x for x in m.S if x['co'] == co and x['g'] == g]; q0 = sum(x['dn'] for x in X if x['day'] is None or x['day'] < a); v0 = sum(x['inv'] - x['c'] for x in X if x['day'] is None or x['day'] < a); now = [x for x in X if x['day'] and a <= x['day'] <= b]
        c.eq(ws, f'D{r}', q0, g + ' 期初数'); c.eq(ws, f'E{r}', v0, g + ' 期初额'); q, v = q0, v0
        for i, z in enumerate(kinds, 1):
            Y = [x for x in now if x['t'] == z]; out = z in (20, 30); dn = sum(x['dn'] for x in Y); am = sum(x['c'] if out else x['inv'] for x in Y); am += sum(x['c'] for x in now if x['t'] in (10, 21)) if z == (30 if 30 in kinds else 20) else 0
            c.eq(ws, f'{CL(4 + 2 * i)}{r}', -dn if out else dn, f'{g} {z} 数'); c.eq(ws, f'{CL(5 + 2 * i)}{r}', am, f'{g} {z} 额'); q += dn; v += -am if out else am
        c.eq(ws, f'{CL(W - 2)}{r}', q, g + ' 期末数'); c.eq(ws, f'{CL(W - 1)}{r}', v, g + ' 期末额'); c.eq(ws, f'{CL(W)}{r}', 0 if q <= 0 else r2(v / q), g + ' 均价', .02)
    c.eq(ws, f'A{7 + len(use)}', '', '多出来的行'); c.eq(ws, f'{CL(W - 1)}6', w.bal(co, STK), '期末额合计', .03)


def party(c, w, name, co, side):
    m = w.m; src = m.AP if side == 2 else m.AR_; R = []; one = lambda v: r2(v); O = {}
    p0, p1 = w.party(co, side, w.prev), w.party(co, side, w.end)
    units = m.d['单位'] + ['（单位没登记）']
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


def wage_months(c, w, sel, r0, last_col=12):
    """工资汇总第二段：r0＝1 月那一行"""
    for m in range(1, 13):
        r = r0 + m - 1; a, b = w.month(m); L = [x for x in w.m.W if x['ym'] == w.y * 100 + m and (sel is None or x['co'] == sel)] if m <= w.mo else []; s = lambda k: sum(x[k] for x in L)
        for q, v in zip('CEFGHIJ', (len(L), s('应发'), s('个'), s('个税'), s('实发'), s('公'), s('总'))):
            c.eq('工资汇总', f'{q}{r}', v, f'{m}月 {q}')
        c.eq('工资汇总', f'L{r}', -w.bal(sel, WG, b) if m <= w.mo else 0, f'{m}月 还没付'); c.eq('工资汇总', f'K{r}', w.flow(sel, WG, a, b) + s('总') - s('个税') if m <= w.mo else 0, f'{m}月 已付')
