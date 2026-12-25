"""独立算法：同一份资料，不看公式，用逐笔记账的办法重算一遍，再跟报表本每一格比。
model(dat, 年, 月) → 结果；compare(get, dat, 年, 月, 选项) → 比对。get(表, 行, 栏)＝那一格的值。"""
import datetime as dt
from collections import defaultdict as DD
from lay_wg import *
from core_wg import PL
CO = 5
E0 = dt.date(1899, 12, 30)
r2 = lambda x: float(int(abs(x) * 100 + 0.5 + 1e-7)) / 100 * (1 if x >= 0 else -1)


def month_end(y, m):
    return dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(1)


class M:
    pass


def model(dat, y=None, mo=None):
    T, st = dat['表'], dat['启用']; m = M()
    cos = [c[0] for c in dat['公司']]; ci = {c: i for i, c in enumerate(cos)}; gen = [c[2] == '一般' for c in dat['公司']]; rate = [c[3] for c in dat['公司']]
    names = cos + dat['单位']; pi = {n: i + 1 for i, n in enumerate(names)}; bn = {v: k for k, v in dat['票名'].items()}; bn.update({c[1]: c[0] for c in dat['公司']})
    goods = {g[0]: (i + 1, g[3] != '否') for i, g in enumerate(dat['货品'])}
    cat = {c[0]: (i + 1, SXS.index(c[1]) + 1, KX[c[2]]) for i, c in enumerate(CATS)}
    acc = {a[1]: (i, ci[a[0]]) for i, a in enumerate(dat['账户'])}
    alld = [x['日期'] for k in (ZJ, CG, XS, JG, FL) for x in T[k] if x.get('日期')] + [month_end(x['月份'] // 100, x['月份'] % 100) for x in T[GZ]] + [st]
    if dat.get('加日期只算有效'):
        pass
    lastd = max(alld); y = y or lastd.year; mo = mo or (lastd.month if y == lastd.year else 12)
    m.y, m.mo = y, mo; ys, ms, me = dt.date(y, 1, 1), dt.date(y, mo, 1), month_end(y, mo); m.me, m.ys, m.ms = me, ys, ms
    per = lambda d: 0 if d < st else 1 if d < ys else 2 if d < ms else 3 if d <= me else 4
    J = []                                                    # 分录：(日期, 公司, 科目, 借正贷负, 单位, 内部?, 说明)
    post = lambda d, c, k, a, p=0, nb=False, tag='': J.append((d, c, k, r2(a), p, nb, tag))
    party = lambda n: pi.get(n, 999) if n else 999
    need, got = [], []                                        # 要票、有票：(边, 日期, 公司, 单位, 金额, 行)
    # 资金
    m.cash = []
    for n, x in enumerate(T[ZJ], 1):
        if x.get('账户') not in acc or not x.get('日期') or x['日期'] < st:
            continue
        z, c = acc[x['账户']]; k, sx, gm = cat.get(x.get('类别'), (0, 0, 0)); a = (x.get('收入') or 0) - (x.get('支出') or 0); d = x['日期']; p = pi.get(x.get('单位'), 0)
        o = c
        if gm == 22:
            o = acc[x['对方']][1] if x.get('对方') in acc else c
        m.cash.append(dict(n=n, d=d, c=c, z=z, k=k, sx=sx or 1, sx0=sx, gm=gm, a=a, i=x.get('收入') or 0, o=x.get('支出') or 0, x=x, p=per(d)))
        post(d, c, 'cash', a)
        nb = 1 <= p <= CO and 12 <= gm <= 21
        if gm == 22:
            post(d, c, 'peer', -a, o + 1)
        else:
            post(d, c, gm or 4, -a, (p or 999) if gm in (1, 2) else 0, nb)
    # 库存事件
    EV = []; seq = {c: i for i, c in enumerate(cos)}
    for i, (c, g, q, v) in enumerate(dat['存货期初']):
        EV.append(((dt.date(1900, 1, 1), c, 0, i, 0, 0), dict(t='open', c=c, g=goods[g][0], q=q, v=v, d=None)))
        post(None, c, 'stock', v)
    for n, x in enumerate(T[CG], 1):
        if x.get('公司') not in ci or x['日期'] < st:
            continue
        c, d = ci[x['公司']], x['日期']; amt = r2(x['实额'] if x.get('实额') is not None else (x.get('数量') or 0) * (x.get('单价') or 0)); r = x['税率'] if x.get('税率') is not None else dat['专率']
        vat = r2(amt / (1 + r) * r) if x['发票'] == '专票' and gen[c] else 0; cost = r2(amt - vat); g = goods.get(x['货品'], (0, False)); p = party(x['供应商'])
        post(d, c, 2, -amt, p); post(d, c, 6, vat)
        if g[1]:
            EV.append(((d, c, 1, n, 0, 0), dict(t='buy', c=c, g=g[0], q=x['数量'], v=cost, d=d)))
        else:
            post(d, c, 15, cost)
        if x['发票'] != '无票' and per(d) in (1, 2, 3):
            need.append([2, d, c, p, amt, n, x])
        x['_amt'], x['_vat'] = amt, vat
    m.internal = []
    for n, x in enumerate(T[XS], 1):
        if x.get('公司') not in ci or x['日期'] < st:
            continue
        c, d = ci[x['公司']], x['日期']; amt = r2(x['实额'] if x.get('实额') is not None else (x.get('数量') or 0) * (x.get('单价') or 0)); ex = x.get('内外') == '出口'
        r = x['税率'] if x.get('税率') is not None else 0 if ex or (x['发票'] == '无票' and dat['无票'] == '否') else rate[c]
        vat = r2(amt - amt / (1 + r)); rev = r2(amt - vat); g = goods.get(x['货品'], (0, False)); p = party(x['客户']); b = p - 1 if p <= CO and p - 1 != c else None
        post(d, c, 1, amt, p); post(d, c, 'ex' if ex else 'in', -rev, 0, b is not None); post(d, c, 6, -vat)
        bv = 0
        if b is not None:
            bv = vat if x['发票'] == '专票' and gen[b] else 0
            post(d, b, 2, -amt, c + 1); post(d, b, 6, bv); m.internal.append((d, c, b, rev, g[1]))
            if not g[1]:
                post(d, b, 15, amt - bv); J.append((d, None, 'elim15', -rev, 0, True, ''))
        if g[1]:
            EV.append(((d, c, 3, n, 0, 0), dict(t='sell', c=c, b=b, g=g[0], q=x['数量'], d=d)))
            if b is not None:
                EV.append(((d, c, 3, n, 1, 0), dict(t='in', c=b, g=g[0], q=x['数量'], v=r2(amt - bv), nv=r2(vat - bv), d=d)))
        if x['发票'] != '无票' and per(d) in (1, 2, 3):
            need.append([1, d, c, p, amt, n, x])
            if b is not None:
                need.append([3, d, b, c + 1, amt, n, x])
        x['_amt'], x['_vat'], x['_bv'], x['_rev'] = amt, vat, bv, rev
    # 加工单
    O = {}
    for n, x in enumerate(T[JG], 1):
        if x.get('公司') not in ci or not x.get('单号'):
            continue
        k = (ci[x['公司']], x['单号']); o = O.setdefault(k, dict(n=n, c=k[0], d=x['日期'], x=x, ins=[], outs=[], fee=0, no=k[1])); o['fee'] += x.get('加工费') or 0
        for a, b, L in ((x.get('领货'), x.get('领数'), o['ins']), (x.get('产货'), x.get('产数'), o['outs'])):
            if a in goods and goods[a][1] and b and (L is o['ins'] or b > 0):
                L.append((n, goods[a][0], b, x.get('系数') or 1))
    m.orders = []
    for k, o in O.items():
        if o['d'] < st:
            continue
        o['fee'] = r2(o['fee']) if o['outs'] else 0; o['cin'] = o['win'] = 0.0; m.orders.append(o)
        tot = sum(q * w for _, _, q, w in o['outs']); cu = 0
        for n, g, q, w in o['ins']:
            EV.append(((o['d'], o['c'], 2, o['n'], 0, n), dict(t='use', c=o['c'], g=g, q=q, o=o, d=o['d'])))
        for n, g, q, w in o['outs']:
            pr = cu; cu += q * w; EV.append(((o['d'], o['c'], 2, o['n'], 1, n), dict(t='make', c=o['c'], g=g, q=q, o=o, d=o['d'], lo=pr / tot, hi=cu / tot)))
        if o['fee']:
            post(o['d'], o['c'], 15, -o['fee'])
    # 移动加权
    bal = DD(lambda: [0.0, 0.0, 0.0]); m.short = []; m.ev = []; gcost = DD(float); prev = None
    for key, e in sorted(EV, key=lambda z: z[0]):
        b = bal[e['c'], e['g']]; q0, v0, w0 = b; o = e.get('o'); iv = iw = 0.0
        if e['t'] in ('sell', 'use'):
            q1 = round(q0 - e['q'], 4)
            if q0 <= 0 or q1 <= 0:
                v1 = w1 = 0.0
            else:
                v1, w1 = r2(v0 * q1 / q0), r2(w0 * q1 / q0)
            if q1 < 0:
                m.short.append(e)
        else:
            q1 = round(q0 + e['q'], 4)
            if e['t'] == 'make':
                a, z = o['cin'] + o['fee'], o['win'] + o['fee']; iv, iw = r2(r2(a * e['hi']) - r2(a * e['lo'])), r2(r2(z * e['hi']) - r2(z * e['lo']))
            elif e['t'] == 'in':
                iv, iw = e['v'], r2(prev['uw'] + e['nv'])
            else:
                iv = iw = e['v']
            if q1 <= 0:
                v1 = w1 = 0.0
            elif q0 < 0:
                v1, w1 = r2((v0 + iv) * q1 / e['q']), r2((w0 + iw) * q1 / e['q'])
            else:
                v1, w1 = r2(v0 + iv), r2(w0 + iw)
        uv, uw = r2(v0 + iv - v1), r2(w0 + iw - w1); bal[e['c'], e['g']] = [q1, v1, w1]; e.update(iv=iv, iw=iw, uv=uv, uw=uw); prev = e
        c, d = e['c'], e['d']; m.ev.append(e)
        if d is None:
            continue
        sgn = -1 if e['t'] in ('sell', 'use') else 1; e['dq'] = sgn * e['q']
        if e['t'] == 'use':
            o['cin'] = r2(o['cin'] + uv); o['win'] = r2(o['win'] + uw); post(d, c, 'stock', -uv)
            if not o['outs']:
                post(d, c, 'cu', uv); J.append((d, None, 'gcu', uw, 0, True, ''))
        else:
            if e['t'] == 'buy' or e['t'] == 'in':
                post(d, c, 'stock', iv)
            elif e['t'] == 'make':
                post(d, c, 'stock', iv)
            post(d, c, 'stock', -uv); post(d, c, 'cs', uv)
            if not (e['t'] == 'sell' and e['b'] is not None):
                J.append((d, None, 'gcs', uw, 0, True, ''))
    m.bal = bal
    # 工资
    m.pay = []
    for x in T[GZ]:
        c = ci[x['公司']]; d = month_end(x['月份'] // 100, x['月份'] % 100); g = r2(sum(x.get(k) or 0 for k in ('基本', '加班', '补贴')) - (x.get('扣款') or 0)); tax = x.get('个税') or 0; tot = r2(g + (x.get('公社') or 0)); u = YT[x['用途']]
        post(d, c, u, tot); post(d, c, 5, -(tot - tax)); post(d, c, 6, -tax); m.pay.append((d, c, g, x.get('个社') or 0, tax, r2(g - (x.get('个社') or 0) - tax), x.get('公社') or 0, tot, u))
    # 固定资产：逐月提
    for x in T[GD]:
        c, d = ci[x['公司']], x['日期']; old = d < st; u = YT.get(x.get('用途'), 17); full = max(x.get('已提') or 0 if old else 0, r2(x['原值'] * (1 - (x.get('残值') or 0)))); one = r2(x['原值'] * (1 - (x.get('残值') or 0)) / x['月数']) if x.get('月数') else 0; cum = (x.get('已提') or 0) if old else 0
        if old:
            post(None, c, 'fa', x['原值']); post(None, c, 'dep', -cum)
        else:
            post(d, c, 'fa', x['原值']); post(d, c, 6, x.get('进项') or 0); post(d, c, 2, -(x['原值'] + (x.get('进项') or 0)), party(x.get('供应商')))
        yy, mm = (st.year, st.month) if old else (d.year + d.month // 12, d.month % 12 + 1)
        while dt.date(yy, mm, 1) <= me:
            if x.get('处置') and dt.date(yy, mm, 1) > x['处置']:
                break
            a = r2(min(one, full - cum)); cum = r2(cum + a)
            if a:
                post(month_end(yy, mm), c, u, a); post(month_end(yy, mm), c, 'dep', -a)
            if x.get('处置') and (yy, mm) == (x['处置'].year, x['处置'].month) :
                post(x['处置'], c, 'fa', -x['原值']); post(x['处置'], c, 'dep', cum); post(x['处置'], c, 20, x['原值'] - cum)
            yy, mm = yy + mm // 12, mm % 12 + 1
    for x in T[FL]:
        if x['日期'] < st or x.get('借方') not in KX or x.get('贷方') not in KX:
            continue
        c, a, b = ci[x['公司']], KX[x['借方']], KX[x['贷方']]; p = pi.get(x.get('单位'), 0); nb = 1 <= p <= CO
        for k, s in ((a, 1), (b, -1)):
            post(x['日期'], c, k, s * x['金额'], (p or 999) if k in (1, 2) else 0, nb and k >= 12)
    # 期初
    op = dat['科目期初']; o0 = DD(float)
    for i, (c, n, v) in enumerate(dat['账户']):
        o0[ci[c], 'cash'] += v or 0
    for k, vs in op.items():
        for c, v in enumerate(vs):
            o0[c, KX[k]] += v * (1 if k in ('其他应收款', '长期待摊费用') else -1)
    P0 = DD(float)
    for c, w, a, b, u, v in dat['往来期初']:
        P0[1, c, pi[w]] += a or 0; P0[2, c, pi[w]] += b or 0
        if u:
            need.append([1, None, c, pi[w], u, 0, None])
        if v:
            need.append([2, None, c, pi[w], v, 0, None])
    # 汇总
    def tot(c, k, f, nb=None):
        return sum(j[3] for j in J if (c is None or j[1] == c) and j[2] == k and f(j[0]) and (nb is None or j[5] == nb))
    at = {0: lambda d: d is None or d < ys, 1: lambda d: d is None or d <= me}
    seg = {'本月': lambda d: d and ms <= d <= me, '本年': lambda d: d and ys <= d <= me, '以前': lambda d: d and d < ys}
    m.party = {}
    for e in (0, 1):
        A = DD(float); [A.__setitem__(k, v) for k, v in P0.items()]
        for j in J:
            if j[2] in (1, 2) and at[e](j[0]):
                A[j[2], j[1], j[4]] += j[3] * (1 if j[2] == 1 else -1)
        m.party[e] = {k: r2(v) for k, v in A.items()}
    LK_ = [('in', 'in', -1), ('ex', 'ex', -1), ('k12', 12, -1), ('cs', 'cs', 1), ('cu', 'cu', 1), ('k15', 15, 1), ('k19', 19, 1), ('k16', 16, 1), ('k17', 17, 1), ('k18', 18, 1), ('k13', 13, -1), ('k14', 14, -1), ('k20', 20, 1), ('k21', 21, 1)]
    def pl(f, months=False):
        cols = []
        for c in range(CO):
            v = {k: r2(s * tot(c, a, f)) for k, a, s in LK_}; cols.append(v)
        el = {}
        for k, a, s in LK_:
            if k in ('cs', 'cu'):
                el[k] = r2(tot(None, 'g' + k, f) - sum(x[k] for x in cols))
            else:
                el[k] = r2(-s * tot(None, a, f, True) + (tot(None, 'elim15', f) if k == 'k15' else 0))
        cols.append(el); out = []
        for v in cols:
            out.append([r2(v[d[1]]) if isinstance(d[1], str) else r2(sum((1 if z[0] == '+' else -1) * v[z[1:]] for z in d[1])) for d in PL])
        return out
    m.pl = {k: pl(f) for k, f in seg.items()}
    m.plm = {q: pl(lambda d, q=q: d and (d.year, d.month) == (y, q)) for q in range(1, mo + 1)}
    np_ = len(PL) - 1; m.bs = {}
    for e in (0, 1):
        for c in range(CO):
            g = lambda k: r2(o0[c, k] + tot(c, k, at[e]))
            B_ = {}; pr = DD(float)
            for j in J:
                if j[2] == 'peer' and j[1] == c and at[e](j[0]):
                    pr[j[4]] += j[3]
            ar = [v for (s, cc, p), v in m.party[e].items() if s == 1 and cc == c]; ap = [v for (s, cc, p), v in m.party[e].items() if s == 2 and cc == c]
            B_['货币资金'] = g('cash'); B_['应收账款'] = sum(v for v in ar if v > 0); B_['预付账款'] = -sum(v for v in ap if v < 0); B_['存货'] = g('stock'); B_['固定资产原价'] = g('fa'); B_['减：累计折旧'] = -g('dep'); B_['长期待摊费用'] = g(10)
            B_['其他应收款'] = max(0, g(3)) + max(0, g(4)) + sum(v for v in pr.values() if v > 0); B_['其他应付款'] = max(0, -g(4)) + max(0, -g(3)) - sum(v for v in pr.values() if v < 0); B_['其他流动资产（留抵税额）'] = max(0, g(6)); B_['应交税费'] = max(0, -g(6))
            B_['短期借款'] = -g(7); B_['长期借款'] = -g(8); B_['应付账款'] = sum(v for v in ap if v > 0); B_['预收账款'] = -sum(v for v in ar if v < 0); B_['应付职工薪酬'] = -g(5); B_['实收资本'] = -g(9)
            o1 = sum(o0[c, k] for k in ('cash', 3, 4, 5, 6, 7, 8, 9, 10)) + sum(v for (s, cc, p), v in P0.items() if cc == c and s == 1) - sum(v for (s, cc, p), v in P0.items() if cc == c and s == 2) + sum(j[3] for j in J if j[0] is None and j[1] == c)
            B_['未分配利润'] = o1 + m.pl['以前'][c][np_] + (m.pl['本年'][c][np_] if e else 0) - tot(c, 11, at[e])
            m.bs[e, c] = {k: r2(v) for k, v in B_.items()}; m.bs[e, c]['_peer'] = pr
    m.J, m.O, m.pi, m.names, m.ci, m.acc, m.cat, m.goods, m.o0 = J, O, pi, names, ci, acc, cat, goods, o0
    # 发票
    seen = set(); m.inv = []
    for sh, side in ((JX, 2), (XX, 1)):
        for x in T[sh]:
            if not x.get('开票日期') or x['开票日期'] == '开票日期':
                continue
            k = (sh, x['数电发票号码'], x.get('金额'), x['价税合计'])
            if '作废' in x['发票状态'] or k in seen:
                continue
            seen.add(k); me_, he = (x['购买方名称'], x['销方名称']) if side == 2 else (x['销方名称'], x['购买方名称']); full = {c[1]: i for i, c in enumerate(dat['公司'])}
            if me_ not in full:
                continue
            d = dt.date.fromisoformat(str(x['开票日期'])[:10]); fl_ = lambda v: float(str(v).replace(',', '')); m.inv.append((side, d, full[me_], pi.get(bn.get(he, he), 999), fl_(x['价税合计']), fl_(x['税额']), '专用' in x['发票票种'], per(d)))
    m.need, m.per, m.y, m.mo = need, per, y, mo
    G = DD(float); N = DD(float)
    for side, d, c, p, a, *_ in need:
        N[2 if side == 3 else side, c, p] += a
    for side, d, c, p, a, t, z, q in m.inv:
        if q in (1, 2, 3):
            G[side, c, p] += a
    m.miss = {k: r2(N[k] - G[k]) for k in set(N) | set(G)}; m.nd, m.gt = N, G
    m.rows = []
    for side in (1, 2):
        cu = DD(float)
        for z in need:
            if z[0] == side and z[1] is None:
                cu[z[2], z[3]] += z[4]
        for z in sorted([z for z in need if z[0] == side and z[1]], key=lambda z: (z[1], z[5])):
            k = (z[2], z[3]); cu[k] += z[4]; v = r2(max(0, min(z[4], cu[k] - G[(side,) + k]))) if z[4] > 0 else 0
            if v > 0:
                m.rows.append((side, z[2], z[5], v))
    return m


class Res:
    def __init__(self):
        self.n, self.bad = 0, []

    def eq(self, t, got, want, tol=.011):
        self.n += 1
        if isinstance(want, dt.date):
            want = (want - E0).days
        if isinstance(got, dt.datetime):
            got = (got.date() - E0).days
        if isinstance(want, str) or want is None:
            ok = (got or '') == (want or '')
        else:
            ok = isinstance(got, (int, float)) and not isinstance(got, bool) and abs(got - want) <= tol
        if not ok:
            self.bad.append((t, got, want))


def compare(get, dat, y=None, mo=None):
    m = model(dat, y, mo); R = Res(); eq = R.eq; cos = [c[0] for c in dat['公司']]
    from core_wg import PL
    # 利润表、合并利润表、资产负债表
    sel = lambda s, r, c: get(s, r, c)
    c = cos.index(sel('利润表', 3, 2))
    for i, d in enumerate(PL):
        eq(f'利润表 {d[0]} 本月', get('利润表', 5 + i, 2), m.pl['本月'][c][i]); eq(f'利润表 {d[0]} 本年', get('利润表', 5 + i, 3), m.pl['本年'][c][i])
        for q in range(1, 13):
            eq(f'利润表 {d[0]} {q}月', get('利润表', 5 + i, 4 + q), m.plm[q][c][i] if q <= m.mo else 0)
    s = '本月' if get('合并利润表', 3, 2) == '本月' else '本年'
    for i, d in enumerate(PL):
        v = m.pl[s]
        for k in range(6):
            eq(f'合并 {d[0]} {k}', get('合并利润表', 5 + i, (2 + k) if k < 5 else 8), v[k][i])
        eq(f'合并 {d[0]} 合计', get('合并利润表', 5 + i, 9), r2(sum(v[k][i] for k in range(6))), .02)
    lo = m.ms if s == '本月' else m.ys; r = 7 + len(PL)
    for a in range(5):
        for b in range(5):
            eq(f'内部买卖 {a}{b}', get('合并利润表', r + a + 1, 2 + b), r2(sum(z[3] for z in m.internal if z[1] == a and z[2] == b and lo <= z[0] <= m.me)))
    ur = sum(e['iv'] - e['uv'] - e['iw'] + e['uw'] for e in m.ev if e['d'] and e['d'] <= m.me); eq('没实现利润', get('合并利润表', r + 7, 2), r2(ur))
    items = [get('资产负债表', 5 + i, 8) for i in range(26)]
    for i, t in enumerate(items):
        for k in range(5):
            if t in m.bs[1, k]:
                eq(f'资负 {cos[k]} {t}', get('资产负债表', 5 + i, 9 + k), m.bs[1, k][t])
    c = cos.index(get('资产负债表', 3, 2)); left = [get('资产负债表', 5 + i, 1) for i in range(13)]; right = [get('资产负债表', 5 + i, 4) for i in range(13)]
    for i in range(13):
        for col, t in ((2, left[i]), (5, right[i])):
            if t in m.bs[1, c]:
                eq(f'资负表 {t} 期末', get('资产负债表', 5 + i, col), m.bs[1, c][t]); eq(f'资负表 {t} 年初', get('资产负债表', 5 + i, col + 1), m.bs[0, c][t])
    ta, tl = items.index('资产总计'), items.index('负债和所有者权益总计')
    # 公司之间只录了一头的借款、付款：合并数会差这么多（首页会提醒），单家公司一定要平
    lone = r2(-sum(v for i in range(5) for p, v in m.bs[1, i]['_peer'].items() if p != i + 1) + sum(v for (z, cc, p), v in m.party[1].items() if p <= 5 and z == 2) - sum(v for (z, cc, p), v in m.party[1].items() if p <= 5 and z == 1)); m.lone = lone
    for k in range(8):
        eq(f'平衡 {k}', get('资产负债表', 5 + ta, 9 + k), get('资产负债表', 5 + tl, 9 + k) + (lone if k > 5 else 0), .02)
    chk = {get('首页', q, 2): str(get('首页', q, 5)) for q in range(20, 30)}; ok = lambda t: chk[t][0] == '✔'
    one = [abs(m.bs[1, i]['_peer'].get(i + 1, 0)) for i in range(5)]; pr = lambda i, j: m.bs[1, i]['_peer'].get(j + 1, 0)
    eq('首页 平不平', int(ok('五家资产负债表平不平')), 1); eq('首页 取数', int(ok('取数对不对得上')), 1)
    eq('首页 内部转账两头', int(ok('内部转账两头都录了')), int(sum(one) < .01)); eq('首页 公司借钱', int(ok('公司之间借钱两边一样')), int(all(abs(pr(i, j) + pr(j, i)) < .01 for i in range(5) for j in range(i))))
    eq('首页 应收应付', int(ok('公司之间应收＝应付')), int(all(abs(m.party[1].get((1, i, j + 1), 0) - m.party[1].get((2, j, i + 1), 0)) < .01 for i in range(5) for j in range(5) if i != j))); eq('首页 库存', int(ok('库存够不够出')), int(not any(e['d'] <= m.me for e in m.short)))
    eq('期末平', get('资产负债表', 17, 2), get('资产负债表', 17, 5)); eq('年初平', get('资产负债表', 17, 3), get('资产负债表', 17, 6))
    # 资金汇总
    lo = 3 if get('资金汇总', 3, 2) == '本月' else 2; c = cos.index(get('资金汇总', 3, 4))
    def line(t, r, f, op, pre=None, rng=None):
        rows = [z for z in m.cash if f(z)]; b = op + sum(z['a'] for z in rows if (pre(z) if pre else 1 <= z['p'] < lo)); cur = [z for z in rows if (rng(z) if rng else lo <= z['p'] <= 3)]
        v = [b] + [0] * 8; s = lambda sx, k: sum(z[k] for z in cur if z['sx'] == sx)
        v[1], v[2], v[3] = s(1, 'i'), s(1, 'o'), s(1, 'i') - s(1, 'o'); v[4], v[5], v[6], v[7] = s(2, 'i'), s(2, 'o'), s(3, 'i'), s(3, 'o'); v[8] = b + v[3] + v[4] - v[5] + v[6] - v[7]
        for i, x in enumerate(v):
            eq(f'{t} 栏{i}', get('资金汇总', r, 2 + i), r2(x))
    for k in range(5):
        line(f'资金 {cos[k]}', 5 + k, lambda z: z['c'] == k, m.o0[k, 'cash'])
    mine = [(i, a) for i, a in enumerate(dat['账户']) if a[0] == cos[c]]
    for q, (i, a) in enumerate(mine):
        eq('账户名', get('资金汇总', 15 + q, 1), a[1]); line(f'账户 {a[1]}', 15 + q, lambda z: z['z'] == i, a[2] or 0)
    for q in range(1, m.mo + 1):
        line(f'资金 {q}月', 38 + q, lambda z: z['c'] == c, m.o0[c, 'cash'], lambda z: (z['d'].year, z['d'].month) < (m.y, q), lambda z: (z['d'].year, z['d'].month) == (m.y, q))
    for k in range(len(CATS)):
        for i in range(5):
            eq(f'类别 {CATS[k][0]} {i}', get('资金汇总', 55 + k, 3 + i), r2(sum(z['a'] for z in m.cash if z['k'] == k + 1 and z['c'] == i and lo <= z['p'] <= 3)))
    # 资金明细
    lo = {'本月': 3, '本年累计': 2, '全部': 1}[get('资金明细', 3, 10)]; c, a, s = get('资金明细', 3, 3), get('资金明细', 3, 5), get('资金明细', 3, 7)
    L = [z for z in m.cash if lo <= z['p'] <= 3 and (not c or cos[z['c']] == c) and (not a or z['x']['账户'] == a) and (not s or SXS[z['sx0'] - 1] == s and z['sx0'])]
    eq('资金明细 收入', get('资金明细', 4, 7), r2(sum(z['i'] for z in L))); eq('资金明细 支出', get('资金明细', 4, 8), r2(sum(z['o'] for z in L)))
    for i, z in enumerate(L[:600]):
        for col, v in ((2, z['d']), (4, z['x']['账户']), (7, z['i']), (8, z['o'])):
            eq(f'资金明细 {i} {col}', get('资金明细', 6 + i, col), v)
    eq('资金明细 完', get('资金明细', 6 + len(L), 1) if len(L) < 600 else '', '')
    # 进销存
    c = cos.index(get('进销存', 3, 2)); lo = m.ms if get('进销存', 3, 5) == '本月' else m.ys; gs = sorted({e['g'] for e in m.ev if e['c'] == c}); gn = {v[0]: k for k, v in m.goods.items()}
    for i, g in enumerate(gs):
        E_ = [e for e in m.ev if e['c'] == c and e['g'] == g]; pre = [e for e in E_ if e['d'] is None or e['d'] < lo]; cur = [e for e in E_ if e['d'] and lo <= e['d'] <= m.me]
        q = sum(e.get('dq', e['q']) for e in pre); v = sum(e['iv'] - e['uv'] for e in pre); eq('货品', get('进销存', 7 + i, 1), gn[g]); w = [q, v]
        for t in ('buy', 'in', 'make'):
            w += [sum(e['q'] for e in cur if e['t'] == t), sum(e['iv'] for e in cur if e['t'] == t)]
        w += [sum(e['q'] for e in cur if e['t'] == 'sell'), sum(e['uv'] for e in cur if e['t'] != 'use'), sum(e['q'] for e in cur if e['t'] == 'use'), sum(e['uv'] for e in cur if e['t'] == 'use')]
        w += [w[0] + w[2] + w[4] + w[6] - w[8] - w[10], w[1] + w[3] + w[5] + w[7] - w[9] - w[11]]
        for j, x in enumerate(w):
            eq(f'进销存 {gn[g]} {j}', get('进销存', 7 + i, 4 + j), round(x, 4), .011 if j % 2 else .00011)
    eq('进销存 完', get('进销存', 7 + len(gs), 1), '')
    # 加工统计
    c, lo = get('加工统计', 3, 3), {'本月': 3, '本年累计': 2, '全部': 1}[get('加工统计', 3, 5)]
    L = [o for o in sorted(m.orders, key=lambda o: o['n']) if lo <= m.per(o['d']) <= 3 and (not c or cos[o['c']] == c)]
    for i, o in enumerate(L[:500]):
        a, b = sum(q for _, _, q, _ in o['ins']), sum(q for _, _, q, _ in o['outs']); eq('单号', get('加工统计', 6 + i, 4), o['no'])
        for col, v in ((6, a), (7, o['cin']), (8, o['fee']), (9, b), (10, o['cin'] + o['fee'] if b else 0), (11, a - b if a and b else 0)):
            eq(f'加工 {o["no"]} {col}', get('加工统计', 6 + i, col), round(v, 4))
    # 应收应付
    c = cos.index(get('应收应付', 3, 2)); s = 1 if get('应收应付', 3, 4) == '应收' else 2; sg = 1 if s == 1 else -1
    inc = DD(float); got = DD(float); mi = DD(float); mg = DD(float); S = DD(float)
    def split(j):                                            # 增加还是收付：买卖和买设备是增加；资金是收付；分录看方向
        return j
    trade = DD(float)
    for sh, k in ((XS, 1), (CG, 2)):
        for x in dat['表'][sh]:
            if '_amt' in x and m.per(x['日期']):
                cc = m.ci[x['公司']]; p = m.pi.get(x['客户' if k == 1 else '供应商'], 999)
                if k == s and cc == c:
                    trade[p, x['日期']] += x['_amt']
                if k == 1 and s == 2 and p <= 5 and p - 1 == c and p - 1 != cc:
                    trade[cc + 1, x['日期']] += x['_amt']
    for x in dat['表'][GD]:
        if s == 2 and x['日期'] >= dat['启用'] and m.ci[x['公司']] == c:
            trade[m.pi.get(x.get('供应商'), 999), x['日期']] += x['原值'] + (x.get('进项') or 0)
    jn = DD(float)
    for x in dat['表'][FL]:
        if x['日期'] >= dat['启用'] and x.get('借方') in KX and x.get('贷方') in KX and m.ci[x['公司']] == c:
            p = m.pi.get(x.get('单位'), 999)
            if KX[x['借方']] == s:
                jn[p, x['日期'], 1 if s == 1 else 0] += x['金额']
            if KX[x['贷方']] == s:
                jn[p, x['日期'], 0 if s == 1 else 1] += x['金额']
    P = {p for (ss, cc, p), v in list(m.party[1].items()) + list(m.party[0].items()) if ss == s and cc == c}; L = []
    for p in P:
        v0, v1 = m.party[0].get((s, c, p), 0), m.party[1].get((s, c, p), 0)
        A = lambda a, b: sum(v for (q, d), v in trade.items() if q == p and a <= d <= b) + sum(v for (q, d, k), v in jn.items() if q == p and k == 1 and a <= d <= b)
        ya, ma = A(m.ys, m.me), A(m.ms, m.me); cs = [z for z in m.cash if z['gm'] == s and z['c'] == c and (m.pi.get(z['x'].get('单位'), 999)) == p]
        mg_ = sum(z['a'] * sg for z in cs if z['p'] == 3) + sum(v for (q, d, k), v in jn.items() if q == p and k == 0 and m.ms <= d <= m.me)
        yg = v0 + ya - v1
        if not (v0 or v1 or r2(ya) or r2(yg)):
            continue
        z = lambda n: sum(v for (q, d), v in trade.items() if q == p and d <= m.me and (m.me - d).days < n); ag = []; left_ = max(0, v1); done = 0
        for n in (30, 60, 90):
            t = max(0, min(max(0, v1), z(n)) - done) if v1 > 0 else 0; ag.append(t); done += t
        L.append((v1, p, [v0, ya, yg, v1, ma, mg_] + ag + [max(0, v1) - done]))
    L.sort(key=lambda z: (-z[0], z[1] if z[1] != 999 else 406))
    for i, (v1, p, w) in enumerate(L[:300]):
        eq(f'往来 {i}', get('应收应付', 6 + i, 2), m.names[p - 1] if p != 999 else '（单位没登记）')
        for j, v in enumerate(w):
            eq(f'往来 {p} {j}', get('应收应付', 6 + i, 3 + j), r2(v))
    eq('往来 完', get('应收应付', 6 + len(L), 2), '')
    # 对账单
    co, who, sd = get('对账单', 3, 2), get('对账单', 3, 5), get('对账单', 3, 8); c, p, s = cos.index(co), m.pi.get(who, 0), 1 if sd == '应收' else 2
    a0, b0 = get('对账单', 3, 10), get('对账单', 4, 10); dd = lambda v: v.date() if isinstance(v, dt.datetime) else (E0 + dt.timedelta(int(v)) if isinstance(v, (int, float)) and v else None)
    a = max(dat['启用'], dd(a0) or m.ys); b = dd(b0) or m.me; js = sorted([j for j in m.J if j[2] == s and j[1] == c and j[4] == p and j[0]], key=lambda j: j[0]); sg = 1 if s == 1 else -1
    if p:
        k0 = m.party[0].get((s, c, p), 0) - sum(sg * j[3] for j in js if j[0] < m.ys) + sum(sg * j[3] for j in js if j[0] < a); eq('对账单 期初', get('对账单', 6, 10), r2(k0)); cur = [j for j in js if a <= j[0] <= b]
        ds = [get('对账单', 7 + i, 2) for i in range(min(600, len(cur)))]
        for i, j in enumerate(cur[:600]):
            eq(f'对账单 日期 {i}', ds[i], j[0])
        eq('对账单 期末', get('对账单', 6 + min(600, len(cur)), 10), r2(k0 + sum(sg * j[3] for j in cur[:600]))); eq('对账单 完', get('对账单', 7 + len(cur), 1) if len(cur) < 600 else '', '')
        eq('对账单 本段', r2((get('对账单', 6, 8) or 0) - (get('对账单', 6, 9) or 0)), r2(sum(sg * j[3] for j in cur[:600])))
    # 发票跟进
    F = '发票跟进'; fk = {'专票': 0, '普票': 1, '无票': 2}
    for r0, sh, side in ((3, CG, 2), (12, XS, 1)):
        for i in range(5):
            w = [0] * 6
            for x in dat['表'][sh]:
                if '_amt' in x and m.ci[x['公司']] == i:
                    q = m.per(x['日期'])
                    if q == 3:
                        w[fk[x['发票']]] += x['_amt']
                    if q in (2, 3):
                        w[3 + fk[x['发票']]] += x['_amt']
            mv = [v for k, v in m.miss.items() if k[0] == side and k[1] == i]; w += [sum(v for (ss, cc, p), v in m.gt.items() if ss == side and cc == i), sum(v for v in mv if v > 0), -sum(v for v in mv if v < 0)]
            for j, v in enumerate(w):
                eq(f'发票 {sh} {i} {j}', get(F, r0 + 2 + i, 3 + j), r2(v))
    gen = [c_[2] == '一般' for c_ in dat['公司']]
    for i in range(5):
        so = sum(x['_vat'] for x in dat['表'][XS] if '_vat' in x and m.ci[x['公司']] == i and m.per(x['日期']) == 3); pi_ = sum(x['_vat'] for x in dat['表'][CG] if '_vat' in x and m.ci[x['公司']] == i and m.per(x['日期']) == 3) + sum(x['_bv'] for x in dat['表'][XS] if x.get('_bv') and x['客户'] == cos[i] and m.per(x['日期']) == 3) + sum(x.get('进项') or 0 for x in dat['表'][GD] if m.ci[x['公司']] == i and x['日期'] >= dat['启用'] and m.per(x['日期']) == 3)
        a = sum(z[5] for z in m.inv if z[0] == 1 and z[2] == i and z[7] == 3); b = sum(z[5] for z in m.inv if z[0] == 2 and z[2] == i and z[7] == 3 and z[6]) if gen[i] else 0; g6 = -(m.o0[i, 6] + sum(j[3] for j in m.J if j[1] == i and j[2] == 6 and j[0] and j[0] <= m.me))
        for j, v in enumerate((so, a, so - a, pi_, b, pi_ - b, so - pi_, g6)):
            eq(f'增值税 {i} {j}', get(F, 23 + i, 3 + j), r2(v))
    c, s = cos.index(get(F, 31, 2)), 1 if get(F, 31, 4) == '销售' else 2
    L = sorted([(-v, k[2] if k[2] != 999 else 406, k) for k, v in m.miss.items() if k[0] == s and k[1] == c and (r2(m.nd[k]) or r2(m.gt[k]))])
    for i, (v, q, k) in enumerate(L[:300]):
        eq(f'缺票单位 {i}', get(F, 33 + i, 2), m.names[k[2] - 1] if k[2] != 999 else '（单位没登记）')
        for j, z in enumerate((m.nd[k], m.gt[k], m.miss[k])):
            eq(f'缺票 {k} {j}', get(F, 33 + i, 3 + j), r2(z))
    L = sorted([z for z in m.rows if z[0] == s and z[1] == c], key=lambda z: z[2])
    for i, z in enumerate(L[:500]):
        x = dat['表'][XS if s == 1 else CG][z[2] - 1]
        for col, v in ((13, x['日期']), (15, x['客户' if s == 1 else '供应商']), (16, x['货品']), (19, x['_amt']), (20, z[3])):
            eq(f'缺票明细 {i} {col}', get(F, 5 + i, col), v)
    eq('缺票明细 完', get(F, 5 + len(L), 14) if len(L) < 500 else '', '')
    # 工资汇总
    c = cos.index(get('工资汇总', 3, 2))
    def wage(r, i, f, up):
        P_ = [z for z in m.pay if z[1] == i and f(z[0])]; w = [len(P_)] + [sum(z[k] for z in P_) for k in (2, 3, 4, 5, 6, 7)] + [sum(z[7] for z in P_ if z[8] == u) for u in (15, 16, 17)] + [-sum(z['a'] for z in m.cash if z['gm'] == 5 and z['c'] == i and f(z['d']))]
        w.append(-(m.o0[i, 5] + sum(j[3] for j in m.J if j[1] == i and j[2] == 5 and j[0] and j[0] <= up)))
        for j, v in enumerate(w):
            eq(f'工资 {r} {j}', get('工资汇总', r, 2 + j), r2(v))
    for q in range(1, m.mo + 1):
        wage(4 + q, c, lambda d: (d.year, d.month) == (m.y, q), month_end(m.y, q))
    for i in range(5):
        wage(21 + i, i, lambda d: m.ys <= d <= m.me, m.me)
    # 首页
    g = lambda i, t: m.bs[1, i][t]; np_ = len(PL) - 1
    for i in range(5):
        for j, v in enumerate((g(i, '货币资金'), g(i, '应收账款'), g(i, '应付账款'), g(i, '存货'), m.pl['本月'][i][0], m.pl['本月'][i][np_], m.pl['本年'][i][0], m.pl['本年'][i][np_], sum(v for k, v in m.miss.items() if k[0] == 2 and k[1] == i and v > 0), sum(v for k, v in m.miss.items() if k[0] == 1 and k[1] == i and v > 0))):
            eq(f'首页 {cos[i]} {j}', get('首页', 9 + i, 3 + j), r2(v))
    return R
