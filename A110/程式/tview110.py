"""Independent Python model of the A110 report book (for test110.py): 物料 monthly weighted average, 领用／盘点 costs, the batch × month
costing, the sow herd and 自繁仔猪 cost, the two pools and their allocation, depreciation, 利润表, 资产负债表 and every report sheet."""
import calendar
import datetime as dt
from layout110 import *
import tdata110 as T
from tmodel110 import tx, N, isnum, mon, r2, left
import rbase110 as RB

D = dt.date
NAT = range(1, N_NAT + 1)


def days_in(m, open_):
    y, mo = open_.year, open_.month + m - 1
    y += (mo - 1) // 12
    mo = (mo - 1) % 12 + 1
    return calendar.monthrange(y, mo)[1]


class View:
    def __init__(self, M, view):
        self.M, self.view = M, view
        self.open = M.open
        last = M.last_date
        self.y = view.get('year') or last.year
        if view.get('month'):
            self.mo = min(12, max(1, view['month']))
        else:
            self.mo = last.month if self.y == last.year else 12
        self.ms = (self.y - self.open.year) * 12 + self.mo - self.open.month + 1
        self.ys = self.ms - self.mo + 1
        self.now = self.ms if 1 <= self.ms <= N_MON else -1
        self.e = max(0, min(N_MON, self.ms))
        self.b = max(0, min(N_MON, self.ms - 1))
        self.s = max(0, min(N_MON, self.ys - 1))
        self.y0 = max(1, self.ys)
        self.L = M.last_m
        self._materials()
        self._sources()
        self._months()
        self._sows()
        self._assets()
        self._parties()
        self._accounts()
        self._pl()
        self._bs()

    def yr(self, f):
        return sum(f(m) for m in range(self.y0, self.e + 1))

    # ------------------------------------------------------------------ 物料
    def _materials(self):
        M = self.M
        self.mat = {}
        for j, x in enumerate(M.ml, 1):
            ok = 1 if (x.ok and x.cat_i <= 3) else 0
            rows = {}
            q1 = x.q0 if ok else 0
            a1 = x.a0 if ok else 0
            pu = (x.a0 / x.q0 if x.q0 > 0.000001 else 0) if ok else 0
            for m in range(1, N_MON + 1):
                g = 1 if ok and m <= self.L else 0
                pk = j * 100 + m
                q0, a0 = q1, a1
                qp = sum(N(c.qty_x) for c in M.cg if c.has and c.pk == pk) if g else 0
                ap = sum(c.a for c in M.cg if c.has and c.pk == pk) if g else 0
                ql = sum(N(l.qty) for l in M.ly if l.pk == pk) if g else 0
                qd = sum(N(p.diff) for p in M.pdr if p.pk == pk) if g else 0
                if q0 + qp > 0.000001:
                    u = (a0 + ap) / (q0 + qp)
                elif qp > 0.000001:
                    u = ap / qp
                else:
                    u = pu
                cl, cd = ql * u, qd * u
                q1, a1 = q0 + qp - ql - qd, a0 + ap - cl - cd
                rows[m] = dict(q0=q0, a0=a0, qp=qp, ap=ap, ql=ql, qd=qd, u=u, cl=cl, cd=cd, q1=q1, a1=a1,
                               nc=1 if (g and u == 0 and (ql != 0 or qd != 0)) else 0)
                pu = u
            self.mat[j] = dict(ok=ok, rows=rows, oq=x.q0 if ok else 0, oa=x.a0 if ok else 0)
        for l in M.ly:
            l.u = self.mat[l.j]['rows'][l.mi]['u'] if (l.mi > 0 and l.j > 0) else 0
            l.cost = (N(l.qty) if l.mi > 0 else 0) * l.u
        for p in M.pdr:
            p.u = self.mat[p.j]['rows'][p.mi]['u'] if (p.mi > 0 and p.j > 0) else 0
            p.cost = (N(p.diff) if p.mi > 0 else 0) * p.u

    def mat_at(self, j, n, key):
        """q1/a1 of material j at the end of month n (0 = 开账)"""
        d = self.mat[j]
        if not d['ok']:
            return 0
        if n == 0:
            return d['oq'] if key == 'q1' else d['oa']
        return d['rows'][n][key]

    # ------------------------------------------------------------------ cost rows by (object, nature, month)
    def _sources(self):
        M = self.M
        rows = []        # (ot, k, nat, month, amount)
        for l in M.ly:
            if l.ok:
                rows.append((l.ut, l.k, l.nat, l.mi, l.cost, 'ly'))
        for p in M.pdr:
            if p.ok:
                rows.append((p.ut, p.k, p.nat, p.mi, p.cost, 'pd'))
        for c in M.cg:
            if c.has and c.ok and c.cat <= 3 and c.ut >= 1:
                rows.append((c.ut, c.k, c.nat, c.mi, c.a, 'cg'))
        for z in M.zj:
            if z.eff in (3, 4):
                rows.append((z.ot, z.k, z.nat, z.mi, z.amt, 'zj'))
        for f in M.fy:
            if f.ok:
                for m in range(f.s, f.e + 1):
                    amt = f.lamt if m == f.e else f.mamt_u
                    rows.append((f.ot, f.k, f.nat, m, amt, 'fy'))
        for g in M.gz:
            if g.ok:
                rows.append((g.use_i, 0, 3, g.mi, g.cost, 'gz'))
        for a in M.fa:
            if a.ok:
                for m in range(1, N_MON + 1):
                    v = (a.mdep if a.s1 <= m <= a.end else 0) + (a.adj if m == a.adjm else 0)
                    if v:
                        rows.append((a.use_i, 0, 5, m, v, 'gd'))
        for t in M.txs:
            if t.ok:
                for m in range(1, N_MON + 1):
                    v = (t.mamt if t.s1 <= m <= t.last else 0) + (t.adj if m == t.last else 0)
                    if v:
                        rows.append((t.use_i, 0, 5, m, v, 'tx'))
        self.src = rows

    def osum(self, o, x, m):
        if m > self.L:
            return 0
        return sum(a for ot, k, n_, mm, a, _ in self.src if ot == o and (x is None or n_ == x) and mm == m and ot != 6)

    def bsum(self, k, x, m):
        return sum(a for ot, kk, n_, mm, a, _ in self.src if ot == 6 and kk == k and (x is None or n_ == x) and mm == m)

    def gsum(self, g, m):
        if m > self.L:
            return 0
        return sum(a for ot, k, n_, mm, a, s_ in self.src if ot == g and mm == m)

    # ------------------------------------------------------------------ sow herd depreciation per month
    def sdep(self, m):
        M = self.M
        if m > self.L:
            return 0
        v = sum(z.dh for z in M.zz if z.ok and z.s1 <= m <= z.e)
        for x in M.bd:
            if x.ok and x.typ >= 8 and 0 < x.mi < m:
                z = M.zz[x.sw - 1]
                if z.s1 <= m <= z.e:
                    v -= N(x.heads) * z.d
        for x in M.xs:
            if x.has and x.ok and x.sw > 0 and 0 < x.mi < m:
                z = M.zz[x.sw - 1]
                if z.s1 <= m <= z.e:
                    v -= N(x.heads) * z.d
        return v

    def cull_rows(self):
        M = self.M
        out = []
        for x in M.bd:
            if x.ok and x.typ >= 8:
                out.append((x.sw, x.mi, N(x.heads), x.typ, x.date))
        for x in M.xs:
            if x.has and x.ok and x.sw > 0:
                out.append((x.sw, x.mi, N(x.heads), 'sale', x.date))
        return out

    def cull_nv(self, sw, mi, heads):
        z = self.M.zz[sw - 1]
        n = min(z.L, max(0, mi - z.s1 + 1))
        return heads * (z.ph - z.pa - z.d * n)

    # ------------------------------------------------------------------ months: pools, sow herd, batches
    def _months(self):
        M = self.M
        self.ydd = {}
        culls = self.cull_rows()
        # batch state
        bat = {}
        for k, b in enumerate(M.pc, 1):
            bat[k] = dict(ok=b.ok, s=b.s if b.ok else 0, h0=b.h0 if b.ok else 0, c0=b.c0 if b.ok else 0, rows={})
        carry = M.qc.get(7, 0)
        prevH = {k: None for k in bat}
        prevC = {k: None for k in bat}
        for m in range(1, N_MON + 1):
            act = m <= self.L
            y = dict(m=m, act=act, days=days_in(m, self.open))
            for o, pre in ((1, 'S'), (2, 'A'), (3, 'B')):
                for x in NAT:
                    v = self.osum(o, x, m) if act else 0
                    if o == 1 and x == 5:
                        v += self.sdep(m)
                    y[f'{pre}{x}'] = v
            y['sdep'] = self.sdep(m)
            for o, kk in ((2, 'AK'), (3, 'BK'), (1, 'SK')):
                v = 0
                if act:
                    v += sum(l.kg for l in M.ly if l.ok and l.ut == o and l.mi == m)
                    v += sum(p.kg for p in M.pdr if p.ok and p.ut == o and p.mi == m)
                    v += sum(c.kg for c in M.cg if c.has and c.ok and c.ut == o and c.nat == 1 and c.mi == m)
                y[kk] = v
            # sow heads
            ent = lambda mm: sum(z.h for z in M.zz if z.ok and z.h > 0 and z.im == mm)
            y['sh0'] = sum(z.h for z in M.zz if z.ok and z.h > 0 and z.im < m) - sum(h for sw, mi, h, t, _ in culls if 0 < mi <= m - 1)
            y['sin'] = ent(m)
            y['sout'] = sum(h for sw, mi, h, t, _ in culls if mi == m)
            y['sh1'] = y['sh0'] + y['sin'] - y['sout']
            if act:
                hdin = sum(z.h * left(z.din_v) for z in M.zz if z.ok and z.h > 0 and z.im == m and z.im >= 1 and isinstance(z.din_v, D))
                hdc = sum(-h * left(d) for sw, mi, h, t, d in culls if mi == m)
                y['shd'] = max(0, y['sh0'] * y['days'] + hdin + hdc)
            else:
                y['shd'] = 0
            y['sdir'] = sum(y[f'S{x}'] for x in NAT)
            # batches (a): heads, direct, bases
            rows_m = {}
            for k, bb in bat.items():
                s = bb['s']
                if not bb['ok'] or s == 0:
                    continue
                j = m - s + 1
                if j < 1 or j > N_LIFE:
                    continue
                ract = act and m <= N_MON
                key = k * 100 + m
                H0 = bb['h0'] if j == 1 else prevH[k]
                C0 = bb['c0'] if j == 1 else prevC[k]
                r = dict(k=k, j=j, m=m, act=ract, H0=H0, C0=C0)
                cgr = [c for c in M.cg if c.has and c.bk == key]
                bdr = [x for x in M.bd if x.ok and x.k == k and x.mi == m]
                xsr = [x for x in M.xs if x.has and x.ok and x.k == k and x.mi == m]
                g = (lambda v: v) if ract else (lambda v: 0)
                r['bh'] = g(sum(N(c.heads) for c in cgr if c.cat == 4))
                r['bc'] = g(sum(c.a for c in cgr if c.cat == 4))
                r['wh'] = g(sum(N(x.heads) for x in bdr if x.typ == 1))
                r['gh'] = g(sum(N(x.heads) for x in bdr if x.typ == 7))
                for x in NAT:
                    r[f'd{x}'] = g(self.bsum(k, x, m))
                r['dir'] = sum(r[f'd{x}'] for x in NAT)
                hd = (H0 * y['days'] + sum(c.hd for c in cgr) + sum(x_hd(x) for x in bdr) + sum(-N(x.heads) * left(x.date) for x in xsr))
                r['hd'] = g(max(0, hd))
                base = lambda code: {1: r['hd'], 2: r['d1'], 3: r['dir']}[code]
                r['bA'] = g(base(M.alloc_a))
                r['bB'] = g(base(M.alloc_b))
                for t, kk in ((2, 'dead'), (3, 'sl'), (4, 'self'), (5, 'gilt'), (6, 'loss')):
                    r[kk] = g(sum(N(x.heads) for x in bdr if x.typ == t))
                r['gv'] = g(sum(N(x.val) for x in bdr if x.typ == 5))
                r['sold'] = g(sum(N(x.heads) for x in xsr))
                r['inkg'] = g(sum(c.kg for c in cgr if c.cat == 4) + sum(N(x.wt) for x in bdr if x.typ == 1))
                r['outkg'] = g(sum(N(x.kg) for x in xsr) + sum(N(x.wt) for x in bdr if x.typ in (3, 4)))
                r['dkg'] = g(sum(N(x.wt) for x in bdr if x.typ == 2))
                r['fkg0'] = g(sum(l.kg for l in M.ly if l.ok and l.ut == 6 and l.k == k and l.mi == m) +
                              sum(p.kg for p in M.pdr if p.ok and p.ut == 6 and p.k == k and p.mi == m) +
                              sum(c.kg for c in cgr if c.nat == 1))
                rows_m[k] = r
            y['sbB'] = ({1: y['shd'] * M.sowf, 2: y['S1'], 3: y['sdir']}[M.alloc_b]) if act else 0
            y['sumA'] = sum(r['bA'] for r in rows_m.values()) if act else 0
            y['sumB'] = (sum(r['bB'] for r in rows_m.values()) + y['sbB']) if act else 0
            y['Atot'] = sum(y[f'A{x}'] for x in NAT)
            y['Btot'] = sum(y[f'B{x}'] for x in NAT)
            y['ssB'] = y['sbB'] / y['sumB'] if y['sumB'] > 0 else 0
            for x in NAT:
                y[f'sa{x}'] = y['ssB'] * y[f'B{x}']
            y['salloc'] = sum(y[f'sa{x}'] for x in NAT)
            y['scost'] = y['sdir'] + y['salloc']
            y['cin'] = carry
            y['W'] = sum(N(x.heads) for x in M.bd if x.ok and x.typ == 1 and x.mi == m)
            y['unit'] = (y['cin'] + y['scost']) / y['W'] if y['W'] > 0 else 0
            y['pout'] = y['cin'] + y['scost'] if y['W'] > 0 else 0
            y['carry'] = y['cin'] + y['scost'] - y['pout']
            carry = y['carry']
            y['uaA'] = 0 if y['sumA'] > 0 else y['Atot']
            y['uaB'] = 0 if y['sumB'] > 0 else y['Btot']
            # batches (b): costs
            for k, r in rows_m.items():
                r['wc'] = r['wh'] * y['unit'] if r['act'] else 0
                r['ih'] = r['bh'] + r['wh'] + r['gh']
                r['ic'] = r['bc'] + r['wc']
                r['sA'] = (r['bA'] / y['sumA'] if y['sumA'] > 0 else 0) if r['act'] else 0
                r['sB'] = (r['bB'] / y['sumB'] if y['sumB'] > 0 else 0) if r['act'] else 0
                for x in NAT:
                    r[f'a{x}'] = (r['sA'] * y[f'A{x}'] + r['sB'] * y[f'B{x}']) if r['act'] else 0
                r['alloc'] = sum(r[f'a{x}'] for x in NAT)
                r['T'] = r['C0'] + r['ic'] + r['dir'] + r['alloc']
                den = r['H0'] + r['ih'] - ((r['dead'] + r['loss']) if M.death == 1 else 0) - r['gilt']
                r['den'] = den
                r['u'] = (r['T'] - r['gv']) / den if den > 0.000001 else 0
                r['soldc'] = r['sold'] * r['u']
                r['slc'] = r['sl'] * r['u']
                r['selfc'] = r['self'] * r['u']
                r['deadc'] = (r['dead'] + r['loss']) * r['u'] if M.death == 2 else 0
                r['H1'] = r['H0'] + r['ih'] - r['dead'] - r['loss'] - r['sold'] - r['sl'] - r['self'] - r['gilt']
                r['rem'] = r['T'] - r['gv'] - r['soldc'] - r['slc'] - r['selfc'] - r['deadc']
                last = r['j'] == N_LIFE and r['act']
                r['clr'] = r['rem'] if (r['H1'] <= 0.000001 or last) else 0
                r['C1'] = r['rem'] - r['clr']
                r['fkg'] = r['fkg0'] + (r['sA'] * y['AK'] + r['sB'] * y['BK'] if r['act'] else 0)
                bat[k]['rows'][m] = r
                prevH[k], prevC[k] = r['H1'], r['C1']
            for kk in ('H0', 'C0', 'bh', 'bc', 'wh', 'wc', 'gh', 'dir', 'alloc', 'dead', 'loss', 'sold', 'sl', 'self', 'gilt', 'gv', 'soldc',
                       'slc', 'selfc', 'deadc', 'clr', 'H1', 'C1', 'inkg', 'outkg', 'dkg', 'hd'):
                y['b' + kk] = sum(r[kk] for r in rows_m.values())
            for x in NAT:
                y[f'bn{x}'] = sum(r[f'd{x}'] + r[f'a{x}'] for r in rows_m.values())
            self.ydd[m] = y
        self.bat = bat
        # sales cost per row
        for x in M.xs:
            if x.has and x.ok and x.k > 0:
                rr = bat[x.k]['rows'].get(x.mi)
                x.u = rr['u'] if rr else 0
            else:
                x.u = 0
            x.cost = (N(x.heads) if (x.has and x.ok) else 0) * x.u

    def batch_at(self, k, n, key):
        """H1/C1 of batch k at the end of month n (A 区 rule: before it came in → 0 except 开账 stock; past its life → last row)"""
        b = self.bat[k]
        if not b['ok'] or b['s'] == 0:
            return 0
        t = n - b['s'] + 1
        if t < 1:
            return (b['h0'] if key == 'H1' else b['c0']) if (b['s'] == 1 and n == 0) else 0
        m = b['s'] + min(N_LIFE, t) - 1
        r = b['rows'].get(m)
        return r[key] if r else 0

    # ------------------------------------------------------------------ 种猪、固定资产、长期待摊
    def _sows(self):
        M = self.M
        culls = self.cull_rows()
        self.zzd = []
        for i, z in enumerate(M.zz, 1):
            ok = 1 if (z.ok and z.h > 0) else 0
            d = dict(ok=ok, z=z)
            for nk, n in (('0', 0), ('s', self.s), ('b', self.b), ('e', self.e)):
                rem = (z.h if z.im <= n else 0) - sum(h for sw, mi, h, t, _ in culls if sw == i and 0 < mi <= n) if ok else 0
                nn = min(z.L, max(0, min(n, self.L) - z.s1 + 1))
                d['r' + nk] = rem
                d['c' + nk] = rem * z.ph if ok else 0
                d['a' + nk] = rem * (z.pa + z.d * nn) if ok else 0
            d['dm'] = (z.d * d['rb'] if (ok and 1 <= self.now <= self.L and z.s1 <= self.now <= z.e) else 0)
            d['chm'] = sum(h for sw, mi, h, t, _ in culls if sw == i and mi == self.now) if ok else 0
            d['cnm'] = sum(self.cull_nv(sw, mi, h) for sw, mi, h, t, _ in culls if sw == i and mi == self.now) if ok else 0
            d['act'] = 1 if (ok and z.im <= self.e and (d['re'] > 0 or d['chm'] > 0)) else 0
            d['eqp'] = z.h * z.ph if (ok and z.src_i == 1 and z.bh == 0) else 0
            self.zzd.append(d)

    def _assets(self):
        M = self.M
        ye = min(self.e, self.L)
        self.gdd = []
        for a in M.fa:
            ok = a.ok
            d = dict(a=a, ok=ok)
            for nk, n in (('0', 0), ('s', self.s), ('e', self.e)):
                held = 1 if (ok and a.acq <= n and a.di > n) else 0
                acc = a.base + a.mdep * max(0, min(a.end, min(n, self.L)) - a.s1 + 1) + (a.adj if (a.adjm > 0 and a.adjm <= min(n, self.L)) else 0)
                d['k' + nk] = held * N(a.cost)
                d['a' + nk] = held * acc
            if not ok or self.now < 1 or self.now > self.L:
                d['dm'] = 0
            else:
                d['dm'] = (a.mdep if a.s1 <= self.now <= a.end else 0) + (a.adj if self.now == a.adjm else 0)
            d['dy'] = (a.mdep * max(0, min(a.end, ye) - max(a.s1, self.y0) + 1) +
                       (a.adj if (self.y0 <= a.adjm <= ye and a.adjm > 0) else 0)) if ok else 0
            d['act'] = 1 if (ok and a.acq <= self.e and a.di >= self.y0) else 0
            self.gdd.append(d)
        self.txd = []
        for t in M.txs:
            ok = t.ok
            d = dict(t=t, ok=ok)
            for nk, n in (('0', 0), ('s', self.s), ('e', self.e)):
                held = 1 if (ok and t.acq <= n) else 0
                done = t.base + t.mamt * max(0, min(t.last, min(n, self.L)) - t.s1 + 1) + (t.adj if (t.last > 0 and t.last <= min(n, self.L)) else 0)
                d['l' + nk] = held * (N(t.cost) - done)
            if not ok or self.now < 1 or self.now > self.L:
                d['dm'] = 0
            else:
                d['dm'] = (t.mamt if t.s1 <= self.now <= t.last else 0) + (t.adj if self.now == t.last else 0)
            d['dy'] = (t.mamt * max(0, min(t.last, ye) - max(t.s1, self.y0) + 1) +
                       (t.adj if (self.y0 <= t.last <= ye and t.last > 0) else 0)) if ok else 0
            d['act'] = 1 if (ok and t.acq <= self.e and (d['le'] > 0.005 or d['dy'] != 0)) else 0
            self.txd.append(d)

    # ------------------------------------------------------------------ 往来、账户
    def _parties(self):
        M = self.M
        self.wlg = []
        for p, x in enumerate(M.dw, 1):
            ok = x.ok
            d = dict(x=x, ok=ok, type=x.type_i if ok else 0)
            h0, o0 = (x.ar0 - x.ap0, x.o0) if ok else (0, 0)

            def hb(n):
                return (h0 + sum(s.a for s in M.xs if s.has and s.cp == p and 0 < s.mi <= n) -
                        sum(c.a for c in M.cg if c.has and c.sp == p and 0 < c.mi <= n) -
                        sum(f.ae for f in M.fy if f.p_i == p and 0 < f.mi <= n) -
                        sum(z.net for z in M.zj if z.p_i == p and z.eff in (1, 2) and 0 < z.mi <= n))

            def ob(n):
                return o0 - sum(z.net for z in M.zj if z.p_i == p and z.eff == 10 and 0 < z.mi <= n)
            d['h0'], d['o0'] = h0, o0
            d['hs'], d['os'] = (hb(self.s), ob(self.s)) if ok else (0, 0)
            d['he'], d['oe'] = (hb(self.e), ob(self.e)) if ok else (0, 0)
            for sfx, lo, hi in (('m', self.now, self.now), ('y', self.y0, self.e)):
                inr = lambda mi: lo <= mi <= hi and mi > 0
                d['s' + sfx] = sum(s.a for s in M.xs if s.has and s.cp == p and inr(s.mi)) if ok else 0
                d['p' + sfx] = sum(c.a for c in M.cg if c.has and c.sp == p and inr(c.mi)) if ok else 0
                d['f' + sfx] = sum(f.ae for f in M.fy if f.p_i == p and inr(f.mi)) if ok else 0
                d['r' + sfx] = sum(z.net for z in M.zj if z.p_i == p and z.eff == 1 and inr(z.mi)) if ok else 0
                d['q' + sfx] = -sum(z.net for z in M.zj if z.p_i == p and z.eff == 2 and inr(z.mi)) if ok else 0
            d['oy'] = d['oe'] - d['os'] if ok else 0
            d['act'] = 1 if (ok and (abs(d['hs']) > 0.005 or abs(d['he']) > 0.005 or abs(d['os']) > 0.005 or abs(d['oe']) > 0.005 or
                                     abs(d['sy']) + abs(d['py']) + abs(d['fy']) + abs(d['ry']) + abs(d['qy']) > 0.005)) else 0
            self.wlg.append(d)

    def _accounts(self):
        M = self.M
        self.zhd = []
        for a, row in enumerate(M.acc_rows, 1):
            ok = 1 if (tx(row[0]) and M.acc_first[a - 1]) else 0
            b0 = M.acc_open[a - 1] if ok else 0

            def bal(n):
                return (b0 + sum(z.net for z in M.zj if z.acc_i == a and 0 < z.mi <= n) -
                        sum(z.net for z in M.zj if z.peer_i == a and z.eff == 12 and 0 < z.mi <= n))

            def io(sign, lo, hi):
                inr = lambda z: lo <= z.mi <= hi and z.mi > 0
                if sign > 0:
                    return (sum(z.net for z in M.zj if z.acc_i == a and z.net > 0 and inr(z)) -
                            sum(z.net for z in M.zj if z.peer_i == a and z.eff == 12 and z.net < 0 and inr(z)))
                return (-sum(z.net for z in M.zj if z.acc_i == a and z.net < 0 and inr(z)) +
                        sum(z.net for z in M.zj if z.peer_i == a and z.eff == 12 and z.net > 0 and inr(z)))
            d = dict(ok=ok, name=row[0], type=M.acc_type[a - 1] if ok else 0, b0=b0)
            if ok:
                d.update(bs=bal(self.s), bb=bal(self.b), be=bal(self.e), im=io(1, self.now, self.now), om=io(-1, self.now, self.now),
                         iy=io(1, self.y0, self.e), oy=io(-1, self.y0, self.e))
            else:
                d.update(bs=0, bb=0, be=0, im=0, om=0, iy=0, oy=0)
            self.zhd.append(d)

    # ------------------------------------------------------------------ 利润表
    def _pl(self):
        M = self.M
        culls = self.cull_rows()
        for m, y in self.ydd.items():
            for t in range(1, 7):
                y[f'rv{t}'] = sum(x.a for x in M.xs if x.has and x.ok and x.typ == t and x.mi == m)
                y[f'cs{t}'] = sum(x.cost for x in M.xs if x.has and x.ok and x.typ == t and x.mi == m)
                y[f'hs{t}'] = sum(N(x.heads) for x in M.xs if x.has and x.ok and x.typ == t and x.mi == m)
                y[f'ks{t}'] = sum(N(x.kg) for x in M.xs if x.has and x.ok and x.typ == t and x.mi == m)
            y['chs'] = sum(h for sw, mi, h, t, _ in culls if t == 'sale' and mi == m)
            y['cvs'] = sum(self.cull_nv(sw, mi, h) for sw, mi, h, t, _ in culls if t == 'sale' and mi == m)
            for tt in (8, 9):
                y[f'ch{tt}'] = sum(h for sw, mi, h, t, _ in culls if t == tt and mi == m)
                y[f'cv{tt}'] = sum(self.cull_nv(sw, mi, h) for sw, mi, h, t, _ in culls if t == tt and mi == m)
            for g in (4, 5, 7, 8, 9, 10, 11, 12, 13):
                y[f'g{g}'] = self.gsum(g, m)
            y['dg'] = sum(N(a.damt) - N(a.cost) + a.cumd for a in M.fa if a.ok and a.di == m)
            y['fyall'] = sum(a for ot, k, n_, mm, a, s_ in self.src if s_ == 'fy' and mm == m) if m <= self.L else 0
            leaf = {'r1': y['rv1'], 'r2': y['rv2'], 'r3': y['rv3'], 'r4': y['rv4'], 'r5': y['rv5'], 'r6': y['rv6'],
                    'c1': y['cs1'] + y['cs5'] + y['cs6'], 'c2': y['cs2'] + y['cs3'] + y['bslc'], 'c3': y['cs4'], 'c4': y['cvs'] + y['cv8'],
                    'c5': y['g9'], 'c6': y['bclr'], 'c7': y['uaA'] + y['uaB'], 'c8': y['bdeadc'], 'e1': y['g5'], 'e2': y['g4'] + y['bselfc'],
                    'e3': y['g7'], 'e4': y['g8'], 'o1': -y['g12'], 'o2': -y['g13'], 'o3': y['dg'], 'o4': y['g10'] + y['cv9'], 'it': y['g11']}
            for k, _ in RB.PL_LINES:
                if k in leaf:
                    y[k] = leaf[k]
                elif k in RB.POS_SUB:
                    y[k] = sum(leaf[x] for x in RB.SUBTOTALS[k])
                else:
                    y[k] = sum(RB.PL_SIGN[x] * leaf[x] for x in RB.SUBTOTALS[k])
        c = 0
        cf = 0
        for m in range(1, N_MON + 1):
            c += self.ydd[m]['np']
            cf += self.ydd[m]['fyall']
            self.ydd[m]['cnp'] = c
            self.ydd[m]['cfy'] = cf

    def now_(self, k):
        return self.ydd[self.now][k] if self.now >= 1 else 0

    def year_(self, k):
        return self.yr(lambda m: self.ydd[m][k])

    def at_m(self, k, i):
        mm = self.ys + i - 1
        return self.ydd[mm][k] if 1 <= mm <= N_MON else 0

    # ------------------------------------------------------------------ 资产负债表
    def _bs(self):
        M = self.M
        self.bsv = {}
        for col, which, n in (('B', 'e', self.e), ('C', 's', self.s), ('D', '0', 0)):
            W = self.wlg
            hk, ok_ = {'0': ('h0', 'o0'), 's': ('hs', 'os'), 'e': ('he', 'oe')}[which]
            zc = {'0': 'b0', 's': 'bs', 'e': 'be'}[which]
            up = lambda mi: 0 < mi <= n
            qc = lambda it: M.qc.get(it, 0)
            zjsum = lambda eff: sum(z.net for z in M.zj if z.eff == eff and up(z.mi))
            pend = -sum(z.net for z in M.zj if z.eff == 0 and z.ok and up(z.mi))
            noparty = -sum(z.net for z in M.zj if z.eff == 10 and z.p_i == 0 and up(z.mi))
            ppd = sum(f.ae for f in M.fy if up(f.mi)) - (0 if n < 1 else self.ydd[min(n, self.L)]['cfy'])
            fy_np = sum(f.ae for f in M.fy if f.p_i == 0 and up(f.mi))
            eq = (qc(4) + sum(N(d['a'].cost) for d in self.gdd if d['a'].isnew and d['a'].acq <= n) +
                  sum(N(d['t'].cost) for d in self.txd if d['t'].isnew and d['t'].acq <= n) +
                  sum(d['eqp'] for d in self.zzd if d['ok'] and d['z'].im <= n) -
                  sum(N(d['a'].damt) for d in self.gdd if d['ok'] and d['a'].di <= n) + zjsum(CT['购置资产']))
            bal = [d[zc] for d in self.zhd]
            types = [d['type'] for d in self.zhd]
            pos = lambda xs: sum(v for v in xs if v > 0)
            neg = lambda xs: sum(-v for v in xs if v < 0)
            v = {}
            v['cash'] = sum(b for b, t, d in zip(bal, types, self.zhd) if t != 5 and d['ok']) + pos([b for b, t in zip(bal, types) if t == 5])
            v['ar'] = pos([w[hk] for w in W if w['type'] == 1])
            v['pre'] = pos([w[hk] for w in W if w['type'] == 2])
            v['oar'] = pos([w[hk] for w in W if w['type'] >= 3]) + pos([w[ok_] for w in W]) + qc(5) + max(0, noparty) + max(0, -eq)
            v['chk_a'] = max(0, pend)
            v['inv'] = sum(self.mat_at(j, n, 'a1') for j in self.mat)
            v['bio'] = sum(self.batch_at(k, n, 'C1') for k in self.bat)
            v['carry'] = qc(7) if n < 1 else self.ydd[n]['carry']
            v['ppd'] = max(0, ppd)
            v['sow_c'] = sum(d['c' + which] for d in self.zzd)
            v['sow_a'] = sum(d['a' + which] for d in self.zzd)
            v['fa_c'] = sum(d['k' + which] for d in self.gdd)
            v['fa_a'] = sum(d['a' + which] for d in self.gdd)
            v['ltp'] = sum(d['l' + which] for d in self.txd)
            v['ap'] = neg([w[hk] for w in W if w['type'] == 2])
            v['adv'] = neg([w[hk] for w in W if w['type'] == 1])
            v['wage'] = qc(1) + sum(g.net for g in M.gz if up(g.mi)) + zjsum(CT['发工资'])
            v['wh'] = qc(2) + sum(g.wh for g in M.gz if up(g.mi)) + zjsum(CT['缴社保个税'])
            v['eqp'] = max(0, eq)
            v['loan'] = qc(3) + zjsum(CT['借款'])
            v['oap'] = (neg([w[hk] for w in W if w['type'] >= 3]) + neg([w[ok_] for w in W]) + qc(6) + fy_np +
                        neg([b for b, t in zip(bal, types) if t == 5]) + max(0, -noparty))
            v['acc'] = max(0, -ppd)
            v['chk_l'] = max(0, -pend)
            v['cap'] = qc(8) + zjsum(CT['股东投入'])
            v['sow_n'] = v['sow_c'] - v['sow_a']
            v['fa_n'] = v['fa_c'] - v['fa_a']
            from report110 import BS_ASSET, BS_LIAB
            v['ta'] = sum(v[k] for k in BS_ASSET)
            v['tl'] = sum(v[k] for k in BS_LIAB)
            self.bsv[col] = v
        open_re = self.bsv['D']['ta'] - self.bsv['D']['tl'] - self.bsv['D']['cap']
        self.open_re = open_re
        for col, n in (('B', self.e), ('C', self.s), ('D', 0)):
            v = self.bsv[col]
            v['re'] = open_re + (0 if n < 1 else self.ydd[n]['cnp']) + sum(z.net for z in M.zj if z.eff == CT['分红取款'] and 0 < z.mi <= n)
            v['te'] = v['cap'] + v['re']
            v['tle'] = v['tl'] + v['te']
            v['chk'] = round(v['ta'] - v['tle'], 2)


def x_hd(x):
    """head-days of one 猪只变动 row (into / out of a batch)"""
    if not x.ok or x.k == 0:
        return 0
    return (1 if x.typ in (1, 7) else -1) * N(x.heads) * left(x.date)


# ============================================================================= compare
def check_report(M, B, ck, view):
    import report110
    from openpyxl import Workbook
    if not RB.ROWS:
        report110.build_report(Workbook(), ext=False)
    R = RB.ROWS
    V = View(M, view)
    ydd = V.ydd
    # 利润表
    for k, lab in RB.PL_LINES:
        rr = R[f'lr_{k}']
        ck.eq(f'利润表 {lab} 本月', B.v(RB.LR, 'B', rr), V.now_(k))
        ck.eq(f'利润表 {lab} 本年', B.v(RB.LR, 'C', rr), V.year_(k))
        for i in range(1, 13):
            ck.eq(f'利润表 {lab} {i}月', B.v(RB.LR, 3 + i, rr), V.at_m(k, i))
    # 资产负债表
    from report110 import BS_ROWS
    for col in 'BCD':
        for k, lab in BS_ROWS:
            if k in ('h', 'h2', 'h3'):
                continue
            ck.eq(f'资产负债表 {lab} {col}', B.v(RB.ZC, col, R[f'zc_{k}']), V.bsv[col][k])
    ck.eq('开账倒算', B.v(RB.ZC, 'B', R['zc_chk'] + 2), V.open_re)
    # 月度底稿 key columns
    for m in range(1, N_MON + 1):
        y = ydd[m]
        rr = RB.D0 + m - 1
        from ledger110b import YD
        for k in ('unit', 'carry', 'scost', 'salloc', 'Atot', 'Btot', 'sumA', 'sumB', 'uaA', 'uaB', 'sh0', 'sh1', 'shd', 'W', 'bH1', 'bC1',
                  'sdep', 'np', 'cnp'):
            ck.eq(f'月度底稿 {m} {k}', B.v(RB.YDD, YD[k], rr), y[k])
    # 批次底稿 C 区
    from ledger110 import PRC, pr_row
    for k, b in V.bat.items():
        for m, r in b['rows'].items():
            rr = pr_row(k, r['j'])
            for kk in ('H0', 'C0', 'ih', 'ic', 'dir', 'hd', 'alloc', 'T', 'u', 'H1', 'C1', 'clr', 'soldc'):
                ck.eq(f'批次底稿 {M.pc[k - 1].no} {m} {kk}', B.v(RB.PCD, PRC[kk], rr), r[kk])
    # 物料底稿 C 区
    from ledger110 import MR, mr_row
    for j, d in V.mat.items():
        if not d['ok']:
            continue
        for m, r in d['rows'].items():
            if m > V.L + 1:
                continue
            rr = mr_row(j, m)
            for kk in ('u', 'q1', 'a1'):
                ck.eq(f'物料底稿 {M.ml[j - 1].name} {m} {kk}', B.v(RB.WLD, MR[kk], rr), r[kk])
    check_reports2(M, B, ck, V, R)
    check_reports3(M, B, ck, V, R)
    return V


def check_reports2(M, B, ck, V, R):
    """the visible report sheets (cost tables, lists)"""
    ydd = V.ydd
    # 仔猪成本
    from report110 import ZC_ROWS, FT_ROWS, CB_ROWS
    for k, lab, col_, fmt in ZC_ROWS:
        rr = R[f'zcb_{k}']
        if k in ('sh0', 'cin'):
            want = ydd[V.y0][col_] if V.y0 <= N_MON else 0
        elif k in ('sh1', 'carry'):
            want = ydd[V.e][col_] if V.e >= 1 else 0
        elif k == 'unit':
            w = V.year_('W')
            want = V.year_('pout') / w if w > 0 else ''
        else:
            want = V.year_(col_)
        ck.eq(f'仔猪成本 {lab} 本年', B.v(RB.ZCB, 'B', rr), want)
        for i in range(1, 13):
            v = V.at_m(col_, i)
            if k == 'unit' and not V.at_m('W', i) > 0:
                v = ''
            ck.eq(f'仔猪成本 {lab} {i}月', B.v(RB.ZCB, 2 + i, rr), v)
    # 制造费用分摊 ①
    for k, lab, col_ in FT_ROWS:
        rr = R[f'ft_{k}']
        if col_:
            yv, mv = V.year_(col_), (lambda i, c=col_: V.at_m(c, i))
        elif k == 'bb':
            yv = V.year_('Btot') - V.year_('salloc') - V.year_('uaB')
            mv = lambda i: V.at_m('Btot', i) - V.at_m('salloc', i) - V.at_m('uaB', i)
        else:
            yv = V.year_('Atot') - V.year_('uaA')
            mv = lambda i: V.at_m('Atot', i) - V.at_m('uaA', i)
        ck.eq(f'制造费用分摊 {lab} 本年', B.v(RB.FTB, 'B', rr), yv)
        for i in range(1, 13):
            ck.eq(f'制造费用分摊 {lab} {i}月', B.v(RB.FTB, 2 + i, rr), mv(i))
    # 成本核算表 ①
    f_now = lambda k: V.now_(k)
    f_year = lambda k: V.year_(k)
    yfirst = lambda k: ydd[V.y0][k] if V.y0 <= N_MON else 0
    yend = lambda k: ydd[V.e][k] if V.e >= 1 else 0
    for blk, (f_, fs, fe, cs, cb, ct) in enumerate(((f_now, f_now, f_now, 'B', 'C', 'D'), (f_year, yfirst, yend, 'E', 'F', 'G'))):
        sow = {'h0': fs('sh0'), 'c0': fs('cin'), 'ih': f_('sin'), 'ic': 0, 'cost': f_('scost'), 'alloc': f_('salloc'), 'dead': f_('ch9'),
               'sold': f_('chs'), 'sl': 0, 'selfg': 0, 'cull': f_('ch8'), 'wean': f_('W'), 'o_wean': f_('pout'), 'o_sold': 0, 'o_sl': 0,
               'o_self': 0, 'o_gilt': 0, 'o_dead': 0, 'o_clr': 0, 'h1': fe('sh1'), 'c1': fe('carry'), 'u1': '',
               'pu': f_('pout') / f_('W') if f_('W') > 0 else ''}
        bat = {'h0': fs('bH0'), 'c0': fs('bC0'), 'ih': f_('bbh') + f_('bwh') + f_('bgh'), 'ic': f_('bbc') + f_('bwc'),
               'cost': f_('bdir') + f_('balloc'), 'alloc': f_('balloc'), 'dead': f_('bdead') + f_('bloss'), 'sold': f_('bsold'),
               'sl': f_('bsl'), 'selfg': f_('bself') + f_('bgilt'), 'cull': 0, 'wean': 0, 'o_wean': 0, 'o_sold': f_('bsoldc'),
               'o_sl': f_('bslc'), 'o_self': f_('bselfc'), 'o_gilt': f_('bgv'), 'o_dead': f_('bdeadc'), 'o_clr': f_('bclr'),
               'h1': fe('bH1'), 'c1': fe('bC1'), 'u1': fe('bC1') / fe('bH1') if fe('bH1') > 0 else '', 'pu': ''}
        for x in NAT:
            sow[f'n{x}'] = f_(f'S{x}') + f_(f'sa{x}')
            bat[f'n{x}'] = f_(f'bn{x}')
        sow['tot'] = sow['c0'] + sow['ic'] + sow['cost']
        bat['tot'] = bat['c0'] + bat['ic'] + bat['cost']
        for k, lab in CB_ROWS:
            rr = R[f'cb_{k}']
            ck.eq(f'成本核算表 {lab} {cs}', B.v(RB.CBH, cs, rr), sow[k])
            ck.eq(f'成本核算表 {lab} {cb}', B.v(RB.CBH, cb, rr), bat[k])
            tv = '' if k in ('u1', 'pu') else sow[k] + bat[k]
            ck.eq(f'成本核算表 {lab} {ct}', B.v(RB.CBH, ct, rr), tv)
    # 成本核算表 ② and 批次成本 lists
    from report110 import CB_LIST, PB_LIST
    rows_m, rows_l = [], []
    for k, b in V.bat.items():
        if not b['ok'] or b['s'] == 0:
            continue
        r = b['rows'].get(V.now) if V.now >= 1 else None
        ti = V.now - b['s'] + 1
        tv = 1 if (V.now >= 1 and 1 <= ti <= N_LIFE) else 0
        if tv and r:
            am = (r['H0'] != 0 or r['bh'] + r['wh'] + r['gh'] != 0 or abs(r['T']) > 0.005 or
                  r['dead'] + r['loss'] + r['sold'] + r['sl'] + r['self'] + r['gilt'] != 0)
            if am:
                rows_m.append((k, r))
        if b['s'] <= V.e:
            rows_l.append(k)
    base_r = R['cb_list']
    for i, (k, r) in enumerate(rows_m):
        rr = base_r + i
        b = M.pc[k - 1]
        vals = {'no': b.no, 'src': b.src, 'H0m': r['H0'], 'C0m': r['C0'], 'ih': r['bh'] + r['wh'] + r['gh'], 'ic': r['bc'] + r['wc'],
                'cost': r['dir'] + r['alloc'], 'allocm': r['alloc'], 'deadl': r['dead'] + r['loss'], 'soldm': r['sold'], 'slm': r['sl'],
                'oth': r['self'] + r['gilt'], 'outc': r['soldc'] + r['slc'] + r['selfc'] + r['deadc'] + r['gv'] + r['clr'],
                'H1m': r['H1'], 'C1m': r['C1'], 'um': r['C1'] / r['H1'] if r['H1'] > 0 else '', 'hdm': r['hd']}
        for x in NAT:
            vals[f'n{x}m'] = r[f'd{x}'] + r[f'a{x}']
        for j, kk in enumerate(CB_LIST):
            ck.eq(f'成本核算表② {b.no} {kk}', B.v(RB.CBH, 1 + j, rr), vals[kk])
    ck.eq('成本核算表② 下一行空', B.v(RB.CBH, 1, base_r + len(rows_m)), '')
    for i, k in enumerate(rows_l):
        rr = 5 + i
        b, bb = M.pc[k - 1], V.bat[k]
        life = lambda kk: sum(r[kk] for m, r in bb['rows'].items() if m <= V.e)
        hin = bb['h0'] + life('bh') + life('wh') + life('gh')
        cin = bb['c0'] + life('bc') + life('wc')
        outh = life('sold') + life('sl') + life('self')
        outc = life('soldc') + life('slc') + life('selfc') + life('deadc') + life('clr')
        outkg, dkg, inkg = life('outkg'), life('dkg'), life('inkg') + bb['c0'] * 0 + M.pc[k - 1].w0
        gain = outkg + dkg - inkg
        H1e = V.batch_at(k, V.e, 'H1')
        C1e = V.batch_at(k, V.e, 'C1')
        feed = life('fkg')
        vals = {'no': b.no, 'src': b.src, 'din': b.din, 'hin': hin, 'cin': cin, 'dead': life('dead') + life('loss'), 'out': outh,
                'gilt': life('gilt'), 'H1e': H1e, 'C1e': C1e, 'outkg': outkg, 'outc': outc, 'uh': outc / outh if outh > 0 else '',
                'ukg': outc / outkg if outkg > 0 else '', 'surv': 1 - (life('dead') + life('loss')) / hin if hin > 0 else '',
                'fcr': feed / gain if (H1e <= 0 and gain > 0 and feed > 0) else '',
                'rev': sum(x.a for x in M.xs if x.has and x.k == k and 0 < x.mi <= V.e),
                'state': '在栏' if H1e > 0 else ('头数是负数' if H1e < 0 else '已清栏')}
        for x in NAT:
            vals[f'Ln{x}'] = life(f'd{x}') + life(f'a{x}')
        vals['ctot'] = cin + sum(vals[f'Ln{x}'] for x in NAT)
        for j, kk in enumerate(PB_LIST):
            ck.eq(f'批次成本 {b.no} {kk}', B.v(RB.PCB, 1 + j, rr), vals[kk])
    ck.eq('批次成本 下一行空', B.v(RB.PCB, 1, 5 + len(rows_l)), '')
    # 首页 checks
    zc = V.bsv['B']
    ck.eq('首页 资产负债表核对', B.v(RB.HOME, 'F', R['home_money_4']), zc['chk'])
    ck.eq('首页 货币资金', B.v(RB.HOME, 'F', R['home_money_0']), zc['cash'])
    ck.eq('首页 营业收入 本月', B.v(RB.HOME, 'B', R['home_biz_0']), V.now_('rev'))
    ck.eq('首页 净利润 本年', B.v(RB.HOME, 'C', R['home_biz_4']), V.year_('np'))
    ck.eq('首页 商品猪月末', B.v(RB.HOME, 'F', R['home_stock_1']), ydd[V.e]['bH1'] if V.e >= 1 else 0)


def _use_txt(u):
    return USES[u - 1] if 1 <= u <= 5 else ''


def check_reports3(M, B, ck, V, R):
    ydd = V.ydd
    import report110b as RP
    # 存栏统计
    for k, lab, col_, how in RP.CL_ROWS:
        if col_ is None and how is None:
            continue
        rr = R[f'cl_{k}']
        if how == 'rate':
            den = lambda f_: f_('bwh') + f_('bbh') + f_('bgh')
            h0y = ydd[V.y0]['bH0'] if V.y0 <= N_MON else 0
            dy = h0y + den(V.year_)
            ck.eq(f'存栏统计 {lab} 本年', B.v(RB.CLT, 'B', rr), (V.year_('bdead') + V.year_('bloss')) / dy if dy > 0 else '')
            for i in range(1, 13):
                f_ = lambda kk: V.at_m(kk, i)
                dm = f_('bH0') + den(f_)
                ck.eq(f'存栏统计 {lab} {i}月', B.v(RB.CLT, 2 + i, rr), (f_('bdead') + f_('bloss')) / dm if dm > 0 else '')
            continue
        yv = {'first': (ydd[V.y0][col_] if V.y0 <= N_MON else 0), 'end': (ydd[V.e][col_] if V.e >= 1 else 0), 'sum': V.year_(col_)}[how]
        ck.eq(f'存栏统计 {lab} 本年', B.v(RB.CLT, 'B', rr), yv)
        for i in range(1, 13):
            ck.eq(f'存栏统计 {lab} {i}月', B.v(RB.CLT, 2 + i, rr), V.at_m(col_, i))
    # 物料进销存
    items = []
    tot = {}
    for j, d in V.mat.items():
        if not d['ok']:
            continue
        x = M.ml[j - 1]
        at = lambda n, kk: V.mat_at(j, n, kk)
        row = lambda kk: d['rows'][V.now][kk] if V.now >= 1 else 0
        yr = lambda kk: sum(d['rows'][m][kk] for m in range(V.y0, V.e + 1))
        v = dict(name=x.name, unit=tx(x.unit) or '公斤', qb=at(V.b, 'q1'), ab=at(V.b, 'a1'), qe=at(V.e, 'q1'), ae=at(V.e, 'a1'),
                 qs=at(V.s, 'q1'), **{'as': at(V.s, 'a1')}, pq=row('qp'), pa=row('ap'), lq=row('ql'), lc=row('cl'), dq=row('qd'),
                 dc=row('cd'), pqy=yr('qp'), pay=yr('ap'), lqy=yr('ql'), lcy=yr('cl'), dqy=yr('qd'), dcy=yr('cd'))
        v['ue'] = v['ae'] / v['qe'] if abs(v['qe']) >= 0.000001 else ''
        for kk, _, fmt in RP.WZ_COLS:
            if fmt == '#,##0.00;[Red]-#,##0.00;"-"':
                tot[kk] = tot.get(kk, 0) + v[kk]
        act = (abs(v['qs']) > 0.000001 or abs(v['as']) > 0.005 or abs(v['qe']) > 0.000001 or abs(v['ae']) > 0.005 or
               abs(v['pqy']) > 0.000001 or abs(v['pay']) > 0.005 or abs(v['lqy']) > 0.000001 or abs(v['dqy']) > 0.000001)
        if act:
            items.append(v)
    for i, v in enumerate(items):
        for jj, (kk, _, _) in enumerate(RP.WZ_COLS):
            ck.eq(f'物料进销存 {v["name"]} {kk}', B.v(RB.WZB, 1 + jj, R['wz_list'] + i), v[kk])
    ck.eq('物料进销存 下一行空', B.v(RB.WZB, 1, R['wz_list'] + len(items)), '')
    for jj, (kk, _, fmt) in enumerate(RP.WZ_COLS):
        if kk in tot:
            ck.eq(f'物料进销存 合计 {kk}', B.v(RB.WZB, 1 + jj, R['wz_list'] - 1), tot[kk])
    # 折旧摊销 ①
    for u in range(1, 6):
        rr = 4 + u
        sm = V.now_('sdep') if u == 1 else 0
        sy = V.year_('sdep') if u == 1 else 0
        gm = sum(d['dm'] for d in V.gdd if d['ok'] and d['a'].use_i == u)
        gy = sum(d['dy'] for d in V.gdd if d['ok'] and d['a'].use_i == u)
        tm = sum(d['dm'] for d in V.txd if d['ok'] and d['t'].use_i == u)
        ty = sum(d['dy'] for d in V.txd if d['ok'] and d['t'].use_i == u)
        for c_, want in (('B', sm), ('C', gm), ('D', tm), ('E', sm + gm + tm), ('F', sy), ('G', gy), ('H', ty), ('I', sy + gy + ty)):
            ck.eq(f'折旧摊销 {USES[u - 1]} {c_}', B.v(RB.ZJT, c_, rr), want)
    sows = [d for d in V.zzd if d['act']]
    for i, d in enumerate(sows):
        rr = R['zjt_sow'] + i
        z = d['z']
        vals = [z.raw[0], z.raw[1], d['re'], d['ce'], d['ae'], d['ce'] - d['ae'], d['dm'], d['chm'], d['cnm']]
        for jj, want in enumerate(vals):
            ck.eq(f'折旧摊销 种猪 {z.raw[0]} {jj}', B.v(RB.ZJT, 1 + jj, rr), want)
    ck.eq('折旧摊销 种猪 下一行空', B.v(RB.ZJT, 1, R['zjt_sow'] + len(sows)), '')
    fas = [d for d in V.gdd if d['act']]
    for i, d in enumerate(fas):
        rr = R['zjt_fa'] + i
        a = d['a']
        dmo = '' if a.di >= FAR else f'{(T.OPEN.year * 12 + T.OPEN.month - 1 + a.di - 1) // 12}-{((T.OPEN.month - 1 + a.di - 1) % 12) + 1:02d}'
        vals = [a.no, a.name, _use_txt(a.use_i), d['ke'], d['ae'], d['ke'] - d['ae'], d['dm'], d['dy'], dmo]
        for jj, want in enumerate(vals):
            ck.eq(f'折旧摊销 固定资产 {a.no} {jj}', B.v(RB.ZJT, 1 + jj, rr), want)
    txs = [d for d in V.txd if d['act']]
    for i, d in enumerate(txs):
        rr = R['zjt_tx'] + i
        t = d['t']
        vals = [t.no, t.name, _use_txt(t.use_i), N(t.cost), d['le'], d['dm'], d['dy']]
        for jj, want in enumerate(vals):
            ck.eq(f'折旧摊销 长期待摊 {t.no} {jj}', B.v(RB.ZJT, 1 + jj, rr), want)
    # 工资汇总
    emps = []
    for e, y in enumerate(M.yg, 1):
        gm = [g for g in M.gz if g.ok and g.emp_i == e and g.mi == V.now]
        gy = [g for g in M.gz if g.ok and g.emp_i == e and V.y0 <= g.mi <= V.e]
        cm, cy = sum(g.cost for g in gm), sum(g.cost for g in gy)
        if cm != 0 or cy != 0:
            emps.append([y.name, y.use, sum(N(g.gross) for g in gm), sum(N(g.soc_p) for g in gm), sum(N(g.tax) for g in gm),
                         sum(N(g.net) for g in gm), sum(N(g.soc_c) for g in gm), cm, cy, sum(N(g.net) for g in gy)])
    for i, vals in enumerate(emps):
        for jj, want in enumerate(vals):
            ck.eq(f'工资汇总 {vals[0]} {jj}', B.v(RB.GZH, 1 + jj, R['gzh_list'] + i), want)
    ck.eq('工资汇总 下一行空', B.v(RB.GZH, 1, R['gzh_list'] + len(emps)), '')
    for u in range(1, 6):
        rr = R['gzh_use'] + u - 1
        ck.eq(f'工资汇总 {USES[u - 1]} 本年', B.v(RB.GZH, 'B', rr), sum(g.cost for g in M.gz if g.ok and g.use_i == u and V.y0 <= g.mi <= V.e))
        for i in range(1, 13):
            mm = V.ys + i - 1
            want = sum(g.cost for g in M.gz if g.ok and g.use_i == u and g.mi == mm) if 1 <= mm <= N_MON else 0
            ck.eq(f'工资汇总 {USES[u - 1]} {i}月', B.v(RB.GZH, 2 + i, rr), want)
    # 销售汇总 ①
    for t in range(1, 7):
        rr = 4 + t
        for blk, f_ in ((0, V.now_), (1, V.year_)):
            base = 1 + blk * 6
            heads = f_(f'hs{t}') + (f_('bsl') if t == 2 else 0)
            cost = f_(f'cs{t}') + (f_('bslc') if t == 2 else f_('cvs') if t == 5 else 0)
            kg, amt = f_(f'ks{t}'), f_(f'rv{t}')
            vals = [heads, kg, amt, amt / kg if kg > 0 else '', cost, amt - cost]
            for d_, want in enumerate(vals):
                ck.eq(f'销售汇总 {SALE_TYPES[t - 1]} {blk} {d_}', B.v(RB.XSH, base + 1 + d_, rr), want)
    custs = [d for d in V.wlg if d['ok'] and (d['sy'] != 0 or d['sm'] != 0)]
    for i, d in enumerate(custs):
        rr = R['xsh_cust'] + i
        p = V.wlg.index(d) + 1
        hy = sum(N(x.heads) for x in M.xs if x.has and x.ok and x.cp == p and V.y0 <= x.mi <= V.e)
        ky = sum(N(x.kg) for x in M.xs if x.has and x.ok and x.cp == p and V.y0 <= x.mi <= V.e)
        for jj, want in enumerate([d['x'].name, d['sm'], d['sy'], hy, ky, d['he']]):
            ck.eq(f'销售汇总 客户 {d["x"].name} {jj}', B.v(RB.XSH, 1 + jj, rr), want)
    for t in range(1, 7):
        rr = R['xsh_month'] + t - 1
        ck.eq(f'销售汇总 每月 {SALE_TYPES[t - 1]} 本年', B.v(RB.XSH, 'B', rr), V.year_(f'rv{t}'))
        for i in range(1, 13):
            ck.eq(f'销售汇总 每月 {SALE_TYPES[t - 1]} {i}月', B.v(RB.XSH, 2 + i, rr), V.at_m(f'rv{t}', i))
    # 往来余额
    plist = [d for d in V.wlg if d['act']]
    for i, d in enumerate(plist):
        rr = R['wly_list'] + i
        he, t = d['he'], d['type']
        side = (('应收' if t == 1 else '预付' if t == 2 else '其他应收') if he > 0.005 else
                ('预收' if t == 1 else '应付' if t == 2 else '其他应付') if he < -0.005 else '')
        vals = [d['x'].name, DW_TYPES[t - 1] if t else '', d['hs'], d['sy'], d['py'] + d['fy'], d['ry'], d['qy'], he, side, d['os'], d['oe']]
        for jj, want in enumerate(vals):
            ck.eq(f'往来余额 {d["x"].name} {jj}', B.v(RB.WLY, 1 + jj, rr), want)
    ck.eq('往来余额 下一行空', B.v(RB.WLY, 1, R['wly_list'] + len(plist)), '')
    # 资金汇总
    for a, d in enumerate(V.zhd, 1):
        rr = 4 + a
        if not d['ok']:
            continue
        vals = [d['name'], ACC_TYPES[d['type'] - 1] if d['type'] else '', d['bs'], d['bb'], d['im'], d['om'], d['be'], d['iy'], d['oy']]
        for jj, want in enumerate(vals):
            ck.eq(f'资金汇总 {d["name"]} {jj}', B.v(RB.ZJH, 1 + jj, rr), want)
    for i in range(1, N_CAT + 1):
        rr = R['zjh_cat'] + i - 1
        if i > len(M.cats):
            ck.eq(f'资金汇总 类别 {i} 空', B.v(RB.ZJH, 'A', rr), '')
            continue
        name = M.cats[i - 1][0]
        z = lambda sign, lo, hi: sum(x.net for x in M.zj if x.cat_i == i and (x.net > 0 if sign > 0 else x.net < 0) and lo <= x.mi <= hi
                                     and x.mi > 0)
        vals = [name, M.cats[i - 1][1], z(1, V.now, V.now), -z(-1, V.now, V.now), z(1, V.y0, V.e), -z(-1, V.y0, V.e)]
        for jj, want in enumerate(vals):
            ck.eq(f'资金汇总 类别 {name} {jj}', B.v(RB.ZJH, 1 + jj, rr), want)
    # 制造费用分摊 ②
    rr = R['ft_list']
    sumA, sumB = V.now_('sumA'), V.now_('sumB')
    At, Bt = V.now_('Atot'), V.now_('Btot')

    def ftrow(rr, name, bB, bA):
        shB = bB / sumB if sumB > 0 else 0
        shA = bA / sumA if sumA > 0 else 0
        for jj, want in enumerate([name, bB, shB, shB * Bt, bA, shA, shA * At, shB * Bt + shA * At]):
            ck.eq(f'制造费用分摊② {name} {jj}', B.v(RB.FTB, 1 + jj, rr), want)
    ftrow(rr, '种猪群', V.now_('sbB'), 0)
    i = 0
    for k, b in V.bat.items():
        r = b['rows'].get(V.now) if V.now >= 1 else None
        if not r:
            continue
        am = (r['H0'] != 0 or r['bh'] + r['wh'] + r['gh'] != 0 or abs(r['T']) > 0.005 or
              r['dead'] + r['loss'] + r['sold'] + r['sl'] + r['self'] + r['gilt'] != 0)
        if am:
            i += 1
            ftrow(rr + i, M.pc[k - 1].no, r['bB'], r['bA'])
    # 首页
    biz = [('rev',), ('cogs',), ('gp',), None, ('np',)]
    for i, k in enumerate(biz):
        rr = R[f'home_biz_{i}']
        if k:
            ck.eq(f'首页 经营 {i} 本月', B.v(RB.HOME, 'B', rr), V.now_(k[0]))
            ck.eq(f'首页 经营 {i} 本年', B.v(RB.HOME, 'C', rr), V.year_(k[0]))
        else:
            ck.eq('首页 期间费用 本月', B.v(RB.HOME, 'B', rr), sum(V.now_(x) for x in ('e1', 'e2', 'e3', 'e4')))
            ck.eq('首页 期间费用 本年', B.v(RB.HOME, 'C', rr), sum(V.year_(x) for x in ('e1', 'e2', 'e3', 'e4')))
    ye = lambda kk: ydd[V.e][kk] if V.e >= 1 else 0
    stock = [ye('sh1'), ye('bH1'), sum(1 for k in V.bat if V.batch_at(k, V.e, 'H1') > 0), V.now_('W'), V.now_('bsold') + V.now_('bsl'),
             V.now_('boutkg'), V.now_('bdead') + V.now_('bloss')]
    for i, want in enumerate(stock):
        ck.eq(f'首页 存栏 {i}', B.v(RB.HOME, 'F', R[f'home_stock_{i}']), want)
    cost = [V.now_('unit') if V.now_('W') > 0 else '', (ye('bC1') / ye('bH1') if ye('bH1') > 0 else '') if V.e >= 1 else '',
            V.now_('Btot'), V.now_('Atot'), V.now_('uaA') + V.now_('uaB')]
    for i, want in enumerate(cost):
        ck.eq(f'首页 成本 {i}', B.v(RB.HOME, 'B', R[f'home_cost_{i}']), want)
    zc = V.bsv['B']
    for i, want in enumerate([zc['cash'], zc['ar'], zc['ap'], zc['loan'], zc['chk'], V.bsv['C']['chk']]):
        ck.eq(f'首页 资金 {i}', B.v(RB.HOME, 'F', R[f'home_money_{i}']), want)
    sheets_red = [M.cg, M.xs]
    reds = []
    from tmodel110 import red as is_red
    reds.append(sum(1 for x in M.cg if is_red(x.tip)))
    reds.append(sum(1 for x in M.xs if is_red(x.tip)))
    reds.append(sum(1 for x in M.bd if is_red(x.tip)))
    reds.append(sum(1 for x in M.ly if is_red(x.tip)))
    reds.append(sum(1 for x in M.pdr if is_red(x.tip)))
    reds.append(sum(1 for x in M.gz if is_red(x.tip)))
    reds.append(sum(1 for x in M.zj if is_red(x.tip)))
    reds.append(sum(1 for x in M.fy if is_red(x.tip)))
    reds.append(sum(1 for x in M.pc if is_red(x.tip)))
    reds.append(sum(1 for x in M.zz if is_red(x.tip)))
    reds += [0, 0]
    reds.append(sum(1 for x in M.ml if is_red(x.tip)))
    reds.append(sum(1 for x in M.dw if is_red(x.tip)))
    reds += [0, 0]
    reds.append(sum(1 for t in M.acc_tips if is_red(t)))
    reds.append(sum(1 for x in M.zj if x.ok and x.eff == 0))
    reds.append(sum(1 for j, d in V.mat.items() if d['ok'] and V.mat_at(j, V.e, 'q1') < -0.000001))
    reds.append(sum(1 for j, d in V.mat.items() if d['ok'] and sum(r['nc'] for m, r in d['rows'].items() if m <= V.e) > 0))
    reds.append(sum(1 for k in V.bat if V.batch_at(k, V.e, 'H1') < 0))
    reds.append(V.year_('uaA') + V.year_('uaB'))
    reds.append(V.year_('bclr'))
    reds.append(zc['chk'])
    for i, want in enumerate(reds):
        ck.eq(f'首页 检查 {i}', B.v(RB.HOME, 'B', R[f'home_chk_{i}']), want)
