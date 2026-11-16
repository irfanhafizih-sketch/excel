"""Independent Python model of the 商砼 report book for testst.py: material monthly weighted averages and theoretical use, the
per-delivery allocations, the monthly pools, 利润表, 资产负债表, project margins and AR ageing, statements, vehicles, wages, assets,
accounts — for the month picked on the 首页."""
import datetime as dt
from layoutst import *
from tmodelst import tx, N, isnum, r2, mon, excel_date, Row, D
import tdatast as T

CS = range(1, 6)
NS = range(1, N_NAT + 1)


def book_stock(m):
    """账面 stock (before the count) of every material at every month end, for a model without 盘点 rows: {(j, month): qty}"""
    V = View(m, {}, need_pd=False)
    return {(j, mm): V.mat[j][mm]['q0'] + V.mat[j][mm]['qp'] - V.mat[j][mm]['qt'] for j in V.mat for mm in V.mat[j]}


class View:
    def __init__(self, M, view, need_pd=True):
        self.M = M
        self.view = view
        o = T.OPEN
        self.last_m = M.last_m
        self._sel(view)
        self._grades()
        self._materials()
        self._unit_cost()
        self._months()
        self._rows()
        if need_pd:
            self._projects()

    # ------------------------------------------------------------------ selection
    def _sel(self, view):
        last = self.M.last_date
        self.year = view.get('year') or last.year
        if view.get('month'):
            self.month = view['month']
        else:
            self.month = last.month if self.year == last.year else 12
        o = T.OPEN
        self.mseq = (self.year - o.year) * 12 + self.month - o.month + 1
        self.y0 = self.mseq - self.month + 1
        self.now = self.mseq if 1 <= self.mseq <= N_MON else -1
        self.end = max(0, min(N_MON, self.mseq))
        self.mstart = max(0, min(N_MON, self.mseq - 1))
        self.ystart = max(0, min(N_MON, self.y0 - 1))
        self.yfrom = max(1, self.y0)
        self.m_first = D(self.year, self.month, 1)
        self.m_last = D(self.year + (self.month == 12), self.month % 12 + 1, 1) - dt.timedelta(days=1)

    def in_year(self, mi):
        return self.yfrom <= mi <= self.end

    # ------------------------------------------------------------------ 配比
    def _grades(self):
        M = self.M
        self.V = {}
        for g, x in enumerate(M.pb, 1):
            for m in range(1, N_MON + 1):
                v = 0
                if x.ok and m <= self.last_m:
                    v = sum(N(f.vol) for f in M.fh if f.ok and f.p == g and f.mi == m)
                self.V[(g, m)] = v
        self.K = {(g, s): (N(x.kg[s]) if x.ok else 0) for g, x in enumerate(M.pb, 1) for s in range(N_MIX)}
        self.kgu = [M.ml[j - 1].kg if j > 0 else 0 for j in M.slot_j]
        self.S = {}
        for s in range(N_MIX):
            j = M.slot_j[s]
            for m in range(1, N_MON + 1):
                if j == 0 or self.kgu[s] <= 0:
                    self.S[(s, m)] = 0
                else:
                    self.S[(s, m)] = sum(self.V[(g, m)] * self.K[(g, s)] for g in range(1, len(M.pb) + 1)) / self.kgu[s]

    # ------------------------------------------------------------------ 物料
    def _materials(self):
        M = self.M
        self.mat = {}
        for j, x in enumerate(M.ml, 1):
            ok = x.ok
            oq, oa = (N(x.q0), N(x.a0)) if ok else (0, 0)
            prev_u = oa / oq if oq > 0.000001 else 0
            q1 = a1 = None
            rows = {}
            for m in range(1, N_MON + 1):
                g = 1 if (ok and m <= self.last_m) else 0
                q0 = oq if m == 1 else q1
                a0 = oa if m == 1 else a1
                pk = j * 100 + m
                qp = sum(N(c.qx) for c in M.cg if c.ok and c.pk == pk) if g else 0
                ap = sum(N(c.amt_v) for c in M.cg if c.ok and c.pk == pk) if g else 0
                qt = sum(self.S[(s, m)] for s in range(N_MIX) if M.slot_j[s] == j) if g else 0
                hc = sum(1 for p in M.pdr if p.ok and p.pk == pk) if g else 0
                cnt = sum(N(p.count) for p in M.pdr if p.ok and p.pk == pk) if g else 0
                if q0 + qp > 0.000001:
                    u = (a0 + ap) / (q0 + qp)
                elif qp > 0.000001:
                    u = ap / qp
                else:
                    u = prev_u
                ct = qt * u
                ql = q0 + qp - qt - cnt if hc > 0 else 0
                cl = ql * u
                q1 = q0 + qp - qt - ql
                a1 = a0 + ap - ct - cl
                nc = 1 if (g and u == 0 and (qt != 0 or ql != 0)) else 0
                rows[m] = dict(g=g, q0=q0, a0=a0, qp=qp, ap=ap, qt=qt, hc=hc, cnt=cnt, u=u, ct=ct, ql=ql, cl=cl, q1=q1, a1=a1, nc=nc)
                prev_u = u
            self.mat[j] = rows
            self.mat_ok = getattr(self, 'mat_ok', {})
            self.mat_ok[j] = ok

    def mat_at(self, j, X, q):
        """月末 quantity / amount of material j after month X (X = 0 → opening)"""
        x = self.M.ml[j - 1]
        if not x.ok:
            return 0
        if X == 0:
            return N(x.q0) if q == 'q' else N(x.a0)
        return self.mat[j][X]['q1' if q == 'q' else 'a1']

    def _unit_cost(self):
        M = self.M
        self.U = {}
        for g, x in enumerate(M.pb, 1):
            for m in range(1, N_MON + 1):
                if not x.ok:
                    self.U[(g, m)] = 0
                    continue
                u = 0
                for s in range(N_MIX):
                    j = M.slot_j[s]
                    if j > 0:
                        u += self.K[(g, s)] / self.kgu[s] * self.mat[j][m]['u']
                self.U[(g, m)] = u

    # ------------------------------------------------------------------ 月度
    def cost(self, c, n, m):
        M = self.M
        if m > self.last_m:
            return 0
        k = (c * 10 + n) * 100 + m
        v = sum(z.amt for z in M.zj if z.onk == k)
        v += sum(M.fy_in(f, m) for f in M.fy if f.ok and f.ot == c and f.nat == n)
        if n == 1:
            v += sum(g.cost for g in M.gz if g.onk == k)
        if n == 4:
            v += sum(M.dep_in(a, m) for a in M.fa if a.ok and a.use_i == c)
            v += sum(M.dep_in(a, m) for a in M.txs if a.ok and a.use_i == c)
        return v

    def period(self, gc, m):
        M = self.M
        if m > self.last_m:
            return 0
        return sum(z.amt for z in M.zj if z.gk == gc * 100 + m) + sum(M.fy_in(f, m) for f in M.fy if f.ok and f.ot == gc)

    def _months(self):
        M = self.M
        self.yd = {}
        cnp = 0
        cfa = 0
        for m in range(1, N_MON + 1):
            act = m <= self.last_m
            fh = [f for f in M.fh if f.ok and f.mi == m] if act else []
            d = {}
            d['RV1'] = sum(f.rv1 for f in fh)
            d['RV2'] = sum(f.rv2 for f in fh)
            d['RV3'] = sum(f.rv3 for f in fh)
            d['RV4'] = sum(f.rv4 for f in fh)
            d['RV5'] = -sum(t.rv for t in M.tz if t.mi == m) if act else 0
            d['V'] = sum(N(f.vol) for f in fh)
            d['SV'] = sum(N(f.svol_v) for f in fh)
            d['TR'] = sum(N(f.trips) for f in fh)
            d['FK'] = sum(f.fk for f in fh)
            d['B'] = d['FK'] if M.tr_code == 1 else d['V']
            d['PV'] = sum(f.pv for f in fh)
            d['MC'] = sum(N(f.vol) * self.U[(f.p, m)] for f in fh)
            d['MT'] = sum(self.mat[j][m]['ct'] for j in self.mat) if act else 0
            d['ML'] = sum(self.mat[j][m]['cl'] for j in self.mat) if act else 0
            for c in CS:
                for n in NS:
                    d[f'K{c}{n}'] = self.cost(c, n, m) if act else 0
                d[f'CC{c}'] = sum(d[f'K{c}{n}'] for n in NS)
            for c in (1, 2, 3):
                dz = sum(z.amt for z in M.zj if z.dx > 0 and z.gk == c * 100 + m)
                dz += sum(f.ae for f in M.fy if f.dx > 0 and f.s == m and f.ot == c)
                d[f'D{c}'] = dz if act else 0
                d[f'P{c}'] = d[f'CC{c}'] - d[f'D{c}']
            d['AL1'] = d['P1'] if d['V'] != 0 else 0
            d['AL2'] = d['P2'] if d['B'] != 0 else 0
            d['AL3'] = d['P3'] if d['PV'] != 0 else 0
            d['LA'] = d['ML'] if d['MC'] != 0 else 0
            d['UA'] = d['P1'] - d['AL1'] + d['P2'] - d['AL2'] + d['P3'] - d['AL3'] + d['ML'] - d['LA']
            for gc in (7, 8, 9, 10, 11, 12, 13, 14):
                d[f'g{gc}'] = self.period(gc, m) if act else 0
            d['DISP'] = sum(N(a.damt) - N(a.cost) + a.cumd for a in M.fa if a.ok and a.di == m) if act else 0
            d['BAD'] = sum(t.ar for t in M.tz if t.typ == 6 and t.mi == m) if act else 0
            d['IMP'] = -sum(t.off for t in M.tz if t.typ == 7 and t.mi == m) if act else 0
            d['FA'] = sum(M.fy_in(f, m) for f in M.fy if f.ok) if act else 0
            cfa += d['FA']
            d['cFA'] = cfa
            pl = {'r1': d['RV1'], 'r2': d['RV2'], 'r3': d['RV3'], 'r4': d['RV4'], 'r5': d['RV5'], 'r6': -d['g14'], 'c1': d['MT'], 'c2': d['ML'],
                  'c3': d['CC1'], 'c4': d['CC2'], 'c5': d['CC3'], 'c6': d['g9'], 'e1': d['CC5'], 'e2': d['CC4'], 'e3': d['g7'], 'e4': d['g8'],
                  'o1': -d['g12'], 'o2': -d['g13'], 'o3': d['DISP'], 'o4': d['BAD'], 'o5': d['g10'] + d['IMP'], 'it': d['g11']}
            from rbasest import PL_LINES, SUBTOTALS, POS_SUB, PL_SIGN
            for k, _ in PL_LINES:
                if k in pl:
                    d[k] = pl[k]
                elif k in POS_SUB:
                    d[k] = sum(pl[x] for x in SUBTOTALS[k])
                else:
                    d[k] = sum(PL_SIGN[x] * pl[x] for x in SUBTOTALS[k])
            cnp += d['np']
            d['cnp'] = cnp
            self.yd[m] = d

    def now_of(self, k):
        return self.yd[self.now][k] if self.now >= 1 else 0

    def year_of(self, k):
        return sum(self.yd[m][k] for m in range(self.yfrom, self.end + 1))

    def mon_of(self, k, i):
        mi = self.y0 + i - 1
        return self.yd[mi][k] if 1 <= mi <= N_MON else 0

    # ------------------------------------------------------------------ 发货底稿
    def _rows(self):
        M = self.M
        for f in M.fh:
            m = f.mi
            f.basis = (N(f.vol) * N(f.km_v) if M.tr_code == 1 else N(f.vol)) if f.ok else 0
            if not f.ok:
                f.mc = f.ls = f.pr = f.tr = f.pu = 0
                continue
            d = self.yd[m]
            f.mc = N(f.vol) * self.U[(f.p, m)]
            f.ls = d['ML'] * f.mc / d['MC'] if d['MC'] != 0 else 0
            f.pr = d['P1'] * N(f.vol) / d['V'] if d['V'] != 0 else 0
            f.tr = d['P2'] * f.basis / d['B'] if d['B'] != 0 else 0
            f.pu = d['P3'] * f.pv / d['PV'] if d['PV'] != 0 else 0

    # ------------------------------------------------------------------ 项目
    def _projects(self):
        M = self.M
        self.xmd = {}
        e = self.end
        md = excel_date(self.m_last)
        for x in M.xm:
            i = x.i
            r = Row(name=x.name if x.ok else '', ok=x.ok)
            if not x.ok:
                r.act = 0
                self.xmd[i] = r
                continue
            for t, sel in (('m', lambda mi: mi == self.now), ('y', lambda mi: self.in_year(mi))):
                fh = [f for f in M.fh if f.ok and f.x == i and sel(f.mi)]
                r['v' + t] = sum(N(f.vol) for f in fh)
                r['sv' + t] = sum(N(f.svol_v) for f in fh)
                r['a' + t] = sum(N(f.amt_v) for f in fh)
                r['rv' + t] = sum(tz.rv for tz in M.tz if tz.x == i and tz.mi and sel(tz.mi))
                r['rev' + t] = r['a' + t] - r['rv' + t]
                for k in ('mc', 'ls', 'pr', 'tr', 'pu'):
                    r[k + t] = sum(f[k] for f in fh)
                dz = lambda lo, hi: (sum(z.amt for z in M.zj if z.x == i and z.dx > 0 and lo <= z.ot <= hi and z.mi and sel(z.mi)) +
                                     sum(f.ae for f in M.fy if f.x == i and f.dx > 0 and lo <= f.ot <= hi and sel(f.s)))
                r['d1' + t] = dz(1, 3)
                r['d2' + t] = dz(4, 5)
                r['gp' + t] = r['rev' + t] - r['mc' + t] - r['ls' + t] - r['pr' + t] - r['tr' + t] - r['pu' + t] - r['d1' + t]
                r['np' + t] = r['gp' + t] - r['d2' + t]
                r['ad' + t] = sum(tz.ar for tz in M.tz if tz.x == i and tz.mi and sel(tz.mi))
                r['got' + t] = sum(z.net for z in M.zj if z.x == i and z.eff == CT['收客户款'] and z.mi and sel(z.mi))
            ar_at = lambda n: (N(x.ar0) + sum(N(f.amt_v) for f in M.fh if f.ok and f.x == i and 0 < f.mi <= n) -
                               sum(tz.ar for tz in M.tz if tz.x == i and 0 < tz.mi <= n) -
                               sum(z.net for z in M.zj if z.x == i and z.eff == CT['收客户款'] and 0 < z.mi <= n))
            r.ars = ar_at(self.ystart)
            r.are = ar_at(e)
            r.billc = sum(N(f.amt_v) for f in M.fh if f.ok and f.x == i and 0 < f.mi <= e)
            r.adjc = sum(tz.ar for tz in M.tz if tz.x == i and 0 < tz.mi <= e)
            r.gotc = sum(z.net for z in M.zj if z.x == i and z.eff == CT['收客户款'] and 0 < z.mi <= e)
            for dd in (30, 90, 180, 365):
                s = sum(N(f.amt_v) for f in M.fh if f.ok and f.x == i and md - dd < f.du <= md)
                if excel_date(T.OPEN) - 1 > md - dd:
                    s += N(x.ar0)
                r[f's{dd}'] = s
            pos = max(0, r.are)
            mn = lambda dd: min(pos, r[f's{dd}'])
            r.b1, r.b2, r.b3, r.b4, r.b5 = mn(30), mn(90) - mn(30), mn(180) - mn(90), mn(365) - mn(180), pos - mn(365)
            base_due = N(x.ar0) + sum(N(f.amt_v) for f in M.fh if f.ok and f.x == i and f.du <= md - x.days_u)
            r.due = r2(x.ratio_u * base_due) - r.adjc - r.gotc
            r.od = min(pos, max(0, r.due))
            r.limit = N(x.limit)
            r.olim = r.are - r.limit if (r.limit > 0 and r.are > r.limit) else 0
            base = (N(x.pre) if N(x.pre) > 0 else N(x.ar0)) + r.billc - r.adjc
            r.rate = ((N(x.pre) - N(x.ar0) if N(x.pre) > 0 else 0) + r.gotc) / base if base else ''
            r.cust = M.dw[x.cust_i - 1].name
            r.cust_i = x.cust_i
            r.state_i = x.state_i
            r.act = 1 if (r.vy != 0 or r.ay != 0 or r.rvy != 0 or r.d1y != 0 or r.d2y != 0 or abs(r.are) > 0.005 or abs(r.ars) > 0.005 or
                          r.goty != 0 or r.ady != 0) else 0
            self.xmd[i] = r

    # ------------------------------------------------------------------ 往来
    def unit(self, j):
        M = self.M
        x = M.dw[j - 1]
        r = Row(name=x.name if x.ok else '', type_i=x.type_i if x.ok else 0, ok=x.ok)
        if not x.ok:
            r.he = r.hs = r.h0 = r.oe = r.os = r.oo = r.actc = r.acts = 0
            return r
        r.h0 = -N(x.ap0) + sum(N(p.ar0) for p in M.xm if p.cust_i == j and p.ok)
        r.he, r.hs = M.h_of(j, self.end), M.h_of(j, self.ystart)
        r.oo = N(x.o0)
        r.oe, r.os = M.o_of(j, self.end), M.o_of(j, self.ystart)
        for t, sel in (('m', lambda mi: mi == self.now), ('y', lambda mi: self.in_year(mi))):
            r['bill' + t] = sum(N(f.amt_v) for f in M.fh if f.ok and f.c == j and sel(f.mi))
            r['adj' + t] = sum(tz.ar for tz in M.tz if tz.c == j and tz.mi and sel(tz.mi))
            r['got' + t] = sum(z.net for z in M.zj if z.hu == j and z.eff == CT['收客户款'] and z.mi and sel(z.mi))
            r['buy' + t] = (sum(N(c.amt_v) for c in M.cg if c.ok and c.sp == j and sel(c.mi)) +
                            sum(f.ae for f in M.fy if f.ok and f.p_i == j and sel(f.mi)))
            r['pay' + t] = -sum(z.net for z in M.zj if z.hu == j and z.eff == CT['付供应商款'] and z.mi and sel(z.mi))
            r['off' + t] = sum(tz.ap for tz in M.tz if tz.p_i == j and tz.mi and sel(tz.mi))
        big = lambda *ks: any(abs(r[k]) > 0.005 for k in ks)
        r.actc = 1 if (r.type_i == 1 and big('hs', 'he', 'billy', 'adjy', 'goty')) else 0
        r.acts = 1 if (r.type_i != 1 and big('hs', 'he', 'buyy', 'payy', 'offy')) else 0
        return r

    # ------------------------------------------------------------------ 资产
    def assets(self):
        M = self.M
        out = []
        for src, rows in ((1, M.fa), (2, M.txs)):
            for a in rows:
                r = Row(src=src, ok=a.ok, no=a.no if a.ok else '', name=a.name if a.ok else '', use_i=a.use_i if a.ok else 0,
                        veh=(a.veh or '') if (src == 1 and a.ok) else '', cost=N(a.cost) if a.ok else 0,
                        isnew=a.isnew)
                acq, di = (a.acq, a.di) if a.ok else (0, FAR)
                r.damt = N(a.damt) if (src == 1 and a.ok and a.di < FAR) else 0
                r.acq, r.di = acq, di
                for k, n in (('0', 0), ('s', self.ystart), ('b', self.mstart), ('e', self.end)):
                    r['acc' + k] = M.acc_at(a, n) if a.ok else 0
                for k, n in (('0', 0), ('s', self.ystart), ('e', self.end)):
                    r['in' + k] = 1 if (a.ok and acq <= n and di > n) else 0
                r.depm = r.acce - r.accb if self.now >= 1 else 0
                r.depy = r.acce - r.accs
                r.dsp = 1 if (a.ok and self.yfrom <= di <= self.end) else 0
                r.act = 1 if (a.ok and (r.ine or r.ins or r.dsp)) else 0
                out.append(r)
        return out

    # ------------------------------------------------------------------ 资产负债表
    def bs(self, which):
        """资产负债表 lines for one column: which = 'e' 月末, 's' 年初, '0' 开账"""
        M = self.M
        n = {'e': self.end, 's': self.ystart, '0': 0}[which]
        u = lambda mi: mi > 0 and mi <= n
        units = [self.unit(j) for j in range(1, len(M.dw) + 1)]
        hk, ok_ = {'e': ('he', 'oe'), 's': ('hs', 'os'), '0': ('h0', 'oo')}[which]
        pos = lambda vals: sum(v for v in vals if v > 0)
        neg = lambda vals: sum(-v for v in vals if v < 0)
        acct = [M.acc_open[a - 1] if n == 0 else M.acc_balance(a, n) for a in range(1, len(M.acc_rows) + 1)]
        at = M.acc_type
        qc = lambda k: M.qc.get(k, 0)
        zjs = lambda eff: sum(z.net for z in M.zj if z.eff == eff and u(z.mi))
        pend = -sum(z.net for z in M.zj if z.eff == 0 and z.ok and u(z.mi))
        ppd = sum(f.ae for f in M.fy if f.ok and u(f.mi)) - (self.yd[min(n, self.last_m)]['cFA'] if n >= 1 else 0)
        fy_np = sum(f.ae for f in M.fy if f.ok and f.p_i == 0 and u(f.mi))
        ass = self.assets()
        eq = (qc(4) + sum(a.cost for a in ass if a.isnew and a.acq <= n) - sum(a.damt for a in ass if a.di <= n) + zjs(CT['购置资产']))
        inb = {'e': 'ine', 's': 'ins', '0': 'in0'}[which]
        accd = {'e': 'acce', 's': 'accs', '0': 'acc0'}[which]
        v = {}
        v['cash'] = sum(b for b, t in zip(acct, at) if t not in (5, 6)) + sum(b for b, t in zip(acct, at) if t == 6 and b > 0)
        v['bill'] = sum(b for b, t in zip(acct, at) if t == 5)
        v['ar'] = pos([x[hk] for x in units if x.type_i == 1])
        v['pre'] = pos([x[hk] for x in units if x.type_i == 2])
        v['chk_a'] = max(0, pend)
        if which == '0':
            v['inv'] = sum(self.mat_at(j, 0, 'a') for j in self.mat)
        else:
            v['inv'] = sum(self.mat_at(j, n, 'a') for j in self.mat)
        v['off'] = qc(7) + sum(t.off for t in M.tz if u(t.mi)) - zjs(CT['抵债资产变现'])
        v['ppd'] = max(0, ppd)
        v['fa_c'] = sum(a.cost for a in ass if a.src == 1 and a[inb])
        v['fa_a'] = sum(a[accd] for a in ass if a.src == 1 and a[inb])
        v['ltp'] = sum(a.cost - a[accd] for a in ass if a.src == 2 and a[inb])
        v['ap'] = neg([x[hk] for x in units if x.type_i == 2])
        v['adv'] = neg([x[hk] for x in units if x.type_i == 1])
        v['wage'] = qc(1) + sum(N(g.net) for g in M.gz if g.ok and u(g.mi)) + zjs(CT['发工资'])
        v['wh'] = qc(2) + sum(g.wh for g in M.gz if g.ok and u(g.mi)) + zjs(CT['缴社保个税'])
        v['eqp'] = max(0, eq)
        v['loan'] = qc(3) + zjs(CT['借款'])
        v['acc'] = max(0, -ppd)
        v['chk_l'] = max(0, -pend)
        v['cap'] = qc(8) + zjs(CT['股东投入'])
        v['oar'] = pos([x[hk] for x in units if x.type_i >= 3]) + pos([x[ok_] for x in units]) + qc(5) + max(0, -eq)
        v['oap'] = (neg([x[hk] for x in units if x.type_i >= 3]) + neg([x[ok_] for x in units]) + qc(6) + fy_np +
                    neg([b for b, t in zip(acct, at) if t == 6]))
        v['fa_n'] = v['fa_c'] - v['fa_a']
        from reportst import BS_ASSET, BS_LIAB
        v['ta'] = sum(v[k] for k in BS_ASSET)
        v['tl'] = sum(v[k] for k in BS_LIAB)
        return v, n

    def balance_sheet(self):
        b0, _ = self.bs('0')
        open_re = b0['ta'] - b0['tl'] - b0['cap']
        out = {}
        M = self.M
        for which in ('e', 's', '0'):
            v, n = self.bs(which)
            v['re'] = open_re + (self.yd[n]['cnp'] if n >= 1 else 0) + sum(z.net for z in M.zj if z.eff == CT['分红取款'] and 0 < z.mi <= n)
            v['te'] = v['cap'] + v['re']
            v['tle'] = v['tl'] + v['te']
            v['chk'] = r2(v['ta'] - v['tle'])
            out[which] = v
        out['open_re'] = open_re
        return out
