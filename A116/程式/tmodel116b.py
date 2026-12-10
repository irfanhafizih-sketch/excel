"""Independent model of the A116 report book for one view (首页 year / month and the selections on the report sheets), worked out from
the entry model (tmodel116.Entry) and the rules — not from the formulas."""
import datetime as dt
from layout116 import *
from tmodel116 import ser, from_ser, rnd, N, isnum, tx, Row

PL_KEYS = ['r1', 'r2', 'r3', 'r4', 'r5', 'r6', 'rev', 'c1', 'c2', 'c3', 'c4', 'c5', 'cogs', 'gp', 'e1', 'e2', 'e3', 'e4', 'e5', 'op',
           'o1', 'o2', 'o3', 'pbt', 'it', 'np']
FLOW_TYPES = [t for t in CAT_TYPES if t != '内部转账']


def div(a, b):
    return '' if abs(b) < 0.000001 else a / b


def last_day(y, m):
    return (dt.date(y + (m // 12), m % 12 + 1, 1) - dt.timedelta(days=1))


class Report:
    def __init__(self, E, y, m, cardrec, alloc, sel=None, today=None):
        self.E = E
        self.sel = sel or {}
        self.today = ser(today or dt.date.today())
        self.cardrec_c = 2 if cardrec == '售卡时' else 1
        self.alloc_c = {'不分摊': 1, '按收入': 2, '按比例': 3}[alloc]
        self.ratio = E.ratio
        self.last = max(E.open, E.last)
        ld = from_ser(self.last)
        self.y = int(y) if y else ld.year
        self.m = min(12, max(1, int(m))) if m else (ld.month if self.y == ld.year else 12)
        od = E.open_d
        self.y0 = ser(dt.date(self.y, 1, 1))
        self.m0 = ser(dt.date(self.y, self.m, 1))
        self.m1 = ser(last_day(self.y, self.m))
        self.mo = (self.y - od.year) * 12 + self.m - od.month + 1
        self.ymo = self.mo - self.m + 1
        self.now = self.mo if 1 <= self.mo <= N_MON else -1
        self.end = max(0, min(N_MON, self.mo))
        self.beg = max(0, min(N_MON, self.ymo - 1))
        self.ystart = max(1, self.ymo)
        self.monthly()
        self.ledgers()
        self.lists()

    # ------------------------------------------------------------ 月度底稿
    def monthly(self):
        E = self.E
        Y = {}
        for k in ['k_1', 'k_2', 'sh_1', 'sh_2', 'al_1', 'al_2', 'al_3', 'npa_1', 'npa_2', 'npa_3', 'cl', 'kbal']:
            Y[k] = [0.0] * (N_MON + 1)
        for k in PL_KEYS:
            for s in (1, 2, 3):
                Y[f'{k}_{s}'] = [0.0] * (N_MON + 1)
            Y[f't_{k}'] = [0.0] * (N_MON + 1)
        self.stock0 = {s: sum(r.amtu for r in E.qcr if r.it == QI['库存商品'] and r.seg_i == s) for s in (1, 2)}
        self.card0 = sum(r.fu for r in E.sk if r.ok and r.mi < 1) - sum(r.preu for r in E.sk if r.ok and r.mi < 1)
        ku = {(r.seg_i, r.mi): r.amt for r in E.kur if r.ok}
        zp = {}
        for r in E.zjr:
            if r.pk:
                zp[r.pk] = zp.get(r.pk, 0) + r.pa
        tz = {}
        for r in E.tzr:
            if r.ak:
                tz[r.ak] = tz.get(r.ak, 0) + r.amtu
        for m in range(1, N_MON + 1):
            for s in (1, 2):
                prev = self.stock0[s] if m == 1 else Y[f'k_{s}'][m - 1]
                Y[f'k_{s}'][m] = ku.get((s, m), prev)
            for s in (1, 2, 3):
                biz = s in (1, 2)
                zpv = lambda g: zp.get((s * 100 + g) * 1000 + m, 0)
                tzv = lambda t: tz.get((t * 10 + s) * 1000 + m, 0)
                v = {}
                v['r1'] = sum(r.amtu for r in E.lp if r.rmo == m) if s == 1 else 0
                if s == 2:
                    if self.cardrec_c == 1:
                        v['r2'] = sum(r.amtu for r in E.dhr if r.mi == m)
                        v['r3'] = sum(r.fu for r in E.sk if r.mi == m) - sum(r.pu for r in E.sk if r.mi == m)
                        v['r4'] = tzv(TT['超市卡过期转收入'])
                    else:
                        v['r2'] = sum(r.pu for r in E.sk if r.mi == m)
                        v['r3'] = v['r4'] = 0
                else:
                    v['r2'] = v['r3'] = v['r4'] = 0
                v['r5'] = tzv(TT['销售折让']) if biz else 0
                v['r6'] = zpv(8)
                v['c1'] = sum(r.amtu for r in E.cg if r.gk == s * 1000 + m) if biz else 0
                v['c2'] = (Y[f'k_{s}'][m] - (self.stock0[s] if m == 1 else Y[f'k_{s}'][m - 1])) if biz else 0
                v['c3'] = sum(r.tpu for r in E.cg if r.gk == s * 1000 + m) if biz else 0
                v['c4'] = tzv(TT['采购返利']) if biz else 0
                v['c5'] = zpv(1)
                v['e1'] = sum(r.costu for r in E.gzr if r.wk == s * 1000 + m)
                for g in (2, 3, 4, 5):
                    v[f'e{g}'] = zpv(g)
                v['o1'] = zpv(9)
                v['o2'] = zpv(10) + (tzv(TT['应付核销']) if biz else 0)
                v['o3'] = zpv(6) + (tzv(TT['坏账核销']) if biz else 0)
                v['it'] = zpv(7)
                v['rev'] = v['r1'] + v['r2'] - v['r3'] + v['r4'] - v['r5'] + v['r6']
                v['cogs'] = v['c1'] - v['c2'] + v['c3'] - v['c4'] + v['c5']
                v['gp'] = v['rev'] - v['cogs']
                v['op'] = v['gp'] - v['e1'] - v['e2'] - v['e3'] - v['e4'] - v['e5']
                v['pbt'] = v['op'] + v['o1'] + v['o2'] - v['o3']
                v['np'] = v['pbt'] - v['it']
                for k in PL_KEYS:
                    Y[f'{k}_{s}'][m] = v[k]
            for k in PL_KEYS:
                Y[f't_{k}'][m] = sum(Y[f'{k}_{s}'][m] for s in (1, 2, 3))
            rv = lambda s: max(0, Y[f'rev_{s}'][m])
            tot = rv(1) + rv(2)
            if self.alloc_c == 1:
                sh1 = sh2 = 0
            elif self.alloc_c == 2:
                sh1, sh2 = (rv(1) / tot, rv(2) / tot) if tot > 0 else (0, 0)
            else:
                sh1, sh2 = self.ratio, 1 - self.ratio
            Y['sh_1'][m], Y['sh_2'][m] = sh1, sh2
            np3 = Y['np_3'][m]
            Y['al_1'][m], Y['al_2'][m] = np3 * sh1, np3 * sh2
            Y['al_3'][m] = -(Y['al_1'][m] + Y['al_2'][m])
            for s in (1, 2, 3):
                Y[f'npa_{s}'][m] = Y[f'np_{s}'][m] + Y[f'al_{s}'][m]
            sold = sum(r.fu for r in E.sk if r.mi == m)
            red = sum(r.amtu for r in E.dhr if r.mi == m)
            xp = tz.get((TT['超市卡过期转收入'] * 10 + 2) * 1000 + m, 0)
            Y['kbal'][m] = sold - red - xp
            Y['cl'][m] = Y['kbal'][m] if self.cardrec_c == 1 else 0
        self.Y = Y

    def at_now(self, k):
        return 0 if self.now < 1 else self.Y[k][self.now]

    def year_sum(self, k):
        return sum(self.Y[k][m] for m in range(self.ystart, self.end + 1))

    def cum_sum(self, k, t):
        return sum(self.Y[k][m] for m in range(1, t + 1))

    def at_m(self, k, i):
        mi = self.ymo + i - 1
        return self.Y[k][mi] if 1 <= mi <= N_MON else 0

    def pl_cell(self, k, s, fn):
        if k in ('al', 'npa'):
            if s == 4:
                return 0 if k == 'al' else fn('t_np')
            return fn(f'{k}_{s}')
        return fn(f't_{k}') if s == 4 else fn(f'{k}_{s}')

    # ------------------------------------------------------------ 往来、员工、账户底稿
    def ledgers(self):
        E = self.E
        hsrc = [(E.qcr, 'hk', 'hv'), (E.lp, 'hk', 'hv'), (E.sk, 'hk', 'hv'), (E.cg, 'hk', 'hv'), (E.zjr, 'hk', 'hv'), (E.tzr, 'hk', 'hv')]

        def hsum(j, s, t):
            lo = (j * 10 + s) * 1000
            return sum(getattr(r, v) for rows, k, v in hsrc for r in rows if lo <= (getattr(r, k) or 0) <= lo + t)
        esrc = [(E.qcr, 'ek', 'ev'), (E.cg, 'ek2', 'ev'), (E.zjr, 'ek', 'ev')]

        def esum(e, s, t):
            lo = (e * 10 + s) * 1000
            return sum(getattr(r, v) for rows, k, v in esrc for r in rows if lo <= (getattr(r, k) or 0) <= lo + t)

        def osum(code, t):
            lo = code * 1000
            return (sum(r.ov for r in E.zjr if lo <= r.ok2 <= lo + t) + sum(r.ov for r in E.qcr if r.ok2 == lo))
        self.hsum, self.esum = hsum, esum
        end, beg = self.end, self.beg
        ys, m1 = self.ystart, self.m1
        self.wl = []
        for u in E.dw:
            w = Row(j=u.j, name=tx(u.name), ok=u.ok, type=u.type_i, seg=u.seg_i, days=u.days_u)
            j = u.j
            g = (lambda f: f() if u.ok else 0)
            w.h1E, w.h2E = g(lambda: hsum(j, 1, end)), g(lambda: hsum(j, 2, end))
            w.h1B, w.h2B = g(lambda: hsum(j, 1, beg)), g(lambda: hsum(j, 2, beg))
            w.oE, w.oB = g(lambda: osum(j, end)), g(lambda: osum(j, beg))
            qloan = sum(r.amtu for r in E.qcr if r.it == QI['借款'] and r.p_i == j)
            w.lE = g(lambda: qloan + sum(r.lv for r in E.zjr if r.p == j and r.mi <= end))
            w.lB = g(lambda: qloan + sum(r.lv for r in E.zjr if r.p == j and r.mi <= beg))
            rngk = lambda rows, kk, vk, s, t: sum(getattr(r, vk) for r in rows
                                                   if (j * 10 + s) * 1000 <= (getattr(r, kk) or 0) <= (j * 10 + s) * 1000 + t)
            w.iv1 = g(lambda: rngk(E.lp, 'ik', 'iv', 1, end))
            w.iv2 = g(lambda: rngk(E.sk, 'ik', 'invu', 2, end))
            for s in (0, 1, 2):
                w[f'xi{s}'] = g(lambda s=s: rngk(E.xx, 'ik', 'total', s, end))
                w[f'ji{s}'] = g(lambda s=s: rngk(E.jx, 'ik', 'total', s, end))
            for s in (1, 2):
                w[f'ai{s}'] = g(lambda s=s: rngk(E.cg, 'ak', 'invu', s, end))
                w[f'xia{s}'] = g(lambda s=s: rngk(E.xx, 'ik', 'total', s, 999))
            cust = u.type_i in (DT['客户'], DT['客户兼供应商'])
            supp = u.type_i in (DT['供应商'], DT['客户兼供应商'])
            w.hpos = max(0, w.h1E + w.h2E) if u.ok and cust else 0

            def charges(d):
                lo = m1 - d
                return (sum(r.hv for r in E.lp if r.hk and r.cu == j and lo < r.dd <= m1 and r.rmo <= end)
                        + sum(r.hv for r in E.sk if r.hk and r.cu == j and lo < r.du <= m1 and r.mi <= end))
            hp = w.hpos
            w.s30, w.s60, w.s90 = (charges(d) if hp else 0 for d in (30, 60, 90))
            w.sdays = charges(u.days_u) if hp else 0
            w.a30 = min(hp, w.s30)
            w.a60 = min(hp, w.s60) - min(hp, w.s30)
            w.a90 = min(hp, w.s90) - min(hp, w.s60)
            w.a90p = hp - min(hp, w.s90)
            w.over = max(0, hp - w.sdays)
            w.ych = g(lambda: sum(r.hv for r in E.lp if r.hk and r.cu == j and ys <= r.rmo <= end)
                      + sum(r.hv for r in E.sk if r.hk and r.cu == j and ys <= r.mi <= end))
            w.yrc = g(lambda: -sum(r.hv for r in E.zjr if r.hk and r.p == j and r.eff == CT['收款'] and ys <= r.mi <= end))
            w.ypu = g(lambda: -sum(r.hv for r in E.cg if r.hk and r.su == j and ys <= r.mi <= end))
            w.ypy = g(lambda: sum(r.hv for r in E.zjr if r.hk and r.p == j and r.eff == CT['付款'] and ys <= r.mi <= end))
            w.kfE = g(lambda: sum(r.fu for r in E.sk if r.rk == j and r.mi <= end))
            w.krE = g(lambda: sum(r.preu for r in E.sk if r.rk == j) + sum(r.amtu for r in E.dhr if r.cu == j and r.mi <= end))
            w.kxE = g(lambda: sum(r.amtu for r in E.tzr if r.p_i == j and r.t_i == TT['超市卡过期转收入'] and r.mi <= end))
            w.kbE = w.kfE - w.krE - w.kxE
            anyh = abs(w.h1E) + abs(w.h2E) + abs(w.h1B) + abs(w.h2B) > 0.005
            w.fc = int(bool(u.ok and cust and (anyh or w.ych != 0 or w.yrc != 0)))
            w.fs = int(bool(u.ok and supp and (anyh or w.ypu != 0 or w.ypy != 0)))
            w.fo = int(bool(u.ok and ((u.type_i == DT['其他'] and anyh) or abs(w.oE) + abs(w.oB) > 0.005 or abs(w.lE) + abs(w.lB) > 0.005)))
            w.fi = int(bool(u.ok and sum(abs(w[k]) for k in ('iv1', 'iv2', 'xi0', 'xi1', 'xi2', 'ai1', 'ai2', 'ji0', 'ji1', 'ji2')) > 0.005))
            w.fk = int(bool(u.ok and w.kfE > 0.005))
            self.wl.append(w)
        # 员工底稿
        self.bx_day = self.sel.get('bx_day') or self.today
        self.ky_day = self.sel.get('ky_day') or self.today
        self.yg = []
        for e in E.yg:
            y = Row(j=e.j, name=tx(e.name), ok=e.ok, seg=e.seg_i)
            g = (lambda f: f() if e.ok else 0)
            for s in (1, 2):
                y[f'E{s}E'] = g(lambda s=s: esum(e.j, s, end))
                y[f'E{s}B'] = g(lambda s=s: esum(e.j, s, beg))
            y.oE, y.oB = g(lambda: osum(500 + e.j, end)), g(lambda: osum(500 + e.j, beg))
            lines = [r for r in E.cg if r.ek == e.j]
            y.adv = g(lambda: sum(r.amtu for r in lines))
            y.reimb = g(lambda: sum(N(r.reimb) for r in lines))
            y.unre = g(lambda: sum(N(r.unre) for r in lines))
            y.late = g(lambda: sum(N(r.unre) for r in lines if r.dueu > 0 and r.dueu < self.bx_day))
            y.nun = g(lambda: sum(1 for r in lines if N(r.unre) > 0.005))
            dues = [r.dueu for r in lines if N(r.unre) > 0.005 and r.dueu > 0]
            y.first = (min(dues) if dues else 0) if y.nun else 0
            y.fb = int(bool(e.ok and (y.adv != 0 or abs(y.E1E) + abs(y.E2E) + abs(y.E1B) + abs(y.E2B) > 0.005)))
            for k in ('gross', 'ssme', 'hfme', 'tax', 'netu', 'ssco', 'hfco', 'costu'):
                y[f'm_{k}'] = g(lambda k=k: sum(N(r.get(k)) for r in E.gzr if r.ei == e.j and r.mi == self.now and r.ok == 1))
                y[f'y_{k}'] = g(lambda k=k: sum(N(r.get(k)) for r in E.gzr if r.ei == e.j and ys <= r.mi <= end and r.ok == 1))
            y.fg = int(bool(e.ok and (y.y_gross != 0 or y.y_costu != 0)))
            self.yg.append(y)
        # 账户底稿
        self.zh = []
        for a in E.acc:
            z = Row(j=a.j, name=tx(a.name), type=a.acctype, open=N(a.open))
            named = z.name != ''

            def bal(t, a=a):
                return (N(a.open) + sum(r.net for r in E.zjr if r.acc_i == a.j and r.mi <= t)
                        - sum(r.net for r in E.zjr if r.peer_i == a.j and r.eff == CT['内部转账'] and r.mi <= t))

            def flow(cond, a=a):
                fin = (sum(r.net for r in E.zjr if r.acc_i == a.j and r.net > 0 and cond(r))
                       - sum(r.net for r in E.zjr if r.peer_i == a.j and r.eff == CT['内部转账'] and r.net < 0 and cond(r)))
                fout = (-sum(r.net for r in E.zjr if r.acc_i == a.j and r.net < 0 and cond(r))
                        + sum(r.net for r in E.zjr if r.peer_i == a.j and r.eff == CT['内部转账'] and r.net > 0 and cond(r)))
                return fin, fout
            if named:
                z.bE, z.bB, z.bM0 = bal(end), bal(beg), bal(max(0, end - 1))
                z.min, z.mout = flow(lambda r: r.mi == self.now)
                z.yin, z.yout = flow(lambda r: ys <= r.mi <= end)
            else:
                z.bE = z.bB = z.bM0 = z.min = z.mout = z.yin = z.yout = 0
            z.f = int(named)
            self.zh.append(z)
        # 类别底稿
        self.lbd = []
        for c in E.cat:
            b = Row(j=c.j, name=tx(c.name), type=c.cattype, gs=c.catlf)
            isp = c.cattype in (CT['费用'], CT['收入'])
            ck = {}
            for r in E.zjr:
                if r.ck:
                    ck[r.ck] = ck.get(r.ck, 0) + r.pa
            for i in range(1, 13):
                mi = self.ymo + i - 1
                b[f'm{i}'] = ck.get(c.j * 1000 + mi, 0) if isp and 1 <= mi <= N_MON else 0
            b.now = ck.get(c.j * 1000 + self.now, 0) if isp and self.now > 0 else 0
            b.year = sum(b[f'm{i}'] for i in range(1, 13) if i <= self.m)
            b.f = int(bool(isp and (b.year != 0 or b.now != 0)))
            self.lbd.append(b)
        self.dq = lambda t: sum(r.dq for r in E.zjr if r.mi <= t)

    # ------------------------------------------------------------ 资产负债表
    def bs(self, k, s, t):
        """None when the cell is empty"""
        E = self.E
        T = 'E' if t == self.end else 'B'
        biz = s in (1, 2)
        W = self.wl
        h = lambda w: w[f'h{s}{T}']
        if k == 'a1':
            return (sum(z[f'b{T}'] for z in self.zh if z.type != 5) + sum(z[f'b{T}'] for z in self.zh if z.type == 5 and z[f'b{T}'] > 0)
                    if s == 3 else None)
        if k == 'a2' and biz:
            return sum(h(w) for w in W if w.type in (DT['客户'], DT['客户兼供应商']) and h(w) > 0)
        if k == 'a3' and biz:
            return sum(h(w) for w in W if w.type == DT['供应商'] and h(w) > 0)
        if k == 'a4':
            if biz:
                return (sum(h(w) for w in W if w.type == DT['其他'] and h(w) > 0)
                        - sum(y[f'E{s}{T}'] for y in self.yg if y[f'E{s}{T}'] < 0))
            return (sum(w[f'o{T}'] for w in W if w[f'o{T}'] > 0) + sum(y[f'o{T}'] for y in self.yg if y[f'o{T}'] > 0) + max(0, self.dq(t)))
        if k == 'a5' and biz:
            return sum(r.pend for r in E.cg if r.seg_i == s and r.ok == 1 and r.mi <= t and r.rm > t)
        if k == 'a6' and biz:
            return self.stock0[s] if t == 0 else self.Y[f'k_{s}'][t]
        if k in ('a7', 'l8'):
            x = (sum(r.net for r in E.zjr if r.pls == s and r.gi <= t) - sum(r.net for r in E.zjr if r.pls == s and r.mi <= t))
            return max(0, x) if k == 'a7' else max(0, -x)
        if k == 'a8':
            return sum(r.amtu for r in E.qcr if r.it == QI['其他资产']) if s == 3 else None
        if k == 'l1' and biz:
            return -sum(h(w) for w in W if w.type in (DT['供应商'], DT['客户兼供应商']) and h(w) < 0)
        if k == 'l2' and biz:
            return -sum(h(w) for w in W if w.type == DT['客户'] and h(w) < 0)
        if k == 'l3':
            return (self.card0 + self.cum_sum('cl', t) if self.cardrec_c == 1 else 0) if s == 2 else None
        if k == 'l4' and biz:
            return sum(y[f'E{s}{T}'] for y in self.yg if y[f'E{s}{T}'] > 0)
        if k == 'l5':
            return (sum(r.amtu for r in E.qcr if r.it == QI['应付职工薪酬']) + sum(r.netu for r in E.gzr if r.mi <= t)
                    - sum(r.wv for r in E.zjr if r.mi <= t)) if s == 3 else None
        if k == 'l6':
            return (sum(r.amtu for r in E.qcr if r.it == QI['应交代扣社保个税']) + sum(r.wh for r in E.gzr if r.mi <= t)
                    - sum(r.sv for r in E.zjr if r.mi <= t)) if s == 3 else None
        if k == 'l7':
            if biz:
                return -sum(h(w) for w in W if w.type == DT['其他'] and h(w) < 0)
            return (-sum(w[f'o{T}'] for w in W if w[f'o{T}'] < 0) - sum(y[f'o{T}'] for y in self.yg if y[f'o{T}'] < 0)
                    + max(0, -self.dq(t)) - sum(z[f'b{T}'] for z in self.zh if z.type == 5 and z[f'b{T}'] < 0))
        if k == 'l9':
            return (sum(r.amtu for r in E.qcr if r.it == QI['借款'] and r.p_i == 0) + sum(w[f'l{T}'] for w in W)) if s == 3 else None
        if k == 'l10':
            return sum(r.amtu for r in E.qcr if r.it == QI['其他负债']) if s == 3 else None
        if k == 'q1':
            return (sum(r.amtu for r in E.qcr if r.it == QI['实收资本']) + sum(r.cap for r in E.zjr if r.mi <= t)) if s == 3 else None
        if k == 'q2':
            if biz:
                return self.cum_sum(f'np_{s}', t)
            return self.open_equity() + self.cum_sum('np_3', t) - sum(r.draw for r in E.zjr if r.mi <= t)
        return None

    def open_equity(self):
        E = self.E
        q = lambda it: sum(r.amtu for r in E.qcr if r.it == QI[it])
        return (sum(N(a.open) for a in E.acc if tx(a.name) or N(a.open)) + sum(r.hv for r in E.qcr if r.ok) + sum(r.ov for r in E.qcr if r.ok)
                + self.stock0[1] + self.stock0[2] + q('其他资产')
                + sum(r.pend for r in E.cg if r.ok == 1 and r.mi <= 0 and r.rm > 0)
                - sum(r.ev for r in E.qcr if r.ok) - q('借款') - q('应付职工薪酬') - q('应交代扣社保个税') - q('其他负债')
                - (self.card0 if self.cardrec_c == 1 else 0) - q('实收资本'))

    def balance_sheet(self):
        """{(k, block, s): value} for the numbers of 资产负债表 (block 0 = 月末, 1 = 年初; s 1..4)"""
        out = {}
        lines = ['a1', 'a2', 'a3', 'a4', 'a5', 'a6', 'a7', 'a8', 'l1', 'l2', 'l3', 'l4', 'l5', 'l6', 'l7', 'l8', 'l9', 'l10', 'q1', 'q2']
        for b, t in ((0, self.end), (1, self.beg)):
            v = {}
            for k in lines:
                for s in (1, 2, 3):
                    v[(k, s)] = self.bs(k, s, t)
            for s in (1, 2, 3):
                at = sum(N(v[(f'a{i}', s)]) for i in range(1, 9))
                v[('at', s)] = at
                if s in (1, 2):
                    others = sum(N(v[(f'l{i}', s)]) for i in range(1, 11))
                    v[('l11', s)] = at - others - (N(v[('q1', s)]) + N(v[('q2', s)]))
            v[('l11', 3)] = -(v[('l11', 1)] + v[('l11', 2)])
            for s in (1, 2, 3):
                v[('lt', s)] = sum(N(v[(f'l{i}', s)]) for i in range(1, 12))
                v[('qt', s)] = N(v[('q1', s)]) + N(v[('q2', s)])
                v[('lqt', s)] = v[('lt', s)] + v[('qt', s)]
                v[('chk', s)] = rnd(v[('at', s)] - v[('lqt', s)])
            for k in lines + ['at', 'l11', 'lt', 'qt', 'lqt']:
                v[(k, 4)] = sum(N(v[(k, s)]) for s in (1, 2, 3))
            v[('chk', 4)] = rnd(v[('at', 4)] - v[('lqt', 4)])
            for key, val in v.items():
                out[(key[0], b, key[1])] = val
        return out

    # ------------------------------------------------------------ lists
    def lists(self):
        E = self.E
        self.dd1 = [r for r in E.lp if self.now > 0 and r.rmo == self.now]
        self.dd2 = [r for r in E.lp if r.ok == 1 and r.du <= self.m1 and r.dmi > self.end]
        self.ky1 = [w for w in self.wl if w.fk]
        self.ky2 = [r for r in E.sk if r.rk > 0]
        self.bx1 = [y for y in self.yg if y.fb]
        self.bx2 = [r for r in E.cg if r.ek > 0 and N(r.unre) > 0.005]
        self.wl1 = [w for w in self.wl if w.fc]
        self.wl2 = [w for w in self.wl if w.fs]
        self.wl3 = [w for w in self.wl if w.fo]
        self.fp1 = [w for w in self.wl if w.fi]
        self.gz1 = [y for y in self.yg if y.fg]
        self.zj1 = [z for z in self.zh if z.f]
        self.fy1 = [b for b in self.lbd if b.f]

    def order_cost(self, r):
        cost = sum(c.amtu for c in self.E.cg if c.oi == r.j)
        tp = sum(c.tpu for c in self.E.cg if c.oi == r.j)
        return cost, tp

    def order_inv(self, r):
        w = self.wl[max(1, r.cu) - 1]
        return min(r.iv, max(0, w.xia1 - (r.ivc - r.iv)))

    def card_stat(self, r):
        bal = r.fu - r.preu - r.spec - r.alloc - N(r.xexp)
        d = self.ky_day
        if bal < -0.005:
            return bal, '兑换超了'
        if bal <= 0.005:
            return bal, '已兑完'
        if r.expu > 0 and r.expu < d:
            return bal, '过期还有余额'
        if r.expu > 0 and r.expu - d <= 30:
            return bal, '30天内到期'
        if r.fu - bal > 0.005:
            return bal, '兑换中'
        return bal, '未兑换'

    def statement(self, unit_name, d0, d1):
        """往来对账单: opening, rows (date, src, row, hv, hk), using 对账起 / 对账止"""
        E = self.E
        if tx(unit_name):
            u = E.unit_pos.get(tx(unit_name), 0)
        else:   # empty = the first customer listed in 往来汇总 ① (no customer: the first supplier in ②)
            u = self.wl1[0].j if self.wl1 else (self.wl2[0].j if self.wl2 else 0)
        start = d0 if d0 else max(self.y0, E.open)
        stop = d1 if d1 else self.m1
        lo, hi = start * 100000, (stop + 1) * 100000
        srcs = [(1, E.lp), (2, E.sk), (3, E.cg), (4, E.tzr), (5, E.zjr)]
        rows = []
        if u:
            for src, L in srcs:
                for r in L:
                    if r.hk and r.hk // 10000 == u and r.sk and lo <= r.sk < hi:
                        rows.append((r.sk, src, r))
        rows.sort(key=lambda x: x[0])
        opening = 0
        if u:
            opening = sum(r.hv for r in E.qcr if u * 10000 <= r.hk < (u + 1) * 10000)
            opening += sum(r.hv for _, L in srcs for r in L if r.hk and r.hk // 10000 == u and r.sk and r.sk < lo)
        return u, start, stop, opening, rows

    def emp_detail(self, emp_name):
        E = self.E
        if tx(emp_name):
            e = E.emp_pos.get(tx(emp_name), 0)
        else:   # empty = the first employee listed in 员工报销跟踪 ①
            e = self.bx1[0].j if self.bx1 else 0
        rows = []
        if e:
            for r in E.cg:
                if r.ek2 and r.ek2 // 10000 == e:
                    rows.append((r.du * 100000 + SK_OFF['cg'] + r.j, 3, r))
            for r in E.zjr:
                if r.ek and r.ek // 10000 == e:
                    rows.append((r.du * 100000 + SK_OFF['zj'] + r.j, 5, r))
        rows.sort(key=lambda x: x[0])
        opening = sum(r.ev for r in E.qcr if e and e * 10000 <= r.ek < (e + 1) * 10000)
        return e, opening, rows
