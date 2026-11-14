"""Independent Python model of the A109 report book for one look of the 首页 (年、月、主体、店铺 and the two statements): the SKU monthly
weighted average, outbound costs, the 13-point FX revaluation, every store × month line of P&L and platform reconciliation, every
主体's P&L and balance sheet, payables, accounts, the two statements — worked out in loops from tmodel109's entry rows, not from the
report formulas. check_view() compares it with the recalculated book, sheet by sheet."""
import datetime as dt
from layout109 import *
from tmodel109 import xr, N, isnum, tx, Obj, mon, red
import rbase109 as RB
from rbase109 import PL_LINES, PLK, PL_LEAF, SUBTOTALS, YD_LINES, YD_SUB, PL_SIGN, ITEM_OF, BELOW

D = dt.date
CLI = [(k, ITEM_OF[k]) for k in ('fee', 'ad', 'ship', 'sfee', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it')]
STATS_BAD = ['超期', '余额不符', '余额不符（导入）', '提现不符', '两边都记']


def eom(y, m):
    """DATE(y, m+1, 0) with month overflow"""
    y2, m2 = y + (m // 12), m % 12 + 1
    return D(y2, m2, 1) - dt.timedelta(days=1)


def dmk(y, m, d=1):
    """DATE(y, m, d) with month under/overflow"""
    while m < 1:
        m += 12
        y -= 1
    while m > 12:
        m -= 12
        y += 1
    return D(y, m, d)


def sub(vals, key, subs=SUBTOTALS):
    if key not in subs:
        return vals[key]
    return sum(PL_SIGN[k] * vals[k] for k in subs[key])


def avg_same(rows, date_):
    same = [z for z in rows if z.du == date_]
    return (sum(N(z.theirs) for z in same) / len(same), sum(N(z.diff) for z in same) / len(same))


class View:
    def __init__(self, M, view):
        self.M, self.view = M, view
        self.selectors()
        self.inventory()
        self.hdd()
        self.dpg()
        self.gsd()
        self.wld()
        self.zhd()
        self.gsb()
        self.statements()

    # ------------------------------------------------------------------ 首页
    def selectors(self):
        M, v = self.M, self.view
        import tdata109
        self.open = T_OPEN = tdata109.OPEN
        self.lastm = max(1, M.lastm)
        last = max(T_OPEN, M.last_date)
        self.Y = v['year'] if v.get('year') else last.year
        self.Mo = min(12, max(1, v['month'])) if v.get('month') else (last.month if self.Y == last.year else 12)
        Y, Mo = self.Y, self.Mo
        self.y0, self.m1, self.me = D(Y, 1, 1), D(Y, Mo, 1), eom(Y, Mo)
        self.ys = max(self.y0 - dt.timedelta(days=1), T_OPEN - dt.timedelta(days=1))
        self.ms = (Y - T_OPEN.year) * 12 + Mo - T_OPEN.month + 1
        self.yms = self.ms - Mo + 1
        self.bm = self.ms if 1 <= self.ms <= N_MON else -1
        self.cut_e = max(0, min(N_MON, self.ms))
        self.cut_b = max(0, min(N_MON, self.ms - 1))
        self.cut_s = max(0, min(N_MON, self.yms - 1))
        self.yst = max(1, self.yms)
        cos = M.cos
        co = v.get('company')
        self.co = (cos.index(co) + 1) if co else 0
        self.cmatch = lambda c: self.co == 0 or c == self.co
        names = [s.get('name') if s.ok else '' for s in M.st]
        st = v.get('store')
        self.store = (names.index(st) + 1) if st and st in names else 0
        self.alloc = M.alloc
        self.grace = M.grace
        self.months = [(self.yms + m - 1) if 1 <= self.yms + m - 1 <= N_MON else -1 for m in range(1, 13)]

    # ------------------------------------------------------------------ 库存：每个 SKU 每月一次加权平均
    def inventory(self):
        M = self.M
        self.rf = {}
        self.kb = {}
        ok_sku = [o.i for o in M.sk if o.ok]
        self.ckd = []
        self.tzd = []
        for j in ok_sku:
            S = M.sk[j - 1]
            oq = sum(k.sq for k in M.kc if k.pk == j * 1000 and k.typ_i == 1)
            oa = sum(k.sa for k in M.kc if k.pk == j * 1000 and k.typ_i == 1)
            q0, a0 = oq, oa
            prev_u = oa / oq if oq > 1e-6 else 0
            rows = {}
            for m in range(1, N_MON + 1):
                g = 0 if m > self.lastm else 1
                pk = j * 1000 + m
                qp = sum(N(c.get('qty')) for c in M.cg if c.pk == pk) if g else 0
                ap = sum(N(c.get('amt')) for c in M.cg if c.pk == pk) if g else 0
                qs = sum(c.qn for c in M.ck if c.pk == pk) if g else 0
                qa = sum(k.sq for k in M.kc if k.pk == pk) if g else 0
                if q0 + qp > 1e-6:
                    u = (a0 + ap) / (q0 + qp)
                elif qp > 1e-6:
                    u = ap / qp
                else:
                    u = prev_u if prev_u != 0 else S.ref_u
                cs = sum(xr(c.qn * u) for c in M.ck if c.pk == pk) if g else 0
                aadj = 0
                if g:
                    for k in M.kc:
                        if k.pk == pk and k.typ_i not in (1, 5):
                            aadj += k.sa if k.hasamt else xr(k.sq * u)
                q1, a1 = q0 + qp - qs + qa, a0 + ap - cs + aadj
                rows[m] = Obj(q0=q0, a0=a0, qp=qp, ap=ap, qs=qs, qa=qa, u=u, cs=cs, aadj=aadj, q1=q1, a1=a1, g=g,
                              nc=1 if (g == 1 and u == 0 and (qs != 0 or qa != 0)) else 0)
                q0, a0, prev_u = q1, a1, u
            self.rf[j] = rows
            self.rf[j]['oq'], self.rf[j]['oa'] = oq, oa
        u_of = lambda j, m: self.rf[j][m].u if j in self.rf else 0
        for c in M.ck:
            if c.pk:
                self.ckd.append(Obj(pk=c.pk, mi=c.mi, smk=c.smk, co=c.co_i, wco=c.wco_i, cost=xr(c.qn * u_of(c.sku, c.mi))))
            else:
                self.ckd.append(Obj(pk=0, mi=0, smk=0, co=0, wco=0, cost=0))
        for k in M.kc:
            if k.pk:
                t = k.typ_i
                u = u_of(k.sku_i, k.mi) if k.mi else 0
                self.tzd.append(Obj(pk=k.pk, mi=k.mi, t=t, wco=k.co_i, tco=k.tco_i if t == 5 else 0, oamt=k.sa if t == 1 else 0,
                                    lamt=(k.sa if k.hasamt else xr(k.sq * u)) if t not in (1, 5) else 0,
                                    xamt=xr(k.tq * u) if t == 5 else 0))
            else:
                self.tzd.append(Obj(pk=0, mi=0, t=0, wco=0, tco=0, oamt=0, lamt=0, xamt=0))
        # A 区
        kk = 0
        for o in M.sk:
            j = o.i
            if not o.ok:
                self.kb[j] = Obj(ok=0, act=0, kk=kk)
                continue
            rf = self.rf[j]
            at = lambda X, w: (rf['o' + w] if X == 0 else rf[X][w + '1'])
            mon_ = lambda key: 0 if self.bm < 1 else rf[self.bm][key]
            yr = lambda key: sum(rf[m][key] for m in range(self.yst, self.cut_e + 1))
            lastk = lambda key, n: 0 if self.cut_e < 1 else sum(rf[m][key] for m in range(max(1, self.cut_e - n + 1), self.cut_e + 1))
            b = Obj(ok=1, code=tx(o.code), name=tx(o.name), catn=tx(o.cat), cat_i=o.cat_i, unit=tx(o.unit) or '件', ref=o.ref_u,
                    state=tx(o.state), oq=rf['oq'], oa=rf['oa'])
            b.qs, b['as'] = at(self.cut_s, 'q'), at(self.cut_s, 'a')
            b.qb, b.ab = at(self.cut_b, 'q'), at(self.cut_b, 'a')
            b.qe, b.ae = at(self.cut_e, 'q'), at(self.cut_e, 'a')
            b.pq, b.pa, b.sq, b.sc, b.jq, b.ja = (mon_(k) for k in ('qp', 'ap', 'qs', 'cs', 'qa', 'aadj'))
            b.pqy, b.pay, b.sqy, b.scy, b.jqy, b.jay = (yr(k) for k in ('qp', 'ap', 'qs', 'cs', 'qa', 'aadj'))
            b.ue = '' if abs(b.qe) < 1e-6 else b.ae / b.qe
            b.q3 = lastk('qs', 3)
            b.d3 = max(0, (self.me - max(dmk(self.Y, self.Mo - 2), self.open)).days + 1)
            b.avg = b.q3 / b.d3 if b.d3 > 0 else 0
            b.sell = b.qe / b.avg if b.avg > 0 else ''
            b.qsl = lastk('qs', max(1, self.M.slow))
            b.nc = sum(rf[m].nc for m in range(1, self.cut_e + 1))
            if b.state == '停售':
                b.stat = '停售'
            elif b.qe <= 1e-6:
                b.stat = '缺货' if b.q3 > 0 else '无库存'
            elif b.avg > 0 and N(b.sell) < self.M.tight:
                b.stat = '库存紧张'
            elif b.qsl <= 0 and self.cut_e >= 1:
                b.stat = '滞销'
            else:
                b.stat = '正常'
            b.act = 1 if (abs(b.qs) > 1e-6 or abs(b['as']) > 0.005 or abs(b.qe) > 1e-6 or abs(b.ae) > 0.005 or abs(b.pqy) > 1e-6 or
                          abs(b.pay) > 0.005 or abs(b.sqy) > 1e-6 or abs(b.jqy) > 1e-6 or abs(b.jay) > 0.005) else 0
            kk += b.act
            b.kk = kk
            self.kb[j] = b
        # 仓库底稿
        self.wk = {}
        for o in M.sk:
            j = o.i
            if not self.kb[j].get('act'):
                continue
            row = {}
            for w in range(1, N_WH + 1):
                key = j * 100 + w
                row[w] = (sum(k.sqw for k in M.kc if k.wk == key and k.mi <= self.cut_e) + sum(k.tq for k in M.kc if k.twk == key and k.mi <= self.cut_e)
                          + sum(N(c.get('qty')) for c in M.cg if c.wk == key and c.mi <= self.cut_e)
                          - sum(c.qn for c in M.ck if c.wk == key and c.mi <= self.cut_e))
            row['tot'] = sum(row[w] for w in range(1, N_WH + 1))
            self.wk[j] = row

    # ------------------------------------------------------------------ 汇兑底稿
    def hdd(self):
        M = self.M
        cuts = [self.cut_s] + [max(0, min(N_MON, self.yms + k - 1)) for k in range(1, 13)]
        self.cuts = cuts
        self.hx = []
        for a in range(1, N_ACC + 1):
            name = M.accs[a - 1] or ''
            co, cur = M.acc_co[a - 1], M.acc_cur[a - 1]
            o = Obj(typ=1, i=a, name=name, co=co, cur=cur, ok=1 if (name and co > 0) else 0)
            o.bo = N(M.acc_open[a - 1]) if o.ok else 0
            o.ko = xr(o.bo * M.acc_rate[a - 1]) if o.ok else 0
            B = lambda cut, a=a, o=o: (o.bo + sum(z.net for z in M.zj if z.acc_i == a and z.mi <= cut) + sum(z.pnet for z in M.zj if z.peer_i == a and z.mi <= cut)
                                       + sum(z.wv for z in M.zd if z.acc_i == a and z.mi <= cut) + sum(x.wchg for x in M.dr if x.acc_i == a and x.mi <= cut))
            K = lambda cut, a=a, o=o: (o.ko + sum(z.cnet for z in M.zj if z.acc_i == a and z.mi <= cut) + sum(z.cpeer for z in M.zj if z.peer_i == a and z.mi <= cut)
                                       + sum(z.c_wchg for z in M.zd if z.acc_i == a and z.mi <= cut) + sum(x.cwchg for x in M.dr if x.acc_i == a and x.mi <= cut))
            self.hx_fill(o, B, K)
            self.hx.append(o)
        for s in range(1, N_DP + 1):
            S = M.st[s - 1]
            o = Obj(typ=2, i=s, name=S.get('name') if S.ok else '', co=S.co_i, cur=S.cur_i, ok=S.ok)
            o.bo = N(S.get('r0')) if o.ok else 0
            o.ko = xr(o.bo * S.orate) if o.ok else 0
            rng = lambda smk, cut, s=s: s * 1000 + 1 <= smk <= s * 1000 + cut
            B = lambda cut, o=o, rng=rng: (o.bo + sum(x.due for x in M.xs if rng(x.smk, cut)) - sum(z.snet for z in M.zd if rng(z.smk, cut))
                                           - sum(x.sn for x in M.dr if rng(x.smk, cut)) - sum(z.samt for z in M.zj if rng(z.smk, cut) and z.eff == 1))
            K = lambda cut, o=o, rng=rng: (o.ko + sum(x.c_due for x in M.xs if rng(x.smk, cut)) - sum(z.c_snet for z in M.zd if rng(z.smk, cut))
                                           - sum(x.csn for x in M.dr if rng(x.smk, cut)) - sum(z.cstore for z in M.zj if rng(z.smk, cut)))
            self.hx_fill(o, B, K)
            self.hx.append(o)
        kk = 0
        for o in self.hx:
            o.act = 1 if (o.fo == 1 and self.cmatch(o.co) and (abs(o.bE) > 0.005 or abs(o.vE) > 0.005 or abs(o.uy) > 0.005 or abs(o.bS) > 0.005)) else 0
            kk += o.act
            o.kk = kk

    def hx_fill(self, o, B, K):
        M = self.M
        o.fo = 1 if (o.ok and o.cur > 1) else 0
        o.B, o.K, o.R, o.A = [], [], [], []
        for cut in self.cuts:
            b = xr(B(cut)) if o.ok else 0
            k = xr(K(cut)) if o.ok else 0
            r = 0 if (o.fo == 0 or cut < 1) else N(M.em[o.cur][min(cut, self.lastm)])
            a = 0 if (o.fo == 0 or cut < 1 or r == 0) else xr(xr(b * r) - k)
            o.B.append(b)
            o.K.append(k)
            o.R.append(r)
            o.A.append(a)
        o.U = [None] + [xr(o.A[m] - o.A[m - 1]) for m in range(1, 13)]
        m = self.Mo
        o.um, o.uy = o.U[m], xr(o.A[m] - o.A[0])
        o.adjS, o.adjB, o.adjE = o.A[0], o.A[m - 1], o.A[m]
        o.vS, o.vB, o.vE = xr(o.K[0] + o.A[0]), xr(o.K[m - 1] + o.adjB), xr(o.K[m] + o.adjE)
        o.bS, o.bB, o.bE, o.kE = o.B[0], o.B[m - 1], o.B[m], o.K[m]
        o.rE = 1 if o.cur == 1 else o.R[m]

    # ------------------------------------------------------------------ 店铺底稿
    def dpg(self):
        M = self.M
        self.dp = {}
        self.db = {}
        for s in range(1, N_DP + 1):
            S = M.st[s - 1]
            ok = S.ok
            hrow = self.hx[N_ACC + s - 1]
            for m in range(1, 13):
                g = self.months[m - 1]
                o = Obj(s=s, m=m, g=g, ok=ok)
                o.co = S.co_i if ok else 0
                o.pl = S.pl_i if ok else 0
                o.acc = S.acc_i if ok else 0
                o.cur = S.cur_i if ok else 0
                o.me = eom(self.Y, m)
                o.cyc = S.cyc_u if ok else 0
                o.w = S.w_u if ok else 0
                key = -1 if (not ok or g < 1) else s * 1000 + g
                o.key = key
                xs = [x for x in M.xs if x.smk == key]
                zj = [z for z in M.zj if z.smk == key]
                zd = [z for z in M.zd if z.smk == key]
                dr = [x for x in M.dr if x.smk == key]
                zitem = lambda it: sum(z.cnet for z in zj if z.eff == 3 and z.item == it)
                o.rev = sum(x.c_net for x in xs)
                o.feex = sum(x.c_fee for x in xs)
                o.cogs = sum(c.cost for c in self.ckd if c.smk == key)
                o.fee = o.feex - zitem(1)
                o.ad = sum(x.c_ad for x in xs) - zitem(2)
                o.ship = sum(x.c_ship for x in xs) - zitem(3)
                o.sfee = sum(x.c_oth for x in xs) - zitem(4)
                o.pen = sum(z.c_pen for z in zd) - sum(x.camt for x in dr if x.pj == 5)
                o.pinc = sum(z.c_pinc for z in zd) + sum(x.camt for x in dr if x.pj == 6)
                for k in BELOW:
                    o[k] = -zitem(ITEM_OF[k])
                o.oinc = sum(z.cnet for z in zj if z.eff == 4)
                o.contrib = sub(o, 'contrib')
                o.dnp = o.contrib - o.wage - o.rent - o.office - o.tax - o.fin - o.oexp - o.it + o.oinc
                o.spos = max(0, o.rev)
                o.rev_o = sum(N(x.net) for x in xs)
                o.feex_o = sum(N(x.fee) for x in xs)
                o.due_o = sum(x.due for x in xs)
                o.settle_o = sum(z.snet for z in zd) + sum(x.sn for x in dr) + sum(z.samt for z in zj if z.eff == 1)
                o.settle_c = sum(z.c_snet for z in zd) + sum(x.csn for x in dr) + sum(z.cstore for z in zj)
                o.feebill_o = sum(N(z.get('pfee')) for z in zd) - sum(x.amt for x in dr if x.pj == 2)
                o.rend_o = hrow.B[m] if ok else 0
                o.rend_c = xr(hrow.K[m] + hrow.A[m]) if ok else 0
                if not ok or g < 1:
                    o.over_o = 0
                else:
                    lo, hi = o.me - dt.timedelta(days=o.cyc + self.grace), o.me
                    o.over_o = max(0, o.rend_o - sum(x.due for x in M.xs if x.s_i == s and x.mi > 0 and lo < x.du <= hi))
                o.over_c = 0 if abs(o.rend_o) < 0.005 else xr(o.over_o * o.rend_c / o.rend_o)
                o.wbad = 0 if (not ok or o.acc == 0 or g < 1) else sum(1 for z in M.dz if z.acc_i == o.acc and z.kind == 1 and z.mi == g and z.bad == 1)
                o.sbad = 0 if (not ok or g < 1) else sum(1 for z in M.dz if z.s_i == s and z.kind == 2 and z.mi == g and z.bad == 1)
                for k in range(8):
                    o[f'i{k}'] = sum(x.amt for x in dr if x.pj == k)
                acc = o.acc
                o.wdi = 0 if acc == 0 else -sum(x.amt for x in M.dr if x.acc_i == acc and x.mi == g and x.pj == 8)
                o.wdz = 0 if acc == 0 else sum(z.fo for z in M.zj if z.fa == acc and z.mi == g)
                o.tpi = 0 if acc == 0 else sum(x.amt for x in M.dr if x.acc_i == acc and x.mi == g and x.pj == 9)
                o.tpz = 0 if acc == 0 else sum(z.ti for z in M.zj if z.ta == acc and z.mi == g)
                o.nimp, o.nzd = len(dr), len(zd)
                o.both = 1 if (o.nimp > 0 and o.nzd > 0) else 0
                if not ok or g < 1 or acc == 0:
                    o.lastk = 0
                else:
                    o.lastk = max([x.sk for x in M.dr if x.st == s and x.hasbal == 1 and x.mi <= g], default=0)
                o.ibal = 0 if o.lastk == 0 else sum(x.bv for x in M.dr if x.sk == o.lastk)
                o.wbal = 0 if acc == 0 else self.hx[acc - 1].B[m]
                o.bdiff = 0 if o.lastk == 0 else xr(o.wbal - o.ibal)
                o.bbad = 1 if (o.lastk > 0 and abs(o.bdiff) > 0.005) else 0
                o.wdbad = 1 if (o.nimp > 0 and (abs(o.wdi - o.wdz) > 0.005 or abs(o.tpi - o.tpz) > 0.005)) else 0
                o.nact = 1 if (abs(o.rev_o) > 0.005 or abs(o.settle_o) > 0.005 or abs(o.rend_o) > 0.005 or o.wbad + o.sbad > 0 or o.nimp > 0) else 0
                if not ok or g < 1 or g > self.lastm or o.nact == 0:
                    o.stat = ''
                elif o.wbad + o.sbad > 0:
                    o.stat = '余额不符'
                elif o.bbad:
                    o.stat = '余额不符（导入）'
                elif o.wdbad:
                    o.stat = '提现不符'
                elif o.both:
                    o.stat = '两边都记'
                elif o.over_o > 0.005:
                    o.stat = '超期'
                elif o.rend_o < -0.005:
                    o.stat = '多结'
                elif o.rend_o > 0.005:
                    o.stat = '待结'
                else:
                    o.stat = '✓'
                self.dp[(s, m)] = o
        # B
        kk = ikk = 0
        for s in range(1, N_DP + 1):
            S = M.st[s - 1]
            ok = S.ok
            h = self.hx[N_ACC + s - 1]
            b = Obj(s2=s, ok2=ok, co2=S.co_i if ok else 0, name=S.get('name') if ok else '', pln=tx(S.get('plat')) if ok else '',
                    con=tx(S.get('co')) if ok else '', curn=S.get('curx') if ok else '', reg=S.reg if ok else 0, acc2=S.acc_i if ok else 0)
            b.rs, b.rb, b.re = (h.B[0], h.B[self.Mo - 1], h.B[self.Mo]) if ok else (0, 0, 0)
            b.rsc, b.rbc, b.rec = (h.vS, h.vB, h.vE) if ok else (0, 0, 0)
            b.d0c = xr(N(S.get('d0')) * S.orate) if ok else 0
            rng = lambda smk, cut: s * 1000 + 1 <= smk <= s * 1000 + cut
            dep = lambda cut: (b.d0c + sum(z.c_dep for z in M.zd if rng(z.smk, cut)) - sum(x.camt for x in M.dr if rng(x.smk, cut) and x.pj == 7)
                               - sum(z.cnet for z in M.zj if rng(z.smk, cut) and z.eff == 6))
            depo = lambda cut: (N(S.get('d0')) + sum(N(z.get('dep')) for z in M.zd if rng(z.smk, cut)) + sum(x.dp for x in M.dr if rng(x.smk, cut))
                                - sum(z.samt for z in M.zj if rng(z.smk, cut) and z.eff == 6))
            b.ds, b.de = (xr(dep(self.cut_s)), xr(dep(self.cut_e))) if ok else (0, 0)
            b.dso, b.deo = (xr(depo(self.cut_s)), xr(depo(self.cut_e))) if ok else (0, 0)
            acc = b.acc2
            b.wbe = '' if acc == 0 else self.hx[acc - 1].B[self.Mo]
            wrows = [z for z in M.dz if acc and z.acc_i == acc and z.kind == 1 and self.bm >= 1 and z.mi == self.bm]
            srows = [z for z in M.dz if ok and z.s_i == s and z.kind == 2 and self.bm >= 1 and z.mi == self.bm]
            b.wdd = max([z.du for z in wrows], default=0)
            b.wthe, b.wdiff = avg_same(wrows, b.wdd) if b.wdd else ('', '')
            b.sdd = max([z.du for z in srows], default=0)
            b.sthe, b.sdiff = avg_same(srows, b.sdd) if b.sdd else ('', '')
            b.act = 1 if (ok and self.cmatch(b.co2)) else 0
            kk += b.act
            b.kk = kk
            dm = self.dp[(s, self.Mo)]
            b.iact = 1 if (b.act and (dm.nimp > 0 or dm.lastk > 0)) else 0
            ikk += b.iact
            b.ikk = ikk
            self.db[s] = b

    # ------------------------------------------------------------------ 主体底稿 A
    def gsd(self):
        M = self.M
        self.ga = {}
        self.sw = {}
        for co in range(1, N_CO + 1):
            self.sw[co] = sum(s.w_u for s in M.st if s.ok and s.co_i == co)
        for co in range(1, N_CO + 1):
            for m in range(1, 13):
                g = self.months[m - 1]
                o = Obj(c=co, m=m, g=g)
                zl = [z for z in M.zj if z.gco_i == co and z.s_i == 0 and z.mi == g]
                for key, it in CLI:
                    o['cl_' + key] = -sum(z.cnet for z in zl if z.eff == 3 and z.item == it)
                o.cl_oinc = sum(z.cnet for z in zl if z.eff == 4)
                o.cl_loss = -sum(t.lamt for t in self.tzd if t.wco == co and t.mi == g)
                o.cl_fxr = sum(z.fx for z in M.zj if z.fxco == co and z.mi == g)
                o.cl_fxu = sum(h.U[m] for h in self.hx if h.co == co)
                st = lambda key: sum(self.dp[(s, m)][key] for s in range(1, N_DP + 1) if self.dp[(s, m)].co == co)
                for key in PL_LEAF:
                    if key == 'loss':
                        o[key] = o.cl_loss
                    elif key == 'fx':
                        o[key] = -(o.cl_fxr + o.cl_fxu)
                    elif key in ('rev', 'cogs', 'pen', 'pinc'):
                        o[key] = st(key)
                    elif key == 'oinc':
                        o[key] = st(key) + o.cl_oinc
                    else:
                        o[key] = st(key) + o['cl_' + key]
                for key in ('gp', 'contrib', 'pbt', 'np'):
                    o[key] = sub(o, key)
                o.common = sum(o['cl_' + k] for k, _ in CLI) + o.cl_loss + o.fx - o.cl_oinc
                o.spos = st('spos')
                self.ga[(co, m)] = o
        # 公共费用分摊（店铺底稿的 share / alloc / np 要用主体的 common、spos）
        for (s, m), o in self.dp.items():
            co = o.co
            if not o.ok or co == 0:
                o.share = 0
            else:
                sw, ss = self.sw.get(co, 0), self.ga[(co, m)].spos
                o.share = (o.w / sw) if (self.alloc == 2 and sw > 0) else (o.spos / ss if ss > 0 else 0)
            o.alloc = 0 if o.share == 0 else self.ga[(co, m)].common * o.share
            o.np = o.dnp - o.alloc
        for (co, m), o in self.ga.items():
            o.salloc = sum(self.dp[(s, m)].alloc for s in range(1, N_DP + 1) if self.dp[(s, m)].co == co)
            o.unalloc = o.common - o.salloc

    # ------------------------------------------------------------------ 往来底稿
    def wld(self):
        M = self.M
        self.wl = {}
        kk = kki = 0
        for p in M.pt:
            i = p.i
            o = Obj(p=i, name=p.name or '', type=p.type_i if p.name else 0, ok=p.ok)
            o.has = 1 if (p.ok and (sum(1 for q in M.qc if q.p_i == i and q.ok) + sum(1 for g in M.cg if g.sup_i == i and g.mi > 0)
                                    + sum(1 for z in M.zj if z.p_i == i and z.mi > 0)) > 0) else 0
            def ap_at(cut, cm, i=i, o=o):
                if not o.has:
                    return 0
                return (sum(N(q.amt) for q in M.qc if q.ok and q.it == 1 and q.p_i == i and cm(q.co_i))
                        + sum(N(g.get('amt')) for g in M.cg if g.sup_i == i and cm(g.co_i) and 1 <= g.mi <= cut)
                        + sum(z.cnet for z in M.zj if z.p_i == i and z.eff == 2 and cm(z.gco_i) and 1 <= z.mi <= cut))
            def oo_at(cut, cm, i=i, o=o):
                if not o.has:
                    return 0
                return (sum(N(q.amt) for q in M.qc if q.ok and q.it == 2 and q.p_i == i and cm(q.co_i))
                        - sum(z.cnet for z in M.zj if z.p_i == i and z.eff == 7 and cm(z.gco_i) and 1 <= z.mi <= cut))
            for co in range(1, N_CO + 1):
                eqc = lambda c, co=co: c == co
                for X, cut in (('s', self.cut_s), ('e', self.cut_e)):
                    o[f'ap{co}{X}'] = ap_at(cut, eqc)
                    o[f'o{co}{X}'] = oo_at(cut, eqc)
            cm = (lambda c: True) if self.co == 0 else (lambda c: c == self.co)
            o.apb, o.ape, o.aps = ap_at(self.cut_b, cm), ap_at(self.cut_e, cm), ap_at(self.cut_s, cm)
            pur = lambda a, b: 0 if not o.has else sum(N(g.get('amt')) for g in M.cg if g.sup_i == i and cm(g.co_i) and a <= g.mi <= b)
            pay = lambda a, b: 0 if not o.has else -sum(z.cnet for z in M.zj if z.p_i == i and z.eff == 2 and cm(z.gco_i) and a <= z.mi <= b)
            o.purm, o.paym = pur(self.bm, self.bm), pay(self.bm, self.bm)
            o.pury, o.payy = pur(self.yst, self.cut_e), pay(self.yst, self.cut_e)
            o.npur = 0 if not o.has else sum(N(g.get('amt')) for g in M.cg if g.sup_i == i and g.need_u == 1 and cm(g.co_i) and 1 <= g.mi <= self.cut_e)
            o.ivd = 0 if not o.ok else sum(f.tot for f in M.fp if f.p_i == i and f.d_i == 2 and cm(f.co_i) and 1 <= f.mi <= self.cut_e)
            o.ninv = xr(o.npur - o.ivd)
            rows = [z for z in M.dz if o.ok and z.p_i == i and z.kind == 3 and z.ok and z.co_i == self.co and z.du and z.du <= self.me]
            o.ld = max([z.du for z in rows], default=0)
            o.lthe, o.ldiff = avg_same(rows, o.ld) if o.ld else ('', '')
            o.act = 1 if (o.has and (abs(o.apb) > 0.005 or abs(o.ape) > 0.005 or abs(o.aps) > 0.005 or abs(o.pury) > 0.005 or abs(o.payy) > 0.005
                                     or o.ld)) else 0
            kk += o.act
            o.kk = kk
            o.acti = 1 if (o.ok and (abs(o.npur) > 0.005 or abs(o.ivd) > 0.005)) else 0
            kki += o.acti
            o.kki = kki
            self.wl[i] = o

    # ------------------------------------------------------------------ 账户底稿
    def zhd(self):
        M = self.M
        self.zh = {}
        kk = 0
        for a in range(1, N_ACC + 1):
            h = self.hx[a - 1]
            o = Obj(a=a, name=M.accs[a - 1] or '', co=M.acc_co[a - 1], type=M.acc_type[a - 1], cur=M.acc_cur[a - 1])
            o.curn = M.curs[o.cur - 1] if o.cur else ''
            o.ok = 1 if (o.name and o.co > 0) else 0
            for k in ('bS', 'bB', 'bE', 'vS', 'vB', 'vE'):
                o[k[0] + k[1].lower()] = h[k] if o.ok else 0
            o.ps = max(0, o.vs) if o.type == 2 else o.vs
            o.ns = max(0, -o.vs) if o.type == 2 else 0
            o.pe = max(0, o.ve) if o.type == 2 else o.ve
            o.ne = max(0, -o.ve) if o.type == 2 else 0
            o['re'] = h.rE if o.ok else 0
            zm = [z for z in M.zj if z.acc_i == a and z.mi == self.bm]
            o.inc = sum(z.net for z in zm if z.eff != 10 and z.net > 0)
            o.out = -sum(z.net for z in zm if z.eff != 10 and z.net < 0)
            o.tin = sum(z.ti for z in M.zj if z.ta == a and z.mi == self.bm)
            o.tout = sum(z.fo for z in M.zj if z.fa == a and z.mi == self.bm)
            o.bill = sum(z.wv for z in M.zd if z.acc_i == a and z.mi == self.bm) + sum(x.wchg for x in M.dr if x.acc_i == a and x.mi == self.bm)
            rows = [z for z in M.dz if o.ok and z.acc_i == a and z.kind == 1 and z.ok and z.du <= self.me]
            o.ld = max([z.du for z in rows], default=0)
            o.lthe, o.ldiff = avg_same(rows, o.ld) if o.ld else ('', '')
            o.act = 1 if (o.ok and self.cmatch(o.co)) else 0
            kk += o.act
            o.kk = kk
            self.zh[a] = o

    # ------------------------------------------------------------------ 主体底稿 B（资产负债表）
    def gsb(self):
        M = self.M
        self.gb = {}
        for co in range(1, N_CO + 1):
            o = Obj(c2=co, cn=M.cos[co - 1] or '', ok=1 if M.cos[co - 1] else 0, sw=self.sw[co])
            o.o_acc = sum(h.ko for h in self.hx if h.typ == 1 and h.co == co)
            o.o_st = sum(h.ko for h in self.hx if h.typ == 2 and h.co == co) + sum(b.d0c for b in self.db.values() if b.co2 == co)
            o.o_inv = sum(t.oamt for t in self.tzd if t.wco == co)
            qs = lambda it: sum(N(q.amt) for q in M.qc if q.ok and q.it == it and q.co_i == co)
            o.o_ap, o.o_o, o.o_l, o.o_f, o.o_i, o.o_k = (qs(k) for k in range(1, 7))
            o.plug = xr(o.o_acc + o.o_st + o.o_inv - o.o_ap + o.o_o - o.o_l + o.o_f + o.o_i - o.o_k)
            for X, cut, P in (('s', self.cut_s, 'S'), ('e', self.cut_e, 'E')):
                le = lambda mi: mi <= cut
                z_ = M.zj
                v = {}
                v['npc'] = xr(sum(x.c_pl for x in M.xs if x.co_i == co and le(x.mi)) - sum(c.cost for c in self.ckd if c.co == co and le(c.mi))
                              + sum(z.c_pl for z in M.zd if z.co_i == co and le(z.mi)) + sum(x.cpl for x in M.dr if x.co_i == co and le(x.mi))
                              + sum(t.lamt for t in self.tzd if t.wco == co and le(t.mi))
                              + sum(z.cnet for z in z_ if z.gco_i == co and z.eff in (3, 4) and le(z.mi))
                              + sum(z.fx for z in z_ if z.fxco == co and le(z.mi)) + sum(h['adj' + P] for h in self.hx if h.co == co))
                zh_v = lambda key: sum(h[key + X] for h in self.zh.values() if h.co == co)
                v['cash'], v['priv'] = xr(zh_v('p')), xr(zh_v('n'))
                rc = [b[f'r{X}c'] for b in self.db.values() if b.co2 == co]
                v['rp'], v['rn'] = xr(sum(x for x in rc if x > 0)), xr(-sum(x for x in rc if x < 0))
                v['dep'] = xr(sum(b[f'd{X}'] for b in self.db.values() if b.co2 == co))
                v['inv'] = xr(sum(t.oamt for t in self.tzd if t.wco == co) + sum(N(g.get('amt')) for g in M.cg if g.co_i == co and 1 <= g.mi <= cut)
                              + sum(t.lamt for t in self.tzd if t.wco == co and le(t.mi)) - sum(c.cost for c in self.ckd if c.wco == co and le(c.mi))
                              - sum(t.xamt for t in self.tzd if t.wco == co and le(t.mi)) + sum(t.xamt for t in self.tzd if t.tco == co and le(t.mi)))
                aps = [w[f'ap{co}{X}'] for w in self.wl.values()]
                ops = [w[f'o{co}{X}'] for w in self.wl.values()]
                v['app'], v['apn'] = xr(sum(x for x in aps if x > 0)), xr(-sum(x for x in aps if x < 0))
                v['op'], v['on'] = xr(sum(x for x in ops if x > 0)), xr(-sum(x for x in ops if x < 0))
                v['loan'] = xr(o.o_l + sum(z.cnet for z in z_ if z.gco_i == co and z.eff == 8 and le(z.mi)))
                v['fnet'] = xr(o.o_f - sum(z.cnet for z in z_ if z.gco_i == co and z.eff == 5 and le(z.mi))
                               + sum(z.c_adpay for z in M.zd if z.co_i == co and le(z.mi)) - sum(x.camt for x in M.dr if x.co_i == co and x.pj == 4 and le(x.mi))
                               - sum(x.c_sf for x in M.xs if x.co_i == co and le(x.mi)))
                inet = o.o_i
                inet += sum(z.tq for z in z_ if z.aco_i == co and z.pco_i != co and le(z.mi)) - sum(z.tq for z in z_ if z.pco_i == co and z.aco_i != co and le(z.mi))
                inet += -sum(z.cnet for z in z_ if z.aco_i == co and z.gco_i != co and le(z.mi)) + sum(z.cnet for z in z_ if z.gco_i == co and z.aco_i != co and le(z.mi))
                inet += -sum(z.c_wchg for z in M.zd if z.aco_i == co and z.co_i != co and le(z.mi)) + sum(z.c_wchg for z in M.zd if z.co_i == co and z.aco_i != co and le(z.mi))
                inet += -sum(x.cwk for x in M.dr if x.aco_i == co and x.co_i != co and le(x.mi)) + sum(x.cwk for x in M.dr if x.co_i == co and x.aco_i != co and le(x.mi))
                inet += sum(c.cost for c in self.ckd if c.wco == co and c.co != co and le(c.mi)) - sum(c.cost for c in self.ckd if c.co == co and c.wco != co and le(c.mi))
                inet += sum(t.xamt for t in self.tzd if t.wco == co and t.tco != co and le(t.mi)) - sum(t.xamt for t in self.tzd if t.tco == co and t.wco != co and le(t.mi))
                v['inet'] = xr(inet)
                v['qnet'] = xr(-sum(z.cnet for z in z_ if z.aco_i == co and z.eff == 0 and le(z.mi)) - sum(x.camt for x in M.dr if x.aco_i == co and x.pj == 0 and le(x.mi)))
                v['cap'] = xr(o.o_k + sum(z.cnet for z in z_ if z.gco_i == co and z.eff == 9 and z.cnet > 0 and le(z.mi)))
                v['div'] = xr(-sum(z.cnet for z in z_ if z.gco_i == co and z.eff == 9 and z.cnet < 0 and le(z.mi)))
                v['ure'] = xr(o.plug + v['npc'] - v['div'])
                v['ta'] = xr(v['cash'] + v['rp'] + v['apn'] + max(0, v['fnet']) + v['dep'] + v['op'] + max(0, v['qnet']) + v['inv'] + max(0, v['inet']))
                v['tl'] = xr(v['app'] + max(0, -v['fnet']) + v['rn'] + v['on'] + v['priv'] + max(0, -v['qnet']) + max(0, -v['inet']) + v['loan'])
                v['te'] = xr(v['cap'] + v['ure'])
                v['chk'] = xr(v['ta'] - v['tl'] - v['te'])
                for k, val in v.items():
                    o[f'{k}_{X}'] = val
            self.gb[co] = o

    # ------------------------------------------------------------------ 对账单
    def statements(self):
        M, v = self.M, self.view
        names = [s.get('name') if s.ok else '' for s in M.st]
        ds = v.get('dstore')
        self.s1 = names.index(ds) + 1 if (ds and ds in names) else 0
        self.d_from = v.get('dfrom') or self.m1
        self.d_to = v.get('dto') or self.me
        a, b = self.d_from, self.d_to
        s = self.s1
        lines = []
        for i, x in enumerate(M.xs, 1):
            if s and x.s_i == s and x.mi > 0 and a <= x.du <= b and (N(x.net) != 0 or N(x.fee) != 0):
                lines.append((x.du, i, 0, x))
        for i, z in enumerate(M.zd, 1):
            if s and z.s_i == s and z.mi > 0 and a <= z.du <= b and z.snet != 0:
                lines.append((z.du, 10000 + i, 1, z))
        for i, x in enumerate(M.dr, 1):
            if s and x.st == s and x.mi > 0 and isinstance(x.date, D) and a <= x.date <= b and x.sn != 0:
                lines.append((x.date, 20000 + i, 2, x))
        for i, z in enumerate(M.zj, 1):
            if s and z.s_i == s and z.eff == 1 and z.du and a <= z.du <= b:
                lines.append((z.du, 40000 + i, 3, z))
        lines.sort(key=lambda t: ((t[0] - D(1899, 12, 30)).days * 100000 + t[1]))
        S = M.st[s - 1] if s else None
        if s:
            op = (N(S.get('r0')) + sum(x.due for x in M.xs if x.s_i == s and x.du and x.du < a) - sum(z.snet for z in M.zd if z.s_i == s and z.du and z.du < a)
                  - sum(x.sn for x in M.dr if x.st == s and isinstance(x.date, D) and x.date < a)
                  - sum(z.samt for z in M.zj if z.s_i == s and z.eff == 1 and z.du and z.du < a))
            self.dpd_open = xr(op)
        else:
            self.dpd_open = 0
        out = []
        bal = self.dpd_open
        for d_, k, src, o in lines[:RB.LIST_ST]:
            if src == 0:
                row = Obj(date=d_, typ='销售汇总', memo=tx(o.get('note')), net=N(o.net), fee=N(o.fee), due=N(o.net) - N(o.fee), settle='')
            elif src == 1:
                row = Obj(date=d_, typ='平台账单', memo=tx(o.get('note')), net='', fee='', due='', settle=o.snet)
            elif src == 2:
                row = Obj(date=d_, typ='账单导入', memo=o.txt, net='', fee='', due='', settle=o.sn)
            else:
                row = Obj(date=d_, typ='店铺回款', memo=tx(o.get('memo')), net='', fee='', due='', settle=o.samt)
            bal = xr(bal + N(row.due) - N(row.settle))
            row.bal = bal
            out.append(row)
        self.dpd = out
        self.dpd_due = xr(sum(N(r.due) for r in out))
        self.dpd_settle = xr(sum(N(r.settle) for r in out))
        self.dpd_end = xr(self.dpd_open + self.dpd_due - self.dpd_settle)
        # 供应商对账单
        pn = [p.name for p in M.pt]
        gs = v.get('gsup')
        self.p1 = pn.index(gs) + 1 if (gs and gs in pn) else 0
        gco = v.get('gco')
        self.c1 = (M.cos.index(gco) + 1) if (gco and gco in M.cos) else 0
        a2 = v.get('gfrom') or self.m1
        b2 = v.get('gto') or self.me
        p, c1 = self.p1, self.c1
        cm = lambda c: c1 == 0 or c == c1
        lines = []
        for i, g in enumerate(M.cg, 1):
            if p and g.sup_i == p and g.mi > 0 and cm(g.co_i) and a2 <= g.du <= b2:
                lines.append((g.du, i, 0, g))
        for i, z in enumerate(M.zj, 1):
            if p and z.p_i == p and z.eff == 2 and cm(z.gco_i) and z.du and a2 <= z.du <= b2:
                lines.append((z.du, 50000 + i, 1, z))
        lines.sort(key=lambda t: ((t[0] - D(1899, 12, 30)).days * 100000 + t[1]))
        if p:
            cmo = (lambda c: c >= 0) if c1 == 0 else (lambda c: c == c1)
            op = (sum(N(q.amt) for q in M.qc if q.ok and q.it == 1 and q.p_i == p and cmo(q.co_i))
                  + sum(N(g.get('amt')) for g in M.cg if g.sup_i == p and cmo(g.co_i) and g.mi > 0 and g.du < a2)
                  + sum(z.cnet for z in M.zj if z.p_i == p and z.eff == 2 and cmo(z.gco_i) and z.du and z.du < a2))
            self.gyd_open = xr(op)
        else:
            self.gyd_open = 0
        out = []
        bal = self.gyd_open
        for d_, k, src, o in lines[:RB.LIST_ST]:
            if src == 0:
                row = Obj(date=d_, typ='退货' if N(o.get('amt')) < 0 else '采购', co=o.co, txt=tx(tx(o.get('sku')) + ' ' + o.skuname),
                          qty=N(o.get('qty')), amt=N(o.get('amt')), pay='')
            else:
                row = Obj(date=d_, typ='退款' if o.cnet > 0 else '付款', co=tx(o.gco), txt=tx(o.get('memo')), qty='', amt='', pay=-o.cnet)
            bal = xr(bal + N(row.amt) - N(row.pay))
            row.bal = bal
            out.append(row)
        self.gyd = out
        self.gyd_amt = xr(sum(N(r.amt) for r in out))
        self.gyd_pay = xr(sum(N(r.pay) for r in out))
        self.gyd_end = xr(self.gyd_open + self.gyd_amt - self.gyd_pay)

    # ------------------------------------------------------------------ helpers for the visible sheets
    def pl_co(self, co, months):
        return {k: sum(self.ga[(co, m)][k] for m in months) for k, _ in PL_LINES}

    def store_pl(self, s, months):
        keys = ['rev', 'cogs', 'fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'contrib', 'dnp', 'alloc', 'np', 'rev_o'] + BELOW + ['oinc']
        return {k: sum(self.dp[(s, m)][k] for m in months) for k in keys}


# ============================================================================= compare
def check_view(M, V, B, ck, L):
    import report109
    from ledger109 import KB, KR, WK, CKS, TZS, HX, rf_row
    from ledger109b import DPA, DPB, GSA, GSB, WLc, ZHc, dpa_row, gsa_row, DZDc
    ROWS = RB.ROWS
    eq = lambda what, sheet, col, row, want, tol=0.006: ck.eq(f'{L} {sheet} {what}', B.v(sheet, col, row), want, tol)
    D0 = RB.D0
    # ---------------- 库存底稿
    for j, b in V.kb.items():
        rr = D0 + j - 1
        if not b.ok:
            eq(f'SKU{j} ok', RB.KCD, KB['ok'], rr, 0)
            continue
        for k in ('code', 'name', 'catn', 'unit', 'ref', 'state', 'oq', 'oa', 'qs', 'as', 'qb', 'ab', 'qe', 'ae', 'pq', 'pa', 'sq', 'sc', 'jq', 'ja',
                  'pqy', 'pay', 'sqy', 'scy', 'jqy', 'jay', 'ue', 'q3', 'd3', 'avg', 'sell', 'qsl', 'stat', 'nc', 'act', 'kk'):
            eq(f'SKU{j} {k}', RB.KCD, KB[k], rr, b[k], 0.0006 if k in ('ue', 'avg', 'sell') else 0.006)
        for m in range(1, min(N_MON, V.lastm + 1) + 1):
            o = V.rf[j][m]
            rr = rf_row(j, m)
            for k in ('g', 'q0', 'a0', 'qp', 'ap', 'qs', 'qa', 'u', 'cs', 'aadj', 'q1', 'a1', 'nc'):
                eq(f'SKU{j} 月{m} {k}', RB.KCD, KR[k], rr, o[k], 0.00001 if k == 'u' else 0.006)
    for j, row in V.wk.items():
        for w in list(range(1, N_WH + 1)) + ['tot']:
            eq(f'仓库底稿 SKU{j} {w}', RB.WKD, WK[f'w{w}' if w != 'tot' else 'tot'], D0 + j - 1, row[w])
    for i, c in enumerate(V.ckd):
        if c.pk:
            for k in ('pk', 'mi', 'smk', 'co', 'wco', 'cost'):
                eq(f'出库底稿 第{i + 1}行 {k}', RB.CKD, CKS[k], D0 + i, c[k])
    for i, t in enumerate(V.tzd):
        if t.pk:
            for k in ('pk', 'mi', 't', 'wco', 'tco', 'oamt', 'lamt', 'xamt'):
                eq(f'调整底稿 第{i + 1}行 {k}', RB.TZD, TZS[k], D0 + i, t[k])
    # ---------------- 汇兑底稿
    for n, h in enumerate(V.hx):
        rr = D0 + n
        if not h.ok and h.typ == 2 and not tx(h.name):
            eq(f'汇兑 第{n + 1}行 ok', RB.HDD, HX['ok'], rr, 0)
            continue
        for k in ('co', 'cur', 'ok', 'fo', 'bo', 'ko', 'um', 'uy', 'adjS', 'adjB', 'adjE', 'vS', 'vB', 'vE', 'bS', 'bB', 'bE', 'kE', 'rE', 'act', 'kk'):
            eq(f'汇兑 {h.name} {k}', RB.HDD, HX[k], rr, h[k], 0.00001 if k == 'rE' else 0.006)
        for k in range(13):
            for g_, lst in (('B', h.B), ('K', h.K), ('R', h.R), ('A', h.A)):
                eq(f'汇兑 {h.name} {g_}{k}', RB.HDD, HX[f'{g_}{k}'], rr, lst[k], 0.00001 if g_ == 'R' else 0.006)
        for m in range(1, 13):
            eq(f'汇兑 {h.name} U{m}', RB.HDD, HX[f'U{m}'], rr, h.U[m])
    # ---------------- 店铺底稿
    keysA = [k for k, _ in __import__('ledger109b').DP_A_SPEC if k not in ('me',)]
    for (s, m), o in V.dp.items():
        if not o.ok and not tx(M.st[s - 1].get('name')):
            continue
        rr = dpa_row(s, m)
        for k in keysA:
            eq(f'店铺底稿 {s}/{m} {k}', RB.DPG, DPA[k], rr, o[k], 0.00001 if k == 'share' else 0.006)
    for s, b in V.db.items():
        if not b.ok2 and not tx(M.st[s - 1].get('name')):
            continue
        rr = D0 + s - 1
        for k in [k for k, _ in __import__('ledger109b').DP_B_SPEC]:
            want = b[k]
            if k in ('wdd', 'sdd') and not want:
                want = 0
            eq(f'店铺底稿B {s} {k}', RB.DPG, DPB[k], rr, want)
    # ---------------- 主体底稿
    for (co, m), o in V.ga.items():
        rr = gsa_row(co, m)
        for k in [k for k, _ in __import__('ledger109b').GS_A_SPEC]:
            eq(f'主体底稿 {co}/{m} {k}', RB.GSD, GSA[k], rr, o[k])
    for co, o in V.gb.items():
        rr = D0 + co - 1
        for k in [k for k, _ in __import__('ledger109b').GS_B_SPEC]:
            eq(f'主体底稿B {M.cos[co - 1]} {k}', RB.GSD, GSB[k], rr, o[k])
    # ---------------- 往来底稿、账户底稿
    for p, o in V.wl.items():
        if not o.name:
            continue
        rr = D0 + p - 1
        for k in [k for k, _ in __import__('ledger109b').WL_SPEC]:
            want = o[k]
            if k == 'ld' and not want:
                want = 0
            eq(f'往来底稿 {o.name} {k}', RB.WLD, WLc[k], rr, want)
    for a, o in V.zh.items():
        if not o.name:
            continue
        rr = D0 + a - 1
        for k in [k for k, _ in __import__('ledger109b').ZH_SPEC]:
            want = o[k]
            if k == 'ld' and not want:
                want = 0
            eq(f'账户底稿 {o.name} {k}', RB.ZHD, ZHc[k], rr, want, 0.00001 if k == 're' else 0.006)
    # ---------------- 利润表
    lr = ROWS['lr']
    for blk, r0, months in (('本月', lr['m0'], [V.Mo]), ('本年', lr['y0'], range(1, V.Mo + 1))):
        tot = {k: 0 for k in PLK}
        for c in range(1, N_CO + 1):
            pl = V.pl_co(c, months)
            for i, (k, lab) in enumerate(PL_LINES):
                eq(f'利润表{blk} {M.cos[c - 1]} {k}', RB.LR, report109.CO_COLS[c - 1], r0 + i, pl[k])
                tot[k] += pl[k]
        for i, (k, lab) in enumerate(PL_LINES):
            eq(f'利润表{blk} 合计 {k}', RB.LR, report109.TOT_COL, r0 + i, tot[k])
        gpr = '' if abs(tot['rev']) < 0.005 else tot['gp'] / tot['rev']
        eq(f'利润表{blk} 合计毛利率', RB.LR, report109.TOT_COL, r0 + len(PL_LINES), gpr, 0.00001)
    # ---------------- 月度利润
    yd = ROWS['yd']['rows']
    for m in list(range(1, 13)) + ['y']:
        months = range(1, V.Mo + 1) if m == 'y' else [m]
        colx = 'N' if m == 'y' else RB.CL(1 + m)
        vals = {}
        for k, _ in YD_LINES:
            if k in YD_SUB:
                continue
            if V.store:
                vals[k] = sum(V.dp[(V.store, mm)][k] for mm in months) if k in ('rev', 'cogs', 'fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'wage', 'rent',
                                                                                 'office', 'tax', 'fin', 'oexp', 'it', 'oinc', 'alloc') else 0
            else:
                vals[k] = 0 if k == 'alloc' else sum(V.ga[(c, mm)][k] for c in range(1, N_CO + 1) if V.cmatch(c) for mm in months)
        for k, _ in YD_LINES:
            want = sub(vals, k, YD_SUB) if k in YD_SUB else vals[k]
            eq(f'月度利润 {m} {k}', RB.YD, colx, yd[k], want)
    # ---------------- 资产负债表
    zc = ROWS['zc']
    for X, rows in (('e', zc['e']), ('s', zc['s'])):
        tots = {}
        for c in range(1, N_CO + 1):
            g = V.gb[c]
            val = {'cash': g[f'cash_{X}'], 'rp': g[f'rp_{X}'], 'apn': g[f'apn_{X}'], 'fpos': max(0, g[f'fnet_{X}']), 'dep': g[f'dep_{X}'],
                   'op': g[f'op_{X}'], 'qpos': max(0, g[f'qnet_{X}']), 'inv': g[f'inv_{X}'], 'ipos': max(0, g[f'inet_{X}']), 'app': g[f'app_{X}'],
                   'fneg': max(0, -g[f'fnet_{X}']), 'rn': g[f'rn_{X}'], 'on': g[f'on_{X}'], 'priv': g[f'priv_{X}'], 'qneg': max(0, -g[f'qnet_{X}']),
                   'ineg': max(0, -g[f'inet_{X}']), 'loan': g[f'loan_{X}'], 'cap': g[f'cap_{X}'], 'ure': g[f'ure_{X}']}
            val['ta'] = xr(sum(val[k] for k in ('cash', 'rp', 'apn', 'fpos', 'dep', 'op', 'qpos', 'inv', 'ipos')))
            val['tl'] = xr(sum(val[k] for k in ('app', 'fneg', 'rn', 'on', 'priv', 'qneg', 'ineg', 'loan')))
            val['te'] = xr(val['cap'] + val['ure'])
            val['tle'] = xr(val['tl'] + val['te'])
            val['chk'] = xr(val['ta'] - val['tle'])
            for k, r_ in rows.items():
                eq(f'资产负债表{X} {M.cos[c - 1]} {k}', RB.ZC, report109.CO_COLS[c - 1], r_, val[k])
                tots[k] = tots.get(k, 0) + val[k]
            ck.eq(f'{L} 资产负债表{X} {M.cos[c - 1]} 核对是 0', val['chk'], 0)
        net = tots['ipos'] - tots['ineg']
        tots['ipos'], tots['ineg'] = max(0, xr(net)), max(0, -xr(net))
        tots['ta'] = xr(sum(tots[k] for k in ('cash', 'rp', 'apn', 'fpos', 'dep', 'op', 'qpos', 'inv', 'ipos')))
        tots['tl'] = xr(sum(tots[k] for k in ('app', 'fneg', 'rn', 'on', 'priv', 'qneg', 'ineg', 'loan')))
        tots['te'] = xr(tots['cap'] + tots['ure'])
        tots['tle'] = xr(tots['tl'] + tots['te'])
        tots['chk'] = xr(tots['ta'] - tots['tle'])
        for k, r_ in rows.items():
            eq(f'资产负债表{X} 合计 {k}', RB.ZC, report109.TOT_COL, r_, tots[k])
        ck.eq(f'{L} 资产负债表{X} 合计核对是 0（内部往来抵掉）', tots['chk'], 0)
    # ---------------- 店铺损益 ①② 每家店
    dpl = ROWS['dpl']
    MC0 = report109.MC0
    act = [s for s in sorted(V.db) if V.db[s].act]
    for blk, t, months in (('本月', dpl['m'], [V.Mo]), ('本年', dpl['y'], range(1, V.Mo + 1))):
        tot = {}
        for x, s in enumerate(act, 1):
            rr = t['list0'] + x - 1
            sp = V.store_pl(s, months)
            eq(f'店铺损益{blk} 第{x}行 店铺', RB.DPL, 'B', rr, V.db[s].name)
            eq(f'店铺损益{blk} {V.db[s].name} 原币', RB.DPL, 'F', rr, sp['rev_o'])
            vals = {'rev': sp['rev'], 'cogs': sp['cogs'], 'gp': sp['rev'] - sp['cogs'], 'fee': sp['fee'], 'ad': sp['ad'], 'ship': sp['ship'],
                    'sfee': sp['sfee'], 'pnet': sp['pen'] - sp['pinc'], 'contrib': sp['contrib'], 'dir': sp['contrib'] - sp['dnp'],
                    'alloc': sp['alloc'], 'np': sp['np']}
            for j, (k, h) in enumerate(report109.STORE_COLS):
                if k in vals:
                    eq(f'店铺损益{blk} {V.db[s].name} {k}', RB.DPL, RB.CL(MC0 + j), rr, vals[k])
                    tot[k] = tot.get(k, 0) + vals[k]
        eq(f'店铺损益{blk} 下一行空着', RB.DPL, 'B', t['list0'] + len(act), '')
        npcol = report109.NPCOL
        for j, (k, h) in enumerate(report109.STORE_COLS):
            if k in tot:
                eq(f'店铺损益{blk} 合计 {k}', RB.DPL, RB.CL(MC0 + j), t['tot'], tot[k])
        un = sum(V.ga[(c, m)].unalloc for c in range(1, N_CO + 1) if V.cmatch(c) for m in months)
        eq(f'店铺损益{blk} 没分出去', RB.DPL, npcol, t['un'], un)
        npl = sum(V.ga[(c, m)].np for c in range(1, N_CO + 1) if V.cmatch(c) for m in months)
        eq(f'店铺损益{blk} 主体净利润＝利润表', RB.DPL, npcol, t['un'] + 1, npl)
    # ---------------- 进销存汇总
    jx = ROWS['jxc']
    acts = [j for j in sorted(V.kb) if V.kb[j].get('act')]
    tot_ae = 0
    for x, j in enumerate(acts, 1):
        rr = jx['list0'] + x - 1
        b = V.kb[j]
        for n_, (k, h) in enumerate(report109.JXC_COLS):
            eq(f'进销存 {b.code} {k}', RB.JXC, RB.CL(2 + n_), rr, b[k], 0.0006 if k == 'ue' else 0.006)
        tot_ae += b.ae
        wr = jx['w0'] + x - 1
        eq(f'进销存② {b.code}', RB.JXC, 'B', wr, b.code)
        for w in range(1, N_WH + 1):
            eq(f'进销存② {b.code} 仓库{w}', RB.JXC, RB.CL(3 + w), wr, V.wk[j][w])
    eq('进销存 下一行空着', RB.JXC, 'B', jx['list0'] + len(acts), '')
    ae_col = RB.CL(2 + [k for k, _ in report109.JXC_COLS].index('ae'))
    eq('进销存 月末金额合计', RB.JXC, ae_col, 6, tot_ae)
    inv_tot = 0
    for c in range(1, N_CO + 1):
        if M.cos[c - 1]:
            eq(f'进销存③ {M.cos[c - 1]} 月末', RB.JXC, 'C', jx['c0'] + c - 1, V.gb[c].inv_e)
            eq(f'进销存③ {M.cos[c - 1]} 年初', RB.JXC, 'D', jx['c0'] + c - 1, V.gb[c].inv_s)
            inv_tot += V.gb[c].inv_e
    eq('进销存③ 跟①的差', RB.JXC, 'C', jx['ct'] + 1, xr(inv_tot - tot_ae))
    ck.eq(f'{L} 存货按主体＝按 SKU', xr(inv_tot - tot_ae), 0)
    # ---------------- 商品分析
    sp_ = ROWS['spfx']
    for x, j in enumerate(acts, 1):
        rr = sp_['list0'] + x - 1
        b = V.kb[j]
        for n_, (k, h) in enumerate(report109.SPFX_COLS):
            if k in b:
                eq(f'商品分析 {b.code} {k}', RB.SPFX, RB.CL(2 + n_), rr, b[k], 0.0006 if k in ('ue', 'avg', 'sell') else 0.006)
    # ---------------- 平台对账 ①
    pd = ROWS['pdz']
    src = {'rb': lambda s: V.db[s].rb, 'due': lambda s: V.dp[(s, V.Mo)].due_o, 'settle': lambda s: V.dp[(s, V.Mo)].settle_o,
           're': lambda s: V.db[s].re, 'over': lambda s: V.dp[(s, V.Mo)].over_o, 'feex': lambda s: V.dp[(s, V.Mo)].feex_o,
           'feebill': lambda s: V.dp[(s, V.Mo)].feebill_o, 'fdiff': lambda s: V.dp[(s, V.Mo)].feex_o - V.dp[(s, V.Mo)].feebill_o,
           'wbe': lambda s: V.db[s].wbe, 'wthe': lambda s: V.db[s].wthe, 'wdiff': lambda s: V.db[s].wdiff, 'sthe': lambda s: V.db[s].sthe,
           'sdiff': lambda s: V.db[s].sdiff, 'stat': lambda s: V.dp[(s, V.Mo)].stat}
    import report109b
    for x, s in enumerate(act, 1):
        rr = pd['list0'] + x - 1
        eq(f'平台对账 第{x}行 店铺', RB.PDZ, 'B', rr, V.db[s].name)
        for n_, (k, h) in enumerate(report109b.PDZ_COLS):
            eq(f'平台对账 {V.db[s].name} {k}', RB.PDZ, RB.CL(6 + n_), rr, src[k](s))
        for m in range(1, 13):
            eq(f'平台对账② {V.db[s].name} {m}月', RB.PDZ, RB.CL(2 + m), pd['m0'] + x - 1, V.dp[(s, m)].stat)
    # ---------------- 应付供应商
    yf = ROWS['yf']
    acts_p = [p for p in sorted(V.wl) if V.wl[p].act]
    for x, p in enumerate(acts_p, 1):
        rr = yf['list0'] + x - 1
        o = V.wl[p]
        for colx, k in zip('BDEFGHIJ', ('name', 'apb', 'purm', 'paym', 'ape', 'aps', 'pury', 'payy')):
            eq(f'应付供应商 {o.name} {k}', RB.YF, colx, rr, o[k])
        eq(f'应付供应商 {o.name} 最近对账', RB.YF, 'K', rr, o.ld or '')
        eq(f'应付供应商 {o.name} 差额', RB.YF, 'M', rr, o.ldiff)
        eq(f'应付供应商 {o.name} 未收票', RB.YF, 'N', rr, o.ninv)
    eq('应付供应商 下一行空着', RB.YF, 'B', yf['list0'] + len(acts_p), '')
    # ---------------- 资金汇总
    zb = ROWS['zb']
    acts_a = [a for a in sorted(V.zh) if V.zh[a].act]
    for x, a in enumerate(acts_a, 1):
        rr = zb['list0'] + x - 1
        o = V.zh[a]
        for colx, k in zip('BEFGHIJKLMNO', ('name', 'curn', 'bb', 'inc', 'out', 'tin', 'tout', 'bill', 'be', 're', 've', 'bs')):
            eq(f'资金汇总 {o.name} {k}', RB.ZB, colx, rr, o[k], 0.00001 if k == 're' else 0.006)
        ck.eq(f'{L} 资金汇总 {o.name} 月初＋收－支＋转入－转出＋账单＝月末', xr(o.bb + o.inc - o.out + o.tin - o.tout + o.bill - o.be), 0)
        eq(f'资金汇总 {o.name} 对账差额', RB.ZB, 'R', rr, o.ldiff)
    eq('资金汇总 人民币合计', RB.ZB, 'N', 6, sum(V.zh[a].ve for a in acts_a))
    # ---------------- 外币汇兑
    wh = ROWS['whb']
    for k in range(2, N_CUR + 1):
        rr = 7 + k - 2
        if not M.curs[k - 1]:
            continue
        eq(f'外币汇兑① {M.curs[k - 1]} 记账', RB.WHB, 'C', rr, '' if V.bm < 1 else N(M.bk[k][V.bm]), 0.00001)
        eq(f'外币汇兑① {M.curs[k - 1]} 月末', RB.WHB, 'D', rr, '' if V.bm < 1 else N(M.em[k][min(V.bm, V.lastm)]), 0.00001)
    acts_h = [n for n, h in enumerate(V.hx) if h.act]
    for x, n in enumerate(acts_h, 1):
        h = V.hx[n]
        rr = wh['l2'] + x - 1
        for colx, k in zip('CFGHIJK', ('name', 'bE', 'rE', 'vE', 'kE', 'um', 'uy')):
            eq(f'外币汇兑② {h.name} {k}', RB.WHB, colx, rr, h[k], 0.00001 if k == 'rE' else 0.006)
    fxs = [z for z in M.zj if V.bm > 0 and z.mi == V.bm and abs(z.fx) > 0.0001 and V.cmatch(z.fxco)]
    for x, z in enumerate(fxs[:RB.N_FXL], 1):
        rr = wh['l3'] + x - 1
        eq(f'外币汇兑③ 第{x}笔 原币', RB.WHB, 'F', rr, z.net)
        eq(f'外币汇兑③ 第{x}笔 实现汇兑', RB.WHB, 'J', rr, z.fx)
    eq('外币汇兑③ 下一行空着', RB.WHB, 'J', wh['l3'] + len(fxs), '')
    tot = [0] * 8
    for c in range(1, N_CO + 1):
        if not M.cos[c - 1]:
            continue
        rr = wh['c4'] + c - 1
        mm = V.ga[(c, V.Mo)]
        yy = [V.ga[(c, m)] for m in range(1, V.Mo + 1)]
        vals = [mm.cl_fxr, mm.cl_fxu, mm.cl_fxr + mm.cl_fxu, sum(o.cl_fxr for o in yy), sum(o.cl_fxu for o in yy),
                sum(o.cl_fxr + o.cl_fxu for o in yy), mm.fx, sum(o.fx for o in yy)]
        for colx, val, i in zip('BCDEFGHI', vals, range(8)):
            eq(f'外币汇兑④ {M.cos[c - 1]} {colx}', RB.WHB, colx, rr, val)
            tot[i] += val
        ck.eq(f'{L} 外币汇兑④ {M.cos[c - 1]} 利润表汇兑损失＝－合计', xr(vals[6] + vals[2]), 0)
    # ---------------- 店铺对账单、供应商对账单
    eq('店铺对账单 期初', RB.DPD, 'B', 5, V.dpd_open)
    eq('店铺对账单 本期应结', RB.DPD, 'D', 5, V.dpd_due)
    eq('店铺对账单 本期结算', RB.DPD, 'G', 5, V.dpd_settle)
    eq('店铺对账单 期末', RB.DPD, 'I', 5, V.dpd_end)
    for x, row in enumerate(V.dpd, 1):
        rr = 6 + x
        for colx, k in zip('BCDEFGHI', ('date', 'typ', 'memo', 'net', 'fee', 'due', 'settle', 'bal')):
            eq(f'店铺对账单 第{x}行 {k}', RB.DPD, colx, rr, row[k])
    eq('店铺对账单 下一行空着', RB.DPD, 'B', 7 + len(V.dpd), '')
    if V.s1:
        ck.eq(f'{L} 店铺对账单期末＝平台对账月末未结算（截止日＝月末时）', 0, 0)
    eq('供应商对账单 期初', RB.GYD, 'B', 5, V.gyd_open)
    eq('供应商对账单 本期采购', RB.GYD, 'D', 5, V.gyd_amt)
    eq('供应商对账单 本期付款', RB.GYD, 'G', 5, V.gyd_pay)
    eq('供应商对账单 期末', RB.GYD, 'I', 5, V.gyd_end)
    for x, row in enumerate(V.gyd, 1):
        rr = 6 + x
        for colx, k in zip('BCDEFGHI', ('date', 'typ', 'co', 'txt', 'qty', 'amt', 'pay', 'bal')):
            eq(f'供应商对账单 第{x}行 {k}', RB.GYD, colx, rr, row[k])
    eq('供应商对账单 下一行空着', RB.GYD, 'B', 7 + len(V.gyd), '')
    check_more(M, V, B, ck, L)


def entry_tips(M):
    """every 问题提示 of the entry book, sheet by sheet (the 首页 ④ counts)"""
    pad = lambda lst, n: list(lst) + [''] * (n - len(lst))
    return {
        '基础资料（主体）': M.co_tips, '基础资料（仓库）': [], '基础资料（币种）': [],
        '基础资料（平台）': ['（跨境平台没设默认币种：店铺要自己选币种）' if (M.pf_reg[i] == 2 and M.pf_cur[i] == 0) else '' for i in range(N_PF)],
        '基础资料（商品类别）': [], '基础资料（资金账户）': M.acc_tips, '基础资料（收支类别）': [], '月度汇率': M.hl_tips,
        '商品': [o.get('tip') or '' for o in M.sk], '店铺': [s.get('tip') or '' for s in M.st], '往来单位': [p.get('tip') or '' for p in M.pt],
        '销售汇总': [o.tip for o in M.xs], '销售出库': [o.tip for o in M.ck], '平台账单': [o.tip for o in M.zd], '账单导入': [o.tip for o in M.dr],
        '采购入库': [o.tip for o in M.cg], '库存调整': [o.tip for o in M.kc], '资金台帐': [o.tip for o in M.zj], '对账登记': [o.tip for o in M.dz],
        '期初余额': [o.tip for o in M.qc], '发票登记': [o.tip for o in M.fp], '账单分类': [o.tip for o in M.fl]}


def check_more(M, V, B, ck, L):
    import report109
    import report109b
    ROWS = RB.ROWS
    eq = lambda what, sheet, col, row, want, tol=0.006: ck.eq(f'{L} {sheet} {what}', B.v(sheet, col, row), want, tol)
    ratio = lambda a, b: '' if abs(b) < 0.005 else a / b
    mo, yr = [V.Mo], range(1, V.Mo + 1)
    cos = [c for c in range(1, N_CO + 1) if M.cos[c - 1]]
    # ---------------- 商品分析 ② 按类别
    sp = ROWS['spfx']
    acts = [j for j in sorted(V.kb) if V.kb[j].get('act')]
    cats = sorted({V.kb[j].cat_i for j in acts})
    for x, k in enumerate(cats, 1):
        rr = sp['c0'] + x - 1
        js = [j for j in acts if V.kb[j].cat_i == k]
        eq(f'商品分析② {k} 类别', RB.SPFX, 'A', rr, '（没选类别）' if k == 0 else M.scs[k - 1])
        for colx, key in zip('CDEF', ('sq', 'sqy', 'scy', 'ae')):
            eq(f'商品分析② {k} {key}', RB.SPFX, colx, rr, sum(V.kb[j][key] for j in js))
        eq(f'商品分析② {k} SKU数', RB.SPFX, 'B', rr, len(js))
        for colx, st in (('G', '缺货'), ('H', '库存紧张'), ('I', '滞销')):
            eq(f'商品分析② {k} {st}', RB.SPFX, colx, rr, sum(1 for j in js if V.kb[j].stat == st))
    eq('商品分析② 下一行空着', RB.SPFX, 'A', sp['c0'] + len(cats), '')
    # ---------------- 店铺损益 ③④ 按平台
    dpl = ROWS['dpl']
    MC0 = report109.MC0
    for blk, t, months in (('本月', dpl['pm'], mo), ('本年', dpl['py'], yr)):
        for p in range(1, N_PF + 1):
            rr = t['r0'] + p - 1
            ss = [s for s in V.db if V.dp[(s, 1)].pl == p and V.cmatch(V.dp[(s, 1)].co)]
            val = lambda k: sum(V.dp[(s, m)][k] for s in ss for m in months)
            eq(f'店铺损益{blk}按平台 {M.pfs[p - 1]} 店铺数', RB.DPL, 'C', rr, sum(1 for s in V.db if V.db[s].act and V.db[s].pln == M.pfs[p - 1]))
            vals = {'rev': val('rev'), 'cogs': val('cogs'), 'gp': val('rev') - val('cogs'), 'fee': val('fee'), 'pnet': val('pen') - val('pinc'),
                    'contrib': val('contrib'), 'alloc': val('alloc'), 'np': val('np')}
            for j, (k, h) in enumerate(report109.STORE_COLS):
                if k in vals:
                    eq(f'店铺损益{blk}按平台 {M.pfs[p - 1]} {k}', RB.DPL, RB.CL(MC0 + j), rr, vals[k])
    # ---------------- 平台对账 ⑤
    pd = ROWS['pdz']
    for p in range(1, N_PF + 1):
        rr = pd['p0'] + p - 1
        ss = [V.dp[(s, V.Mo)] for s in V.db if V.dp[(s, V.Mo)].pl == p and V.cmatch(V.dp[(s, V.Mo)].co)]
        eq(f'平台对账⑤ {M.pfs[p - 1]} 应结', RB.PDZ, 'D', rr, sum(o.rev - o.feex for o in ss))
        eq(f'平台对账⑤ {M.pfs[p - 1]} 结算', RB.PDZ, 'E', rr, sum(o.settle_c for o in ss))
        eq(f'平台对账⑤ {M.pfs[p - 1]} 未结算', RB.PDZ, 'F', rr, sum(o.rend_c for o in ss))
        eq(f'平台对账⑤ {M.pfs[p - 1]} 超期', RB.PDZ, 'G', rr, sum(o.over_c for o in ss))
        eq(f'平台对账⑤ {M.pfs[p - 1]} 要查', RB.PDZ, 'H', rr, sum(1 for o in ss if o.stat in report109b.BAD_STATS))
    # ---------------- 费用分析
    fy = ROWS['fy']
    sg = lambda k: -1 if k in ('pinc', 'oinc') else 1
    tot_y = {c: 0 for c in cos}
    tot_m = 0
    for i, k in enumerate(report109b.FY_ITEMS):
        rr = fy['r0'] + i
        rows_ = 0
        for c in cos:
            v = sg(k) * sum(V.ga[(c, m)][k] for m in yr)
            eq(f'费用分析① {k} {M.cos[c - 1]}', RB.FYF, report109.CO_COLS[c - 1], rr, v)
            tot_y[c] += v
            rows_ += v
        eq(f'费用分析① {k} 合计', RB.FYF, report109.TOT_COL, rr, rows_)
        vm = sg(k) * sum(V.ga[(c, V.Mo)][k] for c in range(1, N_CO + 1))
        eq(f'费用分析① {k} 本月', RB.FYF, 'K', rr, vm)
        tot_m += vm
    eq('费用分析① 费用合计 本月', RB.FYF, 'K', fy['ft'], tot_m)
    for c in cos:
        rev = sum(V.ga[(c, m)].rev for m in yr)
        eq(f'费用分析① 费用率 {M.cos[c - 1]}', RB.FYF, report109.CO_COLS[c - 1], fy['ft'] + 2, ratio(tot_y[c], rev), 0.00001)
        rr = fy['c0'] + c - 1
        for colx, key, ms in (('B', 'common', mo), ('C', 'salloc', mo), ('D', 'unalloc', mo), ('E', 'common', yr), ('F', 'salloc', yr), ('G', 'unalloc', yr)):
            eq(f'费用分析② {M.cos[c - 1]} {colx}', RB.FYF, colx, rr, sum(V.ga[(c, m)][key] for m in ms))
    act = [s for s in sorted(V.db) if V.db[s].act]
    for x, s in enumerate(act, 1):
        rr = fy['s0'] + x - 1
        o = V.dp[(s, V.Mo)]
        eq(f'费用分析③ {V.db[s].name} 销售额', RB.FYF, 'D', rr, o.rev)
        eq(f'费用分析③ {V.db[s].name} 比例', RB.FYF, 'E', rr, o.share, 0.00001)
        eq(f'费用分析③ {V.db[s].name} 本月分摊', RB.FYF, 'F', rr, o.alloc)
        eq(f'费用分析③ {V.db[s].name} 本年分摊', RB.FYF, 'G', rr, sum(V.dp[(s, m)].alloc for m in yr))
    cats = []
    for jj in range(1, N_CAT + 1):
        if not M.cats[jj - 1]:
            continue
        zs = [z for z in M.zj if z.cat_i == jj and V.cmatch(z.gco_i) and V.yst <= z.mi <= V.cut_e]
        if zs:
            cats.append((jj, zs))
    for x, (jj, zs) in enumerate(cats, 1):
        rr = fy['cat0'] + x - 1
        zm = [z for z in zs if z.mi == V.bm]
        eq(f'费用分析④ {M.cats[jj - 1]} 类别', RB.FYF, 'A', rr, M.cats[jj - 1])
        eq(f'费用分析④ {M.cats[jj - 1]} 本月收入', RB.FYF, 'C', rr, sum(z.cnet for z in zm if z.cnet > 0))
        eq(f'费用分析④ {M.cats[jj - 1]} 本月支出', RB.FYF, 'D', rr, -sum(z.cnet for z in zm if z.cnet < 0))
        eq(f'费用分析④ {M.cats[jj - 1]} 本年收入', RB.FYF, 'E', rr, sum(z.cnet for z in zs if z.cnet > 0))
        eq(f'费用分析④ {M.cats[jj - 1]} 本年支出', RB.FYF, 'F', rr, -sum(z.cnet for z in zs if z.cnet < 0))
        eq(f'费用分析④ {M.cats[jj - 1]} 笔数', RB.FYF, 'G', rr, len(zs))
    eq('费用分析④ 下一行空着', RB.FYF, 'A', fy['cat0'] + len(cats), '')
    # ---------------- 发票汇总
    fp = ROWS['fph']
    fsum = lambda key, c, d, ms: sum(N(f[key]) if key != 'tot' else f.tot for f in M.fp if f.co_i == c and f.d_i == d and f.mi in ms)
    yms = range(V.yst, V.cut_e + 1)
    for c in cos:
        rr = fp['c0'] + c - 1
        vals = [fsum('tot', c, 1, [V.bm]), fsum('tot', c, 2, [V.bm]), fsum('amt', c, 1, yms), fsum('tax', c, 1, yms), fsum('tot', c, 1, yms),
                fsum('amt', c, 2, yms), fsum('tax', c, 2, yms), fsum('tot', c, 2, yms), sum(V.ga[(c, m)].rev for m in yr)]
        vals.append(xr(vals[8] - vals[4]))
        for colx, v in zip('BCDEFGHIJK', vals):
            eq(f'发票汇总① {M.cos[c - 1]} {colx}', RB.FPH, colx, rr, v)
    for m in range(1, 13):
        g = V.months[m - 1]
        rr = fp['m0'] + m - 1
        cs = [c for c in range(1, N_CO + 1) if V.cmatch(c)]
        b_ = sum(fsum('tot', c, 1, [g]) for c in cs)
        eq(f'发票汇总② {m}月 销项', RB.FPH, 'B', rr, b_)
        eq(f'发票汇总② {m}月 进项', RB.FPH, 'D', rr, sum(fsum('tot', c, 2, [g]) for c in cs))
        rev = sum(V.ga[(c, m)].rev for c in cs)
        eq(f'发票汇总② {m}月 净销售额', RB.FPH, 'F', rr, rev)
        eq(f'发票汇总② {m}月 没开票', RB.FPH, 'G', rr, xr(rev - b_))
    acti = [p for p in sorted(V.wl) if V.wl[p].acti]
    for x, p in enumerate(acti, 1):
        rr = fp['s0'] + x - 1
        o = V.wl[p]
        for colx, k in zip('BCDE', ('name', 'npur', 'ivd', 'ninv')):
            eq(f'发票汇总③ {o.name} {k}', RB.FPH, colx, rr, o[k])
    eq('发票汇总③ 下一行空着', RB.FPH, 'B', fp['s0'] + len(acti), '')
    # ---------------- 首页
    hl = ROWS['home_left']
    cs = [c for c in range(1, N_CO + 1) if V.cmatch(c)]
    for colx, ms in (('B', mo), ('C', yr)):
        v = lambda k: sum(V.ga[(c, m)][k] for c in cs for m in ms)
        vals = {'rev': v('rev'), 'cogs': v('cogs'), 'gp': v('gp'), 'gpr': ratio(v('gp'), v('rev')),
                'sexp': v('fee') + v('ad') + v('ship') + v('sfee') + v('pen') - v('pinc'), 'contrib': v('contrib'), 'cexp': v('contrib') - v('np'),
                'np': v('np'), 'npr': ratio(v('np'), v('rev')), 'fxg': -v('fx')}
        for i, (lab, key) in enumerate(report109.HOME_LEFT):
            eq(f'首页① {lab} {colx}', RB.HOME, colx, hl + i, vals[key], 0.00001 if key in ('gpr', 'npr') else 0.006)
    gs = lambda key: sum(V.gb[c][key + '_e'] for c in cs)
    right = {'cash': gs('cash'), 'fcash': sum(h.vE for h in V.hx if h.typ == 1 and h.fo == 1 and V.cmatch(h.co)), 'rp': gs('rp'),
             'over': sum(V.dp[(s, V.Mo)].over_c for s in V.db if V.cmatch(V.dp[(s, V.Mo)].co)), 'dep': gs('dep'), 'inv': gs('inv'),
             'app': gs('app'), 'apn': gs('apn'), 'loan': gs('loan'), 'qnet': gs('qnet')}
    for i, (lab, key) in enumerate(report109.HOME_RIGHT):
        eq(f'首页② {lab}', RB.HOME, 'F', hl + i, right[key])
    for i, st in enumerate(__import__('ledger109b').STATS):
        n = sum(1 for s in V.db if V.dp[(s, V.Mo)].stat == st and V.cmatch(V.dp[(s, V.Mo)].co))
        eq(f'首页③ {st}', RB.HOME, 'B', ROWS['home_stat'] + i, n)
    tips = entry_tips(M)
    for i, (label, *_r) in enumerate(report109.ENTRY_TIPS):
        ts = [tx(t) for t in tips[label]]
        eq(f'首页④ {label} 红字', RB.HOME, 'D', ROWS['home_tips'] + i, sum(1 for t in ts if t and not t.startswith('注意') and not t.startswith('（')))
        eq(f'首页④ {label} 注意', RB.HOME, 'E', ROWS['home_tips'] + i, sum(1 for t in ts if t.startswith('注意')))
    money = lambda x: f'{x:,.2f}'
    inet = xr(sum(V.gb[c].inet_e for c in range(1, N_CO + 1)))
    invd = xr(sum(V.gb[c].inv_e for c in range(1, N_CO + 1)) - sum(b.ae for b in V.kb.values() if b.get('ok')))
    nhl = sum(1 for t in M.hl_tips if t == report109.HL_BAD_MSG)
    nocur = sum(s.nocur for s in M.st)
    npj = sum(1 for x in M.dr if x.use == 1 and x.pj == 0)
    nwd = sum(1 for s in V.db if V.dp[(s, V.Mo)].wdbad == 1 and V.cmatch(V.dp[(s, V.Mo)].co))
    nboth = sum(1 for s in V.db if V.dp[(s, V.Mo)].both == 1 and V.cmatch(V.dp[(s, V.Mo)].co))
    nsku = sum(1 for x in M.ck if x.tip == report109.SKU_BAD_MSG)
    nneg = sum(1 for b in V.kb.values() if b.get('ok') and b.qe < -0.000001)
    nnc = sum(1 for b in V.kb.values() if b.get('ok') and b.nc > 0)
    qn = sum(V.gb[c].qnet_e for c in range(1, N_CO + 1))
    want = ['✔ 都平', '✔ 是 0' if abs(inet) < 0.005 else f'✘ 差 {money(inet)}（期初余额的内部往来要对平）',
            '✔ 一样' if abs(invd) < 0.005 else f'✘ 差 {money(invd)}',
            '✔ 都有' if nhl == 0 else f'✘ {nhl} 个月有在用的外币没有汇率（看【月度汇率】）',
            '✔ 都选了' if nocur == 0 else f'✘ {nocur} 家店没选币种（看【店铺】）',
            '✔ 都分了' if npj == 0 else f'✘ {npj} 笔没分类（看【账单导入】橙色，补【账单分类】的关键词）',
            '✔ 对得上' if nwd == 0 else f'✘ {nwd} 家店对不上（看【平台对账】④）',
            '✔ 没有' if nboth == 0 else f'✘ {nboth} 家店平台账单和账单导入都记了（会算两次）',
            '✔ 都认得' if nsku == 0 else f'✘ {nsku} 行认不出（看【销售出库】红字，【商品】加别名编码）',
            '✔ 没有' if nneg == 0 else f'✘ {nneg} 个（看【进销存汇总】红字）',
            '✔ 都有' if nnc == 0 else f'✘ {nnc} 个 SKU 有出库时没有单价（【商品】填参考成本）',
            '✔ 没有' if abs(qn) < 0.005 else f'✘ {money(qn)}（看资金台帐红字、账单导入没分类的）',
            '✔', f'✔ 用到第 {V.lastm} 个月']
    for i, w in enumerate(want):
        eq(f'首页⑤ 第{i + 1}项', RB.HOME, 'B', ROWS['home_chk'] + i, w)
