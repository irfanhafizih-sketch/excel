"""Independent Python model of the A112 books, part 2: the report book. From the entry rows of tmodel112.Entry it adds up, by the rules,
what the report book's hidden sheets (列表, 月度底稿, 车辆底稿, 往来底稿, 人员底稿, 账户底稿, 提醒底稿, 对账底稿, 台账底稿, 货物底稿) and every
visible report should show for the month and range picked on 首页 (and the picks of 往来对账单, 车辆台账, 资金日记账)."""
import datetime as dt
from layout112 import *
from tmodel112 import rnd, ser, from_ser, isnum, N, T, eom, Row

C = CT


def edate(serial, months):
    d = from_ser(serial)
    y, m = d.year, d.month - 1 + months
    y += m // 12
    m = m % 12 + 1
    import calendar
    day = min(d.day, calendar.monthrange(y, m)[1])
    return ser(dt.date(y, m, day))


class Rep:
    def __init__(self, E, view=None):
        self.E = E
        v = view or {}
        self.view = v
        self.lb(v)
        self.md = {}
        for i in range(1, N_MON + 1):
            self.md[i] = self.month(i)
        self.alloc_months()
        self.cv = [self.vehicle(r) for r in E.cl]
        self.wl = [self.unit(r) for r in E.dw]
        self.counters()
        self.rd = [self.person(r) for r in E.ry]
        cnt = 0
        for x in self.rd:
            cnt += x.act
            x.cnt = cnt
        self.zjr_pick(v)
        self.zh = [self.account(a) for a in E.acc]
        self.tx_rows()
        self.dz_pick(v)
        self.tz_pick(v)
        self.goods()

    # ------------------------------------------------------------------ 列表
    def lb(self, v):
        E = self.E
        self.open = E.open
        self.last_m = max(1, E.last_m)
        self.last_date = E.last_date
        self.name = T(E.set_in.get('name')) or '宝航公司'
        lastd = from_ser(edate(E.open, self.last_m - 1))
        y = v.get('year')
        mo = v.get('month')
        self.Y = int(y) if y else lastd.year
        if mo:
            self.M = max(1, min(12, int(mo)))
        elif y:
            self.M = lastd.month if int(y) == lastd.year else 12
        else:
            self.M = lastd.month
        o = from_ser(E.open)
        self.ms = (self.Y - o.year) * 12 + self.M - o.month + 1        # 月末序
        self.m0 = max(0, (self.Y - o.year) * 12 + 0 - o.month + 1)      # 年初序
        self.y1 = max(1, self.m0 + 1)                                   # 年起序
        self.cur = self.ms if 1 <= self.ms <= N_MON else -1             # 本月序
        self.e = max(0, min(N_MON, self.ms))                            # 末序
        self.month_end = eom(self.Y, self.M)
        rg = (v.get('rng') or '').strip()
        self.rcode = 2 if rg == '本年' else 3 if rg == '开账以来' else 1
        if self.rcode == 1:
            self.s0 = self.ms if self.ms >= 1 else FAR
        elif self.rcode == 2:
            self.s0 = self.y1
        else:
            self.s0 = 1
        self.s1 = self.e                                                # 段止
        self.spre = max(0, min(self.s0, self.e + 1) - 1)                # 段前
        first = ser(dt.date(o.year, o.month, 1))
        self.sd0 = max(E.open, edate(first, min(self.s0, self.e + 1) - 1))   # 段起日
        self.sd1 = self.month_end                                      # 段止日
        self.e_dep = min(self.e, self.last_m)                           # 末序止
        if self.rcode == 1:
            self.seg_name = f'{self.Y}年{self.M}月'
        elif self.rcode == 2:
            self.seg_name = f'{self.Y}年1～{self.M}月'
        else:
            self.seg_name = f'开账以来（到{self.Y}年{self.M}月）'

    def bt(self, mi):
        return self.s0 <= mi <= self.s1

    def upto(self, mi, t):
        return 1 <= mi <= t

    # ------------------------------------------------------------------ 月度底稿
    def month(self, m):
        E = self.E
        x = Row(m=m, ok=1 if m <= self.last_m else 0)
        ly = [r for r in E.ly if r.mi == m]
        x.n_trip = len(ly)
        x.n_wt = sum(N(r.net) for r in ly)
        x.n_vol = sum(N(r.vol) for r in ly)
        x.t_rx = sum(r.fnet for r in ly if r.isin == 0)
        x.t_ri = sum(r.fnet for r in ly if r.isin == 1)
        tz = [r for r in E.tz if r.mi == m]
        x.t_disc = sum(r.amt for r in tz if r.typ == 1 and r.bk_u == B_YS)
        zj = [r for r in E.zj if r.mi == m]
        x.t_oi = sum(r.net for r in zj if r.eff == C['其他收入'] and r.bk_u == B_YS)
        x.t_xk = sum(r.amt for r in tz if r.typ == 5)
        x.t_ext = sum(r.eu for r in ly)
        x.t_comm = sum(r.cu for r in ly)
        gz = [r for r in E.gz if r.mi == m]
        x.t_gz = sum(N(r.total) for r in gz if r.bk == B_YS)
        if m > self.last_m:
            x.t_dep = 0
        else:
            x.t_dep = sum(N(c.mdep) for c in E.cl if c.ok == 1 and c.s1 <= m and c.end >= m) + \
                sum(c.adj for c in E.cl if c.ok == 1 and c.adjm == m)
        x.t_ftax = sum(r.ftax for r in ly)
        x.t_fee = -sum(r.net for r in zj if r.eff == C['费用'] and r.bk_u == B_YS)
        x.t_cd = sum(r.amt for r in tz if r.typ == 2 and r.bk_u == B_YS)
        x.t_disp = sum(c.gain for c in E.cl if c.ok == 1 and c.di == m)
        x.s_rv = sum(r.rv for r in E.xs if r.mi == m)
        x.s_mat = sum(r.mu for r in ly)
        x.s_disc = sum(r.amt for r in tz if r.typ == 1 and r.bk_u == B_SM)
        x.s_oi = sum(r.net for r in zj if r.eff == C['其他收入'] and r.bk_u == B_SM)
        x.s_buy = sum(r.cost for r in E.cg if r.mi == m)
        kc = [r for r in E.kc if r.mi == m]
        prev = E.stock0 if m == 1 else self.md[m - 1].s_stock
        x.s_stock = sum(r.amt for r in kc) if kc else prev
        x.s_cogs = x.s_buy + prev - x.s_stock
        x.s_tax = sum(N(r.tax) for r in E.xs if r.mi == m) + sum(r.mtax for r in ly)
        x.s_gz = sum(N(r.total) for r in gz if r.bk == B_SM)
        x.s_fee = -sum(r.net for r in zj if r.eff == C['费用'] and r.bk_u == B_SM)
        x.s_cd = sum(r.amt for r in tz if r.typ == 2 and r.bk_u == B_SM)
        x.p_oi = sum(r.net for r in zj if r.eff == C['其他收入'] and r.bk_u == B_GG)
        x.p_fee = -sum(r.net for r in zj if r.eff == C['费用'] and r.bk_u == B_GG)
        x.p_gz = sum(N(r.total) for r in gz if r.bk == B_GG)
        x.p_bad = sum(r.amt for r in tz if r.typ == 3)
        for g in range(1, N_VG + 1):
            fyg = sum(r.mamt for r in E.fy if r.s <= m < r.e and r.costf == 1 and r.grp == g) + \
                sum(r.last for r in E.fy if r.e == m and r.costf == 1 and r.grp == g)
            zjg = sum(-r.net for r in zj if r.eff == C['车辆费用'] and r.ded == 0 and r.grp == g)
            x[f'g{g}'] = fyg + zjg
        x.t_inc = x.t_rx + x.t_ri - x.t_disc + x.t_oi + x.t_xk
        x.t_cost = (x.t_ext + sum(x[f'g{g}'] for g in range(1, N_VG + 1)) + x.t_comm + x.t_gz + x.t_dep + x.t_ftax + x.t_fee
                    - x.t_cd - x.t_disp)
        x.t_pro = x.t_inc - x.t_cost
        x.s_inc = x.s_rv + x.s_mat - x.s_disc + x.s_oi
        x.s_cost = x.s_cogs + x.t_ri + x.s_tax + x.s_gz + x.s_fee - x.s_cd
        x.s_pro = x.s_inc - x.s_cost
        x.p_inc = x.p_oi
        x.p_cost = x.p_fee + x.p_gz + x.p_bad
        x.p_pro = x.p_inc - x.p_cost
        x.c_inc = x.t_inc + x.s_inc + x.p_inc - x.t_ri
        x.c_cost = x.t_cost + x.s_cost + x.p_cost - x.t_ri
        x.c_pro = x.c_inc - x.c_cost
        x.x_t = max(0, x.t_rx)
        x.x_s = max(0, x.s_rv + x.s_mat)
        return x

    def alloc_months(self):
        for m, x in self.md.items():
            tot = x.x_t + x.x_s
            if self.E.alloc != 2 or tot == 0:
                x.a_t = 0
                x.a_s = 0
            else:
                x.a_t = rnd(x.p_pro * x.x_t / tot)
                x.a_s = x.p_pro - x.a_t

    def md_at(self, k, m):
        return self.md[m][k] if 1 <= m <= N_MON else 0

    def md_sum(self, k, a, b):
        return sum(self.md[m][k] for m in range(max(1, a), min(N_MON, b) + 1))

    # ------------------------------------------------------------------ 车辆底稿
    def dcum(self, c, t):
        if c.fa == 0 or t < c.s1:
            return 0
        return N(c.mdep) * (min(c.end, t) - c.s1 + 1) + (c.adj if (c.adjm > 0 and c.adjm <= t) else 0)

    def amort(self, r, a, b):
        if r.costf != 1 or b < a or r.e < a or r.s > b:
            return 0
        return r.mamt * (min(r.e, b) - max(r.s, a) + 1) + ((r.last - r.mamt) if a <= r.e <= b else 0)

    def prepaid(self, r, t):
        if r.costf != 1 or r.s > t:
            return 0
        done = r.mamt * (min(r.e, t) - r.s + 1) + ((r.last - r.mamt) if r.e <= t else 0)
        return rnd(N(r.amt) - done)

    def vehicle(self, c):
        E = self.E
        j = c.j
        x = Row(j=j, ok=c.ok)
        x.main = 1 if (c.ok == 1 and c.kind_i == 1) else 0
        x.own = c.own_i
        x.no = '' if c.ok == 0 else ('' if c.no is None else str(c.no))
        x.drv = '' if c.ok == 0 else ('' if c.drv is None else str(c.drv))
        ly = [r for r in E.ly if r.v == j and self.bt(r.mi)]
        mn = x.main == 1
        x.n = len(ly) if mn else 0
        x.wt = sum(N(r.net) for r in ly) if mn else 0
        x.vol = sum(N(r.vol) for r in ly) if mn else 0
        x.rev = sum(r.fnet for r in ly) if mn else 0
        x.ext = sum(r.eu for r in ly) if mn else 0
        x.wage = (sum(r.cu for r in ly) + sum(N(g.total) for g in E.gz if g.v == j and g.bk == B_YS and self.bt(g.mi))) if mn else 0
        x.dc_a = self.dcum(c, min(self.s0 - 1, self.last_m))
        x.dc_b = self.dcum(c, min(self.s1, self.last_m))
        x.dep = max(0, x.dc_b - x.dc_a) if mn else 0
        tz = [r for r in E.tz if r.v == j and self.bt(r.mi)]
        x.adj = (sum(r.amt for r in tz if r.typ == 5) - sum(r.amt for r in tz if r.typ == 1 and r.bk_u == B_YS)
                 + sum(r.amt for r in tz if r.typ == 2 and r.bk_u == B_YS)) if mn else 0
        for g in range(1, N_VG + 1):
            x[f'g{g}'] = (sum(self.amort(r, self.s0, self.s1) for r in E.fy if r.v == j and r.grp == g)
                          + sum(-r.net for r in E.zj if r.eff == C['车辆费用'] and r.ded == 0 and r.v == j and r.grp == g
                                and self.bt(r.mi))) if mn else 0
        costs = x.ext + sum(x[f'g{g}'] for g in range(1, N_VG + 1)) + x.wage + x.dep
        x.costs = costs
        x.pro = x.rev - costs + x.adj
        x.act = 1 if (mn and (x.n != 0 or abs(x.rev) > 0.005 or abs(costs) > 0.005 or abs(x.adj) > 0.005)) else 0
        x.lo = 1 if (mn and x.own == 1) else 0
        x.le = 1 if (mn and x.own == 2 and x.act == 1) else 0
        inb = lambda t: 1 if (c.ok == 1 and c.fa == 1 and (c.acq < 1 or c.acq <= t) and c.di > t) else 0
        x.inb_y, x.inb_e = inb(self.m0), inb(self.e)
        x.cost = c.cost if c.ok == 1 else 0
        x.acc_y = 0 if x.inb_y == 0 else c.base + self.dcum(c, min(self.m0, self.last_m))
        x.acc_e = 0 if x.inb_e == 0 else c.base + self.dcum(c, min(self.e, self.last_m))
        x.nbv_y = 0 if x.inb_y == 0 else x.cost - x.acc_y
        x.nbv_e = 0 if x.inb_e == 0 else x.cost - x.acc_e
        x.isnew_e = x.cost if (c.isnew == 1 and c.acq <= self.e) else 0
        x.isnew_y = x.cost if (c.isnew == 1 and c.acq <= self.m0) else 0
        x.disp_e = c.damt if (c.ok == 1 and c.di <= self.e) else 0
        x.disp_y = c.damt if (c.ok == 1 and c.di <= self.m0) else 0
        return x

    # ------------------------------------------------------------------ 往来底稿
    def hsum(self, j, keep):
        """h of unit j from the ten sources, rows kept by keep(mi, du)"""
        E = self.E
        s = 0
        for r in E.ly:
            if r.p == j and keep(r.mi, r.du):
                s += (r.fnet + r.mu) if (r.ok == 1 and r.isin == 0) else 0
            if r.q == j and keep(r.mi, r.du):
                s += -r.eu
        for r in E.fy:
            if r.p == j and keep(r.mi, r.du):
                s += -N(r.amt) if (r.post == 1 and r.pay_i == 1) else 0
            if r.q == j and keep(r.mi, r.du):
                s += N(r.amt) if (r.post == 1 and r.own == 2 and r.ded_i == 1) else 0
        for r in E.cg:
            if r.p == j and keep(r.mi, r.du):
                s += -r.sa
            if r.fp_u == j and keep(r.mi, r.du):
                s += -r.fa
        for r in E.xs:
            if r.p == j and keep(r.mi, r.du):
                s += r.rv
        for r in E.zj:
            if r.su == j and keep(r.mi, r.du):
                s += -r.net
        for r in E.tz:
            if r.p == j and keep(r.mi, r.du):
                s += self.tz_dh(r)
            if r.q == j and keep(r.mi, r.du):
                s += r.amt if (r.ok == 1 and r.typ == 4) else 0
        return s

    @staticmethod
    def tz_dh(r):
        if r.ok == 0:
            return 0
        return {1: -r.amt, 2: r.amt, 3: -r.amt, 4: -r.amt, 5: r.amt, 6: 0}.get(max(1, r.typ), 0)

    def unit(self, u):
        E = self.E
        j = u.j
        x = Row(j=j, ok=u.ok, type=u.type_i)
        ok = u.ok == 1
        g = lambda val: val if ok else 0
        x.name = '' if not ok else ('' if u.name is None else str(u.name))
        x.contact = '' if not ok else ('' if u.contact is None else str(u.contact))
        x.h0 = (u.ar0 - u.ap0) if ok else 0
        x.he = rnd(x.h0 + self.hsum(j, lambda mi, du: self.upto(mi, self.e))) if ok else 0
        x.hy = rnd(x.h0 + self.hsum(j, lambda mi, du: self.upto(mi, self.m0))) if ok else 0
        od = lambda t: sum(-r.net for r in E.zj if r.eff == C['往来款'] and r.p == j and self.upto(r.mi, t))
        x.oe = rnd(u.o0 + od(self.e)) if ok else 0
        x.oy = rnd(u.o0 + od(self.m0)) if ok else 0
        bt = lambda r: self.bt(r.mi)
        x.p_fee = g(sum(r.fnet for r in E.ly if r.p == j and r.isin == 0 and r.ok == 1 and bt(r)))
        x.p_mat = g(sum(r.mu for r in E.ly if r.p == j and bt(r)))
        x.p_xs = g(sum(r.rv for r in E.xs if r.p == j and bt(r)))
        x.p_rec = g(sum(r.net for r in E.zj if r.su == j and r.eff < 3 and r.net > 0 and bt(r)))
        x.p_pay = g(-sum(r.net for r in E.zj if r.su == j and r.eff < 3 and r.net < 0 and bt(r)))
        x.p_ext = g(sum(r.eu for r in E.ly if r.q == j and bt(r)))
        x.p_fy = g(sum(N(r.amt) for r in E.fy if r.p == j and r.post == 1 and r.pay_i == 1 and bt(r)))
        hd = lambda r: N(r.amt) if (r.post == 1 and r.own == 2 and r.ded_i == 1) else 0
        zhs = lambda gg: sum(-r.net for r in E.zj if r.su == j and r.eff == C['车辆费用'] and (gg is None or r.grp == gg) and bt(r))
        x.p_dg1 = g(sum(hd(r) for r in E.fy if r.q == j and r.grp == 1 and bt(r)) + zhs(1))
        x.p_dg2 = g(sum(hd(r) for r in E.fy if r.q == j and r.grp == 2 and bt(r)) + zhs(2))
        x.p_ded = g(sum(hd(r) for r in E.fy if r.q == j and bt(r)) + zhs(None))
        x.p_xk = g(sum(r.amt for r in E.tz if r.p == j and r.typ == 5 and bt(r)))
        x.p_buy = g(sum(r.sa for r in E.cg if r.p == j and bt(r)) + sum(r.fa for r in E.cg if r.fp_u == j and bt(r)))
        x.p_disc = g(sum(r.amt for r in E.tz if r.p == j and r.typ == 1 and bt(r)))
        x.p_net = rnd(self.hsum(j, lambda mi, du: self.bt(mi))) if ok else 0
        x.p_dgo = x.p_ded - x.p_dg1 - x.p_dg2
        x.p_adj = rnd(x.p_net - (x.p_fee + x.p_mat + x.p_xs - x.p_rec + x.p_pay - x.p_ext - x.p_fy + x.p_ded + x.p_xk - x.p_buy
                                 - x.p_disc))
        x.hb = rnd(x.he - x.p_net)
        x.n_trip = g(sum(1 for r in E.ly if r.p == j and r.isin == 0 and bt(r)))
        x.n_wt = g(sum(N(r.net) for r in E.ly if r.p == j and r.isin == 0 and bt(r)))
        x.n_vol = g(sum(N(r.vol) for r in E.ly if r.p == j and r.isin == 0 and bt(r)))
        x.n_veh = g(sum(1 for c in E.cl if c.q == j and c.own_i == 2 and c.kind_i == 1 and c.ok == 1))
        up = lambda r: self.upto(r.mi, self.e)
        x.inv_o = g(sum(r.amt for r in E.fp if r.p == j and r.dir_i == 1 and up(r)))
        x.inv_i = g(sum(r.amt for r in E.fp if r.p == j and r.dir_i == 2 and up(r)))
        x.bill_o = g(sum((r.fnet + r.mu) for r in E.ly if r.p == j and r.ok == 1 and r.isin == 0 and up(r))
                     + sum(r.rv for r in E.xs if r.p == j and up(r)))
        x.bill_i = g(sum(N(r.amt) for r in E.fy if r.p == j and r.post == 1 and r.pay_i == 1 and up(r))
                     + sum(r.sa for r in E.cg if r.p == j and up(r)) + sum(r.fa for r in E.cg if r.fp_u == j and up(r))
                     + sum(r.eu for r in E.ly if r.q == j and up(r)))
        rs = [r.du for r in E.zj if r.su == j and r.eff < 3 and r.net > 0 and up(r)]
        ps = [r.du for r in E.zj if r.su == j and r.eff < 3 and r.net < 0 and up(r)]
        x.lastr = g(max(rs) if rs else 0)
        x.lastp = g(max(ps) if ps else 0)
        x.k_tax = g(sum(r.ftax + r.mtax for r in E.ly if r.p == j and bt(r)) + sum(N(r.tax) for r in E.xs if r.p == j and bt(r)))
        x.k_buy = g(sum(r.cost for r in E.cg if r.b == j and bt(r)))
        x.k_in = g(sum(r.fnet for r in E.ly if r.p == j and r.isin == 1 and bt(r)))
        x.k_comm = g(sum(r.cu for r in E.ly if r.p == j and r.isin == 0 and bt(r)))
        x.k_ext = g(sum(r.eu for r in E.ly if r.p == j and r.isin == 0 and bt(r)))
        x.s_tax = g(sum(r.mtax for r in E.ly if r.p == j and bt(r)) + sum(N(r.tax) for r in E.xs if r.p == j and bt(r)))
        act = (abs(x.hb) > 0.005 or abs(x.he) > 0.005 or abs(x.p_net) > 0.005 or x.p_rec != 0 or x.p_pay != 0 or x.n_trip > 0
               or x.p_fee != 0 or x.p_ext != 0)
        x.lr = 1 if (ok and x.type == 1 and act) else 0
        x.lp = 1 if (ok and x.type != 1 and act) else 0
        x.lx = 1 if (ok and (x.type == 3 or x.n_veh > 0) and (act or x.n_veh > 0)) else 0
        x.lk = 1 if (ok and (x.n_trip > 0 or x.p_fee != 0 or x.p_mat != 0 or x.p_xs != 0 or x.p_rec != 0 or x.k_in != 0
                             or x.k_buy != 0 or (x.type == 1 and abs(x.he) > 0.005))) else 0
        x.ls = 1 if (ok and (x.p_xs != 0 or x.p_mat != 0 or x.k_buy != 0 or x.k_in != 0)) else 0
        return x

    def counters(self):
        for a, b in (('cr', 'lr'), ('cp', 'lp'), ('cx', 'lx'), ('ck', 'lk'), ('cs2', 'ls')):
            n = 0
            for x in self.wl:
                n += x[b]
                x[a] = n
        n = 0
        for x in self.cv:
            n += x.lo
            x.co = n
        n = 0
        for x in self.cv:
            n += x.le
            x.ce = n
        n = 0
        for x in self.cv:
            n += x.main
            x.cm = n
        nos = [x.no for x in self.cv if x.main == 1]
        for i, x in enumerate(self.cv):
            x.lst = nos[i] if i < len(nos) else ''

    # ------------------------------------------------------------------ 人员底稿
    def person(self, p):
        E = self.E
        j = p.j
        ok = p.ok == 1
        g = lambda v: v if ok else 0
        x = Row(j=j, ok=p.ok, post=p.post_i, bk=p.bk_i)
        x.name = '' if not ok else ('' if p.name is None else str(p.name))
        x.veh = '' if not ok else ('' if p.veh is None else str(p.veh))
        bsum = lambda t: (p.b0 + sum(-r.net for r in E.zj if r.eff == C['司机往来'] and r.d == j and self.upto(r.mi, t))
                          + sum(-N(r.amt) for r in E.fy if r.d == j and r.post == 1 and r.pay_i == 2 and self.upto(r.mi, t))
                          - sum(r.amt for r in E.tz if r.d == j and r.typ == 6 and self.upto(r.mi, t)))
        wsum = lambda t: (p.w0 + sum(r.cu for r in E.ly if r.d == j and self.upto(r.mi, t))
                          + sum(N(r.total) for r in E.gz if r.d == j and self.upto(r.mi, t))
                          + sum(r.net for r in E.zj if r.eff == C['发工资'] and r.d == j and self.upto(r.mi, t))
                          - sum(r.amt for r in E.tz if r.d == j and r.typ == 6 and self.upto(r.mi, t)))
        x.be, x.by = g(rnd(bsum(self.e))), g(rnd(bsum(self.m0)))
        x.we, x.wy = g(rnd(wsum(self.e))), g(rnd(wsum(self.m0)))
        bt = lambda r: self.bt(r.mi)
        x.n = g(sum(1 for r in E.ly if r.d == j and r.own == 1 and bt(r)))
        x.wt = g(sum(N(r.net) for r in E.ly if r.d == j and r.own == 1 and bt(r)))
        x.vol = g(sum(N(r.vol) for r in E.ly if r.d == j and r.own == 1 and bt(r)))
        x.comm = g(sum(r.cu for r in E.ly if r.d == j and bt(r)))
        x.gz = g(sum(N(r.total) for r in E.gz if r.d == j and bt(r)))
        x.paid = g(-sum(r.net for r in E.zj if r.eff == C['发工资'] and r.d == j and bt(r)))
        x.dk = g(sum(r.amt for r in E.tz if r.d == j and r.typ == 6 and bt(r)))
        bd = [(-r.net) for r in E.zj if r.eff == C['司机往来'] and r.d == j and bt(r)]
        x.give = g(sum(v for v in bd if v > 0))
        x.back = g(-sum(v for v in bd if v < 0))
        x.spend = g(sum(N(r.amt) for r in E.fy if r.d == j and r.post == 1 and r.pay_i == 2 and bt(r)))
        x.gross = x.comm + x.gz
        x.bb = rnd(x.be - (x.give - x.back - x.spend - x.dk))
        x.wb = rnd(x.we - (x.gross - x.paid - x.dk))
        st = '' if p.state is None else str(p.state)
        x.act = 1 if (ok and (st != '离职' or abs(x.be) > 0.005 or abs(x.we) > 0.005 or x.n > 0 or abs(x.gross) > 0.005
                              or abs(x.paid) > 0.005 or abs(x.give) > 0.005)) else 0
        return x

    # ------------------------------------------------------------------ 账户底稿、资金日记账的选择
    def zjr_pick(self, v):
        E = self.E
        a, c, d0, d1 = v.get('zjr', (None, None, None, None))
        self.j_acc = T(a)
        names = [('' if x.name is None else str(x.name)) for x in E.acc]
        self.j_acc_i = 0 if self.j_acc == '' else (E.match(self.j_acc, names) or -1)
        self.j_cat = T(c)
        cn = [('' if x.name is None else str(x.name)) for x in E.cat]
        self.j_cat_i = 0 if self.j_cat == '' else (E.match(self.j_cat, cn) or -1)
        self.j_d0 = int(ser(d0)) if d0 else self.sd0
        self.j_d1 = int(ser(d1)) if d1 else self.sd1

    def account(self, a):
        E = self.E
        j = a.j
        x = Row(j=j, ok=a.accok, type=a.acctype)
        ok = a.accok == 1
        x.name = '' if not ok else ('' if a.name is None else str(a.name))
        x.open = N(a.open) if ok else 0
        bal = lambda keep: (sum(r.net for r in E.zj if r.acc_i == j and keep(r))
                            - sum(r.net for r in E.zj if r.peer_i == j and r.eff == C['内部转账'] and keep(r)))
        x.be = rnd(x.open + bal(lambda r: r.mi <= self.e)) if ok else 0
        x.by = rnd(x.open + bal(lambda r: r.mi <= self.m0)) if ok else 0
        x.d0 = rnd(x.open + bal(lambda r: r.du < self.j_d0)) if ok else 0
        inr = lambda r: self.j_d0 <= r.du <= self.j_d1
        x.din = (sum(r.net for r in E.zj if r.acc_i == j and r.net > 0 and inr(r))
                 - sum(r.net for r in E.zj if r.peer_i == j and r.eff == C['内部转账'] and r.net < 0 and inr(r))) if ok else 0
        x.dout = (-sum(r.net for r in E.zj if r.acc_i == j and r.net < 0 and inr(r))
                  + sum(r.net for r in E.zj if r.peer_i == j and r.eff == C['内部转账'] and r.net > 0 and inr(r))) if ok else 0
        x.d1 = rnd(x.d0 + x.din - x.dout)
        return x

    # ------------------------------------------------------------------ 提醒底稿
    def tx_rows(self):
        E = self.E
        rows = []
        for c in E.cl:
            for i, (k, lab) in enumerate(DUE_ITEMS):
                due = c.e[i] if c.ok == 1 else 0
                rows.append(Row(kind=1, j=c.j, item=lab, due=due, name=('' if due == 0 else ('' if c.no is None else str(c.no)))))
        for p in E.ry:
            st = '' if p.state is None else str(p.state)
            for i, lab in enumerate(['驾驶证', '从业资格证']):
                due = (p.e1, p.e2)[i] if (p.ok == 1 and st != '离职') else 0
                rows.append(Row(kind=2, j=p.j, item=lab, due=due, name=('' if due == 0 else ('' if p.name is None else str(p.name)))))
        for k, x in enumerate(rows, 1):
            x.days = '' if x.due == 0 else x.due - E.remind
            x.flag = 0 if x.due == 0 else (1 if x.due - E.remind <= E.days else 0)
            x.key = x.due * 10000 + k if x.flag == 1 else 0
        self.tx = rows

    # ------------------------------------------------------------------ 往来对账单
    def dz_pick(self, v):
        E = self.E
        u, d0, d1 = v.get('dz', (None, None, None))
        if T(u) == '':
            first = next((x.name for x in self.wl if x.cr == 1), None)
            if first is None:
                first = next((x.name for x in self.wl if x.cp == 1), '')
            self.dz_unit = first
        else:
            self.dz_unit = T(u)
        names = [x.name for x in self.wl]
        self.dz_j = 0 if self.dz_unit == '' else E.match(self.dz_unit, names)
        self.dz_d0 = int(ser(d0)) if d0 else self.sd0
        self.dz_d1 = int(ser(d1)) if d1 else self.sd1
        j = self.dz_j
        inr = lambda du: self.dz_d0 <= du <= self.dz_d1
        keys = []
        for r in E.ly:
            if r.sk > 0 and r.p == j and inr(r.du):
                keys.append((r.sk, 'ly', r.j, r.fnet + r.mu if (r.ok == 1 and r.isin == 0) else 0))
            if r.ske > 0 and r.q == j and inr(r.du):
                keys.append((r.ske, 'lye', r.j, -r.eu))
        for r in E.fy:
            if r.sk > 0 and r.p == j and inr(r.du):
                keys.append((r.sk, 'fy', r.j, -N(r.amt) if (r.post == 1 and r.pay_i == 1) else 0))
            if r.skd > 0 and r.q == j and inr(r.du):
                keys.append((r.skd, 'fyd', r.j, N(r.amt) if (r.post == 1 and r.own == 2 and r.ded_i == 1) else 0))
        for r in E.cg:
            if r.sk > 0 and r.p == j and inr(r.du):
                keys.append((r.sk, 'cg', r.j, -r.sa))
            if r.fsk > 0 and r.fp_u == j and inr(r.du):
                keys.append((r.fsk, 'cgf', r.j, -r.fa))
        for r in E.xs:
            if r.sk > 0 and r.p == j and inr(r.du):
                keys.append((r.sk, 'xs', r.j, r.rv))
        for r in E.tz:
            if r.sk > 0 and r.p == j and inr(r.du):
                keys.append((r.sk, 'tz', r.j, self.tz_dh(r)))
            if r.qsk > 0 and r.q == j and inr(r.du):
                keys.append((r.qsk, 'tzq', r.j, r.amt if (r.ok == 1 and r.typ == 4) else 0))
        for r in E.zj:
            if r.sk > 0 and r.su == j and inr(r.du):
                keys.append((r.sk, 'zj', r.j, -r.net))
        keys.sort()
        self.dz_list = keys
        if j == 0:
            self.dz_open = 0
            self.dz_end = 0
        else:
            h0 = self.wl[j - 1].h0
            self.dz_open = rnd(h0 + self.hsum(j, lambda mi, du: du < self.dz_d0))
            self.dz_end = rnd(h0 + self.hsum(j, lambda mi, du: du < self.dz_d0) + self.hsum(j, lambda mi, du: inr(du)))

    # ------------------------------------------------------------------ 车辆台账
    def tz_pick(self, v):
        E = self.E
        no, d0, d1 = v.get('tz', (None, None, None))
        self.t_no = T(no) if T(no) != '' else next((x.lst for x in self.cv[:1]), '')
        nos = [x.no for x in self.cv]
        self.t_j = E.match(self.t_no, nos) if self.t_no != '' else 0
        self.t_d0 = int(ser(d0)) if d0 else self.sd0
        self.t_d1 = int(ser(d1)) if d1 else self.sd1
        o = from_ser(E.open)
        mon = lambda s: (from_ser(s).year - o.year) * 12 + from_ser(s).month - o.month + 1
        self.t_m0 = max(1, mon(self.t_d0))
        self.t_m1 = min(N_MON, mon(self.t_d1))
        j = self.t_j
        inr = lambda du: self.t_d0 <= du <= self.t_d1
        keys = []
        if j > 0:
            for r in E.ly:
                if r.vk > 0 and r.v == j and inr(r.du):
                    keys.append((r.vk, 'ly', r.j))
            for r in E.fy:
                if r.vk > 0 and r.v == j and inr(r.du):
                    keys.append((r.vk, 'fy', r.j))
            for r in E.zj:
                if r.vk > 0 and r.v == j and inr(r.du):
                    keys.append((r.vk, 'zj', r.j))
            for r in E.gz:
                if r.vk > 0 and r.v == j and inr(r.vk // 100000):
                    keys.append((r.vk, 'gz', r.j))
            for r in E.tz:
                if r.vk > 0 and r.v == j and inr(r.du):
                    keys.append((r.vk, 'tz', r.j))
        keys.sort()
        self.t_list = keys

    # ------------------------------------------------------------------ 货物底稿
    def goods(self):
        E = self.E
        sold, seen = [], set()
        for r in E.xs:
            gk = T(r.goods) if r.ok == 1 else ''
            if gk and gk.lower() not in seen:
                seen.add(gk.lower())
                sold.append(gk)
        bought = []
        seen2 = set()
        for r in E.cg:
            gk = T(r.goods) if r.ok == 1 else ''
            if gk and gk.lower() not in seen and gk.lower() not in seen2:
                seen2.add(gk.lower())
                bought.append(gk)
        self.hw = (sold + bought)[:40 if not SMALL else 10]
