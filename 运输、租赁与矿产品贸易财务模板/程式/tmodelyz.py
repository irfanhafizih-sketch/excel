"""Independent Python model of the books for the tests: works out from the fake ledger (tdatayz) what every report should show, by the
business rules (not by copying the formulas). A row counts when its expected 问题提示 is empty or 注意 (the tips themselves are checked
against the entry book separately); 资金台帐 rows that are red but have a date, an account and one amount still count in the account
(分类算待查)."""
import datetime as dt
import math
from layoutyz import *
from presetsyz import CATEGORIES

D = dt.date


def rnd(x, n=2):
    """Excel / LibreOffice ROUND: 15 significant digits first, then half away from zero"""
    if x == 0:
        return 0.0
    x = float(f'{x:.15g}')
    q = 10 ** n
    return math.floor(abs(x) * q + 0.5) / q * (1 if x > 0 else -1)


def red(tip):
    return bool(tip) and not tip.startswith('注意') and not tip.startswith('（')


def okrow(x):
    return not x.get('tip') or x['tip'].startswith('注意')


GS_CODE = {}
for k_, v_ in GS_NAMES.items():
    GS_CODE[v_] = k_
    for a in GS_ALIAS.get(k_, []):
        GS_CODE[a] = k_
NAT_CODE = {n: i + 1 for i, n in enumerate(NATURES)}


class Model:
    def __init__(self, d, year=None, month=None, alloc=1, ratios=None, dz=None, mx=None):
        self.d = d
        self.open = d['set']['open']
        self.alloc = alloc
        self.ratios = ratios or d.get('ratios') or [0, 0, 0, 0]
        self.bkn = list(BK_DEFAULT)
        self._master()
        self._rows()
        self.last_date = self._last_date()
        self.last_m = min(N_MON, max(1, self.mon(self.last_date)))
        y = year if year else self.last_date.year
        if month:
            mo = min(12, max(1, month))
        else:
            mo = self.last_date.month if y == self.last_date.year else 12
        self.y, self.mo = y, mo
        self.ms = (y - self.open.year) * 12 + mo - self.open.month + 1     # 月序
        self.m0 = self.ms - mo + 1                                         # 年初月序
        self.cur = self.ms if 1 <= self.ms <= N_MON else -1                # 本月序
        self.e = max(0, min(N_MON, self.ms))                               # 末序
        self.b = max(0, min(N_MON, self.ms - 1))                           # 月初序
        self.s = max(0, min(N_MON, self.m0 - 1))                           # 初序
        self.y1 = max(1, self.m0)                                          # 年起序
        self.month_end = D(y, mo, 1).replace(day=28) + dt.timedelta(days=4)
        self.month_end = self.month_end - dt.timedelta(days=self.month_end.day)
        self.year_start = D(y, 1, 1)
        self._inventory()
        self._assets()
        self._pl()
        self.dz = dz
        self.mx = mx

    # ------------------------------------------------------------------ helpers
    def mon(self, x):
        return (x.year - self.open.year) * 12 + x.month - self.open.month + 1

    def ym(self, i):
        return self.m0 + i - 1

    def _last_date(self):
        ds = [self.open]
        for x in self.sr + self.xs + self.cg + self.tz:
            if x['ok']:
                ds.append(x['date'])
        for x in self.pd:
            if x['ok']:
                ds.append(x['date'])
        for x in self.zj:
            if x['cnt']:
                ds.append(x['date'])
        for x in self.fy:
            if x['ok'] and not x['ispre']:
                ds.append(x['date'])
        for x in self.pj:
            if x['ok']:
                if x['mg'] > 0:
                    ds.append(x['got'])
                if x['out'] and x['mo'] > 0:
                    ds.append(x['out_d'])
        return max(ds)

    # ------------------------------------------------------------------ master data
    def _master(self):
        d = self.d
        self.units = []
        seen = set()
        for x in d['dw']:
            ok = okrow(x) and x['name'] not in seen
            seen.add(x['name'])
            t = DW_TYPES.index(x['type']) + 1 if x.get('type') in DW_TYPES else 0
            self.units.append(dict(name=x['name'], t=t, ok=ok, days=x.get('days') if x.get('days') is not None else 30,
                                   h0=(x.get('ar0') or 0) - (x.get('ap0') or 0), o0=x.get('o0') or 0, ar0=x.get('ar0') or 0))
        self.uidx = {}
        for i, u in enumerate(self.units, 1):
            if u['ok'] and u['name'] not in self.uidx:
                self.uidx[u['name']] = i
        self.cats = {}
        for i, c in enumerate(CATEGORIES, 1):
            name, typ, gs, nat, bk, note_ = c
            ct = CT[typ]
            g = GS_CODE.get(gs, 0) if ct in (CT['费用'], CT['其他收入']) else 0
            n = (NAT_CODE.get(nat, N_NAT) if g == 1 else 0) if ct == CT['费用'] else 0
            if ct == CT['费用'] and g == 1:
                lf = nat_leaf(n)
            elif g in GS_LEAF and ((ct == CT['费用'] and g in GS_EXP) or (ct == CT['其他收入'] and g in GS_INC)):
                lf = GS_LEAF[g]
            else:
                lf = 0
            cb = self.bk_code(bk) if ct in (CT['费用'], CT['其他收入']) else 0
            self.cats[name] = dict(i=i, ct=ct, gs=g, nat=n, lf=lf, bk=cb, name=name)
        self.projects = []
        seen = set()
        for i, x in enumerate(d['xm'], 1):
            ok = okrow(x) and x['name'] not in seen
            seen.add(x['name'])
            self.projects.append(dict(i=i, name=x['name'], ok=ok, bk=self.bk_code(x.get('bk')), cust=x.get('cust'), unit=x.get('unit') or '',
                                      price=x.get('price'), state=x.get('state') or '进行中', cont=x.get('cont') or 0))
        self.pidx = {p['name']: p['i'] for p in self.projects if p['ok']}
        self.items = []
        for i, x in enumerate(d['ml'], 1):
            self.items.append(dict(i=i, name=x['name'], code=x.get('code'), ok=okrow(x), unit=x.get('unit') or '吨', q0=x.get('q0') or 0,
                                   a0=x.get('a0') or 0, ref=x.get('ref') or 0))
        self.iidx = {}
        for it in self.items:
            if it['ok']:
                self.iidx.setdefault(it['name'], it['i'])
                if it['code']:
                    self.iidx.setdefault(it['code'], it['i'])
        self.accounts = [dict(i=i, name=a[0], t=ACC_TYPES.index(a[1]) + 1 if a[1] in ACC_TYPES else 1, open=a[2] or 0)
                         for i, a in enumerate(self.d['accounts'], 1)]
        self.aidx = {a['name']: a['i'] for a in self.accounts}
        self.vehicles = []
        for i, x in enumerate(d['cl'], 1):
            self.vehicles.append(self._asset(i, x))
        self.vidx = {}
        for v in self.vehicles:
            if v['ok']:
                self.vidx.setdefault(v['no'], v['i'])

    def bk_code(self, x):
        if not x:
            return 0
        if x == PUB_NAME:
            return PUB
        if x in self.bkn:
            return self.bkn.index(x) + 1
        return -1

    def _asset(self, i, x):
        ok = okrow(x) and x.get('tip') != '（开账前已处置，不计）'
        kind = x.get('kind')
        bk = self.bk_code(x['bk']) if x.get('bk') else CL_KIND_BK.get(kind, 0)
        cost = x.get('cost') or 0
        fa = cost > 0
        a = dict(i=i, no=x.get('no'), name=x.get('name') or '', kind=kind or '', bk=bk, own=x.get('own') or '自有', drv=x.get('drv') or '',
                 ok=ok, fa=fa, cost=cost, damt=x.get('damt') or 0)
        a['di'] = self.mon(x['disp']) if x.get('disp') else FAR
        if not (ok and fa):
            a.update(acq=0, s1=FAR, mdep=0, base=0, n=0, last=0, adj=0, end=0, adjm=0, isnew=0, cap=0)
        else:
            rate = x.get('salv', 0.05)
            months = x.get('months') or CL_MONTHS.get(kind, 60)
            acq = self.mon(x['buy'])
            cap = max(0, rnd(cost * (1 - rate)))
            mdep = rnd(cap / months)
            if acq >= 1:
                base = 0
            elif x.get('pre') is not None:
                base = min(cap, x['pre'])
            else:
                base = min(cap, min(max(0, -acq), months) * mdep)
            s1 = max(acq + 1, 1)
            n = max(0, math.ceil(rnd((cap - base) / mdep, 6) - 0.01)) if mdep > 0 else 0
            last = s1 + n - 1 if n else 0
            adj = rnd(cap - base - mdep * n) if n else 0
            end = min(last, a['di']) if n else 0
            adjm = last if n and last <= a['di'] else 0
            a.update(acq=acq, s1=s1, mdep=mdep, base=base, n=n, last=last, adj=adj, end=end, adjm=adjm, isnew=1 if acq >= 1 else 0, cap=cap)
        a['gain'] = 0
        if ok and 1 <= a['di'] <= N_MON:
            a['gain'] = rnd(a['damt'] - ((cost - self._cum_after(a, a['di'], cap=False) - a['base']) if fa else 0))
        return a

    def _cum_after(self, a, M, cap=True):
        """开账以后提到第 M 个月的折旧（cap: M 不超过最后记录那个月）"""
        if not (a['ok'] and a['fa']):
            return 0
        if cap:
            M = min(M, self.last_m)
        k = max(0, min(a['end'], M) - a['s1'] + 1)
        return a['mdep'] * k + (a['adj'] if 0 < a['adjm'] <= M else 0)

    def dep_month(self, a, m):
        if not (a['ok'] and a['fa']) or m > self.last_m:
            return 0
        v = a['mdep'] if a['s1'] <= m <= a['end'] else 0
        if a['adjm'] == m:
            v += a['adj']
        return v

    # ------------------------------------------------------------------ rows
    def _rows(self):
        d = self.d
        self.sr = []
        for i, x in enumerate(d['sr'], 1):
            r = dict(i=i, date=x['date'], ok=okrow(x) and x['date'] >= self.open, tip=x['tip'])
            pname = x.get('proj')
            xi = self.pidx.get(pname, 0) if pname else 0
            r['x'] = xi
            bk = self.projects[xi - 1]['bk'] if xi else self.bk_code(x.get('bk'))
            r['bk'] = bk
            inner = x.get('inner')
            r['isin'] = 1 if inner else 0
            ix = self.pidx.get(inner, 0) if inner else 0
            r['ix'] = ix
            r['ib'] = (self.projects[ix - 1]['bk'] if ix else self.bk_code(inner)) if inner else 0
            party = x.get('party')
            if party is None and not inner and xi:
                party = self.projects[xi - 1]['cust']
            r['party'] = party
            r['p'] = self.uidx.get(party, 0) if party else 0
            veh = x.get('veh')
            r['v'] = self.vidx.get(veh, 0) if veh else 0
            price = x.get('price')
            if price is None and xi:
                price = self.projects[xi - 1]['price']
            r['price'] = price
            qty = x.get('qty')
            r['qty'] = qty
            if x.get('amt') is not None:
                r['amt'] = x['amt']
            elif qty is not None and price is not None:
                r['amt'] = rnd(qty * price)
            else:
                r['amt'] = None
            r['unit'] = x.get('unit') if x.get('unit') is not None else (self.projects[xi - 1]['unit'] if xi else '')
            r['m'] = self.mon(x['date']) if r['ok'] else 0
            r['memo'] = x.get('memo', '')
            r['no'] = x.get('no', '')
            r['pname'] = pname or ''
            self.sr.append(r)
        self.xs = []
        for i, x in enumerate(d['xs'], 1):
            r = dict(i=i, date=x['date'], ok=okrow(x), tip=x['tip'])
            pname = x.get('proj')
            xi = self.pidx.get(pname, 0) if pname else 0
            r['x'] = xi
            r['bk'] = self.projects[xi - 1]['bk'] if xi else (self.bk_code(x['bk']) if x.get('bk') else N_BK)
            r['party'] = x.get('party')
            r['p'] = self.uidx.get(x.get('party'), 0)
            r['j'] = self.iidx.get(x.get('item'), 0)
            r['qty'] = x['qty']
            r['price'] = x.get('price')
            r['amt'] = x['amt'] if x.get('amt') is not None else rnd(x['qty'] * x['price'])
            r['fee'] = x.get('fee') or 0
            r['fp'] = self.uidx.get(x.get('fpay'), 0) if x.get('fpay') else 0
            r['m'] = self.mon(x['date']) if r['ok'] else 0
            r['item'] = x.get('item')
            r['memo'] = x.get('memo', '')
            r['no'] = x.get('no', '')
            self.xs.append(r)
        self.cg = []
        for i, x in enumerate(d['cg'], 1):
            r = dict(i=i, date=x['date'], ok=okrow(x), tip=x['tip'])
            r['p'] = self.uidx.get(x.get('party'), 0)
            r['party'] = x.get('party')
            r['j'] = self.iidx.get(x.get('item'), 0)
            r['qty'] = x['qty']
            r['price'] = x.get('price')
            r['amt'] = x['amt'] if x.get('amt') is not None else rnd(x['qty'] * x['price'])
            r['fee'] = x.get('fee') or 0
            r['fp'] = self.uidx.get(x['fpay'], 0) if x.get('fpay') else r['p']
            r['m'] = self.mon(x['date']) if r['ok'] else 0
            r['item'] = x.get('item')
            r['memo'] = x.get('memo', '')
            r['no'] = x.get('no', '')
            self.cg.append(r)
        self.pd = []
        for i, x in enumerate(d['pd'], 1):
            r = dict(i=i, date=x['date'], ok=okrow(x), j=self.iidx.get(x.get('item'), 0), count=x['count'])
            r['m'] = self.mon(x['date']) if r['ok'] else 0
            self.pd.append(r)
        self.zj = []
        for i, x in enumerate(d['zj'], 1):
            r = dict(i=i, date=x['date'], tip=x['tip'], memo=x.get('memo', ''))
            acct = x.get('acct')
            a = self.aidx.get(acct, 0) if acct else 1
            inc, out = x.get('inc'), x.get('out')
            one = (bool(inc) != bool(out))
            r['cnt'] = bool(x['date'] >= self.open and a > 0 and one)
            r['a'] = a
            r['net'] = rnd((inc or 0) - (out or 0)) if r['cnt'] else 0
            r['m'] = self.mon(x['date']) if r['cnt'] else 0
            cls = r['cnt'] and not red(x['tip'])
            cat = x.get('cat')
            party = x.get('party')
            p = self.uidx.get(party, 0) if party else 0
            if cat is None:
                if x.get('peer'):
                    cat = '内部转账'
                elif x.get('bill'):
                    cat = '承兑汇票到账' if (inc or 0) > 0 else '承兑汇票兑付'
                elif x.get('asset'):
                    cat = '买卖车辆设备'
                elif p:
                    t = self.units[p - 1]['t']
                    cat = {1: '收运费', 2: '付货款', 3: '收运费' if (inc or 0) > 0 else '付货款', 4: '发工资', 5: '押金保证金',
                           6: '押金保证金'}[t]
            c = self.cats.get(cat)
            r['cat'] = cat
            r['ct'] = c['ct'] if (c and cls) else 0
            r['c'] = c
            r['p'] = p
            r['party'] = party
            pname = x.get('proj')
            xi = self.pidx.get(pname, 0) if pname else 0
            r['x'] = xi
            veh = x.get('veh')
            r['v'] = self.vidx.get(veh, 0) if veh else 0
            r['peer'] = self.aidx.get(x.get('peer'), 0) if x.get('peer') else 0
            r['bill'] = x.get('bill')
            r['asset'] = self.vidx.get(x.get('asset'), 0) if x.get('asset') else 0
            r['bk'] = 0
            r['lf'] = 0
            r['amt'] = 0
            if r['ct'] in (CT['费用'], CT['其他收入']):
                if xi:
                    bk = self.projects[xi - 1]['bk']
                elif x.get('bk'):
                    bk = self.bk_code(x['bk'])
                elif r['v']:
                    bk = self.vehicles[r['v'] - 1]['bk']
                elif c['bk'] > 0:
                    bk = c['bk']
                else:
                    bk = PUB
                r['bk'] = bk
                r['lf'] = c['lf']
                r['amt'] = -r['net'] if (r['ct'] == CT['费用'] or c['gs'] == 5) else r['net']
            r['pend'] = r['cnt'] and not cls
            self.zj.append(r)
        self.fy = []
        for i, x in enumerate(d['fy'], 1):
            r = dict(i=i, date=x['date'], ok=okrow(x), tip=x['tip'], memo=x.get('memo', ''))
            r['ispre'] = 1 if x.get('pre') == '是' else 0
            c = self.cats.get(x.get('cat'))
            r['c'] = c
            r['cat'] = x.get('cat')
            r['p'] = self.uidx.get(x.get('party'), 0) if x.get('party') else 0
            pname = x.get('proj')
            xi = self.pidx.get(pname, 0) if pname else 0
            r['x'] = xi
            r['v'] = self.vidx.get(x.get('veh'), 0) if x.get('veh') else 0
            r['rm'] = 0 if r['ispre'] else self.mon(x['date'])
            n = int(x.get('months') or 1)
            r['n'] = n
            r['s'] = self.mon(x['start']) if x.get('start') else (1 if r['ispre'] else r['rm'])
            r['e'] = r['s'] + n - 1
            if r['ok']:
                if xi:
                    bk = self.projects[xi - 1]['bk']
                elif x.get('bk'):
                    bk = self.bk_code(x['bk'])
                elif r['v']:
                    bk = self.vehicles[r['v'] - 1]['bk']
                elif c['bk'] > 0:
                    bk = c['bk']
                else:
                    bk = PUB
                r['bk'] = bk
                r['lf'] = c['lf']
                r['tot'] = rnd(x['amt'])
                r['mamt'] = rnd(r['tot'] / n)
                r['lamt'] = r['tot'] - r['mamt'] * (n - 1)
            else:
                r.update(bk=0, lf=0, tot=0, mamt=0, lamt=0)
            r['m'] = r['rm'] if r['ok'] else 0
            self.fy.append(r)
        self.tz = []
        for i, x in enumerate(d['tz'], 1):
            r = dict(i=i, date=x['date'], ok=okrow(x), tip=x['tip'], memo=x.get('memo', ''))
            t = TZ_TYPES.index(x['type']) + 1
            r['t'] = t
            r['type'] = x['type']
            r['p'] = self.uidx.get(x['party'], 0)
            r['party'] = x['party']
            r['q'] = self.uidx.get(x.get('peer'), 0) if x.get('peer') else 0
            pname = x.get('proj')
            xi = self.pidx.get(pname, 0) if pname else 0
            r['x'] = xi
            amt = x['amt']
            r['amt'] = amt
            if t == 4:
                bk = 0
            elif xi:
                bk = self.projects[xi - 1]['bk']
            elif x.get('bk'):
                bk = self.bk_code(x['bk'])
            else:
                bk = PUB if t == 3 else 0
            r['bk'] = bk
            r['dh'] = {1: -amt, 2: amt, 3: -amt, 4: -amt}[t] if r['ok'] else 0
            r['dq'] = amt if (r['ok'] and t == 4) else 0
            r['lf'] = {1: LF['rx'], 2: nat_leaf(9), 3: LF['o4']}.get(t, 0)
            r['kamt'] = {1: -amt, 2: -amt, 3: amt}.get(t, 0) if r['ok'] else 0
            r['m'] = self.mon(x['date']) if r['ok'] else 0
            self.tz.append(r)
        self.pj = []
        for i, x in enumerate(d['pj'], 1):
            r = dict(i=i, ok=okrow(x), tip=x['tip'], no=x['no'], amt=x['amt'], due=x['due'], got=x['got'], out_d=x.get('out_d'))
            r['dir'] = PJ_DIRS.index(x['dir']) + 1
            r['out'] = PJ_OUTS.index(x['out']) + 1 if x.get('out') else 0
            r['f'] = self.uidx.get(x['from'], 0)
            r['t'] = self.uidx.get(x.get('to'), 0) if x.get('to') else 0
            r['fee'] = x.get('fee') or 0
            r['open'] = 1 if (r['ok'] and x['got'] < self.open) else 0
            r['mg'] = max(0, self.mon(x['got'])) if r['ok'] else -1
            r['mo'] = self.mon(x['out_d']) if (r['ok'] and r['out']) else FAR
            r['tr'] = (x['amt'] - (r['fee'] if r['out'] == 2 else 0)) if (r['ok'] and r['out'] in (2, 3)) else 0
            r['from'] = x['from']
            r['to'] = x.get('to')
            r['drawer'] = x.get('drawer') or ''
            r['acceptor'] = x.get('acceptor') or ''
            self.pj.append(r)
        self.bidx = {}
        for b in self.pj:
            if b['ok']:
                self.bidx.setdefault(b['no'], b['i'])
        for r in self.zj:
            r['bl'] = self.bidx.get(r['bill'], 0) if r['bill'] else 0

    # ------------------------------------------------------------------ inventory
    def _inventory(self):
        self.inv = {}
        for it in self.items:
            if not it['ok']:
                continue
            j = it['i']
            q0, a0 = it['q0'], it['a0']
            u_prev = a0 / q0 if q0 > 1e-6 else it['ref']
            rows = []
            for m in range(1, N_MON + 1):
                g = m <= self.last_m
                qp = sum(r['qty'] for r in self.cg if r['ok'] and r['j'] == j and r['m'] == m) if g else 0
                ap = sum(r['amt'] + r['fee'] for r in self.cg if r['ok'] and r['j'] == j and r['m'] == m) if g else 0
                qs = sum(r['qty'] for r in self.xs if r['ok'] and r['j'] == j and r['m'] == m) if g else 0
                cnts = [r['count'] for r in self.pd if r['ok'] and r['j'] == j and r['m'] == m] if g else []
                if q0 + qp > 1e-6:
                    u = (a0 + ap) / (q0 + qp)
                elif qp > 1e-6:
                    u = ap / qp
                else:
                    u = u_prev
                cs = qs * u
                ql = (q0 + qp - qs - cnts[0]) if cnts else 0
                cl = ql * u
                q1, a1 = q0 + qp - qs - ql, a0 + ap - cs - cl
                rows.append(dict(m=m, q0=q0, a0=a0, qp=qp, ap=ap, qs=qs, u=u, cs=cs, ql=ql, cl=cl, q1=q1, a1=a1,
                                 nc=1 if (g and u == 0 and (qs != 0 or ql != 0)) else 0, hc=1 if cnts else 0))
                q0, a0 = q1, a1
                u_prev = u if u != 0 else it['ref']
            self.inv[j] = rows

    def unit_cost(self, j, m):
        return self.inv[j][m - 1]['u'] if (j in self.inv and 1 <= m <= N_MON) else 0

    # ------------------------------------------------------------------ assets
    def _assets(self):
        for a in self.vehicles:
            a['cum'] = lambda M, a=a: self._cum_after(a, M)

    # ------------------------------------------------------------------ monthly P&L (版块 × 末级 × 月)
    def _pl(self):
        P = {}

        def add(b, lf, m, v):
            if 1 <= m <= N_MON and m <= self.last_m and v:
                P[(b, lf, m)] = P.get((b, lf, m), 0) + v
        for r in self.sr:
            if r['ok']:
                add(r['bk'], LF['ri'] if r['isin'] else LF['rx'], r['m'], r['amt'])
                if r['isin']:
                    add(r['ib'], LF['ci'], r['m'], r['amt'])
        for r in self.xs:
            if r['ok']:
                add(r['bk'], LF['rx'], r['m'], r['amt'])
                r['cost'] = r['qty'] * self.unit_cost(r['j'], r['m'])
                add(r['bk'], LF['cg'], r['m'], r['cost'])
                add(r['bk'], nat_leaf(8), r['m'], r['fee'])
            else:
                r['cost'] = 0
        mb = N_BK
        for j, rows in self.inv.items():
            for x in rows:
                add(mb, LF['cl'], x['m'], x['cl'])
        for r in self.zj:
            if r['lf']:
                add(r['bk'], r['lf'], r['m'], r['amt'])
        for r in self.fy:
            if r['ok']:
                for m in range(r['s'], r['e'] + 1):
                    add(r['bk'], r['lf'], m, r['lamt'] if m == r['e'] else r['mamt'])
        for a in self.vehicles:
            if a['ok'] and a['fa']:
                lf = LF['ea'] if a['bk'] == PUB else nat_leaf(6)
                for m in range(1, N_MON + 1):
                    add(a['bk'], lf, m, self.dep_month(a, m))
            if a['ok'] and 1 <= a['di'] <= N_MON:
                add(a['bk'], LF['o3'], a['di'], a['gain'])
        for r in self.tz:
            if r['ok'] and r['t'] <= 3:
                add(r['bk'], r['lf'], r['m'], r['kamt'])
        for b in self.pj:
            if b['ok'] and b['out'] == 2 and b['fee']:
                add(PUB, LF['ef'], b['mo'], b['fee'])
        self.P = P

    def leaf(self, b, k, m):
        return self.P.get((b, LF[k], m), 0)

    def seg(self, b, m):
        """版块 b in month m: dict of the 版块利润 lines"""
        L = lambda k: self.leaf(b, k, m)
        o = {k: L(k) for k, _ in LEAVES}
        o['rvt'] = o['rx'] + o['ro'] + o['ri']
        o['cgt'] = sum(o[k] for k in LF_COGS) + o['ci']
        o['gpb'] = o['rvt'] - o['cgt']
        o['opb'] = o['gpb'] - o['et'] - o['es'] - o['ea'] - o['ef']
        o['oth'] = o['o1'] + o['o2'] + o['o3'] - o['o4'] - o['o5'] - o['it']
        return o

    def alloc_m(self, m):
        """公共 operating result of month m given to 版块 1..4 (and −sum to 公共)"""
        out = {b: 0 for b in range(1, PUB + 1)}
        if self.alloc == 1:
            return out
        pub = self.seg(PUB, m)['opb']
        if self.alloc == 2:
            base = {b: max(0, self.leaf(b, 'rx', m) + self.leaf(b, 'ro', m)) for b in range(1, N_BK + 1)}
        else:
            base = {b: max(0, (self.ratios[b - 1] / 100 if self.ratios[b - 1] >= 1 else self.ratios[b - 1]) if self.ratios[b - 1] else 0)
                    for b in range(1, N_BK + 1)}
        tot = sum(base.values())
        if tot <= 0:
            return out
        for b in range(1, N_BK + 1):
            out[b] = pub * base[b] / tot
        out[PUB] = -sum(out[b] for b in range(1, N_BK + 1))
        return out

    def seg_period(self, b, ms):
        o = {}
        for m in ms:
            s = self.seg(b, m)
            s['al'] = self.alloc_m(m)[b]
            for k, v in s.items():
                o[k] = o.get(k, 0) + v
        if not o:
            s = self.seg(b, 0)
            s['al'] = 0
            o = {k: 0 for k in s}
        o['opa'] = o['opb'] + o['al']
        o['npa'] = o['opa'] + o['oth']
        return o

    def months_of(self, p):
        if p == 'M':
            return [self.cur] if self.cur >= 1 else []
        if p == 'Y':
            return list(range(self.y1, self.e + 1))
        if p == 'C':
            return list(range(1, self.e + 1))
        if p == 'A':
            return list(range(1, self.s + 1))
        raise KeyError(p)

    def pl_line(self, k, ms):
        """利润表 line k over the months ms"""
        def tot(leaf_):
            return sum(self.leaf(b, leaf_, m) for b in range(1, PUB + 1) for m in ms)
        if k[0] == 'r' and k[1:].isdigit():
            return sum(self.leaf(int(k[1:]), 'rx', m) for m in ms)
        if k[0] == 'c' and k[1:].isdigit():
            return sum(self.leaf(int(k[1:]), kk, m) for kk in LF_COGS for m in ms)
        if k == 'cpub':
            return sum(self.leaf(PUB, kk, m) for kk in LF_COGS for m in ms)
        if k == 'rro':
            return tot('ro')
        if k == 'rev':
            return tot('rx') + tot('ro')
        if k == 'cogs':
            return sum(tot(kk) for kk in LF_COGS)
        if k == 'gp':
            return self.pl_line('rev', ms) - self.pl_line('cogs', ms)
        if k in LF:
            return tot(k)
        if k == 'op':
            return self.pl_line('gp', ms) - sum(tot(kk) for kk in ('et', 'es', 'ea', 'ef'))
        if k == 'pbt':
            return self.pl_line('op', ms) + tot('o1') + tot('o2') + tot('o3') - tot('o4') - tot('o5')
        if k == 'np':
            return self.pl_line('pbt', ms) - tot('it')
        raise KeyError(k)

    # ------------------------------------------------------------------ 往来单位 h at month n
    def unit_delta(self, j, lo, hi, parts=False):
        """changes to the 货款 balance of unit j in months lo..hi: bill, buy, cash (received), pin (bills received net), pout (bills given),
        adj"""
        inr = lambda m: lo <= m <= hi and m >= 1
        o = dict(bill=0, buy=0, cash=0, pin=0, pout=0, adj=0)
        for r in self.sr:
            if r['ok'] and not r['isin'] and r['p'] == j and inr(r['m']):
                o['bill'] += r['amt']
        for r in self.xs:
            if r['ok'] and inr(r['m']):
                if r['p'] == j:
                    o['bill'] += r['amt']
                if r['fp'] == j and r['fee']:
                    o['buy'] += r['fee']
        for r in self.cg:
            if r['ok'] and inr(r['m']):
                if r['p'] == j:
                    o['buy'] += r['amt']
                if r['fp'] == j:
                    o['buy'] += r['fee']
        for r in self.fy:
            if r['ok'] and not r['ispre'] and r['p'] == j and inr(r['m']):
                o['buy'] += r['tot']
        for r in self.zj:
            if r['ct'] in (CT['收款'], CT['付款']) and r['p'] == j and inr(r['m']):
                o['cash'] += r['net']
        for r in self.tz:
            if r['ok'] and inr(r['m']):
                if r['p'] == j:
                    o['adj'] += r['dh']
                if r['q'] == j:
                    o['adj'] += r['dq']
        for b in self.pj:
            if not b['ok']:
                continue
            if b['f'] == j and not b['open'] and inr(b['mg']):
                if b['dir'] == 1:
                    o['pin'] += b['amt']
                else:
                    o['pout'] += b['amt']
            if b['out'] == 4 and b['f'] == j and inr(b['mo']):
                o['pin'] -= b['amt']
            if b['out'] == 1 and b['t'] == j and inr(b['mo']):
                o['pout'] += b['amt']
        return o

    def h_at(self, j, n):
        u = self.units[j - 1]
        if not u['ok']:
            return 0
        o = self.unit_delta(j, 1, n)
        return u['h0'] + o['bill'] - o['buy'] - o['cash'] - o['pin'] + o['pout'] + o['adj']

    def o_at(self, j, n):
        u = self.units[j - 1]
        if not u['ok']:
            return 0
        return u['o0'] - sum(r['net'] for r in self.zj if r['ct'] == CT['往来款'] and r['p'] == j and 1 <= r['m'] <= n)

    def aging(self, j):
        """账龄 at 月末 for a customer with a positive balance: a1..a5, due"""
        u = self.units[j - 1]
        B = max(0, self.h_at(j, self.e))
        if not (u['ok'] and u['t'] in (1, 3) and self.h_at(j, self.e) > 0.005):
            return [0] * 6

        def S(days):
            lo = self.month_end - dt.timedelta(days=days)
            v = 0
            for r in self.sr:
                if r['ok'] and not r['isin'] and r['p'] == j and lo < r['date'] <= self.month_end:
                    v += r['amt']
            for r in self.xs:
                if r['ok'] and r['p'] == j and lo < r['date'] <= self.month_end:
                    v += r['amt']
            if self.open - dt.timedelta(days=1) > lo:
                v += max(0, u['h0'])
            return v
        mn = lambda d_: min(B, max(0, S(d_)))
        return [mn(30), mn(60) - mn(30), mn(90) - mn(60), mn(180) - mn(90), B - mn(180), max(0, B - max(0, S(u['days'])))]

    # ------------------------------------------------------------------ accounts
    def acc_bal(self, a, n):
        acc = self.accounts[a - 1]
        v = acc['open']
        for r in self.zj:
            if r['cnt'] and 1 <= r['m'] <= n:
                if r['a'] == a:
                    v += r['net']
                if r['ct'] == CT['内部转账'] and r['peer'] == a:
                    v -= r['net']
        return v

    def running_balances(self):
        """余额 of every 资金台帐 row (the account's balance after that row, in row order)"""
        bal = {a['i']: a['open'] for a in self.accounts}
        out = {}
        for r in self.zj:
            if not r['cnt']:
                out[r['i']] = None
                continue
            bal[r['a']] += r['net']
            out[r['i']] = round(bal[r['a']], 2)
            if r['ct'] == CT['内部转账'] and r['peer']:
                bal[r['peer']] -= r['net']
        return out

    # ------------------------------------------------------------------ bills at n
    def bill_hand(self, b, n):
        return b['amt'] if (b['ok'] and b['dir'] == 1 and b['mg'] <= n and b['mo'] > n) else 0

    def bill_paid(self, b, n):
        return -sum(r['net'] for r in self.zj if r['ct'] == CT['票据兑付'] and r['bl'] == b['i'] and 1 <= r['m'] <= n)

    def bill_cash(self, b, n):
        return sum(r['net'] for r in self.zj if r['ct'] == CT['票据兑现'] and r['bl'] == b['i'] and 1 <= r['m'] <= n)

    def bill_iss(self, b, n):
        return (b['amt'] - self.bill_paid(b, n)) if (b['ok'] and b['dir'] == 2 and b['mg'] <= n) else 0

    def bill_tr(self, b, n):
        return (b['tr'] - self.bill_cash(b, n)) if (b['ok'] and b['tr'] and b['mo'] <= n) else 0

    # ------------------------------------------------------------------ balance sheet at n
    def ppd(self, n):
        reg = sum(r['tot'] for r in self.fy if r['ok'] and r['rm'] <= n)
        nn = min(n, self.last_m)
        rec = sum((r['lamt'] if m == r['e'] else r['mamt']) for r in self.fy if r['ok'] for m in range(r['s'], r['e'] + 1) if m <= nn)
        return reg - rec

    def eq_total(self, n):
        v = sum(x[1] for x in self.d['qc'] if x[0].startswith('应付设备款'))
        for a in self.vehicles:
            if not a['ok']:
                continue
            if a['isnew'] and a['acq'] <= n:
                v += a['cost']
            if a['di'] <= n:
                v -= a['damt']
            v += sum(r['net'] for r in self.zj if r['ct'] == CT['购置资产'] and r['asset'] == a['i'] and 1 <= r['m'] <= n)
        return v

    def bs(self, n):
        qc = lambda pre: sum(x[1] for x in self.d['qc'] if x[0].startswith(pre))
        hs = [(u['t'], self.h_at(j, n)) for j, u in enumerate(self.units, 1) if u['ok']]
        os_ = [self.o_at(j, n) for j, u in enumerate(self.units, 1) if u['ok']]
        pos = lambda vals: sum(v for v in vals if v > 0)
        neg = lambda vals: sum(-v for v in vals if v < 0)
        accs = [(a['t'], self.acc_bal(a['i'], n)) for a in self.accounts]
        v = {}
        v['cash'] = sum(x for t, x in accs if t != 5) + pos([x for t, x in accs if t == 5])
        v['bill'] = sum(self.bill_hand(b, n) for b in self.pj)
        v['ar'] = pos([h for t, h in hs if t in (1, 3)])
        v['pre'] = pos([h for t, h in hs if t == 2])
        pend = sum(r['net'] for r in self.zj if r['pend'] and 1 <= r['m'] <= n)
        v['chk_a'] = max(0, -pend)
        v['chk_l'] = max(0, pend)
        v['inv'] = (sum(it['a0'] for it in self.items if it['ok']) if n == 0 else
                    sum(rows[n - 1]['a1'] for rows in self.inv.values()))
        p = self.ppd(n)
        v['ppd'] = max(0, p)
        inb = lambda a: a['ok'] and a['fa'] and a['acq'] <= n and a['di'] > n
        v['fa_c'] = sum(a['cost'] for a in self.vehicles if inb(a))
        v['fa_a'] = sum(a['base'] + self._cum_after(a, n) for a in self.vehicles if inb(a))
        v['fa_n'] = v['fa_c'] - v['fa_a']
        npr = sum(self.bill_iss(b, n) for b in self.pj) if n else sum(b['amt'] for b in self.pj if b['ok'] and b['dir'] == 2 and b['mg'] == 0)
        trn = sum(self.bill_tr(b, n) for b in self.pj) if n else 0
        v['npay'] = max(0, npr)
        v['ap'] = neg([h for t, h in hs if t in (2, 3)])
        v['adv'] = neg([h for t, h in hs if t == 1])
        v['wage'] = neg([h for t, h in hs if t == 4]) + qc('应付职工薪酬')
        v['tax'] = qc('应交税费')
        eq = self.eq_total(n)
        v['eqp'] = max(0, eq)
        zsum = lambda ct: sum(r['net'] for r in self.zj if r['ct'] == ct and 1 <= r['m'] <= n)
        v['loan'] = qc('借款') + zsum(CT['借款'])
        v['cap'] = qc('实收资本') + zsum(CT['股东投入'])
        v['oar'] = (pos([h for t, h in hs if t >= 4]) + pos(os_) + qc('其他应收') + max(0, trn) + max(0, -npr) + max(0, -eq))
        v['oap'] = (neg([h for t, h in hs if t >= 5]) + neg(os_) + qc('其他应付') + max(0, -trn) + neg([x for t, x in accs if t == 5])
                    + max(0, -p))
        v['ta'] = sum(v[k] for k in ('cash', 'bill', 'ar', 'pre', 'oar', 'chk_a', 'inv', 'ppd', 'fa_n'))
        v['tl'] = sum(v[k] for k in ('npay', 'ap', 'adv', 'wage', 'tax', 'eqp', 'loan', 'oap', 'chk_l'))
        if n == 0:
            v['re'] = v['ta'] - v['tl'] - v['cap']
        else:
            v['re'] = self.bs(0)['re'] + sum(self.pl_line('np', [m]) for m in range(1, n + 1)) + zsum(CT['股东取款'])
        v['te'] = v['cap'] + v['re']
        v['tle'] = v['tl'] + v['te']
        v['chk'] = round(v['ta'] - v['tle'], 2)
        return v

    # ------------------------------------------------------------------ projects
    def project(self, x, ms):
        ms = set(ms)
        rev = rin = cost = cin = 0
        for r in self.sr:
            if r['ok'] and r['m'] in ms:
                if r['x'] == x:
                    rev += r['amt']
                    if r['isin']:
                        rin += r['amt']
                if r['isin'] and r['ix'] == x:
                    cost += r['amt']
                    cin += r['amt']
        for r in self.xs:
            if r['ok'] and r['x'] == x and r['m'] in ms:
                rev += r['amt']
                cost += r['cost'] + r['fee']
        for r in self.zj:
            if r['ct'] == CT['费用'] and r['x'] == x and r['c']['gs'] == 1 and r['m'] in ms:
                cost += r['amt']
        for r in self.fy:
            if r['ok'] and r['x'] == x and r['c']['gs'] == 1 and r['n'] == 1 and r['s'] in ms:
                cost += r['tot']
        for r in self.tz:
            if r['ok'] and r['x'] == x and r['m'] in ms:
                if r['t'] == 1:
                    rev += r['kamt']
                if r['t'] == 2:
                    cost += r['kamt']
        return dict(rev=rev, rin=rin, cost=cost, cin=cin, gp=rev - cost)

    # ------------------------------------------------------------------ vehicles
    def vehicle(self, i, ms):
        ms_ = set(ms)
        inc = qty = 0
        g = {k: 0 for k in range(1, len(VG_NAMES) + 1)}
        for r in self.sr:
            if r['ok'] and r['v'] == i and r['m'] in ms_:
                inc += r['amt']
                qty += r['qty'] or 0
        for r in self.zj:
            if r['ct'] == CT['费用'] and r['v'] == i and r['m'] in ms_:
                g[VG_OF_NAT.get(r['lf'] - 5, 7) if 6 <= r['lf'] <= 14 else 7] += r['amt']
        for r in self.fy:
            if r['ok'] and r['v'] == i:
                gg = VG_OF_NAT.get(r['lf'] - 5, 7) if 6 <= r['lf'] <= 14 else 7
                for m in range(r['s'], r['e'] + 1):
                    if m in ms_ and m <= self.last_m:
                        g[gg] += r['lamt'] if m == r['e'] else r['mamt']
        a = self.vehicles[i - 1]
        g[6] += sum(self.dep_month(a, m) for m in ms)
        cost = sum(g.values())
        return dict(inc=inc, qty=qty, g=g, cost=cost, pf=inc - cost)

    # ------------------------------------------------------------------ categories
    def category(self, name, ms, bk=None):
        ms_ = set(ms)
        v = 0
        for r in self.zj:
            if r['ct'] in (CT['费用'], CT['其他收入']) and r['cat'] == name and r['m'] in ms_ and (bk is None or r['bk'] == bk):
                v += r['amt']
        for r in self.fy:
            if r['ok'] and r['cat'] == name and (bk is None or r['bk'] == bk):
                for m in range(r['s'], r['e'] + 1):
                    if m in ms_ and m <= self.last_m:
                        v += r['lamt'] if m == r['e'] else r['mamt']
        return v

    def cash_by_cat(self, name, ms, sign):
        ms_ = set(ms)
        return sum(abs(r['net']) for r in self.zj if r['cnt'] and r['cat'] == name and r['m'] in ms_ and r['c'] is not None
                   and ((r['net'] > 0) if sign > 0 else (r['net'] < 0)))
