"""Independent Python model of the A096 books for the tests: from the fake ledger (tdata96) it works out what every automatic column of the
entry book and every 底稿 / report cell should show, by the business rules. Whether a row counts comes from its expected 问题提示 (red =
not counted; 资金台帐 rows that are red for a classification reason still count in the account, their 分类 goes to 待查); the tips themselves
are compared with the entry book separately."""
import calendar
import datetime as dt
import math
from layout96 import *
import tdata96 as T

D = dt.date
EPOCH = D(1899, 12, 30)
ZJ_NOT_OK = {T.M_DATE, T.M_NODATE, T.M_BEFORE, MON_MSG, T.M_ACC, T.M_BOTH, T.M_NOAMT, '收入、支出要填数字', '【基础资料】还没有账户'}


def serial(d):
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - EPOCH).days


def rnd(x, n=2):
    """Excel / LibreOffice ROUND: 15 significant digits first, then half away from zero"""
    if x == 0:
        return 0.0
    x = float(f'{x:.15g}')
    q = 10 ** n
    return math.floor(abs(x) * q + 0.5) / q * (1 if x > 0 else -1)


def red(tip):
    return bool(tip) and not tip.startswith('注意') and not tip.startswith('（')


def counts(tip):
    return not tip or tip.startswith('注意')


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def isdate(v):
    return isinstance(v, D)


def N(v):
    return v if isnum(v) else 0


def tr(v):
    return '' if v is None else str(v).strip()


def rate(v):
    """rate_of: 5% / 0.05 / 5 / "5%" → 0.05; None when empty or not a number"""
    if tr(v) == '':
        return None
    if isnum(v):
        x = float(v)
    else:
        s = tr(v)
        try:
            x = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return None
    return x / 100 if x >= 1 else x


def eomonth(d):
    return D(d.year, d.month, calendar.monthrange(d.year, d.month)[1])


def div(a, b):
    return '' if abs(b) < 0.000001 else a / b


SEPS = [('～', '~'), ('至', '~'), ('—', '~'), ('－', '~'), ('-', '~'), ('/', '.'), ('年', '.'), ('月', '.'), ('日', '')]


def pdate(x):
    """"2026.10.1" → date (DATE rolls an over-long day into the next month), None when it is not y.m.d"""
    try:
        f1 = x.index('.')
        f2 = x.index('.', f1 + 1)
        y, m, d = float(x[:f1]), float(x[f1 + 1:f2]), float(x[f2 + 1:f2 + 10])
    except ValueError:
        return None
    if not (2000 <= y <= 2100 and 1 <= m <= 12 and 1 <= d <= 31):
        return None
    return D(int(y), int(m), 1) + dt.timedelta(days=int(d) - 1)


def parse_period(text):
    s = tr(text)
    for a, b in SEPS:
        s = s.replace(a, b)
    if '~' not in s:
        return None, None
    i = s.index('~')
    return pdate(s[:i].strip()), pdate(s[i + 1:].strip())


GS_CODE = {}
for k_, v_ in GS_NAMES.items():
    GS_CODE[v_] = k_
    for a_ in GS_ALIAS.get(k_, []):
        GS_CODE[a_] = k_


class Model:
    def __init__(self, d, year=None, month=None):
        self.d = d
        self.open = d['set']['open']
        self.tax_e, self.tax_s, self.tax_p, self.salv, self.days = 0.13, 0.06, 0.13, 0.05, 30
        self.power = 10 * 480 + 10 * 160
        self.piles = 20
        self.loss_alert = 0.08
        self._master()
        self._zc()
        self._ht()
        self._zj()
        self._sd()
        self._pt()
        self._gj()
        self._dj()
        self._qc()
        dates = [self.open] + [r['du'] for r in self.zj if r['mi'] > 0] + [r['du'] for r in self.sd if r['mi'] > 0] + \
                [r['du'] for r in self.gj if r['mi'] > 0] + [a['bdu'] for a in self.zca if a['ok'] and a['bi'] > 0] + \
                [a['disp'] for a in self.zca if a['gk'] > 0]
        self.last_date = max(dates)
        self.last_m = min(N_MON, max(1, self.mon(self.last_date)))
        self._assets_late()
        self._balances()
        y = year if year else self.last_date.year
        mo = min(12, max(1, month)) if month else (self.last_date.month if y == self.last_date.year else 12)
        self.y, self.mo = y, mo
        self.ms = (y - self.open.year) * 12 + mo - self.open.month + 1     # 月序
        self.m0 = self.ms - mo + 1                                         # 年初月序
        self.cur = self.ms if 1 <= self.ms <= N_MON else -1                # 本月序
        self.e = max(0, min(N_MON, self.ms))                               # 末序
        self.b = max(0, min(N_MON, self.ms - 1))                           # 月初序
        self.s = max(0, min(N_MON, self.m0 - 1))                           # 初序
        self.ys = max(1, self.m0)                                          # 年起序
        self.month_end = eomonth(D(y, mo, 1))
        self.days_in = self.month_end.day
        self._ydd()

    # ------------------------------------------------------------ helpers
    def mon(self, x):
        return (x.year - self.open.year) * 12 + x.month - self.open.month + 1

    def ym(self, i):
        return self.m0 + i - 1

    def unit_idx(self, name):
        n = tr(name)
        if not n:
            return 0
        for j, u in enumerate(self.units, 1):
            if tr(u['name']) == n:
                return j
        return 0

    def pv(self, p):
        return p > 0 and self.units[p - 1]['ok']

    def acc_idx(self, name):
        n = tr(name)
        if not n:
            return 0
        for i, a in enumerate(self.accounts, 1):
            if a['name'] == n:
                return i
        return 0

    # ------------------------------------------------------------ 基础资料、往来单位
    def _master(self):
        self.accounts = []
        for i, (n, t, o) in enumerate(self.d['accounts'], 1):
            self.accounts.append(dict(i=i, name=n, type=t, t=max(1, ACC_TYPES.index(t) + 1) if t in ACC_TYPES else 1, open=N(o), ok=True))
        self.cats = []
        seen = set()
        for i, c in enumerate(self.d['cats'], 1):
            name, typ, gs, cg, note = (list(c) + [None] * 5)[:5]
            ct = CT.get(tr(typ), 0)
            g = GS_CODE.get(tr(gs), 0)
            first = name not in seen
            seen.add(name)
            if ct == CT['费用']:
                cgc = N_CG if tr(cg) == '' else (CG_NAMES.index(tr(cg)) + 1 if tr(cg) in CG_NAMES else 1)
            else:
                cgc = 0
            lf = g if first and ((ct == CT['费用'] and g in GS_EXP) or (ct == CT['收入'] and g in GS_INC)) else 0
            self.cats.append(dict(i=i, name=name, ct=ct, gs=g, cg=cgc, lf=lf, first=first))
        self.cat_by = {}
        for c in self.cats:
            self.cat_by.setdefault(c['name'], c)
        self.units = []
        seen = set()
        for j, u in enumerate(self.d['units'], 1):
            name, typ, share, days, ar0, ap0, o0, l0, tip = u
            first = name not in seen
            seen.add(name)
            ok = counts(tip)
            sh = rate(share)
            self.units.append(dict(j=j, name=name, type=typ, t=DT.get(tr(typ), 0), ok=ok, first=first,
                                   share=(sh or 0) if ok else 0, days=(max(0, int(days)) if isnum(days) else self.days),
                                   ar0=N(ar0), ap0=N(ap0), o0=N(o0), l0=N(l0), tip=tip))

    def first_cat(self, ct):
        for c in self.cats:
            if c['ct'] == ct:
                return c['name']
        return ''

    def named_cat(self, nm_, ct):
        if nm_ in self.cat_by:
            return nm_
        return self.first_cat(CT[ct]) if ct else ''

    # ------------------------------------------------------------ 资产登记（入账那部分；折旧要最后记录那个月，后面再算）
    def _zc(self):
        self.zca = []
        keys = []
        for i, x in enumerate(self.d['zc'], 1):
            no, name, kind, qty, party, cost, tax, buy, book, start, months, salv, pre, pl, disp, dprice, tip = x
            key = '#' + tr(no) if tr(no) else ''
            first = bool(key) and key not in keys
            keys.append(key)
            kind_i = ZK.get(tr(kind), 0)
            grp = 0 if kind_i == 0 else (1 if kind_i <= len(ZC_FA) else 2 if kind_i == ZK['长期待摊费用'] else 3)
            content = any(tr(v) for v in (no, name, kind, cost, book))
            months_v = months if months is not None else (ZC_MONTHS[tr(kind)] if content and kind_i else '')
            salv_v = salv if salv is not None else ((self.salv if grp == 1 else 0) if content and kind_i else '')
            pl_v = pl if pl is not None else (('营业成本' if tr(kind) in ZC_PL_DEFAULT else '管理费用') if content and kind_i else '')
            pl_i = ZC_PL.index(pl_v) + 1 if pl_v in ZC_PL else 0
            bdu = book if isdate(book) else 0
            bi = self.mon(bdu) if bdu else 0
            s = self.mon(start) if isdate(start) else (bi + 1 if grp == 1 else bi)
            n = max(0, int(months_v)) if isnum(months_v) else 0
            sv = rate(salv_v)
            if sv is None:
                sv = 0 if tr(salv_v) == '' else ''
            ok = counts(tip)
            a = dict(i=i, no=no, name=name, kind=kind, party=party, cost=N(cost), tax=N(tax), book=book, start=start, disp=disp,
                     dprice=N(dprice), pre=pre, tip=tip, key=key, first=first, kind_i=kind_i, grp=grp, p=self.unit_idx(party), pl_i=pl_i,
                     months_v=months_v, salv_v=salv_v, pl_v=pl_v, bdu=bdu, bi=bi, s=s, n=n, sv=sv, ok=ok, content=content)
            if ok:
                cap = rnd(a['cost'] * (1 - sv))
                mdep = rnd(cap / n) if n > 0 else 0
                elapsed = max(0, min(n, 1 - s))
                base = pre if isnum(pre) else (cap if elapsed >= n else mdep * elapsed)
            else:
                cap = mdep = base = 0
            s1 = max(1, s)
            last = s + n - 1
            di = self.mon(disp) if ok and isdate(disp) else FAR
            end = min(last, di)
            adjm = last if ok and s1 <= last <= di else 0
            adj = rnd(cap - base - mdep * (last - s1 + 1)) if adjm > 0 else 0
            cumd = (base + mdep * max(0, end - s1 + 1) + (adj if 0 < adjm <= end else 0)) if ok else 0
            gain = rnd(a['dprice'] - (a['cost'] - cumd)) if ok and di < FAR else 0
            isnew = 1 if ok and bdu and bdu >= self.open else 0
            hd = -rnd(a['cost'] + a['tax']) if isnew and a['p'] > 0 else 0
            a.update(cap=cap, mdep=mdep, base=base, s1=s1, last=last, di=di, end=end, adjm=adjm, adj=adj, cumd=cumd, gain=gain, isnew=isnew,
                     hd=hd, sk=(serial(bdu) * 100000 + SK_OFF['zc'] + i if hd != 0 else 0), gk=(di if ok and di < FAR else 0))
            self.zca.append(a)

    def asset_idx(self, code):
        if tr(code) == '':
            return 0
        key = '#' + tr(code)
        for a in self.zca:
            if a['key'] == key:
                return a['i']
        return -1

    def av(self, ai):
        return ai > 0 and self.zca[ai - 1]['ok']

    def _assets_late(self):
        L = self.last_m
        for a in self.zca:
            if a['ok']:
                ul = min(a['end'], L)
                a['accum'] = rnd(a['base'] + a['mdep'] * max(0, ul - a['s1'] + 1) + (a['adj'] if 0 < a['adjm'] <= ul else 0))
                a['net'] = 0 if a['di'] <= L else rnd(a['cost'] - a['accum'])
            else:
                a['accum'] = a['net'] = ''

    def ca(self, a, M):
        """depreciation after 开账 up to month M (not past the last record month)"""
        if not a['ok']:
            return 0
        n_ = min(M, self.last_m)
        return a['mdep'] * max(0, min(a['end'], n_) - a['s1'] + 1) + (a['adj'] if 0 < a['adjm'] <= n_ else 0)

    def dep_month(self, a, m):
        if not a['ok'] or m > self.last_m:
            return 0
        v = a['mdep'] if a['s1'] <= m <= a['end'] else 0
        return v + (a['adj'] if a['adjm'] == m else 0)

    # ------------------------------------------------------------ 合同台账
    def _ht(self):
        self.ht = []
        for i, x in enumerate(self.d['ht'], 1):
            no, date, name, typ, amt, party, copies, state, term, inv, tip = x
            ok = counts(tip)
            self.ht.append(dict(i=i, no=no, date=date, name=name, type=typ, amt=amt, party=party, copies=copies, state=state, term=term,
                                inv=inv, tip=tip, ok=ok, key=('#' + tr(no) if tr(no) else ''), p=self.unit_idx(party),
                                ti=(HT_TYPES.index(tr(typ)) + 1 if tr(typ) in HT_TYPES else 0)))
        for h in self.ht:
            h['one'] = 1 if h['ok'] and h['p'] > 0 and sum(1 for g in self.ht if g['ok'] and g['p'] == h['p'] and g['ti'] == h['ti']) == 1 else 0

    def ht_idx(self, code):
        if tr(code) == '':
            return 0
        key = '#' + tr(code)
        for h in self.ht:
            if h['key'] == key:
                return h['i']
        return -1

    # ------------------------------------------------------------ 资金台帐
    def _zj(self):
        self.zj = []
        for i, x in enumerate(self.d['zj'], 1):
            date, acct, memo, inc, out, party, cat, gm, peer, asset, ht, tip = x
            p = self.unit_idx(party)
            ptype = self.units[p - 1]['t'] if p else 0
            if cat is None:
                if tr(peer):
                    cat = self.first_cat(CT['内部转账'])
                elif tr(asset):
                    cat = self.first_cat(CT['购置资产'])
                elif p > 0 and ptype > 0:
                    cat = {1: self.named_cat('收充电款', '收款'), 2: self.named_cat('收充电款', '收款'), 3: self.named_cat('收其他客户款', '收款'),
                           4: self.named_cat('付电费（预存）', '付款'), 5: self.named_cat('付设备款', '付款'), 6: self.named_cat('付工程款', '付款'),
                           7: self.named_cat('付其他供应商款', '付款'), 8: '', 9: self.named_cat('工资', None),
                           10: self.first_cat(CT['往来款'])}[ptype]
                else:
                    cat = ''
            du = date if isdate(date) else 0
            acc_i = (1 if self.accounts else 0) if tr(acct) == '' else self.acc_idx(acct)
            ok = tip not in ZJ_NOT_OK and bool(du) and acc_i > 0
            mi = self.mon(du) if ok else 0
            c = self.cat_by.get(tr(cat)) if tr(cat) else None
            cat_i = c['i'] if c else 0
            ct = c['ct'] if c else 0
            lf = self.cats[cat_i - 1]['lf'] if cat_i else 0
            pi = self.acc_idx(peer)
            peer_i = 0 if pi == acc_i else pi
            as_i = self.asset_idx(asset)
            eff = ct if ok and ct and counts(tip) else 0
            gmv = self.mon(gm) if isdate(gm) else 0
            if eff in (CT['费用'], CT['收入']):
                gi = gmv if tr(gm) else mi
            else:
                gi = mi
            net = rnd(N(inc) - N(out)) if ok else 0
            if eff == CT['费用']:
                amt = -net
            elif eff == CT['收入']:
                amt = -net if lf == 5 else net
            else:
                amt = 0
            pl = eff in (CT['费用'], CT['收入'])
            r = dict(i=i, date=date, du=du, acct=acct, memo=memo, inc=inc, out=out, party=party, cat=cat, gm=gm, peer=peer, asset=asset,
                     ht=ht, tip=tip, p=p, p_t=ptype, acc_i=acc_i, acc_t=(self.accounts[acc_i - 1]['t'] if acc_i else 0), ok=ok, mi=mi,
                     cat_i=cat_i, ct=ct, gs=(lf if cat_i else 0), cg=(self.cats[cat_i - 1]['cg'] if cat_i else 0), peer_i=peer_i,
                     as_i=as_i, eff=eff, gi=gi, net=net, amt=amt)
            r['k'] = r['gs'] * 1000 + gi if pl else 0
            r['ck'] = cat_i * 1000 + gi if pl else 0
            r['gk'] = r['cg'] * 1000 + gi if eff == CT['费用'] and r['gs'] <= 5 else 0
            r['hu'] = p if eff in (CT['收款'], CT['付款']) else 0
            r['ou'] = p if eff == CT['往来款'] else 0
            r['lu'] = p if eff == CT['借款'] else 0
            r['su'] = p if eff in (CT['股东投入'], CT['股东取款']) else 0
            r['htk'] = self.ht_idx(ht)
            r['sk'] = serial(du) * 100000 + SK_OFF['zj'] + i if eff in (CT['收款'], CT['付款']) and p > 0 else 0
            r['key'] = acc_i if ok else 0
            r['pkey'] = peer_i if eff == CT['内部转账'] else 0
            self.zj.append(r)

    # ------------------------------------------------------------ 售电、平台统计、购电、电价表、期初
    def _sd(self):
        self.sd = []
        for i, x in enumerate(self.d['sd'], 1):
            party, period, d1, d2, kwh, kp, kf, kv, order, fe, fs, pre, recv, bnow, bprev, tip = x
            pd1, pd2 = parse_period(period) if tr(period) else (None, None)
            d1 = d1 if d1 is not None else pd1
            d2 = d2 if d2 is not None else pd2
            p = self.unit_idx(party)
            ok = counts(tip)
            du = d2 if isdate(d2) else 0
            disc = rnd(N(fe) + N(fs) - order) if isnum(order) and (isnum(fe) or isnum(fs)) else ''
            as_ = max(0, rnd(fs - N(disc))) if ok and isnum(fs) else 0
            ae = rnd(N(order) - as_) if ok else 0
            re_ = rnd(ae / (1 + self.tax_e)) if ok else 0
            rs = rnd(as_ / (1 + self.tax_s)) if ok else 0
            mi = self.mon(du) if ok else 0
            self.sd.append(dict(i=i, party=party, p=p, p_t=(self.units[p - 1]['t'] if p else 0), du=du, d1=d1, d2=d2, kwh=kwh, kp=kp, kf=kf, kv=kv,
                                order=order, fe=fe, fs=fs, pre=pre, recv=recv, bnow=bnow, bprev=bprev, tip=tip, ok=ok, mi=mi, disc=disc,
                                as_=as_, ae=ae, re=re_, rs=rs, vat=(rnd(N(order) - re_ - rs) if ok else 0),
                                sk=(serial(du) * 100000 + SK_OFF['sd'] + i if ok else 0), pk=(p * 1000 + mi if ok else 0),
                                bk=(serial(du) * 100000 + SK_OFF['sd'] + i if ok and isnum(bnow) else 0)))

    def _pt(self):
        self.pt = []
        seen = []
        for i, x in enumerate(self.d['pt'], 1):
            month, kj, kp, kf, kv, kwh, fe, fs, cp, do, paid, tip = x
            if kwh is None:
                parts = [kj, kp, kf, kv]
                kwh = rnd(sum(N(v) for v in parts), 4) if any(isnum(v) for v in parts) else ''
            valid = isdate(month) and month >= self.open and N(kwh) > 0 and self.mon(month) <= N_MON
            mi = self.mon(month) if valid else 0
            first = 1 if mi and mi not in seen else 0
            if mi:
                seen.append(mi)
            ok = 1 if mi > 0 and first else 0
            assert bool(ok) == counts(tip), (i, tip)
            self.pt.append(dict(i=i, month=month, kj=kj, kp=kp, kf=kf, kv=kv, kwh=kwh, fe=fe, fs=fs, cp=cp, do=do, paid=paid, tip=tip,
                                mi=mi, first=first, ok=ok))

    def _gj(self):
        self.gj = []
        first_sup = next((j for j, u in enumerate(self.units, 1) if u['t'] == DT['供电局']), 0)
        seen = []
        for i, x in enumerate(self.d['gj'], 1):
            g = dict(x)
            kwh = g['kwh']
            if kwh is None:
                parts = [g['kp'], g['kf'], g['kv']]
                kwh = rnd(sum(N(v) for v in parts), 4) if any(isnum(v) for v in parts) else ''
            parts = [g[k] for k in ('agent', 'loss', 'trans', 's1', 's2', 's3', 's4', 's5', 'fund', 'other', 'pf', 'basic')]
            total = rnd(sum(N(v) for v in parts)) if any(isnum(v) for v in parts) else ''
            ok = counts(g['tip'])
            mu = g['month'] if isdate(g['month']) else 0
            mi = self.mon(mu) if ok else 0
            p = first_sup if tr(g['party']) == '' else self.unit_idx(g['party'])
            first = 1 if mi and mi not in seen else 0
            if mi:
                seen.append(mi)
            energy = rnd(N(total) - N(g['basic'])) if ok else 0
            ce = rnd(energy / (1 + self.tax_p)) if ok else 0
            cb = rnd(N(g['basic']) / (1 + self.tax_p)) if ok else 0
            du = (g['d2'] if isdate(g['d2']) else eomonth(mu)) if ok else 0
            g.update(i=i, kwh=kwh, total=total, ok=ok, mu=mu, mi=mi, p=p, first=first, energy=energy, ce=ce, cb=cb,
                     vat=(rnd(N(total) - ce - cb) if ok else 0), sys=(rnd(sum(N(g[k]) for k in ('s1', 's2', 's3', 's4', 's5'))) if ok else 0),
                     du=du, sk=(serial(du) * 100000 + SK_OFF['gj'] + i if ok else 0))
            self.gj.append(g)

    def _dj(self):
        self.dj = []
        seen = []
        for i, x in enumerate(self.d['dj'], 1):
            month = x[0]
            p = dict(zip(DJ_P, x[1:16]))
            tip = x[16]
            nums = all(v is None or isnum(v) for v in p.values())
            mi = self.mon(month) if isdate(month) and nums and self.mon(month) <= N_MON else -99999
            first = 1 if mi != -99999 and mi not in seen else 0
            if mi != -99999:
                seen.append(mi)
            ok = 1 if mi > -99999 and first else 0
            assert bool(ok) == counts(tip), (i, tip)
            base = N(p['p4']) + N(p['p5']) + N(p['p6']) + N(p['p7'])
            r = dict(i=i, month=month, tip=tip, mi=mi, first=first, ok=ok, **p)
            for k, a in (('tp', 'p1'), ('tf', 'p2'), ('tv', 'p3')):
                r[k] = rnd(p[a] + base, 6) if isnum(p[a]) else ''
            self.dj.append(r)

    def _qc(self):
        self.qc = []
        items = [x for x, _ in QC_ITEMS]
        for i, (item, amt, tip) in enumerate(self.d['qc'], 1):
            it = items.index(item) + 1 if item in items else 0
            ok = 1 if it and isnum(amt) else 0
            self.qc.append(dict(i=i, item=item, amt=amt, tip=tip, it=it, ok=ok))

    def qcv(self, it):
        return sum(q['amt'] for q in self.qc if q['ok'] and q['it'] == it)

    # ------------------------------------------------------------ 资金台帐的余额
    def _balances(self):
        last = {}
        for r in self.zj:
            r['bal'] = r['pbal'] = ''
            if r['key']:
                a = r['key']
                prev = last.get(a, self.accounts[a - 1]['open'])
                r['bal'] = rnd(prev + N(r['inc']) - N(r['out']))
                last[a] = r['bal']
            if r['pkey']:
                a = r['pkey']
                prev = last.get(a, self.accounts[a - 1]['open'])
                r['pbal'] = rnd(prev - N(r['inc']) + N(r['out']))
                last[a] = r['pbal']

    def acc_bal(self, i, n):
        a = self.accounts[i - 1]
        return a['open'] + sum(r['net'] for r in self.zj if r['acc_i'] == i and 1 <= r['mi'] <= n) - \
            sum(r['net'] for r in self.zj if r['peer_i'] == i and r['eff'] == CT['内部转账'] and 1 <= r['mi'] <= n)

    def acc_flow(self, i, own, other, ms):
        return sum(N(r[own]) for r in self.zj if r['acc_i'] == i and r['mi'] in ms) + \
            sum(N(r[other]) for r in self.zj if r['peer_i'] == i and r['eff'] == CT['内部转账'] and r['mi'] in ms)

    # ------------------------------------------------------------ 往来
    def h_at(self, j, n):
        u = self.units[j - 1]
        if not u['ok']:
            return 0
        v = u['ar0'] - u['ap0']
        v += sum(N(r['order']) for r in self.sd if r['p'] == j and 1 <= r['mi'] <= n)
        v -= sum(r['net'] for r in self.zj if r['hu'] == j and 1 <= r['mi'] <= n)
        v -= sum(N(g['total']) for g in self.gj if g['p'] == j and 1 <= g['mi'] <= n)
        v += sum(a['hd'] for a in self.zca if a['p'] == j and 1 <= a['bi'] <= n)
        return v

    def o_at(self, j, n):
        u = self.units[j - 1]
        return 0 if not u['ok'] else u['o0'] - sum(r['net'] for r in self.zj if r['ou'] == j and 1 <= r['mi'] <= n)

    def l_at(self, j, n):
        u = self.units[j - 1]
        return 0 if not u['ok'] else u['l0'] + sum(r['net'] for r in self.zj if r['lu'] == j and 1 <= r['mi'] <= n)

    def cap_at(self, j, n, eff):
        u = self.units[j - 1]
        return 0 if not u['ok'] else sum(r['net'] for r in self.zj if r['su'] == j and r['eff'] == eff and 1 <= r['mi'] <= n)

    def aging_inc(self, j, d):
        u = self.units[j - 1]
        if not u['ok']:
            return 0
        lo, hi = serial(self.month_end) - d, serial(self.month_end)
        if u['t'] in CUST_T:
            return sum(N(r['order']) for r in self.sd if r['p'] == j and r['mi'] > 0 and lo < serial(r['du']) <= hi)
        if u['t'] in SUPP_T:
            return sum(N(g['total']) for g in self.gj if g['p'] == j and g['mi'] > 0 and lo < serial(g['du']) <= hi) - \
                sum(a['hd'] for a in self.zca if a['p'] == j and a['bi'] > 0 and lo < serial(a['bdu']) <= hi)
        return 0

    def wlg(self, j):
        u = self.units[j - 1]
        ok = u['ok']
        e, s, b, cur = self.e, self.s, self.b, self.cur
        yr = range(self.ys, e + 1)
        w = dict(j=j, ok=1 if ok else 0, name=u['name'] if ok else '', t=u['t'] if ok else 0, share=u['share'] if ok else 0,
                 days=u['days'] if ok else 0)
        w.update(h0=self.h_at(j, 0), hs=self.h_at(j, s), hb=self.h_at(j, b), he=self.h_at(j, e), o0=self.o_at(j, 0), os=self.o_at(j, s),
                 oe=self.o_at(j, e), l0=self.l_at(j, 0), ls=self.l_at(j, s), le=self.l_at(j, e),
                 cs=self.cap_at(j, s, CT['股东投入']), ce=self.cap_at(j, e, CT['股东投入']), ds=self.cap_at(j, s, CT['股东取款']),
                 de=self.cap_at(j, e, CT['股东取款']))
        if not ok:
            for k in ('rcvm', 'rcvy', 'conm', 'cony', 'kwm', 'kwy', 'revm', 'revy', 'billm', 'billy', 'pk', 'a30', 'a90', 'a180', 'a365', 'aterm'):
                w[k] = 0
        else:
            zm = lambda f, rows, key, val: sum(N(r[val]) for r in rows if r[key] == j and f(r['mi']))
            w['rcvm'] = zm(lambda m: m == cur, self.zj, 'hu', 'net')
            w['rcvy'] = zm(lambda m: m in yr, self.zj, 'hu', 'net')
            w['conm'] = zm(lambda m: m == cur, self.sd, 'p', 'order')
            w['cony'] = zm(lambda m: m in yr, self.sd, 'p', 'order')
            w['kwm'] = zm(lambda m: m == cur, self.sd, 'p', 'kwh')
            w['kwy'] = zm(lambda m: m in yr, self.sd, 'p', 'kwh')
            w['revm'] = zm(lambda m: m == cur, self.sd, 'p', 're') + zm(lambda m: m == cur, self.sd, 'p', 'rs')
            w['revy'] = zm(lambda m: m in yr, self.sd, 'p', 're') + zm(lambda m: m in yr, self.sd, 'p', 'rs')
            w['billm'] = zm(lambda m: m == cur, self.gj, 'p', 'total')
            w['billy'] = zm(lambda m: m in yr, self.gj, 'p', 'total')
            ks = [r['bk'] for r in self.sd if r['p'] == j and 0 < r['mi'] <= e]
            w['pk'] = max(ks) if ks else 0
            for d_ in (30, 90, 180, 365):
                w[f'a{d_}'] = self.aging_inc(j, d_)
            w['aterm'] = self.aging_inc(j, u['days'])
        w['pbal'] = '' if w['pk'] <= 0 else next(r['bnow'] for r in self.sd if r['sk'] == w['pk'])
        t = w['t']
        cust, supp = t in CUST_T, t in SUPP_T
        w['fc'] = 1 if ok and cust and (abs(w['he']) > 0.005 or abs(w['hs']) > 0.005 or abs(w['rcvy']) > 0.005 or abs(w['cony']) > 0.005
                                         or abs(w['kwy']) > 0.0001) else 0
        w['far'] = 1 if ok and cust and w['he'] > 0.005 else 0
        w['fap'] = 1 if ok and supp and w['he'] < -0.005 else 0
        w['fs'] = 1 if ok and t == DT['股东'] else 0
        w['fo'] = 1 if ok and (abs(w['oe']) > 0.005 or abs(w['le']) > 0.005 or (t >= 8 and abs(w['he']) > 0.005)) else 0
        return w

    def wlg_all(self):
        out = [self.wlg(j) for j in range(1, len(self.units) + 1)]
        run = dict(cc=0, arc=0, apc=0, sc=0, oc=0)
        for w in out:
            for flag, cnt in (('fc', 'cc'), ('far', 'arc'), ('fap', 'apc'), ('fs', 'sc'), ('fo', 'oc')):
                run[cnt] += w[flag]
                w[cnt] = run[cnt]
        return out

    # ------------------------------------------------------------ 资产底稿
    def zcd(self, a):
        ok = a['ok']
        e, s, b = self.e, self.s, self.b
        inb = lambda M: 1 if ok and a['bi'] <= M and a['di'] > M else 0

        def eq(M):
            if not ok:
                return 0
            v = (a['cost'] + a['tax']) if a['isnew'] and a['p'] == 0 and a['bi'] <= M else 0
            v -= a['dprice'] if 1 <= a['di'] <= M else 0
            v += sum(r['net'] for r in self.zj if r['as_i'] == a['i'] and r['eff'] == CT['购置资产'] and 1 <= r['mi'] <= M)
            return v
        tx = lambda M: a['tax'] if ok and a['isnew'] and a['bi'] <= M else 0
        z = dict(i=a['i'], ok=1 if ok else 0, grp=a['grp'] if ok else 0, pl=a['pl_i'] if ok else 0, no=tr(a['no']) if ok else '',
                 name=tr(a['name']) if ok else '', kind=tr(a['kind']) if ok else '', cost=a['cost'] if ok else 0, tax=a['tax'] if ok else 0,
                 bi=a['bi'] if ok else 0, s1=a['s1'] if ok else FAR, end=a['end'] if ok else 0, mdep=a['mdep'], adj=a['adj'],
                 adjm=a['adjm'], base=a['base'], di=a['di'] if ok else FAR, isnew=a['isnew'], p=a['p'] if ok else 0,
                 dprice=a['dprice'] if ok else 0, gain=a['gain'], n=a['n'] if ok else 0, in0=inb(0), ins=inb(s), ine=inb(e))
        z['cas'], z['cab'], z['cae'] = self.ca(a, s), self.ca(a, b), self.ca(a, e)
        z['acc0'] = z['base']
        z['accs'] = z['base'] + z['cas']
        z['acce'] = z['base'] + z['cae']
        z['depm'] = z['cae'] - z['cab']
        z['depy'] = z['cae'] - z['cas']
        z['eq0'], z['eqs'], z['eqe'] = eq(0), eq(s), eq(e)
        z['tx0'], z['txs'], z['txe'] = tx(0), tx(s), tx(e)
        z['gm'] = a['gain'] if ok and z['di'] == self.cur else 0
        z['gy'] = a['gain'] if ok and self.ys <= z['di'] <= e else 0
        if not ok:
            z['state'] = ''
        elif z['di'] <= e:
            z['state'] = '已处置'
        elif z['bi'] > e:
            z['state'] = '还没入账'
        elif 0 < z['end'] <= e:
            z['state'] = '已提足' if z['grp'] == 1 else '已摊完'
        else:
            z['state'] = '在用'
        z['act'] = 1 if ok and (z['ine'] == 1 or z['ins'] == 1 or abs(z['depy']) > 0.005 or abs(z['gy']) > 0.005) else 0
        return z

    def zcd_all(self):
        out = [self.zcd(a) for a in self.zca]
        k = 0
        for z in out:
            k += z['act']
            z['kk'] = k
        return out

    # ------------------------------------------------------------ 账户底稿
    def zhd_all(self):
        out = []
        k = 0
        cm = [self.cur]
        yr = list(range(self.ys, self.e + 1))
        for a in self.accounts:
            i = a['i']
            z = dict(i=i, ok=1, name=a['name'], type=a['t'], tname=ACC_TYPES[a['t'] - 1], open=a['open'], b0=self.acc_bal(i, 0),
                     bs=self.acc_bal(i, self.s), bb=self.acc_bal(i, self.b), be=self.acc_bal(i, self.e),
                     inm=self.acc_flow(i, 'inc', 'out', cm), outm=self.acc_flow(i, 'out', 'inc', cm),
                     iny=self.acc_flow(i, 'inc', 'out', yr), outy=self.acc_flow(i, 'out', 'inc', yr))
            z['act'] = 1 if any(abs(z[x]) > 0.005 for x in ('be', 'bs', 'iny', 'outy')) else 0
            k += z['act']
            z['kk'] = k
            out.append(z)
        return out

    # ------------------------------------------------------------ 类别底稿
    def lbd_all(self):
        out = []
        k = 0
        for c in self.cats:
            ok = c['lf'] > 0
            amt_at = lambda m: sum(r['amt'] for r in self.zj if r['ck'] == c['i'] * 1000 + m)
            z = dict(i=c['i'], ok=1 if ok else 0, name=c['name'] if ok else '', ct=c['ct'] if ok else 0, gs=c['lf'] if ok else 0,
                     gname=GS_NAMES[c['lf']] if ok else '')
            z['cm'] = amt_at(self.cur) if ok and self.cur >= 1 else 0
            z['cy'] = sum(amt_at(m) for m in range(self.ys, self.e + 1)) if ok else 0
            for kk in range(1, 13):
                m = self.ym(kk)
                z[f'm{kk}'] = amt_at(m) if ok and 1 <= m <= N_MON else 0
            z['act'] = 1 if ok and (abs(z['cy']) > 0.005 or any(abs(z[f'm{kk}']) > 0.005 for kk in range(1, 13))) else 0
            k += z['act']
            z['kk'] = k
            out.append(z)
        return out

    # ------------------------------------------------------------ 月度底稿
    def _ydd(self):
        Y = {}
        cnp = cvat = 0
        for m in range(1, N_MON + 1):
            y = {'m': m}
            sdm = [r for r in self.sd if r['mi'] == m]
            ptm = [r for r in self.pt if r['mi'] == m and r['ok']]
            gjm = [g for g in self.gj if g['mi'] == m]
            y['ksd'] = sum(N(r['kwh']) for r in sdm)
            for k, src in (('kpt', 'kwh'), ('kpp', 'kp'), ('kpf', 'kf'), ('kpv', 'kv'), ('pfe', 'fe'), ('pfs', 'fs'), ('pcp', 'cp'),
                           ('pdo', 'do'), ('ppaid', 'paid')):
                y[k] = sum(N(r[src]) for r in ptm)
            y['kout'] = y['kpt'] if y['kpt'] > 0 else y['ksd']
            for k, src in (('kbuy', 'kwh'), ('kbp', 'kp'), ('kbf', 'kf'), ('kbv', 'kv'), ('bill', 'total'), ('ce', 'ce'), ('cb', 'cb'),
                           ('vi', 'vat'), ('agent', 'agent'), ('lossf', 'loss'), ('trans', 'trans'), ('sys', 'sys'), ('fund', 'fund'),
                           ('other', 'other'), ('pf', 'pf'), ('basic', 'basic')):
                y[k] = sum(N(g[src]) for g in gjm)
            for k, src in (('order', 'order'), ('disc', 'disc'), ('re', 're'), ('rs', 'rs'), ('vo', 'vat')):
                y[k] = sum(N(r[src]) for r in sdm)
            for gr in (1, 2, 3):
                for k in (1, 2, 3):
                    y[f'd{gr}{k}'] = sum(self.dep_month(a, m) for a in self.zca if a['ok'] and a['grp'] == gr and a['pl_i'] == k)
            for gs in range(1, 11):
                y[f'z{gs}'] = sum(r['amt'] for r in self.zj if r['k'] == gs * 1000 + m)
            for gr in range(1, N_CG + 1):
                y[f'g{gr}'] = sum(r['amt'] for r in self.zj if r['gk'] == gr * 1000 + m)
            y['gain'] = sum(a['gain'] for a in self.zca if a['gk'] == m)
            y['dep'] = y['d11'] + y['d12'] + y['d13']
            y['amo'] = y['d21'] + y['d22'] + y['d23']
            y['ppd'] = y['d31'] + y['d32'] + y['d33']
            y['ro'] = y['z8']
            y['rev'] = y['re'] + y['rs'] + y['ro']
            y['cd'] = y['d11'] + y['d21'] + y['d31']
            y['co'] = y['z1']
            y['cogs'] = y['ce'] + y['cb'] + y['cd'] + y['co']
            y['gp'] = y['rev'] - y['cogs']
            y['et'] = y['z2']
            y['es'] = y['z3'] + y['d13'] + y['d23'] + y['d33']
            y['ea'] = y['z4'] + y['d12'] + y['d22'] + y['d32']
            y['ef'] = y['z5']
            y['op'] = y['gp'] - y['et'] - y['es'] - y['ea'] - y['ef']
            y['o1'], y['o2'], y['o3'], y['o5'] = y['z9'], y['z10'], y['gain'], y['z6']
            y['pbt'] = y['op'] + y['o1'] + y['o2'] + y['o3'] - y['o5']
            y['it'] = y['z7']
            y['np'] = y['pbt'] - y['it']
            cnp += y['np']
            cvat += y['vo'] - y['vi']
            y['cnp'], y['cvat'] = cnp, cvat
            y['fix'] = y['cd'] + y['co'] + y['et'] + y['es'] + y['ea'] + y['ef']
            y['zexp'] = y['z1'] + y['z2'] + y['z3'] + y['z4'] + y['z5']
            Y[m] = y
        self.Y = Y

    def at_now(self, k):
        return self.Y[self.cur][k] if self.cur >= 1 else 0

    def year_sum(self, k):
        return sum(self.Y[m][k] for m in range(self.ys, self.e + 1))

    def cum_sum(self, k):
        return sum(self.Y[m][k] for m in range(1, self.e + 1))

    def at_m(self, k, i):
        m = self.ym(i)
        return self.Y[m][k] if 1 <= m <= N_MON else 0

    def cvat_at(self, n):
        return self.Y[n]['cvat'] if n >= 1 else 0

    def cnp_at(self, n):
        return self.Y[n]['cnp'] if n >= 1 else 0

    # ------------------------------------------------------------ 资产负债表
    def bs(self, n, which, W=None, Z=None, A=None):
        W = W or self.wlg_all()
        Z = Z or self.zcd_all()
        A = A or self.zhd_all()
        hc, oc, lc = {'0': ('h0', 'o0', 'l0'), 's': ('hs', 'os', 'ls'), 'e': ('he', 'oe', 'le')}[which]
        bc = {'0': 'b0', 's': 'bs', 'e': 'be'}[which]
        inb, accd, eqc, txc = {'0': ('in0', 'acc0', 'eq0', 'tx0'), 's': ('ins', 'accs', 'eqs', 'txs'), 'e': ('ine', 'acce', 'eqe', 'txe')}[which]
        pos = lambda xs: sum(x for x in xs if x > 0)
        neg = lambda xs: sum(-x for x in xs if x < 0)
        cust = [w[hc] for w in W if w['t'] in CUST_T]
        supp = [w[hc] for w in W if w['t'] in SUPP_T]
        zj_sum = lambda eff: sum(r['net'] for r in self.zj if r['eff'] == eff and 1 <= r['mi'] <= n)
        pend = sum(r['net'] for r in self.zj if r['ok'] and r['eff'] == 0 and 1 <= r['mi'] <= n)
        vat = self.qcv(3) + self.cvat_at(n) - sum(z[txc] for z in Z) + zj_sum(CT['缴增值税'])
        eq = sum(z[eqc] for z in Z)
        v = {}
        v['cash'] = sum(a[bc] for a in A if a['type'] not in (5, 6)) + pos([a[bc] for a in A if a['type'] == 6])
        v['bill'] = sum(a[bc] for a in A if a['type'] == 5)
        v['ar'] = pos(cust)
        v['pre'] = pos(supp)
        v['oar'] = pos([w[hc] for w in W if w['t'] >= 8]) + pos([w[oc] for w in W]) + self.qcv(4) + max(0, -eq)
        v['vatd'] = max(0, -vat)
        v['chk_a'] = max(0, -pend)
        v['ppx'] = -sum(r['net'] for r in self.zj if r['k'] > 0 and r['mi'] <= n and r['gi'] > n)
        v['ppd'] = sum(z['cost'] - z[accd] for z in Z if z['grp'] == 3 and z[inb] == 1)
        v['fa_c'] = sum(z['cost'] for z in Z if z['grp'] == 1 and z[inb] == 1)
        v['fa_a'] = sum(z[accd] for z in Z if z['grp'] == 1 and z[inb] == 1)
        v['fa_n'] = v['fa_c'] - v['fa_a']
        v['lt'] = sum(z['cost'] - z[accd] for z in Z if z['grp'] == 2 and z[inb] == 1)
        v['ta'] = sum(v[k] for k in ('cash', 'bill', 'ar', 'pre', 'oar', 'vatd', 'chk_a', 'ppx', 'ppd', 'fa_n', 'lt'))
        v['ap'] = neg(supp)
        v['adv'] = neg(cust)
        v['wage'] = neg([w[hc] for w in W if w['t'] == DT['员工']]) + self.qcv(6)
        v['tax'] = max(0, vat)
        v['acr'] = -sum(r['net'] for r in self.zj if r['k'] > 0 and r['gi'] <= n and r['mi'] > n)
        v['eqp'] = max(0, eq)
        v['loan_s'] = sum(w[lc] for w in W if w['t'] == DT['股东'])
        v['loan_o'] = sum(w[lc] for w in W if w['t'] != DT['股东']) + self.qcv(2)
        v['oap'] = neg([w[hc] for w in W if w['t'] in (8, 10)]) + neg([w[oc] for w in W]) + self.qcv(5) + \
            neg([a[bc] for a in A if a['type'] == 6])
        v['chk_l'] = max(0, pend)
        v['tl'] = sum(v[k] for k in ('ap', 'adv', 'wage', 'tax', 'acr', 'eqp', 'loan_s', 'loan_o', 'oap', 'chk_l'))
        v['cap'] = self.qcv(1) + zj_sum(CT['股东投入'])
        if which == '0':
            v['re'] = v['ta'] - v['tl'] - v['cap']
        else:
            v['re'] = self.bs(0, '0', W, Z, A)['re'] + self.cnp_at(n) + zj_sum(CT['股东取款'])
        v['te'] = v['cap'] + v['re']
        v['tle'] = v['tl'] + v['te']
        v['chk'] = rnd(v['ta'] - v['tle'])
        return v

    # ------------------------------------------------------------ 合同汇总
    def ht_paid(self, h):
        mm = lambda r: 0 < r['mi'] <= self.e
        v = sum(r['net'] for r in self.zj if r['htk'] == h['i'] and mm(r))
        if h['one'] and h['p'] > 0:
            effs = (CT['付款'], CT['费用'], CT['购置资产']) if h['ti'] == 1 else (CT['收款'], CT['收入'])
            v += sum(r['net'] for r in self.zj if r['p'] == h['p'] and r['htk'] == 0 and r['eff'] in effs and mm(r))
        return (-1 if h['ti'] == 1 else 1) * v

    # ------------------------------------------------------------ 电价表那一行
    def price_row(self):
        oks = [r for r in self.dj if r['ok']]
        before = [r['mi'] for r in oks if r['mi'] <= self.ms]
        if before:
            m = max(before)
            return next(r for r in self.dj if r['mi'] == m), True
        if not oks:
            return None, False
        m = min(r['mi'] for r in oks if r['mi'] > self.ms)
        return next(r for r in self.dj if r['mi'] == m), False
