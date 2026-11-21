"""A091 independent model: works out from the test data (tdata91.make) what every hidden table and report of the three books
should hold, following the rules in layout91's docstring (not the formulas). tview91 compares it with the recalculated books."""
import calendar
import datetime as dt
import re

from layout91 import *

E0 = dt.date(1899, 12, 30)
BIGV = 9e9


def ser(x):
    return (x - E0).days


def unser(n):
    return E0 + dt.timedelta(days=int(n))


def r2(x):
    """ROUND(x, 2) like Excel / LibreOffice: from 15 significant digits"""
    if x == 0:
        return 0.0
    x = float(f'{x:.15g}')
    s = 1 if x > 0 else -1
    q = int(abs(x) * 100 + 0.5 + 1e-9)
    return s * q / 100


def tr(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return ' '.join(str(v).split()) if isinstance(v, str) else str(v)


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return float(v) if isnum(v) else 0.0


def num(v):
    if isnum(v):
        return float(v)
    s = tr(v).replace(',', '').replace('¥', '')
    try:
        return float(s)
    except ValueError:
        return 0.0


def datev(v):
    """a date / datetime / number / text date -> serial (0 when not a date)"""
    if isinstance(v, dt.datetime):
        return ser(v.date())
    if isinstance(v, dt.date):
        return ser(v)
    if isnum(v):
        return int(v) if v >= 36526 else 0
    s = tr(v)
    if not s:
        return 0
    s = s.replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-')
    s = s.split(' ')[0]
    m = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})', s)
    if not m:
        return 0
    try:
        return ser(dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))))
    except ValueError:
        return 0


def idx(name, lst):
    """MATCH(trim(name), lst, 0) (first, 1-based), 0 when blank / not there"""
    n = tr(name)
    if not n:
        return 0
    for i, x in enumerate(lst):
        if tr(x) == n:
            return i + 1
    return 0


def eom(y, m):
    return dt.date(y, m, calendar.monthrange(y, m)[1])


class Model:
    def __init__(self, D, view):
        self.D, self.view = D, view
        S = D['settings']
        self.open = ser(S['open'])
        self.vat, self.stfee, self.rate = S['vat'], S['stfee'], S['rate']
        self.lists()
        self.arrivals()
        self.outs()
        self.stock()
        self.batches_xg()
        self.cash()
        self.scalars()
        self.parties()
        self.months()
        self.balance()

    # ------------------------------------------------------------------ lists
    def lists(self):
        D = self.D
        from presets91 import PARTIES as PP, PLATFORMS as PL0, CATEGORIES, KINDS
        self.wl = [(n, t, None, None) for n, t, *_ in PP] + [(n, t, inv, days) for n, t, inv, days, _b in D['parties']]
        self.wl_name = [tr(x[0]) for x in self.wl]
        self.wl_t = [(WL_TYPES.index(tr(x[1])) + 1) if tr(x[1]) in WL_TYPES else 0 for x in self.wl]
        self.wl_dup = [1 if self.wl_name[:i].count(n) else 0 for i, n in enumerate(self.wl_name)]
        self.wl_inv = [tr(x[2]) for x in self.wl]
        self.wl_days = [x[3] if isnum(x[3]) else 30 for x in self.wl]
        self.plats = [(n, r, p) for n, r, p, _note in PL0] + list(D['plats'])
        self.pt_name = [tr(p[0]) for p in self.plats]
        self.pt_rate = [p[1] if isnum(p[1]) else self.rate for p in self.plats]
        self.pt_party = [0 if not tr(p[0]) else idx(tr(p[2]) or tr(p[0]), self.wl_name) for p in self.plats]
        sups = D['sups']
        self.gy_name = [tr(s[0]) for s in sups]
        n = len(sups)
        self.kc = []
        for i, s in enumerate(sups):
            name, kind, party, place, ct, rule, heat, s_, ash = s[:9]
            ok = 1 if self.gy_name[i] and self.gy_name.index(self.gy_name[i]) == i else 0
            ct0 = 1 if not tr(ct) else ((CT_TYPES.index(tr(ct)) + 1) if tr(ct) in CT_TYPES else 0)
            rl = 1 if not tr(rule) else ((QTY_RULES.index(tr(rule)) + 1) if tr(rule) in QTY_RULES else 1)
            pname = tr(party) or tr(name)
            self.kc.append(dict(name=tr(name), ok=ok, kind=tr(kind), ct0=ct0, rule=rl,
                                party=idx(pname, self.wl_name) if ok else 0, heat0=heat, s0=s_, ash0=ash, q0=0.0, c0=0.0, f0=0.0))
        self.qk = []
        for o in D['opening']:
            name, qty, price, amt, fprice, famt = o[:6]
            k = idx(name, self.gy_name)
            c = r2(amt if isnum(amt) else N(qty) * N(price))
            f = r2(famt if isnum(famt) else N(qty) * N(fprice))
            self.qk.append(dict(k=k, q=N(qty), c=c, f=f, bad=1 if tr(name) and k == 0 else 0))
            if k > 0 and self.kc[k - 1]['ok']:
                self.kc[k - 1]['q0'] += N(qty)
                self.kc[k - 1]['c0'] += c
                self.kc[k - 1]['f0'] += f
        self.kinds = [tr(k) for k, _n in KINDS]
        # 账户和类别
        self.acc_name = [tr(a[0]) for a in D['accounts']]
        self.acc = []
        for i, (n_, t, o) in enumerate(D['accounts']):
            ok = 1 if self.acc_name[i] and self.acc_name.index(self.acc_name[i]) == i else 0
            self.acc.append(dict(name=self.acc_name[i], ok=ok, open=r2(N(o)),
                                 tp=(ACC_TYPES.index(tr(t)) + 1) if tr(t) in ACC_TYPES else 0))
        cats = [(n_, t, it) for n_, t, it, _note in CATEGORIES] + list(D['cats'])
        self.cat_name = [tr(c[0]) for c in cats]
        self.cat = []
        for i, (n_, t, it) in enumerate(cats):
            ok = 1 if self.cat_name[i] and self.cat_name.index(self.cat_name[i]) == i else 0
            tt = (CAT_TYPES.index(tr(t)) + 1) if tr(t) in CAT_TYPES else 0
            iti = (PL_ITEMS.index(tr(it)) + 1) if tr(it) in PL_ITEMS else 0
            if not ok:
                tt = iti = 0
            elif iti == 0:
                iti = PL_DEF.get(tt, 0)
            self.cat.append(dict(name=self.cat_name[i], ok=ok, t=tt, it=iti))

    # ------------------------------------------------------------------ 入库计算
    def arrivals(self):
        rows = []
        seen = []
        for r in self.D['trucks']:
            g = lambda k: r.get(k)
            e0 = all(g(k) in (None, '') for k in ('no', 'sup', 'fw', 'gw', 'time', 'date'))
            x = dict(e0=e0)
            if e0:
                rows.append(dict(d=0, k=0, amt=0, fr=0, drv=0, pt=0, pf=0, pc=0, dk=BIGV, dkey=0, fkey=0, gw=g('gw'), fw=g('fw')))
                seen.append(tr(g('no')))
                continue
            d = datev(g('date')) if tr(g('date')) else datev(g('time'))
            k = idx(g('sup'), self.gy_name)
            kc = self.kc[k - 1] if k else None
            if tr(g('ct')):
                ctc = (CT_TYPES.index(tr(g('ct'))) + 1) if tr(g('ct')) in CT_TYPES else 0
            else:
                ctc = kc['ct0'] if k else 1
            rule = kc['rule'] if k else 1
            fw, gw = N(g('fw')), N(g('gw'))
            sq = g('sq') if isnum(g('sq')) else (fw, gw, min(fw, gw))[rule - 1]
            pf = 0 if not tr(g('plat')) else (idx(g('plat'), self.pt_name) or -1)
            rate = g('rate') if isnum(g('rate')) else (self.pt_rate[pf - 1] if pf > 0 else self.rate)
            mn = min(fw, gw)
            base = g('amt') if isnum(g('amt')) else N(g('price')) * sq
            amt = r2(base * ((1 + self.vat) if ctc in CT_EXCL else 1))
            if tr(g('frt')):
                fr = r2(num(g('frt')))
            elif N(g('fprice')) > 0:
                fr = r2(N(g('fprice')) * mn * (1 + rate))
            else:
                fr = 0.0
            drv = r2(N(g('fprice')) * mn)
            pt = kc['party'] if k else 0
            no = tr(g('no'))
            dup = bool(no) and no in seen
            seen.append(no)
            conds = [(dup, 5), (not tr(g('sup')), 1), (k == 0, 2), (d == 0, 3), (not isnum(g('gw')) or N(g('gw')) <= 0, 4),
                     (not isnum(g('fw')), 7), (ctc == 0, 6), (d < self.open, -1),
                     (not isnum(g('price')) and not isnum(g('amt')), 51), (not tr(g('frt')) and N(g('fprice')) > 0, 52),
                     ((N(g('fprice')) > 0 or fr > 0) and pf == 0, 53), (pf == -1, 54), (ctc in CT_ARRIVED and fr > 0, 55)]
            pc = next((c for cond, c in conds if cond), 0)
            dk = d if d > 0 and (pc == 0 or pc >= 50) else BIGV
            dkey = k * 100000 + d if d > 0 and (pc == 0 or pc >= 50 or pc == -1) else 0
            if tr(g('fdate')):
                fd = datev(g('fdate')) or d
            elif no[:2] == 'YD' and len(no) >= 13 and no[6] == '-' and no[9] == '-':
                try:
                    fd = ser(dt.date(int(no[2:6]), int(no[7:9]), int(no[10:12])))
                except ValueError:
                    fd = d
            else:
                fd = d
            fkey = 0 if dkey == 0 else k * 100000 + fd
            rows.append(dict(d=d, k=k, amt=amt, fr=fr, drv=drv, pt=pt, pf=pf, pc=pc, dk=dk, dkey=dkey, fkey=fkey,
                             gw=g('gw'), fw=g('fw'), heat=g('heat'), s=g('s'), raw=r))
        self.rk = rows
        self.last_in = max([r['dk'] for r in rows if r['dk'] < BIGV] or [0])

    # ------------------------------------------------------------------ 出库计算 (rows; the batch head fields)
    def outs(self):
        rows = []
        for day, ship, cus, lie, ctr, typ, brows, _b in self.D['blocks']:
            for j, (sup, qty, extra) in enumerate(brows):
                y = dict(sup=sup, qty=qty)
                if j == 0:
                    y.update(date=(d_date(day) if day else None), ship=ship, cus=cus, lie=lie, ctr=ctr, typ=typ)
                if 'cus' in extra:
                    y['cus'] = extra['cus']
                if 'date' in extra:
                    y['date'] = d_date(extra['date'])
                rows.append(y)
        out = []
        pdd = ''
        pb = 0
        phd = 0
        for i, y in enumerate(rows, 1):
            g = lambda k: y.get(k)
            e = 0 if all(g(k) in (None, '') for k in ('date', 'sup', 'qty', 'lie')) else 1
            dv = '' if not tr(g('date')) else datev(g('date'))
            if e == 0:
                st = 0
            elif tr(g('lie')):
                st = 1
            else:
                st = 1 if dv != '' and dv != pdd else 0
            b = pb + st if e else pb
            if i == 1:
                dd = '' if e == 0 else (dv if dv != '' else '')
            else:
                dd = pdd if e == 0 else (dv if st == 1 and dv != '' else pdd)
            hd = i if st == 1 else phd
            k = idx(g('sup'), self.gy_name) if e else 0
            q = N(g('qty')) if e else 0.0
            out.append(dict(y=y, e=e, dv=dv, st=st, b=b, dd=dd, hd=hd, k=k, q=q))
            pdd, pb, phd = dd, b, hd
        self.ck = out
        self.ck_rows = rows
        # batch heads
        nb = max([x['b'] for x in out] or [0])
        self.pc = []
        for b in range(1, nb + 1):
            r1 = next((i for i, x in enumerate(out, 1) if x['b'] == b), 0)
            self.pc.append(dict(b=b, r1=r1))

    # ------------------------------------------------------------------ the batches (head part) + 出库 rows + moving average
    def stock(self):
        out, rows = self.ck, self.ck_rows
        xg_lab = [tr(s[0]) for s in self.D['sales']]
        self.xg_lab = xg_lab
        for P in self.pc:
            r1 = P['r1']
            hx = out[r1 - 1]
            used = 1 if r1 and N(hx['dd']) >= self.open else 0
            P['used'] = used
            h = rows[r1 - 1]
            P['date'] = N(hx['dd']) if used else 0
            sh = h.get('ship')
            P['ship'] = '' if not used or not tr(sh) else (datev(sh) if datev(sh) > 0 else '')
            P['cd'] = 0 if not used else (P['ship'] if isnum(P['ship']) else P['date'])
            P['lie'] = tr(h.get('lie')) if used else ''
            P['cus'] = tr(h.get('cus')) if used else ''
            P['ctr'] = (h.get('ctr') if isnum(h.get('ctr')) else '') if used else ''
            t = tr(h.get('typ')) or '销售'
            P['typ'] = ((CK_TYPES.index(t) + 1) if t in CK_TYPES else 0) if used else 0
        # labels
        seen = []
        for P in self.pc:
            if not P['used']:
                P['label0'] = P['label'] = ''
                seen.append('')
                continue
            lab0 = (unser(P['date']).strftime('%Y-%m-%d') if P['date'] > 0 else '?') + ' ' + \
                (P['lie'] or P['cus'] or f'第{P["b"]}批')
            n = seen.count(lab0)
            P['label0'] = lab0
            P['label'] = lab0 + (f'（{n + 1}）' if n else '')
            seen.append(lab0)
        for P in self.pc:
            P['xg'] = (idx(P['label'], xg_lab) if P['label'] else 0) if P['used'] else 0
            x = self.D['sales'][P['xg'] - 1][1] if P['xg'] else {}
            P['_x'] = x
            P['cus2'] = ((tr(x.get('cus')) or P['cus']) if P['xg'] else P['cus']) if P['used'] else ''
            P['cus_i'] = idx(P['cus2'], self.wl_name) if P['cus2'] else 0
            P['ctr2'] = ((x['ctr'] if isnum(x.get('ctr')) else P['ctr']) if P['xg'] else P['ctr']) if P['used'] else ''
        # 出库 rows: typ, ok, problem codes
        for i, x in enumerate(out, 1):
            b = x['b']
            P = self.pc[b - 1] if b else None
            x['typ'] = P['typ'] if (x['e'] and b) else 0
            x['ok'] = 1 if (x['e'] and b > 0 and N(x['dd']) >= self.open and x['k'] > 0 and x['q'] > 0 and x['typ'] > 0) else 0
            x['okd'] = x['dd'] if x['ok'] else BIGV
            x['sk'] = x['dd'] * 10000 + i if x['ok'] else None
        oks = sorted([x for x in out if x['ok']], key=lambda x: x['sk'])
        # moving weighted average per 供应商, rows in 出库日期 order
        done = {}
        for x in oks:
            k, day = x['k'], x['dd']
            kc = self.kc[k - 1]
            ins = [r for r in self.rk if r['k'] == k and r['dk'] <= day]
            in_q = kc['q0'] + sum(N(r['gw']) for r in ins)
            in_c = kc['c0'] + sum(r['amt'] for r in ins)
            in_f = kc['f0'] + sum(r['fr'] for r in ins)
            p_q, p_c, p_f = done.get(k, (0.0, 0.0, 0.0))
            st_q, st_c, st_f = in_q - p_q, in_c - p_c, in_f - p_f
            sq = x['q']
            if st_q > 0.005:
                uc, uf = st_c / st_q, st_f / st_q
            elif in_q > 0.005:
                uc, uf = in_c / in_q, in_f / in_q
            else:
                uc = uf = 0.0
            if st_q > 0.005 and abs(sq - st_q) <= 0.005:
                cc, cf = r2(st_c), r2(st_f)
            else:
                cc, cf = r2(sq * uc), r2(sq * uf)
            x['ccost'], x['cfrt'] = cc, cf
            x['neg'] = 1 if sq > st_q + 0.005 else 0
            done[k] = (p_q + sq, p_c + cc, p_f + cf)
        for x in out:
            if not x['ok']:
                x['ccost'] = x['cfrt'] = 0.0
                x['neg'] = 0
        # batch sums
        for P in self.pc:
            b = P['b']
            mine = [x for x in out if x['b'] == b and x['ok']]
            P['qty'] = sum(x['q'] for x in mine) if P['used'] else 0.0
            P['cc'] = sum(x['ccost'] for x in mine) if P['used'] else 0.0
            P['cf'] = sum(x['cfrt'] for x in mine) if P['used'] else 0.0

    def batches_xg(self):
        for P in self.pc:
            x, xg = P['_x'], P['xg']
            P['cars'] = x['cars'] if xg and isnum(x.get('cars')) else ''
            P['rw'] = x['rail_w'] if xg and isnum(x.get('rail_w')) else ''
            P['tk'] = x['ticket'] if xg and isnum(x.get('ticket')) else ''
            if not P['used']:
                P['sq'] = 0
            elif xg:
                P['sq'] = x['sqty'] if isnum(x.get('sqty')) else (P['rw'] if isnum(P['rw']) else (P['tk'] if isnum(P['tk']) else P['qty']))
            else:
                P['sq'] = P['qty']
            if not P['used'] or P['typ'] != 1:
                st = 0
            elif xg:
                st = 1 if (isnum(x.get('samt')) or isnum(x.get('price'))) else (2 if isnum(P['ctr2']) else 3)
            else:
                st = 2 if isnum(P['ctr2']) else 3
            P['st'] = st
            if st == 1:
                P['rev'] = r2(x['samt']) if isnum(x.get('samt')) else r2(P['sq'] * x['price'])
            elif st == 2:
                P['rev'] = r2(P['sq'] * P['ctr2'])
            else:
                P['rev'] = 0.0
            P['rail'] = r2(N(x.get('rail'))) if xg else 0.0
            if xg:
                P['stn'] = r2(x['stn']) if isnum(x.get('stn')) else r2((P['tk'] if isnum(P['tk']) else P['qty']) * self.stfee)
            else:
                P['stn'] = 0.0
            P['ccf'] = P['cc'] + P['cf']
            P['rs'] = P['rail'] + P['stn']
            P['cost'] = P['cc'] + P['cf'] + P['rail'] + P['stn']
            P['gp'] = P['rev'] - P['cost'] if st in (1, 2) else 0.0
            if P['typ'] == 1 and isnum(P['rw']):
                P['loss'] = P['qty'] - P['rw']
            else:
                P['loss'] = ''
            P['skey'] = (P['date'] if P['typ'] == 2 else P['cd']) * 100000 + P['b'] if (P['used'] and P['cd'] > 0) else 0
            P['skey2'] = P['cd'] * 100000 + 10000 + P['b'] if (P['used'] and P['cd'] > 0 and P['rs'] != 0) else 0
        # 出库 problem codes
        rows = self.ck_rows
        for i, x in enumerate(self.ck, 1):
            if not x['e']:
                x['pc'] = 0
                continue
            b = x['b']
            P = self.pc[b - 1] if b else None
            y = x['y']
            h = rows[x['hd'] - 1] if x['hd'] else {}
            mism = any(tr(y.get(k)) and tr(y.get(k)) != tr(h.get(k)) for k in ('ship', 'cus', 'ctr', 'typ'))
            conds = [(lambda: b == 0, 1), (lambda: x['dv'] != '' and N(x['dv']) == 0, 4), (lambda: N(x['dd']) == 0, 4),
                     (lambda: not tr(y.get('sup')) or x['k'] == 0, 2), (lambda: x['q'] <= 0, 3),
                     (lambda: N(x['dd']) < self.open, 5), (lambda: x['typ'] == 0, 6),
                     (lambda: P['cus2'] != '' and P['cus_i'] == 0, 7), (lambda: x['neg'] == 1, 51),
                     (lambda: x['st'] == 0 and mism, 52), (lambda: x['typ'] == 1 and P['cus2'] == '', 53)]
            x['pc'] = next((c for cond, c in conds if cond()), 0)
        # 销售管理 rows
        self.xgj = []
        for j, (lab, f, _b) in enumerate(self.D['sales'], 1):
            e = 1 if (tr(lab) or any(tr(f.get(k)) for k in ('cus', 'cars', 'rail_w', 'ticket', 'ctr', 'price', 'samt', 'rail', 'stn',
                                                             'sqty', 'sdate'))) else 0
            lb = tr(lab)
            bi = idx(lb, [P['label'] for P in self.pc]) if lb else 0
            first = 0 if not lb else (1 if self.xg_lab[:j].count(lb) == 1 else 0)
            if not e:
                pc = 0
            else:
                P = self.pc[bi - 1] if bi else None
                conds = [(lambda: bi == 0, 1), (lambda: first == 0, 2), (lambda: P['cus2'] != '' and P['cus_i'] == 0, 3),
                         (lambda: P['st'] == 3, 51), (lambda: P['st'] == 2, 52)]
                pc = next((c for cond, c in conds if cond()), 0)
            self.xgj.append(dict(e=e, lab=lb, bi=bi, first=first, pc=pc))

    # ------------------------------------------------------------------ 资金
    def cash(self):
        self.zc = []
        for i, (day, acct, memo, inc, out, cat, party, peer, _b) in enumerate(self.D['cash'], 1):
            e = 0 if all(v in (None, '') for v in (day, acct, inc, out, cat)) else 1
            if not e:
                self.zc.append(dict(e=0, d=0, a=0, cat=0, t=0, it=0, p=0, pe=0, inc=0, out=0, net=0, cls=0, key=0, err=0))
                continue
            dd = datev(day) if day else 0
            a = idx(acct, self.acc_name)
            ci = idx(cat, self.cat_name)
            t = self.cat[ci - 1]['t'] if ci else 0
            it = self.cat[ci - 1]['it'] if ci else 0
            p = idx(party, self.wl_name)
            pe = idx(peer, self.acc_name)
            iv, ov = r2(num(inc)), r2(num(out))
            if dd == 0 or a == 0:
                cls = 11
            elif tr(peer):
                cls = 10 if (pe == 0 or pe == a) else 9
            elif ci == 0 or t == 0:
                cls = 10
            elif t in (CT['收款'], CT['付款'], CT['往来款'], CT['借款']) and p == 0:
                cls = 10
            elif t == CT['内部转账']:
                cls = 10
            else:
                cls = t
            key = 0 if cls in (0, 11) or dd < self.open else dd * 100000 + 50000 + i
            self.zc.append(dict(e=1, d=dd, a=a, cat=ci, t=t, it=it, p=p, pe=pe, inc=iv, out=ov, net=iv - ov, cls=cls, key=key,
                                err=1 if cls >= 10 else 0, memo=memo, catname=cat))
        self.zt = []
        for i, (day, party, tt, amt, _b) in enumerate(self.D['adj'], 1):
            e = 0 if (day in (None, '') and party in (None, '') and amt in (None, '')) else 1
            dd = datev(day) if (e and day) else 0
            p = idx(party, self.wl_name) if e else 0
            t = ((TZ_TYPES.index(tr(tt)) + 1) if tr(tt) in TZ_TYPES else 0) if e else 0
            a = r2(num(amt)) if e else 0
            err = 1 if e and (dd == 0 or p == 0 or t == 0 or dd < self.open) else 0
            key = dd * 100000 + 40000 + i if (e and not err) else 0
            self.zt.append(dict(e=e, d=dd, p=p, tt=t, amt=a, err=err, key=key, ttype=tt))
        self.zq = []
        for party, item, amt, _b in self.D['qw']:
            p = idx(party, self.wl_name)
            it = (QW_ITEMS.index(tr(item)) + 1) if tr(item) in QW_ITEMS else 0
            blank = not tr(party) and not tr(item) and amt in (None, '')
            err = 0 if blank else (1 if it == 0 or (it != QI['实收资本'] and p == 0) else 0)
            self.zq.append(dict(p=p, it=it, amt=r2(num(amt)), err=err))

    # ------------------------------------------------------------------ dates
    def scalars(self):
        v = self.view
        self.last_out = max([x['okd'] for x in self.ck if x['okd'] < BIGV] or [0])
        self.last = max(self.last_in, self.last_out, self.open)
        hz_a, hz_b = v['hz']
        self.E = ser(hz_b) if hz_b else self.last
        e = unser(self.E)
        self.S = max(self.open, ser(hz_a) if hz_a else ser(dt.date(e.year, e.month, 1)))
        zc_last = max([z['d'] for z in self.zc if z['cls'] < 11] or [0])
        self.rlast = max(self.last, zc_last, self.open)
        rl = unser(self.rlast)
        self.year = v['year'] if v['year'] else rl.year
        if v['month']:
            self.month = max(1, min(12, v['month']))
        else:
            self.month = 12 if v['year'] else rl.month
        self.m0 = ser(dt.date(self.year, self.month, 1))
        self.m1 = ser(eom(self.year, self.month))
        self.mb = max(self.m0, self.open) - 1
        self.y0 = max(ser(dt.date(self.year, 1, 1)), self.open) - 1
        o = unser(self.open)
        self.openmi = o.year * 12 + o.month
        self.selk = self.year * 12 + self.month - self.openmi + 1
        for P in self.pc:
            P['f_sh'] = 1 if (P['used'] and P['typ'] == 1 and self.S <= P['date'] <= self.E) else 0
            P['f_rb'] = 1 if (P['used'] and (P['date'] == self.E or P['ship'] == self.E)) else 0
            P['f_ls'] = 1 if (P['used'] and P['typ'] == 3 and self.S <= P['date'] <= self.E) else 0
        self.kc_period()

    def kc_period(self):
        S, E = self.S, self.E
        for i, kc in enumerate(self.kc, 1):
            ok = kc['ok']
            ins = [r for r in self.rk if r['k'] == i]
            o = [x for x in self.ck if x['k'] == i]
            z = (lambda v: v) if ok else (lambda v: 0)
            kc['iq_s'] = z(sum(N(r['gw']) for r in ins if r['dk'] < S))
            kc['ic_s'] = z(sum(r['amt'] for r in ins if r['dk'] < S))
            kc['if_s'] = z(sum(r['fr'] for r in ins if r['dk'] < S))
            kc['iq_e'] = z(sum(N(r['gw']) for r in ins if r['dk'] <= E))
            kc['ic_e'] = z(sum(r['amt'] for r in ins if r['dk'] <= E))
            kc['if_e'] = z(sum(r['fr'] for r in ins if r['dk'] <= E))
            kc['iq_d'] = z(sum(N(r['gw']) for r in ins if r['dk'] == E))
            kc['it_d'] = z(sum(1 for r in ins if r['dk'] == E))
            per = [r for r in ins if S <= r['dk'] <= E]
            kc['it_p'] = z(len(per))
            kc['ifw_p'] = z(sum(N(r['fw']) for r in per))
            hv = [N(r['heat']) for r in per if N(r['heat']) > 0]
            kc['heat_p'] = (sum(N(r['heat']) for r in per) / len(hv) if hv else '') if ok else ''
            sv = [N(r['s']) for r in per if N(r['s']) > 0]
            kc['s_p'] = (sum(N(r['s']) for r in per) / len(sv) if sv else '') if ok else ''
            kc['oq_s'] = z(sum(x['q'] for x in o if x['okd'] < S))
            kc['oc_s'] = z(sum(x['ccost'] for x in o if x['okd'] < S))
            kc['of_s'] = z(sum(x['cfrt'] for x in o if x['okd'] < S))
            kc['oq_e'] = z(sum(x['q'] for x in o if x['okd'] <= E))
            kc['oc_e'] = z(sum(x['ccost'] for x in o if x['okd'] <= E))
            kc['of_e'] = z(sum(x['cfrt'] for x in o if x['okd'] <= E))
            kc['oq_d'] = z(sum(x['q'] for x in o if x['okd'] == E))
            q0, c0, f0 = (kc['q0'], kc['c0'], kc['f0']) if ok else (0, 0, 0)
            kc['bq'], kc['bc'], kc['bf'] = q0 + kc['iq_s'] - kc['oq_s'], c0 + kc['ic_s'] - kc['oc_s'], f0 + kc['if_s'] - kc['of_s']
            kc['inq'], kc['inc'], kc['inf'] = kc['iq_e'] - kc['iq_s'], kc['ic_e'] - kc['ic_s'], kc['if_e'] - kc['if_s']
            kc['outq'], kc['outc'], kc['outf'] = kc['oq_e'] - kc['oq_s'], kc['oc_e'] - kc['oc_s'], kc['of_e'] - kc['of_s']
            kc['eq'], kc['ec'], kc['ef'] = q0 + kc['iq_e'] - kc['oq_e'], c0 + kc['ic_e'] - kc['oc_e'], f0 + kc['if_e'] - kc['of_e']
            kc['yq'] = kc['eq'] - kc['iq_d'] + kc['oq_d']
            kc['heat'] = kc['heat_p'] if N(kc['heat_p']) > 0 else N(kc['heat0'])
            kc['s'] = kc['s_p'] if N(kc['s_p']) > 0 else N(kc['s0'])
            kc['f1'] = 1 if ok and (abs(kc['bq']) > 0.005 or abs(kc['bc'] + kc['bf']) > 0.005) else 0
            kc['f2'] = 1 if ok and kc['it_p'] > 0 else 0
            kc['f3'] = 1 if ok and (abs(kc['outq']) > 0.005 or abs(kc['outc'] + kc['outf']) > 0.005) else 0
            kc['f4'] = 1 if ok and (abs(kc['eq']) > 0.005 or abs(kc['ec'] + kc['ef']) > 0.005) else 0
            kc['f5'] = 1 if ok and (abs(kc['eq']) > 0.005 or kc['it_d'] > 0 or abs(kc['oq_d']) > 0.005) else 0

    # ------------------------------------------------------------------ 往来
    def rail_p(self):
        return idx(self.D['settings']['railto'], self.wl_name)

    def stn_p(self):
        return idx(self.D['settings']['stto'], self.wl_name)

    def frt_plat(self, j, X):
        return sum(r['fr'] for r in self.rk if r['pf'] == j and r['dk'] <= X)

    def h_at(self, p, X):
        st12 = lambda P: 1 <= P['st'] <= 2
        sale = sum(P['rev'] for P in self.pc if P['cus_i'] == p and st12(P) and P['cd'] <= X)
        out2 = sum(P['ccf'] for P in self.pc if P['cus_i'] == p and P['typ'] == 2 and P['date'] <= X)
        buy = sum(r['amt'] for r in self.rk if r['pt'] == p and r['dk'] <= X)
        frt = sum(self.frt_plat(j, X) for j, pp in enumerate(self.pt_party, 1) if pp == p)
        fee = 0.0
        if p == self.rail_p():
            fee += sum(P['rail'] for P in self.pc if P['cd'] <= X and P['used'])
        if p == self.stn_p():
            fee += sum(P['stn'] for P in self.pc if P['cd'] <= X and P['used'])
        cash = sum(z['net'] for z in self.zc if z['p'] == p and 1 <= z['cls'] <= 2 and self.open <= z['d'] <= X)
        adj = sum(t['amt'] * {2: 1, 1: -1, 3: -1}.get(t['tt'], 0) for t in self.zt if t['p'] == p and not t['err'] and t['d'] <= X)
        return sale + out2 - buy - frt - fee - cash + adj

    def h_unmatched(self, X):
        st12 = lambda P: 1 <= P['st'] <= 2
        sale = sum(P['rev'] for P in self.pc if P['cus_i'] == 0 and P['used'] and st12(P) and P['cd'] <= X)
        out2 = sum(P['ccf'] for P in self.pc if P['cus_i'] == 0 and P['used'] and P['typ'] == 2 and P['date'] <= X)
        buy = sum(r['amt'] for r in self.rk if r['pt'] == 0 and r['dk'] <= X)
        frt0 = sum(r['fr'] for r in self.rk if r['pf'] <= 0 and r['dk'] <= X)
        frtq = sum(self.frt_plat(j, X) for j, pp in enumerate(self.pt_party, 1) if pp == 0 and self.pt_name[j - 1])
        fee = 0.0
        if self.rail_p() == 0:
            fee += sum(P['rail'] for P in self.pc if P['cd'] <= X and P['used'])
        if self.stn_p() == 0:
            fee += sum(P['stn'] for P in self.pc if P['cd'] <= X and P['used'])
        return sale + out2 - buy - frt0 - frtq - fee

    def parties(self):
        n = len(self.wl_name)
        self.wd = []
        for i in range(1, n + 2):
            um = i == n + 1
            w = {}
            if um:
                w.update(name='（单位不在往来单位表里）', t=0, ok=1, cls=3, h0=0, o0=0, l0=0, np0=0, ni0=0)
                for k, X in (('hm', self.m1), ('hy', self.y0), ('hb', self.mb)):
                    w[k] = self.h_unmatched(X)
                for k in ('om', 'oy', 'lm', 'ly', 'sale_m', 'buy_m', 'fee_m', 'cash_m', 'adj_m', 'sale_c', 'buyinv_c', 'jx_c', 'xx_c',
                          'np', 'ni', 'due'):
                    w[k] = 0
                self.wd.append(w)
                continue
            ok = 1 if self.wl_name[i - 1] and not self.wl_dup[i - 1] else 0
            q0 = lambda it: sum(z['amt'] for z in self.zq if z['p'] == i and z['it'] == QI[it] and not z['err']) if ok else 0
            w.update(name=self.wl_name[i - 1], t=self.wl_t[i - 1], ok=ok, cls=1 if self.wl_t[i - 1] == 1 else 2,
                     h0=q0('应收账款') + q0('预付账款') - q0('应付账款') - q0('预收账款'), o0=q0('其他应收') - q0('其他应付'),
                     l0=q0('借款'), np0=q0('未收票（进项）'), ni0=q0('未开票（销项）'))
            z = (lambda v: v) if ok else (lambda v: 0)
            for k, X in (('hm', self.m1), ('hy', self.y0), ('hb', self.mb)):
                w[k] = z(w['h0'] + self.h_at(i, X))
            for k, X in (('om', self.m1), ('oy', self.y0)):
                o = sum(c['net'] for c in self.zc if c['p'] == i and c['cls'] == 5 and self.open <= c['d'] <= X)
                oa = sum(t['amt'] for t in self.zt if t['p'] == i and t['tt'] == 4 and not t['err'] and t['d'] <= X)
                w[k] = z(w['o0'] - o - oa)
            for k, X in (('lm', self.m1), ('ly', self.y0)):
                w[k] = z(w['l0'] + sum(c['net'] for c in self.zc if c['p'] == i and c['cls'] == 6 and self.open <= c['d'] <= X))
            inm = lambda v: self.mb < v <= self.m1
            st12 = lambda P: 1 <= P['st'] <= 2
            w['sale_m'] = z(sum(P['rev'] for P in self.pc if P['cus_i'] == i and st12(P) and inm(P['cd']))
                            + sum(P['ccf'] for P in self.pc if P['cus_i'] == i and P['typ'] == 2 and inm(P['date'])))
            frt_m = sum(self.frt_plat(j, self.m1) - self.frt_plat(j, self.mb) for j, pp in enumerate(self.pt_party, 1) if pp == i)
            w['buy_m'] = z(sum(r['amt'] for r in self.rk if r['pt'] == i and inm(r['dk'])) + frt_m)
            fee = 0.0
            if i == self.rail_p():
                fee += sum(P['rail'] for P in self.pc if P['used'] and inm(P['cd']))
            if i == self.stn_p():
                fee += sum(P['stn'] for P in self.pc if P['used'] and inm(P['cd']))
            w['fee_m'] = z(fee)
            w['cash_m'] = z(sum(c['net'] for c in self.zc if c['p'] == i and 1 <= c['cls'] <= 2 and inm(c['d'])))
            w['adj_m'] = z(sum(t['amt'] * {2: 1, 1: -1, 3: -1}.get(t['tt'], 0) for t in self.zt
                               if t['p'] == i and not t['err'] and inm(t['d'])))
            w['sale_c'] = z(sum(P['rev'] for P in self.pc if P['cus_i'] == i and P['st'] == 1 and P['cd'] <= self.m1))
            bi = sum(r['amt'] for r in self.rk if r['pt'] == i and r['dk'] <= self.m1)
            bi += sum(self.frt_plat(j, self.m1) for j, pp in enumerate(self.pt_party, 1) if pp == i)
            if i == self.rail_p():
                bi += sum(P['rail'] for P in self.pc if P['used'] and P['cd'] <= self.m1)
            if i == self.stn_p():
                bi += sum(P['stn'] for P in self.pc if P['used'] and P['cd'] <= self.m1)
            w['buyinv_c'] = z(bi)
            w['jx_c'] = z(sum(f['total'] for f in self.invoices('jx') if f['party_i'] == i and f['use'] and f['date_u'] <= self.m1))
            w['xx_c'] = z(sum(f['total'] for f in self.invoices('xx') if f['party_i'] == i and f['use'] and f['date_u'] <= self.m1))
            w['np'] = w['np0'] + w['buyinv_c'] - w['jx_c']
            w['ni'] = w['ni0'] + w['sale_c'] - w['xx_c']
            days = self.wl_days[i - 1]
            recent = sum(P['rev'] for P in self.pc if P['cus_i'] == i and st12(P) and P['cd'] <= self.m1 and P['cd'] > self.m1 - days)
            w['due'] = z(max(0, w['hm'] - recent))
            self.wd.append(w)

    # invoices (basic format only in the test data)
    def invoices(self, kind):
        if not hasattr(self, '_fp'):
            self._fp = {}
        if kind in self._fp:
            return self._fp[kind]
        rows = self.D['jx'] if kind == 'jx' else self.D['xx']
        out, keys = [], []
        for no, other, when, amt, tax, status, _b in rows:
            key = f'#{no}||{amt:.2f}|{tax:.2f}'
            dup = key in keys
            keys.append(key)
            du = datev(when)
            if tr(other) in self.wl_inv:
                p = self.wl_inv.index(tr(other)) + 1
            elif tr(other) in self.wl_name:
                p = self.wl_name.index(tr(other)) + 1
            else:
                hits = [j for j, n_ in enumerate(self.wl_name, 1) if len(n_) >= 2 and n_ in tr(other)]
                p = hits[-1] if hits else 0
            void = '作废' in status
            use = 1 if (du and du >= self.open and not void and not dup and p > 0) else 0
            err = 1 if (du == 0 or (du >= self.open and not void and not dup and p == 0)) else 0
            out.append(dict(party_i=p, use=use, date_u=du, total=r2(amt + tax), err=err))
        self._fp[kind] = out
        return out

    # ------------------------------------------------------------------ 月度底稿
    def months(self):
        o = unser(self.open)
        self.md = []
        for m in range(1, NM + 1):
            y, mo = divmod(o.year * 12 + o.month - 1 + m - 1, 12)
            mo += 1
            ms, me = ser(dt.date(y, mo, 1)), ser(eom(y, mo))
            inm = lambda v: ms <= v <= me
            st12 = lambda P: 1 <= P['st'] <= 2
            B = lambda key, cond: sum(P[key] for P in self.pc if cond(P) and inm(P['cd']))
            r = dict(ms=ms, me=me, y=y, mo=mo)
            r['rev'] = B('rev', st12) - sum(t['amt'] for t in self.zt if t['tt'] == 1 and not t['err'] and inm(t['d']))
            r['coal'] = B('cc', st12)
            r['frt'] = B('cf', st12)
            r['rail'] = B('rail', st12) + B('rail', lambda P: P['typ'] >= 2)
            r['stn'] = B('stn', st12) + B('stn', lambda P: P['typ'] >= 2)
            r['loss'] = sum(P['ccf'] for P in self.pc if P['typ'] == 3 and inm(P['date']))
            r['cadj'] = -sum(t['amt'] for t in self.zt if t['tt'] == 2 and not t['err'] and inm(t['d']))
            r['cost'] = r['coal'] + r['frt'] + r['rail'] + r['stn'] + r['loss'] + r['cadj']
            r['gp'] = r['rev'] - r['cost']
            for k in range(1, len(PL_ITEMS) + 1):
                net = sum(c['net'] for c in self.zc if c['cls'] in (3, 4) and c['it'] == k and inm(c['d']) and c['d'] >= self.open)
                v = net if k in PL_INCOME else -net
                if PL_ITEMS[k - 1] == '营业外支出':
                    v += sum(t['amt'] for t in self.zt if t['tt'] >= 3 and not t['err'] and inm(t['d']))
                r[f'pl{k}'] = v
            inc = sum(r[f'pl{k}'] for k in PL_INCOME)
            exp = sum(r[f'pl{k}'] for k in range(1, len(PL_ITEMS) + 1) if k not in PL_INCOME)
            r['bad'] = 0
            r['profit'] = r['gp'] + inc - exp
            r['qty'] = B('qty', st12)
            r['nb'] = sum(1 for P in self.pc if st12(P) and inm(P['cd']))
            self.md.append(r)

    def mval(self, key, k):
        return self.md[k - 1][key] if 1 <= k <= NM else 0

    def year_sum(self, key):
        return sum(r[key] for r in self.md if r['y'] == self.year and r['mo'] <= self.month)

    # ------------------------------------------------------------------ 资产负债表
    def bs_at(self, X, col):
        wd = self.wd[:-1]
        um = self.wd[-1]
        hk, ok_, lk = {'m': ('hm', 'om', 'lm'), 'y': ('hy', 'oy', 'ly')}[col]
        cash = sum(a['open'] for a in self.acc if a['ok']) + \
            sum(z['net'] for z in self.zc if (1 <= z['cls'] <= 8 or z['cls'] == 10) and self.open <= z['d'] <= X)
        inv = sum(q['c'] + q['f'] for q in self.qk if q['k'] > 0) + \
            sum(r['amt'] + r['fr'] for r in self.rk if r['dk'] <= X) - \
            sum(x['ccost'] + x['cfrt'] for x in self.ck if x['okd'] <= X)
        ship = sum(P['ccf'] for P in self.pc if P['used'] and P['typ'] == 1 and P['st'] == 3 and P['date'] <= X) + \
            sum(P['ccf'] for P in self.pc if P['used'] and P['typ'] == 1 and 1 <= P['st'] <= 2 and P['date'] <= X < P['cd']) + \
            sum(P['rs'] for P in self.pc if P['used'] and P['typ'] == 1 and P['st'] == 3 and P['cd'] <= X)
        tq = um[hk] - sum(z['net'] for z in self.zc if z['cls'] == 10 and self.open <= z['d'] <= X)
        cap = sum(z['amt'] for z in self.zq if z['it'] == QI['实收资本'] and not z['err']) + \
            sum(z['net'] for z in self.zc if z['cls'] == 7 and self.open <= z['d'] <= X)
        ret = self.opening_ret() + sum(r['profit'] for r in self.md if r['me'] <= X) + \
            sum(z['net'] for z in self.zc if z['cls'] == 8 and self.open <= z['d'] <= X)
        okw = [w for w in wd if w['ok']]
        v = dict(cash=cash,
                 ar=sum(w[hk] for w in okw if w['cls'] == 1 and w[hk] > 0),
                 pre=sum(w[hk] for w in okw if w['cls'] == 2 and w[hk] > 0),
                 oar=sum(w[ok_] for w in okw if w[ok_] > 0),
                 inv=inv, ship=ship, tq_a=max(0, tq),
                 ap=-sum(w[hk] for w in okw if w['cls'] == 2 and w[hk] < 0),
                 adv=-sum(w[hk] for w in okw if w['cls'] == 1 and w[hk] < 0),
                 oap=-sum(w[ok_] for w in okw if w[ok_] < 0),
                 loan=sum(w[lk] for w in okw), tq_l=max(0, -tq), cap=cap, ret=ret)
        v['ta'] = sum(v[k] for k in ('cash', 'ar', 'pre', 'oar', 'inv', 'ship', 'tq_a'))
        v['tl'] = sum(v[k] for k in ('ap', 'adv', 'oap', 'loan', 'tq_l'))
        v['te'] = v['cap'] + v['ret']
        v['tle'] = v['tl'] + v['te']
        v['chk'] = r2(v['ta'] - v['tle'])
        return v

    def opening_ret(self):
        okw = [w for w in self.wd[:-1] if w['ok']]
        return (sum(a['open'] for a in self.acc if a['ok']) + sum(q['c'] + q['f'] for q in self.qk if q['k'] > 0)
                + sum(w['h0'] for w in okw) + sum(w['o0'] for w in okw) - sum(w['l0'] for w in okw)
                - sum(z['amt'] for z in self.zq if z['it'] == QI['实收资本'] and not z['err']))

    def balance(self):
        self.bs_m = self.bs_at(self.m1, 'm')
        self.bs_y = self.bs_at(self.y0, 'y')


def d_date(s):
    if isinstance(s, str) and s[:2] == '20':
        return dt.date.fromisoformat(s)
    return s
