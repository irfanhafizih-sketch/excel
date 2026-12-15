"""A118 test model, part 2: the report book worked out from tmodel118.Entry for one view (首页 year / month, the units and dates the
statements and lists are set to): 列表 names, 维修单底稿, 月度底稿, 往来底稿, 账户底稿, the statements' rows, and every visible report."""
import datetime as dt
from tmodel118 import *

T = CT


def eomonth(y, m):
    return (dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1))


def mi_of(open_, y, m):
    o = ymd(open_)
    return (y - o.year) * 12 + m - o.month + 1


def edate_ym(open_, k):
    o = ymd(open_)
    n = o.year * 12 + o.month - 1 + k
    return n // 12, n % 12 + 1


class Report:
    def __init__(self, en, view):
        self.en = en
        self.v = view
        self._names()
        self._dd()
        self._md()
        self._wl()
        self._dd_alloc()
        self._wl_late()
        self._zh()
        self._bs()

    # ------------------------------------------------------------------ 列表
    def _names(self):
        en, v = self.en, self.v
        self.last_mi = max(1, en.last_mi)
        ly, lm = edate_ym(en.open, self.last_mi - 1)
        y, m = v.get('year'), v.get('month')
        self.y = int(y) if y is not None else ly
        if m is not None:
            self.m = max(1, min(12, int(m)))
        elif y is not None:
            self.m = lm if int(y) == ly else 12
        else:
            self.m = lm
        self.mend_i = mi_of(en.open, self.y, self.m)
        self.base_i = mi_of(en.open, self.y, 0)
        self.ys_i = max(0, self.base_i)
        self.ystart_i = max(1, self.ys_i + 1)
        self.cur_i = self.mend_i if 1 <= self.mend_i <= N_MON else -1
        self.end_i = max(0, min(N_MON, self.mend_i))
        self.prev_i = max(0, min(self.end_i, self.mend_i - 1))
        self.mend = serial(eomonth(self.y, self.m))
        self.mstart = serial(dt.date(self.y, self.m, 1))

    def unit(self, name, dflt):
        if name is None or TR(name) == '':
            return dflt
        return match([x['name'] for x in self.en.dw] + [None] * (N_DW - len(self.en.dw)), TR(name)) or 0

    # ------------------------------------------------------------------ 维修单底稿
    def _dd(self):
        en = self.en
        self.dd = []
        for i, x in enumerate(en.xs, 1):
            if x['oft'] == 1 and x['ok'] == 1:
                ti = en.dw[x['pu'] - 1]['ti'] if x['pu'] > 0 else 0
                self.dd.append(dict(xi=i, du=x['date'], mi=x['mi'], pu=x['pu'], tc=x['tc'], amt=x['otot'], pk=x['pk'], dk=x['dk'],
                                    pkd=f"{x['pk']}|{gen(x['date'])}", owner=x['owner'], kind=1 if ti == 3 else 2 if ti == 2 else 3))
        pkd = [d['pkd'] for d in self.dd]
        dks = [d['dk'] for d in self.dd]
        # 领料对到维修单：这台车领料以后第一张完工的
        for l in en.ll:
            l['oid'] = 0
            if l['ok'] != 1:
                continue
            c = [d['du'] for d in self.dd if d['pk'] == l['pk'] and d['du'] >= l['date']]
            if c:
                l['oid'] = match(pkd, f"{l['pk']}|{gen(min(c))}") or 0
        # 收钱对到维修单
        for z in en.zj:
            z['rcv'] = z['net'] + z['dsc'] if z['eff'] == T['收款'] else 0.0
            z['oid'] = 0
            if z['eff'] == T['收款'] and z['kk']:
                i = match(dks, z['kk'])
                if i:
                    z['oid'] = i
                else:
                    c1 = [d['du'] for d in self.dd if d['pk'] == z['kk'] and d['du'] <= z['du']]
                    c2 = [d['du'] for d in self.dd if d['pk'] == z['kk'] and d['du'] > z['du']]
                    if c1:
                        z['oid'] = match(pkd, f"{z['kk']}|{gen(max(c1))}") or 0
                    elif c2:
                        z['oid'] = match(pkd, f"{z['kk']}|{gen(min(c2))}") or 0
        for k, d in enumerate(self.dd, 1):
            d['cost'] = sum(l['cost'] for l in en.ll if l.get('oid') == k)
            d['spec'] = sum(z['rcv'] for z in en.zj if z['oid'] == k and z['du'] <= self.mend)
            d['inper'] = 1 if d['du'] <= self.mend else 0
            d['rem'] = max(0, d['amt'] - d['spec']) if d['inper'] else 0
            d['okey'] = d['du'] * 100000 + k

    def _dd_alloc(self):
        for k, d in enumerate(self.dd, 1):
            d['before'] = (sum(e['rem'] for e in self.dd if e['pu'] == d['pu'] and e['okey'] < d['okey']) if d['rem'] > 0 else 0)
            pool = self.wl[d['pu'] - 1]['pool'] if d['pu'] > 0 else 0
            d['alloc'] = min(d['rem'], max(0, pool - d['before'])) if d['rem'] > 0 else 0
            d['got'] = xround(d['spec'] + d['alloc'], 2) if d['inper'] else 0
            d['due'] = xround(d['amt'] - d['got'], 2) if d['inper'] else 0
            d['age'] = self.mend - d['du'] if d['inper'] else 0
        # 外勤（维修单补充那一行的外勤）
        for d in self.dd:
            i = match([w['mdocf'] for w in self.en.wb], d['dk'])
            d['wq'] = TR(self.en.wb[i - 1]['w'].get('emp')) if i else ''

    # ------------------------------------------------------------------ 月度底稿
    def plsum(self, k, m):
        en = self.en
        return (sum(z['net'] for z in en.zj if z['eff'] == T['损益'] and z['plc'] == k and z['mi'] == m) +
                sum(y['hamt'] for y in en.ys if y['plc'] == k and y['mi'] == m))

    def _md(self):
        en = self.en
        self.md = {}
        for m in range(1, N_MON + 1):
            r = {}
            for t in range(1, 6):
                r[f'r{t}'] = sum(x['amt'] for x in en.xs if x['tc'] == t and x['mi'] == m)
            r['sdisc'] = sum(z['dsc'] for z in en.zj if z['eff'] == T['收款'] and z['mi'] == m)
            r['oth'] = self.plsum(1, m)
            r['parts'] = sum(l['cost'] for l in en.ll if l['mi'] == m)
            r['direct'] = (sum(c['amt'] for c in en.cg if c['mi'] == m and c['mode_i'] == 2) +
                           sum(b['cost'] for b in en.bl if b['mi'] == m and b['ki'] == 2))
            r['adj'] = sum(b['cost'] for b in en.bl if b['mi'] == m and b['ki'] >= 3)
            for k in (1, 2, 3):
                r[f'lab{k}'] = sum(g['cost'] for g in en.gz if g['mi'] == m and g['to_i'] == k and g['ok'])
            for k in (2, 3, 4, 5, 6):
                r[f'ex{k}'] = -self.plsum(k, m)
            r['nonop'] = self.plsum(7, m)
            r['pdisc'] = sum(z['dsc'] for z in en.zj if z['eff'] == T['付款'] and z['mi'] == m)
            r['intr'] = sum(z['intr'] for z in en.zj if z['eff'] == T['还贷款'] and z['mi'] == m)
            r['rev'] = xround(r['r1'] + r['r2'] + r['r3'] + r['r4'] + r['r5'] - r['sdisc'] + r['oth'], 2)
            r['cost'] = xround(r['parts'] + r['direct'] + r['adj'] + r['lab1'] + r['ex2'] - r['pdisc'], 2)
            r['gross'] = xround(r['rev'] - r['cost'], 2)
            r['sell'] = xround(r['ex3'] + r['lab2'], 2)
            r['admin'] = xround(r['ex4'] + r['lab3'], 2)
            r['fin'] = xround(r['ex5'] + r['intr'], 2)
            r['tax'] = xround(r['ex6'], 2)
            r['opp'] = xround(r['gross'] - r['sell'] - r['admin'] - r['fin'] - r['tax'], 2)
            r['np'] = xround(r['opp'] + r['nonop'], 2)
            r['cnt'] = sum(1 for d in self.dd if d['mi'] == m)
            r['cash'] = sum(z['net'] for z in en.zj if z['eff'] == T['收款'] and z['mi'] == m)
            self.md[m] = r

    def mds(self, k, a, b):
        return sum(self.md[m][k] for m in range(max(1, a), min(N_MON, b) + 1)) if b >= a else 0

    # ------------------------------------------------------------------ 往来底稿
    def h_at(self, k, t):
        en = self.en
        d = en.dw[k - 1]
        if d['ok'] != 1:
            return 0
        h0 = xround(d['ar0'] - d['ap0'], 2)
        up = lambda mi: 1 <= mi <= t
        v = (h0 + sum(x['amt'] for x in en.xs if x['pu'] == k and up(x['mi'])) + sum(y['hamt'] for y in en.ys if y['p'] == k and up(y['mi']))
             - sum(c['amt'] for c in en.cg if c['p'] == k and up(c['mi'])) - sum(b['ap'] for b in en.bl if b['p'] == k and up(b['mi']))
             - sum(self.hn(z) for z in en.zj if z['pu'] == k and up(z['mi'])))
        return xround(v, 2)

    @staticmethod
    def hn(z):
        if z['eff'] == T['收款']:
            return z['net'] + z['dsc']
        if z['eff'] == T['付款']:
            return z['net'] - z['dsc']
        return 0.0

    def _wl(self):
        en = self.en
        self.wl = []
        yr = lambda mi: self.ystart_i <= mi <= self.end_i
        mo = lambda mi: mi == self.cur_i
        for k, d in enumerate(en.dw, 1):
            ok = d['ok'] == 1
            w = dict(k=k)
            w['h0'] = xround(d['ar0'] - d['ap0'], 2) if ok else 0
            w['o0'] = d['o0'] if ok else 0
            w['m0'] = d['m0'] if ok else 0
            for key, t in (('hE', self.end_i), ('hY', self.ys_i), ('hP', self.prev_i)):
                w[key] = self.h_at(k, t) if ok else 0
            for key, t in (('oE', self.end_i), ('oY', self.ys_i)):
                w[key] = xround(w['o0'] - sum(z['net'] for z in en.zj if z['eff'] == T['往来款'] and z['pu'] == k and 1 <= z['mi'] <= t), 2) if ok else 0
            for key, t in (('mE', self.end_i), ('mY', self.ys_i), ('mP', self.prev_i)):
                w[key] = xround(w['m0'] + sum(z['net'] for z in en.zj if z['eff'] == T['保险管理费'] and z['pu'] == k and 1 <= z['mi'] <= t),
                                2) if ok else 0
            for key, f in (('sm', mo), ('sy', yr)):
                w[key] = sum(x['amt'] for x in en.xs if x['pu'] == k and f(x['mi']) and x['mi'] > 0)
            for key, f in (('ym', mo), ('yy', yr)):
                w[key] = sum(y['hamt'] for y in en.ys if y['p'] == k and f(y['mi']) and y['mi'] > 0)
            for key, f in (('bm', mo), ('by', yr)):
                w[key] = (sum(c['amt'] for c in en.cg if c['p'] == k and f(c['mi']) and c['mi'] > 0) +
                          sum(b['ap'] for b in en.bl if b['p'] == k and f(b['mi']) and b['mi'] > 0))
            for key, f in (('rm', mo), ('ry', yr)):
                w[key] = sum(self.hn(z) for z in en.zj if z['pu'] == k and z['eff'] == T['收款'] and f(z['mi']) and z['mi'] > 0)
            for key, f in (('pm', mo), ('py', yr)):
                w[key] = -sum(self.hn(z) for z in en.zj if z['pu'] == k and z['eff'] == T['付款'] and f(z['mi']) and z['mi'] > 0)
            gin = lambda z: z['net'] if z['eff'] == T['保险管理费'] and z['net'] > 0 else 0
            gout = lambda z: -z['net'] if z['eff'] == T['保险管理费'] and z['net'] < 0 else 0
            for key, f in (('gim', mo), ('giy', yr)):
                w[key] = sum(gin(z) for z in en.zj if z['pu'] == k and f(z['mi']) and z['mi'] > 0)
            for key, f in (('gom', mo), ('goy', yr)):
                w[key] = sum(gout(z) for z in en.zj if z['pu'] == k and f(z['mi']) and z['mi'] > 0)
            pooled = sum(z['rcv'] for z in en.zj if z['pu'] == k and z['oid'] == 0 and 1 <= z['mi'] <= self.end_i)
            w['pool'] = max(0, xround(pooled - w['h0'], 2)) if ok else 0
            w['unp0'] = max(0, xround(w['h0'] - pooled, 2)) if ok else 0
            self.wl.append(w)

    def _wl_late(self):
        en = self.en
        for w in self.wl:
            k = w['k']
            d = en.dw[k - 1]
            dds = [x for x in self.dd if x['pu'] == k and x['inper'] == 1]
            w['a1'] = sum(x['due'] for x in dds if 0 <= x['age'] <= 30)
            w['a2'] = sum(x['due'] for x in dds if 30 < x['age'] <= 60)
            w['a3'] = sum(x['due'] for x in dds if 60 < x['age'] <= 90)
            w['a4'] = sum(x['due'] for x in dds if x['age'] > 90)
            w['over'] = (sum(x['due'] for x in dds if x['age'] > d['days']) + (w['unp0'] if self.mend - en.open + 1 > d['days'] else 0))
            ok = d['ok'] == 1
            act = lambda keys: any(abs(w[x]) > 0.005 for x in ('hE', 'hY')) or any(w[x] != 0 for x in keys)
            w['ar'] = ok and d['side'] == 1 and act(('sy', 'ry', 'yy'))
            w['ap'] = ok and d['side'] == 2 and act(('by', 'py', 'yy'))
            w['oc'] = ok and (abs(w['oE']) > 0.005 or abs(w['oY']) > 0.005)
            w['mc'] = ok and d['ti'] == 3 and (abs(w['mE']) > 0.005 or abs(w['mY']) > 0.005 or w['giy'] != 0 or w['goy'] != 0)
        self.ar_list = [w['k'] for w in self.wl if w['ar']]
        self.ap_list = [w['k'] for w in self.wl if w['ap']]

    # ------------------------------------------------------------------ 账户底稿
    def bal(self, a, t):
        en = self.en
        A = en.acc[a - 1]
        if A['ok'] != 1:
            return 0
        return xround(A['open'] + sum(z['net'] for z in en.zj if z['acc_i'] == a and 1 <= z['mi'] <= t)
                      - sum(z['net'] for z in en.zj if z['peer_i'] == a and 1 <= z['mi'] <= t), 2)

    def _zh(self):
        en = self.en
        self.zh = []
        c = self.cur_i
        for a in range(1, len(en.acc) + 1):
            z = dict(a=a, bE=self.bal(a, self.end_i), bY=self.bal(a, self.ys_i), bP=self.bal(a, self.prev_i))
            rows = [x for x in en.zj if x['mi'] == c]
            z['inm'] = sum(x['net'] for x in rows if x['acc_i'] == a and x['eff'] != T['内部调账'] and x['net'] > 0)
            z['outm'] = -sum(x['net'] for x in rows if x['acc_i'] == a and x['eff'] != T['内部调账'] and x['net'] < 0)
            z['tinm'] = (sum(x['net'] for x in rows if x['acc_i'] == a and x['eff'] == T['内部调账'] and x['net'] > 0)
                         - sum(x['net'] for x in rows if x['peer_i'] == a and x['net'] < 0))
            z['toutm'] = (-sum(x['net'] for x in rows if x['acc_i'] == a and x['eff'] == T['内部调账'] and x['net'] < 0)
                          + sum(x['net'] for x in rows if x['peer_i'] == a and x['net'] > 0))
            for mm in range(1, 13):
                t = self.base_i + mm
                z[f'b{mm}'] = '' if t > self.end_i else self.bal(a, t)
            z['ok'] = en.acc[a - 1]['ok']
            self.zh.append(z)

    # ------------------------------------------------------------------ 资产负债表
    def _bs(self):
        en = self.en
        self.open_eq = xround(sum(a['open'] for a in en.acc if a['ok']) + sum(w['h0'] for w in self.wl) + sum(w['o0'] for w in self.wl)
                              - sum(w['m0'] for w in self.wl) - sum(y['w0'] for y in en.yg if y['ok']) -
                              sum(d['rem0'] for d in en.dk if d['ok'] and d['mode'] == 2) + self.qc(1) + self.qc(2) + self.qc(3) - self.qc(4)
                              - self.qc(5) - self.qc(6), 2)
        self.bsE = self.bs_at(self.end_i, 'E')
        self.bsY = self.bs_at(self.ys_i, 'Y')

    def qc(self, code):
        return sum(q['amt'] for q in self.en.qc if q['ok'] and q['it'] == code)

    def bs_at(self, t, w):
        en = self.en
        up = lambda mi: 1 <= mi <= t
        b = [z[f'b{w}'] for z in self.zh]
        at = [en.acc[i]['t'] for i in range(len(en.acc))]
        h = [x[f'h{w}'] for x in self.wl]
        o = [x[f'o{w}'] for x in self.wl]
        mm = [x[f'm{w}'] for x in self.wl]
        side = [d['side'] for d in en.dw]
        dq = [z['net'] for z in en.zj if z['ok'] and z['eff'] == 0 and up(z['mi'])]
        tu = sum(z['net'] for z in en.zj if z['eff'] == T['内部调账'] and z['peer_i'] == 0 and up(z['mi']))
        wage = (sum(y['w0'] for y in en.yg if y['ok']) + sum(g['cost'] for g in en.gz if g['ok'] and up(g['mi']))
                - sum(-z['net'] for z in en.zj if z['eff'] == T['发工资'] and up(z['mi'])))
        lb = sum(z['net'] for z in en.zj if z['eff'] == T['借款'] and up(z['mi']))
        lp = sum(-z['net'] - z['intr'] for z in en.zj if z['eff'] == T['还贷款'] and up(z['mi']))
        loans = self.qc(5) + sum(d['rem0'] for d in en.dk if d['ok'] and d['mode'] == 2) + lb - lp
        r = {}
        r['cash'] = sum(x for x, t_ in zip(b, at) if t_ not in (2, 3)) + sum(x for x, t_ in zip(b, at) if t_ in (2, 3) and x > 0)
        r['ar'] = sum(x for x, s in zip(h, side) if s == 1 and x > 0)
        r['pre'] = sum(x for x, s in zip(h, side) if s == 2 and x > 0)
        r['oar'] = (sum(x for x in o if x > 0) - sum(x for x in mm if x < 0) - sum(x for x in dq if x < 0) + max(0, -tu) + self.qc(3)
                    + max(0, -wage) + max(0, -loans))
        r['inv'] = (self.qc(1) + sum(c['amt'] for c in en.cg if c['mode_i'] == 1 and up(c['mi'])) + sum(x['inv'] for x in en.bl if up(x['mi']))
                    - sum(l['cost'] for l in en.ll if up(l['mi'])))
        r['fa'] = self.qc(2) + sum(-z['net'] for z in en.zj if z['eff'] == T['资产购置'] and up(z['mi']))
        r['ap'] = -sum(x for x, s in zip(h, side) if s == 2 and x < 0)
        r['adv'] = -sum(x for x, s in zip(h, side) if s == 1 and x < 0)
        r['wage'] = max(0, wage)
        r['oap'] = (-sum(x for x in o if x < 0) - sum(x for x, t_ in zip(b, at) if t_ in (2, 3) and x < 0) + sum(x for x in dq if x > 0)
                    + max(0, tu) + self.qc(4))
        r['mgmt'] = sum(x for x in mm if x > 0)
        r['loan'] = max(0, loans)
        r['cap'] = self.qc(6) + sum(z['net'] for z in en.zj if z['eff'] == T['股东'] and up(z['mi']))
        r['ret'] = self.open_eq + self.mds('np', 1, t)
        r = {k: xround(v, 2) for k, v in r.items()}
        r['A'] = xround(r['cash'] + r['ar'] + r['pre'] + r['oar'] + r['inv'] + r['fa'], 2)
        r['L'] = xround(r['ap'] + r['adv'] + r['wage'] + r['oap'] + r['mgmt'] + r['loan'], 2)
        r['E'] = xround(r['cap'] + r['ret'], 2)
        r['LE'] = xround(r['L'] + r['E'], 2)
        r['CHK'] = xround(r['A'] - r['LE'], 2)
        r['dq'] = xround(sum(dq), 2)
        r['TU'] = xround(tu, 2)
        return r
