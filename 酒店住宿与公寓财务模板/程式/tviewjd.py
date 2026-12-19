"""Independent Python model of the 酒店公寓 books, part 2: everything the report book works out for one view (首页 year / month):
the stays and leases by month (房费按晚、租金按天), 房间底稿, 月度底稿 (利润表每个科目每个业态、系统凭证、间夜、公共分摊), 往来底稿,
账户底稿, 科目底稿 (余额、借贷发生额), the vouchers of the month (凭证底稿). tview2jd turns it into the expected report cells."""
from layoutjd import *
from tmodeljd import xround, N, tr, ymd, date_serial, eomonth, edate, dim, RETAIL
from ledgerjd3 import SRC_T, SYS_T

PL_SET = {K[k] for k in PL_KEYS}
PL_SLOTS = {('zj', 'B'), ('zc', 'D'), ('fy', 'A'), ('wt', 'A'), ('wt', 'B'), ('gz', 'A'), ('sg', 'A')}
H_SLOTS = {('zj', 'B'), ('zc', 'B'), ('fy', 'B'), ('wt', 'A'), ('wt', 'B'), ('sg', 'A')}
D_SLOTS = {('zj', 'B'), ('wt', 'A')}
O_SLOTS = {('zj', 'B'), ('sg', 'A')}
CASH_SLOTS = {('zj', 'A'), ('zj', 'B')}
NPT = 13


class View:
    def __init__(self, m, year=None, month=None, zjh_acc=None, pz_vno=None):
        self.m = m
        oy, om = m.oy, m.om
        last_d = edate(m.open, m.last - 1)
        ly, lmo, _ = ymd(last_d)
        self.y = int(year) if year is not None else ly
        if month is not None:
            self.mo = max(1, min(12, int(month)))
        elif year is not None:
            self.mo = lmo if self.y == ly else 12
        else:
            self.mo = lmo
        mi = lambda y, mo: (y - oy) * 12 + mo - om + 1
        self.end = mi(self.y, self.mo)
        self.base = mi(self.y, 0)
        self.y0 = max(0, min(N_MON, self.base))
        self.ys = max(1, self.base + 1)
        self.cur = self.end if 1 <= self.end <= N_MON else -1
        self.t1 = max(0, min(N_MON, self.end))
        self.t0 = max(0, min(self.t1, self.end - 1))
        self.vm = self.cur if self.cur >= 1 else 0
        self.eod = date_serial(self.y, self.mo + 1, 0)
        self.bom = date_serial(self.y, self.mo, 1)
        self.boy = date_serial(self.y, 1, 1)
        self.pname = f'{self.y}年{self.mo}月'
        self.mdays = 0 if self.cur < 1 else self.eod - max(self.bom, m.open) + 1
        self.ydays = 0 if self.t1 < 1 else self.eod - max(self.boy, m.open) + 1
        self.pm = [min(self.base + k, m.last, N_MON) for k in range(NPT)]
        self.pd = [0 if self.pm[k] < 1 else eomonth(m.open, self.pm[k] - 1) for k in range(NPT)]
        self.zjh_acc, self.pz_vno = zjh_acc, pz_vno
        self._stays()
        self._leases()
        self._assets()
        self._fees()
        self._rooms()
        self._ydd()
        self._wl()
        self._zh()
        self._kmd()
        self._pzd()

    # ---------------------------------------------------------------- 住宿登记：房费按晚分到月份
    def _stays(self):
        m = self.m
        A = m.asof
        lc = 0
        for r in m.zs:
            ok = r['ok'] == 1
            n = r['n']
            nn = max(1, n)
            pre = 0 if (not ok or n == 0) else max(0, min(m.open, r['d2']) - r['d1'])
            base = xround(r['feeu'] * pre / nn) if ok else 0.0
            r['base'] = base

            def nu(D):
                if n == 0:
                    return 1 if r['d1'] <= D else 0
                return max(0, min(D + 1, r['d2']) - r['d1'])
            r['c'] = [0.0 if (not ok or self.pm[k] < 1) else xround(r['feeu'] * nu(self.pd[k]) / nn) - base for k in range(NPT)]
            r['g'] = [0.0 if (not ok or n == 0 or self.pm[k] < 1) else r['q'] * max(0, min(self.pd[k] + 1, r['d2']) - max(r['d1'], m.open))
                      for k in range(NPT)]
            mo = r['mi2'] if (ok and 1 <= r['mi2'] <= min(m.last, N_MON)) else 0
            r['mo'] = mo
            cm1, cm0 = r['c'][self.mo], r['c'][self.mo - 1]
            gm1, gm0 = r['g'][self.mo], r['g'][self.mo - 1]
            r.update(cm1=cm1, cm0=cm0, gm1=gm1, gm0=gm0, rvm=cm1 - cm0, rvy=cm1 - r['c'][0], ntm=gm1 - gm0, nty=gm1 - r['g'][0])
            r['othm'] = r['othu'] if (mo > 0 and mo == self.vm) else 0.0
            r['commm'] = r['commu'] if (mo > 0 and mo == self.vm) else 0.0
            yin = mo >= self.ys and mo <= self.t1 and mo > 0
            r['othy'] = r['othu'] if yin else 0.0
            r['commy'] = r['commu'] if yin else 0.0
            oc = lambda t: (r['othu'] - r['commu']) if (1 <= mo <= t) else 0.0
            r['ar_y0'] = r['c'][0] + oc(self.y0)
            r['ar_m0'] = cm0 + oc(self.t0)
            r['ar_m1'] = cm1 + oc(self.t1)
            if not ok:
                r['ml'] = 0
            elif n == 0:
                r['ml'] = r['mi1']
            else:
                r['ml'] = m.mon(r['d2'] - 1)
            r['lf'] = 1 if (ok and self.cur >= 1 and r['mi1'] <= self.cur and r['ml'] >= self.cur) else 0
            lc += r['lf']
            r['lc'] = lc
        dc = 0
        for r in m.zs:
            r['df'] = 1 if (r['ok'] == 1 and abs(r['dep']) > 0.005) else 0
            dc += r['df']
            r['dc'] = dc

    # ---------------------------------------------------------------- 公寓租约：租金按天分到月份
    def _leases(self):
        m = self.m
        lc = dc = 0
        for r in m.gy:
            ok = r['ok'] == 1
            R = r['rentu']
            r['c'] = [0.0 if (not ok or self.pm[k] < 1) else xround(R * m.frac(r, min(self.pd[k], r['e']))) - r['base'] for k in range(NPT)]
            r['g'] = [0 if (not ok or self.pm[k] < 1) else max(0, min(self.pd[k], r['e']) - max(r['s'], m.open) + 1) for k in range(NPT)]
            cm1, cm0 = r['c'][self.mo], r['c'][self.mo - 1]
            gm1, gm0 = r['g'][self.mo], r['g'][self.mo - 1]
            r.update(cm1=cm1, cm0=cm0, gm1=gm1, gm0=gm0, rvm=cm1 - cm0, rvy=cm1 - r['c'][0], ldm=gm1 - gm0, ldy=gm1 - r['g'][0])
            r['ar_y0'], r['ar_m0'], r['ar_m1'] = r['c'][0], cm0, cm1
            r['lf'] = 1 if ok else 0
            lc += r['lf']
            r['lc'] = lc
            r['df'] = 1 if (ok and abs(r['dep']) > 0.005) else 0
            dc += r['df']
            r['dc'] = dc

    # ---------------------------------------------------------------- 资产：折旧
    def _assets(self):
        m = self.m
        for r in m.zc:
            ok = r['ok'] == 1
            d, f = r['dmo'], r['dfrac']

            def acc(t):
                if not ok:
                    return 0.0
                if d > 0 and t >= d:
                    return xround((1 - f) * (r['preu'] + m.Cf(r, t)))
                if r['op'] == 1 or t >= r['mi']:
                    return r['preu'] + m.Cf(r, t)
                return 0.0

            def gross(t):
                if not ok:
                    return 0.0
                g = r['costu'] if (r['op'] == 1 or t >= r['mi']) else 0.0
                return g - (r['dg'] if (d > 0 and t >= d) else 0.0)

            def depcum(t):
                v = acc(t)
                if ok and (r['op'] == 1 or t >= r['mi']):
                    v -= r['preu']
                if d > 0 and d <= t:
                    v += r['da']
                return v
            r['depcum'] = depcum
            for key, t in (('y0', self.y0), ('m0', self.t0), ('m1', self.t1)):
                r[f'acc_{key}'] = acc(t)
                r[f'gr_{key}'] = gross(t)
                r[f'dc_{key}'] = depcum(t)
            for k in range(1, 13):
                t = self.base + k
                r[f'dp{k}'] = 0.0 if (t < 1 or t > N_MON) else depcum(t) - (0.0 if t - 1 < 1 else depcum(t - 1))

    # ---------------------------------------------------------------- 费用登记：分摊
    def _fees(self):
        m = self.m
        for r in m.fy:
            ok = r['ok'] == 1
            a = N(r['amt'])

            def am(t):
                if not ok or r['nu'] == 1:
                    return 0.0
                t = min(t, m.last)
                if t < r['mi']:
                    return 0.0
                if t >= r['mi'] + r['nu'] - 1:
                    return a
                return xround(a / r['nu']) * (t - r['mi'] + 1)
            for key, t in (('y0', self.y0), ('m0', self.t0), ('m1', self.t1)):
                r[f'am_{key}'] = am(t)
            for k in range(1, 13):
                t = self.base + k
                r[f'am{k}'] = 0.0 if (t < 1 or t > N_MON) else am(t) - (0.0 if t - 1 < 1 else am(t - 1))
            r['nm1'] = r['cat_i'] * 1000 + r['mi'] if (ok and r['nu'] == 1) else 0

    # ---------------------------------------------------------------- 房间底稿
    def _rooms(self):
        m = self.m
        self.fjd = []
        for i, rm in enumerate(m.room, 1):
            ok = rm['ok'] == 1
            st = max(m.open, N(rm['start']))
            sp = N(rm['stop']) - 1 if N(rm['stop']) > 0 else FAR * 10
            a = [0 if (not ok or self.pm[k] < 1) else max(0, min(self.pd[k], sp) - st + 1) for k in range(NPT)]
            d = dict(i=i, ok=1 if ok else 0, seg=rm['seg_i'] if ok else 0, st=st, sp=sp, a=a)
            d['am1'], d['am0'] = a[self.mo], a[self.mo - 1]
            d['avm'] = d['am1'] - d['am0']
            d['avy'] = d['am1'] - a[0]
            for key, src in (('nm', 'ntm'), ('ny', 'nty'), ('fm', 'rvm'), ('fy', 'rvy')):
                d[key] = sum(r[src] for r in m.zs if r['r'] == i) if ok else 0.0
            for key, src in (('ldm', 'ldm'), ('ldy', 'ldy'), ('lrm', 'rvm'), ('lry', 'rvy')):
                d[key] = sum(r[src] for r in m.gy if r['r'] == i) if ok else 0.0
            self.fjd.append(d)

    # ---------------------------------------------------------------- 月度底稿
    def lsum(self, keys=None, kfilter=None, months=None, slots=None, sign=None):
        out = 0.0
        for src, i, X, key, amt, mo in self.m.lines:
            if slots is not None and (src, X) not in slots:
                continue
            if keys is not None and key not in keys:
                continue
            if kfilter is not None and not kfilter(key):
                continue
            if months is not None and not months(mo):
                continue
            if sign == '>0' and not amt > 0:
                continue
            if sign == '<0' and not amt < 0:
                continue
            out += amt
        return out

    def _ydd(self):
        m = self.m
        self.ydd = []
        for i in range(13):
            lo = 1 if i == 0 else self.base + i
            hi = self.y0 if i == 0 else self.base + i
            v = lo >= 1 and hi >= lo and lo <= N_MON
            inm = lambda mo, lo=lo, hi=hi: lo <= mo <= hi
            row = dict(r=i, lo=lo, hi=hi, v=1 if v else 0)
            b, s = {}, {}
            for pk in PL_KEYS:
                for sg in (1, 2, 3):
                    key = K[pk] * E4 + sg
                    b[(pk, sg)] = self.lsum({key}, months=inm, slots=PL_SLOTS) if v else 0.0
                    s[(pk, sg)] = xround(self.sys_part(pk, sg, i, lo, hi)) if v else 0.0
            row['b'], row['s'] = b, s
            row['pl'] = sum(b.values()) + sum(s.values())
            row['np'] = -row['pl']
            for sg in (1, 2, 3):
                row[f'sp{sg}'] = -sum(b[(pk, sg)] + s[(pk, sg)] for pk in PL_KEYS if pk != 'itax')
                row[f'rv{sg}'] = -sum(b[(pk, sg)] + s[(pk, sg)] for pk in ('rev', 'orev'))
            row['itx'] = sum(b[('itax', sg)] + s[('itax', sg)] for sg in (1, 2, 3))
            for sg in (1, 2):
                for key, rows in (('fee', m.zs), ('rent', m.gy)):
                    row[f'{key}{sg}'] = (sum(r['c'][i] for r in rows if r['seg_i'] == sg) -
                                         (0.0 if i == 0 else sum(r['c'][i - 1] for r in rows if r['seg_i'] == sg))) if v else 0.0
                row[f'oth{sg}'] = sum(r['othu'] for r in m.zs if r['seg_i'] == sg and lo <= r['mo'] <= hi) if v else 0.0
                row[f'comm{sg}'] = sum(r['commu'] for r in m.zs if r['seg_i'] == sg and lo <= r['mo'] <= hi) if v else 0.0
                row[f'av{sg}'] = (sum(d['a'][i] for d in self.fjd if d['seg'] == sg) -
                                  (0 if i == 0 else sum(d['a'][i - 1] for d in self.fjd if d['seg'] == sg))) if v else 0
                row[f'sn{sg}'] = (sum(r['g'][i] for r in m.zs if r['seg_i'] == sg) -
                                  (0 if i == 0 else sum(r['g'][i - 1] for r in m.zs if r['seg_i'] == sg))) if v else 0
                row[f'ld{sg}'] = (sum(r['g'][i] for r in m.gy if r['seg_i'] == sg) -
                                  (0 if i == 0 else sum(r['g'][i - 1] for r in m.gy if r['seg_i'] == sg))) if v else 0
                row[f'oc{sg}'] = sum(1 for r in m.zs if r['seg_i'] == sg and r['ok'] == 1 and lo <= r['mi1'] <= hi) if v else 0
            if i == 0:
                row['sh1'], row['al'] = 0.0, 0
            else:
                rv1, rv2 = max(0.0, row['rv1']), max(0.0, row['rv2'])
                av1, av2 = row['av1'], row['av2']
                code = m.alloc
                if code == 4:
                    row['sh1'] = m.ratio
                elif code == 2 and rv1 + rv2 > 0.005:
                    row['sh1'] = rv1 / (rv1 + rv2)
                elif code == 3 and av1 + av2 > 0:
                    row['sh1'] = av1 / (av1 + av2)
                else:
                    row['sh1'] = 0.0
                row['al'] = 1 if (code == 4 or (code == 2 and rv1 + rv2 > 0.005) or (code == 3 and av1 + av2 > 0)) else 0
            row['a1'] = xround(row['sp3'] * row['al'] * row['sh1'])
            row['a2'] = xround(row['sp3'] * row['al']) - row['a1']
            row['wd'] = self.lsum({K['div'] * E4}, months=inm, slots={('zj', 'B')}) if v else 0.0
            self.ydd.append(row)

    def sys_part(self, pk, sg, i, lo, hi):
        m = self.m
        key = K[pk] * E4 + sg
        out = 0.0
        if pk in DEP_KM:
            out += sum((r['dc_y0'] if i == 0 else r[f'dp{i}']) for r in m.zc if r['pk'] == key)
        out += sum((r['am_y0'] if i == 0 else r[f'am{i}']) for r in m.fy if r['pk'] == key)
        if pk == 'rev' and sg in (1, 2):
            for rows in (m.zs, m.gy):
                cur = sum(r['c'][i] for r in rows if r['seg_i'] == sg)
                prev = 0.0 if i == 0 else sum(r['c'][i - 1] for r in rows if r['seg_i'] == sg)
                out -= cur - prev
        if pk == 'orev' and sg in (1, 2):
            out -= sum(r['othu'] for r in m.zs if r['seg_i'] == sg and lo <= r['mo'] <= hi)
        if pk == 'sell' and sg in (1, 2):
            out += sum(r['commu'] for r in m.zs if r['seg_i'] == sg and lo <= r['mo'] <= hi)
        return out

    def yv(self, pk, sg, which):
        """月度底稿 b+s of a 科目 / 业态: which 'm' 本月、'y' 本年累计、k 第 k 个月"""
        rows = self._which(which)
        return sum(self.ydd[i]['b'][(pk, sg)] + self.ydd[i]['s'][(pk, sg)] for i in rows)

    def ycol(self, col, which):
        rows = self._which(which)
        return sum(self.ydd[i][col] for i in rows)

    def _which(self, which):
        if which == 'm':
            return [self.mo]
        if which == 'y':
            return [i for i in range(1, 13) if i <= self.mo]
        return [which]

    # ---------------------------------------------------------------- 往来底稿
    def _wl(self):
        m = self.m
        qc = m.qcsum
        self.wl = []
        PT = (('y0', self.y0), ('m0', self.t0), ('m1', self.t1))
        for i in range(N_DW + 1):
            u = m.unit[i - 1] if i > 0 else None
            ok = 1 if i == 0 else u['ok']
            ti = 0 if i == 0 else u['type_i']
            kh = K['ap'] if i == 0 else u['kh']
            d = dict(p=i, ok=ok, ti=ti, kh=kh)
            if ok:
                d['h0'] = 0.0 if i == 0 else N(u['ar0']) - N(u['ap0'])
                d['d0'] = 0.0 if i == 0 else -N(u['dep0'])
                d['o0'] = (qc(5) - qc(6)) if i == 0 else N(u['o0'])
                d['l0'] = -qc(7) if i == 0 else -N(u['ln0'])
            else:
                d['h0'] = d['d0'] = d['o0'] = d['l0'] = 0.0
            for kind, key, slots in (('h', kh * E4 + i, H_SLOTS), ('d', K['dep'] * E4 + i, D_SLOTS), ('o', K['oth'] * E4 + i, O_SLOTS),
                                     ('l', K['loan'] * E4 + i, O_SLOTS)):
                for pt, tt in PT:
                    if not ok:
                        d[f'{kind}_{pt}'] = 0.0
                        continue
                    v = d[f'{kind}0'] + self.lsum({key}, months=lambda mo, tt=tt: 1 <= mo <= tt, slots=slots)
                    if kind == 'h' and i > 0:
                        v += sum(r[f'ar_{pt}'] for r in m.zs if r['p'] == i) + sum(r[f'ar_{pt}'] for r in m.gy if r['p'] == i)
                    d[f'{kind}_{pt}'] = v
            if i > 0 and ok:
                d['bm'] = (sum(r['rvm'] + r['othm'] - r['commm'] for r in m.zs if r['p'] == i) + sum(r['rvm'] for r in m.gy if r['p'] == i))
                d['by'] = (sum(r['rvy'] + r['othy'] - r['commy'] for r in m.zs if r['p'] == i) + sum(r['rvy'] for r in m.gy if r['p'] == i))
            else:
                d['bm'] = d['by'] = 0.0
            d['cm'] = self.lsum({kh * E4 + i}, months=lambda mo: mo == self.vm, slots={('zj', 'B')}) if (ok and self.vm) else 0.0
            d['cy'] = self.lsum({kh * E4 + i}, months=lambda mo: self.ys <= mo <= self.t1, slots={('zj', 'B')}) if (ok and self.t1 >= 1) else 0.0
            for pt, _tt in PT:
                h = d[f'h_{pt}']
                cust = ti in (1, 3)
                d[f'ar_{pt}'] = max(0.0, h) if 1 <= ti <= 3 else 0.0
                d[f'adv_{pt}'] = max(0.0, -h) if cust else 0.0
                d[f'pre_{pt}'] = max(0.0, h) if (ti == 0 or ti >= 4) else 0.0
                d[f'ap_{pt}'] = 0.0 if cust else max(0.0, -h)
            self.wl.append(d)

    # ---------------------------------------------------------------- 账户底稿
    def _zh(self):
        m = self.m
        self.zh = []
        for i, a in enumerate(m.acc, 1):
            ok = a['ok'] == 1
            k = (K[ACC_KM[max(1, a['t'])]] * E4 + i) if ok else 0
            op = a['openv'] if ok else 0.0
            d = dict(i=i, ok=1 if ok else 0, k=k, open=op)
            for pt, tt in (('y0', self.y0), ('m0', self.t0), ('m1', self.t1)):
                d[f'b_{pt}'] = (op + self.lsum({k}, months=lambda mo, tt=tt: 1 <= mo <= tt, slots=CASH_SLOTS)) if ok else 0.0
            vm = self.vm
            yin = lambda mo: self.ys <= mo <= self.t1
            d['im'] = self.lsum({k}, months=lambda mo: mo == vm, slots=CASH_SLOTS, sign='>0') if (ok and vm) else 0.0
            d['om'] = -self.lsum({k}, months=lambda mo: mo == vm, slots=CASH_SLOTS, sign='<0') if (ok and vm) else 0.0
            d['iy'] = self.lsum({k}, months=yin, slots=CASH_SLOTS, sign='>0') if (ok and self.t1 >= 1) else 0.0
            d['oy'] = -self.lsum({k}, months=yin, slots=CASH_SLOTS, sign='<0') if (ok and self.t1 >= 1) else 0.0
            self.zh.append(d)

    # ---------------------------------------------------------------- 科目底稿
    def _kmd(self):
        m = self.m
        keys = [k for k, *_x in KM]
        qc = m.qcsum
        ar_units = [u for u in m.unit if u['ok']]
        op = {}
        for i, k in enumerate(keys):
            if k == 'cash':
                v = sum(a['openv'] for a in m.acc if a['ok'] and a['t'] == 1)
            elif k == 'bank':
                v = sum(a['openv'] for a in m.acc if a['ok'] and a['t'] == 2)
            elif k == 'ocash':
                v = sum(a['openv'] for a in m.acc if a['ok'] and a['t'] in (3, 4, 5, 6))
            elif k == 'ar':
                v = sum(N(u['ar0']) - N(u['ap0']) for u in ar_units if u['kh'] == K['ar'])
            elif k == 'ap':
                v = sum(N(u['ar0']) - N(u['ap0']) for u in ar_units if u['kh'] == K['ap'])
            elif k == 'dep':
                v = -sum(N(u['dep0']) for u in ar_units)
            elif k == 'oth':
                v = sum(N(u['o0']) for u in ar_units) + qc(5) - qc(6)
            elif k == 'loan':
                v = -sum(N(u['ln0']) for u in ar_units) - qc(7)
            elif k == 'fa':
                v = sum(r['costu'] for r in m.zc if r['op'] == 1 and r['ok'] == 1)
            elif k == 'acd':
                v = -sum(r['preu'] for r in m.zc if r['op'] == 1 and r['ok'] == 1)
            elif k == 'pay':
                v = -sum(N(e['w0']) for e in m.emp if e['ok'])
            elif k == 'ppd':
                v = qc(4)
            elif k == 'tax':
                v = -qc(2)
            elif k == 'wh':
                v = -qc(3)
            elif k == 'cap':
                v = -qc(1)
            elif k == 're':
                v = -sum(op[kk] for kk in keys[:i] if kk != 're')
            else:
                v = 0.0
            op[k] = v
        self.km_op = op
        yd = self.ydd
        ynp = lambda upto: sum(yd[i]['np'] for i in range(1, 13) if i <= upto)
        ywd = lambda upto: sum(yd[i]['wd'] for i in range(1, 13) if i <= upto)
        PT = (('y0', self.y0), ('m0', self.t0), ('m1', self.t1))
        self.kmd = {}
        for i, k in enumerate(keys):
            ki = i + 1
            kr = lambda key, ki=ki: ki * E4 <= key < (ki + 1) * E4
            d = dict(op=op[k])
            for pt, tt in PT:
                if k in PL_KEYS:
                    d[f'b_{pt}'] = 0.0
                elif k in ('ytd', 're', 'div'):
                    upto = {'y0': 0, 'm0': self.mo - 1, 'm1': self.mo}[pt]
                    dec = {'y0': True, 'm0': False, 'm1': self.mo == 12}[pt]
                    if k == 'ytd':
                        d[f'b_{pt}'] = 0.0 if (tt < 1 or dec) else -ynp(upto)
                    elif k == 'div':
                        d[f'b_{pt}'] = 0.0 if (tt < 1 or dec) else ywd(upto)
                    else:
                        d[f'b_{pt}'] = op['re'] - (0.0 if tt < 1 else yd[0]['np'] - yd[0]['wd'] + ((ynp(upto) - ywd(upto)) if dec else 0.0))
                else:
                    v = op[k]
                    if tt >= 1:
                        v += self.lsum(kfilter=kr, months=lambda mo, tt=tt: 1 <= mo <= tt)
                        if k == 'ar':
                            v += sum(r[f'ar_{pt}'] for r in m.zs) + sum(r[f'ar_{pt}'] for r in m.gy)
                        elif k == 'acd':
                            v -= sum(r[f'dc_{pt}'] for r in m.zc)
                        elif k == 'ppd':
                            v -= sum(r[f'am_{pt}'] for r in m.fy)
                    d[f'b_{pt}'] = v
            vm = self.vm
            yin = lambda mo: self.ys <= mo <= self.t1
            if vm:
                d['dm'] = self.lsum(kfilter=kr, months=lambda mo: mo == vm, sign='>0') + self.sysm(k, 1)
                d['cm'] = -self.lsum(kfilter=kr, months=lambda mo: mo == vm, sign='<0') + self.sysm(k, -1)
            else:
                d['dm'] = d['cm'] = 0.0
            if self.t1 >= 1:
                d['dy'] = self.lsum(kfilter=kr, months=yin, sign='>0') + self.sysy(k, 1)
                d['cy'] = -self.lsum(kfilter=kr, months=yin, sign='<0') + self.sysy(k, -1)
            else:
                d['dy'] = d['cy'] = 0.0
            self.kmd[k] = d

    def sysm(self, k, sign):
        m = self.m
        pos = (lambda v: max(0.0, v)) if sign > 0 else (lambda v: max(0.0, -v))
        yd = self.ydd[self.mo]
        if k in PL_KEYS:
            out = sum(pos(yd['s'][(k, sg)]) for sg in (1, 2, 3))
            out += sum(pos(-(yd['b'][(k, sg)] + yd['s'][(k, sg)])) for sg in (1, 2, 3))
            return out
        if k == 'ar':
            return (sum(r['rvm'] + r['othm'] for r in m.zs) + sum(r['rvm'] for r in m.gy)) if sign > 0 else sum(r['commm'] for r in m.zs)
        if k == 'acd':
            return pos(-(sum(r['dc_m1'] for r in m.zc) - sum(r['dc_m0'] for r in m.zc)))
        if k == 'ppd':
            return pos(-(sum(r['am_m1'] for r in m.fy) - sum(r['am_m0'] for r in m.fy)))
        if k in ('ytd', 're', 'div'):
            return self.ana_m(k, sign)
        return 0.0

    def sysy(self, k, sign):
        m = self.m
        rows = [self.ydd[i] for i in range(1, 13) if i <= self.mo]
        if k in PL_KEYS:
            out = 0.0
            for sg in (1, 2, 3):
                for yd in rows:
                    sv, bv = yd['s'][(k, sg)], yd['b'][(k, sg)]
                    if sign > 0:
                        out += max(0.0, sv) + (-(bv + sv) if (bv + sv) < 0 else 0.0)
                    else:
                        out += (-sv if sv < 0 else 0.0) + ((bv + sv) if (bv + sv) > 0 else 0.0)
            return out
        if k == 'ar':
            return (sum(r['rvy'] + r['othy'] for r in m.zs) + sum(r['rvy'] for r in m.gy)) if sign > 0 else sum(r['commy'] for r in m.zs)
        if k == 'acd':
            return 0.0 if sign > 0 else sum(r['dc_m1'] for r in m.zc) - sum(r['dc_y0'] for r in m.zc)
        if k == 'ppd':
            return 0.0 if sign > 0 else sum(r['am_m1'] for r in m.fy) - sum(r['am_y0'] for r in m.fy)
        if k in ('ytd', 're', 'div'):
            return self.ana_y(k, sign)
        return 0.0

    def _ynp(self, upto):
        return sum(self.ydd[i]['np'] for i in range(1, 13) if i <= upto)

    def _ywd(self, upto):
        return sum(self.ydd[i]['wd'] for i in range(1, 13) if i <= upto)

    def ana_m(self, k, sign):
        np_ = self.ydd[self.mo]['np']
        pos = (lambda v: max(0.0, v)) if sign > 0 else (lambda v: max(0.0, -v))
        dec = self.mo == 12
        if k == 'ytd':
            return pos(-np_) + (pos(self._ynp(12)) if dec else 0.0)
        if k == 're':
            return (pos(-self._ynp(12)) + pos(self._ywd(12))) if dec else 0.0
        return pos(-self._ywd(12)) if dec else 0.0

    def ana_y(self, k, sign):
        if k == 'ytd':
            rows = [self.ydd[i]['np'] for i in range(1, 13) if i <= self.mo]
            close = sum(-v for v in rows if v < 0) if sign > 0 else sum(v for v in rows if v > 0)
            ye = 0.0
            if self.mo == 12:
                ye = max(0.0, self._ynp(12)) if sign > 0 else max(0.0, -self._ynp(12))
            return close + ye
        return self.ana_m(k, sign)

    # ---------------------------------------------------------------- 凭证底稿（选的月份）
    def _pzd(self):
        m = self.m
        vm = self.vm
        self.sys = []
        sel = self.ydd[self.mo]
        zs, gy, zc, fy = m.zs, m.gy, m.zc, m.fy
        L = []
        for p in range(1, N_DW + 1):
            L.append((1, K['ar'] * E4 + p, sum(r['rvm'] + r['othm'] for r in zs if r['p'] == p)))
        for s in (1, 2):
            L.append((1, K['rev'] * E4 + s, -sum(r['rvm'] for r in zs if r['seg_i'] == s)))
            L.append((1, K['orev'] * E4 + s, -sum(r['othm'] for r in zs if r['seg_i'] == s)))
        for s in (1, 2):
            L.append((2, K['sell'] * E4 + s, sum(r['commm'] for r in zs if r['seg_i'] == s)))
        for p in range(1, N_DW + 1):
            L.append((2, K['ar'] * E4 + p, -sum(r['commm'] for r in zs if r['p'] == p)))
        for p in range(1, N_DW + 1):
            L.append((3, K['ar'] * E4 + p, sum(r['rvm'] for r in gy if r['p'] == p)))
        for s in (1, 2):
            L.append((3, K['rev'] * E4 + s, -sum(r['rvm'] for r in gy if r['seg_i'] == s)))
        for pk in DEP_KM:
            for s in (1, 2, 3):
                key = K[pk] * E4 + s
                L.append((4, key, sum(r['dc_m1'] - r['dc_m0'] for r in zc if r['pk'] == key)))
        for ci in range(1, len(ASSET_CLS) + 1):
            L.append((4, K['acd'] * E4 + ci, -sum(r['dc_m1'] - r['dc_m0'] for r in zc if r['cls_i'] == ci)))
        for pk in PL_KEYS:
            for s in (1, 2, 3):
                key = K[pk] * E4 + s
                L.append((5, key, sum(r['am_m1'] - r['am_m0'] for r in fy if r['pk'] == key)))
        L.append((5, K['ppd'] * E4, -(sum(r['am_m1'] for r in fy) - sum(r['am_m0'] for r in fy))))
        for pk in PL_KEYS:
            for s in (1, 2, 3):
                L.append((6, K[pk] * E4 + s, -(sel['b'][(pk, s)] + sel['s'][(pk, s)])))
        L.append((6, K['ytd'] * E4, sel['pl']))
        ynp, ywd = self._ynp(12), self._ywd(12)
        dec = self.mo == 12
        L.append((7, K['ytd'] * E4, ynp if dec else 0.0))
        L.append((7, K['re'] * E4, -ynp if dec else 0.0))
        L.append((7, K['re'] * E4, ywd if dec else 0.0))
        L.append((7, K['div'] * E4, -ywd if dec else 0.0))
        ln_prev = None
        ln = 0
        for t, key, f in L:
            amt = 0.0 if vm == 0 else xround(f)
            nz = 1 if abs(amt) > 0.005 else 0
            ln = (ln if ln_prev == t else 0) + nz
            ln_prev = t
            self.sys.append(dict(t=t, k=key, amt=amt, nz=nz, ln=ln, lk=t * 1000 + ln if nz else 0))
        # 这个月每一类几张
        rank = {}
        for src, rows, vmk in (('zj', m.zj, None), ('zc', m.zc, 'A'), ('zc7', m.zc, 'D'), ('fy', m.fy, None), ('wt', m.wt, None),
                               ('gz', m.gz, None), ('sg', m.sg, None)):
            out, cnt = [], {}
            for j, r in enumerate(rows):
                if src == 'zj':
                    mo = r['mi'] if r['ok'] == 1 else 0
                elif src == 'zc':
                    mo = r['mi'] if (r['ok'] == 1 and r['op'] == 0) else 0
                elif src == 'zc7':
                    mo = r['dmo'] if r['ok'] == 1 else 0
                elif src == 'sg':
                    mo = r['mi'] if (r['ok'] == 1 and r['ln'] == 1) else 0
                else:
                    mo = r['mi'] if r['ok'] == 1 else 0
                if mo:
                    cnt[mo] = cnt.get(mo, 0) + 1
                    out.append((j, mo, cnt[mo]))
                else:
                    out.append((j, 0, 0))
            rank[src] = out
        self.rank = rank
        cntm = lambda src: sum(1 for j, mo, vr in rank[src] if mo == vm and vm)
        self.nji = cntm('zj')
        srcs = ['zc', 'zc7', 'fy', 'wt', 'gz', 'sg']
        self.ntype = [cntm(s_) for s_ in srcs] + [(1 if (vm and any(x['nz'] for x in self.sys if x['t'] == st)) else 0)
                                                 for st in range(1, len(SYS_T) + 1)]
        self.ecum = []
        c = 0
        for n_ in self.ntype:
            c += n_
            self.ecum.append(c)
        self.nzh = c
        # 每一张凭证
        self.vouchers = []
        for h in range(1, (self.nji + self.nzh) + 1):
            if h <= self.nji:
                j = [jj for jj, mo, vr in rank['zj'] if mo == vm and vr == h][0]
                r = m.zj[j]
                self.vouchers.append(dict(h=h, zi=1, T=0, j=j + 1, vno=f'记-{h:03d}', dt=r['du'],
                                          dr=max(0, r['aA']) + max(0, r['aB']), cr=max(0, -r['aA']) + max(0, -r['aB']), gk=0))
                continue
            hh = h - self.nji
            T = sum(1 for e in self.ecum if e < hh) + 1
            rk = hh - (0 if T == 1 else self.ecum[T - 2])
            dt = self.eod
            gk = 0
            if T <= len(SRC_T):
                src = srcs[T - 1]
                j = [jj for jj, mo, vr in rank[src] if mo == vm and vr == rk][0]
                rows = {'zc': m.zc, 'zc7': m.zc, 'fy': m.fy, 'wt': m.wt, 'gz': m.gz, 'sg': m.sg}[src]
                r = rows[j]
                if src in ('zc', 'fy', 'wt', 'sg'):
                    dt = r['du']
                slots = {'zc': 'AB', 'zc7': 'CDE', 'fy': 'AB', 'wt': 'AB', 'gz': 'ABC'}.get(src)
                ls = [x for x in m.lines if x[0] == src[:2] and x[1] == j]
                if src == 'sg':
                    gk = r['gk']
                    amts = [x['amt'] for x in m.sg if x['gk'] == gk and x['ok'] == 1]
                    dr = sum(a for a in amts if a > 0)
                    cr = -sum(a for a in amts if a < 0)
                else:
                    amts = [x[4] for x in ls if x[2] in slots]
                    dr = sum(max(0, a) for a in amts)
                    cr = sum(max(0, -a) for a in amts)
                jj = j + 1
            else:
                st = T - len(SRC_T)
                amts = [x['amt'] for x in self.sys if x['t'] == st]
                dr = sum(a for a in amts if a > 0)
                cr = -sum(a for a in amts if a < 0)
                jj = 0
            self.vouchers.append(dict(h=h, zi=2, T=T, j=jj, vno=f'转-{hh:03d}', dt=dt, dr=dr, cr=cr, gk=gk))
