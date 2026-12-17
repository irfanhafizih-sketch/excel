"""A118 test model (第二版), part 2: the report book worked out from tmodel118.Entry for one view (首页 year / month, the selectors of the
statements and lists): 列表 names, the local columns of the mirrors, 维修单底稿, 月度底稿, 管理费底稿, 往来底稿, 账户底稿, 对账底稿.
treport118 compares every visible report with these."""
import datetime as dt
import math
from layout118 import *
from tmodel118 import (TR, gen, N, isnum, serial, xround, ymd, match, low, countif_eq, EPOCH)
import rbase118 as RB

T = CT


def edate(s, months):
    d = ymd(s)
    y, m = d.year, d.month + months
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    import calendar
    day = min(d.day, calendar.monthrange(y, m)[1])
    return serial(dt.date(y, m, day))


def date_(y, m, d):
    """Excel DATE(y, m, d) with month / day overflow"""
    yy = y + (m - 1) // 12
    mm = (m - 1) % 12 + 1
    return serial(dt.date(yy, mm, 1)) + d - 1


def cumlist(flags):
    out, n = [], 0
    for f in flags:
        n += 1 if f else 0
        out.append(n)
    return out


def kth_rows(flags):
    """1-based indexes of the flagged rows (the k-th row of a list is kth_rows[k-1])"""
    return [i for i, f in enumerate(flags, 1) if f]


class Report:
    def __init__(self, en, view):
        self.en = en
        self.v = view or {}
        self._sel()
        self._zj_base()
        self._dd_base()
        self._zj_oid()
        self._wl_base()
        self._gl()
        self._md()
        self._wl_m()
        self._dd_rest()
        self._wl_ages()
        self._sel2()
        self._zj_sel()
        self._js_sel()
        self._small_sel()
        self._fp_sel()
        self._zd()
        self._dd_sel()
        self._zh()
        self._dz()

    # ------------------------------------------------------------------ 列表 (首页选的年月)
    def _sel(self):
        en, v = self.en, self.v
        self.open = en.open
        self.last_mi = max(1, en.last_mi)
        self.last_day = en.last_day
        e = ymd(edate(en.open, self.last_mi - 1))
        y = v.get('year')
        m = v.get('month')
        self.year = int(y) if y is not None else e.year
        if m is not None:
            self.month = max(1, min(12, int(m)))
        elif y is not None:
            self.month = e.month if int(y) == e.year else 12
        else:
            self.month = e.month
        o = ymd(en.open)
        self.end_i = (self.year - o.year) * 12 + self.month - o.month + 1          # 月末序
        self.ybase = (self.year - o.year) * 12 + 0 - o.month + 1                  # 年基序
        self.ystart0 = max(0, self.ybase)                                           # 年初序
        self.ystart = max(1, self.ystart0 + 1)                                      # 年起序
        self.cur = self.end_i if 1 <= self.end_i <= N_MON else -1                   # 本月序
        self.mo = max(0, min(N_MON, self.end_i))                                    # 末序
        self.prev = max(0, min(self.mo, self.end_i - 1))                           # 上月末序
        self.mend = date_(self.year, self.month + 1, 0)
        self.mstart = date_(self.year, self.month, 1)
        self.ystart_d = date_(self.year, 1, 1)
        self.pname = f'{self.year}年{self.month}月'
        self.name = en.name or '汽修厂'

    def months(self):
        """(m, 月序 or None) of the 12 months of the year picked (None: before 开账 or after 末序)"""
        out = []
        for m in range(1, 13):
            mi = self.ybase + m
            out.append((m, mi if 1 <= mi <= self.mo else None))
        return out

    def up(self, mi, t):
        return 1 <= mi <= t

    def yr(self, mi):
        return self.ystart <= mi <= self.mo

    # ------------------------------------------------------------------ 流水镜像 (local columns that do not depend on the selectors)
    def _zj_base(self):
        en = self.en
        js = en.js
        for x in en.zj:
            g = x['row'].get
            ct, eff, net = x['ct'], x['eff'], x['net']
            x['party_t'] = gen(g('party'))
            # 记给谁：收钱没填往来单位、填了车牌：这台车在这一天以前最近一张计入的结算单的付款方
            xo = 0
            if ct == T['收款'] and TR(g('party')) == '' and x['kk'] != '':
                c = [y['rd'] for y in js if y['ok'] and low(y['pkc']) == low(x['kk']) and y['rd'] <= x['du']]
                d1 = max(c) if c else 0
                if d1 > 0:
                    key = f"{x['kk']}|{gen(d1)}"
                    xo = match([y['pkd'] for y in js], key) or 0
            x['xo'] = xo
            pua = x['pu']
            x['pua'] = pua
            x['pur'] = (js[xo - 1]['pa'] if js[xo - 1]['pa'] > 0 else pua) if xo > 0 and pua > 0 else pua
            x['nx'] = 1 if x['ok'] and ct == T['收款'] and TR(g('party')) == '' and x['kk'] != '' and xo == 0 and pua > 0 else 0
            x['rin'] = x['inc'] + (x['outp'] if x['peer_i'] > 0 else 0) if x['ok'] else 0
            x['rout'] = x['outp'] + (x['inc'] if x['peer_i'] > 0 else 0) if x['ok'] else 0
            x['hn'] = net + x['dsc'] if eff == T['收款'] else (net - x['dsc'] if eff == T['付款'] else 0)
            x['on'] = net if eff == T['往来款'] else 0
            x['gin'] = net if eff == T['保险管理费'] and net > 0 else 0
            x['gout'] = -net if eff == T['保险管理费'] and net < 0 else 0
            x['wg'] = -net if eff == T['发工资'] else 0
            x['pl'] = net if eff == T['损益'] else 0
            x['lb'] = net if eff == T['借款'] else 0
            x['lp'] = -net - x['intr'] if eff == T['还贷款'] else 0
            x['sh'] = net if eff == T['股东'] else 0
            x['fa'] = -net if eff == T['资产购置'] else 0
            x['pj'] = -net if eff == T['配件采购'] else 0
            x['tu'] = net if eff == T['内部调账'] and x['peer_i'] == 0 else 0
            x['dq'] = net if x['ok'] and eff == 0 else 0
            x['rcv'] = net + x['dsc'] if eff == T['收款'] else 0
            x['rcvn'] = net if eff == T['收款'] else 0
            x['pay'] = -x['hn'] if eff == T['付款'] else (-net if eff == T['配件采购'] and x['pur'] > 0 else 0)

    # ------------------------------------------------------------------ 维修单底稿 (basic columns)
    def _dd_base(self):
        en = self.en
        self.dd = []
        for x in en.js:
            if not x['ok']:
                continue
            pu = x['pa']
            ti = en.ptype(pu)
            d = dict(x=x, du=x['rd'], mi=x['mi'], pu=pu, tc=x['tc'], amt=N(x['amt']), cost=N(x['cost']), c=x['c1'] + x['c2'],
                     pk=x['pkc'], plate=x['plate'], model=x['model'], cust=x['cust'], er=x['er'], itxt=x['itxt'],
                     kind=1 if ti == 3 else (2 if ti == 2 else 3))
            d['pkd'] = f"{d['pk']}|{gen(d['du'])}"
            mr = en.dw[max(1, pu) - 1]['mrate'] if en.dw else 0
            d['mf'] = xround(d['amt'] * mr, 2)
            self.dd.append(d)
        self.dd = self.dd[:RB.N_ORD]

    def order_of(self, kk, du):
        """the 维修单底稿 row (1-based) a receipt with plate kk belongs to"""
        c1 = [d['du'] for d in self.dd if low(d['pk']) == low(kk) and d['du'] <= du]
        if c1:
            return match([d['pkd'] for d in self.dd], f'{kk}|{gen(max(c1))}') or 0
        c2 = [d['du'] for d in self.dd if low(d['pk']) == low(kk) and d['du'] > du]
        if c2:
            return match([d['pkd'] for d in self.dd], f'{kk}|{gen(min(c2))}') or 0
        return 0

    def _zj_oid(self):
        for x in self.en.zj:
            x['oid'] = self.order_of(x['kk'], x['du']) if x['eff'] == T['收款'] and x['kk'] != '' else 0

    # ------------------------------------------------------------------ 往来底稿
    def _wl_base(self):
        en = self.en
        zj, js, ys, bl = en.zj, en.js, en.ys, en.bl
        self.wl = []
        for k, d in enumerate(en.dw, 1):
            ok = d['ok'] == 1
            w = dict(k=k, d=d, ok=ok)
            w['h0'] = xround(d['ar0'] - d['ap0'], 2) if ok else 0
            w['o0'] = d['o0'] if ok else 0
            w['m0'] = d['m0'] if ok else 0

            def h_at(t, k=k, w=w):
                return xround(w['h0'] + sum(N(x['amt']) for x in js if x['pa'] == k and self.up(x['mi'], t))
                              + sum(y['hamt'] for y in ys if y['p'] == k and self.up(y['mi'], t))
                              - sum(b['ap'] for b in bl if b['p'] == k and self.up(b['mi'], t))
                              - sum(z['hn'] for z in zj if z['pur'] == k and self.up(z['mi'], t)), 2)
            for key, t in (('hE', self.mo), ('hY', self.ystart0), ('hP', self.prev)):
                w[key] = h_at(t) if ok else 0
            for key, t in (('oE', self.mo), ('oY', self.ystart0)):
                w[key] = xround(w['o0'] - sum(z['on'] for z in zj if z['pur'] == k and self.up(z['mi'], t)), 2) if ok else 0
            mo = lambda mi: mi == self.cur
            w['sm'] = sum(N(x['amt']) for x in js if x['pa'] == k and mo(x['mi']))
            w['sy'] = sum(N(x['amt']) for x in js if x['pa'] == k and self.yr(x['mi']))
            w['ym'] = sum(y['hamt'] for y in ys if y['p'] == k and mo(y['mi']))
            w['yy'] = sum(y['hamt'] for y in ys if y['p'] == k and self.yr(y['mi']))
            w['pjy'] = sum(y['pj'] for y in ys if y['p'] == k and self.yr(y['mi']))
            w['bly'] = sum(b['ap'] for b in bl if b['p'] == k and self.yr(b['mi']))
            w['rm'] = sum(z['hn'] for z in zj if z['pur'] == k and z['eff'] == T['收款'] and mo(z['mi']))
            w['ry'] = sum(z['hn'] for z in zj if z['pur'] == k and z['eff'] == T['收款'] and self.yr(z['mi']))
            w['pm'] = -sum(z['hn'] for z in zj if z['pur'] == k and z['eff'] == T['付款'] and mo(z['mi']))
            w['py'] = -sum(z['hn'] for z in zj if z['pur'] == k and z['eff'] == T['付款'] and self.yr(z['mi']))
            pooled = sum(z['rcv'] for z in zj if z['pur'] == k and z['oid'] == 0 and self.up(z['mi'], self.mo))
            w['pool'] = max(0, xround(pooled - w['h0'], 2)) if ok else 0
            w['unp0'] = max(0, xround(w['h0'] - pooled, 2)) if ok else 0
            up = lambda mi: self.up(mi, self.mo)
            w['rcvE'] = sum(z['rcv'] for z in zj if z['pur'] == k and up(z['mi']))
            w['rcvYr'] = sum(z['rcv'] for z in zj if z['pur'] == k and self.yr(z['mi']))
            w['xivE'] = sum(N(f['total']) for f in en.xf if f['party_i'] == k and f['use'] and up(f['mi']))
            w['xivYr'] = sum(N(f['total']) for f in en.xf if f['party_i'] == k and f['use'] and self.yr(f['mi']))
            w['payE'] = sum(z['pay'] for z in zj if z['pur'] == k and up(z['mi']))
            w['payYr'] = sum(z['pay'] for z in zj if z['pur'] == k and self.yr(z['mi']))
            w['jivE'] = sum(N(f['total']) for f in en.jf if f['party_i'] == k and f['use'] and up(f['mi']))
            w['jivYr'] = sum(N(f['total']) for f in en.jf if f['party_i'] == k and f['use'] and self.yr(f['mi']))
            side = d['side']
            w['xgap'] = (xround(d['iv0'] + w['rcvE'] - w['xivE'], 2) if (d['inv_i'] == 1 or w['xivE'] != 0) else 0) if ok and side == 1 else 0
            w['jgap'] = xround(d['iv0'] + w['payE'] - w['jivE'], 2) if ok and side == 2 else 0
            act_ar = abs(w['hE']) > 0.005 or abs(w['hY']) > 0.005 or w['sy'] != 0 or w['ry'] != 0 or w['yy'] != 0
            act_ap = abs(w['hE']) > 0.005 or abs(w['hY']) > 0.005 or w['bly'] != 0 or w['py'] != 0 or w['yy'] != 0
            w['arc'] = ok and side == 1 and act_ar
            w['apc'] = ok and side == 2 and act_ap
            w['oc'] = ok and (abs(w['oE']) > 0.005 or abs(w['oY']) > 0.005)
            ins = (d['ti'] == 3 or d['mrate'] > 0 or d['m0'] != 0 or any(z['pur'] == k and z['eff'] == T['保险管理费'] for z in zj) or
                   any(g['p'] == k and g['ok'] for g in en.gf))
            w['insc'] = ok and ins
            xact = w['rcvE'] != 0 or w['xivE'] != 0 or d['iv0'] != 0
            w['xlc'] = ok and side == 1 and xact and (d['inv_i'] == 1 or w['xivE'] != 0)
            jact = w['payE'] != 0 or w['jivE'] != 0 or d['iv0'] != 0
            w['jlc'] = ok and side == 2 and jact
            w['vc'] = ok
            self.wl.append(w)
        self.ins = kth_rows([w['insc'] for w in self.wl])[:RB.N_INS]
        self.arc = kth_rows([w['arc'] for w in self.wl])
        self.apc = kth_rows([w['apc'] for w in self.wl])
        self.ocl = kth_rows([w['oc'] for w in self.wl])
        self.xlc = kth_rows([w['xlc'] for w in self.wl])
        self.jlc = kth_rows([w['jlc'] for w in self.wl])
        self.vl = [gen(self.wl[i - 1]['d']['name']) for i in kth_rows([w['vc'] for w in self.wl])]

    # ------------------------------------------------------------------ 管理费底稿
    def _gl(self):
        en = self.en
        self.gl = {}
        for u in self.ins:
            d = en.dw[u - 1]
            Lp = d['m0'] if d['ok'] else 0
            for m in range(1, N_MON + 1):
                if en.mbc == 2:
                    base = sum(N(x['amt']) for x in en.js if x['pa'] == u and x['mi'] == m)
                else:
                    base = sum(z['rcvn'] for z in en.zj if z['pur'] == u and z['mi'] == m)
                ov = [g for g in en.gf if g['p'] == u and g['mi'] == m and g['ok']]
                A = xround(sum(g['amt'] for g in ov), 2) if ov else xround(base * d['mrate'], 2)
                I = sum(z['gin'] for z in en.zj if z['pur'] == u and z['mi'] == m)
                P_ = sum(z['gout'] for z in en.zj if z['pur'] == u and z['mi'] == m)
                if m <= self.last_mi:
                    L = xround(A + I, 2)
                    T_ = xround(Lp - P_, 2)
                else:
                    L = Lp
                    T_ = 0
                self.gl[(u, m)] = dict(u=u, m=m, rate=d['mrate'], base=base, A=A, I=I, P=P_, Lp=Lp, L=L, T=T_)
                Lp = L

    def gls(self, key, u=None, months=None):
        return sum(g[key] for g in self.gl.values() if (u is None or g['u'] == u) and (months is None or g['m'] in months))

    # ------------------------------------------------------------------ 月度底稿
    def _md(self):
        en = self.en
        self.md = {}
        for m in range(1, N_MON + 1):
            r = {}
            for t in range(1, 6):
                r[f'r{t}'] = sum(N(x['amt']) for x in en.js if x['tc'] == t and x['mi'] == m)
            r['sdisc'] = sum(z['dsc'] for z in en.zj if z['eff'] == T['收款'] and z['mi'] == m)
            pls = lambda k: (sum(z['pl'] for z in en.zj if z['plc'] == k and z['mi'] == m) +
                             sum(y['hamt'] for y in en.ys if y['plc'] == k and y['mi'] == m))
            r['oth'] = pls(1)
            r['mfx'] = self.gls('T', months=(m,))
            r['parts'] = sum(N(x['cost']) for x in en.js if x['mi'] == m)
            r['direct'] = sum(b['cost'] for b in en.bl if b['mi'] == m and b['ki'] == 2)
            r['adj'] = sum(b['cost'] for b in en.bl if b['mi'] == m and b['ki'] >= 3)
            for k in (1, 2):
                r[f'lab{k}'] = sum(N(g['cost']) for g in en.gz if g['mi'] == m and g['to_i'] == k)
            r['mfee'] = self.gls('A', months=(m,))
            for k in (2, 3, 4, 5):
                r[f'ex{k}'] = -pls(k)
            r['nonop'] = pls(6)
            r['pdisc'] = sum(z['dsc'] for z in en.zj if z['eff'] == T['付款'] and z['mi'] == m)
            r['intr'] = sum(z['intr'] for z in en.zj if z['eff'] == T['还贷款'] and z['mi'] == m)
            r['rev'] = xround(r['r1'] + r['r2'] + r['r3'] + r['r4'] + r['r5'] - r['sdisc'] + r['oth'] + r['mfx'], 2)
            r['cost'] = xround(r['parts'] + r['direct'] + r['adj'] + r['lab1'] + r['mfee'] + r['ex2'] - r['pdisc'], 2)
            r['gross'] = xround(r['rev'] - r['cost'], 2)
            r['admin'] = xround(r['ex3'] + r['lab2'], 2)
            r['fin'] = xround(r['ex4'] + r['intr'], 2)
            r['tax'] = xround(r['ex5'], 2)
            r['opp'] = xround(r['gross'] - r['admin'] - r['fin'] - r['tax'], 2)
            r['np'] = xround(r['opp'] + r['nonop'], 2)
            r['cnt'] = sum(1 for x in en.js if x['mi'] == m and x['ok'])
            r['cash'] = sum(z['net'] for z in en.zj if z['eff'] == T['收款'] and z['mi'] == m)
            r['comm'] = sum(x['c1'] + x['c2'] for x in en.js if x['pm'] == m)
            r['ded'] = sum(z['dza'] for z in en.zj if z['mi'] == m) + sum(y['dza'] for y in en.ys if y['mi'] == m)
            self.md[m] = r

    def mds(self, key, a, b):
        return sum(r[key] for m, r in self.md.items() if a <= m <= b)

    def _wl_m(self):
        for w in self.wl:
            for key, t in (('mE', self.mo), ('mY', self.ystart0)):
                if not w['ok']:
                    w[key] = 0
                elif t < 1:
                    w[key] = w['m0']
                else:
                    w[key] = self.gl[(w['k'], t)]['L'] if (w['k'], t) in self.gl else 0

    # ------------------------------------------------------------------ 维修单底稿: 收了多少、还欠多少
    def _dd_rest(self):
        zj = self.en.zj
        for i, d in enumerate(self.dd, 1):
            d['i'] = i
            d['spec'] = sum(z['rcv'] for z in zj if z['oid'] == i and z['du'] <= self.mend)
            d['inper'] = 1 if d['du'] <= self.mend else 0
            d['rem'] = max(0, d['amt'] - d['spec']) if d['inper'] else 0
            d['okey'] = d['du'] * 100000 + i
        for d in self.dd:
            if d['rem'] > 0:
                d['before'] = sum(e['rem'] for e in self.dd if e['pu'] == d['pu'] and e['okey'] < d['okey'])
                pool = self.wl[max(1, d['pu']) - 1]['pool'] if self.wl else 0
                d['alloc'] = min(d['rem'], max(0, pool - d['before']))
            else:
                d['before'] = d['alloc'] = 0
            d['got'] = xround(d['spec'] + d['alloc'], 2) if d['inper'] else 0
            d['due'] = xround(d['amt'] - d['got'], 2) if d['inper'] else 0
            d['age'] = self.mend - d['du'] if d['inper'] else 0

    def _wl_ages(self):
        for w in self.wl:
            k = w['k']
            dd = [d for d in self.dd if d['pu'] == k and d['inper']]
            w['a1'] = sum(d['due'] for d in dd if 0 <= d['age'] <= 30)
            w['a2'] = sum(d['due'] for d in dd if 30 < d['age'] <= 60)
            w['a3'] = sum(d['due'] for d in dd if 60 < d['age'] <= 90)
            w['a4'] = sum(d['due'] for d in dd if d['age'] > 90)
            days = w['d']['days']
            w['over'] = sum(d['due'] for d in dd if d['age'] > days) + (w['unp0'] if self.mend - self.open + 1 > days else 0)

    # ------------------------------------------------------------------ 各报表的选择
    def _sel2(self):
        en, v = self.en, self.v
        names = [d['name'] for d in en.dw]

        def unit(name, dflt):
            if name is None or TR(name) == '':
                return dflt
            return match(names, TR(name)) or 0
        self.kd_def = self.arc[0] if self.arc else 0
        self.gd_def = self.apc[0] if self.apc else 0
        kd = v.get('kd') or (None, None, None)
        gd = v.get('gd') or (None, None, None)
        self.kd_u = unit(kd[0], self.kd_def)
        self.kd_a = int(serial(kd[1])) if kd[1] is not None else self.mstart
        self.kd_b = int(serial(kd[2])) if kd[2] is not None else self.mend
        self.gd_u = unit(gd[0], self.gd_def)
        self.gd_a = int(serial(gd[1])) if gd[1] is not None else self.mstart
        self.gd_b = int(serial(gd[2])) if gd[2] is not None else self.mend
        hk = v.get('hk') or (None, None)
        self.hk_u = 0 if hk[0] is None or TR(hk[0]) == '' else (match(names, TR(hk[0])) or -1)
        self.hk_only = 1 if TR(hk[1]) == '是' else 0
        tc = v.get('tc')
        self.tc_e = 0 if tc is None or TR(tc) == '' else (match([y['name'] for y in en.yg], TR(tc)) or -1)
        dc = v.get('dc') or (None, None)
        self.car_a = int(serial(dc[0])) if dc[0] is not None else max(self.ystart_d, self.open)
        self.car_b = int(serial(dc[1])) if dc[1] is not None else self.mend
        zr = v.get('zr')
        if zr is not None:
            self.day = int(serial(zr))
        else:
            self.day = self.last_day if self.mstart <= self.last_day <= self.mend else self.mend
        dd_ = ymd(self.day)
        self.day0 = serial(dt.date(dd_.year, dd_.month, 1))
        fp = v.get('fp')
        self.fp_u = (self.xlc[0] if self.xlc else 0) if fp is None or TR(fp) == '' else (match(names, TR(fp)) or 0)

    # ------------------------------------------------------------------ 流水镜像: selector-dependent columns
    def _zj_sel(self):
        en = self.en
        nok = [f['no'] for f in en.xf if f['use'] == 1]
        run = 0.0
        for x in en.zj:
            x['ks'] = x['sk'] if x['sk'] > 0 and x['pur'] == self.kd_u and self.kd_a <= x['du'] <= self.kd_b else 0
            x['gs'] = x['sk'] if x['sk'] > 0 and x['pur'] == self.gd_u and self.gd_a <= x['du'] <= self.gd_b else 0
            x['tg'] = 1 if x['eff'] == T['收款'] and x['ik'] != '' and countif_eq(nok, x['ik']) > 0 else 0
            x['ru'] = 1 if x['eff'] == T['收款'] and x['pur'] == self.fp_u and 1 <= x['mi'] <= self.mo else 0
            x['rut'] = x['rcv'] if x['ru'] == 1 and x['tg'] == 0 else 0
            x['rpre'] = run if x['rut'] != 0 else 0
            run += x['rut']
        self.zj_rl = [x for x in en.zj if x['ru'] == 1]
        self.zj_tdc = [x for x in en.zj if x['dza'] != 0 and x['mi'] == self.cur and (self.tc_e == 0 or x['e'] == self.tc_e)]
        self.zj_mlc = [x for x in en.zj if x['ok'] and x['mi'] == self.cur]
        self.zj_dlc = [x for x in en.zj if x['ok'] and x['du'] == self.day]

    def _js_sel(self):
        en = self.en
        for j, x in enumerate(en.js, 1):
            x['ks'] = x['rd'] * 100000 + SK_OFF['js'] + j if x['ok'] and x['pa'] == self.kd_u and self.kd_a <= x['rd'] <= self.kd_b else 0
            x['gs'] = x['rd'] * 100000 + SK_OFF['js'] + j if x['ok'] and x['pa'] == self.gd_u and self.gd_a <= x['rd'] <= self.gd_b else 0
            x['bsh'] = x['baseu'] * x['sh'] if x['ok'] else 0
        self.js_tlc = [x for x in en.js if x['ok'] and x['pm'] == self.cur and (x['e1'] > 0 or x['e2'] > 0)
                       and (self.tc_e == 0 or x['e1'] == self.tc_e or x['e2'] == self.tc_e)]

    def _small_sel(self):
        en = self.en
        for y in en.ys:
            y['ks'] = y['sk'] if y['sk'] > 0 and y['p'] == self.kd_u and self.kd_a <= y['du'] <= self.kd_b else 0
            y['gs'] = y['sk'] if y['sk'] > 0 and y['p'] == self.gd_u and self.gd_a <= y['du'] <= self.gd_b else 0
        for b in en.bl:
            b['ks'] = b['sk'] if b['sk'] > 0 and b['p'] == self.kd_u and self.kd_a <= b['du'] <= self.kd_b else 0
            b['gs'] = b['sk'] if b['sk'] > 0 and b['p'] == self.gd_u and self.gd_a <= b['du'] <= self.gd_b else 0
        self.ys_tdc = [y for y in en.ys if y['dza'] != 0 and y['mi'] == self.cur and (self.tc_e == 0 or y['e'] == self.tc_e)]
        self.gz_mc = [g for g in en.gz if g['ok'] and g['mi'] == self.cur]
        self.dk_lc = [d for d in en.dk if d['ok'] == 1]

    def _fp_sel(self):
        self.xf_ilc = [f for f in self.en.xf if f['use'] == 1 and f['party_i'] == self.fp_u and f['mi'] <= self.mo]

    # ------------------------------------------------------------------ 主档镜像
    def _zd(self):
        en = self.en
        for k, y in enumerate(en.yg, 1):
            has = (sum(1 for x in en.js if x['e1'] == k and x['pm'] == self.cur) + sum(1 for x in en.js if x['e2'] == k and x['pm'] == self.cur)
                   + sum(1 for z in en.zj if z['e'] == k and z['mi'] == self.cur and z['dza'] != 0)
                   + sum(1 for q in en.ys if q['e'] == k and q['mi'] == self.cur and q['dza'] != 0))
            y['tcc'] = y['ok'] == 1 and (y['ext'] == 1 or has > 0)
        self.yg_cum = kth_rows([y['ok'] == 1 for y in en.yg])
        self.yg_tcc = kth_rows([y['tcc'] for y in en.yg])
        self.yg_xl = [gen(en.yg[i - 1]['name']) for i in kth_rows([y['ok'] == 1 and y['ext'] == 1 for y in en.yg])]
        self.ln_cum = kth_rows([x['ok'] == 1 for x in en.lines])
        self.lb_pcum = kth_rows([x['ok'] == 1 and x['ct'] == T['损益'] for x in en.cats])
        self.ac = kth_rows([a['ok'] == 1 for a in en.acc])

    # ------------------------------------------------------------------ 维修单底稿: selector-dependent columns (单车利润、回款清单)
    def _dd_sel(self):
        en = self.en
        for d in self.dd:
            owe = abs(d['due']) > 0.005
            d['hkc'] = (d['inper'] == 1 and (self.hk_u == 0 or d['pu'] == self.hk_u) and
                        (owe if self.hk_only == 1 else (owe or d['mi'] >= self.ystart)))
            d['inp'] = 1 if self.car_a <= d['du'] <= self.car_b else 0
        seen = set()
        for d in self.dd:
            k = low(d['pk'])
            d['pfc'] = d['inp'] == 1 and k not in seen
            if d['inp'] == 1:
                seen.add(k)
        self.dd_hkc = [d for d in self.dd if d['hkc']]
        self.dd_pfc = [d for d in self.dd if d['pfc']]
        self.dd_pl = [d['plate'] for d in self.dd_pfc]
        dcm = self.v.get('dcm')
        if dcm is None or TR(dcm) == '':
            self.car_k = self.dd_pfc[0]['pk'] if self.dd_pfc else ''
        else:
            self.car_k = '#' + TR(dcm)
        ck = low(self.car_k)
        self.dd_cdo = [d for d in self.dd if d['inp'] == 1 and low(d['pk']) == ck]
        self.zj_cdl = [x for x in en.zj if x['dd'] > 0 and x['eff'] == T['损益'] and low(x['kk']) == ck and self.car_a <= x['du'] <= self.car_b]
        self.ys_cdl = [y for y in en.ys if y['ok'] and y['dd'] > 0 and low(y['kk']) == ck and self.car_a <= y['du'] <= self.car_b]

    def car_parts(self, pk):
        """单车利润 of one car (plate key pk) in the 单车利润 period"""
        en = self.en
        ck = low(pk)
        ds = [d for d in self.dd if low(d['pk']) == ck and d['inp'] == 1]
        inr = lambda du: self.car_a <= du <= self.car_b
        zr = lambda code: sum(z['pl'] for z in en.zj if low(z['kk']) == ck and z['dd'] == code and inr(z['du']))
        yr = lambda code: sum(y['hamt'] for y in en.ys if low(y['kk']) == ck and y['dd'] == code and inr(y['du']))
        out = dict(cnt=len(ds), rev=sum(d['amt'] for d in ds), cost=sum(d['cost'] for d in ds), comm=sum(d['c'] for d in ds),
                   mf=sum(d['mf'] for d in ds), reb=-(zr(1) + yr(1)), res=-(zr(2) + yr(2)),
                   dedc=(sum(z['dza'] for z in en.zj if low(z['kk']) == ck and inr(z['du'])) +
                         sum(y['dza'] for y in en.ys if low(y['kk']) == ck and inr(y['du']))),
                   last=max([d['du'] for d in ds]) if ds else 0)
        out['gp'] = xround(out['rev'] - out['cost'], 2)
        out['profit'] = xround(out['rev'] - out['cost'] - out['comm'] - out['reb'] - out['res'] + out['dedc'] - out['mf'], 2)
        return out

    # ------------------------------------------------------------------ 账户底稿
    def _zh(self):
        en = self.en
        zj = en.zj
        self.zh = []
        for k, a in enumerate(en.acc, 1):
            ok = a['ok'] == 1

            def bal(t, k=k):
                return xround(N(a['open_raw']) + sum(z['net'] for z in zj if z['acc_i'] == k and self.up(z['mi'], t))
                              - sum(z['net'] for z in zj if z['peer_i'] == k and self.up(z['mi'], t)), 2) if ok else 0

            def dbal(f, k=k):
                return xround(N(a['open_raw']) + sum(z['net'] for z in zj if z['acc_i'] == k and f(z['du']))
                              - sum(z['net'] for z in zj if z['peer_i'] == k and f(z['du'])), 2) if ok else 0
            h = dict(k=k, a=a, ok=ok, bE=bal(self.mo), bY=bal(self.ystart0), bP=bal(self.prev))
            cm = lambda z: z['mi'] == self.cur
            h['inm'] = sum(z['net'] for z in zj if z['acc_i'] == k and z['eff'] != T['内部调账'] and z['net'] > 0 and cm(z))
            h['outm'] = -sum(z['net'] for z in zj if z['acc_i'] == k and z['eff'] != T['内部调账'] and z['net'] < 0 and cm(z))
            h['tinm'] = (sum(z['net'] for z in zj if z['acc_i'] == k and z['eff'] == T['内部调账'] and z['net'] > 0 and cm(z))
                         - sum(z['net'] for z in zj if z['peer_i'] == k and z['net'] < 0 and cm(z)))
            h['toutm'] = (-sum(z['net'] for z in zj if z['acc_i'] == k and z['eff'] == T['内部调账'] and z['net'] < 0 and cm(z))
                          + sum(z['net'] for z in zj if z['peer_i'] == k and z['net'] > 0 and cm(z)))
            for mm in range(1, 13):
                t = self.ybase + mm
                h[f'b{mm}'] = '' if t > self.mo else bal(t)
            day = self.day
            cd = lambda z: z['du'] == day
            h['dB'] = dbal(lambda du: du < day)
            h['din'] = sum(z['net'] for z in zj if z['acc_i'] == k and z['eff'] != T['内部调账'] and z['net'] > 0 and cd(z))
            h['dout'] = -sum(z['net'] for z in zj if z['acc_i'] == k and z['eff'] != T['内部调账'] and z['net'] < 0 and cd(z))
            h['dtin'] = (sum(z['net'] for z in zj if z['acc_i'] == k and z['eff'] == T['内部调账'] and z['net'] > 0 and cd(z))
                         - sum(z['net'] for z in zj if z['peer_i'] == k and z['net'] < 0 and cd(z)))
            h['dtout'] = (-sum(z['net'] for z in zj if z['acc_i'] == k and z['eff'] == T['内部调账'] and z['net'] < 0 and cd(z))
                          + sum(z['net'] for z in zj if z['peer_i'] == k and z['net'] > 0 and cd(z)))
            h['dE'] = dbal(lambda du: du <= day)
            self.zh.append(h)

    def zsum(self, key):
        return sum(h[key] for h in self.zh if isinstance(h[key], (int, float)))

    # ------------------------------------------------------------------ 对账底稿
    def _dz(self):
        en = self.en
        self.kd_rows = self._chain('ks')
        self.gd_rows = self._chain('gs')

    def _chain(self, key):
        en = self.en
        items = [(x[key], 1, j) for j, x in enumerate(en.js, 1) if x[key] > 0]
        items += [(y[key], 2, y['j']) for y in en.ys if y[key] > 0]
        items += [(b[key], 3, b['j']) for b in en.bl if b[key] > 0]
        items += [(z[key], 4, z['j']) for z in en.zj if z[key] > 0]
        items.sort()
        return items[:RB.N_STMT]

    # ------------------------------------------------------------------ 资产负债表
    def bs(self, t):
        """the 资产负债表 lines at month t (末序 or 年初序)"""
        en = self.en
        zj = en.zj
        up = lambda mi: self.up(mi, t)
        b = 'bE' if t == self.mo else 'bY'
        h = 'hE' if t == self.mo else 'hY'
        o = 'oE' if t == self.mo else 'oY'
        mm = 'mE' if t == self.mo else 'mY'
        if t == self.mo and t == self.ystart0:
            pass
        bals = [(hh['a']['t'], hh[b]) for hh in self.zh]
        wage = (sum(y['w0'] for y in en.yg if y['ok'] == 1) + sum(N(g['cost']) for g in en.gz if up(g['mi']))
                - sum(z['wg'] for z in zj if up(z['mi'])))
        loans = (en.qcsum(5) + sum(d['rem0'] for d in en.dk if d['ok'] == 1 and d['mode'] == 2) + sum(z['lb'] for z in zj if up(z['mi']))
                 - sum(z['lp'] for z in zj if up(z['mi'])))
        tu = sum(z['tu'] for z in zj if up(z['mi']))
        dqs = [z['dq'] for z in zj if up(z['mi'])]
        hs = [(w['d']['side'], w[h]) for w in self.wl]
        p = dict(
            cash=sum(v for tt, v in bals if tt not in (2, 3)) + sum(v for tt, v in bals if tt in (2, 3) and v > 0),
            ar=sum(v for s, v in hs if s == 1 and v > 0), pre=sum(v for s, v in hs if s == 2 and v > 0),
            oar=(sum(w[o] for w in self.wl if w[o] > 0) - sum(w[mm] for w in self.wl if w[mm] < 0) - sum(v for v in dqs if v < 0)
                 + max(0, -tu) + en.qcsum(3) + max(0, -wage) + max(0, -loans)),
            dq=sum(dqs),
            inv=(en.qcsum(1) + sum(z['pj'] for z in zj if up(z['mi'])) + sum(y['pj'] for y in en.ys if up(y['mi']))
                 + sum(x['inv'] for x in en.bl if up(x['mi'])) - sum(N(x['cost']) for x in en.js if up(x['mi']))),
            fa=en.qcsum(2) + sum(z['fa'] for z in zj if up(z['mi'])),
            ap=-sum(v for s, v in hs if s == 2 and v < 0), adv=-sum(v for s, v in hs if s == 1 and v < 0),
            wage=max(0, wage),
            oap=(-sum(w[o] for w in self.wl if w[o] < 0) - sum(v for tt, v in bals if tt in (2, 3) and v < 0) + sum(v for v in dqs if v > 0)
                 + max(0, tu) + en.qcsum(4)),
            mgmt=sum(w[mm] for w in self.wl if w[mm] > 0),
            loan=max(0, loans),
            cap=en.qcsum(6) + sum(z['sh'] for z in zj if up(z['mi'])),
            ret=self.open_ret() + self.mds('np', 1, t),
            TU=tu)
        for k in list(p):
            p[k] = xround(p[k], 2)
        p['A'] = xround(p['cash'] + p['ar'] + p['pre'] + p['oar'] + p['inv'] + p['fa'], 2)
        p['L'] = xround(p['ap'] + p['adv'] + p['wage'] + p['oap'] + p['mgmt'] + p['loan'], 2)
        p['E'] = xround(p['cap'] + p['ret'], 2)
        p['LE'] = xround(p['L'] + p['E'], 2)
        p['CHK'] = xround(p['A'] - p['LE'], 2)
        return p

    def open_ret(self):
        en = self.en
        return xround(sum(N(a['open_raw']) for a in en.acc if a['ok'] == 1) + sum(w['h0'] for w in self.wl) + sum(w['o0'] for w in self.wl)
                      - sum(w['m0'] for w in self.wl) - sum(y['w0'] for y in en.yg if y['ok'] == 1)
                      - sum(d['rem0'] for d in en.dk if d['ok'] == 1 and d['mode'] == 2) + en.qcsum(1) + en.qcsum(2) + en.qcsum(3)
                      - en.qcsum(4) - en.qcsum(5) - en.qcsum(6), 2)
