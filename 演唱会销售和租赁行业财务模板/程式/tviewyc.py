"""What every report cell should show for a view (首页 year / month and the selectors), from the model (tmodelyc), and the comparison
with the values LibreOffice computed. expected(model, view, rows) -> {(sheet, cell): value}; compare(ws_values, expected)."""
import datetime as dt
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from layoutyc import *
from tmodelyc import xround, N, tr, ymd, serial, EPOCH
import reportyc_a as RA
from ledgeryc3 import SRC_T, SYS_T
from rbaseyc import (HOME, LR, BK, BS, XL, BL, JY, YJ, GZH, JXC, ZLH, WL, ZJH, FYM, KMB, PZL, PZ)

PL_SET = {K[k] for k in PL_KEYS}


def date_serial(y, m, d):
    """DATE(y, m, d) like Excel (m may overflow, d may be 0)"""
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return (dt.datetime(y, m, 1) - EPOCH).days + d - 1


class View:
    def __init__(self, m, year=None, month=None, yj_emp=None, yj_period=None, zjh_acc=None, pz_vno=None):
        self.m = m
        ly, lm = ymd(m.open)[0], ymd(m.open)[1]
        k = lm - 1 + m.last - 1
        last_y, last_m = ly + k // 12, k % 12 + 1
        if year is not None:
            self.y = int(year)
        else:
            self.y = last_y
        if month is not None:
            self.mo = max(1, min(12, int(month)))
        elif year is not None:
            self.mo = last_m if self.y == last_y else 12
        else:
            self.mo = last_m
        mi = lambda y, mo: (y - m.oy) * 12 + mo - m.om + 1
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
        self.mdays = 0 if self.cur < 1 else self.eod - max(self.bom, m.open) + 1
        self.ydays = 0 if self.t1 < 1 else self.eod - max(self.boy, m.open) + 1
        self.yj_emp, self.yj_period, self.zjh_acc, self.pz_vno = yj_emp, yj_period, zjh_acc, pz_vno
        self._pl()

    # ---------------------------------------------------------------- 损益
    def _pl(self):
        m = self.m
        b, s = {}, {}
        for src, i, X, key, amt, mo in m.lines:
            if key // E4 in PL_SET:
                b[(key, mo)] = b.get((key, mo), 0) + amt
        for kind, key, amt, mo in m.sys:
            if key // E4 in PL_SET:
                s[(key, mo)] = s.get((key, mo), 0) + amt
        self.b, self.s = b, s

    def valid(self, mo):
        return 1 <= mo <= N_MON

    def plv(self, pk, seg, mo, part='bs'):
        if not self.valid(mo):
            return 0.0
        key = K[pk] * E4 + seg
        v = 0.0
        if 'b' in part:
            v += self.b.get((key, mo), 0)
        if 's' in part:
            v += xround(self.s.get((key, mo), 0))
        return v

    def months(self, which):
        """the months a P&L column adds up: 'm' this month, 'y' 1 月到选的月份, k (1..12) a month of the year, 'y0' 年前"""
        if which == 'm':
            return [self.end] if self.valid(self.end) else []
        if which == 'y':
            return [self.base + r for r in range(1, self.mo + 1) if self.valid(self.base + r)]
        if which == 'y0':
            return list(range(1, self.y0 + 1))
        return [self.base + which] if self.valid(self.base + which) else []

    def item(self, pks, segs, which, sign=1):
        return sign * sum(self.plv(pk, s, mo) for mo in self.months(which) for pk in pks for s in segs)

    def comm(self, which, s=None):
        keys = ['cs', 'cr'] if s is None else [['cs', 'cr'][s - 1]]
        return sum(self.m.ygd[(e, mo)][k] for mo in self.months(which) for e in range(1, len(self.m.yg.rows) + 1) for k in keys)

    def np_(self, mo):
        return -sum(self.plv(pk, s, mo) for pk in PL_KEYS for s in (1, 2, 3))

    def pl_lines(self, which):
        A = (1, 2, 3)
        v = {2: self.item(['rev'], [1], which, -1), 3: self.item(['rev'], [2], which, -1),
             4: self.item(['orev'], A, which, -1) + self.item(['rev'], [3], which, -1),
             6: self.item(['cogs'], [1], which), 7: self.item(['cogs'], [2], which),
             8: self.item(['cogs'], [3], which) + self.item(['ocost'], A, which),
             9: self.item(['taxs'], A, which), 10: self.item(['sell'], A, which), 11: self.comm(which),
             12: self.item(['adm'], A, which), 13: self.item(['fin'], A, which), 15: self.item(['nrev'], A, which, -1),
             16: self.item(['nexp'], A, which), 18: self.item(['itax'], A, which)}
        v = {k: xround(x) for k, x in v.items()}
        v[1] = v[2] + v[3] + v[4]
        v[5] = v[6] + v[7] + v[8]
        v[14] = v[1] - v[5] - v[9] - v[10] - v[12] - v[13]
        v[17] = v[14] + v[15] - v[16]
        v[19] = v[17] - v[18]
        return v

    # ---------------------------------------------------------------- 余额
    def bal_key(self, lo, hi, t, slots=None):
        """Σ of the voucher lines (business + 系统的另一边) with 科目键 in [lo, hi) in months 1..t"""
        if t < 1:
            return 0.0
        v = 0.0
        for src, i, X, key, amt, mo in self.m.lines:
            if lo <= key < hi and 1 <= mo <= t:
                v += amt
        return v

    def sys_cum(self, k, t):
        if t < 1:
            return 0.0
        lo, hi = K[k] * E4, (K[k] + 1) * E4
        return sum(xround(amt) if kind != 'td' else amt for kind, key, amt, mo in self.m.sys if lo <= key < hi and 1 <= mo <= t)

    def op(self, k):
        m = self.m
        qc = lambda code: sum(z['amt'] for z in m.qc if z['ok'] and z['it'] == code)
        accs = lambda ts: sum(N(a['open']) for a in m.acc.rows if a['ok'] and a['t'] in ts)
        cust = lambda ti_eq: sum(N(u.get('ar0')) - N(u.get('ap0')) for u in m.dw.rows if u['ok'] and ((u['type_i'] == 1) == ti_eq))
        d = {'cash': accs([1]), 'bank': accs([2]), 'ocash': accs([3, 4, 5, 6]), 'ar': cust(True), 'ap': cust(False),
             'dep': -sum(N(u.get('dep0')) for u in m.dw.rows if u['ok']), 'oth': sum(N(u.get('o0')) for u in m.dw.rows if u['ok']) + qc(5) - qc(6),
             'loan': -sum(N(u.get('ln0')) for u in m.dw.rows if u['ok']) - qc(7),
             'inv': sum(N(p.get('v0')) for p in m.sp.rows if p['ok']),
             'fa': sum(r['costu'] for r in m.rows['zc'] if r['op'] == 1 and r['ok']),
             'acd': -sum(r['preu'] for r in m.rows['zc'] if r['op'] == 1 and r['ok']),
             'pay': -sum(N(e.get('w0')) for e in m.yg.rows if e['ok']), 'ppd': qc(4), 'tax': -qc(2), 'wh': -qc(3), 'cap': -qc(1)}
        if k == 're':
            return -sum(v for kk, v in d.items())
        return d.get(k, 0.0)

    def ynp(self, upto):
        return sum(self.np_(self.base + r) for r in range(1, upto + 1) if self.valid(self.base + r))

    def y0np(self):
        return sum(self.np_(mo) for mo in range(1, self.y0 + 1))

    def wd(self, months):
        return sum(amt for src, i, X, key, amt, mo in self.m.lines if src == 'zj' and X == 'B' and key == K['div'] * E4 and mo in months)

    def ywd(self, upto):
        return self.wd([self.base + r for r in range(1, upto + 1) if self.valid(self.base + r)])

    def y0wd(self):
        return self.wd(list(range(1, self.y0 + 1)))

    def analytic(self, k, pt):
        upto = {'y0': 0, 'm0': self.mo - 1, 'm1': self.mo}[pt]
        dec = {'y0': True, 'm0': False, 'm1': self.mo == 12}[pt]
        tt = {'y0': self.y0, 'm0': self.t0, 'm1': self.t1}[pt]
        if k == 'ytd':
            return 0.0 if (tt < 1 or dec) else -self.ynp(upto)
        if k == 'div':
            return 0.0 if (tt < 1 or dec) else self.ywd(upto)
        return self.op('re') - (0 if tt < 1 else self.y0np() - self.y0wd() + ((self.ynp(upto) - self.ywd(upto)) if dec else 0))

    def kb(self, k, pt):
        t = {'y0': self.y0, 'm0': self.t0, 'm1': self.t1}[pt]
        if k in PL_KEYS:
            return 0.0
        if k in ('ytd', 're', 'div'):
            return self.analytic(k, pt)
        return self.op(k) + self.bal_key(K[k] * E4, (K[k] + 1) * E4, t) + self.sys_cum(k, t)

    def unit_bal(self, p, kind, pt):
        """往来单位 p（0＝没有单位）的 h／d／o／l 余额"""
        m = self.m
        t = {'y0': self.y0, 'm0': self.t0, 'm1': self.t1}[pt]
        u = m.dw[p] if p > 0 else None
        if p > 0 and not u['ok']:
            return 0.0
        qc = lambda code: sum(z['amt'] for z in m.qc if z['ok'] and z['it'] == code)
        if kind == 'h':
            o = 0.0 if p == 0 else N(u.get('ar0')) - N(u.get('ap0'))
            key = m.kh(p) * E4 + p
        elif kind == 'd':
            o = 0.0 if p == 0 else -N(u.get('dep0'))
            key = K['dep'] * E4 + p
        elif kind == 'o':
            o = (qc(5) - qc(6)) if p == 0 else N(u.get('o0'))
            key = K['oth'] * E4 + p
        else:
            o = -qc(7) if p == 0 else -N(u.get('ln0'))
            key = K['loan'] * E4 + p
        return o + self.bal_key(key, key + 1, t)

    def acc_bal(self, a, pt):
        m = self.m
        r = m.acc[a]
        if not r['ok']:
            return 0.0
        t = {'y0': self.y0, 'm0': self.t0, 'm1': self.t1}[pt]
        key = m.acck(r['t']) * E4 + a
        return N(r['open']) + sum(amt for src, i, X, k, amt, mo in m.lines if src == 'zj' and k == key and 1 <= mo <= t)

    def bs(self, code, pt):
        m = self.m
        units = range(0, len(m.dw.rows) + 1)
        H = lambda kind: [self.unit_bal(p, kind, pt) for p in units]
        is_cust = lambda p: p > 0 and m.dw[p]['type_i'] == 1
        personal = sum(max(0.0, -self.acc_bal(a, pt)) for a in range(1, len(m.acc.rows) + 1) if m.acc[a]['ok'] and m.acc[a]['t'] == 5)
        if code == 'cash':
            return self.kb('cash', pt) + self.kb('bank', pt) + self.kb('ocash', pt) + personal
        if code in ('ar', 'adv', 'pre', 'ap'):
            hs = H('h')
            out = 0.0
            for p, h in zip(units, hs):
                c = is_cust(p)
                out += {'ar': max(0, h) if c else 0, 'adv': max(0, -h) if c else 0, 'pre': 0 if c else max(0, h),
                        'ap': 0 if c else max(0, -h)}[code]
            return out
        if code == 'orec':
            return (sum(max(0, x) for x in H('o')) + sum(max(0, x) for x in H('d')) + sum(max(0, x) for x in H('l'))
                    + max(0, self.kb('susp', pt)) + max(0, self.kb('wh', pt)) + max(0, self.kb('tax', pt)))
        if code in ('inv', 'ppd', 'fa'):
            return self.kb(code, pt)
        if code == 'acd':
            return -self.kb('acd', pt)
        if code == 'loan':
            return sum(max(0, -x) for x in H('l'))
        if code == 'pay':
            return -self.kb('pay', pt)
        if code == 'tax':
            return max(0, -self.kb('tax', pt))
        if code == 'opay':
            return (sum(max(0, -x) for x in H('o')) + sum(max(0, -x) for x in H('d')) + max(0, -self.kb('susp', pt))
                    + max(0, -self.kb('wh', pt)) + personal)
        if code == 'dep':
            return sum(max(0, -x) for x in H('d'))
        if code == 'cap':
            return -self.kb('cap', pt)
        if code == 're':
            return -(self.kb('ytd', pt) + self.kb('re', pt) + self.kb('div', pt))
        raise KeyError(code)

    def bs_all(self, pt):
        v = {k: xround(self.bs(k, pt)) for k in ('cash', 'ar', 'pre', 'orec', 'inv', 'ppd', 'fa', 'acd', 'loan', 'ap', 'adv', 'pay', 'tax',
                                                   'opay', 'dep', 'cap', 're')}
        v['ca'] = v['cash'] + v['ar'] + v['pre'] + v['orec'] + v['inv'] + v['ppd']
        v['nfa'] = v['fa'] - v['acd']
        v['nca'] = v['nfa']
        v['ta'] = v['ca'] + v['nca']
        v['cl'] = v['loan'] + v['ap'] + v['adv'] + v['pay'] + v['tax'] + v['opay']
        v['tl'] = v['cl']
        v['te'] = v['cap'] + v['re']
        v['tle'] = v['tl'] + v['te']
        return v

    # ---------------------------------------------------------------- 现金流量
    def cf(self, per):
        m = self.m
        months = [self.vm] if per == 'm' else list(range(self.ys, self.t1 + 1))
        if per == 'm' and self.vm == 0 or per == 'y' and self.t1 < 1:
            months = []
        v = {k: 0.0 for k in range(1, 13)}
        for i, r in enumerate(m.rows['zj']):
            if not r['ok'] or i >= CAP[ZJ] or r['mi'] not in months:
                continue
            c = self.cf_code(r)
            if c:
                v[c] += r['net']
        out = {k: xround(-x if k in RA.CF_OUT else x) for k, x in v.items()}
        return out

    def cf_code(self, r):
        if r['bad']:
            return 2 if r['net'] > 0 else 6
        if r['ct'] == CT['内部转账']:
            return 0
        if r['cfc'] > 0:
            return r['cfc']
        return CF_BY_TYPE[r['ct']][0 if r['net'] > 0 else 1]


# ===================================================================== expected cells
def expected(m, v, ROWS):
    E = {}
    put = lambda sheet, cell, val: E.__setitem__((sheet, cell), val)
    # ---------------------------------------------------------------- 利润表
    lr = ROWS['lr']
    for which, col_ in [('m', 'C'), ('y', 'D')] + [(k, CL(4 + k)) for k in range(1, 13)]:
        vals = v.pl_lines(which)
        for no, row in lr.items():
            put(LR, f'{col_}{row}', vals[no])
    # ---------------------------------------------------------------- 板块利润
    bk = ROWS['bk']
    alloc = {}
    for which, cols in (('m', 'BCDE'), ('y', 'FGHI')):
        segv = {}
        for si, col_ in enumerate(cols):
            s = si + 1
            segs = (1, 2, 3) if s == 4 else (s,)
            rev = xround(v.item(['rev', 'orev'], segs, which, -1))
            cost = xround(v.item(['cogs', 'ocost'], segs, which))
            d = dict(rev=rev, cost=cost, gp=rev - cost)
            d['gpr'] = '' if abs(d['rev']) < 0.000001 else d['gp'] / d['rev']
            for k in ('taxs', 'sell', 'adm', 'fin'):
                d[k] = xround(v.item([k], segs, which))
            d['comm'] = xround(v.comm(which)) if s == 4 else (xround(v.comm(which, s)) if s in (1, 2) else 0)
            d['nonop'] = xround(xround(v.item(['nrev'], segs, which, -1)) - xround(v.item(['nexp'], segs, which)))
            d['sp'] = d['gp'] - d['taxs'] - d['sell'] - d['adm'] - d['fin'] + d['nonop']
            segv[s] = d
        # 分摊
        mons = v.months(which)
        a1 = a2 = 0.0
        for mo in mons:
            r_ = mo - v.base
            if not (1 <= r_ <= 12):
                continue
            rv1 = -sum(v.plv(pk, 1, mo) for pk in ('rev', 'orev'))
            rv2 = -sum(v.plv(pk, 2, mo) for pk in ('rev', 'orev'))
            sp3 = -sum(v.plv(pk, 3, mo) for pk in PL_KEYS if pk != 'itax')
            al = 1 if (m.alloc == 3 or (m.alloc == 2 and rv1 + rv2 > 0.005)) else 0
            sh1 = m.ratio if m.alloc == 3 else ((max(0, rv1) / (max(0, rv1) + max(0, rv2))) if (m.alloc == 2 and rv1 + rv2 > 0.005) else 0)
            x1 = xround(sp3 * al * sh1)
            x2 = xround(sp3 * al) - x1
            a1 += x1
            a2 += x2
        segv[1]['al'], segv[2]['al'] = a1, a2
        segv[3]['al'] = -(a1 + a2)
        segv[4]['al'] = 0
        for s in (1, 2, 3, 4):
            segv[s]['spa'] = segv[s]['sp'] + segv[s]['al']
        segv[4]['itx'] = xround(v.item(['itax'], (1, 2, 3), which))
        segv[4]['np'] = segv[4]['spa'] - segv[4]['itx']
        for si, col_ in enumerate(cols):
            s = si + 1
            for k, row in bk.items():
                if k in ('itx', 'np') and s != 4:
                    put(BK, f'{col_}{row}', '')
                else:
                    put(BK, f'{col_}{row}', segv[s][k])
    # ---------------------------------------------------------------- 资产负债表
    bsl, bsr = ROWS['bs_l'], ROWS['bs_r']
    for pt, (cl_, cr_) in (('m1', ('B', 'E')), ('y0', ('C', 'F')), ('m0', ('H', 'I'))):
        vals = v.bs_all(pt)
        for k, row in bsl.items():
            if k in vals:
                put(BS, f'{cl_}{row}', vals[k])
        for k, row in bsr.items():
            if k in vals:
                put(BS, f'{cr_}{row}', vals[k])
        put(BS, f'{cl_}{ROWS["bs_chk"]}', 0.0)
    # ---------------------------------------------------------------- 现金流量表
    xl = ROWS['xl']
    for per, col_ in (('m', 'B'), ('y', 'C')):
        cfv = v.cf(per)
        for k in range(1, 13):
            put(XL, f'{col_}{xl[k]}', cfv[k])
        in1, out1 = cfv[1] + cfv[2], cfv[3] + cfv[4] + cfv[5] + cfv[6]
        net1 = in1 - out1
        net2 = cfv[7] - cfv[8]
        net3 = cfv[9] + cfv[10] - cfv[11] - cfv[12]
        beg = xround(sum(v.acc_bal(a, 'm0' if per == 'm' else 'y0') for a in range(1, len(m.acc.rows) + 1)))
        card = xround(sum(min(0.0, v.acc_bal(a, 'm1')) for a in range(1, len(m.acc.rows) + 1)
                          if m.acc[a]['ok'] and m.acc[a]['t'] == 5))
        end = net1 + net2 + net3 + beg
        for k, val in (('in1', in1), ('out1', out1), ('net1', net1), ('net2', net2), ('net3', net3), ('net', net1 + net2 + net3),
                       ('beg', beg), ('end', end), ('card', card), ('bsc', end - card), ('chk', 0.0)):
            put(XL, f'{col_}{xl[k]}', val)
        put(XL, f'{col_}{xl["bsc"]}', v.bs_all('m1')['cash'])
    return E


def close(a, b):
    if isinstance(a, str) or isinstance(b, str) or a is None or b is None:
        aa = '' if a is None else a
        bb = '' if b is None else b
        if isinstance(aa, (int, float)) and isinstance(bb, str) and bb == '':
            return abs(aa) < 0.005
        if isinstance(bb, (int, float)) and isinstance(aa, str) and aa == '':
            return abs(bb) < 0.005
        return aa == bb
    if isinstance(a, dt.datetime):
        a = serial(a)
    if isinstance(b, dt.datetime):
        b = serial(b)
    return abs(float(a) - float(b)) < 0.005 + 1e-9 * abs(float(b))


def compare(wb, E, label=''):
    bad = []
    for (sheet, cell), want in E.items():
        got = wb[sheet][cell].value
        if not close(got, want):
            bad.append((sheet, cell, got, want))
    print(f'{label} compared {len(E)} cells, {len(bad)} differ')
    for b in bad[:40]:
        print('   ', b)
    return bad


# ===================================================================== entry rows
def expected_entry(m, rows=None):
    E = {}
    sheet_of = {'zj': ZJ, 'xs': XS, 'zl': ZL, 'cg': CG, 'tz': TZ, 'zc': ZC, 'fy': FY, 'wt': WT, 'gz': GZ, 'sg': SG}
    for key, sheet in sheet_of.items():
        C = SPECS[sheet][1]
        for i, r in enumerate(m.rows[key]):
            x = R0 + i
            put = lambda k, val: E.__setitem__((sheet, f'{C[k]}{x}'), val)
            row = r['row']
            put('tip', r['tip'])
            put('ok', r['ok'])
            if key == 'zj':
                put('vno', r['vno'])
                put('bal', '' if r['bal'] is None else r['bal'])
                put('bad', r['bad'])
                put('net', r['net'])
                ct = r['ct']
                if 'seg' not in row:
                    put('seg', (m.cat[r['cat_i']]['segtxt'] if ct in (CT['费用'], CT['收入']) else ''))
            elif key in ('xs', 'zl'):
                if 'no' not in row:
                    put('no', r['no'])
                put('price', r['price'])
                put('amt', r['amt'])
                if key == 'zl':
                    put('rqty', r['rqty'])
                    put('lost', r['lost'])
                    put('comp', r['comp'])
                    put('state', r['state'])
            elif key == 'cg':
                put('seq', r['seq'])
                put('amt', r['amt'])
            elif key in ('tz', 'fy', 'wt'):
                put('seq', r['seq'])
                if 'seg' not in row:
                    if key == 'tz':
                        put('seg', '' if not r['flag'] else ('公共' if r['kind_i'] == 5 else '销售'))
                    elif key == 'fy':
                        put('seg', m.cat[r['cat_i']]['segtxt'] if r['cat_i'] > 0 else '')
                    else:
                        put('seg', WT_SEG[r['kind_i'] - 1] if r['kind_i'] > 0 else '')
            elif key == 'zc':
                if 'no' not in row:
                    put('no', r['no'])
                ci = r['cls_i']
                cdef = m.cls[ci - 1] if ci > 0 else None
                if 'seg' not in row:
                    put('seg', SEGS[cdef['seg_i'] - 1] if ci > 0 else '')
                if 'n' not in row:
                    put('n', cdef['n'] if ci > 0 else '')
                if 'to' not in row:
                    put('to', DEP_TO[cdef['to_i'] - 1] if ci > 0 else '')
            elif key == 'gz':
                put('seq', r['seq'])
                for k in ('base', 'ssp', 'ssc'):
                    if k not in row:
                        put(k, r[k] if r['e'] > 0 else '')
                put('gross', r['gross'] if r['flag'] else '')
                put('net', r['net'] if r['flag'] else '')
            elif key == 'sg':
                put('ln', r['ln'])
    return E


# ===================================================================== more reports
AUX_CODE = {'': 0, 'acc': 1, 'unit': 2, 'emp': 3, 'prod': 4, 'cls': 5, 'seg': 6}
ACC_KINDS = {'cash': [1], 'bank': [2], 'ocash': [3, 4, 5, 6]}


def dash(a, b):
    return '—' if abs(b) < 0.005 else a / b


def div0(a, b):
    return '' if abs(b) < 0.000001 else a / b


def kname(m, k):
    if k <= 0:
        return ''
    ki, a = k // E4, k - (k // E4) * E4
    key, code, name, aux, side = KM[ki - 1]
    ax = AUX_CODE[aux]
    if ax == 0 or (a == 0 and ax not in (2, 4)):
        return name
    if ax == 1:
        s = tr(m.acc[max(1, a)]['name'])
    elif ax == 2:
        s = '（没有往来单位）' if a == 0 else tr(m.dw[a]['name'])
    elif ax == 3:
        s = tr(m.yg[max(1, a)]['name'])
    elif ax == 4:
        s = '（尾差）' if a == 0 else tr(m.sp[a]['name'])
    elif ax == 5:
        s = ASSET_CLS[max(1, a) - 1]
    else:
        s = SEGS[max(1, a) - 1]
    return f'{name}—{s}'


def kcode(k):
    return '' if k <= 0 else KM[k // E4 - 1][1]


def qtxt(q):
    if q == int(q):
        return str(int(q))
    return ('%.2f' % q).rstrip('0').rstrip('.')


class Vouchers:
    """首页选的那个月所有的凭证（跟凭证底稿一样的顺序）：[(vno, date, type name, memo, [(key, amt)…])]"""
    def __init__(self, m, v):
        self.m, self.v = m, v
        vm = v.vm
        out = []
        if vm:
            zj = [(i, r) for i, r in enumerate(m.rows['zj']) if r['ok'] and r['mi'] == vm and i < CAP[ZJ]]
            for n_, (i, r) in enumerate(zj, 1):
                lines = [(key, amt) for src, i2, X, key, amt, mo in m.lines if src == 'zj' and i2 == i]
                out.append(('记账', r['du'], self.memo_zj(r), lines))
            for p, mk, vd, name, sl in SRC_T:
                key_ = {'xs': 'xs', 'zl': 'zl', 'cg': 'cg', 'tz': 'tz', 'zc': 'zc', 'fy': 'fy', 'wt': 'wt', 'gz': 'gz', 'sg': 'sg'}[p]
                for i, r in enumerate(m.rows[key_]):
                    if i >= CAP[SHEET[p]] or not r['ok']:
                        continue
                    if p == 'zl' and mk == 'mk3':
                        mon, dt_ = (r['mr'] if (r['compu'] != 0 or r['depu'] != 0) else 0), r['rdu']
                    elif p == 'zc' and mk == 'mk7':
                        mon, dt_ = r['dmo'], v.eod
                    elif p == 'zc':
                        mon, dt_ = (r['mi'] if r['op'] == 0 else 0), r['du']
                    elif p == 'gz':
                        mon, dt_ = r['mi'], v.eod
                    elif p == 'sg':
                        mon, dt_ = (r['mi'] if r['ln'] == 1 else 0), r['du']
                    else:
                        mon, dt_ = r['mi'], r['du']
                    if mon != vm:
                        continue
                    if p == 'sg':
                        lines = [(key, amt) for src, i2, X, key, amt, mo in m.lines if src == 'sg'
                                 and m.rows['sg'][i2]['gk'] == r['gk']]
                    else:
                        lines = [(key, amt) for src, i2, X, key, amt, mo in m.lines if src == p and i2 == i and X in sl]
                    out.append((name, dt_, self.memo_src(p, mk, r), lines))
            for st, lines in enumerate(self.sys_lines(), 1):
                if any(abs(a) > 0.005 for k, a in lines):
                    out.append((SYS_T[st - 1], v.eod, ['计提本月提成', '计提本月折旧', '待摊费用本月摊销', '存货尾差调整（月末加权平均）',
                                                       '结转本月损益', '年末结转本年利润、股东取款'][st - 1],
                                [(k, a) for k, a in lines if abs(a) > 0.005]))
        self.list = out
        nji = sum(1 for z in out if z[0] == '记账')
        self.vnos = []
        for h, z in enumerate(out, 1):
            self.vnos.append(f'记-{h:03d}' if z[0] == '记账' else f'转-{h - nji:03d}')

    def memo_zj(self, r):
        m = self.m
        memo = tr(r['row'].get('memo'))
        if memo:
            return memo
        s = tr(m.cat[r['cat_i']]['name']) if r['cat_i'] > 0 else '待查'
        return s + (' ' + tr(m.dw[r['p']]['name']) if r['p'] > 0 else '')

    def memo_src(self, p, mk, r):
        m = self.m
        prod = lambda: tr(m.sp[max(1, r['g'])]['name'])
        unit = lambda: tr(m.sp[max(1, r['g'])].get('unit'))
        cust = lambda: f'（{tr(m.dw[r["p"]]["name"])}）' if r['p'] > 0 else ''
        if p == 'xs':
            return f'销售 {prod()} {qtxt(r["qty"])}{unit()}{cust()}'
        if p == 'zl' and mk == 'mk':
            return f'出租 {prod()} {qtxt(r["qty"])}{unit()}{cust()}'
        if p == 'zl':
            return f'租赁归还 {prod()}' + ('，赔偿' if r['compu'] != 0 else '') + ('，押金抵扣' if r['depu'] != 0 else '') + cust()
        if p == 'cg':
            return f'采购入库 {prod()} {qtxt(r["qty"])}{unit()}' + (f'（{tr(m.dw[r["p"]]["name"])}）' if r['p'] > 0 else '')
        if p == 'tz':
            return f'{TZ_KINDS[max(1, r["kind_i"]) - 1]} {prod()} {qtxt(r["qty"])}{unit()}'
        if p == 'zc' and mk == 'mk':
            return f'资产增加 {r["name"]}'
        if p == 'zc':
            return f'资产处置 {r["name"]}'
        if p == 'fy':
            return f'费用登记 {tr(m.cat[max(1, r["cat_i"])]["name"])}' + (f'（{tr(m.dw[r["p"]]["name"])}）' if r['p'] > 0 else '')
        if p == 'wt':
            return WT_KINDS[max(1, r['kind_i']) - 1] + (f' {tr(m.dw[r["p"]]["name"])}' if r['p'] > 0 else '')
        if p == 'gz':
            return f'计提工资 {tr(m.yg[max(1, r["e"])]["name"])} {self.v.y}年{self.v.mo}月'
        return r['memo']

    def sys_lines(self):
        m, v = self.m, self.v
        vm = v.vm
        out = [[] for _ in SYS_T]
        ne = len(m.yg.rows)
        g = lambda e, k: m.ygd[(e, vm)][k]
        out[0].append((K['sell'] * E4 + 1, xround(sum(g(e, 'cs') for e in range(1, ne + 1)))))
        out[0].append((K['sell'] * E4 + 2, xround(sum(g(e, 'cr') for e in range(1, ne + 1)))))
        for e in range(1, N_YG + 1):
            out[0].append((K['pay'] * E4 + e, xround(-g(e, 'ct')) if e <= ne else 0.0))
        zc = [r for i, r in enumerate(m.rows['zc']) if i < CAP[ZC]]
        dmon = lambda r: m.depcum(r, v.t1) - m.depcum(r, v.t0)
        pk = lambda r: K[DEP_KM[r['to_i'] - 1]] * E4 + r['seg_i'] if r['ok'] else 0
        for k in DEP_KM:
            for s in (1, 2, 3):
                key = K[k] * E4 + s
                out[1].append((key, xround(sum(dmon(r) for r in zc if pk(r) == key))))
        for ci in range(1, len(ASSET_CLS) + 1):
            out[1].append((K['acd'] * E4 + ci, xround(-sum(dmon(r) for r in zc if r['cls_i'] == ci))))
        fy = [r for i, r in enumerate(m.rows['fy']) if i < CAP[FY]]
        amon = lambda r: m.am(r, v.t1) - m.am(r, v.t0)
        fpk = lambda r: m.plk(r['plc']) * E4 + r['seg_i'] if r['ok'] else 0
        for k in PL_KEYS:
            for s in (1, 2, 3):
                key = K[k] * E4 + s
                out[2].append((key, xround(sum(amon(r) for r in fy if fpk(r) == key))))
        out[2].append((K['ppd'] * E4, xround(-sum(amon(r) for r in fy))))
        td = sum(m.inv[(gg, vm)]['td'] for gg in range(1, len(m.sp.rows) + 1)) if vm else 0
        out[3].append((K['inv'] * E4, xround(td)))
        out[3].append((K['cogs'] * E4 + 1, xround(-td)))
        mo = v.base + v.mo
        for k in PL_KEYS:
            for s in (1, 2, 3):
                out[4].append((K[k] * E4 + s, xround(-v.plv(k, s, mo))))
        out[4].append((K['ytd'] * E4, xround(-v.np_(mo) if v.valid(mo) else 0)))
        ynp = v.ynp(12)
        ywd = v.ywd(12)
        dec = v.mo == 12
        out[5] += [(K['ytd'] * E4, xround(ynp) if dec else 0), (K['re'] * E4, xround(-ynp) if dec else 0),
                   (K['re'] * E4, xround(ywd) if dec else 0), (K['div'] * E4, xround(-ywd) if dec else 0)]
        return out


SHEET = {'zj': ZJ, 'xs': XS, 'zl': ZL, 'cg': CG, 'tz': TZ, 'zc': ZC, 'fy': FY, 'wt': WT, 'gz': GZ, 'sg': SG}


def expected_more(m, v, ROWS):
    E = {}
    put = lambda sheet, cell, val: E.__setitem__((sheet, cell), val)
    lrv = {'m': v.pl_lines('m'), 'y': v.pl_lines('y')}
    bsv = {pt: v.bs_all(pt) for pt in ('m1', 'y0', 'm0')}
    # ---------------------------------------------------------------- 财务比率
    bl = ROWS['bl']
    for col_, pt, which in (('B', 'm1', 'm'), ('C', 'y0', 'y')):
        b = bsv[pt]
        put(BL, f'{col_}{bl["dr"]}', dash(b['tl'], b['ta']))
        put(BL, f'{col_}{bl["cr"]}', dash(b['ca'], b['cl']))
        put(BL, f'{col_}{bl["qr"]}', dash(b['ca'] - b['inv'], b['cl']))
    for col_, which, pt0 in (('B', 'm', 'm0'), ('C', 'y', 'y0')):
        L = lrv[which]
        put(BL, f'{col_}{bl["gm"]}', dash(L[1] - L[5], L[1]))
        put(BL, f'{col_}{bl["opm"]}', dash(L[14], L[1]))
        put(BL, f'{col_}{bl["npm"]}', dash(L[19], L[1]))
        put(BL, f'{col_}{bl["cpm"]}', dash(L[17], L[5] + L[9] + L[10] + L[12] + L[13]))
        for s, key in ((1, 'gms'), (2, 'gmr')):
            rev = xround(v.item(['rev', 'orev'], (s,), which, -1))
            cost = xround(v.item(['cogs', 'ocost'], (s,), which))
            put(BL, f'{col_}{bl[key]}', dash(rev - cost, rev))
        avg = lambda k: (bsv[pt0][k] + bsv['m1'][k]) / 2
        days = v.mdays if which == 'm' else v.ydays
        for key, dkey, num, k in (('it', 'itd', L[5], 'inv'), ('rt', 'rtd', L[1], 'ar'), ('tat', None, L[1], 'ta')):
            x = dash(num, avg(k))
            put(BL, f'{col_}{bl[key]}', x)
            if dkey:
                put(BL, f'{col_}{bl[dkey]}', '—' if not isinstance(x, float) or x == 0 else days / x)
    # ---------------------------------------------------------------- 科目余额表
    r = 7
    tot = {c: 0.0 for c in 'CDEFGHIJ'}
    vm, t0, t1 = v.vm, v.t0, v.t1
    ymons = list(range(v.ys, v.t1 + 1)) if v.t1 >= 1 else []

    def bus(lo, hi, months, sign):
        return sum(amt for src, i, X, key, amt, mo in m.lines if lo <= key < hi and mo in months and (amt > 0 if sign > 0 else amt < 0))

    for i, (k, code, name, aux, side) in enumerate(KM):
        lo, hi = (i + 1) * E4, (i + 2) * E4
        dm = bus(lo, hi, [vm], 1) if vm else 0.0
        cm = -bus(lo, hi, [vm], -1) if vm else 0.0
        dy = bus(lo, hi, ymons, 1) if v.t1 >= 1 else 0.0
        cy = -bus(lo, hi, ymons, -1) if v.t1 >= 1 else 0.0
        sd, sc, yd_, yc_ = sys_dc(m, v, k)
        if vm:
            dm += sd
            cm += sc
        if v.t1 >= 1:
            dy += yd_
            cy += yc_
        b0, b1 = v.kb(k, 'm0'), v.kb(k, 'm1')
        vals = dict(C=max(0, b0), D=max(0, -b0), E=dm if vm else 0.0, F=cm if vm else 0.0, G=dy if v.t1 >= 1 else 0.0,
                    H=cy if v.t1 >= 1 else 0.0, I=max(0, b1), J=max(0, -b1))
        for c_, val in vals.items():
            put(KMB, f'{c_}{r}', val)
            tot[c_] += val
        r += 1
        if k in ACC_KINDS:
            for a in range(1, N_ACC + 1):
                ok = a <= len(m.acc.rows) and m.acc[a]['ok'] and m.acc[a]['t'] in ACC_KINDS[k]
                if not ok:
                    continue          # 没有的账户不占行（一行接一行）
                else:
                    put(KMB, f'B{r}', '　　' + tr(m.acc[a]['name']))
                    key = m.acck(m.acc[a]['t']) * E4 + a
                    zb0, zb1 = v.acc_bal(a, 'm0'), v.acc_bal(a, 'm1')
                    zl_ = lambda months, sg: sum(amt for src, i2, X, kk, amt, mo in m.lines if src == 'zj' and kk == key and mo in months
                                                 and (amt > 0 if sg > 0 else amt < 0))
                    im = zl_([vm], 1) if vm else 0.0
                    om = -zl_([vm], -1) if vm else 0.0
                    iy = zl_(ymons, 1) if v.t1 >= 1 else 0.0
                    oy = -zl_(ymons, -1) if v.t1 >= 1 else 0.0
                    for c_, val in dict(C=max(0, zb0), D=max(0, -zb0), E=im, F=om, G=iy, H=oy, I=max(0, zb1), J=max(0, -zb1)).items():
                        put(KMB, f'{c_}{r}', val)
                r += 1
    while r < 7 + len(KM) + N_ACC:
        for c_ in 'ABCDEFGHIJ':
            put(KMB, f'{c_}{r}', '')
        r += 1
    for c_, val in tot.items():
        put(KMB, f'{c_}6', val)
    put(KMB, 'E4', 0.0)
    put(KMB, 'F4', '✓ 平衡')
    # ---------------------------------------------------------------- 凭证列表、记账凭证
    V = Vouchers(m, v)
    r0 = ROWS['pzl']
    for h, (tname, dt_, memo, lines) in enumerate(V.list, 1):
        y = r0 + h - 1
        dr = sum(a for k, a in lines if a > 0)
        cr = -sum(a for k, a in lines if a < 0)
        put(PZL, f'A{y}', V.vnos[h - 1])
        put(PZL, f'B{y}', dt_)
        put(PZL, f'C{y}', tname)
        put(PZL, f'D{y}', memo)
        put(PZL, f'E{y}', dr)
        put(PZL, f'F{y}', cr)
        put(PZL, f'G{y}', '✓' if abs(dr - cr) < 0.005 else '✗ 不平')
    put(PZL, f'A{r0 + len(V.list)}', '')
    put(PZL, 'E3', 0)
    sel = v.pz_vno
    hsel = (V.vnos.index(sel) + 1 if sel in V.vnos else 0) if sel else (1 if V.list else 0)
    pr = ROWS['pz']['r0']
    if hsel:
        tname, dt_, memo, lines = V.list[hsel - 1]
        lines = [(k, a) for k, a in lines if k > 0]
        deb = [(k, a) for k, a in lines if a > 0.005]
        cre = [(k, a) for k, a in lines if a < -0.005]
        for j, (k, a) in enumerate(deb + cre):
            y = pr + j
            put(PZ, f'A{y}', memo)
            put(PZ, f'B{y}', kcode(k))
            put(PZ, f'C{y}', kname(m, k))
            put(PZ, f'D{y}', a if a > 0 else '')
            put(PZ, f'E{y}', -a if a < 0 else '')
        y = pr + len(deb) + len(cre)
        put(PZ, f'A{y}', '合　计')
        put(PZ, f'D{y}', sum(a for k, a in lines if a > 0))
        put(PZ, f'E{y}', -sum(a for k, a in lines if a < 0))
        put(PZ, f'A{y + 1}', '制单：　　　审核：　　　记账：')
        put(PZ, f'A{y + 2}', '')
        put(PZ, 'D4', '借贷平衡 ✓')
    else:
        put(PZ, f'A{pr}', '合　计')
    return E


def sys_dc(m, v, k):
    """系统凭证、结转损益的借方、贷方：(本月借, 本月贷, 本年借, 本年贷)"""
    pos = lambda x: max(0.0, x)
    rows_m = [v.base + v.mo]
    rows_y = [v.base + r for r in range(1, v.mo + 1)]
    if k in PL_KEYS:
        out = []
        for mons in (rows_m, rows_y):
            d = c = 0.0
            for mo in mons:
                if not v.valid(mo):
                    continue
                for s in (1, 2, 3):
                    sv = v.plv(k, s, mo, 's')
                    bv = v.plv(k, s, mo, 'b')
                    d += pos(sv) + pos(-(bv + sv))
                    c += pos(-sv) + pos(bv + sv)
            out += [d, c]
        return tuple(out)
    if k == 'inv':
        tds = lambda mo: xround(sum(m.inv[(g, mo)]['td'] for g in range(1, len(m.sp.rows) + 1))) if v.valid(mo) else 0.0
        tm = tds(v.vm) if v.vm else 0.0
        ty = [tds(mo) for mo in rows_y]
        return pos(tm), pos(-tm), sum(pos(x) for x in ty), sum(pos(-x) for x in ty)
    if k in ('acd', 'ppd'):
        f = (lambda t: sum(m.depcum(r, t) for i, r in enumerate(m.rows['zc']) if i < CAP[ZC])) if k == 'acd' else \
            (lambda t: sum(m.am(r, t) for i, r in enumerate(m.rows['fy']) if i < CAP[FY]))
        dlt = f(v.t1) - f(v.t0)
        dy = f(v.t1) - f(v.y0)
        return pos(-dlt), pos(dlt), 0.0, dy
    if k == 'pay':
        ne = len(m.yg.rows)
        cts = lambda mons: [m.ygd[(e, mo)]['ct'] for e in range(1, ne + 1) for mo in mons if 1 <= mo <= N_MON]
        mm = cts([v.vm]) if v.vm else []
        yy = cts(list(range(v.ys, v.t1 + 1)))
        return -sum(x for x in mm if x < 0), sum(x for x in mm if x > 0), -sum(x for x in yy if x < 0), sum(x for x in yy if x > 0)
    if k in ('ytd', 're', 'div'):
        np_m = v.np_(v.base + v.mo) if v.valid(v.base + v.mo) else 0.0
        ynp, ywd = v.ynp(12), v.ywd(12)
        dec = v.mo == 12
        if k == 'ytd':
            dm = pos(-np_m) + (pos(ynp) if dec else 0)
            cm = pos(np_m) + (pos(-ynp) if dec else 0)
            nps = [v.np_(mo) for mo in rows_y if v.valid(mo)]
            dy = sum(pos(-x) for x in nps) + (pos(ynp) if dec else 0)
            cy = sum(pos(x) for x in nps) + (pos(-ynp) if dec else 0)
            return dm, cm, dy, cy
        if k == 're':
            d_ = (pos(-ynp) + pos(ywd)) if dec else 0.0
            c_ = (pos(ynp) + pos(-ywd)) if dec else 0.0
            return d_, c_, d_, c_
        d_ = pos(-ywd) if dec else 0.0
        c_ = pos(ywd) if dec else 0.0
        return d_, c_, d_, c_
    return 0.0, 0.0, 0.0, 0.0


# ===================================================================== the lists (进销存、业绩、工资、租赁、往来、资金、费用、经营分析) and 首页
def listed(items, sort_key=None):
    """items: [(i, flag, values)]; master order (sort_key None) or by sort_key desc (ties: the later item first)"""
    rows = [(i, vals) for i, flag, vals in items if flag]
    if sort_key:
        rows.sort(key=lambda z: (round(sort_key(z[1]), 2) + z[0] / 1000000), reverse=True)
    return rows


def put_list(E, sheet, R, rows, spec, n_show=None):
    """spec: [(column, key or fn(vals, k))]; R: {'r0', 'show'}"""
    n_show = n_show or R['show']
    for k in range(n_show):
        y = R['r0'] + k
        if k < len(rows):
            i, vals = rows[k]
            for col_, what in spec:
                E[(sheet, f'{col_}{y}')] = what(vals, k) if callable(what) else vals[what]
        else:
            E[(sheet, f'{spec[0][0]}{y}')] = ''


def expected_lists(m, v, ROWS):
    E = {}
    vm, ys, t1 = v.vm, v.ys, v.t1
    ymons = list(range(ys, t1 + 1))
    seg_name = lambda i: SEGS[max(1, i) - 1]
    # ---------------------------------------------------------------- 进销存
    items = []
    for g, sp in enumerate(m.sp.rows, 1):
        inv = m.inv.get((g, vm)) if vm else None
        z = lambda k: inv[k] if inv else 0.0
        vals = dict(name=tr(sp['name']), unit=tr(sp.get('unit')), oq=z('oq'), ov=z('ov'), pq=z('pq'), pv=z('pv'), sq=z('sq'), sva=z('sva'),
                    zq=z('zq'), zv=z('zv'), cq=z('cq'), cv=z('cv'), u=z('u'), aq=z('qU') + z('qT'), av=z('tva') + z('vT'),
                    ysq=sum(m.inv[(g, mo)]['sq'] for mo in ymons), ysv=sum(m.inv[(g, mo)]['sva'] for mo in ymons))
        flag = sp['ok'] and any(vals[k] != 0 for k in ('oq', 'ov', 'pq', 'sq', 'aq', 'zq', 'cq', 'cv', 'ysq'))
        items.append((g, flag, vals))
    rows = listed(items)
    put_list(E, JXC, ROWS['jxc'], rows, [('A', 'name'), ('B', 'unit'), ('C', 'oq'), ('D', 'ov'), ('E', 'pq'), ('F', 'pv'), ('G', 'sq'),
                                          ('H', 'sva'), ('I', 'aq'), ('J', 'av'), ('K', 'zq'), ('L', 'zv'), ('M', 'cq'), ('N', 'cv'),
                                          ('O', 'u'), ('P', 'ysq'), ('Q', 'ysv')])
    tr_ = ROWS['jxc']['tot']
    for col_, k in zip('CDEFGHIJKLMNPQ', ['oq', 'ov', 'pq', 'pv', 'sq', 'sva', 'aq', 'av', 'zq', 'zv', 'cq', 'cv', 'ysq', 'ysv']):
        E[(JXC, f'{col_}{tr_}')] = sum(vals[k] for i, vals in rows)
    # ---------------------------------------------------------------- 员工业绩 ①
    ne = len(m.yg.rows)
    items = []
    for e, emp in enumerate(m.yg.rows, 1):
        g = lambda k, mons: sum(m.ygd[(e, mo)][k] for mo in mons if 1 <= mo <= N_MON)
        vals = dict(name=tr(emp['name']), seg=seg_name(emp['seg_i']))
        for k in ('sp', 'sb', 'rp', 'cs', 'cr', 'ct'):
            vals[k] = g(k, [vm]) if vm else 0.0
        vals.update(ysp=g('sp', ymons), yrp=g('rp', ymons), yct=g('ct', ymons))
        vals['rule'] = rule_text(m, emp)
        items.append((e, bool(emp['ok']), vals))
    rows = listed(items)
    put_list(E, YJ, ROWS['yj'], rows, [('A', 'name'), ('B', 'seg'), ('C', 'sp'), ('D', 'sb'), ('E', 'rp'), ('F', 'cs'), ('G', 'cr'),
                                        ('H', 'ct'), ('I', 'ysp'), ('J', 'yrp'), ('K', 'yct'), ('L', 'rule')])
    tr_ = ROWS['yj']['tot']
    for col_, k in zip('CDEFGHIJK', ['sp', 'sb', 'rp', 'cs', 'cr', 'ct', 'ysp', 'yrp', 'yct']):
        E[(YJ, f'{col_}{tr_}')] = sum(vals[k] for i, vals in rows)
    # ② 选一个员工
    emp_i = 0
    if v.yj_emp:
        emp_i = m.yg.vidx(v.yj_emp)
        emp_i = emp_i if emp_i > 0 else 0
        hit = [i for i, r in enumerate(m.yg.rows, 1) if tr(r['name']).lower() == tr(v.yj_emp).lower()]
        emp_i = hit[0] if hit else 0
    else:
        emp_i = rows[0][0] if rows else 0
    lo, hi = (ys, t1) if v.yj_period == '本年' else (vm, vm)
    for pre, (tr2, d0) in (('xs', ROWS['yj_xs']), ('zl', ROWS['yj_zl'])):
        det = []
        if emp_i and lo >= 1:
            for i, r in enumerate(m.rows[pre]):
                if i >= CAP[SHEET[pre]] or not r['ok'] or r['e'] != emp_i or not (lo <= r['mi'] <= hi):
                    continue
                det.append(r)
        for k in range(N_DET_(m)):
            y = d0 + k
            if k < len(det):
                r = det[k]
                base = r['cb'] if pre == 'xs' else r['amtu']
                yg = m.ygd[(emp_i, r['mi'])]
                sb = yg['sb'] if pre == 'xs' else yg['rp']
                cm_ = yg['cs'] if pre == 'xs' else yg['cr']
                E[(YJ, f'A{y}')] = r['du']
                E[(YJ, f'B{y}')] = r['no']
                E[(YJ, f'C{y}')] = tr(m.dw[r['p']]['name']) if r['p'] > 0 else ''
                E[(YJ, f'D{y}')] = tr(r['row'].get('event'))
                E[(YJ, f'E{y}')] = tr(m.sp[max(1, r['g'])]['name'])
                E[(YJ, f'F{y}')] = r['qty']
                E[(YJ, f'G{y}')] = r['amtu']
                E[(YJ, f'H{y}')] = base
                E[(YJ, f'I{y}')] = 0 if abs(sb) < 0.005 else xround(cm_ * base / sb)
            else:
                E[(YJ, f'A{y}')] = ''
                break
    # ---------------------------------------------------------------- 工资汇总
    items = []
    for e, emp in enumerate(m.yg.rows, 1):
        gzr = [r for i, r in enumerate(m.rows['gz']) if i < CAP[GZ] and r['ok'] and r['e'] == e and r['mi'] == vm] if vm else []
        s_ = lambda k: sum(r[k] for r in gzr)
        vals = dict(name=tr(emp['name']), seg=seg_name(emp['seg_i']))
        for k in ('base', 'allow', 'bonus', 'cadj', 'ded', 'gross', 'ssp', 'tax', 'net', 'ssc'):
            vals[k] = s_(k)
        vals['ct'] = m.ygd[(e, vm)]['ct'] if vm else 0.0
        key = K['pay'] * E4 + e
        vals['paid'] = sum(amt for src, i, X, kk, amt, mo in m.lines if src == 'zj' and X == 'B' and kk == key and mo == vm) if vm else 0.0
        paid_cum = sum(amt for src, i, X, kk, amt, mo in m.lines if src in ('zj', 'gz') and X == 'B' and kk == key and 1 <= mo <= t1)
        ct_cum = sum(m.ygd[(e, mo)]['ct'] for mo in range(1, t1 + 1))
        vals['owe'] = N(emp.get('w0')) - (0 if t1 < 1 else paid_cum - ct_cum) if emp['ok'] else N(emp.get('w0'))
        flag = emp['ok'] and (vals['gross'] != 0 or vals['ct'] != 0 or vals['paid'] != 0 or abs(vals['owe']) > 0.005)
        items.append((e, flag, vals))
    rows = listed(items)
    put_list(E, GZH, ROWS['gzh'], rows, [('A', 'name'), ('B', 'seg'), ('C', 'base'), ('D', 'allow'), ('E', 'bonus'), ('F', 'cadj'),
                                          ('G', 'ded'), ('H', 'gross'), ('I', 'ct'), ('J', lambda z, k: z['gross'] + z['ct']),
                                          ('K', 'ssp'), ('L', 'tax'), ('M', lambda z, k: z['net'] + z['ct']), ('N', 'ssc'),
                                          ('O', lambda z, k: z['gross'] + z['ct'] + z['ssc']), ('P', 'paid'), ('Q', 'owe')])
    # ---------------------------------------------------------------- 租赁汇总 ①
    items = []
    zl = [r for i, r in enumerate(m.rows['zl']) if i < CAP[ZL]]
    zc = [r for i, r in enumerate(m.rows['zc']) if i < CAP[ZC]]
    for g, sp in enumerate(m.sp.rows, 1):
        pool = sum(r['qu'] * (1 - (r['dfrac'] if r['dmo'] > 0 and t1 >= r['dmo'] else 0)) for r in zc
                   if r['ok'] and r['cls_i'] == 1 and r['g'] == g and r['g'] > 0 and (r['op'] == 1 or t1 >= r['mi']))
        mz = lambda key, mk, mons: sum(r[key] for r in zl if r['ok'] and r['g'] == g and r[mk] in mons)
        out_ = sum(r['qty'] for r in zl if r['ok'] and r['g'] == g and r['mi'] <= t1 and (r['mr'] == 0 or r['mr'] > t1))
        vals = dict(name=tr(sp['name']), pool=pool, q=mz('qty', 'mi', [vm]) if vm else 0.0, a=mz('amtu', 'mi', [vm]) if vm else 0.0,
                    rq=mz('rq', 'mr', [vm]) if vm else 0.0, lq=mz('lq', 'mr', [vm]) if vm else 0.0, cp=mz('compu', 'mr', [vm]) if vm else 0.0,
                    out=out_, yq=mz('qty', 'mi', ymons), ya=mz('amtu', 'mi', ymons), yc=mz('compu', 'mr', ymons))
        flag = sp['ok'] and any(vals[k] != 0 for k in ('pool', 'q', 'rq', 'out', 'yq'))
        items.append((g, flag, vals))
    rows = listed(items)
    put_list(E, ZLH, ROWS['zlh'], rows, [('A', 'name'), ('B', 'pool'), ('C', 'q'), ('D', 'a'), ('E', 'rq'), ('F', 'lq'), ('G', 'cp'),
                                          ('H', 'out'), ('I', lambda z, k: div0(z['out'], z['pool'])), ('J', 'yq'), ('K', 'ya'),
                                          ('L', 'yc')])
    # ② 没还的
    d0 = ROWS['zlh_list']
    outs = [r for r in zl if r['ok'] and r['mi'] <= t1 and (r['mr'] == 0 or r['mr'] > t1)] if t1 >= 1 else []
    for k in range(min(len(outs) + 1, N_DET_(m))):
        y = d0 + k
        if k < len(outs):
            r = outs[k]
            E[(ZLH, f'A{y}')] = r['du']
            E[(ZLH, f'F{y}')] = r['qty']
            E[(ZLH, f'H{y}')] = v.eod - r['du']
            E[(ZLH, f'I{y}')] = -v.unit_bal(r['p'], 'd', 'm1') if r['p'] > 0 else 0
        else:
            E[(ZLH, f'A{y}')] = ''
    # ---------------------------------------------------------------- 往来余额
    items = []
    for i in range(1, len(m.dw.rows) + 2):
        p = i - 1
        u = m.dw[p] if p > 0 else None
        hb = lambda pt: v.unit_bal(p, 'h', pt)
        h1 = hb('m1')
        cust = p > 0 and u['type_i'] == 1
        sy = sum(r['amtu'] for r in m.rows['xs'] if r['ok'] and r['p'] == p and r['mi'] in ymons) if p > 0 else 0.0
        ry = (sum(r['amtu'] for r in m.rows['zl'] if r['ok'] and r['p'] == p and r['mi'] in ymons)
              + sum(r['compu'] for r in m.rows['zl'] if r['ok'] and r['p'] == p and r['mr'] in ymons)) if p > 0 else 0.0
        kh = m.kh(p) * E4 + p
        cm = sum(amt for src, i2, X, key, amt, mo in m.lines if src == 'zj' and X == 'B' and key == kh and mo == vm) if vm else 0.0
        vals = dict(name='（没有往来单位的）' if p == 0 else tr(u['name']), type='' if p == 0 else DW_TYPES[max(1, u['type_i']) - 1],
                    hy0=hb('y0'), biz=sy + ry, cm=-cm, ar=max(0, h1) if cust else 0, adv=max(0, -h1) if cust else 0,
                    ap=0 if cust else max(0, -h1), pre=0 if cust else max(0, h1), dep=-v.unit_bal(p, 'd', 'm1'),
                    o=v.unit_bal(p, 'o', 'm1'), ln=-v.unit_bal(p, 'l', 'm1'))
        okp = True if p == 0 else bool(u['ok'])
        if p > 0 and not u['ok']:
            for k in ('hy0', 'ar', 'adv', 'ap', 'pre', 'dep', 'o', 'ln'):
                vals[k] = 0.0
        flag = okp and any(abs(vals[k]) > 0.005 for k in ('hy0', 'biz', 'cm', 'ar', 'adv', 'ap', 'pre', 'dep', 'o', 'ln'))
        items.append((i, flag, vals))
    rows = listed(items)
    put_list(E, WL, ROWS['wl'], rows, [('A', 'name'), ('B', 'type'), ('C', 'hy0'), ('D', 'biz'), ('E', 'cm'), ('F', 'ar'), ('G', 'adv'),
                                        ('H', 'ap'), ('I', 'pre'), ('J', 'dep'), ('K', 'o'), ('L', 'ln')])
    # ---------------------------------------------------------------- 资金汇总 ①②
    items = []
    for a, acc in enumerate(m.acc.rows, 1):
        key = m.acck(acc['t']) * E4 + a
        z = lambda months, sg: sum(amt for src, i2, X, kk, amt, mo in m.lines if src == 'zj' and kk == key and mo in months
                                   and (amt > 0 if sg > 0 else amt < 0))
        vals = dict(name=tr(acc['name']), type=ACC_TYPES[max(1, acc['t']) - 1], y0=v.acc_bal(a, 'y0'), m0=v.acc_bal(a, 'm0'),
                    im=z([vm], 1) if vm else 0.0, om=-z([vm], -1) if vm else 0.0, m1=v.acc_bal(a, 'm1'),
                    iy=z(ymons, 1) if t1 >= 1 else 0.0, oy=-z(ymons, -1) if t1 >= 1 else 0.0)
        items.append((a, bool(acc['ok']), vals))
    rows = listed(items)
    put_list(E, ZJH, ROWS['zjh'], rows, [('A', 'name'), ('B', 'type'), ('C', 'y0'), ('D', 'm0'), ('E', 'im'), ('F', 'om'), ('G', 'm1'),
                                          ('H', 'iy'), ('I', 'oy')])
    A_ = 0
    if v.zjh_acc:
        hit = [i for i, r in enumerate(m.acc.rows, 1) if tr(r['name']).lower() == tr(v.zjh_acc).lower()]
        A_ = hit[0] if hit else 0
    else:
        A_ = rows[0][0] if rows else 0
    d0 = ROWS['zjh_list']
    det = [r for i, r in enumerate(m.rows['zj']) if i < CAP[ZJ] and r['ok'] and r['mi'] == vm and (r['acc_i'] == A_ or r['pe'] == A_)] \
        if A_ and vm else []
    bal = v.acc_bal(A_, 'm0') if A_ else 0.0
    for k in range(min(len(det) + 1, N_DET_(m))):
        y = d0 + k
        if k < len(det):
            r = det[k]
            amt = r['net'] if r['acc_i'] == A_ else -r['net']
            bal += amt
            E[(ZJH, f'A{y}')] = r['du']
            E[(ZJH, f'B{y}')] = r['vno']
            E[(ZJH, f'F{y}')] = max(0, amt)
            E[(ZJH, f'G{y}')] = max(0, -amt)
            E[(ZJH, f'H{y}')] = bal
        else:
            E[(ZJH, f'A{y}')] = ''
    # ---------------------------------------------------------------- 费用明细
    items = []
    for ci, cat in enumerate(m.cat.rows, 1):
        vals = dict(name=tr(cat['name']), ct=cat['ct'])
        sign = -1 if cat['ct'] == CT['收入'] else 1
        for k in range(1, 13):
            mo = v.base + k
            if not (1 <= mo <= N_MON):
                vals[f'm{k}'] = 0.0
                continue
            zj_ = sum(-r['net'] for i, r in enumerate(m.rows['zj']) if i < CAP[ZJ] and r['ok'] and not r['bad']
                      and r['ct'] in (CT['费用'], CT['收入']) and r['cat_i'] == ci and r['mi'] == mo)
            fy1 = sum(r['amt'] for i, r in enumerate(m.rows['fy']) if i < CAP[FY] and r['ok'] and r['nu'] == 1 and r['cat_i'] == ci
                      and r['mi'] == mo)
            fya = sum(m.am(r, mo) - m.am(r, mo - 1) for i, r in enumerate(m.rows['fy']) if i < CAP[FY] and r['ok'] and r['cat_i'] == ci)
            vals[f'm{k}'] = sign * (zj_ + fy1 + fya)
        flag = cat['ok'] and cat['ct'] in (CT['费用'], CT['收入'])
        items.append((ci, flag, vals))
    rows = listed(items)
    spec = [('A', 'name'), ('B', lambda z, k: CAT_TYPES[max(1, z['ct']) - 1])] + [(CL(3 + k), f'm{k}') for k in range(1, 13)]
    spec += [('P', lambda z, k: sum(z[f'm{j}'] for j in range(1, v.mo + 1))), ('Q', lambda z, k: sum(z[f'm{j}'] for j in range(1, 13)))]
    put_list(E, FYM, ROWS['fym'], rows, spec)
    # ---------------------------------------------------------------- 经营分析 ①
    r1, yt = ROWS['jy_m']
    for k in range(1, 13):
        y = r1 + k - 1
        mo = v.base + k
        ok = v.valid(mo)
        rv1 = -sum(v.plv(pk, 1, mo) for pk in ('rev', 'orev')) if ok else 0.0
        rv2 = -sum(v.plv(pk, 2, mo) for pk in ('rev', 'orev')) if ok else 0.0
        rv3 = -sum(v.plv(pk, 3, mo) for pk in ('rev', 'orev')) if ok else 0.0
        cost = sum(v.plv(pk, s, mo) for pk in ('cogs', 'ocost') for s in (1, 2, 3)) if ok else 0.0
        E[(JY, f'B{y}')] = xround(rv1)
        E[(JY, f'C{y}')] = xround(rv2)
        E[(JY, f'D{y}')] = xround(rv1 + rv2 + rv3)
        E[(JY, f'E{y}')] = xround(cost)
        E[(JY, f'I{y}')] = xround(v.np_(mo)) if ok else 0.0
        E[(JY, f'J{y}')] = sum(r['qty'] for r in m.rows['xs'] if r['ok'] and r['mi'] == mo)
        E[(JY, f'K{y}')] = sum(r['qty'] for r in m.rows['zl'] if r['ok'] and r['mi'] == mo)
        E[(JY, f'L{y}')] = sum(m.ygd[(e, mo)]['ct'] for e in range(1, ne + 1)) if ok else 0.0
    return E


def N_DET_(m):
    from reportyc_b import N_DET
    return N_DET


def rule_text(m, emp):
    out = []
    for s_, label_, bases, uk in (('s', '销售', COMM_BASE_S, 'rs_u'), ('r', '租赁', COMM_BASE_R, 'rr_u')):
        c = m.cm[s_]
        base = bases[c['base'] - 1] if c['base'] <= len(bases) else ''
        if emp[uk] >= 0:
            out.append(f'{label_} {base}×{emp[uk] * 100:.1f}%（个人比例）')
        elif c['mode'] == 1:
            out.append(f'{label_} {base}×{c["rate"] * 100:.1f}%')
        else:
            out.append(f'{label_} {base}·{COMM_MODES[c["mode"] - 1]}')
    return '；'.join(out)
