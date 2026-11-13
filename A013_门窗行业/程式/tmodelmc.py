"""Independent Python model of the A013 门窗业 entry book (testmc.py compares every automatic column with it); tviewmc.py does the
report book. Dates are datetime.date here; the checker turns them into serial numbers the way the cells hold them."""
import calendar
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP, ROUND_HALF_EVEN
from layoutmc import *
from presetsmc import CATS as PRE_CATS, ACCOUNTS as PRE_ACC

D = dt.date
EPOCH = D(1899, 12, 30)


# ============================================================================= Excel-like helpers
def xr(x, n=2):
    """Excel / LibreOffice ROUND: first to 15 significant digits, then half away from zero"""
    if x < 0:
        return -xr(-x, n)
    if x == 0:
        return 0.0
    d = Decimal(repr(float(x)))
    d = d.quantize(Decimal(1).scaleb(d.adjusted() - 14), rounding=ROUND_HALF_EVEN)
    return float(d.quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def isdate(v):
    return isinstance(v, (D, dt.datetime))


def isnum(v):
    return (isinstance(v, (int, float)) and not isinstance(v, bool)) or isdate(v)


def ser(d):
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - EPOCH).days


def day(n):
    return EPOCH + dt.timedelta(days=int(n))


def N(v):
    if isdate(v):
        return ser(v)
    return v if isnum(v) else 0


def sx(v):
    """TRIM(v&"")"""
    if v is None:
        return ''
    if isinstance(v, bool):
        s = 'TRUE' if v else 'FALSE'
    elif isdate(v):
        s = str(ser(v))
    elif isinstance(v, int):
        s = str(v)
    elif isinstance(v, float):
        s = str(int(v)) if v.is_integer() else ('%.15g' % v)
    else:
        s = str(v)
    return re.sub(' +', ' ', s).strip(' ')


def eq(a, b):
    return a.lower() == b.lower()


def match(lst, v):
    """MATCH(v, lst, 0) of a text (1-based; 0 when blank or missing)"""
    if v == '':
        return 0
    for i, x in enumerate(lst, 1):
        if x != '' and eq(x, v):
            return i
    return 0


def code_of(v, names):
    t = sx(v)
    return names.index(t) + 1 if t in names else 0


def pct(v, default):
    if isnum(v) and not isdate(v):
        return v / 100 if v >= 1 else v
    return default


def eom(d):
    return D(d.year, d.month, calendar.monthrange(d.year, d.month)[1])


def mdate(y, m, dd=1):
    """DATE(y, m, dd) with Excel's month / day overflow (dd = 0 is the last day of the month before)"""
    y2, m2 = y + (m - 1) // 12, (m - 1) % 12 + 1
    return D(y2, m2, 1) + dt.timedelta(days=dd - 1)


def mi(d):
    return d.year * 12 + d.month


def ymv(d):
    return d.year * 100 + d.month


def dep_t(d):
    return mi(d) - (1 if d < eom(d) else 0)


def month_in(v):
    """the 月末库存 月份 cell → first day of the month (None when blank, 0 when not readable)"""
    if v is None or sx(v) == '':
        return None
    if isdate(v):
        return D(v.year, v.month, 1)
    if isnum(v):
        if 190001 <= v <= 299912:
            return D(int(v // 100), int(v % 100), 1) if 1 <= int(v % 100) <= 12 else 0
        return day(v).replace(day=1) if v > 20000 else 0
    s = sx(v).replace('年', '-').replace('月', '').replace('/', '-').replace('.', '-')
    m_ = re.fullmatch(r'(\d{4})-(\d{1,2})(?:-(\d{1,2}))?', s)
    if not m_:
        return 0
    y, mo = int(m_.group(1)), int(m_.group(2))
    if not 1 <= mo <= 12:
        return 0
    return D(y, mo, 1)


def cum_after(x, a):
    """depreciation taken after 开账 up to the end of month index x (a = the asset's helpers)"""
    if a['R'] <= 0:
        return 0
    k = max(0, min(x, a['last'], a['dm']) - a['s0'] + 1)
    v = a['D'] * k + (a['adj'] if a['last'] <= x and a['last'] <= a['dm'] else 0)
    return xr(v)


class Row(dict):
    """a data row with the typed cells; computed keys are added as attributes of the dict"""


# ============================================================================= the entry book
class Book:
    def __init__(self, d):
        self.d = d
        s = dict(SET_DEFAULTS)
        s.update({'open': D(*__import__('presetsmc').OPEN_DATE)})
        s.update(d.get('settings', {}))
        self.s = s
        self.open = s['open'] if isdate(s.get('open')) else D(2025, 11, 1)
        self.asof = s['asof'] if isdate(s.get('asof')) else dt.date.today()
        dm = s.get('dep_m')
        self.dep_m = int(dm) if isnum(dm) and dm >= 1 else 60
        self.dep_r = pct(s.get('dep_r'), 0.05)
        self.stock0 = N(s.get('stock0'))
        fo = s.get('follow')
        self.follow = fo if isnum(fo) and fo >= 0 else 30
        self.fa_cost = 1 if sx(s.get('cmp_fa')) == '原值' else 0
        self.oi_in = 1 if sx(s.get('cmp_oi')) == '算进收入' else 0
        self.open_mi = mi(self.open)
        self.open_ym = ymv(self.open)
        self._accounts()
        self._cats()
        self._lists()
        self._parties()
        self._qc()
        self._investors()
        self._assets()
        self._investments()
        self._cash()
        self._trade()
        self._party_balances()
        self._fifo()
        self._party_status()
        self._asset_cash()
        self._investor_sums()
        self._stock()
        self._helpers()

    # ------------------------------------------------------------------ 基础资料
    def _accounts(self):
        rows = d_rows = self.d.get('accounts')
        if rows is None:
            rows = [dict(name=a[0], type=a[1], holder=a[2], open=a[3], note=a[4]) for a in PRE_ACC]
        self.acc = []
        names = [sx(a.get('name')) for a in rows]
        self.acc_names = [a.get('name') for a in rows]
        for j, a in enumerate(rows, 1):
            n = sx(a.get('name'))
            x = Row(a)
            x['j'] = j
            x['type_i'] = code_of(a.get('type'), ACC_TYPES) if n else 0
            x['first'] = 1 if n and match(names, n) == j else 0
            x['open_u'] = N(a.get('open')) if x['first'] else 0
            self.acc.append(x)

    def acct_index(self, v):
        return match([sx(a.get('name')) for a in self.acc], sx(v))

    def _cats(self):
        rows = [dict(name=c[0], type=c[1], item=c[2], db=c[3], note=c[4]) for c in PRE_CATS] + list(self.d.get('cats_extra', []))
        self.cat = []
        names = [sx(c.get('name')) for c in rows]
        items = [n for n, _g in PL_ITEMS]
        for j, c in enumerate(rows, 1):
            n = sx(c.get('name'))
            x = Row(c)
            x['j'] = j
            t = code_of(c.get('type'), CAT_TYPES) if n else 0
            x['type_i'] = t
            ic = code_of(c.get('item'), items)
            if t == CT['费用']:
                x['item_i'] = ic if ic in PL_EXP else PL_DEF[t]
            elif t == CT['其他收入']:
                x['item_i'] = ic if ic in PL_INC else PL_DEF[t]
            else:
                x['item_i'] = 0
            dc = code_of(c.get('db'), DB_KINDS)
            x['db_i'] = (dc if dc > 0 else DB_DEF.get(t, 0)) if t in DB_FREE else 0
            x['first'] = 1 if n and match(names, n) == j else 0
            self.cat.append(x)
        self.cat_names = names

    def first_cat(self, t):
        for c in self.cat:
            if c['type_i'] == t:
                return sx(c.get('name'))
        return ''

    def _lists(self):
        self.persons = list(self.d.get('persons', []))
        self.person_names = [sx(p.get('name')) for p in self.persons]
        self.proj = []
        pn = [sx(p.get('name')) for p in self.d.get('projects', [])]
        for j, p in enumerate(self.d.get('projects', []), 1):
            x = Row(p)
            x['j'] = j
            x['first'] = 1 if pn[j - 1] and match(pn, pn[j - 1]) == j else 0
            self.proj.append(x)
        self.proj_names = pn
        self.n_proj = sum(p['first'] for p in self.proj)

    def proj_index(self, v):
        t = sx(v)
        if t == '':
            return 0
        k = match(self.proj_names, t)
        if k:
            return k
        found = 0
        for j, n in enumerate(self.proj_names, 1):
            if n and n.lower() in t.lower():
                found = j
        return found

    # ------------------------------------------------------------------ 往来单位
    def _parties(self):
        rows = self.d.get('parties', [])
        self.wl = []
        names = [sx(p.get('name')) for p in rows]
        self.wl_names = names
        lk = 0
        for i, p in enumerate(rows, 1):
            n = names[i - 1]
            x = Row(p)
            x['i'] = i
            x['type_i'] = code_of(p.get('type'), PARTY_TYPES)
            x['first'] = 1 if n and match(names, n) == i else 0
            x['h0'] = (N(p.get('o_ar')) + N(p.get('o_pre')) - N(p.get('o_ap')) - N(p.get('o_dep'))) if x['first'] else 0
            lk += x['first']
            x['lk'] = lk
            self.wl.append(x)
        self.n_wl = lk

    def party_index(self, v):
        return match(self.wl_names, sx(v))

    def ptype(self, i):
        return self.wl[i - 1]['type_i'] if i else 0

    def _qc(self):
        self.qc = []
        for p in self.d.get('qc', []):
            x = Row(p)
            x['item_i'] = code_of(p.get('item'), QC_ITEMS)
            x['party_i'] = self.party_index(p.get('party'))
            a = p.get('amt')
            x['ok'] = 1 if (x['item_i'] > 0 and isnum(a) and N(a) != 0 and (sx(p.get('party')) == '' or x['party_i'] > 0)) else 0
            x['amt_u'] = xr(a) if x['ok'] else 0
            x['o'] = x['amt_u'] if x['item_i'] == 1 else (-x['amt_u'] if x['item_i'] == 2 else 0)
            x['l'] = x['amt_u'] if x['item_i'] == 3 else 0
            self.qc.append(x)
        for p in self.wl:
            p['o0'] = sum(q['o'] for q in self.qc if q['ok'] and q['party_i'] == p['i']) if p['first'] else 0
            p['l0'] = sum(q['l'] for q in self.qc if q['ok'] and q['party_i'] == p['i']) if p['first'] else 0
        self.o_u0 = xr(sum(q['o'] for q in self.qc if q['ok'] and q['party_i'] == 0))
        self.l_u0 = xr(sum(q['l'] for q in self.qc if q['ok'] and q['party_i'] == 0))

    # ------------------------------------------------------------------ 投资登记
    def _investors(self):
        rows = self.d.get('investors', [])
        names = [sx(p.get('name')) for p in rows]
        self.inv_names = names
        self.inv = []
        lk = 0
        for j, p in enumerate(rows, 1):
            x = Row(p)
            x['j'] = j
            x['first'] = 1 if names[j - 1] and match(names, names[j - 1]) == j else 0
            lk += x['first']
            x['lk'] = lk
            self.inv.append(x)
        self.n_inv = lk

    def inv_index(self, v):
        return match(self.inv_names, sx(v))

    def _assets(self):
        rows = self.d.get('assets', [])
        keys = [('#' + sx(a.get('no'))) if sx(a.get('no')) else '' for a in rows]
        self.gd_keys = keys
        self.gd = []
        lk = 0
        for i, a in enumerate(rows, 1):
            x = Row(a)
            x['i'] = i
            key = keys[i - 1]
            x['key'] = key
            x['first'] = 1 if key and match(keys, key) == i else 0
            du = a.get('date')
            x['date_u'] = du if isdate(du) else 0
            dd = a.get('ddate')
            x['dd_u'] = dd if isdate(dd) else 0
            src = a.get('src') if a.get('src') is not None else ('' if not key else ('购置' if x['date_u'] and x['date_u'] >= self.open else '期初'))
            x['src_v'] = src
            x['src_i'] = code_of(src, GD_SRC)
            rate_v = a.get('rate') if a.get('rate') is not None else ('' if not key else self.dep_r)
            months_v = a.get('months') if a.get('months') is not None else ('' if not key else self.dep_m)
            x['rate_v'], x['months_v'] = rate_v, months_v
            rr = pct(rate_v, self.dep_r)
            L_ = int(months_v) if isnum(months_v) and months_v >= 1 else self.dep_m
            x['L'] = L_
            s_i = x['src_i']
            date_ok = (x['date_u'] != 0 and x['date_u'] >= self.open) if s_i == 2 else (x['date_u'] == 0 or x['date_u'] <= self.open)
            months_ok = sx(months_v) == '' or (isnum(months_v) and months_v >= 1)
            ok = (x['first'] == 1 and isnum(a.get('cost')) and N(a.get('cost')) > 0 and s_i > 0 and
                  (sx(a.get('date')) == '' or x['date_u'] != 0) and (sx(a.get('ddate')) == '' or x['dd_u'] != 0) and date_ok and
                  (x['dd_u'] == 0 or x['dd_u'] >= max(self.open, x['date_u'] or self.open)) and 0 <= rr < 1 and months_ok)
            x['ok'] = 1 if ok else 0
            x['cost_u'] = xr(a['cost']) if ok else 0
            x['base'] = xr(x['cost_u'] * (1 - rr)) if ok else 0
            x['D'] = xr(x['base'] / L_) if ok else 0
            x['s0'] = 0 if not ok else (mi(x['date_u']) + 1 if s_i == 2 else self.open_mi)
            if a.get('pre') is not None:
                pre_v = a['pre']
            elif not key or s_i == 2 or not ok:
                pre_v = ''
            elif x['date_u']:
                pre_v = min(x['base'], xr(x['D'] * max(0, self.open_mi - (mi(x['date_u']) + 1))))
            else:
                pre_v = 0
            x['pre_v'] = pre_v
            x['pu'] = 0 if (not ok or s_i == 2) else min(x['base'], max(0, N(pre_v)))
            if ok and x['D'] > 0:
                q = round((x['base'] - x['pu']) / x['D'], 6)
                x['R'] = max(0, int(-(-q // 1)) if q != int(q) else int(q))
            else:
                x['R'] = 0
            x['last'] = x['s0'] + x['R'] - 1
            x['adj'] = xr(x['base'] - x['pu'] - x['D'] * x['R'])
            x['dm'] = mi(x['dd_u']) if x['dd_u'] else 999999
            x['rd'] = x['date_u'] if s_i == 2 else 0
            x['accd'] = xr(x['pu'] + cum_after(x['dm'], x)) if (ok and x['dd_u']) else 0
            x['gain'] = xr(N(a.get('dval')) - (x['cost_u'] - x['accd'])) if (ok and x['dd_u']) else 0
            x['cnew'] = x['cost_u'] if (ok and s_i == 2) else 0
            x['due0'] = N(a.get('owe0')) if (ok and s_i != 2) else 0
            lk += x['first']
            x['lk'] = lk
            self.gd.append(x)

    def asset_index(self, v):
        t = sx(v)
        return match(self.gd_keys, '#' + t) if t else 0

    def _investments(self):
        self.tz = []
        for p in self.d.get('investments', []):
            x = Row(p)
            x['inv_i'] = self.inv_index(p.get('inv'))
            x['way_i'] = code_of(p.get('way'), INV_WAYS)
            du = p.get('date')
            x['date_u'] = du if isdate(du) else 0
            to = sx(p.get('to'))
            x['gd_i'] = (match(self.gd_keys, '#' + to) if to else 0) if x['way_i'] == 2 else 0
            pa, do = p.get('paid'), p.get('doc')
            ok = (x['inv_i'] > 0 and (sx(pa) == '' or isnum(pa)) and (sx(do) == '' or isnum(do)) and (N(pa) != 0 or N(do) != 0) and
                  (sx(du) == '' or (x['date_u'] and x['date_u'] <= self.open)) and (sx(p.get('way')) == '' or x['way_i'] > 0) and
                  (x['way_i'] != 2 or x['gd_i'] > 0))
            x['ok'] = 1 if ok else 0
            x['paid_u'] = N(pa) if ok else 0
            x['doc_u'] = N(do) if ok else 0
            self.tz.append(x)

    # ------------------------------------------------------------------ 资金台帐
    def _cash(self):
        self.zj = []
        accn = [sx(a.get('name')) for a in self.acc]
        for i, p in enumerate(self.d.get('cash', []), 1):
            x = Row(p)
            x['i'] = i
            du = p.get('date')
            x['date_u'] = du if isdate(du) else 0
            x['ym'] = ymv(du) if x['date_u'] else 0
            a = sx(p.get('acct'))
            x['acct_i'] = (1 if accn and accn[0] else 0) if a == '' else match(accn, a)
            x['party_i'] = self.party_index(p.get('party'))
            x['inv_i'] = self.inv_index(p.get('party'))
            x['ptype'] = self.ptype(x['party_i'])
            pe = sx(p.get('peer'))
            pi = match(accn, pe) if pe else 0
            x['peer_i'] = 0 if pi == x['acct_i'] else pi
            x['asset_i'] = self.asset_index(p.get('asset'))
            x['proj_i'] = self.proj_index(p.get('proj'))
            w = sx(p.get('way'))
            x['way_i'] = 0 if w == '' else (1 if w == '现金' else 2)
            inc, out = p.get('inc'), p.get('out')
            # the default 收支类别
            if p.get('cat') is not None:
                cat = p.get('cat')
            elif pe:
                cat = self.first_cat(CT['内部转账'])
            elif sx(p.get('asset')):
                cat = self.first_cat(CT['购置资产'])
            elif x['party_i'] > 0:
                if x['ptype'] == PT['供应商']:
                    cat = self.first_cat(CT['付供应商款'])
                elif x['ptype'] == PT['客户']:
                    cat = self.first_cat(CT['收客户款']) if N(inc) > 0 else (self.first_cat(CT['退客户款']) if N(out) > 0 else '')
                else:
                    cat = ''
            elif x['inv_i'] > 0:
                cat = self.first_cat(CT['股东投入']) if N(inc) > 0 else (self.first_cat(CT['股东取款']) if N(out) > 0 else '')
            else:
                cat = ''
            x['cat_v'] = cat
            x['cat_i'] = match(self.cat_names, sx(cat))
            c = self.cat[x['cat_i'] - 1] if x['cat_i'] else None
            x['ct'] = c['type_i'] if c else 0
            x['pli'] = c['item_i'] if c else 0
            x['dbk'] = c['db_i'] if c else 0
            numok = lambda v: sx(v) == '' or isnum(v)
            ok = (x['date_u'] and x['date_u'] >= self.open and x['acct_i'] > 0 and numok(inc) and numok(out) and
                  (N(inc) != 0 or N(out) != 0) and (N(inc) == 0 or N(out) == 0))
            x['ok'] = 1 if ok else 0
            net = xr(N(inc) - N(out)) if ok else 0
            x['net'] = net
            ct = x['ct']
            if not ok:
                cls = 0
            elif ct == 0 or (pe and ct != CT['内部转账']):
                cls = PEND
            else:
                need = {1: x['party_i'], 3: x['party_i'], 5: x['party_i'], 8: x['asset_i'], 9: x['inv_i'], 10: x['inv_i'],
                        11: x['party_i'], 12: x['party_i'], 13: x['party_i'], 14: x['peer_i']}
                cls = ct if (ct not in need or need[ct] > 0) else PEND
            x['cls'] = cls
            x['peer_t'] = x['peer_i'] if cls == 14 else 0
            x['pid'] = x['party_i'] if cls in (1, 3, 5, 11, 12, 13) else 0
            x['hf'] = -net if cls in (1, 3, 5) else 0
            x['of'] = -net if cls == 13 else 0
            x['lf'] = net if cls in (11, 12) else 0
            x['cap'] = net if cls in (9, 10) else 0
            x['af'] = -net if cls == 8 else 0
            x['rev'] = net if cls == 2 else 0
            x['revg'] = max(0, net) if cls == 2 else 0
            x['refd'] = max(0, -net) if cls == 2 else 0
            x['buy'] = -net if cls == 6 else 0
            x['plv'] = -net if cls in (4, 7) else 0
            if cls in (4, 6, 7, 8, 13):
                x['cmp'] = -net if x['dbk'] in (1, 2, 3) else (net if x['dbk'] == 4 else 0)
            else:
                x['cmp'] = 0
            x['pend'] = net if cls == PEND else 0
            x['crc'] = net if cls in (1, 2, 3) else 0
            x['sts'] = 1 if cls in (1, 2, 3) else (2 if cls in (5, 6) else 0)
            x['skey'] = ser(x['date_u']) * SKM + OFF_CASH + i if (x['sts'] > 0 and x['party_i'] > 0) else 0
            self.zj.append(x)
        # running balance (sheet order)
        for x in self.zj:
            if not x['ok']:
                x['bal'] = ''
                continue
            a = x['acct_i']
            v = self.acc[a - 1]['open_u']
            for y in self.zj[:x['i']]:
                if y['acct_i'] == a:
                    v += y['net']
                if y['peer_t'] == a:
                    v -= y['net']
            x['bal'] = xr(v)

    # ------------------------------------------------------------------ 销售登记 / 进货登记
    def _trade(self):
        for key, who, out in (('sales', 'cus', 'xs'), ('purchases', 'sup', 'jh')):
            rows = []
            for i, p in enumerate(self.d.get(key, []), 1):
                x = Row(p)
                x['i'] = i
                du = p.get('date')
                x['date_u'] = du if isdate(du) else 0
                x['pi'] = self.party_index(p.get(who))
                a = p.get('amt')
                ok = x['date_u'] and x['date_u'] >= self.open and x['pi'] > 0 and isnum(a) and N(a) != 0
                x['ok'] = 1 if ok else 0
                x['amt_u'] = xr(a) if ok else 0
                x['pos'] = max(0, x['amt_u'])
                x['neg'] = max(0, -x['amt_u'])
                x['key'] = ser(x['date_u']) * 10000 + i if ok else 0
                x['ym'] = ymv(x['date_u']) if ok else 0
                x['skey'] = ser(x['date_u']) * SKM + i if ok else 0
                if key == 'sales':
                    pr = p.get('proj')
                    if pr is None:
                        pr = sx(self.wl[x['pi'] - 1].get('proj')) if x['pi'] else ''
                    x['proj_v'] = pr
                    x['proj_i'] = self.proj_index(pr)
                    x['pname'] = self.proj_names[x['proj_i'] - 1] if x['proj_i'] else ''
                rows.append(x)
            for x in rows:
                x['ear'] = sum(y['pos'] for y in rows if y['pi'] == x['pi'] and y['key'] < x['key']) if x['pos'] > 0 else 0
            setattr(self, out, rows)

    def _party_balances(self):
        t = self.asof
        for p in self.wl:
            i = p['i']
            f = p['first']
            p['spos'] = sum(x['pos'] for x in self.xs if x['pi'] == i and x['date_u'] and x['date_u'] <= t) if f else 0
            p['ppos'] = sum(x['pos'] for x in self.jh if x['pi'] == i and x['date_u'] and x['date_u'] <= t) if f else 0
            if not p['name']:
                p['h'] = p['o'] = p['ln'] = ''
            p['h'] = self.h_at(i, t)
            p['o'] = self.o_at(i, t)
            p['ln'] = self.l_at(i, t)
            p['spool'] = xr(p['spos'] - p['h'])
            p['ppool'] = xr(p['ppos'] + p['h'])
            p['act'] = 1 if f and (p['h0'] != 0 or p['o0'] != 0 or p['l0'] != 0 or any(x['pi'] == i and x['ok'] for x in self.xs)
                                    or any(x['pi'] == i and x['ok'] for x in self.jh)
                                    or any(x['party_i'] == i and x['ok'] for x in self.zj)) else 0

    def h_at(self, i, t, lo=None):
        p = self.wl[i - 1]
        v = p['h0'] + sum(x['amt_u'] for x in self.xs if x['pi'] == i and x['date_u'] and x['date_u'] <= t)
        v -= sum(x['amt_u'] for x in self.jh if x['pi'] == i and x['date_u'] and x['date_u'] <= t)
        v += sum(x['hf'] for x in self.zj if x['pid'] == i and x['date_u'] and x['date_u'] <= t)
        return xr(v)

    def o_at(self, i, t):
        p = self.wl[i - 1]
        return xr(p['o0'] + sum(x['of'] for x in self.zj if x['pid'] == i and x['date_u'] and x['date_u'] <= t))

    def l_at(self, i, t):
        p = self.wl[i - 1]
        return xr(p['l0'] + sum(x['lf'] for x in self.zj if x['pid'] == i and x['date_u'] and x['date_u'] <= t))

    def _fifo(self):
        for rows, poolk, done, none_, part in ((self.xs, 'spool', '已收清', '未收', '部分已收'), (self.jh, 'ppool', '已付清', '未付', '部分已付')):
            for x in rows:
                if not x['ok'] or x['pos'] == 0 or x['date_u'] > self.asof:
                    x['paid'] = x['left'] = ''
                else:
                    x['paid'] = xr(max(0, min(x['pos'], self.wl[x['pi'] - 1][poolk] - x['ear'])))
                    x['left'] = xr(x['pos'] - x['paid'])
                if not x['ok']:
                    x['state'] = ''
                elif x['amt_u'] < 0:
                    x['state'] = '退货冲减'
                elif x['date_u'] > self.asof:
                    x['state'] = '截止日以后'
                elif x['left'] < 0.005:
                    x['state'] = done
                elif x['paid'] < 0.005:
                    x['state'] = none_
                else:
                    x['state'] = part

    def _party_status(self):
        t = self.asof
        for p in self.wl:
            i = p['i']
            if p['first'] == 0 or p['type_i'] == PT['供应商'] or p['h'] <= 0.005:
                p['old'] = 0
            elif p['spool'] < -0.005:
                p['old'] = self.open
            else:
                c = [x['date_u'] for x in self.xs if x['pi'] == i and isinstance(x['left'], float) and x['left'] > 0.005]
                p['old'] = min(c) if c else 0
            h = p['h']
            if p['first'] == 0:
                st = ''
            elif p['type_i'] == PT['供应商']:
                st = '未付清' if h < -0.005 else ('预付' if h > 0.005 else ('已结清' if p['act'] else ''))
            elif h > 0.005:
                days = (t - p['old']).days if p['old'] else 0
                st = f'要跟进（最早一笔 {days} 天）' if (p['old'] and days > self.follow) else '未收清'
            elif h < -0.005:
                st = '预收订金'
            else:
                st = '已结清' if p['act'] else ''
            p['status'] = st

    # ------------------------------------------------------------------ 固定资产（付款、到截止日）
    def _asset_cash(self):
        t = self.asof
        tt = dep_t(t)
        for a in self.gd:
            if not a['ok']:
                for k in ('md', 'acc', 'nbv', 'paid', 'owe', 'state'):
                    a[k] = ''
                continue
            later = a['src_i'] == 2 and a['date_u'] > t
            gone = a['dd_u'] and a['dd_u'] <= t
            a['md'] = a['D'] if a['R'] > 0 else 0
            a['acc'] = 0 if later else (a['accd'] if gone else xr(a['pu'] + cum_after(tt, a)))
            a['nbv'] = 0 if (later or gone) else xr(a['cost_u'] - a['acc'])
            a['paid'] = xr(sum(x['af'] for x in self.zj if x['asset_i'] == a['i'] and x['date_u'] and x['date_u'] <= t))
            a['owe'] = xr(a['due0'] + (a['cost_u'] if a['src_i'] == 2 and a['date_u'] <= t else 0) -
                          (N(a.get('dval')) if gone else 0) - a['paid'])
            if later:
                a['state'] = '截止日以后买的'
            elif gone:
                a['state'] = '已处置'
            elif a['R'] == 0 or tt >= a['last']:
                a['state'] = '已提足'
            elif tt < a['s0']:
                a['state'] = '还没开始提'
            else:
                a['state'] = '在用'
            a['t'] = tt

    def _investor_sums(self):
        t = self.asof
        ws = sum(N(p.get('w')) for p in self.inv if p['first'] and isnum(p.get('w')))
        for p in self.inv:
            j = p['j']
            if not p['first']:
                for k in ('doc', 'paid', 'zin', 'zout', 'cap', 'ratio'):
                    p[k] = ''
                continue
            p['doc'] = xr(sum(x['doc_u'] for x in self.tz if x['inv_i'] == j and x['ok']))
            p['paid'] = xr(sum(x['paid_u'] for x in self.tz if x['inv_i'] == j and x['ok']))
            p['zin'] = xr(sum(x['cap'] for x in self.zj if x['inv_i'] == j and x['cls'] == 9 and x['date_u'] and x['date_u'] <= t))
            p['zout'] = xr(-sum(x['cap'] for x in self.zj if x['inv_i'] == j and x['cls'] == 10 and x['date_u'] and x['date_u'] <= t))
            p['cap'] = xr(p['paid'] + p['zin'] - p['zout'])
            p['ratio'] = (N(p['w']) / ws) if (isnum(p.get('w')) and ws > 0) else ''

    # ------------------------------------------------------------------ 月末库存
    def _stock(self):
        self.kc = []
        seen = []
        for p in self.d.get('stock', []):
            x = Row(p)
            m = month_in(p.get('month'))
            x['m_u'] = m if (m not in (None, 0)) else ''
            x['ym'] = ymv(m) if x['m_u'] else 0
            seen.append(x['ym'])
            first = seen.count(x['ym']) == 1
            ok = x['ym'] > 0 and x['ym'] >= self.open_ym and isnum(p.get('amt')) and first
            x['ok'] = 1 if ok else 0
            x['key'] = x['ym'] if ok else 0
            self.kc.append(x)
        for x in self.kc:
            if not x['ok']:
                x['prev'] = 0
                x['buy'] = x['cost'] = ''
                continue
            before = [y['key'] for y in self.kc if y['key'] and y['key'] < x['ym']]
            if before:
                k = max(before)
                x['prev'] = sum(N(y.get('amt')) for y in self.kc if y['key'] == k)
            else:
                x['prev'] = self.stock0
            x['buy'] = xr(sum(z['buy'] for z in self.zj if z['ym'] == x['ym']) + sum(z['amt_u'] for z in self.jh if z['ym'] == x['ym']))
            x['cost'] = xr(x['prev'] + x['buy'] - N(x.get('amt')))

    def stock_at(self, t):
        """库存 at day t: the last count of a month ≤ t's month (else 开账时的库存)"""
        ks = [x['key'] for x in self.kc if x['key'] and x['key'] <= ymv(t)]
        if not ks:
            return self.stock0
        k = max(ks)
        return sum(N(x.get('amt')) for x in self.kc if x['key'] == k)

    # ------------------------------------------------------------------ 基础资料的自动格
    def _helpers(self):
        for a in self.acc:
            t = self.asof
            j = a['j']
            if not sx(a.get('name')):
                a['bal'] = ''
                continue
            v = N(a.get('open')) + sum(x['net'] for x in self.zj if x['acct_i'] == j and x['date_u'] and x['date_u'] <= t)
            v -= sum(x['net'] for x in self.zj if x['peer_t'] == j and x['date_u'] and x['date_u'] <= t)
            a['bal'] = xr(v)
        dates = [x['date_u'] for x in self.zj + self.xs + self.jh if x['ok']]
        self.last_date = max(dates) if dates else 0
        self.last_ym = ymv(self.last_date) if self.last_date else self.open_ym
        acc_cash = sum(a['open_u'] for a in self.acc if a['type_i'] not in (2, 3))
        acc_pa = sum(a['open_u'] for a in self.acc if a['type_i'] in (2, 3) and a['open_u'] > 0)
        acc_pl = -sum(a['open_u'] for a in self.acc if a['type_i'] in (2, 3) and a['open_u'] < 0)
        h0 = [p['h0'] for p in self.wl]
        o0 = [p['o0'] for p in self.wl]
        l0 = [p['l0'] for p in self.wl]
        fa = sum(a['cost_u'] - a['pu'] for a in self.gd if a['src_i'] != 2)
        due0 = [a['due0'] for a in self.gd]
        self.open_assets = xr(acc_cash + acc_pa + sum(v for v in h0 if v > 0) + sum(v for v in o0 if v > 0) - sum(v for v in l0 if v < 0)
                              + max(0, self.o_u0) + max(0, -self.l_u0) + fa - sum(v for v in due0 if v < 0) + self.stock0)
        self.open_liab = xr(acc_pl - sum(v for v in h0 if v < 0) - sum(v for v in o0 if v < 0) + sum(v for v in l0 if v > 0)
                            + max(0, -self.o_u0) + max(0, self.l_u0) + sum(v for v in due0 if v > 0))
        self.open_cap = xr(sum(x['paid_u'] for x in self.tz if x['ok']))
        self.plug = xr(self.open_assets - self.open_liab - self.open_cap)
