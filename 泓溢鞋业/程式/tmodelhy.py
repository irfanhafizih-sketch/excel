"""Independent Python model of the 泓溢鞋业 books (for testhy.py): computes from the test data what every automatic column of the
entry book and every number of the report book should be, from the bookkeeping rules (not from the formulas).
Entry half: class Book (rows, defaults, validity, voucher lines). Report half: tviewhy.View (one 首页 selection)."""
import datetime as dt
from decimal import Decimal, ROUND_HALF_UP
from layouthy import *
from presetshy import ACCOUNTS, SUBJECTS, CATEGORIES, SYS, SYS_USE

EPOCH = dt.date(1899, 12, 30)


def serial(d):
    if d is None or d == '':
        return 0
    if isinstance(d, dt.datetime):
        d = d.date()
    if isinstance(d, dt.date):
        return (d - EPOCH).days
    return int(d)


def date_of(n):
    return EPOCH + dt.timedelta(days=int(n))


def xr(x, n=2):
    """ROUND like Excel / LibreOffice (half away from zero on the 15-significant-digit value)"""
    if x is None:
        return 0.0
    d = Decimal(f'{float(x):.15g}')
    q = Decimal(1).scaleb(-n)
    return float(d.quantize(q, rounding=ROUND_HALF_UP))


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return float(v) if isnum(v) else 0.0


def tr(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def notnum(v):
    return tr(v) != '' and not isnum(v) and not isinstance(v, (dt.date,))


def key(v):
    t = tr(v)
    if isinstance(v, (dt.date,)):
        t = str(serial(v))
    return '' if t == '' else '#' + t.replace(' ', '').replace('　', '')


def ym_of(n):
    d = date_of(n)
    return d.year * 100 + d.month


def eom(y, m):
    """serial of the last day of month m of year y (m may run past 12)"""
    y2, m2 = y + (m // 12 if m > 0 else -((-m) // 12 + 1)), 0
    y2 = y + (m - 1) // 12
    m2 = (m - 1) % 12 + 1
    if m2 == 12:
        return serial(dt.date(y2 + 1, 1, 1)) - 1
    return serial(dt.date(y2, m2 + 1, 1)) - 1


def DATE(y, m, d):
    """Excel DATE with month/day overflow"""
    y2 = y + (m - 1) // 12
    m2 = (m - 1) % 12 + 1
    return serial(dt.date(y2, m2, 1)) + d - 1


def month_in(v):
    """所属月份 / 月份 → first day of that month (serial); '' when blank, 0 when not readable"""
    if tr(v) == '':
        return ''
    if isinstance(v, dt.date):
        return serial(dt.date(v.year, v.month, 1))
    if isnum(v):
        if 190001 <= v <= 299912:
            return DATE(int(v // 100), int(v % 100), 1)
        if v > 20000:
            d = date_of(v)
            return serial(dt.date(d.year, d.month, 1))
        return 0
    s = tr(v).replace('年', '-').replace('月', '').replace('/', '-').replace('.', '-')
    parts = s.split('-')
    try:
        y, m = int(parts[0]), int(parts[1])
        return serial(dt.date(y, m, 1))
    except (ValueError, IndexError):
        return 0


def batch_code(v):
    t = tr(v).replace('年', '-').replace('月', '').replace('/', '-').replace('半', '')
    if t == '':
        return 0
    h = 1 if t.endswith('上') else (2 if t.endswith('下') else 0)
    try:
        y = int(t[:4])
    except ValueError:
        y = 0
    try:
        m = int(t[5:len(t) - 1])
    except ValueError:
        m = 0
    if h > 0 and 2000 <= y <= 2100 and 1 <= m <= 12 and t[4:5] == '-':
        return (y * 100 + m) * 10 + h
    return -1


def batch_of_date(n):
    d = date_of(n)
    return (d.year * 100 + d.month) * 10 + (1 if d.day <= 15 else 2)


def batch_text(code):
    if code <= 0:
        return ''
    return f'{code // 1000}-{(code // 10) % 100:02d}' + ('上' if code % 10 == 1 else '下')


def batch_due(code):
    if code <= 0:
        return 0
    y, m = code // 1000, (code // 10) % 100
    return DATE(y, m + 2, 0) if code % 10 == 1 else DATE(y, m + 2, 15)


def batch_from(code):
    if code <= 0:
        return 0
    y, m = code // 1000, (code // 10) % 100
    return DATE(y, m, 1) if code % 10 == 1 else DATE(y, m, 16)


def batch_to(code):
    if code <= 0:
        return 0
    y, m = code // 1000, (code // 10) % 100
    return DATE(y, m, 15) if code % 10 == 1 else DATE(y, m + 1, 0)


def pct(v, default):
    return (v / 100 if v >= 1 else v) if isnum(v) else default


class Row(dict):
    """one entry-book row: typed cells (t) + computed values"""
    def __init__(self, typed, i):
        super().__init__()
        self.t = typed
        self.i = i

    def get_t(self, k):
        return self.t.get(k)


class Book:
    def __init__(self, d):
        self.d = d
        s = d['settings']
        self.S = {k: s.get(k, SET_DEFAULTS.get(k)) for k in SET_KEYS}
        self.open = serial(s['open'])
        self.asof = serial(s.get('asof'))
        self.prefix = tr(self.S['prefix']) or 'HY'
        self.cdays = self.S['cdays'] if isnum(self.S['cdays']) else 85
        self.sdays = self.S['sdays'] if isnum(self.S['sdays']) else 5
        self.vat = pct(self.S['vat'], 0.13)
        self.trate = pct(self.S['trate'], 0.13)
        self.rmode = 0 if tr(self.S['rmode']) == '实收' else 1
        self.basis = max(1, ALLOC_BASIS.index(tr(self.S['basis'])) + 1 if tr(self.S['basis']) in ALLOC_BASIS else 0)
        self.grace = self.S['grace'] if isnum(self.S['grace']) else 15
        self.open_ym = ym_of(self.open)
        self._subjects()
        self._categories()
        self.rebate_subj = self.sys['reb_nx'] if tr(self.S['rto']) == '营业外收入' else self.sys['reb_oi']
        self._rates()
        self._accounts()
        self._parties()
        self.default_cus = (self.party_idx(self.S['cus']) if tr(self.S['cus']) else
                            next((p.i for p in self.parties if p['kind_i'] == PK['客户']), 0))
        self._employees()
        self._ck()
        self._kk()
        self._ck_xinv()
        self._fj()
        self._dd()
        self._ck_adv()
        self._gz()
        self._zj()
        self._fp()
        self._zj_alloc()
        self._sg()
        self._qc()
        self._last()

    # ------------------------------------------------------------------ 基础资料
    def _subjects(self):
        rows = [dict(code=c, gl=g, det=dt_, item=it, frt=fr, key=k, aux=a) for c, g, dt_, it, fr, _n, k, a in SUBJECTS]
        rows += [dict(code=x['code'], gl=x['gl'], det=x.get('det'), item=x.get('item'), frt=x.get('frt'), key=None, aux=2)
                 for x in self.d.get('subjects_extra', [])]
        self.km = []
        seen = {}
        for i, x in enumerate(rows, 1):
            gl, det = tr(x['gl']), tr(x['det'])
            full = '' if gl == '' else (gl if det == '' else gl + '—' + det)
            item = tr(x['item'])
            item_i = ITEM_I.get(item, 0)
            cls = ITEMS[item_i - 1][1] if item_i else 0
            use = (SYS_USE.get(x['key'], USE_NORMAL) if x['key'] else USE_NORMAL) if gl else -1
            code = tr(x['code'])
            try:
                glc = int(code[:4])
            except ValueError:
                glc = 0
            first = 1 if full and full not in seen else 0
            seen.setdefault(full, i)
            ok = 1 if glc >= 1000 and len(code) >= 4 and gl and (item_i > 0 or use == USE_TR) and first else 0
            self.km.append(dict(i=i, code=code, gl=gl, det=det, full=full, item=item, item_i=item_i, cls=cls, use=use, glc=glc,
                                ok=ok, fr=1 if ok and tr(x['frt']) == '是' else 0, key=x['key'], aux=x['aux'],
                                dirn=ITEMS[item_i - 1][2] if item_i else ''))
        self.km_by_full = {}
        for x in self.km:
            if x['full']:
                self.km_by_full.setdefault(x['full'], x['i'])
        self.sys = {x['key']: x['i'] for x in self.km if x['key']}
        assert self.sys == SYS

    def subj(self, i):
        return self.km[i - 1] if i > 0 else None

    def subj_idx(self, name):
        return self.km_by_full.get(tr(name), 0) if tr(name) else 0

    def _categories(self):
        rows = [dict(name=n, type=t, subj=s) for n, t, s, _ in CATEGORIES] + [dict(c) for c in self.d.get('cats_extra', [])]
        self.cat = []
        self.cat_by_name = {}
        for i, c in enumerate(rows, 1):
            name = tr(c['name'])
            ti = CAT_TYPES.index(tr(c['type'])) + 1 if tr(c['type']) in CAT_TYPES else 0
            s = self.subj_idx(c.get('subj'))
            self.cat.append(dict(i=i, name=name, type_i=ti, s=s))
            if name:
                self.cat_by_name.setdefault(name, i)
        self.cat_first = {}
        for c in self.cat:
            if c['type_i'] and c['type_i'] not in self.cat_first:
                self.cat_first[c['type_i']] = c['name']

    def cat_idx(self, name):
        return self.cat_by_name.get(tr(name), 0) if tr(name) else 0

    def _rates(self):
        oy, om = date_of(self.open).year, date_of(self.open).month
        self.hl = []
        typed = self.d.get('rates', {})
        prev = 0.0
        months = []
        for k in range(N_HL):
            y, m = oy + (om - 1 + k) // 12, (om - 1 + k) % 12 + 1
            months.append(y * 100 + m)
        for k, ym in enumerate(months):
            rate, e, _n = typed.get(ym, (None, None, None))
            rate_u = rate if isnum(rate) and rate > 0 else prev
            prev = rate_u
            self.hl.append(dict(ym=ym, rate=rate, eom=e, rate_u=rate_u))
        for k, x in enumerate(self.hl):
            if isnum(x['eom']) and x['eom'] > 0:
                x['eom_u'] = x['eom']
            elif k + 1 < len(self.hl) and isnum(self.hl[k + 1]['rate']) and self.hl[k + 1]['rate'] > 0:
                x['eom_u'] = self.hl[k + 1]['rate']
            else:
                x['eom_u'] = x['rate_u']
        self.rate_by_ym = {x['ym']: x['rate_u'] for x in self.hl}
        self.eom_by_ym = {x['ym']: x['eom_u'] for x in self.hl}
        self.open_rate = self.hl[0]['rate_u']

    def mrate(self, ym):
        return self.rate_by_ym.get(ym, 0.0)

    def _accounts(self):
        self.acc = []
        names = {}
        for j in range(1, N_ACC + 1):
            a = self.d['accounts'][j - 1] if j - 1 < len(self.d['accounts']) else {}
            name = tr(a.get('name'))
            cur = tr(a.get('cur'))
            cur_i = 0 if not name else (1 if cur in ('', '人民币') else (2 if cur == '美元' else 0))
            typ = tr(a.get('type'))
            type_i = 0 if not name else (1 if typ == '' else (ACC_TYPES.index(typ) + 1 if typ in ACC_TYPES else 0))
            s = 0 if type_i == 0 else [self.sys['bank'], self.sys['private'], self.sys['cash']][type_i - 1]
            orate = a.get('orate')
            orate_u = 1 if cur_i != 2 else (orate if isnum(orate) and orate > 0 else self.open_rate)
            open_ = N(a.get('open'))
            self.acc.append(dict(j=j, name=name, cur_i=cur_i, type_i=type_i, s=s, open=open_, orate_u=orate_u,
                                 open_c=xr(open_ * orate_u) if name else 0.0))
            if name:
                names.setdefault(name, j)
        self.acc_by_name = names

    def acc_idx(self, name):
        return self.acc_by_name.get(tr(name), 0) if tr(name) else 0

    def _parties(self):
        self.parties = []
        self.party_by_name = {}
        for j, p in enumerate(self.d['parties'], 1):
            r = Row(p, j)
            name = tr(p.get('name'))
            k = tr(p.get('kind'))
            r['name'] = name
            r['kind_i'] = 0 if not name else (PARTY_KINDS.index(k) + 1 if k in PARTY_KINDS else 0)
            r['first'] = 1 if name and name not in self.party_by_name else 0
            if name:
                self.party_by_name.setdefault(name, j)
            r['cat_i'] = self.cat_idx(p.get('cat'))
            orr = p.get('open_rate')
            r['rate_u'] = orr if isnum(orr) and orr > 0 else self.open_rate
            r['open_ar'] = N(p.get('open_ar'))
            r['open_arc'] = xr(r['open_ar'] * r['rate_u']) if name else 0.0
            r['open_ap'] = N(p.get('open_ap'))
            r['open_ni'] = N(p.get('open_ni'))
            r['open_adv'] = N(p.get('open_adv'))
            r['cbm'] = p.get('cbm')
            r['full'] = tr(p.get('full'))
            r['frt'] = tr(p.get('frt'))
            self.parties.append(r)
        self.n_wl = N_WL

    def party_idx(self, name):
        return self.party_by_name.get(tr(name), 0) if tr(name) else 0

    def party(self, j):
        return self.parties[j - 1] if 0 < j <= len(self.parties) else None

    def pkind(self, j):
        p = self.party(j)
        return p['kind_i'] if p else 0

    def is_sup(self, j):
        k = self.pkind(j)
        return k > 0 and k != PK['客户']

    def _employees(self):
        self.yg = []
        self.emp_by_name = {}
        for j, e in enumerate(self.d.get('employees', []), 1):
            name = tr(e.get('name'))
            self.yg.append(dict(i=j, name=name, pos=tr(e.get('pos')), base=e.get('base'), leave=serial(e.get('leave'))))
            if name:
                self.emp_by_name.setdefault(name, j)

    # ------------------------------------------------------------------ 出口明细
    def _ck(self):
        rows = []
        prev = None
        for i, t in enumerate(self.d['ck'], 1):
            r = Row(t, i)
            g = t.get
            B = tr(g('dno'))
            pv = prev if prev is not None else {}
            r['e_dno'] = B if B else (pv.get('e_dno', '') if prev else '')
            r['dline'] = 1 if B and (prev is None or B != pv.get('e_dno', '')) else 0
            did = 0 if r['e_dno'] == '' else (i if r['dline'] else pv.get('did', 0))
            r['did'] = did
            dl = r['dline'] == 1
            if did == 0:
                r['e_load'] = 0
            elif dl:
                r['e_load'] = serial(g('load')) if isinstance(g('load'), dt.date) else (int(g('load')) if isnum(g('load')) else 0)
            else:
                r['e_load'] = pv['e_load']
            r['yy'] = date_of(r['e_load']).year if dl and r['e_load'] > 0 else 0
            r['has'] = (isnum(g('qty')) or isnum(g('aqty')) or isnum(g('price')) or isnum(g('bprice')) or tr(g('ord')) != ''
                        or tr(g('item')) != '' or tr(g('prod')) != '')

            def dflt(k, val):
                v = t[k] if k in t else val
                if isinstance(v, dt.date):
                    v = serial(v)
                r[k] = v
                return v
            first = prev is None
            hide = did == 0 or (not dl and not r['has'])
            H = prev['h'] if prev is not None else {}
            r['h'] = {}
            # 出口合同签订日期, 出口合同号
            cd0 = r['e_load'] - self.cdays if r['e_load'] > 0 else ''
            dflt('cdate', '' if hide else (cd0 if (dl or first) else H['cdate']))
            n_decl = sum(1 for x in rows if x['dline'] == 1 and x['yy'] == r['yy']) + (1 if dl else 0)
            cno0 = (self.prefix + f'{date_of(r["e_load"]).year % 100:02d}' + f'{n_decl:02d}') if r['e_load'] > 0 else ''
            dflt('cno', '' if hide else (cno0 if (dl or first) else H['cno']))
            # 供应商 (typed on the first line of a supplier, carried down)
            dflt('sup', '' if (hide or dl or first) else H['sup'])
            r['gs'] = 0 if hide else (1 if (first or dl or tr(r['sup']) != tr(H['sup'])) else 0)
            sd0 = r['cdate'] + self.sdays if isnum(r['cdate']) else ''
            dflt('sdate', '' if hide else (sd0 if (r['gs'] == 1 or first) else H['sdate']))
            r['sdate_u'] = int(r['sdate']) if isnum(r['sdate']) else 0
            su = r['sdate_u']
            if su > 0:
                sy, sm = date_of(su).year, date_of(su).month
                lo, hi = DATE(sy, sm, 1), DATE(sy, sm + 1, 1)
                k_grp = sum(1 for x in rows + [r] if x['gs'] == 1 and lo <= x['sdate_u'] < hi)
            else:
                k_grp = 0
            sno0 = (self.prefix + f'{date_of(su).year % 100:02d}{date_of(su).month:02d}{k_grp:02d}') if su > 0 else ''
            dflt('sno', '' if hide else (sno0 if (r['gs'] == 1 or first) else H['sno']))
            r['cg'] = 0 if hide else (1 if (first or r['gs'] == 1 or tr(r['sno']) != tr(H['sno'])) else 0)
            r['gn'] = 0 if did == 0 else (1 if (dl or first) else prev['gn'] + r['cg'])
            r['gid'] = 0 if did == 0 else did * 100 + r['gn']
            r['skey1'] = key(r['sno']) if r['cg'] == 1 else ''
            qty, price = g('qty'), g('price')
            dflt('amt', xr(qty * price) if isnum(qty) and isnum(price) else '')
            cus0 = self.party(self.default_cus)['name'] if self.default_cus > 0 else ''
            dflt('cus', '' if hide else (cus0 if (dl or first) else H['cus']))
            dflt('post', '' if hide else ((r['e_load'] if r['e_load'] > 0 else '') if (dl or first) else H['post']))
            r['post_u'] = int(r['post']) if isnum(r['post']) else 0
            r['ym'] = ym_of(r['post_u']) if r['post_u'] else 0
            r['mrate'] = self.mrate(r['ym']) if r['ym'] else 0.0
            dflt('rate', '' if hide else ((r['mrate'] if r['mrate'] > 0 else '') if (dl or first) else H['rate']))
            r['rate_u'] = r['rate'] if isnum(r['rate']) and r['rate'] > 0 else 0.0
            aq = g('aqty') if isnum(g('aqty')) else N(qty)
            ap = g('aprice') if isnum(g('aprice')) else N(price)
            iq = g('iqty') if isnum(g('iqty')) else aq
            r['aq'], r['ap'], r['iq'] = aq, ap, iq
            if did == 0:
                aamt = ''
            elif isnum(g('aqty')) or isnum(g('aprice')):
                aamt = xr(aq * ap)
            else:
                aamt = r['amt'] if isnum(r['amt']) else ''
            dflt('aamt', aamt)
            dflt('bamt', '' if did == 0 or not isnum(g('bprice')) else xr(iq * g('bprice')))
            r['acny'] = xr(r['aamt'] * r['rate_u']) if did > 0 and isnum(r['aamt']) and r['rate_u'] > 0 else ''
            dflt('trate', '' if hide else self.trate)
            dflt('batch', '' if hide or r['e_load'] == 0 else batch_text(batch_of_date(r['e_load'])))
            for k_ in ('cdate', 'cno', 'sdate', 'sno', 'sup', 'cus', 'post', 'rate'):
                r['h'][k_] = r[k_] if (first or dl or r['has']) else H[k_]
            r['e_box'] = key(g('box')) if dl else ''
            r['dkey1'] = key(r['cno']) if dl else ''
            r['sup_i'] = self.party_idx(r['sup'])
            r['cus_i'] = self.party_idx(r['cus'])
            rows.append(r)
            prev = r
        # declaration validity (first rows)
        first_key = {}
        for r in rows:
            if r['dkey1']:
                first_key.setdefault(r['dkey1'], r.i)
        for r in rows:
            r['dok'] = 1 if (r['dline'] and r['e_load'] > 0 and r['dkey1'] and r['cus_i'] > 0 and r['post_u'] > 0 and r['rate_u'] > 0
                             and first_key[r['dkey1']] == r.i) else 0
            r['dp'] = 1 if r['dok'] and r['post_u'] >= self.open else 0
        self.ck = rows
        self.first_key = first_key
        for r in rows:
            g = r.t.get
            nn = [notnum(g(k)) for k in ('qty', 'price', 'aqty', 'aprice', 'bprice', 'iqty')]
            ok = (r['did'] > 0 and r['has'] and r['sup_i'] > 0 and not any(nn) and (isnum(g('qty')) or isnum(g('aqty')))
                  and batch_code(r['batch']) > 0 and rows[r['did'] - 1]['dok'] == 1)
            r['ok'] = 1 if ok else 0
            r['pst'] = 1 if ok and r['post_u'] >= self.open else 0
            r['aqty_u'] = r['aq'] if ok else 0.0
            r['iqty_u'] = r['iq'] if ok else 0.0
            r['xinv'] = xr((g('iqty') - r['aq']) * g('bprice')) if ok and isnum(g('iqty')) and isnum(g('bprice')) else 0.0
            r['aamt_u'] = N(r['aamt']) if ok else 0.0
            r['bamt_u'] = N(r['bamt']) if ok else 0.0
            r['trate_u'] = pct(r['trate'], 0) if ok and isnum(r['trate']) else 0.0
            r['reb_u'] = xr(r['bamt_u'] / (1 + self.vat) * r['trate_u']) if ok else 0.0
            r['diff'] = 1 if ok and (abs(N(g('qty')) - r['aq']) >= 0.005 or abs(N(g('price')) - r['ap']) >= 0.00005 or
                                     abs(N(r['amt']) - r['aamt_u']) >= 0.005) else 0
            r['bcode'] = batch_code(r['batch']) if ok else 0
            r['bkey'] = 0 if (r['bcode'] == 0 or r['sup_i'] == 0 or r['pst'] == 0) else r['sup_i'] * 10000000 + r['bcode']
            r['due_u'] = batch_due(r['bcode']) if r['bcode'] > 0 else 0
        seen = {}
        for r in rows:
            r['bfirst'] = 1 if r['bkey'] and r['bkey'] not in seen else 0
            if r['bkey']:
                seen.setdefault(r['bkey'], r.i)
        # declaration totals (first rows), 内销合同 groups
        for r in rows:
            i = r.i
            lines = [x for x in rows if x['did'] == i and x['ok'] == 1]
            r['dqty'] = sum(x['aqty_u'] for x in lines) if r['dok'] else 0.0
            r['dusd'] = xr(sum(x['aamt_u'] for x in lines)) if r['dok'] else 0.0
            r['dcost'] = xr(sum(x['bamt_u'] for x in lines)) if r['dok'] else 0.0
            r['dreb'] = xr(sum(x['reb_u'] for x in lines)) if r['dok'] else 0.0
            r['drev'] = xr(r['dusd'] * r['rate_u']) if r['dok'] else 0.0
            r['dw'] = 0.0 if not r['dp'] else [r['dusd'], r['dqty'], 1.0][self.basis - 1]
        for r in rows:
            r['gcost'] = xr(sum(x['bamt_u'] for x in rows if x['gid'] == r['gid'])) if r['cg'] == 1 else 0.0
            r['gnz'] = 1 if r['cg'] == 1 and abs(r['gcost']) >= 0.005 else 0
        for r in rows:
            r['gr'] = sum(1 for x in rows[:r.i] if x['did'] == r['did'] and x['gnz'] == 1) if r['gnz'] else 0
            r['gkey'] = r['did'] * 100 + r['gr'] if r['gnz'] else 0
            r['cgv'] = 1 if r['cg'] == 1 and rows[max(1, r['did']) - 1]['dok'] == 1 else 0
            r['ngrp'] = sum(1 for x in rows if x['did'] == r.i and x['gnz'] == 1) if r['dp'] else 0
        n = 0
        for r in rows:
            if r['cgv']:
                n += 1
            r['gseq'] = n if r['cgv'] else 0
        n = 0
        for r in rows:
            if r['dok']:
                n += 1
            r['dseq'] = n if r['dok'] else 0
        n = 0
        for r in rows:
            if r['bfirst']:
                n += 1
            r['bseq'] = n if r['bfirst'] else 0
        cnt = {}
        for r in rows:
            dp = r['dp'] == 1
            r['v1'] = r['drev'] if dp else 0.0
            r['v2'] = -r['v1']
            r['v3'] = r['dcost'] if dp else 0.0
            r['v4'] = r['dreb'] if dp and self.rmode == 1 else 0.0
            r['v5'] = -r['v4']
            r['v6'] = -r['gcost'] if r['gnz'] and rows[max(1, r['did']) - 1]['dp'] == 1 else 0.0
            r['nl'] = sum(1 for k in ('v1', 'v2', 'v3', 'v4', 'v5') if abs(r[k]) >= 0.005) + r['ngrp'] if dp else 0
            if dp and r['nl'] > 0:
                cnt[r['ym']] = cnt.get(r['ym'], 0) + 1
                r['vn'] = cnt[r['ym']]
            else:
                r['vn'] = 0
            r['vkey'] = r['ym'] * 100000 + 10000 + r['vn'] if r['vn'] else 0
            r['lno'] = r['did'] * 1000 + sum(1 for x in rows[:r.i] if x['did'] == r['did'] and x['ok'] == 1) if r['ok'] else 0
            r['due'] = r['due_u'] if r['ok'] and r['due_u'] else ''
            r['rebate'] = r['reb_u'] if r['ok'] else ''
            r['vno'] = f'转-{r["vn"]:03d}' if r['vn'] else ''
        self.n_ck = cnt

    def contract_of(self, x):
        k = key(x)
        if not k or k not in self.first_key:
            return 0
        i = self.first_key[k]
        return i if self.ck[i - 1]['dok'] == 1 else 0

    def decl(self, did):
        return self.ck[did - 1] if did > 0 else None

    # ------------------------------------------------------------------ 扣款登记
    def _kk(self):
        rows = []
        cnt = {}
        for i, t in enumerate(self.d['kk'], 1):
            r = Row(t, i)
            g = t.get
            r['date_u'] = serial(g('date')) if isinstance(g('date'), dt.date) else 0
            r['ym'] = ym_of(r['date_u']) if r['date_u'] else 0
            ty = tr(g('type'))
            r['type_i'] = KK_TYPES.index(ty) + 1 if ty in KK_TYPES else 0
            r['did'] = self.contract_of(g('cno'))
            did = r['did']
            r['cus'] = g('cus') if 'cus' in t else (self.party(self.decl(did)['cus_i'])['name'] if did > 0 and self.decl(did)['cus_i'] > 0
                                                    else '')
            if 'rate' in t:
                r['rate'] = g('rate')
            else:
                r['rate'] = (self.rate_by_ym[r['ym']] if r['ym'] in self.rate_by_ym else '') if isnum(g('cusd')) and r['date_u'] > 0 else ''
            r['cus_i'] = self.party_idx(r['cus'])
            r['sup_i'] = self.party_idx(g('sup'))
            md = tr(g('mode'))
            r['mode_i'] = (2 if r['type_i'] == KK_XINV else 1) if md == '' else (KK_MODES.index(md) + 1 if md in KK_MODES else 0)
            r['rate_u'] = r['rate'] if isnum(r['rate']) and r['rate'] > 0 else 0.0
            r['cusd_u'] = xr(g('cusd')) if isnum(g('cusd')) else 0.0
            r['scny_u'] = xr(g('scny')) if isnum(g('scny')) else 0.0
            ok = (r['date_u'] >= self.open and r['type_i'] > 0 and (r['cusd_u'] != 0 or r['scny_u'] != 0) and
                  (r['cusd_u'] == 0 or (r['cus_i'] > 0 and r['rate_u'] > 0)) and (r['scny_u'] == 0 or r['sup_i'] > 0) and
                  r['mode_i'] > 0 and (tr(g('cno')) == '' or did > 0) and not notnum(g('cusd')) and not notnum(g('scny')) and
                  not (r['type_i'] == KK_XINV and r['cusd_u'] != 0))
            r['ok'] = 1 if ok else 0
            r['s1'] = self.sys['cusexp'] if r['type_i'] == KK_FEE else self.sys['rev']
            r['s3'] = self.sys['ap'] if r['mode_i'] == 1 else self.sys['supded']
            r['v1'] = xr(r['cusd_u'] * r['rate_u']) if ok else 0.0
            r['v2'] = -r['v1']
            r['v3'] = r['scny_u'] if ok else 0.0
            r['v4'] = -r['v3']
            in_c = did > 0 and any(x['did'] == did and x['sup_i'] == r['sup_i'] and x['pst'] == 1 for x in self.ck)
            r['in_c'] = in_c
            if ok and r['scny_u'] != 0 and r['mode_i'] == 1 and did > 0 and in_c:
                bc = max(x['bcode'] for x in self.ck if x['did'] == did and x['sup_i'] == r['sup_i'] and x['pst'] == 1)
                r['bkey'] = r['sup_i'] * 10000000 + bc
            else:
                r['bkey'] = 0
            # 抵货款 (扣款后开票): the 预计退税 goes down by the deduction × the 退税 ÷ 采购 of this supplier on it (else of the declaration)
            if ok and r['mode_i'] == 1 and did > 0 and r['scny_u'] != 0:
                if in_c:
                    ls = [x for x in self.ck if x['did'] == did and x['sup_i'] == r['sup_i'] and x['pst'] == 1]
                    sb = sum(x['bamt_u'] for x in ls)
                    ratio = sum(x['reb_u'] for x in ls) / sb if sb else 0.0
                else:
                    h = self.decl(did)
                    ratio = h['dreb'] / h['dcost'] if h['dcost'] else 0.0
                r['rr'] = xr(r['scny_u'] * ratio)
            else:
                r['rr'] = 0.0
            r['v5'] = r['rr'] if self.rmode == 1 else 0.0
            r['v6'] = -r['v5']
            if ok:
                cnt[r['ym']] = cnt.get(r['ym'], 0) + 1
                r['vn'] = self.n_ck.get(r['ym'], 0) + cnt[r['ym']]
                r['nl'] = sum(1 for k in ('v1', 'v2', 'v3', 'v4', 'v5', 'v6') if abs(r[k]) >= 0.005)
            else:
                r['vn'] = 0
                r['nl'] = 0
            r['vkey'] = r['ym'] * 100000 + 10000 + r['vn'] if ok else 0
            r['batch'] = batch_text(r['bkey'] % 10000000) if r['bkey'] else ''
            r['vno'] = f'转-{r["vn"]:03d}' if ok else ''
            rows.append(r)
        self.kk = rows
        self.n_kk = cnt

    def _ck_xinv(self):
        """出口明细: 本单这家多开票 and 本单这家已登记多开票 (扣款登记 类型＝多开票差额)"""
        for r in self.ck:
            if r['xinv'] != 0:
                r['xsum'] = xr(sum(x['xinv'] for x in self.ck if x['did'] == r['did'] and x['sup_i'] == r['sup_i']))
                r['xrec'] = xr(sum(k['scny_u'] for k in self.kk if k['did'] == r['did'] and k['sup_i'] == r['sup_i'] and
                                   k['type_i'] == KK_XINV and k['ok'] == 1))
            else:
                r['xsum'] = r['xrec'] = 0.0

    # ------------------------------------------------------------------ 发票登记
    def _fj(self):
        rows = []
        skeys = [x['skey1'] for x in self.ck]
        bkeys = {x['bkey'] for x in self.ck if x['bkey']}
        for i, t in enumerate(self.d['fj'], 1):
            r = Row(t, i)
            g = t.get
            r['date_u'] = serial(g('date')) if isinstance(g('date'), dt.date) else 0
            r['sup_i'] = self.party_idx(g('sup'))
            r['bcode'] = batch_code(g('batch'))
            sk = key(g('sno'))
            if sk == '' or r['bcode'] != 0:
                gb = 0
            elif sk not in skeys:
                gb = -1
            else:
                nm_ = sum(1 for x in self.ck if x['skey1'] == sk and x['sup_i'] == r['sup_i'])
                if nm_ == 0:
                    gb = -2
                elif nm_ > 1:
                    gb = -3
                else:
                    gb = r['sup_i'] * 10000000 + max(x['bcode'] for x in self.ck if x['skey1'] == sk and x['sup_i'] == r['sup_i'])
            r['gb'] = gb
            r['amt_u'] = xr(g('amt')) if isnum(g('amt')) else 0.0
            ok = ((tr(g('date')) == '' or r['date_u'] >= self.open) and r['sup_i'] > 0 and r['amt_u'] != 0 and r['bcode'] >= 0 and
                  not notnum(g('amt')))
            r['ok'] = 1 if ok else 0
            bk = r['sup_i'] * 10000000 + r['bcode']
            if not ok:
                r['bkey'] = 0
            elif r['bcode'] > 0:
                r['bkey'] = bk if bk in bkeys else 0
            else:
                r['bkey'] = gb if gb > 0 else 0
            r['to'] = '' if not ok else (batch_text(r['bkey'] % 10000000) if r['bkey'] > 0 else '按先后冲')
            if not ok:
                r['date_e'] = 0
            elif r['date_u'] > 0:
                r['date_e'] = r['date_u']
            elif r['bkey'] > 0:
                r['date_e'] = batch_to(r['bkey'] % 10000000)
            else:
                r['date_e'] = self.open
            rows.append(r)
        self.fj = rows

    # ------------------------------------------------------------------ 代垫运费
    def _dd(self):
        rows = []
        cnt = {}
        for i, t in enumerate(self.d['dd'], 1):
            r = Row(t, i)
            g = t.get
            r['date_u'] = serial(g('date')) if isinstance(g('date'), dt.date) else 0
            r['ym'] = ym_of(r['date_u']) if r['date_u'] else 0
            r['sup_i'] = self.party_idx(g('sup'))
            r['did'] = self.contract_of(g('cno'))
            p = self.party(r['sup_i'])
            pd_ = (p['cbm'] if p and isnum(p['cbm']) and p['cbm'] != 0 else '') if r['sup_i'] else ''
            r['price'] = g('price') if 'price' in t else pd_
            r['amt'] = g('amt') if 'amt' in t else (xr(g('cbm') * r['price']) if isnum(g('cbm')) and isnum(r['price']) else '')
            r['amt_u'] = xr(r['amt']) if isnum(r['amt']) else 0.0
            ok = (r['date_u'] >= self.open and r['sup_i'] > 0 and r['amt_u'] != 0 and (tr(g('cno')) == '' or r['did'] > 0) and
                  not notnum(g('cbm')))
            r['ok'] = 1 if ok else 0
            did = r['did']
            base3 = sum(x['bamt_u'] for x in self.ck if x['e_load'] == r['date_u'] and x['sup_i'] == r['sup_i'] and x['pst'] == 1)
            if not ok:
                mode = 0
            elif did > 0:
                own = sum(x['bamt_u'] for x in self.ck if x['did'] == did and x['sup_i'] == r['sup_i'] and x['pst'] == 1)
                in_c = any(x['did'] == did and x['sup_i'] == r['sup_i'] and x['pst'] == 1 for x in self.ck)
                mode = 1 if (in_c and own != 0) else (2 if self.decl(did)['dcost'] != 0 else 0)
            else:
                mode = 3 if base3 != 0 else 0
            r['mode'] = mode
            if mode == 1:
                base = sum(x['bamt_u'] for x in self.ck if x['did'] == did and x['sup_i'] == r['sup_i'] and x['pst'] == 1)
            elif mode == 2:
                base = self.decl(did)['dcost']
            elif mode == 3:
                base = base3
            else:
                base = 0.0
            r['base'] = base
            r['rate'] = r['amt_u'] / base if mode and base else 0.0
            r['v1'] = r['amt_u'] if ok else 0.0
            r['v2'] = -r['v1']
            if ok:
                cnt[r['ym']] = cnt.get(r['ym'], 0) + 1
                r['vn'] = self.n_ck.get(r['ym'], 0) + self.n_kk.get(r['ym'], 0) + cnt[r['ym']]
            else:
                r['vn'] = 0
            r['vkey'] = r['ym'] * 100000 + 10000 + r['vn'] if ok else 0
            r['vno'] = f'转-{r["vn"]:03d}' if ok else ''
            rows.append(r)
        self.dd = rows
        self.n_dd = cnt

    def _ck_adv(self):
        for r in self.ck:
            if not r['pst']:
                r['adv'] = 0.0
                continue
            s = 0.0
            for x in self.dd:
                if x['mode'] == 1 and x['did'] == r['did'] and x['sup_i'] == r['sup_i']:
                    s += x['rate']
                elif x['mode'] == 2 and x['did'] == r['did']:
                    s += x['rate']
                elif x['mode'] == 3 and x['date_u'] == r['e_load'] and x['sup_i'] == r['sup_i']:
                    s += x['rate']
            r['adv'] = xr(r['bamt_u'] * s)

    # ------------------------------------------------------------------ 工资表
    def _gz(self):
        rows = []
        for i, t in enumerate(self.d['gz'], 1):
            r = Row(t, i)
            g = t.get
            mi = month_in(g('month'))
            mi = N(mi) if mi != '' else 0
            r['ym'] = ym_of(mi) if mi > 0 else 0
            r['emp_i'] = self.emp_by_name.get(tr(g('name')), 0) if tr(g('name')) else 0
            e = self.yg[r['emp_i'] - 1] if r['emp_i'] else None
            r['base'] = g('base') if 'base' in t else (e['base'] if e and isnum(e['base']) else '')
            if 'gross' in t:
                r['gross'] = g('gross')
            elif not isnum(r['base']):
                r['gross'] = ''
            elif isnum(g('due')) and isnum(g('att')) and g('due') > 0:
                r['gross'] = xr(r['base'] / g('due') * g('att') + N(g('other')))
            else:
                r['gross'] = xr(r['base'] + N(g('other')))
            r['dup'] = 1 if r['ym'] > 0 and r['emp_i'] > 0 and sum(1 for x in rows if x['ym'] == r['ym'] and x['emp_i'] == r['emp_i']) else 0
            ok = (r['ym'] >= self.open_ym and r['emp_i'] > 0 and r['dup'] == 0 and isnum(r['gross']) and
                  not any(notnum(g(k)) for k in ('social', 'iit', 'oded', 'due', 'att', 'other')))
            r['ok'] = 1 if ok else 0
            r['g_u'] = xr(N(r['gross'])) if ok else 0.0
            r['d_u'] = xr(N(g('social')) + N(g('iit')) + N(g('oded'))) if ok else 0.0
            r['n_u'] = xr(r['g_u'] - r['d_u'])
            r['mfirst'] = 1 if ok and not any(x['ok'] and x['ym'] == r['ym'] for x in rows) else 0
            rows.append(r)
        for r in rows:
            if r['mfirst']:
                r['v1'] = xr(sum(x['g_u'] for x in rows if x['ym'] == r['ym'] and x['ok']))
                r['v2'] = -xr(sum(x['n_u'] for x in rows if x['ym'] == r['ym'] and x['ok']))
                r['v3'] = -xr(r['v1'] + r['v2'])
                r['vn'] = self.n_ck.get(r['ym'], 0) + self.n_kk.get(r['ym'], 0) + self.n_dd.get(r['ym'], 0) + 1
            else:
                r['v1'] = r['v2'] = r['v3'] = 0.0
                r['vn'] = 0
            r['vkey'] = r['ym'] * 100000 + 10000 + r['vn'] if r['mfirst'] else 0
            r['net'] = r['n_u'] if r['ok'] else ''
            r['vno'] = f'转-{r["vn"]:03d}' if r['mfirst'] else ''
        self.gz = rows
        self.n_gz = {r['ym']: 1 for r in rows if r['mfirst']}

    # ------------------------------------------------------------------ 资金台帐
    def _zj(self):
        rows = []
        ckbk = {x['bkey'] for x in self.ck if x['bkey']}
        refs = set()
        for i, t in enumerate(self.d['zj'], 1):
            r = Row(t, i)
            g = t.get
            r['date_u'] = serial(g('date')) if isinstance(g('date'), dt.date) else 0
            r['ym'] = ym_of(r['date_u']) if r['date_u'] else 0
            a = tr(g('acct'))
            r['acct_i'] = (1 if self.acc[0]['name'] else 0) if a == '' else self.acc_idx(a)
            ac = self.acc[r['acct_i'] - 1] if r['acct_i'] else None
            r['cur_i'] = ac['cur_i'] if ac else 0
            r['atype'] = ac['type_i'] if ac else 0
            r['s1'] = ac['s'] if ac else 0
            r['party_i'] = self.party_idx(g('party'))
            r['pkind'] = self.pkind(r['party_i'])
            inc, out, fee = N(g('inc')), N(g('out')), N(g('fee'))
            P_ = tr(g('peer'))
            # 收支类别 (light green)
            if 'cat' in t:
                cat = g('cat')
            elif P_:
                cat = self.cat_first.get(CT['内部转账'], '')
            elif r['party_i'] == 0:
                cat = ''
            elif self.party(r['party_i'])['cat_i'] > 0:
                cat = self.cat[self.party(r['party_i'])['cat_i'] - 1]['name']
            else:
                k = max(1, r['pkind'])
                dt_ = [CT['收货款'], CT['收回代垫运费'] if inc > 0 else CT['付货款'], CT['运杂费'], CT['费用'],
                       CT['往来'] if inc > 0 else CT['发工资'], CT['借款'], 0][k - 1]
                cat = '' if dt_ == 0 else self.cat_first.get(max(1, dt_), '')
            r['cat'] = cat
            r['cat_i'] = self.cat_idx(cat)
            c = self.cat[r['cat_i'] - 1] if r['cat_i'] else None
            ct = c['type_i'] if c else 0
            r['ctype'] = ct
            r['csub'] = c['s'] if c else 0
            pi = self.acc_idx(P_) if P_ else 0
            r['peer_i'] = 0 if pi == r['acct_i'] else pi
            r['curb'] = self.acc[r['peer_i'] - 1]['cur_i'] if r['peer_i'] else 0
            r['mrate'] = self.mrate(r['ym']) if r['date_u'] else 0.0
            if 'rate' in t:
                r['rate'] = g('rate')
            else:
                r['rate'] = r['mrate'] if r['cur_i'] == 2 and r['date_u'] > 0 else ''
            r['rate_u'] = 1.0 if r['cur_i'] == 1 else (r['rate'] if isnum(r['rate']) and r['rate'] > 0 else 0.0)
            if r['peer_i'] == 0:
                r['rateb'] = 0.0
            elif r['curb'] == r['cur_i']:
                r['rateb'] = r['rate_u']
            elif r['curb'] == 1:
                r['rateb'] = 1.0
            else:
                r['rateb'] = r['mrate']
            if r['peer_i'] == 0:
                xb = 0.0
            elif isnum(g('xamt')):
                xb = abs(g('xamt'))
            elif r['curb'] == r['cur_i']:
                xb = abs(inc - out)
            else:
                xb = 0.0
            r['xb'] = xb
            r['net'] = xr(inc - out)
            r['gross'] = xr(r['net'] + fee)
            ok = (r['date_u'] >= self.open and r['acct_i'] > 0 and (inc != 0 or out != 0) and not (inc != 0 and out != 0) and
                  not notnum(g('inc')) and not notnum(g('out')) and not notnum(g('fee')) and r['rate_u'] > 0)
            r['ok'] = 1 if ok else 0
            r['did'] = self.contract_of(g('cno'))
            r['dcus'] = self.decl(r['did'])['cus_i'] if r['did'] else 0
            r['load_u'] = serial(g('load')) if isinstance(g('load'), dt.date) else (int(g('load')) if isnum(g('load')) else 0)
            bmv = month_in(g('bm'))
            bmv = N(bmv) if bmv != '' else 0
            # 归属月份 (light green)
            if 'am' in t:
                am = g('am')
                am = serial(am) if isinstance(am, dt.date) else am
            elif not ok or ct not in CT_EXP:
                am = ''
            elif r['did'] > 0:
                pd = date_of(self.decl(r['did'])['post_u'])
                am = serial(dt.date(pd.year, pd.month, 1))
            elif r['load_u'] > 0:
                ld = date_of(r['load_u'])
                am = serial(dt.date(ld.year, ld.month, 1))
            elif bmv > 0:
                am = bmv
            else:
                dd_ = date_of(r['date_u'])
                am = serial(dt.date(dd_.year, dd_.month, 1))
            r['am'] = am
            amu = month_in(am) if tr(am) != '' else ''
            r['am_u'] = 0 if tr(am) == '' else N(amu)
            r['aym'] = ym_of(r['am_u']) if r['am_u'] > 0 else r['ym']
            pk = r['pkind']
            subj_ok = r['csub'] > 0 and self.subj(r['csub'])['use'] == USE_NORMAL
            if not ok:
                kind = 0
            elif ct == CT['内部转账']:
                kind = 1 if (r['peer_i'] > 0 and xb > 0 and fee == 0) else 9
            elif r['peer_i'] > 0 or P_ != '' or r['cat_i'] == 0 or ct == 0:
                kind = 9
            elif ct in CT_PARTY and r['party_i'] == 0:
                kind = 9
            elif ct == CT['收货款'] and pk != PK['客户']:
                kind = 9
            elif ct in CT_SUBJ and not subj_ok:
                kind = 9
            else:
                kind = 2
            r['kind'] = kind
            if kind == 2 and ct in CT_EXP:
                r['acr'] = 1 if r['aym'] < r['ym'] else (2 if r['aym'] > r['ym'] else 0)
            else:
                r['acr'] = 0
            S = self.sys
            x = S['accrued'] if r['acr'] == 1 else (S['prepaid'] if r['acr'] == 2 else r['csub'])
            choose = [S['ar'], S['ap'], x, x, r['csub'], x, S['wage'], r['csub'], r['csub'], r['csub'], S['adv'], S['supded'],
                      S['refund'] if self.rmode == 1 else self.rebate_subj, self.rebate_subj, 0, r['csub']]
            if kind == 0:
                s2 = 0
            elif kind == 9:
                s2 = S['pending']
            elif kind == 1:
                s2 = self.acc[r['peer_i'] - 1]['s']
            else:
                s2 = choose[ct - 1]
            r['s2'] = s2
            r['a2'] = r['peer_i'] if kind == 1 else r['party_i']
            r['v1'] = xr(r['net'] * r['rate_u']) if ok else 0.0
            r['v3'] = xr(fee * r['rate_u']) if ok and kind != 1 else 0.0
            r['oa'] = r['net'] if ok else 0.0
            sign = (r['net'] > 0) - (r['net'] < 0)
            r['ob'] = -sign * xb if kind == 1 else 0.0
            if kind == 0:
                r['v2'] = 0.0
            elif kind == 1:
                r['v2'] = xr(r['ob'] * r['rateb'])
            else:
                r['v2'] = -(r['v1'] + r['v3'])
            r['v4'] = xr(-(r['v1'] + r['v2'])) if kind == 1 else 0.0
            r['as1'] = r['csub'] if r['acr'] > 0 else 0
            r['a1v'] = r['v2'] if r['acr'] > 0 else 0.0
            r['a2v'] = -r['a1v']
            r['as2'] = r['s2'] if r['acr'] > 0 else 0
            r['amtc'] = 0.0 if kind != 2 else (r['gross'] if ct == CT['收货款'] else (-r['gross'] if ct == CT['运杂费'] else 0.0))
            r['ref_k'] = key(g('ref'))
            r['ref1'] = r['ref_k'] if r['ref_k'] and r['ref_k'] not in refs else ''
            if r['ref_k']:
                refs.add(r['ref_k'])
            r['boxid'] = 0
            kb = key(g('box'))
            if kb:
                r['boxid'] = next((x.i for x in self.ck if x['e_box'] == kb), 0)
            r['kb'] = kb
            r['bcode'] = batch_code(g('batch'))
            bk = r['party_i'] * 10000000 + r['bcode']
            r['bkey'] = (bk if bk in ckbk else 0) if (kind == 2 and ct == CT['付货款'] and r['party_i'] > 0 and r['bcode'] > 0) else 0
            r['pay'] = r['v2'] if kind == 2 and ct == CT['付货款'] else 0.0
            r['nl'] = sum(1 for k in ('v1', 'v2', 'v3', 'v4') if abs(r[k]) >= 0.005) if ok else 0
            rows.append(r)
        cnt, acnt = {}, {}
        for r in rows:
            if r['ok']:
                cnt[r['ym']] = cnt.get(r['ym'], 0) + 1
                r['vn'] = cnt[r['ym']]
            else:
                r['vn'] = 0
            r['vkey'] = r['ym'] * 100000 + 20000 + r['vn'] if r['ok'] else 0
        self.n_ac = {}
        for r in rows:
            if r['acr'] > 0:
                self.n_ac[r['aym']] = self.n_ac.get(r['aym'], 0) + 1
        for r in rows:
            if r['acr'] > 0:
                acnt[r['aym']] = acnt.get(r['aym'], 0) + 1
                ym = r['aym']
                r['avn'] = (self.n_ck.get(ym, 0) + self.n_kk.get(ym, 0) + self.n_dd.get(ym, 0) + self.n_gz.get(ym, 0) + acnt[ym])
            else:
                r['avn'] = 0
            r['avkey'] = r['aym'] * 100000 + 10000 + r['avn'] if r['acr'] > 0 else 0
            r['cny'] = r['v1'] if r['ok'] else ''
            r['vno'] = '' if not r['ok'] else (f'记-{r["vn"]:03d}' + (f' 转-{r["avn"]:03d}' if r['acr'] > 0 else ''))
        # running balance per account (原币)
        for r in rows:
            if not r['ok']:
                r['bal'] = ''
                continue
            a = r['acct_i']
            s = self.acc[a - 1]['open']
            for x in rows[:r.i]:
                if x['acct_i'] == a:
                    s += x['oa']
                if x['peer_i'] == a:
                    s += x['ob']
            r['bal'] = xr(s)
        self.zj = rows
        self.n_zj = cnt

    # ------------------------------------------------------------------ 按合同分配
    def _fp(self):
        ref1 = {r['ref1']: r.i for r in self.zj if r['ref1']}
        rows = []
        for i, t in enumerate(self.d['fp'], 1):
            r = Row(t, i)
            g = t.get
            rk = key(g('ref'))
            z = ref1.get(rk, 0) if rk else 0
            r['zrow'] = z
            zr = self.zj[z - 1] if z else None
            r['did'] = self.contract_of(g('cno'))
            r['ctype'] = zr['ctype'] if zr and zr['kind'] == 2 else 0
            r['date_u'] = zr['date_u'] if zr else 0
            r['amt_u'] = xr(g('amt')) if isnum(g('amt')) else 0.0
            good_ct = r['ctype'] in (CT['收货款'], CT['运杂费'])
            cus_ok = (self.decl(max(1, r['did']))['cus_i'] == (zr['party_i'] if zr else 0)) if r['ctype'] == CT['收货款'] else True
            if r['did'] == 0 and r['ctype'] == CT['收货款']:
                cus_ok = self.ck[0]['cus_i'] == (zr['party_i'] if zr else 0)
            ok = z > 0 and good_ct and r['did'] > 0 and r['amt_u'] != 0 and cus_ok
            r['ok'] = 1 if ok else 0
            if ok and r['ctype'] == CT['收货款']:
                r['usd'] = r['amt_u'] if zr['cur_i'] == 2 else (xr(r['amt_u'] / zr['mrate']) if zr['mrate'] > 0 else 0.0)
            else:
                r['usd'] = 0.0
            r['cny'] = xr(r['amt_u'] * zr['rate_u']) if ok and r['ctype'] == CT['运杂费'] else 0.0
            r['cus'] = self.decl(r['did'])['cus_i'] if ok and r['ctype'] == CT['收货款'] else 0
            r['date'] = zr['date_u'] if zr else ''
            r['acct'] = self.acc[max(1, zr['acct_i']) - 1]['name'] if zr else ''
            r['cat_v'] = tr(zr['cat']) if zr else ''
            r['party'] = tr(zr.t.get('party')) if zr else ''
            rows.append(r)
        self.fp = rows

    def _zj_alloc(self):
        """按合同分配 back on the 资金台帐: 已分配, 剩下的, 收汇美元, 指定合同, 运杂费 to split"""
        dw_box = {}
        for r in self.zj:
            g = r.t.get
            r['alloc'] = xr(sum(x['amt_u'] for x in self.fp if x['zrow'] == r.i and x['ok'])) if r['ref1'] else 0.0
            r['rem'] = xr(r['amtc'] - r['alloc'])
            ct = r['ctype']
            if r['kind'] == 2 and ct == CT['收货款']:
                r['rusd'] = r['gross'] if r['cur_i'] == 2 else (xr(r['gross'] / r['mrate']) if r['mrate'] > 0 else 0.0)
            else:
                r['rusd'] = 0.0
            if r['rusd'] != 0 and r['did'] > 0 and r['dcus'] == r['party_i']:
                r['rspec'] = r['rem'] if r['cur_i'] == 2 else (xr(r['rem'] / r['mrate']) if r['mrate'] > 0 else 0.0)
            else:
                r['rspec'] = 0.0
            r['frt'] = xr(r['rem'] * r['rate_u']) if r['kind'] == 2 and ct == CT['运杂费'] else 0.0
            r['fym'] = r['aym']
            base_box = sum(x['dw'] for x in self.ck if r['kb'] and x['e_box'] == r['kb'])
            base_load = sum(x['dw'] for x in self.ck if x['e_load'] == r['load_u']) if r['load_u'] else 0.0
            base_mon = sum(x['dw'] for x in self.ck if x['ym'] == r['fym'])
            if r['frt'] == 0:
                fm = 0
            elif r['did'] > 0:
                fm = 1
            elif r['boxid'] > 0 and base_box > 0:
                fm = 2
            elif r['load_u'] > 0 and base_load > 0:
                fm = 3
            elif base_mon > 0:
                fm = 4
            else:
                fm = 5
            r['fmode'] = fm
            r['fbase'] = {2: base_box, 3: base_load, 4: base_mon}.get(fm, 0.0)
            r['frate'] = r['frt'] / r['fbase'] if r['fbase'] > 0 else 0.0

    # ------------------------------------------------------------------ 手工凭证
    def _sg(self):
        rows = []
        for i, t in enumerate(self.d['sg'], 1):
            r = Row(t, i)
            g = t.get
            r['date_u'] = serial(g('date')) if isinstance(g('date'), dt.date) else 0
            r['ym'] = ym_of(r['date_u']) if r['date_u'] else 0
            r['s1'] = self.subj_idx(g('subj'))
            sj = self.subj(r['s1'])
            r['use'] = -1 if r['s1'] == 0 else (-1 if sj['ok'] == 0 else sj['use'])
            r['aux'] = self.party_idx(g('party'))
            r['did'] = self.contract_of(g('cno'))
            r['v'] = xr(N(g('dr')) - N(g('cr')))
            use = r['use']
            pre = (r['date_u'] >= self.open and tr(g('no')) != '' and
                   (use in (USE_SYS, USE_NORMAL) or (use in (USE_AR, USE_AP) and r['aux'] > 0)) and
                   not (N(g('dr')) != 0 and N(g('cr')) != 0) and r['v'] != 0 and (tr(g('party')) == '' or r['aux'] > 0) and
                   (tr(g('cno')) == '' or r['did'] > 0))
            r['pre'] = 1 if pre else 0
            r['gk'] = '' if r['date_u'] == 0 or tr(g('no')) == '' else f'{r["ym"]}|{tr(g("no"))}'
            rows.append(r)
        for r in rows:
            r['bal'] = xr(sum(x['v'] for x in rows if x['gk'] == r['gk'] and x['pre'])) if r['gk'] else 0.0
            r['ok'] = 1 if r['pre'] and abs(r['bal']) < 0.005 else 0
            r['gko'] = r['gk'] if r['ok'] else ''
        firsts = {}
        for r in rows:
            r['first'] = 1 if r['ok'] and r['gk'] not in firsts else 0
            if r['first']:
                firsts[r['gk']] = r.i
            r['ln'] = sum(1 for x in rows[:r.i] if x['gko'] == r['gk'] and r['gk']) if r['ok'] else 0
        kcount = {}
        kof = {}
        for r in rows:
            if not r['ok']:
                r['k'] = 0
                continue
            if r['first']:
                kcount[r['ym']] = kcount.get(r['ym'], 0) + 1
                kof[r['gk']] = kcount[r['ym']]
            r['k'] = kof[r['gk']]
        for r in rows:
            ym = r['ym']
            if r['ok']:
                r['vn'] = (self.n_ck.get(ym, 0) + self.n_kk.get(ym, 0) + self.n_dd.get(ym, 0) + self.n_gz.get(ym, 0) +
                           self.n_ac.get(ym, 0) + r['k'])
            else:
                r['vn'] = 0
            r['vkey'] = ym * 100000 + 10000 + r['vn'] if r['first'] else 0
            r['lk'] = (ym * 100000 + 10000 + r['vn']) * 100 + r['ln'] if r['ok'] else 0
            r['nl'] = sum(1 for x in rows if x['gko'] == r['gk'] and r['gk']) if r['first'] else 0
            r['vno'] = f'转-{r["vn"]:03d}' if r['ok'] else ''
            sj = self.subj(r['s1'])
            r['pl'] = (-r['v'] if sj and sj['cls'] >= 4 else 0.0) if r['ok'] and r['did'] > 0 else 0.0
        self.sg = rows
        self.n_sg = {}
        for r in rows:
            if r['first']:
                self.n_sg[r['ym']] = self.n_sg.get(r['ym'], 0) + 1

    # ------------------------------------------------------------------ 期初余额
    def _qc(self):
        rows = []
        for i, t in enumerate(self.d.get('qc', []), 1):
            r = Row(t, i)
            g = t.get
            r['s'] = self.subj_idx(g('subj'))
            sj = self.subj(r['s'])
            r['use'] = -1 if r['s'] == 0 else (-1 if sj['ok'] == 0 else sj['use'])
            r['cls'] = sj['cls'] if sj else 0
            r['net'] = xr(N(g('dr')) - N(g('cr')))
            r['aux'] = self.party_idx(g('party'))
            ok = (r['use'] in (USE_NORMAL, USE_SYS) and 1 <= r['cls'] <= 3 and r['s'] != self.sys['re'] and
                  not (N(g('dr')) != 0 and N(g('cr')) != 0) and r['net'] != 0 and (tr(g('party')) == '' or r['aux'] > 0))
            r['ok'] = 1 if ok else 0
            rows.append(r)
        self.qc = rows

    def _last(self):
        dates = [self.open]
        dates += [r['date_u'] for r in self.zj if r['ok']]
        dates += [r['post_u'] for r in self.ck if r['dp']]
        dates += [r['date_u'] for r in self.kk if r['ok']]
        dates += [r['date_u'] for r in self.dd if r['ok']]
        dates += [r['date_u'] for r in self.sg if r['ok']]
        dates += [r['date_u'] for r in self.fj if r['ok']]
        self.last_date = max(dates)
        gzm = max([r['ym'] for r in self.gz if r['ok']] or [0])
        self.last_ym = max(ym_of(self.last_date), gzm)

    # ------------------------------------------------------------------ voucher lines
    def lines(self):
        """every voucher line: dict(src, i, slot, ym, date, s (科目序), v (借＋贷－), acc (account j) or party (单位 j), did, vkey)"""
        S = self.sys
        out = []

        def add(src, r, slot, s, v, ym, date, party=0, acc=0, did=0, vkey=0):
            if abs(v) >= 0.005 or src == 'never':
                out.append(dict(src=src, i=r.i, slot=slot, s=s, v=v, ym=ym, date=date, party=party, acc=acc, did=did, vkey=vkey))
        for r in self.ck:
            if r['dp']:
                y, d_, k = r['ym'], r['post_u'], r['vkey']
                add('ck', r, 1, S['ar'], r['v1'], y, d_, party=r['cus_i'], did=r.i, vkey=k)
                add('ck', r, 2, S['rev'], r['v2'], y, d_, did=r.i, vkey=k)
                add('ck', r, 3, S['cogs'], r['v3'], y, d_, did=r.i, vkey=k)
                add('ck', r, 4, S['refund'], r['v4'], y, d_, did=r.i, vkey=k)
                add('ck', r, 5, self.rebate_subj, r['v5'], y, d_, did=r.i, vkey=k)
            if r['gnz'] and r['v6'] != 0:
                h = self.ck[r['did'] - 1]
                add('ck', r, 6, S['ap'], r['v6'], r['ym'], r['post_u'], party=r['sup_i'], did=r['did'], vkey=h['vkey'])
        for r in self.kk:
            if r['ok']:
                y, d_, k = r['ym'], r['date_u'], r['vkey']
                add('kk', r, 1, r['s1'], r['v1'], y, d_, did=r['did'], vkey=k)
                add('kk', r, 2, S['ar'], r['v2'], y, d_, party=r['cus_i'], did=r['did'], vkey=k)
                add('kk', r, 3, r['s3'], r['v3'], y, d_, party=r['sup_i'], did=r['did'], vkey=k)
                add('kk', r, 4, S['cogs'], r['v4'], y, d_, did=r['did'], vkey=k)
                add('kk', r, 5, self.rebate_subj, r['v5'], y, d_, did=r['did'], vkey=k)
                add('kk', r, 6, S['refund'], r['v6'], y, d_, did=r['did'], vkey=k)
        for r in self.dd:
            if r['ok']:
                add('dd', r, 1, S['adv'], r['v1'], r['ym'], r['date_u'], party=r['sup_i'], did=r['did'], vkey=r['vkey'])
                add('dd', r, 2, S['advrec'], r['v2'], r['ym'], r['date_u'], did=r['did'], vkey=r['vkey'])
        for r in self.gz:
            if r['mfirst']:
                me = eom(r['ym'] // 100, r['ym'] % 100)
                add('gz', r, 1, S['salary'], r['v1'], r['ym'], me, vkey=r['vkey'])
                add('gz', r, 2, S['wage'], r['v2'], r['ym'], me, vkey=r['vkey'])
                add('gz', r, 3, S['wh'], r['v3'], r['ym'], me, vkey=r['vkey'])
        for r in self.zj:
            if r['ok']:
                y, d_, k = r['ym'], r['date_u'], r['vkey']
                add('zj', r, 1, r['s1'], r['v1'], y, d_, acc=r['acct_i'], did=r['did'], vkey=k)
                if r['kind'] == 1:
                    add('zj', r, 2, r['s2'], r['v2'], y, d_, acc=r['a2'], did=r['did'], vkey=k)
                else:
                    add('zj', r, 2, r['s2'], r['v2'], y, d_, party=r['a2'], did=r['did'], vkey=k)
                add('zj', r, 3, S['fee'], r['v3'], y, d_, did=r['did'], vkey=k)
                add('zj', r, 4, S['fx'], r['v4'], y, d_, did=r['did'], vkey=k)
            if r['acr'] > 0:
                me = eom(r['aym'] // 100, r['aym'] % 100)
                add('zj', r, 5, r['as1'], r['a1v'], r['aym'], me, party=r['party_i'], did=r['did'], vkey=r['avkey'])
                add('zj', r, 6, r['as2'], r['a2v'], r['aym'], me, party=r['party_i'], did=r['did'], vkey=r['avkey'])
        for r in self.sg:
            if r['ok']:
                k = r['ym'] * 100000 + 10000 + r['vn']
                add('sg', r, 1, r['s1'], r['v'], r['ym'], r['date_u'], party=r['aux'], did=r['did'], vkey=k)
        return out
