"""Independent Python model of the A105 books for test105.py: every auto column of the entry book (as of its 截止日期) and every
figure of the report book for one look of the 首页 (year, month), worked out from the made-up data in tdata105.py."""
import calendar
import datetime as dt
from decimal import Decimal, ROUND_HALF_UP
from layout105 import *
from presets105 import ACCOUNTS as PRE_ACC, ACTIVITY_TYPES as PRE_AT
import tdata105 as T

D = dt.date
DAY = dt.timedelta(days=1)
N_KH, N_GY, N_YG, N_CP, N_HT, N_FL = (KH1 - R0 + 1, GY1 - R0 + 1, YG1 - R0 + 1, CP1 - R0 + 1, HT1 - R0 + 1, FL1 - R0 + 1)
N_ACC, N_CAT, N_AT, N_RG = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1, AT1 - AT0 + 1, RG1 - RG0 + 1


# ============================================================================= helpers
def xr(x, n=2):
    """ROUND like LibreOffice: 15 significant digits first, then half away from zero"""
    x = float(f'{x:.15g}')
    if x < 0:
        return -xr(-x, n)
    return float(Decimal(repr(x)).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if isnum(v) else 0


def tx(v):
    return '' if v is None else str(v).strip()


def edate(d, m):
    y, mo = divmod(d.month - 1 + m, 12)
    y += d.year
    mo += 1
    return D(y, mo, min(d.day, calendar.monthrange(y, mo)[1]))


def eom(d):
    return D(d.year, d.month, calendar.monthrange(d.year, d.month)[1])


def keyof(v):
    s = tx(v).replace(' ', '').replace('　', '')
    return '#' + s if tx(v) else ''


def rate_of(v):
    if tx(v) == '':
        return ''
    if isnum(v):
        x = v
    else:
        s = tx(v)
        try:
            x = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return ''
    return x / 100 if x >= 1 else x


def yes(v):
    return 1 if tx(v) in ('有', '是', '✓', '√', 'Y', 'y') else 0


def first_pos(lst, v):
    for i, x in enumerate(lst, 1):
        if x == v and v != '':
            return i
    return 0


def mi_of(d):
    return d.year * 12 + d.month if d else 0


def serial(d):
    return (d - D(1899, 12, 30)).days


def numv(v):
    if isnum(v):
        return v
    try:
        return float(tx(v).replace(',', '').replace('¥', ''))
    except ValueError:
        return 0


def datev(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, D):
        return v
    s = tx(v).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-').split(' ')[0]
    try:
        y, m, d = (int(x) for x in s.split('-'))
        return D(y, m, d)
    except ValueError:
        return ''


def dd(v):
    """a typed date cell → date (0 when not a date)"""
    if isinstance(v, dt.datetime):
        return v.date()
    return v if isinstance(v, D) else 0


def code_in(v, choices):
    return choices.index(tx(v)) + 1 if tx(v) in choices else 0


class Model:
    def __init__(self):
        self.d = T.data()
        S = T.SETTINGS
        self.open = S['open']
        self.asof = S['asof']
        self.gen = 1 if tx(S.get('ttype')) == '一般纳税人' else 0
        r = rate_of(S.get('rate'))
        self.rate0 = r if r != '' else (0.06 if self.gen else 0.01)
        r = rate_of(S.get('sur'))
        self.sur = r if r != '' else (0.12 if self.gen else 0.06)
        self.term0 = S.get('term') if isnum(S.get('term')) else 3
        self.warn = S.get('warn') if N(S.get('warn')) > 0 else 30
        self.basics()
        self.contracts()
        self.fees()
        self.activities()
        self.flows()
        self.settlements()
        self.costs()
        self.cash()
        self.commissions()
        self.payroll()
        self.invoices()
        self.contract_sums()
        self.settle_fifo()
        self.activity_costs()
        self.flow_sett()

    # ---------------------------------------------------------------- 基础资料、委托方、供应商、员工、产品
    def basics(self):
        self.acc = [a[0] for a in PRE_ACC] + [None] * (N_ACC - len(PRE_ACC))
        self.acc_type = [code_in(a[1], ACC_TYPES) for a in PRE_ACC] + [0] * (N_ACC - len(PRE_ACC))
        self.acc_open = [N(T.ACC_OPEN.get(a)) if a else 0 for a in self.acc]
        self.cats = list(self.d['cats']) + [(None,) * 4] * (N_CAT - len(self.d['cats']))
        self.cat_names = [tx(c[0]) for c in self.cats]
        self.cat_ct, self.cat_item = [], []
        for name, typ, item, _ in self.cats:
            t = code_in(typ, CAT_TYPES) if tx(name) else 0
            it = code_in(item, ITEMS) if tx(item) else 0
            ok_item = it in ITEMS_OF.get(t, [])
            used = 0 if t == 0 else (it if (it and ok_item) else ITEM_DEFAULT.get(t, 0))
            self.cat_ct.append(t)
            self.cat_item.append(used)
        ats = list(PRE_AT) + [(None,) * 6] * (N_AT - len(PRE_AT))
        self.at_names = [tx(a[0]) for a in ats]
        self.at_need = [[1 if tx(a[k]) in ('要', '是', '✓', '√') else 0 for k in (1, 2, 3, 4)] for a in ats]
        self.regions = [tx(r[0]) for r in T.REGIONS] + [''] * (N_RG - len(T.REGIONS))

        def party(lst, n, sup):
            out = []
            for i in range(n):
                p = lst[i] if i < len(lst) else None
                if p is None:
                    out.append(dict(i=i + 1, name='', inv_name='', need_u=1, term_u=self.term0, open=0, inv0=0, contact='', type='',
                                    nm_u=''))
                    continue
                if sup:
                    name, inv_name, typ, need, term, open_, inv0, contact = p
                else:
                    name, inv_name, need, term, open_, inv0, contact = p
                    typ = ''
                out.append(dict(i=i + 1, name=tx(name), inv_name=tx(inv_name), need_u=0 if tx(need) == '否' else 1,
                                term_u=term if isnum(term) else self.term0, open=N(open_), inv0=N(inv0), contact=tx(contact), type=tx(typ),
                                nm_u=tx(inv_name) or tx(name)))
            return out
        self.kh = party(T.CUS, N_KH, False)
        self.gy = party(T.SUP, N_GY, True)
        self.kh_names = [p['name'] for p in self.kh]
        self.gy_names = [p['name'] for p in self.gy]
        self.emp = []
        for i in range(N_YG):
            e = T.EMP[i] if i < len(T.EMP) else None
            if e is None:
                self.emp.append(dict(i=i + 1, name='', dept='', line_i=3, base=0))
                continue
            name, dept, line, state, start, end, base = e
            li = code_in(line, WAGE_LINES)
            self.emp.append(dict(i=i + 1, name=tx(name), dept=tx(dept), line_i=li if li else 3, base=N(base)))
        self.emp_names = [e['name'] for e in self.emp]
        self.prod = []
        for i in range(N_CP):
            p = T.PROD[i] if i < len(T.PROD) else None
            if p is None:
                self.prod.append(dict(i=i + 1, name='', spec='', unit='', cus_i=0))
                continue
            self.prod.append(dict(i=i + 1, name=tx(p[0]), spec=tx(p[1]), unit=tx(p[2]), cus_i=first_pos(self.kh_names, tx(p[3]))))
        self.prod_names = [p['name'] for p in self.prod]

    def kidx(self, v):
        return first_pos(self.kh_names, tx(v)) if tx(v) else 0

    def gidx(self, v):
        return first_pos(self.gy_names, tx(v)) if tx(v) else 0

    # ---------------------------------------------------------------- 服务合同
    def contracts(self):
        rows = self.d['ht']
        keys = [keyof(r.get('no')) for r in rows]
        self.ht = []
        for i, r0 in enumerate(rows, 1):
            r = dict(r0)
            r['i'] = i
            r['key'] = keys[i - 1]
            r['first'] = 1 if r['key'] and keys.index(r['key']) == i - 1 else 0
            r['cus_i'] = self.kidx(r.get('cus'))
            r['S'], r['E'] = dd(r.get('start')), dd(r.get('end'))
            used = tx(r.get('no')) != ''
            rate = r['rate'] if 'rate' in r else (self.rate0 if used else '')
            r['rate_v'] = rate
            rv = rate_of(rate)
            r['rate_u'] = self.rate0 if rv == '' else rv
            nd = tx(r.get('need'))
            p = self.kh[r['cus_i'] - 1] if r['cus_i'] else None
            r['need_u'] = 0 if not r['cus_i'] else (0 if nd == '否' else 1 if nd == '是' else p['need_u'])
            r['term_u'] = r['term'] if isnum(r.get('term')) else (p['term_u'] if p else self.term0)
            early = r['S'] and r['S'] < self.open
            r['ocu'] = N(r.get('oc')) if early else 0
            r['oiu'] = N(r.get('oi')) if early else 0
            r['ok'] = 1 if (r['key'] and r['first'] and r['cus_i'] and r['S'] and r['E'] and r['E'] >= r['S']) else 0
            r['cus_t'] = tx(r.get('cus'))
            self.ht.append(r)
        self.ht_keys = keys
        for p in self.kh:
            mine = [h for h in self.ht if h['ok'] and h['cus_i'] == p['i']]
            p['ncon'] = len(mine) if p['name'] else 0
            p['con1'] = tx(mine[-1]['no']) if (p['ncon'] == 1) else ''

    def ck_of(self, key, need_ok=True):
        """MATCH(key, 合同键) → the first contract row with this key (0 = none / not valid)"""
        if not key:
            return 0
        p = first_pos(self.ht_keys, key)
        if not p:
            return 0
        return p if (not need_ok or self.ht[p - 1]['ok']) else 0

    # ---------------------------------------------------------------- 费率表
    def fees(self):
        self.fl = []
        for i, r0 in enumerate(self.d['fl'], 1):
            r = dict(r0)
            r['i'] = i
            r['key'] = keyof(r.get('con'))
            r['ck'] = self.ck_of(r['key'])
            r['pi'] = first_pos(self.prod_names, tx(r.get('prod'))) if tx(r.get('prod')) else 0
            r['ri'] = first_pos(self.regions, tx(r.get('region'))) if tx(r.get('region')) else 0
            r['mode_i'] = code_in(r.get('mode'), FEE_MODES)
            r['ai'] = first_pos(self.at_names, tx(r.get('atype'))) if tx(r.get('atype')) else 0
            eff = r.get('eff')
            r['eff_u'] = dd(eff) if dd(eff) else (self.ht[r['ck'] - 1]['S'] if r['ck'] else 0)
            if r['mode_i'] == 2:
                r['price_u'] = rate_of(r.get('price'))
            else:
                r['price_u'] = r['price'] if isnum(r.get('price')) else ''
            m = r['mode_i']
            r['slot'] = SLOT_FIX + r['pi'] if m == 3 else (SLOT_ACT + r['ai'] if m == 4 else (0 if m == 0 else r['pi']))
            r['pre'] = 0 if r['ck'] == 0 else ((r['ck'] * 1000 + r['slot']) * 100 + r['ri']) * 100000
            good = (r['ck'] and m and r['eff_u'] and isnum(r['price_u']) and (m != 4 or r['ai']) and (not tx(r.get('prod')) or r['pi'])
                    and (not tx(r.get('region')) or r['ri']) and (eff is None or dd(eff)))
            r['raw'] = r['pre'] + serial(r['eff_u']) if good else 0
            self.fl.append(r)
        raws = [r['raw'] for r in self.fl]
        for r in self.fl:
            r['first'] = 1 if (r['raw'] and raws.index(r['raw']) == r['i'] - 1) else 0
            r['ok'] = 1 if (r['raw'] and r['first']) else 0
            r['code'] = r['raw'] if r['ok'] else 0
        codes = [r['code'] for r in self.fl]
        for r in self.fl:
            if not r['ok']:
                r['until'] = ''
                continue
            nx = [c for c in codes if c > r['code'] and c < r['pre'] + 100000]
            E = self.ht[r['ck'] - 1]['E']
            if nx:
                r['until'] = min(D(1899, 12, 30) + dt.timedelta(days=min(nx) - r['pre'] - 1), E)
            else:
                r['until'] = E
        self.fl_codes = codes

    def best(self, ck, slot, ri, d):
        pre = ((ck * 1000 + slot) * 100 + ri) * 100000
        hits = [c for c in self.fl_codes if c and pre <= c <= pre + serial(d)]
        return max(hits) if hits else 0

    def frow(self, code):
        return self.fl_codes.index(code) + 1 if code else 0

    # ---------------------------------------------------------------- 推广活动
    def activities(self):
        self.hd = []
        rows = self.d['hd']
        keys = []
        for i, r0 in enumerate(rows):
            keys.append(keyof(r0.get('no')) if tx(r0.get('no')) else f'#行{R0 + i}')
        self.hd_keys = keys
        for i, r0 in enumerate(rows, 1):
            r = dict(r0)
            r['i'] = i
            r['key'] = keys[i - 1]
            r['first'] = 1 if keys.index(r['key']) == i - 1 else 0
            r['date_u'] = dd(r.get('date'))
            r['mi'] = mi_of(r['date_u'])
            r['ckr'] = self.ck_of(keyof(r.get('con')), need_ok=False)
            r['ck'] = r['ckr'] if (r['ckr'] and self.ht[r['ckr'] - 1]['ok']) else 0
            r['cus'] = self.ht[r['ckr'] - 1]['cus_t'] if r['ckr'] else ''
            r['cus_i'] = self.ht[r['ck'] - 1]['cus_i'] if r['ck'] else 0
            r['pi'] = first_pos(self.prod_names, tx(r.get('prod'))) if tx(r.get('prod')) else 0
            r['ri'] = first_pos(self.regions, tx(r.get('region'))) if tx(r.get('region')) else 0
            r['ai'] = first_pos(self.at_names, tx(r.get('atype'))) if tx(r.get('atype')) else 0
            ck, ai, du = r['ck'], r['ai'], r['date_u']
            b1 = self.best(ck, SLOT_ACT + ai, r['ri'], du) if (ck and ai and r['ri'] and du) else 0
            b0 = self.best(ck, SLOT_ACT + ai, 0, du) if (ck and ai and du) else 0
            r['frow'] = self.frow(b1) if b1 else self.frow(b0)
            r['ok'] = 1 if (du and du >= self.open and ck and ai and r['first']) else 0
            r['fee_u'] = self.fl[r['frow'] - 1]['price_u'] if (r['ok'] and r['frow']) else 0
            r['fee'] = r['fee_u'] if (r['ok'] and r['frow']) else ''
            if r['ok'] and ai:
                need = self.at_need[ai - 1]
                has = [yes(r.get(k)) for k in ('e1', 'e2', 'e3', 'e4')]
                miss = [nm_ for nm_, n_, h_ in zip(EVID, need, has) if n_ and not h_]
                r['nmiss'] = len(miss)
                r['miss'] = '、'.join(miss)
            else:
                r['nmiss'], r['miss'] = 0, ''
            self.hd.append(r)

    def act_of(self, v):
        k = keyof(v)
        return first_pos(self.hd_keys, k) if k else 0

    # ---------------------------------------------------------------- 流向明细
    def flows(self):
        self.lx = []
        for i, r0 in enumerate(self.d['lx'], 1):
            r = dict(r0)
            r['i'] = i
            du = dd(r.get('date'))
            r['date_u'], r['mi'] = du, mi_of(du)
            r['cus_i'] = self.kidx(r.get('cus'))
            cov = [h for h in self.ht if h['ok'] and r['cus_i'] and h['cus_i'] == r['cus_i'] and du and h['S'] <= du <= h['E']]
            r['ncov'] = len(cov) if (r['cus_i'] and du) else 0
            r['cov1'] = tx(cov[-1]['no']) if r['ncov'] == 1 else ''
            r['con_v'] = tx(r['con']) if 'con' in r else r['cov1']
            ckr = self.ck_of(keyof(r['con_v']), need_ok=False)
            r['ckr'] = ckr
            r['ck'] = ckr if (ckr and self.ht[ckr - 1]['ok'] and (r['cus_i'] == 0 or self.ht[ckr - 1]['cus_i'] == r['cus_i'])) else 0
            r['pi'] = first_pos(self.prod_names, tx(r.get('prod'))) if tx(r.get('prod')) else 0
            r['ri'] = first_pos(self.regions, tx(r.get('region'))) if tx(r.get('region')) else 0
            ck, pi, ri = r['ck'], r['pi'], r['ri']
            b = 0
            if du and ck:
                for p_, q_, need in ((pi, ri, pi and ri), (pi, 0, pi), (0, ri, ri), (0, 0, True)):
                    if need:
                        b = self.best(ck, p_, q_, du)
                        if b:
                            break
            r['frow'] = self.frow(b)
            fr = self.fl[r['frow'] - 1] if r['frow'] else None
            r['mode_i'] = fr['mode_i'] if fr else 0
            if not ck or not pi or not fr:
                r['fc'] = ''
            else:
                r['fc'] = xr((N(r.get('qty')) if r['mode_i'] == 1 else N(r.get('amt'))) * fr['price_u'])
            r['fee_v'] = r['fee'] if 'fee' in r else r['fc']
            r['ok'] = 1 if (du and du >= self.open and ck and pi) else 0
            r['fee_u'] = r['fee_v'] if (r['ok'] and isnum(r['fee_v'])) else 0
            r['mode'] = FEE_MODES[r['mode_i'] - 1] if r['mode_i'] else ''
            r['price'] = fr['price_u'] if fr else ''
            self.lx.append(r)

    # ---------------------------------------------------------------- 服务费结算
    def settlements(self):
        self.js = []
        rows = self.d['js']
        for i, r0 in enumerate(rows, 1):
            r = dict(r0)
            r['i'] = i
            ckr = self.ck_of(keyof(r.get('con')), need_ok=False)
            r['ckr'] = ckr
            r['ck'] = ckr if (ckr and self.ht[ckr - 1]['ok']) else 0
            r['cus'] = self.ht[ckr - 1]['cus_t'] if ckr else ''
            r['cus_i'] = self.ht[r['ck'] - 1]['cus_i'] if r['ck'] else 0
            mo = dd(r.get('month'))
            r['mi'] = mi_of(mo)
            r['rd'] = eom(mo) if mo else 0
            if 'no' in r:
                r['no_v'] = tx(r['no'])
            else:
                r['no_v'] = f'{tx(r.get("con"))}-{mo.year}{mo.month:02d}' if (tx(r.get('con')) and mo) else ''
            r['key'] = keyof(r['no_v'])
            st = tx(r.get('status'))
            r['st'] = 1 if st == '' else code_in(st, ST_NAMES)
            self.js.append(r)
        keys = [r['key'] for r in self.js]
        for r in self.js:
            i = r['i']
            r['kfirst'] = 1 if (r['key'] == '' or keys.index(r['key']) == i - 1) else 0
            above = self.js[:i - 1]
            r['first'] = 0 if (r['ck'] == 0 or r['mi'] == 0 or r['st'] == 4) else (
                1 if not any(a['ck'] == r['ck'] and a['mi'] == r['mi'] and a['st'] != 4 for a in above) else 0)
            ck, mi = r['ck'], r['mi']
            if ck and mi:
                r['f_flow'] = sum(f['fee_u'] for f in self.lx if f['ck'] == ck and f['mi'] == mi)
                r['f_act'] = sum(a['fee_u'] for a in self.hd if a['ck'] == ck and a['mi'] == mi)
                ms = D(r['rd'].year, r['rd'].month, 1)
                r['f_fix'] = sum(f['price_u'] for f in self.fl if f['ok'] and f['ck'] == ck and f['mode_i'] == 3 and f['eff_u'] <= r['rd']
                                 and f['until'] >= ms)
                r['calc'] = xr(r['f_flow'] + r['f_act'] + r['f_fix'])
                r['amt_v'] = r['amt'] if 'amt' in r else xr(r['calc'] + N(r.get('adj')))
            else:
                r['f_flow'] = r['f_act'] = r['f_fix'] = r['calc'] = r['amt_v'] = ''
                if 'amt' in r:
                    r['amt_v'] = r['amt']
            r['ok'] = 1 if (ck and mi and r['rd'] >= self.open and r['first'] and r['kfirst'] and 1 <= r['st'] <= 3 and isnum(r['amt_v'])
                            and not (r['key'] and r['key'] in self.ht_keys)) else 0
            r['amt_u'] = r['amt_v'] if r['ok'] else 0
            h = self.ht[ck - 1] if ck else None
            r['rate_u'] = h['rate_u'] if h else 0
            r['net_u'] = xr(r['amt_u'] / (1 + r['rate_u'])) if r['ok'] else 0
            r['tax_u'] = xr(r['amt_u'] - r['net_u'])
            r['need_u'] = h['need_u'] if h else 0
            r['term_u'] = h['term_u'] if h else self.term0
            r['due'] = edate(r['rd'], r['term_u']) if r['rd'] else 0
            r['sk'] = serial(r['rd']) * 10000 + i if r['rd'] else i
            r['pend_u'] = r['amt_u'] if (r['ok'] and r['st'] in (1, 3)) else 0
            r['conf_u'] = r['net_u'] if (r['ok'] and r['st'] == 2) else 0
            r['nact'] = sum(1 for a in self.hd if a['ok'] and a['ck'] == ck and a['mi'] == mi) if (ck and mi) else ''
            r['noact'] = 1 if (r['ok'] and r['amt_u'] > 0 and N(r['nact']) == 0) else 0
        for r in self.js:
            r['cb'] = sum(o['amt_u'] for o in self.js if o['ok'] and o['ck'] == r['ck'] and o['sk'] < r['sk']) if r['ok'] else 0
        self.js_keys = keys

    def ckr_of(self, key):
        """contract_of: a 合同号 or a 结算单号 → the contract row (0 = none)"""
        if not key:
            return 0
        p = first_pos(self.ht_keys, key)
        if p:
            return p
        q = first_pos(self.js_keys, key)
        return self.js[q - 1]['ckr'] if q else 0

    # ---------------------------------------------------------------- 成本登记
    def costs(self):
        self.cb = []
        for i, r0 in enumerate(self.d['cb'], 1):
            r = dict(r0)
            r['i'] = i
            r['date_u'] = dd(r.get('date'))
            r['sup_i'] = self.gidx(r.get('sup'))
            r['cat_i'] = first_pos(self.cat_names, tx(r.get('cat'))) if tx(r.get('cat')) else 0
            r['ct'] = self.cat_ct[r['cat_i'] - 1] if r['cat_i'] else 0
            r['item_i'] = self.cat_item[r['cat_i'] - 1] if r['cat_i'] else 0
            r['act_i'] = self.act_of(r.get('act'))
            if 'con' in r:
                r['con_v'] = tx(r['con'])
            else:
                r['con_v'] = tx(self.hd[r['act_i'] - 1].get('con')) if (r['act_i'] and r['ct'] == 3) else ''
            ckr = self.ck_of(keyof(r['con_v']), need_ok=False)
            r['ckr'] = ckr
            r['ck'] = ckr if (ckr and r['ct'] == 3 and self.ht[ckr - 1]['ok']) else 0
            r['cus'] = self.ht[ckr - 1]['cus_t'] if ckr else ''
            r['item'] = ITEMS[r['item_i'] - 1] if (r['ct'] in (3, 4) and r['item_i']) else ''
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= self.open and r['sup_i'] and r['ct'] in (3, 4) and isnum(r.get('amt'))) else 0
            r['amt_u'] = r['amt'] if r['ok'] else 0
            p = self.gy[r['sup_i'] - 1] if r['sup_i'] else None
            nd = tx(r.get('need'))
            r['need_u'] = 0 if not p else (0 if nd == '否' else 1 if nd == '是' else p['need_u'])
            r['due'] = edate(r['date_u'], p['term_u'] if p else self.term0) if r['date_u'] else 0
            self.cb.append(r)

    # ---------------------------------------------------------------- 资金台帐
    def cash(self):
        self.zj = []
        run = {}
        accs = [tx(a) for a in self.acc]
        for i, r0 in enumerate(self.d['zj'], 1):
            r = dict(r0)
            r['i'] = i
            r['row'] = R0 + i - 1
            r['date_u'] = dd(r.get('date'))
            r['acct_i'] = (1 if self.acc[0] else 0) if not tx(r.get('acct')) else first_pos(accs, tx(r['acct']))
            r['atype'] = self.acc_type[r['acct_i'] - 1] if r['acct_i'] else 0
            r['cus_i'] = self.kidx(r.get('cus'))
            r['sup_i'] = self.gidx(r.get('sup'))
            if 'cat' in r:
                cat = r['cat']
            else:
                cat = '内部转账' if tx(r.get('peer')) else '收委托方款' if tx(r.get('cus')) else '付供应商款' if tx(r.get('sup')) else ''
            r['cat_v'] = tx(cat)
            r['cat_i'] = first_pos(self.cat_names, tx(cat)) if tx(cat) else 0
            ct = r['ct'] = self.cat_ct[r['cat_i'] - 1] if r['cat_i'] else 0
            r['item_i'] = self.cat_item[r['cat_i'] - 1] if r['cat_i'] else 0
            pi = first_pos(accs, tx(r.get('peer'))) if tx(r.get('peer')) else 0
            r['peer_i'] = 0 if pi == r['acct_i'] else pi
            r['peer_u'] = r['peer_i'] if ct == 10 else 0
            r['act_i'] = self.act_of(r.get('act'))
            if 'con' in r:
                con = tx(r['con'])
            elif ct == 1 and r['cus_i'] and self.kh[r['cus_i'] - 1]['ncon'] == 1:
                con = self.kh[r['cus_i'] - 1]['con1']
            elif ct == 3 and r['act_i']:
                con = tx(self.hd[r['act_i'] - 1].get('con'))
            else:
                con = ''
            r['con_v'] = con
            r['key'] = keyof(con)
            ckr = self.ckr_of(r['key'])
            r['ckr'] = ckr
            if ckr == 0 or not self.ht[ckr - 1]['ok']:
                r['ck'] = 0
            elif ct == 1:
                r['ck'] = ckr if self.ht[ckr - 1]['cus_i'] == r['cus_i'] else 0
            else:
                r['ck'] = ckr if ct == 3 else 0
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= self.open and r['acct_i'] and (N(r.get('inc')) != 0 or N(r.get('out')) != 0)) else 0
            net = r['net'] = N(r.get('inc')) - N(r.get('out')) if r['ok'] else 0
            r['recv'] = net if (ct == 1 and r['cus_i']) else 0
            r['paid'] = -net if (ct == 2 and r['sup_i']) else 0
            r['pl'] = -net if ct in (3, 4, 5) else 0
            r['wage'] = -net if ct == 6 else 0
            r['whp'] = -net if ct == 7 else 0
            r['taxp'] = -net if ct == 8 else 0
            r['wl'] = net if (ct == 9 and r['item_i'] >= 12) else 0
            unk = (ct == 0 or (ct == 1 and not r['cus_i']) or (ct == 2 and not r['sup_i']) or (ct == 9 and r['item_i'] < 12)
                   or (ct == 10 and not r['peer_u']))
            r['tbd'] = -net if (r['ok'] and unk) else 0
            r['dneed'] = (-net if self.gy[r['sup_i'] - 1]['need_u'] == 1 else 0) if (ct in (3, 4) and r['sup_i']) else 0
            if r['ok']:
                a = r['acct_i']
                run[a] = run.get(a, 0) + net
                if r['peer_u']:
                    run[r['peer_u']] = run.get(r['peer_u'], 0) - net
                r['bal'] = xr(self.acc_open[a - 1] + run[a])
            else:
                r['bal'] = ''
            self.zj.append(r)

    # ---------------------------------------------------------------- 佣金提成、工资表
    def commissions(self):
        self.tc = []
        for i, r0 in enumerate(self.d['tc'], 1):
            r = dict(r0)
            r['i'] = i
            mo = dd(r.get('month'))
            r['mu'] = eom(mo) if mo else 0
            r['mi'] = mi_of(r['mu']) if mo else 0
            r['emp_i'] = first_pos(self.emp_names, tx(r.get('emp'))) if tx(r.get('emp')) else 0
            ckr = self.ck_of(keyof(r.get('con')), need_ok=False)
            r['ckr'] = ckr
            r['ck'] = ckr if (ckr and self.ht[ckr - 1]['ok']) else 0
            r['cus'] = self.ht[ckr - 1]['cus_t'] if ckr else ''
            if 'base' in r:
                r['base_v'] = r['base']
            else:
                r['base_v'] = sum(j['amt_u'] for j in self.js if j['ck'] == r['ck'] and j['mi'] == r['mi']) if (r['ck'] and r['mi']) else ''
            rt = r.get('rate')
            if 'amt' in r:
                r['amt_v'] = r['amt']
            else:
                r['amt_v'] = xr(r['base_v'] * (rt / 100 if rt >= 1 else rt)) if (isnum(r['base_v']) and isnum(rt)) else ''
            r['ok'] = 1 if (r['mu'] and r['mu'] >= self.open and r['emp_i'] and isnum(r['amt_v']) and (not tx(r.get('con')) or r['ck'])) else 0
            r['amt_u'] = xr(r['amt_v']) if r['ok'] else 0
            self.tc.append(r)

    def payroll(self):
        self.gz = []
        seen = set()
        for i, r0 in enumerate(self.d['gz'], 1):
            r = dict(r0)
            r['i'] = i
            mo = dd(r.get('month'))
            r['mu'] = eom(mo) if mo else 0
            r['mi'] = mi_of(r['mu']) if mo else 0
            ei = r['emp_i'] = first_pos(self.emp_names, tx(r.get('emp'))) if tx(r.get('emp')) else 0
            e = self.emp[ei - 1] if ei else None
            r['dept'] = e['dept'] if e else ''
            if 'base' in r:
                r['base_v'] = r['base']
            else:
                r['base_v'] = (e['base'] if e['base'] else '') if e else ''
            r['line_i'] = e['line_i'] if e else 3
            above = (ei, r['mi']) not in seen
            seen.add((ei, r['mi']))
            r['ok'] = 1 if (r['mu'] and r['mu'] >= self.open and ei and above) else 0
            r['comm'] = sum(t['amt_u'] for t in self.tc if t['emp_i'] == ei and t['mi'] == r['mi']) if (ei and r['mi']) else ''
            r['gross'] = xr(N(r['base_v']) + N(r.get('perf')) + N(r.get('allow')) + N(r['comm'])) if ei else ''
            r['net'] = xr(N(r['gross']) - N(r.get('soc_p')) - N(r.get('tax'))) if ei else ''
            r['cost'] = xr(N(r['gross']) - N(r['comm']) + N(r.get('soc_c'))) if r['ok'] else 0
            r['wh'] = xr(N(r.get('soc_p')) + N(r.get('tax')) + N(r.get('soc_c'))) if r['ok'] else 0
            self.gz.append(r)
        for t in self.tc:
            t['inpay'] = 1 if (t['ok'] and any(g['ok'] and g['emp_i'] == t['emp_i'] and g['mi'] == t['mi'] for g in self.gz)) else 0

    # ---------------------------------------------------------------- 发票
    def invoices(self):
        self.xx = self.inv_rows(self.d['xx'], 1)
        self.jx = self.inv_rows(self.d['jx'], 2)

    def inv_rows(self, rows, side):
        out = []
        pos = dict(FP_DEFAULT)
        seen = []
        names = self.kh_names if side == 1 else self.gy_names
        plist = self.kh if side == 1 else self.gy
        for i, r0 in enumerate(rows):
            r = dict(r0)
            cells = (list(r['cells']) + [None] * 27)[:27]
            vals = [tx(c) if not isnum(c) else c for c in cells]
            r['is_hdr'] = 1 if ('开票日期' in vals and ('金额' in vals or '价税合计' in vals)) else 0
            if r['is_hdr']:
                for k, lst in FP_NAMES.items():
                    pos[k] = 0
                    for nm_ in lst:
                        if nm_ in vals:
                            pos[k] = vals.index(nm_) + 1
                            break
            v = lambda k: cells[pos[k] - 1] if pos[k] else None
            hdr = r['is_hdr']
            raw = '' if hdr else (tx(v('no')) if tx(v('no')) else tx(tx(v('code')) + tx(v('no2'))))
            r['no'] = '#' + raw if raw else ''
            r['other'] = '' if hdr else tx(v('buy' if side == 1 else 'sell'))
            r['status'] = '' if hdr else tx(v('status'))
            r['kind'] = '' if hdr else tx(v('kind'))
            r['goods'] = '' if hdr else tx(v('goods'))
            r['rtxt'] = '' if hdr else tx(v('rate'))
            r['fmt'] = '明细' if pos['goods'] else '基础'
            r['data'] = 1 if (not hdr and r['no'] and (numv(v('amt')) != 0 or numv(v('tax')) != 0 or numv(v('total')) != 0)) else 0
            if r['data']:
                r['amt'], r['tax'] = numv(v('amt')), numv(v('tax'))
                r['date_u'] = datev(v('date'))
                r['total'] = numv(v('total')) if pos['total'] else r['amt'] + r['tax']
                r['dkey'] = f"{r['no']}|{r['goods']}|{xr(r['amt']):.2f}|{xr(r['tax']):.2f}"
            else:
                r['amt'] = r['tax'] = r['total'] = r['date_u'] = r['dkey'] = ''
            r['dup'] = 1 if (r['dkey'] and r['dkey'] in seen) else 0
            seen.append(r['dkey'])
            r['void'] = 1 if '作废' in r['status'] else 0
            out.append(r)
        for r in out:
            r['basic'] = 1 if (r['fmt'] == '明细' and any(o['no'] == r['no'] and o['fmt'] == '基础' and o['data'] for o in out)) else 0
            r['use'] = 1 if (r['data'] and isinstance(r['date_u'], D) and r['date_u'] >= self.open and not r['void'] and not r['dup']
                             and not r['basic']) else 0
            pick = tx(r['pick'])
            if not r['data']:
                r['party_i'] = 0
            elif pick:
                r['party_i'] = first_pos(names, pick)
            elif r['other'] == '':
                r['party_i'] = 0
            else:
                r['party_i'] = first_pos([p['nm_u'] for p in plist], r['other']) or first_pos(names, r['other'])
                if not r['party_i']:
                    hit = [k for k, nme in enumerate(names, 1) if len(nme) >= 2 and nme.lower() in r['other'].lower()]
                    r['party_i'] = hit[-1] if hit else 0
            if not r['data']:
                r['rate_u'] = ''
            else:
                rv = rate_of(r['rtxt'])
                r['rate_u'] = rv if rv != '' else ('' if N(r['amt']) == 0 else xr(N(r['tax']) / N(r['amt']), 3))
            if side == 1:
                if r['ref'] is None:
                    p = plist[r['party_i'] - 1] if r['party_i'] else None
                    r['ref_v'] = p['con1'] if (p and p['ncon'] == 1) else ''
                else:
                    r['ref_v'] = tx(r['ref'])
                r['rkey'] = keyof(r['ref_v'])
                ckr = self.ckr_of(r['rkey'])
                r['ckr'] = ckr
                r['ck'] = ckr if (ckr and self.ht[ckr - 1]['ok'] and self.ht[ckr - 1]['cus_i'] == r['party_i']) else 0
            else:
                if r['ded'] is not None:
                    r['ded_v'] = tx(r['ded'])
                else:
                    r['ded_v'] = '' if not r['data'] else ('是' if (self.gen and '专用' in r['kind']) else '否')
                r['ded_u'] = 1 if (r['use'] and self.gen and r['ded_v'] == '是') else 0
                r['dtax'] = '' if not r['data'] else (N(r['tax']) if r['ded_u'] else 0)
        for j, r in enumerate(out):
            r['first'] = 1 if (r['use'] and not any(o['no'] == r['no'] and o['use'] for o in out[:j])) else 0
        return out

    # ---------------------------------------------------------------- sums that need everything above
    def contract_sums(self):
        x = self.asof
        for h in self.ht:
            i = h['i']
            if not h['ok']:
                continue
            le = lambda d_: bool(d_) and d_ <= x
            h['settled'] = sum(j['amt_u'] for j in self.js if j['ck'] == i and le(j['rd']))
            h['pend'] = sum(j['pend_u'] for j in self.js if j['ck'] == i and le(j['rd']))
            h['recv'] = sum(z['recv'] for z in self.zj if z['ck'] == i and le(z['date_u']))
            h['bal'] = xr(h['ocu'] + h['settled'] - h['recv'])
            due_open = h['ocu'] if edate(self.open - DAY, h['term_u']) <= x else 0
            h['od'] = xr(max(0, due_open + sum(j['amt_u'] for j in self.js if j['ck'] == i and le(j['due'])) - h['recv']))
            h['inv'] = sum(v['total'] for v in self.xx if v['ck'] == i and v['use'] and v['date_u'] <= x)
            h['uninv'] = '不要票' if h['need_u'] == 0 else xr(h['oiu'] + h['settled'] - h['inv'])
            h['nact'] = sum(1 for a in self.hd if a['ck'] == i and a['ok'] and le(a['date_u']))
            h['rev'] = sum(j['net_u'] for j in self.js if j['ck'] == i and le(j['rd']))
            h['cost'] = xr(sum(c['amt_u'] for c in self.cb if c['ck'] == i and le(c['date_u']))
                           + sum(z['pl'] for z in self.zj if z['ck'] == i and le(z['date_u'])))
            h['comm'] = sum(t['amt_u'] for t in self.tc if t['ck'] == i and le(t['mu']))
            h['gp'] = xr(h['rev'] - h['cost'] - h['comm'])
            S, E = h['S'], h['E']
            h['state'] = ('未开始' if S > x else '已到期' if E < x else f'快到期（{(E - x).days}天）' if (E - x).days <= self.warn else '执行中')

    def settle_fifo(self):
        for j in self.js:
            if not j['ok']:
                continue
            h = self.ht[j['ck'] - 1]
            j['recv_v'] = xr(max(0, min(j['amt_u'], h['recv'] - h['ocu'] - j['cb'])))
            j['inv_v'] = '不要票' if j['need_u'] == 0 else xr(max(0, min(j['amt_u'], h['inv'] - h['oiu'] - j['cb'])))
            j['bal_v'] = xr(j['amt_u'] - j['recv_v'])

    def activity_costs(self):
        for a in self.hd:
            if a['ok']:
                a['cost'] = xr(sum(c['amt_u'] for c in self.cb if c['act_i'] == a['i']) + sum(z['pl'] for z in self.zj if z['act_i'] == a['i']))
            else:
                a['cost'] = ''

    def flow_sett(self):
        for f in self.lx:
            f['sett'] = '' if not f['ok'] else ('已结算' if any(j['ok'] and j['ck'] == f['ck'] and j['mi'] == f['mi'] for j in self.js)
                                                else '未结算')

    # ---------------------------------------------------------------- entry book: 委托方、供应商、账户 (as of 截止日期)
    def entry_party(self, side, p):
        if not p['name']:
            return None
        x, i = self.asof, p['i']
        le = lambda d_: bool(d_) and d_ <= x
        opd = p['open'] if edate(self.open - DAY, p['term_u']) <= x else 0
        if side == 1:
            got = sum(z['recv'] for z in self.zj if z['cus_i'] == i and le(z['date_u']))
            bill = sum(j['amt_u'] for j in self.js if j['cus_i'] == i and le(j['rd']))
            due = sum(j['amt_u'] for j in self.js if j['cus_i'] == i and le(j['due']))
            need = sum(j['amt_u'] for j in self.js if j['cus_i'] == i and j['need_u'] == 1 and le(j['rd']))
            inv = sum(v['total'] for v in self.xx if v['party_i'] == i and v['use'] and v['date_u'] <= x)
            pend = sum(j['pend_u'] for j in self.js if j['cus_i'] == i and le(j['rd']))
        else:
            got = sum(z['paid'] for z in self.zj if z['sup_i'] == i and le(z['date_u']))
            bill = sum(c['amt_u'] for c in self.cb if c['sup_i'] == i and le(c['date_u']))
            due = sum(c['amt_u'] for c in self.cb if c['sup_i'] == i and le(c['due']))
            need = (sum(c['amt_u'] for c in self.cb if c['sup_i'] == i and c['need_u'] == 1 and le(c['date_u']))
                    + sum(z['dneed'] for z in self.zj if z['sup_i'] == i and le(z['date_u'])))
            inv = sum(v['total'] for v in self.jx if v['party_i'] == i and v['use'] and v['date_u'] <= x)
            pend = None
        return dict(bal=xr(p['open'] + bill - got), od=xr(max(0, opd + due - got)), ninv=xr(p['inv0'] + need - inv), pend=pend)

    def entry_accounts(self):
        out = []
        for j, a in enumerate(self.acc, 1):
            if not a:
                out.append(None)
                continue
            v = (self.acc_open[j - 1] + sum(z['net'] for z in self.zj if z['acct_i'] == j and z['date_u'] and z['date_u'] <= self.asof)
                 - sum(z['net'] for z in self.zj if z['peer_u'] == j and z['date_u'] and z['date_u'] <= self.asof))
            out.append(xr(v))
        return out

    # ---------------------------------------------------------------- report book for one look of the 首页
    def view(self, year, month):
        base = self.asof
        Y = year if year else base.year
        M = month if month else (base.month if Y == base.year else 12)
        y0, m0 = D(Y, 1, 1), D(Y, M, 1)
        m1 = eom(m0)
        y0d, m0d = max(y0 - DAY, self.open - DAY), max(m0 - DAY, self.open - DAY)
        sel = Y * 12 + M
        ymi = Y * 12 + 1
        V = dict(Y=Y, M=M, y0=y0, m0=m0, m1=m1, y0d=y0d, m0d=m0d)
        le = lambda d_, x: bool(d_) and d_ <= x
        inw = lambda d_, a, b: bool(d_) and a <= d_ <= b
        iny = lambda mi: ymi <= mi <= sel
        # ---- 合同底稿
        htd = []
        for h in self.ht:
            i = h['i']
            q = dict(h=h, ok=h['ok'])
            if not h['ok']:
                htd.append(q)
                continue
            js = [j for j in self.js if j['ck'] == i]
            q['m_amt'] = sum(j['amt_u'] for j in js if j['mi'] == sel)
            q['m_rev'] = sum(j['net_u'] for j in js if j['mi'] == sel)
            q['y_amt'] = sum(j['amt_u'] for j in js if iny(j['mi']))
            q['y_rev'] = sum(j['net_u'] for j in js if iny(j['mi']))
            q['y_pend'] = sum(j['pend_u'] for j in js if iny(j['mi']))
            item = lambda it: (sum(c['amt_u'] for c in self.cb if c['ck'] == i and c['item_i'] == it and inw(c['date_u'], y0, m1))
                               + sum(z['pl'] for z in self.zj if z['ck'] == i and z['item_i'] == it and inw(z['date_u'], y0, m1)))
            q['y_pr'], q['y_act'], q['y_oth'] = item(1), item(2), item(3)
            q['y_comm'] = sum(t['amt_u'] for t in self.tc if t['ck'] == i and inw(t['mu'], y0, m1))
            q['y_gp'] = xr(q['y_rev'] - q['y_pr'] - q['y_act'] - q['y_oth'] - q['y_comm'])
            q['c_rev'] = sum(j['net_u'] for j in js if le(j['rd'], m1))
            q['c_cost'] = (sum(c['amt_u'] for c in self.cb if c['ck'] == i and le(c['date_u'], m1))
                           + sum(z['pl'] for z in self.zj if z['ck'] == i and le(z['date_u'], m1)))
            q['c_comm'] = sum(t['amt_u'] for t in self.tc if t['ck'] == i and le(t['mu'], m1))
            q['c_gp'] = xr(q['c_rev'] - q['c_cost'] - q['c_comm'])
            acts = [a for a in self.hd if a['ck'] == i and a['ok']]
            q['m_nact'] = sum(1 for a in acts if a['mi'] == sel)
            q['m_acost'] = sum(a['cost'] for a in acts if a['mi'] == sel)
            q['m_miss'] = sum(1 for a in acts if a['mi'] == sel and a['nmiss'] > 0)
            q['y_nact'] = sum(1 for a in acts if iny(a['mi']))
            q['y_acost'] = sum(a['cost'] for a in acts if iny(a['mi']))
            q['y_miss'] = sum(1 for a in acts if iny(a['mi']) and a['nmiss'] > 0)
            q['y_noact'] = sum(j['noact'] for j in js if iny(j['mi']))
            q['m_noact'] = sum(j['noact'] for j in js if j['mi'] == sel)
            q['recv_m1'] = sum(z['recv'] for z in self.zj if z['ck'] == i and le(z['date_u'], m1))
            q['inv_m1'] = sum(v['total'] for v in self.xx if v['ck'] == i and v['use'] and v['date_u'] <= m1)
            un = []
            for m in range(1, 13):
                mm, ms, me = Y * 12 + m, D(Y, m, 1), eom(D(Y, m, 1))
                if m > M or me < self.open:
                    un.append(0)
                    continue
                src = (sum(1 for f in self.lx if f['ck'] == i and f['mi'] == mm and f['ok'])
                       + sum(1 for a in self.hd if a['ck'] == i and a['mi'] == mm and a['fee_u'] > 0)
                       + sum(1 for f in self.fl if f['ck'] == i and f['mode_i'] == 3 and f['ok'] and f['eff_u'] <= me and f['until'] >= ms))
                done = any(j['ok'] for j in js if j['mi'] == mm)
                un.append(1 if (src > 0 and not done) else 0)
            q['un'] = un
            q['n_un'] = sum(un)
            q['utext'] = '、'.join(f'{m}月' for m, u in enumerate(un, 1) if u)
            q['act_xl'] = 1 if (abs(q['y_rev']) > 0.005 or abs(q['y_pr'] + q['y_act'] + q['y_oth']) > 0.005 or abs(q['y_comm']) > 0.005
                                or (h['S'] <= m1 and h['E'] >= y0)) else 0
            q['act_hg'] = 1 if (abs(q['y_amt']) > 0.005 or q['y_nact'] > 0) else 0
            q['act_un'] = 1 if q['n_un'] > 0 else 0
            q['act_cm'] = 1 if abs(q['y_comm']) > 0.005 else 0
            htd.append(q)
        V['htd'] = htd
        # ---- 委托方底稿 / 供应商底稿
        for side, plist, key_ in ((1, self.kh, 'khd'), (2, self.gy, 'gyd')):
            rows = []
            for p in plist:
                i = p['i']
                q = dict(name=p['name'], contact=p['contact'], type=p['type'])
                if not p['name']:
                    q.update(act=0, act_i=0, act_s=0, b_y0=0, b_m0=0, b_m1=0, m_bill=0, m_cash=0, nd=0, u0=0, u3=0, u6=0, u12=0, pend=0, n_y0=0,
                             n_m1=0, y_need=0, y_inv=0, s=[0] * 12, s_y=0, s_pend=0)
                    rows.append(q)
                    continue
                if side == 1:
                    bill = lambda x: sum(j['amt_u'] for j in self.js if j['cus_i'] == i and le(j['rd'], x))
                    cash = lambda x: sum(z['recv'] for z in self.zj if z['cus_i'] == i and le(z['date_u'], x))
                    dues = lambda x: sum(j['amt_u'] for j in self.js if j['cus_i'] == i and le(j['due'], x))
                    need = lambda x: sum(j['amt_u'] for j in self.js if j['cus_i'] == i and j['need_u'] == 1 and le(j['rd'], x))
                    inv = lambda x: sum(v['total'] for v in self.xx if v['party_i'] == i and v['use'] and v['date_u'] <= x)
                    ct = 1
                else:
                    bill = lambda x: sum(c['amt_u'] for c in self.cb if c['sup_i'] == i and le(c['date_u'], x))
                    cash = lambda x: sum(z['paid'] for z in self.zj if z['sup_i'] == i and le(z['date_u'], x))
                    dues = lambda x: sum(c['amt_u'] for c in self.cb if c['sup_i'] == i and le(c['due'], x))
                    need = lambda x: (sum(c['amt_u'] for c in self.cb if c['sup_i'] == i and c['need_u'] == 1 and le(c['date_u'], x))
                                      + sum(z['dneed'] for z in self.zj if z['sup_i'] == i and le(z['date_u'], x)))
                    inv = lambda x: sum(v['total'] for v in self.jx if v['party_i'] == i and v['use'] and v['date_u'] <= x)
                    ct = 2
                q['b_y0'] = xr(p['open'] + bill(y0d) - cash(y0d))
                q['b_m0'] = xr(p['open'] + bill(m0d) - cash(m0d))
                q['b_m1'] = xr(p['open'] + bill(m1) - cash(m1))
                q['m_bill'] = xr(bill(m1) - bill(m0d))
                q['m_cash'] = xr(cash(m1) - cash(m0d))
                q['y_bill'] = xr(bill(m1) - bill(y0d))
                q['y_cash'] = xr(cash(m1) - cash(y0d))
                c1 = cash(m1)
                for tag, x in (('0', m1), ('3', edate(m1, -3)), ('6', edate(m1, -6)), ('12', edate(m1, -12))):
                    opd = p['open'] if edate(self.open - DAY, p['term_u']) <= x else 0
                    q['u' + tag] = xr(max(0, opd + dues(x) - c1))
                q['nd'] = xr(max(0, q['b_m1'] - q['u0']))
                q['n_y0'] = xr(p['inv0'] + need(y0d) - inv(y0d))
                q['n_m1'] = xr(p['inv0'] + need(m1) - inv(m1))
                q['y_need'] = xr(need(m1) - need(y0d))
                q['y_inv'] = xr(inv(m1) - inv(y0d))
                ds = [z['date_u'] for z in self.zj if z[('cus_i' if side == 1 else 'sup_i')] == i and z['ct'] == ct and le(z['date_u'], m1)]
                q['last'] = max(ds) if ds else ''
                if side == 1:
                    q['pend'] = sum(j['pend_u'] for j in self.js if j['cus_i'] == i and le(j['rd'], m1))
                    q['s'] = [sum(j['amt_u'] for j in self.js if j['cus_i'] == i and j['mi'] == Y * 12 + m) for m in range(1, 13)]
                    q['s_y'] = sum(q['s'])
                    q['s_pend'] = sum(j['pend_u'] for j in self.js if j['cus_i'] == i and Y * 12 + 1 <= j['mi'] <= Y * 12 + 12)
                    q['act_s'] = 1 if (abs(q['s_y']) > 0.005 or abs(q['s_pend']) > 0.005) else 0
                q['act'] = 1 if any(abs(q[k]) > 0.005 for k in ('b_m0', 'm_bill', 'm_cash', 'b_m1')) else 0
                q['act_i'] = 1 if any(abs(q[k]) > 0.005 for k in ('n_y0', 'y_need', 'y_inv', 'n_m1')) else 0
                rows.append(q)
            V[key_] = rows
        # ---- 月度底稿
        yd = []
        for n_ in range(13):
            if n_ == 0:
                a, b = self.open, y0 - DAY
            else:
                a, b = max(self.open, D(Y, n_, 1)), eom(D(Y, n_, 1))
            w = lambda d_: inw(d_, a, b)
            q = {}
            q['rev'] = sum(j['net_u'] for j in self.js if w(j['rd']))
            q['rev_c'] = sum(j['conf_u'] for j in self.js if w(j['rd']))
            q['rev_p'] = q['rev'] - q['rev_c']
            q['amt'] = sum(j['amt_u'] for j in self.js if w(j['rd']))
            q['vat'] = sum(j['tax_u'] for j in self.js if w(j['rd']))
            item = lambda it: (sum(c['amt_u'] for c in self.cb if c['item_i'] == it and w(c['date_u']))
                               + sum(z['pl'] for z in self.zj if z['item_i'] == it and w(z['date_u'])))
            zitem = lambda it: sum(z['pl'] for z in self.zj if z['item_i'] == it and w(z['date_u']))
            wage = lambda ln: sum(g['cost'] for g in self.gz if g['line_i'] == ln and w(g['mu']))
            q['c_pr'], q['c_act'], q['c_oth'] = item(1), item(2), item(3)
            q['c_wage'] = wage(1)
            q['c_comm'] = sum(t['amt_u'] for t in self.tc if w(t['mu']))
            q['ded'] = sum(v['dtax'] for v in self.jx if v['data'] and isinstance(v['date_u'], D) and w(v['date_u']))
            q['cogs'] = q['c_pr'] + q['c_act'] + q['c_oth'] + q['c_wage'] + q['c_comm'] - q['ded']
            q['gross'] = q['rev'] - q['cogs']
            q['oi'] = -zitem(10)
            q['w_sell'], q['w_admin'] = wage(2), wage(3)
            q['e_sell'] = item(4) + q['w_sell']
            q['e_admin'] = item(5) + q['w_admin']
            q['e_fin'] = item(6)
            q['sur'] = (q['vat'] - q['ded']) * self.sur
            q['e_tax'] = item(7) + q['sur']
            q['op'] = q['gross'] + q['oi'] - q['e_sell'] - q['e_admin'] - q['e_fin'] - q['e_tax']
            q['nin'] = -zitem(11)
            q['nout'] = item(8)
            q['pbt'] = q['op'] + q['nin'] - q['nout']
            q['e_it'] = item(9)
            q['net'] = q['pbt'] - q['e_it']
            q['n_set'] = sum(1 for j in self.js if j['ok'] and w(j['rd']))
            q['recv'] = sum(z['recv'] for z in self.zj if w(z['date_u']))
            q['paid'] = sum(z['paid'] for z in self.zj if w(z['date_u']))
            q['cash_in'] = sum(z['net'] for z in self.zj if z['net'] > 0 and z['ct'] != 10 and w(z['date_u']))
            q['cash_out'] = -sum(z['net'] for z in self.zj if z['net'] < 0 and z['ct'] != 10 and w(z['date_u']))
            q['n_act'] = sum(1 for h in self.hd if h['ok'] and w(h['date_u']))
            yd.append(q)
        V['yd'] = yd
        ysum = lambda k: sum(yd[m][k] for m in range(1, M + 1))
        V['ysum'] = ysum
        # ---- 结算底稿
        jd = []
        for j in self.js:
            q = dict(j=j, ok=j['ok'])
            if j['ok']:
                hq = htd[j['ck'] - 1]
                h = self.ht[j['ck'] - 1]
                q['recv'] = xr(max(0, min(j['amt_u'], hq['recv_m1'] - h['ocu'] - j['cb'])))
                q['inv'] = 0 if j['need_u'] == 0 else xr(max(0, min(j['amt_u'], hq['inv_m1'] - h['oiu'] - j['cb'])))
            else:
                q['recv'] = q['inv'] = 0
            q['act_m'] = 1 if (j['ok'] and j['mi'] == sel) else 0
            q['act_na'] = 1 if (j['noact'] and iny(j['mi'])) else 0
            jd.append(q)
        V['jd'] = jd
        V['hdd'] = [a for a in self.hd if a['ok'] and a['nmiss'] > 0 and iny(a['mi'])]
        # ---- 员工底稿
        ygd = []
        for e in self.emp:
            i = e['i']
            q = dict(e=e)
            pay = [g for g in self.gz if g['emp_i'] == i and g['ok']]
            q['g'] = [sum(N(g['gross']) for g in pay if g['mi'] == Y * 12 + m) for m in range(1, 13)]
            yr = [g for g in pay if iny(g['mi'])]
            q['y_gross'] = sum(N(g['gross']) for g in yr)
            q['y_comm'] = sum(N(g['comm']) for g in yr)
            q['y_net'] = sum(N(g['net']) for g in yr)
            q['y_socc'] = sum(N(g.get('soc_c')) for g in yr)
            q['y_tax'] = sum(N(g.get('tax')) for g in yr)
            q['y_out'] = sum(t['amt_u'] for t in self.tc if t['emp_i'] == i and t['inpay'] == 0 and iny(t['mi']))
            mm = [g for g in pay if g['mi'] == sel]
            for k, src in (('m_base', 'base_v'), ('m_perf', 'perf'), ('m_allow', 'allow'), ('m_comm', 'comm'), ('m_gross', 'gross'),
                           ('m_socp', 'soc_p'), ('m_tax', 'tax'), ('m_net', 'net'), ('m_socc', 'soc_c')):
                q[k] = sum(N(g.get(src)) for g in mm)
            q['act_m'] = 1 if (e['name'] and mm) else 0
            q['act_y'] = 1 if (e['name'] and (any(Y * 12 + 1 <= g['mi'] <= Y * 12 + 12 for g in pay) or abs(q['y_out']) > 0.005)) else 0
            ygd.append(q)
        V['ygd'] = ygd
        # ---- 产品底稿
        cpd = []
        for p in self.prod:
            i = p['i']
            q = dict(p=p)
            q['f'] = [sum(f['fee_u'] for f in self.lx if f['pi'] == i and f['mi'] == Y * 12 + m) for m in range(1, 13)]
            yr = [f for f in self.lx if f['pi'] == i and f['ok'] and Y * 12 + 1 <= f['mi'] <= Y * 12 + 12]
            q['y_qty'] = sum(N(f.get('qty')) for f in yr)
            q['y_amt'] = sum(N(f.get('amt')) for f in yr)
            q['y_fee'] = sum(q['f'])
            q['act'] = 1 if (p['name'] and (abs(q['y_fee']) > 0.005 or abs(q['y_qty']) > 0.005 or abs(q['y_amt']) > 0.005)) else 0
            cpd.append(q)
        V['cpd'] = cpd
        # ---- 资金汇总
        zb = []
        for jj, a in enumerate(self.acc, 1):
            if not a:
                zb.append(None)
                continue
            bal = lambda x: xr(self.acc_open[jj - 1] + sum(z['net'] for z in self.zj if z['acct_i'] == jj and le(z['date_u'], x))
                               - sum(z['net'] for z in self.zj if z['peer_u'] == jj and le(z['date_u'], x)))
            w = lambda d_: inw(d_, m0d + DAY, m1)
            mine = [z for z in self.zj if z['acct_i'] == jj and w(z['date_u'])]
            into = [z for z in self.zj if z['peer_u'] == jj and w(z['date_u'])]
            c = bal(m0d)
            d_ = sum(z['net'] for z in mine if not z['peer_u'] and z['net'] > 0)
            e_ = -sum(z['net'] for z in mine if not z['peer_u'] and z['net'] < 0)
            f_ = sum(z['net'] for z in mine if z['peer_u'] and z['net'] > 0) - sum(z['net'] for z in into if z['net'] < 0)
            g_ = -sum(z['net'] for z in mine if z['peer_u'] and z['net'] < 0) + sum(z['net'] for z in into if z['net'] > 0)
            zb.append(dict(name=a, type=ACC_TYPES[self.acc_type[jj - 1] - 1] if self.acc_type[jj - 1] else '', tcode=self.acc_type[jj - 1],
                           c=c, d=d_, e=e_, f=f_, g=g_, h=xr(c + d_ - e_ + f_ - g_), y0=bal(y0d)))
        V['zb'] = zb
        cats = []
        w = lambda d_: inw(d_, m0d + DAY, m1)
        for jj, cname in enumerate(self.cat_names, 1):
            if not cname:
                continue
            sel_ = [z for z in self.zj if z['cat_i'] == jj and z['ok'] and w(z['date_u'])]
            if not sel_:
                continue
            cats.append(dict(name=cname, type=tx(self.cats[jj - 1][1]), inc=sum(z['net'] for z in sel_ if z['net'] > 0 and not z['peer_u']),
                             out=-sum(z['net'] for z in sel_ if z['net'] < 0 and not z['peer_u']), n=len(sel_)))
        V['cats'] = cats
        months = []
        for m in range(1, 13):
            a, b = D(Y, m, 1), eom(D(Y, m, 1))
            ins = [z for z in self.zj if inw(z['date_u'], a, b) and not z['peer_u']]
            q = dict(inc=sum(z['net'] for z in ins if z['net'] > 0), out=-sum(z['net'] for z in ins if z['net'] < 0))
            q['bal'] = '' if b < self.open else xr(sum(self.acc_open) + sum(z['net'] for z in self.zj if not z['peer_u'] and le(z['date_u'], b)))
            months.append(q)
        V['zb_months'] = months
        # ---- 资产负债表
        V['bs'] = {'月末': self.bs(V, m1, True), '年初': self.bs(V, y0d, False)}
        return V

    def bs(self, V, d, month_end):
        zbk = 'h' if month_end else 'y0'
        accs = [a for a in V['zb'] if a]
        le = lambda d_: bool(d_) and d_ <= d
        kh = [q['b_m1' if month_end else 'b_y0'] for q in V['khd'] if q['name']]
        gy = [q['b_m1' if month_end else 'b_y0'] for q in V['gyd'] if q['name']]
        wl = lambda it: sum(z['wl'] for z in self.zj if z['item_i'] == it and le(z['date_u']))
        tbd = sum(z['tbd'] for z in self.zj if le(z['date_u']))
        yd = V['yd']
        sur = yd[0]['sur'] + (sum(yd[m]['sur'] for m in range(1, V['M'] + 1)) if month_end else 0)
        S = T.SETTINGS
        b = {}
        b['货币资金'] = sum(a[zbk] for a in accs if a['tcode'] != 2) + sum(a[zbk] for a in accs if a['tcode'] == 2 and a[zbk] > 0)
        b['应收账款'] = sum(v for v in kh if v > 0)
        b['预付账款'] = -sum(v for v in gy if v < 0)
        b['其他应收款'] = N(S.get('or0')) - wl(12)
        b['其他应收款（待查）'] = max(0, tbd)
        b['短期借款'] = N(S.get('loan0')) + wl(14)
        b['应付账款'] = sum(v for v in gy if v > 0)
        b['预收账款'] = -sum(v for v in kh if v < 0)
        b['应付职工薪酬'] = (N(S.get('wage0')) + sum(N(g['net']) for g in self.gz if g['ok'] and le(g['mu']))
                             + sum(t['amt_u'] for t in self.tc if t['inpay'] == 0 and le(t['mu'])) - sum(z['wage'] for z in self.zj if le(z['date_u'])))
        b['应交税费（增值税及附加）'] = (N(S.get('tax0')) + sum(j['tax_u'] for j in self.js if le(j['rd']))
                                       - sum(v['dtax'] for v in self.jx if v['data'] and isinstance(v['date_u'], D) and le(v['date_u'])) + sur
                                       - sum(z['taxp'] for z in self.zj if le(z['date_u'])))
        b['其他应付款（代扣代缴社保公积金个税）'] = (N(S.get('wh0')) + sum(g['wh'] for g in self.gz if le(g['mu']))
                                                 - sum(z['whp'] for z in self.zj if le(z['date_u'])))
        b['其他应付款'] = N(S.get('op0')) + wl(13)
        b['其他应付款（老板私户垫付）'] = -sum(a[zbk] for a in accs if a['tcode'] == 2 and a[zbk] < 0)
        b['其他应付款（待查）'] = max(0, -tbd)
        b['实收资本'] = N(S.get('cap0')) + wl(15)
        open_re = xr(sum(self.acc_open) + sum(p['open'] for p in self.kh) - sum(p['open'] for p in self.gy) + N(S.get('or0')) - N(S.get('op0'))
                     - N(S.get('loan0')) - N(S.get('wage0')) - N(S.get('wh0')) - N(S.get('tax0')) - N(S.get('cap0')))
        b['未分配利润'] = open_re + yd[0]['net'] + (sum(yd[m]['net'] for m in range(1, V['M'] + 1)) if month_end else 0)
        b['资产合计'] = sum(b[k] for k in ('货币资金', '应收账款', '预付账款', '其他应收款', '其他应收款（待查）'))
        b['负债合计'] = sum(b[k] for k in ('短期借款', '应付账款', '预收账款', '应付职工薪酬', '应交税费（增值税及附加）',
                                           '其他应付款（代扣代缴社保公积金个税）', '其他应付款', '其他应付款（老板私户垫付）', '其他应付款（待查）'))
        b['所有者权益合计'] = b['实收资本'] + b['未分配利润']
        b['负债和所有者权益合计'] = b['负债合计'] + b['所有者权益合计']
        b['核对（资产－负债－权益，应为 0）'] = xr(b['资产合计'] - b['负债和所有者权益合计'])
        return b

    # ---------------------------------------------------------------- 对账单 lines
    def statement(self, V, kind, pick, d0, d1):
        kh = kind == 'kh'
        rows = V['khd'] if kh else V['gyd']
        names = [q['name'] for q in rows]
        if tx(pick):
            sel = first_pos(names, tx(pick))
        else:
            act = [k for k, q in enumerate(rows, 1) if q['act']]
            sel = act[0] if act else (next((k for k, q in enumerate(rows, 1) if q['name']), 0))
        a = d0 if d0 else max(V['y0'], self.open)
        b = d1 if d1 else V['m1']
        out = dict(sel=sel, d0=a, d1=b, name=names[sel - 1] if sel else '')
        if not sel:
            return out
        p = (self.kh if kh else self.gy)[sel - 1]
        lines = []
        if kh:
            docs = [(serial(j['rd']) * 100000 + j['i'], 1, j) for j in self.js if j['ok'] and j['cus_i'] == sel and a <= j['rd'] <= b]
            money = [(serial(z['date_u']) * 100000 + 50000 + z['i'], 2, z) for z in self.zj
                     if z['ok'] and z['ct'] == 1 and z['cus_i'] == sel and a <= z['date_u'] <= b]
            before = (sum(j['amt_u'] for j in self.js if j['cus_i'] == sel and j['rd'] and j['rd'] < a)
                      - sum(z['recv'] for z in self.zj if z['cus_i'] == sel and z['date_u'] and z['date_u'] < a))
        else:
            docs = [(serial(c['date_u']) * 100000 + c['i'], 1, c) for c in self.cb if c['ok'] and c['sup_i'] == sel and a <= c['date_u'] <= b]
            money = [(serial(z['date_u']) * 100000 + 50000 + z['i'], 2, z) for z in self.zj
                     if z['ok'] and z['ct'] == 2 and z['sup_i'] == sel and a <= z['date_u'] <= b]
            before = (sum(c['amt_u'] for c in self.cb if c['sup_i'] == sel and c['date_u'] and c['date_u'] < a)
                      - sum(z['paid'] for z in self.zj if z['sup_i'] == sel and z['date_u'] and z['date_u'] < a))
        out['open'] = xr(p['open'] + before)
        bal = out['open']
        for key, src, r in sorted(docs + money):
            if src == 1:
                inc, dec = (r['amt_u'], 0)
            else:
                inc, dec = 0, (r['recv'] if kh else r['paid'])
            bal = xr(bal + inc - dec)
            lines.append(dict(key=key, src=src, r=r, inc=inc, dec=dec, bal=bal, date=D(1899, 12, 30) + dt.timedelta(days=key // 100000)))
        out['lines'] = lines
        out['trade'] = sum(l_['inc'] for l_ in lines)
        out['cash'] = sum(l_['dec'] for l_ in lines)
        out['close'] = xr(out['open'] + out['trade'] - out['cash'])
        return out
