"""Independent Python model of the A101 books (test101.py compares every auto column and report figure with it)."""
import calendar
import datetime as dt
from decimal import Decimal, ROUND_HALF_UP, ROUND_HALF_EVEN
from layout101 import *
import tdata101 as T

D = dt.date
EPOCH = D(1899, 12, 30)
LOW = 0.00005


# ============================================================================= Excel-like helpers
def xr(x, n=2):
    """Excel / LibreOffice ROUND: the value is first taken to 15 significant digits (so 595.9749999999999 counts as 595.975),
    then rounded half away from zero"""
    if x < 0:
        return -xr(-x, n)
    if x == 0:
        return 0.0
    d = Decimal(repr(x))
    d = d.quantize(Decimal(1).scaleb(d.adjusted() - 14), rounding=ROUND_HALF_EVEN)
    return float(d.quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def isnum(v):
    return isinstance(v, (int, float, D)) and not isinstance(v, bool)


def N(v):
    if isinstance(v, D):
        return ser(v)
    return v if isnum(v) else 0


def tx(v):
    return '' if v is None else str(v).strip()


def ser(d):
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - EPOCH).days


def day(n):
    return EPOCH + dt.timedelta(days=int(n))


def eom(y, m):
    return D(y, m, calendar.monthrange(y, m)[1])


def mi(x):
    d = day(x)
    return d.year * 12 + d.month - (1 if d < eom(d.year, d.month) else 0)


def pct(v):
    return (v / 100 if v > 1 else v) if isnum(v) and not isinstance(v, D) else 0


def rate_of(v):
    """the formula rate_of(): "" when empty or not a number"""
    if tx(v) == '':
        return ''
    if isnum(v):
        x = float(v)
    else:
        s = tx(v)
        try:
            x = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return ''
    return x / 100 if x >= 1 else x


def first_pos(lst, v):
    """MATCH(exact) of the trimmed text v in lst (1-based; 0 when blank or missing)"""
    t = tx(v)
    if t == '':
        return 0
    for i, x in enumerate(lst, 1):
        if tx(x).lower() == t.lower() and tx(x) != '':
            return i
    return 0


def kgw(u):
    t = tx(u)
    return 0.5 if t == '斤' else 1 if t in ('公斤', '千克', 'kg', 'KG') else 1000 if t == '吨' else 0


def red(t):
    t = tx(t)
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def numv(v):
    """num(): numbers as they are, text with , and ¥ taken out, else 0"""
    if isnum(v) and not isinstance(v, D):
        return v
    try:
        return float(tx(v).replace(',', '').replace('¥', ''))
    except ValueError:
        return 0


def datev(v):
    if isinstance(v, (dt.datetime, D)):
        return ser(v)
    if isnum(v):
        return int(v)
    s = tx(v).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-')
    s = s.split(' ')[0]
    try:
        y, m, d = (int(x) for x in s.split('-'))
        return ser(D(y, m, d))
    except Exception:
        return ''


# ============================================================================= the model
class Model:
    def __init__(self, clean=False, small=False):
        from presets101 import CATS as PRE_CATS, ACCOUNTS as PRE_ACC
        self.R = T.rows(clean)
        S = T.SETTINGS
        self.open = ser(S['open'])
        self.asof = ser(S['asof'])
        self.small = small
        self.gen = 0 if small or tx(S['ttype']) == '小规模纳税人' else 1
        self.rate, self.zsl, self.kcl = S['rate'], S['zsl'], S['kcl']
        self.term_c, self.term_s, self.life, self.salv = S['term_c'], S['term_s'], S['life'], S['salv']
        self.tax0, self.orec0, self.opay0, self.loan0, self.cap0 = (N(S[k]) for k in ('tax0', 'orec0', 'opay0', 'loan0', 'cap0'))
        self.wh = [n for n, _ in T.WAREHOUSES] + [''] * (WH1 - WH0 + 1 - len(T.WAREHOUSES))
        self.acc = [a[0] for a in PRE_ACC] + [''] * (ACC1 - ACC0 + 1 - len(PRE_ACC))
        self.acc_type = [a[1] for a in PRE_ACC] + [''] * (ACC1 - ACC0 + 1 - len(PRE_ACC))
        self.acc_open = [N(T.ACC_OPEN.get(a, 0)) for a in self.acc]
        cats = [c[:4] for c in PRE_CATS] + [c[:4] for c in self.R['cats']]
        self.cats = [c[0] for c in cats]
        self.cat_type = [c[1] for c in cats]
        self.cat_ct, self.cat_item = [], []
        for name, typ, item, _ in cats:
            u = CAT_TYPES.index(typ) + 1 if typ in CAT_TYPES else 0
            code_ = ITEMS.get(tx(item), 0)
            used = (code_ if code_ in ITEM_OK[u] else ITEM_DEFAULT[u]) if u in ITEM_OK else 0
            self.cat_ct.append(u)
            self.cat_item.append(used)
        self.products()
        self.parties()
        self.purchases()
        self.sales()
        self.adjusts()
        self.cash()
        self.assets()
        self.invoices()
        self.ledger()

    # ------------------------------------------------------------------ lists
    def wh_idx(self, v):
        if tx(v) == '':
            return 1 if self.wh[0] else 0
        return first_pos(self.wh, v)

    def products(self):
        self.sp = []
        for pr in self.R['products']:
            p = dict(zip(SP_INPUT, pr[:16]))
            p['name_t'] = tx(p['name'])
            p['unit_t'], p['u2_t'], p['u3_t'] = tx(p['unit']), tx(p['u2']), tx(p['u3'])
            p['f2u'] = p['f2'] if p['u2_t'] and isnum(p['f2']) and p['f2'] > 0 else 0
            p['f3u'] = p['f3'] if p['u3_t'] and isnum(p['f3']) and p['f3'] > 0 else 0
            p['kgb'] = kgw(p['unit'])
            r_ = rate_of(p['rate'])
            p['rate_u'] = (self.rate if self.gen else self.zsl) if tx(p['rate']) == '' else (r_ if isnum(r_) else 0)
            p['wh0_i'] = self.wh_idx(p['wh0'])
            p['q0n'] = N(p['q0']) if p['name_t'] else 0
            p['v0n'] = N(p['v0']) if p['name_t'] else 0
            p['pr_u'] = p['price'] if isnum(p['price']) and p['name_t'] else None
            self.sp.append(p)
        self.sp_names = [p['name_t'] for p in self.sp]

    def fac(self, pi, u):
        if pi == 0:
            return 0
        p = self.sp[pi - 1]
        t = tx(u)
        if t == '' or t == p['unit_t']:
            return 1
        if t == p['u2_t'] and p['f2u'] > 0:
            return p['f2u']
        if t == p['u3_t'] and p['f3u'] > 0:
            return p['f3u']
        if kgw(u) > 0 and p['kgb'] > 0:
            return kgw(u) / p['kgb']
        return 0

    def parties(self):
        self.kh, self.gy = [], []
        for side, lst, out in ((1, self.R['customers'], self.kh), (2, self.R['suppliers'], self.gy)):
            for pt in lst:
                p = dict(zip(PT_INPUT, pt[:10]))
                p['name_t'] = tx(p['name'])
                p['nm_u'] = (tx(p['inv_name']) or p['name_t']) if p['name_t'] else ''
                if side == 1:
                    p['need_u'] = 1 if tx(p['need']) == '是' else 0
                else:
                    p['need_u'] = tx(p['need']) or '无票'
                dflt = self.term_c if side == 1 else self.term_s
                p['term_u'] = p['term'] if isnum(p['term']) and p['term'] >= 0 else dflt
                p['openn'] = N(p['open']) if p['name_t'] else 0
                p['inv0n'] = N(p['inv0']) if p['name_t'] else 0
                out.append(p)
        self.kh_names = [p['name_t'] for p in self.kh]
        self.gy_names = [p['name_t'] for p in self.gy]

    # ------------------------------------------------------------------ 采购入库
    def purchases(self):
        self.cg = []
        for i, row in enumerate(self.R['cg'], 1):
            c = dict(row)
            c['i'] = i
            c['date_u'] = ser(row['date']) if isinstance(row['date'], D) else 0
            c['sup_i'] = first_pos(self.gy_names, row.get('sup'))
            c['wh_i'] = self.wh_idx(row.get('wh'))
            c['prod_i'] = first_pos(self.sp_names, row.get('prod'))
            c['fac'] = self.fac(c['prod_i'], row.get('unit'))
            if 'qty' in row:
                c['qty_u'] = row['qty']
            elif isnum(row.get('wq')):
                c['qty_u'] = xr(row['wq'] * (1 - pct(row.get('dw')) - pct(row.get('di'))), 3)
            else:
                c['qty_u'] = None
            if 'amt' in row:
                c['amt_v'] = row['amt']
            elif isnum(c['qty_u']) and isnum(row.get('price')):
                c['amt_v'] = xr(c['qty_u'] * row['price'], 2)
            else:
                c['amt_v'] = None
            c['kind_v'] = row['kind'] if 'kind' in row else (self.gy[c['sup_i'] - 1]['need_u'] if c['sup_i'] else '')
            c['kc'] = KINDS.index(tx(c['kind_v'])) + 1 if tx(c['kind_v']) in KINDS else 0
            if 'rate' in row:
                c['rate_v'] = row['rate']
            elif c['kc'] == 1:
                c['rate_v'] = self.sp[c['prod_i'] - 1]['rate_u'] if c['prod_i'] else self.rate
            elif c['kc'] == 2:
                c['rate_v'] = self.kcl
            else:
                c['rate_v'] = ''
            c['rate_u'] = rate_of(c['rate_v'])
            amt = N(c['amt_v'])
            fee = N(row.get('fee'))
            c['amt_u'], c['fee_u'] = amt, fee
            if not self.gen:
                net = amt
            elif c['kc'] == 1:
                net = xr(amt / (1 + N(c['rate_u'])), 2)
            elif c['kc'] == 2:
                net = xr(amt - xr(amt * N(c['rate_u']), 2), 2)
            else:
                net = amt
            c['net'] = net
            c['bq'] = xr(c['qty_u'] * c['fac'], 4) if c['prod_i'] and isnum(c['qty_u']) and c['fac'] > 0 else None
            c['ok'] = 1 if c['date_u'] >= self.open and not red(row.get('hint')) else 0
            ft = tx(row.get('fee_to'))
            c['fpi'] = c['sup_i'] if ft == '' else first_pos(self.gy_names, ft)
            c['fpu'] = c['fpi'] or c['sup_i']
            c['own'] = (amt + (fee if c['fpu'] == c['sup_i'] else 0)) if c['ok'] else 0
            c['oth'] = fee if c['ok'] and c['fpu'] != c['sup_i'] else 0
            c['mv'] = 1 if c['ok'] and c['prod_i'] and N(c['bq']) != 0 else 0
            c['key'] = c['date_u'] * KEYMUL + ORDMUL + i if c['mv'] else None
            c['need'] = 1 if c['ok'] and 1 <= c['kc'] <= 3 else 0
            c['cost'] = xr(net + fee, 2) if c['ok'] else None
            c['tax'] = xr(amt - net, 2) if c['ok'] else None
            c['uc'] = xr(c['cost'] / c['bq'], 4) if c['ok'] and N(c['bq']) != 0 else None
            self.cg.append(c)

    # ------------------------------------------------------------------ 销售出库
    def sales(self):
        self.xs = []
        for i, row in enumerate(self.R['xs'], 1):
            c = dict(row)
            c['i'] = i
            c['date_u'] = ser(row['date']) if isinstance(row['date'], D) else 0
            c['cus_i'] = first_pos(self.kh_names, row.get('cus'))
            c['wh_i'] = self.wh_idx(row.get('wh'))
            c['prod_i'] = first_pos(self.sp_names, row.get('prod'))
            c['fac'] = self.fac(c['prod_i'], row.get('unit'))
            if 'price' in row:
                c['price_v'] = row['price']
            elif c['prod_i'] and c['fac'] > 0 and self.sp[c['prod_i'] - 1]['pr_u'] is not None:
                c['price_v'] = xr(self.sp[c['prod_i'] - 1]['pr_u'] * c['fac'], 4)
            else:
                c['price_v'] = None
            q = row.get('qty')
            if 'amt' in row:
                c['amt_v'] = row['amt']
            elif isnum(q) and isnum(c['price_v']):
                c['amt_v'] = xr(q * c['price_v'], 2)
            else:
                c['amt_v'] = None
            used = tx(row.get('cus')) != '' or tx(row.get('prod')) != ''
            if 'rate' in row:
                c['rate_v'] = row['rate']
            elif used:
                c['rate_v'] = self.zsl if not self.gen else (self.sp[c['prod_i'] - 1]['rate_u'] if c['prod_i'] else self.rate)
            else:
                c['rate_v'] = ''
            c['rate_u'] = rate_of(c['rate_v'])
            nd = tx(row.get('need'))
            c['need_u'] = 1 if nd == '是' else 0 if nd == '否' else (self.kh[c['cus_i'] - 1]['need_u'] if c['cus_i'] else 0)
            c['amt_u'] = N(c['amt_v'])
            c['bq'] = xr(q * c['fac'], 4) if c['prod_i'] and isnum(q) and c['fac'] > 0 else None
            c['ok'] = 1 if c['date_u'] >= self.open and not red(row.get('hint')) else 0
            c['mv'] = 1 if c['ok'] and c['prod_i'] and N(c['bq']) != 0 else 0
            c['key'] = c['date_u'] * KEYMUL + 3 * ORDMUL + i if c['mv'] else None
            c['net'] = xr(c['amt_u'] / (1 + N(c['rate_u'])), 2) if c['ok'] else None
            c['tax'] = xr(c['amt_u'] - c['net'], 2) if c['ok'] else None
            self.xs.append(c)

    # ------------------------------------------------------------------ 库存调整
    def adjusts(self):
        self.tz = []
        for i, row in enumerate(self.R['tz'], 1):
            c = dict(row)
            c['i'] = i
            c['date_u'] = ser(row['date']) if isinstance(row['date'], D) else 0
            c['tc'] = TZ_TYPES.index(tx(row.get('typ'))) + 1 if tx(row.get('typ')) in TZ_TYPES else 0
            c['wh_i'] = self.wh_idx(row.get('wh'))
            c['wh2_i'] = first_pos(self.wh, row.get('wh2'))
            c['prod_i'] = first_pos(self.sp_names, row.get('prod'))
            c['fac'] = self.fac(c['prod_i'], row.get('unit'))
            q = row.get('qty')
            c['bq'] = xr(q * c['fac'], 4) if c['prod_i'] and isnum(q) and c['fac'] > 0 else None
            c['ok'] = 1 if c['date_u'] >= self.open and not red(row.get('hint')) else 0
            ok, tc, bq = c['ok'], c['tc'], c['bq']
            c['dqn'] = (-bq if tc in (2, 3, 5) else bq if tc == 4 else 0) if ok else 0
            c['q2'] = bq if ok and tc == 3 else 0
            c['cq'] = bq if ok and tc == 1 else 0
            c['isck'] = 1 if ok and tc == 1 else 0
            c['key'] = c['date_u'] * KEYMUL + TZ_ORDER[tc] * ORDMUL + i if ok else None
            c['amt_u'] = row['amt'] if tc == 4 and isnum(row.get('amt')) else None
            self.tz.append(c)
        for c in self.tz:                       # 盘点: book quantity of that warehouse just before the row
            if not c['isck']:
                c['book'] = c['diff'] = None
                continue
            p, w, k = c['prod_i'], c['wh_i'], c['key']
            prev = [x['key'] for x in self.tz if x['isck'] and x['prod_i'] == p and x['wh_i'] == w and x['key'] < k]
            kp = max(prev) if prev else 0
            c['kp'] = kp
            if kp > 0:
                base = sum(x['cq'] for x in self.tz if x['key'] == kp)
            else:
                sp = self.sp[p - 1]
                base = sp['q0n'] if sp['wh0_i'] == w else 0
            inb = lambda x: x['key'] is not None and kp < x['key'] < k
            mv = (sum(x['bq'] for x in self.cg if x['prod_i'] == p and x['wh_i'] == w and inb(x))
                  - sum(x['bq'] for x in self.xs if x['prod_i'] == p and x['wh_i'] == w and inb(x))
                  + sum(x['dqn'] for x in self.tz if x['prod_i'] == p and x['wh_i'] == w and inb(x))
                  + sum(x['q2'] for x in self.tz if x['prod_i'] == p and x['wh2_i'] == w and inb(x)))
            c['book'] = xr(base + mv, 4)
            c['diff'] = xr(c['cq'] - c['book'], 4)
        for c in self.tz:
            ok, tc, bq = c['ok'], c['tc'], c['bq']
            c['dqw'] = (c['dqn'] + (c['diff'] if c['isck'] else 0)) if ok else 0
            c['dq'] = (c['diff'] if tc == 1 else -bq if tc in (2, 5) else bq if tc == 4 else 0) if ok else 0

    # ------------------------------------------------------------------ 资金台帐
    def cash(self):
        self.zj = []
        for j, row in enumerate(self.R['zj'], 1):
            c = dict(row)
            c['j'] = j
            c['date_u'] = ser(row['date']) if isinstance(row['date'], D) else 0
            a = tx(row.get('acct'))
            c['acct_i'] = (1 if self.acc[0] else 0) if a == '' else first_pos(self.acc, a)
            c['cus_i'] = first_pos(self.kh_names, row.get('cus'))
            c['sup_i'] = first_pos(self.gy_names, row.get('sup'))
            if 'cat' in row:
                c['cat_v'] = row['cat']
            else:
                c['cat_v'] = ('内部转账' if tx(row.get('peer')) else '收客户款' if tx(row.get('cus')) else '付供应商款' if tx(row.get('sup'))
                              else '')
            c['cat_i'] = first_pos(self.cats, c['cat_v'])
            c['ct'] = self.cat_ct[c['cat_i'] - 1] if c['cat_i'] else 0
            c['item'] = self.cat_item[c['cat_i'] - 1] if c['cat_i'] else 0
            pi = first_pos(self.acc, row.get('peer'))
            c['peer_i'] = 0 if pi == c['acct_i'] else pi
            inc, out = N(row.get('inc')), N(row.get('out'))
            c['ok'] = 1 if c['date_u'] >= self.open and c['acct_i'] > 0 and (inc != 0 or out != 0) and (inc == 0 or out == 0) else 0
            c['net'] = inc - out if c['ok'] else 0
            ct = c['ct']
            if not c['ok']:
                cls = 0
            elif c['peer_i'] > 0:
                cls = 6
            elif ct == 1:
                cls = 1 if c['cus_i'] else 0
            elif ct == 2:
                cls = 2 if c['sup_i'] else 0
            elif ct in (3, 4, 5, 7, 8):
                cls = ct
            else:
                cls = 0
            c['cls'] = cls
            c['recv'] = c['net'] if cls == 1 else 0
            c['paid'] = -c['net'] if cls == 2 else 0
            c['plc'] = c['item'] if cls in (3, 4, 7) else 0
            c['plv'] = -c['net'] if cls in (3, 4) else 0
            self.zj.append(c)
        for c in self.zj:                        # running balance of the row's account
            if not c['ok']:
                c['bal'] = None
                continue
            a = c['acct_i']
            above = self.zj[:c['j']]
            c['bal'] = xr(self.acc_open[a - 1] + sum(x['net'] for x in above if x['acct_i'] == a)
                          - sum(x['net'] for x in above if x['peer_i'] == a), 2)

    # ------------------------------------------------------------------ 固定资产
    def assets(self):
        self.gd = []
        od = day(self.open)
        mopen = od.year * 12 + od.month
        for g_, row in enumerate(self.R['gd'], 1):
            c = dict(row)
            c['g'] = g_
            c['s_u'] = ser(row['date']) if isinstance(row.get('date'), D) else 0
            sd = day(c['s_u'])
            c['ms'] = sd.year * 12 + sd.month if c['s_u'] else 0
            life = row.get('life')
            c['n_u'] = int(life) if isnum(life) and life > 0 else self.life
            c['salv_u'] = pct(row['salv']) if isnum(row.get('salv')) else self.salv
            c['cap'] = xr(N(row.get('cost')) * (1 - c['salv_u']), 2)
            c['d_u'] = ser(row['dd']) if isinstance(row.get('dd'), D) else 0
            c['md'] = day(c['d_u']).year * 12 + day(c['d_u']).month if c['d_u'] else 999999
            c['ok'] = 1 if not red(row.get('hint')) and c['s_u'] > 0 and (c['d_u'] == 0 or c['d_u'] >= self.open) else 0
            c['mdep'] = xr(c['cap'] / c['n_u'], 2) if c['ok'] else 0
            if c['ok'] and c['s_u'] < self.open:
                c['p0'] = row['pre'] if isnum(row.get('pre')) else min(c['cap'], c['mdep'] * max(0, min(mopen - 1, c['md'] - 1) - c['ms']))
            else:
                c['p0'] = 0
            c['bm'] = max(c['ms'], mopen - 1)
            c['cost_n'] = N(row.get('cost')) if c['ok'] else 0
            self.gd.append(c)

    def accd(self, c, x):
        if not c['ok']:
            return 0
        return min(c['cap'], c['p0'] + c['mdep'] * max(0, min(mi(x), c['md'] - 1) - c['bm']))

    # ------------------------------------------------------------------ 发票
    def invoices(self):
        self.xx = self.inv_rows(self.R['xx'], 1)
        self.jx = self.inv_rows(self.R['jx'], 2)

    def inv_rows(self, rows, side):
        names = self.kh_names if side == 1 else self.gy_names
        plist = self.kh if side == 1 else self.gy
        nml = [p['nm_u'] for p in plist]
        out = []
        pos = dict(FP_DEFAULT)
        for n_, v in enumerate(rows):
            cells = list(v['cells']) + [None] * (27 - len(v['cells']))
            vals = [tx(x) for x in cells]
            hdr = '开票日期' in vals and ('金额' in vals or '价税合计' in vals)
            if hdr:
                for k, nl in FP_NAMES.items():
                    pos[k] = next((vals.index(nm_) + 1 for nm_ in nl if nm_ in vals), 0)
            g = lambda k: cells[pos[k] - 1] if pos[k] > 0 else None
            c = dict(hint=v['hint'], pick=v['pick'], dkp=v['dkp'], hdr=hdr)
            if hdr:
                c.update(data=0, no='', use=0)
                out.append(c)
                continue
            no = tx(g('no')) if tx(g('no')) != '' else tx(tx(g('code')) + tx(g('no2')))
            no = '#' + no if no else ''            # 号码 kept as text with # in front (COUNTIFS reads long digit strings as numbers)
            c['no'] = no
            c['other'] = tx(g('buy' if side == 1 else 'sell'))
            c['status'], c['kind'], c['goods'], c['rtxt'] = tx(g('status')), tx(g('kind')), tx(g('goods')), tx(g('rate'))
            c['fmt'] = '明细' if pos['goods'] > 0 else '基础'
            a0, t0, s0 = numv(g('amt')), numv(g('tax')), numv(g('total'))
            c['data'] = 1 if no != '' and (a0 != 0 or t0 != 0 or s0 != 0) else 0
            if not c['data']:
                c['use'] = 0
                out.append(c)
                continue
            c['amt'], c['tax'] = a0, t0
            c['total'] = s0 if pos['total'] > 0 else a0 + t0
            c['date_u'] = datev(g('date'))
            c['dkey'] = f'{no}|{c["goods"]}|{a0:.2f}|{t0:.2f}'
            out.append(c)
        for idx_, c in enumerate(out):
            if c['hdr'] or not c['data']:
                continue
            dup = any(x.get('dkey') == c['dkey'] for x in out[:idx_] if x.get('data'))
            basic = c['fmt'] == '明细' and any(x.get('no') == c['no'] and x.get('fmt') == '基础' and x.get('data') for x in out)
            void = '作废' in c['status']
            du = c['date_u']
            c['use'] = 1 if isnum(du) and du >= self.open and not void and not dup and not basic else 0
            pk = tx(c['pick'])
            if pk:
                pi = first_pos(names, pk)
            elif c['other'] == '':
                pi = 0
            else:
                pi = first_pos(nml, c['other']) or first_pos(names, c['other'])
                if not pi:
                    hits = [i for i, nm_ in enumerate(names, 1) if len(nm_) >= 2 and nm_.lower() in c['other'].lower()]
                    pi = hits[-1] if hits else 0
            c['party_i'] = pi
            r_ = rate_of(c['rtxt'])
            c['rate_u'] = r_ if isnum(r_) else ('' if c['amt'] == 0 else xr(c['tax'] / c['amt'], 3))
            c['first'] = 1 if c['use'] and not any(x.get('no') == c['no'] and x.get('use') for x in out[:idx_]) else 0
            if side == 2:
                if not self.gen:
                    dk = 3
                elif tx(c['dkp']) in DK_TYPES:
                    dk = DK_TYPES.index(tx(c['dkp'])) + 1
                elif '专用' in c['kind']:
                    dk = 1
                elif '收购' in c['kind'] or '收购' in c['goods'] or c['rtxt'] == '免税':
                    dk = 2
                else:
                    dk = 3
                c['dkc'] = dk
                c['ded'] = (c['tax'] if dk == 1 else xr(c['amt'] * self.kcl, 2) if dk == 2 else 0) if c['use'] else None
            else:
                c['dkc'] = 0
        return out

    # ------------------------------------------------------------------ 库存流水（移动加权平均）
    def ledger(self):
        for p in self.sp:
            mvp = [c for c in self.cg if c['mv'] and self.sp[c['prod_i'] - 1] is p]
            sq = sum(c['bq'] for c in mvp)
            if isnum(p['cost']) and p['cost'] > 0:
                p['fb'] = p['cost']
            elif sq > 0:
                p['fb'] = sum(c['cost'] for c in mvp) / sq
            elif p['q0n'] > 0:
                p['fb'] = p['v0n'] / p['q0n']
            else:
                p['fb'] = 0
        slots = []
        for c in self.cg:
            if c['mv']:
                slots.append(dict(src=1, srow=c['i'], key=c['key'], kk=c['prod_i'], wh=c['wh_i'], pi=c['sup_i'], dq=c['bq'],
                                  tc=1 if c['bq'] >= 0 else 2, inv=c['cost'], byavg=0, date=c['date_u'], row=c))
        for c in self.xs:
            if c['mv']:
                slots.append(dict(src=2, srow=c['i'], key=c['key'], kk=c['prod_i'], wh=c['wh_i'], pi=c['cus_i'], dq=-c['bq'],
                                  tc=3 if -c['bq'] <= 0 else 4, inv=0, byavg=1, date=c['date_u'], row=c))
        for c in self.tz:
            if c['ok'] and c['tc'] != 3 and c['dq'] != 0:
                slots.append(dict(src=3, srow=c['i'], key=c['key'], kk=c['prod_i'], wh=c['wh_i'], pi=0, dq=c['dq'],
                                  tc={1: 5, 2: 6, 4: 7, 5: 8}[c['tc']], inv=N(c['amt_u']),
                                  byavg=0 if c['tc'] == 4 and c['amt_u'] is not None else 1, date=c['date_u'], row=c))
        slots.sort(key=lambda s_: s_['key'])
        sums = {}
        for s_ in slots:
            p = self.sp[s_['kk'] - 1]
            dq_sum, dv_sum = sums.get(s_['kk'], (0.0, 0.0))
            qb = p['q0n'] + dq_sum
            vb = p['v0n'] + dv_sum
            good = qb > LOW and vb >= 0
            s_['qb'], s_['vb'] = qb, vb
            if s_['byavg']:
                uc = vb / qb if good else p['fb']
                s_['fb'] = 0 if good else 1
                if s_['dq'] < 0 and qb > LOW and abs(qb + s_['dq']) < LOW:
                    dv = -vb
                else:
                    dv = xr(s_['dq'] * uc, 2)
            else:
                s_['fb'] = 0
                dv = s_['inv']
            s_['dv'] = dv
            s_['qa'] = qb + s_['dq']
            s_['va'] = vb + dv
            sums[s_['kk']] = (dq_sum + s_['dq'], dv_sum + dv)
            if s_['src'] == 2:
                s_['row']['cost_out'] = -dv
        self.ls = slots

    # ------------------------------------------------------------------ entry book auto columns (as of 截止日期)
    def entry_products(self):
        out = []
        for i, p in enumerate(self.sp, 1):
            if not p['name_t']:
                out.append(None)
                continue
            a = self.asof
            st = (p['q0n'] + sum(c['bq'] for c in self.cg if c['prod_i'] == i and c['mv'] and c['date_u'] <= a)
                  - sum(c['bq'] for c in self.xs if c['prod_i'] == i and c['mv'] and c['date_u'] <= a)
                  + sum(c['dq'] for c in self.tz if c['prod_i'] == i and c['ok'] and c['date_u'] <= a))
            ks = [c for c in self.cg if c['prod_i'] == i and c['mv'] and c['bq'] > 0 and c['date_u'] <= a]
            last = max(ks, key=lambda c: c['key']) if ks else None
            out.append(dict(stock=xr(st, 4), lastp=xr(last['amt_u'] / last['bq'], 4) if last else None))
        return out

    def party_bill(self, side, i, upto, lo=None):
        """应收 (side 1) / 应付 (side 2) added by goods rows of party i with date in (lo, upto]"""
        inr = lambda d: d <= upto and (lo is None or d > lo)
        if side == 1:
            return sum(c['amt_u'] for c in self.xs if c['ok'] and c['cus_i'] == i and inr(c['date_u']))
        return (sum(c['own'] for c in self.cg if c['sup_i'] == i and inr(c['date_u']))
                + sum(c['oth'] for c in self.cg if c['fpu'] == i and inr(c['date_u'])))

    def party_cash(self, side, i, upto, lo=None):
        inr = lambda d: d <= upto and (lo is None or d > lo)
        if side == 1:
            return sum(c['recv'] for c in self.zj if c['cus_i'] == i and inr(c['date_u']))
        return sum(c['paid'] for c in self.zj if c['sup_i'] == i and inr(c['date_u']))

    def party_need(self, side, i, upto, lo=None):
        inr = lambda d: d <= upto and (lo is None or d > lo)
        if side == 1:
            return sum(c['amt_u'] for c in self.xs if c['ok'] and c['cus_i'] == i and c['need_u'] == 1 and inr(c['date_u']))
        return sum(c['amt_u'] for c in self.cg if c['sup_i'] == i and c['need'] == 1 and inr(c['date_u']))

    def party_inv(self, side, i, upto, lo=None):
        inr = lambda d: isnum(d) and d <= upto and (lo is None or d > lo)
        rows = self.xx if side == 1 else self.jx
        return sum(c['total'] for c in rows if c.get('use') and c.get('party_i') == i and inr(c['date_u']))

    def entry_parties(self, side):
        plist = self.kh if side == 1 else self.gy
        out = []
        a = self.asof
        for i, p in enumerate(plist, 1):
            if not p['name_t']:
                out.append(None)
                continue
            cash = self.party_cash(side, i, a)
            bal = xr(p['openn'] + self.party_bill(side, i, a) - cash, 2)
            t = p['term_u']
            od = xr(max(0, (p['openn'] if self.open - 1 + t <= a else 0) + self.party_bill(side, i, a - t) - cash), 2)
            ninv = xr(p['inv0n'] + self.party_need(side, i, a) - self.party_inv(side, i, a), 2)
            out.append(dict(bal=bal, od=od, ninv=ninv))
        return out

    def entry_accounts(self):
        out = []
        for j, n in enumerate(self.acc, 1):
            if not n:
                out.append(None)
                continue
            out.append(xr(self.acc_open[j - 1] + sum(c['net'] for c in self.zj if c['acct_i'] == j and c['date_u'] <= self.asof)
                          - sum(c['net'] for c in self.zj if c['peer_i'] == j and c['date_u'] <= self.asof), 2))
        return out

    def entry_assets(self):
        out = []
        a = self.asof
        for c in self.gd:
            if not c['ok']:
                out.append(None)
                continue
            acc = xr(self.accd(c, a), 2)
            disposed = c['d_u'] > 0 and c['d_u'] <= a
            nbv = 0 if disposed else xr(c['cost_n'] - acc, 2)
            state = '已处置' if disposed else '还没买' if c['s_u'] > a else '已提完' if acc >= c['cap'] - 0.005 else '在用'
            out.append(dict(mdep=c['mdep'], acc=acc, nbv=nbv, state=state))
        return out
