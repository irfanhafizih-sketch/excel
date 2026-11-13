"""A100 synthetic test: the independent Python model of the entry book (every auto column, as of the 基础资料 截止日期) and of the
report book for one look of the 首页 (Model.view). It follows the rules written in layout100 / calc100 / CLAUDE.md, not the formulas."""
import calendar
import datetime as dt
import math
from decimal import Decimal, ROUND_HALF_UP
from layout100 import *
import tdata100 as T

D = dt.date
DAY = dt.timedelta(days=1)
OPEN, ASOF = T.OPEN, T.ASOF
WARN, TERM0, WY0, CYC0, TM0, TC0 = 30, 3, 12, 3, 0, 0.5
XP = tuple(SET_DEFAULTS[f'xp{j}'] for j in NODES)
CP = tuple(SET_DEFAULTS[f'cp{j}'] for j in NODES)
N_KH, N_GY = KH1 - R0 + 1, GY1 - R0 + 1
N_ACC, N_CAT, N_CO, N_RY = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1, CO1 - CO0 + 1, RY1 - RY0 + 1
N_JY = JY1 - R0 + 1
RATE_LABELS = ['13%', '9%', '6%', '3%', '1%', '0%', '其他']


# ============================================================================= helpers
def xr(x, n=2):
    """Excel ROUND (half away from zero, on the 15-digit value)"""
    if x < 0:
        return -xr(-x, n)
    return float(Decimal(f'{x:.15g}').quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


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


def keyof(v):
    s = tx(v).replace(' ', '').replace('　', '')
    return '#' + s if tx(v) else ''


def pct(v):
    return (v / 100 if v > 1 else v) if isnum(v) else 0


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
    s = tx(v).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-')
    s = s.split(' ')[0]
    try:
        y, m, d = (int(x) for x in s.split('-'))
        return D(y, m, d)
    except ValueError:
        return ''


def dnum(d):
    return d if isinstance(d, D) else None


MODS4 = ['销售安装', '维修保养', '配件', '公共']


def mod_index(v):
    return MODS4.index(tx(v)) + 1 if tx(v) in MODS4 else 0


def mod_name(i):
    return MODS4[i - 1] if i else ''


def first_pos(lst, v):
    """MATCH(v, lst, 0): 1-based position of the first equal item, 0 when not there"""
    for i, x in enumerate(lst, 1):
        if x == v and v != '':
            return i
    return 0


def cnt_y(S, k, y):
    """how many i ≥ 1 have EDATE(S, i·k) ≤ y"""
    n = 0
    while edate(S, (n + 1) * k) <= y:
        n += 1
    return n


def le(d, x):
    return isinstance(d, D) and d <= x


def win(d, lo, hi):
    """lo < d ≤ hi (d a date or 0)"""
    return isinstance(d, D) and (lo is None or d > lo) and d <= hi


# ============================================================================= the model
class Model:
    def __init__(self):
        self.d = T.data()
        self.co = [c[0] for c in T.COS] + [None] * (N_CO - len(T.COS))
        self.co_full = [c[1] for c in T.COS] + [None] * (N_CO - len(T.COS))
        self.co_rates = [c[3:6] for c in T.COS] + [(None, None, None)] * (N_CO - len(T.COS))
        self.co_pr = [c[6] for c in T.COS] + [None] * (N_CO - len(T.COS))
        self.acc = [a[0] for a in T.ACCS] + [None] * (N_ACC - len(T.ACCS))
        self.acc_co = [a[1] for a in T.ACCS] + [None] * (N_ACC - len(T.ACCS))
        self.acc_typ = [AT.get(a[2], 0) for a in T.ACCS] + [0] * (N_ACC - len(T.ACCS))
        self.acc_open = [N(a[3]) for a in T.ACCS] + [0] * (N_ACC - len(T.ACCS))
        self.acc_no = [a[4] for a in T.ACCS] + [None] * (N_ACC - len(T.ACCS))
        self.ry = [p[0] for p in T.PEOPLE] + [None] * (N_RY - len(T.PEOPLE))
        self.ry_tc = [pct(p[2]) if isnum(p[2]) else TC0 for p in T.PEOPLE] + [TC0] * (N_RY - len(T.PEOPLE))
        self.cat = [c[0] for c in T.CATS] + [None] * (N_CAT - len(T.CATS))
        self.cat_type = {c[0]: CT.get(c[1], 0) for c in T.CATS}
        self.cat_tname = {c[0]: c[1] for c in T.CATS}
        self.cat_mod = {c[0]: c[2] or '' for c in T.CATS}
        self.cat_item = {}
        self.cat_open = {}
        for c in T.CATS:
            ct, ic = CT.get(c[1], 0), ITEMS.get(tx(c[3]), 0)
            self.cat_item[c[0]] = ic if (ct in ITEM_OK and ic in ITEM_OK[ct]) else 0
            self.cat_open[c[0]] = N(c[4])
        self.parties()
        self.contracts()
        self.slips()
        self.inspections()
        self.adjust()
        self.ca_gaps()
        self.cash()
        self.invoices()
        self.elevators()
        self.slip_costs()

    # ---------------------------------------------------------------- 客户、供应商
    def parties(self):
        def mk(lst, n):
            out = []
            for i in range(n):
                p = lst[i] if i < len(lst) else (None,) * 7
                name, inv_name, need, term, open_, inv0, contact = p
                out.append(dict(i=i + 1, name=name, inv_name=inv_name, need_u=0 if tx(need) == '否' else 1, term_u=term if isnum(term) else TERM0,
                                open=N(open_), inv0=N(inv0), contact=tx(contact), nm_u=tx(inv_name) or tx(name)))
            return out
        self.kh = mk(T.CUS, N_KH)
        self.gy = mk(T.SUP, N_GY)
        self.kh_names = [tx(p['name']) for p in self.kh]
        self.gy_names = [tx(p['name']) for p in self.gy]

    def pidx(self, side, v):
        return first_pos(self.kh_names if side == 1 else self.gy_names, tx(v)) if tx(v) else 0

    def party(self, side, i):
        return (self.kh if side == 1 else self.gy)[i - 1]

    def co_idx(self, v):
        if tx(v) == '':
            return 1 if self.co[0] else 0
        return first_pos([tx(x) for x in self.co], tx(v))

    # ---------------------------------------------------------------- contracts
    def contracts(self):
        self.xa = self.ms(self.d['xa'], 1)
        self.ca = self.ms(self.d['ca'], 2)
        self.wb = self.wbs(self.d['wb'])
        xk, wk = [r['key'] for r in self.xa], [r['key'] for r in self.wb]
        for r in self.xa:
            r['dupx'] = 1 if r['key'] and r['key'] in wk else 0
        for r in self.wb:
            r['dupx'] = 1 if r['key'] and r['key'] in xk else 0
        for r in self.xa:
            r['ok'] = 1 if (r['key'] and r['first'] and not r['dupx'] and r['date_u'] and r['pi'] and isnum(r.get('amt'))) else 0
        for r in self.ca:
            r['ok'] = 1 if (r['key'] and r['first'] and r['date_u'] and r['pi'] and isnum(r.get('amt'))) else 0
        for r in self.wb:
            r['ok'] = 1 if (r['key'] and r['first'] and not r['dupx'] and r['pi'] and r['S'] and r['E'] and r['E'] >= r['S']
                            and isnum(r['fee'])) else 0
            r['pre'] = self.wb_amt(r, OPEN - DAY) if r['ok'] else 0
        for r in self.xa + self.ca:
            if not r['ok']:
                r['pre'] = 0
        self.keys = {'xa': xk, 'wb': wk, 'ca': [r['key'] for r in self.ca]}
        # 销售安装 projects: 项目键, first valid row, 项目确认日
        for r in self.xa:
            r['pk'] = '' if not r['key'] else ('C' + r['key'] if not tx(r.get('proj')) else 'P' + keyof(r.get('proj')))
            r['pkv'] = r['pk'] if r['ok'] else ''
        pkvs = [r['pkv'] for r in self.xa]
        for r in self.xa:
            r['pf'] = first_pos(pkvs, r['pk']) if r['ok'] else 0
            mine = [o for o in self.xa if o['pkv'] and o['pkv'] == r['pk']]
            r['nmiss'] = sum(1 for o in mine if not o['e']) if r['ok'] else 0
            r['pc'] = 0 if (not r['ok'] or r['nmiss']) else max(o['e'] for o in mine)
            early = r['date_u'] and r['date_u'] < OPEN
            r['pcu'] = N(r.get('pcost')) if (r['ok'] and early and (r['pc'] == 0 or r['pc'] >= OPEN)) else 0
        # 采购合同 → the contract it was bought for
        for r in self.ca:
            xk_ = keyof(r.get('xa'))
            r['xa_key'] = xk_
            l1, l2 = self.vpos('xa', xk_), self.vpos('wb', xk_)
            r['lkt'] = 1 if l1 else (2 if l2 else 0)
            r['lkp'] = l1 if l1 else (l2 if l2 else 0)
            r['slot'] = self.xa[l1 - 1]['pf'] if l1 else (N_XA + l2 if l2 else 0)
            r['pc'] = self.xa[l1 - 1]['pc'] if l1 else 0
            r['dfr'] = 1 if r['lkt'] == 1 else 0
            r['mod_i'] = (2 if r['lkt'] == 2 else 1) if tx(r.get('mod')) == '' else mod_index(r.get('mod'))
            r['lc'] = 8 if (r['lkt'] == 1 or r['mod_i'] == 1) else 9 if r['mod_i'] == 2 else 10 if r['mod_i'] == 3 else 13
        for side, lst in ((1, self.kh), (2, self.gy)):
            cons = (self.xa + self.wb) if side == 1 else self.ca
            for p in lst:
                mine = [r for r in cons if r['ok'] and r['pi'] == p['i']]
                p['ncon'] = len(mine)
                p['con1'] = tx(mine[-1]['no']) if len(mine) == 1 else ''
                wbs = [r for r in self.wb if r['ok'] and r['pi'] == p['i']] if side == 1 else []
                p['nwb'] = len(wbs)
                p['wb1'] = tx(wbs[0]['no']) if len(wbs) == 1 else ''

    def vpos(self, typ, key):
        """pos(): where the key is in the list, 0 when not there or that row is not valid"""
        if not key:
            return 0
        lst = {'xa': self.xa, 'wb': self.wb, 'ca': self.ca, 'sf': getattr(self, 'sf', []), 'pj': getattr(self, 'pj', []),
               'jy': getattr(self, 'jy', [])}[typ]
        p = first_pos(self.keys[typ], key)
        return p if (p and lst[p - 1]['ok']) else 0

    def ms(self, rows, side):
        keys = [keyof(r.get('no')) for r in rows]
        out = []
        dflt = XP if side == 1 else CP
        for i, r0 in enumerate(rows, 1):
            r = dict(r0)
            r['i'], r['side'], r['typ'] = i, side, 1 if side == 1 else 3
            r['key'] = keys[i - 1]
            r['first'] = 1 if r['key'] and keys.index(r['key']) == i - 1 else 0
            r['date_u'] = r.get('date') if isinstance(r.get('date'), D) else 0
            r['pi'] = self.pidx(side, r.get('cus' if side == 1 else 'sup'))
            r['co_i'] = self.co_idx(r.get('co'))
            used = tx(r.get('no')) != ''
            p = self.party(side, r['pi']) if r['pi'] else None
            nd = tx(r.get('need'))
            r['need_u'] = 0 if not r['pi'] else (0 if nd == '否' else 1 if nd == '是' else p['need_u'])
            r['term_u'] = r['term'] if isnum(r.get('term')) else (p['term_u'] if p else TERM0)
            r['base'] = r['settle'] if isnum(r.get('settle')) else N(r.get('amt')) + N(r.get('chg'))
            ps = r['p'] if 'p' in r else (dflt if used else ('',) * 5)
            r['ps'] = ps
            amt = N(r.get('amt'))
            r['a1'], r['a2'], r['a3'] = (xr(amt * pct(ps[j])) for j in (0, 1, 2))
            r['a5'] = xr(r['base'] * pct(ps[4]))
            r['a4'] = xr(r['base'] - r['a1'] - r['a2'] - r['a3'] - r['a5'])
            r['d1'] = r['date_u']
            r['d2'] = r.get('plan') or 0
            r['d3'] = r.get('arr') or 0
            r['d4'] = r.get('acc') or 0
            r['d5'] = edate(r['d4'], r['wy'] if isnum(r.get('wy')) else WY0) if (r['d4'] and tx(r.get('status')) != '终止') else 0
            r['pre'] = sum(r[f'a{j}'] for j in (1, 2, 3, 4) if r[f'd{j}'] and r[f'd{j}'] < OPEN)
            early = r['date_u'] and r['date_u'] < OPEN
            r['ocu'] = N(r.get('oc')) if early else 0
            r['oiu'] = N(r.get('oi')) if early else 0
            if 'rate' in r:
                rate = r['rate']
            elif side == 1:
                rr = self.co_rates[r['co_i'] - 1][0] if r['co_i'] else None
                rate = rr if (used and rr is not None) else ''
            else:
                rate = 0.13 if used else ''
            r['rate_u'] = rate_of(rate)
            r['mod_i'] = 1 if side == 1 else None            # 采购: set in contracts()
            r['ret_bad'] = 1 if (r['d5'] and r['d5'] < OPEN) else 0
            if side == 1:
                if 'conf' in r:
                    conf = r['conf']
                elif not used:
                    conf = ''
                elif r['d4']:
                    conf = r['d4']
                elif tx(r.get('xtype')) == '设备' and r['d3']:
                    conf = r['d3']
                else:
                    conf = ''
                r['conf_v'] = conf
                r['e'] = conf if isinstance(conf, D) else 0
                r['xtype_u'] = tx(r.get('xtype')) or '设备＋安装'
            out.append(r)
        return out

    def wbs(self, rows):
        keys = [keyof(r.get('no')) for r in rows]
        out = []
        for i, r0 in enumerate(rows, 1):
            r = dict(r0)
            r['i'], r['side'], r['typ'] = i, 1, 2
            r['key'] = keys[i - 1]
            r['first'] = 1 if r['key'] and keys.index(r['key']) == i - 1 else 0
            r['pi'] = self.pidx(1, r.get('cus'))
            r['co_i'] = self.co_idx(r.get('co'))
            p = self.party(1, r['pi']) if r['pi'] else None
            nd = tx(r.get('need'))
            r['need_u'] = 0 if not r['pi'] else (0 if nd == '否' else 1 if nd == '是' else p['need_u'])
            r['term_u'] = r['term'] if isnum(r.get('term')) else (p['term_u'] if p else TERM0)
            used = tx(r.get('no')) != ''
            S = r.get('start') if isinstance(r.get('start'), D) else 0
            end = r.get('end') if isinstance(r.get('end'), D) else None
            stop = r.get('stop') if isinstance(r.get('stop'), D) else None
            E = 0 if (not S or end is None) else (max(stop, S) if (stop and stop < end) else end)
            r['S'], r['E'], r['end0'] = S, E, end or 0
            if S and E and E >= S:
                m = 1
                while edate(S, m) < E + DAY:
                    m += 1
                r['M'] = m
            else:
                r['M'] = 0
            if 'fee' not in r:
                if isnum(r.get('wamt')):
                    r['fee'] = r['wamt'] / r['M'] if r['M'] > 0 else ''
                else:
                    r['fee'] = xr(r['units'] * r['ufee']) if isnum(r.get('units')) and isnum(r.get('ufee')) else ''
            if 'rate' in r:
                rate = r['rate']
            else:
                rr = self.co_rates[r['co_i'] - 1][1] if r['co_i'] else None
                rate = rr if (used and rr is not None) else ''
            r['rate_u'] = rate_of(rate)
            r['k'] = CYC.get(tx(r.get('cyc')), CYC0) if tx(r.get('cyc')) else CYC0
            r['tmu'] = 1 if tx(r.get('tm')) == '期初' else (0 if tx(r.get('tm')) == '期末' else TM0)
            r['N'] = math.ceil(r['M'] / r['k']) if r['M'] else 0
            r['fee_u'] = r['fee'] if isnum(r['fee']) else 0
            bills = []
            for j in range(r['N']):
                ps = edate(S, j * r['k'])
                pe = min(edate(S, (j + 1) * r['k']) - DAY, E)
                bills.append(ps if r['tmu'] else pe)
            r['bills'] = bills
            early = S and S < OPEN
            r['ocu'] = N(r.get('oc')) if early else 0
            r['oiu'] = N(r.get('oi')) if early else 0
            r['date_u'] = r.get('date') if isinstance(r.get('date'), D) else 0
            r['sdate'] = r['date_u'] or S
            r['mod_i'] = 2
            r['wr_i'] = first_pos([tx(x) for x in self.ry], tx(r.get('wr'))) if tx(r.get('wr')) else 0
            out.append(r)
        return out

    @staticmethod
    def wb_n(r, d):
        if r['N'] <= 0 or not r['S'] or d < r['S']:
            return 0
        return sum(1 for b in r['bills'] if b <= d)

    def wb_amt(self, r, d):
        return xr(r['fee_u'] * min(self.wb_n(r, d) * r['k'], r['M']))

    @staticmethod
    def wb_gross(r, x):
        """维保 revenue recognised by day x (gross): a 月费 when each contract month ends"""
        S, E = r['S'], r['E']
        if not S or x < S:
            return 0
        n = min(r['M'] - 1, cnt_y(S, 1, x + DAY)) + (1 if x >= E else 0)
        return xr(r['fee_u'] * min(n, r['M']))

    def own(self, r, x):
        """contract amounts billed by day x (after 开账; the opening part is ocu)"""
        if not r['ok']:
            return 0
        if r['typ'] == 2:
            return max(0, self.wb_amt(r, x) - r['pre'])
        return sum(r[f'a{j}'] for j in NODES if r[f'd{j}'] and OPEN <= r[f'd{j}'] <= x)

    def gross(self, r, x):
        return sum(r[f'a{j}'] for j in NODES if r[f'd{j}'] and r[f'd{j}'] <= x)

    # ---------------------------------------------------------------- 收费单 / 配件单
    def slips(self):
        self.sf = self.slip_rows(self.d['sf'], 1)
        self.keys['sf'] = [r['key'] for r in self.sf]
        self.pj = self.slip_rows(self.d['pj'], 2)
        self.keys['pj'] = [r['key'] for r in self.pj]

    def slip_rows(self, rows, side):
        out = []
        for i, r0 in enumerate(rows):
            r = dict(r0)
            x = R0 + i
            r['row'] = x
            r['used'] = bool(tx(r.get('no')) or r.get('date') or tx(r.get('cus' if side == 1 else 'sup')) or tx(r.get('item')))
            r['date_u'] = r['date'] if isinstance(r.get('date'), D) else 0
            r['pi'] = self.pidx(side, r.get('cus' if side == 1 else 'sup'))
            r['key'] = keyof(r['no']) if tx(r.get('no')) else f'#行{x}'
            ck = keyof(r.get('con' if side == 1 else 'ca'))
            r['ck'] = ck
            lt, lp, owner = 0, 0, None
            if ck and r['pi']:
                if side == 1:
                    p1 = first_pos(self.keys['xa'], ck)
                    p2 = first_pos(self.keys['wb'], ck)
                    if p1 and self.xa[p1 - 1]['ok'] and self.xa[p1 - 1]['pi'] == r['pi']:
                        lt, lp, owner = 1, p1, self.xa[p1 - 1]
                    elif p2 and self.wb[p2 - 1]['ok'] and self.wb[p2 - 1]['pi'] == r['pi']:
                        lt, lp, owner = 2, p2, self.wb[p2 - 1]
                else:
                    p1 = first_pos(self.keys['ca'], ck)
                    if p1 and self.ca[p1 - 1]['ok'] and self.ca[p1 - 1]['pi'] == r['pi']:
                        lt, lp, owner = 1, p1, self.ca[p1 - 1]
            r['lt'], r['lp'] = lt, lp
            r['lk'] = ck if lt else ''
            r['own'] = r['lk'] or r['key']
            r['co_i'] = self.co_idx(r.get('co')) if tx(r.get('co')) else (owner['co_i'] if owner else (1 if self.co[0] else 0))
            p = self.party(side, r['pi']) if r['pi'] else None
            nd = tx(r.get('need'))
            own_need = 0 if not r['pi'] else (0 if nd == '否' else 1 if nd == '是' else p['need_u'])
            own_term = r['term'] if isnum(r.get('term')) else (p['term_u'] if p else TERM0)
            r['need_u'] = owner['need_u'] if owner else own_need
            r['term_u'] = owner['term_u'] if owner else own_term
            if 'amt' in r:
                amt = r['amt']
            else:
                amt = xr(r['qty'] * r['price']) if isnum(r.get('qty')) and isnum(r.get('price')) else ''
            r['amt_v'] = amt
            r['amt_u'] = amt if isnum(amt) else 0
            r['due'] = edate(r['date_u'], r['term_u']) if r['date_u'] else 0
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['pi'] and isnum(amt)) else 0
            if side == 1:
                r['mod_i'] = mod_index(r.get('mod')) if tx(r.get('mod')) else (1 if lt == 1 else 2 if lt == 2 else 3)
                r['cslot'] = lp if lt == 1 else (N_XA + lp if lt == 2 else 0)
                r['pc'] = owner['pc'] if lt == 1 else 0
                r['slot'] = owner['pf'] if lt == 1 else (N_XA + lp if lt == 2 else 0)
                r['dfr'] = 1 if lt == 1 else 0
                r['lc'] = 0 if not r['ok'] else (1 if (lt == 1 or r['mod_i'] == 1) else 3 if r['mod_i'] == 2 else 4)
                r['wr_i'] = first_pos([tx(w) for w in self.ry], tx(r.get('wr'))) if tx(r.get('wr')) else 0
            out.append(r)
        keys = [r['key'] for r in out]
        for j, r in enumerate(out):
            r['first'] = 1 if keys.index(r['key']) == j else 0
        if side == 2:
            for r in out:
                uk = keyof(r.get('use'))
                u1, u2, u3 = self.vpos('xa', uk), self.vpos('wb', uk), self.vpos('sf', uk)
                ut = 0 if not uk else (1 if u1 else 2 if u2 else 3 if u3 else 0)
                up = u1 if ut == 1 else u2 if ut == 2 else u3 if ut == 3 else 0
                r['ut'], r['up'] = ut, up
                r['use_k'] = uk if ut in (1, 2) else ''
                r['usf'] = uk if ut == 3 else ''
                ca = self.ca[r['lp'] - 1] if r['lt'] else None
                if ut in (1, 2):
                    at, ap = ut, up
                elif ut == 3:
                    s_ = self.sf[up - 1]
                    at, ap = s_['lt'], s_['lp']
                elif ca:
                    at, ap = ca['lkt'], ca['lkp']
                else:
                    at, ap = 0, 0
                r['at'], r['ap'] = at, ap
                r['pc'] = self.xa[ap - 1]['pc'] if at == 1 else 0
                r['slot'] = self.xa[ap - 1]['pf'] if at == 1 else (N_XA + ap if at == 2 else 0)
                r['cslot'] = N_XA + N_WB + r['lp'] if r['lt'] else 0
                r['dfr'] = 1 if at == 1 else 0
                if tx(r.get('mod')):
                    r['mod_i'] = mod_index(r.get('mod'))
                else:
                    r['mod_i'] = 1 if at == 1 else 2 if at == 2 else (self.sf[up - 1]['mod_i'] if ut == 3 else 2)
                r['lc'] = 0 if not r['ok'] else (8 if (at == 1 or r['mod_i'] == 1) else 9 if r['mod_i'] == 2 else 10 if r['mod_i'] == 3 else 13)
        for r in out:
            r['rd'] = 0 if not r['ok'] else ((0 if not r['pc'] else max(r['date_u'], r['pc'])) if r['dfr'] else r['date_u'])
            r['rn'] = r['row'] if r['ok'] else 0
        return out

    def slip_costs(self):
        """收费单: 采购金额 (淡绿＝配件单用在这张单的), 减税费、利润、维保提成; 最近收款"""
        for s in self.sf:
            used = s['used']
            pjs = xr(sum(p['amt_u'] for p in self.pj if p['usf'] and p['usf'] == s['key'] and p['ok']))
            if 'cost' in s:
                cost = s['cost']
            else:
                cost = (pjs if pjs != 0 else '') if (s['first'] and used and tx(s.get('no'))) else ''
            s['cost_v'] = cost
            if 'trate' in s:
                trate = s['trate']
            elif not used:
                trate = ''
            elif not s['co_i']:
                trate = 0.15
            else:
                pr = self.co_pr[s['co_i'] - 1]
                trate = pr if isnum(pr) else 0.15
            s['trate_v'] = trate
            if 'tcr' in s:
                tcr = s['tcr']
            elif not used or not tx(s.get('wr')):
                tcr = ''
            else:
                tcr = self.ry_tc[s['wr_i'] - 1] if s['wr_i'] else TC0
            s['tcr_v'] = tcr
            tu = rate_of(trate)
            s['trate_u'] = 0 if tu == '' else tu
            s['tax'] = xr(s['amt_u'] * s['trate_u']) if s['ok'] else ''
            s['profit'] = xr(s['amt_u'] - N(cost) - N(s['tax'])) if s['ok'] else ''
            s['tc'] = xr(max(0, N(s['profit'])) * pct(tcr)) if (s['ok'] and s['wr_i']) else ''
            s['tc_u'] = N(s['tc'])
        for s in self.sf:
            first = next(o for o in self.sf if o['key'] == s['key'])
            if first['first'] and first['used'] and not first['lt']:
                ds = [z_['date_u'] for z_ in self.zj if z_['ik'] == first['key'] and z_['recv'] != 0 and le(z_['date_u'], ASOF)]
                first['lastrec'] = max(ds) if ds else ''
            s['lrc'] = 0 if (not s['ok'] or s['lt']) else (first.get('lastrec') or 0 if isinstance(first.get('lastrec'), D) else 0)

    # ---------------------------------------------------------------- 检验检测费
    def inspections(self):
        self.jy = []
        for i, r0 in enumerate(self.d['jy']):
            r = dict(r0)
            x = R0 + i
            r['row'] = x
            used = bool(r.get('date') or tx(r.get('sup')) or tx(r.get('cus')) or tx(r.get('pay')))
            r['used'] = used
            r['no_v'] = r['no'] if 'no' in r else (f'检{i + 1}' if used else '')
            r['date_u'] = r['date'] if isinstance(r.get('date'), D) else 0
            r['sup_i'] = self.pidx(2, r.get('sup'))
            r['cus_i'] = self.pidx(1, r.get('cus'))
            p = self.kh[r['cus_i'] - 1] if r['cus_i'] else None
            r['wb_v'] = r['wb'] if 'wb' in r else ((p['wb1'] if p['nwb'] == 1 else '') if p else '')
            r['rec_v'] = r['rec'] if 'rec' in r else (r['pay'] if isnum(r.get('pay')) else '')
            r['key'] = keyof(r['no_v'])
            self.jy.append(r)
        keys = [r['key'] for r in self.jy]
        allk = set(self.keys['xa'] + self.keys['wb'] + self.keys['ca'] + self.keys['sf'] + self.keys['pj'])
        for j, r in enumerate(self.jy):
            r['first'] = 1 if r['key'] and keys.index(r['key']) == j else 0
            r['dupk'] = 1 if r['key'] and r['key'] in allk else 0
            wp = self.vpos('wb', keyof(r['wb_v']))
            r['wb_i'] = wp if (wp and self.wb[wp - 1]['pi'] == r['cus_i']) else 0
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['sup_i'] and r['cus_i'] and isnum(r.get('pay')) and r['key']
                            and r['first'] and not r['dupk'] and (tx(r['rec_v']) == '' or isnum(r['rec_v']))) else 0
            r['pay_u'] = r['pay'] if r['ok'] else 0
            r['rec_u'] = N(r['rec_v']) if r['ok'] else 0
            sp, cp = self.gy[r['sup_i'] - 1] if r['sup_i'] else None, self.kh[r['cus_i'] - 1] if r['cus_i'] else None
            r['sdue'] = edate(r['date_u'], sp['term_u'] if sp else TERM0) if r['date_u'] else 0
            r['cdue'] = edate(r['date_u'], cp['term_u'] if cp else TERM0) if r['date_u'] else 0
            r['slot'] = N_XA + r['wb_i'] if r['wb_i'] else 0
            r['rn'] = r['row'] if r['ok'] else 0
        self.keys['jy'] = keys

    # ---------------------------------------------------------------- items a 关联单号 points at
    def item(self, side, key):
        """the 账目 a 关联单号 points at (valid rows only): ik, pi, mod, co, con, need, term, slot, pc, dfr, lc, islot"""
        if not key:
            return None
        if side == 1:
            p = self.vpos('xa', key)
            if p:
                r = self.xa[p - 1]
                return dict(ik=r['key'], pi=r['pi'], mod=1, co=r['co_i'], con=1, need=r['need_u'], term=r['term_u'], slot=r['pf'],
                            pc=r['pc'], dfr=1, lc=1, islot=p)
            p = self.vpos('wb', key)
            if p:
                r = self.wb[p - 1]
                return dict(ik=r['key'], pi=r['pi'], mod=2, co=r['co_i'], con=1, need=r['need_u'], term=r['term_u'], slot=N_XA + p, pc=0,
                            dfr=0, lc=2, islot=N_XA + p)
            p = self.vpos('sf', key)
            if p:
                r = self.sf[p - 1]
                return dict(ik=r['own'], pi=r['pi'], mod=r['mod_i'], co=r['co_i'], con=r['lt'], need=r['need_u'], term=r['term_u'],
                            slot=r['slot'], pc=r['pc'], dfr=r['dfr'], lc=r['lc'], islot=r['cslot'])
            p = self.vpos('jy', key)
            if p:
                r = self.jy[p - 1]
                return dict(ik=r['key'], pi=r['cus_i'], mod=2, co=0, con=0, need=None, term=None, slot=r['slot'], pc=0, dfr=0, lc=5,
                            islot=0)
        else:
            p = self.vpos('ca', key)
            if p:
                r = self.ca[p - 1]
                return dict(ik=r['key'], pi=r['pi'], mod=r['mod_i'], co=r['co_i'], con=1, need=r['need_u'], term=r['term_u'], slot=r['slot'],
                            pc=r['pc'], dfr=r['dfr'], lc=r['lc'], islot=N_XA + N_WB + p)
            p = self.vpos('pj', key)
            if p:
                r = self.pj[p - 1]
                return dict(ik=r['own'], pi=r['pi'], mod=r['mod_i'], co=r['co_i'], con=r['lt'], need=r['need_u'], term=r['term_u'],
                            slot=r['slot'], pc=r['pc'], dfr=r['dfr'], lc=r['lc'], islot=r['cslot'])
            p = self.vpos('jy', key)
            if p:
                r = self.jy[p - 1]
                return dict(ik=r['key'], pi=r['sup_i'], mod=2, co=0, con=0, need=None, term=None, slot=r['slot'], pc=0, dfr=0, lc=11,
                            islot=0)
        return None

    # ---------------------------------------------------------------- 应收应付调整
    def adjust(self):
        self.tz = []
        for i, r0 in enumerate(self.d['tz']):
            r = dict(r0)
            r['row'] = R0 + i
            r['date_u'] = r['date'] if isinstance(r.get('date'), D) else 0
            r['sd'] = {'应收': 1, '应付': 2}.get(tx(r.get('side')), 0)
            r['pi'] = self.pidx(r['sd'], r.get('party')) if r['sd'] else 0
            r['key'] = keyof(r.get('ref'))
            it = self.item(r['sd'], r['key']) if r['sd'] else None
            good = it and it['pi'] > 0 and it['pi'] == r['pi']
            r['ik'] = it['ik'] if good else ''
            r['ink'] = it['con'] if good else 0
            r['mod_i'] = it['mod'] if good else 0
            p = self.party(r['sd'], r['pi']) if r['pi'] else None
            need_it = it['need'] if (good and it['need'] is not None) else None
            term_it = it['term'] if (good and it['term'] is not None) else None
            r['need_u'] = need_it if need_it is not None else (p['need_u'] if p else 0)
            r['term_u'] = term_it if term_it is not None else (p['term_u'] if p else TERM0)
            r['due'] = edate(r['date_u'], r['term_u']) if r['date_u'] else 0
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['sd'] and r['pi'] and isnum(r.get('amt'))) else 0
            r['amt_u'] = r['amt'] if r['ok'] else 0
            r['slot'] = it['slot'] if good else 0
            r['pc'] = it['pc'] if good else 0
            r['dfr'] = it['dfr'] if good else 0
            bad = tx(r.get('kind')) == '坏账核销'
            r['lc'] = 0 if not r['ok'] else (it['lc'] if good else ((20 if bad else 7) if r['sd'] == 1 else (19 if bad else 14)))
            r['pa'] = -r['amt_u'] if r['lc'] in (19, 20) else r['amt_u']
            r['rd'] = 0 if not r['lc'] else ((0 if not r['pc'] else max(r['date_u'], r['pc'])) if r['dfr'] else r['date_u'])
            r['rn'] = r['row'] if r['ok'] else 0
            self.tz.append(r)

    # ---------------------------------------------------------------- 资金台帐
    def cash(self):
        self.zj = []
        run = {}
        accs = [tx(a) for a in self.acc]
        bills = {}
        for i, r0 in enumerate(self.d['zj']):
            r = dict(r0)
            r['row'] = R0 + i
            r['date_u'] = r['date'] if isinstance(r.get('date'), D) else 0
            r['acct_i'] = (1 if self.acc[0] else 0) if not tx(r.get('acct')) else first_pos(accs, tx(r['acct']))
            r['atp'] = self.acc_typ[r['acct_i'] - 1] if r['acct_i'] else 0
            r['cus_i'] = self.pidx(1, r.get('cus'))
            r['sup_i'] = self.pidx(2, r.get('sup'))
            if 'cat' in r0:
                cat = r0['cat']
            else:
                cat = '内部转账' if tx(r.get('peer')) else '收客户款' if tx(r.get('cus')) else '付供应商款' if tx(r.get('sup')) else ''
            r['cat_v'] = cat
            r['cat_i'] = first_pos([tx(c) for c in self.cat], tx(cat)) if tx(cat) else 0
            r['ct'] = self.cat_type.get(tx(cat), 0) if r['cat_i'] else 0
            r['ic'] = self.cat_item.get(tx(cat), 0) if r['cat_i'] else 0
            pi = first_pos(accs, tx(r.get('peer'))) if tx(r.get('peer')) else 0
            r['peer_i'] = 0 if pi == r['acct_i'] else pi
            if 'ref' in r0:
                ref = r0['ref']
            else:
                ref = ''
                if r['ct'] == 1 and r['cus_i'] and self.kh[r['cus_i'] - 1]['ncon'] == 1:
                    ref = self.kh[r['cus_i'] - 1]['con1']
                if r['ct'] == 2 and r['sup_i'] and self.gy[r['sup_i'] - 1]['ncon'] == 1:
                    ref = self.gy[r['sup_i'] - 1]['con1']
            r['ref_v'] = ref
            r['key'] = keyof(ref)
            side = r['ct'] if r['ct'] in (1, 2) else 0
            it = self.item(side, r['key']) if side else None
            party = r['cus_i'] if r['ct'] == 1 else r['sup_i']
            good = it and it['pi'] > 0 and it['pi'] == party
            r['ipi'] = it['pi'] if it else 0
            r['ik'] = it['ik'] if good else ''
            r['imod'] = it['mod'] if good else 0
            r['isd'] = r['ct'] if good else 0
            r['islot'] = it['islot'] if good else 0
            fa, fp = 0, 0
            if r['ct'] in (3, 4) and r['key']:
                p1, p2 = self.vpos('xa', r['key']), self.vpos('wb', r['key'])
                fa, fp = (1, p1) if p1 else ((2, p2) if p2 else (0, 0))
            r['fa'], r['fp'] = fa, fp
            if 'mod' in r0:
                mod = r0['mod']
            else:
                mod = (mod_name(r['imod']) if r['imod'] else mod_name(fa) if fa else (self.cat_mod.get(tx(cat), '') if r['cat_i'] else ''))
            r['mod_v'] = mod
            r['mod_i'] = mod_index(mod)
            r['ok'] = 1 if (r['date_u'] and r['date_u'] >= OPEN and r['acct_i'] and (N(r.get('inc')) != 0 or N(r.get('out')) != 0)) else 0
            ok, peer = r['ok'], r['peer_i']
            r['net'] = N(r.get('inc')) - N(r.get('out')) if ok else 0
            net = r['net']
            r['recv'] = net if (r['ct'] == 1 and r['cus_i'] and not peer) else 0
            r['paid'] = -net if (r['ct'] == 2 and r['sup_i'] and not peer) else 0
            r['exp'] = -net if (r['ct'] == 3 and not peer) else 0
            if not ok or peer:
                r['slot'] = 0
            elif r['ik']:
                r['slot'] = it['slot']
            else:
                r['slot'] = self.xa[fp - 1]['pf'] if fa == 1 else (N_XA + fp if fa == 2 else 0)
            r['pc'] = self.xa[fp - 1]['pc'] if fa == 1 else 0
            ic, mi = r['ic'], r['mod_i']
            lc_cost = 8 if (fa == 1 or mi == 1) else 9 if mi == 2 else 10 if mi == 3 else 13
            lc_exp = {1: lc_cost, 2: 15, 3: 16, 4: 17, 5: 18, 6: 20, 7: 21}.get(ic, 17)
            if not ok or peer:
                r['lc'] = 0
            elif r['ct'] == 3:
                r['lc'] = lc_exp
            elif r['ct'] == 4:
                r['lc'] = 6 if ic == 11 else 18 if ic == 5 else 19
            else:
                r['lc'] = 0
            r['dfr'] = 1 if (r['lc'] == 8 and fa == 1) else 0
            r['pa'] = 0 if not r['lc'] else (-net if (r['ct'] == 3 or r['lc'] == 18) else net)
            r['rd'] = 0 if not r['lc'] else ((0 if not r['pc'] else max(r['date_u'], r['pc'])) if r['dfr'] else r['date_u'])
            r['dq'] = -net if (ok and not peer and (r['ct'] in (0, 5) or (r['ct'] == 1 and not r['cus_i']) or (r['ct'] == 2 and not r['sup_i']))) else 0
            r['wl'] = -net if (ok and not peer and r['ct'] == 6) else 0
            r['tp'] = -net if (ok and not peer and r['ct'] == 7) else 0
            r['hand_i'] = first_pos([tx(w) for w in self.ry], tx(r.get('hand'))) if tx(r.get('hand')) else 0
            bk = keyof(r.get('bill'))
            r['bk'] = bk
            r['bf'] = 1 if (ok and r['atp'] == 6 and bk and net > 0 and not peer and bk not in bills) else 0
            if r['bf']:
                bills[bk] = len(bills) + 1
            r['bno'] = bills[bk] if r['bf'] else 0
            r['rn'] = r['row'] if ok else 0
            if ok:
                a = r['acct_i']
                run[a] = run.get(a, 0) + net
                if peer:
                    run[peer] = run.get(peer, 0) - net
                r['bal'] = xr(self.acc_open[a - 1] + run[a])
            else:
                r['bal'] = ''
            self.zj.append(r)
        for r in self.zj:
            r['bid'] = bills.get(r['bk'], 0) if (r['ok'] and r['bk'] and r['atp'] == 6) else 0
        self.bills = bills

    # ---------------------------------------------------------------- 发票
    def invoices(self):
        self.xx = self.inv_rows(self.d['xx'], 1)
        self.jx = self.inv_rows(self.d['jx'], 2)

    def inv_rows(self, rows, side):
        out = []
        pos = dict(FP_DEFAULT)
        seen_dkey = []
        names = self.kh_names if side == 1 else self.gy_names
        plist = self.kh if side == 1 else self.gy
        for i, r0 in enumerate(rows):
            r = dict(r0)
            r['row'] = R0 + i
            cells = list(r['cells']) + [None] * 27
            cells = cells[:27]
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
            r['other'] = '' if hdr else tx(v('sell' if side == 2 else 'buy'))
            r['ours'] = '' if hdr else tx(v('buy' if side == 2 else 'sell'))
            r['status'] = '' if hdr else tx(v('status'))
            r['goods'] = '' if hdr else tx(v('goods'))
            r['rtxt'] = '' if hdr else tx(v('rate'))
            r['fmt'] = '明细' if pos['goods'] else '基础'
            r['data'] = 1 if (not hdr and r['no'] and (numv(v('amt')) != 0 or numv(v('tax')) != 0 or numv(v('total')) != 0)) else 0
            if r['data']:
                r['amt'] = numv(v('amt'))
                r['tax'] = numv(v('tax'))
                r['date_u'] = datev(v('date'))
                r['total'] = numv(v('total')) if pos['total'] else r['amt'] + r['tax']
                r['dkey'] = f"{r['no']}|{r['goods']}|{xr(r['amt']):.2f}|{xr(r['tax']):.2f}"
            else:
                r['amt'] = r['tax'] = r['total'] = r['date_u'] = r['dkey'] = ''
            r['dup'] = 1 if (r['dkey'] and r['dkey'] in seen_dkey) else 0
            seen_dkey.append(r['dkey'])
            r['void'] = 1 if '作废' in r['status'] else 0
            out.append(r)
        for r in out:
            r['basic'] = 1 if (r['fmt'] == '明细' and any(o['no'] == r['no'] and o['fmt'] == '基础' and o['data'] for o in out)) else 0
            r['use'] = 1 if (r['data'] and isinstance(r['date_u'], D) and r['date_u'] >= OPEN and not r['void'] and not r['dup']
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
                    hit = [i for i, nme in enumerate(names, 1) if len(nme) >= 2 and nme.lower() in r['other'].lower()]
                    r['party_i'] = hit[-1] if hit else 0
            cp = tx(r['copick'])
            if not r['data']:
                r['co_i'] = 0
            elif cp:
                r['co_i'] = first_pos([tx(c) for c in self.co], cp)
            elif r['ours'] == '':
                r['co_i'] = 0
            else:
                r['co_i'] = first_pos([tx(c) for c in self.co_full], r['ours']) or first_pos([tx(c) for c in self.co], r['ours'])
            if r['ref'] is None:
                p = plist[r['party_i'] - 1] if r['party_i'] else None
                ref = p['con1'] if (p and p['ncon'] == 1) else ''
            else:
                ref = r['ref']
            r['ref_v'] = ref
            r['rkey'] = keyof(ref)
            it = self.item(side, r['rkey'])
            good = it and it['pi'] > 0 and it['pi'] == r['party_i']
            r['ik'] = it['ik'] if good else ''
            r['mod_i'] = it['mod'] if good else 0
            r['islot'] = it['islot'] if good else 0
            if not r['data']:
                r['rate_u'] = ''
            else:
                rv = rate_of(r['rtxt'])
                r['rate_u'] = rv if rv != '' else ('' if N(r['amt']) == 0 else xr(N(r['tax']) / N(r['amt']), 3))
            ru = r['rate_u']
            r['rb'] = 7 if ru == '' else next((j for j, rv in enumerate(RATES, 1) if xr(ru, 2) == rv), 7)
        for j, r in enumerate(out):
            r['first'] = 1 if (r['use'] and not any(o['no'] == r['no'] and o['use'] for o in out[:j])) else 0
            r['rn'] = r['row'] if r['use'] else 0
        return out

    # ---------------------------------------------------------------- 电梯台账
    def elevators(self):
        self.dt = []
        nks = [tx(r.get('no')) for r in self.d['dt']]
        for i, r0 in enumerate(self.d['dt']):
            r = dict(r0)
            r['ok'] = 1 if tx(r.get('no')) else 0
            r['key'] = keyof(r.get('con'))
            r['wb_i'] = first_pos(self.keys['wb'], r['key']) if r['key'] else 0
            r['first'] = 1 if (r['ok'] and nks.index(tx(r['no'])) == i) else 0
            w = self.wb[r['wb_i'] - 1] if r['wb_i'] else None
            r['act'] = 1 if (r['ok'] and tx(r.get('state')) != '停保' and w and w['ok']) else 0
            r['cus'] = tx(w['cus']) if w else ''
            r['cend'] = (w['E'] or '') if w else ''
            r['wr_v'] = tx(w.get('wr')) if w else ''
            self.dt.append(r)
        for w in self.wb:
            w['cnt'] = sum(1 for e in self.dt if e['act'] and e['key'] == w['key']) if w['ok'] else ''

    # ---------------------------------------------------------------- sums the contracts need
    def ext(self, r, x):
        side = r['side']
        sl = self.sf if side == 1 else self.pj
        return (sum(s['amt_u'] for s in sl if s['own'] == r['key'] and s['ok'] and s['date_u'] <= x)
                + sum(t['amt_u'] for t in self.tz if t['ik'] == r['key'] and t['sd'] == side and t['date_u'] and t['date_u'] <= x))

    def got(self, r, x):
        k = 'recv' if r['side'] == 1 else 'paid'
        return sum(z_[k] for z_ in self.zj if z_['ik'] == r['key'] and z_['date_u'] and z_['date_u'] <= x)

    def invd(self, r, x):
        lst = self.xx if r['side'] == 1 else self.jx
        return sum(v['total'] for v in lst if v['ik'] == r['key'] and v['use'] and v['date_u'] <= x)

    def last_money(self, r, x):
        k = 'recv' if r['side'] == 1 else 'paid'
        ds = [z_['date_u'] for z_ in self.zj if z_['ik'] == r['key'] and z_[k] != 0 and le(z_['date_u'], x)]
        return max(ds) if ds else ''

    def last_inv(self, r, x):
        lst = self.xx if r['side'] == 1 else self.jx
        ds = [v['date_u'] for v in lst if v['ik'] == r['key'] and v['use'] and le(v['date_u'], x)]
        return max(ds) if ds else ''

    # ---------------------------------------------------------------- the entry book's own columns (as of 截止日期)
    def entry_contract(self, r):
        if not r['ok']:
            return None
        x = ASOF
        xd = edate(x, -r['term_u'])
        own, ownd = self.own(r, x), self.own(r, xd)
        ext, extd = self.ext(r, x), self.ext(r, xd)
        got = self.got(r, x)
        inv = self.invd(r, x)
        due_open = r['ocu'] if edate(OPEN - DAY, r['term_u']) <= x else 0
        out = dict(billed=xr(own + ext + r['ocu']), got=got, inv=inv)
        out['bal'] = xr(out['billed'] - got)
        out['od'] = xr(max(0, ownd + extd + due_open - got))
        out['uninv'] = '不要票' if not r['need_u'] else xr(own + ext + r['oiu'] - inv)
        out['lastinv'] = self.last_inv(r, x)
        out['lastmoney'] = self.last_money(r, x)
        if r['typ'] != 2:
            ret = 0 if (r['ret_bad'] or tx(r.get('status')) == '终止') else r['a5']
            out['ret'] = ret
            out['retl'] = 0 if not ret else xr(r['a5'] - min(r['a5'], max(0, got - (r['ocu'] + r['a1'] + r['a2'] + r['a3'] + r['a4']
                                                                                      - r['pre'] + ext))))
            if tx(r.get('status')) == '终止':
                out['left'] = xr(out['billed'] - got)
            else:
                out['left'] = xr(r['base'] - r['pre'] - (r['a5'] if r['ret_bad'] else 0) + ext + r['ocu'] - got)
            out['rd'] = r['d5'] or ''
            if r['typ'] == 1:
                i = r['i']
                cost = (sum(c['base'] for c in self.ca if c['xa_key'] == r['key'] and c['ok'])
                        + sum(p['amt_u'] for p in self.pj if p['use_k'] == r['key'] and p['ok']))
                out['cost'] = xr(cost)
                out['gp'] = xr(r['base'] + ext - out['cost'])
                pc = r['pc']
                done = pc and pc <= x
                out['pcd'] = pc or ''
                out['rin'] = xr(self.gross(r, x) + ext) if done else 0
                costs = (sum(c['gap'] for c in self.ca if c['xa_key'] == r['key'] and c['ok'] and c['lkt'] == 1)
                         + sum(p['amt_u'] for p in self.pj if p['at'] == 1 and p['ap'] == i and p['ok'] and p['date_u'] <= x)
                         + sum(z_['pa'] for z_ in self.zj if z_['fa'] == 1 and z_['fp'] == i and z_['lc'] == 8 and le(z_['date_u'], x))
                         + r['pcu'])
                out['rcost'] = xr(costs) if done else 0
        else:
            nb = self.wb_n(r, x)
            out.update(months=r['M'], total=xr(r['fee_u'] * r['M']), per=xr(r['fee_u'] * r['k']), nb=nb, cnt=r['cnt'],
                       cost=sum(p['amt_u'] for p in self.pj if p['use_k'] == r['key'] and p['ok']))
            if nb >= r['N']:
                out['next'] = ''
            elif r['tmu']:
                out['next'] = edate(r['S'], nb * r['k'])
            else:
                out['next'] = r['E'] if nb == r['N'] - 1 else edate(r['S'], (nb + 1) * r['k']) - DAY
            stopped = r.get('stop') and r['stop'] <= x and r['stop'] < r['end0']
            S, E = r['S'], r['E']
            out['state'] = ('未开始' if S > x else '已终止' if stopped else '已到期' if E < x else
                            f'快到期（{(E - x).days}天）' if (E - x).days <= WARN else '执行中')
            out['recog'] = max(0, self.wb_gross(r, x) - self.wb_gross(r, OPEN - DAY))
        return out

    def ca_gaps(self):
        for c in self.ca:
            extt = sum(t['amt_u'] for t in self.tz if t['ik'] == c['key'] and t['sd'] == 2 and le(t['date_u'], ASOF)) if c['ok'] else 0
            c['gap'] = xr(self.gross(c, ASOF) + extt) if c['ok'] else 0

    def entry_party(self, side, p):
        if not tx(p['name']):
            return None
        x = ASOF
        i = p['i']
        cons = [r for r in ((self.xa + self.wb) if side == 1 else self.ca) if r['ok'] and r['pi'] == i]
        sl = self.sf if side == 1 else self.pj
        mine = [s for s in sl if s['ok'] and s['pi'] == i]
        alone = [s for s in mine if not s['lt']]
        adj = [t for t in self.tz if t['ok'] and t['pi'] == i and t['sd'] == side]
        jys = [j for j in self.jy if j['ok'] and j['cus_i' if side == 1 else 'sup_i'] == i]
        jamt, jdue = ('rec_u', 'cdue') if side == 1 else ('pay_u', 'sdue')
        money = 'recv' if side == 1 else 'paid'
        pk = 'cus_i' if side == 1 else 'sup_i'
        got = sum(z_[money] for z_ in self.zj if z_[pk] == i and z_['date_u'] and z_['date_u'] <= x)
        ec = {id(r): self.entry_contract(r) for r in cons}
        billed = sum(ec[id(r)]['billed'] - r['ocu'] for r in cons)
        bal = (p['open'] + billed + sum(s['amt_u'] for s in alone if s['date_u'] <= x)
               + sum(t['amt_u'] for t in adj if not t['ink'] and t['date_u'] <= x) + sum(j[jamt] for j in jys if j['date_u'] <= x) - got)
        due = ((p['open'] if edate(OPEN - DAY, p['term_u']) <= x else 0) + sum(self.own(r, edate(x, -r['term_u'])) for r in cons)
               + sum(s['amt_u'] for s in mine if s['due'] <= x) + sum(t['amt_u'] for t in adj if t['due'] <= x)
               + sum(j[jamt] for j in jys if j[jdue] <= x) - got)
        ret = sum(ec[id(r)]['retl'] for r in cons if r['typ'] != 2)
        lst = self.xx if side == 1 else self.jx
        ninv = (p['inv0'] + sum(ec[id(r)]['billed'] - r['ocu'] for r in cons if r['need_u'])
                + sum(s['amt_u'] for s in alone if s['need_u'] and s['date_u'] <= x)
                + sum(t['amt_u'] for t in adj if not t['ink'] and t['need_u'] and t['date_u'] <= x)
                - sum(v['total'] for v in lst if v['party_i'] == i and v['use'] and v['date_u'] <= x))
        return dict(bal=xr(bal), od=xr(max(0, due)), ret=ret, ninv=xr(ninv))

    def entry_accounts(self):
        out = []
        for j, a in enumerate(self.acc, 1):
            if not a:
                out.append(None)
                continue
            out.append(xr(self.acc_open[j - 1] + sum(z_['net'] for z_ in self.zj if z_['acct_i'] == j and le(z_['date_u'], ASOF))
                          - sum(z_['net'] for z_ in self.zj if z_['peer_i'] == j and le(z_['date_u'], ASOF))))
        return out

    def entry_slips(self, side):
        sl = self.sf if side == 1 else self.pj
        money = 'recv' if side == 1 else 'paid'
        out = []
        for s in sl:
            o = dict(amt=s['amt_v'])
            if s['first'] and s['used']:
                o['stot'] = xr(sum(t['amt_u'] for t in sl if t['key'] == s['key'] and t['ok']))
                if not s['lt']:
                    o['got'] = sum(z_[money] for z_ in self.zj if z_['ik'] == s['key'] and le(z_['date_u'], ASOF))
                    tzk = sum(t['amt_u'] for t in self.tz if t['ik'] == s['key'] and t['sd'] == side and le(t['date_u'], ASOF))
                    o['sbal'] = xr(o['stot'] + tzk - o['got'])
            out.append(o)
        return out

    def entry_jy(self, r):
        if not r['ok']:
            return None
        key = r['key']
        paid = sum(z_['paid'] for z_ in self.zj if z_['ik'] == key and le(z_['date_u'], ASOF))
        got = sum(z_['recv'] for z_ in self.zj if z_['ik'] == key and le(z_['date_u'], ASOF))
        adj = lambda sd: sum(t['amt_u'] for t in self.tz if t['ik'] == key and t['sd'] == sd and le(t['date_u'], ASOF))
        lastd = lambda k: max([z_['date_u'] for z_ in self.zj if z_['ik'] == key and z_[k] != 0 and le(z_['date_u'], ASOF)] or [''],
                              key=lambda d: d if isinstance(d, D) else D(1900, 1, 1))
        up = xr(r['pay_u'] + adj(2) - paid)
        ug = xr(r['rec_u'] + adj(1) - got)
        state = ('已结清' if abs(up) < 0.005 and abs(ug) < 0.005 else '未付、未收' if abs(up) >= 0.005 and abs(ug) >= 0.005
                 else '未付' if abs(up) >= 0.005 else '未收')
        return dict(paid=paid, lastpay=lastd('paid'), upaid=up, got=got, lastrec=lastd('recv'), ugot=ug, state=state)
