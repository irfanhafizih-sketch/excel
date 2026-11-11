"""Independent Python model of the A088 entry book (every helper, auto column, 淡绿 default and tip of the rows the test fills).
Dates are Excel serial numbers here, the way the formulas see them. test088.py builds the report figures on top of it."""
import calendar
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP, ROUND_HALF_EVEN
from layout088 import *
from presets088 import CATS as PRE_CATS, COSTS as PRE_COSTS
import tdata088 as T

D = dt.date
EPOCH = D(1899, 12, 30)


# ============================================================================= Excel-like helpers
def xr(x, n=2):
    """Excel / LibreOffice ROUND: the value is first taken to 15 significant digits, then rounded half away from zero"""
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


def N(v):
    if isdate(v):
        return ser(v)
    return v if isnum(v) else 0


def day(n):
    return EPOCH + dt.timedelta(days=int(n))


def tx(v):
    """TRIM(v&""): the cell as Excel text (numbers without .0), outer spaces off and inner runs of spaces made one"""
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


def raw(v):
    """v&"" without the trim (what INDEX(…)&"" gives back)"""
    if v is None:
        return ''
    if isinstance(v, str):
        return v
    return tx(v)


def eq(a, b):
    return a.lower() == b.lower()


def first_pos(lst, v):
    """MATCH(v, lst, 0) of a non-empty text (1-based; 0 when blank or missing)"""
    if v == '':
        return 0
    for i, x in enumerate(lst, 1):
        if x != '' and eq(x, v):
            return i
    return 0


def count_eq(lst, v):
    return sum(1 for x in lst if x != '' and eq(x, v)) if v != '' else 0


def pct(v):
    return (v / 100 if v >= 1 else v) if isnum(v) and not isdate(v) else 0


def rate_of(v):
    if tx(v) == '':
        return ''
    if isnum(v):
        x = float(N(v))
    else:
        s = tx(v)
        try:
            x = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return ''
    return x / 100 if x >= 1 else x


def code_of(v, names):
    t = tx(v)
    return names.index(t) + 1 if t in names else 0


def numv(v):
    if isnum(v):
        return N(v)
    try:
        return float(tx(v).replace(',', '').replace('¥', ''))
    except ValueError:
        return 0


def datev(v):
    if isdate(v):
        return ser(v)
    if isnum(v):
        return int(v)
    s = tx(v).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-')
    s = s.split(' ')[0]
    try:
        y, m, d = (int(x) for x in s.split('-'))
        return ser(D(y, m, d))
    except ValueError:
        return ''


def search(needle, hay):
    """SEARCH(needle, hay) is a number: case-insensitive, * ? are wildcards, ~ escapes"""
    pat, i = '', 0
    while i < len(needle):
        ch = needle[i]
        if ch == '~' and i + 1 < len(needle):
            pat += re.escape(needle[i + 1])
            i += 2
            continue
        pat += '.*' if ch == '*' else '.' if ch == '?' else re.escape(ch)
        i += 1
    return re.search(pat, hay, re.I | re.S) is not None


def red(t):
    t = tx(t)
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def chain(pairs):
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


def eom(y, m):
    return D(y, m, calendar.monthrange(y, m)[1])


def edate(s, months):
    d0 = day(s)
    m = d0.month - 1 + months
    y, m = d0.year + m // 12, m % 12 + 1
    return ser(D(y, m, min(d0.day, calendar.monthrange(y, m)[1])))


def wild(s):
    return any(ch in s for ch in '*?~')


DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'
WILD_NOTE = '注意：名称里有 * ? ~（贴发票按名称对单位时会当通配符，最好改掉，或者填开票名称）'


def datechk(rawv, du, missing, before=None, open_=None):
    out = [(tx(rawv) != '' and du == 0, DATE_BAD), (du == 0, missing)]
    if before:
        out.append((du < open_, before))
    return out


def du_of(v):
    return int(N(v)) if isnum(v) else 0


def notnum(v):
    return tx(v) != '' and not isnum(v)


# ============================================================================= the model
class Model:
    def __init__(self, clean=False):
        self.clean = clean
        self.d = T.rows(clean)
        st = T.SETTINGS
        self.st = st
        self.open = ser(st['open']) if isnum(st['open']) else ser(D(2026, 1, 1))
        self.asof = ser(st['asof'])
        self.term = st['term'] if isnum(st['term']) and st['term'] >= 0 else 30
        self.need0 = 0 if tx(st['need']) == '不要' else 1
        self.remind = st['remind'] if isnum(st['remind']) and st['remind'] >= 0 else 30
        self.cap0 = N(st['cap0'])
        self.title = tx(st['name']) or CO
        self.masters()
        self.contracts()
        self.loans()
        self.cash()
        self.payables()
        self.progress()
        self.adjust()
        self.invoices()
        self.last_date = max([self.open - 1] + [r['date_u'] for lst in (self.zj, self.yf, self.cz, self.wt) for r in lst]
                             + [v['date_u'] for v in self.xx + self.jx if isnum(v['date_u'])])
        self.master_auto()

    # ------------------------------------------------------------------ masters
    def masters(self):
        self.acc = []
        for i in range(NA):
            p = T.ACCOUNTS[i] if i < len(T.ACCOUNTS) else (None,) * 5
            self.acc.append(dict(name=p[0], type=p[1], owner=p[2], open=p[3], note=p[4]))
        self.cats = []
        for i in range(NCAT):
            p = PRE_CATS[i] if i < len(PRE_CATS) else (None,) * 4
            self.cats.append(dict(name=p[0], type=p[1], cost=p[2], note=p[3]))
        self.costs = []
        for i in range(NK):
            p = PRE_COSTS[i] if i < len(PRE_COSTS) else (None,) * 3
            self.costs.append(dict(name=p[0], type=p[1], note=p[2]))
        self.cost_names = [tx(c['name']) for c in self.costs]
        for c in self.costs:
            c['kc'] = 0 if tx(c['name']) == '' else (1 if tx(c['type']) == '' else code_of(c['type'], COST_KINDS))
        self.cat_names = [tx(c['name']) for c in self.cats]
        for c in self.cats:
            c['ct'] = 0 if tx(c['name']) == '' else code_of(c['type'], CAT_TYPES)
            c['ck'] = first_pos(self.cost_names, tx(c['cost']))
        self.first_cat = [next((tx(c['name']) for c in self.cats if c['ct'] == t), '') for t in range(1, len(CAT_TYPES) + 1)]
        # 挂靠单位
        keys = ['name', 'inv_name', 'vat', 'vmode', 'fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt', 'base', 'open', 'contact', 'note']
        st = self.st
        self.gk = []
        for i in range(NH):
            p = T.HOSTS[i] if i < len(T.HOSTS) else (None,) * 15
            h = dict(zip(keys, p))
            used = tx(h['name']) != ''
            h['typed'] = {k for k in keys if p[keys.index(k)] is not None}
            for k in ('vat', 'fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt'):
                if h[k] is None:
                    h[k] = (st[k] if st[k] is not None else 0) if used else ''
            for k in ('vmode', 'base'):
                if h[k] is None:
                    h[k] = tx(st[k]) if used else ''
            h['nm_u'] = '' if not used else (tx(h['inv_name']) or tx(h['name']))
            h['vat_u'] = rate_of(h['vat']) if isinstance(rate_of(h['vat']), float) else 0
            cv = code_of(h['vmode'], VMODES)
            h['vmc'] = cv if cv else 1
            for k in ('fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt'):
                h[k + '_u'] = pct(h[k])
            h['bc'] = 2 if tx(h['base']) == '不含税' else 1
            h['used'] = used
            self.gk.append(h)
        self.gk_names = [tx(h['name']) for h in self.gk]
        self.gk_nm = [h['nm_u'] for h in self.gk]
        self.all_names = [tx(a['name']) for a in self.acc] + self.gk_names
        self.all_open = [N(a['open']) for a in self.acc] + [N(h['open']) for h in self.gk]
        self.acc_names = [tx(a['name']) for a in self.acc]
        # 工地
        self.gd = []
        for i in range(NS):
            p = T.SITES[i] if i < len(T.SITES) else (None,) * 7
            self.gd.append(dict(zip(GD_INPUT, p)))
        self.gd_names = [tx(s['name']) for s in self.gd]
        # 往来单位
        self.dw = []
        for i in range(NU):
            p = T.UNITS[i] if i < len(T.UNITS) else (None,) * 14
            self.dw.append(dict(zip(DW_INPUT, p)))
        self.dw_names = [tx(u['name']) for u in self.dw]
        for u in self.dw:
            used = tx(u['name']) != ''
            u['nm_u'] = '' if not used else (tx(u['inv_name']) or tx(u['name']))
            u['tc'] = code_of(u['typ'], UNIT_TYPES)
            u['site_i'] = first_pos(self.gd_names, tx(u['site']))
            u['cost_i'] = first_pos(self.cost_names, tx(u['cost']))
            nd = tx(u['need'])
            u['need_u'] = 1 if nd == '要' else 0 if nd == '不要' else self.need0
            u['term_u'] = u['term'] if isnum(u['term']) and u['term'] >= 0 else self.term
        self.dw_nm = [u['nm_u'] for u in self.dw]
        for s in self.gd:
            s['own_i'] = first_pos(self.dw_names, tx(s['owner']))

    # ------------------------------------------------------------------ 合同台账
    def contracts(self):
        self.ht = []
        rows = self.d['ht']
        for i in range(NC):
            p = rows[i] if i < len(rows) else {}
            c = {k: p.get(k) for k in HT_INPUT + HT_CALC}
            c['hint'] = p.get('hint')
            c['i'] = i + 1
            used = any(tx(c[k]) != '' for k in ('site', 'no', 'name', 'host'))
            c['key'] = '' if tx(c['name']) == '' else '#' + tx(c['name'])
            c['site_i'] = first_pos(self.gd_names, tx(c['site']))
            c['host_i'] = first_pos(self.gk_names, tx(c['host']))
            if 'owner' not in p:
                c['owner'] = raw(self.gd[c['site_i'] - 1]['owner']) if (used and c['site_i'] > 0) else ''
            h = self.gk[c['host_i'] - 1] if c['host_i'] else None
            if 'vat' not in p:
                c['vat'] = h['vat_u'] if h else ''
            if 'gl' not in p:
                c['gl'] = h['gl_u'] if h else ''
            c['own_i'] = first_pos(self.dw_names, tx(c['owner']))
            ro = rate_of(c['vat'])
            c['vat_u'] = ro if isinstance(ro, float) else 0
            c['gl_u'] = pct(c['gl'])
            for k in '1234':
                c['rp' + k] = pct(c['r' + k])
            c['rel'] = edate(int(N(c['acc'])), int(c['wm'])) if (isnum(c['acc']) and isnum(c['wm']) and c['wm'] > 0) else 0
            c['samt_u'] = c['samt'] if isnum(c['samt']) else -1
            c['acc_u'] = du_of(c['acc'])
            c['due_u'] = du_of(c['due'])
            c['accb_u'] = 1 if tx(c['accb']) == '是' else 0
            c['setb_u'] = 1 if tx(c['setb']) == '是' else 0
            c['used'] = used
            self.ht.append(c)
        keys = [c['key'] for c in self.ht]
        for c in self.ht:
            c['first'] = 1 if (c['key'] != '' and first_pos(keys, c['key']) == c['i']) else 0
            c['oh'] = c['own_i'] * 100 + c['host_i'] if (c['first'] and c['own_i'] > 0 and c['host_i'] > 0) else 0
        self.ht_keys = keys
        self.ht_names = [raw(c['name']) for c in self.ht]
        for c in self.ht:
            c['ohn'] = 0 if c['oh'] == 0 else sum(1 for x in self.ht if x['oh'] == c['oh'])
            c['on'] = sum(1 for x in self.ht if x['own_i'] == c['own_i'] and x['first']) if (c['first'] and c['own_i'] > 0) else 0
        for h_i, h in enumerate(self.gk, 1):
            s1 = next((c['site_i'] for c in self.ht if c['host_i'] == h_i), 0)
            h['s1'] = s1
            h['su'] = 0 if s1 == 0 else (s1 if not any(c['host_i'] == h_i and c['first'] and c['site_i'] != s1 for c in self.ht) else 0)

    def uniq_contract(self, u, h):
        """the 淡绿 contract of an owner row ("" unless exactly one)"""
        if h > 0:
            oh = u * 100 + h
            hits = [c for c in self.ht if c['oh'] == oh]
            return self.ht_names[self.ht.index(hits[0])] if len(hits) == 1 else ''
        if sum(1 for c in self.ht if c['own_i'] == u and c['first']) == 1:
            k = next(c for c in self.ht if c['own_i'] == u)
            return self.ht_names[k['i'] - 1]
        return ''

    def ckey_pos(self, v):
        return first_pos(self.ht_keys, '#' + tx(v)) if tx(v) != '' else 0

    # ------------------------------------------------------------------ 借款
    def loans(self):
        self.jk = []
        rows = self.d['jk']
        for j in range(NJ):
            p = rows[j] if j < len(rows) else {}
            l_ = {k: p.get(k) for k in JK_INPUT}
            l_['hint'] = p.get('hint')
            l_['j'] = j + 1
            l_['key'] = '' if tx(l_['no']) == '' else '#' + tx(l_['no'])
            l_['u_i'] = first_pos(self.dw_names, tx(l_['who']))
            l_['tc'] = code_of(l_['typ'], LOAN_TYPES)
            l_['due_u'] = du_of(l_['due'])
            l_['date_u'] = du_of(l_['date'])
            self.jk.append(l_)
        keys = [l_['key'] for l_ in self.jk]
        for l_ in self.jk:
            l_['first'] = 1 if (l_['key'] != '' and first_pos(keys, l_['key']) == l_['j']) else 0
        self.jk_keys = keys

    def loan_pos(self, v):
        return first_pos(self.jk_keys, '#' + tx(v)) if tx(v) != '' else 0

    def site_name(self, s):
        return raw(self.gd[s - 1]['name']) if s > 0 else ''

    # ------------------------------------------------------------------ 资金台帐
    def cash(self):
        self.zj = []
        rows = self.d['zj']
        for i, p in enumerate(rows, 1):
            z = {k: p.get(k) for k in ZJ_INPUT}
            z['typed'] = {k for k in ZJ_CALC if k in p and p[k] is not None}
            z['hint'] = p.get('hint')
            z['i'] = i
            z['date_u'] = du_of(z['date'])
            a = first_pos(self.all_names, tx(z['acct']))
            z['acct_i'] = a
            pa = first_pos(self.all_names, tx(z['peer']))
            z['peer_i'] = 0 if pa == a else pa
            z['u_i'] = first_pos(self.dw_names, tx(z['unit']))
            z['ut'] = self.dw[z['u_i'] - 1]['tc'] if z['u_i'] else 0
            rh = a - HOFF if a > HOFF else (z['peer_i'] - HOFF if z['peer_i'] > HOFF else 0)
            z['rh'] = rh
            z['ht'] = p['ht'] if 'ht' in z['typed'] else (self.uniq_contract(z['u_i'], rh) if z['ut'] == 1 else '')
            ci = self.ckey_pos(z['ht'])
            z['c_i'] = ci
            z['ch'] = self.ht[ci - 1]['host_i'] if ci else 0
            if 'site' in z['typed']:
                z['site'] = p['site']
            elif ci > 0:
                cs = self.ht[ci - 1]['site_i']
                z['site'] = self.site_name(cs) if cs > 0 else ''
            elif z['u_i'] > 0 and self.dw[z['u_i'] - 1]['site_i'] > 0:
                z['site'] = self.site_name(self.dw[z['u_i'] - 1]['site_i'])
            elif rh > 0 and self.gk[rh - 1]['su'] > 0:
                z['site'] = self.site_name(self.gk[rh - 1]['su'])
            else:
                z['site'] = ''
            z['s_raw'] = first_pos(self.gd_names, tx(z['site']))
            z['s_i'] = self.ht[ci - 1]['site_i'] if ci > 0 else z['s_raw']
            ft = lambda t: self.first_cat[t - 1]
            ut = z['ut']
            if 'cat' in z['typed']:
                z['cat'] = p['cat']
            elif tx(z['peer']) != '':
                z['cat'] = ft(6)
            elif ut == 1:
                z['cat'] = ft(1) if N(z['inc']) > 0 else ''
            elif ut in (2, 3):
                z['cat'] = ft(2)
            elif ut == 4:
                z['cat'] = ft(7) if N(z['out']) > 0 else ft(8)
            elif ut == 5:
                z['cat'] = ft(11)
            elif tx(z['site']) != '' and 0 < a <= HOFF:
                z['cat'] = ft(3)
            else:
                z['cat'] = ''
            z['cat_i'] = first_pos(self.cat_names, tx(z['cat']))
            z['ct'] = self.cats[z['cat_i'] - 1]['ct'] if z['cat_i'] else 0
            ct = z['ct']
            if 'cost' in z['typed']:
                z['cost'] = p['cost']
            elif ct in (3, 4):
                ud = self.dw[z['u_i'] - 1]['cost_i'] if z['u_i'] else 0
                cd = self.cats[z['cat_i'] - 1]['ck'] if z['cat_i'] else 0
                z['cost'] = raw(self.costs[ud - 1]['name']) if (z['u_i'] > 0 and ud > 0) else (
                    raw(self.costs[cd - 1]['name']) if (z['cat_i'] > 0 and cd > 0) else '')
            else:
                z['cost'] = ''
            z['k_i'] = first_pos(self.cost_names, tx(z['cost']))
            z['kk'] = self.costs[z['k_i'] - 1]['kc'] if z['k_i'] else 0
            lm = self.loan_pos(z['loan'])
            if tx(z['loan']) == '' or lm == 0:
                z['l_i'] = 0
            else:
                l_ = self.jk[lm - 1]
                okt = (l_['tc'] == 1 and ct in (7, 8)) or (l_['tc'] == 2 and ct in (9, 10))
                z['l_i'] = lm if (l_['u_i'] == z['u_i'] and okt) else 0
            inc, out = z['inc'], z['out']
            numok = (inc is None or isnum(inc)) and (out is None or isnum(out))
            z['ok'] = 1 if (z['date_u'] >= self.open and a > 0 and (N(inc) != 0 or N(out) != 0) and (N(inc) == 0 or N(out) == 0)
                            and numok) else 0
            z['net'] = (N(inc) - N(out)) if z['ok'] else 0
            gh_raw = a - HOFF if a > HOFF else z['ch']
            if not z['ok']:
                cls = 0
            elif z['peer_i'] > 0:
                cls = 6
            elif ct == 1 and ci > 0:
                cls = 1
            elif ct == 2 and z['u_i'] > 0:
                cls = 2
            elif ct == 3 and z['s_i'] > 0 and z['k_i'] > 0:
                cls = 3
            elif ct == 4 and z['k_i'] > 0:
                cls = 4
            elif ct == 5 and gh_raw > 0:
                cls = 5
            elif 7 <= ct <= 11 and z['u_i'] > 0:
                cls = ct
            elif ct >= 12:
                cls = ct
            else:
                cls = 0
            z['cls'] = cls
            z['gh'] = gh_raw if cls == 5 else 0
            z['dz'] = (1 if cls == 2 else (2 if z['kk'] == 2 else 1) if cls == 3 else 3 if cls in (4, 7, 10, 11, 0) else 0) if a > HOFF else 0
            pi = z['peer_i']
            if cls != 6:
                z['hx'], z['hh'] = 0, 0
            elif a > HOFF and pi <= HOFF:
                z['hx'], z['hh'] = z['net'], a - HOFF
            elif a <= HOFF and pi > HOFF:
                z['hx'], z['hh'] = -z['net'], pi - HOFF
            else:
                z['hx'], z['hh'] = 0, 0
            z['zkey'] = z['date_u'] * SKM + OFF_ZJ + i if z['ok'] else 0
            un, st_, ht_, pe, ca, co, lo = (tx(z[k]) for k in ('unit', 'site', 'ht', 'peer', 'cat', 'cost', 'loan'))
            empty = all(tx(z[k]) == '' for k in ('date', 'acct', 'memo', 'inc', 'out', 'unit', 'peer', 'loan', 'no', 'note'))
            pairs = datechk(z['date'], z['date_u'], '没填日期', '（开账以前的，不算：开账那天的余额填在账户、挂靠单位的期初余额）', self.open) + [
                (tx(z['acct']) == '', '账户没选（自己的账户或者挂靠单位）'),
                (a == 0, '账户不在【基础资料】的账户表、也不是【挂靠单位】'),
                (notnum(inc) or notnum(out), '金额要填数字'),
                (N(inc) != 0 and N(out) != 0, '一行只填收入或支出一边'),
                (N(inc) == 0 and N(out) == 0, '没填金额'),
                (pe != '' and pi == 0, '对方账户不对（不在账户表、挂靠单位，或者跟本账户一样）'),
                (ca == '', '收支类别没选'),
                (z['cat_i'] == 0, '收支类别不在【基础资料】的收支类别表'),
                (un != '' and z['u_i'] == 0, '往来单位不在【往来单位】表'),
                (st_ != '' and z['s_i'] == 0, '工地不在【工地】表'),
                (ht_ != '' and ci == 0, '合同不在【合同台账】'),
                (co != '' and z['k_i'] == 0, '成本分类不在【基础资料】的成本分类表'),
                (lo != '' and z['l_i'] == 0, '借款编号不对（【借款】里没有，或者对方、借出借入对不上）'),
                (ct == 6 and pi == 0, '内部转账要选对方账户'),
                (pi > 0 and ct != 6, '填了对方账户的，收支类别要选内部转账'),
                (ct == 1 and ci == 0, '收工程款要填合同'),
                (ct == 2 and z['u_i'] == 0, '付供应商款要填往来单位'),
                (ct == 3 and z['s_i'] == 0, '工地费用要填工地'),
                (ct in (3, 4) and z['k_i'] == 0, '要选成本分类'),
                (ct == 5 and gh_raw == 0, '挂靠单位扣的管理费税费：账户选那个挂靠单位（或者填合同）'),
                (7 <= ct <= 11 and z['u_i'] == 0, '借款、往来款要填往来单位'),
                (ci > 0 and st_ != '' and z['s_raw'] != z['s_i'], '注意：工地跟合同的工地不一样（按合同的工地算）'),
                (ct == 1 and a > HOFF and z['ch'] > 0 and a - HOFF != z['ch'], '注意：收款的挂靠单位跟合同的挂靠单位不一样'),
                (ct == 1 and N(out) > 0, '注意：收工程款记在支出（退给业主的？）'),
                (ct == 2 and ut == 1, '注意：付给业主的钱一般不是付供应商款'),
                (ct == 2 and z['s_i'] == 0, '注意：没填工地（应付照样冲，工地的应付对不上）'),
                (ct == 3 and z['kk'] == 3, '注意：成本分类是公司费用，记在工地上'),
                (ct == 4 and z['s_i'] > 0, '注意：公司费用不算工地成本（工地不用填）'),
                (ct == 5 and z['s_i'] == 0, '注意：没填工地（扣的管理费税费算在没分工地）'),
                (ct == 5 and N(inc) > 0, '注意：扣管理费税费记在收入（退回来的？）'),
                (ct in (7, 10) and N(inc) > 0, '注意：借出款、归还借款一般记支出'),
                (ct in (8, 9) and N(out) > 0, '注意：收回借款、借入款一般记收入'),
                (pi > 0 and a > HOFF and pi > HOFF, '注意：两个挂靠单位之间转钱（不算我方转入、转回）'),
                (pi > 0 and (a > HOFF or pi > HOFF) and z['s_i'] == 0, '注意：跟挂靠单位转钱没填工地（工地表里算在没分工地）'),
                (a > HOFF and ct in (13, 14), '注意：股东的钱一般不经过挂靠单位'),
            ]
            z['tip'] = '' if empty else chain(pairs)
            self.zj.append(z)
        # running balance per account
        run = {}
        for z in self.zj:
            if z['ok']:
                a = z['acct_i']
                tot = self.all_open[a - 1] + sum(y['net'] for y in self.zj[:z['i']] if y['acct_i'] == a) \
                    - sum(y['net'] for y in self.zj[:z['i']] if y['peer_i'] == a)
                z['bal'] = xr(tot)
            else:
                z['bal'] = ''

    # ------------------------------------------------------------------ 应付登记
    def payables(self):
        self.yf = []
        for i, p in enumerate(self.d['yf'], 1):
            y = {k: p.get(k) for k in YF_INPUT}
            typed = {k for k in YF_CALC if k in p and p[k] is not None}
            y['hint'] = p.get('hint')
            y['i'] = i
            y['date_u'] = du_of(y['date'])
            u = first_pos(self.dw_names, tx(y['unit']))
            y['u_i'] = u
            ci = self.ckey_pos(y['ht'])
            y['c_i'] = ci
            uu = self.dw[u - 1] if u else None
            if 'site' in typed:
                y['site'] = p['site']
            elif ci > 0:
                cs = self.ht[ci - 1]['site_i']
                y['site'] = self.site_name(cs) if cs > 0 else ''
            elif u > 0 and uu['site_i'] > 0:
                y['site'] = self.site_name(uu['site_i'])
            else:
                y['site'] = ''
            y['cost'] = p['cost'] if 'cost' in typed else (raw(self.costs[uu['cost_i'] - 1]['name']) if (u > 0 and uu['cost_i'] > 0) else '')
            if 'amt' in typed:
                y['amt'] = p['amt']
            else:
                y['amt'] = xr(y['qty'] * y['price']) if (isnum(y['qty']) and isnum(y['price'])) else ''
            y['need'] = p['need'] if 'need' in typed else (('要' if uu['need_u'] == 1 else '不要') if u > 0 else '')
            y['s_raw'] = first_pos(self.gd_names, tx(y['site']))
            y['s_i'] = self.ht[ci - 1]['site_i'] if ci > 0 else y['s_raw']
            y['k_i'] = first_pos(self.cost_names, tx(y['cost']))
            y['kk'] = self.costs[y['k_i'] - 1]['kc'] if y['k_i'] else 0
            nd = tx(y['need'])
            qn, pn, an = isnum(y['qty']), isnum(y['price']), isnum(y['amt'])
            empty = all(tx(y[k]) == '' for k in ('date', 'unit', 'ht', 'content', 'qty', 'price', 'amt', 'dzno', 'note'))
            pairs = datechk(y['date'], y['date_u'], '没填日期', '（开账以前的，不算：开账那天欠的填在【往来单位】的期初应付）', self.open) + [
                (tx(y['unit']) == '', '往来单位没填'),
                (u == 0, '往来单位不在【往来单位】表'),
                (tx(y['site']) != '' and y['s_raw'] == 0, '工地不在【工地】表'),
                (tx(y['ht']) != '' and ci == 0, '合同不在【合同台账】'),
                (tx(y['cost']) == '', '成本分类没选'),
                (y['k_i'] == 0, '成本分类不在【基础资料】的成本分类表'),
                ((tx(y['qty']) != '' and not qn) or (tx(y['price']) != '' and not pn) or (tx(y['amt']) != '' and not an), '数量、单价、金额要填数字'),
                (N(y['amt']) == 0, '没有金额（填数量和单价，或者直接填金额）'),
                (nd not in ('', '要', '不要'), '要发票填 要 或 不要'),
                (ci > 0 and tx(y['site']) != '' and y['s_raw'] != y['s_i'], '注意：工地跟合同的工地不一样（按合同的工地算）'),
                (y['s_i'] == 0, '注意：没填工地（算公司费用）'),
                (y['kk'] == 3, '注意：成本分类是公司费用，记在工地上'),
                ((self.dw[max(1, u) - 1]['tc']) == 1, '注意：业主一般不登应付'),
                (qn and pn and an and abs(N(y['amt']) - xr(N(y['qty']) * N(y['price']))) > 0.05, '注意：金额≠数量×单价（金额是手填的？）'),
                (N(y['amt']) < 0, '（负数：退货、扣款，冲减应付和成本）'),
            ]
            y['tip'] = '' if empty else chain(pairs)
            y['err'] = 1 if red(y['tip']) else 0
            y['ok'] = 1 if (y['date_u'] >= self.open and not y['err']) else 0
            y['amt_u'] = N(y['amt']) if y['ok'] else 0
            y['need_u'] = 0 if not y['ok'] else (1 if nd == '要' else 0 if nd == '不要' else (uu['need_u'] if u > 0 else 1))
            y['ykey'] = y['date_u'] * SKM + OFF_YF + i if y['ok'] else 0
            self.yf.append(y)

    # ------------------------------------------------------------------ 产值确认
    def progress(self):
        self.cz = []
        for i, p in enumerate(self.d['cz'], 1):
            c = {k: p.get(k) for k in CZ_INPUT}
            typed = {k for k in CZ_CALC if k in p and p[k] is not None}
            c['hint'] = p.get('hint')
            c['i'] = i
            c['date_u'] = du_of(c['date'])
            ci = self.ckey_pos(c['ht'])
            c['c_i'] = ci
            hc = self.ht[ci - 1] if ci else None
            for k, rk in (('t1', 'rp1'), ('t2', 'rp2'), ('t3', 'rp3'), ('t4', 'rp4')):
                if k in typed:
                    c[k] = p[k]
                elif ci > 0 and isnum(c['qv']):
                    c[k] = '' if hc[rk] == 0 else xr(c['qv'] * hc[rk])
                else:
                    c[k] = ''
            c['s_i'] = hc['site_i'] if ci else 0
            c['h_i'] = hc['host_i'] if ci else 0
            c['site'] = self.site_name(c['s_i']) if c['s_i'] > 0 else ''
            nums = [c[k] for k in ('ded', 't1', 't2', 't3', 't4', 'wage')]
            empty = all(tx(c[k]) == '' for k in ('date', 'ht', 'period', 'qv', 'ded', 'wage', 'note'))
            qv_ok = isnum(c['qv'])
            net_ = N(c['qv']) - N(c['ded']) - (N(c['t1']) + N(c['t2']) + N(c['t3']) + N(c['t4']))
            pairs = datechk(c['date'], c['date_u'], '没填日期', '（开账以前的，不算：开账时的累计产值填在【合同台账】）', self.open) + [
                (tx(c['ht']) == '', '合同没填'),
                (ci == 0, '合同不在【合同台账】'),
                (not qv_ok, '本期确认产值要填数字'),
                (any(notnum(x) for x in nums), '金额要填数字'),
                (N(c['wage']) > N(c['qv']), '注意：农民工资比产值还多'),
                (net_ < 0, '注意：应收进度款是负数'),
            ]
            c['tip'] = '' if empty else chain(pairs)
            c['err'] = 1 if red(c['tip']) else 0
            c['ok'] = 1 if (c['date_u'] >= self.open and not c['err']) else 0
            c['arp'] = xr(net_) if c['ok'] else ''
            c['q_u'] = N(c['qv']) if c['ok'] else 0
            c['x_u'] = N(c['ded']) if c['ok'] else 0
            c['t_u'] = (N(c['t1']) + N(c['t2']) + N(c['t3']) + N(c['t4'])) if c['ok'] else 0
            c['w_u'] = N(c['wage']) if c['ok'] else 0
            self.cz.append(c)

    # ------------------------------------------------------------------ 往来调整
    def adjust(self):
        self.wt = []
        for i, p in enumerate(self.d['wt'], 1):
            w = {k: p.get(k) for k in WT_INPUT}
            typed = {k for k in WT_CALC if k in p and p[k] is not None}
            w['hint'] = p.get('hint')
            w['i'] = i
            w['date_u'] = du_of(w['date'])
            w['tc'] = code_of(w['typ'], WT_TYPES)
            ci = self.ckey_pos(w['ht'])
            w['c_i'] = ci
            w['ch'] = self.ht[ci - 1]['host_i'] if ci else 0
            u = first_pos(self.dw_names, tx(w['unit']))
            w['u_i'] = u
            w['ut'] = self.dw[u - 1]['tc'] if u else 0
            if 'site' in typed:
                w['site'] = p['site']
            elif ci > 0:
                cs = self.ht[ci - 1]['site_i']
                w['site'] = self.site_name(cs) if cs > 0 else ''
            elif u > 0 and self.dw[u - 1]['site_i'] > 0:
                w['site'] = self.site_name(self.dw[u - 1]['site_i'])
            else:
                w['site'] = ''
            w['s_raw'] = first_pos(self.gd_names, tx(w['site']))
            w['s_i'] = self.ht[ci - 1]['site_i'] if ci > 0 else w['s_raw']
            w['k_i'] = first_pos(self.cost_names, tx(w['cost']))
            w['kk'] = self.costs[w['k_i'] - 1]['kc'] if w['k_i'] else 0
            w['fxc'] = code_of(w['fx'], FX_NAMES)
            tc = w['tc']
            lm = self.loan_pos(w['loan'])
            if tx(w['loan']) == '' or lm == 0:
                w['l_i'] = 0
            else:
                l_ = self.jk[lm - 1]
                w['l_i'] = lm if (l_['u_i'] == u and l_['tc'] == 1 and tc in (3, 6)) else 0
            ht_, un, st_, co, fx, lo = (tx(w[k]) for k in ('ht', 'unit', 'site', 'cost', 'fx', 'loan'))
            empty = all(tx(w[k]) == '' for k in ('date', 'typ', 'ht', 'unit', 'cost', 'fx', 'loan', 'amt', 'note'))
            pairs = datechk(w['date'], w['date_u'], '没填日期', '（开账以前的，不算）', self.open) + [
                (tx(w['typ']) == '', '调整类型没选'),
                (tc == 0, '调整类型只选 业主代付、挂靠费税调整、借款抵扣、往来抵账、坏账核销（工程款／借款）、保证金释放'),
                (notnum(w['amt']), '金额要填数字'),
                (N(w['amt']) == 0, '没填金额'),
                (ht_ != '' and ci == 0, '合同不在【合同台账】'),
                (un != '' and u == 0, '往来单位不在【往来单位】表'),
                (st_ != '' and w['s_raw'] == 0, '工地不在【工地】表'),
                (co != '' and w['k_i'] == 0, '成本分类不在【基础资料】的成本分类表'),
                (lo != '' and w['l_i'] == 0, '借款编号不对（【借款】里没有，或者不是这个人借出去的）'),
                (tc in (1, 2, 5, 7) and ci == 0, '这个调整类型要填合同'),
                (tc in (3, 4, 6) and u == 0, '这个调整类型要填往来单位'),
                (tc == 1 and u == 0 and w['k_i'] == 0, '业主代付没填往来单位的，要选成本分类（直接算工地成本）'),
                (tc == 2 and w['fxc'] == 0, '挂靠费税调整要选费税项目'),
                (fx != '' and tc != 2, '注意：费税项目只有挂靠费税调整才用'),
                (tc == 1 and u > 0 and w['k_i'] > 0, '注意：填了往来单位就冲他的应付，成本分类用不到'),
                (tc == 3 and w['k_i'] > 0 and w['s_i'] == 0, '（借款抵扣：算公司费用）'),
                (N(w['amt']) < 0, '注意：金额是负数（反方向调整）'),
            ]
            w['tip'] = '' if empty else chain(pairs)
            w['err'] = 1 if red(w['tip']) else 0
            w['ok'] = 1 if (w['date_u'] >= self.open and not w['err']) else 0
            X = N(w['amt']) if w['ok'] else 0
            w['X'] = X
            w['e_rcv'] = X if tc == 1 else 0
            w['e_ap'] = -X if ((tc == 1 and u > 0) or (tc == 3 and w['k_i'] == 0) or tc == 4) else 0
            w['e_cost'] = X if ((tc == 1 and u == 0) or (tc == 3 and w['k_i'] > 0)) else 0
            w['e_fee'] = X if tc == 2 else 0
            w['e_ln'] = -X if tc in (3, 6) else 0
            w['e_wl'] = -X if tc == 4 else 0
            w['e_wo'] = X if tc == 5 else 0
            w['e_rel'] = X if tc == 7 else 0
            w['e_bad'] = X if tc in (5, 6) else 0
            w['wkey'] = w['date_u'] * SKM + OFF_WT + i if w['ok'] else 0
            self.wt.append(w)

    # ------------------------------------------------------------------ 销项发票、进项发票
    def _paste(self, rows, kind):
        out = []
        pos = dict(T_FP_DEFAULT)
        seen_keys, used_nos = [], []
        hdr_names = FP_NAMES
        all_rows = []
        for i, r in enumerate(rows):
            cells = list(r['cells']) + [None] * (27 - len(r['cells']))
            is_hdr = ('开票日期' in [tx(c) for c in cells] and (('金额' in [tx(c) for c in cells]) or ('价税合计' in [tx(c) for c in cells])))
            if is_hdr:
                txts = [c if isinstance(c, str) else None for c in cells]
                for k in FP_POS:
                    p_ = 0
                    for nm_ in FP_NAMES[k]:
                        if nm_ in txts:
                            p_ = txts.index(nm_) + 1
                            break
                    pos[k] = p_
            v = lambda k: (cells[pos[k] - 1] if pos[k] > 0 and cells[pos[k] - 1] is not None else '') if pos[k] > 0 else ''
            q = dict(i=i + 1, hint=r.get('hint'), pick=r.get('pick'), spick=r.get('spick'), is_hdr=1 if is_hdr else 0, cells=cells)
            if is_hdr:
                no_t = ''
            else:
                no_t = tx(v('no')) if raw(v('no')) != '' else tx(raw(v('code')) + raw(v('no2')))
            q['no'] = '' if is_hdr else ('#' + no_t if no_t else '')
            q['sell'] = '' if is_hdr else tx(v('sell'))
            q['buy'] = '' if is_hdr else tx(v('buy'))
            q['status'] = '' if is_hdr else tx(v('status'))
            q['goods'] = '' if is_hdr else tx(v('goods'))
            q['rtxt'] = '' if is_hdr else tx(v('rate'))
            q['fmt'] = '明细' if pos['goods'] > 0 else '基础'
            amt0, tax0, tot0 = numv(v('amt')), numv(v('tax')), numv(v('total'))
            q['data'] = 0 if is_hdr else (1 if (q['no'] != '' and (amt0 != 0 or tax0 != 0 or tot0 != 0)) else 0)
            q['date_u'] = datev(v('date')) if q['data'] else ''
            q['amt'] = amt0 if q['data'] else ''
            q['tax'] = tax0 if q['data'] else ''
            q['total'] = (tot0 if pos['total'] > 0 else amt0 + tax0) if q['data'] else ''
            q['dkey'] = (f"{q['no']}|{q['goods']}|{N(q['amt']):.2f}|{N(q['tax']):.2f}") if q['data'] else ''
            ro = rate_of(q['rtxt'])
            q['rate'] = '' if not q['data'] else (ro if isinstance(ro, float) else ('' if N(q['amt']) == 0 else xr(N(q['tax']) / N(q['amt']), 3)))
            all_rows.append(q)
        for q in all_rows:
            prev = all_rows[:q['i'] - 1]
            dup = q['dkey'] != '' and any(p['dkey'] == q['dkey'] for p in prev)
            basic = q['fmt'] == '明细' and any(p['no'] == q['no'] and p['fmt'] == '基础' and p['data'] for p in all_rows)
            void = '作废' in q['status']
            q['dup'], q['basic'], q['void'] = dup, basic, void
            if not q['data']:
                q['use'] = 0
            elif not isnum(q['date_u']):
                q['use'] = 0
            elif q['date_u'] < self.open:
                q['use'] = 0
            elif void or dup or basic:
                q['use'] = 0
            else:
                q['use'] = 1
        for q in all_rows:
            prev = all_rows[:q['i'] - 1]
            q['first'] = 1 if (q['use'] and not any(p['no'] == q['no'] and p['use'] for p in prev)) else 0
        return all_rows

    def _match(self, name, lst, inv_lst):
        if name == '':
            return 0
        k = first_pos(inv_lst, name) or first_pos(lst, name)
        if k:
            return k
        hit = 0
        for j, x in enumerate(lst, 1):
            if len(x) >= 2 and search(x, name):
                hit = j
        return hit

    def invoices(self):
        self.xx = self._paste(self.d['xx'], '销项')
        for q in self.xx:
            pk = tx(q['pick'])
            q['h_i'] = self._match(q['sell'], self.gk_names, self.gk_nm) if q['data'] else 0
            q['o_i'] = self._match(q['buy'], self.dw_names, self.dw_nm) if q['data'] else 0
            if not q['data']:
                ci = 0
            elif pk != '':
                ci = self.ckey_pos(q['pick'])
            elif q['h_i'] > 0 and q['o_i'] > 0:
                oh = q['o_i'] * 100 + q['h_i']
                hits = [c for c in self.ht if c['oh'] == oh]
                ci = hits[0]['i'] if len(hits) == 1 else 0
            else:
                ci = 0
            q['c_i'] = ci
            c = self.ht[ci - 1] if ci else None
            q['s_i'] = c['site_i'] if ci else 0
            q['ch'] = c['host_i'] if ci else 0
            q['ht'] = self.ht_names[ci - 1] if ci else ''
            q['host'] = raw(self.gk[q['ch'] - 1]['name']) if q['ch'] else (raw(self.gk[q['h_i'] - 1]['name']) if q['h_i'] else '')
            q['owner'] = raw(self.dw[q['o_i'] - 1]['name']) if q['o_i'] else ''
            live = q['use'] == 1 and ci > 0 and q['ch'] > 0
            q['live'] = live
            h = self.gk[max(1, q['ch']) - 1]
            q['base'] = (N(q['amt']) if h['bc'] == 2 else N(q['total'])) if live else 0
            cvat = self.ht[max(1, ci) - 1]['vat_u']
            if live:
                q['vat'] = xr([N(q['tax']), N(q['total']) / (1 + cvat) * cvat, 0][h['vmc'] - 1])
            else:
                q['vat'] = 0
            q['fj'] = xr(q['vat'] * h['fj_u'])
            for k in ('yh', 'qs', 'yj', 'sl', 'qt'):
                q[k] = xr(q['base'] * h[k + '_u'])
            q['gl'] = xr(q['base'] * self.ht[max(1, ci) - 1]['gl_u'])
            q['fee'] = sum(q[k] for k in FX_KEYS) if live else ''
            q['xkey'] = q['date_u'] * SKM + OFF_XX + q['i'] if live else 0
            if q['is_hdr']:
                q['tip'] = '（表头）'
            elif not q['data']:
                q['tip'] = ''
            else:
                q['tip'] = chain([
                    (not isnum(q['date_u']), '开票日期认不出来（这行不算）'),
                    (isnum(q['date_u']) and q['date_u'] < self.open, '（开账以前开的票，不算）'),
                    (q['void'], '（作废的票，不算）'),
                    (q['dup'], '（重复贴的，不算）'),
                    (q['basic'], '（这张票的基础信息已经贴了，明细不重复算）'),
                    (pk != '' and ci == 0, '手选的合同不在【合同台账】'),
                    (pk == '' and q['h_i'] == 0, '销方名称对不上挂靠单位：在【挂靠单位】填开票名称，或者在「对应合同」手选'),
                    (pk == '' and q['o_i'] == 0, '购方名称对不上业主：在【往来单位】填开票名称，或者在「对应合同」手选'),
                    (ci == 0, '这家挂靠单位和这个业主有好几份合同（或者没有）：在「对应合同」手选'),
                    (pk != '' and q['h_i'] > 0 and q['h_i'] != q['ch'], '注意：销方不是这份合同的挂靠单位'),
                    (pk != '' and q['o_i'] > 0 and q['o_i'] != self.ht[max(1, ci) - 1]['own_i'], '注意：购方不是这份合同的业主'),
                    (abs(N(q['amt']) + N(q['tax']) - N(q['total'])) > 0.05, '注意：金额＋税额≠价税合计'),
                ])
        self.jx = self._paste(self.d['jx'], '进项')
        for q in self.jx:
            pk, sp = tx(q['pick']), tx(q['spick'])
            if not q['data']:
                u = 0
            elif pk != '':
                u = first_pos(self.dw_names, pk)
            else:
                u = self._match(q['sell'], self.dw_names, self.dw_nm)
            q['u_i'] = u
            if not q['data']:
                s = 0
            elif sp != '':
                s = first_pos(self.gd_names, sp)
            else:
                s = self.dw[u - 1]['site_i'] if u else 0
            q['s_i'] = s
            q['unit'] = raw(self.dw[u - 1]['name']) if u else ''
            q['site'] = raw(self.gd[s - 1]['name']) if s else ''
            q['buyer'] = q['buy'] if q['data'] else ''
            if q['is_hdr']:
                q['tip'] = '（表头）'
            elif not q['data']:
                q['tip'] = ''
            else:
                q['tip'] = chain([
                    (not isnum(q['date_u']), '开票日期认不出来（这行不算）'),
                    (isnum(q['date_u']) and q['date_u'] < self.open, '（开账以前开的票，不算）'),
                    (q['void'], '（作废的票，不算）'),
                    (q['dup'], '（重复贴的，不算）'),
                    (q['basic'], '（这张票的基础信息已经贴了，明细不重复算）'),
                    (pk != '' and u == 0, '手选的单位不在【往来单位】表'),
                    (sp != '' and s == 0, '手选的工地不在【工地】表'),
                    (u == 0, '销方名称对不上往来单位：在「对应单位」手选，或者在【往来单位】填开票名称'),
                    (s == 0, '注意：没有工地（这家没设默认工地，可以在「对应工地」手选）'),
                    (self.dw[max(1, u) - 1]['need_u'] == 0, '注意：这家在【往来单位】设的是不要发票'),
                    (abs(N(q['amt']) + N(q['tax']) - N(q['total'])) > 0.05, '注意：金额＋税额≠价税合计'),
                ])

    # ------------------------------------------------------------------ the auto columns of the master sheets (as of 截止)
    def ar_parts(self, c, d):
        """invoiced, received, written off of contract c up to day d (opening amounts included)"""
        i = c['i']
        I_ = N(c['i0']) + sum(q['total'] for q in self.xx if q['c_i'] == i and q['use'] and q['date_u'] <= d)
        R_ = N(c['rc0']) + sum(z['net'] for z in self.zj if z['cls'] == 1 and z['c_i'] == i and z['date_u'] <= d) \
            + sum(w['e_rcv'] for w in self.wt if w['c_i'] == i and w['date_u'] <= d)
        W_ = sum(w['e_wo'] for w in self.wt if w['c_i'] == i and w['date_u'] <= d)
        return xr(I_), xr(R_), W_

    def progress_parts(self, c, d):
        i = c['i']
        Q = xr(N(c['q0']) + sum(x['q_u'] for x in self.cz if x['c_i'] == i and x['date_u'] <= d))
        X = sum(x['x_u'] for x in self.cz if x['c_i'] == i and x['date_u'] <= d)
        if c['rel'] > 0 and c['rel'] <= d:
            Tt = 0
        else:
            Tt = xr(max(0, N(c['t0']) + sum(x['t_u'] for x in self.cz if x['c_i'] == i and x['date_u'] <= d)
                       - sum(w['e_rel'] for w in self.wt if w['c_i'] == i and w['date_u'] <= d)))
        return Q, X, Tt

    def fee_of(self, cond, d):
        return xr(sum(q['fee'] for q in self.xx if q['live'] and cond(q) and q['date_u'] <= d)
                  + sum(w['e_fee'] for w in self.wt if cond(w) and w['date_u'] <= d))

    def site_cost(self, s, d, lo=None):
        inr = (lambda x: x <= d) if lo is None else (lambda x: lo < x <= d)
        return (sum(y['amt_u'] for y in self.yf if y['s_i'] == s and inr(y['date_u']))
                - sum(z['net'] for z in self.zj if z['cls'] == 3 and z['s_i'] == s and inr(z['date_u']))
                + sum(w['e_cost'] for w in self.wt if w['s_i'] == s and inr(w['date_u']))
                + sum(q['fee'] for q in self.xx if q['live'] and q['s_i'] == s and inr(q['date_u']))
                + sum(w['e_fee'] for w in self.wt if w['s_i'] == s and inr(w['date_u'])))

    def ap_of(self, u, d, ap0=True):
        p = self.dw[u - 1]
        return xr((N(p['ap0']) if ap0 else 0) + sum(y['amt_u'] for y in self.yf if y['u_i'] == u and y['date_u'] <= d)
                  + sum(z['net'] for z in self.zj if z['cls'] == 2 and z['u_i'] == u and z['date_u'] <= d)
                  + sum(w['e_ap'] for w in self.wt if w['u_i'] == u and w['date_u'] <= d))

    def paid_of(self, u, d):
        return xr(-sum(z['net'] for z in self.zj if z['cls'] == 2 and z['u_i'] == u and z['date_u'] <= d)
                  - sum(w['e_ap'] for w in self.wt if w['u_i'] == u and w['date_u'] <= d))

    def wl_of(self, u, d):
        p = self.dw[u - 1]
        return xr(N(p['wl0']) - sum(z['net'] for z in self.zj if z['cls'] == 11 and z['u_i'] == u and z['date_u'] <= d)
                  + sum(w['e_wl'] for w in self.wt if w['u_i'] == u and w['date_u'] <= d))

    def ln_of(self, u, d):
        p = self.dw[u - 1]
        return xr(N(p['ln0']) - sum(z['net'] for z in self.zj if 7 <= z['cls'] <= 10 and z['u_i'] == u and z['date_u'] <= d)
                  + sum(w['e_ln'] for w in self.wt if w['u_i'] == u and w['date_u'] <= d))

    def host_bal(self, h, d):
        a = HOFF + h
        return xr(self.all_open[a - 1] + sum(z['net'] for z in self.zj if z['acct_i'] == a and z['date_u'] <= d)
                  - sum(z['net'] for z in self.zj if z['peer_i'] == a and z['date_u'] <= d))

    def host_ded(self, h, d):
        return xr(-sum(z['net'] for z in self.zj if z['cls'] == 5 and z['gh'] == h and z['date_u'] <= d))

    def loan_parts(self, l_, d):
        j = l_['j']
        pre = N(l_['amt']) if (l_['date_u'] > 0 and l_['date_u'] < self.open) else 0
        zs = lambda cls: sum(z['net'] for z in self.zj if z['l_i'] == j and z['cls'] == cls and z['date_u'] <= d)
        lent = xr(pre + (zs(9) if l_['tc'] == 2 else -zs(7)))
        back = xr(-zs(10) if l_['tc'] == 2 else zs(8))
        off = xr(sum(w['X'] for w in self.wt if w['l_i'] == j and w['tc'] in (3, 6) and w['date_u'] <= d))
        return lent, back, off, xr(lent - back - off)

    def master_auto(self):
        a = self.asof
        # 基础资料: account balances and tips
        for j, acc in enumerate(self.acc, 1):
            nmv = tx(acc['name'])
            acc['bal'] = '' if nmv == '' else xr(N(acc['open']) + sum(z['net'] for z in self.zj if z['acct_i'] == j and z['date_u'] <= a)
                                                  - sum(z['net'] for z in self.zj if z['peer_i'] == j and z['date_u'] <= a))
            acc['tip'] = '' if nmv == '' else chain([
                (count_eq(self.acc_names, nmv) > 1, '账户名称重复（台帐只算在第一个）'),
                (count_eq(self.gk_names, nmv) > 0, '跟挂靠单位同名（资金台帐分不出是哪个，改一个名字）'),
                (notnum(acc['open']), '期初余额要填数字'),
                (tx(acc['type']) == '', '注意：类型没选'),
            ])
        for c in self.cats:
            nmv = tx(c['name'])
            c['tip'] = '' if nmv == '' else chain([
                (count_eq(self.cat_names, nmv) > 1, '类别重复（只认第一个）'),
                (c['ct'] == 0, '类型要选（收工程款、付供应商款、工地费用、公司费用、挂靠费税（实扣）、内部转账、借出款……）'),
                (tx(c['cost']) != '' and c['ck'] == 0, '默认成本分类不在下面的成本分类表'),
                (tx(c['cost']) != '' and c['ct'] not in (3, 4), '注意：只有工地费用、公司费用用得到默认成本分类'),
            ])
        for c in self.costs:
            nmv = tx(c['name'])
            c['tip'] = '' if nmv == '' else chain([
                (count_eq(self.cost_names, nmv) > 1, '成本分类重复（只认第一个）'),
                (c['kc'] == 0, '类型只选 工地成本、税费、公司费用'),
                (tx(c['type']) == '', '注意：类型没选（算工地成本）'),
            ])
        # 挂靠单位
        for h_i, h in enumerate(self.gk, 1):
            if not h['used']:
                h.update(bal='', due='', ded='', undue='', net='', nct='', tip='')
                continue
            h['bal'] = self.host_bal(h_i, a)
            h['due'] = self.fee_of(lambda r_: r_['ch'] == h_i, a)
            h['ded'] = self.host_ded(h_i, a)
            h['undue'] = xr(h['due'] - h['ded'])
            h['net'] = xr(h['bal'] - h['undue'])
            h['nct'] = sum(1 for c in self.ht if c['host_i'] == h_i and c['first'])
            bad_rate = any(notnum(h[k]) for k in ('fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt'))
            h['tip'] = chain([
                (count_eq(self.gk_names, tx(h['name'])) > 1, '名称重复（只认第一个）'),
                (count_eq(self.acc_names, tx(h['name'])) > 0, '跟【基础资料】的资金账户同名（资金台帐分不出是哪个，改一个名字）'),
                (tx(h['vat']) != '' and not isinstance(rate_of(h['vat']), float), '增值税率要填数字（9% 这样）'),
                (bad_rate, '费率要填数字（1% 这样）'),
                (tx(h['vmode']) != '' and code_of(h['vmode'], VMODES) == 0, '增值税怎么扣只选 按发票税额、按税率、不扣'),
                (tx(h['base']) not in ('', '含税', '不含税'), '开票额只选 含税 或 不含税'),
                (notnum(h['open']), '期初余额要填数字'),
                (wild(tx(h['name'])), WILD_NOTE),
                (tx(h['inv_name']) != '' and count_eq(self.gk_nm, h['nm_u']) > 1, '注意：开票名称跟别的挂靠单位一样（发票只认第一个）'),
                (h['nct'] == 0, '注意：还没有合同（【合同台账】的挂靠单位选它）'),
            ])
        # 合同台账
        for c in self.ht:
            if not c['first']:
                for k in ('qv', 'ret', 'arp', 'inv', 'rcv', 'owe_p', 'owe_i', 'rni', 'ratio', 'remind', 'state'):
                    c[k] = ''
                c['xq'] = c['wo'] = 0
            else:
                i = c['i']
                c['xq'] = sum(x['x_u'] for x in self.cz if x['c_i'] == i and x['date_u'] <= a)
                c['wo'] = sum(w['e_wo'] for w in self.wt if w['c_i'] == i and w['date_u'] <= a)
                Q, X, Tt = self.progress_parts(c, a)
                c['qv'], c['ret'] = Q, Tt
                c['arp'] = xr(Q - c['xq'] - Tt)
                I_, R_, W_ = self.ar_parts(c, a)
                c['inv'], c['rcv'] = I_, R_
                c['owe_p'] = xr(c['arp'] - R_ - c['wo'])
                c['owe_i'] = xr(I_ - R_ - c['wo'])
                c['rni'] = xr(max(0, R_ - I_))
                base = c['samt'] if isnum(c['samt']) else N(c['amt'])
                c['ratio'] = R_ / base if base > 0 else ''
                c['remind'] = self.remind_text(c, a, c['owe_p'], c['owe_i'], Tt, typed_dates=True)
                c['state'] = self.state_text(c, c['samt'] if isnum(c['samt']) else -1, R_, c['wo'], Q, I_)
            used_any = any(tx(c[k]) != '' for k in HT_INPUT)
            nums = [c[k] for k in ('amt', 'samt', 'r1', 'r2', 'r3', 'r4', 'wm', 'q0', 't0', 'i0', 'rc0')]
            dates = [c[k] for k in ('sdate', 'due', 'acc')]
            yn = lambda k: tx(c[k]) not in ('', '是', '否')
            c['tip'] = '' if not used_any else chain([
                (tx(c['name']) == '', '合同简称没填（各表都选它）'),
                (c['first'] == 0, '合同简称重复（只认第一个）'),
                (tx(c['site']) == '', '工地没填'),
                (c['site_i'] == 0, '工地不在【工地】表'),
                (tx(c['host']) == '', '挂靠单位没填'),
                (c['host_i'] == 0, '挂靠单位不在【挂靠单位】表'),
                (tx(c['owner']) != '' and c['own_i'] == 0, '业主不在【往来单位】表（收款、发票对不上合同）'),
                (any(notnum(x) for x in nums), '金额、比例、月数要填数字'),
                (any(notnum(x) for x in dates), '日期不对（要填真的日期）'),
                (tx(c['vat']) != '' and not isinstance(rate_of(c['vat']), float), '增值税率要填数字（9% 这样）'),
                (yn('accb') or yn('setb'), '领回了吗 填 是 或 否'),
                (tx(c['owner']) == '', '注意：业主没填（收款、发票要手选合同）'),
                (self.dw[max(1, c['own_i']) - 1]['tc'] != 1, '注意：业主在【往来单位】的类型不是业主'),
                (isnum(c['sdate']) and N(c['sdate']) < self.open and tx(c['q0']) == '' and tx(c['i0']) == '' and tx(c['rc0']) == '',
                 '注意：开账以前签的合同，开账时的累计确认产值、已开票、已收要填'),
                (isinstance(c['ratio'], float) and c['ratio'] > 1.0001, '注意：收的比合同（结算）金额多'),
                (isnum(c['acc']) and N(c['wm']) == 0 and N(c['ret']) > 0.005, '注意：竣工了还有暂扣的保证金，质保期没填（不会自动到期）'),
            ])
        # 工地
        for s_i, s in enumerate(self.gd, 1):
            nmv = tx(s['name'])
            if nmv == '':
                s.update(nct='', camt='', inv='', rcv='', cost='', gp='', tip='')
                continue
            mine = [c for c in self.ht if c['site_i'] == s_i and c['first']]
            s['nct'] = len(mine)
            s['camt'] = sum(N(c['amt']) for c in mine)
            s['inv'] = sum(c['inv'] for c in mine)
            s['rcv'] = sum(c['rcv'] for c in mine)
            s['cost'] = xr(self.site_cost(s_i, a))
            s['gp'] = xr(s['inv'] - sum(N(c['i0']) for c in mine) - s['cost'])
            st_ = tx(s['status'])
            s['tip'] = chain([
                (count_eq(self.gd_names, nmv) > 1, '工地名称重复（只认第一个）'),
                (notnum(s['start']), '开工日期不对（要填真的日期）'),
                (st_ != '' and code_of(s['status'], SITE_STATES) == 0, '状态只选 在建、完工、停工'),
                (notnum(s['cost0']), '开账前累计成本要填数字'),
                (tx(s['owner']) != '' and s['own_i'] == 0, '注意：甲方不在【往来单位】（合同的业主带不出来）'),
                (s['own_i'] > 0 and self.dw[max(1, s['own_i']) - 1]['tc'] != 1, '注意：甲方在【往来单位】的类型不是业主'),
                (s['nct'] == 0, '注意：还没有合同（【合同台账】的工地选它）'),
            ])
        # 往来单位
        for u_i, u in enumerate(self.dw, 1):
            nmv = tx(u['name'])
            if nmv == '':
                u.update(ap='', od='', wl='', ln='', ninv='', pni='', tip='')
                continue
            u['ap'] = self.ap_of(u_i, a)
            paid = self.paid_of(u_i, a)
            term = u['term_u']
            due_part = (N(u['ap0']) if self.open - 1 + term <= a else 0) + sum(y['amt_u'] for y in self.yf if y['u_i'] == u_i and y['date_u'] <= a - term)
            u['od'] = xr(max(0, min(u['ap'], due_part - paid)))
            u['wl'] = self.wl_of(u_i, a)
            u['ln'] = self.ln_of(u_i, a)
            invd = sum(q['total'] for q in self.jx if q['u_i'] == u_i and q['use'] and q['date_u'] <= a)
            u['ninv'] = xr(N(u['inv0']) + sum(y['amt_u'] for y in self.yf if y['u_i'] == u_i and y['need_u'] == 1 and y['date_u'] <= a) - invd)
            u['pni'] = '' if u['need_u'] == 0 else xr(max(0, N(u['inv0']) + paid - invd))
            nd = tx(u['need'])
            u['tip'] = chain([
                (count_eq(self.dw_names, nmv) > 1, '名称重复（只认第一个）'),
                (tx(u['typ']) == '', '类型没选（业主、供应商、班组、个人、其他）'),
                (u['tc'] == 0, '类型只选 业主、供应商、班组、个人、其他'),
                (tx(u['site']) != '' and u['site_i'] == 0, '默认工地不在【工地】表'),
                (tx(u['cost']) != '' and u['cost_i'] == 0, '默认成本分类不在【基础资料】的成本分类表'),
                (nd not in ('', '要', '不要'), '要发票只填 要 或 不要'),
                (tx(u['term']) != '' and (not isnum(u['term']) or N(u['term']) < 0), '账期填天数（例如 30）'),
                (any(notnum(u[k]) for k in ('ap0', 'wl0', 'ln0', 'inv0')), '期初要填数字'),
                (wild(nmv), WILD_NOTE),
                (count_eq(self.gk_names, nmv) + count_eq(self.acc_names, nmv) > 0, '注意：跟挂靠单位或者资金账户同名（资金台帐的往来单位、账户是两回事）'),
                (tx(u['inv_name']) != '' and count_eq(self.dw_nm, u['nm_u']) > 1, '注意：开票名称跟别的单位一样（发票只认第一个）'),
                (tx(u['inv_name']) == '' and len(nmv) < 2, '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
            ])
        # 借款
        for l_ in self.jk:
            used_any = any(tx(l_[k]) != '' for k in JK_INPUT)
            if not l_['first']:
                l_.update(lent='', back='', off='', bal='', state='')
            else:
                lent, back, off, bal = self.loan_parts(l_, a)
                l_.update(lent=lent, back=back, off=off, bal=bal)
                du = l_['due_u']
                l_['state'] = (('已还清' if lent > 0.005 else '还没借') if bal <= 0.005 else
                               (f'逾期{a - du}天' if (du > 0 and du < a) else (f'还有{du - a}天到期' if du > 0 else '没约定还款日')))
            l_['tip'] = '' if not used_any else chain([
                (tx(l_['no']) == '', '借款编号没填'),
                (l_['first'] == 0, '借款编号重复（只认第一个）'),
                (tx(l_['who']) == '', '对方没填'),
                (l_['u_i'] == 0, '对方不在【往来单位】表'),
                (l_['tc'] == 0, '类型只选 借出、借入'),
                (any(notnum(l_[k]) for k in ('date', 'amt', 'rate', 'due')), '日期、金额、利率要填数字'),
                (isnum(l_['date']) and N(l_['date']) < self.open, '注意：开账以前借的（约定金额＝开账那天还欠的，往来单位的期初借款也要包括它）'),
                (isinstance(l_['bal'], float) and l_['bal'] < -0.005, '注意：还的比借的多'),
            ])

    def remind_text(self, c, d, owe_p, owe_i, Tt, typed_dates=False):
        owe = max(owe_p, owe_i)
        du = c['due_u']
        parts = []
        if du > 0 and owe > 0.005:
            if d > du:
                parts.append(f'已过截止日{d - du}天')
            elif du - d <= self.remind:
                parts.append(f'还有{du - d}天到截止日')
        if c['acc_u'] > 0 and not c['accb_u']:
            parts.append('竣工验收表没领回')
        if c['samt_u'] >= 0 and not c['setb_u']:
            parts.append('结算书没领回')
        rel = c['rel']
        if rel > d and rel - d <= self.remind and N(Tt) > 0.005:
            dd = day(rel)
            parts.append(f'保证金{dd.year}-{dd.month}-{dd.day}到期')
        return '；'.join(parts)

    def state_text(self, c, samt, R_, W_, Q, I_):
        if samt >= 0 and R_ + W_ >= samt - 0.005:
            return '已收齐'
        if samt >= 0:
            return '已结算'
        if c['acc_u'] > 0:
            return '已竣工'
        if Q != 0 or I_ != 0 or R_ != 0:
            return '施工中'
        return '未开工'


T_FP_DEFAULT = FP_DEFAULT
