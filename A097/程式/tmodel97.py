"""A097 independent model (plain Python) of what the three books work out from the test data (tdata97): every worked-out column of
the entry books, the report book's hidden tables (账户、合同、项目、往来、税费、月度、资产负债) and the reports, for one view.
Written from the rules (layout97 docstring, the 说明 sheets), not from the formulas."""
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP

from layout97 import *
from presets97 import CATEGORIES

EPOCH = dt.date(1899, 12, 30)


def serial(x):
    if isinstance(x, dt.datetime):
        return (x.date() - EPOCH).days + (x - dt.datetime(x.year, x.month, x.day)).total_seconds() / 86400
    if isinstance(x, dt.date):
        return (x - EPOCH).days
    return x


def from_serial(n):
    return EPOCH + dt.timedelta(days=int(n))


def isnum(v):
    return isinstance(v, (int, float, dt.date)) and not isinstance(v, bool)


def N(v):
    if isinstance(v, bool):
        return 1 if v else 0
    if isinstance(v, dt.date):
        return serial(v)
    return v if isinstance(v, (int, float)) else 0


def txt(v):
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v)


def trim(v):
    return re.sub(' +', ' ', txt(v).strip(' '))


def xround(x, n=2):
    if x is None:
        return 0
    v = float('%.15g' % x)
    return float(Decimal(repr(v)).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def match(v, lst):
    """MATCH(TRIM(v), lst, 0): 1-based, None when not there (case-insensitive, exact)"""
    t = trim(v).lower()
    for i, x in enumerate(lst):
        if trim(x).lower() == t and t != '':
            return i + 1
    return None


def idx(v, lst, missing=-1):
    if trim(v) == '':
        return 0
    m = match(v, lst)
    return m if m else missing


def numv(x):
    """num(): a number, or text with commas / ¥ read as a number, else 0"""
    if isnum(x):
        return N(x)
    s = trim(x).replace(',', '').replace('¥', '')
    try:
        return float(s)
    except ValueError:
        return 0


def datev(x):
    if isnum(x):
        x = N(x)
        return int(x) if 36526 <= x < 73051 else 0
    s = trim(x).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-')
    if ' ' in s:
        s = s[:s.index(' ')]
    m = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})', s)
    if not m:
        return 0
    try:
        return serial(dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))))
    except ValueError:
        return 0


def wild_search(pat, text):
    """SEARCH(pat, text) >= 1 (case-insensitive; * ? ~ as Excel wildcards)"""
    rx = ''
    i = 0
    while i < len(pat):
        ch = pat[i]
        if ch == '~' and i + 1 < len(pat):
            rx += re.escape(pat[i + 1])
            i += 2
            continue
        rx += '.*' if ch == '*' else ('.' if ch == '?' else re.escape(ch))
        i += 1
    return re.search(rx, text, flags=re.I | re.S) is not None


def has_wild(s):
    return any(ch in txt(s) for ch in '*?~')


class Model:
    def __init__(self, D, view):
        self.D, self.view = D, view
        S = D['settings']
        self.open = serial(S['open'])
        self.y0 = S['open'].year
        self.basis0 = (BASES.index(S['basis']) + 1) if S['basis'] in BASES else 1
        self.taxmode = 2 if view.get('taxmode', S['taxmode']) == '估算' else 1
        self.title = S['title']
        self.companies()
        self.units()
        self.projects()
        self.contracts()
        self.cz_rows()
        self.cb_rows()
        self.tz_rows()
        self.opening()
        self.invoices('xx')
        self.invoices('jx')
        self.accounts()
        self.categories()
        self.funds()
        self.stack()
        self.select()
        self.ledgers()

    # ------------------------------------------------------------------ helpers
    def mo2(self, d):
        if not isnum(d):
            return 0
        x = N(d)
        if not (36526 <= x < 73051):
            return 0
        if x < self.open:
            return 0
        dd = from_serial(x)
        return (dd.year - self.y0) * 12 + dd.month

    # ------------------------------------------------------------------ 工程合同 lists
    def companies(self):
        rows = self.D['companies']
        self.co_short = [r[0] for r in rows] + [None] * (N_CO - len(rows))
        self.co_full = [r[1] for r in rows] + [None] * (N_CO - len(rows))
        self.co_rate = [r[3] for r in rows] + [None] * (N_CO - len(rows))
        dflt = lambda v, d_: v if isnum(v) else d_
        self.co_fj = [dflt(r[4], 0.12) for r in rows] + [0.12] * (N_CO - len(rows))
        self.co_yh = [dflt(r[5], 0.0003) for r in rows] + [0.0003] * (N_CO - len(rows))
        self.co_yhh = [dflt(r[6], 1) for r in rows] + [1] * (N_CO - len(rows))
        self.co_sd = [dflt(r[7], 0.05) for r in rows] + [0.05] * (N_CO - len(rows))
        self.co_tips = []
        for i, r in enumerate(rows):
            sh = r[0]
            if [match(sh, self.co_short[:i + 1])].count(None) == 0 and \
                    sum(1 for x in self.co_short[:i + 1] if trim(x).lower() == trim(sh).lower()) > 1:
                t = '公司简称重复'
            elif has_wild(sh):
                t = WILD
            elif trim(sh) != '' and trim(r[1]) == '':
                t = '注意：没填全称（贴发票时认不出这家公司）'
            else:
                t = ''
            self.co_tips.append(t if trim(sh) else '')

    def ci_of(self, name):
        return idx(name, self.co_short)

    def units(self):
        rows = self.D['units']
        self.un_name = [r[0] for r in rows]
        self.un_full = [r[1] for r in rows]
        self.un_dpj = [r[4] for r in rows]
        self.un_oi = [self.ci_of(r[3]) for r in rows]
        self.un_type = [r[2] for r in rows]
        self.un_tips = []
        pj_names = [p[0] for p in self.D['projects']]
        for i, r in enumerate(rows):
            first = trim(r[0]) != '' and [trim(x).lower() for x in self.un_name[:i + 1]].count(trim(r[0]).lower()) == 1
            if trim(r[0]) != '' and not first:
                t = '名称重复（只认上面那个）'
            elif has_wild(r[0]):
                t = WILD
            elif self.un_oi[i] == -1:
                t = '对应公司不在【公司设置】'
            elif trim(r[4]) != '' and match(r[4], pj_names) is None:
                t = '注意：默认项目不在【项目档案】'
            else:
                t = ''
            self.un_tips.append(t if trim(r[0]) else '')

    def ui_of(self, name):
        return idx(name, self.un_name)

    def projects(self):
        rows = self.D['projects']
        self.pj_name = [r[0] for r in rows]
        self.pj_ci = [self.ci_of(r[1]) for r in rows]
        self.pj_mgr = [r[2] for r in rows]
        self.pj_state = [r[6] for r in rows]
        self.pj_tips = []
        for i, r in enumerate(rows):
            first = [trim(x).lower() for x in self.pj_name[:i + 1]].count(trim(r[0]).lower()) == 1
            if trim(r[0]) != '' and not first:
                t = '项目名称重复（只认上面那个）'
            elif has_wild(r[0]):
                t = WILD
            elif self.pj_ci[i] == 0:
                t = '没选所属公司'
            elif self.pj_ci[i] == -1:
                t = '所属公司不在【公司设置】'
            else:
                t = ''
            self.pj_tips.append(t if trim(r[0]) else '')

    def pi_of(self, name):
        return idx(name, self.pj_name)

    def contracts(self):
        self.ht = []
        seen = {}
        for h in self.D['contracts']:
            x = dict(h)
            x['pi'] = self.pi_of(h['pj'])
            x['ui'] = self.ui_of(h['party'])
            if h['co'] is None:
                if x['pi'] >= 1 and self.pj_ci[x['pi'] - 1] > 0:
                    x['co_v'] = self.co_short[self.pj_ci[x['pi'] - 1] - 1]
                else:
                    x['co_v'] = ''
            else:
                x['co_v'] = h['co']
            x['ci'] = self.ci_of(x['co_v'])
            if h['rate'] is None:
                x['rate_v'] = (self.co_rate[x['ci'] - 1] if isnum(self.co_rate[x['ci'] - 1]) else 0.13) if x['ci'] >= 1 else ''
            else:
                x['rate_v'] = h['rate']
            if h['basis'] is None:
                x['basis_v'] = BASES[self.basis0 - 1] if trim(h['pj']) != '' else ''
            else:
                x['basis_v'] = h['basis']
            if h['qamt'] is None:
                x['qamt_v'] = xround((N(h['settle']) if N(h['settle']) != 0 else N(h['amt'])) * N(h['qr']), 2) if N(h['qr']) != 0 else ''
            else:
                x['qamt_v'] = h['qamt']
            k3 = (x['pi'], x['ui'], x['ci'])
            okk = x['pi'] > 0 and x['ui'] > 0 and x['ci'] > 0
            seen[k3] = seen.get(k3, 0) + (1 if okk else 0)
            x['ok'] = 1 if okk and seen[k3] == 1 else 0
            x['key'] = (x['ci'] * 1000 + x['pi']) * 1000 + x['ui'] if x['ok'] else 0
            x['pk'] = x['pi'] * 1000 + max(x['ui'], 0) if x['ok'] else 0
            x['pv'] = x['pi'] if x['ok'] else 0
            x['cu'] = x['ci'] * 1000 + x['ui'] if x['ok'] else 0
            bm = (BASES.index(trim(x['basis_v'])) + 1) if trim(x['basis_v']) in BASES else None
            x['bc'] = (bm or self.basis0) if x['ok'] else 0
            self.ht.append(x)
        for x in self.ht:
            same = sum(1 for y in self.ht if y['pv'] == x['pi'] and y['ci'] == x['ci'] and y['ok'] == 1)
            x['fb'] = (x['ci'] * 1000 + x['pi']) * 1000 if x['ok'] and same == 1 else 0
        for x in self.ht:
            x['tip'] = self.ht_tip(x)

    def ht_tip(self, x):
        h = x
        pj_b, party_b = trim(h['pj']) == '', trim(h['party']) == ''
        amt_t = trim(h['amt'])
        if pj_b and (not party_b or amt_t != ''):
            return '没填项目名称（这个合同不算）'
        if x['pi'] == -1:
            return '项目不在【项目档案】（这个合同不算）'
        if not pj_b and x['ui'] == 0:
            return '没填合同方（这个合同不算）'
        if x['ui'] == -1:
            return '合同方不在【往来单位】（这个合同不算）'
        if not pj_b and x['ci'] == 0:
            return '没有签约公司（项目也没选公司）'
        if x['ci'] == -1:
            return '签约公司不在【公司设置】'
        if x['pi'] > 0 and x['ui'] > 0 and x['ci'] > 0 and x['ok'] == 0:
            return '同一家公司、同一个项目、同一个合同方已经登记过（只认上面那个；补充协议的金额加进那一行）'
        if amt_t != '' and not isnum(h['amt']):
            return '合同金额要填数字'
        if trim(x['basis_v']) != '' and trim(x['basis_v']) not in BASES:
            return '注意：收入口径填 产值／开票／收款（按默认算）'
        if x['ok'] and N(h['ov']) == 0 and N(h['oi']) == 0 and N(h['orc']) != 0 and x['bc'] == 1:
            return '注意：开账前收了款但没填开账前累计产值（应收会是负数＝预收）'
        return ''

    def contract_of(self, no, pi, ui):
        if trim(no) != '':
            m = match(no, [x['no'] for x in self.ht])
            if m and self.ht[m - 1]['ok'] == 1:
                return m
            return 0
        if pi < 1:
            return 0
        if ui > 0:
            hits = [i + 1 for i, x in enumerate(self.ht) if x['pk'] == pi * 1000 + ui]
            return hits[0] if len(hits) == 1 else 0
        if ui == 0:
            hits = [i + 1 for i, x in enumerate(self.ht) if x['pv'] == pi]
            return hits[0] if len(hits) == 1 else 0
        return 0

    def H(self, h):
        return self.ht[h - 1]

    # ------------------------------------------------------------------ 产值确认
    def cz_rows(self):
        self.cz = []
        for (date, pj, party, no, amt, note, _b) in self.D['cz']:
            x = dict(date=date, pj=pj, party=party, no=no, amt=amt)
            x['pi'] = self.pi_of(pj)
            x['ui'] = self.ui_of(party)
            x['hi'] = self.contract_of(no, x['pi'], x['ui'])
            x['mo'] = self.mo2(date)
            x['ci'] = self.H(x['hi'])['ci'] if x['hi'] >= 1 else 0
            x['ok'] = 1 if x['hi'] > 0 and x['mo'] > 0 and isnum(amt) else 0
            x['kv'] = x['hi'] * KM + x['mo'] if x['ok'] else 0
            x['rk'] = x['ci'] * KM + x['mo'] if x['ok'] and self.H(x['hi'])['bc'] == 1 else 0
            content = trim(pj) != '' or trim(amt) != ''
            dok = isnum(date) and 36526 <= N(date) < 73051
            if content and trim(date) == '':
                t = '没填日期（这一行不算）'
            elif trim(date) != '' and not dok:
                t = '日期不对（这一行不算）'
            elif content and x['mo'] == 0:
                t = '（开账以前的不算：填在合同的开账前累计产值）'
            elif content and x['pi'] == 0:
                t = '没填项目名称（这一行不算）'
            elif x['pi'] == -1:
                t = '项目不在【项目档案】（这一行不算）'
            elif x['ui'] == -1:
                t = '合同方不在【往来单位】（这一行不算）'
            elif trim(no) != '' and x['hi'] == 0:
                t = '合同编号在【合同台账】找不到（这一行不算）'
            elif content and x['hi'] == 0 and x['ui'] == 0:
                t = '这个项目有几个合同：合同方填一下（这一行不算）'
            elif content and x['hi'] == 0:
                t = '这个项目、合同方找不到合同（或者有两个，填合同编号）（这一行不算）'
            elif trim(amt) != '' and not isnum(amt):
                t = '本期产值要填数字（这一行不算）'
            else:
                t = ''
            x['tip'] = t
            self.cz.append(x)

    # ------------------------------------------------------------------ 成本登记
    def cb_rows(self):
        self.cb = []
        for (date, pj, party, co, cc, amt, inv, memo, _b) in self.D['cb']:
            x = dict(date=date, pj=pj, party=party, cc=cc, amt=amt)
            x['pi'] = self.pi_of(pj)
            if co is None:
                co = self.co_short[self.pj_ci[x['pi'] - 1] - 1] if x['pi'] >= 1 and self.pj_ci[x['pi'] - 1] > 0 else ''
            x['co_v'] = co
            x['ci'] = self.ci_of(co)
            x['ui'] = self.ui_of(party)
            x['cci'] = idx(cc, COST_CLASSES)
            x['mo'] = self.mo2(date)
            x['ok'] = 1 if x['mo'] > 0 and x['ci'] > 0 and x['ui'] > 0 and x['cci'] > 0 and isnum(amt) else 0
            x['kp'] = (x['pi'] * 100 + x['cci']) * KM + x['mo'] if x['ok'] and x['pi'] > 0 else 0
            x['kd'] = key(KIND_PL, x['ci'], x['cci'], x['mo']) if x['ok'] else 0
            x['kcr'] = key(KIND_AP, x['ci'], x['ui'], x['mo']) if x['ok'] else 0
            content = trim(party) != '' or trim(amt) != ''
            dok = isnum(date) and 36526 <= N(date) < 73051
            if content and trim(date) == '':
                t = '没填日期（这一行不算）'
            elif trim(date) != '' and not dok:
                t = '日期不对（这一行不算）'
            elif content and x['mo'] == 0:
                t = '（开账以前的不算：开账时欠的填在【期初往来】）'
            elif content and x['ui'] == 0:
                t = '没填供应商（这一行不算）'
            elif x['ui'] == -1:
                t = '供应商不在【往来单位】（这一行不算）'
            elif content and x['ci'] == 0:
                t = '没有公司（项目空着就要选公司）（这一行不算）'
            elif x['ci'] == -1:
                t = '公司不在【公司设置】（这一行不算）'
            elif content and x['cci'] == 0:
                t = '没选成本分类（这一行不算）'
            elif x['cci'] == -1:
                t = '成本分类不对（这一行不算）'
            elif trim(amt) != '' and not isnum(amt):
                t = '金额要填数字（这一行不算）'
            elif x['pi'] == -1:
                t = '注意：项目不在【项目档案】（算公司共同成本）'
            else:
                t = ''
            x['tip'] = t
            self.cb.append(x)

    # ------------------------------------------------------------------ 往来调整
    def tz_rows(self):
        self.tz = []
        for (date, kind, pj, party, no, unit, co, to, amt, memo, _b) in self.D['tz']:
            x = dict(date=date, kind=kind, amt=amt)
            ki = idx(kind, TZ_KINDS)
            x['ki'] = ki
            x['pi'] = self.pi_of(pj)
            needs_h = ki in (1, 2, 5)
            needs_u = ki in (3, 4, 5)
            x['hi'] = self.contract_of(no, x['pi'], self.ui_of(party)) if needs_h else 0
            x['ui'] = self.ui_of(unit)
            if co is None:
                if x['hi'] > 0:
                    co = self.co_short[self.H(x['hi'])['ci'] - 1]
                elif x['pi'] >= 1 and self.pj_ci[x['pi'] - 1] > 0:
                    co = self.co_short[self.pj_ci[x['pi'] - 1] - 1]
                else:
                    co = ''
            x['co_v'] = co
            x['ci'] = self.ci_of(co)
            if trim(to) == '':
                ti = {1: 4, 3: PL_ITEM0 + 4, 4: PL_ITEM0 + 5}.get(ki, 0)
            else:
                m = match(to, COST_CLASSES)
                if m:
                    ti = m
                else:
                    m = match(to, PL_ITEMS)
                    ti = PL_ITEM0 + m if m else -1
            x['ti'] = ti
            x['mo'] = mo = self.mo2(date)
            hci = self.H(x['hi'])['ci'] if x['hi'] > 0 else self.H(1)['ci']
            ok = (mo > 0 and ki > 0 and x['ci'] > 0 and isnum(amt) and (not needs_h or x['hi'] > 0) and (not needs_u or x['ui'] > 0)
                  and (ki in (2, 5) or ti > 0) and (ki != 1 or 1 <= ti <= N_CC) and (not needs_h or x['ci'] == hci))
            x['ok'] = 1 if ok else 0
            ci = x['ci']
            ar = key(KIND_AR, ci, x['hi'], mo)
            pl = key(KIND_PL, ci, ti, mo)
            wl = key(KIND_WL, ci, x['ui'], mo)
            ap = key(KIND_AP, ci, x['ui'], mo)
            dq = key(KIND_BS, ci, BS_DQ, mo)
            if ok:
                x['kd'] = {1: pl, 2: dq, 3: pl, 4: wl, 5: ap}[ki]
                x['kcr'] = {1: ar, 2: ar, 3: wl, 4: pl, 5: ar}[ki]
            else:
                x['kd'] = x['kcr'] = 0
            x['kp'] = (x['pi'] * 100 + (ti if ti <= N_CC else N_CC + 1)) * KM + mo if ok and ki in (1, 3) and x['pi'] > 0 else 0
            x['rk'] = ci * KM + mo if ok and needs_h and x['hi'] > 0 and self.H(x['hi'])['bc'] == 3 else 0
            content = trim(kind) != '' or trim(amt) != ''
            dok = isnum(date) and 36526 <= N(date) < 73051
            if content and trim(date) == '':
                t = '没填日期（这一行不算）'
            elif trim(date) != '' and not dok:
                t = '日期不对（这一行不算）'
            elif content and mo == 0:
                t = '（开账以前的不算）'
            elif content and ki == 0:
                t = '没选调整类型（这一行不算）'
            elif ki == -1:
                t = '调整类型不对（这一行不算）'
            elif needs_h and x['pi'] == 0:
                t = '这种调整要填项目名称（这一行不算）'
            elif x['pi'] == -1:
                t = '项目不在【项目档案】（这一行不算）'
            elif needs_h and x['hi'] == 0:
                t = '找不到合同：合同方或合同编号填一下（这一行不算）'
            elif needs_h and x['hi'] > 0 and x['ci'] != self.H(x['hi'])['ci']:
                t = '公司跟合同的签约公司不一样（这一行不算）'
            elif needs_u and x['ui'] == 0:
                t = '这种调整要填往来单位（这一行不算）'
            elif x['ui'] == -1:
                t = '往来单位不在【往来单位】（这一行不算）'
            elif content and x['ci'] < 1:
                t = '没有公司（这一行不算）'
            elif ti == -1:
                t = '计入不对：选成本分类或利润表项目（这一行不算）'
            elif ki == 1 and ti > N_CC:
                t = '代付劳务的计入要选成本分类（这一行不算）'
            elif trim(amt) != '' and not isnum(amt):
                t = '金额要填数字（这一行不算）'
            elif ok and N(amt) < 0:
                t = '注意：金额是负数（反方向冲）'
            else:
                t = ''
            x['tip'] = t
            self.tz.append(x)

    # ------------------------------------------------------------------ 期初往来、期初余额
    def opening(self):
        self.qw = []
        for (co, unit, ap, ow, note, _b) in self.D['qw']:
            ci, ui = self.ci_of(co), self.ui_of(unit)
            self.qw.append(dict(ci=ci, ui=ui, ap=ap, ow=ow, ok=1 if ci > 0 and ui > 0 else 0))
        self.qy = []
        for (co, item, amt, note, _b) in self.D['qy']:
            ci, ii = self.ci_of(co), idx(item, QY_ITEMS)
            self.qy.append(dict(ci=ci, ii=ii, amt=amt, ok=1 if ci > 0 and ii > 0 and isnum(amt) else 0))

    # ------------------------------------------------------------------ invoices
    def invoices(self, which):
        xx = which == 'xx'
        rows = self.D[which]
        other_k, ours_k = ('buy', 'sell') if xx else ('sell', 'buy')
        out = []
        prev = dict(FP_DEFAULT)
        for cells, pick, copick, pjpick, _b in rows:
            cells = list(cells) + [None] * (CIx(FP_LAST) - len(cells))
            cells = cells[:CIx(FP_LAST)]
            x = dict(pick=pick, copick=copick, pjpick=pjpick)
            low = [trim(c).lower() for c in cells]
            is_hdr = '开票日期' in low and ('金额' in low or '价税合计' in low)
            x['is_hdr'] = is_hdr
            pos = {}
            for k in FP_DEFAULT:
                if is_hdr:
                    p = 0
                    for nm_ in FP_NAMES[k]:
                        if nm_.lower() in low:
                            p = low.index(nm_.lower()) + 1
                            break
                    pos[k] = p
                else:
                    pos[k] = prev[k]
            prev = pos
            v = lambda k: (cells[pos[k] - 1] if pos[k] > 0 else '')
            vv = lambda k: '' if v(k) is None else v(k)
            if is_hdr:
                no = ''
            else:
                s_ = trim(txt(vv('no')) + txt(vv('code')) + txt(vv('no2')))
                no = '' if s_ == '' else '#' + trim(txt(vv('no')) if txt(vv('no')) != '' else txt(vv('code')) + txt(vv('no2')))
            x['no'] = no
            x['other'] = '' if is_hdr else trim(vv(other_k))
            x['ours'] = '' if is_hdr else trim(vv(ours_k))
            x['status'] = '' if is_hdr else trim(vv('status'))
            x['kind'] = '' if is_hdr else trim(vv('kind'))
            x['goods'] = '' if is_hdr else trim(vv('goods'))
            x['fmt'] = '明细' if pos['goods'] > 0 else '基础'
            a0, t0, tt0 = numv(vv('amt')), numv(vv('tax')), numv(vv('total'))
            data = (not is_hdr) and no != '' and (a0 != 0 or t0 != 0 or tt0 != 0)
            x['data'] = 1 if data else 0
            x['amt'] = a0 if data else ''
            x['tax'] = t0 if data else ''
            x['total'] = (tt0 if pos['total'] > 0 else a0 + t0) if data else ''
            x['date_u'] = datev(vv('date')) if data else ''
            x['dkey'] = f"{no}|{x['goods']}|{N(x['amt']):.2f}|{N(x['tax']):.2f}" if data else ''
            out.append(x)
        # duplicates, basic, use, matching
        for i, x in enumerate(out):
            x['dup'] = x['data'] == 1 and any(out[j]['dkey'].lower() == x['dkey'].lower() and out[j]['dkey'] != '' for j in range(i))
            if x['data'] == 0:
                x['dup'] = any(out[j]['dkey'] == '' for j in range(i)) and False
        for i, x in enumerate(out):
            x['basic'] = x['fmt'] == '明细' and any(y['no'].lower() == x['no'].lower() and y['fmt'] == '基础' and y['data'] == 1
                                                    for y in out if x['no'] != '')
            x['void'] = '作废' in x['status']
            pk = trim(x['pick'])
            if x['data'] == 0:
                ui = 0
            elif pk != '':
                ui = match(pk, self.un_name) or -1
            elif x['other'] == '':
                ui = 0
            else:
                ui = match(x['other'], self.un_full) or match(x['other'], self.un_name) or 0
                if not ui:
                    hits = [k + 1 for k, nmx in enumerate(self.un_name) if len(txt(nmx)) >= 2 and wild_search(txt(nmx), x['other'])]
                    ui = hits[-1] if hits else 0
            x['ui'] = ui
            cp = trim(x['copick'])
            if x['data'] == 0:
                ci = 0
            elif cp != '':
                ci = match(cp, self.co_short) or -1
            elif x['ours'] == '':
                ci = 0
            else:
                ci = match(x['ours'], self.co_full) or match(x['ours'], self.co_short) or 0
            x['ci'] = ci
            pp = trim(x['pjpick'])
            if xx:
                if ci < 1 or ui < 1:
                    hi = 0
                elif pp != '':
                    pm = match(pp, self.pj_name)
                    k_ = (ci * 1000 + pm) * 1000 + ui if pm else None
                    hits = [j + 1 for j, h in enumerate(self.ht) if k_ is not None and h['key'] == k_]
                    hi = hits[0] if hits else 0
                else:
                    hits = [j + 1 for j, h in enumerate(self.ht) if h['cu'] == ci * 1000 + ui]
                    hi = hits[0] if len(hits) == 1 else 0
                x['hi'] = hi
                if pp != '':
                    x['pi'] = match(pp, self.pj_name) or -1
                else:
                    x['pi'] = self.H(hi)['pi'] if hi > 0 else 0
            else:
                x['hi'] = 0
                if pp != '':
                    x['pi'] = match(pp, self.pj_name) or -1
                elif ui < 1:
                    x['pi'] = 0
                else:
                    x['pi'] = match(txt(self.un_dpj[ui - 1]), self.pj_name) or 0
            du = x['date_u']
            use = (x['data'] == 1 and N(du) != 0 and N(du) >= self.open and not x['void'] and not x['dup'] and not x['basic']
                   and ci >= 1)
            x['use'] = 1 if use else 0
            x['mo'] = self.mo2(du) if use else 0
            x['ded'] = 1 if (not xx and use and '专用' in x['kind']) else 0
            mo = x['mo']
            x['kt'] = ci * KM + mo if mo > 0 else 0
            x['kh'] = x['hi'] * KM + mo if xx and mo > 0 and x['hi'] > 0 else 0
            x['kpj'] = x['pi'] * KM + mo if mo > 0 and x['pi'] > 0 else 0
            x['rk'] = ci * KM + mo if xx and mo > 0 and x['hi'] > 0 and self.H(x['hi'])['bc'] == 2 else 0
            x['party'] = self.un_name[ui - 1] if ui >= 1 else ''
            x['co'] = self.co_short[ci - 1] if ci >= 1 else ''
            x['pj'] = self.pj_name[x['pi'] - 1] if x['pi'] >= 1 else ''
            x['tip'] = self.fp_tip(x, xx)
            x['err'] = 1 if x['data'] == 1 and x['tip'] != '' and not x['tip'].startswith('注意') and not x['tip'].startswith('（') else 0
        setattr(self, which, out)

    def fp_tip(self, x, xx):
        if x['is_hdr']:
            return '（表头）'
        if x['data'] == 0:
            return ''
        du = N(x['date_u'])
        if du == 0:
            return '开票日期认不出来（这行不算）'
        if du < self.open:
            return '（开账以前开的票，不算）'
        if x['void']:
            return '（作废的票，不算）'
        if x['dup']:
            return '（重复贴的，不算）'
        if x['basic']:
            return '（这张票的基础信息已经贴了，明细不重复算）'
        if x['ci'] == -1:
            return '手选的公司不在【公司设置】（这行不算）'
        if x['ci'] == 0:
            return f'{"销方" if xx else "购方"}名称对不上我们的公司：在「我方公司」手选，或到【公司设置】填公司全称（这行不算）'
        if x['ui'] == -1:
            return '注意：手选的单位不在【往来单位】（只算税费）'
        if x['ui'] == 0:
            return f'注意：{"购方" if xx else "销方"}名称对不上往来单位：在「对应单位」手选，或在【往来单位】填开票名称（只算税费）'
        if x['pi'] == -1:
            return '注意：手选的项目不在【项目档案】'
        if xx:
            pp = trim(x['pjpick'])
            if pp != '' and x['hi'] == 0:
                return '注意：这个项目没有这家客户在这家公司的合同（合同的已开票算不到）'
            if pp == '' and x['hi'] == 0 and sum(1 for h in self.ht if h['cu'] == x['ci'] * 1000 + x['ui']) > 1:
                return '注意：这家客户在这家公司有几个合同：项目手选一下'
            if pp == '' and x['hi'] == 0:
                return '注意：这家客户在这家公司没有合同（只算税费、发票汇总）'
        if abs(N(x['amt']) + N(x['tax']) - N(x['total'])) > 0.05:
            return '注意：金额＋税额≠价税合计'
        return ''

    # ------------------------------------------------------------------ 资金台帐
    def accounts(self):
        rows = self.D['accounts']
        self.acc = []
        for i, r in enumerate(rows):
            a = dict(name=r[0], co=r[1], type=r[2], open=r[3], state=r[5])
            a['ci'] = self.ci_of(r[1])
            a['tc'] = idx(r[2], ACC_TYPES, missing=0)
            names = [x[0] for x in rows[:i + 1]]
            dupl = [trim(x).lower() for x in names].count(trim(r[0]).lower()) > 1
            if dupl:
                t = '账户名称重复（台帐只认上面那个）'
            elif has_wild(r[0]):
                t = WILD
            elif a['ci'] == 0:
                t = '没选所属公司（这个账户的流水不算）'
            elif a['ci'] == -1:
                t = '所属公司不在【工程合同】的公司设置里'
            elif a['tc'] == 0:
                t = '注意：没选账户类型（按银行存款算）'
            elif trim(r[3]) != '' and not isnum(r[3]):
                t = '开账日余额要填数字'
            else:
                t = ''
            a['tip'] = t if trim(r[0]) else ''
            a['dup'] = dupl
            self.acc.append(a)
        self.acc_name = [a['name'] for a in self.acc]

    def categories(self):
        rows = [(n, t, l, cf, d_) for (n, t, l, cf, d_) in CATEGORIES] + [c[:5] for c in self.D['cats']]
        self.cat = []
        for i, (n, t, l, cf, d_) in enumerate(rows):
            tc = idx(t, CAT_TYPES, missing=0)
            if tc == T_COST:
                lc = match(l, COST_CLASSES) or 0
            elif tc == T_PL:
                lc = match(l, PL_ITEMS) or 0
            elif tc == T_TAX:
                lc = match(l, TAX_KINDS) or 0
            else:
                lc = 0
            cfc = idx(cf, CF_PICK, missing=0)
            self.cat.append(dict(name=n, tc=tc, lc=lc, cfc=cfc))
        self.cat_name = [c['name'] for c in self.cat]

    def funds(self):
        self.fj = []
        last_bal = {}
        for r in self.D['fj']:
            x = dict(r)
            g, h = r['inc'], r['exp']
            ai = idx(r['acc'], self.acc_name)
            x['ai'] = ai
            ci = N(self.acc[ai - 1]['ci']) if ai >= 1 else 0
            x['ci'] = ci
            ki = idx(r['cat'], self.cat_name)
            x['ki'] = ki
            S = self.cat[ki - 1]['tc'] if ki >= 1 else 0
            x['ty'] = S
            x['pi'] = pi = self.pi_of(r['pj'])
            x['ui'] = ui = self.ui_of(r['party'])
            if S != T_REC or pi < 1 or ci < 1:
                hi = 0
            else:
                k1 = (ci * 1000 + pi) * 1000 + max(ui, 0)
                hits = [j + 1 for j, hh in enumerate(self.ht) if hh['key'] == k1]
                if hits:
                    hi = hits[0]
                else:
                    hits = [j + 1 for j, hh in enumerate(self.ht) if hh['fb'] == (ci * 1000 + pi) * 1000]
                    hi = hits[0] if hits else 0
            x['hi'] = hi
            amt = N(g) - N(h)
            x['amt'] = amt
            dok = isnum(r['date']) and 36526 <= N(r['date']) < 73051
            x['mo'] = mo = self.mo2(r['date']) if dok else 0
            has = trim(g) != '' or trim(h) != ''
            numok = (trim(g) == '' or isnum(g)) and (trim(h) == '' or isnum(h))
            ok = mo > 0 and ai > 0 and ci > 0 and has and numok
            x['ok'] = 1 if ok else 0
            if ok:
                prior = last_bal.get(ai, N(self.acc[ai - 1]['open']))
                bal = xround(prior + amt, 2)
                last_bal[ai] = bal
                x['bal'] = bal
            else:
                x['bal'] = None
            q = ci
            lc = self.cat[ki - 1]['lc'] if ki >= 1 else self.cat[0]['lc']
            if not ok:
                kc = 0
            else:
                dq = (KIND_BS, q, BS_DQ)
                if S == T_REC:
                    k3 = (KIND_AR, q, hi) if hi > 0 else (KIND_BS, q, BS_DQ_AR)
                elif S == T_COST:
                    k3 = (KIND_PL, q, lc) if lc > 0 else dq
                elif S == T_PAY:
                    k3 = (KIND_AP, q, ui) if ui > 0 else (KIND_BS, q, BS_DQ_AP)
                elif S == T_PL:
                    k3 = (KIND_PL, q, PL_ITEM0 + lc) if lc > 0 else dq
                elif S == T_WL:
                    k3 = (KIND_WL, q, ui) if ui > 0 else (KIND_BS, q, BS_DQ_WL)
                elif S == T_LOAN_S:
                    k3 = (KIND_BS, q, BS_LOAN_S)
                elif S == T_LOAN_L:
                    k3 = (KIND_BS, q, BS_LOAN_L)
                elif S == T_CAP:
                    k3 = (KIND_BS, q, BS_CAP)
                elif S == T_TRF:
                    k3 = (KIND_BS, q, BS_TRF)
                elif S == T_FA:
                    k3 = (KIND_BS, q, BS_FA)
                elif S == T_TAX:
                    k3 = (KIND_TAX, q, lc) if lc > 0 else dq
                else:
                    k3 = dq
                kc = key(k3[0], k3[1], k3[2], mo)
            x['kc'] = kc
            x['kp'] = (pi * 100 + (lc if S == T_COST else N_CC + 1)) * KM + mo if ok and pi > 0 and S in (T_COST, T_PL) and lc > 0 else 0
            atype = self.acc[ai - 1]['tc'] if ai >= 1 else self.acc[0]['tc'] if self.acc else 0
            uc = self.un_oi[ui - 1] if ui > 0 else 0
            nolc = S in (T_COST, T_PL, T_TAX) and lc == 0
            if S == T_REC:
                t_ = 1
            elif S in (T_COST, T_PAY):
                t_ = 3
            elif S == T_PL:
                t_ = 2 if amt > 0 else (4 if lc == 1 else 6)
            elif S == T_WL:
                t_ = 16 if uc == q else ((13 if amt > 0 else 14) if uc > 0 else (2 if amt > 0 else 6))
            elif S in (T_LOAN_S, T_LOAN_L):
                t_ = 10 if amt > 0 else 11
            elif S == T_CAP:
                t_ = 9 if amt > 0 else 12
            elif S == T_TRF:
                t_ = 16
            elif S == T_FA:
                t_ = 7 if amt > 0 else 8
            elif S == T_TAX:
                t_ = 5
            else:
                t_ = 15
            cfo = self.cat[ki - 1]['cfc'] if ki >= 1 else self.cat[0]['cfc']
            if nolc:
                cfl = 15
            elif ki > 0 and S != T_TRF and cfo > 0 and not (S == T_WL and uc == q):
                cfl = cfo
            else:
                cfl = t_
            x['kf'] = (q * 100 + cfl) * KM + mo if ok and atype <= 4 else 0
            x['kr'] = q * KM + mo if ok and S == T_REC and hi > 0 and self.H(hi)['bc'] == 3 else 0
            x['ka'] = ai * KM + mo if ok else 0
            x['co'] = self.co_short[ci - 1] if ci >= 1 else ''
            x['tip'] = self.fj_tip(x, dok, has, numok, nolc, atype)
            self.fj.append(x)

    def fj_tip(self, x, dok, has, numok, nolc, atype):
        g, h, S = x['inc'], x['exp'], x['ty']
        content = trim(x['acc']) != '' or has or trim(x['cat']) != ''
        ok = x['ok'] == 1
        if trim(x['date']) == '' and content:
            return '没填日期（这一行不算）'
        if trim(x['date']) != '' and not dok:
            return '日期不对（这一行不算）'
        if x['mo'] == 0 and dok and content:
            return '（开账以前的，不算）'
        if trim(x['acc']) == '' and has:
            return '没填账户（这一行不算）'
        if x['ai'] == -1:
            return '账户不在【账户设置】（这一行不算）'
        if x['ai'] > 0 and x['ci'] < 1:
            return '这个账户在【账户设置】没选对所属公司（这一行不算）'
        if not numok:
            return '收入、支出要填数字（这一行不算）'
        if trim(x['acc']) != '' and not has:
            return '没填收入或支出（这一行不算）'
        if ok and x['ki'] == 0:
            return '没填明细科目（钱照样算在账户上，分类算待查）'
        if ok and x['ki'] == -1:
            return '明细科目不在【账户设置】的收支类别里（钱照样算，分类算待查）'
        if ok and S == 0:
            return '这个明细科目在【账户设置】没选类型（钱照样算，分类算待查）'
        if ok and nolc:
            return '这个明细科目在【账户设置】没选成本分类／利润表项目／税种（钱照样算，分类算待查）'
        if ok and S == T_REC and x['pi'] == 0:
            return '收工程款要填项目名称（分类算待查）'
        if ok and S == T_REC and x['pi'] == -1:
            return '项目不在【工程合同】的项目档案里（分类算待查）'
        if ok and S == T_REC and x['hi'] == 0:
            return '这家公司在这个项目没有对上合同：对方名称填合同方，或者这家公司在这个项目只登记一个合同（分类算待查）'
        if ok and S in (T_PAY, T_WL) and x['ui'] == 0:
            return '要填对方名称（往来单位）（分类算待查）'
        if ok and S in (T_PAY, T_WL) and x['ui'] == -1:
            return '对方名称不在【工程合同】的往来单位里（分类算待查）'
        if ok and S in (T_COST, T_PL) and x['pi'] == -1:
            return '注意：项目不在项目档案里（算公司共同成本／费用）'
        if ok and trim(g) != '' and trim(h) != '' and N(g) != 0 and N(h) != 0:
            return '注意：收入、支出都填了（按收入－支出算）'
        if ok and N(x['bal']) < -0.005 and atype != 4:
            return '注意：这个账户的余额成负数了'
        return ''

    # ------------------------------------------------------------------ 对方流水
    def stack(self):
        st = []          # (key, debit)
        ps = []          # (project cost key, amount)
        for x in self.fj:
            st.append((x['kc'], -x['amt']))
            ps.append((x['kp'], -x['amt']))
        for x in self.cb:
            if x['ok']:
                st.append((x['kd'], N(x['amt'])))
                st.append((x['kcr'], -N(x['amt'])))
                ps.append((x['kp'], N(x['amt'])))
        for x in self.tz:
            if x['ok']:
                st.append((x['kd'], N(x['amt'])))
                st.append((x['kcr'], -N(x['amt'])))
                ps.append((x['kp'], N(x['amt'])))
        self.open_st = []        # (company, debit)
        for x in self.qw:
            if x['ok']:
                st.append((key(KIND_AP, x['ci'], x['ui'], 0), -N(x['ap'])))
                st.append((key(KIND_WL, x['ci'], x['ui'], 0), N(x['ow'])))
                self.open_st += [(x['ci'], -N(x['ap'])), (x['ci'], N(x['ow']))]
        for x in self.qy:
            if x['ok']:
                ent, sg = QY_ENT[QY_ITEMS[x['ii'] - 1]]
                st.append((key(KIND_BS, x['ci'], ent, 0), sg * N(x['amt'])))
                self.open_st.append((x['ci'], sg * N(x['amt'])))
        self.st = [(k, v) for k, v in st if k]
        self.ps = [(k, v) for k, v in ps if k]
        self.st_ix = {}
        for k, v in self.st:
            self.st_ix.setdefault(k // KM, []).append((k % KM, v))
        self.ps_ix = {}
        for k, v in self.ps:
            self.ps_ix.setdefault(k // KM, []).append((k % KM, v))

    def S(self, kind, ci, ent, lo, hi):
        """SUMIFS(流_借, 流_键, >= k0+lo, <= k0+hi) (lo, hi within one key's month slots)"""
        return sum(v for m, v in self.st_ix.get(kind * K_KIND + ci * 1000 + ent, ()) if lo <= m <= hi)

    def P(self, p, k, lo, hi):
        return sum(v for m, v in self.ps_ix.get(p * 100 + k, ()) if lo <= m <= hi)

    # ------------------------------------------------------------------ selections
    def select(self):
        v = self.view
        self.last_mo = max([x['mo'] for x in self.fj] + [0])
        lm = self.last_mo
        y0 = self.y0
        if v['year'] is not None:
            self.year = int(v['year'])
        else:
            self.year = y0 + (lm - 1) // 12 if lm > 0 else y0
        if v['month'] is not None:
            self.month = max(1, min(12, int(v['month'])))
        else:
            self.month = (lm - 1) % 12 + 1 if lm > 0 and y0 + (lm - 1) // 12 == self.year else 12
        self.me = max(0, (self.year - y0) * 12 + self.month)
        self.yb = max(0, (self.year - y0) * 12)
        self.pm = max(0, self.me - 1)
        self.sel_co = (match(v['co'], self.co_short) or 0) if trim(v['co']) else 0
        self.block = self.sel_co if self.sel_co else N_CO + 1
        self.sel_pj = (match(v['pj'], self.pj_name) or 0) if trim(v['pj']) else 0

    # ------------------------------------------------------------------ ledgers
    def ledgers(self):
        self.zd()
        self.hd()
        self.xd()
        self.wd()
        self.sd()
        self.yd()
        self.bd()

    def zd(self):
        self.ZD = []
        seen = set()
        for i, a in enumerate(self.acc + [None] * (N_ACC - len(self.acc))):
            r = {}
            nmx = trim(a['name']) if a else ''
            if nmx and nmx.lower() in seen:
                nmx = ''
            if nmx:
                seen.add(nmx.lower())
            r['name'] = nmx
            r['ci'] = (N(a['ci']) if a else 0) if nmx else 0
            r['tc'] = max(1, a['tc'] if a else 0)
            r['open'] = N(a['open']) if (a and nmx) else 0
            ai = i + 1
            rows = [x for x in self.fj if x['ok'] and x['ai'] == ai]
            sm = lambda lo, hi: sum(x['amt'] for x in rows if lo <= x['mo'] <= hi)
            if nmx:
                r['y0'] = r['open'] + sm(1, self.yb)
                r['pm'] = r['open'] + sm(1, self.pm)
                r['me'] = r['open'] + sm(1, self.me)
                r['min'] = sum(x['amt'] for x in rows if x['mo'] == self.me and x['amt'] > 0)
                r['mout'] = -sum(x['amt'] for x in rows if x['mo'] == self.me and x['amt'] < 0)
                r['yin'] = sum(x['amt'] for x in rows if self.yb + 1 <= x['mo'] <= self.me and x['amt'] > 0)
                r['yout'] = -sum(x['amt'] for x in rows if self.yb + 1 <= x['mo'] <= self.me and x['amt'] < 0)
            else:
                for k in ('y0', 'pm', 'me', 'min', 'mout', 'yin', 'yout'):
                    r[k] = 0
            r['state'] = trim(a['state']) if a else ''
            r['show'] = 1 if nmx and (self.sel_co == 0 or r['ci'] == self.sel_co) else 0
            self.ZD.append(r)

    def hd(self):
        self.HD = []
        for h_i, x in enumerate(self.ht + [None] * (N_HT - len(self.ht))):
            hn = h_i + 1
            r = {}
            if x is None:
                for k in ('pi', 'ui', 'ci', 'ok', 'bc', 'amt', 'settle', 'qamt', 'ov', 'oi', 'orc', 'oc'):
                    r[k] = 0
                for t in '012':
                    for p in 'vicr':
                        r[p + t] = 0
                    r['ar' + t] = 0
                r['ar_open'] = 0
                r['show'] = r['ps'] = 0
                r['no'] = r['pj'] = r['party'] = r['co'] = r['state'] = ''
                r['qdue'] = ''
                self.HD.append(r)
                continue
            r.update(no=trim(x['no']), pj=trim(x['pj']), party=trim(x['party']), co=trim(x['co_v']), state=trim(x['state']),
                     kind=trim(x['kind']))
            r.update(pi=x['pi'], ui=x['ui'], ci=x['ci'], ok=x['ok'], bc=x['bc'], amt=N(x['amt']), settle=N(x['settle']),
                     qamt=N(x['qamt_v']), ov=N(x['ov']), oi=N(x['oi']), orc=N(x['orc']), oc=N(x['oc']))
            r['qdue'] = serial(x['qdue']) if isnum(x['qdue']) else ''
            for t, tag in ((self.yb, '0'), (self.pm, '1'), (self.me, '2')):
                if x['ok']:
                    v = r['ov'] + sum(N(c['amt']) for c in self.cz if c['kv'] and hn * KM + 1 <= c['kv'] <= hn * KM + t)
                    i_ = r['oi'] + sum(N(f['total']) for f in self.xx if f['kh'] and hn * KM + 1 <= f['kh'] <= hn * KM + t)
                    c_ = r['orc'] - self.S(KIND_AR, x['ci'], hn, 0, t)
                    rr = [v, i_, c_][max(1, r['bc']) - 1]
                else:
                    v = i_ = c_ = rr = 0
                r['v' + tag], r['i' + tag], r['c' + tag], r['r' + tag] = v, i_, c_, rr
                r['ar' + tag] = rr - c_
            r['ar_open'] = ([r['ov'], r['oi'], r['orc']][max(1, r['bc']) - 1] - r['orc']) if x['ok'] else 0
            r['show'] = 1 if x['ok'] and (self.sel_co == 0 or x['ci'] == self.sel_co) else 0
            r['ps'] = 1 if x['ok'] and self.sel_pj > 0 and x['pi'] == self.sel_pj else 0
            self.HD.append(r)

    def xd(self):
        self.XD = []
        vr, vt = 0.2, 0.13
        fj_, fjh, sl, slh, yh, yhh, lr, sd = 0.1, 0.5, 0.0006, 0.9, 0.0003, 0.5, 0.1, 0.05
        for p_i in range(N_PJ):
            p = p_i + 1
            r = {}
            if p_i < len(self.pj_name):
                r['name'] = trim(self.pj_name[p_i])
                r['ci'] = self.pj_ci[p_i]
                r['mgr'] = trim(self.pj_mgr[p_i])
                r['state'] = trim(self.pj_state[p_i])
            else:
                r.update(name='', ci=0, mgr='', state='')
            r['co'] = self.co_short[r['ci'] - 1] if r['ci'] >= 1 else ''
            hs = [h for h in self.HD if h['ok'] == 1 and h['pi'] == p]
            r['nh'] = len(hs)
            for k_, col in (('amt', 'amt'), ('settle', 'settle'), ('qamt', 'qamt'), ('oc', 'oc'), ('v2', 'v2'), ('i2', 'i2'), ('c2', 'c2'),
                            ('r2', 'r2'), ('r0', 'r0'), ('ar2', 'ar2'), ('v0', 'v0'), ('i0', 'i0'), ('c0', 'c0')):
                r[k_] = sum(h[col] for h in hs)
            for k in range(1, N_CC + 2):
                r[f'k{k}'] = self.P(p, k, 1, self.me)
                r[f'y{k}'] = self.P(p, k, 1, self.yb)
            r['cost'] = sum(r[f'k{k}'] for k in range(1, N_CC + 2)) + r['oc']
            r['ycost'] = sum(r[f'k{k}'] - r[f'y{k}'] for k in range(1, N_CC + 2))
            r['yrev'] = r['r2'] - r['r0']
            r['gp'] = r['r2'] - r['cost']
            r['ygp'] = r['yrev'] - r['ycost']
            r['gpr'] = '' if r['r2'] == 0 else r['gp'] / r['r2']
            v = r['v2']
            vat = v / (1 + vt) * vt * vr
            r['est'] = 0 if v == 0 else vat + vat * fj_ * fjh + v / (1 + vt) * sl * slh + v * yh * yhh + v / (1 + vt) * lr * sd
            r['xtax'] = sum(N(f['tax']) for f in self.xx if f['kpj'] and p * KM + 1 <= f['kpj'] <= p * KM + self.me)
            r['xamt'] = sum(N(f['amt']) for f in self.xx if f['kpj'] and p * KM + 1 <= f['kpj'] <= p * KM + self.me)
            r['jtax'] = sum(N(f['tax']) for f in self.jx if f['kpj'] and p * KM + 1 <= f['kpj'] <= p * KM + self.me and f['ded'] == 1)
            r['show'] = 1 if r['name'] and (self.sel_co == 0 or r['ci'] == self.sel_co) and (
                r['nh'] > 0 or r['cost'] != 0 or r['r2'] != 0 or r['c2'] != 0) else 0
            self.XD.append(r)

    def wd(self):
        self.WD = []
        for u_i in range(N_UN):
            u = u_i + 1
            r = {}
            r['name'] = trim(self.un_name[u_i]) if u_i < len(self.un_name) else ''
            r['oi'] = max(0, self.un_oi[u_i]) if u_i < len(self.un_name) else 0
            for tag, kind, t, sgn in (('ap2', KIND_AP, self.me, -1), ('ap0', KIND_AP, self.yb, -1), ('wl2', KIND_WL, self.me, 1),
                                      ('wl0', KIND_WL, self.yb, 1)):
                for j in range(1, N_CO + 1):
                    r[f'{tag}_{j}'] = sgn * self.S(kind, j, u, 0, t) if r['name'] else 0
            for tag in ('ap2', 'ap0', 'wl2', 'wl0'):
                vals = [r[f'{tag}_{j}'] for j in range(1, N_CO + 1)]
                r[tag + 's'] = sum(vals) if self.sel_co == 0 else vals[self.sel_co - 1]
            comp = lambda c: self.sel_co == 0 or c == self.sel_co
            lo, hi = self.yb + 1, self.me

            def unit_of(k):
                return (k // (K_KIND * KM), (k // KM) % 1000, (k // KM // 1000) % 100, k % KM)
            add = pay = out = in_ = 0
            if r['name']:
                for x in self.cb:
                    if x['ok'] and x['ui'] == u and comp(x['ci']) and lo <= x['mo'] <= hi:
                        add += N(x['amt'])
                for x in self.fj:
                    if x['ok'] and x['kc']:
                        kind, ent, ci, mo = unit_of(x['kc'])
                        if ent == u and comp(ci) and lo <= mo <= hi:
                            if kind == KIND_AP:
                                pay += -x['amt']
                            elif kind == KIND_WL:
                                if -x['amt'] > 0:
                                    out += -x['amt']
                                elif -x['amt'] < 0:
                                    in_ += x['amt']
            r['apadd'], r['appay'], r['wlout'], r['wlin'] = add, pay, out, in_
            r['show_ap'] = 1 if r['name'] and (r['ap2s'] != 0 or r['ap0s'] != 0 or add != 0 or pay != 0) else 0
            r['show_wl'] = 1 if r['name'] and (r['wl2s'] != 0 or r['wl0s'] != 0 or out != 0 or in_ != 0) else 0
            self.WD.append(r)
        self.WAGG = {}
        for t in ('2', '0'):
            for j in range(1, N_CO + 1):
                ap = [r[f'ap{t}_{j}'] for r in self.WD]
                wl = [(r['oi'], r[f'wl{t}_{j}']) for r in self.WD]
                self.WAGG[('应付账款', t, j)] = sum(v for v in ap if v > 0)
                self.WAGG[('预付账款', t, j)] = -sum(v for v in ap if v < 0)
                self.WAGG[('其他应收', t, j)] = sum(v for o, v in wl if o == 0 and v > 0)
                self.WAGG[('其他应付', t, j)] = -sum(v for o, v in wl if o == 0 and v < 0)
                self.WAGG[('内部往来应收', t, j)] = sum(v for o, v in wl if o > 0 and o != j and v > 0)
                self.WAGG[('内部往来应付', t, j)] = -sum(v for o, v in wl if o > 0 and o != j and v < 0)
                self.WAGG[('内部转账未达', t, j)] = sum(v for o, v in wl if o == j)

    def sd(self):
        self.SD = {}
        for ci in range(1, N_CO + 1):
            carry = 0
            for m in range(1, TAXM + 1):
                xs = [f for f in self.xx if f['kt'] == ci * KM + m]
                js = [f for f in self.jx if f['kt'] == ci * KM + m]
                r = dict(xamt=sum(N(f['amt']) for f in xs), xtax=sum(N(f['tax']) for f in xs),
                         jamt=sum(N(f['amt']) for f in js), jtax=sum(N(f['tax']) for f in js if f['ded'] == 1))
                r['prev'] = carry
                base = carry + r['xtax'] - r['jtax']
                r['base'] = base
                r['vat'] = max(0, base)
                r['carry'] = carry = min(0, base)
                r['fj'] = xround(r['vat'] * self.co_fj[ci - 1], 2)
                r['yh'] = xround((r['xamt'] + r['jamt']) * self.co_yh[ci - 1] * self.co_yhh[ci - 1], 2)
                r['est'] = r['vat'] + r['fj'] + r['yh']
                for k in (1, 2, 3):
                    r[f'p{k}'] = self.S(KIND_TAX, ci, k, m, m)
                self.SD[(ci, m)] = r

    def yd(self):
        """YD[(c, line)] = [年前, 1..12月, 本年]"""
        self.YD = {}
        slots = [(1, self.yb)] + [(self.yb + j, self.yb + j) for j in range(1, 13)]
        rev_src = []
        for x in self.cz:
            if x['rk']:
                rev_src.append((x['rk'], N(x['amt'])))
        for f in self.xx:
            if f['rk']:
                rev_src.append((f['rk'], N(f['total'])))
        for x in self.fj:
            if x['kr']:
                rev_src.append((x['kr'], x['amt']))
        for x in self.tz:
            if x['rk']:
                rev_src.append((x['rk'], N(x['amt'])))
        for c in range(1, N_CO + 1):
            L = {}

            def put(line, vals):
                L[line] = vals
            put('营业收入', [sum(v for k, v in rev_src if c * KM + lo <= k <= c * KM + hi) for lo, hi in slots])
            for k, cc in enumerate(COST_CLASSES, 1):
                put(f'营业成本-{cc}', [self.S(KIND_PL, c, k, lo, hi) for lo, hi in slots])
            put('营业成本合计', [sum(L[f'营业成本-{cc}'][s] for cc in COST_CLASSES) for s in range(13)])
            put('毛利', [L['营业收入'][s] - L['营业成本合计'][s] for s in range(13)])
            for line in ('销售费用', '管理费用-职工薪酬', '管理费用-其他', '财务费用', '营业外支出'):
                put(line, [self.S(KIND_PL, c, PL_ITEM0 + PL_ITEMS.index(line) + 1, lo, hi) for lo, hi in slots])
            put('营业外收入', [-self.S(KIND_PL, c, PL_ITEM0 + PL_ITEMS.index('营业外收入') + 1, lo, hi) for lo, hi in slots])
            for k, line in enumerate(('实缴增值税及附加', '实缴企业所得税', '实缴其他税费'), 1):
                put(line, [self.S(KIND_TAX, c, k, lo, hi) for lo, hi in slots])
            sdsum = lambda col, lo, hi: sum(self.SD[(c, m)][col] for m in range(max(1, lo), min(TAXM, hi) + 1)) if hi >= lo else 0
            put('估算增值税', [sdsum('vat', lo, hi) for lo, hi in slots])
            put('估算附加', [sdsum('fj', lo, hi) for lo, hi in slots])
            put('估算印花', [sdsum('yh', lo, hi) for lo, hi in slots])
            put('估算税金合计', [L['估算增值税'][s] + L['估算附加'][s] + L['估算印花'][s] for s in range(13)])
            for line, col in (('销项金额', 'xamt'), ('销项税额', 'xtax'), ('进项金额', 'jamt'), ('进项税额', 'jtax')):
                put(line, [sdsum(col, lo, hi) for lo, hi in slots])
            if self.taxmode == 2:
                put('税金及附加', list(L['估算税金合计']))
            else:
                put('税金及附加', [L['实缴增值税及附加'][s] + L['实缴其他税费'][s] for s in range(13)])
            put('营业利润', [L['毛利'][s] - L['税金及附加'][s] - L['销售费用'][s] - L['管理费用-职工薪酬'][s] - L['管理费用-其他'][s]
                         - L['财务费用'][s] for s in range(13)])
            put('利润总额', [L['营业利润'][s] + L['营业外收入'][s] - L['营业外支出'][s] for s in range(13)])
            cum, run_ = [], 0
            for s in range(13):
                run_ += L['利润总额'][s]
                cum.append(run_)
            put('累计利润总额', cum)
            rate = self.co_sd[c - 1]
            est_it = []
            for s in range(13):
                prev = cum[s - 1] if s > 0 else 0
                est_it.append(xround(rate * (max(0, cum[s]) - max(0, prev)), 2))
            put('估算所得税', est_it)
            put('所得税费用', list(est_it) if self.taxmode == 2 else list(L['实缴企业所得税']))
            put('净利润', [L['利润总额'][s] - L['所得税费用'][s] for s in range(13)])
            for k, item in enumerate(CF_ITEMS, 1):
                k0 = (c * 100 + k) * KM
                put(f'现金-{item}', [sum(x['amt'] for x in self.fj if x['kf'] and k0 + lo <= x['kf'] <= k0 + hi) for lo, hi in slots])
            put('现金净增加', [sum(L[f'现金-{item}'][s] for item in CF_ITEMS) for s in range(13)])
            for line, vals in L.items():
                yr = (vals[self.month] if line == '累计利润总额' else
                      sum(vals[j] for j in range(1, 13) if self.yb + j <= self.me))
                self.YD[(c, line)] = vals + [yr]
        lines = {ln for (_c, ln) in self.YD}
        for line in lines:
            vals = [sum(self.YD[(c, line)][s] for c in range(1, N_CO + 1)) for s in range(13)]
            yr = vals[self.month] if line == '累计利润总额' else sum(vals[j] for j in range(1, 13) if self.yb + j <= self.me)
            self.YD[(N_CO + 1, line)] = vals + [yr]

    def ydcum(self, c, line, t):
        vals = self.YD[(c, line)]
        if t == '0':
            return vals[0]
        return vals[0] + sum(vals[j] for j in range(1, 13) if self.yb + j <= self.me)

    def bd(self):
        self.BD = {}
        for t in ('2', '0'):
            mo = self.me if t == '2' else self.yb
            accv = 'me' if t == '2' else 'y0'
            arv = 'ar2' if t == '2' else 'ar0'
            for c in range(1, N_CO + 1):
                accs = [z for z in self.ZD if z['ci'] == c]
                f = {}
                st = lambda kind, e: self.S(kind, c, e, 0, mo)
                W = lambda label: self.WAGG[(label, t, c)]
                f['货币资金'] = sum(z[accv] for z in accs if z['tc'] <= 3) + sum(z[accv] for z in accs if z['tc'] == 4 and z[accv] > 0)
                f['应收票据及应收款项融资'] = sum(z[accv] for z in accs if z['tc'] >= 5 and z[accv] > 0)
                f['应收账款'] = sum(h[arv] for h in self.HD if h['ci'] == c and h[arv] > 0)
                f['预付账款'] = W('预付账款')
                f['待查'] = sum(st(KIND_BS, e) for e in (BS_DQ, BS_DQ_WL, BS_DQ_AP, BS_DQ_AR))
                f['其他应收款'] = W('其他应收') + max(0, f['待查'])
                f['内部往来（应收）'] = W('内部往来应收')
                f['内部转账未达'] = W('内部转账未达') + st(KIND_BS, BS_TRF)
                f['固定资产'] = st(KIND_BS, BS_FA)
                f['其他资产'] = st(KIND_BS, BS_OA)
                f['资产合计'] = sum(f[x] for x in ('货币资金', '应收票据及应收款项融资', '应收账款', '预付账款', '其他应收款', '内部往来（应收）',
                                               '内部转账未达', '固定资产', '其他资产'))
                f['短期借款'] = -st(KIND_BS, BS_LOAN_S)
                f['长期借款'] = -st(KIND_BS, BS_LOAN_L)
                f['应付票据'] = -sum(z[accv] for z in accs if z['tc'] >= 5 and z[accv] < 0)
                f['应付账款'] = W('应付账款')
                f['预收账款'] = -sum(h[arv] for h in self.HD if h['ci'] == c and h[arv] < 0)
                f['其他应付款'] = W('其他应付') + max(0, -f['待查']) - sum(z[accv] for z in accs if z['tc'] == 4 and z[accv] < 0)
                f['内部往来（应付）'] = W('内部往来应付')
                est = sum(self.SD[(c, m)]['est'] for m in range(1, min(TAXM, mo) + 1)) + self.ydcum(c, '估算所得税', t)
                paid = sum(st(KIND_TAX, e) for e in (1, 2, 3))
                f['估算累计'], f['实缴累计'] = est, paid
                f['应交税费'] = -st(KIND_BS, BS_TAXP) + (est - paid if self.taxmode == 2 else 0)
                f['其他负债'] = -st(KIND_BS, BS_OL)
                f['负债合计'] = sum(f[x] for x in ('短期借款', '长期借款', '应付票据', '应付账款', '预收账款', '其他应付款', '内部往来（应付）',
                                               '应交税费', '其他负债'))
                f['实收资本'] = -st(KIND_BS, BS_CAP)
                f['开账权益'] = (sum(z['open'] for z in self.ZD if z['ci'] == c) + sum(h['ar_open'] for h in self.HD if h['ci'] == c)
                              + sum(v for cc, v in self.open_st if cc == c))
                f['开账实收资本'] = -self.S(KIND_BS, c, BS_CAP, 0, 0)
                f['累计净利润'] = self.ydcum(c, '净利润', t)
                f['累计利润总额'] = self.ydcum(c, '利润总额', t)
                f['未分配利润'] = f['开账权益'] + f['累计净利润']
                f['所有者权益合计'] = f['实收资本'] + f['未分配利润']
                f['负债和所有者权益合计'] = f['负债合计'] + f['所有者权益合计']
                f['核对'] = xround(f['资产合计'] - f['负债和所有者权益合计'], 2)
                for k, v in f.items():
                    self.BD[(t, c, k)] = v
            for k in {kk for (tt, cc, kk) in self.BD if tt == t}:
                self.BD[(t, N_CO + 1, k)] = sum(self.BD[(t, c, k)] for c in range(1, N_CO + 1))
        for t, accv in (('2', 'me'), ('1', 'pm'), ('0', 'y0')):
            for c in range(1, N_CO + 1):
                self.BD[('cash' + t, c)] = sum(z[accv] for z in self.ZD if z['ci'] == c and z['tc'] <= 4)
            self.BD[('cash' + t, N_CO + 1)] = sum(self.BD[('cash' + t, c)] for c in range(1, N_CO + 1))


WILD = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


def key(kind, ci, ent, mo):
    return ((kind * K_KIND + ci * 1000 + ent) * KM + mo)
