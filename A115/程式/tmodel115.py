"""Independent Python model of the A096 books for the tests: from the fake ledger (tdata115) it works out what every automatic column of the
entry book and every 底稿 / report cell should show, by the business rules (part 1: the entry book, the voucher lines, 月度底稿, 贷款底稿,
期初底稿, 科目底稿; part 2 in tmodel115b: 往来、资产、账户、类别底稿, 资产负债表, vouchers, 明细账). Whether a row counts comes from its
expected 问题提示 (red = not counted; 资金台帐 rows that are red for a classification reason still count in the account, their 分类 goes to
待查); the 会计科目 and 手工凭证 rows are worked out by the rules and checked against the expected tips."""
import calendar
import datetime as dt
import math
from layout115 import *
from rbase115 import N_SDD
from presets115 import WX_FEE_CAT
import tdata115 as T

D = dt.date
EPOCH = D(1899, 12, 30)
E5 = 100000
ZJ_NOT_OK = {T.M_DATE, T.M_NODATE, T.M_BEFORE, MON_MSG, T.M_ACC, T.M_BOTH, T.M_NOAMT, '收入、支出要填数字', '【基础资料】还没有账户'}


def serial(d):
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - EPOCH).days


def from_serial(n):
    return EPOCH + dt.timedelta(days=int(n))


def rnd(x, n=2):
    """Excel / LibreOffice ROUND: 15 significant digits first, then half away from zero"""
    if x == 0:
        return 0.0
    x = float(f'{x:.15g}')
    q = 10 ** n
    return math.floor(abs(x) * q + 0.5) / q * (1 if x > 0 else -1)


def red(tip):
    return bool(tip) and not tip.startswith('注意') and not tip.startswith('（')


def counts(tip):
    return not tip or tip.startswith('注意')


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def isdate(v):
    return isinstance(v, D)


def N(v):
    return v if isnum(v) else 0


def tr(v):
    return '' if v is None else str(v).strip()


def rate(v):
    """rate_of: 5% / 0.05 / 5 / "5%" → 0.05; None when empty or not a number"""
    if tr(v) == '':
        return None
    if isnum(v):
        x = float(v)
    else:
        s = tr(v)
        try:
            x = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return None
    return x / 100 if x >= 1 else x


def eomonth(d):
    return D(d.year, d.month, calendar.monthrange(d.year, d.month)[1])


def edate(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y += d.year
    return D(y, m + 1, min(d.day, calendar.monthrange(y, m + 1)[1]))


def div(a, b):
    return '' if abs(b) < 0.000001 else a / b


def code_of(x, items):
    t = tr(x)
    return items.index(t) + 1 if t in items else 0


def wild(s):
    return any(ch in tr(s) for ch in '*?~')


SEPS = [('～', '~'), ('至', '~'), ('—', '~'), ('－', '~'), ('-', '~'), ('/', '.'), ('年', '.'), ('月', '.'), ('日', '')]


def pdate(x):
    """"2026.10.1" → date (DATE rolls an over-long day into the next month), None when it is not y.m.d"""
    try:
        f1 = x.index('.')
        f2 = x.index('.', f1 + 1)
        y, m, d = float(x[:f1]), float(x[f1 + 1:f2]), float(x[f2 + 1:f2 + 10])
    except ValueError:
        return None
    if not (2000 <= y <= 2100 and 1 <= m <= 12 and 1 <= d <= 31):
        return None
    return D(int(y), int(m), 1) + dt.timedelta(days=int(d) - 1)


def parse_period(text):
    s = tr(text)
    for a, b in SEPS:
        s = s.replace(a, b)
    if '~' not in s:
        return None, None
    i = s.index('~')
    return pdate(s[:i].strip()), pdate(s[i + 1:].strip())


GS_CODE = {}
for k_, v_ in GS_NAMES.items():
    GS_CODE[v_] = k_
    for a_ in GS_ALIAS.get(k_, []):
        GS_CODE[a_] = k_
PL_LO, PL_HI = SYS['rev'] * 1000, SYS['itax'] * 1000 + 999
SYS_KEY = {i + 1: k for i, (k, *_r) in enumerate(SYS_KM)}


class Model:
    def __init__(self, d, year=None, month=None):
        self.d = d
        self.open = d['set']['open']
        self.salv, self.days = 0.05, 30
        self.power = 10 * 480 + 10 * 160
        self.piles = 20
        self.loss_alert = 0.08
        self._km()
        self._master()
        self._zc()
        self._ht()
        self._ln()
        self._zj()
        self._sdr()
        self._gj()
        self._dj()
        self._sg()
        self._qc()
        dates = [serial(self.open)] + [r['du'] for r in self.zj if r['mi'] > 0] + [r['du'] for r in self.sdr if r['mi'] > 0] + \
                [r['du'] for r in self.gj if r['mi'] > 0] + [serial(a['bdu']) for a in self.zca if a['ok'] and a['bi'] > 0] + \
                [serial(a['disp']) for a in self.zca if a['gk'] > 0] + [s['du'] for s in self.sg if s['m'] > 0]
        self.last_date_e = from_serial(max(dates))                          # 录入本的最后记录日、最后月序（不含订单本）
        self.last_m_e = min(N_MON, max(1, self.mon(self.last_date_e)))
        self._ob()
        self.last_date = from_serial(max(serial(self.last_date_e), self.obm_last))   # 报表本：再加订单本最后有订单的月底
        self.last_m = min(N_MON, max(1, self.last_m_e, self.mon(self.last_date)))
        self._sdd()
        self._assets_late()
        self._loans_late()
        self._balances()
        y = year if year else self.last_date.year
        mo = min(12, max(1, month)) if month else (self.last_date.month if y == self.last_date.year else 12)
        self.y, self.mo = y, mo
        self.ms = (y - self.open.year) * 12 + mo - self.open.month + 1     # 月序
        self.m0 = self.ms - mo + 1                                         # 年初月序
        self.cur = self.ms if 1 <= self.ms <= N_MON else -1                # 本月序
        self.e = max(0, min(N_MON, self.ms))                               # 末序
        self.b = max(0, min(N_MON, self.ms - 1))                           # 月初序
        self.s = max(0, min(N_MON, self.m0 - 1))                           # 初序
        self.ys = max(1, self.m0)                                          # 年起序
        self.month_end = eomonth(D(y, mo, 1))
        self.days_in = self.month_end.day
        self._lines()
        self._qcd()
        self._dkd()
        self._ydd()
        self._kmd()

    # ------------------------------------------------------------ helpers
    def mon(self, x):
        return (x.year - self.open.year) * 12 + x.month - self.open.month + 1

    def ym(self, i):
        return self.m0 + i - 1

    def me(self, m):
        """month end of month number m"""
        d0 = edate(D(self.open.year, self.open.month, 1), m - 1)
        return eomonth(d0)

    def idx_name(self, rows, key, name):
        n = tr(name)
        if not n:
            return 0
        for j, r in enumerate(rows, 1):
            if tr(r[key]) == n:
                return j
        return 0

    def unit_idx(self, name):
        return self.idx_name(self.units, 'name', name)

    def pv(self, p):
        return p > 0 and self.units[p - 1]['ok']

    def acc_idx(self, name):
        return self.idx_name(self.accounts, 'name', name)

    def cat_idx(self, name):
        return self.idx_name(self.cats, 'name', name)

    def kv(self, j):
        return j > 0 and self.K[j - 1]['ok']

    def kx(self, key, j):
        return self.K[j - 1][key] if j > 0 else 0

    def km_of(self, x):
        """会计科目 position of a typed 科目: 0 blank, −1 not there"""
        t = tr(x)
        if t == '':
            return 0
        lead = t.split(' ')[0]
        code = -1
        if len(lead) in (4, 6):
            try:
                code = float(lead) * (100 if len(lead) == 4 else 1)
            except ValueError:
                code = -1
        for j, r in enumerate(self.K, 1):
            if r['cn'] == code:
                return j
        for j, r in enumerate(self.K, 1):
            if r['name'] is not None and str(r['name']) == t:
                return j
        return -1

    def full(self, key):
        return self.K[SYS[key] - 1]['full']

    # ------------------------------------------------------------ 会计科目
    def _km(self):
        rows = [dict(kind='sys', key=k, code=c, name=n, aux=a, bs=b, note=nt, tip='') for (k, c, n, a, b, nt) in SYS_KM]
        rows += [dict(kind='own', key=None, code=c, name=n, aux=a, bs=b, note=nt, tip='') for (c, n, a, b, nt) in KM_PRESET]
        rows += [dict(kind='own', key=None, code=c, name=n, aux=a, bs=b, note=nt, tip=tp) for (c, n, a, b, nt, tp) in self.d['km']]
        while len(rows) < N_KM:
            rows.append(dict(kind='own', key=None, code=None, name=None, aux=None, bs=None, note=None, tip=''))
        for j, r in enumerate(rows, 1):
            r['j'] = j
            t = tr(r['code'])
            cn = 0
            if len(t) in (4, 6):
                try:
                    cn = float(t) * (100 if len(t) == 4 else 1)
                except ValueError:
                    cn = 0
            cn = int(cn) if cn == int(cn) else cn
            r['cn'] = cn
            r['t'] = t
            r['lvl'] = 0 if cn == 0 else (1 if len(t) == 4 else 2)
            r['ci'] = int(cn // 100000) if cn else 0
            ci = r['ci']
            r['dr'] = 1 if ci == 1 else -1 if ci in (2, 3) else ((-1 if cn // 10000 <= 53 else 1) if ci == 5 else 0)
            r['sys'] = j if r['kind'] == 'sys' else 0
        for r in rows:
            r['par'] = 0
            if r['lvl'] == 2:
                want = (r['cn'] // 100) * 100
                r['par'] = next((x['j'] for x in rows if x['cn'] == want), 0)
            r['first'] = 1 if r['cn'] and next(x['j'] for x in rows if x['cn'] == r['cn']) == r['j'] else 0
        # ax, bsi (own: blank = the parent's)
        for r in rows:
            if r['kind'] == 'sys':
                r['ax'], r['bsi'] = AX[r['aux']], BI[r['bs']]
        for r in sorted(rows, key=lambda x: x['lvl']):
            if r['kind'] == 'sys':
                continue
            par = rows[r['par'] - 1] if r['par'] else None
            r['ax'] = (par['ax'] if par else 0) if tr(r['aux']) == '' else code_of(r['aux'], AUX_TYPES) - 1
            r['bsi'] = (par['bsi'] if par else 0) if tr(r['bs']) == '' else code_of(r['bs'], BS_ITEMS)
        bs_ok = {BI[x] for x in BS_CUSTOM}
        for r in rows:
            nm_ok = tr(r['name']) != '' and not wild(r['name'])
            if r['kind'] == 'sys':
                want = int(r['code']) * (100 if len(r['code']) == 4 else 1)
                r['ok'] = 1 if r['cn'] == want and r['first'] and nm_ok else 0
                self._km_flags(r)
        for r in sorted(rows, key=lambda x: x['lvl']):
            if r['kind'] == 'sys':
                continue
            par = rows[r['par'] - 1] if r['par'] else None
            nm_ok = tr(r['name']) != '' and not wild(r['name'])
            r['ok'] = 1 if (nm_ok and r['cn'] > 0 and r['first'] and 1 <= r['ci'] <= 3 and
                            (r['lvl'] == 1 or (par is not None and r['cn'] % 100 != 0 and par.get('kid') == 1)) and r['ax'] in (0, 1) and
                            (r['lvl'] == 1 or r['ax'] == (par['ax'] if par else 0)) and r['bsi'] in bs_ok) else 0
            self._km_flags(r)
        for r in rows:
            r['hasch'] = 1 if r['cn'] and any(x['par'] == r['j'] and x['ok'] for x in rows) else 0
            r['full'] = f'{r["t"]} {tr(r["name"])}' if r['ok'] else ''
            r['cls'] = '' if r['ci'] == 0 else ['资产', '负债', '所有者权益', '成本', '损益'][max(1, min(5, r['ci'])) - 1]
            r['dirt'] = '借' if r['dr'] == 1 else '贷' if r['dr'] == -1 else ''
            if r['kind'] == 'own' and r['code'] is not None and r is not rows[N_SYS]:
                assert bool(r['ok']) == counts(r['tip']), (r['code'], r['name'], r['ok'], r['tip'])
        self.K = rows

    def _km_flags(self, r):
        sk = SYS_KEY.get(r['sys'])
        ok = r['ok'] == 1
        g1 = r['bsi'] in G1_BS
        g2 = r['bsi'] in G2_BS
        r['grp'] = (1 if g1 else 2 if g2 else 0) if r['ax'] == 1 else 0
        r['man'] = 1 if ok and (r['sys'] == 0 or sk in MAN_SYS) else 0
        r['oq'] = 1 if ok and ((r['sys'] == 0 and r['ci'] <= 3) or sk in OQ_SYS) else 0
        r['kid'] = 1 if ok and ((r['sys'] == 0 and r['lvl'] == 1) or sk in KID_SYS) else 0

    # ------------------------------------------------------------ 基础资料、往来单位
    def _master(self):
        self.accounts = []
        for i, (n, t, o) in enumerate(self.d['accounts'], 1):
            ti = max(1, code_of(t, ACC_TYPES))
            self.accounts.append(dict(i=i, name=n, type=t, t=ti, open=N(o), ok=True, km=SYS[ACC_KM[ACC_TYPES[ti - 1]]]))
        self.cats = []
        seen = set()
        for i, c in enumerate(self.d['cats'], 1):
            name, typ, gs, cg, km, note = (list(c) + [None] * 6)[:6]
            ct = code_of(typ, CAT_TYPES)
            if ct == CT['借款利息'] and tr(gs) == '':
                g = 5
            else:
                g = GS_CODE.get(tr(gs), 0)
            first = name not in seen
            seen.add(name)
            cgc = (N_CG if tr(cg) == '' else max(1, code_of(cg, CG_NAMES))) if ct == CT['费用'] else 0
            if first and ct == CT['费用'] and g in GS_EXP:
                lf = g
            elif first and ct == CT['收入'] and g in GS_INC:
                lf = g
            elif first and ct == CT['借款利息'] and g == 5:
                lf = 5
            else:
                lf = 0
            kmi = (SYS['oar'] if ct == CT['往来款'] else 0) if tr(km) == '' else self.km_of(km)
            self.cats.append(dict(i=i, name=name, ct=ct, gs=g, cg=cgc, lf=lf, first=first, km=kmi,
                                  ax=(self.K[kmi - 1]['ax'] if kmi > 0 else 0), pl=(SYS[GS_KM[lf]] if lf else 0),
                                  tip=T.CAT_TIPS.get(name, '')))
        self.units = []
        seen = set()
        dflt = {'2203': 'adv', '1122': 'ar', '1123': 'pre', '2202': 'ap', '2211': 'wage', '2241': 'oap'}
        for j, u in enumerate(self.d['units'], 1):
            name, typ, km, share, days, ar0, ap0, o0, tip = u
            first = name not in seen
            seen.add(name)
            ti = code_of(typ, DW_TYPES)
            km_text = km if km is not None else (self.full(dflt[DW_KM_DEFAULT[DW_TYPES[ti - 1]]]) if ti else '')
            ki = self.km_of(km_text)
            kg = self.K[ki - 1]['grp'] if ki > 0 else 0
            ok = counts(tip)
            rule_ok = (tr(name) != '' and first and ti > 0 and not wild(name) and self.kv(ki) and kg > 0 and
                       all(v is None or isnum(v) for v in (days, ar0, ap0, o0)) and (tr(share) == '' or rate(share) is not None))
            assert ok == rule_ok, (name, tip)
            sh = (share / 100 if share >= 1 else share) if isnum(share) else 0
            self.units.append(dict(j=j, name=name, type=typ, t=ti, ok=ok, first=first, km_text=km_text, km=ki, kgrp=kg,
                                   share=sh if ok else 0, days=(max(0, int(days)) if isnum(days) else self.days),
                                   ar0=N(ar0), ap0=N(ap0), o0=N(o0), tip=tip))

    def ukm(self, p):
        """单位科目 of unit p (INDEX(…,MAX(1,p)))"""
        return self.units[max(1, p) - 1]['km'] if self.units else 0

    def ugrp(self, p):
        return self.units[max(1, p) - 1]['kgrp'] if self.units else 0

    # ------------------------------------------------------------ 资产登记
    def _zc(self):
        self.zca = []
        keys = []
        for i, x in enumerate(self.d['zc'], 1):
            no, name, kind, qty, party, cost, buy, book, start, months, salv, pre, pl, disp, dprice, tip = x
            key = '#' + tr(no) if tr(no) else ''
            first = bool(key) and key not in keys
            keys.append(key)
            kind_i = code_of(kind, ZC_KINDS)
            grp = 0 if kind_i == 0 else (1 if kind_i <= len(ZC_FA) else 2 if kind_i == ZK['长期待摊费用'] else 3)
            content = any(tr(v) for v in (no, name, kind, cost, book))
            months_v = months if months is not None else (ZC_MONTHS[tr(kind)] if content and kind_i else '')
            salv_v = salv if salv is not None else ((self.salv if grp == 1 else 0) if content and kind_i else '')
            pl_v = pl if pl is not None else (('营业成本' if tr(kind) in ZC_PL_DEFAULT else '管理费用') if content and kind_i else '')
            pl_i = code_of(pl_v, ZC_PL)
            bdu = book if isdate(book) else 0
            bi = self.mon(bdu) if bdu else 0
            s = self.mon(start) if isdate(start) else (bi + 1 if grp == 1 else bi)
            n = max(0, int(months_v)) if isnum(months_v) else 0
            sv = rate(salv_v)
            if sv is None:
                sv = 0 if tr(salv_v) == '' else ''
            ok = counts(tip)
            p = self.unit_idx(party)
            a = dict(i=i, no=no, name=name, kind=kind, party=party, cost=N(cost), book=book, start=start, disp=disp, dprice=N(dprice), pre=pre,
                     tip=tip, key=key, first=first, kind_i=kind_i, grp=grp, p=p, pl_i=pl_i, months_v=months_v, salv_v=salv_v, pl_v=pl_v,
                     bdu=bdu, bi=bi, s=s, n=n, sv=sv, ok=ok, content=content)
            if ok:
                cap = rnd(a['cost'] * (1 - sv))
                mdep = rnd(cap / n) if n > 0 else 0
                elapsed = max(0, min(n, 1 - s))
                base = pre if isnum(pre) else (cap if elapsed >= n else mdep * elapsed)
            else:
                cap = mdep = base = 0
            s1 = max(1, s)
            last = s + n - 1
            di = self.mon(disp) if ok and isdate(disp) else FAR
            end = min(last, di)
            adjm = last if ok and s1 <= last <= di else 0
            adj = rnd(cap - base - mdep * (last - s1 + 1)) if adjm > 0 else 0
            cumd = (base + mdep * max(0, end - s1 + 1) + (adj if 0 < adjm <= end else 0)) if ok else 0
            gain = rnd(a['dprice'] - (a['cost'] - cumd)) if ok and di < FAR else 0
            isnew = 1 if ok and bdu and bdu >= self.open else 0
            hd = -rnd(a['cost']) if isnew and p > 0 else 0
            akm = ({1: SYS['fa'] * 1000 + kind_i, 2: SYS['lt'] * 1000, 3: SYS['ppd'] * 1000}[grp]) if ok else 0
            dsp = ok and di < FAR and di >= 1
            dfa = dsp and grp == 1
            a.update(cap=cap, mdep=mdep, base=base, s1=s1, last=last, di=di, end=end, adjm=adjm, adj=adj, cumd=cumd, gain=gain, isnew=isnew,
                     hd=hd, sk=(serial(bdu) * E5 + SK_OFF['zc'] + i if hd != 0 else 0), gk=(di if ok and di < FAR else 0), akm=akm,
                     dd=(serial(disp) if dsp else 0), vkA=(bi * E5 + i if isnew else 0), vkC=(di * E5 + i if dsp else 0))
            sl = {}
            sl['A'] = (akm, bi, rnd(a['cost'])) if isnew else (0, 0, 0)
            if isnew:
                kb = self.units[p - 1]['km'] * 1000 + p if p > 0 else SYS['eqp'] * 1000 + i
                sl['B'] = (kb, bi, -rnd(a['cost']))
            else:
                sl['B'] = (0, 0, 0)
            sl['C'] = (SYS['eqp'] * 1000 + i, di, rnd(a['dprice'])) if dsp else (0, 0, 0)
            sl['D'] = (SYS['accd'] * 1000 + kind_i, di, rnd(cumd)) if dfa else (0, 0, 0)
            sl['E'] = (akm, di, -rnd(a['cost'] - (0 if grp == 1 else cumd))) if dsp else (0, 0, 0)
            sl['F'] = (SYS['gain'] * 1000 + 9, di, -gain) if dsp else (0, 0, 0)
            a['sl'] = sl
            a['wk'] = (self.ugrp(p) * 1000 + p if self.ugrp(p) > 0 else 0) if isnew and p > 0 else 0
            self.zca.append(a)

    def asset_idx(self, code):
        if tr(code) == '':
            return 0
        key = '#' + tr(code)
        for a in self.zca:
            if a['key'] == key:
                return a['i']
        return -1

    def av(self, ai):
        return ai > 0 and self.zca[ai - 1]['ok']

    def _assets_late(self):
        L = self.last_m_e
        for a in self.zca:
            if a['ok']:
                ul = min(a['end'], L)
                a['accum'] = rnd(a['base'] + a['mdep'] * max(0, ul - a['s1'] + 1) + (a['adj'] if 0 < a['adjm'] <= ul else 0))
                a['net'] = 0 if a['di'] <= L else rnd(a['cost'] - a['accum'])
            else:
                a['accum'] = a['net'] = ''

    def ca(self, a, M):
        """depreciation after 开账 up to month M (not past the last record month)"""
        if not a['ok']:
            return 0
        n_ = min(M, self.last_m)
        return a['mdep'] * max(0, min(a['end'], n_) - a['s1'] + 1) + (a['adj'] if 0 < a['adjm'] <= n_ else 0)

    def dep_month(self, a, m):
        if not a['ok'] or m > self.last_m:
            return 0
        v = a['mdep'] if a['s1'] <= m <= a['end'] else 0
        return v + (a['adj'] if a['adjm'] == m else 0)

    # ------------------------------------------------------------ 合同台账
    def _ht(self):
        self.ht = []
        for i, x in enumerate(self.d['ht'], 1):
            no, date, name, typ, amt, party, copies, state, term, inv, tip = x
            ok = counts(tip)
            self.ht.append(dict(i=i, no=no, date=date, name=name, type=typ, amt=amt, party=party, copies=copies, state=state, term=term,
                                inv=inv, tip=tip, ok=ok, key=('#' + tr(no) if tr(no) else ''), p=self.unit_idx(party),
                                ti=code_of(typ, HT_TYPES)))
        for h in self.ht:
            h['one'] = 1 if h['ok'] and h['p'] > 0 and sum(1 for g in self.ht if g['ok'] and g['p'] == h['p'] and g['ti'] == h['ti']) == 1 else 0

    def ht_idx(self, code):
        if tr(code) == '':
            return 0
        key = '#' + tr(code)
        for h in self.ht:
            if h['key'] == key:
                return h['i']
        return -1

    # ------------------------------------------------------------ 贷款登记
    def _ln(self):
        self.ln = []
        keys = []
        for i, x in enumerate(self.d['ln'], 1):
            no, party, typ, d1, d2, amt, rt, how, km, p0, i0, repay, note, tip = x
            content = any(tr(v) for v in (no, party, typ, amt, p0))
            key = '#' + tr(no) if tr(no) else ''
            first = bool(key) and key not in keys
            keys.append(key)
            ru = rate(rt) or 0
            how_v = how if how is not None else ((LN_HOW[0] if ru > 0 else LN_HOW[1]) if content else '')
            ti = code_of(typ, LN_TYPES)
            long_ = isdate(d1) and isdate(d2) and d2 > edate(d1, 12)
            km_v = km if km is not None else ((self.full('loan_h') if ti == 2 else self.full('loan_l') if long_ else self.full('loan_s'))
                                              if content else '')
            how_i = (1 if ru > 0 else 2) if tr(how_v) == '' else code_of(how_v, LN_HOW)
            ok = counts(tip)
            self.ln.append(dict(i=i, no=no, party=party, type=typ, d1=d1, d2=d2, amt=amt, rate=rt, p0=N(p0), i0=N(i0), tip=tip, key=key,
                                first=first, p=self.unit_idx(party), ti=ti, rate_u=ru, how_v=how_v, how_i=how_i, km_v=km_v,
                                km=self.km_of(km_v), s=(max(1, self.mon(d1)) if isdate(d1) else 1), d2u=(serial(d2) if isdate(d2) else 0),
                                ok=ok, content=content))

    def loan_idx(self, code):
        if tr(code) == '':
            return 0
        key = '#' + tr(code)
        for x in self.ln:
            if x['key'] == key:
                return x['i']
        return -1

    def lnv(self, li):
        return li > 0 and self.ln[li - 1]['ok']

    def _loans_late(self):
        last = serial(self.last_date_e)
        for x in self.ln:
            i = x['i']
            if not x['ok']:
                x.update(got='', back='', bal='', ipaid='', state='')
                continue
            x['got'] = sum(r['net'] for r in self.zj if r['ln_i'] == i and r['eff'] == CT['借款'] and r['net'] > 0)
            x['back'] = -sum(r['net'] for r in self.zj if r['ln_i'] == i and r['eff'] == CT['借款'] and r['net'] < 0)
            x['ipaid'] = -sum(r['net'] for r in self.zj if r['ln_i'] == i and r['eff'] == CT['借款利息'])
            x['bal'] = rnd(x['p0'] + x['got'] - x['back'])
            d2u = x['d2u']
            if x['bal'] <= 0.005 and (x['got'] > 0 or x['p0'] > 0):
                x['state'] = '已还清'
            elif 0 < d2u < last:
                x['state'] = '已到期'
            elif d2u > 0 and d2u - last <= 30:
                x['state'] = '快到期'
            else:
                x['state'] = '正常'

    # ------------------------------------------------------------ 资金台帐
    def _zj(self):
        self.zj = []
        T_ = CT
        for i, x in enumerate(self.d['zj'], 1):
            date, acct, memo, inc, out, party, cat, gm, peer, asset, loan, ht, tip = x
            p = self.unit_idx(party)
            ptype = self.units[p - 1]['t'] if p else 0
            du = serial(date) if isdate(date) else 0
            acc_i = (1 if self.accounts else 0) if tr(acct) == '' else self.acc_idx(acct)
            ok = tip not in ZJ_NOT_OK and bool(du) and acc_i > 0
            mi = self.mon(date) if ok else 0
            cat_i = self.cat_idx(cat)
            c = self.cats[cat_i - 1] if cat_i else None
            ct = c['ct'] if c else 0
            lf = c['lf'] if c else 0
            pi = self.acc_idx(peer)
            peer_i = 0 if pi == acc_i else pi
            as_i = self.asset_idx(asset)
            ln_i = self.loan_idx(loan)
            lacc = 1 if ln_i > 0 and self.ln[ln_i - 1]['how_i'] == 1 else 0
            ckm = c['km'] if c else 0
            eff = ct if ok and ct and counts(tip) else 0
            gmv = self.mon(gm) if isdate(gm) else 0
            gi = (gmv if tr(gm) else mi) if eff in (T_['费用'], T_['收入']) else mi
            net = rnd(N(inc) - N(out)) if ok else 0
            if eff == T_['费用'] or (eff == T_['借款利息'] and lacc == 0):
                amt = -net
            elif eff == T_['收入']:
                amt = -net if lf == 5 else net
            else:
                amt = 0
            plx = eff in (T_['费用'], T_['收入']) or (eff == T_['借款利息'] and lacc == 0)
            gs = lf if cat_i else 0
            cg = c['cg'] if c else 0
            r = dict(i=i, date=date, du=du, acct=acct, memo=memo, inc=inc, out=out, party=party, cat=cat, gm=gm, peer=peer, asset=asset,
                     loan=loan, ht=ht, tip=tip, p=p, p_t=ptype, acc_i=acc_i, acc_t=(self.accounts[acc_i - 1]['t'] if acc_i else 0), ok=ok,
                     mi=mi, cat_i=cat_i, ct=ct, gs=gs, cg=cg, peer_i=peer_i, as_i=as_i, ln_i=ln_i, lacc=lacc, ckm=ckm, eff=eff, gi=gi,
                     net=net, amt=amt)
            r['k'] = gs * 1000 + gi if plx else 0
            r['ck'] = cat_i * 1000 + gi if plx else 0
            r['gk'] = cg * 1000 + gi if plx and gs <= 5 and cg > 0 and eff != T_['收入'] else 0
            r['htk'] = self.ht_idx(ht)
            r['sk'] = du * E5 + SK_OFF['zj'] + i if eff in (T_['收款'], T_['付款']) and p > 0 else 0
            r['key'] = acc_i if ok else 0
            r['pkey'] = peer_i if eff == T_['内部转账'] else 0
            r['vk'] = mi * E5 + i if mi else 0
            r['cross'] = 1 if plx and gi != mi else 0
            catpl = self.cats[max(1, cat_i) - 1]['pl'] if self.cats else 0
            cross_side = SYS['ppx'] if gi > mi else SYS['acr']
            pkm = self.ukm(p)
            aux_ckm = p if (self.K[ckm - 1]['ax'] if ckm > 0 else 0) == AX['往来单位'] else 0
            lkm = self.ln[max(1, ln_i) - 1]['km'] if self.ln else 0
            pkm_acc = self.accounts[max(1, peer_i) - 1]['km']
            same = gi == mi
            bkm_by = {0: SYS['chk'], 1: pkm, 2: pkm, 3: catpl if same else cross_side, 4: catpl if same else cross_side, 5: ckm, 6: lkm,
                      7: SYS['int'] if lacc else SYS['fin'], 8: SYS['cap'], 9: SYS['div'], 10: SYS['eqp'], 11: pkm_acc, 12: ckm}
            baux_by = {0: 0, 1: p, 2: p, 3: AUX_CAT0 + cat_i if same else 0, 4: AUX_CAT0 + cat_i if same else 0, 5: aux_ckm, 6: ln_i,
                       7: ln_i if lacc else AUX_CAT0 + cat_i, 8: p, 9: p, 10: as_i, 11: peer_i, 12: aux_ckm}
            r['bkm'] = bkm_by[eff] if ok else 0
            r['baux'] = baux_by[eff] if ok else 0
            sl = {}
            sl['A'] = (self.accounts[acc_i - 1]['km'] * 1000 + acc_i, mi, net) if ok else (0, 0, 0)
            sl['B'] = (r['bkm'] * 1000 + r['baux'], mi, -net) if ok else (0, mi, -net)
            if r['cross']:
                sl['C'] = (catpl * 1000 + AUX_CAT0 + cat_i, gi, -net)
                sl['D'] = (cross_side * 1000, gi, net)
            else:
                sl['C'] = sl['D'] = (0, 0, 0)
            r['sl'] = sl
            bgrp = self.K[max(1, r['bkm']) - 1]['grp']
            r['pk'] = bgrp * 1000 + p if (ok and p > 0 and eff in (T_['收款'], T_['付款'], T_['往来款'], T_['指定科目']) and r['baux'] == p
                                          and bgrp > 0) else 0
            r['lk2'] = ln_i * 1000 + mi if eff == T_['借款'] else 0
            r['lk3'] = ln_i * 1000 + mi if eff == T_['借款利息'] else 0
            r['vkC'] = gi * E5 + i if r['cross'] else 0
            self.zj.append(r)
        cnt = {}
        for r in self.zj:
            if r['mi']:
                cnt[r['mi']] = cnt.get(r['mi'], 0) + 1
                r['vn'] = cnt[r['mi']]
            else:
                r['vn'] = 0
            r['vno'] = f'记-{r["vn"]:03d}' if r['vn'] else ''

    # ------------------------------------------------------------ 售电、平台统计、购电、电价表
    def _sdr(self):
        """录入本【售电登记】（平台以外的售电）每一行"""
        self.sdr = []
        for i, x in enumerate(self.d['sd'], 1):
            party, period, d1, d2, kwh, kp, kf, kv, order, fe, fs, pre, recv, bnow, bprev, tip = x
            pd1, pd2 = parse_period(period) if tr(period) else (None, None)
            d1v = d1 if d1 is not None else (pd1 if tr(period) else None)
            d2v = d2 if d2 is not None else (pd2 if tr(period) else None)
            p = self.unit_idx(party)
            ok = counts(tip)
            du = serial(d2v) if isdate(d2v) else 0
            disc = rnd(N(fe) + N(fs) - order) if isnum(order) and (isnum(fe) or isnum(fs)) else ''
            as_ = max(0, rnd(fs - N(disc))) if ok and isnum(fs) else 0
            ae = rnd(N(order) - as_) if ok else 0
            mi = self.mon(d2v) if ok else 0
            r = dict(i=i, party=party, period=period, p=p, p_t=(self.units[p - 1]['t'] if p else 0), du=du, d1=d1v, d2=d2v, kwh=kwh, kp=kp,
                     kf=kf, kv=kv, order=order, fe=fe, fs=fs, pre=pre, recv=recv, bnow=bnow, bprev=bprev, tip=tip, ok=ok, mi=mi, disc=disc,
                     as_=as_, ae=ae, sk=(du * E5 + SK_OFF['sd'] + i if ok else 0), pk=(p * 1000 + mi if ok else 0),
                     bk=(du * E5 + SK_OFF['sd'] + i if ok and isnum(bnow) else 0), vk=(mi * E5 + i if ok else 0))
            r['sl'] = {'1': (self.ukm(p) * 1000 + p, mi, rnd(N(order))) if ok else (0, 0, 0),
                       '2': (SYS['rev'] * 1000 + 1, mi, -ae) if ok else (0, 0, 0),
                       '3': (SYS['rev'] * 1000 + 2, mi, -as_) if ok else (0, 0, 0)}
            r['wk'] = self.ugrp(p) * 1000 + p if ok and self.ugrp(p) > 0 else 0
            self.sdr.append(r)

    # ------------------------------------------------------------ 订单本、订单镜像、售电底稿
    def _ob(self):
        """the order book (tmodel115o) and the report's 订单镜像: month rows (A096 平台统计 fields), bindings (往来单位序)"""
        from tmodel115o import OrderBook
        import tdata115o as TO
        sheets = {ym: TO.cells(spec) for ym, spec in self.d['orders'].items()}
        self.ob = ob = OrderBook(sheets, [b[:3] for b in self.d['binds']], [g[:4] for g in self.d['guns']], self.d.get('orate'),
                                 self.d.get('ochk'))
        self.pt = []
        for x in ob.M:
            mi = self.mon(x['md'])
            ok = 1 if x['has'] and 1 <= mi <= N_MON else 0
            z = lambda v: v if ok else 0
            self.pt.append(dict(i=x['i'], md=x['md'], me=x['me'], mi=mi, ok=ok, x=x, kj=z(x['kj']), kp=z(x['kj'] + x['kp']), kf=z(x['kf']),
                                kv=z(x['kv'] + x['kd']), kwh=z(x['kwh']), fe=z(x['fe']), fs=z(x['fs']), cp=z(x['disc']), do=0,
                                paid=z(rnd(x['amt'] - x['disc']))))
        hasm = [serial(x['me']) for x in ob.M if x['has']]
        self.obm_last = max(hasm) if hasm else 0
        for b in ob.B:
            b['p'] = self.unit_idx(b['unit']) if b['ok'] else 0
        wxu = tr(self.d.get('owxunit') or OSET_DEFAULTS['wxunit'])
        self.wxunit = wxu
        self.wxp = self.unit_idx(wxu)
        fc = next((c['i'] for c in self.cats if c['first'] and c['lf'] > 0 and tr(c['name']) == WX_FEE_CAT), 0)
        self.feecat = fc
        self.orate = ob.rate

    def ukmi(self, p):
        """wlg_kmi: 记账科目 of unit p (0 when the unit row is not valid)"""
        return self.units[p - 1]['km'] if p > 0 and self.units[p - 1]['ok'] else 0

    def ukg(self, p):
        return self.units[p - 1]['kgrp'] if p > 0 and self.units[p - 1]['ok'] else 0

    def uname(self, p):
        return tr(self.units[p - 1]['name']) if p > 0 and self.units[p - 1]['ok'] else ''

    def _sdd(self):
        """售电底稿: ① 平台授信（订单本客户长表一行）② 微信（每月）③ 微信手续费（每月）④ 没绑定的授信（每月）⑤ 录入本售电登记"""
        rows = []
        chk = SYS['chk'] * 1000
        rev = SYS['rev'] * 1000
        fin = SYS['fin'] * 1000
        ymt = lambda md: f'{md.year}年{md.month}月' if md else ''

        def common(r):
            ok = r['ok']
            r['disc'] = rnd(r['fe'] + r['fs'] - r['order'])
            r['as_'] = max(0, rnd(r['fs'] - r['disc'])) if ok else 0
            r['ae'] = rnd(r['order'] - r['as_']) if ok else 0
            r['du'] = serial(eomonth(r['md'])) if ok else 0
            r['sk'] = r['du'] * E5 + SK_OFF['sd'] + r['i'] if ok else 0
            r['pk'] = r['p'] * 1000 + r['mi'] if ok else 0
            r['bk'] = 0
            r['bnow'] = ''
            r['vk'] = r['mi'] * E5 + r['i'] if ok else 0
            r['rv'] = r['ae'] + r['as_']

        def acct(r):
            return self.ukmi(r['p']) * 1000 + r['p'] if r['p'] > 0 else chk

        def sale_slots(r):
            ok = r['ok']
            r['sl'] = {'1': (acct(r), r['mi'], r['order']) if ok else (0, 0, 0),
                       '2': (rev + 1, r['mi'], -r['ae']) if ok else (0, 0, -r['ae']),
                       '3': (rev + 2, r['mi'], -r['as_']) if ok else (0, 0, -r['as_'])}
            r['wk'] = self.ukg(r['p']) * 1000 + r['p'] if ok and r['p'] > 0 and self.ukg(r['p']) > 0 else 0
            r['wfee'] = r['ck'] = r['amt'] = 0

        zero = dict(n_sx=0, n_wx=0, amt_wx=0, kwh_wx=0, fs_wx=0, paid_wx=0, kwh_sx=0, fs_sx=0)
        # ① 平台授信
        for k in range(1, N_CL + 1):
            e = self.ob.CL[k - 1] if k <= len(self.ob.CL) else None
            b = e['b'] if e else 0
            r = dict(i=k, src=1, b=b, bname=(e['name'] if e else ''), md=(e['md'] if e else 0), **zero)
            if e:
                for key in zero:
                    r[key] = e[key] if key in e else 0
            amt_sx = e['amt_sx'] if e else 0
            disc_sx = e['disc_sx'] if e else 0
            r['kwh'] = r['kwh_sx']
            r['order'] = rnd(amt_sx - disc_sx)
            r['fe'] = e['fe_sx'] if e else 0
            r['fs'] = r['fs_sx']
            r['mr'] = self.mon(r['md']) if b else 0
            r['p'] = self.ob.B[b - 1]['p'] if 1 <= b <= N_BIND else 0
            r['ok'] = 1 if (0 < b <= N_BIND and 1 <= r['mr'] <= N_MON and (r['n_sx'] > 0 or abs(r['order']) > 0.005)) else 0
            r['mi'] = r['mr'] if r['ok'] else 0
            r['party'] = '' if not b else (self.uname(r['p']) if r['p'] > 0 else f'待查（{r["bname"]}）')
            r['period'] = '' if not b else f'{ymt(r["md"])}平台授信订单'
            r['memo'] = f'平台售电 {r["party"]} {ymt(r["md"])}授信（{r["bname"]}）' if r['ok'] else ''
            common(r)
            sale_slots(r)
            rows.append(r)
        # ② 微信 ③ 手续费 ④ 没绑定的授信
        for src in (2, 3, 4):
            for i in range(1, N_MON + 1):
                pm = self.pt[i - 1]
                x = pm['x']
                idx = N_CL + (src - 2) * N_MON + i
                r = dict(i=idx, src=src, b=0, bname='', md=pm['md'], mr=pm['mi'] if pm['md'] else 0, **zero)
                mok = pm['ok']
                if src == 2:
                    r['p'] = self.wxp
                    r['order'] = rnd(x['paid_wx'])
                    r['fe'], r['fs'], r['kwh'] = x['fe_wx'], x['fs_wx'], x['kwh_wx']
                    r['ok'] = 1 if mok and abs(r['order']) > 0.005 else 0
                    r['party'] = self.uname(r['p']) if r['p'] > 0 else f'待查（{self.wxunit}）'
                    r['period'] = f'{ymt(r["md"])}平台微信订单'
                    r['mi'] = r['mr'] if r['ok'] else 0
                    r['memo'] = f'平台售电 {r["party"]} {ymt(r["md"])}微信订单' if r['ok'] else ''
                    common(r)
                    sale_slots(r)
                elif src == 3:
                    r['p'] = self.wxp
                    r['order'] = r['fe'] = r['fs'] = r['kwh'] = 0
                    fee = x['fee']
                    r['ok'] = 1 if mok and abs(fee) > 0.005 else 0
                    r['party'] = self.uname(r['p']) if r['p'] > 0 else f'待查（{self.wxunit}）'
                    r['period'] = f'{ymt(r["md"])}微信支付手续费'
                    r['mi'] = r['mr'] if r['ok'] else 0
                    r['memo'] = f'微信支付手续费 {ymt(r["md"])}（按 {self.orate * 100:.2f}%）' if r['ok'] else ''
                    common(r)
                    r['as_'] = r['ae'] = r['disc'] = 0
                    r['rv'] = 0
                    ok = r['ok']
                    f2 = rnd(fee)
                    r['sl'] = {'1': (acct(r), r['mi'], -f2) if ok else (0, 0, 0),
                               '2': (fin + (AUX_CAT0 + self.feecat if self.feecat > 0 else 0), r['mi'], f2) if ok else (0, 0, 0),
                               '3': (0, 0, 0)}
                    r['wk'] = self.ukg(r['p']) * 1000 + r['p'] if ok and r['p'] > 0 and self.ukg(r['p']) > 0 else 0
                    r['wfee'] = f2 if ok else 0
                    r['ck'] = self.feecat * 1000 + r['mi'] if ok and self.feecat > 0 else 0
                    r['amt'] = r['wfee']
                else:
                    oth = lambda k: x[k] - x[k + '_sx'] - x[k + '_wx']
                    r['p'] = 0
                    r['order'] = rnd(x['ub_amt'] - x['ub_disc'] + oth('amt') - oth('disc'))
                    r['fe'] = rnd(x['ub_fe'] + oth('fe'))
                    r['fs'] = rnd(x['ub_fs'] + oth('fs'))
                    r['kwh'] = rnd(x['ub_kwh'] + oth('kwh'), 4)
                    r['n_sx'] = x['ub_n'] + x['oth_n']
                    r['ok'] = 1 if mok and (r['n_sx'] > 0 or abs(r['order']) > 0.005) else 0
                    r['party'] = '待查（没绑定往来单位的集团、别的支付方式）'
                    r['period'] = f'{ymt(r["md"])}平台订单（没绑定的集团、别的支付方式）'
                    r['mi'] = r['mr'] if r['ok'] else 0
                    r['memo'] = f'平台售电 待查（没绑定的集团、别的支付方式） {ymt(r["md"])}' if r['ok'] else ''
                    common(r)
                    sale_slots(r)
                rows.append(r)
        # ⑤ 录入本的售电登记
        for j in range(1, N_SD + 1):
            e = self.sdr[j - 1] if j <= len(self.sdr) else None
            idx = N_CL + 3 * N_MON + j
            r = dict(i=idx, src=5, b=0, bname='', **zero)
            if e:
                ok = 1 if e['ok'] else 0
                r.update(party=tr(e['party']) if e['party'] is not None else '', period=tr(e['period']) if e['period'] is not None else '',
                         kwh=N(e['kwh']), order=N(e['order']), fe=N(e['fe']), fs=N(e['fs']), disc=N(e['disc']), ae=N(e['ae']),
                         as_=N(e['as_']), bnow=(e['bnow'] if isnum(e['bnow']) else ''), du=e['du'], mi=e['mi'], mr=e['mi'], p=e['p'],
                         ok=ok, pk=e['pk'], sl=e['sl'], wk=e['wk'])
                r['party_raw'], r['period_raw'] = e['party'], e['period']
                r['md'] = from_serial(e['du']).replace(day=1) if ok else 0
                r['memo'] = f'售电 {tr(e["party"])} {tr(e["period"])}' if ok else ''
            else:
                ok = 0
                r.update(party='', period='', kwh=0, order=0, fe=0, fs=0, disc=0, ae=0, as_=0, bnow='', du=0, mi=0, mr=0, p=0, ok=0, pk=0,
                         sl={'1': (0, 0, 0), '2': (0, 0, 0), '3': (0, 0, 0)}, wk=0, md=0, memo='')
            r['sk'] = r['du'] * E5 + SK_OFF['sd'] + idx if ok else 0
            r['bk'] = r['sk'] if ok and isnum(r['bnow']) else 0
            r['vk'] = r['mi'] * E5 + idx if ok else 0
            r['wfee'] = r['ck'] = r['amt'] = 0
            r['rv'] = r['ae'] + r['as_']
            rows.append(r)
        assert len(rows) == N_SDD, (len(rows), N_SDD)
        self.sd = rows

    def _gj(self):
        """购电登记（照电费账单）：合计、峰谷比例 → 分时电量和电度电费、输配电费、系统运行费、基本电费"""
        self.gj = []
        first_sup = next((j for j, u in enumerate(self.units, 1) if u['t'] == DT['供电局']), 0)
        seen = []
        for i, x in enumerate(self.d['gj'], 1):
            g = dict(x)
            parts = [g[k] for k in GJ_PARTS]
            total = rnd(sum(N(v) for v in parts)) if any(isnum(v) for v in parts) else ''
            content = any(tr(g[k]) != '' for k in ('month', 'kwh', 'agent', 'btotal', 'other'))
            rates = [g['r' + k] for k in TOU_K]
            rate_ok = all(tr(v) == '' or rate(v) is not None for v in rates)
            mu = serial(g['month']) if isdate(g['month']) else 0
            p = first_sup if tr(g['party']) == '' else self.unit_idx(g['party'])
            nums = [g[k] for k in ('kwh', 'gk', 'tdk', 'maxd', 'pfv')] + parts + [total, g['btotal'], g['vat'], g['plain']]
            numok = all(v is None or v == '' or isnum(v) for v in nums)
            okc = (mu >= serial(self.open) and (self.mon(g['month']) if mu else 0) <= N_MON and self.pv(p) and numok and isnum(total)
                   and rate_ok and (tr(g['d1']) == '' or isdate(g['d1'])) and (tr(g['d2']) == '' or isdate(g['d2'])))
            ok = 1 if content and okc else 0
            assert bool(ok) == counts(g['tip']) or not content, (i, g['tip'], ok)
            mi = self.mon(g['month']) if ok else 0
            first = 1 if mi and mi not in seen else 0
            if mi:
                seen.append(mi)
            trans = rnd(N(g['te']) + N(g['td']) + N(g['tz'])) if ok else 0
            sys_ = rnd(sum(N(g[k]) for k in ('s1', 's2', 's3', 's4', 's5', 's6', 's7'))) if ok else 0
            basic = rnd(N(g['td']) + N(g['tz'])) if ok else 0
            energy = rnd(N(total) - basic) if ok else 0
            rsum = sum(N(rate(v)) for v in rates) if rate_ok else 0
            hasr = 1 if ok and any(tr(v) != '' for v in rates) and rsum > 0 else 0
            q, c = {}, {}
            for k, v in zip(TOU_K, rates):
                share = (N(rate(v)) / rsum) if rsum > 0 else 0
                q[k] = rnd(N(g['kwh']) * share) if hasr else ''
                c[k] = rnd(energy * share) if hasr else ''
            du = (serial(g['d2']) if isdate(g['d2']) else serial(eomonth(g['month']))) if ok else 0
            g.update(i=i, total=total, ok=ok, mu=(g['month'] if mu else 0), mi=mi, p=p, first=first, trans=trans, sys=sys_, basic=basic, energy=energy, rsum=rsum,
                     hasr=hasr, du=du, sk=(du * E5 + SK_OFF['gj'] + i if ok else 0), vk=(mi * E5 + i if ok else 0), content=content)
            for k in TOU_K:
                g['q' + k], g['c' + k] = q[k], c[k]
            g['kp'] = N(q['j']) + N(q['p']) if hasr else 0
            g['kf'] = N(q['f']) if hasr else 0
            g['kv'] = N(q['v']) + N(q['d']) if hasr else 0
            g['ep'] = N(c['j']) + N(c['p']) if hasr else 0
            g['ef'] = N(c['f']) if hasr else 0
            g['ev'] = N(c['v']) + N(c['d']) if hasr else 0
            g['sl'] = {'1': (SYS['cogs'] * 1000 + 3, mi, energy) if ok else (0, 0, 0),
                       '2': (SYS['cogs'] * 1000 + 4, mi, basic) if ok else (0, 0, 0),
                       '3': (self.ukm(p) * 1000 + p, mi, -rnd(N(total))) if ok else (0, 0, 0)}
            g['wk'] = self.ugrp(p) * 1000 + p if ok and self.ugrp(p) > 0 else 0
            self.gj.append(g)

    def _dj(self):
        self.dj = []
        seen = []
        for i, x in enumerate(self.d['dj'], 1):
            month = x[0]
            p = dict(zip(DJ_P, x[1:16]))
            tip = x[16]
            nums = all(v is None or isnum(v) for v in p.values())
            mi = self.mon(month) if isdate(month) and nums and self.mon(month) <= N_MON else -99999
            first = 1 if mi != -99999 and mi not in seen else 0
            if mi != -99999:
                seen.append(mi)
            ok = 1 if mi > -99999 and first else 0
            assert bool(ok) == counts(tip), (i, tip)
            base = N(p['p4']) + N(p['p5']) + N(p['p6']) + N(p['p7'])
            r = dict(i=i, month=month, tip=tip, mi=mi, first=first, ok=ok, **p)
            for k, a in (('tp', 'p1'), ('tf', 'p2'), ('tv', 'p3')):
                r[k] = rnd(p[a] + base, 6) if isnum(p[a]) else ''
            self.dj.append(r)

    # ------------------------------------------------------------ 手工凭证、期初余额
    def _sg(self):
        self.sg = []
        for j, x in enumerate(self.d['sg'], 1):
            date, no, memo, km, party, cat, dr, cr, tip = x
            du = serial(date) if isdate(date) else 0
            mi = self.mon(date) if du else 0
            nn = int(no) if isnum(no) and no == int(no) and 1 <= no <= 999 else 0
            ki = self.km_of(km)
            ax = self.K[ki - 1]['ax'] if ki > 0 else 0
            p = self.unit_idx(party)
            ci = self.cat_idx(cat)
            nums = all(v is None or isnum(v) for v in (dr, cr))
            v = rnd(N(dr) - N(cr)) if nums else 0
            gk = mi * 1000 + nn if du and date >= self.open and 1 <= mi <= N_MON and nn > 0 else 0
            rok = (gk > 0 and self.kv(ki) and self.K[ki - 1]['man'] == 1 and nums and (N(dr) == 0 or N(cr) == 0) and v != 0 and
                   (self.pv(p) if ax == 1 else (tr(party) == '' or p > 0)) and (tr(cat) == '' or ci > 0))
            self.sg.append(dict(j=j, date=date, du=du, mi=mi, nn=nn, memo=memo, km=km, party=party, cat=cat, dr=dr, cr=cr, tip=tip, ki=ki,
                                ax=ax, p=p, ci=ci, v=v, gk=gk, rok=1 if rok else 0))
        for s in self.sg:
            grp = [x for x in self.sg if x['gk'] == s['gk']] if s['gk'] else []
            s['gsum'] = rnd(sum(x['v'] for x in grp)) if s['gk'] else 0
            s['gbad'] = sum(1 for x in grp if x['rok'] == 0)
            s['gn'] = len(grp)
            s['gfirst'] = 1 if s['gk'] and grp[0] is s else 0
            s['ok'] = 1 if s['rok'] and abs(s['gsum']) < 0.005 and s['gbad'] == 0 and s['gn'] >= 2 else 0
            assert bool(s['ok']) == counts(s['tip']), (s['j'], s['memo'], s['tip'])
            ok = s['ok']
            ax, p, ci, ki = s['ax'], s['p'], s['ci'], s['ki']
            s['aux'] = p if ax == 1 else (AUX_CAT0 + ci if ax == AX['收支类别'] and ci > 0 else 0)
            s['lk'] = ki * 1000 + s['aux'] if ok else 0
            s['m'] = s['mi'] if ok else 0
            s['val'] = s['v'] if ok else 0
            g = self.K[max(1, ki) - 1]['grp']
            s['pk'] = g * 1000 + p if ok and ax == 1 and g > 0 else 0
            key = SYS_KEY.get(ki) if ki > 0 else None
            if not ok or key not in PL_SYS:
                gs = 0
            elif key == 'nrev':
                gs = 9 if (self.cats[ci - 1]['gs'] if ci > 0 else 0) == 9 else 10
            else:
                gs = KM_GS[key]
            s['gs'] = gs
            s['amt'] = 0 if gs == 0 else (s['val'] if gs <= 7 else -s['val'])
            s['k'] = gs * 1000 + s['mi'] if gs else 0
            s['ck'] = ci * 1000 + s['mi'] if 1 <= gs <= 10 and ci > 0 else 0
            cgv = self.cats[ci - 1]['cg'] if ci > 0 else 0
            s['cgk'] = (cgv * 1000 + s['mi'] if cgv > 0 else 0) if 1 <= gs <= 5 and ci > 0 else 0
            s['vk'] = s['mi'] * E5 + s['nn'] if ok and s['gfirst'] else 0
            s['vl'] = s['gk'] * 10000 + s['j'] if ok else 0
            s['sk'] = s['du'] * E5 + SK_OFF['sg'] + s['j'] if ok and ax == 1 and p > 0 else 0

    def _qc(self):
        self.qc = []
        for i, (km, party, dr, cr, tip) in enumerate(self.d['qc'], 1):
            ki = self.km_of(km)
            ax = self.K[ki - 1]['ax'] if ki > 0 else 0
            p = self.unit_idx(party)
            nums = all(v is None or isnum(v) for v in (dr, cr))
            v = rnd(N(dr) - N(cr)) if nums else 0
            ok = (self.kv(ki) and self.K[ki - 1]['oq'] == 1 and nums and (N(dr) == 0 or N(cr) == 0) and v != 0 and
                  (self.pv(p) if ax == 1 else (tr(party) == '' or p > 0)))
            assert ok == counts(tip), (i, km, tip)
            aux = p if ax == 1 else 0
            g = self.K[max(1, ki) - 1]['grp']
            self.qc.append(dict(i=i, km=km, party=party, tip=tip, ki=ki, ax=ax, p=p, aux=aux, v=v, ok=1 if ok else 0,
                                lk=(ki * 1000 + aux if ok else 0), pk=(g * 1000 + p if ok and ax == 1 and g > 0 else 0)))

    # ------------------------------------------------------------ 资金台帐的余额
    def _balances(self):
        last = {}
        for r in self.zj:
            r['bal'] = r['pbal'] = ''
            if r['key']:
                a = r['key']
                prev = last.get(a, self.accounts[a - 1]['open'])
                r['bal'] = rnd(prev + N(r['inc']) - N(r['out']))
                last[a] = r['bal']
            if r['pkey']:
                a = r['pkey']
                prev = last.get(a, self.accounts[a - 1]['open'])
                r['pbal'] = rnd(prev - N(r['inc']) + N(r['out']))
                last[a] = r['pbal']

    def acc_bal(self, i, n):
        a = self.accounts[i - 1]
        return a['open'] + sum(r['net'] for r in self.zj if r['acc_i'] == i and 1 <= r['mi'] <= n) - \
            sum(r['net'] for r in self.zj if r['peer_i'] == i and r['eff'] == CT['内部转账'] and 1 <= r['mi'] <= n)

    def acc_flow(self, i, own, other, ms):
        return sum(N(r[own]) for r in self.zj if r['acc_i'] == i and r['mi'] in ms) + \
            sum(N(r[other]) for r in self.zj if r['peer_i'] == i and r['eff'] == CT['内部转账'] and r['mi'] in ms)

    # ------------------------------------------------------------ 凭证分录（来源的每一个分录位置）
    def _lines(self):
        """every voucher line of the sources: dict(src, row, q, k, m, v, dt, seq)"""
        L = []
        offs = {}
        off = 0
        for s_, n_, rows in (('sd', 3, N_SDD), ('gj', 3, N_GJ), ('zc', 6, N_ZC), ('zj', 4, N_ZJ), ('sg', 1, N_SG)):
            offs[s_] = (off, n_)
            off += n_ * rows
        self.SEQ = offs
        for r in self.zj:
            for q, s_ in enumerate(ZJ_SLOTS, 1):
                k, m, v = r['sl'][s_]
                dtv = r['du'] if q <= 2 else (serial(self.me(m)) if m >= 1 else 0)
                L.append(dict(src='zj', row=r['i'], q=q, k=k, m=m, v=v, dt=dtv, seq=offs['zj'][0] + (r['i'] - 1) * 4 + q - 1))
        for r in self.sd:
            for q, s_ in enumerate(SD_SLOTS, 1):
                k, m, v = r['sl'][s_]
                L.append(dict(src='sd', row=r['i'], q=q, k=k, m=m, v=v, dt=r['du'], seq=offs['sd'][0] + (r['i'] - 1) * 3 + q - 1))
        for g in self.gj:
            for q, s_ in enumerate(GJ_SLOTS, 1):
                k, m, v = g['sl'][s_]
                L.append(dict(src='gj', row=g['i'], q=q, k=k, m=m, v=v, dt=g['du'], seq=offs['gj'][0] + (g['i'] - 1) * 3 + q - 1))
        for a in self.zca:
            for q, s_ in enumerate(ZC_SLOTS, 1):
                k, m, v = a['sl'][s_]
                dtv = (serial(a['bdu']) if a['bdu'] else 0) if q <= 2 else a['dd']
                L.append(dict(src='zc', row=a['i'], q=q, k=k, m=m, v=v, dt=dtv, seq=offs['zc'][0] + (a['i'] - 1) * 6 + q - 1))
        for s in self.sg:
            L.append(dict(src='sg', row=s['j'], q=1, k=s['lk'], m=s['m'], v=s['val'], dt=s['du'], seq=offs['sg'][0] + s['j'] - 1))
        self.L = L

    def lsum(self, lo, hi, mcrit, sign=None):
        out = 0
        for x in self.L:
            if lo <= x['k'] <= hi and mcrit(x['m']):
                if sign == '+' and not x['v'] > 0:
                    continue
                if sign == '-' and not x['v'] < 0:
                    continue
                out += x['v']
        return out

    # ------------------------------------------------------------ 期初底稿
    def _qcd(self):
        Q = []      # (k, v, pk)
        for a in self.accounts:
            Q.append((a['km'] * 1000 + a['i'], a['open'], 0))
        for u in self.units:
            if u['ok']:
                Q.append((u['km'] * 1000 + u['j'], rnd(u['ar0'] - u['ap0']), u['kgrp'] * 1000 + u['j']))
                Q.append((SYS['oar'] * 1000 + u['j'], rnd(u['o0']), 2000 + u['j']))
        for a in self.zca:
            if a['ok'] and a['bi'] <= 0 and a['di'] > 0:
                Q.append((a['akm'], rnd(a['cost'] - (0 if a['grp'] == 1 else a['base'])), 0))
                if a['grp'] == 1:
                    Q.append((SYS['accd'] * 1000 + a['kind_i'], -rnd(a['base']), 0))
        for x in self.ln:
            if x['ok']:
                Q.append((x['km'] * 1000 + x['i'], -rnd(x['p0']), 0))
                Q.append((SYS['int'] * 1000 + x['i'], -rnd(x['i0']), 0))
        for q in self.qc:
            if q['ok']:
                Q.append((q['lk'], q['v'], q['pk']))
        re0 = -rnd(sum(v for _, v, _p in Q))
        Q.append((SYS['re'] * 1000, re0, 0))
        self.Q = Q
        self.re_open = re0

    def qsum(self, lo, hi):
        return sum(v for k, v, _p in self.Q if lo <= k <= hi)

    # ------------------------------------------------------------ 贷款底稿
    def _dkd(self):
        self.DK = []
        L = self.last_m
        for x in self.ln:
            i = x['i']
            ok = x['ok']
            dk = dict(i=i, ok=1 if ok else 0, no=tr(x['no']) if ok else '', p=x['p'] if ok else 0, km=x['km'] if ok else 0,
                      how=x['how_i'] if ok else 0, rate=x['rate_u'] if ok else 0, s=x['s'] if ok else FAR, p0=x['p0'] if ok else 0,
                      i0=x['i0'] if ok else 0)
            f, b, a = {}, {}, {}
            for m in range(1, N_MON + 1):
                f[m] = sum(r['net'] for r in self.zj if r['lk2'] == i * 1000 + m) if ok else 0
                b[m] = (dk['p0'] if m == 1 else b[m - 1]) + f[m]
                a[m] = rnd(b[m] * dk['rate'] / 12) if ok and dk['how'] == 1 and dk['s'] <= m <= L else 0
            dk['f'], dk['b'], dk['a'] = f, b, a
            bal = lambda n: dk['p0'] if n < 1 else b[n]
            cacc = lambda n: 0 if n < 1 else sum(a[m] for m in range(1, n + 1))
            paid = lambda n: (-sum(r['net'] for r in self.zj if r['lk3'] and r['ln_i'] == i and 1 <= r['mi'] <= n)) if ok else 0
            dk.update(b0=dk['p0'], bs=bal(self.s), bb=bal(self.b), be=bal(self.e), cs=cacc(self.s), cb=cacc(self.b), ce=cacc(self.e),
                      ps=paid(self.s), pb=paid(self.b), pe=paid(self.e))
            dk['am'] = dk['ce'] - dk['cb']
            dk['ay'] = dk['ce'] - dk['cs']
            dk['pm'] = dk['pe'] - dk['pb']
            dk['py'] = dk['pe'] - dk['ps']
            lk2m = [r['net'] for r in self.zj if r['lk2'] == i * 1000 + self.cur] if ok else []
            lk2y = [r['net'] for r in self.zj if r['lk2'] and r['ln_i'] == i and self.ys <= r['mi'] <= self.e] if ok else []
            dk['gm'] = sum(v for v in lk2m if v > 0)
            dk['gy'] = sum(v for v in lk2y if v > 0)
            dk['rm_'] = -sum(v for v in lk2m if v < 0)
            dk['ry'] = -sum(v for v in lk2y if v < 0)
            for k_, pt, cc in (('is_', 'ps', 'cs'), ('ib', 'pb', 'cb'), ('ie', 'pe', 'ce')):
                dk[k_] = dk['i0'] + dk[cc] - (dk[pt] if dk['how'] == 1 else 0)
            dk['act'] = 1 if ok and any(abs(dk[k_]) > 0.005 for k_ in ('be', 'bs', 'ie', 'gy', 'ry', 'ay', 'py')) else 0
            self.DK.append(dk)
        k = 0
        for dk in self.DK:
            k += dk['act']
            dk['kk'] = k

    def intx(self, m):
        return sum(dk['a'][m] for dk in self.DK)

    # ------------------------------------------------------------ 月度底稿
    def _ydd(self):
        Y = {}
        cnp = 0
        cum = dict(cdep=0, camo=0, cppd=0, c3101=0, c3102=0, **{f'cdk{k}': 0 for k in ZC_FA})
        ytdpl = ytddist = 0
        for m in range(1, N_MON + 1):
            y = {'m': m}
            md = edate(D(self.open.year, self.open.month, 1), m - 1)
            y['cm'] = md.month
            sdm = [r for r in self.sd if r['mi'] == m]
            ptm = [r for r in self.pt if r['mi'] == m and r['ok']]
            gjm = [g for g in self.gj if g['mi'] == m]
            y['ksd'] = sum(N(r['kwh']) for r in sdm if r['src'] == 5)
            for k, src in (('kpt', 'kwh'), ('kpp', 'kp'), ('kpf', 'kf'), ('kpv', 'kv'), ('pfe', 'fe'), ('pfs', 'fs'), ('pcp', 'cp'),
                           ('pdo', 'do'), ('ppaid', 'paid')):
                y[k] = sum(N(r[src]) for r in ptm)
            y['kout'] = y['kpt'] + y['ksd']
            for k, src in (('kbuy', 'kwh'), ('bill', 'total'), ('agent', 'agent'), ('lossf', 'loss'), ('trans', 'trans'), ('te', 'te'),
                           ('tdk', 'tdk'), ('sys', 'sys'), ('fund', 'fund'), ('other', 'other'), ('pf', 'pf'), ('basic', 'basic')):
                y[k] = sum(N(g[src]) for g in gjm)
            y['kbx'] = sum(N(g['kwh']) for g in gjm if g['hasr'] == 0)
            est = lambda part: y['kbx'] * part / y['kpt'] if y['kpt'] > 0 else 0
            y['kbp'] = sum(N(g['kp']) for g in gjm) + est(y['kpt'] - y['kpf'] - y['kpv'])
            y['kbf'] = sum(N(g['kf']) for g in gjm) + est(y['kpf'])
            y['kbv'] = sum(N(g['kv']) for g in gjm) + est(y['kpv'])
            y['wfee'] = sum(r['wfee'] for r in sdm)
            y['ce'] = sum(g['sl']['1'][2] for g in gjm)
            y['cb'] = sum(g['sl']['2'][2] for g in gjm)
            for k, src in (('order', 'order'), ('disc', 'disc'), ('re', 'ae'), ('rs', 'as_')):
                y[k] = sum(N(r[src]) for r in sdm)
            for gr in (1, 2, 3):
                for k in (1, 2, 3):
                    y[f'd{gr}{k}'] = sum(self.dep_month(a, m) for a in self.zca if a['ok'] and a['grp'] == gr and a['pl_i'] == k)
            for k in ZC_FA:
                y[f'dk{k}'] = sum(self.dep_month(a, m) for a in self.zca if a['ok'] and a['grp'] == 1 and a['kind_i'] == k)
            for gs in range(1, 13):
                zp = sum(r['amt'] for r in self.zj if r['k'] == gs * 1000 + m) if gs <= 10 else 0
                y[f'z{gs}'] = zp + sum(s['amt'] for s in self.sg if s['k'] == gs * 1000 + m)
            for gr in range(1, N_CG + 1):
                y[f'g{gr}'] = sum(r['amt'] for r in self.zj if r['gk'] == gr * 1000 + m) + \
                    sum(s['amt'] for s in self.sg if s['cgk'] == gr * 1000 + m)
            y['gain'] = sum(a['gain'] for a in self.zca if a['gk'] == m)
            y['intx'] = self.intx(m)
            y['dep'] = y['d11'] + y['d12'] + y['d13']
            y['amo'] = y['d21'] + y['d22'] + y['d23']
            y['ppd'] = y['d31'] + y['d32'] + y['d33']
            y['rm'] = y['z11']
            y['ro'] = y['z8']
            y['rev'] = y['re'] + y['rs'] + y['rm'] + y['ro']
            y['cd'] = y['d11'] + y['d21'] + y['d31']
            y['co'] = y['z1']
            y['cogs'] = y['ce'] + y['cb'] + y['cd'] + y['co']
            y['gp'] = y['rev'] - y['cogs']
            y['et'] = y['z2']
            y['es'] = y['z3'] + y['d13'] + y['d23'] + y['d33']
            y['ea'] = y['z4'] + y['d12'] + y['d22'] + y['d32']
            y['ef'] = y['z5'] + y['intx'] + y['wfee']
            y['op'] = y['gp'] - y['et'] - y['es'] - y['ea'] - y['ef']
            y['o1'], y['o2'], y['o3'], y['o5'] = y['z9'], y['z10'], y['gain'] + y['z12'], y['z6']
            y['pbt'] = y['op'] + y['o1'] + y['o2'] + y['o3'] - y['o5']
            y['it'] = y['z7']
            y['np'] = y['pbt'] - y['it']
            cnp += y['np']
            y['cnp'] = cnp
            y['fix'] = y['cd'] + y['co'] + y['et'] + y['es'] + y['ea'] + y['ef']
            y['zexp'] = sum(r['amt'] for r in self.zj for gs in range(1, 6) if r['k'] == gs * 1000 + m)
            mm = lambda x: x == m
            extra = y['dep'] + y['amo'] + y['ppd'] + y['intx']
            y['plnet'] = rnd(self.lsum(PL_LO, PL_HI, mm) + extra)
            y['plchk'] = rnd(y['plnet'] + y['np'])
            y['dist'] = rnd(self.lsum(SYS['div'] * 1000, SYS['div'] * 1000 + 999, mm))
            first_of_year = m == 1 or y['cm'] == 1
            ytdpl = (0 if first_of_year else ytdpl) + y['plnet']
            ytddist = (0 if first_of_year else ytddist) + y['dist']
            y['ytdpl'], y['ytddist'] = ytdpl, ytddist
            dec = y['cm'] == 12
            y['b3103'] = 0 if dec else ytdpl
            y['l3101'] = ytdpl + ytddist if dec else 0
            y['l3102'] = -ytddist if dec else 0
            y['d3103'] = max(0, y['plnet']) + (max(0, -ytdpl) if dec else 0)
            y['c3103'] = max(0, -y['plnet']) + (max(0, ytdpl) if dec else 0)
            for k in ('dep', 'amo', 'ppd'):
                cum['c' + k] += y[k]
                y['c' + k] = cum['c' + k]
            for k in ZC_FA:
                cum[f'cdk{k}'] += y[f'dk{k}']
                y[f'cdk{k}'] = cum[f'cdk{k}']
            y['pld'] = rnd(self.lsum(PL_LO, PL_HI, mm, '+') + extra)
            y['plc'] = rnd(-self.lsum(PL_LO, PL_HI, mm, '-'))
            y['yt'] = ytdpl if dec else 0
            y['yd'] = ytddist if dec else 0
            cum['c3101'] += y['l3101']
            cum['c3102'] += y['l3102']
            y['c3101'], y['c3102'] = cum['c3101'], cum['c3102']
            Y[m] = y
        self.Y = Y

    def at_now(self, k):
        return self.Y[self.cur][k] if self.cur >= 1 else 0

    def year_sum(self, k):
        return sum(self.Y[m][k] for m in range(self.ys, self.e + 1))

    def cum_sum(self, k):
        return sum(self.Y[m][k] for m in range(1, self.e + 1))

    def at_m(self, k, i):
        m = self.ym(i)
        return self.Y[m][k] if 1 <= m <= N_MON else 0

    def at_pt(self, k, n):
        return 0 if n < 1 else self.Y[n][k]

    def cnp_at(self, n):
        return self.Y[n]['cnp'] if n >= 1 else 0

    # ------------------------------------------------------------ 科目底稿
    def _kmd(self):
        from ledger115b import C3_PAIRS, DEP_PL
        rows = []
        for i in range(1, N_KM + 1):
            r = self.K[i - 1]
            rows.append(dict(typ=1, n=i, j=i, a=-1, act=r['ok'], lo=i * 1000, hi=i * 1000 + 999, code=(r['t'] if r['ok'] else ''),
                             name=(tr(r['name']) if r['ok'] else ''), lvl=r['lvl'], par=r['par'], order=0,
                             sk_key=SYS_KEY.get(i) if i <= N_SYS else None))
        for i in range(1, N_ACC + 1):
            a = self.accounts[i - 1] if i <= len(self.accounts) else None
            rows.append(dict(typ=2, n=i, j=a['km'] if a else 0, a=i, act=1 if a else 0, name=('　' + a['name']) if a else '', code='', lvl=3,
                             par=0, order=i, sk_key=None))
        for i, (key, aux) in enumerate(C3_PAIRS, 1):
            rows.append(dict(typ=3, n=i, j=SYS[key], a=aux, act=self.K[SYS[key] - 1]['ok'], name='　' + PL_AUX[aux], code='', lvl=3, par=0,
                             order=aux, sk_key=(key, aux)))
        for i in range(1, N_CAT + 1):
            c = self.cats[i - 1] if i <= len(self.cats) else None
            pl = c['pl'] if c else 0
            rows.append(dict(typ=4, n=i, j=pl, a=AUX_CAT0 + i, act=1 if pl > 0 else 0, name=('　' + str(c['name'])) if c and pl > 0 else '',
                             code='', lvl=3, par=0, order=AUX_CAT0 + i, sk_key=None))
        for i in range(1, 2 * len(ZC_FA) + 1):
            kind = (i - 1) % len(ZC_FA) + 1
            key = 'fa' if i <= len(ZC_FA) else 'accd'
            rows.append(dict(typ=5, n=i, j=SYS[key], a=kind, act=self.K[SYS[key] - 1]['ok'], name='　' + ZC_KINDS[kind - 1], code='', lvl=3,
                             par=0, order=kind, sk_key=(key, kind)))
        for i in range(1, 2 * N_LN + 1):
            li = (i - 1) % N_LN + 1
            is_int = i > N_LN
            dk = self.DK[li - 1] if li <= len(self.DK) else None
            j = SYS['int'] if is_int else (dk['km'] if dk else 0)
            act = dk['ok'] if dk else 0
            nm_ = ('　' + dk['no'] + ' ' + tr(self.units[max(1, dk['p']) - 1]['name'])) if dk and act else ''
            rows.append(dict(typ=6, n=i, j=j, a=li, act=act, name=nm_, code='', lvl=3, par=0, order=li,
                             sk_key=('int', li) if is_int else ('loan', li)))
        for r in rows:
            r['act'] = 1 if r['j'] >= 1 and r['act'] == 1 else 0
            if r['typ'] != 1:
                r['lo'] = r['hi'] = r['j'] * 1000 + r['a']
            jj = max(1, r['j'])
            act = r['act']
            k_ = self.K[jj - 1]
            r['cn'] = k_['cn'] if act else 0
            r['dr'] = k_['dr'] if act else 0
            r['bsi'] = k_['bsi'] if act else 0
            r['sys'] = k_['sys'] if act else 0
            r['grp'] = k_['grp'] if act else 0
            r['pl'] = 1 if SYS['rev'] <= r['j'] <= SYS['itax'] else 0
            r['sk'] = r['cn'] * 1000 + r['order'] if act else 0
            if r['typ'] == 1 and r['n'] > N_SYS:
                r['code'] = r['code'] if act else ''
        s_, b_, e_, cur, ys = self.s, self.b, self.e, self.cur, self.ys
        Y = self.Y
        at_pt = self.at_pt
        now = lambda k: Y[cur][k] if cur >= 1 else 0
        yr = lambda k: sum(Y[m][k] for m in range(ys, e_ + 1))
        for r in rows:
            sk = r['sk_key']
            act = r['act']
            pl_row = r['typ'] in (3, 4) or (r['typ'] == 1 and sk in PL_SYS)
            src_ok = not (r['typ'] == 1 and sk == 'ytd')
            bal_x, dm, cm, dy, cy = (lambda n: 0), 0, 0, 0, 0
            dk = self.DK
            if sk == 'accd':
                bal_x = lambda n: -at_pt('cdep', n)
                cm, cy = now('dep'), yr('dep')
            elif sk == 'lt':
                bal_x = lambda n: -at_pt('camo', n)
                cm, cy = now('amo'), yr('amo')
            elif sk == 'ppd':
                bal_x = lambda n: -at_pt('cppd', n)
                cm, cy = now('ppd'), yr('ppd')
            elif sk == 'int':
                pts = {0: 0, s_: sum(x['cs'] for x in dk), b_: sum(x['cb'] for x in dk), e_: sum(x['ce'] for x in dk)}
                bal_x = lambda n, pts=pts: -self._int_pt(None, n)
                cm, cy = sum(x['am'] for x in dk), sum(x['ay'] for x in dk)
            elif sk == 'ytd':
                bal_x = lambda n: at_pt('b3103', n)
                dm, cm, dy, cy = now('d3103'), now('c3103'), yr('d3103'), yr('c3103')
            elif sk == 're':
                bal_x = lambda n: at_pt('c3101', n)
                dm = max(0, now('yt')) + max(0, now('yd'))
                cm = max(0, -now('yt')) + max(0, -now('yd'))
                dy = max(0, yr('yt')) + max(0, yr('yd'))
                cy = max(0, -yr('yt')) + max(0, -yr('yd'))
            elif sk == 'div':
                bal_x = lambda n: at_pt('c3102', n)
                dm, cm = max(0, -now('yd')), max(0, now('yd'))
                dy, cy = max(0, -yr('yd')), max(0, yr('yd'))
            elif sk in DEP_PL:
                pl = DEP_PL[sk]
                dm = sum(now(f'd{g}{pl}') for g in (1, 2, 3))
                dy = sum(yr(f'd{g}{pl}') for g in (1, 2, 3))
            elif sk == 'fin':
                dm, dy = now('intx'), yr('intx')
            elif isinstance(sk, tuple):
                key, aux = sk
                if key in DEP_PL and aux in (5, 6, 7):
                    x = f'd{aux - 4}{DEP_PL[key]}'
                    dm, dy = now(x), yr(x)
                elif key == 'fin' and aux == 8:
                    dm, dy = now('intx'), yr('intx')
                elif key == 'accd':
                    bal_x = lambda n, aux=aux: -at_pt(f'cdk{aux}', n)
                    cm, cy = now(f'dk{aux}'), yr(f'dk{aux}')
                elif key == 'int':
                    bal_x = lambda n, aux=aux: -self._int_pt(aux, n)
                    cm, cy = dk[aux - 1]['am'] if aux <= len(dk) else 0, dk[aux - 1]['ay'] if aux <= len(dk) else 0
            lo, hi = r['lo'], r['hi']

            def bal(n):
                if pl_row or not act:
                    return 0
                v = self.qsum(lo, hi)
                if src_ok and n != 0:
                    v += self.lsum(lo, hi, lambda m: m <= n)
                return rnd(v + bal_x(n))

            def flow(mc, sign, x):
                if not act:
                    return 0
                v = self.lsum(lo, hi, mc, sign) if src_ok else 0
                if sign == '-':
                    v = -v
                return rnd(v + x)
            mnow = lambda m: m == cur
            myr = lambda m: ys <= m <= e_
            r['o0'], r['os'], r['ob'] = bal(0), bal(s_), bal(b_)
            r['odm'], r['ocm'] = flow(mnow, '+', dm), flow(mnow, '-', cm)
            r['ody'], r['ocy'] = flow(myr, '+', dy), flow(myr, '-', cy)
            r['oe'] = 0 if pl_row else rnd(r['ob'] + r['odm'] - r['ocm'])
            r['pl_row'] = pl_row
        for r in rows:
            for o, t in (('o0', 't0'), ('os', 'ts'), ('ob', 'tb'), ('odm', 'tdm'), ('ocm', 'tcm'), ('ody', 'tdy'), ('ocy', 'tcy'), ('oe', 'te')):
                if r['typ'] == 1:
                    r[t] = r[o] + sum(x[o] for x in rows[:N_KM] if x['par'] == r['n'])
                else:
                    r[t] = r[o]
            r['net'] = rnd(r['odm'] - r['ocm']) if r['pl'] else 0
            if r['pl_row'] and r['typ'] != 1:
                r['mxm'], r['mxy'] = max(r['odm'], r['ocm']), max(r['ody'], r['ocy'])
            else:
                r['mxm'] = r['mxy'] = 0
        for r in rows:
            if r['pl_row'] and r['typ'] == 1:
                det = [x for x in rows if x['j'] == r['n'] and x['typ'] > 1 and x['pl'] == 1]
                sm = lambda col: sum(x[col] for x in det)
                if r['act']:
                    xm = rnd(sm('mxm') + max(r['odm'] - sm('odm'), r['ocm'] - sm('ocm')))
                    xy = rnd(sm('mxy') + max(r['ody'] - sm('ody'), r['ocy'] - sm('ocy')))
                else:
                    xm = xy = 0
                r['xdm'] = r['xcm'] = xm
                r['xdy'] = r['xcy'] = xy
            elif r['pl_row']:
                r['xdm'] = r['xcm'] = r['mxm']
                r['xdy'] = r['xcy'] = r['mxy']
            else:
                r['xdm'], r['xcm'], r['xdy'], r['xcy'] = r['tdm'], r['tcm'], r['tdy'], r['tcy']
            r['shw'] = 1 if r['act'] and any(abs(r[x]) > 0.005 for x in ('tb', 'xdm', 'xcm', 'xdy', 'xcy', 'te')) else 0
            r['ks'] = r['sk'] if r['shw'] else ''
        self.KD = rows

    def _int_pt(self, li, n):
        """accrued interest (cumulative) of loan li (None = all) at month n"""
        dks = self.DK if li is None else ([self.DK[li - 1]] if li <= len(self.DK) else [])
        return sum(0 if n < 1 else sum(dk['a'][m] for m in range(1, n + 1)) for dk in dks)

    def kmd_bs(self, bsi, point):
        col = {'0': 't0', 's': 'ts', 'e': 'te'}[point]
        return sum(r[col] for r in self.KD if r['typ'] == 1 and r['lvl'] == 1 and r['act'] == 1 and r['bsi'] == bsi and r['grp'] == 0)

    def kmd_row(self, i):
        return self.KD[i - 1]
