"""Independent Python model of the report book (core + inventory + fixed assets): every source row becomes postings (科目, 明细, 月序,
公司, 金额; debit positive), the monthly weighted average cost per item, then the hidden 底稿 and every report, for one 首页 view.
view = dict(year=, month=, co= (company name or None), dz_unit=, dz_from=, dz_to=)."""
import datetime as dt
from collections import defaultdict
from layout import *
from tmodel import T, N, num, xround, serial
from r_ledger import NCH

EOM = lambda y, m: (dt.date(y + (m // 12), m % 12 + 1, 1) - dt.timedelta(days=1))


class P:
    __slots__ = ('acct', 'ent', 'mon', 'co', 'amt')

    def __init__(self, acct, ent, mon, co, amt):
        self.acct, self.ent, self.mon, self.co, self.amt = acct, ent, mon, co, amt


class RModel:
    def __init__(self, m, view):
        self.m = m
        self.v = view
        self.P = []
        self.selectors()
        self.inventory()
        self.postings()
        self.build_ydd()
        self.build_lbd()
        self.build_wld()
        self.build_zhd()
        if HAS_PROJ:
            self.build_pjd()

    # ------------------------------------------------------------------ 首页
    def selectors(self):
        m, v = self.m, self.v
        self.open = m.open
        self.last = max(m.open, m.last_date)
        self.year = v.get('year') if v.get('year') is not None else self.last.year
        if v.get('month') is not None:
            self.month = min(12, max(1, int(v['month'])))
        else:
            self.month = self.last.month if self.year == self.last.year else 12
        self.mend = EOM(self.year, self.month)
        self.mseq = (self.year - m.open.year) * 12 + self.month - m.open.month + 1
        self.y0 = self.mseq - self.month + 1                       # 年初月序
        self.cur = self.mseq if 1 <= self.mseq <= N_MON else -1     # 本月序
        self.E = max(0, min(N_MON, self.mseq))                     # 末序
        self.B = max(0, min(N_MON, self.y0 - 1))                   # 初序
        self.ys = max(1, self.y0)                                  # 年起序
        if MULTI:
            co = v.get('co')
            if co is None or T(co) == '':
                self.sel = 0
            else:
                names = [T(x) for x in m.companies]
                self.sel = names.index(T(co)) + 1 if T(co) in names else -1
        else:
            self.sel = 0
        self.ym = lambda i: self.y0 + i - 1
        self.lastm = min(N_MON, max(1, (self.last.year - m.open.year) * 12 + self.last.month - m.open.month + 1))   # 最后月序号

    def co_ok(self, co):
        """公司条件 on a posting's company (None = the slot has no company: no filter)"""
        if not MULTI or co is None:
            return True
        return co > 0 if self.sel == 0 else co == self.sel

    # ------------------------------------------------------------------ inventory (存货底稿)
    def inventory(self):
        """pass without production inflows (料价底稿 when there is production, else the 存货底稿 itself)"""
        m = self.m
        if not HAS_INV:
            self.avg = lambda i, mi: 0
            return
        R = m.rows
        used = set()
        for k in ('cg', 'xs', 'kt') + (('sc',) if HAS_PROD else ()):
            for r in R[k]:
                used.add(r['ii'])
        self.used = used
        iq = defaultdict(float)
        iv = defaultdict(float)
        fq = defaultdict(float)
        xq = defaultdict(float)
        for r in R['cg']:
            if r['ok'] and r['ii'] > 0 and not r.get('pi', 0) > 0:
                iq[(r['ii'], r['mi'])] += r['qu']
                iv[(r['ii'], r['mi'])] += r['amtu']
        self.kd = []
        for r in R['kt']:
            kd = KT_DIR[r['tc'] - 1] if r['ok'] else 0
            self.kd.append(kd)
            key = (r['ii'], r['mi'])
            if kd == 1 and r['hv']:
                iq[key] += r['qu']
                iv[key] += r['amtu']
            elif kd == 1:
                fq[key] += r['qu']
            elif kd == -1:
                xq[key] += r['qu']
        for r in R['xs']:
            if r['ok'] and r['ii'] > 0:
                xq[(r['ii'], r['mi'])] += r['qu']
        if HAS_PROD:
            for r in R['sc']:
                r['sq'] = (r['qu'] if r['tc'] == 1 else (-r['qu'] if r['tc'] == 3 else 0)) if r['ok'] else 0
                r['ikm'] = r['ii'] * 100 + r['mi'] if (r['ok'] and r['tc'] in (1, 3)) else 0
                if r['ikm']:
                    xq[(r['ii'], r['mi'])] += r['sq']
        self.base = (iq, iv, fq, xq)
        first = self.inv_pass({}, {})
        if HAS_PROD:
            self.chm = first
            avg_m = lambda i, mi: self.chm[(i, mi)]['avg'] if (i, mi) in self.chm else 0
            for r in R['sc']:
                r['mv'] = r['sq'] * avg_m(r['ii'], r['mi']) if r['ikm'] else 0
                r['wq'] = r['qu'] * r['cf'] if (r['ok'] and r['tc'] == 2) else 0
                r['pkm'] = r['ii'] * 100 + r['mi'] if (r['ok'] and r['tc'] == 2) else 0
                r['pq'] = r['qu'] if r['pkm'] else 0
        else:
            self.chd = first
            self.avg = lambda i, mi: self.chd[(i, mi)]['avg'] if (i, mi) in self.chd else 0

    def inv_pass(self, piq, piv):
        """one pass of the monthly weighted average: piq / piv = production inflows by (item, month)"""
        m = self.m
        iq, iv, fq, xq = self.base
        out = {}
        for i in range(1, SP_T.n + 1):
            it = m.item[i - 1]
            sq = it['q0'] if it['ok'] else 0
            sv = it['v0'] if it['ok'] else 0
            act = 1 if it['ok'] and (sq != 0 or sv != 0 or i in self.used) else 0
            prev = None
            for mo in range(1, N_MON + 1):
                if act == 0:
                    row = dict(act=0, oq=0, ov=0, iq=0, iv=0, fq=0, avg=0, xq=0, cq=0, cv=0)
                else:
                    oq, ov = (sq, sv) if mo == 1 else (prev['cq'], prev['cv'])
                    a_iq = iq[(i, mo)] + piq.get((i, mo), 0)
                    a_iv = iv[(i, mo)] + piv.get((i, mo), 0)
                    a_fq, a_xq = fq[(i, mo)], xq[(i, mo)]
                    if mo == 1:
                        pavg = sv / sq if sq > 0 else N(it['buy'])
                    else:
                        pavg = prev['avg']
                    if round(oq + a_iq, 6) > 0:
                        avg = (ov + a_iv) / (oq + a_iq)
                    elif a_iq > 0:
                        avg = a_iv / a_iq
                    else:
                        avg = pavg
                    cq = oq + a_iq + a_fq - a_xq
                    cv = ov + a_iv + (a_fq - a_xq) * avg
                    row = dict(act=1, oq=oq, ov=ov, iq=a_iq, iv=a_iv, fq=a_fq, avg=avg, xq=a_xq, cq=cq, cv=cv)
                out[(i, mo)] = row
                prev = row
        return out

    def build_scd(self):
        """生产底稿: the month's cost pool (上月留下的在产品＋领料＋制造费用) spread over the output (数量×分配系数)"""
        R = self.m.rows
        self.scd = {}
        prev = None
        for mo in range(1, N_MON + 1):
            matl = sum(r['mv'] for r in R['sc'] if r['mi'] == mo)
            mfg = self.q(MFG, ('<', 900), m=mo, co=False) + self.q(MFG, E_DEP, m=mo, co=False)
            wq = sum(r['wq'] for r in R['sc'] if r['mi'] == mo)
            carry = 0 if mo == 1 else (0 if prev['wq'] > 0 else prev['carry'] + prev['matl'])
            pool = carry + matl + mfg if wq > 0 else 0
            d = dict(m=mo, matl=matl, mfg=mfg, wq=wq, carry=carry, pool=pool, unit=pool / wq if wq > 0 else 0,
                     awip=carry + matl if wq > 0 else 0, amfg=mfg if wq > 0 else 0)
            d['wipE'] = carry + matl - d['awip']
            self.scd[mo] = d
            prev = d
        for r in R['sc']:
            r['pv'] = r['wq'] * self.scd[r['mi']]['unit'] if r['pkm'] else 0

    # ------------------------------------------------------------------ postings
    def add(self, acct, ent, mon, co, amt):
        if amt != 0 and acct:
            self.P.append(P(acct, ent, mon, co, amt))

    def spread(self, acct, ent, start, end, co, monthly):
        for mo in range(max(1, start), min(end, N_MON) + 1):
            self.add(acct, ent, mo, co, monthly)

    def postings(self):
        m, R = self.m, self.m.rows
        for j, a in enumerate(m.acc, 1):
            if a['ok']:
                self.add(CASH, j, 0, None, a['open'])
                self.add(OPEN, 0, 0, None, -a['open'])
        for j, u in enumerate(m.unit, 1):
            if u['ok']:
                self.add(UNIT, j, 0, None, u['h0'])
                self.add(OTH, j, 0, None, u['o0'])
                self.add(OPEN, 0, 0, None, -u['h0'] - u['o0'])
        # 项目: revenue on delivery; the cost from before 开账 waits in 在做项目
        dp = lambda p: m.pj[p - 1]['dm']
        self.prm = prm = lambda p, mon: max(mon, dp(p)) if dp(p) >= 1 else 0
        if HAS_PROJ:
            for p, pj in enumerate(m.pj, 1):
                pj['rv'] = pj['rev'] if pj['ok'] and pj['dm'] >= 1 else 0
                pj['invp'] = m.unit[pj['ui'] - 1]['invu'] if pj['ok'] else 0
                if not pj['ok']:
                    continue
                if pj['dm'] >= 1:
                    self.add(UNIT, pj['ui'], pj['dm'], pj['bci'], pj['rev'])
                    self.add(REV, pj['chi'], pj['dm'], pj['bci'], -pj['rev'])
                self.add(WIP, p, 0, None, pj['c0u'])
                self.add(OPEN, 0, 0, None, -pj['c0u'])
                if pj['dm'] >= 1:
                    self.add(WIP, p, pj['dm'], None, -pj['c0u'])
                    self.add(PROJ, E_P0, pj['dm'], pj['bci'], pj['c0u'])
        if HAS_SVC:
            for r in R['sv']:
                r['sa'] = r['amtu'] if r['ok'] else 0
                if r['ok']:
                    self.add(UNIT, r['ui'], r['mi'], r['bci'], r['sa'])
                    self.add(REV, r['chi'], r['mi'], r['bci'], -r['sa'])
        # 资金台帐
        acc_co = lambda j: m.acc[j - 1]['co']
        for r in R['zj']:
            v = r['v']
            r['pj'] = r['pjr'] = r['pr'] = 0
            if not r['ok']:
                continue
            self.add(CASH, r['a'], r['mi'], r['co'], v)
            ct, ui, ci = r['ct'], r['ui'], r['ci']
            if not r['cls']:
                k2, e2 = SUSP, 0
            else:
                k2 = {T_SK: UNIT, T_FK: UNIT, T_FY: PREP, T_QS: PREP, T_WL: OTH, T_JK: LOAN, T_TR: CAP, T_TQ: DRAW,
                      T_ZC: FAP if r['ai'] > 0 else UNIT, T_NZ: CASH}[ct]
                e2 = {T_SK: ui, T_FK: ui, T_FY: ci, T_QS: ci, T_WL: ui, T_JK: ui, T_TR: 0, T_TQ: 0,
                      T_ZC: r['ai'] if r['ai'] > 0 else ui, T_NZ: r['pe']}[ct]
            c2 = acc_co(r['pe']) if (ct == T_NZ and r['pe'] > 0) else r['bci']
            self.add(k2, e2, r['mi'], c2, -v)
            r['k2'], r['e2'], r['c2'] = k2, e2, c2
            pi = r.get('pi', 0)
            r['pj'] = pi if (HAS_PROJ and r['cls'] and ct == T_FY and pi > 0) else 0
            r['pjr'] = pi if (HAS_PROJ and ct == T_SK and pi > 0) else 0
            if r['cls'] and ct in (T_FY, T_QS):
                pl = m.cat[ci - 1]['pl']
                if r['pj']:
                    self.add(WIP, r['pj'], r['bm'], r['bci'], -v)
                    r['pr'] = prm(r['pj'], r['bm'])
                    if r['pr']:
                        self.add(WIP, r['pj'], r['pr'], r['bci'], v)
                        self.add(PROJ, ci, r['pr'], r['bci'], -v)
                else:
                    self.add(pl, ci, r['bm'], r['bci'], -v)
                self.add(PREP, ci, r['bm'], r['bci'], v)
        for r in R['zj']:
            if not r['ok']:
                r['k2'], r['e2'], r['c2'] = 0, 0, (acc_co(r['pe']) if (r['ct'] == T_NZ and r['pe'] > 0) else r['bci'])
        inv_unit = lambda ui: ui > 0 and m.unit[ui - 1]['invu'] == 1
        for r in R['zj']:          # paid expenses of units that want invoices (默认开票＝是): supplier invoices expected
            r['iv'] = -r['v'] if (r['ok'] and r['cls'] and r['ct'] == T_FY and inv_unit(r['ui'])) else 0
        # 费用登记
        for r in R['fy']:
            r['pj'] = r['pr'] = 0
            if not r['ok']:
                continue
            sg = 1 if r['ct'] == T_FY else -1
            fa, fm = r['amtu'] * sg, r['monthly'] * sg
            pl = m.cat[r['ci'] - 1]['pl']
            self.add(UNIT, r['ui'], r['mi'], r['bci'], -fa)
            self.add(PREP, r['ci'], r['mi'], r['bci'], fa)
            r['fa'] = fa
            if HAS_PROJ and r['ct'] == T_FY and r['pi'] > 0:
                r['pj'] = r['pi']
                self.add(WIP, r['pj'], r['bm'], r['bci'], fa)
                self.add(PREP, r['ci'], r['bm'], r['bci'], -fa)
                r['pr'] = prm(r['pj'], r['bm'])
                if r['pr']:
                    self.add(WIP, r['pj'], r['pr'], r['bci'], -fa)
                    self.add(PROJ, r['ci'], r['pr'], r['bci'], fa)
                continue
            fe = min(r['em'], self.lastm)
            self.spread(pl, r['ci'], r['bm'], fe, r['bci'], fm)
            self.spread(PREP, r['ci'], r['bm'], fe, r['bci'], -fm)
            r['fa'] = fa
        for r in R['fy']:
            r.setdefault('fa', 0)
            r['iv'] = r['amtu'] if (r['ok'] and r['ct'] == T_FY and inv_unit(r['ui'])) else 0
        # 往来调整
        for r in R['tz']:
            if not r['ok']:
                r['ta'] = 0
                continue
            ta = r['amtu'] * (-1 if r['tc'] == 3 else 1)
            r['ta'] = ta
            self.add(UNIT, r['ui'], r['mi'], r['bci'], -ta)
            tk = {1: RADJ, 2: ADM, 3: OCOST}[r['tc']]
            te = {1: 0, 2: E_BAD, 3: E_REB}[r['tc']]
            self.add(tk, te, r['mi'], r['bci'], ta)
        # 期初余额
        sign = (-1, 1, 1, -1, -1, 1, -1, 1, -1, -1)
        acct = (LOAN, LOAN, OTH, OTH, TAX, PREP, PREP, OTA, OTL, CAP)
        for r in R['qc']:
            if not r['ok']:
                continue
            qa = r['amtu'] * sign[r['it'] - 1]
            qe = r['ui'] if r['it'] <= 4 else 0
            self.add(acct[r['it'] - 1], qe, 0, None, qa)
            self.add(OPEN, 0, 0, None, -qa)
        # 固定资产
        if HAS_FA:
            use_acct = [PL_CODE[FA_USE_NAME[u]] for u in FA_USE]
            for j, r in enumerate(R['zc'], 1):
                r['zm'] = r['monthly'] if r['ok'] else 0
                r['ze'] = min(r['em'], self.lastm) if r['ok'] else 0
                if not r['ok']:
                    continue
                if r['bm'] == 0:
                    self.add(FAV, j, 0, None, r['costu'])
                    self.add(FAD, j, 0, None, -r['a0'])
                    self.add(OPEN, 0, 0, None, -r['costu'] + r['a0'])
                else:
                    self.add(FAV, j, r['bm'], r['bci'], r['costu'])
                    if r['ui'] > 0:
                        self.add(UNIT, r['ui'], r['bm'], r['bci'], -r['costu'])
                    else:
                        self.add(FAP, j, r['bm'], r['bci'], -r['costu'])
                if r['dm'] >= 1:
                    accd = r['a0'] + r['zm'] * max(0, min(r['ze'], r['dm']) - r['sm'] + 1)
                    self.add(FAV, j, r['dm'], r['bci'], -r['costu'])
                    self.add(FAD, j, r['dm'], r['bci'], accd)
                    self.add(FAP, j, r['dm'], r['bci'], r['dpu'])
                    self.add(NOE, E_DISP, r['dm'], r['bci'], r['costu'] - accd - r['dpu'])
                self.spread(FAD, j, r['sm'], r['ze'], r['bci'], -r['zm'])
                self.spread(use_acct[r['use_i'] - 1], E_DEP, r['sm'], r['ze'], r['bci'], r['zm'])
        if not HAS_INV:
            return
        sk = lambda i: INVM if m.item[i - 1]['cls'] == 1 else INVP
        if HAS_PROD:
            self.build_scd()
            piq, piv = defaultdict(float), defaultdict(float)
            for r in R['sc']:
                if r['pkm']:
                    piq[(r['ii'], r['mi'])] += r['pq']
                    piv[(r['ii'], r['mi'])] += r['pv']
            self.chd = self.inv_pass(piq, piv)
            self.avg = lambda i, mi: self.chd[(i, mi)]['avg'] if (i, mi) in self.chd else 0
        # 商品期初
        for i, it in enumerate(m.item, 1):
            if it['ok']:
                self.add(sk(i), i, 0, None, it['v0'])
                self.add(OPEN, 0, 0, None, -it['v0'])
        for r in R['cg']:
            pa = r['amtu'] if r['ok'] else 0
            r['pa'] = pa
            r['pj'] = r.get('pi', 0) if (r['ok'] and r.get('pi', 0) > 0) else 0
            r['pr'] = 0
            if not r['ok']:
                continue
            if r['pj']:
                self.add(WIP, r['pj'], r['mi'], r['bci'], pa)
                r['pr'] = prm(r['pj'], r['mi'])
                if r['pr']:
                    self.add(WIP, r['pj'], r['pr'], r['bci'], -pa)
                    self.add(PROJ, E_PMAT, r['pr'], r['bci'], pa)
            elif r['ii'] > 0:
                self.add(sk(r['ii']), r['ii'], r['mi'], r['bci'], pa)
            else:
                self.add(OCOST, E_FEE, r['mi'], r['bci'], pa)
            self.add(UNIT, r['ui'], r['mi'], r['bci'], -pa)
        for r in R['xs']:
            sa = r['amtu'] if r['ok'] else 0
            r['sa'] = sa
            r['cost'] = r['qu'] * self.avg(r['ii'], r['mi']) if (r['ok'] and r['ii'] > 0) else 0
            if not r['ok']:
                continue
            self.add(UNIT, r['ui'], r['mi'], r['bci'], sa)
            self.add(REV, r['chi'], r['mi'], r['bci'], -sa)
            if r['ii'] > 0:
                self.add(COGS, r['chi'], r['mi'], r['bci'], r['cost'])
                self.add(sk(r['ii']), r['ii'], r['mi'], r['bci'], -r['cost'])
        for r, kd in zip(R['kt'], self.kd):
            r['kd'] = kd
            r['pj'] = r['pr'] = 0
            if kd == 0:
                r['kval'] = 0
                continue
            av = self.avg(r['ii'], r['mi'])
            kval = (r['amtu'] if r['hv'] else r['qu'] * av) if kd == 1 else -r['qu'] * av
            r['kval'] = kval
            self.add(sk(r['ii']), r['ii'], r['mi'], r['bci'], kval)
            if HAS_PROJ and r['tc'] > len(KT_BASE) and r['pi'] > 0:
                r['pj'] = r['pi']
                self.add(WIP, r['pj'], r['mi'], r['bci'], -kval)
                r['pr'] = prm(r['pj'], r['mi'])
                if r['pr']:
                    self.add(WIP, r['pj'], r['pr'], r['bci'], kval)
                    self.add(PROJ, E_PMAT, r['pr'], r['bci'], -kval)
            else:
                self.add(OCOST, E_USE if r['tc'] > len(KT_BASE) else E_ADJ, r['mi'], r['bci'], -kval)
        if HAS_PROD:
            for r in R['sc']:
                if r['ikm']:
                    self.add(sk(r['ii']), r['ii'], r['mi'], r['bci'], -r['mv'])
                    self.add(WIP, 0, r['mi'], r['bci'], r['mv'])
            for mo, d in self.scd.items():
                self.add(WIP, 0, mo, None, -d['awip'])
                self.add(MFG, E_ALLOC, mo, None, -d['amfg'])
            for r in R['sc']:
                if r['pkm']:
                    self.add(sk(r['ii']), r['ii'], r['mi'], r['bci'], r['pv'])

    # ------------------------------------------------------------------ queries
    def q(self, acct, ent=None, m=None, t=None, co=True):
        """acct: int, or a predicate; ent: None / int / ('<', 900); m: a month (only months ≥ 1), t: up to t (month 0 included)"""
        tot = 0.0
        for p in self.P:
            if callable(acct):
                if not acct(p.acct):
                    continue
            elif p.acct != acct:
                continue
            if ent is not None:
                if isinstance(ent, tuple):
                    if not p.ent < ent[1]:
                        continue
                elif p.ent != ent:
                    continue
            if m is not None:
                if p.mon != m or p.mon == 0:
                    continue
            elif p.mon > t:
                continue
            if co and not self.co_ok(p.co):
                continue
            tot += p.amt
        return tot

    def qe(self, acct, ent=None):
        return self.q(acct, ent, t=self.E, co=False)

    def qb(self, acct, ent=None):
        return self.q(acct, ent, t=self.B, co=False)

    # ------------------------------------------------------------------ 月度底稿
    def build_ydd(self):
        idx = defaultdict(float)
        for p in self.P:
            if p.mon >= 1 and self.co_ok(p.co):
                idx[(p.acct, p.ent, p.mon)] += p.amt
        by = defaultdict(float)
        for (a, e, mo), x in idx.items():
            by[(a, mo)] += x
        g = lambda a, mo, e=None: (by[(a, mo)] if e is None else idx[(a, e, mo)])
        self.ydd = {}
        for mo in range(1, N_MON + 1):
            d = {'m': mo}
            for k in range(1, NCH + 1):
                d[f'rev{k}'] = -g(REV, mo, k)
                d[f'cogs{k}'] = g(COGS, mo, k)
            d['revall'] = -g(REV, mo)
            d['orev'] = -g(OREV, mo)
            d['radj'] = g(RADJ, mo)
            d['cogs'] = g(COGS, mo)
            d['fee'] = g(OCOST, mo, E_FEE)
            d['adj'] = g(OCOST, mo, E_ADJ)
            d['reb'] = g(OCOST, mo, E_REB)
            d['use'] = g(OCOST, mo, E_USE)
            d['ocat'] = sum(x for (a, e, mm), x in idx.items() if a == OCOST and mm == mo and e < 900)
            for k, a in (('mfg', MFG), ('proj', PROJ), ('taxf', TAXF), ('sell', SELL), ('adm', ADM), ('fin', FIN), ('noe', NOE),
                         ('itax', ITAX)):
                d[k] = g(a, mo)
            d['oinc'] = -g(OINC, mo)
            d['noi'] = -g(NOI, mo)
            d['rev'] = d['revall'] + d['orev'] - d['radj']
            d['cost'] = d['cogs'] + d['fee'] + d['adj'] + d['reb'] + d['use'] + d['ocat'] + d['mfg'] + d['proj']
            d['gross'] = d['rev'] - d['cost']
            d['op'] = d['gross'] - d['taxf'] - d['sell'] - d['adm'] - d['fin']
            d['tot'] = d['op'] + d['oinc'] + d['noi'] - d['noe']
            d['np'] = d['tot'] - d['itax']
            self.ydd[mo] = d

    def ydm(self, k, mo):
        return self.ydd[mo][k] if 1 <= mo <= N_MON else 0

    def ydy(self, k):
        return sum(self.ydd[mo][k] for mo in range(self.ys, self.E + 1))

    # ------------------------------------------------------------------ 类别底稿
    def zj_ok(self):
        return [r for r in self.m.rows['zj'] if r['ok']]

    def cash_cat(self, c, months, sign):
        tot = 0.0
        for r in self.zj_ok():
            if r['ci'] == c and r['mi'] in months and self.co_ok(r['co']) and ((r['v'] > 0) if sign > 0 else (r['v'] < 0)):
                tot += r['v']
        return tot if sign > 0 else -tot

    def build_lbd(self):
        m = self.m
        mm = {self.cur}
        yy = set(range(self.ys, self.E + 1))
        acc_m = defaultdict(float)
        for p in self.P:
            if p.mon >= 1 and self.co_ok(p.co) and (p.acct == OREV or 52 <= p.acct <= 74):
                acc_m[(p.ent, p.mon)] += p.amt
        self.lbd = []
        for c in range(1, N_CAT + 1):
            cat = m.cat[c - 1]
            ok = cat['ok']
            ty = cat['type'] if ok else 0
            d = dict(c=c, name=T(m.cat_names[c - 1]), type=ty, ok=ok)
            z = (lambda x: x) if ok == 1 else (lambda x: 0)
            d['posM'] = z(self.cash_cat(c, mm, 1))
            d['negM'] = z(self.cash_cat(c, mm, -1))
            d['posY'] = z(self.cash_cat(c, yy, 1))
            d['negY'] = z(self.cash_cat(c, yy, -1))
            sgn = -1 if ty == T_QS else 1
            d['accM'] = z(sgn * acc_m[(c, self.cur)]) if self.cur >= 1 else 0
            for i in range(1, 13):
                mo = self.ym(i)
                d[f'pos{i}'] = z(self.cash_cat(c, {mo}, 1))
                d[f'neg{i}'] = z(self.cash_cat(c, {mo}, -1))
                d[f'acc{i}'] = z(sgn * acc_m[(c, mo)]) if 1 <= mo <= N_MON else 0
            d['accY'] = sum(d[f'acc{i}'] for i in range(1, 13) if self.month >= i)
            d['prepE'] = z(self.qe(PREP, c))
            d['prepB'] = z(self.qb(PREP, c))
            d['fI'] = 1 if ty in (T_QS, T_WL) else 0
            d['fE'] = 1 if ty in (T_FK, T_FY, T_ZC, T_WL) else 0
            d['fF'] = 1 if ty in (T_FY, T_QS) else 0
            d['fJ'] = 1 if ty in (T_JK, T_TR, T_TQ) else 0
            self.lbd.append(d)
        for k in ('I', 'E', 'F', 'J'):
            cum = 0
            for d in self.lbd:
                cum += d['f' + k]
                d['c' + k] = cum

    # ------------------------------------------------------------------ 往来底稿
    def build_wld(self):
        m, R = self.m, self.m.rows
        n = DW_T.n
        mend = self.mend
        yy = range(self.ys, self.E + 1)
        uni = defaultdict(lambda: defaultdict(float))
        for p in self.P:
            if p.acct in (UNIT, OTH, LOAN):
                uni[(p.acct, p.ent)][p.mon] += p.amt
        bal = lambda a, j, t: sum(x for mo, x in uni[(a, j)].items() if mo <= t)
        SS, BS = self.sale_src(), self.buy_src()
        self.wld = []
        for j in range(1, n + 1):
            u = m.unit[j - 1]
            tc = u['tc'] if u['ok'] else 0
            d = dict(j=j, name=T(m.unit_names[j - 1]), tc=tc)
            refs = (any(r['ui'] == j for k in ('zj', 'fy', 'tz', 'fp') for r in R[k])
                    or any(r['ok'] and r['it'] <= 4 and r['ui'] == j for r in R['qc'])
                    or any(r['ui'] == j for r in SS + BS)
                    or (HAS_FA and any(r['ui'] == j for r in R['zc'])))
            act = 1 if tc and (u['h0'] != 0 or u['o0'] != 0 or u['ni0'] != 0 or u['nr0'] != 0 or refs) else 0
            d['act'] = act
            z = (lambda x: x) if act else (lambda x: 0)
            for s, t in (('E', self.E), ('B', self.B)):
                d['h' + s] = z(bal(UNIT, j, t))
                d['o' + s] = z(bal(OTH, j, t))
                d['l' + s] = z(bal(LOAN, j, t))
                h = d['h' + s]
                d['ar' + s] = max(0, h) if tc in (1, 3) else 0
                d['pre' + s] = max(0, -h) if tc == 1 else 0
                d['pp' + s] = max(0, h) if tc == 2 else 0
                d['ap' + s] = max(0, -h) if tc in (2, 3) else 0
                d['oh' + s] = max(0, h) if tc >= 4 else 0
                d['ol' + s] = max(0, -h) if tc >= 4 else 0
            d['term'] = u['termu'] if tc else 0
            win = lambda rows, key, days: sum(r[key] for r in rows if r['ui'] == j and r['du'] is not None
                                               and mend - dt.timedelta(days=days) < r['du'] <= mend)
            for k, days in (('s30', 30), ('s60', 60), ('s90', 90), ('sterm', d['term'])):
                d[k] = z(win(SS, 'a', days))
            hp = max(0, d['hE'])
            d['a30'] = min(hp, d['s30'])
            d['a60'] = min(hp, d['s60']) - min(hp, d['s30'])
            d['a90'] = min(hp, d['s90']) - min(hp, d['s60'])
            d['a90p'] = hp - min(hp, d['s90'])
            d['over'] = hp - min(hp, max(0, d['sterm']))
            lr = [r['du'] for r in R['zj'] if r['ui'] == j and r['ct'] == T_SK and r['ok'] == 1 and r['mi'] <= self.E]
            d['lastr'] = z(serial(max(lr)) if lr else 0)
            d['ysale'] = z(sum(r['a'] for r in SS if r['ui'] == j and r['mi'] in yy))
            d['ybuy'] = z(sum(r['a'] for r in BS if r['ui'] == j and r['mi'] in yy))
            d['yrec'] = z(sum(r['v'] for r in R['zj'] if r['ui'] == j and r['k2'] == UNIT and r['v'] > 0 and r['mi'] in yy))
            d['ypay'] = z(-sum(r['v'] for r in R['zj'] if r['ui'] == j and r['k2'] == UNIT and r['v'] < 0 and r['mi'] in yy))
            d['yadj'] = z(sum(r['ta'] for r in R['tz'] if r['ui'] == j and r['mi'] in yy)
                          + sum(r['fa'] for r in R['fy'] if r['ui'] == j and r['mi'] in yy))
            ap = max(0, -d['hE'])
            for k, days in (('p30', 30), ('p60', 60), ('p90', 90), ('pterm', d['term'])):
                d[k] = z(win(BS, 'a', days) + win(R['fy'], 'fa', days))
            d['pover'] = ap - min(ap, max(0, d['pterm']))
            d['ni0'] = u['ni0'] if tc else 0
            d['nr0'] = u['nr0'] if tc else 0
            cof = lambda r: self.co_ok(r['bci'])
            d['needi'] = z(sum(r['a'] for r in SS if r['ui'] == j and r['inv'] == 1 and r['mi'] <= self.E and cof(r)))
            IB = [r for r in R['fy'] + R['zj'] if r['iv'] != 0]
            d['needr'] = z(sum(r['a'] for r in BS if r['ui'] == j and r['inv'] == 1 and r['mi'] <= self.E and cof(r))
                           + sum(r['iv'] for r in IB if r['ui'] == j and r['mi'] <= self.E and cof(r)))
            d['myi'] = z(sum(r['a'] for r in SS if r['ui'] == j and r['inv'] == 1 and r['mi'] == self.cur and cof(r)))
            d['myr'] = z(sum(r['a'] for r in BS if r['ui'] == j and r['inv'] == 1 and r['mi'] == self.cur and cof(r))
                         + sum(r['iv'] for r in IB if r['ui'] == j and r['mi'] == self.cur and cof(r)))
            fp = [r for r in R['fp'] if r['ui'] == j and r['ok'] == 1 and cof(r)]
            d['gotI'] = z(sum(r['totu'] for r in fp if r['di'] == 1 and r['mi'] <= self.E))
            d['gotR'] = z(sum(r['totu'] for r in fp if r['di'] == 2 and r['mi'] <= self.E))
            d['mgi'] = z(sum(r['totu'] for r in fp if r['di'] == 1 and r['mi'] == self.cur))
            d['mgr'] = z(sum(r['totu'] for r in fp if r['di'] == 2 and r['mi'] == self.cur))
            big = lambda x: abs(x) > 0.005
            d['fAR'] = 1 if tc in (1, 3) and (big(d['hE']) or big(d['hB']) or d['ysale'] != 0 or d['yrec'] != 0) else 0
            d['fAP'] = 1 if tc in (2, 3) and (big(d['hE']) or big(d['hB']) or d['ybuy'] != 0 or d['ypay'] != 0 or d['yadj'] != 0) else 0
            d['fO'] = 1 if tc > 0 and (big(d['oE']) or big(d['oB']) or (tc >= 4 and big(d['hE']))) else 0
            d['fL'] = 1 if tc > 0 and (big(d['lE']) or big(d['lB'])) else 0
            d['fI'] = 1 if tc > 0 and (d['ni0'] + d['needi'] != 0 or d['gotI'] != 0) else 0
            d['fR'] = 1 if tc > 0 and (d['nr0'] + d['needr'] != 0 or d['gotR'] != 0) else 0
            isc = tc in (1, 3)
            for i in range(1, 13):
                mo = self.ym(i)
                R_ = sum(r['v'] for r in R['zj'] if r['ui'] == j and r['ct'] == T_SK and r['mi'] == mo and self.co_ok(r['co'])) \
                    if act and isc else 0
                A_ = self.q(UNIT, j, t=mo - 1, co=True) if (act and isc and R_ > 0) else 0
                d[f'R{i}'], d[f'A{i}'] = R_, A_
                d[f'D{i}'] = 0 if R_ <= 0 else min(R_, max(0, A_))
            self.wld.append(d)
        for k in ('AR', 'AP', 'O', 'I', 'R', 'L'):
            cum = 0
            for d in self.wld:
                cum += d['f' + k]
                d['c' + k] = cum

    def sale_src(self):
        """what a customer owes from: 销售、服务收入、项目交付 (ui, a = 金额, du = 日期, mi = 月序, inv = 要开票, bci)"""
        m, R = self.m, self.m.rows
        out = []
        if HAS_INV:
            out += [dict(ui=r['ui'], a=r['sa'], du=r['du'], mi=r['mi'], inv=r['invu'], bci=r['bci']) for r in R['xs']]
        if HAS_SVC:
            out += [dict(ui=r['ui'], a=r['sa'], du=r['du'], mi=r['mi'], inv=r['invu'], bci=r['bci']) for r in R['sv']]
        if HAS_PROJ:
            out += [dict(ui=p['ui'], a=p['rv'], du=p['ddu'], mi=p['dm'], inv=p['invp'], bci=p['bci']) for p in m.pj]
        return out

    def buy_src(self):
        R = self.m.rows
        return [dict(ui=r['ui'], a=r['pa'], du=r['du'], mi=r['mi'], inv=r['invu'], bci=r['bci']) for r in R['cg']] if HAS_INV else []

    # ------------------------------------------------------------------ 账户底稿
    def build_zhd(self):
        m = self.m
        rows = self.zj_ok()
        self.zhd = []
        for j in range(1, N_ACC + 1):
            a = m.acc[j - 1]
            d = dict(j=j, name=T(m.acc_names[j - 1]), ok=a['ok'], type=a['type'], co=a['co'])
            z = (lambda x: x) if a['ok'] == 1 else (lambda x: 0)
            d['balE'] = z(self.qe(CASH, j))
            d['balB'] = z(self.qb(CASH, j))
            d['balM'] = z(d['balE'] if self.cur < 1 else self.q(CASH, j, t=self.E - 1, co=False))

            def flows(months):
                inn = sum(r['v'] for r in rows if r['a'] == j and r['v'] > 0 and r['pe'] == 0 and r['mi'] in months)
                out = -sum(r['v'] for r in rows if r['a'] == j and r['v'] < 0 and r['pe'] == 0 and r['mi'] in months)
                tin = (sum(r['v'] for r in rows if r['a'] == j and r['v'] > 0 and r['pe'] > 0 and r['mi'] in months)
                       - sum(r['v'] for r in rows if r['pe'] == j and r['v'] < 0 and r['mi'] in months))
                tout = (-sum(r['v'] for r in rows if r['a'] == j and r['v'] < 0 and r['pe'] > 0 and r['mi'] in months)
                        + sum(r['v'] for r in rows if r['pe'] == j and r['v'] > 0 and r['mi'] in months))
                return inn, out, tin, tout
            for pre, months in (('m', {self.cur}), ('y', set(range(self.ys, self.E + 1)))):
                vals = flows(months)
                for k, x in zip(('in', 'out', 'tin', 'tout'), vals):
                    d[pre + k] = z(x)
            d['f'] = 1 if a['ok'] == 1 and (not MULTI or self.sel == 0 or a['co'] == self.sel) else 0
            for i in range(1, 13):
                mo = self.ym(i)
                d[f'in{i}'] = z(sum(r['v'] for r in rows if r['a'] == j and r['v'] > 0 and r['mi'] == mo)
                                - sum(r['v'] for r in rows if r['pe'] == j and r['v'] < 0 and r['mi'] == mo))
                d[f'out{i}'] = z(-sum(r['v'] for r in rows if r['a'] == j and r['v'] < 0 and r['mi'] == mo)
                                 + sum(r['v'] for r in rows if r['pe'] == j and r['v'] > 0 and r['mi'] == mo))
            self.zhd.append(d)
        cum = 0
        for d in self.zhd:
            cum += d['f']
            d['c'] = cum

    # ------------------------------------------------------------------ 项目底稿
    def build_pjd(self):
        from r_proj import K_CAT
        m, R = self.m, self.m.rows
        E = self.E
        pcs = [c for c in range(1, N_CAT + 1) if m.cat[c - 1]['ok'] == 1 and m.cat[c - 1]['pl'] == PROJ]
        self.pjc = [pcs[k] if k < len(pcs) else 0 for k in range(K_CAT)]
        self.pjd = []
        cum = 0
        for j, p in enumerate(m.pj, 1):
            ok, dm = p['ok'], p['dm']
            deliv = 1 if ok == 1 and 1 <= dm <= E else 0
            flag = 0 if ok != 1 else (1 if (deliv == 0 or dm >= self.ys) else 0)
            cum += flag
            d = dict(j=j, ok=ok, dm=dm, deliv=deliv, flag=flag, cum=cum, fd=1 if flag and deliv else 0, fw=1 if flag and not deliv else 0)
            z = (lambda x: x) if ok == 1 else (lambda x: 0)
            d['rev'] = z(p['rev'])
            d['c0'] = z(p['c0u'])
            mat = sum(r['pa'] for r in R.get('cg', []) if r.get('pj') == j and r['mi'] <= E)
            mat += sum(-r['kval'] for r in R.get('kt', []) if r.get('pj') == j and r['mi'] <= E)
            d['mat'] = z(mat)
            zj = [r for r in R['zj'] if r.get('pj') == j and r['bm'] <= E]
            fy = [r for r in R['fy'] if r.get('pj') == j and r['bm'] <= E]
            for k in range(1, K_CAT + 1):
                c = self.pjc[k - 1]
                d[f'k{k}'] = z(0 if c == 0 else sum(-r['v'] for r in zj if r['ci'] == c) + sum(r['fa'] for r in fy if r['ci'] == c))
            d['expa'] = z(sum(-r['v'] for r in zj) + sum(r['fa'] for r in fy))
            d['oth'] = d['expa'] - sum(d[f'k{k}'] for k in range(1, K_CAT + 1))
            d['tot'] = d['c0'] + d['mat'] + d['expa']
            d['gross'] = d['rev'] - d['tot'] if deliv else 0
            d['rec'] = z(p['r0u'] + sum(r['v'] for r in R['zj'] if r.get('pjr') == j and r['mi'] <= E))
            d['unrec'] = d['rev'] - d['rec']
            self.pjd.append(d)
