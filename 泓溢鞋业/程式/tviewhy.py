"""Report half of the 泓溢鞋业 test model: View(book, cells) = what the report book must show for one 首页 selection (and the
selections typed on the list sheets), and check_report() that compares it with a recalculated merged book.
Everything is worked out again from the voucher lines and the entry rows of tmodelhy.Book — not from the report formulas."""
from tmodelhy import *
from layouthy import *

MONTHS = list(range(1, 13))
FY_ITEMS = ['税金及附加', '销售费用', '管理费用', '财务费用', '营业外支出', '所得税费用']
PERIODS = ['pre'] + [f'm{m}' for m in MONTHS] + ['mdr', 'mcr', 'ydr', 'ycr']


class View:
    def __init__(self, b, cells=None):
        self.b = b
        self.cells = cells or {}
        home = self.cells.get('首页', {})
        last = b.last_ym if b.last_ym > 0 else b.open_ym
        self.last = last
        y, m = home.get('B4'), home.get('D4')
        self.Y = int(y) if isnum(y) and 2000 <= y <= 2100 else last // 100
        self.Mo = int(m) if isnum(m) and 1 <= m <= 12 else last % 100
        self.c_y0 = self.Y * 100 + 1
        self.c_ym = self.Y * 100 + self.Mo
        self.me = DATE(self.Y, self.Mo + 1, 1) - 1
        self.ms = DATE(self.Y, self.Mo, 1)
        self.y0d = DATE(self.Y, 1, 1)
        self.ypre = self.y0d - 1
        self.qd = max(self.y0d, b.open)
        p = self.cells.get('付款计划', {}).get('B3')
        self.payday = serial(p) if isinstance(p, dt.date) else self.me
        self.payday1 = self.payday - 1
        # the supplier / customer picked on 应付跟踪, 应付月表, 应收账款, 应收月表 (D4): 0 = all, −1 = not in 往来单位
        def pick(sheet):
            v = self.cells.get(sheet, {}).get('D4')
            if tr(v) == '':
                return 0
            j = b.party_idx(v)
            return j if j > 0 else -1
        self.yg_s, self.yy_s, self.ys_c, self.yr_c = pick('应付跟踪'), pick('应付月表'), pick('应收账款'), pick('应收月表')
        self.lines = b.lines()
        self._hx()
        self._yd()

    # ------------------------------------------------------------------ helpers
    def e(self, m):
        return self.ypre if m == 0 else DATE(self.Y, m + 1, 1) - 1

    def per(self, ym, v, p):
        """the share of a voucher-line value v (年月 ym) in period p"""
        if p == 'pre':
            return v if ym < self.c_y0 else 0.0
        if p in ('mdr', 'mcr'):
            if ym != self.c_ym:
                return 0.0
            return (v if v > 0 else 0.0) if p == 'mdr' else (-v if v < 0 else 0.0)
        if p in ('ydr', 'ycr'):
            if not (self.c_y0 <= ym <= self.c_ym):
                return 0.0
            return (v if v > 0 else 0.0) if p == 'ydr' else (-v if v < 0 else 0.0)
        return v if ym == self.c_y0 + int(p[1:]) - 1 else 0.0

    def live(self, m):
        return self.c_y0 + m - 1 <= self.last

    # ------------------------------------------------------------------ 汇兑底稿
    def _hx(self):
        b = self.b
        self.rates = [b.eom_by_ym.get(ym_of(self.e(m)), 0.0) for m in range(13)]
        items = []
        for a in b.acc:
            items.append(dict(typ=1, i=a['j'], name=a['name'], cur=a['cur_i'], s=a['s'], bo=a['open'] if a['name'] else 0.0,
                              ko=a['open_c'] if a['name'] else 0.0))
        for p in b.parties:
            if p['kind_i'] == PK['客户'] and p['name']:
                items.append(dict(typ=2, i=p.i, name=p['name'], cur=2, s=b.sys['ar'], bo=p['open_ar'], ko=p['open_arc']))
        for it in items:
            B, K = [], []
            for m in range(13):
                t = self.e(m)
                if it['typ'] == 1:
                    j = it['i']
                    bv = it['bo'] + sum(x['oa'] for x in b.zj if x['acct_i'] == j and x['date_u'] <= t) + \
                        sum(x['ob'] for x in b.zj if x['peer_i'] == j and x['date_u'] <= t)
                    kv = it['ko'] + sum(x['v1'] for x in b.zj if x['acct_i'] == j and x['date_u'] <= t) + \
                        sum(x['v2'] for x in b.zj if x['kind'] == 1 and x['a2'] == j and x['date_u'] <= t)
                else:
                    j = it['i']
                    bv = (it['bo'] + sum(x['dusd'] for x in b.ck if x['cus_i'] == j and x['dp'] and x['post_u'] <= t)
                          - sum(x['cusd_u'] for x in b.kk if x['cus_i'] == j and x['ok'] and x['date_u'] <= t)
                          - sum(x['rusd'] for x in b.zj if x['party_i'] == j and x['date_u'] <= t))
                    kv = (it['ko'] + sum(x['v1'] for x in b.ck if x['cus_i'] == j and x['post_u'] <= t)
                          + sum(x['v2'] for x in b.kk if x['cus_i'] == j and x['date_u'] <= t)
                          + sum(x['v2'] for x in b.zj if x['s2'] == b.sys['ar'] and x['a2'] == j and x['date_u'] <= t)
                          + sum(x['v'] for x in b.sg if x['s1'] == b.sys['ar'] and x['aux'] == j and x['ok'] and x['date_u'] <= t))
                B.append(xr(bv) if it['name'] else 0.0)
                K.append(xr(kv) if it['name'] else 0.0)
            cum = []
            for m in range(13):
                if it['cur'] != 2 or self.e(m) < b.open or self.rates[m] == 0:
                    cum.append(0.0)
                else:
                    cum.append(xr(xr(B[m] * self.rates[m]) - K[m]))
            adj = [None] + [xr(cum[m] - cum[m - 1]) for m in MONTHS]
            it.update(B=B, K=K, cum=cum, adj=adj)
            M_ = self.Mo
            it['pre'] = cum[0]
            it['adjM'] = adj[M_]
            it['mdr'] = max(adj[M_], 0.0)
            it['mcr'] = max(-adj[M_], 0.0)
            it['ydr'] = sum(adj[m] for m in MONTHS if m <= M_ and adj[m] > 0)
            it['ycr'] = -sum(adj[m] for m in MONTHS if m <= M_ and adj[m] < 0)
            it['bM'] = B[M_]
            it['kM'] = xr(K[M_] + cum[M_])
            it['kpre'] = xr(K[M_] + cum[M_ - 1])
            it['b0'] = B[0]
            it['k0'] = xr(K[0] + cum[0])
            it['rM'] = self.rates[M_] if it['cur'] == 2 else 1
        self.hx = items
        tot = {m: xr(sum(it['adj'][m] for it in items)) for m in MONTHS}
        totpre = xr(sum(it['cum'][0] for it in items))
        self.fxr = {m: -tot[m] for m in MONTHS}
        self.fxr_pre = -totpre
        am = self.fxr[self.Mo]
        self.hxf = {'pre': self.fxr_pre, 'mdr': max(am, 0.0), 'mcr': max(-am, 0.0),
                    'ydr': sum(self.fxr[m] for m in MONTHS if m <= self.Mo and self.fxr[m] > 0),
                    'ycr': -sum(self.fxr[m] for m in MONTHS if m <= self.Mo and self.fxr[m] < 0)}
        for m in MONTHS:
            self.hxf[f'm{m}'] = self.fxr[m]
        self.hx_nfx = sum(1 for it in items if abs(it['adjM']) >= 0.005)

    def hx_item(self, typ, j):
        for it in self.hx:
            if it['typ'] == typ and it['i'] == j:
                return it
        return None

    def hx_p(self, it, p):
        if p == 'pre':
            return it['pre']
        if p in ('mdr', 'mcr', 'ydr', 'ycr'):
            return it[p]
        return it['adj'][int(p[1:])]

    # ------------------------------------------------------------------ 余额底稿
    def _yd(self):
        b = self.b
        S = b.sys
        rows = []
        hx_subj = {S['cash'], S['bank'], S['private'], S['ar']}
        qc_sum = {}
        for q in b.qc:
            if q['ok']:
                qc_sum[q['s']] = qc_sum.get(q['s'], 0.0) + q['net']
        acc_open = sum(a['open_c'] for a in b.acc if a['name'])
        arc = sum(p['open_arc'] for p in b.parties if p['name'])
        oap = sum(p['open_ap'] for p in b.parties)
        oadv = sum(p['open_adv'] for p in b.parties)
        qc_all = sum(q['net'] for q in b.qc if q['ok'])
        by_s = {}
        for ln in self.lines:
            by_s.setdefault(ln['s'], []).append(ln)
        for x in b.km:
            i = x['i']
            r = dict(typ=1, i=i, ok=x['ok'], name=x['full'] if x['ok'] else '', code=x['code'] if x['ok'] else '', glc=x['glc'] if x['ok'] else 0,
                     item=x['item_i'] if x['ok'] else 0, cls=x['cls'] if x['ok'] else 0, frt=x['fr'] if x['ok'] else 0, s=i,
                     det=1 if x['ok'] and x['det'] else 0, dname=x['det'] if x['ok'] else '', gln=x['gl'] if x['ok'] else '',
                     dirn=x['dirn'] if x['ok'] else '', key=x['key'])
            op = qc_sum.get(i, 0.0)
            if x['key'] in ('cash', 'bank', 'private'):
                op += sum(a['open_c'] for a in b.acc if a['name'] and a['s'] == i)
            elif x['key'] == 'ar':
                op += arc
            elif x['key'] == 'ap':
                op -= oap
            elif x['key'] == 'adv':
                op += oadv
            elif x['key'] == 're':
                op -= (acc_open + arc - oap + oadv + qc_all)
            r['open'] = xr(op) if x['ok'] else 0.0
            for p in PERIODS:
                v = sum(self.per(ln['ym'], ln['v'], p) for ln in by_s.get(i, []))
                if i in hx_subj:
                    v += sum(self.hx_p(it, p) for it in self.hx if it['s'] == i)
                if x['key'] == 'fx':
                    v += self.hxf[p]
                r[p] = xr(v) if x['ok'] else 0.0
            rows.append(r)
        pre_pl = sum(r['pre'] for r in rows if r['cls'] >= 4)
        for r in rows:
            if r['key'] == 're':
                r['y0'] = xr(r['open'] + r['pre'] + pre_pl)
            else:
                r['y0'] = 0.0 if r['cls'] >= 4 else xr(r['open'] + r['pre'])
        self.yd1 = rows
        # fund accounts, customers (应收), suppliers (应付)
        self.yd2, self.yd3, self.yd4 = [], [], []
        for a in b.acc:
            j = a['j']
            r = dict(typ=2, i=j, ok=1 if a['name'] else 0, name=a['name'], s=a['s'], open=a['open_c'] if a['name'] else 0.0)
            ls = [ln for ln in self.lines if ln['src'] == 'zj' and ln['acc'] == j and ln['slot'] in (1, 2)]
            it = self.hx_item(1, j)
            for p in PERIODS:
                v = sum(self.per(ln['ym'], ln['v'], p) for ln in ls) + (self.hx_p(it, p) if it else 0.0)
                r[p] = xr(v) if r['ok'] else 0.0
            self.yd2.append(r)
        for j in range(1, N_WL + 1):
            p_ = b.party(j)
            cus = p_ is not None and p_['kind_i'] == PK['客户'] and p_['name'] != ''
            sup = p_ is not None and p_['kind_i'] > 0 and p_['kind_i'] != PK['客户'] and p_['name'] != ''
            r3 = dict(typ=3, i=j, ok=1 if cus else 0, name=p_['name'] if cus else '', s=S['ar'], open=p_['open_arc'] if cus else 0.0)
            r4 = dict(typ=4, i=j, ok=1 if sup else 0, name=p_['name'] if sup else '', s=S['ap'], open=-p_['open_ap'] if sup else 0.0)
            l3 = [ln for ln in by_s.get(S['ar'], []) if ln['party'] == j]
            l4 = [ln for ln in by_s.get(S['ap'], []) if ln['party'] == j]
            it = self.hx_item(2, j) if cus else None
            for p in PERIODS:
                r3[p] = xr(sum(self.per(ln['ym'], ln['v'], p) for ln in l3) + (self.hx_p(it, p) if it else 0.0)) if cus else 0.0
                r4[p] = xr(sum(self.per(ln['ym'], ln['v'], p) for ln in l4)) if sup else 0.0
            self.yd3.append(r3)
            self.yd4.append(r4)
        for r in self.yd2 + self.yd3 + self.yd4:
            r['y0'] = xr(r['open'] + r['pre'])
            km = b.subj(r['s']) if r['s'] else None
            r.update(code=km['code'] if km else '', glc=km['glc'] if km else 0, item=km['item_i'] if km else 0,
                     cls=km['cls'] if km else 0, dirn=km['dirn'] if km else '')
        for r in self.yd1 + self.yd2 + self.yd3 + self.yd4:
            r['mq'] = xr(sum(r[f'm{m}'] for m in MONTHS if m < self.Mo))
            r['bm'] = xr(r['y0'] + r['mq'])
            r['be'] = xr(r['bm'] + r['mdr'] - r['mcr'])
            prev = r['y0']
            for m in MONTHS:
                prev = xr(prev + r[f'm{m}'])
                r[f'e{m}'] = prev
            r['mnet'] = xr(r['mdr'] - r['mcr'])
            r['ynet'] = xr(r['ydr'] - r['ycr'])
            r['nz'] = 1 if any(abs(r[k]) >= 0.005 for k in ('bm', 'mdr', 'mcr', 'ydr', 'ycr', 'be', 'y0')) else 0
        self.yd_all = self.yd1 + self.yd2 + self.yd3 + self.yd4

    def yd_key(self, key):
        return self.yd1[self.b.sys[key] - 1]

    def ydsum(self, col, item_name, cond=None):
        it = ITEM_I[item_name]
        return sum(r[col] for r in self.yd1 if r['item'] == it and (cond is None or cond(r[col])))

    # ------------------------------------------------------------------ 利润表
    PL_LINES = [(1, 'rev', ['营业收入']), (2, 'exp', ['营业成本']), (3, 'exp', ['税金及附加']), (4, 'exp', ['销售费用']), (5, 'frt', None),
                (6, 'exp', ['管理费用']), (7, 'exp', ['财务费用']), (8, 'fx', None), (9, 'rev', ['其他收益']), (10, '1-2-3-4-6-7+9', None),
                (11, 'rev', ['营业外收入']), (12, 'exp', ['营业外支出']), (13, '10+11-12', None), (14, 'exp', ['所得税费用']),
                (15, '13-14', None)]

    def pl(self):
        cols = [('C', 'mnet'), ('D', 'ynet')] + [(chr(ord('E') + m - 1), f'm{m}') for m in MONTHS]
        out = {}
        for c_, k in cols:
            v = {}
            for no, kind, items in self.PL_LINES:
                if kind in ('rev', 'exp'):
                    s = sum(self.ydsum(k, it) for it in items)
                    val = -s if kind == 'rev' else s
                elif kind == 'frt':
                    val = sum(r[k] for r in self.yd1 if r['frt'] == 1)
                elif kind == 'fx':
                    val = self.yd_key('fx')[k]
                else:
                    val = None
                if val is not None:
                    if c_ not in ('C', 'D') and not self.live(int(k[1:])):
                        val = 0.0
                    v[no] = xr(val)
            v[10] = xr(v[1] - v[2] - v[3] - v[4] - v[6] - v[7] + v[9])
            v[13] = xr(v[10] + v[11] - v[12])
            v[15] = xr(v[13] - v[14])
            out[c_] = v
        return out

    # ------------------------------------------------------------------ 资产负债表
    def bs(self):
        b = self.b
        S = b.sys
        cols = [('C', 'be'), ('D', 'y0')] + [(chr(ord('E') + m - 1), f'e{m}') for m in MONTHS]
        out = {}
        for c_, k in cols:
            if c_ not in ('C', 'D') and not self.live(int(k[1:])):
                out[c_] = None
                continue
            pc = self.yd_key('private')[k]
            t2p = [r[k] for r in self.yd2 if r['s'] == S['private']]

            def pool(sign):
                if sign > 0:
                    v = (self.ydsum(k, '其他应收款', lambda x: x > 0) + self.ydsum(k, '其他应付款', lambda x: x > 0) - max(pc, 0) +
                         sum(x for x in t2p if x > 0) + max(pc - sum(t2p), 0))
                    return v
                v = (self.ydsum(k, '其他应收款', lambda x: x < 0) + self.ydsum(k, '其他应付款', lambda x: x < 0) - min(pc, 0) +
                     sum(x for x in t2p if x < 0) + min(pc - sum(t2p), 0))
                return -v
            t3 = [r[k] for r in self.yd3]
            t4 = [r[k] for r in self.yd4]
            L = {}
            L[1] = self.ydsum(k, '货币资金')
            L[2] = self.ydsum(k, '应收账款') - sum(t3) + sum(x for x in t3 if x > 0)
            L[3] = self.ydsum(k, '预付账款') + sum(x for x in t4 if x > 0)
            L[4] = pool(1)
            L[5] = self.ydsum(k, '存货')
            L[7] = self.ydsum(k, '固定资产原价')
            L[8] = -self.ydsum(k, '累计折旧')
            L[10] = self.ydsum(k, '其他非流动资产')
            L[13] = -self.ydsum(k, '短期借款')
            L[14] = -(self.ydsum(k, '应付账款') - sum(t4) + sum(x for x in t4 if x < 0))
            L[15] = -(self.ydsum(k, '预收账款') + sum(x for x in t3 if x < 0))
            L[16] = -self.ydsum(k, '应付职工薪酬')
            L[17] = -self.ydsum(k, '应交税费')
            L[18] = pool(-1)
            L[20] = -self.ydsum(k, '长期借款')
            L[23] = -self.ydsum(k, '实收资本')
            L[24] = -self.ydsum(k, '资本公积')
            L[25] = -self.ydsum(k, '盈余公积')
            extra = sum(r[k] for r in self.yd1 if r['cls'] >= 4) if k != 'y0' else 0.0
            L[26] = -(self.ydsum(k, '未分配利润') + extra)
            L = {n: xr(v) for n, v in L.items()}
            L[6] = xr(L[1] + L[2] + L[3] + L[4] + L[5])
            L[9] = xr(L[7] - L[8])
            L[11] = xr(L[9] + L[10])
            L[12] = xr(L[6] + L[11])
            L[19] = xr(L[13] + L[14] + L[15] + L[16] + L[17] + L[18])
            L[22] = xr(L[19] + L[20])
            L[27] = xr(L[23] + L[24] + L[25] + L[26])
            L[28] = xr(L[22] + L[27])
            L['check'] = xr(L[12] - L[28])
            L['pending'] = self.yd_key('pending')[k]
            out[c_] = L
        return out

    # ------------------------------------------------------------------ 科目余额表
    def kb(self):
        """rows in order: (code, name, dirn, bold, [D..K values])"""
        rows = self.yd_all
        keys = []
        for r in self.yd1:
            r['show'] = 1 if r['ok'] and r['det'] == 1 and r['nz'] == 1 else 0
        first_glc = {}
        for r in self.yd1:
            if r['ok'] and r['glc'] and r['glc'] not in first_glc:
                first_glc[r['glc']] = r
        for glc, r in first_glc.items():
            if any(x['nz'] for x in self.yd1 if x['glc'] == glc):
                keys.append((glc * 10000000, 'g', r))
        for r in self.yd1:
            if r['show']:
                keys.append((self.b.km[r['i'] - 1]['glc'] * 10000000 + self._mid(r['i']) * 1000 + r['i'], 'd', r))
        for r in self.yd2 + self.yd3 + self.yd4:
            if r['ok'] and r['nz'] and r['s']:
                sk = self.b.km[r['s'] - 1]['glc'] * 10000000 + self._mid(r['s']) * 1000 + r['s']
                keys.append((sk + r['i'] / 1000, 'd', r))
        keys.sort(key=lambda x: x[0])
        out = []
        for kv, kind, r in keys:
            if kind == 'g':
                grp = [x for x in self.yd1 if x['glc'] == r['glc']]
                vals = {k: sum(x[k] for x in grp) for k in ('bm', 'mdr', 'mcr', 'ydr', 'ycr', 'be')}
                code, name = str(r['glc']), r['gln']
            else:
                vals = {k: r[k] for k in ('bm', 'mdr', 'mcr', 'ydr', 'ycr', 'be')}
                code = r['code']
                name = ('　　' + r['dname']) if r['typ'] == 1 else ('　　　' + r['name'])
            v8 = [max(vals['bm'], 0), max(-vals['bm'], 0), vals['mdr'], vals['mcr'], vals['ydr'], vals['ycr'], max(vals['be'], 0),
                  max(-vals['be'], 0)]
            out.append((code, name, r['dirn'], kind == 'g', [xr(v) for v in v8]))
        return out

    def _mid(self, i):
        code = self.b.km[i - 1]['code']
        try:
            return int(code[4:8])
        except ValueError:
            return 0

    # ------------------------------------------------------------------ 费用明细
    def fy(self):
        its = {ITEM_I[n] for n in FY_ITEMS}
        rows = [r for r in self.yd1 if r['ok'] and r['item'] in its and sum(abs(r[f'm{m}']) for m in MONTHS) >= 0.005]
        out = []
        for r in rows:
            out.append([r['name'], self.b.km[r['i'] - 1]['item'], r['mnet'], r['ynet']] +
                       [r[f'm{m}'] if self.live(m) else '' for m in MONTHS])
        tots = []
        for n in FY_ITEMS:
            it = ITEM_I[n]
            g = [r for r in self.yd1 if r['item'] == it]
            tots.append([xr(sum(r['mnet'] for r in g)), xr(sum(r['ynet'] for r in g))] +
                        [xr(sum(r[f'm{m}'] for r in g)) if self.live(m) else '' for m in MONTHS])
        tots.append([xr(sum(t[0] for t in tots)), xr(sum(t[1] for t in tots))] +
                    [xr(sum(t[2 + m - 1] for t in tots)) if self.live(m) else '' for m in MONTHS])
        return out, tots

    # ------------------------------------------------------------------ 资金报表
    def zb(self):
        b = self.b
        out = []
        for a in b.acc:
            j = a['j']
            if not a['name']:
                out.append(None)
                continue
            it = self.hx_item(1, j)
            zs = b.zj
            ytd = lambda x: self.c_y0 <= x['ym'] <= self.c_ym
            mon = lambda x: x['ym'] == self.c_ym
            flow = lambda pos, f: (sum(x['oa'] for x in zs if x['acct_i'] == j and f(x) and ((x['oa'] > 0) if pos else (x['oa'] < 0))) +
                                   sum(x['ob'] for x in zs if x['peer_i'] == j and f(x) and ((x['ob'] > 0) if pos else (x['ob'] < 0))))
            row = dict(name=a['name'], cur='美元' if it['cur'] == 2 else '人民币', type=['公户', '私户', '现金'][max(1, a['type_i']) - 1],
                       b0=it['b0'], inc=xr(flow(True, ytd)), out=-xr(flow(False, ytd)), minc=xr(flow(True, mon)), mout=-xr(flow(False, mon)),
                       bM=it['bM'], rM=it['rM'] if it['cur'] == 2 else '', kM=it['kM'],
                       tr=xr(sum(x['ob'] for x in zs if x['peer_i'] == j and ytd(x)) +
                             sum(x['oa'] for x in zs if x['acct_i'] == j and x['kind'] == 1 and ytd(x))),
                       B=[it['B'][m] if self.live(m) else '' for m in MONTHS])
            out.append(row)
        return out

    # ------------------------------------------------------------------ 往来、报关单、批次、内销合同
    def business(self):
        if hasattr(self, 'bg'):
            return
        b = self.b
        me, y0d, Y = self.me, self.y0d, self.Y
        S = b.sys
        # ---- suppliers' pools (1 = 月末日, 2 = 付款日前一天) and customers' pools
        self.wd = {}
        for j in range(1, N_WL + 1):
            p = b.party(j)
            w = dict(i=j, name=p['name'] if p else '', kind=p['kind_i'] if p else 0)
            w['oar'] = p['open_ar'] if p and p['name'] else 0.0
            w['oarc'] = p['open_arc'] if p and p['name'] else 0.0
            w['oap'] = p['open_ap'] if p and p['name'] else 0.0
            w['oni'] = p['open_ni'] if p and p['name'] else 0.0
            w['oadv'] = p['open_adv'] if p and p['name'] else 0.0
            cus = w['kind'] == PK['客户']
            sup = w['kind'] > 0 and not cus
            w['cus'], w['sup'] = cus, sup
            if cus:
                rtot = sum(x['rusd'] for x in b.zj if x['party_i'] == j and x['date_u'] <= me)
                rsp = (sum(x['rspec'] for x in b.zj if x['party_i'] == j and x['date_u'] <= me) +
                       sum(x['usd'] for x in b.fp if x['cus'] == j and x['date_u'] <= me))
                dnc = sum(x['cusd_u'] for x in b.kk if x['cus_i'] == j and x['did'] == 0 and x['ok'] and x['date_u'] <= me)
                w['pool'] = xr(rtot - rsp + dnc - w['oar'])
            else:
                w['pool'] = xr(0 - w['oar'])
            for t, T in ((1, me), (2, self.payday1)):
                if sup:
                    ptot = sum(x['pay'] for x in b.zj if x['party_i'] == j and x['date_u'] <= T)
                    psp = sum(x['pay'] for x in b.zj if x['party_i'] == j and x['bkey'] > 0 and x['date_u'] <= T)
                    dnb = sum(x['v3'] for x in b.kk if x['sup_i'] == j and x['mode_i'] == 1 and x['bkey'] == 0 and x['ok'] and x['date_u'] <= T)
                    itot = sum(x['amt_u'] for x in b.fj if x['sup_i'] == j and x['ok'] and x['date_u'] <= T)
                    isp = sum(x['amt_u'] for x in b.fj if x['sup_i'] == j and x['ok'] and x['bkey'] > 0 and x['date_u'] <= T)
                    sgp = sum(x['v'] for x in b.sg if x['s1'] == S['ap'] and x['aux'] == j and x['ok'] and x['date_u'] <= T)
                else:
                    ptot = psp = dnb = itot = isp = sgp = 0.0
                w[f'ptot{t}'], w[f'itot{t}'], w[f'sgp{t}'] = ptot, itot, sgp
                w[f'pool{t}'] = xr(ptot - psp + dnb + sgp - w['oap'])
                w[f'ipool{t}'] = xr(itot - isp + dnb + sgp - w['oni'])
            self.wd[j] = w
        # ---- 对账底稿: 付货款 not tied to a batch, 收货款 not tied to a declaration — running totals by date (最近付款日、最近收汇日)
        fpz = {}
        for x in b.fp:
            fpz[x['zrow']] = fpz.get(x['zrow'], 0.0) + x['usd']
        for z in b.zj:
            i = z.i
            pv = z['pay'] if (z['kind'] == 2 and z['ctype'] == CT['付货款'] and z['bkey'] == 0 and z['party_i'] > 0) else 0.0
            z['_pv'], z['_pp'] = pv, (z['party_i'] if pv != 0 else 0)
            z['_pk'] = z['date_u'] * 100000 + i if z['_pp'] else 0
            ru = (xr(z['rusd'] - z['rspec'] - fpz.get(i, 0.0)) if (z['kind'] == 2 and z['ctype'] == CT['收货款'] and z['party_i'] > 0)
                  else 0.0)
            z['_ru'], z['_rp'] = ru, (z['party_i'] if ru != 0 else 0)
            z['_rk'] = z['date_u'] * 100000 + i if z['_rp'] else 0
        for z in b.zj:
            d_ = z['date_u']
            j = z['_pp']
            z['_pcu'] = xr(sum(y['_pv'] for y in b.zj if y['_pp'] == j and y['_pk'] <= z['_pk'])
                           + sum(k['v3'] for k in b.kk if k['sup_i'] == j and k['mode_i'] == 1 and k['bkey'] == 0 and k['ok'] and k['date_u'] <= d_)
                           + sum(g['v'] for g in b.sg if g['s1'] == S['ap'] and g['aux'] == j and g['ok'] and g['date_u'] <= d_)
                           - self.wd[j]['oap']) if j else 0.0
            j = z['_rp']
            z['_rcu'] = xr(sum(y['_ru'] for y in b.zj if y['_rp'] == j and y['_rk'] <= z['_rk'])
                           + sum(k['cusd_u'] for k in b.kk if k['cus_i'] == j and k['did'] == 0 and k['ok'] and k['date_u'] <= d_)
                           - self.wd[j]['oar']) if j else 0.0
        # ---- 报关单底稿 (first the 期间费用 and 出口美元 per month)
        heads = [r for r in b.ck if r['dok']]
        heads.sort(key=lambda r: r['dseq'])
        mexp_m, musd_m = {}, {}
        for m in MONTHS:
            k = f'm{m}'
            v = (self.ydsum(k, '税金及附加') + self.ydsum(k, '管理费用') + self.ydsum(k, '财务费用') +
                 sum(r[k] for r in self.yd1 if r['item'] == ITEM_I['销售费用'] and r['frt'] == 0) - self.yd_key('cusexp')[k])
            mexp_m[m] = xr(v)
        bg = []
        for h in heads:
            p = h.i
            g = dict(p=p, cno=tr(h['cno']), dno=h['e_dno'], load=h['e_load'], post=h['post_u'], ok=h['dp'],
                     ym=h['ym'] if h['dp'] else 0, cus=h['cus_i'], cname=tr(h['cus']), rate=h['rate_u'])
            lines = [x for x in b.ck if x['did'] == p and x['ok']]
            g['dq'] = sum(N(x.t.get('qty')) for x in lines)
            g['da'] = xr(sum(N(x['amt']) for x in lines))
            g['aq'], g['au'] = h['dqty'], h['dusd']
            ok = g['ok'] == 1
            g['rev'] = h['drev'] if ok else 0.0
            g['cost'] = h['dcost'] if ok else 0.0
            g['rbk'] = xr(sum(x['rr'] for x in b.kk if x['did'] == p))
            g['reb'] = xr(h['dreb'] - g['rbk'])
            g['dw'] = h['dw'] if ok else 0.0
            g['boxid'] = h['boxid'] if 'boxid' in h else 0
            bg.append(g)
        for g in bg:
            g['boxid'] = next((x.i for x in b.ck if x['e_box'] and x['e_box'] == b.ck[g['p'] - 1]['e_box']), 0) \
                if b.ck[g['p'] - 1]['e_box'] else 0
        for m in MONTHS:
            musd_m[m] = xr(sum(g['au'] for g in bg if g['ym'] == self.c_y0 + m - 1))
        for g in bg:
            p, ok = g['p'], g['ok'] == 1
            if not ok:
                for k in ('fdir', 'fbox', 'fday', 'fmon', 'adv', 'kded', 'kfee', 'kusd', 'sd1', 'sd2', 'sded', 'adj'):
                    g[k] = 0.0
            else:
                g['fdir'] = xr(sum(x['frt'] for x in b.zj if x['fmode'] == 1 and x['did'] == p) + sum(x['cny'] for x in b.fp if x['did'] == p))
                g['fbox'] = xr(g['dw'] * sum(x['frate'] for x in b.zj if x['fmode'] == 2 and x['boxid'] == g['boxid'])) if g['boxid'] else 0.0
                g['fday'] = xr(g['dw'] * sum(x['frate'] for x in b.zj if x['fmode'] == 3 and x['load_u'] == g['load']))
                g['fmon'] = xr(g['dw'] * sum(x['frate'] for x in b.zj if x['fmode'] == 4 and x['fym'] == g['ym']))
                g['adv'] = xr(sum(x['adv'] for x in b.ck if x['did'] == p))
                g['kded'] = xr(sum(x['v1'] for x in b.kk if x['did'] == p and x['s1'] == S['rev']))
                g['kfee'] = xr(sum(x['v1'] for x in b.kk if x['did'] == p and x['s1'] == S['cusexp']))
                g['kusd'] = xr(sum(x['cusd_u'] for x in b.kk if x['did'] == p and x['ok']))
                g['sd1'] = xr(sum(x['v3'] for x in b.kk if x['did'] == p and x['mode_i'] == 1))
                g['sd2'] = xr(sum(x['v3'] for x in b.kk if x['did'] == p and x['mode_i'] > 1))
                g['sded'] = xr(g['sd1'] + g['sd2'])
                g['adj'] = xr(sum(x['pl'] for x in b.sg if x['did'] == p))
            g['fa'] = xr(g['fdir'] + g['fbox'] + g['fday'])
            g['fm'] = g['fmon']
            g['gp'] = xr(g['rev'] - g['kded'] - g['kfee'] - g['cost'] + g['sded'] - g['fa'] - g['fm'] + g['adv'] + g['adj']) if ok else 0.0
            g['cp'] = xr(g['gp'] + g['reb']) if ok else 0.0
            if not ok or date_of(g['post']).year != Y:
                g['mexp'] = 0.0
            else:
                mm = date_of(g['post']).month
                g['mexp'] = 0.0 if musd_m[mm] == 0 else xr(mexp_m[mm] * g['au'] / musd_m[mm])
            g['np'] = xr(g['cp'] - g['mexp'])
            g['mg'] = g['cp'] / g['rev'] if g['rev'] else 0.0
            live = ok and g['post'] <= me
            g['ar'] = xr(g['au'] - sum(x['cusd_u'] for x in b.kk if x['did'] == p and x['ok'] and x['date_u'] <= me)) if live else 0.0
            g['spec'] = xr(sum(x['rspec'] for x in b.zj if x['did'] == p and x['date_u'] <= me) +
                           sum(x['usd'] for x in b.fp if x['did'] == p and x['date_u'] <= me)) if live else 0.0
            g['need'] = xr(max(0.0, g['ar'] - g['spec']))
            g['sk'] = g['post'] * 10000 + p if ok else 0
            g['days'] = me - g['post'] if live else 0
            g['dif'] = xr(g['da'] - g['au'])
        for g in bg:
            if g['need'] == 0:
                g['cumb'], g['fifo'] = 0.0, 0.0
            else:
                g['cumb'] = sum(x['need'] for x in bg if x['cus'] == g['cus'] and x['sk'] < g['sk'])
                g['fifo'] = xr(max(0.0, min(g['need'], self.wd[g['cus']]['pool'] - g['cumb'])))
            g['recv'] = xr(g['spec'] + g['fifo'])
            g['left'] = xr(g['ar'] - g['recv'])
            p = g['p']
            if g['ok'] and g['post'] <= me:
                ds = ([x['date_u'] for x in b.zj if x['did'] == p and x['rspec'] > 0 and x['date_u'] <= me] +
                      [x['date_u'] for x in b.fp if x['did'] == p and x['usd'] > 0 and x['date_u'] <= me])
                pool_d = 0
                if g['fifo'] > 0:
                    th = g['cumb'] + g['fifo'] - 0.005
                    cand = [z['date_u'] for z in b.zj if z['_ru'] > 0 and z['_rp'] == g['cus'] and z['_rcu'] >= th and z['date_u'] <= me]
                    pool_d = min(cand) if cand else 0
                g['lastr'] = max(ds + [pool_d, 0])
            else:
                g['lastr'] = 0
            g['yl'] = 1 if g['ok'] and date_of(g['post']).year == Y and g['post'] <= me else 0
            g['al'] = 1 if g['ok'] and g['post'] <= me and (date_of(g['post']).year == Y or abs(g['left']) >= 0.005) else 0
            g['alf'] = 1 if g['al'] and self.ys_c in (0, g['cus']) else 0
        self.bg = bg
        self.mexp_m, self.musd_m = mexp_m, musd_m
        # ---- 批次底稿
        firsts = sorted([r for r in b.ck if r['bfirst']], key=lambda r: r['bseq'])
        pc = []
        for r in firsts:
            bk = r['bkey']
            c = dict(bkey=bk, sup=bk // 10000000, bcode=bk % 10000000)
            c['sname'] = b.party(c['sup'])['name']
            c['label'] = batch_text(c['bcode'])
            c['from'], c['to'], c['due'] = batch_from(c['bcode']), batch_to(c['bcode']), batch_due(c['bcode'])
            c['qty'] = sum(x['iqty_u'] for x in b.ck if x['bkey'] == bk)
            c['bym'] = c['bcode'] // 10
            pc.append(c)
        for t, T in ((1, me), (2, self.payday1)):
            for c in pc:
                live = t == 1 or c['due'] <= self.payday
                bk = c['bkey']
                if live:
                    c[f'ap{t}'] = xr(sum(x['bamt_u'] for x in b.ck if x['bkey'] == bk and x['post_u'] <= T) -
                                     sum(x['v3'] for x in b.kk if x['bkey'] == bk and x['date_u'] <= T))
                    c[f'sp{t}'] = xr(sum(x['pay'] for x in b.zj if x['bkey'] == bk and x['date_u'] <= T))
                    c[f'iap{t}'] = c[f'ap{t}']
                    c[f'isp{t}'] = xr(sum(x['amt_u'] for x in b.fj if x['bkey'] == bk and x['ok'] and x['date_u'] <= T))
                else:
                    c[f'ap{t}'] = c[f'sp{t}'] = c[f'iap{t}'] = c[f'isp{t}'] = 0.0
                c[f'need{t}'] = xr(max(0.0, c[f'ap{t}'] - c[f'sp{t}']))
                c[f'ineed{t}'] = xr(max(0.0, c[f'iap{t}'] - c[f'isp{t}']))
            for c in pc:
                w = self.wd[c['sup']]
                if c[f'need{t}'] == 0:
                    c[f'fifo{t}'] = 0.0
                    c[f'cumb{t}'] = 0.0
                else:
                    cumb = sum(x[f'need{t}'] for x in pc if x['sup'] == c['sup'] and x['bcode'] < c['bcode'])
                    c[f'cumb{t}'] = cumb
                    c[f'fifo{t}'] = xr(max(0.0, min(c[f'need{t}'], w[f'pool{t}'] - cumb)))
                if c[f'ineed{t}'] == 0:
                    c[f'ififo{t}'] = 0.0
                else:
                    icumb = sum(x[f'ineed{t}'] for x in pc if x['sup'] == c['sup'] and x['bcode'] < c['bcode'])
                    c[f'ififo{t}'] = xr(max(0.0, min(c[f'ineed{t}'], w[f'ipool{t}'] - icumb)))
                c[f'paid{t}'] = xr(c[f'sp{t}'] + c[f'fifo{t}'])
                c[f'left{t}'] = xr(c[f'ap{t}'] - c[f'paid{t}'])
                c[f'inv{t}'] = xr(c[f'isp{t}'] + c[f'ififo{t}'])
                c[f'owe{t}'] = xr(c[f'iap{t}'] - c[f'inv{t}'])
        g_ = self.b.grace
        for c in pc:
            due = c['due']
            c['payd'] = xr(sum(x['pay'] for x in b.zj if x['bkey'] == c['bkey'] and x['date_u'] == self.payday)) if due <= self.payday else 0.0
            c['can'] = xr(max(0.0, min(c['left2'], c['inv2'] - c['paid2'])))
            l1 = c['left1']
            c['st'] = ('多付' if l1 < -0.005 else '已付清' if l1 <= 0.005 else '逾期' if due < me else '待付' if due <= me + g_ else '未到期')
            c['od'] = me - due if l1 > 0.005 and due < me else 0
            c['ist'] = '已收齐' if c['owe1'] <= 0.005 else ('没收票' if c['inv1'] <= 0.005 else '欠票')
            c['l1'] = 1 if ((c['bcode'] // 1000 == Y or abs(c['left1']) >= 0.005 or abs(c['owe1']) >= 0.005) and c['from'] <= me) else 0
            c['l2'] = 1 if due <= self.payday and (c['left2'] > 0.005 or c['payd'] > 0.005) else 0
            c['pni1'] = xr(max(0.0, c['paid1'] - c['inv1']))
            ds = [x['date_u'] for x in b.zj if x['bkey'] == c['bkey'] and x['pay'] > 0 and x['date_u'] <= me]
            pool_d = 0
            if c['fifo1'] > 0:
                th = c['cumb1'] + c['fifo1'] - 0.005
                cand = [z['date_u'] for z in b.zj if z['_pv'] > 0 and z['_pp'] == c['sup'] and z['_pcu'] >= th and z['date_u'] <= me]
                pool_d = min(cand) if cand else 0
            c['lastp'] = max(ds + [pool_d, 0])
            c['l1f'] = 1 if c['l1'] and self.yg_s in (0, c['sup']) else 0
        self.pc = pc
        self.pc_by_bkey = {c['bkey']: c for c in pc}
        # ---- 内销底稿
        nx = []
        for r in sorted([r for r in b.ck if r['gseq']], key=lambda r: r['gseq']):
            n = dict(gid=r['gid'], did=r['did'], sup=r['sup_i'], sname=tr(r['sup']), sno=tr(r['sno']), sdate=r['sdate_u'])
            h = b.ck[r['did'] - 1]
            n['cno'] = tr(h['cno'])
            n['post'] = h['post_u']
            n['qty'] = sum(x['iqty_u'] for x in b.ck if x['gid'] == r['gid'])
            n['cost'] = r['gcost']
            n['bkey'] = max([x['bkey'] for x in b.ck if x['gid'] == r['gid']] or [0])
            n['label'] = batch_text(n['bkey'] % 10000000) if n['bkey'] else ''
            c = self.pc_by_bkey.get(n['bkey'])
            ded = sum(x['v3'] for x in b.kk if x['did'] == n['did'] and x['sup_i'] == n['sup'] and x['mode_i'] == 1 and x['ok'])
            dcs = sum(x['bamt_u'] for x in b.ck if x['did'] == n['did'] and x['sup_i'] == n['sup'])
            net = n['cost'] - (ded * n['cost'] / dcs if dcs else 0.0)
            n['left'] = xr(net * c['left1'] / c['ap1']) if c and n['cost'] != 0 and c['ap1'] != 0 else 0.0
            n['yl'] = 1 if ((date_of(n['post']).year == Y if n['post'] else False) or
                            (date_of(n['sdate']).year == Y if n['sdate'] else False)) and n['post'] <= me else 0
            nx.append(n)
        self.nx = nx
        for g in bg:
            g['apl'] = xr(sum(n['left'] for n in nx if n['did'] == g['p'])) if g['ok'] else 0.0
        # ---- 往来底稿: the year's numbers per party
        for j, w in self.wd.items():
            ytd = lambda d_: y0d <= d_ <= me
            if w['cus']:
                it = self.hx_item(2, j)
                w['y0b'] = it['b0'] if it else 0.0
                w['ship'] = sum(x['dusd'] for x in b.ck if x['cus_i'] == j and x['dp'] and ytd(x['post_u']))
                w['ded'] = sum(x['cusd_u'] for x in b.kk if x['cus_i'] == j and x['ok'] and ytd(x['date_u']))
                w['rec'] = sum(x['rusd'] for x in b.zj if x['party_i'] == j and ytd(x['date_u']))
                w['bM'] = it['bM'] if it else 0.0
                w['kM'] = it['kM'] if it else 0.0
                w['rM'] = it['rM'] if it else 0.0
                lft = lambda lo, hi: sum(g['left'] for g in bg if g['cus'] == j and lo <= g['post'] < hi)
                big = 10 ** 9
                w['a30'] = lft(me - 30, big)
                w['a60'] = lft(me - 60, me - 30)
                w['a90'] = lft(me - 90, me - 60)
                w['a90p'] = lft(-big, me - 90)
                w['adec'] = xr(w['a30'] + w['a60'] + w['a90'] + w['a90p'])
                w['aoth'] = xr(w['bM'] - w['adec'])
                w['lastr'] = max([x['date_u'] for x in b.zj if x['party_i'] == j and x['rusd'] > 0 and x['date_u'] <= me] or [0])
                w['lc'] = 1 if any(abs(w[k]) >= 0.005 for k in ('y0b', 'ship', 'rec', 'bM', 'ded')) else 0
                w['lcm'] = 1 if self.yr_c in (0, j) and any(g['cus'] == j and g['al'] for g in bg) else 0
            else:
                for k in ('y0b', 'ship', 'ded', 'rec', 'bM', 'kM', 'rM', 'a30', 'a60', 'a90', 'a90p', 'adec', 'aoth', 'lastr'):
                    w[k] = 0.0
                w['lc'] = w['lcm'] = 0
            w['lcf'] = 1 if w['lc'] and self.ys_c in (0, j) else 0
            w['lsm'] = 1 if w['sup'] and self.yy_s in (0, j) and any(c['sup'] == j and c['l1'] for c in pc) else 0
            if w['sup']:
                y4 = self.yd4[j - 1]
                w['y0'] = -y4['y0']
                w['buy'] = sum(x['bamt_u'] for x in b.ck if x['sup_i'] == j and x['pst'] and ytd(x['post_u']))
                w['sded'] = sum(x['v3'] for x in b.kk if x['sup_i'] == j and x['mode_i'] == 1 and x['ok'] and ytd(x['date_u']))
                w['pay'] = sum(x['pay'] for x in b.zj if x['party_i'] == j and ytd(x['date_u']))
                w['oth'] = -sum(x['v'] for x in b.sg if x['s1'] == S['ap'] and x['aux'] == j and x['ok'] and ytd(x['date_u']))
                w['be'] = -y4['be']
                w['noinv'] = xr(w['oni'] + sum(x['bamt_u'] for x in b.ck if x['sup_i'] == j and x['pst'] and x['post_u'] <= me)
                                - sum(x['v3'] for x in b.kk if x['sup_i'] == j and x['mode_i'] == 1 and x['ok'] and x['date_u'] <= me)
                                - w['sgp1'] - w['itot1'])
                w['pni'] = xr(max(0.0, w['ptot1'] - w['itot1'] - (w['oap'] - w['oni'])))
                w['lastp'] = max([x['date_u'] for x in b.zj if x['party_i'] == j and x['pay'] > 0 and x['date_u'] <= me] or [0])
                for m in MONTHS:
                    lo, hi = DATE(Y, m, 1), min(me, DATE(Y, m + 1, 1) - 1)
                    if m > self.Mo:
                        w[f'b{m}'] = w[f'p{m}'] = w[f'av{m}'] = w[f'rv{m}'] = 0.0
                        continue
                    w[f'b{m}'] = sum(x['bamt_u'] for x in b.ck if x['sup_i'] == j and x['pst'] and lo <= x['post_u'] <= hi)
                    w[f'p{m}'] = sum(x['pay'] for x in b.zj if x['party_i'] == j and lo <= x['date_u'] <= hi)
                    w[f'av{m}'] = sum(x['amt_u'] for x in b.dd if x['sup_i'] == j and x['ok'] and lo <= x['date_u'] <= hi)
                    w[f'rv{m}'] = self._recv(j, lambda d_: lo <= d_ <= hi)
                w['av0'] = xr(w['oadv'] + sum(x['amt_u'] for x in b.dd if x['sup_i'] == j and x['ok'] and x['date_u'] < y0d)
                              - self._recv(j, lambda d_: d_ < y0d))
                w['avy'] = sum(x['amt_u'] for x in b.dd if x['sup_i'] == j and x['ok'] and ytd(x['date_u']))
                w['rvy'] = self._recv(j, ytd)
                w['avb'] = xr(w['av0'] + w['avy'] - w['rvy'])
                w['ls'] = 1 if any(abs(w[k]) >= 0.005 for k in ('y0', 'buy', 'pay', 'be', 'sded', 'oth')) else 0
                w['la'] = 1 if any(abs(w[k]) >= 0.005 for k in ('av0', 'avy', 'rvy', 'avb')) else 0
                w['lf'] = 1 if any(abs(w[k]) >= 0.005 for k in ('itot1', 'noinv', 'ptot1')) else 0
            else:
                for k in ['y0', 'buy', 'sded', 'pay', 'oth', 'be', 'noinv', 'pni', 'lastp', 'av0', 'avy', 'rvy', 'avb'] + \
                        [f'{x}{m}' for x in ('b', 'p', 'av', 'rv') for m in MONTHS]:
                    w[k] = 0.0
                w['ls'] = w['la'] = w['lf'] = 0

    def _recv(self, j, f):
        return -sum(x['v2'] for x in self.b.zj if x['party_i'] == j and x['ctype'] == CT['收回代垫运费'] and x['kind'] == 2 and f(x['date_u']))

    # ------------------------------------------------------------------ selections of the list sheets
    def sel(self, sheet, ref):
        return self.cells.get(sheet, {}).get(ref)

    def gm(self):
        """供应商明细 selection: supplier index, d0, d1"""
        s = self.sel('供应商明细', 'B3')
        j = self.b.party_idx(s) if tr(s) else self.first_listed_supplier()
        d0 = self.sel('供应商明细', 'D3')
        d1 = self.sel('供应商明细', 'F3')
        return j, serial(d0) if isinstance(d0, dt.date) else self.qd, serial(d1) if isinstance(d1, dt.date) else self.me

    def first_listed_supplier(self):
        self.business()
        for j in sorted(self.wd):
            if self.wd[j]['ls']:
                return j
        return 0

    def gd(self):
        """供应商对账单 selection: supplier, batch code, d0, d1"""
        s = self.sel('供应商对账单', 'B3')
        j = self.b.party_idx(s) if tr(s) else self.first_listed_supplier()
        bt = batch_code(self.sel('供应商对账单', 'D3'))
        f3, h3 = self.sel('供应商对账单', 'F3'), self.sel('供应商对账单', 'H3')
        if bt > 0:
            bc = bt
        elif not isinstance(f3, dt.date) and not isinstance(h3, dt.date):
            bc = self.Y * 1000 + self.Mo * 10 + 2
        else:
            bc = 0
        if bc > 0:
            d0, d1 = batch_from(bc), batch_to(bc)
        else:
            d0 = serial(f3) if isinstance(f3, dt.date) else self.qd
            d1 = serial(h3) if isinstance(h3, dt.date) else self.me
        return j, bc, d0, d1


# ===================================================================================== comparison with the recalculated book
_LAYOUT = {}


def layout():
    if not _LAYOUT:
        import entryhy
        import reporthy
        import rbasehy
        wb = entryhy.build_entry()
        reporthy.build_report(wb, ext=False)
        _LAYOUT.update(rbasehy.ROWS)
    return _LAYOUT


def cv(ws, ref):
    v = ws[ref].value
    return '' if v is None else v


def check_report(ck, wb, book, view):
    V = View(book, view.get('cells'))
    V.business()
    R = layout()
    ck.label += f'（{V.Y}年{V.Mo}月）'
    _pl(ck, wb, V, R)
    _bs(ck, wb, V, R)
    _kb(ck, wb, V, R)
    _fy(ck, wb, V, R)
    _zb(ck, wb, V, R)
    import tview2hy as T2
    T2.check_lists(ck, wb, V, R)
    return V


def _pl(ck, wb, V, R):
    ws = wb['利润表']
    pl = V.pl()
    for no, row in R['pl'].items():
        for c_, vals in pl.items():
            ck.eq(f'利润表!{c_}{row}', cv(ws, f'{c_}{row}'), vals[no])
    # detail rows: the subjects of 税金及附加、销售费用、管理费用、财务费用 (without 汇兑损益) in 科目表 order
    grp_no = {'税金及附加': 3, '销售费用': 4, '管理费用': 6, '财务费用': 7}
    cols = [('C', 'mnet'), ('D', 'ynet')] + [(chr(ord('E') + m - 1), f'm{m}') for m in MONTHS]
    det = R['pl_det']
    for d in det:
        item, k, row, n = d['item'], d['k'], d['row'], d['n']
        subs = [r for r in V.yd1 if r['ok'] and r['item'] == ITEM_I[item] and not (item == '财务费用' and r['key'] == 'fx')]
        pre = '　其中：' if k == 1 and item != '财务费用' else '　　　　'
        other = d['last'] and len(subs) > n
        if other:
            lab = f'{pre}其他（{len(subs) - n + 1}个科目）'
        elif k <= len(subs):
            r = subs[k - 1]
            lab = pre + (r['dname'] if r['dname'] else r['name'])
        else:
            lab = ''
        ck.eq(f'利润表!A{row} 明细', cv(ws, f'A{row}'), lab)
        for c_, key in cols:
            if other:
                prev = sum(cv(ws, f'{c_}{x["row"]}') or 0 for x in det if x['item'] == item and x['k'] < k)
                exp = xr(pl[c_][grp_no[item]] - prev - (pl[c_][8] if item == '财务费用' else 0))
            elif k <= len(subs):
                v = subs[k - 1][key]
                if c_ not in ('C', 'D') and not V.live(int(key[1:])):
                    v = 0.0
                exp = xr(v)
            else:
                exp = ''
            ck.eq(f'利润表!{c_}{row} 明细 {lab}', cv(ws, f'{c_}{row}'), exp)
    # the details add up to their line
    for item, no in grp_no.items():
        rows_ = [x['row'] for x in det if x['item'] == item]
        for c_, _k in cols:
            tot = sum(cv(ws, f'{c_}{x}') or 0 for x in rows_) + (pl[c_][8] if item == '财务费用' else 0)
            ck.eq(f'利润表 {item} {c_} 明细合计＝那一行', xr(tot), pl[c_][no])


def _bs(ck, wb, V, R):
    ws = wb['资产负债表']
    bs = V.bs()
    for c_, L in bs.items():
        for no, row in R['bs'].items():
            ck.eq(f'资产负债表!{c_}{row}', cv(ws, f'{c_}{row}'), '' if L is None else L[no])
        ck.eq(f'资产负债表!{c_}{R["bs_check"]} 核对', cv(ws, f'{c_}{R["bs_check"]}'), '' if L is None else L['check'])
        ck.eq(f'资产负债表!{c_}{R["bs_pending"]} 待查', cv(ws, f'{c_}{R["bs_pending"]}'), '' if L is None else L['pending'])
        if L is not None:
            ck.eq(f'资产负债表 {c_} 核对＝0（模型）', L['check'], 0.0)


def _kb(ck, wb, V, R):
    ws = wb['科目余额表']
    rows = V.kb()
    k0 = R['kb']['k0']
    for n, (code, name, dirn, bold, vals) in enumerate(rows):
        r = k0 + n
        ck.eq(f'科目余额表!A{r} 代码', str(cv(ws, f'A{r}')), code)
        ck.eq(f'科目余额表!B{r} 名称', cv(ws, f'B{r}'), name)
        ck.eq(f'科目余额表!C{r} 方向', cv(ws, f'C{r}'), dirn)
        for c_, v in zip('DEFGHIJK', vals):
            ck.eq(f'科目余额表!{c_}{r} {name.strip()}', cv(ws, f'{c_}{r}'), v)
    ck.eq(f'科目余额表!A{k0 + len(rows)} (下一行空)', cv(ws, f'A{k0 + len(rows)}'), '')
    tot = [xr(sum(v[k] for _, _, _, b_, v in rows if b_)) for k in range(8)]
    for c_, v in zip('DEFGHIJK', tot):
        ck.eq(f'科目余额表!{c_}6 合计', cv(ws, f'{c_}6'), v)
    for c_ in 'DFHJ':
        ck.eq(f'科目余额表!{c_}7 借贷核对', cv(ws, f'{c_}7'), 0.0)


def _fy(ck, wb, V, R):
    ws = wb['费用明细']
    rows, tots = V.fy()
    top, t0 = R['fy']['top'], R['fy']['t0']
    cols = ['B', 'C', 'D', 'E'] + [chr(ord('F') + m - 1) for m in MONTHS]
    for n, vals in enumerate(rows):
        r = top + n
        ck.eq(f'费用明细!A{r}', cv(ws, f'A{r}'), n + 1)
        for c_, v in zip(cols, vals):
            ck.eq(f'费用明细!{c_}{r}', cv(ws, f'{c_}{r}'), v)
    ck.eq(f'费用明细!A{top + len(rows)} (下一行空)', cv(ws, f'A{top + len(rows)}'), '')
    for k, vals in enumerate(tots):
        r = t0 + k
        for c_, v in zip(cols[2:], vals):
            ck.eq(f'费用明细!{c_}{r} 合计', cv(ws, f'{c_}{r}'), v)


def _zb(ck, wb, V, R):
    ws = wb['资金报表']
    zb = R['zb']
    rows = V.zb()
    keys = ['name', 'cur', 'type', 'b0', 'inc', 'out', 'minc', 'mout', 'bM', 'rM', 'kM', 'tr']
    for n, row in enumerate(rows):
        r = zb['a0'] + n
        if row is None:
            ck.eq(f'资金报表!A{r} (空)', cv(ws, f'A{r}'), '')
            continue
        for c_, k in zip('ABCDEFGHIJKL', keys):
            ck.eq(f'资金报表!{c_}{r} {k}', cv(ws, f'{c_}{r}'), row[k])
        rr = zb['m0'] + 2 + n
        for m in MONTHS:
            c_ = chr(ord('C') + m - 1)
            ck.eq(f'资金报表!{c_}{rr} {row["name"]} {m}月末', cv(ws, f'{c_}{rr}'), row['B'][m - 1])
    for cur, rr in (('人民币', zb['cny']), ('美元', zb['usd'])):
        sel = [x for x in rows if x and x['cur'] == cur]
        for c_, k in zip('DEFGHIK', ['b0', 'inc', 'out', 'minc', 'mout', 'bM', 'kM']):
            ck.eq(f'资金报表!{c_}{rr} {cur}合计', cv(ws, f'{c_}{rr}'), xr(sum(x[k] for x in sel)))
    ck.eq(f'资金报表!K{zb["all"]} 全部', cv(ws, f'K{zb["all"]}'), xr(sum(x['kM'] for x in rows if x)))
