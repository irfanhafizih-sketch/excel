"""Independent model of the report book for one view (首页 年、起止月、公共费用; 客户对账单、供应商对账单 的选择): orders (国补 FIFO,
应收/预收/尾款), months, brand stock, shop × brand allocation, suppliers, accounts, assets — worked out from the entry model."""
import datetime as dt
from collections import defaultdict
from layout_wd import *
from tmodel_wd import EPOCH, xround, tr, text, N, isnum, match, mon as mon_of

NB, NS = N_BRAND, N_SHOP
N_DW = CAPS['dw']


def date_of(s):
    return EPOCH + dt.timedelta(days=int(s))


def sdate(y, m, d=1):
    """DATE(y, m, d) with month overflow (d = 0 is the last day of the month before), as a serial"""
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return (dt.date(y, m, 1) - EPOCH).days + d - 1


class View:
    def __init__(self, E, year=None, m1=None, m2=None, alloc=False, cust=None, c_from=None, c_to=None, unit=None, u_from=None,
                 u_to=None):
        self.E = E
        open_ = E.open
        self.open = open_
        o = date_of(open_)
        self.last = max(open_, E.last_date())
        ld = date_of(self.last)
        self.year = int(year) if year is not None else ld.year
        self.m1 = min(12, max(1, int(m1))) if m1 is not None else 1
        self.m2 = max(self.m1, min(12, max(1, int(m2))) if m2 is not None else (ld.month if self.year == ld.year else 12))
        self.alloc = 1 if alloc else 0
        self.y0 = (self.year - o.year) * 12 + 1 - o.month + 1
        self.s = max(1, self.y0 + self.m1 - 1)
        self.e = max(0, min(N_MON, self.y0 + self.m2 - 1))
        self.sp = max(0, min(N_MON, self.s - 1))
        self.b = max(0, min(N_MON, self.y0 - 1))
        self.ys = max(1, self.y0)
        self.d_from = max(open_, sdate(self.year, self.m1, 1))
        self.d_to = sdate(self.year, self.m2 + 1, 0)
        self.d_age = min(self.d_to, self.last)
        self.days = max(0, self.d_to - self.d_from + 1)
        self.cust_sel, self.c_from, self.c_to = cust, c_from, c_to
        self.unit_sel, self.u_from, self.u_to = unit, u_from, u_to
        self.ym = lambda i: self.y0 + i - 1
        self.run()

    # ------------------------------------------------------------ orders
    def order_rows(self):
        """per order: its lines (a: 销售订单 rows; b: 导入-订单 / 订单补充 / 导入-出库 rows)"""
        E = self.E
        if A:
            src = {}
            for i, r in enumerate(E.xs):
                if r['fk'] and r['fk'] not in src:
                    src[r['fk']] = i
            self.n_ord = max([r['oq'] for r in E.xs] + [0])
            return src
        src = {}
        for i, r in enumerate(E.do):
            if r['fk'] and r['fk'] not in src:
                src[r['fk']] = i
        self.src2 = {}
        for i, r in enumerate(E.bc):
            if r['oq'] > 0 and r['oq'] not in self.src2:
                self.src2[r['oq']] = i
        self.n_ord = max([r['oq'] for r in E.do] + [r['oq'] for r in E.bc] + [0])
        return src

    def run(self):
        E = self.E
        e, sp, b = self.e, self.sp, self.b
        src = self.order_rows()
        nmax = N_ORD
        od = []
        zj = E.zj
        fy = E.fy
        # zj per-row amounts used by orders
        for r in zj:
            ok = r['ok'] == 1 and r['sus'] == 0
            r['kr'] = r['net'] if ok and r['ct'] == T_KS else 0
            r['gr'] = r['net'] if ok and r['ct'] == T_GB and r['oq'] > 0 else 0
            r['gr0'] = r['net'] if ok and r['ct'] == T_GB and r['oq'] == 0 else 0
        pool = {'E': sum(r['gr0'] for r in zj if r['mi'] <= e), 'B': sum(r['gr0'] for r in zj if r['mi'] <= b)}
        self.pool = pool
        for k in range(1, nmax + 1):
            o = dict(k=k)
            if A:
                s = src.get(k)
                o['ex'] = 1 if s is not None else 0
                rows = [r for r in E.xs if r['oq'] == k]
                if o['ex']:
                    r0 = E.xs[s]
                    o['no'] = text(r0['no'])
                    o['cust'] = tr(r0['cust'])
                    o['sq'] = r0['sq']
                    o['du'] = r0['du']
                    o['b1'] = r0['bq']
                c = lambda key, t: sum(r[key] for r in rows if r['ms'] <= t)
                d = lambda key, t: sum(r[key] for r in rows if r['md'] <= t)
                if o['ex']:
                    o['cE'], o['gcE'], o['cB'], o['gcB'] = c('va', e), c('vg', e), c('va', b), c('vg', b)
                    o['pp'], o['pq'] = sum(r['vp'] for r in rows), sum(r['vq'] for r in rows)
                    o['dE'], o['dS'], o['dB'] = d('va', e), d('va', sp), d('va', b)
                    o['kE'], o['kS'] = d('vc', e), d('vc', sp)
                    o['gdE'], o['gdB'] = d('vg', e), d('vg', b)
                    o['lastd'] = max([r['ddu'] for r in rows if r['ok'] and r['md'] <= e] + [0])
                    o['nbr'] = sum(1 for r in rows if r['ok'] and r['bq'] != o['b1'])
            else:
                s = src.get(k)
                s2 = self.src2.get(k)
                newbc = s2 is not None and E.bc[s2]['inx'] == 0
                o['ex'] = 1 if (s is not None or newbc) else 0
                if o['ex']:
                    if s is not None:
                        r0 = E.do[s]
                        o['no'] = E.t(r0, 'no')
                        fb = E.t(r0, 'cust')
                        o['sq'], o['du'] = r0['sq'], r0['du']
                    else:
                        o['no'] = text(E.bc[s2]['no'])
                        fb = ''
                        o['sq'], o['du'] = E.bc[s2]['sq'], E.bc[s2]['du']
                    if s2 is not None and tr(E.bc[s2]['cust']) != '':
                        o['cust'] = tr(E.bc[s2]['cust'])
                    else:
                        o['cust'] = fb
                    o['ms0'] = mon_of(o['du'], self.open) if o['du'] > 0 else 0
                    dor = [r for r in E.do if r['oq'] == k]
                    bcr = [r for r in E.bc if r['oq'] == k]
                    dxr = [r for r in E.dx if r['oq'] == k]
                    bcs = lambda key, t: sum(r[key] for r in bcr) if o['ms0'] <= t else 0
                    o['cE'] = sum(r['va'] for r in dor if r['ms'] <= e) + bcs('va', e)
                    o['gcE'] = sum(r['vg'] for r in dor if r['ms'] <= e) + bcs('vg', e)
                    o['cB'] = sum(r['va'] for r in dor if r['ms'] <= b) + bcs('va', b)
                    o['gcB'] = sum(r['vg'] for r in dor if r['ms'] <= b) + bcs('vg', b)
                    o['pp'] = sum(r['vp'] for r in bcr)
                    o['pq'] = sum(r['vq'] for r in bcr)
                    d = lambda key, t: sum(r[key] for r in dxr if r['md'] <= t)
                    o['dE'], o['dS'], o['dB'] = d('va', e), d('va', sp), d('va', b)
                    o['kE'], o['kS'] = d('vc', e), d('vc', sp)
                    o['gdE'] = 0 if abs(o['cE']) < 0.005 else xround(o['gcE'] * min(1, max(0, o['dE'] / o['cE'])))
                    o['gdB'] = 0 if abs(o['cB']) < 0.005 else xround(o['gcB'] * min(1, max(0, o['dB'] / o['cB'])))
                    o['lastd'] = max([r['du'] for r in dxr if r['ok'] and r['md'] <= e] + [0])
                    first_dx = next((r for r in E.dx if r['oq'] == k), None)
                    o['b1'] = first_dx['bq'] if first_dx else 0
                    o['nbr'] = sum(1 for r in dxr if r['ok'] and r['bq'] != o['b1'])
            if not o['ex']:
                o.update(no='', cust='', sq=0, du=0, b1=0, nbr=0, cE=0, gcE=0, cB=0, gcB=0, pp=0, pq=0, dE=0, dS=0, dB=0, kE=0, kS=0,
                         gdE=0, gdB=0, lastd=0)
            o['ms0'] = mon_of(o['du'], self.open) if o['du'] > 0 else 0
            zk = [r for r in zj if r['oq'] == k]
            o['pE'] = (o['pp'] + sum(r['kr'] for r in zk if r['mi'] <= e)) if o['ex'] else 0
            o['pB'] = (o['pp'] + sum(r['kr'] for r in zk if r['mi'] <= b)) if o['ex'] else 0
            o['qsE'] = (o['pq'] + sum(r['gr'] for r in zk if r['mi'] <= e)) if o['ex'] else 0
            o['qsB'] = (o['pq'] + sum(r['gr'] for r in zk if r['mi'] <= b)) if o['ex'] else 0
            o['ob'] = o['b1'] if o['nbr'] == 0 else 0
            od.append(o)
        for t in ('E', 'B'):
            cn = 0
            for o in od:
                o['n' + t] = max(0, o['gd' + t] - o['qs' + t])
                cn += o['n' + t]
                o['cn' + t] = cn
                o['a' + t] = max(0, min(o['n' + t], pool[t] - (cn - o['n' + t])))
                o['q' + t] = o['qs' + t] + o['a' + t]
                o['x' + t] = (o['d' + t] - o['gd' + t]) - o['p' + t]
                o['ar' + t] = max(0, o['x' + t])
                o['av' + t] = max(0, -o['x' + t])
                o['gb' + t] = o['gd' + t] - o['q' + t]
        self.od = od
        self.zj_extras()
        self.fy_extras()
        for o in od:
            k = o['k']
            o['tail'] = (o['cE'] - o['gcE']) - o['pE']
            o['revP'] = o['dE'] - o['dS']
            o['costP'] = o['kE'] - o['kS']
            o['gpP'] = o['revP'] - o['costP']
            o['expP'] = (sum(r['pa'] for r in zj if r['oq'] == k and r['op'] == 1) + sum(r['pa'] for r in fy if r['oq'] == k and r['op'] == 1)
                         if o['ex'] else 0)
            o['lastp'] = (max([r['du'] for r in zj if r['oq'] == k and r['ct'] == T_KS and r['sus'] == 0 and r['ok'] == 1 and r['mi'] <= e]
                              + [0]) if o['ex'] else 0)
            nz = lambda x: abs(x) > 0.005
            if not o['ex']:
                o['st'] = ''
            elif abs(o['cE']) < 0.005 and abs(o['dE']) < 0.005:
                o['st'] = '' if o['ms0'] > e else '全退或没金额'
            elif abs(o['dE']) < 0.005:
                o['st'] = '未交货'
            elif abs(o['dE'] - o['cE']) < 0.005:
                o['st'] = '已结清' if abs(o['xE']) < 0.005 and abs(o['gbE']) < 0.005 else '已交货'
            else:
                o['st'] = '部分交货'
            o['dw'] = (self.d_age - o['du']) if (o['ex'] and o['ms0'] <= e and o['cE'] > 0.005 and o['dE'] < o['cE'] - 0.005) else ''
            o['dt'] = (self.d_age - o['lastd']) if (o['arE'] > 0.005 and o['lastd'] > 0) else ''
            o['dg'] = (self.d_age - o['lastd']) if (o['gbE'] > 0.005 and o['lastd'] > 0) else ''
            o['open'] = 1 if (o['ex'] and o['ms0'] <= e and (nz(o['arE']) or nz(o['avE']) or nz(o['tail']) or nz(o['gbE'])
                                                           or (o['cE'] > 0.005 and o['dE'] < o['cE'] - 0.005))) else 0
            o['pf'] = 1 if o['ex'] and (nz(o['revP']) or nz(o['costP']) or nz(o['expP'])) else 0
            o['gf'] = 1 if o['ex'] and o['ms0'] <= e and (nz(o['gcE']) or nz(o['qE'])) else 0
            o['ratio'] = 0 if abs(o['cE']) < 0.005 else o['gcE'] / o['cE']
        cks = []
        ncust = 0
        for i, o in enumerate(od):
            o['ck'] = '' if not o['ex'] else (o['cust'] if o['cust'] != '' else '（未填客户）')
            prior = match(o['ck'], cks) if o['ck'] else 0
            cks.append(o['ck'])
            o['cf'] = 1 if o['ck'] and prior == 0 else 0
            ncust += o['cf']
            o['ncust'] = ncust
            o['cs'] = 0 if not o['ck'] else (ncust if o['cf'] else od[prior - 1]['cs'])
            o['csf'] = o['cs'] if o['cf'] == 1 else 0
        for r in zj:
            r['cc'] = od[r['oq'] - 1]['cs'] if r['oq'] > 0 else 0
        for key, cum in (('open', 'copen'), ('pf', 'cpf'), ('gf', 'cgf')):
            c = 0
            for o in od:
                c += o[key]
                o[cum] = c
        self.customers()
        self.months()
        self.stock()
        self.assets_()
        self.cross()
        self.units()
        self.accounts()
        self.statements()

    def zj_extras(self):
        e, s, b = self.e, self.s, self.b
        od = self.od
        for r in self.E.zj:
            fe = r['ok'] == 1 and r['sus'] == 0 and r['ct'] in (T_FY, T_QS)
            r['fe'] = 1 if fe else 0
            r['em'] = -r['net'] / r['smn'] if fe else 0
            r['ea'] = r['pmi'] if fe else 0
            r['ez'] = r['pmi'] + r['smn'] - 1 if fe else -1
            if fe:
                r['se'] = r['sq'] if r['sq'] > 0 else (od[r['oq'] - 1]['sq'] if r['oq'] > 0 else 0)
                r['be'] = r['bq'] if r['bq'] > 0 else (od[r['oq'] - 1]['ob'] if r['oq'] > 0 else 0)
            else:
                r['se'] = r['be'] = 0
            r['op'] = 1 if fe and r['pl'] in P_OPER else 0
            r['pa'] = r['em'] * max(0, min(r['ez'], e) - max(r['ea'], s) + 1) if fe else 0
            r['xE'] = (r['em'] * max(0, min(r['ez'], e) - r['ea'] + 1) - (-r['net'] if r['mi'] <= e else 0)) if fe else 0
            r['xB'] = (r['em'] * max(0, min(r['ez'], b) - r['ea'] + 1) - (-r['net'] if r['mi'] <= b else 0)) if fe else 0

    def fy_extras(self):
        e, s, b = self.e, self.s, self.b
        od = self.od
        for r in self.E.fy:
            ok = r['ok'] == 1
            r['e'] = (r['amt_n'] if r['ct'] == T_FY else -r['amt_n']) if ok else 0
            r['em'] = r['e'] / r['smn'] if ok else 0
            r['ea'] = r['pmi'] if ok else 0
            r['ez'] = r['pmi'] + r['smn'] - 1 if ok else -1
            if ok:
                r['se'] = r['sq'] if r['sq'] > 0 else (od[r['oq'] - 1]['sq'] if r['oq'] > 0 else 0)
                r['be'] = r['bq'] if r['bq'] > 0 else (od[r['oq'] - 1]['ob'] if r['oq'] > 0 else 0)
            else:
                r['se'] = r['be'] = 0
            r['op'] = 1 if ok and r['pl'] in P_OPER else 0
            r['pa'] = r['em'] * max(0, min(r['ez'], e) - max(r['ea'], s) + 1) if ok else 0
            r['xE'] = (r['em'] * max(0, min(r['ez'], e) - r['ea'] + 1) - (r['e'] if r['mi'] <= e else 0)) if ok else 0
            r['xB'] = (r['em'] * max(0, min(r['ez'], b) - r['ea'] + 1) - (r['e'] if r['mi'] <= b else 0)) if ok else 0

    def customers(self):
        kh = []
        od = self.od
        for j in range(1, N_ORD + 1):
            o = next((x for x in od if x['cf'] and x['cs'] == j), None)
            c = dict(j=j, name=o['ck'] if o else '')
            mine = [x for x in od if x['cs'] == j] if o else []
            op = [x for x in mine if x['open']]
            pf = [x for x in mine if x['pf']]
            c['n_open'] = len(op)
            for v in ('cE', 'gcE', 'pE', 'tail', 'arE', 'avE', 'gbE'):
                c[v] = sum(x[v] for x in op)
            c['n_p'] = len(pf)
            for v in ('revP', 'costP', 'gpP', 'expP'):
                c[v] = sum(x[v] for x in pf)
            c['fo'] = 1 if c['n_open'] > 0 else 0
            c['fp'] = 1 if c['n_p'] > 0 else 0
            kh.append(c)
        for key, cum in (('fo', 'cfo'), ('fp', 'cfp')):
            s = 0
            for c in kh:
                s += c[key]
                c[cum] = s
        self.kh = kh
        # the selected customer of 客户对账单
        if self.cust_sel in (None, ''):
            self.cs_sel = next((c['j'] for c in kh if c['fo'] == 1), 1)
        else:
            self.cs_sel = next((c['j'] for c in kh if c['name'] and c['name'].lower() == tr(self.cust_sel).lower()), 0)
        self.k_from = int(N(self.c_from)) if isnum(self.c_from) else self.open
        self.k_to = int(N(self.c_to)) if isnum(self.c_to) else self.d_to
        for o in od:
            o['ksel'] = 1 if o['ex'] and o['cs'] == self.cs_sel and o['ms0'] <= self.e else 0
            if B:
                o['kdb'] = (sum(r['va'] for r in self.E.dx if r['oq'] == o['k'] and r['ok'] and r['du'] < self.k_from) if o['ksel'] else 0)
                o['kdx'] = o['kdb'] - xround(o['ratio'] * o['kdb'])
            else:
                o['kdb'] = o['kdx'] = 0
        c = 0
        for o in od:
            c += o['ksel']
            o['cksel'] = c

    # ------------------------------------------------------------ months
    def months(self):
        E = self.E
        Y = []
        cnp = ccorr = cdraw = 0
        cash = sum(E.acc_open)
        for m in range(1, N_MON + 1):
            y = dict(m=m)
            if A:
                y['rev'] = sum(r['va'] for r in E.xs if r['md'] == m)
                y['cogs'] = sum(r['vc'] for r in E.xs if r['md'] == m)
                y['newc'] = sum(r['va'] for r in E.xs if r['ms'] == m)
                y['newg'] = sum(r['vg'] for r in E.xs if r['ms'] == m)
            else:
                y['rev'] = sum(r['va'] for r in E.dx if r['md'] == m)
                y['cogs'] = sum(r['vc'] for r in E.dx if r['md'] == m)
                oms = lambda r: self.od[r['oq'] - 1]['ms0'] if r['oq'] > 0 else 0
                y['newc'] = sum(r['va'] for r in E.do if r['ms'] == m) + sum(r['va'] for r in E.bc if r['oq'] > 0 and oms(r) == m)
                y['newg'] = sum(r['vg'] for r in E.do if r['ms'] == m) + sum(r['vg'] for r in E.bc if r['oq'] > 0 and oms(r) == m)
            y['dep_s'] = sum(z['d'][m] for z in self.zcd_rows() if z['pl'] == P_SELL)
            y['dep_a'] = sum(z['d'][m] for z in self.zcd_rows() if z['pl'] == P_ADM)
            y['kt_s'] = sum(r['cost'] for r in E.kt if r['mi'] == m and r['pl'] == P_SELL)
            y['kt_a'] = sum(r['cost'] for r in E.kt if r['mi'] == m and r['pl'] == P_ADM)
            y['gain'] = sum(z['gain'] for z in self.zcd_rows() if z['me'] == m and z['gain'] > 0)
            y['loss'] = -sum(z['gain'] for z in self.zcd_rows() if z['me'] == m and z['gain'] < 0)
            for p in range(1, len(PL_ITEMS) + 1):
                y[f'e{p}'] = (sum(r['em'] for r in E.zj if r['pl'] == p and r['ea'] <= m and r['ez'] >= m)
                              + sum(r['em'] for r in E.fy if r['pl'] == p and r['ea'] <= m and r['ez'] >= m))
            y['inc'] = y['rev'] - y[f'e{P_OREV}']
            y['cost'] = y['cogs']
            y['gp'] = y['inc'] - y['cost']
            y['tax'] = y[f'e{P_TAX}']
            y['sell'] = y[f'e{P_SELL}'] + y['dep_s'] + y['kt_s']
            y['adm'] = y[f'e{P_ADM}'] + y['dep_a'] + y['kt_a']
            y['fin'] = y[f'e{P_FIN}']
            y['oper'] = y['gp'] - y['tax'] - y['sell'] - y['adm'] - y['fin']
            y['noi'] = -y[f'e{P_NOI}'] + y['gain']
            y['noe'] = y[f'e{P_NOE}'] + y['loss']
            y['pbt'] = y['oper'] + y['noi'] - y['noe']
            y['itax'] = y[f'e{P_ITAX}']
            y['np'] = y['pbt'] - y['itax']
            cnp += y['np']
            y['cnp'] = cnp
            okc = lambda ct: sum(r['net'] for r in E.zj if r['ok'] and r['sus'] == 0 and r['ct'] == ct and r['mi'] == m)
            y['kr'], y['grall'], y['gf'] = okc(T_KS), okc(T_GB), okc(T_GF)
            y['fee'] = okc(T_FY) + okc(T_QS)
            y['jk'], y['tr'], y['tq'], y['zc'], y['wl'] = okc(T_JK), okc(T_TR), okc(T_TQ), okc(T_ZC), okc(T_WL)
            y['sus'] = sum(r['net'] for r in E.zj if r['ok'] and r['sus'] == 1 and r['mi'] == m)
            y['cashnet'] = sum(r['net'] for r in E.zj if r['ok'] and r['mi'] == m) - sum(r['net'] for r in E.zj if r['ok'] and r['mi'] == m
                                                                                        and r['tq'] > 0)
            cash += y['cashnet']
            y['cash'] = cash
            y['corr'] = sum(r['dv'] for r in E.kt if r['mi'] == m and r['pl'] == 0)
            ccorr += y['corr']
            y['ccorr'] = ccorr
            cdraw -= y['tq']
            y['cdraw'] = cdraw
            Y.append(y)
        self.Y = Y

    def ysum(self, key, upto):
        return sum(y[key] for y in self.Y if y['m'] <= upto)

    def yrange(self, key, a, b):
        return sum(y[key] for y in self.Y if a <= y['m'] <= b)

    def ycum(self, key, t):
        return 0 if t < 1 else self.Y[t - 1][key]

    # ------------------------------------------------------------ assets
    def zcd_rows(self):
        if hasattr(self, '_zcd'):
            return self._zcd
        out = []
        for r in self.E.zc:
            z = dict(ok=r['ok'], mi=r['mi'], sq=r['sq'], pl=r['pl'], ms=r['ms'], me=r['me'], mon=r['mon'], tot=r['tot'], pre=r['pre_n'],
                     orig=r['orig_n'], price=r['price_n'], post=r['post'])
            cum = lambda t, z=z: min(z['tot'], z['mon'] * max(0, min(t, z['me']) - z['ms'] + 1)) if z['ok'] else 0
            z['c'] = [cum(m) for m in range(N_MON + 1)]
            z['d'] = [0] + [z['c'][m] - z['c'][m - 1] for m in range(1, N_MON + 1)]
            z['cum'] = cum
            last_c = z['c'][max(0, z['me'])] if z['me'] <= N_MON else 0
            z['gain'] = z['price'] - (z['orig'] - z['pre'] - last_c) if (z['ok'] and z['me'] <= N_MON) else 0
            out.append(z)
        self._zcd = out
        return out

    def assets_(self):
        e, sp, b = self.e, self.sp, self.b
        for z in self.zcd_rows():
            z['cE'], z['cS'], z['cB'] = z['cum'](e), z['cum'](sp), z['cum'](b)
            z['depP'] = z['cE'] - z['cS']
            inuse = lambda t: z['ok'] and z['mi'] <= t and z['me'] > t
            z['accE'] = z['pre'] + z['cE'] if inuse(e) else 0
            z['accB'] = z['pre'] + z['cB'] if inuse(b) else 0
            z['origE'] = z['orig'] if inuse(e) else 0
            z['origB'] = z['orig'] if inuse(b) else 0

    # ------------------------------------------------------------ brand stock
    def stock(self):
        E = self.E
        K = {}
        for bi in range(1, NB + 1):
            rows = []
            end = E.brand_open[bi - 1]
            rows.append(dict(buy=0, ret=0, cogs=0, adj=0, end=end, sys=self.sys_stock(bi, 0)))
            for m in range(1, N_MON + 1):
                if A:
                    buy = sum(r['vb'] for r in E.cg if r['bq'] == bi and r['mi'] == m)
                    ret = sum(r['vr'] for r in E.cg if r['bq'] == bi and r['mi'] == m)
                    cogs = sum(r['vc'] for r in E.xs if r['bq'] == bi and r['md'] == m)
                else:
                    buy = sum(r['va'] for r in E.dr if r['bq'] == bi and r['mi'] == m and r['va'] > 0)
                    ret = -sum(r['va'] for r in E.dr if r['bq'] == bi and r['mi'] == m and r['va'] < 0)
                    cogs = sum(r['vc'] for r in E.dx if r['bq'] == bi and r['md'] == m)
                adj = sum(r['dv'] for r in E.kt if r['bq'] == bi and r['mi'] == m)
                end = end + buy - ret - cogs + adj
                rows.append(dict(buy=buy, ret=ret, cogs=cogs, adj=adj, end=end, sys=self.sys_stock(bi, m)))
            K[bi] = rows
        self.K = K
        self.sysany = [sum(1 for r in E.dk if r['sm'] == m and r['ok']) if B else 0 for m in range(N_MON + 1)]

    def sys_stock(self, bi, m):
        if A:
            return 0
        return sum(r['va'] for r in self.E.dk if r['bq'] == bi and r['sm'] == m and r['ok'])

    def kc_at(self, key, bi, t):
        return self.K[bi][t][key]

    def kc_sum(self, key, bi, a, z):
        return sum(self.K[bi][m][key] for m in range(N_MON + 1) if a <= m <= z)

    # ------------------------------------------------------------ shop × brand (selected period)
    def cross(self):
        E = self.E
        s0, e = self.s, self.e
        R = defaultdict(float)
        Cc = defaultdict(float)
        Ex = defaultdict(float)
        lines = E.xs if A else E.dx
        for r in lines:
            if s0 <= r['md'] <= e:
                R[(r['sq'], r['bq'])] += r['va']
                Cc[(r['sq'], r['bq'])] += r['vc']
        for r in E.zj + E.fy:
            if r['op'] == 1:
                Ex[(r['se'], r['be'])] += r['pa']
        for r in E.kt:
            if s0 <= r['mi'] <= e:
                Ex[(r['sq'], r['bq'])] += r['cost']
        for z in self.zcd_rows():
            Ex[(z['sq'], 0)] += z['depP']
        self.R = lambda s, b: R[(s, b)] if s > 0 and b > 0 else 0
        self.C = lambda s, b: Cc[(s, b)] if s > 0 and b > 0 else 0
        self.Ex = lambda s, b: Ex[(s, b)]
        rs = {s: sum(max(0, self.R(s, b)) for b in range(1, NB + 1)) for s in range(1, NS + 1)}
        rb = {b: sum(max(0, self.R(s, b)) for s in range(1, NS + 1)) for b in range(1, NB + 1)}
        rt = sum(rs.values())
        self.rs, self.rb, self.rt = rs, rb, rt
        AB, AC, AD, P = {}, {}, {}, {}
        for s in range(1, NS + 1):
            for b in range(1, NB + 1):
                pos = max(0, self.R(s, b))
                AB[(s, b)] = self.Ex(s, 0) * pos / rs[s] if rs[s] > 0 else 0
                AC[(s, b)] = self.Ex(0, b) * pos / rb[b] if rb[b] > 0 else 0
                AD[(s, b)] = self.Ex(0, 0) * pos / rt if (self.alloc == 1 and rt > 0) else 0
                P[(s, b)] = self.R(s, b) - self.C(s, b) - self.Ex(s, b) - AB[(s, b)] - AC[(s, b)] - AD[(s, b)]
            P[(s, 0)] = -(0 if rs[s] > 0 else self.Ex(s, 0))
        for b in range(1, NB + 1):
            P[(0, b)] = -(0 if rb[b] > 0 else self.Ex(0, b))
        P[(0, 0)] = -(0 if (self.alloc == 1 and rt > 0) else self.Ex(0, 0))
        self.AB, self.AC, self.AD, self.P = AB, AC, AD, P

    # ------------------------------------------------------------ suppliers and other 往来
    def units(self):
        E = self.E
        e, sp, b, s0 = self.e, self.sp, self.b, self.s
        out = []
        for i in range(N_DW + 1):
            bucket = i == N_DW
            if bucket:
                u = dict(name='（往来单位表里没有的供应商）', ex=1, tcode=1, h0=0, o0=0)
                uu = 0
            else:
                d = E.dw[i]
                u = dict(name=text(d['name']), ex=d['first'], tcode=d['tcode'], h0=d['h0'], o0=d['o0'])
                uu = i + 1
            if A:
                buy = lambda t: sum(r['net'] for r in E.cg if r['uq'] == uu and r['mi'] <= t)
                buyP = sum(r['vb'] for r in E.cg if r['uq'] == uu and s0 <= r['mi'] <= e)
                retP = sum(r['vr'] for r in E.cg if r['uq'] == uu and s0 <= r['mi'] <= e)
            else:
                buy = lambda t: sum(r['va'] for r in E.dr if r['uq'] == uu and r['mi'] <= t and r['ok'])
                buyP = sum(r['va'] for r in E.dr if r['uq'] == uu and s0 <= r['mi'] <= e and r['ok'] and r['va'] > 0)
                retP = -sum(r['va'] for r in E.dr if r['uq'] == uu and s0 <= r['mi'] <= e and r['ok'] and r['va'] < 0)
            okz = lambda r, ct: r['uq'] == uu and r['ct'] == ct and r['ok'] and r['sus'] == 0
            pay = lambda t: sum(r['net'] for r in E.zj if okz(r, T_GF) and r['mi'] <= t)
            oth = lambda t: sum(r['net'] for r in E.zj if okz(r, T_WL) and r['mi'] <= t) + sum(r['e'] for r in E.fy if r['uq'] == uu
                                                                                               and r['mi'] <= t)
            ex = u['ex']
            for t, key in ((e, 'hE'), (sp, 'hS'), (b, 'hB')):
                u[key] = u['h0'] - buy(t) - pay(t) if ex else 0
            for t, key in ((e, 'oE'), (b, 'oB'), (sp, 'oS')):
                u[key] = u['o0'] - oth(t) if ex else 0
            u['buyP'] = buyP if ex else 0
            u['retP'] = retP if ex else 0
            u['payP'] = -sum(r['net'] for r in E.zj if okz(r, T_GF) and s0 <= r['mi'] <= e and r['net'] < 0) if ex else 0
            u['refP'] = sum(r['net'] for r in E.zj if okz(r, T_GF) and s0 <= r['mi'] <= e and r['net'] > 0) if ex else 0
            nz = lambda k: abs(u[k]) > 0.005
            u['fl'] = 1 if ex and any(nz(k) for k in ('hE', 'hS', 'buyP', 'retP', 'payP', 'refP', 'oE', 'oS')) else 0
            out.append(u)
        c = 0
        for u in out:
            c += u['fl']
            u['cfl'] = c
        self.W = out

    def accounts(self):
        E = self.E
        e, sp, b, s0 = self.e, self.sp, self.b, self.s
        out = []
        for a in range(1, N_ACC + 1):
            z = dict(name=E.acc_raw[a - 1], type=E.acc_type[a - 1], ex=E.acc_first[a - 1], open=E.acc_open[a - 1])
            bal = lambda t: z['open'] + sum(r['net'] for r in E.zj if r['aq'] == a and r['ok'] and r['mi'] <= t) - sum(
                r['net'] for r in E.zj if r['tq'] == a and r['ok'] and r['mi'] <= t)
            for t, key in ((e, 'bE'), (sp, 'bS'), (b, 'bB')):
                z[key] = bal(t) if z['ex'] else 0
            per = lambda r: r['ok'] and s0 <= r['mi'] <= e
            z['incP'] = sum(N(r['inc']) for r in E.zj if r['aq'] == a and per(r) and r['tq'] == 0)
            z['expP'] = sum(N(r['exp']) for r in E.zj if r['aq'] == a and per(r) and r['tq'] == 0)
            z['tinP'] = sum(N(r['inc']) for r in E.zj if r['aq'] == a and per(r) and r['tq'] > 0) + sum(
                N(r['exp']) for r in E.zj if r['tq'] == a and per(r))
            z['toutP'] = sum(N(r['exp']) for r in E.zj if r['aq'] == a and per(r) and r['tq'] > 0) + sum(
                N(r['inc']) for r in E.zj if r['tq'] == a and per(r))
            out.append(z)
        self.Z = out

    # ------------------------------------------------------------ statements
    def statements(self):
        """客户对账单 and 供应商对账单 lines: (key, …) in key order"""
        E = self.E
        cs = self.cs_sel
        f, t = self.k_from, self.k_to
        lines = []
        if A:
            for i, r in enumerate(E.xs, 1):
                if r['ok'] and r['ddu'] > 0 and r['oq'] > 0 and self.od[r['oq'] - 1]['cs'] == cs and f <= r['ddu'] <= t:
                    lines.append((r['ddu'] * 100000 + i, 'line', i))
        else:
            for i, r in enumerate(E.dx, 1):
                if r['ok'] and r['oq'] > 0 and self.od[r['oq'] - 1]['cs'] == cs and f <= r['du'] <= t:
                    lines.append((r['du'] * 100000 + i, 'line', i))
        for i, r in enumerate(E.zj, 1):
            if (r['ok'] and r['sus'] == 0 and r['ct'] == T_KS and r['oq'] > 0 and r['cc'] == cs and f <= r['du'] <= t):
                lines.append((r['du'] * 100000 + 50000 + i, 'cash', i))
        lines.sort()
        self.k_lines = lines
        # opening
        if A:
            pre = sum(r['va'] - r['vg'] for r in E.xs if r['ok'] and r['ddu'] > 0 and r['oq'] > 0 and self.od[r['oq'] - 1]['cs'] == cs
                      and r['ddu'] < f)
        else:
            pre = sum(o['kdx'] for o in self.od)
        pre -= sum(o['pp'] for o in self.od if o['cs'] == cs)
        pre -= sum(r['net'] for r in E.zj if r['ok'] and r['sus'] == 0 and r['ct'] == T_KS and r['oq'] > 0 and r['cc'] == cs and r['du'] < f)
        self.k_open = pre
        # supplier
        if self.unit_sel in (None, ''):
            us = next((i + 1 for i, u in enumerate(self.W) if u['fl'] == 1), 1)
        else:
            us = next((i + 1 for i, u in enumerate(self.W) if u['name'] and u['name'].lower() == tr(self.unit_sel).lower()), 0)
        self.us_sel = us
        uq = 0 if us == N_DW + 1 else (-1 if us == 0 else us)
        f = int(N(self.u_from)) if isnum(self.u_from) else self.open
        t = int(N(self.u_to)) if isnum(self.u_to) else self.d_to
        self.g_from, self.g_to = f, t
        gl = []
        if A:
            for i, r in enumerate(E.cg, 1):
                if r['ok'] and r['uq'] == uq and f <= r['du'] <= t:
                    gl.append((r['du'] * 100000 + i, 'line', i))
            pre = sum(r['net'] for r in E.cg if r['ok'] and r['uq'] == uq and r['du'] < f)
        else:
            for i, r in enumerate(E.dr, 1):
                if r['ok'] and r['dfirst'] and r['uq'] == uq and f <= r['du'] <= t:
                    gl.append((r['du'] * 100000 + i, 'line', i))
            pre = sum(r['va'] for r in E.dr if r['ok'] and r['uq'] == uq and r['du'] < f)
        for i, r in enumerate(E.zj, 1):
            if r['ok'] and r['sus'] == 0 and r['ct'] == T_GF and r['uq'] == uq and f <= r['du'] <= t:
                gl.append((r['du'] * 100000 + 50000 + i, 'cash', i))
        pre += sum(r['net'] for r in E.zj if r['ok'] and r['sus'] == 0 and r['ct'] == T_GF and r['uq'] == uq and r['du'] < f)
        gl.sort()
        self.g_lines = gl
        h0 = self.W[us - 1]['h0'] if us > 0 else 0
        self.g_open = -h0 + pre
