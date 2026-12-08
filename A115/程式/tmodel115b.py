"""Independent model, part 2: 往来底稿, 资产底稿, 账户底稿, 类别底稿, 资产负债表, the vouchers (凭证底稿 ① ② ③, 凭证列表, 记账凭证),
明细账, 科目余额表, 贷款明细 — worked out from the voucher lines of part 1 (tmodel115) by the accounting rules. sel = the yellow cells of the
report book the view fills in: b3/d3/f3/h3 (明细账), h2 (记账凭证), lb3 (贷款明细)."""
import re
from tmodel115 import *
from tmodel115 import Model as Base, E5
from ledger115c import HDR, sys_rows, VT_MEMO, VT_N
from ledger115b import C3_PAIRS

CN_D = '零壹贰叁肆伍陆柒捌玖'


def cn_int(n):
    """人民币大写 of an integer, the way rbase115.cn_int writes it (one digit at a time, zeros merged)"""
    T = ' 壹贰叁肆伍陆柒捌玖'
    unit = {1: '仟', 2: '佰', 3: '拾', 4: '亿' if n >= 100000000 else '', 5: '仟', 6: '佰', 7: '拾',
            8: '万' if (n // 10000) % 10000 > 0 else '', 9: '仟', 10: '佰', 11: '拾'}
    raw = ''.join(T[(n % 10 ** (13 - k)) // 10 ** (12 - k)] + unit.get(k, '') for k in range(1, 13))
    s1 = raw.replace(' 仟', ' ').replace(' 佰', ' ').replace(' 拾', ' ')
    s2 = re.sub(' +', ' ', s1).strip()
    return s2.replace(' 亿', '亿').replace(' 万', '万').replace(' ', '零')


def cn_upper(x):
    c = int(rnd(abs(x) * 100, 0))
    if c == 0:
        return '零元整'
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10
    s = ('负' if x < 0 else '') + (cn_int(yuan) + '元' if yuan > 0 else '')
    if c % 100 == 0:
        return s + '整'
    s += (CN_D[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    return s + ((CN_D[fen] + '分') if fen > 0 else '整')


def ymd(n):
    d = from_serial(n)
    return f'{d.year}年{d.month}月{d.day}日'


def money2(x):
    """TEXT(x,"#,##0.00")"""
    return f'{rnd(x):,.2f}' if x >= 0 else '-' + f'{rnd(-x):,.2f}'


class Model(Base):
    def __init__(self, d, year=None, month=None, sel=None):
        super().__init__(d, year, month)
        self.sel = sel or {}
        self.vm = self.cur if self.cur >= 1 else 0          # 凭月
        self._party_lines()
        self.W = self.wlg_all()
        self.Z = self.zcd_all()
        self.A = self.zhd_all()
        self.LB = self.lbd_all()
        self.BSV = {w: self.bs(w) for w in ('e', 's', '0')}
        self._pzm()
        self._pzs()
        self._pzh()
        self._kmb()
        self._mx()

    # ------------------------------------------------------------ 往来
    def _party_lines(self):
        P = []
        for r in self.zj:
            P.append((r['pk'], r['sl']['B'][1], r['sl']['B'][2]))
        for r in self.sd:
            P.append((r['wk'], r['sl']['1'][1], r['sl']['1'][2]))
        for g in self.gj:
            P.append((g['wk'], g['sl']['3'][1], g['sl']['3'][2]))
        for a in self.zca:
            P.append((a['wk'], a['sl']['B'][1], a['sl']['B'][2]))
        for s in self.sg:
            P.append((s['pk'], s['m'], s['val']))
        self.P = P

    def grp_bal(self, g, j, n):
        key = g * 1000 + j
        return sum(v for _k, v, pk in self.Q if pk == key) + sum(v for pk, m, v in self.P if pk == key and 1 <= m <= n)

    def kmsum(self, key, n):
        v = sum(vv for k, vv, _p in self.Q if k == key)
        v += sum(r['sl']['B'][2] for r in self.zj if r['sl']['B'][0] == key and 1 <= r['sl']['B'][1] <= n)
        v += sum(s['val'] for s in self.sg if s['lk'] == key and 1 <= s['m'] <= n)
        return v

    def aging_inc(self, j, t, d):
        lo, hi = serial(self.month_end) - d, serial(self.month_end)
        if t in CUST_T:
            return sum(N(r['order']) for r in self.sd if r['p'] == j and r['mi'] > 0 and lo < r['du'] <= hi)
        if t in SUPP_T:
            return sum(N(g['total']) for g in self.gj if g['p'] == j and g['mi'] > 0 and lo < g['du'] <= hi) - \
                sum(a['hd'] for a in self.zca if a['p'] == j and a['bi'] > 0 and a['bdu'] and lo < serial(a['bdu']) <= hi)
        return 0

    def wlg(self, j):
        u = self.units[j - 1] if j <= len(self.units) else None
        ok = bool(u and u['ok'])
        e, s, b, cur = self.e, self.s, self.b, self.cur
        yr = range(self.ys, e + 1)
        w = dict(j=j, ok=1 if ok else 0, name=u['name'] if ok else '', t=u['t'] if ok else 0, share=u['share'] if ok else 0,
                 days=u['days'] if ok else 0, kmi=u['km'] if ok else 0, kg=u['kgrp'] if ok else 0)
        Z0 = lambda f: f() if ok else 0
        w.update(h0=Z0(lambda: self.grp_bal(1, j, 0)), hs=Z0(lambda: self.grp_bal(1, j, s)), hb=Z0(lambda: self.grp_bal(1, j, b)),
                 he=Z0(lambda: self.grp_bal(1, j, e)), o0=Z0(lambda: self.grp_bal(2, j, 0)), os=Z0(lambda: self.grp_bal(2, j, s)),
                 oe=Z0(lambda: self.grp_bal(2, j, e)),
                 l0=Z0(lambda: sum(dk['b0'] for dk in self.DK if dk['p'] == j)), ls=Z0(lambda: sum(dk['bs'] for dk in self.DK if dk['p'] == j)),
                 le=Z0(lambda: sum(dk['be'] for dk in self.DK if dk['p'] == j)),
                 cs=Z0(lambda: -self.kmsum(SYS['cap'] * 1000 + j, s)), ce=Z0(lambda: -self.kmsum(SYS['cap'] * 1000 + j, e)),
                 ds=Z0(lambda: -self.kmsum(SYS['div'] * 1000 + j, s)), de=Z0(lambda: -self.kmsum(SYS['div'] * 1000 + j, e)))
        if not ok:
            for k in ('rcvm', 'rcvy', 'conm', 'cony', 'kwm', 'kwy', 'revm', 'revy', 'billm', 'billy', 'pk', 'a30', 'a90', 'a180', 'a365', 'aterm'):
                w[k] = 0
        else:
            zm = lambda f, rows, key, val: sum(N(r[val]) for r in rows if r[key] == j and f(r['mi']))
            w['rcvm'] = sum(r['net'] for r in self.zj if r['pk'] == 1000 + j and r['mi'] == cur)
            w['rcvy'] = sum(r['net'] for r in self.zj if r['pk'] == 1000 + j and r['mi'] in yr)
            w['conm'] = zm(lambda m: m == cur, self.sd, 'p', 'order')
            w['cony'] = zm(lambda m: m in yr, self.sd, 'p', 'order')
            w['kwm'] = zm(lambda m: m == cur, self.sd, 'p', 'kwh')
            w['kwy'] = zm(lambda m: m in yr, self.sd, 'p', 'kwh')
            w['revm'] = zm(lambda m: m == cur, self.sd, 'p', 'rv')
            w['revy'] = zm(lambda m: m in yr, self.sd, 'p', 'rv')
            w['billm'] = zm(lambda m: m == cur, self.gj, 'p', 'total')
            w['billy'] = zm(lambda m: m in yr, self.gj, 'p', 'total')
            ks = [r['bk'] for r in self.sd if r['p'] == j and 0 < r['mi'] <= e]
            w['pk'] = max(ks) if ks else 0
            for d_ in (30, 90, 180, 365):
                w[f'a{d_}'] = self.aging_inc(j, u['t'], d_)
            w['aterm'] = self.aging_inc(j, u['t'], u['days'])
        w['pbal'] = '' if w['pk'] <= 0 else next(r['bnow'] for r in self.sd if r['sk'] == w['pk'])
        t = w['t']
        cust, supp = t in CUST_T, t in SUPP_T
        w['fc'] = 1 if ok and cust and (abs(w['he']) > 0.005 or abs(w['hs']) > 0.005 or abs(w['rcvy']) > 0.005 or abs(w['cony']) > 0.005
                                         or abs(w['kwy']) > 0.0001) else 0
        w['far'] = 1 if ok and cust and w['he'] > 0.005 else 0
        w['fap'] = 1 if ok and supp and w['he'] < -0.005 else 0
        w['fs'] = 1 if ok and t == DT['股东'] else 0
        w['fo'] = 1 if ok and (abs(w['oe']) > 0.005 or abs(w['le']) > 0.005 or (t >= 8 and abs(w['he']) > 0.005)) else 0
        return w

    def wlg_all(self):
        out = [self.wlg(j) for j in range(1, len(self.units) + 2)]
        run = dict(cc=0, arc=0, apc=0, sc=0, oc=0)
        for w in out:
            for flag, cnt in (('fc', 'cc'), ('far', 'arc'), ('fap', 'apc'), ('fs', 'sc'), ('fo', 'oc')):
                run[cnt] += w[flag]
                w[cnt] = run[cnt]
        return out

    # ------------------------------------------------------------ 资产底稿
    def zcd(self, a):
        ok = a['ok'] if a else False
        e, s, b = self.e, self.s, self.b
        if not ok:
            z = {k: 0 for k in ('ok', 'grp', 'pl', 'ki', 'cost', 'bi', 'end', 'mdep', 'adj', 'adjm', 'base', 'isnew', 'p', 'dprice', 'gain', 'n',
                                'in0', 'ins', 'ine', 'cas', 'cab', 'cae', 'acc0', 'accs', 'acce', 'depm', 'depy', 'eq0', 'eqs', 'eqe', 'gm',
                                'gy', 'act')}
            z.update(i=a['i'] if a else None, no='', name='', kind='', s1=FAR, di=FAR, state='')
            return z
        inb = lambda M: 1 if a['bi'] <= M < a['di'] else 0

        def eq(M):
            v = a['cost'] if a['isnew'] and a['p'] == 0 and a['bi'] <= M else 0
            v -= a['dprice'] if 1 <= a['di'] <= M else 0
            v += sum(r['net'] for r in self.zj if r['as_i'] == a['i'] and r['eff'] == CT['购置资产'] and 1 <= r['mi'] <= M)
            return v
        z = dict(i=a['i'], ok=1, grp=a['grp'], pl=a['pl_i'], no=tr(a['no']), name=tr(a['name']), kind=tr(a['kind']), ki=a['kind_i'],
                 cost=a['cost'], bi=a['bi'], s1=a['s1'], end=a['end'], mdep=a['mdep'], adj=a['adj'], adjm=a['adjm'], base=a['base'],
                 di=a['di'], isnew=a['isnew'], p=a['p'], dprice=a['dprice'], gain=a['gain'], n=a['n'], in0=inb(0), ins=inb(s), ine=inb(e))
        z['cas'], z['cab'], z['cae'] = self.ca(a, s), self.ca(a, b), self.ca(a, e)
        z['acc0'] = z['base']
        z['accs'] = z['base'] + z['cas']
        z['acce'] = z['base'] + z['cae']
        z['depm'] = z['cae'] - z['cab']
        z['depy'] = z['cae'] - z['cas']
        z['eq0'], z['eqs'], z['eqe'] = eq(0), eq(s), eq(e)
        z['gm'] = a['gain'] if z['di'] == self.cur else 0
        z['gy'] = a['gain'] if self.ys <= z['di'] <= e else 0
        if z['di'] <= e:
            z['state'] = '已处置'
        elif z['bi'] > e:
            z['state'] = '还没入账'
        elif 0 < z['end'] <= e:
            z['state'] = '已提足' if z['grp'] == 1 else '已摊完'
        else:
            z['state'] = '在用'
        z['act'] = 1 if (z['ine'] == 1 or z['ins'] == 1 or abs(z['depy']) > 0.005 or abs(z['gy']) > 0.005) else 0
        return z

    def zcd_all(self):
        out = [self.zcd(a) for a in self.zca] + [self.zcd(None)]
        out[-1]['i'] = len(self.zca) + 1
        k = 0
        for z in out:
            k += z['act']
            z['kk'] = k
        return out

    # ------------------------------------------------------------ 账户底稿
    def zhd_all(self):
        out = []
        k = 0
        cm = [self.cur]
        yr = list(range(self.ys, self.e + 1))
        for a in self.accounts:
            i = a['i']
            z = dict(i=i, ok=1, name=a['name'], type=a['t'], tname=ACC_TYPES[a['t'] - 1], open=a['open'], b0=self.acc_bal(i, 0),
                     bs=self.acc_bal(i, self.s), bb=self.acc_bal(i, self.b), be=self.acc_bal(i, self.e),
                     inm=self.acc_flow(i, 'inc', 'out', cm), outm=self.acc_flow(i, 'out', 'inc', cm),
                     iny=self.acc_flow(i, 'inc', 'out', yr), outy=self.acc_flow(i, 'out', 'inc', yr))
            z['act'] = 1 if any(abs(z[x]) > 0.005 for x in ('be', 'bs', 'iny', 'outy')) else 0
            k += z['act']
            z['kk'] = k
            out.append(z)
        z = {x: 0 for x in ('ok', 'type', 'open', 'b0', 'bs', 'bb', 'be', 'inm', 'outm', 'iny', 'outy', 'act')}
        z.update(i=len(self.accounts) + 1, name='', tname='', kk=k)
        out.append(z)
        return out

    # ------------------------------------------------------------ 类别底稿
    def lbd_all(self):
        out = []
        k = 0
        for c in self.cats + [None]:
            ok = bool(c) and c['lf'] > 0
            i = c['i'] if c else len(self.cats) + 1

            def amt_at(m, i=i):
                return (sum(r['amt'] for r in self.zj if r['ck'] == i * 1000 + m) + sum(s['amt'] for s in self.sg if s['ck'] == i * 1000 + m)
                        + sum(r['amt'] for r in self.sd if r['ck'] == i * 1000 + m))
            z = dict(i=i, ok=1 if ok else 0, name=c['name'] if ok else '', ct=c['ct'] if ok else 0, gs=c['lf'] if ok else 0,
                     gname=GS_NAMES[c['lf']] if ok else '')
            z['cm'] = amt_at(self.cur) if ok and self.cur >= 1 else 0
            z['cy'] = sum(amt_at(m) for m in range(self.ys, self.e + 1)) if ok else 0
            for kk in range(1, 13):
                m = self.ym(kk)
                z[f'm{kk}'] = amt_at(m) if ok and 1 <= m <= N_MON else 0
            z['act'] = 1 if ok and (abs(z['cy']) > 0.005 or any(abs(z[f'm{kk}']) > 0.005 for kk in range(1, 13))) else 0
            k += z['act']
            z['kk'] = k
            out.append(z)
        return out

    # ------------------------------------------------------------ 资产负债表
    def bs(self, which):
        hc, oc = {'0': ('h0', 'o0'), 's': ('hs', 'os'), 'e': ('he', 'oe')}[which]
        bc = {'0': 'b0', 's': 'bs', 'e': 'be'}[which]
        W, A = self.W, self.A
        pos = lambda xs: sum(x for x in xs if x > 0)
        neg = lambda xs: sum(-x for x in xs if x < 0)
        K = lambda item: self.kmd_bs(BI[item], which)
        hs = lambda cond: [w[hc] for w in W if cond(w['t'])]
        cust, supp = hs(lambda t: t in CUST_T), hs(lambda t: t in SUPP_T)
        os_ = [w[oc] for w in W]
        v = {}
        v['cash'] = sum(a[bc] for a in A if a['ok'] and a['type'] not in (5, 6)) + pos([a[bc] for a in A if a['type'] == 6])
        v['bill'] = sum(a[bc] for a in A if a['type'] == 5)
        v['ar'] = pos(cust) + K('应收账款')
        v['pre'] = pos(supp) + K('预付账款')
        v['oar'] = pos(hs(lambda t: t >= 8)) + pos(os_) + K('其他应收款') + max(0, K('应付资产款'))
        v['chk_a'] = max(0, K('待查'))
        v['ppx'] = K('预付费用（跨月）')
        v['ppd'] = K('待摊费用')
        v['fa_c'] = K('固定资产原值')
        v['fa_a'] = -K('累计折旧')
        v['fa_n'] = v['fa_c'] - v['fa_a']
        v['lt'] = K('长期待摊费用')
        v['ta'] = sum(v[k] for k in ('cash', 'bill', 'ar', 'pre', 'oar', 'chk_a', 'ppx', 'ppd', 'fa_n', 'lt'))
        v['ap'] = neg(supp) - K('应付账款')
        v['adv'] = neg(cust) - K('预收账款')
        v['wage'] = neg(hs(lambda t: t == DT['员工'])) - K('应付职工薪酬')
        v['tax'] = -K('应交税费')
        v['int'] = -K('应付利息')
        v['acr'] = -K('预提费用（跨月）')
        v['eqp'] = max(0, -K('应付资产款'))
        v['loan_s'] = -K('短期借款')
        v['loan_h'] = -K('股东借款')
        v['loan_l'] = -K('长期借款')
        v['oap'] = neg(hs(lambda t: t in (DT['股东'], DT['其他']))) + neg(os_) - K('其他应付款') + neg([a[bc] for a in A if a['type'] == 6])
        v['chk_l'] = max(0, -K('待查'))
        v['tl'] = sum(v[k] for k in ('ap', 'adv', 'wage', 'tax', 'int', 'acr', 'eqp', 'loan_s', 'loan_h', 'loan_l', 'oap', 'chk_l'))
        v['cap'] = -K('实收资本')
        v['re'] = -K('未分配利润')
        v['te'] = v['cap'] + v['re']
        v['tle'] = v['tl'] + v['te']
        v['chk'] = rnd(v['ta'] - v['tle'])
        return v

    # ------------------------------------------------------------ 合同汇总、电价表那一行
    def ht_paid(self, h):
        mm = lambda r: 0 < r['mi'] <= self.e
        v = sum(r['net'] for r in self.zj if r['htk'] == h['i'] and mm(r))
        if h['one'] and h['p'] > 0:
            effs = (CT['付款'], CT['费用'], CT['购置资产']) if h['ti'] == 1 else (CT['收款'], CT['收入'])
            v += sum(r['net'] for r in self.zj if r['p'] == h['p'] and r['htk'] == 0 and r['eff'] in effs and mm(r))
        return (-1 if h['ti'] == 1 else 1) * v

    def price_row(self):
        oks = [r for r in self.dj if r['ok']]
        before = [r['mi'] for r in oks if r['mi'] <= self.ms]
        if before:
            m = max(before)
            return next(r for r in self.dj if r['mi'] == m), True
        if not oks:
            return None, False
        m = min(r['mi'] for r in oks if r['mi'] > self.ms)
        return next(r for r in self.dj if r['mi'] == m), False

    # ------------------------------------------------------------ 凭证底稿 ① 月表
    def _pzm(self):
        PM = {}
        cnt = lambda keys, m: sum(1 for k in keys if k and k // E5 == m)
        for m in range(1, N_MON + 1):
            Y = self.Y[m]
            p = dict(m=m, me=serial(self.me(m)), nzj=sum(1 for r in self.zj if r['mi'] == m), nsd=sum(1 for r in self.sd if r['mi'] == m),
                     ngj=sum(1 for g in self.gj if g['mi'] == m), nza=cnt([a['vkA'] for a in self.zca], m),
                     nzd=cnt([a['vkC'] for a in self.zca], m), nzx=cnt([r['vkC'] for r in self.zj], m), nsg=cnt([s['vk'] for s in self.sg], m),
                     fdep=1 if Y['dep'] + Y['amo'] + Y['ppd'] > 0.005 else 0, fint=1 if abs(Y['intx']) > 0.005 else 0,
                     fcl=1 if Y['pld'] + Y['plc'] > 0.005 else 0, fye=1 if abs(Y['yt']) > 0.005 or abs(Y['yd']) > 0.005 else 0)
            p['bgj'] = p['nsd']
            p['bza'] = p['bgj'] + p['ngj']
            p['bzd'] = p['bza'] + p['nza']
            p['bzx'] = p['bzd'] + p['nzd']
            p['bsg'] = p['bzx'] + p['nzx']
            p['bsys'] = p['bsg'] + p['nsg']
            p['nzh'] = p['bsys'] + p['fdep'] + p['fint'] + p['fcl'] + p['fye']
            PM[m] = p
        self.PM = PM

    def pm(self, k):
        return self.PM[self.vm][k] if self.vm else 0

    # ------------------------------------------------------------ ③ 系统凭证的分录
    def _pzs(self):
        vm = self.vm
        at = lambda col: self.Y[vm][col] if vm else 0
        out = []
        prev_sec, cnt = None, 0
        for sec, kind, pl in sys_rows():
            if kind == 'dep_dr':
                key, plk, g, aux, memo = pl
                kk, vv = SYS[key] * 1000 + aux, at(f'd{g}{plk}')
            elif kind == 'accd':
                kk, vv, memo = SYS['accd'] * 1000 + pl, -at(f'dk{pl}'), f'累计折旧—{ZC_KINDS[pl - 1]}'
            elif kind == 'lt':
                kk, vv, memo = SYS['lt'] * 1000, -at('amo'), '长期待摊费用摊销'
            elif kind == 'ppd':
                kk, vv, memo = SYS['ppd'] * 1000, -at('ppd'), '待摊费用摊销'
            elif kind == 'int_dr':
                kk, vv, memo = SYS['fin'] * 1000 + 8, at('intx'), '计提借款利息（财务费用）'
            elif kind == 'int_cr':
                dk = self.DK[pl - 1] if pl <= len(self.DK) else None
                kk = SYS['int'] * 1000 + pl
                vv = -(dk['am'] if dk else 0) if vm else 0
                memo = '应付利息—' + (dk['no'] if dk else '')
            elif kind == 'cl_det':
                row = self.KD[pl - LG_D0]
                kk = row['lo'] if row['act'] == 1 else 0
                vv = -row['net'] if vm else 0
                memo = '结转本年利润'
            elif kind == 'cl_rem':
                j = SYS[pl]
                kk = j * 1000
                det = sum(x['net'] for x in self.KD if x['j'] == j and x['typ'] > 1 and x['pl'] == 1)
                vv = -(self.KD[j - 1]['net'] - det) if vm else 0
                memo = '结转本年利润'
            elif kind == 'cl_ytd':
                kk, vv, memo = SYS['ytd'] * 1000, at('plnet'), '本月损益转入本年利润'
            elif kind == 'ye_ytd':
                kk, vv, memo = SYS['ytd'] * 1000, -at('yt'), '本年利润转入未分配利润'
            elif kind == 'ye_re1':
                kk, vv, memo = SYS['re'] * 1000, at('yt'), '本年利润转入未分配利润'
            elif kind == 'ye_re2':
                kk, vv, memo = SYS['re'] * 1000, at('yd'), '股东取款分红转入未分配利润'
            else:
                kk, vv, memo = SYS['div'] * 1000, -at('yd'), '股东取款分红转入未分配利润'
            v = rnd(vv)
            nz = 1 if abs(v) > 0.005 else 0
            cnt = (cnt if prev_sec == sec else 0) + nz
            prev_sec = sec
            out.append(dict(sec=sec, k=kk, v=v, nz=nz, cnt=cnt, gk=sec * 1000 + cnt if nz else 0, memo=memo))
        self.PS = out

    # ------------------------------------------------------------ ② 本月凭证
    def _src_vals(self, t, j):
        if t == 1:
            r = self.zj[j - 1]
            return [r['sl'][s][2] for s in 'AB'], [r['sl'][s][0] for s in 'AB']
        if t == 2:
            r = self.sd[j - 1]
            return [r['sl'][s][2] for s in '123'], [r['sl'][s][0] for s in '123']
        if t == 3:
            g = self.gj[j - 1]
            return [g['sl'][s][2] for s in '123'], [g['sl'][s][0] for s in '123']
        if t == 4:
            a = self.zca[j - 1]
            return [a['sl'][s][2] for s in 'AB'], [a['sl'][s][0] for s in 'AB']
        if t == 5:
            a = self.zca[j - 1]
            return [a['sl'][s][2] for s in 'CDEF'], [a['sl'][s][0] for s in 'CDEF']
        r = self.zj[j - 1]
        return [r['sl'][s][2] for s in 'CD'], [r['sl'][s][0] for s in 'CD']

    def zjmemo(self, r):
        return tr(r['memo']) if tr(r['memo']) else tr(r['cat']) + ' ' + tr(r['party'])

    def _pzh(self):
        vm = self.vm
        keys = {'zj': [r['vk'] for r in self.zj], 'sd': [r['vk'] for r in self.sd], 'gj': [g['vk'] for g in self.gj],
                'za': [a['vkA'] for a in self.zca], 'zd': [a['vkC'] for a in self.zca], 'zx': [r['vkC'] for r in self.zj],
                'sg': [s['vk'] for s in self.sg]}
        mkeys = {s_: sorted(k for k in ks if k and k // E5 == vm) for s_, ks in keys.items()}
        vc_name = {'zj': 'nzj', 'sd': 'nsd', 'gj': 'ngj', 'za': 'nza', 'zd': 'nzd', 'zx': 'nzx', 'sg': 'nsg', 'dep': 'fdep', 'int': 'fint',
                   'cl': 'fcl', 'ye': 'fye'}
        self.vc = {s_: self.pm(vc_name[s_]) for s_ in vc_name}
        n_ok_sg = sum(1 for s in self.sg if s['vl'])
        H = []
        L0 = 0
        cum = 0
        for t, s_, n in HDR:
            for k in range(1, n + 1):
                h = dict(t=t, k=k)
                if t <= 7:
                    act = 1 if vm > 0 and k <= self.vc[s_] else 0
                    key = mkeys[s_][k - 1] if act else 0
                    if t == 7:
                        nn = key - vm * E5 if act else 0
                        j = next((s['j'] for s in self.sg if s['vk'] == key), 0) if act else 0
                        b7 = (N_SG - n_ok_sg + sum(1 for s in self.sg if s['vl'] and s['vl'] < (vm * 1000 + nn) * 10000)) if act else 0
                    else:
                        nn, b7 = 0, 0
                        j = key - vm * E5 if act else 0
                else:
                    act = 1 if self.vc[s_] == 1 else 0
                    key = nn = j = b7 = 0
                h.update(act=act, key=key, j=j, nn=nn, b7=b7, zi=1 if t == 1 else 2)
                base = {1: 0, 2: 0, 3: self.pm('bgj'), 4: self.pm('bza'), 5: self.pm('bzd'), 6: self.pm('bzx'), 7: self.pm('bsg'),
                        8: self.pm('bsys'), 9: self.pm('bsys') + self.pm('fdep'), 10: self.pm('bsys') + self.pm('fdep') + self.pm('fint'),
                        11: self.pm('bsys') + self.pm('fdep') + self.pm('fint') + self.pm('fcl')}[t]
                h['no'] = base + (k if t <= 7 else 1) if act else 0
                h['zk'] = h['zi'] * 10000 + h['no'] if act else 0
                a = [0, 0, 0, 0]
                kz = [0, 0, 0, 0]
                if t <= 6 and act:
                    vals, ks = self._src_vals(t, j)
                    for qq in range(len(vals)):
                        a[qq], kz[qq] = vals[qq], ks[qq]
                for qq in range(4):
                    h[f'a{qq + 1}'] = a[qq]
                h['nd'] = sum(1 for x in a if x > 0.005)
                for qq in range(4):
                    x = a[qq]
                    if x > 0.005:
                        h[f'p{qq + 1}'] = sum(1 for y in a[:qq] if y > 0.005) + 1
                    elif x < -0.005:
                        h[f'p{qq + 1}'] = h['nd'] + sum(1 for y in a[:qq] if y < -0.005) + 1
                    else:
                        h[f'p{qq + 1}'] = 0
                # lines of this voucher in display order: (kk, vv, memo)
                lines = []
                if act and t <= 6:
                    order = sorted([qq for qq in range(4) if abs(a[qq]) > 0.005], key=lambda qq: h[f'p{qq + 1}'])
                    lines = [[kz[qq], a[qq], None] for qq in order]
                elif act and t == 7:
                    gk = vm * 1000 + nn
                    lines = [[s['lk'], s['val'], tr(s['memo'])] for s in self.sg if s['gk'] == gk and s['ok']]
                elif act:
                    lines = [[p['k'], p['v'], p['memo']] for p in self.PS if p['sec'] == t - 7 and p['nz'] == 1]
                if t <= 6:
                    h['nl'] = sum(1 for x in a if abs(x) > 0.005) if act else 0
                elif t == 7:
                    h['nl'] = self.sg[j - 1]['gn'] if act else 0
                else:
                    h['nl'] = sum(1 for p in self.PS if p['sec'] == t - 7 and p['nz'] == 1) if act else 0
                h['L0'] = L0
                L0 += h['nl']
                if not act:
                    h['dt'] = 0
                elif t == 1:
                    h['dt'] = self.zj[j - 1]['du']
                elif t == 2:
                    h['dt'] = self.sd[j - 1]['du']
                elif t == 3:
                    h['dt'] = self.gj[j - 1]['du']
                elif t == 4:
                    h['dt'] = serial(self.zca[j - 1]['bdu'])
                elif t == 5:
                    h['dt'] = self.zca[j - 1]['dd']
                elif t == 7:
                    h['dt'] = self.sg[j - 1]['du']
                else:
                    h['dt'] = self.pm('me')
                if not act:
                    memo = ''
                elif t == 1:
                    memo = self.zjmemo(self.zj[j - 1])
                elif t == 2:
                    memo = tr(self.sd[j - 1]['memo'])
                elif t == 3:
                    mu = self.gj[j - 1]['mu']
                    memo = f'购电 {mu.year}年{mu.month}月电费'
                elif t in (4, 5):
                    z = self.zca[j - 1]
                    memo = f'{"资产入账" if t == 4 else "资产处置"} {tr(z["no"])} {tr(z["name"])}'
                elif t == 6:
                    memo = '跨月费用转入本月：' + self.zjmemo(self.zj[j - 1])
                elif t == 7:
                    memo = tr(self.sg[j - 1]['memo'])
                else:
                    memo = {8: '计提本月折旧、摊销', 9: '计提本月借款利息', 10: '结转本月损益', 11: '年末结转本年利润、股东取款分红'}[t]
                h['memo'] = memo
                for ln in lines:
                    if ln[2] is None:
                        ln[2] = memo
                h['lines'] = lines
                h['vno'] = (('记-' if h['zi'] == 1 else '转-') + f'{h["no"]:03d}') if act else ''
                cum += act
                h['cum'] = cum
                H.append(h)
        vnos = [h['vno'] for h in H if h['act']]
        for idx, h in enumerate(H):
            h['lst'] = vnos[idx] if idx < len(vnos) else ''
        self.H = H

    # ------------------------------------------------------------ 科目代码、名称
    def kcode(self, k):
        if k <= 0:
            return ''
        r = self.KD[int(k // 1000) - 1]
        return r['code'] if r['act'] else ''

    def aux_name(self, ki, a):
        ax = self.K[ki - 1]['ax']
        if ax == 0:
            return ''
        if ax == 1:
            return self.W[a - 1]['name'] if 1 <= a <= len(self.W) else ''
        if ax == 2:
            return self.A[a - 1]['name'] if 1 <= a <= len(self.A) else ''
        if ax == 3:
            return ZC_KINDS[a - 1] if 1 <= a <= len(ZC_KINDS) else ''
        if ax == 4:
            z = self.Z[a - 1] if 1 <= a <= len(self.Z) else None
            return f'{z["no"]} {z["name"]}' if z else ' '
        if ax == 5:
            return self.DK[a - 1]['no'] if 1 <= a <= len(self.DK) else ''
        if a < AUX_CAT0:
            return PL_AUX.get(a, '')
        c = self.LB[a - AUX_CAT0 - 1] if a - AUX_CAT0 <= len(self.LB) else None
        return c['name'] if c else ''

    def kname(self, k):
        if k <= 0:
            return ''
        ki = int(k // 1000)
        a = k - ki * 1000
        base = self.KD[ki - 1]['name'] if self.KD[ki - 1]['act'] else ''
        return base + ('—' + self.aux_name(ki, a) if a > 0 else '')

    # ------------------------------------------------------------ 科目余额表
    def _kmb(self):
        shown = sorted([r for r in self.KD if r['shw'] == 1], key=lambda r: r['sk'])
        self.KB_rows = shown
        L1 = [r for r in self.KD if r['typ'] == 1 and r['lvl'] == 1 and r['act'] == 1]
        tot = dict(C=sum(r['tb'] for r in L1 if r['tb'] > 0), D=sum(-r['tb'] for r in L1 if r['tb'] < 0), E=sum(r['xdm'] for r in L1),
                   F=sum(r['xcm'] for r in L1), G=sum(r['xdy'] for r in L1), H=sum(r['xcy'] for r in L1),
                   I=sum(r['te'] for r in L1 if r['te'] > 0), J=sum(-r['te'] for r in L1 if r['te'] < 0))
        self.KB_tot = tot
        d = [rnd(tot[a] - tot[b]) for a, b in (('C', 'D'), ('E', 'F'), ('G', 'H'), ('I', 'J'))]
        if all(abs(x) < 0.005 for x in d):
            self.KB_a3 = '借贷平衡（期初、本月、本年、期末的借方合计都等于贷方合计）'
        else:
            self.KB_a3 = f'借贷不平：期初差 {money2(d[0])}，本月差 {money2(d[1])}，本年差 {money2(d[2])}，期末差 {money2(d[3])}'

    # ------------------------------------------------------------ 明细账
    def _mx(self):
        S = self.sel
        t = tr(S.get('b3'))
        d3 = tr(S.get('d3'))
        lead = t.split(' ')[0] if t else ''
        try:
            cn = float(lead) * (100 if len(lead) == 4 else 1) if len(lead) in (4, 6) else -1
        except ValueError:
            cn = -1
        km = 0
        if t:
            km = next((r['n'] for r in self.KD[:N_KM] if r['cn'] == cn and r['act']), 0) or \
                next((r['n'] for r in self.KD[:N_KM] if r['name'] == t and r['act']), -1)
        ax = self.K[km - 1]['ax'] if km > 0 else 0
        if d3 == '':
            aux = 0
        else:
            def find(names):
                return next((i for i, x in enumerate(names, 1) if x == d3), None)
            if ax == 0:
                aux = -1
            elif ax == 1:
                aux = find([w['name'] for w in self.W])
            elif ax == 2:
                aux = find([a['name'] for a in self.A])
            elif ax == 3:
                aux = find(ZC_KINDS)
            elif ax == 4:
                aux = find([z['no'] for z in self.Z]) or find([z['name'] for z in self.Z])
            elif ax == 5:
                aux = find([dk['no'] for dk in self.DK])
            else:
                aux = find([PL_AUX[i] for i in range(1, AUX_CAT0)])
                if aux is None:
                    f = find([c['name'] for c in self.LB])
                    aux = f + AUX_CAT0 if f else None
            aux = -1 if aux is None else aux
        pl = 1 if SYS['rev'] <= km <= SYS['itax'] else 0
        f3, h3 = S.get('f3'), S.get('h3')
        mx_s = serial(f3) if f3 else max(serial(self.open), serial(D(self.y, 1, 1)))
        mx_e = serial(h3) if h3 else serial(self.month_end)
        ok = 1 if km > 0 and aux >= 0 and mx_s <= mx_e else 0
        ms = self.mon(from_serial(mx_s))
        me_ = self.mon(from_serial(mx_e))
        mst = serial(D(from_serial(mx_s).year, from_serial(mx_s).month, 1))
        self.mx = dict(km=km, ax=ax, aux=aux, pl=pl, s=mx_s, e=mx_e, ok=ok, ms=ms, me=me_, mst=mst, t=t, d3=d3)
        sset = {r['n'] for r in self.KD[:N_KM] if ok and r['act'] and (r['n'] == km or r['par'] == km)}
        self.mx['set'] = sset
        match = lambda k: int(k // 1000) in sset and (aux == 0 or k - int(k // 1000) * 1000 == aux)
        # 来源分录：选中的＝日期×100000＋序号
        src = []
        for x in self.L:
            if ok and x['k'] > 0 and abs(x['v']) >= 0.005 and match(x['k']):
                src.append((int(x['dt']) * E5 + x['seq'], x))
        self.mx_src = src
        # 每个月末的系统分录
        sk = lambda key: SYS[key] in sset
        V = {}
        for m in range(1, N_MON + 1):
            Y = self.Y[m]
            in_rng = ms <= m <= me_
            srcm = sum(x['v'] for key_, x in src if x['m'] == m) if ok and pl and in_rng else 0
            dep = 0
            if sk('accd'):
                dep += -(Y['dep'] if aux == 0 else (Y[f'dk{aux}'] if 1 <= aux <= len(ZC_FA) else 0))
            if sk('lt'):
                dep += -Y['amo'] if aux == 0 else 0
            if sk('ppd'):
                dep += -Y['ppd'] if aux == 0 else 0
            for key, plk, _n in (('cogs', 1, ''), ('adm', 2, ''), ('sell', 3, '')):
                if sk(key):
                    d1, d2, d3_ = (Y[f'd{g}{plk}'] for g in (1, 2, 3))
                    dep += d1 + d2 + d3_ if aux == 0 else (d1 if aux == 5 else d2 if aux == 6 else d3_ if aux == 7 else 0)
            intr = 0
            if sk('fin'):
                intr += Y['intx'] if aux in (0, 8) else 0
            if sk('int'):
                intr += -(Y['intx'] if aux == 0 else (self.DK[aux - 1]['a'][m] if 1 <= aux <= len(self.DK) else 0))
            v1 = rnd(dep) if ok else 0
            v2 = rnd(intr) if ok else 0
            v3 = ((-rnd(srcm + v1 + v2) if pl and in_rng else 0) + (Y['plnet'] if sk('ytd') else 0)) if ok else 0
            v4 = ((-Y['yt'] if sk('ytd') else 0) + (Y['yt'] if sk('re') else 0)) if ok else 0
            v5 = ((Y['yd'] if sk('re') else 0) + ((-Y['yd'] if aux == 0 else 0) if sk('div') else 0)) if ok else 0
            me_ser = serial(self.me(m))
            V[m] = dict(me=me_ser, srcm=srcm, v=[v1, v2, v3, v4, v5])
        self.mxv = V
        sysk = []
        for m, x in V.items():
            for vt in range(1, VT_N + 1):
                if abs(x['v'][vt - 1]) > 0.005:
                    sysk.append((x['me'] * E5 + 90000 + vt, m, vt))
        self.mx_sys = sysk
        # 期初底稿每一行是不是选的科目
        self.mxq = [(v if ok and k > 0 and match(k) else 0) for k, v, _p in self.Q]
        s1, e1 = mx_s * E5, (mx_e + 1) * E5
        mst1 = mst * E5
        if not ok:
            op = 0
        elif pl:
            op = rnd(sum(x['v'] for key_, x in src if mst1 <= key_ < s1))
        else:
            op = rnd(sum(self.mxq) + sum(x['v'] for key_, x in src if 0 < key_ < s1) +
                     sum(V[m]['v'][vt - 1] for key_, m, vt in sysk if key_ < s1))
        allk = sorted([key_ for key_, x in src] + [key_ for key_, m, vt in sysk])
        inr = [key_ for key_ in allk if s1 <= key_ < e1]
        per = lambda sgn: (sum(x['v'] for key_, x in src if s1 <= key_ < e1 and sgn(x['v'])) +
                           sum(V[m]['v'][vt - 1] for key_, m, vt in sysk if s1 <= key_ < e1 and sgn(V[m]['v'][vt - 1])))
        self.mx.update(op=op, dr=rnd(per(lambda v: v > 0)) if ok else 0, cr=rnd(-per(lambda v: v < 0)) if ok else 0, n=len(inr) if ok else 0,
                       before=sum(1 for key_ in allk if key_ < s1) if ok else 0)
        srcmap = {key_: x for key_, x in src}
        sysmap = {key_: (m, vt) for key_, m, vt in sysk}
        rows = []
        bal = op
        for key_ in inr[:min(N_MXL_, len(inr))]:
            dtv = key_ // E5
            if key_ in sysmap:
                m, vt = sysmap[key_]
                amt = V[m]['v'][vt - 1]
                kk = km * 1000 + max(0, aux)
                p = self.PM[m]
                no = p['bsys'] + {1: 1, 2: p['fdep'] + 1, 3: p['fdep'] + p['fint'] + 1, 4: p['fdep'] + p['fint'] + p['fcl'] + 1,
                                  5: p['fdep'] + p['fint'] + p['fcl'] + 1}[vt]
                vno = f'转-{no:03d}'
                memo = VT_MEMO[vt - 1]
            else:
                x = srcmap[key_]
                amt, kk = x['v'], x['k']
                vno, memo = self.mx_vno_memo(x)
            bal = rnd(bal + amt)
            rows.append(dict(key=key_, dt=dtv, amt=amt, kk=kk, vno=vno, memo=memo, bal=bal))
        self.mx_rows = rows

    def mx_vno_memo(self, x):
        s_, i, q = x['src'], x['row'], x['q']
        cntk = lambda keys, mm, rw: sum(1 for k in keys if k and mm * E5 < k <= mm * E5 + rw)
        z = lambda no: f'转-{no:03d}'
        if s_ == 'sd':
            r = self.sd[i - 1]
            m = r['mi']
            return z(cntk([y['vk'] for y in self.sd], m, i)), tr(r['memo'])
        if s_ == 'gj':
            g = self.gj[i - 1]
            m = g['mi']
            return z(self.PM[m]['bgj'] + cntk([y['vk'] for y in self.gj], m, i)), f'购电 {g["mu"].year}年{g["mu"].month}月电费'
        if s_ == 'zc':
            a = self.zca[i - 1]
            nm_ = f'{tr(a["no"])} {tr(a["name"])}'
            if q <= 2:
                m = a['bi']
                return z(self.PM[m]['bza'] + cntk([y['vkA'] for y in self.zca], m, i)), '资产入账 ' + nm_
            m = a['di']
            return z(self.PM[m]['bzd'] + cntk([y['vkC'] for y in self.zca], m, i)), '资产处置 ' + nm_
        if s_ == 'zj':
            r = self.zj[i - 1]
            zm = tr(r['memo'])
            if q <= 2:
                return r['vno'], (zm if zm else tr(r['cat']))
            m = r['gi']
            return z(self.PM[m]['bzx'] + cntk([y['vkC'] for y in self.zj], m, i)), '跨月费用转入：' + zm
        s = self.sg[i - 1]
        m = s['mi']
        return z(self.PM[m]['bsg'] + cntk([y['vk'] for y in self.sg], m, s['nn'])), tr(s['memo'])

    # ------------------------------------------------------------ 凭证列表、记账凭证用的
    def voucher_lines(self):
        out = []
        for idx, h in enumerate(self.H):
            if not h['act']:
                continue
            for l, (kk, vv, memo) in enumerate(h['lines'], 1):
                out.append(dict(h=idx, l=l, kk=kk, vv=vv, memo=memo))
        return out

    def pz_pick(self):
        t = tr(self.sel.get('h2'))
        if t == '':
            return next((idx for idx, h in enumerate(self.H) if h['cum'] == 1), None)
        num = t.replace('记', '').replace('转', '').replace('-', '').replace('－', '').replace(' ', '')
        try:
            num = float(num)
        except ValueError:
            num = 0
        zi = 2 if t.startswith('转') else 1
        return next((idx for idx, h in enumerate(self.H) if h['zk'] == zi * 10000 + num), None)


from ledger115 import D0 as LG_D0
from report115d import N_MXL as N_MXL_
