"""The report-book half of the A013 门窗业 model: for one look of the 首页 (year / month, the two 对账单 selections) it works out the
hidden 底稿 and every visible report cell from tmodelmc.Book, and check_report() compares them with the recalculated merged copy."""
from tmodelmc import *
from rbasemc import (ROWS, HOME, PL, BS, DB_, WG, KDZ, GDZ, ZB, FY, JHH, XSH, ZJB, TZH, MD, WD, XD, AD, ZD, D0, L_CUS, L_SUP, L_PER,
                     L_ST, N_WLR, N_ACCR, N_GDR, N_XSR, N_CATR, N_XMR, PERIODS, PCOL)
import ledgermc as LG
from ledgermc import MD_LINES, MD_ROW, EXP_ITEMS, ZDc, WDc, XDc, ADc
import reportmc as RP
from reportmc import PL_SPEC, PL_PERIODS, DB_LEFT, DB_RIGHT, ENTRY_TIPS
import reportmc2 as RP2
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI


def money_txt(x):
    return f'{xr(x):,.2f}'


class View:
    def __init__(self, book, view):
        b = self.b = book
        self.view = view
        ly = b.last_ym
        y = view.get('year')
        m = view.get('month')
        self.Y = int(y) if isnum(y) and 2000 <= y <= 2100 else ly // 100
        self.M = int(m) if isnum(m) and 1 <= m <= 12 else ly % 100
        Y, M = self.Y, self.M
        self.me = mdate(Y, M + 1, 0)
        self.mb = mdate(Y, M, 0)
        self.y0p = mdate(Y, 1, 0)
        self.e0 = b.open - dt.timedelta(days=1)
        self.y0 = max(self.y0p, self.e0)
        self.sel_mi = Y * 12 + M
        self.periods = {}
        for p in PERIODS:
            if p == '本月':
                lo, hi = self.mb, self.me
            elif p == '本年':
                lo, hi = self.y0p, self.me
            elif p == '开账以来':
                lo, hi = self.e0, self.me
            elif p == '年前':
                lo, hi = self.e0, max(self.y0p, self.e0)
            else:
                mm = int(p[:-1])
                lo, hi = mdate(Y, mm, 0), mdate(Y, mm + 1, 0)
            self.periods[p] = (lo, hi)
        self._zd()
        self._wd()
        self._xd()
        self._ad()
        self._md()

    # ------------------------------------------------------------------ helpers
    def inp(self, x, lo, hi):
        return x['date_u'] and lo < x['date_u'] <= hi

    def upto(self, x, t):
        return x['date_u'] and x['date_u'] <= t

    def bal(self, j, t):
        b = self.b
        v = b.acc[j - 1]['open_u'] + sum(x['net'] for x in b.zj if x['acct_i'] == j and self.upto(x, t))
        v -= sum(x['net'] for x in b.zj if x['peer_t'] == j and self.upto(x, t))
        return xr(v)

    def flows(self, j, lo, hi):
        b = self.b
        rows = [x for x in b.zj if self.inp(x, lo, hi)]
        inn = sum(x['net'] for x in rows if x['acct_i'] == j and x['net'] > 0) - sum(x['net'] for x in rows if x['peer_t'] == j and x['net'] < 0)
        out = -sum(x['net'] for x in rows if x['acct_i'] == j and x['net'] < 0) + sum(x['net'] for x in rows if x['peer_t'] == j and x['net'] > 0)
        return xr(inn), xr(out)

    # ------------------------------------------------------------------ 账户底稿
    def _zd(self):
        b = self.b
        self.zd = []
        kk = kp = 0
        for j in range(1, N_ACCR + 1):
            a = b.acc[j - 1] if j <= len(b.acc) else None
            r = {'j': j, 'name': sx(a.get('name')) if a else '', 'type': a['type_i'] if a else 0, 'holder': (a.get('holder') or '') if a else '',
                 'first': a['first'] if a else 0}
            f = r['first']
            g = lambda v: v if f else 0
            r['open'] = g(a['open_u'] if a else 0)
            r['b_y0'] = g(self.bal(j, self.y0)) if a else 0
            r['b_mb'] = g(self.bal(j, max(self.mb, self.e0))) if a else 0
            r['b_me'] = g(self.bal(j, self.me)) if a else 0
            im, om = self.flows(j, self.mb, self.me) if a else (0, 0)
            iy, oy = self.flows(j, self.y0, self.me) if a else (0, 0)
            r.update(in_m=g(im), out_m=g(om), in_y=g(iy), out_y=g(oy))
            for m in range(1, 13):
                r[f'm{m}'] = g(self.bal(j, mdate(self.Y, m + 1, 0))) if a else 0
            t = r['type']
            for p, bb in (('me', r['b_me']), ('y0', r['b_y0']), ('e0', r['open'])):
                r[f'cash_{p}'] = max(0, bb) if t == AT['个人保管'] else (0 if t == AT['个人垫付'] else bb)
                r[f'recv_{p}'] = max(0, bb) if t == AT['个人垫付'] else 0
                r[f'dz_{p}'] = max(0, -bb) if t == AT['个人垫付'] else 0
                r[f'gq_{p}'] = max(0, -bb) if t == AT['个人保管'] else 0
            r['k'] = 1 if f else 0
            kk += r['k']
            r['lk'] = kk
            r['yp'] = 1 if f and t in (AT['个人保管'], AT['个人垫付']) else 0
            kp += r['yp']
            r['kpp'] = kp
            self.zd.append(r)

    # ------------------------------------------------------------------ 往来底稿
    def _wd(self):
        b = self.b
        me, y0, y0p = self.me, self.y0, self.y0p
        ye = D(self.Y, 12, 31)
        self.wd = []
        cnt = dict(kc=0, ks=0, kp=0, kcy=0, ksy=0, kac=0, kas=0)
        for i in range(1, N_WLR + 1):
            p = b.wl[i - 1] if i <= len(b.wl) else None
            r = {'i': i, 'name': sx(p.get('name')) if p else '', 'type': p['type_i'] if p else 0, 'first': p['first'] if p else 0,
                 'proj': (p.get('proj') or '') if p else ''}
            f = r['first']
            sup = r['type'] == PT['供应商']
            if not f:
                for k in WDc:
                    r.setdefault(k, 0)
                r['st'] = ''
                r['days'] = ''
            else:
                r.update(h0=p['h0'], o0=p['o0'], l0=p['l0'], h_me=b.h_at(i, me), o_me=b.o_at(i, me), l_me=b.l_at(i, me),
                         h_y0=b.h_at(i, y0), o_y0=b.o_at(i, y0), l_y0=b.l_at(i, y0))
                xs_, jh_, zj_ = b.xs, b.jh, b.zj
                rev = sum(x['rev'] for x in zj_ if x['party_i'] == i and self.upto(x, me))
                buyc = sum(x['buy'] for x in zj_ if x['party_i'] == i and self.upto(x, me))
                r['sale'] = xr(sum(x['amt_u'] for x in xs_ if x['pi'] == i and self.upto(x, me)) + rev)
                r['recv'] = xr(-sum(x['hf'] for x in zj_ if x['pid'] == i and x['sts'] == 1 and self.upto(x, me)) + rev)
                r['buy'] = xr(sum(x['amt_u'] for x in jh_ if x['pi'] == i and self.upto(x, me)) + buyc)
                r['paid'] = xr(sum(x['hf'] for x in zj_ if x['pid'] == i and x['sts'] == 2 and self.upto(x, me)) + buyc)
                r['spos'] = xr(sum(x['pos'] for x in xs_ if x['pi'] == i and self.upto(x, me)))
                r['pool'] = xr(r['spos'] - r['h_me'])
                act = (r['h0'] != 0 or r['o0'] != 0 or r['l0'] != 0 or any(x['pi'] == i and x['ok'] and self.upto(x, me) for x in xs_)
                       or any(x['pi'] == i and x['ok'] and self.upto(x, me) for x in jh_)
                       or any(x['party_i'] == i and x['ok'] and self.upto(x, me) for x in zj_))
                r['act'] = 1 if act else 0
                r['ysale'] = xr(sum(x['amt_u'] for x in xs_ if x['pi'] == i and self.inp(x, y0p, ye)) +
                                sum(x['rev'] for x in zj_ if x['party_i'] == i and self.inp(x, y0p, ye)))
                r['ybuy'] = xr(sum(x['amt_u'] for x in jh_ if x['pi'] == i and self.inp(x, y0p, ye)) +
                               sum(x['buy'] for x in zj_ if x['party_i'] == i and self.inp(x, y0p, ye)))
            hm = r['h_me']
            for pp, hh, oo, ll in (('me', r['h_me'], r['o_me'], r['l_me']), ('y0', r['h_y0'], r['o_y0'], r['l_y0']),
                                   ('e0', r['h0'], r['o0'], r['l0'])):
                r[f'ar_{pp}'] = 0 if sup else max(0, hh)
                r[f'dep_{pp}'] = 0 if sup else max(0, -hh)
                r[f'pre_{pp}'] = max(0, hh) if sup else 0
                r[f'ap_{pp}'] = max(0, -hh) if sup else 0
                r[f'orc_{pp}'] = max(0, oo) + max(0, -ll)
                r[f'opy_{pp}'] = max(0, -oo)
                r[f'loan_{pp}'] = max(0, ll)
            self.wd.append(r)
        # 销售底稿 needs the pools first; 'old' needs 销售底稿
        self._xd()
        for r in self.wd:
            i, f = r['i'], r['first']
            if not f:
                r['old'] = 0
                r['days'] = ''
                r['st'] = ''
                for k in ('yc', 'ys', 'yp', 'ycy', 'ysy', 'ac', 'as_'):
                    r[k] = 0
            else:
                sup = r['type'] == PT['供应商']
                hm = r['h_me']
                if sup or hm <= 0.005:
                    r['old'] = 0
                elif r['pool'] < -0.005:
                    r['old'] = b.open
                else:
                    c = [x['date'] for x in self.xd if x['cus'] == i and x['left'] > 0.005]
                    r['old'] = min(c) if c else 0
                r['days'] = (self.me - r['old']).days if r['old'] else ''
                if sup:
                    r['st'] = '未付清' if hm < -0.005 else ('预付' if hm > 0.005 else ('已结清' if r['act'] else ''))
                elif hm > 0.005:
                    r['st'] = '要跟进' if (r['old'] and r['days'] > b.follow) else '未收清'
                elif hm < -0.005:
                    r['st'] = '预收订金'
                else:
                    r['st'] = '已结清' if r['act'] else ''
                cus_act = r['h0'] != 0 or abs(r['sale']) > 0.005 or abs(r['recv']) > 0.005 or abs(hm) > 0.005
                sup_act = r['h0'] != 0 or abs(r['buy']) > 0.005 or abs(r['paid']) > 0.005 or abs(hm) > 0.005
                per_act = (r['o0'] != 0 or r['l0'] != 0 or abs(r['o_me']) > 0.005 or abs(r['l_me']) > 0.005 or
                           any(x['pid'] == i and x['hf'] == 0 and x['ok'] and self.upto(x, self.me) for x in b.zj))
                r['yc'] = 1 if (not sup and cus_act) else 0
                r['ys'] = 1 if (sup and sup_act) else 0
                r['yp'] = 1 if per_act else 0
                r['ycy'] = 1 if abs(r['ysale']) > 0.005 else 0
                r['ysy'] = 1 if abs(r['ybuy']) > 0.005 else 0
                r['ac'] = 1 if (not sup and (r['h0'] != 0 or any(x['pi'] == i and x['ok'] for x in b.xs) or
                                             any(x['party_i'] == i and x['sts'] == 1 for x in b.zj))) else 0
                r['as_'] = 1 if (sup and (r['h0'] != 0 or any(x['pi'] == i and x['ok'] for x in b.jh) or
                                          any(x['party_i'] == i and x['sts'] == 2 for x in b.zj))) else 0
            for k, kk in (('yc', 'kc'), ('ys', 'ks'), ('yp', 'kp'), ('ycy', 'kcy'), ('ysy', 'ksy'), ('ac', 'kac'), ('as_', 'kas')):
                cnt[kk] += r[k]
                r[kk] = cnt[kk]
        names = [r['name'] for r in self.wd]
        lc = [r['name'] for r in self.wd if r['ac']]
        ls = [r['name'] for r in self.wd if r['as_']]
        for k, r in enumerate(self.wd):
            r['lc'] = lc[k] if k < len(lc) else ''
            r['ls'] = ls[k] if k < len(ls) else ''

    # ------------------------------------------------------------------ 销售底稿
    def _xd(self):
        b = self.b
        if getattr(self, 'xd', None) is not None and len(self.xd) == N_XSR:
            return
        self.xd = []
        for k in range(1, N_XSR + 1):
            x = b.xs[k - 1] if k <= len(b.xs) else None
            r = {'k': k, 'cus': x['pi'] if x else 0, 'date': x['date_u'] if x else 0, 'pos': x['pos'] if x else 0, 'ear': x['ear'] if x else 0}
            inn = r['pos'] > 0 and r['cus'] > 0 and r['date'] and r['date'] <= self.me
            r['inn'] = 1 if inn else 0
            r['pool'] = self.wd[r['cus'] - 1]['pool'] if inn else 0
            r['alloc'] = xr(max(0, min(r['pos'], r['pool'] - r['ear']))) if inn else 0
            r['left'] = xr(r['pos'] - r['alloc']) if inn else 0
            self.xd.append(r)

    # ------------------------------------------------------------------ 资产底稿
    def _ad(self):
        b = self.b
        self.ad = []
        kk = 0
        for k in range(1, N_GDR + 1):
            a = b.gd[k - 1] if k <= len(b.gd) else None
            ok = a['ok'] if a else 0
            r = {'k': k, 'ok': ok}
            for key, ek in (('src', 'src_i'), ('rd', 'rd'), ('dd', 'dd_u'), ('cost', 'cost_u'), ('pu', 'pu'), ('D', 'D'), ('s0', 's0'),
                            ('last', 'last'), ('dm', 'dm'), ('R', 'R'), ('adj', 'adj'), ('due0', 'due0')):
                r[key] = (a[ek] if ok else 0) if a else 0
            r['dval'] = N(a.get('dval')) if (a and ok and a['dd_u']) else 0
            for m in range(13):
                r[f'cm{m}'] = cum_after(self.Y * 12 + m, a) if ok else 0
            cm_me = r[f'cm{self.M}']
            cm_y0 = r['cm0'] if self.y0p >= self.e0 else 0
            for p, dd, cm in (('me', self.me, cm_me), ('y0', self.y0, cm_y0)):
                ob = 1 if (ok and (r['src'] != 2 or (r['rd'] and r['rd'] <= dd)) and (not r['dd'] or r['dd'] > dd)) else 0
                r[f'ob_{p}'] = ob
                r[f'cost_{p}'] = ob * r['cost']
                r[f'acc_{p}'] = ob * xr(r['pu'] + cm)
                paid = sum(x['af'] for x in b.zj if x['asset_i'] == k and self.upto(x, dd))
                r[f'pay_{p}'] = xr(r['due0'] + (r['cost'] if r['src'] == 2 and r['rd'] and r['rd'] <= dd else 0) -
                                   (r['dval'] if r['dd'] and r['dd'] <= dd else 0) - paid) if ok else 0
            r['cost_e0'] = r['cost'] if (ok and r['src'] != 2) else 0
            r['acc_e0'] = r['pu'] if (ok and r['src'] != 2) else 0
            r['pay_e0'] = r['due0'] if ok else 0
            for p in ('me', 'y0', 'e0'):
                r[f'apay_{p}'] = max(0, r[f'pay_{p}'])
                r[f'aprc_{p}'] = max(0, -r[f'pay_{p}'])
            r['dep_m'] = xr(cm_me - r[f'cm{self.M - 1}'])
            r['dep_y'] = xr(cm_me - r['cm0'])
            kk += ok
            r['kk'] = kk
            self.ad.append(r)
        self.cmtot = [xr(sum(r[f'cm{m}'] for r in self.ad)) for m in range(13)]

    # ------------------------------------------------------------------ 月度底稿
    def _md(self):
        b = self.b
        self.md = {}
        pi = {n: i + 1 for i, (n, _g) in enumerate(PL_ITEMS)}
        for p, (lo, hi) in self.periods.items():
            v = {}
            zj = [x for x in b.zj if self.inp(x, lo, hi)]
            xs = [x for x in b.xs if self.inp(x, lo, hi)]
            jh = [x for x in b.jh if self.inp(x, lo, hi)]
            v['rev_cash'] = xr(sum(x['rev'] for x in zj))
            v['rev_credit'] = xr(sum(x['amt_u'] for x in xs))
            v['rev'] = v['rev_cash'] + v['rev_credit']
            v['buy_cash'] = xr(sum(x['buy'] for x in zj))
            v['buy_credit'] = xr(sum(x['amt_u'] for x in jh))
            v['st_lo'] = b.stock_at(lo)
            v['st_hi'] = b.stock_at(hi)
            v['dst'] = xr(v['st_hi'] - v['st_lo'])
            v['mat'] = xr(v['buy_cash'] + v['buy_credit'] - v['dst'])
            for k in range(1, len(PL_ITEMS) + 1):
                v[f'it{k}'] = xr(sum(x['plv'] for x in zj if x['pli'] == k))
            ct = self.cmtot
            if p == '本月':
                dep = ct[self.M] - ct[self.M - 1]
            elif p == '本年':
                dep = ct[self.M] - ct[0]
            elif p == '开账以来':
                dep = ct[self.M]
            elif p == '年前':
                dep = ct[0]
            else:
                m = int(p[:-1])
                dep = ct[m] - ct[m - 1]
            v['dep'] = xr(dep)
            gs = [a for a in b.gd if a['ok'] and a['dd_u'] and lo < a['dd_u'] <= hi]
            v['gain'] = xr(sum(a['gain'] for a in gs if a['gain'] > 0))
            v['loss'] = xr(-sum(a['gain'] for a in gs if a['gain'] < 0))
            it = lambda n: v[f'it{pi[n]}']
            v['cost'] = v['mat'] + it('人工（工资）') + it('安装外包') + it('其他成本')
            v['gp'] = v['rev'] - v['cost']
            v['gpr'] = '' if abs(v['rev']) < 0.005 else v['gp'] / v['rev']
            v['sales_exp'] = it('运费物流') + it('销售返利') + it('广告宣传')
            v['admin_exp'] = sum(it(n) for n in ('伙食生活', '房租', '水电', '通讯网费', '办公', '招待', '差旅交通', '维修', '证照税费',
                                                 '其他管理费用')) + v['dep']
            v['fin'] = it('财务费用')
            v['op'] = v['gp'] - v['sales_exp'] - v['admin_exp'] - v['fin']
            v['oi'] = -it('卖废料') - it('其他收入') + v['gain']
            v['oe'] = it('营业外支出') + v['loss']
            v['tp'] = v['op'] + v['oi'] - v['oe']
            v['tax'] = it('所得税费用')
            v['np'] = v['tp'] - v['tax']
            v['c_buy_cash'] = xr(sum(x['cmp'] for x in zj if x['dbk'] == DB['进货']))
            v['c_buy_credit'] = v['buy_credit']
            for k in EXP_ITEMS:
                v[f'c_exp{k}'] = xr(sum(x['cmp'] for x in zj if x['dbk'] == DB['支出'] and x['pli'] == k))
            tot_exp = sum(v[f'c_exp{k}'] for k in EXP_ITEMS)
            v['c_exp_other'] = xr(sum(x['cmp'] for x in zj if x['dbk'] == DB['支出']) - tot_exp)
            v['c_exp'] = tot_exp + v['c_exp_other']
            if b.fa_cost:
                v['c_fa'] = xr(sum(a['cnew'] for a in b.gd if a['rd'] and lo < a['rd'] <= hi))
            else:
                v['c_fa'] = xr(sum(x['cmp'] for x in zj if x['dbk'] == DB['设备']))
            v['c_refund'] = xr(sum(x['refd'] for x in zj) + sum(x['neg'] for x in xs))
            v['c_left'] = v['c_buy_cash'] + v['c_buy_credit'] + v['c_exp'] + v['c_fa'] + v['c_refund']
            v['c_cash_sale'] = xr(sum(x['revg'] for x in zj))
            v['c_credit'] = xr(sum(x['pos'] for x in xs))
            v['c_paid'] = xr(sum(r['alloc'] for r in self.xd if r['date'] and lo < r['date'] <= hi))
            v['c_unpaid'] = xr(v['c_credit'] - v['c_paid'])
            v['c_sales'] = v['c_cash_sale'] + v['c_credit']
            v['c_oi'] = xr(sum(x['cmp'] for x in zj if x['dbk'] == DB['其他收入']))
            v['c_right'] = v['c_sales'] + (v['c_oi'] if b.oi_in else 0)
            v['c_diff'] = xr(v['c_right'] - v['c_left'])
            v['c_diff_oi'] = xr(v['c_sales'] + v['c_oi'] - v['c_left'])
            v['c_pend_in'] = xr(sum(x['pend'] for x in zj if x['pend'] > 0))
            v['c_pend_out'] = xr(-sum(x['pend'] for x in zj if x['pend'] < 0))
            v['c_rc_cash'] = xr(sum(x['crc'] for x in zj if x['way_i'] == 1))
            v['c_rc_bank'] = xr(sum(x['crc'] for x in zj if x['way_i'] == 2))
            v['c_rc_none'] = xr(sum(x['crc'] for x in zj if x['way_i'] == 0))
            v['c_rc'] = v['c_rc_cash'] + v['c_rc_bank'] + v['c_rc_none']
            v['_lo'], v['_hi'] = lo, hi
            self.md[p] = v

    # ------------------------------------------------------------------ 资产负债表
    def bs(self):
        b = self.b
        out = {}
        dates = {'me': self.me, 'y0': self.y0, 'e0': self.e0}
        prof = {'me': self.md['开账以来']['np'], 'y0': self.md['年前']['np'], 'e0': 0}
        for p, t in dates.items():
            v = {}
            zs = lambda k: xr(sum(r[f'{k}_{p}'] for r in self.zd))
            ws_ = lambda k: xr(sum(r[f'{k}_{p}'] for r in self.wd))
            as_ = lambda k: xr(sum(r[f'{k}_{p}'] for r in self.ad))
            pend = sum(x['pend'] for x in b.zj if self.upto(x, t))
            v['cash'] = zs('cash')
            v['ar'] = ws_('ar')
            v['pre'] = ws_('pre')
            v['orc1'] = xr(ws_('orc') + max(0, b.o_u0) + max(0, -b.l_u0))
            v['orc2'] = zs('recv')
            v['orc3'] = as_('aprc')
            v['orc4'] = xr(max(0, -pend))
            v['orc'] = v['orc1'] + v['orc2'] + v['orc3'] + v['orc4']
            v['stock'] = b.stock_at(t)
            v['fa'] = as_('cost')
            v['dep'] = as_('acc')
            v['nbv'] = v['fa'] - v['dep']
            v['ta'] = v['cash'] + v['ar'] + v['pre'] + v['orc'] + v['stock'] + v['nbv']
            v['loan'] = xr(ws_('loan') + max(0, b.l_u0))
            v['ap'] = ws_('ap')
            v['dep_r'] = ws_('dep')
            v['opy1'] = xr(ws_('opy') + max(0, -b.o_u0))
            v['opy2'] = zs('dz')
            v['opy3'] = zs('gq')
            v['opy4'] = xr(max(0, pend))
            v['opy'] = v['opy1'] + v['opy2'] + v['opy3'] + v['opy4']
            v['fap'] = as_('apay')
            v['tl'] = v['loan'] + v['ap'] + v['dep_r'] + v['opy'] + v['fap']
            inv = []
            for q in b.inv:
                if q['first']:
                    j = q['j']
                    cap = xr(sum(x['paid_u'] for x in b.tz if x['inv_i'] == j and x['ok']) +
                             sum(x['cap'] for x in b.zj if x['inv_i'] == j and self.upto(x, t)))
                    inv.append((q['name'], cap))
            v['_inv'] = inv
            v['cap'] = sum(c for _n, c in inv)
            v['ret1'] = b.plug
            v['ret2'] = xr(prof[p])
            v['ret'] = v['ret1'] + v['ret2']
            v['te'] = v['cap'] + v['ret']
            v['tle'] = v['tl'] + v['te']
            v['chk'] = xr(v['ta'] - v['tle'])
            out[p] = v
        return out

    # ------------------------------------------------------------------ 对账单
    def statement(self, kind):
        b = self.b
        kh = kind == 'kh'
        key = 'kdz' if kh else 'gdz'
        sel_spec = self.view.get(key) or (None, None, None)
        name, d0v, d1v = sel_spec
        if sx(name) == '':
            flag = 'ac' if kh else 'as_'
            cand = [r['i'] for r in self.wd if r[flag]]
            sel = cand[0] if cand else 0
        else:
            sel = match([r['name'] for r in self.wd], sx(name))
        d0 = d0v if isdate(d0v) else self.y0 + dt.timedelta(days=1)
        d1 = d1v if isdate(d1v) else self.me
        lo, hi = ser(d0) * SKM - 1, ser(d1) * SKM + SKM - 1
        lines = []
        if sel:
            src1 = b.xs if kh else b.jh
            for x in src1:
                if x['pi'] == sel and x['skey'] and lo < x['skey'] <= hi:
                    lines.append((x['skey'], 1, x))
            for x in b.zj:
                if x['party_i'] == sel and x['sts'] == (1 if kh else 2) and x['skey'] and lo < x['skey'] <= hi:
                    lines.append((x['skey'], 2, x))
        lines.sort(key=lambda t: t[0])
        sg = 1 if kh else -1
        open_ = sg * b.h_at(sel, d0 - dt.timedelta(days=1)) if sel else 0
        rows = []
        bal = open_
        for k, s, x in lines[:L_ST]:
            if s == 1:
                desc = ('销售' if kh else '进货') + ('（退货）' if x['amt_u'] < 0 else '')
                item = sx(f"{x.get('proj_v', '')} {sx(x.get('item'))}") if kh else sx(x.get('item'))
                plus, minus = x['amt_u'], ''
                note = sx(x.get('note')) if x.get('note') is not None else ''
                note = str(x.get('note')) if x.get('note') is not None else ''
            else:
                desc = sx(x['cat_v'])
                item = sx(f"{x.get('proj') or ''} {x.get('memo') or ''}")
                if kh:
                    plus = x['rev'] if x['cls'] == 2 else ''
                    minus = x['rev'] if x['cls'] == 2 else -x['hf']
                else:
                    plus = x['buy'] if x['cls'] == 6 else ''
                    minus = x['buy'] if x['cls'] == 6 else x['hf']
                acct = sx(b.acc[max(1, x['acct_i']) - 1].get('name')) if b.acc else ''
                acct = str(b.acc[max(1, x['acct_i']) - 1].get('name') or '')
                note = acct + ('' if not x.get('note') else '，' + str(x.get('note')))
            bal = xr(N(bal) + N(plus) - N(minus))
            rows.append(dict(date=day(k // SKM), desc=desc, item=item, plus=plus, minus=minus, bal=bal, note=note))
        rng = lambda x: x['date_u'] and d0 <= x['date_u'] <= d1
        if sel:
            if kh:
                plus_p = sum(x['amt_u'] for x in b.xs if x['pi'] == sel and rng(x)) + sum(x['rev'] for x in b.zj if x['party_i'] == sel and rng(x))
                minus_p = (-sum(x['hf'] for x in b.zj if x['pid'] == sel and x['sts'] == 1 and rng(x)) +
                           sum(x['rev'] for x in b.zj if x['party_i'] == sel and rng(x)))
            else:
                plus_p = sum(x['amt_u'] for x in b.jh if x['pi'] == sel and rng(x)) + sum(x['buy'] for x in b.zj if x['party_i'] == sel and rng(x))
                minus_p = (sum(x['hf'] for x in b.zj if x['pid'] == sel and x['sts'] == 2 and rng(x)) +
                           sum(x['buy'] for x in b.zj if x['party_i'] == sel and rng(x)))
        else:
            plus_p = minus_p = 0
        n = len(lines)
        return dict(sel=sel, name=self.wd[sel - 1]['name'] if sel else '', d0=d0, d1=d1, open=xr(open_), plus=xr(plus_p), minus=xr(minus_p),
                    close=xr(xr(open_) + xr(plus_p) - xr(minus_p)), n=n, rows=rows)


# ===================================================================================== checking
def grab(wb, sheet):
    ws = wb[sheet]
    return {(c.row, c.column): c.value for row in ws.iter_rows() for c in row if c.value is not None}


def check_report(ck, wb, book, view):
    v = View(book, view)
    md_ws = wb[MD]
    for key in MD_LINES:
        for p in PERIODS:
            got = md_ws[f'{PCOL[p]}{MD_ROW[key]}'].value
            ck.eq(f'{MD} {key} {p}', got, v.md[p][key])
    # 底稿
    for name, rows, cols in ((ZD, v.zd, ZDc), (WD, v.wd, WDc), (XD, v.xd, XDc), (AD, v.ad, ADc)):
        ws = wb[name]
        for n, r in enumerate(rows):
            rr = D0 + n
            for k, col_ in cols.items():
                if k not in r:
                    continue
                exp = r[k]
                got = ws[f'{col_}{rr}'].value
                ck.eq(f'{name}!{col_}{rr} {k}', got, exp)
    # 利润表
    ws = wb[PL]
    rows = ROWS['pl']
    for k, lab, kind, sign in PL_SPEC:
        for j, p in enumerate(PL_PERIODS):
            col_ = CL(2 + j)
            exp = v.md['本年' if p == '本年' else p][k]
            if exp != '' and sign == -1:
                exp = -exp
            if p.endswith('月') and p != '本月' and int(p[:-1]) > v.M:
                exp = ''
            ck.eq(f'{PL}!{col_}{rows[k]} {k}', ws[f'{col_}{rows[k]}'].value, exp)
    # 资产负债表
    ws = wb[BS]
    exp = v.bs()
    rows = ROWS['bs']
    for col_, p in (('B', 'me'), ('C', 'y0'), ('D', 'e0')):
        for k, row in rows.items():
            if k.startswith('h_'):
                continue
            ck.eq(f'{BS}!{col_}{row} {k}', ws[f'{col_}{row}'].value, exp[p][k])
        inv = exp[p]['_inv']
        for n, row in enumerate(ROWS['bs_inv']):
            want = ('　　' + inv[n][0], inv[n][1]) if n < len(inv) else ('', '')
            ck.eq(f'{BS}!A{row} 出资人', ws[f'A{row}'].value or '', want[0])
            ck.eq(f'{BS}!{col_}{row} 实收资本', ws[f'{col_}{row}'].value if ws[f'{col_}{row}'].value is not None else '', want[1])
    # 收支对比
    ws = wb[DB_]
    rows = ROWS['db']
    per3 = ['本月', '本年', '开账以来']
    for k, row in rows.items():
        for j, p in enumerate(per3):
            col_ = CL(2 + j)
            m = v.md[p]
            if k == 'verdict':
                d_ = m['c_diff']
                want = (f'收入大于支出 {money_txt(d_)} 元' if d_ > 0.005 else (f'支出大于收入 {money_txt(-d_)} 元' if d_ < -0.005 else '收支相等'))
            elif k == 'm_begin':
                want = xr(sum(r[{'本月': 'b_mb', '本年': 'b_y0', '开账以来': 'open'}[p]] for r in v.zd))
            elif k == 'm_end':
                want = xr(sum(r['b_me'] for r in v.zd))
            else:
                want = m[k]
            ck.eq(f'{DB_}!{col_}{row} {k}', ws[f'{col_}{row}'].value, want)
    mrows = ROWS['db_m']
    for k, row in mrows.items():
        for mm in range(1, 14):
            col_ = CL(1 + mm)
            p = f'{mm}月' if mm <= 12 else '本年'
            m = v.md[p]
            if k == 'c_buy':
                want = m['c_buy_cash'] + m['c_buy_credit']
            elif k == 'c_spend':
                want = m['c_exp'] + m['c_fa'] + m['c_refund']
            elif k == 'c_cash_paid':
                want = m['c_cash_sale'] + m['c_paid']
            elif k == 'which':
                want = '收入大' if m['c_diff'] > 0.005 else ('支出大' if m['c_diff'] < -0.005 else '相等')
            else:
                want = m[k]
            if mm <= 12 and mm > v.M:
                want = ''
            ck.eq(f'{DB_}!{col_}{row} {k}', ws[f'{col_}{row}'].value, want)
    check_lists(ck, wb, v)
    check_statements(ck, wb, v)
    check_home(ck, wb, v, exp)


def _listed(rows, flag):
    return [r for r in rows if r[flag]]


def check_lists(ck, wb, v):
    b = v.b
    # 往来跟进 ① 客户
    ws = wb[WG]
    first, tot = ROWS['wg_c']
    cus = _listed(v.wd, 'yc')
    for n in range(L_CUS):
        rr = first + n
        if n < len(cus):
            r = cus[n]
            want = [r['name'], r['proj'], r['h0'], r['sale'], r['recv'], max(0, r['h_me']), max(0, -r['h_me']),
                    r['old'] if r['old'] else '', r['days'], r['st']]
        else:
            want = [''] * 10
        for c_, w in zip('ABCDEFGHIJ', want):
            ck.eq(f'{WG}!{c_}{rr}', wb[WG][f'{c_}{rr}'].value, w)
    for c_, k in zip('CDEFG', ('h0', 'sale', 'recv', None, None)):
        pass
    sums = [sum(r['h0'] for r in cus), sum(r['sale'] for r in cus), sum(r['recv'] for r in cus), sum(max(0, r['h_me']) for r in cus),
            sum(max(0, -r['h_me']) for r in cus)]
    for c_, w in zip('CDEFG', sums):
        ck.eq(f'{WG}!{c_}{tot} 合计', ws[f'{c_}{tot}'].value, w)
    first, tot = ROWS['wg_s']
    sup = _listed(v.wd, 'ys')
    for n in range(L_SUP):
        rr = first + n
        if n < len(sup):
            r = sup[n]
            want = [r['name'], r['proj'], -r['h0'], r['buy'], r['paid'], max(0, -r['h_me']), max(0, r['h_me']), r['st']]
        else:
            want = [''] * 8
        for c_, w in zip('ABCDEFGH', want):
            ck.eq(f'{WG}!{c_}{rr}', ws[f'{c_}{rr}'].value, w)
    first, tot = ROWS['wg_p']
    per = _listed(v.wd, 'yp')
    for n in range(L_PER):
        rr = first + n
        if n < len(per):
            r = per[n]
            o, l_ = r['o_me'], r['l_me']
            say = (f'他欠我们 {money_txt(o)}' if o > 0.005 else (f'我们欠他 {money_txt(-o)}' if o < -0.005 else ''))
            if abs(l_) > 0.005:
                say += ('；' if abs(o) > 0.005 else '') + f'借款还欠 {money_txt(l_)}'
            want = [r['name'], PARTY_TYPES[r['type'] - 1] if r['type'] else '', r['o0'], o, r['l0'], l_, say]
        else:
            want = [''] * 7
        for c_, w in zip('ABCDEFG', want):
            ck.eq(f'{WG}!{c_}{rr}', ws[f'{c_}{rr}'].value, w)
    first, end = ROWS['wg_a']
    pa = _listed(v.zd, 'yp')
    for n in range(N_ACCR):
        rr = first + n
        if n < len(pa):
            r = pa[n]
            bm = r['b_me']
            if r['type'] == AT['个人垫付']:
                say = (f'待报销 {money_txt(-bm)}（要管钱人转款报销）' if bm < -0.005 else (f'手上还有备用金 {money_txt(bm)}' if bm > 0.005 else '已报销清'))
            else:
                say = f'管钱人自己垫了 {money_txt(-bm)}' if bm < -0.005 else f'管钱人手上的钱 {money_txt(bm)}'
            want = [r['name'], ACC_TYPES[r['type'] - 1] if r['type'] else '', r['holder'], r['b_mb'], r['in_m'], r['out_m'], bm, say]
        else:
            want = [''] * 8
        for c_, w in zip('ABCDEFGH', want):
            ck.eq(f'{WG}!{c_}{rr}', ws[f'{c_}{rr}'].value, w)
    # 资金报表
    ws = wb[ZB]
    zr = ROWS['zb']
    accs = _listed(v.zd, 'k')
    for n in range(N_ACCR):
        rr = zr['first'] + n
        if n < len(accs):
            r = accs[n]
            t = r['type']
            if t == AT['个人垫付']:
                say = f'待报销 {money_txt(-r["b_me"])}' if r['b_me'] < -0.005 else ('手上的备用金' if r['b_me'] > 0.005 else '已报销清')
            elif t == AT['个人保管'] and r['b_me'] < -0.005:
                say = f'管钱人自己垫了 {money_txt(-r["b_me"])}'
            else:
                say = ''
            want = [r['name'], ACC_TYPES[t - 1] if t else '', r['holder'], r['b_y0'], r['in_y'], r['out_y'], r['b_mb'], r['in_m'], r['out_m'],
                    r['b_me'], say]
        else:
            want = [''] * 11
        for c_, w in zip('ABCDEFGHIJK', want):
            ck.eq(f'{ZB}!{c_}{rr}', ws[f'{c_}{rr}'].value, w)
    for c_, k in zip('DEFGHIJ', ('b_y0', 'in_y', 'out_y', 'b_mb', 'in_m', 'out_m', 'b_me')):
        ck.eq(f'{ZB}!{c_}{zr["tot"]} 合计', ws[f'{c_}{zr["tot"]}'].value, xr(sum(r[k] for r in accs)))
    z2 = ROWS['zb2']
    for n in range(N_ACCR):
        rr = z2['first'] + n
        r = accs[n] if n < len(accs) else None
        ck.eq(f'{ZB}!A{rr}', ws[f'A{rr}'].value, r['name'] if r else '')
        for m in range(1, 13):
            col_ = CL(1 + m)
            if r is None or m > v.M or mdate(v.Y, m + 1, 0) < v.e0:
                want = ''
            else:
                want = r[f'm{m}']
            ck.eq(f'{ZB}!{col_}{rr} {m}月', ws[f'{col_}{rr}'].value, want)
    for m in range(1, 13):
        col_ = CL(1 + m)
        want = '' if (m > v.M or mdate(v.Y, m + 1, 0) < v.e0) else xr(sum(r[f'm{m}'] for r in accs))
        ck.eq(f'{ZB}!{col_}{z2["tot"]} 合计', ws[f'{col_}{z2["tot"]}'].value, want)
    # 费用明细 ①
    ws = wb[FY]
    first, tot = ROWS['fy1']
    keys = [f'it{k}' for k in EXP_ITEMS] + ['dep']
    fy_p = ['本月', '本年'] + [f'{m}月' for m in range(1, 13)] + ['开账以来']
    for n, k in enumerate(keys):
        for j, p in enumerate(fy_p):
            col_ = CL(2 + j)
            want = v.md[p][k]
            if p.endswith('月') and p != '本月' and int(p[:-1]) > v.M:
                want = ''
            ck.eq(f'{FY}!{col_}{first + n} {k}', ws[f'{col_}{first + n}'].value, want)
    for j, p in enumerate(fy_p):
        col_ = CL(2 + j)
        if p.endswith('月') and p != '本月' and int(p[:-1]) > v.M:
            want = ''
        else:
            want = xr(sum(v.md[p][k] for k in keys))
        ck.eq(f'{FY}!{col_}{tot} 合计', ws[f'{col_}{tot}'].value, want)
    first, end = ROWS['fy2']
    cats = [c for c in b.cat if c['type_i'] == CT['费用'] and c['first']]
    for n in range(N_CATR):
        rr = first + n
        c = cats[n] if n < len(cats) else None
        ck.eq(f'{FY}!A{rr}', ws[f'A{rr}'].value, sx(c.get('name')) if c else '')
        for j, p in enumerate(fy_p):
            col_ = CL(2 + j)
            if c is None:
                want = ''
            elif p.endswith('月') and p != '本月' and int(p[:-1]) > v.M:
                want = ''
            else:
                lo, hi = v.periods[p]
                want = xr(sum(x['plv'] for x in b.zj if x['cat_i'] == c['j'] and v.inp(x, lo, hi)))
            ck.eq(f'{FY}!{col_}{rr}', ws[f'{col_}{rr}'].value, want)
    # 进货汇总
    ws = wb[JHH]
    first, end, tot = ROWS['jhh']
    sups = _listed(v.wd, 'ysy')
    mon = lambda x, m: x['date_u'] and mdate(v.Y, m, 0) < x['date_u'] <= mdate(v.Y, m + 1, 0)
    for n in range(L_SUP):
        rr = first + n
        r = sups[n] if n < len(sups) else None
        ck.eq(f'{JHH}!A{rr}', ws[f'A{rr}'].value, r['name'] if r else '')
        vals = []
        for m in range(1, 13):
            val = xr(sum(x['amt_u'] for x in b.jh if x['pi'] == (r['i'] if r else -1) and mon(x, m)) +
                     sum(x['buy'] for x in b.zj if x['party_i'] == (r['i'] if r else -1) and mon(x, m)))
            vals.append(val)
            ck.eq(f'{JHH}!{CL(1 + m)}{rr}', ws[f'{CL(1 + m)}{rr}'].value, '' if (r is None or m > v.M) else val)
        ck.eq(f'{JHH}!N{rr}', ws[f'N{rr}'].value, '' if r is None else xr(sum(vals[:v.M])))
    rr = end + 1
    vals = [xr(sum(x['buy'] for x in b.zj if x['party_i'] == 0 and mon(x, m))) for m in range(1, 13)]
    for m in range(1, 13):
        ck.eq(f'{JHH}!{CL(1 + m)}{rr} 没写', ws[f'{CL(1 + m)}{rr}'].value, '' if m > v.M else vals[m - 1])
    ck.eq(f'{JHH}!N{rr} 没写', ws[f'N{rr}'].value, xr(sum(vals[:v.M])))
    for m in range(1, 14):
        p = f'{m}月' if m <= 12 else '本年'
        want = v.md[p]['buy_cash'] + v.md[p]['buy_credit']
        if m <= 12 and m > v.M:
            want = ''
        ck.eq(f'{JHH}!{CL(1 + m)}{tot} 合计', ws[f'{CL(1 + m)}{tot}'].value, want)
    # 销售汇总
    ws = wb[XSH]
    first, end, tot = ROWS['xsh1']
    cuss = _listed(v.wd, 'ycy')
    for n in range(L_CUS):
        rr = first + n
        r = cuss[n] if n < len(cuss) else None
        ck.eq(f'{XSH}!A{rr}', ws[f'A{rr}'].value, r['name'] if r else '')
        ck.eq(f'{XSH}!B{rr}', ws[f'B{rr}'].value, r['proj'] if r else '')
        vals = []
        for m in range(1, 13):
            val = xr(sum(x['amt_u'] for x in b.xs if x['pi'] == (r['i'] if r else -1) and mon(x, m)) +
                     sum(x['rev'] for x in b.zj if x['party_i'] == (r['i'] if r else -1) and mon(x, m)))
            vals.append(val)
            ck.eq(f'{XSH}!{CL(2 + m)}{rr}', ws[f'{CL(2 + m)}{rr}'].value, '' if (r is None or m > v.M) else val)
        ck.eq(f'{XSH}!O{rr}', ws[f'O{rr}'].value, '' if r is None else xr(sum(vals[:v.M])))
    rr = end + 1
    vals = [xr(sum(x['rev'] for x in b.zj if x['party_i'] == 0 and mon(x, m))) for m in range(1, 13)]
    for m in range(1, 13):
        ck.eq(f'{XSH}!{CL(2 + m)}{rr} 没写', ws[f'{CL(2 + m)}{rr}'].value, '' if m > v.M else vals[m - 1])
    ck.eq(f'{XSH}!O{rr} 没写', ws[f'O{rr}'].value, xr(sum(vals[:v.M])))
    for m in range(1, 14):
        p = f'{m}月' if m <= 12 else '本年'
        want = v.md[p]['rev'] if (m > 12 or m <= v.M) else ''
        ck.eq(f'{XSH}!{CL(2 + m)}{tot} 合计', ws[f'{CL(2 + m)}{tot}'].value, want)
    first, end, tot = ROWS['xsh2']
    projs = [p for p in b.proj if p['first']]
    for n in range(N_XMR):
        rr = first + n
        pj = projs[n] if n < len(projs) else None
        ck.eq(f'{XSH}!A{rr} 项目', ws[f'A{rr}'].value, sx(pj.get('name')) if pj else '')
        vals = []
        for m in range(1, 13):
            k = pj['j'] if pj else -1
            val = xr(sum(x['amt_u'] for x in b.xs if x['proj_i'] == k and mon(x, m)) + sum(x['rev'] for x in b.zj if x['proj_i'] == k and mon(x, m)))
            vals.append(val)
            ck.eq(f'{XSH}!{CL(2 + m)}{rr} 项目', ws[f'{CL(2 + m)}{rr}'].value, '' if (pj is None or m > v.M) else val)
        ck.eq(f'{XSH}!O{rr} 项目', ws[f'O{rr}'].value, '' if pj is None else xr(sum(vals[:v.M])))
    rr = end + 1
    vals = [xr(sum(x['amt_u'] for x in b.xs if x['proj_i'] == 0 and mon(x, m)) + sum(x['rev'] for x in b.zj if x['proj_i'] == 0 and mon(x, m)))
            for m in range(1, 13)]
    for m in range(1, 13):
        ck.eq(f'{XSH}!{CL(2 + m)}{rr} 没对上项目', ws[f'{CL(2 + m)}{rr}'].value, '' if m > v.M else vals[m - 1])
    # 固定资产折旧
    ws = wb[ZJB]
    first, tot = ROWS['zjb']
    assets = [a for a in v.ad if a['ok']]
    srcs = GD_SRC
    for n in range(N_GDR):
        rr = first + n
        if n < len(assets):
            a = assets[n]
            g = b.gd[a['k'] - 1]
            if a['src'] == 2 and a['rd'] > v.me:
                st = '月末以后买的'
            elif a['dd'] and a['dd'] <= v.me:
                st = '已处置'
            elif a['R'] == 0 or v.sel_mi >= a['last']:
                st = '已提足'
            elif v.sel_mi < a['s0']:
                st = '还没开始提'
            else:
                st = '在用'
            want = [sx(g.get('no')), sx(g.get('name')), srcs[max(1, a['src']) - 1], g['date_u'] if g['date_u'] else '', a['cost'],
                    a['D'] if a['R'] > 0 else 0, a['pu'], a['dep_m'], a['dep_y'], a['acc_me'], a['cost_me'] - a['acc_me'], a['pay_me'], st]
        else:
            want = [''] * 13
        for c_, w in zip('ABCDEFGHIJKLM', want):
            ck.eq(f'{ZJB}!{c_}{rr}', ws[f'{c_}{rr}'].value, w)
    # 投资汇总 ①
    ws = wb[TZH]
    first, tot = ROWS['tzh1']
    invs = [q for q in b.inv if q['first']]
    for n in range(N_INV):
        rr = first + n
        if n < len(invs):
            q = invs[n]
            j = q['j']
            zin = xr(sum(x['cap'] for x in b.zj if x['inv_i'] == j and x['cls'] == 9 and v.upto(x, v.me)))
            zout = xr(-sum(x['cap'] for x in b.zj if x['inv_i'] == j and x['cls'] == 10 and v.upto(x, v.me)))
            paid = xr(sum(x['paid_u'] for x in b.tz if x['inv_i'] == j and x['ok']))
            want = [sx(q.get('name')), q.get('w') if isnum(q.get('w')) else '', q['ratio'],
                    xr(sum(x['doc_u'] for x in b.tz if x['inv_i'] == j and x['ok'])), paid, zin, zout, xr(paid + zin - zout),
                    str(q.get('state') or '')]
        else:
            want = [''] * 9
        for c_, w in zip('ABCDEFGHI', want):
            ck.eq(f'{TZH}!{c_}{rr}', ws[f'{c_}{rr}'].value, w)


def check_statements(ck, wb, v):
    for kind, sheet in (('kh', KDZ), ('gy', GDZ)):
        ws = wb[sheet]
        s = v.statement(kind)
        ck.eq(f'{sheet}!A6 名称', ws['A6'].value or '', s['name'])
        kh = kind == 'kh'
        c_ = s['close']
        if not s['sel']:
            txt = f'（没有{"客户" if kh else "供应商"}）'
        elif c_ > 0.005:
            txt = ('他还欠我们 ' if kh else '我们还欠他 ') + money_txt(c_) + ' 元'
        elif c_ < -0.005:
            txt = ('预收他的订金 ' if kh else '预付给他 ') + money_txt(-c_) + ' 元'
        else:
            txt = '已结清'
        if s['n'] > L_ST:
            txt += f'；这一段有 {s["n"]} 笔，下面只列前 {L_ST} 笔'
        ck.eq(f'{sheet}!A7 结论', ws['A7'].value or '', txt)
        ck.eq(f'{sheet}!C6 期间', ws['C6'].value or '', f'{s["d0"].year}年{s["d0"].month}月{s["d0"].day}日 至 {s["d1"].year}年{s["d1"].month}月{s["d1"].day}日')
        for c_, k in (('E', 'open'), ('F', 'plus'), ('G', 'minus'), ('H', 'close')):
            ck.eq(f'{sheet}!{c_}6 {k}', ws[f'{c_}6'].value, s[k])
        line0 = ROWS[f'st_{kind}']
        for n in range(L_ST):
            rr = line0 + n
            if n < len(s['rows']):
                x = s['rows'][n]
                want = [n + 1, x['date'], x['desc'], x['item'], x['plus'], x['minus'], x['bal'], x['note']]
            else:
                want = [''] * 8
            for c_, w in zip('ABCDEFGH', want):
                ck.eq(f'{sheet}!{c_}{rr}', ws[f'{c_}{rr}'].value, w)


def check_home(ck, wb, v, bs):
    ws = wb[HOME]
    b = v.b
    r0 = ROWS['home_pl']
    for i, k in enumerate(['rev', 'cost', 'gp', 'sales_exp', 'admin_exp', 'fin', 'oi', 'oe', 'np']):
        ck.eq(f'{HOME}!B{r0 + i} {k}', ws[f'B{r0 + i}'].value, v.md['本月'][k])
        ck.eq(f'{HOME}!C{r0 + i} {k}', ws[f'C{r0 + i}'].value, v.md['本年'][k])
    r0 = ROWS['home_right']
    me = bs['me']
    want = [me['cash'], me['ar'], me['dep_r'], me['ap'], me['pre'], me['opy2'],
            xr(sum(r['b_me'] for r in v.zd if r['type'] == AT['个人保管'])), me['cap'], me['chk'], me['opy4'] - me['orc4']]
    for i, w in enumerate(want):
        ck.eq(f'{HOME}!G{r0 + i}', ws[f'G{r0 + i}'].value, w)
    x0 = ROWS['home_msgs']
    gq = xr(sum(r['b_me'] for r in v.zd if r['type'] == AT['个人保管']))
    dz = xr(sum(r['b_me'] for r in v.zd if r['type'] == AT['个人垫付']))
    w1 = (f'管钱人（个人保管）的账户月末是负数 {money_txt(-gq)} 元：照资金台帐，付出去的比收进来的多，多出来的钱是谁出的账上没有记（例如还没投的增资、'
          f'借的钱、股东另外拿的钱）；资产负债表先算在其他应付款—管钱人垫付。问清楚以后在资金台帐记「股东投入」或「借入款」，这个负数就没了。') if gq < -0.005 else ''
    w2 = (f'代垫报销人垫的钱还有 {money_txt(-dz)} 元没报销（费用已经算了）：管钱人转款给他时，资金台帐记「报销转款」、对方账户选代垫报销人。'
          if dz < -0.005 else '')
    ck.eq(f'{HOME}!A{x0} 管钱人', ws[f'A{x0}'].value or '', w1)
    ck.eq(f'{HOME}!A{x0 + 1} 代垫报销人', ws[f'A{x0 + 1}'].value or '', w2)
    r0 = ROWS['home_tips']
    tips = entry_tip_counts(b)
    for i, (label, sh, cl, a0, a1) in enumerate(ENTRY_TIPS):
        red, att = tips.get(label, (0, 0))
        ck.eq(f'{HOME}!G{r0 + i} {label} 红字', ws[f'G{r0 + i}'].value, red)
        ck.eq(f'{HOME}!H{r0 + i} {label} 注意', ws[f'H{r0 + i}'].value, att)
    r0 = ROWS['home_open']
    for i, w in enumerate([b.open_assets, b.open_liab, b.open_cap, b.plug]):
        ck.eq(f'{HOME}!B{r0 + i} 开账', ws[f'B{r0 + i}'].value, w)
    r0 = ROWS['home_db']
    for i, k in enumerate(['c_left', 'c_sales', 'c_oi', 'c_diff', 'verdict']):
        for j, p in enumerate(['本月', '本年', '开账以来']):
            m = v.md[p]
            if k == 'verdict':
                d_ = m['c_diff']
                want = (f'收入大于支出 {money_txt(d_)} 元' if d_ > 0.005 else (f'支出大于收入 {money_txt(-d_)} 元' if d_ < -0.005 else '收支相等'))
            else:
                want = m[k]
            ck.eq(f'{HOME}!{CL(2 + j)}{r0 + i} {k}', ws[f'{CL(2 + j)}{r0 + i}'].value, want)
    ck.eq(f'{HOME}!E4 期间', ws['E4'].value, f'现在看的是：{v.Y}年{v.M}月')
    # 投资汇总 ② ③
    ws = wb[TZH]
    first, tot = ROWS['tzh2']
    reg = [x for x in b.tz if sx(x.get('inv')) or sx(x.get('no')) or sx(x.get('doc')) or sx(x.get('paid'))]
    for n in range(TZ1 - TZ0 + 1):
        rr = first + n
        if n < len(reg):
            x = reg[n]
            calc = '算' if (x['ok'] and x['paid_u'] != 0) else ('只记资料' if x['ok'] else '不算')
            want = [sx(x.get('no')), sx(x.get('inv')), sx(x.get('stage')), x.get('doc') if isnum(x.get('doc')) else '',
                    x.get('paid') if isnum(x.get('paid')) else '', sx(x.get('way')), sx(x.get('to')), x['date_u'] if x['date_u'] else '开账前',
                    sx(x.get('state')), sx(x.get('src')), sx(x.get('note')), calc]
        else:
            want = [''] * 12
        for c_, w in zip('ABCDEFGHIJKL', want):
            ck.eq(f'{TZH}!{c_}{rr}', ws[f'{c_}{rr}'].value, w)
    ck.eq(f'{TZH}!D{tot} 资料合计', ws[f'D{tot}'].value, xr(sum(x['doc_u'] for x in b.tz if x['ok'])))
    ck.eq(f'{TZH}!E{tot} 实缴合计', ws[f'E{tot}'].value, xr(sum(x['paid_u'] for x in b.tz if x['ok'])))
    y = ROWS['tzh3']
    for i, w in enumerate([b.open_assets, b.open_liab, b.open_cap, b.plug]):
        ck.eq(f'{TZH}!F{y + i} 开账', ws[f'F{y + i}'].value, w)


def entry_tip_counts(b):
    d = b.d
    out = {}

    def cnt(rows):
        red = sum(1 for t in rows if t and not t.startswith('注意') and not t.startswith('（'))
        att = sum(1 for t in rows if t.startswith('注意'))
        return red, att
    accs = [a.get('tip', '') for a in d['accounts']]
    out['基础资料（资金账户）'] = cnt(accs)
    out['基础资料（收支类别）'] = cnt([c.get('tip', '') for c in d.get('cats_extra', [])])
    out['往来单位'] = cnt([p.get('tip', '') for p in d['parties']])
    out['投资登记（出资人）'] = cnt([p.get('tip', '') for p in d['investors']])
    out['投资登记（前期投资）'] = cnt([p.get('tip', '') for p in d['investments']])
    out['销售登记'] = cnt([p.get('tip', '') for p in d['sales']])
    out['进货登记'] = cnt([p.get('tip', '') for p in d['purchases']])
    out['资金台帐'] = cnt([p.get('tip', '') for p in d['cash']])
    out['固定资产'] = cnt([p.get('tip', '') for p in d['assets']])
    out['月末库存'] = cnt([p.get('tip', '') for p in d['stock']])
    out['期初余额'] = cnt([p.get('tip', '') for p in d['qc']])
    return out
