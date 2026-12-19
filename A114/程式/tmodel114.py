"""Independent model of the A114 books for test114: from tdata114 (the fake books) it works out, by the rules written in layout114 /
guide114 (not by the formulas), every number the report book shows: 站点矩阵 (station × month), 月度底稿 (company × month), 站点底稿 for the
view's 期间, 往来 (h, o, L), accounts, assets, 资产负债表, and which 资金台帐 rows are red."""
import datetime as dt
import math
from layout114 import (N_MON, N_ST, N_SHOW, ZC_KINDS, ZC_GRP, ZK, ZC_MONTHS, ZC_PL, ZC_PL_DEFAULT, GS_NAMES, CAT_TYPES, CT, DT, FAR,
                       QC_ITEMS, OB_FIELDS, OB_ANCHORS, OB_TOTAL, TG)
from presets114 import CATEGORIES
import tdata114 as T

D = dt.date


def rnd(x, n=2):
    """round like Excel / LibreOffice (half away from zero, on 15 significant digits)"""
    if x == 0:
        return 0.0
    x = float(f'{x:.15g}')
    f = 10 ** n
    return math.floor(abs(x) * f + 0.5) / f * (1 if x > 0 else -1)


def mon(d, open_=T.OPEN):
    return (d.year - open_.year) * 12 + d.month - open_.month + 1


def eom(d):
    nxt = D(d.year + (d.month // 12), d.month % 12 + 1, 1)
    return nxt - dt.timedelta(days=1)


def month_date(i):
    y, m = divmod(T.OPEN.month - 1 + i - 1, 12)
    return D(T.OPEN.year + y, m + 1, 1)


CAT = {n: (t, g) for n, t, g, _ in CATEGORIES}
GS = {v: k for k, v in GS_NAMES.items()}
GS['财务费用（利息收入）'] = 5
GS['其他收益（补贴）'] = 9


def period_code(word):
    """月度 / 年度 / 累计 (and the old 本月 / 本年累计 / 开账以来) → 1 / 2 / 3; empty or unknown → 0"""
    w = (word or '').strip()
    return {'月度': 1, '本月': 1, '年度': 2, '本年累计': 2, '本年': 2, '累计': 3, '开账以来': 3}.get(w, 0)


def span(code, now, ys, end):
    return {1: (1 if now < 1 else now, 0 if now < 1 else now), 2: (ys, end), 3: (1, end)}[code]


class Model:
    def __init__(self, clean=True, alloc='不分摊', tou=None):
        self.clean = clean
        self.alloc = alloc
        tou = tou or {}
        self.ratio = {'尖': tou.get('r1', 1), '峰': tou.get('r2', 1), '平': 1, '谷': tou.get('r4', 1), '深谷': tou.get('r5', 1)}
        self.hours = {t: tou.get(k, 0) for t, k in (('尖', 'h1'), ('峰', 'h2'), ('平', 'h3'), ('谷', 'h4'))}
        self.stations()
        self.parties()
        self.platform()
        self.other_sales()
        self.cash()
        self.bills()
        self.assets()
        self.yunwei()
        self.last_record()
        self.matrix()
        self.company()

    # ---------------------------------------------------------------- 站点
    def stations(self):
        rows = list(T.STATIONS) + [T.BAD_STATION]
        self.st = {}
        for (no, name, done, mode, rent, rate, term, owner, start, sbase, payee, group, stop, piles, kw) in rows:
            ok = mode in (None, '租金', '分成')
            s = dict(no=no, name=name, done=done, mode=mode, rent=rent, owner=owner, payee=payee, group=group, stop=stop, ok=ok, kw=kw or 0)
            if isinstance(rate, str):
                rate = float(rate.rstrip('%')) / 100
            s['rate'] = rate if (ok and mode == '分成' and rate) else 0
            start = start or done
            s['start'] = start
            tn = 0
            if term is not None:
                tn = term if isinstance(term, (int, float)) else float(str(term).replace('年', ''))
            s['smi'] = max(1, mon(start)) if (ok and start) else 0
            e = FAR
            if ok and start and tn > 0:
                e = min(e, mon(start) + round(tn * 12) - 1)
            if ok and stop:
                e = min(e, mon(stop))
            s['emi'] = e if ok else 0
            s['mi'] = {None: 0, '租金': 1, '分成': 2}.get(mode, 0)
            s['mrent'] = rent / 12 if (ok and s['mi'] == 1 and rent and s['smi'] > 0) else 0
            s['bi'] = 2 if sbase == '充电总收入' else 1
            self.st[no] = s
        groups = {}
        for no in sorted(self.st):
            s = self.st[no]
            if s['ok'] and s['group']:
                groups.setdefault(s['group'], no)
        for s in self.st.values():
            s['grp'] = groups.get(s['group'], 0) if (s['ok'] and s['group']) else 0
        self.groups = groups
        for s in self.st.values():
            s['gn'] = sum(1 for t in self.st.values() if t['grp'] and t['grp'] == s['grp']) if s['grp'] else 0
        self.okst = [no for no in sorted(self.st) if self.st[no]['ok']]

    # ---------------------------------------------------------------- 往来单位
    def parties(self):
        self.pt = {}
        self.pidx = {}
        for j, (n, t, days, ar0, ap0, o0, l0, share) in enumerate(T.PARTIES, 1):
            self.pt[j] = dict(j=j, name=n, t=DT[t], days=days or 30, ar0=ar0 or 0, ap0=ap0 or 0, o0=o0 or 0, l0=l0 or 0, share=share or 0)
            self.pidx[n] = j
        self.first_elec = min(j for j, p in self.pt.items() if p['t'] == DT['电费单位'])
        self.plat = self.pidx['平台待结算款']
        for s in self.st.values():
            s['own'] = self.pidx.get(s['owner'], 0) if s['ok'] else 0
            s['pay'] = self.pidx.get(s['payee'], 0) if s['payee'] else 0

    # ---------------------------------------------------------------- 订单本
    def platform(self):
        """the month lists: the columns found by header names (OB_FIELDS, the first candidate that is there); rows whose site name is empty,
        a header word or 合计 do not count; per station (name or alias) and month, and the rows that match no station"""
        names = {}
        for k, (n, a) in T.ORDER_MAP.items():
            names[n] = k
            if a:
                names[a] = k
        MEAS = ('n', 'kwh', 'tot', 'fe', 'fs', 'rows', 'off', 'piles', 'guns', 'k1', 'k2', 'k3', 'k4', 'hrs', 'ghrs')
        zero = lambda: {m: 0.0 for m in MEAS}
        self.pk = {}           # (k, i) -> dict
        self.pm = {}           # i -> company dict (all valid rows)
        self.pu = {}           # i -> unmatched dict
        self.has = {}
        self.pcols = {}        # i -> the fields that month's list has
        for (y, m), (at, hdr, rows) in T.orders(self.clean).items():
            i = mon(D(y, m, 1))
            col = {}
            for key, _lab, cands in OB_FIELDS:
                for cnd in cands:
                    if cnd in hdr:
                        col[key] = hdr.index(cnd)
                        break
            self.pcols[i] = set(col)
            tot_m = zero()
            for row in rows:
                site = row[col['site']]
                if site in (None, '') or not isinstance(site, str) or site in OB_ANCHORS + OB_TOTAL or site.startswith('【'):
                    continue
                num = lambda k: (row[col[k]] if isinstance(row[col[k]], (int, float)) else 0) if k in col else 0
                rec = {k: num(k) for k in ('kwh', 'tot', 'fe', 'fs', 'guns', 'k1', 'k2', 'k3', 'k4', 'hrs', 'ghrs')}
                rec['n'] = num('n') if 'n' in col else 1
                rec['piles'] = num('piles') if 'piles' in col else 1
                rec['rows'] = 1
                rec['off'] = 1 if ('stat' in col and row[col['stat']] == '离线') else 0
                for kk in tot_m:
                    tot_m[kk] += rec[kk]
                k = names.get(site)
                tgt = self.pk.setdefault((k, i), dict(zero(), fsc='fs' in col)) if k else self.pu.setdefault(i, dict(zero(), fsc='fs' in col))
                for kk in rec:
                    tgt[kk] += rec[kk]
            self.pm[i] = tot_m
            self.has[i] = 1 if tot_m['rows'] > 0 else 0
            sfmt = 'piles' in col
            self.pm[i]['dup'] = sum(1 for (kk, ii), d in self.pk.items() if ii == i and sfmt and d['rows'] > 1)
            self.pm[i]['tou'] = any(f'k{j}' in col for j in range(1, 5))
        for d in list(self.pk.values()) + list(self.pu.values()):
            disc = max(0, d['fe'] + d['fs'] - d['tot'])
            d['rs'] = max(0, min(d['tot'], rnd(d['fs'] - disc))) if d['fsc'] else 0.0
            d['re'] = rnd(d['tot'] - d['rs'])
        self.order_last = eom(month_date(max(i for i, h in self.has.items() if h)))

    # ---------------------------------------------------------------- 其他售电
    def other_sales(self):
        self.sd = []
        sidx = {s['name']: no for no, s in self.st.items()}
        for st, md, kwh, fe, fs, amt, party in T.SD_ROWS:
            k = sidx[st]
            amt = amt if amt is not None else rnd(fe + fs)
            disc = max(0, fe + fs - amt)
            rs = min(amt, max(0, rnd(fs - disc)))
            p = self.pidx[party] if party else self.plat
            self.sd.append(dict(k=k, mi=mon(md), mu=D(md.year, md.month, 1), kwh=kwh, re=rnd(amt - rs), rs=rs, amt=amt, p=p))

    # ---------------------------------------------------------------- 资金台帐
    def cash(self):
        rows = T.cash(self.clean)
        acc = {n: i for i, (n, t, o) in enumerate(T.ACCOUNTS, 1)}
        self.acc = {i: dict(name=n, type=['公户', '现金', '微信', '支付宝', '个人卡', '其他'].index(t) + 1, open=o or 0)
                    for i, (n, t, o) in enumerate(T.ACCOUNTS, 1)}
        sidx = {s['name']: no for no, s in self.st.items()}
        self.zj = []
        for (d, a, memo, inc, out, party, cat, st, gm, peer, asset, bm) in rows:
            p = self.pidx.get(party, 0) if party else 0
            ptype = self.pt[p]['t'] if p else 0
            if cat is None:
                if peer:
                    cat = '内部转账'
                elif asset:
                    cat = '购置资产'
                elif p:
                    cat = {DT['平台结算']: '平台结算到账', DT['其他客户']: '收其他客户款', DT['电费单位']: '付电费', DT['房东']: '付场地租金',
                           DT['设备商']: '付设备款', DT['施工方']: '付工程款', DT['其他供应商']: '付其他供应商款', DT['员工']: '工资',
                           DT['其他']: '备用金'}.get(ptype, '')
                else:
                    cat = ''
            if st is None and p:
                own = [no for no, s in self.st.items() if s['ok'] and s['own'] == p]
                st = self.st[own[0]]['name'] if len(own) == 1 else ''
            st = st or ''
            ok = d >= T.OPEN and mon(d) <= N_MON
            net = rnd((inc or 0) - (out or 0)) if ok else 0.0
            t, g = CAT.get(cat, (None, None))
            ct = CT.get(t, 0) if t else 0
            gs = GS.get(g, 0) if ct in (CT['费用'], CT['收入']) else 0
            sti = sidx.get(st, -1) if st else 0
            gi = mon(gm) if (gm and ct in (CT['费用'], CT['收入'])) else (mon(d) if ok else 0)
            bad = (ct == 0 or (party and p == 0)
                   or (ct in (CT['收款'], CT['付款'], CT['往来款'], CT['借款'], CT['股东投入'], CT['股东取款']) and p == 0)
                   or (ct in (CT['费用'], CT['收入']) and gm and (gi < 1 or gi > N_MON))
                   or (st and (sti <= 0 or not self.st[sti]['ok'])))
            eff = 0 if (not ok or bad) else ct
            amt = 0.0
            if eff == CT['费用']:
                amt = -net
            elif eff == CT['收入']:
                amt = -net if gs == 5 else net
            self.zj.append(dict(d=d, acc=acc[a], peer=acc.get(peer, 0), net=net, ok=ok, eff=eff, ct=ct, gs=gs, gi=gi if eff in (
                CT['费用'], CT['收入']) else (mon(d) if ok else 0), mi=mon(d) if ok else 0, p=p, sti=max(0, sti) if eff else 0,
                st_raw=sti, amt=amt, asset=asset or '', red=ok and bad, inc=inc, out=out, memo=memo, cat=cat, st=st, bm=bm, gm=gm))

    # ---------------------------------------------------------------- 电费账单
    def bills(self):
        sidx = {s['name']: no for no, s in self.st.items() if s['ok']}
        self.gj = []
        inv = T.bill_inv(self.clean)
        for n_, (st, d1, d2, hh, kwh, fee, pf, amt, md, payee, five) in enumerate(T.bills(self.clean)):
            amt = amt if amt is not None else rnd((fee or 0) + (pf or 0))
            mu = md or D(d1.year, d1.month, 1)
            ok = mu >= T.OPEN
            k = sidx.get(st, 0) if st else 0
            gk = self.groups.get(st, 0) if (st and not k) else 0
            pay = self.st[k]['pay'] if k else (self.st[gk]['pay'] if gk else 0)
            p = self.pidx[payee] if payee else (pay or self.first_elec)
            jn = sum(1 for x in five if x is not None)
            js = sum(x or 0 for x in five)
            note = ''
            if 0 < jn < 5:
                note = '注意：五段电量只填了几段（空着的当 0；真的是 0 的填 0）'
            elif jn and abs(js - (kwh or 0)) > 0.01:
                note = '注意：尖峰平谷深谷加起来跟本期电量不一样'
            ia, idt, ino = inv.get(n_, (None, None, None))
            self.gj.append(dict(k=k, gk=gk, mi=mon(mu) if ok else 0, du=eom(mu), kwh=kwh or 0, amt=amt, p=p, ok=ok,
                                b=[x or 0 for x in five], jn=jn, jsum=js, note=note, mu=mu, row=n_ + 1, iamt=ia, idate=idt, ino=ino,
                                d1=d1, d2=d2))
        self.elec()

    # ---------------------------------------------------------------- 电费账单的付款、开票（2026-12-19）
    def elec(self):
        """资金台帐 付电费 (a 付款 whose 类别 has 电费) → the bills of the station's group: first the payments pointed at a month (电费账单月份:
        typed, or the one bill of the group whose amount is the same), by row within the month, the last bill of the month takes what is left;
        then the others 先欠先还 by (用电月份, row), the last bill of the group takes what is left."""
        grp_of = lambda k: (self.st[k]['grp'] or k) if k else 0
        for b in self.gj:
            b['gp'] = (grp_of(b['k']) if b['k'] else b['gk']) if b['ok'] else 0
            b['amt2'] = rnd(b['amt']) if b['gp'] else 0
            b['o'] = (b['mu'], b['row'])
        for z in self.zj:
            z['isel'] = 1 if (z['eff'] == CT['付款'] and '电费' in (z['cat'] or '')) else 0
            z['eg'] = grp_of(z['sti']) if (z['isel'] and z['sti'] > 0) else 0
            z['ep'] = -z['net'] if z['eg'] else 0.0
            # 淡绿默认：这一组只有一张账单的金额跟付的一样 → 那张的月份
            dflt = None
            if z['eg'] and abs(z['net']) > 0:
                hit = [b for b in self.gj if b['gp'] == z['eg'] and b['amt2'] == rnd(abs(z['net']))]
                if len(hit) == 1:
                    dflt = hit[0]['mu']
            bm = z['bm'] if z['bm'] is not None else dflt
            z['bm_shown'] = bm
            z['bmv'] = D(bm.year, bm.month, 1) if isinstance(bm, (dt.date, dt.datetime)) else None
            z['pm'] = z['bmv'] if (z['eg'] and z['bmv'] and any(b['gp'] == z['eg'] and b['mu'] == z['bmv'] for b in self.gj)) else None
        for b in self.gj:
            if not b['gp']:
                b.update(pp=0, ap=0, lm=0, e=0, rem=0, ff=0, fp=0, lg=0, fifo=0)
                continue
            same = [x for x in self.gj if x['gp'] == b['gp'] and x['mu'] == b['mu']]
            b['pp'] = sum(z['ep'] for z in self.zj if z['eg'] == b['gp'] and z['pm'] == b['mu'])
            b['ap'] = sum(x['amt2'] for x in same if x['row'] < b['row'])
            b['lm'] = 1 if not any(x['row'] > b['row'] for x in same) else 0
            left = max(0, b['pp'] - b['ap'])
            b['e'] = left if b['lm'] else min(b['amt2'], left)
            b['rem'] = max(0, b['amt2'] - b['e'])
        for b in self.gj:
            if not b['gp']:
                continue
            grp = [x for x in self.gj if x['gp'] == b['gp']]
            b['ff'] = sum(z['ep'] for z in self.zj if z['eg'] == b['gp'] and z['pm'] is None)
            b['fp'] = sum(x['rem'] for x in grp if x['o'] < b['o'])
            b['lg'] = 1 if not any(x['o'] > b['o'] for x in grp) else 0
            left = max(0, b['ff'] - b['fp'])
            b['fifo'] = left if b['lg'] else min(b['rem'], left)
        for b in self.gj:
            if b['ok']:
                b['paid'] = rnd(b['e'] + b['fifo'])
                b['unpaid'] = rnd(rnd(b['amt']) - b['paid'])
            else:
                b['paid'] = b['unpaid'] = ''
            ivn = b['iamt'] if isinstance(b['iamt'], (int, float)) else 0
            b['ivn'] = ivn
            b['uninv'] = rnd(rnd(b['amt']) - ivn)
            # 这几个提示排在五段的后面（五段的提示先显示）
            if not b['note']:
                if b['iamt'] is not None and not isinstance(b['iamt'], (int, float)):
                    b['note'] = '注意：开票金额要填数字（不算）'
                elif b['idate'] is not None and not isinstance(b['idate'], (dt.date, dt.datetime)):
                    b['note'] = '注意：开票日期要填日期'
                elif isinstance(b['iamt'], (int, float)) and ivn > rnd(b['amt']) + 0.005:
                    b['note'] = '注意：开票金额比本期电费多'
                elif b['ok'] and b['paid'] > rnd(b['amt']) + 0.005:
                    b['note'] = '注意：已付款比本期电费多（多付或预付，未付款是负数）'
                elif b['ok'] and b['fifo'] > 0.005 and b['unpaid'] > 0.005:
                    b['note'] = '注意：只付了一部分（按先欠先还分的；要指定的话在资金台帐填电费账单月份）'
        groups_with_bills = {b['gp'] for b in self.gj if b['gp']}
        for z in self.zj:
            note = ''
            if z['red'] or not z['ok']:
                note = None                         # 红字、开账以前的：不看
            elif z['eff'] == CT['付款'] and z['p'] and self.pt[z['p']]['t'] == DT['房东'] and not z['st']:
                note = '注意：付房东的钱没填站点（租金分成表算不到哪个站）'       # 资金台帐的提示里排在付电费的前面
            elif z['isel'] and not z['st']:
                note = '注意：付电费没填站点（这笔钱分不到电费账单；冲正、退回的一对可以不管）'
            elif z['isel'] and z['eg'] and z['eg'] not in groups_with_bills:
                note = '注意：这个站点还没有电费账单（付款先挂着，记了账单自动分）'
            elif z['bm'] is not None and not isinstance(z['bm'], (dt.date, dt.datetime)):
                note = '注意：电费账单月份要填日期（那个月哪天都可以；这一笔先按先欠先还分）'
            elif z['eg'] and z['bmv'] and z['pm'] is None:
                note = '注意：这个站点那个月没有电费账单（这一笔先按先欠先还分）'
            elif z['bm'] is not None and not z['isel']:
                note = '注意：只有付电费（填了站点）才用电费账单月份（这个不算）'
            z['enote'] = note

    # ---------------------------------------------------------------- 资产
    def assets(self):
        sidx = {s['name']: no for no, s in self.st.items() if s['ok']}
        self.zc = []
        for i, (no, name, kind, st, party, cost, book, start, months, pl, pre, disp, dprice) in enumerate(T.ASSETS, 1):
            ki = ZK[kind]
            grp = ZC_GRP[ki]
            n = months or ZC_MONTHS[kind]
            sv = 0.05 if grp == 1 else 0.0
            pl_i = ZC_PL.index(pl) + 1 if pl else (1 if kind in ZC_PL_DEFAULT else 2)
            bi = mon(book)
            s = mon(start) if start else (bi + 1 if grp == 1 else bi)
            cap = rnd(cost * (1 - sv))
            mdep = rnd(cap / n)
            elapsed = max(0, min(n, 1 - s))
            base = pre if pre is not None else (cap if elapsed >= n else mdep * elapsed)
            s1 = max(1, s)
            last = s + n - 1
            di = mon(disp) if disp else FAR
            end = min(last, di)
            adjm = last if (last >= s1 and last <= di) else 0
            adj = rnd(cap - base - mdep * (last - s1 + 1)) if adjm > 0 else 0.0
            cumd = base + mdep * max(0, end - s1 + 1) + (adj if (adjm > 0 and adjm <= end) else 0)
            gain = rnd((dprice or 0) - (cost - cumd)) if di < FAR else 0.0
            isnew = book >= T.OPEN
            p = self.pidx.get(party, 0) if party else 0
            self.zc.append(dict(i=i, no=no, k=sidx.get(st, 0) if st else 0, grp=grp, pl=pl_i, cost=cost, bi=bi, bdu=book, s1=s1, end=end,
                                mdep=mdep, adj=adj, adjm=adjm, base=base, di=di, isnew=isnew, p=p, dprice=dprice or 0, gain=gain, n=n,
                                hd=-cost if (isnew and p) else 0.0, disp=disp))

    def dep(self, a, i):
        return (a['mdep'] if a['s1'] <= i <= a['end'] else 0) + (a['adj'] if i == a['adjm'] else 0)

    def accd(self, a, M):
        n_ = min(M, self.last)
        return a['base'] + a['mdep'] * max(0, min(a['end'], n_) - a['s1'] + 1) + (a['adj'] if (a['adjm'] > 0 and a['adjm'] <= n_) else 0)

    # ---------------------------------------------------------------- 运维登记
    def yunwei(self):
        rows = list(T.YW_ROWS) + ([] if self.clean else list(T.BAD_YW))
        sidx = {s['name']: no for no, s in self.st.items()}
        self.yw = []
        seen = set()
        for st, md, on, flt, nt in rows:
            k = sidx.get(st, -1)
            stok = k > 0 and self.st[k]['ok']
            mi = mon(md) if (k > 0 and md >= T.OPEN) else 0
            key = k * 1000 + mi if (k > 0 and 1 <= mi <= N_MON) else 0
            first = 1 if (key and key not in seen) else 0
            if key:
                seen.add(key)
            v = None
            if on is not None:
                if isinstance(on, (int, float)):
                    v = on / 100 if on > 1 else on
                elif on.endswith('%'):
                    v = float(on.rstrip('%')) / 100
                else:
                    v = float(on) / 100 if float(on) > 1 else float(on)
            onok = on is None or (v is not None and 0 <= v <= 1)
            ok = stok and md >= T.OPEN and mi <= N_MON and first == 1 and onok
            self.yw.append(dict(k=k, mi=mi, key=key, first=first, ok=ok, onu=v if (ok and on is not None) else None,
                                fltu=flt if (ok and flt is not None) else None, note=nt if ok else None))

    def yw_at(self, k, i):
        """the 运维登记 row of station k in month i (the first one with that key), or None"""
        for y in self.yw:
            if y['key'] == k * 1000 + i:
                return y
        return None

    # ---------------------------------------------------------------- 最后记录日
    def last_record(self):
        ds = [T.OPEN] + [z['d'] for z in self.zj if z['mi'] > 0] + [g['du'] for g in self.gj if g['ok']] + [s['mu'] for s in self.sd]
        ds += [a['bdu'] for a in self.zc] + [a['disp'] for a in self.zc if a['disp']] + [self.order_last]
        self.last_date = max(ds)
        self.last = min(N_MON, max(1, mon(self.last_date)))

    # ---------------------------------------------------------------- 站点矩阵
    def matrix(self):
        self.mx = {}
        L = self.last
        for k in range(1, N_ST + 1):
            s = self.st.get(k)
            for i in range(1, N_MON + 1):
                g = 1 if (s and s['ok'] and i <= L) else 0
                pk = self.pk.get((k, i), {})
                v = dict(okwh=pk.get('kwh', 0), oord=pk.get('n', 0), ore=pk.get('re', 0), ors=pk.get('rs', 0), otot=pk.get('tot', 0))
                sd = [x for x in self.sd if x['k'] == k and x['mi'] == i] if g else []
                v['kwh'] = v['okwh'] + sum(x['kwh'] for x in sd) if g else 0
                v['ord'] = v['oord'] if g else 0
                v['re'] = v['ore'] + sum(x['re'] for x in sd) if g else 0
                v['rs'] = v['ors'] + sum(x['rs'] for x in sd) if g else 0
                v['tot'] = v['otot'] + sum(x['amt'] for x in sd) if g else 0
                self.mx[(k, i)] = v
        for k in range(1, N_ST + 1):
            s = self.st.get(k)
            for i in range(1, N_MON + 1):
                v = self.mx[(k, i)]
                g = 1 if (s and s['ok'] and i <= L) else 0
                ce = kb = 0.0
                if g:
                    for b in self.gj:
                        if b['ok'] and b['k'] == k and b['mi'] == i:
                            ce += b['amt']
                            kb += b['kwh']
                    if s['grp']:
                        gs_ = sum(self.mx[(kk, i)]['kwh'] for kk in self.okst if self.st[kk]['grp'] == s['grp'])
                        w = v['kwh'] / gs_ if gs_ > 0.0005 else 1 / max(1, s['gn'])
                        ce += sum(b['amt'] for b in self.gj if b['ok'] and b['gk'] == s['grp'] and b['mi'] == i) * w
                        kb += sum(b['kwh'] for b in self.gj if b['ok'] and b['gk'] == s['grp'] and b['mi'] == i) * w
                v['ce'], v['kb'] = ce, kb
                v['kwhb'] = v['kwh'] if kb > 0.005 else 0.0
                v['rent'] = s['mrent'] if (g and s['mrent'] > 0 and s['smi'] > 0 and s['smi'] <= i <= s['emi']) else 0
                v['shr'] = (s['rate'] * (v['rs'] if s['bi'] == 1 else v['tot'])
                            if (g and s['mi'] == 2 and s['rate'] > 0 and max(1, s['smi']) <= i <= s['emi']) else 0)
                for pl in (1, 2, 3):
                    v[f'd{pl}'] = sum(self.dep(a, i) for a in self.zc if a['k'] == k and a['pl'] == pl) if g else 0
                v['gain'] = sum(a['gain'] for a in self.zc if a['k'] == k and a['di'] == i) if g else 0
                v['zn'] = sum(z['net'] for z in self.zj if z['eff'] in (CT['费用'], CT['收入']) and z['sti'] == k and z['gi'] == i) if g else 0
                for gs in range(1, 11):
                    v[f'z{gs}'] = sum(z['amt'] for z in self.zj if z['eff'] in (CT['费用'], CT['收入']) and z['sti'] == k and z['gs'] == gs
                                      and z['gi'] == i) if g else 0
                v['lease'] = v['rent'] + v['shr']
                v['np'] = v['re'] + v['rs'] - v['ce'] - v['rent'] - v['shr'] - v['d1'] - v['d2'] - v['d3'] + v['gain'] + v['zn']
                pk = self.pk.get((k, i), {})
                for x in ('guns', 'k1', 'k2', 'k3', 'k4', 'hrs', 'ghrs'):
                    v[x] = pk.get(x, 0) if g else 0
                for j in range(5):
                    bv = 0.0
                    if g:
                        bv = sum(b['b'][j] for b in self.gj if b['ok'] and b['k'] == k and b['mi'] == i)
                        if s['grp']:
                            gs_ = sum(self.mx[(kk, i)]['kwh'] for kk in self.okst if self.st[kk]['grp'] == s['grp'])
                            w = v['kwh'] / gs_ if gs_ > 0.0005 else 1 / max(1, s['gn'])
                            bv += sum(b['b'][j] for b in self.gj if b['ok'] and b['gk'] == s['grp'] and b['mi'] == i) * w
                    v[f'b{j + 1}'] = bv
                for t, zg in enumerate(('zv', 'zo', 'zf', 'zr', 'zc'), 1):
                    v[zg] = sum(z['net'] for z in self.zj if z['eff'] in (CT['费用'], CT['收入']) and z['sti'] == k and z['gi'] == i
                                and TG[z['gs']] == t) if g else 0
                v['mrev'] = v['re'] + v['rs'] + v['zr']
                v['mgp'] = v['mrev'] - v['ce'] - v['rent'] - v['shr'] - v['d1'] + v['zc']
        for k in range(1, N_ST + 1):
            s = self.st.get(k)
            if not (s and s['ok']):
                if s:
                    s['s0'] = 0
                continue
            if s['done']:
                s['s0'] = max(1, mon(s['done']))
            else:
                ii = [i for i in range(1, N_MON + 1) if self.mx[(k, i)]['kwh'] > 0]
                s['s0'] = min(ii) if ii else 0

    # ---------------------------------------------------------------- 月度底稿（全公司）
    def company(self):
        self.yd = {}
        for m in range(1, N_MON + 1):
            u = self.pu.get(m, {})
            pm = self.pm.get(m, dict(n=0, kwh=0, tot=0))
            y = dict(okwh=pm['kwh'], oord=pm['n'], otot=pm['tot'], utot=u.get('tot', 0), ukwh=u.get('kwh', 0))
            y['re'] = sum(self.pk[(k, i)]['re'] for (k, i) in self.pk if i == m) + u.get('re', 0) + sum(x['re'] for x in self.sd if x['mi'] == m)
            y['rs'] = sum(self.pk[(k, i)]['rs'] for (k, i) in self.pk if i == m) + u.get('rs', 0) + sum(x['rs'] for x in self.sd if x['mi'] == m)
            y['kwh'] = pm['kwh'] + sum(x['kwh'] for x in self.sd if x['mi'] == m)
            y['ord'] = pm['n']
            y['tot'] = pm['tot'] + sum(x['amt'] for x in self.sd if x['mi'] == m)
            y['ptot'] = pm['tot']
            y['ce'] = sum(b['amt'] for b in self.gj if b['ok'] and b['mi'] == m)
            y['kb'] = sum(b['kwh'] for b in self.gj if b['ok'] and b['mi'] == m)
            y['rent'] = sum(self.mx[(k, m)]['rent'] for k in range(1, N_ST + 1))
            y['shr'] = sum(self.mx[(k, m)]['shr'] for k in range(1, N_ST + 1))
            for pl in (1, 2, 3):
                y[f'd{pl}'] = sum(self.dep(a, m) for a in self.zc if a['pl'] == pl) if m <= self.last else 0
            y['gain'] = sum(a['gain'] for a in self.zc if a['di'] == m)
            for gs in range(1, 11):
                y[f'z{gs}'] = sum(z['amt'] for z in self.zj if z['eff'] in (CT['费用'], CT['收入']) and z['gs'] == gs and z['gi'] == m)
            lines(y)
            self.yd[m] = y
        c = 0
        cp = 0
        for m in range(1, N_MON + 1):
            c += self.yd[m]['np']
            cp += self.yd[m]['ptot']
            self.yd[m]['cnp'] = c
            self.yd[m]['cptot'] = cp

    # ---------------------------------------------------------------- 选的期间
    def view(self, year=None, month=None, period=None):
        """the 首页 selection: year / month (None = the last record), period 本月 / 本年累计 / 开账以来 (None = 本年累计)"""
        ld = self.last_date
        y = year or ld.year
        mth = month or (ld.month if y == ld.year else 12)
        mi = (y - T.OPEN.year) * 12 + mth - T.OPEN.month + 1
        now = mi if 1 <= mi <= N_MON else -1
        end = max(0, min(N_MON, mi))
        y0 = mi - mth + 1
        ys = max(1, y0)
        beg = max(0, min(N_MON, mi - 1))
        init = max(0, min(N_MON, y0 - 1))
        code = period_code(period) or 2
        lo, hi = span(code, now, ys, end)
        return dict(year=y, month=mth, mi=mi, now=now, end=end, ys=ys, beg=beg, init=init, lo=lo, hi=hi, y0=y0, code=code)

    def local(self, v, word):
        """电费分析 / 站点经营分析 第 3 行选的期间（空着、认不出＝首页 F4 的）: (lo, hi, code)"""
        code = period_code(word) or v['code']
        lo, hi = span(code, v['now'], v['ys'], v['end'])
        return lo, hi, code

    def station_period(self, k, v):
        out = {}
        s = self.st.get(k)
        rng = range(v['lo'], v['hi'] + 1) if (s and s['ok'] and v['hi'] >= v['lo']) else range(0)
        for key in (('kwh', 'ord', 'kb', 're', 'rs', 'ce', 'rent', 'shr', 'd1', 'd2', 'd3', 'gain') + tuple(f'z{g}' for g in range(1, 11))
                    + ('k1', 'k2', 'k3', 'k4', 'hrs', 'ghrs', 'b1', 'b2', 'b3', 'b4', 'b5')):
            out[key] = sum(self.mx[(k, i)][key] for i in rng)
        lines(out)
        ok = s and s['ok']
        upto = range(1, v['end'] + 1)
        out['c_np'] = sum(self.mx[(k, i)]['np'] for i in upto) if ok else 0
        out['c_kwh'] = sum(self.mx[(k, i)]['kwh'] for i in upto) if ok else 0
        out['c_lease'] = sum(self.mx[(k, i)]['lease'] for i in upto) if ok else 0
        out['c_paid'] = (-sum(z['net'] for z in self.zj if z['eff'] == CT['付款'] and z['p'] and self.pt[z['p']]['t'] == DT['房东']
                              and z['sti'] == k and 0 < z['mi'] <= v['end'])) if ok else 0
        out['inv'] = sum(a['cost'] for a in self.zc if a['k'] == k) if ok else 0
        out['ab'] = 0 if not ok else {'不分摊': 0, '按收入': max(0, out['re'] + out['rs']), '按电量': max(0, out['kwh'])}[self.alloc]
        return out

    def company_period(self, v, keys):
        rng = range(v['lo'], v['hi'] + 1) if v['hi'] >= v['lo'] else range(0)
        return {k: sum(self.yd[m][k] for m in rng) for k in keys}

    # ---------------------------------------------------------------- 往来、账户、资产负债表
    def h(self, j, n):
        p = self.pt[j]
        v = p['ar0'] - p['ap0']
        if j == self.plat and n >= 1:
            v += self.yd[n]['cptot']
        v += sum(x['amt'] for x in self.sd if x['p'] == j and 0 < x['mi'] <= n)
        v -= sum(z['net'] for z in self.zj if z['eff'] in (CT['收款'], CT['付款']) and z['p'] == j and 0 < z['mi'] <= n)
        v -= sum(b['amt'] for b in self.gj if b['ok'] and b['p'] == j and 0 < b['mi'] <= n)
        v += sum(a['hd'] for a in self.zc if a['p'] == j and 0 < a['bi'] <= n)
        v -= sum(self.mx[(k, i)]['lease'] for k in self.okst if self.st[k]['own'] == j for i in range(1, n + 1))
        return v

    def new(self, j, lo, hi):
        """what party j added from month lo to hi: customers = platform revenue, other sales; suppliers = bills, assets, site fees"""
        t = self.pt[j]['t']
        lo = max(lo, 1)
        if t in (1, 2):
            v = sum(self.yd[m]['ptot'] for m in range(lo, hi + 1)) if j == self.plat else 0
            return v + sum(x['amt'] for x in self.sd if x['p'] == j and lo <= x['mi'] <= hi)
        if 3 <= t <= 7:
            v = sum(b['amt'] for b in self.gj if b['ok'] and b['p'] == j and lo <= b['mi'] <= hi)
            v -= sum(a['hd'] for a in self.zc if a['p'] == j and lo <= a['bi'] <= hi)
            v += sum(self.mx[(k, i)]['lease'] for k in self.okst if self.st[k]['own'] == j for i in range(lo, hi + 1))
            return v
        return 0

    def o(self, j, n):
        return self.pt[j]['o0'] - sum(z['net'] for z in self.zj if z['eff'] == CT['往来款'] and z['p'] == j and 0 < z['mi'] <= n)

    def l(self, j, n):
        return self.pt[j]['l0'] + sum(z['net'] for z in self.zj if z['eff'] == CT['借款'] and z['p'] == j and 0 < z['mi'] <= n)

    def bal(self, i, n):
        a = self.acc[i]
        return (a['open'] + sum(z['net'] for z in self.zj if z['acc'] == i and 0 < z['mi'] <= n)
                - sum(z['net'] for z in self.zj if z['peer'] == i and z['eff'] == CT['内部转账'] and 0 < z['mi'] <= n))

    def qc(self, it):
        names = [x for x, _ in QC_ITEMS]
        return sum(a for nm_, a in T.QC_ROWS if names.index(nm_) + 1 == it)

    def bs(self, n, which):
        pts = self.pt.values()
        H = {j: self.h(j, n) for j in self.pt}
        O = {j: self.o(j, n) for j in self.pt}
        Lo = {j: self.l(j, n) for j in self.pt}
        B = {i: self.bal(i, n) for i in self.acc}
        cust = lambda p: p['t'] in (1, 2)
        supp = lambda p: 3 <= p['t'] <= 7
        pend = sum(z['net'] for z in self.zj if z['ok'] and z['eff'] == 0 and 0 < z['mi'] <= n)
        zjsum = lambda eff: sum(z['net'] for z in self.zj if z['eff'] == eff and 0 < z['mi'] <= n)
        inb = lambda a: a['bi'] <= n and a['di'] > n
        eq = 0.0
        for a in self.zc:
            eq += (a['cost'] if (a['isnew'] and a['p'] == 0 and a['bi'] <= n) else 0)
            eq -= a['dprice'] if 1 <= a['di'] <= n else 0
            eq += sum(z['net'] for z in self.zj if z['eff'] == CT['购置资产'] and z['asset'] == a['no'] and 0 < z['mi'] <= n)
        eq += sum(z['net'] for z in self.zj if z['eff'] == CT['购置资产'] and not z['asset'] and 0 < z['mi'] <= n)
        v = {}
        v['cash'] = sum(B[i] for i, a in self.acc.items() if a['type'] != 5) + sum(max(0, B[i]) for i, a in self.acc.items() if a['type'] == 5)
        v['ar'] = sum(max(0, H[p['j']]) for p in pts if cust(p))
        v['pre'] = sum(max(0, H[p['j']]) for p in pts if supp(p))
        v['oar'] = (sum(max(0, H[p['j']]) for p in pts if p['t'] >= 8) + sum(max(0, x) for x in O.values()) + self.qc(4) + max(0, -eq))
        v['chk_a'] = max(0, -pend)
        v['ppx'] = -sum(z['net'] for z in self.zj if z['eff'] in (CT['费用'], CT['收入']) and 0 < z['mi'] <= n and z['gi'] > n)
        v['ppd'] = sum(a['cost'] - self.accd(a, n) for a in self.zc if a['grp'] == 3 and inb(a))
        v['fa_c'] = sum(a['cost'] for a in self.zc if a['grp'] == 1 and inb(a))
        v['fa_a'] = sum(self.accd(a, n) for a in self.zc if a['grp'] == 1 and inb(a))
        v['fa_n'] = v['fa_c'] - v['fa_a']
        v['ia'] = sum(a['cost'] - self.accd(a, n) for a in self.zc if a['grp'] == 4 and inb(a))
        v['lt'] = sum(a['cost'] - self.accd(a, n) for a in self.zc if a['grp'] == 2 and inb(a))
        v['ap'] = sum(max(0, -H[p['j']]) for p in pts if supp(p))
        v['adv'] = sum(max(0, -H[p['j']]) for p in pts if cust(p))
        v['wage'] = sum(max(0, -H[p['j']]) for p in pts if p['t'] == DT['员工']) + self.qc(6)
        v['tax'] = self.qc(3)
        v['acr'] = -sum(z['net'] for z in self.zj if z['eff'] in (CT['费用'], CT['收入']) and z['gi'] <= n and z['mi'] > n)
        v['eqp'] = max(0, eq)
        v['loan_s'] = sum(Lo[p['j']] for p in pts if p['t'] == DT['股东'])
        v['loan_o'] = sum(Lo[p['j']] for p in pts if p['t'] != DT['股东']) + self.qc(2)
        v['oap'] = (sum(max(0, -H[p['j']]) for p in pts if p['t'] in (DT['股东'], DT['其他'])) + sum(max(0, -x) for x in O.values())
                    + self.qc(5) + sum(max(0, -B[i]) for i, a in self.acc.items() if a['type'] == 5))
        v['chk_l'] = max(0, pend)
        v['cap'] = self.qc(1) + zjsum(CT['股东投入'])
        assets = ['cash', 'ar', 'pre', 'oar', 'chk_a', 'ppx', 'ppd', 'fa_n', 'ia', 'lt']
        liabs = ['ap', 'adv', 'wage', 'tax', 'acr', 'eqp', 'loan_s', 'loan_o', 'oap', 'chk_l']
        v['ta'] = sum(v[k] for k in assets)
        v['tl'] = sum(v[k] for k in liabs)
        if which == '0':
            v['re'] = v['ta'] - v['tl'] - v['cap']
        else:
            v['re'] = self.re0 + (self.yd[n]['cnp'] if n >= 1 else 0) + zjsum(CT['股东取款'])
        v['te'] = v['cap'] + v['re']
        v['tle'] = v['tl'] + v['te']
        v['chk'] = rnd(v['ta'] - v['tle'])
        return v

    def balance_sheets(self, v):
        b0 = self.bs(0, '0')
        self.re0 = b0['re']
        return {'e': self.bs(v['end'], 'e'), 's': self.bs(v['init'], 's'), '0': b0}


def lines(y):
    """利润表 lines from the base columns (in place)"""
    y['ro'] = y['z8']
    y['cd'] = y['d1']
    y['co'] = y['z1']
    y['et'] = y['z2']
    y['es'] = y['z3'] + y['d3']
    y['ea'] = y['z4'] + y['d2']
    y['ef'] = y['z5']
    y['o1'] = y['z9']
    y['o2'] = y['z10']
    y['o3'] = y['gain']
    y['o5'] = y['z6']
    y['it'] = y['z7']
    y['rev'] = y['re'] + y['rs'] + y['ro']
    y['cogs'] = y['ce'] + y['rent'] + y['shr'] + y['cd'] + y['co']
    y['gp'] = y['rev'] - y['cogs']
    y['op'] = y['gp'] - y['et'] - y['es'] - y['ea'] - y['ef']
    y['pbt'] = y['op'] + y['o1'] + y['o2'] + y['o3'] - y['o5']
    y['np'] = y['pbt'] - y['it']
