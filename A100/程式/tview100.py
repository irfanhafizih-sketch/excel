"""A100 synthetic test: the model of the report book for one look of the 首页 (and the selectors of the new sheets)."""
import calendar
from tmodel100 import *
from layout100 import PL, REV_LINES, COST_LINES


def view(M, v):
    """v = one of tdata100.VIEWS; returns V: every number the report sheets show"""
    b4, d4 = v.get('b4'), v.get('d4')
    stop_ = d4 or ASOF
    start = b4 or max(D(stop_.year, 1, 1), OPEN)
    before = start - DAY
    yr, mo = stop_.year, stop_.month
    ybefore = max(D(yr, 1, 1), OPEN) - DAY
    lastyear = D(yr, 1, 1) - DAY
    opd = OPEN - DAY
    me = {k: D(yr, k + 1, 1) - DAY if k < 12 else D(yr, 12, 31) for k in range(1, 13)}
    m_first = D(yr, mo, 1)
    m_last = D(yr, mo, calendar.monthrange(yr, mo)[1])
    V = dict(start=start, stop=stop_, yr=yr, mo=mo, ybefore=ybefore)
    inper = lambda d_: isinstance(d_, D) and start <= d_ <= stop_
    windows = {'p': (before, stop_), 'y': (ybefore, stop_), 'ce': (None, stop_), 'cy': (None, ybefore), 'p0': (before, stop_)}
    for k in range(1, 13):
        windows[f'm{k}'] = (lastyear if k == 1 else me[k - 1], me[k] if k < mo else stop_)
    V['windows'] = windows

    # ---- 合同底稿
    hd = []
    for typ, lst in ((1, M.xa), (2, M.wb), (3, M.ca)):
        for r in lst:
            gi = r['i'] + (0 if typ == 1 else N_XA if typ == 2 else N_XA + N_WB)
            if not r['ok']:
                continue
            h = dict(r=r, gi=gi, typ=typ, side=r['side'], pi=r['pi'], mod_i=r['mod_i'], need=r['need_u'], term=r['term_u'], oc=r['ocu'],
                     oi=r['oiu'], no=r['no'])
            t = r['term_u']
            cut = {'d': edate(stop_, -t), '3': edate(stop_, -t - 3), '6': edate(stop_, -t - 6), '12': edate(stop_, -t - 12)}
            h['o0'], h['o1'], h['oY'] = M.own(r, before), M.own(r, stop_), M.own(r, ybefore)
            for k_, x in cut.items():
                h['od' + k_] = M.own(r, x)
            ext0, ext1, extd, extY = M.ext(r, before), M.ext(r, stop_), M.ext(r, cut['d']), M.ext(r, ybefore)
            h['ext1'] = ext1
            h['bx0'], h['bx1'], h['bxY'] = xr(h['o0'] + ext0), xr(h['o1'] + ext1), xr(h['oY'] + extY)
            h['b0'], h['b1'] = xr(h['bx0'] + r['ocu']), xr(h['bx1'] + r['ocu'])
            h['bd'] = xr(h['odd'] + extd + (r['ocu'] if edate(OPEN - DAY, t) <= stop_ else 0))
            h['nb0'], h['nb1'] = xr(h['bx0'] + r['oiu']), xr(h['bx1'] + r['oiu'])
            h['r0'], h['r1'] = M.got(r, before), M.got(r, stop_)
            h['bal1'] = xr(h['b1'] - h['r1'])
            h['od'] = xr(max(0, h['bd'] - h['r1']))
            h['inv0'], h['inv1'] = M.invd(r, before), M.invd(r, stop_)
            h['uninv'] = xr(h['nb1'] - h['inv1']) if r['need_u'] else 0
            h['party'] = M.party(r['side'], r['pi'])['name']
            h['co'] = M.co[r['co_i'] - 1] if r['co_i'] else ''
            h['rate'] = r['rate_u']
            if typ != 2:
                st = tx(r.get('status'))
                d5 = r['d5']
                h['ret'] = 0 if (r['ret_bad'] or st == '终止') else r['a5']
                h['retr'] = 0 if h['ret'] == 0 else min(h['ret'], max(0, h['r1'] - (r['ocu'] + r['a1'] + r['a2'] + r['a3'] + r['a4'] - r['pre']
                                                                                   + ext1)))
                h['retl'] = xr(h['ret'] - h['retr'])
                got_w, due_w = ('已收清', '到期未收') if r['side'] == 1 else ('已付清', '到期未付')
                h['rstat'] = ('' if h['ret'] == 0 else got_w if h['retl'] <= 0.005 else '还没验收' if not d5 else '未到期' if d5 > stop_
                              else due_w)
                h['rdays'] = (stop_ - d5).days if (h['ret'] > 0 and h['retl'] > 0.005 and d5 and d5 <= stop_) else ''
                h['left'] = xr(h['b1'] - h['r1']) if st == '终止' else xr(r['base'] - r['pre'] - (r['a5'] if r['ret_bad'] else 0) + ext1
                                                                          + r['ocu'] - h['r1'])
                h['state'] = ('还没签' if r['date_u'] > stop_ else '终止' if st == '终止' else '完成' if st == '完成' else
                              '已验收' if (r['d4'] and r['d4'] <= stop_) else '已到货' if (r['d3'] and r['d3'] <= stop_) else
                              '已排产' if (r['d2'] and r['d2'] <= stop_) else '执行中')
                h['sdate'], h['total'] = r['date_u'], r['base']
                h['nextd'], h['days'], h['billm'] = '', '', 0
                active = st not in ('完成', '终止')
                h['proj'] = tx(r.get('proj') if typ == 1 else r.get('content'))
                h['xtype'] = r['xtype_u'] if typ == 1 else ''
                if typ == 1:
                    h['lc'], h['dfr'], h['slot'], h['pc'] = 1, 1, r['pf'], r['pc']
                    h['phead'] = 1 if r['pf'] == r['i'] else 0
                else:
                    h['lc'], h['dfr'], h['slot'], h['pc'] = r['lc'], r['dfr'], r['slot'], r['pc']
                    h['phead'] = 0
                g = {}
                for j in NODES:
                    dj = r[f'd{j}']
                    g[j] = 0 if not dj else ((0 if not h['pc'] else max(dj, h['pc'])) if h['dfr'] else dj)
                rec = lambda x: sum(r[f'a{j}'] for j in NODES if g[j] and OPEN <= g[j] <= x)
                h['rec'] = rec
                gm = lambda x: M.gross(r, x)
                pos_ = lambda x: 0 if not h['dfr'] else (gm(x) if (not h['pc'] or h['pc'] > x) else 0)
                h['posE'], h['posY'], h['posO'] = pos_(stop_), pos_(ybefore), pos_(opd)
                h['wfm'] = 0
            else:
                S, E = r['S'], r['E']
                h['ret'] = h['retr'] = h['retl'] = 0
                h['rstat'] = h['rdays'] = ''
                h['left'] = xr(r['fee_u'] * r['M'] - r['pre'] + ext1 + r['ocu'] - h['r1'])
                h['state'] = ('未开始' if S > stop_ else '已终止' if (E < r['end0'] and E <= stop_) else '已到期' if E < stop_ else
                              f'快到期（{(E - stop_).days}天）' if (E - stop_).days <= WARN else '执行中')
                n1 = M.wb_n(r, stop_)
                h['nextd'] = ('' if n1 >= r['N'] else edate(S, n1 * r['k']) if r['tmu'] else
                              (E if n1 == r['N'] - 1 else edate(S, (n1 + 1) * r['k']) - DAY))
                h['days'] = (E - stop_).days
                h['billm'] = xr(M.own(r, m_last) - M.own(r, m_first - DAY))
                h['sdate'] = r['sdate']
                h['total'] = xr(r['fee_u'] * r['M'])
                active = S <= stop_ and E >= start
                h['proj'] = tx(r.get('proj'))
                h['xtype'] = ''
                h['lc'], h['dfr'], h['slot'], h['pc'], h['phead'] = 2, 0, N_XA + r['i'], 0, 0
                Ro = M.wb_gross(r, opd)
                h['Ro'] = Ro
                h['rec'] = (lambda x, r=r, Ro=Ro: max(0, M.wb_gross(r, x) - Ro))
                h['posE'] = xr(h['rec'](stop_) + Ro - h['o1'] - r['pre'])
                h['posY'] = xr(h['rec'](ybefore) + Ro - h['oY'] - r['pre'])
                h['posO'] = xr(Ro - r['pre'])
                h['wfm'] = S.month if (S and S.year == (v.get('wf') or yr)) else 0
                h['units'] = N(r.get('units'))
                h['wr'] = tx(r.get('wr'))
                h['S'], h['E'], h['end0'] = S, E, r['end0']
            rec = h['rec']
            h['rec_b'], h['rec_e'], h['rec_y'] = rec(before), rec(stop_), rec(ybefore)
            h['dp'] = xr(h['rec_e'] - h['rec_b'])
            h['dy'] = xr(h['rec_e'] - h['rec_y'])
            for k in range(1, 13):
                if k > mo:
                    h[f'dm{k}'] = ''
                else:
                    hi = h['rec_e'] if k == mo else rec(me[k])
                    lo = h['rec_y'] if k == 1 else rec(me[k - 1])
                    h[f'dm{k}'] = xr(hi - lo)
            h['act_c'] = 1 if (h['sdate'] <= stop_ and (abs(h['bal1']) > 0.005 or abs(h['left']) > 0.005 or abs(h['b1'] - h['b0']) > 0.005
                                                       or abs(h['r1'] - h['r0']) > 0.005 or active)) else 0
            h['act_r'] = 1 if (typ != 2 and h['ret'] > 0 and h['retl'] > 0.005 and h['sdate'] <= stop_) else 0
            h['act_i'] = 1 if (r['need_u'] and h['sdate'] <= stop_ and (abs(h['uninv']) > 0.005 or abs(h['b1'] - h['b0']) > 0.005
                                                                       or abs(h['inv1'] - h['inv0']) > 0.005)) else 0
            h['act_b'] = 1 if (typ == 2 and h['billm'] > 0.005) else 0
            h['act_e'] = 1 if (typ == 2 and r['E'] >= stop_ - dt.timedelta(days=WARN) and (r['E'] - stop_).days <= WARN) else 0
            hd.append(h)
    wfk_n = {}
    for h in hd:
        if h['wfm']:
            wfk_n[h['wfm']] = wfk_n.get(h['wfm'], 0) + 1
            h['wfk'] = h['wfm'] * 10000 + wfk_n[h['wfm']]
        else:
            h['wfk'] = 0
    V['hd'] = hd
    V['hd_by_gi'] = {h['gi']: h for h in hd}

    # ---- 客户底稿 / 供应商底稿
    for side, plist, key_ in ((1, M.kh, 'khd'), (2, M.gy, 'gyd')):
        rows = []
        sl = M.sf if side == 1 else M.pj
        money, pk = ('recv', 'cus_i') if side == 1 else ('paid', 'sup_i')
        lst = M.xx if side == 1 else M.jx
        jamt, jdue = ('rec_u', 'cdue') if side == 1 else ('pay_u', 'sdue')
        for p in plist:
            i = p['i']
            mh = [h for h in hd if h['side'] == side and h['pi'] == i]
            mine = [s for s in sl if s['ok'] and s['pi'] == i]
            alone = [s for s in mine if not s['lt']]
            adj = [t for t in M.tz if t['ok'] and t['pi'] == i and t['sd'] == side]
            jys = [j for j in M.jy if j['ok'] and j[pk] == i]
            zs = [z_ for z_ in M.zj if z_[pk] == i]
            q = dict(i=i, name=tx(p['name']), contact=p['contact'], open=p['open'])
            hb0, hb1, hbY = sum(h['bx0'] for h in mh), sum(h['bx1'] for h in mh), sum(h['bxY'] for h in mh)
            tsum = lambda x: sum(s['amt_u'] for s in alone if le(s['date_u'], x))
            zsum = lambda x: sum(t['amt_u'] for t in adj if not t['ink'] and le(t['date_u'], x))
            jsum = lambda x: sum(j[jamt] for j in jys if le(j['date_u'], x))
            msum = lambda x: sum(z_[money] for z_ in zs if le(z_['date_u'], x))
            q['bal0'] = xr(p['open'] + hb0 + tsum(before) + zsum(before) + jsum(before) - msum(before))
            q['bill'] = xr(hb1 - hb0 + tsum(stop_) - tsum(before) + zsum(stop_) - zsum(before) + jsum(stop_) - jsum(before))
            q['cash'] = xr(msum(stop_) - msum(before))
            q['bal1'] = xr(q['bal0'] + q['bill'] - q['cash'])
            q['balY'] = xr(p['open'] + hbY + tsum(ybefore) + zsum(ybefore) + jsum(ybefore) - msum(ybefore))
            m1 = msum(stop_)
            for tag, x in (('0', stop_), ('3', edate(stop_, -3)), ('6', edate(stop_, -6)), ('12', edate(stop_, -12))):
                hkey = 'odd' if tag == '0' else 'od' + tag
                opd_ = p['open'] if edate(OPEN - DAY, p['term_u']) <= x else 0
                val = (opd_ + sum(h[hkey] for h in mh) + sum(s['amt_u'] for s in mine if s['due'] <= x)
                       + sum(t['amt_u'] for t in adj if t['due'] <= x) + sum(j[jamt] for j in jys if j[jdue] <= x) - m1)
                q['u' + tag] = xr(max(0, val))
            q['nd'] = xr(max(0, q['bal1'] - q['u0']))
            q['hret'] = sum(h['retl'] for h in mh)
            q['hretd'] = sum(h['retl'] for h in mh if h['typ'] != 2 and h['r']['d5'] and h['r']['d5'] <= stop_)
            hn0, hn1 = sum(h['bx0'] for h in mh if h['need']), sum(h['bx1'] for h in mh if h['need'])
            tn = lambda x: sum(s['amt_u'] for s in alone if s['need_u'] and le(s['date_u'], x))
            zn = lambda x: sum(t['amt_u'] for t in adj if not t['ink'] and t['need_u'] and le(t['date_u'], x))
            vv = lambda x: sum(v_['total'] for v_ in lst if v_['party_i'] == i and v_['use'] and v_['date_u'] <= x)
            q['ninv0'] = xr(p['inv0'] + hn0 + tn(before) + zn(before) - vv(before))
            q['needp'] = xr(hn1 - hn0 + tn(stop_) - tn(before) + zn(stop_) - zn(before))
            q['invd'] = xr(vv(stop_) - vv(before))
            q['ninv1'] = xr(q['ninv0'] + q['needp'] - q['invd'])
            ds = [z_['date_u'] for z_ in zs if z_['ct'] == side and le(z_['date_u'], stop_)]
            q['last_cash'] = max(ds) if ds else ''
            q['act'] = 1 if (q['name'] and (abs(q['bal0']) > 0.005 or abs(q['bill']) > 0.005 or abs(q['cash']) > 0.005
                                            or abs(q['bal1']) > 0.005 or q['hret'] > 0.005)) else 0
            q['act_i'] = 1 if (q['name'] and any(abs(q[k]) > 0.005 for k in ('ninv0', 'needp', 'invd', 'ninv1'))) else 0
            rows.append(q)
        V[key_] = rows

    # ---- 发票底稿
    fd = []
    for co in list(range(1, N_CO + 1)) + [0]:
        for rb in range(1, 8):
            f = dict(co=('（没认出公司）' if co == 0 else tx(M.co[co - 1])), rl=RATE_LABELS[rb - 1])
            for pre_, lst in (('x', M.xx), ('j', M.jx)):
                sel = [v_ for v_ in lst if v_['co_i'] == co and v_['rb'] == rb and isinstance(v_['date_u'], D) and inper(v_['date_u'])]
                f[pre_ + 'n'] = sum(1 for v_ in sel if v_['first'])
                f[pre_ + 'a'] = sum(v_['amt'] for v_ in sel if v_['use'])
                f[pre_ + 't'] = sum(v_['tax'] for v_ in sel if v_['use'])
                f[pre_ + 's'] = sum(v_['total'] for v_ in sel if v_['use'])
            f['act'] = 1 if (f['xn'] or abs(f['xs']) > 0.005 or abs(f['xt']) > 0.005 or f['jn'] or abs(f['js']) > 0.005
                             or abs(f['jt']) > 0.005) else 0
            fd.append(f)
    V['fd'] = fd

    # ---- 台账底稿
    td = []
    for e in M.dt:
        w = M.wb[e['wb_i'] - 1] if e['wb_i'] else None
        st = tx(e.get('state'))
        insp = e.get('insp') if isinstance(e.get('insp'), D) else 0
        inb = 1 if (e['ok'] and st != '停保' and w and w['ok'] and w['S'] <= stop_ <= w['E']) else 0
        alert = 1 if (e['ok'] and st != '停保' and insp and (insp - stop_).days <= WARN) else 0
        td.append(dict(e=e, inb=inb, alert=alert, days=(insp - stop_).days if insp else '', insp=insp))
    V['td'] = td

    # ---- 业务模块汇总
    mk = []
    for m in (1, 2, 3, 4, 0):
        row = {}
        row['new'] = sum(h['total'] for h in hd if h['side'] == 1 and h['mod_i'] == m and inper(h['sdate']))
        row['ar'] = xr(sum(h['b1'] - h['b0'] for h in hd if h['side'] == 1 and h['mod_i'] == m)
                       + sum(s['amt_u'] for s in M.sf if s['ok'] and not s['lt'] and s['mod_i'] == m and inper(s['date_u']))
                       + sum(t['amt_u'] for t in M.tz if t['ok'] and t['sd'] == 1 and not t['ink'] and t['mod_i'] == m and inper(t['date_u'])))
        row['recv'] = sum(z_['recv'] for z_ in M.zj if z_['mod_i'] == m and inper(z_['date_u']))
        row['ap'] = xr(sum(h['b1'] - h['b0'] for h in hd if h['side'] == 2 and h['mod_i'] == m)
                       + sum(s['amt_u'] for s in M.pj if s['ok'] and not s['lt'] and s['mod_i'] == m and inper(s['date_u']))
                       + sum(t['amt_u'] for t in M.tz if t['ok'] and t['sd'] == 2 and not t['ink'] and t['mod_i'] == m and inper(t['date_u'])))
        row['paid'] = sum(z_['paid'] for z_ in M.zj if z_['mod_i'] == m and inper(z_['date_u']))
        row['exp'] = sum(z_['exp'] for z_ in M.zj if z_['mod_i'] == m and inper(z_['date_u']))
        row['oth'] = sum(z_['net'] for z_ in M.zj if z_['ct'] == 4 and z_['mod_i'] == m and inper(z_['date_u']))
        row['cash'] = xr(row['recv'] + row['oth'] - row['paid'] - row['exp'])
        mk.append(row)
    V['mk'] = mk
    months = []
    for m in range(1, 13):
        a, b = D(yr, m, 1), D(yr, m, calendar.monthrange(yr, m)[1])
        inm = lambda d_: isinstance(d_, D) and a <= d_ <= b
        row = dict(recv=sum(z_['recv'] for z_ in M.zj if inm(z_['date_u'])), paid=sum(z_['paid'] for z_ in M.zj if inm(z_['date_u'])),
                   exp=sum(z_['exp'] for z_ in M.zj if inm(z_['date_u'])),
                   oth=sum(z_['net'] for z_ in M.zj if z_['ct'] == 4 and inm(z_['date_u'])))
        row['cash'] = xr(row['recv'] + row['oth'] - row['paid'] - row['exp'])
        for j in (1, 2, 3):
            row[f'm{j}'] = xr(sum(z_['recv'] + (z_['net'] if z_['ct'] == 4 else 0) - z_['paid'] - z_['exp'] for z_ in M.zj
                                  if z_['mod_i'] == j and inm(z_['date_u'])))
        x_ = [v_ for v_ in M.xx if v_['use'] and inm(v_['date_u'])]
        j_ = [v_ for v_ in M.jx if v_['use'] and inm(v_['date_u'])]
        row['xs'], row['xt'] = sum(v_['total'] for v_ in x_), sum(v_['tax'] for v_ in x_)
        row['js'], row['jt'] = sum(v_['total'] for v_ in j_), sum(v_['tax'] for v_ in j_)
        row['xn'] = sum(1 for v_ in M.xx if v_['first'] and inm(v_['date_u']))
        row['jn'] = sum(1 for v_ in M.jx if v_['first'] and inm(v_['date_u']))
        months.append(row)
    V['months'] = months

    # ---- 资金汇总 and the account list
    zb, la = [], []
    for j, a in enumerate(M.acc, 1):
        mine = [z_ for z_ in M.zj if z_['acct_i'] == j]
        into = [z_ for z_ in M.zj if z_['peer_i'] == j]
        bal = lambda x: xr(M.acc_open[j - 1] + sum(z_['net'] for z_ in mine if le(z_['date_u'], x))
                           - sum(z_['net'] for z_ in into if le(z_['date_u'], x)))
        inc = (sum(z_['net'] for z_ in mine if z_['net'] > 0 and inper(z_['date_u'])) - sum(z_['net'] for z_ in into if z_['net'] < 0
                                                                                            and inper(z_['date_u'])))
        out = (-sum(z_['net'] for z_ in mine if z_['net'] < 0 and inper(z_['date_u'])) + sum(z_['net'] for z_ in into if z_['net'] > 0
                                                                                             and inper(z_['date_u'])))
        la.append(dict(j=j, name=tx(a), typ=M.acc_typ[j - 1], co=tx(M.acc_co[j - 1]), open=M.acc_open[j - 1], b=bal(before), e=bal(stop_),
                       y=bal(ybefore), inc=inc, out=out))
        if not a:
            zb.append(None)
            continue
        lt_ = lambda d_: isinstance(d_, D) and d_ < start
        c = xr(M.acc_open[j - 1] + sum(z_['net'] for z_ in mine if lt_(z_['date_u'])) - sum(z_['net'] for z_ in into if lt_(z_['date_u'])))
        dd = sum(z_['net'] for z_ in mine if not z_['peer_i'] and z_['net'] > 0 and inper(z_['date_u']))
        ee = -sum(z_['net'] for z_ in mine if not z_['peer_i'] and z_['net'] < 0 and inper(z_['date_u']))
        ff = (sum(z_['net'] for z_ in mine if z_['peer_i'] and z_['net'] > 0 and inper(z_['date_u']))
              - sum(z_['net'] for z_ in into if z_['net'] < 0 and inper(z_['date_u'])))
        gg = (-sum(z_['net'] for z_ in mine if z_['peer_i'] and z_['net'] < 0 and inper(z_['date_u']))
              + sum(z_['net'] for z_ in into if z_['net'] > 0 and inper(z_['date_u'])))
        zb.append(dict(name=a, co=tx(M.acc_co[j - 1]), c=c, d=dd, e=ee, f=ff, g=gg, h=xr(c + dd - ee + ff - gg), no=tx(M.acc_no[j - 1])))
    V['zb'], V['la'] = zb, la
    cats = []
    for jj, cname in enumerate(M.cat, 1):
        if not tx(cname):
            continue
        sel = [z_ for z_ in M.zj if z_['cat_i'] == jj and z_['ok'] and inper(z_['date_u'])]
        if not sel:
            continue
        cats.append(dict(name=cname, type=M.cat_tname[cname], inc=sum(z_['net'] for z_ in sel if z_['net'] > 0 and not z_['peer_i']),
                         out=-sum(z_['net'] for z_ in sel if z_['net'] < 0 and not z_['peer_i']), n=len(sel)))
    V['cats'] = cats

    # ---- 列表底稿: 往来款类别, 人员, 对账单位, 承兑汇票
    lk = []
    for jj, cname in enumerate(M.cat, 1):
        nm_ = tx(cname)
        ct = M.cat_type.get(cname, 0) if nm_ else 0
        ic = M.cat_item.get(cname, 0) if nm_ else 0
        sign = 1 if ic in (21, 0) else -1
        b0 = sign * M.cat_open.get(cname, 0) if ct == 6 else 0
        wl = lambda x: xr(b0 + sum(z_['wl'] for z_ in M.zj if z_['cat_i'] == jj and le(z_['date_u'], x)))
        sel = [z_ for z_ in M.zj if z_['cat_i'] == jj and z_['ct'] == 6 and not z_['peer_i'] and inper(z_['date_u'])]
        row = dict(j=jj, name=nm_, ct=ct, ic=ic, item=tx([c[3] for c in T.CATS if c[0] == cname][0]) if nm_ else '', b0=b0, b=wl(before),
                   e=wl(stop_), y=wl(ybefore), inc=sum(z_['net'] for z_ in sel if z_['net'] > 0), out=-sum(z_['net'] for z_ in sel if z_['net'] < 0))
        row['act'] = 1 if (ct == 6 and any(abs(row[k]) > 0.005 for k in ('b', 'e', 'inc', 'out'))) else 0
        lk.append(row)
    V['lk'] = lk
    lr = []
    for jj, nm_ in enumerate(M.ry, 1):
        sel = [s for s in M.sf if s['wr_i'] == jj and s['ok'] and inper(s['date_u'])]
        row = dict(j=jj, name=tx(nm_), amt=sum(s['amt_u'] for s in sel), cost=sum(N(s['cost_v']) for s in sel), tax=sum(N(s['tax']) for s in sel),
                   profit=sum(N(s['profit']) for s in sel), tc=sum(s['tc_u'] for s in sel),
                   paidp=sum(z_['tp'] for z_ in M.zj if z_['hand_i'] == jj and inper(z_['date_u'])),
                   acc=sum(s['tc_u'] for s in M.sf if s['wr_i'] == jj and le(s['date_u'], stop_)),
                   paid=sum(z_['tp'] for z_ in M.zj if z_['hand_i'] == jj and le(z_['date_u'], stop_)))
        row['un'] = xr(row['acc'] - row['paid'])
        row['act'] = 1 if (row['name'] and any(abs(row[k]) > 0.005 for k in ('amt', 'tc', 'paidp', 'un'))) else 0
        lr.append(row)
    V['lr'] = lr

    # ---- 损益底稿
    items = []           # (lc, rd, amount, slot)
    for s in M.sf:
        items.append((s['lc'], s['rd'], s['amt_u'], s['slot']))
    for p in M.pj:
        items.append((p['lc'], p['rd'], p['amt_u'], p['slot']))
    for t in M.tz:
        items.append((t['lc'], t['rd'], t['pa'], t['slot']))
    for z_ in M.zj:
        items.append((z_['lc'], z_['rd'], z_['pa'], z_['slot']))
    for r in M.xa:
        if r['pcu']:
            items.append((8, r['pc'], r['pcu'], r['pf']))
    for j in M.jy:
        if j['ok']:
            items.append((5, j['date_u'], j['rec_u'], j['slot']))
            items.append((11, j['date_u'], j['pay_u'], j['slot']))
    for s in M.sf:
        if s['ok']:
            items.append((12, s['date_u'], s['tc_u'], s['slot']))
    V['items'] = items
    hdcol = {'p': 'dp', 'p0': 'dp', 'y': 'dy', 'ce': 'rec_e', 'cy': 'rec_y'}
    inw = lambda rd, w: isinstance(rd, D) and (w[0] is None or rd > w[0]) and rd <= w[1]
    pd = {}
    for L, _ in PL:
        for col_, w in windows.items():
            if col_.startswith('m') and int(col_[1:]) > mo:
                pd[(L, col_)] = ''
                continue
            if col_ == 'p0' and L > 14:
                pd[(L, col_)] = 0
                continue
            s0 = col_ == 'p0'
            hc = hdcol.get(col_, f'dm{col_[1:]}' if col_.startswith('m') else None)
            tot = sum(N(h[hc]) for h in hd if h['lc'] == L and (not s0 or h['slot'] == 0))
            tot += sum(a for lc, rd, a, sl in items if lc == L and inw(rd, w) and (not s0 or sl == 0))
            pd[(L, col_)] = xr(tot)
    V['pd'] = pd
    pl = {}
    for col_ in windows:
        if col_ == 'p0':
            continue
        if col_.startswith('m') and int(col_[1:]) > mo:
            pl[col_] = None
            continue
        g = lambda L: N(pd[(L, col_)])
        rev = xr(sum(g(L) for L in REV_LINES))
        cost = xr(sum(g(L) for L in COST_LINES))
        gp = xr(rev - cost)
        op = xr(gp - g(15) - g(16) - g(17) - g(18))
        pt = xr(op + g(19) - g(20))
        pl[col_] = dict(rev=rev, cost=cost, gp=gp, gm=(gp / rev if abs(rev) >= 0.005 else ''), op=op, pt=pt, np=xr(pt - g(21)))
    V['pl'] = pl

    # ---- 资产负债表
    def deferred(lst, x, amt, cond=lambda o: True):
        return (sum(o[amt] for o in lst if o['dfr'] == 1 and o['ok'] and cond(o) and le(o['date_u'], x))
                - sum(o[amt] for o in lst if o['dfr'] == 1 and o['ok'] and cond(o) and isinstance(o['rd'], D) and o['rd'] <= x))

    def net_cum(col_):
        g = lambda L: N(pd[(L, col_)])
        return sum(g(L) for L in range(1, 8)) - sum(g(L) for L in range(8, 19)) + g(19) - g(20) - g(21)

    opening = (sum(M.acc_open) + sum(p['open'] for p in M.kh) - sum(p['open'] for p in M.gy) + sum(row['b0'] for row in lk)
               - sum(h['posO'] for h in hd if h['typ'] == 1) + sum(h['posO'] for h in hd if h['typ'] == 2)
               + sum(h['posO'] for h in hd if h['typ'] == 3) + sum(r['pcu'] for r in M.xa))
    bs = {}
    for side_, x, lak, khk, posk, pdc in (('E', stop_, 'e', 'bal1', 'posE', 'ce'), ('Y', ybefore, 'y', 'balY', 'posY', 'cy')):
        dq = sum(z_['dq'] for z_ in M.zj if le(z_['date_u'], x))
        lkv = lambda cond: sum(row[lak] for row in lk if row['ct'] == 6 and cond(row))
        b = {}
        b['cash'] = xr(sum(a[lak] for a in la if a['typ'] in (1, 3, 4, 5, 8, 0) and a['name']) + sum(a[lak] for a in la if a['typ'] == 2
                                                                                                         and a[lak] > 0))
        b['note'] = xr(sum(a[lak] for a in la if a['typ'] == 6))
        b['ar'] = xr(sum(q[khk] for q in V['khd'] if q[khk] > 0))
        b['ca'] = xr(sum(h[posk] for h in hd if h['typ'] == 2 and h[posk] > 0))
        b['pre'] = xr(-sum(q[khk] for q in V['gyd'] if q[khk] < 0))
        other = lambda row: row['ic'] not in (23, 24)
        b['oth_r'] = xr(sum(row[lak] for row in lk if row['ct'] == 6 and other(row) and row[lak] > 0)
                        + sum(a[lak] for a in la if a['typ'] == 7 and a[lak] > 0) + max(0, dq))
        b['dq_r'] = xr(max(0, dq))
        pcu_left = sum(r['pcu'] for r in M.xa) - sum(r['pcu'] for r in M.xa if r['pcu'] and r['pc'] and r['pc'] <= x)
        b['wip'] = xr(sum(h[posk] for h in hd if h['typ'] == 3) + deferred(M.pj, x, 'amt_u') + deferred(M.tz, x, 'pa', lambda o: o['lc'] >= 8)
                      + deferred(M.zj, x, 'pa') + pcu_left)
        b['ta'] = xr(sum(b[k] for k in ('cash', 'note', 'ar', 'ca', 'pre', 'oth_r', 'wip')))
        b['ap'] = xr(sum(q[khk] for q in V['gyd'] if q[khk] > 0))
        b['adv_c'] = xr(-sum(q[khk] for q in V['khd'] if q[khk] < 0))
        b['adv'] = xr(sum(h[posk] for h in hd if h['typ'] == 1) + deferred(M.sf, x, 'amt_u')
                      + deferred(M.tz, x, 'pa', lambda o: 0 < o['lc'] <= 7) - sum(h[posk] for h in hd if h['typ'] == 2 and h[posk] < 0))
        b['tc'] = xr(sum(s['tc_u'] for s in M.sf if le(s['date_u'], x)) - sum(z_['tp'] for z_ in M.zj if le(z_['date_u'], x)))
        b['oth_p'] = xr(sum(-row[lak] for row in lk if row['ct'] == 6 and other(row) and row[lak] < 0)
                        + sum(-a[lak] for a in la if a['typ'] in (2, 7) and a[lak] < 0) + max(0, -dq))
        b['dq_p'] = xr(max(0, -dq))
        b['loan'] = xr(-lkv(lambda row: row['ic'] == 23))
        b['cap'] = xr(-lkv(lambda row: row['ic'] == 24))
        b['tl'] = xr(sum(b[k] for k in ('ap', 'adv_c', 'adv', 'tc', 'oth_p', 'loan')))
        b['open'] = xr(opening)
        b['re'] = xr(b['open'] + net_cum(pdc))
        b['te'] = xr(b['cap'] + b['re'])
        b['tle'] = xr(b['tl'] + b['te'])
        b['chk'] = xr(b['ta'] - b['tl'] - b['te'])
        bs[side_] = b
    V['bs'] = bs
    V['dfr_left'] = deferred

    # ---- 项目底稿
    xd = []
    for s in range(1, N_XA + N_WB + 1):
        sales = s <= N_XA
        x = dict(s=s, typ=1 if sales else 2)
        if sales:
            r = M.xa[s - 1] if s <= len(M.xa) else None
            on = 1 if (r and r['ok'] and r['pf'] == r['i']) else 0
        else:
            i = s - N_XA
            r = M.wb[i - 1] if i <= len(M.wb) else None
            on = 1 if (r and r['ok']) else 0
        x['on'] = on
        if not on:
            x.update(act=0)
            xd.append(x)
            continue
        hs = [h for h in hd if h['slot'] == s]

        def rev(w, hc):
            out = sum(N(h[hc]) for h in hs if h['lc'] <= 7)
            out += sum(sf['amt_u'] for sf in M.sf if sf['slot'] == s and inw(sf['rd'], w))
            out += sum(t['pa'] for t in M.tz if t['slot'] == s and t['lc'] <= 7 and inw(t['rd'], w))
            out += sum(z_['pa'] for z_ in M.zj if z_['slot'] == s and z_['lc'] <= 7 and inw(z_['rd'], w))
            if not sales:
                out += sum(j['rec_u'] for j in M.jy if j['slot'] == s and j['ok'] and inw(j['date_u'], w))
            return xr(out)

        def cost(w, hc):
            out = sum(N(h[hc]) for h in hs if h['lc'] >= 8)
            out += sum(p['amt_u'] for p in M.pj if p['slot'] == s and inw(p['rd'], w))
            out += sum(t['pa'] for t in M.tz if t['slot'] == s and 8 <= t['lc'] <= 14 and inw(t['rd'], w))
            out += sum(z_['pa'] for z_ in M.zj if z_['slot'] == s and 8 <= z_['lc'] <= 14 and inw(z_['rd'], w))
            out += sum(sf['tc_u'] for sf in M.sf if sf['slot'] == s and sf['ok'] and inw(sf['date_u'], w))
            if sales:
                out += sum(rr['pcu'] for rr in M.xa if rr['pcu'] and rr['pf'] == s and inw(rr['pc'], w))
            else:
                out += sum(j['pay_u'] for j in M.jy if j['slot'] == s and j['ok'] and inw(j['date_u'], w))
            return xr(out)

        def exp(w):
            return xr(sum(z_['pa'] for z_ in M.zj if z_['slot'] == s and z_['lc'] >= 15 and z_['lc'] != 19 and inw(z_['rd'], w))
                      - sum(z_['pa'] for z_ in M.zj if z_['slot'] == s and z_['lc'] == 19 and inw(z_['rd'], w)))
        wp, wc = (before, stop_), (None, stop_)
        x['rev_p'], x['cost_p'], x['exp_p'] = rev(wp, 'dp'), cost(wp, 'dp'), exp(wp)
        x['rev_c'], x['cost_c'], x['exp_c'] = rev(wc, 'rec_e'), cost(wc, 'rec_e'), exp(wc)
        x['gp_p'], x['gp_c'] = xr(x['rev_p'] - x['cost_p']), xr(x['rev_c'] - x['cost_c'])
        x['gm'] = '' if abs(x['rev_c']) < 0.005 else x['gp_c'] / x['rev_c']
        x['net_p'], x['net_c'] = xr(x['gp_p'] - x['exp_p']), xr(x['gp_c'] - x['exp_c'])
        h0 = V['hd_by_gi'][s] if sales else V['hd_by_gi'][N_XA + (s - N_XA)]
        if sales:
            sh = [h for h in hs if h['typ'] == 1]
            x['name'] = tx(r.get('proj')) or tx(r['no'])
            x['party'] = h0['party']
            x['nct'] = len(sh)
            types = [t_ for t_ in XTYPES if any(h['xtype'] == t_ for h in sh)]
            x['xtypes'] = '、'.join(types)
            x['total'] = sum(h['total'] for h in sh)
            x['pc'] = r['pc']
            x['stat'] = '未验收' if (not r['pc'] or r['pc'] > stop_) else '已验收'
            x['wr'], x['units'] = '', sum(N(o.get('units')) for o in M.xa if o['ok'] and o['pf'] == s)
            x['sdate'] = min(h['sdate'] for h in sh)
            ph = [h for h in hs if h['typ'] == 3]
            pl_ = lambda o: o['slot'] == s
            x['wip'] = xr(sum(h['posE'] for h in ph) + deferred([p for p in M.pj if pl_(p)], stop_, 'amt_u')
                          + deferred([t for t in M.tz if pl_(t)], stop_, 'pa', lambda o: o['lc'] >= 8)
                          + deferred([z_ for z_ in M.zj if pl_(z_)], stop_, 'pa')
                          + sum(rr['pcu'] for rr in M.xa if rr['pf'] == s) - sum(rr['pcu'] for rr in M.xa if rr['pf'] == s and rr['pcu']
                                                                                   and rr['pc'] and rr['pc'] <= stop_))
            x['adv'] = xr(sum(h['posE'] for h in sh) + deferred([o for o in M.sf if pl_(o)], stop_, 'amt_u')
                          + deferred([t for t in M.tz if pl_(t)], stop_, 'pa', lambda o: 0 < o['lc'] <= 7))
            x['est'] = xr(x['total'] + sum(h['ext1'] for h in sh) - sum(h['total'] for h in ph) - sum(h['ext1'] for h in ph)
                          - sum(p['amt_u'] for p in M.pj if p['slot'] == s and not p['lt'] and p['ok'] and le(p['date_u'], stop_))
                          - sum(z_['pa'] for z_ in M.zj if z_['slot'] == s and z_['lc'] == 8 and le(z_['date_u'], stop_))
                          - sum(rr['pcu'] for rr in M.xa if rr['pf'] == s))
            x['got'] = sum(h['r1'] for h in sh)
            x['due'] = xr(sum(h['bal1'] for h in sh))
            x['paid'] = xr(sum(h['r1'] for h in ph) + sum(z_['paid'] for z_ in M.zj if z_['slot'] == s and z_['islot'] == 0
                                                           and le(z_['date_u'], stop_)))
            x['upaid'] = xr(sum(h['bal1'] for h in ph) + sum(p['amt_u'] for p in M.pj if p['slot'] == s and not p['lt'] and p['ok']
                                                              and le(p['date_u'], stop_))
                            - sum(z_['paid'] for z_ in M.zj if z_['slot'] == s and z_['islot'] == 0 and le(z_['date_u'], stop_)))
            x['act'] = 1 if any(h['sdate'] <= stop_ for h in sh) else 0
        else:
            ph = [h for h in hs if h['typ'] == 3]
            x['name'] = tx(r['no'])
            x['party'] = h0['party']
            x['nct'], x['xtypes'], x['total'], x['pc'] = 1, '', h0['total'], 0
            x['stat'], x['wr'], x['units'], x['sdate'] = h0['state'], h0['wr'], h0['units'], h0['sdate']
            x['wip'] = x['adv'] = x['est'] = 0
            x['got'], x['due'] = h0['r1'], h0['bal1']
            x['paid'] = xr(sum(h['r1'] for h in ph) + sum(z_['paid'] for z_ in M.zj if z_['slot'] == s and z_['islot'] == 0
                                                           and le(z_['date_u'], stop_)))
            x['upaid'] = xr(sum(h['bal1'] for h in ph) + sum(p['amt_u'] for p in M.pj if p['slot'] == s and not p['lt'] and p['ok']
                                                              and le(p['date_u'], stop_))
                            + sum(j['pay_u'] for j in M.jy if j['slot'] == s and le(j['date_u'], stop_))
                            - sum(z_['paid'] for z_ in M.zj if z_['slot'] == s and z_['islot'] == 0 and le(z_['date_u'], stop_)))
            x['act'] = 1 if (x['sdate'] <= stop_ and (h0['act_c'] or abs(x['rev_p']) > 0.005 or abs(x['cost_p']) > 0.005
                                                      or abs(x['exp_p']) > 0.005)) else 0
        xd.append(x)
    V['xd'] = xd
    return V
