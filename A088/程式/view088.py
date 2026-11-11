"""The expected 底稿 figures of the A088 report book for one look of the 首页 (and the pickers of the other sheets), computed from
the independent model in tmodel088 — the same rules as ledger088 / report088 / site088 / stmt088, written again in plain Python."""
from tmodel088 import *

LOW = 0.005


def nz(*vals):
    return any(abs(v) > LOW for v in vals)


def per(lo, hi):
    return lambda d: isnum(d) and lo < d <= hi


def upto(hi):
    return lambda d: isnum(d) and d <= hi


def view(M, look):
    V = dict(look=look, label=look['label'])
    o_ = M.open - 1
    base = min(M.last_date, M.asof) if M.last_date >= M.open else M.asof
    yr = look['home'][0] if look['home'][0] else day(base).year
    if look['home'][1]:
        mo = max(1, min(12, look['home'][1]))
    else:
        mo = day(base).month if yr == day(base).year else 12
    m1 = ser(eom(yr, mo))
    m0 = max(ser(D(yr, mo, 1)) - 1, o_)
    y0 = max(ser(D(yr, 1, 1)) - 1, o_)
    bounds = [max(ser(D(yr, 1, 1)) - 1, o_)] + [max(ser(eom(yr, m)), o_) for m in range(1, 13)]
    V.update(yr=yr, mo=mo, m1=m1, m0=m0, y0=y0, o_=o_, bounds=bounds, base=base)
    V['period'] = f'{yr}年{mo}月'
    hd_rows(M, V)
    kd_rows(M, V)
    dd_rows(M, V)
    sd_rows(M, V)
    md_rows(M, V)
    lists(M, V)
    return V


# ----------------------------------------------------------------------------- 合同底稿
def hd_rows(M, V):
    m0, m1, y0, o_ = V['m0'], V['m1'], V['y0'], V['o_']
    rows = []
    for c in M.ht:
        q = dict(i=c['i'], ok=c['first'])
        if not c['first']:
            q.update(name='', no='', cname='', site_i=0, host_i=0, own_i=0, amt=0, samt=-1, i0=0, rc0=0, q0=0, t0=0, rel=0, due=0, acc=0,
                     accb=0, setb=0)
            for k in ('Im0', 'Im1', 'Iy0', 'Rm0', 'Rm1', 'Ry0', 'Wm1', 'Wy0', 'Qm1', 'Xm1', 'Tm1', 'Pm1', 'Fm1', 'wq', 'wp', 'owe_p', 'owe_i',
                      'oy', 'rni', 'ani', 'invm', 'invy', 'rcvm', 'rcvy', 'a30', 'a90', 'a180', 'a365'):
                q[k] = 0
            q.update(ratio='', remind='', state='')
            rows.append(q)
            continue
        q.update(name=raw(c['name']), no=raw(c['no']), cname=raw(c['cname']), site_i=c['site_i'], host_i=c['host_i'], own_i=c['own_i'],
                 amt=N(c['amt']), samt=c['samt_u'], i0=N(c['i0']), rc0=N(c['rc0']), q0=N(c['q0']), t0=N(c['t0']), rel=c['rel'],
                 due=c['due_u'], acc=c['acc_u'], accb=c['accb_u'], setb=c['setb_u'])
        for tag, d in (('m0', m0), ('m1', m1), ('y0', y0)):
            I_, R_, W_ = M.ar_parts(c, d)
            q['I' + tag], q['R' + tag] = I_, R_
            if tag != 'm0':
                q['W' + tag] = xr(W_)
        Q, X, Tt = M.progress_parts(c, m1)
        q['Qm1'], q['Xm1'], q['Tm1'] = Q, xr(X), Tt
        q['Pm1'] = xr(Q - q['Xm1'] - Tt)
        i = c['i']
        q['Fm1'] = M.fee_of(lambda r_: r_['c_i'] == i, m1)
        q['wq'] = xr(sum(x['w_u'] for x in M.cz if x['c_i'] == i and x['date_u'] <= m1))
        q['wp'] = xr(sum(w['e_rcv'] for w in M.wt if w['c_i'] == i and w['date_u'] <= m1))
        q['owe_p'] = xr(q['Pm1'] - q['Rm1'] - q['Wm1'])
        q['owe_i'] = xr(q['Im1'] - q['Rm1'] - q['Wm1'])
        q['oy'] = xr(q['Iy0'] - q['Ry0'] - q['Wy0'])
        q['rni'] = xr(max(0, q['Rm1'] - q['Im1']))
        q['ani'] = xr(max(0, q['Im1'] - q['Rm1'] - q['Wm1']))
        q['invm'] = xr(q['Im1'] - q['Im0'])
        q['invy'] = xr(q['Im1'] - q['Iy0'])
        q['rcvm'] = xr(q['Rm1'] - q['Rm0'])
        q['rcvy'] = xr(q['Rm1'] - q['Ry0'])
        b = q['samt'] if q['samt'] >= 0 else q['amt']
        q['ratio'] = q['Rm1'] / b if b > 0 else ''
        for t in (30, 90, 180, 365):
            cut = m1 - t
            inv_old = (q['i0'] if o_ <= cut else 0) + sum(x['total'] for x in M.xx if x['c_i'] == i and x['use'] and x['date_u'] <= cut)
            q[f'a{t}'] = xr(max(0, min(q['owe_i'], inv_old - q['Rm1'] - q['Wm1'])))
        fake = dict(due_u=q['due'], acc_u=q['acc'], accb_u=q['accb'], samt_u=q['samt'], setb_u=q['setb'], rel=q['rel'])
        q['remind'] = M.remind_text(fake, m1, q['owe_p'], q['owe_i'], Tt)
        q['state'] = M.state_text(fake, q['samt'], q['Rm1'], q['Wm1'], Q, q['Im1'])
        rows.append(q)
    for q in rows:
        above = rows[:q['i'] - 1]
        q['rs'] = 0 if not q['ok'] else sum(1 for p in above if p['site_i'] == q['site_i'] and p['ok']) + 1
        q['rsh'] = 0 if not q['ok'] else sum(1 for p in above if p['site_i'] == q['site_i'] and p['host_i'] == q['host_i'] and p['ok']) + 1
        q['ks'] = q['site_i'] * 1000 + q['rs'] if (q['ok'] and q['site_i'] > 0) else 0
        q['ksh'] = (q['site_i'] * 100 + q['host_i']) * 1000 + q['rsh'] if (q['ok'] and q['site_i'] > 0 and q['host_i'] > 0) else 0
        q['pf'] = 1 if (q['ksh'] > 0 and q['rsh'] == 1) else 0
        q['act_ar'] = 1 if (q['ok'] and nz(q['owe_p'], q['owe_i'], q['Im1'], q['Rm1'])) else 0
        q['act_inv'] = 1 if (q['ok'] and nz(q['Im1'], q['Rm1'])) else 0
    for q in rows:
        if not q['pf']:
            for k in ('p_n', 'p_inv', 'p_rcv', 'p_own', 'p_fee', 'p_ded', 'p_dz', 'p_in', 'p_out', 'p_bal', 'p_undue', 'p_net'):
                q[k] = 0
            continue
        s, h = q['site_i'], q['host_i']
        grp = [p for p in rows if p['ok'] and p['site_i'] == s and p['host_i'] == h]
        a = HOFF + h
        to = upto(m1)
        q['p_n'] = len(grp)
        q['p_inv'] = xr(sum(p['Im1'] for p in grp))
        q['p_rcv'] = xr(sum(p['Rm1'] for p in grp))
        q['p_fee'] = xr(sum(p['Fm1'] for p in grp))
        q['p_own'] = xr(sum(z['net'] for z in M.zj if z['acct_i'] == a and z['cls'] == 1 and z['s_i'] == s and to(z['date_u'])))
        q['p_ded'] = xr(-sum(z['net'] for z in M.zj if z['cls'] == 5 and z['gh'] == h and z['s_i'] == s and to(z['date_u'])))
        q['p_dz'] = xr(-sum(z['net'] for z in M.zj if z['acct_i'] == a and z['dz'] > 0 and z['s_i'] == s and to(z['date_u'])))
        q['p_in'] = xr(sum(z['hx'] for z in M.zj if z['hh'] == h and z['s_i'] == s and z['hx'] > 0 and to(z['date_u'])))
        q['p_out'] = xr(-sum(z['hx'] for z in M.zj if z['hh'] == h and z['s_i'] == s and z['hx'] < 0 and to(z['date_u'])))
        q['p_bal'] = xr(sum(z['net'] for z in M.zj if z['acct_i'] == a and z['s_i'] == s and to(z['date_u']))
                        - sum(z['net'] for z in M.zj if z['peer_i'] == a and z['s_i'] == s and to(z['date_u'])))
        q['p_undue'] = xr(q['p_fee'] - q['p_ded'])
        q['p_net'] = xr(q['p_bal'] - q['p_undue'])
    V['hd'] = rows
    V['hd_list'] = [q for q in rows if q['ok']]
    V['hd_ar'] = [q for q in rows if q['act_ar']]
    V['hd_inv'] = [q for q in rows if q['act_inv']]
    V['hd_pairs'] = [q for q in rows if q['pf']]


# ----------------------------------------------------------------------------- 挂靠底稿
def kd_rows(M, V):
    m0, m1, y0, o_ = V['m0'], V['m1'], V['y0'], V['o_']
    sel = tx(V['look'].get('gw'))
    lo = m0 if sel == '本月' else (o_ if sel == '开账以来' else y0)
    hi = m1
    V['gw_lo'] = lo
    rows = []
    for h_i, h in enumerate(M.gk, 1):
        a = HOFF + h_i
        B = lambda d: M.host_bal(h_i, d) if h['used'] else xr(sum(z['net'] for z in M.zj if z['acct_i'] == a and z['date_u'] <= d)
                                                              - sum(z['net'] for z in M.zj if z['peer_i'] == a and z['date_u'] <= d))
        F = lambda d: M.fee_of(lambda r_: r_['ch'] == h_i, d)
        K = lambda d: M.host_ded(h_i, d)
        pr = per(lo, hi)
        q = dict(h=h_i, name=tx(h['name']), open=N(h['open']) if h['used'] else 0)
        for tag, d in (('m0', m0), ('m1', m1), ('y0', y0)):
            q['B' + tag], q['F' + tag], q['K' + tag] = B(d), F(d), K(d)
            q['N' + tag] = xr(q['B' + tag] - q['F' + tag] + q['K' + tag])
        q['nct'] = sum(1 for p in V['hd'] if p['host_i'] == h_i and p['ok'])
        q['ns'] = sum(1 for p in V['hd'] if p['host_i'] == h_i and p['pf'])
        q['bal0'] = xr(q['open'] + sum(z['net'] for z in M.zj if z['acct_i'] == a and z['s_i'] == 0 and z['date_u'] <= m1)
                       - sum(z['net'] for z in M.zj if z['peer_i'] == a and z['s_i'] == 0 and z['date_u'] <= m1))
        q['own'] = xr(sum(z['net'] for z in M.zj if z['acct_i'] == a and z['cls'] == 1 and pr(z['date_u'])))
        q['tin'] = xr(sum(z['hx'] for z in M.zj if z['hh'] == h_i and z['hx'] > 0 and pr(z['date_u'])))
        q['dz'] = xr(-sum(z['net'] for z in M.zj if z['acct_i'] == a and z['dz'] > 0 and pr(z['date_u'])))
        q['tout'] = xr(-sum(z['hx'] for z in M.zj if z['hh'] == h_i and z['hx'] < 0 and pr(z['date_u'])))
        live = [x for x in M.xx if x['live'] and x['ch'] == h_i and pr(x['date_u'])]
        q['fgl'] = xr(sum(x['gl'] for x in live) + sum(x['qt'] for x in live))
        q['ftax'] = xr(sum(x['fee'] for x in live) - q['fgl'])
        q['fadj'] = xr(sum(w['e_fee'] for w in M.wt if w['ch'] == h_i and pr(w['date_u'])))
        q['ded'] = xr(K(hi) - K(lo))
        q['op'] = xr(B(lo) - F(lo) + K(lo))
        q['cl'] = xr(B(hi) - F(hi) + K(hi))
        q['oth'] = xr(q['cl'] - (q['op'] + q['own'] + q['tin'] - q['dz'] - q['tout'] - q['fgl'] - q['ftax'] - q['fadj']))
        q['act'] = 1 if q['name'] else 0
        rows.append(q)
    V['kd'] = rows
    V['kd_list'] = [q for q in rows if q['act']]


# ----------------------------------------------------------------------------- 单位底稿 (+ 借款)
def site_pick(M, V, txt):
    """the 工地 of the 应付账款 / 发票跟踪 picker (empty = the first named site; unknown = 0)"""
    t = tx(txt)
    if t == '':
        return next((i for i, s in enumerate(M.gd, 1) if tx(s['name'])), 0)
    return first_pos(M.gd_names, t)


def dd_rows(M, V):
    m0, m1, y0, o_ = V['m0'], V['m1'], V['y0'], V['o_']
    sa = site_pick(M, V, V['look'].get('yf'))
    sf = site_pick(M, V, V['look'].get('fp'))
    V['yf_site'], V['fp_site'] = sa, sf
    yrp, mop, to = per(y0, m1), per(m0, m1), upto(m1)
    # loans first (the units read their earliest due date)
    jd = []
    for l_ in M.jk:
        q = dict(j=l_['j'], ok=l_['first'])
        if not l_['first']:
            q.update(no='', u_i=0, who='', tc=0, typ='', date=0, amt=0, rate='', due=0, note='', lent=0, back=0, off=0, bal=0, state='')
        else:
            lent, back, off, bal = M.loan_parts(l_, m1)
            du = l_['due_u']
            st = (('已还清' if lent > 0.005 else '还没借') if bal <= 0.005 else
                  (f'逾期{m1 - du}天' if (du > 0 and du < m1) else (f'还有{du - m1}天到期' if du > 0 else '没约定还款日')))
            q.update(no=raw(l_['no']), u_i=l_['u_i'], who=raw(l_['who']), tc=l_['tc'], typ=raw(l_['typ']), date=l_['date_u'], amt=N(l_['amt']),
                     rate=l_['rate'] if isnum(l_['rate']) else '', due=du, note=raw(l_['note']), lent=lent, back=back, off=off, bal=bal, state=st)
        jd.append(q)
    V['jd'] = jd
    V['jd_list'] = [q for q in jd if q['ok']]
    rows = []
    for u_i, u in enumerate(M.dw, 1):
        nmv = tx(u['name'])
        q = dict(u=u_i, name=nmv, tc=u['tc'] if nmv else 0, typ=tx(u['typ']), need=u['need_u'] if nmv else 0, term=u['term_u'] if nmv else 0,
                 ap0=N(u['ap0']) if nmv else 0, wl0=N(u['wl0']) if nmv else 0, ln0=N(u['ln0']) if nmv else 0, inv0=N(u['inv0']) if nmv else 0,
                 contact=tx(u['contact']), phone=tx(u['phone']))
        ap = lambda d: xr(q['ap0'] + sum(y['amt_u'] for y in M.yf if y['u_i'] == u_i and y['date_u'] <= d)
                          + sum(z['net'] for z in M.zj if z['cls'] == 2 and z['u_i'] == u_i and z['date_u'] <= d)
                          + sum(w['e_ap'] for w in M.wt if w['u_i'] == u_i and w['date_u'] <= d))
        q['APm0'], q['APm1'], q['APy0'] = ap(m0), ap(m1), ap(y0)
        reg = lambda p: xr(sum(y['amt_u'] for y in M.yf if y['u_i'] == u_i and p(y['date_u'])))
        pay = lambda own, p: xr(-sum(z['net'] for z in M.zj if z['cls'] == 2 and z['u_i'] == u_i and ((z['acct_i'] <= HOFF) == own)
                                     and p(z['date_u'])))
        pw = lambda tc1, p: xr(-sum(w['e_ap'] for w in M.wt if w['u_i'] == u_i and ((w['tc'] == 1) == tc1) and p(w['date_u'])))
        q.update(reg_m=reg(mop), reg_y=reg(yrp), pus_m=pay(True, mop), pus_y=pay(True, yrp), pho_m=pay(False, mop), pho_y=pay(False, yrp),
                 pow_m=pw(True, mop), pow_y=pw(True, yrp), padj_m=pw(False, mop), padj_y=pw(False, yrp))
        q['paid_c'] = xr(-sum(z['net'] for z in M.zj if z['cls'] == 2 and z['u_i'] == u_i and to(z['date_u']))
                         - sum(w['e_ap'] for w in M.wt if w['u_i'] == u_i and to(w['date_u'])))
        q['last'] = max([z['date_u'] for z in M.zj if z['u_i'] == u_i and z['cls'] == 2 and to(z['date_u'])] or [0])
        for t, key in ((0, 'u0'), (30, 'u30'), (90, 'u90')):
            cut = m1 - t - q['term']
            due = (q['ap0'] if o_ + q['term'] <= m1 - t else 0) + sum(y['amt_u'] for y in M.yf if y['u_i'] == u_i and y['date_u'] <= cut)
            q[key] = xr(max(0, min(q['APm1'], due - q['paid_c'])))
        q['WLm1'] = xr(q['wl0'] - sum(z['net'] for z in M.zj if z['cls'] == 11 and z['u_i'] == u_i and z['date_u'] <= m1)
                       + sum(w['e_wl'] for w in M.wt if w['u_i'] == u_i and w['date_u'] <= m1))
        q['WLy0'] = xr(q['wl0'] - sum(z['net'] for z in M.zj if z['cls'] == 11 and z['u_i'] == u_i and z['date_u'] <= y0)
                       + sum(w['e_wl'] for w in M.wt if w['u_i'] == u_i and w['date_u'] <= y0))
        q['wl_up'] = xr(-sum(z['net'] for z in M.zj if z['cls'] == 11 and z['u_i'] == u_i and z['net'] < 0 and yrp(z['date_u'])))
        q['wl_dn'] = xr(sum(z['net'] for z in M.zj if z['cls'] == 11 and z['u_i'] == u_i and z['net'] > 0 and yrp(z['date_u'])))
        q['wl_adj'] = xr(sum(w['e_wl'] for w in M.wt if w['u_i'] == u_i and yrp(w['date_u'])))
        ln = lambda d: xr(q['ln0'] - sum(z['net'] for z in M.zj if 7 <= z['cls'] <= 10 and z['u_i'] == u_i and z['date_u'] <= d)
                          + sum(w['e_ln'] for w in M.wt if w['u_i'] == u_i and w['date_u'] <= d))
        q['LNm1'], q['LNy0'] = ln(m1), ln(y0)
        zc = lambda cls, sg: xr(sg * sum(z['net'] for z in M.zj if z['cls'] == cls and z['u_i'] == u_i and yrp(z['date_u'])))
        q.update(ln_lent=zc(7, -1), ln_back=zc(8, 1), ln_borrow=zc(9, 1), ln_repay=zc(10, -1),
                 ln_off=xr(sum(w['X'] for w in M.wt if w['u_i'] == u_i and w['tc'] == 3 and yrp(w['date_u']))),
                 ln_wo=xr(sum(w['X'] for w in M.wt if w['u_i'] == u_i and w['tc'] == 6 and yrp(w['date_u']))))
        dues = [p['due'] for p in jd if p['u_i'] == u_i and p['bal'] > 0.005 and p['due'] > 0]
        q['ln_due'] = min(dues) if dues else 0
        q['ln_state'] = '' if q['ln_due'] == 0 else ('逾期' if q['ln_due'] < m1 else '未到期')
        q['need_c'] = xr(q['inv0'] + sum(y['amt_u'] for y in M.yf if y['u_i'] == u_i and y['need_u'] == 1 and to(y['date_u'])))
        q['invd_c'] = xr(sum(x['total'] for x in M.jx if x['u_i'] == u_i and x['use'] and to(x['date_u'])))
        q['invm'] = xr(sum(x['total'] for x in M.jx if x['u_i'] == u_i and x['use'] and mop(x['date_u'])))
        q['invy'] = xr(sum(x['total'] for x in M.jx if x['u_i'] == u_i and x['use'] and yrp(x['date_u'])))
        q['ninv'] = xr(q['need_c'] - q['invd_c'])
        q['pni'] = 0 if q['need'] == 0 else xr(max(0, q['inv0'] + q['paid_c'] - q['invd_c']))
        # site views
        def sview(s, which):
            if s == 0:
                return dict.fromkeys(which, 0)
            out = {}
            if 's_reg' in which:
                out['s_reg'] = xr(sum(y['amt_u'] for y in M.yf if y['u_i'] == u_i and y['s_i'] == s and to(y['date_u'])))
                out['s_pus'] = xr(-sum(z['net'] for z in M.zj if z['cls'] == 2 and z['u_i'] == u_i and z['s_i'] == s and z['acct_i'] <= HOFF
                                       and to(z['date_u'])))
                out['s_pho'] = xr(-sum(z['net'] for z in M.zj if z['cls'] == 2 and z['u_i'] == u_i and z['s_i'] == s and z['acct_i'] > HOFF
                                       and to(z['date_u'])))
                out['s_pow'] = xr(-sum(w['e_ap'] for w in M.wt if w['u_i'] == u_i and w['s_i'] == s and w['tc'] == 1 and to(w['date_u'])))
                out['s_padj'] = xr(-sum(w['e_ap'] for w in M.wt if w['u_i'] == u_i and w['s_i'] == s and w['tc'] != 1 and to(w['date_u'])))
            else:
                out['t_need'] = xr(sum(y['amt_u'] for y in M.yf if y['u_i'] == u_i and y['need_u'] == 1 and y['s_i'] == s and to(y['date_u'])))
                out['t_invd'] = xr(sum(x['total'] for x in M.jx if x['u_i'] == u_i and x['use'] and x['s_i'] == s and to(x['date_u'])))
                out['t_paid'] = xr(-sum(z['net'] for z in M.zj if z['cls'] == 2 and z['u_i'] == u_i and z['s_i'] == s and to(z['date_u']))
                                   - sum(w['e_ap'] for w in M.wt if w['u_i'] == u_i and w['s_i'] == s and to(w['date_u'])))
            return out
        q.update(sview(sa, ('s_reg', 's_pus', 's_pho', 's_pow', 's_padj')))
        q.update(sview(sf, ('t_need', 't_invd', 't_paid')))
        q['s_bal'] = xr(q['s_reg'] - q['s_pus'] - q['s_pho'] - q['s_pow'] - q['s_padj'])
        q['t_ninv'] = xr(q['t_need'] - q['t_invd'])
        q['t_pni'] = 0 if q['need'] == 0 else xr(max(0, q['t_paid'] - q['t_invd']))
        own = [p for p in V['hd'] if p['own_i'] == u_i and p['ok']]
        q['o_n'] = len(own)
        for k_, src in (('o_inv', 'Im1'), ('o_rcv', 'Rm1'), ('o_oi', 'owe_i'), ('o_op', 'owe_p'), ('o_rni', 'rni'), ('o_a30', 'a30'),
                        ('o_a90', 'a90'), ('o_a180', 'a180'), ('o_a365', 'a365')):
            q[k_] = 0 if not own else xr(sum(p[src] for p in own))
        named = nmv != ''
        q['act_o'] = 1 if (named and q['o_n'] > 0) else 0
        q['act_ap'] = 1 if (named and nz(q['APy0'], q['reg_y'], q['pus_y'], q['pho_y'], q['pow_y'], q['padj_y'], q['APm1'])) else 0
        q['act_inv'] = 1 if (named and (q['need'] == 1 or nz(q['invd_c'])) and nz(q['need_c'], q['invd_c'], q['pni'], q['ninv'])) else 0
        q['act_wl'] = 1 if (named and nz(q['WLy0'], q['wl_up'], q['wl_dn'], q['wl_adj'], q['WLm1'])) else 0
        q['act_ln'] = 1 if (named and nz(q['LNy0'], q['ln_lent'], q['ln_back'], q['ln_borrow'], q['ln_repay'], q['ln_off'], q['ln_wo'],
                                         q['LNm1'])) else 0
        q['act_s'] = 1 if (named and nz(q['s_reg'], q['s_pus'], q['s_pho'], q['s_pow'], q['s_padj'])) else 0
        q['act_t'] = 1 if (named and (q['need'] == 1 or nz(q['t_invd'])) and nz(q['t_need'], q['t_invd'], q['t_paid'])) else 0
        rows.append(q)
    V['dd'] = rows
    for k in ('ap', 'inv', 'wl', 'ln', 's', 't', 'o'):
        V['dd_' + k] = [q for q in rows if q['act_' + k]]


# ----------------------------------------------------------------------------- 工地底稿
def sd_rows(M, V):
    m0, m1, y0 = V['m0'], V['m1'], V['y0']
    rows = []
    for s_i, s in enumerate(M.gd, 1):
        nmv = tx(s['name'])
        mine = [p for p in V['hd'] if p['site_i'] == s_i and p['ok']]
        q = dict(s=s_i, name=nmv, full=tx(s['full']), owner=tx(s['owner']), status='' if not nmv else (tx(s['status']) or '在建'),
                 cost0=N(s['cost0']) if nmv else 0, nct=len(mine))
        sm = lambda k: xr(sum(p[k] for p in mine))
        q.update(camt=sm('amt'), Qm1=sm('Qm1'), Im1=sm('Im1'), i0=sm('i0'), Im=sm('invm'), Iy=sm('invy'), Rm1=sm('Rm1'), Rm=sm('rcvm'),
                 Ry=sm('rcvy'), owe_i=sm('owe_i'), owe_p=sm('owe_p'), Tm1=sm('Tm1'))
        q['Ic'] = xr(q['Im1'] - q['i0'])
        fee = lambda d: (sum(x['fee'] for x in M.xx if x['live'] and x['s_i'] == s_i and x['date_u'] <= d)
                         + sum(w['e_fee'] for w in M.wt if w['s_i'] == s_i and w['date_u'] <= d))
        for tag, d in (('m0', m0), ('m1', m1), ('y0', y0)):
            q['C' + tag] = xr(M.site_cost(s_i, d))
            q['F' + tag] = xr(fee(d))
        q.update(costm=xr(q['Cm1'] - q['Cm0']), costy=xr(q['Cm1'] - q['Cy0']), costc=q['Cm1'], feem=xr(q['Fm1'] - q['Fm0']),
                 feey=xr(q['Fm1'] - q['Fy0']), feec=q['Fm1'])
        q['gpm'] = xr(q['Im'] - q['costm'])
        q['gpy'] = xr(q['Iy'] - q['costy'])
        q['gpc'] = xr(q['Ic'] - q['costc'])
        q['gpt'] = xr(q['Im1'] - q['costc'] - q['cost0'])
        q['act'] = 1 if nmv else 0
        rows.append(q)
    V['sd'] = rows
    V['sd_list'] = [q for q in rows if q['act']]


# ----------------------------------------------------------------------------- 月度底稿
def md_period(M, V, lo, hi):
    pr = per(lo, hi)
    to = upto(hi)
    p = {}
    p['inv'] = xr(sum(x['total'] for x in M.xx if x['use'] and x['c_i'] > 0 and pr(x['date_u'])))
    sc = lambda kk_ok: xr(sum(y['amt_u'] for y in M.yf if y['s_i'] > 0 and kk_ok(y['kk']) and pr(y['date_u']))
                          - sum(z['net'] for z in M.zj if z['cls'] == 3 and kk_ok(z['kk']) and pr(z['date_u']))
                          + sum(w['e_cost'] for w in M.wt if w['s_i'] > 0 and kk_ok(w['kk']) and pr(w['date_u'])))
    p['c_site'] = sc(lambda k: k != 2)
    p['c_tax'] = sc(lambda k: k == 2)
    live = [x for x in M.xx if x['live'] and pr(x['date_u'])]
    p['fee_gl'] = xr(sum(x['gl'] + x['qt'] for x in live) + sum(w['e_fee'] for w in M.wt if w['fxc'] >= 7 and pr(w['date_u'])))
    p['fee_tax'] = xr(sum(x['fee'] for x in live) + sum(w['e_fee'] for w in M.wt if pr(w['date_u'])) - p['fee_gl'])
    p['c_co'] = xr(sum(y['amt_u'] for y in M.yf if y['s_i'] == 0 and pr(y['date_u'])) - sum(z['net'] for z in M.zj if z['cls'] == 4 and pr(z['date_u']))
                   + sum(w['e_cost'] for w in M.wt if w['s_i'] == 0 and pr(w['date_u'])))
    p['bad'] = xr(sum(w['e_bad'] for w in M.wt if pr(w['date_u'])))
    p['oi'] = xr(sum(z['net'] for z in M.zj if z['cls'] == 12 and pr(z['date_u'])))
    p['rcv'] = xr(sum(z['net'] for z in M.zj if z['cls'] == 1 and pr(z['date_u'])) + sum(w['e_rcv'] for w in M.wt if pr(w['date_u'])))
    p['pay'] = xr(-sum(z['net'] for z in M.zj if z['cls'] == 2 and pr(z['date_u'])))
    p['gp'] = xr(p['inv'] - p['c_site'] - p['c_tax'] - p['fee_tax'] - p['fee_gl'])
    p['gpr'] = '' if abs(p['inv']) < 0.005 else p['gp'] / p['inv']
    p['np'] = xr(p['gp'] - p['c_co'] - p['bad'] + p['oi'])
    own_open = sum(N(a['open']) for a in M.acc)
    p['cash'] = xr(own_open + sum(z['net'] for z in M.zj if 0 < z['acct_i'] <= NA and to(z['date_u']))
                   - sum(z['net'] for z in M.zj if 0 < z['peer_i'] <= NA and to(z['date_u'])))
    host_open = sum(N(h['open']) for h in M.gk if h['used'])
    p['hostnet'] = xr(host_open + sum(z['net'] for z in M.zj if z['acct_i'] > NA and to(z['date_u']))
                      - sum(z['net'] for z in M.zj if z['peer_i'] > NA and to(z['date_u']))
                      - sum(x['fee'] for x in M.xx if x['live'] and to(x['date_u'])) - sum(w['e_fee'] for w in M.wt if to(w['date_u']))
                      - sum(z['net'] for z in M.zj if z['cls'] == 5 and to(z['date_u'])))
    p['ar'] = xr(sum(q['i0'] for q in V['hd']) - sum(q['rc0'] for q in V['hd'])
                 + sum(x['total'] for x in M.xx if x['c_i'] > 0 and x['use'] and to(x['date_u']))
                 - sum(z['net'] for z in M.zj if z['cls'] == 1 and to(z['date_u'])) - sum(w['e_rcv'] for w in M.wt if to(w['date_u']))
                 - sum(w['e_wo'] for w in M.wt if to(w['date_u'])))
    p['ap'] = xr(sum(N(u['ap0']) for u in M.dw if tx(u['name'])) + sum(y['amt_u'] for y in M.yf if to(y['date_u']))
                 + sum(z['net'] for z in M.zj if z['cls'] == 2 and to(z['date_u'])) + sum(w['e_ap'] for w in M.wt if to(w['date_u'])))
    p['wl'] = xr(sum(N(u['wl0']) for u in M.dw if tx(u['name'])) - sum(z['net'] for z in M.zj if z['cls'] == 11 and to(z['date_u']))
                 + sum(w['e_wl'] for w in M.wt if to(w['date_u'])))
    p['ln'] = xr(sum(N(u['ln0']) for u in M.dw if tx(u['name'])) - sum(z['net'] for z in M.zj if 7 <= z['cls'] <= 10 and to(z['date_u']))
                 + sum(w['e_ln'] for w in M.wt if to(w['date_u'])))
    return p


def md_rows(M, V):
    b = V['bounds']
    md = [md_period(M, V, b[m - 1], b[m]) for m in range(1, 13)]
    md += [md_period(M, V, V['m0'], V['m1']), md_period(M, V, V['y0'], V['m1']), md_period(M, V, V['o_'], V['m1']),
           md_period(M, V, V['o_'], V['y0'])]
    V['md'] = md               # index j-1 = the formula's INDEX(md_k, j)


# ----------------------------------------------------------------------------- 列表
def lists(M, V):
    V['lb_site'] = [q['name'] for q in V['sd'] if q['act']]
    V['lb_host'] = [q['name'] for q in V['kd'] if q['act']]
    V['lb_unit'] = [q['name'] for q in V['dd'] if q['name']]
    cn = [c for c in M.cost_names if c]
    V['lb_cost'] = cn + ['管理费、税费']
    V['lb_acc'] = [n for n in M.all_names if n]
