"""Synthetic test of A101 (米粮、食用油贸易): the made-up books of tdata101 (开账 2025-10-01, 录入本截止 2026-03-31) are written into the
entry book, the merged copy (entry + report sheets) is recalculated in LibreOffice for four looks of the 首页 (empty = 2026-01-01..
2026-03-31, 2025-10-01..2025-12-31, 2026-02-01..2026-06-30, and the same books switched to 小规模纳税人 for 2025-10-01..2026-03-31, each
with other parties and dates on the two 对账单) and every auto column and tip of the entry book and every report figure
(利润表, 资产负债表, 进销存, 库存流水, 仓库库存, 销售毛利, 应收／应付账款, 两张对账单, 资金汇总, 发票汇总, 首页) is compared with the
independent Python model in tmodel101.
usage: test101.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test101.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci
from layout101 import *
import tdata101 as T
from tmodel101 import Model, xr, N, tx, ser, day, eom, isnum, red, D
import report101
from rbase101 import (ROWS, HOME, LR, ZC, JXC, LS, CK, ML, YS, YF, DK, DG, ZB, FPH, N_KH, N_GY, N_SP, N_WH, N_ACC, N_CAT, NL, D0,
                      TC_NAMES)
from ledger101 import PL, LSv, PERIODS
from report101 import ZC_LINES, ENTRY_TIPS
import build101

CLEAN = False


# ============================================================================= read the recalculated book
def grab(path, sheets):
    wb = load_workbook(path, data_only=True, read_only=True)
    out = {}
    for n in sheets:
        ws = wb[n]
        out[n] = {}
        for r, row in enumerate(ws.iter_rows(values_only=True), 1):
            out[n][r] = row
    wb.close()
    return out


class Book:
    def __init__(self, data_):
        self.data = data_

    def v(self, sheet, ref, row=None):
        """v(sheet, 'B7') or v(sheet, 'B', 7)"""
        if row is None:
            col = ''.join(ch for ch in ref if ch.isalpha())
            row = int(ref[len(col):])
        else:
            col = ref
        r = self.data[sheet].get(row) or ()
        c = ci(col) - 1
        x = r[c] if c < len(r) else None
        if isinstance(x, dt.datetime):
            x = x.date()
        return x


class Check:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        self.n += 1
        if isinstance(want, D) and isinstance(got, (int, float)) and not isinstance(got, bool):
            got = day(got)
        if isinstance(got, D) and isinstance(want, (int, float)) and not isinstance(want, bool):
            want = day(want)
        if want in (None, '') and got in (None, ''):
            return True
        if isnum(want) and not isinstance(want, D) and want == 0 and got in (None, ''):
            got = 0
        if isnum(want) and isnum(got) and not isinstance(want, D) and not isinstance(got, D):
            if abs(got - want) <= tol:
                return True
        elif tx(got) == tx(want):
            return True
        self.bad.append(f'{what}: got {got!r}, want {want!r}')
        return False

    def true(self, what, cond):
        self.n += 1
        if not cond:
            self.bad.append(what)

    def tip(self, what, got, hint, small=False):
        """a row typed wrong on purpose shows its hint; every other row has no red tip"""
        if small and tx(got).startswith('注意：小规模') and (not hint or hint.startswith('（')):
            hint = None                      # 小规模: this reminder comes before the grey notes
        if hint:
            self.true(f'{what} 提示应有「{hint}」，是「{got}」', hint in tx(got))
        else:
            self.true(f'{what} 提示不该是红字：「{got}」', not red(got))

    def report(self, label):
        print(f'{label}: {self.n - len(self.bad)}/{self.n} ok')
        for b in self.bad[:int(os.environ.get("SHOW", 80))]:
            print('  ✘', b)
        show = int(os.environ.get('SHOW', 80))
        if len(self.bad) > show:
            print(f'  … {len(self.bad) - show} more')


def blank(x):
    return '' if x is None else x


# ============================================================================= the expected report figures for one look of the 首页
def view(M, look):
    _, b4, d4, stk, stg = look[:5]
    V = {}
    to = ser(d4) if d4 else M.asof
    Y = day(to).year
    frm = ser(b4) if b4 else max(ser(D(Y, 1, 1)), M.open)
    qq, kq = frm - 1, M.open - 1
    qqc = max(qq, kq)
    ny = max(ser(D(Y, 1, 1)) - 1, kq)
    mb = [min(max(ser(eom(Y, m)), kq), to) for m in range(1, 13)]
    V.update(to=to, frm=frm, qq=qq, Y=Y, ny=ny, kq=kq)
    periods = ([(qqc, to), (ny, to)] + [(ny if m == 1 else mb[m - 2], mb[m - 1]) for m in range(1, 13)] + [(kq, to), (kq, ny)])
    V['pl'] = [pl(M, lo, hi) for lo, hi in periods]
    V['month_on'] = [ser(D(Y, m, 1)) <= to for m in range(1, 13)]
    # 商品底稿
    sd = []
    inr = lambda d: qq < d <= to
    for i, p in enumerate(M.sp, 1):
        L = [s for s in M.ls if s['kk'] == i]
        lq = lambda f, tcs=None: sum(s['dq'] for s in L if f(s['date']) and (tcs is None or s['tc'] in tcs))
        lv = lambda f, tcs=None: sum(s['dv'] for s in L if f(s['date']) and (tcs is None or s['tc'] in tcs))
        x = dict(i=i, name=p['name_t'], spec=tx(p['spec']), unit=p['unit_t'], fb=p['fb'])
        x['qs'] = xr(p['q0n'] + lq(lambda d: d <= qq), 4)
        x['vs'] = xr(p['v0n'] + lv(lambda d: d <= qq), 2)
        x['bq'] = xr(lq(inr, (1, 2)), 4)
        x['bv'] = xr(lv(inr, (1, 2)), 2)
        x['sq'] = -xr(lq(inr, (3, 4)), 4)
        x['sv'] = -xr(lv(inr, (3, 4)), 2)
        x['oq'] = xr(lq(inr, (5, 6, 7, 8)), 4)
        x['ov'] = xr(lv(inr, (5, 6, 7, 8)), 2)
        x['qe'] = xr(x['qs'] + x['bq'] - x['sq'] + x['oq'], 4)
        x['ve'] = xr(x['vs'] + x['bv'] - x['sv'] + x['ov'], 2)
        x['avg'] = x['ve'] / x['qe'] if x['qe'] > 0.00005 else ''
        x['avgc'] = x['ve'] / x['qe'] if x['qe'] > 0.00005 else p['fb']
        x['rev'] = sum(c['net'] for c in M.xs if c['ok'] and c['prod_i'] == i and inr(c['date_u']))
        x['gp'] = xr(x['rev'] - x['sv'], 2)
        nz = lambda k, t=0.005: abs(x[k]) > t
        x['act'] = 1 if x['name'] and (nz('qs', 0.00005) or nz('vs') or nz('bq', 0.00005) or nz('bv') or nz('sq', 0.00005) or nz('sv')
                                         or nz('oq', 0.00005) or nz('ov') or nz('qe', 0.00005) or nz('ve')) else 0
        x['act_m'] = 1 if x['name'] and (nz('rev') or nz('sv') or nz('sq', 0.00005)) else 0
        sd.append(x)
    V['sd'] = sd
    # 仓库底稿（仓库在外层）
    wd = []
    for w in range(1, N_WH + 1):
        for i, p in enumerate(M.sp, 1):
            if not p['name_t'] or not (M.wh[w - 1] if w <= len(M.wh) else ''):
                continue
            q = ((p['q0n'] if p['wh0_i'] == w else 0)
                 + sum(c['bq'] for c in M.cg if c['mv'] and c['prod_i'] == i and c['wh_i'] == w and c['date_u'] <= to)
                 - sum(c['bq'] for c in M.xs if c['mv'] and c['prod_i'] == i and c['wh_i'] == w and c['date_u'] <= to)
                 + sum(c['dqw'] for c in M.tz if c['ok'] and c['prod_i'] == i and c['wh_i'] == w and c['date_u'] <= to)
                 + sum(c['q2'] for c in M.tz if c['ok'] and c['prod_i'] == i and c['wh2_i'] == w and c['date_u'] <= to))
            q = xr(q, 4)
            if abs(q) > 0.00005:
                wd.append(dict(w=w, i=i, whn=M.wh[w - 1], name=p['name_t'], spec=tx(p['spec']), unit=p['unit_t'], qty=q,
                               avg=sd[i - 1]['avgc'], val=xr(q * sd[i - 1]['avgc'], 2)))
    V['wd'] = wd
    # 客户底稿 / 供应商底稿
    for side, key, plist in ((1, 'kd', M.kh), (2, 'gd2', M.gy)):
        rows = []
        for i, p in enumerate(plist, 1):
            x = dict(i=i, name=p['name_t'], term=p['term_u'], contact=tx(p['contact']), phone=tx(p['phone']), open=p['openn'],
                     inv0o=p['inv0n'])
            bal = lambda d: xr(p['openn'] + M.party_bill(side, i, d) - M.party_cash(side, i, d), 2)
            x['b0'], x['b1'], x['by'] = bal(qq), bal(to), bal(ny)
            x['bill'] = xr(M.party_bill(side, i, to) - M.party_bill(side, i, qq), 2)
            x['cash'] = xr(M.party_cash(side, i, to) - M.party_cash(side, i, qq), 2)
            m1 = M.party_cash(side, i, to)
            t = p['term_u']
            for k in (0, 30, 60, 90):
                x[f'u{k}'] = xr(max(0, (p['openn'] if kq + t <= to - k else 0) + M.party_bill(side, i, to - k - t) - m1), 2)
            x['nd'] = xr(max(0, x['b1'] - x['u0']), 2)
            x['ninv0'] = xr(p['inv0n'] + M.party_need(side, i, qq) - M.party_inv(side, i, qq), 2)
            x['needp'] = xr(M.party_need(side, i, to) - M.party_need(side, i, qq), 2)
            x['invd'] = xr(M.party_inv(side, i, to) - M.party_inv(side, i, qq), 2)
            x['ninv1'] = xr(x['ninv0'] + x['needp'] - x['invd'], 2)
            cl = [c['date_u'] for c in M.zj if c['cls'] == side and c['cus_i' if side == 1 else 'sup_i'] == i and c['date_u'] <= to]
            x['last_cash'] = max(cl) if cl else 0
            if side == 1:
                x['rev'] = sum(c['net'] for c in M.xs if c['ok'] and c['cus_i'] == i and inr(c['date_u']))
                x['cogs'] = sum(s['row']['cost_out'] for s in M.ls if s['src'] == 2 and s['pi'] == i and inr(s['date']))
                x['gp'] = xr(x['rev'] - x['cogs'], 2)
            else:
                x['rev'] = x['cogs'] = x['gp'] = 0
            nz = lambda k: abs(x[k]) > 0.005
            x['act'] = 1 if x['name'] and (nz('b0') or nz('bill') or nz('cash') or nz('b1')) else 0
            x['act_m'] = 1 if side == 1 and x['name'] and (nz('rev') or nz('cogs')) else 0
            x['act_i'] = 1 if x['name'] and (nz('ninv0') or nz('needp') or nz('invd') or nz('ninv1')) else 0
            rows.append(x)
        V[key] = rows
    V['bs'] = {'e': bs(M, V, to, 'e'), 'y': bs(M, V, ny, 'y')}
    V['st_kh'] = statement(M, V, 1, stk)
    V['st_gy'] = statement(M, V, 2, stg)
    V['zb'] = funds(M, V)
    V['fph'] = invoice_summary(M, V)
    return V


def pl(M, lo, hi):
    inr = lambda d: lo < d <= hi
    rev = sum(c['net'] for c in M.xs if c['ok'] and inr(c['date_u']))
    lsd = lambda tcs: sum(s['dv'] for s in M.ls if s['tc'] in tcs and inr(s['date']))
    cs = -(lsd((3,)) + lsd((4,)))
    ls_ = -lsd((5, 6, 7, 8))
    adj = sum(c['cost'] for c in M.cg if c['ok'] and not c['mv'] and inr(c['date_u']))
    item = lambda code: sum(c['plv'] for c in M.zj if c['plc'] == code and inr(c['date_u']))
    dep = sum(xr(M.accd(g, hi), 2) for g in M.gd) - sum(xr(M.accd(g, lo), 2) for g in M.gd)
    loss = sum(ad_loss(M, g) for g in M.gd if g['ok'] and inr(g['d_u']))
    x = dict(rev=rev, cs=cs, ls=ls_, adj=adj)
    x['cogs'] = cs + ls_ + adj
    x['gp'] = rev - x['cogs']
    x['gpr'] = '' if abs(rev) < 0.005 else x['gp'] / rev
    x.update(tax=item(4), sell=item(1), dep=dep, fin=item(3), oi=-item(5), noi=-item(6), loss=loss, it=item(8))
    x['admin'] = item(2) + dep
    x['op'] = x['gp'] - x['tax'] - x['sell'] - x['admin'] - x['fin'] + x['oi']
    x['noe'] = item(7) + loss
    x['tp'] = x['op'] + x['noi'] - x['noe']
    x['np'] = x['tp'] - x['it']
    return x


def ad_loss(M, g):
    if not g['ok'] or not g['d_u']:
        return 0
    return xr(g['cost_n'] - min(g['cap'], g['p0'] + g['mdep'] * max(0, g['md'] - 1 - g['bm'])), 2)


def bs(M, V, x, side):
    b = 'b1' if side == 'e' else 'by'
    up = lambda d: d <= x
    cls7 = lambda code: sum(c['net'] for c in M.zj if c['cls'] == 7 and c['plc'] == code and up(c['date_u']))
    own = lambda g: g['ok'] and g['s_u'] <= x and (g['d_u'] == 0 or g['d_u'] > x)
    r = {}
    r['cash'] = xr(sum(M.acc_open) + sum(c['net'] for c in M.zj if up(c['date_u'])) - sum(c['net'] for c in M.zj if c['peer_i'] > 0
                                                                                          and up(c['date_u'])), 2)
    r['ar'] = sum(p[b] for p in V['kd'] if p[b] > 0)
    r['pre'] = -sum(p[b] for p in V['gd2'] if p[b] < 0)
    r['orec'] = xr(M.orec0 - cls7(11), 2)
    r['dc'] = xr(-sum(c['net'] for c in M.zj if c['ok'] and c['cls'] == 0 and up(c['date_u'])), 2)
    r['inv'] = xr(sum(p['v0n'] for p in M.sp) + sum(s['dv'] for s in M.ls if up(s['date'])), 2)
    r['fa'] = sum(g['cost_n'] for g in M.gd if own(g))
    r['fdep'] = sum(xr(M.accd(g, V['to'] if side == 'e' else V['ny']), 2) for g in M.gd if own(g))
    r['fan'] = r['fa'] - r['fdep']
    r['ta'] = r['cash'] + r['ar'] + r['pre'] + r['orec'] + r['dc'] + r['inv'] + r['fan']
    r['ap'] = sum(p[b] for p in V['gd2'] if p[b] > 0)
    r['adv'] = -sum(p[b] for p in V['kd'] if p[b] < 0)
    r['tax'] = xr(M.tax0 + sum(c['tax'] for c in M.xs if c['ok'] and up(c['date_u'])) - sum(c['tax'] for c in M.cg if c['ok']
                                                                                              and up(c['date_u']))
                  + sum(c['net'] for c in M.zj if c['cls'] == 5 and up(c['date_u'])), 2)
    r['opay'] = xr(M.opay0 + cls7(12), 2)
    r['eqp'] = xr(sum(g['cost_n'] for g in M.gd if g['ok'] and g['s_u'] >= M.open and g['s_u'] <= x)
                  + sum(c['net'] for c in M.zj if c['cls'] == 8 and up(c['date_u'])), 2)
    r['loan'] = xr(M.loan0 + cls7(13), 2)
    r['tl'] = r['ap'] + r['adv'] + r['tax'] + r['opay'] + r['eqp'] + r['loan']
    r['cap'] = xr(M.cap0 + cls7(14), 2)
    ov = sum(xr(g['cost_n'] - g['p0'], 2) for g in M.gd if g['ok'] and g['s_u'] < M.open)
    r['ret0'] = xr(sum(M.acc_open) + sum(p['openn'] for p in M.kh) - sum(p['openn'] for p in M.gy) + sum(p['v0n'] for p in M.sp)
                   + M.orec0 + ov - M.tax0 - M.opay0 - M.loan0 - M.cap0, 2)
    r['ret1'] = V['pl'][14 if side == 'e' else 15]['np']
    r['ret'] = r['ret0'] + r['ret1']
    r['te'] = r['cap'] + r['ret']
    r['tle'] = r['tl'] + r['te']
    r['chk'] = xr(r['ta'] - r['tl'] - r['te'], 2)
    return r


def statement(M, V, side, sel_look):
    pn, a, b = sel_look
    key = 'kd' if side == 1 else 'gd2'
    plist = V[key]
    if tx(pn) == '':
        sel = next((p['i'] for p in plist if p['act']), 0)
    else:
        sel = next((p['i'] for p in plist if p['name'] == tx(pn)), 0)
    d0 = ser(a) if a else V['frm']
    d1 = ser(b) if b else V['to']
    S = dict(sel=sel, d0=d0, d1=d1)
    if not sel:
        return S
    p = (M.kh if side == 1 else M.gy)[sel - 1]
    before = lambda d: d < d0
    inr = lambda d: d0 <= d <= d1
    if side == 1:
        trade = lambda f: sum(c['amt_u'] for c in M.xs if c['ok'] and c['cus_i'] == sel and f(c['date_u']))
        cash = lambda f: sum(c['recv'] for c in M.zj if c['cus_i'] == sel and f(c['date_u']))
        need = lambda f: sum(c['amt_u'] for c in M.xs if c['ok'] and c['cus_i'] == sel and c['need_u'] == 1 and f(c['date_u']))
        invs = lambda f: sum(c['total'] for c in M.xx if c.get('use') and c.get('party_i') == sel and f(c['date_u']))
    else:
        trade = lambda f: (sum(c['own'] for c in M.cg if c['sup_i'] == sel and f(c['date_u']))
                           + sum(c['oth'] for c in M.cg if c['fpu'] == sel and f(c['date_u'])))
        cash = lambda f: sum(c['paid'] for c in M.zj if c['sup_i'] == sel and f(c['date_u']))
        need = lambda f: sum(c['amt_u'] for c in M.cg if c['sup_i'] == sel and c['need'] == 1 and f(c['date_u']))
        invs = lambda f: sum(c['total'] for c in M.jx if c.get('use') and c.get('party_i') == sel and f(c['date_u']))
        S['goods'] = xr(sum(c['amt_u'] for c in M.cg if c['ok'] and c['sup_i'] == sel and inr(c['date_u'])), 2)
    S['open'] = xr(p['openn'] + trade(before) - cash(before), 2)
    S['trade'] = xr(trade(inr), 2)
    S['cash'] = xr(cash(inr), 2)
    S['end'] = xr(S['open'] + S['trade'] - S['cash'], 2)
    if side == 2:
        S['fee'] = xr(S['trade'] - S['goods'], 2)
    S['ninv0'] = xr(p['inv0n'] + need(before) - invs(before), 2)
    S['needp'] = xr(need(inr), 2)
    S['invd'] = xr(invs(inr), 2)
    S['ninv1'] = xr(S['ninv0'] + S['needp'] - S['invd'], 2)
    lines = []
    if side == 1:
        for c in M.xs:
            if c['ok'] and c['cus_i'] == sel and inr(c['date_u']):
                lines.append((c['date_u'] * 100000 + c['i'], 'g', c))
        for c in M.zj:
            if c['cls'] == 1 and c['cus_i'] == sel and inr(c['date_u']):
                lines.append((c['date_u'] * 100000 + 50000 + c['j'], 'm', c))
    else:
        for c in M.cg:
            if c['ok'] and c['sup_i'] == sel and inr(c['date_u']):
                lines.append((c['date_u'] * 100000 + c['i'], 'g', c))
        for c in M.cg:
            if c['ok'] and c['oth'] != 0 and c['fpu'] == sel and inr(c['date_u']):
                lines.append((c['date_u'] * 100000 + 20000 + c['i'], 'f', c))
        for c in M.zj:
            if c['cls'] == 2 and c['sup_i'] == sel and inr(c['date_u']):
                lines.append((c['date_u'] * 100000 + 50000 + c['j'], 'm', c))
    lines.sort(key=lambda x: x[0])
    S['lines'] = lines
    return S


def funds(M, V):
    qq, to = V['qq'], V['to']
    inr = lambda d: qq < d <= to
    acc = []
    for j, n in enumerate(M.acc, 1):
        if not n:
            acc.append(None)
            continue
        o = xr(M.acc_open[j - 1] + sum(c['net'] for c in M.zj if c['acct_i'] == j and c['date_u'] <= qq)
               - sum(c['net'] for c in M.zj if c['peer_i'] == j and c['date_u'] <= qq), 2)
        own = [c for c in M.zj if c['acct_i'] == j and inr(c['date_u'])]
        inc = sum(c['net'] for c in own if c['net'] > 0 and c['peer_i'] == 0)
        out = -sum(c['net'] for c in own if c['net'] < 0 and c['peer_i'] == 0)
        tin = -sum(c['net'] for c in M.zj if c['peer_i'] == j and inr(c['date_u']))
        tout = -sum(c['net'] for c in own if c['peer_i'] > 0)
        acc.append(dict(name=n, type=M.acc_type[j - 1], open=o, inc=inc, out=out, tin=tin, tout=tout, end=xr(o + inc - out + tin - tout, 2)))
    cats = []
    for k, n in enumerate(M.cats, 1):
        rows = [c for c in M.zj if c['cat_i'] == k and inr(c['date_u'])]
        inc = sum(c['net'] for c in rows if c['net'] > 0)
        out = -sum(c['net'] for c in rows if c['net'] < 0)
        cats.append(dict(name=n, type=M.cat_type[k - 1], inc=inc, out=out))
    rows = [c for c in M.zj if c['cat_i'] == 0 and inr(c['date_u'])]
    q_ = dict(inc=sum(c['net'] for c in rows if c['net'] > 0), out=-sum(c['net'] for c in rows if c['net'] < 0))
    return dict(acc=acc, cats=cats, q=q_)


def invoice_summary(M, V):
    qq, to = V['qq'], V['to']
    inr = lambda d: isnum(d) and qq < d <= to
    xx = [c for c in M.xx if c.get('data')]
    jx = [c for c in M.jx if c.get('data')]
    out = {'bands': [], 'dk': [], 'months': []}
    used = lambda rows: [c for c in rows if c['use'] and inr(c['date_u'])]
    firsts = lambda rows: [c for c in rows if c['first'] and inr(c['date_u'])]
    for rv in RATES:
        inb = lambda c: isnum(c['rate_u']) and rv - 0.0005 <= c['rate_u'] < rv + 0.0005
        u = [c for c in used(xx) if inb(c)]
        out['bands'].append(dict(n=len([c for c in firsts(xx) if inb(c)]), amt=sum(c['amt'] for c in u), tax=sum(c['tax'] for c in u),
                                 total=sum(c['total'] for c in u)))
    u = used(xx)
    tot = dict(n=len(firsts(xx)), amt=sum(c['amt'] for c in u), tax=sum(c['tax'] for c in u), total=sum(c['total'] for c in u))
    out['bands'].append(dict(n=tot['n'] - sum(b['n'] for b in out['bands']),
                             amt=xr(tot['amt'] - sum(b['amt'] for b in out['bands']), 2),
                             tax=xr(tot['tax'] - sum(b['tax'] for b in out['bands']), 2),
                             total=xr(tot['total'] - sum(b['total'] for b in out['bands']), 2)))
    for k in (1, 2, 3):
        u = [c for c in used(jx) if c['dkc'] == k]
        out['dk'].append(dict(n=len([c for c in firsts(jx) if c['dkc'] == k]), amt=sum(c['amt'] for c in u), tax=sum(c['tax'] for c in u),
                              total=sum(c['total'] for c in u), ded=sum(c['ded'] for c in u)))
    Y = V['Y']
    for m in range(1, 13):
        lo, hi = ser(D(Y, m, 1)) - 1, ser(eom(Y, m))
        im = lambda d: isnum(d) and lo < d <= hi
        ux = [c for c in xx if c['use'] and im(c['date_u'])]
        uj = [c for c in jx if c['use'] and im(c['date_u'])]
        out['months'].append(dict(xa=sum(c['amt'] for c in ux), xt=sum(c['tax'] for c in ux), ja=sum(c['amt'] for c in uj),
                                  jd=sum(c['ded'] for c in uj)))
    return out


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    for j, want in enumerate(M.entry_accounts()):
        if want is not None:
            ck.eq(f'账户余额 {M.acc[j]}', B.v(JC, ACCc['bal'], ACC0 + j), want)
    ck.eq('基础资料 设置提示', B.v(JC, 'A23'), '')
    for k in range(CAT0, CAT1 + 1):
        n = B.v(JC, CATc['name'], k)
        if n:
            bad = [c for c in M.R['cats'] if c[0] == n and len(c) > 4]
            ck.tip(f'收支类别 {n}', B.v(JC, CATc['tip'], k), bad[0][4] if bad else None)
    for k in range(WH0, WH1 + 1):
        if B.v(JC, WHc['name'], k):
            ck.tip(f'仓库 {B.v(JC, WHc["name"], k)}', B.v(JC, WHc['tip'], k), None)
    ep = M.entry_products()
    for i, p in enumerate(M.sp):
        x = R0 + i
        hint = M.R['products'][i][16] if len(M.R['products'][i]) > 16 else None
        ck.tip(f'商品 {p["name_t"]}', B.v(SP, SPc['tip'], x), hint)
        if ep[i] and not hint:
            ck.eq(f'商品 {p["name_t"]} 当前库存', B.v(SP, SPc['stock'], x), ep[i]['stock'])
            ck.eq(f'商品 {p["name_t"]} 最近进价', B.v(SP, SPc['lastp'], x), blank(ep[i]['lastp']))
    for side, sh, plist, lst in ((1, KH, M.kh, M.R['customers']), (2, GY, M.gy, M.R['suppliers'])):
        ep = M.entry_parties(side)
        for i, p in enumerate(plist):
            x = R0 + i
            hint = lst[i][10] if len(lst[i]) > 10 else None
            ck.tip(f'{sh} {p["name_t"]}', B.v(sh, PTc['tip'], x), hint)
            if ep[i] and not hint:
                for k in ('bal', 'od', 'ninv'):
                    ck.eq(f'{sh} {p["name_t"]} {k}', B.v(sh, PTc[k], x), ep[i][k])
    for c in M.cg:
        x, w = R0 + c['i'] - 1, f'采购入库 第{R0 + c["i"] - 1}行'
        ck.tip(w, B.v(CG, CGc['tip'], x), c.get('hint'), M.small)
        ck.eq(f'{w} 结算数量', B.v(CG, CGc['qty'], x), blank(c['qty_u']))
        ck.eq(f'{w} 金额', B.v(CG, CGc['amt'], x), blank(c['amt_v']))
        ck.eq(f'{w} 发票类型', B.v(CG, CGc['kind'], x), c['kind_v'])
        ck.eq(f'{w} 税率', B.v(CG, CGc['rate'], x), blank(c['rate_v']))
        if c['ok']:
            for k in ('bq', 'cost', 'tax', 'uc'):
                ck.eq(f'{w} {k}', B.v(CG, CGc[k], x), blank(c[k]))
        else:
            ck.eq(f'{w} 不算：入库成本空着', B.v(CG, CGc['cost'], x), '')
    for c in M.xs:
        x, w = R0 + c['i'] - 1, f'销售出库 第{R0 + c["i"] - 1}行'
        ck.tip(w, B.v(XS, XSc['tip'], x), c.get('hint'))
        ck.eq(f'{w} 单价', B.v(XS, XSc['price'], x), blank(c['price_v']))
        ck.eq(f'{w} 金额', B.v(XS, XSc['amt'], x), blank(c['amt_v']))
        ck.eq(f'{w} 税率', B.v(XS, XSc['rate'], x), blank(c['rate_v']))
        if c['ok']:
            for k in ('bq', 'net', 'tax'):
                ck.eq(f'{w} {k}', B.v(XS, XSc[k], x), blank(c[k]))
    for c in M.tz:
        x, w = R0 + c['i'] - 1, f'库存调整 第{R0 + c["i"] - 1}行'
        ck.tip(w, B.v(TZ, TZc['tip'], x), c.get('hint'))
        if c['ok']:
            ck.eq(f'{w} 基本单位数量', B.v(TZ, TZc['bq'], x), blank(c['bq']))
            ck.eq(f'{w} 账面数量', B.v(TZ, TZc['book'], x), blank(c['book']))
            ck.eq(f'{w} 盘盈盘亏', B.v(TZ, TZc['diff'], x), blank(c['diff']))
    for c in M.zj:
        x, w = R0 + c['j'] - 1, f'资金台帐 第{R0 + c["j"] - 1}行'
        ck.tip(w, B.v(ZJ, ZJc['tip'], x), c.get('hint'))
        ck.eq(f'{w} 收支类别', B.v(ZJ, ZJc['cat'], x), c['cat_v'])
        ck.eq(f'{w} 余额', B.v(ZJ, ZJc['bal'], x), blank(c['bal']))
    ea = M.entry_assets()
    for g, e in zip(M.gd, ea):
        x, w = R0 + g['g'] - 1, f'固定资产 第{R0 + g["g"] - 1}行'
        ck.tip(w, B.v(GD, GDc['tip'], x), g.get('hint'))
        if e:
            for k in ('mdep', 'acc', 'nbv', 'state'):
                ck.eq(f'{w} {k}', B.v(GD, GDc[k], x), e[k])
    for sh, rows, side in ((XX, M.xx, 1), (JX, M.jx, 2)):
        for n, c in enumerate(rows):
            x, w = R0 + n, f'{sh} 第{R0 + n}行'
            ck.tip(w, B.v(sh, FPc['tip'], x), c.get('hint'))
            if c.get('data'):
                pname = (M.kh_names if side == 1 else M.gy_names)[c['party_i'] - 1] if c['party_i'] else ''
                ck.eq(f'{w} 对应单位', B.v(sh, FPc['party'], x), pname)
                ck.eq(f'{w} 开票日期', B.v(sh, FPc['date_u'], x), day(c['date_u']) if isnum(c['date_u']) else '')
                for k in ('amt', 'tax', 'total'):
                    ck.eq(f'{w} {k}', B.v(sh, FPc[k], x), c[k])
                ck.eq(f'{w} 税率', B.v(sh, FPc['rate'], x), c['rate_u'])
                ck.eq(f'{w} 计入', B.v(sh, FPc['use'], x), c['use'])
                if side == 2:
                    ck.eq(f'{w} 抵扣方式', B.v(sh, FPc['dk'], x), DK_TYPES[c['dkc'] - 1])
                    ck.eq(f'{w} 可抵扣', B.v(sh, FPc['ded'], x), blank(c['ded']))


# ============================================================================= compare: report book
def check_view(M, V, B, ck, label):
    L = lambda s: f'{label} {s}'
    # 利润表
    lr = ROWS['lr']
    for k, lab in PL:
        for j in range(14):
            want = V['pl'][j][k]
            if j >= 2 and not V['month_on'][j - 2]:
                want = ''
            ck.eq(L(f'利润表 {lab.strip()} 第{j + 1}列'), B.v(LR, chr(66 + j), lr[k]), want)
    # 资产负债表
    zr = ROWS['zc']
    for k, lab in ZC_LINES:
        if k == 'h':
            continue
        ck.eq(L(f'资产负债表 {lab} 期末'), B.v(ZC, 'B', zr[k]), V['bs']['e'][k])
        ck.eq(L(f'资产负债表 {lab} 年初'), B.v(ZC, 'C', zr[k]), V['bs']['y'][k])
    ck.eq(L('资产负债表 核对期末'), V['bs']['e']['chk'], 0)
    ck.eq(L('资产负债表 核对年初'), V['bs']['y']['chk'], 0)
    # 进销存
    jx_ = ROWS['jxc']
    items = [x for x in V['sd'] if x['act']]
    for n, x in enumerate(items):
        rr = jx_['list0'] + n
        for k, col_ in jx_['cols'].items():
            want = n + 1 if k == 'seq' else x[k]
            ck.eq(L(f'进销存 {x["name"]} {k}'), B.v(JXC, col_, rr), want)
    ck.eq(L('进销存 列了几行'), B.v(JXC, 'B', jx_['list0'] + len(items)), '')
    for col_, k in (('F', 'vs'), ('H', 'bv'), ('J', 'sv'), ('L', 'ov'), ('N', 've')):
        ck.eq(L(f'进销存 合计 {k}'), B.v(JXC, col_, 6), sum(x[k] for x in V['sd']))
    # 库存流水
    for p_, s_ in enumerate(M.ls, 1):
        rr = D0 + p_ - 1
        c = s_['row']
        w = L(f'库存流水 第{p_}行')
        g = lambda k: B.v(LS, LSv[k], rr)
        ck.eq(f'{w} 日期', g('date'), day(s_['date']))
        ck.eq(f'{w} 类型', g('typ'), TC_NAMES[s_['tc'] - 1])
        ck.eq(f'{w} 单号', g('no'), tx(c.get('no')) if s_['src'] < 3 else '')
        ck.eq(f'{w} 商品', g('prod'), M.sp_names[s_['kk'] - 1])
        ck.eq(f'{w} 仓库', g('wh'), M.wh[s_['wh'] - 1])
        party = (M.gy_names[s_['pi'] - 1] if s_['src'] == 1 else M.kh_names[s_['pi'] - 1]) if s_['src'] < 3 else tx(c.get('note'))
        ck.eq(f'{w} 对方', g('party'), party)
        ck.eq(f'{w} 入库数量', g('qin'), s_['dq'] if s_['dq'] > 0 else '')
        ck.eq(f'{w} 出库数量', g('qout'), -s_['dq'] if s_['dq'] < 0 else '')
        ck.eq(f'{w} 金额', g('amt'), s_['dv'])
        ck.eq(f'{w} 结存数量', g('qa'), s_['qa'], 0.0001)
        ck.eq(f'{w} 结存金额', g('va'), s_['va'])
        ck.eq(f'{w} 结存均价', g('avg'), s_['va'] / s_['qa'] if s_['qa'] > 0.00005 else '', 0.0001)
        neg = s_['dq'] < 0 and s_['qa'] < -0.00005
        tipv = tx(g('tip'))
        ck.true(f'{w} 提示「{tipv}」', tipv.startswith('负库存') if neg else (tipv.startswith('注意') if s_['fb'] else tipv == ''))
    ck.eq(L('库存流水 后面空着'), B.v(LS, LSv['seq'], D0 + len(M.ls)), '')
    # 仓库库存
    ckr = ROWS['ck']
    for n, x in enumerate(V['wd']):
        rr = ckr['list0'] + n
        for k, col_ in ckr['cols'].items():
            ck.eq(L(f'仓库库存 {x["whn"]} {x["name"]} {k}'), B.v(CK, col_, rr), x[k], 0.0001 if k == 'avg' else 0.006)
    ck.eq(L('仓库库存 列了几行'), B.v(CK, 'B', ckr['list0'] + len(V['wd'])), '')
    # 销售毛利
    mr = ROWS['ml']
    items = [x for x in V['sd'] if x['act_m']]
    for n, x in enumerate(items):
        rr = mr['list0'] + n
        want = dict(name=x['name'], sq=x['sq'], rev=x['rev'], cogs=x['sv'], gp=x['gp'], gpr='' if abs(x['rev']) < 0.005 else x['gp'] / x['rev'])
        for k, col_ in mr['c1'].items():
            ck.eq(L(f'销售毛利 商品 {x["name"]} {k}'), B.v(ML, col_, rr), want[k], 0.0001 if k == 'gpr' else 0.006)
    rev_all = V['pl'][0]['rev']
    ck.eq(L('销售毛利 商品合计收入'), B.v(ML, 'E', mr['tot']), rev_all)
    ck.eq(L('销售毛利 商品合计成本'), B.v(ML, 'F', mr['tot']), sum(x['sv'] for x in V['sd']))
    ck.eq(L('销售毛利 只记金额的'), B.v(ML, 'E', mr['adj']), xr(rev_all - sum(x['rev'] for x in V['sd']), 2))
    ck.eq(L('销售毛利 合计成本＝利润表销售成本'), B.v(ML, 'F', mr['tot']), V['pl'][0]['cs'])
    items = [x for x in V['kd'] if x['act_m']]
    tgp = sum(x['gp'] for x in V['kd'])
    for n, x in enumerate(items):
        rr = mr['list0'] + n
        want = dict(name=x['name'], rev=x['rev'], cogs=x['cogs'], gp=x['gp'], gpr='' if abs(x['rev']) < 0.005 else x['gp'] / x['rev'],
                    share='' if abs(tgp) < 0.005 else x['gp'] / tgp)
        for k, col_ in mr['c2'].items():
            ck.eq(L(f'销售毛利 客户 {x["name"]} {k}'), B.v(ML, col_, rr), want[k], 0.0001 if k in ('gpr', 'share') else 0.006)
    ck.eq(L('销售毛利 客户合计成本'), B.v(ML, 'M', mr['tot']), sum(x['cogs'] for x in V['kd']))
    # 应收账款 / 应付账款
    for kind, sh, key in (('kh', YS, 'kd'), ('gy', YF, 'gd2')):
        pr = ROWS[f'party_{kind}']
        items = [x for x in V[key] if x['act']]
        for n, x in enumerate(items):
            rr = pr['list0'] + n
            want = dict(name=x['name'], b0=x['b0'], bill=x['bill'], cash=x['cash'], b1=x['b1'], nd=x['nd'], b1_30=x['u0'] - x['u30'],
                        b31=x['u30'] - x['u60'], b61=x['u60'] - x['u90'], u90=x['u90'], term=x['term'],
                        last_cash=day(x['last_cash']) if x['last_cash'] else '', contact=x['contact'])
            for k, col_ in pr['cols'].items():
                ck.eq(L(f'{sh} {x["name"]} {k}'), B.v(sh, col_, rr), want[k])
        ck.eq(L(f'{sh} 列了几行'), B.v(sh, 'B', pr['list0'] + len(items)), '')
        for col_, k in (('C', 'b0'), ('D', 'bill'), ('E', 'cash'), ('F', 'b1'), ('G', 'nd'), ('K', 'u90')):
            ck.eq(L(f'{sh} 合计 {k}'), B.v(sh, col_, 6), sum(x[k] for x in V[key]))
    # 对账单
    for kind, sh in (('kh', DK), ('gy', DG)):
        S = V[f'st_{kind}']
        st, cols = ROWS[f'st_{kind}'], ROWS[f'st_{kind}_cols']
        who = '客户' if kind == 'kh' else '供应商'
        hv = lambda name: B.v(sh, cols['val'], st[name])
        ck.eq(L(f'{sh} 选的单位序'), hv(f'选{who}序'), S['sel'])
        if not S['sel']:
            continue
        ck.eq(L(f'{sh} 起'), hv(f'{who}对账起'), day(S['d0']))
        ck.eq(L(f'{sh} 止'), hv(f'{who}对账止'), day(S['d1']))
        for nm_, k in (('期初', 'open'), ('本期交易', 'trade'), ('本期收付', 'cash'), ('期末', 'end'), ('期初未开票', 'ninv0'),
                       ('本期需开票', 'needp'), ('本期已开票', 'invd'), ('期末未开票', 'ninv1')) + ((('本期货款', 'goods'), ('本期运杂费', 'fee'))
                                                                                if kind == 'gy' else ()):
            ck.eq(L(f'{sh} {nm_}'), hv(who + nm_), S[k])
        ck.eq(L(f'{sh} 上期结转行'), B.v(sh, cols['bal'], 12), S['open'])
        bal = S['open']
        for n, (key, typ, c) in enumerate(S['lines']):
            rr = 13 + n
            w = L(f'{sh} 第{n + 1}条')
            ck.eq(f'{w} 日期', B.v(sh, 'B', rr), day(key // 100000))
            if kind == 'kh':
                inc = c['amt_u'] if typ == 'g' else 0
                out = c['recv'] if typ == 'm' else 0
                ck.eq(f'{w} 销售金额', B.v(sh, 'H', rr), inc if typ == 'g' else '')
                ck.eq(f'{w} 收款金额', B.v(sh, 'I', rr), out if typ == 'm' else '')
                if typ == 'g':
                    ck.eq(f'{w} 数量', B.v(sh, 'E', rr), blank(c.get('qty')))
                    ck.eq(f'{w} 单价', B.v(sh, 'G', rr), blank(c['price_v']))
            else:
                goods = c['amt_u'] if typ == 'g' else 0
                fee = (c['own'] - c['amt_u']) if typ == 'g' else c['oth'] if typ == 'f' else 0
                out = c['paid'] if typ == 'm' else 0
                inc = goods + fee
                ck.eq(f'{w} 货款', B.v(sh, 'J', rr), goods if typ == 'g' else '')
                ck.eq(f'{w} 运杂费', B.v(sh, 'K', rr), fee if typ != 'm' else '')
                ck.eq(f'{w} 付款', B.v(sh, 'L', rr), out if typ == 'm' else '')
                if typ == 'g':
                    ck.eq(f'{w} 结算数量', B.v(sh, 'G', rr), blank(c['qty_u']))
            bal = xr(bal + inc - out, 2)
            ck.eq(f'{w} 余额', B.v(sh, cols['bal'], rr), bal)
        rr = 13 + len(S['lines'])
        ck.eq(L(f'{sh} 本期合计行'), B.v(sh, 'B', rr), '本期合计')
        ck.eq(L(f'{sh} 本期合计余额'), B.v(sh, cols['bal'], rr), S['end'])
        ck.eq(L(f'{sh} 逐行余额＝期末'), bal, S['end'])
    # 资金汇总
    zb = ROWS['zb']
    for j, a in enumerate(V['zb']['acc']):
        rr = zb['a0'] + j
        if a is None:
            ck.eq(L(f'资金汇总 第{rr}行空着'), B.v(ZB, 'A', rr), '')
            continue
        for col_, k in (('A', 'name'), ('B', 'type'), ('C', 'open'), ('D', 'inc'), ('E', 'out'), ('F', 'tin'), ('G', 'tout'), ('H', 'end')):
            ck.eq(L(f'资金汇总 {a["name"]} {k}'), B.v(ZB, col_, rr), a[k])
    ck.eq(L('资金汇总 期末合计＝资产负债表货币资金'), B.v(ZB, 'H', zb['at']), V['bs']['e']['cash'])
    for k_, cdat in enumerate(V['zb']['cats']):
        rr = zb['c0'] + k_
        ck.eq(L(f'资金汇总 类别 {cdat["name"]} 收入'), B.v(ZB, 'C', rr), cdat['inc'])
        ck.eq(L(f'资金汇总 类别 {cdat["name"]} 支出'), B.v(ZB, 'D', rr), cdat['out'])
    ck.eq(L('资金汇总 待查 收入'), B.v(ZB, 'C', zb['cq']), V['zb']['q']['inc'])
    ck.eq(L('资金汇总 待查 支出'), B.v(ZB, 'D', zb['cq']), V['zb']['q']['out'])
    # 发票汇总
    fr = ROWS['fph']
    F = V['fph']
    for k_, b in enumerate(F['bands']):
        rr = fr['r0'] + k_
        for col_, k in (('B', 'n'), ('C', 'amt'), ('D', 'tax'), ('E', 'total')):
            ck.eq(L(f'发票汇总 销项 {RATE_LABELS[k_]} {k}'), B.v(FPH, col_, rr), b[k])
    for k_, b in enumerate(F['dk']):
        rr = fr['r0'] + k_
        for col_, k in (('H', 'n'), ('I', 'amt'), ('J', 'tax'), ('K', 'total'), ('L', 'ded')):
            ck.eq(L(f'发票汇总 进项 {DK_TYPES[k_]} {k}'), B.v(FPH, col_, rr), b[k])
    for m, x in enumerate(F['months']):
        rr = fr['m0'] + m
        for col_, k in (('B', 'xa'), ('C', 'xt'), ('D', 'jd')):
            ck.eq(L(f'发票汇总 {m + 1}月 {k}'), B.v(FPH, col_, rr), x[k])
        ck.eq(L(f'发票汇总 {m + 1}月 差'), B.v(FPH, 'E', rr), x['xt'] - x['jd'])
    for key, cols in (('kd', 'ABCDE'), ('gd2', 'GHIJK')):
        items = [x for x in V[key] if x['act_i']]
        for n, x in enumerate(items):
            rr = fr['l0'] + n
            for col_, k in zip(cols, ('name', 'ninv0', 'needp', 'invd', 'ninv1')):
                ck.eq(L(f'发票汇总 {key} {x["name"]} {k}'), B.v(FPH, col_, rr), x[k])
        ck.eq(L(f'发票汇总 {key} 列了几行'), B.v(FPH, cols[0], fr['l0'] + len(items)), '')
    # 首页
    hl, hr = ROWS['home_left'], ROWS['home_right']
    P1 = V['pl'][0]
    left = [P1['rev'], P1['cs'], P1['gp'], P1['gpr'], P1['tax'] + P1['sell'] + P1['admin'] + P1['fin'], P1['np'], sum(x['bv'] for x in V['sd']),
            sum(c['recv'] for c in M.zj if V['qq'] < c['date_u'] <= V['to']), sum(c['paid'] for c in M.zj if V['qq'] < c['date_u'] <= V['to'])]
    for k, want in enumerate(left):
        ck.eq(L(f'首页① 第{k + 1}行'), B.v(HOME, 'B', hl + k), want, 0.0001 if k == 3 else 0.006)
    E = V['bs']['e']
    right = [E['ar'], sum(x['u0'] for x in V['kd']), E['adv'], E['ap'], sum(x['u0'] for x in V['gd2']), E['inv'], E['cash'], E['tax'],
             sum(x['ninv1'] for x in V['kd'] if x['ninv1'] > 0), sum(x['ninv1'] for x in V['gd2'] if x['ninv1'] > 0)]
    for k, want in enumerate(right):
        ck.eq(L(f'首页② 第{k + 1}行'), B.v(HOME, 'G', hr + k), want)
    ht = ROWS['home_tips']
    for i, (lab, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        tips = [B.v(sh, cl, r) for r in range(r0, r1 + 1)]
        ck.eq(L(f'首页③ {lab} 红字'), B.v(HOME, 'B', ht + i), sum(1 for t in tips if red(t)))
        ck.eq(L(f'首页③ {lab} 注意'), B.v(HOME, 'C', ht + i), sum(1 for t in tips if tx(t).startswith('注意')))
    hc = ROWS['home_checks']
    negs = sum(1 for s_ in M.ls if s_['dq'] < 0 and s_['qa'] < -0.00005)
    fbs = sum(1 for s_ in M.ls if s_['fb'] and not (s_['dq'] < 0 and s_['qa'] < -0.00005))
    ck.eq(L('首页③ 负库存'), B.v(HOME, 'B', hc), negs)
    ck.eq(L('首页③ 按参考成本'), B.v(HOME, 'C', hc), fbs)
    ck.eq(L('首页③ 放不下'), B.v(HOME, 'B', hc + 1), 0)
    ck.eq(L('首页③ 核对'), B.v(HOME, 'B', hc + 2), 0)
    ck.eq(L('首页③ 仓库负数'), B.v(HOME, 'B', hc + 3), sum(1 for x in V['wd'] if x['qty'] < -0.00005))
    ha = ROWS['home_acc']
    for j, a in enumerate(V['zb']['acc']):
        if a:
            ck.eq(L(f'首页④ {a["name"]}'), B.v(HOME, 'G', ha + j), a['end'])


# ============================================================================= run
def fill(wb):
    T.fill_entry(wb, CLEAN)


def fill_small(wb):
    T.fill_entry(wb, CLEAN, small=True)


def main():
    global CLEAN
    recalc, outdir = sys.argv[1], sys.argv[2]
    CLEAN = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        info = build101.main(outdir, recalc, fill=fill, fill_report=T.fill_report_for(T.DEMO_VIEW))
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return 0
    models = {False: Model(CLEAN), True: Model(CLEAN, small=True)}
    ck = Check()
    tag = '_clean' if CLEAN else ''
    if '--reuse' not in sys.argv:
        for k, look in enumerate(T.VIEWS):
            path = os.path.join(outdir, f'test101{tag}_v{k + 1}.xlsx')
            info = build101.recalc_merged(path, recalc, fill_small if look[5] else fill, T.fill_report_for(look))
            print(look[0], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '',
                  flush=True)
            ck.eq(f'{look[0]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report101.build_report(wb, ext=False)              # ROWS
    sheets = ENTRY_SHEETS[:-1] + [HOME, LR, ZC, JXC, LS, CK, ML, YS, YF, DK, DG, ZB, FPH]
    for k, look in enumerate(T.VIEWS):
        B = Book(grab(os.path.join(outdir, f'test101{tag}_v{k + 1}.xlsx'), sheets))
        M = models[look[5]]
        if k == 0 or look[5]:
            check_entry(M, B, ck)
        V = view(M, look)
        check_view(M, V, B, ck, look[0])
    ck.report('A101 test')
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
