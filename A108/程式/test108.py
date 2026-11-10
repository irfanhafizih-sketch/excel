"""Synthetic test of A108 (电脑零组件批发＋代购): the made-up books of tdata108 (开账 2025-10-01, 录入本截止 2026-03-31) are written into
the entry book, the merged copy (entry + report sheets) is recalculated in LibreOffice for three looks of the 首页 (empty =
2026-01-01..2026-03-31, 2025-10-01..2025-12-31, 2026-02-01..2026-06-30, each with other parties and dates on the two 对账单) and
every auto column and tip of the entry book and every figure of every report (利润表, 资产负债表, 进销存, 库存流水, 销售毛利,
代购汇总, 往来款汇总, 应收／应付账款, 两张对账单 line by line, 资金汇总, 发票汇总, 首页) is compared with the independent Python
model in tmodel108.
usage: test108.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test108.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout108 import *
import tdata108 as T
from tmodel108 import Model, xr, N, tx, ser, day, eom, isnum, isdate, red, D, LOW, first_pos
import report108
from rbase108 import (ROWS, HOME, LR, ZC, JXC, LS, ML, DGH, WLH, YS, YF, DK, DGS, ZB, FPH, N_KH, N_GY, N_SP, N_ACC, N_CAT, N_DG, N_WD, NL,
                      D0, TC_NAMES)
from ledger108 import PL, LSv
from report108 import ZC_LINES, ENTRY_TIPS, DG_CAP
import stmt108
import build108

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
        if isinstance(got, dt.time):                      # 0 in a date-formatted cell
            got = 0
        if isinstance(want, D) and isinstance(got, (int, float)) and not isinstance(got, bool):
            got = day(got)
        if isinstance(got, D) and isinstance(want, (int, float)) and not isinstance(want, bool):
            want = day(want)
        if want in (None, '') and got in (None, ''):
            return True
        if isinstance(want, (int, float)) and not isinstance(want, bool) and want == 0 and got in (None, ''):
            got = 0
        num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
        if num(want) and num(got):
            if abs(got - want) <= tol:
                return True
        elif not num(want) and not num(got) and tx(got) == tx(want):
            return True
        self.bad.append(f'{what}: got {got!r}, want {want!r}')
        return False

    def true(self, what, cond):
        self.n += 1
        if not cond:
            self.bad.append(what)

    def report(self, label):
        print(f'{label}: {self.n - len(self.bad)}/{self.n} ok')
        show = int(os.environ.get('SHOW', 80))
        for b in self.bad[:show]:
            print('  ✘', b)
        if len(self.bad) > show:
            print(f'  … {len(self.bad) - show} more')


def blank(x):
    return '' if x is None else x


def money(x):
    return f'{xr(x):,.2f}'


def cdate(n):
    d = day(n)
    return f'{d.year}年{d.month}月{d.day}日'


def cn_upper(x):
    """人民币大写, the way LibreOffice / Excel write TEXT(n,"[DBNum2][$-804]0"): 零 only for zeros inside a 4-digit group or the
    leading zeros of a lower group (103600 → 壹拾万叁仟陆佰, 100100 → 壹拾万零壹佰)"""
    digits = '零壹贰叁肆伍陆柒捌玖'
    c = int(xr(abs(x) * 100, 0))
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10

    def num(n):
        groups = []
        while n:
            groups.append(n % 10000)
            n //= 10000
        out = ''
        for gi in range(len(groups) - 1, -1, -1):
            v = groups[gi]
            if v == 0:
                continue
            ds = str(v) if gi == len(groups) - 1 else str(v).rjust(4, '0')
            pending, seen = False, False
            for p_, ch in enumerate(ds):
                if ch == '0':
                    if seen or gi != len(groups) - 1:
                        pending = True
                    continue
                if pending and (seen or out):
                    out += '零'
                pending = False
                seen = True
                out += digits[int(ch)] + ['', '拾', '佰', '仟'][len(ds) - 1 - p_]
            out += ['', '万', '亿'][gi]
        return out
    if c == 0:
        return '零元整'
    s = (num(yuan) + '元') if yuan > 0 else ''
    if c % 100 == 0:
        return s + '整'
    s += (digits[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    s += (digits[fen] + '分') if fen > 0 else '整'
    return s


# ============================================================================= the expected report figures for one look of the 首页
def pl(M, lo, hi):
    """利润表 of the days in (lo, hi]"""
    inr = lambda d: lo < d <= hi
    item = lambda code_: sum(z['plv'] for z in M.zj if z['plc'] == code_ and inr(z['date_u']))
    p = {
        'rev': sum(x['net'] for x in M.xs if x['ok'] and inr(x['date_u'])),
        'cs': -sum(s['dv'] for s in M.ls if s['tc'] in (3, 4) and inr(s['date'])),
        'ls': -sum(s['dv'] for s in M.ls if s['tc'] >= 5 and inr(s['date'])),
        'adj': sum(c['net'] for c in M.cg if c['own'] and not c['mv'] and inr(c['date_u'])),
        'dgi': sum(o['incn'] for o in M.dg if inr(o['d_u'])),
        'tax': item(4), 'sell': item(1), 'admin': item(2), 'fin': item(3), 'oi': -item(5), 'noi': -item(6),
        'bad': sum(w['d_pl'] for w in M.wt if inr(w['date_u'])),
        'it': item(8),
    }
    p['cogs'] = p['cs'] + p['ls'] + p['adj']
    p['gp'] = p['rev'] - p['cogs']
    p['gpr'] = '' if abs(p['rev']) < 0.005 else p['gp'] / p['rev']
    p['op'] = p['gp'] + p['dgi'] - p['tax'] - p['sell'] - p['admin'] - p['fin'] + p['oi']
    p['noe'] = item(7) + p['bad']
    p['tp'] = p['op'] + p['noi'] - p['noe']
    p['np'] = p['tp'] - p['it']
    return p


def nz(*vals):
    return any(abs(v) > 0.005 for v in vals)


def aging(open_, term, bill_at, credits, stop, o_):
    """overdue at 0 / 30 / 60 / 90 days: what was due by then minus everything received (or offset)"""
    out = {}
    for t in (0, 30, 60, 90):
        out[t] = xr(max(0, (open_ if o_ + term <= stop - t else 0) + bill_at(stop - t - term) - credits))
    return out


def view(M, look):
    label, b4, d4, stk, stg = look
    stop = ser(d4) if d4 else M.asof
    yr = day(stop).year
    start = ser(b4) if b4 else max(ser(D(yr, 1, 1)), M.open)
    qq, o_ = start - 1, M.open - 1
    V = dict(label=label, start=start, stop=stop, qq=qq, o_=o_, qqc=max(qq, o_), y0=max(ser(D(yr, 1, 1)) - 1, o_), yr=yr)
    V['mb'] = {m: min(max(ser(eom(yr, m)), o_), stop) for m in range(1, 13)}
    y0 = V['y0']
    inp = lambda d: qq < d <= stop
    # ---- 利润表
    V['pl'] = [pl(M, V['qqc'], stop), pl(M, y0, stop)] + [pl(M, y0 if m == 1 else V['mb'][m - 1], V['mb'][m]) for m in range(1, 13)]
    V['np_e'], V['np_y'] = pl(M, o_, stop)['np'], pl(M, o_, y0)['np']
    # ---- 往来底稿
    wd = []
    for pt, lst, okey in ((1, M.kh, 'wl0'), (2, M.gy, 'wl0'), (3, M.ot, 'open')):
        for j, p in enumerate(lst, 1):
            op = p[okey]
            q = dict(pt=pt, j=j, name=tx(p['name']), open=op, b0=M.wl_bal(pt, j, qq, op), b1=M.wl_bal(pt, j, stop, op), by=M.wl_bal(pt, j, y0, op),
                     up=sum(z['wl'] for z in M.zj if z['pt'] == pt and z['pi'] == j and z['wl'] > 0 and inp(z['date_u'])),
                     dn=-sum(z['wl'] for z in M.zj if z['pt'] == pt and z['pi'] == j and z['wl'] < 0 and inp(z['date_u'])),
                     adj=sum(w['d_wl'] for w in M.wt if w['pt'] == pt and w['pi'] == j and inp(w['date_u'])))
            q['act'] = 1 if (q['name'] and nz(q['b0'], q['up'], q['dn'], q['adj'], q['b1'])) else 0
            wd.append(q)
    V['wd'] = wd
    wdk = {(q['pt'], q['j']): q for q in wd}
    # ---- 代购底稿
    dd, prev = [], {}
    pool1 = {p['i']: M.pool(p['i'], stop) for p in M.kh}
    for o in M.dg:
        ok = o['ok']
        q = dict(i=o['i'], ok=ok, no=tx(o.get('no')) if ok else '', cus=o['cus_i'] if ok else 0, party=tx(o.get('cus')) if ok else '',
                 date=o['date_u'] if ok else 0, content=tx(o.get('content')) if ok else '', mode=tx(o['mode_v']) if ok else '',
                 need=o['need_u'] if ok else 0, d_u=o['d_u'] if ok else 0, cancel=1 if (ok and o['st'] == '取消') else 0,
                 incf=o['incf'], incn=o['incn'])
        q['c0'] = M.order_cost(o['i'], qq) if ok else 0
        q['c1'] = M.order_cost(o['i'], stop) if ok else 0
        q['i0'] = q['incf'] if 0 < q['d_u'] <= qq else 0
        q['i1'] = q['incf'] if 0 < q['d_u'] <= stop else 0
        q['ch0'], q['ch1'] = xr(q['c0'] + q['i0']), xr(q['c1'] + q['i1'])
        pv = prev.get(q['cus'], 0) if ok else 0
        q['paid1'] = 0 if (not ok or q['ch1'] <= 0) else xr(max(0, min(q['ch1'], pool1[q['cus']] - pv)))
        q['due1'] = xr(q['ch1'] - q['paid1'])
        if ok:
            prev[q['cus']] = pv + q['ch1']
        deliv = 0 < q['d_u'] <= stop
        q['state'] = '' if not ok else '已取消' if q['cancel'] else ('已交付' + ('，待客户补款' if q['due1'] > 0.005 else '')) if deliv else (
            '采购中' if abs(q['c1']) > 0.005 else '还没采购')
        q['open'] = 1 if (ok and not q['cancel'] and (q['d_u'] == 0 or q['d_u'] > stop)) else 0
        q['act'] = 1 if (ok and q['date'] <= stop and (abs(q['ch1'] - q['ch0']) > 0.005 or abs(q['due1']) > 0.005
                                                        or (not q['cancel'] and (q['d_u'] == 0 or q['d_u'] > qq)))) else 0
        dd.append(q)
    V['dd'] = dd
    # ---- 客户底稿
    kd = []
    for p in M.kh:
        i = p['i']
        b_s, c_s, a_s = M.ar(i, stop)
        b_q, c_q, a_q = M.ar(i, qq)
        q = dict(i=i, name=p['name'], contact=p['contact'], b0=M.ar_bal(i, qq), b1=M.ar_bal(i, stop), by=M.ar_bal(i, y0),
                 sale=xr(b_s - b_q), rcv=xr(c_s - c_q), adjp=xr(a_s - a_q))
        u = aging(p['open'], p['term_u'], lambda d: M.ar(i, d)[0], c_s - a_s, stop, o_)
        q.update(u0=u[0], u30=u[30], u60=u[60], u90=u[90], nd=xr(max(0, q['b1'] - u[0])))
        q['last'] = max([z['date_u'] for z in M.zj if z['cus_i'] == i and z['cls'] == 1 and z['date_u'] <= stop] or [0])
        q.update(dgb0=M.dg_bal(i, qq), dgb1=M.dg_bal(i, stop), dgby=M.dg_bal(i, y0),
                 dgin=sum(z['dgk'] for z in M.zj if z['cus_i'] == i and z['dgk'] > 0 and inp(z['date_u'])),
                 dgout=-sum(z['dgk'] for z in M.zj if z['cus_i'] == i and z['dgk'] < 0 and inp(z['date_u'])),
                 dgbuy=sum(c['amt_u'] for c in M.cg if c['dcus'] == i and c['ok'] and inp(c['date_u'])),
                 dginc=sum(o['incf'] for o in M.dg if o['cus_i'] == i and inp(o['d_u'])),
                 dgincn=sum(o['incn'] for o in M.dg if o['cus_i'] == i and inp(o['d_u'])),
                 dgadj=sum(w['d_dg'] for w in M.wt if w['pt'] == 1 and w['pi'] == i and inp(w['date_u'])),
                 dgopen=sum(1 for o in dd if o['cus'] == i and o['ok'] and o['date'] <= stop and o['open']))
        q['ninv0'] = xr(p['inv0'] + M.need_kh(i, qq) - M.inv_of(1, i, qq))
        q['needp'] = xr(M.need_kh(i, stop) - M.need_kh(i, qq))
        q['invd'] = xr(M.inv_of(1, i, stop) - M.inv_of(1, i, qq))
        q['ninv1'] = xr(q['ninv0'] + q['needp'] - q['invd'])
        q['rev'] = sum(x['net'] for x in M.xs if x['cus_i'] == i and x['ok'] and inp(x['date_u']))
        q['cogs'] = sum(-s['dv'] for s in M.ls if s['src'] == 2 and s['pi'] == i and inp(s['date']))
        q['gp'] = xr(q['rev'] - q['cogs'])
        q['wl1'] = wdk[(1, i)]['b1']
        q['act'] = 1 if (q['name'] and nz(q['b0'], q['sale'], q['rcv'], q['adjp'], q['b1'])) else 0
        q['act_m'] = 1 if (q['name'] and nz(q['rev'], q['cogs'])) else 0
        q['act_i'] = 1 if (q['name'] and nz(q['ninv0'], q['needp'], q['invd'], q['ninv1'])) else 0
        q['act_dg'] = 1 if (q['name'] and (nz(q['dgb0'], q['dgin'], q['dgout'], q['dgbuy'], q['dginc'], q['dgadj'], q['dgb1'])
                                           or q['dgopen'] > 0)) else 0
        q['any'] = 1 if (q['act'] or q['act_dg'] or wdk[(1, i)]['act']) else 0
        kd.append(q)
    V['kd'] = kd
    # ---- 供应商底稿
    gd = []
    for p in M.gy:
        i = p['i']
        b_s, c_s, a_s = M.ap(i, stop)
        b_q, c_q, a_q = M.ap(i, qq)
        q = dict(i=i, name=p['name'], contact=p['contact'], b0=M.ap_bal(i, qq), b1=M.ap_bal(i, stop), by=M.ap_bal(i, y0),
                 pown=sum(c['amt_u'] for c in M.cg if c['sup_i'] == i and c['own'] and inp(c['date_u'])),
                 pdg=sum(c['amt_u'] for c in M.cg if c['sup_i'] == i and c['ok'] and c['dg_i'] > 0 and inp(c['date_u'])),
                 pay=xr(c_s - c_q), adjp=xr(a_s - a_q))
        u = aging(p['open'], p['term_u'], lambda d: M.ap(i, d)[0], c_s - a_s, stop, o_)
        q.update(u0=u[0], u30=u[30], u60=u[60], u90=u[90], nd=xr(max(0, q['b1'] - u[0])))
        q['last'] = max([z['date_u'] for z in M.zj if z['sup_i'] == i and z['cls'] == 2 and z['date_u'] <= stop] or [0])
        q['ninv0'] = xr(p['inv0'] + M.need_gy(i, qq) - M.inv_of(2, i, qq))
        q['needp'] = xr(M.need_gy(i, stop) - M.need_gy(i, qq))
        q['invd'] = xr(M.inv_of(2, i, stop) - M.inv_of(2, i, qq))
        q['ninv1'] = xr(q['ninv0'] + q['needp'] - q['invd'])
        q['wl1'] = wdk[(2, i)]['b1']
        q['act'] = 1 if (q['name'] and nz(q['b0'], q['pown'], q['pdg'], q['pay'], q['adjp'], q['b1'])) else 0
        q['act_i'] = 1 if (q['name'] and nz(q['ninv0'], q['needp'], q['invd'], q['ninv1'])) else 0
        q['any'] = 1 if (q['act'] or wdk[(2, i)]['act']) else 0
        gd.append(q)
    V['gd'] = gd
    # ---- 商品底稿
    sd = []
    for p in M.sp:
        i = p['i']
        mine = [s for s in M.ls if s['kk'] == i]
        per_ = [s for s in mine if inp(s['date'])]
        q = dict(i=i, model=tx(p['model']), name=p['name'], unit=p['unit'],
                 qs=xr(p['q0'] + sum(s['dq'] for s in mine if s['date'] <= qq), 4), vs=xr(p['v0'] + sum(s['dv'] for s in mine if s['date'] <= qq)),
                 bq=xr(sum(s['dq'] for s in per_ if s['tc'] <= 2), 4), bv=xr(sum(s['dv'] for s in per_ if s['tc'] <= 2)),
                 sq=-xr(sum(s['dq'] for s in per_ if s['tc'] in (3, 4)), 4), sv=-xr(sum(s['dv'] for s in per_ if s['tc'] in (3, 4))),
                 oq=xr(sum(s['dq'] for s in per_ if s['tc'] >= 5), 4), ov=xr(sum(s['dv'] for s in per_ if s['tc'] >= 5)))
        q['qe'] = xr(q['qs'] + q['bq'] - q['sq'] + q['oq'], 4)
        q['ve'] = xr(q['vs'] + q['bv'] - q['sv'] + q['ov'])
        q['avg'] = q['ve'] / q['qe'] if q['qe'] > LOW else ''
        q['rev'] = sum(x['net'] for x in M.xs if x['prod_i'] == i and x['ok'] and inp(x['date_u']))
        q['gp'] = xr(q['rev'] - q['sv'])
        big = lambda v, t=0.005: abs(v) > t
        q['act'] = 1 if (q['model'] and (big(q['qs'], LOW) or big(q['vs']) or big(q['bq'], LOW) or big(q['bv']) or big(q['sq'], LOW)
                                         or big(q['sv']) or big(q['oq'], LOW) or big(q['ov']) or big(q['qe'], LOW) or big(q['ve']))) else 0
        q['act_m'] = 1 if (q['model'] and (big(q['rev']) or big(q['sv']) or big(q['sq'], LOW))) else 0
        sd.append(q)
    V['sd'] = sd
    # ---- 资产负债表
    V['bs'] = {'e': bs(M, V, stop, 'b1', 'dgb1', V['np_e']), 'y': bs(M, V, y0, 'by', 'dgby', V['np_y'])}
    # ---- 两张对账单
    V['st_kh'] = statement(M, V, 'kh', stk)
    V['st_gy'] = statement(M, V, 'gy', stg)
    return V


def bs(M, V, d, bk, dk, np_):
    kb, gb = [q[bk] for q in V['kd']], [q[bk] for q in V['gd']]
    db, wb_ = [q[dk] for q in V['kd']], [q[bk] for q in V['wd']]
    pos = lambda lst: sum(v for v in lst if v > 0)
    neg = lambda lst: -sum(v for v in lst if v < 0)
    upto = lambda x: x <= d
    b = {
        'cash': xr(sum(a['open'] for a in M.acc) + sum(z['net'] for z in M.zj if upto(z['date_u']))
                   - sum(z['net'] for z in M.zj if z['peer_i'] > 0 and upto(z['date_u']))),
        'ar': pos(kb), 'pre': neg(gb), 'dgr': neg(db), 'orec': pos(wb_),
        'dc': xr(-sum(z['net'] for z in M.zj if z['ok'] and z['cls'] == 0 and upto(z['date_u']))),
        'inv': xr(sum(p['v0'] for p in M.sp) + sum(s['dv'] for s in M.ls if upto(s['date']))),
        'ap': pos(gb), 'adv': neg(kb), 'dgp': pos(db), 'opay': neg(wb_),
        'tax': xr(M.tax0 + sum(x['tax'] for x in M.xs if x['ok'] and upto(x['date_u'])) - sum(c['tax'] for c in M.cg if c['ok'] and upto(c['date_u']))
                  + sum(o['inct'] for o in M.dg if 0 < o['d_u'] <= d) + sum(z['net'] for z in M.zj if z['cls'] == 9 and upto(z['date_u']))),
        'loan': xr(M.loan0 + sum(z['net'] for z in M.zj if z['cls'] == 5 and upto(z['date_u']))),
        'cap': xr(M.cap0 + sum(z['net'] for z in M.zj if z['cls'] == 6 and upto(z['date_u']))),
        'ret0': xr(sum(a['open'] for a in M.acc) + sum(p['open'] for p in M.kh) - sum(p['dg0'] for p in M.kh) + sum(q['open'] for q in V['wd'])
                   - sum(p['open'] for p in M.gy) + sum(p['v0'] for p in M.sp) - M.tax0 - M.loan0 - M.cap0),
        'ret1': np_,
    }
    b['ta'] = b['cash'] + b['ar'] + b['pre'] + b['dgr'] + b['orec'] + b['dc'] + b['inv']
    b['tl'] = b['ap'] + b['adv'] + b['dgp'] + b['opay'] + b['tax'] + b['loan']
    b['ret'] = b['ret0'] + b['ret1']
    b['te'] = b['cap'] + b['ret']
    b['tle'] = b['tl'] + b['te']
    b['chk'] = xr(b['ta'] - b['tl'] - b['te'])
    return b


# ============================================================================= 对账单
def statement(M, V, kind, sel_look):
    """the expected statement: names of the head and every row of the grid (dict column letter → value)"""
    name, e3, g3 = sel_look
    kh = kind == 'kh'
    who = '客户' if kh else '供应商'
    plist = M.kh if kh else M.gy
    base = V['kd'] if kh else V['gd']
    caps = stmt108.CAPS[kind]
    typed = tx(name)
    if typed == '':
        sel = next((q['i'] for q in base if q['any']), 0)
    else:
        sel = first_pos([p['name'] for p in plist], typed)
    d0 = ser(e3) if e3 else V['start']
    d1 = ser(g3) if g3 else V['stop']
    lo, hi = d0 * SKM - 1, d1 * SKM + SKM - 1
    S = dict(sel=sel, d0=d0, d1=d1, typed=typed)
    inr = lambda k: lo < k <= hi
    before = lambda d: d < d0
    inper = lambda d: d0 <= d <= d1
    pt = 1 if kh else 2
    acct = lambda z: M.acc_names[max(1, z['acct_i']) - 1] + ('，' + tx(z.get('note')) if tx(z.get('note')) else '')
    pos = lambda v: v if v > 0 else ''
    neg = lambda v: -v if v < 0 else ''
    it = lambda key, **kw: dict(dict(no='', desc='', name='', qty='', price='', plus='', minus='', note=''), key=key, **kw)
    wts = lambda flag, fld: [it(w['wkey'], desc=tx(w.get('typ')), name=tx(w.get('note')), plus=pos(w[fld]), minus=neg(w[fld]))
                             for w in M.wt if w['pt'] == pt and w['pi'] == sel and w[flag] and inr(w['wkey'])]
    zjs = lambda zs: [z for z in M.zj if z['pt'] == pt and z['pi'] == sel and z['zs'] == zs and inr(z['zkey'])]
    wtsum = lambda fld, cond, sign=None: sum(w[fld] for w in M.wt if w['pt'] == pt and w['pi'] == sel and cond(w['date_u'])
                                             and (sign is None or (w[fld] > 0 if sign > 0 else w[fld] < 0)))
    secs = []
    if sel:
        p = plist[sel - 1]
        # 往来款 (both kinds)
        wl_items = wts('f_wl', 'd_wl') + [it(z['zkey'], desc=tx(z['cat_v']), name=tx(z.get('memo')), plus=pos(z['wl']), minus=neg(z['wl']),
                                               note=acct(z)) for z in zjs(3)]
        zwl = lambda cond, sign=None: sum(z['wl'] for z in M.zj if z['pt'] == pt and z['pi'] == sel and cond(z['date_u'])
                                          and (sign is None or (z['wl'] > 0 if sign > 0 else z['wl'] < 0)))
        wl_sec = dict(title='往来款', sub=('借款、押金等' if kh else '押金、借款等', '正数＝对方欠我们'),
                      heads=('', '摘要', '说明', '增加', '减少', '往来款余额'), items=wl_items,
                      open=xr(p['wl0'] + zwl(before) + wtsum('d_wl', before)),
                      plus=xr(zwl(inper, 1) + wtsum('d_wl', inper, 1)), minus=xr(-zwl(inper, -1) - wtsum('d_wl', inper, -1)))
        if kh:
            items = []
            for x in M.xs:
                if x['cus_i'] == sel and inr(x['skey']):
                    md = tx(x.get('model'))
                    items.append(it(x['skey'], no=tx(x.get('no')), desc=md or '折让／其他', name=tx(x.get('note')) if md == '' else tx(x['name_v']),
                                    qty=blank(x.get('qty')), price=blank(x['price_v']), plus=x['amt_u'], note='' if md == '' else tx(x.get('note'))))
            items += wts('f_ar', 'd_ar')
            items += [it(z['zkey'], desc='退款' if z['recv'] < 0 else '收款', name=tx(z.get('memo')), minus=z['recv'], note=acct(z)) for z in zjs(1)]
            xsum = lambda cond: sum(x['amt_u'] for x in M.xs if x['cus_i'] == sel and x['ok'] and cond(x['date_u']))
            zrec = lambda cond: sum(z['recv'] for z in M.zj if z['cus_i'] == sel and cond(z['date_u']))
            secs.append(dict(title='货款', sub=('销售和收款', ''), heads=('单号', '型号／摘要', '品名／说明', '销售金额', '收款金额', '未收余额'),
                             items=items,
                             open=xr(p['open'] + xsum(before) - zrec(before) + wtsum('d_ar', before)),
                             plus=xr(xsum(inper) + wtsum('d_ar', inper, 1)), minus=xr(zrec(inper) - wtsum('d_ar', inper, -1))))
            items = []
            for c in M.cg:
                if c['dcus'] == sel and inr(c['dkey']):
                    items.append(it(c['dkey'], no=tx(c.get('dg')), desc=tx(c.get('model')), name=tx(c['name_v']), qty=blank(c.get('qty')),
                                    price=blank(c.get('price')), minus=c['amt_u'], note=tx(c.get('note'))))
            for o in M.dg:
                if o['cus_i'] == sel and inr(o['ikey']):
                    items.append(it(o['ikey'], no=tx(o.get('no')), desc='代购差价' if o['mc'] == 2 else '代购服务费', name=tx(o.get('content')),
                                    minus=o['incf'], note=tx(o.get('note'))))
            items += wts('f_dg', 'd_dg')
            items += [it(z['zkey'], desc='退代购余款' if z['dgk'] < 0 else '收代购款', name=tx(z.get('memo')), plus=pos(z['dgk']),
                         minus=neg(z['dgk']), note=acct(z)) for z in zjs(2)]
            zdg = lambda cond, sign=None: sum(z['dgk'] for z in M.zj if z['cus_i'] == sel and cond(z['date_u'])
                                              and (sign is None or (z['dgk'] > 0 if sign > 0 else z['dgk'] < 0)))
            buy = lambda cond: sum(c['amt_u'] for c in M.cg if c['dcus'] == sel and c['ok'] and cond(c['date_u']))
            inc = lambda cond: sum(o['incf'] for o in M.dg if o['cus_i'] == sel and o['d_u'] > 0 and cond(o['d_u']))
            secs.append(dict(title='代购', sub=('代购款和替你买的东西', '正数＝钱还在我们这里'),
                             heads=('代购单号', '型号／摘要', '品名／内容', '收代购款', '代购支出', '代购余款'), items=items,
                             open=xr(p['dg0'] + zdg(before) + wtsum('d_dg', before) - buy(before) - inc(before)),
                             plus=xr(zdg(inper, 1) + wtsum('d_dg', inper, 1)),
                             minus=xr(buy(inper) + inc(inper) - zdg(inper, -1) - wtsum('d_dg', inper, -1))))
            secs.append(wl_sec)
        else:
            items = []
            for c in M.cg:
                if c['sup_i'] == sel and inr(c['skey']):
                    md, dg, nt = tx(c.get('model')), tx(c.get('dg')), tx(c.get('note'))
                    note = ('' if md == '' else nt) if dg == '' else '代购：' + dg + ('，' + nt if nt else '')
                    items.append(it(c['skey'], no=tx(c.get('no')), desc=md or '折让／返利', name=nt if md == '' else tx(c['name_v']),
                                    qty=blank(c.get('qty')), price=blank(c.get('price')), plus=c['amt_u'], note=note))
            items += wts('f_ap', 'd_ap')
            items += [it(z['zkey'], desc='退款' if z['paid'] < 0 else '付款', name=tx(z.get('memo')), minus=z['paid'], note=acct(z)) for z in zjs(1)]
            csum = lambda cond: sum(c['amt_u'] for c in M.cg if c['sup_i'] == sel and c['ok'] and cond(c['date_u']))
            zpay = lambda cond: sum(z['paid'] for z in M.zj if z['sup_i'] == sel and cond(z['date_u']))
            secs.append(dict(title='货款', sub=('采购和付款，含代购采购', ''),
                             heads=('单号', '型号／摘要', '品名／说明', '采购金额', '付款金额', '未付余额'), items=items,
                             open=xr(p['open'] + csum(before) - zpay(before) + wtsum('d_ap', before)),
                             plus=xr(csum(inper) + wtsum('d_ap', inper, 1)), minus=xr(zpay(inper) - wtsum('d_ap', inper, -1))))
            secs.append(wl_sec)
    else:
        blank_sec = dict(title='', sub=('', ''), heads=('',) * 6, items=[], open=0, plus=0, minus=0)
        secs = [dict(blank_sec) for _ in caps]
    for sec, cap in zip(secs, caps):
        sec['items'].sort(key=lambda x: x['key'])
        sec['n'] = len(sec['items'])
        sec['nn'] = min(sec['n'], cap)
        sec['close'] = xr(sec['open'] + sec['plus'] - sec['minus'])
    for k, sec in enumerate(secs):
        force = k == 0 and all(not (s2['n'] > 0 or abs(s2['open']) > 0.005 or abs(s2['close']) > 0.005) for s2 in secs[1:])
        sec['sh'] = 1 if (sel > 0 and (sec['n'] > 0 or abs(sec['open']) > 0.005 or abs(sec['close']) > 0.005 or force)) else 0
    S['secs'] = secs
    S['over'] = sum(1 for sec, cap in zip(secs, caps) if sec['n'] > cap)
    # ---- the grid
    rows = []
    E = lambda **kw: dict(dict.fromkeys('ABCDEFGHIJK', ''), **kw)
    rank = 0
    for sec in secs:
        if not sec['sh']:
            continue
        rank += 1
        h = sec['heads']
        rows.append(E(B='一二三'[rank - 1] + '、' + sec['title'], D=sec['sub'][0], E=sec['sub'][1]))
        rows.append(E(A='序号', B='日期', C=h[0], D=h[1], E=h[2], F='数量', G='单价', H=h[3], I=h[4], J=h[5], K='备注'))
        rows.append(E(B='上期结转', D=f'（{cdate(d0)} 以前）', J=sec['open']))
        bal = sec['open']
        for j, x in enumerate(sec['items'][:sec['nn']], 1):
            bal = xr(bal + N(x['plus']) - N(x['minus']))
            rows.append(E(A=j, B=day(x['key'] // SKM), C=x['no'], D=x['desc'], E=x['name'], F=x['qty'], G=x['price'], H=x['plus'], I=x['minus'],
                          J=bal, K=x['note']))
        rows.append(E(B='本期合计', H=sec['plus'], I=sec['minus'], J=sec['close']))
        rows.append(E())
    rows.append(E(B=f'{who}签章：', H='本公司签章：'))
    rows.append(E(B='日期：', H='日期：'))
    S['rows'] = rows
    # ---- the head
    if sel == 0:
        S['a4'] = (f'（还没有{who}的往来：先在录入本记{"销售、代购、收款" if kh else "采购、付款"}）' if typed == '' else f'✘ 选的{who}不在【{who}】表')
    elif d0 > d1:
        S['a4'] = '✘ 起始日比截止日晚'
    elif S['over']:
        S['a4'] = '⚠ 这段期间笔数太多，有一块只列了前面的（本期合计、余额是对的）：把期间缩短，分几张打'
    else:
        S['a4'] = f'（{who}空着：先显示有往来的第一个{who}，在 B3 下拉选别的）' if typed == '' else ''
    nm = plist[sel - 1]['name'] if sel else ''
    inm = plist[sel - 1]['nm_u'] if sel else ''
    S['a6'] = f'{who}：{nm}' + (f'（{inm}）' if (inm and inm != nm) else '')
    S['g6'] = f'对账期间：{cdate(d0)} 至 {cdate(d1)}'
    side = 1 if kh else 2
    need = (lambda d: M.need_kh(sel, d)) if kh else (lambda d: M.need_gy(sel, d))
    if sel:
        p = plist[sel - 1]
        ni0 = xr(p['inv0'] + need(d0 - 1) - M.inv_of(side, sel, d0 - 1))
        nip = xr(need(d1) - need(d0 - 1))
        nid = xr(M.inv_of(side, sel, d1) - M.inv_of(side, sel, d0 - 1))
        want = p['need_u'] if kh else (0 if p['need_u'] == '无票' else 1)
    else:
        ni0 = nip = nid = want = 0
    ni1 = xr(ni0 + nip - nid)
    v1, v2 = ('开票', '开') if kh else ('收票', '收')
    if not sel:
        S['a9'] = ''
    elif want == 0 and nip == 0 and nid == 0 and abs(ni1) < 0.005:
        S['a9'] = f'发票：这个{who}不要发票'
    else:
        tail = f' 还没{v1} {money(ni1)}' if ni1 >= 0.005 else f' 多{v2}了 {money(-ni1)}' if ni1 <= -0.005 else f' 票已{v2}齐'
        S['a9'] = f'发票：本期要{v1}的{"销售和代购" if kh else "采购"} {money(nip)}，本期已{v1} {money(nid)}；截至 {cdate(d1)}{tail}'
    c = [sec['close'] for sec in secs]
    if kh:
        net = xr(c[0] - c[1] + c[2])
        S['box'] = {'A': c[0], 'D': c[1], 'E': c[2], 'G': net, 'I': ('（我们欠对方）' if net < 0 else '') + cn_upper(net)}
    else:
        S['box'] = {'A': secs[0]['open'], 'D': secs[0]['plus'], 'E': secs[0]['minus'], 'G': c[0], 'I': ('（预付）' if c[0] < 0 else '') + cn_upper(c[0])}
    return S


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    tip = lambda what, got, want: ck.eq(f'{what} 提示', got, want)
    ck.eq('基础资料 设置提示', B.v(JC, 'A21'), '')
    for k, a in enumerate(M.acc):
        ck.eq(f'账户余额 {a["name"]}', B.v(JC, ACCc['bal'], ACC0 + k), a['bal'])
        tip(f'账户 {a["name"]}', B.v(JC, ACCc['tip'], ACC0 + k), a['tip'])
    ck.eq('账户 空行', B.v(JC, ACCc['bal'], ACC0 + len(M.acc)), '')
    for k, o in enumerate(M.ot):
        ck.eq(f'其他单位往来 {o["name"]}', B.v(JC, OTc['bal'], OT0 + k), o['bal'])
        tip(f'其他单位 {o["name"]}', B.v(JC, OTc['tip'], OT0 + k), o['tip'])
    for k, c in enumerate(M.cats):
        tip(f'收支类别 {c["name"]}', B.v(JC, CATc['tip'], CAT0 + k), '')
    for p in M.sp:
        x = R0 + p['i'] - 1
        ck.eq(f'商品 {p["model"]} 当前库存', B.v(SP, SPc['stock'], x), p['stock'], tol=0.00006)
        ck.eq(f'商品 {p["model"]} 最近进价', B.v(SP, SPc['lastp'], x), p['lastp'], tol=0.00006)
        tip(f'商品 {p["model"]}', B.v(SP, SPc['tip'], x), p['tip'])
    for sh, C, lst, keys in ((KH, KHc, M.kh, ('bal', 'od', 'dg', 'wl', 'ninv')), (GY, GYc, M.gy, ('bal', 'od', 'wl', 'ninv'))):
        for p in lst:
            x = R0 + p['i'] - 1
            for k in keys:
                ck.eq(f'{sh} {p["name"]} {k}', B.v(sh, C[k], x), p[k])
            tip(f'{sh} {p["name"]}', B.v(sh, C['tip'], x), p['tip'])
        ck.eq(f'{sh} 空行', B.v(sh, C['bal'], R0 + len(lst)), '')
    for c in M.cg:
        x = R0 + c['i'] - 1
        what = f'采购 第{x}行'
        tip(what, B.v(CG, CGc['tip'], x), c['tip'])
        for k, want in (('name', c['name_v']), ('amt', c['amt_v']), ('kind', c['kind_v']), ('rate', c['rate_v']), ('cost', c['cost']),
                        ('tax', c['tax'])):
            ck.eq(f'{what} {k}', B.v(CG, CGc[k], x), want)
        ck.eq(f'{what} 成本单价', B.v(CG, CGc['uc'], x), c['uc'], tol=0.00006)
    for c in M.xs:
        x = R0 + c['i'] - 1
        what = f'销售 第{x}行'
        tip(what, B.v(XS, XSc['tip'], x), c['tip'])
        for k, want in (('name', c['name_v']), ('price', c['price_v']), ('amt', c['amt_v']), ('rate', c['rate_v']), ('net', c['net']),
                        ('tax', c['tax'])):
            ck.eq(f'{what} {k}', B.v(XS, XSc[k], x), want)
    for o in M.dg:
        x = R0 + o['i'] - 1
        what = f'代购单 第{x}行 {o.get("no")}'
        tip(what, B.v(DG, DGc['tip'], x), o['tip'])
        for k, want in (('mode', o['mode_v']), ('frate', o['frate_v']), ('rate', o['rate_v'])):
            ck.eq(f'{what} {k}', B.v(DG, DGc[k], x), want, tol=0.0000006)
        e = o['e'] or dict(cost='', inc='', chg='', paid='', due='', state='')
        for k in ('cost', 'inc', 'chg', 'paid', 'due', 'state'):
            ck.eq(f'{what} {k}', B.v(DG, DGc[k], x), e[k])
    for c in M.tz:
        x = R0 + c['i'] - 1
        what = f'库存调整 第{x}行'
        tip(what, B.v(TZ, TZc['tip'], x), c['tip'])
        ck.eq(f'{what} 品名', B.v(TZ, TZc['name'], x), M.sp[c['prod_i'] - 1]['name'] if c['prod_i'] else '')
        ck.eq(f'{what} 账面数量', B.v(TZ, TZc['book'], x), c['book'], tol=0.00006)
        ck.eq(f'{what} 盘盈盘亏', B.v(TZ, TZc['diff'], x), c['diff'], tol=0.00006)
    for z in M.zj:
        x = z['row']
        what = f'资金台帐 第{x}行 {z.get("memo")}'
        tip(what, B.v(ZJ, ZJc['tip'], x), z['tip'])
        ck.eq(f'{what} 余额', B.v(ZJ, ZJc['bal'], x), z['bal'])
        ck.eq(f'{what} 收支类别', B.v(ZJ, ZJc['cat'], x), z['cat_v'])
    for w in M.wt:
        tip(f'往来调整 第{R0 + w["i"] - 1}行', B.v(WT, WTc['tip'], R0 + w['i'] - 1), w['tip'])
    for sh, lst, plist in ((XX, M.xx, M.kh), (JX, M.jx, M.gy)):
        for i, v in enumerate(lst):
            x = R0 + i
            what = f'{sh} 第{x}行'
            tip(what, B.v(sh, FPc['tip'], x), v['tip'])
            ck.eq(f'{what} 计入', N(B.v(sh, FPc['use'], x)), v['use'])
            if not v['data']:
                continue
            ck.eq(f'{what} 对应单位', B.v(sh, FPc['party'], x), plist[v['party_i'] - 1]['name'] if v['party_i'] else '')
            ck.eq(f'{what} 开票日期', B.v(sh, FPc['date_u'], x), v['date_u'])
            for k in ('amt', 'tax', 'total'):
                ck.eq(f'{what} {k}', B.v(sh, FPc[k], x), v[k])
            ck.eq(f'{what} 税率', B.v(sh, FPc['rate'], x), v['rate_u'], tol=0.0006)
    # every list sheet: the rows typed wrong on purpose are the only red ones
    d = M.d
    for sh, C, key in ((CG, CGc, 'cg'), (XS, XSc, 'xs'), (DG, DGc, 'dg'), (TZ, TZc, 'tz'), (ZJ, ZJc, 'zj'), (WT, WTc, 'wt'), (XX, FPc, 'xx'),
                       (JX, FPc, 'jx')):
        for i, r in enumerate(d[key]):
            t = tx(B.v(sh, C['tip'], R0 + i))
            if r.get('hint'):
                ck.true(f'{sh} 第{R0 + i}行 提示应有「{r["hint"]}」，是「{t}」', r['hint'] in t)
            else:
                ck.true(f'{sh} 第{R0 + i}行 提示不该是红字：「{t}」', not red(t))
        got = sum(1 for r in B.data[sh] if r >= R0 and red(B.v(sh, C['tip'], r)))
        ck.eq(f'{sh} 红字行数', got, sum(1 for r in d[key] if red(r.get('hint'))))


# ============================================================================= compare: report book
def check_list(ck, B, sh, what, row0, items, cols, tols=None):
    """a listing: items = [dict], cols = {letter: key or function}; the row after the last item must be empty"""
    tols = tols or {}
    for n, q in enumerate(items):
        x = row0 + n
        for colx, key in cols.items():
            want = key(q, n) if callable(key) else q[key]
            ck.eq(f'{what} 第{x}行 {colx}', B.v(sh, colx, x), want, tol=tols.get(colx, 0.006))
    first = next(iter(cols))
    ck.eq(f'{what} 第{row0 + len(items)}行应该空着', B.v(sh, first, row0 + len(items)), '')


def check_statement(ck, B, sh, S, label, kind):
    what = f'{label} {sh}'
    ck.eq(f'{what} A4', B.v(sh, 'A4'), S['a4'])
    ck.eq(f'{what} A6', B.v(sh, 'A6'), S['a6'])
    ck.eq(f'{what} G6', B.v(sh, 'G6'), S['g6'])
    ck.eq(f'{what} A9', B.v(sh, 'A9'), S['a9'])
    for colx, want in S['box'].items():
        ck.eq(f'{what} {colx}8', B.v(sh, colx, 8), want)
    g = ROWS[f'st_{kind}_grid']
    x0 = g['line0']
    for n, row in enumerate(S['rows']):
        x = x0 + n
        for colx in 'ABCDEFGHIJK':
            ck.eq(f'{what} {colx}{x}', B.v(sh, colx, x), row[colx], tol=0.00006 if colx in 'FG' else 0.006)
    for x in range(x0 + len(S['rows']), min(g['end'], x0 + len(S['rows']) + 12) + 1):
        for colx in 'ABDHJ':
            ck.eq(f'{what} {colx}{x} 应该空着', B.v(sh, colx, x), '')


def check_view(M, V, B, ck, label):
    S_, E_ = day(V['start']), day(V['stop'])
    per_txt = f'{cdate(V["start"])} 至 {cdate(V["stop"])}'
    ck.eq(f'{label} 首页期间', B.v(HOME, 'E4'), '期间：' + per_txt)
    ck.eq(f'{label} 首页连上', tx(B.v(HOME, 'A3'))[:1], '✔')
    # ---- 利润表
    lr = ROWS['lr']
    for k, _ in PL:
        for j in range(14):
            want = V['pl'][j][k]
            if j >= 2 and D(V['yr'], j - 1, 1) > E_:
                want = ''
            ck.eq(f'{label} 利润表 {k} 第{j + 1}栏', B.v(LR, CL(2 + j), lr[k]), want, tol=0.0006 if k == 'gpr' else 0.006)
    # ---- 资产负债表
    zc = ROWS['zc']
    for col_, side in (('B', 'e'), ('C', 'y')):
        for k, _ in ZC_LINES:
            if k != 'h':
                ck.eq(f'{label} 资产负债表 {k} {col_}', B.v(ZC, col_, zc[k]), V['bs'][side][k])
        ck.eq(f'{label} 资产负债表 核对是 0 {col_}', B.v(ZC, col_, zc['chk']), 0)
    # ---- 进销存
    L = ROWS['jxc']
    act = [q for q in V['sd'] if q['act']]
    cols = {L['cols'][k]: k for k in ('model', 'name', 'unit', 'qs', 'vs', 'bq', 'bv', 'sq', 'sv', 'oq', 'ov', 'qe', 've', 'avg')}
    tols = {L['cols'][k]: 0.00006 for k in ('qs', 'bq', 'sq', 'oq', 'qe', 'avg')}
    check_list(ck, B, JXC, f'{label} 进销存', L['list0'], act, dict({'A': lambda q, n: n + 1}, **cols), tols)
    for colx, key in (('F', 'vs'), ('H', 'bv'), ('J', 'sv'), ('L', 'ov'), ('N', 've')):
        ck.eq(f'{label} 进销存 合计 {key}', B.v(JXC, colx, 6), sum(q[key] for q in V['sd']))
    ck.eq(f'{label} 进销存 说明', B.v(JXC, 'A4'), f'共 {len(act)} 个型号；期末库存成本 {money(sum(q["ve"] for q in V["sd"]))}')
    # ---- 库存流水 (all movements, whatever the 首页 dates)
    x0 = ROWS['ls_first']
    for n, s in enumerate(M.ls):
        x = x0 + n
        p = M.sp[s['kk'] - 1]
        r = s['row']
        if s['src'] == 1:
            party, no = M.gy_names[s['pi'] - 1], tx(r.get('no'))
        elif s['src'] == 2:
            party, no = M.kh_names[s['pi'] - 1], tx(r.get('no'))
        else:
            party, no = tx(r.get('typ')) + ('：' + tx(r.get('note')) if tx(r.get('note')) else ''), ''
        if s['dq'] < 0 and s['qa'] < -LOW:
            tip = f'负库存：出库前只有 {s["qb"]:.3f}'.rstrip('0').rstrip('.') if '.' in f'{s["qb"]:.3f}' else f'负库存：出库前只有 {s["qb"]:.0f}'
            tip += '（成本按参考成本）' if s['fb'] else ''
        else:
            tip = '注意：出库前没有库存，成本按参考成本算' if s['fb'] else ''
        want = {'seq': n + 1, 'date': day(s['date']), 'typ': TC_NAMES[s['tc'] - 1], 'no': no, 'model': tx(p['model']), 'name': p['name'],
                'party': party, 'qin': s['dq'] if s['dq'] > 0 else '', 'qout': -s['dq'] if s['dq'] < 0 else '', 'amt': s['dv'],
                'price': '' if s['dq'] == 0 else abs(s['dv'] / s['dq']), 'qa': s['qa'], 'va': s['va'],
                'avg': s['va'] / s['qa'] if s['qa'] > LOW else '',
                'src': ('采购', '销售', '库存调整')[s['src'] - 1] + f'第{s["srow"] + R0 - 1}行', 'tip': tip}
        for k, w in want.items():
            ck.eq(f'{label} 库存流水 第{x}行 {k}', B.v(LS, LSv[k], x), w, tol=0.00006 if k in ('price', 'avg', 'qa', 'qin', 'qout') else 0.006)
    ck.eq(f'{label} 库存流水 第{x0 + len(M.ls)}行应该空着', B.v(LS, 'A', x0 + len(M.ls)), '')
    # ---- 销售毛利
    L = ROWS['ml']
    gpr = lambda q, n: '' if abs(q['rev']) < 0.005 else q['gp'] / q['rev']
    act = [q for q in V['sd'] if q['act_m']]
    check_list(ck, B, ML, f'{label} 销售毛利①', L['list0'], act,
               {'A': lambda q, n: n + 1, 'B': 'model', 'C': 'name', 'D': 'sq', 'E': 'rev', 'F': 'sv', 'G': 'gp', 'H': gpr}, {'H': 0.0006, 'D': 0.00006})
    rev_all = V['pl'][0]['rev'] if V['qq'] >= V['o_'] else sum(x['net'] for x in M.xs if x['ok'] and V['qq'] < x['date_u'] <= V['stop'])
    sv_all = sum(q['sv'] for q in V['sd'])
    ck.eq(f'{label} 销售毛利① 收入合计', B.v(ML, 'E', L['tot']), rev_all)
    ck.eq(f'{label} 销售毛利① 成本合计', B.v(ML, 'F', L['tot']), sv_all)
    ck.eq(f'{label} 销售毛利① 毛利合计', B.v(ML, 'G', L['tot']), rev_all - sv_all)
    ck.eq(f'{label} 销售毛利① 毛利率', B.v(ML, 'H', L['tot']), '' if abs(rev_all) < 0.005 else (rev_all - sv_all) / rev_all, tol=0.0006)
    ck.eq(f'{label} 销售毛利① 只记金额的', B.v(ML, 'E', L['only']), xr(rev_all - sum(q['rev'] for q in V['sd'])))
    kact = [q for q in V['kd'] if q['act_m']]
    gp_all = sum(q['gp'] for q in V['kd'])
    check_list(ck, B, ML, f'{label} 销售毛利②', L['list0'], kact,
               {'J': lambda q, n: n + 1, 'K': 'name', 'L': 'rev', 'M': 'cogs', 'N': 'gp', 'O': gpr,
                'P': lambda q, n: '' if abs(gp_all) < 0.005 else q['gp'] / gp_all}, {'O': 0.0006, 'P': 0.0006})
    ck.eq(f'{label} 销售毛利② 收入合计', B.v(ML, 'L', L['tot']), sum(q['rev'] for q in V['kd']))
    ck.eq(f'{label} 销售毛利② 成本合计', B.v(ML, 'M', L['tot']), sum(q['cogs'] for q in V['kd']))
    # ---- 代购汇总
    L = ROWS['dgh']
    kd = V['kd']
    ck.eq(f'{label} 代购汇总 说明', B.v(DGH, 'A4'),
          f'替客户保管的代购余款 {money(sum(q["dgb1"] for q in kd if q["dgb1"] > 0))}，客户要补的 {money(-sum(q["dgb1"] for q in kd if q["dgb1"] < 0))}'
          f'；本期代购收益（含税）{money(sum(q["dginc"] for q in kd))}，不含税 {money(sum(q["dgincn"] for q in kd))}')
    act = [q for q in kd if q['act_dg']][:DG_CAP]
    keys = {'C': 'dgb0', 'D': 'dgin', 'E': 'dgout', 'F': 'dgbuy', 'G': 'dginc', 'H': 'dgadj', 'I': 'dgb1', 'J': 'dgopen'}
    check_list(ck, B, DGH, f'{label} 代购汇总①', L['list1'], act, dict({'A': lambda q, n: n + 1, 'B': 'name'}, **keys))
    for colx, key in keys.items():
        ck.eq(f'{label} 代购汇总① 合计 {key}', B.v(DGH, colx, L['tot1']), sum(q[key] for q in kd))
    act = [q for q in V['dd'] if q['act']]
    check_list(ck, B, DGH, f'{label} 代购汇总②', L['list2'], act,
               {'A': lambda q, n: n + 1, 'B': 'no', 'C': lambda q, n: day(q['date']), 'D': 'party', 'E': 'content', 'F': 'mode', 'G': 'c1', 'H': 'i1',
                'I': 'ch1', 'J': 'paid1', 'K': 'due1', 'L': lambda q, n: day(q['d_u']) if q['d_u'] else '', 'M': 'state'})
    # ---- 往来款汇总
    L = ROWS['wlh']
    inp = lambda d: V['qq'] < d <= V['stop']
    for x, cls, h0 in ((L['loan'], 5, M.loan0), (L['cap'], 6, M.cap0)):
        zs = [z for z in M.zj if z['cls'] == cls]
        ck.eq(f'{label} 往来款汇总 第{x}行 期初', B.v(WLH, 'C', x), xr(h0 + sum(z['net'] for z in zs if z['date_u'] <= V['qq'])))
        ck.eq(f'{label} 往来款汇总 第{x}行 增加', B.v(WLH, 'D', x), sum(z['net'] for z in zs if z['net'] > 0 and inp(z['date_u'])))
        ck.eq(f'{label} 往来款汇总 第{x}行 减少', B.v(WLH, 'E', x), -sum(z['net'] for z in zs if z['net'] < 0 and inp(z['date_u'])))
        ck.eq(f'{label} 往来款汇总 第{x}行 期末', B.v(WLH, 'F', x), xr(h0 + sum(z['net'] for z in zs if z['date_u'] <= V['stop'])))
    wd = V['wd']
    ck.eq(f'{label} 往来款汇总 说明', B.v(WLH, 'A10'), f'其他应收（对方欠我们）{money(sum(q["b1"] for q in wd if q["b1"] > 0))}，'
                                                 f'其他应付（我们欠对方）{money(-sum(q["b1"] for q in wd if q["b1"] < 0))}')
    act = [q for q in wd if q['act']]
    check_list(ck, B, WLH, f'{label} 往来款汇总', L['list0'], act,
               {'A': lambda q, n: n + 1, 'B': lambda q, n: ('客户', '供应商', '其他往来单位')[q['pt'] - 1], 'C': 'name', 'D': 'b0', 'E': 'up', 'F': 'dn',
                'G': 'adj', 'H': 'b1', 'I': lambda q, n: '已结清' if abs(q['b1']) < 0.005 else '对方欠我们' if q['b1'] > 0 else '我们欠对方'})
    for colx, key in (('D', 'b0'), ('E', 'up'), ('F', 'dn'), ('G', 'adj'), ('H', 'b1')):
        ck.eq(f'{label} 往来款汇总 合计 {key}', B.v(WLH, colx, L['tot']), sum(q[key] for q in wd))
    # ---- 应收账款 / 应付账款
    for sh, kind, lst, who, od, owe in ((YS, 'kh', V['kd'], '客户', '逾期', '客户欠我们'), (YF, 'gy', V['gd'], '供应商', '到期没付', '我们欠供应商')):
        L = ROWS[f'party_{kind}']
        c = L['cols']
        act = [q for q in lst if q['act']]
        cols = {c['seq']: lambda q, n: n + 1}
        for k in c:
            if k in ('seq', 'b30', 'b60', 'b90', 'last'):
                continue
            cols[c[k]] = k
        cols[c['b30']] = lambda q, n: q['u0'] - q['u30']
        cols[c['b60']] = lambda q, n: q['u30'] - q['u60']
        cols[c['b90']] = lambda q, n: q['u60'] - q['u90']
        cols[c['last']] = lambda q, n: day(q['last']) if q['last'] else ''
        check_list(ck, B, sh, f'{label} {sh}', L['list0'], act, cols)
        for k in c:
            if k in ('seq', 'name', 'last', 'contact'):
                continue
            want = {'b30': sum(q['u0'] - q['u30'] for q in lst), 'b60': sum(q['u30'] - q['u60'] for q in lst),
                    'b90': sum(q['u60'] - q['u90'] for q in lst)}.get(k)
            ck.eq(f'{label} {sh} 合计 {k}', B.v(sh, c[k], 6), sum(q[k] for q in lst) if want is None else want)
        ck.eq(f'{label} {sh} 说明', B.v(sh, 'A4'), f'共 {len(act)} 个{who}；期末{owe} {money(sum(q["b1"] for q in lst if q["b1"] > 0))}'
                                                 f'，其中{od} {money(sum(q["u0"] for q in lst))}，{od} 30 天以上 {money(sum(q["u30"] for q in lst))}')
    # ---- 对账单
    check_statement(ck, B, DK, V['st_kh'], label, 'kh')
    check_statement(ck, B, DGS, V['st_gy'], label, 'gy')
    # ---- 资金汇总
    L = ROWS['zb']
    tot = dict.fromkeys('CDEFGH', 0)
    zb = []
    for jj, a in enumerate(M.acc, 1):
        mine = [z for z in M.zj if z['acct_i'] == jj]
        tome = [z for z in M.zj if z['peer_i'] == jj]
        q = {'A': a['name'], 'B': tx(a['type']),
             'C': xr(a['open'] + sum(z['net'] for z in mine if z['date_u'] <= V['qq']) - sum(z['net'] for z in tome if z['date_u'] <= V['qq'])),
             'D': sum(z['net'] for z in mine if z['peer_i'] == 0 and z['net'] > 0 and inp(z['date_u'])),
             'E': -sum(z['net'] for z in mine if z['peer_i'] == 0 and z['net'] < 0 and inp(z['date_u'])),
             'F': (sum(z['net'] for z in mine if z['peer_i'] > 0 and z['net'] > 0 and inp(z['date_u']))
                   - sum(z['net'] for z in tome if z['net'] < 0 and inp(z['date_u']))),
             'G': (-sum(z['net'] for z in mine if z['peer_i'] > 0 and z['net'] < 0 and inp(z['date_u']))
                   + sum(z['net'] for z in tome if z['net'] > 0 and inp(z['date_u']))),
             'I': tx(a['no'])}
        q['H'] = xr(q['C'] + q['D'] - q['E'] + q['F'] - q['G'])
        zb.append(q)
        for k in tot:
            tot[k] += q[k]
    check_list(ck, B, ZB, f'{label} 资金汇总①', L['a0'], zb, {k: k for k in 'ABCDEFGHI'})
    for k, v in tot.items():
        ck.eq(f'{label} 资金汇总① 合计 {k}', B.v(ZB, k, L['at']), v)
    cats = []
    for jj, c in enumerate(M.cats, 1):
        sel = [z for z in M.zj if z['cat_i'] == jj and z['ok'] and inp(z['date_u'])]
        if not sel:
            continue
        q = {'A': c['name'], 'B': c['type'], 'C': sum(z['net'] for z in sel if z['net'] > 0 and z['peer_i'] == 0),
             'D': -sum(z['net'] for z in sel if z['net'] < 0 and z['peer_i'] == 0), 'F': len(sel)}
        q['E'] = xr(q['C'] - q['D'])
        cats.append(q)
    check_list(ck, B, ZB, f'{label} 资金汇总②', L['cat0'], cats, {k: k for k in 'ABCDEF'})
    # ---- 发票汇总
    L = ROWS['fph']
    bad = sum(1 for v in M.xx + M.jx if v['use'] and v['party_i'] == 0 and inp(v['date_u']))
    ck.eq(f'{label} 发票汇总 A4', tx(B.v(FPH, 'A4'))[:1], '✘' if bad else '✔')
    tots = dict.fromkeys('BCDEFGHIJ', 0)
    for k in range(1, 8):
        x = L['r0'] + k - 1
        row = {}
        for lst, cs in ((M.xx, 'BCDE'), (M.jx, 'FGHI')):
            sel = [v for v in lst if v['rb'] == k and isnum(v['date_u']) and inp(v['date_u'])]
            row[cs[0]] = sum(1 for v in sel if v['first'])
            for cc, key in zip(cs[1:], ('amt', 'tax', 'total')):
                row[cc] = sum(v[key] for v in sel if v['use'])
        row['J'] = xr(row['D'] - row['H'])
        for cc, w in row.items():
            ck.eq(f'{label} 发票汇总① 第{x}行 {cc}', B.v(FPH, cc, x), w)
            tots[cc] += w
    for cc, w in tots.items():
        ck.eq(f'{label} 发票汇总① 合计 {cc}', B.v(FPH, cc, L['tot']), w)
    mt = dict.fromkeys('BCDEFGH', 0)
    for m in range(1, 13):
        x = L['m0'] + m - 1
        a, z_ = ser(D(V['yr'], m, 1)), ser(eom(V['yr'], m))
        inm = lambda v: isnum(v['date_u']) and a <= v['date_u'] <= z_
        row = {'B': sum(v['total'] for v in M.xx if v['use'] and inm(v)), 'C': sum(v['tax'] for v in M.xx if v['use'] and inm(v)),
               'D': sum(v['total'] for v in M.jx if v['use'] and inm(v)), 'E': sum(v['tax'] for v in M.jx if v['use'] and inm(v)),
               'G': sum(1 for v in M.xx if v['first'] and inm(v)), 'H': sum(1 for v in M.jx if v['first'] and inm(v))}
        row['F'] = xr(row['C'] - row['E'])
        ck.eq(f'{label} 发票汇总② {m}月', B.v(FPH, 'A', x), f'{V["yr"]}年{m}月')
        for cc, w in row.items():
            ck.eq(f'{label} 发票汇总② {m}月 {cc}', B.v(FPH, cc, x), w)
            mt[cc] += w
    for cc, w in mt.items():
        ck.eq(f'{label} 发票汇总② 全年 {cc}', B.v(FPH, cc, L['mt']), w)
    for sec, lst, verb in ((L['sec'][0], V['kd'], '开'), (L['sec'][1], V['gd'], '收')):
        act = [q for q in lst if q['act_i']]
        c0 = ci(sec['c0'])
        st = lambda q, n: (f'已{verb}齐' if abs(q['ninv1']) < 0.005 else f'还要{verb} {money(q["ninv1"])}' if q['ninv1'] > 0
                           else f'多{verb}了 {money(-q["ninv1"])}')
        check_list(ck, B, FPH, f'{label} 发票汇总 按单位{sec["c0"]}', sec['list0'], act,
                   {CL(c0): lambda q, n: n + 1, CL(c0 + 1): 'name', CL(c0 + 2): 'ninv0', CL(c0 + 3): 'needp', CL(c0 + 4): 'invd',
                    CL(c0 + 5): 'ninv1', CL(c0 + 6): st})
    # ---- 首页
    p0, be = V['pl'][0], V['bs']['e']
    xl = ROWS['home_left']
    left = [p0['rev'], p0['gp'], p0['dgi'], p0['tax'] + p0['sell'] + p0['admin'] + p0['fin'], p0['np'],
            sum(z['recv'] for z in M.zj if inp(z['date_u'])), sum(z['paid'] for z in M.zj if inp(z['date_u'])),
            sum(z['dgk'] for z in M.zj if inp(z['date_u']))]
    for k, w in enumerate(left):
        ck.eq(f'{label} 首页① 第{k + 1}项', B.v(HOME, 'B', xl + k), w)
    right = [be['ar'], be['adv'], sum(q['u0'] for q in V['kd']), be['ap'], be['pre'], be['dgp'], be['dgr'], be['orec'], be['opay'], be['inv'],
             be['cash'], 0]
    for k, w in enumerate(right):
        ck.eq(f'{label} 首页② 第{k + 1}项', B.v(HOME, 'G', ROWS['home_right'] + k), w)
    for j, q in enumerate(zb):
        x = ROWS['home_acc'] + j
        ck.eq(f'{label} 首页③ 账户 {q["A"]}', B.v(HOME, 'A', x), q['A'])
        ck.eq(f'{label} 首页③ 余额 {q["A"]}', B.v(HOME, 'B', x), q['H'])
    for i, (lab, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        tips = [B.v(sh, cl, r) for r in range(r0, r1 + 1)]
        ck.eq(f'{label} 首页④ {lab} 红字', B.v(HOME, 'G', ROWS['home_tips'] + i), sum(1 for t in tips if red(t)))
        ck.eq(f'{label} 首页④ {lab} 注意', B.v(HOME, 'H', ROWS['home_tips'] + i), sum(1 for t in tips if tx(t).startswith('注意')))
    x = ROWS['home_checks']
    ck.eq(f'{label} 首页④ 负库存', B.v(HOME, 'G', x), sum(1 for s in M.ls if s['dq'] < 0 and s['qa'] < -LOW))
    ck.eq(f'{label} 首页④ 库存流水满了', B.v(HOME, 'G', x + 1), max(0, len(M.ls) - NL))
    ck.eq(f'{label} 首页④ 待查', B.v(HOME, 'G', x + 2), be['dc'])
    ck.eq(f'{label} 首页④ 待客户补', B.v(HOME, 'G', x + 3), sum(q['due1'] for q in V['dd']))


# ============================================================================= run
def fill(wb):
    T.fill_entry(wb, CLEAN)


def main():
    global CLEAN
    recalc, outdir = sys.argv[1], sys.argv[2]
    CLEAN = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        info = build108.main(outdir, recalc, fill=fill, fill_report=T.fill_report_for(T.DEMO_VIEW))
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return 0
    M = Model(CLEAN)
    ck = Check()
    tag = '_clean' if CLEAN else ''
    if '--reuse' not in sys.argv:
        for k, look in enumerate(T.VIEWS):
            path = os.path.join(outdir, f'test108{tag}_v{k + 1}.xlsx')
            info = build108.recalc_merged(path, recalc, fill, T.fill_report_for(look))
            print(look[0], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '',
                  flush=True)
            ck.eq(f'{look[0]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report108.build_report(wb, ext=False)              # ROWS
    sheets = ENTRY_SHEETS[:-1] + [HOME, LR, ZC, JXC, LS, ML, DGH, WLH, YS, YF, DK, DGS, ZB, FPH]
    for k, look in enumerate(T.VIEWS):
        B = Book(grab(os.path.join(outdir, f'test108{tag}_v{k + 1}.xlsx'), sheets))
        if k == 0:
            check_entry(M, B, ck)
        check_view(M, view(M, look), B, ck, look[0])
    ck.report('A108 test' + (' (clean)' if CLEAN else ''))
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
