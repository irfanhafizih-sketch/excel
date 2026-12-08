"""Independent model of the order book (订单本) for the tests: 订单汇总 ① 月表 ② 日表 ③ 客户×月 ④ 充电枪×月 ⑤ 客户长表 ⑥ 充电枪长表,
平台统计 and 平台基础资料 (提示、累计), from the pasted month sheets (tdata115o.cells) the way the formulas read them: header row = first of
rows 1..5 holding 订单号, a field = the first candidate name found in that row, only 订单状态＝完成, 支付方式 by 授信 / 微信, 结算时间 as text
(yyyy-mm-dd…) or a real datetime."""
import datetime as dt
from layout115 import *
from tmodel115 import rnd, N, tr, serial, isnum

D = dt.date


def _num(v):
    return float(v) if isnum(v) and not isinstance(v, bool) else 0.0


class OrderBook:
    def __init__(self, sheets, binds, guns, rate=None, chk=None):
        """sheets: {(y, m): {(row, col): value}} (row 1 is the template's note, so pasted cells start at row 2); binds: [(name, unit)];
        guns: [(no, name, type, kw)]; rate: 平台基础资料 B6 (None = 0.54%); chk: {(y, m): 平台对账单订单金额}"""
        self.months = ob_months(OB_START)
        self.rate = 0.0054 if rate is None or tr(rate) == '' else rate
        self.binds, self.guns, self.chk = binds, guns, chk or {}
        self.cells = {ym: sheets.get(ym, {}) for ym in self.months}
        self._binds()
        self._guns()
        self.M = [self._month(i, ym) for i, ym in enumerate(self.months, 1)]
        self._days()
        self._btable()
        self._gtable()
        for x in self.M:
            self._month_late(x)
        self._long()

    # ------------------------------------------------------------ 平台基础资料
    def _binds(self):
        self.B = []
        seen = set()
        for b in range(1, N_BIND + 1):
            name, unit, note = (self.binds[b - 1] + (None,))[:3] if b <= len(self.binds) else (None, None, None)
            nm_ = tr(name)
            first = 1 if nm_ and nm_ not in seen else 0
            if nm_:
                seen.add(nm_)
            ok = 1 if first and tr(unit) else 0
            if not nm_ and not tr(unit):
                tip = ''
            elif not nm_:
                tip = '没填平台集团名称'
            elif not first:
                tip = '集团名称重复（只认上面那一行）'
            elif not tr(unit):
                tip = '没填往来单位（这个集团的授信订单记到待查）'
            elif '*' in nm_ or '?' in nm_:
                tip = '注意：名称里有 * 或 ?（照样按名称对）'
            else:
                tip = ''
            self.B.append(dict(b=b, name=nm_, unit=tr(unit), first=first, ok=ok, tip=tip))

    def _guns(self):
        self.G = []
        seen = set()
        for g in range(1, N_GUN + 1):
            no, name, typ, kw = (self.guns[g - 1] + (None,) * 4)[:4] if g <= len(self.guns) else (None,) * 4
            n_ = tr(no)
            first = 1 if n_ and n_ not in seen else 0
            if n_:
                seen.add(n_)
            if not n_:
                tip = '没填充电枪编号' if tr(name) or tr(typ) else ''
            elif not first:
                tip = '充电枪编号重复（只认上面那一行）'
            elif tr(typ) and tr(typ) not in GUN_TYPES:
                tip = '注意：类型不是超充、快充、慢充'
            elif tr(kw) and not isnum(kw):
                tip = '功率要填数字'
            else:
                tip = ''
            self.G.append(dict(g=g, no=n_, name=tr(name), type=tr(typ), kw=(kw if isnum(kw) else 0), first=first, ok=first, tip=tip))

    # ------------------------------------------------------------ ① 月表
    def _month(self, i, ym):
        y, m = ym
        cells = self.cells[ym]
        md = D(y, m, 1)
        me = D(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)
        hrow = {r: [cells.get((r, c)) for c in range(1, 79)] for r in range(1, OB_HMAX + 1)}
        hr = next((r for r in range(1, OB_HMAX + 1) if any(v == OB_ANCHOR for v in hrow[r])), 0)
        p = {}
        for key, _lab, cands in OB_FIELDS:
            p[key] = 0
            if hr:
                for cand in cands:
                    if cand in hrow[hr]:
                        p[key] = hrow[hr].index(cand) + 1
                        break
        ok = 1 if hr and all(p[k] > 0 for k in OB_NEED) else 0
        rows = sorted({r for r, c in cells})
        col = lambda k, r: cells.get((r, p[k])) if p[k] else None
        x = dict(i=i, ym=ym, md=md, me=me, hr=hr, p=p, ok=ok, rows=rows, cells=cells)
        x['hn'] = sum(1 for r in rows if col('ono', r) == OB_ANCHOR) if ok else 0
        x['over'] = 0
        done = [r for r in rows if ok and col('st', r) == ST_DONE]
        sx = [r for r in done if '授信' in str(col('pay', r) or '')]
        wx = [r for r in done if '微信' in str(col('pay', r) or '')]
        x['done'], x['sxr'], x['wxr'] = done, sx, wx
        x['nall'], x['nsx'], x['nwx'] = len(done), len(sx), len(wx)

        def inm(r):
            t = col('tm', r)
            if isinstance(t, str):
                return t.startswith(f'{y}-{m:02d}')
            if isinstance(t, dt.datetime):
                return md <= t.date() <= me
            return False
        x['inm'] = sum(1 for r in done if inm(r))
        x['other'] = x['nall'] - x['inm']
        sm = lambda k, rs: sum(_num(col(k, r)) for r in rs) if ok and p[k] else 0.0
        for k in ('amt', 'disc', 'fe', 'fs', 'kwh', 'kj', 'kp', 'kf', 'kv', 'kd', 'mins'):
            x[k] = sm(k, done)
        for k in ('amt', 'disc', 'fe', 'fs', 'kwh'):
            x[k + '_sx'] = sm(k, sx)
            x[k + '_wx'] = sm(k, wx)
        x['paid_wx'] = sm('paid', wx)
        x['oth_n'] = x['nall'] - x['nsx'] - x['nwx']
        x['oth_amt'] = rnd(x['amt'] - x['amt_sx'] - x['amt_wx'])
        x['has'] = 1 if ok and x['nall'] > 0 else 0
        x['col'] = col
        return x

    # ------------------------------------------------------------ ② 日表
    def _days(self):
        self.days = []
        d0 = D(*OB_START, 1)
        k = 0
        last = self.M[-1]['me']
        d = d0
        while d <= last:
            i = (d.year - OB_START[0]) * 12 + d.month - OB_START[1] + 1
            x = self.M[i - 1]
            g = 1 if x['has'] and x['p']['paid'] else 0
            wx = n = 0
            if g:
                for r in x['wxr']:
                    t = x['col']('tm', r)
                    hit = (isinstance(t, str) and t.startswith(d.isoformat())) or (isinstance(t, dt.datetime) and t.date() == d)
                    if hit:
                        wx += _num(x['col']('paid', r))
                        n += 1
            self.days.append(dict(d=d, i=i, g=g, wx=wx, nwx=n, fee=rnd(wx * self.rate)))
            d += dt.timedelta(days=1)
            k += 1

    # ------------------------------------------------------------ ③ 客户×月
    def _btable(self):
        self.BT = []
        for b in range(1, N_BIND + 2):
            for x in self.M:
                p = x['p']
                if b <= N_BIND:
                    bb = self.B[b - 1]
                    gate = x['has'] and bb['first'] and p['grp']
                    match = lambda r, nm_=bb['name']: x['col']('grp', r) is not None and tr(x['col']('grp', r)) == nm_
                else:
                    gate = x['has']
                    match = (lambda r: True) if not p['grp'] else (lambda r: tr(x['col']('grp', r)) == '')
                sx = [r for r in x['sxr'] if match(r)] if gate else []
                wx = [r for r in x['wxr'] if match(r)] if gate else []
                sm = lambda k, rs: sum(_num(x['col'](k, r)) for r in rs) if p[k] else 0.0
                e = dict(b=b, i=x['i'], g=1 if gate else 0, n_sx=len(sx), n_wx=len(wx), amt_sx=sm('amt', sx), disc_sx=sm('disc', sx),
                         fe_sx=sm('fe', sx), fs_sx=sm('fs', sx), kwh_sx=sm('kwh', sx), amt_wx=sm('amt', wx), disc_wx=sm('disc', wx),
                         fs_wx=sm('fs', wx), kwh_wx=sm('kwh', wx), paid_wx=sm('paid', wx))
                e['act'] = 1 if e['n_sx'] + e['n_wx'] > 0 else 0
                self.BT.append(e)
        c = 0
        for e in self.BT:
            c += e['act']
            e['cum'] = c

    # ------------------------------------------------------------ ④ 充电枪×月
    def _gtable(self):
        self.GT = []
        for gi in range(1, N_GUN + 1):
            gg = self.G[gi - 1]
            for x in self.M:
                p = x['p']
                gate = x['has'] and gg['first'] and p['gun']
                rs = [r for r in x['done'] if tr(x['col']('gun', r)) == gg['no']] if gate else []
                sm = lambda k: sum(_num(x['col'](k, r)) for r in rs) if p[k] else 0.0
                e = dict(gi=gi, i=x['i'], g=1 if gate else 0, n=len(rs), kwh=sm('kwh'), amt=sm('amt'), fs=sm('fs'), mins=sm('mins'))
                e['act'] = 1 if e['n'] > 0 else 0
                self.GT.append(e)
        c = 0
        for e in self.GT:
            c += e['act']
            e['cum'] = c

    def _month_late(self, x):
        i = x['i']
        bt = [e for e in self.BT if e['i'] == i and e['b'] <= N_BIND]
        for k, src in (('n', 'n_sx'), ('amt', 'amt_sx'), ('disc', 'disc_sx'), ('fe', 'fe_sx'), ('fs', 'fs_sx'), ('kwh', 'kwh_sx')):
            x['b_' + k] = sum(e[src] for e in bt)
        x['ub_n'] = x['nsx'] - x['b_n']
        for k in ('amt', 'disc', 'fe', 'fs', 'kwh'):
            x['ub_' + k] = rnd(x[k + '_sx'] - x['b_' + k], 4)
        gt = [e for e in self.GT if e['i'] == i]
        x['g_n'] = sum(e['n'] for e in gt)
        x['g_kwh'] = sum(e['kwh'] for e in gt)
        x['g_amt'] = sum(e['amt'] for e in gt)
        x['ug_n'] = x['nall'] - x['g_n']
        x['ug_kwh'] = rnd(x['kwh'] - x['g_kwh'], 4)
        x['ug_amt'] = rnd(x['amt'] - x['g_amt'])
        x['fee'] = sum(d['fee'] for d in self.days if d['i'] == i)

    # ------------------------------------------------------------ ⑤ ⑥ 长表
    def _long(self):
        act_b = [e for e in self.BT if e['act']]
        self.CL = []
        for e in act_b[:N_CL]:
            name = '散客（没有集团名称）' if e['b'] > N_BIND else self.B[e['b'] - 1]['name']
            self.CL.append(dict(e, md=self.M[e['i'] - 1]['md'], name=name))
        self.cl_need = len(act_b)
        act_g = [e for e in self.GT if e['act']]
        self.GL = [dict(e, md=self.M[e['i'] - 1]['md'], no=self.G[e['gi'] - 1]['no']) for e in act_g[:N_GL]]
        self.gl_need = len(act_g)
        for b in self.B:
            if b['first']:
                rows = [e for e in self.BT if e['b'] == b['b']]
                b['sx'] = sum(e['amt_sx'] for e in rows) - sum(e['disc_sx'] for e in rows)
                b['wx'] = sum(e['paid_wx'] for e in rows)
            else:
                b['sx'] = b['wx'] = ''
        for g in self.G:
            g['kwh'] = sum(e['kwh'] for e in self.GT if e['gi'] == g['g']) if g['first'] else ''

    # ------------------------------------------------------------ 平台统计
    def stats(self, x):
        """{key: value} of the 平台统计 row of month x ('' where the formula shows nothing)"""
        has = x['has']
        z = lambda v: v if has else ''
        y, m = x['ym']
        out = dict(n=z(x['nall']), **{k: z(x[k]) for k in ('kj', 'kp', 'kf', 'kv', 'kd', 'kwh', 'fe', 'fs', 'disc')})
        out['amt'] = z(rnd(x['amt'] - x['disc']))
        out['sx'] = z(rnd(x['amt_sx'] - x['disc_sx']))
        out['wx'] = z(rnd(x['amt_wx'] - x['disc_wx']))
        out['paid'] = z(x['paid_wx'])
        out['fee'] = z(x['fee'])
        out['net'] = z(rnd(x['paid_wx'] - x['fee']))
        chk = self.chk.get((y, m))
        out['dif'] = '' if not has or not isnum(chk) else rnd(out['amt'] - chk)
        ub = rnd(x['ub_amt'] - x['ub_disc'])
        out['ub'] = '' if not has else ('' if abs(x['ub_amt'] - x['ub_disc']) < 0.005 else ub)
        nonempty = any(2 <= r <= 30 for r, c in x['cells'])
        tips = [(x['hr'] == 0 and nonempty, f'表头没找到（第 1～{OB_HMAX} 行要有「{OB_ANCHOR}」；从 A2 起整张贴）'),
                (x['hr'] > 0 and not x['ok'], '表头缺栏位（要有订单号、支付方式、结算时间、订单状态、订单金额、电量）'),
                (x['over'] > 0, f'超过 {OB_ROWS} 行，后面的没算'),
                (x['hn'] > 1, f'贴了 {x["hn"]} 次表头（可能贴重了，确认订单没有重复）'),
                (x['other'] > 0, f'有 {x["other"]} 笔订单的结算时间不是这个月（贴错表了？）'),
                (x['ub_n'] > 0, f'有 {x["ub_n"]} 笔授信订单的集团没绑定往来单位（到【平台基础资料】②）'),
                (x['oth_n'] > 0, f'注意：有 {x["oth_n"]} 笔不是授信、微信的支付方式（记到待查）'),
                (has and x['ug_n'] > 0, f'注意：有 {x["ug_n"]} 笔订单的充电枪没登记（【平台基础资料】③）'),
                (isnum(chk) and abs(N(out['dif'])) > 0.005, '注意：跟平台对账单的订单金额不一样')]
        out['tip'] = next((t for c, t in tips if c), '')
        return out
