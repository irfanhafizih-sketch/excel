"""独立的记账模型（多币种）：从 demo 的纯资料（不看表格）一笔一笔记借贷，跟录入本、报表本每个数字比。
行业在 model.py 写 class Model(km.Model)，补这几个：
  prod()        生产（成本、按产量折旧要用），在记账之前跑；  biz()  自己的表怎么记账；  chain()  成本结转（所有费用都记完以后）
  s.post(日期, 来源, [(科目, 借正贷负), …], 对象)、s.side(第几边, 单位, 日期, 原币, 0 业务/1 收付, 本位币)、s.cashin(日期, 账户, 原币, 说明, 本位币)、s.due(1 要开票/2 要收票, 日期, 单位, 本位币)
  one(a, b)     自己一行一张的凭证；  tail(a, b)   每月汇总的凭证（工资折旧前面）；  tail2(a, b)  折旧后面、调汇前面的"""
import re, datetime as dt, collections as Co, calendar
from lay import *
DAY = dt.timedelta(1); LAST = dt.date(2050, 12, 31)


def r2(x, n=2):
    x = float(f'{x:.15g}'); s = -1 if x < 0 else 1; k = 10 ** n; y = float(f'{abs(x) * k:.15g}'); return s * int(y + .5) / k


N = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
YM = lambda d: d.year * 100 + d.month
KMC = dict(KM); COSTC = dict(COSTK)
eom = lambda y, m: dt.date(y, m, calendar.monthrange(y, m)[1])
nil = lambda v: abs(v) < .005
IK = {s['id']: [x[0] for x in s['cols'] if x[3] == 'i'] for s in SECTIONS}


def rows_of(dat, sec):
    """基础资料某一块：demo 没写就用版面预填的"""
    if sec in dat.get('基础', {}):
        return [x if isinstance(x, dict) else dict(zip(IK[sec], x)) for x in dat['基础'][sec]]
    return [dict(zip(IK[sec], x)) for x in next(s for s in SECTIONS if s['id'] == sec).get('data', ())]


class Model:
    def __init__(s, d):
        s.d, s.start, s.T = d, d['启用'], d['表']; g = lambda k: rows_of(d, k) if k in IK else []; s.par = {k: v[2] for k, v in P_.items()} | d.get('参数', {}); s.bc = s.par['本位币']
        s.ccys = [x.get('币种') for x in g('币种')]; s.ccys += [None] * (N_BZ - len(s.ccys)); s.cyn = lambda c: s.bc if not c else '没登记的币种' if c == NOCY else s.ccys[c - 1]; s.fxr = {}
        for x in g('汇率'):
            c = s.ccy(x.get('汇币'))
            if 0 < c < NOCY and isinstance(x.get('汇日'), dt.date) and dt.date(2000, 1, 1) <= x['汇日'] <= LAST and N(x.get('汇率')) > 0:
                s.fxr.setdefault(c, {}).setdefault(x['汇日'], x['汇率'])
        s.fxr = {c: sorted(z.items()) for c, z in s.fxr.items()}
        s.acc = {x['账户']: dict(k=ACCODE.get(x.get('账型'), CASH), cy=s.ccy(x.get('账币')), oy=N(x.get('账原'))) for x in g('账户')}; s.accs = list(s.acc); [x.update(op=r2(x['oy'] * s.rate(x['cy'], s.start))) for x in s.acc.values()]
        s.cats = g('类别'); s.cat = {x['类别']: (SXS.index(x['属性']) if x.get('属性') in SXS else None, KMC.get(x.get('归到'), 0)) for x in reversed(s.cats)}; s.catx = {x['类别']: x for x in reversed(s.cats)}; s.unit = {x['单位']: x for x in g('单位')}; s.units = list(s.unit); s.staff = {x['员工']: x for x in g('员工')}; s.obx = g('对象'); s.obs = [x['对象'] for x in s.obx]; s.items = {x['货品']: x for x in g('货品')}; s.whs = [x['仓库'] for x in g('仓库')] if N_WH else [None]
        s.ucy = {u: s.ccy(x.get('单币')) for u, x in s.unit.items()}; s.J, s.P, s.lost, s.biz_, s.dues, s.S, s.SO, s.cb, s.ent, s.X = [], {i: Co.defaultdict(list) for i in SIDES}, Co.defaultdict(list), [], {1: [], 2: []}, [], [], {}, {}, Co.defaultdict(list)
        s.open(); s.prod(); s.costs(); s.outs_ = s.outs(); s.goods(); s.money(); s.assets(); s.journal(); s.biz(); s.W = s.wagesheet(); s.chain(); s.reval(); s.fp = {e: s.invoice(sh) for e, sh in ((1, XP), (2, JP))} if INV else {}

    # ---------- 行业自己写的
    def outs(s): return []
    def biz(s): pass
    def auto(s, x, w, ym): return 0
    def prod(s): pass
    def chain(s): pass
    def one(s, a, b): return []
    def tail(s, a, b): return []
    def tail2(s, a, b): return []

    # ---------- 记账
    ok = lambda s, x: isinstance(x, dt.date) and s.start <= x <= LAST

    def post(s, day, src, legs, ob=None):
        assert abs(sum(a for _, a in legs)) < .006, (day, src, legs)
        s.J += [(day, k, a, src, ob if ob in s.obs else None) for k, a in legs if a]

    def ccy(s, t):
        """币种名称 → 第几种：0 本位币、7 没登记"""
        return 0 if not t or t == s.bc else s.ccys.index(t) + 1 if t in s.ccys else NOCY

    def rate(s, c, day):
        if not c:
            return 1
        L = [r for d, r in s.fxr.get(c, ()) if d <= day]; return L[-1] if L else 0

    def fx(s, key, cy, day, orig, base):
        """外币户的一笔：原币、本位币"""
        cy and s.X[key].append((day, orig, base))

    def side(s, i, u, day, orig, f, base):
        """往来：正＝欠多了；f 0＝业务增加、1＝收付款"""
        if u in s.unit:
            s.P[i][u].append((day, orig, f, base)); s.fx((i, u), s.ucy[u], day, orig, base)
        else:
            s.lost[i].append((day, base, f, base))

    def cashin(s, day, a, orig, nm, base):
        s.biz_.append((day, a, orig, nm, base)); s.fx(('账', a), s.acc[a]['cy'], day, orig, base)

    def due(s, e, day, u, amt):
        amt and s.dues[e].append((day, u if u in s.unit else None, amt))

    def reval(s):
        """月底调汇：每一户 原币余额×月底汇率－账面，跟上个月的差多少就调多少"""
        s.cum = {}; y, m = s.start.year, s.start.month
        def code(k):
            return (s.acc[k[1]]['k'], 1) if k[0] == '账' else (WG, -1) if k[0] == '薪' else (SIDES[k[0]]['k'], SIDES[k[0]]['s'])
        def cy(k):
            return s.acc[k[1]]['cy'] if k[0] == '账' else k[1] if k[0] == '薪' else s.ucy[k[1]]
        old = Co.Counter(); s.rv = []
        for _ in range(12 * 7):
            e = eom(y, m)
            for k, L in s.X.items():
                o = r2(sum(z[1] for z in L if z[0] is None or z[0] <= e)); b = r2(sum(z[2] for z in L if z[0] is None or z[0] <= e)); rt = s.rate(cy(k), e); c = -b if not o else r2(r2(o * rt) - b) if rt else 0; d = r2(c - old[k]); old[k] = c; s.cum[k, y * 100 + m] = (o, b, c)
                if d:
                    q, sg = code(k); s.J += [(e, q, sg * d, '汇', None), (e, 50, -sg * d, '汇', None)]; s.rv.append((e, k, q, sg, d))
            y, m = y + m // 12, m % 12 + 1

    def worth(s, k, day):
        """外币户在某个月底（含调汇）值多少本位币；day 早于启用＝期初账面"""
        z = s.cum.get((k, YM(day))); return r2(z[1] + z[2]) if z else r2(sum(q[2] for q in s.X.get(k, ()) if q[0] is None))

    def open(s):
        for a, x in s.acc.items():
            x['op'] and s.J.append((None, x['k'], x['op'], '期', None)); s.fx(('账', a), x['cy'], None, x['oy'], x['op'])
        kd = {n: (k, kind) for n, kind, _, k, _ in QKM}; pos = {x['t']: x['s'] for x in XBS} | {'其他应收款': 1, '在产品（加工中）': 1}
        for n, v in s.d.get('科目期初', {}).items():
            assert kd[n][1] == 'in', n; s.J.append((None, kd[n][0], v * pos.get(n, -1), '期', None))
        for x in rows_of(s.d, '币种'):
            c = s.ccy(x.get('币种')); v = N(x.get('币工'))
            if c and v:
                b = r2(v * s.rate(c, s.start)); s.J.append((None, WG, -b, '期', None)); s.fx(('薪', c), c, None, v, b)
        for u, x in s.d.get('往来期初', []):
            if u not in s.unit:
                continue
            rt = s.rate(s.ucy[u], s.start)
            for i, z in SIDES.items():
                if x.get(z['t']):
                    b = r2(x[z['t']] * rt); s.J.append((None, z['k'], z['s'] * b, '期', None)); s.side(i, u, None, x[z['t']], 0, b)
            for e, t in enumerate(QF, 1):
                x.get(t) and s.dues[e].append((None, u, x[t]))

    def hand(s, x, cy, day):
        """这一行用的汇率：自己填的优先"""
        return 1 if not cy else x['汇率'] if x.get('汇率') is not None else s.rate(cy, day)

    def mine(s, k, ob):
        """采矿、选矿成本一定要有矿山，没有的先算管理费用"""
        return C_ADM if k in (CK_, XK_) and ob not in s.obs else k

    def costs(s):
        s.E = []; good = {CK_, XK_, ZJG, ZX_, YJ_, C_TAX, C_SELL, C_ADM, C_FIN, C_LOSS, C_INC} | (set(COST) - {34, 35, 36})
        for i, x in enumerate(s.T[FY]):
            day = x.get('日期')
            if not s.ok(day):
                continue
            k = s.cat.get(x.get('类别'), (0, 0))[1]; ob = x.get('对象'); ob = ob if ob in s.obs else None; g = 0 if x.get('类别') not in s.cat else k if not x.get('环节') or k in (ZJG, ZX_, YJ_) else HJ.get(x['环节'], 0); g = s.mine(g, ob) if g in good else C_ADM
            a = x.get('账户') if x.get('账户') in s.acc else None; u = x.get('单位') if x.get('单位') in s.unit else None; cy = s.acc[a]['cy'] if a else s.ucy[u] if u else 0; yj = N(x.get('金额')); amt = r2(yj * s.hand(x, cy, day))
            s.E.append(dict(x, i=i, day=day, g=g, amt=amt, yj=yj, a=a, u=u, ob=ob, cat=x.get('类别') if x.get('类别') in s.cat else None)); s.due(2, day, u, amt)
            s.post(day, '费', [(g, amt), (s.acc[a]['k'] if a else AP, -amt)], ob); a and s.cashin(day, a, -yj, '费用登记付的钱', -amt); a or s.side(2, u, day, yj, 0, amt)

    def money(s):
        s.M = []; CD = {x['k']: (i, x) for i, x in SIDES.items()}
        for i, x in enumerate(s.T[ZJ]):
            a, day = x.get('账户'), x.get('日期')
            if a not in s.acc or not s.ok(day):
                continue
            ob = x.get('对象') if x.get('对象') in s.obs else None; sx, k = s.cat.get(x.get('类别'), (None, 0)); k = s.mine(k, ob); A = s.acc[a]; o = x.get('对方') if k == XFER and x.get('对方') in s.acc else None; I, U = N(x.get('收入')), N(x.get('支出')); u = x.get('单位') if x.get('单位') in s.unit else None
            rt = s.hand(x, A['cy'], day); sr, zc = r2(I * rt), r2(U * rt); amt = r2(sr - zc); net = I - U; pc = None; wy = 0
            if k == WG:
                pc = s.ccy(x['薪币']) if x.get('薪币') else A['cy']
            elif k in CD:
                pc = s.ucy[u] if u else 0
            if pc is not None:                                      # 冲掉多少欠款（对方的币种）
                r = rt if pc == A['cy'] else s.rate(pc, day)
                wy = (1 if net > 0 else -1 if net < 0 else 0) * x['抵原'] if x.get('抵原') is not None else net if pc == A['cy'] else amt if pc == 0 else r2(amt / r) if r else 0
            jb = r2(wy) if pc == 0 else amt; cz = 0
            if o:
                c2 = s.acc[o]['cy']; r = rt if c2 == A['cy'] else s.rate(c2, day); cz = (-1 if net > 0 else 1) * x['转入'] if x.get('转入') is not None else -net if c2 == A['cy'] else r2(-amt / r) if r else 0; jb = -r2(cz * r)
            hc = r2(amt - jb); other = s.acc[o]['k'] if o else k if k and k != XFER else OP_
            s.post(day, '资', [(A['k'], amt), (other, -jb), (50, -hc)], ob); s.fx(('账', a), A['cy'], day, net, amt); o and s.fx(('账', o), s.acc[o]['cy'], day, cz, -jb)
            if k in CD:
                n, z = CD[k]; s.side(n, u, day, -z['s'] * wy, 1, -z['s'] * jb)
            if k == WG and pc:
                s.fx(('薪', pc), pc, day, wy, jb)
            s.M.append(dict(x, i=i, day=day, a=a, k=k, sx=sx, cat=x.get('类别') if x.get('类别') in s.cat else None, amt=amt, sr=sr, zc=zc, hc=hc, jb=jb, o=o, u=u, uu=x.get('单位') or '', ob=ob, other=other, cz=cz, ys=I, yz=U, wy=wy))

    # ---------- 库存：全部进出照日期走一遍
    def goods(s):
        s.G = []; ev = []; fb = {}
        for i, x in enumerate(s.T.get(JH, [])):
            t = JTN.get(x.get('类型'), 0) if x.get('类型') in JTS else 0; g, day = x.get('货品'), x.get('日期'); w1, w2 = x.get('仓库'), x.get('调到')
            if not N_WH:
                w1 = None
            if not t or g not in s.items or t != 1 and not s.ok(day) or t != 10 and w1 not in s.whs or t == 6 and (w2 not in s.whs or w2 == w1):
                continue
            n = N(x.get('数量')); buy = t in (1, 2, 3, 10); u = x.get('单位') if x.get('单位') in s.unit else None; u2 = (x.get('附单位') if x.get('附单位') in s.unit else None) if x.get('附单位') else u; ob = x.get('对象') if x.get('对象') in s.obs else None; cy = s.ucy[u] if u and t in (2, 3, 10) else 0; rt = s.hand(x, cy, day); yj = (-1 if t == 3 else 1) * r2(x['实额'] if x.get('实额') is not None else n * N(x.get('单价'))) if buy else 0; je = r2(yj * rt); fj = N(x.get('附加')) if EXTRA and t in (2, 3, 6, 9, 10) else 0; c2 = s.ucy[u2] if u2 else 0; fe = r2(fj * (1 if not c2 else rt if c2 == cy else s.rate(c2, day))) if fj else 0; hj = HJ.get(x['环节'], C_ADM) if x.get('环节') else COSTC.get(s.items[g].get('货归'), C_ADM)
            z = dict(x, i=i, t=t, g=g, w1=w1 if t != 10 else None, w2=w2 if t == 6 else None, day=None if t == 1 else day, n=n, je=je, yj=yj, fe=fe, fj=fj, cx=0, lz=0, yk=0, u=u, u2=u2, ob=ob, code=s.mine(hj, ob)); s.G.append(z)
            if t in (1, 2, 10) and n > 0 and je > 0:
                fb.setdefault(g, (je + fe) / n)
            if t != 10:
                ev.append(((s.start - DAY if t == 1 else day, {1: 0, 2: 1, 3: 1, 9: 3}.get(t, 2), i), z))
        ev.sort(key=lambda q: q[0]); st = {}; sale = Co.defaultdict(list); s.neg = 0; wo = Co.defaultdict(lambda: dict(uc=0, ws=0, got=0, plan=0, all=0))
        for _, z in ev:
            if z['t'] in (8, 9) and z.get('单号'):
                w = wo[z['单号']]; w['plan'] = max(w['plan'], N(z.get('整单'))); w['all'] += z['n'] if z['t'] == 9 else 0
        for q in sorted(s.outs_, key=lambda q: q[2]):
            sale[q[3], q[4]].append(q)
        first = lambda g: fb.get(g, N(s.items[g].get('货参')))
        def at(k):
            return st.setdefault(k, dict(q=0, v=0, p=first(k[1]), hist=[]))
        def settle(k, day):
            """这一笔以前卖掉的：数量、金额减掉，跟一行一行算的差几分钱（尾差）补进成本"""
            A = at(k); n = c = 0
            while sale[k] and (day is None or sale[k][0][2] < day):
                sh, i, d, w, g, qty = sale[k].pop(0); s.cb[sh, i] = r2(qty * A['p']); n += qty; c += s.cb[sh, i]; s.SO.append(dict(day=d, g=g, w=w, n=qty, c=s.cb[sh, i]))
            val = r2(n * A['p']); A['q'] = r2(A['q'] - n, 4); A['v'] = r2(A['v'] - val); return r2(val - c)
        def move(k, day, dq, out, am):
            """回传 (出去成本, 补差, 尾差)"""
            tail = settle(k, day); A = at(k); q0, v0 = A['q'], A['v']; pc = A['p'] if q0 <= 0 or v0 <= 0 else v0 / q0; q1 = r2(q0 + dq, 4)
            if q1 == 0: v1 = 0
            elif out: v1 = r2(v0 + dq * pc)
            elif dq > 0 and q0 < 0: v1 = r2(q1 * am / dq)
            elif q1 < 0: v1 = r2(q1 * pc)
            else: v1 = max(0, r2(v0 + am))
            p = am / dq if not out and dq > 0 and q0 < 0 and q1 <= 0 and am > 0 else pc if q1 <= 0 or v1 <= 0 else v1 / q1; A.update(q=q1, v=v1, p=p); A['hist'].append((day, p)); s.neg += q1 < -.00001
            return (r2(v0 - v1), 0, tail, q1) if out else (0, r2(v0 + am - v1), tail, q1)
        for (day, _, _), z in ev:
            t, g, n = z['t'], z['g'], z['n']; k = (z['w1'], g)
            if t in (4, 8, 5, 6):
                uc, _, tail, q1 = move(k, day, n if t == 5 else -n, True, 0); z['cx'] = r2(uc + tail); z['成本'] = uc
                if t == 6:
                    _, dv, t2, _ = move((z['w2'], g), day, n, False, uc + z['fe']); z['yk'], z['cx'] = uc, r2(dv + tail + t2)
                if t == 8 and z.get('单号'):
                    wo[z['单号']]['uc'] += uc
            else:
                am = r2(N(z.get('实额'))) if t == 7 else z['je'] + z['fe']
                if t == 9 and z.get('单号'):
                    w = wo[z['单号']]; tot = w['plan'] if w['plan'] > 0 else w['all']; z['lz'] = r2((w['uc'] - w['ws']) * n / max(n, tot - w['got'])) if n else 0; w['ws'] += z['lz']; w['got'] += n; am += z['lz']
                _, dv, tail, q1 = move(k, day, {1: n, 2: n, 3: -n, 7: 0, 9: n}[t], False, am); z['cx'] = r2((dv - am if t == 7 else dv) + tail)
            z['结'] = q1
        for k in list(sale):
            settle(k, None)
        s.st = st; s.first = first
        for z in s.G:
            t, day, ob = z['t'], z['day'], z['ob']
            if t == 1:
                s.J.append((None, STK, z['je'], '期', None))
            elif t in (2, 3, 10):
                s.post(day, '进', [(STK if t != 10 else z['code'], z['je']), (AP, -z['je'])], ob); s.side(2, z['u'], day, z['yj'], 0, z['je']); s.due(2, day, z['u'], z['je'])
            if z['fj']:
                s.post(day, '进', [(STK if t != 10 else z['code'], z['fe']), (AP, -z['fe'])], ob); s.side(2, z['u2'], day, z['fj'], 0, z['fe']); s.due(2, day, z['u2'], z['fe'])
            z['cx'] and s.post(day, '进', [(WIP if t == 8 else z['code'], z['cx']), (STK, -z['cx'])], ob); z['lz'] and s.post(day, '进', [(STK, z['lz']), (WIP, -z['lz'])])

    def price(s, day, w, g):
        """那一天的加权单价"""
        L = [p for d, p in s.st.get((w, g), dict(hist=[]))['hist'] if d <= day]; return L[-1] if L else s.first(g)

    # ---------- 固定资产、分录、工资
    def assets(s):
        s.A = []; idx = lambda d: d.year * 12 + d.month - s.start.year * 12 - s.start.month + 1; ymx = lambda k: ((s.start.year * 12 + s.start.month - 2 + k) // 12) * 100 + (s.start.year * 12 + s.start.month - 2 + k) % 12 + 1
        for i, x in enumerate(s.T[GD]):
            day, raw, zp = x.get('日期'), N(x.get('原值')), x.get('处置')
            if not isinstance(day, dt.date) or raw <= 0:
                continue
            code = ASSET.get(x.get('类别'), FA); ob = x.get('对象') if x.get('对象') in s.obs else None; ut = s.mine(YT_GD.get(x.get('用途'), C_ADM), ob); old = day < s.start; ly = x.get('来源') == '在建工程转入' and not old; u = x.get('供应商') if x.get('供应商') in s.unit else None; cy = s.ucy[u] if u and not old and not ly else 0; bp = r2(raw * s.hand(x, cy, day))
            y0 = N(x.get('已提')) if old else 0; ms = N(x.get('月数')); keep = r2(bp * (1 - N(x.get('残值')))); lim = max(y0, keep); zp = zp if zp and zp >= s.start else None
            if old:
                s.J += [(None, code, bp if code == FA else bp - y0, '期', None)] + ([(None, AD, -y0, '期', None)] if code == FA else [])
            else:
                s.post(day, '固', [(code, bp), (ZJG if ly else AP, -bp)], ob); ly or s.side(2, u, day, raw, 0, bp); s.due(2, day, u, 0 if ly else bp)
            k0 = 1 if old else idx(day) + 1; kz = idx(zp) if zp else 10 ** 6; mon = {}; done = y0
            if x.get('方法') == '按产量':
                if ob:
                    base = s.lq(ob, k0 - 1); left = N(x['储量']) if N(x.get('储量')) > 0 else N(next(q for q in s.obx if q['对象'] == ob).get('矿储量')) - base; was = 0
                    for k in range(k0, min(N_YUE, kz) + 1):
                        c = min(r2(lim - y0), r2(r2(lim - y0) * (s.lq(ob, k) - base) / left)) if left > 0 else 0
                        if c - was:
                            mon[ymx(k)] = r2(c - was); was = c
                    done = r2(y0 + was)
            else:
                m = r2(bp * (1 - N(x.get('残值'))) / ms) if ms > 0 else 0; k = k0
                while m > 0 and k <= kz and k < 400:
                    a = min(m, r2(lim - done))
                    if a <= 0:
                        break
                    mon[ymx(k)] = a; done = r2(done + a); k += 1
            for ym, a in mon.items():
                s.J += [(eom(ym // 100, ym % 100), ut, a, '折', ob), (eom(ym // 100, ym % 100), AD if code == FA else code, -a, '折', ob)]
            if zp:
                s.J += [(zp, C_LOSS, r2(bp - done), '固', ob), (zp, code, -(bp if code == FA else r2(bp - done)), '固', ob)] + ([(zp, AD, done, '固', ob)] if code == FA else [])
            s.A.append(dict(i=i, old=old, u=u, mc=x['名称'], code=code, day=day, bp=bp, y0=y0, mon=mon, zp=zp, ut=ut, ob=ob, sl=x.get('数量'), ly=ly, cl=x.get('方法') == '按产量'))

    def journal(s):
        s.F = []; CD = {x['k']: (i, x) for i, x in SIDES.items()}
        for i, x in enumerate(s.T[FL]):
            ob = x.get('对象') if x.get('对象') in s.obs else None; a, b = (KMC.get(x.get(q)) for q in ('借方', '贷方')); m = r2(N(x.get('金额'))); day = x.get('日期')
            if not a or not b or XFER in (a, b) or not s.ok(day):
                continue
            a, b = s.mine(a, ob), s.mine(b, ob); s.post(day, '分', [(a, m), (b, -m)], ob); u = x.get('单位') if x.get('单位') in s.unit else None; cy = s.ucy[u] if u else 0; r = s.rate(cy, day); wy = m if not cy else x['原币'] if x.get('原币') is not None else r2(m / r) if r else 0; s.F.append(dict(day=day, a=a, b=b, m=m, u=u, zy=x.get('摘要'), i=i))
            for k, dr in ((a, 1), (b, -1)):
                if k in CD:
                    n, z = CD[k]; up = z['s'] * dr; s.side(n, u, day, up * wy, 0 if up > 0 else 1, up * m)

    def wagesheet(s):
        out = []
        for i, x in enumerate(s.T[GZ]):
            w = s.staff.get(x.get('姓名')); ym = N(x.get('月份'))
            if not w or not (202001 <= ym <= 209912 and 1 <= ym % 100 <= 12) or eom(ym // 100, ym % 100) < s.start:
                continue
            end = eom(ym // 100, ym % 100); pick = lambda a, b: x[a] if x.get(a) is not None else N(w.get(b)); z = {k: N(x.get(k)) for k in ('计件', '补贴', '扣款', '个税')}; di, gs, qs = pick('改底', '底薪'), pick('个社', '员个社'), pick('公社', '员公社'); yf = r2(di + z['计件'] + z['补贴'] - z['扣款']); ob = x.get('对象') or w.get('员对象'); ob = ob if ob in s.obs else None; ge = z['个税']; cy = s.ccy(w.get('员币')); rt = s.hand(x, cy, end); zo = r2(yf + qs); sf = r2(yf - gs - ge)
            r = dict(z, ym=ym, end=end, w=w['员工'], 底=di, 应发=yf, 个=gs, 公=qs, 实发=sf, 总=zo, i=i, k=s.mine(YT_YG.get(w.get('员用途'), C_ADM), ob), ob=ob, cy=cy, zc=r2(zo * rt), tu=r2(ge * rt), bu=r2((gs + qs) * rt), jz=r2(z['计件'] * rt)); r['su'] = r2(r['zc'] - r['tu'] - r['bu']); out.append(r)
            s.post(end, '薪', [(r['k'], r['zc']), (WG, -r2(r['zc'] - r['tu'])), (TX, -r['tu'])], ob); s.fx(('薪', cy), cy, end, sf, r['su'])
        return out

    # ---------- 发票：照顺序读，遇到认得的表头就换栏位
    def invoice(s, sh):
        out, head, hr, rows = [], None, None, []; al = {**{k: a or FP_HEAD[sh] for k, a in FP_KEYS}}; txt = lambda v: '' if v is None else str(int(v) if isinstance(v, float) and v == int(v) else v).strip()
        for i, x in enumerate(s.T[sh]):
            c = [x.get(f'p{j}') for j in range(1, N_FP + 1)]; col = {k: next((c.index(a) for a in L if a in c), None) for k, L in al.items()}
            if not any(v is not None for v in x.values()):
                continue
            if col['日'] is not None and col['方'] is not None and (col['额'] is not None or col['计'] is not None):
                head, hr = col, i; continue
            if head is None:
                continue
            g = lambda k: c[head[k]] if head[k] is not None else None; no = txt(g('数')) or ('-'.join((txt(g('代')), txt(g('号')))) if txt(g('号')) else ''); d = g('日')
            if isinstance(d, str):
                q = re.match(r'(\d{4})[-/](\d{1,2})[-/](\d{1,2})', d.strip()); d = dt.date(*map(int, q.groups())) if q else None
            elif isinstance(d, dt.datetime):
                d = d.date()
            f = lambda v: N(v) if not isinstance(v, str) else float(re.sub('[,¥]', '', v)) if re.fullmatch(r'\s*-?[\d,¥]*\.?\d+\s*', v) else 0; tax = r2(f(g('税'))); tot = r2(f(g('计')) if head['计'] is not None else f(g('额')) + f(g('税'))); net = r2(f(g('额'))) if head['额'] is not None else r2(tot - tax); who = txt(g('方')); u = who if who in s.unit else next((k for k, z in s.unit.items() if who and z.get('单票') == who), None)
            rows.append(dict(i=i, no=no, hr=hr, base=head['明'] is None, void='作废' in txt(g('态')), day=d, who=who, u=u, net=net, tax=tax, tot=tot))
        gone = {(r['no'], r['base']) for r in rows if r['void']}; base = {r['no'] for r in rows if r['base'] and r['no']}; seen = {}
        for r in rows:
            k = (r['no'], r['base']); r['ok'] = False
            if not r['no']:
                continue
            f = seen.setdefault(k, (r['i'], r['hr']))
            if k in gone:
                continue
            r['ok'] = f[0] == r['i'] if r['base'] else r['no'] not in base and f[1] == r['hr']
            if r['ok'] and s.ok(r['day']):
                out.append(r)
        s.ent[sh] = rows; return out

    # ---------- 凭证：直接从每一笔资料写分录，不看 J，也不看表格
    def vouchers(s, y, m):
        """(逐笔 [(日期, [(科目, 明细, 借, 贷)…])]，每月汇总 [同样的])：逐笔的按 日期、第几张来源、第几行 排。金额 0 的不出"""
        a, b = dt.date(y, m, 1), eom(y, m); on = lambda z: z['day'] is not None and a <= z['day'] <= b; no = '没登记的单位'; ac = lambda n: (s.acc[n]['k'], n); L = []; k0 = 2 if FX else 1; add = lambda z, src, v, d, c: nil(v) or L.append((z['day'], src, z['i'], [(*d, v, 0), (*c, 0, v)])); order = ['资'] + (['汇'] if FX else []) + ['费'] + (['进'] + (['附'] if EXTRA else []) if STOCK else []) + ['固', '分']; P = {k: i for i, k in enumerate(order)}
        for z in s.M:
            if on(z):
                up, dn = ac(z['a']), ac(z['o']) if z['o'] else (z['other'], z['uu']); add(z, P['资'], abs(z['amt']), *((up, dn) if z['amt'] > 0 else (dn, up))); FX and add(z, P['汇'], abs(z['hc']), *((dn, (50, '')) if z['hc'] > 0 else ((50, ''), dn)))
        for z in s.E:
            on(z) and add(z, P['费'], z['amt'], (z['g'], z['ob'] or ''), ac(z['a']) if z['a'] else (AP, z['u'] or no))
        for z in s.G:
            if on(z):
                t = z['t']; d = (z['code'], z['g'] + (' ' + (z['ob'] or '') if OBJ else '')) if t == 10 else (STK, z['g']); t in (2, 3, 10) and add(z, P['进'], z['je'], d, (AP, z['u'] or no)); z['fe'] and add(z, P['附'], z['fe'], (d[0], z['g']), (AP, z['u2'] or no))
        for z in s.A:
            on(z) and not z['old'] and add(z, P['固'], z['bp'], (z['code'], z['mc']), (ZJG, '') if z['ly'] else (AP, z['u'] or no))
        for z in s.F:
            on(z) and add(z, P['分'], z['m'], (z['a'], z['u'] or ''), (z['b'], z['u'] or ''))
        L += [(d, len(order) + n, i, q) for d, n, i, q in s.one(a, b)]; L.sort(key=lambda z: z[:3]); one = [(z[0], [tuple(q) for q in z[3]]) for z in L]
        def book(rows):
            D_, C_ = Co.Counter(), Co.Counter()
            for k, x, d, c in rows:
                D_[k, x] += d; C_[k, x] += c
            Z = [(k, x, r2(v), 0) for (k, x), v in D_.items() if not nil(v)] + [(k, x, 0, r2(v)) for (k, x), v in C_.items() if not nil(v)]; return [(b, Z)] if Z else []
        T = [q for rows in s.tail(a, b) for q in book(rows)]; G = [z for z in s.G if on(z)]
        if WIPS:
            T += book([(WIP, '', z['cx'], 0) for z in G if z['t'] == 8] + [(STK, '', 0, z['cx']) for z in G if z['t'] == 8] + [(STK, '', z['lz'], 0) for z in G] + [(WIP, '', 0, z['lz']) for z in G])
        T += book([(z['code'], '', z['cx'], 0) for z in G if z['t'] != 8] + [(STK, '', 0, z['cx']) for z in G if z['t'] != 8]); W = [z for z in s.W if z['ym'] == y * 100 + m]; T += book([(z['k'], '', z['zc'], 0) for z in W] + [(WG, '', 0, z['zc'] - z['tu']) for z in W] + [(TX, '', 0, z['tu']) for z in W])
        G = [(z, z['mon'].get(y * 100 + m, 0)) for z in s.A]; T += book([(z['ut'], '', q, 0) for z, q in G] + [(AD if z['code'] == FA else z['code'], '', 0, q) for z, q in G]); rows = []
        for z in s.A:
            if z['zp'] and a <= z['zp'] <= b:
                got = z['y0'] + sum(q for ym, q in z['mon'].items() if ym <= y * 100 + m); left = z['bp'] - got; rows += [(C_LOSS, '处置损失', left, 0)] + ([(AD, '', got, 0), (FA, '', 0, z['bp'])] if z['code'] == FA else [(z['code'], '', 0, left)])
        T += book(rows); T += [q for rows in s.tail2(a, b) for q in book(rows)]; nm = lambda k: k[1] if k[0] != '薪' else f'应付工资（{s.cyn(k[1])}）'; V = [z for z in s.rv if a <= z[0] <= b]; T += book([(q, nm(k), d if sg > 0 else 0, d if sg < 0 else 0) for _, k, q, sg, d in V] + [(50, '', max(0, -g), max(0, g)) for g in [r2(sum(sg * d for _, k, q, sg, d in V))]]); net = {k: r2(s.flow(k, a, b)) for k in PLC}; inc = [k for k in PLC if k in INC]; cost = [k for k in PLC if k not in INC]
        T += book([(k, '', -net[k], 0) for k in inc] + [(BNL, '', 0, -sum(net[k] for k in inc))]); T += book([(BNL, '', sum(net[k] for k in cost), 0)] + [(k, '', max(0, -net[k]) if k == 50 else 0, max(0, net[k]) if k == 50 else net[k]) for k in cost])
        if m == 12:
            p = r2(-sum(s.flow(k, dt.date(y, 1, 1), b) for k in PLC)); q = abs(p); T += book([(BNL, '', q, 0), (DIV, '未分配利润', 0, q)] if p > 0 else [(DIV, '未分配利润', q, 0), (BNL, '', 0, q)])
        return one, T

    def bal(s, k, day):
        return sum(j[2] for j in s.idx(k) if j[0] is None or j[0] <= day)

    def flow(s, k, a, b, ob=0):
        """ob：0＝全部，其他＝只算那个对象（None＝公共）"""
        return sum(j[2] for j in s.idx(k) if j[0] is not None and a <= j[0] <= b and (ob == 0 or j[4] == ob))

    def idx(s, k):
        if getattr(s, '_n', -1) != len(s.J):
            s._n, s._x = len(s.J), Co.defaultdict(list); [s._x[j[1]].append(j) for j in s.J]
        return s._x[k]
