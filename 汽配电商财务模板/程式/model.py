"""独立模型：照业务规则一单一单算，不看表格公式。订单怎么算、怎么记账，自己的几张报表怎么比。"""
import collections as Co, datetime as dt
import km
from km import *
import kit_v as V

FEE = [('扣点', C_FEE), ('佣金', C_KOL), ('头程', C_HEAD), ('尾程', C_SHIP), ('操作', C_HAND), ('包装', C_PACK)]


class Model(km.Model):
    def __init__(s, d):
        g = lambda k: [dict(x) for x in rows_of(d, k)]; base = {k: g(k) for k in IK}; s.shop = {}
        for x in base['对象']:
            s.shop.setdefault(x['对象'], x)
        for x in base['货品']:
            x['货归'] = '商品成本'
        base['单位'] += [dict(单位=n, 单类='平台店铺') for n in s.shop]; s.plats = [x['平台'] for x in base['平台']]; s.house = {x['仓库']: x for x in base['仓库']}; s.oem = [x for x in base['代工价'] if x.get('代仓') in s.house and any(x.get('代货') == y['货品'] for y in base['货品']) and isinstance(x.get('代价'), (int, float))]
        cat = {x['类别']: KMC.get(x.get('归到'), 0) for x in reversed(base['类别'])}; own = lambda x: {**x, '单位': x.get('对象') if x.get('对象') in s.shop else None}; T = dict(d['表'])
        T[ZJ] = [own(x) if cat.get(x.get('类别')) == PLA else x for x in T[ZJ]]; T[FL] = [own(x) if PLA in (KMC.get(x.get('借方')), KMC.get(x.get('贷方'))) else x for x in T[FL]]
        super().__init__({**d, '基础': base, '表': T, '往来期初': list(d.get('往来期初', [])) + [(n, {'平台货款': N(x.get('象初'))}) for n, x in s.shop.items()]})

    def kind(s, w):
        return {'代工直发': 3, '海外仓': 2}.get(s.house[w].get('仓类'), 1) if w else 0

    def outs(s):
        """每一行先算数量、收入、费用；卖库存的回传给移动加权"""
        s.D, seen = [], set(); num = lambda v: str(int(v)) if isinstance(v, float) and v == int(v) else str(v)
        for i, x in enumerate(s.T[DD]):
            if not any(v is not None for v in x.values()) or not s.ok(x.get('日期')):
                continue
            ob = x.get('对象') if x.get('对象') in s.shop else None; g = x.get('货品') if x.get('货品') in s.items else None; w = x.get('仓库') if x.get('仓库') else s.shop[ob].get('象仓') if ob else None; w = w if w in s.house else None; k = s.kind(w); q, th = N(x.get('数量')), N(x.get('退数')); no = num(x['单号']).strip() if x.get('单号') not in (None, '') else ''; S, W, G = s.shop.get(ob, {}), s.house.get(w, {}), s.items.get(g, {})
            first = False
            if q > 0 and w:                                         # 每单的钱：同店、同单号、同仓、同一天只收一次；没单号的每行都收
                p = (ob, no, w, x['日期']); first = not no or p not in seen
            if q > 0 and no:
                seen.add((ob, no, w, x['日期']))
            cj, tk = r2(N(x.get('成交'))), r2(N(x.get('退款'))); sr = r2(cj - tk); net = r2(q - th, 4); per = max(0, q); u = W.get('仓单') if W.get('仓单') in s.unit else None
            z = dict(x, i=i, day=x['日期'], ob=ob, g=g, w=w, k=k, q=q, th=th, net=net, cj=cj, tk=tk, sr=sr, first=first, no=no, u=u); kol = G.get('商佣') if G.get('商佣') is not None else S.get('象佣')
            auto = dict(扣点=sr * N(S.get('象扣')), 佣金=sr * N(kol), 头程=net * N(W.get('件头')), 尾程=first * N(W.get('单运')) + per * (N(W.get('件运')) + (N(G.get('件加')) if w else 0)), 操作=first * N(W.get('单操')) + per * N(W.get('件操')), 包装=first * N(W.get('单包')))
            for a, b in zip(('扣点', '佣金', '头程', '尾程', '操作', '包装'), ('扣改', '佣改', '头改', '尾改', '操改', '包改')):
                z[a] = r2(N(x[b]) if x.get(b) is not None else auto[a])
            if k == 3:                                              # 代工直发：这一天以前最后一次的代工价
                L = [(p.get('代起') or dt.date(1900, 1, 1), j, p['代价']) for j, p in enumerate(s.oem) if p['代仓'] == w and p['代货'] == g and (p.get('代起') or dt.date(1900, 1, 1)) <= z['day']]; top = max((a for a, _, _ in L), default=None); z['cb'] = r2(net * (N(x['成改']) if x.get('成改') is not None else next(c for a, _, c in L if a == top) if L else N(G.get('货参'))))
            s.D.append(z)
        s.days = [z['day'] for z in s.D]; return [(DD, z['i'], z['day'], z['w'], z['g'], z['net']) for z in s.D if z['g'] and z['w'] and z['k'] != 3]

    def biz(s):
        for z in s.D:
            z['cb'] = cb = z['cb'] if z['k'] == 3 else s.cb.get((DD, z['i']), 0); z['lr'] = r2(z['sr'] - cb - sum(z[a] for a, _ in FEE)); z['ys'] = r2(z['sr'] - z['扣点'] - z['佣金']); ship = r2(z['尾程'] + z['操作']); z['kc'] = 0 if z['k'] == 3 else cb; z['qf'] = r2((cb if z['k'] == 3 else 0) + (ship if z['u'] else 0)); z['yt'] = r2(z['头程'] + z['包装'] + (0 if z['u'] else ship)); day = z['day']
            s.post(day, '单', [(PLA, z['ys']), (C_BACK, z['tk']), (C_SALE, -z['cj']), (C_FEE, z['扣点']), (C_KOL, z['佣金'])], z['ob']); s.post(day, '单', [(C_GOODS, cb), (C_HEAD, z['头程']), (C_SHIP, z['尾程']), (C_HAND, z['操作']), (C_PACK, z['包装']), (STK, -z['kc']), (AP, -z['qf']), (EST, -z['yt'])], z['ob'])
            s.side(3, z['ob'], day, z['ys'], 0); z['qf'] and s.side(2, z['u'], day, z['qf'], 0); s.due(1, day, z['ob'], z['sr']); s.due(2, day, z['u'], z['qf'])

    def tail(s, a, b):
        D_ = [z for z in s.D if a <= z['day'] <= b]; no = '没登记的单位'
        return [[(PLA, z['ob'] or no, z['ys'], 0) for z in D_] + [(C_FEE, '', z['扣点'], 0) for z in D_] + [(C_KOL, '', z['佣金'], 0) for z in D_] + [(C_BACK, '', z['tk'], 0) for z in D_] + [(C_SALE, '', 0, z['cj']) for z in D_],
                [(C_GOODS, '', z['cb'], 0) for z in D_] + [(k, '', z[n], 0) for z in D_ for n, k in FEE[2:]] + [(STK, '', 0, z['kc']) for z in D_] + [(AP, z['u'] or no, 0, z['qf']) for z in D_] + [(EST, '', 0, z['yt']) for z in D_]]


def rate(a, b):
    return a / b if b > 0 else 0


def entry(c, m):
    for z in m.D:
        r = T0 + z['i']; q = lambda k: f'{C[DD][k]}{r}'
        for k, v in (('收入', z['sr']), ('成本', z['cb']), ('利润', z['lr']), ('利率', z['lr'] / z['sr'] if z['sr'] > 0 else '')) + tuple((a, z[a]) for a, _ in FEE):
            c.eq(DD, q(k), v, k, .0002 if k == '利率' else .011)


def select(k, m, bk):
    """自己几张表的四组选法"""
    ob = m.obs[k % len(m.obs)] if m.obs else None; w = m.whs[k % len(m.whs)] if m.whs else None; last = max(m.days, default=m.start); d1 = m.start + (last - m.start) // 3; per = ['本月', '本年累计', '本年累计', '本月'][k]; od = next((z['no'] for z in m.D if z['no'] and z['tk']), '') if k == 3 else None
    L = [dict(从=None, 到=None, 店=None, 仓=None, 看='全部', 排='按日期'), dict(从=d1, 到=last, 店=ob, 仓=None, 看='只看亏本的', 排='亏得多的在前面'), dict(从=m.start, 到=last, 店=None, 仓=w, 看='只看利润低的', 排='亏得多的在前面'), dict(从=None, 到=None, 店=None, 仓=None, 看='全部' if od else '只看有退款的', 排='按日期')][k]; m.sel = dict(L, 单=od or None, 期=per, 商店=[None, ob, None, ob][k], 商仓=[None, None, w, None][k], 台店=ob, 月=['订单利润', '实际收入', '卖出件数', '订单利润'][k])
    q = m.sel; pf = bk.pf['sel']; return {('订单利润', 'B3'): q['从'], ('订单利润', 'E3'): q['到'], ('订单利润', 'G3'): q['店'], ('订单利润', 'J3'): q['仓'], ('订单利润', 'B4'): q['单'], ('订单利润', 'G4'): q['看'], ('订单利润', 'J4'): q['排'], ('商品利润', 'B3'): per, ('商品利润', 'G3'): q['商店'], ('商品利润', 'J3'): q['商仓'], ('仓库分析', 'B3'): per, ('平台对账', 'B3'): per, ('平台对账', pf): ob, ('店铺利润', bk.sm['q']): q['月'], ('首页', 'E4'): per}


SUM = dict(sl='q', jl='net', sr='sr', cb='cb', tc='头程', kd='扣点', yj='佣金', yf='尾程', cz='操作', bz='包装', lr='lr', cj='cj', tk='tk')


def compare(c, w, m, sel, bk):
    q = m.sel; line = m.par['利线']; t = lambda L, k: sum(z[SUM[k]] for z in L); a, b = w.span(q['期']); P = [z for z in m.D if a <= z['day'] <= b]
    # 订单利润
    ws = '订单利润'; lo = q['从'] or (m.start if q['单'] else w.beg); hi = q['到'] or (dt.date(2060, 1, 1) if q['单'] else max(w.end, q['从'] or w.end)); hit = {'全部': lambda z: True, '只看亏本的': lambda z: z['lr'] < 0, '只看利润低的': lambda z: z['sr'] > 0 and z['lr'] < r2(z['sr'] * line, 6), '只看有退款的': lambda z: z['tk'] != 0}[q['看']]
    L = [z for z in m.D if lo <= z['day'] <= hi and (not q['店'] or z['ob'] == q['店']) and (not q['仓'] or z['w'] == q['仓']) and (not q['单'] or z['no'] == q['单']) and hit(z)]; L.sort(key=lambda z: (z['day'], z['i']) if q['排'] == '按日期' else (z['lr'], z['i'])); K = ['jl', 'sr', 'cb', 'tc', 'kd', 'yj', 'yf', 'cz', 'bz', 'lr']
    for x, k in zip('GHIJKLMNOP', K):
        c.eq(ws, f'{x}7', t(L, k), f'合计 {k}', .05)
    for n, z in enumerate(L[:500]):
        r = 8 + n; c.eq(ws, f'C{r}', z['ob'] or '（没登记）'); c.eq(ws, f'D{r}', z['no'], '订单号'); c.eq(ws, f'E{r}', z['g'] or '（没登记）'); c.eq(ws, f'R{r}', z['i'] + T0, '第几行')
        for x, k in zip('GHIJKLMNOP', K):
            c.eq(ws, f'{x}{r}', z[SUM[k]], k)
    len(L) < 500 and c.eq(ws, f'D{8 + len(L)}', '', '多出来的行')
    # 店铺利润：每店每月
    ws = '店铺利润'; A = bk.sm['a']; mon = {k: [z for z in m.D if w.month(k)[0] <= z['day'] <= w.month(k)[1]] if k <= w.mo else [] for k in range(1, 13)}; am = {'订单利润': 'lr', '实际收入': 'sr', '卖出件数': 'jl'}[q['月']]
    for n, o in enumerate(m.obs + [None]):
        r = A + (n if o else N_OB); [c.eq(ws, f'{CL(2 + k)}{r}', t([z for z in mon[k] if z['ob'] == o], am), f'{o} {k}月') for k in range(1, 13)]
    if am == 'lr':
        [c.eq(ws, f'{CL(2 + k)}{bk.sm["tot"] + 2}', -sum(w.flow(x, *w.month(k)) for x in REV + COST) if k <= w.mo else 0, f'毛利 {k}月', .05) for k in range(1, 13)]
    # 商品利润
    ws = '商品利润'; ob, wh = q['商店'], q['商仓']; R = []; fee = {}
    for o in m.obs:
        s = sum(z['sr'] for z in P if z['ob'] == o); e = r2(w.flow(C_SELL, a, b, o)); fee[o] = e / s if s > 0 else 0
    F = [z for z in P if (not ob or z['ob'] == ob) and (not wh or z['w'] == wh)]; ad = lambda L: sum(z['sr'] * fee[z['ob']] for z in L if z['ob']); near = w.end - dt.timedelta(30)
    sg = {1: 1, 2: 1, 3: -1, 4: -1, 5: 1, 6: -1, 7: 0}
    for n, g in enumerate(m.items):
        G = [z for z in F if z['g'] == g]; X = [z for z in m.G if z['g'] == g and (z['day'] is None or z['day'] <= w.end)]; kq = r2(sum(sg[z['t']] * z['n'] for z in X if not wh or z['w1'] == wh) + sum(z['n'] for z in X if z['t'] == 6 and (not wh or z['w2'] == wh)) - sum(z['net'] for z in m.D if z['g'] == g and z['k'] in (1, 2) and z['day'] <= w.end and (not wh or z['w'] == wh)), 4); q30 = r2(sum(z['net'] for z in m.D if z['g'] == g and near < z['day'] <= w.end and (not ob or z['ob'] == ob) and (not wh or z['w'] == wh)), 4)
        v = {k: r2(t(G, k), 4 if k == 'sl' else 2) for k in ('sl', 'cj', 'tk', 'sr', 'cb', 'tc', 'kd', 'yj', 'yf', 'cz', 'bz', 'lr')}; v['th'] = r2(sum(z['th'] for z in G), 4); v['gg'] = r2(ad(G))
        if any(v.values()) or kq or q30:
            R.append((v['lr'] - (n + 1) / 1e6, g, v, kq, q30))
    R.sort(key=lambda x: -x[0]); tot = {k: t(F, k) for k in ('sl', 'cj', 'tk', 'sr', 'cb', 'tc', 'kd', 'yj', 'yf', 'cz', 'bz', 'lr')}; tot['th'] = sum(z['th'] for z in F); tot['gg'] = ad(F)
    for r, g, v, kq, q30 in [(5, None, tot, None, None)] + [(6 + n, *x[1:]) for n, x in enumerate(R)]:
        g and c.eq(ws, f'A{r}', g); tol = .02 if g else .06
        for x, y in zip('CDEFGHIJKLMNO', (v['sl'], v['th'], rate(v['tk'], v['cj']), v['sr'], v['cb'], v['tc'], v['kd'] + v['yj'], v['yf'] + v['cz'] + v['bz'], v['lr'], rate(v['lr'], v['sr']) if v['sr'] > 0 else '', v['gg'], v['lr'] - v['gg'], rate(v['lr'] - v['gg'], v['sr']) if v['sr'] > 0 else '')):
            c.eq(ws, f'{x}{r}', y, f'{g} {x}', .001 if x in 'ELO' else tol)
        if g:
            c.eq(ws, f'P{r}', kq, g + ' 库存'); c.eq(ws, f'Q{r}', q30, g + ' 30天'); c.eq(ws, f'R{r}', r2(kq / q30 * 30, 0) if kq > 0 and q30 > 0 else '', g + ' 几天')
    c.eq(ws, f'A{6 + len(R)}', '', '多出来的行')
    # 仓库分析
    ws = '仓库分析'; one = lambda L: (sum(z['first'] for z in L), t(L, 'jl'), t(L, 'sr'), t(L, 'cb'), t(L, 'tc'), t(L, 'kd') + t(L, 'yj'), t(L, 'yf'), t(L, 'cz'), t(L, 'bz'), t(L, 'lr'))
    for r, L in [(7, [z for z in P if z['k'] == 1]), (8, [z for z in P if z['k'] == 2]), (9, [z for z in P if z['k'] == 3]), (10, [z for z in P if z['k'] == 0]), (11, P)]:
        v = one(L); [c.eq(ws, f'{x}{r}', y, f'仓库类型 {r - 6} {x}', .06) for x, y in zip('BCDFGHIJKL', v)]; c.eq(ws, f'M{r}', rate(v[9], v[2]), '利润率', .0002); r != 10 and [c.eq(ws, f'{x}{r + 8 if r < 11 else 18}', v[i] / v[2] * 100 if v[2] > 0 else 0, f'每100元 {x}') for x, i in zip('BCDEFGH', (3, 4, 5, 6, 7, 8, 9))]
    days = (b - (a if q['期'] == '本月' else dt.date(w.y, 1, 1))).days + 1; iv = lambda z: -z['yk'] if z['t'] == 6 else z['je'] + z['fe'] + z['lz'] - z['cx']
    for n, h in enumerate(m.whs):
        r = 22 + n; L = [z for z in P if z['w'] == h]; X = [z for z in m.G if (z['day'] is None or z['day'] <= w.end)]; S = [z for z in m.D if z['w'] == h and z['k'] in (1, 2) and z['day'] <= w.end]; v = one(L); kq = sum(sg[z['t']] * z['n'] for z in X if z['w1'] == h) + sum(z['n'] for z in X if z['t'] == 6 and z['w2'] == h) - sum(z['net'] for z in S if z['g']); je = sum(iv(z) for z in X if z['w1'] == h) + sum(z['yk'] + z['fe'] - z['cx'] for z in X if z['t'] == 6 and z['w2'] == h) - sum(z['kc'] for z in S); out = sum(z['kc'] for z in L)
        c.eq(ws, f'A{r}', h); [c.eq(ws, f'{x}{r}', y, f'{h} {x}', .03) for x, y in zip('CDEFHJK', (v[0], v[1], v[2], v[9], sum(z['lr'] < 0 for z in L), kq, je))]; c.eq(ws, f'L{r}', r2(r2(je) / r2(out) * days, 0) if je > .004 and out > .004 else 0, f'{h} 够卖几天', 1.01); c.eq(ws, f'I{r}', r2((v[6] + v[7] + v[8]) / v[1]) if v[1] > 0 else 0, f'{h} 每件运费')
    c.text(ws, f'A{23 + N_WH}', '✔')
    # 平台对账
    ws = '平台对账'
    def before(o, a):
        return sum(v for d, v, f in (m.P[3].get(o, []) if o else m.lost[3]) if d is None or d < a)
    adj = [(z['day'], z['u'], sum(s_ * z['m'] for k_, s_ in ((z['a'], 1), (z['b'], -1)) if k_ == PLA)) for z in m.F if PLA in (z['a'], z['b'])]; got = [(z['day'], z['u'], z['jb']) for z in m.M if z['k'] == PLA]
    def row(o, a, b):
        D_ = [z for z in m.D if z['ob'] == o and a <= z['day'] <= b]; v = [before(o, a), t(D_, 'cj'), t(D_, 'tk'), t(D_, 'kd'), t(D_, 'yj')]; v.append(v[1] - v[2] - v[3] - v[4]); v += [sum(x for d, u, x in got if u == o and a <= d <= b), sum(x for d, u, x in adj if u == o and a <= d <= b)]; v.append(v[0] + v[5] - v[6] + v[7]); return [r2(x) for x in v]
    order = sorted(range(len(m.obs)), key=lambda i: ((m.plats.index(m.shop[m.obs[i]].get('象台')) + 1 if m.shop[m.obs[i]].get('象台') in m.plats else 99), i)); PT = Co.defaultdict(lambda: [0] * 9)
    for r, o in [(8 + n, m.obs[i]) for n, i in enumerate(order)] + [(8 + N_OB, None)]:
        v = row(o, a, b); o and c.eq(ws, f'B{r}', o); [c.eq(ws, f'{x}{r}', y, f'{o} {x}', .02) for x, y in zip('CDEFGHIJK', v)]; new = sum(z['ys'] for z in m.D if z['ob'] == o and near < z['day'] <= w.end); c.eq(ws, f'L{r}', max(0, v[8] - max(0, new)), f'{o} 超过30天', .02)
        if o:
            g = PT[m.shop[o].get('象台')]; [g.__setitem__(i, g[i] + y) for i, y in enumerate(v)]
    for n, p in enumerate(m.plats):
        r = bk.pf['p'] + n; c.eq(ws, f'A{r}', p); [c.eq(ws, f'{x}{r}', y, f'{p} {x}', .05) for x, y in zip('CDEFGHIJK', PT[p])]; c.eq(ws, f'M{r}', sum(z['lr'] for z in P if z['ob'] and m.shop[z['ob']].get('象台') == p), f'{p} 利润', .05)
    for k in range(1, 13):
        v = row(q['台店'], *w.month(k)) if k <= w.mo and q['台店'] else [0] * 9; [c.eq(ws, f'{x}{bk.pf["m"] + k - 1}', y, f'{q["台店"]} {k}月 {x}', .02) for x, y in zip('CDEFGHIJK', v)]
    c.text(ws, bk.pf_ok.split('$')[1] + bk.pf_ok.split('$')[2], '✔')
    # 首页看板：大数字、图表用的数
    board(c, w, m, bk, P, a, b)


def board(c, w, m, bk, P, a, b):
    t = lambda L, *k: sum(z[SUM[x]] for z in L for x in k); mon = lambda y, k: [z for z in m.D if (z['day'].year, z['day'].month) == (y, k)]; now, up = mon(w.y, w.mo), mon(w.y - (w.mo == 1), (w.mo - 2) % 12 + 1); yr = [z for z in m.D if z['day'].year == w.y and z['day'] <= w.end]; net = lambda k: -sum(m.flow(x, *w.month(k)) for x in PLC); A, B2 = bk.tl; end = lambda k: m.bal(k, w.end)
    for x, v in zip('BDFHJL', (t(now, 'sr'), t(now, 'lr'), rate(t(now, 'lr'), t(now, 'sr')), net(w.mo), sum(z['first'] for z in now), end(PLA))):
        c.eq('首页', f'{x}{A}', v, '大数字 ' + x, .001 if x == 'F' else .06)
    for x, v in zip('BDFHJL', (sum(end(k) for k in (XJ, CASH, QT, PLAT)), end(STK), None, rate(t(now, 'lr'), sum(z['first'] for z in now)), rate(t(now, 'tk'), t(now, 'cj')), sum(z['lr'] < 0 for z in now))):
        v is not None and c.eq('首页', f'{x}{B2}', v, '小数字 ' + x, .001 if x == 'J' else .06)
    n = lambda v: format(int(abs(v) + .5 + 1e-9), ',') if v >= 0 else '-' + format(int(abs(v) + .5 + 1e-9), ',')
    for x, p, y in (('B', t(up, 'sr'), t(yr, 'sr')), ('D', t(up, 'lr'), t(yr, 'lr'))):
        s = str(c.v('首页', f'{x}{A + 1}')); s1, _, s2 = s.rpartition(' '); c.n += 1; (s1.endswith('本年') and s2 in ((n(r2(y)),) if abs(y) >= .005 else ('0', '—')) and ('—' in s1) == (p <= .004)) or c.bad.append((c.tag, '首页', f'{x}{A + 1}', s, n(y)))
    ws = '_看板'; got = lambda k: sum(z['jb'] for z in m.M if z['k'] == PLA and w.month(k)[0] <= z['day'] <= w.month(k)[1])
    for k in range(1, 13):
        L = mon(w.y, k) if k <= w.mo else []; [c.eq(ws, f'{x}{4 + k}', v, f'{k}月 {x}', .06) for x, v in zip('BCDEF', (t(L, 'sr'), t(L, 'lr'), net(k), sum(z['ys'] for z in L), got(k)) if k <= w.mo else [0] * 5)]
    for i in range(4):
        L = [z for z in P if i == 3 or z['k'] == i + 1]; s = t(L, 'sr'); c.eq(ws, f'B{20 + i}', s, '仓库类型', .06); [c.eq(ws, f'{x}{20 + i}', t(L, *ks) / s * 100 if s > .004 else 0, f'每100元 {x}', .11) for x, ks in zip('CDEFG', (('cb',), ('tc',), ('kd', 'yj'), ('yf', 'cz', 'bz'), ('lr',)))]
    def top(names, key, n, r0, more=None):
        R = []
        for i, o in enumerate(names):
            L = [z for z in P if z[key] == o]; v, s = r2(t(L, 'lr')), r2(t(L, 'sr')); e = r2(w.flow(C_SELL, a, b, o)) if more else 0
            if v or e or (more and s):
                R.append((v - (i + 1) / 1e6, o, v, r2(v - e)))
        R.sort(key=lambda x: -x[0])
        for j in range(n):
            o = R[j] if j < len(R) else (0, '', 0, 0); c.eq(ws, f'A{r0 + j}', o[1], f'第 {j + 1} 名'); c.eq(ws, f'B{r0 + j}', o[2], f'第 {j + 1} 名 利润', .02); more and c.eq(ws, f'C{r0 + j}', o[3], f'第 {j + 1} 名 扣广告后', .02)
    top(m.obs, 'ob', 8, 27, True); top(m.items, 'g', 10, 60)

