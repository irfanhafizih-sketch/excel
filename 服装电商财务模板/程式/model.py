"""独立模型：照业务规则一单一单算，不看表格公式。订单怎么算、怎么记账，外币怎么冲，自己的几张报表怎么比。"""
import collections as Co, datetime as dt
import km
from km import *
import kit_v as V

FEE = [('扣点', C_FEE), ('手续', C_PAY), ('罚款', C_FINE), ('国际', C_INTL), ('快递', C_SHIP), ('操作', C_HAND), ('包装', C_PACK)]
sku = lambda x: '-'.join(str(x[k]).strip() for k in ('款号', '颜色', '尺码') if x.get(k) not in (None, ''))
BLACK = dt.date(1900, 1, 1)


class Model(km.Model):
    def __init__(s, d):
        g = lambda k: [dict(x) for x in rows_of(d, k)]; base = {k: g(k) for k in IK}; s.shop = {}
        for x in base['对象']:
            s.shop.setdefault(x['对象'], x)
        for x in base['货品']:
            x['货品'], x['货归'] = sku(x), '商品成本'
        first = {}
        for x in base['货品']:                                      # 同一个 SKU 有两行，用上面那一行
            first.setdefault(x['货品'], x)
        base['货品'] = list(first.values()); base['单位'] += [dict(单位=n, 单类='平台店铺') for n in s.shop]; s.plats = [x['平台'] for x in base['平台']]; s.mode = {x['平台']: MODE.index(x['台式']) + 1 if x.get('台式') in MODE else 3 for x in base['平台']}; s.house = {x['仓库']: x for x in base['仓库']}; ks = {x['款号'] for x in base['货品']}; s.oem = [x for x in base['代发价'] if x.get('代仓') in s.house and x.get('代款') in ks and isinstance(x.get('代价'), (int, float))]
        cat = {x['类别']: KMC.get(x.get('归到'), 0) for x in reversed(base['类别'])}; own = lambda x: {**x, '单位': x.get('对象') if x.get('对象') in s.shop else None}; T = dict(d['表'])
        T[ZJ] = [own(x) if cat.get(x.get('类别')) == PLA else x for x in T[ZJ]]; T[FL] = [own(x) if PLA in (KMC.get(x.get('借方')), KMC.get(x.get('贷方'))) else x for x in T[FL]]
        super().__init__({**d, '基础': base, '表': T, '往来期初': list(d.get('往来期初', [])) + [(n, {'平台货款': N(x.get('象初'))}) for n, x in s.shop.items()]})

    cyn = lambda s, t: CCY.index(t) + 1 if t in CCY else 0
    ismat = lambda s, g: s.items[g].get('货种') == KIND[1]
    def kind(s, w):
        return {WT[2]: 3, WT[1]: 2}.get(s.house[w].get('仓类'), 1) if w else 0

    def outs(s):
        """每一行先算数量、收入、费用；卖库存的回传给移动加权"""
        s.D, seen = [], set(); num = lambda v: str(int(v)) if isinstance(v, float) and v == int(v) else str(v)
        for i, x in enumerate(s.T[DD]):
            if not any(v is not None for v in x.values()) or not s.ok(x.get('日期')):
                continue
            ob = x.get('对象') if x.get('对象') in s.shop else None; g = x.get('货品') if x.get('货品') in s.items else None; w = x.get('仓库') if x.get('仓库') else s.shop[ob].get('象仓') if ob else None; w = w if w in s.house else None; k = s.kind(w); q, th = N(x.get('数量')), N(x.get('退数')); no = num(x['单号']).strip() if x.get('单号') not in (None, '') else ''; S, W, G = s.shop.get(ob, {}), s.house.get(w, {}), s.items.get(g, {}); day = x['日期']; ku = x.get('单位') if x.get('单位') in s.unit else None
            p = (ob, no, w, day); first = 0                         # 每单的钱：填了几单照填的；同店、同单号、同仓、同一天只收一次；没单号的每行都收
            if q > 0 and w:
                first = N(x['单数']) if x.get('单数') is not None else 1 if not no or p not in seen else 0
            if q > 0 and no:
                seen.add(p)
            cy = s.cyn(x['币改'] if x.get('币改') else S.get('象币')); rt = 1 if not cy else N(x['汇改']) if x.get('汇改') is not None else s.rate(cy, day); f1 = s.mode.get(S.get('象台'), 3) == 1; c0 = r2(N(x['成交'])) if x.get('成交') is not None else r2(max(0, q) * N(G.get('供价'))) if f1 else 0; tk, fa = r2(N(x.get('退款'))), r2(N(x.get('罚')))
            kf, sf = (r2(N(x[a]) if x.get(a) is not None else (c0 - tk) * N(S.get(b))) for a, b in (('扣改', '象扣'), ('手改', '象手'))); per = max(0, q); u = W.get('仓单') if W.get('仓单') in s.unit else None
            z = dict(x, i=i, day=day, ob=ob, g=g, st=G.get('款号'), mat=G.get('货种') == KIND[1], w=w, k=k, q=q, th=th, net=r2(q - th, 4), cj=r2(c0 * rt), tk=r2(tk * rt), first=first, no=no, u=u, ku=ku, cy=cy, rt=rt, yb=r2(c0 - tk - kf - sf - fa), 扣点=r2(kf * rt), 手续=r2(sf * rt), 罚款=r2(fa * rt)); z['sr'] = r2(z['cj'] - z['tk']); z['ys'] = r2(z['sr'] - z['扣点'] - z['手续'] - z['罚款'])
            auto = dict(国际=per * N(S.get('象际')), 快递=first * N(W.get('单运')) + per * N(W.get('件运')), 操作=first * N(W.get('单操')) + per * N(W.get('件操')), 包装=first * N(W.get('单包')) + per * N(W.get('件包')))
            for a, b in zip(('国际', '快递', '操作', '包装'), ('际改', '快改', '操改', '包改')):
                z[a] = r2(N(x[b]) if x.get(b) is not None else auto[a])
            if k == 3:                                              # 工厂代发：这一天以前最后一次的代发价
                L = [(p.get('代起') or BLACK, j, p['代价']) for j, p in enumerate(s.oem) if p['代仓'] == w and g and p['代款'] == G['款号'] and (p.get('代起') or BLACK) <= day]; top = max((a for a, _, _ in L), default=None); z['cb'] = r2(z['net'] * (N(x['成改']) if x.get('成改') is not None else next(c for a, _, c in L if a == top) if L else N(G.get('货参'))))
            s.D.append(z)
        s.days = [z['day'] for z in s.D]; return [(DD, z['i'], z['day'], z['w'], z['g'], z['net']) for z in s.D if z['g'] and z['w'] and z['k'] != 3]

    def fxsim(s):
        """外币：每个外币账户、每家外币欠款各一个（原币, 人民币），照日期一笔一笔走，算每一笔出账、冲欠款用的汇率"""
        s.use, A, R, L = {}, {}, {}, sorted((z['day'], z['i'], z) for z in s.D if z['cy']); at = 0
        for a, x in s.acc.items():
            x['cy'] and A.__setitem__(a, [x['oy'], x['op']])
        qc = Co.Counter()
        for u, x in s.d.get('往来期初', []):
            qc[u] += N(x.get('应收'))
        for n, x in s.shop.items():
            if x.get('象原') and s.cyn(x.get('象币')):
                R[2, n, s.cyn(x['象币'])] = [N(x['象原']), N(x.get('象初'))]
        for n, x in s.unit.items():
            if x.get('单原') and s.cyn(x.get('单币')):
                R[1, n, s.cyn(x['单币'])] = [N(x['单原']), r2(qc[n])]
        def avg(P, x, rt):
            q, v = P; return v / q if abs(x) <= abs(q) else (v + (x - q) * rt) / x
        rows = sorted((x['日期'], i) for i, x in enumerate(s.T[ZJ]) if x.get('账户') in s.acc and s.ok(x.get('日期')))
        for day, i in rows:
            while at < len(L) and L[at][0] <= day:                  # 这一天以前（含当天）的订单先记
                z = L[at][2]; at += 1; key = (1, z['ku'], z['cy']) if z['ku'] else (2, z['ob'], z['cy'])
                if key[1]:
                    P = R.setdefault(key, [0, 0]); P[0], P[1] = r2(P[0] + z['yb']), r2(P[1] + z['ys'])
            x = s.T[ZJ][i]; a = x['账户']; k = s.cat.get(x.get('类别'), (None, 0))[1]; cy = s.acc[a]['cy']; o = x.get('对方') if k == XFER and x.get('对方') in s.acc else None; dc = s.acc[o]['cy'] if o else 0; rt = N(x['汇率']) if x.get('汇率') is not None else s.rate(max(cy, dc), day); I, U = N(x.get('收入')), N(x.get('支出')); hand = x.get('冲汇'); old = 0
            if cy:
                P = A[a]
                if k == 50:
                    P[1] = r2(P[1] + I - U)
                elif k == XFER:
                    old = hand if hand is not None else rt if P[0] <= 0 or P[1] <= 0 or U <= 0 else avg(P, U, rt); P[0], P[1] = r2(P[0] + I - U), r2(P[1] + r2(I * rt) - r2(U * old))
                else:
                    P[0], P[1] = r2(P[0] + I - U), r2(P[1] + r2(I * rt) - r2(U * rt))
                key = (1, x['单位'], cy) if k == AR and x.get('单位') in s.unit else (2, x['单位'], cy) if k == PLA and x.get('单位') in s.unit else None
                if key:
                    P = R.setdefault(key, [0, 0]); n = I - U; old = hand if hand is not None else rt if P[0] * n <= 0 else avg(P, n, rt); old = old if old > 0 else rt; P[0], P[1] = r2(P[0] - n), r2(P[1] - r2(n * old))
            if dc:                                                  # 转进外币账户
                Q = A[o]; r = rt if cy else 1; Q[0] = r2(Q[0] + (U - I if dc == cy else r2((U - I) * r / max(1e-6, rt)))); Q[1] = r2(Q[1] + r2(U * r) - r2(I * r))
            s.use[id(x)] = old
        s.FA = A
        while at < len(L):
            z = L[at][2]; at += 1; key = (1, z['ku'], z['cy']) if z['ku'] else (2, z['ob'], z['cy'])
            if key[1]:
                P = R.setdefault(key, [0, 0]); P[0], P[1] = r2(P[0] + z['yb']), r2(P[1] + z['ys'])
        s.FR = R

    def money(s):
        s.fxsim(); super().money()

    def old_rate(s, x, rt):
        v = s.use.get(id(x), 0); return v if v > 0 else rt

    def biz(s):
        for z in s.D:
            z['cb'] = cb = z['cb'] if z['k'] == 3 else s.cb.get((DD, z['i']), 0); z['lr'] = r2(z['sr'] - cb - sum(z[a] for a, _ in FEE)); ship = r2(z['快递'] + z['操作']); z['kc'] = 0 if z['k'] == 3 else cb; z['qf'] = r2((cb if z['k'] == 3 else 0) + (ship if z['u'] else 0)); z['yt'] = r2(z['国际'] + z['包装'] + (0 if z['u'] else ship)); day = z['day']; z['who'] = z['ku'] or z['ob']; e, k = (1, AR) if z['ku'] else (3, PLA)
            s.post(day, '单', [(k, z['ys']), (C_BACK, z['tk']), (C_SALE, -z['cj'])] + [(c, z[a]) for a, c in FEE[:3]], z['ob']); s.post(day, '单', [(C_GOODS, cb)] + [(c, z[a]) for a, c in FEE[3:]] + [(STK, -z['kc']), (AP, -z['qf']), (EST, -z['yt'])], z['ob'])
            s.side(e, z['who'], day, z['ys'], 0); z['qf'] and s.side(2, z['u'], day, z['qf'], 0); s.due(1, day, z['who'], z['sr']); s.due(2, day, z['u'], z['qf'])

    def vouchers(s, y, m):
        """汇兑差额：亏的写成 借汇兑损益 贷往来（底子是红字）"""
        one, tail = super().vouchers(y, m); neg = Co.Counter()
        for z in s.M:
            if z['hc'] < 0 and z['day'].year == y and z['day'].month == m: neg[z['day'], r2(z['hc'])] += 1
        L = []
        for d, q in one:
            v = r2(q[0][2])
            if len(q) == 2 and v < 0 and q[1][0] == 50 and q[1][1] == '' and neg[d, v] > 0:
                neg[d, v] -= 1; q = [(50, '', -v, 0), (*q[0][:2], 0, -v)]
            L.append((d, q))
        return L, tail

    def tail(s, a, b):
        D_ = [z for z in s.D if a <= z['day'] <= b]; no = '没登记的单位'
        return [[(PLA, z['ob'] or no, z['ys'], 0) if not z['ku'] else (AR, '外贸、批发客户（明细看应收应付）', z['ys'], 0) for z in D_] + [(k, '', z[n], 0) for z in D_ for n, k in FEE[:3]] + [(C_BACK, '', 0, -z['tk']) for z in D_] + [(C_SALE, '', 0, z['cj']) for z in D_],
                [(C_GOODS, '', z['cb'], 0) for z in D_] + [(k, '', z[n], 0) for z in D_ for n, k in FEE[3:]] + [(STK, '', 0, z['kc']) for z in D_] + [(AP, z['u'] or no, 0, z['qf']) for z in D_] + [(EST, '', 0, z['yt']) for z in D_]]


def rate(a, b):
    return a / b if b > 0 else 0


def entry(c, m):
    for z in m.D:
        r = T0 + z['i']; q = lambda k: f'{C[DD][k]}{r}'
        for k, v in (('币', RMB if not z['cy'] else CCY[z['cy'] - 1]), ('收入', z['sr']), ('成本', z['cb']), ('该结', z['yb']), ('利润', z['lr']), ('利率', z['lr'] / z['sr'] if z['sr'] > 0 else '')) + tuple((a, z[a]) for a, _ in FEE):
            c.eq(DD, q(k), v, k, .0002 if k == '利率' else .011)


def select(k, m, bk):
    """自己几张表的四组选法"""
    ob = m.obs[k % len(m.obs)] if m.obs else None; w = m.whs[k % len(m.whs)] if m.whs else None; last = max(m.days, default=m.start); d1 = m.start + (last - m.start) // 3; per = ['本月', '本年累计', '本年累计', '本月'][k]; od = next((z['no'] for z in m.D if z['no'] and z['tk']), '') if k == 3 else None; ks = style_list(m); st = ks[(7 * k + 1) % len(ks)] if ks else None
    L = [dict(从=None, 到=None, 店=None, 仓=None, 款=None, 看='全部', 排='按日期'), dict(从=d1, 到=last, 店=ob, 仓=None, 款=None, 看='只看亏本的', 排='亏得多的在前面'), dict(从=m.start, 到=last, 店=None, 仓=w, 款=st, 看='只看利润低的', 排='亏得多的在前面'), dict(从=None, 到=None, 店=None, 仓=None, 款=None, 看='全部' if od else '只看有退款、罚款的', 排='按日期')][k]
    m.sel = dict(L, 单=od or None, 期=per, 款店=[None, ob, None, ob][k], 季=[None, None, '夏', None][k], 款排=V_SORT[k], 看款=st, 台店=ob, 月=['订单利润', '实际收入', '卖出件数', '订单利润'][k], 加看=['全部', '只看没做完的'][k % 2]); q = m.sel; pf = bk.pf['sel']
    return {('订单利润', 'B3'): q['从'], ('订单利润', 'E3'): q['到'], ('订单利润', 'G3'): q['店'], ('订单利润', 'J3'): q['仓'], ('订单利润', 'B4'): q['单'], ('订单利润', 'G4'): q['款'], ('订单利润', 'J4'): q['看'], ('订单利润', 'M4'): q['排'], ('款式分析', 'B3'): per, ('款式分析', 'F3'): q['款店'], ('款式分析', 'J3'): q['季'], ('款式分析', 'L3'): q['款排'], ('颜色尺码', 'B3'): st, ('颜色尺码', 'E3'): per, ('颜色尺码', 'H3'): q['款店'], ('平台对账', 'B3'): per, ('平台对账', pf): ob, (OBJV, bk.sm['q']): q['月'], ('加工单', 'B3'): q['加看'], ('首页', 'E4'): per}


V_SORT = ['利润从高到低', '卖得多的在前面', '库存多的在前面', '亏得多的在前面']
SUM = dict(sl='q', jl='net', th='th', sr='sr', cb='cb', gj='国际', kd='扣点', sx='手续', fa='罚款', yf='快递', cz='操作', bz='包装', lr='lr', cj='cj', tk='tk'); FK = ['kd', 'sx', 'fa', 'gj', 'yf', 'cz', 'bz']
t = lambda L, *ks: sum(z[SUM[k]] for z in L for k in ks)
style_list = lambda m: list(dict.fromkeys(x['款号'] for x in m.items.values() if x.get('货种') != KIND[1]))


def stock_at(m, day):
    """到那一天为止：每个 SKU 的数量、金额（全部仓库）"""
    q, v = Co.Counter(), Co.Counter(); sg = {1: 1, 2: 1, 3: -1, 4: -1, 5: 1, 6: 0, 7: 0, 8: -1, 9: 1, 10: 0}
    for z in m.G:
        if z['day'] is None or z['day'] <= day:
            q[z['g']] += sg[z['t']] * z['n']; v[z['g']] += 0 if z['t'] == 10 else z['je'] + z['fe'] + z['lz'] - z['cx']
    for z in m.D:
        if z['k'] in (1, 2) and z['g'] and z['day'] <= day:
            q[z['g']] -= z['net']; v[z['g']] -= z['kc']
    return q, v


def compare(c, w, m, sel, bk):
    q = m.sel; line, slow = m.par['利线'], m.par['滞销']; a, b = w.span(q['期']); P = [z for z in m.D if a <= z['day'] <= b]
    # 订单利润
    ws = '订单利润'; lo = q['从'] or (m.start if q['单'] else w.beg); hi = q['到'] or (dt.date(2060, 1, 1) if q['单'] else max(w.end, q['从'] or w.end)); hit = {'全部': lambda z: True, '只看亏本的': lambda z: z['lr'] < 0, '只看利润低的': lambda z: z['sr'] > 0 and z['lr'] < r2(z['sr'] * line, 6), '只看有退款、罚款的': lambda z: r2(z['tk'] + z['罚款']) != 0}[q['看']]
    L = [z for z in m.D if lo <= z['day'] <= hi and (not q['店'] or z['ob'] == q['店']) and (not q['仓'] or z['w'] == q['仓']) and (not q['单'] or z['no'] == q['单']) and (not q['款'] or z['st'] == q['款'] and not z['mat']) and hit(z)]; L.sort(key=lambda z: (z['day'], z['i']) if q['排'] == '按日期' else (z['lr'], z['i'])); K = ['jl', 'sr', 'cb'] + FK + ['lr']; X = 'GHIJKLMNOPQ'
    for x, k in zip(X, K):
        c.eq(ws, f'{x}7', t(L, k), f'合计 {k}', .05)
    for n, z in enumerate(L[:500]):
        r = 8 + n; c.eq(ws, f'C{r}', z['ob'] or '（没登记）'); c.eq(ws, f'D{r}', z['no'], '订单号'); c.eq(ws, f'E{r}', z['g'] or '（没登记）'); c.eq(ws, f'S{r}', z['i'] + T0, '第几行')
        for x, k in zip(X, K):
            c.eq(ws, f'{x}{r}', z[SUM[k]], k)
    len(L) < 500 and c.eq(ws, f'D{8 + len(L)}', '', '多出来的行')
    # 店铺利润：每店每月
    ws = '店铺利润'; A = bk.sm['a']; mon = {k: [z for z in m.D if w.month(k)[0] <= z['day'] <= w.month(k)[1]] if k <= w.mo else [] for k in range(1, 13)}; am = {'订单利润': 'lr', '实际收入': 'sr', '卖出件数': 'jl'}[q['月']]
    for n, o in enumerate(m.obs + [None]):
        r = A + (n if o else N_OB); [c.eq(ws, f'{CL(2 + k)}{r}', t([z for z in mon[k] if z['ob'] == o], am), f'{o} {k}月') for k in range(1, 13)]
    if am == 'lr':
        [c.eq(ws, f'{CL(2 + k)}{bk.sm["tot"] + 2}', -sum(w.flow(x, *w.month(k)) for x in REV + COST) if k <= w.mo else 0, f'毛利 {k}月', .05) for k in range(1, 13)]
    styles(c, w, m, bk, a, b, P); sizes(c, w, m, bk, P); platforms(c, w, m, bk, a, b, P); works(c, w, m, bk); fxview(c, w, m, bk); board(c, w, m, bk, P, a, b)


def styles(c, w, m, bk, a, b, P):
    ws, q = '款式分析', m.sel; ob = q['款店']; F = [z for z in P if (not ob or z['ob'] == ob) and z['st'] and not z['mat']]; near = w.end - dt.timedelta(30); N3 = [z for z in m.D if near < z['day'] <= w.end and (not ob or z['ob'] == ob) and z['st'] and not z['mat']]; fee = {}; kq, je = stock_at(m, w.end); R = []
    for o in m.obs:
        s = sum(z['sr'] for z in P if z['ob'] == o); e = r2(w.flow(C_SELL, a, b, o)); fee[o] = e / s if s > 0 else 0
    ad = lambda L: sum(z['sr'] * fee[z['ob']] for z in L if z['ob']); val = lambda L: dict(sl=r2(t(L, 'sl'), 4), th=r2(t(L, 'th'), 4), cj=r2(t(L, 'cj')), tk=r2(t(L, 'tk')), sr=r2(t(L, 'sr')), cb=r2(t(L, 'cb')), pt=r2(t(L, 'kd', 'sx', 'fa')), yz=r2(t(L, 'gj', 'yf', 'cz', 'bz')), lr=r2(t(L, 'lr')), gg=r2(ad(L)))
    def dong(gs, L):
        sold = Co.Counter(); [sold.update({z['g']: z['q']}) for z in L]; y = [g for g in gs if r2(sold[g], 4) > 0 or r2(kq[g], 4) > 0]; return sum(r2(sold[g], 4) > 0 for g in y) / len(y) if y else 0
    for n, k in enumerate(style_list(m)):
        gs = [g for g, x in m.items.items() if x['款号'] == k and x.get('货种') != KIND[1]]; x0 = next(x for x in m.items.values() if x['款号'] == k)
        if q['季'] and x0.get('季节') != q['季']:
            continue
        G = [z for z in F if z['st'] == k]; v = val(G); v['kq'], v['je'] = r2(sum(kq[g] for g in gs), 4), r2(sum(je[g] for g in gs)); v['30'] = r2(t([z for z in N3 if z['st'] == k], 'jl'), 4)
        if any(v.values()):
            R.append(({0: v['lr'], 1: v['sl'], 2: v['kq'], 3: -v['lr']}[V_SORT.index(q['款排'])] - (n + 1) / 1e6, k, v, dong(gs, G), len(gs)))
    R.sort(key=lambda x: -x[0]); al = [g for g, x in m.items.items() if x.get('货种') != KIND[1]]; v = val(F); v['kq'], v['je'], v['30'] = sum(kq[g] for g in al), sum(je[g] for g in al), t(N3, 'jl')
    for r, k, v, dx, ns in [(5, None, v, dong(al, F), len(al))] + [(6 + n, *x[1:]) for n, x in enumerate(R)]:
        k and c.eq(ws, f'A{r}', k); tol = .02 if k else .06; days = r2(v['kq'] * 30 / v['30'], 0) if v['kq'] > 0 and v['30'] > 0 else ''; lv = rate(v['lr'], v['sr']) if v['sr'] > 0 else ''
        for x, y in zip('DEFGHIJKLMNOPQRST', (ns, v['sl'] - v['th'], v['th'], rate(v['tk'], v['cj']), v['sr'], v['cb'], v['pt'], v['yz'], v['lr'], lv, v['gg'], v['lr'] - v['gg'], v['kq'], v['je'], dx, v['30'], days)):
            c.eq(ws, f'{x}{r}', y, f'{k} {x}', .001 if x in 'GMR' else tol)
        if k:
            say = ('※ 亏本' if v['lr'] < 0 else '△ 利润低' if v['sr'] > 0 and lv < m.par['利线'] else '△ 扣掉广告就亏本' if r2(v['lr'] - v['gg']) < 0 else ''); say += '' if v['kq'] <= 0 else ' △ 滞销，30 天没卖出去' if v['30'] <= 0 else ' △ 滞销，库存太多' if days > m.par['滞销'] else ' △ 快断货' if days < 7 else ''; c.eq(ws, f'U{r}', say.strip(), f'{k} 提醒')
    c.eq(ws, f'A{6 + len(R)}', '', '多出来的行')


def sizes(c, w, m, bk, P):
    ws, q = '颜色尺码', m.sel; k, ob = q['看款'], q['款店']
    if not k:
        return
    F = [z for z in P if not ob or z['ob'] == ob]; near = w.end - dt.timedelta(30); N3 = [z for z in m.D if near < z['day'] <= w.end and (not ob or z['ob'] == ob)]; kq, _ = stock_at(m, w.end); gs = [g for g, x in m.items.items() if x['款号'] == k and x.get('货种') != KIND[1]]; E = Co.Counter(); K_ = Co.Counter(); co, sz = [], []; r0 = bk.sz['a']
    for n, g in enumerate(gs):
        x = m.items[g]; L = [z for z in F if z['g'] == g]; r = r0 + n; cx, sx = x.get('颜色') or '（空）', x.get('尺码') or '（空）'; cx in co or co.append(cx); sx in sz or sz.append(sx); s30 = t([z for z in N3 if z['g'] == g], 'jl'); s = t(L, 'sr'); E[cx, sx] += t(L, 'jl'); K_[cx, sx] += kq[g]
        if n < 80:
            for q_, v in zip('ABCDEFGHIJKLM', (g, cx, sx, t(L, 'jl'), t(L, 'th'), rate(t(L, 'tk'), t(L, 'cj')), s, t(L, 'cb'), t(L, 'lr'), t(L, 'lr') / s if r2(s) > 0 else '', kq[g], s30, r2(kq[g] * 30 / s30, 0) if r2(kq[g], 4) > 0 and r2(s30, 4) > 0 else '')):
                c.eq(ws, f'{q_}{r}', str(v) if q_ in 'BC' and isinstance(v, str) else v, f'{g} {q_}', .001 if q_ in 'FJ' else .02)
    len(gs) < 80 and c.eq(ws, f'A{r0 + len(gs)}', '', '多出来的行')
    for n, x in enumerate(co[:12]):
        c.eq(ws, f'A{7 + n}', x)
        for i, y in enumerate(sz[:9]):
            c.eq(ws, f'{CL(bk.sz["L"] + i)}{7 + n}', E[x, y], f'{x} {y} 卖出'); c.eq(ws, f'{CL(bk.sz["R"] + i)}{7 + n}', K_[x, y], f'{x} {y} 库存')


def platforms(c, w, m, bk, a, b, P):
    ws, q = '平台对账', m.sel; near = w.end - dt.timedelta(30)
    def before(o, a):
        return sum(v for d, v, f in (m.P[3].get(o, []) if o else m.lost[3]) if d is None or d < a)
    adj = [(z['day'], z['u'], sum(s_ * z['m'] for k_, s_ in ((z['a'], 1), (z['b'], -1)) if k_ == PLA)) for z in m.F if PLA in (z['a'], z['b'])]; got = [(z['day'], z['u'], z['jb']) for z in m.M if z['k'] == PLA]; mine = [z for z in m.D if not z['ku']]
    def row(o, a, b):
        D_ = [z for z in mine if z['ob'] == o and a <= z['day'] <= b]; v = [before(o, a)] + [t(D_, k) for k in ('cj', 'tk', 'kd', 'sx', 'fa')]; v.append(v[1] - sum(v[2:])); v += [sum(x for d, u, x in got if u == o and a <= d <= b), sum(x for d, u, x in adj if u == o and a <= d <= b)]; v.append(v[0] + v[6] - v[7] + v[8]); return [r2(x) for x in v]
    order = sorted(range(len(m.obs)), key=lambda i: ((m.plats.index(m.shop[m.obs[i]].get('象台')) + 1 if m.shop[m.obs[i]].get('象台') in m.plats else 99), i))
    for r, o in [(8 + n, m.obs[i]) for n, i in enumerate(order)] + [(8 + N_OB, None)]:
        v = row(o, a, b); o and c.eq(ws, f'B{r}', o); [c.eq(ws, f'{x}{r}', y, f'{o} {x}', .02) for x, y in zip('CDEFGHIJKL', v)]; new = sum(z['ys'] for z in mine if z['ob'] == o and near < z['day'] <= w.end); c.eq(ws, f'M{r}', max(0, v[9] - max(0, new)), f'{o} 超过30天', .02)
        if o:
            cy = m.cyn(m.shop[o].get('象币')); c.eq(ws, f'N{r}', CCY[cy - 1] if cy else RMB); yb = 0
            if cy:
                yb = N(m.shop[o].get('象原')) + sum(z['yb'] for z in mine if z['ob'] == o and z['cy'] == cy and z['day'] <= w.end) - sum(N(z.get('收入')) - N(z.get('支出')) for z in m.M if z['k'] == PLA and z['u'] == o and m.acc[z['a']]['cy'] == cy and z['day'] <= w.end)
            c.eq(ws, f'O{r}', yb, f'{o} 原币')
    for n, p in enumerate(m.plats):
        r = bk.pf['p'] + n; L = [z for z in P if z['ob'] and m.shop[z['ob']].get('象台') == p]; s, l, k = t(L, 'sr'), t(L, 'lr'), t(L, 'jl'); c.eq(ws, f'A{r}', p); c.eq(ws, f'B{r}', sum(x.get('象台') == p for x in m.shop.values()), f'{p} 几店')
        for x, y in zip('CDEFGHIJKLMNOP', (k, s, *(t(L, z) for z in ['cb'] + FK), l, rate(l, s) if r2(s) > 0 else 0, l / k if r2(k, 4) > 0 else 0, l / s * 100 if r2(s) > 0 else 0)):
            c.eq(ws, f'{x}{r}', y, f'{p} {x}', .0002 if x == 'N' else .05)
    for k in range(1, 13):
        v = row(q['台店'], *w.month(k)) if k <= w.mo and q['台店'] else [0] * 10; [c.eq(ws, f'{x}{bk.pf["m"] + k - 1}', y, f'{q["台店"]} {k}月 {x}', .02) for x, y in zip('CDEFGHIJKL', v)]
    c.text(ws, bk.pf_ok.split('$')[1] + bk.pf_ok.split('$')[2], '✔')


def works(c, w, m, bk):
    ws, q = '加工单', m.sel; W = {}; idx = lambda v: r2(sum(v))
    for z in sorted(m.G, key=lambda z: z['i']):
        if z['t'] in (8, 9) and z.get('单号'):
            W.setdefault(str(z['单号']).strip(), []).append(z)
    R = []
    for no, L in W.items():
        L = [z for z in L if z['day'] <= w.end]; I, O = [z for z in L if z['t'] == 9], [z for z in L if z['t'] == 8]
        if not L:
            continue
        uc, lz, fe, n = idx(z['cx'] for z in O), idx(z['lz'] for z in I), idx(z['fe'] for z in I), sum(z['n'] for z in I); zd = max((N(z.get('整单')) for z in L), default=0); left = r2(uc - lz)
        if q['加看'] == '全部' or abs(left) > .05:
            R.append((no, I, L, zd, n, lz, fe, left))
    R.reverse()
    for k, (no, I, L, zd, n, lz, fe, left) in enumerate(R[:200]):
        r = 6 + k; c.eq(ws, f'A{r}', no); c.eq(ws, f'D{r}', (min(z['day'] for z in L) - dt.date(1899, 12, 30)).days, no + ' 领料日'); who = (I[0].get('附单位') if I[0].get('附单位') in m.unit else None) or I[0]['u'] if I else L[0]['u']; c.eq(ws, f'B{r}', who or '', no + ' 加工厂')
        for x, y in zip('EFGHIJKLMN', (zd, n, max(0, zd - n) if zd else '', lz, fe, lz + fe, (lz + fe) / n if n > 0 else 0, lz / n if n > 0 else 0, fe / n if n > 0 else 0, left)):
            c.eq(ws, f'{x}{r}', y, f'{no} {x}', .011)
        I and c.eq(ws, f'O{r}', (max(z['day'] for z in I) - dt.date(1899, 12, 30)).days, no + ' 最后入库')
    len(R) < 200 and c.eq(ws, f'A{6 + len(R)}', '', '多出来的行'); c.eq(ws, 'N5', sum(x[-1] for x in R), '在加工合计', .05); c.eq(ws, 'H5', sum(x[5] for x in R), '用料合计', .05); s = str(c.v(ws, 'H3')); c.n += 1; '✔' in s or c.bad.append((c.tag, ws, 'H3', s))


def fxview(c, w, m, bk):
    """资金汇总第四、五段：外币欠款的原币、人民币；每个月的汇兑损益"""
    ws = '资金汇总'; q0 = Co.Counter(); keys = []
    for u, x in m.d.get('往来期初', []):
        q0[u] += N(x.get('应收'))
    see = lambda k: k in keys or keys.append(k)
    for z in m.D:
        z['cy'] and z['who'] and see((1 if z['ku'] else 2, z['who'], z['cy']))
    for z in m.M:
        m.acc[z['a']]['cy'] and z['u'] and z['k'] in (AR, PLA) and see((1 if z['k'] == AR else 2, z['u'], m.acc[z['a']]['cy']))
    OP = {(2, n, m.cyn(x.get('象币'))): (N(x.get('象原')), N(x.get('象初'))) for n, x in m.shop.items() if m.cyn(x.get('象币')) and x.get('象原')} | {(1, n, m.cyn(x.get('单币'))): (N(x.get('单原')), r2(q0[n])) for n, x in m.unit.items() if m.cyn(x.get('单币')) and x.get('单原')}
    [see(k) for k in OP]; want = {}
    for k in keys:
        e, u, cy = k; D_ = [z for z in m.D if z['cy'] == cy and z['who'] == u and (1 if z['ku'] else 2) == e and z['day'] <= w.end]; M_ = [z for z in m.M if m.acc[z['a']]['cy'] == cy and z['u'] == u and z['k'] == (AR if e == 1 else PLA) and z['day'] <= w.end]; o = OP.get(k, (0, 0)); c1, d1 = r2(o[0] + t_(D_, 'yb')), r2(sum(N(z.get('收入')) - N(z.get('支出')) for z in M_)); f1 = r2(o[1] + t_(D_, 'ys') - sum(z['jb'] for z in M_)); want[u, CCY[cy - 1]] = (c1, d1, r2(c1 - d1), f1, r2(r2(c1 - d1) * m.rate(cy, w.end)))
    r, n = bk.fx4['a'], 0
    while c.v(ws, f'A{r}') not in (None, '') and n < 60:
        k = (c.v(ws, f'A{r}'), c.v(ws, f'B{r}')); v = want.pop(k, None); c.n += 1; n += 1
        if v is None:
            c.bad.append((c.tag, ws, f'A{r}', '多出来的', k))
        else:
            [c.eq(ws, f'{x}{r}', y, f'{k} {x}', .02) for x, y in zip('CDEFH', v)]
        r += 1
    n < 60 and want and c.bad.append((c.tag, ws, '外币货款', '少了', want))
    for k in range(1, 13):
        a, b = w.month(k); L = [z for z in m.M if a <= z['day'] <= b] if k <= w.mo else []; r = bk.fx4['m'] + k - 1; c.eq(ws, f'B{r}', sum(z['hc'] for z in L if z['k'] != XFER), f'{k}月 收款差'); c.eq(ws, f'C{r}', sum(z['hc'] for z in L if z['k'] == XFER), f'{k}月 结汇差'); c.eq(ws, f'E{r}', -w.flow(50, a, b) if k <= w.mo else 0, f'{k}月 汇兑损益', .02)


t_ = lambda L, k: sum(z[k] for z in L)


def board(c, w, m, bk, P, a, b):
    mon = lambda y, k: [z for z in m.D if (z['day'].year, z['day'].month) == (y, k)]; now, up = mon(w.y, w.mo), mon(w.y - (w.mo == 1), (w.mo - 2) % 12 + 1); yr = [z for z in m.D if z['day'].year == w.y and z['day'] <= w.end]; net = lambda k: -sum(m.flow(x, *w.month(k)) for x in PLC); A, B2 = bk.tl; end = lambda k: m.bal(k, w.end); kq, je = stock_at(m, w.end); near = w.end - dt.timedelta(30); slow = [0, 0]
    for k in style_list(m):
        gs = {g for g, x in m.items.items() if x['款号'] == k and x.get('货种') != KIND[1]}; q = r2(sum(kq[g] for g in gs), 4); s = r2(sum(z['net'] for z in m.D if z['g'] in gs and near < z['day'] <= w.end), 4)
        if q > 0 and (s <= 0 or q * 30 > m.par['滞销'] * s):
            slow[0] += 1; slow[1] += q
    owe = sum(sum(v for v in w.party(i, w.end).values() if i == 3 or v > 0) for i in (1, 3))
    for x, v in zip('BDFHJL', (t(now, 'sr'), t(now, 'lr'), rate(t(now, 'lr'), t(now, 'sr')) if r2(t(now, 'sr')) > 0 else 0, net(w.mo), t(now, 'jl'), owe)):
        c.eq('首页', f'{x}{A}', v, '大数字 ' + x, .001 if x == 'F' else .06)
    for x, v in zip('BDFHJL', (sum(end(k) for k in (XJ, CASH, QT, PLAT)), end(STK), end(WIP), None, rate(t(now, 'tk'), t(now, 'cj')) if r2(t(now, 'cj')) > 0 else 0, slow[0])):
        v is not None and c.eq('首页', f'{x}{B2}', v, '小数字 ' + x, .001 if x == 'J' else .06)
    n = lambda v: format(int(abs(v) + .5 + 1e-9), ',') if v >= 0 else '-' + format(int(abs(v) + .5 + 1e-9), ',')
    for x, p, y in (('B', t(up, 'sr'), t(yr, 'sr')), ('D', t(up, 'lr'), t(yr, 'lr'))):
        s = str(c.v('首页', f'{x}{A + 1}')); c.n += 1; ((h := s.rpartition(' '))[0].endswith('本年') and h[2] == (n(r2(y)) if abs(r2(y)) >= .005 else '—') and ('—' in h[0]) == (p <= .004)) or c.bad.append((c.tag, '首页', f'{x}{A + 1}', s, n(y)))
    ws = '_看板'; got = lambda k: sum(z['jb'] for z in m.M if z['k'] in (PLA, AR) and w.month(k)[0] <= z['day'] <= w.month(k)[1])
    for k in range(1, 13):
        L = mon(w.y, k) if k <= w.mo else []; [c.eq(ws, f'{x}{4 + k}', v, f'{k}月 {x}', .06) for x, v in zip('BCDEF', (t(L, 'sr'), t(L, 'lr'), net(k), sum(z['ys'] for z in L), got(k)) if k <= w.mo else [0] * 5)]
    G = [(None, P)] + sorted([(p, [z for z in P if z['ob'] and m.shop[z['ob']].get('象台') == p]) for p in m.plats], key=lambda x: -r2(t(x[1], 'sr')))[:5]; parts = (('cb',), ('kd', 'sx', 'fa'), ('gj', 'yf'), ('cz', 'bz'), ('lr',))
    for i, (p, L) in enumerate(G):
        s = t(L, 'sr'); any(r2(t(L, *k)) for k in (('sr',),) + parts) and p and c.eq(ws, f'A{20 + i}', p, '平台'); c.eq(ws, f'B{20 + i}', s, f'平台 {p}', .06); [c.eq(ws, f'{x}{20 + i}', t(L, *ks) / s * 100 if s > .004 else 0, f'每100元 {x}', .11) for x, ks in zip('CDEFG', parts)]
    def top(names, key, n, r0, more=None):
        R = []
        for i, o in enumerate(names):
            L = [z for z in P if z[key] == o and (more or not z['mat'])]; v, s = r2(t(L, 'lr')), r2(t(L, 'sr')); e = r2(w.flow(C_SELL, a, b, o)) if more else 0
            if v or e or (more and s) or (not more and (kq_[o] or q30[o])):
                R.append((v - (i + 1) / 1e6, o, v, r2(v - e)))
        R.sort(key=lambda x: -x[0])
        for j in range(n):
            o = R[j] if j < len(R) else (0, '', 0, 0); c.eq(ws, f'A{r0 + j}', o[1], f'第 {j + 1} 名'); c.eq(ws, f'B{r0 + j}', o[2], f'第 {j + 1} 名 利润', .02); more and c.eq(ws, f'C{r0 + j}', o[3], f'第 {j + 1} 名 扣广告后', .02)
    kq_, q30 = Co.Counter(), Co.Counter()
    for g, x in m.items.items():
        kq_[x['款号']] += kq[g]
    for z in m.D:
        if near < z['day'] <= w.end and z['st']:
            q30[z['st']] += z['net']
    kq_, q30 = ({k: r2(v, 4) for k, v in x.items()} for x in (kq_, q30)); kq_, q30 = Co.Counter(kq_), Co.Counter(q30); top(m.obs, 'ob', 8, 37, True); top(style_list(m), 'st', 10, 70)
