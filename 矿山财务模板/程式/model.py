"""矿山财务的独立模型：生产、销售、承包、成本结转（矿×产品×月）从业务规则一笔一笔算，不抄报表的公式。经营分析、折算报表的独立算法在 model_a.py。"""
from km import *
import km

RAW = '原矿'                                                          # 原矿库存的「产品」


class Model(km.Model):
    # ---------- 生产
    def prod(s):
        s.pdt = {x['产品']: x for x in rows_of(s.d, '产品')}; s.pds = list(s.pdt); s.kind = {x['对象']: KZ.index(x['矿种']) if x.get('矿种') in KZ else 2 for x in s.obx}; s.israw = lambda p: s.pdt[p].get('品原') == '是'; s.factor = lambda p: 1 if s.pdt[p].get('品系') is None else max(0, N(s.pdt[p]['品系']))
        s.Q = []; s.mi = lambda d: d.year * 12 + d.month - s.start.year * 12 - s.start.month + 1
        for i, x in enumerate(s.T[SC]):
            day, ob = x.get('日期'), x.get('对象')
            if not s.ok(day) or ob not in s.obs:
                continue
            out = [(x.get(f'品{j}'), N(x.get(f'吨{j}')), N(x.get(f'度{j}'))) for j in '123']; out = [z for z in out if z[0] in s.pdt and not s.israw(z[0])]; u = x.get('单位') if x.get('单位') in s.unit else None; cy = s.ucy[u] if u else 0; rt = s.hand(x, cy, day)
            yj = r2(N(x.get('单价')) * N(x.get({CBJ[0]: '原矿', CBJ[1]: '掘进', CBJ[2]: '剥离'}.get(x.get('计价')), 0))) if u else 0; pd = (x['盘品'], N(x.get('盘吨'))) if x.get('盘品') in s.pdt else None
            s.Q.append(dict(x, i=i, day=day, k=s.mi(day), ob=ob, yk=N(x.get('原矿')), pw=N(x.get('品位')), jm=N(x.get('掘进')), bl=N(x.get('剥离')), rx=N(x.get('入选')), out=out, u=u, yj=yj, fe=r2(yj * rt), pd=pd))
        s.days = [z['day'] for z in s.Q]

    def lq(s, ob, k):
        return sum(z['yk'] for z in s.Q if z['ob'] == ob and z['k'] <= k)

    # ---------- 承包费、销售
    def biz(s):
        for z in s.Q:
            if z['yj']:
                s.post(z['day'], '产', [(CK_, z['fe']), (AP, -z['fe'])], z['ob']); s.side(2, z['u'], z['day'], z['yj'], 0, z['fe']); s.due(2, z['day'], z['u'], z['fe'])
        s.S = []
        for i, x in enumerate(s.T[XS]):
            day, ob, p = x.get('日期'), x.get('对象'), x.get('产品')
            if not s.ok(day) or ob not in s.obs or p not in s.pdt:
                continue
            P = s.pdt[p]; jj = x.get('计价'); t = N(x['到吨']) if x.get('到吨') is not None else N(x.get('发吨')); dry = r2(t * (1 - N(x.get('水分'))) if jj in (JJ[1], JJ[3], JJ[4]) else t, 4); g, pr, zh = N(x.get('品位')), N(x.get('单价')), N(P.get('品准')); u = x.get('单位') if x.get('单位') in s.unit else None; cy = s.ucy[u] if u else 0; rt = s.hand(x, cy, day)
            zg = r2({JJ[2]: dry * pr * g / zh if zh > 0 else 0, JJ[3]: dry * g * pr, JJ[4]: dry * (pr + (g - zh) * N(x.get('加减')))}.get(jj, dry * pr)) - N(x.get('扣款')); je = r2(zg * rt); fd = None; dj = ds = s2 = 0; tx, tq = N(P.get('品税')), N(P.get('品额')); s1 = r2(je * tx + dry * tq)
            if x.get('结额') is not None:
                fd = max(day, x['结日']) if isinstance(x.get('结日'), dt.date) else day; dj = r2(x['结额'] - zg); ds = r2(dj * (rt if not cy or fd == day else s.rate(cy, fd))); s2 = r2(ds * tx)
            u2 = x.get('车队') if x.get('车队') in s.unit and N(x.get('运费')) else None; fy = N(x.get('运费')); yf = r2(fy * (s.rate(s.ucy[u2], day) if u2 else 1)); rk = 31 + s.kind[ob]
            z = dict(i=i, day=day, k=s.mi(day), ob=ob, p=p, u=u, cy=cy, jj=jj, n=N(x.get('发吨')), t=dry, zg=zg, je=je, fd=fd, dj=dj, ds=ds, s1=s1, s2=s2, u2=u2, fy=fy, yf=yf, rk=rk, rt=rt, ht=x.get('合同') or ''); s.S.append(z)
            s.post(day, '售', [(AR, je), (rk, -je)], ob); s.side(1, u, day, zg, 0, je); s.due(1, day, u, je); s.post(day, '售', [(C_TAX, s1), (TX, -s1)], ob)
            if fy:
                s.post(day, '售', [(C_SELL, yf), (AP, -yf)], ob); s.side(2, u2, day, fy, 0, yf); s.due(2, day, u2, yf)
            if fd:
                s.post(fd, '结', [(AR, ds), (rk, -ds)], ob); s.side(1, u, fd, dj, 0, ds); s.due(1, fd, u, ds); s.post(fd, '结', [(C_TAX, s2), (TX, -s2)], ob)
        s.days += [z['day'] for z in s.S] + [z['fd'] for z in s.S if z['fd']]

    # ---------- 成本：原矿加权 → 选矿 → 产品加权 → 销售成本
    def chain(s):
        s.mm, s.pm = {}, {}; Z = Co.Counter()
        for d, k, a, src, ob in s.J:
            if d is not None and k in (CK_, XK_):
                Z[s.mi(d), ob, k] += a
        raw = Co.defaultdict(lambda: [0, 0, 0]); st = Co.defaultdict(lambda: [0, 0, 0])
        for x in rows_of(s.d, '矿期'):
            if x.get('期矿') in s.obs and x.get('期品') in s.pdt:
                q = raw[x['期矿']] if s.israw(x['期品']) else st[x['期矿'], x['期品']]; q[0] += N(x.get('期吨')); q[1] += N(x.get('期额')); s.J.append((None, KS_, N(x.get('期额')), '期', None))
        def flow(A, qin, vin, *outs):
            """加权平均的一个月：outs [(吨, 正负)]，月底没货时尾差给第一个有数的；回传各项金额"""
            q0, v0, p0 = A; p = (v0 + vin) / (q0 + qin) if q0 + qin > 0 and v0 + vin > 0 else p0; val = [r2(n * p) for n, _ in outs]; q1 = r2(q0 + qin + sum(n * g for n, g in outs), 4)
            if q1 == 0:
                left = r2(v0 + vin + sum(v * g for v, (_, g) in zip(val, outs))); j = next((j for j, (n, _) in enumerate(outs) if n), len(outs) - 1); val[j] = r2(val[j] - left * outs[j][1])
            v1 = r2(v0 + vin + sum(v * g for v, (_, g) in zip(val, outs))); A[:] = [q1, v1, p]; return val, (q0, v0, p, q1, v1)
        for k in range(1, N_YUE + 1):
            y, m = divmod(s.start.year * 12 + s.start.month - 2 + k, 12); e = eom(y, m + 1)
            for x in s.obx:
                ob = x['对象']; Q = [z for z in s.Q if z['ob'] == ob and z['k'] == k]; S = [z for z in s.S if z['ob'] == ob and z['k'] == k]; yk, rx = sum(z['yk'] for z in Q), sum(z['rx'] for z in Q); a1, a2, a3 = (r2(yk * N(x.get(c))) for c in ('矿安', '矿维', '矿垦')); cm, cp = r2(Z[k, ob, CK_] + a1 + a2 + a3), r2(Z[k, ob, XK_])
                xs = sum(z['n'] for z in S if s.israw(z['p'])); pd = sum(z['pd'][1] for z in Q if z['pd'] and s.israw(z['pd'][0])); ci = cm if yk > 0 else 0; (vx, vr, vp), A = flow(raw[ob], yk, ci, (xs, -1), (rx, -1), (pd, 1)); made = Co.Counter()
                for z in Q:
                    for p, t, _ in z['out']:
                        made[p] += t
                W = sum(t * s.factor(p) for p, t in made.items()); pl = r2(vr + cp) if W > 0 else 0; tc = r2(cm - ci + vr + cp - pl); kc = 34 + s.kind[ob]; M = s.mm[k, ob] = dict(yk=yk, rx=rx, jm=sum(z['jm'] for z in Q), bl=sum(z['bl'] for z in Q), a1=a1, a2=a2, a3=a3, cm=cm, cp=cp, ci=ci, q0=A[0], v0=A[1], q1=A[3], v1=A[4], xs=xs, pd=pd, vx=vx, vr=vr, vp=vp, wt=W, pl=pl, tc=tc, cl=sum(made.values()), kx=0, kp=0, xq=0)
                s.post(e, '提', [(CK_, a1 + a2 + a3), (ZX_, -a1 - a2), (YJ_, -a3)], ob); s.post(e, '本', [(CK_, -cm), (XK_, -cp), (KS_, ci - vr + pl), (K_TC, tc)], ob); s.post(e, '本', [(KS_, vp - vx), (kc, vx), (K_PK, -vp)], ob); cw = 0
                for p in s.pds:
                    if s.israw(p):
                        continue
                    q, w = made[p], made[p] * s.factor(p); c = r2(pl * (cw + w) / W) - r2(pl * cw / W) if w else 0; cw += w; X = [z for z in S if z['p'] == p]; n = sum(z['n'] for z in X); pd = sum(z['pd'][1] for z in Q if z['pd'] and z['pd'][0] == p); (x1, x2), A = flow(st[ob, p], q, c, (n, -1), (pd, 1))
                    s.pm[k, ob, p] = dict(q=q, ci=c, q0=A[0], v0=A[1], p=A[2], q1=A[3], v1=A[4], xs=n, pd=pd, vx=x1, vp=x2, js=sum(z['t'] for z in X), sr=sum(z['je'] for z in X) + sum(z['ds'] for z in s.S if z['ob'] == ob and z['p'] == p and z['fd'] and s.mi(z['fd']) == k)); M['kx'] += x1; M['kp'] += x2; M['xq'] += n
                    s.post(e, '本', [(KS_, x2 - x1), (kc, x1), (K_PK, -x2)], ob)

    # ---------- 每月汇总的凭证
    def tail(s, a, b):
        on = lambda d: d and a <= d <= b; no = '没登记的单位'; S = [z for z in s.S if on(z['day'])]; E = [z for z in s.S if on(z['fd'])]; Q = [z for z in s.Q if on(z['day']) and z['fe']]; k = s.mi(b); M = [(o, s.mm[k, o]) for o in s.obs if (k, o) in s.mm]
        return [[(AR, z['u'] or no, z['je'], 0) for z in S] + [(z['rk'], '', 0, z['je']) for z in S], [(AR, z['u'] or no, z['ds'], 0) for z in E] + [(z['rk'], '', 0, z['ds']) for z in E], [(C_SELL, '', z['yf'], 0) for z in S] + [(AP, z['u2'] or no, 0, z['yf']) for z in S if z['fy']], [(C_TAX, '', z['s1'], 0) for z in S] + [(C_TAX, '', z['s2'], 0) for z in E] + [(TX, '', 0, z['s1']) for z in S] + [(TX, '', 0, z['s2']) for z in E],
                [(CK_, z['ob'], z['fe'], 0) for z in Q] + [(AP, z['u'], 0, z['fe']) for z in Q], [(CK_, o, r2(z['a1'] + z['a2'] + z['a3']), 0) for o, z in M] + [(ZX_, o, 0, r2(z['a1'] + z['a2'])) for o, z in M] + [(YJ_, o, 0, z['a3']) for o, z in M]]

    def tail2(s, a, b):
        k = s.mi(b); M = [(o, s.mm[k, o]) for o in s.obs if (k, o) in s.mm]; P = [z for o, _ in M for p in s.pds for z in [s.pm.get((k, o, p))] if z]; up = sum(max(0, z['vp']) for _, z in M) + sum(max(0, z['vp']) for z in P); dn = sum(max(0, -z['vp']) for _, z in M) + sum(max(0, -z['vp']) for z in P); ok = lambda z: z['wt'] > 0
        return [[(KS_, o, z['ci'], 0) for o, z in M] + [(CK_, o, 0, z['ci']) for o, z in M], [(KS_, o, z['pl'], 0) for o, z in M] + [(KS_, o + ' 原矿', 0, z['vr'] if ok(z) else 0) for o, z in M] + [(XK_, o, 0, z['cp'] if ok(z) else 0) for o, z in M],
                [(K_TC, o, z['tc'], 0) for o, z in M] + [(CK_, o, 0, r2(z['cm'] - z['ci'])) for o, z in M] + [(KS_, o, 0, 0 if ok(z) else z['vr']) for o, z in M] + [(XK_, o, 0, 0 if ok(z) else z['cp']) for o, z in M], [(34 + s.kind[o], o, r2(z['vx'] + z['kx']), 0) for o, z in M] + [(KS_, o, 0, r2(z['vx'] + z['kx'])) for o, z in M], [(KS_, '盘盈', up, 0), (K_PK, '', dn, 0), (K_PK, '', 0, up), (KS_, '盘亏', 0, dn)]]


from model_c import compare, select


def entry(c, m):
    cyn = lambda k: '?' if k == NOCY else m.cyn(k)
    """录入本自己几张表的公式栏"""
    row = lambda sh, i, k, want, tol=.011: c.eq(sh, f'{C[sh][k]}{T0 + i}', want, k, tol)
    for z in m.Q:
        t = sum(q for _, q, _ in z['out']); g = sum(q * d for _, q, d in z['out']); row(SC, z['i'], '产率', t / z['rx'] if z['rx'] > 0 and t else '', .0001); row(SC, z['i'], '费', z['fe']); row(SC, z['i'], '币', cyn(m.ucy[z['u']]) if z['u'] else m.bc)
        row(SC, z['i'], '回收', g / (z['rx'] * z['pw']) if z['rx'] > 0 and z['pw'] > 0 and g and m.kind[z['ob']] != 0 else '', .0001)
    for z in m.S:
        row(XS, z['i'], '算吨', z['t'], .0001); row(XS, z['i'], '暂估', z['zg']); row(XS, z['i'], '折', r2(z['je'] + z['ds'])); row(XS, z['i'], '币', cyn(z['cy']))
