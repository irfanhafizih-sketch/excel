"""逐格比矿山自己的报表：经营分析、成本和效率、各矿对比、吨成本、产销存、销售分析、汇兑、折算报表、首页的段落。数字来自 model_a（独立算）"""
import collections as Co, datetime as dt
from lay import *
from km import r2, N, YM, eom, rows_of
from model_a import Ana, Look, moves, add, ALLOC, REVS, CSTS
import tkit
DASH = '—'
dv = lambda a, b, z=DASH: a / b if b else z
isn = lambda v: isinstance(v, (int, float))


def select(k, m, bk):
    """四组：全部矿山苏姆、第一个矿美元、第三个矿苏姆、全部人民币"""
    ob, cy = [(0, 0), (m.obs[0] if m.obs else 0, 1), (m.obs[2 % len(m.obs)] if m.obs else 0, 0), (0, 2)][k]; per = ['本月', '本年累计', '本年累计', '本月'][k]; cc = lambda i: m.ccys[i - 1] if m.ccys and i else None
    return {('首页', 'J4'): ob or '全部矿山', ('首页', 'J5'): cc(cy) or m.bc, ('各矿对比', 'B3'): per, ('产销存', 'B3'): per, ('销售分析', 'B3'): ['本年累计', '本月'][k % 2], ('折算报表', 'B3'): cc(1 + k % 2)}


def compare(c, w, m, sel, bk):
    A = m.ana = getattr(m, 'ana', None) or Ana(m); z = sel['自己']; ob = z['首页', 'J4']; ob = ob if ob in m.obs else 0; cy = m.ccy(z['首页', 'J5']); L = Look(A, w, ob, cy)
    be = costs(c, L, bk); analysis(c, L, bk, be); mines(c, A, w, z['各矿对比', 'B3'], bk); tons(c, L, bk); stocks(c, m, w, z['产销存', 'B3']); sales(c, A, w, z['销售分析', 'B3'], bk); exchange(c, w, bk); foreign(c, A, w, m.ccy(z['折算报表', 'B3']), bk); home(c, L, bk)


def five(c, ws, r, L, fn, up='pct', what='', tol=.02):
    v = {q: fn(L.x[q] or L.zero) if q in '月年' or L.ok[q] else DASH for q in L.x}
    for q, a in zip(('月', '上', '同', '年', '去'), 'CDFHI'):
        c.eq(ws, f'{a}{r}', v[q], f'{what} {q}', tol)
    for a, p, q in (('E', '月', '上'), ('G', '月', '同'), ('J', '年', '去')):
        x, y = v[p], v[q]; c.eq(ws, f'{a}{r}', DASH if not (isn(x) and isn(y) and x and y) or not up else (x - y) / abs(y) if up == 'pct' else (x - y) * 100, f'{what} {p}比{q}', .0005 if up == 'pct' else .02)


def costs(c, L, bk):
    ws, n = '成本和效率', len(YS)
    for g, b in ((1, 'yk'), (2, 'rx')):
        for e in range(1, n + 2):
            i = e if e <= n else 0; r = bk.ys_row[g, e]; now = L.x['月'] or L.zero; c.eq(ws, f'B{r}', dv(now['e'][g, i], now['e'][g, 0], 0), f'{g} {e} 占比', .0005); five(c, ws, r, L, lambda x: x['e'][g, i], what=f'{g} 要素{e}', tol=.06); five(c, ws, bk.ys_row[g, e, '吨'], L, lambda x: dv(x['e'][g, i], x[b]), what=f'{g} 每吨{e}')
        five(c, ws, bk.ys_row[g, 'q'], L, lambda x: x[b], what=b)
    be = {}; Y = L.x['年'] or L.zero
    for q, a in (('月', 'C'), ('年', 'F')):
        x = L.x[q] or L.zero; made = x['e'][1, 0] + x['e'][2, 0]; ymade = Y['e'][1, 0] + Y['e'][2, 0]; share = min(1, x['v1'] / made) if made > 0 else min(1, Y['v1'] / ymade) if ymade > 0 else 0; q1 = x['xl']; bian = r2(x['cb'] * share + x['v2']); gu = r2(x['wq'] - bian); ok = q1 > 0 and x['sr'] > bian; bq = gu / ((x['sr'] - bian) / q1) if ok else DASH
        R = {'生产成本里变动的占': share, '销量': q1, '平均售价': dv(x['sr'], q1), '变动成本': bian, '固定成本': gu, '每吨变动成本': dv(bian, q1), '保本销量': bq, '保本售价': dv(x['wq'], q1), '安全边际': (q1 - bq) / q1 if ok else DASH}; be[q] = R
        for t, v in R.items():
            c.eq(ws, f'{a}{bk.be_row[t]}', v, f'{t} {q}', .0005 if t in ('生产成本里变动的占', '安全边际') else .06)
    items = rows_of(L.m.d, '货品')
    for (g, e), r in ((k, r) for k, r in bk.use_row.items() if isinstance(k, tuple)):
        us = [x.get('货单') or '' for x in items if x.get('货要') == YS[e - 1]]; u = {6: '升', 7: '度'}.get(e) or (us[0] if us and len(set(us)) == 1 else '单位不同' if us else ''); diff = u == '单位不同'; b = ('yk', 'rx')[g - 1]; X = {q: L.x[q] or L.zero for q in '月上年'}; c.eq(ws, f'B{r}', u); q = r2(X['月']['u'][g, e], 4); c.eq(ws, f'C{r}', '只看金额' if diff else q or '没录数量', f'用量 {g} {e}'); pt = lambda q: DASH if diff or not X[q]['u'][g, e] or X[q][b] <= 0 or not (q in '月年' or L.ok[q]) else X[q]['u'][g, e] / X[q][b]; a, d = pt('月'), pt('上')
        c.eq(ws, f'D{r}', a, '每吨用量', .0005); c.eq(ws, f'F{r}', d, '每吨用量上月', .0005); c.eq(ws, f'J{r}', pt('年'), '每吨用量本年', .0005); c.eq(ws, f'E{r}', (a - d) / d if isn(a) and isn(d) else DASH, '比上月', .0005)
        for a, q in (('H', '月'), ('I', '年')):
            c.eq(ws, f'{a}{r}', dv(X[q]['e'][g, e], X[q][b]), f'每吨金额 {q}')
    mo = L.w.mo; per = {id(L.x[q]): mo for q in '年去' if L.x[q]}; five(c, ws, bk.use_row['矿上的人数（平均每月）'], L, lambda x: x['rs'] / per.get(id(x), 1), what='人数'); five(c, ws, bk.use_row['每人每月原矿产量'], L, lambda x: dv(x['yk'], x['rs']), what='每人产量'); five(c, ws, bk.use_row['每掘进一米的承包费'], L, lambda x: dv(x['jf'], x['jn']), what='每米'); five(c, ws, bk.use_row['每剥离一方的承包费'], L, lambda x: dv(x['bf'], x['bn']), what='每方'); return be


def analysis(c, L, bk, be):
    ws, m, ob, w, A = '矿山经营分析', L.m, L.ob, L.w, L.A; K = bk.kpi_row; one = ob != 0; ton = ob and m.kind[ob] != 0
    F = {'原矿产量': lambda x: x['yk'], '掘进': lambda x: x['jm'], '剥离': lambda x: x['bl'], '剥采比': lambda x: dv(x['bl'], x['yk']), '入选原矿': lambda x: x['rx'], '产品产量': lambda x: x['cl'], '产率': lambda x: dv(x['cl'], x['rx']), '金属回收率': lambda x: dv(x['gc'], x['gr']) if ton and x['gc'] else DASH, '原矿平均品位／热值': lambda x: dv(x['gy'], x['gk']) if one else DASH, '销量': lambda x: x['xl'], '产销率': lambda x: x['xq'] / x['cl'] if x['cl'] > 0 else x['xs'] / x['yk'] if x['yk'] > 0 else DASH, '月底原矿库存': lambda x: x['q1'], '月底产品库存': lambda x: x['qp'], '平均售价': lambda x: dv(x['sr'], x['xl']), '收入': lambda x: x['sr'], '每吨完全成本': lambda x: dv(x['wq'], x['xl']), '毛利率': lambda x: dv(x['ml'], x['sr']), '每吨利润': lambda x: dv(x['jl'], x['xl']), '净利润': lambda x: x['jl']}
    assert set(F) == set(K), set(F) ^ set(K); [five(c, ws, K[t], L, f, 'pp' if t in ('产率', '金属回收率', '产销率', '毛利率') else 'pct', t, .0005 if t in ('产率', '金属回收率', '产销率', '毛利率') else .06) for t, f in F.items()]
    cost = lambda x: x['p']['a'] / x['p']['b'] if x['p']['b'] > 0 else x['p']['c'] / x['p']['d'] if x['p']['d'] else 0
    for t, p, a in (('原矿产量', lambda x: x['p']['产'], F['原矿产量']), ('销量', lambda x: x['p']['销'], F['销量']), ('收入', lambda x: x['p']['收'], F['收入']), ('每吨完全成本', cost, F['每吨完全成本']), ('净利润', lambda x: x['p']['利'], F['净利润'])):
        r = bk.plan_row[t]
        for q, (e, f, g) in (('月', 'CDE'), ('年', 'HIJ')):
            x = L.x[q] or L.zero; P, V = p(x) or '没填计划', a(x); c.eq(ws, f'{e}{r}', P, f'计划 {t} {q}', .06); c.eq(ws, f'{f}{r}', V, f'实际 {t} {q}', .06); c.eq(ws, f'{g}{r}', V / P if isn(P) and isn(V) and P > 0 else DASH, f'完成 {t} {q}', .0005); q == '月' and c.eq(ws, f'F{r}', V - P if isn(P) and isn(V) else DASH, f'差 {t}', .06)
    mv = {}
    for q, z, a, s in (('月', '上', 'C', 'D'), ('年', '去', 'F', 'H')):
        out, d = moves(A, ob, L.ks[q], L.ks[z]) if L.ok[z] and L.ok[q] else (None, 0); mv[q] = out, d; abs(sum(out.values()) - d) < .05 or c.bad.append((c.tag, ws, '模型自己不平', sum(out.values()), d)) if out else None
        for t in ('售价', '销量', '单位成本', '税费', '费用', '汇率', '停产损失', '所得税', '其他'):
            r = bk.mv_row[t]; c.eq(ws, f'{a}{r}', r2(out[t]) if out else DASH, f'{t}影响 {q}', .06); c.eq(ws, f'{s}{r}', out[t] / abs(d) if out and abs(d) > .005 else DASH, f'{t}占 {q}', .0005)
        c.eq(ws, f'{a}{bk.mv_row["合计"]}', r2(d) if out else DASH, f'利润变动 {q}', .08)
    c.text(ws, bk.mv_ok.split('!')[1].replace('$', ''), '✔', '利润变动核对'); structure(c, L, bk, ws); res = reserves(c, L, bk, ws); a = bk.trend
    for i in range(1, 13):
        r = a + i - 1; k = L.k - 12 + i; ok = 1 <= k; x = A.month(k, ob, L.cy) if ok else None; c.eq(ws, f'A{r}', '{:02d}年{}月'.format(A.ym(k)[0] % 100, A.ym(k)[1]) if ok else '')
        for q, f, t in (('B', lambda x: x['yk'], .01), ('C', lambda x: x['cl'], .01), ('D', lambda x: x['xl'], .01), ('E', lambda x: dv(x['cl'], x['rx'], 0), .0005), ('F', lambda x: dv(x['sr'], x['xl'], 0), .02), ('G', lambda x: dv(x['ml'], x['sr'], 0), .0005), ('H', lambda x: dv(x['wq'], x['xl'], 0), .02), ('I', lambda x: x['jl'], .02), ('J', lambda x: dv(x['jl'], x['sr'], 0), .0005)):
            c.eq(ws, f'{q}{r}', f(x) if ok else 0, f'走势 {i} {q}', t)
    say(c, L, bk, ws, be, mv, res)


def structure(c, L, bk, ws):
    A, m, w, ob = L.A, L.m, L.w, L.ob; k = L.k; y0 = k - w.mo + 1; S = [z for q in range(max(1, y0), k + 1) for z in A.get('S', q, ob)]; E = [z for q in range(max(1, y0), k + 1) for z in A.get('E', q, ob)]; r1 = L.A.avg(L.cy, k); Y = L.x['年'] or L.zero; ysr = sum(A.base(q, ob)['sr'] for q in L.ks['年']); r_y = Y['sr'] / ysr if ysr else 0
    for tag, n, key in (('产品', 8, 'p'), ('客户', 10, 'u')):
        X = {}
        for z in S:
            q = X.setdefault(z[key], [0, 0, 0, 0]); q[2] += z['je']; q[3] += z['n']
            if z['k'] == k: q[0] += z['je']; q[1] += z['n']
        for z in E:
            q = X.setdefault(z[key], [0, 0, 0, 0]); q[2] += z['ds']
            if m.mi(z['fd']) == k: q[0] += z['ds']
        order = m.pds if key == 'p' else m.units + [None]; R = sorted(X.items(), key=lambda t: -r2(t[1][2]) + order.index(t[0]) / 1e6); a = bk.sel_row[tag]; conv = lambda v: [r2(r2(v[0]) / r1) if r1 else 0, v[1], r2(r2(v[2]) * r_y), v[3]]; T = [r2(sum(v[0] for v in X.values()) / r1) if r1 else 0, sum(v[1] for v in X.values()), r2(sum(v[2] for v in X.values()) * r_y), sum(v[3] for v in X.values())]; rows = [(u or '（单位没登记）', conv(v)) for u, v in R]
        TS = [r2(x if len(rows) > n else sum(v[i] for _, v in rows)) for i, x in enumerate(T)]   # 占比除的是看得到的合计：每一行先四舍五入到分，再加起来
        for i in range(n):
            r = a + i; t, v = rows[i] if i < len(rows) else ('', [0] * 4); c.eq(ws, f'A{r}', t, f'{tag} 第{i + 1}名'); [c.eq(ws, f'{q}{r}', x, f'{tag} {t} {q}', .03) for q, x in zip('CDHI', v)]; c.eq(ws, f'E{r}', dv(r2(v[0]), TS[0], 0), f'{tag} {t} 占', .0005); c.eq(ws, f'J{r}', dv(r2(v[2]), TS[2], 0), f'{tag} {t} 占年', .0005); c.eq(ws, f'F{r}', dv(v[0], v[1], 0), f'{tag} {t} 均价', .03)
        r = a + n; more = len(rows) - n; c.eq(ws, f'A{r}', f'其他{tag}（{more} 个）' if more > 0 else ''); [c.eq(ws, f'{q}{r}', x - sum(v[i] for _, v in rows[:n]) if more > 0 else 0, f'其他{tag} {q}', .1) for i, (q, x) in enumerate(zip('CDHI', T))]; [c.eq(ws, f'{q}{r + 1}', x, f'{tag}合计 {q}', .1) for q, x in zip('CDHI', T)]
    a = bk.sel_row['币种']; M_, Y_ = L.x['月'] or L.zero, Y; tm, ty = sum(M_['x'][i] for i in range(N_BZ + 1)), sum(Y_['x'][i] for i in range(N_BZ + 1))
    for b in range(N_BZ + 1):
        r = a + b; c.eq(ws, f'A{r}', m.cyn(b) or ''); c.eq(ws, f'C{r}', M_['o'][b], f'币{b} 月原币'); c.eq(ws, f'D{r}', M_['x'][b], f'币{b} 月折', .03); c.eq(ws, f'E{r}', r2(M_['x'][b]) / r2(tm) if r2(tm) and M_['x'][b] else 0, '占', .0005); c.eq(ws, f'F{r}', Y_['o'][b], f'币{b} 年原币', .03); c.eq(ws, f'H{r}', Y_['x'][b], f'币{b} 年折', .06); o = r2(Y_['o'][b]); c.eq(ws, f'I{r}', Y_['b'][b] / o if o else 0, f'币{b} 实际汇率', .001); c.eq(ws, f'J{r}', r2(Y_['x'][b]) / r2(ty) if r2(ty) and Y_['x'][b] else 0, '占', .0005)
    e = m.rate(L.cy, w.end); cv = lambda v: r2(v / e) if e else 0; zg = open_(m, w, ob); r = bk.zg_row; c.eq(ws, f'C{r}', cv(sum(z['je'] for z in zg)), '暂估没结算', .03); days = [max(1, (w.end - z['day']).days) for z in zg]; q = m.par['看久']; c.eq(ws, f'D{r}', f'一共 {len(zg)} 笔，最久的已经 {max(days or [0])} 天；超过 {q} 天的有 {sum(d > q for d in days)} 笔。明细看【销售分析】。'); c.eq(ws, f'C{r + 1}', cv(late(m, w)), '过了账期', .06)


def open_(m, w, ob):
    """到月底还是暂估的：不是「按吨」、有金额、还没最终结算（或结算日在月底以后）"""
    return [z for z in m.S if z['day'] <= w.end and (ob == 0 or z['ob'] == ob) and z['jj'] and z['jj'] != JJ[0] and not (z['fd'] and z['fd'] <= w.end)]


def late(m, w):
    """客户过了账期还欠的，折本位币（月底汇率）"""
    t = 0
    for u, x in m.unit.items():
        q = N(x.get('单期')); b = w.orig(1, w.end).get(u, 0)
        if q > 0 and b > 0:
            new = sum(v for d, v, f, _ in m.P[1][u] if d and f == 0 and w.end - dt.timedelta(q) < d <= w.end); t += r2(r2(max(0, b - max(0, new))) * m.rate(m.ucy[u], w.end))
    return t


def reserves(c, L, bk, ws):
    m, w, ob = L.m, L.w, L.ob; obs = [o for o in m.obs if ob == 0 or o == ob]; has = [o for o in obs if N(L.A.min[o].get('矿储量')) > 0]; cl = sum(N(L.A.min[o].get('矿储量')) for o in has); got = sum(m.lq(o, L.k) for o in has); near = sum(m.lq(o, L.k) - m.lq(o, L.k - 12) for o in has); n = max(1, min(12, L.k)); yrs = max(0, cl - got) / (near / n * 12) if cl and near > 0 else DASH; e = m.rate(L.cy, w.end); cv = lambda v: r2(v / e) if e else 0
    fa = sum(x['bp'] for x in m.A if x['day'] <= w.end and (ob == 0 or x['ob'] == ob) and not (x['zp'] and YM(x['zp']) <= YM(w.end))); zj = m.bal(ZJG, w.end) if ob == 0 else max(0, m.flow(ZJG, m.start, w.end, ob)); lr = sum(L.A.base(k, ob)['jl'] for k in range(1, L.k + 1)); f, z, p = cv(fa), cv(zj), cv(lr); R = bk.res_row
    for t, v, tol in (('可采储量（启用那天）', cl, .01), ('启用以后一共采了', got, .01), ('还剩', max(0, cl - got), .01), ('近 12 个月产量', near, .01), ('照这个产量还能采', yrs, .001), ('投入：固定资产、井巷、采矿权原值', f, .03), ('投入：在建工程', z, .03), ('启用以后累计利润', p, .06), ('回本进度', p / (f + z) if f + z > 0 else DASH, .0005)):
        c.eq(ws, f'C{R[t]}', v, t, tol)
    return cl, near, yrs, n


def say(c, L, bk, ws, be, mv, res):
    """自动写的几句：照意思重写一遍，逐字比"""
    m, w, cu = L.m, L.w, m_ccy(L); x, u = L.x['月'] or L.zero, L.x['上']; big = lambda v: f'{v / 1e6:,.1f} 百万{cu}' if abs(v) >= 1e8 else f'{n0(v)} {cu}'; out = []; J = x['jl']; raw = L.A.base(L.k, L.ob); n0 = lambda v: f'{int(abs(r2(v)) + .5):,}'; pc = lambda v, k=1: f'{r2(v * 100, k):.{k}f}%'; up = lambda a, b, p='多', q='少': p if a >= b else q
    if raw['sr'] or raw['yk'] or raw['jl']:
        out.append(f'本月{"亏了 " if J < 0 else "净利润 "}{big(abs(J))}' + ('。' if not u or not u['jl'] else f'，比上个月{up(J, u["jl"])} {big(abs(J - u["jl"]))}。'))
    o, d = mv['月']
    if o and abs(d) >= 1:
        same = [(abs(r2(o[t])), -i, t) for i, t in enumerate(('售价', '销量', '单位成本', '税费', '费用', '汇率', '停产损失', '所得税', '其他')) if o[t] * d > 0]
        if same: v, _, t = max(same); out.append(f'利润比上个月{"多" if d > 0 else "少"}，影响最大的是「{t}」，让利润{"多" if d > 0 else "少"}了 {(f"{v / 1e6:,.1f} 百万" if v >= 1e8 else n0(v) + " ")}{m.bc}。')
    per = lambda x, i: (x['e'][1, i] + x['e'][2, i]) / x['yk']
    if u and x['yk'] > 0 and u['yk'] > 0 and per(x, 0) > 0 and per(u, 0) > 0 and abs(per(x, 0) / per(u, 0) - 1) >= .01:
        a, b = per(x, 0), per(u, 0); sg = 1 if a >= b else -1; T = sorted(((sg * (per(x, i) - per(u, i)), YS[i - 1]) for i in range(1, len(YS) + 1)), key=lambda t: -t[0]); out.append(f'采矿加选矿，每吨原矿花 {a:,.2f} {cu}，比上个月{"高" if sg > 0 else "低"} {pc(abs(a / b - 1))}，主要是「{T[0][1]}」' + (f'和「{T[1][1]}」' if T[1][0] > 0 else '') + '。')
    if not x['yk'] and x['ts'] > 0: out.append(f'本月没有出矿，停产损失 {big(x["ts"])}。')
    if x['xl'] > 0 and x['sr'] < x['wq']: a, b = x['sr'] / x['xl'], x['wq'] / x['xl']; out.append(f'本月平均每吨卖 {a:,.2f} {cu}，低于每吨完全成本 {b:,.2f}，每卖一吨亏 {b - a:,.2f}。')
    y = be['年']; g3 = lambda v: f'{v:,.2f}'
    if isn(y['安全边际']) and y['安全边际'] > 0: out.append(f'照本年的成本，卖到 {g3(y["保本销量"])} 吨保本；现在的销量还可以再少 {pc(y["安全边际"])} 才会亏。')
    Y = L.x['年'] or L.zero; P = Y['p']
    if P['产'] > 0 or P['收'] > 0 or P['利'] > 0: out.append('本年计划：' + ''.join(f'{t}完成 {pc(Y[b] / P[a], 0)}　' for t, a, b in (('产量', '产', 'yk'), ('收入', '收', 'sr'), ('利润', '利', 'jl')) if P[a] > 0))
    K = []
    for i, o_ in enumerate(o for o in m.obs if L.ob in (0, o)):
        for j, p in enumerate(m.pds):
            q = m.pm.get((L.k, o_, p)); s = sum(m.pm[k, o_, p]['xs'] for k in range(max(1, L.k - 2), L.k + 1) if (k, o_, p) in m.pm)
            if q and q['q1'] > 0 and s > 0: K.append((q['q1'] / (s / min(3, L.k)), -i, -j, p, o_))
    if K and max(K)[0] >= 2: v = max(K); out.append(f'{v[3]}（{v[4]}）的库存，照最近的销量够卖 {r2(v[0], 1):.1f} 个月。')
    zg = open_(m, w, L.ob)
    if zg: out.append(f'有 {len(zg)} 笔货还是暂估、没有最终结算，最久的 {max(max(1, (w.end - z["day"]).days) for z in zg)} 天了。')
    t = late(m, w); e = m.rate(L.cy, w.end)
    if t > 0: out.append(f'客户过了账期还欠 {big(t / e if e else 0)}（全公司），要去催。')
    if res[0] > 0 and res[1] > 0: out.append(f'照近 {res[3]} 个月的产量，填的储量还能采 {r2(res[2], 1):.1f} 年。')
    v = o['汇率'] if o else 0
    if o and abs(r2(v)) >= abs(d) * .2 + 1: out.append(f'汇率变动让本月利润比上个月{"多" if v > 0 else "少"}了 {(f"{abs(v) / 1e6:,.1f} 百万" if abs(v) >= 1e8 else n0(v) + " ")}{m.bc}。')
    for i in range(10):
        c.eq(ws, f'A{bk.say_rows[0] + i}', f'{i + 1}. {out[i]}' if i < len(out) else '', f'第{i + 1}句')


def m_ccy(L): return L.m.cyn(L.cy)


def span_(m, w, per):
    k = m.mi(w.end); return (k if per == '本月' else k - w.mo + 1), k


def mines(c, A, w, per, bk):
    ws, m = '各矿对比', A.m; a, b = span_(m, w, per); ks = [k for k in range(a, b + 1) if k >= 1]; who = m.obs + [None] * 0; NN = N_KC + 1
    def col(ob, only=False):
        X = [A.base(k, ob) for k in ks]; s = lambda f: sum(f(x) for x in X); v = {q: s(lambda x: x[q]) for q in ('yk', 'rx', 'cl', 'xl', 'sr', 'cb', 'ts', 'pk')}; v['ml'] = v['sr'] - v['cb'] - v['ts'] - v['pk']; v.update({f'f{g}': s(lambda x: x['own'][g]) for g in ALLOC}); v['qt'] = s(lambda x: x['qq'] - x['h5']); v['own'] = v['ml'] - sum(v[f'f{g}'] for g in ALLOC) + v['qt']; v['ft'] = s(lambda x: sum(x['al'].values())); v['hd'] = -sum(A.T[k] for k in ks) if ob in (0, None) else 0; v['lr'] = v['own'] - v['ft'] + v['hd']; full = v['cb'] + v['ts'] + v['pk'] + sum(v[f'f{g}'] for g in ALLOC) + v['ft']; v['jj'], v['dw'], v['dl'], v['mr'] = (dv(x, y, 0) for x, y in ((v['sr'], v['xl']), (full, v['xl']), (v['lr'], v['xl']), (v['ml'], v['sr']))); return v
    zero = {k: 0 for k in col(None)}
    for i in range(NN + 1):
        q = CL(3 + i); ob = 0 if i == 0 else None if i == NN else m.obs[i - 1] if i <= len(m.obs) else ''; v = zero if ob == '' else col(ob); 0 < i < NN and c.eq(ws, f'{q}5', ob)
        for k, x in v.items():
            c.eq(ws, f'{q}{bk.mine[k]}', x, f'{ob} {k}', .0005 if k == 'mr' else .06)
    c.text(ws, bk.obj_ok.split('!')[1].replace('$', ''), '✔', '合计＝利润表')


def tons(c, L, bk):
    ws, T, n = '吨成本', bk.tn, len(YS); A, w = L.A, L.w; Mx = {0: L.x['年'] or L.zero}
    for mo in range(1, 13):
        k = L.k - w.mo + mo; Mx[mo] = A.month(k, L.ob, L.cy) if k >= 1 and mo <= w.mo else L.zero
    for mo, x in Mx.items():
        q = CL(3 + mo)
        for g, b in ((1, 'yk'), (2, 'rx')):
            c.eq(ws, f'{q}{T[g, "q"]}', x[b], f'{mo} {b}')
            for e in list(range(1, n + 1)) + ['合']:
                v = x['e'][g, 0 if e == '合' else e]; c.eq(ws, f'{q}{T[g, e]}', v, f'{mo}月 {g} {e}', .06); c.eq(ws, f'{q}{T[g, (e, "吨")]}', dv(v, x[b], 0), f'{mo}月 每吨 {g} {e}')
        c.eq(ws, f'{q}{T[3, "q"]}', x['xl'], f'{mo} 销量')
        for k, f in dict(csr=x['sr'], ccb=x['cb'], cts=x['ts'], cpk=x['pk'], ck38=x['k'][38], ck39=x['k'][39], ck40=x['k'][40], ck41=x['k'][41], cwq=x['wq'], cjl=x['jl']).items():
            c.eq(ws, f'{q}{T[3, k]}', dv(f, x['xl'], 0), f'{mo}月 每吨 {k}', .03)


def stocks(c, m, w, per):
    ws = '产销存'; a, b = span_(m, w, per); ks = [k for k in range(max(1, a), b + 1)]; R = []; first = max(1, a)
    for o in m.obs:
        X = [m.mm[k, o] for k in ks]; s = lambda q: sum(x[q] for x in X); lo, hi = (X[0], X[-1]) if X and a >= 1 else ({'q0': 0, 'v0': 0}, X[-1] if X else {'q1': 0, 'v1': 0}); R.append((o, '（原矿）', [lo['q0'], lo['v0'], s('yk'), s('ci'), s('rx'), s('vr'), s('xs'), s('vx'), s('pd'), s('vp'), hi['q1'], hi['v1']]))
    for o in m.obs:
        for p in m.pds:
            X = [m.pm[k, o, p] for k in ks if (k, o, p) in m.pm]
            if X:
                s = lambda q: sum(x[q] for x in X); z = a >= 1; R.append((o, p, [X[0]['q0'] * z, X[0]['v0'] * z, s('q'), s('ci'), 0, 0, s('xs'), s('vx'), s('pd'), s('vp'), X[-1]['q1'], X[-1]['v1']]))
    R = [x for x in R if any(abs(v) > .00004 for v in x[2])]; T = [0] * 12
    for i, (o, p, v) in enumerate(R):
        r = 7 + i; c.eq(ws, f'A{r}', o); c.eq(ws, f'B{r}', p)
        for j, (q, x) in enumerate(zip('CDEFHIJKLMNO', v)):
            T[j] += x; c.eq(ws, f'{q}{r}', x, f'{o} {p} {q}')
        c.eq(ws, f'G{r}', dv(v[3], v[2], 0), '每吨成本'); c.eq(ws, f'P{r}', v[11] / v[10] if v[10] > 0 else 0, '月底每吨')
    c.eq(ws, f'A{7 + len(R)}', '', '多出来的行'); [c.eq(ws, f'{q}6', x, f'合计 {q}', .06) for q, x in zip('CDEFHIJKLMNO', T)]; c.text(ws, 'K3', '✔', '跟总账')


def sales(c, A, w, per, bk):
    ws, m = '销售分析', A.m; a, b = span_(m, w, per); X = {}
    for k in range(max(1, a), b + 1):
        us = A.avg(1, k)
        for o in m.obs:
            for z in A.get('S', k, o):
                q = X.setdefault((o, z['p']), [0] * 5); q[0] += z['n']; q[1] += z['t']; q[2] += z['je']; q[4] += z['je'] / us if us else 0
            for z in A.get('E', k, o):
                q = X.setdefault((o, z['p']), [0] * 5); q[2] += z['ds']; q[4] += z['ds'] / us if us else 0
            for p in m.pds:
                v = m.pm.get((k, o, p), {}).get('vx') if not m.israw(p) else None
                if v: X.setdefault((o, p), [0] * 5)[3] += v
            if m.mm[k, o]['vx']:
                X.setdefault((o, next((z['p'] for q in range(1, b + 1) for z in A.get('S', q, o) if m.israw(z['p'])), None)), [0] * 5)[3] += m.mm[k, o]['vx']
    Y = {}
    for (o, p), v in X.items():                                     # 一个矿的原矿不管叫什么都算一行
        q = Y.setdefault((o, '（原矿）' if p is None or m.israw(p) else p), [0] * 5); q[:] = [x + y for x, y in zip(q, v)]
    combos = [(o, p) for o in m.obs for p in m.pds if not m.israw(p)]; combos = [x for x in combos if x in {(o, p) for k, o, p in m.pm if any(m.pm[k, o, p][q] for q in ('q', 'xs', 'pd', 'q0', 'q1'))} | set(Y)] + [(o, '（原矿）') for o in m.obs]; R = sorted([(x, v) for x, v in Y.items() if any(abs(q) > .004 for q in v[:4])], key=lambda z: (-r2(z[1][2]), combos.index(z[0])))
    for i, ((o, p), v) in enumerate(R):
        r = 8 + i; c.eq(ws, f'A{r}', o); c.eq(ws, f'B{r}', p); g = r2(v[2] - v[3])
        for q, x, t in zip('CDEFGHIJ', (v[0], v[1], v[2], dv(v[2], v[0], 0), v[3], g, dv(g, v[2], 0), dv(v[4], v[0], 0)), (.01, .01, .03, .03, .03, .05, .0005, .02)):
            c.eq(ws, f'{q}{r}', x, f'{o} {p} {q}', t)
    c.eq(ws, f'A{8 + len(R)}', '', '多出来的行'); r = bk.xs_tot; T = [sum(v[i] for _, v in R) for i in range(4)]; [c.eq(ws, f'{q}{r}', x, f'合计 {q}', .06) for q, x in zip('CDEG', T)]
    L = sorted(open_(m, w, 0), key=lambda z: (z['day'], z['i'])); r = bk.zgl
    for i, z in enumerate(L[:150]):
        q = r + i; [c.eq(ws, f'{a}{q}', x, f'暂估第{i + 1}笔 {a}') for a, x in zip('ABCDEFGHIJ', (z['day'], z['u'] or '（没登记）', z['ob'], z['p'], z['ht'], z['zg'], m.cyn(z['cy']), z['je'], (w.end - z['day']).days, z['i'] + 5))]
    len(L) < 150 and c.eq(ws, f'A{r + len(L)}', '', '多出来的行')


def tkit_names():
    from tkit import NAMES
    return NAMES


def exchange(c, w, bk):
    ws, m = '汇兑', w.m; a = bk.fx_a; use = {x['cy'] for x in m.acc.values()} | {k[1] if k[0] == '薪' else m.ucy[k[1]] for k, _ in m.cum if k[0] != '账'}
    for i in range(1, N_BZ + 1):
        r = a + i - 1; p = w.beg - dt.timedelta(1); x, y = m.rate(i, p) if p >= m.start else 0, m.rate(i, w.end); c.eq(ws, f'A{r}', m.ccys[i - 1] or ''); c.eq(ws, f'C{r}', x, f'汇率{i} 上月底', .0001); c.eq(ws, f'D{r}', y, f'汇率{i} 月底', .0001); c.eq(ws, f'E{r}', m.ana.avg(i, m.mi(w.end)), f'汇率{i} 平均', .0002); c.eq(ws, f'F{r}', y / x - 1 if x and y else DASH, '比上月', .00001); L = [d for d, _ in m.fxr.get(i, ()) if d <= w.end]; c.eq(ws, f'G{r}', L[-1] if L else ''); c.eq(ws, f'H{r}', '' if not m.ccys[i - 1] else ('※ 在用，但是没登记汇率' if i in use else '没登记，用到时再填') if not y else '△ 这个月还没登记新汇率' if i in use and L[-1] < w.beg else '', f'汇率{i} 提醒')
    pre = YM(w.beg - dt.timedelta(1)); y0 = YM(w.prev); R = {}
    for (k, ym), (o, b, d) in m.cum.items():
        if ym == YM(w.end):
            d1, d0 = (m.cum.get((k, q), (0, 0, 0))[2] for q in (pre, y0))
            if o or d != d1 or d != d0:
                g = 1 if k[0] == '账' else -1 if k[0] == '薪' else SIDES[k[0]]['s']; nm = k[1] if k[0] != '薪' else f'应付工资（{m.cyn(k[1])}）'; code = m.acc[k[1]]['k'] if k[0] == '账' else WG if k[0] == '薪' else SIDES[k[0]]['k']; cy = m.acc[k[1]]['cy'] if k[0] == '账' else k[1] if k[0] == '薪' else m.ucy[k[1]]; R[nm, code] = (o, m.rate(cy, w.end), b + d, b + d1, d - d1, d - d0, g)
    got, r, T = {}, bk.fx_l, [0] * 4; names = {v: k for k, v in dict((k, n) for k, _, n in KMB).items()}
    while c.v(ws, f'A{r}') not in (None, ''):
        got[c.v(ws, f'A{r}'), str(c.v(ws, f'B{r}')).split('／')[0]] = r; r += 1
    km = {k: n for k, (_, n) in tkit_names().items()}; want = {(n, km[k]): v for (n, k), v in R.items()}; c.n += 1; set(got) == set(want) or c.bad.append((c.tag, ws, '几户不一样', set(got) ^ set(want)))
    for x, r in got.items():
        if x in want:
            v = want[x]
            for i, (q, z) in enumerate(zip('CDEFGH', v[:6])):
                z = z if q == 'D' else z * v[6]; c.eq(ws, f'{q}{r}', z, f'{x} {q}', .0001 if q == 'D' else .02)
                if i > 1: T[i - 2] += z
    [c.eq(ws, f'{q}{bk.fx_t}', x, f'合计 {q}', .1) for q, x in zip('EFGH', T)]
    for mo in range(1, 13):
        x, y = w.month(mo); al = -m.flow(50, x, y) if mo <= w.mo else 0; rv = -sum(sg * -d for e, k, q, sg, d in m.rv if x <= e <= y) if mo <= w.mo else 0; c.eq(ws, f'S{5 + mo}', al, f'{mo}月 汇兑', .03); c.eq(ws, f'R{5 + mo}', rv, f'{mo}月 调汇', .03); c.eq(ws, f'Q{5 + mo}', al - rv, f'{mo}月 已实现', .05)


def foreign(c, A, w, cy, bk):
    """利润逐月÷平均汇率；资产负债÷月底汇率；资本、分红÷当天汇率；差额放折算差额"""
    ws, m = '折算报表', A.m; r = m.rate(cy, w.end); r0 = m.rate(cy, m.start); k1 = m.mi(w.end); ks = [k for k in range(k1 - w.mo + 1, k1 + 1)]
    def pl(d, k):
        a = A.avg(cy, k) if k >= 1 else 0
        if not a: return 0
        y, mo = A.ym(k); return r2(w.pl(d, dt.date(y, mo, 1), eom(y, mo)) / a)
    row = {}
    for i, (t, d, st) in sorted(enumerate(PL), key=lambda z: isinstance(z[1][1], list)):
        q = 5 + i; f = (lambda k: pl(d, k)) if isinstance(d, int) else (lambda k: r2(sum((1 if x[0] == '+' else -1) * row[int(x[1:])][k] for x in d))); v = {k: f(k) for k in ks}
        if isinstance(d, int): row[d] = v
        c.eq(ws, f'B{q}', v[k1], f'{t} 折本月', .06); c.eq(ws, f'C{q}', sum(v.values()), f'{t} 折本年', .1)
        if t.startswith('四、净利润'): net = sum(v.values())
    X = tkit.balance_items(w, w.end); at = bk.zs['at']; Z = {t: r2(X[t] / r) if r else 0 for t in ASSETS_ + LIABS if t not in SUMS_}; fx = lambda v, d: r2(v / m.rate(cy, d)) if m.rate(cy, d) else 0; op = lambda k: r2(-sum(j[2] for j in m.J if j[0] is None and j[1] == k)); Z['实收资本'] = (r2(op(CAP_) / r0) if r0 else 0) - sum(fx(j[2], j[0]) for j in m.J if j[0] and j[0] <= w.end and j[1] == CAP_)
    ks_ = range(1, k1 + 1); zx = lambda k: -m.flow(ZX_, *(lambda y, mo: (dt.date(y, mo, 1), eom(y, mo)))(*A.ym(k))); jl = lambda k: A.base(k, 0)['jl']; dv0 = lambda v, k: r2(r2(v) / A.avg(cy, k)) if A.avg(cy, k) else 0; Z['专项储备'] = (r2(op(ZX_) / r0) if r0 else 0) + sum(dv0(zx(k), k) for k in ks_)
    # 前年以前的调汇合在一起，照前年 12 月的平均汇率折
    old = [k for k in ks_ if A.ym(k)[0] <= w.y - 2]; kp = max(old, default=0); opn = sum(j[2] for j in m.J if j[0] is None and j[1] not in (CAP_, ZX_)) ; und = -sum(j[2] for j in m.J if j[0] is None and j[1] == DIV); und = X['未分配利润'] * 0 + sum(j[2] for j in m.J if j[0] is None)
    before = [k for k in ks_ if k <= k1 - w.mo]; q = (r2(und / r0) if r0 else 0) + sum(dv0(jl(k) + (A.T[k] if k in old else 0), k) for k in before) + (dv0(-sum(A.T[k] for k in old), kp) if kp else 0) + net - sum(fx(j[2], j[0]) for j in m.J if j[0] and j[0] <= w.end and j[1] == DIV); Z['未分配利润'] = q
    for t in ASSETS_ + LIABS:
        if t in SUMS_: Z[t] = r2(eval(SUMS_[t](lambda q: f'({r2(Z[q])!r})')))
    A_, L_ = ASSETS_[-1], LIABS[-1]; gap = r2(Z[A_] - Z[L_]); Z[L_] = Z[A_]
    for t in ASSETS_ + LIABS:
        c.eq(ws, f'F{at[t]}', X[t], f'{t} 本位币', .03); c.eq(ws, f'G{at[t]}', Z[t], f'{t} 折', .3)
    c.eq(ws, f'G{at["差额"]}', gap, '折算差额', .3); [c.eq(ws, f'{q}{bk.zs["end"]}', 0, '核对', .011) for q in 'FG']


def home(c, L, bk):
    ws, r = '首页', bk.hm
    for j, q in enumerate(('月', '上', '年')):
        x = L.x[q] or L.zero; [c.eq(ws, f'{a}{r + j}', v, f'首页矿山段 {q} {a}', .03) for a, v in zip('CDEFGHIJ', (x['yk'], x['cl'], x['xl'], x['sr'], x['jl'], dv(x['sr'], x['xl'], 0), dv(x['wq'], x['xl'], 0), dv(x['jl'], x['xl'], 0)))]
    m, w = L.m, L.w; r = bk.hc
    for b in range(N_BZ + 1):
        o = sum(r2(m.acc[a]['oy'] + sum(z['ys'] - z['yz'] for z in m.M if z['a'] == a and z['day'] <= w.end) + sum(z['cz'] for z in m.M if z['o'] == a and z['day'] <= w.end) + sum(q[2] for q in m.biz_ if q[1] == a and q[0] <= w.end)) for a in m.accs if m.acc[a]['cy'] == b); q = CL(3 + b); c.eq(ws, f'{q}{r}', m.cyn(b) or ''); c.eq(ws, f'{q}{r + 1}', o, f'币{b} 手上', .02); c.eq(ws, f'{q}{r + 2}', o * m.rate(b, w.end), f'币{b} 手上折', .02)
