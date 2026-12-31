"""独立模型：产值计量、分包机械怎么记账，项目几张报表该是多少。照业务规则从资料直接算，不看表格的公式。"""
import collections as Co, datetime as dt
import km
from km import *
no_ = '没登记的单位'
RATE_ = lambda a, b: a / b if b else 0


class Model(km.Model):
    def open(s):
        super().open(); s.PJ = {}
        for x in rows_of(s.d, '对象'):
            g = lambda k: N(x.get(k)); rt = lambda k, p: s.par[p] if x.get(k) is None else N(x[k]); ow = x.get('业主') if x.get('业主') in s.unit else None
            s.PJ[x['对象']] = p = dict(ow=ow, own=x.get('业主') or '', ht=r2(g('合同') + g('补充')), jr=rt('进率', '默进'), zr=rt('质率', '默质'), dq=x.get('质到'), gl=g('管率'), zt=x.get('状态') or '', mb=[g(f'目{i}') for i in range(1, 6)], cz=g('初产'), sk=g('初收'), zb=g('初质'), fk=g('初付'), cb=[g(f'初成{i}') for i in range(1, 6)], x=x); ys = r2(p['cz'] - p['sk'] - p['zb'])
            if ys or p['zb']:
                s.J += [(None, AR, ys, '项', x['对象']), (None, ZB_R, p['zb'], '项', x['对象'])]; s.side(1, ow, None, ys, 0); s.side(3, ow, None, p['zb'], 0)
        s.DP0 = [x for x in rows_of(s.d, '保期') if x.get('保号') is not None]; s.J += [(None, BZJ, N(x.get('保额')), '期', None) for x in s.DP0]

    def biz(s):
        s.CZ, s.JX = [], []
        for i, x in enumerate(s.T[CZ]):
            if not s.ok(x.get('日期')):
                continue
            ob = x.get('对象') if x.get('对象') in s.PJ else None; p = s.PJ[ob] if ob else dict(ow=None, jr=s.par['默进'], zr=s.par['默质']); je = N(x.get('金额')); zb = r2(x['质改'] if x.get('质改') is not None else je * p['zr']); jd = r2(x['进改'] if x.get('进改') is not None else je * p['jr']); rev = R_BG if x.get('类型') == '变更签证' else R_JD; day, u = x['日期'], p['ow']
            s.CZ.append(z := dict(i=i, day=day, ob=ob, u=u, je=je, zb=zb, jd=jd, qk=r2(je - zb), rev=rev, qs=x.get('期数') or '')); s.post(day, '产', [(AR, je), (rev, -je)], ob); s.post(day, '产', [(ZB_R, zb), (AR, -zb)], ob); s.side(1, u, day, z['qk'], 0); zb and s.side(3, u, day, zb, 0); s.due(1, day, u, je)
        for i, x in enumerate(s.T[JX]):
            if not s.ok(x.get('日期')):
                continue
            ob = x.get('对象') if x.get('对象') in s.PJ else None; own = x.get('类型') == '自有机械台班'; k = LXT.get(x.get('类型'), K_FB); je = r2(x['实额']) if x.get('实额') is not None else r2(N(x.get('数量')) * N(x.get('单价'))); kk, zb = (0, 0) if own else (N(x.get('扣款')), N(x.get('质扣'))); cb = r2(je - kk); u = x.get('单位') if x.get('单位') in s.unit else None; day = x['日期']; yf = 0 if own else r2(cb - zb)
            s.JX.append(dict(i=i, day=day, ob=ob, own=own, k=k, je=je, kk=kk, zb=zb, cb=cb, yf=yf, u=u))
            if own:
                s.J += [(day, K_JX, cb, '机', ob), (day, K_JX, -cb, '机', None)]; continue
            s.post(day, '机', [(k, cb), (AP, -yf), (ZB_P, -zb)], ob); s.side(2, u, day, yf, 0); zb and s.side(4, u, day, zb, 0); s.due(2, day, u, cb)
        s.days = [z['day'] for z in s.CZ + s.JX]

    def one(s, a, b):
        L = []
        for z in s.CZ:
            if a <= z['day'] <= b:
                u = z['u'] or no_; nil(z['je']) or L.append((z['day'], 0, z['i'], [(AR, u, z['je'], 0), (z['rev'], z['ob'] or '', 0, z['je'])])); nil(z['zb']) or L.append((z['day'], 1, z['i'], [(ZB_R, u, z['zb'], 0), (AR, u, 0, z['zb'])]))
        return L

    def tail(s, a, b):
        L = [z for z in s.JX if a <= z['day'] <= b]; P = [z for z in L if not z['own']]; Q = [z for z in L if z['own']]
        return [[(z['k'], z['ob'] or '没选项目', z['cb'], 0) for z in P] + [(AP, z['u'] or no_, 0, z['yf']) for z in P] + [(ZB_P, z['u'] or no_, 0, z['zb']) for z in P], [(K_JX, z['ob'] or '没选项目', z['cb'], 0) for z in Q] + [(K_JX, '公共的机械费', 0, z['cb']) for z in Q]]

    # ---------- 项目的数
    def cash(s, ob, a, b):
        """项目的 (收款, 付款)：借款、内部转账不算。ob：名称、None＝没选项目、0＝全部项目"""
        hit = lambda x: x is not None if ob == 0 else x == ob; i = o = 0
        for z in s.M:
            if hit(z['ob']) and (z['sx'] or 0) == 0 and a <= z['day'] <= b:
                i += z['sr']; o += z['zc']
        return r2(i), r2(o + sum(z['amt'] for z in s.E if hit(z['ob']) and z['a'] and a <= z['day'] <= b))

    def balp(s, k, ob, day):
        return r2(sum(j[2] for j in s.idx(k) if j[4] == ob and (j[0] is None or j[0] <= day)))

    def cum(s, k, ob, day):
        return sum(j[2] for j in s.idx(k) if j[4] == ob and j[0] is not None and j[0] <= day)

    def proj(s, ob, day):
        p = s.PJ[ob]; Z = [z for z in s.CZ if z['ob'] == ob and z['day'] <= day]; z = dict(p); z['cz'] = r2(p['cz'] + sum(q['je'] for q in Z)); z['kz'] = r2(p['zb'] + sum(q['zb'] for q in Z)); jd = r2(r2(p['cz'] * p['jr']) + sum(q['jd'] for q in Z)); got = lambda k: sum(q['amt'] for q in s.M if q['other'] == k and q['ob'] == ob and q['day'] <= day)
        z['sk'], z['sz'] = r2(p['sk'] + got(AR)), r2(got(ZB_R)); z['ys'], z['yz'] = s.balp(AR, ob, day), s.balp(ZB_R, ob, day); z['c'] = [r2(p['cb'][i] + s.cum(k, ob, day)) for i, (k, _) in enumerate(CB5)]; z['tc'] = r2(sum(z['c'])); z['tm'] = r2(sum(p['mb'])); i, o = s.cash(ob, dt.date(1900, 1, 1), day); z['zs'], z['zf'] = r2(p['sk'] + i), r2(p['fk'] + o)
        z['js'] = p['zt'] in ('已结算', '已关闭'); z['wc'] = z['cz'] / p['ht'] if p['ht'] > 0 else 0; z['yr'] = z['cz'] if z['js'] else max(p['ht'], z['cz']); z['yc'] = z['tc'] if z['js'] else 0 if not z['tm'] else r2(z['tc'] + max(0, 1 - z['wc']) * z['tm']); z['yl'] = r2(z['yr'] - z['yc']) if z['yc'] else 0; z['gf'] = r2(z['yr'] * p['gl'])
        wait = 0 if z['js'] else max(0, z['cz'] - z['kz'] - jd); z['due'] = r2(max(0, z['ys'] - wait)); q = p['dq']; z['zx'] = 0 if z['yz'] <= .004 else (3 if z['js'] or p['zt'] == '已完工' else 0) if not q else 1 if q <= day else 2 if q <= day + dt.timedelta(int(s.par['提前'])) else 0
        z['tx'] = 1 if z['tm'] and z['tc'] > z['tm'] + .005 else 2 if z['cz'] + .005 < z['tc'] else 3 if z['tm'] and z['wc'] < 1 and z['tc'] > z['tm'] * z['wc'] * 1.05 + .005 else 4 if not z['tm'] else 0
        return z

    def deposits(s, day):
        """每个编号：[哪一种, 编号, 工程, 交给谁, 日期, 交的, 退的, 应退]"""
        R = {}; key = lambda v: str(int(v) if isinstance(v, float) and v == int(v) else v).strip()
        for x in s.DP0:
            R.setdefault(key(x['保号']), dict(t=x.get('保类') or '', ob=x.get('保目') or '', dw=x.get('保位') or '', d=x.get('保日'), jf=N(x.get('保额')), tf=0, dq=x.get('保到'), n=0))
        for z in s.M:
            if z['k'] != BZJ or z.get('保号') in (None, ''):
                continue
            r = R.setdefault(key(z['保号']), dict(t=z['cat'], ob=z['ob'] or z.get('摘要') or '', dw=z['uu'], d=z['day'], jf=0, tf=0, dq=None, n=0))
            if z['day'] <= day:
                r['jf'] += z['zc']; r['tf'] += z['sr']; r['n'] += 1; q = z.get('到期'); r['dq'] = max(filter(None, [r['dq'], q]), default=None)
        for k, r in R.items():
            r['jf'], r['tf'] = r2(r['jf']), r2(r['tf']); r['yu'] = r2(r['jf'] - r['tf']); q = r['dq']; r['st'] = 4 if r['yu'] < -.004 else 0 if r['yu'] <= .004 else 3 if not q else 1 if q <= day else 2 if q <= day + dt.timedelta(int(s.par['提前'])) else 5
        return {k: r for k, r in R.items() if r['jf'] or r['tf']}


# ====================================================================== 报表选法、逐项比
def select(k, m, bk):
    P = [None] + list(m.PJ); g = lambda i: P[1 + i % (len(P) - 1)] if len(P) > 1 else None; zt = [z['zt'] for z in m.PJ.values() if z['zt']]; m.sel_ = v = dict(all=['全部', zt[0] if zt else '在建', '全部', '在建'][k], one=g(k), sub=[None, g(1), None, g(2)][k], dep=['没退的', '全部', '全部', '没退的'][k], cash=[None, g(0), g(3), None][k])
    return {('项目一览', 'B3'): v['all'], ('项目成本', 'B3'): v['one'], ('分包结算', 'B3'): v['sub'], ('保证金', 'C3'): v['dep'], ('项目垫资', 'B3'): v['cash']}


WD = {1: '※', 2: '※', 3: '△', 4: '△', 0: ''}


def compare(c, w, m, sel, bk):
    v = m.sel_; end = w.end; P = {n: m.proj(n, end) for n in m.PJ}; v_all(c, w, m, bk, P, v['all']); v_due(c, w, m, bk, P); v_cost(c, w, m, bk, P, v['one']); v_sub(c, w, m, bk, v['sub']); v_dep(c, w, m, bk, v['dep'], P); v_cash(c, w, m, bk, v['cash'])
    ws = '首页'; L = sorted(((n, z) for n, z in P.items() if not z['js']), key=lambda q: (-q[1]['cz'], list(P).index(q[0])))[:8]
    for i, (n, z) in enumerate(L):
        r = bk.home8 + i; c.eq(ws, f'B{r}', n); [c.eq(ws, f'{q}{r}', x, f'{n} {q}') for q, x in zip('DEGHIKL', (z['ht'], z['cz'], z['ys'], z['tc'], z['cz'] - z['tc'], z['zf'] - z['zs'], z['yl']))]
    c.eq(ws, f'B{bk.home8 + len(L)}', '') if len(L) < 8 else None
    s = {c.v(ws, f'B{r}'): str(c.v(ws, f'D{r}')) for r in range(bk.chk[0], bk.chk[1] + 1)}; late = sum(r['yu'] for r in m.deposits(end).values() if r['st'] == 1); want = {'项目成本有没有超过目标': any(z['tx'] == 1 for z in P.values()), '保证金到期了没退': late > .004, '质保金到期了没收回来': any(z['zx'] == 1 for z in P.values()), '有没有收了工程款没选项目': abs(sum(z['amt'] for z in m.M if z['other'] in (AR, ZB_R) and not z['ob'] and z['day'] <= end)) > .005}
    for t, bad in want.items():
        c.n += 1; t in s and s[t].startswith('※') == bad or c.bad.append((c.tag, ws, t, s.get(t), bad))


def v_all(c, w, m, bk, P, pick):
    ws = '项目一览'; r = bk.all['a']; T = Co.Counter()
    for n, z in P.items():
        if pick != '全部' and z['zt'] != pick:
            continue
        c.eq(ws, f'A{r}', n); c.eq(ws, f'B{r}', z['zt']); c.eq(ws, f'C{r}', z['own']); X = dict(D=z['ht'], E=z['cz'], G=z['sk'], I=z['ys'], J=z['yz'], K=z['tc'], L=z['cz'] - z['tc'], N=z['zf'], O=z['zf'] - z['zs'], P=z['tm'], Q=z['yc'], R=z['yl'], S=z['gf'], T=z['yl'] - z['gf'])
        [c.eq(ws, f'{q}{r}', x, f'{n} {q}', .021) for q, x in X.items()]; T.update(X); [c.eq(ws, f'{q}{r}', x, f'{n} {q}', .0002) for q, x in dict(F=z['wc'], H=RATE_(z['sk'], z['cz']), M=RATE_(z['cz'] - z['tc'], z['cz'])).items()]; c.text(ws, f'U{r}', WD[z['tx']]); r += 1
    c.eq(ws, f'A{r}', '', '多出来的行'); [c.eq(ws, f'{q}6', x, f'合计 {q}', .1) for q, x in T.items()]; i, o = m.cash(None, dt.date(1900, 1, 1), w.end)
    for q, x in dict(I=w.bal(AR) - sum(z['ys'] for z in P.values()), J=w.bal(ZB_R) - sum(z['yz'] for z in P.values()), K=sum(m.cum(k, None, w.end) for k, _ in CB5), N=o, O=o - i).items():
        c.eq(ws, f'{q}7', x, f'没选项目 {q}', .1)
    c.text(ws, 'D3', f'{w.y}年'); c.n += 1; '※' in str(c.v(ws, 'D3')) and c.bad.append((c.tag, ws, 'D3', c.v(ws, 'D3')))


def v_due(c, w, m, bk, P):
    ws = '应收工程款'; r = bk.due_['a']; A = 0
    for n, z in P.items():
        if not (z['cz'] or z['ys'] or z['yz'] or z['sk']):
            continue
        last = max([q['day'] for q in m.M if q['other'] == AR and q['ob'] == n and q['sr'] > 0 and q['day'] <= w.end], default=None); c.eq(ws, f'A{r}', n); X = dict(D=z['cz'], E=z['kz'], F=z['cz'] - z['kz'], G=z['sk'], H=z['cz'] - z['kz'] - z['sk'] - z['ys'], I=z['ys'], J=z['due'], K=z['ys'] - z['due'], M=z['yz']); [c.eq(ws, f'{q}{r}', x, f'{n} {q}', .021) for q, x in X.items()]
        g = c.v(ws, f'L{r}'); c.eq(ws, f'L{r}', (last - dt.date(1899, 12, 30)).days if last else 0, f'{n} 最近收款') if not isinstance(g, dt.date) else c.eq(ws, f'L{r}', last); c.text(ws, f'O{r}', {1: '※', 2: '△', 3: '△', 0: '多收' if z['ys'] < -.004 else ''}[z['zx']]); r += 1; A += z['ys']
    c.eq(ws, f'A{r}', '', '多出来的行'); c.eq(ws, 'I6', w.bal(AR) - A, '没选项目', .05); c.text(ws, 'D3', '✔')


def v_cost(c, w, m, bk, P, one):
    ws = '项目成本'; z = P.get(one); d0 = w.prev; f = lambda k, a, b: r2(m.flow(k, a, b, one)) if one else 0; tot = Co.Counter()
    for i, (k, t) in enumerate(CB5):
        r = 11 + i; mb, a = (z['mb'][i], z['c'][i]) if z else (0, 0); go = r2(mb * min(1, z['wc'])) if z else 0; yr, mo = f(k, w.y0, w.end), f(k, w.beg, w.end); X = dict(B=mb, C=go, D=a - yr, E=yr, F=mo, G=a, I=mb - a if mb else 0, J=a - go if mb else 0); [c.eq(ws, f'{q}{r}', x, f'{one} {t} {q}', .021) for q, x in X.items()]; tot.update({q: X[q] for q in 'BCDEFG'})
        c.text(ws, f'K{r}', '' if not mb and not a else '△' if not mb else '※' if a > mb + .005 else '△' if a > go * 1.05 + .005 else '✔'); c.eq(ws, f'B{21 + i}', a - yr, '以前', .021)
        for q in range(1, 13):
            c.eq(ws, f'{CL(2 + q)}{21 + i}', f(k, *w.month(q)) if q <= w.mo else 0, f'{one} {t} {q}月')
    [c.eq(ws, f'{q}16', x, f'{one} 合计 {q}', .06) for q, x in tot.items()]; J = [q for q in m.CZ if q['ob'] == one and one]
    for q in range(1, 13):
        a, b = w.month(q); v = sum(x['je'] for x in J if a <= x['day'] <= b) if q <= w.mo else 0; c.eq(ws, f'{CL(2 + q)}20', v, f'产值 {q}月'); c.eq(ws, f'{CL(2 + q)}27', v - (sum(f(k, a, b) for k, _ in CB5) if q <= w.mo else 0), f'毛利 {q}月', .06)
    if z:
        [c.eq(ws, a, x, a, .021) for a, x in (('B6', z['ht']), ('E6', z['cz']), ('K6', z['sk']), ('N6', z['zf'] - z['zs']), ('B7', z['tc']), ('E7', z['cz'] - z['tc']), ('H7', z['yc']), ('K7', z['yl']), ('N7', z['gf']))]; c.eq(ws, 'B5', z['own'])
    G = Co.defaultdict(lambda: [0, 0, 0, 0]); E = Co.defaultdict(lambda: [0, 0, 0])
    for x in m.G:
        if one and x['ob'] == one and x['t'] in (4, 10) and x['day'] <= w.end:
            q = G[x['g']]; v = x['je'] if x['t'] == 10 else x['cx']; q[0] += x['n']; q[1] += v; q[2] += x['n'] * (x['day'] >= w.beg); q[3] += v * (x['day'] >= w.beg)
    for x in m.E:
        if one and x['ob'] == one and x['cat'] and x['day'] <= w.end:
            q = E[x['cat']]; q[0] += x['amt'] * (x['day'] >= w.beg); q[1] += x['amt'] * (x['day'] >= w.y0); q[2] += x['amt']
    r0, n = bk.one['r0'], bk.one['n']; its, cats = list(m.items), list(m.cat)[::-1]
    for D_, col, key, names, order in ((G, 'A', 1, 'CDFG', its), (E, 'J', 2, 'LMN', [x['类别'] for x in rows_of(m.d, '类别')])):
        L = sorted(((k, [r2(x, 4) for x in v]) for k, v in D_.items() if any(abs(x) > 1e-6 for x in v)), key=lambda q: (-r2(q[1][key]), order.index(q[0])))
        for i in range(n):
            k, v = L[i] if i < len(L) else ('', [0] * len(names)); r = r0 + i
            if k and i and r2(L[i][1][key]) == r2(L[i - 1][1][key]) or i + 1 < len(L) and k and r2(L[i][1][key]) == r2(L[i + 1][1][key]):
                continue                                            # 金额一样的，先后不管
            c.eq(ws, f'{col}{r}', k, '明细'); [c.eq(ws, f'{q}{r}', x, f'{one} {k} {q}') for q, x in zip(names, v)]
        c.eq(ws, f'{"D" if col == "A" else "N"}{r0 - 1}', sum(v[key] for _, v in L), '明细合计', .05)


def pays(m, one):
    """跟单位的应付、应付质保金有关的每一笔：(第几边, 单位, 日期, 金额, 哪里来)；one＝只看一个项目"""
    L = [(2, z['u'], z['day'], z['yf'], '机') for z in m.JX if not z['own'] and (not one or z['ob'] == one)] + [(4, z['u'], z['day'], z['zb'], '机') for z in m.JX if z['zb'] and (not one or z['ob'] == one)]
    L += [({AP: 2, ZB_P: 4}[z['k']], z['u'], z['day'], z['amt'], '付') for z in m.M if z['k'] in (AP, ZB_P) and (not one or z['ob'] == one)] + [(2, z['u'], z['day'], z['amt'], '别') for z in m.E if not z['a'] and (not one or z['ob'] == one)] + [(2, z['u'], z['day'], z['je'], '别') for z in m.G if z['t'] in (2, 3, 10) and (not one or z['ob'] == one)]
    L += [(2, z['u'], z['day'], z['bp'], '别') for z in m.A if not z['old'] and (not one or z['ob'] == one)]
    for z in m.F:
        ob = m.T[FL][z['i']].get('对象'); L += [({AP: 2, ZB_P: 4}[k], z['u'], z['day'], sg * z['m'], '别') for k, sg in ((z['a'], -1), (z['b'], 1)) if k in (AP, ZB_P) and (not one or ob == one)]
    if not one:
        L += [(sd, u, None, x[t], '别') for u, x in m.d.get('往来期初', []) for sd, t in ((2, '应付'), (4, '应付质保金')) if x.get(t)]
        L = [(sd, u if u in m.unit else None, d, v, h) for sd, u, d, v, h in L]
    return L


def v_sub(c, w, m, bk, one):
    ws = '分包结算'; L = [z for z in pays(m, one) if z[2] is None or z[2] <= w.end]; X = [z for z in m.JX if not z['own'] and z['day'] <= w.end and (not one or z['ob'] == one)]; R = []; tot = Co.Counter()
    for i, u in enumerate(m.units + [None]):
        A = [z for z in X if z['u'] == u]; s = lambda sd, how=None: r2(sum(v for a, b, d, v, h in L if a == sd and b == u and (how is None or h == how))); zb = s(4)
        if not A and not zb:
            continue
        now = [z for z in A if z['day'] >= w.beg]; je, kk, zk = (r2(sum(z[k] for z in A)) for k in ('je', 'kk', 'zb')); paid = -s(2, '付'); left = s(2) if A else 0; v = dict(D=je, E=kk, F=zk, G=je - kk - zk, H=left + paid - (je - kk - zk), I=paid, J=left, K=sum(z['je'] for z in now), M=-sum(v for a, b, d, v, h in L if a == 2 and b == u and h == '付' and d >= w.beg), N=-s(4, '付'), O=zb)
        if not any(abs(x) > .004 for x in v.values()):
            continue
        R.append((left + je / 1e4 - (i + 1 if u else N_DW + 1) / 1e6, u or '（单位没登记）', v)); tot.update(v)
    R.sort(key=lambda z: -z[0])
    for k, (_, u, v) in enumerate(R[:bk.sub['n']]):
        r = bk.sub['a'] + k; c.eq(ws, f'B{r}', u); [c.eq(ws, f'{q}{r}', x, f'{one} {u} {q}', .021) for q, x in v.items()]
    len(R) < bk.sub['n'] and c.eq(ws, f'B{bk.sub["a"] + len(R)}', '', '多出来的行'); [c.eq(ws, f'{q}5', x, f'{one} 合计 {q}', .1) for q, x in tot.items()]


def v_dep(c, w, m, bk, show, P):
    ws, D_ = '保证金', bk.dep; R = m.deposits(w.end); types = [n for n, (_, k) in m.cat.items()]; L = [(k, r) for k, r in R.items() if show == '全部' or abs(r['yu']) > .004]; got = []; r = D_['a']
    while c.v(ws, f'B{r}') not in (None, '') or c.v(ws, f'C{r}') not in (None, ''):
        got.append(tuple(c.v(ws, f'{q}{r}') for q in 'BCDEGHIK')); r += 1
    k_ = lambda v: str(int(v) if isinstance(v, float) and v == int(v) else v); G = {k_(q[1]): q for q in got}; c.n += len(L) * 6; len(G) == len(got) == min(len(L), D_['n']) or c.bad.append((c.tag, ws, '几笔', len(got), len(L), sorted(set(G) ^ {k for k, _ in L})[:6]))
    for k, x in L if len(L) <= D_['n'] else ():
        g = G.get(k); ok = g and g[0] == x['t'] and (g[2] or '') == x['ob'] and (g[3] or '') == x['dw'] and all(abs(N(a) - b) < .011 for a, b in zip(g[4:7], (x['jf'], x['tf'], x['yu']))) and str(g[7]).startswith({1: '※', 2: '△', 3: '△', 4: '※', 5: '还没', 0: '已退'}[x['st']]); ok or c.bad.append((c.tag, ws, k, g, x))
    late = [i for i, q in enumerate(got) if str(q[7]).startswith('※ 到期')]; c.n += 1; late == sorted(late) or c.bad.append((c.tag, ws, '到期的没排前面'))
    for q in range(6, 14):
        t = c.v(ws, f'B{q}')
        if t:
            Z = [x for x in R.values() if x['t'] == t]; [c.eq(ws, f'{a}{q}', v, f'{t} {a}', .021) for a, v in zip('DEFGHI', (sum(x['jf'] for x in Z), sum(x['tf'] for x in Z), sum(x['st'] > 0 for x in Z), sum(x['yu'] for x in Z), sum(x['yu'] for x in Z if x['st'] == 1), sum(x['yu'] for x in Z if x['st'] == 2)))]
    c.eq(ws, f'G{D_["tot"]}', w.bal(BZJ), '合计', .05); c.text(ws, f'J{D_["tot"]}', '✔'); r = D_['tot'] + 1; c.eq(ws, f'D{r}', sum(z['kz'] for z in P.values()), '业主质保', .05); c.eq(ws, f'E{r}', sum(z['sz'] for z in P.values()), '收回质保', .05); c.eq(ws, f'G{r}', w.bal(ZB_R), '质保没收', .05); c.eq(ws, f'H{r}', sum(z['yz'] for z in P.values() if z['zx'] == 1), '质保到期', .05)
    c.eq(ws, f'G{r + 1}', -w.bal(ZB_P), '分包质保', .05); c.eq(ws, f'E{r + 1}', -sum(z['amt'] for z in m.M if z['k'] == ZB_P and z['day'] <= w.end), '退分包质保', .05)


def v_cash(c, w, m, bk, one):
    ws = '项目垫资'; far = dt.date(1900, 1, 1); Q = [m.PJ[one]] if one else list(m.PJ.values()); i, o = m.cash(one or 0, far, w.prev); a, b = r2(i + sum(p['sk'] for p in Q)), r2(o + sum(p['fk'] for p in Q)); c.eq(ws, 'B6', a, '以前收'); c.eq(ws, 'B7', b, '以前付')
    for k in range(1, 13):
        x, y = m.cash(one or 0, *w.month(k)) if k <= w.mo else (0, 0); a, b = r2(a + x), r2(b + y); q = CL(2 + k); [c.eq(ws, f'{q}{r}', v if k <= w.mo else 0, f'{one} {k}月 {r}', .03) for r, v in ((6, x), (7, y), (8, a), (9, b), (10, b - a))]
    r = bk.cash_['a']
    for n, p in m.PJ.items():
        i, o = m.cash(n, far, w.end)
        if not (r2(i + p['sk']) or r2(o + p['fk'])):
            continue
        i, o = m.cash(n, far, w.prev); v = r2(p['fk'] - p['sk'] + o - i); top = max(0, v); c.eq(ws, f'A{r}', n); c.eq(ws, f'B{r}', v, f'{n} 去年底')
        for k in range(1, 13):
            x, y = m.cash(n, *w.month(k)) if k <= w.mo else (0, 0); v = r2(v + y - x); top = max(top, v if k <= w.mo else 0); c.eq(ws, f'{CL(2 + k)}{r}', v if k <= w.mo else 0, f'{n} {k}月', .03)
        c.eq(ws, f'O{r}', top, f'{n} 最高', .03); r += 1
    c.eq(ws, f'A{r}', '', '多出来的行')


def entry(c, m):
    """录入本两张自己的表的公式栏、期初数据"""
    row = lambda sh, i, k, v, tol=.011: c.eq(sh, f'{C[sh][k]}{T0 + i}', v, k, tol); run = Co.Counter()
    for z in m.CZ:
        row(CZ, z['i'], '进款', z['jd']); row(CZ, z['i'], '质保', z['zb']); row(CZ, z['i'], '应收', z['qk'])
        if z['ob']:
            run[z['ob']] += z['je']; p = m.PJ[z['ob']]; row(CZ, z['i'], '累计', p['cz'] + run[z['ob']]); row(CZ, z['i'], '业主', p['own']); row(CZ, z['i'], '完成', (p['cz'] + run[z['ob']]) / p['ht'] if p['ht'] else '', .0001)
    for z in m.JX:
        row(JX, z['i'], '金额', z['je']); row(JX, z['i'], '成本', z['cb']); row(JX, z['i'], '应付', z['yf'])
    op = lambda k: sum(j[2] for j in m.idx(k) if j[0] is None); c.eq(QC, f'B{QR["存出保证金"]}', op(BZJ), '期初 保证金'); c.eq(QC, f'B{QR["应收质保金"]}', op(ZB_R), '期初 质保金'); g = lambda k: N(c.v(QC, f'B{QR[k]}')); c.n += 1; abs(g('应收账款') - g('预收账款') - op(AR)) < .02 or c.bad.append((c.tag, QC, '应收－预收', g('应收账款') - g('预收账款'), op(AR))); c.eq(QC, f'B{QR["未分配利润"]}', sum(j[2] for j in m.J if j[0] is None), '期初 未分配利润', .05)
