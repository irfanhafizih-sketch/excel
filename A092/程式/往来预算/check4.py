"""第 4 本每张报表的独立算法（只看假资料，不看公式），跟 LibreOffice 算好的合并验算档比。"""
from test4 import *

GKN = {n: i + 1 for i, n in enumerate(GK)}
ITEM = {n: (GKN[g], {'': 0, '应收': 1, '应付': 2, '贷款': 3}[w], d) for n, g, w, d in XM}
ORDER = [n for n, *_ in XM]


class Model:
    def __init__(s, wb, x, v):
        s.x, s.v = x, v
        jc = wb[JC]
        s.comp = [jc[f'J{r}'].value for r in range(5, 25) if jc[f'J{r}'].value]
        s.acc = [(jc[f'C{r}'].value, jc[f'D{r}'].value or '', num(jc[f'E{r}'].value)) for r in range(5, 105) if jc[f'B{r}'].value]
        s.scope = {co for co in s.comp if (BUD.get(co, 1) if not v['co'] else co == v['co'])}
        s.last = max(f['d'] for f in x.fl)
        c0 = v['cut'] or s.last
        s.M = (v['m'] // 100 * 12 + v['m'] % 100) if v['m'] else ix(c0 + D.timedelta(1))
        s.b, s.e = bom(s.M), eom(s.M)
        s.cut = max(s.b - D.timedelta(1), min(s.e, c0))
        s.full = int(s.cut >= s.e)
        s.y0 = day(s.b.year, 1, 1)
        s.flows(); s.bills(); s.parties(); s.costs(); s.loans(); s.rows()

    # 现金
    def flows(s):
        for f in s.x.fl:
            it = LB.get(f['cat'])
            f['item'] = it
            f['gk'] = 15 if f['cat'] in ('内部转账', '备用金调拨') else (ITEM[it][0] if it else 16)
            w = ITEM[it][1] if it else 0
            f['wl'] = None
            if f['gk'] < 15 and w == 1:
                f['wl'] = s.find('应收', f['co'], f['cust'], 'bad1')
            elif f['gk'] < 15 and w == 2:
                f['wl'] = s.find('应付', f['co'], f['sup'], 'bad2')
            elif f['gk'] < 15 and w == 3:
                f['wl'] = ('贷', f['bz']) if f['bz'] in {q['bh'] for q in s.x.ln} else 'bad3'
        s.cash = lambda d, co=None, ty=None: sum(e for c_, t, e in s.acc if (c_ == co if co else c_ in s.scope) and (ty is None or ty in t)) + \
            sum(f['amt'] for f in s.x.fl if (f['co'] == co if co else f['co'] in s.scope) and f['d'] < d and (ty is None or (('现金' in f['kind']) == (ty == '现金'))))

    def find(s, t, co, nm, miss):
        for p in s.x.da:
            if (p['xz'], p['co'], p['nm']) == (t, co, nm):
                return t, co, nm
        return miss

    def bills(s):
        far = day(2100, 1, 1)
        for b in s.x.bl:
            b['out'] = b.get('qd') or far
            b['ar'] = s.find('应收', b['co'], b['who'], 'bad') if b['dr'] == '收到' else None
            b['ap'] = s.find('应付', b['co'], b['who'] if b['dr'] == '开出' else b.get('to'), 'bad') if b['dr'] == '开出' or b['q'] == '背书转让' else None
        s.hand = lambda d, co=None, ty=None: sum(b['amt'] for b in s.x.bl if b['dr'] == '收到' and (b['co'] == co if co else b['co'] in s.scope) and b['d'] < d <= b['out'] and (ty is None or ('平台' in b['kind']) == ty))

    # 每个单位
    def parties(s):
        one = D.timedelta(1)
        s.P = {}
        for p in s.x.da:
            k = (p['xz'], p['co'], p['nm'])
            sg = 1 if p['xz'] == '应收' else -1
            def got(d, k=k, sg=sg, ar=p['xz'] == '应收'):         # 到 d 前一天为止：现金、票据、开票
                a = sum(sg * f['amt'] for f in s.x.fl if f['wl'] == k and OPEN <= f['d'] < d)
                if ar:
                    return a, sum(b['amt'] for b in s.x.bl if b['ar'] == k and OPEN <= b['d'] < d and not (b['q'] == '退回' and b['out'] < d)), 0
                return a, sum(b['amt'] for b in s.x.bl if b['ap'] == k and b['dr'] == '收到' and OPEN <= b['out'] < d), \
                    sum(b['amt'] for b in s.x.bl if b['ap'] == k and b['dr'] == '开出' and OPEN <= b['d'] < d and not (b['q'] == '退回' and b['out'] < d))
            s.P[k] = dict(p, g0=got(s.b), g1=got(s.cut + one), L=[], fsn=any(q in p.get('fs', '') for q in '票'))
        s.lines = []
        for t, src in (('应收', s.x.ar), ('应付', s.x.ap)):
            rows = []
            for i, q in enumerate(src):
                if q.get('bad'):
                    continue
                k = (t, q['co'], q['nm'])
                p = s.P[k]
                mm = lambda z: z // 100 * 12 + z % 100
                hm = mm(q['hm']) if q['hm'] else 0
                asday = lambda z: eom(mm(z)) if isinstance(z, int) else (z.date() if isinstance(z, D.datetime) else z)
                du = asday(q['due']) if q.get('due') else eom(hm) + D.timedelta(p.get('days') or 0)
                ex = q.get('exp')
                ex = du if ex is None else (None if ex == '不计' else asday(ex))
                rows.append(dict(i=i, t=t, k=k, f=q['lx'] == '预估', hm=hm, du=du, ex=ex, am=q['amt'], tb=mm(q['tb']), bu=q.get('bu') or p.get('bu'), src=q, tick='票' in (q.get('fs') or p.get('fs') or '')))
            ver = defaultdict(int)
            for r in rows:
                if r['f'] and r['tb'] <= s.M:
                    ver[r['bu']] = max(ver[r['bu']], r['tb'])
            real = {(r['k'], r['hm']) for r in rows if not r['f'] and r['hm'] <= s.M}
            for r in rows:
                if r['f']:
                    r['eff'] = r['am'] if r['tb'] == ver[r['bu']] and not (r['hm'] and (r['k'], r['hm']) in real) else 0
                else:
                    r['eff'] = r['am'] if r['hm'] <= s.M else 0
            for k, p in s.P.items():
                if k[0] != t:
                    continue
                mine = [r for r in rows if r['k'] == k and r['eff']]
                neg = sum(r['eff'] for r in mine if not r['f'] and r['eff'] < 0)
                pos = sorted([r for r in mine if r['eff'] > 0], key=lambda r: (r['f'], r['du'], r['i']))
                for w, g in (('w0', p['g0']), ('w1', p['g1'])):
                    left = sum(g) - neg
                    for r in pos:
                        r[w] = rnd(min(r['eff'], r['eff'] - left)) if left < 0 else rnd(r['eff'] - min(left, r['eff']))
                        if left < 0:
                            r[w] = r['eff']
                        else:
                            left -= min(left, r['eff'])
                p['qc'] = sum(r['eff'] for r in mine if not r['f'] and r['hm'] < s.M) - sum(p['g0'])
                p['xa'] = sum(r['eff'] for r in mine if not r['f'] and r['hm'] == s.M)
                p['mv'] = [a - b for a, b in zip(p['g1'], p['g0'])]
                p['qm'] = p['qc'] + p['xa'] - sum(p['mv'])
                p['age'] = [0.0] * 5; p['q'] = [0.0] * 7
                p['yj'] = sum(r['w0'] for r in pos if r['w0'] > 0 and r['ex'] and r['tb'] <= s.M and ix(r['ex']) <= s.M)
                for r in mine:
                    r['rm'] = (r['eff'] if r['f'] else 0) if r['eff'] < 0 else r['w1']
                    r['od'] = 0
                    if not r['f'] and r['eff'] > 0 and r['w1'] > 0 and r['du'] < s.cut:
                        n = (s.cut - r['du']).days
                        r['od'] = n
                        p['age'][1 if n <= 30 else 2 if n <= 60 else 3 if n <= 90 else 4] += r['w1']
                    r['qi'] = None
                    if r['rm']:
                        if r['ex'] is None:
                            r['qi'] = 6
                        elif r['f'] and ix(r['ex']) < s.M + s.full:
                            r['qi'] = None
                        else:
                            r['qi'] = max(s.full, min(5, ix(r['ex']) - s.M))
                        if r['qi'] is not None:
                            p['q'][r['qi']] += r['rm']
            s.lines += [r for r in rows if r['eff']]

    # 费用
    def costs(s):
        rows = [q for q in s.x.fy if not q.get('bad')]
        mm = lambda z: z // 100 * 12 + z % 100
        ver = defaultdict(int)
        for q in rows:
            if mm(q['tb']) <= s.M:
                ver[q['bu']] = max(ver[q['bu']], mm(q['tb']))
        s.fy = [dict(q, j=mm(q['qj']) - s.M) for q in rows if mm(q['tb']) == ver[q['bu']] and 0 <= mm(q['qj']) - s.M < 5]
        s.cost = {n: dict(b=0.0, a=0.0, r=[0.0] * 5) for n in ORDER}
        s.ratio = {}
        for n in ORDER:
            g, w, dd = ITEM[n]
            for co in s.comp:
                b = sum(q['amt'] for q in s.fy if q['xm'] == n and q['co'] == co and q['j'] == 0)
                a = 0 if w else sum((1 if g == 2 else -1) * f['amt'] for f in s.x.fl if f['item'] == n and f['co'] == co and s.b <= f['d'] <= s.cut)
                if s.full:
                    e = 0 if w else a
                else:
                    e = b if w or not a else max(a, b)
                s.ratio[n, co] = (e - a) / b if b else 0
                if co in s.scope:
                    s.cost[n]['b'] += b; s.cost[n]['a'] += a; s.cost[n]['r'][0] += e - a
            for j in range(1, 5):
                s.cost[n]['r'][j] = sum(q['amt'] for q in s.fy if q['xm'] == n and q['co'] in s.scope and q['j'] == j)

    # 贷款
    def loans(s):
        s.L = []
        E = [eom(s.M + j) for j in range(5)]
        paid = lambda bh, g, d: -sum(f['amt'] for f in s.x.fl if f['wl'] == ('贷', bh) and f['gk'] == g and OPEN <= f['d'] < d)
        one = D.timedelta(1)
        for q in s.x.ln:
            if q.get('bad') or q.get('zt') == '已结清':
                continue
            b0 = q.get('bal') or q['amt']
            z = dict(q, b0=b0, on=not (q.get('zt') == '预计' and q['d0'] <= s.cut), y1=paid(q['bh'], 10, s.cut + one), y0=paid(q['bh'], 10, s.b), i1=paid(q['bh'], 11, s.cut + one), i0=paid(q['bh'], 11, s.b))
            pl = [p for p in s.x.jh if p['bh'] == q['bh'] and not p.get('bad')]
            due = [b0 if q['d1'] <= e else (min(b0, sum(p.get('bj', 0) for p in pl if OPEN <= p['rq'] <= e)) if q['hb'] == '按计划' else 0) for e in E]
            z['ye'] = 0 if not z['on'] or q['d0'] > s.cut else b0 - z['y1']
            r, i, t = [0.0] * 5, [0.0] * 5, [0.0] * 5
            fr = q.get('fxr') or 21
            for j in range(5):
                first = s.b if j == 0 else E[j - 1] + one
                if q['co'] not in s.scope:
                    continue
                if s.cut < q['d0'] <= E[j] and (j == 0 or q['d0'] >= first):
                    t[j] = b0
                if not z['on']:
                    continue
                done = z['y1'] if j == 0 else max(z['y1'], (0 if s.full else due[0]) if j == 1 else due[j - 1])
                r[j] = 0 if j == 0 and s.full else max(0, due[j] - done)
                if j == 0 and (s.full or abs(z['i1'] - z['i0']) > .004):
                    continue
                ends = first <= q['d1'] <= E[j]
                started = first <= q['d0'] <= E[j]
                days = q.get('jt') or 360
                bal = b0 if started else b0 - max(z['y0'], 0 if j == 0 else due[j - 1])
                if q['fx'] == '按计划':
                    v = sum(p.get('lx', 0) for p in pl if first <= p['rq'] <= E[j])
                elif q['fx'] == '前置':
                    v = b0 * q['rate'] / days * (q['d1'] - q['d0']).days if started else 0
                elif q['d1'] < first:
                    v = 0
                elif q['fx'] == '到期付息':
                    v = bal * q['rate'] / days * (q['d1'] - q['d0']).days if ends else 0
                else:
                    m = ix(first)
                    if q['fx'] == '按季' and m % 3 and not ends:
                        v = 0
                    else:
                        back = 1 if q['fx'] == '按月' else (m % 3 or 3)
                        a = max(q['d0'], bom(m - back).replace(day=fr))
                        b = q['d1'] if ends else bom(m).replace(day=fr)
                        v = bal * q['rate'] / days * max(0, (b - a).days)
                i[j] = rnd(v)
            z.update(r=r, i=i, t=t)
            s.L.append(z)

    # 概况行 × 月
    def rows(s):
        S = lambda d0, d1: [f for f in s.x.fl if f['co'] in s.scope and d0 <= f['d'] <= d1]
        def act(d0, d1):
            a = [0.0] * 17
            for f in S(d0, d1):
                a[f['gk']] += f['amt'] * (1 if f['gk'] in (1, 2, 12, 14, 15, 16) else -1)
            for b in s.x.bl:
                if b['co'] in s.scope and b['dr'] == '收到':
                    if d0 <= b['d'] <= d1:
                        a[1] += b['amt']
                    if b['q'] and d0 <= b['out'] <= d1:
                        a[{'退回': 1, '背书转让': 3}.get(b['q'], 14)] += b['amt'] * (1 if b['q'] == '背书转让' else -1)
            return a
        s.act = {m: act(day(s.b.year, m, 1), min(s.cut, eom(s.b.year * 12 + m))) for m in range(1, 13)}
        s.todo = [[0.0] * 17 for _ in range(5)]
        for j in range(5):
            t = s.todo[j]
            for n in ORDER:
                t[ITEM[n][0]] += s.cost[n]['r'][j]
            for k, p in s.P.items():
                if k[1] in s.scope:
                    t[1 if k[0] == '应收' else 3] += p['q'][j]
            for z in s.L:
                t[10] += z['r'][j]; t[11] += z['i'][j]; t[12] += z['t'][j]
        for b in s.x.bl:
            if b['co'] in s.scope and b['dr'] == '开出' and b['d'] <= s.cut < b['out']:
                j = max(s.full, min(5, ix(b['due']) - s.M))
                if j < 5:
                    s.todo[j][13] += b['amt']


def check(wb, x, v):
    m = Model(wb, x, v)
    bad, n = [], [0]
    def eq(t, a, b, tol=.011):
        n[0] += 1
        if isinstance(b, str) or isinstance(a, str) and a:
            ok = str(a or '') == str(b)
        else:
            ok = abs(num(a) - num(b)) <= tol
        if not ok:
            bad.append((t, '表', a, '应该', b if isinstance(b, str) else round(num(b), 2)))
    ser_ = lambda q: ser(q.date()) if isinstance(q, D.datetime) else q
    net = lambda a: a[1] + a[2] - sum(a[3:10]) + a[12] - a[10] - a[11] - a[13] + a[14] + a[15] + a[16]
    one_ = D.timedelta(1)
    fund = lambda d: m.cash(d) + m.hand(d)
    # 滚动预算
    ws, R = wb['滚动预算'], ROLL
    now = m.act[m.b.month]
    names = {'回款': 1, '其他收入': 2, '货款': 3, **{c_: c_ for c_ in range(4, 10)}, '提款': 12, '还本': 10, '付息': 11, '兑付': 13, '变现': 14, '调拨': 15, '没归类': 16}
    tot = [fund(m.b)]
    for j in range(5):
        L = 'EFGHI'[j]
        eq(f'滚动预算 {L} 月份', ws[f'{L}4'].value, ymn(m.M + j))
        a = [q + (w if j == 0 else 0) for q, w in zip(m.todo[j], now)]
        for k, c_ in names.items():
            eq(f'滚动预算 {L} {k}', ws[f'{L}{R[k]}'].value, a[c_])
            if j == 0:
                eq(f'滚动预算 C {k}', ws[f'C{R[k]}'].value, now[c_]); eq(f'滚动预算 D {k}', ws[f'D{R[k]}'].value, m.todo[0][c_])
        eq(f'滚动预算 {L} 期初', ws[f'{L}{R["期初"]}'].value, tot[-1], .03); tot.append(tot[-1] + net(a))
        eq(f'滚动预算 {L} 差异', ws[f'{L}{R["差异"]}'].value, net(a), .03); eq(f'滚动预算 {L} 期末', ws[f'{L}{R["期末"]}'].value, tot[-1], .05); eq(f'滚动预算 {L} 余缺', ws[f'{L}{R["余缺"]}'].value, tot[-1] - 50000, .05)
        for k, dl in (('本息银行', DL[:2]), ('本息其他', DL[2:])):
            eq(f'滚动预算 {L} {k}', ws[f'{L}{R[k]}'].value, sum(z['r'][j] + z['i'][j] + ((z['y1'] - z['y0'] + z['i1'] - z['i0']) if j == 0 and z['co'] in m.scope else 0) for z in m.L if z['dl'] in dl))
        for t, p, c_ in (('应收', '收', 1), ('应付', '付', 3)):        # 按事业部
            seen = 0
            for q in (1, 2, 3):
                nm = str(ws[f'B{R[f"{p}{q}"]}'].value or '')[3:]
                if nm:
                    w = sum(r['rm'] for r in m.lines if r['t'] == t and r['bu'] == nm and r['qi'] == j and r['k'][1] in m.scope)
                    if j == 0:
                        w += sum(P_['mv'][0] + P_['mv'][1] for k, P_ in m.P.items() if k[0] == t and k[1] in m.scope and P_.get('bu') == nm)
                    eq(f'滚动预算 {L} {t} {nm}', ws[f'{L}{R[f"{p}{q}"]}'].value, w); seen += w
            adj = m.cost['供应商货款']['r'][j] if t == '应付' else 0
            eq(f'滚动预算 {L} {t} 其他', ws[f'{L}{R[p + "他"]}'].value, a[c_] - seen - adj, .03)
    eq('滚动预算 期初现金', ws[f'E{R["期初现金"]}'].value, m.cash(m.b)); eq('滚动预算 期初票据', ws[f'E{R["期初票据"]}'].value, m.hand(m.b))
    # 资金概况
    ws = wb['资金概况']
    line = {6: 1, 7: 2, 9: 3, 10: 4, 11: 5, 12: 6, 13: 7, 14: 8, 15: 9, 17: -10, 18: -11, 19: 12, 21: -13, 22: 14, 23: 15, 24: 16}
    cur = fund(m.y0)
    for k in range(1, 13):
        L = CL(2 + k); j = m.b.year * 12 + k - m.M
        if j > 4:
            eq(f'资金概况 {k} 月', ws[f'{L}26'].value, ''); continue
        a = m.act[k] if j < 0 else [q + (w if j == 0 else 0) for q, w in zip(m.todo[j], m.act[k])]
        for r, c_ in line.items():
            eq(f'资金概况 {k} 月第 {r} 行', ws[f'{L}{r}'].value, a[abs(c_)] * (1 if c_ > 0 else -1))
        cur += net(a)
        eq(f'资金概况 {k} 月期末', ws[f'{L}26'].value, cur, .06)
        if j < 0:
            eq(f'资金概况 {k} 月期末（实存）', cur, fund(eom(m.b.year * 12 + k) + one_), .06)
    # 短期预算
    ws = wb['短期预算']
    D_ = defaultdict(float)
    last = m.e.day
    for f in x.fl:
        if f['co'] in m.scope and m.b <= f['d'] <= m.cut:
            c_ = {1: 'E', 2: 'G', 3: 'I', 4: 'K', 5: 'K', 6: 'L', 7: 'M', 8: 'M', 9: 'M', 10: 'N', 11: 'N', 12: 'H', 13: 'O'}.get(f['gk'], 'P')
            D_[c_, f['d'].day] += f['amt'] * (-1 if c_ in 'IKLMNO' else 1)
    for b in x.bl:
        if b['co'] not in m.scope:
            continue
        if b['dr'] == '收到':
            if m.b <= b['d'] <= m.cut:
                D_['F', b['d'].day] += b['amt']
            if b['q'] and m.b <= b['out'] <= m.cut:
                D_[{'退回': 'F', '背书转让': 'J'}.get(b['q'], 'P'), b['out'].day] += b['amt'] * (1 if b['q'] == '背书转让' else -1)
        elif b['d'] <= m.cut < b['out'] and not m.full and ix(b['due']) <= m.M:
            D_['O', b['due'].day if b['due'] > m.cut else last] += b['amt']
    for r in m.lines:
        if r['qi'] == 0 and r['k'][1] in m.scope:
            D_[('E' if r['t'] == '应收' else 'I') if not r['tick'] else ('F' if r['t'] == '应收' else 'J'), r['ex'].day if r['ex'] > m.cut else last] += r['rm']
    for q in m.fy:
        if q['j'] == 0 and q['co'] in m.scope:
            g, w, dd = ITEM[q['xm']]
            pay = q.get('pay')
            pay = pay.date() if pay and ix(pay) == m.M else m.b.replace(day=min(dd, last))
            D_[{1: 'E', 2: 'G', 3: 'I', 4: 'K', 5: 'K', 6: 'L', 13: 'O', 14: 'P'}.get(g, 'M'), pay.day if pay > m.cut else last] += q['amt'] * m.ratio[q['xm'], q['co']]
    for z in m.L:
        if z['t'][0]:
            D_['H', z['d0'].day] += z['t'][0]
        pl = [p['rq'] for p in x.jh if p['bh'] == z['bh'] and p['rq'] <= m.e]
        byplan = max(m.cut + one_, max(pl)).day if pl else last
        end = (z['d1'].day if z['d1'] > m.cut else last) if z['d1'] <= m.e else None
        if z['r'][0]:
            D_['N', end or byplan] += z['r'][0]
        if z['i'][0]:
            pd = m.b.replace(day=z.get('fxr') or 21)
            D_['N', byplan if z['fx'] == '按计划' else z['d0'].day if z['fx'] == '前置' else end or (pd.day if pd > m.cut else last)] += z['i'][0]
    cur, cash = fund(m.b), m.cash(m.b)
    for d in range(1, 32):
        r = 5 + d
        if d > last:
            eq(f'短期预算 {d} 日', ws[f'A{r}'].value, ''); continue
        eq(f'短期预算 {d} 日 日期', ser_(ws[f'A{r}'].value), ser(m.b) + d - 1)
        for L in 'EFGHIJKLMNOP':
            eq(f'短期预算 {d} 日 {L}', ws[f'{L}{r}'].value, D_[L, d])
        cur += sum(D_[L, d] for L in 'EFGHP') - sum(D_[L, d] for L in 'IJKLMNO')
        eq(f'短期预算 {d} 日 剩余', ws[f'R{r}'].value, cur, .06)
    eq('短期预算 跟滚动预算', str(ws['A38'].value)[:1], '✓')
    # 应收、应付汇总
    for t, sn in (('应收', '应收汇总'), ('应付', '应付汇总')):
        ws = wb[sn]
        want = [(k, p) for k, p in m.P.items() if k[0] == t and k[1] in m.scope]
        big = lambda p: sum(abs(q) for q in [p['qc'], p['xa'], p['mv'][0], p['mv'][1], p['mv'][2]]) + sum(p['q']) > .004
        want = [q for q in want if big(q[1])]
        cols = lambda p: dict(G=p['qc'], H=p['xa'], I=p['mv'][0], J=p['mv'][1] + p['mv'][2], K=p['qm'], L=sum(p['age']), M=p['age'][1], N=p['age'][2], O=p['age'][3], P=p['age'][4], **{'QRSTUVW'[j]: p['q'][j] for j in range(7)}, X=p['yj'])
        for i, (k, p) in enumerate(want):
            r = 6 + i
            eq(f'{sn} {k} 事业部', ws[f'B{r}'].value, p.get('bu') or '未填'); eq(f'{sn} {k} 主体', ws[f'C{r}'].value, k[1]); eq(f'{sn} {k} 名称', ws[f'D{r}'].value, k[2])
            for L, w in cols(p).items():
                eq(f'{sn} {k} {L}', ws[f'{L}{r}'].value, w)
        eq(f'{sn} 后面空着', ws[f'D{6 + len(want)}'].value, '')
        for L in 'GHIJKLMNOPQRSTUVWX':
            eq(f'{sn} 合计 {L}', ws[f'{L}4'].value, sum(cols(p)[L] for k, p in want), .06)
    # 应收、应付明细
    for t, sn, key in (('应收', '应收明细', 'ar'), ('应付', '应付明细', 'ap')):
        ws = wb[sn]
        bu, nm, what = v[key]
        sel = {'': lambda r: 1, '全部': lambda r: 1, '已经': lambda r: r['od'] > 0, '本月': lambda r: r['qi'] == 0, '后面': lambda r: r['qi'] in (1, 2, 3, 4, 5), '暂不': lambda r: r['qi'] == 6}[what[:2]]
        want = sorted([r for r in m.lines if r['t'] == t and r['rm'] and r['k'][1] in m.scope and (not bu or r['bu'] == bu) and nm in r['k'][2] and sel(r)], key=lambda r: r['i'])
        eq(f'{sn} 合计', ws['K3'].value, sum(r['rm'] for r in want), .05)
        for i, r in enumerate(want):
            q = 5 + i
            for L, w in dict(B=r['bu'] or '未填', C=r['k'][1], D=r['k'][2], E='预估' if r['f'] else t, F=ymn(r['hm']) if r['hm'] else '', G=ser(r['du']), H=r['od'] or '', I=ser(r['ex']) if r['ex'] else '', K=r['am'], L=r['rm'], M='票据' if r['tick'] else '现金',
                             N=r['src'].get('dh') or '', J='过期预估' if r['qi'] is None else '暂不计' if r['qi'] == 6 else '更后面' if r['qi'] == 5 else f'{ymn(m.M + r["qi"])}月').items():
                eq(f'{sn} 第 {i + 1} 行 {L}', ser_(ws[f'{L}{q}'].value), w)
        eq(f'{sn} 后面空着', ws[f'D{5 + len(want)}'].value, '')
    # 往来对账单
    ws = wb['往来对账单']
    t, co, nm, a, b = v['st']
    k, b = (t, co, nm), b or m.e
    sg = 1 if t == '应收' else -1
    src = x.ar if t == '应收' else x.ap
    ev = [(eom(q['hm'] // 100 * 12 + q['hm'] % 100), 1, i, '货款', q['amt'], 0) for i, q in enumerate(src) if not q.get('bad') and q['lx'] != '预估' and (t, q['co'], q['nm']) == k]
    ev += [(f['d'], 2, i, '收款' if sg > 0 else '付款', 0, sg * f['amt']) for i, f in enumerate(x.fl) if f['wl'] == k and f['d'] >= OPEN]
    for i, q in enumerate(x.bl):
        if q['ar'] == k and q['d'] >= OPEN:
            ev.append((q['d'], 3, i, '收到票据', 0, q['amt']))
        if q['ap'] == k and q['dr'] == '收到' and q['out'] >= OPEN:
            ev.append((q['out'], 4, i, '背书付款', 0, q['amt']))
        if q['ap'] == k and q['dr'] == '开出' and q['d'] >= OPEN:
            ev.append((q['d'], 4, i, '开票付款', 0, q['amt']))
        if q['q'] == '退回' and k in (q['ar'], q['ap']) and q['d'] >= OPEN:
            ev.append((q['out'], 5, i, '退票', q['amt'], 0))
    ev.sort()
    old = [e for e in ev if a and e[0] < a]
    cur = sum(e[4] - e[5] for e in old)
    eq('对账单 期初', ws['H6'].value, cur)
    show = [e for e in ev if e[0] <= b and not (a and e[0] < a)]
    for i, e in enumerate(show):
        r = 7 + i
        cur += e[4] - e[5]
        eq(f'对账单 {i + 1} 日期', ser_(ws[f'B{r}'].value), ser(e[0])); eq(f'对账单 {i + 1} 类别', ws[f'C{r}'].value, e[3])
        eq(f'对账单 {i + 1} 增加', ws[f'F{r}'].value, e[4]); eq(f'对账单 {i + 1} 收付', ws[f'G{r}'].value, e[5]); eq(f'对账单 {i + 1} 余额', ws[f'H{r}'].value, cur)
    eq('对账单 后面空着', ws[f'B{7 + len(show)}'].value, '')
    # 费用预算表
    ws = wb['费用预算表']
    r2 = next(r for r in range(40, 60) if str(ws[f'B{r}'].value or '').startswith('看哪个月'))
    off = (v['fm'] // 100 * 12 + v['fm'] % 100 - m.M) if v['fm'] else 0
    cs = [q for q in (wb[SZ][f'G{r}'].value for r in range(5, 25)) if q]
    for i, nme in enumerate(ORDER):
        r, c_ = 5 + i, m.cost[nme]
        if ITEM[nme][1] == 3:
            continue
        for L, w in dict(D=c_['b'], E=c_['a'], F=c_['r'][0], G=c_['a'] + c_['r'][0], H=c_['b'] - c_['a'], **{'IJKL'[j - 1]: c_['r'][j] for j in range(1, 5)}).items():
            eq(f'费用预算表 {nme} {L}', ws[f'{L}{r}'].value, w)
        r = r2 + 2 + i
        for z, bu in enumerate(cs):
            eq(f'费用预算表 {nme} {bu}', ws[f'{CL(4 + z)}{r}'].value, sum(q['amt'] for q in m.fy if q['xm'] == nme and q['bu'] == bu and q['j'] == off and q['co'] in m.scope))
    # 融资贷款表
    ws = wb['融资贷款表']
    want = [z for z in m.L if z['co'] in m.scope and abs(z['ye']) + sum(z['r']) + sum(z['i']) + sum(z['t']) > .004]
    for i, z in enumerate(want):
        r = 12 + i
        w = dict(B=z['bh'], C=z['co'], D=z['jg'], E=z['dl'], G=ser(z['d0']), H=ser(z['d1']), I=z['rate'], J=z['amt'], K=z['ye'], L=z['y1'] - z['y0'], M=z['i1'] - z['i0'])
        w.update({'NOPQR'[j]: z['r'][j] for j in range(5)}); w.update({'STUVW'[j]: z['i'][j] for j in range(5)})
        for L, q in w.items():
            eq(f'融资贷款表 {z["bh"]} {L}', ser_(ws[f'{L}{r}'].value), q, 1e-9 if L == 'I' else .011)
        far = (z['d1'] - m.cut).days
        eq(f'融资贷款表 {z["bh"]} 提醒', str(ws[f'Y{r}'].value or '')[:1], '※' if z['ye'] > 0 and far <= 0 else '△' if z['ye'] > 0 and far <= 60 else str(z['d0'].month) if z['d0'] > m.cut else '')
    eq('融资贷款表 后面空着', ws[f'B{12 + len(want)}'].value, '')
    for L, q in dict(D='t', K='ye').items():
        eq(f'融资贷款表 合计 {L}', ws[f'{L}9'].value, sum(sum(z['t']) if q == 't' else z['ye'] for z in want))
    # 资金余额表
    ws = wb['资金余额表']
    nx = m.cut + one_
    for i, co in enumerate(m.comp):
        r = 5 + i
        w = dict(C='是' if BUD.get(co, 1) else '否', H=m.cash(nx, co), I=m.hand(nx, co, False), J=m.hand(nx, co, True), L=m.cash(nx, co) + m.hand(nx, co), M=sum(b['amt'] for b in x.bl if b['co'] == co and b['dr'] == '开出' and b['d'] <= m.cut < b['out']),
                 N=sum(z['ye'] for z in m.L if z['co'] == co))
        for L, q in w.items():
            eq(f'资金余额表 {co} {L}', ws[f'{L}{r}'].value, q)
    # 首页
    ws = wb['首页']
    H = {str(ws[f'J{r}'].value): ws[f'K{r}'].value for r in range(6, 40) if ws[f'J{r}'].value}
    AF = [f for f in x.fl if f['d'] >= OPEN]
    for t, w in {'收款没对上客户（笔）': sum(f['wl'] == 'bad1' for f in AF), '付款没对上供应商（笔）': sum(f['wl'] == 'bad2' for f in AF), '借款还款没写贷款编号（笔）': sum(f['wl'] == 'bad3' for f in AF), '流水没归类（笔）': 0,
                 '票据没对上单位（张）': sum((b['ar'] == 'bad' and b['d'] >= OPEN) + (b['ap'] == 'bad') for b in x.bl), '票据的公司不在清单（张）': 0, '往来档案红字（行）': 0,
                 **{f'{s_}红字（行）': sum(bool(q.get('bad')) for q in rows) for s_, rows in ((AR, x.ar), (AP, x.ap), (FY, x.fy), (LN, x.ln), (JH, x.jh))},
                 '预计提款日过了还没提（笔）': sum(z.get('zt') == '预计' and z['d0'] <= m.cut for z in m.L), '资金勾稽差额': 0, '应收勾稽差额': 0, '应付勾稽差额': 0,
                 '60 天内到期的贷款（笔）': sum(z['ye'] > 0 and 0 < (z['d1'] - m.cut).days <= 60 and z['co'] in m.scope for z in m.L),
                 '预计会缺钱的月份（个）': sum(q < 50000 for q in tot[1:])}.items():
        n[0] += 1
        if t not in H or abs(num(H[t]) - w) > .005:
            bad.append(('首页 ' + t, H.get(t, '没有这一行'), '应该', w))
    eq('首页 现在的资金', ws['B11'].value, fund(nx), .05)
    return bad, n[0]
