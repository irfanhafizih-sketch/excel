"""科目余额表、记账凭证、凭证打印、矿山分析 跟 check.Model 逐格比。z＝(科目余额表公司, 凭证公司, 矿山期间, 第几个矿, 从第几页印)"""
import collections as Co, datetime as dt
from lay import *
from check import r2, N, eom
from mine import IND
import pz
as_day = lambda x: x.date() if isinstance(x, dt.datetime) else D(1899, 12, 30) + dt.timedelta(int(x)) if isinstance(x, float) else x      # 从开着的表格读到的是日期序号
D = dt.date; NAMES = {k: (c, n) for k, c, n in KMB}


def picks(z, co, dat):
    nm = lambda i: '合计' if i is None else co[i]
    return {('科目余额表', 'B3'): nm(z[0]), ('记账凭证', 'B3'): co[z[1]], ('矿山分析', 'B3'): z[2], ('矿山分析', f'B{7 + N_KS + 1}'): dat['矿山'][z[3]][0], ('凭证打印', 'B3'): z[4]}


def turn(w, m, co, y, mo):
    """一家公司一个月每个科目的借方、贷方合计（含结转）"""
    d, c = Co.Counter(), Co.Counter(); one, tail = m.vouchers(co, y, mo)
    for _, L in one + tail:
        for k, _, a, b in L:
            d[k] += a; c[k] += b
    return d, c, one, tail


def check_new(c, w, m, dat, z, y, mo):
    PLk = list(PLC); first = (m.start.year, m.start.month); cos = range(NC) if z[0] is None else [z[0]]; ws = '科目余额表'; beg = w.beg - dt.timedelta(1)
    T = {(co, k): turn(w, m, co, y, k) for co in set(cos) | {z[1]} for k in range(1, mo + 1) if (y, k) >= first}; zero = (Co.Counter(), Co.Counter(), [], [])
    def bal(co, k, day, closed):
        """某一天的余额；closed＝那天是不是已经做完年底结转"""
        pl = lambda a, b: sum(m.flow(co, q, a, b) for q in PLk) if a <= b else 0; y1 = D(day.year, 1, 1)
        if k == BNL:
            return 0 if closed else pl(y1, day)
        if k == DIV:
            open_ = -sum(j[3] for j in m.J if j[1] == co and j[0] is None)                       # 期初未分配利润是倒算的
            return m.bal(co, DIV, day) + open_ + pl(D(1900, 1, 1), day if closed else y1 - dt.timedelta(1))
        return 0 if k in PLC else sum(j[3] for j in m.J if j[1] == co and j[2] == ('IC' if k == IC else k) and (j[0] is None or j[0] <= day))
    tot = Co.Counter()
    for i, (k, code, name) in enumerate(KMB):
        r = 6 + i; c.eq(ws, f'A{r}', code); c.eq(ws, f'B{r}', name); a, b = (sum(bal(co, k, *q) for co in cos) for q in ((beg, beg.month == 12), (w.end, mo == 12)))
        g = lambda q, s: sum(T.get((co, x), zero)[s][k] for co in cos for x in q); yr = range(1, mo + 1)
        for q, v in zip('CDEFGHIJ', (max(0, a), max(0, -a), g([mo], 0), g([mo], 1), g(yr, 0), g(yr, 1), max(0, b), max(0, -b))):
            c.eq(ws, f'{q}{r}', v, f'{name} {q}', .03); tot[q] += v
    r = 6 + len(KMB)
    for q in 'CDEFGHIJ':
        c.eq(ws, f'{q}{r}', tot[q], f'合计 {q}', .1)
    c.text(ws, f'A{r + 1}', '✔', '借贷平衡')
    # 凭证：逐笔的照次序比，汇总的一张张比（同一张里不管先后）
    ws = '记账凭证'; _, _, one, tail = T.get((z[1], mo), zero); rows, r = [], 6; NL = 2 * pz.NV + 326
    while r < 6 + NL and c.v(ws, f'A{r}') not in (None, ''):
        rows.append(tuple(c.v(ws, f'{q}{r}') for q in 'ABCDEFGHI')); r += 1
    key = lambda q: (q[3], q[4], '' if q[5] is None else q[5], r2(N(q[6])), r2(N(q[7]))); full_ = one + tail; cut = len(one) > pz.NV; one = one[:pz.NV]; want = lambda l: (*NAMES[l[0]], l[1], r2(l[2]), r2(l[3])); at = 0; page = []
    for n, (day, L) in enumerate(one + tail, 1):
        got = rows[at:at + len(L)]; at += len(L); c.n += 5 * len(L); ok = [want(l) for l in L] == [key(q) for q in got] if n <= len(one) else sorted(want(l) for l in L) == sorted(key(q) for q in got)
        d0 = {as_day(q[0]) for q in got}; ok and d0 == {day} and {q[1] for q in got} == {f'记-{n:03d}'} or c.bad.append((c.tag, ws, n, day, d0, [key(q) for q in got][:4], [want(l) for l in L][:4]))
        page += [(n, day, got[i:i + pz.LP], i // pz.LP + 1, -(-len(got) // pz.LP), got) for i in range(0, len(got), pz.LP)]
    len(rows) == at or c.bad.append((c.tag, ws, '行数', len(rows), at)); c.text(ws, 'A4', '※' if cut else '✔', '凭证合计')
    if cut:                                                                 # 列不下：第 3 行要提醒，首页要红
        c.n += 2; '只列得下' in str(c.v(ws, 'D3')) or c.bad.append((c.tag, ws, '没提醒列不下')); any(str(c.v('首页', f'B{q}')).startswith('记账凭证跟') and '※' in str(c.v('首页', f'E{q}')) for q in range(10, 40)) or c.bad.append((c.tag, '首页', '没提醒凭证列不下'))
    c.eq(ws, 'G4', sum(l[2] for _, L in full_ for l in L), '借方合计', .05); c.eq(ws, 'H4', sum(l[3] for _, L in full_ for l in L), '贷方合计', .05)
    ws = '凭证打印'
    for k in range(pz.NP):
        r = 5 + 14 * k; p = z[4] + k
        if p > len(page):
            c.eq(ws, f'D{r + 1}', ''); c.eq(ws, f'A{r + 3}', ''); continue
        n, day, L, i, all_, full = page[p - 1]; c.n += 1; as_day(c.v(ws, f'C{r + 1}')) == day or c.bad.append((c.tag, ws, f'C{r + 1}', c.v(ws, f'C{r + 1}'), day)); c.eq(ws, f'D{r + 1}', f'记字第 {n:03d} 号' + (f'（{i}/{all_}）' if all_ > 1 else ''))
        for t in range(pz.LP):
            q = L[t] if t < len(L) else None; c.eq(ws, f'A{r + 3 + t}', q[2] if q else ''); c.eq(ws, f'B{r + 3 + t}', q[3] if q else ''); c.eq(ws, f'C{r + 3 + t}', q[4] + (f'／{q[5]}' if q[5] else '') if q else ''); c.eq(ws, f'D{r + 3 + t}', q[6] if q else ''); c.eq(ws, f'E{r + 3 + t}', q[7] if q else '')
        c.eq(ws, f'D{r + 11}', sum(N(q[6]) for q in full) if i == all_ else 0, '本张合计', .05)
    # 矿山
    ws = '矿山分析'; site = [s[3] if len(s) > 3 else None for s in dat['站点']]; names = [q[0] for q in dat['矿山']]; sn = {s[0]: s[3] for s in dat['站点']}; div = lambda a, b: a / b if abs(b) > 1e-9 else 0
    man = {e['员工']: e.get('员矿') for e in dat['员工']}
    def raw(k, a, b):
        me = lambda q: q.get('zn') is not None and site[q['zn']] == k and q['day'] is not None and a <= q['day'] <= b; H = [q for q in m.H if me(q)]; E = [q for q in m.E if me(q)]; x = dict(ci=sum(q['ci'] for q in H), ca=len({(q['day'].year, q['day'].month, q['cp']) for q in H if q['cp']}), du=sum(q['du'] for q in H), tn=sum(q['tn'] for q in H), ds=sum(q['du'] for q in E))
        x.update(s1=sum(q['amt'] for q in H if q['jf'] != 4), s2=sum(q['amt'] for q in H if q['jf'] == 4), el=sum(q['amt'] for q in E if q['g'] == 34), ld=sum(q['amt'] for q in E if q['g'] == 47), ot=sum(q['amt'] for q in E if q['g'] not in (34, 47)), wg=sum(q['总'] for q in m.W if man.get(q['w']) == k and a <= q['end'] <= b))
        J = dat['表'][JH]; x['uc'] = sum(q['c'] for q in m.S if q['t'] == 20 and q['to'] == 'use' and a <= q['day'] <= b and sn.get(J[q['i']].get('站点')) == k); x['dp'] = sum(v for q in m.A if sn.get(q['zd']) == k for ym, v in q['mon'].items() if a <= D(ym // 100, ym % 100, 28) <= b)
        x['iv'] = sum(q['bp'] for q in m.A if sn.get(q['zd']) == k and q['day'] <= b and not (q['zp'] and q['zp'] <= b)); return x
    def full(x, n):
        x = dict(x); x['sr'] = x['s1'] + x['s2']; x['cb'] = sum(x[q] for q in ('el', 'ld', 'wg', 'ot', 'uc', 'dp')); x['lr'] = x['sr'] - x['cb']; x['rt'] = div(x['lr'], x['sr']); x['pc'] = div(x['ci'], x['ca']); x['ca'] /= n; x['ls'] = div(x['ds'] - x['du'], x['ds']) if x['ds'] > 0 and x['du'] > 0 else 0
        x.update(a1=div(x['sr'], x['ci']), a2=div(x['sr'], x['du']), a3=div(x['el'], x['du']), a4=div(x['lr'], x['du']), a5=div(x['sr'], x['tn']), a6=div(x['cb'], x['tn']), a7=div(x['du'], x['tn'])); return x
    f0 = max(w.y0, m.start.replace(day=1)); nm = (w.end.year * 12 + w.end.month) - (f0.year * 12 + f0.month) + 1; a, b = w.span(z[2]); S = Co.Counter()
    for i, k in enumerate(names + [None]):
        r = 6 + i
        if k is None:
            x = full(S, 1 if z[2] == '本月' else nm); r = 5
        else:
            q = raw(k, a, b); S.update(q); x = full(q, 1 if z[2] == '本月' else nm); c.eq(ws, f'A{r}', k)
        for q, key in zip('BCDEFGHIJKMNOPQRST', ('ci', 'ca', 'pc', 'du', 'tn', 'sr', 'el', 'ld', 'wg', 'ot', 'lr', 'rt', 'a2', 'a3', 'a4', 'a5', 'a7', 'ls')):
            c.eq(ws, f'{q}{r}', x[key], f'{k} {key}', .0002 if key in ('rt', 'ls', 'a2', 'a3', 'a4', 'a5', 'a7') else .03)
        c.eq(ws, f'L{r}', x['uc'] + x['dp'], f'{k} 配件折旧', .03)
    k = names[z[3]]; r = 5 + N_KS + 4; cum = lambda b_: (lambda x: x['lr'] + x['dp'])(full(raw(k, m.start, b_), 1)); Y = full(raw(k, w.y0, w.end), nm)
    for t, key, _ in IND:
        r += 1
        if key is None:
            continue
        for q, i in [('B', mo), ('C', 13)] + [(chr(68 + j), j) for j in range(1, 13)]:
            if i > mo and i < 13:
                x = Co.Counter()
            else:
                a, b = (w.y0, w.end) if i == 13 else w.month(i); x = Y if i == 13 else full(raw(k, a, b), 1)
                x = dict(x, bk=cum(b) if b >= m.start else 0); x['rb'] = div(x['bk'], x['iv'])
            c.eq(ws, f'{q}{r}', x[key], f'{t} {i}', .0005 if key[0] == 'a' and key != 'a1' and len(key) == 2 and key != 'ca' or key in ('rt', 'ls', 'rb') else .04)
        if key in ('s1', 's2', 'sr', 'el', 'ld', 'wg', 'ot', 'uc', 'dp', 'cb', 'lr'):
            c.eq(ws, f'D{r}', div(Y[key], Y['sr']), f'{t} 占收入', .0002)
