"""独立的记账模型：从 demo.make() 的纯资料（不看表格）一笔一笔记借贷，跟报表本每个数字比。"""
import datetime as dt, collections as Co
from lay import *

DAY = dt.timedelta(1)


def r2(x, n=2):
    x = float(f'{x:.15g}'); s = -1 if x < 0 else 1; k = 10 ** n; y = float(f'{abs(x) * k:.15g}'); return s * int(y + .5) / k


N = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
YM = lambda d: d.year * 100 + d.month
KMC = dict(KM)


class Model:
    def __init__(s, d):
        s.d, s.start = d, d['启用']; T = d['表']; s.co = [x[0] for x in d['公司']]; ix = lambda L, v: L.index(v) if v in L else None
        s.acc = [a[1] for a in d['账户']]; s.acco = [ix(s.co, a[0]) for a in d['账户']]; s.accp = [PLAT if a[2] == '平台' else CASH for a in d['账户']]; s.item = {x['货品']: x for x in d['货品']}; s.staff = {x['员工']: x for x in d['员工']}; s.vip = {}
        for x in T[HY]:
            x.get('会员') and s.vip.setdefault(x['会员'], ix(s.co, x.get('公司')))
        s.J = []                                                       # (日期或 None＝期初, 公司, 科目, 借正贷负, 来源, 行)
        s.AP = Co.defaultdict(list); s.AR_ = {}; s.lost = Co.defaultdict(list); s.CRD = []; s.com = []; s.perf = []; s.cash = Co.defaultdict(list); s.stk = []; s.X = []; s.K = []; s.visits = []
        s.open(); s.cards(); s.sales(); s.money(); s.goods(); s.assets(); s.journal(); s.W = s.wagesheet()

    ok = lambda s, x: isinstance(x, dt.date) and x >= s.start

    def post(s, day, src, *legs):
        """legs：(公司, 科目, 金额)；几家公司各自不平的差就是内部往来"""
        s.J += [(day, c, k, a, src) for c, k, a in legs if a]
        by = Co.Counter()
        for c, k, a in legs:
            by[c] += a
        for c, a in by.items():
            if abs(a) > .001:
                s.J.append((day, c, 'IC', -a, src))

    def open(s):
        d = s.d
        for (n, c, p, a) in zip(s.acc, s.acco, s.accp, d['账户']):
            a[3] and s.J.append((None, c, p, a[3], '期')); a[3] and s.cash[n].append((None, a[3], '期', 0))
        sg = {'其他应收款': (OR_, 1), '短期借款': (SB, -1), '应付职工薪酬': (WG, -1), '应交税费': (TX, -1), '其他应付款': (OP_, -1), '长期借款': (LB_, -1), '实收资本': (CAP_, -1)}
        for k, vs in d['科目期初'].items():
            for c, v in enumerate(vs):
                s.J.append((None, c, sg[k][0], sg[k][1] * v, '期'))
        for c, w, v in d['往来期初']:
            s.J.append((None, c, AP, -v, '期')); s.AP[c, w].append((None, v, 0))
        for i, (c, g, n, v) in enumerate(d['存货期初']):
            s.J.append((None, c, STK, v, '期')); s.stk.append(((dt.date(1900, 1, 1), 0, 0, i), 1, c, g, n, v, None))

    def money_leg(s, a, co, amt):
        return (s.acco[s.acc.index(a)], s.accp[s.acc.index(a)], amt) if a in s.acc else (co, OR_, amt)

    def pay(s, a, day, amt, src, i):
        a in s.acc and amt and s.cash[a].append((day, amt, src, i))

    def cards(s):
        s.lots = Co.defaultdict(list)
        for i, x in enumerate(s.d['表'][KK]):
            t = KT.index(x['类型']) + 1 if x.get('类型') in KT else 0; co = s.co.index(x['公司']) if x.get('公司') in s.co else None; v = x.get('会员')
            if not t or co is None or (t <= 2 and not s.ok(x.get('日期'))):
                continue
            day = x['日期'] if t <= 2 else None; ci = t in (2, 4); g = x.get('项目'); home = s.vip.get(v); home = co if home is None else home; sr, qk = N(x.get('实收')), N(x.get('欠款')); full = v in s.vip and (not ci or g in s.item)
            a = r2(sr + (qk if t <= 2 else 0)); f = r2((N(x.get('次数')) if ci else sr + (qk if t == 1 else 0)) + N(x.get('赠送'))) if full else 0
            if full:
                s.lots[v, g if ci else None].append([f, a])
            legs = [(home, AR, qk), (home, CARD, -a)]
            if t <= 2:
                legs.append(s.money_leg(x.get('账户'), co, sr)); s.pay(x.get('账户'), day, sr, '卡', i)
                rate = s.d['储提' if t == 1 else '次提'][co]; tot = r2(a * rate); w1, w2 = (x.get(k) if x.get(k) in s.staff else None for k in ('人1', '人2')); p1 = 0 if not w1 else (r2(tot / 2) if w2 else tot); p2 = r2(tot - p1) if w2 else 0
                for w, p in ((w1, p1), (w2, p2)):
                    if w:
                        s.com.append((day, w, 3, p)); s.perf.append((day, w, 3, a / 2 if w1 and w2 else a, 0))
                s.post(day, '卡', *legs)
            else:
                s.J += [(None, c, k, m, '期') for c, k, m in legs if m]
            s.K.append(dict(day=day, co=co, home=home, v=v, t=t, g=g, f=f, a=a, qk=qk, sr=sr if t <= 2 else 0, i=i, no=x.get('单号')))

    def sales(s):
        used = Co.Counter(); prev = None
        for i, x in enumerate(s.d['表'][XF]):
            co = s.co.index(x['公司']) if x.get('公司') in s.co else None; w = FF.index(x['方式']) + 1 if x.get('方式') in FF else 0; no = x.get('单号'); key = (no, x.get('公司')); same = no and key == prev; prev = key
            if co is None or not w or not s.ok(x.get('日期')):
                continue
            day, v, g = x['日期'], x.get('会员'), x.get('项目'); it = s.item.get(g); ml = ML.index(it['货类']) + 1 if it and it.get('货类') in ML else 0; home = s.vip.get(v); home = co if home is None else home; n = N(x.get('数量')); ex = N(x.get('另收'))
            price = x['单价'] if x.get('单价') is not None else N(it.get('标价')) if it else 0; due = 0 if w in (3, 5, 7) else r2(x['实额'] if x.get('实额') is not None else n * price)
            q = v0 = 0; k = (v, g if w in (3, 7) else None)
            if v in s.vip and w in (2, 3, 6, 7) and (w in (2, 6) or it):
                q = r2(n if w in (3, 7) else due - (ex if w == 2 else 0)); lots = s.lots.get(k, [])
                val = lambda u: sum(a * max(0, min(f, u - sum(z[0] for z in lots[:j]))) / f for j, (f, a) in enumerate(lots) if f > 0)
                v0 = r2(r2(val(r2(used[k] + q))) - r2(val(used[k]))); used[k] = r2(used[k] + q)
            xj = r2(due if w == 1 else ex if w <= 4 else 0 if w == 5 else -ex); gz = r2(due - ex) if w == 4 else 0; rev = r2(xj + gz + v0)
            code = 33 if w >= 6 else (31 if ml == 1 else 32); s.post(day, '消', s.money_leg(x.get('账户'), co, xj), (home, CARD, v0), (home, AR, gz), (co, code, -rev)); s.pay(x.get('账户'), day, xj, '消', i)
            for j in (1, 2, 3):
                p = x.get(f'人{j}'); p = p if p in s.staff else None; rt = N(it.get(f'提成{j}')) if it else 0; base = due if w == 2 and s.d['基数'] == '卡扣金额' else rev
                c = r2((base * rt if rt < 1 else n * rt) * (N(s.staff[p]['系数']) or 1)) if p and it and w < 6 else 0
                if p:
                    s.com.append((day, p, 1 if ml == 1 else 2 if ml > 1 else 0, c)); s.perf.append((day, p, 1 if ml == 1 else 2 if ml > 1 else 0, rev if j == 1 and w < 6 else 0, 1 if w < 6 else 0, 1 if j == 1 and w < 6 and not same else 0))
            s.X.append(dict(day=day, co=co, home=home, v=v if v in s.vip else None, g=g if it else None, w=w, n=n, due=due, rev=rev, q=q, v0=v0, xj=xj, gz=gz, ml=ml, i=i, no=no, ft=1 if w < 6 and not same else 0, t=[x.get(f'人{j}') for j in (1, 2, 3)]))
            if ml >= 2 and w < 6 and n:
                s.stk.append(((day, co, 3, i), 30, co, g, -n, 0, None))

    def money(s):
        cat = {c[0]: (SXS.index(c[1]), KMC[c[2]]) for c in CATS}; s.M = []
        for i, x in enumerate(s.d['表'][ZJ]):
            a = x.get('账户'); own = x.get('归属')
            if a not in s.acc or not s.ok(x.get('日期')):
                continue
            day = x['日期']; za = s.acc.index(a); zc = s.acco[za]; sx, k = cat.get(x.get('类别'), (None, 0)); amt = r2(N(x.get('收入')) - N(x.get('支出'))); u = x.get('单位'); v = u if k == AR and u in s.vip else None
            co = s.vip[v] if v and s.vip[v] is not None else zc if own is None else s.co.index(own) if own in s.co else None
            if co is None:
                continue
            leg = (co, k or OP_, -amt); o = x.get('对方')
            if k == XFER:
                leg = (s.acco[s.acc.index(o)], s.accp[s.acc.index(o)], -amt) if o in s.acc else (co, OP_, -amt); s.pay(o, day, -amt, '入', i)
            s.post(day, '资', (zc, s.accp[za], amt), leg); s.pay(a, day, amt, '资', i)
            if k == AP:
                (s.AP[co, u] if u in s.d['单位'] else s.lost[co, 2]).append((day, amt, 1))
            s.M.append(dict(day=day, a=a, zc=zc, co=co, k=k, sx=sx, cat=x.get('类别') if x.get('类别') in cat else None, amt=amt, v=v, u=u, i=i, o=o, sr=N(x.get('收入')), zc_=N(x.get('支出')), zy=x.get('摘要')))

    def goods(s):
        for i, x in enumerate(s.d['表'][JH]):
            co = s.co.index(x['公司']) if x.get('公司') in s.co else None; t = JT.index(x['类型']) + 1 if x.get('类型') in JT else 0; g = x.get('货品')
            if co is None or not t or g not in s.item or not s.ok(x.get('日期')):
                continue
            day, n = x['日期'], N(x.get('数量')); amt = r2(x['实额'] if x.get('实额') is not None else n * N(x.get('单价'))) if t == 1 else 0
            if t == 1:
                s.post(day, '进', (co, AP, -amt), (co, STK, amt)); s.stk.append(((day, co, 1, i), 10, co, g, n, amt, None))
                (s.AP[co, x['单位']] if x.get('单位') in s.d['单位'] else s.lost[co, 2]).append((day, amt, 0))
            else:
                s.stk.append(((day, co, 2, i), 20, co, g, -n, 0, 'use' if t in (2, 3) else 1 - co))
        q, v = Co.Counter(), Co.Counter(); s.S = []; s.neg = []
        def go(day, t, co, g, dn, inv):
            """进：成本进；出：按平均成本；结存数量不是正数时，结存金额一定是 0（差额进成本）"""
            k = (co, g); q0, v0 = q[k], v[k]; q1 = r2(q0 + dn, 4); out = t in (20, 30)
            if q1 <= 0:
                v1 = 0
            elif out:
                v1 = 0 if q0 <= 0 else r2(v0 * q1 / q0)
            else:
                v1 = r2((v0 + inv) * q1 / dn) if q0 < 0 else r2(v0 + inv)
            c = r2(v0 + inv - v1); q[k], v[k] = q1, v1; s.S.append(dict(day=day, t=t, co=co, g=g, dn=dn, inv=inv, c=c, q=q1, v=v1)); q1 < 0 and out and s.neg.append((day, co, g)); return c
        for key, t, co, g, dn, inv, to in sorted(s.stk, key=lambda z: z[0]):
            day = key[0] if t > 1 else None; c = go(day, t, co, g, dn, inv)
            if t == 20 and to != 'use':
                c2 = go(day, 21, to, g, -dn, c); s.post(day, '库', (co, STK, -c), (to, STK, c)); c2 and s.J.extend([(day, to, STK, -c2, '库'), (day, to, C_SALE, c2, '库')])
            elif c:
                s.J += [(day, co, STK, -c, '库'), (day, co, C_USE if t == 20 else C_SALE, c, '库')]

    def assets(s):
        s.A = []; end = dt.date(2032, 12, 31)
        for i, x in enumerate(s.d['表'][GD]):
            co, day, bp, zp = s.co.index(x['公司']), x['日期'], x['原值'], x.get('处置'); code = ASSET[x['类别']]; ut = YT.get(x.get('用途'), 40); old = day < s.start; y0 = N(x.get('已提')) if old else 0; ms = N(x.get('月数')); m = r2(bp * (1 - N(x.get('残值'))) / ms) if ms > 0 else 0; lim = r2(bp * (1 - N(x.get('残值')))) if ms > 0 else y0
            if old:
                s.J += [(None, co, code, bp if code == FA else bp - y0, '期')] + ([(None, co, AD, -y0, '期')] if code == FA else [])
            else:
                s.post(day, '固', (co, code, bp), (co, AP, -bp)); (s.AP[co, x['供应商']] if x.get('供应商') in s.d['单位'] else s.lost[co, 2]).append((day, bp, 0))
            first = max(s.start.year * 12 + s.start.month - 1, day.year * 12 + day.month) ; done, mon = y0, {}; k = first
            while m and k <= end.year * 12 + 11 and (zp is None or k <= zp.year * 12 + zp.month - 1):
                a = min(m, r2(lim - done))
                if a <= 0:
                    break
                mon[(k // 12) * 100 + k % 12 + 1] = a; done = r2(done + a); k += 1
            for ym, a in mon.items():
                day_ = dt.date(ym // 100, ym % 100, 28); s.J += [(day_, co, ut, a, '固'), (day_, co, AD if code == FA else LT, -a, '固')]
            if zp:
                s.J += [(zp, co, 44, r2(bp - done), '固'), (zp, co, code, -(bp if code == FA else r2(bp - done)), '固')] + ([(zp, co, AD, done, '固')] if code == FA else [])
            s.A.append(dict(co=co, mc=x['名称'], code=code, day=day, bp=bp, y0=y0, mon=mon, zp=zp, ut=ut))

    def journal(s):
        s.F = []
        for i, x in enumerate(s.d['表'][FL]):
            co = s.co.index(x['公司']) if x.get('公司') in s.co else None; a, b = KMC.get(x.get('借方')), KMC.get(x.get('贷方')); m = N(x.get('金额'))
            if co is None or not a or not b or XFER in (a, b) or not s.ok(x.get('日期')):
                continue
            s.J += [(x['日期'], co, a, m, '分'), (x['日期'], co, b, -m, '分')]
            for k, z, f in ((b, 1, 0), (a, -1, 1)):
                if k == AP:
                    (s.AP[co, x['单位']] if x.get('单位') in s.d['单位'] else s.lost[co, 2]).append((x['日期'], m * z, f))
            v = x.get('单位') if AR in (a, b) and x.get('单位') in s.vip else None; s.F.append(dict(day=x['日期'], v=v, ar=(m if a == AR else 0) - (m if b == AR else 0), i=i, zy=x.get('摘要')))

    def wagesheet(s):
        out = []
        for i, x in enumerate(s.d['表'][GZ]):
            w = s.staff.get(x.get('姓名')); ym = N(x.get('月份'))
            if not w or not (202001 <= ym <= 209912 and 1 <= ym % 100 <= 12):
                continue
            co = s.co.index(w['员公司']); y, m = ym // 100, ym % 100; end = dt.date(y + m // 12, m % 12 + 1, 1) - DAY
            if end < s.start:
                continue
            c = {k: r2(sum(z[3] for z in s.com if z[1] == w['员工'] and z[2] == k and YM(z[0]) == ym)) for k in (1, 2, 3)}; yj = r2(sum(z[3] for z in s.perf if z[1] == w['员工'] and z[2] in (0, 1, 2) and YM(z[0]) == ym)); di = x['改底'] if x.get('改底') is not None else N(w['底薪'])
            j = r2(yj * max([z[2] for z in s.d['档'] if z[0] == w['员公司'] and z[1] <= yj] + [0])); bb = r2(max(0, N(w['保底']) - di - sum(c.values()) - j)); yf = r2(di + sum(c.values()) + j + bb + N(x.get('补贴')) - N(x.get('扣款')))
            gs = x['个社'] if x.get('个社') is not None else N(w['员个社']); qs = x['公社'] if x.get('公社') is not None else N(w['员公社']); ge = N(x.get('个税')); r = dict(ym=ym, end=end, co=co, w=w['员工'], 底=di, c=c, 奖=j, 保补=bb, 补贴=N(x.get('补贴')), 扣款=N(x.get('扣款')), 应发=yf, 个=gs, 公=qs, 个税=ge, 实发=r2(yf - gs - ge), 总=r2(yf + qs), 业绩=yj, i=i); out.append(r)
            s.J += [(end, co, YT[w['员用途']], r['总'], '薪'), (end, co, WG, -r2(r['总'] - ge), '薪'), (end, co, TX, -ge, '薪')]
        return out

    def wages(s):
        o = Co.defaultdict(Co.Counter)
        for r in s.W:
            for k in ('实发', '个', '公', '个税'):
                o[r['ym'], r['co']][k] = r2(o[r['ym'], r['co']][k] + r[k])
        return o

    # ---------- 报表 ----------
    def bal(s, co, k, day):
        return sum(j[3] for j in s.J if j[2] == k and (co is None or j[1] == co) and (j[0] is None or j[0] <= day))

    def flow(s, co, k, a, b):
        return sum(j[3] for j in s.J if j[2] == k and (co is None or j[1] == co) and j[0] is not None and a <= j[0] <= b)

    def ap(s, co, u, day):
        """欠供应商多少（正＝欠他）"""
        return r2(sum(a for c, w in s.AP if w == u and (co is None or c == co) for d0, a, f in s.AP[c, w] if d0 is None or d0 <= day))

    def peer(s, co, day):
        """这家公司跟别的公司：正＝对方欠我们"""
        return [r2(s.bal(co, 'IC', day))]
