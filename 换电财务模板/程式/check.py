"""独立的记账模型：从 demo.make() 的纯资料（不看表格）一笔一笔记借贷，跟报表本每个数字比。"""
import re, datetime as dt, collections as Co, calendar
from lay import *

DAY = dt.timedelta(1)


def r2(x, n=2):
    x = float(f'{x:.15g}'); s = -1 if x < 0 else 1; k = 10 ** n; y = float(f'{abs(x) * k:.15g}'); return s * int(y + .5) / k


N = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
YM = lambda d: d.year * 100 + d.month
KMC = dict(KM)
eom = lambda y, m: dt.date(y, m, calendar.monthrange(y, m)[1])


def money(v):
    """导出文件里的金额：数字，或 ¥1,254.50、1,999.00元 这种文字"""
    if isinstance(v, str):
        t = re.sub(r'[¥￥,，元\s]', '', v)
        try:
            return float(t)
        except ValueError:
            return 0
    return N(v)


def when(v):
    if isinstance(v, dt.date):
        return v
    if isinstance(v, int):
        v = str(v)
    m = re.match(r'(\d{4})(\d\d)(\d\d)$', v or '') or re.match(r'(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})', v or '')
    return dt.date(*map(int, m.groups())) if m else None


class Model:
    def __init__(s, d):
        s.d, s.start = d, d['启用']; s.co = [x[0] for x in d['公司']]
        s.acc = [a[1] for a in d['账户']]; s.acco = [s.co.index(a[0]) for a in d['账户']]; s.accp = [{'平台': PLAT, '银行': CASH, '现金': XJ}.get(a[2], QT) for a in d['账户']]
        s.item = {x['货品']: x for x in d['货品']}; s.staff = {x['员工']: x for x in d['员工']}; s.units = d['单位']; s.d = dict(d, 单位=[x[0] for x in d['单位']]); s.rate = {x[0]: x[2] or 0 for x in d['单位']}
        s.site = {}
        for i, x in enumerate(d['站点']):
            s.site.setdefault(x[0], i)
        s.alias = {x[2]: i for i, x in enumerate(d['站点']) if x[2]}
        s.J = []; s.IC = []; s.AP = Co.defaultdict(list); s.AR_ = Co.defaultdict(list); s.lost = Co.defaultdict(list); s.cash = Co.defaultdict(list); s.stk = []; s.P = []; s.H = []; s.E = []; s.dead = []
        s.open(); s.platform(); s.swap(); s.costs(); s.money(); s.goods(); s.assets(); s.journal(); s.W = s.wagesheet(); s.package()

    ok = lambda s, x: isinstance(x, dt.date) and x >= s.start
    comp = lambda s, x: s.co.index(x) if x in s.co else None

    def post(s, day, src, *legs):
        """legs：(公司, 科目, 金额)；几家公司各自不平的差就是内部往来"""
        s.J += [(day, c, k, a, src) for c, k, a in legs if a]
        by = Co.Counter()
        for c, k, a in legs:
            by[c] += a
        two = [(c, r2(a)) for c, a in by.items() if abs(a) > .001]
        s.J += [(day, c, 'IC', -a, src) for c, a in two]
        if two:
            assert len(two) == 2 and abs(two[0][1] + two[1][1]) < .001; (a, x), (b, _) = two; s.IC += [(day, a, b, -x), (day, b, a, x)]


    def side(s, k, co, u, day, amt, f, i=None):
        """往来：amt 正＝欠多了；f 0＝业务增加、1＝收付款"""
        L = (s.AP if k == AP else s.AR_)[co, u] if u in s.d['单位'] else s.lost[co, 2 if k == AP else 1]; L.append((day, amt, f))

    def open(s):
        d = s.d
        for n, c, p, a in zip(s.acc, s.acco, s.accp, d['账户']):
            a[3] and s.J.append((None, c, p, a[3], '期'))
        sg = {'其他应收款': (OR_, 1), '短期借款': (SB, -1), '预收套餐款': (CARD, -1), '用户押金': (DEP_, -1), '应付职工薪酬': (WG, -1), '应交税费': (TX, -1), '其他应付款': (OP_, -1), '长期借款': (LB_, -1), '实收资本': (CAP_, -1)}
        for k, vs in d['科目期初'].items():
            s.J += [(None, c, sg[k][0], sg[k][1] * v, '期') for c, v in enumerate(vs)]
        for c, w, z, v in d['往来期初']:
            k = AR if z == '应收' else AP; s.J.append((None, c, k, v if k == AR else -v, '期')); s.side(k, c, w, None, v, 0)
        for i, (c, g, n, v) in enumerate(d['存货期初']):
            s.J.append((None, c, STK, v, '期')); s.stk.append(((dt.date(1900, 1, 1), 0, 0, i), 1, c, g, n, v, None))

    def platform(s):
        """平台账单：一行一行读，遇到认得的表头就换栏位"""
        kind = {}
        for n, a, k in s.d['型']:
            kind.setdefault(n, (SF.index(a) + 1, k or 0))
        head, seen = None, set(); s.PX = {}
        for i, x in enumerate(s.d['表'][PT]):
            cells = [x.get(f'p{j}') for j in range(1, N_PC + 1)]
            col = {}
            for k in HK:
                for a in [z for z in next(h for h in HEADS if h[0] == k)[1] if z in cells] if isinstance(HEADS[0][1], (list, tuple)) else [z for z in next(h for h in HEADS if h[0] == k) if z in cells]:
                    col[k] = cells.index(a); break
            if '日期' in col and ('金额' in col or '次数' in col):
                head = (col, s.comp(x.get('公司')), x.get('平台') if x.get('平台') in s.d['单位'] else None); continue
            if not head or not any(v is not None for v in x.values()):
                continue
            col, co, u = head; get = lambda k: cells[col[k]] if k in col else None; txt = lambda k: '' if get(k) is None else str(get(k)).strip()
            total = any(isinstance(v, str) and v[:2] in ('合计', '总计', '小计') for v in cells); tn = txt('类型'); ty, dn = (7, 0) if total else kind.get(tn, (1, 0)); dn = max(1, dn) if ty == 2 else 0; m7, m8 = money(get('金额')), money(get('退款'))
            e = 0 if ty >= 6 else r2(-max(abs(m7), abs(m8)) if ty >= 4 else m7 - abs(m8)); g = -1 if e < 0 else 1
            if ty >= 6: fee = 0
            elif get('手续费') not in (None, ''): fee = r2(g * abs(money(get('手续费'))))
            elif get('结算金额') not in (None, ''): fee = r2(e - g * abs(money(get('结算金额'))))
            else: fee = 0 if ty in (3, 4) or not u else r2(e * s.rate[u])
            ci = 0 if ty == 7 else money(get('次数')) if get('次数') not in (None, '') else 1 if ty in (1, 6) else 0; du = 0 if ty == 7 else money(get('电量'))
            key = (u, txt('单号'), tn, m7) if txt('单号') else None; dup = key in seen; key and seen.add(key); day = when(get('日期')); st = s.site.get(txt('站点'), s.alias.get(txt('站点'))); good = co is not None and u and ty != 7 and not dup and s.ok(day)
            z = s.PX[i] = dict(i=i, day=day, co=co, u=u, zn=st, ty=ty, dn=dn, e=e, fee=fee, net=r2(e - fee), ci=ci, du=du, dup=dup, good=bool(good))
            if good:
                ck = {1: 31, 5: 31, 2: CARD, 3: DEP_, 4: DEP_}.get(ty, 31); s.post(day, '台', (co, AR, z['net']), (co, 49, fee), (co, ck, -e)); s.side(AR, co, u, day, z['net'], 0); s.P.append(z)

    def swap(s):
        for i, x in enumerate(s.d['表'][HD]):
            co = s.comp(x.get('公司')); jf = JF.index(x['计费']) + 1 if x.get('计费') in JF else 0; day = x.get('日期')
            if co is None or not jf or not s.ok(day):
                continue
            u = x.get('客户') if x.get('客户') in s.d['单位'] else None; p = x.get('单价')
            if p is None:
                for who in ([u] if u else []) + [None]:
                    L = [(d0, v) for c, w, f, d0, v in s.d['价'] if c == x['公司'] and w == who and f == x['计费'] and d0 <= day]
                    if L:
                        p = max(L, key=lambda z: z[0])[1]; break
            q = N(x.get(('度数', '次数', '里程', '里程', '吨数')[jf - 1])); amt = r2(x['实额'] if x.get('实额') is not None else q * (p or 0)); a = x.get('账户'); code = 32 if jf == 4 else 31
            ci = x['次数'] if x.get('次数') is not None else 1 if jf != 4 and amt else 0; z = dict(tn=N(x.get('吨数')), cp=(x.get('车牌') or '').strip(), i=i, day=day, co=co, u=u, zn=s.site.get(x.get('站点')), jf=jf, p=p or 0, amt=amt, ci=ci, du=N(x.get('度数')), a=a if a in s.acc else None); s.H.append(z)
            if z['a']:
                k = s.acc.index(a); s.post(day, '换', (s.acco[k], s.accp[k], amt), (co, code, -amt)); s.cash[a].append((day, amt, 'H'))
            else:
                s.post(day, '换', (co, AR, amt), (co, code, -amt)); s.side(AR, co, u, day, amt, 0)

    def costs(s):
        cat = {c[0]: KMC[c[2]] for c in CATS}
        for i, x in enumerate(s.d['表'][FY]):
            co = s.comp(x.get('公司')); day = x.get('日期')
            if co is None or not s.ok(day):
                continue
            g = cat.get(x.get('类别'), 0); g = 37 if g < 34 or g in (42, 43, XFER) else g; amt = r2(N(x.get('金额'))); a = x.get('账户') if x.get('账户') in s.acc else None; u = x.get('单位')
            s.E.append(dict(u=u if u in s.d['单位'] else None, cat=x.get('类别') if x.get('类别') in cat else None, zy=x.get('摘要'), i=i, day=day, co=co, zn=s.site.get(x.get('站点')), g=g, amt=amt, du=N(x.get('度数')) if g == 34 else 0, a=a))
            if a:
                k = s.acc.index(a); s.post(day, '费', (s.acco[k], s.accp[k], -amt), (co, g, amt)); s.cash[a].append((day, -amt, 'E'))
            else:
                s.post(day, '费', (co, AP, -amt), (co, g, amt)); s.side(AP, co, u, day, amt, 0)

    def money(s):
        cat = {c[0]: (SXS.index(c[1]), KMC[c[2]]) for c in CATS}; s.M = []
        for i, x in enumerate(s.d['表'][ZJ]):
            a, own, day = x.get('账户'), x.get('归属'), x.get('日期')
            if a not in s.acc or not s.ok(day):
                continue
            za = s.acc.index(a); zc = s.acco[za]; sx, k = cat.get(x.get('类别'), (None, 0)); amt = r2(N(x.get('收入')) - N(x.get('支出'))); u = x.get('单位'); co = zc if own is None else s.comp(own)
            if co is None:
                continue
            leg = (co, k or OP_, -amt); o = x.get('对方')
            if k == XFER:
                leg = (s.acco[s.acc.index(o)], s.accp[s.acc.index(o)], -amt) if o in s.acc else (co, OP_, -amt); o in s.acc and s.cash[o].append((day, -amt, 'X', i))
            s.post(day, '资', (zc, s.accp[za], amt), leg); s.cash[a].append((day, amt, 'M', i))
            if k in (AP, AR):
                s.side(k, co, u, day, amt if k == AP else -amt, 1)
            s.M.append(dict(day=day, a=a, zc=zc, co=co, k=k, sx=sx, cat=x.get('类别') if x.get('类别') in cat else None, amt=amt, u=u, i=i, o=o, sr=N(x.get('收入')), zc_=N(x.get('支出')), zy=x.get('摘要')))

    def goods(s):
        s.GX = []; s.BUY = []
        for i, x in enumerate(s.d['表'][JH]):
            co = s.comp(x.get('公司')); t = JT.index(x['类型']) + 1 if x.get('类型') in JT else 0; g = x.get('货品'); to = s.comp(x.get('调到')); day = x.get('日期')
            if co is None or not t or g not in s.item or not s.ok(day) or t == 4 and (to is None or to == co):
                continue
            n = N(x.get('数量')); s.GX.append(day)
            if t == 1:
                amt = r2(x['实额'] if x.get('实额') is not None else n * N(x.get('单价'))); s.post(day, '进', (co, AP, -amt), (co, STK, amt)); s.BUY.append(dict(i=i, day=day, co=co, g=g, amt=amt, u=x.get('单位') if x.get('单位') in s.d['单位'] else None)); s.stk.append(((day, co, 1, i), 10, co, g, n, amt, None)); s.side(AP, co, x.get('单位'), day, amt, 0)
            else:
                s.stk.append(((day, co, 2, i), 20, co, g, -n, 0, 'use' if t in (2, 3) else to))
        q, v = Co.Counter(), Co.Counter(); s.S = []; s.neg = []
        def go(day, t, co, g, dn, inv, i=None, to=None):
            """进：成本进；出：按平均成本；结存数量不是正数时，结存金额一定是 0（差额进成本）"""
            k = (co, g); q0, v0 = q[k], v[k]; q1 = r2(q0 + dn, 4); out = t in (20, 30)
            if q1 <= 0:
                v1 = 0
            elif out:
                v1 = 0 if q0 <= 0 else r2(v0 * q1 / q0)
            else:
                v1 = r2((v0 + inv) * q1 / dn) if q0 < 0 else r2(v0 + inv)
            c = r2(v0 + inv - v1); q[k], v[k] = q1, v1; s.S.append(dict(to=to, day=day, t=t, co=co, g=g, dn=dn, inv=inv, c=c, q=q1, v=v1, i=i)); q1 < 0 and out and s.neg.append((day, co, g)); return c
        for key, t, co, g, dn, inv, to in sorted(s.stk, key=lambda z: z[0]):
            day = key[0] if t > 1 else None; c = go(day, t, co, g, dn, inv, key[3], to)
            if t == 20 and to != 'use':
                c2 = go(day, 21, to, g, -dn, c, None, co); s.post(day, '库', (co, STK, -c), (to, STK, c)); c2 and s.J.extend([(day, to, STK, -c2, '库'), (day, to, C_SALE, c2, '库')])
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
            s.A.append(dict(i=i, old=old, u=x.get('供应商') if x.get('供应商') in s.d['单位'] else None, co=co, mc=x['名称'], code=code, day=day, bp=bp, y0=y0, mon=mon, zp=zp, ut=ut, zd=x.get('站点'), sl=x.get('数量')))

    def journal(s):
        s.F = []
        for i, x in enumerate(s.d['表'][FL]):
            co = s.comp(x.get('公司')); a, b = KMC.get(x.get('借方')), KMC.get(x.get('贷方')); m = r2(N(x.get('金额'))); day = x.get('日期')
            if co is None or not a or not b or XFER in (a, b) or not s.ok(day):
                continue
            s.J += [(day, co, a, m, '分'), (day, co, b, -m, '分')]; s.F.append(dict(day=day, co=co, a=a, b=b, m=m, u=x.get('单位') if x.get('单位') in s.d['单位'] else None, zy=x.get('摘要'), i=i))
            for k, up in ((a, AR), (b, AP)):                                # 借应收、贷应付＝增加
                k == up and s.side(k, co, x.get('单位'), day, m, 0)
            for k, dn in ((b, AR), (a, AP)):
                k == dn and s.side(k, co, x.get('单位'), day, -m, 1)

    def wagesheet(s):
        out = []
        for i, x in enumerate(s.d['表'][GZ]):
            w = s.staff.get(x.get('姓名')); ym = N(x.get('月份'))
            if not w or not (202001 <= ym <= 209912 and 1 <= ym % 100 <= 12) or eom(ym // 100, ym % 100) < s.start:
                continue
            co = s.co.index(w['员公司']); end = eom(ym // 100, ym % 100); di = x['改底'] if x.get('改底') is not None else N(w['底薪']); z = {k: N(x.get(k)) for k in ('计件', '补贴', '扣款', '个税')}; yf = r2(di + z['计件'] + z['补贴'] - z['扣款'])
            gs = x['个社'] if x.get('个社') is not None else N(w['员个社']); qs = x['公社'] if x.get('公社') is not None else N(w['员公社']); ge = z['个税']; r = dict(z, ym=ym, end=end, co=co, w=w['员工'], 底=di, 应发=yf, 个=gs, 公=qs, 实发=r2(yf - gs - ge), 总=r2(yf + qs), i=i); out.append(r)
            s.J += [(end, co, YT[w['员用途']], r['总'], '薪'), (end, co, WG, -r2(r['总'] - ge), '薪'), (end, co, TX, -ge, '薪')]
        return out

    def package(s):
        """套餐：每个月底看，到今天为止每一笔已经过了几天，过几天算几天的收入"""
        s.pk = {}; n = max(1, s.d['摊月']); op = s.d['科目期初'].get('预收套餐款', [0] * NC)
        for co in range(NC):
            was = 0
            for k in range(60):
                y, m = s.start.year + (s.start.month - 1 + k) // 12, (s.start.month - 1 + k) % 12 + 1; E = eom(y, m); cum = 0
                for z in s.P:
                    if z['co'] == co and z['ty'] == 2 and z['day'] <= E:
                        cum += z['e'] * min(1, ((E - z['day']).days + 1) / z['dn'])
                now = r2(cum + op[co] * min(n, k + 1) / n); s.pk[co, y * 100 + m] = r2(now - was); s.J += [(E, co, CARD, r2(now - was), '套'), (E, co, 32, -r2(now - was), '套')]; was = now

    def wages(s):
        o = Co.defaultdict(Co.Counter)
        for r in s.W:
            for k in ('实发', '个', '公', '个税'):
                o[r['ym'], r['co']][k] = r2(o[r['ym'], r['co']][k] + r[k])
        return o

    # ---------- 报表
    def bal(s, co, k, day):
        return sum(j[3] for j in s.J if j[2] == k and (co is None or j[1] == co) and (j[0] is None or j[0] <= day))

    def flow(s, co, k, a, b):
        return sum(j[3] for j in s.J if j[2] == k and (co is None or j[1] == co) and j[0] is not None and a <= j[0] <= b)

    def peer(s, co, day):
        """这家公司跟别的公司：正＝对方欠我们（每家分开看）"""
        return [r2(sum(z[3] for z in s.IC if z[1] == co and z[2] == x and z[0] <= day)) for x in range(NC) if x != co]

    # ---------- 记账凭证：直接从每一笔资料写分录，不看上面的 J，也不看表格
    def vouchers(s, co, y, m):
        """[(日期, 来源, [(科目, 明细, 借, 贷)…])]：逐笔的按 日期、哪张表、第几行 排，后面是每月汇总的。金额 0 的不出"""
        a, b = dt.date(y, m, 1), eom(y, m); on = lambda z: z['day'] is not None and a <= z['day'] <= b; who = lambda c: '往来：' + s.co[c]; no = '没登记的单位'; out = []; ac = lambda n: (s.accp[s.acc.index(n)], n); nil = lambda v: abs(v) < .005
        for z in s.M:
            if not on(z) or nil(z['amt']):
                continue
            o = z['o'] if z['k'] == XFER and z['o'] in s.acc else None; c2 = s.acco[s.acc.index(o)] if o else z['co']
            if co not in (z['zc'], c2):
                continue
            up = ac(z['a']) if z['zc'] == co else (IC, who(z['zc'])); dn = (IC, who(c2)) if c2 != co else ac(o) if o else (OP_ if z['k'] in (0, XFER) else z['k'], z['u'] or ''); v = abs(z['amt']); d, c = (up, dn) if z['amt'] > 0 else (dn, up)
            out.append((z['day'], 1, z['i'], [(*d, v, 0), (*c, 0, v)]))
        for z in s.E:
            if not on(z) or nil(z['amt']):
                continue
            pc = s.acco[s.acc.index(z['a'])] if z['a'] else None
            if co in (z['co'], pc):
                d = (z['g'], s.d['站点'][z['zn']][0] if z['zn'] is not None else '') if z['co'] == co else (IC, who(z['co'])); c = (AP, z['u'] or no) if pc is None else ac(z['a']) if pc == co else (IC, who(pc)); out.append((z['day'], 2, z['i'], [(*d, z['amt'], 0), (*c, 0, z['amt'])]))
        out += [(z['day'], 3, z['i'], [(STK, z['g'], z['amt'], 0), (AP, z['u'] or no, 0, z['amt'])]) for z in s.BUY if on(z) and z['co'] == co and not nil(z['amt'])]
        out += [(z['day'], 4, z['i'], [(z['code'], z['mc'], z['bp'], 0), (AP, z['u'] or no, 0, z['bp'])]) for z in s.A if on(z) and z['co'] == co and not z['old']]
        out += [(z['day'], 5, z['i'], [(z['a'], z['u'] or '', z['m'], 0), (z['b'], z['u'] or '', 0, z['m'])]) for z in s.F if on(z) and z['co'] == co and not nil(z['m'])]
        out.sort(key=lambda z: z[:3]); one = [(z[0], [tuple(l) for l in z[3]]) for z in out]
        # 每月汇总
        def book(rows):
            D_, C_ = Co.Counter(), Co.Counter()
            for k, x, d, c in rows:
                D_[k, x] += d; C_[k, x] += c
            L = [(k, x, r2(v), 0) for (k, x), v in D_.items() if not nil(v)] + [(k, x, 0, r2(v)) for (k, x), v in C_.items() if not nil(v)]
            return [(b, L)] if L else []
        P = [z for z in s.P if on(z) and z['co'] == co]; ck = {1: 31, 5: 31, 2: CARD, 3: DEP_, 4: DEP_}
        tail = book([(AR, z['u'], z['net'], 0) for z in P] + [(49, '', z['fee'], 0) for z in P] + [(ck[z['ty']], '', 0, z['e']) for z in P if z['ty'] in ck])
        rows = []
        for z in s.H:
            if on(z):
                pc = s.acco[s.acc.index(z['a'])] if z['a'] else None; code = 32 if z['jf'] == 4 else 31
                if z['co'] == co:
                    rows += [(*(ac(z['a']) if pc == co else (IC, who(pc)) if pc is not None else (AR, z['u'] or no)), z['amt'], 0), (code, '', 0, z['amt'])]
                elif pc == co:
                    rows += [(*ac(z['a']), z['amt'], 0), (IC, who(z['co']), 0, z['amt'])]
        tail += book(rows); v = s.pk.get((co, y * 100 + m), 0); tail += book([(CARD, '', v, 0), (32, '', 0, v)])
        W = [z for z in s.W if z['ym'] == y * 100 + m and z['co'] == co]; tail += book([(YT[s.staff[z['w']]['员用途']], '', z['总'], 0) for z in W] + [(WG, '', 0, z['总'] - z['个税']) for z in W] + [(TX, '代扣个税', 0, z['个税']) for z in W])
        G = [(z, z['mon'].get(y * 100 + m, 0)) for z in s.A if z['co'] == co]; tail += book([(z['ut'], '', q, 0) for z, q in G] + [(AD if z['code'] == FA else LT, '', 0, q) for z, q in G]); rows = []
        for z in s.A:
            if z['co'] == co and z['zp'] and a <= z['zp'] <= b:
                got = z['y0'] + sum(q for ym, q in z['mon'].items() if ym <= y * 100 + m); left = z['bp'] - got
                rows += [(44, '处置损失', left, 0)] + ([(AD, '', got, 0), (FA, '', 0, z['bp'])] if z['code'] == FA else [(LT, '', 0, left)])
        tail += book(rows); S = [z for z in s.S if on(z)]; use = [z for z in S if z['co'] == co and not (z['t'] == 20 and z['to'] != 'use')]; tail += book([(35, '', z['c'], 0) for z in use] + [(STK, '', 0, z['c']) for z in use])
        mv = [z for z in S if z['t'] == 21]; tail += book([(IC, who(z['co']), z['inv'], 0) for z in mv if z['to'] == co] + [(STK, '调进来', z['inv'], 0) for z in mv if z['co'] == co] + [(STK, '调出去', 0, z['inv']) for z in mv if z['to'] == co] + [(IC, who(z['to']), 0, z['inv']) for z in mv if z['co'] == co])
        net = {k: r2(s.flow(co, k, a, b)) for k in PLC}; inc = [k for k in PLC if k in INC]; cost = [k for k in PLC if k not in INC]
        tail += book([(k, '', -net[k], 0) for k in inc] + [(BNL, '', 0, -sum(net[k] for k in inc))]); tail += book([(BNL, '', sum(net[k] for k in cost), 0)] + [(k, '', 0, net[k]) for k in cost])
        if m == 12:
            p = r2(-sum(s.flow(co, k, dt.date(y, 1, 1), b) for k in PLC)); q = abs(p); tail += book([(BNL, '', q, 0), (DIV, '未分配利润', 0, q)] if p > 0 else [(DIV, '未分配利润', q, 0), (BNL, '', 0, q)])
        return one, tail
