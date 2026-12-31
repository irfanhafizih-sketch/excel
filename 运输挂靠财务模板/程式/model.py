"""运输公司的独立记账模型：运单、挂靠收费、管理费、标准变动怎么记账，五张自己的报表怎么比（只看假资料，不看表格公式）"""
import km, tkit
from km import *
from tkit import CL, short, as_day, last_day, default_sels

tkit.OUT_.add('代垫挂靠车的钱'); no = '没登记的单位'
TY = {x[0]: (x[1], x[2]) for x in CHG}


class Model(km.Model):
    def __init__(s, d):
        rows = lambda k: rows_of(d, k); s.cars = {}; s.xl = {}; s.fm = {}
        for k, key, o in (('对象', '对象', s.cars), ('线路', '线路', s.xl), ('费目', '费目', s.fm)):
            for x in rows(k):
                x.get(key) and o.setdefault(x[key], x)
        names = {'线路': s.xl, '对象': s.cars, '员工': {x['员工']: x for x in rows('员工')}}; s.chg = Co.defaultdict(list)
        for x in rows('变动'):
            if x.get('变目') in TY and x.get('变名') in names[TY[x['变目']][0]] and isinstance(x.get('变日'), dt.date) and isinstance(x.get('变值'), (int, float)):
                s.chg[x['变目'], x['变名']].append((x['变日'], x['变值']))
        s.full = d.get('参数', {}).get('口径') == '全额'; s.L5 = []; super().__init__(d)

    def std(s, kind, name, day, base):
        """那一天的标准：最后一次改的，没改过用档案的"""
        L = [z for z in s.chg.get((kind, name), []) if z[0] <= day]; top = max((z[0] for z in L), default=None); return next(z[1] for z in L if z[0] == top) if L else N(base)

    kind = lambda s, ob: 2 if ob in s.cars and s.cars[ob].get('性质') == '挂靠' else 1
    owner = lambda s, ob: s.cars[ob].get('车主') if s.kind(ob) == 2 and s.cars[ob].get('车主') in s.unit else None

    def five(s, day, what, ob, u, up):
        """车主往来的每一笔：台账用。ob＝哪辆车、u＝哪个车主、up＝正的是我们多欠他"""
        s.L5.append((day, what, ob, u, up))

    # ---------- 运单（要先算好，工资的提成要用）
    def outs(s):
        s.Y = []
        for i, x in enumerate(s.T[YD]):
            day = x.get('日期')
            if not s.ok(day):
                continue
            g = lambda k, L: x.get(k) if x.get(k) in L else None; ob = g('对象', s.cars); k = s.kind(ob); car = s.cars.get(ob, {}); l = g('线路', s.xl); xl = s.xl.get(l, {}); how = x.get('计价') or xl.get('线计') or '吨'; a, b = x.get('装吨'), x.get('卸吨'); a, b = (a, b) if s.par.get('计吨') == '装货吨数' else (b, a)
            dn = N(a if a is not None else b); gl = N(x['公里'] if x.get('公里') is not None else xl.get('线里')); sl = {'吨': dn, '趟': 1, '公里': gl}[how]; dj = N(x['单价']) if x.get('单价') is not None else s.std('运价', l, day, xl.get('线价')) if l else 0; yz = r2(sl * dj); yf = r2(yz + N(x.get('另加')) - N(x.get('磅扣')))
            f = lambda kd, key: r2(yf * s.std(kd, ob, day, car.get(key))) if k == 2 else 0; fw, sd = f('服务费率', '服率'), f('税点', '税率'); gz = r2(yf - fw - sd) if k == 2 else 0; w = None if k == 2 else x['司机'] if x.get('司机') else car.get('车司机'); w = w if w in s.staff else None; per = s.std('每趟提成', l, day, xl.get('线提')) if l else 0
            tc = 0 if not w else r2(x['改提'] if x.get('改提') is not None else per if per > 0 else yf * s.std('提成比例', w, day, s.staff[w].get('提率')))
            s.Y.append(dict(x, i=i, day=day, ob=ob, k=k, own=s.owner(ob), u=g('单位', s.unit), a=g('账户', s.acc), l=l, dn=dn, gl=gl, sl=sl, dj=dj, yz=yz, yf=yf, fw=fw, sd=sd, gz=gz, w=w, tc=tc))
        return []

    def costs(s):
        super().costs(); J, D2 = s.J, []                             # 选了挂靠车的费用，从成本改记到车主账上
        for z in s.E:
            if s.kind(z['ob']) == 2:
                j = next(q for q, x in enumerate(J) if x[0] == z['day'] and x[3] == '费' and x[1] == z['g'] and x[4] == z['ob'] and abs(x[2] - z['amt']) < 1e-9) if z['amt'] else None
                if j is not None:
                    J[j] = (z['day'], OWN, z['amt'], '费', z['ob'])
                z['g'] = OWN; o = s.owner(z['ob']); s.side(3, o, z['day'], -z['amt'], 0); s.five(z['day'], 'fy', z['ob'], o, -z['amt']); z['car'], z['ob'] = z['ob'], o or no

    def money(s):
        T = s.T[ZJ]; new = []
        for x in T:                                                 # 挂靠车的费用：当作车主往来、单位换成车主
            sx, k = s.cat.get(x.get('类别'), (None, 0)); ob = x.get('对象')
            if s.kind(ob) == 2 and 31 <= k < 99 and k not in INC:
                t = '※' + x['类别']; s.cat[t] = (sx, OWN); o = s.owner(ob); x = dict(x, 类别=t, 单位=o or '', 原单=o or x.get('单位'), 原=x['类别'])
            new.append(x)
        s.T = {**s.T, ZJ: new}; super().money(); s.T = {**s.T, ZJ: T}
        for z in s.M:
            if z.get('原'):
                z['cat'] = z['类别'] = z['原']; z['uu'] = z['原单'] or ''
            if z['k'] == OWN:
                s.five(z['day'], 'fy' if z.get('原') else 'fk', z['ob'], z['u'], z['amt'])
        s.cat = {k: v for k, v in s.cat.items() if k[0] != '※'}

    def journal(s):
        super().journal()
        for z in s.F:
            ob = s.T[FL][z['i']].get('对象'); ob = ob if ob in s.obs else None; z['car'] = ob
            for k, g in ((z['a'], -1), (z['b'], 1)):
                k == OWN and s.five(z['day'], 'qt', ob, z['u'], g * z['m'])

    def biz(s):
        for z in s.Y:
            day, yf, o = z['day'], z['yf'], z['own']; to = s.acc[z['a']]['k'] if z['a'] else AR; s.due(1, day, z['u'], yf); s.cashin(day, z['a'], yf, '当场收的运费') if z['a'] else s.side(1, z['u'], day, yf, 0)
            if z['k'] == 1:
                s.post(day, '运', [(to, yf), (S_OWN, -yf)], z['ob'])
            else:
                kf = r2(z['fw'] + z['sd']); s.post(day, '运', [(to, yf), (S_GK, -yf), (C_GK, z['gz']), (OWN, -z['gz'])] if s.full else [(to, yf), (OWN, -yf), (OWN, kf), (S_FEE, -z['fw']), (S_TAX, -z['sd'])], z['ob']); s.side(3, o, day, z['gz'], 0); s.five(day, 'yf', z['ob'], o, yf); s.five(day, 'fw', z['ob'], o, -z['fw']); s.five(day, 'sd', z['ob'], o, -z['sd'])
            z['tc'] and s.post(day, '运', [(C_DRV, z['tc']), (TCQ, -z['tc'])], z['ob'])
        s.H = []
        for i, x in enumerate(s.T[GS]):
            day, ob = x.get('日期'), x.get('对象')
            if not s.ok(day) or s.kind(ob) != 2:
                continue
            g = lambda k, L: x.get(k) if x.get(k) in L else None; je = r2(N(x.get('金额'))); inc = s.fm.get(x.get('项目'), {}).get('目性') == '公司收入'; a = None if inc else g('账户', s.acc); u = g('单位', s.unit); o = s.owner(ob); z = dict(i=i, day=day, ob=ob, own=o, je=je, inc=inc, a=a, u=u); s.H.append(z); s.post(day, '挂', [(OWN, je), (S_FEE if inc else s.acc[a]['k'] if a else AP, -je)], ob); s.side(3, o, day, -je, 0); s.five(day, 'dd', ob, o, -je)
            if not inc:
                s.cashin(day, a, -je, '代垫挂靠车的钱') if a else s.side(2, u, day, je, 0); u and s.due(2, day, u, je)
        s.days = [z["day"] for z in s.Y + s.H]; s.W = []; end = last_day(s); s.B = []
        for ob, car in s.cars.items() if end > s.start else ():     # 管理费：整月收；还没开始录的不算
            if s.kind(ob) == 2 and (N(car.get('管费')) or s.chg.get(('管理费', ob))):
                a = max(s.start, car.get('挂起') or s.start); b = car.get('停用') or LAST; y, m = a.year, a.month
                while (y, m) <= min((b.year, b.month), (end.year + 1, 12)):
                    e = eom(y, m); v = r2(s.std('管理费', ob, e, car.get('管费'))); o = s.owner(ob); s.B.append(dict(day=e, ob=ob, own=o, je=v)); s.post(e, '管', [(OWN, v), (S_FEE, -v)], ob); s.side(3, o, e, -v, 0); s.five(e, 'gl', ob, o, -v); y, m = y + m // 12, m % 12 + 1

    def wagesheet(s):
        out = []; T = Co.Counter()
        for z in s.Y:
            T[z['w'], YM(z['day'])] += z['tc']
        for i, x in enumerate(s.T[GZ]):
            w = s.staff.get(x.get('姓名')); ym = N(x.get('月份'))
            if not w or not (202001 <= ym <= 209912 and 1 <= ym % 100 <= 12) or eom(ym // 100, ym % 100) < s.start:
                continue
            nm = w['员工']; end = eom(ym // 100, ym % 100); q = lambda a, kd, k: x[a] if x.get(a) is not None else s.std(kd, nm, end, w.get(k)); z = {k: N(x.get(k)) for k in ('计件', '补贴', '扣款', '个税')}; di, gs, qs = q('改底', '底薪', '底薪'), q('个社', '个人社保', '员个社'), q('公社', '公司社保', '员公社'); zt = r2(T[nm, ym]); yf = r2(di + z['计件'] + z['补贴'] - z['扣款'] + zt); ob = x.get('对象') or w.get('员对象'); ob = ob if ob in s.obs else None; ge = z['个税']; tot = r2(yf + qs)
            r = dict(z, ym=ym, end=end, w=nm, 底=di, 自提=zt, 应发=yf, 个=gs, 公=qs, 实发=r2(yf - gs - ge), 总=tot, i=i, k=YT_YG.get(w.get('员用途'), C_ADM), ob=ob); out.append(r); s.post(end, '薪', [(r['k'], r2(tot - zt)), (TCQ, zt), (WG, -r2(tot - ge)), (TX, -ge)], ob)
        return out

    # ---------- 凭证
    def one(s, a, b):
        return [(z['day'], 0, z['i'], [(OWN, z['own'] or no, z['je'], 0), (*((S_FEE, '') if z['inc'] else (s.acc[z['a']]['k'], z['a']) if z['a'] else (AP, z['u'] or no)), 0, z['je'])]) for z in s.H if a <= z['day'] <= b and not nil(z['je'])]

    def tail(s, a, b):
        on = lambda L: [z for z in L if a <= z['day'] <= b]; Y, G, B_ = on(s.Y), [z for z in on(s.Y) if z['k'] == 2], on(s.B); W = [z for z in s.W0 if a <= z['end'] <= b]
        r1 = [((s.acc[z['a']]['k'], z['a']) if z['a'] else (AR, z['u'] or no)) + (z['yf'], 0) for z in Y] + [(S_OWN, '', 0, z['yf']) for z in Y if z['k'] == 1] + [(OWN, z['own'] or no, 0, z['gz'] if s.full else z['yf']) for z in G] + ([(C_GK, '', z['gz'], 0) for z in G] + [(S_GK, '', 0, z['yf']) for z in G] if s.full else [])
        r2_ = [] if s.full else [(OWN, z['own'] or no, r2(z['fw'] + z['sd']), 0) for z in G] + [(S_FEE, '', 0, z['fw']) for z in G] + [(S_TAX, '', 0, z['sd']) for z in G]
        return [r1, r2_, [(OWN, z['own'] or no, z['je'], 0) for z in B_] + [(S_FEE, '', 0, z['je']) for z in B_], [(C_DRV, '', z['tc'], 0) for z in Y] + [(TCQ, '', 0, z['tc']) for z in Y], [(z['k'], '', z['总'] - z['自提'], 0) for z in W] + [(TCQ, '', z['自提'], 0) for z in W] + [(WG, '', 0, z['总'] - z['个税']) for z in W] + [(TX, '', 0, z['个税']) for z in W]]

    def vouchers(s, y, m):
        s.W0, s.W = s.W, []                                         # 工资那一张自己写（提成是转走的）
        try:
            return super().vouchers(y, m)
        finally:
            s.W = s.W0

    # ---------- 每辆车
    def liang(s, ob, a, b):
        return sum(N(x.get('量')) for x in s.T[FY] if s.ok(x.get('日期')) and a <= x['日期'] <= b and (x.get('对象') if x.get('对象') in s.obs else None) == ob)

    def trips(s, a, b, **k):
        return [z for z in s.Y if a <= z['day'] <= b and all(z[q] == v for q, v in k.items())]

    def obj_more(s, ob, a, b):
        L = s.trips(a, b, ob=ob); return [len(L), sum(z['gl'] for z in L), s.liang(ob, a, b)]


# ==================== 五张报表 ====================
GRP = {'油': [C_OIL, C_EL], '路': [C_ROAD], '修': [C_FIX], '司': [C_DRV], '保': [C_INS], '折': [C_DEP]}
KS = ['趟', '里', '收', '油', '路', '修', '司', '保', '折', '他', '利']


def car_row(m, w, ob, a, b, liang=False):
    """ob：某辆车、None 公共、0 整个公司"""
    v = {k: r2(w.pl(k, a, b, ob)) for k in PLC}; T = m.trips(a, b) if ob == 0 else m.trips(a, b, ob=ob); o = {'趟': len(T), '里': sum(z['gl'] for z in T), '收': sum(v[k] for k in REV)}; o.update({t: sum(v[k] for k in L) for t, L in GRP.items()}); o['利'] = sum(v[k] * (1 if k in INC else -1) for k in PLC); o['他'] = o['收'] - o['利'] - sum(o[t] for t in GRP); o['量'] = m.liang(ob, a, b) if ob else 0; return {k: r2(x) for k, x in o.items()}


def adds(L):
    o = Co.Counter({k: 0 for k in KS + ['量']}); [o.update(x) for x in L]; return {k: r2(v) for k, v in o.items()}


def cmp_cars(c, w, m, sel, bk):
    ws, X = '单车利润', bk.car; a, b = w.span(sel['期间']); at = X['at']; R = {n: car_row(m, w, n, a, b) for n in m.obs}; own = [n for n in m.obs if m.kind(n) == 1]; e = [CL(4 + len(KS) + i) for i in range(4)]
    def line(r, v, tag, four=True, two=True, one=True):
        for k in KS:
            c.eq(ws, f'{at[k]}{r}', v[k], f'{tag} {k}', .06)
        if not two:
            if one:
                c.eq(ws, f'{e[0]}{r}', v['利'] / v['收'] if v['收'] else 0, tag + ' 利润率', .0005); c.eq(ws, f'{e[1]}{r}', v['利'] / v['趟'] if v['趟'] else 0, tag + ' 每趟', .03)
            return
        c.eq(ws, f'{e[0]}{r}', v['利'] / v['收'] if v['收'] else 0, tag + ' 利润率', .0005); c.eq(ws, f'{e[1]}{r}', v['利'] / v['趟'] if v['趟'] else 0, tag + ' 每趟', .03); c.eq(ws, f'{e[2]}{r}', v['油'] / v['里'] if v['里'] else 0, tag + ' 每公里油电'); four and c.eq(ws, f'{e[3]}{r}', v['量'] / v['里'] * 100 if v['里'] else 0, tag + ' 油耗')
    live = [n for n in own if R[n]['趟'] or R[n]['收'] or R[n]['利']]
    for i, p in enumerate(POWER):
        L = [n for n in own if m.cars[n].get('动力') == p]; c.eq(ws, f'C{X["p0"] + i}', len([n for n in L if n in live]), p + ' 几辆'); line(X['p0'] + i, adds(R[n] for n in L), p)
    r = X['p0'] + len(POWER); c.eq(ws, f'C{r}', len(live), '自有几辆'); line(r, adds(R[n] for n in own), '自有合计', False); h = X['a'] - 4; line(h, car_row(m, w, 0, a, b), '公司', False, False); line(h + 1, adds(R[n] for n in own), '自有', False); line(h + 2, adds(R[n] for n in m.obs if n not in own), '挂靠', False, False); line(h + 3, car_row(m, w, None, a, b), '公共', False, False, False); c.text(ws, 'C3', '✔')
    live.sort(key=lambda n: -(R[n]['利'] - (m.obs.index(n) + 1) / 1e6))
    for k, n in enumerate(live):
        r = X['a'] + k; c.eq(ws, f'B{r}', n); line(r, R[n], n)
    len(live) < N_OB and c.eq(ws, f'B{X["a"] + len(live)}', '', '多出来的行'); one = sel['对象']
    for q in range(13):
        zero = not one or q > w.mo; v = adds([]) if zero else car_row(m, w, one, *(w.month(q) if q else (w.y0, w.end)))
        det = {k: 0 if zero else r2(w.pl(k, *(w.month(q) if q else (w.y0, w.end)), one)) for k in PLC}
        for k, r in X['m'].items():
            want = det[k] if isinstance(k, int) else v['利'] / v['收'] if k == '率' and v['收'] else 0 if k == '率' else (v['利'] / v['趟'] if v['趟'] else 0) if k == '每' else (v['量'] / v['里'] * 100 if v['里'] else 0) if k == '耗' else v[k]; c.eq(ws, f'{CL(3 + q)}{r}', want, f'{one} {k} {q}月', .0005 if k == '率' else .06)


def cmp_ledger(c, w, m, sel, bk):
    ws, X = '挂靠车台账', bk.gkb['X']; a, b = w.span(sel['期间']); gk = [n for n in m.obs if m.kind(n) == 2]; mine = Co.defaultdict(list); [mine[m.owner(n)].append(n) for n in gk]; new = lambda: Co.Counter({k: 0 for k in X}); R = {n: new() for n in gk}; O = Co.defaultdict(new); tot = new()
    for u, x in m.d.get('往来期初', []):
        tot['初'] += x.get('车主') or 0; O[u if u in m.unit else None]['初'] += x.get('车主') or 0
    for day, what, ob, u, up in m.L5:                               # 车主看单位那一栏，车看车牌那一栏
        if day <= b:
            k, v = ('初', up) if day < a else (what, up if what in ('yf', 'qt') else -up); tot[k] += v; O[u][k] += v
            if ob in R:
                R[ob][k] += v
    for z in m.trips(a, b, k=2):
        R[z['ob']]['趟'] += 1; O[z['own']]['趟'] += 1; tot['趟'] += 1
    for n in gk:
        v = car_row(m, w, n, a, b)['利']; R[n]['赚'] = v; tot['赚'] += v; O[m.owner(n)]['赚'] += v
    for v in [*R.values(), *O.values(), tot]:
        v['末'] = v['初'] + v['yf'] + v['qt'] - sum(v[k] for k in ('fw', 'sd', 'gl', 'dd', 'fy', 'fk'))
    big = lambda v: any(abs(v[k]) > .004 for k in X); L = []; got = new()
    for u in m.units + [None]:
        cs = mine.get(u, []); rest = new(); rest.update(O[u]); [rest.subtract(R[n]) for n in cs]
        if u is None:
            L += [(n, m.cars[n].get('车主') or '', R[n]) for n in cs if big(R[n])]; [got.update(R[n]) for n in cs]; continue
        if len(cs) == 1:
            L += [(cs[0], u, O[u])] if big(O[u]) else []
        else:
            cars_ = [(n, u, R[n]) for n in cs if big(R[n])]; more = [('没选车牌的' if cs else '没有挂靠车', u, rest)] if big(rest) else []; L += ([(f'{len(cs)} 辆车合计', u, O[u])] if cs and (cars_ or more) else []) + cars_ + more
        got.update(O[u])
    c.eq(ws, f'{CL(4 + X.index("末"))}6', -w.bal(OWN), '期末跟总账', .06)
    for i, k in enumerate(X):
        q = CL(4 + i); c.eq(ws, f'{q}6', tot[k], '合计 ' + k, .06); c.eq(ws, f'{q}7', tot[k] - got[k], '没对上 ' + k, .06)
    for j, (n, u, v) in enumerate(L):
        r = bk.gkb['a'] + j; c.eq(ws, f'B{r}', n); c.eq(ws, f'C{r}', u); [c.eq(ws, f'{CL(4 + i)}{r}', v[k], f'{n} {k}', .04) for i, k in enumerate(X)]
    c.eq(ws, f'B{bk.gkb["a"] + len(L)}', '', '多出来的行')


def owners(m):
    return [u for u in m.units if m.unit[u].get('单类') == '车主']


def bill_sel(k, m):
    O = owners(m); L = last_day(m)
    if not O:
        return None, None, None
    n = Co.Counter(u for _, _, _, u, _ in m.L5 if u in O); O = [u for u, _ in n.most_common()] + [u for u in O if u not in n]; return O[k % len(O)], None if k % 2 == 0 else m.start + dt.timedelta(12), None if k != 3 else L - dt.timedelta(5)


def cmp_bill(c, w, m, sel, bk):
    ws = '车主对账单'; u, a, b = sel['自己'][ws, 'B3'], sel['自己'][ws, 'K3'], sel['自己'][ws, 'K4']
    if not u:
        c.text(ws, 'D3', '※'); return
    lo = max(m.start, a or w.beg); hi = b or max(w.end, a or w.end); L = last_day(m); L = max(w.end, eom(L.year, L.month)); L5 = [z for z in m.L5 if z[1] != 'gl' or z[0] <= L]        # 还没到的月份不收管理费
    op = sum(x.get('车主') or 0 for q, x in m.d.get('往来期初', []) if q == u) + sum(v for d, _, _, q, v in L5 if q == u and d < lo); E = [z for z in L5 if z[3] == u and lo <= z[0] <= hi]; S = Co.Counter(); [S.update({z[1]: z[4]}) for z in E]; T = [z for z in m.Y if z['own'] == u and lo <= z['day'] <= hi]
    for q, v in zip('BCDEFGHIJKL', (op, len(T), S['yf'], -S['fw'], -S['sd'], -S['gl'], -S['dd'], -S['fy'], -S['fk'], S['qt'], op + sum(S.values()))):
        c.eq(ws, f'{q}7', v, f'{u} {q}7', .03)
    c.eq(ws, 'K10', op, '期初', .03); ev = [(z['day'], r2(z['yf']), r2(z['fw'] + z['sd']), 0) for z in T] + [(d, 0, r2(-v if k != 'qt' else -v), 0) for d, k, _, _, v in E if k in ('gl', 'dd', 'fy', 'qt')] + [(d, 0, 0, r2(-v)) for d, k, _, _, v in E if k == 'fk']; got = []; r = 11; bal = op
    while r < 11 + N_CD and c.v(ws, f'A{r}') not in (None, ''):
        g = [r2(N(c.v(ws, f'{q}{r}'))) for q in 'HIJ']; got.append((as_day(c.v(ws, f'B{r}')), *g)); bal += g[0] - g[1] - g[2]; c.eq(ws, f'K{r}', bal, '结余', .03); r += 1
    c.n += 4 * len(ev)
    if short(got, ev, N_CD):
        c.bad.append((c.tag, ws, u, len(got), len(ev), '多的', list(Co.Counter(got) - Co.Counter(ev))[:3], '少的', list(Co.Counter(ev) - Co.Counter(got))[:3]))


def cmp_kx(c, w, m, sel, bk):
    ws, a = '客户线路', bk.kx['a']; lo, hi = w.span(sel['自己'][ws, 'B3']); T = m.trips(lo, hi); avg = lambda x, y: r2(x / y) if y else 0; owe = w.party(1, w.end)
    def block(c0, names, key, f, extra, rank):
        tot = f(T); V = [CL(c0 + 2 + i) for i in range(9)]; L = []
        for r, x, n in ((6, tot, '合计'), (7, f([z for z in T if z[key] is None]), '没登记')):
            [c.eq(ws, f'{q}{r}', y, f'{n} {q}', .03) for q, y in zip(V, list(x) + extra(x, tot, n))]
        for i, n in enumerate(names, 1):
            x = f([z for z in T if z[key] == n]); any(x) and L.append((-(x[rank] - i / 1e6), n, x))
        L.sort(key=lambda z: z[0])
        for k, (_, n, x) in enumerate(L[:N_KX]):
            c.eq(ws, f'{CL(c0 + 1)}{a + k}', n); [c.eq(ws, f'{q}{a + k}', y, f'{n} {q}', .03) for q, y in zip(V, list(x) + extra(x, tot, n))]
        len(L) < N_KX and c.eq(ws, f'{CL(c0 + 1)}{a + len(L)}', '', '多出来的行')
    S = lambda L, k: sum(z[k] for z in L); block(1, m.units, 'u', lambda L: (len(L), S(L, 'dn'), S(L, 'yf'), S([z for z in L if z['k'] == 1], 'yf'), S([z for z in L if z['k'] == 2], 'yf')), lambda x, t, n: [x[2] / t[2] if t[2] else 0, avg(x[2], x[0])] + ([owe.get(n, 0)] if n in m.unit else []), 2); block(12, list(m.xl), 'l', lambda L: (len(L), S(L, 'dn'), S(L, 'gl'), S(L, 'yf')), lambda x, t, n: [x[3] / t[3] if t[3] else 0, avg(x[3], x[0]), avg(x[3], x[2])], 3)


def cmp_due(c, w, m, sel, bk):
    ws = '到期提醒'; d = sel['自己'][ws, 'B3'] or min(w.end, last_day(m)); ex = N(m.par.get('提醒天')); L = []
    for i, n in enumerate(m.obs):
        x = m.cars[n]
        if x.get('停用') and x['停用'] <= d:
            continue
        for q, (t, k) in enumerate((('保险', '险到'), ('年检', '检到'), ('营运证', '营到'), ('挂靠合同', '靠到'))):
            if x.get(k) and not (k == '靠到' and m.kind(n) == 1):
                L.append((x[k], i * 4 + q, n, t))
    L.sort(); c.eq(ws, 'M2', sum(z[0] < d for z in L), '过期'); c.eq(ws, 'M3', sum(0 <= (z[0] - d).days <= ex for z in L), '快到'); c.eq(ws, 'M4', len(L), '一共')
    for k, (day, _, n, t) in enumerate(L[:N_DQ]):
        r = 6 + k; left = (day - d).days; c.eq(ws, f'B{r}', n); c.eq(ws, f'F{r}', t); c.eq(ws, f'G{r}', day); c.eq(ws, f'H{r}', left); c.text(ws, f'I{r}', '※' if left < 0 else '△' if left <= ex else '')
    len(L) < N_DQ and c.eq(ws, f'B{6 + len(L)}', '', '多出来的行')


def compare(c, w, m, sel, bk):
    for f in (cmp_cars, cmp_ledger, cmp_bill, cmp_kx, cmp_due):
        f(c, w, m, sel, bk)
    h = {c.v('首页', f'B{r}'): str(c.v('首页', f'D{r}')) for r in range(bk.chk[0], bk.chk[1] + 1)}; ks = [k for k in h if '挂靠车台账' in k]; c.n += 1; ks and h[ks[0]][:1] in '✔※' or c.bad.append((c.tag, '首页', '台账', h)); tc = -w.bal(TCQ); c.n += 1; (h['司机提成有没有漏做工资'][0] == '✔') == (abs(tc) < .01) or c.bad.append((c.tag, '首页', '提成', h['司机提成有没有漏做工资'], tc)); h['管理费算得完整'][0] == '✔' or c.bad.append((c.tag, '首页', h['管理费算得完整']))


def select(k, m, bk):
    s = default_sels(m)[k]; u, a, b = bill_sel(k, m); return {('单车利润', 'B3'): s['期间'], ('单车利润', bk.car['sel']): s['对象'], ('挂靠车台账', 'B3'): s['期间'], ('车主对账单', 'B3'): u, ('车主对账单', 'K3'): a, ('车主对账单', 'K4'): b, ('客户线路', 'B3'): ['本年累计', '本年累计', '本月', '本月'][k], ('到期提醒', 'B3'): None if k < 2 else last_day(m) - dt.timedelta(40 * k)}


def entry(c, m):
    row = lambda sh, i, k, v: c.eq(sh, f'{C[sh][k]}{T0 + i}', v, k)
    for z in m.Y:
        [row(YD, z['i'], k, z[q]) for k, q in (('运价', 'dj'), ('运费', 'yz'), ('应收', 'yf'), ('服务', 'fw'), ('税点', 'sd'), ('归主', 'gz'), ('提成', 'tc'))]
    for z in m.H:
        row(GS, z['i'], '车主', m.cars[z['ob']].get('车主') or '')
    for z in m.W:
        [row(GZ, z['i'], k, z[k]) for k in ('自提',)]
