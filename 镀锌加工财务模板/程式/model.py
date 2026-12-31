"""镀锌加工的独立模型：照业务规则从资料直接算，不看表格公式。"""
import km
from km import *
import tkit


class Model(km.Model):
    def prices(s):
        s.PR = []
        for i, x in enumerate(rows_of(s.d, '价格')):
            u, g = x.get('价户'), x.get('价工')
            if (u and u not in s.unit) or (g and g not in s.gjs) or x.get('价方') not in FS or not isinstance(x.get('价日'), dt.date) or not isinstance(x.get('价钱'), (int, float)):
                continue
            s.PR.append((u, g, x['价方'], x['价日'], -i, x['价钱']))

    def quote(s, u, g, f, day):
        """先找这个客户这种工件的，再找这个客户不分工件的，再通用的；同一级取日期最近的一行"""
        for a, b in ((u, g), (u, None), (None, g), (None, None)):
            L = [q for q in s.PR if q[0] == a and q[1] == b and q[2] == f and q[3] <= day]
            if L:
                return max(L, key=lambda q: (q[3], q[4]))[5]
        return 0

    def outs(s):
        s.gj = {x['工件']: x for x in rows_of(s.d, '工件')}; s.gjs = list(s.gj); s.prices(); reg = lambda x, k, L: x.get(k) if x.get(k) in L else None; s.L, s.C, s.R = [], [], []
        for i, x in enumerate(s.T[LL]):
            lx = x.get('类型') or '来料'; day = x.get('日期')
            if lx == '期初在厂':
                day = None
            elif lx not in LT_ or not s.ok(day):
                continue
            k = -1 if lx == '原样退回' else 1; s.L.append(dict(i=i, day=day, u=reg(x, '单位', s.unit), g=reg(x, '工件', s.gj), j=k * N(x.get('件数')), h=k * N(x.get('黑重'))))
        for i, x in enumerate(s.T[RB]):
            s.ok(x.get('日期')) and s.R.append(dict(day=x['日期'], ob=reg(x, '对象', s.obs), **{k: N(x.get(k)) for k in ('产量', '返镀', '用气', '用电', '锌灰', '锌渣')}))
        for i, x in enumerate(s.T[CH]):
            if not s.ok(x.get('日期')):
                continue
            lx, f = x.get('类型') or '加工费', x.get('方式') or '按白件重'; lx = lx if lx in LX else '其他'; f = f if f in FS else '按白件重'; z = dict(i=i, day=x['日期'], lx=lx, u=reg(x, '单位', s.unit), g=reg(x, '工件', s.gj), a=reg(x, '账户', s.acc), ob=reg(x, '对象', s.obs), js=N(x.get('件数')), hz=N(x.get('黑重')), bz=N(x.get('白重')), jj=N(x.get('加收')), dh=x.get('单号') or '')
            z['dj'] = N(x['改价']) if x.get('改价') is not None else s.quote(z['u'], z['g'], f, z['day']) if lx == '加工费' else 0; z['je'] = r2({'按白件重': z['bz'], '按黑件重': z['hz'], '按件': z['js'], '包价': 1}[f] * z['dj']); z['hj'] = r2(z['je'] + z['jj']); own = lx in ('加工费', '包工包料')
            z['du'] = (z['bz'] or z['hz']) if own else 0; both = own and z['bz'] > 0 and z['hz'] > 0; z['sh'], z['sb'] = (z['hz'], z['bz']) if both else (0, 0); z['jg'] = z['je'] if own else 0; z['lv'] = r2(z['bz'] / z['hz'] - 1, 4) if both else ''; s.C.append(z)
        s.days = [z['day'] for L in (s.L, s.R, s.C) for z in L if z['day']]; return []

    def biz(s):
        code = {'加工费': JF, '包工包料': BL, '卖锌渣锌灰': ZL, '其他': QTA}
        for z in s.C:
            s.post(z['day'], '出', [(code[z['lx']], -z['je']), (QTA, -z['jj']), (s.acc[z['a']]['k'] if z['a'] else AR, z['hj'])], z['ob']); s.due(1, z['day'], z['u'], z['hj']); s.cashin(z['day'], z['a'], z['hj'], '出货当场收的') if z['a'] else s.side(1, z['u'], z['day'], z['hj'], 0); z['code'] = code[z['lx']]
        s.zn = [(g['day'], g['ob'], (g['n'] if g['t'] == 4 else -g['n']) * N(s.items[g['g']].get('折公斤'))) for g in s.G if g['t'] in (4, 5) and g['code'] == XIN]

    def auto(s, x, w, ym):
        ob = x.get('对象') or w.get('员对象'); ob = ob if ob in s.obs else None; return N(w.get('吨提')) * sum(z['产量'] for z in s.R if YM(z['day']) == ym and (ob is None or z['ob'] == ob))

    def obj_more(s, ob, a, b):
        return [sum(z['产量'] for z in s.R if z['ob'] == ob and a <= z['day'] <= b)]

    def tail(s, a, b):
        D_ = [z for z in s.C if a <= z['day'] <= b]; return [[((s.acc[z['a']]['k'], z['a']) if z['a'] else (AR, z['u'] or '没登记的单位')) + (z['hj'], 0) for z in D_] + [(z['code'], '', 0, z['je']) for z in D_] + [(QTA, '', 0, z['jj']) for z in D_]]


def select(k, m, bk):
    ob = [None, m.obs[0] if m.obs else None, m.obs[-1] if m.obs else None, None][k]; busy = Co.Counter(z['u'] for z in m.C if z['u']).most_common(2); u = [None, busy[0][0] if busy else None, None, busy[-1][0] if busy else None][k]
    return {('经营分析', 'B3'): ob, ('客户分析', 'B3'): ['本月', '本年累计'][k % 2], ('工件分析', 'B3'): ['本年累计', '本月', '本年累计', '本年累计'][k], ('工件分析', 'E3'): u}


def compare(c, w, m, sel, bk):
    S = sel['自己']; inn = lambda z, a, b: z['day'] is not None and a <= z['day'] <= b; dv = lambda x, y, n=2: r2(x / y, n) if y else 0
    # 经营分析
    ws, ob = '经营分析', S['经营分析', 'B3']; mine = lambda o: ob is None or o == ob; keep = Co.defaultdict(float)
    def month(r, a, b, zero):
        q = lambda L, k: sum(z[k] for z in L if inn(z, a, b) and mine(z['ob'])); pl = lambda *ks: sum(w.pl(k, a, b, 0 if ob is None else ob) for k in ks); v = [q(m.R, '产量'), q(m.C, 'du'), pl(JF, BL), pl(QTA), pl(ZL)] + [pl(k) for k in (XIN, QI, DIAN, SUAN, REN, ZJF, QTB, GANG)]; v += [sum(v[5:])]; v += [sum(v[2:5]) - v[13]]; v = [0] * 15 if zero else v
        for i, x in enumerate(v):
            c.eq(ws, f'{CL(2 + i)}{r}', x, f'一 {r}', .06 if i > 1 else .002)
        cl, ch = v[0], v[1]; e = [dv(v[2], ch), dv(v[3], ch), dv(v[4], cl)] + [dv(x, cl) for x in v[5:13]] + [dv(v[13], cl)]; e += [e[0] + e[1] + e[2] - e[11], v[14] / sum(v[2:5]) if abs(sum(v[2:5])) > .004 else 0]
        for i, x in enumerate(e):
            c.eq(ws, f'{CL(2 + i)}{r + 16}', x, f'二 {r + 16}', .06 if i < 13 else .0005)
        zn = sum(x for d, o, x in m.zn if a <= d <= b and mine(o)); g = [0] * 6 if zero else [zn, q(m.R, '用气'), q(m.R, '用电'), q(m.R, '锌灰'), q(m.R, '锌渣'), q(m.R, '返镀')]; sh, sb = (0, 0) if zero else (q(m.C, 'sh'), q(m.C, 'sb'))
        for i, x in enumerate(g + [dv(g[0], cl), dv(g[1], cl), dv(g[2], cl), g[3] / g[0] if g[0] else 0, g[4] / g[0] if g[0] else 0, g[5] / cl if cl else 0, sb / sh - 1 if sh else 0]):
            c.eq(ws, f'{CL(2 + i)}{r + 32}', x, f'三 {r + 32}', .011 if i < 9 else .0002)
    for k in range(1, 13):
        month(6 + k, *w.month(k), k > w.mo)
    month(19, w.y0, w.end, False)
    # 客户分析
    ws = '客户分析'; a, b = w.span(S[ws, 'B3']); R = []; ar = w.party(1, w.end); past = lambda L, k, u, g=0: sum(z[k] for z in L if z['u'] == u and (z['day'] is None or z['day'] <= w.end) and (g == 0 or z['g'] == g)); own = [z for z in m.C if z['lx'] == '加工费']
    for n, u in enumerate(m.units + [None], 1):
        n = n if u else N_DW + 1; q = lambda L, k, f=lambda z: True: sum(z[k] for z in L if z['u'] == u and inn(z, a, b) and f(z)); jg = r2(q(m.C, 'jg')); v = [q(m.L, 'h'), q(m.C, 'du'), q(m.C, 'js', lambda z: z['lx'] in ('加工费', '包工包料')), jg, r2(q(m.C, 'hj') - jg), ar.get(u if u else '（单位没登记）', 0), past(m.L, 'j', u) - past(own, 'js', u), r2(past(m.L, 'h', u) - past(own, 'hz', u), 4)]; sh, sb = q(m.C, 'sh'), q(m.C, 'sb')
        if any(abs(x) > 1e-7 for x in v + [sh]):
            R.append((v[3] + v[4] + v[0] / 1e3 - n / 1e6, u, v, sh, sb))
    R.sort(key=lambda z: -z[0]); T_ = [sum(z[2][i] for z in R) for i in range(8)]; tot = T_[3] + T_[4]
    for k, (_, u, v, sh, sb) in enumerate([(0, '合计', T_, sum(z[3] for z in R), sum(z[4] for z in R))] + R):
        r = 5 + k; k and c.eq(ws, f'B{r}', u or '（没选客户、没登记的）'); X = v[:5] + [v[3] + v[4], (v[3] + v[4]) / tot if tot else 0, dv(v[3], v[1]), sb / sh - 1 if sh else 0] + v[5:]
        for i, x in enumerate(X):
            c.eq(ws, f'{CL(3 + i)}{r}', x, f'{u} {CL(3 + i)}', .0002 if i in (6, 8) else .06 if not k else .011)
    c.eq(ws, f'B{6 + len(R)}', '', '多出来的行')
    # 工件分析、来料结存
    ws = '工件分析'; a, b = w.span(S[ws, 'B3']); who = S[ws, 'E3']; ok = lambda z: who is None or z['u'] == who; R = []
    for g in m.gjs + [None]:
        q = lambda L, k, f: sum(z[k] for z in L if z['g'] == g and ok(z) and f(z)); bef, per = (lambda z: z['day'] is None or z['day'] < a), (lambda z: inn(z, a, b)); v = [q(m.L, 'j', bef) - q(own, 'js', bef), r2(q(m.L, 'h', bef) - q(own, 'hz', bef), 4), q(m.L, 'j', per), q(m.L, 'h', per), q(own, 'js', per), q(own, 'hz', per), q(m.C, 'du', per), q(m.C, 'jg', per), q(m.C, 'sh', per), q(m.C, 'sb', per)]
        if any(abs(x) > 1e-7 for x in v):
            R.append((g, v))
    for k, (g, v) in enumerate([('合计', [sum(z[1][i] for z in R) for i in range(10)])] + R):
        r = 6 + k; k and c.eq(ws, f'A{r}', g or '（没写、没登记的）'); X = v[:6] + [v[0] + v[2] - v[4], v[1] + v[3] - v[5], v[6], v[7], dv(v[7], v[6]), v[9] / v[8] - 1 if v[8] else 0]
        for i, x in enumerate(X):
            c.eq(ws, f'{CL(2 + i)}{r}', x, f'{g} {CL(2 + i)}', .0002 if i == 11 else .011)
    c.eq(ws, f'A{7 + len(R)}', '', '多出来的行')


def entry(c, m):
    for z in m.C:
        for k, v in (('单价', z['dj']), ('金额', z['je']), ('合计', z['hj']), ('锌率', z['lv'])):
            c.eq(CH, f'{C[CH][k]}{T0 + z["i"]}', v, k, .0002 if k == '锌率' else .011)
