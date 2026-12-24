"""另写一套算法（不看公式），从假资料直接算应收应付、资金、经营，跟工作簿里的数逐项比。
compare(取值函数, 资料, 年, 月)：取值函数 get(表, 行, 栏) 回传格子的值"""
import calendar
import datetime as dt
from collections import defaultdict
from decimal import ROUND_HALF_UP, Decimal

from lay_my import *

GDm = {c: g for c, _, g in CATS}
SXm = {c: s for c, s, _ in CATS}
r2 = lambda x: float(Decimal(repr(round(x, 8))).quantize(Decimal('0.01'), ROUND_HALF_UP))
D = dt.date


def model(dat, year=None, month=None):
    q0 = dat['启用']
    S = [dict(x, 行=i, 额=r2((x['总额'] if dat['模式'] == '总金额' else x['收款']) or 0)) for i, x in enumerate(dat['销售']) if x]
    I = []
    for i, x in enumerate(dat['入库']):
        if not x:                                             # 空白行
            continue
        af = (x.get('计价') or dict(TYPES)[x['类型']]) == '按方'
        a = round((x.get('宽') or 0) * (x.get('长') or 0) / 1e6 * (x.get('回') or 0), 6) if af else (x.get('回') or 0)
        je = r2(a * (x.get('单价') or 0))
        I.append(dict(x, 行=i, 算=je, 额=je if x.get('送额') is None else r2(x['送额'])))
    F = [dict(x, 行=i, 收=x.get('收入') or 0, 支=x.get('支出') or 0) for i, x in enumerate(dat['流水']) if x]
    last = max([x['日期'] for x in F] + [x['出货'] for x in S if x['出货']] + [x['日期'] for x in I if x['日期']] + [q0])
    year = year or last.year; month = month or (last.month if year == last.year else 12)
    m0 = D(year, month, 1); m1 = D(year, month, calendar.monthrange(year, month)[1])
    asof = min(m1, last) if last >= m0 else m1
    out = dict(年=year, 月=month, 截止=asof, 月初=m0, 月末=m1, S=S, I=I, F=F)

    def side(items, dkey, opening, pays, order_of, hold_unmatched):
        """一家一家算：先对单，再按先后冲"""
        P = defaultdict(lambda: dict(期=0.0, 单=[], 收=[]))
        for n, v in opening.items():
            P[n]['期'] = v
        for x in items:
            P[x['谁']]['单'].append(x)
        for x in pays:
            P[x['谁']]['收'].append(x)
        res = {}
        for n, p in P.items():
            groups = defaultdict(list)
            for x in p['单']:
                x['在内'] = x['日'] is not None and q0 <= x['日'] <= asof
                x['没出'] = x['日'] is None or x['日'] > asof
                x['欠'] = max(0.0, x['额']) if x['在内'] else 0.0
                if x[dkey]:
                    groups[x[dkey]].append(x)
            direct = defaultdict(float); free = hold = 0.0
            for y in p['收']:
                if not (q0 <= y['日期'] <= asof):
                    continue
                g = order_of(y, groups)
                if g is not None:
                    direct[g] += y['数']
                elif y.get('单号') and hold_unmatched(y):
                    hold += y['数']
                else:
                    free += y['数']
            if hold < 0:
                free += hold; hold = 0.0
            for g, amt in direct.items():
                amt = r2(amt)
                if amt <= 0:
                    free += amt; continue
                for x in groups[g]:
                    c = min(x['欠'], amt); x['欠'] = r2(x['欠'] - c); amt = r2(amt - c)
                if any(x['没出'] for x in groups[g]):
                    hold += amt
                else:
                    free += amt
            free += sum(-x['额'] for x in p['单'] if x['在内'] and x['额'] < 0)
            op = p['期']
            if op < 0:
                free += -op; op = 0.0
            free = r2(free)
            c = min(op, free) if free > 0 else 0.0
            op, free = r2(op - c), r2(free - c)
            for x in sorted((x for x in p['单'] if x['欠'] > 0), key=lambda x: (x['日'], x['行'])):
                if free <= 0:
                    break
                c = min(x['欠'], free); x['欠'] = r2(x['欠'] - c); free = r2(free - c)
            inn = [x for x in p['单'] if x['在内']]; pay = [y for y in p['收'] if q0 <= y['日期'] <= asof]
            ye = r2(p['期'] + sum(x['额'] for x in inn) - sum(y['数'] for y in pay))
            wz = r2(max(ye, op + sum(x['欠'] for x in inn)))
            ag = [0.0] * 4
            for x in inn:
                d = (asof - x['日']).days; ag[0 if d <= 30 else 1 if d <= 60 else 2 if d <= 90 else 3] += x['欠']
            y0 = D(year, 1, 1)
            res[n] = dict(期=r2(p['期']), 余=ye, 没=wz, 预=r2(wz - ye), 期剩=op, a1=r2(ag[0]), a2=r2(ag[1]), a3=r2(ag[2]), a4=r2(ag[3]), 出=r2(sum(x['额'] for x in inn)), 收=r2(sum(y['数'] for y in pay)),
                          出0=r2(sum(x['额'] for x in inn if x['日'] < m0)), 收0=r2(sum(y['数'] for y in pay if y['日期'] < m0)), 出年=r2(sum(x['额'] for x in inn if x['日'] >= y0)), 收年=r2(sum(y['数'] for y in pay if y['日期'] >= y0)))
        return res
    for x in S:
        x['谁'], x['日'], x['单'] = x['客户'], x['出货'], x['订单']
    for x in I:
        x['谁'], x['日'], x['单'] = x['供应商'], x['日期'], x.get('送货')

    def so(y, groups):
        k = y.get('单号')
        if not k:
            return None
        if k in groups:
            return k
        return next((x['订单'] for x in S if x['客户'] == y['谁'] and x['送货'] == k), None)
    out['客'] = side(S, '单', dat['客期'], [dict(y, 谁=y.get('客户'), 数=r2(y['收'] - y['支'])) for y in F if GDm[y['类别']] in ('应收', '订金') and y.get('客户')], so, lambda y: GDm[y['类别']] == '订金')
    out['供'] = side(I, '单', dat['供期'], [dict(y, 谁=y.get('供应商'), 数=r2(y['支'] - y['收'])) for y in F if GDm[y['类别']] == '应付' and y.get('供应商')], lambda y, g: y.get('单号') if y.get('单号') in g else None, lambda y: False)
    return out


class Cmp:
    def __init__(self):
        self.n, self.bad = 0, []

    def __call__(self, what, got, want, tol=0.006):
        self.n += 1
        g = 0 if got in (None, '') and isinstance(want, (int, float)) else got
        if isinstance(g, dt.time):                            # 日期格式的 0，openpyxl 读成 00:00
            g = 0
        if isinstance(g, dt.datetime):
            g = g.date()
        if isinstance(want, dt.date) and isinstance(g, (int, float)):
            g = D(1899, 12, 30) + dt.timedelta(int(g))
        ok = abs(g - want) <= tol if isinstance(want, (int, float)) and isinstance(g, (int, float)) else (g or '') == (want or '')
        if not ok:
            self.bad.append((what, got, want))


def compare(get, dat, year=None, month=None, stmt=None):
    M = model(dat, year, month); C = Cmp()
    y, m, asof, m0, m1 = M['年'], M['月'], M['截止'], M['月初'], M['月末']
    F, S, I = M['F'], M['S'], M['I']
    acc = {a: dat['账户'].get(a, 0) for a, _ in ACCOUNTS}
    en = {a: dat['户启用'].get(a, dat['启用']) for a in acc}
    C('截止日', get('_算', 9, 2), asof)
    # ---- 录入本认出来的 ----
    for i, x in ((x['行'], x) for x in S):
        C(f'销售日期 {i}', get(XS, 5 + i, 90), x['出货'] or 0); C(f'销售金额 {i}', get(XS, 5 + i, 91), x['额'])
    for i, x in ((x['行'], x) for x in I):
        C(f'入库金额 {i}', get(RK, 5 + i, 17), x['算']); C(f'入库应付 {i}', get(RK, 5 + i, 20), x['额'])
    run = dict(acc)
    for n, x in enumerate(F, 1):
        i = x['行']; run[x['账户']] = r2(run[x['账户']] + x['收'] - x['支']); C(f'流水余额 {i}', get(LS, 5 + i, 9), run[x['账户']]); C(f'流水序号 {i}', get(LS, 5 + i, 1), n)
    # ---- 应收、应付汇总 ----
    for side, sh, H in (('客', '应收汇总', dict(名=2, 月初=4, 本出=5, 本收=6, 余=7, 没=8, 预=9, a1=10, a2=11, a3=12, a4=13, 期剩=14, 出年=15, 收年=16)), ('供', '应付汇总', dict(名=2, 月初=3, 本出=4, 本收=5, 余=6, 没=7, 预=8, a1=9, a2=10, a3=11, a4=12, 期剩=13, 出年=14, 收年=15))):
        W = {n: v for n, v in M[side].items() if any(abs(v[k]) > .004 for k in ('期', '收', '出', '余'))}
        seen, prev = set(), 9e15
        for r in range(6, 6 + len(W) + 3):
            n = get(sh, r, H['名'])
            if not n:
                continue
            seen.add(n); v = W.get(n)
            if not v:
                C(f'{sh} 多了 {n}', n, None); continue
            want = dict(v, 月初=r2(v['期'] + v['出0'] - v['收0']), 本出=r2(v['出'] - v['出0']), 本收=r2(v['收'] - v['收0']), 期剩=r2(v['没'] - v['a1'] - v['a2'] - v['a3'] - v['a4']))
            for k, c in H.items():
                if k != '名':
                    C(f'{sh} {n} {k}', get(sh, r, c), want[k])
            C(f'{sh} 排序 {n}', int(v['余'] <= prev + .01), 1); prev = v['余']
        C(f'{sh} 家数', len(seen), len(W))
        for k, c in H.items():
            if k in ('余', '没', '预', 'a1', 'a4'):
                C(f'{sh} 合计 {k}', get(sh, 4, c), r2(sum(v[k] for v in W.values())))
    # ---- 明细（没收完的／没付完的） ----
    want = [(x['客户'], x['订单'], x['额'], x['欠'], (asof - x['日']).days) for x in S if x['在内'] and x['欠'] > .004]
    got = [tuple(get('应收明细', r, c) for c in (2, 3, 9, 11, 12)) for r in range(5, 5 + len(want) + 2)]
    for k, w in enumerate(want[:800]):
        for a, b in zip(got[k], w):
            C(f'应收明细 {k} {w[1]}', a, b)
    C('应收明细行数', sum(1 for g in got if g[0]), min(800, len(want))); C('应收明细合计', get('应收明细', 3, 11), r2(sum(w[3] for w in want)))
    G = {}
    for x in I:
        if x.get('送货'):
            G.setdefault((x['供应商'], x['送货']), []).append(x)
        else:
            G[(x['供应商'], x['行'])] = [x]
    want = [(k[0], k[1] if isinstance(k[1], str) else None, r2(sum(x['额'] for x in v if x['在内'])), r2(sum(x['欠'] for x in v))) for k, v in sorted(G.items(), key=lambda t: t[1][0]['行']) if sum(x['欠'] for x in v) > .004]
    got = [tuple(get('应付明细', r, c) for c in (2, 3, 8, 11)) for r in range(5, 5 + len(want) + 2)]
    for k, w in enumerate(want[:800]):
        for a, b in zip(got[k], w):
            C(f'应付明细 {k} {w[:2]}', a, b)
    C('应付明细行数', sum(1 for g in got if g[0]), min(800, len(want))); C('应付明细合计', get('应付明细', 3, 11), r2(sum(w[3] for w in want)))
    # ---- 资金：她原来的报表 ----
    nz = lambda x: SXm[x['类别']] != '内部转账'
    opn = lambda a, d: acc[a] if en[a] is None or en[a] <= d else 0
    s = lambda k, f: r2(sum(x[k] for x in F if f(x)))
    for i, a in enumerate(acc):
        r = 8 + i; o = r2(opn(a, m1) + s('收', lambda x: x['账户'] == a and x['日期'] < m0) - s('支', lambda x: x['账户'] == a and x['日期'] < m0)); C(f'日报期初 {a}', get('汇报表', r, 2), o)
        for d in range(1, m1.day + 1):
            for j, k in enumerate(('收', '支')):
                C(f'日报 {a} {d}{k}', get('汇报表', r, 1 + 2 * d + j), s(k, lambda x: x['账户'] == a and x['日期'] == D(y, m, d)))
        R3 = [o] + [s(k, lambda x: x['账户'] == a and m0 <= x['日期'] <= m1 and nz(x) == b) for b in (True, False) for k in ('收', '支')]
        R3.append(r2(R3[0] + R3[1] - R3[2] + R3[3] - R3[4]))
        for j, w in enumerate(R3):
            C(f'多帐户 {a} {j}', get('汇报表', 33 + i, 12 + j), w); C(f'月度账户 {a} {j}', get('月度汇报表', 22 + i, 2 + j), w)
        R2 = [r2(opn(a, asof) + s('收', lambda x: x['账户'] == a and x['日期'] < asof) - s('支', lambda x: x['账户'] == a and x['日期'] < asof))] + [s(k, lambda x: x['账户'] == a and x['日期'] == asof and nz(x) == b) for b in (True, False) for k in ('收', '支')]
        for j, w in enumerate(R2):
            C(f'货币日报 {a} {j}', get('汇报表', 33 + i, 3 + j), w)
    mm = lambda k: (lambda x: (x['日期'].year, x['日期'].month) == (y, k))
    end = lambda k: D(y, k, calendar.monthrange(y, k)[1])
    for k in range(1, 13):
        w = [s('收', lambda x: mm(k)(x) and nz(x)), s('支', lambda x: mm(k)(x) and nz(x))]; w += [r2(w[0] - w[1]), s('收', lambda x: mm(k)(x) and not nz(x)), s('支', lambda x: mm(k)(x) and not nz(x)), r2(sum(opn(a, end(k)) for a in acc) + s('收', lambda x: x['日期'] <= end(k)) - s('支', lambda x: x['日期'] <= end(k)))]
        for j, v in enumerate(w):
            C(f'月度 {k} {j}', get('月度汇报表', 4 + k, 2 + j), v)
        for i, (c, sx, _) in enumerate(CATS):
            v = r2(s('收', lambda x: mm(k)(x) and x['类别'] == c) - s('支', lambda x: mm(k)(x) and x['类别'] == c)); C(f'分类 {c} {k}', get('收支分类报表', 12 + i, 2 + k), -v if sx == '支出' else v)
        tops = {}
        for t0, n, kk, who in ((6, 41, '收', '客户'), (95, 40, '支', '供应商')):
            tot = 0
            for r in range(t0 + 1, t0 + 1 + n):
                nm = get('收支报表', r, 2)
                if nm:
                    v = s(kk, lambda x: mm(k)(x) and nz(x) and x.get(who) == nm); C(f'收支报表 {nm} {k}', get('收支报表', r, 2 + k), v); tot += v
            C(f'收支报表未列示 {who} {k}', get('收支报表', t0, 2 + k), r2((w[0] if kk == '收' else w[1]) - tot))
        if k <= m:
            sm = lambda xs: r2(sum(x['额'] for x in xs if x['在内'] and (x['日'].year, x['日'].month) == (y, k)))
            bz = dict(出=sm(S), 收=r2(sum(x['收'] - x['支'] for x in F if mm(k)(x) and x['日期'] >= dat['启用'] and x['日期'] <= asof and GDm[x['类别']] in ('应收', '订金') and x.get('客户'))), 入=sm(I), 付=r2(sum(x['支'] - x['收'] for x in F if mm(k)(x) and x['日期'] >= dat['启用'] and x['日期'] <= asof and GDm[x['类别']] == '应付' and x.get('供应商'))),
                      费=r2(sum(x['支'] - x['收'] for x in F if mm(k)(x) and x['日期'] <= asof and GDm[x['类别']] == '费用')), 其=r2(sum(x['收'] - x['支'] for x in F if mm(k)(x) and x['日期'] <= asof and GDm[x['类别']] == '其他收入')), 资=w[5])
            bz['粗'] = r2(bz['出'] + bz['其'] - bz['入'] - bz['费'])
            lab_ = {'出货（应收增加）': '出', '收客户款（扣掉退款）': '收', '入库合计（应付增加）': '入', '付供应商款（扣掉退回）': '付', '费用（类别「归到」＝费用）': '费', '其他收入': '其', '粗算结余＝出货＋其他收入－入库－费用': '粗', '月末资金总额': '资'}
            hit = 0
            for r in range(5, 40):
                t = get('经营汇总', r, 1)
                if t in lab_:
                    C(f'经营 {t} {k}', get('经营汇总', r, 1 + k), bz[lab_[t]]); hit += 1
                elif isinstance(t, str) and t.startswith('入库 · '):
                    C(f'经营 {t} {k}', get('经营汇总', r, 1 + k), sm([x for x in I if x['类型'] == t[5:]])); hit += 1
            C('经营行数', hit, 16)
    # ---- 账户明细（第一个账户、全部） ----
    a0 = ACCOUNTS[0][0]; bal = acc[a0]
    for k, x in enumerate([x for x in F if x['账户'] == a0][:600]):
        bal = r2(bal + x['收'] - x['支']); C(f'账户明细 {k}', get('账户明细', 5 + k, 8), bal)
    # ---- 对账单 ----
    if stmt:
        side, n = stmt
        q0 = dat['启用']
        if side == '客户':
            L_ = [(x['出货'], 1, x['行'], x['额']) for x in S if x['客户'] == n and x['出货'] and q0 <= x['出货'] <= asof] + [(x['日期'], 2, x['行'], -(x['收'] - x['支'])) for x in F if x.get('客户') == n and GDm[x['类别']] in ('应收', '订金') and q0 <= x['日期'] <= asof]; bal = dat['客期'].get(n, 0)
        else:
            L_ = [(x['日期'], 1, x['行'], x['额']) for x in I if x['供应商'] == n and x['日期'] and q0 <= x['日期'] <= asof] + [(x['日期'], 2, x['行'], -(x['支'] - x['收'])) for x in F if x.get('供应商') == n and GDm[x['类别']] == '应付' and q0 <= x['日期'] <= asof]; bal = dat['供期'].get(n, 0)
        C('对账单期初', get('对账单', 6, 10), bal)
        for k, (d, _, _, v) in enumerate(sorted(L_)):
            bal = r2(bal + v); C(f'对账单 {k} 日期', get('对账单', 7 + k, 2), d); C(f'对账单 {k} 余额', get('对账单', 7 + k, 10), bal)
        C('对账单＝汇总', bal, M['客' if side == '客户' else '供'][n]['余']); C('对账单行数', get('对账单', 7 + len(L_), 1) or 0, 0)
    # ---- 首页检查 ----
    for r in range(22, 28):
        over = r2(sum(v['没'] - v['期剩'] for v in M['客'].values()) - sum(x['欠'] for x in S))          # 退的比收的多，明细里没有对应的单
        C(f'首页检查 {get("首页", r, 2)}', get('首页', r, 5), '△看一下' if r == 27 and abs(over) > .004 else '通过')
    C('首页没收', get('首页', 11, 3), r2(sum(v['没'] for v in M['客'].values()))); C('首页没付', get('首页', 14, 3), r2(sum(v['没'] for v in M['供'].values()))); C('首页资金', get('首页', 8, 3), r2(sum(opn(a, asof) for a in acc) + s('收', lambda x: x['日期'] <= asof) - s('支', lambda x: x['日期'] <= asof)))
    return C
