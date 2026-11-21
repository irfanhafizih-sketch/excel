"""test92.py <xlsx skill 的 recalc.py> <暂存资料夹> [--reuse] [--views 1,3]

A092 资金日报表的假资料测试：她的檔 → rev92.apply → 写进 tdata92 的假资料（一整年、44 个账户、跨好几块、有乱序和各种填错的），
每一种看法（报表选的公司、①的日期、②那天、③那个月、月度汇报表二的月份、任意时间段）用 LibreOffice 算一次，
每张报表每一格、数据录入的自动列跟 Python 逐笔加总的比（不照公式的写法），再看【核对表】勾稽全过、该有的待办都有。
A092_SMALL=1 用小容量（3000 行、500 行一块），跑得快。"""
import datetime as dt
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

import rev92
import tdata92
from layout92 import *
from unhide import unhide

SRC = os.path.join(HERE, '..', '原版', '2026-11-21', '资金日报表混合录入版（集团多公司）-2026.11.14(2).xlsx')
SELS = [('汇报表', 'K3'), ('月度汇报表', 'B3'), ('收支分类报表', 'B3'), ('收支报表', 'B3'), ('任意时间段收支报表', 'J3')]
D = dt.datetime
VIEWS = [
    dict(name='全部公司', co=ALL, r1=(D(2026, 3, 20), D(2026, 4, 19)), r2=D(2026, 4, 15), r3=D(2026, 5, 10), m2=D(2026, 7, 1),
         sd=(D(2026, 2, 15), D(2026, 9, 30)), bp=(None, None)),
    dict(name='甲公司', co='甲公司', r1=(D(2026, 12, 1), D(2026, 12, 31)), r2=D(2026, 1, 1), r3=D(2026, 1, 1), m2=D(2026, 12, 15),
         sd=(D(2026, 1, 1), D(2026, 12, 31)), bp=(D(2026, 3, 1), D(2026, 6, 30))),
    dict(name='乙公司', co='乙公司', r1=(D(2026, 6, 1), D(2026, 6, 30)), r2=D(2026, 6, 30), r3=D(2026, 6, 1), m2=D(2026, 2, 1),
         sd=(D(2026, 6, 1), D(2026, 6, 30)), bp=(D(2025, 11, 1), D(2025, 12, 31))),
    dict(name='丁公司', co='丁公司', r1=(D(2026, 3, 20), D(2026, 4, 19)), r2=D(2026, 5, 8), r3=D(2026, 5, 1), m2=D(2026, 5, 1),
         sd=(D(2025, 12, 1), D(2026, 3, 31)), bp=(D(2026, 1, 1), D(2026, 1, 31))),
    dict(name='不在清单的公司', co='戊公司', r1=(D(2026, 1, 1), D(2026, 1, 31)), r2=D(2026, 1, 5), r3=D(2026, 1, 1), m2=D(2026, 1, 1),
         sd=(D(2026, 1, 1), D(2026, 1, 31)), bp=(D(2026, 11, 15), D(2027, 2, 28))),
]


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def ser(v):
    if isinstance(v, dt.datetime):
        return int(to_excel(v))
    return None


def eom(d):
    n = D(d.year + (d.month == 12), d.month % 12 + 1, 1)
    return n - dt.timedelta(days=1)


def col(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def money(v):
    return f'{v:,.2f}'


class Model:
    """从假资料按意思逐笔算（跟公式不同的写法）"""

    def __init__(self, data):
        self.D = data
        self.year = data['year']
        self.cos = data['cos']
        self.acc = data['accs'] + [(None, None, None, None, None)] * (N_ACC - len(data['accs']))
        self.cat = data['cats'] + [(None, None)] * (N_CAT - len(data['cats']))
        self.cust = data['custs'] + [None] * (200 - len(data['custs']))
        self.supp = data['supps'] + [None] * (200 - len(data['supps']))
        self.prop = {}
        for c, p in self.cat:
            if c and c not in self.prop:
                self.prop[c] = p
        self.rows = []                    # 每一笔（没选账户、但填了金额的也在里面：公司序 0，全部公司的收支算它，按账户的不算）
        for i, x in enumerate(data['rows']):
            if x is None:
                continue
            y = dict(x, r=R1 + i)
            y['ds'] = ser(y['d'])
            y['m'] = y['d'].year * 100 + y['d'].month if isinstance(y['d'], dt.datetime) else None
            y['prop'] = self.prop.get(y['cat'], '') if y['cat'] else ''
            y['u'] = self.acc_u(y['acc']) if y['acc'] else 0
            y['k'] = self.acc_k(y['acc']) if y['acc'] else 0
            y['ok'] = self.acc_k(y['opp']) if y['opp'] else 0
            y['x'] = 1 if (y['prop'] == '内部转账' and y['k'] > 0 and y['ok'] > 0 and y['k'] != y['ok']) else 0
            self.rows.append(y)
        self.blank_acc = []

    def co_k(self, name):
        if name in (None, ''):
            return 0
        for i, c in enumerate(self.cos):
            if c == name:
                return i + 1
        return 0

    def acc_u(self, acc):
        for i, (n, c, t, o, s) in enumerate(self.acc):
            if n == acc and n:
                return i + 1
        return 0

    def acc_k(self, acc):
        u = self.acc_u(acc)
        return self.co_k(self.acc[u - 1][1]) if u else 0

    def sel_k(self, sel):
        if sel in (None, '', ALL):
            return 0
        k = self.co_k(sel)
        return k if k else -1

    @staticmethod
    def hit(x, k):
        return k == 0 or (k > 0 and x['k'] == k)

    def accounts(self, k):
        return [n for n, c, t, o, s in self.acc if n and (k == 0 or (k > 0 and self.acc_k(n) == k))]

    def opening(self, acc, upto):
        for n, c, t, o, s in self.acc:
            if n == acc:
                return num(o) if (s in (None, '') or ser(s) <= upto) else 0
        return 0

    def flows(self, pred, field, extra=()):
        return sum(num(x[field]) for x in list(self.rows) + list(extra) if pred(x))

    def bal_before(self, a, day):
        """账户 a 在 day 那天以前（不含）的余额：期初（启用日期 ≤ day 或空着）＋有日期的流水"""
        f = lambda x: x['acc'] == a and x['ds'] is not None and x['ds'] < day
        return self.opening(a, day) + self.flows(f, 'inc') - self.flows(f, 'out')


def expect(M, v):
    E = {}
    k = M.sel_k(v['co'])
    acc = M.accounts(k)
    lst = acc + [''] * (N_ACC - len(acc))
    # ---- 汇报表 ①②③
    b3, e3 = (ser(x) for x in v['r1'])
    days = int(e3 - b3 + 1)
    d2 = ser(v['r2'])
    m3 = D(v['r3'].year, v['r3'].month, 1)
    lo3, hi3 = ser(m3), ser(eom(m3))
    a1, t1, d1, t2 = 8, 8 + N_ACC, 113, 113 + N_ACC
    for i, a in enumerate(lst):
        r, r2 = a1 + i, d1 + i
        E[('汇报表', f'A{r}')] = a
        E[('汇报表', f'B{r2}')] = a
        E[('汇报表', f'K{r2}')] = a
        if not a:
            continue
        op = M.bal_before(a, b3)
        E[('汇报表', f'B{r}')] = round(op, 2)
        si = so = 0
        for j in range(31):
            if j < days:
                dd = b3 + j
                vi = round(M.flows(lambda x: x['acc'] == a and x['ds'] == dd, 'inc'), 2)
                vo = round(M.flows(lambda x: x['acc'] == a and x['ds'] == dd, 'out'), 2)
                si += vi
                so += vo
                E[('汇报表', f'{col(3 + 2 * j)}{r}')] = vi
                E[('汇报表', f'{col(4 + 2 * j)}{r}')] = vo
            else:
                E[('汇报表', f'{col(3 + 2 * j)}{r}')] = ''
        E[('汇报表', f'BM{r}')] = round(si, 2)
        E[('汇报表', f'BN{r}')] = round(so, 2)
        E[('汇报表', f'BO{r}')] = round(op + si - so, 2)
        c = M.bal_before(a, d2)
        f = lambda x, n: x['acc'] == a and x['ds'] == d2 and ((x['prop'] == '内部转账') == n)
        vals = (c, M.flows(lambda x: f(x, False), 'inc'), M.flows(lambda x: f(x, False), 'out'),
                M.flows(lambda x: f(x, True), 'inc'), M.flows(lambda x: f(x, True), 'out'))
        for cc, val in zip('CDEFGH', vals + (vals[0] + vals[1] - vals[2] + vals[3] - vals[4],)):
            E[('汇报表', f'{cc}{r2}')] = round(val, 2)
        l_ = M.bal_before(a, lo3)
        g = lambda x, n: x['acc'] == a and x['ds'] is not None and lo3 <= x['ds'] <= hi3 and ((x['prop'] == '内部转账') == n)
        vals = (l_, M.flows(lambda x: g(x, False), 'inc'), M.flows(lambda x: g(x, False), 'out'),
                M.flows(lambda x: g(x, True), 'inc'), M.flows(lambda x: g(x, True), 'out'))
        for cc, val in zip('LMNOPQ', vals + (vals[0] + vals[1] - vals[2] + vals[3] - vals[4],)):
            E[('汇报表', f'{cc}{r2}')] = round(val, 2)
    for cc in ['B', 'BM', 'BN', 'BO']:
        E[('汇报表', f'{cc}{t1}')] = round(sum(num(E.get(('汇报表', f'{cc}{r}'), 0)) for r in range(a1, t1)), 2)
    E[('汇报表', 'B5')], E[('汇报表', 'D5')] = E[('汇报表', f'B{t1}')], E[('汇报表', f'BM{t1}')]
    E[('汇报表', 'F5')], E[('汇报表', 'H5')] = E[('汇报表', f'BN{t1}')], E[('汇报表', f'BO{t1}')]
    for cc in 'CDEFGHLMNOPQ':
        E[('汇报表', f'{cc}{t2}')] = round(sum(num(E.get(('汇报表', f'{cc}{r}'), 0)) for r in range(d1, t2)), 2)
    # ---- 月度汇报表
    yr = M.year
    for m in range(1, 13):
        r = 5 + m
        mm = yr * 100 + m
        fm = lambda x, mm=mm: M.hit(x, k) and x['m'] == mm
        inc = M.flows(lambda x: fm(x) and x['prop'] != '内部转账', 'inc')
        out = M.flows(lambda x: fm(x) and x['prop'] != '内部转账', 'out')
        ti = M.flows(lambda x: fm(x) and x['prop'] == '内部转账', 'inc')
        to = M.flows(lambda x: fm(x) and x['prop'] == '内部转账', 'out')
        xn = M.flows(lambda x: fm(x) and x['x'] == 1, 'inc') - M.flows(lambda x: fm(x) and x['x'] == 1, 'out')
        e_ = ser(eom(D(yr, m, 1)))
        if k == -1:
            gg = 0
        else:
            gg = sum(num(o) for (n, c, t, o, s) in M.acc
                     if (k == 0 or (n and M.acc_k(n) == k)) and (s in (None, '') or ser(s) <= e_)) \
                + M.flows(lambda x: M.hit(x, k) and x['ds'] is not None and x['ds'] <= e_, 'inc') \
                - M.flows(lambda x: M.hit(x, k) and x['ds'] is not None and x['ds'] <= e_, 'out')
        if k == -1:
            inc = out = ti = to = xn = 0
        for cc, val in zip('BCDEFGI', (inc, out, inc - out, ti, to, gg, xn)):
            E[('月度汇报表', f'{cc}{r}')] = round(val, 2)
        if k <= 0:
            h = '' if round(ti - to, 2) == 0 else f'※内部转入比转出多 {money(ti - to)}，有一头没录'
        elif round(ti - to - xn, 2) != 0:
            h = f'※本公司账户之间互转差 {money(ti - to - xn)}，有一头没录'
        elif round(xn, 2) == 0:
            h = ''
        else:
            h = '跟其他公司：' + ('净转入 ' if xn > 0 else '净转出 ') + money(abs(xn))
        E[('月度汇报表', f'H{r}')] = h
    for cc in 'BCDEF':
        E[('月度汇报表', f'{cc}18')] = round(sum(E[('月度汇报表', f'{cc}{r}')] for r in range(6, 18)), 2)
    m2 = D(v['m2'].year, v['m2'].month, 1)
    lo, hi = ser(m2), ser(eom(m2))
    vals2 = {}
    for i, a in enumerate(lst):
        r = 23 + i
        E[('月度汇报表', f'A{r}')] = a
        if not a:
            continue
        g = lambda x, n: x['acc'] == a and x['ds'] is not None and lo <= x['ds'] <= hi and ((x['prop'] == '内部转账') == n)
        b_ = M.bal_before(a, lo)
        vv = (b_, M.flows(lambda x: g(x, False), 'inc'), M.flows(lambda x: g(x, False), 'out'),
              M.flows(lambda x: g(x, True), 'inc'), M.flows(lambda x: g(x, True), 'out'))
        g_ = round(vv[0] + vv[1] - vv[2] + vv[3] - vv[4], 2)
        for cc, val in zip('BCDEFG', vv + (g_,)):
            E[('月度汇报表', f'{cc}{r}')] = round(val, 2)
        vals2[r] = g_
    t = 23 + N_ACC
    for cc in 'BCDEFG':
        E[('月度汇报表', f'{cc}{t}')] = round(sum(num(E.get(('月度汇报表', f'{cc}{r}'), 0)) for r in range(23, t)), 2)
    gs = round(sum(vals2.values()), 2)
    for r, g_ in vals2.items():
        E[('月度汇报表', f'H{r}')] = g_ / gs if gs else ''
    # ---- 收支分类报表
    for i, (c, p) in enumerate(M.cat):
        r = 12 + i
        E[('收支分类报表', f'A{r}')] = c or ''
        if not c:
            continue
        tot = 0
        for m in range(1, 13):
            mm = yr * 100 + m
            val = M.flows(lambda x: M.hit(x, k) and x['cat'] == c and x['m'] == mm, 'inc') \
                - M.flows(lambda x: M.hit(x, k) and x['cat'] == c and x['m'] == mm, 'out')
            val = 0 if k == -1 else round((-1 if p == '支出' else 1) * val, 2)
            E[('收支分类报表', f'{col(2 + m)}{r}')] = val
            tot += val
        E[('收支分类报表', f'O{r}')] = round(tot, 2)
    for m in range(1, 13):
        L = col(2 + m)
        for rr, pp in ((5, '收入'), (6, '支出'), (7, '内部转账')):
            E[('收支分类报表', f'{L}{rr}')] = round(sum(E.get(('收支分类报表', f'{L}{12 + i}'), 0)
                                                    for i, (c, p) in enumerate(M.cat) if c and p == pp), 2)
        E[('收支分类报表', f'{L}8')] = round(E[('收支分类报表', f'{L}5')] - E[('收支分类报表', f'{L}6')], 2)
    # ---- 收支报表
    exp_cats = [c for c, p in M.cat if c and p == '支出']
    blocks = [(8, M.cust[:41], 'cust', 'inc', 5, 7), (53, exp_cats[:40], 'cat', 'out', 50, 52),
              (97, M.supp[:40], 'supp', 'out', 94, 96)]
    for m in range(1, 13):
        L = col(2 + m)
        mm = yr * 100 + m
        f0 = lambda x: k != -1 and M.hit(x, k) and x['m'] == mm and x['prop'] != '内部转账'
        tin, tout = round(M.flows(f0, 'inc'), 2), round(M.flows(f0, 'out'), 2)
        E[('收支报表', f'{L}5')], E[('收支报表', f'{L}50')], E[('收支报表', f'{L}94')] = tin, tout, tout
        E[('收支报表', f'{L}4')] = round(tin - tout, 2)
        for r0, names, fld, io, rt, ru in blocks:
            s = 0
            for i in range(41 if r0 == 8 else 40):
                nm = names[i] if i < len(names) else None
                E[('收支报表', f'B{r0 + i}')] = nm or ''
                if not nm:
                    continue
                val = round(M.flows(lambda x: f0(x) and x[fld] == nm, io), 2)
                E[('收支报表', f'{L}{r0 + i}')] = val
                s += val
            E[('收支报表', f'{L}{ru}')] = round(E[('收支报表', f'{L}{rt}')] - s, 2)
    # ---- 任意时间段
    lo, hi = (ser(x) for x in v['sd'])
    inr = lambda x: k != -1 and M.hit(x, k) and x['ds'] is not None and lo <= x['ds'] <= hi
    d3 = round(M.flows(lambda x: inr(x) and x['prop'] != '内部转账', 'inc'), 2)
    f3 = round(M.flows(lambda x: inr(x) and x['prop'] != '内部转账', 'out'), 2)
    E[('任意时间段收支报表', 'D3')], E[('任意时间段收支报表', 'F3')] = d3, f3
    E[('任意时间段收支报表', 'H3')] = round(d3 - f3, 2)
    E[('任意时间段收支报表', 'D4')] = round(M.flows(lambda x: inr(x) and x['prop'] == '内部转账', 'inc')
                                       - M.flows(lambda x: inr(x) and x['prop'] == '内部转账', 'out'), 2)
    cnt = sum(1 for x in M.rows if inr(x))
    E[('任意时间段收支报表', 'F4')] = f'共 {int(hi - lo + 1)} 天，{cnt} 笔'
    for cc, names, fld, io, tot in (('C', M.cust[:41], 'cust', 'inc', d3), ('G', exp_cats[:41], 'cat', 'out', f3),
                                    ('K', M.supp[:41], 'supp', 'out', f3)):
        s = 0
        for i in range(41):
            nm = names[i] if i < len(names) else None
            if not nm:
                continue
            val = round(M.flows(lambda x: inr(x) and x[fld] == nm and x['prop'] != '内部转账', io), 2)
            E[('任意时间段收支报表', f'{cc}{8 + i}')] = val
            s += val
        E[('任意时间段收支报表', f'{cc}7')] = round(tot - s, 2)
    return E, k


def company_block(M):
    """【基础资料】二、公司清单（只算有日期的流水）"""
    E = {}
    dated = lambda x: x['ds'] is not None
    for i, c in enumerate(M.cos):
        r = CO1 + i
        kk = i + 1
        accs = [n for n, cc, t, o, s in M.acc if n and M.acc_k(n) == kk]
        op = sum(num(o) for n, cc, t, o, s in M.acc if n and M.acc_k(n) == kk)
        f = lambda x: x['k'] == kk and dated(x)
        vals = (len(accs), op, M.flows(lambda x: f(x) and x['prop'] != '内部转账', 'inc'),
                M.flows(lambda x: f(x) and x['prop'] != '内部转账', 'out'), M.flows(lambda x: f(x) and x['prop'] == '内部转账', 'inc'),
                M.flows(lambda x: f(x) and x['prop'] == '内部转账', 'out'))
        for cc, val in zip('KLMNOP', vals):
            E[('基础资料', f'{cc}{r}')] = round(val, 2)
        E[('基础资料', f'Q{r}')] = round(vals[1] + vals[2] - vals[3] + vals[4] - vals[5], 2)
    rn, rt = CO2 + 1, CO2 + 2
    f = lambda x: x['k'] == 0 and dated(x)
    ex = M.blank_acc
    E[('基础资料', f'K{rn}')] = sum(1 for n, cc, t, o, s in M.acc if n and M.acc_k(n) == 0)
    E[('基础资料', f'L{rn}')] = round(sum(num(o) for n, cc, t, o, s in M.acc if not n or M.acc_k(n) == 0), 2)
    E[('基础资料', f'M{rn}')] = round(M.flows(lambda x: f(x) and x['prop'] != '内部转账', 'inc', ex), 2)
    E[('基础资料', f'N{rn}')] = round(M.flows(lambda x: f(x) and x['prop'] != '内部转账', 'out', ex), 2)
    E[('基础资料', f'O{rn}')] = round(M.flows(lambda x: f(x) and x['prop'] == '内部转账', 'inc', ex), 2)
    E[('基础资料', f'P{rn}')] = round(M.flows(lambda x: f(x) and x['prop'] == '内部转账', 'out', ex), 2)
    E[('基础资料', f'L{rt}')] = round(sum(num(o) for n, cc, t, o, s in M.acc), 2)
    E[('基础资料', f'M{rt}')] = round(M.flows(lambda x: dated(x) and x['prop'] != '内部转账', 'inc', ex), 2)
    E[('基础资料', f'N{rt}')] = round(M.flows(lambda x: dated(x) and x['prop'] != '内部转账', 'out', ex), 2)
    E[('基础资料', f'O{rt}')] = round(M.flows(lambda x: dated(x) and x['prop'] == '内部转账', 'inc', ex), 2)
    E[('基础资料', f'P{rt}')] = round(M.flows(lambda x: dated(x) and x['prop'] == '内部转账', 'out', ex), 2)
    E[('基础资料', f'R{rt}')] = '✓ 各公司加起来＝合计'
    return E


def entry_cols(M):
    """数据录入的自动列：序号、公司、账户余额（同一账户接着上一行，不看日期）、月份、类别属性"""
    E = {}
    bal = {}
    n = 0
    for x in M.rows:
        r = x['r']
        if not x['acc']:
            continue
        n += 1
        E[('数据录入', f'A{r}')] = n
        if x['u'] == 0:
            E[('数据录入', f'C{r}')] = ''
            E[('数据录入', f'I{r}')] = ''
        else:
            co = M.acc[x['u'] - 1][1]
            E[('数据录入', f'C{r}')] = co or ''
            b = bal.get(x['acc'], num(M.acc[x['u'] - 1][3]))
            b = round(b + num(x['inc']) - num(x['out']), 2)
            bal[x['acc']] = b
            E[('数据录入', f'I{r}')] = b
        E[('数据录入', f'L{r}')] = x['m'] if x['m'] else ''
        E[('数据录入', f'M{r}')] = M.prop.get(x['cat'], '') if x['cat'] else ''
    return E


def bill_expect(data, v, year):
    """票据台帐每一行的自动列、票据汇总 ①②③"""
    import bills92
    E = {}
    today = ser(D.today().replace(hour=0, minute=0, second=0, microsecond=0))
    cos = data['bill_cos'] + [None] * (bills92.N_BCO - len(data['bill_cos']))
    s0 = ser(v['bp'][0]) if v['bp'][0] else ser(D(year, 1, 1))
    e0 = ser(v['bp'][1]) if v['bp'][1] else ser(D(year, 12, 31))
    rows = []
    for i, b in enumerate(data['bills']):
        r = bills92.B1 + i
        V = cos.index(b['co']) + 1 if b['co'] in cos else 0
        W = 1 if b['dir'] == '收到' else 2 if b['dir'] == '开出' else 0
        X = ser(b['d'])
        Y = bills92.GO.index(b['go']) + 1 if b['go'] in bills92.GO else 0
        Z = bills92.NEVER if Y == 0 else (ser(b['gd']) if b['gd'] else bills92.NEVER)
        AA = ser(b['due']) if b['due'] else None
        amt, fee = num(b['amt']), num(b['fee'])
        rows.append(dict(r=r, V=V, W=W, X=X, Y=Y, Z=Z, AA=AA, amt=amt, fee=fee, b=b))
        E[(bills92.PJ, f'Q{r}')] = round(amt - fee, 2) if Y in (2, 3) and amt > 0 else ''
        if W == 1:
            st = ('在手·已到期（该托收了）' if AA is not None and AA < today else '在手') if Y == 0 else \
                {1: '已背书转让', 2: '已贴现', 3: '已托收', 5: '已退回'}.get(Y, '？')
        elif W == 2:
            st = ('已到期（兑付了就填去向）' if AA is not None and AA < today else '未到期') if Y == 0 else \
                {4: '已兑付', 5: '已退回'}.get(Y, '？')
        else:
            st = ''
        E[(bills92.PJ, f'S{r}')] = st
        E[(bills92.PJ, f'T{r}')] = AA - today if (Y == 0 and AA is not None) else ''
        nos = [x['no'] for x in data['bills'][:i + 1]]
        chk = [(not b['co'], '※没选公司'), (V == 0, '※公司不在【基础资料】八、票据公司'), (W == 0, '※「收到/开出」要选一个'),
               (X is None, '※收票/开票日期没填，或者不是日期'), (not b['no'], '※票据号码没填'),
               (nos.count(b['no']) > 1, '※票据号码跟上面重复了'), (amt <= 0, '※票面金额没填'),
               (AA is None, '※到期日没填，或者不是日期'), (AA is not None and X is not None and AA < X, '※到期日早于收票/开票日期'),
               (bool(b['go']) and Y == 0, '※去向只能选：背书转让、贴现、托收、到期兑付、退回'),
               (W == 1 and Y == 4, '※收到的票到期收款请选「托收」'), (W == 2 and 1 <= Y <= 3, '※开出的票只能选「到期兑付」或「退回」'),
               (Y > 0 and not b['gd'], '△选了去向，去向日期要填（没填就当还在手上）'),
               (Y > 0 and b['gd'] is not None and X is not None and ser(b['gd']) < X, '※去向日期早于收票/开票日期'),
               (Y == 2 and fee == 0, '△贴现了，贴现息没填')]
        E[(bills92.PJ, f'U{r}')] = next((m for c, m in chk if c), '')
    ok = lambda x: x['X'] is not None
    ph = bills92.PH
    tot = {}
    for i in range(bills92.N_BCO):
        r = 7 + i
        E[(ph, f'B{r}')] = cos[i] or ''
        if not cos[i]:
            continue
        mine = [x for x in rows if x['V'] == i + 1 and ok(x)]
        g1 = [x for x in mine if x['W'] == 1]
        g2 = [x for x in mine if x['W'] == 2]
        cnt = lambda rr, f: sum(1 for x in rr if f(x))
        sm = lambda rr, f, k='amt': round(sum(x[k] for x in rr if f(x)), 2)
        vals = dict(
            C=cnt(g1, lambda x: x['X'] < s0 and x['Z'] >= s0), D=sm(g1, lambda x: x['X'] < s0 and x['Z'] >= s0),
            E=cnt(g1, lambda x: s0 <= x['X'] <= e0), F=sm(g1, lambda x: s0 <= x['X'] <= e0),
            G=sm(g1, lambda x: x['Y'] == 1 and s0 <= x['Z'] <= e0), H=sm(g1, lambda x: x['Y'] == 2 and s0 <= x['Z'] <= e0),
            I=sm(g1, lambda x: x['Y'] == 2 and s0 <= x['Z'] <= e0, 'fee'), J=sm(g1, lambda x: x['Y'] == 3 and s0 <= x['Z'] <= e0),
            K=sm(g1, lambda x: x['Y'] == 5 and s0 <= x['Z'] <= e0),
            L=cnt(g1, lambda x: x['X'] <= e0 and x['Z'] > e0), M=sm(g1, lambda x: x['X'] <= e0 and x['Z'] > e0),
            O=sm(g2, lambda x: x['X'] < s0 and x['Z'] >= s0), P=sm(g2, lambda x: s0 <= x['X'] <= e0),
            Q=sm(g2, lambda x: s0 <= x['Z'] <= e0), R=sm(g2, lambda x: x['X'] <= e0 and x['Z'] > e0))
        for c, x in vals.items():
            E[(ph, f'{c}{r}')] = x
            tot[c] = tot.get(c, 0) + x
        good = round(vals['D'] + vals['F'] - vals['G'] - vals['H'] - vals['J'] - vals['K'] - vals['M'], 2) == 0 and \
            round(vals['O'] + vals['P'] - vals['Q'] - vals['R'], 2) == 0
        E[(ph, f'N{r}')] = '✓' if good else '※期初＋增加−减少≠期末（台帐里有日期不对的票）'
    t = 7 + bills92.N_BCO
    for c, x in tot.items():
        E[(ph, f'{c}{t}')] = round(x, 2)
    keys = sorted(((x['AA'] or 0) * 10000 + x['r'], x) for x in rows
                  if x['b']['no'] and x['V'] > 0 and x['W'] > 0 and ok(x) and x['X'] <= e0 and x['Z'] > e0)
    d1 = t + 5
    for j in range(200):
        r = d1 + j
        if j >= len(keys):
            E[(ph, f'A{r}')] = ''
            E[(ph, f'D{r}')] = ''
            continue
        x = keys[j][1]
        b = x['b']
        E[(ph, f'A{r}')] = j + 1
        E[(ph, f'B{r}')] = b['co']
        E[(ph, f'C{r}')] = b['dir']
        E[(ph, f'D{r}')] = b['no']
        E[(ph, f'J{r}')] = x['amt']
        kk = x['AA'] - e0 if x['AA'] is not None else ''
        E[(ph, f'K{r}')] = kk
        E[(ph, f'L{r}')] = '' if kk == '' else ('已过到期日' if kk < 0 else '7 天内到期' if kk <= 7 else '30 天内到期' if kk <= 30 else '')
    r3 = d1 + 200 + 2
    for m in range(1, 13):
        r = r3 + 1 + m
        ms, me = ser(D(year, m, 1)), ser(eom(D(year, m, 1)))
        g1 = [x for x in rows if x['W'] == 1 and x['V'] > 0 and ok(x)]
        g2 = [x for x in rows if x['W'] == 2 and x['V'] > 0 and ok(x)]
        sm = lambda rr, f: round(sum(x['amt'] for x in rr if f(x)), 2)
        E[(ph, f'B{r}')] = sm(g1, lambda x: ms <= x['X'] <= me)
        for c, code in (('C', 1), ('D', 2), ('E', 3), ('F', 5)):
            E[(ph, f'{c}{r}')] = sm(g1, lambda x, code=code: x['Y'] == code and ms <= x['Z'] <= me)
        E[(ph, f'G{r}')] = sm(g1, lambda x: x['X'] <= me and x['Z'] > me)
        E[(ph, f'H{r}')] = sm(g2, lambda x: ms <= x['X'] <= me)
        E[(ph, f'I{r}')] = sm(g2, lambda x: ms <= x['Z'] <= me)
        E[(ph, f'J{r}')] = sm(g2, lambda x: x['X'] <= me and x['Z'] > me)
    return E


def compare(R, E, tag):
    bad = []
    for (sh, a), want in E.items():
        got = R[sh][a].value
        if isinstance(want, (int, float)) and not isinstance(want, bool):
            ok = isinstance(got, (int, float)) and not isinstance(got, bool) and abs(got - want) < 0.005 \
                or (want == 0 and got in (None, ''))
        else:
            ok = (got if got is not None else '') == want
        if not ok:
            bad.append(f'{sh}!{a}: 应该 {want!r}，算出 {got!r}')
    print(f'[{tag}] 比了 {len(E)} 格，不一样 {len(bad)}', flush=True)
    for b in bad[:25]:
        print('    ', b)
    return len(bad)


def errors(R):
    out = []
    for ws in R.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith(('#N/A', '#VALUE!', '#REF!', '#DIV/0!', '#NAME?', 'Err:')):
                    out.append(f'{ws.title}!{c.coordinate}={c.value}')
    return out


def recalc(path, recalc_py):
    rc = path.replace('.xlsx', '_rc.xlsx')
    unhide(path, rc)
    r = subprocess.run([sys.executable, recalc_py, os.path.abspath(rc), '1200'], cwd=os.path.dirname(recalc_py),
                       capture_output=True, text=True, timeout=2400)
    if 'total_formulas' not in r.stdout:
        raise SystemExit('recalc failed ' + r.stdout[-1500:] + r.stderr[-1500:])
    return load_workbook(rc, data_only=True)


def hedui(R, tag):
    hd = R['核对表']
    bad, todo = [], []
    for r in range(5, 34):
        e = str(hd[f'E{r}'].value)
        if e.startswith('✗'):
            bad.append(f'{hd[f"A{r}"].value} {hd[f"C{r}"].value}={hd[f"D{r}"].value}')
        elif e.startswith('△'):
            todo.append(f'{hd[f"A{r}"].value} {hd[f"C{r}"].value}={hd[f"D{r}"].value}')
    print(f'[{tag}] 核对表 勾稽 {hd["D35"].value}；算不平：{bad}；待办：{todo}', flush=True)
    return len(bad)


def set_view(wb, v):
    for sh, a in SELS:
        wb[sh][a] = v['co']
    hb = wb['汇报表']
    hb['B3'], hb['E3'] = v['r1']
    hb['B111'], hb['K111'] = v['r2'], v['r3']
    wb['月度汇报表']['B21'] = v['m2']
    sd = wb['任意时间段收支报表']
    sd['B3'], sd['B4'] = v['sd']
    ph = wb['票据汇总']
    ph['C3'], ph['F3'] = v['bp']


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    recalc_py, work = args[0], args[1]
    os.makedirs(work, exist_ok=True)
    reuse = '--reuse' in sys.argv
    pick = None
    for a in sys.argv:
        if a.startswith('--views='):
            pick = [int(x) for x in a.split('=')[1].split(',')]
    clean = '--clean' in sys.argv
    data = tdata92.make(n=2400 if SMALL else 17000, clean=clean)
    M = Model(data)
    tag = '_clean' if clean else ''
    base = os.path.join(work, f'_t92_base{tag}.xlsx')
    if not reuse:
        wb = load_workbook(SRC, rich_text=True)
        rev92.apply(wb, bill_cos=data['bill_cos'])
        tdata92.fill(wb, data)
        wb.save(base)
    fails = 0
    for i, v in enumerate(VIEWS, 1):
        if pick and i not in pick:
            continue
        p = os.path.join(work, f'_t92_v{i}{tag}.xlsx')
        if not reuse:
            wb = load_workbook(base, rich_text=True)
            set_view(wb, v)
            wb.save(p)
            R = recalc(p, recalc_py)
        else:
            R = load_workbook(p.replace('.xlsx', '_rc.xlsx'), data_only=True)
        E, k = expect(M, v)
        E.update(bill_expect(data, v, data['year']))
        if i == 1:
            E.update(company_block(M))
            E.update(entry_cols(M))
        err = errors(R)
        print(f'[{v["name"]}] k={k} 公式错误 {len(err)} {err[:6]}', flush=True)
        nb = hedui(R, v['name'])
        fails += len(err) + compare(R, E, v['name']) + (nb if clean else 0)
    print('全部不一样／不对的：', fails)
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
