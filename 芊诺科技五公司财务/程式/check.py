"""独立算法：直接读录入本填的格子（不看任何算出来的栏），自己算一遍，跟报表本比
   python3 check.py 录入本 报表本 [年 月]（报表本要先选好同一个年月）"""
import sys, datetime as dt, collections as C, openpyxl, warnings; warnings.filterwarnings('ignore')
from decimal import Decimal as Q, ROUND_HALF_UP as HU
r2 = lambda x: float(Q(repr(round(x, 7))).quantize(Q('.01'), HU)); t = lambda v: '' if v is None else str(v).strip()
NM = lambda s: t(s).replace('(', '（').replace(')', '）').replace('（个体工商户）', '')
ROW = [6, 7, 8, 10, 11, 12, 13, 14, 16, 17, 19, 20, 22]
KM = {'5001': 1, '5051': 3, '5301': 11, '5401': 4, '5402': 6, '5403': 7, '5601': 8, '5602': 9, '5603': 10, '5711': 12, '5801': 13}
LN = {'税金及附加': 7, '销售费用': 8, '管理费用': 9, '财务费用': 10, '营业外支出': 12, '所得税费用': 13, '其他业务收入': 3, '营业外收入': 11, '其他业务成本': 6}
SEG = {'销售': 1, '租赁': 2, '公共': 3}; REV = {1, 2, 3, 11}


class Book:
    def __init__(s, path):
        s.wb = openpyxl.load_workbook(path, read_only=True); g = s.g
        b = s.wb['基础资料']; R = list(b.iter_rows(min_row=1, max_row=24, max_col=9, values_only=True))
        s.co = [t(R[r][0]) for r in range(13, 21) if t(R[r][0])]; s.full = {NM(R[r][1]): t(R[r][0]) for r in range(13, 21) if t(R[r][0])}; s.tax = {t(R[r][2]): t(R[r][0]) for r in range(13, 21) if t(R[r][2])}
        s.share = t(R[21][1]) == '按收入分摊'; s.acc = {t(R[r][3]): t(R[r][5]) for r in range(4, 24) if t(R[r][3])}; s.y0 = R[5][1]
        s.cat = {}
        for x in g('收支类别', 5): s.cat.setdefault(t(x[0]), (t(x[1]), t(x[2]), t(x[3]) == '跟账户', t(x[4])))
        s.unit = {}; s.to = {}
        for x in g('往来单位', 12):
            if t(x[0]): s.unit.setdefault(t(x[0]), (t(x[1]), t(x[11])))
        for x in g('员工', 3): s.to.setdefault(t(x[0]), (t(x[1]) if not t(x[1]).startswith('=') else '公共', t(x[2]) if not t(x[2]).startswith('=') else '销售费用'))

    def g(s, sh, n):
        return [x for x in s.wb[sh].iter_rows(min_row=4, max_col=n, values_only=True) if any(v is not None and not t(v).startswith('=') for v in x)]


F = lambda v: v is not None and str(v).startswith('=')
num = lambda v: 0 if v is None or F(v) or t(v) == '' else float(v)


class Model:
    def __init__(s, path, y, m, now=None):
        b = s.b = Book(path); s.P = C.defaultdict(float); s.U = C.defaultdict(float); s.B = C.defaultdict(float); s.W = C.defaultdict(float); s.IV = C.defaultdict(float); s.IU = C.defaultdict(float)
        idx = lambda d: d.year * 12 + d.month; s.y, s.m = y, m; end = y * 12 + m; co = lambda v: t(v) if t(v) in b.co else '共用'; last = 0; s.n = C.Counter()
        def post(k, c, l, a): s.P[k, c, l] += a
        def cost(it, seg): return 3 + SEG[seg] if it == '主营业务成本' else LN[it]
        for sh, l in (('销售单', 1), ('租赁单', 2)):
            for x in b.g(sh, 17 if l == 2 else 11):
                if not x[0]: continue
                a = num(x[9]) if not F(x[9]) and x[9] is not None else r2(num(x[7]) * num(x[8])); k = idx(x[0]); u = t(x[3]) or '零售客户'; s.n[sh] += 1; last = max(last, k)
                post(k, co(x[2]), l, a); s.U[u] += a * (k <= end)
                if l == 2 and x[10]:
                    q = idx(x[10]); post(q, co(x[2]), 3, num(x[13])); s.U[u] += num(x[13]) * (q <= end); last = max(last, q)
        am = []
        for x in b.g('费用登记', 10):
            if not x[0]: continue
            it = b.cat[t(x[3])]; seg = it[1] if F(x[4]) or not t(x[4]) else t(x[4]); k = idx(x[0]); a = num(x[6]); n = int(num(x[7]) or 1); c = co(x[5]); l = cost(it[3], seg); s.U[t(x[2])] -= a * (k <= end); s.n['费用登记'] += 1; last = max(last, k)
            if n <= 1: post(k, c, l, a)
            else: am.append((k, c, l, a, n))
        for x in b.g('工资表', 15):
            if not x[0]: continue
            k = idx(x[0]); g = num(x[4]) + num(x[5]) + num(x[6]) + num(x[7]) - num(x[8]); sg, to = b.to[t(x[3])]; post(k, co(x[2]), 8 if to != '管理费用' else 9, g + num(x[13])); s.W[t(x[3])] += (g - num(x[10]) - num(x[11])) * (k <= end); s.n['工资表'] += 1; last = max(last, k)
        for x in b.g('资金台账', 14):
            if not x[0]: continue
            k = idx(x[0]); a = num(x[9]) - num(x[10]); T, sg, fol, it = b.cat[t(x[3])]; ac = t(x[8]); s.B[ac] += a * (k <= end); s.n['资金台账'] += 1; last = max(last, k)
            if t(x[12]): s.B[t(x[12])] -= a * (k <= end)
            if T in ('费用', '收入'):
                sg = sg if F(x[6]) or not t(x[6]) else t(x[6]); c = co(x[7]) if not F(x[7]) else co(b.acc[ac]) if fol else '共用'; l = cost(it, sg); post(k, c, l, a if l in REV else -a)
            elif T == '发工资': s.W[t(x[5])] += a * (k <= end)
            elif t(x[4]): s.U[t(x[4])] -= a * (k <= end)
        for x in b.g('往来调整', 8):
            if not x[0]: continue
            k = idx(x[0]); a = num(x[4]); sg = t(x[5]) if t(x[5]) in SEG else '公共'; ty = t(x[2]); last = max(last, k); s.n['往来调整'] += 1
            if ty == '销售折让': post(k, co(x[6]), {1: 1, 2: 2, 3: 3}[SEG[sg]], -a); s.U[t(x[3])] -= a * (k <= end)
            elif ty == '坏账核销': post(k, co(x[6]), 9, a); s.U[t(x[3])] -= a * (k <= end)
            else: raise SystemExit('没写这种调整：' + ty)
        for x in b.g('手工凭证', 10):
            if not x[0]: continue
            k = idx(x[0]); a = num(x[7]) - num(x[8]); km = t(x[3]).split(' ')[0]; last = max(last, k); s.n['手工凭证'] += 1
            if km in KM:
                l = KM[km]; sg = t(x[5]) if t(x[5]) in SEG else '公共'; l = SEG[sg] if km == '5001' else 3 + SEG[sg] if km == '5401' else l; post(k, co(x[6]), l, -a if l in REV else a)
            elif t(x[4]): s.U[t(x[4])] += a * (k <= end)
        for k, c, l, a, n in am:
            f = lambda q: 0 if q < k else a if q >= k + n - 1 else r2(a / n) * (q - k + 1)
            for q in range(k, min(k + n, last + 1)): post(q, c, l, f(q) - f(q - 1))
        s.last = last; al = {}
        for u, (_, to) in b.unit.items(): al.setdefault(NM(u), to if to in b.unit else u)
        for io, sh in (('开', '销项发票'), ('收', '进项发票')):
            seen = set()
            for x in b.g(sh, 19):
                if not t(x[4]) and not t(x[5]) or t(x[5]).startswith('销方') or t(x[7]) == '' or x[11] is None: continue
                k2 = (t(x[3]), t(x[2])); own, oth = (x[5], x[7]) if io == '开' else (x[7], x[5]); ids = (x[4], x[6]) if io == '开' else (x[6], x[4])
                if k2 != ('', '') and k2 in seen: continue
                seen.add(k2)
                if '作废' in t(x[14]): continue
                d = x[8] if isinstance(x[8], dt.datetime) else dt.datetime.fromisoformat(t(x[8])[:10]); k = idx(d); c = b.full.get(NM(own)) or b.tax.get(t(ids[0])) or b.tax.get(t(own)) or '不是'
                a = num(t(x[11]).replace(',', '')); s.IV[io, k, c] += a; s.IU[io, al.get(NM(oth), '没登记')] += a * (k <= end); s.n[sh] += 1

    def pl(s, y):
        """那一年：{(月, 公司, 行)}，共用的按收入分好"""
        o = {}; b = s.b
        for m in range(1, 13):
            k = y * 12 + m; rv = [max(0, sum(s.P.get((k, c, l), 0) for l in (1, 2, 3))) for c in b.co]; R = sum(rv) if b.share else 0; cum = 0
            for i, c in enumerate(b.co):
                p = cum / R if R else 0; cum += rv[i]; q = cum / R if R else 0
                for l in range(1, 14):
                    v = s.P.get((k, c, l), 0); sh = r2(s.P.get((k, '共用', l), 0)); o[m, c, l] = v + (r2(sh * q) - r2(sh * p) if l > 3 and R else 0)
            for l in range(1, 14): o[m, '合并', l] = sum(s.P.get((k, c, l), 0) for c in b.co + ['共用'])
        return o


def compare(m, get):
    """get(表) → {(行, 列): 值}"""
    bad = []; n = 0
    def eq(w, a, b, tol=.011):
        nonlocal n; n += 1; a = a if isinstance(a, (int, float)) else 0
        if abs(a - b) > tol: bad.append((w, a, round(b, 2)))
    P = m.pl(m.y); co = m.b.co; pl = get('利润表'); fg = get('分公司利润表'); ytd = lambda c, l: sum(P[q, c, l] for q in range(1, m.m + 1))
    for i, r in enumerate(ROW, 1):
        eq(f'利润表 本月 {i}', pl.get((r, 3)), P[m.m, '合并', i]); eq(f'利润表 累计 {i}', pl.get((r, 4)), ytd('合并', i))
        for q in range(1, 13): eq(f'利润表 {q}月 {i}', pl.get((r, 4 + q)), P[q, '合并', i])
    fr = [8, 9, 10, 12, 13, 14, 15, 16, 17, 18, 20, 21, 23]
    for i, r in enumerate(fr, 1):
        for j, c in enumerate(co):
            eq(f'分公司 本月 {c} {i}', fg.get((r, 4 + j)), P[m.m, c, i]); eq(f'分公司 累计 {c} {i}', fg.get((r + 25, 4 + j)), ytd(c, i), .05)
    sc = t(fg.get((56, 2))) or co[0]
    for i, r in enumerate(fr, 1):
        for q in range(1, 13): eq(f'分公司 12个月 {sc} {q} {i}', fg.get((r + 51, 2 + q)), P[q, sc, i])
    z = get('资金汇总'); nm = {t(z.get((r, 1))): r for r in range(1, 40)}
    for a, v in m.B.items(): eq('账户 ' + a, next((z.get((nm[a], c)) for c in range(9, 1, -1) if isinstance(z.get((nm[a], c)), (int, float)) and abs(z[nm[a], c] - v) < .011), z.get((nm.get(a), 6))) if a in nm else None, v)
    w = get('往来余额'); y = {}
    for r in range(6, 607): f = lambda c: w.get((r, c)) if isinstance(w.get((r, c)), (int, float)) else 0; y[t(w.get((r, 27)))] = f(32) - f(33) - f(34) + f(35) + f(37) - f(38)
    for u, v in m.U.items(): eq('往来 ' + u, y.get(u), v)
    zc = get('资产负债表'); eq('应付工资', zc.get((9, 5)), sum(m.W.values()))
    if m.B: eq('货币资金', zc.get((6, 2)), sum(v for v in m.B.values() if v > 0 or 1), .02)
    f = get('发票跟进'); a0, a1 = m.y * 12 + 1, m.y * 12 + m.m
    for j, c in enumerate(co + [None] * (8 - len(co)) + ['不是']):
        if c is None: continue
        for col, io, one in ((2, '开', 1), (3, '收', 1), (4, '开', 0), (5, '收', 0)):
            eq(f'发票 {c} {col}', f.get((7 + j, col)), sum(v for (o, k, q), v in m.IV.items() if o == io and q == c and (k == a1 if one else a0 <= k <= a1)))
    y = {}; h1 = 21
    for r in range(h1, h1 + 600): y['开', t(f.get((r, 27)))] = f.get((r, 29)); y['收', t(f.get((r, 37)))] = f.get((r, 39))
    y['开', '没登记'] = f.get((20, 3)); y['收', '没登记'] = f.get((20, 11))
    for k, v in m.IU.items(): eq('发票单位 ' + k[1], y.get(k), v)
    return n, bad


def from_file(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    return lambda s: {(i, j): v for i, r in enumerate(wb[s].iter_rows(values_only=True, max_row=700), 1) for j, v in enumerate(r, 1) if v is not None}


if __name__ == '__main__':
    g = from_file(sys.argv[2]); h = g('首页'); y, mo = (int(sys.argv[3]), int(sys.argv[4])) if len(sys.argv) > 3 else (h[4, 2], h[4, 4]); m = Model(sys.argv[1], y, mo); n, bad = compare(m, g)
    print(f'{y}年{mo}月 对了 {n} 个数，不同 {len(bad)}', bad[:8], dict(m.n))
