"""另外用 Python 从粘贴表的原始资料重算一遍，跟活页簿里的结果逐格比。python3 check76.py <活页簿>"""
import collections as C, datetime as dt, re, sys
from openpyxl import load_workbook
from lay76 import *
from build76s import lines, YEAR


def num(x):
    try: return float(x or 0)
    except Exception: return 0.0


def day(x):
    if isinstance(x, dt.datetime): return x.date()
    if isinstance(x, (int, float)): return dt.date(1899, 12, 30) + dt.timedelta(int(x))
    try: return dt.date.fromisoformat(str(x)[:10])
    except Exception: return None


def rows(ws, n): return [r for r in ws.iter_rows(min_row=T0, max_col=n, values_only=True) if any(v not in (None, '') for v in r)]


def model(wb):
    s = wb[SZ]; M = {}
    shops = [(s[f'A{i}'].value, s[f'B{i}'].value, s[f'C{i}'].value) for i in range(S0, S1 + 1)]
    M['shops'] = [x[0] or '' for x in shops]
    g2, b2 = {b: a for a, b, _ in shops if a and b}, {c: a for a, _, c in shops if a and c}
    led = [r for r in rows(wb[ZW], 8) if r[6]]
    M['led'] = [(r[0], day(r[1]), num(r[2]) + num(r[3]), str(r[6]), r[7] or '', r[5] or '', num(r[2]), num(r[3])) for r in led]
    first, last = {}, {}
    for o, d, *_x in M['led']:
        k = _x[2]; first[k] = min(first.get(k, d), d) if d else first.get(k); last[k] = max(last.get(k, d), d) if d else last.get(k)
    M['inc'] = C.Counter(); M['ords'] = {x[0] for x in M['led']}
    recv, hasinc, fee = C.Counter(), set(), C.defaultdict(list)
    for o, d, a, g, sh, f, c_, d_ in M['led']:
        if g[:3] in ('001', '002'):
            recv[o] += a; M['inc'][o] += max(a, 0)
            if a: hasinc.add(o)
        if g[:7] == '0030003': fee[o].append(a)
    out = []
    for r in rows(wb[GJ], 15):
        if r[1]: out.append(('管家婆', g2.get(r[1]), day(r[2]), str(r[5] or '').strip(), num(r[12]), num(r[13]), r[7]))
    for r in rows(wb[BY], 18):
        if r[8]: out.append(('博远', b2.get(r[8]), day(r[3]), str(r[14] or '').strip(), num(r[6]), round(num(r[4]) * num(r[13]), 2), r[2]))
    own = C.Counter()
    for x in out: own[x[0], x[3]] += x[4]
    M['out'] = []
    for x in out:
        sys_, sh, d, o, amt, cost, nm = x
        if not sh: M['out'].append(x + ('线下',)); continue
        if len(o) != 22: st = '✘没写订单号'
        elif abs(recv[o] - own[sys_, o]) < .005: st = '✔退货退款' if abs(own[sys_, o]) < .005 else '✔已到账'
        elif o in hasinc: st = '✘金额不符'
        else:
            try: early = first.get(sh) is None or dt.date(2000 + int(o[:2]), int(o[2:4]), int(o[4:6])) < first[sh] or d > last[sh]
            except ValueError: early = False
            st = '○账务没粘到' if early else '✘未到账'
        M['out'].append(x + (st,))
    M['recv'], M['fee'], M['own'] = recv, fee, own
    return M


def compare(path):
    wb = load_workbook(path, data_only=True); M = model(wb); bad, n = [], 0

    def eq(where, got, want):
        nonlocal n
        n += 1
        ok = abs(num(got) - want) < .006 if isinstance(want, (int, float)) else str(got or '') == str(want)
        ok or bad.append((where, got, want))
    codes = {i: wb[SZ][f'A{i}'].value for i in range(C0, C1 + 1)}
    known = [c for c in codes.values() if c]
    LN = lines()

    def col(ws, c, top, sel, shop=None):
        L = [x for x in M['led'] if x[1] and sel(x[1]) and (shop is None or x[4] == shop)]
        by = C.Counter()
        for x in L: by[x[3][:7]] += x[2]
        O = [x for x in M['out'] if x[1] and x[2] and sel(x[2]) and (shop is None or x[1] == shop)]
        S = C.Counter()
        for x in O: S[x[0], 'a'] += x[4]; S[x[0], 'c'] += x[5]
        v = {}; sale = [S['管家婆', 'a'], S['博远', 'a'], S['管家婆', 'c'], S['博远', 'c']]; it = iter(sale)
        plat = [codes[C0 + i] for i in range(NF + NS)]; good = [codes[C0 + NF + NS + i] for i in range(NH)]
        oth = sum(a for k, a in by.items() if k not in known); gp = sale[0] + sale[1] - sale[2] - sale[3]
        pf = sum(by[k] for k in plat if k) + oth; hk = sum(by[k] for k in good if k); rev = sale[0] + sale[1]
        fix = dict(gp=gp, oth=oth, pf=pf, np=gp + pf, rt=(gp + pf) / rev if rev else 0, hk=hk, df=rev - hk, all=sum(by.values()))
        for i, (k, t, d, a) in enumerate(LN):
            if k == 't': continue
            want = next(it) if k == 's' else (by[codes[a]] if codes[a] else 0) if k == 'c' else fix[k]
            eq((ws.title, c, top + i, t), ws[f'{c}{top+i}'].value, want)
        return fix, by, sale
    ws = wb[XS]; y = ws['B3'].value
    for m in range(1, 13): col(ws, CL(2 + m), 5, lambda d: (d.year, d.month) == (y, m))
    col(ws, 'O', 5, lambda d: d.year == y)
    ws = wb[FD]; y, m = ws['B3'].value, ws['C3'].value
    sel = (lambda d: d.year == y) if m == '全年' else (lambda d: (d.year, d.month) == (y, m))
    cp = 6 + len(LN) - 1 + 3
    tot = C.Counter()
    for i, sh in enumerate(M['shops']):
        if not sh: continue
        c = CL(4 + i); fix, by, _ = col(ws, c, 6, sel, sh)
        u = [codes[C0 + k] for k in range(len(CODES))]; b = lambda *k: sum(by[u[j]] for j in k if u[j])
        want = [fix['hk'], -b(0, 1), -b(2, 3, 4), -b(5), -b(6, 7), b(8), b(9), b(10, 11), -b(16), -b(17, 18, 19)]
        for j, w in enumerate(want): eq((FD, c, cp + 2 + j, '抄'), ws[f'{c}{cp+2+j}'].value, w); tot[j] += w
        eq((FD, c, cp + 12, '检查'), ws[f'{c}{cp+12}'].value, '✔')
    for j, w in tot.items(): eq((FD, 'C', cp + 2 + j, '抄合计'), ws[f'C{cp+2+j}'].value, w)
    # 总利润表
    ws = wb[ZL]; y = ws['B3'].value; lab = {ws[f'A{r}'].value: r for r in range(5, 60) if ws[f'A{r}'].value}
    r = lambda t: next(v for k, v in lab.items() if k.startswith(t))
    tr = [codes[C0 + i] for i in range(NF + NS, len(CODES)) if codes[C0 + i]]
    for m in list(range(1, 13)) + ['全年']:
        c = 'O' if m == '全年' else CL(2 + m); sel = lambda d: d and d.year == y and (m == '全年' or d.month == m)
        O = [x for x in M['out'] if sel(x[2])]; s = lambda on, k, sy=None: sum(x[k] for x in O if bool(x[1]) == on and (sy is None or x[0] == sy))
        pf = sum(x[2] for x in M['led'] if sel(x[1]) and x[3][:7] not in tr)
        man = lambda a, b: sum(num(ws[f'{CL(2+mm)}{q}'].value) for mm in (range(1, 13) if m == '全年' else [m]) for q in range(r(a) + 1, r(b)))
        cost, inc = man('三、', '费用支出合计'), man('四、', '其他收入合计')
        on = s(True, 4) - s(True, 5) + pf; off = s(False, 4) - s(False, 5)
        for t, w in (('线上销售收入', s(True, 4)), ('减：线上销售成本', s(True, 5)), ('平台费用', pf), ('线上利润', on), ('线下销售收入－管', s(False, 4, '管家婆')), ('线下销售收入－博', s(False, 4, '博远')), ('减：线下', s(False, 5)),
                     ('线下毛利', off), ('费用支出合计', cost), ('其他收入合计', inc), ('总利润', on + off - cost + inc)): eq((ZL, c, r(t), t), ws[f'{c}{r(t)}'].value, w)
    # 到账核对：每一行的结果 ＋ 清单 ＋ 汇总
    key = [r[15] for r in wb[GJ].iter_rows(min_row=T0, max_col=16, values_only=True) if r[1]] + [r[19] for r in wb[BY].iter_rows(min_row=T0, max_col=20, values_only=True) if r[8]]
    want = [f'{x[1]}|{x[2]:%Y-%m}|{x[7]}' if x[1] else f'线下|{x[2]:%Y-%m}' if x[2] else '线下|' for x in M['out']]
    eq(('行数',), len(key), len(want))
    for i, (a, b) in enumerate(zip(key, want)): eq(('核对结果', i), a, b)
    ws = wb[DZ]; sh, y, m, kd = ws['C4'].value, ws['E4'].value, ws['G4'].value, ws['I4'].value
    F = [x for x in M['out'] if x[1] and (sh in (None, '', '全部') or x[1] == sh) and (not y or x[2].year == y) and (m in (None, '', '全年') or x[2].month == m)]
    for c, t in zip('DEFGHI', ('✔', '✘未', '✘金', '✘没', '○', '')):
        z = [x for x in F if x[7].startswith(t)]; eq((DZ, c, 7), ws[f'{c}7'].value, len(z)); eq((DZ, c, 8), ws[f'{c}8'].value, sum(x[4] for x in z))
    K = {'没对上的': lambda t: t[0] == '✘', '全部': lambda t: True}.get(kd, lambda t: kd in t)
    lst = [x for x in F if K(x[7])][:LIST]
    got = [r for r in ws.iter_rows(min_row=11, max_row=10 + LIST, max_col=14, values_only=True) if r[0] not in (None, '')]
    eq((DZ, '清单笔数'), len(got), len(lst))
    for r_, x in zip(got, lst):
        o = x[3]; good = len(o) == 22
        a = M['own'][x[0], o] if good else x[4]
        for w, g, v in (('系统', r_[1], x[0]), ('店铺', r_[2], x[1]), ('日期', r_[3], f'{x[2]}'), ('单号', r_[4], o), ('金额', r_[6], x[4]), ('同单', r_[7], a), ('收款', r_[8], M['inc'][o] if good else 0.0), ('退款', r_[9], M['recv'][o] - M['inc'][o] if good else 0.0), ('到账', r_[10], M['recv'][o] if good else 0.0), ('差', r_[11], a - (M['recv'][o] if good else 0)), ('结果', r_[12], x[7])): eq((DZ, w, o), g, v)
    # 营销、服务费
    ws = wb[PC]
    ys, fs = rows(wb[YX], 14), rows(wb[FW], 14)
    ys, fs = [r for r in ys if r[0]], [r for r in fs if r[0]]
    allb = {}
    for a, code, src, nm in ((1, '0090001', ys, '营销活动表'), (10, '0030001', fs, '服务费表')):
        S = C.Counter()
        for r_ in src: S[r_[8]] += num(r_[7])
        L = [x for x in M['led'] if x[3][:7] == code]
        got = [r_[a:a + 7] for r_ in ws.iter_rows(min_row=7, max_row=6 + (PCN if a == 1 else FCN), max_col=18, values_only=True) if r_[a] not in (None, '')]
        eq((PC, nm, '批数'), len(got), len(L)); allb[a] = set()
        for g, x in zip(got, L):
            b = re.search(r'BO\d{15}', x[5]); b = b and b[0]; allb[a].add(b)
            t = f'✘{nm}里没有这批' if b not in S else '✔对上了' if abs(x[2] - S[b]) < .005 else '✘金额不一样'
            for w, p, q in (('店', g[1], x[4]), ('批', g[2], b), ('账务', g[3], x[2]), ('明细', g[4], S[b]), ('差', g[5], x[2] - S[b]), ('结果', g[6], t)): eq((PC, nm, b, w), p, q)
    ret = C.Counter()
    for r_ in fs: ret[r_[0][:22]] += num(r_[7])
    for r_ in ys:
        q = re.search(r'券([\d.]+)元', str(r_[11] or '')); q = num(q[1]) if q else 0
        t = '✘结算额≠成本－售价＋券' if abs(num(r_[7]) - num(r_[6]) + num(r_[5]) - q) > .005 else '✔已到账' if r_[8] in allb[1] else '✘账务明细没有这批'
        eq((YX, r_[0]), r_[13], t); eq((YX, r_[0]), r_[12], num(r_[7]))
    for r_ in fs:
        o = r_[0][:22]
        t = '✘账务明细没有这批' if r_[8] not in allb[10] else '✔已到账（扣费那个月的账务没粘）' if o not in M['ords'] else '✔已到账，跟扣费一样' if abs(sum(M['fee'].get(o, [])) + ret[o]) < .005 else '✘跟扣费不一样' if any(x < 0 for x in M['fee'].get(o, [])) else '✔已到账（扣费那个月的账务没粘）'
        eq((FW, r_[0]), r_[13], t)
    for i, sh in enumerate(M['shops']):
        f = lambda c: sum(x[2] for x in M['led'] if x[4] == sh and x[3][:7] == c) if sh else 0
        eq((PC, sh, '扣'), ws[f'T{7+i}'].value, -f('0030003')); eq((PC, sh, '返'), ws[f'U{7+i}'].value, f('0030001'))
    return n, bad, M


if __name__ == '__main__':
    for p in sys.argv[1:]:
        n, bad, M = compare(p); print(p[-40:], f'比了 {n:,} 项，不一样 {len(bad)} 项', C.Counter(x[7] for x in M['out']).most_common()); [print('   ', b) for b in bad[:15]]
