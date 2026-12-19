"""Comparisons of the sheets added on 2026-12-17 (tview114 calls them): 站点经营分析 (three blocks), 电费分析 ① ③, 枪口利用率,
分时电量分析, 站点月度趋势 (① ②), 订单本 平台统计 and 平台基础资料 ② cumulative columns. The expected values come from tmodel114 by the
rules (not from the formulas)."""
import datetime as dt
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from layout114 import *
from rbase114 import JY, FS, QS, QK, DF, ROWS
import tmodel114 as M

D = dt.date


def rdiv(a, b):
    """div() of the report: "" when the divisor is 0"""
    return '' if abs(b) < 0.000001 else a / b


def blank(x):
    return x is None or x == ''


def days(lo, hi):
    """days of months lo..hi (lo > hi = 0)"""
    if hi < lo:
        return 0
    return (M.month_date(hi + 1) - M.month_date(lo)).days


def blocks(v):
    now = v['now']
    return [(1 if now < 1 else now, 0 if now < 1 else now, (M.eom(M.month_date(now)).day if now >= 1 else 0)),
            (v['ys'], v['end'], days(v['ys'], v['end'])),
            (1, v['end'], days(1, v['end']))]


def ps(m, k, key, lo, hi):
    if hi < lo:
        return 0.0
    return sum(m.mx[(k, i)][key] for i in range(lo, hi + 1))


def compare_new(wb, m, view, v, sp, chk):
    okst = m.okst
    # ---------------------------------------------------------------- 站点经营分析（一块，第 3 行选的期间）
    jy = wb[JY]
    lo, hi, _c = m.local(v, view[8])
    dd = days(lo, hi)
    first = ROWS['jy_first']
    tot = {c: 0.0 for c in 'DEFGHKMNPQRU'}
    mrev_t = 0.0
    for n_, k in enumerate(okst):
        rr = first + n_
        s = m.st[k]
        P = lambda key: ps(m, k, key, lo, hi)
        sal = P('re') + P('rs')
        om = 0 if (s['s0'] == 0 or hi < lo) else max(0, hi - max(lo, s['s0']) + 1)
        inv = sp[k]['inv']
        npv = P('np')
        want = {'A': k, 'D': P('ord'), 'E': P('kwh'), 'F': P('re'), 'G': P('rs'), 'H': sal, 'I': rdiv(sal, P('kwh')),
                'J': rdiv(P('kwh'), s['kw'] * 24 * dd), 'K': P('ce'), 'L': rdiv(P('ce'), P('kwh')), 'M': P('rent') + P('shr'),
                'N': P('mgp'), 'O': rdiv(P('mgp'), P('mrev')), 'P': npv, 'Q': inv, 'R': sp[k]['c_np'], 'S': rdiv(sp[k]['c_np'], inv), 'T': om,
                'U': '' if om == 0 else npv / om,
                'V': '' if (inv <= 0 or om == 0) else ('亏损' if npv <= 0 else inv / (npv / om))}
        for col_, w in want.items():
            got = jy[f'{col_}{rr}'].value
            if w == '':
                chk(f'站点经营分析 {k} {col_} 空', blank(got), True, 0)
            else:
                chk(f'站点经营分析 {k} {col_}', got, w)
        for c in tot:
            if want[c] != '':
                tot[c] += want[c]
        mrev_t += P('mrev')
    chk('站点经营分析 到此为止', blank(jy[f'B{first + len(okst)}'].value), True, 0)
    tr_ = ROWS['jy_total']
    for c, w in tot.items():
        chk(f'站点经营分析 合计 {c}', jy[f'{c}{tr_}'].value, w)
    kw_all = sum(m.st[k]['kw'] for k in okst)
    for c, w in (('I', rdiv(tot['H'], tot['E'])), ('J', rdiv(tot['E'], kw_all * 24 * dd)), ('L', rdiv(tot['K'], tot['E'])),
                 ('O', rdiv(tot['N'], mrev_t)), ('S', rdiv(tot['R'], tot['Q'])),
                 ('V', '' if (tot['Q'] <= 0 or tot['U'] <= 0) else tot['Q'] / tot['U'])):
        got = jy[f'{c}{tr_}'].value
        if w == '':
            chk(f'站点经营分析 合计 {c} 空', blank(got), True, 0)
        else:
            chk(f'站点经营分析 合计 {c}', got, w)
    # ---------------------------------------------------------------- 电费分析 ① ③（第 3 行选的期间）
    df = wb[DF]
    lo, hi, _c = m.local(v, view[7])
    f2, f3 = ROWS['df_first'], ROWS['df_first3']
    t2 = {c: 0.0 for c in 'CDFHIK'}
    for n_, k in enumerate(okst):
        P = lambda key: ps(m, k, key, lo, hi)
        kb, kwh, ce = P('kb'), P('kwh'), P('ce')
        sal = P('re') + P('rs')
        tip = ''
        if kwh > 0 and kb == 0 and ce == 0:
            tip = '有充电量、没有电费账单'
        elif kb > 0 and (kb - kwh) / kb > 0.08:
            tip = '电损率超过提醒值'
        elif kb > 0 and kwh > kb:
            tip = '注意：充电量比购电量多'
        want = {'C': kb, 'D': '' if kb <= 0 else kb - kwh, 'E': rdiv(kb - kwh, kb), 'F': ce, 'G': rdiv(ce, kb), 'H': kwh, 'I': sal, 'J': rdiv(sal, kwh),
                'K': sal - ce, 'L': '' if kwh == 0 else (sal - ce) / kwh, 'M': tip}
        for col_, w in want.items():
            got = df[f'{col_}{f2 + n_}'].value
            if w == '':
                chk(f'电费分析 {k} {col_} 空', blank(got), True, 0)
            else:
                chk(f'电费分析 {k} {col_}', got, w)
        for c in t2:
            t2[c] += 0.0 if want[c] == '' else want[c]
        r3 = f3 + n_
        pk = [P(f'k{j}') for j in range(1, 5)]
        bk = [P('b1'), P('b2'), P('b3'), P('b4') + P('b5')]
        want3 = dict(zip('CDEF', pk))
        want3['G'] = kwh - sum(pk)
        want3.update(dict(zip('HIJK', bk)))
        want3['L'] = kb - sum(P(f'b{j}') for j in range(1, 6))
        want3.update({c: bk[j] - pk[j] for j, c in enumerate('MNOP')})
        for col_, w in want3.items():
            chk(f'电费分析③ {k} {col_}', df[f'{col_}{r3}'].value, w)
    tr2 = ROWS['df_total']
    for c, w in t2.items():
        chk(f'电费分析 合计 {c}', df[f'{c}{tr2}'].value, w)
    for c, w in (('E', rdiv(t2['D'], t2['C'])), ('G', rdiv(t2['F'], t2['C'])), ('J', rdiv(t2['I'], t2['H'])),
                 ('L', rdiv(t2['K'], t2['H']))):
        got = df[f'{c}{tr2}'].value
        if w == '':
            chk(f'电费分析 合计 {c} 空', blank(got), True, 0)
        else:
            chk(f'电费分析 合计 {c}', got, w)
    # 公共（没分到站点的电费账单）：全公司这个期间的购电量、电费－站点加起来
    rng_ = range(lo, hi + 1) if hi >= lo else range(0)
    pr = ROWS['df_pub']
    chk('电费分析 公共 购电量', df[f'C{pr}'].value, sum(m.yd[i]['kb'] for i in rng_) - t2['C'])
    chk('电费分析 公共 电费', df[f'F{pr}'].value, sum(m.yd[i]['ce'] for i in rng_) - t2['F'])
    # ② 全公司每个月：售电收入、售电利润、度电价差
    rows2 = ROWS['df_m']
    for j in range(12):
        mi = v['y0'] + j
        col_ = CL(3 + j)
        inb = 1 <= mi <= N_MON
        y_ = m.yd[mi] if inb else None
        sal2 = (y_['re'] + y_['rs']) if inb else 0
        ce2 = y_['ce'] if inb else 0
        kwh2 = y_['kwh'] if inb else 0
        chk(f'电费分析② {j + 1}月 售电收入', df[f'{col_}{rows2["sal"]}'].value, sal2)
        chk(f'电费分析② {j + 1}月 售电利润', df[f'{col_}{rows2["gpm"]}'].value, sal2 - ce2)
        w = rdiv(sal2 - ce2, kwh2)
        got = df[f'{col_}{rows2["gpd"]}'].value
        if w == '':
            chk(f'电费分析② {j + 1}月 度电价差 空', blank(got), True, 0)
        else:
            chk(f'电费分析② {j + 1}月 度电价差', got, w)
    # ---------------------------------------------------------------- 电费分析② 电损率（那个月有电费账单的站点）
    lr = ROWS['df_m']['loss']
    for j in range(12):
        mi = v['y0'] + j
        col_ = CL(3 + j)
        if not (1 <= mi <= N_MON):
            continue
        kb_ = sum(m.mx[(kk, mi)]['kb'] for kk in okst)
        kwb = sum(m.mx[(kk, mi)]['kwhb'] for kk in okst)
        w = '' if abs(kb_) < 0.000001 else (kb_ - kwb) / kb_
        got = df[f'{col_}{lr}'].value
        if w == '':
            chk(f'电费分析② {j + 1}月 电损率 空', blank(got), True, 0)
        else:
            chk(f'电费分析② {j + 1}月 电损率', got, w)
    # ---------------------------------------------------------------- 枪口利用率
    qk = wb[QK]
    first = ROWS['qk_first']
    bl = blocks(v)
    for n_, k in enumerate(okst):
        rr = first + n_
        g = qk[f'C{rr}'].value
        if v['now'] < 1:
            chk(f'枪口利用率 {k} 枪数 空', blank(g), True, 0)
        else:
            chk(f'枪口利用率 {k} 枪数', g, m.mx[(k, v['now'])]['guns'])
        for (lo, hi, _d), (cg, ch, cu) in zip(bl, (('D', 'E', 'F'), ('G', 'H', 'I'), ('J', 'K', 'L'))):
            gh, h = ps(m, k, 'ghrs', lo, hi), ps(m, k, 'hrs', lo, hi)
            chk(f'枪口利用率 {k} {cg}', qk[f'{cg}{rr}'].value, gh)
            chk(f'枪口利用率 {k} {ch}', qk[f'{ch}{rr}'].value, h)
            u = rdiv(h, gh)
            if u == '':
                chk(f'枪口利用率 {k} {cu} 空', blank(qk[f'{cu}{rr}'].value), True, 0)
            else:
                chk(f'枪口利用率 {k} {cu}', qk[f'{cu}{rr}'].value, u)
    # ---------------------------------------------------------------- 分时电量分析
    fsw = wb[FS]
    names = {m.st[k]['name']: k for k in okst}
    pick = view[5]
    k = 0 if not pick else names.get(pick, -1)
    for bi, (lo, hi, _d) in enumerate(bl):
        rows = ROWS[f'fs_rows{bi}']
        want = fs_expected(m, k, lo, hi)
        for n, vals in want.items():
            rr = rows[n]
            for col_, w in zip('BCDEFGHIJK', vals):
                got = fsw[f'{col_}{rr}'].value
                if w == '':
                    chk(f'分时电量分析 块{bi} {n} {col_} 空', blank(got), True, 0)
                else:
                    chk(f'分时电量分析 块{bi} {n} {col_}', got, w, 0.011)
    # ---------------------------------------------------------------- 站点月度趋势
    compare_qs(wb, m, view, v, chk, names)
    # ---------------------------------------------------------------- 录入本：电费账单五段的提示、运维登记红字
    gj = wb[GJ]
    new_notes = ('注意：开票', '注意：已付款', '注意：只付了一部分')
    for n_, bill in enumerate(m.gj):
        r = R0 + n_
        tip = gj[f'{GJc["tip"]}{r}'].value or ''
        if bill['note']:
            chk(f'电费账单第 {r} 行提示', tip, bill['note'], 0)
        else:
            chk(f'电费账单第 {r} 行没有付款、开票的提示', any(tip.startswith(x) for x in new_notes), False, 0)
        chk(f'电费账单第 {r} 行五段合计', gj[f'{GJc["jsum"]}{r}'].value, bill['jsum'])
        chk(f'电费账单第 {r} 行填了几段', gj[f'{GJc["jn"]}{r}'].value, bill['jn'])
        # 开票、付款（2026-12-19）
        for key in ('paid', 'unpaid'):
            got = gj[f'{GJc[key]}{r}'].value
            if bill[key] == '':
                chk(f'电费账单第 {r} 行 {key} 空', blank(got), True, 0)
            else:
                chk(f'电费账单第 {r} 行 {key}', got, bill[key])
        chk(f'电费账单第 {r} 行 未开票', gj[f'{GJc["uninv"]}{r}'].value, bill['uninv'])
        for key in ('gp', 'pp', 'e', 'rem', 'ff', 'fp', 'fifo'):
            chk(f'电费账单第 {r} 行 {key}', gj[f'{GJc[key]}{r}'].value, bill[key])
    zj = wb[ZJ]
    for idx_, z in enumerate(m.zj):
        r = R0 + idx_
        got = zj[f'{ZJc["bm"]}{r}'].value
        got = None if isinstance(got, dt.time) else got
        want = z['bm_shown']
        if isinstance(want, (dt.date, dt.datetime)):
            chk(f'资金台帐第 {r} 行 电费账单月份', got, want)
        elif want is None:
            chk(f'资金台帐第 {r} 行 电费账单月份 空', blank(got), True, 0)
        else:
            chk(f'资金台帐第 {r} 行 电费账单月份', got, want, 0)
        for key in ('isel', 'eg', 'ep'):
            chk(f'资金台帐第 {r} 行 {key}', zj[f'{ZJc[key]}{r}'].value, z[key])
        pm = zj[f'{ZJc["pm"]}{r}'].value
        pm = pm.date() if isinstance(pm, dt.datetime) else (None if (isinstance(pm, dt.time) or not pm) else pm)
        chk(f'资金台帐第 {r} 行 指定月', str(pm), str(z['pm']), 0)
        if z['enote'] is not None and (z['enote'] or z['isel'] or z['bm'] is not None):
            chk(f'资金台帐第 {r} 行 提示', zj[f'{ZJc["tip"]}{r}'].value or '', z['enote'], 0)
    yw = wb[YW]
    for n_, y in enumerate(m.yw):
        r = R0 + n_
        tip = yw[f'{YWc["tip"]}{r}'].value or ''
        red = bool(tip) and not tip.startswith('注意') and not tip.startswith('（')
        chk(f'运维登记第 {r} 行红字', red, (not y['ok']) and y['mi'] > 0 or (not y['ok'] and y['k'] < 0), 0)


def fs_expected(m, k, lo, hi):
    """分时电量分析 rows (尖峰平谷、未分时、合计) of station k (0 = all, −1 = none) over months lo..hi"""
    sts = [] if k < 0 else (m.okst if k == 0 else [k])
    S = lambda key: sum(ps(m, kk, key, lo, hi) for kk in sts)
    kwh, kb, ce, re, rs = S('kwh'), S('kb'), S('ce'), S('re'), S('rs')
    pk = {'尖': S('k1'), '峰': S('k2'), '平': S('k3'), '谷': S('k4')}
    pk['未分时'] = kwh - sum(pk.values())
    b = [S(f'b{j}') for j in range(1, 6)]
    bk = {'尖': b[0], '峰': b[1], '平': b[2], '谷': b[3] + b[4], '未分时': kb - sum(b)}
    r = m.ratio
    wp = {n: max(0, pk[n]) * (r[n] if n in r else 1) for n in pk}
    wb = {'尖': max(0, b[0]) * r['尖'], '峰': max(0, b[1]) * r['峰'], '平': max(0, b[2]), '谷': max(0, b[3]) * r['谷'] + max(0, b[4]) * r['深谷'],
          '未分时': max(0, bk['未分时'])}
    swp, swb, skw = sum(wp.values()), sum(wb.values()), sum(max(0, x) for x in pk.values())
    out = {}
    tot = [0.0] * 10
    for n in ('尖', '峰', '平', '谷', '未分时'):
        last = n == '未分时'
        cost = ce * wb[n] / swb if swb > 0 else (ce if last else 0)
        ein = re * wp[n] / swp if swp > 0 else (re if last else 0)
        sfee = rs * max(0, pk[n]) / skw if kwh > 0 else (rs if last else 0)
        inc = ein + sfee
        no_k = last or abs(pk[n]) < 0.0005 or max(0, bk['未分时']) > 0.005     # 未分时 / 电费单有没分段的：各时段不算
        vals = [pk[n], rdiv(pk[n], kwh), bk[n], rdiv(bk[n], kb), cost, ein, sfee, inc, rdiv(inc, re + rs),
                '' if no_k else (inc - cost) / pk[n]]
        out[n] = vals
        for j in (0, 2, 4, 5, 6, 7):
            tot[j] += vals[j]
        for j in (1, 3, 8):
            tot[j] += vals[j] if vals[j] != '' else 0
    tot[9] = '' if abs(tot[0]) < 0.0005 else (tot[7] - tot[4]) / tot[0]
    out['合计'] = tot
    return out


def compare_qs(wb, m, view, v, chk, names):
    qs = wb[QS]
    pick = view[6]
    k = 0 if not pick else names.get(pick, -1)
    sts = [] if k < 0 else (m.okst if k == 0 else [k])
    val = lambda key, i: sum(m.mx[(kk, i)][key] for kk in sts) if 1 <= i <= N_MON else 0.0
    rows1, rows2 = ROWS['qs_rows1'], ROWS['qs_rows2']
    hours = m.hours
    sums = {x: 0.0 for x in ('kwh', 'mrev', 'mgp', 'hrs', 'ghrs', 'k1', 'k2', 'k3', 'k4', 'kb', 'kwhb')}
    yearly2 = [0.0] * 6
    onl, flts = [], []
    for j in range(12):
        mi = v['y0'] + j
        inb = 1 <= mi <= N_MON and mi <= v['end'] and mi <= m.last
        r1, r2 = rows1[j], rows2[j]
        if not inb:
            for col_ in 'BEFH':
                chk(f'站点月度趋势① {j + 1}月 {col_} 空', blank(qs[f'{col_}{r1}'].value), True, 0)
            for col_ in 'BG':
                chk(f'站点月度趋势② {j + 1}月 {col_} 空', blank(qs[f'{col_}{r2}'].value), True, 0)
            continue
        x = {key: val(key, mi) for key in ('kwh', 'mrev', 'mgp', 'hrs', 'ghrs', 'k1', 'k2', 'k3', 'k4', 'kb', 'kwhb', 'ce', 'shr', 'zv', 'rent',
                                            'd1', 'd2', 'd3', 'zf', 'zc', 'gain', 'zo', 'np')}
        for key in sums:
            sums[key] += x[key]
        prev = val('kwh', mi - 1) if (1 <= mi - 1) else 0.0
        if j > 0 and not (1 <= mi - 1 <= N_MON and mi - 1 <= v['end'] and mi - 1 <= m.last):
            prev = 0.0
        p12 = val('kwh', mi - 12) if mi - 12 >= 1 else None
        ksum = x['k1'] + x['k2'] + x['k3'] + x['k4']
        want = {'B': x['kwh'], 'C': '' if prev <= 0 else x['kwh'] / prev - 1, 'D': '' if (p12 is None or p12 <= 0) else x['kwh'] / p12 - 1,
                'E': x['mrev'], 'F': x['mgp'], 'G': '' if abs(x['kwh']) < 0.0005 else x['mgp'] / x['kwh'], 'H': rdiv(x['hrs'], x['ghrs']),
                'O': '' if x['kb'] <= 0 else (x['kb'] - x['kwhb']) / x['kb']}
        for t, col_ in zip(('尖', '峰', '平', '谷'), 'IJKL'):
            h = hours[t]
            want[col_] = ('' if (h <= 0 or x['ghrs'] <= 0 or ksum <= 0) else
                          (x['hrs'] * x[{'尖': 'k1', '峰': 'k2', '平': 'k3', '谷': 'k4'}[t]] / ksum) / (x['ghrs'] * h / 24))
        # 运维登记
        if k == 0:
            ons = [y['onu'] for y in m.yw if y['ok'] and y['mi'] == mi and y['onu'] is not None]
            fl = [y['fltu'] for y in m.yw if y['ok'] and y['mi'] == mi and y['fltu'] is not None]
            want['M'] = sum(ons) / len(ons) if ons else ''
            want['N'] = sum(fl) if fl else ''
            want['P'] = ''
        elif k < 0:
            want['M'] = want['N'] = want['P'] = ''
        else:
            y = m.yw_at(k, mi)
            want['M'] = '' if (y is None or y['onu'] is None) else y['onu']
            want['N'] = '' if (y is None or y['fltu'] is None) else y['fltu']
            want['P'] = '' if (y is None or not y['ok'] or not y['note']) else y['note']
        if want['M'] != '':
            onl.append(want['M'])
        if want['N'] != '':
            flts.append(want['N'])
        for col_, w in want.items():
            got = qs[f'{col_}{r1}'].value
            if w == '':
                chk(f'站点月度趋势① {j + 1}月 {col_} 空', blank(got), True, 0)
            elif isinstance(w, str):
                chk(f'站点月度趋势① {j + 1}月 {col_}', got, w, 0)
            else:
                chk(f'站点月度趋势① {j + 1}月 {col_}', got, w)
        var = x['shr'] - x['zv']
        fix = x['rent'] + x['d1'] + x['d2'] + x['d3'] - x['zc'] - x['zf']
        oth = x['gain'] + x['zo']
        net = x['mrev'] - x['ce'] - var - fix + oth
        chk(f'站点月度趋势② {j + 1}月 净利＝矩阵净利润', net, x['np'])
        for col_, w in zip('BCDEFG', (x['mrev'], x['ce'], var, fix, oth, net)):
            chk(f'站点月度趋势② {j + 1}月 {col_}', qs[f'{col_}{r2}'].value, w)
        for jj, w in enumerate((x['mrev'], x['ce'], var, fix, oth, net)):
            yearly2[jj] += w
    rt1, rt2 = ROWS['qs_total1'], ROWS['qs_total2']
    chk('站点月度趋势① 全年 B', qs[f'B{rt1}'].value, sums['kwh'])
    o_all = '' if sums['kb'] <= 0 else (sums['kb'] - sums['kwhb']) / sums['kb']
    if o_all == '':
        chk('站点月度趋势① 全年 O 空', blank(qs[f'O{rt1}'].value), True, 0)
    else:
        chk('站点月度趋势① 全年 O', qs[f'O{rt1}'].value, o_all)
    chk('站点月度趋势① 全年 E', qs[f'E{rt1}'].value, sums['mrev'])
    chk('站点月度趋势① 全年 F', qs[f'F{rt1}'].value, sums['mgp'])
    h_all = rdiv(sums['hrs'], sums['ghrs'])
    if h_all == '':
        chk('站点月度趋势① 全年 H 空', blank(qs[f'H{rt1}'].value), True, 0)
    else:
        chk('站点月度趋势① 全年 H', qs[f'H{rt1}'].value, h_all)
    wm = sum(onl) / len(onl) if onl else ''
    if wm == '':
        chk('站点月度趋势① 全年 M 空', blank(qs[f'M{rt1}'].value), True, 0)
    else:
        chk('站点月度趋势① 全年 M', qs[f'M{rt1}'].value, wm)
    if flts:
        chk('站点月度趋势① 全年 N', qs[f'N{rt1}'].value, sum(flts))
    for jj, col_ in enumerate('BCDEFG'):
        chk(f'站点月度趋势② 全年 {col_}', qs[f'{col_}{rt2}'].value, yearly2[jj])


def compare_order(wb, m, chk):
    from order114 import STc, OBc
    ot = wb[OT]
    for i in range(1, N_MON + 1):
        rr = OB0 + i - 1
        pm = m.pm.get(i)
        if not pm or not m.has.get(i):
            chk(f'平台统计 {i} 空', blank(ot[f'{STc["tot"]}{rr}'].value), True, 0)
            continue
        cols = m.pcols[i]
        u = m.pu.get(i, {})
        want = {'piles': pm['piles'], 'n': pm['n'], 'kwh': pm['kwh'], 'fe': pm['fe'], 'fs': pm['fs'], 'tot': pm['tot'],
                'disc': round(pm['fe'] + pm['fs'] - pm['tot'], 2), 'utot': u.get('tot') or ''}
        want['guns'] = pm['guns'] if 'guns' in cols else ''
        tou = pm['tou']
        for j in range(1, 5):
            want[f'k{j}'] = pm[f'k{j}'] if tou else ''
        want['kgap'] = pm['kwh'] - sum(pm[f'k{j}'] for j in range(1, 5)) if tou else ''
        want['hrs'] = pm['hrs'] if 'hrs' in cols else ''
        want['ghrs'] = pm['ghrs'] if 'ghrs' in cols else ''
        want['util'] = pm['hrs'] / pm['ghrs'] if pm['ghrs'] > 0 else ''
        want['off'] = pm['off'] if 'stat' in cols else ''
        for k_, w in want.items():
            got = ot[f'{STc[k_]}{rr}'].value
            if w == '':
                chk(f'平台统计 {i} {k_} 空', blank(got), True, 0)
            else:
                chk(f'平台统计 {i} {k_}', got, w)
        tip = ot[f'{STc["tip"]}{rr}'].value or ''
        if pm['dup']:
            chk(f'平台统计 {i} 提示贴了两行', '不止一行' in tip, True, 0)
    oj = wb[OJ]
    for k, (n, a) in T_ORDER_MAP().items():
        rr = OB0 + k - 1
        rows = [d for (kk, ii), d in m.pk.items() if kk == k]
        S = lambda key: sum(d[key] for d in rows)
        want = {'skwh': S('kwh'), 'sfe': S('fe'), 'sfs': S('fs'), 'samt': S('tot')}
        want.update({f'sj{j}': S(f'k{j}') for j in range(1, 5)})
        want['sutil'] = S('hrs') / S('ghrs') if S('ghrs') > 0 else ''
        for k_, w in want.items():
            got = oj[f'{OBc[k_]}{rr}'].value
            if w == '':
                chk(f'平台基础资料 {k} {k_} 空', blank(got), True, 0)
            else:
                chk(f'平台基础资料 {k} {k_}', got, w)


def T_ORDER_MAP():
    import tdata114 as T
    return T.ORDER_MAP
