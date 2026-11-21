"""A091 test: compare the recalculated merged copy (all three books) with tmodel91, cell by cell."""
import datetime as dt

from layout91 import *
import tmodel91 as TM
from tmodel91 import N, isnum, tr, ser, unser, r2


class Check:
    def __init__(self):
        self.ok = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.005):
        g = '' if got is None else got
        w = '' if want is None else want
        if isinstance(g, dt.datetime):
            g = ser(g.date())
        if isinstance(w, dt.date) and not isinstance(w, dt.datetime):
            w = ser(w)
        if isnum(w) or isnum(g):
            gv = g if isnum(g) else (0 if g == '' else None)
            wv = w if isnum(w) else (0 if w == '' else None)
            good = gv is not None and wv is not None and abs(gv - wv) <= tol + 1e-9 * max(abs(gv), abs(wv))
            # '' and 0 are not the same where a list shows "" for an empty line
            if good and ((g == '' and isnum(w) and abs(w) > tol) or (w == '' and isnum(g) and abs(g) > tol)):
                good = False
        else:
            good = tr(g) == tr(w)
        if good:
            self.ok += 1
        else:
            self.bad.append((what, got, want))
        return good


def named(wb, name):
    dn = wb.defined_names[name]
    (sheet, ref), = list(dn.destinations)
    cells = wb[sheet][ref.replace('$', '')]
    if not isinstance(cells, tuple):
        return cells.value
    return [c.value for row in cells for c in (row if isinstance(row, tuple) else (row,))]


def compare(wb, M, ck=None):
    ck = ck or Check()
    col = lambda name: named(wb, name)
    # ---------------------------------------------------------------- 入库计算
    keys = ['d', 'k', 'amt', 'fr', 'drv', 'pt', 'pf', 'pc', 'dk', 'dkey', 'fkey']
    C = {k: col('rk_' + k) for k in keys}
    for i, r in enumerate(M.rk):
        for k in keys:
            ck.eq(f'入库计算 {k} 第{R0 + i}行', C[k][i], r[k])
    for i in range(len(M.rk), min(len(M.rk) + 3, N_RK)):
        ck.eq(f'入库计算 空行 pc {R0 + i}', C['pc'][i], 0)
        ck.eq(f'入库计算 空行 dk {R0 + i}', C['dk'][i], TM.BIGV)
    # ---------------------------------------------------------------- 库存计算
    keys = ['ok', 'party', 'ct0', 'rule', 'q0', 'c0', 'f0', 'bq', 'bc', 'bf', 'inq', 'inc', 'inf', 'outq', 'outc', 'outf', 'eq', 'ec',
            'ef', 'yq', 'iq_d', 'it_d', 'it_p', 'ifw_p', 'oq_d', 'heat', 's', 'f1', 'f2', 'f3', 'f4', 'f5']
    C = {k: col('kc_' + k) for k in keys}
    for i, kc in enumerate(M.kc):
        for k in keys:
            want = kc[k]
            if k in ('q0', 'c0', 'f0') and not kc['ok']:
                want = 0
            if k == 'party' and not kc['ok']:
                want = 0
            ck.eq(f'库存计算 {k} {kc["name"]}#{i + 1}', C[k][i], want)
    # ---------------------------------------------------------------- 出库计算
    keys = ['e', 'b', 'k', 'q', 'typ', 'ok', 'ccost', 'cfrt', 'neg', 'pc']
    C = {k: col('ck_' + k) for k in keys}
    dd = col('ck_dd')
    for i, x in enumerate(M.ck):
        for k in keys:
            ck.eq(f'出库计算 {k} 第{R0 + i}行', C[k][i], x[k])
        ck.eq(f'出库计算 dd 第{R0 + i}行', dd[i], x['dd'])
    # ---------------------------------------------------------------- 批次计算
    keys = ['used', 'date', 'ship', 'cd', 'lie', 'cus2', 'cus_i', 'ctr2', 'typ', 'label', 'xg', 'qty', 'cc', 'cf', 'rw', 'tk', 'sq',
            'st', 'rev', 'rail', 'stn', 'cost', 'gp', 'loss', 'skey', 'skey2', 'f_sh', 'f_rb', 'f_ls']
    C = {k: col('批次_' + k) for k in keys}
    for i, P in enumerate(M.pc):
        for k in keys:
            ck.eq(f'批次 {k} 第{i + 1}批 {P.get("label")}', C[k][i], P[k])
    for i in range(len(M.pc), min(len(M.pc) + 3, N_PC)):
        ck.eq(f'批次 空行 used {i + 1}', C['used'][i], 0)
    keys = ['e', 'bi', 'first', 'pc']
    C = {k: col('xgj_' + k) for k in keys}
    for j, x in enumerate(M.xgj):
        for k in keys:
            ck.eq(f'销售计算 {k} 第{R0 + j}行', C[k][j], x[k])
    # ---------------------------------------------------------------- 资金
    keys = ['e', 'd', 'a', 'cat', 't', 'it', 'p', 'pe', 'inc', 'out', 'net', 'cls', 'key', 'err']
    C = {k: col('zc_' + k) for k in keys}
    for i, z in enumerate(M.zc):
        for k in keys:
            ck.eq(f'资金计算 {k} 第{R0 + i}行', C[k][i], z[k])
    keys = ['e', 'd', 'p', 'tt', 'amt', 'err', 'key']
    C = {k: col('zt_' + k) for k in keys}
    for i, z in enumerate(M.zt):
        for k in keys:
            ck.eq(f'往来调整计算 {k} 第{R0 + i}行', C[k][i], z[k])
    keys = ['p', 'it', 'amt', 'err']
    C = {k: col('zq_' + k) for k in keys}
    for i, z in enumerate(M.zq):
        for k in keys:
            ck.eq(f'期初往来计算 {k} 第{R0 + i}行', C[k][i], z[k])
    for pre in ('jx', 'xx'):
        C = {k: col(f'{pre}_{k}') for k in ('party_i', 'use', 'date_u', 'total', 'err')}
        for i, f in enumerate(M.invoices(pre)):
            j = i + 1                                     # row R0 is the pasted header
            for k in ('party_i', 'use', 'date_u', 'total', 'err'):
                ck.eq(f'{pre}发票 {k} 第{R0 + j}行', C[k][j], f[k])
    # ---------------------------------------------------------------- 往来底稿
    keys = ['ok', 'cls', 'h0', 'o0', 'l0', 'np0', 'ni0', 'hm', 'hy', 'hb', 'om', 'oy', 'lm', 'ly', 'sale_m', 'buy_m', 'fee_m', 'cash_m',
            'adj_m', 'sale_c', 'buyinv_c', 'jx_c', 'xx_c', 'np', 'ni', 'due']
    C = {k: col('wd_' + k) for k in keys}
    n = len(M.wd) - 1
    from rbase91 import PU
    for i, w in enumerate(M.wd):
        row = i if i < n else PU - 1
        for k in keys:
            want = w[k]
            if k in ('o0', 'l0', 'np0', 'ni0', 'h0', 'om', 'oy', 'lm', 'ly') and not w['ok']:
                want = 0
            ck.eq(f'往来底稿 {k} {w["name"]}#{i + 1}', C[k][row], want)
    for i in range(n, min(n + 3, PU - 1)):
        ck.eq(f'往来底稿 空行 hm {i + 1}', C['hm'][i], 0)
    # ---------------------------------------------------------------- 月度底稿
    keys = ['ms', 'me', 'y', 'mo', 'rev', 'coal', 'frt', 'rail', 'stn', 'loss', 'cadj', 'cost', 'gp'] + \
        [f'pl{k}' for k in range(1, len(PL_ITEMS) + 1)] + ['profit', 'qty', 'nb']
    C = {k: col('md_' + k) for k in keys}
    for m, r in enumerate(M.md):
        for k in keys:
            ck.eq(f'月度底稿 {k} 第{m + 1}月', C[k][m], r[k])
    # ---------------------------------------------------------------- 资产负债表
    from report91a import BS_ASSET, BS_LIAB, BS0
    ws = wb[BSS]
    for j, k in enumerate(BS_ASSET):
        ck.eq(f'资产负债表 {k} 月末', ws[f'B{BS0 + j}'].value, M.bs_m[k])
        ck.eq(f'资产负债表 {k} 年初', ws[f'C{BS0 + j}'].value, M.bs_y[k])
    for j, k in enumerate(BS_LIAB):
        ck.eq(f'资产负债表 {k} 月末', ws[f'F{BS0 + j}'].value, M.bs_m[k])
        ck.eq(f'资产负债表 {k} 年初', ws[f'G{BS0 + j}'].value, M.bs_y[k])
    ck.eq('资产负债表核对 月末（应该是 0）', named(wb, '资产核对月末'), 0)
    ck.eq('资产负债表核对 年初（应该是 0）', named(wb, '资产核对年初'), 0)
    ck.eq('模型自己的资产负债表核对 月末', M.bs_m['chk'], 0)
    ck.eq('模型自己的资产负债表核对 年初', M.bs_y['chk'], 0)
    ck.eq('开账倒算', named(wb, '开账倒算'), M.opening_ret())
    # ---------------------------------------------------------------- 利润表
    from report91a import PL_LINES, PL_ROW
    ws = wb[PLS]
    tp = lambda r: r['gp'] - r['pl4'] - r['pl1'] - r['pl2'] - r['pl3'] + r['pl5'] + r['pl6'] - r['pl7']
    for k, label, _t in PL_LINES:
        rr = PL_ROW[k]
        if k == 'tp':
            mv = tp(M.md[M.selk - 1]) if 1 <= M.selk <= NM else 0
            yv = sum(tp(r) for r in M.md if r['y'] == M.year and r['mo'] <= M.month)
        else:
            mv, yv = M.mval(k, M.selk), M.year_sum(k)
        ck.eq(f'利润表 {label} 本月', ws[f'C{rr}'].value, mv)
        ck.eq(f'利润表 {label} 本年', ws[f'D{rr}'].value, yv)
        for m in range(1, 13):
            km = M.year * 12 + m - M.openmi + 1
            if 1 <= km <= NM and m <= M.month:
                w = tp(M.md[km - 1]) if k == 'tp' else M.md[km - 1][k]
            else:
                w = ''
            ck.eq(f'利润表 {label} {m}月', ws.cell(rr, 4 + m).value, w)
    # ---------------------------------------------------------------- 首页
    ws = wb[HOME]
    for j, k in enumerate(['rev', 'cost', 'gp', 'profit', 'qty']):
        ck.eq(f'首页 {k} 本月', ws[f'B{7 + j}'].value, M.mval(k, M.selk))
        ck.eq(f'首页 {k} 本年', ws[f'C{7 + j}'].value, M.year_sum(k))
    for j, k in enumerate(['cash', 'inv', 'ship', 'ar', 'ap', 'pre', 'adv', 'ta']):
        ck.eq(f'首页 月末 {k}', ws[f'B{14 + j}'].value, M.bs_m[k])
    red, orange = sjj_counts(M)
    ck.eq('首页 资产负债表核对 月末', ws['B24'].value, 0)
    ck.eq('首页 资产负债表核对 年初', ws['B25'].value, 0)
    ck.eq('首页 红字', ws['B26'].value, red)
    ck.eq('首页 橙字', ws['B27'].value, orange)
    ck.eq('数据检查 红字合计', named(wb, '数据检查红'), red)
    ck.eq('数据检查 橙字合计', named(wb, '数据检查橙'), orange)
    # ---------------------------------------------------------------- 问题清单 counts
    ws = wb[WT]
    want = wt_counts(M)
    for j, (sh, text, cnt) in enumerate(want):
        r = 4 + j
        ck.eq(f'问题清单 {sh} {text}', ws[f'C{r}'].value, cnt)
    # ---------------------------------------------------------------- 客户利润 ①②
    khl(wb, M, ck)
    # ---------------------------------------------------------------- 对账单
    stmt_customer(wb, M, ck)
    stmt_supplier(wb, M, ck)
    # ---------------------------------------------------------------- 进销存汇总表, the other pages
    hz(wb, M, ck)
    pages(wb, M, ck)
    dz(wb, M, ck)
    return ck


def dz(wb, M, ck):
    """供应商对账 ① by 到场日期 ② by 发货日期 ③ the trucks of one day (开账以前的车也算)"""
    from jxc91c import DZ1_0, DZ2_0, DZ3_0
    ws = wb[DZ]
    sup, a, b, day = M.view['dz']
    k = TM.idx(sup, M.gy_name)
    hi = ser(b) if b else M.E
    lo = ser(a) if a else ser(dt.date(unser(hi).year, unser(hi).month, 1))
    ndays = max(0, min(N_DAYS, hi - lo + 1))
    one = ser(day) if day else hi
    rows = M.rk
    raw = [r.get('raw', {}) for r in rows]
    for j in range(1, N_DAYS + 1):
        r = DZ1_0 + j - 1
        if k == 0 or j > ndays:
            ck.eq(f'供应商对账 ① 空行 {r}', ws[f'A{r}'].value, '')
            continue
        dd = lo + j - 1
        key = k * 100000 + dd
        sel = [x for x in rows if x['dkey'] == key]
        fw = sum(N(x['fw']) for x in sel)
        want = dict(A=dd, B=len(sel), C=fw, D=sum(N(x['gw']) for x in sel), F=sum(x['amt'] for x in sel),
                    H=sum(x['fr'] for x in sel), I='开账以前' if dd < M.open else '')
        want['E'] = want['D'] - want['C']
        want['G'] = want['F'] / fw if fw else ''
        for c_, v in want.items():
            ck.eq(f'供应商对账 ① {c_} {unser(dd)}', ws[f'{c_}{r}'].value, v)
        r2_ = DZ2_0 + j - 1
        sent = [x for x in M.D['sent'] if x[1] == sup and ser(dt.date.fromisoformat(x[0])) == dd]
        f_sel = [x for x in rows if x['fkey'] == key]
        cars = sum(x[2] for x in sent)
        want = dict(A=dd, B=cars, C=sum(x[3] for x in sent), D=len(f_sel), E=sum(1 for x in f_sel if x['dkey'] == key),
                    F=sum(1 for x in f_sel if x['dkey'] == key + 1), H=sum(N(x['fw']) for x in f_sel))
        want['G'] = want['D'] - want['E'] - want['F']
        want['I'] = cars - want['D'] if cars else ''
        for c_, v in want.items():
            ck.eq(f'供应商对账 ② {c_} {unser(dd)}', ws[f'{c_}{r2_}'].value, v)
    trucks = [x for x in rows if k and x['dkey'] == k * 100000 + one]
    for j, x in enumerate(trucks):
        r = DZ3_0 + j
        g = x['raw']
        for c_, v in dict(A=j + 1, B=g.get('no'), D=N(g.get('fw')), E=N(g.get('gw')), I=x['amt'], K=x['fr']).items():
            ck.eq(f'供应商对账 ③ {c_} {j + 1}', ws[f'{c_}{r}'].value, v)
    ck.eq('供应商对账 ③ 完了', ws[f'A{DZ3_0 + len(trucks)}'].value, '')


def pages(wb, M, ck):
    from report91b import N_AR, N_AP
    from report91c import N_FP
    wd = M.wd[:-1]
    st12 = lambda P: 1 <= P['st'] <= 2
    # ---- 应收账款
    ws = wb[YSZ]
    ar = [i for i, w in enumerate(wd, 1) if w['ok'] and w['t'] == 1 and any(abs(w[k]) > 0.005 for k in ('hb', 'hm', 'sale_m', 'cash_m'))]
    for j, i in enumerate(ar):
        r, w = 6 + j, wd[i - 1]
        est = sum(P['rev'] for P in M.pc if P['cus_i'] == i and P['st'] == 2 and P['cd'] <= M.m1)
        want = dict(A=w['name'], B=w['hb'], C=w['sale_m'], D=w['cash_m'], E=w['adj_m'],
                    F=w['hm'] - w['hb'] - w['sale_m'] + w['cash_m'] - w['adj_m'], G=w['hm'], H=est, I=w['due'], J=M.wl_days[i - 1])
        for c_, v in want.items():
            ck.eq(f'应收账款 {c_} {w["name"]}', ws[f'{c_}{r}'].value, v)
    if len(ar) < N_AR:
        ck.eq('应收账款 清单完了', ws[f'A{6 + len(ar)}'].value, '')
    ck.eq('应收账款 合计期末', ws['G5'].value, sum(wd[i - 1]['hm'] for i in ar))
    ck.eq('应收账款 合计 = 资产负债表应收－预收', ws['G5'].value, M.bs_m['ar'] - M.bs_m['adv'])
    # ---- 应付账款
    ws = wb[YFZ]
    ap = [i for i, w in enumerate(wd, 1) if w['ok'] and w['t'] != 1 and
          (abs(w['hb']) > 0.005 or abs(w['hm']) > 0.005 or abs(w['buy_m'] + w['fee_m']) > 0.005 or abs(w['cash_m']) > 0.005)]
    for j, i in enumerate(ap):
        r, w = 6 + j, wd[i - 1]
        want = dict(A=w['name'], B=WL_TYPES[w['t'] - 1] if w['t'] else '', C=-w['hb'], D=w['buy_m'], E=w['fee_m'], F=-w['cash_m'],
                    G=w['adj_m'], H=-w['hm'] + w['hb'] - w['buy_m'] - w['fee_m'] - w['cash_m'] + w['adj_m'], I=-w['hm'], J=w['np'])
        for c_, v in want.items():
            ck.eq(f'应付账款 {c_} {w["name"]}', ws[f'{c_}{r}'].value, v)
    if len(ap) < N_AP:
        ck.eq('应付账款 清单完了', ws[f'A{6 + len(ap)}'].value, '')
    ck.eq('应付账款 合计期末', ws['I5'].value, sum(-wd[i - 1]['hm'] for i in ap))
    ck.eq('应付账款 合计 = 资产负债表应付－预付', ws['I5'].value, M.bs_m['ap'] - M.bs_m['pre'])
    # ---- 运费跟踪
    ws = wb[YFG]
    y1 = ser(dt.date(M.year, 1, 1))
    for i, name in enumerate(M.pt_name, 1):
        r = 4 + i
        pty = M.pt_party[i - 1]
        inm = [x for x in M.rk if x['pf'] == i and M.m0 <= x['dk'] <= M.m1]
        want = dict(A=name, B=len(inm), C=sum(x['fr'] for x in inm), D=sum(x['drv'] for x in inm),
                    E=sum(x['fr'] - x['drv'] for x in inm), F=sum(1 for x in inm if x['pc'] == 52),
                    G=-sum(z['net'] for z in M.zc if pty and z['p'] == pty and 1 <= z['cls'] <= 2 and M.m0 <= z['d'] <= M.m1),
                    H=sum(f['total'] for f in M.invoices('jx') if pty and f['party_i'] == pty and f['use'] and M.m0 <= f['date_u'] <= M.m1),
                    I=-wd[pty - 1]['hm'] if pty else '', J=wd[pty - 1]['np'] if pty else '',
                    K=sum(x['fr'] for x in M.rk if x['pf'] == i and y1 <= x['dk'] <= M.m1))
        for c_, v in want.items():
            ck.eq(f'运费跟踪 {c_} {name}', ws[f'{c_}{r}'].value, v)
    r = 5 + N_PT + 1
    ck.eq('运费跟踪 没填平台的运费', ws[f'C{r}'].value, sum(x['fr'] for x in M.rk if x['pf'] <= 0 and M.m0 <= x['dk'] <= M.m1))
    # ---- 发票跟踪
    ws = wb[FPG]
    jx = [i for i, w in enumerate(wd, 1) if w['ok'] and w['t'] != 1 and any(abs(w[k]) > 0.005 for k in ('np', 'jx_c', 'buyinv_c'))]
    for j, i in enumerate(jx):
        w = wd[i - 1]
        for c_, v in dict(A=w['name'], B=w['np0'], C=w['buyinv_c'], D=w['jx_c'], E=w['np']).items():
            ck.eq(f'发票跟踪 进项 {c_} {w["name"]}', ws[f'{c_}{7 + j}'].value, v)
    rf2 = 5 + N_FP + 4
    xx = [i for i, w in enumerate(wd, 1) if w['ok'] and any(abs(w[k]) > 0.005 for k in ('ni', 'xx_c', 'sale_c'))]
    for j, i in enumerate(xx):
        w = wd[i - 1]
        for c_, v in dict(A=w['name'], B=w['ni0'], C=w['sale_c'], D=w['xx_c'], E=w['ni']).items():
            ck.eq(f'发票跟踪 销项 {c_} {w["name"]}', ws[f'{c_}{rf2 + 2 + j}'].value, v)
    # ---- 资金报表
    ws = wb[ZJR]

    def abal(i, X):
        a = M.acc[i - 1]
        return a['open'] + sum(z['net'] for z in M.zc if z['a'] == i and 1 <= z['cls'] <= 10 and M.open <= z['d'] <= X) - \
            sum(z['net'] for z in M.zc if z['pe'] == i and z['cls'] == 9 and M.open <= z['d'] <= X)
    for i, a in enumerate(M.acc, 1):
        r = 4 + i
        if not a['ok']:
            ck.eq(f'资金报表 重复的账户 {r}', ws[f'A{r}'].value, '')
            continue
        per = lambda lo: [z for z in M.zc if z['a'] == i and 1 <= z['cls'] <= 10 and lo < z['d'] <= M.m1]
        want = dict(A=a['name'], B=abal(i, M.mb), C=sum(z['inc'] for z in per(M.mb)), D=sum(z['out'] for z in per(M.mb)),
                    E=-sum(z['net'] for z in M.zc if z['pe'] == i and z['cls'] == 9 and M.mb < z['d'] <= M.m1),
                    F=abal(i, M.m1), G=sum(z['inc'] for z in per(M.y0)), H=sum(z['out'] for z in per(M.y0)))
        for c_, v in want.items():
            ck.eq(f'资金报表 {c_} {a["name"]}', ws[f'{c_}{r}'].value, v)
    ck.eq('资金报表 月末合计＝货币资金', ws[f'F{5 + N_ACC}'].value, M.bs_m['cash'])
    rz2 = 5 + N_ACC + 3
    for i, c in enumerate(M.cat, 1):
        rr = rz2 + i
        if not c['ok']:
            continue
        per = lambda lo: [z for z in M.zc if z['cat'] == i and z['cls'] < 11 and lo < z['d'] <= M.m1]
        want = dict(A=c['name'], C=sum(z['inc'] for z in per(M.mb)), D=sum(z['out'] for z in per(M.mb)),
                    E=sum(z['inc'] for z in per(M.y0)), F=sum(z['out'] for z in per(M.y0)))
        for c_, v in want.items():
            ck.eq(f'资金报表 类别 {c_} {c["name"]}', ws[f'{c_}{rr}'].value, v)
    rr = rz2 + N_CAT + 1
    ck.eq('资金报表 待查 本月收入', ws[f'C{rr}'].value, sum(z['inc'] for z in M.zc if z['cls'] == 10 and M.mb < z['d'] <= M.m1))
    ck.eq('资金报表 待查 本年支出', ws[f'F{rr}'].value, sum(z['out'] for z in M.zc if z['cls'] == 10 and M.y0 < z['d'] <= M.m1))
    # ---- 费用明细
    ws = wb[FYM]
    tot_all = 0
    for i, c in enumerate(M.cat, 1):
        r = 4 + i
        show = c['ok'] and c['t'] in (CT['费用'], CT['其他收入'])
        ck.eq(f'费用明细 名称 {r}', ws[f'A{r}'].value, c['name'] if show else '')
        if not show:
            continue
        tot = 0
        for m in range(1, 13):
            lo, hi = ser(dt.date(M.year, m, 1)), ser(TM.eom(M.year, m))
            v = -sum(z['net'] for z in M.zc if z['cat'] == i and z['cls'] < 11 and lo <= z['d'] <= hi and z['d'] >= M.open)
            tot += v
            ck.eq(f'费用明细 {c["name"]} {m}月', ws.cell(r, 2 + m).value, v)
        ck.eq(f'费用明细 {c["name"]} 本年', ws[f'O{r}'].value, tot)
        tot_all += tot
    ck.eq('费用明细 合计 本年', ws['O4'].value, tot_all)
    # ---- 结转
    ws = wb[JZ]
    f4 = [kc for kc in M.kc if kc['f4']]
    for j, kc in enumerate(f4):
        r = 6 + j
        for c_, v in dict(A=kc['name'], B=kc['eq'], D=kc['ec'], F=kc['ef']).items():
            ck.eq(f'结转 库存 {c_} {kc["name"]}', ws[f'{c_}{r}'].value, v)
    n1, n2 = cap(150, 30), cap(300, 40)
    rj2 = 5 + n1 + 3
    for j in range(1, min(n2, len(wd)) + 1):
        w = wd[j - 1]
        show = w['ok'] and any(abs(w[k]) > 0.005 for k in ('hm', 'om', 'lm', 'np', 'ni'))
        r = rj2 + j
        ck.eq(f'结转 往来 名称 {r}', ws[f'A{r}'].value, w['name'] if show else '')
        if show:
            item = ('应收账款' if w['hm'] >= 0 else '预收账款') if w['cls'] == 1 else ('预付账款' if w['hm'] >= 0 else '应付账款')
            for c_, v in dict(B=item, C=abs(w['hm']), D=w['om'], E=w['lm'], F=w['np'], G=w['ni']).items():
                ck.eq(f'结转 往来 {c_} {w["name"]}', ws[f'{c_}{r}'].value, v)
    # ---- 损耗表 ①
    from jxc91c import SH1_0, RB1_0, RB2_0
    ws = wb[SH]
    sh = [P for P in M.pc if P['f_sh']]
    for j, P in enumerate(sh):
        r = SH1_0 + j
        loss = P['loss']
        want = dict(A=P['date'], B=P['ship'], C=P['lie'], D=P['cus2'], E=P['qty'], F=P['tk'], G=P['rw'], H=loss,
                    I=(loss / P['qty']) if (loss != '' and P['qty']) else '',
                    J=(P['ccf'] / P['qty']) if P['qty'] else '',
                    K=r2(loss * P['ccf'] / P['qty']) if (loss != '' and P['qty']) else '',
                    L=(P['tk'] - P['rw']) if (isnum(P['tk']) and isnum(P['rw'])) else '')
        for c_, v in want.items():
            ck.eq(f'损耗表 {c_} {P["label"]}', ws[f'{c_}{r}'].value, v, 0.006 if c_ in 'IJ' else 0.005)
    # ---- 库存日报 ② (suppliers with stock or moves on the 截止 day, by 煤种)
    ws = wb[RB]
    kinds = M.kinds + [''] * (N_MZ - len(M.kinds))
    def kind_i(kc):
        if not kc['ok']:
            return 0
        k = TM.idx(kc['kind'], kinds) if kc['kind'] else 0
        return k or N_MZ + 1
    f5 = sorted([(kind_i(kc) * 1000 + i, kc) for i, kc in enumerate(M.kc, 1) if kc['f5']], key=lambda t: t[0])
    for j, (_k, kc) in enumerate(f5):
        r = RB2_0 + j
        val = kc['ec'] + kc['ef']
        want = dict(A=kc['kind'] or '（没填煤种）', B=kc['name'], C=kc['yq'], D=kc['it_d'], E=kc['iq_d'], F=kc['oq_d'], G=kc['eq'],
                    H=(val / kc['eq']) if abs(kc['eq']) > 0.005 else '', I=val)
        for c_, v in want.items():
            ck.eq(f'库存日报 ② {c_} {kc["name"]}', ws[f'{c_}{r}'].value, v)
    ck.eq('库存日报 ② 合计', ws[f'A{RB2_0 + len(f5)}'].value, '合计')
    # ① by 煤种
    groups = {}
    for kc in M.kc:
        ki = kind_i(kc)
        if ki:
            groups.setdefault(ki, []).append(kc)
    act = [ki for ki in range(1, N_MZ + 2) if any(abs(kc[x]) > 0.005 for kc in groups.get(ki, []) for x in ('eq', 'iq_d', 'oq_d', 'inq', 'outq'))
           or any(kc['it_d'] for kc in groups.get(ki, []))]
    for j, ki in enumerate(act):
        r = RB1_0 + j
        g = groups.get(ki, [])
        name = kinds[ki - 1] if ki <= N_MZ else '（其他）'
        want = dict(A=name, B=sum(kc['yq'] for kc in g), C=sum(kc['it_d'] for kc in g), D=sum(kc['iq_d'] for kc in g),
                    E=sum(kc['oq_d'] for kc in g), F=sum(kc['eq'] for kc in g), G=sum(kc['ec'] + kc['ef'] for kc in g),
                    H=sum(kc['inq'] for kc in g), I=sum(kc['outq'] for kc in g))
        for c_, v in want.items():
            ck.eq(f'库存日报 ① {c_} {name}', ws[f'{c_}{r}'].value, v)
    ck.eq('库存日报 ① 合计', ws[f'A{RB1_0 + len(act)}'].value, '合计')


def wt_counts(M):
    out = []
    for code, t in sorted(RK_CODES.items(), key=lambda kv: (kv[0] < 0, kv[0])):
        out.append((RK, t, sum(1 for r in M.rk if r['pc'] == code)))
    for code, t in sorted(CK_CODES.items()):
        out.append((CK, t, sum(1 for x in M.ck if x['pc'] == code)))
    for code, t in sorted(XG_CODES.items()):
        out.append((XG, t, sum(1 for x in M.xgj if x['pc'] == code)))
    out += [
        (JC, '开账日期没填', 0),
        (JC, '火车运费付给', 0 if M.rail_p() else 1),
        (JC, '站台服务费付给', 0 if M.stn_p() else 1),
        (JC, '运输平台的结算单位不在往来单位', sum(1 for n, p in zip(M.pt_name, M.pt_party) if n and p == 0)),
        (GY, '供应商名字重复', sum(1 for kc in M.kc if kc['name'] and not kc['ok'])),
        (GY, '结算单位不在往来单位', sum(1 for kc in M.kc if kc['ok'] and kc['party'] == 0)),
        (WL, '名字重复', sum(M.wl_dup)),
        (WL, '没填类型', sum(1 for n, t in zip(M.wl_name, M.wl_t) if n and t == 0)),
        (QK, '供应商不在供应商表里', sum(q['bad'] for q in M.qk)),
        (HZ, '截止日期库存是负数', sum(1 for kc in M.kc if kc['ok'] and kc['eq'] < -0.005)),
    ]
    return out


def sjj_counts(M):
    wt = wt_counts(M)
    colors = ([('红' if 0 < c < 50 else ('橙' if c >= 50 else '灰')) for c, _t in sorted(RK_CODES.items(), key=lambda kv: (kv[0] < 0, kv[0]))]
              + ['红' if c < 50 else '橙' for c in sorted(CK_CODES)] + ['红' if c < 50 else '橙' for c in sorted(XG_CODES)]
              + ['红'] * 9 + ['橙'])
    colors = colors[:len(wt)]
    wt_colors = colors[:-1] + ['橙']
    # the 基础资料 / 供应商 / 往来单位 rows: 红 except 往来单位 没填类型 (橙) and the last (橙)
    fixed = ['红', '红', '红', '红', '红', '红', '红', '橙', '红', '橙']
    wt_colors = colors[:len(wt) - 10] + fixed
    jxc_red = sum(c for (_s, _t, c), col_ in zip(wt, wt_colors) if col_ == '红')
    zc_err = sum(z['err'] for z in M.zc)
    zt_err = sum(z['err'] for z in M.zt)
    zq_err = sum(z['err'] for z in M.zq)
    fp_err = sum(f['err'] for f in M.invoices('jx')) + sum(f['err'] for f in M.invoices('xx'))
    pu = 1 if abs(M.wd[-1]['hm']) > 0.005 else 0
    unpriced = sum(1 for P in M.pc if P['st'] == 3 and P['typ'] == 1)
    est = sum(1 for P in M.pc if P['st'] == 2)
    bs = (1 if abs(M.bs_m['chk']) > 0.005 else 0) + (1 if abs(M.bs_y['chk']) > 0.005 else 0)
    return jxc_red + zc_err + zt_err + zq_err + pu + bs, fp_err + unpriced + est


def khl(wb, M, ck):
    """客户利润 ① 本月 ② 本年: customers with a batch (any status) in 选年, in 往来单位 order"""
    from report91a import KH_COLS, N_KHL
    ws = wb[KHL]
    custs = [i for i, w in enumerate(M.wd[:-1], 1)
             if w['ok'] and any(P['cus_i'] == i and M.year == unser(P['cd']).year for P in M.pc if P['cd'] > 0)]
    blocks = [(6, M.m0, M.m1), (6 + N_KHL + 1 + 3, ser(dt.date(M.year, 1, 1)), M.m1)]
    for r_first, lo, hi in blocks:
        r_hdr = r_first - 1
        for j in range(0, N_KHL + 1):
            r = r_hdr + 1 + j
            if j >= 1:
                if j > len(custs):
                    ck.eq(f'客户利润 空行 {r}', ws[f'A{r}'].value, '')
                    continue
                p = custs[j - 1]
                sel = [P for P in M.pc if P['cus_i'] == p]
                ck.eq(f'客户利润 名称 {r}', ws[f'A{r}'].value, M.wd[p - 1]['name'])
            else:
                sel = [P for P in M.pc if P['used']]
            sel = [P for P in sel if 1 <= P['st'] <= 2 and lo <= P['cd'] <= hi]
            who = custs[j - 1] if j >= 1 else None
            adj = -sum(t['amt'] for t in M.zt if t['tt'] == 1 and not t['err'] and lo <= t['d'] <= hi and (who is None or t['p'] == who))
            vals = dict(n=len(sel), qty=sum(P['qty'] for P in sel), rev=sum(P['rev'] for P in sel), cc=sum(P['cc'] for P in sel),
                        cf=sum(P['cf'] for P in sel), rail=sum(P['rail'] for P in sel), stn=sum(P['stn'] for P in sel), adj=adj,
                        gp=sum(P['gp'] for P in sel) + adj, est=sum(P['rev'] for P in sel if P['st'] == 2))
            vals['gpr'] = vals['gp'] / vals['rev'] if vals['rev'] else ''
            vals['gpt'] = vals['gp'] / vals['qty'] if vals['qty'] else ''
            for c_, h, k in KH_COLS:
                ck.eq(f'客户利润 {h} {r}', ws[f'{c_}{r}'].value, vals[k], 0.005 if k not in ('gpr',) else 1e-6)
    # ③ every month's gross profit of this year
    r3 = 5 + N_KHL + 1 + 3 + N_KHL + 1 + 3
    for j in range(0, len(custs) + 1):
        rr = r3 + 1 + j
        who = custs[j - 1] if j >= 1 else None
        tot = 0
        for m in range(1, 13):
            lo, hi = ser(dt.date(M.year, m, 1)), ser(TM.eom(M.year, m))
            g = sum(P['gp'] for P in M.pc if (P['used'] if who is None else P['cus_i'] == who) and 1 <= P['st'] <= 2 and lo <= P['cd'] <= hi)
            g -= sum(t['amt'] for t in M.zt if t['tt'] == 1 and not t['err'] and lo <= t['d'] <= hi and (who is None or t['p'] == who))
            tot += g
            ck.eq(f'客户利润 ③ {m}月 {rr}', ws.cell(rr, 1 + m).value, g)
        ck.eq(f'客户利润 ③ 全年 {rr}', ws[f'N{rr}'].value, tot)


def stmt_lines_customer(M, p, lo, hi):
    """(key, inc, dec) of the customer statement lines in (lo, hi]"""
    out = []
    for P in M.pc:
        if P['cus_i'] == p and 1 <= P['typ'] <= 2 and P['skey'] and lo < P['skey'] // 100000 <= hi:
            inc = P['ccf'] if P['typ'] == 2 else (P['rev'] if P['st'] < 3 else 0)
            out.append((P['skey'], inc, 0.0))
    for z in M.zc:
        if z['p'] == p and 1 <= z['cls'] <= 2 and z['key'] and lo < z['d'] <= hi:
            out.append((z['key'], 0.0, z['net']))
    for t in M.zt:
        if t['p'] == p and 1 <= t['tt'] <= 3 and t['key'] and lo < t['d'] <= hi:
            out.append((t['key'], t['amt'] if t['tt'] == 2 else 0.0, 0.0 if t['tt'] == 2 else t['amt']))
    return sorted(out)


def stmt_period(M, a, b):
    lo = (ser(a) if a else M.m0) - 1
    hi = ser(b) if b else M.m1
    return lo, hi


def stmt_customer(wb, M, ck):
    who, a, b = M.view['kdz']
    p = TM.idx(who, M.wl_name)
    lo, hi = stmt_period(M, a, b)
    ws = wb[KDZ]
    bal = lambda X: 0 if p == 0 else M.wd[p - 1]['h0'] + M.h_at(p, X) - (0 if True else 0)
    # the statement balance: h0 + sale + 调出 − buy − cash + adj (no freight / fees: a customer)
    def cbal(X):
        if p == 0:
            return 0
        st12 = lambda P: 1 <= P['st'] <= 2
        sale = sum(P['rev'] for P in M.pc if P['cus_i'] == p and st12(P) and P['cd'] <= X)
        out2 = sum(P['ccf'] for P in M.pc if P['cus_i'] == p and P['typ'] == 2 and P['date'] <= X)
        buy = sum(r['amt'] for r in M.rk if r['pt'] == p and r['dk'] <= X)
        cash = sum(z['net'] for z in M.zc if z['p'] == p and 1 <= z['cls'] <= 2 and M.open <= z['d'] <= X)
        adj = sum(t['amt'] * {2: 1, 1: -1, 3: -1}.get(t['tt'], 0) for t in M.zt if t['p'] == p and not t['err'] and t['d'] <= X)
        return M.wd[p - 1]['h0'] + sale + out2 - buy - cash + adj
    lines = stmt_lines_customer(M, p, lo, hi) if p else []
    ck.eq(f'客户对账单 {who} 期初', ws['B4'].value, cbal(lo))
    ck.eq(f'客户对账单 {who} 期末', ws['H4'].value, cbal(hi))
    ck.eq(f'客户对账单 {who} 本期增加', ws['D4'].value, sum(x[1] for x in lines))
    ck.eq(f'客户对账单 {who} 本期减少', ws['F4'].value, sum(x[2] for x in lines))
    ck.eq(f'客户对账单 {who} 期初＋增加－减少＝期末', cbal(lo) + sum(x[1] - x[2] for x in lines), cbal(hi))
    ck.eq(f'客户对账单 {who} 大写', ws['I4'].value, '大写：' + cn_upper(cbal(hi)))
    run = cbal(lo)
    for j, (key, inc, dec) in enumerate(lines):
        r = 7 + j
        run += inc - dec
        ck.eq(f'客户对账单 {who} 日期 {r}', ws[f'A{r}'].value, key // 100000)
        ck.eq(f'客户对账单 {who} 增加 {r}', ws[f'G{r}'].value, inc)
        ck.eq(f'客户对账单 {who} 减少 {r}', ws[f'H{r}'].value, dec)
        ck.eq(f'客户对账单 {who} 余额 {r}', ws[f'I{r}'].value, run)
    r = 7 + len(lines)
    ck.eq(f'客户对账单 {who} 最后一行以后空着 {r}', ws[f'A{r}'].value, '')


def stmt_supplier(wb, M, ck):
    who, a, b = M.view['gdz']
    p = TM.idx(who, M.wl_name)
    lo, hi = stmt_period(M, a, b)
    ws = wb[GDZ]
    qp = next((j for j, pp in enumerate(M.pt_party, 1) if pp == p), 0) if p else 0

    def sbal(X):
        if p == 0:
            return 0
        st12 = lambda P: 1 <= P['st'] <= 2
        sale = sum(P['rev'] for P in M.pc if P['cus_i'] == p and st12(P) and P['cd'] <= X)
        buy = sum(r['amt'] for r in M.rk if r['pt'] == p and r['dk'] <= X)
        frt = sum(r['fr'] for r in M.rk if qp and r['pf'] == qp and r['dk'] <= X)
        fee = 0.0
        if p == M.rail_p():
            fee += sum(P['rail'] for P in M.pc if P['used'] and P['cd'] <= X)
        if p == M.stn_p():
            fee += sum(P['stn'] for P in M.pc if P['used'] and P['cd'] <= X)
        cash = sum(z['net'] for z in M.zc if z['p'] == p and 1 <= z['cls'] <= 2 and M.open <= z['d'] <= X)
        adj = sum(t['amt'] * {2: 1, 1: -1, 3: -1}.get(t['tt'], 0) for t in M.zt if t['p'] == p and not t['err'] and t['d'] <= X)
        return -(M.wd[p - 1]['h0'] + sale - buy - frt - fee - cash + adj)
    lines = []
    if p:
        days = sorted(set(r['dk'] for r in M.rk if r['pt'] == p and lo < r['dk'] <= hi))
        for dday in days:
            lines.append((dday * 100000 + 1, sum(r['amt'] for r in M.rk if r['pt'] == p and r['dk'] == dday), 0.0))
        if qp:
            days = sorted(set(r['dk'] for r in M.rk if r['pf'] == qp and r['fr'] != 0 and lo < r['dk'] <= hi))
            for dday in days:
                lines.append((dday * 100000 + 2, sum(r['fr'] for r in M.rk if r['pf'] == qp and r['dk'] == dday), 0.0))
        if p in (M.rail_p(), M.stn_p()):
            for P in M.pc:
                if P['skey2'] and lo < P['cd'] <= hi:
                    fee = (P['rail'] if p == M.rail_p() else 0) + (P['stn'] if p == M.stn_p() else 0)
                    lines.append((P['skey2'], fee, 0.0))
        for z in M.zc:
            if z['p'] == p and 1 <= z['cls'] <= 2 and z['key'] and lo < z['d'] <= hi:
                lines.append((z['key'], 0.0, -z['net']))
        for t in M.zt:
            if t['p'] == p and 1 <= t['tt'] <= 3 and t['key'] and lo < t['d'] <= hi:
                lines.append((t['key'], 0.0 if t['tt'] == 2 else t['amt'], t['amt'] if t['tt'] == 2 else 0.0))
    lines.sort()
    ck.eq(f'供应商对账单 {who} 期初', ws['B4'].value, sbal(lo))
    ck.eq(f'供应商对账单 {who} 期末', ws['H4'].value, sbal(hi))
    ck.eq(f'供应商对账单 {who} 本期增加', ws['D4'].value, sum(x[1] for x in lines))
    ck.eq(f'供应商对账单 {who} 本期减少', ws['F4'].value, sum(x[2] for x in lines))
    ck.eq(f'供应商对账单 {who} 期初＋增加－减少＝期末', sbal(lo) + sum(x[1] - x[2] for x in lines), sbal(hi))
    ck.eq(f'供应商对账单 {who} 大写', ws['I4'].value, '大写：' + cn_upper(sbal(hi)))
    run = sbal(lo)
    for j, (key, inc, dec) in enumerate(lines):
        r = 7 + j
        run += inc - dec
        ck.eq(f'供应商对账单 {who} 日期 {r}', ws[f'A{r}'].value, key // 100000)
        ck.eq(f'供应商对账单 {who} 增加 {r}', ws[f'G{r}'].value, inc)
        ck.eq(f'供应商对账单 {who} 减少 {r}', ws[f'H{r}'].value, dec)
        ck.eq(f'供应商对账单 {who} 余额 {r}', ws[f'I{r}'].value, run)
    r = 7 + len(lines)
    ck.eq(f'供应商对账单 {who} 最后一行以后空着 {r}', ws[f'A{r}'].value, '')


def hz(wb, M, ck):
    """进销存汇总表: four sections (期初、本期入库、本期出库、期末), the suppliers with something, then 合计"""
    from jxc91c import HZ0
    ws = wb[HZ]
    secs = [('f1', 'bq', 'bc', 'bf'), ('f2', 'inq', 'inc', 'inf'), ('f3', 'outq', 'outc', 'outf'), ('f4', 'eq', 'ec', 'ef')]
    r = HZ0
    for flag, q, c, f in secs:
        items = [kc for kc in M.kc if kc[flag]]
        for kc in items or [None]:
            if kc is None:
                ck.eq(f'进销存汇总表 {q} 没有', ws[f'B{r}'].value, '（没有）')
            else:
                ck.eq(f'进销存汇总表 {q} 供应商 {r}', ws[f'B{r}'].value, kc['name'])
                ck.eq(f'进销存汇总表 {q} 数量 {kc["name"]}', ws[f'D{r}'].value, kc[q])
                ck.eq(f'进销存汇总表 {q} 金额 {kc["name"]}', ws[f'F{r}'].value, kc[c])
                ck.eq(f'进销存汇总表 {q} 运费 {kc["name"]}', ws[f'H{r}'].value, kc[f])
            r += 1
        ck.eq(f'进销存汇总表 {q} 合计数量', ws[f'D{r}'].value, sum(kc[q] for kc in M.kc))
        ck.eq(f'进销存汇总表 {q} 合计金额', ws[f'F{r}'].value, sum(kc[c] for kc in M.kc))
        ck.eq(f'进销存汇总表 {q} 合计运费', ws[f'H{r}'].value, sum(kc[f] for kc in M.kc))
        r += 1


def cn_int_book(n):
    """base91.cn_int written out in python: 12 digits with units, the units of zero digits dropped, spaces merged, 亿／万 kept"""
    T = ' 壹贰叁肆伍陆柒捌玖'
    s = ''
    for k in range(1, 13):
        dgt = (n % 10 ** (13 - k)) // 10 ** (12 - k)
        s += T[dgt]
        if k in (1, 5, 9):
            s += '仟'
        elif k in (2, 6, 10):
            s += '佰'
        elif k in (3, 7, 11):
            s += '拾'
        elif k == 4:
            s += '亿' if n >= 100000000 else ''
        elif k == 8:
            s += '万' if (n // 10000) % 10000 > 0 else ''
    s = s.replace(' 仟', ' ').replace(' 佰', ' ').replace(' 拾', ' ')
    s = ' '.join(s.split())
    return s.replace(' 亿', '亿').replace(' 万', '万').replace(' ', '零')


def cn_upper(x):
    """base91.cn_upper written out in python"""
    D = '零壹贰叁肆伍陆柒捌玖'
    c = int(r2(abs(x)) * 100 + 0.5)
    if c == 0:
        return '零元整'
    yuan, jiao, fen = c // 100, c % 100 // 10, c % 10
    s = ('负' if x < 0 else '') + ((cn_int_book(yuan) + '元') if yuan > 0 else '')
    if c % 100 == 0:
        return s + '整'
    s += (D[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    return s + ((D[fen] + '分') if fen > 0 else '整')
