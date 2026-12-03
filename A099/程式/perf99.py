"""perf99.py <输出资料夹> [<录入本.xlsx> …]

用 LibreOffice 量 A099 录入本「录一笔要等多久」。不给录入本就先产生一本「一年的量」的压力测试录入本（`perf_录入本.xlsx`：示范的假资料
重复到销售开单 3,000 行、资金台帐 4,000 行、平台订单和平台流水各约 8,000 行、平台退款约 600 行；订单号、流水号每一份加后缀，不重复；不是客户的资料），
再量：打开、整本重算一次，然后每次改一格或录一笔就 calculate()（只算受影响的公式）计时：销售开单改最后一笔的成交金额、改第一笔的店铺、接着录一笔
（日期、店铺、成交金额）；资金台帐接着录一笔（日期、账户、收入）、改中间一笔的账户（后面同一个账户的余额都要接着算）；改价登记接着录一笔；
平台流水、平台订单、平台退款各再贴一行，平台流水手选一行的归类。LibreOffice 只是参考（WPS、Excel 的计算引擎快一些）。"""
import copy
import os
import re
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from layout99 import *


def _uniq_blocks(blocks, hdr_fields, keys, reps, limit):
    """repeat paste blocks; in each copy the order / transaction / after-sale numbers get a suffix so they stay unique"""
    names = {n.lower(): f for f, cands in hdr_fields.items() if f in keys for n in cands}
    out, n = [], 0
    for k in range(reps):
        for store, rows in blocks:
            if n >= limit:
                return out
            rows = copy.deepcopy(rows)
            hi = next(i for i, row in enumerate(rows) if len(row) > 3)
            cols = [j for j, h in enumerate(rows[hi]) if str(h or '').strip().lower() in names]
            if k:
                for row in rows[hi + 1:]:
                    for j in cols:
                        if j < len(row) and row[j] not in (None, ''):
                            row[j] = f'{row[j]}{k:03d}'
            out.append((store, rows))
            n += len(rows)
    return out


def stress_data():
    import tdata99 as T
    D = T.make(clean=True)
    kd, n_kd = [], min(3000, N_KD - 50)
    k = 0
    while len(kd) < n_kd:
        for o in D['kd']:
            if len(kd) >= n_kd:
                break
            x = dict(o)
            if k:
                for key in ('ono', 'ono2', 'ono3'):
                    if x.get(key):
                        x[key] = f'{x[key]}{k:03d}'
            kd.append(x)
        k += 1
    zj = [dict(z) for _ in range(1 + min(4000, N_ZJ - 50) // max(1, len(D['zj']))) for z in D['zj']][:min(4000, N_ZJ - 50)]
    count = lambda blocks: sum(len(r) for _, r in blocks)
    D['kd'], D['zj'] = kd, zj
    D['gj'] = [g for g in D['gj'] if g.get('_ref') is None]
    D['dd'] = _uniq_blocks(D['dd'], DD_HDR, ('ono', 'sub'), 1 + 8000 // max(1, count(D['dd'])), min(8000, N_DD - 50))
    D['ls'] = _uniq_blocks(D['ls'], LS_HDR, ('txid', 'ono'), 1 + 8000 // max(1, count(D['ls'])), min(8000, N_LS - 50))
    D['tk'] = _uniq_blocks(D['tk'], TK_HDR, ('as', 'ono'), 1 + 600 // max(1, count(D['tk'])), min(600, N_TK - 50))
    return D


def stress_book(path):
    import tdata99 as T
    from entry99 import build_entry
    D = stress_data()
    wb = build_entry()
    T.fill(wb, D)
    wb.save(path)
    count = lambda blocks: sum(len(r) for _, r in blocks)
    return len(D['kd']), len(D['zj']), count(D['dd']), count(D['ls']), count(D['tk'])


def last_row(sh, col, first, last):
    arr = sh.getCellRangeByName(f'{col}{first}:{col}{last}').getDataArray()
    n = -1
    for i, row in enumerate(arr):
        if row[0] not in ('', None):
            n = i
    return first + n


def measure(o, p):
    t0 = time.time()
    d = o.open(p, update=False)
    t_open = time.time() - t0
    t0 = time.time()
    d.calculateAll()
    t_all = time.time() - t0
    res = []

    def timed(label, fn):
        t = time.time()
        fn()
        d.calculate()
        res.append((label, round(time.time() - t, 2)))

    def setv(ws, a, v):
        c = ws.getCellRangeByName(a)
        if isinstance(v, str):
            c.String = v
        else:
            c.Value = v
    g = lambda ws, a: ws.getCellRangeByName(a).Value
    s_ = lambda ws, a: ws.getCellRangeByName(a).String
    kd = d.Sheets.getByName(KD)
    last = last_row(kd, KDc['date'], R0, R0 + N_KD - 1)
    a = KDc['amt']
    timed('销售开单改最后一笔的成交金额', lambda: setv(kd, f'{a}{last}', g(kd, f'{a}{last}') + 1))
    store0 = s_(kd, f'{KDc["store"]}{R0}')
    other = s_(kd, f'{KDc["store"]}{last}') if s_(kd, f'{KDc["store"]}{last}') != store0 else store0
    timed('销售开单改第一笔的店铺', lambda: setv(kd, f'{KDc["store"]}{R0}', other))
    nxt = last + 1
    day, store = g(kd, f'{KDc["date"]}{last}'), s_(kd, f'{KDc["store"]}{last}')

    def add_order():
        setv(kd, f'{KDc["date"]}{nxt}', day)
        setv(kd, f'{KDc["store"]}{nxt}', store)
        setv(kd, f'{a}{nxt}', 1888)
    timed('销售开单接着录一笔（3 格）', add_order)
    zj = d.Sheets.getByName(ZJ)
    lz = last_row(zj, ZJc['date'], R0, R0 + N_ZJ - 1)
    zday, acct = g(zj, f'{ZJc["date"]}{lz}'), s_(zj, f'{ZJc["acct"]}{lz}')

    def add_cash():
        n = lz + 1
        setv(zj, f'{ZJc["date"]}{n}', zday)
        setv(zj, f'{ZJc["acct"]}{n}', acct)
        setv(zj, f'{ZJc["inc"]}{n}', 1000)
    timed('资金台帐接着录一笔（3 格）', add_cash)
    mid = R0 + (lz - R0) // 2
    accts = sorted({s_(zj, f'{ZJc["acct"]}{r}') for r in range(R0, lz + 1)} - {''})
    cur = s_(zj, f'{ZJc["acct"]}{mid}')
    pick = next((x for x in accts if x != cur), cur)
    timed('资金台帐改中间一笔的账户', lambda: setv(zj, f'{ZJc["acct"]}{mid}', pick))
    gj = d.Sheets.getByName(GJ)
    lg = last_row(gj, GJc['date'], R0, R0 + N_GJ - 1)
    ono = s_(kd, f'{KDc["ono"]}{last}')

    def add_adj():
        n = lg + 1
        setv(gj, f'{GJc["date"]}{n}', day)
        setv(gj, f'{GJc["ono"]}{n}', ono)
        setv(gj, f'{GJc["amt"]}{n}', -50)
    timed('改价登记接着录一笔（3 格）', add_adj)
    ls = d.Sheets.getByName(LS)
    ll = last_row(ls, 'A', R0, R0 + N_LS - 1)

    def paste_row(sh, n, last_col):                    # 再贴一行（照最后一行的内容，订单号、流水号加后缀）
        row = list(sh.getCellRangeByName(f'A{n}:{last_col}{n}').getDataArray()[0])
        row = [f'{v}X' if isinstance(v, str) and re.fullmatch(r"['`]?[0-9A-Za-z\u4e00-\u9fff]{8,}", v) else v for v in row]
        sh.getCellRangeByName(f'A{n + 1}:{last_col}{n + 1}').setDataArray((tuple(row),))
    timed('平台流水再贴一行', lambda: paste_row(ls, ll, LS_LAST))
    timed('平台流水手选一行的归类', lambda: setv(ls, f'{LSc["cl_in"]}{ll}', '平台服务费'))
    dd = d.Sheets.getByName(DD)
    timed('平台订单再贴一行', lambda: paste_row(dd, last_row(dd, 'A', R0, R0 + N_DD - 1), DD_LAST))
    tk = d.Sheets.getByName(TK)
    timed('平台退款再贴一行', lambda: paste_row(tk, last_row(tk, 'A', R0, R0 + N_TK - 1), TK_LAST))
    bal = s_(zj, f'{ZJc["bal"]}{lz + 1}')
    print(os.path.basename(p), f'开单 {last - R0 + 1} 行、资金台帐 {lz - R0 + 1} 行、平台流水 {ll - R0 + 1} 行', '| 打开', round(t_open, 1), 's | 整本重算',
          round(t_all, 1), 's |', res, '| 新录那一笔的余额', bal, flush=True)
    d.close(True)


def main():
    outdir = sys.argv[1]
    files = sys.argv[2:]
    if not files:
        os.makedirs(outdir, exist_ok=True)
        p = os.path.join(outdir, 'perf_录入本.xlsx')
        print('stress book rows (开单, 资金台帐, 平台订单, 平台流水, 平台退款):', stress_book(p), flush=True)
        files = [p]
    from linktest import Office
    o = Office()
    try:
        for p in files:
            measure(o, p)
    finally:
        o.close()


if __name__ == '__main__':
    main()
