"""perf98.py <输出资料夹> [<录入本.xlsx> …]

用 LibreOffice 量 A098 录入本「录一笔要等多久」。不给录入本就先产生一本「一年的量」的压力测试录入本（`perf_录入本.xlsx`：示范的假资料
重复到销货登记 9,000 行、进货登记 3,000 行、资金台帐 5,500 行，不是客户的资料），再量：打开（不更新链接）、整本重算一次，然后每次
改一格或录一笔就 calculate()（只算受影响的公式）计时：销货登记改最后一笔的数量、改第一笔的客户、接着录一笔（日期、型号、数量）；
资金台帐接着录一笔（日期、账户、收入）、改中间一笔的账户（后面同一个账户的余额都要接着算）；商品资料改一个型号的参考售价。
LibreOffice 只是参考（WPS、Excel 的计算引擎快一些）。"""
import datetime as dt
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from layout98 import XS, ZJ, SP, R0, XSc, ZJc, SPc, N_XS, N_ZJ, N_JH


def stress_book(path):
    import tdata98 as T
    from entry98c import build_entry
    d = T.data(clean=True)
    base = T.OPEN

    def spread(rows, n, key):
        out, dated = [], [r for r in rows if isinstance(r.get('date'), dt.datetime)]
        last = dict(dated[0]) if dated else {}
        full = []
        for r in rows:                                  # 每一行都写满日期、单位（重复的时候不靠“空着＝上一行”）
            x = dict(r)
            if isinstance(x.get('date'), dt.datetime):
                last = x
            for k in ('date', 'cust', 'sup'):
                if k in last and k not in x:
                    x[k] = last[k]
            full.append(x)
        full = [x for x in full if isinstance(x.get('date'), dt.datetime) and x['date'] >= base]
        k = 0
        while len(out) < n:
            for x in full:
                if len(out) >= n:
                    break
                y = dict(x)
                y['date'] = base + dt.timedelta(days=(len(out) * 365) // n)
                out.append(y)
            k += 1
        return out
    d['X'] = spread(d['X'], min(9000, N_XS - 50), 'X')
    d['J'] = spread(d['J'], min(3000, N_JH - 50), 'J')
    d['Z'] = spread(d['Z'], min(5500, N_ZJ - 50), 'Z')
    wb = build_entry()
    T.fill_entry(d)(wb)
    wb.save(path)
    return len(d['X']), len(d['J']), len(d['Z'])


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
    xs = d.Sheets.getByName(XS)
    last = last_row(xs, XSc['code'], R0, R0 + N_XS - 1)
    q = XSc['qty']
    timed('销货登记改最后一笔的数量', lambda: setv(xs, f'{q}{last}', g(xs, f'{q}{last}') + 1))
    timed('销货登记改第一笔的客户', lambda: setv(xs, f'{XSc["cust"]}{R0}', '石化宾馆'))
    nxt = last + 1
    day, code = g(xs, f'{XSc["date"]}{last}'), s_(xs, f'{XSc["code"]}{last}')

    def add_sale():
        setv(xs, f'{XSc["date"]}{nxt}', day)
        setv(xs, f'{XSc["code"]}{nxt}', code)
        setv(xs, f'{q}{nxt}', 1)
    timed('销货登记接着录一笔（3 格）', add_sale)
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
    other = '公司微信' if s_(zj, f'{ZJc["acct"]}{mid}') != '公司微信' else '现金'
    timed('资金台帐改中间一笔的账户', lambda: setv(zj, f'{ZJc["acct"]}{mid}', other))
    sp = d.Sheets.getByName(SP)
    timed('商品资料改一个型号的参考售价', lambda: setv(sp, f'{SPc["price"]}{R0}', g(sp, f'{SPc["price"]}{R0}') + 10))
    bal = s_(zj, f'{ZJc["bal"]}{lz + 1}')
    print(os.path.basename(p), f'销货 {last - R0 + 1} 行、资金台帐 {lz - R0 + 1} 行', '| 打开', round(t_open, 1), 's | 整本重算',
          round(t_all, 1), 's |', res, '| 新录那一笔的余额', bal, flush=True)
    d.close(True)


def main():
    outdir = sys.argv[1]
    files = sys.argv[2:]
    if not files:
        p = os.path.join(outdir, 'perf_录入本.xlsx')
        print('stress book rows (销货, 进货, 资金):', stress_book(p), flush=True)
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
