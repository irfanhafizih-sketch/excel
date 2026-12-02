"""A098 假资料测试：把 tdata98 的假帐填进合并验算档，LibreOffice 算一次，录入本每个自动栏、提示、资金台帐余额，报表本每一张表
（首页、利润表、资产负债表、资金报表、往来款报表、进销存、销售分析、费用分析、经营分析、两张对账单）跟 tmodel98／tview98 独立算的逐格比。
看三次（首页的年月、对账单选得不一样）。
usage: test98.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair [--merged <合并验算档>]]
  --clean：不放填错的行；--reuse：只重看上次算好的档；--pair：用 build98.main 产生示范两本（不放填错的）到 <输出资料夹>。
  A098_VIEWS=1,3 只算其中几次；A098_SMALL=1 是小容量（开发用）。"""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout98 import *
import tdata98 as T
from tmodel98 import model, view, serial, isnum
import tview98 as TV
import build98
import rbase98 as RB

D = dt.datetime
VIEWS = [
    dict(name='V1'),
    dict(name='V2', home=(2025, 12), kh=('石化宾馆', D(2025, 10, 1), D(2025, 12, 31)), gy=('海信代理商', None, None)),
    dict(name='V3', home=(2026, 2), kh=('国补补贴', None, None), gy=('容声代理', D(2026, 1, 1), D(2026, 2, 28))),
]
SELS = {RB.HOME: ('home', ['B4', 'D4']), RB.DKH: ('kh', ['P3', 'P4', 'P5']), RB.DGY: ('gy', ['P3', 'P4', 'P5'])}


def fill_report(v):
    def f(wb):
        for sheet, (key, refs) in SELS.items():
            val = v.get(key)
            if val is None:
                continue
            for ref, x in zip(refs, val):
                wb[sheet][ref] = x
    return f


def val(ws, ref):
    v = ws[ref].value
    if isinstance(v, dt.datetime):
        return serial(v)
    if isinstance(v, dt.time):
        return 0
    if isinstance(v, bool):
        return int(v)
    return '' if v is None else v


def same(a, b, tol=0.006):
    if isnum(b):
        return isnum(a) and abs(a - b) < tol
    if b is None or b == '':
        return a in ('', None)
    return a == b


class Checker:
    def __init__(self):
        self.n = 0
        self.bad = []

    def check(self, wb, exp, tag):
        for (sheet, ref), want in exp.items():
            self.n += 1
            got = val(wb[sheet], ref)
            if not same(got, want):
                self.bad.append((tag, sheet, ref, got, want))


def sel_of(v):
    def conv(t):
        if t is None:
            return (None, None, None)
        return tuple(serial(x) if isinstance(x, dt.datetime) else x for x in t)
    return dict(kh=conv(v.get('kh')), gy=conv(v.get('gy')))


def run(recalc, outdir, clean=False, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    d = T.data(clean=clean)
    M = model(d)
    want_views = os.environ.get('A098_VIEWS')
    views = [v for i, v in enumerate(VIEWS, 1) if not want_views or str(i) in want_views.split(',')]
    C = Checker()
    for vi, v in enumerate(views):
        path = os.path.join(outdir, f'test_{v["name"]}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse or not os.path.exists(path):
            info = build98.recalc_merged(path, recalc, T.fill_entry(d), fill_report(v))
            print(v['name'], 'recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', flush=True)
        wb = load_workbook(path, data_only=True)
        y, m = v.get('home', (None, None))
        V = view(M, y, m)
        n0, b0 = C.n, len(C.bad)
        if vi == 0:
            C.check(wb, TV.entry_cells(M), v['name'])
        C.check(wb, TV.report_cells(M, V, sel_of(v)), v['name'])
        print(v['name'], 'checked', C.n - n0, 'bad', len(C.bad) - b0, flush=True)
    print('total', C.n, 'checks;', len(C.bad), 'bad')
    for b in C.bad[:120]:
        print('  BAD', b)
    return C


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    recalc, outdir = args[0], args[1]
    if '--pair' in sys.argv:
        d = T.data(clean=True)
        build98.main(outdir, recalc, fill=T.fill_entry(d), fill_report=None, merged_path=mp)
    else:
        C = run(recalc, outdir, clean='--clean' in sys.argv, reuse='--reuse' in sys.argv)
        sys.exit(1 if C.bad else 0)
