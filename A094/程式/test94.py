"""A094 假资料测试：把 tdata94 的假帐填进合并验算档，LibreOffice 算一次，录入本每个自动栏、提示、销售单，报表本每一张表
（首页、库存结存、商品明细账、销货明细、利润汇总、应收汇总、应付汇总、供应商对账单、预订跟踪、返货明细、结转）和隐藏的动账流水、
核销流水、底稿算的栏，跟 tmodel94／tview94 独立算的逐格比。看三次（各张表的黄格、销售单选得不一样）。
usage: test94.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair [--merged <合并验算档>]]
  --clean：不放填错的行；--reuse：只重看上次算好的档；--pair：用 build94.main 产生示范两本（不放填错的）到 <输出资料夹>。
  A094_VIEWS=1,3 只算其中几次；A094_SMALL=1 是小容量（开发用）。"""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout94 import *
import tdata94 as T
from tmodel94 import model, serial, isnum
import tview94 as TV
import build94
import rbase94 as RB
from entry94c import SEL as SLIP_SEL

D = dt.datetime
VIEWS = [
    dict(name='V1', yg=(None, None, D(2026, 3, 31))),
    dict(name='V2', home=(2025, 12), kc=(D(2025, 11, 30), 2025, 11), mxz=('P005', D(2025, 10, 1), D(2025, 12, 31)),
         xm=(D(2025, 10, 1), D(2025, 12, 31), '华明物业', None), lr=2025, ys=(D(2025, 11, 1), D(2025, 12, 31)),
         yf=(D(2025, 11, 1), D(2025, 12, 31)), dz=('沙发厂', D(2025, 11, 1), D(2026, 1, 31)), yg=('全部', '华明物业', D(2026, 1, 15)),
         fh=(D(2025, 12, 1), D(2026, 2, 28)), jz=D(2025, 12, 31), slip=('富奥热力有限公司', D(2025, 10, 1), D(2026, 3, 31), None)),
    dict(name='V3', home=(2026, 2), kc=(None, 2026, 2), mxz=('P010', None, None), xm=(None, None, None, 'P004'),
         yf=(D(2026, 1, 1), None), dz=('文件柜厂', None, None), yg=('逾期', None, D(2026, 3, 31)),
         slip=(None, None, None, 'XSD-自编-0001')),
]
SELS = {RB.HOME: ('home', ['B4', 'D4']), RB.KC: ('kc', ['B3', 'E3', 'G3']), RB.MXZ: ('mxz', ['B3', 'E3', 'G3']),
        RB.XM: ('xm', ['B3', 'D3', 'F3', 'I3']), RB.LR: ('lr', ['B3']), RB.YS: ('ys', ['B3', 'D3']), RB.YF: ('yf', ['B3', 'D3']),
        RB.DZ: ('dz', ['P3', 'P4', 'P5']), RB.YG: ('yg', ['B3', 'E3', 'H3']), RB.FH: ('fh', ['B3', 'D3']), RB.JZ: ('jz', ['B3'])}


def fill_report(v):
    def f(wb):
        for sheet, (key, refs) in SELS.items():
            val = v.get(key)
            if val is None:
                continue
            vals = val if isinstance(val, tuple) else (val,)
            for ref, x in zip(refs, vals):
                wb[sheet][ref] = x
    return f


def fill_all(d, v):
    fe = T.fill_entry(d)

    def f(wb):
        fe(wb)
        if v.get('slip'):
            ws = wb[XD]
            for k, x in zip(('cust', 'a', 'b', 'no'), v['slip']):
                ws[SLIP_SEL[k]] = x
    return f


def val(ws, ref):
    v = ws[ref].value
    if isinstance(v, dt.datetime):
        return serial(v)
    if isinstance(v, bool):
        return int(v)
    return '' if v is None else v


def same(a, b, tol=0.005):
    if isnum(b):
        return isnum(a) and abs(a - b) < tol
    if b is None or b == '':
        return a in ('', None) or (isnum(a) and a == 0 and False)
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


def view_sel(v):
    out = dict(v)
    out.setdefault('yg', (None, None, D(2026, 3, 31)))
    return out


def run(recalc, outdir, clean=False, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    d = T.data(clean=clean)
    M = model(d)
    want_views = os.environ.get('A094_VIEWS')
    views = [v for i, v in enumerate(VIEWS, 1) if not want_views or str(i) in want_views.split(',')]
    C = Checker()
    for vi, v in enumerate(views):
        path = os.path.join(outdir, f'test_{v["name"]}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse or not os.path.exists(path):
            info = build94.recalc_merged(path, recalc, fill_all(d, v), fill_report(v))
            print(v['name'], 'recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', flush=True)
        wb = load_workbook(path, data_only=True)
        sel = view_sel(v)
        n0, b0 = C.n, len(C.bad)
        if vi == 0:
            C.check(wb, TV.entry_cells(M), v['name'])
        C.check(wb, TV.slip_cells(M, sel.get('slip') or (None, None, None, None)), v['name'])
        C.check(wb, TV.report_cells(M, sel), v['name'])
        print(v['name'], 'checked', C.n - n0, 'bad', len(C.bad) - b0, flush=True)
    print('total', C.n, 'checks;', len(C.bad), 'bad')
    for b in C.bad[:80]:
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
        v = dict(name='demo', yg=(None, None, None))
        build94.main(outdir, recalc, fill=T.fill_entry(d), fill_report=None, merged_path=mp)
    else:
        C = run(recalc, outdir, clean='--clean' in sys.argv, reuse='--reuse' in sys.argv)
        sys.exit(1 if C.bad else 0)
