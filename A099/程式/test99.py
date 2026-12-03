"""A099 假资料测试：把 tdata99 的假帐填进合并验算档，LibreOffice 算一次，录入本每个自动栏、红字、账户余额，报表本的底稿（月度、店铺、往来、
账户）和报表（首页、利润表、资产负债表、平台对账、订单跟踪、资金汇总、工资汇总）跟 tmodel99 照规则独立算的逐格比（tview99）。看三次（首页的年月）。
usage: test99.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair [--merged <合并验算档>]]
  --clean：不放填错的行；--reuse：只重看上次算好的档；--pair：用 build99.main 产生示范两本（不放填错的）到 <输出资料夹>。
  A099_VIEWS=1,3 只算其中几次；A099_SMALL=1 是小容量（开发用）。"""
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout99 import *
import tdata99 as T
import tmodel99 as TM
import tview99 as TV
import build99
import rbase99 as RB

VIEWS = [dict(name='V1', home=None), dict(name='V2', home=(2025, 12)), dict(name='V3', home=(2026, 2), gc='二厂')]


def fill_report(v):
    def f(wb):
        if v.get('home'):
            wb[RB.HOME]['B4'], wb[RB.HOME]['D4'] = v['home']
        if v.get('gc'):
            wb[RB.GC][f'B{RB.ROWS["gc_pick"]}'] = v['gc']
    return f


def ensure_rows():
    """the report's row positions (ROWS) are filled while the report is built: build one in memory when --reuse skips the build"""
    if not RB.ROWS:
        from entry99 import build_entry
        from report99 import build_report
        build_report(build_entry(), ext=False)


def run(recalc, outdir, clean=False, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    D = T.make(clean=clean)
    want = os.environ.get('A099_VIEWS')
    views = [v for i, v in enumerate(VIEWS, 1) if not want or str(i) in want.split(',')]
    tot_ok, tot_bad = 0, []
    for vi, v in enumerate(views):
        path = os.path.join(outdir, f'test_{v["name"]}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse or not os.path.exists(path):
            info = build99.recalc_merged(path, recalc, lambda wb: T.fill(wb, D), fill_report(v))
            print(v['name'], 'recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or info.get('raw') or '', flush=True)
        wb = load_workbook(path, data_only=True)
        ensure_rows()
        M = TM.Model(D, v['home']).run()
        M.view_gc = v.get('gc')
        C = TV.compare(wb, M, entry=(vi == 0))
        print(v['name'], f'(看 {M.Y}年{M.M}月)', 'ok', C.ok, 'bad', len(C.bad), flush=True)
        tot_ok += C.ok
        tot_bad += [(v['name'],) + b for b in C.bad]
    print('total ok', tot_ok, 'bad', len(tot_bad))
    import collections
    import pickle
    with open(os.path.join(outdir, 'bad.pkl'), 'wb') as fh:
        pickle.dump(tot_bad, fh)
    kinds = collections.Counter()
    for b in tot_bad:
        where = b[1]
        kinds[(where.split('!')[0], where[where.find('(') + 1:-1] if '(' in where else '')] += 1
    for k, n_ in kinds.most_common(60):
        print('  kind', n_, k)
    for b in tot_bad[:150]:
        print('  BAD', b)
    return tot_bad


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    recalc, outdir = args[0], args[1]
    if '--pair' in sys.argv:                    # 示范两本（不放填错的），再拿合并验算档跟模型比一次（正式容量、首页空着）
        D = T.make(clean=True)
        info = build99.main(outdir, recalc, fill=lambda wb: T.fill(wb, D), fill_report=None, merged_path=mp)
        M = TM.Model(D, None).run()
        M.view_gc = None
        C = TV.compare(info['src'], M, entry=True)
        print('示范 vs 模型', f'(看 {M.Y}年{M.M}月)', 'ok', C.ok, 'bad', len(C.bad), flush=True)
        for b in C.bad[:60]:
            print('  BAD', b)
        sys.exit(1 if C.bad else 0)
    else:
        bad = run(recalc, outdir, clean='--clean' in sys.argv, reuse='--reuse' in sys.argv)
        sys.exit(1 if bad else 0)
