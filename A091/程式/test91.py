"""A091 test with made-up data (tdata91): build the merged check copy of the three books with the data, recalculate it in
LibreOffice, and compare every hidden table and the reports with the independent model (tmodel91 / tview91), three views.

python3 test91.py <xlsx skill recalc.py> <out folder> [--clean] [--reuse] [--pair]
  --clean  leave out the rows filled in wrong on purpose
  --reuse  only re-check the files recalculated last time
  --pair   after the checks, make the two-plus-one books of the clean data (the 示范 set) in <out folder>/示范
A091_SMALL=1 for small capacities (quick), A091_VIEWS=1,3 for some of the views only."""
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook

import build91
import tdata91 as T
import tmodel91 as TM
import tview91 as V


def run(recalc, outdir, clean=False, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    D = T.make(clean)
    views = os.environ.get('A091_VIEWS')
    pick = [int(x) for x in views.split(',')] if views else list(range(1, len(T.VIEWS) + 1))
    total_ok, total_bad = 0, 0
    for k in pick:
        view = T.VIEWS[k - 1]
        path = os.path.join(outdir, f'_t91_v{k}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse:
            info = build91.recalc_merged(path, recalc, fill=lambda wb: T.fill(wb, D), fill_report=lambda wb: T.fill_view(wb, view))
            print(f'view {k} recalc:', {x: info.get(x) for x in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', round(time.time() - t0), 's', flush=True)
        wb = load_workbook(path, data_only=True)
        M = TM.Model(D, view)
        ck = V.compare(wb, M)
        total_ok += ck.ok
        total_bad += len(ck.bad)
        print(f'view {k} ({view["name"]}): {ck.ok} ok, {len(ck.bad)} differ', flush=True)
        for what, got, want in ck.bad[:60]:
            print('   ✘', what, '| 表:', got, '| 模型:', want)
        if len(ck.bad) > 60:
            print('   …', len(ck.bad) - 60, 'more')
    print(f'ALL: {total_ok} ok, {total_bad} differ')
    return total_bad


def pair(recalc, outdir):
    """the 示范 books: clean test data, the last view (首页 empty)"""
    D = T.make(True)
    view = T.VIEWS[-1]
    return build91.main(outdir, recalc, fill=lambda wb: T.fill(wb, D), fill_report=lambda wb: T.fill_view(wb, view))


if __name__ == '__main__':
    args = sys.argv[1:]
    flags = {a for a in args if a.startswith('--')}
    pos = [a for a in args if not a.startswith('--')]
    recalc, outdir = pos[0], pos[1]
    bad = run(recalc, outdir, clean='--clean' in flags, reuse='--reuse' in flags)
    if '--pair' in flags:
        pair(recalc, os.path.join(outdir, '示范'))
    sys.exit(1 if bad else 0)
