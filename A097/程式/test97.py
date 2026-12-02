"""A097 test with made-up data (tdata97): build the merged check copy of the three books with the data, recalculate it in
LibreOffice, and compare the entry books' worked-out columns, the hidden tables and the reports with the independent model
(tmodel97 / tview97), three views.

python3 test97.py <xlsx skill recalc.py> <out folder> [--clean] [--reuse] [--pair]
  --clean  leave out the rows filled in wrong on purpose
  --reuse  only re-check the files recalculated last time
  --pair   after the checks, make the three books of the clean data (the 示范 set) in <out folder>/示范
A097_SMALL=1 for small capacities (quick), A097_VIEWS=1,3 for some of the views only."""
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
from openpyxl import load_workbook

import build97
import tdata97 as T


def recalc_merged(path, recalc, D, view):
    wb = build97.build_merged(fill=lambda wb: T.fill(wb, D), fill_report=lambda wb: T.fill_view(wb, view))
    wb.save(path)
    return build97.run_recalc(path, recalc)


def run(recalc, outdir, clean=False, reuse=False):
    import tmodel97 as TM
    import tview97 as V
    os.makedirs(outdir, exist_ok=True)
    D = T.make(clean)
    views = os.environ.get('A097_VIEWS')
    pick = [int(x) for x in views.split(',')] if views else list(range(1, len(T.VIEWS) + 1))
    total_ok, total_bad = 0, 0
    for k in pick:
        view = T.VIEWS[k - 1]
        path = os.path.join(outdir, f'_t97_v{k}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse:
            info = recalc_merged(path, recalc, D, view)
            print(f'view {k} recalc:', {x: info.get(x) for x in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', round(time.time() - t0), 's', flush=True)
        wb = load_workbook(path, data_only=True)
        M = TM.Model(D, view)
        ck = V.compare(wb, M)
        total_ok += ck.ok
        total_bad += len(ck.bad)
        print(f'view {k} ({view["name"]}): {ck.ok} ok, {len(ck.bad)} differ', flush=True)
        for what, got, want in ck.bad[:80]:
            print('   ✘', what, '| 表:', got, '| 模型:', want)
        if len(ck.bad) > 80:
            print('   …', len(ck.bad) - 80, 'more')
    print(f'ALL: {total_ok} ok, {total_bad} differ')
    return total_bad


def pair(recalc, outdir, merged=None):
    """the 示范 books: clean test data, the last view (首页 empty); the merged copy is compared with the model too"""
    import tmodel97 as TM
    import tview97 as V
    D = T.make(True)
    view = T.VIEWS[-1]
    info = build97.main(outdir, recalc, fill=lambda wb: T.fill(wb, D), fill_report=lambda wb: T.fill_view(wb, view), merged_path=merged)
    ck = V.compare(info['src'], TM.Model(D, view))
    print(f'示范 merged copy vs model: {ck.ok} ok, {len(ck.bad)} differ')
    for w in ck.bad[:40]:
        print('   ✘', w)
    return len(ck.bad)


if __name__ == '__main__':
    args = sys.argv[1:]
    flags = {a for a in args if a.startswith('--')}
    pos = [a for a in args if not a.startswith('--')]
    recalc, outdir = pos[0], pos[1]
    bad = 0
    if '--pair-only' not in flags:
        bad = run(recalc, outdir, clean='--clean' in flags, reuse='--reuse' in flags)
    if '--pair' in flags or '--pair-only' in flags:
        mg = [a for a in args if a.startswith('--merged=')]
        bad += pair(recalc, os.path.join(outdir, '示范'), mg[0].split('=', 1)[1] if mg else None)
    sys.exit(1 if bad else 0)
