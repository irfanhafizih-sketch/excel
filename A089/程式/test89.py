"""Synthetic test of A089 第三版 (药品代理商): the made-up books of tdata89 (开账 2025-10-01, 2025-09 … 2026-03) are written into the
entry book, the merged copy (entry + report sheets, local refs) is recalculated in LibreOffice for four looks of the 首页 and the
report selectors, and tview89 compares every 底稿 column that matters, the entry book's defaults and running results, and the reports
with tmodel89 (an independent Python model of the rules):
  1. 2025年12月 (区间空着), 客户利润 本年, 产品利润 本月;
  2. 2026年2月, 区间 2025-11-01～2026-01-31, 客户利润 区间＋业务员 马一, 产品利润 本年, 人员利润 赵三 区间;
  3. 首页空着 (= 最后记录的月份 2026年3月);
  4. 2025年9月 (开账以前的月份 = 开账那天).
usage: test89.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test89.py <recalc.py> <输出资料夹> --pair [--merged <合并验算档>]   the two linked books with the clean data (= 示范/, look 3)
       A089_VIEWS=1,3 only those looks; A089_SMALL=1 small capacities (quick; never for 示范)."""
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
from openpyxl import load_workbook

import build89
import tdata89 as T
import tmodel89
import tview89

LABELS = {1: '2025年12月（区间空着）', 2: '2026年2月，区间 2025-11-01～2026-01-31', 3: '首页空着（2026年3月）',
          4: '2025年9月（开账以前的月份）'}


def run_view(recalc, outdir, v, clean, reuse):
    path = os.path.join(outdir, f'_test_view{v}.xlsx')
    if not (reuse and os.path.exists(path)):
        t = time.time()
        info = build89.recalc_merged(path, recalc, lambda wb: T.fill(wb, clean=clean), lambda wb: T.fill_view(wb, v))
        print(f'  recalc {LABELS[v]}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
              info.get('error_summary'), round(time.time() - t), 's', flush=True)
        if info.get('total_errors'):
            print('  ✗ 公式错误', info.get('error_summary'))
    src = load_workbook(path, data_only=True)
    fsrc = load_workbook(path)
    m = tmodel89.Model(src, T.view_tuple(v), fsrc).run()
    ok = True
    for part in ('ledgers', 'entry', 'reports', 'reports2'):
        C = tview89.Checker(f'{LABELS[v]} {part}')
        getattr(tview89, 'compare_' + part)(m, src, C)
        ok = C.report(60) and ok
    return ok, m


def main(args):
    recalc, outdir = args[0], args[1]
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in args:
        merged = None
        if '--merged' in args:
            merged = args[args.index('--merged') + 1]
        info = build89.main(outdir, recalc, fill=lambda wb: T.fill(wb, clean=True), fill_report=lambda wb: T.fill_view(wb, 3),
                            merged_path=merged)
        # the formulas of the entry sheets (which cells still hold their default formula) = the entry book just written
        fsrc = load_workbook(os.path.join(outdir, build89.ENTRY_FILE))
        m = tmodel89.Model(info['src'], T.view_tuple(3), fsrc).run()
        ok = True
        for part in ('ledgers', 'entry', 'reports', 'reports2'):
            C = tview89.Checker(f'示范 {part}')
            getattr(tview89, 'compare_' + part)(m, info['src'], C)
            ok = C.report(40) and ok
        print('全部 ok' if ok else '有不对的')
        return
    views = [int(x) for x in os.environ.get('A089_VIEWS', '1,2,3,4').split(',')]
    allok = True
    for v in views:
        ok, _m = run_view(recalc, outdir, v, '--clean' in args, '--reuse' in args)
        allok = allok and ok
    print('全部 ok' if allok else '有不对的')


if __name__ == '__main__':
    main(sys.argv[1:])
