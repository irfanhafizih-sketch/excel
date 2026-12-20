"""Synthetic test of A089 第四版: the made-up book of tdata89 (开账 2026-07-01, 2026-06 … 2027-01) is written into the entry book,
the merged copy (entry + report sheets, local refs) is recalculated in LibreOffice for four looks of the 首页 and the report
selectors (tdata89.VIEWS), and every worked-out cell is compared with the independent model:
  entry  — tentry89.E (defaults, helpers, balances, dashboards, 实时自动库存, 任务登记) from the typed cells only;
  ledgers — tmodel89.Model (mirror columns, 库存底稿, 商业底稿, 月度底稿, settings) from the entry model's values;
  reports — every visible report cell (利润分析表, 资产负债表, 首页, 产品／客户利润, 业务员高开, 应收／应付汇总, 客户销售, 供应商进货, 数据检查).
usage: test89.py <recalc.py> <输出资料夹> [--clean] [--reuse]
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
import entry89
import tdata89 as T
import tentry89
import tmodel89
import tview89
from report89 import build_report

LABELS = {1: '2026年11月（本月）', 2: '2026年12月（本年）', 3: '首页年月空着、区间 2026-09-10～12-15', 4: '2026年5月（开账以前）'}


def kd_rows():
    return {t: entry89.KD_AT[t] for t in entry89.KD_ROWS}


def check(vals, bk, view, label, show=40):
    e = tentry89.E(bk['cells'], bk['used']).run(kd_rows())
    ok = True
    C = tview89.Checker(f'{label} 录入本')
    C.cmp(tview89.expect_entry(e), vals, 'entry')
    ok = C.report(show) and ok
    m = tmodel89.Model(e.v, view).run()
    C = tview89.Checker(f'{label} 镜像和底稿')
    C.cmp(tview89.expect_ledgers(m), vals, 'ledgers')
    ok = C.report(show) and ok
    C = tview89.Checker(f'{label} 报表')
    C.cmp(tview89.expect_reports(m), vals, 'reports')
    ok = C.report(show) and ok
    return ok, m


def run_view(recalc, outdir, bk, v, reuse):
    path = os.path.join(outdir, f'_test_view{v}.xlsx')
    if reuse and os.path.exists(path):
        wb = build89.entry_book(T.sizes(bk), None, lambda wb: T.fill(wb, bk))      # the layout tables (ROWS, M, KD_AT)
        build_report(wb, ext=False)
    else:
        t = time.time()
        info = build89.recalc_merged(path, recalc, sizes=T.sizes(bk), fill=lambda wb: T.fill(wb, bk),
                                     fill_report=lambda wb: T.fill_view(wb, v))
        print(f'  recalc {LABELS[v]}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
              info.get('error_summary'), round(time.time() - t), 's', flush=True)
        if info.get('total_errors'):
            print('  ✗ 公式错误', info.get('error_summary'))
    vals = tview89.values(load_workbook(path, data_only=True))
    return check(vals, bk, T.VIEWS[v], LABELS[v])


def main(args):
    recalc, outdir = args[0], args[1]
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in args:
        merged = args[args.index('--merged') + 1] if '--merged' in args else None
        bk = T.book(clean=True)
        info = build89.main(outdir, recalc, sizes=T.sizes(bk), fill=lambda wb: T.fill(wb, bk), fill_report=lambda wb: T.fill_view(wb, 3),
                            merged_path=merged)
        ok, _m = check(tview89.values(info['src']), bk, T.VIEWS[3], '示范')
        print('全部 ok' if ok else '有不对的')
        return
    bk = T.book(clean='--clean' in args)
    views = [int(x) for x in os.environ.get('A089_VIEWS', '1,2,3,4').split(',')]
    allok = True
    for v in views:
        ok, _m = run_view(recalc, outdir, bk, v, '--reuse' in args)
        allok = allok and ok
    print('全部 ok' if allok else '有不对的')


if __name__ == '__main__':
    main(sys.argv[1:])
