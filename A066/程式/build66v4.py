"""Build the delivered A066 workbook of the fourth revision (四次修改) from the client's 11-29 upload: apply r66v4,
recalculate a copy in LibreOffice, check it, and write the computed values into the delivered file.
usage: build66v4.py <她上傳的 A066.xlsx> <輸出.xlsx> <xlsx skill 的 recalc.py> [--noperf]
The recalculated copy stays next to the output as <輸出>_recalc.xlsx (every column visible; not for delivery).
--noperf leaves out the performance rewrite (r66v4.perf): build both and compare every value to check that the
rewrite changes no number."""
import os
import sys
import time
import warnings

warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook

import r66v4
from build66 import run_recalc
from r66v3 import restore_print_areas
from unhide import unhide
from inject import inject

# must hold for any data
CHECKS = [('资产负债表', 'B23', 0, '资产负债表 年初：资产−负债−权益'),
          ('资产负债表', 'C23', 0, '资产负债表 期末：资产−负债−权益'),
          ('利润表', 'B28', 0, '利润表 本期：逐笔加总−各行之和'),
          ('利润表', 'C28', 0, '利润表 本年：逐笔加总−各行之和'),
          ('利润表', 'P28', 0, '利润表 建账以来：逐笔加总−各行之和')]


def main(src, dst, recalc, perf_on=True):
    t0 = time.time()
    log = lambda *a: print(f'[{time.time() - t0:6.1f}s]', *a, flush=True)
    wb = load_workbook(src)
    log('loaded')
    rep = r66v4.run_all(wb, log, perf_on=perf_on)
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False
    wb.save(dst)
    restore_print_areas(dst)
    log('saved', dst)
    calc = os.path.splitext(dst)[0] + '_recalc.xlsx'
    unhide(dst, calc)
    info = run_recalc(calc, recalc)
    log('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
        info.get('error_summary') or info.get('raw') or '')
    wb = load_workbook(calc, data_only=True)
    ok = info.get('total_errors') == 0
    for sh, ref, want, what in CHECKS:
        v = wb[sh][ref].value
        good = abs(v or 0) < 0.005
        ok &= good
        print('  ', 'ok ' if good else 'BAD', what, repr(v)[:120])
    ok &= r66v4.report(wb, rep)
    stats = inject(dst, wb, wb.sheetnames)
    log('values written:', sum(n for n, _ in stats.values()), 'formula cells')
    print('ALL OK' if ok else 'CHECK FAILED')
    return ok


if __name__ == '__main__':
    sys.exit(0 if main(sys.argv[1], sys.argv[2], sys.argv[3], '--noperf' not in sys.argv[4:]) else 1)
