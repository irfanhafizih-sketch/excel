"""Build the delivered A066 workbook from the client's upload: apply the second revision (revise66), recalculate a copy
in LibreOffice, check it, and write the computed values into the delivered file so it opens with numbers.
usage: build66.py <媽媽上傳的 A066.xlsx> <輸出.xlsx> <xlsx skill 的 recalc.py>
The recalculated copy stays next to the output as <輸出>_recalc.xlsx (every column visible; not for delivery)."""
import json
import os
import subprocess
import sys
import time
import warnings

warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook

from revise66 import revise
from unhide import unhide
from inject import inject

# must hold for any data
CHECKS = [('资产负债表', 'B23', '资产负债表 年初：资产−负债−权益'),
          ('资产负债表', 'C23', '资产负债表 期末：资产−负债−权益'),
          ('数据校验', 'C4', '数据校验 ✗ 合计'),
          ('利润表', 'B27', '利润表 本期：逐笔加总−各行之和'),
          ('利润表', 'C27', '利润表 本年：逐笔加总−各行之和')]
# the uploaded file's numbers (首页 截止 2026-10-02), printed for comparison
KEY = [('利润表', 'C23', '2026 年净利润（实缴）', 378527.54),
       ('资产负债表', 'C21', '资产合计 期末', 98216.31),
       ('资产负债表', 'B67', '往来款按对象 合计', 5499.81),
       ('资金报表', 'I15', '货币资金 2026-09 月末', 6029.51),
       ('工资汇总', 'H7', '期末欠薪', 377128.24)]


def run_recalc(path, recalc, timeout=1500):
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(res.stdout)
    except ValueError:
        return {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}


def main(src, dst, recalc):
    t0 = time.time()
    log = lambda *a: print(f'[{time.time() - t0:6.1f}s]', *a, flush=True)
    revise(src, dst, 'all', log)
    calc = os.path.splitext(dst)[0] + '_recalc.xlsx'
    unhide(dst, calc)
    info = run_recalc(calc, recalc)
    log('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
        info.get('error_summary') or info.get('raw') or '')
    wb = load_workbook(calc, data_only=True, read_only=True)
    ok = info.get('total_errors') == 0
    for sh, ref, what in CHECKS:
        v = wb[sh][ref].value or 0
        good = abs(v) < 0.005
        ok &= good
        print('  ', 'ok ' if good else 'BAD', what, v)
    for sh, ref, what, expect in KEY:
        v = wb[sh][ref].value
        print('  ', 'same' if v is not None and abs(v - expect) < 0.005 else 'diff', what, v, '(上傳檔', expect, ')')
    stats = inject(dst, wb, wb.sheetnames)
    log('values written:', sum(n for n, _ in stats.values()), 'formula cells')
    print('ALL OK' if ok else 'CHECK FAILED')
    return ok


if __name__ == '__main__':
    sys.exit(0 if main(sys.argv[1], sys.argv[2], sys.argv[3]) else 1)
