"""三本（已填好）的输入格搬进合并验算档，LibreOffice 重算：公式从 build115 的产生程式来，输入从三本来。
usage: calc_merged.py <三本的资料夹> <合并验算档> <recalc.py>"""
import os, sys, time
sys.path[:0] = [os.path.dirname(os.path.abspath(__file__))]
import datetime as dt
from openpyxl import load_workbook
import build115
from layout115 import ENTRY_FILE, REPORT_FILE, ORDER_FILE, ENTRY_SHEETS, OB_START
from order115 import order_sheets
src, out, recalc = sys.argv[1:4]
t0 = time.time()
DIFF = []


def isf(v):
    return isinstance(v, str) and v.startswith('=')


def copy_in(wb, path, names):
    h = load_workbook(path)
    for n in names:
        a, b = h[n], wb[n]
        k = 0
        for row in a.iter_rows():
            for c in row:
                v = c.value
                t = b.cell(c.row, c.column)
                if type(t).__name__ == 'MergedCell':
                    continue
                if isf(v):
                    if not isf(t.value):
                        DIFF.append((n, c.coordinate, '她的是公式、范本是值', str(t.value)[:60]))
                    continue
                if isf(t.value) and v is None:
                    DIFF.append((n, c.coordinate, '范本是公式、她的空着', t.value[:60]))
                if v != t.value and not (isinstance(t.value, (dt.date, dt.datetime)) and v is None and False):
                    t.value = v
                    k += 1
        print('  ', n, '输入格', k, round(time.time() - t0), 's', flush=True)


def fill_entry(wb):
    copy_in(wb, os.path.join(src, ENTRY_FILE), ENTRY_SHEETS)


def fill_order(wb):
    copy_in(wb, os.path.join(src, ORDER_FILE), order_sheets(OB_START)[:-1] if len(sys.argv) < 5 else order_sheets(OB_START))


import repinputs
RI = repinputs.find(os.path.join(src, REPORT_FILE))          # 报表本里她选过的年月、科目…
print('报表本的选择', [(a, b, c) for a, b, c, _ in RI], flush=True)


def fill_report(wb):
    for s, ref, v, _ in RI:
        wb[s][ref] = v


info = build115.recalc_merged(out, recalc, fill_entry, fill_report, fill_order)
print({k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw') or info.get('err'), round(time.time() - t0), 's')
print('公式／输入不一致', len(DIFF), DIFF[:30])
