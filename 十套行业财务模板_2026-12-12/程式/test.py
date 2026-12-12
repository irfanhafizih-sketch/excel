"""Test one industry: the merged book (entry + report sheets, local refs) filled with the demo book plus wrong rows, recalculated in
LibreOffice for every 首页 view, compared cell by cell with the independent models (tmodel, tmodel_r).
usage: IND=<行业> [TEN_SMALL=1] python3 test.py <recalc.py> <work folder> [--clean] [--reuse] [--views=1,2]"""
import os
import sys
import json
import time
import importlib
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout import *
from e_core import build_entry
from r_report import build_report
from tbook import fill_book
import rbase as RB
import tdata
import tmodel
import tmodel_r
import tview
from build import run_recalc


def make_book(clean):
    demo = importlib.import_module(f'demo_{IND}')
    b = demo.book()
    return b if clean else tdata.add_bad(b)


def build_merged(path, b, view):
    wb = build_entry()
    fill_book(wb, b)
    build_report(wb, ext=False)
    h = wb[RB.HOME]
    h['B4'] = view['year']
    h['D4'] = view['month']
    if MULTI:
        h['F4'] = view['co']
    z = wb[RB.DZ]
    u, a, e = view['dz']
    z['B3'] = u
    z['D3'] = a
    z['F3'] = e
    for ws in wb.worksheets:
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    wb.save(path)


def main():
    recalc, work = sys.argv[1], sys.argv[2]
    clean = '--clean' in sys.argv
    reuse = '--reuse' in sys.argv
    sel = next((a.split('=')[1] for a in sys.argv if a.startswith('--views=')), None)
    os.makedirs(work, exist_ok=True)
    b = make_book(clean)
    M = tmodel.Model(b)
    vs = tdata.views(b)
    if sel:
        vs = [v for i, v in enumerate(vs, 1) if str(i) in sel.split(',')]
    total, bad = 0, 0
    for v in vs:
        path = os.path.join(work, f'{IND}_{v["name"]}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not (reuse and os.path.exists(path)):
            build_merged(path, b, v)
            info = run_recalc(path, recalc)
            print(v['name'], 'recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', flush=True)
        else:
            wb0 = build_entry()
            fill_book(wb0, b)
            build_report(wb0, ext=False)
        wb = load_workbook(path, data_only=True)
        C = tview.Cmp(wb, v['name'] + ' entry')
        tview.entry(C, M)
        C.report()
        Rm = tmodel_r.RModel(M, dict(year=v['year'], month=v['month'], co=v['co']))
        C2 = tview.Cmp(wb, v['name'] + ' report')
        ndz = tview.report(C2, Rm, v['dz'])
        C2.report()
        print(v['name'], 'dz rows', ndz, 'period', Rm.year, Rm.month, 'np', round(Rm.ydy('np'), 2), flush=True)
        total += C.n + C2.n
        bad += len(C.bad) + len(C2.bad)
    print('TOTAL', total, 'checks,', bad, 'bad', flush=True)


if __name__ == '__main__':
    main()
