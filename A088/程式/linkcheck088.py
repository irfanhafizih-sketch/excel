"""Open the A088 report book on its own in LibreOffice, refresh its link to the entry book (separate file, same folder), and compare
every cell of the visible report sheets (columns A:V, all rows; 使用说明 left out) with the merged-copy recalculation: numbers and
texts must be the same, and a cell that is empty in the merged copy must be empty here too (a list must not grow extra rows over the
link). Then count the formula cells of every sheet (hidden 底稿 too) that show an error value, and set other 首页 年份 / 月份: the
reports must follow (资产负债表核对 stays 0).
usage: linkcheck088.py <报表本.xlsx> <合并验算档.xlsx> [年 月 ...]   (- = 空着)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.dont_write_bytecode = True
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
import report088
from rbase088 import ROWS, VISIBLE, HOME, SM, ZC, HH, GS, GH, LR

NCOL = 22
report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
wb_ = Workbook()
wb_.remove(wb_.active)
report088.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}                                        # sheet -> (range, merged values of A:V, row by row)
for s in sheets:
    ws = m[s]
    grid = []
    for row in ws.iter_rows(max_col=NCOL, values_only=True):
        out = []
        for v in row:
            if isinstance(v, dt.datetime):
                v = (v - dt.datetime(1899, 12, 30)).total_seconds() / 86400
            elif isinstance(v, dt.time):         # a 0 in a date format reads as 00:00:00
                v = (v.hour * 3600 + v.minute * 60 + v.second) / 86400
            out.append(v)
        grid.append(out + [None] * (NCOL - len(out)))
    want[s] = (f'A1:{CL(NCOL)}{max(len(grid), 1)}', grid)
m.close()
o = Office(trusted=[os.path.dirname(os.path.abspath(report))])
d = None
bad = 0


def same(a, b):
    if isinstance(b, (int, float)) and not isinstance(b, bool):
        return isinstance(a, float) and abs(a - b) < 0.005
    return (a or '') == (b or '')


def error_cells(doc):
    """[(sheet, number of formula cells whose result is an error, first addresses)] for every sheet that has any"""
    out = []
    sheets_ = doc.Sheets
    for k in range(sheets_.Count):
        sh = sheets_.getByIndex(k)
        q = sh.queryFormulaCells(4)              # com.sun.star.sheet.FormulaResult.ERROR
        addrs = q.getRangeAddresses()
        n_ = sum((a.EndColumn - a.StartColumn + 1) * (a.EndRow - a.StartRow + 1) for a in addrs)
        if n_:
            out.append((sh.Name, n_, q.getRangeAddressesAsString()[:120]))
    return out


def snap():
    return {s: d.Sheets.getByName(s).getCellRangeByName(rng).getDataArray() for s, (rng, _) in want.items()}


try:
    t0 = time.time()
    d = o.open(report)
    d.calculateAll()
    refresh(o, d)
    refresh(o, d)
    d.calculateAll()
    live = snap()
    rounds, stable = 1, False
    while rounds < 7 and (not stable or rounds < 3):    # LibreOffice fills its link cache bit by bit: refresh until two reads agree
        refresh(o, d)
        d.calculateAll()
        again = snap()
        rounds += 1
        stable = again == live
        live = again
    print('report opened + links refreshed in', round(time.time() - t0, 1), 's;', f'stable after {rounds} reads' if stable else 'still CHANGING')
    n = nonzero = blank = extra = 0
    per_sheet = {}
    for s, (rng, grid) in want.items():
        arr = live[s]
        bad0 = bad
        for r, row in enumerate(grid, 1):
            for c, mv in enumerate(row, 1):
                lv = arr[r - 1][c - 1]
                if mv is None or mv == '':
                    blank += 1
                    if lv not in ('', None):
                        extra += 1
                        bad += 1
                        if bad <= 30:
                            print('XX', s, f'{CL(c)}{r}', '| linked:', repr(lv), '| merged: empty')
                    continue
                n += 1
                ok = same(lv, mv)
                bad += not ok
                nonzero += isinstance(mv, (int, float)) and not isinstance(mv, bool) and abs(mv) > 0.005
                if not ok and bad <= 30:
                    print('XX', s, f'{CL(c)}{r}', '| linked:', repr(lv), '| merged:', repr(mv))
        if bad > bad0:
            per_sheet[s] = bad - bad0
    print(f'compared {n} cells on {len(want)} sheets ({nonzero} numbers not zero) and {blank} cells that must stay empty '
          f'({extra} are not); linked values different from merged copy:', bad, per_sheet or '')
    errs = error_cells(d)
    bad += sum(n_ for _, n_, _ in errs)
    print('formula cells showing an error value (all sheets, hidden ones too):', sum(n_ for _, n_, _ in errs),
          ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:12]))
    print('首页 A3:', cell(d, HOME, 'A3'))
    home = d.Sheets.getByName(HOME)
    xl, xr_ = ROWS['home_left'], ROWS['home_right']
    zc = ROWS['zc']
    for a, b in views:
        for ref, x in (('B4', a), ('D4', b)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            else:
                c_.Value = int(x)
        d.calculateAll()
        ev = error_cells(d)
        bad += sum(n_ for _, n_, _ in ev)
        if ev:
            print('   error values after the switch:', ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in ev[:8]))
        chk = (cell(d, ZC, f'B{zc["chk"]}'), cell(d, ZC, f'C{zc["chk"]}'))
        for v in chk:
            if not isinstance(v, float) or abs(v) > 0.005:
                bad += 1
        print(f'view {a} {b}:', cell(d, HOME, 'E4'), '| 本月工程收入', round(cell(d, HOME, f'B{xl}') or 0, 2), '| 本年净利润',
              round(cell(d, HOME, f'C{xl + 6}') or 0, 2), '| 资金', round(cell(d, HOME, f'G{xr_}') or 0, 2), '| 资产负债表核对', chk,
              '| 利润表本月收入', cell(d, LR, f'B{ROWS["lr"]["inv"]}'), '| 合同汇总第一行', cell(d, HH, 'D7'), cell(d, HH, 'L7'),
              '| 工地1', cell(d, GS[0], 'A1'), cell(d, GS[0], 'C7'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
    sys.exit(1 if bad else 0)
