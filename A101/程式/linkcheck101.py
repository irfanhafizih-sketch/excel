"""Open the A101 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare every
number and text on the visible report sheets (首页, 利润表, 资产负债表, 进销存, 库存流水, 仓库库存, 销售毛利, 应收账款, 应付账款,
客户对账单, 供应商对账单, 资金汇总, 发票汇总) with the merged-copy recalculation. Then set other 首页 起止日期 and show a few figures
(the reports must follow).
usage: linkcheck101.py <report.xlsx> <merged recalculated copy.xlsx> [起始 截止 ...]   (yyyy-mm-dd, - = 空)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
import report101
from rbase101 import ROWS, VISIBLE, HOME, SM, ZC, YS, LS

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
wb_ = Workbook()
wb_.remove(wb_.active)
report101.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}                                        # sheet -> (range, [(row, col, merged value)])
for s in sheets:
    ws = m[s]
    vals = []
    rows = 0
    for r, row in enumerate(ws.iter_rows(max_col=20, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, dt.datetime):
                v = (v - dt.datetime(1899, 12, 30)).days
            if (isinstance(v, (int, float)) and not isinstance(v, bool)) or (isinstance(v, str) and v != ''):
                vals.append((r, c, v))
                rows = max(rows, r)
    want[s] = (f'A1:T{max(rows, 1)}', vals)
m.close()
o = Office(trusted=[os.path.dirname(os.path.abspath(report))])
d = None
bad = 0


def same(a, b):
    if isinstance(b, (int, float)) and not isinstance(b, bool):
        return isinstance(a, float) and abs(a - b) < 0.005
    return (a or '') == (b or '')


def snap():
    out = {}
    for s, (rng, vals) in want.items():
        arr = d.Sheets.getByName(s).getCellRangeByName(rng).getDataArray()
        out[s] = [arr[r - 1][c - 1] for r, c, _ in vals]
    return out


def serial(x):
    y, mo, dd = (int(t) for t in x.split('-'))
    return (dt.date(y, mo, dd) - dt.date(1899, 12, 30)).days


try:
    t0 = time.time()
    d = o.open(report)
    d.calculateAll()
    refresh(o, d)
    refresh(o, d)
    d.calculateAll()
    live = snap()
    rounds, stable = 1, False
    while rounds < 6 and not stable:    # LibreOffice fills its link cache bit by bit: refresh until two reads agree
        refresh(o, d)
        d.calculateAll()
        again = snap()
        rounds += 1
        stable = again == live
        live = again
    print('report opened + links refreshed in', round(time.time() - t0, 1), 's;', f'stable after {rounds} reads' if stable else 'still CHANGING')
    n = nonzero = 0
    for s, (rng, vals) in want.items():
        for (r, c, mv), lv in zip(vals, live[s]):
            n += 1
            ok = same(lv, mv)
            bad += not ok
            nonzero += isinstance(mv, (int, float)) and abs(mv) > 0.005
            if not ok and bad <= 30:
                print('XX', s, f'{CL(c)}{r}', '| linked:', repr(lv), '| merged:', repr(mv))
    print(f'compared {n} cells on {len(want)} sheets ({nonzero} numbers not zero); linked values different from merged copy:', bad)
    print('首页 A3:', cell(d, HOME, 'A3'))
    home = d.Sheets.getByName(HOME)
    xl, xr_ = ROWS['home_left'], ROWS['home_right']
    chk = ROWS['zc']['chk']
    for a, b in views:
        for ref, x in (('B4', a), ('D4', b)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            else:
                c_.Value = serial(x)
        d.calculateAll()
        print(f'view {a}～{b}:', cell(d, HOME, 'E4'), '| 营业收入', round(cell(d, HOME, f'B{xl}') or 0, 2), '| 净利润',
              round(cell(d, HOME, f'B{xl + 5}') or 0, 2), '| 应收', round(cell(d, HOME, f'G{xr_}') or 0, 2), '| 存货',
              round(cell(d, HOME, f'G{xr_ + 5}') or 0, 2), '| 资金', round(cell(d, HOME, f'G{xr_ + 6}') or 0, 2),
              '| 资产负债表核对', cell(d, ZC, f'B{chk}'), cell(d, ZC, f'C{chk}'), '| 应收账款第一行', cell(d, YS, 'B7'), cell(d, YS, 'F7'),
              '| 库存流水第一行', cell(d, LS, 'E6'), cell(d, LS, 'N6'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
    sys.exit(1 if bad else 0)
