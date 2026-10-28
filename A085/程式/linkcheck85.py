"""Open the A085 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare every
number and text on the visible report sheets (首页, 项目汇总, 应收汇总, 完工结算单, 项目成本明细, 完工结算损益表, 利润表, 资产负债表,
应付汇总, 往来对账单, 发票跟踪, 薪资汇总, 借款汇总, 资金汇总, 费用汇总) with the merged-copy recalculation. Then set other 首页 年／月
and show a few figures (the reports must follow).
usage: linkcheck85.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 ...]   (- = 空)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
import report85
from rbase85 import ROWS, VISIBLE, HOME, XH, ZC, SM

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
wb_ = Workbook()
wb_.remove(wb_.active)
report85.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}                                       # sheet -> (range, [(row, col, merged value)])
for s in sheets:
    ws = m[s]
    rows, cols = ws.max_row, min(ws.max_column, 24)
    vals = []
    for row in ws.iter_rows(min_row=1, max_row=rows, max_col=cols):
        for c in row:
            v = c.value
            if isinstance(v, dt.datetime):
                v = (v - dt.datetime(1899, 12, 30)).days
            if (isinstance(v, (int, float)) and not isinstance(v, bool)) or (isinstance(v, str) and v != ''):
                vals.append((c.row, c.column, v))
    want[s] = (f'A1:{CL(cols)}{rows}', vals)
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
    print('首页 B2:', cell(d, HOME, 'B2'))
    home = d.Sheets.getByName(HOME)
    zc = ROWS['zc']
    hl = ROWS['home']['left']
    for a, b in views:
        for ref, x in (('B4', a), ('D4', b)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            else:
                c_.Value = int(x)
        d.calculateAll()
        print(f'view {a}-{b}:', cell(d, HOME, 'E4'), '| 本月工程收入', round(cell(d, HOME, f'B{hl["rv"]}') or 0, 2), '| 本月净利润',
              round(cell(d, HOME, f'B{hl["net"]}') or 0, 2), '| 本年净利润', round(cell(d, HOME, f'C{hl["net"]}') or 0, 2),
              '| 资金', round(cell(d, HOME, 'F7') or 0, 2), '| 应收', round(cell(d, HOME, 'F8') or 0, 2), '| 预收',
              round(cell(d, HOME, 'F9') or 0, 2), '| 资产负债表核对', cell(d, ZC, f'B{zc["核对（资产－负债－权益，应为 0）"]}'),
              '| 项目汇总第一行', cell(d, XH, 'E7'), round(cell(d, XH, 'N7') or 0, 2))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
    sys.exit(1 if bad else 0)
