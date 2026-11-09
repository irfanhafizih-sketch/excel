"""Open the A103 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare every
number and text on the visible report sheets (首页, 损益表, 资产负债表, 运输统计表, 路线盈亏, 损益两平分析, 燃油电动对比, 车辆成本,
应收账款, 客户对账单, 应付账款, 资金汇总) with the merged-copy recalculation. Then set other 首页 年份 / 月份 and show a few figures
(the reports must follow).
usage: linkcheck103.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 ...]   (- = 空)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
import report103
from rbase103 import ROWS, VISIBLE, HOME, SM, SY, ZC, LY, BB

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
wb_ = Workbook()
wb_.remove(wb_.active)
report103.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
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
    zc = ROWS['zc']
    for a, b in views:
        for ref, x in (('B4', a), ('D4', b)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            else:
                c_.Value = int(x)
        d.calculateAll()
        print(f'view {a}-{b}:', cell(d, HOME, 'E4'), '| 本月趟数', cell(d, HOME, f'B{xl}'), '| 本月营业收入', round(cell(d, HOME, f'B{xl + 3}') or 0, 2),
              '| 本年净利润', round(cell(d, HOME, f'C{xl + 8}') or 0, 2), '| 资金余额', round(cell(d, HOME, f'G{xr_}') or 0, 2),
              '| 资产负债表核对', cell(d, ZC, f'F{zc["核对"]}'), cell(d, ZC, f'G{zc["核对"]}'),
              '| 路线盈亏第一行', cell(d, LY, f'B{ROWS["ly"]["M"]["list0"]}'), cell(d, LY, f'M{ROWS["ly"]["M"]["list0"]}'),
              '| 保本②第一行', cell(d, BB, f'B{ROWS["bb"]["std"]["list0"]}'), cell(d, BB, f'P{ROWS["bb"]["std"]["list0"]}'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
    sys.exit(1 if bad else 0)
