"""Open the A105 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare every
number and text on the visible report sheets (首页, 利润表, 资产负债表, 项目利润, 服务费结算汇总, 合规检查, 应收账款, 委托方对账单, 应付账款,
供应商对账单, 工资佣金汇总, 资金汇总, 发票汇总) with the merged-copy recalculation. Then set other 首页 年份 / 月份 and show a few figures
(the reports must follow).
usage: linkcheck105.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 ...]   (- = 空着)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
import report105
from rbase105 import ROWS, VISIBLE, HOME, SM, LR, ZC, YS, XL

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
wb_ = Workbook()
wb_.remove(wb_.active)
report105.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}                                        # sheet -> (range, [(row, col, merged value)])
for s in sheets:
    ws = m[s]
    vals = []
    rows = 0
    for r, row in enumerate(ws.iter_rows(max_col=22, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, dt.datetime):
                v = (v - dt.datetime(1899, 12, 30)).days
            if (isinstance(v, (int, float)) and not isinstance(v, bool)) or (isinstance(v, str) and v != ''):
                vals.append((r, c, v))
                rows = max(rows, r)
    want[s] = (f'A1:V{max(rows, 1)}', vals)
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
    xl = ROWS['home_left']
    zc = ROWS['zc']
    for a, b in views:
        for ref, x in (('B4', a), ('D4', b)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            else:
                c_.Value = int(x)
        d.calculateAll()
        print(f'view {a} {b}:', cell(d, HOME, 'E4'), '| 本月收入', round(cell(d, HOME, f'B{xl}') or 0, 2), '| 本年净利润',
              round(cell(d, HOME, f'C{xl + 4}') or 0, 2), '| 应收', round(cell(d, HOME, f'G{xl}') or 0, 2), '| 资产负债表核对',
              cell(d, ZC, f'B{zc["核对（资产－负债－权益，应为 0）"]}'), cell(d, ZC, f'C{zc["核对（资产－负债－权益，应为 0）"]}'),
              '| 应收账款第一行', cell(d, YS, 'B7'), cell(d, YS, 'F7'), '| 项目利润第一行', cell(d, XL, 'B13'), cell(d, XL, 'J13'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
    sys.exit(1 if bad else 0)
