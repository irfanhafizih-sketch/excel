"""Open the A080 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare every
number and text on the visible report sheets (首页, 营收表, 利润表, 现金流量表, 资产负债表, 油罐进销存, 进油成本, 商品进销存, 挂账对账,
往来余额, 资金报表, 费用分析, 摊销明细, 工资汇总, 税费测算) with the merged-copy recalculation. Then switch 首页 to other months and
show a few figures (the reports must follow).
usage: linkcheck80.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 ...]"""
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
import report80
from rbase80 import ROWS, VISIBLE, HOME, BSH, LR, SM

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
wb_ = Workbook()
wb_.remove(wb_.active)
report80.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}                                       # sheet -> (range, [(row, col, merged value)])
for s in sheets:
    ws = m[s]
    rows, cols = ws.max_row, ws.max_column
    vals = []
    for row in ws.iter_rows(min_row=1, max_row=rows, max_col=cols):
        for c in row:
            v = c.value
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
    print('首页 A3:', cell(d, HOME, 'A3'))
    home = d.Sheets.getByName(HOME)
    k, bs, lr = ROWS['home_key'], ROWS['bs'], ROWS['lr']
    for y, mo in views:
        home.getCellRangeByName('B4').Value = int(y)
        home.getCellRangeByName('D4').Value = int(mo)
        d.calculateAll()
        print(f'view {y}-{mo}:', '本月汽油、柴油销量', round(cell(d, HOME, f'B{k}') or 0, 2), round(cell(d, HOME, f'B{k + 1}') or 0, 2),
              '| 本月营业收入', round(cell(d, HOME, f'B{k + 2}') or 0, 2), '| 本年净利润', round(cell(d, HOME, f'D{k + 9}') or 0, 2),
              '| 资金', round(cell(d, HOME, f'F{k}') or 0, 2), '| 资产负债表核对', [cell(d, BSH, f'{c}{bs["核对"]}') for c in 'BC'],
              '| 利润表 本月营业收入', round(cell(d, LR, f'{CL(1 + int(mo))}{lr["营业收入合计"]}') or 0, 2))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
    sys.exit(1 if bad else 0)
