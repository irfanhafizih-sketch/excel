"""Open the A107 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare every
number and text on the visible report sheets (首页, 门店利润表, 月度利润, 门店资产负债表, 销售分析, 进销存与毛利, 费用分析, 工资汇总,
收银到账核对, 应付供应商, 供应商对账单, 资金汇总, 折旧摊销; their hidden helper columns too) with the merged-copy recalculation.
Then switch the 首页 to other months / stores and show a few figures and every unit's 资产负债表 核对 (the reports must follow).
usage: linkcheck107.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 门店 ...]   (- = 空着)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.dont_write_bytecode = True
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
import report107
from rbase107 import ROWS, VISIBLE, HOME, SM, BSH, LR, ucol
from report107 import UC0
from layout107 import HQ

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 3] for i in range(3, len(sys.argv), 3)]
wb_ = Workbook()
wb_.remove(wb_.active)
report107.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in VISIBLE if s != SM]
MAXC = 43                                        # A..AQ (门店资产负债表's hidden calculation columns end at AQ)
want = {}                                        # sheet -> (range, [(row, col, merged value)])
for s in sheets:
    ws = m[s]
    vals = []
    rows = 0
    for r, row in enumerate(ws.iter_rows(max_col=MAXC, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, dt.datetime):
                v = (v - dt.datetime(1899, 12, 30)).days
            if (isinstance(v, (int, float)) and not isinstance(v, bool)) or (isinstance(v, str) and v != ''):
                vals.append((r, c, v))
                rows = max(rows, r)
    want[s] = (f'A1:{CL(MAXC)}{max(rows, 1)}', vals)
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
    lr, bs = ROWS['lr'], ROWS['bs']
    k0 = ROWS['home_kpi0']
    for y, mo, st in views:
        for ref, x in (('B4', y), ('D4', mo), ('F4', st)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            elif ref == 'F4':
                c_.setString(x)
            else:
                c_.Value = int(x)
        d.calculateAll()
        checks = {dd: [round(cell(d, BSH, f'{ucol(UC0, u)}{bs[dd]["check"]}') or 0, 2) for u in range(1, HQ + 2)] for dd in ('M', 'A')}
        allzero = all(v == 0 for dd in checks for v in checks[dd])
        print(f'view {y}-{mo} {st}:', cell(d, HOME, 'E3'), '| 合计 本月营业收入', round(cell(d, HOME, f'B{k0 + HQ}') or 0, 2),
              '本月净利润', round(cell(d, HOME, f'H{k0 + HQ}') or 0, 2), '本年净利润', round(cell(d, HOME, f'J{k0 + HQ}') or 0, 2),
              '| 一号店本月净利润', round(cell(d, LR, f'{ucol(UC0, 1)}{lr["M"]["profit"]}') or 0, 2),
              '| 月度利润 1月营业收入', round(cell(d, '月度利润', f'B{ROWS["mr"]["rev"]}') or 0, 2),
              '| 资产负债表核对（期末、年初，每家店、总部、合计）全是 0' if allzero else f'| 核对不是 0: {checks}')
        bad += 0 if allzero else 1
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
    sys.exit(1 if bad else 0)
