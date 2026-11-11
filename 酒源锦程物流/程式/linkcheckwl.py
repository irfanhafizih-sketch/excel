"""Open the 酒源锦程物流 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare every
number and text on the report sheets with the merged-copy recalculation. Then change 首页 (年份、月份、公司) and show a few figures (the reports must follow).
usage: linkcheckwl.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 公司 ...]   (- ＝空着)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
from rbasewl import VISIBLE, HOME, LR, JSB, YH, DC, GZH, JSD
import reportwl

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 3] for i in range(3, len(sys.argv), 3)]
m = load_workbook(merged, data_only=True)
want = {}                                       # sheet -> (range, [(row, col, merged value)])
for s in VISIBLE:
    ws = m[s]
    rows, cols = ws.max_row, min(ws.max_column, 26)
    vals = []
    for row in ws.iter_rows(min_row=1, max_row=rows, max_col=cols):
        for c in row:
            v = c.value
            if isinstance(v, dt.datetime):
                v = (v - dt.datetime(1899, 12, 30)).days + (v - dt.datetime(v.year, v.month, v.day)).seconds / 86400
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


def serial(t):
    y, mo, da = (int(x) for x in t.split('-'))
    return (dt.datetime(y, mo, da) - dt.datetime(1899, 12, 30)).days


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
    home = d.Sheets.getByName(HOME)
    from openpyxl import Workbook
    reportwl.build_report(Workbook(), ext=False)
    lr = reportwl.ROWS['lr']
    for y, mo, co in views:
        for ref, v in (('B4', y), ('D4', mo)):
            c = home.getCellRangeByName(ref)
            if v == '-':
                c.setString('')
            else:
                c.Value = int(v)
        c = home.getCellRangeByName('F4')
        c.setString('' if co == '-' else co)
        d.calculateAll()
        print(f'view {y} {mo} {co}:', '| 首页', cell(d, HOME, 'G4'), '| 利润表全年运费', round(cell(d, LR, f'N{lr["　　运费收入"]}') or 0, 2),
              '| 全年净利润', round(cell(d, LR, f'N{lr["七、净利润"]}') or 0, 2), '| 结算表月末未收', round(cell(d, JSB, 'H6') or 0, 2),
              '| 单车毛利', round(cell(d, DC, 'P6') or 0, 2), '| 司机实发', round(cell(d, GZH, 'O6') or 0, 2),
              '| 月度汇总全年运费', round(cell(d, YH, 'D18') or 0, 2), '| 结算单托运方', cell(d, JSD, 'B4'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
    sys.exit(1 if bad else 0)
