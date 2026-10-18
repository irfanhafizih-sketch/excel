"""Open an A078 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare
figures with the merged-copy recalculation: every 示范核对 row (if the sheet exists) plus 首页 and 资产负债表 figures.
Then switch 首页 to another company / month and compare again (the report must follow the selectors).
usage: linkcheck78.py <report.xlsx> <merged recalculated copy.xlsx> [公司 年 月 ...]"""
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from linktest import Office, cell, refresh

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 3] for i in range(3, len(sys.argv), 3)]
m = load_workbook(merged, data_only=True)
cells = []
if '示范核对' in m.sheetnames:
    ws = m['示范核对']
    cells += [('示范核对', f'C{r}') for r in range(5, ws.max_row + 1) if ws[f'A{r}'].value]
for r in range(7, 18):
    for c in 'BCDE':
        cells.append(('首页', f'{c}{r}'))
bs = m['资产负债表']
for r in range(5, bs.max_row + 1):
    if bs[f'B{r}'].value is not None:
        cells.append(('资产负债表', f'B{r}'))
o = Office(trusted=[os.path.dirname(os.path.abspath(report))])
d = None
bad = 0


def same(a, b):
    if isinstance(b, (int, float)) and not isinstance(b, bool):
        return isinstance(a, float) and abs(a - b) < 0.005
    return (a or '') == (b or '')


try:
    t0 = time.time()
    d = o.open(report)
    d.calculateAll()
    refresh(o, d)
    refresh(o, d)
    d.calculateAll()
    snap = lambda: [cell(d, s, c) for s, c in cells]
    first = snap()
    refresh(o, d)
    d.calculateAll()
    print('report opened + links refreshed in', round(time.time() - t0, 1), 's;', 'stable' if snap() == first else 'CHANGED between reads')
    for (s, c), live in zip(cells, snap()):
        mv = m[s][c].value
        ok = same(live, mv)
        bad += not ok
        if not ok or s == '示范核对':
            label = m[s][f'A{c[1:]}'].value
            print(('ok ' if ok else 'XX '), s, c, label, '| linked:', live, '| merged:', mv)
    print('linked values different from merged copy:', bad)
    # switch the selectors and show a few figures (the report must follow)
    home = d.Sheets.getByName('首页')
    for co, y, mo in views:
        home.getCellRangeByName('B4').String = co
        home.getCellRangeByName('D4').Value = int(y)
        home.getCellRangeByName('F4').Value = int(mo)
        d.calculateAll()
        print(f'view {co} {y}-{mo}:', '本月利润', [cell(d, '首页', f'{c}9') for c in 'BCDE'], '| BS check', [cell(d, '资产负债表', f'{c}{bs.max_row}') for c in 'BCDE'],
              '| 应收合计', cell(d, '应收汇总', 'H5'), '| 应付合计', cell(d, '应付汇总', 'H5'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
