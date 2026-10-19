"""Open the A054 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare
figures with the merged-copy recalculation (首页, 资产负债表, 利润表, 三家对比, 往来, 物资). Then switch 首页 to other
companies / months and show a few figures (the report must follow the selectors).
usage: linkcheck54.py <report.xlsx> <merged recalculated copy.xlsx> [公司 矿区 年 月 ...]"""
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from linktest import Office, cell, refresh

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 4] for i in range(3, len(sys.argv), 4)]
m = load_workbook(merged, data_only=True)
cells = []
for sheet, cols, r0, r1 in (('首页', 'BD', 7, 75), ('资产负债表', 'BCD', 5, 45), ('利润表', 'BD', 6, 140), ('三家对比', 'BCDFGH', 5, 45),
                            ('往来', 'CDEFGH', 6, 20), ('物资', 'BCDEFGHIJK', 5, 40)):
    ws = m[sheet]
    for r in range(r0, r1 + 1):
        for c in cols:
            v = ws[f'{c}{r}'].value
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                cells.append((sheet, f'{c}{r}'))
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
        if not ok and bad <= 30:
            print('XX', s, c, m[s][f'A{c[1:]}'].value, '| linked:', live, '| merged:', mv)
    print(f'compared {len(cells)} figures; linked values different from merged copy:', bad)
    home = d.Sheets.getByName('首页')
    for co, mine, y, mo in views:
        home.getCellRangeByName('B4').String = co
        home.getCellRangeByName('D4').String = mine
        home.getCellRangeByName('F4').Value = int(y)
        home.getCellRangeByName('H4').Value = int(mo)
        d.calculateAll()
        print(f'view {co} {mine} {y}-{mo}:', '收入/成本/利润', [cell(d, '首页', f'B{r}') for r in (7, 8, 9)], '| 现金', cell(d, '首页', 'B23'),
              '| BS check', [cell(d, '资产负债表', f'{c}34') for c in 'BCD'], '| 利润表核对', cell(d, '利润表', 'B131'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
