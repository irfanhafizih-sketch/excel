"""Open the A082 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare
figures with the merged-copy recalculation (首页, 利润表, 资产负债表, 收入汇总, 成本汇总, 设备收益, 设备状态表, 往来, 对账单, 资金月报).
Then switch 首页 to other months and show a few figures (the reports must follow the selectors).
usage: linkcheck82.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 ...]"""
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from linktest import Office, cell, refresh

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
m = load_workbook(merged, data_only=True)
cells = []
for sheet, cols, r0, r1 in (('首页', 'BCF', 3, 35), ('利润表', 'BCDEFGHIJKLMN', 5, 70), ('资产负债表', 'CDGHKL', 5, 40),
                            ('收入汇总', 'DEFGHIJKLMN', 3, 30), ('成本汇总', 'BCDEFGHIJKLMN', 5, 60), ('设备收益', 'GHIJKLMNOPQRST', 5, 20),
                            ('设备状态表', 'FHJKPQRS', 5, 20), ('应收账款', 'DEFGHI', 5, 25), ('应付及其他往来', 'DEFGHIKLM', 5, 25),
                            ('对账单', 'BDFHIJKLMNO', 7, 80), ('资金月报', 'DEFGHIJKL', 5, 27)):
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
    nonzero = 0
    for (s, c), live in zip(cells, snap()):
        mv = m[s][c].value
        ok = same(live, mv)
        bad += not ok
        nonzero += isinstance(mv, (int, float)) and abs(mv) > 0.005
        if not ok and bad <= 30:
            print('XX', s, c, '| linked:', live, '| merged:', mv)
    print(f'compared {len(cells)} figures ({nonzero} not zero); linked values different from merged copy:', bad)
    print('首页 A3:', cell(d, '首页', 'A3'))
    home = d.Sheets.getByName('首页')
    for y, mo in views:
        home.getCellRangeByName('B4').Value = int(y)
        home.getCellRangeByName('E4').Value = int(mo)
        d.calculateAll()
        print(f'view {y}-{mo}:', '本月 收入/成本/利润', [round(cell(d, '首页', f'B{r}'), 2) for r in (8, 9, 13)],
              '| 本年利润', round(cell(d, '首页', 'C13'), 2), '| 资产总计', round(cell(d, '首页', 'F12'), 2),
              '| 核对 期末/年初', cell(d, '首页', 'F17'), cell(d, '首页', 'F18'), '| 待查', cell(d, '首页', 'F19'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
