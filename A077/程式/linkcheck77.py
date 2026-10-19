"""Open the A077 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare
figures with the merged-copy recalculation (首页, 资产负债表, 利润表, 现金流量表, 科目余额表, 应收／应付汇总, 薪资汇总, …).
Then switch 首页 to other months and show a few figures (the reports must follow the selectors).
usage: linkcheck77.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 ...]"""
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
for sheet, cols, r0, r1 in (('首页', 'BCE', 7, 50), ('资产负债表', 'CDGH', 5, 40), ('利润表', 'DEFGHIJKLMNOP', 5, 125),
                            ('现金流量表', 'CDFGHIJKLMNOPQ', 5, 32), ('科目余额表', 'DEFGHIJKL', 6, 120),
                            ('应收账款汇总表', 'CDEFGHIJKLMNOPQRSTUV', 6, 60), ('应付账款汇总表', 'CDEFGHIJKLMNOPQRSTU', 6, 40),
                            ('薪资汇总表', 'CDEFGHIJKLMNOPQRST', 6, 120), ('固定资产折旧表', 'FIJKL', 4, 30), ('借款汇总', 'HIJKLMNOP', 4, 20),
                            ('记账凭证', 'DE', 8, 60), ('费用汇总', 'DEFGHIJKLMNOP', 5, 70), ('发票管理', 'BCDEFGHIJK', 5, 30),
                            ('资金月报', 'DEFG', 5, 40)):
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
    home = d.Sheets.getByName('首页')
    for y, mo in views:
        home.getCellRangeByName('B4').Value = int(y)
        home.getCellRangeByName('E4').Value = int(mo)
        d.calculateAll()
        print(f'view {y}-{mo}:', '收入/成本/费用/利润', [round(cell(d, '首页', f'E{r}'), 2) for r in (7, 8, 9, 10)],
              '| 资产总计', round(cell(d, '首页', 'E11'), 2), '| 提示（不平/漏登）', cell(d, '首页', 'B34'), cell(d, '首页', 'B43'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
