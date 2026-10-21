"""Open the A083 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare
figures with the merged-copy recalculation (首页, 利润表, 月度利润, 资产负债表, 现金流量表, 单车核算, 整车库存, 销售分析, 售后分析, 门店经营,
厂家往来, 往来对账, 资金余额表, 费用分析, 折旧摊销, 流水查询). Then switch 首页 to other months / stores and show a few figures (the reports
must follow).
usage: linkcheck83.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 门店 ...]"""
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from linktest import Office, cell, refresh
import report83
from report83 import ROWS

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 3] for i in range(3, len(sys.argv), 3)]
wb_ = Workbook()
wb_.remove(wb_.active)
report83.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True)
cells = []
for sheet, cols, r0, r1 in (('首页', 'BCDEI', 3, 35), ('利润表', 'CDEFGHIJK', 5, 100), ('月度利润', 'CDEFGHIJKLMNO', 5, 100),
                            ('资产负债表', 'CDEFGHIJMNOPQR', 5, 75), ('现金流量表', 'CDEFGHIJ', 5, 35), ('单车核算', 'IJKLMNOPQRSTUV', 7, 60),
                            ('整车库存', 'CDEFG', 6, 30), ('整车库存', 'HILM', ROWS['kc_first'], ROWS['kc_first'] + 30),
                            ('销售分析', 'CDEFGHIJK', 7, 140), ('售后分析', 'BCDEFGHIJKLM', 6, 30), ('门店经营', 'CDEFGHIJ', 5, 40),
                            ('厂家往来', 'CDEFGHIJKLMNOPQRS', 6, 17), ('往来对账', 'DEFGIJK', 6, 60), ('资金余额表', 'CDEFGHIJKL', 6, 50),
                            ('费用分析', 'CDEFGHIJKLMNO', 5, 100), ('折旧摊销', 'GHIJKL', 5, 15), ('流水查询', 'IJK', 7, 40)):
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
    mr, kc = ROWS['mr'], ROWS['kc_total']
    for y, mo, st in views:
        home.getCellRangeByName('B4').Value = int(y)
        home.getCellRangeByName('D4').Value = int(mo)
        home.getCellRangeByName('F4').String = st
        d.calculateAll()
        print(f'view {y}-{mo} {st}:', '本月新车销量（三店、合计）', [cell(d, '首页', f'{c}7') for c in 'BCDE'],
              '| 本月利润合计', round(cell(d, '首页', 'E16') or 0, 2), '| 本年利润合计', round(cell(d, '首页', 'E17') or 0, 2),
              '| 货币资金合计', round(cell(d, '首页', 'E18') or 0, 2), '| 核对 期末/年初', cell(d, '首页', 'I7'), cell(d, '首页', 'I8'),
              '| 月度利润 1月利润', cell(d, '月度利润', f'C{mr["profit"]}'), '| 整车库存台数', cell(d, '整车库存', f'C{kc}'),
              '| 单车核算', cell(d, '单车核算', 'A4'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
