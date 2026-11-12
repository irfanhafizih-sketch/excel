"""Open the A079 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare
figures with the merged-copy recalculation (首页, 利润表, 月度利润, 资产负债表, 资金余额表, 收银到账核对, 应收应付汇总, 供应商对账表,
联营毛利, 进销存, 调拨报损领用, 折旧摊销, 流水查询). Then switch 首页 to other months / stores and show a few figures (the reports must follow).
usage: linkcheck79.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 门店 ...]"""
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
for sheet, cols, r0, r1 in (('首页', 'BCDEI', 3, 35), ('利润表', 'CDEFGHIJ', 5, 80), ('月度利润', 'CDEFGHIJKLMNO', 5, 80),
                            ('资产负债表', 'CDEFGHIJMNOPQR', 5, 45), ('资金余额表', 'CDEFGHIJKL', 6, 50), ('收银到账核对', 'BCDEFGHI', 5, 40),
                            ('应收应付汇总', 'EFGHIJKLMNO', 5, 40), ('供应商对账表', 'BCDEFGHI', 7, 60), ('联营毛利', 'DEFGHIKLMN', 5, 20),
                            ('进销存', 'BCDEFGHIJKM', 5, 18), ('调拨报损领用', 'BCDEFG', 5, 88), ('折旧摊销', 'GHIJKL', 5, 12), ('流水查询', 'IJK', 7, 40),
                            ('费用分析', 'CDEFGHIJKLMNO', 5, 40)):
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
    for y, mo, st in views:
        home.getCellRangeByName('B4').Value = int(y)
        home.getCellRangeByName('D4').Value = int(mo)
        home.getCellRangeByName('F4').String = st
        d.calculateAll()
        print(f'view {y}-{mo} {st}:', '本月营业收入（三店、合计）', [round(cell(d, '首页', f'{c}7') or 0, 2) for c in 'BCDE'],
              '| 本年利润合计', round(cell(d, '首页', 'E12') or 0, 2), '| 资产总计合计', round(cell(d, '首页', 'E18') or 0, 2),
              '| 核对 期末/年初', cell(d, '首页', 'I7'), cell(d, '首页', 'I8'), '| 月度利润 1月收入', cell(d, '月度利润', 'C6'),
              '| 进销存月末', cell(d, '进销存', 'K17'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
