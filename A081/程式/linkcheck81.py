"""Open the A081 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare
figures with the merged-copy recalculation (首页, 利润表, 月度利润, 资产负债表, 库存表, 盘点表, 加工成本, 车次利润, 库存流水, 销售汇总,
采购汇总, 运费汇总, 往来对账, 资金报表, 费用分析, 税费试算, 税费汇总, 合同执行, 业务查询, 合作项目汇总). Then switch 首页 to other months /
companies and show a few figures (the reports must follow).
usage: linkcheck81.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 公司 ...]"""
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from linktest import Office, cell, refresh
import report81
from rbase81 import ROWS

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 3] for i in range(3, len(sys.argv), 3)]
wb_ = Workbook()
wb_.remove(wb_.active)
report81.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True)
cells = []
for sheet, cols, r0, r1 in (('首页', 'BCDEFGH', 3, 80), ('利润表', 'BCEFGHIJK', 5, 40), ('月度利润', 'BCDEFGHIJKLMN', 5, 40),
                            ('资产负债表', 'BCDEF', 5, 40), ('库存表', 'DEFGHIJKLMNOPQRSTUVW', 6, 90), ('盘点表', 'DEFGHIJ', 6, 70),
                            ('加工成本', 'B', 6, 14), ('加工成本', 'EFHIKLMNO', 18, 70), ('车次利润', 'JKLMNOPQRST', 6, 260),
                            ('库存流水', 'IJKLMNO', 6, 300), ('销售汇总', 'BCDEFGHIJLMN', 6, 160), ('采购汇总', 'BCDEFGHIJ', 6, 160),
                            ('运费汇总', 'BCDEFGHIJ', 6, 160), ('往来对账', 'FGHJ', 6, 330), ('资金报表', 'DEFGHIJK', 6, 130),
                            ('费用分析', 'DEFGHIJKLMNOPQ', 6, 70), ('税费试算', 'BC', 6, 50), ('税费汇总', 'BCDEFGHIJKLMN', 6, 20),
                            ('合同执行', 'HIJKLMNOP', 6, 30), ('业务查询', 'FGKLM', 8, 60), ('合作项目汇总', 'EFGHIJKLMNOP', 6, 60)):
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
    lr, bs = ROWS['lr'], ROWS['bs']
    for y, mo, co in views:
        home.getCellRangeByName('B4').Value = int(y)
        home.getCellRangeByName('D4').Value = int(mo)
        home.getCellRangeByName('F4').String = co
        d.calculateAll()
        print(f'view {y}-{mo} {co}:', '本月销量、本年销量', cell(d, '首页', 'B8'), cell(d, '首页', 'C8'),
              '| 本月毛利', round(cell(d, '首页', 'B10') or 0, 2), '| 本年净利润', round(cell(d, '首页', 'C13') or 0, 2),
              '| 资金', round(cell(d, '首页', 'F10') or 0, 2), '| 资产负债表核对', [cell(d, '资产负债表', f'{c}{bs["核对：资产－负债－权益（应为 0）"]}') for c in 'BC'],
              '| 利润表 本月营业收入', round(cell(d, '利润表', f'B{lr["一、营业收入"]}') or 0, 2), '| 库存表合计金额', cell(d, '库存表', f'S{ROWS["kc_total"]}'))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
