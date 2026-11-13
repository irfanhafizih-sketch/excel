"""Open the A100 report book on its own in LibreOffice, refresh its link to the entry book (separate file), and compare every
number and text on every visible report sheet (首页, 利润表, 资产负债表, 项目损益, 项目明细, 应收账款, 应付账款, 合同执行, 合同对账单,
质保金跟踪, 发票跟踪, 发票汇总, 维保管理, 维保分户账, 维保人提成, 业务模块汇总, 资金汇总, 资金日记账, 承兑汇票, 往来款; columns A..W) with the
merged-copy recalculation (cells empty in the merged copy must be empty too), count the formula cells of every sheet (hidden 底稿 too)
that show an error value, then set other 首页 起止日期 and show a few figures (the reports must follow, the 资产负债表 must balance).
usage: linkcheck100.py <report.xlsx> <merged recalculated copy.xlsx> [起始 截止 ...]   (yyyy-mm-dd, - = 空)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
import report100
from rbase100 import ROWS, VISIBLE, HOME, SM, YS, HT, PLS, BSS, XMS

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
wb_ = Workbook()
wb_.remove(wb_.active)
report100.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}                                        # sheet -> (range, [(row, col, merged value)])
for s in sheets:
    ws = m[s]
    vals = []
    rows = 0
    for r, row in enumerate(ws.iter_rows(max_col=23, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, dt.datetime):
                v = (v - dt.datetime(1899, 12, 30)).days
            if isinstance(v, bool):
                v = int(v)
            vals.append((r, c, v if v is not None else ''))
            if (isinstance(v, (int, float))) or (isinstance(v, str) and v != ''):
                rows = max(rows, r)
    vals = [x for x in vals if x[0] <= rows]
    want[s] = (f'A1:W{max(rows, 1)}', vals)
m.close()
o = Office(trusted=[os.path.dirname(os.path.abspath(report))])
d = None
bad = 0


def same(a, b):
    if isinstance(b, (int, float)) and not isinstance(b, bool):
        return isinstance(a, float) and abs(a - b) < 0.005
    return (a or '') == (b or '')


def error_cells(doc):
    """[(sheet, number of formula cells whose result is an error, first addresses)] for every sheet that has any"""
    out = []
    sheets_ = doc.Sheets
    for k in range(sheets_.Count):
        sh = sheets_.getByIndex(k)
        q = sh.queryFormulaCells(4)              # com.sun.star.sheet.FormulaResult.ERROR
        n_ = sum((a.EndColumn - a.StartColumn + 1) * (a.EndRow - a.StartRow + 1) for a in q.getRangeAddresses())
        if n_:
            out.append((sh.Name, n_, q.getRangeAddressesAsString()[:120]))
    return out


def snap():
    out = {}
    for s, (rng, vals) in want.items():
        arr = d.Sheets.getByName(s).getCellRangeByName(rng).getDataArray()
        out[s] = [arr[r - 1][c - 1] for r, c, _ in vals]
    return out


def serial(x):
    y, mo, dd = (int(t) for t in x.split('-'))
    return (dt.date(y, mo, dd) - dt.date(1899, 12, 30)).days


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
    n = nonzero = empty = 0
    for s, (rng, vals) in want.items():
        for (r, c, mv), lv in zip(vals, live[s]):
            n += 1
            ok = same(lv, mv)
            bad += not ok
            nonzero += isinstance(mv, (int, float)) and abs(mv) > 0.005
            empty += mv == ''
            if not ok and bad <= 30:
                print('XX', s, f'{CL(c)}{r}', '| linked:', repr(lv), '| merged:', repr(mv))
    print(f'compared {n - empty} filled cells on {len(want)} sheets ({nonzero} numbers not zero) and {empty} empty ones;',
          'linked values different from merged copy:', bad)
    errs = error_cells(d)
    print('formula cells showing an error value (all sheets, hidden ones too):', sum(n_ for _, n_, _ in errs),
          ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:8]))
    bad += sum(n_ for _, n_, _ in errs)
    print('首页 A3:', cell(d, HOME, 'A3'))
    home = d.Sheets.getByName(HOME)
    xl, xr_ = ROWS['home_left'], ROWS['home_right']
    for a, b in views:
        for ref, x in (('B4', a), ('D4', b)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            else:
                c_.Value = serial(x)
        d.calculateAll()
        print(f'view {a}～{b}:', cell(d, HOME, 'E4'), '| 开单', round(cell(d, HOME, f'B{xl}') or 0, 2), '| 收客户款',
              round(cell(d, HOME, f'B{xl + 1}') or 0, 2), '| 应收', round(cell(d, HOME, f'G{xr_}') or 0, 2), '| 逾期',
              round(cell(d, HOME, f'G{xr_ + 2}') or 0, 2), '| 资金余额', round(cell(d, HOME, f'G{xr_ + 9}') or 0, 2),
              '| 应收账款第一行', cell(d, YS, 'B7'), cell(d, YS, 'F7'), '| 合同执行第一行', cell(d, HT, 'C6'), cell(d, HT, 'L6'),
              '| 本期净利润', round(cell(d, PLS, f"C{ROWS['pl']['rows'][('np', None)]}") or 0, 2),
              '| 资产负债表核对', cell(d, BSS, f"B{ROWS['bs']['rows']['chk']}"), cell(d, BSS, f"C{ROWS['bs']['rows']['chk']}"),
              '| 项目损益核对', cell(d, XMS, f"J{ROWS['xm']['n']['chk']}"))
        ev = error_cells(d)
        if ev:
            bad += sum(n_ for _, n_, _ in ev)
            print('   error values after the switch:', ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in ev[:8]))
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
    sys.exit(1 if bad else 0)
