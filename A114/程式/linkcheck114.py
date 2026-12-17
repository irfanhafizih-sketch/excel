"""Open the report book on its own in LibreOffice, refresh its links to the entry book [1] and the order book [2] (separate files in the
same folder) until two reads agree (at least three reads), and compare every cell of every visible report sheet (首页, 站点利润表, 利润表,
资产负债表, 站点经营分析, 分时电量分析, 枪口利用率, 站点月度趋势, 电费分析, 场地租金分成, 平台对账, 往来账龄, 资金汇总, 费用明细, 折旧摊销, 股东投入;
every column the
merged copy has) with the merged-copy recalculation (cells empty in the merged copy must be empty too), count the formula cells of every
sheet (hidden 底稿 too) that show an error value, then set other 首页 年份、月份、站点报表期间 and show a few figures; each time the
资产负债表 check (期末、年初、开账) must be 0 and 站点利润表「没有列出来的站点」must be empty.
usage: linkcheck114.py [--nolink] <report.xlsx> <merged recalculated copy.xlsx> [年 月 期间 ...]   (- = 空着)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from openpyxl.utils.datetime import to_excel
from linktest import Office, cell, refresh
import report114
from rbase114 import ROWS, VISIBLE, HOME, SM, ZCB as ZC, ZLR

nolink = '--nolink' in sys.argv
argv = [a for a in sys.argv if a != '--nolink']
report, merged = argv[1], argv[2]
views = [argv[i:i + 3] for i in range(3, len(argv), 3)]
assert all(len(v) == 3 for v in views), 'views are 年 月 期间 triples'
wb_ = Workbook()
wb_.remove(wb_.active)
report114.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}                                        # sheet -> (range, [(row, col, merged value)])
for s in sheets:
    ws = m[s]
    vals = []
    rows = cols = 0
    for r, row in enumerate(ws.iter_rows(values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, dt.datetime):
                v = to_excel(v)
            elif isinstance(v, dt.time):                 # openpyxl reads a date-formatted 0 as 00:00:00
                v = (v.hour * 3600 + v.minute * 60 + v.second) / 86400
            if isinstance(v, bool):
                v = int(v)
            vals.append((r, c, v if v is not None else ''))
            if (isinstance(v, (int, float))) or (isinstance(v, str) and v != ''):
                rows, cols = max(rows, r), max(cols, c)
    vals = [x for x in vals if x[0] <= rows and x[1] <= cols]
    want[s] = (f'A1:{CL(max(cols, 1))}{max(rows, 1)}', vals)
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


def checks():
    """资产负债表 核对 row (期末、年初、开账) and 站点利润表「没有列出来的站点」(营业收入、净利润)"""
    r_ = ROWS['zc_chk']
    zl = ROWS['zlr_rows']
    return [cell(d, ZC, f'{c}{r_}') or 0 for c in 'BCD'] + [cell(d, ZLR, f'D{zl["rev"]}') or 0, cell(d, ZLR, f'D{zl["np"]}') or 0]


def show(x):
    return round(x, 2) if isinstance(x, float) else x


def figures():
    b = lambda k: show(cell(d, HOME, f'B{ROWS["home_" + k]}') or 0)
    c3 = lambda k: show(cell(d, HOME, f'C{ROWS["home_" + k]}') or 0)
    zl = ROWS['zlr_rows']
    return (f'{cell(d, HOME, "A1")} | 本月营业收入 {b("ydd_rev")} | 本月净利润 {b("ydd_np")} | 本年净利润 {c3("ydd_np")} | '
            f'货币资金 {show(cell(d, HOME, "G" + str(ROWS["home_bal0"])))} | 站点利润表 {cell(d, ZLR, "A1")}：合计净利润 '
            f'{show(cell(d, ZLR, "B" + str(zl["np"])) or 0)}，公共 {show(cell(d, ZLR, "C" + str(zl["np"])) or 0)}')


try:
    t0 = time.time()
    d = o.open(report, update=not nolink)
    if not nolink:
        d.calculateAll()
        refresh(o, d)
        refresh(o, d)
    d.calculateAll()
    live = snap()
    rounds, stable = 1, False
    while rounds < 10 and not nolink:                  # LibreOffice fills its link cache bit by bit: refresh until two reads agree (at least 3 reads)
        refresh(o, d)
        d.calculateAll()
        again = snap()
        rounds += 1
        stable = again == live
        live = again
        if stable and rounds >= 3:
            break
    if nolink:
        print('report opened (links not updated: the values saved in the link caches) in', round(time.time() - t0, 1), 's')
    else:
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
    chk = checks()
    print(figures())
    print('   资产负债表核对（期末、年初、开账）、站点利润表没有列出来的站点（营业收入、净利润）:',
          'all 0' if all(abs(x) < 0.005 for x in chk) else chk)
    bad += sum(abs(x) >= 0.005 for x in chk)
    home = d.Sheets.getByName(HOME)
    for y, mo, per in views:
        for ref, x in (('B4', y), ('D4', mo), ('F4', per)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            elif ref == 'F4':
                c_.setString(x)
            else:
                c_.Value = int(x)
        d.calculateAll()
        chk = checks()
        print(f'view {y} {mo} {per}:', figures())
        print('   资产负债表核对（期末、年初、开账）、站点利润表没有列出来的站点（营业收入、净利润）:',
              'all 0' if all(abs(x) < 0.005 for x in chk) else chk)
        bad += sum(abs(x) >= 0.005 for x in chk)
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
