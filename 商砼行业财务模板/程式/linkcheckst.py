"""Open the 商砼 report book on its own in LibreOffice, refresh its link to the entry book (separate file) until two reads agree (at
least three reads), and compare every cell of every visible report sheet (首页, 利润表, 资产负债表, 方量统计, 单方成本, 项目毛利, 运距分析,
原材料进销存, 车辆分析, 应收账款, 对账单, 应付账款, 工资汇总, 折旧摊销, 资金汇总; columns A..V) with the merged-copy recalculation (cells empty in the
merged copy must be empty too), count the formula cells of every sheet (hidden 底稿 too) that show an error value, then set other
首页 年份、月份 and show a few figures; the 资产负债表 check (月末、年初、开账) must be 0 each time.
usage: linkcheckst.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 ...]   (- = 空着)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from linktest import Office, cell, refresh
import reportst
from rbasest import ROWS, VISIBLE, HOME, SM, ZC, XMM, YS

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
wb_ = Workbook()
wb_.remove(wb_.active)
reportst.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}                                        # sheet -> (range, [(row, col, merged value)])
for s in sheets:
    ws = m[s]
    vals = []
    rows = 0
    for r, row in enumerate(ws.iter_rows(max_col=22, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, dt.datetime):
                v = (v - dt.datetime(1899, 12, 30)).total_seconds() / 86400
            if isinstance(v, bool):
                v = int(v)
            vals.append((r, c, v if v is not None else ''))
            if (isinstance(v, (int, float))) or (isinstance(v, str) and v != ''):
                rows = max(rows, r)
    vals = [x for x in vals if x[0] <= rows]
    want[s] = (f'A1:V{max(rows, 1)}', vals)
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


def bs_checks():
    """资产负债表 核对 row: 月末、年初、开账"""
    r_ = ROWS['zc_chk']
    return [cell(d, ZC, f'{c}{r_}') or 0 for c in 'BCD']


def show(x):
    return round(x, 2) if isinstance(x, float) else x


try:
    t0 = time.time()
    d = o.open(report)
    d.calculateAll()
    refresh(o, d)
    refresh(o, d)
    d.calculateAll()
    live = snap()
    rounds, stable = 1, False
    while rounds < 10:                  # LibreOffice fills its link cache bit by bit: refresh until two reads agree (at least 3 reads)
        refresh(o, d)
        d.calculateAll()
        again = snap()
        rounds += 1
        stable = again == live
        live = again
        if stable and rounds >= 3:
            break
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
                print('XX', s, f'{chr(64 + c) if c <= 26 else c}{r}', '| linked:', repr(lv), '| merged:', repr(mv))
    print(f'compared {n - empty} filled cells on {len(want)} sheets ({nonzero} numbers not zero) and {empty} empty ones;',
          'linked values different from merged copy:', bad)
    errs = error_cells(d)
    print('formula cells showing an error value (all sheets, hidden ones too):', sum(n_ for _, n_, _ in errs),
          ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:8]))
    bad += sum(n_ for _, n_, _ in errs)
    chk = bs_checks()
    print('首页 A1:', cell(d, HOME, 'A1'), '| 资产负债表核对（月末、年初、开账）:', 'all 0' if all(abs(x) < 0.005 for x in chk) else chk)
    bad += sum(abs(x) >= 0.005 for x in chk)
    home = d.Sheets.getByName(HOME)
    for y, mo in views:
        for ref, x in (('B4', y), ('D4', mo)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            else:
                c_.Value = int(x)
        d.calculateAll()
        chk = bs_checks()
        b = lambda i: show(cell(d, HOME, f'B{ROWS[f"home_biz_{i}"]}') or 0)
        bad += abs(cell(d, XMM, f'L{ROWS["xmm_chk"]}') or 0) >= 0.005
        c3 = lambda i: show(cell(d, HOME, f'C{ROWS[f"home_biz_{i}"]}') or 0)
        print(f'view {y} {mo}:', cell(d, HOME, 'A1'), '| 本月方量', b(0), '| 本月营业收入', b(2), '| 本月毛利', b(4), '| 本年净利润', c3(9),
              '| 应收', show(cell(d, HOME, f'F{ROWS["home_ar_0"]}')), '| 货币资金', show(cell(d, HOME, f'B{ROWS["home_money_0"]}')),
              '| 项目毛利核对', show(cell(d, XMM, f'L{ROWS["xmm_chk"]}')), '| 应收账款第一个', cell(d, YS, f'A{ROWS["ys_list"]}'))
        print('   资产负债表核对（月末、年初、开账）:', 'all 0' if all(abs(x) < 0.005 for x in chk) else chk)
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
