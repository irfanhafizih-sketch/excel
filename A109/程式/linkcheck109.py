"""Open the A109 report book on its own in LibreOffice, refresh its link to the entry book (separate file) until two reads agree (at
least three reads), and compare every cell of every visible report sheet (首页, 利润表, 店铺损益, 月度利润, 资产负债表, 进销存汇总, 商品分析,
平台对账, 店铺对账单, 应付供应商, 供应商对账单, 费用分析, 资金汇总, 外币汇兑, 发票汇总; columns A..V) with the merged-copy recalculation (cells
empty in the merged copy must be empty too), count the formula cells of every sheet (hidden 底稿 too) that show an error value, then set
other 首页 年份、月份、主体、店铺 and show a few figures; the 资产负债表 check (月末、年初) must be 0 for every 主体 each time.
usage: linkcheck109.py <report.xlsx> <merged recalculated copy.xlsx> [年 月 主体 店铺 ...]   (- = 空着)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
import report109
from rbase109 import ROWS, VISIBLE, HOME, SM, LR, ZC, DPL, PDZ, YD, JXC
from layout109 import N_CO

report, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 4] for i in range(3, len(sys.argv), 4)]
wb_ = Workbook()
wb_.remove(wb_.active)
report109.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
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
    """资产负债表 核对 row (月末、年初) for every 主体 column and the total"""
    out = []
    for blk in ('e', 's'):
        r_ = ROWS['zc'][blk]['chk']
        out += [cell(d, ZC, f'{CL(2 + c)}{r_}') or 0 for c in range(N_CO + 1)]
    return out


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
                print('XX', s, f'{CL(c)}{r}', '| linked:', repr(lv), '| merged:', repr(mv))
    print(f'compared {n - empty} filled cells on {len(want)} sheets ({nonzero} numbers not zero) and {empty} empty ones;',
          'linked values different from merged copy:', bad)
    errs = error_cells(d)
    print('formula cells showing an error value (all sheets, hidden ones too):', sum(n_ for _, n_, _ in errs),
          ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:8]))
    bad += sum(n_ for _, n_, _ in errs)
    chk = bs_checks()
    print('首页 A3:', cell(d, HOME, 'A3'), '| 资产负债表核对（每个主体＋合计，月末、年初）:', 'all 0' if all(abs(x) < 0.005 for x in chk) else chk)
    bad += sum(abs(x) >= 0.005 for x in chk)
    home = d.Sheets.getByName(HOME)
    h0 = ROWS['home_left']
    for y, mo, co, st in views:
        for ref, x in (('B4', y), ('D4', mo), ('F4', co), ('H4', st)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            elif ref in ('F4', 'H4'):
                c_.setString(x)
            else:
                c_.Value = int(x)
        d.calculateAll()
        chk = bs_checks()
        print(f'view {y} {mo} {co} {st}:', cell(d, HOME, 'I4'), '| 本月净销售额', round(cell(d, HOME, f'B{h0}') or 0, 2), '| 本年净利润',
              round(cell(d, HOME, f'C{h0 + 7}') or 0, 2), '| 资金余额', round(cell(d, HOME, f'F{h0}') or 0, 2), '| 应收平台款',
              round(cell(d, HOME, f'F{h0 + 2}') or 0, 2), '| 店铺损益第一家', cell(d, DPL, f"B{ROWS['dpl']['m']['list0']}"),
              '| 月度利润标题', cell(d, YD, 'A1'), '| 平台对账第一家状态', cell(d, PDZ, f"S{ROWS['pdz']['list0']}"),
              '| 进销存第一行', cell(d, JXC, 'B7'))
        print('   资产负债表核对（每个主体＋合计，月末、年初）:', 'all 0' if all(abs(x) < 0.005 for x in chk) else chk,
              '| 首页⑤', cell(d, HOME, f'B{ROWS["home_chk"]}'))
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
