"""Open the A089 report book on its own in LibreOffice, refresh its link to the entry book (separate file in the same folder) until two
reads agree (at least three reads), and compare every cell of every visible report sheet (columns A..V) with the merged-copy
recalculation (cells empty in the merged copy must be empty too), count the formula cells of every sheet (hidden 底稿 too) that show
an error value, then set other 首页 年份、月份、起始日期、截止日期、利润期间 and show a few figures; the 资产负债表 check must be 0 each
time (第四版).
usage: linkcheck89.py [--nolink] <report.xlsx> <merged recalculated copy.xlsx> [年 月 起始 截止 期间 ...]   (- = 空着; dates yyyy-mm-dd;
       期间 本月／本年／区间)
--nolink: open the report book without updating the link (WPS / Excel when the link is not refreshed): the values come from the
link cache build89 writes, and must still match the merged copy."""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from linktest import Office, cell, refresh
from rbase89 import VISIBLE, HOME

argv = sys.argv[1:]
NOLINK = '--nolink' in argv          # do not update the link: everything comes from the link cache in the report book
argv = [a for a in argv if a != '--nolink']
report, merged = argv[0], argv[1]
views = [argv[i:i + 5] for i in range(2, len(argv), 5)]
EPOCH = dt.datetime(1899, 12, 30)
m = load_workbook(merged, data_only=True, read_only=True)
sheets = list(VISIBLE)
want = {}                                        # sheet -> (range, [(row, col, merged value)])
for s in sheets:
    ws = m[s]
    vals = []
    rows = 0
    for r, row in enumerate(ws.iter_rows(max_col=22, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, dt.datetime):
                v = (v - EPOCH).total_seconds() / 86400
            if isinstance(v, dt.time):
                v = 0.0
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


def show(x):
    return round(x, 2) if isinstance(x, float) else x


def figures():
    g = lambda ref: show(cell(d, HOME, ref))
    return (f'{cell(d, HOME, "A1")} | 区间 {cell(d, HOME, "D5")} | 本月营业收入 {g("B9")} | 本年营业收入 {g("C9")} | 本月利润 {g("B12")}'
            f' | 本年利润 {g("C12")} | 资金合计 {g("F9")} | 负债合计 {g("F10")} | 资产金额 {g("F11")}')


try:
    t0 = time.time()
    if NOLINK:
        d = o.open(report, update=False)
        d.calculateAll()
        live = snap()
        d.calculateAll()
        again = snap()
        print('report opened WITHOUT updating the link (values from the link cache), recalculated in', round(time.time() - t0, 1), 's;',
              'stable' if again == live else 'still CHANGING', flush=True)
        live = again
    else:
        d = o.open(report)
        d.calculateAll()
        refresh(o, d)
        refresh(o, d)
        d.calculateAll()
        live = snap()
        rounds, stable = 1, False
        while rounds < 10:              # LibreOffice fills its link cache bit by bit: refresh until two reads agree (at least 3 reads)
            refresh(o, d)
            d.calculateAll()
            again = snap()
            rounds += 1
            stable = again == live
            live = again
            if stable and rounds >= 3:
                break
        print('report opened + links refreshed in', round(time.time() - t0, 1), 's;',
              f'stable after {rounds} reads' if stable else 'still CHANGING', flush=True)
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
          'linked values different from merged copy:', bad, flush=True)
    errs = error_cells(d)
    print('formula cells showing an error value (all sheets, hidden ones too):', sum(n_ for _, n_, _ in errs),
          ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:8]), flush=True)
    bad += sum(n_ for _, n_, _ in errs)
    chk = cell(d, HOME, 'F12') or 0
    print(figures(), '| 资产负债表核对:', show(chk), flush=True)
    bad += abs(chk) >= 0.005
    home = d.Sheets.getByName(HOME)
    for y, mo, lo, hi, per in views:
        for ref, x in (('B4', y), ('D4', mo), ('F4', lo), ('H4', hi), ('B5', per)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            elif ref == 'B5':
                c_.setString(x)
            elif '-' in x:
                c_.Value = (dt.datetime.strptime(x, '%Y-%m-%d') - EPOCH).days
            else:
                c_.Value = int(x)
        d.calculateAll()
        chk = cell(d, HOME, 'F12') or 0
        print(f'view {y} {mo} {lo} {hi} {per}:', figures(), '| 资产负债表核对:', show(chk), flush=True)
        bad += abs(chk) >= 0.005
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
