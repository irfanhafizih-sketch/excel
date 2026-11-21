"""Open the three A091 books one at a time in LibreOffice, the way she will: A091-1_进销存 on its own, A091-2_资金台帐 (link to
the 进销存), A091-3_报表本 (links to both). Each one: refresh the links until two reads agree (at least three reads), compare every
cell of its visible sheets with the merged-copy recalculation (cells empty in the merged copy must be empty too), and count the
formula cells of every sheet (hidden ones too) that show an error value. Then set other 首页 年、月 in the report book; the
balance-sheet checks must stay 0.
usage: linkcheck91.py <folder with the three books> <merged recalculated copy.xlsx> [年 月 ...]   (- = 空着)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from linktest import Office, cell, refresh
from layout91 import *

folder, merged = sys.argv[1], sys.argv[2]
views = [sys.argv[i:i + 2] for i in range(3, len(sys.argv), 2)]
EPOCH = dt.datetime(1899, 12, 30)
BOOKS = [
    (JXC_FILE, [(HZ, 12), (RB, 12), (DZ, 13), (SH, 13), (WT, 5), (CK, 21), (XG, 24)]),
    (ZJB_FILE, [(ZYE, 8), (ZJ, 10), (TZ, 6), (QW, 5), (JX, 34), (XX, 34)]),
    (REPORT_FILE, [(s, 22) for s in REPORT_VISIBLE if s != BSM]),
]
m = load_workbook(merged, data_only=True, read_only=True)


def wanted(sheets):
    out = {}
    for s, ncol in sheets:
        ws = m[s]
        vals = []
        rows = 0
        for r, row in enumerate(ws.iter_rows(max_col=ncol, values_only=True), 1):
            for c, v in enumerate(row, 1):
                if isinstance(v, dt.datetime):
                    v = (v - EPOCH).total_seconds() / 86400
                if isinstance(v, dt.time):
                    v = 0.0
                if isinstance(v, bool):
                    v = int(v)
                vals.append((r, c, v if v is not None else ''))
                if isinstance(v, (int, float)) or (isinstance(v, str) and v != ''):
                    rows = max(rows, r)
        vals = [x for x in vals if x[0] <= rows]
        col = ncol
        last = ''
        while col:
            col, rem = divmod(col - 1, 26)
            last = chr(65 + rem) + last
        out[s] = (f'A1:{last}{max(rows, 1)}', vals)
    return out


def same(a, b):
    if isinstance(b, (int, float)) and not isinstance(b, bool):
        return isinstance(a, float) and abs(a - b) < 0.005
    return (a or '') == (b or '')


def error_cells(doc):
    out = []
    sheets_ = doc.Sheets
    for k in range(sheets_.Count):
        sh = sheets_.getByIndex(k)
        q = sh.queryFormulaCells(4)              # com.sun.star.sheet.FormulaResult.ERROR
        n_ = sum((a.EndColumn - a.StartColumn + 1) * (a.EndRow - a.StartRow + 1) for a in q.getRangeAddresses())
        if n_:
            out.append((sh.Name, n_, q.getRangeAddressesAsString()[:120]))
    return out


def show(x):
    return round(x, 2) if isinstance(x, float) else x


o = Office(trusted=[os.path.abspath(folder)])
bad = 0
try:
    for fname, sheets in BOOKS:
        want = wanted(sheets)
        t0 = time.time()
        d = o.open(os.path.join(folder, fname))
        if d is None:
            raise RuntimeError('LibreOffice could not open ' + fname)

        def snap():
            out = {}
            for s, (rng, vals) in want.items():
                arr = d.Sheets.getByName(s).getCellRangeByName(rng).getDataArray()
                out[s] = [arr[r - 1][c - 1] for r, c, _ in vals]
            return out
        d.calculateAll()
        if fname != JXC_FILE:
            refresh(o, d)
            refresh(o, d)
            d.calculateAll()
        live = snap()
        rounds, stable = 1, True
        if fname != JXC_FILE:
            while rounds < 10:
                refresh(o, d)
                d.calculateAll()
                again = snap()
                rounds += 1
                stable = again == live
                live = again
                if stable and rounds >= 3:
                    break
        print(fname, 'opened (+ links refreshed) in', round(time.time() - t0, 1), 's;',
              f'stable after {rounds} reads' if stable else 'still CHANGING', flush=True)
        n = nonzero = empty = nb = 0
        for s, (rng, vals) in want.items():
            for (r, c, mv), lv in zip(vals, live[s]):
                n += 1
                ok = same(lv, mv)
                nb += not ok
                nonzero += isinstance(mv, (int, float)) and abs(mv) > 0.005
                empty += mv == ''
                if not ok and nb <= 20:
                    print('  XX', s, f'r{r}c{c}', '| linked:', repr(lv), '| merged:', repr(mv))
        print(f'  compared {n - empty} filled cells on {len(want)} sheets ({nonzero} numbers not zero) and {empty} empty ones;',
              'different from the merged copy:', nb, flush=True)
        errs = error_cells(d)
        print('  formula cells showing an error value (all sheets):', sum(n_ for _, n_, _ in errs),
              ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:8]), flush=True)
        bad += nb + sum(n_ for _, n_, _ in errs)
        if fname == REPORT_FILE:
            home = d.Sheets.getByName(HOME)

            def figures():
                g = lambda ref: show(cell(d, HOME, ref))
                return (f'{cell(d, HOME, "E4")} | 收入 本月 {g("B7")} 本年 {g("C7")} | 净利润 本月 {g("B10")} 本年 {g("C10")}'
                        f' | 资产合计 {g("B21")} | 核对 月末 {g("B24")} 年初 {g("B25")} | 红 {g("B26")} 橙 {g("B27")}')
            print(' ', figures(), flush=True)
            bad += abs(cell(d, HOME, 'B24') or 0) >= 0.005 or abs(cell(d, HOME, 'B25') or 0) >= 0.005
            for y, mo in views:
                for ref, x in (('B4', y), ('D4', mo)):
                    c_ = home.getCellRangeByName(ref)
                    if x == '-':
                        c_.setString('')
                    else:
                        c_.Value = int(x)
                d.calculateAll()
                print(f'  view {y} {mo}:', figures(), flush=True)
                bad += abs(cell(d, HOME, 'B24') or 0) >= 0.005 or abs(cell(d, HOME, 'B25') or 0) >= 0.005
                ev = error_cells(d)
                if ev:
                    bad += sum(n_ for _, n_, _ in ev)
                    print('   error values after the switch:', ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in ev[:8]))
        d.close(True)
finally:
    o.close()
    m.close()
    print('linkcheck:', 'ALL SAME' if not bad else f'{bad} problems')
    sys.exit(1 if bad else 0)
