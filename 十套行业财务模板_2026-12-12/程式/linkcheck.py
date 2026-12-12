"""Real two-file test: LibreOffice opens only the report book, refreshes the link to the entry book (reads until two reads agree, at
least three; --nolink keeps the cached values the report book was saved with), compares every visible report cell (A..AD) with the merged
recalculated copy (empty there must be empty here), counts formula cells showing an error value (hidden sheets too), then switches the
首页 year / month / company: the balance sheet check must stay 0 and 首页 net profit must equal 利润表.
usage: IND=<行业> python3 linkcheck.py [--nolink] <报表本> <合并验算档> [年 月 公司 …]   (- = empty)
LO_LOCK=<file>: lock it before starting LibreOffice (one LibreOffice at a time on this machine)."""
import datetime as dt
import fcntl
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
from layout import MULTI
import rbase as RB
from rbase import HOME, SM, LR, ZCB
from e_core import build_entry
from r_report import build_report, visible_sheets

build_report(build_entry(), ext=False)
ROWS = RB.ROWS
nolink = '--nolink' in sys.argv
argv = [a for a in sys.argv if a != '--nolink']
report, merged = argv[1], argv[2]
step = 3 if MULTI else 2
views = [argv[i:i + step] for i in range(3, len(argv), step)]
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in visible_sheets() if s != SM]
NCOL = 30
want = {}
for s in sheets:
    ws = m[s]
    vals, rows = [], 0
    for r, row in enumerate(ws.iter_rows(max_col=NCOL, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, (dt.datetime, dt.date)):
                v = to_excel(v)
            elif isinstance(v, dt.time):
                v = (v.hour * 3600 + v.minute * 60 + v.second) / 86400
            if isinstance(v, bool):
                v = int(v)
            vals.append((r, c, v if v is not None else ''))
            if isinstance(v, (int, float)) or (isinstance(v, str) and v != ''):
                rows = max(rows, r)
    vals = [x for x in vals if x[0] <= rows]
    want[s] = (f'A1:{CL(NCOL)}{max(rows, 1)}', vals)
m.close()
lock = None
if os.environ.get('LO_LOCK'):
    lock = open(os.environ['LO_LOCK'], 'a')
    fcntl.flock(lock, fcntl.LOCK_EX)
o = Office(trusted=[os.path.dirname(os.path.abspath(report))])
d = None
bad = 0


def same(a, b):
    if isinstance(b, (int, float)) and not isinstance(b, bool):
        return isinstance(a, float) and abs(a - b) < 0.005
    return (a or '') == (b or '')


def error_cells(doc):
    out = []
    for k in range(doc.Sheets.Count):
        sh = doc.Sheets.getByIndex(k)
        q = sh.queryFormulaCells(4)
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


def invariants(tag):
    global bad
    b = ROWS['bs']
    chk = [cell(d, ZCB, f'{c}{b["chk"]}') or 0 for c in 'BC']
    lr_np = cell(d, LR, f'B{ROWS["lr"]["np"]}') or 0
    home_np = cell(d, HOME, f'B{ROWS["home"]["np"]}') or 0
    sz_chk = [cell(d, '月度收支表', f'{c}{ROWS["sz"]["bal_chk"]}') or 0 for c in 'CD']
    oks = [all(abs(x) < 0.005 for x in chk), abs(home_np - lr_np) < 0.005, all(abs(x) < 0.005 for x in sz_chk)]
    bad += sum(not k for k in oks)
    print(f'{tag}: {cell(d, HOME, "A1")} | 资产负债表核对 {[show(x) for x in chk]} {"ok" if oks[0] else "XX"} | 本月净利润 {show(home_np)} = '
          f'利润表 {show(lr_np)} {"ok" if oks[1] else "XX"} | 收支表核对 {[show(x) for x in sz_chk]} {"ok" if oks[2] else "XX"} | '
          f'资产合计 {show(cell(d, ZCB, "B" + str(b["tot"])))}', flush=True)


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
    while rounds < 10 and not nolink:
        refresh(o, d)
        d.calculateAll()
        again = snap()
        rounds += 1
        stable = again == live
        live = again
        if stable and rounds >= 3:
            break
    print('report opened + links refreshed in', round(time.time() - t0, 1), 's;', f'stable after {rounds} reads' if stable else
          ('not refreshed (--nolink)' if nolink else 'still CHANGING'), flush=True)
    n = nonzero = empty = 0
    for s, (rng, vals) in want.items():
        for (r, c, mv), lv in zip(vals, live[s]):
            n += 1
            ok = same(lv, mv)
            bad += not ok
            nonzero += isinstance(mv, (int, float)) and abs(mv) > 0.005
            empty += mv == ''
            if not ok and bad <= 30:
                print('XX', s, r, c, '| linked:', repr(lv), '| merged:', repr(mv))
    print(f'compared {n - empty} filled cells on {len(want)} sheets ({nonzero} numbers not zero) and {empty} empty ones;',
          'linked values different from merged copy:', bad, flush=True)
    errs = error_cells(d)
    print('formula cells showing an error value (all sheets, hidden ones too):', sum(n_ for _, n_, _ in errs),
          ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:8]), flush=True)
    bad += sum(n_ for _, n_, _ in errs)
    invariants('as saved')
    home = d.Sheets.getByName(HOME)
    for v in views:
        refs = [('B4', v[0]), ('D4', v[1])] + ([('F4', v[2])] if MULTI else [])
        for ref, x in refs:
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            elif ref == 'F4':
                c_.setString(x)
            else:
                c_.Value = int(x)
        d.calculateAll()
        invariants('view ' + ' '.join(v))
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
    if lock:
        lock.close()
    print('BAD', bad)
    sys.exit(1 if bad else 0)
