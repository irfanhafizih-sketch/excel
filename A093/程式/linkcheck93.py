"""A093：真的两个档案分开开（LibreOffice 只开报表本、更新到录入本的链接，读到两次一样、至少读三次；--nolink 不更新链接，
用报表本存的外部链接快取），看得到的报表（首页、供应商汇总、供应商明细、月度汇总；A～Q 栏）每一格跟合并验算比（合并验算是空的也要是空的），
再数所有表（隐藏的列表也算）显示错误值的公式格，再改首页的起止日期和【供应商明细】的供应商看几个数（首页核对要是 0）。
usage: linkcheck93.py [--nolink] <报表本> <合并验算档> [起始 截止 供应商 …]   （- ＝空着）"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from linktest import Office, cell, refresh
from rbase93 import VISIBLE, HOME, SM, HZ, MX, YD
from report93 import MX_SEL

nolink = '--nolink' in sys.argv
argv = [a for a in sys.argv if a != '--nolink']
report, merged = argv[1], argv[2]
views = [argv[i:i + 3] for i in range(3, len(argv), 3)]
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}
for s in sheets:
    ws = m[s]
    vals, rows = [], 0
    for r, row in enumerate(ws.iter_rows(max_col=17, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, dt.datetime):
                v = (v - dt.datetime(1899, 12, 30)).total_seconds() / 86400
            if isinstance(v, bool):
                v = int(v)
            vals.append((r, c, v if v is not None else ''))
            if isinstance(v, (int, float)) or (isinstance(v, str) and v != ''):
                rows = max(rows, r)
    vals = [x for x in vals if x[0] <= rows]
    want[s] = (f'A1:Q{max(rows, 1)}', vals)
m.close()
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
          ('not refreshed (--nolink)' if nolink else 'still CHANGING'))
    n = nonzero = empty = 0
    for s, (rng, vals) in want.items():
        for (r, c, mv), lv in zip(vals, live[s]):
            n += 1
            ok = same(lv, mv)
            bad += not ok
            nonzero += isinstance(mv, (int, float)) and abs(mv) > 0.005
            empty += mv == ''
            if not ok and bad <= 30:
                print('XX', s, f'{chr(64 + c)}{r}', '| linked:', repr(lv), '| merged:', repr(mv))
    print(f'compared {n - empty} filled cells on {len(want)} sheets ({nonzero} numbers not zero) and {empty} empty ones;',
          'linked values different from merged copy:', bad)
    errs = error_cells(d)
    print('formula cells showing an error value (all sheets, hidden ones too):', sum(n_ for _, n_, _ in errs),
          ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:8]))
    bad += sum(n_ for _, n_, _ in errs)
    print('首页:', cell(d, HOME, 'F4'), '| 对账金额', show(cell(d, HOME, 'D11')), '| 核对', show(cell(d, HOME, 'D14')))
    home, mx = d.Sheets.getByName(HOME), d.Sheets.getByName(MX)
    for a, b, sup in views:
        for sh, ref, x in ((home, 'B4', a), (home, 'E4', b), (mx, MX_SEL['sup'], sup)):
            c_ = sh.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            elif sh is mx:
                c_.setString(x)
            else:
                c_.Value = (dt.date(int(x[:4]), int(x[5:7]), int(x[8:10])) - dt.date(1899, 12, 30)).days
        d.calculateAll()
        chk = cell(d, HOME, 'D14') or 0
        print(f'view {a} {b} {sup}:', cell(d, HOME, 'F4'), '| 供应商', show(cell(d, HOME, 'D7')), '| 对账金额', show(cell(d, HOME, 'D11')),
              '| 核对', show(chk), '| 汇总', cell(d, HZ, 'M3'), '| 明细', cell(d, MX, 'B4'), cell(d, MX, 'J3'))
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
