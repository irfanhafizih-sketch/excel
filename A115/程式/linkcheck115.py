"""Open the report book on its own in LibreOffice, refresh its links to the entry book [1] and the order book [2] (separate files in the
same folder) until two reads agree (at
least three reads), and compare every cell of every visible report sheet (首页, 利润表, 资产负债表, 科目余额表, 明细账, 凭证列表, 记账凭证,
经营看板, 车队对账, 电价计算, 电损分析, 度电成本, 往来账龄, 贷款明细, 资金预测, 股东投入, 合同汇总, 费用明细, 资金汇总, 折旧摊销; columns A..V)
with the merged-copy recalculation (cells empty in the merged copy must be empty too), count the formula cells of every sheet (hidden 底稿 too)
that show an error value, then set other 首页 年份、月份 and show a few figures; each time the 资产负债表 check (月末、年初、开账) must be 0,
the 科目余额表 must say 借贷平衡 and the 结转损益核对 on 首页 must be 0.
--open-first opens the other two books first, so the report reads the open documents: LibreOffice sometimes does not load the big order
book at all when two tests run at the same time (首页 B9 售电量 stays 0, two reads agree, and it looks like an error of the book).
usage: linkcheck115.py [--nolink] [--open-first] <report.xlsx> <merged recalculated copy.xlsx> [年 月 ...]   (- = 空着)"""
import datetime as dt
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import Workbook, load_workbook
from linktest import Office, cell, refresh
import report115
from rbase115 import ROWS, VISIBLE, HOME, SM, ZCB as ZC, KMB

nolink, first = '--nolink' in sys.argv, '--open-first' in sys.argv
argv = [a for a in sys.argv if a not in ('--nolink', '--open-first')]
report, merged = argv[1], argv[2]
views = [argv[i:i + 2] for i in range(3, len(argv), 2)]
wb_ = Workbook()
wb_.remove(wb_.active)
report115.build_report(wb_, ext=True)            # only for the cell positions (ROWS)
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
            elif isinstance(v, dt.time):                 # openpyxl reads a date-formatted 0 as 00:00:00
                v = (v.hour * 3600 + v.minute * 60 + v.second) / 86400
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
    """资产负债表 核对 row (月末、年初、开账), 科目余额表 借贷不平 (1 = 不平), 首页 结转损益核对"""
    r_ = ROWS['zc_chk']
    tb = 1 if str(cell(d, KMB, 'A3') or '')[:4] != '借贷平衡' else 0
    return [cell(d, ZC, f'{c}{r_}') or 0 for c in 'BCD'] + [tb, cell(d, HOME, f'B{ROWS["home_rem0"] + 8}') or 0]


def show(x):
    return round(x, 2) if isinstance(x, float) else x


try:
    t0 = time.time()
    here = os.path.dirname(os.path.abspath(report))
    pre = [o.open(os.path.join(here, f), update=False) for f in ('A115-1_平台充电订单.xlsx', 'A115-2_录入本.xlsx')] if first else []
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
                print('XX', s, f'{chr(64 + c) if c <= 26 else c}{r}', '| linked:', repr(lv), '| merged:', repr(mv))
    hm = {(r, c): (mv, lv) for (r, c, mv), lv in zip(want[HOME][1], live[HOME])}.get((9, 2))
    if hm and hm[0] and not hm[1]:
        print('!! 首页 B9 读成 0：LibreOffice 没把订单本载入，加 --open-first 单独重跑，不要当成表错')
    print(f'compared {n - empty} filled cells on {len(want)} sheets ({nonzero} numbers not zero) and {empty} empty ones;',
          'linked values different from merged copy:', bad)
    errs = error_cells(d)
    print('formula cells showing an error value (all sheets, hidden ones too):', sum(n_ for _, n_, _ in errs),
          ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:8]))
    bad += sum(n_ for _, n_, _ in errs)
    chk = bs_checks()
    print('首页 A1:', cell(d, HOME, 'A1'), '| 资产负债表核对（月末、年初、开账）、科目余额表不平、结转损益核对:',
          'all 0' if all(abs(x) < 0.005 for x in chk) else chk)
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
        b = lambda k: show(cell(d, HOME, f'B{ROWS["home_" + k]}') or 0)
        c3 = lambda k: show(cell(d, HOME, f'C{ROWS["home_" + k]}') or 0)
        print(f'view {y} {mo}:', cell(d, HOME, 'A1'), '| 本月营业收入', b('ydd_rev'), '| 本月毛利', b('ydd_gp'), '| 本年净利润', c3('ydd_np'),
              '| 货币资金', show(cell(d, HOME, f'G{ROWS["home_bal0"]}')), '| 车队预存', show(cell(d, HOME, f'G{ROWS["home_bal1"]}')))
        print('   资产负债表核对（月末、年初、开账）、科目余额表不平、结转损益核对:', 'all 0' if all(abs(x) < 0.005 for x in chk) else chk)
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
