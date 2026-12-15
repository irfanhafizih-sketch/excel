"""五店多品牌家具：真的两个档案分开开（LibreOffice 只开报表本、更新到录入本的链接，读到两次一样、至少读三次；--nolink 不更新链接，用报表本存的
外部链接快取），看得到的报表每一格（A～AD 栏）跟合并验算比（合并验算是空的也要是空的），再数所有表（隐藏的底稿也算）显示错误值的公式格，再改首页
的年、起始月、截止月、公共费用：资产负债表期末、年初的核对要是 0，店铺、品牌、交叉利润的核对要是 0，首页本期净利润＝利润表本期。
usage: WD_VER=a|b linkcheck_wd.py [--nolink] <报表本> <合并验算档> [年 起始月 截止月 公共费用 …]   （- ＝空着）
环境变量 LO_LOCK＝一个档案路径：先锁住它再开 LibreOffice（同一台机器一次只跑一个 LibreOffice）。"""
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
from layout_wd import *
import rbase_wd as RB
import entry_wd as EW
import ebase_wd as EB
import report_wd as RW

wb0 = EW.build_entry()
RW.build_report(wb0, ext=False, entry_names=list(EB.NAMES))     # fills RB.ROWS
ROWS = RB.ROWS
nolink = '--nolink' in sys.argv
argv = [a for a in sys.argv if a != '--nolink']
report, merged = argv[1], argv[2]
views = [argv[i:i + 4] for i in range(3, len(argv), 4)]
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in RB.VISIBLE if s != RB.SM]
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
    chk = ROWS['bs']['chk']
    bs = [cell(d, RB.ZCB, f'{c}{chk}') or 0 for c in 'BC']
    ties = [cell(d, RB.DPL, f'I{ROWS["dpl"]["chk"]}') or 0, cell(d, RB.PPL, f'I{ROWS["ppl"]["chk"]}') or 0,
            cell(d, RB.JCL, f'{CL(3 + N_SHOP)}{ROWS["jcl"]["chk"]}') or 0]
    home_np = cell(d, RB.HOME, f'F{ROWS["home"]["k1"]}') or 0
    lr_np = cell(d, RB.LR, f'B{ROWS["lr"]["np"]}') or 0
    oks = [all(abs(x) < 0.005 for x in bs), all(abs(x) < 0.005 for x in ties), abs(home_np - lr_np) < 0.005]
    bad += sum(not k for k in oks)
    title = cell(d, RB.HOME, 'A1')
    k2 = ROWS['home']['k2']
    g = lambda c_: show(cell(d, RB.HOME, f'{c_}{k2}'))
    print(f'{tag}: {title} | 资产负债表核对 {[show(x) for x in bs]} {"ok" if oks[0] else "XX"} | 店铺、品牌、交叉核对 {[show(x) for x in ties]} '
          f'{"ok" if oks[1] else "XX"} | 本期净利润 {show(home_np)} = 利润表 {show(lr_np)} {"ok" if oks[2] else "XX"} | 资金 {g("A")} '
          f'存货 {g("B")} 客户还欠 {g("C")} 预收 {g("D")} 国补未到 {g("E")} 尾款 {g("F")}')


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
                print('XX', s, r, c, '| linked:', repr(lv), '| merged:', repr(mv))
    print(f'compared {n - empty} filled cells on {len(want)} sheets ({nonzero} numbers not zero) and {empty} empty ones;',
          'linked values different from merged copy:', bad)
    errs = error_cells(d)
    print('formula cells showing an error value (all sheets, hidden ones too):', sum(n_ for _, n_, _ in errs),
          ''.join(f' | {s_} {n_}: {a_}' for s_, n_, a_ in errs[:8]))
    bad += sum(n_ for _, n_, _ in errs)
    invariants('as saved')
    home = d.Sheets.getByName(RB.HOME)
    for v in views:
        for ref, x in zip(('B4', 'D4', 'F4', 'H4'), v):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            elif ref == 'H4':
                c_.setString(x)
            else:
                c_.Value = int(x)
        d.calculateAll()
        invariants(f'view {" ".join(v)}')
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
    sys.exit(1 if bad else 0)
