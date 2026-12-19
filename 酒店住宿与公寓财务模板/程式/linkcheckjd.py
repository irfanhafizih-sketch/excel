"""酒店公寓：真的两个档案分开开（LibreOffice 只开报表本、更新到录入本的链接，读到两次一样、至少读三次；--nolink 不更新链接，用报表本存的外部链接快取），
看得到的报表每一格（每张表用到的栏，最多 40 栏，含表里隐藏的计算栏）跟合并验算比（合并验算是空的也要是空的），再数所有表（隐藏的底稿也算）显示错误值的公式格，
再改首页的年、月：资产负债表月末、年初的核对、科目余额表借贷差、凭证列表借贷不平的张数、现金流量表、业态利润、房间收益、押金台账、往来余额、
资金汇总、工资汇总的核对都要是 0，首页本月净利润＝利润表本月。
usage: linkcheckjd.py [--nolink] <报表本> <合并验算档> [年 月 …]   （- ＝空着）
环境变量 LO_LOCK＝一个档案路径：先锁住它再开 LibreOffice（同一台机器一次只跑一个 LibreOffice）。"""
import datetime as dt
import fcntl
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook, Workbook
from openpyxl.utils.datetime import to_excel   # 1900-01-01＝1（Excel 的 1900 闰年：3 月 1 日以前不能用 1899-12-30 减）
from openpyxl.utils import get_column_letter as CL
from linktest import Office, cell, refresh
from rbasejd import ROWS, VISIBLE, HOME, SM, LR, BS, YT, XL, KMB, PZL, FS, YJT, WL, ZJH, GZH
from entryjd import build_entry
from ebasejd import PHYS, USED
from reportjd import build_report

build_entry({})
_wb = Workbook()
_wb.remove(_wb.active)
build_report(_wb, ext=False, phys=dict(PHYS), used=dict(USED))       # fills ROWS (row positions of the report)
nolink = '--nolink' in sys.argv
argv = [a for a in sys.argv if a != '--nolink']
report, merged = argv[1], argv[2]
views = [argv[i:i + 2] for i in range(3, len(argv), 2)]
m = load_workbook(merged, data_only=True, read_only=True)
sheets = [s for s in VISIBLE if s != SM]
want = {}
for s in sheets:
    ws = m[s]
    NCOL = min(ws.max_column, 40)
    vals, rows = [], 0
    for r, row in enumerate(ws.iter_rows(max_col=NCOL, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if isinstance(v, (dt.datetime, dt.date)):
                v = to_excel(v)
            elif isinstance(v, dt.time):              # 日期格式的 0，openpyxl 读成 00:00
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
    g = lambda sh, ref: cell(d, sh, ref) or 0
    chk = {'资产负债表 月末': g(BS, f'B{ROWS["bs_chk"]}'), '资产负债表 年初': g(BS, f'C{ROWS["bs_chk"]}'),
           '科目余额表': g(KMB, 'E4'), '凭证不平张数': g(PZL, 'E3'), '现金流量表': g(XL, f'B{ROWS["xl"]["chk"]}'),
           '业态利润 本月': g(YT, f'E{ROWS["yt_chk"]}'), '业态利润 本年': g(YT, f'I{ROWS["yt_chk"]}'),
           '房间收益 本月': g(FS, f'J{ROWS["fs"]["chk"]}'), '房间收益 本年': g(FS, f'P{ROWS["fs"]["chk"]}'),
           '押金台账': g(YJT, f'H{ROWS["yjt_chk"]}'), '往来余额': g(WL, f'F{ROWS["wl_chk"]}'), '资金汇总': g(ZJH, f'G{ROWS["zjh_chk"]}'),
           '工资汇总': g(GZH, f'N{ROWS["gzh_chk"]}')}
    home_np = g(HOME, f'B{ROWS["home_kpi"] + 5}')
    lr_np = g(LR, f'C{ROWS["lr"][17]}')
    oks = [all(abs(x) < 0.005 for x in chk.values()), abs(home_np - lr_np) < 0.005]
    bad += sum(not k for k in oks)
    rev = g(HOME, f'B{ROWS["home_kpi"]}')
    print(f'{tag}: {cell(d, HOME, "E4")} | 核对 {dict((k, show(v)) for k, v in chk.items())} {"ok" if oks[0] else "XX"} | '
          f'本月净利润 {show(home_np)} = 利润表 {show(lr_np)} {"ok" if oks[1] else "XX"} | 营业收入 本月 {show(rev)}')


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
    home = d.Sheets.getByName(HOME)
    for y, mo in views:
        for ref, x in (('B4', y), ('D4', mo)):
            c_ = home.getCellRangeByName(ref)
            if x == '-':
                c_.setString('')
            else:
                c_.Value = int(x)
        d.calculateAll()
        invariants(f'view {y} {mo}')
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
    print('ALL OK' if not bad else f'BAD {bad}')
    sys.exit(1 if bad else 0)
