"""perfyc.py <暂存资料夹> <xlsx skill 的 recalc.py> [--reuse]
运行流畅度：用约一年的资料量（示范的资料做 12 个月，销售单、租赁单、采购入库、费用登记、资金台账（发工资以外）每一行重复 3 次，商品期初、账户期初也乘 3：
资金台账约 1,800 行、销售单约 1,250 行），产生两本，再用 LibreOffice 量：
  录入本：打开、整本重算，资金台账改最后一笔、中间一笔的金额，改第一笔的账户，接着录一笔；销售单接着录一笔、改中间一笔的数量；租赁单接着录一笔；
         商品改一个参考售价。每次 calculate()（只算受影响的公式）计时。
  报表本：打开、更新链接（读到两次一样）、切换月份、切换年份；录入本接着录一笔存档以后，报表本再打开、更新链接。
结果写在 <暂存资料夹>/perf.txt。LibreOffice 只是参考（WPS、Excel 一般快一些）。"""
import datetime as dt
import os
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office, cell, refresh
from layoutyc import *
import buildyc
import demoyc
from rbaseyc import ROWS, HOME, LR
from opsyc import stable, last_formula_row, setv, serial

D = dt.datetime


def stress_book(k=3):
    demoyc.END = D(2027, 6, 30)
    demoyc.EVENTS = demoyc._events()
    book, _bal, _stock = demoyc.make()
    for key in ('xs', 'zl', 'cg', 'fy'):
        book[key] = [dict(r) for r in book[key] for _ in range(k)]
    book['zj'] = [dict(r) for r in book['zj'] for _ in range(1 if r.get('emp') else k)]
    for p in book['products']:
        if p.get('q0'):
            p['q0'] = p['q0'] * k
    book['accounts'] = [(n, t, (o or 0) * k, note) for n, t, o, note in book['accounts']]
    return book


def last_row(sh, col_, first, last):
    arr = sh.getCellRangeByName(f'{col_}{first}:{col_}{last}').getDataArray()
    n = -1
    for i, row in enumerate(arr):
        if row[0] not in ('', None):
            n = i
    return first + n


def main(tmp, recalc, reuse=False):
    folder = os.path.join(tmp, 'perf')
    out = []
    say = lambda s: (out.append(s), print(s, flush=True))
    book = stress_book()
    n = {k: len(book.get(k) or []) for k in ('zj', 'xs', 'zl', 'cg', 'fy', 'gz', 'tz', 'zc')}
    if not reuse:
        if os.path.exists(folder):
            shutil.rmtree(folder)
        t0 = time.time()
        buildyc.main(folder, recalc, book=book, merged_path=os.path.join(tmp, '_perf_merged.xlsx'))
        say(f'产生两本（约一年的资料量 {n}）：{round(time.time() - t0)} 秒（含合并验算）')
    else:
        from entryyc import build_entry
        from ebaseyc import PHYS, USED
        from reportyc import build_report
        from openpyxl import Workbook
        import fillyc
        build_entry(fillyc.sizes(book))
        wb = Workbook()
        wb.remove(wb.active)
        build_report(wb, ext=False, phys=dict(PHYS), used=dict(USED))
    entry = os.path.join(folder, ENTRY_FILE)
    report = os.path.join(folder, REPORT_FILE)
    say(f'录入本 {os.path.getsize(entry) / 1e6:.2f} MB、报表本 {os.path.getsize(report) / 1e6:.2f} MB')
    o = Office(trusted=[folder])
    try:
        t0 = time.time()
        e = o.open(entry, update=False)
        say(f'录入本打开 {time.time() - t0:.1f} 秒')
        t0 = time.time()
        e.calculateAll()
        say(f'录入本整本重算 {time.time() - t0:.2f} 秒')
        res = []

        def timed(label, fn):
            t = time.time()
            fn()
            e.calculate()
            res.append((label, round(time.time() - t, 2)))

        zj = e.Sheets.getByName(ZJ)
        C = ZJc
        last = last_row(zj, C['date'], R0, 4000)
        g = lambda ws, a: ws.getCellRangeByName(a).Value
        s_ = lambda ws, a: ws.getCellRangeByName(a).String
        col_ = C['out'] if g(zj, f'{C["out"]}{last}') else C['inc']
        timed('资金台账改最后一笔的金额', lambda: setv(zj, f'{col_}{last}', g(zj, f'{col_}{last}') + 1))
        mid = R0 + (last - R0) // 2
        colm = C['out'] if g(zj, f'{C["out"]}{mid}') else C['inc']
        timed('资金台账改中间一笔的金额', lambda: setv(zj, f'{colm}{mid}', g(zj, f'{colm}{mid}') + 1))
        a0 = s_(zj, f'{C["acct"]}{R0}')
        timed('资金台账改第一笔的账户', lambda: setv(zj, f'{C["acct"]}{R0}', '公司银行' if a0 != '公司银行' else '现金'))
        day = g(zj, f'{C["date"]}{last}')

        def add_zj():
            for k, v in (('date', day), ('cat', '办公费'), ('acct', '现金'), ('out', 66), ('memo', '打印海报')):
                setv(zj, f'{C[k]}{last + 1}', v)
        timed('资金台账接着录一笔（5 格）', add_zj)
        xs = e.Sheets.getByName(XS)
        X = XSc
        xl = last_row(xs, X['date'], R0, 4000)

        def add_xs():
            for k, v in (('date', g(xs, f'{X["date"]}{xl}')), ('emp', '李娜'), ('prod', '灯牌'), ('qty', 3), ('event', '现场零售')):
                setv(xs, f'{X[k]}{xl + 1}', v)
        timed('销售单接着录一笔（5 格）', add_xs)
        xm = R0 + (xl - R0) // 2
        timed('销售单改中间一笔的数量', lambda: setv(xs, f'{X["qty"]}{xm}', g(xs, f'{X["qty"]}{xm}') + 1))
        zl = e.Sheets.getByName(ZL)
        L = ZLc
        ll = last_row(zl, L['date'], R0, 4000)

        def add_zl():
            for k, v in (('date', g(zl, f'{L["date"]}{ll}')), ('cust', '华音演出公司'), ('prod', '灯牌'), ('qty', 20),
                         ('rdate', g(zl, f'{L["date"]}{ll}') + 2)):
                setv(zl, f'{L[k]}{ll + 1}', v)
        timed('租赁单接着录一笔（5 格）', add_zl)
        sp = e.Sheets.getByName(SP)
        timed('商品改一个参考售价', lambda: setv(sp, f'{SPc["price"]}{R0 + 2}', g(sp, f'{SPc["price"]}{R0 + 2}') + 1))
        zf = last_formula_row(zj, C['tip'], R0, 6000)
        say(f'录入本：资金台账 {last - R0 + 1} 行（公式到第 {zf} 行）、销售单 {xl - R0 + 1} 行、租赁单 {ll - R0 + 1} 行')
        for label, t in res:
            say(f'   {label}: {t} 秒')
        e.store()
        e.close(True)
        # ---------------------------------------------------------------- 报表本
        t0 = time.time()
        d = o.open(report, update=True)
        t_load = time.time() - t0
        refresh(o, d)
        say(f'报表本打开 {t_load:.1f} 秒，打开＋更新一次链接 {time.time() - t0:.1f} 秒')
        t0 = time.time()
        n_reads = stable(o, d)
        say(f'   再更新链接直到读到两次一样（测试用，读了 {n_reads} 次）{time.time() - t0:.1f} 秒')
        h = d.Sheets.getByName(HOME)
        for y, mo in ((2027, 3), (2026, 10), (2027, 6)):
            t0 = time.time()
            h.getCellRangeByName('B4').Value = y
            h.getCellRangeByName('D4').Value = mo
            d.calculate()
            say(f'   首页切换到 {y} 年 {mo} 月 {time.time() - t0:.2f} 秒（只算受影响的格子；本月营业收入 {cell(d, LR, "C" + str(ROWS["lr"][1]))}）')
        t0 = time.time()
        d.calculateAll()
        say(f'   报表本整本重算 {time.time() - t0:.2f} 秒')
        d.close(True)
    finally:
        o.close()
    with open(os.path.join(tmp, 'perf.txt'), 'w', encoding='utf-8') as f:
        f.write('\n'.join(out) + '\n')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv)
