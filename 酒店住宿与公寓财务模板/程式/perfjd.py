"""perfjd.py <暂存资料夹> <xlsx skill 的 recalc.py> [--reuse]
运行流畅度：用约一年的资料量（示范的模拟账做到 2027-08-31，开账起 12 个月：住宿登记约 3,000 行、资金台账约 2,100 行），产生两本，
再用 LibreOffice 量：
  录入本：打开、整本重算；资金台账改最后一笔、中间一笔的金额，改第一笔的账户，接着录一笔；住宿登记接着录一个订单、改中间一个订单的
         离店日期（续住）、改第一个订单的房号；公寓租约接着录一份；房间改一个门市价。每次 calculate()（只算受影响的公式）计时。
  报表本：打开、更新链接（读到两次一样）、切换月份、切换年份、整本重算。
结果写在 <暂存资料夹>/perf.txt。LibreOffice 只是参考（WPS、Excel 一般快一些）。"""
import datetime as dt
import os
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office, cell, refresh
from layoutjd import *
import buildjd
import demojd
from rbasejd import ROWS, HOME, LR
from opsjd import stable, last_formula_row, setv, serial

D = dt.datetime


def stress_book():
    return demojd.make(end=dt.date(2027, 8, 31))[0]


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
    n = {k: len(book.get(k) or []) for k in ('zj', 'zs', 'gy', 'zc', 'fy', 'wt', 'gz', 'sg')}
    if not reuse:
        if os.path.exists(folder):
            shutil.rmtree(folder)
        t0 = time.time()
        buildjd.main(folder, recalc, book=book, merged_path=os.path.join(tmp, '_perf_merged.xlsx'))
        say(f'产生两本（约一年的资料量 {n}）：{round(time.time() - t0)} 秒（含合并验算）')
    else:
        from entryjd import build_entry
        from ebasejd import PHYS, USED
        from reportjd import build_report
        from openpyxl import Workbook
        import filljd
        build_entry(filljd.sizes(book))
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

        g = lambda ws, a: ws.getCellRangeByName(a).Value
        s_ = lambda ws, a: ws.getCellRangeByName(a).String
        zj = e.Sheets.getByName(ZJ)
        C = ZJc
        last = last_row(zj, C['date'], R0, 9000)
        col_ = C['out'] if g(zj, f'{C["out"]}{last}') else C['inc']
        timed('资金台账改最后一笔的金额', lambda: setv(zj, f'{col_}{last}', g(zj, f'{col_}{last}') + 1))
        mid = R0 + (last - R0) // 2
        colm = C['out'] if g(zj, f'{C["out"]}{mid}') else C['inc']
        timed('资金台账改中间一笔的金额', lambda: setv(zj, f'{colm}{mid}', g(zj, f'{colm}{mid}') + 1))
        a0 = s_(zj, f'{C["acct"]}{R0}')
        timed('资金台账改第一笔的账户', lambda: setv(zj, f'{C["acct"]}{R0}', '公司银行' if a0 != '公司银行' else '前台现金'))
        day = g(zj, f'{C["date"]}{last}')

        def add_zj():
            for k, v in (('date', day), ('cat', '收房费'), ('party', '散客'), ('acct', '前台现金'), ('inc', 368), ('memo', '散客房费')):
                setv(zj, f'{C[k]}{last + 1}', v)
        timed('资金台账接着录一笔（6 格）', add_zj)
        zs = e.Sheets.getByName(ZS)
        S = ZSc
        sl = last_row(zs, S['din'], R0, 9000)
        d_in = g(zs, f'{S["din"]}{sl}')

        def add_zs():
            for k, v in (('din', d_in), ('dout', d_in + 2), ('room', '306'), ('party', '携程'), ('guest', '张伟')):
                setv(zs, f'{S[k]}{sl + 1}', v)
        timed('住宿登记接着录一个订单（5 格）', add_zs)
        sm = R0 + (sl - R0) // 2
        timed('住宿登记改中间一个订单的离店日期（续住一晚）', lambda: setv(zs, f'{S["dout"]}{sm}', g(zs, f'{S["dout"]}{sm}') + 1))
        r0_ = s_(zs, f'{S["room"]}{R0}')
        timed('住宿登记改第一个订单的房号', lambda: setv(zs, f'{S["room"]}{R0}', '305' if r0_ != '305' else '301'))
        gy = e.Sheets.getByName(GY)
        G = GYc
        gl = last_row(gy, G['tenant'], R0, 2000)

        def add_gy():
            for k, v in (('tenant', '何俊'), ('room', 'A108'), ('start', D(2027, 8, 1)), ('end', D(2028, 7, 31)), ('cycle', '季付'),
                         ('depo', 2800)):
                setv(gy, f'{G[k]}{gl + 1}', v)
        timed('公寓租约接着录一份（6 格）', add_gy)
        fj = e.Sheets.getByName(FJ)
        timed('房间改一个门市价', lambda: setv(fj, f'{FJc["rate"]}{R0}', g(fj, f'{FJc["rate"]}{R0}') + 10))
        zf = last_formula_row(zj, C['tip'], R0, 9000)
        sf = last_formula_row(zs, S['tip'], R0, 9000)
        say(f'录入本：资金台账 {last - R0 + 1} 行（公式到第 {zf} 行）、住宿登记 {sl - R0 + 1} 行（公式到第 {sf} 行）、公寓租约 {gl - R0 + 1} 行')
        for label, t in res:
            say(f'   {label}: {t} 秒')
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
        for y, mo in ((2027, 3), (2026, 10), (2027, 8)):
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
