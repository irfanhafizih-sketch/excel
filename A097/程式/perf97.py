"""perf97.py <A097-1_资金台帐.xlsx> [更多檔…]

用 LibreOffice 量「录一笔要等多久」：打开资金台帐（不更新链接，用存的清单）、全部重算一次，然后在【资金台帐】做几种改动，
每次 calculate() 计时：改最后一笔的支出、改中间一笔的金额、改前面一笔的账户、在最后接着录一笔新的（日期、账户、明细科目、项目、支出）。
LibreOffice 只是参考（WPS、Excel 的计算引擎比较快）。"""
import datetime as dt
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office
from layout97 import FJ, FJc, FJ0, FJ1


def last_row(sh):
    cur = sh.getCellRangeByName(f'{FJc["acc"]}{FJ0}:{FJc["acc"]}{FJ1}').getDataArray()
    n = 0
    for i, row in enumerate(cur):
        if row[0] not in ('', None):
            n = i
    return FJ0 + n


def main():
    o = Office()
    try:
        for p in sys.argv[1:]:
            t0 = time.time()
            d = o.open(p, update=False)
            t_open = time.time() - t0
            t0 = time.time()
            d.calculateAll()
            t_all = time.time() - t0
            sh = d.Sheets.getByName(FJ)
            last = last_row(sh)
            C = FJc
            res = []

            def timed(label, fn):
                t = time.time()
                fn()
                d.calculate()
                res.append((label, round(time.time() - t, 2)))

            def setv(a, v):
                c = sh.getCellRangeByName(a)
                if isinstance(v, str):
                    c.String = v
                else:
                    c.Value = v
            g = lambda a: sh.getCellRangeByName(a).Value
            s = lambda a: sh.getCellRangeByName(a).String

            def bump(r):
                if g(f'{C["exp"]}{r}'):
                    setv(f'{C["exp"]}{r}', g(f'{C["exp"]}{r}') + 1)
                else:
                    setv(f'{C["inc"]}{r}', g(f'{C["inc"]}{r}') + 1)
            timed('改最后一笔的金额', lambda: bump(last))
            mid = FJ0 + (last - FJ0) // 2
            timed('改中间一笔的金额', lambda: bump(mid))
            other = s(f'{C["acc"]}{FJ0 + 1}')
            timed(f'改第 {FJ0 + 3} 行的账户', lambda: setv(f'{C["acc"]}{FJ0 + 3}', other))
            nxt = last + 1
            day = g(f'{C["date"]}{last}')
            acc = s(f'{C["acc"]}{last}')

            def add():
                setv(f'{C["date"]}{nxt}', day)
                setv(f'{C["acc"]}{nxt}', acc)
                setv(f'{C["cat"]}{nxt}', '项目杂费')
                setv(f'{C["pj"]}{nxt}', s(f'{C["pj"]}{FJ0 + 2}') or '')
                setv(f'{C["exp"]}{nxt}', 123.45)
            timed('最后接着录一笔（5 格）', add)
            print(os.path.basename(p), f'行数 {last - FJ0 + 1}', '| 打开', round(t_open, 1), 's | 全部重算', round(t_all, 1), 's |', res, flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
