"""perf92.py <资金日报表.xlsx> [更多檔…]

用 LibreOffice 量「录一笔要等多久」：打开、全部重算一次，然后在【数据录入】做几种改动，每次 calculate() 计时：
  改最后一笔的收入、改中间一笔的收入、改前面一笔的账户、在最后接着录一笔新的（日期、账户、类别、收入）。
LibreOffice 只是参考（WPS、Excel 的计算引擎比较快），但新旧写法放在一起比就看得出差多少。"""
import datetime as dt
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office

EPOCH = dt.datetime(1899, 12, 30)


def last_row(sh):
    r = 5
    cur = sh.getCellRangeByName('D5:D30004').getDataArray()
    n = 0
    for i, row in enumerate(cur):
        if row[0] not in ('', None):
            n = i
    return 5 + n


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
            sh = d.Sheets.getByName('数据录入')
            last = last_row(sh)
            acc = sh.getCellRangeByName(f'D{last}').String
            cat = sh.getCellRangeByName(f'E{last}').String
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
            timed('改最后一笔的收入', lambda: setv(f'G{last}', g(f'G{last}') + 1 if g(f'G{last}') else 0) if g(f'G{last}') else setv(f'H{last}', g(f'H{last}') + 1))
            mid = 5 + (last - 5) // 2
            timed('改中间一笔的金额', lambda: setv(f'H{mid}', g(f'H{mid}') + 1) if g(f'H{mid}') else setv(f'G{mid}', g(f'G{mid}') + 1))
            other = sh.getCellRangeByName('D6').String
            timed('改第 7 行的账户', lambda: setv('D7', other))
            nxt = last + 1
            day = g(f'B{last}')

            def add():
                setv(f'B{nxt}', day)
                setv(f'D{nxt}', acc)
                setv(f'E{nxt}', cat)
                setv(f'G{nxt}', 123.45)
            timed('最后接着录一笔（4 格）', add)
            print(os.path.basename(p), f'行数 {last - 4}', '| 打开', round(t_open, 1), 's | 全部重算', round(t_all, 1), 's |', res, flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
