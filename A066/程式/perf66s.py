"""perf66s.py <錄入本 或 單本.xlsx> [更多檔…]

用 LibreOffice 量「錄一筆要等多久」：打開（不更新連結）、整本重算一次，然後在【收支登记】做幾種改動，每次 calculate()（只算受影響的
公式）計時：改最後一筆的支出、改中間一筆的金額、改第 9 行的账户、在最後接著錄一筆新的（日期、类别、账户、收支项目、支出、项目）；
再在【考勤工资】改一個人的天數。LibreOffice 只是參考（WPS、Excel 的計算引擎快一些），但單本和錄入本放在一起比就看得出差多少。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office


def last_row(sh, col='A', first=8, last=5017):
    arr = sh.getCellRangeByName(f'{col}{first}:{col}{last}').getDataArray()
    n = 0
    for i, row in enumerate(arr):
        if row[0] not in ('', None):
            n = i
    return first + n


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
            sh = d.Sheets.getByName('收支登记')
            last = last_row(sh)
            res = []

            def timed(label, fn):
                t = time.time()
                fn()
                d.calculate()
                res.append((label, round(time.time() - t, 2)))

            def setv(ws, a, v):
                c = ws.getCellRangeByName(a)
                if isinstance(v, str):
                    c.String = v
                else:
                    c.Value = v
            g = lambda ws, a: ws.getCellRangeByName(a).Value
            col = 'G' if g(sh, f'G{last}') else 'F'
            timed('改最后一笔的金额', lambda: setv(sh, f'{col}{last}', g(sh, f'{col}{last}') + 1))
            mid = 8 + (last - 8) // 2
            col = 'G' if g(sh, f'G{mid}') else 'F'
            timed('改中间一笔的金额', lambda: setv(sh, f'{col}{mid}', g(sh, f'{col}{mid}') + 1))
            other = sh.getCellRangeByName('C10').String
            timed('改第 9 行的账户', lambda: setv(sh, 'C9', other))
            nxt = last + 1
            day = g(sh, f'A{last}')
            acc = sh.getCellRangeByName(f'C{last}').String
            item = sh.getCellRangeByName(f'D{last}').String

            def add():
                setv(sh, f'A{nxt}', day)
                setv(sh, f'B{nxt}', '支出')
                setv(sh, f'C{nxt}', acc)
                setv(sh, f'D{nxt}', item)
                setv(sh, f'G{nxt}', 123.45)
                setv(sh, f'I{nxt}', '办公室')
            timed('最后接着录一笔（6 格）', add)
            kq = d.Sheets.getByName('考勤工资')
            lk = last_row(kq, 'B', 5, 1902)
            timed('考勤工资改一个人的天数', lambda: setv(kq, f'E{lk}', g(kq, f'E{lk}') + 1))
            print(os.path.basename(p), f'收支登记 {last - 7} 行', '| 打开', round(t_open, 1), 's | 整本重算', round(t_all, 1), 's |',
                  res, flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
