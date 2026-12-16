"""perf118.py <录入本.xlsx> [更多档…]

用 LibreOffice 量“录一笔要等多久”：打开、整本重算一次，然后做几种改动，每次 calculate()（只算受影响的公式）计时：资金流水改最后一笔的金额、
改中间一笔的金额（这个账户后面每一行的余额都要接着算）、改第一笔的账户、在最后接着录一笔（4 格）；汽修_销售导入在最后贴一行（维修单合计、
付款方、业务类型、外勤绩效跟着算）；维修单补充接着录一行（接车日期、车牌、外勤一格一格录，每格都计时）；工资表改一个人的基本工资。LibreOffice 只是参考（WPS、Excel 快一些）。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office
from openpyxl.utils import get_column_letter as CL
from layout118 import ZJ, XS, WB, GZ, ZJc, WBc, GZc, R0, ZJ1, XS1, N_WB, N_GZ


def last_row(sh, col, first, last):
    arr = sh.getCellRangeByName(f'{col}{first}:{col}{last}').getDataArray()
    n = -1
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
            s_ = lambda ws, a: ws.getCellRangeByName(a).String
            zj = d.Sheets.getByName(ZJ)
            last = max(R0, last_row(zj, ZJc['date'], R0, ZJ1))
            col = ZJc['out'] if g(zj, f'{ZJc["out"]}{last}') else ZJc['inc']
            timed('资金流水改最后一笔的金额', lambda: setv(zj, f'{col}{last}', g(zj, f'{col}{last}') + 1))
            mid = R0 + (last - R0) // 2
            colm = ZJc['out'] if g(zj, f'{ZJc["out"]}{mid}') else ZJc['inc']
            timed('资金流水改中间一笔的金额', lambda: setv(zj, f'{colm}{mid}', g(zj, f'{colm}{mid}') + 1))
            acct0 = s_(zj, f'{ZJc["acct"]}{R0}')
            acct1 = s_(zj, f'{ZJc["acct"]}{last}')
            timed('资金流水改第一笔的账户', lambda: setv(zj, f'{ZJc["acct"]}{R0}', acct1 if acct1 != acct0 else '现金'))
            nxt = last + 1
            day = g(zj, f'{ZJc["date"]}{last}') or 46023

            def add_cash():
                setv(zj, f'{ZJc["date"]}{nxt}', day)
                setv(zj, f'{ZJc["memo"]}{nxt}', '收修车款')
                setv(zj, f'{ZJc["inc"]}{nxt}', 1234.5)
                setv(zj, f'{ZJc["acct"]}{nxt}', acct1 or '现金')
            timed('资金流水接着录一笔（4 格）', add_cash)
            xs = d.Sheets.getByName(XS)
            xl = max(R0, last_row(xs, 'D', R0, XS1))
            src = xs.getCellRangeByName(f'A{xl}:Z{xl}').getDataArray()

            def paste_xs():
                row = list(src[0])
                row[3] = (row[3] or 'A0000') + 'X'
                xs.getCellRangeByName(f'A{xl + 1}:Z{xl + 1}').setDataArray((tuple(row),))
            timed('汽修_销售导入贴一行（26 格）', paste_xs)
            wb = d.Sheets.getByName(WB)
            wl = max(R0, last_row(wb, WBc['rd'], R0, R0 + N_WB - 1))

            plate0 = s_(wb, f'{WBc["plate"]}{wl}') or '桂A00000'
            emp0 = s_(wb, f'{WBc["emp"]}{wl}') or ''
            # 一格一格录（每一格录完都要等它算完：用的人感觉到的就是这个）
            timed('维修单补充接着录一行：接车日期', lambda: setv(wb, f'{WBc["rd"]}{wl + 1}', day))
            timed('　　　　　　　　　　　车牌', lambda: setv(wb, f'{WBc["plate"]}{wl + 1}', plate0))
            timed('　　　　　　　　　　　外勤', lambda: setv(wb, f'{WBc["emp"]}{wl + 1}', emp0))
            gz = d.Sheets.getByName(GZ)
            gl = max(R0, last_row(gz, GZc['month'], R0, R0 + N_GZ - 1))
            timed('工资表改一个人的基本工资', lambda: setv(gz, f'{GZc["base"]}{gl}', (g(gz, f'{GZc["base"]}{gl}') or 3000) + 100))
            print(os.path.basename(os.path.dirname(os.path.abspath(p))), os.path.basename(p), f'打开 {t_open:.1f} 秒，整本重算 {t_all:.2f} 秒；',
                  f'资金流水 {last - R0 + 1} 行，销售导入 {xl - R0 + 1} 行', flush=True)
            for label, t in res:
                print(f'   {label}: {t} 秒', flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
