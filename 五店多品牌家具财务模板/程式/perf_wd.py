"""WD_VER=a|b perf_wd.py <录入本.xlsx> [更多档…]

用 LibreOffice 量“录一笔要等多久”：打开、整本重算一次，然后做几种改动，每次 calculate()（只算受影响的公式）计时：资金流水改最后一笔、中间一笔
的金额（这个账户后面每一行的余额都要接着算）、改第一笔的账户、接着录一笔收款；a：销售订单改一行的成交金额、填一行的交付日期、接着录一行；
b：导入-出库、导入-订单接着贴一行；费用登记接着录一笔。LibreOffice 只是参考（WPS、Excel 的计算引擎快一些）。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office
from layout_wd import *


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
            Z = ZJ_T.c
            zj = d.Sheets.getByName(ZJ)
            last = max(R0, last_row(zj, Z['d'], R0, ZJ_T.r1))
            col = Z['exp'] if g(zj, f'{Z["exp"]}{last}') else Z['inc']
            timed('资金流水改最后一笔的金额', lambda: setv(zj, f'{col}{last}', g(zj, f'{col}{last}') + 1))
            mid = R0 + (last - R0) // 2
            colm = Z['exp'] if g(zj, f'{Z["exp"]}{mid}') else Z['inc']
            timed('资金流水改中间一笔的金额', lambda: setv(zj, f'{colm}{mid}', g(zj, f'{colm}{mid}') + 1))
            acc0 = s_(zj, f'{Z["acc"]}{R0}')
            other = s_(zj, f'{Z["acc"]}{R0 + 1}') or acc0
            timed('资金流水改第一笔的账户', lambda: setv(zj, f'{Z["acc"]}{R0}', other if other != acc0 else acc0))
            day = g(zj, f'{Z["d"]}{last}') or 46023
            nxt = last + 1

            def add_cash():
                setv(zj, f'{Z["d"]}{nxt}', day)
                setv(zj, f'{Z["acc"]}{nxt}', acc0)
                setv(zj, f'{Z["inc"]}{nxt}', 1234.5)
                setv(zj, f'{Z["cat"]}{nxt}', '客户收款')
                setv(zj, f'{Z["no"]}{nxt}', s_(zj, f'{Z["no"]}{last}') or 'A001')
            timed('资金流水接着录一笔收款（5 格）', add_cash)
            if A:
                X = XS_T.c
                xs = d.Sheets.getByName(XS)
                lx = max(R0, last_row(xs, X['d'], R0, XS_T.r1))
                timed('销售订单改一行的成交金额', lambda: setv(xs, f'{X["amt"]}{R0}', g(xs, f'{X["amt"]}{R0}') + 1))
                row = next((r for r in range(lx, R0 - 1, -1) if not g(xs, f'{X["dd"]}{r}')), lx)
                timed('销售订单填一行的交付日期', lambda: setv(xs, f'{X["dd"]}{row}', day))

                def add_line():
                    r = lx + 1
                    setv(xs, f'{X["d"]}{r}', day)
                    setv(xs, f'{X["no"]}{r}', 'PERF01')
                    setv(xs, f'{X["cust"]}{r}', '测试客户')
                    setv(xs, f'{X["shop"]}{r}', s_(xs, f'{X["shop"]}{R0}'))
                    setv(xs, f'{X["brand"]}{r}', s_(xs, f'{X["brand"]}{R0}'))
                    setv(xs, f'{X["amt"]}{r}', 8800)
                timed('销售订单接着录一行（6 格）', add_line)
            else:
                for s, label in ((DX, '导入-出库'), (DO, '导入-订单')):
                    ws = d.Sheets.getByName(s)
                    lr = max(R0, last_row(ws, 'A', R0, R0 + IMP[s]['cap'] - 1))
                    src = ws.getCellRangeByName(f'A{lr}:{PASTE_LAST}{lr}')
                    if s_(ws, f'A{lr}').startswith('合计'):
                        src = ws.getCellRangeByName(f'A{lr - 1}:{PASTE_LAST}{lr - 1}')
                    vals = src.getDataArray()

                    def paste(ws=ws, lr=lr, vals=vals):
                        ws.getCellRangeByName(f'A{lr + 1}:{PASTE_LAST}{lr + 1}').setDataArray(vals)
                    timed(f'{label}接着贴一行', paste)
            F = FY_T.c
            fy = d.Sheets.getByName(FY)
            lf = max(R0, last_row(fy, F['d'], R0, FY_T.r1))

            def add_fee():
                r = lf + 1
                setv(fy, f'{F["d"]}{r}', day)
                setv(fy, f'{F["cat"]}{r}', '员工工资')
                setv(fy, f'{F["amt"]}{r}', 5000)
                setv(fy, f'{F["unit"]}{r}', '员工')
            timed('费用登记接着录一笔（4 格）', add_fee)
            print(os.path.basename(p), f'资金流水 {last - R0 + 1} 行', '| 打开', round(t_open, 1), 's | 整本重算', round(t_all, 2), 's', flush=True)
            for lab, t in res:
                print('   ', lab, t, 's', flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
