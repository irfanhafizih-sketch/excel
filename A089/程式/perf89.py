"""perf89.py <录入本.xlsx> [更多档…]

用 LibreOffice 量第三版录入本“录一笔要等多久”：打开（不更新链接）、整本重算一次，然后做几种改动，每次 calculate()（只算受影响的
公式）计时：销售录入改最后一笔的数量、改中间一笔的数量、改第一笔的客户（后面的先欠先还都要重算）、在最后接着录一笔（日期、出库商业、
客户、商品、数量、是否开票）；采购录入改一笔数量；资金录入接着录一笔（日期、账户、摘要、收入、对象）。LibreOffice 只是参考（WPS、
Excel 的计算引擎快一些）。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office
from layout89 import XS, GJ, ZJ, XS_R0, XS1, GJ_R0, GJ1, ZJ_R0, ZJ1, XSc, GJc, ZJc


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
            xs = d.Sheets.getByName(XS)
            last = last_row(xs, XSc['date'], XS_R0, XS1)
            q = XSc['qty']
            timed('销售录入改最后一笔的数量', lambda: setv(xs, f'{q}{last}', g(xs, f'{q}{last}') + 1))
            mid = XS_R0 + (last - XS_R0) // 2
            timed('销售录入改中间一笔的数量', lambda: setv(xs, f'{q}{mid}', g(xs, f'{q}{mid}') + 1))
            other = s_(xs, f'{XSc["cus"]}{last}')
            timed('销售录入改第一笔的客户', lambda: setv(xs, f'{XSc["cus"]}{XS_R0}', other))
            nxt = last + 1
            vals = {k: (g(xs, f'{XSc[k]}{last}') if k == 'date' else s_(xs, f'{XSc[k]}{last}')) for k in ('date', 'biz', 'cus', 'prod')}

            def add_sale():
                setv(xs, f'{XSc["date"]}{nxt}', vals['date'])
                setv(xs, f'{XSc["biz"]}{nxt}', vals['biz'])
                setv(xs, f'{XSc["cus"]}{nxt}', vals['cus'])
                setv(xs, f'{XSc["prod"]}{nxt}', vals['prod'])
                setv(xs, f'{XSc["qty"]}{nxt}', 5)
                setv(xs, f'{XSc["inv"]}{nxt}', '是')
            timed('销售录入接着录一笔（6 格）', add_sale)
            gj = d.Sheets.getByName(GJ)
            lg = last_row(gj, GJc['date'], GJ_R0, GJ1)
            timed('采购录入改一笔数量', lambda: setv(gj, f'{GJc["qty"]}{lg}', g(gj, f'{GJc["qty"]}{lg}') + 1))
            zj = d.Sheets.getByName(ZJ)
            lz = last_row(zj, ZJc['date'], ZJ_R0, ZJ1)
            day, acct = g(zj, f'{ZJc["date"]}{lz}'), s_(zj, f'{ZJc["acct"]}{lz}')

            def add_cash():
                n = lz + 1
                setv(zj, f'{ZJc["date"]}{n}', day)
                setv(zj, f'{ZJc["acct"]}{n}', acct)
                setv(zj, f'{ZJc["memo"]}{n}', '测试回款')
                setv(zj, f'{ZJc["inc"]}{n}', 1000)
                setv(zj, f'{ZJc["obj"]}{n}', other)
            timed('资金录入接着录一笔（5 格）', add_cash)
            print(os.path.basename(p), f'销售录入 {last - XS_R0 + 1} 行', '| 打开', round(t_open, 1), 's | 整本重算', round(t_all, 1), 's |',
                  res, flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
