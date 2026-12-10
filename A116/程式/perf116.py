"""perf116.py <录入本.xlsx> [更多档…]（一年多的量：先用 stress116.py 产生一本）

用 LibreOffice 量“录一笔要等多久”：打开、整本重算一次，然后做几种改动，每次 calculate()（只算受影响的公式）计时：资金台帐改最后一笔的金额、
改中间一笔的金额（这个账户后面每一行的余额都要接着算）、改第一笔的账户、在最后接着录一笔；礼品卡订单改一单的数量（这个客户的已收按先后重分）、
接着录一单；采购登记改一笔员工垫付的金额（这个员工的已报销重分）；超市卡兑换接着录一笔（这个客户的批次余额重分）。LibreOffice 只是参考
（WPS、Excel 的计算引擎快一些）。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office
from layout116 import ZJ, LP, CG, DH, ZJc, LPc, CGc, DHc, R0, ZJ1, LP1, CG1, DH1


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
            timed('资金台帐改最后一笔的金额', lambda: setv(zj, f'{col}{last}', g(zj, f'{col}{last}') + 1))
            mid = R0 + (last - R0) // 2
            colm = ZJc['out'] if g(zj, f'{ZJc["out"]}{mid}') else ZJc['inc']
            timed('资金台帐改中间一笔的金额', lambda: setv(zj, f'{colm}{mid}', g(zj, f'{colm}{mid}') + 1))
            acct0 = s_(zj, f'{ZJc["acct"]}{R0}')
            timed('资金台帐改第一笔的账户', lambda: setv(zj, f'{ZJc["acct"]}{R0}', '现金' if acct0 != '现金' else '公户'))
            nxt = last + 1
            day = g(zj, f'{ZJc["date"]}{last}') or 46023

            def add_cash():
                setv(zj, f'{ZJc["date"]}{nxt}', day)
                setv(zj, f'{ZJc["memo"]}{nxt}', '收货款')
                setv(zj, f'{ZJc["inc"]}{nxt}', 1234.5)
                setv(zj, f'{ZJc["party"]}{nxt}', s_(zj, f'{ZJc["party"]}{R0}') or '客户')
            timed('资金台帐接着录一笔（4 格）', add_cash)
            lp = d.Sheets.getByName(LP)
            ll = max(R0, last_row(lp, LPc['date'], R0, LP1))
            timed('礼品卡订单改一单的数量', lambda: setv(lp, f'{LPc["qty"]}{R0}', g(lp, f'{LPc["qty"]}{R0}') + 1))

            def add_order():
                setv(lp, f'{LPc["date"]}{ll + 1}', day)
                setv(lp, f'{LPc["cust"]}{ll + 1}', s_(lp, f'{LPc["cust"]}{R0}') or '客户')
                setv(lp, f'{LPc["qty"]}{ll + 1}', 10)
                setv(lp, f'{LPc["price"]}{ll + 1}', 500)
            timed('礼品卡订单接着录一单（4 格）', add_order)
            cg = d.Sheets.getByName(CG)
            lc = max(R0, last_row(cg, CGc['date'], R0, CG1))
            row = next((r for r in range(R0, lc + 1) if s_(cg, f'{CGc["emp"]}{r}')), R0)
            timed('采购登记改一笔员工垫付的金额', lambda: setv(cg, f'{CGc["amt"]}{row}', g(cg, f'{CGc["amt"]}{row}') + 1))
            dh = d.Sheets.getByName(DH)
            ld = max(R0, last_row(dh, DHc['date'], R0, DH1))

            def add_red():
                setv(dh, f'{DHc["date"]}{ld + 1}', day)
                setv(dh, f'{DHc["cust"]}{ld + 1}', s_(dh, f'{DHc["cust"]}{R0}') or '客户')
                setv(dh, f'{DHc["amt"]}{ld + 1}', 100)
            timed('超市卡兑换接着录一笔（3 格）', add_red)
            print(os.path.basename(p), f'资金台帐 {last - R0 + 1} 行', '| 打开', round(t_open, 1), 's | 整本重算', round(t_all, 2), 's', flush=True)
            for lab, t in res:
                print('   ', lab, t, 's', flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
