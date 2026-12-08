"""perf115.py <录入本.xlsx 或 订单本.xlsx> [更多档…]

用 LibreOffice 量“录一笔要等多久”：打开（不更新链接）、整本重算一次，然后做几种改动，每次 calculate()（只算受影响的公式）计时。
录入本：资金台帐改最后一笔的支出、改中间一笔的金额（这个账户后面每一行的余额都要接着算）、改第一笔的账户、在最后接着录一笔（日期、账户、
摘要、支出、往来单位）；售电登记改一笔订单总额；资产登记改一项原值。
订单本（档名有「平台充电订单」）：最后一个有订单的月份表改一笔订单金额、在最后接着贴 200 行（复制上面 200 行）、清掉那 200 行、
平台基础资料改一个客户绑定的往来单位。LibreOffice 只是参考（WPS、Excel 的计算引擎快一些）。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office
from layout115 import ZJ, SD, ZC, ZJc, SDc, ZCc, R0, ZJ1, SD1, ZC1


def last_row(sh, col, first, last):
    arr = sh.getCellRangeByName(f'{col}{first}:{col}{last}').getDataArray()
    n = -1
    for i, row in enumerate(arr):
        if row[0] not in ('', None):
            n = i
    return first + n


def order_book(o, p):
    from layout115 import OJ, OBc, OB0, ob_months, ob_sheet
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
    sheet, nrow = None, 0
    for y, m in ob_months():
        sh = d.Sheets.getByName(ob_sheet(y, m))
        arr = sh.getCellRangeByName('A1:C20001').getDataArray()
        n = max((i for i, r in enumerate(arr) if any(v not in ('', None) for v in r)), default=-1) + 1
        if n > 3:
            sheet, nrow = sh, n
    rows5 = sheet.getCellRangeByName('A1:BZ5').getDataArray()
    head = next(list(r) for r in rows5 if '订单号' in r)
    ca = head.index('订单金额')
    col = lambda i: (chr(65 + i) if i < 26 else chr(64 + i // 26) + chr(65 + i % 26))
    amt = sheet.getCellRangeByName(f'{col(ca)}{nrow}')
    timed('月份表改最后一笔的订单金额', lambda: setattr(amt, 'Value', amt.Value + 1))
    src = sheet.getCellRangeByName(f'A{nrow - 199}:BZ{nrow}')
    data = src.getDataArray()
    dst = sheet.getCellRangeByName(f'A{nrow + 1}:BZ{nrow + 200}')
    timed('月份表接着贴 200 行', lambda: dst.setDataArray(data))
    blank = tuple(tuple('' for _ in r) for r in data)
    timed('清掉贴的 200 行', lambda: dst.setDataArray(blank))
    oj = d.Sheets.getByName(OJ)
    bu = oj.getCellRangeByName(f'{OBc["bunit"]}{OB0}')
    old_ = bu.String
    timed('平台基础资料改一个绑定的往来单位', lambda: setattr(bu, 'String', old_ + 'X'))
    print(os.path.basename(p), f'{sheet.Name} {nrow - 2} 笔订单', '| 打开', round(t_open, 1), 's | 整本重算', round(t_all, 2), 's', flush=True)
    for lab, t in res:
        print('   ', lab, t, 's', flush=True)
    d.close(True)


def main():
    o = Office()
    try:
        for p in sys.argv[1:]:
            if '平台充电订单' in os.path.basename(p):
                order_book(o, p)
                continue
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
            last = last_row(zj, ZJc['date'], R0, ZJ1)
            col = ZJc['out'] if g(zj, f'{ZJc["out"]}{last}') else ZJc['inc']
            timed('资金台帐改最后一笔的金额', lambda: setv(zj, f'{col}{last}', g(zj, f'{col}{last}') + 1))
            mid = R0 + (last - R0) // 2
            colm = ZJc['out'] if g(zj, f'{ZJc["out"]}{mid}') else ZJc['inc']
            timed('资金台帐改中间一笔的金额', lambda: setv(zj, f'{colm}{mid}', g(zj, f'{colm}{mid}') + 1))
            acct0 = s_(zj, f'{ZJc["acct"]}{R0}')
            other = '备用金（现金）' if acct0 != '备用金（现金）' else '建行公户'
            timed('资金台帐改第一笔的账户', lambda: setv(zj, f'{ZJc["acct"]}{R0}', other))
            nxt = last + 1
            day = g(zj, f'{ZJc["date"]}{last}')

            def add_row():
                setv(zj, f'{ZJc["date"]}{nxt}', day)
                setv(zj, f'{ZJc["acct"]}{nxt}', acct0 or '建行公户')
                setv(zj, f'{ZJc["memo"]}{nxt}', '测试一笔')
                setv(zj, f'{ZJc["out"]}{nxt}', 123.45)
                setv(zj, f'{ZJc["party"]}{nxt}', s_(zj, f'{ZJc["party"]}{last}'))
            timed('资金台帐接着录一笔（5 格）', add_row)
            sd = d.Sheets.getByName(SD)
            ls = last_row(sd, SDc['party'], R0, SD1)
            timed('售电登记改一笔订单总额', lambda: setv(sd, f'{SDc["order"]}{ls}', g(sd, f'{SDc["order"]}{ls}') + 1))
            zc = d.Sheets.getByName(ZC)
            lz = last_row(zc, ZCc['no'], R0, ZC1)
            timed('资产登记改一项原值', lambda: setv(zc, f'{ZCc["cost"]}{lz}', g(zc, f'{ZCc["cost"]}{lz}') + 1))
            print(os.path.basename(p), f'资金台帐 {last - R0 + 1} 行', '| 打开', round(t_open, 1), 's | 整本重算', round(t_all, 2), 's', flush=True)
            for lab, t in res:
                print('   ', lab, t, 's', flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
