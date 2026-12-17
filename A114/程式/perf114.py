"""perf114.py <录入本.xlsx 或 订单本.xlsx> [更多档…]

用 LibreOffice 量“录一笔要等多久”：打开（不更新链接）、整本重算一次，然后做几种改动，每次 calculate()（只算受影响的公式）计时。
录入本：资金台帐改最后一笔的金额、改中间一笔的金额（这个账户后面每一行的余额都要接着算）、改第一笔的账户、在最后接着录一笔（日期、账户、
摘要、支出、往来单位）；电费账单改最后一张的工商业电费；资产登记改一项原值；站点信息改一个站点的年租金。
订单本（档名有「平台导出订单」）：最后一个有资料的月份表改最后一行的总收入（总费用）、在最后接着贴 200 行（复制上面的行）、清掉那 200 行、
平台基础资料改一个站点的别名。LibreOffice 只是参考（WPS、Excel 的计算引擎快一些）。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office
from layout114 import ZJ, GJ, ZC, ZD, ZJc, GJc, ZCc, ZDc, R0, ZJ1, GJ1, ZC1, ZD1


def last_row(sh, col, first, last):
    arr = sh.getCellRangeByName(f'{col}{first}:{col}{last}').getDataArray()
    n = -1
    for i, row in enumerate(arr):
        if row[0] not in ('', None):
            n = i
    return first + n


def col_of(i):
    return chr(65 + i) if i < 26 else chr(64 + i // 26) + chr(65 + i % 26)


def order_book(o, p):
    from layout114 import OJ, OBc, OB0, ob_months, ob_sheet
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
        arr = sh.getCellRangeByName('A1:C5001').getDataArray()
        n = max((i for i, r in enumerate(arr) if any(v not in ('', None) for v in r)), default=-1) + 1
        if n > 3:
            sheet, nrow = sh, n
    rows5 = sheet.getCellRangeByName('A1:Z5').getDataArray()
    hr = next(i for i, r in enumerate(rows5) if '站点名称' in r)
    head = list(rows5[hr])
    ct = head.index('总收入_元') if '总收入_元' in head else head.index('总费用')
    amt = sheet.getCellRangeByName(f'{col_of(ct)}{nrow}')
    timed('月份表改最后一行的总收入', lambda: setattr(amt, 'Value', amt.Value + 1))
    k = min(200, nrow - hr - 1)
    data = sheet.getCellRangeByName(f'A{nrow - k + 1}:Z{nrow}').getDataArray()
    data = (data * (200 // k + 1))[:200]
    dst = sheet.getCellRangeByName(f'A{nrow + 1}:Z{nrow + 200}')
    timed('月份表接着贴 200 行', lambda: dst.setDataArray(data))
    blank = tuple(tuple('' for _ in r) for r in data)
    timed('清掉贴的 200 行', lambda: dst.setDataArray(blank))
    oj = d.Sheets.getByName(OJ)
    al = oj.getCellRangeByName(f'{OBc["sa2"]}{OB0}')
    timed('平台基础资料改一个站点的别名', lambda: setattr(al, 'String', '测试别名'))
    print(os.path.basename(p), f'{sheet.Name} {nrow - hr - 1} 行', '| 打开', round(t_open, 1), 's | 整本重算', round(t_all, 2), 's', flush=True)
    for lab, t in res:
        print('   ', lab, t, 's', flush=True)
    d.close(True)


def main():
    o = Office()
    try:
        for p in sys.argv[1:]:
            if '平台导出订单' in os.path.basename(p):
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
            other = '赣州银行' if acct0 != '赣州银行' else '工商银行'
            timed('资金台帐改第一笔的账户', lambda: setv(zj, f'{ZJc["acct"]}{R0}', other))
            nxt = last + 1
            day = g(zj, f'{ZJc["date"]}{last}')

            def add_row():
                setv(zj, f'{ZJc["date"]}{nxt}', day)
                setv(zj, f'{ZJc["acct"]}{nxt}', acct0 or '工商银行')
                setv(zj, f'{ZJc["memo"]}{nxt}', '测试一笔')
                setv(zj, f'{ZJc["out"]}{nxt}', 123.45)
                setv(zj, f'{ZJc["party"]}{nxt}', s_(zj, f'{ZJc["party"]}{last}'))
            timed('资金台帐接着录一笔（5 格）', add_row)
            gj = d.Sheets.getByName(GJ)
            lg = last_row(gj, GJc['st'], R0, GJ1)
            timed('电费账单改最后一张的工商业电费', lambda: setv(gj, f'{GJc["fee"]}{lg}', g(gj, f'{GJc["fee"]}{lg}') + 1))
            zc = d.Sheets.getByName(ZC)
            lz = last_row(zc, ZCc['no'], R0, ZC1)
            timed('资产登记改一项原值', lambda: setv(zc, f'{ZCc["cost"]}{lz}', g(zc, f'{ZCc["cost"]}{lz}') + 1))
            zd = d.Sheets.getByName(ZD)
            lr = next((r for r in range(R0, ZD1 + 1) if g(zd, f'{ZDc["rent"]}{r}')), R0)
            timed('站点信息改一个站点的年租金', lambda: setv(zd, f'{ZDc["rent"]}{lr}', g(zd, f'{ZDc["rent"]}{lr}') + 12))
            print(os.path.basename(p), f'资金台帐 {last - R0 + 1} 行', '| 打开', round(t_open, 1), 's | 整本重算', round(t_all, 2), 's', flush=True)
            for lab, t in res:
                print('   ', lab, t, 's', flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
