"""perf89.py <录入本.xlsx> [更多档…]  |  perf89.py --report <报表本.xlsx> [年 月 …]

用 LibreOffice 量第四版的流畅度（LibreOffice 只是参考：WPS、Excel 的计算引擎快一些）。
录入本：打开（不更新链接）、整本重算一次，然后做几种改动，每次 calculate()（只算受影响的公式）计时：销售录入改最后一笔的数量、
改中间一笔的数量、改第一笔的客户、在最后接着录一笔（日期、客户、商品、数量、发票情况、核销状态：出库商业、业务员、单价是淡绿默认）、
在中间插一行（插入复制的单元格）再录一笔；采购录入改一笔数量；资金录入接着录一笔；商品登记改一个供货价。
报表本（--report）：打开并更新链接（读到两次一样为止）的时间，再换首页的年月：只算受影响的公式（calculate，就是平常改一格要等的）和整本重算（calculateAll）各多久。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office, refresh
from layout89 import XS, GJ, ZJ, SP, XS_R0, GJ_R0, ZJ_R0, SP_R0, XSc, GJc, ZJc, SPc, XSH, ZJH, GJH

BIG = 40000


def last_row(sh, col, first, last=BIG):
    arr = sh.getCellRangeByName(f'{col}{first}:{col}{last}').getDataArray()
    n = -1
    for i, row in enumerate(arr):
        if row[0] not in ('', None):
            n = i
    return first + n


def last_formula_row(sheet, col_, first, last=BIG):
    arr = sheet.getCellRangeByName(f'{col_}{first}:{col_}{last}').getFormulaArray()
    n = -1
    for i, row in enumerate(arr):
        if str(row[0]).startswith('='):
            n = i
    return first + n


def entry(o, p):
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
    last = last_row(xs, XSc['date'], XS_R0)
    q = XSc['qty']
    timed('销售录入改最后一笔的数量', lambda: setv(xs, f'{q}{last}', g(xs, f'{q}{last}') + 1))
    mid = XS_R0 + (last - XS_R0) // 2
    timed('销售录入改中间一笔的数量', lambda: setv(xs, f'{q}{mid}', g(xs, f'{q}{mid}') + 1))
    other = s_(xs, f'{XSc["cus"]}{last}')
    timed('销售录入改第一笔的客户', lambda: setv(xs, f'{XSc["cus"]}{XS_R0}', other))
    nxt = last + 1
    vals = {k: (g(xs, f'{XSc[k]}{last}') if k == 'date' else s_(xs, f'{XSc[k]}{last}')) for k in ('date', 'cus', 'prod')}

    def add_sale(r):
        setv(xs, f'{XSc["date"]}{r}', vals['date'])
        setv(xs, f'{XSc["cus"]}{r}', vals['cus'])
        setv(xs, f'{XSc["prod"]}{r}', vals['prod'])
        setv(xs, f'{XSc["qty"]}{r}', 5)
        setv(xs, f'{XSc["inv"]}{r}', '是')
        setv(xs, f'{XSc["st"]}{r}', '未付清')
    timed('销售录入接着录一笔（6 格）', lambda: add_sale(nxt))
    tx = last_formula_row(xs, XSH['has'], XS_R0)

    def insert_mid():
        xs.Rows.insertByIndex(mid - 1, 1)
        cur = xs.createCursor()
        cur.gotoEndOfUsedArea(False)
        lc = cur.RangeAddress.EndColumn
        src = xs.getCellRangeByPosition(0, tx, lc, tx).RangeAddress      # the last formula row (moved down by one)
        xs.copyRange(xs.getCellByPosition(0, mid - 1).CellAddress, src)
        add_sale(mid)
    timed('销售录入中间插一行再录一笔', insert_mid)
    gj = d.Sheets.getByName(GJ)
    lg = last_row(gj, GJc['date'], GJ_R0)
    timed('采购录入改一笔数量', lambda: setv(gj, f'{GJc["qty"]}{lg}', g(gj, f'{GJc["qty"]}{lg}') + 1))
    zj = d.Sheets.getByName(ZJ)
    lz = last_row(zj, ZJc['date'], ZJ_R0)
    day, acct = g(zj, f'{ZJc["date"]}{lz}'), s_(zj, f'{ZJc["acct"]}{lz}')

    def add_cash():
        n = lz + 1
        setv(zj, f'{ZJc["date"]}{n}', day)
        setv(zj, f'{ZJc["acct"]}{n}', acct)
        setv(zj, f'{ZJc["memo"]}{n}', '客户回款')
        setv(zj, f'{ZJc["inc"]}{n}', 1000)
        setv(zj, f'{ZJc["cat"]}{n}', s_(zj, f'{ZJc["cat"]}{lz}'))
    timed('资金录入接着录一笔（5 格）', add_cash)
    sp = d.Sheets.getByName(SP)
    timed('商品登记改一个供货价', lambda: setv(sp, f'{SPc["gh"]}{SP_R0}', g(sp, f'{SPc["gh"]}{SP_R0}') + 1))
    print(os.path.basename(p), f'销售录入 {last - XS_R0 + 1} 行', '| 打开', round(t_open, 1), 's | 整本重算', round(t_all, 1), 's |',
          res, flush=True)
    d.close(True)


def report(o, p, views):
    from rbase89 import HOME
    t0 = time.time()
    d = o.open(p, update=True)
    prev, n = None, 0
    while True:
        refresh(o, d)
        n += 1
        cur = d.Sheets.getByName(HOME).getCellRangeByName('A1:H21').getDataArray()
        if n >= 3 and cur == prev:
            break
        prev = cur
        if n >= 10:
            break
    t_open = time.time() - t0
    res = []
    h = d.Sheets.getByName(HOME)
    for y, mo in views:
        t = time.time()
        if h.getCellRangeByName('B4').Value != int(y):      # like a person: only the cells that change
            h.getCellRangeByName('B4').Value = int(y)
        h.getCellRangeByName('D4').Value = int(mo)
        d.calculate()
        t1 = time.time()
        d.calculateAll()
        res.append((f'{y}-{mo}', round(t1 - t, 1), round(time.time() - t1, 1)))
    print(os.path.basename(p), '| 打开、更新链接（读', n, '次）', round(t_open, 1), 's | 换首页年月（只算受影响的、整本重算）', res, flush=True)
    d.close(True)


def main():
    args = sys.argv[1:]
    if args and args[0] == '--report':
        o = Office(trusted=[os.path.dirname(os.path.abspath(args[1]))])
        try:
            report(o, args[1], [(args[i], args[i + 1]) for i in range(2, len(args), 2)])
        finally:
            o.close()
        return
    o = Office()
    try:
        for p in args:
            entry(o, p)
    finally:
        o.close()


if __name__ == '__main__':
    main()
