"""perf118.py <录入本.xlsx> [更多档…]（第二版）

用 LibreOffice 量“录一笔要等多久”：打开、整本重算一次，然后做几种改动，每次 calculate()（只算受影响的公式）计时：资金流水改最后一笔的金额、
改中间一笔的金额（这个账户后面每一行的余额都要接着算）、改第一笔的账户、在最后接着录一笔（5 格，含员工）；汽修_结算单导入在最后贴一行（A～Z）、
再贴 50 行（一次贴一个月的一部分）；应收应付登记接着录一笔；工资表改一个人的基本工资；销项发票贴一行。
录入的表是轻量版：只在有公式的行里录（最后一笔下面留的空行）。LibreOffice 只是参考（WPS、Excel 快一些）。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office
from layout118 import ZJ, JS, YS, GZ, XF, ZJc, JSc, YSc, GZc, FPc, R0, CAP1


def last_row(sh, col, first, last):
    arr = sh.getCellRangeByName(f'{col}{first}:{col}{last}').getDataArray()
    n = -1
    for i, row in enumerate(arr):
        if row[0] not in ('', None):
            n = i
    return first + n


def last_formula_row(sh, col, first, last):
    """the last row that still has a formula in column col (轻量版: the rows with formulas end below the data)"""
    arr = sh.getCellRangeByName(f'{col}{first}:{col}{last}').getFormulaArray()
    n = -1
    for i, row in enumerate(arr):
        if str(row[0]).startswith('='):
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
            last = max(R0, last_row(zj, ZJc['date'], R0, CAP1[ZJ]))
            zf = last_formula_row(zj, ZJc['tip'], R0, CAP1[ZJ])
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
                setv(zj, f'{ZJc["memo"]}{nxt}', '客户返点')
                setv(zj, f'{ZJc["cat"]}{nxt}', '支-业务费')
                setv(zj, f'{ZJc["out"]}{nxt}', 88)
                setv(zj, f'{ZJc["acct"]}{nxt}', acct1 or '现金')
            timed('资金流水接着录一笔（5 格）', add_cash)
            emp = ''
            for r in range(last, R0 - 1, -1):
                emp = s_(zj, f'{ZJc["emp"]}{r}')
                if emp:
                    break
            timed('　　　　　　　　　员工栏', lambda: setv(zj, f'{ZJc["emp"]}{nxt}', emp or '王强'))
            js = d.Sheets.getByName(JS)
            jl = max(R0, last_row(js, 'D', R0, CAP1[JS]))
            jf = last_formula_row(js, JSc['tip'], R0, CAP1[JS])
            src = None
            for r in range(jl, R0 - 1, -1):
                row = js.getCellRangeByName(f'A{r}:Z{r}').getDataArray()[0]
                if row[3] and row[0] and str(row[0])[:2] in ('20', '46'):
                    src = list(row)
                    break
            src = src or ['2026/12/1 0:00:00', '2026/12/1 9:00:00', '', '桂A00000', '', '', '临修', '', '已结算', '已结算', '500',
                          '0', '0', '500', '500', '0', '0', '0', '', '', '2026/12/1 0:00:00', '', '1', '1', '200', '']

            def paste_js(n, at):
                rows = []
                for k in range(n):
                    row = list(src)
                    row[3] = f'桂Z{k:05d}'
                    row[1] = f'2026/12/1 {8 + k % 10}:{k % 60:02d}:00'
                    rows.append(tuple(row))
                js.getCellRangeByName(f'A{at}:Z{at + n - 1}').setDataArray(tuple(rows))
            timed('汽修_结算单导入贴一行（26 格）', lambda: paste_js(1, jl + 1))
            n50 = max(0, min(50, jf - jl - 1))
            if n50:
                timed(f'汽修_结算单导入再贴 {n50} 行', lambda: paste_js(n50, jl + 2))
            ys = d.Sheets.getByName(YS)
            yl = max(R0, last_row(ys, YSc['date'], R0, CAP1[YS]))

            def add_ys():
                setv(ys, f'{YSc["date"]}{yl + 1}', day)
                setv(ys, f'{YSc["kind"]}{yl + 1}', '应付')
                setv(ys, f'{YSc["party"]}{yl + 1}', s_(ys, f'{YSc["party"]}{yl}') or '散客')
                setv(ys, f'{YSc["cat"]}{yl + 1}', '支-外修费')
                setv(ys, f'{YSc["amt"]}{yl + 1}', 300)
            timed('应收应付登记接着录一笔（5 格）', add_ys)
            gz = d.Sheets.getByName(GZ)
            gl = max(R0, last_row(gz, GZc['month'], R0, CAP1[GZ]))
            timed('工资表改一个人的基本工资', lambda: setv(gz, f'{GZc["base"]}{gl}', (g(gz, f'{GZc["base"]}{gl}') or 3000) + 100))
            xf = d.Sheets.getByName(XF)
            xl = max(R0, last_row(xf, 'D', R0, CAP1[XF]))
            row = list(xf.getCellRangeByName(f'A{xl}:AA{xl}').getDataArray()[0])
            row[3] = '26459999999999999999'

            def paste_xf():
                xf.getCellRangeByName(f'A{xl + 1}:AA{xl + 1}').setDataArray((tuple(row),))
            timed('销项发票贴一行', paste_xf)
            print(os.path.basename(os.path.dirname(os.path.abspath(p))), os.path.basename(p), f'打开 {t_open:.1f} 秒，整本重算 {t_all:.2f} 秒；',
                  f'资金流水 {last - R0 + 1} 行（公式到第 {zf} 行），结算单导入 {jl - R0 + 1} 行（公式到第 {jf} 行）', flush=True)
            for label, t in res:
                print(f'   {label}: {t} 秒', flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
