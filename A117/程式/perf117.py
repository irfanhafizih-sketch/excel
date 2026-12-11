"""perf117.py <资金台帐报表.xlsx> [更多档…]（一年的量：先用 stress117.py 产生一本）

用 LibreOffice 量“录一笔要等多久”：打开、整本重算一次，然后做几种改动，每次 calculate()（只算受影响的公式）计时：
【数据录入】改最后一笔的金额、改中间一笔的金额、改第一笔的账户、在最后接着录一笔；【业务明细】改最后一笔的金额、接着录一笔、
【往来单位】加一个往来对象；【每日账簿】【流水汇总】换一个月。LibreOffice 只是参考（WPS、Excel 的计算引擎快一些）。"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office
from layout117 import LR, YW, WD, RZ, LS, LR1, LR2, YW1, YW2, WD1, WD2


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
            lr = d.Sheets.getByName(LR)
            last = max(LR1, last_row(lr, 'B', LR1, LR2))
            col = 'G' if g(lr, f'G{last}') else 'F'
            timed('数据录入改最后一笔的金额', lambda: setv(lr, f'{col}{last}', g(lr, f'{col}{last}') + 1))
            mid = LR1 + (last - LR1) // 2
            colm = 'G' if g(lr, f'G{mid}') else 'F'
            timed('数据录入改中间一笔的金额', lambda: setv(lr, f'{colm}{mid}', g(lr, f'{colm}{mid}') + 1))
            a0 = s_(lr, f'C{LR1}')
            other = s_(d.Sheets.getByName('基础资料'), 'B6') or a0
            timed('数据录入改第一笔的账户', lambda: setv(lr, f'C{LR1}', other if other != a0 else a0))
            day = g(lr, f'B{last}') or 46023

            def add_flow():
                setv(lr, f'B{last + 1}', day)
                setv(lr, f'C{last + 1}', a0)
                setv(lr, f'D{last + 1}', '手续费')
                setv(lr, f'G{last + 1}', 12.5)
            timed('数据录入接着录一笔（4 格）', add_flow)
            yw = d.Sheets.getByName(YW)
            yl = max(YW1, last_row(yw, 'B', YW1, YW2))
            timed('业务明细改最后一笔的金额', lambda: setv(yw, f'F{yl}', g(yw, f'F{yl}') + 1))

            def add_biz():
                setv(yw, f'B{yl + 1}', day)
                setv(yw, f'C{yl + 1}', '经营支出')
                setv(yw, f'E{yl + 1}', '手续费')
                setv(yw, f'F{yl + 1}', 12.5)
            timed('业务明细接着录一笔（4 格）', add_biz)
            wd = d.Sheets.getByName(WD)
            wl = max(WD1, last_row(wd, 'B', WD1, WD2))

            def add_party():
                setv(wd, f'B{wl + 1}', '新加的单位')
                setv(wd, f'C{wl + 1}', '借款人')
            timed('往来单位加一个往来对象（2 格）', add_party)
            rz = d.Sheets.getByName(RZ)
            timed('每日账簿换一个月', lambda: setv(rz, 'B3', day - 40))
            ls = d.Sheets.getByName(LS)
            timed('流水汇总换一个月', lambda: setv(ls, 'B3', day - 40))
            print(f'{os.path.basename(p)}：数据录入 {last - LR1 + 1} 行、业务明细 {yl - YW1 + 1} 行；打开 {t_open:.1f} 秒、'
                  f'整本重算 {t_all:.2f} 秒', flush=True)
            for lab, t in res:
                print(f'   {lab}：{t} 秒', flush=True)
            d.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    main()
