"""stress116.py <out.xlsx> [copies=40]: an entry book with about a year and a half of entries for perf116.py (no LibreOffice): the
clean fake data (tdata116) with every list repeated, dates moved 35 days a copy (copies take the automatic numbers, not the custom
ones, and no 开账时已兑换). 40 copies: 资金台帐 2,960 rows, 礼品卡订单 520, 采购登记 840, 超市卡兑换 600, 超市卡销售 280, 工资表 1,080."""
import datetime as dt
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import entry116
import test116
import tdata116 as T

_orig = T.rows


def _shift(v, i):
    return v + dt.timedelta(days=35 * i) if isinstance(v, (dt.date, dt.datetime)) else v


def rows(clean=True, copies=40):
    d = _orig(clean)
    for key in ('orders', 'cards', 'redeems', 'purchases', 'cash', 'payroll'):
        base = d[key]
        out = list(base)
        for i in range(1, copies):
            for r in base:
                r2 = {f: _shift(v, i) for f, v in r.items()}
                for f in ('no', 'pre'):
                    r2.pop(f, None)
                out.append(r2)
        d[key] = out
    return d


if __name__ == '__main__':
    k = int(sys.argv[2]) if len(sys.argv) > 2 else 40
    T.rows = test116.T.rows = lambda clean=True: rows(clean, k)
    wb = entry116.build_entry()
    test116.fill_entry(wb, True, '兑换时', '不分摊')
    wb.save(sys.argv[1])
    print('saved', sys.argv[1], {key: len(v) for key, v in T.rows().items() if isinstance(v, list)})
