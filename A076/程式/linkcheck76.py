"""linkcheck76.py <folder with the two books> <values.pkl> [月 …]

Real two-file test in LibreOffice: open the report book on its own, let it pull the entry book through its link,
and compare every formula value of the visible report sheets with the merged recalculation (values.pkl written by
fix1027.py). Then set 首页's month to each month given and print 拼多多对账「二」 for the stores with numbers, and
首页's 对账提示 rows.
"""
import os
import pickle
import shutil
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from calc76 import read_sheet
from layout import ENTRY_FILE, REPORT_FILE
from linktest import Office, cell, refresh


def same(a, b):
    if isinstance(b, float):
        return isinstance(a, float) and abs(a - b) <= 0.005 + 1e-9 * abs(b)
    return (a or '') == (b or '')


def stable_read(o, d, sheets):
    d.calculateAll()
    refresh(o, d)
    refresh(o, d)
    d.calculateAll()
    live = {s: read_sheet(d.Sheets.getByName(s)) for s in sheets}
    for k in range(6):
        refresh(o, d)
        d.calculateAll()
        again = {s: read_sheet(d.Sheets.getByName(s)) for s in sheets}
        if again == live:
            return live, k + 2
        live = again
    return live, None


def main(folder, values, months=()):
    want = pickle.load(open(values, 'rb'))['report']
    work = os.path.join(folder, '_linktest')
    os.makedirs(work, exist_ok=True)
    for f in (ENTRY_FILE, REPORT_FILE):
        shutil.copy(os.path.join(folder, f), os.path.join(work, f))
    o = Office(trusted=[work])
    d = None
    bad = n = 0
    try:
        t0 = time.time()
        d = o.open(os.path.join(work, REPORT_FILE))
        visible = [s for s in d.Sheets.ElementNames if d.Sheets.getByName(s).IsVisible]
        live, rounds = stable_read(o, d, visible)
        print(f'report book opened + link refreshed in {time.time() - t0:.0f}s (stable after {rounds} reads)')
        for s in visible:
            for k, v in want.get(s, {}).items():
                n += 1
                if not same(live[s].get(k, ''), v):
                    bad += 1
                    if bad <= 15:
                        print('   XX', s, k, '| linked:', repr(live[s].get(k))[:60], '| merged:', repr(v)[:60])
        print(f'   {n} formula cells compared, {bad} different')
        for m in months:
            d.Sheets.getByName('首页').getCellRangeByName('E4').setValue(int(m))
            d.calculateAll()
            print(f'== 首页 month {m}')
            print('   拼多多对账「二」 店铺 | 本月净额 | #总计 | 差异 | 月初 | 月末 | 台帐提现 | 提现差异 | 台帐保证金 | 保证金差异 | 未归类')
            for r in range(59, 91):
                vals = [cell(d, '拼多多对账', f'{c}{r}') for c in 'ACDEFGHIJKL']
                if vals[0] and any(isinstance(v, float) and v for v in vals[1:]):
                    print('  ', r, ' | '.join(str(round(v, 2)) if isinstance(v, float) else str(v) for v in vals))
            for r in range(34, 41):
                print('   首页', r, [cell(d, '首页', f'{c}{r}') for c in 'ABC'])
    finally:
        if d is not None:
            d.close(True)
        o.close()
    return bad


if __name__ == '__main__':
    sys.exit(1 if main(sys.argv[1], sys.argv[2], sys.argv[3:]) else 0)
