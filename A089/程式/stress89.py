"""stress89.py <她传的录入本> <输出资料夹> <recalc.py> [份数=6] [--merged <合并验算档>]
流畅度测试用的“一年左右的量”：把她 12-20 的录入本（销售录入、采购录入、资金录入、直营红包、后勤工资）每一行复制 n 份，每份日期往后挪
2 个月（她的资料大约两个月：6 份≈一年），产生两本（就是 build89 的做法），再用 perf89.py 量录入、打开、换月份要多久。只给测试用，不交付。"""
import datetime as dt
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.dont_write_bytecode = True
from openpyxl.utils.cell import range_boundaries, get_column_letter
from layout89 import *
import build89
import migrate89


def add_months(v, n):
    if not isinstance(v, (dt.datetime, dt.date)):
        return v
    y, m = divmod(v.month - 1 + n, 12)
    y += v.year
    m += 1
    last = (dt.date(y + (m // 12), m % 12 + 1, 1) - dt.timedelta(days=1)).day
    return v.replace(year=y, month=m, day=min(v.day, last))


DATE_COLS = {XS: [XSc['date']], GJ: [GJc['date'], GJc['idate']], ZJ: [ZJc['date']], HB: [], GZ: [], TZ: [TZc['date']]}


def stress(book, copies):
    out = {'cells': {s: dict(c) for s, c in book['cells'].items()}, 'used': dict(book['used']), 'merges': {}}
    for sh in LIGHT:
        n = book['used'].get(sh, 0)
        if not n:
            continue
        r0 = ROW0[sh]
        base = {k: v for k, v in book['cells'].get(sh, {}).items() if r0 <= k[0] < r0 + n}
        for k in range(1, copies):
            for (r, c), v in base.items():
                v2 = add_months(v, 2 * k) if c in DATE_COLS[sh] else v
                if sh in (HB, GZ) and c == {HB: HBc['month'], GZ: GZc['month']}[sh] and isinstance(v, str):
                    v2 = v                      # month texts stay (a second copy of the same month is fine for timing)
                out['cells'][sh][(r + k * n, c)] = v2
        out['used'][sh] = n * copies
        ms = []
        for m in book['merges'].get(sh, []):
            c1, r1, c2, r2 = range_boundaries(m)
            for k in range(copies):
                ms.append(f'{get_column_letter(c1)}{r1 + k * n}:{get_column_letter(c2)}{r2 + k * n}')
        out['merges'][sh] = ms
    return out


def main(args):
    merged = None
    if '--merged' in args:
        k = args.index('--merged')
        merged = args[k + 1]
        del args[k:k + 2]
    src, outdir, recalc = args[0], args[1], args[2]
    copies = int(args[3]) if len(args) > 3 else 6
    book = migrate89.load(src)
    big = stress(book, copies)
    print('rows:', {s: big['used'][s] for s in LIGHT}, flush=True)
    sizes = {s: big['used'].get(s, 0) for s in LIGHT}
    build89.main(outdir, recalc, sizes=sizes, fill=lambda wb: migrate89.apply(big, wb), merged_path=merged)


if __name__ == '__main__':
    main(sys.argv[1:])
