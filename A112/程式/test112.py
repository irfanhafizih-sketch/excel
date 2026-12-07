"""A112 假资料测试：把 tdata112 的假帐填进合并验算档（录入本＋报表本，本地参照），LibreOffice 算一次，录入本每个自动栏、淡绿默认、问题提示、
账户余额、红字注意数，报表本的底稿（列表、月度、车辆、往来、人员、账户、提醒、对账、台账、货物）和每张报表跟 tmodel112／tmodel112b 照规则
独立算的逐格比（tview112／tview112b）。看三次（首页的年月、范围，对账单、车辆台账、资金日记账选的）。
usage: test112.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair [--merged <合并验算档>]]
  --clean：不放填错的行；--reuse：只重看上次算好的档；--pair：用 build112.main 产生示范两本（不放填错的）到 <输出资料夹>，再跟模型比一次。
  A112_VIEWS=1,3 只算其中几次；A112_SMALL=1 是小容量（开发用）。"""
import collections
import copy
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout112 import *
import tdata112 as TD
import tmodel112 as TM
import tmodel112b as TMB
import tview112 as TV
import build112
import rbase112 as RB

D = dt.date
VIEWS = [
    dict(name='V1', year=2025, month=12),
    dict(name='V2', year=2026, month=2, rng='本年', alloc='按收入', dz=('邹君', None, None), tz=('新N45560', None, None),
         zjr=('宝航0829对公', None, None, None)),
    dict(name='V3', rng='开账以来', dz=('四标项目部', D(2025, 11, 1), D(2026, 2, 28)), tz=('新N57198', D(2025, 12, 15), D(2026, 3, 20)),
         zjr=('', '收运费', D(2025, 10, 1), D(2026, 3, 31))),
]


def data_for(v, clean):
    d = TD.make(clean=clean)
    if v.get('alloc'):
        d['settings'] = dict(d['settings'], alloc=v['alloc'])
    return d


def fill_report(v):
    def f(wb):
        h = wb[RB.HOME]
        h['B4'] = v.get('year')
        h['D4'] = v.get('month')
        h['F4'] = v.get('rng')
        if v.get('dz'):
            u, a, b = v['dz']
            wb[RB.DZ]['B3'], wb[RB.DZ]['E3'], wb[RB.DZ]['G3'] = u, a, b
        if v.get('tz'):
            u, a, b = v['tz']
            wb[RB.TZB]['B3'], wb[RB.TZB]['D3'], wb[RB.TZB]['F3'] = u, a, b
        if v.get('zjr'):
            a, c, s, e = v['zjr']
            z = wb[RB.ZJR]
            z['B3'], z['D3'], z['F3'], z['H3'] = a or None, c or None, s, e
    return f


def ensure_rows():
    """the report's row positions (ROWS) are filled while the report is built: build one in memory when --reuse skips the build"""
    if not RB.ROWS:
        from entry112 import build_entry
        from report112 import build_report
        build_report(build_entry(), ext=False)


def model(d, v):
    E = TM.Entry(d)
    R = TMB.Rep(E, v)
    return E, R


def summarize(bad):
    kinds = collections.Counter()
    for b in bad:
        where = b[1]
        kinds[(where.split('!')[0], where[where.find('(') + 1:-1].split(' ')[0] + ' ' + (where[where.find('(') + 1:-1].split(' ') + [''])[1]
               if '(' in where else '')] += 1
    for k, n_ in kinds.most_common(60):
        print('  kind', n_, k)
    for b in bad[:150]:
        print('  BAD', b)


def run(recalc, outdir, clean=False, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    want = os.environ.get('A112_VIEWS')
    views = [v for i, v in enumerate(VIEWS, 1) if not want or str(i) in want.split(',')]
    tot_ok, tot_bad = 0, []
    for v in views:
        d = data_for(v, clean)
        path = os.path.join(outdir, f'test_{v["name"]}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse or not os.path.exists(path):
            info = build112.recalc_merged(path, recalc, lambda wb, d=d: TD.fill(wb, d), fill_report(v))
            print(v['name'], 'recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or info.get('raw') or '', flush=True)
        wb = load_workbook(path, data_only=True)
        ensure_rows()
        E, R = model(d, v)
        C = TV.compare(wb, E, R)
        print(v['name'], f'(看 {R.Y}年{R.M}月 {R.seg_name})', 'ok', C.ok, 'bad', len(C.bad), flush=True)
        tot_ok += C.ok
        tot_bad += [(v['name'],) + b for b in C.bad]
    print('total ok', tot_ok, 'bad', len(tot_bad))
    summarize(tot_bad)
    return tot_bad


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    recalc, outdir = args[0], args[1]
    if '--pair' in sys.argv:                    # 示范两本（不放填错的），再拿合并验算档跟模型比一次（正式容量、首页空着）
        d = TD.make(clean=True)
        info = build112.main(outdir, recalc, fill=lambda wb: TD.fill(wb, d), fill_report=None, merged_path=mp)
        E, R = model(d, {})
        C = TV.compare(info['src'], E, R)
        print('示范 vs 模型', f'(看 {R.Y}年{R.M}月)', 'ok', C.ok, 'bad', len(C.bad), flush=True)
        summarize([('示范',) + b for b in C.bad])
        sys.exit(1 if C.bad else 0)
    else:
        bad = run(recalc, outdir, clean='--clean' in sys.argv, reuse='--reuse' in sys.argv)
        sys.exit(1 if bad else 0)
