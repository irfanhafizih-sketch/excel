"""Fake-data test of the A116 books (A116_SMALL=1 to run fast): fill the entry book with tdata116, recalculate the merged copy (entry +
report sheets) in LibreOffice for each view, and compare every number with tmodel116 (worked out from the rules, not from the formulas).
usage: A116_SMALL=1 python3 test116.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--entry]
       python3 test116.py <recalc.py> <输出资料夹> --pair [--merged <合并验算档>]     (示范/: the two real books with the clean data, full size)
A116_VIEWS=1,3 runs some of the views only."""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl.utils import column_index_from_string as CI
from layout116 import *
import tdata116 as T

D = dt.date
VIEWS = [  # (年, 月, 超市卡收入, 公共分摊, 报表本上的选择)
    (None, None, '兑换时', '不分摊', dict()),   # 往来对账单、员工明细空着＝第一个（联创电子、张敏）
    (2025, 12, '兑换时', '按收入', dict(yl='超市卡', ky_day=D(2026, 2, 20), bx_day=D(2025, 12, 15), bx_emp='李强', dz_unit='南湖电力',
                                       dz_d0=D(2025, 10, 1), dz_d1=D(2025, 12, 31))),
    (2026, 2, '售卡时', '按比例', dict(yl='公共', ky_day=D(2026, 3, 31), bx_day=D(2026, 3, 10), dz_unit='粮油批发中心', dz_d0=D(2025, 11, 1))),
]


def auto_no(rows, i, prefix, win=400):
    """the 订单号 / 批次号 the entry book gives row i (prefix + yymmdd + "-" + n-th of that day in the rows above)"""
    r = rows[i]
    if r.get('no'):
        return r['no']
    d = r.get('date')
    if not isinstance(d, dt.date):
        return ''
    n = sum(1 for k in range(max(0, i - win), i) if rows[k].get('date') == d) + 1
    return f'{prefix}{d:%y%m%d}-{n:02d}'


def refs(data):
    """'O3' → the number of order 3, 'K2' → the number of card batch 2"""
    o = {f'O{i + 1}': auto_no(data['orders'], i, 'LP') for i in range(len(data['orders']))}
    k = {f'K{i + 1}': auto_no(data['cards'], i, 'CK') for i in range(len(data['cards']))}
    return {**o, **k}


def _w(ws, r, col_, v):
    ws.cell(r, CI(col_)).value = v


def _rows(ws, cmap, rows, ref, keys=None):
    for i, row in enumerate(rows):
        for k, v in row.items():
            if k == 'hint' or v is None:
                continue
            if keys and k not in keys:
                continue
            if isinstance(v, str) and k in ('no', 'ord') and v in ref:
                v = ref[v]
            _w(ws, R0 + i, cmap[k], v)


def fill_entry(wb, clean=True, cardrec='兑换时', alloc='不分摊'):
    data = T.rows(clean)
    ref = refs(data)
    ws = wb[JC]
    for k, v in T.SETTINGS.items():
        _w(ws, SET[k], 'B', v)
    _w(ws, SET['cardrec'], 'B', cardrec)
    _w(ws, SET['alloc'], 'B', alloc)
    for i in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'open', 'note'):
            _w(ws, i, ACCc[k], None)
    for i, (n, t, o) in enumerate(T.ACCOUNTS):
        _w(ws, ACC0 + i, ACCc['name'], n)
        _w(ws, ACC0 + i, ACCc['type'], t)
        _w(ws, ACC0 + i, ACCc['open'], o)
    for i in range(PT0, PT1 + 1):
        for k in ('name', 'day', 'note'):
            _w(ws, i, PTc[k], None)
    for i, (n, d) in enumerate(T.PLATFORMS):
        _w(ws, PT0 + i, PTc['name'], n)
        _w(ws, PT0 + i, PTc['day'], d)
    _rows(wb[DW], DWc, data['units'], ref)
    _rows(wb[YG], YGc, data['emps'], ref)
    _rows(wb[LP], LPc, data['orders'], ref)
    _rows(wb[SK], SKc, data['cards'], ref)
    _rows(wb[DH], DHc, data['redeems'], ref)
    _rows(wb[CG], CGc, data['purchases'], ref)
    _rows(wb[ZJ], ZJc, data['cash'], ref)
    _rows(wb[GZ], GZc, data['payroll'], ref)
    _rows(wb[TZ], TZc, data['adjust'], ref)
    _rows(wb[KU], KUc, data['stock'], ref)
    _rows(wb[QC], QCc, data['opening'], ref)
    for sh, key in ((XX, 'xx'), (JX, 'jx')):
        ws = wb[sh]
        for i, row in enumerate(data[key]):
            r = R0 + i
            for j, v in enumerate(row['cells']):
                if v is not None:
                    ws.cell(r, 1 + j).value = v
            for k in ('pick', 'segp', 'nop'):
                v = row.get(k)
                if v is not None:
                    _w(ws, r, FPc[k], ref.get(v, v))


def fill_view(wb, view):
    import rbase116 as RB
    y, m = view[0], view[1]
    ws = wb[RB.HOME]
    ws['B4'] = y
    ws['D4'] = m
    sel = view[4] if len(view) > 4 else {}
    wb[RB.YL]['C3'] = sel.get('yl')
    wb[RB.KY]['C3'] = sel.get('ky_day')
    wb[RB.BX]['C3'] = sel.get('bx_day')
    wb[RB.BX][f'C{RB.ROWS["bx3_sel"]}'] = sel.get('bx_emp')
    wb[RB.DZ]['B3'] = sel.get('dz_unit')
    wb[RB.DZ]['D3'] = sel.get('dz_d0')
    wb[RB.DZ]['F3'] = sel.get('dz_d1')


def run(recalc, outdir, clean=False, reuse=False, entry_only=False):
    import build116
    import tview116 as V
    import tmodel116 as M
    from openpyxl import load_workbook
    os.makedirs(outdir, exist_ok=True)
    pick = os.environ.get('A116_VIEWS')
    idx = [int(x) for x in pick.split(',')] if pick else list(range(1, len(VIEWS) + 1))
    total_ok = total_bad = 0
    if reuse:                                   # the sheet layout (NAMES, ROWS) without recalculating
        from openpyxl import Workbook
        import report116
        report116.build_report(Workbook(), ext=False)
    for n in idx:
        view = VIEWS[n - 1]
        path = os.path.join(outdir, f'_test_v{n}.xlsx')
        if not reuse:
            info = build116.recalc_merged(path, recalc, lambda wb: fill_entry(wb, clean, view[2], view[3]), lambda wb: fill_view(wb, view),
                                          entry_only=entry_only)
            print(f'view {n}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary'), flush=True)
        wb = load_workbook(path, data_only=True)
        model = M.Model(T.rows(clean), refs(T.rows(clean)), cardrec=view[2], alloc=view[3])
        res = V.compare(wb, model, view, entry_only=entry_only)
        bad = [x for x in res if not x[3]]
        total_ok += len(res) - len(bad)
        total_bad += len(bad)
        print(f'view {n} {view}: {len(res) - len(bad)} / {len(res)} ok', flush=True)
        for what, got, want, ok in bad[:40]:
            print('   ', what, 'got', got, 'want', want)
    print('total', total_ok, 'ok,', total_bad, 'bad')
    return total_bad


def pair(recalc, outdir, merged_path=None):
    """示范/: the two books with the clean fake data (full size), 首页 empty; the merged copy is then compared with the model once"""
    import build116
    import tview116 as V
    import tmodel116 as M
    view = VIEWS[0]
    info = build116.main(outdir, recalc, lambda wb: fill_entry(wb, True, view[2], view[3]), lambda wb: fill_view(wb, view), merged_path=merged_path)
    data = T.rows(True)
    res = V.compare(info['src'], M.Model(data, refs(data), cardrec=view[2], alloc=view[3]), view)
    bad = [x for x in res if not x[3]]
    print(f'示范 {view}: {len(res) - len(bad)} / {len(res)} ok', flush=True)
    for what, got, want, ok in bad[:40]:
        print('   ', what, 'got', got, 'want', want)
    return len(bad)


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    if '--pair' in sys.argv:
        sys.exit(1 if pair(args[0], args[1], mp) else 0)
    else:
        sys.exit(1 if run(args[0], args[1], clean='--clean' in sys.argv, reuse='--reuse' in sys.argv,
                          entry_only='--entry' in sys.argv) else 0)
