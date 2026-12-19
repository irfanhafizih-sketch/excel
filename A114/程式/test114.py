"""Fake-data test of the A114 books (A114_SMALL=1 to run fast): fill the entry book and the order book with tdata114, recalculate the
merged copy in LibreOffice for each view, and compare every number with tmodel114 (worked out from the rules, not from the formulas).
usage: A114_SMALL=1 python3 test114.py <recalc.py> <输出资料夹> [--clean] [--reuse]
       python3 test114.py <recalc.py> <输出资料夹> --pair          (示范/: the three real books with the clean fake data, full size)
A114_VIEWS=1,3 runs some of the views only."""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl.utils import column_index_from_string as CI
from layout114 import *
import tdata114 as T
import tmodel114 as M

VIEWS = [  # (年, 月, 站点报表期间, 公共分摊, 基础资料① 分时设置, 分时电量分析的站点, 站点月度趋势的站点, 电费分析的期间, 站点经营分析的期间)
    (None, None, None, '不分摊', None, None, None, None, None),
    (2025, 12, '本月', '按收入', 'B', '东站', '酒店站', '累计', '年度'),
    (2026, 2, '开账以来', '按电量', 'C', '南站', '东站', None, '月度'),
    (2026, 3, '年度', '不分摊', 'B', '北站', '没有的站', '本月', '乱写的'),
]
TOU_SETS = {'B': T.TOU_SET_B, 'C': T.TOU_SET_C}


def _w(ws, r, col_, v, fmt=None):
    c = ws.cell(r, CI(col_))
    c.value = v
    if fmt:
        c.number_format = fmt


def fill_entry(wb, clean=True, alloc='不分摊', tou=None):
    ws = wb[JC]
    _w(ws, SET['open'], 'B', T.OPEN)
    _w(ws, SET['name'], 'B', T.SETTINGS['name'])
    _w(ws, SET['alloc'], 'B', alloc)
    for k, v in (TOU_SETS.get(tou) or {}).items():
        _w(ws, SET[k], 'B', v)
    for i in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'open', 'note'):
            _w(ws, i, ACCc[k], None)
    for i, (n, t, o) in enumerate(T.ACCOUNTS):
        _w(ws, ACC0 + i, ACCc['name'], n)
        _w(ws, ACC0 + i, ACCc['type'], t)
        if o is not None:
            _w(ws, ACC0 + i, ACCc['open'], o)
    # 往来单位（预填的平台待结算款在第一行）
    ws = wb[DW]
    C = DWc
    for i, (n, t, days, ar0, ap0, o0, l0, share) in enumerate(T.PARTIES):
        r = R0 + i
        for k, v in (('name', n), ('type', t), ('days', days), ('ar0', ar0), ('ap0', ap0), ('o0', o0), ('l0', l0), ('share', share)):
            _w(ws, r, C[k], v)
    # 站点信息
    ws = wb[ZD]
    C = ZDc
    rows = list(T.STATIONS) + ([] if clean else [T.BAD_STATION])
    for (no, name, done, mode, rent, rate, term, owner, start, sbase, payee, group, stop, piles, kw) in rows:
        r = R0 + no - 1
        for k, v in (('name', name), ('done', done), ('mode', mode), ('rent', rent), ('rate', rate), ('term', term), ('owner', owner),
                     ('payee', payee), ('group', group), ('stop', stop), ('piles', piles), ('kw', kw)):
            if v is not None:
                _w(ws, r, C[k], v)
        if start:
            _w(ws, r, C['start'], start)
        if sbase:
            _w(ws, r, C['sbase'], sbase)
    # 资金台帐
    ws = wb[ZJ]
    C = ZJc
    for i, (d, a, memo, inc, out, party, cat, st, gm, peer, asset, bm) in enumerate(T.cash(clean)):
        r = R0 + i
        for k, v in (('date', d), ('acct', a), ('memo', memo), ('inc', inc), ('out', out), ('party', party), ('gm', gm), ('peer', peer),
                     ('asset', asset), ('bm', bm)):
            if v is not None:
                _w(ws, r, C[k], v)
        if cat is not None:
            _w(ws, r, C['cat'], cat)
        if st is not None:
            _w(ws, r, C['st'], st or None)
    # 电费账单
    ws = wb[GJ]
    C = GJc
    for i, (st, d1, d2, hh, kwh, fee, pf, amt, md, payee, five) in enumerate(T.bills(clean)):
        r = R0 + i
        for k, v in (('st', st), ('d1', d1), ('d2', d2), ('hh', hh), ('kwh', kwh), ('fee', fee), ('pf', pf)):
            if v is not None:
                _w(ws, r, C[k], v)
        for j, v in enumerate(five, 1):
            if v is not None:
                _w(ws, r, C[f'j{j}'], v)
        if amt is not None:
            _w(ws, r, C['amt'], amt)
        if md is not None:
            _w(ws, r, C['mon'], md)
        if payee is not None:
            _w(ws, r, C['party'], payee)
    for i, (ia, idt, ino) in T.bill_inv(clean).items():
        for k, v in (('iamt', ia), ('idate', idt), ('ino', ino)):
            if v is not None:
                _w(ws, R0 + i, C[k], v)
    # 其他售电
    ws = wb[SD]
    C = SDc
    for i, (st, md, kwh, fe, fs, amt, party) in enumerate(T.SD_ROWS):
        r = R0 + i
        for k, v in (('st', st), ('mon', md), ('kwh', kwh), ('fe', fe), ('fs', fs), ('party', party)):
            if v is not None:
                _w(ws, r, C[k], v)
        if amt is not None:
            _w(ws, r, C['amt'], amt)
    # 资产登记
    ws = wb[ZC]
    C = ZCc
    for i, (no, name, kind, st, party, cost, book, start, months, pl, pre, disp, dprice) in enumerate(T.ASSETS):
        r = R0 + i
        for k, v in (('no', no), ('name', name), ('kind', kind), ('st', st), ('party', party), ('cost', cost), ('book', book), ('start', start),
                     ('pre', pre), ('disp', disp), ('dprice', dprice)):
            if v is not None:
                _w(ws, r, C[k], v)
        if months is not None:
            _w(ws, r, C['months'], months)
        if pl is not None:
            _w(ws, r, C['pl'], pl)
    # 运维登记
    ws = wb[YW]
    for i, (st, md, on, flt, nt) in enumerate(list(T.YW_ROWS) + ([] if clean else list(T.BAD_YW))):
        r = R0 + i
        for k, v in (('st', st), ('mon', md), ('on', on), ('flt', flt), ('note', nt)):
            if v is not None:
                _w(ws, r, YWc[k], v)
    # 期初余额
    ws = wb[QC]
    for i, (item, amt) in enumerate(T.QC_ROWS):
        _w(ws, R0 + i, QCc['item'], item)
        _w(ws, R0 + i, QCc['amt'], amt)


def fill_order(wb, clean=True):
    from order114 import OBc as _OBc
    ws = wb[OJ]
    for k, (n, a) in T.ORDER_MAP.items():
        r = OB0 + k - 1
        ws.cell(r, CI(_OBc['sname'])).value = n
        if a:
            ws.cell(r, CI(_OBc['sa1'])).value = a
    for (y, m), (at, hdr, rows) in T.orders(clean).items():
        sh = wb[ob_sheet(y, m)]
        r0 = 1 if at == 'A1' else 2
        for j, h in enumerate(hdr):
            sh.cell(r0, 1 + j).value = h
        for i, row in enumerate(rows, 1):
            for j, v in enumerate(row):
                if v is not None:
                    sh.cell(r0 + i, 1 + j).value = v


def fill_view(wb, view):
    from rbase114 import HOME, FS, QS, DF, JY
    y, m, p, _alloc, _tou, fs, qs, dfp, jyp = view
    ws = wb[HOME]
    ws['B4'] = y
    ws['D4'] = m
    ws['F4'] = p
    wb[FS]['B3'] = fs
    wb[QS]['B3'] = qs
    wb[DF]['C3'] = dfp
    wb[JY]['C3'] = jyp


def run(recalc, outdir, clean=False, reuse=False):
    import build114
    import tview114 as V
    from openpyxl import load_workbook
    os.makedirs(outdir, exist_ok=True)
    pick = os.environ.get('A114_VIEWS')
    idx = [int(x) for x in pick.split(',')] if pick else list(range(1, len(VIEWS) + 1))
    total_ok = total_bad = 0
    if reuse:                                   # the sheet layout (NAMES, ROWS) without recalculating
        from openpyxl import Workbook
        import report114
        report114.build_report(Workbook(), ext=False)
    for n in idx:
        view = VIEWS[n - 1]
        path = os.path.join(outdir, f'_test_v{n}.xlsx')
        if not reuse:
            info = build114.recalc_merged(path, recalc, lambda wb: fill_entry(wb, clean, view[3], view[4]), lambda wb: fill_view(wb, view),
                                          lambda wb: fill_order(wb, clean), start=T.START)
            print(f'view {n}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary'), flush=True)
        wb = load_workbook(path, data_only=True)
        model = M.Model(clean=clean, alloc=view[3], tou=TOU_SETS.get(view[4]) or {})
        res = V.compare(wb, model, view)
        bad = [x for x in res if not x[3]]
        total_ok += len(res) - len(bad)
        total_bad += len(bad)
        print(f'view {n} {view}: {len(res) - len(bad)} / {len(res)} ok', flush=True)
        for what, got, want, ok in bad[:40]:
            print('   ', what, 'got', got, 'want', want)
    print('total', total_ok, 'ok,', total_bad, 'bad')
    return total_bad


def pair(recalc, outdir, merged_path=None):
    """示范/: the three books with the clean fake data (full size), 首页 empty; the merged copy is then compared with the model once"""
    import build114
    import tview114 as V
    info = build114.main(outdir, recalc, lambda wb: fill_entry(wb, True, '不分摊'), None, lambda wb: fill_order(wb, True), merged_path=merged_path,
                         start=T.START)
    view = VIEWS[0]
    res = V.compare(info['src'], M.Model(clean=True, alloc=view[3]), view)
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
        sys.exit(1 if run(args[0], args[1], clean='--clean' in sys.argv, reuse='--reuse' in sys.argv) else 0)
