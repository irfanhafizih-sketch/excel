"""Test: build the merged book (entry + report sheets, local refs) from a book, set the report selectors, recalc in LibreOffice and
compare every entry row and every report cell (底稿 and the visible sheets) with the independent model (tmodeljd + tviewjd + tview2jd).
usage: testjd.py <recalc.py> <暂存资料夹> [--book demo|bad] [--variant] [--views=1,2,3,4] [--reuse]
  --book demo: 示范的模拟资料（小容量用 JD_SMALL=1）; bad (default): 示范资料加上每一张表故意填错的行（tdatajd）。
  --variant: 换一组设置（公共按收入分摊、看到期日另填、默认账期改）；--variant2: 按比例分摊 70%、账期和看到期日填错。"""
import os
import pickle
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
import buildjd
import tmodeljd
import tviewjd
import tview2jd
import rbasejd
import ledgerjd
from rbasejd import ROWS, HOME, ZJH, PZ
from layoutjd import CAP, LIGHT

# (首页年, 月, 资金汇总选的账户, 记账凭证号)
VIEWS = {1: (None, None, None, None),
         2: (2026, 9, '公司银行', '转-003'),
         3: (2026, 8, '微信收款', '记-005'),
         4: (2027, 3, None, '转-001'),
         5: (2026, 10, '前台现金', '记-012'),
         6: (2026, 12, '支付宝收款', '转-002')}


def fill_report_fn(view):
    year, month, acc, vno = view

    def f(wb):
        h = wb[HOME]
        h['B4'] = year
        h['D4'] = month
        if acc:
            wb[ZJH][f'B{ROWS["zjh_sel"]}'] = acc
        wb[PZ]['B3'] = vno
    return f


def check_caps(book):
    import filljd
    for key, sh in filljd.SHEET_OF.items():
        n = len(book.get(key) or [])
        assert n <= CAP[sh], (sh, n, CAP[sh], 'the test book must fit the report capacity')


def run(recalc, tmp, book, views, reuse=False, entry=True):
    os.makedirs(tmp, exist_ok=True)
    check_caps(book)
    m = tmodeljd.Model(book)
    total_bad = 0
    total = 0
    for n_, vk in enumerate(views):
        view = VIEWS[vk]
        path = os.path.join(tmp, f'test_v{vk}.xlsx')
        if not reuse or not os.path.exists(path):
            t0 = time.time()
            info = buildjd.recalc_merged(path, recalc, book, fill_report_fn(view))
            pickle.dump((dict(ROWS), dict(rbasejd.NAMES), dict(ledgerjd.M)), open(path + '.rows', 'wb'))
            print(f'view {vk}: recalc {round(time.time() - t0)} s', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', flush=True)
        rows, names, mm = pickle.load(open(path + '.rows', 'rb'))
        wb = load_workbook(path, data_only=True)
        v = tviewjd.View(m, *view)
        E = tview2jd.expected_report(m, v, names, rows, mm)
        if entry and n_ == 0:
            E.update(tview2jd.expected_entry(m))
        bad = tview2jd.compare(wb, E, f'view {vk}')
        total_bad += len(bad)
        total += len(E)
    print(f'total compared {total}, differ {total_bad}')
    return total_bad


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    views = [1, 2, 3, 4]
    for a in sys.argv:
        if a.startswith('--views='):
            views = [int(x) for x in a.split('=')[1].split(',')]
    kind = 'bad'
    if '--book' in sys.argv:
        kind = sys.argv[sys.argv.index('--book') + 1]
        if kind in args:
            args.remove(kind)
    import demojd
    from layoutjd import SMALL
    book = demojd.make(small=SMALL)[0]
    if kind == 'bad':
        import tdatajd
        book = tdatajd.add_bad(book)
    if '--variant' in sys.argv:
        import tdatajd
        book = tdatajd.variant(book)
    if '--variant2' in sys.argv:
        import tdatajd
        book = tdatajd.variant2(book)
    n = run(args[0], args[1], book, views, '--reuse' in sys.argv)
    print('ALL OK' if n == 0 else f'{n} cells differ')
