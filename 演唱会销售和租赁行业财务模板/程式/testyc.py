"""Test: build the merged book (entry + report sheets, local refs) from a book, set the report selectors, recalc in LibreOffice and
compare the entry rows and every report cell with the independent model (tmodelyc + tviewyc).
usage: testyc.py <recalc.py> <暂存资料夹> [--book demo|bad] [--variant] [--views=1,2,3] [--reuse]
  --book demo: 示范的模拟资料; bad (default): 示范资料加上每一张表故意填错的行（tdatayc）。
  --variant: 换一组设置（公共按比例分摊、销售提成按毛利全额阶梯、租赁提成超额累进）。"""
import os
import pickle
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
import buildyc
import tmodelyc
import tviewyc
from rbaseyc import ROWS, HOME, YJ, ZJH, PZ

# (首页年, 月, 员工业绩选的员工, 期间, 资金汇总选的账户, 记账凭证号)
VIEWS = {1: (None, None, None, None, None, None),
         2: (2026, 12, '陈雪', '本年', '公司银行', '转-003'),
         3: (2026, 9, '王浩', None, '现金', '记-005')}


def fill_report_fn(view):
    year, month, emp, period, acc, vno = view

    def f(wb):
        h = wb[HOME]
        h['B4'] = year
        h['D4'] = month
        r = ROWS['yj_sel']
        wb[YJ][f'B{r}'] = emp
        wb[YJ][f'D{r}'] = period
        if acc:
            wb[ZJH][f'B{ROWS["zjh_list"] - 2}'] = acc
        wb[PZ]['B3'] = vno
    return f


def run(recalc, tmp, book, views, reuse=False):
    os.makedirs(tmp, exist_ok=True)
    m = tmodelyc.Model(book)
    total_bad = 0
    for vk in views:
        view = VIEWS[vk]
        path = os.path.join(tmp, f'test_v{vk}.xlsx')
        if not reuse or not os.path.exists(path):
            t0 = time.time()
            info = buildyc.recalc_merged(path, recalc, book, fill_report_fn(view))
            pickle.dump(dict(ROWS), open(path + '.rows', 'wb'))
            print(f'view {vk}: recalc {round(time.time() - t0)} s', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', flush=True)
        rows = pickle.load(open(path + '.rows', 'rb'))
        wb = load_workbook(path, data_only=True)
        v = tviewyc.View(m, view[0], view[1], view[2], view[3], view[4], view[5])
        E = tviewyc.expected(m, v, rows)
        E.update(tviewyc.expected_more(m, v, rows))
        E.update(tviewyc.expected_lists(m, v, rows))
        E.update(tviewyc.expected_entry(m, rows) if vk == views[0] else {})
        bad = tviewyc.compare(wb, E, f'view {vk}')
        total_bad += len(bad)
    return total_bad


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    views = [1, 2, 3]
    for a in sys.argv:
        if a.startswith('--views='):
            views = [int(x) for x in a.split('=')[1].split(',')]
    kind = 'bad'
    if '--book' in sys.argv:
        kind = sys.argv[sys.argv.index('--book') + 1]
        if kind in args:
            args.remove(kind)
    import demoyc
    book = demoyc.make()[0]
    if kind == 'bad':
        import tdatayc
        book = tdatayc.add_bad(book)
    if '--variant' in sys.argv:
        import tdatayc
        book = tdatayc.variant(book)
    n = run(args[0], args[1], book, views, '--reuse' in sys.argv)
    print('ALL OK' if n == 0 else f'{n} cells differ')
