"""pairyc.py <输出资料夹> <xlsx skill 的 recalc.py> <合并验算档> [--demo]
产生交付的两本（正式版：只有预填的基础资料；--demo：示范版），再把合并验算的值（报表本打开时首页空着＝最后记账的那个月）
跟独立的模型（tmodelyc＋tviewyc）逐格比：录入本每一行、每张报表。合并验算档放暂存资料夹，不放进储存库。"""
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
import buildyc
import tmodelyc
import tviewyc
from rbaseyc import ROWS


def main(outdir, recalc, merged, demo):
    book = None
    if demo:
        import demoyc
        book = demoyc.make()[0]
    buildyc.main(outdir, recalc, book=book, demo=demo, merged_path=merged)
    m = tmodelyc.Model(book or {})
    v = tviewyc.View(m, None, None, None, None, None, None)
    rows = dict(ROWS)
    E = tviewyc.expected(m, v, rows)
    E.update(tviewyc.expected_more(m, v, rows))
    E.update(tviewyc.expected_lists(m, v, rows))
    E.update(tviewyc.expected_entry(m, rows))
    wb = load_workbook(merged, data_only=True)
    bad = tviewyc.compare(wb, E, '示范版' if demo else '正式版')
    print('ALL OK' if not bad else f'BAD {len(bad)}')
    return len(bad)


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    sys.exit(1 if main(args[0], args[1], args[2], '--demo' in sys.argv) else 0)
