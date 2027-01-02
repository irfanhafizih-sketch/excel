"""合并验算档的计算结果写回三本（她的档，只改公式格的值），再写报表本两个外部链接的快取。
usage: finish.py <三本的资料夹> <合并验算档>"""
import os, re, sys, time, warnings
warnings.simplefilter('ignore')
here = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [here]
from openpyxl import load_workbook
from xmlbook import Book
from extlink import write_cache
from layout115 import ENTRY_FILE, REPORT_FILE, ORDER_FILE, ENTRY_SHEETS, OB_START
from order115 import order_sheets
d, merged = sys.argv[1:3]
t0 = time.time()
src = load_workbook(merged, data_only=True, read_only=True)
OS = order_sheets(OB_START)


def values(name):
    ws = src[name]
    ws.reset_dimensions()
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None}


for f in (ORDER_FILE, ENTRY_FILE, REPORT_FILE):
    p = os.path.join(d, f)
    b = Book(p)
    tot = [0, 0]
    for n in b.part:
        if '<f' not in b.text(b.part[n]):
            continue
        a = b.inject(n, values(n))
        tot[0] += a[0]; tot[1] += a[1]
    b.save(p)
    print(f, '公式格', tot[0], '有值', tot[1], round(time.time() - t0), 's', flush=True)
rp = os.path.join(d, REPORT_FILE)
print('链接快取 [1]', write_cache(rp, os.path.join(d, ENTRY_FILE), ENTRY_SHEETS, 1), flush=True)
print('链接快取 [2]', write_cache(rp, os.path.join(d, ORDER_FILE), OS, 2), round(time.time() - t0), 's')
import zipfile
for f in (ORDER_FILE, ENTRY_FILE, REPORT_FILE):
    z = zipfile.ZipFile(os.path.join(d, f)); e = 0
    for n in z.namelist():
        if n.startswith('xl/worksheets/sheet'):
            e += len(re.findall(r'<c [^>]*t="e"', z.read(n).decode()))
    print(f, round(os.path.getsize(os.path.join(d, f)) / 1e6, 2), 'MB 错误值', e)
