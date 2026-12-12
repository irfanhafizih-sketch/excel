"""audit.py <合并验算档> <行业>: a demo's 首页 figures, the problem texts of every entry sheet, accounts with a negative month-end
balance (资金汇总), negative stock (进销存) and the 发票跟踪 totals. The tests compare the formulas with a model that takes the same demo
input, so a demo mistake both agree on (an account pointing to a company that is not there, a unit name that is an account) only
shows here. Use the merged copy make_set.sh leaves in the scratch folder ($SCR/<行业>_demo.xlsx) or a test's --clean copy."""
import sys, collections, warnings
warnings.filterwarnings('ignore')
from openpyxl import load_workbook
p, s = sys.argv[1], sys.argv[2]
wb = load_workbook(p, read_only=True, data_only=True)
ws = wb['首页']
v = {i: r for i, r in enumerate(ws.iter_rows(min_row=1, max_row=34, max_col=3, values_only=True), 1)}
fmt = lambda x: f'{x:,.2f}' if isinstance(x, (int, float)) else x
print(f'== {s} | {v[1][0]}')
print('   本月/本年:', '; '.join(f'{v[i][0]} {fmt(v[i][1])}/{fmt(v[i][2])}' for i in (8, 9, 10, 11, 12)))
print('   钱:', '; '.join(f'{v[i][0]} {fmt(v[i][1])}' for i in (17, 18, 19, 20)))
print('   月末:', '; '.join(f'{v[i][0]} {fmt(v[i][1])}' for i in range(24, 31) if v[i][0]), '| 核对', v[32][1])
skip = {'填写说明', '提示文字', '搬资料说明'}
for sn in wb.sheetnames:
    if sn in skip:
        continue
    w = wb[sn]
    rows = list(w.iter_rows(min_row=1, max_row=min(w.max_row or 0, 9000), values_only=True))
    cols = {j for r in rows[:4] for j, x in enumerate(r) if isinstance(x, str) and x in ('这一行的问题', '问题', '这一块的问题')}
    if not cols:
        continue
    cnt = collections.Counter()
    for r in rows[3:]:
        for j in cols:
            if j < len(r) and isinstance(r[j], str) and r[j].strip():
                cnt[r[j].strip()[:70]] += 1
    if cnt:
        print(f'   [{sn}]', '; '.join(f'{n}× {t}' for t, n in cnt.most_common(5)))
if '资金汇总' in wb.sheetnames:
    w = wb['资金汇总']
    neg = [(r[0], r[8]) for r in w.iter_rows(min_row=5, max_row=60, max_col=9, values_only=True)
           if r[0] and isinstance(r[8], (int, float)) and r[8] < -0.005]
    print('   negative month-end accounts:', neg or 'none')
if '进销存' in wb.sheetnames:
    w = wb['进销存']
    hdr = None
    negs = []
    for r in w.iter_rows(min_row=1, max_row=400, max_col=20, values_only=True):
        if hdr is None and r and any(isinstance(x, str) and '月末数量' in x for x in r):
            hdr = [x for x in r]
            k = next(i for i, x in enumerate(r) if isinstance(x, str) and '月末数量' in x)
            continue
        if hdr and r[0]:
            for kk, h in enumerate(hdr):
                if isinstance(h, str) and ('月末数量' in h or '（月末）' in h) and kk < len(r) and isinstance(r[kk], (int, float)) and r[kk] < -0.0005:
                    negs.append((r[0], h, r[kk]))
    print('   negative stock:', negs or 'none')
if '发票跟踪' in wb.sheetnames:
    w = wb['发票跟踪']
    tot = [(r[0], r[1], r[2], r[3], r[4]) for r in w.iter_rows(min_row=5, max_row=400, max_col=6, values_only=True) if r[0] == '合计']
    print('   发票跟踪 合计 (期初, 要, 已, 还没):', [tuple(fmt(x) for x in t[1:]) for t in tot])
