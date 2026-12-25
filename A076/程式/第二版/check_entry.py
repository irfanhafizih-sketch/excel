import sys
from collections import Counter
from openpyxl import load_workbook
new = load_workbook(sys.argv[1], data_only=True, read_only=True)
oe = load_workbook(sys.argv[2], data_only=True, read_only=True)   # original entry (cached)
orp = load_workbook(sys.argv[3], data_only=True, read_only=True)  # original report (cached)
def col(ws, letter, r0, r1):
    from openpyxl.utils import column_index_from_string as ci
    c = ci(letter)
    return [row[0] for row in ws.iter_rows(min_row=r0, max_row=r1, min_col=c, max_col=c, values_only=True)]
jc = new['基础资料']
print('accounts:', list(zip(col(jc, 'A', 5, 9), col(jc, 'B', 5, 9), col(jc, 'D', 5, 9))))
print('orig D5:D8:', col(oe['基础资料'], 'D', 5, 8))
zj = new['资金台帐']
print('台帐 L4/M4/N4/O4/P4/Q4:', [zj[f'{c}4'].value for c in 'LMNOPQ'], ' orig K4:', oe['资金台帐']['K4'].value)
# weighted unit cost vs original 库存 H
orig_names = col(orp['库存'], 'A', 6, 305); orig_h = col(orp['库存'], 'H', 6, 305)
new_names = col(jc, 'P', 5, 304); new_ab = col(jc, 'AB', 5, 304)
om = {n: h for n, h in zip(orig_names, orig_h) if n}
bad = [(n, om.get(n), v) for n, v in zip(new_names, new_ab) if n and abs((om.get(n) or 0) - (v or 0)) > 1e-6]
print('unit cost mismatches:', len(bad), bad[:3])
xs = new['销售出库']
ym = col(xs, 'S', 4, 5003); cost = col(xs, 'W', 4, 5003); amt = col(xs, 'U', 4, 5003); chan = col(xs, 'P', 4, 5003); store = col(xs, 'O', 4, 5003); tip = col(xs, 'X', 4, 5003)
for m in (202609, 202610):
    print(m, 'COGS', round(sum(c for y, c in zip(ym, cost) if y == m), 6),
          'sales PDD', round(sum(a for y, a, ch in zip(ym, amt, chan) if y == m and ch == '拼多多'), 2),
          'sales 线下', round(sum(a for y, a, ch in zip(ym, amt, chan) if y == m and ch == '线下'), 2))
print('orig 利润表 K5,K6,K8,L8:', [orp['利润表'][a].value for a in ('K5', 'K6', 'K8', 'L5', 'L6', 'L8')])
print('销售 store counts:', Counter(s for s in store if s is not None), ' tips:', Counter(t for t in tip if t))
zw = new['粘贴_账务明细']
I = col(zw, 'I', 4, 480); A = col(zw, 'A', 4, 480)
print('账务 store (rows 474-480):', list(zip(range(474, 481), I[470:477], [str(a)[:12] if a else a for a in A[470:477]])))
W = col(zw, 'W', 4, 10003); T = col(zw, 'T', 4, 10003); Y = col(zw, 'Y', 4, 10003); M = col(zw, 'M', 4, 10003); AA = col(zw, 'AA', 4, 10003)
print('百亿 status:', Counter(w[:6] for w in W if w), ' 扣了还没返 amt:', round(sum(t for t, w in zip(T, W) if w == '扣了还没返'), 2), ' 实扣合计:', round(sum(t for t in T if isinstance(t, (int, float))), 2))
print('orig 技术服务费核对 H5..H12:', [orp['技术服务费核对'][f'H{r}'].value for r in range(5, 13)], 'C5..C11', [orp['技术服务费核对'][f'C{r}'].value for r in range(5, 12)])
print('batch status:', Counter(y for y in Y if y), ' amount 没有明细:', round(sum(m for m, y in zip(M, Y) if y and y.startswith('对账单里没有')), 2))
print('账务 tips:', Counter(a for a in AA if a))
print('账务 X last, Z last, S last, R last:', zw['X10003'].value, zw['Z10003'].value, zw['S10003'].value, zw['R10003'].value)
yx = new['粘贴_营销活动']
print('营销 N store:', col(yx, 'N', 4, 8), ' S:', col(yx, 'S', 4, 8), ' W:', col(yx, 'W', 4, 8), ' V:', col(yx, 'V', 4, 8))
fh = new['粘贴_服务费返还']
print('返还 N store:', Counter(col(fh, 'N', 4, 70)), ' Q:', Counter(col(fh, 'Q', 4, 70)), ' R:', Counter(col(fh, 'R', 4, 70)), ' W:', [w for w in col(fh, 'W', 4, 70) if w])
dp = new['店铺仓库']
print('店铺仓库:', [[dp[f'{c}{r}'].value for c in 'ABCDHIJK'] for r in (5, 6)], ' wh:', [[dp[f'{c}{r}'].value for c in 'MNO'] for r in (5, 6)])
print('基础资料 headers T4..W4:', [jc[f'{c}4'].value for c in 'TUVW'])
cg = new['采购入库']
print('采购 tips:', Counter(t for t in col(cg, 'W', 4, 3003) if t))
