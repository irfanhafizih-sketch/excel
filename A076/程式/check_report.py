import sys
from openpyxl import load_workbook
new = load_workbook(sys.argv[1], data_only=True)
orp = load_workbook(sys.argv[2], data_only=True)
def rowvals(ws, r, c0, c1):
    return [ws.cell(r, c).value for c in range(c0, c1 + 1)]
def rnd(v):
    return round(v, 2) if isinstance(v, float) else v
h = new['首页']
print('首页 B2:', h['B2'].value)
print('accounts:', [(h[f'A{r}'].value, h[f'B{r}'].value, h[f'C{r}'].value) for r in range(7, 12)], 'total', h['B31'].value)
print('metrics:', [(h[f'D{r}'].value, rnd(h[f'E{r}'].value)) for r in range(7, 19)])
print('orig metrics E7..E12:', [rnd(orp['首页'][f'E{r}'].value) for r in range(7, 13)])
print('alerts:')
for r in range(34, 53):
    if h[f'A{r}'].value:
        print('  ', r, h[f'A{r}'].value, '|', h[f'B{r}'].value, '|', rnd(h[f'C{r}'].value), '|', str(h[f'D{r}'].value)[:30])
print('orig alerts:', [(orp['首页'][f'A{r}'].value, orp['首页'][f'B{r}'].value, orp['首页'][f'C{r}'].value) for r in range(16, 25)])
dz = new['拼多多对账']
print('对账 B3/Q3:', dz['B3'].value, repr(dz['Q3'].value))
for r in list(range(6, 20)) + list(range(46, 56)):
    v = dz.cell(r, 11).value  # K = September
    if dz.cell(r, 1).value or r >= 46:
        print('  ', r, dz.cell(r, 1).value, dz.cell(r, 2).value, rnd(v), '| O:', rnd(dz.cell(r, 15).value))
print('  二 rows:', [rowvals(dz, r, 1, 13) for r in (59, 60, 89, 90)])
print('  三A count/rows:', dz['P93'].value, [rowvals(dz, r, 1, 11) for r in (95, 96, 101, 102)])
print('  三B counts:', dz['P196'].value, dz['Q196'].value, [rowvals(dz, r, 1, 10) for r in (198, 199, 200, 201, 202)])
print('  四:', rowvals(dz, 301, 1, 9), rowvals(dz, 304, 1, 11))
js = new['技术服务费核对']
print('技术服务费 C5..C11:', [rnd(js[f'C{r}'].value) for r in range(5, 12)], ' H5..H12:', [rnd(js[f'H{r}'].value) for r in range(5, 13)], ' J6:', js['J6'].value)
print('  stores:', [rowvals(js, r, 2, 9) for r in (16, 17, 46, 47)])
print('  三:', rowvals(js, 51, 1, 7), rowvals(js, 52, 1, 7))
print('  四 first/last:', [rowvals(js, r, 1, 12) for r in (104, 105, 143, 144)])
kc = new['库存']
print('库存 wh:', [rowvals(kc, r, 1, 11) for r in range(6, 12)])
print('库存 total row15:', [rnd(v) for v in rowvals(kc, 15, 3, 16)])
print('orig 库存 row5:', [rnd(v) for v in rowvals(orp['库存'], 5, 3, 12)])
print('库存 row16:', [rnd(v) for v in rowvals(kc, 16, 1, 16)], rowvals(kc, 14, 13, 16))
wl = new['往来']
print('往来 totals:', [rnd(v) for v in rowvals(wl, 5, 3, 10)], ' orig:', [rnd(v) for v in rowvals(orp['往来'], 5, 3, 10)])
print('往来 sample:', [rowvals(wl, r, 1, 12) for r in (6, 41, 42)])
lr = new['利润表']
for r in range(5, 24):
    if lr.cell(r, 1).value:
        print('  利润表', r, lr.cell(r, 1).value, [rnd(lr.cell(r, c).value) for c in (11, 12, 15)])
print('orig 利润表 K:', [rnd(orp['利润表'].cell(r, 11).value) for r in range(5, 21)])
print('利润表 store block B26/Q26:', lr['B26'].value, repr(lr['Q26'].value), [rnd(lr.cell(r, 11).value) for r in (28, 29, 31, 32, 33, 43)])
fd = new['分店铺利润']
print('分店铺 B3/D3/S3/T3:', fd['B3'].value, fd['D3'].value, fd['S3'].value, fd['T3'].value)
for r in (6, 7, 36, 37, 38, 39):
    print('  ', [rnd(v) for v in rowvals(fd, r, 1, 17)])
bz = new['保证金']
print('保证金 row6, 36:', rowvals(bz, 6, 1, 18), rowvals(bz, 36, 1, 18))
print('首页 H6..H9:', [h[f'H{r}'].value for r in range(6, 10)])
fy = new['费用统计']
print('费用 B3/P3:', fy['B3'].value, repr(fy['P3'].value), rowvals(fy, 55, 1, 14))
