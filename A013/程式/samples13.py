"""samples13.py <recalc.py> <输出资料夹>

Real-data check of the 厂商结算单: the client's 拉货统计表 rows of 2026-08 (5 orders, 20 吨), 金鼎's 8 月配方价 (the presets),
the one 杂项 line of 金鼎's 8 月应收款明细表 (贴标签杂工费 30), the two payments to 金鼎 in her 资金流水 (8/12 20,000, 8/18 30,000;
金鼎 lists them as 毅辰账户 50,000) and 金鼎's 上月欠款 −4,025.24 (we had prepaid) as the opening balance.
The 厂商结算单 made from the 订货台账 must give exactly 金鼎's own statement: 品名、数量、配方价、金额 line by line, 合计 49,901.98,
杂项 30, 应收合计 49,931.98, 余额 −4,093.26."""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout13 import *
import build13
from rbase13 import ROWS, CJ, KJ, HOME
import stmt13

D = dt.date
ORDERS = [  # 拉货统计表 2026-08: 计划生产日期, 客户, 商品名称, 数量, 单价, 实际拉货日期
    (D(2026, 8, 5), '镇远县成总', 'A50 雪花母牛50%浓缩料', 7, 4100, D(2026, 8, 12), '雪花母牛百分之50浓缩料'),
    (D(2026, 8, 15), '镇远县小陈总', 'A30 雪花母牛30%浓缩料', 2, 4150, D(2026, 8, 18), '30%雪花母牛浓缩料'),
    (D(2026, 8, 15), '镇远县小陈总', 'A50 雪花母牛50%浓缩料', 3, 4100, D(2026, 8, 18), '50%雪花母牛浓缩料'),
    (D(2026, 8, 18), '黔西赵总', 'A50 雪花母牛50%浓缩料', 6, 4100, D(2026, 8, 18), '50%雪花母牛浓缩料'),
    (D(2026, 8, 25), '小牛场', 'C30 肉牛育肥30%浓缩料', 2, 3850, D(2026, 8, 27), 'C30'),
]
JINDING_AUG = [  # 金鼎「牛商汇2026.8月份应收款明细表」: 品名, 数量, 配方价, 金额
    ('30%雪花牛浓前期', 2, 2914.75, 5829.50), ('50%雪花牛浓后期', 16, 2404.09, 38465.44), ('30%肉牛后期浓料', 2, 2803.52, 5607.04)]
JD = dict(total=49901.98, misc=30.0, due=49931.98, open=-4025.24, paid=50000.0, end=-4093.26)


def fill_entry(wb):
    j = wb[JC]
    j[f'B{SET["open"]}'] = D(2026, 8, 1)
    w = wb[DW]
    names = [w[f'{DWc["name"]}{r}'].value for r in range(R0, DW1 + 1)]
    free = names.index(None) + R0
    for n in ('镇远县成总', '镇远县小陈总', '小牛场'):
        w[f'{DWc["name"]}{free}'], w[f'{DWc["type"]}{free}'] = n, '客户'
        free += 1
    r_jd = names.index('金鼎') + R0
    w[f'{DWc["open_r"]}{r_jd}'] = 4025.24          # 上月欠款 −4,025.24 on 金鼎's statement = we had prepaid
    o = wb[DH]
    for i, (d, cus, prod, qty, price, pick, raw) in enumerate(ORDERS):
        r = R0 + i
        for k, v in (('date', d), ('cus', cus), ('prod', prod), ('qty', qty), ('price', price), ('pick', pick), ('note', f'原表：{raw}')):
            o[f'{DHc[k]}{r}'] = v
    x = wb[ZX]
    for k, v in (('date', D(2026, 8, 31)), ('mfr', '金鼎'), ('item', '贴标签杂工费'), ('amt', 30)):
        x[f'{ZXc[k]}{R0}'] = v
    z = wb[ZJ]
    for i, (d, amt) in enumerate(((D(2026, 8, 12), 20000), (D(2026, 8, 18), 30000))):
        for k, v in (('date', d), ('acct', '温邦毅'), ('cat', '付厂商货款'), ('unit', '金鼎'), ('memo', '生产厂商付款'), ('out', amt)):
            z[f'{ZJc[k]}{R0 + i}'] = v


def fill_report(wb):
    wb[HOME]['B4'], wb[HOME]['D4'] = 2026, 8
    wb[CJ]['B3'] = '金鼎'
    wb[KJ]['B3'] = '镇远县小陈总'


def main(recalc, outdir):
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, '_samples_aug.xlsx')
    info = build13.recalc_merged(path, recalc, fill_entry, fill_report)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
    wb = load_workbook(path, data_only=True)
    ws = wb[CJ]
    vc, pos = ROWS['cj_cols']['val'], ROWS['cj']
    ok = []

    def chk(label, got, want):
        good = isinstance(got, (int, float)) and abs(got - want) < 0.006 if isinstance(want, float) else got == want
        ok.append(good)
        print(f'  {"ok" if good else "XX"}  {label}: {got!r}' + ('' if good else f' (金鼎 {want!r})'))
    x = stmt13.CL0
    for name, qty, price, amt in JINDING_AUG:
        chk(f'品名 第{x - stmt13.CL0 + 1}行', ws[f'C{x}'].value, name)
        chk(f'  {name} 数量', ws[f'D{x}'].value, float(qty))
        chk(f'  {name} 配方价', ws[f'F{x}'].value, price)
        chk(f'  {name} 金额', ws[f'G{x}'].value, amt)
        x += 1
    chk('合计', ws[f'G{x}'].value, JD['total'])
    for k, key in (('杂项', '厂商杂项'), ('应收合计', '厂商应付'), ('上月欠款', '厂商期初'), ('本月汇款', '厂商付款'), ('应收余额', '厂商期末')):
        chk(k, ws[f'{vc}{pos[key]}'].value, JD[{'杂项': 'misc', '应收合计': 'due', '上月欠款': 'open', '本月汇款': 'paid', '应收余额': 'end'}[k]])
    k = wb[KJ]
    print('  客户结算单', k['A6'].value, '|', k['G6'].value, '| 本期货款', k['C8'].value, '| 期末未收', k['H8'].value, k['I8'].value)
    print(f'{sum(ok)}/{len(ok)} ok')
    return all(ok)


if __name__ == '__main__':
    sys.exit(0 if main(sys.argv[1], sys.argv[2]) else 1)
