"""Build the delivered A066 workbook of the third revision (三次修改) from the client's 10.24 upload: apply r66v3,
recalculate a copy in LibreOffice, check it, and write the computed values into the delivered file.
usage: build66v3.py <媽媽上傳的 A066.xlsx> <輸出.xlsx> <xlsx skill 的 recalc.py>
The recalculated copy stays next to the output as <輸出>_recalc.xlsx (every column visible; not for delivery)."""
import os
import sys
import time
import warnings

warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook

import r66v3
from build66 import run_recalc
from unhide import unhide
from inject import inject

# must hold for any data
CHECKS = [('资产负债表', 'B23', 0, '资产负债表 年初：资产−负债−权益'),
          ('资产负债表', 'C23', 0, '资产负债表 期末：资产−负债−权益'),
          ('数据校验', 'C4', 0, '数据校验 ✗ 合计'),
          ('利润表', 'B28', 0, '利润表 本期：逐笔加总−各行之和'),
          ('利润表', 'C28', 0, '利润表 本年：逐笔加总−各行之和'),
          ('资金报表', 'E89', '✓', '资金报表 ② 净增加＝① 期末−期初'),
          ('资金报表', 'L31', '内部转账一转一收', '资金报表 ① 互转转入＝转出'),
          ('账户明细', 'A7', '*✓', '账户明细 最后一笔余额＝期末余额')]
# what the client wrote in 三次修改.docx (and figures worked out from her 收支登记)
EXPECT = {('资金报表', '九江银行'): (7384565.67, 783318, 8445155.10),
          ('资金报表', '中国农业银行'): (361001.79, 0, 84709.75),
          ('资金报表', '张滨微信'): (700, 86200, 860),
          ('项目利润表', '德安养老中心'): 5549696.45,
          ('应收账款', '德安养老中心'): 1187119.96,
          ('应付账款', '四川久远'): (-42313, 110551.22, -7042.11)}


def find_row(ws, col, text, r0, r1):
    for r in range(r0, r1 + 1):
        v = ws[f'{col}{r}'].value
        if isinstance(v, str) and v.startswith(text):
            return r
    return None


def report(wb):
    ok = True
    z = wb['资金报表']
    for (sh, name), exp in EXPECT.items():
        ws = wb[sh]
        if sh == '资金报表':
            r = find_row(ws, 'A', name, 9, 28)
            got = tuple(round(ws[f'{c}{r}'].value or 0, 2) for c in 'EFH')
            extra = f'转入 {ws[f"G{r}"].value} 转出 {ws[f"I{r}"].value} 期末 {ws[f"J{r}"].value}'
        elif sh == '项目利润表':
            r = find_row(ws, 'B', name, 8, 67)
            got = round(ws[f'J{r}'].value, 2)
            extra = f'合同 {ws[f"F{r}"].value} 补充 {ws[f"G{r}"].value} 签证 {ws[f"H{r}"].value} 调整 {ws[f"I{r}"].value}'
        elif sh == '应收账款':
            r = find_row(ws, 'B', name, 7, 306)
            got = round(ws[f'F{r}'].value, 2)
            extra = f'应收总额 {ws[f"J{r}"].value}'
        else:
            r = find_row(ws, 'B', name, 19, 168)
            got = tuple(round(ws[f'{c}{r}'].value or 0, 2) for c in 'DFG') if r else None
            extra = f'本期应付 {ws[f"E{r}"].value} 累计已付 {ws[f"U{r}"].value}' if r else ''
        good = got == exp if isinstance(exp, tuple) else got is not None and abs(got - exp) < 0.005
        ok &= good
        print('  ', 'ok ' if good else 'BAD', sh, name, got, '应为', exp, '|', extra)
    return ok


def main(src, dst, recalc):
    t0 = time.time()
    log = lambda *a: print(f'[{time.time() - t0:6.1f}s]', *a, flush=True)
    wb = load_workbook(src)
    log('loaded')
    rep = r66v3.run_all(wb, log)
    log('swaps', rep['swaps'])
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False
    wb.save(dst)
    r66v3.restore_print_areas(dst)
    log('saved', dst)
    calc = os.path.splitext(dst)[0] + '_recalc.xlsx'
    unhide(dst, calc)
    info = run_recalc(calc, recalc)
    log('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
        info.get('error_summary') or info.get('raw') or '')
    wb = load_workbook(calc, data_only=True)
    ok = info.get('total_errors') == 0
    for sh, ref, want, what in CHECKS:
        v = wb[sh][ref].value
        if want == 0:
            good = abs(v or 0) < 0.005
        elif want.startswith('*'):
            good = isinstance(v, str) and want[1:] in v and '⚠' not in v
        else:
            good = isinstance(v, str) and v.startswith(want)
        ok &= good
        print('  ', 'ok ' if good else 'BAD', what, repr(v)[:120])
    ok &= report(wb)
    k = wb['_考']
    mo = [(k[f'D{r}'].value, k[f'C{r}'].value, k[f'BL{r}'].value) for r in r66v3.KAO_ROWS if k[f'BL{r}'].value]
    print('   欠薪抹零:', mo, '合计', round(sum(x[2] for x in mo), 2))
    print('   扣款合计（计提的）', round(sum((k[f'BH{r}'].value or 0) for r in r66v3.KAO_ROWS if k[f'AN{r}'].value == 1), 2))
    p = wb['利润表']
    print('   利润表 本年：营业外收入', p['C9'].value, '人工', p['C14'].value, '净利润', p['C24'].value)
    print('   截止', wb['_参数']['B3'].value, '首页', wb['首页']['H4'].value)
    stats = inject(dst, wb, wb.sheetnames)
    log('values written:', sum(n for n, _ in stats.values()), 'formula cells')
    print('ALL OK' if ok else 'CHECK FAILED')
    return ok


if __name__ == '__main__':
    sys.exit(0 if main(sys.argv[1], sys.argv[2], sys.argv[3]) else 1)
