"""Paste the uploaded system exports into the entry book, recalculate in LibreOffice and compare what the import picked up with the
exports' own 合计 lines: A079/原版/系统导出样本…xlsx (收银汇总 玫瑰园店 2025-03, 购销进货 2026-06, 联营结算 2026-06) and, when given,
A079/原版/2026-11-12_系统导出_…xlsx (盘盈盘亏、商品损耗、商品领用、店间调拨、库存调整, each pasted twice: the second paste is left out).
usage: samples79.py <上传的系统导出样本> <recalc.py> <输出资料夹> [<2026-11-12 的系统导出>]"""
import datetime
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout79 import *
from migrate79 import fill_samples, sample_totals, fill_samples2, sample_totals2
from build79 import recalc_merged
from rbase79 import HOME
import report79


def main(upload, recalc, outdir, upload2=None):
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, 'samples79_merged.xlsx')

    def fill_report(wb):
        wb[HOME]['B4'] = 2026
        wb[HOME]['D4'] = 10 if upload2 else 6

    def fill(wb):
        fill_samples(wb, upload, datetime.date(2025, 3, 1))
        if upload2:
            print('pasted (rows used, two pastes each):', fill_samples2(wb, upload2))
    info = recalc_merged(path, recalc, fill, fill_report)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    wb = load_workbook(path, data_only=True)
    want = sample_totals(upload)
    res = []

    def chk(label, got, exp):
        ok = abs((got or 0) - exp) < 0.011
        res.append(ok)
        print('ok  ' if ok else 'FAIL', label, round(got or 0, 2), '' if ok else f'(want {exp})')
    sk = wb[SK]
    use = [r for r in range(R0, SK1 + 1) if sk[f'{SKc["use"]}{r}'].value == 1]
    s = want['收银']
    chk(f'收银汇总 计入 {len(use)} 天 营业收入＝实际销售金额－抹零', sum(sk[f'{SK_AFTER["rev"]}{r}'].value for r in use), s['实际销售金额'] - s['抹零'])
    chk('收银汇总 付款方式合计差（每天都应为 0）', sum(abs(sk[f'{SK_AFTER["chk"]}{r}'].value or 0) for r in use), 0)
    jh = wb[JH]
    use = [r for r in range(R0, JH1 + 1) if jh[f'{JHc["use"]}{r}'].value == 1]
    chk(f'购销进货 计入 {len(use)} 个供应商小计 单据金额', sum(jh[f'{JHc["amt"]}{r}'].value for r in use), want['进货']['单据金额'])
    chk('购销进货 系统已付', sum(jh[f'{JHc["paid"]}{r}'].value for r in use), want['进货']['已付金额'])
    ly = wb[LY]
    use = [r for r in range(R0, LY1 + 1) if ly[f'{LYc["use"]}{r}'].value == 1]
    l = want['联营']
    chk(f'联营结算 计入 {len(use)} 行 销售额', sum(ly[f'{LYc["sales"]}{r}'].value for r in use), l['正常销售金额'] + l['特价销售金额'])
    chk('联营结算 扣点（结算金额）', sum(ly[f'{LYc["comm"]}{r}'].value for r in use), l['结算金额'])
    chk('联营结算 返还金额', sum(ly[f'{LYc["ret"]}{r}'].value for r in use), l['返还金额'])
    if upload2:
        w2 = sample_totals2(upload2)
        use = lambda ws, C, r1: [r for r in range(R0, r1 + 1) if ws[f'{C["use"]}{r}'].value == 1]

        def total(ws, C, r1, key='val'):
            rows = use(ws, C, r1)
            return len(rows), sum(ws[f'{C[key]}{r}'].value or 0 for r in rows)
        n, a = total(wb[PY], PYc, PY1)
        p_ = w2['盘盈盘亏']
        chk(f'盘盈盘亏 计入 {n} 行（导出 {p_["rows"]} 行，贴两次） 成本价盈亏金额＝仓库小计 {p_["subtotal"]}', a, p_['subtotal'])
        chk('盘盈盘亏 计入的行数＝导出的行数', n, p_['rows'])
        n, a = total(wb[BS], BSc, BS1)
        b_ = w2['商品损耗']
        chk(f'商品损耗 计入 {n} 行（{b_["docs"]} 张单，贴两次） 金额＝导出合计', a, b_['total'])
        chk('商品损耗 计入的行数＝导出的行数', n, b_['rows'])
        n, a = total(wb[LQ], LQc, LQ1)
        l_ = w2['商品领用']
        chk(f'商品领用 计入 {n} 行（贴两次） 实际金额＝导出各行加起来（导出的合计行是 {l_["total"]}，跟各行对不上）', a, l_['amt'])
        chk('商品领用 计入的行数＝导出的行数', n, l_['rows'])
        n, a = total(wb[DB], DBc, DB1)
        chk(f'店间调拨 计入 {n} 行（贴两次） 成本金额', a, w2['店间调拨']['amt'])
        n, a = total(wb[KC], KCc, KC1, 'delta')
        chk(f'库存调整 计入 {n} 行（贴两次） 库存增减（负库存补平＝增加）', a, w2['库存调整']['amt'])
        lr = wb['利润表']
        rows = report79.ROWS.get('lr', {})
        for key in ('loss', 'count', 'use'):
            if key in rows:
                print('   利润表 本年', key, [lr[f'{c}{rows[key]}'].value for c in report79.STY])
    bs = wb['资产负债表']
    ck = [bs[f'{c}{r}'].value for r in range(30, 60) if bs[f'A{r}'].value and str(bs[f'A{r}'].value).startswith('核对') for c in 'CDEFGHIJ']
    chk(f'资产负债表 核对（{"2026-10" if upload2 else "2026-06"} 期末、年初）', sum(abs(x or 0) for x in ck), 0)
    print(f'==== {sum(res)}/{len(res)} ok')
    return all(res)


if __name__ == '__main__':
    sys.exit(0 if main(sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4] if len(sys.argv) > 4 else None) else 1)
