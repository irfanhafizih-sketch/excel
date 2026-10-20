"""Paste the uploaded system exports (A079/原版/系统导出样本…xlsx: 收银汇总 玫瑰园店 2025-03, 购销进货 2026-06, 联营结算 2026-06) into the
entry book, recalculate in LibreOffice and compare what the import picked up with the exports' own 合计 lines.
usage: samples79.py <上传的系统导出样本> <recalc.py> <输出资料夹>"""
import datetime
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout79 import *
from migrate79 import fill_samples, sample_totals
from build79 import recalc_merged
from rbase79 import HOME


def main(upload, recalc, outdir):
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, 'samples79_merged.xlsx')

    def fill_report(wb):
        wb[HOME]['B4'] = 2026
        wb[HOME]['D4'] = 6
    info = recalc_merged(path, recalc, lambda wb: fill_samples(wb, upload, datetime.date(2025, 3, 1)), fill_report)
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
    bs = wb['资产负债表']
    ck = [bs[f'{c}{r}'].value for r in range(30, 60) if bs[f'A{r}'].value and str(bs[f'A{r}'].value).startswith('核对') for c in 'CDEFGHIJ']
    chk('资产负债表 核对（2026-06 期末、年初）', sum(abs(x or 0) for x in ck), 0)
    print(f'==== {sum(res)}/{len(res)} ok')
    return all(res)


if __name__ == '__main__':
    sys.exit(0 if main(sys.argv[1], sys.argv[2], sys.argv[3]) else 1)
