"""Paste the system exports from the upload (《收银汇总表》《购销进货汇总表》《联营结算汇总表》) into the import sheets exactly as they
are (cell by cell, from A4), the way mom would paste them; the 购销进货 batch gets its 门店 on the 统计时间 row."""
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as CL
from layout79 import *

SAMPLE_STORE = '玫瑰园店'      # 购销进货 export has no store; the other uploaded exports are all 玫瑰园店


def paste(src_ws, dst_ws, row0):
    """copy every value of src (A1..) to dst starting at A{row0}; returns the next free row"""
    last = 0
    for row in src_ws.iter_rows():
        for c in row:
            if c.value is not None:
                dst_ws.cell(row0 + c.row - 1, c.column, c.value)
                last = max(last, c.row)
    return row0 + last


def fill_samples(wb, upload, open_date=None):
    src = load_workbook(upload)
    if open_date:
        wb[JC][f'B{SET["open"]}'] = open_date
    paste(src['收银汇总表'], wb[SK], R0)
    jh = wb[JH]
    nxt = paste(src['购销进货汇总表'], jh, R0)
    for r in range(R0, nxt):
        v = jh.cell(r, 2).value
        if isinstance(v, str) and v.startswith('统计时间'):
            jh[f'{JHc["store_in"]}{r}'] = SAMPLE_STORE
    paste(src['联营结算汇总表'], wb[LY], R0)
    return dict(sk_rows=src['收银汇总表'].max_row, jh_rows=src['购销进货汇总表'].max_row, ly_rows=src['联营结算汇总表'].max_row)


def sample_totals(upload):
    """the export's own 合计 lines (to compare with what the import picked up)"""
    src = load_workbook(upload)
    num = lambda v: float(str(v).replace(',', '')) if v not in (None, '') else 0.0
    sk = src['收银汇总表']
    hdr = {sk.cell(3, c).value: c for c in range(1, sk.max_column + 1)}
    tot_row = next(r for r in range(1, sk.max_row + 1) if sk.cell(r, 3).value == '合计')
    out = {'收银': {k: num(sk.cell(tot_row, hdr[k]).value) for k in hdr if k and k not in ('行号', '店号', '店名', '销售日期', '农历日期', '周几', '收银员签名')}}
    jh = src['购销进货汇总表']
    r = next(r for r in range(1, jh.max_row + 1) if str(jh.cell(r, 3).value or '').startswith('合计'))
    out['进货'] = {'单据金额': num(jh.cell(r, 6).value), '已付金额': num(jh.cell(r, 7).value), '未付金额': num(jh.cell(r, 8).value)}
    ly = src['联营结算汇总表']
    hdr = {ly.cell(3, c).value: c for c in range(1, ly.max_column + 1)}
    r = next(r for r in range(1, ly.max_row + 1) if ly.cell(r, 4).value == '合计:')
    out['联营'] = {k: num(ly.cell(r, hdr[k]).value) for k in ('扣点金额', '正常销售金额', '特价销售金额', '结算金额', '返还金额')}
    return out
