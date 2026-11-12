"""Paste the system exports from the uploads into the import sheets exactly as they are (cell by cell, from A4), the way mom would
paste them: 《收银汇总表》《购销进货汇总表》《联营结算汇总表》 (2026-10 upload; the 购销进货 batch gets its 门店 on the 统计时间 row) and
盘盈盘亏明细报表、商品损耗报表、商品领用报表、店间调拨、库存调整 (2026-11-12 upload, each pasted twice: the second paste must be left out)."""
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


# 2026-11-12 upload: export sheet -> entry sheet
EXPORTS2 = [('店间调拨', DB), ('盘盈盘亏明细报表', PY), ('商品损耗报表', BS), ('库存调整', KC), ('商品领用报表', LQ)]


def fill_samples2(wb, upload2, times=2):
    """paste each of the five exports `times` times, one under the other"""
    src = load_workbook(upload2)
    out = {}
    for name, sheet in EXPORTS2:
        r = R0
        for _ in range(times):
            r = paste(src[name], wb[sheet], r)
        out[sheet] = r - R0
    return out


def sample_totals2(upload2):
    """what the five exports hold (rows with a store and an amount; their own 合计 lines where they have one)"""
    src = load_workbook(upload2)
    num = lambda v: float(str(v).replace(',', '')) if v not in (None, '') else 0.0
    out = {}
    ws = src['盘盈盘亏明细报表']
    hdr = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    rows = [r for r in range(2, ws.max_row + 1) if str(ws.cell(r, hdr['行号']).value or '').strip().isdigit()]
    sub = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hdr['仓库名称']).value == '仓库小计:')
    out['盘盈盘亏'] = dict(rows=len(rows), amt=sum(num(ws.cell(r, hdr['成本价盈亏金额']).value) for r in rows),
                       subtotal=num(ws.cell(sub, hdr['成本价盈亏金额']).value), store=ws.cell(rows[0], hdr['仓库名称']).value)
    ws = src['商品损耗报表']
    hdr = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    rows = [r for r in range(2, ws.max_row + 1) if ws.cell(r, hdr['仓库名称']).value]
    tot = next(r for r in range(2, ws.max_row + 1) if not ws.cell(r, hdr['仓库名称']).value and ws.cell(r, hdr['金额']).value)
    out['商品损耗'] = dict(rows=len(rows), amt=sum(num(ws.cell(r, hdr['金额']).value) for r in rows), total=num(ws.cell(tot, hdr['金额']).value),
                       docs=len({ws.cell(r, hdr['单号']).value for r in rows}))
    ws = src['商品领用报表']
    hdr = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    rows = [r for r in range(2, ws.max_row + 1) if ws.cell(r, hdr['仓库名称']).value]
    tot = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hdr['单据编号']).value == '合计')
    out['商品领用'] = dict(rows=len(rows), amt=sum(num(ws.cell(r, hdr['实际金额']).value) for r in rows), total=num(ws.cell(tot, hdr['实际金额']).value))
    for name, key in (('店间调拨', '店间调拨'), ('库存调整', '库存调整')):
        ws = src[name]
        hdr = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
        rows = [r for r in range(2, ws.max_row + 1) if ws.cell(r, hdr['成本金额']).value not in (None, '')]
        out[key] = dict(rows=len(rows), amt=sum(num(ws.cell(r, hdr['成本金额']).value) for r in rows))
    return out
