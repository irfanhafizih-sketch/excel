"""Read her A091 workbook (杨虎台-到场数据(已更新至11月18日)新.xlsx, uploaded 2026-11-21) into plain Python data.
Only for that upload: sheet names, headers, row counts and totals are checked with asserts.
  arrivals   2026-10月份 (1318 trucks) + 2026-11月份 (455 trucks), one dict per truck (values as she typed them, cached values of
             her formulas: 到场日期 = TEXT(过毛时间), 结算数量 = 矿发净重, 结算金额 = 单价×数量)
  qjhn       the 433 records of 秦晋汇能 in the pivot cache of 入库!A49 (the sheet itself was deleted; the cache fields after
             结算单价 are shifted by one: 结算数量 holds the 类别 again, 结算金额 holds the 矿发净重)
  outs       出库 rows (one per source line of a 列次; the 出库合计 rows left out), with the block (列次) each one belongs to: her
             blocks are merged cells A (出库日期)、B (发运日期)、Q (备注＝到站列次); dates are numbers like 10.2 = 10月20日
  sales      销售管理 rows (one per 列次)
  sample     进销存汇总表 期初/期末 rows (her format sample, 所属日期 2026.11.18)
usage: python3 -I extract91.py <资料夹或档案> [--json out.json]"""
import collections
import datetime as dt
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

from openpyxl import load_workbook

SRC_NAME = '杨虎台-到场数据(已更新至11月18日)新.xlsx'
D = dt.date


def find(path):
    if os.path.isdir(path):
        p = os.path.join(path, SRC_NAME)
        assert os.path.exists(p), p
        return p
    return path


def num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(',', '')
        try:
            return float(s)
        except ValueError:
            return None
    return None


def ts(v):
    """过毛时间: text 'yyyy-mm-dd hh:mm:ss' (or a datetime) -> datetime"""
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, str) and re.match(r'\d{4}-\d\d-\d\d', v.strip()):
        s = v.strip()
        for f in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M', '%Y-%m-%d'):
            try:
                return dt.datetime.strptime(s, f)
            except ValueError:
                pass
    return None


def md_date(x, ref=None, nxt=None, year=2026):
    """her dates typed as numbers m.dd (10.2 = 10月20日 or 10月2日: Excel keeps 10.2 for both 10.2 and 10.20): pick the reading
    that is not before ref and (if given) not after nxt, the nearest one"""
    if x is None:
        return None
    s = f'{x:.2f}'
    m, rest = s.split('.')
    m = int(m)
    cands = []
    for d_ in {int(rest), int(rest.rstrip('0') or '0')}:
        try:
            cands.append(D(year, m, d_))
        except ValueError:
            pass
    if ref:
        ok = [c for c in cands if c >= ref]
        cands = ok or cands
    if nxt:
        ok = [c for c in cands if c <= nxt]
        cands = ok or cands
    target = ref or nxt
    cands.sort(key=lambda c: abs((c - target).days) if target else 0)
    return cands[0]


ARR_FIELDS = ['运单编号', '供应商', '收货方', '产品', '车牌号', '矿发净重', '站收净重', '亏/涨吨', '过毛时间', '到场日期', '硫', '发热量',
              '结算单价类别', '结算单价', '结算数量', '结算金额', '运费单价', '运输平台', '含税总运费', '备注', '装货地']


def read_arrivals(wbv, wbf, name, expect_n):
    ws, wf = wbv[name], wbf[name]
    rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row if ws.max_row < 5000 else 5000, max_col=20, values_only=True))
    frows = list(wf.iter_rows(min_row=1, max_row=len(rows), max_col=20, values_only=True))
    hdr = [h.strip() if isinstance(h, str) else h for h in rows[0]]
    H = {h: k for k, h in enumerate(hdr) if h}
    for f in ARR_FIELDS[:19]:
        assert f in H, (name, f, hdr)
    out = []
    for i, r in enumerate(rows[1:], 2):
        if not any(v is not None for v in r):
            continue
        d = {f: r[H[f]] if f in H else None for f in ARR_FIELDS}
        d['_sheet'] = name
        d['_row'] = i
        d['_f'] = {hdr[k]: v for k, v in enumerate(frows[i - 1]) if isinstance(v, str) and v.startswith('=')}
        d['time'] = ts(d['过毛时间'])
        assert d['time'] is not None, (name, i, d['过毛时间'])
        out.append(d)
    assert len(out) == expect_n, (name, len(out))
    return out


def read_cache(path, n):
    """pivot cache n of the workbook -> (field names, records)"""
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with zipfile.ZipFile(path) as z:
        d = ET.fromstring(z.read(f'xl/pivotCache/pivotCacheDefinition{n}.xml'))
        rec = ET.fromstring(z.read(f'xl/pivotCache/pivotCacheRecords{n}.xml'))
    fields = []
    for cf in d.find('m:cacheFields', ns):
        si = cf.find('m:sharedItems', ns)
        items = []
        if si is not None:
            for it in si:
                tag = it.tag.split('}')[1]
                items.append(None if tag == 'm' else it.get('v'))
        fields.append((cf.get('name'), items))
    recs = []
    for r in rec:
        row = []
        for k, v in enumerate(r):
            tag = v.tag.split('}')[1]
            if tag == 'x':
                row.append(fields[k][1][int(v.get('v'))])
            elif tag == 'm':
                row.append(None)
            else:
                row.append(v.get('v'))
        recs.append(row)
    return [f for f, _ in fields], recs


def read_qjhn(path):
    names, recs = read_cache(path, 3)
    assert names[:14] == ['运单编号', '供应商', '收货方', '产品', '车牌号', '矿发净重', '站收净重', '亏/涨吨', '过毛时间', '到场日期',
                          '硫', '发热量', '结算单价类别', '结算单价'], names
    out = []
    for r in recs:
        if not r[0]:
            continue
        d = dict(zip(names[:14], r[:14]))
        for k in ('矿发净重', '站收净重', '亏/涨吨', '硫', '发热量', '结算单价'):
            d[k] = num(d[k])
        d['time'] = ts(d['过毛时间'])
        d['结算数量'] = d['矿发净重']
        out.append(d)
    assert len(out) == 432, len(out)
    return out


def merged_lookup(ws):
    m = {}
    for rg in ws.merged_cells.ranges:
        v = ws.cell(rg.min_row, rg.min_col).value
        for r in range(rg.min_row, rg.max_row + 1):
            for c in range(rg.min_col, rg.max_col + 1):
                m[(r, c)] = (v, rg.min_row)
    return m


def read_outs(wb):
    ws = wb['出库']
    hdr = [ws.cell(3, c).value for c in range(1, 19)]
    assert hdr[:4] == ['出库日期（铺煤）', '发运日期', '供应商', '煤种'] and hdr[6] == '数量（吨）' and hdr[16] == '备注', hdr
    mg = merged_lookup(ws)

    def val(r, c):
        if (r, c) in mg:
            return mg[(r, c)]
        return ws.cell(r, c).value, r
    rows = []
    for r in range(4, 59):
        sup = ws.cell(r, 3).value
        if not sup:
            continue
        a, ar = val(r, 1)
        b, br = val(r, 2)
        q, qr = val(r, 17)
        g = ws.cell(r, 7).value
        qty = num(g)
        if qty is None and isinstance(g, str) and g.startswith('='):
            qty = sum(float(x) for x in re.findall(r'[\d.]+', g[1:]))
        rows.append(dict(_row=r, a=a, a_row=ar, b=b, q=q, q_row=qr, sup=sup.strip(), kind=ws.cell(r, 4).value, e=ws.cell(r, 5).value,
                         f=ws.cell(r, 6).value, qty=round(qty, 2), price=num(ws.cell(r, 8).value), frt=num(ws.cell(r, 10).value),
                         heat=num(ws.cell(r, 12).value), s=num(ws.cell(r, 13).value), n=ws.cell(r, 14).value))
    # blocks: consecutive rows with the same 出库日期 cell (merged range or same typed value) and the same 备注
    blocks = []
    for x in rows:
        key = (x['a_row'] if x['a'] is not None else None, x['q'])
        if blocks and (blocks[-1]['key'] == key or (x['a'] == blocks[-1]['a'] and x['q'] == blocks[-1]['q'] and x['q'] is not None)):
            blocks[-1]['rows'].append(x)
        else:
            blocks.append(dict(key=key, a=x['a'], b=x['b'], q=x['q'], rows=[x]))
    # dates: 出库日期 ascending, 发运日期 not before it
    prev = None
    for k, bl in enumerate(blocks):
        nxt_raw = next((blocks[j]['a'] for j in range(k + 1, len(blocks)) if blocks[j]['a'] is not None), None)
        nxt = md_date(nxt_raw, ref=prev) if nxt_raw is not None else None
        bl['out_date'] = md_date(bl['a'], ref=prev, nxt=nxt)
        prev = bl['out_date']
        bl['ship_date'] = md_date(bl['b'], ref=bl['out_date']) if bl['b'] is not None else None
        # the subtotal row right under the block: 销售合同单价 (R)
        last = bl['rows'][-1]['_row']
        rv = None
        for rr in range(last + 1, last + 2):
            if ws.cell(rr, 7).value is not None and ws.cell(rr, 3).value is None:
                rv = ws.cell(rr, 18).value
        bl['contract'] = num(rv) if num(rv) else None
        q = bl['q'] or ''
        q = q.replace('到站-', '').strip()
        q = q.replace('第5列', '第五列')
        bl['lie'] = q
    return rows, blocks


def read_sales(wb):
    ws = wb['销售管理']
    assert ws['A1'].value == '发运日期' and ws['C1'].value == '到站' and ws['G2'].value == '轨道衡', 'sales header'
    out = []
    prev = None
    for r in range(3, 30):
        c = ws.cell(r, 3).value
        if not c:
            continue
        a = ws.cell(r, 1).value
        d_ = md_date(a, ref=prev) if a is not None else None
        if d_:
            prev = d_
        out.append(dict(_row=r, ship_date=d_, station=ws.cell(r, 2).value, lie=c.strip(), cus=ws.cell(r, 4).value,
                        cars=num(ws.cell(r, 5).value), out_qty=num(ws.cell(r, 6).value), rail_w=num(ws.cell(r, 7).value),
                        ticket=num(ws.cell(r, 8).value), contract=num(ws.cell(r, 9).value), price=num(ws.cell(r, 10).value),
                        amount=num(ws.cell(r, 11).value), rail_fee=num(ws.cell(r, 12).value), unit_cost=num(ws.cell(r, 14).value),
                        note=ws.cell(r, 18).value))
    assert len(out) == 12, len(out)
    return out


def read_sample(wb):
    ws = wb['进销存汇总表']
    assert ws['A1'].value == '杨虎台站台进销存汇总表'
    out = {'期初': [], '期末': []}
    for sec, r0, r1 in (('期初', 4, 10), ('期末', 19, 22)):
        for r in range(r0, r1 + 1):
            b = ws.cell(r, 2).value
            if b:
                out[sec].append(dict(name=b.strip(), kind=ws.cell(r, 3).value, qty=num(ws.cell(r, 4).value),
                                     price=num(ws.cell(r, 5).value), amt=num(ws.cell(r, 6).value), frt=num(ws.cell(r, 7).value),
                                     frt_amt=num(ws.cell(r, 8).value), heat=num(ws.cell(r, 9).value), s=num(ws.cell(r, 10).value)))
    return out


def extract(path):
    path = find(path)
    wbv = load_workbook(path, data_only=True)
    wbf = load_workbook(path)
    assert wbv.sheetnames == ['进销存汇总表', '入库', '出库', '销售管理', '2026-11月份', '2026-10月份'], wbv.sheetnames
    oct_ = read_arrivals(wbv, wbf, '2026-10月份', 1318)
    nov = read_arrivals(wbv, wbf, '2026-11月份', 455)
    qj = read_qjhn(path)
    rows, blocks = read_outs(wbf)
    sales = read_sales(wbf)
    sample = read_sample(wbv)
    data = dict(arrivals=oct_ + nov, qjhn=qj, outs=rows, blocks=blocks, sales=sales, sample=sample)
    checks(data)
    return data


def checks(data):
    """the totals of her own pivots (入库 sheet) and sums"""
    def tot(rows, k):
        return round(sum(num(r[k]) or 0 for r in rows), 2)
    oct_ = [r for r in data['arrivals'] if r['_sheet'] == '2026-10月份']
    nov = [r for r in data['arrivals'] if r['_sheet'] == '2026-11月份']
    assert (tot(oct_, '矿发净重'), tot(oct_, '站收净重'), tot(oct_, '结算金额'), tot(oct_, '含税总运费')) == \
        (43406.32, 43406.15, 26205336.68, round(1219148.82 + 1418.34, 2)), (tot(oct_, '矿发净重'), tot(oct_, '站收净重'))
    # her pivot leaves out 2026-10月份 row 664 (景川宏兴煤矿): 含税总运费 typed as the text '1418.34'
    assert [r['_row'] for r in oct_ if isinstance(r['含税总运费'], str)] == [664]
    assert (tot(nov, '矿发净重'), tot(nov, '站收净重'), tot(nov, '结算金额'), tot(nov, '含税总运费')) == \
        (14884.58, 14877.1, 9731225.08, 417654.15)
    qj = data['qjhn']
    assert (tot(qj, '矿发净重'), tot(qj, '站收净重')) == (13977.62, 13975.8)
    # her pivot 秦晋汇能11月份进场汇总 (7,414,669.74) sums the 结算金额 field, which holds the 矿发净重 for the 106 trucks of
    # 11-10 … 11-13 (737 / 748.48: the columns of that sheet were shifted); priced by 矿发净重×结算单价 it is 9,925,667.99
    assert round(sum(r['矿发净重'] * r['结算单价'] for r in qj), 2) == 9925667.99
    assert round(sum(r['qty'] for r in data['outs']), 2) == 43968.58, round(sum(r['qty'] for r in data['outs']), 2)


def summary(data):
    def tot(rows, k):
        return round(sum(num(r[k]) or 0 for r in rows), 2)
    print('arrivals', len(data['arrivals']), 'qjhn', len(data['qjhn']), 'out rows', len(data['outs']), 'blocks', len(data['blocks']))
    for b in data['blocks']:
        print(' ', b['out_date'], b['ship_date'], b['lie'], b['contract'], [(x['sup'], x['qty']) for x in b['rows']])
    for s in data['sales']:
        print('  sale', s['ship_date'], s['lie'], s['cus'], s['out_qty'], s['rail_w'], s['ticket'], s['contract'], s['unit_cost'])


if __name__ == '__main__':
    data = extract(sys.argv[1])
    summary(data)
    if '--json' in sys.argv:
        out = sys.argv[sys.argv.index('--json') + 1]
        with open(out, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, default=str, indent=1)
