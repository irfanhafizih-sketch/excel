"""Write a "book" (the business of a demo, a test or the 30 example orders) into the entry book of either version.

book = dict(settings, shops, brands, accounts, categories, units, opening,            master data (see presets_wd)
            orders=[dict(no, d, cust, shop, pp, pg, note, lines=[dict(d?, brand, amt, gb, cost, dd, note, items=[...])])],
            purchases=[dict(d, unit, brand, buy, ret, no, note, items=[...])],
            cash=[dict(d, acc, inc, exp, cat, no, unit, shop, brand, to, pm, sm, memo)],
            fees=[dict(d, cat, amt, unit, shop, brand, no, pm, sm, memo)],
            adjust=[dict(d, brand, shop, type, amt, why)],
            assets=[dict(no, name, cat, shop, d, orig, life, salv, pre, dd, price, note)],
            products=[(code, name, brand, cost)], stock=[dict(d, rows=[(code, brand, wh, qty, amt)])],    b only
            exports=dict(sheet -> list of batches (header, rows, inputs)))  b: written as they are (tests: other headers)
a: one 销售订单 row per order line (开账前已收 on the order's first line); b: the order and delivery lines become system exports
(one row per item: 商品编码, 数量…), 开账前已收、国补 without a line in the export go to 订单补充."""
from layout_wd import *

# the header names the demo exports use (all of them are in the example names of 导入字段对照)
DO_HEAD = ['订单号', '订单日期', '客户名称', '门店', '商品编码', '商品名称', '品牌', '数量', '单价', '成交金额', '国补金额', '状态']
DX_HEAD = ['出库日期', '出库单号', '订单号', '门店', '商品编码', '商品名称', '品牌', '数量', '销售金额', '成本金额', '单据类型']
DR_HEAD = ['入库日期', '入库单号', '供应商', '商品编码', '商品名称', '品牌', '数量', '金额', '单据类型']
DK_HEAD = ['统计日期', '仓库', '商品编码', '商品名称', '品牌', '库存数量', '库存金额']
DS_HEAD = ['商品编码', '商品名称', '品牌', '规格', '参考成本']


def master(book):
    return dict(settings=dict(book['settings']), shops=list(book['shops']), brands=list(book['brands']),
                accounts=list(book['accounts']), categories=list(book['categories']), units=list(book['units']),
                opening=list(book.get('opening', [])))


def _put(ws, t, r, row):
    for k, v in row.items():
        if v is None or v == '' or k not in t.c:
            continue
        ws[f'{t.c[k]}{r}'] = v


def items_of(line, brand_code):
    """the items of an order / purchase line (one item per line when the book has none)"""
    if line.get('items'):
        return line['items']
    code = brand_code(line['brand'])
    return [dict(code=code, name=line['brand'] + '家具', qty=1, amt=line.get('amt'), gb=line.get('gb') or 0, cost=line.get('cost'))]


def a_rows(book):
    """销售订单 rows of version a"""
    out = []
    for o in book.get('orders', []):
        for j, ln in enumerate(o['lines']):
            row = dict(d=ln.get('d', o['d']), no=o['no'], cust=o['cust'], shop=ln.get('shop', o['shop']), brand=ln['brand'],
                       amt=ln['amt'], gb=ln.get('gb') or None, dd=ln.get('dd'), note=ln.get('note') or (o.get('note') if j == 0 else None))
            if ln.get('cost') is not None:
                row['cost'] = ln['cost']
            if j == 0:
                row['pp'] = o.get('pp') or None
                row['pg'] = o.get('pg') or None
            out.append(row)
    return out


def b_exports(book):
    """the system exports of version b built from the same orders and purchases: (sheet, header, rows)"""
    bcode = book.get('brand_code') or (lambda b: 'P-' + b)
    do, dx, dr = [], [], []
    for o in book.get('orders', []):
        for ln in o['lines']:
            its = items_of(ln, bcode)
            d0 = ln.get('d', o['d'])
            shop = ln.get('shop', o['shop'])
            for it in its:
                qty = it.get('qty', 1)
                price = round(it['amt'] / qty, 2) if qty else it['amt']
                do.append([o['no'], d0, o['cust'], shop, it['code'], it.get('name', ''), ln['brand'], qty, price, it['amt'],
                           it.get('gb') or None, ln.get('st') or '已审核'])
            if ln.get('dd'):
                for it in its:
                    typ = '销售退货' if it['amt'] < 0 else '销售出库'
                    dx.append([ln['dd'], ln.get('dno') or f'CK-{o["no"]}', o['no'], shop, it['code'], it.get('name', ''), ln['brand'],
                               abs(it.get('qty', 1)), abs(it['amt']), abs(it['cost']) if it.get('cost') is not None else None, typ])
    for p in book.get('purchases', []):
        its = p.get('items') or []
        if not its:
            pc = bcode(p['brand']) if p.get('brand') else ''
            pn = p['brand'] + '家具' if p.get('brand') else ''
            if p.get('buy'):
                its.append(dict(code=pc, name=pn, qty=1, amt=p['buy']))
            if p.get('ret'):
                its.append(dict(code=pc, name=pn, qty=1, amt=-p['ret']))
        for it in its:
            typ = '采购退货' if it['amt'] < 0 else '采购入库'
            dr.append([p['d'], p.get('no') or '', p['unit'], it['code'], it.get('name', ''), p.get('brand'), abs(it.get('qty', 1)),
                       abs(it['amt']), typ])
    if book.get('monthly'):
        out = {DO: monthly(DO_HEAD, do, 1, 9, '销售订单明细表'), DX: monthly(DX_HEAD, dx, 0, 8, '销售出库明细表'),
               DR: monthly(DR_HEAD, dr, 0, 7, '采购入库明细表')}
    else:
        out = {DO: [(DO_HEAD, do, {})], DX: [(DX_HEAD, dx, {})], DR: [(DR_HEAD, dr, {})]}
    if book.get('products') is not None:
        out[DS] = [(DS_HEAD, [[c, n, b, '', cost] for c, n, b, cost in book['products']], {})]
    else:
        codes = {}
        for rows_, ci_, bi_ in ((do, 4, 6), (dx, 4, 6), (dr, 3, 5)):
            for row in rows_:
                if row[ci_]:
                    codes.setdefault(row[ci_], row[bi_] or '')
        out[DS] = [(DS_HEAD, [[c, b + '家具', b, '', None] for c, b in codes.items()], {})]
    stock = []
    for snap in book.get('stock', []):
        rows = [[snap['d'], wh, code, '', brand, qty, amt] for code, brand, wh, qty, amt in snap['rows']]
        if book.get('monthly'):
            tot = ['合计'] + [''] * 5 + [round(sum(r_[6] for r_ in rows), 2)]
            stock.append((DK_HEAD, rows + [tot], {}, [[f'库存余额表（{snap["d"].year}年{snap["d"].month}月{snap["d"].day}日）']]))
        else:
            stock.append((DK_HEAD, rows, {}))
    out[DK] = stock
    for s, batches in (book.get('exports') or {}).items():
        out[s] = batches
    for s, batches in (book.get('exports_extra') or {}).items():
        out[s] = list(out.get(s, [])) + list(batches)
    return out


def monthly(head, rows, dcol, acol, title):
    """one batch per month (the way the export is pasted month after month): a title row, the header, the rows, a 合计 row"""
    by = {}
    for row in rows:
        d = row[dcol]
        by.setdefault((d.year, d.month), []).append(row)
    out = []
    for (y, m), rs in sorted(by.items()):
        tot = ['合计'] + [''] * (acol - 1) + [round(sum(r_[acol] or 0 for r_ in rs), 2)]
        out.append((head, rs + [tot], {}, [[f'{title}（{y}年{m}月）']]))
    return out


def bc_rows(book):
    """订单补充 rows of version b: 开账前已收 / 开账前国补已到, and orders the export does not have (book order with export=False)"""
    out = []
    for o in book.get('orders', []):
        extra = o.get('bc') or {}
        if o.get('pp') or o.get('pg') or extra:
            row = dict(no=o['no'], pp=o.get('pp') or None, pg=o.get('pg') or None)
            row.update(extra)
            out.append(row)
    return out + list(book.get('bc_extra', []))


def write_paste(ws, s, batches, r0=R0):
    """batches = [(header, rows, inputs)] pasted one under the other from A4; inputs = {key: value} typed on the header row"""
    r = r0
    C = IMP_COL[s]
    for hb in batches:
        header, rows, inputs = hb[0], hb[1], hb[2] if len(hb) > 2 else {}
        pre = hb[3] if len(hb) > 3 else []          # rows pasted above the header (a title…)
        for prow in pre:
            for j, v in enumerate(prow):
                if v not in (None, ''):
                    ws.cell(r, 1 + j, v)
            r += 1
        for j, h in enumerate(header):
            ws.cell(r, 1 + j, h)
        for k, v in inputs.items():
            ws[f'{C[k]}{r}'] = v
        r += 1
        for row in rows:
            for j, v in enumerate(row):
                if v not in (None, ''):
                    ws.cell(r, 1 + j, v)
            r += 1
    assert r - r0 <= IMP[s]['cap'], (s, r - r0)
    return r


def fill(wb, book):
    """write the book's lists into the entry book wb (built with build_entry(master(book)))"""
    if A:
        for i, row in enumerate(a_rows(book) + list(book.get('xs_extra', []))):
            assert i < XS_T.n
            _put(wb[XS], XS_T, XS_T.r0 + i, row)
        for i, p in enumerate(book.get('purchases', [])):
            assert i < CG_T.n
            row = {k: p.get(k) for k in ('d', 'unit', 'brand', 'buy', 'ret', 'no', 'note')}
            _put(wb[CG], CG_T, CG_T.r0 + i, row)
    else:
        from ebase_wd import DZ_ROW
        for (s, k), name in (book.get('dz_actual') or {}).items():
            wb[DZ][f'E{DZ_ROW[(s, k)]}'] = name
        for s, batches in b_exports(book).items():
            write_paste(wb[s], s, batches)
        for i, row in enumerate(bc_rows(book)):
            _put(wb[BC], BC_T, BC_T.r0 + i, row)
    for key, s, t in (('cash', ZJ, ZJ_T), ('fees', FY, FY_T), ('adjust', KT, KT_T), ('assets', ZC, ZC_T)):
        for i, row in enumerate(book.get(key, [])):
            assert i < t.n, (s, i)
            _put(wb[s], t, t.r0 + i, row)


def fill_catalog(wb, book):
    """a: 商品价格 (the catalogue) and one example in 套餐算价"""
    for i, (code, name, brand, cost, price) in enumerate(book['catalog']):
        _put(wb[SPJ], SPJ_T, SPJ_T.r0 + i, dict(code=code, brand=brand, name=name, unit='件', cost=cost, price=price))
    ex = book.get('tc_example')
    if ex:
        ws = wb[TC]
        ws['C3'] = ex['no']
        for j, (code, qty) in enumerate(ex['items']):
            ws.cell(5 + j, 1, code)
            ws.cell(5 + j, 2, qty)
