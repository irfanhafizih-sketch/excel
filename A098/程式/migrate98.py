"""A098 把她 2026-12-02 上传的《商品进销存明细表》搬进录入本（只适用那次上传，表头、行数有 assert）：
【商品进销明细】有 46 行（11 月 2 日～12 月 1 日的进、2 行出，都没有单价），【商品库存】是 43 个型号的清单（冰箱冷柜、彩电、洗衣机、空调四块）。
没有单价、11 月的销售也没记全，所以不搬成进货、销货：43 个型号进【商品资料】（型号、品名＝品类、品类、品牌、单位 台），
到 12 月 1 日为止门店、仓库各几台（照她【商品库存】的算法：进＋出，出是负数）填成期初数量，开账日期设 2026-12-02；
期初单价、参考进价、参考售价她没有，空着（商品资料有橙色「注意」，要她补）。加第二张「搬资料说明」。
usage（看整理结果）：python3 -I migrate98.py <她的商品进销存明细表.xlsx>"""
import datetime as dt
import sys
from collections import OrderedDict

NOTE = '搬资料说明'
OPEN = dt.datetime(2026, 12, 2)


def extract(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=False)
    ws = wb['商品进销明细']
    assert [ws.cell(1, c).value for c in (1, 2, 3, 4, 5, 6, 10, 14)] == ['序号', '日期', '品类', '品牌', '型号', '进', '出', '备注']
    assert [ws.cell(2, c).value for c in range(6, 14)] == ['数量/门店', '数量/仓库', '单价', '金额', '数量/门店', '数量/仓库', '单价', '金额']
    rows = []
    for r in range(3, ws.max_row + 1):
        model = ws.cell(r, 5).value
        if model is None:
            continue
        q = lambda c: ws.cell(r, c).value if isinstance(ws.cell(r, c).value, (int, float)) else 0
        rows.append(dict(row=r, date=ws.cell(r, 2).value, cat=str(ws.cell(r, 3).value).strip(), brand=str(ws.cell(r, 4).value).strip(),
                         model=str(model).strip(), in_s=q(6), in_w=q(7), out_s=q(10), out_w=q(11),
                         price_in=ws.cell(r, 8).value, price_out=ws.cell(r, 12).value, note=ws.cell(r, 14).value))
    assert len(rows) == 46, len(rows)
    assert all(isinstance(x['date'], dt.datetime) and x['date'] < OPEN for x in rows)
    assert all(x['price_in'] is None and x['price_out'] is None for x in rows)
    kc = wb['商品库存']
    order = []
    for c0 in (1, 8, 15, 22):                     # 四块：品类、品牌、型号
        for r in range(2, 19):
            m = kc.cell(r, c0 + 2).value
            if m is not None:
                order.append((str(kc.cell(r, c0).value).strip(), str(kc.cell(r, c0 + 1).value).strip(), str(m).strip()))
    assert len(order) == 43, len(order)
    prods = OrderedDict()
    for cat, brand, m in order:
        prods[m] = dict(code=m, cat=cat, brand=brand, q_s=0, q_w=0, n=0)
    for x in rows:
        p = prods.setdefault(x['model'], dict(code=x['model'], cat=x['cat'], brand=x['brand'], q_s=0, q_w=0, n=0))
        p['q_s'] += x['in_s'] + x['out_s']
        p['q_w'] += x['in_w'] + x['out_w']
        p['n'] += 1
    assert len(prods) == 43
    return dict(rows=rows, prods=list(prods.values()))


def apply(wb, X):
    from layout98 import SP, SPc, JC, SET, R0
    ws = wb[JC]
    ws[f'B{SET["open"]}'] = OPEN
    ws = wb[SP]
    for i, p in enumerate(X['prods']):
        r = R0 + i
        ws[f'{SPc["code"]}{r}'] = p['code']
        ws[f'{SPc["name"]}{r}'] = p['cat']
        ws[f'{SPc["cat"]}{r}'] = p['cat']
        ws[f'{SPc["brand"]}{r}'] = p['brand']
        ws[f'{SPc["unit"]}{r}'] = '台'
        if p['q_s']:
            ws[f'{SPc["q1"]}{r}'] = p['q_s']
        if p['q_w']:
            ws[f'{SPc["q2"]}{r}'] = p['q_w']
    note_sheet(wb, X)


def note_sheet(wb, X):
    from common import title, note, section, widths, head, plain, TAB_GREEN, F_PLAIN, A_WRAP
    ws = wb.create_sheet(NOTE, 1)
    ws.sheet_properties.tabColor = TAB_GREEN
    widths(ws, {'A': 6, 'B': 12, 'C': 10, 'D': 10, 'E': 26, 'F': 12, 'G': 12, 'H': 12, 'I': 12, 'J': 30})
    title(ws, '搬资料说明（2026-12-02 上传的《商品进销存明细表》）', 'J')
    qs = sum(p['q_s'] for p in X['prods'])
    qw = sum(p['q_w'] for p in X['prods'])
    note(ws, f'搬了 {len(X["prods"])} 个型号进【商品资料】，期初数量门店 {qs:g} 台、仓库 {qw:g} 台（她 12 月 1 日以前的进销明细算出来的，'
             '跟她【商品库存】的算法一样：进＋出，出是负数）；开账日期设 2026-12-02。她的表没有单价，11 月的销售也只记了 2 行，所以没有搬成'
             '进货、销货：期初单价、参考进价、参考售价都要补（商品资料的期初数量那几行有橙色「注意」）。', 'J', height=58)
    r = 4
    section(ws, r, '一、要她补的')
    r += 1
    todo = ['每个型号的期初单价（或参考进价：期初单价会自动带），不然这些期初的库存成本按 0 算，卖出去毛利会偏高。',
            '参考售价（销货登记的单价预设，可以每一笔改成实际成交价）。',
            '五个资金账户开账那天（2026-12-02 开始时）的余额：【基础资料】② 期初余额。',
            '批发客户、供应商（厂家、代理商）的名称和开账那天还欠的、预付的：【客户】【供应商】。',
            '店名、国补比例（现在 15%）和单件上限（现在 2,000 元）对不对：【基础资料】①。',
            '11 月的帐要不要补：要的话把开账日期改成 2026-11-01，期初数量改成 11 月 1 日的，11 月的进货、销货、收付款按新的表登。']
    for t in todo:
        ws.merge_cells(f'A{r}:J{r}')
        c = ws.cell(r, 1, f'· {t}')
        c.font, c.alignment = F_PLAIN, A_WRAP
        ws.row_dimensions[r].height = 30
        r += 1
    r += 1
    section(ws, r, '二、每个型号（照她【商品库存】的顺序）')
    r += 1
    for i, h in enumerate(['序号', '', '品类', '品牌', '型号', '门店（期初）', '仓库（期初）', '明细行数', '', '']):   # 品类、品牌、型号跟第三段同一栏
        if h:
            head(ws, r, i + 1, h)
    r += 1
    for i, p in enumerate(X['prods'], 1):
        for c, v in ((1, i), (3, p['cat']), (4, p['brand']), (5, p['code']), (6, p['q_s']), (7, p['q_w']), (8, p['n'])):
            plain(ws, r, c, v)
        r += 1
    r += 1
    section(ws, r, '三、她的进销明细（原样，没有单价）')
    r += 1
    for i, h in enumerate(['原表行', '日期', '品类', '品牌', '型号', '进·门店', '进·仓库', '出·门店', '出·仓库', '备注']):
        head(ws, r, i + 1, h)
    r += 1
    for x in X['rows']:
        vals = [x['row'], x['date'], x['cat'], x['brand'], x['model'], x['in_s'] or None, x['in_w'] or None, x['out_s'] or None,
                x['out_w'] or None, x['note']]
        for c, v in enumerate(vals, 1):
            cell = plain(ws, r, c, v)
            if c == 2:
                cell.number_format = 'yyyy-mm-dd'
        r += 1
    ws.freeze_panes = 'A4'


def fill(path):
    X = extract(path)

    def f(wb):
        apply(wb, X)
    return f, X


if __name__ == '__main__':
    X = extract(sys.argv[1])
    for p in X['prods']:
        print(p)
    print(len(X['prods']), 'products; store', sum(p['q_s'] for p in X['prods']), 'warehouse', sum(p['q_w'] for p in X['prods']))
