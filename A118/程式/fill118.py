"""Write a book (a dict of lists) into the entry workbook built by entry118.build_entry: 基础资料 (settings, accounts, repair-type
map, cars, warehouses, posts), 收支类别 (extra categories / lines), 往来单位, 员工, 期初余额, 资金流水, 应收应付登记, the three 汽修 exports
(rows pasted as is from A4), 汽修_补录调整, 维修单补充, 工资表, 贷款台账. Rows are dicts keyed like the layout specs; a key that is a
淡绿 default (calc column) overwrites the formula only when it is given."""
from layout118 import *


def _put(ws, r, cmap, row):
    for k, v in row.items():
        if v is None:
            continue
        ws[f'{cmap[k]}{r}'] = v


def fill(wb, book):
    jc = wb[JC]
    for k, v in book.get('settings', {}).items():
        jc[f'B{SET[k]}'] = v
    blocks = [('accounts', ACCc, ACC0, ACC1), ('cars', CARc, CAR0, CAR1)]
    for key, cmap, r0, r1 in blocks:
        rows = book.get(key)
        if rows is None:
            continue
        assert len(rows) <= r1 - r0 + 1, (key, len(rows))
        for i, row in enumerate(rows):
            _put(jc, r0 + i, cmap, row)
    for key, cmap, r0, r1, cols in (('repair_map', MAPc, MAP0, MAP1, ('sys', 'base', 'note')),
                                    ('warehouses', WHc, WH0, WH1, ('name', 'mode', 'note')),
                                    ('posts', POSTc, POST0, POST1, ('name', 'to', 'ext', 'note'))):
        rows = book.get(key)
        if rows is None:
            continue
        assert len(rows) <= r1 - r0 + 1, (key, len(rows))
        for r in range(r0, r1 + 1):                       # replace the preset list
            for c in cols:
                jc[f'{cmap[c]}{r}'] = None
        for i, row in enumerate(rows):
            _put(jc, r0 + i, cmap, row)
    lb = wb[LB]
    for key, cmap, r1 in (('categories', LBc, CAT1), ('lines', LNc, LN1)):
        rows = book.get(key)                               # (row number from R0, dict): change or add
        for i, row in (rows or []):
            assert R0 + i <= r1, key
            _put(lb, R0 + i, cmap, row)
    for key, sheet, cmap, r1 in (('parties', DW, DWc, DW1), ('employees', YG, YGc, YG1), ('opening', QC, QCc, QC1),
                                 ('cash', ZJ, ZJc, ZJ1), ('ys', YS, YSc, YS1), ('bl', BL, BLc, BL1), ('wb', WB, WBc, WB1),
                                 ('gz', GZ, GZc, GZ1), ('loans', DK, DKc, DK1)):
        rows = book.get(key) or []
        assert R0 + len(rows) - 1 <= r1, (key, len(rows), r1)
        ws = wb[sheet]
        for i, row in enumerate(rows):
            _put(ws, R0 + i, cmap, row)
    for key, sheet, r1 in (('xs', XS, XS1), ('cg', CG, CG1), ('ll', LL, LL1)):
        rows = book.get(key) or []
        assert R0 + len(rows) - 1 <= r1, (key, len(rows), r1)
        ws = wb[sheet]
        for i, row in enumerate(rows):
            vals, batch = (row, None) if not isinstance(row, dict) else (row['v'], row.get('batch'))
            for j, v in enumerate(vals):
                if v is not None:
                    ws.cell(R0 + i, 1 + j, v)
            if batch:
                ws[f'AA{R0 + i}'] = batch
    return wb
