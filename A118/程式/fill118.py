"""Write a book (a dict of lists) into the entry workbook built by entry118.build_entry (第二版): 基础资料 (settings, accounts,
repair-type map, cars, 客户来源对照, posts), 收支类别 (extra categories / lines), 往来单位, 员工, 期初余额, 资金流水, 应收应付登记,
汽修_结算单导入 (export rows pasted as is from A4, with 批次 / 计提成产值 / 绩效月份), 汽修_补录调整, 管理费计提, 工资表, 贷款台账,
销项发票, 进项发票 (电子税务局 rows pasted as is from A4, with 对应单位). Rows are dicts keyed like the layout specs; a key that is a
淡绿 default (calc column) overwrites the formula only when it is given.
sizes(book): the rows each trimmed sheet uses (build_entry(sizes) puts formulas on those rows + the reserve)."""
from layout118 import *


def _put(ws, r, cmap, row):
    for k, v in row.items():
        if v is None:
            continue
        ws[f'{cmap[k]}{r}'] = v


def sizes(book):
    return {ZJ: len(book.get('cash') or []), YS: len(book.get('ys') or []), JS: len(book.get('js') or []),
            BL: len(book.get('bl') or []), GF: len(book.get('gf') or []), GZ: len(book.get('gz') or []),
            XF: len(book.get('xf') or []), JF: len(book.get('jf') or [])}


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
                                    ('sources', SRCc, SRC0, SRC1, ('src', 'unit', 'note')),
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
                                 ('cash', ZJ, ZJc, ZJ1), ('ys', YS, YSc, YS1), ('bl', BL, BLc, BL1), ('gf', GF, GFc, GF1),
                                 ('gz', GZ, GZc, GZ1), ('loans', DK, DKc, DK1)):
        rows = book.get(key) or []
        assert R0 + len(rows) - 1 <= r1, (key, len(rows), r1)
        ws = wb[sheet]
        for i, row in enumerate(rows):
            _put(ws, R0 + i, cmap, row)
    rows = book.get('js') or []                           # 结算单：一行 = 导出的一行（A..Z），另外批次、计提成产值、绩效月份
    assert R0 + len(rows) - 1 <= JS1, ('js', len(rows))
    ws = wb[JS]
    for i, row in enumerate(rows):
        vals = row['v'] if isinstance(row, dict) else row
        for j, v in enumerate(vals):
            if v is not None:
                ws.cell(R0 + i, 1 + j, v)
        if isinstance(row, dict):
            for k in ('batch', 'base', 'pm'):
                if row.get(k) is not None:
                    ws[f'{JSi[k]}{R0 + i}'] = row[k]
    for key, sheet, r1 in (('xf', XF, XF1), ('jf', JF, JF1)):   # 发票：电子税务局导出的一行（A..AA），另外对应单位（手选）
        rows = book.get(key) or []
        assert R0 + len(rows) - 1 <= r1, (key, len(rows))
        ws = wb[sheet]
        for i, row in enumerate(rows):
            vals = row['v'] if isinstance(row, dict) else row
            for j, v in enumerate(vals):
                if v is not None:
                    ws.cell(R0 + i, 1 + j, v)
            if isinstance(row, dict) and row.get('pick'):
                ws[f'{FPc["pick"]}{R0 + i}'] = row['pick']
    return wb
