"""extracthy_read.py — raw readers for the 9 files 泓溢鞋业 uploaded on 2026-11-12 (used by extracthy.py).

Every reader returns plain Python data (rows with their source row numbers); no business decisions are made here
except finding the blocks/columns of each sheet. Merged cells are filled (every cell of a merge has the top-left value)
through Sheet.v(); Sheet.raw() gives the cell itself. Only for that upload: the layouts are checked with assert.
Read-only: the files are opened, never written."""
import datetime as dt
import os
import re

import openpyxl
import xlrd

D = dt.date
EPOCH = dt.datetime(1899, 12, 30)

# canonical file names (matched by a distinctive part, so a re-download "(2)" still works)
FILES = {
    'export': '出口清单和工资表和柜运费明细',
    'expense': '各项费用明细',
    'adv': '应收供应商运费明细',
    'ap': '应付账款明细',
    'payreg': '供应商付款登记表',
    'tracker': '应付账款跟踪表',
    'boss1': '5月1日至5月15日货款明细',
    'boss2': '5月16日至5月31日货款明细',
    'req': '财务模板设置需求内容',
}


def find_files(folder):
    names = sorted(os.listdir(folder))
    out = {}
    for key, part in FILES.items():
        hits = [n for n in names if part in n and n.lower().endswith(('.xlsx', '.xls')) and not n.startswith('~$')]
        assert len(hits) == 1, (key, part, hits)
        out[key] = os.path.join(folder, hits[0])
    return out


# ---------------------------------------------------------------- value helpers
def txt(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    s = str(v).strip().replace(',', '')
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def to_date(v):
    """datetime/date -> date; Excel serial (40000..50000) -> date; else None."""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 40000 <= v <= 50000:
        return (EPOCH + dt.timedelta(days=int(v))).date()
    return None


def money(v):
    """Float noise removed (2885.9999999999995 -> 2886.0); a value that really has more decimals is kept."""
    if v is None:
        return None
    v = float(v)
    r = round(v, 2)
    return r if abs(v - r) < 1e-6 else v


def qty(v):
    if v is None:
        return None
    v = float(v)
    return int(round(v)) if abs(v - round(v)) < 1e-9 else v


# ---------------------------------------------------------------- sheet wrapper
class Sheet:
    """Cells (1-based) of one worksheet with merges; v() fills merges, raw() does not."""

    def __init__(self, title, cells, merges, formulas=None, comments=None, book=''):
        self.title = title
        self.book = book
        self.cells = cells
        self.f = formulas or {}
        self.comments = comments or {}
        self.mtl = {}
        self.mrange = {}
        for (r1, c1, r2, c2) in merges:
            self.mrange[(r1, c1)] = (r1, c1, r2, c2)
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    self.mtl[(r, c)] = (r1, c1)
        self.max_row = max((r for r, _ in cells), default=0)
        self.max_col = max((c for _, c in cells), default=0)

    def raw(self, r, c):
        return self.cells.get((r, c))

    def v(self, r, c):
        tl = self.mtl.get((r, c))
        return self.cells.get(tl if tl else (r, c))

    def t(self, r, c):
        return txt(self.v(r, c))

    def is_tl(self, r, c):
        """True when (r, c) is not inside a merge, or is the merge's top-left cell."""
        tl = self.mtl.get((r, c))
        return tl is None or tl == (r, c)

    def rows_of(self, r, c):
        """Rows covered by the merge that contains (r, c) (just r when not merged)."""
        tl = self.mtl.get((r, c))
        if not tl:
            return [r]
        r1, c1, r2, c2 = self.mrange[tl]
        return list(range(r1, r2 + 1))

    def formula(self, r, c):
        return self.f.get((r, c))


def col(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def load_xlsx(path, formulas=True):
    """{title: Sheet}. Uses the worksheet's own cell dict, so a sheet whose formatting reaches row 1,048,574
    (26总工资表) costs nothing."""
    wbv = openpyxl.load_workbook(path, data_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False) if formulas else None
    book = os.path.basename(path)
    out = {}
    for ws in wbv.worksheets:
        cells, comments = {}, {}
        for (r, c), cell in ws._cells.items():
            v = cell.value
            if isinstance(v, str) and not v.strip():
                v = None
            if v is not None:
                cells[(r, c)] = v
            if cell.comment is not None:
                comments[(r, c)] = cell.comment.text
        fx = {}
        if wbf is not None:
            for (r, c), cell in wbf[ws.title]._cells.items():
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    fx[(r, c)] = cell.value
        merges = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges]
        out[ws.title] = Sheet(ws.title, cells, merges, fx, comments, book)
    return out


def load_xls(path):
    wb = xlrd.open_workbook(path, formatting_info=True)
    book = os.path.basename(path)
    out = {}
    for sh in wb.sheets():
        cells = {}
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    continue
                v = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    v = xlrd.xldate.xldate_as_datetime(v, wb.datemode)
                elif isinstance(v, str) and not v.strip():
                    continue
                cells[(r + 1, c + 1)] = v
        merges = [(rlo + 1, clo + 1, rhi, chi) for rlo, rhi, clo, chi in sh.merged_cells]
        out[sh.name.strip()] = Sheet(sh.name.strip(), cells, merges, None, None, book)
    return out


# ================================================================ 1. export list workbook
EXPORT_SHEET = '2026年出口清单'


def read_export(sheets):
    """Goods lines of 2026年出口清单 (rows 5..合计), receipts (P/Q), the 差额 cell, the 10月16日柜 blocks."""
    s = sheets[EXPORT_SHEET]
    hdr = [s.t(4, c) for c in range(1, 18)]
    assert hdr[:13] == ['装柜日期', '报关单号', '出口合同  签订日期', '出口合同  协议号', '供应商   签订日期', '供应商    合同号',
                        '供应商     订单号', '货号', '产品名称', '规格型号', '数量（双）', '单价', '金额'], hdr
    assert hdr[13] == '备注' and hdr[15] == '收汇日期' and hdr[16] == '收汇金额', hdr
    total_row = next(r for r in range(5, s.max_row + 1) if s.t(r, 1) == '合计')
    lines = []
    blank = []
    for r in range(5, total_row):
        k = s.raw(r, 11)
        g, h = s.t(r, 7), s.t(r, 8)
        if k is None and not g and not h:
            if s.raw(r, 13) is not None or s.formula(r, 13):
                blank.append(r)
            continue
        dno = s.t(r, 4)   # A..D are merged over the declaration's rows, so every row gets its declaration
        assert dno and s.t(r, 2), r
        e, f = s.v(r, 5), s.t(r, 6)
        line = {
            'row': r,
            'load_date': to_date(s.v(r, 1)), 'decl_no': s.t(r, 2), 'contract_date': to_date(s.v(r, 3)),
            'contract_no': dno, 'sup_date': to_date(e), 'sup_contract': f,
            'order_raw': g, 'item_raw': txt(s.v(r, 8)), 'product': s.t(r, 9), 'spec': s.t(r, 10),
            'qty': num(s.v(r, 11)), 'price': num(s.v(r, 12)), 'amt': num(s.v(r, 13)),
            'note': s.t(r, 14), 'o_note': s.t(r, 15) if isinstance(s.v(r, 15), str) else '',
            'l_formula': s.formula(r, 12), 'm_formula': s.formula(r, 13),
            'e_raw': s.raw(r, 5), 'f_raw': s.raw(r, 6),
        }
        lines.append(line)
    # an empty 供应商合同号 after merge-fill inherits from the line above only when it is the same supplier
    # (the glued name in the order); 诗恬's line (r321) has none and keeps none
    def glued(order):
        m = re.match(r'^(\D{2,3})[A-Z]', order) or re.search(r'(\D{2,3})$', order)
        return m.group(1).strip() if m else ''
    last = {}
    for ln in lines:
        key = ln['contract_no']
        prev = last.get(key)
        if not ln['sup_contract'] and prev and glued(prev['order_raw']) == glued(ln['order_raw']):
            ln['sup_contract'] = prev['sup_contract']
            ln['sup_date'] = ln['sup_date'] or prev['sup_date']
            ln['sup_inherited'] = True
        last[key] = ln
    totals = {'qty': num(s.raw(total_row, 11)), 'amt': num(s.raw(total_row, 13)),
              'rec': num(s.raw(total_row, 17)), 'row': total_row,
              'K2': num(s.raw(2, 13)), 'M3': num(s.raw(3, 13)), 'Q2': num(s.raw(2, 17)), 'Q3': num(s.raw(3, 17))}
    # receipts: every top-left cell of column Q with an amount
    receipts = []
    for r in range(5, total_row):
        q = s.raw(r, 17)
        if isinstance(q, (int, float)) and s.is_tl(r, 17):
            rows = s.rows_of(r, 17)
            receipts.append({'row': r, 'rows': rows, 'date': to_date(s.v(r, 16)), 'amount': q,
                             'p_rows': s.rows_of(r, 16), 'merged': len(rows) > 1})
    # 差额 cells to the right of the receipts (R24 2137.8 / S24 差额)
    extras = []
    for (r, c), v in s.cells.items():
        if 5 <= r < total_row and c >= 18:
            extras.append({'row': r, 'col': c, 'value': v})
    # 10月16日柜 报关情况 / 实际情况 blocks below the total row
    blocks = {}
    r = total_row + 1
    while r <= s.max_row:
        a = s.t(r, 1)
        if '柜报关情况' in a or '柜实际情况' in a:
            kind = 'declared' if '报关情况' in a else 'actual'
            items = []
            r += 1
            while r <= s.max_row and s.t(r, 1) != '合计':
                if num(s.raw(r, 10)) is not None:
                    items.append({'row': r, 'load_date': to_date(s.v(r, 1)), 'decl_no': s.t(r, 2),
                                  'contract_no': s.t(r, 3), 'order_raw': s.t(r, 6), 'item_raw': txt(s.raw(r, 7)),
                                  'product': s.t(r, 8), 'spec': s.t(r, 9), 'qty': num(s.raw(r, 10)),
                                  'price': num(s.raw(r, 11)), 'amt': num(s.raw(r, 12)),
                                  'note': ' '.join(x for x in (s.t(r, 13), s.t(r, 14), s.t(r, 15)) if x)})
                r += 1
            blocks[kind] = {'title': a, 'items': items, 'total_qty': num(s.raw(r, 10)), 'total_amt': num(s.raw(r, 12)),
                            'total_row': r}
        r += 1
    # cached values of formula cells that the checks print
    return {'lines': lines, 'totals': totals, 'receipts': receipts, 'extras': extras, 'blocks': blocks,
            'blank_rows': blank, 'sheet': s}


# ================================================================ 1b. freight sheet (two versions)
def read_freight(s):
    """2026年柜运费明细 / 26运费明细: one item per amount cell of column D (a payment can have several containers,
    and one 序号 can hold two amounts, e.g. 2127 + 272.13 改单费)."""
    assert s.t(3, 1) == '序号' and s.t(3, 4) == '金额' and s.t(3, 6) == '柜号' and s.t(3, 9) == '装柜时间', s.title
    total_row = next(r for r in range(4, s.max_row + 1) if s.t(r, 1) == '总计')
    items, subtotals = [], []
    for r in range(4, total_row):
        a = s.t(r, 1)
        if a == '小计':
            subtotals.append({'row': r, 'value': num(s.raw(r, 5)), 'formula': s.formula(r, 5)})
            continue
        d = s.raw(r, 4)
        if not isinstance(d, (int, float)) or not s.is_tl(r, 4):
            continue
        rows = s.rows_of(r, 4)
        conts = []
        for rr in rows:
            f = s.v(rr, 6)
            i = s.v(rr, 9)
            jv = s.raw(rr, 10) if s.is_tl(rr, 10) else None
            conts.append({'row': rr, 'container': txt(f), 'load': to_date(i), 'load_text': txt(i) if to_date(i) is None else '',
                          'count': num(jv)})
        items.append({
            'row': r, 'rows': rows, 'seq': num(s.v(r, 1)), 'date': to_date(s.v(r, 2)), 'payee': s.t(r, 3),
            'amount': d, 'formula': s.formula(r, 4), 'tax_text': s.t(r, 7), 'tax_amt': num(s.v(r, 8)),
            'invoice': s.t(r, 11), 'note': s.t(r, 12), 'note2': s.t(r, 13), 'containers': conts,
        })
    return {'items': items, 'subtotals': subtotals, 'total': num(s.raw(total_row, 4)),
            'total_formula': s.formula(total_row, 4), 'count_total': num(s.raw(total_row, 10)), 'total_row': total_row}


def read_payroll_oct(s):
    """工资表 (October) in the export workbook."""
    assert s.t(2, 2) == '姓 名' and s.t(3, 10) == '应发工资' and s.t(2, 14) == '实发工资', s.title
    rows = []
    for r in range(4, s.max_row + 1):
        name = s.t(r, 2)
        if not name or name == '合计':
            continue
        rows.append({'row': r, 'name': name, 'position': s.t(r, 3), 'idno': s.t(r, 4), 'phone': s.t(r, 5),
                     'base': num(s.raw(r, 6)), 'due': num(s.raw(r, 7)), 'att': num(s.raw(r, 8)), 'other': num(s.raw(r, 9)),
                     'gross': num(s.raw(r, 10)), 'social': num(s.raw(r, 11)), 'iit': num(s.raw(r, 12)),
                     'other_ded': num(s.raw(r, 13)), 'net': num(s.raw(r, 14)), 'note': s.t(r, 16)})
    return {'title': s.t(1, 1), 'rows': rows}


# ================================================================ 2. expense workbook
def read_payroll(s):
    """26总工资表: monthly blocks of 8 columns (应勤 出勤 其他 应发 社保 个税 其他 实发) from I (3月) to BT (10月)."""
    assert s.t(2, 2) == '姓 名' and s.t(2, 4) == '入职时间' and s.t(2, 7) == '银行卡号' and s.t(2, 8) == '基本工资', s.title
    months = []
    for c in range(9, s.max_col + 1):
        m = re.fullmatch(r'(\d{1,2})月份', s.t(2, c)) if s.is_tl(2, c) else None
        if m:
            heads = [s.t(4, c + k) for k in range(7)] + [s.t(3, c + 7)]
            assert heads == ['应勤(天）', '出勤(天）', '其他', '应发工资', '社保', '个税', '其他', '实发工资'], (c, heads)
            months.append((int(m.group(1)), c))
    total_col = next(c for c in range(9, s.max_col + 1) if s.t(2, c) == '总计')
    note_col = next(c for c in range(9, s.max_col + 1) if s.t(2, c) == '备注')
    total_row = next(r for r in range(5, s.max_row + 1) if s.t(r, 1) == '合计')
    emps = []
    for r in range(5, total_row):
        name = s.t(r, 2)
        if not name:
            continue
        cells = {}
        for m, c in months:
            vals = [s.raw(r, c + k) for k in range(8)]
            cells[m] = {'due': num(vals[0]), 'att': num(vals[1]), 'other': num(vals[2]),
                        'gross_raw': vals[3], 'gross': num(vals[3]) if not isinstance(vals[3], str) else None,
                        'social': num(vals[4]), 'iit': num(vals[5]), 'other_ded': num(vals[6]), 'net': num(vals[7]),
                        'gross_formula': s.formula(r, c + 3), 'att_formula': s.formula(r, c + 1),
                        'comment_net': (s.comments.get((r, c + 7)) or '').strip(),
                        'comment_gross': (s.comments.get((r, c + 3)) or '').strip(),
                        'cols': (c, c + 7)}
        emps.append({'row': r, 'no': num(s.raw(r, 1)), 'name': name, 'position': s.t(r, 3), 'join': to_date(s.raw(r, 4)),
                     'idno': s.t(r, 5), 'phone': s.t(r, 6), 'bank': s.t(r, 7), 'base': num(s.raw(r, 8)),
                     'total_net': num(s.raw(r, total_col)), 'note': s.t(r, note_col), 'months': cells})
    totals = {}
    for m, c in months:
        totals[m] = {'gross': num(s.raw(total_row, c + 3)), 'net': num(s.raw(total_row, c + 7))}
    grand = None
    for c in range(1, 12):
        if isinstance(s.raw(total_row + 1, c), (int, float)):
            grand = s.raw(total_row + 1, c)
    return {'months': months, 'emps': emps, 'totals': totals, 'grand': grand, 'grand_bv': num(s.raw(total_row, total_col))}


def read_loans(s):
    assert s.t(2, 1) == '日期' and s.t(2, 2) == '对方户名' and s.t(2, 4) == '金额', s.title
    rows, total = [], None
    for r in range(3, s.max_row + 1):
        if s.t(r, 1) == '合计':
            total = num(s.raw(r, 4))
            continue
        a = num(s.raw(r, 4))
        if a is None:
            continue
        rows.append({'row': r, 'date': to_date(s.v(r, 1)), 'name': s.t(r, 2), 'bank': s.t(r, 3), 'amount': a,
                     'note': s.t(r, 5)})
    return {'rows': rows, 'total': total}


def read_taxes(s):
    assert s.t(2, 1) == '日期' and s.t(2, 2) == '税种' and s.t(2, 3) == '金额', s.title
    rows, total = [], None
    for r in range(3, s.max_row + 1):
        if s.t(r, 1) == '合计':
            total = num(s.raw(r, 3))
            continue
        a = num(s.raw(r, 3))
        if a is None:
            continue
        rows.append({'row': r, 'date': to_date(s.v(r, 1)), 'date_merged': not s.is_tl(r, 1), 'kind': s.t(r, 2),
                     'amount': a, 'note': s.t(r, 4)})
    return {'rows': rows, 'total': total}


def read_rent(s):
    assert s.t(3, 1) == '付款日期' and s.t(3, 2) == '摘要' and s.t(3, 3) == '收款账户' and s.t(3, 4) == '金额', s.title
    rows, total = [], None
    for r in range(4, s.max_row + 1):
        if s.t(r, 1) == '合计':
            total = num(s.raw(r, 4))
            continue
        a = num(s.raw(r, 4))
        if a is None:
            continue
        rows.append({'row': r, 'date': to_date(s.raw(r, 1)), 'date_raw': s.raw(r, 1), 'summary': s.t(r, 2),
                     'payee': s.t(r, 3), 'amount': a, 'note': s.t(r, 5)})
    return {'rows': rows, 'total': total, 'E2': num(s.raw(2, 5))}


# ================================================================ 3. advanced freight (.xls)
def read_adv(sheets):
    """Per supplier: shipments (出货日期, 方数, 单价, 本月运费), lump receipts (已收款, merged over a group of shipments),
    month totals and balances; plus the 应收运费汇总表."""
    out = {}
    for name, s in sheets.items():
        if name == '应收运费汇总表':
            continue
        blocks, ships, groups = [], [], []
        cur = None
        for r in range(1, s.max_row + 1):
            a = s.raw(r, 1)
            at = txt(a)
            m = re.match(r'泓溢(\d{4})年(\d{1,2})月份应收(.+?)运费明细', at)
            if m:
                assert m.group(3) == name, (name, at)
                cur = {'title_row': r, 'month': int(m.group(2)), 'opening': None, 'total': None}
                blocks.append(cur)
                continue
            if at == '出货日期':
                continue
            if s.t(r, 2) == '上月结欠':
                cur['opening'] = num(s.raw(r, 8))
                continue
            if at == '本月合计':
                cur['total'] = {'row': r, 'F': num(s.raw(r, 6)), 'G': num(s.raw(r, 7)), 'H': num(s.raw(r, 8))}
                continue
            d = to_date(a)
            cbm = num(s.raw(r, 3))
            if d is None or cbm is None:
                continue
            ships.append({'row': r, 'block_month': cur['month'], 'date': d, 'material': s.t(r, 2), 'cbm': cbm,
                          'unit': s.t(r, 4), 'rate': num(s.raw(r, 5)), 'amount': num(s.raw(r, 6)),
                          'note': s.t(r, 9)})
            g = s.raw(r, 7)
            if isinstance(g, (int, float)) and s.is_tl(r, 7):
                groups.append({'row': r, 'rows': s.rows_of(r, 7), 'amount': g, 'note': s.t(r, 9),
                               'balance': num(s.raw(r, 8))})
        out[name] = {'blocks': blocks, 'ships': ships, 'groups': groups}
    # summary sheet
    s = sheets['应收运费汇总表']
    summ = []
    month = None
    for r in range(1, s.max_row + 1):
        m = re.match(r'泓溢(\d{4})年(\d{1,2})月份应收运费汇总表', s.t(r, 1))
        if m:
            month = int(m.group(2))
            continue
        a = s.t(r, 1)
        if a in ('供应商', '') or a == '本月合计':
            continue
        summ.append({'row': r, 'month': month, 'supplier': a, 'open': num(s.raw(r, 2)), 'freight': num(s.raw(r, 3)),
                     'received': num(s.raw(r, 4)), 'close': num(s.raw(r, 5)), 'note': s.t(r, 6)})
    return {'suppliers': out, 'summary': summ}


# ================================================================ 4. AP detail
AP_SKIP = ('应付账款汇总表', '柜运费扣减情况', '模板')
AP_HEAD = ['装柜日期', '报关单号', '出口合同  签订日期', '出口合同  协议号', '供应商   签订日期', '供应商    合同号',
           '供应商     订单号', '货号', '产品名称', '规格型号', '数量（双）', '单价     （含税）', '本月货款', '本月还款', '退货',
           '折扣', '本月欠款', '已开票金额', '未开票金额', '备 注']


def read_ap(sheets):
    sup = {}
    for name, s in sheets.items():
        if name in AP_SKIP:
            continue
        blocks, goods, pays = [], [], []
        cur = None
        prev = None
        for r in range(1, s.max_row + 1):
            at = s.t(r, 1)
            m = re.match(r'泓溢(\d{4})年(\d{1,2})月份应付账款明细表', at)
            if m:
                cur = {'title_row': r, 'month': int(m.group(2)), 'total': None}
                blocks.append(cur)
                prev = None
                continue
            if at == '装柜日期':
                assert [re.sub(r'\s+', '', s.t(r, c)) for c in range(1, 21)] == [re.sub(r'\s+', '', h) for h in AP_HEAD], (name, r)
                continue
            if cur is None:
                continue
            if at == '本月合计':
                cur['total'] = {'row': r, **{k: num(s.raw(r, col(k))) for k in ('K', 'M', 'N', 'O', 'P', 'R')}}
                cur = None  # rows after the last block (丰足's side table) are ignored
                continue
            b = s.raw(r, 2)
            nval = num(s.raw(r, 14))
            if isinstance(b, str) and ('支付' in b or b.startswith('公账')) and nval:
                pays.append({'row': r, 'block_month': cur['month'], 'date': to_date(s.raw(r, 1)), 'date_raw': s.raw(r, 1),
                             'text': b.strip(), 'amount': nval, 'note': s.t(r, 20)})
                continue
            k = num(s.raw(r, 11))
            mval = num(s.raw(r, 13))
            if k is None or k == 0:
                if mval:
                    raise AssertionError('AP amount without quantity: %s r%d' % (name, r))
                continue
            extra = {}
            for c in range(21, s.max_col + 1):
                v = s.raw(r, c)
                if v is not None and s.is_tl(r, c):
                    extra[openpyxl.utils.get_column_letter(c)] = v
            g = {
                'sheet': name, 'row': r, 'block_month': cur['month'],
                'load_date': to_date(s.v(r, 1)), 'decl_no': s.t(r, 2), 'contract_date': to_date(s.v(r, 3)),
                'contract_no': s.t(r, 4), 'sup_date': to_date(s.v(r, 5)), 'sup_contract': s.t(r, 6),
                'order_raw': s.t(r, 7), 'item_raw': txt(s.v(r, 8)), 'product': s.t(r, 9), 'spec': s.t(r, 10),
                'qty': k, 'price': num(s.raw(r, 12)), 'amt': mval, 'ret': num(s.raw(r, 15)), 'disc': num(s.raw(r, 16)),
                'inv': num(s.raw(r, 18)) or 0, 'note': s.t(r, 20) if s.is_tl(r, 20) else '', 'note_merged': s.t(r, 20),
                'extra': extra, 'l_formula': s.formula(r, 12), 'm_formula': s.formula(r, 13),
            }
            if not g['decl_no'] and prev is not None:   # carry forward inside a block (no merge on that row)
                for key in ('load_date', 'decl_no', 'contract_date', 'contract_no', 'sup_date', 'sup_contract'):
                    if not g[key]:
                        g[key] = prev[key]
                g['carried'] = True
            goods.append(g)
            prev = g
        sup[name] = {'blocks': blocks, 'goods': goods, 'pays': pays}
    # summary sheet: the year table (rows 3..16) and monthly blocks
    s = sheets['应付账款汇总表']
    assert [s.t(2, c) for c in range(1, 10)] == ['供应商', '上年结欠', '本年货款', '本年还款', '折扣', '退货', '本年结欠货款',
                                                 '已开票金额', '未开票金额'], 'AP summary header'
    year = {}
    total = None
    for r in range(3, 20):
        a = s.t(r, 1)
        if a == '本月合计':
            total = {k: num(s.raw(r, c)) for k, c in (('goods', 3), ('paid', 4), ('due', 7), ('inv', 8), ('uninv', 9))}
            break
        if a:
            year[a] = {'row': r, 'goods': num(s.raw(r, 3)), 'paid': num(s.raw(r, 4)), 'due': num(s.raw(r, 7)),
                       'inv': num(s.raw(r, 8)), 'uninv': num(s.raw(r, 9)), 'formula_paid': s.formula(r, 4)}
    side = {}
    for r in range(3, 20):
        if s.t(r, 11) and s.t(r, 11) != '供应商':
            side[s.t(r, 11)] = {'row': r, 'goods': num(s.raw(r, 12)), 'paid': num(s.raw(r, 13)), 'due': num(s.raw(r, 14)),
                                'inv': num(s.raw(r, 15)), 'uninv': num(s.raw(r, 16)), 'uninv_formula': s.formula(r, 16)}
    notes = []
    for (r, c), v in s.cells.items():
        if c >= 11 and isinstance(v, str) and r > 19:
            notes.append({'row': r, 'col': c, 'text': v})
    monthly = []
    month = None
    for r in range(19, s.max_row + 1):
        m = re.match(r'泓溢(\d{4})年(\d{1,2})月份应付账款汇总表', s.t(r, 1))
        if m:
            month = int(m.group(2))
            continue
        a = s.t(r, 1)
        if month and a and a not in ('供应商', '本月合计'):
            monthly.append({'row': r, 'month': month, 'supplier': a, 'goods': num(s.raw(r, 3)), 'paid': num(s.raw(r, 4)),
                            'inv': num(s.raw(r, 8)), 'paid_formula': s.formula(r, 4), 'note': s.t(r, 11)})
    # 柜运费扣减情况 (merged B6:B12 and B2:B3 give the same text to several suppliers)
    f = sheets['柜运费扣减情况']
    freight = {}
    for r in range(2, f.max_row + 1):
        a = f.t(r, 1)
        if a:
            freight[a] = {'row': r, 'mode': f.t(r, 2), 'rate': f.t(r, 3), 'mode_merged': not f.is_tl(r, 2)}
    return {'suppliers': sup, 'year': year, 'total': total, 'side': side, 'monthly': monthly, 'freight': freight}


# ================================================================ 5. payment register
def read_payreg(sheets):
    out = {}
    for name, s in sheets.items():
        m = re.match(r'供应商：(.+)', s.t(2, 1))
        assert m and m.group(1) == name, (name, s.t(2, 1))
        assert [s.t(3, c) for c in range(1, 5)] == ['付款日期', '出货日期', '金额', '备注'], name
        rows, total = [], None
        for r in range(4, s.max_row + 1):
            if s.t(r, 1) == '合计':
                total = num(s.raw(r, 3))
                continue
            a = num(s.raw(r, 3))
            if a is None:
                continue
            rows.append({'row': r, 'date': to_date(s.raw(r, 1)), 'batch_raw': s.raw(r, 2), 'amount': a,
                         'note': s.t(r, 4)})
        out[name] = {'rows': rows, 'total': total}
    return out


# ================================================================ 6. tracker (read-only: its helper sheet is 9.5 MB)
def read_tracker(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    def rows(name, first, ncol):
        ws = wb[name]
        out = []
        for i, row in enumerate(ws.iter_rows(min_row=first, max_row=ws.max_row, max_col=ncol, values_only=True), first):
            if row[1] in (None, ''):
                continue
            out.append((i, row))
        return out

    inv = [{'row': i, 'date': to_date(r[0]), 'supplier': txt(r[1]), 'batch': txt(r[2]), 'amount': num(r[3]),
            'inv_no': txt(r[4]), 'note': txt(r[5])} for i, r in rows('开票录入', 4, 6)]
    pay = [{'row': i, 'date': to_date(r[0]), 'supplier': txt(r[1]), 'batch': txt(r[2]), 'amount': num(r[3]),
            'method': txt(r[4]), 'note': txt(r[5])} for i, r in rows('付款录入', 4, 6)]
    po = []
    ws = wb['采购订单录入']
    for i, r in enumerate(ws.iter_rows(min_row=5, max_row=2004, max_col=15, values_only=True), 5):
        if r[12] in (None, ''):
            continue
        po.append({'row': i, 'load_date': to_date(r[0]), 'decl_no': txt(r[2]), 'contract_no': txt(r[4]),
                   'supplier': txt(r[5]), 'order_raw': txt(r[8]), 'item_raw': txt(r[9]), 'qty': num(r[12]),
                   'price': num(r[13]), 'amt': num(r[14])})
    wb.close()
    return {'inv': inv, 'pay': pay, 'po': po}


# ================================================================ 7./8. boss payment lists (.xls)
def read_boss(sheets):
    """Summary sheet (per supplier: lines with 发票日期 / 实际付款日期) + each supplier's 对账单 deduction rows."""
    first = next(iter(sheets.values()))
    hdr = {}
    for c in range(1, first.max_col + 1):
        h = re.sub(r'\s+', '', first.t(3, c))
        if h:
            hdr[h] = c
    need = ('装柜日期', '到期时间', '供应商订单号', '货号', '数量（双）', '单价', '金额', '发票日期', '实际付款日期', '备注')
    assert all(k in hdr for k in need), hdr
    lines = []
    supplier = None
    for r in range(4, first.max_row + 1):
        a = first.t(r, 1)
        m = re.match(r'供应商：(.+)', a)
        if m:
            supplier = m.group(1).strip()
            continue
        if a == '合计' or supplier is None:
            continue
        q = num(first.raw(r, hdr['数量（双）']))
        if q is None:
            continue
        lines.append({'row': r, 'supplier': supplier, 'load_date': to_date(first.v(r, hdr['装柜日期'])),
                      'due': to_date(first.v(r, hdr['到期时间'])), 'order_raw': first.t(r, hdr['供应商订单号']),
                      'item_raw': first.t(r, hdr['货号']), 'qty': q, 'price': num(first.raw(r, hdr['单价'])),
                      'amt': num(first.raw(r, hdr['金额'])),
                      'inv_date': to_date(first.v(r, hdr['发票日期'])),
                      'inv_rows': first.rows_of(r, hdr['发票日期']),
                      'pay': first.v(r, hdr['实际付款日期']), 'note': first.t(r, hdr['备注'])})
    deds = []
    for name, s in list(sheets.items())[1:]:
        r0 = next((r for r in range(1, s.max_row + 1) if s.t(r, 1) == '应扣材料款项明细'), None)
        if r0 is None:
            continue
        for r in range(r0 + 2, s.max_row + 1):
            if s.t(r, 1) == '合计':
                break
            amt = num(s.raw(r, 9))
            item = s.t(r, 2)
            if not item or not amt:
                continue
            deds.append({'sheet': name, 'row': r, 'item': item, 'cbm': num(s.raw(r, 5)), 'unit': s.t(r, 7),
                         'rate': num(s.raw(r, 8)), 'amount': amt, 'note': s.t(r, 10)})
    return {'title': first.t(1, 1), 'lines': lines, 'deductions': deds, 'total': num(first.raw(2, hdr['发票日期'] + 1)),
            'sheet_title': first.title}
