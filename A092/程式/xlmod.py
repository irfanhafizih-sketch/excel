"""Structural edits on an openpyxl workbook that keep every reference right: insert / delete / reorder columns and
rows, move blocks of cells to another sheet, delete a sheet. Cell formulas, conditional formats, data validations,
defined names, merged cells, hyperlinks, column widths, row heights, freeze panes, print titles and auto filters
all go through one position map, the same way Excel itself adjusts them."""
import re
from copy import copy

from openpyxl.formula.tokenizer import Tokenizer, Token
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.dimensions import ColumnDimension, RowDimension
from openpyxl.worksheet.merge import MergedCellRange

_CELL = re.compile(r'^(\$?)([A-Z]{1,3})(\$?)(\d+)$')
_COL = re.compile(r'^(\$?)([A-Z]{1,3})$')
_ROW = re.compile(r'^(\$?)(\d+)$')
_PLAIN_SHEET = re.compile(r'^[A-Za-z_一-鿿][A-Za-z0-9_.一-鿿]*$')


class RefError(Exception):
    pass


def quote_sheet(name):
    if _PLAIN_SHEET.match(name) and not _CELL.match(name.upper()):
        return name
    return "'" + name.replace("'", "''") + "'"


def _split_sheet(text):
    """'Sheet x'!A1:B2 -> ('Sheet x', 'A1:B2', quoted_prefix_text); A1 -> (None, 'A1', None)"""
    if text.startswith("'"):
        i = 1
        while True:
            j = text.find("'", i)
            if j < 0:
                return None, text, None
            if j + 1 < len(text) and text[j + 1] == "'":
                i = j + 2
                continue
            break
        if j + 1 < len(text) and text[j + 1] == '!':
            return text[1:j].replace("''", "'"), text[j + 2:], text[:j + 2]
        return None, text, None
    k = text.find('!')
    if k > 0:
        return text[:k], text[k + 1:], text[:k + 1]
    return None, text, None


def _parse_part(p):
    m = _CELL.match(p)
    if m:
        return ('cell', m.group(1), CI(m.group(2)), m.group(3), int(m.group(4)))
    m = _COL.match(p)
    if m:
        return ('col', m.group(1), CI(m.group(2)), '', None)
    m = _ROW.match(p)
    if m:
        return ('row', '', None, m.group(1), int(m.group(2)))
    return None


def _fmt_part(kind, cabs, c, rabs, r):
    if kind == 'cell':
        return f'{cabs}{CL(c)}{rabs}{r}'
    if kind == 'col':
        return f'{cabs}{CL(c)}'
    return f'{rabs}{r}'


class Remap:
    """Position map. Subclasses implement cell(sheet, r, c) -> (sheet, r, c) or None, where r or c may be None for
    whole-column / whole-row references; rng() maps a rectangle and may shrink it (deletions)."""

    def cell(self, sheet, r, c):
        return sheet, r, c

    def rng(self, sheet, r1, c1, r2, c2):
        a = self.cell(sheet, r1, c1)
        b = self.cell(sheet, r2, c2)
        if a is None or b is None:
            return None
        if a[0] != b[0]:
            raise RefError(f'range {sheet}!{r1},{c1}:{r2},{c2} split across sheets')
        return a[0], a[1], a[2], b[1], b[2]

    def touches(self, sheet):
        return True

    def names(self):
        """sheet names this map can change (None = any)"""
        s = getattr(self, 'sheet', None) or getattr(self, 'old', None)
        if s is not None:
            return {s}
        return getattr(self, 'sheets', None)


def _may_touch(text, host, names):
    if names is None or host in names:
        return True
    return any(n in text for n in names)


class InsertCols(Remap):
    def __init__(self, sheet, at, n):
        self.sheet, self.at, self.n = sheet, at, n

    def touches(self, sheet):
        return sheet == self.sheet

    def cell(self, sheet, r, c):
        if sheet == self.sheet and c is not None and c >= self.at:
            c += self.n
        return sheet, r, c


class InsertRows(Remap):
    def __init__(self, sheet, at, n):
        self.sheet, self.at, self.n = sheet, at, n

    def touches(self, sheet):
        return sheet == self.sheet

    def cell(self, sheet, r, c):
        if sheet == self.sheet and r is not None and r >= self.at:
            r += self.n
        return sheet, r, c


class DeleteCols(Remap):
    def __init__(self, sheet, c1, c2):
        self.sheet, self.c1, self.c2 = sheet, c1, c2
        self.n = c2 - c1 + 1

    def touches(self, sheet):
        return sheet == self.sheet

    def _c(self, c):
        if c is None or c < self.c1:
            return c
        if c > self.c2:
            return c - self.n
        return 'gone'

    def cell(self, sheet, r, c):
        if sheet != self.sheet:
            return sheet, r, c
        c2 = self._c(c)
        return None if c2 == 'gone' else (sheet, r, c2)

    def rng(self, sheet, r1, c1, r2, c2):
        if sheet != self.sheet or c1 is None:
            return sheet, r1, c1, r2, c2
        a, b = self._c(c1), self._c(c2)
        if a == 'gone' and b == 'gone':
            return None
        if a == 'gone':
            a = self.c1
        if b == 'gone':
            b = self.c1 - 1
        if b < a:
            return None
        return sheet, r1, a, r2, b


class DeleteRows(Remap):
    def __init__(self, sheet, r1, r2):
        self.sheet, self.r1, self.r2 = sheet, r1, r2
        self.n = r2 - r1 + 1

    def touches(self, sheet):
        return sheet == self.sheet

    def _r(self, r):
        if r is None or r < self.r1:
            return r
        if r > self.r2:
            return r - self.n
        return 'gone'

    def cell(self, sheet, r, c):
        if sheet != self.sheet:
            return sheet, r, c
        r2 = self._r(r)
        return None if r2 == 'gone' else (sheet, r2, c)

    def rng(self, sheet, r1, c1, r2, c2):
        if sheet != self.sheet or r1 is None:
            return sheet, r1, c1, r2, c2
        a, b = self._r(r1), self._r(r2)
        if a == 'gone' and b == 'gone':
            return None
        if a == 'gone':
            a = self.r1
        if b == 'gone':
            b = self.r1 - 1
        if b < a:
            return None
        return sheet, a, c1, b, c2


class PermuteCols(Remap):
    """cmap: {old column index: new column index} for the columns that move (a permutation of a set of columns)."""

    def __init__(self, sheet, cmap):
        self.sheet, self.cmap = sheet, dict(cmap)
        assert sorted(self.cmap) == sorted(self.cmap.values()), 'not a permutation'

    def touches(self, sheet):
        return sheet == self.sheet

    def cell(self, sheet, r, c):
        if sheet == self.sheet and c in self.cmap:
            c = self.cmap[c]
        return sheet, r, c

    def rng(self, sheet, r1, c1, r2, c2):
        if sheet != self.sheet or c1 is None:
            return sheet, r1, c1, r2, c2
        cols = sorted(self.cmap.get(c, c) for c in range(c1, c2 + 1))
        if cols != list(range(cols[0], cols[0] + len(cols))):
            raise RefError(f'range {sheet}!{CL(c1)}{r1}:{CL(c2)}{r2} is not contiguous after reordering columns')
        return sheet, r1, cols[0], r2, cols[-1]


class MoveBlocks(Remap):
    """blocks: list of (src sheet, r1, c1, r2, c2, dst sheet, dr, dc). anchors: {src sheet: (dst sheet, r, c)} where
    references to cells of a moved sheet outside every block (titles, notes) are sent."""

    def __init__(self, blocks, anchors=None):
        self.blocks = blocks
        self.anchors = anchors or {}
        self.sheets = {b[0] for b in blocks}

    def touches(self, sheet):
        return sheet in self.sheets

    def _find(self, sheet, r, c):
        for b in self.blocks:
            s, r1, c1, r2, c2 = b[:5]
            if s == sheet and (r is None or r1 <= r <= r2) and (c is None or c1 <= c <= c2):
                return b
        return None

    def cell(self, sheet, r, c):
        if sheet not in self.sheets:
            return sheet, r, c
        b = self._find(sheet, r, c)
        if b is None:
            if sheet in self.anchors:
                return self.anchors[sheet]
            raise RefError(f'{sheet}!{r},{c} is outside every moved block')
        return b[5], None if r is None else r + b[6], None if c is None else c + b[7]

    def rng(self, sheet, r1, c1, r2, c2):
        if sheet not in self.sheets:
            return sheet, r1, c1, r2, c2
        b1, b2 = self._find(sheet, r1, c1), self._find(sheet, r2, c2)
        if b1 is not None and b1 is b2:
            return b1[5], None if r1 is None else r1 + b1[6], None if c1 is None else c1 + b1[7], \
                None if r2 is None else r2 + b1[6], None if c2 is None else c2 + b1[7]
        if b1 is None and b2 is None and sheet in self.anchors:
            a = self.anchors[sheet]
            return a[0], a[1], a[2], a[1], a[2]
        raise RefError(f'range {sheet}!{r1},{c1}:{r2},{c2} crosses moved blocks')


class SheetRename(Remap):
    def __init__(self, old, new):
        self.old, self.new = old, new

    def touches(self, sheet):
        return sheet == self.old

    def cell(self, sheet, r, c):
        return (self.new if sheet == self.old else sheet), r, c


def remap_ref(text, host, rm):
    """Rewrite one reference operand ('收支登记!$A$7:$A$20000', '$B8', 'A:A'...). host = sheet the formula lives in
    (None for defined names). Returns the new text (or '#REF!')."""
    sheet, body, prefix = _split_sheet(text)
    parts = body.split(':')
    if len(parts) > 2:
        return text
    pp = [_parse_part(p) for p in parts]
    if any(p is None for p in pp):
        return text                      # a defined name or something else
    if len(pp) == 1 and pp[0][0] != 'cell':
        return text
    s = sheet if sheet is not None else host
    if s is None or not rm.touches(s):
        return text
    if len(pp) == 1:
        k, ca, c, ra, r = pp[0]
        res = rm.cell(s, r, c)
        if res is None:
            return '#REF!'
        s2, r2, c2 = res
        new = _fmt_part(k, ca, c2, ra, r2)
    else:
        (k1, ca1, c1, ra1, r1), (k2, ca2, c2, ra2, r2) = pp
        if k1 != k2:
            return text
        res = rm.rng(s, r1, c1, r2, c2)
        if res is None:
            return '#REF!'
        s2, nr1, nc1, nr2, nc2 = res
        new = _fmt_part(k1, ca1, nc1, ra1, nr1) + ':' + _fmt_part(k2, ca2, nc2, ra2, nr2)
    if sheet is None and s2 == host:
        return new
    if sheet is not None and s2 == sheet:
        return prefix + new
    return quote_sheet(s2) + '!' + new


def remap_formula(f, host, rm, eq=True):
    """f: formula text (with '=' when eq=True). Returns the rewritten formula."""
    text = f if eq else '=' + f
    if not isinstance(text, str) or not text.startswith('='):
        return f
    try:
        tok = Tokenizer(text)
    except Exception as e:
        raise RefError(f'cannot parse {text[:80]}: {e}')
    changed = False
    for t in tok.items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            nv = remap_ref(t.value, host, rm)
            if nv != t.value:
                t.value = nv
                changed = True
    if not changed:
        return f
    out = '=' + ''.join(t.value for t in tok.items)
    return out if eq else out[1:]


def _map_range_str(ws_title, rs, rm):
    """'A1:B5' on sheet ws_title -> new 'A1:B5' (same sheet expected) or None."""
    cr = CellRange(rs)
    res = rm.rng(ws_title, cr.min_row, cr.min_col, cr.max_row, cr.max_col)
    if res is None:
        return None
    s2, r1, c1, r2, c2 = res
    if s2 != ws_title:
        raise RefError(f'{ws_title}!{rs} would move to another sheet')
    return CellRange(min_row=r1, min_col=c1, max_row=r2, max_col=c2).coord


def _map_multi(ws_title, mcr, rm):
    out = []
    for cr in mcr.ranges:
        m = _map_range_str(ws_title, cr.coord, rm)
        if m:
            out.append(m)
    return ' '.join(out)


def remap_all_formulas(wb, rm):
    """Rewrite formulas everywhere (cells, CF, DV, defined names, hyperlink targets) for a position map; does not
    move anything."""
    names = rm.names()
    for ws in wb.worksheets:
        host = ws.title
        for c in list(ws._cells.values()):
            v = c._value
            if c.data_type == 'f' and isinstance(v, str) and _may_touch(v, host, names):
                c._value = remap_formula(v, host, rm)
            hl = c.hyperlink
            if hl is not None and hl.location:
                hl.location = _remap_location(hl.location, rm)
        for dv in ws.data_validations.dataValidation:
            for attr in ('formula1', 'formula2'):
                v = getattr(dv, attr)
                if v:
                    setattr(dv, attr, remap_formula(v, host, rm, eq=False))
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                if rule.formula:
                    rule.formula = [remap_formula(x, host, rm, eq=False) for x in rule.formula]
    for name, dn in list(wb.defined_names.items()):
        if dn.attr_text:
            dn.attr_text = remap_formula(dn.attr_text, None, rm, eq=False)
    for ws in wb.worksheets:
        for name, dn in list(ws.defined_names.items()):
            if dn.attr_text:
                dn.attr_text = remap_formula(dn.attr_text, ws.title, rm, eq=False)


def _remap_location(loc, rm):
    sheet, body, prefix = _split_sheet(loc)
    if sheet is None:
        return loc
    p = _parse_part(body)
    if p is None or p[0] != 'cell':
        return loc
    if not rm.touches(sheet):
        return loc
    res = rm.cell(sheet, p[4], p[2])
    if res is None:
        return loc
    s2, r2, c2 = res
    return quote_sheet(s2) + '!' + _fmt_part('cell', p[1], c2, p[3], r2)


def _move_cells_in_sheet(ws, cellmap):
    """cellmap(r, c) -> (r, c) or None (delete). Moves Cell objects (values, styles, hyperlinks, comments)."""
    old = ws._cells
    new = {}
    for (r, c), cell in old.items():
        t = cellmap(r, c)
        if t is None:
            continue
        nr, nc = t
        if (nr, nc) in new:
            raise RefError(f'{ws.title}: two cells land on {CL(nc)}{nr}')
        cell.row, cell.column = nr, nc
        if getattr(cell, '_hyperlink', None) is not None:
            cell._hyperlink.ref = cell.coordinate
        new[(nr, nc)] = cell
    ws._cells = new


def _rebuild_sheet_layout(ws, rm):
    """merged cells, CF / DV ranges, column widths, row heights, freeze panes, filters, print titles for a sheet whose
    cells are being moved within itself."""
    t = ws.title
    merged = []
    for mr in list(ws.merged_cells.ranges):
        m = _map_range_str(t, mr.coord, rm)
        if m:
            merged.append(m)
    ws.merged_cells = MultiCellRange()
    for m in merged:
        ws.merged_cells.add(MergedCellRange(ws, m))
    # conditional formats: rebuild with mapped ranges, same rule objects in the same order
    old = ws.conditional_formatting
    newcf = ConditionalFormattingList()
    for cf in old:
        sq = _map_multi(t, cf.sqref, rm)
        if sq:
            for rule in cf.rules:
                newcf.add(sq, rule)
    ws.conditional_formatting = newcf
    keep = []
    for dv in ws.data_validations.dataValidation:
        sq = _map_multi(t, dv.sqref, rm)
        if sq:
            dv.sqref = MultiCellRange(sq)
            keep.append(dv)
    ws.data_validations.dataValidation = keep
    if ws.freeze_panes:
        res = rm.cell(t, *_rc(ws.freeze_panes))
        if res:
            ws.freeze_panes = f'{CL(res[2])}{res[1]}'
    if ws.auto_filter.ref:
        ws.auto_filter.ref = _map_range_str(t, ws.auto_filter.ref, rm)
    if ws.print_title_rows:
        a, b = ws.print_title_rows.split(':')
        ra = rm.cell(t, int(a.replace('$', '')), None)[1]
        rb = rm.cell(t, int(b.replace('$', '')), None)[1]
        ws.print_title_rows = f'{ra}:{rb}'
    if ws.print_title_cols:
        a, b = ws.print_title_cols.split(':')
        ca = rm.cell(t, None, CI(a.replace('$', '')))[2]
        cb = rm.cell(t, None, CI(b.replace('$', '')))[2]
        ws.print_title_cols = f'{CL(ca)}:{CL(cb)}'
    if ws.print_area:
        areas = []
        for a in ws.print_area if isinstance(ws.print_area, list) else [ws.print_area]:
            s, body, _ = _split_sheet(a)
            m = _map_range_str(t, body.replace('$', ''), rm)
            if m:
                areas.append(m)
        ws.print_area = areas if areas else None


def _rc(coord):
    m = re.match(r'\$?([A-Z]+)\$?(\d+)', coord)
    return int(m.group(2)), CI(m.group(1))


def _col_props(ws):
    """per column index -> ColumnDimension copy (min=max=col)"""
    out = {}
    for key, cd in list(ws.column_dimensions.items()):
        lo, hi = (cd.min or CI(key)), (cd.max or CI(key))
        for c in range(lo, hi + 1):
            out[c] = cd
    return out


def _set_cols(ws, props):
    ws.column_dimensions.clear()
    for c in sorted(props):
        src = props[c]
        cd = ColumnDimension(ws, index=CL(c), width=src.width, bestFit=src.bestFit, hidden=src.hidden,
                             outlineLevel=src.outlineLevel, collapsed=src.collapsed, customWidth=src.customWidth)
        cd._style = copy(src._style)
        cd.min = cd.max = c
        ws.column_dimensions[CL(c)] = cd


def _shift_cols_dims(ws, colmap):
    props = _col_props(ws)
    new = {}
    for c, cd in props.items():
        nc = colmap(c)
        if nc is not None:
            new[nc] = cd
    _set_cols(ws, new)


def _shift_row_dims(ws, rowmap):
    old = dict(ws.row_dimensions)
    ws.row_dimensions.clear()
    for r, rd in old.items():
        nr = rowmap(r)
        if nr is None:
            continue
        rd.index = nr
        ws.row_dimensions[nr] = rd


def insert_cols(wb, ws, at, n=1, style_from=None):
    """Insert n columns before column index `at` of ws. style_from: column index (before insertion) whose cell styles
    are copied into the new columns for every row that has a styled cell there."""
    rm = InsertCols(ws.title, at, n)
    remap_all_formulas(wb, rm)
    _rebuild_sheet_layout(ws, rm)
    _move_cells_in_sheet(ws, lambda r, c: (r, c + n if c >= at else c))
    _shift_cols_dims(ws, lambda c: c + n if c >= at else c)
    if style_from is not None:
        sc = style_from + n if style_from >= at else style_from
        rows = {r for (r, c) in ws._cells if c == sc}
        for r in rows:
            src = ws._cells[(r, sc)]
            for k in range(n):
                dst = ws.cell(r, at + k)
                dst._style = copy(src._style)
        props = _col_props(ws)
        if sc in props:
            for k in range(n):
                props[at + k] = props[sc]
            _set_cols(ws, props)
    return rm


def delete_cols(wb, ws, c1, c2, check=True):
    """Delete columns c1..c2 (indices). With check=True, refuses when any formula elsewhere still points into them."""
    rm = DeleteCols(ws.title, c1, c2)
    if check:
        _check_no_refs_into(wb, ws.title, lambda r, c: c is not None and c1 <= c <= c2, f'{CL(c1)}:{CL(c2)}')
    remap_all_formulas(wb, rm)
    _rebuild_sheet_layout(ws, rm)
    n = c2 - c1 + 1
    _move_cells_in_sheet(ws, lambda r, c: None if c1 <= c <= c2 else (r, c - n if c > c2 else c))
    _shift_cols_dims(ws, lambda c: None if c1 <= c <= c2 else (c - n if c > c2 else c))
    return rm


def insert_rows(wb, ws, at, n=1, style_from=None):
    rm = InsertRows(ws.title, at, n)
    remap_all_formulas(wb, rm)
    _rebuild_sheet_layout(ws, rm)
    _move_cells_in_sheet(ws, lambda r, c: (r + n if r >= at else r, c))
    _shift_row_dims(ws, lambda r: r + n if r >= at else r)
    if style_from is not None:
        sr = style_from + n if style_from >= at else style_from
        for (r, c) in [k for k in ws._cells if k[0] == sr]:
            for k in range(n):
                ws.cell(at + k, c)._style = copy(ws._cells[(r, c)]._style)
        if sr in ws.row_dimensions:
            for k in range(n):
                rd = copy(ws.row_dimensions[sr])
                rd.index = at + k
                ws.row_dimensions[at + k] = rd
    return rm


def delete_rows(wb, ws, r1, r2, check=True):
    rm = DeleteRows(ws.title, r1, r2)
    if check:
        _check_no_refs_into(wb, ws.title, lambda r, c: r is not None and r1 <= r <= r2, f'{r1}:{r2}')
    remap_all_formulas(wb, rm)
    _rebuild_sheet_layout(ws, rm)
    n = r2 - r1 + 1
    _move_cells_in_sheet(ws, lambda r, c: None if r1 <= r <= r2 else (r - n if r > r2 else r, c))
    _shift_row_dims(ws, lambda r: None if r1 <= r <= r2 else (r - n if r > r2 else r))
    return rm


def permute_cols(wb, ws, cmap):
    rm = PermuteCols(ws.title, cmap)
    remap_all_formulas(wb, rm)
    _rebuild_sheet_layout(ws, rm)
    _move_cells_in_sheet(ws, lambda r, c: (r, cmap.get(c, c)))
    _shift_cols_dims(ws, lambda c: cmap.get(c, c))
    return rm


class _Probe(Remap):
    def __init__(self, sheet, hit):
        self.sheet, self.hit, self.found = sheet, hit, []

    def touches(self, sheet):
        return sheet == self.sheet

    def cell(self, sheet, r, c):
        if sheet == self.sheet and self.hit(r, c):
            self.found.append((r, c))
        return sheet, r, c

    def rng(self, sheet, r1, c1, r2, c2):
        if sheet == self.sheet:
            for r in ([r1, r2] if r1 is not None else [None]):
                for c in ([c1, c2] if c1 is not None else [None]):
                    if self.hit(r, c):
                        self.found.append((r, c))
        return sheet, r1, c1, r2, c2


def _check_no_refs_into(wb, sheet, hit, what):
    bad = []
    for ws in wb.worksheets:
        for c in list(ws._cells.values()):
            v = c._value
            if c.data_type == 'f' and isinstance(v, str) and _may_touch(v, ws.title, {sheet}):
                p = _Probe(sheet, hit)
                remap_formula(v, ws.title, p)
                if p.found and not (ws.title == sheet and hit(c.row, c.column)):
                    bad.append(f'{ws.title}!{c.coordinate}')
    if bad:
        raise RefError(f'{sheet}!{what} still referenced from {len(bad)} cells, e.g. {bad[:8]}')


def find_refs(wb, sheet, hit):
    """list of 'sheet!cell' whose formula references a position on `sheet` for which hit(r, c) is true"""
    out = []
    for ws in wb.worksheets:
        for c in list(ws._cells.values()):
            v = c._value
            if c.data_type == 'f' and isinstance(v, str) and _may_touch(v, ws.title, {sheet}):
                p = _Probe(sheet, hit)
                remap_formula(v, ws.title, p)
                if p.found:
                    out.append(f'{ws.title}!{c.coordinate}')
    return out


def move_blocks(wb, blocks, anchors=None, copy_widths=True):
    """blocks: (src ws title, r1, c1, r2, c2, dst ws title, dr, dc). Copies cells (values, styles, hyperlinks),
    merged ranges, data validations, conditional formats and column widths of each block to the destination, and
    rewrites every reference in the workbook. The source sheets are left in place (delete them afterwards)."""
    rm = MoveBlocks(blocks, anchors)
    remap_all_formulas(wb, rm)
    for (s, r1, c1, r2, c2, d, dr, dc) in blocks:
        src, dst = wb[s], wb[d]
        for (r, c), cell in list(src._cells.items()):
            if r1 <= r <= r2 and c1 <= c <= c2:
                nc = dst.cell(r + dr, c + dc)
                if cell.__class__.__name__ != 'MergedCell':
                    nc.value = cell.value
                nc._style = copy(cell._style)
                if cell.hyperlink is not None:
                    h = copy(cell.hyperlink)
                    nc._hyperlink = h
                    h.ref = nc.coordinate
        for mr in list(src.merged_cells.ranges):
            if r1 <= mr.min_row and mr.max_row <= r2 and c1 <= mr.min_col and mr.max_col <= c2:
                dst.merged_cells.add(MergedCellRange(dst, CellRange(
                    min_row=mr.min_row + dr, min_col=mr.min_col + dc, max_row=mr.max_row + dr,
                    max_col=mr.max_col + dc).coord))
        for dv in src.data_validations.dataValidation:
            parts = []
            for cr in dv.sqref.ranges:
                lo_r, hi_r = max(cr.min_row, r1), min(cr.max_row, r2)
                lo_c, hi_c = max(cr.min_col, c1), min(cr.max_col, c2)
                if lo_r <= hi_r and lo_c <= hi_c:
                    parts.append(CellRange(min_row=lo_r + dr, min_col=lo_c + dc, max_row=hi_r + dr,
                                           max_col=hi_c + dc).coord)
            if parts:
                ndv = copy(dv)
                ndv.sqref = MultiCellRange(' '.join(parts))
                dst.data_validations.append(ndv)
        for cf in src.conditional_formatting:
            parts = []
            for cr in cf.sqref.ranges:
                lo_r, hi_r = max(cr.min_row, r1), min(cr.max_row, r2)
                lo_c, hi_c = max(cr.min_col, c1), min(cr.max_col, c2)
                if lo_r <= hi_r and lo_c <= hi_c:
                    parts.append(CellRange(min_row=lo_r + dr, min_col=lo_c + dc, max_row=hi_r + dr,
                                           max_col=hi_c + dc).coord)
            if parts:
                for rule in cf.rules:
                    dst.conditional_formatting.add(' '.join(parts), rule)
        if copy_widths:
            props = _col_props(src)
            dprops = _col_props(dst)
            for c in range(c1, c2 + 1):
                if c in props:
                    dprops[c + dc] = props[c]
            _set_cols(dst, dprops)
    return rm


def delete_sheet(wb, title):
    """Remove a sheet; refuses when anything else still references it."""
    hit = []
    for ws in wb.worksheets:
        if ws.title == title:
            continue
        for c in list(ws._cells.values()):
            v = c._value
            if c.data_type == 'f' and isinstance(v, str) and title in v:
                p = _Probe(title, lambda r, c: True)
                remap_formula(v, ws.title, p)
                if p.found:
                    hit.append(f'{ws.title}!{c.coordinate}')
            if c.hyperlink is not None and c.hyperlink.location and _split_sheet(c.hyperlink.location)[0] == title:
                hit.append(f'{ws.title}!{c.coordinate} (link)')
    for name, dn in wb.defined_names.items():
        if dn.attr_text and title in dn.attr_text:
            p = _Probe(title, lambda r, c: True)
            remap_formula(dn.attr_text, None, p, eq=False)
            if p.found:
                hit.append(f'name {name}')
    if hit:
        raise RefError(f'sheet {title} still referenced: {hit[:10]}')
    wb.remove(wb[title])


def rename_sheet(wb, old, new):
    rm = SheetRename(old, new)
    remap_all_formulas(wb, rm)
    wb[old].title = new


class ShiftRegion(Remap):
    """Move the cells of rows r1..r2 x columns c1..c2 by (dr, dc) — Excel's "insert / delete cells, shift down /
    left" for one part of a sheet. A range that sticks out of the region is only allowed when all its rows lie
    inside the region rows (then each corner is mapped by itself, so a list A62:O561 becomes A62:N561)."""

    def __init__(self, sheet, r1, r2, c1, c2, dr, dc):
        self.sheet, self.r1, self.r2, self.c1, self.c2, self.dr, self.dc = sheet, r1, r2, c1, c2, dr, dc

    def touches(self, sheet):
        return sheet == self.sheet

    def _in(self, r, c):
        return self.r1 <= r <= self.r2 and self.c1 <= c <= self.c2

    def cell(self, sheet, r, c):
        if sheet != self.sheet:
            return sheet, r, c
        if c is None and self.dr == 0 or r is None and self.dc == 0:
            return sheet, r, c          # whole rows while moving sideways (or whole columns while moving down)
        if c is None and not (self.r1 <= r <= self.r2) or r is None and not (self.c1 <= c <= self.c2):
            return sheet, r, c          # whole rows / columns outside the region
        if r is None or c is None:
            raise RefError(f'whole row/column reference on {sheet} while shifting part of it')
        if self._in(r, c):
            return sheet, r + self.dr, c + self.dc
        return sheet, r, c

    def rng(self, sheet, r1, c1, r2, c2):
        if sheet != self.sheet:
            return sheet, r1, c1, r2, c2
        if c1 is None and self.dr == 0 or r1 is None and self.dc == 0:
            return sheet, r1, c1, r2, c2
        if r1 is None or c1 is None:
            raise RefError(f'whole row/column reference on {sheet} while shifting part of it')
        inter = not (r2 < self.r1 or r1 > self.r2 or c2 < self.c1 or c1 > self.c2)
        if not inter:
            return sheet, r1, c1, r2, c2
        inside = self.r1 <= r1 and r2 <= self.r2 and self.c1 <= c1 and c2 <= self.c2
        rows_in = self.r1 <= r1 and r2 <= self.r2
        cols_in = self.c1 <= c1 and c2 <= self.c2
        if inside or (rows_in and self.dr == 0) or (cols_in and self.dc == 0):
            a = self.cell(sheet, r1, c1)
            b = self.cell(sheet, r2, c2)
            return sheet, a[1], a[2], b[1], b[2]
        raise RefError(f'range {sheet}!{CL(c1)}{r1}:{CL(c2)}{r2} sticks out of the region being shifted')


def shift_region(wb, ws, r1, r2, c1, c2, dr=0, dc=0):
    rm = ShiftRegion(ws.title, r1, r2, c1, c2, dr, dc)
    moving = {k for k in ws._cells if r1 <= k[0] <= r2 and c1 <= k[1] <= c2}
    for (r, c) in moving:
        t = (r + dr, c + dc)
        if t not in moving and t in ws._cells and ws._cells[t].value not in (None, ''):
            raise RefError(f'{ws.title}: {CL(t[1])}{t[0]} is not empty')
    remap_all_formulas(wb, rm)
    _rebuild_sheet_layout(ws, rm)
    old = ws._cells
    new = {k: v for k, v in old.items() if k not in moving}
    for k in moving:
        cell = old[k]
        nr, nc = k[0] + dr, k[1] + dc
        cell.row, cell.column = nr, nc
        if getattr(cell, '_hyperlink', None) is not None:
            cell._hyperlink.ref = cell.coordinate
        new[(nr, nc)] = cell
    ws._cells = new
    return rm
