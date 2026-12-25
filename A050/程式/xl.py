"""Shared helpers of the A050 build: copy a sheet between workbooks with its look, rewrite sheet references, link parts."""
import os, re, copy, datetime as dt
import openpyxl
from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.comments import Comment
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.external_link import ExternalLink
from openpyxl.workbook.external_link.external import ExternalBook, ExternalSheetNames
from openpyxl.packaging.relationship import Relationship
from openpyxl.worksheet.datavalidation import DataValidation

SRC = __import__('os').environ.get('A050_TMP','/tmp/a050')+'/src/'
OLD = {'01': SRC + '01_水果进销存台账模板.xlsx', '02': SRC + '02_物料与周转物台账模板.xlsx',
       '03': SRC + '03_财务账套与报表模板.xlsx', '04': SRC + '04_综合查询对账单模板.xlsx'}
OUT = os.environ.get('A050_OUT', __import__('os').environ.get('A050_TMP','/tmp/a050')+'/new/')
F01, F02, F03, F04, F05 = ('01_业务录入表.xlsx', '02_业务查询表.xlsx', '03_财务账套与报表模板.xlsx',
                           '04_综合查询对账单模板.xlsx', '05_财务录入表.xlsx')


def load_old(k):
    """original workbook, parsed once and then read back from a pickle (four times quicker while building)"""
    import pickle, sys
    p = __import__('os').environ.get('A050_TMP','/tmp/a050')+f'/pk_{k}.pickle'
    sys.setrecursionlimit(100000)
    if not os.path.exists(p):
        wb = openpyxl.load_workbook(OLD[k])
        with open(p, 'wb') as f:
            pickle.dump(wb, f, protocol=5)
    with open(p, 'rb') as f:
        wb = pickle.load(f)
    for ws in wb.worksheets:
        ws.column_dimensions.default_factory = ws._add_column
        ws.row_dimensions.default_factory = ws._add_row
        ws.column_dimensions.reference = 'index'
        ws.row_dimensions.reference = 'index'
    return wb


class Styles:
    """map cell styles of one workbook into another"""
    def __init__(self, src, dst):
        self.src, self.dst, self.cache = src, dst, {}

    def __call__(self, sa):
        if sa is None:
            sa = StyleArray()
        key = tuple(sa)
        r = self.cache.get(key)
        if r is None:
            s, d = self.src, self.dst
            nf = sa.numFmtId
            if nf >= 164:
                nf = 164 + d._number_formats.add(s._number_formats[nf - 164])
            r = StyleArray((d._fonts.add(s._fonts[sa.fontId]), d._fills.add(s._fills[sa.fillId]),
                            d._borders.add(s._borders[sa.borderId]), nf, d._protections.add(s._protections[sa.protectionId]),
                            d._alignments.add(s._alignments[sa.alignmentId]), sa.pivotButton, sa.quotePrefix, 0))
            self.cache[key] = r
        return copy.copy(r)


_maps = {}


def copy_ws(sws, dwb, title, f=None, max_row=None, index=None, dv=True):
    """copy one sheet (values, formulas through f(), look, merges, conditional formats, dropdowns) into dwb"""
    swb = sws.parent
    sm = _maps.setdefault((id(swb), id(dwb)), Styles(swb, dwb))
    ws = dwb.create_sheet(title, index)
    for (r, c), cell in sws._cells.items():
        if max_row and r > max_row:
            continue
        if isinstance(cell, MergedCell):
            n = MergedCell(ws, r, c)
        else:
            v = cell.value
            if f and isinstance(v, str) and v.startswith('='):
                v = f(v)
            n = Cell(ws, r, c)
            n._value = v
            n.data_type = cell.data_type
            if cell.comment:
                k = Comment(cell.comment.text, cell.comment.author or '')
                k.width, k.height = cell.comment.width, cell.comment.height
                n.comment = k
            if cell.hyperlink:
                n._hyperlink = copy.copy(cell.hyperlink)
        n._style = sm(cell._style)
        ws._cells[(r, c)] = n
    ws._current_row = max((r for r, _ in ws._cells), default=0)
    for k, d in sws.column_dimensions.items():
        n = ws.column_dimensions[k]
        n.min, n.max, n.width, n.hidden, n.outlineLevel, n.collapsed = d.min, d.max, d.width, d.hidden, d.outlineLevel, d.collapsed
        n._style = sm(d._style)
    for k, d in sws.row_dimensions.items():
        if max_row and k > max_row:
            continue
        if d.height is not None or d.hidden:
            n = ws.row_dimensions[k]
            n.height, n.hidden = d.height, d.hidden
    ws.sheet_format = copy.copy(sws.sheet_format)
    for m in sws.merged_cells.ranges:
        if max_row and m.max_row > max_row:
            continue
        ws.merged_cells.add(m.coord)
    for cf in sws.conditional_formatting:
        for rule in cf.rules:
            r = copy.copy(rule)
            r.dxf = copy.deepcopy(rule.dxf)
            if f:
                r.formula = [f(x) for x in (rule.formula or [])]
            ws.conditional_formatting.add(str(cf.sqref), r)
    if dv:
        for d in sws.data_validations.dataValidation:
            k = copy.copy(d)
            if f:
                k.formula1 = f(d.formula1) if d.formula1 else d.formula1
            ws.add_data_validation(k)
    ws.freeze_panes = real_freeze(sws)
    look(sws, ws)
    if sws.auto_filter.ref:
        ws.auto_filter.ref = sws.auto_filter.ref
    for a in ('page_setup', 'print_options', 'page_margins', 'oddHeader', 'oddFooter'):
        try:
            setattr(ws, a, copy.copy(getattr(sws, a)))
        except Exception:
            pass
    if sws.print_title_rows:
        ws.print_title_rows = sws.print_title_rows
    ws.sheet_state = sws.sheet_state
    return ws


def real_freeze(ws):
    """where the panes really are frozen (openpyxl's freeze_panes gives the scroll position instead)"""
    p = ws.sheet_view.pane
    if not p or p.state not in ('frozen', 'frozenSplit'):
        return None
    c0, r0 = 1, 1
    if ws.sheet_view.topLeftCell:
        m = re.match(r'([A-Z]+)(\d+)', ws.sheet_view.topLeftCell)
        c0, r0 = CI(m[1]), int(m[2])
    return f'{CL(c0 + int(p.xSplit or 0))}{r0 + int(p.ySplit or 0)}'


def look(sws, ws):
    v, n = sws.sheet_view, ws.sheet_view
    n.zoomScale, n.showGridLines, n.zoomScaleNormal = v.zoomScale, v.showGridLines, v.zoomScaleNormal
    if sws.sheet_properties.tabColor:
        ws.sheet_properties.tabColor = copy.copy(sws.sheet_properties.tabColor)


def reset_view(ws, freeze=None):
    """every sheet opens at its top left corner"""
    ws.freeze_panes = freeze if freeze is not None else real_freeze(ws)
    v = ws.sheet_view
    v.topLeftCell = None
    v.tabSelected = False
    if ws.freeze_panes:
        p = v.pane
        c = ws[ws.freeze_panes]
        p.topLeftCell = ws.freeze_panes
        for s in v.selection:
            s.activeCell = ws.freeze_panes
            s.sqref = ws.freeze_panes
    else:
        for s in v.selection:
            s.activeCell = 'A1'
            s.sqref = 'A1'


NAME = r"(?:'[^']+'|[\w一-鿿＋+]+)"
REF = re.compile(r"(?<![\w\]'])(\[\d+\])?(" + NAME + r")!(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?")
QEXT = re.compile(r"'\[(\d+)\]([^']+)'!")


def q(name):
    return name if re.fullmatch(r'[A-Za-z_一-鿿][\w一-鿿]*', name) else "'" + name + "'"


def refs(f, fn):
    """rewrite every sheet-qualified reference: fn(ext or None, sheet, c1, r1, c2, r2, d) -> new text or None (keep).
    d = the four $ marks"""
    if not isinstance(f, str) or '!' not in f:
        return f
    f = QEXT.sub(lambda m: f'[{m[1]}]{m[2]}!' if re.fullmatch(r'[\w一-鿿]+', m[2]) else m[0], f)

    def rep(m):
        ext, sh = m[1], m[2].strip("'")
        d = (m[3], m[5], m[7] or '', m[9] or '')
        r = fn(ext, sh, m[4], int(m[6]), m[8], int(m[10]) if m[10] else None, d)
        return m[0] if r is None else r
    # leave text constants alone
    parts = re.split(r'("(?:[^"]|"")*")', f)
    for i in range(0, len(parts), 2):
        parts[i] = REF.sub(rep, parts[i])
    return ''.join(parts)


def ref(sheet, c1, r1, c2, r2, d, ext=''):
    t = f'{d[0]}{c1}{d[1]}{r1}'
    if c2:
        t += f':{d[2]}{c2}{d[3]}{r2}'
    return f'{ext}{q(sheet)}!{t}'


def link(wb, target, sheets):
    """append an external link to a file in the same folder; returns its number"""
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(sheets)), id='rId1'))
    el.file_link = Relationship(type='externalLinkPath', Target=target, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    return len(wb._external_links)


def trim(ws, last):
    """drop everything below row `last`"""
    for k in [k for k in ws._cells if k[0] > last]:
        del ws._cells[k]
    for k in [k for k in ws.row_dimensions if k > last]:
        del ws.row_dimensions[k]
    for m in [m for m in ws.merged_cells.ranges if m.max_row > last]:
        ws.merged_cells.remove(m)


def set_dv(ws, items, r1, r2):
    """items: [(columns, list formula)] - dropdowns that suggest but still accept free typing (as in the original)"""
    ws.data_validations.dataValidation = []
    for cols, f in items:
        d = DataValidation(type='list', formula1=f, allow_blank=True, showErrorMessage=False)
        d.sqref = openpyxl.worksheet.cell_range.MultiCellRange(' '.join(f'{c}{r1}:{c}{r2}' for c in cols.split()))
        ws.add_data_validation(d)


def clone_style(a, b):
    b._style = copy.copy(a._style)


def shorten(wb, dyn, skip=()):
    """Whole-capacity ranges become names that stop at the last used row: Sheet!$X$4:INDEX(Sheet!$X$4:$X$end,n) (not volatile).
    dyn: {sheet: (name prefix, end row, cell that holds the number of used rows + 1)}; sheets in skip keep their formulas"""
    import re
    from openpyxl.workbook.defined_name import DefinedName
    pat = re.compile(r'(?<!ROWS\()(' + '|'.join(sorted(map(re.escape, dyn), key=len, reverse=True)) + r')!\$([A-Z]{1,2})\$4:\$\2\$(\d+)')
    used = {}

    def one(m):
        n, e, cell = dyn[m[1]]
        if int(m[3]) != e: return m[0]
        used[f'{n}_{m[2]}'] = (m[1], m[2], e, cell)
        return f'{n}_{m[2]}'
    for ws in wb:
        if ws.title in skip: continue
        for x in ws._cells.values():
            v = getattr(x, '_value', None)
            if isinstance(v, str) and v[:1] == '=' and ':' in v: x._value = pat.sub(one, v)
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                rule.formula = [pat.sub(one, t) for t in (rule.formula or [])]
    for k, (s, c, e, cell) in sorted(used.items()):
        wb.defined_names[k] = DefinedName(k, attr_text=f'{s}!${c}$4:INDEX({s}!${c}$4:${c}${e},{cell})')
    return used
