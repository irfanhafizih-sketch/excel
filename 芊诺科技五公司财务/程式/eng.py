"""改造现有工作簿的小引擎：插列、插行、把一段按规律往下加长，所有引用跟着变。
   ops = {表名: dict(cols=[插在第几列之前], rows=[(插在第几行之前, 几行)], grow=[(c1, c2, 末行, 加几行)])}
   grow 不挪任何格子，只是把「到末行为止」的区域加长（下面本来就是空的隐藏区）。"""
import re, copy
from openpyxl.utils import get_column_letter as L, column_index_from_string as N
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.formatting.formatting import ConditionalFormattingList

REF = re.compile(r"(?<![\w.$'\]!])((?:'(?:[^']|'')+'|(?:\[\d+\])?[A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff.]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![\w(.\u4e00-\u9fff!])")
ROWS = re.compile(r"((?:'(?:[^']|'')+'|[\w\u4e00-\u9fff]+)!)\$(\d+):\$(\d+)")


class Ops:
    def __init__(self, ops):
        self.o = {}
        for s, d in ops.items():
            self.o[s] = dict(cols=sorted(d.get('cols', [])), rows=sorted(d.get('rows', [])), grow=d.get('grow', []))

    def c(self, s, c):
        o = self.o.get(s); return c + sum(1 for x in o['cols'] if x <= c) if o else c

    def r(self, s, r):
        o = self.o.get(s); return r + sum(n for a, n in o['rows'] if a <= r) if o else r

    def rng(self, s, c1, r1, c2, r2, ab=True):
        o = self.o.get(s)
        if not o:
            return c1, r1, c2, r2
        g = 0
        if r2 > r1 and ab:      # 滚动区域 $A$3:A638 的末行是相对的，不加长
            g = sum(n for a, b, e, n in o['grow'] if e == r2 and a <= c1 and c2 <= b)
        return self.c(s, c1), self.r(s, r1), self.c(s, c2), self.r(s, r2 + 0) + g


def shname(p):
    p = p[:-1]
    if p.startswith("'"):
        p = p[1:-1].replace("''", "'")
    m = re.match(r'\[(\d+)\](.*)', p)
    return (m[2], True) if m else (p, False)


def shift(f, own, ops, ext=None):
    """own＝公式所在的表名；ext＝外部工作簿 [1] 用的 Ops"""
    if not isinstance(f, str):
        return f

    def rep(m):
        p = m[1]; o = ops; s = own
        if p:
            s, e = shname(p)
            if e:
                o = ext
        if o is None or s not in o.o:
            return m[0]
        c1, r1 = N(m[3]), int(m[5])
        if m[7]:
            a = o.rng(s, c1, r1, N(m[7]), int(m[9]), not (m[4] and not m[8]))
            return f"{p or ''}{m[2]}{L(a[0])}{m[4]}{a[1]}:{m[6]}{L(a[2])}{m[8]}{a[3]}"
        return f"{p or ''}{m[2]}{L(o.c(s, c1))}{m[4]}{o.r(s, r1)}"

    def rrow(m):
        s, e = shname(m[1]); o = ext if e else ops
        return m[0] if o is None else f"{m[1]}${o.r(s, int(m[2]))}:${o.r(s, int(m[3]))}"
    parts = f.split('"')
    for i in range(0, len(parts), 2):
        parts[i] = REF.sub(rep, parts[i])
        if ':$' in parts[i] and '!$' in parts[i]:
            parts[i] = ROWS.sub(rrow, parts[i])
    return '"'.join(parts)


def _cr(s, ops, ref):
    out = []
    for r in str(ref).split():
        x = CellRange(r); a = ops.rng(s, x.min_col, x.min_row, x.max_col, x.max_row)
        out.append(CellRange(min_col=a[0], min_row=a[1], max_col=a[2], max_row=a[3]).coord)
    return ' '.join(out)


def apply(wb, ops, ext=None):
    """把 ops 用到整本：格子、列宽行高、合并、条件格式、下拉、名称、图表"""
    for ws in wb:
        s = ws.title; o = ops.o.get(s)
        # 列宽
        dims = {}
        for k, d in list(ws.column_dimensions.items()):
            a, b = d.min or N(k), d.max or N(k)
            for c in range(a, min(b, 200) + 1):
                dims[c] = (d.width, d.hidden, d.outlineLevel, d.customWidth)
        ws.column_dimensions.clear()
        for c, (w, h, ol, cw) in dims.items():
            x = ws.column_dimensions[L(ops.c(s, c))]; x.width = w; x.hidden = h; x.outlineLevel = ol
        new = {}
        for (r, c), cell in ws._cells.items():
            if isinstance(cell.value, str) and cell.value.startswith('='):
                cell.value = shift(cell.value, s, ops, ext)
            if o:
                r, c = ops.r(s, r), ops.c(s, c); cell.row, cell.column = r, c
            new[r, c] = cell
        ws._cells = new
        for cell in new.values():
            if getattr(cell, 'hyperlink', None) is not None:
                cell.hyperlink.ref = cell.coordinate
        cf = ConditionalFormattingList()
        for x in ws.conditional_formatting:
            sq = _cr(s, ops, x.sqref) if o else str(x.sqref)
            for rule in x.rules:
                rule.formula = [shift(q, s, ops, ext) for q in rule.formula]; cf.add(sq, rule)
        ws.conditional_formatting = cf
        for d in ws.data_validations.dataValidation:
            if o:
                d.sqref = MultiCellRange(_cr(s, ops, d.sqref))
            d.formula1 = shift(d.formula1, s, ops, ext); d.formula2 = shift(d.formula2, s, ops, ext)
        if o:
            rh = {r: (d.height, d.hidden) for r, d in ws.row_dimensions.items()}; ws.row_dimensions.clear()
            for r, (h, hd) in rh.items():
                if h or hd:
                    ws.row_dimensions[ops.r(s, r)].height = h; ws.row_dimensions[ops.r(s, r)].hidden = hd
            m = [str(x) for x in ws.merged_cells.ranges]; ws.merged_cells.ranges = set()
            for x in m:
                ws.merged_cells.add(_cr(s, ops, x))
            if ws.freeze_panes:
                x = re.match(r'([A-Z]+)(\d+)', ws.freeze_panes); ws.freeze_panes = f"{L(ops.c(s, N(x[1])))}{ops.r(s, int(x[2]))}"
            if ws.auto_filter.ref:
                ws.auto_filter.ref = _cr(s, ops, ws.auto_filter.ref)
            if ws.print_title_rows:
                a, b = re.findall(r'\d+', ws.print_title_rows); ws.print_title_rows = f"{ops.r(s, int(a))}:{ops.r(s, int(b))}"
            pa = ws.print_area
            if pa:
                ws.print_area = [_cr(s, ops, q.split('!')[-1].replace('$', '')) for q in pa.split(',')]
        for ch in ws._charts:
            for se in ch.series:
                for z in (se.val, se.cat, se.tx):
                    for q in ('numRef', 'strRef'):
                        y = getattr(z, q, None) if z is not None else None
                        if y is not None:
                            y.f = shift(y.f, s, ops, ext)
    for n, d in wb.defined_names.items():
        d.attr_text = shift(d.attr_text, None, ops, ext)


NUM = re.compile(r'(?<![\w.$])(\d+(?:\.\d+)?)(?![\w.(])')
TOK = re.compile(r"((?:'(?:[^']|'')+'|(?:\[\d+\])?[A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff.]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(.\u4e00-\u9fff!])|([A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff.]*!?)|(?<![\w.])(\d+(?:\.\d+)?)(?![\w.])|(\"[^\"]*\")")


def toks(f, dr=0):
    """公式拆成 [文字, 数字, 文字, …]，相对行号先换算成同一行（减 dr）"""
    out = ['']
    i = 0
    for m in TOK.finditer(f):
        out[-1] += f[i:m.start()]; i = m.end()
        if m[8] is not None or m[6] is not None:
            out[-1] += m[0]
        elif m[5] is not None:
            out[-1] += f"{m[1] or ''}{m[2]}{m[3]}{m[4]}"; r = int(m[5])
            out += [r if m[4] else r - dr, '' if m[4] else '\x00']
        else:
            out += [float(m[7]) if '.' in m[7] else int(m[7]), '']
    out[-1] += f[i:]
    return out


def extrap(a, b, k, step):
    """a、b 是相隔 step 行的两个值（在第 r-step、r 行），推算第 r+k*step 行"""
    if a is None and b is None:
        return None
    if isinstance(b, (int, float)) and isinstance(a, (int, float)):
        return b + (b - a) * k
    if not (isinstance(b, str) and b.startswith('=')):
        assert a == b, (a, b); return b
    ta, tb = toks(a, -step), toks(b)
    assert len(ta) == len(tb), (a[:200], b[:200])
    s = ''
    for x, y in zip(ta, tb):
        if isinstance(y, str):
            assert x == y, (a[:200], b[:200])
            s += y[1:] if y.startswith('\x00') else y
        else:
            s += '\x01'
    # 重新拼：相对引用 +step*k，数字按差推
    out = []; nums = [i for i in range(1, len(tb), 2)]
    for i, y in enumerate(tb):
        if isinstance(y, str):
            out.append(y[1:] if y.startswith('\x00') else y)
        else:
            rel = tb[i + 1].startswith('\x00') if i + 1 < len(tb) else False
            v = y + step * k + (y - ta[i]) * k if rel else y + (y - ta[i]) * k
            out.append(str(v) if isinstance(v, int) else repr(v))
    return ''.join(out)


def extend(ws, c1, c2, last, n, step=1, first=None):
    """第 last 行（一段的末行）按 last-step、last 的规律往下加 n 行；先拿 last-step 的规律验一下 last 自己"""
    cells = ws._cells
    for c in range(c1, c2 + 1):
        for off in range(step):
            r = last - off; a, b = ws.cell(r - step, c), ws.cell(r, c)
            z = ws.cell(r - 2 * step, c)
            if a.value is not None and z.value is not None and first is None:
                try:
                    q = extrap(z.value, a.value, 1, step)
                except AssertionError as e:
                    raise AssertionError((ws.title, L(c), r, str(e)[:300]))
                assert q == b.value, (ws.title, L(c), r, str(q)[:200], str(b.value)[:200])
            for k in range(1, (n + off) // step + 1):
                rr = r + k * step
                if rr > last + n:
                    break
                t = ws.cell(rr, c); t.value = extrap(a.value, b.value, k, step); t._style = b._style
    for k in range(1, n + 1):
        h = ws.row_dimensions[last].height if last in ws.row_dimensions else None
        if h:
            ws.row_dimensions[last + k].height = h


def copydown(ws, src, rows, cols, keep=()):
    """录入表往下加行：公式按相对引用平移，格式一样，录入格留空"""
    from openpyxl.formula.translate import Translator
    for c in range(1, cols + 1):
        s = ws.cell(src, c); f = s.value if isinstance(s.value, str) and s.value.startswith('=') else None
        fx = [f]
        if f:
            t = toks(f)
        for r in rows:
            d = ws.cell(r, c); d._style = s._style
            if f:
                k = r - src
                d.value = ''.join((y[1:] if y.startswith('\x00') else y) if isinstance(y, str) else str(y + k if i + 1 < len(t) and t[i + 1].startswith('\x00') else y) for i, y in enumerate(t))
            else:
                d.value = None
