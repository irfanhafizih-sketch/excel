"""circ89.py: look for circular references the way Excel / WPS see them (statically: a formula depends on every cell of every range
it names, even when INDEX / CHOOSE / IF would only use one of them). LibreOffice works circularity out while it calculates, so it
accepts some workbooks that Excel and WPS flag as circular ("there are one or more circular references..." — after OK the cells
involved show 0 or errors).

find_cycles(wb) -> list of problems; wb = an openpyxl Workbook whose cells hold formula strings (as built, before share()).
  1. every formula cell -> referenced rectangles (defined names expanded; external '[n]' references ignored);
  2. column-level graph: node (sheet, column); edge when a formula of a column references a rectangle that covers formula cells
     of a column; strongly connected components;
  3. inside each component (a group of columns that reference each other, or one column referencing itself) a cell-level check:
     a reference from row r to rows [a, b] of the same column is fine only when b < r; to another column of the same sheet in the
     component only when b < r, or a == b == r and the same-row references among those columns have no cycle; references to a
     column of another sheet in the component are listed (row numbers of two sheets are not comparable, look at them by hand).
"""
import bisect
import re
from collections import defaultdict

from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL

STR = re.compile(r'"(?:[^"]|"")*"')
QREF = re.compile(r"'((?:[^']|'')+)'!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3})")
UQREF = re.compile(r"(?<![\w'!.\]])([A-Za-z_一-鿿][\w一-鿿]*)!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)")
LREF = re.compile(r"(?<![\w'!.:$\]])(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w(!])")
IDENT = re.compile(r"(?<![\w'!.\]$])([A-Za-z_一-鿿][\w一-鿿.]*)(?![\w(!一-鿿])")
CELL = re.compile(r'^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$')
COLS = re.compile(r'^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$')


def _rect(sheet, a):
    m = CELL.match(a)
    if m:
        c1, r1 = CI(m.group(1)), int(m.group(2))
        c2 = CI(m.group(3)) if m.group(3) else c1
        r2 = int(m.group(4)) if m.group(4) else r1
        return (sheet, min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2))
    m = COLS.match(a)
    if m:
        return (sheet, CI(m.group(1)), 1, CI(m.group(2)), 1048576)
    return None


def refs(formula, sheet, names):
    f = STR.sub('""', formula)
    out = []
    for m in QREF.finditer(f):
        s = m.group(1).replace("''", "'")
        if s.startswith('['):
            continue
        r = _rect(s, m.group(2))
        if r:
            out.append(r)
    f2 = QREF.sub(' ', f)
    for m in UQREF.finditer(f2):
        r = _rect(m.group(1), m.group(2))
        if r:
            out.append(r)
    f3 = UQREF.sub(' ', f2)
    for m in LREF.finditer(f3):
        r = _rect(sheet, m.group(1))
        if r:
            out.append(r)
    for m in IDENT.finditer(f3):
        rs = names.get(m.group(1))
        if rs:
            out.extend(rs)
    return out


def name_ranges(wb):
    out = {}
    for name, dn in wb.defined_names.items():
        txt = dn.attr_text or ''
        rs = []
        for part in txt.split(','):
            part = part.strip()
            m = re.match(r"^'((?:[^']|'')+)'!(.+)$", part) or re.match(r"^([^!']+)!(.+)$", part)
            if not m or m.group(1).startswith('['):
                continue
            r = _rect(m.group(1).replace("''", "'"), m.group(2))
            if r:
                rs.append(r)
        if rs:
            out[name] = rs
    return out


def formula_cells(wb):
    fc = defaultdict(list)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith('='):
                    fc[(ws.title, c.column)].append((c.row, v[1:]))
                elif hasattr(v, 'text') and v.text:          # ArrayFormula
                    fc[(ws.title, c.column)].append((c.row, str(v.text).lstrip('=')))
    return fc


def find_cycles(wb, limit=40):
    names = name_ranges(wb)
    fc = formula_cells(wb)
    rows_of = {k: sorted(r for r, _f in v) for k, v in fc.items()}
    sheet_cols = defaultdict(list)
    for (s, c) in fc:
        sheet_cols[s].append(c)
    for s in sheet_cols:
        sheet_cols[s].sort()

    def hit_cols(ts, c1, r1, c2, r2):
        cols = sheet_cols.get(ts)
        if not cols:
            return []
        i = bisect.bisect_left(cols, c1)
        out = []
        while i < len(cols) and cols[i] <= c2:
            rows = rows_of[(ts, cols[i])]
            j = bisect.bisect_left(rows, r1)
            if j < len(rows) and rows[j] <= r2:
                out.append(cols[i])
            i += 1
        return out

    edges = defaultdict(set)
    for (s, c), items in fc.items():
        seen = set()
        for r, f in items:
            for rect in refs(f, s, names):
                if rect in seen:
                    continue
                seen.add(rect)
                for cc in hit_cols(*rect):
                    edges[(s, c)].add((rect[0], cc))
    sccs = _tarjan(list(fc.keys()), edges)
    problems = []
    for comp in sccs:
        if len(comp) == 1 and comp[0] not in edges.get(comp[0], ()):
            continue
        cyc = _cell_cycle(comp, fc, rows_of, names, hit_cols)
        if cyc:
            problems.append({'component': [f'{s}!{CL(c)}' for s, c in sorted(comp)][:60], 'size': len(comp), 'cycle': cyc})
    return problems


def _cell_cycle(comp, fc, rows_of, names, hit_cols):
    """exact cell-level cycle search inside one column component: every column gets a segment tree over its formula rows,
    a reference to rows [a, b] of a component column becomes edges to the O(log n) tree nodes covering them; DFS for a back edge.
    Returns a cycle as a list of cell names ([] when there is none)."""
    cset = set(comp)
    cell_id = {}
    label = []
    for node in sorted(comp):
        for r in rows_of[node]:
            cell_id[(node, r)] = len(label)
            label.append(f'{node[0]}!{CL(node[1])}{r}')
    ncell = len(label)
    adj = [[] for _ in range(ncell)]
    seg = {}                       # node -> (base id of tree nodes, size)
    extra = []                     # adjacency of tree nodes (ids >= ncell)

    def tree(node):
        if node in seg:
            return seg[node]
        rows = rows_of[node]
        n = len(rows)
        size = 1
        while size < n:
            size *= 2
        base = ncell + len(extra)
        for _ in range(2 * size):
            extra.append([])
        for k in range(size, 2 * size):
            i = k - size
            if i < n:
                extra[base - ncell + k] = [cell_id[(node, rows[i])]]
        for k in range(size - 1, 0, -1):
            extra[base - ncell + k] = [base + 2 * k, base + 2 * k + 1]
        seg[node] = (base, size)
        return seg[node]

    def cover(node, i, j):
        base, size = tree(node)
        out = []
        lo, hi = i + size, j + size + 1
        while lo < hi:
            if lo & 1:
                out.append(base + lo)
                lo += 1
            if hi & 1:
                hi -= 1
                out.append(base + hi)
            lo //= 2
            hi //= 2
        return out

    for node in sorted(comp):
        s, c = node
        for r, f in fc[node]:
            me = cell_id[(node, r)]
            for (ts, c1, r1, c2, r2) in refs(f, s, names):
                for cc in hit_cols(ts, c1, r1, c2, r2):
                    t = (ts, cc)
                    if t not in cset:
                        continue
                    rows = rows_of[t]
                    i = bisect.bisect_left(rows, r1)
                    j = bisect.bisect_right(rows, r2) - 1
                    if i <= j:
                        adj[me].extend(cover(t, i, j))
    total = ncell + len(extra)
    def nbrs(v):
        return adj[v] if v < ncell else extra[v - ncell]
    color = bytearray(total)
    parent = {}
    for v0 in range(ncell):
        if color[v0]:
            continue
        color[v0] = 1
        st = [(v0, iter(nbrs(v0)))]
        while st:
            v, it = st[-1]
            for w in it:
                if color[w] == 1:
                    path = [w]
                    x = v
                    while x != w and x in parent:
                        path.append(x)
                        x = parent[x]
                    path.append(w)
                    cells = [label[p] for p in reversed(path) if p < ncell]
                    return cells[:30]
                if color[w] == 0:
                    color[w] = 1
                    parent[w] = v
                    st.append((w, iter(nbrs(w))))
                    break
            else:
                color[v] = 2
                st.pop()
    return []


def _tarjan(nodes, edges):
    index, low, onstack, stack, sccs = {}, {}, set(), [], []
    counter = [0]
    for v0 in nodes:
        if v0 in index:
            continue
        index[v0] = low[v0] = counter[0]
        counter[0] += 1
        stack.append(v0)
        onstack.add(v0)
        work = [(v0, iter(sorted(edges.get(v0, ()))))]
        while work:
            v, it = work[-1]
            pushed = False
            for w in it:
                if w not in index:
                    index[w] = low[w] = counter[0]
                    counter[0] += 1
                    stack.append(w)
                    onstack.add(w)
                    work.append((w, iter(sorted(edges.get(w, ())))))
                    pushed = True
                    break
                if w in onstack:
                    low[v] = min(low[v], index[w])
            if pushed:
                continue
            work.pop()
            if work:
                low[work[-1][0]] = min(low[work[-1][0]], low[v])
            if low[v] == index[v]:
                comp = []
                while True:
                    w = stack.pop()
                    onstack.discard(w)
                    comp.append(w)
                    if w == v:
                        break
                sccs.append(comp)
    return sccs


def _cyclic(g):
    color = {}
    for v0 in list(g):
        if v0 in color:
            continue
        color[v0] = 1
        st = [(v0, iter(sorted(g.get(v0, ()))))]
        while st:
            v, it = st[-1]
            for w in it:
                if color.get(w) == 1:
                    return [v, w]
                if w not in color:
                    color[w] = 1
                    st.append((w, iter(sorted(g.get(w, ())))))
                    break
            else:
                color[v] = 2
                st.pop()
    return []


if __name__ == '__main__':
    import sys
    import time
    sys.path.insert(0, __import__('os').path.dirname(__file__))
    t0 = time.time()
    from openpyxl import Workbook
    from entry89 import build_entry
    from report89 import build_report
    which = sys.argv[1] if len(sys.argv) > 1 else 'merged'
    if which == 'merged':
        wb = build_entry()
        build_report(wb, ext=False)
    else:
        wb = Workbook()
        wb.remove(wb.active)
        build_report(wb, ext=True)
    print('built', round(time.time() - t0), 's', flush=True)
    ps = find_cycles(wb)
    print('checked', round(time.time() - t0), 's', len(ps), 'components with problems')
    for p in ps:
        print('component', p['size'], p['component'][:20])
        print('   cycle:', ' -> '.join(p['cycle']))
