"""Write computed values into the formula cells of a package (XML level), so the books open showing numbers."""
import re

from xml76 import CELL_RE, F_RE, esc

ERR = re.compile(r'#(N/A|VALUE!|REF!|DIV/0!|NAME\?|NUM!|NULL!)$')


def _num(v):
    if float(v).is_integer() and abs(v) < 1e15:
        return str(int(v))
    return repr(float(v))


def inject(pkg, values, sheets=None):
    """values: {sheet: {(row, col): value}} for formula cells. Returns {sheet: (formula cells, filled)}"""
    from xml76 import col_n
    stats = {}
    for sh in pkg.sheets:
        if sheets and sh not in sheets:
            continue
        vals = values.get(sh, {})
        n = [0, 0]

        def fill(m):
            inner = m.group(4)
            if inner is None or '<f' not in inner:
                return m.group(0)
            fm = F_RE.search(inner)
            if not fm:
                return m.group(0)
            n[0] += 1
            key = (int(m.group(2)), col_n(m.group(1)))
            if key not in vals:
                return m.group(0)
            n[1] += 1
            v = vals[key]
            attrs = m.group(3)
            was_bool = 't="b"' in attrs
            attrs = re.sub(r' t="[^"]*"', '', attrs)
            if isinstance(v, bool) or (was_bool and isinstance(v, float) and v in (0.0, 1.0)):
                t, x = ' t="b"', str(int(v))
            elif isinstance(v, (int, float)):
                t, x = '', _num(v)
            elif isinstance(v, str) and ERR.match(v):
                t, x = ' t="e"', v
            else:
                t, x = ' t="str"', esc(str(v))
            f = fm.group(0)
            return f'<c r="{m.group(1)}{m.group(2)}"{attrs}{t}>{f}<v>{x}</v></c>'
        pkg.set_sheet_xml(sh, CELL_RE.sub(fill, pkg.sheet_xml(sh)))
        stats[sh] = tuple(n)
    return stats
