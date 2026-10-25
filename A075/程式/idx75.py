"""Rewrite ranges built with INDEX into plain ranges, and drop WPS's "calculate always" flags.

WPS marks every formula holding a range like INDEX(流水_L,1):INDEX(流水_L,流水末行), INDEX(流水_L_段01,1):$L6 or
$AI6:INDEX($AI$6:$AI$3965,流水末行) as volatile (ca="1"), and with it everything that depends on it: in her report
book that was 671 thousand formulas recalculated on every edit. The plain range gives the same result (the rows
after the last used row are empty, so they add nothing to SUMIFS / COUNTIF / MATCH / MAX), but is not volatile.

rewrite(text, host_sheet, host_row, names) -> new text      (raises Unhandled for a shape it does not know)
rewrite_sheet(xml, host_sheet, names)       -> new xml, stats
"""
import math
import re

from xml75 import F_RE, CELL_RE, col_l, col_n, esc, unesc, quote_sheet


class Unhandled(Exception):
    pass


REF_RE = re.compile(r"(?:(?:'((?:[^']|'')+)'|([A-Za-z_一-鿿][\w一-鿿.]*))!)?(\$?)([A-Z]{1,3})(\$?)(\d+)")
LEFT_REF_RE = re.compile(r"((?:'(?:[^']|'')+'|[A-Za-z_一-鿿][\w一-鿿.]*)!)?\$?[A-Z]{1,3}\$?\d+:$")


def _skip(s, i, q):
    """index after the quoted run starting at s[i] == q (doubled quotes are escapes)"""
    k = i + 1
    while True:
        k = s.index(q, k)
        if k + 1 < len(s) and s[k + 1] == q:
            k += 2
            continue
        return k + 1


FN_BEFORE = re.compile(r'([A-Za-z_][\w.]*)$')
TOKEN = re.compile(r'["\'()]')


def index_calls(s):
    """[(start, end)] of every INDEX( ... ) call; end is the index after its closing parenthesis"""
    out, stack = [], []
    if 'INDEX(' not in s:
        return out
    i = 0
    while True:
        m = TOKEN.search(s, i)
        if not m:
            break
        i = m.start()
        ch = s[i]
        if ch in '"\'':
            i = _skip(s, i, ch)
            continue
        if ch == '(':
            fn = FN_BEFORE.search(s, max(0, i - 40), i)
            stack.append((fn.group(1).upper(), fn.start(1)) if fn else ('', i))
        elif ch == ')':
            if not stack:                              # the tail of a longer formula: unmatched ')' ends here
                break
            fn, st = stack.pop()
            if fn == 'INDEX':
                out.append((st, i + 1))
        i += 1
    return out


def split_args(inner):
    """top-level comma split of a function's argument text"""
    args, depth, cur, i = [], 0, '', 0
    while i < len(inner):
        ch = inner[i]
        if ch in '"\'':
            j = _skip(inner, i, ch)
            cur += inner[i:j]
            i = j
            continue
        if ch in '({':
            depth += 1
        elif ch in ')}':
            depth -= 1
        if ch == ',' and depth == 0:
            args.append(cur)
            cur = ''
        else:
            cur += ch
        i += 1
    args.append(cur)
    return [a.strip() for a in args]


def _area(arg, names, host):
    """a one-column area: a defined name or $C$a:$C$b -> (sheet, col, r1, r2, name or None)"""
    if arg in names:
        sh, c1, r1, c2, r2 = names[arg]
        if c1 != c2:
            raise Unhandled(f'name {arg} is more than one column')
        return sh, c1, r1, r2, arg
    m = re.fullmatch(r"(?:(?:'((?:[^']|'')+)'|([^'!:]+))!)?\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)", arg)
    if m:
        sh = (m.group(1) or '').replace("''", "'") or m.group(2) or host
        if m.group(3) != m.group(5):
            raise Unhandled(f'area {arg} is more than one column')
        return sh, col_n(m.group(3)), int(m.group(4)), int(m.group(6)), None
    raise Unhandled(f'INDEX reference {arg!r}')


def _pos(arg, host_row, area):
    """(sheet row the INDEX points at, whether it moves with the formula's own row)"""
    sh, c, r1, r2, _ = area
    if re.fullmatch(r'\d+', arg):
        return r1 + int(arg) - 1, False
    if re.fullmatch(r'[一-鿿]+末行', arg):
        return r2, False                       # up to the last used row -> up to the end of the column
    m = re.fullmatch(r'ROW\(\)-(\d+)', arg)
    if m:
        return r1 + host_row - int(m.group(1)) - 1, True
    if re.fullmatch(r'[\d\s+\-*/()]*(?:(?:ROW\(\)|INT\()[\d\s+\-*/()]*)*', arg):
        # block arithmetic such as (INT((ROW()-6)/100)*100+1): a fixed row for this cell (a shared group using it
        # gets written out cell by cell)
        k = eval(arg.replace('ROW()', str(host_row)).replace('INT(', '_floor('), {'_floor': math.floor, '__builtins__': {}})
        return r1 + int(k) - 1, False
    raise Unhandled(f'INDEX position {arg!r}')


def _end(t, host, host_row, names):
    """one end of a range: (sheet, col, row, moves, area or None)"""
    if t.startswith('INDEX('):
        a = split_args(t[6:-1])
        if len(a) != 2:
            raise Unhandled(f'INDEX with {len(a)} arguments: {t}')
        area = _area(a[0], names, host)
        r, moves = _pos(a[1], host_row, area)
        return area[0], area[1], r, moves, area
    m = REF_RE.fullmatch(t)
    if not m:
        raise Unhandled(f'range end {t!r}')
    sh = (m.group(1) or '').replace("''", "'") or m.group(2) or host
    return sh, col_n(m.group(4)), int(m.group(6)), not m.group(5), None


def _range(left, right, host, host_row, names):
    ls, lc, lr, lm, la = _end(left, host, host_row, names)
    rs, rc, rr, rm, ra = _end(right, host, host_row, names)
    if (ls, lc) != (rs, rc):
        raise Unhandled(f'{left}:{right} spans two columns or sheets')
    if la and ra and la[4] and la[4] == ra[4] and (lr, rr) == (la[2], la[3]):
        return la[4]                                   # the whole named column
    pre = '' if ls == host else quote_sheet(ls) + '!'  # one sheet prefix for the whole range
    a = f'${col_l(lc)}{"" if lm else "$"}{lr}' if la else left.split('!')[-1]
    b = f'${col_l(rc)}{"" if rm else "$"}{rr}' if ra else right.split('!')[-1]
    return pre + a + ':' + b


# voucher sections (记账凭证, 凭证汇总): ids and keys are unique to their own section, so the whole column finds the
# same entry and sums the same lines
SECTION_MATCH = re.compile(r'MATCH\(([^,()]+),INDEX\((分录[^,()]+),(\$?P\$?\d+)\):INDEX\(\2,(\$?Q\$?\d+)\),0\)\+\3-1')
SECTION_AREA = re.compile(r'INDEX\((分录[^,()]+),\$?P\$?\d+\):INDEX\(\1,\$?Q\$?\d+\)')


def rewrite(text, host, host_row, names):
    """text: formula without '='"""
    if 'INDEX(' not in text or ':' not in text:
        return text
    text = SECTION_MATCH.sub(r'MATCH(\1,\2,0)', text)
    text = SECTION_AREA.sub(r'\1', text)
    for _ in range(1000):
        hit = None
        for st, en in index_calls(text):
            if en < len(text) and text[en] == ':':
                hit = ('L', st, en)
                break
            if st > 0 and text[st - 1] == ':':
                hit = ('R', st, en)
                break
        if not hit:
            return text
        side, st, en = hit
        if side == 'L':
            left, rest = text[st:en], text[en + 1:]
            if rest.startswith('INDEX('):
                right = rest[:next(e for s, e in index_calls(rest) if s == 0)]
            else:
                m = REF_RE.match(rest)
                if not m:
                    raise Unhandled(f'right side of {left}: {rest[:30]}')
                right = m.group(0)
            a_st, a_en = st, en + 1 + len(right)
        else:
            right = text[st:en]
            m = LEFT_REF_RE.search(text[:st])
            if not m:
                raise Unhandled(f'left side of {right}')
            left = m.group(0)[:-1]
            a_st, a_en = m.start(), en
        text = text[:a_st] + _range(left, right, host, host_row, names) + text[a_en:]
    raise Unhandled('too many INDEX ranges')


def has_index_range(text):
    return any((en < len(text) and text[en] == ':') or (st > 0 and text[st - 1] == ':')
               for st, en in index_calls(text))


SHIFT_RE = re.compile(r'"(?:[^"]|"")*"|\'(?:[^\']|\'\')*\'|(?<![\w.$一-鿿])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(一-鿿])')


def shift(text, drow, dcol):
    """the formula as it reads drow rows / dcol columns further on (relative references move, $ ones stay).
    openpyxl's Translator misses the start of a range like $AI6:INDEX(...), so this does it by hand."""
    def one(m):
        if m.group(2) is None:
            return m.group(0)                          # a string or a quoted sheet name
        c, r = m.group(2), int(m.group(4))
        if not m.group(1):
            c = col_l(col_n(c) + dcol)
        if not m.group(3):
            r += drow
        return f'{m.group(1)}{c}{m.group(3)}{r}'
    return SHIFT_RE.sub(one, text)


def _translate(text, origin, dest):
    oc, orow = re.match(r'([A-Z]+)(\d+)', origin).groups()
    dc, drow = re.match(r'([A-Z]+)(\d+)', dest).groups()
    return shift(text, int(drow) - int(orow), col_n(dc) - col_n(oc))


def _set_f(m, fm, new_f):
    """the cell match m with its <f> (match fm inside the cell's inner xml) replaced by new_f"""
    whole, inner = m.group(0), m.group(4)
    start = whole.index('>') + 1
    return whole[:start] + inner[:fm.start()] + new_f + inner[fm.end():] + whole[start + len(inner):]


def rewrite_sheet(xml, host, names, extra=None):
    """rewrite every formula of one sheet part. extra(text, col, row) -> text does sheet-specific edits after the
    INDEX rewrite. Drops ca="1" everywhere. A shared-formula group whose children would no longer follow from the
    rewritten master (the block start moved, say) is written out cell by cell."""
    def new_text(old, col, row):
        t = rewrite(old, host, row, names)
        return extra(t, col, row) if extra else t

    masters = {}                                       # si -> (address, old text)
    for m in CELL_RE.finditer(xml):
        fm = F_RE.search(m.group(4) or '')
        if fm and 't="shared"' in fm.group(1) and fm.group(2):
            si = re.search(r'si="(\d+)"', fm.group(1)).group(1)
            masters[si] = (m.group(1) + m.group(2), unesc(fm.group(2)))
    new_master = {si: new_text(old, re.match(r'[A-Z]+', a).group(), int(re.search(r'\d+', a).group()))
                  for si, (a, old) in masters.items()}

    explode, own = set(), {}                           # own[(si, address)] = that cell's own rewritten text
    for m in CELL_RE.finditer(xml):
        fm = F_RE.search(m.group(4) or '')
        if not fm or 't="shared"' not in fm.group(1) or fm.group(2):
            continue
        si = re.search(r'si="(\d+)"', fm.group(1)).group(1)
        addr, old = masters[si]
        if new_master[si] == old:
            continue                                   # untouched group: children follow as before
        dest = m.group(1) + m.group(2)
        want = new_text(_translate(old, addr, dest), m.group(1), int(m.group(2)))
        own[(si, dest)] = want
        if _translate(new_master[si], addr, dest) != want:
            explode.add(si)
    for si in explode:
        own[(si, masters[si][0])] = new_master[si]

    stats = {'formulas': 0, 'changed': 0, 'ca': 0, 'groups_exploded': len(explode)}

    def fix(m):
        if m.group(4) is None:
            return m.group(0)
        fm = F_RE.search(m.group(4))
        if not fm:
            return m.group(0)
        fattrs, ftext = fm.group(1), fm.group(2)
        stats['formulas'] += 1
        if 'ca="1"' in fattrs:
            stats['ca'] += 1
            fattrs = fattrs.replace(' ca="1"', '')
        addr = m.group(1) + m.group(2)
        if 't="shared"' in fattrs:
            si = re.search(r'si="(\d+)"', fattrs).group(1)
            if si in explode:
                stats['changed'] += 1
                return _set_f(m, fm, f'<f>{esc(own[(si, addr)])}</f>')
            if ftext is None:
                return _set_f(m, fm, f'<f{fattrs}/>')
            if new_master[si] != unesc(ftext):
                stats['changed'] += 1
            return _set_f(m, fm, f'<f{fattrs}>{esc(new_master[si])}</f>')
        if ftext is None:
            return _set_f(m, fm, f'<f{fattrs}/>')
        old = unesc(ftext)
        new = new_text(old, m.group(1), int(m.group(2)))
        if new != old:
            stats['changed'] += 1
        return _set_f(m, fm, f'<f{fattrs}>{esc(new)}</f>')

    xml = CELL_RE.sub(fix, xml)
    return xml, stats
