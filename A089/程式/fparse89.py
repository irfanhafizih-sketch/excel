"""fparse89.py: rewrite function calls inside formula text. rewrite_formula(f, R) walks formula f (without the "=") and, innermost
first, offers every SUMIFS / SUMIF / COUNTIFS / COUNTIF call to R.expand(func, args); a string it returns replaces the call (None keeps
it). Strings and quoted sheet names are copied as they are. ledger89d._Guard uses it to put IF(flag=1, …, 0) around the conditional
sums of a party that has no rows in that table."""
import re

FUNCS = {'SUMIFS', 'SUMIF', 'COUNTIFS', 'COUNTIF'}


def _split_args(s):
    """top-level comma split of an argument list (strings, quoted sheet names and brackets respected)"""
    out, depth, cur, i, n = [], 0, [], 0, len(s)
    while i < n:
        ch = s[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if s[j] == '"':
                    if j + 1 < n and s[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            cur.append(s[i:j + 1])
            i = j + 1
            continue
        if ch == "'":
            j = i + 1
            while j < n:
                if s[j] == "'":
                    if j + 1 < n and s[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            cur.append(s[i:j + 1])
            i = j + 1
            continue
        if ch in '({':
            depth += 1
        elif ch in ')}':
            depth -= 1
        if ch == ',' and depth == 0:
            out.append(''.join(cur))
            cur = []
        else:
            cur.append(ch)
        i += 1
    out.append(''.join(cur))
    return out


_FN = re.compile(r'(?<![A-Za-z0-9_.])([A-Za-z_][A-Za-z0-9_.]*)\(')


def rewrite_formula(f, B):
    """rewrite every eligible call in formula text f (innermost first)"""
    out = []
    i, n = 0, len(f)
    while i < n:
        ch = f[i]
        if ch == '"':                                   # copy a string literal as it is
            j = i + 1
            while j < n:
                if f[j] == '"':
                    if j + 1 < n and f[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            out.append(f[i:j + 1])
            i = j + 1
            continue
        if ch == "'":
            j = i + 1
            while j < n:
                if f[j] == "'":
                    if j + 1 < n and f[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            out.append(f[i:j + 1])
            i = j + 1
            continue
        m = _FN.match(f, i)
        if m and (i == 0 or not (f[i - 1].isalnum() or f[i - 1] in '_.')):
            func = m.group(1)
            # find the matching parenthesis
            j, depth = m.end(), 1
            while j < n and depth:
                c2 = f[j]
                if c2 == '"':
                    k = j + 1
                    while k < n:
                        if f[k] == '"':
                            if k + 1 < n and f[k + 1] == '"':
                                k += 2
                                continue
                            break
                        k += 1
                    j = k + 1
                    continue
                if c2 == "'":
                    k = j + 1
                    while k < n and f[k] != "'":
                        k += 1
                    j = k + 1
                    continue
                if c2 == '(':
                    depth += 1
                elif c2 == ')':
                    depth -= 1
                j += 1
            inner = f[m.end():j - 1]
            inner2 = rewrite_formula(inner, B)
            if func.upper() in FUNCS:
                args = _split_args(inner2)
                ex = B.expand(func.upper(), args)
                if ex is not None:
                    out.append(ex)
                    i = j
                    continue
            out.append(f'{func}({inner2})')
            i = j
            continue
        out.append(ch)
        i += 1
    return ''.join(out)
