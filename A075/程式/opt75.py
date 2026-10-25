"""opt75.py <in.xlsx> <out.xlsx>: rewrite every range built with INDEX into a plain range and drop the
"calculate always" flags, at the XML level (nothing else in the file changes). Prints what it did per sheet."""
import sys
import time

from idx75 import Unhandled, has_index_range, rewrite_sheet
from xml75 import CELL_RE, F_RE, Pkg, unesc


def optimize(pkg, extra=None, only=None, quiet=False):
    """extra: {sheet: f(text, col, row) -> text} for sheet-specific edits"""
    names = pkg.name_ranges()
    total = {'formulas': 0, 'changed': 0, 'ca': 0, 'groups_exploded': 0}
    for sh in pkg.sheets:
        if only and sh not in only:
            continue
        t0 = time.time()
        try:
            xml, st = rewrite_sheet(pkg.sheet_xml(sh), sh, names, (extra or {}).get(sh))
        except Unhandled as e:
            raise Unhandled(f'{sh}: {e}')
        pkg.set_sheet_xml(sh, xml)
        for k in total:
            total[k] += st[k]
        if not quiet and (st['changed'] or st['ca']):
            print(f'  {sh:10s} formulas {st["formulas"]:7d}  rewritten {st["changed"]:6d}  ca dropped {st["ca"]:7d}'
                  f'  groups written out {st["groups_exploded"]:3d}  ({time.time() - t0:.1f}s)')
    # whole workbook: also say a calc chain is stale (it lists cells; Excel rebuilds it when it is missing)
    return total


def leftovers(pkg):
    """formulas that still hold an INDEX range, or a ca flag"""
    out = []
    for sh in pkg.sheets:
        for m in CELL_RE.finditer(pkg.sheet_xml(sh)):
            fm = F_RE.search(m.group(4) or '')
            if not fm:
                continue
            if 'ca="1"' in fm.group(1) or (fm.group(2) and has_index_range(unesc(fm.group(2)))):
                out.append(f'{sh}!{m.group(1)}{m.group(2)}')
    return out


if __name__ == '__main__':
    p = Pkg(sys.argv[1])
    t = optimize(p)
    print('total', t)
    left = leftovers(p)
    print('left over:', len(left), left[:20])
    p.save(sys.argv[2])
