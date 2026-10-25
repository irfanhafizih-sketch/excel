"""check75.py <her entry book> <her report book> <output folder of build75.py>

Checks the three new books against her two:
  - every value of the report book is the same as before, except texts that carry an account's new name and what
    follows from the new order of the accounts (listed by sheet so they can be looked at)
  - the cash sheet in the fund book gives the same values as it did in the entry book (same renames)
  - the entry book's other sheets give the same values
  - no formula is flagged "calculate always", none builds a range with INDEX, every name used is defined, no new errors
"""
import os
import pickle
import re
import sys
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from calc75 import LO, compare, merge_external, read_sheet
from idx75 import has_index_range
from layout75 import ACCOUNTS, CASH, CASH_SHEET, ENTRY, REPORT
from xml75 import CELL_RE, F_RE, Pkg, check_shared, col_l, unesc

RENAMES = [(a['name'], a['old']) for a in ACCOUNTS if a.get('old') and a['old'] != a['name']]


def back(v):
    """a new value with the old account names"""
    if isinstance(v, str):
        for new, old in RENAMES:
            v = v.replace(new, old)
    return v


def baseline(entry_in, report_in, work):
    path = os.path.join(work, 'baseline.pkl')
    if os.path.exists(path):
        return pickle.load(open(path, 'rb'))
    lo = LO()
    try:
        doc, _ = lo.open(entry_in)
        doc.calculateAll()
        e_all, e_f = {}, {}
        for sh in doc.Sheets.ElementNames:
            s = doc.Sheets.getByName(sh)
            e_all[sh] = read_sheet(s, formulas_only=False)
            e_f[sh] = read_sheet(s)
            for k, v in e_f[sh].items():
                if v != '':
                    e_all[sh][k] = v
        doc.close(True)
        p = Pkg(report_in)
        merge_external(p, {1: e_all})
        p.save(os.path.join(work, 'merged_baseline.xlsx'))
        r_f, _ = lo.values(os.path.join(work, 'merged_baseline.xlsx'))
        r_f = {k: v for k, v in r_f.items() if not k.startswith('X1_')}
    finally:
        lo.close()
    b = dict(entry=e_f, entry_all=e_all, report=r_f)
    pickle.dump(b, open(path, 'wb'))
    return b


def same(x, y):
    if isinstance(x, float) and isinstance(y, float):
        return abs(x - y) <= 1e-6 * max(1.0, abs(x), abs(y))
    return x == y or back(y) == x


def keyed(vals, first, keycol=1):
    """{key: {col: value}} of the rows from `first` on, keyed by the (old-named) value in keycol"""
    rows = {}
    for (r, c), v in vals.items():
        if r >= first:
            rows.setdefault(r, {})[c] = v
    return {back(cols[keycol]) if isinstance(cols[keycol], str) else cols[keycol]: cols
            for cols in rows.values() if cols.get(keycol) not in (None, '')}


def classify(diffs):
    """(differences explained by the renamed accounts, the rest)"""
    ren, rest = [], []
    for d in diffs:
        (ren if back(d[3]) == d[2] else rest).append(d)
    return ren, rest


def structure(path):
    """problems in one book: ca flags, INDEX ranges, shared formulas without master, undefined names"""
    p = Pkg(path)
    names = {n for n, ls, t in p.defined_names()}
    out = []
    funcs = set()
    for sh in p.sheets:
        x = p.sheet_xml(sh)
        check_shared(x, sh)
        if 'ca="1"' in x:
            out.append(f'{sh}: ca="1" left')
        for m in CELL_RE.finditer(x):
            fm = F_RE.search(m.group(4) or '')
            if not fm or not fm.group(2):
                continue
            t = unesc(fm.group(2))
            if has_index_range(t):
                out.append(f'{sh}!{m.group(1)}{m.group(2)}: INDEX range')
            body = re.sub(r'"(?:[^"]|"")*"', '""', t)
            body = re.sub(r"'(?:[^']|'')*'!", '', body)
            body = re.sub(r'\[\d+\][^!]*!', '', body)
            for tok in re.findall(r'(?<![\w.$!一-鿿])([A-Za-z_一-鿿][\w.一-鿿]*)(?![\w($!一-鿿])', body):
                if re.fullmatch(r'\$?[A-Z]{1,3}\$?\d+', tok) or tok in ('TRUE', 'FALSE'):
                    continue
                if tok not in names:
                    out.append(f'{sh}!{m.group(1)}{m.group(2)}: name {tok} not defined')
    return out


def main(entry_in, report_in, out):
    work = os.path.join(out, '_work')
    new = pickle.load(open(os.path.join(work, 'values.pkl'), 'rb'))
    base = baseline(entry_in, report_in, work)
    ok = True

    print('== report book: new values vs her book (same entry data, LibreOffice)')
    keyed_sheets = {'科目余额表': 7}             # sorted by subject code: the new subjects push rows down
    for sh, first in keyed_sheets.items():
        a, b = keyed(base['report'][sh], first), keyed(new['report'][sh], first)
        d = [(k, col_l(c), a[k].get(c, ''), b.get(k, {}).get(c, '')) for k in a for c in set(a[k]) | set(b.get(k, {}))
             if not same(a[k].get(c, ''), b.get(k, {}).get(c, ''))]
        extra = sorted(set(b) - set(a))
        nonzero = [k for k in extra if any(isinstance(v, float) and v != 0 and c not in (4, 17, 25) for c, v in b[k].items())]
        print(f'   {sh}: {len(a)} subjects compared by code, {len(d)} differ; new rows {extra}, with amounts {nonzero}')
        ok &= not d and not nonzero
    diffs = compare({k: v for k, v in base['report'].items() if k not in keyed_sheets},
                    {k: v for k, v in new['report'].items() if k not in keyed_sheets})
    ren, rest = classify(diffs)
    n = sum(len(v) for v in new['report'].values())
    print(f'   {n} formula cells compared: {len(diffs)} differ; {len(ren)} only by the new account names')
    by = Counter(d[0] for d in rest)
    print('   other differences by sheet:', dict(by))
    show = defaultdict(list)
    for d in rest:
        if len(show[d[0]]) < 6:
            show[d[0]].append(d)
    for sh, ds in show.items():
        for d in ds:
            print('     ', d[0], d[1], repr(d[2])[:70], '->', repr(d[3])[:70])

    print('== fund book cash sheet vs the cash sheet of her entry book')
    old = {CASH_SHEET: base['entry'][CASH_SHEET]}
    diffs = compare(old, {CASH_SHEET: new['cash'][CASH_SHEET]})
    ren, rest = classify(diffs)
    print(f'   {sum(len(v) for v in old.values())} cells: {len(diffs)} differ; {len(ren)} only by the new account names')
    by_col = Counter(re.match(r'[A-Z]+', d[1]).group() for d in rest)
    print('   other differences by column:', dict(by_col))
    for d in rest[:8]:
        print('     ', d)

    print('== entry book: other sheets')
    gone = {CASH_SHEET}
    diffs = compare({k: v for k, v in base['entry'].items() if k not in gone}, new['entry'])
    by = Counter(d[0] for d in diffs)
    print('   differences by sheet:', dict(by))
    for d in diffs[:12]:
        print('     ', d)

    print('== account balances: fund book 资金账户 vs her 基础资料')
    old_b = base['entry']['基础资料']
    new_b = new['cash']['资金账户']
    old_names = {old_b.get((r, 5)): r for r in range(5, 25)} if False else None
    eo = base['entry_all']['基础资料']
    ca = new['cash_all']['资金账户']
    for r in range(5, 25):
        name = ca.get((r, 5))
        if not name:
            continue
        o = next((a.get('old') for a in ACCOUNTS if a['name'] == name), None)
        ro = next((k for k in range(5, 25) if eo.get((k, 5)) == o), None)
        ob = (eo.get((ro, 11)), eo.get((ro, 12))) if ro else (None, None)
        nb = (ca.get((r, 11)), ca.get((r, 12)))
        print(f'   {name:20s} now {nb[0]!s:>18} / {nb[1]!s:>18}   before ({o}) {ob[0]!s:>18} / {ob[1]!s:>18}')

    print('== structure')
    for f in (ENTRY, CASH, REPORT):
        probs = structure(os.path.join(out, f))
        print(f'   {f}: {len(probs)} problems', probs[:8])
        ok &= not probs
    errs = Counter()
    for book in ('entry', 'cash', 'report'):
        for sh, vals in new[book].items():
            for k, v in vals.items():
                if isinstance(v, str) and v.startswith('#'):
                    errs[(book, sh, v)] += 1
    old_errs = Counter()
    for sh, vals in base['report'].items():
        for k, v in vals.items():
            if isinstance(v, str) and v.startswith('#'):
                old_errs[('report', sh, v)] += 1
    print('   error values now:', dict(errs))
    print('   error values before (report):', dict(old_errs))
    return ok


if __name__ == '__main__':
    main(*sys.argv[1:4])
