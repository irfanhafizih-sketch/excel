"""Turn filled-down formulas into Excel shared formulas (one master cell per run, the other cells only point at it), after the
values have been written in: the books get much smaller and open faster in Excel / WPS. A run is a stretch of consecutive
rows in one column whose formula is exactly the master's formula moved down (checked with openpyxl's Translator), so the
formulas stay the same. usage: shared.py <book.xlsx> ...  (rewrites the files in place)"""
import re
import shutil
import sys
import zipfile
from xml.sax.saxutils import escape, unescape
from openpyxl.formula.translate import Translator

CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*)><f>([^<]*)</f>(<v>[^<]*</v>)?</c>')
UNESC = {'&quot;': '"', '&apos;': "'"}
ENT = re.compile(r'&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);')
NAMED = {'amp': '&', 'lt': '<', 'gt': '>', 'quot': '"', 'apos': "'"}


def _text(s):
    """the formula text of a <f> element: named entities and numeric character references (a book openpyxl saved without
    the values written back keeps Chinese names as &#25552; …: compared as they are, no column of such formulas was shared)"""
    def one(m):
        e = m.group(1)
        if e[0] != '#':
            return NAMED[e]
        return chr(int(e[2:], 16)) if e[1] in 'xX' else chr(int(e[1:]))
    return ENT.sub(one, s)


def _runs(cells):
    """cells: [(row, formula)] of one column in row order -> {row: (si_master_row, is_master, end_row)}"""
    out = {}
    i = 0
    while i < len(cells):
        r0, f0 = cells[i]
        tr = None
        j = i + 1
        while j < len(cells) and cells[j][0] == cells[j - 1][0] + 1:
            if tr is None:
                try:
                    tr = Translator('=' + f0, origin=f'A{r0}')
                except Exception:
                    break
            try:
                want = tr.translate_formula(f'A{cells[j][0]}')[1:]
            except Exception:
                break
            if want != cells[j][1]:
                break
            j += 1
        if j - i >= 2:
            for k in range(i, j):
                out[cells[k][0]] = (r0, k == i, cells[j - 1][0])
        i = j
    return out


EXT = re.compile(r"\[\d+\]")          # a direct reference into another workbook ('[1]sheet'!$A$1)


def share_sheet(xml):
    found = defaultdict_list()
    for m in CELL.finditer(xml):
        f = _text(m.group(4))
        if EXT.search(f):
            # LibreOffice cannot resolve an external reference inside a shared formula (it reads #REF!): keep these cells as
            # they are, even when several rows in a row hold the same formula (A102 甲公司: the 7 slots of one 委外加工 row)
            continue
        found[m.group(1)].append((int(m.group(2)), f))
    plan = {}
    si = 0
    ids = {}
    for col, cells in found.items():
        cells.sort()
        for row, (r0, master, r1) in _runs(cells).items():
            if (col, r0) not in ids:
                ids[(col, r0)] = si
                si += 1
            plan[(col, row)] = (ids[(col, r0)], master, f'{col}{r0}:{col}{r1}')

    def rep(m):
        key = (m.group(1), int(m.group(2)))
        if key not in plan:
            return m.group(0)
        n, master, ref = plan[key]
        v = m.group(5) or ''
        if master:
            return f'<c r="{m.group(1)}{m.group(2)}"{m.group(3)}><f t="shared" ref="{ref}" si="{n}">{m.group(4)}</f>{v}</c>'
        return f'<c r="{m.group(1)}{m.group(2)}"{m.group(3)}><f t="shared" si="{n}"/>{v}</c>'
    return CELL.sub(rep, xml), si, len(plan)


def defaultdict_list():
    from collections import defaultdict
    return defaultdict(list)


def share(path):
    tmp = path + '.tmp'
    stats = {}
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith('xl/worksheets/sheet') and item.filename.endswith('.xml'):
                xml, groups, cells = share_sheet(data.decode('utf-8'))
                stats[item.filename] = (groups, cells)
                data = xml.encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, path)
    return stats


if __name__ == '__main__':
    for p in sys.argv[1:]:
        print(p, share(p))
