"""write_caches(book, {1: values of the first linked book, 2: ...}) : store the last known values of every linked cell inside the book,
so it opens with figures even before the links are updated.  values = {sheet: {(row, col): value}} from vals()"""
import re, zipfile, shutil, os, sys
from xml.sax.saxutils import escape
from html import unescape
from collections import defaultdict
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
R1 = re.compile(r"(?:'\[(\d+)\]([^']+)'|\[(\d+)\]([\w一-鿿]+))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")


def used(path):
    out = defaultdict(lambda: defaultdict(set))
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet') or n == 'xl/workbook.xml':
                t = z.read(n).decode('utf8')
                if '[' not in t:
                    continue
                for f in re.findall(r'<(?:f|definedName)[^>]*>([^<]*\[\d+\][^<]*)</', t):
                    for a, b, c, d, c1, r1, c2, r2 in R1.findall(unescape(f)):
                        s = out[int(a or c)][b or d]
                        if c2:
                            for r in range(int(r1), int(r2) + 1):
                                for k in range(CI(c1), CI(c2) + 1):
                                    s.add((r, k))
                        else:
                            s.add((int(r1), CI(c1)))
    return out


def write_caches(path, values):
    u = used(path)
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as z, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as o:
        for it in z.infolist():
            b = z.read(it.filename)
            m = re.fullmatch(r'xl/externalLinks/externalLink(\d+)\.xml', it.filename)
            if m:
                k = int(m[1]); V = values[k]
                names = [unescape(x) for x in re.findall(r'<sheetName val="([^"]*)"', b.decode('utf8'))]
                miss = set(u[k]) - set(names)
                assert not miss, ('link', k, 'has no sheet', miss)
                p = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"><sheetNames>']
                p += [f'<sheetName val="{escape(n, {chr(34): "&quot;"})}"/>' for n in names]
                p.append('</sheetNames><sheetDataSet>')
                for i, n in enumerate(names):
                    d = V.get(n, {})
                    rows = defaultdict(list)
                    for (r, c) in u[k].get(n, ()):
                        if (r, c) in d:
                            rows[r].append(c)
                    if not rows:
                        p.append(f'<sheetData sheetId="{i}"/>'); continue
                    p.append(f'<sheetData sheetId="{i}">')
                    for r in sorted(rows):
                        p.append(f'<row r="{r}">')
                        for c in sorted(rows[r]):
                            v = d[(r, c)]
                            if isinstance(v, bool): t, x = ' t="b"', str(int(v))
                            elif isinstance(v, (int, float)): t, x = '', repr(int(v) if float(v).is_integer() else v)
                            elif v.startswith('#') and v.rstrip('!?').isupper() and v[1:2].isalpha(): t, x = ' t="e"', v
                            else: t, x = ' t="str"', escape(v)
                            p.append(f'<cell r="{CL(c)}{r}"{t}><v>{x}</v></cell>')
                        p.append('</row>')
                    p.append('</sheetData>')
                p.append('</sheetDataSet></externalBook></externalLink>')
                b = ''.join(p).encode('utf8')
            o.writestr(it, b)
    shutil.move(tmp, path)
    return {k: sum(map(len, s.values())) for k, s in u.items()}


if __name__ == '__main__':
    from vals import vals
    a = sys.argv[1]
    print(os.path.basename(a), '链接缓存', write_caches(a, {i + 1: vals(b) for i, b in enumerate(sys.argv[2:])}))
