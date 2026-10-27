"""External links: register a link to another book, list the cells formulas read through it, and write its cache
(the values Excel / WPS show before the link is updated)."""
import re

from xml76 import CELL_RE, F_RE, col_l, col_n, esc, unesc

REL_EXT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink'
REL_EXTPATH = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath'
CT_EXT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

EXT_REF = re.compile(r"(?:'\[(\d+)\]((?:[^']|'')+)'|\[(\d+)\]([^!'\s(),:\[\]]+))!(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?")


def link_files(pkg):
    """[(n, part, target file)] in the order of <externalReferences> (n = the number used in formulas)"""
    wb = pkg.text('xl/workbook.xml')
    out = []
    for i, rid in enumerate(re.findall(r'<externalReference [^>]*?r:id="([^"]+)"[^>]*/>', wb), 1):
        part = 'xl/' + pkg.rel_target[rid].lstrip('/').replace('xl/', '')
        rels = pkg.text(part.replace('externalLinks/', 'externalLinks/_rels/') + '.rels')
        out.append((i, part, unesc(re.search(r'Target="([^"]+)"', rels).group(1))))
    return out


def add_link(pkg, target):
    """register a new external link to `target` (a file name next to this book); returns its number"""
    k = 1
    while f'xl/externalLinks/externalLink{k}.xml' in pkg.parts:
        k += 1
    part = f'xl/externalLinks/externalLink{k}.xml'
    pkg.parts[part] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink xmlns="{NS}">'
                       f'<externalBook xmlns:r="{NS_R}" r:id="rId1"><sheetNames/></externalBook></externalLink>').encode()
    pkg.parts[f'xl/externalLinks/_rels/externalLink{k}.xml.rels'] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{REL_EXTPATH}" Target="{esc(target)}" TargetMode="External"/></Relationships>').encode()
    rels = pkg.text('xl/_rels/workbook.xml.rels')
    n = 1
    while f'Id="rIdL{n}"' in rels:
        n += 1
    rid = f'rIdL{n}'
    rels = rels.replace('</Relationships>', f'<Relationship Id="{rid}" Type="{REL_EXT}" Target="externalLinks/externalLink{k}.xml"/></Relationships>')
    pkg.set_text('xl/_rels/workbook.xml.rels', rels)
    ct = pkg.text('[Content_Types].xml')
    ct = ct.replace('</Types>', f'<Override PartName="/{part}" ContentType="{CT_EXT}"/></Types>')
    pkg.set_text('[Content_Types].xml', ct)
    wb = pkg.text('xl/workbook.xml')
    if '<externalReferences>' in wb:
        wb = wb.replace('</externalReferences>', f'<externalReference r:id="{rid}"/></externalReferences>')
    else:
        wb = wb.replace('</sheets>', f'</sheets><externalReferences><externalReference r:id="{rid}"/></externalReferences>')
    pkg.set_text('xl/workbook.xml', wb)
    pkg._load_sheet_map()
    return len(re.findall(r'<externalReference ', wb))


def referenced(pkg, n):
    """{sheet: set((row, col))} of every cell read through link n (ranges expanded)"""
    out = {}

    def add(sheet, a, b):
        ca, ra = re.match(r'\$?([A-Z]+)\$?(\d+)', a).groups()
        cb, rb = re.match(r'\$?([A-Z]+)\$?(\d+)', b or a).groups()
        s = out.setdefault(sheet, set())
        for r in range(min(int(ra), int(rb)), max(int(ra), int(rb)) + 1):
            for c in range(min(col_n(ca), col_n(cb)), max(col_n(ca), col_n(cb)) + 1):
                s.add((r, c))
    texts = []
    for sh in pkg.sheets:
        for m in CELL_RE.finditer(pkg.sheet_xml(sh)):
            fm = F_RE.search(m.group(4) or '')
            if fm and fm.group(2) and '[' in fm.group(2):
                texts.append(unesc(fm.group(2)))
    for _, _, t in pkg.defined_names():
        texts.append(t)
    for t in texts:
        for m in EXT_REF.finditer(t):
            k = int(m.group(1) or m.group(3))
            if k == n:
                add((m.group(2) or m.group(4)).replace("''", "'"), m.group(5), m.group(6))
    return out


def write_cache(pkg, n, sheet_names, values, refs):
    """fill link n's cache: sheet_names = the other book's sheets in order, values = {sheet: {(r, c): v}},
    refs = referenced(pkg, n)"""
    part = None
    for k, p, _ in link_files(pkg):
        if k == n:
            part = p
    x = pkg.text(part)
    out = ['<sheetNames>' + ''.join(f'<sheetName val="{esc(s)}"/>' for s in sheet_names) + '</sheetNames><sheetDataSet>']
    for i, sh in enumerate(sheet_names):
        cells = sorted(refs.get(sh, ()))
        vals = values.get(sh, {})
        rows = {}
        for r, c in cells:
            v = vals.get((r, c))
            if v is None or v == '':
                continue
            rows.setdefault(r, []).append((c, v))
        if not rows:
            out.append(f'<sheetData sheetId="{i}"/>')
            continue
        out.append(f'<sheetData sheetId="{i}">')
        for r in sorted(rows):
            out.append(f'<row r="{r}">')
            for c, v in sorted(rows[r]):
                a = f'{col_l(c)}{r}'
                if isinstance(v, bool):
                    out.append(f'<cell r="{a}" t="b"><v>{int(v)}</v></cell>')
                elif isinstance(v, (int, float)):
                    out.append(f'<cell r="{a}"><v>{repr(float(v)) if isinstance(v, float) else v}</v></cell>')
                elif isinstance(v, str) and re.fullmatch(r'#(N/A|VALUE!|REF!|DIV/0!|NAME\?|NUM!|NULL!)', v):
                    out.append(f'<cell r="{a}" t="e"><v>{v}</v></cell>')
                else:
                    out.append(f'<cell r="{a}" t="str"><v>{esc(str(v))}</v></cell>')
            out.append('</row>')
        out.append('</sheetData>')
    out.append('</sheetDataSet>')
    new = ''.join(out)
    x = re.sub(r'<sheetNames>.*?</sheetDataSet>|<sheetNames>.*?</sheetNames>|<sheetNames/>', lambda m: new, x, count=1, flags=re.S)
    pkg.set_text(part, x)
