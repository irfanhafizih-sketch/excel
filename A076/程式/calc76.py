"""Compute every formula of linked books with LibreOffice, without relying on its slow external-link updates.

merge_external(pkg, sources)  a copy of a book in which each '[n]表名!A1' reference points at a local value sheet
                              'Xn_表名' (filled from sources[n]), so one LibreOffice recalculation gives exactly what the
                              linked books would show once their links are updated
LO().values(path)             open, calculateAll, and read back {sheet: {(row, col): value}} for every formula cell
                              (numbers as float, text as str, errors as '#N/A' etc.), plus the load / recalc times
"""
import os
import re
import time

from xml76 import CT_WS, F_RE, CELL_RE, Pkg, REL_WS, col_l, esc, quote_sheet, unesc

LO_ERR = {532: '#DIV/0!', 32767: '#N/A', 519: '#VALUE!', 524: '#REF!', 525: '#NAME?', 503: '#NUM!', 502: '#VALUE!',
          504: '#VALUE!', 511: '#VALUE!', 522: '#VALUE!', 523: '#NUM!', 539: '#VALUE!'}

NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'   # openpyxl books declare it per sheet
EXT_RE = re.compile(r"'\[(\d+)\]((?:[^']|'')+)'!|\[(\d+)\]([^!'\s(),:\[\]]+)!")


def value_sheet_xml(values):
    """a worksheet holding plain values: {(row, col): value}"""
    rows = {}
    for (r, c), v in values.items():
        if v is None or v == '':
            continue
        rows.setdefault(r, []).append((c, v))
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           f'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>']
    for r in sorted(rows):
        out.append(f'<row r="{r}">')
        for c, v in sorted(rows[r]):
            a = f'{col_l(c)}{r}'
            if isinstance(v, bool):
                out.append(f'<c r="{a}" t="b"><v>{int(v)}</v></c>')
            elif isinstance(v, (int, float)):
                out.append(f'<c r="{a}"><v>{repr(float(v)) if isinstance(v, float) else v}</v></c>')
            elif isinstance(v, str) and v.startswith('#') and v in LO_ERR.values():
                out.append(f'<c r="{a}" t="e"><v>{v}</v></c>')
            else:
                out.append(f'<c r="{a}" t="inlineStr"><is><t xml:space="preserve">{esc(str(v))}</t></is></c>')
        out.append('</row>')
    out.append('</sheetData></worksheet>')
    return ''.join(out)


def _local(n, sheet):
    return quote_sheet(f'X{n}_{sheet}') + '!'


def _relocal(text):
    return EXT_RE.sub(lambda m: _local(m.group(1) or m.group(3), (m.group(2) or m.group(4)).replace("''", "'")), text)


def merge_external(pkg, sources):
    """sources: {n: {sheet: {(row, col): value}}}; modifies pkg in place"""
    used = set()
    for sh in list(pkg.sheets):
        xml = pkg.sheet_xml(sh)

        def fix(m):
            fm = F_RE.search(m.group(4) or '')
            if not fm or not fm.group(2) or '[' not in fm.group(2):
                return m.group(0)
            t = unesc(fm.group(2))
            for e in EXT_RE.finditer(t):
                used.add((int(e.group(1) or e.group(3)), (e.group(2) or e.group(4)).replace("''", "'")))
            whole, inner = m.group(0), m.group(4)
            start = whole.index('>') + 1
            new_inner = inner[:fm.start()] + f'<f{fm.group(1)}>{esc(_relocal(t))}</f>' + inner[fm.end():]
            return whole[:start] + new_inner + whole[start + len(inner):]
        pkg.set_sheet_xml(sh, CELL_RE.sub(fix, xml))
    wb = pkg.text('xl/workbook.xml')
    wb = re.sub(r'<definedName ([^>]*)>(.*?)</definedName>',
                lambda m: f'<definedName {m.group(1)}>{esc(_relocal(unesc(m.group(2))))}</definedName>', wb)
    wb = re.sub(r'<externalReferences>.*?</externalReferences>', '', wb, flags=re.S)
    rels = pkg.text('xl/_rels/workbook.xml.rels')
    rels = re.sub(r'<Relationship [^>]*externalLink[^>]*/>', '', rels)
    ct = pkg.text('[Content_Types].xml')
    ct = re.sub(r'<Override PartName="/xl/externalLinks/[^"]*"[^>]*/>', '', ct)
    for name in [n for n in pkg.parts if n.startswith('xl/externalLinks/') or n == 'xl/calcChain.xml']:
        del pkg.parts[name]
    ct = ct.replace('<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>', '')
    rels = re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', rels)
    sheet_id = max(int(x) for x in re.findall(r'<sheet [^>]*sheetId="(\d+)"', wb))
    k = 0
    for n, sheet in sorted(used):
        k += 1
        sheet_id += 1
        part = f'xl/worksheets/xsrc{k}.xml'
        pkg.parts[part] = value_sheet_xml(sources[n].get(sheet, {})).encode('utf-8')
        rid = f'rIdX{k}'
        rels = rels.replace('</Relationships>', f'<Relationship Id="{rid}" Type="{REL_WS}" Target="worksheets/xsrc{k}.xml"/></Relationships>')
        ct = ct.replace('</Types>', f'<Override PartName="/{part}" ContentType="{CT_WS}"/></Types>')
        wb = wb.replace('</sheets>', f'<sheet xmlns:r="{NS_R}" name="{esc(f"X{n}_{sheet}")}" sheetId="{sheet_id}" '
                                     f'state="hidden" r:id="{rid}"/></sheets>')
    pkg.set_text('xl/workbook.xml', wb)
    pkg.set_text('xl/_rels/workbook.xml.rels', rels)
    pkg.set_text('[Content_Types].xml', ct)
    pkg._load_sheet_map()
    return sorted(used)


class LO:
    def __init__(self):
        from linktest import Office
        self.office = Office()

    def open(self, path):
        t0 = time.time()
        doc = self.office.open(path, update=False)
        if doc is None:
            raise RuntimeError('LibreOffice could not open ' + path)
        return doc, time.time() - t0

    def values(self, path, sheets=None, keep_open=False):
        """{sheet: {(row, col): value}} of every formula cell after a full recalculation"""
        doc, t_load = self.open(path)
        t0 = time.time()
        doc.calculateAll()
        t_calc = time.time() - t0
        out = {}
        for sh in doc.Sheets.ElementNames:
            if sheets and sh not in sheets:
                continue
            out[sh] = read_sheet(doc.Sheets.getByName(sh))
        if keep_open:
            return out, (t_load, t_calc), doc
        doc.close(True)
        return out, (t_load, t_calc)

    def close(self):
        self.office.close()


def read_sheet(s, formulas_only=True):
    cur = s.createCursor()
    cur.gotoEndOfUsedArea(False)
    end = cur.getRangeAddress()
    if end.EndRow == 0 and end.EndColumn == 0 and s.getCellByPosition(0, 0).Type.value == 'EMPTY':
        return {}
    rng = s.getCellRangeByPosition(0, 0, end.EndColumn, end.EndRow)
    data = rng.getDataArray()
    out = {}
    if formulas_only:
        fcells = rng.queryContentCells(16)          # CellFlags.FORMULA
        for ra in fcells.getRangeAddresses():
            for r in range(ra.StartRow, ra.EndRow + 1):
                row = data[r]
                for c in range(ra.StartColumn, ra.EndColumn + 1):
                    out[(r + 1, c + 1)] = row[c]
    else:
        for r, row in enumerate(data):
            for c, v in enumerate(row):
                if v != '':
                    out[(r + 1, c + 1)] = v
    errs = rng.queryFormulaCells(4)                 # FormulaResult.ERROR
    for ra in errs.getRangeAddresses():
        for r in range(ra.StartRow, ra.EndRow + 1):
            for c in range(ra.StartColumn, ra.EndColumn + 1):
                code = s.getCellByPosition(c, r).getError()
                out[(r + 1, c + 1)] = LO_ERR.get(code, f'#ERR{code}')
    return out


def compare(a, b, tol=1e-6, skip=()):
    """differences between two {sheet: {(r, c): v}}: [(sheet, address, a, b)]"""
    diffs = []
    for sh in sorted(set(a) | set(b)):
        if sh in skip or sh.startswith('X1_') or sh.startswith('X2_'):
            continue
        va, vb = a.get(sh, {}), b.get(sh, {})
        for k in sorted(set(va) | set(vb)):
            x, y = va.get(k, ''), vb.get(k, '')
            if isinstance(x, float) and isinstance(y, float):
                if abs(x - y) <= tol * max(1.0, abs(x), abs(y)):
                    continue
            elif x == y:
                continue
            diffs.append((sh, f'{col_l(k[1])}{k[0]}', x, y))
    return diffs
