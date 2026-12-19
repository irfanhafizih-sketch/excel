"""The external link's cache in the report book: the values of every 录入本 cell the report book reads, as they are when the
books are built. Excel / WPS show and calculate with these when the link is not (or cannot be) updated, so the report book never
falls back to #REF! or 0 just because 录入本 was not opened or the link was not refreshed; updating the link replaces them.
write_cache(report_path, entry_path, entry_sheets, k=1) rewrites xl/externalLinks/externalLink<k>.xml for link [k] (blank cells
are left out: a cell missing from the cache is blank). A097: one book can have several links (报表本 [1] 资金台帐, [2] 工程合同)."""
import datetime as dt
import re
import shutil
import zipfile
from xml.sax.saxutils import escape

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL

def _qref(k):
    return re.compile(r"'\[%d\]((?:[^']|'')+)'!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?" % k)


def _uref(k):
    return re.compile(r"\[%d\]([^!'\s(),:\[\]&<>=+\-*/^]+)!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?" % k)
F_RE = re.compile(r'<f(?: [^>]*)?>([^<]*)</f>')
DN_RE = re.compile(r'<definedName [^>]*>([^<]*)</definedName>')
EPOCH = dt.datetime(1899, 12, 30)


def _unesc(s):
    return s.replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"').replace('&apos;', "'").replace('&amp;', '&')


def referenced(report_path, k=1, limits=None):
    """{entry sheet: set((row, col))} of every cell the report book's formulas and names read through link [k];
    limits {sheet: last row}: ranges are cut there (演唱会: the src_ names run to row 10000, the entry sheets are much shorter)"""
    out = {}
    limits = limits or {}
    tag = f'[{k}]'
    QREF, UREF = _qref(k), _uref(k)
    seen = set()

    def add(sheet, c1, r1, c2, r2):
        key = (sheet, c1, r1, c2, r2)
        if key in seen:
            return
        seen.add(key)
        s = out.setdefault(sheet, set())
        a, b = CI(c1), CI(c2 or c1)
        lo, hi = min(int(r1), int(r2 or r1)), max(int(r1), int(r2 or r1))
        hi = min(hi, limits.get(sheet, hi))
        for r in range(lo, hi + 1):
            for c in range(min(a, b), max(a, b) + 1):
                s.add((r, c))
    with zipfile.ZipFile(report_path) as z:
        texts = []
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                x = z.read(n).decode('utf-8')
                if tag in x:
                    texts.extend(_unesc(m.group(1)) for m in F_RE.finditer(x) if tag in m.group(1))
        texts.extend(_unesc(m.group(1)) for m in DN_RE.finditer(z.read('xl/workbook.xml').decode('utf-8')) if tag in m.group(1))
    texts = set(texts)
    for t in texts:
        for m in QREF.finditer(t):
            add(m.group(1).replace("''", "'"), m.group(2), m.group(3), m.group(4), m.group(5))
        for m in UREF.finditer(QREF.sub(' ', t)):
            add(m.group(1), m.group(2), m.group(3), m.group(4), m.group(5))
    return out


def _cell_xml(a, v):
    if isinstance(v, bool):
        return f'<cell r="{a}" t="b"><v>{int(v)}</v></cell>'
    if isinstance(v, dt.datetime):
        v = (v - EPOCH).total_seconds() / 86400
    elif isinstance(v, dt.date):
        v = (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    elif isinstance(v, dt.time):
        v = (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    if isinstance(v, (int, float)):
        txt = repr(float(v)) if isinstance(v, float) else str(v)
        if txt.endswith('.0'):
            txt = txt[:-2]
        return f'<cell r="{a}"><v>{txt}</v></cell>'
    s = str(v)
    if re.fullmatch(r'#(N/A|VALUE!|REF!|DIV/0!|NAME\?|NUM!|NULL!)', s):
        return f'<cell r="{a}" t="e"><v>{s}</v></cell>'
    return f'<cell r="{a}" t="str"><v>{escape(s)}</v></cell>'


def write_cache(report_path, entry_path, entry_sheets, k=1):
    """fill the link cache of link [k]; returns (referenced cells, cached non-blank cells)"""
    wb = load_workbook(entry_path, read_only=True, data_only=True)
    limits = {ws.title: ws.max_row for ws in wb.worksheets}
    refs = referenced(report_path, k, limits)
    vals = {}
    for sheet, cells in refs.items():
        if sheet not in wb.sheetnames:
            continue
        rows = {}
        for r, c in cells:
            rows.setdefault(r, set()).add(c)
        top = max(rows)
        got = {}
        for r, row in enumerate(wb[sheet].iter_rows(min_row=1, max_row=top, values_only=True), 1):
            want = rows.get(r)
            if not want:
                continue
            for c in want:
                v = row[c - 1] if c - 1 < len(row) else None
                if v is not None and v != '':
                    got[(r, c)] = v
        vals[sheet] = got
    wb.close()
    parts = ['<sheetNames>' + ''.join(f'<sheetName val="{escape(s, {chr(34): "&quot;"})}"/>' for s in entry_sheets)
             + '</sheetNames><sheetDataSet>']
    for i, sheet in enumerate(entry_sheets):
        got = vals.get(sheet, {})
        if not got:
            parts.append(f'<sheetData sheetId="{i}"/>')
            continue
        parts.append(f'<sheetData sheetId="{i}">')
        by_row = {}
        for (r, c), v in got.items():
            by_row.setdefault(r, []).append((c, v))
        for r in sorted(by_row):
            parts.append(f'<row r="{r}">' + ''.join(_cell_xml(f'{CL(c)}{r}', v) for c, v in sorted(by_row[r])) + '</row>')
        parts.append('</sheetData>')
    parts.append('</sheetDataSet>')
    new = ''.join(parts)
    tmp = report_path + '.tmp'
    with zipfile.ZipFile(report_path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == f'xl/externalLinks/externalLink{k}.xml':
                x = data.decode('utf-8')
                x, n = re.subn(r'<sheetNames>.*?</sheetDataSet>|<sheetNames>.*?</sheetNames>|<sheetNames/>', lambda m: new, x,
                               count=1, flags=re.S)
                assert n == 1, f'externalLink{k}.xml has no sheetNames'
                data = x.encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, report_path)
    return sum(len(s) for s in refs.values()), sum(len(v) for v in vals.values())
