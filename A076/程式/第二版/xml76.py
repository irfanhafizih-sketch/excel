"""Edit an xlsx package at the XML level, so everything the program does not touch (WPS's shared formulas, styles,
filters, print settings…) stays byte for byte as in her file.

Pkg       the zip in memory: parts by name, sheet name -> part, defined names, shared strings
cells()   every <c> of a sheet part, with its formula (attributes + text) and cached value
"""
import html
import re
import zipfile
from collections import OrderedDict

from openpyxl.utils import column_index_from_string, get_column_letter

NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL_WS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'
REL_EXT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink'
REL_EXTPATH = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath'
CT_WS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
CT_EXT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml'

# one cell: <c r="A1" s="3" t="s"/>  or  <c r="A1" ...>...</c>
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
F_RE = re.compile(r'<f((?: [\w:]+="[^"]*")*)\s*(?:/>|>(.*?)</f>)', re.S)
V_RE = re.compile(r'<v>(.*?)</v>', re.S)
ROW_RE = re.compile(r'<row r="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)', re.S)


def esc(s):
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')


def unesc(s):
    return html.unescape(s)


def col_n(c):
    return column_index_from_string(c)


def col_l(n):
    return get_column_letter(n)


def split_ref(ref):
    m = re.match(r'\$?([A-Z]+)\$?(\d+)$', ref)
    return m.group(1), int(m.group(2))


def quote_sheet(name):
    """sheet name as it has to be written in a formula"""
    if re.match(r'^[A-Za-z_一-鿿][\w一-鿿.]*$', name) and not re.match(r'^[A-Za-z]{1,3}\d+$', name):
        return name
    return "'" + name.replace("'", "''") + "'"


class Pkg:
    def __init__(self, path):
        self.path = path
        self.parts = OrderedDict()
        self.infos = {}
        with zipfile.ZipFile(path) as z:
            for it in z.infolist():
                self.parts[it.filename] = z.read(it.filename)
                self.infos[it.filename] = it
        self._load_sheet_map()

    # ---- raw parts
    def text(self, name):
        return self.parts[name].decode('utf-8')

    def set_text(self, name, text):
        self.parts[name] = text.encode('utf-8')

    def save(self, path):
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
            for name, data in self.parts.items():
                if name.endswith('/'):
                    continue
                z.writestr(name, data)

    # ---- sheets
    def _load_sheet_map(self):
        wb = self.text('xl/workbook.xml')
        rels = self.text('xl/_rels/workbook.xml.rels')
        self.rel_target = {}
        for m in re.finditer(r'<Relationship ([^>]*?)/?>', rels):
            a = m.group(1)
            rid = re.search(r'Id="([^"]+)"', a).group(1)
            self.rel_target[rid] = re.search(r'Target="([^"]+)"', a).group(1)
        self.sheets = OrderedDict()      # name -> part
        self.sheet_state = {}
        for m in re.finditer(r'<sheet ([^>]*?)/>', wb):
            a = m.group(1)
            name = unesc(re.search(r'name="([^"]+)"', a).group(1))
            rid = re.search(r'r:id="([^"]+)"', a).group(1)
            t = self.rel_target[rid].lstrip('/')
            if not t.startswith('xl/'):
                t = 'xl/' + t
            self.sheets[name] = t
            st = re.search(r'state="([^"]+)"', a)
            self.sheet_state[name] = st.group(1) if st else 'visible'

    def sheet_xml(self, name):
        return self.text(self.sheets[name])

    def set_sheet_xml(self, name, text):
        self.set_text(self.sheets[name], text)

    # ---- defined names
    def defined_names(self):
        """[(name, localSheetId or None, text)] in file order"""
        wb = self.text('xl/workbook.xml')
        out = []
        for m in re.finditer(r'<definedName ([^>]*)>(.*?)</definedName>', wb, re.S):
            a = m.group(1)
            n = unesc(re.search(r'name="([^"]+)"', a).group(1))
            ls = re.search(r'localSheetId="(\d+)"', a)
            out.append((n, int(ls.group(1)) if ls else None, unesc(m.group(2))))
        return out

    def name_ranges(self):
        """global names that are a plain range: name -> (sheet, c1, r1, c2, r2)"""
        out = {}
        for n, ls, t in self.defined_names():
            if ls is not None:
                continue
            m = re.match(r"^(?:'((?:[^']|'')+)'|([^'!]+))!\$([A-Z]+)\$(\d+)(?::\$([A-Z]+)\$(\d+))?$", t)
            if not m:
                continue
            sh = (m.group(1) or m.group(2)).replace("''", "'")
            c1, r1 = col_n(m.group(3)), int(m.group(4))
            c2, r2 = (col_n(m.group(5)), int(m.group(6))) if m.group(5) else (c1, r1)
            out[n] = (sh, c1, r1, c2, r2)
        return out

    # ---- shared strings
    def shared_strings(self):
        if 'xl/sharedStrings.xml' not in self.parts:
            return []
        x = self.text('xl/sharedStrings.xml')
        out = []
        for m in re.finditer(r'<si>(.*?)</si>', x, re.S):
            out.append(unesc(''.join(re.findall(r'<t[^>]*>(.*?)</t>', m.group(1), re.S))))
        return out


def cells(sheet_xml):
    """yield (col, row, attrs, inner, match) for every <c>"""
    for m in CELL_RE.finditer(sheet_xml):
        yield m.group(1), int(m.group(2)), m.group(3), m.group(4) or '', m


def formula_of(inner):
    """(attrs, text or None) of the <f> in a cell's inner XML, or None"""
    m = F_RE.search(inner)
    if not m:
        return None
    return m.group(1), (unesc(m.group(2)) if m.group(2) is not None else None)


class SST:
    """the shared string table, editable: add() returns the index of a (new or existing) string"""

    def __init__(self, pkg):
        self.pkg = pkg
        x = pkg.text('xl/sharedStrings.xml')
        self.head = x[:x.index('<si>')] if '<si>' in x else x.replace('</sst>', '')
        self.items = re.findall(r'<si>.*?</si>', x, re.S)
        self.index = {}
        for i, it in enumerate(self.items):
            t = unesc(''.join(re.findall(r'<t[^>]*>(.*?)</t>', it, re.S)))
            if '<r>' not in it:
                self.index.setdefault(t, i)
        self.added = 0

    def text(self, i):
        return unesc(''.join(re.findall(r'<t[^>]*>(.*?)</t>', self.items[i], re.S)))

    def add(self, s):
        if s in self.index:
            return self.index[s]
        sp = ' xml:space="preserve"' if s != s.strip() or '\n' in s else ''
        self.items.append(f'<si><t{sp}>{esc(s)}</t></si>')
        self.index[s] = len(self.items) - 1
        self.added += 1
        return len(self.items) - 1

    def save(self, refs=None):
        head = re.sub(r'count="\d+"', f'count="{refs if refs is not None else len(self.items)}"', self.head)
        head = re.sub(r'uniqueCount="\d+"', f'uniqueCount="{len(self.items)}"', head)
        self.pkg.set_text('xl/sharedStrings.xml', head + ''.join(self.items) + '</sst>')


def _cell_xml(ref, style, kind, val):
    s = f' s="{style}"' if style is not None else ''
    if kind == 'empty':
        return f'<c r="{ref}"{s}/>'
    if kind == 's':
        return f'<c r="{ref}"{s} t="s"><v>{val}</v></c>'
    if kind == 'n':
        return f'<c r="{ref}"{s}><v>{val}</v></c>'
    if kind == 'f':
        return f'<c r="{ref}"{s}><f>{esc(val)}</f><v></v></c>'
    if kind == 'fs':                                   # formula with a text result
        return f'<c r="{ref}"{s} t="str"><f>{esc(val)}</f><v></v></c>'
    raise ValueError(kind)


def edit_cells(xml, edits, sst):
    """edits: {ref: spec}; spec is a dict with one of
         text=..., num=..., formula=... (fs=True for a text result), clear=True (keep the style), delete=True
       and optionally style=... (cellXfs index). Rows and cells missing in the XML are created in order."""
    by_row = {}
    for ref, spec in edits.items():
        c, r = split_ref(ref)
        by_row.setdefault(r, {})[col_n(c)] = (ref, spec)

    def build(ref, spec, old_style):
        style = spec.get('style', old_style)
        if spec.get('delete'):
            return ''
        if spec.get('clear'):
            return _cell_xml(ref, style, 'empty', None)
        if 'text' in spec:
            return _cell_xml(ref, style, 's', sst.add(spec['text']))
        if 'num' in spec:
            v = spec['num']
            return _cell_xml(ref, style, 'n', repr(float(v)) if isinstance(v, float) else v)
        if 'formula' in spec:
            return _cell_xml(ref, style, 'fs' if spec.get('fs') else 'f', spec['formula'])
        raise ValueError(spec)

    def fix_row(m):
        r = int(m.group(1))
        if r not in by_row:
            return m.group(0)
        attrs, inner = m.group(2), m.group(3) or ''
        cells_ = []
        for cm in CELL_RE.finditer(inner):
            cells_.append([col_n(cm.group(1)), cm.group(0), cm.group(3)])
        want = by_row.pop(r)
        out = []
        have = {c for c, _, _ in cells_}
        for cn, (ref, spec) in want.items():
            if cn not in have:
                cells_.append([cn, None, ''])
        for cn, xml_, cattrs in sorted(cells_, key=lambda t: t[0]):
            if cn in want:
                ref, spec = want[cn]
                st = re.search(r's="(\d+)"', cattrs or '')
                out.append(build(ref, spec, st.group(1) if st else None))
            else:
                out.append(xml_)
        return f'<row r="{r}"{attrs}>' + ''.join(out) + '</row>'
    xml = ROW_RE.sub(fix_row, xml)
    if by_row:                                         # rows that did not exist yet
        new_rows = []
        for r in sorted(by_row):
            cells_ = [build(ref, spec, None) for cn, (ref, spec) in sorted(by_row[r].items())]
            new_rows.append((r, f'<row r="{r}">' + ''.join(cells_) + '</row>'))
        for r, rx in new_rows:
            later = None
            for m in ROW_RE.finditer(xml):
                if int(m.group(1)) > r:
                    later = m
                    break
            if later:
                xml = xml[:later.start()] + rx + xml[later.start():]
            else:
                xml = xml.replace('</sheetData>', rx + '</sheetData>')
    return xml


def check_shared(xml, where=''):
    """every shared-formula child has its master"""
    masters, kids = set(), set()
    for m in CELL_RE.finditer(xml):
        fm = F_RE.search(m.group(4) or '')
        if fm and 't="shared"' in fm.group(1):
            si = re.search(r'si="(\d+)"', fm.group(1)).group(1)
            (masters if fm.group(2) else kids).add(si)
    missing = kids - masters
    assert not missing, f'{where}: shared formulas without master: {sorted(missing)[:10]}'


# ---- whole-sheet edits
def drop_cells(xml, pred):
    """remove every <c> for which pred(col_number, row) is true"""
    return CELL_RE.sub(lambda m: '' if pred(col_n(m.group(1)), int(m.group(2))) else m.group(0), xml)


def drop_rows(xml, pred):
    return ROW_RE.sub(lambda m: '' if pred(int(m.group(1))) else m.group(0), xml)


def set_block(xml, tag, inner_xml, before):
    """replace <tag ...>...</tag> (or <tag/>) with inner_xml (may be ''); insert before the first of `before` if absent"""
    pat = re.compile(rf'<{tag}(?: [^>]*)?(?:/>|>.*?</{tag}>)', re.S)
    if pat.search(xml):
        return pat.sub(lambda m: inner_xml, xml, count=1)
    if not inner_xml:
        return xml
    for b in before:
        i = xml.find(f'<{b}')
        if i >= 0:
            return xml[:i] + inner_xml + xml[i:]
    return xml.replace('</worksheet>', inner_xml + '</worksheet>')


# element order inside <worksheet> (the parts that matter here)
AFTER_SHEETDATA = ['sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState',
                   'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting',
                   'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter',
                   'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags',
                   'drawing', 'legacyDrawing', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts',
                   'extLst']


def _after(tag):
    i = AFTER_SHEETDATA.index(tag)
    return AFTER_SHEETDATA[i + 1:]


def set_merges(xml, refs):
    inner = f'<mergeCells count="{len(refs)}">' + ''.join(f'<mergeCell ref="{r}"/>' for r in refs) + '</mergeCells>' if refs else ''
    return set_block(xml, 'mergeCells', inner, _after('mergeCells'))


def get_merges(xml):
    return re.findall(r'<mergeCell ref="([^"]+)"/>', xml)


def set_dvs(xml, dvs):
    inner = f'<dataValidations count="{len(dvs)}">' + ''.join(dvs) + '</dataValidations>' if dvs else ''
    return set_block(xml, 'dataValidations', inner, _after('dataValidations'))


def get_dvs(xml):
    return re.findall(r'<dataValidation .*?</dataValidation>', xml, re.S)


def set_hyperlinks(xml, links):
    inner = '<hyperlinks>' + ''.join(links) + '</hyperlinks>' if links else ''
    return set_block(xml, 'hyperlinks', inner, _after('hyperlinks'))


def get_hyperlinks(xml):
    return re.findall(r'<hyperlink [^>]*/>', xml)


def set_dimension(xml, ref):
    return re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="{ref}"/>', xml, count=1)


def cell_text(xml, ref, sst):
    """the shown text / number of one cell (shared strings resolved), or None"""
    m = re.search(rf'<c r="{ref}"([^>]*?)(?:/>|>(.*?)</c>)', xml, re.S)
    if not m or not m.group(2):
        return None
    v = V_RE.search(m.group(2))
    if not v:
        return None
    if 't="s"' in m.group(1):
        return sst.text(int(v.group(1)))
    return unesc(v.group(1))


def compact_sst(pkg, sst):
    """keep only the shared strings the sheets use (renumbered), and save the table"""
    used = []
    seen = {}
    pat = re.compile(r'(<c r="[A-Z]+\d+"[^>]*? t="s"[^>]*>)<v>(\d+)</v>')
    refs = 0
    for sh in pkg.sheets:
        def remap(m):
            nonlocal refs
            i = int(m.group(2))
            if i not in seen:
                seen[i] = len(used)
                used.append(sst.items[i])
            refs += 1
            return f'{m.group(1)}<v>{seen[i]}</v>'
        pkg.set_sheet_xml(sh, pat.sub(remap, pkg.sheet_xml(sh)))
    sst.items = used
    sst.save(refs)
