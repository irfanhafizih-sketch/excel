"""直接改 xlsx 里的储存格（WPS、Excel 存过的档）：只动指定的格子，样式、批注、图表、冻结、名称都不碰。
Editing her own file through openpyxl would lose WPS date formats (numFmtId 31/57/58 read as General) and rewrite charts and
comments, so the cells are patched in the sheet XML; strings go to sharedStrings. inject() writes computed values into formula cells."""
import datetime as dt
import html
import re
import zipfile

CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
ROW = re.compile(r'<row r="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)', re.S)


def colno(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def esc(s):
    return str(s).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def serial(v):
    if isinstance(v, dt.datetime):
        d = v - dt.datetime(1899, 12, 30)
        return d.days + d.seconds / 86400
    return (v - dt.date(1899, 12, 30)).days


def num(v):
    if isinstance(v, float) and v == int(v) and abs(v) < 1e15:
        return str(int(v))
    return repr(v)


class Book:
    def __init__(self, path):
        self.path = path
        with zipfile.ZipFile(path) as z:
            self.infos = z.infolist()
            self.data = {i.filename: z.read(i.filename) for i in self.infos}
        w = self.text('xl/workbook.xml')
        r = self.text('xl/_rels/workbook.xml.rels')
        t = {}
        for m in re.finditer(r'<Relationship ([^>]*?)/>', r):
            a = dict(re.findall(r'(\w+)="([^"]*)"', m[1]))
            t[a['Id']] = a['Target']
        self.part = {}
        for m in re.finditer(r'<sheet ([^>]*?)/>', w):
            a = dict(re.findall(r'([\w:]+)="([^"]*)"', m[1]))
            p = t[a['r:id']]
            self.part[html.unescape(a['name'])] = p.lstrip('/') if p.startswith('/') else 'xl/' + p
        self.inline = 'xl/sharedStrings.xml' not in self.data          # 程式直接产生的档：文字写在格子里，没有共用文字表
        s = '<sst>' if self.inline else self.text('xl/sharedStrings.xml')
        self.sst_head = re.match(r'.*?<sst[^>]*>', s, re.S)[0]
        self.si = re.findall(r'<si>.*?</si>|<si/>', s, re.S)
        self.idx = {}
        for i, x in enumerate(self.si):
            m = re.fullmatch(r'<si><t(?: [^>]*)?>([^<]*)</t></si>', x)
            if m:
                self.idx.setdefault(html.unescape(m[1]), i)
        self.rows = {}              # sheet -> (head, {r: [attrs, inner]}, order, tail)

    def text(self, name):
        return self.data[name].decode('utf-8')

    def sheet(self, name):
        if name not in self.rows:
            x = self.text(self.part[name])
            a = x.index('<sheetData>') + 11 if '<sheetData>' in x else None
            b = x.index('</sheetData>')
            d, order = {}, []
            for m in ROW.finditer(x, a, b):
                d[int(m[1])] = [m[2], m[3] or '']
                order.append(int(m[1]))
            self.rows[name] = [x[:a], d, x[b:]]
        return self.rows[name]

    def sidx(self, s):
        s = str(s)
        if s not in self.idx:
            self.idx[s] = len(self.si)
            sp = ' xml:space="preserve"' if s != s.strip() or '\n' in s else ''
            self.si.append(f'<si><t{sp}>{esc(s)}</t></si>')
        return self.idx[s]

    def cellxml(self, ref, style, v):
        s = f' s="{style}"' if style else ''
        if v is None or v == '':
            return f'<c r="{ref}"{s}/>' if s else ''
        if isinstance(v, bool):
            return f'<c r="{ref}"{s} t="b"><v>{int(v)}</v></c>'
        if isinstance(v, (dt.date, dt.datetime)):
            return f'<c r="{ref}"{s}><v>{num(serial(v))}</v></c>'
        if isinstance(v, (int, float)):
            return f'<c r="{ref}"{s}><v>{num(v)}</v></c>'
        return f'<c r="{ref}"{s} {self.textbody(v)}</c>'

    def textbody(self, v):
        if self.inline:
            sp = ' xml:space="preserve"' if v != v.strip() or '\n' in v else ''
            return f't="inlineStr"><is><t{sp}>{esc(v)}</t></is>'
        return f't="s"><v>{self.sidx(v)}</v>'

    def get(self, name, ref):
        """stored value of a cell (shared strings resolved) and whether it is a formula"""
        c, r = re.fullmatch(r'([A-Z]+)(\d+)', ref).groups()
        row = self.sheet(name)[1].get(int(r))
        for m in CELL.finditer(row[1] if row else ''):
            if m[1] == c:
                b = m[4] or ''
                if 't="inlineStr"' in m[3]:
                    return html.unescape(''.join(re.findall(r'<t[^>]*>([^<]*)</t>', b))), False
                v = re.search(r'<v>(.*?)</v>', b, re.S)
                v = html.unescape(v[1]) if v else None
                if v is not None and 't="s"' in m[3]:
                    v = html.unescape(''.join(re.findall(r'<t[^>]*>([^<]*)</t>', self.si[int(v)])))
                return v, '<f' in b
        return None, False

    def put(self, name, ref, v, over=False):
        """write a constant; refuses to overwrite a formula or an existing value unless over=True"""
        c, r = re.fullmatch(r'([A-Z]+)(\d+)', ref).groups()
        d = self.sheet(name)[1]
        row = d[int(r)]
        for m in CELL.finditer(row[1]):
            if m[1] == c:
                if m[4] and not over:
                    raise ValueError(f'{name}!{ref} 已经有内容：{m[4][:80]}')
                st = re.search(r' s="(\d+)"', m[3])
                row[1] = row[1][:m.start()] + self.cellxml(ref, st and st[1], v) + row[1][m.end():]
                return
            if colno(m[1]) > colno(c):
                row[1] = row[1][:m.start()] + self.cellxml(ref, None, v) + row[1][m.start():]
                return
        row[1] += self.cellxml(ref, None, v)

    def inject(self, name, values):
        """values {ref: computed value} into every formula cell of the sheet; returns (formula cells, with a value)"""
        from openpyxl.utils.datetime import to_excel
        n = [0, 0]

        def rep(m):
            b = m[4] or ''
            if '<f' not in b:
                return m[0]
            ref = m[1] + m[2]
            f = re.match(r'<f[^>]*?/>|<f[^>]*>.*?</f>', b, re.S)[0]
            at = re.sub(r' t="[^"]*"', '', m[3])
            v = values.get(ref)
            n[0] += 1
            n[1] += v not in (None, '')
            if v is None or v == '':
                return f'<c r="{ref}"{at} t="str">{f}<v></v></c>'
            if isinstance(v, bool):
                return f'<c r="{ref}"{at} t="b">{f}<v>{int(v)}</v></c>'
            if isinstance(v, dt.time):
                v = (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400
            elif isinstance(v, dt.timedelta):
                v = v.total_seconds() / 86400
            elif isinstance(v, (dt.datetime, dt.date)):
                v = to_excel(v)
            if isinstance(v, (int, float)):
                return f'<c r="{ref}"{at}>{f}<v>{num(v)}</v></c>'
            if re.fullmatch(r'#(N/A|VALUE!|REF!|DIV/0!|NAME\?|NUM!|NULL!)', str(v)):
                return f'<c r="{ref}"{at} t="e">{f}<v>{v}</v></c>'
            return f'<c r="{ref}"{at} t="str">{f}<v>{esc(v)}</v></c>'
        for row in self.sheet(name)[1].values():
            if '<f' in row[1]:
                row[1] = CELL.sub(rep, row[1])
        return tuple(n)

    def save(self, path):
        for name, (head, d, tail) in self.rows.items():
            body = ''.join(f'<row r="{r}"{a}>{x}</row>' if x else f'<row r="{r}"{a}/>' for r, (a, x) in sorted(d.items()))
            self.data[self.part[name]] = (head + body + tail).encode('utf-8')
        if not self.inline:
            self.save_sst()
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            for i in self.infos:
                if not i.is_dir():
                    z.writestr(i.filename, self.data[i.filename])

    def save_sst(self):
        n = sum(len(re.findall(r' t="s"', self.data[p].decode('utf-8'))) for p in self.part.values())
        head = re.sub(r' count="\d+"', f' count="{n}"', self.sst_head)
        head = re.sub(r' uniqueCount="\d+"', f' uniqueCount="{len(self.si)}"', head)
        self.data['xl/sharedStrings.xml'] = (head + ''.join(self.si) + '</sst>').encode('utf-8')
