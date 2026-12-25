"""plant.py：把 three.py 做好的四张表放进她的工作簿，其他子表、样式、批注、动态数组一个字节都不动。"""
import os, re, sys, zipfile, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from xml.sax.saxutils import escape
NCR = re.compile(r'&#(\d+);')
def block(x, tag):
    m = re.search(rf'<{tag}(?: [^>]*)?>(.*?)</{tag}>|<{tag}(?: [^>]*)?/>', x, re.S); return m.group(1) or '' if m else ''
def kids(body, tag): return re.findall(rf'<{tag}(?: [^>]*)?/>|<{tag}(?: [^>]*)?>.*?</{tag}>', body, re.S)

def merge_styles(base, new):
    """把 new 的字体、底色、框线、数字格式、cellXfs、dxfs 接在 base 后面；回传 (styles, 样式编号偏移表, dxf 偏移)"""
    nb = {t: len(kids(block(base, p), t)) for p, t in (('fonts', 'font'), ('fills', 'fill'), ('borders', 'border'), ('cellXfs', 'xf'), ('dxfs', 'dxf'))}
    used = {int(i) for i in re.findall(r'<numFmt [^>]*?numFmtId="(\d+)"', base)}; nxt = max(max(used, default=163), 199) + 1
    nf = {}; add = ''
    for x in kids(block(new, 'numFmts'), 'numFmt'):
        i = re.search(r'numFmtId="(\d+)"', x)[1]; nf[i] = str(nxt); add += x.replace(f'numFmtId="{i}"', f'numFmtId="{nxt}"'); nxt += 1
    def app(b, tag, extra, n):
        m = re.search(rf'<{tag}((?: [^>]*)?)>', b); body = block(b, tag); end = b.index(f'</{tag}>', m.end())
        total = len(kids(body, {'numFmts': 'numFmt', 'fonts': 'font', 'fills': 'fill', 'borders': 'border', 'cellXfs': 'xf', 'dxfs': 'dxf'}[tag])) + n
        attrs = re.sub(r' count="\d+"', '', m[1]); return b[:m.start()] + f'<{tag} count="{total}"{attrs}>' + b[m.end():end] + extra + b[end:]
    out = app(base, 'numFmts', add, len(nf))
    for tag, one in (('fonts', 'font'), ('fills', 'fill'), ('borders', 'border')):
        k = kids(block(new, tag), one); out = app(out, tag, ''.join(k), len(k))
    xs = []
    for x in kids(block(new, 'cellXfs'), 'xf'):
        x = re.sub(r'fontId="(\d+)"', lambda m: f'fontId="{int(m[1])+nb["font"]}"', x); x = re.sub(r'fillId="(\d+)"', lambda m: f'fillId="{int(m[1])+nb["fill"]}"', x)
        x = re.sub(r'borderId="(\d+)"', lambda m: f'borderId="{int(m[1])+nb["border"]}"', x); x = re.sub(r'numFmtId="(\d+)"', lambda m: f'numFmtId="{nf.get(m[1], m[1])}"', x)
        x = re.sub(r'xfId="\d+"', 'xfId="0"', x)
        for a in ('Font', 'Fill', 'Border', 'NumberFormat', 'Alignment'):
            if f'apply{a}=' not in x: x = x.replace('<xf ', f'<xf apply{a}="1" ', 1)
        xs.append(x)
    out = app(out, 'cellXfs', ''.join(xs), len(xs))
    d = kids(block(new, 'dxfs'), 'dxf'); out = app(out, 'dxfs', ''.join(d), len(d))
    return out, nb['xf'], nb['dxf']

def plant(base, new, out, names, vals=None):
    zb, zn = zipfile.ZipFile(base), zipfile.ZipFile(new); rd = lambda z, n: z.read(n).decode('utf-8')
    st, ox, od = merge_styles(rd(zb, 'xl/styles.xml'), rd(zn, 'xl/styles.xml'))
    ss = [NCR.sub(lambda m: chr(int(m[1])), x) for x in re.findall(r'<si>(.*?)</si>', rd(zn, 'xl/sharedStrings.xml'), re.S)] if 'xl/sharedStrings.xml' in zn.namelist() else []
    def conv(i, active):
        x = rd(zn, f'xl/worksheets/sheet{i}.xml'); x = NCR.sub(lambda m: chr(int(m[1])) if int(m[1]) >= 128 else m[0], x)
        x = re.sub(r'(<(?:c|row|col) [^>]*?)\b(s|style)="(\d+)"', lambda m: f'{m[1]}{m[2]}="{int(m[3])+ox}"', x); x = re.sub(r'dxfId="(\d+)"', lambda m: f'dxfId="{int(m[1])+od}"', x)
        x = re.sub(r'<c r="([A-Z]+\d+)"((?: s="\d+")?) t="s"><v>(\d+)</v></c>', lambda m: f'<c r="{m[1]}"{m[2]} t="inlineStr"><is>{ss[int(m[3])]}</is></c>', x)
        x = re.sub(r' tabSelected="(?:1|true)"', '', x)
        return x.replace('<sheetView ', '<sheetView tabSelected="1" ', 1) if active else x
    S = {'xl/worksheets/sheet1.xml': conv(1, True), 'xl/worksheets/sheet2.xml': conv(2, False), 'xl/worksheets/sheet28.xml': conv(3, False), 'xl/worksheets/sheet29.xml': conv(4, False)}
    if vals:
        from share_one import fill_values, share_sheet
        for p, n in zip(S, ('余额核对', '差额明细', '月度差额追查', '核对辅助')): S[p] = share_sheet(fill_values(S[p], vals[n]))
    w = rd(zb, 'xl/workbook.xml'); r = rd(zb, 'xl/_rels/workbook.xml.rels'); ct = rd(zb, '[Content_Types].xml')
    ids = [int(i) for i in re.findall(r'Id="rId(\d+)"', r)]; rid = f'rId{max(ids)+1}'; sid = max(int(i) for i in re.findall(r'sheetId="(\d+)"', w)) + 1
    w = w.replace('</sheets>', f'<sheet name="核对辅助" sheetId="{sid}" state="hidden" r:id="{rid}"/></sheets>')
    r = r.replace('</Relationships>', f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet29.xml"/></Relationships>')
    ct = ct.replace('</Types>', '<Override PartName="/xl/worksheets/sheet29.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
    w = re.sub(r'<definedName [^>]*localSheetId="(?:0|1|27)"[^>]*>.*?</definedName>', '', w)
    nm = [re.sub(r'>', '>', n) for n in names]; w = w.replace('<definedNames>', '<definedNames>' + ''.join(nm))
    w = re.sub(r' iterate="1" iterateCount="\d+" iterateDelta="[\d.]+"', '', w); w = re.sub(r'activeTab="\d+"', 'activeTab="0"', w); w = re.sub(r'firstSheet="\d+"', 'firstSheet="0"', w)
    ap = rd(zb, 'docProps/app.xml'); ap = ap.replace('<vt:i4>28</vt:i4>', '<vt:i4>29</vt:i4>').replace('<vt:vector size="28" baseType="lpstr">', '<vt:vector size="29" baseType="lpstr">').replace('</vt:vector></TitlesOfParts>', '<vt:lpstr>核对辅助</vt:lpstr></vt:vector></TitlesOfParts>')
    S.update({'xl/workbook.xml': w, 'xl/_rels/workbook.xml.rels': r, '[Content_Types].xml': ct, 'docProps/app.xml': ap, 'xl/styles.xml': st})
    drop = {'xl/calcChain.xml'}
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED, compresslevel=9 if vals else 3) as z:
        done = set()
        for i in zb.infolist():
            n = i.filename
            if n in drop or n.endswith('/'): continue
            if n in S: z.writestr(n, S[n].encode('utf-8'))
            else:
                d = zb.read(n)
                if n.startswith('xl/worksheets/sheet') and b' tabSelected="1"' in d[:4000]: d = d.replace(b' tabSelected="1"', b'', 1)
                z.writestr(n, d)
            done.add(n)
        for n in S:
            if n not in done: z.writestr(n, S[n].encode('utf-8'))
