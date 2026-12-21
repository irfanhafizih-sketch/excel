"""报表本连录入本卡住的修正（2026-12-21）：把报表本对录入本的跨簿引用集中到隐藏的「取数_」页。

原因：报表本约 40 万个公式通过 265 个名称（ck_*、zj_*、kk_*…＝'[1]表'!$X$4:$X$803）直接对录入本做
SUMIFS／MAXIFS／MATCH／INDEX。SUMIFS 这类函数在录入本关着时算不出来，两本只能同时开、一起重算，
报表本就一直「计算中」。外部链接的路径还是寄件人电脑上的微信下载目录。

做法：
  1. 收集报表本（定义名称、单元格公式、条件格式）里 [1]表!区域 用到的每个录入本单元格。
  2. 每张用到的录入本表，在报表本里建一张隐藏页「取数_表名」，同一个地址放一条简单直连公式
     （录入本关着也能更新）：
       整列都是数字公式的列      -> =[1]表!A4
       有手填值或文本的列        -> =IF([1]表!A4="","",[1]表!A4)   录入本的空白仍当空白，不变成 0
  3. 报表本里所有 [1]表! 改成 取数_表!，重运算都在报表本里完成。原来 43 张表的公式、格式都不动。
  4. 外部链接缓存按录入本现在的值重建（不更新链接也有数）；链接改成同一个文件夹里的录入本。
  5. 使用说明、报表说明、容量检查里的打开顺序改成「录入本保存后可以关掉」。

用法（只读她的两个档，输出另存）:
  python3 -I fastlink_hy.py <报表本.xlsx> <录入本.xlsx> <输出的报表本.xlsx> [--link <录入本档名>]
  --link 空着＝把输出档名的「-2_报表本」换成「-1_录入本」（例如 A090泓溢鞋业-1_录入本.xlsx）。

验算（2026-12-21 她那两本）：把取数页换成常量（录入本原样、真空白），跟转换后的值各用 LibreOffice 重算，
65.8 万个公式格 0 差异；报表本从重建的缓存算出来也 0 差异（fastlink_check_hy.py 比）。
已经改过的报表本（没有 [1] 引用）会直接停下。
"""
import collections
import os
import re
import shutil
import sys
import tempfile
import zipfile
from xml.sax.saxutils import escape

from lxml import etree
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
PREFIX = '取数_'
NOTE = '本页由报表本自动从录入本取数（公式），请勿修改。'
EXT = re.compile(r"\[1\]('?)([^'!\[\]]+)\1!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")
GUIDE_EDITS = [
    ('两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。',
     '两本放同一个文件夹，录入本录完保存（可以关掉，不用两本同时开），再打开这本、点「更新链接」（「启用内容」）。'),
    ('先打开录入本，再打开这本、点「更新链接」。',
     '两本放同一个文件夹，录入本录完保存（可以关掉，不用两本同时开），再打开这本、点「更新链接」。'
     '从录入本取来的数都在隐藏的「取数_」页，那几页不要改。'),
    ('打开同目录的录入本，保存后再打开报表本并更新链接。',
     '录入本保存后（可以关掉），再打开同目录的报表本并更新链接。'),
]


def read_input(inp):
    """录入本：表顺序、每个单元格的值（kind, text）和哪些格是公式。"""
    iwb = open(os.path.join(inp, 'xl/workbook.xml'), encoding='utf8').read()
    irels = etree.parse(os.path.join(inp, 'xl/_rels/workbook.xml.rels')).getroot()
    irid = {r.get('Id'): r.get('Target') for r in irels}
    isheets = re.findall(r'<sheet name="([^"]+)" sheetId="\d+"(?: state="\w+")? r:id="(rId\d+)"', iwb)
    sst_root = etree.parse(os.path.join(inp, 'xl/sharedStrings.xml')).getroot()
    sst = [''.join(t.text or '' for t in si.iter(NS + 't')) for si in sst_root.findall(NS + 'si')]
    ival, iformula = {}, {}
    for name, rid in isheets:
        vals, fs = {}, set()
        for _, c in etree.iterparse(os.path.join(inp, 'xl', irid[rid]), tag=NS + 'c'):
            a, t = c.get('r'), c.get('t')
            f, v = c.find(NS + 'f'), c.find(NS + 'v')
            if f is not None:
                fs.add(a)
            if t == 'inlineStr':
                vals[a] = ('s', ''.join(x.text or '' for x in c.iter(NS + 't')))
            elif v is not None:
                if t == 's':
                    vals[a] = ('s', sst[int(v.text)])
                elif t == 'str':
                    vals[a] = ('s', v.text or '')
                elif t in ('b', 'e'):
                    vals[a] = (t, v.text)
                else:
                    vals[a] = ('n', v.text)
            c.clear()
        ival[name], iformula[name] = vals, fs
    return [n for n, _ in isheets], ival, iformula


def transform(rep, inp, out, link_target):
    if os.path.exists(out):
        shutil.rmtree(out)
    shutil.copytree(rep, out)

    def rd(p):
        return open(os.path.join(out, p), encoding='utf8').read()

    def wr(p, s):
        open(os.path.join(out, p), 'w', encoding='utf8').write(s)

    isheet_names, ival, iformula = read_input(inp)

    # ---------- 报表本：收集所有外部引用 ----------
    wb = rd('xl/workbook.xml')
    need = collections.defaultdict(set)  # 录入本表 -> {(col, row)}

    def collect(text):
        for m in EXT.finditer(text):
            _, sh, c1, r1, c2, r2 = m.groups()
            c2, r2 = c2 or c1, r2 or r1
            for c in range(ci(c1), ci(c2) + 1):
                for r in range(int(r1), int(r2) + 1):
                    need[sh].add((c, r))

    for b in re.findall(r'<definedName\s[^>]*>(.*?)</definedName>', wb, re.S):
        collect(b)
    wrels = etree.parse(os.path.join(out, 'xl/_rels/workbook.xml.rels')).getroot()
    wrid = {r.get('Id'): r.get('Target') for r in wrels}
    rsheets = re.findall(r'<sheet name="([^"]+)" sheetId="(\d+)"(?: state="\w+")? r:id="(rId\d+)"', wb)
    if any(n.startswith(PREFIX) for n, _, _ in rsheets):
        raise SystemExit('这本报表本已经有「取数_」页，已经改过了。')
    ext_sheet_files = []
    for name, sid, rid in rsheets:
        p = 'xl/' + wrid[rid]
        x = rd(p)
        if '[1]' in x:
            ext_sheet_files.append(p)
            collect(x)
    if not need:
        raise SystemExit('报表本里没有 [1] 引用，不用改。')
    missing = [s for s in need if s not in ival]
    assert not missing, ('录入本没有这些表', missing)

    # ---------- 每一列用哪种取数公式 ----------
    def mode_for(sh, c):
        """raw: =src；safe: =IF(src="","",src)"""
        L = gl(c)
        cells = [f'{L}{r}' for r in sorted(r for cc, r in need[sh] if cc == c)]
        fs = iformula[sh]
        has_const = any(a in ival[sh] and a not in fs for a in cells)
        nf = [a for a in cells if a in fs]
        if not nf or has_const:
            return 'safe'
        if any(ival[sh].get(a, ('n', ''))[0] == 's' for a in nf):
            # 列里有文本（含公式算出的空文本 ""）：有的程序从关着的工作簿读 "" 时当成空白，
            # 直连会变成 0，所以文本列一律用 IF(src="","",src)
            return 'safe'
        if len(nf) == len(cells):
            return 'raw'  # 整列都是数字公式：公式格永远不是真空白，直连完全等价
        # 公式只铺到一部分行、后面是空白：看最后几个公式算出来的是不是都是数字
        tail = [ival[sh].get(a, ('n', '0'))[0] for a in nf[-20:]]
        return 'raw' if all(k == 'n' for k in tail) else 'safe'

    modes = {(sh, c): mode_for(sh, c) for sh, cells in need.items() for c in {c for c, _ in cells}}

    # ---------- 取数页 ----------
    def cell_xml(sh, c, r):
        a = f'{gl(c)}{r}'
        ref = f'[1]{sh}!{a}'
        mode = modes[(sh, c)]
        v = ival[sh].get(a)
        if v is None:
            kind, txt = ('s', '') if mode == 'safe' else ('n', '0')
        else:
            kind, txt = v
        f = ref if mode == 'raw' else f'IF({ref}="","",{ref})'
        if kind == 's':
            return f'<c r="{a}" t="str"><f>{escape(f)}</f><v>{escape(txt)}</v></c>'
        if kind in ('b', 'e'):
            return f'<c r="{a}" t="{kind}"><f>{escape(f)}</f><v>{escape(txt)}</v></c>'
        return f'<c r="{a}"><f>{escape(f)}</f><v>{txt}</v></c>'

    mirror_sheets = []  # (取数页名, 录入本表, 路径, 序号)
    order = [s for s in isheet_names if s in need]
    existing = len(rsheets)
    for k, sh in enumerate(order):
        rows = collections.defaultdict(list)
        for c, r in need[sh]:
            rows[r].append(c)
        note = 1 not in rows
        out_rows = []
        if note:
            out_rows.append(f'<row r="1"><c r="A1" t="inlineStr"><is><t>{NOTE}</t></is></c></row>')
        for r in sorted(rows):
            out_rows.append(f'<row r="{r}">' + ''.join(cell_xml(sh, c, r) for c in sorted(rows[r])) + '</row>')
        maxc = max(c for c, _ in need[sh])
        maxr = max(r for _, r in need[sh])
        x = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
             'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
             '<sheetPr><tabColor rgb="FF808080"/></sheetPr>'
             f'<dimension ref="A1:{gl(maxc)}{maxr}"/><sheetViews><sheetView workbookViewId="0"/></sheetViews>'
             '<sheetFormatPr defaultRowHeight="15"/>'
             f'<sheetData>{"".join(out_rows)}</sheetData>'
             '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
             '</worksheet>')
        idx = existing + k + 1
        path = f'xl/worksheets/sheet{idx}.xml'
        assert not os.path.exists(os.path.join(out, path)), path
        wr(path, x)
        mirror_sheets.append((PREFIX + sh, sh, path, idx))

    # ---------- [1]表! 改成 取数_表! ----------
    def repl(text):
        return EXT.sub(lambda m: m.group(0).replace(
            f"[1]{m.group(1)}{m.group(2)}{m.group(1)}!", f"{PREFIX}{m.group(2)}!"), text)

    wb = re.sub(r'(<definedName\s[^>]*>)(.*?)(</definedName>)',
                lambda m: m.group(1) + repl(m.group(2)) + m.group(3), wb, flags=re.S)
    for p in ext_sheet_files:
        x = rd(p)
        x = re.sub(r'(<f(?:\s[^>]*)?>)(.*?)(</f>)', lambda m: m.group(1) + repl(m.group(2)) + m.group(3), x, flags=re.S)
        x = re.sub(r'(<formula>)(.*?)(</formula>)', lambda m: m.group(1) + repl(m.group(2)) + m.group(3), x, flags=re.S)
        assert '[1]' not in re.sub(r'<v>.*?</v>', '', x), p
        wr(p, x)
    assert '[1]' not in wb

    # ---------- 新页登记到 workbook、rels、content types、app.xml ----------
    max_sid = max(int(s) for _, s, _ in rsheets)
    max_rid = max(int(r.get('Id')[3:]) for r in wrels)
    tags, rels, cts = [], [], []
    for k, (mname, _, path, idx) in enumerate(mirror_sheets):
        rid = f'rId{max_rid + 1 + k}'
        tags.append(f'<sheet name="{mname}" sheetId="{max_sid + 1 + k}" state="hidden" r:id="{rid}"/>')
        rels.append(f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                    f'relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>')
        cts.append(f'<Override PartName="/{path}" ContentType="application/'
                   'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    wr('xl/workbook.xml', wb.replace('</sheets>', ''.join(tags) + '</sheets>', 1))
    wr('xl/_rels/workbook.xml.rels', rd('xl/_rels/workbook.xml.rels').replace('</Relationships>', ''.join(rels) + '</Relationships>'))
    wr('[Content_Types].xml', rd('[Content_Types].xml').replace('</Types>', ''.join(cts) + '</Types>'))
    app = rd('docProps/app.xml')
    n_all = existing + len(mirror_sheets)
    app = re.sub(r'(<vt:lpstr>工作表</vt:lpstr></vt:variant><vt:variant><vt:i4>)\d+', rf'\g<1>{n_all}', app)
    app = re.sub(r'<vt:vector size="\d+" baseType="lpstr">', f'<vt:vector size="{n_all}" baseType="lpstr">', app)
    app = app.replace('</vt:vector></TitlesOfParts>',
                      ''.join(f'<vt:lpstr>{m}</vt:lpstr>' for m, *_ in mirror_sheets) + '</vt:vector></TitlesOfParts>')
    wr('docProps/app.xml', app)

    # ---------- 外部链接缓存：按录入本现在的值重建（每行一个 row 元素） ----------
    sd = []
    for i, sh in enumerate(isheet_names):
        rows = collections.defaultdict(list)
        for c, r in need.get(sh, ()):
            a = f'{gl(c)}{r}'
            v = ival[sh].get(a)
            if v is None:
                continue
            kind, txt = v
            if kind == 's':
                rows[r].append((c, f'<cell r="{a}" t="str"><v>{escape(txt)}</v></cell>'))
            elif kind in ('b', 'e'):
                rows[r].append((c, f'<cell r="{a}" t="{kind}"><v>{escape(txt)}</v></cell>'))
            else:
                rows[r].append((c, f'<cell r="{a}"><v>{txt}</v></cell>'))
        body = ''.join(f'<row r="{r}">' + ''.join(x for _, x in sorted(rows[r])) + '</row>' for r in sorted(rows))
        sd.append(f'<sheetData sheetId="{i}">{body}</sheetData>' if body else f'<sheetData sheetId="{i}"/>')
    names_xml = ''.join(f'<sheetName val="{escape(s)}"/>' for s in isheet_names)
    wr('xl/externalLinks/externalLink1.xml',
       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
       '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
       '<externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">'
       f'<sheetNames>{names_xml}</sheetNames><sheetDataSet>{"".join(sd)}</sheetDataSet></externalBook></externalLink>')
    wr('xl/externalLinks/_rels/externalLink1.xml.rels',
       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
       '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
       f'Target="{escape(link_target)}" TargetMode="External"/></Relationships>')

    # ---------- 使用说明里的打开顺序 ----------
    ss = rd('xl/sharedStrings.xml')
    for a, b in GUIDE_EDITS:
        if ss.count(a) == 1:
            ss = ss.replace(a, b)
        else:
            print('（说明文字没找到，没改）', a)
    wr('xl/sharedStrings.xml', ss)

    cnt = collections.Counter(modes.values())
    print('取数页：', [(m, len(need[s])) for m, s, *_ in mirror_sheets])
    print('取数格：', sum(len(v) for v in need.values()), '列：', dict(cnt), '链接：', link_target)


def pack(src, out):
    if os.path.exists(out):
        os.remove(out)
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        z.write(os.path.join(src, '[Content_Types].xml'), '[Content_Types].xml')
        for root, _, files in os.walk(src):
            for f in sorted(files):
                full = os.path.join(root, f)
                arc = os.path.relpath(full, src)
                if arc != '[Content_Types].xml':
                    z.write(full, arc)


def main(argv):
    args = list(argv)
    link = None
    if '--link' in args:
        i = args.index('--link')
        link = args[i + 1]
        del args[i:i + 2]
    if len(args) != 3:
        raise SystemExit(__doc__)
    rep_xlsx, inp_xlsx, out_xlsx = args
    if link is None:
        base = os.path.basename(out_xlsx)
        assert '-2_报表本' in base, '输出档名没有「-2_报表本」，请用 --link 指定录入本档名'
        link = base.replace('-2_报表本', '-1_录入本')
    with tempfile.TemporaryDirectory() as tmp:
        rep, inp, out = (os.path.join(tmp, d) for d in ('rep', 'inp', 'out'))
        zipfile.ZipFile(rep_xlsx).extractall(rep)
        zipfile.ZipFile(inp_xlsx).extractall(inp)
        transform(rep, inp, out, link)
        pack(out, out_xlsx)
    print(out_xlsx, os.path.getsize(out_xlsx))


if __name__ == '__main__':
    main(sys.argv[1:])
