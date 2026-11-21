"""build92.py <输出资料夹> <xlsx skill 的 recalc.py> [--fill test|clean] [--merged <验算档>]

产生两本：
  1. A092-1_资金日报表.xlsx：她传的混合录入版 → rev92.apply（→ 以后加 migrate92 搬旧日报表）；复制一份所有列取消隐藏，
     LibreOffice 算一遍（0 个公式错误），算好的值写回，整列往下填的公式改成共用公式。
  2. A092-2_账户明细.xlsx：book2_92.build（首页、每个账户一张、空白模板、隐藏镜像），外部链接 [1] 指到资金日报表；
     镜像、汇总、索引的值用 Python 照公式从第 1 本算好的值算出来写进去；每张明细的 FILTER 结果写成动态数组的缓存。
--fill test / clean：写进 tdata92 的假资料（示范、测试用）。"""
import datetime as dt
import os
import re
import shutil
import subprocess
import sys
import time
import json
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.dont_write_bytecode = True
from openpyxl import Workbook, load_workbook
from openpyxl.packaging.relationship import Relationship
from openpyxl.workbook.external_link.external import ExternalBook, ExternalLink, ExternalSheetNames

import book2_92
import rev92
import tdata92
from inject import inject
from layout92 import *
from shared import share
from unhide import unhide

SRC = os.path.join(HERE, '..', '原版', '2026-11-21', '资金日报表混合录入版（集团多公司）-2026.11.14(2).xlsx')
ERRS = ('#N/A', '#VALUE!', '#REF!', '#DIV/0!', '#NAME?', '#NUM!', '#NULL!', 'Err:')
META = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        b'<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        b'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
        b'<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" '
        b'pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" '
        b'cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst>'
        b'<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext>'
        b'</extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>')
META_REL = ('<Relationship Id="rIdMeta1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'sheetMetadata" Target="metadata.xml"/>')
META_CT = ('<Override PartName="/xl/metadata.xml" '
           'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>')


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def run_recalc(path, recalc, timeout=3600):
    res = subprocess.run([sys.executable, recalc, os.path.abspath(path), str(timeout)], cwd=os.path.dirname(recalc),
                         capture_output=True, text=True, timeout=timeout + 600)
    out = res.stdout
    try:
        return json.loads(out[out.index('{'):])
    except ValueError:
        return {'raw': out[-2000:], 'err': res.stderr[-2000:]}


def scan_errors(R):
    bad = []
    for ws in R.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith(ERRS):
                    bad.append(f'{ws.title}!{c.coordinate}={c.value}')
    return bad


def scan_cached(path):
    tt = er = 0
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                x = z.read(n).decode('utf-8')
                tt += len(re.findall(r't="str">(?:<f[^>]*>[^<]*</f>|<f[^>]*/>)<v>\d\d:\d\d:\d\d</v>', x))
                er += len(re.findall(r't="e"', x))
    return tt, er


def link(wb, fname, sheets):
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(sheets)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=fname, TargetMode='External', Id='rId1')
    wb._external_links.append(el)


# ---------------------------------------------------------------- 第 2 本的值（照公式算）
def _v(x):
    return '' if x is None else x


def book2_values(R, accounts):
    """R：第 1 本 LibreOffice 算好的值。回传 (值的 workbook, {明细表: 行}）"""
    from book2_92 import COLS, HOME, TPL, MACC, MFLOW, NOT_FOUND
    V = Workbook()
    V.remove(V.active)
    jc, lr = R['基础资料'], R['数据录入']
    num = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
    # _流水
    wf = V.create_sheet(MFLOW)
    flow = []
    for r in range(R1, R2 + 1):
        row = [_v(lr[f'{c}{r}'].value) for h, c in COLS]
        for j, x in enumerate(row):
            if x != '':
                wf.cell(r, 1 + j, x)
        flow.append(row)
    # _账户
    wa = V.create_sheet(MACC)
    accs = {}
    for r in range(ACC1, ACC2 + 1):
        vals = [_v(jc[f'{c}{r}'].value) for c in 'BCDEF']
        for j, x in enumerate(vals):
            wa.cell(r, 2 + j, x)
        name = vals[0]
        if name == '':
            for j in range(6):
                wa.cell(r, 7 + j, '')
            continue
        mine = [f for f in flow if f[3] == name]
        nonint = [f for f in mine if f[11] != '内部转账']
        inter = [f for f in mine if f[11] == '内部转账']
        s = lambda rows, k: round(sum(num(f[k]) for f in rows), 2)
        cur = round(num(vals[3]) + sum(num(f[6]) for f in mine) - sum(num(f[7]) for f in mine), 2)
        for j, x in enumerate((s(nonint, 6), s(nonint, 7), s(inter, 6), s(inter, 7), cur, len(mine))):
            wa.cell(r, 7 + j, x)
        if name not in accs:
            accs[name] = (r, vals, mine)
    # 首页
    wh = V.create_sheet(HOME)
    tot = {c: 0.0 for c in 'EFGHIJK'}
    for r in range(ACC1, ACC2 + 1):
        name = _v(jc[f'B{r}'].value)
        if name == '':
            for c in 'ABCDEFGHIJK':
                wh[f'{c}{r}'] = ''
            continue
        wh[f'A{r}'] = r - ACC1 + 1
        wh[f'B{r}'] = name
        for col, src in (('C', 3), ('D', 4), ('E', 5), ('F', 7), ('G', 8), ('H', 9), ('I', 10), ('J', 11), ('K', 12)):
            x = wa.cell(r, src).value
            wh[f'{col}{r}'] = x
            if col in tot:
                tot[col] += num(x)
    for c, x in tot.items():
        wh[f'{c}{ACC2 + 1}'] = round(x, 2)
    # 明细
    spills = {}
    for title, acc in [(TPL, None)] + [(a, a) for a in accounts]:
        ws = V.create_sheet(title)
        if not acc:
            ws['C1'] = '【空白模板】加账户时复制这一张，工作表改成账户名称，B2 填账户名称'
            for c in ('D2', 'B3', 'E3', 'G3', 'I3', 'K3', 'M3', 'O3'):
                ws[c] = ''
            rows = []
        else:
            hit = accs.get(acc)
            co = (hit[1][1] if hit[1][1] != '' else '') if hit else '※不在账户档案'
            ws['D2'] = co
            ws['C1'] = f'【{co + " · " if co and not str(co).startswith("※") else ""}{acc}】账户流水明细 · 从【资金日报表】的数据录入读过来，不用填'
            rows = [f for f in flow if f[3] == acc]
            nonint = [f for f in rows if f[11] != '内部转账']
            inter = [f for f in rows if f[11] == '内部转账']
            s = lambda rr, k: round(sum(num(f[k]) for f in rr), 2)
            op = round(sum(num(_v(jc[f'E{r}'].value)) for r in range(ACC1, ACC2 + 1) if jc[f'B{r}'].value == acc), 2)
            vals = dict(B3=op, E3=s(nonint, 6), G3=s(nonint, 7), I3=s(inter, 6), K3=s(inter, 7))
            vals['M3'] = round(op + vals['E3'] - vals['G3'] + vals['I3'] - vals['K3'], 2)
            for k, x in vals.items():
                ws[k] = x
            if str(co).startswith('※'):
                ws['O3'] = '※B2 的账户不在【资金日报表】基础资料的账户档案里（名称要一模一样）'
            else:
                ok = round(s(rows, 6) - vals['E3'] - vals['I3'], 2) == 0 and round(s(rows, 7) - vals['G3'] - vals['K3'], 2) == 0
                ws['O3'] = '✓ 明细合计＝汇总' if ok else '※下面明细的合计跟上面汇总对不上（明细里打了字？）'
        spills[title] = rows
    return V, spills


def put_spills(wb, spills):
    """FILTER 的结果写进每张明细（缓存值），回传 {表: (ref, 第一格)}"""
    from book2_92 import NOT_FOUND, NC, LASTC
    out = {}
    for title, rows in spills.items():
        ws = wb[title]
        vals = rows if rows else [[NOT_FOUND]]
        for i, row in enumerate(vals):
            for j, x in enumerate(row):
                if (i, j) != (0, 0) and x != '':
                    ws.cell(5 + i, 1 + j).value = x
        ref = f'A5:{LASTC if rows else "A"}{4 + len(vals)}'
        ws['A5'].value.ref = ref
        out[title] = (ref, vals[0][0])
    return out


def _xml_value(v):
    from xml.sax.saxutils import escape
    from openpyxl.utils.datetime import to_excel
    if isinstance(v, bool):
        return ' t="b"', '1' if v else '0'
    if isinstance(v, (int, float)):
        return '', repr(v) if isinstance(v, float) else str(v)
    if isinstance(v, dt.datetime):
        return '', repr(float(to_excel(v)))
    return ' t="str"', escape(str(v))


def patch_dynamic(path, spills):
    """FILTER 那格加 cm="1"、补 metadata.xml（WPS / Excel 才认得是动态数组），写第一格的缓存值"""
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin:
        wbx = zin.read('xl/workbook.xml').decode('utf-8')
        rels = zin.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        rid_t = {}
        for m in re.finditer(r'<Relationship ([^>]*)/>', rels):
            a = dict(re.findall(r'(\w+)="([^"]*)"', m.group(1)))
            rid_t[a['Id']] = a['Target']
        files = {}
        for nm, rid in re.findall(r'<sheet[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wbx):
            t = rid_t[rid].lstrip('/')
            files['xl/' + t if not t.startswith('xl/') else t] = nm.replace('&amp;', '&')
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            names = set()
            for it in zin.infolist():
                data = zin.read(it.filename)
                names.add(it.filename)
                if it.filename in files and files[it.filename] in spills:
                    ref, first = spills[files[it.filename]]
                    text = data.decode('utf-8')
                    pat = re.compile(r'<c r="A5"([^>]*)><f t="array" ref="[^"]*">(.*?)</f>(?:<v\s*/>|<v>[^<]*</v>)?</c>', re.S)
                    m = pat.search(text)
                    assert m, files[it.filename]
                    attrs = re.sub(r' t="[^"]*"', '', m.group(1))
                    t, v = _xml_value(first)
                    new = f'<c r="A5"{attrs}{t} cm="1"><f t="array" ref="{ref}">{m.group(2)}</f><v>{v}</v></c>'
                    text = text[:m.start()] + new + text[m.end():]
                    data = text.encode('utf-8')
                elif it.filename == 'xl/_rels/workbook.xml.rels':
                    t = data.decode('utf-8')
                    if 'sheetMetadata' not in t:
                        t = t.replace('</Relationships>', META_REL + '</Relationships>')
                    data = t.encode('utf-8')
                elif it.filename == '[Content_Types].xml':
                    t = data.decode('utf-8')
                    if '/xl/metadata.xml' not in t:
                        t = t.replace('</Types>', META_CT + '</Types>')
                    data = t.encode('utf-8')
                zout.writestr(it, data)
            if 'xl/metadata.xml' not in names:
                zout.writestr('xl/metadata.xml', META)
    shutil.move(tmp, path)


# ---------------------------------------------------------------- 全部
def main(outdir, recalc, fill=None, merged=None, src=SRC):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    p1 = os.path.join(outdir, BOOK1)
    p2 = os.path.join(outdir, BOOK2)
    merged = merged or os.path.join(outdir, '_merged_recalc.xlsx')
    wb = load_workbook(src, rich_text=True)
    rev92.apply(wb)
    if fill:
        fill(wb)
    calc_settings(wb)
    wb.save(p1)
    names1 = list(wb.sheetnames)
    print('book 1 written', round(time.time() - t0), 's', flush=True)
    unhide(p1, merged)
    info = run_recalc(merged, recalc)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw', ''),
          round(time.time() - t0), 's', flush=True)
    R = load_workbook(merged, data_only=True)
    err = scan_errors(R)
    print('formula errors in the recalculated copy:', len(err), err[:10], flush=True)
    st = inject(p1, R, names1)
    print('book 1 injected:', sum(v[1] for v in st.values()), round(time.time() - t0), 's', flush=True)
    # ---- 第 2 本
    jc = R['基础资料']
    accounts = []
    for r in range(ACC1, ACC2 + 1):
        n = jc[f'B{r}'].value
        if n not in (None, '') and book2_92.sheet_ok(str(n)) and str(n) not in accounts:
            accounts.append(str(n))
    wb2 = book2_92.build(src, accounts, True)
    link(wb2, BOOK1, names1)
    V, spills = book2_values(R, accounts)
    sp = put_spills(wb2, spills)
    calc_settings(wb2)
    wb2.save(p2)
    st2 = inject(p2, V, [book2_92.HOME, book2_92.MACC, book2_92.MFLOW, book2_92.TPL] + accounts)
    patch_dynamic(p2, sp)
    print('book 2:', len(accounts), 'account sheets, injected', sum(v[1] for v in st2.values()), round(time.time() - t0), 's', flush=True)
    for p in (p1, p2):
        share(p)
    sizes = {os.path.basename(p): round(os.path.getsize(p) / 1e6, 2) for p in (p1, p2)}
    sc = {os.path.basename(p): scan_cached(p) for p in (p1, p2)}
    print('sizes MB:', sizes, '| cached time texts, cached errors (must be 0, 0):', sc, '| done', round(time.time() - t0), 's')
    return dict(info=info, errors=err, accounts=accounts, sizes=sizes, cached=sc, R=R)


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    fill = None
    if '--fill' in sys.argv:
        kind = sys.argv[sys.argv.index('--fill') + 1]
        args.remove(kind)
        data = tdata92.make(n=2400 if SMALL else 17000, clean=(kind == 'clean'))
        fill = lambda wb: tdata92.fill(wb, data)
    merged = None
    if '--merged' in sys.argv:
        merged = sys.argv[sys.argv.index('--merged') + 1]
        args.remove(merged)
    res = main(args[0], args[1], fill=fill, merged=merged)
    bad = len(res['errors']) + sum(a + b for a, b in res['cached'].values())
    sys.exit(1 if bad else 0)
