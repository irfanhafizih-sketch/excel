"""Build the three A097 books. A merged copy (every sheet of the three books, local references, all columns unhidden) is recalculated
in LibreOffice to check every formula; the computed values are then written into the real books (A097-2 工程合同 has no links;
A097-1 资金台帐 reaches it as [1]; A097-3 报表本 reaches 资金台帐 as [1] and 工程合同 as [2]) so they open with numbers. The link
caches are filled (Excel / WPS calculate with them when the links are not refreshed), the print areas that end at a worked-out
row go into workbook.xml, and the filled-down formulas become shared formulas.
usage: build97.py <输出资料夹> <recalc.py> [<原版资料夹>] [--merged <合并验算档>]
  without 原版资料夹: the empty template (presets only); with it: migrate97 moves 语荟's data in (this is 最新版/) and checks it.
  test97.py --pair builds 示范/ with fill functions."""
import json
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.external_link.external import ExternalLink, ExternalBook, ExternalSheetNames
from openpyxl.packaging.relationship import Relationship
from base97 import define_names, PRINT, pages
from layout97 import *
import entry97f
import entry97c
import report97
from inject import inject
from shared import share
import extlink

NOTE_SHEET = '搬资料说明'


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def run_recalc(path, recalc, timeout=7200):
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(res.stdout)
    except ValueError:
        return {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}


def build_merged(fill=None, fill_report=None, note=None):
    wb = Workbook()
    wb.remove(wb.active)
    entry97f.build_fund(wb, True)
    entry97c.build_con(wb, True)
    report97.build_report(wb, True)
    if fill:
        fill(wb)
    if note:
        note(wb)
    if fill_report:
        fill_report(wb)
    define_names(wb, {1, 2, 3})
    for ws in wb.worksheets:
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    return wb


def write_print_areas(path, areas):
    if not areas:
        return
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/workbook.xml':
                text = data.decode('utf-8')
                sheets = re.findall(r'<sheet [^>]*?name="([^"]+)"', text)
                for sheet, area in areas.items():
                    if sheet not in sheets:
                        continue
                    idx = sheets.index(sheet)
                    area = area.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                    entry = f'<definedName name="_xlnm.Print_Area" localSheetId="{idx}">{area}</definedName>'
                    pat = re.compile(rf'<definedName name="_xlnm.Print_Area" localSheetId="{idx}"[^>]*>[^<]*</definedName>')
                    text, n = pat.subn(lambda m: entry, text)
                    if n:
                        continue
                    if '<definedNames>' not in text:
                        text = text.replace('</sheets>', '</sheets><definedNames></definedNames>', 1)
                    later = [m for m in re.finditer(r'<definedName name="_xlnm\.[A-Za-z_]+" localSheetId="(\d+)"', text)
                             if int(m.group(1)) > idx]
                    at = later[0].start() if later else text.index('</definedNames>')
                    text = text[:at] + entry + text[at:]
                data = text.encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, path)


def scan_cached(path):
    tt = er = 0
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                x = z.read(n).decode('utf-8')
                tt += len(re.findall(r't="str">(?:<f[^>]*>[^<]*</f>|<f[^>]*/>)<v>\d\d:\d\d:\d\d</v>', x))
                er += len(re.findall(r't="e"', x))
    return tt, er


def link(wb, files):
    for fname, sheets in files:
        el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(sheets)), id='rId1'))
        el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                    Target=fname, TargetMode='External', Id='rId1')
        wb._external_links.append(el)


def main(outdir, recalc, fill=None, fill_report=None, merged_path=None, shared=True, merged_only=False, note=None,
         note_book=2):
    """fill(wb) writes data into the book-1 / book-2 sheets (merged copy or the real books), fill_report(wb) sets the report
    selectors, note(wb) adds the 搬资料说明 sheet (to book note_book)"""
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    merged = merged_path or os.path.join(outdir, '_merged_recalc.xlsx')
    wb = build_merged(fill, fill_report, note)
    wb.save(merged)
    print('merged built', round(time.time() - t0), 's', flush=True)
    info = run_recalc(merged, recalc)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'),
          round(time.time() - t0), 's', flush=True)
    src = load_workbook(merged, data_only=True)
    print('merged loaded', round(time.time() - t0), 's', flush=True)
    info['src'] = src
    info['merged'] = merged
    if merged_only:
        return info
    paths = []
    con_names = list(CON_SHEETS) + ([NOTE_SHEET] if note and note_book == 2 else [])
    fund_names = list(FUND_SHEETS) + ([NOTE_SHEET] if note and note_book == 1 else [])
    # ---- book 2 工程合同 (no links)
    p2 = os.path.join(outdir, CON_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    entry97c.build_con(wb, False)
    if fill:
        fill(wb)
    if note and note_book == 2:
        note(wb)
    pages(wb)
    define_names(wb, {2})
    calc_settings(wb)
    wb.save(p2)
    write_print_areas(p2, PRINT[2])
    print('book 2 injected:', sum(v[1] for v in inject(p2, src, con_names).values()), round(time.time() - t0), 's', flush=True)
    paths.append(p2)
    # ---- book 1 资金台帐 ([1] = 工程合同)
    p1 = os.path.join(outdir, FUND_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    entry97f.build_fund(wb, False)
    if fill:
        fill(wb)
    if note and note_book == 1:
        note(wb)
    pages(wb)
    define_names(wb, {1})
    link(wb, [(CON_FILE, con_names)])
    calc_settings(wb)
    wb.save(p1)
    write_print_areas(p1, PRINT[1])
    print('book 1 injected:', sum(v[1] for v in inject(p1, src, fund_names).values()), round(time.time() - t0), 's', flush=True)
    print('book 1 link cache [1]:', extlink.write_cache(p1, p2, con_names, 1), flush=True)
    paths.append(p1)
    # ---- book 3 报表本 ([1] = 资金台帐, [2] = 工程合同)
    p3 = os.path.join(outdir, REPORT_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    report97.build_report(wb, False)
    if fill_report:
        fill_report(wb)
    pages(wb)
    define_names(wb, {3})
    link(wb, [(FUND_FILE, fund_names), (CON_FILE, con_names)])
    calc_settings(wb)
    wb.save(p3)
    write_print_areas(p3, PRINT[3])
    print('book 3 injected:', sum(v[1] for v in inject(p3, src, REPORT_SHEETS).values()), round(time.time() - t0), 's', flush=True)
    print('book 3 link cache [1]:', extlink.write_cache(p3, p1, fund_names, 1), flush=True)
    print('book 3 link cache [2]:', extlink.write_cache(p3, p2, con_names, 2), round(time.time() - t0), 's', flush=True)
    paths.append(p3)
    if shared:
        for p in paths:
            share(p)
    sizes = {os.path.basename(p): round(os.path.getsize(p) / 1e6, 2) for p in paths}
    print('sizes:', sizes, 'MB')
    sc = {os.path.basename(p): scan_cached(p) for p in paths}
    print('cached time texts, cached errors (must be 0, 0):', sc)
    info['time_texts'] = sum(v[0] for v in sc.values())
    info['cached_errors'] = sum(v[1] for v in sc.values())
    info['sizes'] = sizes
    info['paths'] = paths
    print('done', round(time.time() - t0), 's')
    return info


if __name__ == '__main__':
    args = sys.argv[1:]
    merged_path = None
    if '--merged' in args:
        k = args.index('--merged')
        merged_path = args[k + 1]
        del args[k:k + 2]
    outdir, recalc = args[0], args[1]
    if len(args) > 2:
        import migrate97
        import extract97
        data = extract97.load(args[2])
        info = main(outdir, recalc, fill=lambda wb: migrate97.apply(wb, data), fill_report=migrate97.fill_report,
                    merged_path=merged_path, note=lambda wb: migrate97.note_sheet(wb, data))
        sys.exit(1 if migrate97.verify(info['src'], data) else 0)
    else:
        main(outdir, recalc, merged_path=merged_path)
