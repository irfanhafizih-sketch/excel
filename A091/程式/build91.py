"""Build the three A091 books: a merged copy (all sheets of the three books, local refs, all columns unhidden) is recalculated in
LibreOffice to check every formula, then the computed values are written into the real books (book 2 linked to book 1 as [1];
the report book linked to book 1 as [1] and book 2 as [2]) so they open with numbers; the print areas that end at a worked-out row go
into workbook.xml, and the filled-down formulas become shared formulas.
usage: build91.py <输出资料夹> <recalc.py> [<原版资料夹>] [--merged <合并验算档>]
  without 原版资料夹: the empty template (only the presets); with it: migrate91 moves her upload in (this is 最新版/) and prints the checks.
  test91.py --pair builds 示范/ with fill functions."""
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
from base91 import define_names, PRINT
from layout91 import *
import books91
import report91
from inject import inject
from shared import share

NOTE_SHEET = '搬资料说明'


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def run_recalc(path, recalc, timeout=3600):
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(res.stdout)
    except ValueError:
        return {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}


def build_merged(fill=None, fill_report=None, with_report=True):
    wb = Workbook()
    wb.remove(wb.active)
    books91.build_jxc(wb, True)
    books91.build_zjb(wb, True)
    if with_report:
        report91.build_report(wb, True)
    if fill:
        fill(wb)
    if fill_report and with_report:
        fill_report(wb)
    define_names(wb, {1, 2, 3} if with_report else {1, 2})
    for ws in wb.worksheets:
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    return wb


def recalc_merged(path, recalc, fill=None, fill_report=None, with_report=True):
    wb = build_merged(fill, fill_report, with_report)
    wb.save(path)
    return run_recalc(path, recalc)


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
    for k, (fname, sheets) in enumerate(files, 1):
        el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(sheets)), id='rId1'))
        el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                    Target=fname, TargetMode='External', Id='rId1')
        wb._external_links.append(el)


def main(outdir, recalc, fill=None, fill_report=None, merged_path=None, shared=True, merged_only=False, note=None):
    """fill(wb) writes data into the book-1/book-2 sheets (merged copy or the real books), fill_report(wb) sets report selectors,
    note(wb) adds the 搬资料说明 sheet to book 1"""
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    merged = merged_path or os.path.join(outdir, '_merged_recalc.xlsx')

    def fill_all(wb):
        if fill:
            fill(wb)
        if note:
            note(wb)
    info = recalc_merged(merged, recalc, fill_all, fill_report)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'),
          round(time.time() - t0), 's', flush=True)
    src = load_workbook(merged, data_only=True)
    print('merged loaded', round(time.time() - t0), 's', flush=True)
    info['src'] = src
    info['merged'] = merged
    if merged_only:
        return info
    paths = []
    # ---- book 1
    p1 = os.path.join(outdir, JXC_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    books91.build_jxc(wb, False)
    if fill:
        fill(wb)
    if fill_report:                      # the 进销存 look-ups (进销存汇总表、供应商对账) have selections too
        fill_report(wb)
    names1 = list(JXC_SHEETS)
    if note:
        note(wb)
        names1.append(NOTE_SHEET)
    define_names(wb, {1})
    calc_settings(wb)
    wb.save(p1)
    write_print_areas(p1, PRINT[1])
    print('book 1 injected:', sum(v[1] for v in inject(p1, src, names1).values()), flush=True)
    paths.append(p1)
    # ---- book 2
    p2 = os.path.join(outdir, ZJB_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    books91.build_zjb(wb, False)
    if fill:
        fill(wb)
    define_names(wb, {2})
    link(wb, [(JXC_FILE, names1)])
    calc_settings(wb)
    wb.save(p2)
    print('book 2 injected:', sum(v[1] for v in inject(p2, src, ZJB_SHEETS).values()), flush=True)
    paths.append(p2)
    # ---- book 3
    p3 = os.path.join(outdir, REPORT_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    report91.build_report(wb, False)
    if fill_report:
        fill_report(wb)
    define_names(wb, {3})
    link(wb, [(JXC_FILE, names1), (ZJB_FILE, ZJB_SHEETS)])
    calc_settings(wb)
    wb.save(p3)
    write_print_areas(p3, PRINT[3])
    print('book 3 injected:', sum(v[1] for v in inject(p3, src, REPORT_SHEETS).values()), flush=True)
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
        import migrate91
        data = migrate91.load(args[2])
        info = main(outdir, recalc, fill=lambda wb: migrate91.apply(wb, data), fill_report=migrate91.fill_report,
                    merged_path=merged_path, note=lambda wb: migrate91.note_sheet(wb, data))
        migrate91.verify(info['src'], data)
    else:
        main(outdir, recalc, merged_path=merged_path)
