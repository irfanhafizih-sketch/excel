"""Build both books of one version (WD_VER=a 金额简录版, b 系统导入版): a merged copy (entry + report sheets, local refs) is recalculated
in LibreOffice to check every formula, then the computed values are written into the real (linked) books so they open with numbers,
and the report book's external-link cache is filled (Excel / WPS show those values when the link is not updated).
usage: WD_VER=a|b python3 -B build_wd.py <输出资料夹> <recalc.py> [--demo] [--merged <合并验算档>]
       空白版: the preset master data, no entries; --demo: 示范版 (demo_wd.book())."""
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
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.external_link.external import ExternalLink, ExternalBook, ExternalSheetNames
from openpyxl.packaging.relationship import Relationship
from layout_wd import *
import entry_wd as EW
import ebase_wd as EB
import report_wd as RW
import rbase_wd as RB
import fill_wd as FW
import guide_wd as G
from inject import inject
from shared import share
from extlink import write_cache


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def run_recalc(path, recalc, timeout=5400):
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(res.stdout)
    except ValueError:
        return {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}


def entry_book(book):
    wb = EW.build_entry(FW.master(book) if book else None)
    if book:
        FW.fill(wb, book)
        if A and book.get('catalog'):
            FW.fill_catalog(wb, book)
    return wb


def merged_book(book, fill_report=None):
    wb = entry_book(book)
    names = list(EB.NAMES)
    RW.build_report(wb, ext=False, entry_names=names)
    if fill_report:
        fill_report(wb)
    return wb


def recalc_merged(path, recalc, book, fill_report=None):
    """entry + report sheets in one workbook (local refs), every column shown (LibreOffice leaves out hidden-column cells far below
    the visible rows when it saves xlsx), recalculated in LibreOffice"""
    wb = merged_book(book, fill_report)
    for ws in wb.worksheets:
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    wb.save(path)
    return run_recalc(path, recalc)


def write_print_areas(path, areas):
    """print areas that end at a row worked out by a formula ('sheet'!$A$1:INDEX(...)): openpyxl only writes plain ranges,
    so they go into workbook.xml after saving (one per sheet, in sheet order)"""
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


def check_cached(path):
    """the cached values written into a book: no error values, no 00:00:00 kept as text"""
    bad = {'err': 0, 'time_txt': 0}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                t = z.read(n).decode('utf-8')
                bad['err'] += len(re.findall(r'<c [^>]*t="e"', t))
                bad['time_txt'] += len(re.findall(r't="str"[^>]*>(?:<f[^<]*</f>|<f[^>]*/>)?<v>00:00:00</v>', t))
    return bad


def main(outdir, recalc, book=None, fill_report=None, merged_path=None, demo=False, shared=True):
    G.DEMO[0] = demo
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    merged = merged_path or os.path.join(outdir, '_merged_recalc.xlsx')
    info = recalc_merged(merged, recalc, book, fill_report)
    info['recalc_s'] = round(time.time() - t0)
    print('merged recalc (build + LibreOffice):', info['recalc_s'], 's', flush=True)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'),
          flush=True)
    src = load_workbook(merged, data_only=True)
    print('merged loaded', round(time.time() - t0), 's', flush=True)

    entry_path = os.path.join(outdir, ENTRY_FILE)
    wb = entry_book(book)
    entry_sheets = list(wb.sheetnames)
    calc_settings(wb)
    wb.save(entry_path)
    write_print_areas(entry_path, EB.ENTRY_PRINT)
    print('entry injected:', inject(entry_path, src, entry_sheets), flush=True)

    report_path = os.path.join(outdir, REPORT_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    RW.build_report(wb, ext=True)
    if fill_report:
        fill_report(wb)
    report_sheets = list(wb.sheetnames)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=entry_sheets), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc_settings(wb)
    wb.save(report_path)
    write_print_areas(report_path, RB.PRINT)
    print('report injected:', inject(report_path, src, report_sheets), flush=True)
    print('link cache (cells read, cached values):', write_cache(report_path, entry_path, entry_sheets), flush=True)
    if shared:
        share(entry_path)
        share(report_path)
    print('sizes:', {os.path.basename(p): round(os.path.getsize(p) / 1e6, 2) for p in (entry_path, report_path)}, 'MB', flush=True)
    for p in (entry_path, report_path):
        print('cached values', os.path.basename(p), check_cached(p), flush=True)
    print('done', round(time.time() - t0), 's', flush=True)
    info['src'] = src
    return info


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    demo = '--demo' in sys.argv
    bk = None
    if demo:
        import demo_wd as DM
        bk = DM.book()
    main(args[0], args[1], book=bk, merged_path=mp, demo=demo)
