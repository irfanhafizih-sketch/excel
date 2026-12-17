"""Build both books: a merged copy (entry + report sheets, local refs) is recalculated in LibreOffice to check every formula, then the
computed values are written into the real (linked) books so they open with numbers, and the report book's external-link cache is
filled (Excel / WPS show those values when the link is not updated).
usage: build118.py <输出资料夹> <recalc.py> [<原版资料夹>] [--merged <合并验算档>]   (with 原版资料夹: migrate118 fills the screenshot data = 最新版/;
       test118.py --pair builds 示范/ (file names A118-1_录入本（示范）.xlsx, A118-2_报表本（示范）.xlsx: the report book links to the 示范 entry book).
第二版（轻量版）: the trimmed entry sheets get formulas down to the rows the book uses + a reserve (fill118.sizes(book))."""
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
from entry118 import build_entry
from ebase118 import ENTRY_PRINT
from report118 import build_report
from rbase118 import REPORT_SHEETS, PRINT
from layout118 import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE, DEMO_ENTRY_FILE, DEMO_REPORT_FILE
import fill118
from inject import inject
from shared import share
from extlink import write_cache


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def run_recalc(path, recalc, timeout=3000):
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(res.stdout)
    except ValueError:
        return {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}


def recalc_merged(path, recalc, fill_entry=None, fill_report=None, sizes=None):
    """entry + report sheets in one workbook (local refs); fill_entry(wb) adds data to the entry sheets,
    fill_report(wb) sets selectors on the report sheets; then recalc in LibreOffice."""
    wb = build_entry(sizes)
    if fill_entry:
        fill_entry(wb)
    build_report(wb, ext=False)
    if fill_report:
        fill_report(wb)
    # LibreOffice leaves out hidden-column cells far below the visible rows when it saves xlsx: unhide them in this copy
    for ws in wb.worksheets:
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    wb.save(path)
    return run_recalc(path, recalc)


def write_print_areas(path, areas):
    """print areas that end at a row worked out by a formula ('sheet'!$A$3:INDEX(...)): openpyxl only writes plain ranges,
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


def main(outdir, recalc, book=None, fill_report=None, merged_name='_merged_recalc.xlsx', shared=True, merged_path=None, demo=False):
    """book: the data (fill118.fill); demo: the 示范 file names"""
    entry_file, report_file = (DEMO_ENTRY_FILE, DEMO_REPORT_FILE) if demo else (ENTRY_FILE, REPORT_FILE)
    sizes = fill118.sizes(book) if book else {}
    fill = (lambda wb: fill118.fill(wb, book)) if book else None
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    merged = merged_path or os.path.join(outdir, merged_name)
    t1 = time.time()
    info = recalc_merged(merged, recalc, fill, fill_report, sizes)
    info['recalc_s'] = round(time.time() - t1)
    print('merged recalc (build + LibreOffice):', info['recalc_s'], 's', flush=True)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'),
          flush=True)
    src = load_workbook(merged, data_only=True)
    print('merged loaded', round(time.time() - t0), 's', flush=True)

    entry_path = os.path.join(outdir, entry_file)
    wb = build_entry(sizes)
    if fill:
        fill(wb)
    calc_settings(wb)
    wb.save(entry_path)
    write_print_areas(entry_path, ENTRY_PRINT)
    print('entry injected:', inject(entry_path, src, ENTRY_SHEETS), flush=True)

    report_path = os.path.join(outdir, report_file)
    wb = Workbook()
    wb.remove(wb.active)
    build_report(wb, ext=True)
    if fill_report:
        fill_report(wb)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=entry_file, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc_settings(wb)
    wb.save(report_path)
    write_print_areas(report_path, PRINT)
    print('report injected:', inject(report_path, src, REPORT_SHEETS), flush=True)
    print('link cache (cells read, cached values):', write_cache(report_path, entry_path, ENTRY_SHEETS), flush=True)
    if shared:
        share(entry_path)                      # filled-down formulas -> shared formulas (smaller, opens faster)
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
    book = None
    if len(args) > 2:                               # 原版资料夹：截图上的账户、期初、12 月 1 日的流水（就是最新版）
        import migrate118
        migrate118.load(args[2])
        migrate118.prepare()
        book = migrate118.book()
    info = main(args[0], args[1], book=book, fill_report=None, merged_path=mp)
    if len(args) > 2:
        bad = migrate118.verify(info['src'])
        print('verify:', 'ok' if not bad else bad)
        import test118
        test118.model_check(info['src'], migrate118.book())
