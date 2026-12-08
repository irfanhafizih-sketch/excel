"""Build the three books: a merged copy (order + entry + report sheets, local refs) is recalculated in LibreOffice to check every
formula, then the computed values are written into the real (linked) books so they open with numbers, and the report book's
external-link caches ([1] 录入本, [2] 订单本) are filled (Excel / WPS show those values when the links are not updated).
usage: build115.py <输出资料夹> <recalc.py> [<原版资料夹>] [--merged <合并验算档>]
  given her files: her history is put in (extract115 / migrate115) and checked against her figures (= 最新版/); without: the empty template.
  test115.py --pair builds 示范/ with fill functions."""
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
from entry115 import build_entry
from ebase115 import ENTRY_PRINT
from report115 import build_report
from rbase115 import REPORT_SHEETS, PRINT
from layout115 import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE, ORDER_FILE, OB_START
from order115 import build_order, order_sheets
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


def recalc_merged(path, recalc, fill_entry=None, fill_report=None, fill_order=None, start=OB_START):
    """order + entry + report sheets in one workbook (local refs); fill_entry(wb) adds data to the entry sheets, fill_order(wb) pastes
    orders into the month sheets and fills the bindings, fill_report(wb) sets selectors on the report sheets; then recalc in LibreOffice."""
    wb = build_entry()
    if fill_entry:
        fill_entry(wb)
    build_order(start, wb=wb)
    if fill_order:
        fill_order(wb)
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


def link(wb, files):
    for fname, sheets in files:
        el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(sheets)), id='rId1'))
        el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                    Target=fname, TargetMode='External', Id='rId1')
        wb._external_links.append(el)


def main(outdir, recalc, fill=None, fill_report=None, fill_order=None, merged_name='_merged_recalc.xlsx', shared=True, merged_path=None,
         start=OB_START):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    merged = merged_path or os.path.join(outdir, merged_name)
    t1 = time.time()
    info = recalc_merged(merged, recalc, fill, fill_report, fill_order, start)
    info['recalc_s'] = round(time.time() - t1)
    print('merged recalc (build + LibreOffice):', info['recalc_s'], 's', flush=True)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'),
          flush=True)
    src = load_workbook(merged, data_only=True)
    print('merged loaded', round(time.time() - t0), 's', flush=True)

    osheets = order_sheets(start)
    order_path = os.path.join(outdir, ORDER_FILE)
    wb = build_order(start)
    if fill_order:
        fill_order(wb)
    calc_settings(wb)
    wb.save(order_path)
    print('order injected:', inject(order_path, src, osheets), flush=True)

    entry_path = os.path.join(outdir, ENTRY_FILE)
    wb = build_entry()
    if fill:
        fill(wb)
    calc_settings(wb)
    wb.save(entry_path)
    write_print_areas(entry_path, ENTRY_PRINT)
    print('entry injected:', inject(entry_path, src, ENTRY_SHEETS), flush=True)

    report_path = os.path.join(outdir, REPORT_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    build_report(wb, ext=True)
    if fill_report:
        fill_report(wb)
    link(wb, [(ENTRY_FILE, ENTRY_SHEETS), (ORDER_FILE, osheets)])
    calc_settings(wb)
    wb.save(report_path)
    write_print_areas(report_path, PRINT)
    print('report injected:', inject(report_path, src, REPORT_SHEETS), flush=True)
    print('link cache [1] (cells read, cached values):', write_cache(report_path, entry_path, ENTRY_SHEETS, 1), flush=True)
    print('link cache [2] (cells read, cached values):', write_cache(report_path, order_path, osheets, 2), flush=True)
    if shared:
        share(order_path)                      # filled-down formulas -> shared formulas (smaller, opens faster)
        share(entry_path)
        share(report_path)
    paths = (order_path, entry_path, report_path)
    print('sizes:', {os.path.basename(p): round(os.path.getsize(p) / 1e6, 2) for p in paths}, 'MB', flush=True)
    for p in paths:
        print('cached values', os.path.basename(p), check_cached(p), flush=True)
    print('done', round(time.time() - t0), 's', flush=True)
    info['src'] = src
    return info


def migrated(outdir, recalc, src_dir, merged_path=None):
    import extract115
    import migrate115
    d = extract115.extract(src_dir)
    info = main(outdir, recalc, lambda wb: migrate115.fill(wb, d), migrate115.fill_report, lambda wb: migrate115.fill_order(wb, d),
                merged_path=merged_path)
    res = migrate115.verify(info['src'], d)
    bad = [(a, g, w) for a, g, w in res if g is None or abs((g or 0) - w) > 0.005]
    print('verify', len(res) - len(bad), '/', len(res), 'ok')
    for a, g, w in bad:
        print('   ', a, 'got', g, 'want', w)
    return info


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    if len(args) > 2:
        migrated(args[0], args[1], args[2], merged_path=mp)
    else:
        main(args[0], args[1], merged_path=mp)
