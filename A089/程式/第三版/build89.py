"""Build both A089 药品代理商 books: a merged copy (entry + report sheets, local refs, all columns unhidden) is recalculated in LibreOffice
to check every formula, then the computed values are written into the real (linked) books so they open with numbers, the print
areas that end at a worked-out row go into workbook.xml, and the filled-down formulas become shared formulas.
usage: build89.py <输出资料夹> <recalc.py> [<她传的录入本>] [--merged <合并验算档>]
  without her book: the template with the base data of presets89 (空白范本/);
  with it (原版/2026-12-01/A089-1_录入本.xlsx, 第三版 = her layout): migrate89 copies her data in cell by cell (this is 最新版/), then
  migrate89.verify() prints the checks. test89.py --pair builds 示范/ with fill functions.
The merged copy goes to <输出资料夹>/_merged_recalc.xlsx unless --merged gives another path (keep it out of 最新版/)."""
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
from entry89 import build_entry
ENTRY_PRINT = {}
from report89 import build_report
from rbase89 import REPORT_SHEETS, PRINT
from layout89 import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE
from inject import inject
from shared import share
from extlink89 import write_cache


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def run_recalc(path, recalc, timeout=2400):
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(res.stdout)
    except ValueError:
        return {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}


def recalc_merged(path, recalc, fill_entry=None, fill_report=None, presets=None):
    """entry + report sheets in one workbook (local refs); fill_entry(wb) adds data to the entry sheets,
    fill_report(wb) sets selectors on the report sheets; then recalc in LibreOffice."""
    wb = build_entry(presets)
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


def scan_cached(path):
    """(cells whose cached value is a time written as text like "00:00:00", cells whose cached value is an error)"""
    tt = er = 0
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                x = z.read(n).decode('utf-8')
                tt += len(re.findall(r't="str">(?:<f[^>]*>[^<]*</f>|<f[^>]*/>)<v>\d\d:\d\d:\d\d</v>', x))
                er += len(re.findall(r't="e"', x))
    return tt, er


def main(outdir, recalc, fill=None, fill_report=None, merged_path=None, shared=True, merged_only=False, presets=None):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    merged = merged_path or os.path.join(outdir, '_merged_recalc.xlsx')
    info = recalc_merged(merged, recalc, fill, fill_report, presets)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'),
          round(time.time() - t0), 's', flush=True)
    src = load_workbook(merged, data_only=True)
    print('merged loaded', round(time.time() - t0), 's', flush=True)
    info['src'] = src
    info['merged'] = merged
    if merged_only:
        return info

    entry_path = os.path.join(outdir, ENTRY_FILE)
    wb = build_entry(presets)
    if fill:
        fill(wb)
    calc_settings(wb)
    wb.save(entry_path)
    write_print_areas(entry_path, ENTRY_PRINT)
    print('entry injected:', inject(entry_path, src, ENTRY_SHEETS), flush=True)
    if shared:
        share(entry_path)                      # filled-down formulas -> shared formulas (smaller, opens faster)

    report_path = os.path.join(outdir, REPORT_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    build_report(wb, ext=True)
    if fill_report:
        fill_report(wb)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc_settings(wb)
    wb.save(report_path)
    write_print_areas(report_path, PRINT)
    print('report injected:', inject(report_path, src, REPORT_SHEETS), flush=True)
    # the link's cache: what Excel / WPS use for the 录入本 cells while the link is not updated (otherwise they are blank / #REF!)
    print('link cache (cells read, cached values):', write_cache(report_path, entry_path, ENTRY_SHEETS), flush=True)
    if shared:
        share(report_path)
    sizes = {os.path.basename(p): round(os.path.getsize(p) / 1e6, 2) for p in (entry_path, report_path)}
    print('sizes:', sizes, 'MB')
    sc = {os.path.basename(p): scan_cached(p) for p in (entry_path, report_path)}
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
        import migrate89
        src = args[2]
        res = {}

        def fill(wb):
            out = migrate89.apply(src, wb)
            migrate89.task_pre(wb, out['task_done'])
            res.update(out)
        info = main(outdir, recalc, fill=fill, fill_report=migrate89.fill_report, merged_path=merged_path)
        migrate89.verify(info['src'], res)
    else:
        import presets89
        main(outdir, recalc, merged_path=merged_path, presets=presets89)
