"""Build one industry's two books: a merged copy (entry + report sheets, local refs) is recalculated in LibreOffice to check every
formula, then the computed values are written into the real (linked) books so they open with numbers, the report book's external-link
cache is filled, filled-down formulas become shared formulas.
usage: build.py <行业代号> <输出资料夹> <recalc.py> [--demo] [--merged <合并验算档>]
  空白版: only the preset master data; --demo: the 示范版 data of demo_<行业>.py"""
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
if __name__ == '__main__':
    os.environ['IND'] = sys.argv[1]
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.external_link.external import ExternalLink, ExternalBook, ExternalSheetNames
from openpyxl.packaging.relationship import Relationship
from layout import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE, IND
from e_core import build_entry
from ebase import ENTRY_PRINT
from r_report import build_report
from rbase import PRINT
from inject import inject
from shared import share
from extlink import write_cache
import guide


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def run_recalc(path, recalc, timeout=3000):
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(res.stdout)
    except ValueError:
        return {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}


def recalc_merged(path, recalc, fill_entry=None, fill_report=None):
    wb = build_entry()
    if fill_entry:
        fill_entry(wb)
    build_report(wb, ext=False)
    if fill_report:
        fill_report(wb)
    for ws in wb.worksheets:       # LibreOffice leaves out hidden-column cells far below the visible rows when it saves xlsx
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    wb.save(path)
    return run_recalc(path, recalc)


def write_print_areas(path, areas):
    """print areas that end at a row worked out by a formula: openpyxl only writes plain ranges, so they go into workbook.xml"""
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
    bad = {'err': 0, 'time_txt': 0}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                t = z.read(n).decode('utf-8')
                bad['err'] += len(re.findall(r'<c [^>]*t="e"', t))
                bad['time_txt'] += len(re.findall(r't="str"[^>]*>(?:<f[^<]*</f>|<f[^>]*/>)?<v>00:00:00</v>', t))
    return bad


def report_sheets(wb_names):
    return [n for n in wb_names if n not in ENTRY_SHEETS]


def main(outdir, recalc, fill=None, fill_report=None, merged_path=None, shared=True, demo=False):
    guide.DEMO[0] = demo
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    merged = merged_path or os.path.join(outdir, '_merged_recalc.xlsx')
    info = recalc_merged(merged, recalc, fill, fill_report)
    info['recalc_s'] = round(time.time() - t0)
    print('merged recalc (build + LibreOffice):', info['recalc_s'], 's', flush=True)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'),
          flush=True)
    src = load_workbook(merged, data_only=True)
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
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc_settings(wb)
    rs = [ws.title for ws in wb.worksheets]
    wb.save(report_path)
    write_print_areas(report_path, PRINT)
    print('report injected:', inject(report_path, src, rs), flush=True)
    print('link cache:', write_cache(report_path, entry_path, ENTRY_SHEETS), flush=True)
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
    args = [a for a in sys.argv[2:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    demo = '--demo' in sys.argv
    fill = fill_report = None
    if demo:
        import importlib
        d = importlib.import_module(f'demo_{IND}')
        fill, fill_report = d.fill, getattr(d, 'fill_report', None)
    main(args[0], args[1], fill, fill_report, merged_path=mp, demo=demo)
