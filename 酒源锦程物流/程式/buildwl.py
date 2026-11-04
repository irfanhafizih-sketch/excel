"""Build both deliverables of the 酒源物流＋锦程物流 ledger: a merged copy (entry + report sheets, local refs) is recalculated in LibreOffice to check
every formula, then the computed values are written into the real (linked) books so they open with numbers.
usage: buildwl.py <输出资料夹> <recalc.py> [<酒源物流经营台账.xlsx> <锦程物流经营台账.xlsx>]   (给了她的两本就搬资料，并跟原表的数字比对)"""
import json
import os
import pickle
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
from entrywl import build_entry
from reportwl import build_report
from rbasewl import REPORT_SHEETS, PRINT
from layoutwl import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE, BZ
from inject import inject
from shared import share
import migratewl


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def run_recalc(path, recalc, timeout=2400):
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(res.stdout)
    except ValueError:
        return {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}


def recalc_merged(path, recalc, fill_entry=None, fill_report=None):
    """entry + report sheets in one workbook (local refs); fill_entry(wb) adds data to the entry sheets,
    fill_report(wb) sets selectors on the report sheets; then recalc in LibreOffice."""
    wb = build_entry()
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


def main(outdir, recalc, uploads=None, fill=None, fill_report=None, merged_name='_merged_recalc.xlsx'):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    data = None
    if uploads:
        data = migratewl.read(*uploads)
        fill_report = fill_report or migratewl.fill_report
        print(migratewl.report(data))
        fill = lambda wb: migratewl.apply(wb, data)
    merged = os.path.join(outdir, merged_name)
    info = recalc_merged(merged, recalc, fill, fill_report)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    src = load_workbook(merged, data_only=True)
    print('merged loaded', round(time.time() - t0), 's')
    if uploads:
        print('跟原表比，不一样的：', migratewl.verify(src, data))

    entry_path = os.path.join(outdir, ENTRY_FILE)
    wb = build_entry()
    if fill:
        fill(wb)
    calc_settings(wb)
    wb.save(entry_path)
    print('entry injected:', inject(entry_path, src, [n for n in wb.sheetnames]))
    share(entry_path)                          # filled-down formulas -> shared formulas (smaller, opens faster)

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
    print('report injected:', inject(report_path, src, REPORT_SHEETS))
    share(report_path)
    print('sizes:', {os.path.basename(p): round(os.path.getsize(p) / 1e6, 1) for p in (entry_path, report_path)}, 'MB')
    print('done', round(time.time() - t0), 's')
    info['src'] = src
    return info


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2], sys.argv[3:5] if len(sys.argv) > 4 else None)
