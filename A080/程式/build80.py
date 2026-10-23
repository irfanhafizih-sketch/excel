"""Build both A080 deliverables: a merged copy (entry + report sheets, local refs) is recalculated in LibreOffice to check
every formula, then the computed values are written into the real (linked) books so they open with numbers.
usage: build80.py <输出资料夹> <recalc.py> [<上传的日常表格 A080_加油站日常表格.xls>]
       with the upload, her 2026 data is moved in first (migrate80.py) and the totals are compared with her tables."""
import json
import os
import subprocess
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.external_link.external import ExternalLink, ExternalBook, ExternalSheetNames
from openpyxl.packaging.relationship import Relationship
from entry80 import build_entry
from report80 import build_report
from rbase80 import REPORT_SHEETS, HOME
from layout80 import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE
from inject import inject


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


def main(outdir, recalc, fill=None, fill_report=None):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    merged = os.path.join(outdir, '_merged_recalc.xlsx')
    info = recalc_merged(merged, recalc, fill, fill_report)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    src = load_workbook(merged, data_only=True)
    print('merged loaded', round(time.time() - t0), 's')

    entry_path = os.path.join(outdir, ENTRY_FILE)
    wb = build_entry()
    if fill:
        fill(wb)
    calc_settings(wb)
    wb.save(entry_path)
    print('entry injected:', inject(entry_path, src, ENTRY_SHEETS))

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
    print('report injected:', inject(report_path, src, REPORT_SHEETS))
    print('done', round(time.time() - t0), 's')
    info['src'] = src
    return info


if __name__ == '__main__':
    if len(sys.argv) > 3:
        import migrate80
        moved = []

        def fill(wb):
            moved[:] = [migrate80.fill(wb, sys.argv[3])]

        def fill_report(wb):
            migrate80.fill_report(wb)
        info = main(sys.argv[1], sys.argv[2], fill=fill, fill_report=fill_report)
        sys.exit(0 if migrate80.verify(info['src'], moved[0]) else 1)
    main(sys.argv[1], sys.argv[2])
