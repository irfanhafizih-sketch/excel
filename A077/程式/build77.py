"""Build both A077 deliverables (第二版): a merged copy is recalculated in LibreOffice to check every formula,
then the computed values are written into the real (linked) books so they open with numbers.
usage: build77.py <输出资料夹> <recalc.py> [<媽媽上傳的录入本（工资表明细、产值表）>]"""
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
from entry77 import build_entry
from report77 import build_report, REPORT_SHEETS
from layout77 import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE
from inject import inject


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def run_recalc(path, recalc, timeout=1800):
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
    wb.save(path)
    return run_recalc(path, recalc)


def main(outdir, recalc, upload=None, fill=None, fill_report=None):
    """fill / fill_report: optional functions that put data into the entry sheets / set selectors on the report
    (used by test77 to make a linked pair of the synthetic books)."""
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    if upload:
        from migrate77 import fill_real
        fill = lambda wb: print('migrated:', fill_real(wb, upload))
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


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
