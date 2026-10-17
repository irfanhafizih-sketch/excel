"""Build both A077 deliverables: a merged copy is recalculated in LibreOffice to check every formula,
then the computed values are written into the real (linked) books so they open with numbers."""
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


def recalc_merged(path, recalc, fill=None):
    """build entry + report sheets in one workbook (local refs), optionally add test data, recalc it."""
    wb = build_entry()
    if fill:
        fill(wb)
    build_report(wb, ext=False)
    wb.save(path)
    res = subprocess.run([sys.executable, recalc, path, '1500'], capture_output=True, text=True)
    try:
        info = json.loads(res.stdout)
    except ValueError:
        info = {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}
    return info


def main(outdir, recalc):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    merged = os.path.join(outdir, '_merged_recalc.xlsx')
    info = recalc_merged(merged, recalc)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    src = load_workbook(merged, data_only=True)
    print('merged loaded', round(time.time() - t0), 's')

    entry_path = os.path.join(outdir, ENTRY_FILE)
    wb = build_entry()
    calc_settings(wb)
    wb.save(entry_path)
    print('entry injected:', inject(entry_path, src, ENTRY_SHEETS))

    report_path = os.path.join(outdir, REPORT_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    build_report(wb, ext=True)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc_settings(wb)
    wb.save(report_path)
    print('report injected:', inject(report_path, src, REPORT_SHEETS))
    print('done', round(time.time() - t0), 's')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
