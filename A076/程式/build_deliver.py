"""Build both deliverables, verify via a merged LibreOffice recalculation, and store the computed values."""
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
from entry import extract, migrate, build_entry
from report import build_report, REPORT_SHEETS
from layout import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE
from inject import inject

orig, outdir, recalc = sys.argv[1], sys.argv[2], sys.argv[3]
os.makedirs(outdir, exist_ok=True)
t0 = time.time()
d = migrate(extract(orig))


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


# 1) merged copy for LibreOffice
merged = os.path.join(outdir, '_merged_recalc.xlsx')
wb = build_entry(d)
build_report(wb, ext=False)
wb.save(merged)
print('merged built', round(time.time() - t0), 's')
res = subprocess.run([sys.executable, recalc, merged, '1500'], capture_output=True, text=True)
info = json.loads(res.stdout)
print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary'))
src = load_workbook(merged, data_only=True)
print('merged loaded', round(time.time() - t0), 's')

# 2) entry book
entry_path = os.path.join(outdir, ENTRY_FILE)
wb = build_entry(d)
calc_settings(wb)
wb.save(entry_path)
print('entry injected:', inject(entry_path, src, ENTRY_SHEETS))

# 3) report book with an external link to the entry book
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
