"""Write an entry book (optionally filled) + a linked report book into one folder, for link tests."""
import json
import os
import subprocess
import sys
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook
from openpyxl.workbook.external_link.external import ExternalLink, ExternalBook, ExternalSheetNames
from openpyxl.packaging.relationship import Relationship
from entry77 import build_entry
from report77 import build_report
from layout77 import ENTRY_SHEETS

RECALC = '/root/.claude/skills/synced/c52b2a13-e51a-440a-a7c1-760dcc920208_f2f7d2e1-08f1-46be-9b55-d11bd18c88d0/xlsx/scripts/recalc.py'


def linked_report(path, entry_name):
    wb = Workbook(); wb.remove(wb.active)
    build_report(wb, ext=True)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=entry_name, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    wb.calculation.calcId = 191029; wb.calculation.fullCalcOnLoad = False
    wb.save(path)


def entry_with(path, fill=None):
    wb = build_entry()
    if fill:
        fill(wb)
    wb.calculation.calcId = 191029; wb.calculation.fullCalcOnLoad = False
    wb.save(path)
    res = subprocess.run([sys.executable, RECALC, path, '900'], capture_output=True, text=True)
    info = json.loads(res.stdout)
    return {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}


if __name__ == '__main__':
    import test77
    out = sys.argv[1]
    os.makedirs(out, exist_ok=True)
    print('entry:', entry_with(os.path.join(out, 'A077-1_录入本.xlsx'), test77.fill))
    linked_report(os.path.join(out, 'A077-2_报表本.xlsx'), 'A077-1_录入本.xlsx')
    print('report written')
