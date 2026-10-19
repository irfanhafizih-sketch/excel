"""Build both A054 deliverables: a merged copy (entry + report sheets, local references) is recalculated in LibreOffice to
check every formula, then the computed values are written into the real (linked) books so they open with numbers.

python build54.py <输出资料夹> <xlsx skill 的 recalc.py> [<出纳日记账.xlsx> <原嘉禾矿业财务.xlsx>]
with the two upload paths the real data (三矿／六矿现金、3矿／6矿物资、铜精矿批次和化验、黄金销售) is moved in."""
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
from entry54 import build_entry
from report54 import build_report, REPORT_SHEETS
from layout54 import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE, MSG
from inject import inject


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def recalc_merged(path, recalc, fill=None, home=None, timeout=3000, extra=None):
    """build entry + report sheets in one workbook (local refs), optionally add data / extra report sheets, recalc it."""
    wb = build_entry()
    if fill:
        fill(wb)
    build_report(wb, ext=False)
    if extra:
        extra(wb, False)
    if home:
        for k, v in home.items():
            wb['首页'][k] = v
    wb.save(path)
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        info = json.loads(res.stdout)
    except ValueError:
        info = {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}
    return info


def write_pair(outdir, src, fill=None, home=None, entry_name=ENTRY_FILE, report_name=REPORT_FILE, extra=None):
    """write the real entry book and the linked report book, with the values of the recalculated merged copy."""
    entry_path = os.path.join(outdir, entry_name)
    wb = build_entry()
    if fill:
        fill(wb)
    calc_settings(wb)
    wb.save(entry_path)
    st = inject(entry_path, src, ENTRY_SHEETS + [MSG])
    report_path = os.path.join(outdir, report_name)
    wb = Workbook()
    wb.remove(wb.active)
    build_report(wb, ext=True)
    extra_sheets = extra(wb, True) if extra else []
    if home:
        for k, v in home.items():
            wb['首页'][k] = v
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS) + [MSG]), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=entry_name, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc_settings(wb)
    wb.save(report_path)
    st2 = inject(report_path, src, REPORT_SHEETS + list(extra_sheets))
    return entry_path, report_path, st, st2


def real_fill(journal_path, fin_path):
    from migrate54 import fill_real
    return lambda wb: fill_real(wb, journal_path, fin_path)


def main(outdir, recalc, journal_path=None, fin_path=None):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    fill = real_fill(journal_path, fin_path) if journal_path else None
    merged = os.path.join(outdir, '_merged_recalc.xlsx')
    info = recalc_merged(merged, recalc, fill)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'),
          round(time.time() - t0), 's')
    src = load_workbook(merged, data_only=True)
    e, r_, st, st2 = write_pair(outdir, src, fill)
    print('entry', os.path.getsize(e), 'report', os.path.getsize(r_), 'done', round(time.time() - t0), 's')


if __name__ == '__main__':
    main(*sys.argv[1:5])
