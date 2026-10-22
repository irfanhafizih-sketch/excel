"""Build both A081 deliverables: a merged copy (entry + report sheets, local refs) is recalculated in LibreOffice to check
every formula, then the computed values are written into the real (linked) books so they open with numbers.
usage: build81.py <输出资料夹> <recalc.py> [<上传的现有表格 A081_现有表格.xlsx>]
       with the upload, her 2026 日报明细 is moved in first (migrate81.py) and our amounts are compared with hers."""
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
from entry81 import build_entry
from report81 import build_report
from rbase81 import REPORT_SHEETS, HOME
from layout81 import ENTRY_SHEETS, ENTRY_FILE, REPORT_FILE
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
    # LibreOffice leaves out hidden-column cells far below the visible rows when it saves xlsx: unhide them in this copy
    for ws in wb.worksheets:
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    wb.save(path)
    return run_recalc(path, recalc)


def main(outdir, recalc, fill=None, fill_report=None):
    """fill / fill_report: optional functions that put data into the entry sheets / set selectors on the report
    (test81 uses them to make the 示范 pair from the synthetic books)."""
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


def verify_migration(src, moved):
    """采购、销售、司机运费 per month: what the entry book computes vs her 日报 (最终结算金额, 最终结算运费)"""
    from layout81 import RB, RBc, R0
    rb, gd, fy, her = moved
    ws = src[RB]
    ours = {}
    for i in range(len(rb)):
        ym = ws[f'{RBc["ym"]}{R0 + i}'].value
        t = ours.setdefault(ym, [0.0, 0.0, 0.0])
        t[0] += ws[f'{RBc["b_gross"]}{R0 + i}'].value or 0
        t[1] += ws[f'{RBc["s_gross"]}{R0 + i}'].value or 0
        t[2] += ws[f'{RBc["f_drv"]}{R0 + i}'].value or 0
    bad = 0
    print('月份    她的采购        我们的采购      她的销售        我们的销售      她的运费      我们的运费')
    for ym in sorted(her):
        h, o = her[ym], ours.get(ym, [0.0] * 3)
        print(f'{ym}  {h[0]:14,.2f}  {o[0]:14,.2f}  {h[2]:14,.2f}  {o[1]:14,.2f}  {h[4]:12,.2f}  {o[2]:12,.2f}')
        bad += abs(h[0] - o[0]) > 1 or abs(h[2] - o[1]) > 1 or abs(h[4] - o[2]) > 0.5
    tips = [ws[f'{RBc["tip"]}{R0 + i}'].value for i in range(len(rb))]
    red = [t for t in tips if t and not t.startswith('注意') and not t.startswith('（')]
    print('日报', len(rb), '行（直发', sum(1 for d in rb if d['type'] == '直发'), '），固定资产', len(gd), '，费用登记', len(fy),
          '；红色提示', len(red), set(red) if red else '', '；差额超过的月份', bad)
    import migrate81
    for n in migrate81.NOTES:
        print('  没搬：', n)
    return bad == 0 and not red


if __name__ == '__main__':
    if len(sys.argv) > 3:
        import migrate81
        moved = []

        def fill(wb):
            moved[:] = [migrate81.fill(wb, sys.argv[3])]
        info = main(sys.argv[1], sys.argv[2], fill=fill)
        sys.exit(0 if verify_migration(info['src'], moved[0]) else 1)
    main(sys.argv[1], sys.argv[2])
