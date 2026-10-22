"""A066 second revision (二次修改): applies every change to the workbook the client uploaded, keeping her data.
usage: revise66.py <uploaded A066.xlsx> <output.xlsx> [--upto inputs|helpers|reports]"""
import json
import os
import re
import shutil
import sys
import time
import warnings
import zipfile

warnings.filterwarnings('ignore')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook

import r66master
import r66input
import r66helpers
import r66reports

# print areas that end at a row worked out by a formula (openpyxl can only keep plain ranges; put them back after saving)
DYNAMIC_PRINT_AREAS = {
    '应收账款': "'应收账款'!$A$1:INDEX('应收账款'!$AH$1:$AH$306,'应收账款'!$AJ$5)",
    '应收对账': "'应收对账'!$A$6:INDEX('应收对账'!$H$1:$H$937,'应收对账'!$L$15)",
}


def revise(src, dst, upto='all', log=print):
    wb = load_workbook(src)
    log('loaded')
    report = {}
    # ---- data fixes in the original layout
    report['master_fixes'] = r66master.fix_master_data(wb)
    report['rows'] = [list(map(str, x)) for x in r66input.fix_rows(wb)]
    log('data fixes')
    # ---- master data
    report['挂靠'] = r66master.add_project_mode(wb)
    r66master.merge_master(wb)
    log('基本信息 merged')
    # ---- input sheets
    report['人员自动行数'] = r66input.shouzhi(wb)
    r66input.other_inputs(wb)
    r66input.master_blocks(wb)
    log('input sheets')
    if upto != 'inputs':
        # ---- helpers
        r66helpers.params(wb)
        r66helpers.table(wb)
        r66helpers.shou(wb)
        r66helpers.fu(wb)
        r66helpers.kao(wb)
        r66helpers.ying(wb)
        r66helpers.hui(wb)
        log('helpers')
        if upto != 'helpers':
            # ---- reports
            r66reports.run_all(wb, report, log)
    wb.calculation.calcId = 191029          # same as the uploaded file; the delivered copy carries computed values
    wb.calculation.fullCalcOnLoad = False
    wb.save(dst)
    if upto == 'all':
        restore_print_areas(dst)
    log('saved', dst)
    with open(os.path.splitext(dst)[0] + '_changes.json', 'w', encoding='utf-8') as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    return report


def restore_print_areas(path):
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/workbook.xml':
                text = data.decode('utf-8')
                for sheet, area in DYNAMIC_PRINT_AREAS.items():
                    pat = re.compile(r'(<definedName name="_xlnm.Print_Area" localSheetId="\d+"[^>]*>)'
                                     + re.escape(f"'{sheet}'!") + r'[^<]*(</definedName>)')
                    text, n = pat.subn(lambda m: m.group(1) + area + m.group(2), text)
                    assert n == 1, (sheet, n)
                data = text.encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, path)


def main():
    src, dst = sys.argv[1], sys.argv[2]
    upto = sys.argv[sys.argv.index('--upto') + 1] if '--upto' in sys.argv else 'all'
    t0 = time.time()
    revise(src, dst, upto, lambda *a: print(f'[{time.time() - t0:6.1f}s]', *a, flush=True))


if __name__ == '__main__':
    main()
