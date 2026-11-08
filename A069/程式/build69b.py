"""Build the delivered A069 workbook from her 2026-11-05 upload: apply r69b (销售合同登记, 销售登记 takes the contract's
data, the formula fixes), recalculate a copy in LibreOffice, check it, compare every value of the upload with the
rebuilt file, and write the computed values into the delivered file so it opens with numbers.
usage: build69b.py <媽媽上傳的 A069.xlsx> <輸出.xlsx> <xlsx skill 的 recalc.py>
The recalculated copy stays next to the output as <輸出>_recalc.xlsx (every column visible; not for delivery)."""
import collections
import datetime
import os
import re
import shutil
import sys
import time
import warnings
import zipfile

warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook

import r69b
from build69 import run_recalc
from unhide import unhide
from inject import inject

NEW_AREA = (f'{r69b.CON}!$A$1:INDEX({r69b.CON}!${r69b.CON_LAST}$1:${r69b.CON_LAST}${r69b.CON_ROWS[-1]},'
            f'MIN({r69b.CON_ROWS[-1]},_参!$B$30))')


def restore_print_areas(src, path):
    """openpyxl drops print areas that end at a row worked out by a formula: copy them back from the upload's
    workbook.xml by sheet name (数据校验 now lists down to row 489), and add the one of 销售合同登记."""
    with zipfile.ZipFile(src) as z:
        orig = z.read('xl/workbook.xml').decode('utf-8')
    names = re.findall(r'<sheet [^>]*?name="([^"]+)"', orig)
    areas = {}
    for idx, text in re.findall(r'<definedName name="_xlnm\.Print_Area" localSheetId="(\d+)"[^>]*>([^<]*)</definedName>', orig):
        if 'INDEX(' in text:
            areas[names[int(idx)]] = text
    last = r69b.LIST_TOP + r69b.LIST_N - 1
    assert '$G$1:$G$459,' in areas['数据校验']
    areas['数据校验'] = areas['数据校验'].replace('$G$1:$G$459,', f'$G$1:$G${last},')
    areas[r69b.CON] = NEW_AREA
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/workbook.xml':
                text = data.decode('utf-8')
                sheets = re.findall(r'<sheet [^>]*?name="([^"]+)"', text)
                for sheet, area in areas.items():
                    idx = sheets.index(sheet)
                    entry = f'<definedName name="_xlnm.Print_Area" localSheetId="{idx}">{area}</definedName>'
                    pat = re.compile(rf'<definedName name="_xlnm.Print_Area" localSheetId="{idx}"[^>]*>[^<]*</definedName>')
                    text, n = pat.subn(lambda m: entry, text)
                    if n:
                        continue
                    later = [m for m in re.finditer(r'<definedName name="_xlnm.Print_Area" localSheetId="(\d+)"', text)
                             if int(m.group(1)) > idx]
                    at = later[0].start() if later else text.index('</definedNames>')
                    text = text[:at] + entry + text[at:]
                data = text.encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, path)
    return sorted(areas)


def new_ref(sheet, r, c):
    """where cell (r, c) of the upload is now: 数据校验 A9:G16 moved down a row; 首页 got 4 guide rows at 92 and the
    contract reminder at 47"""
    if sheet == '数据校验' and 9 <= r <= 16 and c <= 7:
        return r + 1, c
    if sheet == '首页':
        if r >= 92:
            return r + 5, c
        if r >= 47:
            return r + 1, c
    return r, c


def _num(x):
    """dates and numbers compare as serial numbers (LibreOffice gives some hidden helper dates back as dates)"""
    if isinstance(x, datetime.datetime):
        return (x - datetime.datetime(1899, 12, 30)).total_seconds() / 86400
    return x


def compare(old_wb, new_wb, tol=0.005):
    diffs = []
    for ws in old_wb.worksheets:
        nws = new_wb[ws.title]
        for row in ws.iter_rows():
            for cell in row:
                v = _num(cell.value)
                if v is None:
                    continue
                r, c = new_ref(ws.title, cell.row, cell.column)
                w = _num(nws.cell(r, c).value)
                if isinstance(v, (int, float)) and isinstance(w, (int, float)):
                    if abs(v - w) > tol:
                        diffs.append((ws.title, cell.coordinate, v, w))
                elif (v if v != '' else None) != (w if w != '' else None):
                    diffs.append((ws.title, cell.coordinate, v, w))
    return diffs


def report(diffs, per_sheet=12):
    by = collections.defaultdict(list)
    for d in diffs:
        by[d[0]].append(d)
    for sheet, ds in by.items():
        print(f'   {sheet}: {len(ds)} 格')
        for d in ds[:per_sheet]:
            print('      ', d[1], repr(d[2])[:70], '→', repr(d[3])[:70])


def main(src, dst, recalc):
    t0 = time.time()
    log = lambda *a: print(f'[{time.time() - t0:6.1f}s]', *a, flush=True)
    wb = load_workbook(src)
    log('loaded')
    r69b.run_all(wb, log)
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False
    wb.save(dst)
    log('saved; print areas:', restore_print_areas(src, dst))
    calc = os.path.splitext(dst)[0] + '_recalc.xlsx'
    unhide(dst, calc)
    info = run_recalc(calc, recalc)
    log('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
        info.get('error_summary') or info.get('raw') or '')
    ok = info.get('total_errors') == 0
    new = load_workbook(calc, data_only=True)
    old = load_workbook(src, data_only=True)
    diffs = compare(old, new)
    print(f'   跟上傳檔比：{len(diffs)} 格不一樣')
    report(diffs)
    v = new['数据校验']
    print('   数据校验 ✗', v['C4'].value, '⚠', v['F4'].value, '（上傳檔', old['数据校验']['C4'].value,
          old['数据校验']['F4'].value, '）')
    c = new[r69b.CON]
    for r in range(5, 8):
        print('  ', r69b.CON, r, [c.cell(r, k).value for k in range(1, 23)])
    stats = inject(dst, new, new.sheetnames)
    log('values written:', sum(n for n, _ in stats.values()), 'formula cells')
    print('ALL OK' if ok else 'CHECK FAILED')
    return ok


if __name__ == '__main__':
    sys.exit(0 if main(sys.argv[1], sys.argv[2], sys.argv[3]) else 1)
