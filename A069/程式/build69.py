"""Build the delivered A069 workbook from her upload: apply r69 (合同总金额, 信用卡, 已收未收／已付未付, 发票状态),
recalculate a copy in LibreOffice, check it, compare every number with the upload's own values, and write the
computed values into the delivered file so it opens with numbers.
usage: build69.py <媽媽上傳的 A069.xlsx> <輸出.xlsx> <xlsx skill 的 recalc.py>
The recalculated copy stays next to the output as <輸出>_recalc.xlsx (every column visible; not for delivery)."""
import json
import os
import re
import shutil
import subprocess
import sys
import time
import warnings
import zipfile

warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL

import r69
from unhide import unhide
from inject import inject

# columns that moved: 销售登记 P → T (4 new before it), 采购登记 N → Q (3 new); 首页 rows 87+ moved down 5
MOVED = {'销售登记': (16, 4), '采购登记': (14, 3)}
HOME_AT, HOME_N = 87, len(r69.GUIDE)


def run_recalc(path, recalc, timeout=1800):
    res = subprocess.run([sys.executable, recalc, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(res.stdout)
    except ValueError:
        return {'raw': res.stdout[-2000:], 'err': res.stderr[-2000:]}


def restore_print_areas(src, path):
    """openpyxl drops print areas that end at a row worked out by a formula; copy them back from the upload's
    workbook.xml (with the moved columns of 销售登记 / 采购登记 renamed)."""
    with zipfile.ZipFile(src) as z:
        orig = z.read('xl/workbook.xml').decode('utf-8')
    names = re.findall(r'<sheet [^>]*?name="([^"]+)"', orig)
    areas = {}
    for idx, text in re.findall(r'<definedName name="_xlnm\.Print_Area" localSheetId="(\d+)"[^>]*>([^<]*)</definedName>', orig):
        if 'INDEX(' not in text:
            continue
        sheet = names[int(idx)]
        if sheet == '销售登记':
            text = text.replace('$P$1:$P$1504', '$T$1:$T$1504')
        if sheet == '采购登记':
            text = text.replace('$N$1:$N$1504', '$Q$1:$Q$1504')
        areas[sheet] = text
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
    """where cell (r, c) of the upload is now"""
    if sheet in MOVED:
        at, n = MOVED[sheet]
        if c >= at:
            c += n
    if sheet == '首页' and r >= HOME_AT:
        r += HOME_N
    return r, c


def compare(old_wb, new_wb, tol=0.005):
    """every value the upload shows, against the rebuilt file at the same (moved) place"""
    diffs = []
    for ws in old_wb.worksheets:
        nws = new_wb[ws.title]
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if v is None:
                    continue
                r, c = new_ref(ws.title, cell.row, cell.column)
                w = nws.cell(r, c).value
                if isinstance(v, (int, float)) and isinstance(w, (int, float)):
                    if abs(v - w) > tol:
                        diffs.append((ws.title, cell.coordinate, v, w))
                elif (v if v != '' else None) != (w if w != '' else None):
                    diffs.append((ws.title, cell.coordinate, v, w))
    return diffs


def main(src, dst, recalc):
    t0 = time.time()
    log = lambda *a: print(f'[{time.time() - t0:6.1f}s]', *a, flush=True)
    wb = load_workbook(src)
    log('loaded')
    r69.run_all(wb, log)
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False
    wb.save(dst)
    log('saved; print areas put back:', restore_print_areas(src, dst))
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
    for d in diffs[:80]:
        print('     ', d[0], d[1], repr(d[2])[:90], '→', repr(d[3])[:90])
    v = new['数据校验']
    print('   数据校验 ✗', v['C4'].value, '⚠', v['F4'].value, '（上傳檔', old['数据校验']['C4'].value, old['数据校验']['F4'].value, '）')
    stats = inject(dst, new, new.sheetnames)
    log('values written:', sum(n for n, _ in stats.values()), 'formula cells')
    print('ALL OK' if ok else 'CHECK FAILED')
    return ok


if __name__ == '__main__':
    sys.exit(0 if main(sys.argv[1], sys.argv[2], sys.argv[3]) else 1)
