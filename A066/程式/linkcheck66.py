"""A066 分冊的兩本連動測試（LibreOffice，兩個檔案分開開）。

linkcheck66.py <放兩本的資料夾> <單本取消隱藏算好的檔>
    只開報表本、更新連結（讀到兩次一樣、至少三次），每張表（報表、隱藏的輔助表；影子表只比有公式的格子）每一格跟單本比，
    再數所有表顯示錯誤值的公式格，最後量一次整本重算要多久。
linkcheck66.py <放兩本的資料夾> <單本取消隱藏算好的檔> --nolink
    一樣比，但報表本打開時不更新連結（WPS／Excel 找不到錄入本、或選「不更新」時）：只用報表本裡存的連結快取整本重算。
linkcheck66.py <放兩本的資料夾> <11-29 單本.xlsx> --edit <暫存資料夾>
    兩本複製到暫存資料夾，在錄入本（報表本關著）做幾種改動：收支登记表頭上面插 3 行、資料中間插 2 行並在其中一行記一筆新的、
    基本信息①參數中間插 1 行、考勤工资表頭上面插 1 行、应付登记改一筆金額，存檔；單本（取消隱藏）做一樣的改動再整本重算。
    然後只開報表本、更新連結，報表和輔助表每一格跟改過的單本比（影子表不比：單本的錄入表往下移了，影子表照位置讀）。"""
import datetime as dt
import os
import re
import shutil
import sys
import time
import zipfile

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from linktest import Office, refresh
from split66 import ENTRY_FILE, REPORT_FILE, INPUT
from unhide import unhide

EPOCH = dt.datetime(1899, 12, 30)


def norm(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, dt.datetime):
        return (v - EPOCH).total_seconds() / 86400
    if isinstance(v, dt.date):
        return float((dt.datetime(v.year, v.month, v.day) - EPOCH).days)
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    if isinstance(v, (int, float)):
        return float(v)
    return str(v)


def same(a, b):
    if isinstance(a, float) and isinstance(b, float):
        return abs(a - b) <= 1e-7 * max(1.0, abs(a), abs(b))
    return a == b


def truth_values(path, sheets):
    """{sheet: {(row, col): value}} of the non-empty cells"""
    wb = load_workbook(path, read_only=True, data_only=True)
    out = {}
    for s in sheets:
        vals = {}
        for r, row in enumerate(wb[s].iter_rows(values_only=True), 1):
            for c, v in enumerate(row, 1):
                v = norm(v)
                if v != '':
                    vals[(r, c)] = v
        out[s] = vals
    wb.close()
    return out


def formula_cells(path, sheets):
    """{sheet: set((row, col))} of the formula cells, read from the sheet XML"""
    out = {}
    with zipfile.ZipFile(path) as z:
        wbx = z.read('xl/workbook.xml').decode('utf-8')
        rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        rid = {i: t for t, i in re.findall(r'<Relationship[^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels)}
        for name, r in re.findall(r'<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wbx):
            if name not in sheets:
                continue
            p = rid[r].lstrip('/')
            p = p if p.startswith('xl/') else 'xl/' + p
            x = z.read(p).decode('utf-8')
            cells = set()
            for m in re.finditer(r'<c r="([A-Z]+)(\d+)"[^>]*>(<f[ >/])', x):
                col = 0
                for ch in m.group(1):
                    col = col * 26 + ord(ch) - 64
                cells.add((int(m.group(2)), col))
            out[name] = cells
    return out


def snapshot(doc, sheets, size):
    out = {}
    for s in sheets:
        nr, nc = size[s]
        arr = doc.Sheets.getByName(s).getCellRangeByPosition(0, 0, nc - 1, nr - 1).getDataArray()
        out[s] = arr
    return out


def error_cells(doc):
    out = []
    sh = doc.Sheets
    for k in range(sh.Count):
        ws = sh.getByIndex(k)
        q = ws.queryFormulaCells(4)              # com.sun.star.sheet.FormulaResult.ERROR
        n = sum((a.EndColumn - a.StartColumn + 1) * (a.EndRow - a.StartRow + 1) for a in q.getRangeAddresses())
        if n:
            out.append((ws.Name, n, q.getRangeAddressesAsString()[:160]))
    return out


def open_linked(o, report, sheets, size, rounds_max=8, nolink=False):
    t0 = time.time()
    d = o.open(report, update=not nolink)
    if d is None:
        raise RuntimeError('LibreOffice could not open ' + report)
    print('报表本 opened', round(time.time() - t0, 1), 's', flush=True)
    if nolink:                                  # only the link cache stored in the book: recalculate once and read
        d.calculateAll()
        return d, snapshot(d, sheets, size), True, 1, time.time() - t0
    d.calculateAll()
    refresh(o, d)
    d.calculateAll()
    live = snapshot(d, sheets, size)
    rounds, stable = 1, False
    while rounds < rounds_max:
        refresh(o, d)
        d.calculateAll()
        again = snapshot(d, sheets, size)
        rounds += 1
        stable = again == live
        live = again
        print('  read', rounds, 'stable' if stable else 'changing', round(time.time() - t0, 1), 's', flush=True)
        if stable and rounds >= 3:
            break
    return d, live, stable, rounds, time.time() - t0


# cells that differ from the single book on purpose: the texts of 首页 that now talk about the two books, and A1 of every shadow
# sheet (it holds the header offset instead of the title)
CHANGED = {('首页', 2, 1), ('首页', 23, 2), ('首页', 27, 2), ('首页', 65, 2), ('首页', 66, 2)} | \
          {(s, 1, 1) for s in INPUT}


def compare(live, truth, sheets, only=None, show=25):
    n = bad = 0
    shown = 0
    per = {}
    for s in sheets:
        arr = live[s]
        tv = truth[s]
        keys = set(tv)
        nr = len(arr)
        nc = len(arr[0]) if nr else 0
        for r in range(nr):
            row = arr[r]
            for c in range(nc):
                if row[c] not in ('', None):
                    keys.add((r + 1, c + 1))
        if only is not None:
            keys &= only.get(s, set())
        b = 0
        for (r, c) in keys:
            if (s, r, c) in CHANGED:
                continue
            lv = arr[r - 1][c - 1] if r <= nr and c <= nc else ''
            lv = norm(lv) if not isinstance(lv, str) else lv
            tv_ = tv.get((r, c), '')
            n += 1
            if not same(lv, tv_):
                b += 1
                if shown < show:
                    shown += 1
                    print('   XX', s, f'R{r}C{c}', '| 报表本:', repr(lv)[:80], '| 单本:', repr(tv_)[:80])
        per[s] = b
        bad += b
    return n, bad, per


def sizes_of(truth, fcells, sheets):
    size = {}
    for s in sheets:
        # the shadow sheets: only their formula cells are compared (the single book's input sheets have more columns)
        keys = list(fcells.get(s, set())) if s in INPUT else list(truth.get(s, {})) + list(fcells.get(s, set()))
        nr = max((r for r, _ in keys), default=1)
        nc = max((c for _, c in keys), default=1)
        size[s] = (nr, nc)
    return size


def baseline(folder, truth_path, nolink=False):
    report = os.path.join(folder, REPORT_FILE)
    wb = load_workbook(report, read_only=True)
    sheets = wb.sheetnames
    wb.close()
    fcells = formula_cells(report, sheets)
    plain = [s for s in sheets if s not in INPUT]
    truth = truth_values(truth_path, sheets)
    size = sizes_of(truth, fcells, sheets)
    o = Office(trusted=[folder])
    try:
        d, live, stable, rounds, took = open_linked(o, report, sheets, size, nolink=nolink)
        print(f'报表本 opened + {"recalculated from the link cache" if nolink else "links refreshed"} in {took:.0f} s;',
              f'stable after {rounds} reads' if stable else 'still CHANGING')
        n1, b1, per1 = compare(live, truth, plain)
        print(f'报表、辅助表 {len(plain)} 张: compared {n1} cells, different {b1}', {k: v for k, v in per1.items() if v})
        n2, b2, per2 = compare(live, truth, INPUT, only=fcells)
        print(f'影子表 {len(INPUT)} 张 (formula cells): compared {n2} cells, different {b2}', {k: v for k, v in per2.items() if v})
        errs = error_cells(d)
        print('formula cells showing an error value:', sum(n for _, n, _ in errs), errs[:6])
        t = time.time()
        d.calculateAll()
        print('报表本 calculateAll', round(time.time() - t, 1), 's')
        d.close(True)
    finally:
        o.close()
    return b1 + b2 + sum(n for _, n, _ in errs)


# ------------------------------------------------------------------------------------------------------------------- edits
EDITS = [('收支登记', 'insert', 3, 3),       # (sheet, 'insert', at row, n rows) — 3 rows above the header (row 7)
         ('收支登记', 'insert', 300, 2),     # 2 rows in the middle of the data (after the 3 above: data row 300 - 3 - 7)
         ('基本信息', 'insert', 12, 1),      # 1 row inside ① 参数 (B12 附加税费率 moves to B13)
         ('考勤工资', 'insert', 2, 1)]       # 1 row above the header (row 4)


def apply_edits(doc):
    """the same edits on 录入本 or on the single book (LibreOffice moves references inside a book, like Excel)"""
    for s, kind, at, n in EDITS:
        sh = doc.Sheets.getByName(s)
        sh.Rows.insertByIndex(at - 1, n)
    sh = doc.Sheets.getByName('收支登记')
    # a new record in the first of the 2 rows inserted in the middle: row 300 (header now at row 10)
    acc = sh.getCellRangeByName('C11').String
    item = sh.getCellRangeByName('D11').String
    day = sh.getCellRangeByName('A11').Value
    sh.getCellRangeByName('A300').Value = day
    sh.getCellRangeByName('B300').String = '支出'
    sh.getCellRangeByName('C300').String = acc
    sh.getCellRangeByName('D300').String = item
    sh.getCellRangeByName('E300').String = '连动测试：新记的一笔'
    sh.getCellRangeByName('G300').Value = 1234.56
    sh.getCellRangeByName('I300').String = '办公室'
    ws = doc.Sheets.getByName('应付登记')
    c = ws.getCellRangeByName('H6')
    c.Value = c.Value + 1000
    return acc, item, day


def store(o, doc, path):
    from linktest import _pv
    url = __import__('uno').systemPathToFileUrl(os.path.abspath(path))
    doc.storeToURL(url, (_pv('FilterName', 'Calc MS Excel 2007 XML'),))


def edits(folder, single, tmp):
    os.makedirs(tmp, exist_ok=True)
    for f in os.listdir(tmp):
        os.remove(os.path.join(tmp, f))
    for f in (ENTRY_FILE, REPORT_FILE):
        shutil.copy(os.path.join(folder, f), os.path.join(tmp, f))
    single_u = os.path.join(tmp, '_single_unhidden.xlsx')
    unhide(single, single_u)
    o = Office(trusted=[tmp])
    try:
        t = time.time()
        e = o.open(os.path.join(tmp, ENTRY_FILE), update=False)
        got = apply_edits(e)
        e.calculateAll()
        e.store()
        e.close(True)
        print('录入本 edited', got, round(time.time() - t, 1), 's', flush=True)
        t = time.time()
        s = o.open(single_u, update=False)
        apply_edits(s)
        s.calculateAll()
        single_e = os.path.join(tmp, '_single_edited.xlsx')
        store(o, s, single_e)
        s.close(True)
        print('单本 edited + recalculated', round(time.time() - t, 1), 's', flush=True)
    finally:
        o.close()
    report = os.path.join(tmp, REPORT_FILE)
    wb = load_workbook(report, read_only=True)
    sheets = wb.sheetnames
    wb.close()
    plain = [x for x in sheets if x not in INPUT]
    truth = truth_values(single_e, plain)
    fcells = formula_cells(report, sheets)
    size = sizes_of(truth, fcells, plain)
    o = Office(trusted=[tmp])
    try:
        d, live, stable, rounds, took = open_linked(o, report, plain, size)
        print(f'报表本 (after the edits) opened + refreshed in {took:.0f} s;', f'stable after {rounds} reads' if stable else 'still CHANGING')
        n1, b1, per1 = compare(live, truth, plain)
        print(f'报表、辅助表 {len(plain)} 张 after the edits: compared {n1} cells, different {b1}', {k: v for k, v in per1.items() if v})
        errs = error_cells(d)
        print('formula cells showing an error value:', sum(n for _, n, _ in errs), errs[:6])
        d.close(True)
    finally:
        o.close()
    return b1 + sum(n for _, n, _ in errs)


if __name__ == '__main__':
    folder = os.path.abspath(sys.argv[1])
    if '--edit' in sys.argv:
        bad = edits(folder, sys.argv[2], os.path.abspath(sys.argv[sys.argv.index('--edit') + 1]))
    else:
        bad = baseline(folder, sys.argv[2], nolink='--nolink' in sys.argv)
    print('ALL OK' if bad == 0 else f'PROBLEMS: {bad}')
    sys.exit(0 if bad == 0 else 1)
