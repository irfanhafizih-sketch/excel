"""A092 往来预算：录入本扩充、第 4 本一起产生。
合并验算档（录入本＋第 4 本放一本、本地参照）先用 LibreOffice 算一次，再分别存两本，把算好的值写进去（打开就有数）、写外部链接快取、整栏公式改成共用公式。
usage: build4.py <她的 A092-1> <输出资料夹> [--demo | --real <12 份部门档的资料夹> <滚动预算.xls>]"""
import glob
import json
import multiprocessing
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.packaging.relationship import Relationship
from openpyxl.workbook.external_link.external import ExternalBook, ExternalLink, ExternalSheetNames
from core4 import Book, build_core
from ext1 import extend
from extlink import write_cache
from inject import inject
from lay4 import *
from shared import share
from view4 import N_DZ, N_HZ, N_LN, N_MX, VIEWS, build_views

RECALC = sorted(glob.glob('/root/.claude/skills/synced/*/xlsx/scripts/recalc.py'))[0]


def report_sheets(bk, caps=None):
    build_core(bk, caps)
    build_views(bk)
    wb = bk.wb
    names = [ws.title for ws in wb.worksheets]
    order = [n for n in names if n in ENTRY_SHEETS] + VIEWS + [n for n in names if n not in VIEWS and n not in ENTRY_SHEETS]
    wb._sheets = [wb[n] for n in order]
    return [n for n in order if n not in ENTRY_SHEETS]


def recalc(path, timeout=3000):
    p = subprocess.run([sys.executable, RECALC, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(p.stdout)
    except ValueError:
        return {'raw': p.stdout[-1500:], 'err': p.stderr[-1500:]}


def unhide(wb):
    for ws in wb.worksheets:                              # LibreOffice 存档会丢掉隐藏栏里离可见区很远的格
        ws.sheet_state = 'visible'
        for cd in ws.column_dimensions.values():
            cd.hidden = False


def merged(src, path, fill=None, pick=None, laid=None, caps=None):
    wb = extend(src, laid)
    if fill:
        fill(wb)
    bk = Book(wb, False)
    report_sheets(bk, caps)
    if pick:
        pick(wb)
    unhide(wb)
    wb.save(path)
    t = time.time()
    info = recalc(path)
    info['秒'] = round(time.time() - t)
    return info


def calc(wb, full):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = full


def check(path):
    bad = {'错误值': 0, '00:00:00': 0}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet'):
                t = z.read(n).decode('utf-8')
                bad['错误值'] += len(re.findall(r'<c [^>]*t="e"', t)); bad['00:00:00'] += t.count('<v>00:00:00</v>')
    return bad


def _end(sheet, last, top, cap, n):                        # 列印到最后一行有数的（A066 她的 WPS 档也是这种写法）
    return f"'{sheet}'!$A$1:INDEX('{sheet}'!${last}$1:${last}${top + cap},{top}+MAX(1,MIN({cap},{n})))"


PRINT = {'首页': "'首页'!$A$1:$L$51", '资金概况': "'资金概况'!$A$1:$P$26", '滚动预算': "'滚动预算'!$A$1:$K$42", '短期预算': "'短期预算'!$A$1:$T$56",
         '应收汇总': _end('应收汇总', 'Y', 5, N_HZ[1], 'MAX(档_n1)'), '应付汇总': _end('应付汇总', 'Y', 5, N_HZ[2], 'MAX(档_n2)'),
         '应收明细': _end('应收明细', 'P', 4, N_MX[1], 'MAX(收_qn)'), '应付明细': _end('应付明细', 'S', 4, N_MX[2], 'MAX(付_qn)'),
         '往来对账单': _end('往来对账单', 'H', 6, N_DZ, "COUNT('往来对账单'!$B$7:$B$%d)" % (6 + N_DZ)), '费用预算表': "'费用预算表'!$A$1:$P$91",
         '融资贷款表': _end('融资贷款表', 'Y', 11, N_LN, 'MAX(贷_nn)'), '资金余额表': "'资金余额表'!$A$1:$N$27"}


def write_print_areas(path, areas):
    """print areas that end at a row worked out by a formula ('sheet'!$A$3:INDEX(...)): openpyxl only writes plain ranges,
    so they go into workbook.xml after saving (one per sheet, in sheet order)"""
    if not areas:
        return
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/workbook.xml':
                text = data.decode('utf-8')
                sheets = re.findall(r'<sheet [^>]*?name="([^"]+)"', text)
                for sheet, area in areas.items():
                    idx = sheets.index(sheet)
                    area = area.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                    entry = f'<definedName name="_xlnm.Print_Area" localSheetId="{idx}">{area}</definedName>'
                    pat = re.compile(rf'<definedName name="_xlnm.Print_Area" localSheetId="{idx}"[^>]*>[^<]*</definedName>')
                    text, n = pat.subn(lambda m: entry, text)
                    if n:
                        continue
                    if '<definedNames>' not in text:
                        text = text.replace('</sheets>', '</sheets><definedNames></definedNames>', 1)
                    later = [m for m in re.finditer(r'<definedName name="_xlnm\.[A-Za-z_]+" localSheetId="(\d+)"', text)
                             if int(m.group(1)) > idx]
                    at = later[0].start() if later else text.index('</definedNames>')
                    text = text[:at] + entry + text[at:]
                data = text.encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, path)


def _entry(src, e, fill, laid):
    wb = extend(src, laid)
    if fill:
        fill(wb)
    calc(wb, False)
    wb.active = 0
    wb.save(e)


def _report(p, pick, caps):
    wb = Workbook(); wb.remove(wb.active)
    report_sheets(Book(wb, True), caps)
    if pick:
        pick(wb)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath', Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc(wb, True)
    wb.active = 0
    wb.save(p)


def _merged(m, src, fill, pick, laid, caps):
    info = merged(src, m, fill, pick, laid, caps)
    print('合并验算', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas', '秒')}, info.get('error_summary') or info.get('raw') or '', flush=True)
    if info.get('status') != 'success':
        sys.exit(1)


def _values(path, m, entry):
    """把合并验算档算好的值写进一本（只写有公式的格）"""
    val = load_workbook(m, data_only=True)
    names = [n for n in val.sheetnames if (n in ENTRY_SHEETS) == entry]
    inject(path, val, names)


def together(*jobs):
    """几件互不依赖的事同时做，有一件失败就停"""
    ps = [multiprocessing.get_context('fork').Process(target=f, args=a) for f, *a in jobs]
    for p in ps:
        p.start()
    for p in ps:
        p.join()
    if any(p.exitcode for p in ps):
        raise SystemExit('有一步没做成')


def build(src, out, fill=None, pick=None, laid=None, caps=None, tmp=None):
    t = time.time()
    tmp = tmp or out
    os.makedirs(out, exist_ok=True); os.makedirs(tmp, exist_ok=True)
    m, e, p = os.path.join(tmp, '_merged.xlsx'), os.path.join(out, ENTRY_FILE), os.path.join(out, REPORT_FILE)
    together((_merged, m, src, fill, pick, laid, caps), (_entry, src, e, fill, laid), (_report, p, pick, caps))
    print('三份存好', round(time.time() - t), '秒', flush=True)
    together((_values, e, m, True), (_values, p, m, False))
    print('链接快取', write_cache(p, e, ENTRY_SHEETS), flush=True)
    together((share, e), (share, p))
    write_print_areas(p, PRINT)
    for f in (e, p):
        print(os.path.basename(f), round(os.path.getsize(f) / 1e6, 2), 'MB', check(f), flush=True)
    print('全部', round(time.time() - t), '秒', flush=True)


if __name__ == '__main__':
    a = sys.argv[1:]
    fill = pick = laid = None
    if '--demo' in a:
        from demo4 import fill, pick
    if '--real' in a:
        import real4
        i = a.index('--real')
        fill, pick = real4.make(a[i + 1], a[i + 2])
        laid = real4.LAID_REAL
    build(a[0], a[1], fill, pick, laid)
