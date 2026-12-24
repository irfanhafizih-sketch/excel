"""usage: build_my.py <她的 资金台帐.xlsx> <输出夹> [--demo]
合并验算档（两本放一起、本地参照）用 LibreOffice 算一次，再分别存两本、写值、写链接快取、改共用公式。做法同 A092。"""
import json, multiprocessing, os, re, shutil, subprocess, sys, time, zipfile, glob
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.packaging.relationship import Relationship
from openpyxl.workbook.external_link.external import ExternalBook, ExternalLink, ExternalSheetNames
from core_my import Book, build_core
from entry_my import build_entry
from extlink import write_cache
from hers import adapt
from inject import inject
from lay_my import *
from shared import share
from view_my import N_DZ, N_HZ, N_MX, N_ZH, build_views
RECALC = sorted(glob.glob('/root/.claude/skills/synced/*/xlsx/scripts/recalc.py'))[0]


def recalc(path, timeout=900):
    p = subprocess.run([sys.executable, RECALC, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(p.stdout)
    except ValueError:
        return {'raw': p.stdout[-1500:], 'err': p.stderr[-1500:]}


def report(src, ext, caps=None):
    wb = adapt(src)
    bk = Book(wb, ext)
    build_core(bk, caps); build_views(bk)
    return wb


def order(wb, front=()):
    names = wb.sheetnames
    o = list(front) + VIEWS + [n for n in names if n not in VIEWS and n not in front]
    wb._sheets = [wb[n] for n in o]
    wb.active = 0
    for ws in wb:
        for v in ws.views.sheetView:
            v.tabSelected = ws.title == o[0]


def calcset(wb, full):
    wb.calculation.calcId = 191029; wb.calculation.fullCalcOnLoad = full


def _merged(m, src, fill, pick, laid, caps):
    wb = report(src, False, caps)
    build_entry(wb, laid)
    if fill:
        fill(wb)
    if pick:
        pick(wb)
    order(wb, ENTRY_SHEETS)
    for ws in wb:                                          # LibreOffice 存档会丢掉隐藏栏里离可见区很远的格
        ws.sheet_state = 'visible'
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    wb.save(m)
    t = time.time(); info = recalc(m)
    print('合并验算', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, round(time.time() - t), '秒', info.get('error_summary') or info.get('raw') or '', flush=True)
    if info.get('status') != 'success':
        sys.exit(1)


def _entry(e, fill, laid):
    wb = Workbook(); wb.remove(wb.active)
    build_entry(wb, laid)
    if fill:
        fill(wb)
    calcset(wb, False); wb.active = 0
    wb.save(e)


def _report(p, src, pick, caps):
    wb = report(src, True, caps)
    if pick:
        pick(wb)
    order(wb)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath', Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calcset(wb, True)
    wb.save(p)


def _values(path, m, entry):
    val = load_workbook(m, data_only=True)
    inject(path, val, [n for n in val.sheetnames if (n in ENTRY_SHEETS) == entry])


def together(*jobs):
    ps = [multiprocessing.get_context('fork').Process(target=f, args=a) for f, *a in jobs]
    [p.start() for p in ps]; [p.join() for p in ps]
    if any(p.exitcode for p in ps):
        raise SystemExit('有一步没做成')


def check(path):
    bad = {'错误值': 0, '00:00:00': 0}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet'):
                t = z.read(n).decode('utf-8')
                bad['错误值'] += len(re.findall(r'<c [^>]*t="e"', t)); bad['00:00:00'] += t.count('<v>00:00:00</v>')
    return bad


def _end(sheet, last, top, cap, n):
    return f"'{sheet}'!$A$1:INDEX('{sheet}'!${last}$1:${last}${top + cap},{top}+MAX(1,MIN({cap},{n})))"


PRINT = {'应收汇总': _end('应收汇总', 'R', 5, N_HZ[1], 'COUNTIF(客_显,1)'), '应付汇总': _end('应付汇总', 'Q', 5, N_HZ[2], 'COUNTIF(供_显,1)'), '应收明细': _end('应收明细', 'N', 4, N_MX[1], 'MAX(销_qn)'), '应付明细': _end('应付明细', 'N', 4, N_MX[2], 'MAX(入_qn)'),
         '对账单': _end('对账单', 'K', 6, N_DZ, '对账单!$P$8'), '账户明细': _end('账户明细', 'L', 4, N_ZH, '账户明细!$P$5')}


def print_areas(path, areas):
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/workbook.xml':
                text = data.decode('utf-8')
                sheets = re.findall(r'<sheet [^>]*?name="([^"]+)"', text)
                for sheet, area in areas.items():
                    idx = sheets.index(sheet)
                    entry = f'<definedName name="_xlnm.Print_Area" localSheetId="{idx}">{area.replace("&", "&amp;").replace("<", "&lt;")}</definedName>'
                    text = re.sub(rf'<definedName name="_xlnm.Print_Area" localSheetId="{idx}"[^>]*>[^<]*</definedName>', '', text)
                    later = [m for m in re.finditer(r'<definedName name="_xlnm\.[A-Za-z_]+" localSheetId="(\d+)"', text) if int(m.group(1)) > idx]
                    at = later[0].start() if later else text.index('</definedNames>')
                    text = text[:at] + entry + text[at:]
                data = text.encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, path)


def build(src, out, fill=None, pick=None, laid=None, caps=None, tmp=None):
    t = time.time(); tmp = tmp or out
    os.makedirs(out, exist_ok=True); os.makedirs(tmp, exist_ok=True)
    m, e, p = os.path.join(tmp, '_merged.xlsx'), os.path.join(out, ENTRY_FILE), os.path.join(out, REPORT_FILE)
    together((_merged, m, src, fill, pick, laid, caps), (_entry, e, fill, laid), (_report, p, src, pick, caps))
    together((_values, e, m, True), (_values, p, m, False))
    print('链接快取', write_cache(p, e, ENTRY_SHEETS), flush=True)
    together((share, e), (share, p))
    print_areas(p, PRINT)
    for f in (e, p):
        print(os.path.basename(f), round(os.path.getsize(f) / 1e6, 2), 'MB', check(f), flush=True)
    print('全部', round(time.time() - t), '秒', flush=True)


if __name__ == '__main__':
    a = sys.argv[1:]
    fill = pick = None
    if '--demo' in a:
        from demo_my import fill, pick
    build(a[0], a[1], fill, pick, tmp=os.environ.get('MY_TMP'))
