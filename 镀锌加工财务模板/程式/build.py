"""usage: build.py <输出夹> [--demo]    环境变量 CW_TMP＝合并验算档放哪里
合并验算档（两本放一起、本地参照）用 LibreOffice 算一次，再分别存两本、写值、写链接快取、改共用公式。"""
import warnings; warnings.filterwarnings("ignore", message="Print area")
import glob, json, multiprocessing, os, re, subprocess, sys, time, zipfile
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(1, here)
from openpyxl import Workbook, load_workbook
from openpyxl.packaging.relationship import Relationship
from openpyxl.workbook.external_link.external import ExternalBook, ExternalLink, ExternalSheetNames
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
import biz
from kit_e import build_entry
from extlink import write_cache
from inject import inject
from kit_r import Book, build_core
from kit_v import build_std
from lay import *
from shared import share
RECALC = ([p for p in ['/mnt/skills/public/xlsx/scripts/recalc.py'] + sorted(glob.glob('/root/.claude/skills/synced/*/xlsx/scripts/recalc.py')) if os.path.exists(p)] or ['recalc.py'])[0]


def recalc(path, timeout=1500):
    p = subprocess.run([sys.executable, RECALC, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(p.stdout)
    except ValueError:
        return {'raw': p.stdout[-1500:], 'err': p.stderr[-1500:]}


def report(ext, caps=None):
    wb = Workbook(); wb.remove(wb.active)
    bk = Book(wb, ext)
    build_core(bk, biz, caps); build_std(bk, biz); report.bk = bk
    return wb


def order(wb, front=()):
    o = list(front) + VIEWS + [n for n in wb.sheetnames if n not in VIEWS and n not in front]
    wb._sheets = [wb[n] for n in o]; wb.active = 0
    for ws in wb:
        for v in ws.views.sheetView:
            v.tabSelected = ws.title == o[0]


def nodot(wb):
    """小数位可有可无的格式（#,##0.##）遇到整数，Excel、WPS 会显示成「162.」。整数的格用条件格式换成没有小数点的格式"""
    for ws in wb:
        if ws.sheet_state != 'visible':
            continue
        G = {}
        for (r, c), x in ws._cells.items():
            f = x.number_format
            if '.#' in f:
                G.setdefault((c, f), []).append(r)
        for (c, f), R in sorted(G.items()):
            R.sort(); L = CL(c); n = len(re.search(r'\.(#+)', f)[1]); code = re.sub(r'\.#+', '', f); wb._number_formats.add(code); pc = '*100' if f.endswith('%') else ''
            st = DifferentialStyle(numFmt=NumberFormat(numFmtId=164 + wb._number_formats.index(code), formatCode=code)); a = b = R[0]
            for r in R[1:] + [None]:
                if r != b + 1 if r else True:
                    ws.conditional_formatting.add(f'{L}{a}:{L}{b}', Rule(type='expression', formula=[f'MOD(ROUND({L}{a}{pc},{n}),1)=0'], dxf=st)); a = r
                b = r


def calcset(wb, full):
    wb.calculation.calcId = 191029; wb.calculation.fullCalcOnLoad = full


def _merged(m, fill, pick, laid, caps):
    wb = report(False, caps)
    build_entry(wb, biz, laid)
    fill and fill(wb); pick and pick(wb)
    order(wb, ENTRY_SHEETS)
    for ws in wb:                                          # LibreOffice 存档会丢掉隐藏栏里离可见区很远的格
        ws.sheet_state = 'visible'
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    wb.save(m)
    t = time.time(); info = recalc(m)
    print(os.path.basename(os.path.dirname(m)), '合并验算', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, round(time.time() - t), '秒', info.get('error_summary') or info.get('raw') or info.get('err') or '', flush=True)
    if info.get('status') not in ('success', 'errors_found'):
        sys.exit(1)


def _entry(e, fill, laid):
    wb = Workbook(); wb.remove(wb.active)
    build_entry(wb, biz, laid)
    fill and fill(wb)
    nodot(wb); calcset(wb, False); wb.active = 0
    wb.save(e)


def _report(p, pick, caps):
    wb = report(True, caps)
    pick and pick(wb)
    order(wb)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(ENTRY_SHEETS)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath', Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    nodot(wb); calcset(wb, False)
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


def build(out, fill=None, pick=None, laid=None, caps=None, tmp=None):
    t = time.time(); tmp = tmp or out
    os.makedirs(out, exist_ok=True); os.makedirs(tmp, exist_ok=True)
    m, e, p = os.path.join(tmp, '_merged.xlsx'), os.path.join(out, ENTRY_FILE), os.path.join(out, REPORT_FILE)
    together((_merged, m, fill, pick, laid, caps), (_entry, e, fill, laid), (_report, p, pick, caps))
    together((_values, e, m, True), (_values, p, m, False))
    print('链接快取', write_cache(p, e, ENTRY_SHEETS), flush=True)
    together((share, e), (share, p))
    for f in (e, p):
        print(os.path.basename(f), round(os.path.getsize(f) / 1e6, 2), 'MB', check(f), flush=True)
    print('全部', round(time.time() - t), '秒', flush=True)


if __name__ == '__main__':
    a = sys.argv[1:]; fill = pick = LAID_DEMO = CAPS = None
    if '--demo' in a:
        from demo import LAID_DEMO, fill, pick
    build(a[0], fill, pick, LAID_DEMO, tmp=os.environ.get('CW_TMP'))
