"""录入本＋报表本 → 合在一起重算 → 把算好的值写回两本"""
import sys, os, json, time, re, subprocess, zipfile, shutil, warnings; warnings.filterwarnings('ignore')
import openpyxl; from openpyxl.workbook.defined_name import DefinedName
import mk_e, mk_r; from cfg import *; from eng import *
from inject import inject; from shared import share; from extlink import write_cache
SO = 'soffice'

def merged(ew, rw, path):
    """报表本的格子搬到录入本的副本里，[1] 去掉"""
    for ws in rw:
        t = ew.create_sheet(ws.title); t.sheet_state = ws.sheet_state
        for (r, c), x in ws._cells.items():
            v = x.value
            if v is None or type(x).__name__ == 'MergedCell': continue
            y = t.cell(r, c); y.value = v.replace("'[1]", "'") if isinstance(v, str) and v.startswith('=') else v
            if x.is_date: y.number_format = x.number_format
    for n, d in rw.defined_names.items():
        assert n not in ew.defined_names, n
        ew.defined_names[n] = DefinedName(n, attr_text=d.attr_text.replace("'[1]", "'"))
    ew.save(path)

def calc(path, outdir, prof):
    path, outdir, prof = map(os.path.abspath, (path, outdir, prof))
    os.makedirs(outdir, exist_ok=True)
    subprocess.run([SO, f'-env:UserInstallation=file://{prof}', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', outdir, path], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=150)
    return os.path.join(outdir, os.path.basename(path))

def print_areas(path, areas):
    """openpyxl 存不了公式写的打印区域，存好以后补进去"""
    tmp = path + '.t'
    with zipfile.ZipFile(path) as a, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as b:
        for i in a.infolist():
            d = a.read(i.filename)
            if i.filename == 'xl/workbook.xml':
                x = d.decode(); names = re.findall(r'<sheet [^>]*?name="([^"]+)"', x)
                add = ''.join(f'<definedName name="_xlnm.Print_Area" localSheetId="{names.index(s)}">{f}</definedName>' for s, f in areas.items())
                assert '<definedNames>' in x; x = x.replace('<definedNames>', '<definedNames>' + add, 1); d = x.encode()
            b.writestr(i, d)
    shutil.move(tmp, path)

def areas(src, ops):
    x = zipfile.ZipFile(src).read('xl/workbook.xml').decode()
    return {re.match(r"'([^']+)'", f)[1]: shift('=' + f, None, ops)[1:] for f in re.findall(r'_xlnm\.Print_Area"[^>]*>([^<]*INDEX[^<]*)<', x)}

def make(T1, T2, data, outdir, work, keep=True, only=None):
    t = time.time(); os.makedirs(outdir, exist_ok=True); os.makedirs(work, exist_ok=True); P1, P2 = f'{outdir}/{F1}', f'{outdir}/{F2}'; info = {}
    ew, eops, new, LAY = mk_e.build(T1, data); 
    import texts; 
    rw, rops = mk_r.build(T2, ew, eops, new, LAY); texts.entry(ew, new, data); texts.report(rw, ew, new, data)
    ew.active = 0; rw.active = 0
    ar1, ar2 = areas(T1, eops), areas(T2, rops)
    for s in ('销项发票', '进项发票'): ar1[s] = f"'{s}'!$A$3:INDEX('{s}'!$V$1:$V$10000,'{s}'!$AF$2)"
    ew.save(P1); rw.save(P2); es = ew.sheetnames; rs = rw.sheetnames; print('建好', round(time.time() - t), '秒')
    m = f'{work}/_merged.xlsx'; merged(ew, rw, m); print('合并', round(time.time() - t), '秒')
    c = calc(m, f'{work}/calc', f'{work}/prof'); print('重算', round(time.time() - t), '秒')
    v = openpyxl.load_workbook(c, data_only=True)
    import multiprocessing as mp; X = mp.get_context('fork')
    def one(p, ns, ar): inject(p, v, ns); print_areas(p, ar); share(p)
    ps = [X.Process(target=one, args=a) for a in ((P1, es, ar1), (P2, rs, ar2))]; [p.start() for p in ps]; [p.join() for p in ps]; assert all(p.exitcode == 0 for p in ps)
    write_cache(P2, P1, es); print('写回', round(time.time() - t), '秒', [round(os.path.getsize(p) / 1e6, 2) for p in (P1, P2)])
    return v

if __name__ == '__main__':
    d = json.load(open('../n/data.json')); make('../in/T1_录入本.xlsx', '../in/T2_报表本.xlsx', d, sys.argv[1], sys.argv[2])
