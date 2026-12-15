"""Test of one version (WD_VER=a|b, WD_SMALL=1 for the small capacities): the test book (tdata_wd, with the rows typed wrong unless
--clean) goes into a merged book (entry + report sheets, local refs), LibreOffice recalculates it for several views (首页 年、起止月、
公共费用; 客户对账单 and 供应商对账单 selections), and every helper column of the entry book, every column of the report book's hidden
sheets and the report sheets' cells are compared with the independent models (tmodel_wd for the entry book, tmodel_wd_r for the report).
usage: WD_VER=a|b WD_SMALL=1 python3 -B test_wd.py <recalc.py> <work folder> [--clean] [--reuse] [--views=1,3]
       WD_VER=a|b python3 -B test_wd.py <recalc.py> <output folder> --pair|--blank [--merged <合并验算档>]:
       build the 示范版 (demo_wd) or the 空白版 at full size with build_wd and compare the built books' merged recalc with the models"""
import datetime as dt
import json
import os
import subprocess
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
import openpyxl
from layout_wd import *
import entry_wd as EW
import ebase_wd as EB
import fill_wd as FW
import report_wd as RW
import rbase_wd as RB
import tdata_wd as TD
import tmodel_wd as TM
import tmodel_wd_r as TR
import tview_wd as TV

D = dt.date
UNIT_BUCKET = '（往来单位表里没有的供应商）'
VIEWS = {
    1: dict(home={}, kdz={}, gdz={}),
    2: dict(home={'B4': 2026, 'D4': 3, 'F4': 8, 'H4': '按收入分摊'}, kdz={'B3': '张三', 'D3': D(2026, 2, 1), 'F3': D(2026, 12, 31)},
            gdz={'B3': '乙厂', 'D3': D(2026, 2, 1), 'F3': D(2026, 9, 30)}),
    3: dict(home={'B4': 2026, 'D4': 1, 'F4': 12}, kdz={'B3': '李四'}, gdz={'B3': UNIT_BUCKET}),
    4: dict(home={'B4': 2025, 'H4': '按收入分摊'}, kdz={'B3': '不存在的客户'}, gdz={'B3': '没这家'}),
}


def recalc(path, recalc_py, timeout=3600):
    out = subprocess.run([sys.executable, recalc_py, path, str(timeout)], capture_output=True, text=True, timeout=timeout + 300)
    try:
        return json.loads(out.stdout)
    except ValueError:
        raise RuntimeError(out.stdout[-3000:] + out.stderr[-3000:])


def merged(bk):
    wb = EW.build_entry(FW.master(bk))
    FW.fill(wb, bk)
    if A and bk.get('catalog'):
        FW.fill_catalog(wb, bk)
    RW.build_report(wb, ext=False, entry_names=list(EB.NAMES))
    return wb


def set_view(wb, v):
    for ref in ('B4', 'D4', 'F4', 'H4'):
        wb[RB.HOME][ref] = v['home'].get(ref)
    for ref in ('B3', 'D3', 'F3'):
        wb[RB.KDZ][ref] = v['kdz'].get(ref)
        wb[RB.GDZ][ref] = v['gdz'].get(ref)


def model_view(E, v):
    h, k, g = v['home'], v['kdz'], v['gdz']
    return TR.View(E, year=h.get('B4'), m1=h.get('D4'), m2=h.get('F4'), alloc=h.get('H4') == '按收入分摊', cust=k.get('B3'),
                   c_from=k.get('D3'), c_to=k.get('F3'), unit=g.get('B3'), u_from=g.get('D3'), u_to=g.get('F3'))


def red_counts(bk, E, c):
    """row 1 / row 2 of every entry list's hidden 红字 column (首页 ③ reads them) = the model's red / 注意 rows"""
    lists = []
    if A:
        lists += [(XS, XS_T.c['err'], E.xs), (CG, CG_T.c['err'], E.cg)]
    else:
        lists += [(s, IMP_COL[s]['err'], getattr(E, {DO: 'do', DX: 'dx', DR: 'dr', DK: 'dk', DS: 'ds'}[s])) for s in (DO, DX, DR, DK, DS)]
        lists += [(BC, BC_T.c['err'], E.bc)]
    lists += [(ZJ, ZJ_T.c['err'], E.zj), (FY, FY_T.c['err'], E.fy), (KT, KT_T.c['err'], E.kt), (ZC, ZC_T.c['err'], E.zc),
              (QC, QC_T.c['err'], E.qc)]
    for sheet, col_, rows in lists:
        red = sum(1 for r in rows if TM.is_red(r.get('tip', '')))
        warn = sum(1 for r in rows if str(r.get('tip', '')).startswith('注意'))
        c.eq(f'{sheet} 红字行数', bk.at(sheet, col_, 1), red)
        c.eq(f'{sheet} 注意行数', bk.at(sheet, col_, 2), warn)
    dw_red = sum(1 for r in E.dw if TM.is_red(r.get('tip', ''))) if E.dw and 'tip' in E.dw[0] else None
    if dw_red is not None:
        c.eq(f'{DW} 红字行数', bk.at(DW, DW_T.c['err'], 1), dw_red)


def build_and_check(recalc_py, outdir, demo, merged_path):
    """a deliverable (示范版 or 空白版) built at full size, its merged recalc compared with the models (default view)"""
    import build_wd as BW
    t0 = time.time()
    bk = None
    view = dict(home={}, kdz={}, gdz={})
    fill_report = None
    if demo:
        import demo_wd as DM
        bk = DM.book()
        view['kdz'] = {'B3': DM.REPORT_CUSTOMER}

        def fill_report(wb):
            wb[RB.KDZ]['B3'] = DM.REPORT_CUSTOMER
    info = BW.main(outdir, recalc_py, book=bk, fill_report=fill_report, merged_path=merged_path, demo=demo)
    if info.get('total_errors'):
        print('公式错误', info.get('total_errors'))
    wb = BW.entry_book(bk)
    E = TM.Entry(wb)
    V = model_view(E, view)
    bkv = TV.Book(info['src'])
    c = TV.Cmp()
    TV.compare_entry(bkv, E, c)
    red_counts(bkv, E, c)
    TV.compare_ledgers(bkv, V, c)
    TV.compare_reports(bkv, V, c)
    print(f'{VER_NAME}{"示范版" if demo else "空白版"}: {c.n} 项，不对 {len(c.bad)} 项（{time.time() - t0:.0f}s）')
    for where, got, want in c.bad[:60]:
        print(f'    不对 {where}: 表 {got!r} 模型 {want!r}')
    return 1 if c.bad or info.get('total_errors') else 0


def main():
    recalc_py, work = sys.argv[1], sys.argv[2]
    flags = sys.argv[3:]
    if '--pair' in flags or '--blank' in flags:
        assert not SMALL, 'WD_SMALL=1 不能交付'
        mp = flags[flags.index('--merged') + 1] if '--merged' in flags else None
        return build_and_check(recalc_py, work, '--pair' in flags, mp)
    clean = '--clean' in flags
    reuse = '--reuse' in flags
    views = sorted(VIEWS)
    for f in flags:
        if f.startswith('--views='):
            views = [int(x) for x in f.split('=', 1)[1].split(',')]
    env_v = os.environ.get('WD_VIEWS')
    if env_v:
        views = [int(x) for x in env_v.split(',')]
    os.makedirs(work, exist_ok=True)
    t0 = time.time()
    bk = TD.book(clean=clean)
    wb = merged(bk)
    E = TM.Entry(wb)
    for ws in wb.worksheets:
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    print(f'{VER_NAME}{"（SMALL）" if SMALL else ""}{"，不放填错的" if clean else ""}: built in {time.time() - t0:.0f}s')
    tot_n, tot_bad = 0, 0
    for vi in views:
        v = VIEWS[vi]
        path = os.path.join(work, f'test_{VER}{"_clean" if clean else ""}_v{vi}.xlsx')
        set_view(wb, v)
        if not reuse:
            t1 = time.time()
            wb.save(path)
            res = recalc(path, recalc_py)
            print(f'  V{vi} recalc {time.time() - t1:.0f}s: {res.get("status")} formulas {res.get("total_formulas")} errors '
                  f'{res.get("total_errors")}')
            if res.get('total_errors'):
                print('   ', json.dumps(res.get('error_summary'), ensure_ascii=False)[:2000])
        vals = openpyxl.load_workbook(path, data_only=True)
        bkv = TV.Book(vals)
        c = TV.Cmp()
        if vi == views[0]:
            TV.compare_entry(bkv, E, c)
            red_counts(bkv, E, c)
        V = model_view(E, v)
        TV.compare_ledgers(bkv, V, c)
        TV.compare_reports(bkv, V, c)
        print(f'  V{vi}: {c.n} 项，不对 {len(c.bad)} 项')
        shown = {}
        for where, got, want in c.bad:
            key = where.split(' ')[0]
            shown[key] = shown.get(key, 0) + 1
            if shown[key] <= 6:
                print(f'    不对 {where}: 表 {got!r} 模型 {want!r}')
        if len(c.bad) > 0:
            print('    （按表）', {k: n for k, n in shown.items()})
        tot_n += c.n
        tot_bad += len(c.bad)
    print(f'{VER_NAME}: 共 {tot_n} 项，不对 {tot_bad} 项（{time.time() - t0:.0f}s）')
    return 1 if tot_bad else 0


if __name__ == '__main__':
    sys.exit(main())
