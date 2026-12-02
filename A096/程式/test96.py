"""Fake-data test: fills the fake ledger (tdata96) into the merged copy, LibreOffice recalculates it, and every 问题提示, the entry book's
automatic columns, every 底稿 cell and every report cell are compared with the independent model (tmodel96 / tview96). Four views:
首页 2025-12, 2026-02, 空着（＝最后记账的月份 2026-03）, 2025-09（开账以前：电价表用以后月份的）.
usage: test96.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair [--merged <合并验算档>]]
  --clean: without the rows filled in wrong on purpose; --reuse: only re-read the last recalculated files;
  --pair: build the 示范 books (clean data) into <输出资料夹> with build96.main (instead of the test).
  A096_VIEWS=1,3 runs only some of the views; A096_SMALL=1 is the small (development) size."""
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout96 import *
import tdata96 as T
from tmodel96 import Model, rnd, serial, N, tr
import tview96 as TV
import build96
from rbase96 import HOME

VIEWS = [dict(name='V1', year=2025, month=12), dict(name='V2', year=2026, month=2), dict(name='V3', year=None, month=None),
         dict(name='V4', year=2025, month=9)]


def fill_report(v):
    def f(wb):
        wb[HOME]['B4'] = v['year']
        wb[HOME]['D4'] = v['month']
    return f


def entry_checks(wb, d, M):
    out = []

    def eq(label, sheet, ref, want, tol=0.005):
        out.append((f'{sheet}!{ref} {label}', TV.val(wb[sheet], ref), want, tol))
    tipv = lambda x: x['tip'] if isinstance(x, dict) else x[-1]
    for sheet, cols, key in ((DW, DWc, 'units'), (ZJ, ZJc, 'zj'), (SD, SDc, 'sd'), (PT, PTc, 'pt'), (GJ, GJc, 'gj'), (DJ, DJc, 'dj'),
                             (ZC, ZCc, 'zc'), (HT, HTc, 'ht'), (QC, QCc, 'qc')):
        rows = d[key]
        for i, x in enumerate(rows):
            eq('提示', sheet, f'{cols["tip"]}{R0 + i}', tipv(x))
        eq('空行提示', sheet, f'{cols["tip"]}{R0 + len(rows)}', '')
    # 基础资料
    eq('设置提示', JC, f'A{max(SET.values()) + 1}', '')
    for a in M.accounts:
        rr = ACC0 + a['i'] - 1
        eq(f'{a["name"]} 提示', JC, f'{ACCc["tip"]}{rr}', '')
        eq(f'{a["name"]} 当前余额', JC, f'{ACCc["bal"]}{rr}', rnd(M.acc_bal(a['i'], N_MON)))
    eq('空账户', JC, f'{ACCc["tip"]}{ACC0 + len(M.accounts)}', '')
    for c in M.cats:
        rr = CAT0 + c['i'] - 1
        want = '费用要选利润表项目：' + '、'.join(GS_NAMES[g] for g in GS_EXP) if c['name'] == '测试类别' else ''
        eq(f'{c["name"]} 提示', JC, f'{CATc["tip"]}{rr}', want)
    eq('最后记录日', JC, f'{HC}{5 + HC_ITEMS.index("最后记录日")}', serial(M.last_date))
    eq('最后月序', JC, f'{HC}{5 + HC_ITEMS.index("最后月序")}', M.last_m)
    eq('总功率', JC, f'{HC}{5 + HC_ITEMS.index("总功率")}', M.power)
    # 往来单位
    for u in M.units:
        rr = R0 + u['j'] - 1
        eq(f'{u["name"]} 有效', DW, f'{DWc["ok"]}{rr}', 1 if u['ok'] else 0)
        eq(f'{u["name"]} 账期', DW, f'{DWc["days_u"]}{rr}', u['days'])
    # 资金台帐
    for r in M.zj:
        rr = R0 + r['i'] - 1
        lab = r['memo']
        eq(f'类别 {lab}', ZJ, f'{ZJc["cat"]}{rr}', r['cat'] or '')
        eq(f'余额 {lab}', ZJ, f'{ZJc["bal"]}{rr}', r['bal'])
        eq(f'对方余额 {lab}', ZJ, f'{ZJc["pbal"]}{rr}', r['pbal'])
        for k in ('ok', 'mi', 'gi', 'eff', 'net', 'amt', 'k', 'ck', 'gk', 'hu', 'ou', 'lu', 'su', 'htk', 'sk', 'acc_i', 'cat_i', 'peer_i',
                  'as_i', 'key', 'pkey'):
            want = r[k]
            if k == 'p_i':
                want = r['p']
            eq(f'{k} {lab}', ZJ, f'{ZJc[k]}{rr}', int(want) if isinstance(want, bool) else want)
        eq(f'p_i {lab}', ZJ, f'{ZJc["p_i"]}{rr}', r['p'])
    eq('空行余额', ZJ, f'{ZJc["bal"]}{R0 + len(M.zj)}', '')
    eq('空行类别', ZJ, f'{ZJc["cat"]}{R0 + len(M.zj)}', '')
    # 售电登记
    for r in M.sd:
        rr = R0 + r['i'] - 1
        for k in ('disc', 'mi', 'as_', 'ae', 're', 'rs', 'vat', 'sk', 'pk', 'bk'):
            eq(f'{k} 售电{r["i"]}', SD, f'{SDc[k]}{rr}', r[k])
        for k in ('d1', 'd2'):
            eq(f'{k} 售电{r["i"]}', SD, f'{SDc[k]}{rr}', serial(r[k]) if r[k] else '')
        eq(f'ok 售电{r["i"]}', SD, f'{SDc["ok"]}{rr}', 1 if r['ok'] else 0)
    # 平台统计
    for r in M.pt:
        rr = R0 + r['i'] - 1
        for k in ('kwh', 'mi', 'first', 'ok'):
            eq(f'{k} 平台{r["i"]}', PT, f'{PTc[k]}{rr}', r[k], tol=0.00006 if k == 'kwh' else 0.005)
    # 购电登记
    for g in M.gj:
        rr = R0 + g['i'] - 1
        for k in ('kwh', 'total', 'mi', 'sys', 'energy', 'ce', 'cb', 'vat', 'first', 'sk'):
            eq(f'{k} 购电{g["i"]}', GJ, f'{GJc[k]}{rr}', g[k], tol=0.00006 if k == 'kwh' else 0.005)
        eq(f'p_i 购电{g["i"]}', GJ, f'{GJc["p_i"]}{rr}', g['p'])
        eq(f'ok 购电{g["i"]}', GJ, f'{GJc["ok"]}{rr}', 1 if g['ok'] else 0)
        eq(f'du 购电{g["i"]}', GJ, f'{GJc["du"]}{rr}', serial(g['du']) if g['du'] else 0)
    # 电价表
    for r in M.dj:
        rr = R0 + r['i'] - 1
        for k in ('tp', 'tf', 'tv', 'mi', 'first', 'ok'):
            eq(f'{k} 电价{r["i"]}', DJ, f'{DJc[k]}{rr}', r[k], tol=1e-7 if k in ('tp', 'tf', 'tv') else 0.005)
    # 资产登记
    for a in M.zca:
        rr = R0 + a['i'] - 1
        lab = tr(a['no'])
        eq(f'月数 {lab}', ZC, f'{ZCc["months"]}{rr}', a['months_v'])
        eq(f'残值率 {lab}', ZC, f'{ZCc["salv"]}{rr}', a['salv_v'])
        eq(f'计入 {lab}', ZC, f'{ZCc["pl"]}{rr}', a['pl_v'])
        eq(f'每月 {lab}', ZC, f'{ZCc["mdep"]}{rr}', a['mdep'] if a['ok'] and a['n'] > 0 else '')
        eq(f'累计 {lab}', ZC, f'{ZCc["accum"]}{rr}', a['accum'])
        eq(f'净值 {lab}', ZC, f'{ZCc["net"]}{rr}', a['net'])
        for k in ('first', 'kind_i', 'grp', 'pl_i', 'bi', 's', 'n', 'cap', 'base', 's1', 'last', 'adj', 'di', 'end', 'adjm', 'cumd', 'gain',
                  'isnew', 'hd', 'sk', 'gk'):
            want = a[k]
            eq(f'{k} {lab}', ZC, f'{ZCc[k]}{rr}', int(want) if isinstance(want, bool) else want)
        eq(f'ok {lab}', ZC, f'{ZCc["ok"]}{rr}', 1 if a['ok'] else 0)
        eq(f'p_i {lab}', ZC, f'{ZCc["p_i"]}{rr}', a['p'])
        eq(f'sv {lab}', ZC, f'{ZCc["sv"]}{rr}', a['sv'])
    # 合同台账、期初余额
    for h in M.ht:
        rr = R0 + h['i'] - 1
        eq(f'ok 合同{h["i"]}', HT, f'{HTc["ok"]}{rr}', 1 if h['ok'] else 0)
        eq(f'one 合同{h["i"]}', HT, f'{HTc["one"]}{rr}', h['one'])
        eq(f'p_i 合同{h["i"]}', HT, f'{HTc["p_i"]}{rr}', h['p'])
        eq(f'type_i 合同{h["i"]}', HT, f'{HTc["type_i"]}{rr}', h['ti'])
    for q in M.qc:
        rr = R0 + q['i'] - 1
        eq(f'ok 期初{q["i"]}', QC, f'{QCc["ok"]}{rr}', q['ok'])
        eq(f'it 期初{q["i"]}', QC, f'{QCc["it"]}{rr}', q['it'])
    return out


def run(recalc, outdir, clean=False, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    d = T.make(clean=clean)
    which = [int(x) for x in os.environ.get('A096_VIEWS', '1,2,3,4').split(',')]
    total_ok = total = 0
    for n_, v in enumerate(VIEWS, 1):
        if n_ not in which:
            continue
        path = os.path.join(outdir, f'test_{v["name"]}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse:
            info = build96.recalc_merged(path, recalc, lambda wb: T.fill(wb, d), fill_report(v))
            print(v['name'], 'recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', flush=True)
        else:
            from entry96 import build_entry
            from report96 import build_report
            build_report(build_entry(), ext=False)
        wb = load_workbook(path, data_only=True)
        M = Model(d, v['year'], v['month'])
        res = entry_checks(wb, d, M) + TV.checks(wb, M)
        bad = [(lab, got, want) for lab, got, want, tol in res if not TV.same(got, want, tol)]
        total += len(res)
        total_ok += len(res) - len(bad)
        print(v['name'], f'{len(res) - len(bad)}/{len(res)} ok', flush=True)
        for lab, got, want in bad[:80]:
            print('   ', lab, 'got', repr(got), 'want', repr(want))
    print('TOTAL', f'{total_ok}/{total} ok')
    return total_ok == total


def pair(recalc, outdir, merged=None):
    d = T.make(clean=True)

    def fr(wb):
        wb[HOME]['B4'] = None
        wb[HOME]['D4'] = None
    return build96.main(outdir, recalc, lambda wb: T.fill(wb, d), fr, merged_path=merged)


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    recalc, outdir = args[0], args[1]
    if '--pair' in sys.argv:
        pair(recalc, outdir, mp)
    else:
        ok = run(recalc, outdir, clean='--clean' in sys.argv, reuse='--reuse' in sys.argv)
        sys.exit(0 if ok else 1)
