"""Fake-data test: fills the fake ledger (tdatayz) into the merged copy, LibreOffice recalculates it, and every 问题提示, the entry book's
automatic columns and the report cells are compared with the independent model (tmodelyz / tviewyz). Three views (首页 2025-12 不分摊;
2026-03 按收入分摊; 空着 按比例分摊), each with its own 往来对账单 and 项目明细 selection.
usage: testyz.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair [--merged <合并验算档>]]
  --clean: without the rows filled in wrong on purpose; --reuse: only re-read the last recalculated files;
  --pair: build the 示范 books (clean data) into <输出资料夹> with buildyz.main (instead of the test).
  YZ_VIEWS=1,3 runs only some of the views; YZ_SMALL=1 is the small (development) size."""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layoutyz import *
import tdatayz as T
from tmodelyz import Model, rnd
import tviewyz as TV
import buildyz
from rbaseyz import ROWS, HOME, DZ, XMX

D = dt.date
VIEWS = [dict(name='V1', year=2025, month=12, alloc='不分', dz=('乙电厂', None, None, None), mx=('乙电厂供煤', None, None)),
         dict(name='V2', year=2026, month=3, alloc='按收入', dz=('戊煤业', D(2025, 11, 1), D(2026, 2, 28), None),
              mx=('丙工地装载机', D(2026, 1, 1), D(2026, 3, 31))),
         dict(name='V3', year=None, month=None, alloc='按比例', dz=('丁物流', None, None, '应付'), mx=(None, None, None))]
ALLOC = {'不分': 1, '按收入': 2, '按比例': 3}


def fill_entry(d, v):
    def f(wb):
        T.fill(wb, d)
        wb[JC][f'B{SET["alloc"]}'] = v['alloc']
    return f


def fill_report(v):
    def f(wb):
        h = wb[HOME]
        h['B4'] = v['year']
        h['D4'] = v['month']
        z = wb[DZ]
        u, a, b, w = v['dz']
        z['B3'], z['D3'], z['F3'], z['H3'] = u, a, b, w
        x = wb[XMX]
        p, a, b = v['mx']
        x['B3'], x['D3'], x['F3'] = p, a, b
    return f


def entry_checks(wb, d, M):
    out = []

    def eq(label, sheet, ref, want, tol=0.005):
        out.append((f'{sheet}!{ref} {label}', TV.val(wb[sheet], ref), want, tol))
    for sheet, cols, rows in ((DW, DWc, d['dw']), (XM, XMc, d['xm']), (CLV, CLc, d['cl']), (ML, MLc, d['ml']), (SR, SRc, d['sr']),
                              (XS, XSc, d['xs']), (CG, CGc, d['cg']), (PD, PDc, d['pd']), (ZJ, ZJc, d['zj']), (FY, FYc, d['fy']),
                              (TZ, TZc, d['tz']), (PJ, PJc, d['pj'])):
        for i, row in enumerate(rows):
            eq('提示', sheet, f'{cols["tip"]}{R0 + i}', row['tip'])
        eq('空行提示', sheet, f'{cols["tip"]}{R0 + len(rows)}', '')
    bal = M.running_balances()
    for r in M.zj:
        w = bal[r['i']]
        eq(f'余额 {r["memo"]}', ZJ, f'{ZJc["bal"]}{R0 + r["i"] - 1}', '' if w is None else w)
    for j, u in enumerate(M.units, 1):
        eq(f'{u["name"]} 货款余额', DW, f'{DWc["h"]}{R0 + j - 1}', rnd(M.h_at(j, N_MON)) if u['ok'] else '')
        eq(f'{u["name"]} 其他往来', DW, f'{DWc["o"]}{R0 + j - 1}', rnd(M.o_at(j, N_MON)) if u['ok'] else '')
    for a in M.accounts:
        eq(f'{a["name"]} 当前余额', JC, f'{ACCc["bal"]}{ACC0 + a["i"] - 1}', rnd(M.acc_bal(a['i'], N_MON)))
    for r in M.sr:
        if r['ok']:
            eq(f'收入金额 {r["memo"]}', SR, f'{SRc["amt"]}{R0 + r["i"] - 1}', r['amt'])
    for a in M.vehicles:
        rr = R0 + a['i'] - 1
        if a['ok'] and a['fa']:
            eq(f'{a["no"]} 月折旧', CLV, f'{CLc["mdep"]}{rr}', a['mdep'])
            eq(f'{a["no"]} 累计折旧', CLV, f'{CLc["accum"]}{rr}', a['base'] + M._cum_after(a, M.last_m))
    for it in M.items:
        if not it['ok']:
            continue
        cnts = [(r['m'], r['count']) for r in M.pd if r['ok'] and r['j'] == it['i']]
        if cnts:
            lc, q = max(cnts)
        else:
            lc, q = 0, it['q0']
        q += sum(r['qty'] for r in M.cg if r['ok'] and r['j'] == it['i'] and r['m'] > lc)
        q -= sum(r['qty'] for r in M.xs if r['ok'] and r['j'] == it['i'] and r['m'] > lc)
        eq(f'{it["name"]} 当前数量', ML, f'{MLc["qnow"]}{R0 + it["i"] - 1}', q, tol=1e-6)
    for b in M.pj:
        rr = R0 + b['i'] - 1
        if b['ok']:
            cash = M.bill_cash(b, N_MON) if b['dir'] == 1 else M.bill_paid(b, N_MON)
            eq(f'{b["no"]} 到账', PJ, f'{PJc["cash"]}{rr}', abs(cash))
            due_passed = b['due'] < M.last_date
            if b['dir'] == 2:
                st = '已兑付' if cash >= b['amt'] - 0.005 else ('到期未付' if due_passed else '未兑付')
            else:
                st = {0: '在手（已到期）' if due_passed else '在手', 1: '已背书',
                      2: '已贴现·钱到了' if cash >= b['tr'] - 0.005 else '已贴现·钱没到',
                      3: '已托收·钱到了' if cash >= b['tr'] - 0.005 else '已托收·钱没到', 4: '已退回'}[b['out']]
            eq(f'{b["no"]} 状态', PJ, f'{PJc["state"]}{rr}', st)
            hold = (b['dir'] == 1 and b['out'] == 0) or (b['dir'] == 2 and cash < b['amt'] - 0.005)
            eq(f'{b["no"]} 距到期', PJ, f'{PJc["days"]}{rr}', (b['due'] - M.last_date).days if hold else '')
    bkname = lambda c: '' if c <= 0 else ('公共' if c == PUB else M.bkn[c - 1])

    def chain(x, v, c):
        if x:
            return M.projects[x - 1]['bk']
        if v:
            return M.vehicles[v - 1]['bk']
        if c and c['bk'] > 0:
            return c['bk']
        return PUB
    for r, x in zip(M.zj, d['zj']):
        rr = R0 + r['i'] - 1
        eq(f'类别 {r["memo"]}', ZJ, f'{ZJc["cat"]}{rr}', r['cat'] or '')
        c = M.cats.get(r['cat'])
        if x.get('bk'):
            want = x['bk']
        elif c and c['ct'] in (CT['费用'], CT['其他收入']):
            want = bkname(chain(r['x'], r['v'], c))
        else:
            want = ''
        eq(f'版块 {r["memo"]}', ZJ, f'{ZJc["bk"]}{rr}', want)
    for r, x in zip(M.fy, d['fy']):
        rr = R0 + r['i'] - 1
        c = r['c']
        if x.get('bk'):
            want = x['bk']
        elif c and c['ct'] == CT['费用']:
            want = bkname(chain(r['x'], r['v'], c))
        else:
            want = ''
        eq(f'版块 {r["memo"]}', FY, f'{FYc["bk"]}{rr}', want)
        if r['ok']:
            eq(f'每月 {r["memo"]}', FY, f'{FYc["mamt"]}{rr}', r['mamt'] if r['n'] > 1 else '')
    for r, x in zip(M.sr, d['sr']):
        rr = R0 + r['i'] - 1
        if x.get('party') is not None:
            want = x['party']
        elif x.get('inner'):
            want = ''
        else:
            want = (M.projects[r['x'] - 1]['cust'] or '') if r['x'] else ''
        eq(f'客户 {r["memo"]}', SR, f'{SRc["party"]}{rr}', want)
        want = x['bk'] if x.get('bk') else (bkname(M.projects[r['x'] - 1]['bk']) if r['x'] else '')
        eq(f'版块 {r["memo"]}', SR, f'{SRc["bk"]}{rr}', want)
    for a, x in zip(M.vehicles, d['cl']):
        rr = R0 + a['i'] - 1
        want = x['bk'] if x.get('bk') else bkname(CL_KIND_BK.get(x.get('kind'), 0))
        eq(f'{a["no"]} 版块', CLV, f'{CLc["bk"]}{rr}', want)
    return out


def run(recalc, outdir, clean=False, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    d = T.set_counts(T.make(clean=clean))
    which = [int(x) for x in os.environ.get('YZ_VIEWS', '1,2,3').split(',')]
    total_ok = total = 0
    for n_, v in enumerate(VIEWS, 1):
        if n_ not in which:
            continue
        path = os.path.join(outdir, f'test_{v["name"]}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse:
            info = buildyz.recalc_merged(path, recalc, fill_entry(d, v), fill_report(v))
            print(v['name'], 'recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', flush=True)
        else:
            from openpyxl import Workbook
            from entryyz import build_entry
            from reportyz import build_report
            wb_ = build_entry()
            build_report(wb_, ext=False)
        wb = load_workbook(path, data_only=True)
        M = Model(d, v['year'], v['month'], alloc=ALLOC[v['alloc']], dz=v['dz'], mx=v['mx'])
        res = entry_checks(wb, d, M) + TV.checks(wb, M, ROWS)
        bad = [(lab, got, want) for lab, got, want, tol in res if not TV.same(got, want, tol)]
        total += len(res)
        total_ok += len(res) - len(bad)
        print(v['name'], f'{len(res) - len(bad)}/{len(res)} ok', flush=True)
        for lab, got, want in bad[:60]:
            print('   ', lab, 'got', repr(got), 'want', repr(want))
    print('TOTAL', f'{total_ok}/{total} ok')
    return total_ok == total


def pair(recalc, outdir, merged=None):
    d = T.set_counts(T.make(clean=True))
    v = dict(year=2026, month=3, alloc='按收入', dz=(None, None, None, None), mx=(None, None, None))

    def fe(wb):
        T.fill(wb, d)
        wb[JC][f'B{SET["alloc"]}'] = v['alloc']

    def fr(wb):
        wb[HOME]['B4'] = None
        wb[HOME]['D4'] = None
        wb[DZ]['B3'] = '乙电厂'
        wb[XMX]['B3'] = '乙电厂供煤'
    return buildyz.main(outdir, recalc, fe, fr, merged_path=merged)


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    recalc, outdir = args[0], args[1]
    if '--pair' in sys.argv:
        mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
        pair(recalc, outdir, mp)
    else:
        ok = run(recalc, outdir, clean='--clean' in sys.argv, reuse='--reuse' in sys.argv)
        sys.exit(0 if ok else 1)
