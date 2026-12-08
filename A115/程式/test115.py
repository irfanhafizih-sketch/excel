"""Fake-data test: fills the fake ledger (tdata115) into the merged copy, LibreOffice recalculates it, and every 问题提示, the entry book's
automatic columns (voucher lines included), every 底稿 cell and every report cell are compared with the independent model (tmodel115 /
tmodel115b / tview115). Six views (首页 and the yellow cells of 明细账, 记账凭证, 贷款明细):
  V1 2025-12, 明细账 1002 公户 2025-11-15～2025-12-20, 记账凭证 空（本月第一张）, 贷款明细 空（第一笔）
  V2 2026-02, 明细账 5602 办公费 2026-02-10～2026-02-28, 记账凭证 转-003, 贷款明细 DK003
  V3 空着（＝最后记账的月份 2026-03）, 明细账 3103 2025-10-01～, 记账凭证 记-005, 贷款明细 DK001
  V4 2025-09（开账以前：电价表用以后月份的）, 明细账 9999（不在科目表）, 贷款明细 DK002
  V5 2026-01, 明细账 3104 利润分配（含两个明细：年末结转）2025-10-01～, 记账凭证 转-001, 贷款明细 DK004
  V6 2026-03, 明细账 2203 预收账款—甲车队（起始空着＝年初：上年结转）, 记账凭证 转-099（没有这一张）, 贷款明细 DK005
usage: test115.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--entry] [--pair [--merged <合并验算档>]]
  --clean: without the rows filled in wrong on purpose; --reuse: only re-read the last recalculated files; --entry: only the entry book;
  --pair: build the 示范 books (clean data) into <输出资料夹> with build115.main (instead of the test).
  A115_VIEWS=1,3 runs only some of the views; A115_SMALL=1 is the small (development) size."""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout115 import *
import tdata115 as T
from tmodel115 import rnd, serial, N, tr
from tmodel115b import Model
import tview115 as TV
import tview115o as TVO
import build115
from rbase115 import HOME, MXZ, PZ, DKM

D = dt.date
VIEWS = [dict(name='V1', year=2025, month=12, sel=dict(b3='1002', d3='公户', f3=D(2025, 11, 15), h3=D(2025, 12, 20))),
         dict(name='V2', year=2026, month=2, sel=dict(b3='5602', d3='办公费', f3=D(2026, 2, 10), h3=D(2026, 2, 28), h2='转-003', lb3='DK003')),
         dict(name='V3', year=None, month=None, sel=dict(b3='3103', f3=D(2025, 10, 1), h2='记-005', lb3='DK001')),
         dict(name='V4', year=2025, month=9, sel=dict(b3='9999', lb3='DK002')),
         dict(name='V5', year=2026, month=1, sel=dict(b3='3104', f3=D(2025, 10, 1), h2='转-001', lb3='DK004')),
         dict(name='V6', year=2026, month=3, sel=dict(b3='2203 预收账款', d3='甲车队', h2='转-099', lb3='DK005'))]


def fill_report(v):
    def f(wb):
        wb[HOME]['B4'] = v['year']
        wb[HOME]['D4'] = v['month']
        s = v['sel']
        wb[MXZ]['B3'] = s.get('b3')
        wb[MXZ]['D3'] = s.get('d3')
        wb[MXZ]['F3'] = s.get('f3')
        wb[MXZ]['H3'] = s.get('h3')
        wb[PZ]['H2'] = s.get('h2')
        wb[DKM]['B3'] = s.get('lb3')
    return f


def entry_checks(wb, d, M):
    out = []

    def eq(label, sheet, ref, want, tol=0.005):
        out.append((f'{sheet}!{ref} {label}', TV.val(wb[sheet], ref), want, tol))
    b = lambda x: int(x) if isinstance(x, bool) else x
    tipv = lambda x: x['tip'] if isinstance(x, dict) else x[-1]
    for sheet, cols, key in ((DW, DWc, 'units'), (ZJ, ZJc, 'zj'), (SD, SDc, 'sd'), (GJ, GJc, 'gj'), (DJ, DJc, 'dj'),
                             (ZC, ZCc, 'zc'), (HT, HTc, 'ht'), (QC, QCc, 'qc'), (LN, LNc, 'ln'), (SG, SGc, 'sg')):
        rows = d[key]
        for i, x in enumerate(rows):
            eq('提示', sheet, f'{cols["tip"]}{R0 + i}', tipv(x))
        eq('空行提示', sheet, f'{cols["tip"]}{R0 + len(rows)}', '')
    # ---------------------------------------------------------------- 会计科目
    for k in M.K:
        rr = R0 + k['j'] - 1
        if k['code'] is None and k['name'] is None:
            eq('空行提示', KM, f'{KMc["tip"]}{rr}', '')
            break
        lab = f'{k["code"]} {k["name"]}'
        eq(f'提示 {lab}', KM, f'{KMc["tip"]}{rr}', k['tip'])
        eq(f'类别 {lab}', KM, f'{KMc["cls"]}{rr}', k['cls'])
        eq(f'方向 {lab}', KM, f'{KMc["dir"]}{rr}', k['dirt'])
        for c in ('ok', 'cn', 'lvl', 'par', 'first', 'ci', 'dr', 'ax', 'bsi', 'grp', 'sys', 'hasch', 'man', 'oq', 'kid', 'full'):
            eq(f'{c} {lab}', KM, f'{KMc[c]}{rr}', k[c])
    # ---------------------------------------------------------------- 基础资料
    eq('设置提示', JC, f'A{max(SET.values()) + 1}', '')
    for a in M.accounts:
        rr = ACC0 + a['i'] - 1
        eq(f'{a["name"]} 提示', JC, f'{ACCc["tip"]}{rr}', '')
        eq(f'{a["name"]} 当前余额', JC, f'{ACCc["bal"]}{rr}', rnd(M.acc_bal(a['i'], N_MON)))
        eq(f'{a["name"]} 科目', JC, f'{JCh["acckm"]}{rr}', a['km'])
    eq('空账户', JC, f'{ACCc["tip"]}{ACC0 + len(M.accounts)}', '')
    for c in M.cats:
        rr = CAT0 + c['i'] - 1
        eq(f'{c["name"]} 提示', JC, f'{CATc["tip"]}{rr}', c['tip'])
        for col, kk in (('cattype', 'ct'), ('catgs', 'gs'), ('catcg', 'cg'), ('catlf', 'lf'), ('catkm', 'km'), ('catax', 'ax'), ('catpl', 'pl')):
            eq(f'{c["name"]} {col}', JC, f'{JCh[col]}{rr}', c[kk])
    eq('最后记录日', JC, f'{HC}{5 + HC_ITEMS.index("最后记录日")}', serial(M.last_date_e))
    eq('最后月序', JC, f'{HC}{5 + HC_ITEMS.index("最后月序")}', M.last_m_e)
    eq('总功率', JC, f'{HC}{5 + HC_ITEMS.index("总功率")}', M.power)
    # ---------------------------------------------------------------- 往来单位
    for u in M.units:
        rr = R0 + u['j'] - 1
        lab = u['name']
        eq(f'科目 {lab}', DW, f'{DWc["km"]}{rr}', u['km_text'])
        eq(f'有效 {lab}', DW, f'{DWc["ok"]}{rr}', 1 if u['ok'] else 0)
        eq(f'账期 {lab}', DW, f'{DWc["days_u"]}{rr}', u['days'])
        eq(f'类型 {lab}', DW, f'{DWc["type_i"]}{rr}', u['t'])
        eq(f'科目序 {lab}', DW, f'{DWc["km_i"]}{rr}', u['km'])
        eq(f'往来组 {lab}', DW, f'{DWc["kgrp"]}{rr}', u['kgrp'])
    # ---------------------------------------------------------------- 资金台帐
    for r in M.zj:
        rr = R0 + r['i'] - 1
        lab = f'{r["i"]} {r["memo"]}'
        eq(f'余额 {lab}', ZJ, f'{ZJc["bal"]}{rr}', r['bal'])
        eq(f'对方余额 {lab}', ZJ, f'{ZJc["pbal"]}{rr}', r['pbal'])
        eq(f'凭证号 {lab}', ZJ, f'{ZJc["vno"]}{rr}', r['vno'])
        for k in ('key', 'pkey', 'ok', 'mi', 'gi', 'acc_i', 'acc_t', 'cat_i', 'ct', 'gs', 'cg', 'p_t', 'peer_i', 'as_i', 'ln_i', 'lacc', 'ckm',
                  'eff', 'net', 'amt', 'k', 'ck', 'gk', 'htk', 'sk', 'vn', 'vk', 'cross', 'bkm', 'baux', 'pk', 'lk2', 'lk3', 'vkC'):
            eq(f'{k} {lab}', ZJ, f'{ZJc[k]}{rr}', b(r[k]))
        eq(f'p_i {lab}', ZJ, f'{ZJc["p_i"]}{rr}', r['p'])
        eq(f'date_u {lab}', ZJ, f'{ZJc["date_u"]}{rr}', r['du'])
        for s_ in ZJ_SLOTS:
            k, m, v = r['sl'][s_]
            eq(f'k{s_} {lab}', ZJ, f'{ZJc["k" + s_]}{rr}', k)
            eq(f'm{s_} {lab}', ZJ, f'{ZJc["m" + s_]}{rr}', m)
            eq(f'v{s_} {lab}', ZJ, f'{ZJc["v" + s_]}{rr}', v)
    eq('空行余额', ZJ, f'{ZJc["bal"]}{R0 + len(M.zj)}', '')
    # ---------------------------------------------------------------- 售电登记
    for r in M.sdr:
        rr = R0 + r['i'] - 1
        lab = f'售电{r["i"]}'
        for k in ('disc', 'mi', 'as_', 'ae', 'sk', 'pk', 'bk', 'vk', 'wk', 'p_t', 'du'):
            eq(f'{k} {lab}', SD, f'{SDc[k]}{rr}', r[k])
        for k in ('d1', 'd2'):
            eq(f'{k} {lab}', SD, f'{SDc[k]}{rr}', serial(r[k]) if r[k] else '')
        eq(f'ok {lab}', SD, f'{SDc["ok"]}{rr}', 1 if r['ok'] else 0)
        eq(f'p_i {lab}', SD, f'{SDc["p_i"]}{rr}', r['p'])
        for s_ in SD_SLOTS:
            k, m, v = r['sl'][s_]
            for c, w in (('k', k), ('m', m), ('v', v)):
                eq(f'{c}{s_} {lab}', SD, f'{SDc[c + s_]}{rr}', w)
    # ---------------------------------------------------------------- 购电登记
    for g in M.gj:
        rr = R0 + g['i'] - 1
        lab = f'购电{g["i"]}'
        for k in ('total', 'mi', 'trans', 'sys', 'basic', 'energy', 'rsum', 'hasr', 'kp', 'kf', 'kv', 'ep', 'ef', 'ev', 'first', 'sk', 'du',
                  'vk', 'wk') + tuple('q' + x for x in TOU_K) + tuple('c' + x for x in TOU_K):
            eq(f'{k} {lab}', GJ, f'{GJc[k]}{rr}', g[k], tol=0.0000001 if k == 'rsum' else 0.0006 if k[0] in 'kq' else 0.005)
        eq(f'p_i {lab}', GJ, f'{GJc["p_i"]}{rr}', g['p'])
        eq(f'mu {lab}', GJ, f'{GJc["mu"]}{rr}', serial(g['mu']) if g['mu'] else 0)
        eq(f'ok {lab}', GJ, f'{GJc["ok"]}{rr}', 1 if g['ok'] else 0)
        for s_ in GJ_SLOTS:
            k, m, v = g['sl'][s_]
            for c, w in (('k', k), ('m', m), ('v', v)):
                eq(f'{c}{s_} {lab}', GJ, f'{GJc[c + s_]}{rr}', w)
    # ---------------------------------------------------------------- 电价表
    for r in M.dj:
        rr = R0 + r['i'] - 1
        for k in ('tp', 'tf', 'tv', 'mi', 'first', 'ok'):
            eq(f'{k} 电价{r["i"]}', DJ, f'{DJc[k]}{rr}', r[k], tol=1e-7 if k in ('tp', 'tf', 'tv') else 0.005)
    # ---------------------------------------------------------------- 资产登记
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
                  'isnew', 'hd', 'sk', 'gk', 'akm', 'dd', 'vkA', 'vkC', 'wk'):
            eq(f'{k} {lab}', ZC, f'{ZCc[k]}{rr}', b(a[k]))
        eq(f'ok {lab}', ZC, f'{ZCc["ok"]}{rr}', 1 if a['ok'] else 0)
        eq(f'p_i {lab}', ZC, f'{ZCc["p_i"]}{rr}', a['p'])
        eq(f'sv {lab}', ZC, f'{ZCc["sv"]}{rr}', a['sv'])
        eq(f'bdu {lab}', ZC, f'{ZCc["bdu"]}{rr}', serial(a['bdu']) if a['bdu'] else 0)
        for s_ in ZC_SLOTS:
            k, m, v = a['sl'][s_]
            for c, w in (('k', k), ('m', m), ('v', v)):
                eq(f'{c}{s_} {lab}', ZC, f'{ZCc[c + s_]}{rr}', w)
    # ---------------------------------------------------------------- 贷款登记
    for x in M.ln:
        rr = R0 + x['i'] - 1
        lab = tr(x['no']) or f'贷款{x["i"]}'
        eq(f'计息 {lab}', LN, f'{LNc["how"]}{rr}', x['how_v'])
        eq(f'科目 {lab}', LN, f'{LNc["km"]}{rr}', x['km_v'])
        for k in ('got', 'back', 'bal', 'ipaid', 'state'):
            eq(f'{k} {lab}', LN, f'{LNc[k]}{rr}', x[k])
        eq(f'ok {lab}', LN, f'{LNc["ok"]}{rr}', 1 if x['ok'] else 0)
        for c, k in (('first', 'first'), ('p_i', 'p'), ('type_i', 'ti'), ('how_i', 'how_i'), ('km_i', 'km'), ('rate_u', 'rate_u'), ('s', 's'),
                     ('d2u', 'd2u')):
            if not x['ok'] and c in ('how_i', 'km_i', 's', 'rate_u'):
                continue
            eq(f'{c} {lab}', LN, f'{LNc[c]}{rr}', b(x[k]), tol=0.00001 if c == 'rate_u' else 0.005)
    # ---------------------------------------------------------------- 手工凭证
    for s in M.sg:
        rr = R0 + s['j'] - 1
        lab = f'{s["j"]} {s["memo"]}'
        for c, k in (('ok', 'ok'), ('rok', 'rok'), ('du', 'du'), ('mi', 'mi'), ('nn', 'nn'), ('km_i', 'ki'), ('ax', 'ax'), ('p_i', 'p'),
                     ('cat_i', 'ci'), ('aux', 'aux'), ('v', 'v'), ('gk', 'gk'), ('gsum', 'gsum'), ('gbad', 'gbad'), ('gn', 'gn'),
                     ('gfirst', 'gfirst'), ('lk', 'lk'), ('m', 'm'), ('val', 'val'), ('pk', 'pk'), ('gs', 'gs'), ('amt', 'amt'), ('k', 'k'),
                     ('ck', 'ck'), ('cgk', 'cgk'), ('vk', 'vk'), ('vl', 'vl'), ('sk', 'sk')):
            eq(f'{c} {lab}', SG, f'{SGc[c]}{rr}', b(s[k]))
    # ---------------------------------------------------------------- 合同台账、期初余额
    for h in M.ht:
        rr = R0 + h['i'] - 1
        eq(f'ok 合同{h["i"]}', HT, f'{HTc["ok"]}{rr}', 1 if h['ok'] else 0)
        eq(f'one 合同{h["i"]}', HT, f'{HTc["one"]}{rr}', h['one'])
        eq(f'p_i 合同{h["i"]}', HT, f'{HTc["p_i"]}{rr}', h['p'])
        eq(f'type_i 合同{h["i"]}', HT, f'{HTc["type_i"]}{rr}', h['ti'])
    for q in M.qc:
        rr = R0 + q['i'] - 1
        lab = f'期初{q["i"]}'
        for c, k in (('ok', 'ok'), ('km_i', 'ki'), ('ax', 'ax'), ('p_i', 'p'), ('aux', 'aux'), ('v', 'v'), ('lk', 'lk'), ('pk', 'pk')):
            if not q['ok'] and c in ('aux', 'v', 'lk', 'pk'):
                continue
            eq(f'{c} {lab}', QC, f'{QCc[c]}{rr}', q[k])
    return out


def run(recalc, outdir, clean=False, reuse=False, entry_only=False):
    os.makedirs(outdir, exist_ok=True)
    d = T.make(clean=clean)
    which = [int(x) for x in os.environ.get('A115_VIEWS', '1,2,3,4,5,6').split(',')]
    total_ok = total = 0
    for n_, v in enumerate(VIEWS, 1):
        if n_ not in which:
            continue
        path = os.path.join(outdir, f'test_{v["name"]}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse:
            info = build115.recalc_merged(path, recalc, lambda wb: T.fill(wb, d), fill_report(v), lambda wb: T.fill_order(wb, d))
            print(v['name'], 'recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', flush=True)
        else:
            from entry115 import build_entry
            from report115 import build_report
            build_report(build_entry(), ext=False)
        wb = load_workbook(path, data_only=True)
        M = Model(d, v['year'], v['month'], v['sel'])
        res = entry_checks(wb, d, M) + ([] if entry_only else TV.checks(wb, M) + TVO.checks(wb, M))
        bad = [(lab, got, want) for lab, got, want, tol in res if not TV.same(got, want, tol)]
        total += len(res)
        total_ok += len(res) - len(bad)
        print(v['name'], f'{len(res) - len(bad)}/{len(res)} ok', flush=True)
        for lab, got, want in bad[:120]:
            print('   ', lab, 'got', repr(got), 'want', repr(want))
        if entry_only:
            break
    print('TOTAL', f'{total_ok}/{total} ok')
    return total_ok == total


def pair(recalc, outdir, merged=None):
    """the 示范 books (clean fake data, 首页 and the yellow cells empty), then the same comparison with the model as run()"""
    d = T.make(clean=True)
    v = dict(name='示范', year=None, month=None, sel={})
    info = build115.main(outdir, recalc, lambda wb: T.fill(wb, d), fill_report(v), lambda wb: T.fill_order(wb, d), merged_path=merged)
    wb = info['src']
    M = Model(d, None, None, {})
    res = entry_checks(wb, d, M) + TV.checks(wb, M) + TVO.checks(wb, M)
    bad = [(lab, got, want) for lab, got, want, tol in res if not TV.same(got, want, tol)]
    print('示范', f'{len(res) - len(bad)}/{len(res)} ok', flush=True)
    for lab, got, want in bad[:120]:
        print('   ', lab, 'got', repr(got), 'want', repr(want))
    info['ok'] = not bad
    return info


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    recalc, outdir = args[0], args[1]
    if '--pair' in sys.argv:
        sys.exit(0 if pair(recalc, outdir, mp)['ok'] else 1)
    else:
        ok = run(recalc, outdir, clean='--clean' in sys.argv, reuse='--reuse' in sys.argv, entry_only='--entry' in sys.argv)
        sys.exit(0 if ok else 1)
