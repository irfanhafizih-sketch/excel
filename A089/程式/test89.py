"""Synthetic test of A089 (药品代理商): the made-up books of tdata89 (开账 2025-10-01, 2025-10 … 2026-03) are written into the
entry book, the merged copy (entry + report sheets, local refs) is recalculated in LibreOffice for three looks of the 首页, and every
底稿 column that matters is compared with tmodel89 (an independent Python model of the rules) by tview89, plus the reports that are
read straight off the 底稿 (资金状况, 营业利润表, 应收汇总, 应付汇总, 业务员工资 …) through their own checks:
  1. 2025年12月 (区间空着 = 开账日 … 最后记录日);
  2. 2026年2月, 起止 2025-11-01 … 2026-01-31;
  3. 首页空着 (= 最后记录的月份 2026年3月).
usage: test89.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test89.py <recalc.py> <输出资料夹> --pair [--merged <合并验算档>]   the two linked books with the clean data (= 示范/,
                 首页空着; the merged copy goes to the 输出资料夹 unless --merged says where)
       A089_VIEWS=1,3 only those looks; A089_SMALL=1 small capacities (quick; never for 示范)."""
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
from openpyxl import load_workbook

import build89
import tdata89 as T
import tmodel89
import tview89
from layout89 import *
from rbase89 import HOME

LABELS = ['2025年12月（区间空着）', '2026年2月，区间 2025-11-01～2026-01-31', '首页空着（2026年3月）', '2025年9月（开账以前的月份）']


def fill_for(clean):
    return lambda wb: T.fill(wb, clean=clean)


DETAIL = [  # per look: 应收明细, 应付明细, 资金日记账 (B3)
    ('甲药房', '张恒春', '招商银行卡'),
    ('沧县药材', '马一', '微信'),
    ('刘三', '后勤甲', '农行公户'),
    ('丁医药', '沧县药材', '现金'),
]


def fill_view_for(view, i=None):
    def f(wb):
        T.fill_view(wb, view)
        if i is not None:
            for sheet, v in zip(('应收明细', '应付明细', '资金日记账'), DETAIL[i - 1]):
                wb[sheet]['B3'] = v
    return f


def find_row(ws, text, col=1, start=1):
    for r in range(start, ws.max_row + 1):
        if ws.cell(r, col).value == text:
            return r
    return None


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def ties(src, m, C):
    """reports that must agree with each other and with the model (catches a line left out of a report formula)"""
    zk = src['资金状况']
    Tn = {}
    for r in range(5, 40):
        n = zk.cell(r, 8).value
        if isinstance(n, str) and n.startswith('zk_T'):
            Tn[int(n[4:])] = num(zk.cell(r, 9).value)
    C.eq('红包汇总.月末没发 合计＝资金状况应返红包', src['红包汇总']['P5'].value, Tn[14])
    bz = src['保证金台账']
    r1 = find_row(bz, '合计')
    r2 = find_row(bz, '合计', start=r1 + 1)
    C.eq('保证金台账①合计＝资金状况应收保证金', bz.cell(r1, 5).value, Tn[2])
    C.eq('保证金台账②合计＝资金状况应付保证金', bz.cell(r2, 5).value, Tn[9])
    C.eq('资金汇总.本月月末合计＝资金状况银行现金', src['资金汇总']['J6'].value, Tn[1])
    wh = src['未回款']
    C.eq('未回款.未回款合计', wh['K6'].value, sum(r['openq'] for r in m.xd if r['openq'] > 0.005))
    C.eq('未回款.超期合计', wh['N6'].value, sum(r['odq'] for r in m.xd if r['odq'] > 0.005))
    ys = src['应收汇总']
    C.eq('应收汇总.期末＝期初＋增加－回款＋调整', num(ys['I6'].value),
         num(ys['E6'].value) + num(ys['F6'].value) - num(ys['G6'].value) + num(ys['H6'].value))
    yf = src['应付汇总']
    secs = []
    r = 1
    for _ in range(5):
        r = find_row(yf, '合计', start=r + 1)
        secs.append(r)
        g = lambda c_: num(yf.cell(r, c_).value)
        C.eq(f'应付汇总 第{len(secs)}段 期末＝期初＋增加－减少＋调整', g(6), g(2) + g(3) - g(4) + g(5))
    if m.q_hi == m.mend:                       # 区间止 = 首页的月末: the 期末 of the 应收／应付汇总 = 资金状况
        C.eq('应收汇总.期末合计＝资金状况应收－预收', num(ys['I6'].value), Tn[5] - Tn[15])
        for k, want in enumerate([Tn[10] - Tn[4], Tn[11], Tn[13], Tn[12], Tn[14]]):
            C.eq(f'应付汇总 第{k + 1}段 期末合计＝资金状况', yf.cell(secs[k], 6).value, want)
    # 明细: the 期末 line must be the last running balance
    for sheet, col in (('应收明细', 10), ('应付明细', 8), ('资金日记账', 7)):
        ws = src[sheet]
        r_e = find_row(ws, '期末（应该等于最后一行的余额）')
        last = None
        for rr in range(6, r_e):
            v = ws.cell(rr, col).value
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                last = v
        C.eq(f'{sheet}（{ws["B3"].value}）期末＝最后一行余额', ws.cell(r_e, col).value, last)


def report_checks(src, m, C):
    """the 营业利润表 (本月, 本年累计 with the 历史数据 before 开账) and the 资金状况 check off the model's months"""
    import plitems89 as PI
    from report89a import PL_ROW
    from rbase89 import PLS
    C.eq('首页.资金状况核对', src[HOME]['F12'].value, 0)
    pl = src[PLS]
    lsp = {k: m.lsp_raw[i] for i, (k, _l) in enumerate(PI.PL_HIST)}
    ok_k = 0 <= m.sel_k < NM
    want_d, want_e = {}, {}
    for k, _l, t in PI.PL_LINES:
        if t != 'leaf':
            continue
        want_d[k] = m.md[m.sel_k][k] if ok_k else 0
        want_e[k] = (sum(v[k] for kk, v in m.md.items() if v['y'] == m.y and kk <= m.sel_k)
                     + (lsp[k] if m.y == tmodel89.todate(m.open).year else 0))
    for want in (want_d, want_e):
        for g, kids in PI.GROUPS.items():
            want[g] = sum(want[x] for x in kids)
        want['profit'] = want['rev'] - want['cost'] - want['exp']
    for k, _l, _t in PI.PL_LINES:
        C.eq(f'营业利润表.本月.{k}', pl.cell(PL_ROW[k], 4).value, want_d[k])
        C.eq(f'营业利润表.本年.{k}', pl.cell(PL_ROW[k], 5).value, want_e[k])
    # 1～12 月 (F..Q): the months from 开账 up to the selected one, blank otherwise
    for mm in range(1, 13):
        km = m.y * 12 + mm - m.open_mi
        live = 0 <= km < NM and km <= m.sel_k
        vals = {}
        for k, _l, t in PI.PL_LINES:
            if t == 'leaf':
                vals[k] = m.md[km][k] if live else None
        if live:
            for g, kids in PI.GROUPS.items():
                vals[g] = sum(vals[x] for x in kids)
            vals['profit'] = vals['rev'] - vals['cost'] - vals['exp']
        for k, _l, _t in PI.PL_LINES:
            C.eq(f'营业利润表.{mm}月.{k}', pl.cell(PL_ROW[k], 5 + mm).value, vals.get(k) if live else '')
    C.eq('营业利润表.说明表头', pl.cell(4, 18).value, '说明')


def entry_checks(path, src, m, C):
    """the formulas of the entry book (2026-11-23): 销售／购进 金额 where it is still the default formula (worked out here from the
    other cells of the row, not taken from the book), and the 资金台帐 余额 of every row (each account in row order from its 期初;
    blank where the row does not count). Blank and 0 are told apart here (the report reads a blank 金额 as "work it out")."""
    from openpyxl.utils import column_index_from_string as CI
    fwb = load_workbook(path, read_only=True)          # formulas: which 金额 cells still hold the default
    blank = lambda v: v is None or v == ''
    def strict(where, got, want):
        if want == '':
            C.eq(where, 'blank' if blank(got) else got, 'blank')
        else:
            C.eq(where, 'blank' if blank(got) else got, want)
    day = lambda v: tmodel89.serial(v) if (tmodel89.isnum(v) or isinstance(v, tmodel89.dt.datetime)) else 0
    n_default = 0
    for sheet, cm, r1, raws, fld in ((XS, XSc, XS1, m.xs_raw, 'gh'), (GJ, GJc, GJ1, m.gj_raw, 'cost')):
        ci = CI(cm['amt'])
        for r, (fv,) in enumerate(fwb[sheet].iter_rows(min_row=R0, max_row=r1, min_col=ci, max_col=ci, values_only=True), R0):
            if not (isinstance(fv, str) and fv.startswith('=')):
                continue                                # typed over: the report takes it as it is
            n_default += 1
            g = raws[r - R0].get
            q, prod = g('qty'), g('prod')
            if blank(q) or blank(prod):
                want = ''
            elif sheet == XS and tmodel89.tr(g('xtype')) in ('赠送', '样品', '调拨'):
                want = 0
            elif not tmodel89.isnum(q):
                want = ''
            elif tmodel89.isnum(g('price')):
                want = tmodel89.rnd(q * g('price'))
            else:
                p = m.L_sp.idx(tmodel89.tr(prod))
                want = '' if p == 0 else tmodel89.rnd(q * m.price_at(fld, p, day(g('date'))))
            strict(f'录入本.{sheet}!{cm["amt"]}{r} 金额（默认公式）', src[sheet][f'{cm["amt"]}{r}'].value, want)
    C.eq('录入本.金额默认公式的格子数', n_default > (XS1 - R0) and n_default > 0, True)
    fwb.close()
    bal = {}
    for a in m.acc:
        if a['name']:
            bal.setdefault(a['name'], a['open'])
    nm_ = lambda k: m.acc[k - 1]['name']
    for i, z in enumerate(m.zd, 1):
        r = R0 + i - 1
        got = src[ZJ][f'{ZJB["bal"]}{r}'].value
        if not z['ok']:
            strict(f'录入本.{ZJ}!{ZJB["bal"]}{r} 余额', got, '')
            continue
        a = nm_(z['acct'])
        bal[a] = bal.get(a, 0) + z['net']
        if z['cls'] == CT['内部转账']:
            pn = nm_(z['peer'])
            bal[pn] = bal.get(pn, 0) - z['net']
        strict(f'录入本.{ZJ}!{ZJB["bal"]}{r} 余额（{a}）', got, round(bal[a], 2))


def run(recalc, outdir, reuse=False, clean=False):
    os.makedirs(outdir, exist_ok=True)
    pick = os.environ.get('A089_VIEWS')
    total = 0
    for i, view in enumerate(T.VIEWS, 1):
        if pick and str(i) not in pick.split(','):
            continue
        path = os.path.join(outdir, f'_test_view{i}.xlsx')
        t0 = time.time()
        if not reuse:
            info = build89.recalc_merged(path, recalc, fill_for(clean), fill_view_for(view, i))
            print(f'view {i}: recalc {round(time.time() - t0)} s', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  str(info.get('error_summary'))[:600], flush=True)
        src = load_workbook(path, data_only=True)
        m = tmodel89.Model(src, view).run()
        C = tview89.compare(src, m)
        report_checks(src, m, C)
        ties(src, m, C)
        entry_checks(path, src, m, C)
        print(f'view {i} {LABELS[i - 1]}: {C.n - len(C.bad)}/{C.n} ok', flush=True)
        for where, got, want in C.bad[:120]:
            print(f'  ✘ {where}: got {got!r}, want {want!r}')
        if len(C.bad) > 120:
            print(f'  … {len(C.bad) - 120} more')
        total += len(C.bad)
    print('ALL OK' if total == 0 else f'{total} differences')
    return total


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    if '--pair' in sys.argv:
        assert not SMALL, '示范 needs the full capacities (unset A089_SMALL)'
        build89.main(args[1], args[0], fill=fill_for(True), fill_report=fill_view_for(T.VIEWS[2]), merged_path=mp)
    else:
        run(args[0], args[1], reuse='--reuse' in sys.argv, clean='--clean' in sys.argv)
