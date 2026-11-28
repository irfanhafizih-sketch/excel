"""A093 假资料测试：把 tdata93 的假账填进合并验算档，LibreOffice 算一次，录入本每个自动栏、提示，报表本列表、首页、供应商汇总、
供应商明细、月度汇总每一格，跟 tmodel93 独立算的逐格比。看三次（首页、汇总、明细、月度的黄格选得不一样）。
usage: test93.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair [--merged <合并验算档>]]
  --clean：不放填错的行；--reuse：只重看上次算好的档；--pair：用 build93.main 产生示范两本（不放填错的）到 <输出资料夹>。
  A093_VIEWS=1,3 只算其中几次；A093_SMALL=1 是小容量（开发用）。"""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout93 import *
import tdata93 as T
from tmodel93 import Model, numv
import build93
import rbase93 as RB
from report93 import LBc, HZc, HZ_SEL, YDc, YD_SEL, MXc, MX_SEL

D = dt.date
VIEWS = [dict(name='V1', home=(None, None), hz=(None, None, None, None), mx=(None, None, None), yd=(None, None)),
         dict(name='V2', home=(D(2025, 12, 1), D(2026, 2, 15)), hz=(D(2026, 1, 1), D(2026, 1, 31), '朗驰-支出', '全部供应商'),
              mx=('乙纺织', D(2025, 11, 15), D(2026, 1, 20)), yd=(2025, '制造费用')),
         dict(name='V3', home=(D(2026, 2, 1), None), hz=(D(2026, 3, 1), None, None, None), mx=('不存在的供应商', None, None),
              yd=(2027, None))]


def dtm(d):
    return dt.datetime(d.year, d.month, d.day) if d else None


def fill_report(v):
    def f(wb):
        h = wb[RB.HOME]
        h['B4'], h['E4'] = dtm(v['home'][0]), dtm(v['home'][1])
        z = wb[RB.HZ]
        a, b, item, al = v['hz']
        z[HZ_SEL['a']], z[HZ_SEL['b']], z[HZ_SEL['item']], z[HZ_SEL['all']] = dtm(a), dtm(b), item, al
        x = wb[RB.MX]
        s, a, b = v['mx']
        x[MX_SEL['sup']], x[MX_SEL['a']], x[MX_SEL['b']] = s, dtm(a), dtm(b)
        y = wb[RB.YD]
        y[YD_SEL['year']], y[YD_SEL['item']] = v['yd']
    return f


def val(ws, ref):
    v = ws[ref].value
    if isinstance(v, dt.datetime):
        return numv(v)
    if isinstance(v, bool):
        return int(v)
    return '' if v is None else v


def same(a, b, tol=0.005):
    if isinstance(b, (int, float)) and not isinstance(b, bool):
        return isinstance(a, (int, float)) and abs(a - b) < tol
    return (a if a is not None else '') == (b if b is not None else '')


class Checker:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, label, got, want, tol=0.005):
        self.n += 1
        if not same(got, want, tol):
            self.bad.append((label, got, want))


def entry_checks(wb, M, C):
    ws = wb[GY]
    for s in M.gy[:max(len([x for x in M.gy if any(x.get(k) for k in GY_INPUT)]) + 2, 3)]:
        r = R0 + s['i'] - 1
        g = lambda k: val(ws, f'{GYc[k]}{r}')
        C.eq(f'供应商{r} 提示', g('tip'), s['tip'])
        C.eq(f'供应商{r} 有效', g('ok'), s['ok'])
        C.eq(f'供应商{r} 第一个', g('first'), s['first'])
        C.eq(f'供应商{r} 税点', g('taxv'), s['taxv'], 1e-9)
        C.eq(f'供应商{r} 名称(用)', g('key'), s['key'])
        C.eq(f'供应商{r} 序号', g('seq'), s['i'] if s['key'] else '')
    ws = wb[JH]
    for l in M.jh + [dict(i=len(M.jh) + 1, blank=True), dict(i=len(M.jh) + 2, blank=True)]:
        r = R0 + l['i'] - 1
        g = lambda k: val(ws, f'{JHc[k]}{r}')
        if l.get('blank'):
            for k in ('tip', 'sqty', 'amt'):
                C.eq(f'进货{r} 空行 {k}', g(k), '')
            for k in ('du', 's', 'ok', 'key', 'mk', 'err'):
                C.eq(f'进货{r} 空行 {k}', g(k), 0)
            continue
        C.eq(f'进货{r} 提示', g('tip'), l['tip'])
        for k in ('du', 's', 'ok', 'err', 'mk'):
            C.eq(f'进货{r} {k}', g(k), l[k], 0.5)
        C.eq(f'进货{r} 键', g('key'), l['key'], 0.5)
        C.eq(f'进货{r} 结算数量', g('sqty'), l['sqty_d'], 1e-9)
        C.eq(f'进货{r} 金额', g('amt'), l['amt_d'], 1e-9)
    ws = wb[JC]
    hc = {'最后记录日': M.last, '最早记录日': M.first, '进货笔数': M.n_ok, '进货红字': M.n_red, '进货注意': M.n_warn,
          '供应商红字': M.gy_red, '供应商家数': M.gy_n, '项目个数': len(M.items)}
    for i, k in enumerate(HC_ITEMS):
        C.eq(f'基础资料 {k}', val(ws, f'{HC}{5 + i}'), hc[k])


def report_checks(wb, M, R, C, v):
    nm = v['name']
    lb = wb[RB.LB]
    for row in R['lb']:
        rr = RB.L0 + row['i'] - 1
        for k in ('name', 'item', 'tax', 'way', 'payee', 'acct', 'bank', 'any', 'nh', 'ph', 'gh', 'mh', 'th', 'nz', 'pz', 'gz', 'mz', 'tz',
                  'dmin', 'dmax', 'sz', 'cz', 'ny', 'sy', 'cy', 'has', 'ch', 'lname'):
            C.eq(f'{nm} 列表{rr} {k}', val(lb, f'{LBc[k]}{rr}'), row[k], 1e-6 if k == 'tax' else 0.005)
    h = wb[RB.HOME]
    for k, r_ in RB.ROWS['home'].items() if RB.ROWS else ():
        pass
    home_rows = dict(n=7, cnt=8, pos=9, neg=10, net=11, tax=12, gross=13, chk=14)
    for k, rr in home_rows.items():
        C.eq(f'{nm} 首页 D{rr} {k}', val(h, f'D{rr}'), R['home'][k])
    for k, rr in dict(cnt=7, red=8, warn=9, gy=10, gyred=11, dmin=12, dmax=13).items():
        C.eq(f'{nm} 首页 H{rr} {k}', val(h, f'H{rr}'), R['chk'][k])
    C.eq(f'{nm} 首页 F4', val(h, 'F4'), R['home_text'])
    cols = dict(n='B', cnt='C', pos='D', neg='E', net='F', tax='G', gross='H')
    for k, cl in cols.items():
        C.eq(f'{nm} 首页 {cl}17 合计', val(h, f'{cl}17'), R['home'][k])
        C.eq(f'{nm} 首页 {cl}18 其他', val(h, f'{cl}18'), R['xm_oth'][k])
    for j in range(N_XM):
        rr = RB.XM_R0 + j
        if j < len(R['xm']):
            e = R['xm'][j]
            C.eq(f'{nm} 首页 A{rr}', val(h, f'A{rr}'), e['item'])
            for k, cl in cols.items():
                C.eq(f'{nm} 首页 {cl}{rr} {e["item"]}', val(h, f'{cl}{rr}'), e[k])
        elif j < len(R['xm']) + 2:
            for cl in 'ABCDEFGH':
                C.eq(f'{nm} 首页 {cl}{rr} 空', val(h, f'{cl}{rr}'), '')
    z = wb[RB.HZ]
    C.eq(f'{nm} 汇总 M3', val(z, 'M3'), R['hz_text'])
    C.eq(f'{nm} 汇总 C5', val(z, 'C5'), f'合计（{len(R["hz"])} 家）')
    for k, src in dict(n='nz', pos='pz', neg='gz', net='mz', tax='tz').items():
        C.eq(f'{nm} 汇总 {HZc[k]}5', val(z, f'{HZc[k]}5'), sum(r[src] for r in R['hz']))
    C.eq(f'{nm} 汇总 J5', val(z, 'J5'), sum(r['mz'] + r['tz'] for r in R['hz']))
    srcs = dict(item='item', name='name', n='nz', pos='pz', neg='gz', net='mz', rate='tax', tax='tz', way='way', payee='payee',
                acct='acct', bank='bank')
    for k_ in range(1, N_GY + 1):
        rr = RB.H0 + k_ - 1
        if k_ <= len(R['hz']):
            row = R['hz'][k_ - 1]
            C.eq(f'{nm} 汇总{rr} 序号', val(z, f'A{rr}'), k_)
            for k, sk in srcs.items():
                C.eq(f'{nm} 汇总{rr} {k}', val(z, f'{HZc[k]}{rr}'), row[sk], 1e-6 if k == 'rate' else 0.005)
            C.eq(f'{nm} 汇总{rr} 含税', val(z, f'{HZc["gross"]}{rr}'), row['mz'] + row['tz'])
            for k in ('dmin', 'dmax'):
                C.eq(f'{nm} 汇总{rr} {k}', val(z, f'{HZc[k]}{rr}'), row[k] if row[k] else '')
        elif k_ <= len(R['hz']) + 2:
            for cl in 'ABCDEFGHIJKLMNOP':
                C.eq(f'{nm} 汇总{rr}{cl} 空', val(z, f'{cl}{rr}'), '')
    y = wb[RB.YD]
    C.eq(f'{nm} 月度 I3', val(y, 'I3'), R['yd_text'])
    for m in range(1, 13):
        C.eq(f'{nm} 月度 合计 {m}月', val(y, f'{chr(67 + m)}5'), sum(r['months'][m - 1] for r in R['yd']))
    for k_ in range(1, N_GY + 1):
        rr = RB.H0 + k_ - 1
        if k_ <= len(R['yd']):
            row = R['yd'][k_ - 1]
            C.eq(f'{nm} 月度{rr} 名称', val(y, f'C{rr}'), row['name'])
            C.eq(f'{nm} 月度{rr} 项目', val(y, f'B{rr}'), row['item'])
            for m in range(1, 13):
                C.eq(f'{nm} 月度{rr} {m}月', val(y, f'{chr(67 + m)}{rr}'), row['months'][m - 1])
            C.eq(f'{nm} 月度{rr} 全年', val(y, f'P{rr}'), sum(row['months']))
            C.eq(f'{nm} 月度{rr} 笔数', val(y, f'Q{rr}'), row['ny'])
        elif k_ <= len(R['yd']) + 2:
            for cl in 'ABCDEFGHIJKLMNOPQ':
                C.eq(f'{nm} 月度{rr}{cl} 空', val(y, f'{cl}{rr}'), '')
    x = wb[RB.MX]
    row = R['mx_row']
    t = R['mx_tot']
    C.eq(f'{nm} 明细 J3', val(x, 'J3'), R['mx_hint'])
    C.eq(f'{nm} 明细 T2', val(x, 'T2'), R['mx_last'])
    if row:
        rate = row['tax']
        hdr = dict(B4=row['name'], G4=row['item'], J4=row['way'], M4=(f'{round(rate * 100, 4):g}%' if rate > 0 else '（不加税）'),
                   B5=row['payee'], G5=row['acct'], J5=row['bank'],
                   B6=f'{dt.date.fromordinal(dt.date(1899, 12, 30).toordinal() + R["mx_ab"][0]).isoformat()} 至 '
                      f'{dt.date.fromordinal(dt.date(1899, 12, 30).toordinal() + R["mx_ab"][1]).isoformat()}')
    else:
        hdr = dict(B4='', G4='', J4='', M4='', B5='', G5='', J5='', B6='')
    for ref, w in hdr.items():
        C.eq(f'{nm} 明细 {ref}', val(x, ref), w)
    keys = ['seq', 'date', 'doc', 'style', 'name', 'color', 'pcs', 'qty', 'sqty', 'unit', 'price', 'amt', 'note']
    for kk, (seg, cells) in enumerate(R['mx_body'], 1):
        rr = RB.MX0 + kk - 1
        C.eq(f'{nm} 明细{rr} 段', val(x, f'{MXc["seg"]}{rr}'), seg)
        if seg == 0 and kk > R['mx_tot']['nl'] + 12:
            continue
        for k in keys:
            C.eq(f'{nm} 明细{rr} {k}', val(x, f'{MXc[k]}{rr}'), cells[k], 1e-6)


def run(recalc, outdir, clean=False, reuse=False):
    d = T.make(clean)
    M = Model(d)
    os.makedirs(outdir, exist_ok=True)
    pick = os.environ.get('A093_VIEWS')
    views = [v for i, v in enumerate(VIEWS, 1) if not pick or str(i) in pick.split(',')]
    total, bad = 0, []
    for v in views:
        path = os.path.join(outdir, f'test_{v["name"]}{"_clean" if clean else ""}.xlsx')
        t0 = time.time()
        if not reuse:
            info = build93.recalc_merged(path, recalc, lambda wb: T.fill(wb, d), fill_report(v))
            print(v['name'], 'recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '', flush=True)
        wb = load_workbook(path, data_only=True)
        C = Checker()
        if v is views[0]:
            entry_checks(wb, M, C)
        R = M.view(v)
        report_checks(wb, M, R, C, v)
        print(v['name'], 'checks', C.n, 'bad', len(C.bad), flush=True)
        for b in C.bad[:40]:
            print('   ', b)
        total += C.n
        bad += C.bad
    print('TOTAL', total, 'checks,', len(bad), 'bad')
    return not bad


def pair(outdir, recalc, merged=None):
    d = T.make(clean=True)

    def fe(wb):
        T.fill(wb, d)
        wb[JC]['B5'] = '示范服饰有限公司（假资料）'
        wb[JC]['B6'] = '王会计'

    def fr(wb):
        wb[RB.HOME]['B4'] = dt.datetime(2026, 3, 1)
        wb[RB.HOME]['E4'] = dt.datetime(2026, 3, 31)
        wb[RB.MX][MX_SEL['sup']] = '乙纺织'
        wb[RB.MX][MX_SEL['a']] = dt.datetime(2025, 12, 1)
    return build93.main(outdir, recalc, fill=fe, fill_report=fr, merged_path=merged)


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    if '--pair' in sys.argv:
        mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
        if mp in args:
            args.remove(mp)
        pair(args[1], args[0], mp)
    else:
        ok = run(args[0], args[1], clean='--clean' in sys.argv, reuse='--reuse' in sys.argv)
        sys.exit(0 if ok else 1)
