"""A013 门窗业 test: fills the entry book with the fake data of tdatamc.py, recalculates the merged copy (entry + report, local
references) in LibreOffice for each look of the 首页 (空着＝2026-03; 2025-12 with other 对账单 selections; 2026-02 with 设备按原值、
其他收入算进), and compares every automatic column, tip and running balance of the entry book and every figure of the report book
(底稿, 利润表, 资产负债表, 收支对比, 往来跟进, 两张对账单 line by line, 资金报表, 费用明细, 进货汇总, 销售汇总, 固定资产折旧,
投资汇总, 首页) with the independent model (tmodelmc.Book, tviewmc.View).
usage: testmc.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair]
  --clean  without the deliberately wrong rows;  --reuse  only re-read the books recalculated last time;
  --pair   build the two real books of the clean data (that is 示范/; the 首页 left empty = the last month).
MC_VIEWS=0,2 in the environment runs only those looks."""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
from openpyxl import Workbook, load_workbook
from layoutmc import *
import tdatamc
import tmodelmc as M

TOL = 0.006


class Checker:
    def __init__(self, label):
        self.label = label
        self.n = 0
        self.bad = []

    def eq(self, what, got, exp, tol=TOL):
        self.n += 1
        if not same(got, exp, tol):
            self.bad.append(f'{self.label} | {what}: got {got!r} expected {exp!r}')

    def report(self, limit=None):
        limit = limit or int(os.environ.get('SHOW', 60))
        print(f'{self.label}: {self.n - len(self.bad)} / {self.n} ok', flush=True)
        for b in self.bad[:limit]:
            print('  ✗', b)
        if len(self.bad) > limit:
            print(f'  … {len(self.bad) - limit} more')
        return len(self.bad)


def norm(v):
    if isinstance(v, dt.datetime):
        return float(M.ser(v.date()) + (v.hour * 3600 + v.minute * 60 + v.second) / 86400)
    if isinstance(v, dt.date):
        return float(M.ser(v))
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v)
    if v is None:
        return ''
    return str(v)


def same(got, exp, tol=TOL):
    g, e = norm(got), norm(exp)
    if isinstance(e, float) and isinstance(g, float):
        return abs(g - e) <= tol * max(1.0, abs(e) / 1e6)
    return g == e


# ===================================================================================== entry book
def cell(ws, col_, row):
    v = ws[f'{col_}{row}'].value
    return '' if v is None else v


def check_entry(ck, wb, b, clean):
    d = b.d
    # 基础资料: accounts, categories, persons, projects, helpers
    ws = wb[JC]
    for a in b.acc:
        r = ACC0 + a['j'] - 1
        ck.eq(f'{JC}!{ACCc["bal"]}{r} 当前余额', cell(ws, ACCc['bal'], r), a['bal'])
        ck.eq(f'{JC}!{ACCc["tip"]}{r} 提示', cell(ws, ACCc['tip'], r), a.get('tip', ''))
        for k in ('type_i', 'first', 'open_u'):
            ck.eq(f'{JC}!{ACC_H[k]}{r} {k}', cell(ws, ACC_H[k], r), a[k])
    r = ACC0 + len(b.acc)
    ck.eq(f'{JC}!{ACCc["bal"]}{r} (空行)', cell(ws, ACCc['bal'], r), '')
    for c in b.cat:
        r = CAT0 + c['j'] - 1
        ck.eq(f'{JC}!{CATc["tip"]}{r} 类别提示', cell(ws, CATc['tip'], r), c.get('tip', '') or '')
        for k in ('type_i', 'item_i', 'db_i', 'first'):
            ck.eq(f'{JC}!{CAT_H[k]}{r} {k}', cell(ws, CAT_H[k], r), c[k])
    for j, p in enumerate(b.persons, 1):
        ck.eq(f'{JC}!{RYc["tip"]}{RY0 + j - 1} 人员提示', cell(ws, RYc['tip'], RY0 + j - 1), p.get('tip', ''))
    for p in b.proj:
        r = XM0 + p['j'] - 1
        ck.eq(f'{JC}!{XMc["tip"]}{r} 项目提示', cell(ws, XMc['tip'], r), p.get('tip', ''))
        ck.eq(f'{JC}!{XM_H["first"]}{r} first', cell(ws, XM_H['first'], r), p['first'])
    hv = {'开账日': b.open, '截止': b.asof, '默认折旧月数': b.dep_m, '默认残值率': b.dep_r, '期初库存': b.stock0, '跟进天数': b.follow,
          '设备按原值': b.fa_cost, '其他收入算进': b.oi_in, '开账月序': b.open_mi, '最后日期': b.last_date or 0, '最后年月': b.last_ym,
          '开账倒算': b.plug, '开账资产': b.open_assets, '开账负债': b.open_liab, '开账实收资本': b.open_cap, '未指定往来期初': b.o_u0,
          '未指定借款期初': b.l_u0}
    for n_, row in HROW.items():
        ck.eq(f'{JC}!{HC}{row} {n_}', cell(ws, HC, row), hv[n_])
    # 往来单位
    ws = wb[WL]
    for p in b.wl:
        r = R0 + p['i'] - 1
        ck.eq(f'{WL}!{WLc["tip"]}{r} 提示', cell(ws, WLc['tip'], r), p.get('tip', ''))
        for k in ('h', 'o', 'ln', 'status', 'type_i', 'first', 'h0', 'o0', 'l0', 'spos', 'ppos', 'spool', 'ppool', 'act', 'old', 'lk'):
            exp = p[k]
            if k == 'old':
                exp = p['old'] if p['old'] else 0
            ck.eq(f'{WL}!{WLc[k]}{r} {k}', cell(ws, WLc[k], r), exp)
    r = R0 + len(b.wl)
    for k in ('h', 'o', 'ln', 'status', 'tip'):
        ck.eq(f'{WL}!{WLc[k]}{r} (空行) {k}', cell(ws, WLc[k], r), '')
    names = [p['name'] for p in b.wl if p['first']] + [q['name'] for q in b.inv if q['first']]
    for k in range(len(names) + 1):
        ck.eq(f'{WL}!{WLc["all"]}{R0 + k} 清单', cell(ws, WLc['all'], R0 + k), names[k] if k < len(names) else '')
    # 投资登记
    ws = wb[TZ]
    for q in b.inv:
        r = INV0 + q['j'] - 1
        ck.eq(f'{TZ}!{INVc["tip"]}{r} 出资人提示', cell(ws, INVc['tip'], r), q.get('tip', ''))
        for k in ('doc', 'paid', 'zin', 'zout', 'cap', 'ratio'):
            ck.eq(f'{TZ}!{INVc[k]}{r} {k}', cell(ws, INVc[k], r), q[k])
        ck.eq(f'{TZ}!{INV_X["lk"]}{r} lk', cell(ws, INV_X['lk'], r), q['lk'])
    for n, x in enumerate(b.tz):
        r = TZ0 + n
        ck.eq(f'{TZ}!{TZc["tip"]}{r} 提示', cell(ws, TZc['tip'], r), x.get('tip', ''))
        for k in ('ok', 'inv_i', 'way_i', 'paid_u', 'doc_u', 'gd_i'):
            ck.eq(f'{TZ}!{TZc[k]}{r} {k}', cell(ws, TZc[k], r), x[k])
        ck.eq(f'{TZ}!{TZc["date_u"]}{r} date_u', cell(ws, TZc['date_u'], r), x['date_u'] or 0)
    r = TZ0 + len(b.tz)
    ck.eq(f'{TZ}!{TZc["tip"]}{r} (空行)', cell(ws, TZc['tip'], r), '')
    # 销售登记 / 进货登记
    for sheet, C, rows, keys in ((XS, XSc, b.xs, ['pname', 'paid', 'left', 'state', 'ok', 'cus_i', 'proj_i', 'amt_u', 'pos', 'neg', 'key',
                                                    'ear', 'ym', 'skey', 'proj']),
                                 (JH, JHc, b.jh, ['paid', 'left', 'state', 'ok', 'sup_i', 'amt_u', 'pos', 'key', 'ear', 'ym', 'skey'])):
        ws = wb[sheet]
        for x in rows:
            r = R0 + x['i'] - 1
            ck.eq(f'{sheet}!{C["tip"]}{r} 提示', cell(ws, C['tip'], r), x.get('tip', ''))
            for k in keys:
                exp = {'cus_i': x['pi'], 'sup_i': x['pi'], 'proj': x.get('proj_v')}.get(k, x.get(k))
                ck.eq(f'{sheet}!{C[k]}{r} {k}', cell(ws, C[k], r), exp)
            ck.eq(f'{sheet}!{C["date_u"]}{r} date_u', cell(ws, C['date_u'], r), x['date_u'] or 0)
        r = R0 + len(rows)
        for k in ('paid', 'left', 'state', 'tip') + (('proj', 'pname') if sheet == XS else ()):
            ck.eq(f'{sheet}!{C[k]}{r} (空行) {k}', cell(ws, C[k], r), '')
    # 资金台帐
    ws = wb[ZJ]
    keys = ['bal', 'ok', 'ym', 'acct_i', 'party_i', 'inv_i', 'ptype', 'cat_i', 'ct', 'pli', 'dbk', 'peer_i', 'asset_i', 'proj_i', 'way_i', 'net',
            'cls', 'peer_t', 'pid', 'hf', 'of', 'lf', 'cap', 'af', 'rev', 'revg', 'refd', 'buy', 'plv', 'cmp', 'pend', 'crc', 'sts', 'skey']
    for x in b.zj:
        r = R0 + x['i'] - 1
        ck.eq(f'{ZJ}!{ZJc["tip"]}{r} 提示', cell(ws, ZJc['tip'], r), x.get('tip', ''))
        ck.eq(f'{ZJ}!{ZJc["cat"]}{r} 类别', cell(ws, ZJc['cat'], r), x['cat_v'])
        for k in keys:
            ck.eq(f'{ZJ}!{ZJc[k]}{r} {k}', cell(ws, ZJc[k], r), x[k])
        ck.eq(f'{ZJ}!{ZJc["date_u"]}{r} date_u', cell(ws, ZJc['date_u'], r), x['date_u'] or 0)
    r = R0 + len(b.zj)
    for k in ('bal', 'cat', 'tip'):
        ck.eq(f'{ZJ}!{ZJc[k]}{r} (空行) {k}', cell(ws, ZJc[k], r), '')
    # 固定资产
    ws = wb[GZ]
    keys = ['md', 'acc', 'nbv', 'paid', 'owe', 'state', 'ok', 'first', 'key', 'src_i', 'cost_u', 'base', 'D', 'L', 's0', 'pu', 'R', 'last', 'adj',
            'dm', 'accd', 'gain', 'cnew', 'due0', 'lk']
    for a in b.gd:
        r = R0 + a['i'] - 1
        ck.eq(f'{GZ}!{GDc["tip"]}{r} 提示', cell(ws, GDc['tip'], r), a.get('tip', ''))
        for k in keys:
            ck.eq(f'{GZ}!{GDc[k]}{r} {k}', cell(ws, GDc[k], r), a[k])
        for k, mk in (('src', 'src_v'), ('rate', 'rate_v'), ('months', 'months_v'), ('pre', 'pre_v')):
            ck.eq(f'{GZ}!{GDc[k]}{r} {k}（淡绿）', cell(ws, GDc[k], r), a[mk])
        for k in ('date_u', 'dd_u', 'rd'):
            ck.eq(f'{GZ}!{GDc[k]}{r} {k}', cell(ws, GDc[k], r), a[k] or 0)
    r = R0 + len(b.gd)
    for k in ('md', 'acc', 'state', 'tip', 'src', 'rate', 'months', 'pre'):
        ck.eq(f'{GZ}!{GDc[k]}{r} (空行) {k}', cell(ws, GDc[k], r), '')
    # 月末库存
    ws = wb[KC]
    for n, x in enumerate(b.kc):
        r = R0 + n
        ck.eq(f'{KC}!{KCc["tip"]}{r} 提示', cell(ws, KCc['tip'], r), x.get('tip', ''))
        for k in ('m_u', 'buy', 'cost', 'ok', 'ym', 'key', 'prev'):
            ck.eq(f'{KC}!{KCc[k]}{r} {k}', cell(ws, KCc[k], r), x[k])
    # 期初余额
    ws = wb[QC]
    for n, x in enumerate(b.qc):
        r = R0 + n
        ck.eq(f'{QC}!{QCc["tip"]}{r} 提示', cell(ws, QCc['tip'], r), x.get('tip', ''))
        for k in ('ok', 'item_i', 'party_i', 'amt_u', 'o', 'l'):
            ck.eq(f'{QC}!{QCc[k]}{r} {k}', cell(ws, QCc[k], r), x[k])


# ===================================================================================== running
def recalc_view(outdir, recalc, d, view, idx, reuse):
    import buildmc
    path = os.path.join(outdir, f'_test_view{idx}.xlsx')
    if not (reuse and os.path.exists(path)):
        t0 = time.time()
        info = buildmc.main(outdir, recalc, fill=lambda wb: tdatamc.fill(wb, d), fill_report=lambda wb: tdatamc.fill_report_view(wb, view),
                            merged_path=path, merged_only=True)
        print(f'view {idx} recalc', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, round(time.time() - t0), 's',
              flush=True)
        if info.get('error_summary'):
            for k, v in info['error_summary'].items():
                print('   ', k, v.get('count'), v.get('locations', [])[:20])
    else:
        import reportmc
        wb_ = Workbook()
        wb_.remove(wb_.active)
        reportmc.build_report(wb_, ext=False)       # only for the cell positions (ROWS)
    return load_workbook(path, data_only=True)


def main():
    args = sys.argv[1:]
    clean = '--clean' in args
    reuse = '--reuse' in args
    pair = '--pair' in args
    recalc, outdir = [a for a in args if not a.startswith('--')][:2]
    os.makedirs(outdir, exist_ok=True)
    views = os.environ.get('MC_VIEWS')
    todo = [int(x) for x in views.split(',')] if views else list(range(len(tdatamc.VIEWS)))
    total_bad = total_n = 0
    if not pair or os.environ.get('MC_TEST_TOO'):
        for idx in todo:
            view = tdatamc.VIEWS[idx]
            d = tdatamc.with_settings(tdatamc.data(clean), view)
            wb = recalc_view(outdir, recalc, d, view, idx, reuse)
            book = M.Book(d)
            ck = Checker(f'view {idx} {view["name"]} 录入本')
            check_entry(ck, wb, book, clean)
            total_bad += ck.report()
            total_n += ck.n
            import tviewmc as V
            ck2 = Checker(f'view {idx} {view["name"]} 报表本')
            V.check_report(ck2, wb, book, view)
            total_bad += ck2.report()
            total_n += ck2.n
        print(f'TOTAL {total_n - total_bad} / {total_n} ok', flush=True)
    if pair:
        import buildmc
        d = tdatamc.data(True)
        demo = os.path.join(outdir, 'pair')
        info = buildmc.main(demo, recalc, fill=lambda wb: tdatamc.fill(wb, d), fill_report=tdatamc.fill_report_demo,
                            merged_path=os.path.join(outdir, '_demo_merged.xlsx'))
        print('demo pair:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas', 'sizes', 'time_texts', 'cached_errors')})
    return total_bad


if __name__ == '__main__':
    sys.exit(1 if main() else 0)
