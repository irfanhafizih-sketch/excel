"""泓溢鞋业 test: fills the entry book with the fake data of tdatahy.py, recalculates the merged copy in LibreOffice for each view
(首页 2025-12; 2026-03 with other selections; 首页空着 with 退税实收／营业外收入／按数量), and compares every automatic column of the
entry book and every number of the report book with the independent model (tmodelhy.Book, tviewhy.View).
usage: testhy.py <recalc.py> <输出资料夹> [--clean] [--reuse] [--pair]
  --clean  without the deliberately wrong rows;  --reuse  only re-read the books recalculated last time;
  --pair   also build the two real books of the clean data (that is 示范/; the 首页 is left empty = the last month)."""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
from openpyxl import load_workbook
from layouthy import *
import tdatahy
import tmodelhy as M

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

    def report(self, limit=60):
        print(f'{self.label}: {self.n - len(self.bad)} / {self.n} ok')
        for b in self.bad[:limit]:
            print('  ✗', b)
        return len(self.bad)


def norm(v):
    if isinstance(v, dt.datetime):
        return float(M.serial(v.date()) + (v.hour * 3600 + v.minute * 60 + v.second) / 86400)
    if isinstance(v, dt.date):
        return float(M.serial(v))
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
    if isinstance(e, float) and g == '' and abs(e) < tol:
        return False
    return g == e


# ===================================================================================== entry book
ENTRY_COLS = {
    'ck': ['cdate', 'cno', 'sdate', 'sno', 'amt', 'sup', 'cus', 'post', 'rate', 'aamt', 'bamt', 'trate', 'batch', 'due', 'rebate', 'vno',
           'ok', 'pst', 'dok', 'dp', 'did', 'dline', 'gs', 'cg', 'gid', 'bcode', 'bkey', 'bseq', 'adv', 'dqty', 'dusd', 'dcost', 'dreb',
           'drev', 'dw', 'gcost', 'gnz', 'gkey', 'gseq', 'ngrp', 'dseq', 'v1', 'v2', 'v3', 'v4', 'v5', 'v6', 'nl', 'vn', 'vkey', 'lno',
           'diff', 'reb_u', 'acny', 'iqty_u', 'xinv', 'xsum', 'xrec'],
    'zj': ['bal', 'rate', 'cat', 'am', 'cny', 'vno', 'ok', 'kind', 'ctype', 's2', 'a2', 'v1', 'v2', 'v3', 'v4', 'acr', 'aym', 'alloc',
           'rem', 'rusd', 'rspec', 'frt', 'fmode', 'frate', 'bkey', 'pay', 'vn', 'avn', 'nl', 'oa', 'ob', 'a1v', 'a2v', 'as1', 'as2'],
    'fp': ['date', 'acct', 'party', 'ok', 'zrow', 'did', 'usd', 'cny'],
    'kk': ['cus', 'rate', 'batch', 'vno', 'ok', 'did', 'v1', 'v2', 'v3', 'v4', 'bkey', 'vn', 'nl', 's1', 's3', 'mode_i', 'rr', 'v5', 'v6'],
    'fj': ['to', 'ok', 'bkey', 'gb', 'date_e', 'amt_u'],
    'dd': ['price', 'amt', 'vno', 'ok', 'mode', 'base', 'rate', 'v1', 'vn', 'did'],
    'gz': ['base', 'gross', 'net', 'vno', 'ok', 'mfirst', 'v1', 'v2', 'v3', 'vn'],
    'sg': ['vno', 'ok', 'vn', 'pl', 'lk', 'nl'],
    'qc': ['ok', 'net'],
}
ALIAS = {('fp', 'cat'): 'cat_v'}


def check_entry(ck, wb, book, clean):
    for key, sheet, cmap in tdatahy.SHEET_ROWS:
        ws = wb[sheet]
        rows = getattr(book, key) if key in ENTRY_COLS else None
        data_rows = book.d.get(key, [])
        for n, t in enumerate(data_rows):
            r = R0 + n
            exp_tip = t.get('tip_clean', t.get('tip', '')) if clean else t.get('tip', '')
            ck.eq(f'{sheet}!{cmap["tip"]}{r} 提示', ws[f'{cmap["tip"]}{r}'].value or '', exp_tip or '')
            if rows is None:
                continue
            mr = rows[n]
            for k in ENTRY_COLS[key]:
                if k not in cmap:
                    continue
                exp = mr.get(ALIAS.get((key, k), k), '')
                got = ws[f'{cmap[k]}{r}'].value
                if k in ('cat',) and key == 'fp':
                    continue
                if isinstance(exp, str) and got is None:
                    got = ''
                ck.eq(f'{sheet}!{cmap[k]}{r} {k}', got, exp)
        # the next empty row stays empty in the visible automatic columns
        if rows is not None:
            r = R0 + len(data_rows)
            for k in ENTRY_COLS[key]:
                if k in cmap and k in ('cdate', 'cno', 'sdate', 'sno', 'amt', 'sup', 'cus', 'post', 'rate', 'aamt', 'acny', 'bamt', 'trate', 'batch',
                                       'due', 'rebate', 'vno', 'bal', 'cat', 'am', 'cny', 'to', 'price', 'base', 'gross', 'net', 'date',
                                       'acct', 'party'):
                    ck.eq(f'{sheet}!{cmap[k]}{r} (空行) {k}', ws[f'{cmap[k]}{r}'].value or '', '')
    # 往来单位 current 应付 / 代垫运费 (到截止日), 资金账户 当前余额
    ws = wb[WL]
    for p in book.parties:
        r = R0 + p.i - 1
        exp_ap, exp_adv = cur_ap(book, p), cur_adv(book, p)
        ck.eq(f'{WL}!{WLc["ap"]}{r} 当前应付', ws[f'{WLc["ap"]}{r}'].value if ws[f'{WLc["ap"]}{r}'].value is not None else '', exp_ap)
        ck.eq(f'{WL}!{WLc["adv"]}{r} 代垫结欠', ws[f'{WLc["adv"]}{r}'].value if ws[f'{WLc["adv"]}{r}'].value is not None else '', exp_adv)
    ws = wb[JC]
    for a in book.acc:
        r = ACC0 + a['j'] - 1
        exp = '' if not a['name'] else M.xr(a['open'] + sum(x['oa'] for x in book.zj if x['acct_i'] == a['j'] and x['date_u'] <= book.asof)
                                            + sum(x['ob'] for x in book.zj if x['peer_i'] == a['j'] and x['date_u'] <= book.asof))
        got = ws[f'{ACCc["bal"]}{r}'].value
        ck.eq(f'{JC}!{ACCc["bal"]}{r} 当前余额', got if got is not None else '', exp)
    # 基础资料 账户、收支类别, 月度汇率, 科目表: the 提示 column
    for a in book.acc:
        r = ACC0 + a['j'] - 1
        exp = '（私户：余额正数算其他应收款、负数算其他应付款，不算公司的货币资金）' if a['type_i'] == 2 else ''
        ck.eq(f'{JC}!{ACCc["tip"]}{r} 账户提示', ws[f'{ACCc["tip"]}{r}'].value or '', exp)
    for c in book.cat:
        r = CAT0 + c['i'] - 1
        ck.eq(f'{JC}!{CATc["tip"]}{r} 类别提示', ws[f'{CATc["tip"]}{r}'].value or '', '')
    hl = wb[HL]
    for k, x in enumerate(book.hl):
        r = HL0 + k
        typed = book.d['rates'].get(x['ym'], (None, None, None))
        if typed[2] and '待确认' in typed[2]:
            exp = '注意：汇率待确认（备注写了待确认）'
        elif x['ym'] <= book.last_ym and not M.isnum(typed[0]):
            exp = '注意：这个月的记账汇率还没填（没填的按上个月的算）'
        else:
            exp = ''
        ck.eq(f'{HL}!{HLc["tip"]}{r} 汇率提示', hl[f'{HLc["tip"]}{r}'].value or '', exp)
        ck.eq(f'{HL}!{HLc["rate_u"]}{r} 记账汇率（用）', hl[f'{HLc["rate_u"]}{r}'].value, x['rate_u'])
        ck.eq(f'{HL}!{HLc["eom_u"]}{r} 月末汇率（用）', hl[f'{HLc["eom_u"]}{r}'].value, x['eom_u'])
    km = wb[KM]
    for x in book.km:
        r = KM0 + x['i'] - 1
        ck.eq(f'{KM}!{KMc["tip"]}{r} 科目提示', km[f'{KMc["tip"]}{r}'].value or '',
              '（系统：自动凭证要用这一行，代码不要改、不要删）' if x['key'] else '')
    for n_, row in HROW.items():
        if n_ in ('最后日期', '最后年月', '开账汇率'):
            got = ws[f'{HC}{row}'].value
            exp = {'最后日期': book.last_date, '最后年月': book.last_ym, '开账汇率': book.open_rate}[n_]
            ck.eq(f'{JC}!{HC}{row} {n_}', got, exp)


def cur_ap(book, p):
    if not p['name'] or not book.is_sup(p.i):
        return ''
    t = book.asof
    v = (p['open_ap'] + sum(x['bamt_u'] for x in book.ck if x['sup_i'] == p.i and x['pst'] and x['post_u'] <= t)
         - sum(x['v3'] for x in book.kk if x['sup_i'] == p.i and x['mode_i'] == 1 and x['date_u'] <= t)
         - sum(x['pay'] for x in book.zj if x['party_i'] == p.i and x['date_u'] <= t))
    return M.xr(v)


def cur_adv(book, p):
    if not p['name'] or not book.is_sup(p.i):
        return ''
    t = book.asof
    v = (p['open_adv'] + sum(x['amt_u'] for x in book.dd if x['sup_i'] == p.i and x['ok'] and x['date_u'] <= t)
         + sum(x['v2'] for x in book.zj if x['party_i'] == p.i and x['ctype'] == CT['收回代垫运费'] and x['kind'] == 2 and x['date_u'] <= t))
    return M.xr(v)


# ===================================================================================== running
def recalc_view(outdir, recalc, d, view, idx, reuse):
    import buildhy
    path = os.path.join(outdir, f'_test_view{idx}.xlsx')
    if not (reuse and os.path.exists(path)):
        t0 = time.time()
        info = buildhy.main(outdir, recalc, fill=lambda wb: tdatahy.fill(wb, d), fill_report=lambda wb: tdatahy.fill_report_view(wb, view),
                            merged_path=path, merged_only=True)
        print(f'view {idx} recalc', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, round(time.time() - t0), 's',
              flush=True)
        if info.get('error_summary'):
            for k, v in info['error_summary'].items():
                print('   ', k, v.get('count'), v.get('locations', [])[:20])
    return load_workbook(path, data_only=True)


def main():
    args = sys.argv[1:]
    clean = '--clean' in args
    reuse = '--reuse' in args
    pair = '--pair' in args
    recalc, outdir = [a for a in args if not a.startswith('--')][:2]
    os.makedirs(outdir, exist_ok=True)
    views = os.environ.get('HY_VIEWS')
    todo = [int(x) for x in views.split(',')] if views else list(range(len(tdatahy.VIEWS)))
    total_bad = total_n = 0
    for idx in todo:
        view = tdatahy.VIEWS[idx]
        d = tdatahy.with_settings(tdatahy.data(clean), view)
        wb = recalc_view(outdir, recalc, d, view, idx, reuse)
        book = M.Book(d)
        ck = Checker(f'view {idx} {view["name"]} 录入本')
        check_entry(ck, wb, book, clean)
        total_bad += ck.report()
        total_n += ck.n
        try:
            import tviewhy as V
        except ImportError:
            continue
        ck2 = Checker(f'view {idx} {view["name"]} 报表本')
        V.check_report(ck2, wb, book, view)
        total_bad += ck2.report()
        total_n += ck2.n
    print(f'TOTAL {total_n - total_bad} / {total_n} ok')
    if pair:
        import buildhy
        d = tdatahy.data(True)
        demo = os.path.join(outdir, 'pair')
        buildhy.main(demo, recalc, fill=lambda wb: tdatahy.fill(wb, d), fill_report=tdatahy.fill_report_demo,
                     merged_path=os.path.join(outdir, '_demo_merged.xlsx'))
    return total_bad


if __name__ == '__main__':
    sys.exit(1 if main() else 0)
