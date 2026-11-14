"""Synthetic test of A109 (电商集团：几个主体、几十家国内和跨境店铺、按 SKU 的进销存、外币): the made-up books of tdata109 (开账 2025-10-01,
2025-10 .. 2026-03) are written into the entry book, the merged copy (entry + report sheets) is recalculated in LibreOffice for three
looks of the 首页, and every auto column / 问题提示 of the entry book (including what the two paste sheets recognise in every pasted
row) and every figure of the report book is compared with tmodel109 + tview109 (an independent Python model):
  1. 首页空着 (2026年3月、全部主体);
  2. 2025年12月 甲贸易, 店铺 甲·抖音旗舰店 (月度利润 looks at that store);
  3. 2026年2月 丁跨境, 公共费用按权重分摊, 店铺 丁·Shopee马来店.
The 店铺对账单 and 供应商对账单 pick a different store / supplier / 主体 / dates each time.
usage: test109.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test109.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)
       A109_VIEWS=1,3 only those looks."""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout109 import *
import tdata109 as T
import tmodel109
from tmodel109 import tx, N, isnum, red, xr
import report109
import rbase109 as RB
import build109

D = dt.date
VIEWS = [
    dict(label='首页空着（2026年3月、全部主体）', dstore='甲·抖音旗舰店', gsup='深圳数码厂'),
    dict(label='2025年12月 甲贸易（店铺 甲·抖音旗舰店）', year=2025, month=12, company='甲贸易', store='甲·抖音旗舰店',
         dstore='丁·TikTok美国店', dfrom=D(2025, 10, 1), dto=D(2026, 3, 31), gsup='东莞配件厂', gco='乙电商', gfrom=D(2025, 10, 1),
         gto=D(2026, 3, 31)),
    dict(label='2026年2月 丁跨境（按权重分摊，店铺 丁·Shopee马来店）', year=2026, month=2, company='丁跨境', alloc='按权重',
         store='丁·Shopee马来店', dstore='丁·Shopee马来店', dfrom=D(2026, 1, 1), gsup='跨境货代', gto=D(2026, 2, 28)),
]


def fill_for(view, theirs):
    def f(wb):
        T.fill_entry(wb, theirs, alloc=view.get('alloc'))
    return f


def fill_report_for(view):
    def f(wb):
        h = wb[RB.HOME]
        h['B4'] = view.get('year')
        h['D4'] = view.get('month')
        h['F4'] = view.get('company')
        h['H4'] = view.get('store')
        d = wb[RB.DPD]
        d['B3'], d['E3'], d['G3'] = view.get('dstore'), view.get('dfrom'), view.get('dto')
        g = wb[RB.GYD]
        g['B3'], g['E3'], g['G3'], g['I3'] = view.get('gsup'), view.get('gco'), view.get('gfrom'), view.get('gto')
    return f


# ============================================================================= read the recalculated book
def grab(path, sheets):
    wb = load_workbook(path, data_only=True, read_only=True)
    out = {}
    for n in sheets:
        out[n] = {r: row for r, row in enumerate(wb[n].iter_rows(values_only=True), 1)}
    wb.close()
    return out


class Book:
    def __init__(self, data_):
        self.data = data_

    def v(self, sheet, col, row):
        r = self.data[sheet].get(row) or ()
        c = (ci(col) if isinstance(col, str) else col) - 1
        x = r[c] if c < len(r) else None
        if isinstance(x, dt.datetime):
            x = x.date() if (x.hour, x.minute, x.second) == (0, 0, 0) else x
        if isinstance(x, dt.time):
            x = 0
        if isinstance(x, D) and x == D(1899, 12, 30):
            x = 0
        return x


class Check:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        self.n += 1
        if isinstance(want, D) and isinstance(got, dt.datetime):
            got = got.date()
        if isinstance(want, D) and isnum(got):
            got = D(1899, 12, 30) + dt.timedelta(days=int(got))
        if isinstance(got, D) and isnum(want):
            want = D(1899, 12, 30) + dt.timedelta(days=int(want)) if want else ''
        if want in (None, '') and got in (None, ''):
            return True
        if isnum(want) and abs(want) < tol and got in (None, ''):
            got = 0
        if isnum(want) and isnum(got):
            if abs(got - want) <= tol:
                return True
        elif tx(got) == tx(want):
            return True
        self.bad.append(f'{what}: got {got!r}, want {want!r}')
        return False

    def true(self, what, cond):
        self.n += 1
        if not cond:
            self.bad.append(what)

    def report(self, label):
        print(f'{label}: {self.n - len(self.bad)}/{self.n} ok')
        for b in self.bad[:120]:
            print('  ✘', b)
        if len(self.bad) > 120:
            print(f'  … {len(self.bad) - 120} more')


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    # 基础资料
    for a in range(1, N_ACC + 1):
        r = ACC0 + a - 1
        ck.eq(f'账户余额 {M.accs[a - 1]}', B.v(JC, ACCc['bal'], r), M.acc_bal_now[a - 1])
        ck.eq(f'账户提示 {M.accs[a - 1]}', B.v(JC, ACCc['tip'], r), M.acc_tips[a - 1])
        if M.accs[a - 1]:
            c = M.acc_cur[a - 1]
            typed = M.acc_typed_rate[a - 1]
            want = '' if c <= 1 else (typed if typed is not None else M.rate_at(1, c))
            ck.eq(f'账户期初汇率 {M.accs[a - 1]}', B.v(JC, ACCc['orate'], r), want)
    for c in range(1, N_CO + 1):
        ck.eq(f'主体提示 {c}', B.v(JC, COc['tip'], CO0 + c - 1), M.co_tips[c - 1])
    for r in range(WH0, WH1 + 1):
        ck.eq(f'仓库提示 第{r}行', B.v(JC, WHc['tip'], r), '')
    for i in range(1, N_PF + 1):
        want = '（跨境平台没设默认币种：店铺要自己选币种）' if (M.pf_reg[i - 1] == 2 and M.pf_cur[i - 1] == 0) else ''
        ck.eq(f'平台提示 {M.pfs[i - 1]}', B.v(JC, PFc['tip'], PF0 + i - 1), want)
    for blk, (c0, c1, col) in {'类别': (CAT0, CAT1, CATc['tip']), '商品类别': (SC0, SC1, SCc['tip']), '币种': (CUR0, CUR1, CURc['tip'])}.items():
        for r in range(c0, c1 + 1):
            ck.eq(f'{blk}提示 第{r}行', B.v(JC, col, r), '')
    for k in range(1, N_CUR + 1):
        ck.eq(f'币种在用 {k}', B.v(JC, JCh['curused'], CUR0 + k - 1), M.cur_used[k - 1])
    ck.eq('最后记录日', B.v(JC, HC, 8), M.last_date)
    ck.eq('最后月序', B.v(JC, HC, 9), M.lastm)
    # 月度汇率
    for i in range(1, N_MON + 1):
        r = R0 + i - 1
        ck.eq(f'月度汇率 第{i}月 提示', B.v(HL, HL_TIP, r), M.hl_tips[i - 1])
        for k in range(1, N_CUR + 1):
            ck.eq(f'月度汇率 第{i}月 记账用{k}', B.v(HL, HL_BU[k], r), M.bk[k][i])
            ck.eq(f'月度汇率 第{i}月 月末用{k}', B.v(HL, HL_EU[k], r), M.em[k][i])
    # 商品
    for o in M.sk:
        if o.code is None and o.name is None:
            continue
        x = R0 + o.i - 1
        for k in ('qty', 'yout', 'lastp', 'tip', 'ok'):
            ck.eq(f'商品 {o.code} {k}', B.v(SP, SPc[k], x), o.get(k))
        if o.hint:
            ck.true(f'商品 {o.code} 提示应有「{o.hint}」，实际「{o.tip}」', o.hint in tx(o.tip))
    # 店铺
    for S in M.st:
        x = R0 + S.i - 1
        if not tx(S.get('name')):
            for k in ('cur', 'region', 'unset', 'dep', 'wbal', 'curx', 'tip'):
                ck.eq(f'店铺 空行 第{x}行 {k}', B.v(DP, DPc[k], x), '')
            if x > R0 + len(M.d['stores']) + 1:
                break
            continue
        ck.eq(f'店铺 {S.name} 提示', B.v(DP, DPc['tip'], x), S.tip)
        if S.get('hint'):
            ck.true(f'店铺 {S.name} 提示应有「{S.hint}」，实际「{S.tip}」', S.hint in tx(S.tip))
        for k in ('ok', 'rate_u', 'cyc_u', 'w_u', 'cur_i', 'co_i', 'acc_i', 'wh_i', 'orate', 'nocur'):
            ck.eq(f'店铺 {S.name} {k}', B.v(DP, DPc[k], x), S.get(k))
        if 'cur' not in S:
            ck.eq(f'店铺 {S.name} 币种（默认）', B.v(DP, DPc['cur'], x), S.cur)
        ck.eq(f'店铺 {S.name} 区域', B.v(DP, DPc['region'], x), S.region)
        for k in ('unset', 'dep', 'wbal', 'curx'):
            ck.eq(f'店铺 {S.name} {k}', B.v(DP, DPc[k], x), S.get(k) if S.ok else '')
    # 往来单位
    for p in M.pt:
        if not tx(p.name):
            continue
        x = R0 + p.i - 1
        ck.eq(f'往来单位 {p.name} 提示', B.v(DW, DWc['tip'], x), p.tip)
        if p.hint:
            ck.true(f'往来单位 {p.name} 提示「{p.hint}」', p.hint in tx(p.tip))
        for k in ('ap', 'o', 'ninv'):
            ck.eq(f'往来单位 {p.name} {k}', B.v(DW, DWc[k], x), p.get(k) if p.ok else '')
    # 账单分类
    for i, o in enumerate(M.fl):
        x = R0 + i
        ck.eq(f'账单分类 第{x}行 提示', B.v(FL, FLc['tip'], x), o.tip)
        ck.eq(f'账单分类 第{x}行 有效', B.v(FL, FLc['ok'], x), o.ok)
    # list sheets
    for sh, C, rows, keys in ((XS, XSc, M.xs, ('net', 'fee', 'cur', 'tip', 'ok', 'mi', 'rate', 'c_net', 'c_fee', 'c_ad', 'due', 'c_due', 'c_pl',
                                               'c_sf', 'smk', 'co_i')),
                              (ZD, ZDc, M.zd, ('wchg', 'wallet', 'cur', 'tip', 'ok', 'mi', 'rate', 'snet', 'wv', 'c_wchg', 'c_snet', 'c_pl',
                                               'c_dep', 'aco_i', 'smk')),
                              (CG, CGc, M.cg, ('skuname', 'price', 'co', 'tip', 'ok', 'mi', 'sku_i', 'pk', 'wk', 'need_u', 'lk', 'co_i')),
                              (KC, KCc, M.kc, ('skuname', 'co', 'tip', 'ok', 'mi', 'sq', 'sqw', 'tq', 'sa', 'hasamt', 'pk', 'wk', 'twk')),
                              (ZJ, ZJc, M.zj, ('bal', 'cur', 'rate', 'cat', 'gco', 'tip', 'ok', 'eff', 'mi', 'net', 'cnet', 'pnet', 'cpeer', 'samt',
                                               'cstore', 'fx', 'fxco', 'gco_i', 'tq', 'fa', 'ta', 'fo', 'ti', 'item', 'smk')),
                              (DZ, DZc, M.dz, ('obj', 'ours', 'diff', 'cur', 'tip', 'ok', 'bad', 'mi', 'kind')),
                              (QC, QCc, M.qc, ('tip', 'ok', 'it', 'co_i', 'p_i')),
                              (FP, FPc, M.fp, ('total', 'tip', 'co_i', 'ok', 'tot', 'mi'))):
        for i, o in enumerate(rows):
            x = R0 + i
            for k in keys:
                want = o.get(k)
                ck.eq(f'{sh} 第{x}行 {k}', B.v(sh, C[k], x), want)
            if o.get('hint'):
                ck.true(f'{sh} 第{x}行 提示应有「{o.hint}」，实际「{o.tip}」', o.hint in tx(o.tip))
        spec, inp_, end = {XS: (XS_SPEC, XS_INPUT + XS_CALC, XS1), ZD: (ZD_SPEC, ZD_INPUT, ZD1), CG: (CG_SPEC, CG_INPUT, CG1),
                           KC: (KC_SPEC, KC_INPUT, KC1), ZJ: (ZJ_SPEC, ZJ_INPUT + ZJ_CALC, ZJ1), DZ: (DZ_SPEC, DZ_INPUT, DZ1),
                           QC: (QC_SPEC, QC_INPUT, QC1), FP: (FP_SPEC, FP_INPUT + FP_CALC, FP1)}[sh]
        keys_ = [k for k, _ in spec]
        for x in (R0 + len(rows), end):
            for k in keys_[:keys_.index('tip') + 1]:
                if k not in inp_:
                    ck.eq(f'{sh} 空行 第{x}行 {k}', B.v(sh, C[k], x), '')
    # paste sheets: every row
    for sh, C, rows, keys in ((CK, CKc, M.ck, ('code_x', 'name_x', 'st_x', 'date', 'wh_x', 'qn', 'use', 'tip', 'is_hdr', 'hk', 'tot', 'sku', 'st',
                                              'wh', 'co_i', 'wco_i', 'mi', 'pk', 'wk', 'smk', 'key')),
                              (DR, DRc, M.dr, ('st_x', 'date', 'txt', 'amt', 'bal', 'pj_x', 'use', 'tip', 'is_hdr', 'hk', 'tot', 'st', 'pj', 'mi',
                                               'camt', 'wchg', 'cwchg', 'cwk', 'sn', 'csn', 'dp', 'cpl', 'sk', 'hasbal', 'key', 'smk'))):
        for o in rows:
            x = R0 + o.n - 1
            for k in keys:
                want = o.get(k)
                if sh == DR and k == 'bal':
                    want = o.bv
                if sh == DR and k == 'date' and o.d0 and isnum(o.dt):
                    want = o.date
                ck.eq(f'{sh} 第{x}行 {k}', B.v(sh, C[k], x), want)
            if o.get('hint'):
                ck.true(f'{sh} 第{x}行 提示应有「{o.hint}」，实际「{o.tip}」', o.hint in tx(o.tip))
        x = R0 + len(rows)
        for k in keys[:8]:
            ck.eq(f'{sh} 空行 第{x}行 {k}', B.v(sh, C[k], x), '' if k != 'use' else 0)


# ============================================================================= run
def main():
    recalc, outdir = sys.argv[1], sys.argv[2]
    T.CLEAN[0] = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    M0 = tmodel109.Model()
    theirs = [o.theirs for o in M0.dz]
    if '--pair' in sys.argv:
        view = VIEWS[0]
        info = build109.main(outdir, recalc, fill=fill_for(view, theirs), fill_report=fill_report_for(view))
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas', 'recalc_s')})
        return 0
    only = [int(x) for x in os.environ.get('A109_VIEWS', '').split(',') if x.strip()] or [1, 2, 3]
    ck = Check()
    if '--reuse' not in sys.argv:
        for k, view in enumerate(VIEWS):
            if k + 1 not in only:
                continue
            path = os.path.join(outdir, f'test109_v{k + 1}.xlsx')
            t0 = time.time()
            info = build109.recalc_merged(path, recalc, fill_for(view, theirs), fill_report_for(view))
            print(view['label'], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '',
                  round(time.time() - t0), 's')
            ck.eq(f'{view["label"]} 公式错误', info.get('total_errors'), 0)
    wb = Workbook()
    report109.build_report(wb, ext=False)              # ROWS
    entry_only = '--entry' in sys.argv
    if not entry_only:
        import tview109
    sheets = ENTRY_SHEETS[1:-1] + ([] if entry_only else RB.VISIBLE[:-1] + RB.HIDDEN)
    for k, view in enumerate(VIEWS):
        if k + 1 not in only:
            continue
        M = tmodel109.Model(view.get('alloc'))
        B = Book(grab(os.path.join(outdir, f'test109_v{k + 1}.xlsx'), sheets))
        if k == only[0] - 1:
            check_entry(M, B, ck)
        if not entry_only:
            V = tview109.View(M, view)
            tview109.check_view(M, V, B, ck, view['label'])
    ck.report('A109 test' + (' (--clean)' if T.CLEAN[0] else ''))
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
