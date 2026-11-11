"""Synthetic test of A088 (挂靠承接工程的建筑业帐): the made-up books of tdata088 (开账 2025-10-01, 录入本截止 2026-03-31) are written into
the entry book, the merged copy (entry + report sheets) is recalculated in LibreOffice for three looks (首页 empty = 2026-03, 2025-12,
2026-02; each with other picks on the 工地 sheets, 账户明细, 供应商对账单, 工地成本明细, 借款明细, 挂靠单位往来, 应付账款, 发票跟踪,
工地汇总), and every auto column, 淡绿 default and tip of the entry book and every figure of every report is compared with the
independent Python model (tmodel088 + the view functions here).
usage: test088.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test088.py <recalc.py> <输出资料夹> --pair [--clean] [--merged <合并验算档>]   the two linked books with these data
                                                     (--clean: no rows typed wrong; = 示范; the merged copy elsewhere with --merged)"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout088 import *
import tdata088 as T
from tmodel088 import Model, xr, N, tx, raw, ser, day, eom, isnum, isdate, red, D, first_pos, chain
import report088
import site088
import stmt088
import ledger088
from rbase088 import (ROWS, HOME, LR, ZC, ZB, ZM, GW, GH, GS, GC, HH, YS, YFR, DZ, FP, WJ, JMS, NB, N_GD)
import build088
from view088 import view

CLEAN = False


# ============================================================================= read the recalculated book
def grab(path, sheets):
    wb = load_workbook(path, data_only=True, read_only=True)
    out = {}
    for n in sheets:
        ws = wb[n]
        out[n] = {}
        for r, row in enumerate(ws.iter_rows(values_only=True), 1):
            out[n][r] = row
    wb.close()
    return out


class Book:
    def __init__(self, data_):
        self.data = data_

    def v(self, sheet, ref, row=None):
        if row is None:
            col = ''.join(ch for ch in ref if ch.isalpha())
            row = int(ref[len(col):])
        else:
            col = ref
        r = self.data[sheet].get(row) or ()
        c = ci(col) - 1
        x = r[c] if c < len(r) else None
        if isinstance(x, dt.datetime):
            x = x.date()
        return x


class Check:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        self.n += 1
        if isinstance(got, dt.time):                      # 0 in a date-formatted cell
            got = 0
        if isinstance(want, D) and isinstance(got, (int, float)) and not isinstance(got, bool):
            got = day(got)
        if isinstance(got, D) and isinstance(want, (int, float)) and not isinstance(want, bool):
            want = day(want)
        if want in (None, '') and got in (None, ''):
            return True
        if isinstance(want, (int, float)) and not isinstance(want, bool) and want == 0 and got in (None, ''):
            got = 0
        num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
        if num(want) and num(got):
            if abs(got - want) <= tol:
                return True
        elif not num(want) and not num(got) and tx(got) == tx(want):
            return True
        self.bad.append(f'{what}: got {got!r}, want {want!r}')
        return False

    def true(self, what, cond):
        self.n += 1
        if not cond:
            self.bad.append(what)

    def report(self, label):
        print(f'{label}: {self.n - len(self.bad)}/{self.n} ok')
        show = int(os.environ.get('SHOW', 80))
        for b in self.bad[:show]:
            print('  ✘', b)
        if len(self.bad) > show:
            print(f'  … {len(self.bad) - show} more')


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    jc = JC
    # 基础资料
    for j, a in enumerate(M.acc):
        x = ACC0 + j
        ck.eq(f'账户 {x} 当前余额', B.v(jc, ACCc['bal'], x), a['bal'])
        ck.eq(f'账户 {x} 提示', B.v(jc, ACCc['tip'], x), a['tip'])
    for j, c in enumerate(M.cats):
        ck.eq(f'收支类别 {CAT0 + j} 提示', B.v(jc, CATc['tip'], CAT0 + j), c['tip'])
    for j, c in enumerate(M.costs):
        ck.eq(f'成本分类 {KC0 + j} 提示', B.v(jc, KCc['tip'], KC0 + j), c['tip'])
    ck.eq('设置的提示', B.v(jc, 'A', SET['base'] + 3), '')
    for t in range(1, len(CAT_TYPES) + 1):
        ck.eq(f'各类型第一个类别 {t}', B.v(jc, HX['first_cat'], 4 + t), M.first_cat[t - 1])
    # 挂靠单位
    for h_i, h in enumerate(M.gk, 1):
        x = R0 + h_i - 1
        for k in ('vat', 'fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt', 'vmode', 'base'):
            if k not in h['typed']:
                ck.eq(f'挂靠单位 {x} {k}（淡绿）', B.v(GK, GKc[k], x), h[k] if h['used'] else '')
        for k in ('bal', 'due', 'ded', 'undue', 'net', 'nct', 'tip'):
            ck.eq(f'挂靠单位 {x} {k}', B.v(GK, GKc[k], x), h[k])
        ck.eq(f'挂靠单位 {x} 唯一工地', B.v(GK, GKc['su'], x), h['su'])
    # 工地
    for s_i, s in enumerate(M.gd, 1):
        x = R0 + s_i - 1
        for k in ('nct', 'camt', 'inv', 'rcv', 'cost', 'gp', 'tip'):
            ck.eq(f'工地 {x} {k}', B.v(GD, GDc[k], x), s[k])
    # 合同台账
    for c in M.ht:
        x = R0 + c['i'] - 1
        if not (c['used'] or any(tx(c[k]) != '' for k in HT_INPUT)):
            continue
        for k in ('owner', 'vat', 'gl'):
            ck.eq(f'合同 {x} {k}（淡绿）', B.v(HT, HTc[k], x), c[k], tol=0.00001)
        for k in ('qv', 'ret', 'arp', 'inv', 'rcv', 'owe_p', 'owe_i', 'rni', 'remind', 'state', 'tip'):
            ck.eq(f'合同 {x} {k}', B.v(HT, HTc[k], x), c[k])
        ck.eq(f'合同 {x} 回款比例', B.v(HT, HTc['ratio'], x), c['ratio'], tol=0.00001)
    # 往来单位
    for u_i, u in enumerate(M.dw, 1):
        x = R0 + u_i - 1
        for k in ('ap', 'od', 'wl', 'ln', 'ninv', 'pni', 'tip'):
            ck.eq(f'往来单位 {x} {k}', B.v(DW, DWc[k], x), u[k])
    # 借款
    for l_ in M.jk:
        x = R0 + l_['j'] - 1
        for k in ('lent', 'back', 'off', 'bal', 'state', 'tip'):
            ck.eq(f'借款 {x} {k}', B.v(JK, JKc[k], x), l_[k])
    # 资金台帐
    for z in M.zj:
        x = R0 + z['i'] - 1
        ck.eq(f'资金台帐 {x} 余额', B.v(ZJ, ZJc['bal'], x), z['bal'])
        for k in ('site', 'ht', 'cat', 'cost'):
            if k not in z['typed']:
                ck.eq(f'资金台帐 {x} {k}（淡绿）', B.v(ZJ, ZJc[k], x), z[k])
        ck.eq(f'资金台帐 {x} 提示', B.v(ZJ, ZJc['tip'], x), z['tip'])
        for k in ('cls', 'net', 'dz', 'hx', 'hh', 'gh', 's_i', 'c_i', 'l_i'):
            ck.eq(f'资金台帐 {x} {k}', B.v(ZJ, ZJc[k], x), z[k])
    # 应付登记
    for y in M.yf:
        x = R0 + y['i'] - 1
        for k in ('site', 'cost', 'amt', 'need', 'tip'):
            ck.eq(f'应付登记 {x} {k}', B.v(YF, YFc[k], x), y[k])
        ck.eq(f'应付登记 {x} 金额(用)', B.v(YF, YFc['amt_u'], x), y['amt_u'])
    # 产值确认
    for c in M.cz:
        x = R0 + c['i'] - 1
        for k in ('site', 't1', 't2', 't3', 't4', 'arp', 'tip'):
            ck.eq(f'产值确认 {x} {k}', B.v(CZ, CZc[k], x), c[k])
    # 往来调整
    for w in M.wt:
        x = R0 + w['i'] - 1
        for k in ('site', 'tip'):
            ck.eq(f'往来调整 {x} {k}', B.v(WT, WTc[k], x), w[k])
        for k in ('e_rcv', 'e_ap', 'e_cost', 'e_fee', 'e_ln', 'e_wl', 'e_wo', 'e_rel', 'e_bad'):
            ck.eq(f'往来调整 {x} {k}', B.v(WT, WTc[k], x), w[k])
    # 发票
    for q in M.xx:
        x = R0 + q['i'] - 1
        what = f'销项发票 {x}'
        ck.eq(f'{what} 提示', B.v(XX, XXc['tip'], x), q['tip'])
        ck.eq(f'{what} 计入', N(B.v(XX, XXc['use'], x)), q['use'])
        if not q['data']:
            continue
        for k in ('ht', 'host', 'owner', 'amt', 'tax', 'total', 'fee'):
            ck.eq(f'{what} {k}', B.v(XX, XXc[k], x), q[k])
        ck.eq(f'{what} 开票日期', B.v(XX, XXc['date_u'], x), q['date_u'])
        ck.eq(f'{what} 税率', B.v(XX, XXc['rate'], x), q['rate'], tol=0.0006)
        for k in FX_KEYS:
            ck.eq(f'{what} {k}', B.v(XX, XXc[k], x), q[k])
    for q in M.jx:
        x = R0 + q['i'] - 1
        what = f'进项发票 {x}'
        ck.eq(f'{what} 提示', B.v(JX, JXc['tip'], x), q['tip'])
        ck.eq(f'{what} 计入', N(B.v(JX, JXc['use'], x)), q['use'])
        if not q['data']:
            continue
        for k in ('unit', 'site', 'buyer', 'amt', 'tax', 'total'):
            ck.eq(f'{what} {k}', B.v(JX, JXc[k], x), q[k])
        ck.eq(f'{what} 开票日期', B.v(JX, JXc['date_u'], x), q['date_u'])
    # only the rows typed wrong on purpose are red; the next empty row has no tip
    for sh, C, lst in ((HT, HTc, M.ht), (ZJ, ZJc, M.zj), (YF, YFc, M.yf), (CZ, CZc, M.cz), (WT, WTc, M.wt), (JK, JKc, M.jk),
                       (XX, XXc, M.xx), (JX, JXc, M.jx)):
        n_ = 0
        for k, r in enumerate(lst):
            if sh in (HT, JK) and not any(tx(r.get(kk)) != '' for kk in ('site', 'name', 'host', 'no', 'who')):
                continue
            t = tx(B.v(sh, C['tip'], R0 + k))
            if r.get('hint'):
                ck.true(f'{sh} 第{R0 + k}行 提示应有「{r["hint"]}」，是「{t}」', r['hint'] in t)
            else:
                ck.true(f'{sh} 第{R0 + k}行 提示不该是红字：「{t}」', not red(t))
            n_ += 1
        nxt = len([r for r in lst if (sh not in (HT, JK)) or any(tx(r.get(kk)) != '' for kk in ('site', 'name', 'host', 'no', 'who'))])
        ck.eq(f'{sh} 第{R0 + nxt}行（空行）提示', B.v(sh, C['tip'], R0 + nxt), '')


# ============================================================================= run
def fill(wb):
    T.fill_entry(wb, CLEAN)


def main():
    global CLEAN
    recalc, outdir = sys.argv[1], sys.argv[2]
    CLEAN = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        merged = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else '_merged_recalc.xlsx'
        info = build088.main(outdir, recalc, fill=fill, fill_report=T.fill_report_for(T.DEMO_VIEW), merged_name=merged)
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas', 'time_texts', 'cached_errors', 'sizes')})
        return 0
    M = Model(CLEAN)
    ck = Check()
    tag = '_clean' if CLEAN else ''
    only = os.environ.get('A088_VIEWS')
    looks = list(enumerate(T.VIEWS))
    if only:
        looks = [(k, lk) for k, lk in looks if str(k + 1) in only.split(',')]
    if '--reuse' not in sys.argv:
        for k, look in looks:
            path = os.path.join(outdir, f'test088{tag}_v{k + 1}.xlsx')
            info = build088.recalc_merged(path, recalc, fill, T.fill_report_for(look))
            print(look['label'], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '',
                  flush=True)
            ck.eq(f'{look["label"]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report088.build_report(wb, ext=False)              # ROWS
    from rbase088 import REPORT_SHEETS, HIDDEN
    sheets = ENTRY_SHEETS[:-1] + [s for s in REPORT_SHEETS if s not in HIDDEN]
    from check088 import check_view
    for k, look in looks:
        B = Book(grab(os.path.join(outdir, f'test088{tag}_v{k + 1}.xlsx'), sheets))
        if k == looks[0][0]:
            check_entry(M, B, ck)
        V = view(M, look)
        check_view(M, V, B, ck, look['label'])
    ck.report('A088 test' + (' (clean)' if CLEAN else ''))
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
