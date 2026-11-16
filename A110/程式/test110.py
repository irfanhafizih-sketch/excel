"""Synthetic test of A110 (养猪场): the made-up books of tdata110 (开账 2025-10-01, 2025-10 .. 2026-03) are written into the entry book,
the merged copy (entry + report sheets) is recalculated in LibreOffice for three looks of the 首页, and every auto column / 问题提示 of
the entry book (including what the two paste sheets recognise in every pasted row) and every figure of the report book is compared
with tmodel110 + tview110 (an independent Python model):
  1. 首页空着 (2026年3月);
  2. 2025年12月;
  3. 2026年2月, 制造费用按饲料金额、商品猪（共同）按直接费用分摊, 种猪头日折算系数 2, 死亡计入损失.
usage: test110.py <recalc.py> <输出资料夹> [--reuse] [--clean] [--entry]
       test110.py <recalc.py> <输出资料夹> --pair [--clean] [--merged <合并验算档>]   the two linked books with these data
                 (--clean: no rows typed wrong; = 示范; the merged copy goes to the 输出资料夹 unless --merged says where)
       A110_VIEWS=1,3 only those looks."""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci
from layout110 import *
import tdata110 as T
import tmodel110
from tmodel110 import tx, N, isnum
import rbase110 as RB
import build110

D = dt.date
VIEWS = [
    dict(label='首页空着（2026年3月）'),
    dict(label='2025年12月', year=2025, month=12),
    dict(label='2026年2月（饲料金额、直接费用分摊，种猪系数 2，死亡计入损失）', year=2026, month=2, alloc_b='饲料金额', alloc_a='直接费用',
         sowf=2, death='计入损失'),
]


def fill_for(view):
    def f(wb):
        T.fill_entry(wb, alloc_b=view.get('alloc_b'), alloc_a=view.get('alloc_a'), sowf=view.get('sowf'), death=view.get('death'))
    return f


def fill_report_for(view):
    def f(wb):
        h = wb[RB.HOME]
        h['B4'] = view.get('year')
        h['D4'] = view.get('month')
    return f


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
        return x


class Check:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        self.n += 1
        if isinstance(want, D) and isnum(got):
            got = D(1899, 12, 30) + dt.timedelta(days=int(got))
        if isinstance(got, D) and isnum(want):
            want = D(1899, 12, 30) + dt.timedelta(days=int(want)) if want else ''
        if want in (None, '') and got in (None, ''):
            return True
        if isnum(want) and abs(want) < tol and got in (None, ''):
            got = 0
        if isnum(want) and isnum(got):
            if abs(got - want) <= tol * max(1, abs(want) / 1e6):
                return True
        elif tx(got) == tx(want):
            return True
        self.bad.append(f'{what}: got {got!r}, want {want!r}')
        return False

    def report(self, label):
        print(f'{label}: {self.n - len(self.bad)}/{self.n} ok')
        for b in self.bad[:150]:
            print('  ✘', b)
        if len(self.bad) > 150:
            print(f'  … {len(self.bad) - 150} more')


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    # 基础资料
    for a, row in enumerate(M.acc_rows, 1):
        r = ACC0 + a - 1
        ck.eq(f'账户余额 {row[0]}', B.v(JC, ACCc['bal'], r), M.acc_bal[a - 1])
        ck.eq(f'账户提示 {row[0]}', B.v(JC, ACCc['tip'], r), M.acc_tips[a - 1])
    for i in range(len(M.acc_rows), N_ACC):
        ck.eq(f'账户提示 空 {i}', B.v(JC, ACCc['tip'], ACC0 + i), '')
    for i in range(N_CAT):
        ck.eq(f'类别提示 {i + 1}', B.v(JC, CATc['tip'], CAT0 + i), '')
    for p, x in enumerate(M.dw, 1):
        r = R0 + p - 1
        ck.eq(f'往来单位 {x.name} 货款', B.v(DW, DWc['h'], r), x.h)
        ck.eq(f'往来单位 {x.name} 其他', B.v(DW, DWc['o'], r), x.o)
        ck.eq(f'往来单位 {x.name} 提示', B.v(DW, DWc['tip'], r), x.tip)
    for j, x in enumerate(M.ml, 1):
        r = R0 + j - 1
        ck.eq(f'物料 {x.name} 库存', B.v(ML, MLc['qn'], r), x.qn)
        ck.eq(f'物料 {x.name} 提示', B.v(ML, MLc['tip'], r), x.tip)
    for k, b in enumerate(M.pc, 1):
        r = R0 + k - 1
        for key in ('src', 'din', 'hin', 'hnow', 'state', 'tip'):
            ck.eq(f'批次 {b.no} {key}', B.v(PC, PCc[key], r), b[key])
        ck.eq(f'批次 {b.no} 起始', B.v(PC, PCc['s'], r), b.s)
    for i, z in enumerate(M.zz, 1):
        r = R0 + i - 1
        for key, want in (('heads', z.heads_c), ('din', z.din_c), ('dprod', z.dprod_c), ('cost', z.cost_c), ('salv', z.salv_c),
                          ('months', z.months_c)):
            got = B.v(ZZ, ZZc[key], r)
            typed = z.raw[['no', 'type', 'src', 'heads', 'din', 'dprod', 'cost', 'pre', 'salv', 'months'].index(key)]
            ck.eq(f'种猪 {z.raw[0]} {key}', got, typed if typed is not None else want)
        for key in ('hnow', 'mdep', 'nv', 'state', 'tip'):
            ck.eq(f'种猪 {z.raw[0]} {key}', B.v(ZZ, ZZc[key], r), z[key])
        for key in ('h', 'ph', 'pa', 'd', 's1', 'L', 'e', 'im'):
            ck.eq(f'种猪 {z.raw[0]} ({key})', B.v(ZZ, ZZc[key], r), z[key])
    for i, a in enumerate(M.fa, 1):
        r = R0 + i - 1
        for key in ('mdep', 'accum', 'ok', 'base', 's1', 'n', 'last', 'adj', 'end', 'cumd'):
            ck.eq(f'固定资产 {a.no} {key}', B.v(GZC, GDc[key], r), a[key])
        ck.eq(f'固定资产 {a.no} 提示', B.v(GZC, GDc['tip'], r), '')
    for i, a in enumerate(M.txs, 1):
        r = R0 + i - 1
        for key in ('mamt', 'left', 'ok', 'base', 'n', 'last', 'adj'):
            ck.eq(f'长期待摊 {a.no} {key}', B.v(TX, TXc[key], r), a[key])
    # 采购入库
    for x in M.cg:
        r = x.r
        ck.eq(f'采购 第{r}行 提示', B.v(CG, CGc['tip'], r), x.tip)
        ck.eq(f'采购 第{r}行 计入', B.v(CG, CGc['use'], r), x.ok if x.has else 0)
        if x.has:
            ck.eq(f'采购 第{r}行 日期', B.v(CG, CGc['date'], r), x.date or '')
            ck.eq(f'采购 第{r}行 金额', B.v(CG, CGc['amt'], r), x.a)
            ck.eq(f'采购 第{r}行 数量', B.v(CG, CGc['qty_x'], r), x.qty_x if x.qty_x is not None else '')
            ck.eq(f'采购 第{r}行 头数', B.v(CG, CGc['heads'], r), x.heads if x.heads is not None else '')
            for key in ('pk', 'dm', 'bk', 'kg', 'hd', 'mi'):
                ck.eq(f'采购 第{r}行 {key}', B.v(CG, CGc[key], r), x[key] or 0)
    for x in M.xs:
        r = x.r
        ck.eq(f'销售 第{r}行 提示', B.v(XS, XSc['tip'], r), x.tip)
        ck.eq(f'销售 第{r}行 计入', B.v(XS, XSc['use'], r), x.ok if x.has else 0)
        if x.has:
            ck.eq(f'销售 第{r}行 类型', B.v(XS, XSc['type_x'], r), SALE_TYPES[x.typ - 1] if x.typ else '')
            for key in ('heads', 'kg', 'amt'):
                ck.eq(f'销售 第{r}行 {key}', B.v(XS, XSc[key], r), x[key] if key != 'amt' else x.a)
            ck.eq(f'销售 第{r}行 月序', B.v(XS, XSc['mi'], r), x.mi)
    for x in M.bd:
        ck.eq(f'猪只变动 第{x.r}行 提示', B.v(BD, BDc['tip'], x.r), x.tip)
        ck.eq(f'猪只变动 第{x.r}行 有效', B.v(BD, BDc['ok'], x.r), x.ok)
    for x in M.ly:
        ck.eq(f'领用 第{x.r}行 提示', B.v(LY, LYc['tip'], x.r), x.tip)
        ck.eq(f'领用 第{x.r}行 有效', B.v(LY, LYc['ok'], x.r), x.ok)
        ck.eq(f'领用 第{x.r}行 单位', B.v(LY, LYc['unit'], x.r), x.unit)
    for x in M.pdr:
        ck.eq(f'盘点 第{x.r}行 提示', B.v(PD, PDc['tip'], x.r), x.tip)
        ck.eq(f'盘点 第{x.r}行 账面', B.v(PD, PDc['book'], x.r), x.book)
        ck.eq(f'盘点 第{x.r}行 差额', B.v(PD, PDc['diff'], x.r), x.diff)
    for x in M.gz:
        for key in ('use', 'base', 'allow', 'gross', 'soc_p', 'tax', 'net', 'soc_c', 'tip', 'ok', 'cost', 'wh'):
            ck.eq(f'工资 第{x.r}行 {key}', B.v(GZ, GZc[key], x.r), x[key])
    for x in M.zj:
        for key in ('cat', 'bal', 'tip', 'eff', 'net', 'amt', 'ot'):
            ck.eq(f'资金流水 第{x.r}行 {key}', B.v(ZJ, ZJc[key], x.r), x[key])
    for x in M.fy:
        for key in ('mamt', 'tip', 'ok', 'ae', 'mamt_u', 'lamt', 's', 'e', 'ot'):
            ck.eq(f'费用登记 第{x.r}行 {key}', B.v(FY, FYc[key], x.r), x[key])


# ============================================================================= run
def run(recalc, outdir, reuse=False, entry_only=False):
    os.makedirs(outdir, exist_ok=True)
    pick = os.environ.get('A110_VIEWS')
    views = [(i, v) for i, v in enumerate(VIEWS, 1) if not pick or str(i) in pick.split(',')]
    total = 0
    for i, view in views:
        path = os.path.join(outdir, f'_test_view{i}.xlsx')
        t0 = time.time()
        if not reuse:
            info = build110.recalc_merged(path, recalc, fill_for(view), fill_report_for(view))
            print(f'view {i}: recalc {round(time.time() - t0)} s', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  str(info.get('error_summary'))[:500])
        sheets = ENTRY_SHEETS + ([] if entry_only else RB.REPORT_SHEETS)
        B = Book(grab(path, sheets))
        M = tmodel110.Model(view)
        ck = Check()
        check_entry(M, B, ck)
        if not entry_only:
            import tview110
            tview110.check_report(M, B, ck, view)
        ck.report(f'view {i} {view["label"]}')
        total += len(ck.bad)
    print('ALL OK' if total == 0 else f'{total} differences')
    return total


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    if '--clean' in sys.argv:
        T.CLEAN[0] = True
    if '--pair' in sys.argv:
        build110.main(args[1], args[0], fill=fill_for(VIEWS[0]), fill_report=fill_report_for(VIEWS[0]), merged_path=mp)
    else:
        run(args[0], args[1], reuse='--reuse' in sys.argv, entry_only='--entry' in sys.argv)
