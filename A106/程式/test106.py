"""Synthetic test of A106 (电商贸易：几家公司、几十家网店): the made-up books of tdata106 (开账 2025-10-01, 2025-10 .. 2026-03) are
written into the entry book, the merged copy (entry + report sheets) is recalculated in LibreOffice for three looks of the 首页, and
every auto column / 问题提示 of the entry book and every figure of the report book is compared with tmodel106 (an independent Python
model): 首页空着 (2026年3月、全部公司), 2025年12月 甲贸易, 2026年2月 乙电商 with 公共费用按权重分摊; the 店铺对账单 and 供应商对账单 pick a
different store / supplier / company / dates each time.
usage: test106.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test106.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout106 import *
import tdata106 as T
import tmodel106
from tmodel106 import tx, N, isnum, red, xr
import report106
from rbase106 import ROWS, HOME, LR, DPL, YD, ZC, JXC, PDZ, DPD, YF, GYD, FYF, ZB, FPH, PL_LINES, PLK
import build106

D = dt.date
VIEWS = [
    dict(label='首页空着（2026年3月、全部公司）', dstore='甲·天猫旗舰店', gsup='南通家纺厂'),
    dict(label='2025年12月 甲贸易', year=2025, month=12, company='甲贸易', dstore='丙·线下批发', dfrom=D(2025, 10, 1), dto=D(2026, 3, 31),
         gsup='义乌毛巾厂', gco='乙电商', gfrom=D(2025, 10, 1), gto=D(2026, 3, 31)),
    dict(label='2026年2月 乙电商（公共费用按权重分摊）', year=2026, month=2, company='乙电商', alloc='按权重', dstore='乙·拼多多店', gsup='宁波枕芯厂'),
]


def fill_for(view, theirs):
    def f(wb):
        T.fill_entry(wb, theirs, alloc=view.get('alloc'))
    return f


def fill_report_for(view):
    def f(wb):
        h = wb[HOME]
        h['B4'] = view.get('year')
        h['D4'] = view.get('month')
        h['F4'] = view.get('company')
        d = wb[DPD]
        d['B3'], d['E3'], d['G3'] = view.get('dstore'), view.get('dfrom'), view.get('dto')
        g = wb[GYD]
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
        c = ci(col) - 1
        x = r[c] if c < len(r) else None
        if isinstance(x, dt.datetime):
            x = x.date()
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
        for b in self.bad[:80]:
            print('  ✘', b)
        if len(self.bad) > 80:
            print(f'  … {len(self.bad) - 80} more')


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    # 基础资料
    for a in range(1, N_ACC + 1):
        ck.eq(f'账户余额 {M.accs[a - 1]}', B.v(JC, ACCc['bal'], ACC0 + a - 1), M.acc_bal_now[a - 1])
        ck.eq(f'账户提示 {M.accs[a - 1]}', B.v(JC, ACCc['tip'], ACC0 + a - 1), M.acc_tips[a - 1])
    for c in range(1, N_CO + 1):
        ck.eq(f'公司提示 {c}', B.v(JC, COc['tip'], CO0 + c - 1), M.co_tips[c - 1])
    for blk, (c0, c1, col) in {'仓库': (WH0, WH1, WHc['tip']), '平台': (PF0, PF1, PFc['tip']), '类别': (CAT0, CAT1, CATc['tip']),
                               '商品类别': (SKU0, SKU1, SKUc['tip'])}.items():
        for r in range(c0, c1 + 1):
            ck.eq(f'{blk}提示 第{r}行', B.v(JC, col, r), '')
    ck.eq('最后记录日', B.v(JC, HC, 8), M.last_date)
    ck.eq('最后月序', B.v(JC, HC, 9), M.lastm)
    # 店铺
    for S in M.st:
        x = R0 + S.i - 1
        if not tx(S.get('name')):
            continue
        ck.eq(f'店铺 {S.name} 提示', B.v(DP, DPc['tip'], x), S.tip)
        ck.eq(f'店铺 {S.name} 有效', B.v(DP, DPc['ok'], x), S.ok)
        ck.eq(f'店铺 {S.name} 扣点', B.v(DP, DPc['rate_u'], x), S.rate_u)
        if S.get('hint'):
            ck.true(f'店铺 {S.name} 提示应以「{S.hint}」开头，实际「{S.tip}」', tx(S.tip).startswith(S.hint) or S.hint in tx(S.tip))
        for k in ('unset', 'dep', 'wbal'):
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
    for sh, C, spec, inp, end in ((DP, DPc, DP_SPEC, DP_INPUT, DP1), (DW, DWc, DW_SPEC, DW_INPUT, DW1)):
        keys_ = [k for k, _ in spec]
        for k in keys_[:keys_.index('tip') + 1]:
            if k not in inp:
                ck.eq(f'{sh} 空行 第{end}行 {k}', B.v(sh, C[k], end), '')
    # list sheets
    for sh, C, rows, keys in ((XS, XSc, M.xs, ('net', 'fee', 'wh', 'tip', 'ok', 'mi', 'pc', 'qn', 'co_i')),
                              (ZD, ZDc, M.zd, ('wchg', 'wallet', 'tip', 'ok', 'snet', 'aco_i')),
                              (CG, CGc, M.cg, ('price', 'co', 'tip', 'ok', 'pc', 'need_u')),
                              (KC, KCc, M.kc, ('co', 'tip', 'ok', 'sq', 'sa', 'mi')),
                              (ZJ, ZJc, M.zj, ('cat', 'gco', 'bal', 'tip', 'eff', 'gco_i', 'net', 'mi')),
                              (DZ, DZc, M.dz, ('obj', 'ours', 'diff', 'tip', 'ok', 'bad')),
                              (QC, QCc, M.qc, ('tip', 'ok')),
                              (FP, FPc, M.fp, ('total', 'tip', 'co_i', 'ok', 'tot'))):
        for i, o in enumerate(rows):
            x = R0 + i
            for k in keys:
                want = o.get(k)
                if k == 'wh' and want is None:
                    want = ''
                ck.eq(f'{sh} 第{x}行 {k}', B.v(sh, C[k], x), want)
            if o.get('hint'):
                ck.true(f'{sh} 第{x}行 提示应有「{o.hint}」，实际「{o.tip}」', o.hint in tx(o.tip))
        # the next empty row
        ck.eq(f'{sh} 空行提示', B.v(sh, C['tip'], R0 + len(rows)), '')
        # the automatic columns she sees stay empty on rows nothing is typed in (the next one and the last one)
        spec, inp, end = {XS: (XS_SPEC, XS_INPUT, XS1), ZD: (ZD_SPEC, ZD_INPUT, ZD1), CG: (CG_SPEC, CG_INPUT, CG1),
                          KC: (KC_SPEC, KC_INPUT, KC1), ZJ: (ZJ_SPEC, ZJ_INPUT, ZJ1), DZ: (DZ_SPEC, DZ_INPUT, DZ1),
                          QC: (QC_SPEC, QC_INPUT, QC1), FP: (FP_SPEC, FP_INPUT, FP1)}[sh]
        keys_ = [k for k, _ in spec]
        for x in (R0 + len(rows), end):
            for k in keys_[:keys_.index('tip') + 1]:
                if k not in inp:
                    ck.eq(f'{sh} 空行 第{x}行 {k}', B.v(sh, C[k], x), '')


# ============================================================================= compare: report book
def money(v):
    return xr(v) if isnum(v) else v


def check_view(M, V, B, ck, label):
    L = label
    co_cols = [CL(2 + c) for c in range(N_CO)]
    # ---------------- 利润表
    lr = ROWS['lr']
    for blk, r0, months in (('本月', lr['m0'], [V.M]), ('本年', lr['y0'], range(1, V.M + 1))):
        for i, (k, lab) in enumerate(PL_LINES):
            tot = 0
            for c in range(1, N_CO + 1):
                want = sum(V.CO[(c, m)][k] for m in months)
                tot += want
                ck.eq(f'{L} 利润表{blk} {lab} 公司{c}', B.v(LR, co_cols[c - 1], r0 + i), want)
            ck.eq(f'{L} 利润表{blk} {lab} 合计', B.v(LR, 'J', r0 + i), tot)
        rev = sum(V.CO[(c, m)]['rev'] for c in range(1, N_CO + 1) for m in months)
        np_ = sum(V.CO[(c, m)]['np'] for c in range(1, N_CO + 1) for m in months)
        ck.eq(f'{L} 利润表{blk} 净利率', B.v(LR, 'J', r0 + len(PL_LINES) + 1), np_ / rev if abs(rev) >= 0.005 else '', 1e-6)
        gp_ = sum(V.CO[(c, m)]['gp'] for c in range(1, N_CO + 1) for m in months)
        ck.eq(f'{L} 利润表{blk} 毛利率', B.v(LR, 'J', r0 + len(PL_LINES)), gp_ / rev if abs(rev) >= 0.005 else '', 1e-6)
        for c in range(1, N_CO + 1):
            rc = sum(V.CO[(c, m)]['rev'] for m in months)
            ck.eq(f'{L} 利润表{blk} 毛利率 公司{c}', B.v(LR, co_cols[c - 1], r0 + len(PL_LINES)),
                  sum(V.CO[(c, m)]['gp'] for m in months) / rc if abs(rc) >= 0.005 else '', 1e-6)
    # ---------------- 店铺损益
    dpl = ROWS['dpl']
    stores = V.stores
    metric = lambda o, k: {'gp': o.rev - o.cogs, 'gpr': (o.rev - o.cogs) / o.rev if abs(o.rev) >= 0.005 else '', 'pnet': o.pen - o.pinc,
                           'cr': o.contrib / o.rev if abs(o.rev) >= 0.005 else '', 'dir': o.contrib - o.dnp}.get(k, o.get(k))
    keys = [k for k, _ in report106.STORE_COLS]

    def agg(objs):
        o = tmodel106.Obj()
        for k in ('rev', 'cogs', 'fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'contrib', 'dnp', 'alloc', 'np'):
            o[k] = sum(x[k] for x in objs)
        return o
    for blk, t, months in (('本月', dpl['m'], [V.M]), ('本年', dpl['y'], range(1, V.M + 1))):
        tot = []
        for j, S in enumerate(stores):
            x = t['list0'] + j
            o = agg([V.ST[(S.i, m)] for m in months])
            tot.append(o)
            ck.eq(f'{L} 店铺损益{blk} 第{j + 1}家 店铺', B.v(DPL, 'B', x), S.name)
            for q, k in enumerate(keys):
                ck.eq(f'{L} 店铺损益{blk} {S.name} {k}', B.v(DPL, CL(report106.SC0 + q), x), metric(o, k), 1e-6 if k in ('gpr', 'cr') else 0.006)
        ck.eq(f'{L} 店铺损益{blk} 列表下一行', B.v(DPL, 'B', t['list0'] + len(stores)), '')
        o = agg(tot)
        for q, k in enumerate(keys):
            if k not in ('gpr', 'cr'):
                ck.eq(f'{L} 店铺损益{blk} 合计 {k}', B.v(DPL, CL(report106.SC0 + q), t['tot']), metric(o, k))
        un = sum(V.CO[(c, m)].unalloc for c in range(1, N_CO + 1) if V.sel in (0, c) for m in months)
        ck.eq(f'{L} 店铺损益{blk} 没分出去', B.v(DPL, 'R', t['un']), un)
        ck.eq(f'{L} 店铺损益{blk} 公司净利润', B.v(DPL, 'R', t['un'] + 1), o.np - un)
        conp = sum(V.CO[(c, m)].np for c in range(1, N_CO + 1) if V.sel in (0, c) for m in months)
        ck.eq(f'{L} 店铺损益{blk} 公司净利润＝利润表', B.v(DPL, 'R', t['un'] + 1), conp)
    for blk, t, months in (('本月', dpl['pm'], [V.M]), ('本年', dpl['py'], range(1, V.M + 1))):
        for p in range(1, N_PF + 1):
            x = t['r0'] + p - 1
            pname = M.pfs[p - 1]
            objs = [V.ST[(S.i, m)] for S in M.st if S.ok and S.pl_i == p and V.sel in (0, S.co_i) for m in months]
            o = agg(objs)
            ck.eq(f'{L} 平台{blk} {pname} 店铺数', B.v(DPL, 'C', x), sum(1 for S in V.stores if S.pl_i == p) if pname else '')
            for q, k in enumerate(keys):
                ck.eq(f'{L} 平台{blk} {pname} {k}', B.v(DPL, CL(report106.SC0 + q), x), metric(o, k) if pname else '',
                      1e-6 if k in ('gpr', 'cr') else 0.006)
    # ---------------- 月度利润
    r0 = ROWS['yd']['r0']
    for i, (k, lab) in enumerate(PL_LINES):
        for m in range(1, 13):
            want = sum(V.CO[(c, m)][k] for c in range(1, N_CO + 1) if V.sel in (0, c))
            ck.eq(f'{L} 月度利润 {lab} {m}月', B.v(YD, CL(1 + m), r0 + i), want)
        ck.eq(f'{L} 月度利润 {lab} 本年', B.v(YD, 'N', r0 + i),
              sum(V.CO[(c, m)][k] for c in range(1, N_CO + 1) if V.sel in (0, c) for m in range(1, V.M + 1)))
    # ---------------- 资产负债表
    for X in ('e', 's'):
        rows = ROWS['zc'][X]
        for key, x in rows.items():
            tot = 0
            for c in range(1, N_CO + 1):
                b = V.BS[(c, X)]
                want = {'fpos': max(0, b.fnet), 'fneg': max(0, -b.fnet), 'qpos': max(0, b.qnet), 'qneg': max(0, -b.qnet),
                        'ipos': max(0, b.inet), 'ineg': max(0, -b.inet), 'tle': xr(b.tl + b.te)}.get(key, b.get(key))
                ck.eq(f'{L} 资产负债表{X} {key} 公司{c}', B.v(ZC, co_cols[c - 1], x), want)
            if key not in ('ipos', 'ineg', 'ta', 'tl', 'te', 'tle', 'chk'):
                ck.eq(f'{L} 资产负债表{X} {key} 合计', B.v(ZC, 'J', x), tot_of(V, X, key))
        ck.eq(f'{L} 资产负债表{X} 核对 合计', B.v(ZC, 'J', rows['chk']), 0)
        net = sum(V.BS[(c, X)].inet for c in range(1, N_CO + 1))
        ck.eq(f'{L} 资产负债表{X} 内部往来合计（应收）', B.v(ZC, 'J', rows['ipos']), max(0, xr(net)))
        ck.eq(f'{L} 资产负债表{X} 内部往来合计（应付）', B.v(ZC, 'J', rows['ineg']), max(0, -xr(net)))
        ck.eq(f'{L} 资产负债表{X} 资产合计 合计', B.v(ZC, 'J', rows['ta']),
              sum(tot_of(V, X, k) for k in report106.BS_ASSET if k != 'ipos') + max(0, xr(net)))
    # ---------------- 进销存汇总
    x0 = ROWS['jxc']['list0']
    jkeys = [k for k, _ in report106.JXC_COLS]
    for j, o in enumerate(V.JXC):
        for q, k in enumerate(jkeys):
            want = {'qs': o.qs_, 'as': o.as_}.get(k, o.get(k))
            ck.eq(f'{L} 进销存 {o.whn}{o.catn} {k}', B.v(JXC, CL(2 + q), x0 + j), want, 1e-4 if k == 'ue' else 0.006)
    ck.eq(f'{L} 进销存 列表下一行', B.v(JXC, 'B', x0 + len(V.JXC)), '')
    for q, k in enumerate(jkeys):
        if k in ('whn', 'catn', 'unit', 'ue'):
            continue
        ck.eq(f'{L} 进销存 合计 {k}', B.v(JXC, CL(2 + q), 6), sum(o.get(k) for o in V.JXC))
    # ---------------- 平台对账
    p0 = ROWS['pdz']['list0']
    pkeys = [k for k, _ in report106.PDZ_COLS]
    for j, S in enumerate(stores):
        x = p0 + j
        o = V.ST[(S.i, V.M)]
        Rs, Rb, Re = V.R[S.i]
        b = M_dzinfo(M, V, S)
        want = dict(rb=Rb, due=o.rev - o.feex, settle=o.settle, re=Re, over=o.over, feex=o.feex, feebill=o.feebill, fdiff=o.feex - o.feebill,
                    wbe=V.bal[S.acc_i][2] if S.acc_i else '', wthe=b['wthe'], wdiff=b['wdiff'], sthe=b['sthe'], sdiff=b['sdiff'], stat=o.stat)
        ck.eq(f'{L} 平台对账 第{j + 1}家', B.v(PDZ, 'B', x), S.name)
        for q, k in enumerate(pkeys):
            ck.eq(f'{L} 平台对账 {S.name} {k}', B.v(PDZ, CL(5 + q), x), want[k])
        ck.true(f'{L} 平台对账 {S.name} 月初＋应结－结算＝月末', abs(Rb + o.rev - o.feex - o.settle - Re) < 0.006 or V.SM < 1)
    for q, k in enumerate(pkeys):
        if k in ('rb', 'due', 'settle', 're', 'over', 'feex', 'feebill', 'fdiff'):
            tot = {'rb': sum(V.R[S.i][1] for S in stores), 're': sum(V.R[S.i][2] for S in stores)}.get(k)
            if tot is None:
                o_ = [V.ST[(S.i, V.M)] for S in stores]
                tot = {'due': sum(o.rev - o.feex for o in o_), 'settle': sum(o.settle for o in o_), 'over': sum(o.over for o in o_),
                       'feex': sum(o.feex for o in o_), 'feebill': sum(o.feebill for o in o_), 'fdiff': sum(o.feex - o.feebill for o in o_)}[k]
            ck.eq(f'{L} 平台对账 合计 {k}', B.v(PDZ, CL(5 + q), 7), tot)
    m0 = ROWS['pdz']['m0']
    for j, S in enumerate(stores):
        for m in range(1, 13):
            ck.eq(f'{L} 平台对账 12个月 {S.name} {m}月', B.v(PDZ, CL(2 + m), m0 + j), V.ST[(S.i, m)].stat)
    d0 = ROWS['pdz']['d0']
    for j, z in enumerate(V.dzlist):
        if z.kind == 1:
            name, kind, c_ = M.accs[z.acc_i - 1], '账户', M.acc_co[z.acc_i - 1]
            co = M.cos[c_ - 1] if c_ else ''
        elif z.kind == 2:
            name, kind, c_ = M.st_names[z.s_i - 1], '待结算', M.st[z.s_i - 1].co_i
            co = M.cos[c_ - 1] if c_ else ''
        else:
            name, kind = M.pt_names[z.p_i - 1], '供应商'
            co = M.cos[z.co_i - 1] if z.co_i else '全部'
        for col, k, want in (('B', '对象', name), ('C', '类别', kind), ('D', '公司', co), ('E', '日期', z.du), ('F', '我方', z.ours),
                             ('G', '对方', z.theirs), ('H', '差额', z.diff)):
            ck.eq(f'{L} 平台对账③ 第{j + 1}行 {k}', B.v(PDZ, col, d0 + j), want)
    ck.eq(f'{L} 平台对账③ 下一行', B.v(PDZ, 'B', d0 + len(V.dzlist)), '')
    # ---------------- 店铺对账单
    if V.dstore:
        ck.eq(f'{L} 店铺对账单 期初', B.v(DPD, 'B', 5), V.dopen)
        ck.eq(f'{L} 店铺对账单 本期应结', B.v(DPD, 'D', 5), sum(N(o.due) for o in V.dlines))
        ck.eq(f'{L} 店铺对账单 本期结算', B.v(DPD, 'G', 5), sum(N(o.got) for o in V.dlines))
        ck.eq(f'{L} 店铺对账单 期末', B.v(DPD, 'I', 5), V.dlines[-1].bal if V.dlines else V.dopen)
        for j, o in enumerate(V.dlines):
            x = 7 + j
            for col, k in (('B', 'date'), ('C', 'kind'), ('D', 'memo'), ('E', 'net'), ('F', 'fee'), ('G', 'due'), ('H', 'got'), ('I', 'bal')):
                ck.eq(f'{L} 店铺对账单 第{j + 1}行 {k}', B.v(DPD, col, x), o.get(k))
        ck.eq(f'{L} 店铺对账单 下一行', B.v(DPD, 'B', 7 + len(V.dlines)), '')
    if V.gsup:
        ck.eq(f'{L} 供应商对账单 期初', B.v(GYD, 'B', 5), V.gopen)
        ck.eq(f'{L} 供应商对账单 本期采购', B.v(GYD, 'D', 5), sum(N(o.amt) for o in V.glines))
        ck.eq(f'{L} 供应商对账单 本期付款', B.v(GYD, 'G', 5), sum(N(o.pay) for o in V.glines))
        ck.eq(f'{L} 供应商对账单 期末', B.v(GYD, 'I', 5), V.glines[-1].bal if V.glines else V.gopen)
        for j, o in enumerate(V.glines):
            x = 7 + j
            for col, k in (('B', 'date'), ('C', 'kind'), ('D', 'co'), ('E', 'memo'), ('F', 'qty'), ('G', 'amt'), ('H', 'pay'), ('I', 'bal')):
                ck.eq(f'{L} 供应商对账单 第{j + 1}行 {k}', B.v(GYD, col, x), o.get(k))
        ck.eq(f'{L} 供应商对账单 下一行', B.v(GYD, 'B', 7 + len(V.glines)), '')
    # ---------------- 应付供应商
    y0 = ROWS['yf']['list0']
    for j, o in enumerate(V.parties):
        x = y0 + j
        for col, k in (('B', 'name'), ('D', 'apb'), ('E', 'purm'), ('F', 'paym'), ('G', 'ape'), ('H', 'aps'), ('I', 'pury'), ('J', 'payy'),
                       ('K', 'ld'), ('L', 'lthe'), ('M', 'ldiff'), ('N', 'ninv')):
            want = o.get(k)
            if k == 'ld' and not want:
                want = ''
            ck.eq(f'{L} 应付供应商 {o.name} {k}', B.v(YF, col, x), want)
        ck.true(f'{L} 应付供应商 {o.name} 月初＋采购－付款＝月末', abs(o.apb + o.purm - o.paym - o.ape) < 0.006)
    ck.eq(f'{L} 应付供应商 下一行', B.v(YF, 'B', y0 + len(V.parties)), '')
    ck.eq(f'{L} 应付供应商 合计月末', B.v(YF, 'G', 6), sum(o.ape for o in V.parties))
    # ---------------- 费用分析
    fy = ROWS['fy']
    for i, k in enumerate(report106.FY_ITEMS):
        sg = -1 if k in ('pinc', 'oinc') else 1
        for c in range(1, N_CO + 1):
            ck.eq(f'{L} 费用分析 {k} 公司{c}', B.v(FYF, co_cols[c - 1], fy['r0'] + i), sg * sum(V.CO[(c, m)][k] for m in range(1, V.M + 1)))
        ck.eq(f'{L} 费用分析 {k} 本月合计', B.v(FYF, 'K', fy['r0'] + i), sg * sum(V.CO[(c, V.M)][k] for c in range(1, N_CO + 1)))
    for c in range(1, N_CO + 1):
        x = fy['c0'] + c - 1
        for col, k, months in (('B', 'common', [V.M]), ('C', 'salloc', [V.M]), ('D', 'unalloc', [V.M]), ('E', 'common', range(1, V.M + 1)),
                               ('F', 'salloc', range(1, V.M + 1)), ('G', 'unalloc', range(1, V.M + 1))):
            want = sum(V.CO[(c, m)][k] for m in months) if M.cos[c - 1] else ''
            ck.eq(f'{L} 费用分析② 公司{c} {k}', B.v(FYF, col, x), want)
    for j, S in enumerate(stores):
        x = fy['s0'] + j
        o = V.ST[(S.i, V.M)]
        ck.eq(f'{L} 费用分析③ {S.name} 比例', B.v(FYF, 'E', x), o.share, 1e-6)
        ck.eq(f'{L} 费用分析③ {S.name} 本月分摊', B.v(FYF, 'F', x), o.alloc)
        ck.eq(f'{L} 费用分析③ {S.name} 本年分摊', B.v(FYF, 'G', x), sum(V.ST[(S.i, m)].alloc for m in range(1, V.M + 1)))
    cats = []
    for jj in range(1, N_CAT + 1):
        if not M.cats[jj - 1]:
            continue
        yr = [z for z in M.zj if z.cat_i == jj and V.sel in (0, z.gco_i) and V.y0 <= z.mi <= V.e and z.mi >= 1]
        if yr:
            mo = [z for z in M.zj if z.cat_i == jj and V.sel in (0, z.gco_i) and z.mi == V.bm and V.bm > 0]
            cats.append((M.cats[jj - 1], sum(z.net for z in mo if z.net > 0), -sum(z.net for z in mo if z.net < 0),
                         sum(z.net for z in yr if z.net > 0), -sum(z.net for z in yr if z.net < 0), len(yr)))
    for j, (name, a, b, c_, d_, n) in enumerate(cats):
        x = fy['cat0'] + j
        for col, want in (('A', name), ('C', a), ('D', b), ('E', c_), ('F', d_), ('G', n)):
            ck.eq(f'{L} 费用分析④ {name} {col}', B.v(FYF, col, x), want)
    ck.eq(f'{L} 费用分析④ 下一行', B.v(FYF, 'A', fy['cat0'] + len(cats)), '')
    # ---------------- 资金汇总
    z0 = ROWS['zb']['list0']
    for j, a in enumerate(V.accts):
        x = z0 + j
        mo = [z for z in M.zj if V.bm > 0 and z.mi == V.bm]
        inc = sum(z.net for z in mo if z.acc_i == a and z.eff != 10 and z.net > 0)
        out = -sum(z.net for z in mo if z.acc_i == a and z.eff != 10 and z.net < 0)
        tin = sum(z.net for z in mo if z.acc_i == a and z.eff == 10 and z.net > 0) - sum(z.net for z in mo if z.peer_i == a and z.eff == 10 and z.net < 0)
        tout = -sum(z.net for z in mo if z.acc_i == a and z.eff == 10 and z.net < 0) + sum(z.net for z in mo if z.peer_i == a and z.eff == 10 and z.net > 0)
        bill = sum(N(z.wchg) for z in M.zd if z.acc_i == a and z.mi == V.bm and V.bm > 0)
        bs, bb, be = V.bal[a]
        ds = [z for z in M.dz if z.acc_i == a and z.kind == 1 and z.ok and z.du <= V.mend]
        ld = max((z.du for z in ds), default=0)
        same = [z for z in ds if z.du == ld]
        for col, want in (('B', M.accs[a - 1]), ('E', bb), ('F', inc), ('G', out), ('H', tin), ('I', tout), ('J', bill), ('K', be), ('L', bs),
                          ('M', ld or ''), ('N', sum(z.theirs for z in same) / len(same) if same else ''),
                          ('O', sum(z.diff for z in same) / len(same) if same else '')):
            ck.eq(f'{L} 资金汇总 {M.accs[a - 1]} {col}', B.v(ZB, col, x), want)
        ck.true(f'{L} 资金汇总 {M.accs[a - 1]} 月初＋收－支＋转入－转出＋账单＝月末', abs(bb + inc - out + tin - tout + bill - be) < 0.006)
    ck.eq(f'{L} 资金汇总 下一行', B.v(ZB, 'B', z0 + len(V.accts)), '')
    ck.eq(f'{L} 资金汇总 合计月末', B.v(ZB, 'K', 6), sum(V.bal[a][2] for a in V.accts))
    for c in range(1, N_CO + 1):
        x = ROWS['zb']['c0'] + c - 1
        accs = [a for a in V.bal if M.acc_co[a - 1] == c]
        ck.eq(f'{L} 资金汇总 按公司{c} 名称', B.v(ZB, 'B', x), M.cos[c - 1] or '')
        ck.eq(f'{L} 资金汇总 按公司{c} 月初', B.v(ZB, 'E', x), sum(V.bal[a][1] for a in accs) if M.cos[c - 1] else '')
        ck.eq(f'{L} 资金汇总 按公司{c} 月末', B.v(ZB, 'K', x), sum(V.bal[a][2] for a in accs) if M.cos[c - 1] else '')
    # ---------------- 发票汇总
    fph = ROWS['fph']
    for c in range(1, N_CO + 1):
        x = fph['c0'] + c - 1
        fs = [f for f in M.fp if f.ok and f.co_i == c]
        yr = lambda d_i: [f for f in fs if f.d_i == d_i and V.y0 <= f.mi <= V.e]
        if not M.cos[c - 1]:
            ck.eq(f'{L} 发票汇总 公司{c} 空', B.v(FPH, 'B', x), '')
            continue
        rev = sum(V.CO[(c, m)].rev for m in range(1, V.M + 1))
        want = dict(B=sum(f.tot for f in fs if f.d_i == 1 and f.mi == V.bm), C=sum(f.tot for f in fs if f.d_i == 2 and f.mi == V.bm),
                    D=sum(N(f.get('amt')) for f in yr(1)), E=sum(N(f.get('tax')) for f in yr(1)), F=sum(f.tot for f in yr(1)),
                    G=sum(N(f.get('amt')) for f in yr(2)), H=sum(N(f.get('tax')) for f in yr(2)), I=sum(f.tot for f in yr(2)), J=rev)
        want['K'] = xr(want['J'] - want['F'])
        for col, v in want.items():
            ck.eq(f'{L} 发票汇总 公司{c} {col}', B.v(FPH, col, x), v)
    for m in range(1, 13):
        g = V.YM0 + m - 1
        fs = [f for f in M.fp if f.ok and V.sel in (0, f.co_i) and f.mi == g]
        rev = sum(V.CO[(c, m)].rev for c in range(1, N_CO + 1) if V.sel in (0, c))
        x = fph['m0'] + m - 1
        for col, v in (('B', sum(f.tot for f in fs if f.d_i == 1)), ('C', sum(N(f.get('tax')) for f in fs if f.d_i == 1)),
                       ('D', sum(f.tot for f in fs if f.d_i == 2)), ('E', sum(N(f.get('tax')) for f in fs if f.d_i == 2)), ('F', rev)):
            ck.eq(f'{L} 发票汇总 {m}月 {col}', B.v(FPH, col, x), v)
        ck.eq(f'{L} 发票汇总 {m}月 没开票', B.v(FPH, 'G', x), xr(rev - sum(f.tot for f in fs if f.d_i == 1)))
    for j, o in enumerate(V.pinv):
        x = fph['s0'] + j
        for col, k in (('B', 'name'), ('C', 'npur'), ('D', 'ivd'), ('E', 'ninv')):
            ck.eq(f'{L} 发票汇总③ {o.name} {k}', B.v(FPH, col, x), o.get(k))
    ck.eq(f'{L} 发票汇总③ 下一行', B.v(FPH, 'B', fph['s0'] + len(V.pinv)), '')
    # ---------------- 首页
    ck.eq(f'{L} 首页 期间', B.v(HOME, 'G', 4), f'期间：{V.Y}年{V.M}月\u3000' + (M.cos[V.sel - 1] if V.sel else '全部公司'))
    h0 = ROWS['home_left']
    for colx, months in (('B', [V.M]), ('C', range(1, V.M + 1))):
        s = lambda k: sum(V.CO[(c, m)][k] for c in range(1, N_CO + 1) if V.sel in (0, c) for m in months)
        rev = s('rev')
        vals = [rev, s('cogs'), s('gp'), s('gp') / rev if abs(rev) >= 0.005 else '',
                s('fee') + s('ad') + s('ship') + s('sfee') + s('pen') - s('pinc'), s('contrib'), s('contrib') - s('np'), s('np'),
                s('np') / rev if abs(rev) >= 0.005 else '']
        for i, v in enumerate(vals):
            ck.eq(f'{L} 首页① 第{i + 1}行 {colx}', B.v(HOME, colx, h0 + i), v, 1e-6 if i in (3, 8) else 0.006)
    keys = ['cash', 'rp', 'over', 'dep', 'inv', 'app', 'apn', 'loan', 'qnet']
    for i, k in enumerate(keys):
        if k == 'over':
            want = sum(V.ST[(S.i, V.M)].over for S in M.st if S.ok and V.sel in (0, S.co_i))
        else:
            want = sum(V.BS[(c, 'e')][k] for c in range(1, N_CO + 1) if V.sel in (0, c))
        ck.eq(f'{L} 首页② {k}', B.v(HOME, 'F', h0 + i), want)
    for i, st in enumerate(report106.STATS):
        ck.eq(f'{L} 首页③ {st}', B.v(HOME, 'B', ROWS['home_stat'] + i),
              sum(1 for S in M.st if S.ok and V.sel in (0, S.co_i) and V.ST[(S.i, V.M)].stat == st))
    tips = {JC + '公司': M.co_tips, JC + '账户': M.acc_tips, DP: [S.tip for S in M.st], DW: [p.tip for p in M.pt], XS: [o.tip for o in M.xs],
            ZD: [o.tip for o in M.zd], CG: [o.tip for o in M.cg], KC: [o.tip for o in M.kc], ZJ: [o.tip for o in M.zj], DZ: [o.tip for o in M.dz],
            QC: [o.tip for o in M.qc], FP: [o.tip for o in M.fp]}
    for i, (lab, sh, cl, r0_, r1_) in enumerate(report106.ENTRY_TIPS):
        key = sh + ('公司' if lab.endswith('（公司）') else '账户' if lab.endswith('（资金账户）') else '') if sh == JC else sh
        tl = tips.get(key, [])
        ck.eq(f'{L} 首页④ {lab} 红字', B.v(HOME, 'D', ROWS['home_tips'] + i), sum(1 for t in tl if red(t)))
        ck.eq(f'{L} 首页④ {lab} 注意', B.v(HOME, 'E', ROWS['home_tips'] + i), sum(1 for t in tl if tx(t).startswith('注意')))
    c0 = ROWS['home_chk']
    ck.true(f'{L} 首页⑤ 资产负债表都平：{B.v(HOME, "B", c0)}', tx(B.v(HOME, 'B', c0)).startswith('✔'))
    ck.true(f'{L} 首页⑤ 内部往来是 0：{B.v(HOME, "B", c0 + 1)}', tx(B.v(HOME, 'B', c0 + 1)).startswith('✔'))
    ck.eq(f'{L} 首页⑤ 组合个数', B.v(HOME, 'B', c0 + 2), f'✔ 用了 {len(M.pairs)} 个')
    neg = sum(1 for pc in M.pairs if M.inv_at(pc, V.e, 'q') < -1e-6)
    ck.eq(f'{L} 首页⑤ 负库存', B.v(HOME, 'B', c0 + 3), '✔ 没有' if neg == 0 else f'✘ {neg} 个（看【进销存汇总】红字）')
    qn = sum(V.BS[(c, 'e')].qnet for c in range(1, N_CO + 1))
    ck.eq(f'{L} 首页⑤ 待查', B.v(HOME, 'B', c0 + 4), '✔ 没有' if abs(qn) < 0.005 else f'✘ {qn:,.2f}（看资金台帐红字）')


def tot_of(V, X, key):
    out = 0
    for c in range(1, N_CO + 1):
        b = V.BS[(c, X)]
        out += {'fpos': max(0, b.fnet), 'fneg': max(0, -b.fnet), 'qpos': max(0, b.qnet), 'qneg': max(0, -b.qnet)}.get(key, b.get(key))
    return out


def M_dzinfo(M, V, S):
    """平台对账: latest 对账登记 of the store's wallet / 待结算 in the 首页 month"""
    out = {}
    for kind, key, match in ((1, 'w', lambda z: S.acc_i and z.acc_i == S.acc_i), (2, 's', lambda z: z.s_i == S.i)):
        rows = [z for z in M.dz if z.kind == kind and match(z) and V.bm > 0 and z.mi == V.bm]
        if not rows or not S.ok:
            out[key + 'the'] = out[key + 'diff'] = ''
            continue
        ld = max(z.du for z in rows)
        same = [z for z in rows if z.du == ld]
        out[key + 'the'] = sum(z.theirs for z in same) / len(same)
        out[key + 'diff'] = sum(z.diff for z in same) / len(same)
    return out


# ============================================================================= run
def main():
    recalc, outdir = sys.argv[1], sys.argv[2]
    T.CLEAN[0] = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    M0 = tmodel106.Model()
    theirs = [o.theirs for o in M0.dz]
    if '--pair' in sys.argv:
        view = VIEWS[0]
        info = build106.main(outdir, recalc, fill=fill_for(view, theirs), fill_report=fill_report_for(view))
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return 0
    ck = Check()
    if '--reuse' not in sys.argv:
        for k, view in enumerate(VIEWS):
            path = os.path.join(outdir, f'test106_v{k + 1}.xlsx')
            info = build106.recalc_merged(path, recalc, fill_for(view, theirs), fill_report_for(view))
            print(view['label'], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
            ck.eq(f'{view["label"]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report106.build_report(wb, ext=False)              # ROWS
    sheets = ENTRY_SHEETS[1:-1] + [HOME, LR, DPL, YD, ZC, JXC, PDZ, DPD, YF, GYD, FYF, ZB, FPH]
    for k, view in enumerate(VIEWS):
        M = tmodel106.Model(view.get('alloc'))
        B = Book(grab(os.path.join(outdir, f'test106_v{k + 1}.xlsx'), sheets))
        if k == 0:
            check_entry(M, B, ck)
        V = M.view(view.get('year'), view.get('month'), view.get('company'), view.get('dstore'), view.get('dfrom'), view.get('dto'),
                   view.get('gsup'), view.get('gco'), view.get('gfrom'), view.get('gto'))
        check_view(M, V, B, ck, view['label'])
    ck.report('A106 test' + (' (--clean)' if T.CLEAN[0] else ''))
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
