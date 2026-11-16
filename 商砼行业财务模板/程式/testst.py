"""Synthetic test of the 商砼 books: the made-up books of tdatast (开账 2025-10-01, 2025-10 .. 2026-03) are written into the entry book,
the merged copy (entry + report sheets) is recalculated in LibreOffice for three looks of the 首页, and every auto column / 问题提示 of
the entry book and every figure of the report book is compared with tmodelst + tviewst (an independent Python model):
  1. 首页空着 (2026年3月), 客户对账单选城南花园（期间空着＝选的月份）, 供应商对账单选华新水泥;
  2. 2025年12月, 客户对账单选城南花园 2025-10-01～12-31, 项目毛利、运距、车辆看本年;
  3. 2026年2月, 运输成本按方量分, 客户对账单选乙地产公司（全部工地）2025-11-01～2026-02-28, 供应商对账单选河砂石料场 2025-12-01～2026-03-31.
usage: testst.py <recalc.py> <输出资料夹> [--reuse] [--clean] [--entry]
       testst.py <recalc.py> <输出资料夹> --pair [--clean] [--merged <合并验算档>]   the two linked books with these data (= 示范)
       ST_VIEWS=1,3 only those looks."""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CLT
from layoutst import *
import tdatast as T
import tmodelst
from tmodelst import tx, N, isnum, r2
import tviewst
import rbasest as RB
import buildst

D = dt.date
VIEWS = [
    dict(label='首页空着（2026年3月）', kdz=dict(proj='城南花园'), gdz=dict(sup='华新水泥')),
    dict(label='2025年12月', year=2025, month=12, kdz=dict(proj='城南花园', start=D(2025, 10, 1), end=D(2025, 12, 31)),
         gdz=dict(sup='外加剂厂'), per='本年'),
    dict(label='2026年2月（运输按方量分）', year=2026, month=2, tr_basis='方量',
         kdz=dict(cust='乙地产公司', start=D(2025, 11, 1), end=D(2026, 2, 28)), gdz=dict(sup='河砂石料场', start=D(2025, 12, 1), end=D(2026, 3, 31))),
]


def fill_for(view):
    def f(wb):
        T.fill_entry(wb, tr_basis=view.get('tr_basis'))
    return f


def fill_report_for(view):
    def f(wb):
        h = wb[RB.HOME]
        h['B4'] = view.get('year')
        h['D4'] = view.get('month')
        k = wb[RB.KDZ]
        kd = view.get('kdz', {})
        k['B3'], k['D3'], k['F3'], k['H3'] = kd.get('proj'), kd.get('cust'), kd.get('start'), kd.get('end')
        g = wb[RB.GDZ]
        gd = view.get('gdz', {})
        g['B3'], g['F3'], g['H3'] = gd.get('sup'), gd.get('start'), gd.get('end')
        for sh in (RB.XMM, RB.YJ, RB.CLF):
            wb[sh]['B3'] = view.get('per')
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


# ============================================================================= entry book
def check_entry(M, B, ck):
    for a, row in enumerate(M.acc_rows, 1):
        r = ACC0 + a - 1
        ck.eq(f'账户余额 {row[0]}', B.v(JC, ACCc['bal'], r), M.acc_bal[a - 1])
        ck.eq(f'账户提示 {row[0]}', B.v(JC, ACCc['tip'], r), M.acc_tips[a - 1])
    for i in range(N_CAT):
        ck.eq(f'类别提示 {i + 1}', B.v(JC, CATc['tip'], CAT0 + i), '')
    for i in range(N_PM):
        ck.eq(f'泵送提示 {i + 1}', B.v(JC, PMc['tip'], PM0 + i), '')
    ck.eq('基础资料 设置提示', B.v(JC, 'A', max(SET.values()) + 1), '')
    for i, x in enumerate(M.dw):
        r = R0 + i
        ck.eq(f'往来单位 {x.name} 货款', B.v(DW, DWc['h'], r), x.h)
        ck.eq(f'往来单位 {x.name} 其他', B.v(DW, DWc['o'], r), x.o)
        ck.eq(f'往来单位 {x.name} 提示', B.v(DW, DWc['tip'], r), x.tip)
    for i, x in enumerate(M.xm):
        r = R0 + i
        for k in ('over', 'vol', 'rev', 'got', 'bal', 'rate', 'tip'):
            ck.eq(f'工程项目 {x.name} {k}', B.v(XM, XMc[k], r), x[k])
        for k in ('ok', 'cust_i', 'km_u', 'over_u', 'ratio_u', 'days_u', 'state_i'):
            ck.eq(f'工程项目 {x.name} ({k})', B.v(XM, XMc[k], r), x[k])
    for x in M.jg:
        r = R0 + x.i - 1
        for k in ('ok', 'x', 'o', 'key', 'dup', 'tip'):
            ck.eq(f'价格表 第{r}行 {k}', B.v(JG, JGc[k], r), x[k])
    for j, x in enumerate(M.ml, 1):
        r = R0 + j - 1
        for k in ('ok', 'kg', 'conv_u', 'tip'):
            ck.eq(f'原材料 {x.name} {k}', B.v(ML, MLc[k], r), x[k])
    for g, x in enumerate(M.pb, 1):
        r = R0 + g - 1
        for k in ('ok', 'tot', 'cnt', 'tip'):
            ck.eq(f'配合比 {x.name} {k}', B.v(PB, PBc[k], r), x[k])
    for s, j in enumerate(M.slot_j):
        ck.eq(f'配合比 材料栏{s + 1}', B.v(PB, PBc[f'm{s + 1}'], PB_IDX), j)
    for i, x in enumerate(M.cl):
        ck.eq(f'车辆 {x.no} 提示', B.v(CLV, CLc['tip'], R0 + i), x.tip)
        ck.eq(f'车辆 {x.no} 有效', B.v(CLV, CLc['ok'], R0 + i), x.ok)
    for i, x in enumerate(M.yg):
        ck.eq(f'员工 {x.name} 有效', B.v(YG, YGc['ok'], R0 + i), x.ok)
        ck.eq(f'员工 {x.name} 提示', B.v(YG, YGc['tip'], R0 + i), '')
    for i, a in enumerate(M.fa, 1):
        r = R0 + i - 1
        for key in ('mdep', 'accum', 'ok', 'base', 's1', 'n', 'last', 'adj', 'end', 'cumd', 'veh_i'):
            ck.eq(f'固定资产 {a.no} {key}', B.v(GZC, GDc[key], r), a[key])
        ck.eq(f'固定资产 {a.no} 提示', B.v(GZC, GDc['tip'], r), '')
    for i, a in enumerate(M.txs, 1):
        r = R0 + i - 1
        for key in ('mamt', 'left', 'ok', 'base', 'n', 'last', 'adj'):
            ck.eq(f'长期待摊 {a.no} {key}', B.v(TX, TXc[key], r), a[key])
    for x in M.fh:
        r = x.r
        for k, want in (('svol', x.svol_v), ('km', x.km_v), ('price', x.price_v), ('over', x.over_v), ('pprice', x.pprice_v),
                        ('amt', x.amt_v)):
            ck.eq(f'发货 第{r}行 {k}', B.v(FH, FHc[k], r), want)
        for k in ('tip', 'ok', 'mi', 'x', 'c', 'p', 'pm', 'rv1', 'rv2', 'rv3', 'rv4', 'fk', 'pv', 'pkm', 'xm', 'cm', 'sk'):
            ck.eq(f'发货 第{r}行 {k}', B.v(FH, FHc[k], r), x[k])
    for x in M.cg:
        r = x.r
        ck.eq(f'采购 第{r}行 结算数量', B.v(CG, CGc['sqty'], r), x.sqty_v)
        ck.eq(f'采购 第{r}行 金额', B.v(CG, CGc['amt'], r), x.amt_v)
        for k in ('tip', 'ok', 'mi', 'j', 'sp', 'pk', 'unit', 'qx', 'sk'):
            ck.eq(f'采购 第{r}行 {k}', B.v(CG, CGc[k], r), x[k])
    for x in M.pdr:
        for k in ('tip', 'ok', 'pk', 'unit'):
            ck.eq(f'盘点 第{x.r}行 {k}', B.v(PD, PDc[k], x.r), x[k])
    for x in M.cy:
        ck.eq(f'车辆月报 第{x.r}行 司机', B.v(CY, CYc['drv'], x.r), x.drv_v)
        for k in ('tip', 'ok', 'piece', 'vm', 'em'):
            ck.eq(f'车辆月报 第{x.r}行 {k}', B.v(CY, CYc[k], x.r), x[k])
    for x in M.gz:
        for key in ('use', 'base', 'allow', 'piece', 'gross', 'soc_p', 'tax', 'net', 'soc_c', 'tip', 'ok', 'cost', 'wh'):
            ck.eq(f'工资 第{x.r}行 {key}', B.v(GZ, GZc[key], x.r), x[key])
    for x in M.zj:
        for key in ('party', 'cat', 'bal', 'tip', 'eff', 'net', 'amt', 'ot', 'hu', 'dx', 'vk', 'onk', 'gk', 'sk'):
            ck.eq(f'资金流水 第{x.r}行 {key}', B.v(ZJ, ZJc[key], x.r), x[key])
    for x in M.fy:
        for key in ('mamt', 'tip', 'ok', 'ae', 'mamt_u', 'lamt', 's', 'e', 'ot', 'dx', 'sk'):
            ck.eq(f'费用登记 第{x.r}行 {key}', B.v(FY, FYc[key], x.r), x[key])
    for x in M.tz:
        for key in ('tip', 'ok', 'ar', 'rv', 'off', 'ap', 'c', 'sk'):
            ck.eq(f'应收调整 第{x.r}行 {key}', B.v(TZ, TZc[key], x.r), x[key])


# ============================================================================= report book
def check_report(M, B, ck, view):
    V = tviewst.View(M, view)
    from ledgerst import YD, FD, MB, MR, mr_row, PV0, PU0, pcol
    from ledgerst2 import XS, WS, ZS, ZH, CV
    # 月度底稿 every column
    for m in range(1, N_MON + 1):
        rr = RB.D0 + m - 1
        for k, col_ in YD.items():
            if k in ('ms', 'me', 'act', 'm'):
                continue
            ck.eq(f'月度底稿 {m} {k}', B.v(RB.YDD, col_, rr), V.yd[m][k])
    # 配比底稿
    for g in range(1, len(M.pb) + 1):
        rr = RB.D0 + g - 1
        for m in range(1, min(N_MON, M.last_m + 1) + 1):
            ck.eq(f'配比 V {g} {m}', B.v(RB.PBD, pcol(PV0, m), rr), V.V[(g, m)])
            ck.eq(f'配比 U {g} {m}', B.v(RB.PBD, pcol(PU0, m), rr), V.U[(g, m)])
    # 物料底稿 C 区
    for j in V.mat:
        for m in range(1, N_MON + 1):
            rr = mr_row(j, m)
            d = V.mat[j][m]
            for k in ('qp', 'ap', 'qt', 'u', 'ct', 'ql', 'cl', 'q1', 'a1'):
                ck.eq(f'物料 {M.ml[j - 1].name} {m} {k}', B.v(RB.WLD, MR[k], rr), d[k])
    # 发货底稿
    for f in M.fh:
        rr = RB.D0 + f.i - 1
        for k in ('mc', 'ls', 'pr', 'tr', 'pu', 'basis'):
            ck.eq(f'发货底稿 第{f.r}行 {k}', B.v(RB.FHD, FD[k], rr), f[k])
    # 利润表
    for k, lab in RB.PL_LINES:
        rr = RB.ROWS[f'lr_{k}']
        ck.eq(f'利润表 {lab} 本月', B.v(RB.LR, 'B', rr), V.now_of(k))
        ck.eq(f'利润表 {lab} 本年', B.v(RB.LR, 'C', rr), V.year_of(k))
        for i in range(1, 13):
            ck.eq(f'利润表 {lab} {i}月', B.v(RB.LR, CLT(3 + i), rr), V.mon_of(k, i))
    # 资产负债表
    bs = V.balance_sheet()
    from reportst import BS_ROWS
    for col_, which in (('B', 'e'), ('C', 's'), ('D', '0')):
        for k, lab in BS_ROWS:
            if k in ('h', 'h2', 'h3'):
                continue
            ck.eq(f'资产负债表 {lab} {which}', B.v(RB.ZC, col_, RB.ROWS[f'zc_{k}']), bs[which][k])
        ck.eq(f'资产负债表 核对 {which} = 0', B.v(RB.ZC, col_, RB.ROWS['zc_chk']), 0)
    # 项目底稿 + 项目毛利
    for i, r in V.xmd.items():
        rr = RB.D0 + i - 1
        if not r.ok:
            ck.eq(f'项目底稿 {i} 列', B.v(RB.XMD, XS['act'], rr), 0)
            continue
        for k in ('vm', 'am', 'revm', 'mcm', 'lsm', 'prm', 'trm', 'pum', 'd1m', 'd2m', 'gpm', 'vy', 'ay', 'revy', 'mcy', 'gpy', 'npy',
                  'ars', 'are', 'b1', 'b2', 'b3', 'b4', 'b5', 'due', 'od', 'olim', 'rate', 'act', 'gotm', 'goty'):
            ck.eq(f'项目底稿 {r.name} {k}', B.v(RB.XMD, XS[k], rr), r[k])
    per = 'y' if view.get('per') == '本年' else 'm'
    listed = [r for i, r in sorted(V.xmd.items()) if r.ok and r.act]
    L0 = RB.ROWS['xmm_list']
    cols = ['v', 'sv', 'rev', 'mc', 'ls', 'pr', 'tr', 'pu', 'd1', 'gp']
    for k, r in enumerate(listed):
        rr = L0 + k
        ck.eq(f'项目毛利 {r.name} 名称', B.v(RB.XMM, 'A', rr), r.name)
        for j, c in enumerate(cols):
            ck.eq(f'项目毛利 {r.name} {c}', B.v(RB.XMM, CLT(3 + j), rr), r[c + per])
        ck.eq(f'项目毛利 {r.name} 项目利润', B.v(RB.XMM, 'R', rr), r['np' + per])
    ck.eq('项目毛利 下一行空', B.v(RB.XMM, 'A', L0 + len(listed)), '')
    ck.eq('项目毛利 核对 = 0', B.v(RB.XMM, 'L', RB.ROWS['xmm_chk']), 0)
    # 应收账款
    L0 = RB.ROWS['ys_list']
    for k, r in enumerate(listed):
        rr = L0 + k
        for col_, key in (('A', 'name'), ('C', 'are'), ('D', 'b1'), ('E', 'b2'), ('F', 'b3'), ('G', 'b4'), ('H', 'b5'), ('J', 'od'),
                          ('L', 'olim'), ('N', 'am'), ('O', 'gotm'), ('P', 'goty')):
            ck.eq(f'应收账款 {r.name} {key}', B.v(RB.YS, col_, rr), r[key])
    units = [V.unit(j) for j in range(1, len(M.dw) + 1)]
    custs = [u for u in units if u.actc]
    L0 = RB.ROWS['ys_cust']
    for k, u in enumerate(custs):
        rr = L0 + k
        for col_, key in (('A', 'name'), ('B', 'hs'), ('C', 'billy'), ('D', 'adjy'), ('E', 'goty'), ('F', 'he'), ('G', 'billm'), ('H', 'gotm')):
            ck.eq(f'应收账款 客户 {u.name} {key}', B.v(RB.YS, col_, rr), u[key])
    # 往来底稿
    for j, u in enumerate(units, 1):
        rr = RB.D0 + j - 1
        for k in ('h0', 'hs', 'he', 'os', 'oe', 'actc', 'acts'):
            ck.eq(f'往来底稿 {u.name} {k}', B.v(RB.WLG, WS[k], rr), u[k])
    # 应付账款
    sups = [u for u in units if u.acts]
    L0 = RB.ROWS['yf_list']
    for k, u in enumerate(sups):
        rr = L0 + k
        for col_, val in (('A', u.name), ('C', -u.hs), ('D', u.buyy), ('E', u.payy), ('F', u.offy), ('G', -u.he), ('H', u.buym),
                          ('I', u.paym), ('J', u.offm), ('K', u.oe)):
            ck.eq(f'应付账款 {u.name} {col_}', B.v(RB.YF, col_, rr), val)
    # 资产底稿
    nfa = 0
    for a in V.assets():
        rr = RB.D0 + (nfa if a.src == 1 else N_GZC + nfa - len(M.fa))
        nfa += 1
        for k in ('acc0', 'accs', 'acce', 'in0', 'ins', 'ine', 'depm', 'depy', 'act'):
            ck.eq(f'资产底稿 {a.no} {k}', B.v(RB.ZCD, ZS[k], rr), a[k])
    # 账户底稿
    for a in range(1, len(M.acc_rows) + 1):
        rr = RB.D0 + a - 1
        ck.eq(f'账户底稿 {a} 月末', B.v(RB.ZHD, ZH['be'], rr), M.acc_balance(a, V.end))
        ck.eq(f'账户底稿 {a} 年初', B.v(RB.ZHD, ZH['bs'], rr), M.acc_balance(a, V.ystart))
    check_lists(M, V, B, ck, view)


def check_lists(M, V, B, ck, view):
    """方量统计、单方成本、运距分析、原材料进销存、车辆分析、工资汇总、折旧摊销、资金汇总、对账单、首页"""
    # 方量统计 ①
    rows = RB.ROWS
    for k in ('TR', 'V', 'SV', 'PV', 'RV1', 'RV2', 'RV3', 'RV4'):
        rr = rows[f'fl_{k}']
        ck.eq(f'方量统计 {k} 本月', B.v(RB.FL, 'B', rr), V.now_of(k))
        ck.eq(f'方量统计 {k} 本年', B.v(RB.FL, 'C', rr), V.year_of(k))
        for i in range(1, 13):
            ck.eq(f'方量统计 {k} {i}月', B.v(RB.FL, CLT(3 + i), rr), V.mon_of(k, i))
    # 方量统计 ② 强度等级
    L0 = rows['fl_grade']
    listed = []
    for g, x in enumerate(M.pb, 1):
        if x.ok and sum(V.V[(g, m)] for m in range(V.yfrom, V.end + 1)) != 0:
            listed.append(g)
    for k, g in enumerate(listed):
        rr = L0 + k
        vm = sum(N(f.vol) for f in M.fh if f.ok and f.p == g and f.mi == V.now)
        am = sum(N(f.amt_v) for f in M.fh if f.ok and f.p == g and f.mi == V.now)
        vy = sum(N(f.vol) for f in M.fh if f.ok and f.p == g and V.in_year(f.mi))
        ay = sum(N(f.amt_v) for f in M.fh if f.ok and f.p == g and V.in_year(f.mi))
        my = sum(V.V[(g, m)] * V.U[(g, m)] for m in range(V.yfrom, V.end + 1))
        ck.eq(f'方量统计 等级 {M.pb[g - 1].name}', B.v(RB.FL, 'A', rr), M.pb[g - 1].name)
        ck.eq(f'方量统计 等级 {M.pb[g - 1].name} 本月方量', B.v(RB.FL, 'B', rr), vm)
        ck.eq(f'方量统计 等级 {M.pb[g - 1].name} 本月金额', B.v(RB.FL, 'C', rr), am)
        ck.eq(f'方量统计 等级 {M.pb[g - 1].name} 本月单方材料', B.v(RB.FL, 'E', rr), V.U[(g, V.now)] if V.now >= 1 else 0)
        ck.eq(f'方量统计 等级 {M.pb[g - 1].name} 本年方量', B.v(RB.FL, 'G', rr), vy)
        ck.eq(f'方量统计 等级 {M.pb[g - 1].name} 本年金额', B.v(RB.FL, 'H', rr), ay)
        ck.eq(f'方量统计 等级 {M.pb[g - 1].name} 本年单方材料', B.v(RB.FL, 'J', rr), my / vy if vy else '')
    ck.eq('方量统计 等级 下一行空', B.v(RB.FL, 'A', L0 + len(listed)), '')
    # 单方成本 ②
    r0 = rows['df_nat']
    for n in range(1, N_NAT + 2):
        rr = r0 + n - 1
        for c in range(1, 6):
            want = V.now_of(f'K{c}{n}') if n <= N_NAT else V.now_of(f'CC{c}')
            ck.eq(f'单方成本 性质{n} 中心{c}', B.v(RB.DF, CLT(1 + c), rr), want)
    # 运距分析
    per = view.get('per') == '本年'
    sel = (lambda mi: V.in_year(mi)) if per else (lambda mi: mi == V.now)
    bands = [-1e9] + V.M.bands + [1e9]
    cols = RB.ROWS['yj_cols']
    for b in range(5):
        lo, hi = bands[b], bands[b + 1]
        fh = [f for f in M.fh if f.ok and sel(f.mi) and lo < N(f.km_v) <= hi]
        rr = RB.ROWS['yj_rows'] + b
        for k, want in (('vol', sum(N(f.vol) for f in fh)), ('fk', sum(f.fk for f in fh)), ('rev', sum(N(f.amt_v) for f in fh)),
                        ('over', sum(f.rv3 for f in fh)), ('mc', sum(f.mc for f in fh)), ('tr', sum(f.tr for f in fh)),
                        ('pu', sum(f.pu for f in fh))):
            ck.eq(f'运距分析 段{b + 1} {k}', B.v(RB.YJ, cols[k], rr), want)
    # 原材料进销存
    L0 = rows['wz_list']
    k = 0
    for j, x in enumerate(M.ml, 1):
        if not x.ok:
            continue
        mm = V.mat[j]
        qs = V.mat_at(j, V.ystart, 'q')
        qe = V.mat_at(j, V.end, 'q')
        yr = lambda key: sum(mm[m][key] for m in range(V.yfrom, V.end + 1))
        act = abs(qs) > 1e-6 or abs(V.mat_at(j, V.ystart, 'a')) > 0.005 or abs(qe) > 1e-6 or abs(V.mat_at(j, V.end, 'a')) > 0.005 or \
            abs(yr('qp')) > 1e-6 or abs(yr('ap')) > 0.005 or abs(yr('qt')) > 1e-6 or abs(yr('ql')) > 1e-6
        if not act:
            continue
        rr = L0 + k
        k += 1
        now = mm[V.now] if V.now >= 1 else {}
        ck.eq(f'原材料进销存 {x.name}', B.v(RB.WZ, 'A', rr), x.name)
        for col_, want in (('C', V.mat_at(j, V.mstart, 'q')), ('D', V.mat_at(j, V.mstart, 'a')), ('E', now.get('qp', 0)), ('F', now.get('ap', 0)),
                           ('G', now.get('qt', 0)), ('H', now.get('ct', 0)), ('I', now.get('ql', 0)), ('J', now.get('cl', 0)),
                           ('K', qe), ('L', V.mat_at(j, V.end, 'a')), ('O', yr('qp')), ('P', yr('ap')), ('Q', yr('qt')), ('R', yr('ct')),
                           ('S', yr('ql'))):
            ck.eq(f'原材料进销存 {x.name} {col_}', B.v(RB.WZ, col_, rr), want)
    # 首页
    for i, (k_, f_) in enumerate((('V', None), ('SV', None), ('rev', None), ('cogs', None), ('gp', None))):
        rr = rows[f'home_biz_{i}']
        ck.eq(f'首页 {k_} 本月', B.v(RB.HOME, 'B', rr), V.now_of(k_))
        ck.eq(f'首页 {k_} 本年', B.v(RB.HOME, 'C', rr), V.year_of(k_))
    ck.eq('首页 资产负债表核对', B.v(RB.HOME, 'B', rows['home_money_5']), 0)
    labs = rows['home_checks']
    red_counts = {FH: M.fh, CG: M.cg, PD: M.pdr, CY: M.cy, GZ: M.gz, ZJ: M.zj, FY: M.fy, TZ: M.tz}
    for i, lab in enumerate(labs):
        rr = rows[f'home_chk_{i}']
        for sh, lst in red_counts.items():
            if lab == f'【{sh}】红字的行':
                ck.eq(f'首页 {lab}', B.v(RB.HOME, 'B', rr), sum(1 for x in lst if tmodelst.red(x.tip)))
        if lab == '资金流水分不了类的（待查）笔数':
            ck.eq(f'首页 {lab}', B.v(RB.HOME, 'B', rr), sum(1 for z in M.zj if z.ok and z.eff == 0))
    ar_rows = [r for i, r in sorted(V.xmd.items()) if r.ok]
    bs = V.balance_sheet()['e']
    units_ = [V.unit(j) for j in range(1, len(M.dw) + 1)]
    for i, want in enumerate([bs['ar'], sum(max(0, r.are) for r in ar_rows), sum(r.od for r in ar_rows), sum(r.b5 for r in ar_rows),
                              sum(1 for r in ar_rows if r.olim > 0), sum(r.olim for r in ar_rows), sum(u.gotm for u in units_ if u.ok),
                              sum(u.goty for u in units_ if u.ok)]):
        ck.eq(f'首页 应收 {i}', B.v(RB.HOME, 'F', rows[f'home_ar_{i}']), want)
    for i, k in enumerate(('cash', 'bill', 'inv', 'ap', 'loan')):
        ck.eq(f'首页 资金 {k}', B.v(RB.HOME, 'B', rows[f'home_money_{i}']), bs[k])
    check_vehicles(M, V, B, ck, view)
    check_wages(M, V, B, ck)
    check_assets(M, V, B, ck)
    check_money(M, V, B, ck)
    # 对账单
    check_statements(M, V, B, ck, view)


def check_vehicles(M, V, B, ck, view):
    per = view.get('per') == '本年'
    months = list(range(V.yfrom, V.end + 1)) if per else ([V.now] if V.now >= 1 else [])
    L0 = RB.ROWS['clf_list']
    k = 0
    for v, c in enumerate(M.cl, 1):
        if not c.ok:
            continue
        cy = [x for x in M.cy if x.ok and x.v == v and x.mi in months]
        cy_y = [x for x in M.cy if x.ok and x.v == v and V.in_year(x.mi)]
        z = [x for x in M.zj if x.v == v and x.mi in months]
        zf = sum(x.amt for x in z if x.nat == 2)
        zr = sum(x.amt for x in z if x.nat == 3)
        zo = sum(x.amt for x in z) - zf - zr
        mm = [m for m in months if m <= min(N_MON, M.last_m)]
        fy = sum(M.fy_in(f, m) for f in M.fy if f.v == v for m in mm)
        dp = sum(M.dep_in(a, m) for a in M.fa if a.ok and a.veh_i == v for m in mm)
        pc = sum(N(x.piece) for x in cy)
        tot = pc + zf + zr + zo + fy + dp
        ym = [m for m in range(V.yfrom, V.end + 1) if m <= min(N_MON, M.last_m)]
        toty = (sum(N(x.piece) for x in cy_y) + sum(x.amt for x in M.zj if x.v == v and V.in_year(x.mi)) +
                sum(M.fy_in(f, m) for f in M.fy if f.v == v for m in ym) + sum(M.dep_in(a, m) for a in M.fa if a.ok and a.veh_i == v for m in ym))
        act = any(sum(N(x[f_]) for x in cy_y) != 0 for f_ in ('trips', 'vol', 'km', 'fuel')) or abs(toty) > 0.005
        if not act:
            continue
        rr = L0 + k
        k += 1
        vals = {'A': c.no, 'D': sum(N(x.trips) for x in cy), 'E': sum(N(x.vol) for x in cy), 'F': sum(N(x.km) for x in cy),
                'G': sum(N(x.fuel) for x in cy), 'H': zf, 'I': zr, 'J': zo, 'K': fy, 'L': dp, 'M': pc, 'N': tot}
        for col_, want in vals.items():
            ck.eq(f'车辆分析 {c.no} {col_}', B.v(RB.CLF, col_, rr), want)
    ck.eq('车辆分析 下一行空', B.v(RB.CLF, 'A', L0 + k), '')


def check_wages(M, V, B, ck):
    for c in range(1, 6):
        rr = 4 + c
        ck.eq(f'工资汇总 中心{c} 本月', B.v(RB.GZH, 'B', rr), sum(g.cost for g in M.gz if g.ok and g.use_i == c and g.mi == V.now))
        ck.eq(f'工资汇总 中心{c} 本年', B.v(RB.GZH, 'C', rr), sum(g.cost for g in M.gz if g.ok and g.use_i == c and V.in_year(g.mi)))
    L0 = RB.ROWS['gzh_list']
    k = 0
    keys = ['base', 'allow', 'piece', 'bonus', 'ded', 'gross', 'soc_p', 'tax', 'net', 'soc_c', 'cost']
    for e, emp in enumerate(M.yg, 1):
        rows = [g for g in M.gz if g.ok and g.e == e and V.in_year(g.mi)]
        if not rows:
            continue
        rr = L0 + k
        k += 1
        ck.eq(f'工资汇总 {emp.name}', B.v(RB.GZH, 'A', rr), emp.name)
        ck.eq(f'工资汇总 {emp.name} 月数', B.v(RB.GZH, 'C', rr), len(rows))
        for j, key in enumerate(keys):
            ck.eq(f'工资汇总 {emp.name} {key}', B.v(RB.GZH, CLT(4 + j), rr), sum(N(g[key]) for g in rows))
        ck.eq(f'工资汇总 {emp.name} 本月实发', B.v(RB.GZH, CLT(4 + len(keys)), rr),
              sum(N(g.net) for g in M.gz if g.ok and g.e == e and g.mi == V.now))
    ck.eq('工资汇总 下一行空', B.v(RB.GZH, 'A', L0 + k), '')


def check_assets(M, V, B, ck):
    L0 = RB.ROWS['zjt_list']
    k = 0
    for a in V.assets():
        if not a.act:
            continue
        rr = L0 + k
        k += 1
        for col_, want in (('A', a.no), ('F', a.cost), ('G', a.depm), ('H', a.depy), ('I', a.acce if a.ine else ''),
                           ('J', a.cost - a.acce if a.ine else '')):
            ck.eq(f'折旧摊销 {a.no} {col_}', B.v(RB.ZJT, col_, rr), want)
    ck.eq('折旧摊销 下一行空', B.v(RB.ZJT, 'A', L0 + k), '')


def check_money(M, V, B, ck):
    L0 = RB.ROWS['zjh_acc']
    T_ = CT['内部转账']
    sel_m = lambda z: z.mi == V.now
    sel_y = lambda z: V.in_year(z.mi)
    for a in range(1, len(M.acc_rows) + 1):
        rr = L0 + a - 1
        ins = lambda sel: sum(z.net for z in M.zj if z.acc_i == a and z.net > 0 and z.eff != T_ and sel(z))
        outs = lambda sel: -sum(z.net for z in M.zj if z.acc_i == a and z.net < 0 and z.eff != T_ and sel(z))
        tin = lambda sel: (sum(z.net for z in M.zj if z.acc_i == a and z.net > 0 and z.eff == T_ and sel(z)) -
                           sum(z.net for z in M.zj if z.peer_i == a and z.net < 0 and z.eff == T_ and sel(z)))
        tout = lambda sel: (-sum(z.net for z in M.zj if z.acc_i == a and z.net < 0 and z.eff == T_ and sel(z)) +
                            sum(z.net for z in M.zj if z.peer_i == a and z.net > 0 and z.eff == T_ and sel(z)))
        for col_, want in (('A', M.acc_rows[a - 1][0]), ('C', M.acc_balance(a, V.ystart)), ('D', M.acc_balance(a, V.mstart)),
                           ('E', ins(sel_m)), ('F', outs(sel_m)), ('G', tin(sel_m)), ('H', tout(sel_m)), ('I', M.acc_balance(a, V.end)),
                           ('J', ins(sel_y)), ('K', outs(sel_y)), ('L', tin(sel_y) - tout(sel_y))):
            ck.eq(f'资金汇总 账户{a} {col_}', B.v(RB.ZJH, col_, rr), want)
    r0 = RB.ROWS['zjh_cat']
    for k in range(1, N_CAT + 2):
        rr = r0 + k - 1
        if k <= len(M.cats):
            rows = [z for z in M.zj if z.cat_i == k and z.eff != T_ and z.ok]
        elif k <= N_CAT:
            continue
        else:
            rows = [z for z in M.zj if z.eff == 0 and z.ok]
        for col_, sel, sign in (('C', sel_m, 1), ('D', sel_m, -1), ('E', sel_y, 1), ('F', sel_y, -1)):
            want = sum(z.net for z in rows if sel(z) and (z.net > 0 if sign > 0 else z.net < 0)) * sign
            ck.eq(f'资金汇总 类别{k} {col_}', B.v(RB.ZJH, col_, rr), want)


def check_statements(M, V, B, ck, view):
    kd = view.get('kdz', {})
    start = kd.get('start') or V.m_first
    end = kd.get('end') or V.m_last
    s0, s1 = tmodelst.excel_date(start), tmodelst.excel_date(end)
    xi = M.xidx(kd.get('proj')) if kd.get('proj') else 0
    if xi:
        ci_ = M.xm[xi - 1].cust_i
        f_sel = lambda f: f.x == xi
        t_sel = lambda t: t.x == xi
        z_sel = lambda z: z.x == xi
        open_ = N(M.xm[xi - 1].ar0)
    else:
        ci_ = M.pidx(kd.get('cust'))
        f_sel = lambda f: f.c == ci_
        t_sel = lambda t: t.c == ci_
        z_sel = lambda z: z.hu == ci_
        open_ = sum(N(p.ar0) for p in M.xm if p.cust_i == ci_ and p.ok)
    open_ += sum(N(f.amt_v) for f in M.fh if f.ok and f.mi > 0 and f_sel(f) and f.du < s0)
    open_ -= sum(t.ar for t in M.tz if t_sel(t) and t.du < s0)
    open_ -= sum(z.net for z in M.zj if z.eff == CT['收客户款'] and z_sel(z) and z.du < s0)
    lines = []
    for f in M.fh:
        if f.sk and f_sel(f) and s0 <= f.du <= s1:
            lines.append((f.sk, N(f.amt_v), 0, f.no))
    for t in M.tz:
        if t.sk and t.typ <= 6 and t_sel(t) and s0 <= t.du <= s1:
            lines.append((t.sk, -t.ar, 0, None))
    for z in M.zj:
        if z.sk and z.eff == CT['收客户款'] and z_sel(z) and s0 <= z.du <= s1:
            lines.append((z.sk, 0, z.net, None))
    lines.sort()
    rk = RB.ROWS['kdz']
    ck.eq('客户对账单 上期结转', B.v(RB.KDZ, 'F', rk['open']), open_)
    L0 = 20
    bal = open_
    for k, (sk, a, g, no) in enumerate(lines):
        rr = L0 + k
        bal += a - g
        ck.eq(f'客户对账单 第{k + 1}行 日期', B.v(RB.KDZ, 'A', rr), D(1899, 12, 30) + dt.timedelta(days=sk // 100000))
        ck.eq(f'客户对账单 第{k + 1}行 应收', B.v(RB.KDZ, 'H', rr), a if a else '')
        ck.eq(f'客户对账单 第{k + 1}行 收款', B.v(RB.KDZ, 'I', rr), g if g else '')
        ck.eq(f'客户对账单 第{k + 1}行 余额', B.v(RB.KDZ, 'J', rr), bal)
    ck.eq('客户对账单 下一行空', B.v(RB.KDZ, 'A', L0 + len(lines)), '')
    ck.eq('客户对账单 期末', B.v(RB.KDZ, 'F', rk['end']), bal)
    # 供应商
    gd = view.get('gdz', {})
    start = gd.get('start') or V.m_first
    end = gd.get('end') or V.m_last
    s0, s1 = tmodelst.excel_date(start), tmodelst.excel_date(end)
    j = M.pidx(gd.get('sup'))
    x = M.dw[j - 1]
    open_ = (N(x.ap0) + sum(N(c.amt_v) for c in M.cg if c.ok and c.mi > 0 and c.sp == j and c.du < s0) +
             sum(f.ae for f in M.fy if f.p_i == j and f.du < s0) - sum(t.ap for t in M.tz if t.p_i == j and t.du < s0) +
             sum(z.net for z in M.zj if z.hu == j and z.eff == CT['付供应商款'] and z.du < s0))
    lines = []
    for c in M.cg:
        if c.sk and c.sp == j and s0 <= c.du <= s1:
            lines.append((c.sk, N(c.amt_v), 0))
    for f in M.fy:
        if f.sk and f.p_i == j and s0 <= f.du <= s1:
            lines.append((f.sk, f.ae, 0))
    for t in M.tz:
        if t.sk and t.typ == 8 and t.p_i == j and s0 <= t.du <= s1:
            lines.append((t.sk, 0, t.ap))
    for z in M.zj:
        if z.sk and z.eff == CT['付供应商款'] and z.hu == j and s0 <= z.du <= s1:
            lines.append((z.sk, 0, -z.net))
    lines.sort()
    rg = RB.ROWS['gdz']
    ck.eq('供应商对账单 上期结转', B.v(RB.GDZ, 'F', rg['open']), open_)
    L0 = 19
    bal = open_
    for k, (sk, a, p) in enumerate(lines):
        rr = L0 + k
        bal += a - p
        ck.eq(f'供应商对账单 第{k + 1}行 增加', B.v(RB.GDZ, 'G', rr), a if a else '')
        ck.eq(f'供应商对账单 第{k + 1}行 付款', B.v(RB.GDZ, 'H', rr), p if p else '')
        ck.eq(f'供应商对账单 第{k + 1}行 余额', B.v(RB.GDZ, 'I', rr), bal)
    ck.eq('供应商对账单 下一行空', B.v(RB.GDZ, 'A', L0 + len(lines)), '')
    ck.eq('供应商对账单 期末', B.v(RB.GDZ, 'F', rg['end']), bal)


# ============================================================================= run
def run(recalc, outdir, reuse=False, entry_only=False):
    os.makedirs(outdir, exist_ok=True)
    pick = os.environ.get('ST_VIEWS')
    views = [(i, v) for i, v in enumerate(VIEWS, 1) if not pick or str(i) in pick.split(',')]
    total = 0
    for i, view in views:
        path = os.path.join(outdir, f'_test_view{i}.xlsx')
        t0 = time.time()
        if not reuse:
            info = buildst.recalc_merged(path, recalc, fill_for(view), fill_report_for(view))
            print(f'view {i}: recalc {round(time.time() - t0)} s', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  str(info.get('error_summary'))[:500])
        else:
            from openpyxl import Workbook
            import reportst
            reportst.build_report(Workbook(), ext=False)
        sheets = ENTRY_SHEETS + ([] if entry_only else RB.REPORT_SHEETS)
        B = Book(grab(path, sheets))
        M = tmodelst.Model(view)
        ck = Check()
        check_entry(M, B, ck)
        if not entry_only:
            check_report(M, B, ck, view)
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
        buildst.main(args[1], args[0], fill=fill_for(VIEWS[0]), fill_report=fill_report_for(VIEWS[0]), merged_path=mp)
    else:
        run(args[0], args[1], reuse='--reuse' in sys.argv, entry_only='--entry' in sys.argv)
