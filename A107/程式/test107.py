"""Synthetic test of A107 (九家超市，银豹收银): 开账 2025-10-01, nine stores, 2025-10 .. 2026-03 (tdata107). The 银豹 exports are
pasted in four layouts each (titles, headers, 合计 rows, text numbers, text dates, a batch store typed on the right, pasted twice,
before 开账, an unknown store); 资金流水 has 收银到账 by channel (tagged to a store, or to 总部 and split), 外卖 and 赊账, supplier and
联营 payments, rents, utilities, wages, 社保, loans, equity, a dividend, internal transfers, an owner who pays for the company; plus
联营结算, 供应商对账 deductions, 调拨, 报损, 盘点, 月末库存, 费用登记 (amortised, accrued, an income), 员工 / 工资表, 固定资产
(bought before 开账, after, sold), 长期待摊, and rows typed wrong on purpose. Every automatic column of the entry book and every
figure of every report sheet are compared with the independent Python model (tmodel107), for four looks of the 首页:
2025-12 合计 (开账那年), 2026-03 南湖店, empty (= 2026-03 合计) and 2026-02 总部 with 净额法 / 按比例 / 不用银豹成本.
usage: test107.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test107.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout107 import *
import tdata107 as T
import tmodel107 as TM
from tmodel107 import trim, xtext, isnum, N, ser, xdate, EPOCH, find, y_m, MODE_TXT, HOW_TXT
import report107
from report107 import ZB0, N_ACC, N_SHOW_WL, N_SHOW_AD, N_SHOW_GZ, N_SHOW_FL, N_LIST, UC0, TOTC, hcol, FY_KEYS, ENTRY_TIPS
from rbase107 import ROWS, HOME, LR, MR, BSH, XS, JXC, FYF, GZH, QDV, YF, DZD, ZB, ZJT, UNITS, ucol
from ledger107 import PL_LINES, N_QD, MDc
import build107

D = dt.date
CLEAN = False
VIEWS = [
    dict(label='2025-12 合计', b4=2025, d4=12, f4=None, stmt=(T.G1, None, None)),
    dict(label='2026-03 南湖店', b4=2026, d4=3, f4=T.SN[2], stmt=(T.G2, D(2026, 1, 15), D(2026, 3, 10))),
    dict(label='首页空着（2026-03 合计）', b4=None, d4=None, f4=None, stmt=(T.L1, None, None)),
    dict(label='2026-02 总部（净额法、按比例、不用银豹成本）', b4=2026, d4=2, f4=PUB, stmt=(T.G4, D(2025, 11, 1), None),
         cfg=dict(ly=LY_MODES[1], alloc=ALLOC_MODES[1], poscost=POSCOST_MODES[1])),
]
DEMO_STMT = (T.G1, None, None)


def fill_entry_for(view, clean):
    return lambda wb: T.fill(wb, clean, view.get('cfg'))


def fill_report_for(view):
    def f(wb):
        h = wb[HOME]
        h['B4'], h['D4'], h['F4'] = view['b4'], view['d4'], view['f4']
        d = wb[DZD]
        d['B3'], d['E3'], d['G3'] = view['stmt']
    return f


# ============================================================================= read the recalculated book
def tonum(x):
    if isinstance(x, dt.datetime):
        return (x - dt.datetime(1899, 12, 30)).total_seconds() / 86400
    if isinstance(x, D):
        return (x - EPOCH).days
    if isinstance(x, dt.time):
        return (x.hour * 3600 + x.minute * 60 + x.second) / 86400
    return x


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

    def v(self, sheet, col_, row):
        r = self.data[sheet].get(row) or ()
        c = (ci(col_) if isinstance(col_, str) else col_) - 1
        return tonum(r[c]) if c < len(r) else None


class Check:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        self.n += 1
        if isinstance(want, bool):
            want = 1 if want else 0
        if want in (None, '') and got in (None, ''):
            return True
        if isnum(want) and want == 0 and got in (None, ''):
            got = 0
        if isnum(want) and isnum(got):
            if abs(got - want) <= tol * max(1, abs(want) / 1e7):
                return True
        elif xtext(got) == xtext(want):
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


def cmp(ck, B, sheet, exp, label=''):
    """exp: {(col, row): want}"""
    for (c_, r), want in exp.items():
        ck.eq(f'{label}{sheet}!{c_}{r}', B.v(sheet, c_, r), want)


def red(t):
    t = xtext(t)
    return t != '' and not t.startswith('注意') and not t.startswith('（')


def warn(t):
    return xtext(t).startswith('注意')


# ============================================================================= entry book
def entry_expect(E):
    """{sheet: {(col, row): value}} of the entry book's automatic cells"""
    X = {sh: {} for sh in ENTRY_SHEETS}
    # -- 基础资料
    x = X[JC]
    x[('C', SET['open'])], x[('C', SET['maker'])] = E.open_mi, E.open_ym
    x[('C', SET['ly'])], x[('C', SET['alloc'])], x[('C', SET['poscost'])] = E.gross_mode, E.by_sales, E.use_pos
    names = [trim(n) for n in E.st_name]
    cnt = 0
    for i in range(N_ST):
        r = ST0 + i
        cnt += 1 if names[i] else 0
        x[(STc['tip'], r)] = E.st_tip[i]
        x[(STc['pos'], r)] = names[i]
        x[(STc['ke'], r)] = cnt
        x[(STc['nokey'], r)] = E.nokey[i]
        x[(STc['ybkey'], r)] = E.ybkey[i]
        x[(STc['w_u'], r)] = E.w_u[i]
    x[(STc['pos'], ST1 + 1)] = PUB
    lst = [n for n in names if n]
    for i in range(1, N_ST + 2):
        x[(STc['list'], ST0 + i - 1)] = lst[i - 1] if i <= len(lst) else (PUB if i == len(lst) + 1 else '')
    for j in range(ACC1 - ACC0 + 1):
        r = ACC0 + j
        x[(ACCc['bal'], r)] = E.acc_bal[j]
        x[(ACCc['tip'], r)] = E.acc_tip[j]
        x[(ACCc['unit_i'], r)] = E.acc_unit[j]
        x[(ACCc['first'], r)] = E.acc_first[j]
    x[(ACCc['open'], ACC1 + 1)] = sum(E.acc_open)
    x[(ACCc['bal'], ACC1 + 1)] = sum(N(b) for b in E.acc_bal)
    for i in range(RT1 - RT0 + 1):
        r = RT0 + i
        if i < len(E.rt):
            x[(RTc['tip'], r)], x[(RTc['mi'], r)], x[(RTc['sum'], r)] = E.rt[i]['tip'], E.rt[i]['mi'], sum(E.rt[i]['vals'])
        else:
            x[(RTc['tip'], r)], x[(RTc['mi'], r)], x[(RTc['sum'], r)] = '', -1, 0
    # -- 核算设置
    x = X[HS]
    for i in range(N_CH):
        x[(CHc['mode_i'], CH0 + i)] = E.ch_mode[i]
    for i in range(MAP1 - MAP0 + 1):
        x[(MAPc['ch_i'], MAP0 + i)] = E.map_ch[i] if i < len(E.map_ch) else 0
        x[(MAPc['tip'], MAP0 + i)] = ''
    for i, name in enumerate(DED_ITEMS):
        x[(DEDc['mode_i'], DED0 + i)] = DED_MODES.index(E.ded_mode[i]) + 1
    # -- 收支类别
    x = X[LB]
    for i in range(LB1 - R0 + 1):
        c = E.cat[i] if i < len(E.cat) else dict(tip='', tc=0, line=0, rank=0)
        for k in ('tip', 'tc', 'line', 'rank'):
            x[(LBc[k], R0 + i)] = c[k]
    # -- 往来单位
    x = X[WL]
    for i in range(WL1 - R0 + 1):
        w = E.wl[i] if i < len(E.wl) else dict(tip='', first=0, codek='')
        for k in ('tip', 'first', 'codek'):
            x[(WLc[k], R0 + i)] = w[k]
    # -- 期初余额
    x = X[QC]
    for i, (item, _) in enumerate(QC_ITEMS):
        x[(QC_TOT, QC0 + i)] = E.qc(item)
    for i in range(len(QC_SUM_LINES)):
        for u in range(1, HQ + 1):
            x[(qc_col(u), QC_SUM0 + i)] = E.qc_sum[u][i]
        x[(QC_TOT, QC_SUM0 + i)] = sum(E.qc_sum[u][i] for u in range(1, HQ + 1))
    for u in range(1, HQ + 1):
        x[(qc_col(u), QC_RE)] = E.re_open[u]
    x[(QC_TOT, QC_RE)] = sum(E.re_open.values())
    # -- 资金流水
    x = X[ZJ]
    for i, z in enumerate(E.zj):
        r = R0 + i
        if z['default_store']:
            x[(ZJc['store'], r)] = z['store']
        for k in ('bal', 'tip', 'acct_i', 'st', 'cat_i', 'ct', 'line', 'party_i', 'ch_i', 'peer_i', 'ym', 'net', 'fee_n', 'gr'):
            x[(ZJc[k], r)] = z[k]
    for r in range(R0 + len(E.zj), R0 + len(E.zj) + 3):
        for k, v in (('tip', ''), ('bal', ''), ('net', 0), ('ct', 0), ('st', 0)):
            x[(ZJc[k], r)] = v
    # -- the four paste sheets
    common = ('is_hdr', 'hk', 'st_c', 'd_c', 'nm', 'no', 'd_raw', 'st', 'ym', 'tot', 'st_name', 'date', 'tip')
    own = {SK: ('sales', 'disc', 'ret', 'rev', 'cost', 'cnt', 'topup', 'use'), ZF: ('method', 'ch_i', 'ch', 'mode', 'amt', 'key', 'use'),
           FL: ('cat', 'qty', 'amt', 'cost', 'use', 'cat_i', 'first', 'ck'), JH: ('doc', 'party_i', 'sup', 'amt', 'bad', 'key', 'use')}
    for sh, rows, C, H, last in ((SK, E.sk, SKc, SKh, SK_LAST), (ZF, E.zf, ZFc, ZFh, ZF_LAST), (FL, E.fl, FLc, FLh, FL_LAST),
                                 (JH, E.jh, JHc, JHh, JH_LAST)):
        x = X[sh]
        for i, p in enumerate(rows):
            r = R0 + i
            for k in common + own[sh]:
                v = p[k]
                if k == 'st_name' and v == '' and p['data0']:
                    v = p['nm']
                x[(C[k], r)] = v
        miss = col_no(last) + 1
        hdrs = E.hdrs[sh]
        for k in range(1, len(hdrs) + 3):
            r = R0 + k - 1
            h = hdrs[k - 1] if k <= len(hdrs) else None
            x[(H['h_row'], r)] = h['_row'] if h else 0
            for key in H:
                if key.startswith('p_'):
                    x[(H[key], r)] = h[key[2:]] if h else miss
    # -- 联营结算
    x = X[LY]
    for i, (z, raw) in enumerate(zip(E.ly, E.d['ly'])):
        r = R0 + i
        if 'rate' not in raw:
            x[(LYc['rate'], r)] = z['rate']
        if 'comm' not in raw:
            x[(LYc['comm'], r)] = z['comm']
        for k in ('ret', 'st', 'party_i', 'dd', 'ym', 'use', 's_u', 'c_u', 'r_u', 'tip'):
            x[(LYc[k], r)] = z[k]
    # -- 供应商对账
    x = X[DZ]
    for i, name in enumerate(DED_ITEMS):
        x[(DZc[f'd{i + 1}'], 3)] = E.ded_mode[i]
    for i, z in enumerate(E.dz):
        r = DZ0 + i
        for k in ('total', 'pay', 'st', 'party_i', 'ym', 'cost', 'other', 'exp', 'oinc', 'dep', 'okt', 'tip'):
            x[(DZc[k], r)] = z[k]
    # -- 调拨、报损、库存调整、月末库存
    for sh, rows, C, keys in ((DB, E.db, DBc, ('out_st', 'in_st', 'ym', 'val', 'tip')), (BS, E.bs, BSc, ('st', 'ym', 'val', 'tip')),
                              (KC, E.kc, KCc, ('st', 'ym', 'party_i', 'delta', 'lou', 'tip')),
                              (YK, E.yk, YKc, ('st', 'ym', 'use', 'amt_u', 'tip'))):
        for i, z in enumerate(rows):
            for k in keys:
                X[sh][(C[k], R0 + i)] = z[k]
    # -- 费用登记
    for i, z in enumerate(E.fy):
        for k in ('mamt', 'st', 'cat_i', 'ct', 'line', 'party_i', 'dm', 's', 'e', 'mamt_u', 'amt_u', 'ym', 'tip'):
            X[FY][(FYc[k], R0 + i)] = z[k]
    # -- 员工、工资表
    names = [trim(e['name']) for e in E.emp]
    lst = [n for n in names if n]
    for i, e in enumerate(E.emp):
        r = R0 + i
        for k in ('st', 'ke', 'tip'):
            X[YG][(YGc[k], r)] = e[k]
        X[YG][(YGc['list'], r)] = lst[i] if i < len(lst) else ''
    for i, (z, raw) in enumerate(zip(E.gz, E.d['gz'])):
        r = R0 + i
        if 'store' not in raw:
            X[GZ][(GZc['store'], r)] = z['store']
        for k in ('base', 'allow', 'soc_p', 'fund_p', 'soc_c', 'fund_c'):
            if k not in raw:
                X[GZ][(GZc[k], r)] = z['v_' + k]
        for k in ('absent', 'tax'):
            if k not in raw:
                X[GZ][(GZc[k], r)] = z[k]
        for k in ('emp_i', 'st', 'ym', 'gross', 'net', 'ok', 'cost', 'wh', 'net_u', 'tip'):
            X[GZ][(GZc[k], r)] = z[k]
    # -- 固定资产、长期待摊
    gd = [a for a in E.assets if a['kind'] == 1]
    tx = [a for a in E.assets if a['kind'] == 2]
    for i, a in enumerate(gd):
        r = R0 + i
        for k in ('mdep', 'st', 'salv', 's0', 'base', 's1', 'n', 'last', 'adj', 'end', 'di', 'cum_disp', 'acq', 'open', 'onet', 'tip'):
            X[GD][(GDc[k], r)] = a[k]
    for i, a in enumerate(tx):
        r = R0 + i
        X[TX][(TXc['mamt'], r)] = a['mdep']
        for k in ('st', 's0', 'acq', 'base', 's1', 'n', 'last', 'adj', 'open', 'onet', 'tip'):
            X[TX][(TXc[k], r)] = a[k]
    # -- the hidden "last filled row" cells of the print areas
    for sh, c_, n in ((WL, 'Z', len(E.d['parties'])), (ZJ, 'AE', len(E.zj)), (FY, 'AA', len(E.fy)), (YG, 'Z', len(E.emp)),
                      (GZ, 'AE', len(E.gz))):
        X[sh][(c_, 2)] = max(R0, R0 + n - 1)
    return X


def check_entry(E, B, ck, only_set=False):
    X = entry_expect(E)
    for sh, exp in X.items():
        if only_set and sh != JC:
            continue
        if only_set:
            exp = {k: v for k, v in exp.items() if k[0] == 'C' and k[1] in SET.values()}
        cmp(ck, B, sh, exp)


# ============================================================================= report book
def unit_name(E, u):
    return (E.st_name[u - 1] or '') if u <= N_ST else PUB


def tip_counts(E):
    """per ENTRY_TIPS line: (red, 注意) counts"""
    lists = {
        '基础资料：门店': E.st_tip, '基础资料：资金账户': E.acc_tip, '基础资料：分摊比例': [r['tip'] for r in E.rt],
        '核算设置：支付方式对照': [], '收支类别': [c['tip'] for c in E.cat], '往来单位': [w['tip'] for w in E.wl],
        '资金流水': [z['tip'] for z in E.zj], '销售汇总': [z['tip'] for z in E.sk], '支付方式': [z['tip'] for z in E.zf],
        '分类销售': [z['tip'] for z in E.fl], '进货单': [z['tip'] for z in E.jh], '联营结算': [z['tip'] for z in E.ly],
        '供应商对账': [z['tip'] for z in E.dz], '店间调拨': [z['tip'] for z in E.db], '商品报损': [z['tip'] for z in E.bs],
        '库存调整': [z['tip'] for z in E.kc], '月末库存': [z['tip'] for z in E.yk], '费用登记': [z['tip'] for z in E.fy],
        '员工': [e['tip'] for e in E.emp], '工资表': [z['tip'] for z in E.gz],
        '固定资产': [a['tip'] for a in E.assets if a['kind'] == 1], '长期待摊': [a['tip'] for a in E.assets if a['kind'] == 2]}
    return {k: (sum(1 for t in v if red(t)), sum(1 for t in v if warn(t))) for k, v in lists.items()}


def report_expect(M, V, view):
    E = M.E
    X = {sh: {} for sh in (HOME, LR, MR, BSH, XS, JXC, FYF, GZH, QDV, YF, DZD, ZB, ZJT)}
    si, units = V.si, V.units_sel
    y, m, ym = V.y, V.m, V.ym
    sel_st = lambda st: (si == 0 and st > 0) or (si != 0 and st == si)
    mlen = (D(y + m // 12, m % 12 + 1, 1) - D(y, m, 1)).days
    pl_rows = [k for k, _, kind in PL_LINES if kind != 'sec']
    # -- 门店利润表
    x = X[LR]
    for p in ('M', 'Y'):
        rows = ROWS['lr'][p]
        tot_rev = sum(V.line('rev', u, p) for u in UNITS)
        for key in pl_rows:
            rr = rows[key]
            vals = [V.line(key, u, p) for u in UNITS]
            for u in UNITS:
                x[(ucol(UC0, u), rr)] = vals[u - 1]
            x[(TOTC, rr)] = sum(vals)
            x[('P', rr)] = '' if tot_rev == 0 else sum(vals) / tot_rev
        for key, label, kind in PL_LINES:
            if kind == 'slot':
                L_ = int(key[4:]) + (100 if key.startswith('inc') else 0)
                x[('A', rows[key])] = E.line_name(L_)
    # -- 月度利润
    x = X[MR]
    for key in pl_rows:
        rr = ROWS['mr'][key]
        vals = [V.line(key, 'S', mm) if mm <= m else 0 for mm in range(1, 13)]
        for mm in range(1, 13):
            x[(CL(1 + mm), rr)] = vals[mm - 1]
        x[('O', rr)] = sum(vals)
    # -- 门店资产负债表
    x = X[BSH]
    bs = V.bs()
    for d in ('M', 'A'):
        rows = ROWS['bs'][d]
        lines = bs[d]['lines']
        for key, rr in rows.items():
            if key == 'check':
                continue
            for u in range(1, HQ + 2):
                x[(ucol(UC0, u), rr)] = lines[u][key]
        for u in range(1, HQ + 2):
            x[(ucol(UC0, u), rows['check'])] = lines[u]['check']
        H = bs[d]['H']
        for key, rr in ROWS['bs_h'].items():
            for u in UNITS:
                x[(hcol(d, u), rr)] = lines[u]['ic_own'] if key == 'ic_own' else H[u][key]
    # -- 销售分析
    x = X[XS]
    skrows = [r for r in E.sk if r['use'] == 1]
    for u in range(1, N_ST + 2):
        rr = 4 + u
        us = [u] if u <= N_ST else list(range(1, N_ST + 1))
        ln = lambda key, p: sum(V.line(key, k, p) for k in us)
        pos, cnt_ = ln('pos', 'M'), ln('cnt', 'M')
        area = sum(E.area[k - 1] for k in us)
        prev = sum(r['rev'] for r in skrows if r['st'] in us and r['ym'] == V.prev_ym)
        lyr = sum(r['rev'] for r in skrows if r['st'] in us and r['ym'] == V.ly_ym)
        x[('B', rr)], x[('C', rr)] = pos, cnt_
        x[('D', rr)] = '' if cnt_ == 0 else pos / cnt_
        x[('E', rr)] = '' if ln('rev', 'M') == 0 else ln('gross', 'M') / ln('rev', 'M')
        x[('F', rr)] = area
        x[('G', rr)] = '' if area == 0 else pos / area
        x[('H', rr)] = prev
        x[('I', rr)] = '' if prev == 0 else pos / prev - 1
        x[('J', rr)] = lyr
        x[('K', rr)] = '' if lyr == 0 else pos / lyr - 1
        x[('L', rr)], x[('M', rr)] = ln('pos', 'Y'), ln('cnt', 'Y')
        x[('N', rr)] = '' if ln('rev', 'Y') == 0 else ln('gross', 'Y') / ln('rev', 'Y')
    d0 = ROWS['xs_day0']
    totals = {c_: 0 for c_ in 'CDEFGIJ'}
    for dd in range(1, 32):
        rr = d0 + dd - 1
        if dd > mlen:
            for c_ in 'ABCDEFGIJ':
                x[(c_, rr)] = ''
            continue
        dser = xdate(y, m, dd)
        x[('A', rr)] = dser
        x[('B', rr)] = '一二三四五六日'[D(y, m, dd).weekday()]
        day = [r for r in skrows if sel_st(r['st']) and r['date'] == dser]
        vals = {c_: sum(r[k] for r in day) for c_, k in (('C', 'sales'), ('D', 'disc'), ('E', 'ret'), ('F', 'rev'), ('G', 'cnt'), ('I', 'cost'))}
        vals['J'] = vals['F'] - vals['I']
        for c_, v in vals.items():
            x[(c_, rr)] = v
            totals[c_] += v
        x[('H', rr)] = '' if vals['G'] == 0 else vals['F'] / vals['G']
        x[('K', rr)] = '' if vals['F'] == 0 else vals['J'] / vals['F']
    rt = ROWS['xs_day_total']
    for c_, v in totals.items():
        x[(c_, rt)] = v
    x[('H', rt)] = '' if totals['G'] == 0 else totals['F'] / totals['G']
    x[('K', rt)] = '' if totals['F'] == 0 else totals['J'] / totals['F']
    qd = V.qd()
    ch0, cht = ROWS['xs_ch0'], ROWS['xs_ch_total']
    mo, yr = [], []
    for j in range(1, N_QD + 1):
        if si == 0:
            q = qd[(j, 0)]
        elif si <= N_ST:
            q = qd[(j, si)]
        else:
            q = None
        mo.append(q['Pm'] if q else 0)
        yr.append((q['PB'] + q['Pm'] - q['PA']) if q else 0)
    for j in range(1, N_QD + 1):
        rr = ch0 + j - 1
        x[('A', rr)] = E.ch_name[j - 1]
        x[('B', rr)] = MODE_TXT.get(E.ch_mode[j - 1], '')
        x[('C', rr)], x[('E', rr)] = mo[j - 1], yr[j - 1]
        x[('D', rr)] = '' if sum(mo) == 0 else mo[j - 1] / sum(mo)
        x[('F', rr)] = '' if sum(yr) == 0 else yr[j - 1] / sum(yr)
    x[('C', cht)], x[('E', cht)] = sum(mo), sum(yr)
    c0, ct_ = ROWS['xs_cat0'], ROWS['xs_cat_total']
    firsts = [r for r in E.fl if r['first'] == 1]
    sums = {c_: 0 for c_ in 'BCDFG'}
    for i in range(1, N_SHOW_FL + 1):
        rr = c0 + i - 1
        if i > len(firsts):
            for c_ in 'ABCDFG':
                x[(c_, rr)] = ''
            continue
        f0 = firsts[i - 1]
        rows_ = [r for r in E.fl if r['use'] == 1 and r['cat_i'] == f0['cat_i'] and sel_st(r['st'])]
        bm = sum(r['amt'] for r in rows_ if r['ym'] == ym)
        cm = sum(r['cost'] for r in rows_ if r['ym'] == ym)
        fy_ = sum(r['amt'] for r in rows_ if V.ok_ym(r['ym'], 'Y'))
        gy = fy_ - sum(r['cost'] for r in rows_ if V.ok_ym(r['ym'], 'Y'))
        x[('A', rr)] = f0['cat']
        for c_, v in (('B', bm), ('C', cm), ('D', bm - cm), ('F', fy_), ('G', gy)):
            x[(c_, rr)] = v
            sums[c_] += v
        x[('E', rr)] = '' if bm == 0 else (bm - cm) / bm
        x[('H', rr)] = '' if fy_ == 0 else gy / fy_
    for c_, v in sums.items():
        x[(c_, ct_)] = v
    for i in range(1, min(len(firsts), N_SHOW_FL) + 1):
        rr = c0 + i - 1
        x[('I', rr)] = '' if sums['F'] == 0 else x[('F', rr)] / sums['F']
    # -- 进销存与毛利
    x = X[JXC]
    keys = (('B', 'start'), ('C', 'jh'), ('D', 'din'), ('E', 'dout'), ('F', 'loss'), ('G', 'adj'), ('H', 'cogs'), ('I', 'end'), ('K', 'sales'))
    stores = list(range(1, N_ST + 1)) if si == 0 else ([si] if si <= N_ST else [])
    win = set(M.win)
    tot17 = {c_: 0 for c_, _ in keys}
    for mm in range(1, 13):
        rr = 4 + mm
        X_ = y * 12 + mm - 1
        if mm > m or X_ not in win:
            for c_, _ in keys:
                x[(c_, rr)] = ''
            x[('J', rr)] = ''
            continue
        for c_, k in keys:
            v = sum(M.kd_get(s_, X_, k) for s_ in stores)
            x[(c_, rr)] = v
            if c_ != 'B' and c_ != 'I':
                tot17[c_] += v
        x[('J', rr)] = HOW_TXT[M.kd_get(si, X_, 'how')] if 1 <= si <= N_ST else ('合计' if si == 0 else '—')
        x[('L', rr)] = '' if x[('K', rr)] == 0 else (x[('K', rr)] - x[('H', rr)]) / x[('K', rr)]
    first_m = max(1, E.open_mi - y * 12 + 1)
    b17 = x.get(('B', 4 + first_m), '')
    i17 = x.get(('I', 4 + m), '')
    x[('B', 17)] = b17
    for c_ in 'CDEFGHK':
        x[(c_, 17)] = tot17[c_]
    x[('I', 17)] = i17
    x[('L', 17)] = '' if tot17['K'] == 0 else (tot17['K'] - tot17['H']) / tot17['K']
    x[('I', 18)] = round(N(b17) + tot17['C'] + tot17['D'] - tot17['E'] - tot17['F'] + tot17['G'] - tot17['H'] - N(i17), 2)
    s0 = ROWS['jxc_store0']
    outw = V.out_win == 1
    for u in range(1, N_ST + 2):
        rr = s0 + u - 1
        us = [u] if u <= N_ST else list(range(1, N_ST + 1))
        for c_, k in keys:
            x[(c_, rr)] = '' if outw else sum(M.kd_get(s_, V.mi, k) for s_ in us)
        if u <= N_ST:
            x[('J', rr)] = '' if outw else HOW_TXT[M.kd_get(u, V.mi, 'how')]
        x[('L', rr)] = '' if (outw or x[('K', rr)] == 0) else (x[('K', rr)] - x[('H', rr)]) / x[('K', rr)]
    l0 = ROWS['jxc_ly0']
    for u in range(1, N_ST + 2):
        rr = l0 + u - 1
        us = [u] if u <= N_ST else list(range(1, N_ST + 1))
        ln = lambda key, p: sum(V.line(key, k, p) for k in us)
        for c_, k, p in (('B', 'ly_sales', 'M'), ('C', 'ly_comm', 'M'), ('D', 'ly_ret', 'M'), ('E', 'ly_sales', 'Y'), ('F', 'ly_comm', 'Y'),
                         ('G', 'ly_ret', 'Y')):
            x[(c_, rr)] = ln(k, p)
        x[('H', rr)] = '' if x[('E', rr)] == 0 else (x[('E', rr)] - x[('G', rr)]) / x[('E', rr)]
    # -- 费用分析
    x = X[FYF]
    for p in ('M', 'Y'):
        for key, rr in ROWS['fyf'][p].items():
            vals = [V.line(key, u, p) for u in UNITS]
            for u in UNITS:
                x[(ucol(UC0, u), rr)] = vals[u - 1]
            x[(TOTC, rr)] = sum(vals)
    a0 = ROWS['fyf_alloc0']
    tot_a = [0] * HQ
    for mm in range(1, 13):
        rr = a0 + mm - 1
        X_ = y * 12 + mm - 1
        ft = M.ft.get(X_)
        if mm > m:
            for u in UNITS:
                x[(ucol(UC0, u), rr)] = ''
            x[(TOTC, rr)] = ''
            continue
        for u in range(1, N_ST + 1):
            v = ft['a'][u - 1] if ft else 0
            x[(ucol(UC0, u), rr)] = v
            tot_a[u - 1] += v
        v = ft['hqpa'] if ft else 0
        x[(ucol(UC0, HQ), rr)] = v
        tot_a[HQ - 1] += v
        if not ft:
            mode = '开账以前／以后'
        elif E.by_sales == 1 and ft['RS'] != 0:
            mode = '按销售额'
        elif ft['rS'] > 0:
            mode = '按比例'
        else:
            mode = '没分（总部自己留着）'
        x[(TOTC, rr)] = mode
    for u in UNITS:
        x[(ucol(UC0, u), a0 + 12)] = tot_a[u - 1]
    # -- 工资汇总
    x = X[GZH]
    for key in ('cost', 'n'):
        r0 = ROWS['gzh'][key]
        col_tot = [0] * 12
        for u in range(1, HQ + 2):
            rr = r0 + u - 1
            vals = []
            for mm in range(1, 13):
                if mm > m:
                    x[(CL(1 + mm), rr)] = ''
                    vals.append(0)
                    continue
                ymm = y * 100 + mm
                if u <= HQ:
                    v = (sum(g['cost'] for g in E.gz if g['st'] == u and g['ym'] == ymm) if key == 'cost' else
                         sum(1 for g in E.gz if g['ok'] == 1 and g['st'] == u and g['ym'] == ymm))
                    col_tot[mm - 1] += v
                else:
                    v = col_tot[mm - 1]
                x[(CL(1 + mm), rr)] = v
                vals.append(v)
            x[('O', rr)] = sum(vals) if key == 'cost' else vals[m - 1]
    gm = ROWS['gzh_month']
    okr = [g for g in E.gz if g['ok'] == 1 and g['ym'] == ym and sel_st(g['st'])]
    sm = lambda k: sum(N(g[k]) for g in okr)
    for i, v in enumerate([len(okr), sm('gross'), sm('v_soc_p') + sm('v_fund_p'), sm('tax'), sm('net'), sm('v_soc_c') + sm('v_fund_c'),
                           sm('cost')]):
        x[(CL(1 + i), gm)] = v
    gl = ROWS['gzh_liab']
    for i, (item, gk, ct) in enumerate((('应付职工薪酬', 'net_u', TC['发工资']), ('代扣社保个税', 'wh', TC['缴社保个税']))):
        rr = gl + i
        b_ = E.qc(item) + sum(g[gk] for g in E.gz if 0 < g['ym'] < ym) + sum(z['net'] for z in E.zj if z['ct'] == ct and z['ym'] < ym)
        c_ = sum(g[gk] for g in E.gz if g['ym'] == ym)
        d_ = -sum(z['net'] for z in E.zj if z['ct'] == ct and z['ym'] == ym)
        x[('B', rr)], x[('C', rr)], x[('D', rr)], x[('E', rr)] = b_, c_, d_, b_ + c_ - d_
    g0 = ROWS['gzh_list0']
    for i in range(1, N_SHOW_GZ + 1):
        rr = g0 + i - 1
        if i > len(okr):
            for c_ in 'ABCDEFGHIJ':
                x[(c_, rr)] = ''
            continue
        g = okr[i - 1]
        x[('A', rr)], x[('B', rr)], x[('C', rr)] = i, g['emp'], unit_name(E, g['st'])
        x[('D', rr)], x[('E', rr)] = N(g['act']), N(g['gross'])
        x[('F', rr)] = N(g['v_soc_p']) + N(g['v_fund_p'])
        x[('G', rr)], x[('H', rr)] = N(g['tax']), N(g['net'])
        x[('I', rr)] = N(g['v_soc_c']) + N(g['v_fund_c'])
        x[('J', rr)] = N(g['cost'])
    # -- 收银到账核对
    x = X[QDV]
    sumcol = {c_: 0 for c_ in 'DEFGHI'}
    for j in range(1, N_QD + 1):
        rr = 4 + j
        q, co = (qd[(j, si)] if 1 <= si <= N_ST else None), qd[(j, 0)]
        to = 1 if E.ch_mode[j - 1] == 1 else 0
        if si == 0:
            d_, e_, h_ = co['CB'], co['Pm'], co['CM']
        elif si == HQ:
            d_, e_, h_ = co['HB'], 0, co['HM']
        else:
            d_, e_, h_ = q['NB'], q['Pm'], q['NM']
        f_ = to * e_
        vals = dict(D=d_, E=e_, F=f_, G=d_ + f_ - h_, H=h_, I=f_ * E.ch_rate[j - 1])
        for c_, v in vals.items():
            x[(c_, rr)] = v
            sumcol[c_] += v
    ro = 5 + N_QD
    qo = (sum(E.qc('待到账营业款', u) for u in UNITS) if si == 0 else E.qc('待到账营业款', si))
    x[('D', ro)], x[('H', ro)] = qo, qo
    sumcol['D'] += qo
    sumcol['H'] += qo
    for c_, v in sumcol.items():
        x[(c_, ro + 1)] = v
    p0 = ROWS['qdv_store0']
    coltot = [0] * (N_QD + 2)
    for u in UNITS:
        rr = p0 + u - 1
        vals = [qd[(j, u)]['NM'] if u <= N_ST else qd[(j, 0)]['HM'] for j in range(1, N_QD + 1)] + [E.qc('待到账营业款', u)]
        for j, v in enumerate(vals):
            x[(CL(2 + j), rr)] = v
            coltot[j] += v
        x[(CL(3 + N_QD), rr)] = sum(vals)
        coltot[-1] += sum(vals)
    for j, v in enumerate(coltot):
        x[(CL(2 + j), p0 + HQ)] = v
    dq = ROWS['qdv_day0']
    for dd in range(1, 32):
        rr = dq + dd - 1
        if dd > mlen:
            for c_ in 'ABCDE':
                x[(c_, rr)] = ''
            continue
        dser = xdate(y, m, dd)
        x[('A', rr)] = dser
        x[('B', rr)] = sum(r['rev'] for r in skrows if sel_st(r['st']) and r['date'] == dser)
        x[('C', rr)] = sum(r['topup'] for r in skrows if sel_st(r['st']) and r['date'] == dser)
        x[('D', rr)] = sum(z['gr'] for z in E.zj if sel_st(z['st']) and z['date'] == dser)
        x[('E', rr)] = sum(z['fee_n'] for z in E.zj if sel_st(z['st']) and z['date'] == dser)
    # -- 应付供应商
    x = X[YF]
    wd = V.wd()
    cols = [('E', 'apA'), ('F', 'jh_y'), ('G', 'ly_y'), ('H', 'fy_y'), ('I', 'ded_y'), ('J', 'pay_y'), ('K', 'apM'), ('L', 'overdue'),
            ('M', 'arM'), ('N', 'otM')]
    for c_, k in cols:
        x[(c_, 5)] = sum(w[k] for w in wd)
    e_ok = lambda z: V.ok_ym(z['ym'], 'E')
    x[('K', 6)] = sum(z['net'] for z in E.zj if z['ct'] == TC['付款'] and z['party_i'] == 0 and e_ok(z))
    x[('M', 6)] = -sum(z['net'] for z in E.zj if z['ct'] == TC['收款'] and z['party_i'] == 0 and e_ok(z))
    x[('N', 6)] = -sum(z['net'] for z in E.zj if z['ct'] == TC['往来'] and z['party_i'] == 0 and e_ok(z))
    shown = [w for w in wd if w.get('show')]
    for i in range(1, N_SHOW_WL + 1):
        rr = ROWS['yf_first'] + i - 1
        if i > len(shown):
            for c_ in 'ABCDEK':
                x[(c_, rr)] = ''
            continue
        w = shown[i - 1]
        x[('A', rr)], x[('B', rr)], x[('C', rr)], x[('D', rr)] = i, w['name'], w['kind'], w['mode']
        for c_, k in cols:
            x[(c_, rr)] = w[k]
    # -- 供应商对账单
    x = X[DZD]
    sname, sa, sb = view['stmt']
    p = 0 if trim(sname) == '' else find([xtext(w['name']) for w in E.wl], trim(sname))
    lo = ser(sa) if sa else max(xdate(y, 1, 1), E.open)
    hi = ser(sb) if sb else V.month_end
    inw = lambda d_: isnum(d_) and lo <= d_ <= hi
    before = lambda d_: isnum(d_) and d_ < lo
    jh_ = [r for r in E.jh if r['use'] == 1 and r['party_i'] == p and p > 0]
    ly_ = [r for r in E.ly if r['party_i'] == p and p > 0]
    kc_ = [r for r in E.kc if r['party_i'] == p and p > 0]
    fy_ = [r for r in E.fy if r['party_i'] == p and r['ct'] == 2 and p > 0]
    dz_ = [r for r in E.dz if r['party_i'] == p and p > 0]
    zj_ = [r for r in E.zj if r['party_i'] == p and r['ct'] == TC['付款'] and p > 0]
    part = lambda f: (sum(r['amt'] for r in jh_ if f(r['date'])), sum(r['r_u'] for r in ly_ if f(r['dd'])),
                      sum(r['lou'] for r in kc_ if f(r['date'])), sum(r['amt_u'] for r in fy_ if f(r['date'])),
                      sum(r['okt'] for r in dz_ if f(r['date'])), -sum(r['net'] for r in zj_ if f(r['date'])))
    if p == 0:
        x[('B', 7)] = 0
        for c_ in 'CDEFGH':
            x[(c_, 7)] = 0
        x[('I', 7)] = 0
    else:
        b = part(before)
        opening = E.wl[p - 1]['ap0'] + b[0] + b[1] + b[2] + b[3] - b[4] - b[5]
        w_ = part(inw)
        x[('B', 7)] = opening
        for c_, v in zip('CDEFGH', w_):
            x[(c_, 7)] = v
        x[('I', 7)] = opening + w_[0] + w_[1] + w_[2] + w_[3] - w_[4] - w_[5]
    lists = [(ROWS['dzd_jh0'], [r for r in E.jh if p > 0 and r['use'] == 1 and r['party_i'] == p and inw(r['date'])],
              lambda r, src: (r['date'], unit_name(E, max(1, r['st'])), r['doc'], r['amt'])),
             (ROWS['dzd_dz0'], [r for r in E.dz if p > 0 and r['party_i'] == p and r['okt'] != 0 and inw(r['date'])],
              lambda r, src: (r['date'], unit_name(E, max(1, r['st'])), xtext(r['period']), r['okt'])),
             (ROWS['dzd_zj0'], [r for r in E.zj if p > 0 and r['ct'] == TC['付款'] and r['party_i'] == p and r['net'] != 0 and inw(r['date'])],
              lambda r, src: (r['date'], xtext(r['acct']), xtext(r['memo']), -r['net']))]
    for t0, rows_, f in lists:
        for i in range(1, N_LIST + 1):
            rr = t0 + i - 1
            if i > len(rows_):
                for c_ in 'ABCDE':
                    x[(c_, rr)] = ''
                continue
            vals = f(rows_[i - 1], None)
            x[('A', rr)] = i
            for c_, v in zip('BCDE', vals):
                x[(c_, rr)] = v
    # -- 资金汇总
    x = X[ZB]
    zb = V.zb()
    tot = {c_: 0 for c_ in 'DEFGHIJ'}
    for i, z in enumerate(zb):
        rr = ZB0 + i
        x[('A', rr)], x[('B', rr)], x[('C', rr)] = z['name'], z['type'], z['unit']
        for c_, k in (('D', 'A'), ('E', 'B'), ('F', 'inc'), ('G', 'out'), ('H', 'tin'), ('I', 'tout'), ('J', 'M')):
            x[(c_, rr)] = z[k]
            tot[c_] += z[k]
        x[('K', rr)] = z['note']
    t = ROWS['zb_total']
    for c_, v in tot.items():
        x[(c_, t)] = v
    u0 = ROWS['zb_unit0']
    ut = {c_: 0 for c_ in 'DEJK'}
    for u in UNITS:
        rr = u0 + u - 1
        vals = dict(D=sum(z['A'] for z in zb if z['u'] == u and z['cash']), E=sum(z['B'] for z in zb if z['u'] == u and z['cash']),
                    J=sum(z['M'] for z in zb if z['u'] == u and z['cash']), K=sum(z['M'] for z in zb if z['u'] == u and z['df']))
        for c_, v in vals.items():
            x[(c_, rr)] = v
            ut[c_] += v
    for c_, v in ut.items():
        x[(c_, u0 + HQ)] = v
    flows = V.zb_flows()
    f0 = ROWS['zb_flow0']
    colsum = [0] * (HQ + 1)
    for i, row in enumerate(flows):
        rr = f0 + i
        for j, v in enumerate(row):
            x[(CL(4 + j), rr)] = v
            colsum[j] += v
        x[(CL(4 + HQ), rr)] = sum(row)
        colsum[HQ] += sum(row)
    for j, v in enumerate(colsum):
        x[(CL(4 + j), f0 + len(flows))] = v
    ck_r, ck_c = ROWS['zb_check']
    x[(ck_c, ck_r)] = round(tot['J'] - tot['E'] - colsum[HQ], 2)
    # -- 折旧摊销
    x = X[ZJT]
    ad = V.ad
    x[('G', 5)] = sum(a['cost'] for a in ad if a['show'])
    x[('I', 5)] = sum(a['dep_m'] for a in ad if a['show'])
    x[('J', 5)] = sum(a['dep_y'] for a in ad if a['show'])
    x[('K', 5)] = sum(a['cumM'] for a in ad if a['heldM'])
    x[('L', 5)] = sum(a['cost'] - a['cumM'] for a in ad if a['heldM'])
    shown = [a for a in ad if a['show']]
    for i in range(1, N_SHOW_AD + 1):
        rr = 5 + i
        if i > len(shown):
            for c_ in 'ABDGM':
                x[(c_, rr)] = ''
            continue
        a = shown[i - 1]
        status = ('已处置' if a['heldM'] == 0 else ('已提完' if (a['n'] > 0 and a['last'] < V.mi) else ('未开始' if a['dep_m'] == 0 else '在用')))
        vals = dict(A='固定资产' if a['kind'] == 1 else '长期待摊', B=a['no'], C=unit_name(E, max(1, a['st'])), D=a['name'], E=a['cat'],
                    F=a['buy'] if isnum(a['buy']) else '', G=a['cost'], H=a['mdep'], I=a['dep_m'], J=a['dep_y'], K=a['cumM'] * a['heldM'],
                    L=(a['cost'] - a['cumM']) * a['heldM'], M=status)
        for c_, v in vals.items():
            x[(c_, rr)] = v
    # -- 首页
    x = X[HOME]
    lrM, lrY, bsM = ROWS['lr']['M'], ROWS['lr']['Y'], ROWS['bs']['M']
    L_ = lambda key, p, u: (X[LR][(ucol(UC0, u), ROWS['lr'][p][key])])
    for u in range(1, HQ + 2):
        rr = 6 + u
        vals = dict(B=L_('rev', 'M', u), C=L_('gross', 'M', u), E=L_('opex', 'M', u), F=L_('pre', 'M', u), G=L_('alloc', 'M', u),
                    H=L_('profit', 'M', u), I=L_('rev', 'Y', u), J=L_('profit', 'Y', u), K=bs['M']['lines'][u]['inv'], L=bs['M']['lines'][u]['cash'])
        vals['D'] = '' if vals['B'] == 0 else vals['C'] / vals['B']
        for c_, v in vals.items():
            x[(c_, rr)] = v
    counts = tip_counts(E)
    for i, (lab, *_rest) in enumerate(ENTRY_TIPS):
        rr = ROWS['home_tips'] + i
        x[('A', rr)] = lab
        x[('B', rr)], x[('C', rr)] = counts[lab]
    hc = ROWS['home_checks']
    tl = HQ + 1
    chk = [abs(bs['M']['lines'][tl]['check']) + abs(bs['M']['lines'][HQ]['check']),
           abs(bs['A']['lines'][tl]['check']) + abs(bs['A']['lines'][HQ]['check']),
           bs['M']['lines'][tl]['or_dc'] + bs['M']['lines'][tl]['op_dc'],
           X[QDV][('H', ro + 1)], X[QDV][('H', 4 + N_QD)], L_('profit', 'M', HQ), X[JXC][('I', 18)], abs(X[ZB][(ck_c, ck_r)]),
           0 if any(xtext(w['name']) == POS_AR for w in E.wl) else 1,
           sum(1 for j, n_ in enumerate(E.acc_name) if trim(n_) != '' and E.acc_first[j] == 0)]
    for i, v in enumerate(chk):
        x[('B', hc + i)] = v
    x[('B', ROWS['home_open'])] = ('首页年份早于开账' if y < TM.to_date(E.open).year else TM.to_date(E.open).strftime('%Y-%m-%d'))
    x[('E', 3)] = f'{T.TITLE}　　{y}年{m}月　{V.sel}'
    x[('A', 3)] = '✔ 录入本已连上'
    x[('G', 4)] = '首页月份不在开账起 36 个月内：库存、总部分摊算不到' if V.out_win else ''
    return X


def check_view(M, V, B, ck, view):
    X = report_expect(M, V, view)
    for sh, exp in X.items():
        cmp(ck, B, sh, exp, f'[{view["label"]}] ')


# ============================================================================= run
def main():
    global CLEAN
    recalc, outdir = sys.argv[1], sys.argv[2]
    CLEAN = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        demo = dict(VIEWS[2], stmt=DEMO_STMT)
        info = build107.main(outdir, recalc, fill=fill_entry_for(demo, CLEAN), fill_report=fill_report_for(demo))
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return 0
    ck = Check()
    pick = [int(x) - 1 for x in os.environ.get('A107_VIEWS', '').split(',') if x.strip()] or list(range(len(VIEWS)))
    views = [VIEWS[k] for k in pick]
    paths = [os.path.join(outdir, f'test107_v{k + 1}.xlsx') for k in pick]
    if '--reuse' not in sys.argv:
        for view, path in zip(views, paths):
            info = build107.recalc_merged(path, recalc, fill_entry_for(view, CLEAN), fill_report_for(view))
            print(view['label'], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
            ck.eq(f'{view["label"]} 公式错误', info.get('total_errors'), 0)
    else:
        report107.build_report(Workbook(), ext=False)              # ROWS
    sheets = [s for s in ENTRY_SHEETS if s != MSG] + [HOME, LR, MR, BSH, XS, JXC, FYF, GZH, QDV, YF, DZD, ZB, ZJT]
    for k, (view, path) in enumerate(zip(views, paths)):
        B = Book(grab(path, sheets))
        E = TM.Entry(CLEAN, view.get('cfg'))
        M = TM.Model(E)
        check_entry(E, B, ck, only_set=k > 0)
        V = TM.View(M, view['b4'], view['d4'], view['f4'])
        check_view(M, V, B, ck, view)
        print(view['label'], 'checked', ck.n, 'so far,', len(ck.bad), 'bad')
    ck.report('A107 test' + (' (--clean)' if CLEAN else ''))
    with open(os.path.join(outdir, 'test107_fail.txt'), 'w', encoding='utf-8') as f:
        f.write(''.join(f'  ✘ {b}\n' for b in ck.bad))
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
