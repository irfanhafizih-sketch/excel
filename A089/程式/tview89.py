"""Compare the model (tmodel89) with the recalculated merged workbook (第三版): every 底稿 column that matters, the entry book's
defaults and running results, and the visible reports' numbers. Columns are found through the defined names (rbase89.NAMES after
build_report(ext=False) on a fresh workbook: the same layout as the file)."""
import math
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.utils import column_index_from_string as CI

import plitems89 as PI
from layout89 import *
import rbase89 as RB
from rbase89 import N_PARTY, NXD, POFF
from tmodel89 import isnum, N, rnd, tr, AGE_BUCKETS, WD_DIMS


class Checker:
    def __init__(self, label=''):
        self.label = label
        self.ok = 0
        self.bad = []

    def eq(self, what, got, exp, tol=0.006):
        g = got if isnum(got) else (0 if got in (None, '') else got)
        e = exp if isnum(exp) else (0 if exp in (None, '') else exp)
        if isnum(g) and isnum(e):
            good = abs(g - e) <= tol + 1e-9 * max(abs(g), abs(e))
        else:
            good = tr(g) == tr(e)
        if good:
            self.ok += 1
        else:
            self.bad.append((what, got, exp))
        return good

    def report(self, limit=60):
        print(f'{self.label}: {self.ok} ok, {len(self.bad)} 不对')
        for w, g, e in self.bad[:limit]:
            print(f'   ✗ {w}: 表 {g!r}  模型 {e!r}')
        return not self.bad


_LAYOUT = {}


def names():
    """the defined names of the report book's layout (built once on a throw-away workbook)"""
    if not _LAYOUT:
        from report89 import build_report
        wb = Workbook()
        wb.remove(wb.active)
        build_report(wb, ext=False)
        _LAYOUT.update(RB.NAMES)
    return _LAYOUT


def col_of(name):
    """(sheet, column letter, first row) of a 底稿 column name like xd_amt"""
    ref = names()[name]
    sheet, rng_ = ref.split('!')
    sheet = sheet.strip("'")
    a = rng_.split(':')[0].replace('$', '')
    col_ = ''.join(ch for ch in a if ch.isalpha())
    row = int(''.join(ch for ch in a if ch.isdigit()))
    return sheet, col_, row


def column(src, name, n):
    sheet, col_, r0 = col_of(name)
    ws = src[sheet]
    c = CI(col_)
    return [ws.cell(r0 + i, c).value for i in range(n)]


def cmp_table(C, src, prefix, rows, keys, n=None, only=None, tol=0.006):
    """rows: list of model dicts (row i-1 ↔ the i-th 底稿 row); keys: the columns to compare"""
    n = n or len(rows)
    for k in keys:
        vals = column(src, f'{prefix}_{k}', n)
        for i, r in enumerate(rows[:n]):
            if only and not only(r):
                continue
            exp = r.get(k, 0)
            if isinstance(exp, bool):
                exp = int(exp)
            C.eq(f'{prefix}_{k}[{i + 1}]', vals[i], exp, tol)


XD_KEYS = ['d', 'k', 'biz', 'bt', 'cus', 'sp', 'rt', 'p', 'q', 'gh', 'price', 'amt', 'djp', 'djamt', 'gk', 'inv', 'js', 'who', 'gkr',
           'cstd', 'okey', 'fr2', 'odj', 'eshare', 'exp', 'expsp', 'kd', 'burden', 'net', 'self', 'gkp', 'burp', 'avg', 'cost', 'ar',
           'pid', 'prow', 'arpos', 'arneg', 'cumb', 'pe', 'ps', 'pq', 'wfe', 'wfs', 'due', 'hold', 'back', 'unrel', 'opene', 'gbiz',
           'openq', 'days', 'odq', 'age', 'tr', 'oq', 'bp', 'b1', 'b2', 'b3', 'pf', 'feec', 'fee', 'dept', 'sup', 'err', 'warn', 'ok']
GD_KEYS = ['has', 'd', 'k', 'id', 'idu', 'ik', 'pre', 'sup', 'p', 'biz', 'bt', 'q', 'price', 'amt', 'grp', 'disc', 'net', 'trk', 'tr',
           'bp', 'bal', 'err', 'warn', 'st']
ZD_KEYS = ['d', 'mi', 'pre', 'acct', 'cat', 'ct', 'pli', 'opid', 'peer', 'inc', 'out', 'net', 'err', 'pc', 'warn', 'st', 'ok', 'cls',
           'peer_t2', 'prow', 'tf', 'ff', 'w1f', 'w2f', 'hf', 'duf', 'ddf', 'of', 'lf', 'eqf', 'plx', 'poolx', 'pend']
QK_KEYS = ['biz', 'p', 'q', 'price', 'amt', 'err', 'ok', 'bp']
QY_KEYS = ['it', 'opid', 'odept', 'amt', 'err', 'ok', 'prow', 't', 'du', 'dd', 'o', 'l', 'f', 'w1', 'w2', 'h', 'inv']
GZ_KEYS = ['m', 'mend', 'mi', 'ry', 'base', 'sen', 'bonus', 'travel', 'ins1', 'ins2', 'ins3', 'ins4', 'oded', 'gross', 'ins', 'pay',
           'exp', 'err', 'ok', 'pid', 'prow']
HB_KEYS = ['m', 'mend', 'mi', 'cus', 'p', 'amt', 'err', 'ok', 'pid', 'prow', 'sp', 'dept']
TZ_KEYS = ['d', 'mi', 'at', 'opid', 'amt', 'err', 'ok', 'prow', 't', 'w1', 'f', 'credit']
FY_KEYS = ['biz', 'k', 'err', 'ok', 'bk', 'tot'] + FY_FEES
SD_KEYS = ['on', 'b1', 'b2', 'b3', 'np', 'ex', 'f1', 'f2', 'f3a', 'f3b', 'f5', 'f6', 'calc', 'er3', 'bill', 'ytot', 'fee', 'xcalc',
           'factor', 'unal', 'burden', 'sales'] + ['y' + f for f in FY_FEES]
WD_KEYS = (['first', 'sp', 'dept', 't0', 'te', 'tq', 'tq0', 'qsale', 'qpur', 'qcash', 'qadj', 'qopen', 'qod'] + list(AGE_BUCKETS)
           + [f'{d}{s}' for d in WD_DIMS for s in ('e', 'q', 'q0')] + ['inv0', 'eqe', 'hold', 'ar_l', 'ap_l'])
MD_KEYS = (['on', 'sales', 'rebate', 'oinc', 'mat', 'dist', 'hb', 'rpt'] + list(PI.EXP_KEY.values())
           + ['rev', 'cost', 'exp', 'gp', 'profit', 'eq', 'unal', 'gk', 'dj', 'fee', 'bur'])
AC_KEYS = ['first', 'open', 'be', 'bs', 'bq0', 'bq']
RD_KEYS = ['on', 'sales', 'dj', 'gk', 'bur', 'due', 'hold', 'back', 'adj', 'pay', 'self', 'm3ar', 'paid', 'act', 'ck']


def compare_ledgers(m, src, C):
    cmp_table(C, src, 'xd', m.xd, XD_KEYS, only=lambda r: r['has'] or r['pid'])
    cmp_table(C, src, 'gd', m.gd, GD_KEYS, only=lambda r: r['has'])
    cmp_table(C, src, 'zd', m.zd, ZD_KEYS)
    cmp_table(C, src, 'qk', m.qk, QK_KEYS)
    cmp_table(C, src, 'qy', m.qy, QY_KEYS)
    cmp_table(C, src, 'gz', m.gz, GZ_KEYS, only=lambda r: r['ok'] or r['err'])
    cmp_table(C, src, 'hb', m.hb, HB_KEYS, only=lambda r: r['ok'] or r['err'])
    cmp_table(C, src, 'tz', m.tz, TZ_KEYS, only=lambda r: r['ok'] or r['err'])
    cmp_table(C, src, 'fy', m.fy, FY_KEYS)
    sd = [m.sd[(b, k)] for b in range(1, N_SY + 1) for k in range(NM)]
    cmp_table(C, src, 'sd', sd, SD_KEYS, tol=0.006)
    # 库存底稿: the monthly average of every product that moves
    kd = []
    for p in range(1, N_SP + 1):
        for k in range(NM):
            kd.append(dict(avg=m.avg[(p, k)], p=p))
    moving = {x['p'] for x in m.xd if x['p']} | {g['p'] for g in m.gd if g['tr']} | {q['p'] for q in m.qk if q['ok']}
    cmp_table(C, src, 'kd', kd, ['avg'], only=lambda r: r['p'] in moving, tol=1e-6)
    wd = [m.wd[i] for i in range(1, N_PARTY + 1)]
    cmp_table(C, src, 'wd', wd, WD_KEYS, only=lambda r: r.get('first'))
    cmp_table(C, src, 'md', m.md, MD_KEYS)
    cmp_table(C, src, 'ac', m.ac, AC_KEYS)
    cmp_table(C, src, 'rd', m.rd, RD_KEYS)


# ===================================================================================== the entry book: defaults and running results
def covered(m, sheet):
    """cells inside a merged range other than its top-left one (they hold nothing)"""
    out = set()
    wb = m.fsrc if m.fsrc is not None else m.src
    for rg in wb[sheet].merged_cells.ranges:
        for r in range(rg.min_row, rg.max_row + 1):
            for cc in range(rg.min_col, rg.max_col + 1):
                if (r, cc) != (rg.min_row, rg.min_col):
                    out.add((r, cc))
    return out


def compare_entry(m, src, C):
    c = m.cell
    gcov = covered(m, GJ)
    # 销售录入 defaults
    for i in range(N_XS):
        er = XS_R0 + i
        x = m.xd[N_QY + i]
        if not (x['has']):
            continue
        g = lambda k: c(XS, XSc[k], er)
        cus = m.L_kh.idx(tr(g('cus')))
        kh = m.kh[cus - 1] if cus else None
        for k, exp in (('biz', kh and m.sy[kh['biz'] - 1]['name'] if (kh and kh['biz']) else None),
                       ('sp', kh and kh['sp_t'] if kh else None)):
            if m.typed(XS, XSc[k], er) is None and kh:
                C.eq(f'销售录入{XSc[k]}{er}默认', g(k), exp or '')
        p = m.L_sp.idx(tr(g('prod')))
        d = int(x['d']) if x['d'] else 0
        if m.typed(XS, XSc['price'], er) is None and p:
            C.eq(f'销售录入{XSc["price"]}{er}默认单价', g('price'), m.price_at('gh', p, d))
        if isnum(g('qty')) and isnum(g('price')):
            C.eq(f'销售录入{XSc["amt"]}{er}金额', g('amt'), rnd(g('qty') * g('price')))
        if m.typed(XS, XSc['dj'], er) is None and p:
            C.eq(f'销售录入{XSc["dj"]}{er}默认底价', g('dj'), m.price_at('dj', p, d))
        if isnum(g('qty')) and isnum(g('dj')):
            C.eq(f'销售录入{XSc["djamt"]}{er}底价结算', g('djamt'), rnd(g('qty') * g('dj')))
        if m.typed(XS, XSc['settle'], er) is None and kh:
            C.eq(f'销售录入{XSc["settle"]}{er}默认结款方式', g('settle'), tr(c(KH, KHc['settle'], KH_R0 + cus - 1)))
        if m.typed(XS, XSc['days'], er) is None and kh:
            kd_ = c(KH, KHc['days'], KH_R0 + cus - 1)
            jr = m.L_js.idx(tr(g('settle')))
            jd = c(KH, JSc['days'], JS_R0 + jr - 1) if jr else None
            C.eq(f'销售录入{XSc["days"]}{er}默认帐期', g('days'), kd_ if isnum(kd_) else (jd if isnum(jd) else ''))
        if m.typed(XS, XSc['invamt'], er) is None:
            C.eq(f'销售录入{XSc["invamt"]}{er}默认发票金额', g('invamt'), g('amt') if (tr(g('inv')) == '是' and isnum(g('amt'))) else '')
    # 采购录入 defaults
    for i in range(N_GJ):
        er = GJ_R0 + i
        gr = m.gd[i]
        if not gr['has']:
            continue
        g = lambda k: c(GJ, GJc[k], er)
        p = m.L_sp.idx(tr(g('prod')))
        if m.typed(GJ, GJc['sup'], er) is None and p:
            C.eq(f'采购录入{GJc["sup"]}{er}默认供应商', g('sup'), m.sp[p - 1]['sup_t'])
        if m.typed(GJ, GJc['price'], er) is None and p:
            C.eq(f'采购录入{GJc["price"]}{er}默认进货价', g('price'), m.price_at('cost', p, int(gr['d']) if gr['d'] else 0))
        if isnum(g('qty')) and isnum(g('price')):
            C.eq(f'采购录入{GJc["amt"]}{er}金额', g('amt'), rnd(g('qty') * g('price')))
        if m.typed(GJ, GJc['invamt'], er) is None and isnum(g('amt')) and (er, CI(GJc['invamt'])) not in gcov:
            C.eq(f'采购录入{GJc["invamt"]}{er}默认发票金额', g('invamt'), g('amt') - N(g('disc')))
    # 资金录入 running balance per account (row order; 内部转账: the 对方账户 gets the other side)
    bal = {a['name'].lower(): a['open'] for a in m.acc if a['name']}
    for i in range(N_ZJ):
        er = ZJ_R0 + i
        g = lambda k: c(ZJ, ZJc[k], er)
        a = tr(g('acct')).lower()
        one = (isnum(g('inc')) and tr(g('out')) == '') or (isnum(g('out')) and tr(g('inc')) == '')
        okrow = isnum(serial_or_none(g('date'))) and int(serial_or_none(g('date'))) >= m.open and a in bal and one
        if okrow:
            n = N(g('inc')) - N(g('out'))
            bal[a] += n
            C.eq(f'资金录入{ZJc["bal"]}{er}余额', g('bal'), bal[a])
            peer = tr(g('peer')).lower()
            if tr(g('cat')) and m.L_cat.idx(tr(g('cat'))) and m.cat[m.L_cat.idx(tr(g('cat'))) - 1]['ct'] == CT['内部转账'] \
                    and peer in bal and peer != a:
                bal[peer] -= n
    # 实时自动库存: 入库、销售、库存 of every listed row
    for b in range(1, N_KCB + 1):
        Ck = kc_cols(b)
        hdr = tr(c(KC, Ck['biz'], KC_HR))
        for i in range(N_KC):
            er = KC_R0 + i
            prod = tr(c(KC, Ck['prod'], er))
            if not prod:
                continue
            biz = tr(c(KC, Ck['biz'], er)) or hdr
            qin = sum(N(c(GJ, GJc['qty'], GJ_R0 + j)) for j in range(N_GJ)
                      if tr(c(GJ, GJc['biz'], GJ_R0 + j)) == biz and tr(c(GJ, GJc['prod'], GJ_R0 + j)) == prod
                      and isnum(serial_or_none(c(GJ, GJc['idate'], GJ_R0 + j)))
                      and serial_or_none(c(GJ, GJc['idate'], GJ_R0 + j)) >= m.open)
            ret = sum(N(c(XS, XSc['qty'], XS_R0 + j)) for j in range(N_XS)
                      if tr(c(XS, XSc['biz'], XS_R0 + j)) == biz and tr(c(XS, XSc['prod'], XS_R0 + j)) == prod
                      and N(c(XS, XSc['qty'], XS_R0 + j)) < 0 and isnum(serial_or_none(c(XS, XSc['date'], XS_R0 + j)))
                      and serial_or_none(c(XS, XSc['date'], XS_R0 + j)) >= m.open)
            out = sum(N(c(XS, XSc['qty'], XS_R0 + j)) for j in range(N_XS)
                      if tr(c(XS, XSc['biz'], XS_R0 + j)) == biz and tr(c(XS, XSc['prod'], XS_R0 + j)) == prod
                      and N(c(XS, XSc['qty'], XS_R0 + j)) > 0 and isnum(serial_or_none(c(XS, XSc['date'], XS_R0 + j)))
                      and serial_or_none(c(XS, XSc['date'], XS_R0 + j)) >= m.open)
            C.eq(f'实时自动库存{Ck["qin"]}{er}入库', c(KC, Ck['qin'], er), qin - ret)
            C.eq(f'实时自动库存{Ck["qout"]}{er}销售', c(KC, Ck['qout'], er), out)
            qc = N(c(KC, Ck['q0'], er)) + qin - ret - out
            C.eq(f'实时自动库存{Ck["qc"]}{er}库存', c(KC, Ck['qc'], er), qc)
            safe = c(KC, Ck['safe'], er)
            exp = '负库存' if qc < 0 else ('低于安全库存' if (isnum(safe) and qc < safe) else '')
            C.eq(f'实时自动库存{Ck["remind"]}{er}提醒', c(KC, Ck['remind'], er), exp)
    compare_entry_fifo(m, src, C)
    compare_entry_more(m, src, C)


def serial_or_none(v):
    from tmodel89 import serial
    s = serial(v)
    return s


# ===================================================================================== the visible reports
def find_row(ws, text, col=1, start=1, end=None):
    for r in range(start, (end or ws.max_row) + 1):
        if tr(ws.cell(r, col).value) == text:
            return r
    return None


def compare_reports(m, src, C):
    from report89a import PL_ROW
    # ---- 利润分析表: 本月、本年
    pl = src[RB.PLS]
    k = m.sel_k
    for key, row in PL_ROW.items():
        if key in ('rev', 'cost', 'exp', 'profit'):
            mon = m.md[k][key] if 0 <= k < NM else 0
            yr = sum(x[key] for x in m.md if x['y'] == m.y and x['k'] <= k)
        elif key in PI.GROUPS or key == 'profit':
            continue
        else:
            mon = m.md[k][key] if 0 <= k < NM else 0
            yr = sum(x[key] for x in m.md if x['y'] == m.y and x['k'] <= k)
        C.eq(f'利润分析表 D{row} {key}', pl.cell(row, 4).value, mon)
        C.eq(f'利润分析表 E{row} {key}', pl.cell(row, 5).value, yr)
    # ---- 资产负债表 (资金状况)
    zk = src[RB.ZK]
    Tn = {}
    for r in range(5, 60):
        n = zk.cell(r, 8).value
        if isinstance(n, str) and n.startswith('zk_T'):
            Tn[int(n[4:])] = N(zk.cell(r, 9).value)
    T = expected_T(m)
    for s, v in T.items():
        C.eq(f'资产负债表 zk_T{s}', Tn.get(s), v)
    r_chk = find_row(zk, '差额（资产金额－应有的）', col=2)
    C.eq('资产负债表 核对（应该是 0）', zk.cell(r_chk, 4).value, 0, tol=0.011)
    # ---- 客户利润分析表 (the model by customer in its period)
    kl = src[RB.KLR]
    mode = {'本月': 1, '本年': 2, '区间': 3}.get(tr(kl['B3'].value), 2)
    lo, hi = {1: (m.mstart0, m.mend), 2: (m.ypoint, m.mend), 3: (m.q_lo0, m.q_hi)}[mode]
    spf = m.person(tr(kl['E3'].value))
    agg = defaultdict(lambda: defaultdict(float))
    for x in m.xd:
        if x['ok'] and x['blk'] == 2 and x['cus'] and lo < x['d'] <= hi and (spf == 0 or x['sp'] == spf):
            a = agg[x['cus']]
            for kk in ('amt', 'cost', 'gkp', 'fee', 'burp'):
                a[kk] += x[kk]
    for h in m.hb:
        if h['ok'] and lo < h['mend'] <= hi and (spf == 0 or m.kh[h['cus'] - 1]['sp'] == spf):
            agg[h['cus']]['hb'] += h['amt']
    listed = [(j, a) for j, a in agg.items() if m.L_kh.first(j) and abs(a['amt']) + abs(a['cost']) + abs(a['hb']) >= 0.005]
    listed.sort(key=lambda t: (-rnd(t[1]['amt'] * 100, 0), t[0]))
    for n_, (j, a) in enumerate(listed[:40]):
        rr = 8 + n_
        C.eq(f'客户利润分析表 A{rr}', kl.cell(rr, 1).value, m.kh[j - 1]['name'])
        C.eq(f'客户利润分析表 D{rr}', kl.cell(rr, 4).value, a['amt'])
        C.eq(f'客户利润分析表 E{rr}', kl.cell(rr, 5).value, a['cost'])
        C.eq(f'客户利润分析表 H{rr}', kl.cell(rr, 8).value, a['gkp'])
        C.eq(f'客户利润分析表 I{rr}', kl.cell(rr, 9).value, a['fee'] - a['burp'])
        C.eq(f'客户利润分析表 J{rr}', kl.cell(rr, 10).value, a['hb'])
        C.eq(f'客户利润分析表 K{rr}', kl.cell(rr, 11).value, a['amt'] - a['cost'] - a['gkp'] - (a['fee'] - a['burp']) - a['hb'])
    C.eq('客户利润分析表 合计 D6', kl['D6'].value, sum(a['amt'] for _j, a in listed))
    # ---- 产品利润分析 (本月 or 本年)
    cb = src[RB.CB]
    yearly = tr(cb['B3'].value) == '本年'
    lo, hi = (m.ypoint if yearly else m.mstart0), m.mend
    pa = defaultdict(lambda: defaultdict(float))
    for x in m.xd:
        if x['ok'] and x['blk'] == 2 and lo < x['d'] <= hi:
            a = pa[x['p']]
            for kk in ('amt', 'cost', 'djamt', 'gkp', 'fee', 'burp'):
                a[kk] += x[kk]
    for h in m.hb:
        if h['ok'] and lo < h['mend'] <= hi:
            pa[h['p']]['hb'] += h['amt']
    rr = 9
    for p in range(1, N_SP + 1):
        a = pa.get(p)
        if not m.sp[p - 1]['name'] or a is None or abs(a['amt']) + abs(a['cost']) + abs(a['djamt']) + abs(a['hb']) < 0.005:
            continue
        C.eq(f'产品利润分析 A{rr}', cb.cell(rr, 1).value, m.sp[p - 1]['name'])
        C.eq(f'产品利润分析 D{rr}', cb.cell(rr, 4).value, a['amt'])
        C.eq(f'产品利润分析 H{rr}', cb.cell(rr, 8).value, a['amt'] - a['cost'] - a['gkp'] - (a['fee'] - a['burp']) - a['hb'])
        rr += 1
    # ---- 业务员工资 ①
    yg = src[RB.YWG]
    rr = 6
    for r in m.rd:
        if not r['act']:
            continue
        C.eq(f'业务员工资 A{rr}', yg.cell(rr, 1).value, r['name'])
        for col_, key in zip('CDEFGHIJK', ('sales', 'dj', 'gk', 'bur', 'due', 'hold', 'back', 'adj', 'pay')):
            C.eq(f'业务员工资 {col_}{rr} {key}', yg.cell(rr, CI(col_)).value, r[key])
        C.eq(f'业务员工资 L{rr} self', yg.cell(rr, 12).value, r['self'])
        C.eq(f'业务员工资 N{rr} m3ar', yg.cell(rr, 14).value, r['m3ar'])
        rr += 1
    # ---- 未回款, 应收汇总 totals
    wh = src[RB.WHK]
    C.eq('未回款 K6 合计', wh['K6'].value, sum(x['openq'] for x in m.xd if x['openq'] > 0.005))
    ys = src[RB.YSH]
    lst = [w for w in m.wd.values() if w.get('ar_l')]
    C.eq('应收汇总 H6 期末合计', ys['H6'].value, sum(w['tq'] for w in lst))
    C.eq('应收汇总 D6 期初合计', ys['D6'].value, sum(w['tq0'] for w in lst))
    # ---- 过票费用 (首页 month)
    gp = src[RB.GPF]
    for b in range(1, N_SY + 1):
        if not m.L_sy.first(b) or not (0 <= k < NM):
            continue
        v = m.sd[(b, k)]
        rr = 5 + b
        C.eq(f'过票费用 {b} 用的', gp.cell(rr, 2 + 12).value, v['fee'])
        C.eq(f'过票费用 {b} 公司负担', gp.cell(rr, 2 + 14).value, v['fee'] - v['burden'])


def expected_T(m):
    """the sections of 资产负债表 at 月末 from the model"""
    X = m.mend
    wd = [w for w in m.wd.values() if w.get('first')]
    qo = sum(q['o'] for q in m.qy if q['prow'] == 0)
    pend = sum(z['pend'] for z in m.zd if z['d'] <= X)
    T = {1: sum(a['be'] for a in m.ac if a['first']), 2: sum(w['due'] for w in wd if w['due'] > 0),
         3: sum(w['oe'] for w in wd if w['oe'] > 0) + max(0, qo), 4: sum(w['te'] for w in wd if w['t'] == 4 and w['te'] > 0),
         5: sum(w['te'] for w in wd if w['t'] < 4 and w['te'] > 0),
         6: (sum(q['amt'] for q in m.qk if q['ok']) + sum(g['net'] for g in m.gd if g['tr'] and g['idu'] <= X)
             - sum(x['cost'] for x in m.xd if x['tr'] and x['d'] <= X) + sum(w['inv0'] for w in wd)),
         7: (sum(g['net'] for g in m.gd if g['trk'] and g['pre']) + sum(g['net'] for g in m.gd if g['trk'] and not g['pre'] and g['d'] <= X)
             - sum(g['net'] for g in m.gd if g['tr'] and g['idu'] <= X)),
         8: max(0, pend), 9: sum(w['le'] for w in wd), 10: sum(w['dde'] for w in wd),
         11: -sum(w['te'] for w in wd if w['t'] == 4 and w['te'] < 0), 12: sum(w['fe'] for w in wd if w['t'] == 2),
         13: sum(w['w2e'] for w in wd if w['t'] == 3) + sum(q['w2'] for q in m.qy if q['prow'] == 0),
         14: sum(w['w1e'] for w in wd if w['t'] == 3) + sum(q['w1'] for q in m.qy if q['prow'] == 0),
         15: (sum(w['he'] for w in wd if w['t'] == 1) + sum(q['h'] for q in m.qy if q['prow'] == 0)
              + sum(z['hf'] for z in m.zd if z['prow'] == 0 and z['d'] <= X)),
         16: -sum(w['te'] for w in wd if w['t'] < 4 and w['te'] < 0), 17: -sum(w['oe'] for w in wd if w['oe'] < 0) + max(0, -qo),
         18: max(0, -pend)}
    return {s: rnd(v) for s, v in T.items()}


def compare_reports2(m, src, C):
    """more of the visible reports: 人员利润分析表 ①, 应付汇总 sections, 保证金台账, 红包汇总, 费用明细, 首页 problem counts"""
    k = m.sel_k
    # ---- 人员利润分析表 ① (period by its selector)
    rp = src[RB.YWC]
    mode = {'本月': 1, '本年': 2, '区间': 3}.get(tr(rp['E3'].value), 2)
    lo, hi = {1: (m.mstart0, m.mend), 2: (m.ypoint, m.mend), 3: (m.q_lo0, m.q_hi)}[mode]
    agg = defaultdict(lambda: defaultdict(float))
    for x in m.xd:
        if x['ok'] and x['sp'] and x['blk'] == 2 and lo < x['d'] <= hi:
            a = agg[x['sp']]
            for kk in ('amt', 'cost', 'gkp', 'fee', 'burp', 'djamt', 'net', 'self'):
                a[kk] += x[kk]
    for h in m.hb:
        if h['ok'] and h['sp'] and lo < h['mend'] <= hi:
            agg[h['sp']]['hb'] += h['amt']
    rows = [j for j in range(1, N_RY + 1) if m.L_ry.first(j) and j in agg
            and abs(agg[j]['amt']) + abs(agg[j]['cost']) + abs(agg[j]['hb']) >= 0.005]
    r_t = find_row(rp, '合计')
    rr = r_t + 2
    for j in rows:
        a = agg[j]
        C.eq(f'人员利润分析表 A{rr}', rp.cell(rr, 1).value, m.ry[j - 1]['name'])
        for col_, v in (('C', a['amt']), ('D', a['cost']), ('F', a['gkp']), ('G', a['fee'] - a['burp']), ('H', a['hb']),
                        ('K', a['djamt']), ('L', a['net']), ('M', a['self'])):
            C.eq(f'人员利润分析表 {col_}{rr}', rp.cell(rr, CI(col_)).value, v)
        C.eq(f'人员利润分析表 I{rr}', rp.cell(rr, 9).value, a['amt'] - a['cost'] - a['gkp'] - (a['fee'] - a['burp']) - a['hb'])
        rr += 1
    tot = defaultdict(float)
    for x in m.xd:
        if x['blk'] == 2 and lo < x['d'] <= hi:
            for kk in ('amt', 'cost', 'gkp'):
                tot[kk] += x[kk]
    C.eq('人员利润分析表 合计 C', rp.cell(r_t, 3).value, tot['amt'])
    C.eq('人员利润分析表 合计 D', rp.cell(r_t, 4).value, tot['cost'])
    # ---- 应付汇总: section totals (期末)
    yf = src[RB.YFH]
    wd = [w for w in m.wd.values() if w.get('first')]
    exp_end = {1: sum(-w['tq'] for w in wd if w['t'] == 4 and w.get('ap_l') is not None and _yf_on(w, 1)),
               2: sum(w['fq'] for w in wd if w['t'] == 2 and _yf_on(w, 2)),
               3: sum(w['w1q'] for w in wd if w['t'] == 3 and _yf_on(w, 3))
               + sum(q['w1'] for q in m.qy if q['prow'] == 0) + sum(z['w1f'] for z in m.zd if z['prow'] == 0 and z['d'] <= m.q_hi),
               4: sum(w['w2q'] for w in wd if w['t'] == 3 and _yf_on(w, 4))
               + sum(q['w2'] for q in m.qy if q['prow'] == 0) + sum(z['w2f'] for z in m.zd if z['prow'] == 0 and z['d'] <= m.q_hi),
               5: sum(w['hq'] for w in wd if w['t'] == 1 and _yf_on(w, 5))
               + sum(q['h'] for q in m.qy if q['prow'] == 0) + sum(z['hf'] for z in m.zd if z['prow'] == 0 and z['d'] <= m.q_hi)}
    r = 1
    for s in range(1, 6):
        r = find_row(yf, '合计', start=r + 1)
        C.eq(f'应付汇总 第{s}段 期末合计', yf.cell(r, 6).value, exp_end[s])
    # ---- 保证金台账 totals = 资产负债表
    bz = src[RB.BZJ]
    r1 = find_row(bz, '合计')
    r2 = find_row(bz, '合计', start=r1 + 1)
    C.eq('保证金台账 上游月末合计', bz.cell(r1, 5).value, sum(w['due'] for w in wd))
    C.eq('保证金台账 下游月末合计', bz.cell(r2, 5).value, sum(w['dde'] for w in wd))
    # ---- 红包汇总: 月末没发 total = 资产负债表 应返红包
    hb = src[RB.HBH]
    C.eq('红包汇总 P5 月末没发合计', hb['P5'].value, expected_T(m)[15])
    # ---- 费用明细 ① every month of the year
    fy = src[RB.FYM]
    lines = [('dist', 6), ('rpt', 7)] + [(f'e{i + 1}', 8 + i) for i in range(len(PL_EXP_ITEMS))]
    for key, rr in lines:
        for mth in range(1, 13):
            km = m.y * 12 + mth - m.open_mi
            exp = m.md[km][key] if (0 <= km < NM and km <= k) else ''
            C.eq(f'费用明细 {key} {mth}月', fy.cell(rr, 1 + mth).value, exp)
    # ---- 首页: problems per entry sheet (red / 注意)
    h = src[RB.HOME]
    cnt = {}
    red = lambda rows: sum(1 for r in rows if r['err'])
    cnt[XS] = (sum(1 for x in m.xd[N_QY:] if x['err']), sum(1 for x in m.xd[N_QY:] if not x['err'] and x['warn']))
    cnt[GJ] = (red(m.gd), sum(1 for g in m.gd if not g['err'] and g['warn'] > 1))
    cnt[ZJ] = (sum(1 for z in m.zd if z['err'] or (z['pc'] and not z['pre'])), sum(1 for z in m.zd if not z['err'] and not (z['pc'] and not z['pre'])
                                                                              and z['warn'] > 1))
    cnt[QY] = (red(m.qy), 0)
    cnt[TZ] = (red(m.tz), 0)
    cnt[GZ] = (red(m.gz), 0)
    cnt[HB] = (red(m.hb), 0)
    cnt[KC] = (red(m.qk), 0)
    for r_ in range(16, 60):
        lab = tr(h.cell(r_, 1).value)
        if lab in cnt:
            C.eq(f'首页 {lab} 红字', h.cell(r_, 2).value, cnt[lab][0])
            C.eq(f'首页 {lab} 注意', h.cell(r_, 3).value, cnt[lab][1])


def _yf_on(w, s):
    """the 应付汇总 lists a party in section s when any of its numbers there is not 0 — the totals do not depend on it"""
    return True


# ===================================================================================== 录入本: 已收／已付 (先欠先还 by row order),
# 核销状态 defaults, 逾期天数 and the three dashboards — entry89's rules worked out again here from the book's own 应收额／欠款对象
# (销售录入) and 应付／供应商键 (采购录入) helper values; check_entry_keys() compares those with the model
def compare_entry_fifo(m, src, C):
    from tmodel89 import serial
    c = m.cell
    low = lambda v: tr(v).lower()
    raw = lambda v: '' if v is None else str(v).lower()            # a cell as a SUMIFS / MATCH range sees it (not trimmed)
    nkey = lambda v: tr(v).replace('（', '(').replace('）', ')').lower()
    opn = m.open
    cut = serial(c(JC, JC_HV, JR0 + 2))
    first = lambda d, k, v: d.setdefault(k, v)
    cats, accs = {}, {}
    for r in range(JR0, CAT1 + 1):
        v = c(JC, CATc['name'], r)
        if tr(v):
            first(cats, raw(v), tr(c(JC, CATc['type'], r)))
    for r in range(JR0, ACC1 + 1):
        v = c(JC, ACCc['name'], r)
        if tr(v):
            first(accs, raw(v), N(c(JC, ACCc['open'], r)))

    def reg(sh, col, r0, r1):
        d = {}
        for r in range(r0, r1 + 1):
            v = c(sh, col, r)
            if tr(v):
                first(d, raw(v), r - r0 + 1)
        return d
    regs = {1: reg(KH, KHc['name'], KH_R0, KH1), 2: reg(SY, SYc['name'], SY_R0, SY1), 3: reg(RY, RYc['name'], RY_R0, RY1)}
    # 资金录入: 收货款 by (the first list the 对象 is in, name); 付货款 by 供应商键; the rows for the dashboard
    rec, spay, zrows = defaultdict(float), defaultdict(float), []
    for r in range(ZJ_R0, ZJ1 + 1):
        d = serial(c(ZJ, ZJc['date'], r))
        a, inc, out = c(ZJ, ZJc['acct'], r), c(ZJ, ZJc['inc'], r), c(ZJ, ZJc['out'], r)
        fi, fo = inc not in (None, ''), out not in (None, '')
        ok = (isnum(d) and int(d) >= opn and tr(a) != '' and low(a) in accs and (fi or fo) and not (fi and fo)
              and (not fi or isnum(inc)) and (not fo or isnum(out)))
        if not ok:
            continue
        cat = c(ZJ, ZJc['cat'], r)
        ctype = cats.get(low(cat), '') if tr(cat) else ''
        peer = c(ZJ, ZJc['peer'], r)
        pk = tr(peer) if (ctype == '内部转账' and tr(peer) and low(peer) in accs and low(peer) != low(a)) else ''
        o = c(ZJ, ZJc['obj'], r)
        ot = next((t for t in (1, 2, 3) if low(o) in regs[t]), 4) if tr(o) else 0
        net = N(inc) - N(out)
        if ctype == '收货款' and 1 <= ot <= 3:
            rec[(ot, low(o))] += net
        if ctype == '付货款':
            spay[nkey(o)] += net
        zrows.append((d, low(a), pk.lower(), N(inc), N(out)))
    adj, rebate = defaultdict(float), defaultdict(float)
    for r in range(TZ_R0, TZ1 + 1):
        amt, d = c(TZ, TZc['amt'], r), serial(c(TZ, TZc['date'], r))
        if not isnum(amt) or not isnum(d) or d < opn:
            continue
        t = raw(c(TZ, TZc['atype'], r))
        if t in ('客户折让', '坏账核销'):
            adj[raw(c(TZ, TZc['obj'], r))] += amt
        elif t == '厂家返利':
            rebate[nkey(c(TZ, TZc['obj'], r))] += amt
    opening, qpre, qpay = defaultdict(float), defaultdict(float), defaultdict(float)
    for r in range(QY_R0, QY1 + 1):
        amt = c(QY, QYc['amt'], r)
        if not isnum(amt):
            continue
        it, o = raw(c(QY, QYc['item'], r)), c(QY, QYc['obj'], r)
        if it == '应收账款':
            opening[raw(o)] += amt
        elif it == '预付货款':
            qpre[nkey(o)] += amt
        elif it == '应付货款':
            qpay[nkey(o)] += amt
    # ---------------------------------------------------------------- 销售录入
    # the book's 应收额 and 欠款对象 against the model (rows both count; the party a registered name)
    for i in range(N_XS):
        r = XS_R0 + i
        x = m.xd[N_QY + i]
        pk = tr(c(XS, XSH['pkey'], r))
        if not (N(c(XS, XSH['ok'], r)) and x['ok'] and x['pid'] > 0 and pk):
            continue
        C.eq(f'销售录入{XSH["ar"]}{r}应收额', c(XS, XSH['ar'], r), x['ar'])
        t, j = divmod(x['pid'], PIDM)
        if t in (1, 2, 3) and pk[2:].lower() in regs[int(pk[0])]:
            lst = {1: m.kh, 2: m.sy, 3: m.ry}[t]
            C.eq(f'销售录入{XSH["pkey"]}{r}欠款对象', pk.lower(), f'{t}|{lst[j - 1]["name"]}'.lower())
    xrows, ret, nneg = [], defaultdict(float), 0
    for r in range(XS_R0, XS1 + 1):
        ok, ar, pk = N(c(XS, XSH['ok'], r)), N(c(XS, XSH['ar'], r)), tr(c(XS, XSH['pkey'], r))
        xrows.append((r, ok, ar, pk))
        if ar < 0:
            nneg += 1
            if nneg <= N_RET:                       # the short 退货 list holds the first N_RET
                ret[pk.lower()] += -ar
    cum = defaultdict(float)
    sh_ = {}
    for r, ok, ar, pk in xrows:
        paid = 0.0
        if pk:
            who, name = int(pk[0]), pk[2:].lower()
            pool = adj[name] + ret[pk.lower()] - opening[name]
            if name in regs.get(who, {}):
                pool += rec[(who, name)]
            pool = rnd(pool)
            cum[pk.lower()] += max(0, ar)
            if ar > 0:
                paid = min(ar, max(0, pool - (cum[pk.lower()] - ar)))
        got = c(XS, XSH['paid'], r)
        if pk or N(got):
            C.eq(f'销售录入{XSH["paid"]}{r}已收', got, paid)
        st = c(XS, XSc['st'], r)
        if m.typed(XS, XSc['st'], r) is None and (ok or tr(st)):
            exp = ('' if not ok or ar == 0 else '退货' if ar < 0 else '已付清' if paid >= ar - 0.005 else '部分清' if paid > 0.005
                   else '未付清')
            C.eq(f'销售录入{XSc["st"]}{r}核销状态', st, exp)
        s_ = tr(st)
        shown = 0 if (not ok or ar <= 0) else (ar if s_ == '已付清' else 0 if s_ == '未付清' else paid)
        sh_[r] = shown
        if ok or N(c(XS, XSH['shown'], r)):
            C.eq(f'销售录入{XSH["shown"]}{r}已收（按核销状态）', c(XS, XSH['shown'], r), shown)
        od = c(XS, XSc['od'], r)
        if ok or tr(od):
            d = serial(c(XS, XSc['date'], r))
            due = int(d) + N(c(XS, XSc['days'], r)) if isnum(d) else 0
            exp = '' if (not ok or ar <= 0 or shown >= ar - 0.005 or cut - due <= 0) else cut - due
            C.eq(f'销售录入{XSc["od"]}{r}逾期天数', od, exp)
    # dashboard (rows 3 and 7: 总金额 E, 已付 H, 未付 L)
    unit, d1, d2 = c(XS, 'E', 5), serial(c(XS, 'I', 5)), serial(c(XS, 'L', 5))
    lo, hi = (int(d1) if isnum(d1) else 0), (int(d2) if isnum(d2) else 3E5)
    tot = sum(ar for _, _, ar, _ in xrows if ar > 0)
    pd_ = sum(sh_.values())
    ft = fp = 0.0
    for r, ok, ar, pk in xrows:
        if ar <= 0:
            continue
        d = serial(c(XS, XSc['date'], r))
        if not (isnum(d) and lo <= d <= hi):
            continue
        n_ = 0
        if not tr(unit):
            n_ = 1
        else:
            n_ += raw(c(XS, XSc['cus'], r)) == low(unit)
            n_ += raw(c(XS, XSH['pname'], r)) == low(unit) and N(c(XS, XSH['who'], r)) != 1
        ft += n_ * ar
        fp += n_ * sh_[r]
    for a_, v in (('E3', tot), ('H3', pd_), ('L3', tot - pd_), ('E7', ft), ('H7', fp), ('L7', ft - fp)):
        C.eq(f'销售录入{a_}看板', c(XS, a_[0], int(a_[1:])), v)
    # ---------------------------------------------------------------- 采购录入
    grows = []
    for r in range(GJ_R0, GJ1 + 1):
        grows.append((r, N(c(GJ, GJH['ok'], r)), N(c(GJ, GJH['net'], r)), tr(c(GJ, GJH['skey'], r)).lower(), N(c(GJ, GJH['grp'], r))))
    neg = defaultdict(float)
    for r, ok, net, sk, g in grows:
        if sk and net < 0:
            neg[sk] += -net
    cumg, paidg = defaultdict(float), {}
    for r, ok, net, sk, g in grows:
        p = 0.0
        if ok:
            pool = rnd(-spay[sk] + qpre[sk] - qpay[sk] + rebate[sk] + neg[sk])
            cumg[sk] += max(0, net)
            if net > 0:
                p = min(net, max(0, pool - (cumg[sk] - net)))
        paidg[r] = p
        got = c(GJ, GJH['paid'], r)
        if ok or N(got):
            C.eq(f'采购录入{GJH["paid"]}{r}已付', got, p)
    gnet, gpaid = defaultdict(float), defaultdict(float)
    for r, ok, net, sk, g in grows:
        if ok:
            gnet[g] += net
            gpaid[g] += paidg[r]
    shg = {}
    for r, ok, net, sk, g in grows:
        st = c(GJ, GJc['st'], r)
        if m.typed(GJ, GJc['st'], r) is None and (ok or tr(st)):
            if not ok or g != r:
                exp = ''
            else:
                gn, gp = gnet[r], gpaid[r]
                exp = ('退货' if gn < 0 else '' if gn == 0 else '已付清' if gp >= gn - 0.005 else '部分清' if gp > 0.005 else '未付清')
            C.eq(f'采购录入{GJc["st"]}{r}核销状态', st, exp)
        gst = tr(c(GJ, GJc['st'], int(g))) if (ok and g) else ''
        shown = 0 if (not ok or net <= 0) else (net if gst == '已付清' else 0 if gst == '未付清' else paidg[r])
        shg[r] = shown
        if ok or N(c(GJ, GJH['shown'], r)):
            C.eq(f'采购录入{GJH["shown"]}{r}已付（按核销状态）', c(GJ, GJH['shown'], r), shown)
    unit, d1, d2 = c(GJ, 'E', 5), serial(c(GJ, 'H', 5)), serial(c(GJ, 'K', 5))
    lo, hi = (int(d1) if isnum(d1) else 0), (int(d2) if isnum(d2) else 3E5)
    tot = sum(net for _, _, net, _, _ in grows if net > 0)
    pd_ = sum(shg.values())
    ft = fp = 0.0
    for r, ok, net, sk, g in grows:
        d = serial(c(GJ, GJc['date'], r))
        if not (isnum(d) and lo <= d <= hi) or not sk or (tr(unit) and sk != nkey(unit)):
            continue
        ft += net if net > 0 else 0
        fp += shg[r]
    for a_, v in (('D3', tot), ('E3', pd_), ('G3', tot - pd_), ('D7', ft), ('E7', fp), ('G7', ft - fp)):
        C.eq(f'采购录入{a_}看板', c(GJ, a_[0], int(a_[1:])), v)
    # ---------------------------------------------------------------- 资金录入 dashboard (one row per account)
    D = ZJ_DASH
    st_, en_ = serial(c(ZJ, D['start'][0], int(D['start'][1:]))), serial(c(ZJ, D['end'][0], int(D['end'][1:])))
    s0 = int(st_) if isnum(st_) else opn
    e0 = int(en_) if isnum(en_) else int(cut)
    tg = th = tj = 0.0
    for rr in range(D['acc0'], D['acc1'] + 1):
        a = tr(c(ZJ, 'F', rr))
        if not a or a.startswith('其余'):
            continue
        al = a.lower()
        g = sum(i_ for d, k, p, i_, o_ in zrows if k == al and s0 <= d <= e0) + sum(o_ for d, k, p, i_, o_ in zrows if p == al and s0 <= d <= e0)
        h = sum(o_ for d, k, p, i_, o_ in zrows if k == al and s0 <= d <= e0) + sum(i_ for d, k, p, i_, o_ in zrows if p == al and s0 <= d <= e0)
        j = (accs.get(al, 0) + sum(i_ - o_ for d, k, p, i_, o_ in zrows if k == al and d <= e0)
             + sum(o_ - i_ for d, k, p, i_, o_ in zrows if p == al and d <= e0))
        for col_, v in (('G', g), ('H', h), ('I', g - h), ('J', j)):
            C.eq(f'资金录入{col_}{rr}看板（{a}）', c(ZJ, col_, rr), v)
        tg, th, tj = tg + g, th + h, tj + j
    if not any(tr(c(ZJ, 'F', rr)).startswith('其余') for rr in range(D['acc0'], D['acc1'] + 1)):
        for ref, v in ((D['inc'], tg), (D['out'], th), (D['bal'], tj)):
            C.eq(f'资金录入{ref}看板合计', c(ZJ, ref[0], int(ref[1:])), v)


# ===================================================================================== 录入本: the other defaults (客户登记 帐期,
# 直营红包 数量／金额, 后勤工资 carried columns and 实发, 任务登记 已完成／进度), worked out again from the cells they read
def compare_entry_more(m, src, C):
    from tmodel89 import serial
    c = m.cell
    low = lambda v: tr(v).lower()
    raw = lambda v: '' if v is None else str(v).lower()
    # 客户登记 帐期 = the 结算方式's 默认帐期
    js = {}
    for r in range(JS_R0, JS1 + 1):
        v = c(KH, JSc['name'], r)
        if tr(v):
            js.setdefault(raw(v), c(KH, JSc['days'], r))
    for r in range(KH_R0, KH1 + 1):
        s = c(KH, KHc['settle'], r)
        if not tr(s) or m.typed(KH, KHc['days'], r) is not None:
            continue
        d = js.get(low(s), '')
        C.eq(f'客户登记{KHc["days"]}{r}默认帐期', c(KH, KHc['days'], r), d if isnum(d) else ('' if d in (None, '') else d))
    xs = []
    for r in range(XS_R0, XS1 + 1):
        d = serial(c(XS, XSc['date'], r))
        if d is None:
            continue
        xs.append(dict(d=d, cus=raw(c(XS, XSc['cus'], r)), prod=raw(c(XS, XSc['prod'], r)), sp=raw(c(XS, XSc['sp'], r)),
                       biz=raw(c(XS, XSc['biz'], r)), qty=c(XS, XSc['qty'], r), amt=c(XS, XSc['amt'], r), djamt=c(XS, XSc['djamt'], r)))
    gj = []
    for r in range(GJ_R0, GJ1 + 1):
        d = serial(c(GJ, GJc['date'], r))
        if d is None:
            continue
        gj.append(dict(d=d, sup=raw(c(GJ, GJc['sup'], r)), prod=raw(c(GJ, GJc['prod'], r)), biz=raw(c(GJ, GJc['biz'], r)),
                       qty=c(GJ, GJc['qty'], r), amt=c(GJ, GJc['amt'], r), disc=c(GJ, GJc['disc'], r)))
    nsum = lambda rows, k, cond: sum(x[k] for x in rows if isnum(x[k]) and cond(x))
    # 直营红包: 数量 = that customer's 销售数量 in that month (商品 blank = any), 金额 = 数量 × 单价
    for r in range(HB_R0, HB1 + 1):
        cus, lo, hi = c(HB, HBc['cus'], r), serial(c(HB, HBH['lo'], r)), serial(c(HB, HBH['hi'], r))
        q = c(HB, HBc['qty'], r)
        if m.typed(HB, HBc['qty'], r) is None and (tr(cus) or tr(q)):
            if not tr(cus) or not lo:
                exp = ''
            else:
                p = low(c(HB, HBc['prod'], r))
                exp = nsum(xs, 'qty', lambda x: x['cus'] == low(cus) and (x['prod'] == p if p else x['prod'] != '')
                           and lo <= x['d'] <= hi)
            C.eq(f'直营红包{HBc["qty"]}{r}默认数量', q, exp)
        u = c(HB, HBc['unit'], r)
        if m.typed(HB, HBc['amt'], r) is None and (isnum(q) or tr(c(HB, HBc['amt'], r))):
            C.eq(f'直营红包{HBc["amt"]}{r}金额', c(HB, HBc['amt'], r), rnd(q * u) if (isnum(q) and isnum(u)) else '')
    # 后勤工资: the carried columns = the same person's last row above; 实发 = 基本＋工龄＋奖金＋出差－个人社保－其他扣款
    last = {}
    for r in range(GZ_R0, GZ1 + 1):
        nm = low(c(GZ, GZc['name'], r))
        if nm:
            pr = last.get(nm)
            for k in GZ_CARRY:
                if m.typed(GZ, GZc[k], r) is None:
                    if pr is None:
                        exp = ''
                    else:
                        v = c(GZ, GZc[k], pr)
                        exp = tr(v) if k == 'post' else ('' if v in (None, '') else v)
                    C.eq(f'后勤工资{GZc[k]}{r}接上一行', c(GZ, GZc[k], r), exp)
            g = lambda k: N(c(GZ, GZc[k], r))
            C.eq(f'后勤工资{GZc["pay"]}{r}实发', c(GZ, GZc['pay'], r),
                 g('base') + g('sen') + g('bonus') + g('travel') - g('ins1') - g('ins2') - g('ins3') - g('ins4') - g('oded'))
            last[nm] = r
    # 任务登记: 已完成 (left: his 底价结算 in that month; right: by 指标, 对象 = 客户／业务员／商业 or 供应商／商业) and 进度
    for r in range(RW_R0, RW1 + 1):
        sp, lo, hi = c(RW, RWLc['sp'], r), serial(c(RW, RWH['llo'], r)), serial(c(RW, RWH['lhi'], r))
        dn = c(RW, RWLc['done'], r)
        if m.typed(RW, RWLc['done'], r) is None and (tr(sp) or tr(dn)):
            exp = '' if (not tr(sp) or not lo) else nsum(xs, 'djamt', lambda x: x['sp'] == low(sp) and lo <= x['d'] <= hi)
            C.eq(f'任务登记{RWLc["done"]}{r}已完成', dn, exp)
        t = c(RW, RWLc['target'], r)
        if isnum(dn) or tr(c(RW, RWLc['rate'], r)):
            C.eq(f'任务登记{RWLc["rate"]}{r}进度', c(RW, RWLc['rate'], r), dn / t if (isnum(dn) and N(t) != 0) else '')
        obj, lo, hi, mt = c(RW, RWRc['obj'], r), serial(c(RW, RWH['rlo'], r)), serial(c(RW, RWH['rhi'], r)), N(c(RW, RWH['rmt'], r))
        dn = c(RW, RWRc['done'], r)
        if m.typed(RW, RWRc['done'], r) is None and (tr(obj) or tr(dn)):
            if not tr(obj) or not lo or mt == 0 or mt > 4:
                exp = ''
            else:
                o, p = low(obj), low(c(RW, RWRc['prod'], r))
                pok = lambda x: (x['prod'] != '') if (p in ('', '所有产品')) else x['prod'] == p
                inr = lambda x: lo <= x['d'] <= hi
                if mt in (1, 2):
                    k = 'amt' if mt == 1 else 'qty'
                    exp = sum(nsum(xs, k, lambda x, f=f: x[f] == o and pok(x) and inr(x)) for f in ('cus', 'sp', 'biz'))
                else:
                    tot = lambda k: sum(nsum(gj, k, lambda x, f=f: x[f] == o and pok(x) and inr(x)) for f in ('sup', 'biz'))
                    exp = tot('amt') - tot('disc') if mt == 3 else tot('qty')
                exp = N(c(RW, RWRc['pre'], r)) + exp
            C.eq(f'任务登记{RWRc["done"]}{r}已完成', dn, exp)
        t = c(RW, RWRc['target'], r)
        if isnum(dn) or tr(c(RW, RWRc['rate'], r)):
            C.eq(f'任务登记{RWRc["rate"]}{r}进度', c(RW, RWRc['rate'], r), dn / t if (isnum(dn) and N(t) != 0) else '')
