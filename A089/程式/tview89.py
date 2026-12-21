"""Compare the A089 books (第四版) that LibreOffice calculated with the independent model: entry (tentry89.E: every worked-out cell)
and report (tmodel89.Model: mirrors, 底稿, and every visible report cell). expect_*(…) → {sheet: {(row, col): value}};
Checker.cmp(expected, actual) counts what differs (numbers within 0.006, text exact; "" = empty)."""
import datetime as dt
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from layout89 import *
from tentry89 import serial, xround, ymd
import rbase89 as RB
from rbase89 import (HOME, PLS, ZK, CB, KLR, YSH, YFH, KXS, GJX, YWG, SJJ, LB, KD, SD, MD, MIRROR, ROWS, M)
from ledger89c import PL_LINES
from report89a import PL_ROW, L_ZK
from report89b import YW_COLS, LW
import report89c as RC
from ledger89b import XS_ERR, XS_WARN, GJ_ERR, GJ_WARN, ZJ_ERR, ZJ_WARN


def norm(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return v
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        return serial(v)
    if isinstance(v, str):
        return v
    return float(v)


class Checker:
    def __init__(self, label):
        self.label = label
        self.n = 0
        self.bad = []

    def cmp(self, exp, act, where):
        for sheet, cells in exp.items():
            a = act.get(sheet, {})
            for (r, c), ev in cells.items():
                self.n += 1
                e_, a_ = norm(ev), norm(a.get((r, c)))
                if isinstance(e_, float) and isinstance(a_, float):
                    if abs(e_ - a_) <= 0.006 + 1e-9 * abs(e_):
                        continue
                elif isinstance(e_, float) and a_ == '' and abs(e_) < 1e-9:
                    continue
                elif e_ == a_:
                    continue
                self.bad.append((where, sheet, f'{c}{r}', ev, a.get((r, c))))

    def report(self, show=40):
        print(f'[{self.label}] {self.n} 项，不对 {len(self.bad)}', flush=True)
        for b in self.bad[:show]:
            print('   ', b)
        return not self.bad


def values(wb):
    """openpyxl data_only workbook → {sheet: {(row, col): value}}"""
    out = {}
    for ws in wb.worksheets:
        d = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    d[(c.row, c.column_letter)] = c.value
        out[ws.title] = d
    return out


# ===================================================================================== the entry book
def expect_entry(e):
    return e.x


# ===================================================================================== report: mirrors and 底稿
MKEYS = {'xm': ['k', 'ok', 'ck', 'cost', 'cin', 'cup', 'gk', 'exs', 'ded', 'fan', 'slf', 'rb', 'ar', 'open', 'arc', 'arf', 'apz', 'b1',
                'b2', 'b3', 'pf', 'sbk', 'feec', 'fee', 'skm', 'ip', 'dkp', 'pc'],
         'gm': ['k', 'ok', 'net', 'ik', 'snet', 'sq', 'skm', 'pre', 'open', 'apc', 'sid', 'pc'],
         'zm': ['k', 'ok', 'v', 'pev', 'pl', 'kd', 'typ', 'rcv', 'kdm', 'plk', 'plv', 'pc'],
         'hm': ['k', 'ok', 'ck', 'p', 'v'], 'wm': ['lo', 'k', 'ok', 'v'], 'tm': ['du', 'k', 'tt', 'ok', 'v', 'pc']}
SRC = {'xm': XS, 'gm': GJ, 'zm': ZJ, 'hm': HB, 'wm': GZ, 'tm': TZ}


def expect_ledgers(m):
    exp = {}
    rows_of = {'xm': m.xm, 'gm': m.gm, 'zm': m.zm, 'hm': m.hm, 'wm': m.wm, 'tm': m.tm}
    for p, keys in MKEYS.items():
        sheet = MIRROR[SRC[p]]
        d = exp.setdefault(sheet, {})
        for i, x in enumerate(rows_of[p]):
            for k in keys:
                if k == 'cost' and p == 'xm':
                    pass
                v = x.get(k, 0)
                if k == 'lo' and p == 'wm':
                    v = x.get('lo', 0)
                d[(2 + i, M[(p, k)])] = v
    # 库存底稿, 商业底稿, 月度底稿
    d = exp.setdefault(KD, {})
    for (p, k), v in m.kd.items():
        rr = 2 + (p - 1) * NM + (k - 1)
        for key in ('qo', 'vo', 'qin', 'vin', 'avg', 'qout', 'qc', 'vc'):
            d[(rr, M[('kd', key)])] = v[key]
    d = exp.setdefault(SD, {})
    for (b, k), v in m.sd.items():
        rr = 2 + (b - 1) * NM + (k - 1)
        d[(rr, M[('sd', 'fee')])] = v['fee']
        if 'factor' in v:
            d[(rr, M[('sd', 'factor')])] = v['factor']
            d[(rr, M[('sd', 'unal')])] = v['unal']
    d = exp.setdefault(MD, {})
    for k, v in m.md.items():
        for key in ['sales', 'rebate', 'oinc', 'mat', 'dist', 'rpt'] + [f'e{j}' for j in range(1, 16)] + ['inc', 'cost', 'exp',
                                                                                                         'profit', 'gm', 'y', 'm']:
            d[(1 + k, M[('md', key)])] = v[key]
    # 列表 settings
    d = exp.setdefault(LB, {})
    names = [n for n, _f, _fmt in __import__('ledger89a').SET_LIST]
    want = {'报_最后日': m.last, '报_lastk': m.lastk, '选年': m.y, '选月': m.m, '选k': m.selk, '月末日': m.mend, '期lo': m.plo,
            '期hi': m.phi, '报_期': m.per}
    for i, n in enumerate(names):
        if n in want:
            d[(2 + i, 'B')] = want[n]
    return exp


# ===================================================================================== report: visible sheets
def expect_reports(m):
    exp = {}
    # ---- 利润分析表
    d = exp.setdefault(PLS, {})
    pv = m.pl_view()
    for _label, k, _kind in PL_LINES:
        rr = PL_ROW[k]
        c_, dd, ee, months = pv[k]
        d[(rr, 'C')] = c_
        d[(rr, 'D')] = dd
        d[(rr, 'E')] = ee
        for j, v in enumerate(months, 1):
            d[(rr, CL(5 + j))] = '' if v is None else v
    # ---- 资产负债表
    d = exp.setdefault(ZK, {})
    Z = ROWS['zk']
    for r0, lines, rt in ((10, m.zk_a, Z['r_a']), (Z['r_a'] + 2, m.zk_l, Z['r_l'])):
        for t in range(L_ZK):
            rr = r0 + t
            if t < len(lines):
                a, b, c_, dv, e_ = lines[t]
            else:
                a = b = c_ = dv = e_ = ''
            for col_, v in zip('ABCDE', (a, b, c_, dv, e_)):
                d[(rr, col_)] = v
    d[(Z['r_a'], 'D')] = m.zk_ta
    d[(Z['r_l'], 'D')] = m.zk_tl
    d[(Z['r_na'], 'D')] = m.zk_ta - m.zk_tl
    T_ = m.bsT
    rc, rk = Z['rc'], Z['rk']
    should = T_['e0'] + T_['pft'] + T_['eq']
    for j, v in enumerate((T_['e0'], T_['pft'], T_['eq'], should, xround(m.zk_ta - m.zk_tl - should))):
        d[(rc + 1 + j, 'D')] = v
    arcl = xround(sum(x['arc'] for x in m.xm if x['ok'] and x['du'] <= m.bdate) + sum(
        r['amt'] for r in m.qy if r['it'] == 1 and r['cl'] == 1))
    rcv = xround(sum(z['rcv'] for z in m.zm if z['du'] <= m.bdate))
    tt = lambda typ: sum(t['v'] for t in m.tm if t['ok'] and t['tt'] == TT[typ] and t['du'] <= m.bdate)
    dis = xround(tt('客户折让') + tt('坏账核销'))
    q = lambda it, cl: sum(r['amt'] for r in m.qy if r['it'] == QI[it] and r['cl'] == cl)
    apcl = xround(sum(x['apc'] for x in m.gm if x['du'] <= m.bdate) + sum(x['apz'] for x in m.xm if x['ok'] and x['open'] == 0 and
                                                                        x['du'] <= m.bdate) + q('应付货款', 1) - q('预付货款', 1))
    pay = xround(-sum(z['v'] for z in m.zm if z['typ'] == CT['付货款'] and z['du'] <= m.bdate))
    reb = xround(tt('厂家返利'))
    arf = xround(sum(x['arf'] for x in m.xm if x['ok'] and x['du'] <= m.bdate))
    kdm = xround(sum(z['kdm'] for z in m.zm if z['du'] <= m.bdate))
    for j, v in enumerate((arcl, rcv, dis, arcl - rcv - dis, apcl, pay, reb, apcl - pay - reb, m.kdpre, arf, kdm, m.kdpre + arf - kdm)):
        d[(rk + 1 + j, 'D')] = v
    for j, v in enumerate((m.zk_ta, m.zk_tl, m.zk_ta - m.zk_tl, xround(m.zk_ta - m.zk_tl - should))):
        d[(5 + j, 'D')] = v
    # ---- 首页
    d = exp.setdefault(HOME, {})
    for j, k in enumerate(('inc', 'cost', 'exp', 'profit')):
        d[(9 + j, 'B')] = pv[k][1]
        d[(9 + j, 'C')] = pv[k][2]
    for j, v in enumerate((m.zk_ta, m.zk_tl, m.zk_ta - m.zk_tl, xround(m.zk_ta - m.zk_tl - should))):
        d[(9 + j, 'F')] = v
    d[(5, 'H')] = m.last
    for j, p in enumerate(('xm', 'gm', 'zm', 'tm')):
        rows_ = getattr(m, p)
        d[(16 + j, 'B')] = sum(1 for x in rows_ if 0 < x['pc'] < 100)
        d[(16 + j, 'C')] = sum(1 for x in rows_ if x['pc'] >= 100)
    for j, (p, sh_) in enumerate((('xm', XS), ('gm', GJ), ('zm', ZJ), ('tm', TZ), ('hm', HB), ('wm', GZ))):
        cap_ = CAP[sh_]
        if m.over[p]:
            v = '超出取数上限（见使用说明）'
        elif m.lastx[p] > int(cap_ * 0.9):
            v = f'快满了：读到第 {m.lastx[p]} 行，最多 {cap_} 行'
        else:
            v = ''
        d[(16 + j, 'D')] = v
    # ---- 产品利润分析, 客户利润分析表
    C9 = ['cost', 'dj', 'amt', 'rb', 'fee', 'hb', 'cup', 'gm', 'rate']

    def block(d, rt, ro, rs, rows_, other, first_cols, cols, n):
        tot = {k: 0.0 for k in C9}
        o = dict(cost=0.0, dj=0.0, amt=other['amt'], rb=other['rb'], fee=other['fee'], hb=other['hb'], cup=0.0)
        o['gm'] = o['amt'] - o['cost'] - o['rb'] - o['fee'] - o['hb'] - o['cup']
        for t in range(n):
            rr = rs + t
            if t < len(rows_):
                k, name, extra, v = rows_[t]
                d[(rr, 'A')] = t + 1
                for L_, val in zip(first_cols, [name] + extra):
                    d[(rr, L_)] = val
                for key, L_ in zip(C9, cols):
                    val = (v['gm'] / v['amt'] if abs(v['amt']) >= 0.000001 else '') if key == 'rate' else v[key]
                    d[(rr, L_)] = val
                    if key != 'rate':
                        tot[key] += v[key]
            else:
                d[(rr, 'A')] = ''
        for key, L_ in zip(C9, cols):
            if key == 'rate':
                d[(ro, L_)] = o['gm'] / o['amt'] if abs(o['amt']) >= 0.000001 else ''
            else:
                d[(ro, L_)] = o[key]
                d[(rt, L_)] = tot[key] + o[key]
        g, a = tot['gm'] + o['gm'], tot['amt'] + o['amt']
        d[(rt, cols[-1])] = g / a if abs(a) >= 0.000001 else ''
        return tot['gm'] + o['gm']

    d = exp.setdefault(CB, {})
    R = ROWS['cb']
    cols = list('CDEFGHIJK')
    g1 = block(d, R['rt1'], R['ro1'], R['rs1'], [(k, n, [], v) for k, n, v in m.p_grp], m.p_other['grp'], ['B'], cols, N_SP)
    g2 = block(d, R['rt2'], R['ro2'], R['rs2'], [(k, n, [], v) for k, n, v in m.p_prod], m.p_other['prod'], ['B'], cols, N_SP)
    g3d = block(d, R['rt3'], R['ro3'], R['rs3'], [(k, n, [], v) for k, n, v in m.p_dept], m.p_other['dept'], ['B'], cols, N_RY + 1)
    for j, g_ in enumerate((g1, g2, g3d)):
        d[(R['rc'] + j, 'J')] = '' if m.p_md is None else xround(g_ - m.p_md)
    d = exp.setdefault(KLR, {})
    R = ROWS['kl']
    from report89b import LK
    g3 = block(d, R['rt'], R['ro'], R['rs'], [(k, n, [m.cus_sp[k]], v) for k, n, v in m.p_cus], m.p_other['cus'], ['B', 'C'],
               list('DEFGHIJKL'), LK)
    d[(R['rc'], 'K')] = '' if m.p_md is None else xround(g3 - m.p_md)
    # ---- 业务员高开
    d = exp.setdefault(YWG, {})
    R = ROWS['yw']
    cols = list('CDEFGHI')
    keys = [k for k, _t in YW_COLS]
    tot = {k: 0.0 for k in keys}
    for t in range(N_RY):
        rr = R['rs'] + t
        if t < len(m.yw):
            name, fa, v = m.yw[t]
            d[(rr, 'A')] = t + 1
            d[(rr, 'B')] = name
            for k, L_ in zip(keys, cols):
                d[(rr, L_)] = v[k] if (k in ('amt', 'dj') or fa != 2) else ''
                tot[k] += v[k] if (k in ('amt', 'dj') or fa != 2) else 0.0
            d[(rr, 'J')] = '底价结算（高开留在他手上）' if fa == 2 else ''
        else:
            d[(rr, 'A')] = ''
    for k, L_ in zip(keys, cols):
        d[(R['rt'], L_)] = tot[k]
    # ② the chosen person's rows
    who = m.view.get('yw')
    if who:
        pi = next((i for i, p in enumerate(m.ry, 1) if p['name'].strip().lower() == who.strip().lower()), 0)
    else:
        firsts = [i for i, p in enumerate(m.ry, 1) if p['first'] == 1 and p['rt'] == 1 and any(
            nm == p['name'] for nm, _fa, _v in m.yw)]
        pi = firsts[0] if firsts else 0
    rows_ = [x for x in m.xm if x['ip'] and x['prw'] > 0 and x['prw'] == pi]
    tot = dict(D=0.0, F=0.0, G=0.0, I=0.0, J=0.0, K=0.0, L=0.0)
    for t in range(LW):
        rr = R['tot'] + 1 + t
        if t < len(rows_):
            x = rows_[t]
            vals = dict(A=x['du'], B=x['cusn'], C=x['prod'], D=x['qty'], E=x['price'], F=x['amt'], G=x['djamt'], H=x['inv'],
                        I=x['p35'], J=x['p165'], K=x['exs'], L=x['fan'])
            for L_, v in vals.items():
                d[(rr, L_)] = v
                if L_ in tot:
                    tot[L_] += v
        else:
            d[(rr, 'A')] = ''
    for L_, v in tot.items():
        d[(R['tot'], L_)] = v
    # ---- 应收汇总, 应付汇总, 客户销售, 供应商进货
    def mblock(d, rt, rs, rows_, first_cols, pre, n, first_month_col):
        tot = {}
        for t in range(n):
            rr = rs + t
            if t < len(rows_):
                i, name, spn, p, ms, total = rows_[t]
                d[(rr, 'A')] = t + 1
                for L_, val in zip(first_cols, (name, spn)):
                    d[(rr, L_)] = val
                c0 = CI(first_month_col)
                vals = ([p] if pre else []) + ms + [total]
                for j, val in enumerate(vals):
                    L_ = CL(c0 - (1 if pre else 0) + j)
                    d[(rr, L_)] = val
                    tot[L_] = tot.get(L_, 0.0) + val
            else:
                d[(rr, 'A')] = ''
        c0 = CI(first_month_col)
        for j in range((1 if pre else 0) + 13):
            L_ = CL(c0 - (1 if pre else 0) + j)
            d[(rt, L_)] = tot.get(L_, 0.0)
        return tot
    d = exp.setdefault(YSH, {})
    R = ROWS['ys']
    mblock(d, R['rt'], R['rs'], m.ys, ['B', 'C'], True, RC.LY, 'E')
    d = exp.setdefault(YFH, {})
    R = ROWS['yf']
    from report89a import N_SUP
    t1 = mblock(d, R['rt1'], R['rs1'], m.yf, ['B'], True, N_SUP + N_QY, 'D')
    t2 = mblock(d, R['rt2'], R['rs2'], m.yz, ['B'], True, N_SY, 'D')
    d[(R['rg'], 'P')] = t1.get('P', 0.0) + t2.get('P', 0.0)
    d = exp.setdefault(KXS, {})
    R = ROWS['ks']
    tk = mblock(d, R['rt'], R['rs'], m.ks, ['B', 'C'], False, RC.LS, 'D')
    d[(4, 'D')] = xround(tk.get('P', 0.0) - m.ks_total)
    d = exp.setdefault(GJX, {})
    R = ROWS['gs']
    tg = mblock(d, R['rt'], R['rs'], m.gs, ['B'], False, N_SUP, 'C')
    d[(4, 'C')] = xround(tg.get('O', 0.0) - m.gs_total)
    # ---- 数据检查
    d = exp.setdefault(SJJ, {})
    texts = {'xm': {**XS_ERR, **XS_WARN}, 'gm': {**GJ_ERR, **GJ_WARN}, 'zm': {**ZJ_ERR, **ZJ_WARN}, 'tm': RC.TZ_ERR}
    names = {'xm': '销售录入', 'gm': '采购录入', 'zm': '资金录入', 'tm': '往来调整'}
    r0 = {'xm': XS_R0, 'gm': GJ_R0, 'zm': ZJ_R0, 'tm': TZ_R0}
    lines = []
    for p in ('xm', 'gm', 'zm', 'tm'):
        for i, x in enumerate(getattr(m, p)):
            if x['pc'] > 0:
                lines.append((names[p], r0[p] + i, x['du'], texts[p].get(x['pc'], f'问题 {x["pc"]}'), '红字' if x['pc'] < 100 else '注意'))
    for t in range(RC.LSJ):
        rr = 5 + t
        if t < len(lines):
            for L_, v in zip('ABCDE', lines[t]):
                d[(rr, L_)] = v
        else:
            d[(rr, 'A')] = ''
    return exp
