"""Compare a recalculated merged book (entry + report sheets) with the independent models (tmodel_wd entry rows, tmodel_wd_r report):
every helper column of the entry lists, every column of the report book's hidden sheets, and the report sheets' cells."""
import datetime as dt
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from layout_wd import *
import rbase_wd as RB
import ledger_wd as LD
from tmodel_wd import EPOCH, serial, isnum, N, text, tr, xround
import tmodel_wd as TMI
from tmodel_wd_r import N_DW

NB, NS = N_BRAND, N_SHOP


def norm(v):
    if isinstance(v, dt.datetime):
        return serial(v)
    if isinstance(v, dt.date):
        return (v - EPOCH).days
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    if v is None:
        return ''
    return v


class Cmp:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, where, got, want, tol=0.006):
        self.n += 1
        g, w = norm(got), norm(want)
        if isinstance(w, bool):
            w = 1 if w else 0
        if isinstance(w, (int, float)):
            if g == '' and abs(w) < tol:
                return
            if not isinstance(g, (int, float)) or isinstance(g, bool) or abs(g - w) > tol:
                self.bad.append((where, got, want))
            return
        w = '' if w is None else str(w)
        g = '' if g == '' else (text(g) if isinstance(g, (int, float)) else str(g))
        if g != w:
            self.bad.append((where, got, want))


class Book:
    def __init__(self, wb):
        self.wb = wb

    def v(self, sheet, ref):
        return self.wb[sheet][ref].value

    def at(self, sheet, col_, row):
        return self.wb[sheet][f'{col_}{row}'].value


# ---------------------------------------------------------------- entry rows
ENTRY_KEYS = {
    'xs': (XS, XS_T, ['oq', 'frow', 'first', 'sq', 'bq', 'ms', 'md', 'ok', 'va', 'vg', 'vc', 'vp', 'vq', 'tip', 'cost', 'du', 'ddu']),
    'cg': (CG, CG_T, ['uq', 'bq', 'mi', 'ok', 'vb', 'vr', 'net', 'tip', 'brand', 'du']),
    'zj': (ZJ, ZJ_T, ['aq', 'cq', 'ct', 'pl', 'oq', 'uq', 'sq', 'bq', 'tq', 'pmi', 'smn', 'net', 'sus', 'ok', 'bal', 'bal2', 'tip', 'cat',
                      'du', 'mi']),
    'fy': (FY, FY_T, ['cq', 'ct', 'pl', 'uq', 'sq', 'bq', 'oq', 'pmi', 'smn', 'ok', 'tip', 'du', 'mi']),
    'kt': (KT, KT_T, ['bq', 'sq', 'tc', 'dv', 'pl', 'cost', 'ok', 'tip', 'mi']),
    'zc': (ZC, ZC_T, ['sq', 'pl', 'ms', 'me', 'mon', 'tot', 'post', 'ok', 'tip', 'life', 'pre', 'mi']),
    'qc': (QC, QC_T, ['iq', 'ok', 'tip']),
    'bc': (BC, BC_T, ['first', 'frow', 'inx', 'du', 'ms', 'sq', 'nnew', 'oq', 'okk', 'va', 'vg', 'vp', 'vq', 'ok', 'tip']),
}
IMP_KEYS = {
    DS: ['is_hdr', 'hk', 'tot', 'ok0', 'ckey', 'first', 'bq0', 'bq', 'vc', 'ok', 'ckk', 'tip'],
    DO: ['is_hdr', 'hk', 'tot', 'c_shop', 'du', 'void', 'okey', 'sq', 'ms', 'ok', 'okk', 'ofirst', 'frow', 'nfirst', 'oq', 'va', 'vg', 'tip'],
    DX: ['is_hdr', 'hk', 'tot', 'c_shop', 'du', 'ret', 'okey', 'oq', 'osq', 'sq', 'bq0', 'bq', 'md', 'qty', 'cq', 'ok', 'va', 'vc', 'dkey',
         'dfirst', 'tip'],
    DR: ['is_hdr', 'hk', 'tot', 'c_supp', 'du', 'ret', 'uq', 'bq0', 'bq', 'mi', 'ok', 'va', 'dkey', 'dfirst', 'tip'],
    DK: ['is_hdr', 'hk', 'tot', 'c_date', 'du', 'bq0', 'bq', 'sm', 'ok', 'va', 'tip'],
}


def compare_entry(bk, E, c, n_rows=None):
    for attr, (sheet, t, keys) in ENTRY_KEYS.items():
        if not hasattr(E, attr) or (attr in ('xs', 'cg') and B) or (attr == 'bc' and A):
            continue
        rows = getattr(E, attr)
        n = len(rows) if n_rows is None else min(len(rows), n_rows)
        for i in range(n):
            r = rows[i]
            for k in keys:
                if k not in t.c:
                    continue
                want = r.get(k, '')
                c.eq(f'{sheet}!{t.c[k]}{t.r0 + i} {k}', bk.at(sheet, t.c[k], t.r0 + i), want)
    if B:
        for s, keys in IMP_KEYS.items():
            rows = getattr(E, {DS: 'ds', DO: 'do', DX: 'dx', DR: 'dr', DK: 'dk'}[s])
            C = IMP_COL[s]
            n = len(rows) if n_rows is None else min(len(rows), n_rows)
            for i in range(n):
                r = rows[i]
                if r['cnt'] == 0 and i > 0 and rows[i - 1]['cnt'] == 0:
                    continue
                for k in keys:
                    if k in C:
                        want = r.get(k, '')
                        if k in ('first',) and s != DS:
                            continue
                        c.eq(f'{s}!{C[k]}{R0 + i} {k}', bk.at(s, C[k], R0 + i), want)
    # 基础资料 helpers
    H = JC_H
    for i in range(N_BRAND):
        c.eq(f'基础资料 brand_open {i + 1}', bk.at(JC, H['brand_open'], JC0 + i), E.brand_open[i])
        c.eq(f'基础资料 brand_first {i + 1}', bk.at(JC, H['brand_first'], JC0 + i), E.brand_first[i])
    for i in range(N_ACC):
        c.eq(f'基础资料 acc_open {i + 1}', bk.at(JC, H['acc_open'], JC0 + i), E.acc_open[i])
        c.eq(f'基础资料 acc_type {i + 1}', bk.at(JC, H['acc_type'], JC0 + i), E.acc_type[i])
    for i in range(N_CAT):
        c.eq(f'基础资料 cat_type {i + 1}', bk.at(JC, H['cat_type'], JC0 + i), E.cat_type[i])
        c.eq(f'基础资料 cat_pl {i + 1}', bk.at(JC, H['cat_pl'], JC0 + i), E.cat_pl[i])
    c.eq('基础资料 最后记录日期', bk.at(JC, 'B', SET_LAST), E.last_date())
    blk = dict(shop=JC_SHOP, brand=JC_BRAND, acc=JC_ACC, cat=JC_CAT)
    for (kind, i), m in E.jc_tip.items():
        ref = ('D', SET[i]) if kind == 'set' else (blk[kind]['tip'], JC0 + i)
        c.eq(f'基础资料 问题 {kind} {i}', bk.at(JC, ref[0], ref[1]), m)
    tips = list(E.jc_tip.values())
    c.eq('基础资料 红字格数', bk.at(JC, H['misc'], 1), sum(1 for m in tips if TMI.is_red(m)))
    c.eq('基础资料 注意格数', bk.at(JC, H['misc'], 2), sum(1 for m in tips if m.startswith('注意')))
    for i, d in enumerate(E.dw):
        for k in ('first', 'tcode', 'h0', 'o0', 'tip', 'err'):
            c.eq(f'往来单位 {k} {i + 1}', bk.at(DW, DW_T.c[k], DW_T.r0 + i), d[k])
    c.eq('往来单位 红字行数', bk.at(DW, DW_T.c['err'], 1), sum(d['err'] for d in E.dw))
    c.eq('往来单位 注意行数', bk.at(DW, DW_T.c['err'], 2), sum(1 for d in E.dw if d['tip'].startswith('注意')))


# ---------------------------------------------------------------- report book: hidden sheets
def compare_ledgers(bk, V, c):
    ODC = LD.ODC
    D0 = RB.D0
    for i, o in enumerate(V.od):
        x = D0 + i
        for k in LD.OD_KEYS:
            if k in ('src', 'src2'):
                continue
            want = o.get(k, 0)
            c.eq(f'订单底稿 {k} {i + 1}', bk.at(RB.ODD, ODC[k], x), want)
    for i, h in enumerate(V.kh):
        x = D0 + i
        for k in LD.KH_KEYS:
            if k == 'src':
                continue
            c.eq(f'客户底稿 {k} {i + 1}', bk.at(LD.KHD, LD.KHC[k], x), h[k])
    for i, y in enumerate(V.Y):
        x = D0 + i
        for k in LD.YD_KEYS:
            c.eq(f'月度底稿 {k} m{i + 1}', bk.at(RB.YDD, LD.YDC[k], x), y[k])
    for bi in range(1, NB + 1):
        for m in range(N_MON + 1):
            x = D0 + m
            for k in ('buy', 'ret', 'cogs', 'adj', 'end', 'sys'):
                c.eq(f'库存底稿 {k}{bi} m{m}', bk.at(RB.KCD, LD.KCC[k + str(bi)], x), V.K[bi][m][k])
    for m in range(N_MON + 1):
        c.eq(f'库存底稿 sysany m{m}', bk.at(RB.KCD, LD.KCC['sysany'], D0 + m), V.sysany[m])
    base = LD.QJ['base']
    for bl, fn in (('R', V.R), ('C', V.C), ('E', V.Ex)):
        for s in range(NS + 1):
            for b in range(NB + 1):
                c.eq(f'期间底稿 {bl}{s},{b}', bk.at(RB.QJD, CL(2 + b), base[bl] + s), fn(s, b))
    for bl, d in (('AB', V.AB), ('AC', V.AC), ('AD', V.AD), ('P', V.P)):
        for s in range(NS + 1):
            for b in range(NB + 1):
                c.eq(f'期间底稿 {bl}{s},{b}', bk.at(RB.QJD, CL(2 + b), base[bl] + s), d.get((s, b), 0))
    for i, u in enumerate(V.W):
        x = D0 + i
        for k in LD.WL_KEYS:
            c.eq(f'往来底稿 {k} {i + 1}', bk.at(RB.WLD, LD.WLC[k], x), u[k])
    for i, z in enumerate(V.Z):
        x = D0 + i
        for k in LD.ZH_KEYS:
            c.eq(f'账户底稿 {k} {i + 1}', bk.at(RB.ZHD, LD.ZHC[k], x), z[k])
    for i, z in enumerate(V.zcd_rows()):
        x = D0 + i
        for k in ('cE', 'cS', 'cB', 'depP', 'accE', 'accB', 'origE', 'origB', 'gain'):
            c.eq(f'资产底稿 {k} {i + 1}', bk.at(RB.ZCD, LD.ZDC[k], x), z[k])
        for m in range(N_MON + 1):
            c.eq(f'资产底稿 c{m} {i + 1}', bk.at(RB.ZCD, LD.ZDC[f'c{m}'], x), z['c'][m])
    # mirror extras of 资金流水 and 费用登记
    mz = RB.MIRRORS[RB.ZJM]['cols']
    for i, r in enumerate(V.E.zj):
        x = D0 + i
        for k in ('kr', 'gr', 'gr0', 'fe', 'em', 'ea', 'ez', 'se', 'be', 'op', 'pa', 'xE', 'xB', 'cc'):
            c.eq(f'资金镜像 {k} {i + 1}', bk.at(RB.ZJM, mz[k], x), r[k])
    mf = RB.MIRRORS[RB.FYM]['cols']
    for i, r in enumerate(V.E.fy):
        x = D0 + i
        for k in ('e', 'em', 'ea', 'ez', 'se', 'be', 'op', 'pa', 'xE', 'xB'):
            c.eq(f'费用镜像 {k} {i + 1}', bk.at(RB.FYM, mf[k], x), r[k])


# ---------------------------------------------------------------- report sheets
def lr_value(V, key, how, i=None):
    if key == 'gpr':
        a, b = lr_value(V, 'gp', how, i), lr_value(V, 'inc', how, i)
        return '' if abs(b) < 0.000001 else a / b
    if key == 'npr':
        a, b = lr_value(V, 'np', how, i), lr_value(V, 'inc', how, i)
        return '' if abs(b) < 0.000001 else a / b
    if key == 'orev':
        return lr_value(V, 'inc', how, i) - lr_value(V, 'rev', how, i)
    if how == 'P':
        return V.yrange(key, V.s, V.e)
    if how == 'Y':
        return V.yrange(key, V.ys, V.e)
    m = V.ym(i)
    return V.Y[m - 1][key] if 1 <= m <= N_MON else 0


def div(a, b):
    return '' if abs(b) < 0.000001 else a / b


def bs_lines(V):
    """资产负债表 lines (label -> (期末, 年初))"""
    E = V.E
    pk = ACC_TYPES.index('个人卡') + 1
    out = {}

    def both(fn):
        return fn('E', V.e), fn('B', V.b)
    qc = lambda iq: sum(r['amt_n'] for r in E.qc if r['iq'] == iq and r['ok'])
    gbnet = lambda s, t: sum(o['gd' + s] for o in V.od) - sum(o['qs' + s] for o in V.od) - V.pool[s]
    zcd = V.zcd_rows()
    fap = lambda t: (qc(Q_FAP) + sum(z['orig'] for z in zcd if z['ok'] and z['post'] and z['mi'] <= t)
                     - sum(z['price'] for z in zcd if z['ok'] and z['me'] <= t) + V.ysum('zc', t))
    sus = lambda t: V.ysum('sus', t)
    h = lambda s: [u['h' + s] for u in V.W]
    o_ = lambda s: [u['o' + s] for u in V.W]
    xs = lambda s: [r['x' + s] for r in E.zj] + [r['x' + s] for r in E.fy]
    stock = lambda t: sum(V.K[b][t]['end'] for b in range(1, NB + 1))
    zb = lambda s: [(z['b' + s], z['type'], z['ex']) for z in V.Z]
    out['货币资金（各账户）'] = both(lambda s, t: sum(b for b, ty, ex in zb(s) if ex == 1 and ty != pk)
                              + sum(b for b, ty, ex in zb(s) if ex == 1 and ty == pk and b > 0))
    out['应收账款—客户（交了货还没收的）'] = both(lambda s, t: sum(o['ar' + s] for o in V.od))
    out['应收账款—国补（交了货、国补还没到）'] = both(lambda s, t: max(0, gbnet(s, t)))
    out['预付账款（预付给供应商的）'] = both(lambda s, t: sum(x for x in h(s) if x > 0))
    out['其他应收款（押金、借支…）'] = both(lambda s, t: sum(x for x in o_(s) if x > 0))
    out['应收设备处置款'] = both(lambda s, t: max(0, -fap(t)))
    out['待查（付出去的钱还没分类）'] = both(lambda s, t: max(0, -sus(t)))
    out['存货（各品牌库存）'] = both(lambda s, t: stock(t))
    out['预付费用（跨月：付了还没到月份的）'] = both(lambda s, t: -sum(x for x in xs(s) if x < 0))
    out['固定资产原值'] = both(lambda s, t: sum(z['orig' + s] for z in zcd))
    out['减：累计折旧'] = both(lambda s, t: sum(z['acc' + s] for z in zcd))
    out['固定资产净值'] = both(lambda s, t: sum(z['orig' + s] for z in zcd) - sum(z['acc' + s] for z in zcd))
    out['其他资产'] = both(lambda s, t: qc(Q_OTA))
    assets = ['货币资金（各账户）', '应收账款—客户（交了货还没收的）', '应收账款—国补（交了货、国补还没到）', '预付账款（预付给供应商的）',
              '其他应收款（押金、借支…）', '应收设备处置款', '待查（付出去的钱还没分类）', '存货（各品牌库存）', '预付费用（跨月：付了还没到月份的）',
              '固定资产净值', '其他资产']
    out['资产合计'] = tuple(sum(out[k][j] for k in assets) for j in (0, 1))
    out['应付账款（欠供应商的货款）'] = both(lambda s, t: -sum(x for x in h(s) if x < 0))
    out['预收账款—客户（订金、付了还没交货的）'] = both(lambda s, t: sum(o['av' + s] for o in V.od))
    out['预收国补（国补先到、还没交货的）'] = both(lambda s, t: max(0, -gbnet(s, t)))
    out['其他应付款（工资、税、押金…）'] = both(lambda s, t: -sum(x for x in o_(s) if x < 0))
    out['个人卡垫付（老板个人卡是负数的）'] = both(lambda s, t: -sum(b for b, ty, ex in zb(s) if ex == 1 and ty == pk and b < 0))
    out['待查（收进来的钱还没分类）'] = both(lambda s, t: max(0, sus(t)))
    out['预提费用（跨月：算了费用还没付的）'] = both(lambda s, t: sum(x for x in xs(s) if x > 0))
    out['应付设备款'] = both(lambda s, t: max(0, fap(t)))
    out['短期借款'] = both(lambda s, t: qc(Q_LOAN) + V.ysum('jk', t))
    out['其他负债'] = both(lambda s, t: qc(Q_OTL))
    liab = ['应付账款（欠供应商的货款）', '预收账款—客户（订金、付了还没交货的）', '预收国补（国补先到、还没交货的）', '其他应付款（工资、税、押金…）',
            '个人卡垫付（老板个人卡是负数的）', '待查（收进来的钱还没分类）', '预提费用（跨月：算了费用还没付的）', '应付设备款', '短期借款', '其他负债']
    out['负债合计'] = tuple(sum(out[k][j] for k in liab) for j in (0, 1))
    out['实收资本'] = both(lambda s, t: qc(Q_CAP) + V.ysum('tr', t))
    # 开账倒算
    lines = E.xs if A else E.dx
    d0 = sum(r['va'] for r in lines if r['md'] <= 0)
    pre_fa = sum(z['orig'] for z in zcd if z['ok'] and not z['post']) - sum(z['pre'] for z in zcd if z['ok'] and not z['post'])
    open_eq = (sum(E.acc_open) + sum(E.brand_open) + sum(u['h0'] for u in V.W) + sum(u['o0'] for u in V.W) + d0
               - sum(o['pp'] for o in V.od) - sum(o['pq'] for o in V.od) + pre_fa + qc(Q_OTA) - qc(Q_LOAN) - qc(Q_FAP) - qc(Q_OTL) - qc(Q_CAP))
    V.open_eq = open_eq
    out['未分配利润（开账倒算＋开账以来的利润－股东取款＋库存更正）'] = both(
        lambda s, t: open_eq + V.ycum('cnp', t) - V.ycum('cdraw', t) + V.ycum('ccorr', t))
    eq = ['实收资本', '未分配利润（开账倒算＋开账以来的利润－股东取款＋库存更正）']
    out['所有者权益合计'] = tuple(sum(out[k][j] for k in eq) for j in (0, 1))
    out['负债和所有者权益合计'] = tuple(out['负债合计'][j] + out['所有者权益合计'][j] for j in (0, 1))
    out['核对（资产合计－负债和所有者权益合计，0 才对）'] = tuple(xround(out['资产合计'][j] - out['负债和所有者权益合计'][j]) for j in (0, 1))
    return out


def compare_reports(bk, V, c):
    ROWS = RB.ROWS
    # 利润表
    for key, x in ROWS['lr'].items():
        c.eq(f'利润表 {key} 本期', bk.at(RB.LR, 'B', x), lr_value(V, key, 'P'))
        c.eq(f'利润表 {key} 本年', bk.at(RB.LR, 'C', x), lr_value(V, key, 'Y'))
        for i in range(1, 13):
            c.eq(f'利润表 {key} {i}月', bk.at(RB.LR, CL(3 + i), x), lr_value(V, key, 'M', i))
    # 资产负债表
    bs = bs_lines(V)
    for lab, x in ROWS['bs']['rows'].items():
        if lab in bs:
            c.eq(f'资产负债表 {lab} 期末', bk.at(RB.ZCB, 'B', x), bs[lab][0])
            c.eq(f'资产负债表 {lab} 年初', bk.at(RB.ZCB, 'C', x), bs[lab][1])
    c.eq('资产负债表 开账倒算', bk.v(RB.ZCB, 'E5'), V.open_eq)
    # 店铺利润、品牌利润
    for shops, sheet in ((True, RB.DPL), (False, RB.PPL)):
        n = NS if shops else NB
        tot = {k: 0 for k in 'BCDFGHIL'}
        for i in range(1, n + 1):
            x = 4 + i
            if shops:
                rev = sum(V.R(i, b) for b in range(1, NB + 1))
                cst = sum(V.C(i, b) for b in range(1, NB + 1))
                direct = sum(V.Ex(i, b) for b in range(0, NB + 1))
                ao = sum(V.AC[(i, b)] for b in range(1, NB + 1))
                ap = sum(V.AD[(i, b)] for b in range(1, NB + 1))
                cnt = sum(1 for o in V.od if o['sq'] == i and o['pf'] == 1)
                name = V.E.shop_raw[i - 1]
            else:
                rev = sum(V.R(s, i) for s in range(1, NS + 1))
                cst = sum(V.C(s, i) for s in range(1, NS + 1))
                direct = sum(V.Ex(s, i) for s in range(0, NS + 1))
                ao = sum(V.AB[(s, i)] for s in range(1, NS + 1))
                ap = sum(V.AD[(s, i)] for s in range(1, NS + 1))
                lines = V.E.xs if A else V.E.dx
                cnt = sum(1 for r in lines if r['bq'] == i and V.s <= r['md'] <= V.e and r['ok'] == 1)
                name = V.E.brand_raw[i - 1]
            blank = name == '' and abs(rev) < 0.005 and abs(direct) < 0.005
            gp = rev - cst
            oper = gp - direct - ao - ap
            vals = dict(A=name, B=rev, C=cst, D=gp, E=div(gp, rev), F=direct, G=ao, H=ap, I=oper, J=div(oper, rev), L=cnt)
            for k_, v in vals.items():
                c.eq(f'{sheet} {k_}{x}', bk.at(sheet, k_, x), '' if blank and k_ != 'A' else v)
            if not blank:
                for k_ in tot:
                    tot[k_] += vals[k_]
        x = 4 + n + 1
        lab1 = sum(V.P[(0, b)] for b in range(1, NB + 1)) if shops else sum(V.P[(s, 0)] for s in range(1, NS + 1))
        c.eq(f'{sheet} 分不到 I{x}', bk.at(sheet, 'I', x), lab1)
        c.eq(f'{sheet} 公共 I{x + 1}', bk.at(sheet, 'I', x + 1), V.P[(0, 0)])
        xt = x + 2
        tot['I'] += lab1 + V.P[(0, 0)]
        for k_ in 'BCDFGHIL':
            c.eq(f'{sheet} 合计 {k_}', bk.at(sheet, k_, xt), tot[k_])
        c.eq(f'{sheet} 核对', bk.at(sheet, 'I', xt + 1), xround(tot['I'] - V.yrange('oper', V.s, V.e)))
    # 店铺品牌交叉
    pos = ROWS['jcl']['pos']
    for key, (r0, rt) in pos.items():
        coltot = [0] * (NS + 2)
        for b in range(1, NB + 2):
            x = r0 + b - 1
            bb = b if b <= NB else 0
            rowsum = 0
            for s in range(1, NS + 2):
                ss = s if s <= NS else 0
                if key == 'R':
                    v = V.R(ss, bb) if ss and bb else 0
                elif key == 'GP':
                    v = V.R(ss, bb) - V.C(ss, bb) if ss and bb else 0
                elif key == 'EX':
                    v = (V.Ex(ss, bb) + V.AB[(ss, bb)] + V.AC[(ss, bb)] + V.AD[(ss, bb)]) if ss and bb else -V.P[(ss, bb)]
                else:
                    v = V.P[(ss, bb)]
                c.eq(f'交叉 {key} {CL(1 + s)}{x}', bk.at(RB.JCL, CL(1 + s), x), v)
                rowsum += v
                coltot[s] += v
            c.eq(f'交叉 {key} 行合计 {x}', bk.at(RB.JCL, CL(3 + NS), x), rowsum)
        for s in range(1, NS + 2):
            c.eq(f'交叉 {key} 列合计 {CL(1 + s)}', bk.at(RB.JCL, CL(1 + s), rt), coltot[s])
    # 订单毛利、客户应收预收、国补跟踪: listed orders
    od = V.od
    shop_t = lambda o: V.E.shop_raw[o['sq'] - 1] if o['sq'] > 0 else ''
    brand_t = lambda o: V.E.brand_raw[o['ob'] - 1] if o['ob'] > 0 else ('多个品牌' if o['b1'] > 0 else '')
    dt_ = lambda d: d if d > 0 else ''
    listed = [o for o in od if o['pf']][:N_ORD]
    for j, o in enumerate(listed):
        x = 6 + j
        vals = dict(A=o['no'], B=dt_(o['du']), C=o['ck'], D=shop_t(o), E=brand_t(o), F=o['revP'], G=o['costP'], H=o['gpP'],
                    I=div(o['gpP'], o['revP']), J=o['expP'], K=o['gpP'] - o['expP'], L=o['st'], M=dt_(o['lastd']))
        for k_, v in vals.items():
            c.eq(f'订单毛利 {k_}{x}', bk.at(RB.DDM, k_, x), v)
    c.eq('订单毛利 合计 F', bk.at(RB.DDM, 'F', 5), sum(o['revP'] for o in listed))
    c.eq('订单毛利 合计 K', bk.at(RB.DDM, 'K', 5), sum(o['gpP'] - o['expP'] for o in listed))
    khl = [h for h in V.kh if h['fp']]
    for j, h in enumerate(khl):
        x = 6 + j
        for k_, v in dict(P=h['name'], Q=h['n_p'], R=h['revP'], S=h['costP'], T=h['gpP'], U=h['expP'], V=h['gpP'] - h['expP']).items():
            c.eq(f'订单毛利 客户 {k_}{x}', bk.at(RB.DDM, k_, x), v)
    listed = [o for o in od if o['open']]
    for j, o in enumerate(listed):
        x = 6 + j
        rem = ''
        if o['dt'] != '' and o['dt'] > V.E.set['d_tail']:
            rem += f'尾款{o["dt"]}天没收清 '
        if o['dg'] != '' and o['dg'] > V.E.set['d_gb']:
            rem += f'国补{o["dg"]}天没到 '
        if o['dw'] != '' and o['dw'] > V.E.set['d_wait']:
            rem += f'签单{o["dw"]}天没交完'
        vals = dict(A=o['no'], B=dt_(o['du']), C=o['ck'], D=shop_t(o), E=o['cE'], F=o['gcE'], G=o['cE'] - o['gcE'], H=o['dE'], I=o['st'],
                    J=o['pE'], K=o['arE'], L=o['avE'], M=o['tail'], N=o['gdE'], O=o['qE'], P=o['gbE'], Q=dt_(o['lastd']),
                    R=dt_(o['lastp']), S=rem.strip())
        for k_, v in vals.items():
            c.eq(f'客户应收预收 {k_}{x}', bk.at(RB.KYS, k_, x), v)
    for k_, key in (('K', 'arE'), ('L', 'avE'), ('M', 'tail'), ('P', 'gbE')):
        c.eq(f'客户应收预收 合计 {k_}', bk.at(RB.KYS, k_, 5), sum(o[key] for o in listed))
    khl = [h for h in V.kh if h['fo']]
    for j, h in enumerate(khl):
        x = 6 + j
        for k_, v in dict(V=h['name'], W=h['n_open'], X=h['cE'], Y=h['pE'], Z=h['tail'], AA=h['arE'], AB=h['avE']).items():
            c.eq(f'客户应收预收 客户 {k_}{x}', bk.at(RB.KYS, k_, x), v)
    listed = [o for o in od if o['gf']]
    for j, o in enumerate(listed):
        x = 6 + j
        rem = f'交货{o["dg"]}天还没到' if (o['dg'] != '' and o['dg'] > V.E.set['d_gb']) else ''
        vals = dict(A=o['no'], B=o['ck'], C=shop_t(o), D=dt_(o['du']), E=o['gcE'], F=o['gdE'], G=o['qsE'], H=o['aE'], I=o['gbE'],
                    J=dt_(o['lastd']), K=rem)
        for k_, v in vals.items():
            c.eq(f'国补跟踪 {k_}{x}', bk.at(RB.GBT, k_, x), v)
    for i in range(1, 13):
        m = V.ym(i)
        ok = 1 <= m <= N_MON
        c.eq(f'国补跟踪 新签 {i}月', bk.at(RB.GBT, 'O', 4 + i), V.Y[m - 1]['newg'] if ok else 0)
        c.eq(f'国补跟踪 到账 {i}月', bk.at(RB.GBT, 'P', 4 + i), V.Y[m - 1]['grall'] if ok else 0)
    surplus = V.pool['E'] - sum(o['aE'] for o in od)
    c.eq('国补跟踪 多到的', bk.at(RB.GBT, 'P', ROWS['gbt']['surplus']), surplus)
    compare_statements(bk, V, c)
    compare_more(bk, V, c)
    compare_checks(bk, V, c)


def compare_statements(bk, V, c):
    ROWS = RB.ROWS
    E = V.E
    od = V.od
    # 客户对账单: the customer's orders, then the lines
    mine = [o for o in od if o['ksel']][:(20 if SMALL else 30)]
    shop_t = lambda o: E.shop_raw[o['sq'] - 1] if o['sq'] > 0 else ''
    for j, o in enumerate(mine):
        x = 8 + j
        vals = dict(A=o['no'], B=o['du'] if o['du'] > 0 else '', C=shop_t(o), D=o['cE'], E=o['gcE'], F=o['dE'], G=o['pE'], H=o['tail'],
                    I=o['xE'], J=o['gbE'])
        for k_, v in vals.items():
            c.eq(f'客户对账单 订单 {k_}{x}', bk.at(RB.KDZ, k_, x), v)
    k = ROWS['kdz']
    c.eq('客户对账单 期初', bk.at(RB.KDZ, 'H', k['open']), V.k_open)
    bal = V.k_open
    totD = totE = totF = totG = 0
    n_stmt = 40 if SMALL else 300
    lines = V.k_lines[:n_stmt]
    for j, (key, kind, i) in enumerate(lines):
        x = k['first'] + j
        if kind == 'cash':
            r = E.zj[i - 1]
            g = r['net']
            c.eq(f'客户对账单 收款 G{x}', bk.at(RB.KDZ, 'G', x), g)
            c.eq(f'客户对账单 日期 A{x}', bk.at(RB.KDZ, 'A', x), r['du'])
            bal = bal - g
            totG += g
        else:
            if A:
                r = E.xs[i - 1]
                d_, e_ = r['va'], r['vg']
                day = r['ddu']
            else:
                r = E.dx[i - 1]
                d_ = r['va']
                o = od[r['oq'] - 1]
                cb = o['kdb'] + sum(x2['va'] for (kk, kd, ii) in V.k_lines if kd == 'line' and kk < key
                                    for x2 in [E.dx[ii - 1]] if x2['oq'] == r['oq'])
                e_ = xround(o['ratio'] * (cb + d_)) - xround(o['ratio'] * cb)
                day = r['du']
            c.eq(f'客户对账单 交货 D{x}', bk.at(RB.KDZ, 'D', x), d_)
            c.eq(f'客户对账单 国补 E{x}', bk.at(RB.KDZ, 'E', x), e_)
            c.eq(f'客户对账单 日期 A{x}', bk.at(RB.KDZ, 'A', x), day)
            bal = bal + (d_ - e_)
            totD += d_
            totE += e_
            totF += d_ - e_
        c.eq(f'客户对账单 余额 H{x}', bk.at(RB.KDZ, 'H', x), bal)
    c.eq('客户对账单 合计 F', bk.at(RB.KDZ, 'F', k['total']), totF)
    c.eq('客户对账单 合计 G', bk.at(RB.KDZ, 'G', k['total']), totG)
    c.eq('客户对账单 期末', bk.at(RB.KDZ, 'H', k['total']), V.k_open + totF - totG)
    x = k['first'] + len(lines)
    if len(lines) < n_stmt:
        c.eq(f'客户对账单 下一行空 A{x}', bk.at(RB.KDZ, 'A', x), '')
    # 供应商对账单
    g = ROWS['gdz']
    c.eq('供应商对账单 期初', bk.at(RB.GDZ, 'H', g['open']), V.g_open)
    bal = V.g_open
    tot = dict(D=0, E=0, F=0, G=0)
    for j, (key, kind, i) in enumerate(V.g_lines[:n_stmt]):
        x = g['first'] + j
        if kind == 'cash':
            r = E.zj[i - 1]
            vals = dict(F=max(0, -r['net']), G=max(0, r['net']))
            day = r['du']
        else:
            if A:
                r = E.cg[i - 1]
                vals = dict(D=r['vb'], E=r['vr'])
            else:
                r = E.dr[i - 1]
                amt = sum(x2['va'] for x2 in E.dr if x2['dkey'] and x2['dkey'].lower() == r['dkey'].lower())
                vals = dict(D=max(0, amt), E=max(0, -amt))
            day = r['du']
        c.eq(f'供应商对账单 日期 A{x}', bk.at(RB.GDZ, 'A', x), day)
        for k_, v in vals.items():
            c.eq(f'供应商对账单 {k_}{x}', bk.at(RB.GDZ, k_, x), v)
            tot[k_] += v
        bal = bal + vals.get('D', 0) - vals.get('E', 0) - vals.get('F', 0) + vals.get('G', 0)
        c.eq(f'供应商对账单 余额 H{x}', bk.at(RB.GDZ, 'H', x), bal)
    for k_ in 'DEFG':
        c.eq(f'供应商对账单 合计 {k_}', bk.at(RB.GDZ, k_, g['total']), tot[k_])


def compare_more(bk, V, c):
    """品牌库存周转、供应商往来、费用汇总、资金汇总、首页"""
    ROWS = RB.ROWS
    E = V.E
    s, e, sp = V.s, V.e, V.sp
    for b in range(1, NB + 1):
        x = 4 + b
        name = E.brand_raw[b - 1]
        end, start = V.K[b][e]['end'], V.K[b][sp]['end']
        blank = name == '' and abs(end) < 0.005 and abs(start) < 0.005
        buy, ret = V.kc_sum('buy', b, s, e), V.kc_sum('ret', b, s, e)
        cogs, adj = V.kc_sum('cogs', b, s, e), V.kc_sum('adj', b, s, e)
        avg = (start + end) / 2
        tim = div(cogs, avg)
        vals = dict(B=start, C=buy, D=ret, E=buy - ret, F=cogs, G=adj, H=end, I=avg, J=tim)
        for k_, v in vals.items():
            c.eq(f'品牌库存周转 {k_}{x}', bk.at(RB.KCZ, k_, x), '' if blank else v)
    for i, u in enumerate([u for u in V.W if u['fl']]):
        x = 6 + i
        vals = dict(A=u['name'], C=-u['hS'], D=u['buyP'], E=u['retP'], F=u['payP'], G=u['refP'], H=-u['hE'], I=max(0, -u['hE']),
                    J=max(0, u['hE']), K=u['oE'], L=max(0, u['oE']), M=max(0, -u['oE']))
        for k_, v in vals.items():
            c.eq(f'供应商往来 {k_}{x}', bk.at(RB.GYW, k_, x), v)
    # 资金汇总 ①
    for a in range(1, N_ACC + 1):
        z = V.Z[a - 1]
        x = 4 + a
        show = z['ex'] == 1
        for k_, key in (('C', 'bS'), ('D', 'incP'), ('E', 'expP'), ('F', 'tinP'), ('G', 'toutP'), ('H', 'bE')):
            c.eq(f'资金汇总 {k_}{x}', bk.at(RB.ZJH, k_, x), z[key] if show else '')
    # 费用汇总: the 收支类别 of type 费用 / 其他收入 listed one under the other, then 折旧摊销, 存货盘盈盘亏报损, 赠品; ① by shop, ② by month
    fyh = ROWS['fyh']
    items = [('cat', c) for c in range(1, N_CAT + 1) if E.cat_first[c - 1] == 1 and E.cat_type[c - 1] in (T_FY, T_QS)]
    items += [('dep', 0), ('adj', P_ADM), ('gift', P_SELL)]
    names = {'dep': SPECIAL[X_DEP], 'adj': SPECIAL[X_ADJ], 'gift': SPECIAL[X_GIFT]}
    zcd = V.zcd_rows()
    for j in range(N_CAT + 3):
        x = fyh['first'] + j
        if j >= len(items):
            c.eq(f'费用汇总 空行 A{x}', bk.at(RB.FYH, 'A', x), '')
            continue
        kind, c_ = items[j]
        if kind == 'cat':
            rows = [r for r in E.zj + E.fy if r.get('cq') == c_]
            by = lambda f: sum(r['pa'] for r in rows if f(r))
            shop_v = lambda si: by(lambda r: r['se'] == si)
            brand_v = by(lambda r: r['se'] == 0 and r['be'] > 0)
            pub_v = by(lambda r: r['se'] == 0 and r['be'] == 0)
            name = E.cat_raw[c_ - 1]
        elif kind == 'dep':
            shop_v = lambda si: sum(z['depP'] for z in zcd if z['sq'] == si)
            brand_v = 0
            pub_v = sum(z['depP'] for z in zcd if z['sq'] == 0)
            name = names[kind]
        else:
            kt = [r for r in E.kt if r['pl'] == c_ and s <= r['mi'] <= e]
            shop_v = lambda si: sum(r['cost'] for r in kt if r['sq'] == si)
            brand_v = sum(r['cost'] for r in kt if r['sq'] == 0 and r['bq'] > 0)
            pub_v = sum(r['cost'] for r in kt if r['sq'] == 0 and r['bq'] == 0)
            name = names[kind]
        c.eq(f'费用汇总 名称 A{x}', bk.at(RB.FYH, 'A', x), name)
        tot = 0
        for si in range(1, NS + 1):
            v = shop_v(si)
            tot += v
            c.eq(f'费用汇总 {CL(2 + si)}{x}', bk.at(RB.FYH, CL(2 + si), x), v)
        c.eq(f'费用汇总 品牌 {x}', bk.at(RB.FYH, CL(3 + NS), x), brand_v)
        c.eq(f'费用汇总 公共 {x}', bk.at(RB.FYH, CL(4 + NS), x), pub_v)
        c.eq(f'费用汇总 合计 {x}', bk.at(RB.FYH, CL(5 + NS), x), tot + brand_v + pub_v)
        x2 = fyh['m_first'] + j
        for i in range(1, 13):
            m = V.ym(i)
            if not 1 <= m <= N_MON:
                want = ''
            elif kind == 'cat':
                want = sum(r['em'] for r in E.zj + E.fy if r.get('cq') == c_ and r['ea'] <= m <= r['ez'])
            elif kind == 'dep':
                want = V.Y[m - 1]['dep_s'] + V.Y[m - 1]['dep_a']
            else:
                want = V.Y[m - 1]['kt_a' if kind == 'adj' else 'kt_s']
            c.eq(f'费用汇总② {CL(2 + i)}{x2}', bk.at(RB.FYH, CL(2 + i), x2), want)
    # 首页 KPI
    h = ROWS['home']
    kp = [V.yrange('rev', s, e), V.yrange('cost', s, e), V.yrange('gp', s, e), div(V.yrange('gp', s, e), V.yrange('inc', s, e)),
          V.yrange('oper', s, e), V.yrange('np', s, e), sum(1 for o in V.od if o['pf'] and o['revP'] > 0), V.yrange('newc', s, e)]
    for j, v in enumerate(kp):
        c.eq(f'首页 KPI {CL(1 + j)}{h["k1"]}', bk.at(RB.HOME, CL(1 + j), h['k1']), v)
    gbe = sum(o['gdE'] for o in V.od) - sum(o['qsE'] for o in V.od) - V.pool['E']
    k2 = [None, None, sum(o['arE'] for o in V.od), sum(o['avE'] for o in V.od), gbe, sum(o['tail'] for o in V.od if o['tail'] > 0)]
    for j, v in enumerate(k2):
        if v is not None:
            c.eq(f'首页 余额 {CL(1 + j)}{h["k2"]}', bk.at(RB.HOME, CL(1 + j), h['k2']), v)


def compare_checks(bk, V, c):
    """首页 ③ (every check's number) and 品牌库存周转 ③ (system stock, b)"""
    E = V.E
    ROWS = RB.ROWS
    snap = -1
    if B:
        snaps = [m for m in range(0, V.e + 1) if V.sysany[m] > 0]
        snap = max(snaps) if snaps else -1
        k = ROWS['kcz']['sys']
        lab = '还没有贴系统的库存余额' if snap < 0 else '库存日期：' + _month_end_text(E.open, snap)
        c.eq('品牌库存周转③ 日期', bk.at(RB.KCZ, 'A', k['snap'] + 1), lab)
        tb = tc = 0
        for b in range(1, NB + 1):
            x = k['first'] + b - 1
            sysv = V.K[b][snap]['sys'] if snap >= 0 else ''
            endv = V.K[b][snap]['end'] if snap >= 0 else ''
            c.eq(f'品牌库存周转③ 系统 {x}', bk.at(RB.KCZ, 'B', x), sysv)
            c.eq(f'品牌库存周转③ 账上 {x}', bk.at(RB.KCZ, 'C', x), endv)
            c.eq(f'品牌库存周转③ 差额 {x}', bk.at(RB.KCZ, 'D', x), endv - sysv if snap >= 0 else '')
            if snap >= 0:
                tb += sysv
                tc += endv
        c.eq('品牌库存周转③ 合计差额', bk.at(RB.KCZ, 'D', k['total']), tc - tb)
    lists = ([E.xs, E.cg] if A else [E.do, E.dx, E.dr, E.dk, E.ds, E.bc]) + [E.zj, E.fy, E.kt, E.zc, E.qc, E.dw]
    want = [(0, None), (0, None)]
    for rows in lists:
        want.append((sum(1 for r in rows if TMI.is_red(r.get('tip', ''))), sum(1 for r in rows if str(r.get('tip', '')).startswith('注意'))))
    tips = list(E.jc_tip.values())
    want.append((sum(1 for m in tips if TMI.is_red(m)), sum(1 for m in tips if m.startswith('注意'))))
    want.append((sum(1 for r in E.zj if r['sus'] == 1 and r['ok'] == 1), None))
    neg = 0
    for b in range(1, NB + 1):
        end, start = V.K[b][V.e]['end'], V.K[b][V.sp]['end']
        blank = E.brand_raw[b - 1] == '' and abs(end) < 0.005 and abs(start) < 0.005
        if not blank and end < -0.005:
            neg += 1
    want.append((neg, None))
    num_ = lambda k: N(E.set.get(k))
    cnt = lambda key, lim: sum(1 for o in V.od if o[key] != '' and o[key] > lim)
    want += [(cnt('dt', num_('d_tail')), None), (cnt('dg', num_('d_gb')), None), (cnt('dw', num_('d_wait')), None)]
    want.append((V.pool['E'] - sum(o['aE'] for o in V.od), None))
    if B:
        d = 0
        if snap >= 0:
            d = sum(V.K[b][snap]['end'] - V.K[b][snap]['sys'] for b in range(1, NB + 1))
        want.append((abs(d), None))
    oq = max([r['oq'] for r in E.xs] + [0]) if A else max([r['oq'] for r in E.do] + [r['oq'] for r in E.bc] + [0])
    want.append((max(0, oq - N_ORD), None))
    h0, h1 = ROWS['home']['checks']
    c.eq('首页 检查行数', h1 - h0 + 1, len(want))
    for j, (f, g) in enumerate(want):
        x = h0 + j
        c.eq(f'首页 检查 F{x}', bk.at(RB.HOME, 'F', x), f)
        if g is not None:
            c.eq(f'首页 检查 G{x}', bk.at(RB.HOME, 'G', x), g)


def _month_end_text(open_serial, snap):
    """TEXT(EDATE(开账日期, snap) - 1, "yyyy-mm-dd")"""
    o = EPOCH + dt.timedelta(days=int(open_serial))
    y, m = o.year, o.month + snap
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    d = dt.date(y, m, 1) - dt.timedelta(days=1)
    return d.strftime('%Y-%m-%d')
