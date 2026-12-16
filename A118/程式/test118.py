"""A118 test: the test book (tdata118) written into a merged book (entry + report sheets), recalculated in LibreOffice for a few views
(首页 year / month, statement units and dates, lists), then every computed cell compared with the Python model (tmodel118, tmodel118b).
usage: A118_SMALL=1 python3 -B test118.py <recalc.py> <work dir> [--clean] [--reuse] [--views=1,3]
       python3 -B test118.py <recalc.py> <out dir> --pair [--merged <file>]     (full size 示范/: build both books and compare once)"""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout118 import *
import tmodel118 as TM
from tmodel118 import Entry, TR, gen, N, isnum, serial, xround, match, tips, counts, is_red
from tmodel118b import Report
import tdata118
import demo118
import fill118
import build118
import rbase118 as RB
import ledger118 as LG
from openpyxl.utils import get_column_letter as CL
from ledger118b import MD_COLS

T = CT
D = dt.date

VIEWS = {
    1: dict(),
    2: dict(year=2026, month=7, kd=('人保财险', D(2026, 6, 1), D(2026, 8, 31)), gd=('华彩漆料行', D(2026, 6, 1), D(2026, 7, 31)),
            hk=('鸿运物流', '是'), wq='王强'),
    3: dict(year=2026, month=5, kd=('不在表里的', None, None), hk=('鸿运物流', None)),
    4: dict(year=2027, month=None, gd=('恒通汽配', None, D(2026, 8, 31)), wq='陈伟'),
}


def set_view(wb, v):
    h = wb[RB.HOME]
    h['B4'] = v.get('year')
    h['D4'] = v.get('month')
    if 'kd' in v:
        u, a, b = v['kd']
        ws = wb[RB.KD]
        ws['B3'], ws['D3'], ws['F3'] = u, a, b
    if 'gd' in v:
        u, a, b = v['gd']
        ws = wb[RB.GDZ]
        ws['B3'], ws['D3'], ws['F3'] = u, a, b
    if 'hk' in v:
        ws = wb[RB.HK]
        ws['B3'], ws['E3'] = v['hk']
    if 'wq' in v:
        wb[RB.WQ]['B3'] = v['wq']


def val(x):
    if isinstance(x, (dt.datetime, dt.date)):
        return serial(x)
    if isinstance(x, dt.time):
        return 0.0
    return x


class Cmp:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, where, got, exp):
        self.n += 1
        got, exp = val(got), val(exp)
        if (got is None or got == '') and (exp is None or exp == ''):
            return True
        if isinstance(exp, (int, float)) and not isinstance(exp, bool):
            if isinstance(got, (int, float)) and not isinstance(got, bool) and abs(got - exp) <= 0.006:
                return True
            if (got is None or got == '') and abs(exp) < 0.006:
                return True
        elif isinstance(exp, str) and isinstance(got, str) and got == exp:
            return True
        elif isinstance(exp, str) and isinstance(got, (int, float)) and gen(got) == exp:
            return True
        self.bad.append((where, got, exp))
        return False


def cell(ws, ref):
    return ws[ref].value


# ===================================================================== entry book
def cmp_entry(c, wb, en, tp):
    zj = wb[ZJ]
    for i, x in enumerate(en.zj):
        r = R0 + i
        g = lambda k: zj[f'{ZJc[k]}{r}'].value
        c.eq(f'ZJ{r} tip', g('tip'), tp[ZJ][i])
        if not x['content']:
            continue
        if x['row'].get('cat') is None:
            c.eq(f'ZJ{r} cat', g('cat'), x['cat'])
        c.eq(f'ZJ{r} tot', g('tot'), x['tot'])
        c.eq(f'ZJ{r} bal', g('bal'), x['bal'] if x['bal'] is not None else '')
        for k in ('ok', 'mi', 'eff', 'net', 'peer_i', 'dsc', 'intr', 'dza', 'wk', 'kkd', 'sk', 'lr', 'ln', 'plc', 'dd', 'acc_i'):
            c.eq(f'ZJ{r} {k}', g(k), x[k])
        c.eq(f'ZJ{r} pu', g('pu'), x['pua'])          # 录入本只算自动的（【维修单补充】改的在报表本）
    ys = wb[YS]
    for i, x in enumerate(en.ys):
        r = R0 + i
        g = lambda k: ys[f'{YSc[k]}{r}'].value
        c.eq(f'YS{r} tip', g('tip'), tp[YS][i])
        for k in ('ok', 'mi', 'hamt', 'dza', 'wk', 'kkd', 'sk', 'plc', 'p'):
            c.eq(f'YS{r} {k}', g(k), x[k])
    # 扣减键的段统计（【基础资料】隐藏）：正的最小、最大，负的几笔，有扣减额的几笔
    jcs = wb[JC]
    segs = [[z for z in en.zj if (s_ - 1) * ZJ_SEG < z['j'] <= s_ * ZJ_SEG] for s_ in range(1, N_SEG + 1)] + [list(en.ys)]
    for s_, zs in enumerate(segs, 1):
        pos = [z['wk'] for z in zs if z['wk'] > 0]
        L_ = cp_col(s_)
        c.eq(f'扣减键段{s_} lo', jcs[f'{L_}{SEG_LO}'].value, min(pos) if pos else 1e9)
        c.eq(f'扣减键段{s_} hi', jcs[f'{L_}{SEG_HI}'].value, max(pos) if pos else 0)
        c.eq(f'扣减键段{s_} neg', jcs[f'{L_}{SEG_NEG}'].value, sum(1 for z in zs if z['wk'] < 0))
        c.eq(f'扣减键段{s_} doc', jcs[f'{L_}{SEG_DOC}'].value, sum(1 for z in zs if z['dza'] != 0 and z['wk'] == 0))
    xs = wb[XS]
    for i, x in enumerate(en.xs):
        r = R0 + i
        g = lambda k: xs[f'{XSc[k]}{r}'].value
        c.eq(f'XS{r} tip', g('tip'), tp[XS][i])
        if not x['doc']:
            continue
        c.eq(f'XS{r} payer', g('payer'), TR(en.dw[x['pa'] - 1]['name']) if x['pa'] > 0 else '')     # 自动的
        c.eq(f'XS{r} btype', g('btype'), BTYPES[max(1, x['tauto']) - 1])
        c.eq(f'XS{r} cat', g('cat'), x['cat'])
        c.eq(f'XS{r} otot', g('otot'), x['otot'] if x['otot'] is not None else '')
        for k in ('cnt', 'amt', 'ok', 'mi', 'oft', 'pa', 'tauto', 'first', 'brun', 'lst'):
            c.eq(f'XS{r} {k}', g(k), x[k])
    cg = wb[CG]
    for i, x in enumerate(en.cg):
        r = R0 + i
        g = lambda k: cg[f'{CGc[k]}{r}'].value
        c.eq(f'CG{r} tip', g('tip'), tp[CG][i])
        if not x['doc']:
            continue
        for k in ('cnt', 'amt', 'ok', 'mi', 'mode_i', 'p', 'oft', 'okl', 'brun', 'lst'):
            c.eq(f'CG{r} {k}', g(k), x[k])
        c.eq(f'CG{r} otot', g('otot'), x['otot'] if x['otot'] is not None else '')
    ll = wb[LL]
    for i, x in enumerate(en.ll):
        r = R0 + i
        g = lambda k: ll[f'{LLc[k]}{r}'].value
        c.eq(f'LL{r} tip', g('tip'), tp[LL][i])
        if not x['date']:
            continue
        for k in ('cnt', 'cost', 'ok', 'mi'):
            c.eq(f'LL{r} {k}', g(k), x[k])
    bl = wb[BL]
    for i, x in enumerate(en.bl):
        r = R0 + i
        g = lambda k: bl[f'{BLc[k]}{r}'].value
        c.eq(f'BL{r} tip', g('tip'), tp[BL][i])
        for k in ('ok', 'mi', 'inv', 'cost', 'ap', 'sk'):
            c.eq(f'BL{r} {k}', g(k), x[k])
    wbs = wb[WB]
    for i, x in enumerate(en.wb):
        r = R0 + i
        g = lambda k: wbs[f'{WBc[k]}{r}'].value
        c.eq(f'WB{r} tip', g('tip'), tp[WB][i])
        for k in ('xr', 'pmi', 'perfu', 'e', 'pu', 'tu', 'ok', 'fdate', 'rebs', 'ress', 'pkd', 'rw1', 'rw2', 'early', 'otot'):
            c.eq(f'WB{r} {k}', g(k), x[k])
        c.eq(f'WB{r} perf', g('perf'), x['perf'])
        c.eq(f'WB{r} payer', g('payer'), TR(x['payer']))
        c.eq(f'WB{r} btype', g('btype'), x['btype'])
        for k in ('base', 'reb', 'res'):
            if x['w'].get(k) is None:
                c.eq(f'WB{r} {k}', g(k), x[k])
        xr_ = en.xs[x['xr'] - 1] if x['xr'] else None                 # 维修单的修理类别、合计、车主（导入那张单的）
        c.eq(f'WB{r} cat', g('cat'), xr_['cat'] if xr_ else '')
        c.eq(f'WB{r} amt', g('amt'), xr_['dtot'] if xr_ else '')
        c.eq(f'WB{r} owner', g('owner'), xr_['owner'] if xr_ else '')
    gz = wb[GZ]
    for i, x in enumerate(en.gz):
        r = R0 + i
        g = lambda k: gz[f'{GZc[k]}{r}'].value
        c.eq(f'GZ{r} tip', g('tip'), tp[GZ][i])
        for k in ('ok', 'mi', 'to_i', 'e'):
            c.eq(f'GZ{r} {k}', g(k), x[k])
        for k in ('gross', 'net', 'cost'):
            c.eq(f'GZ{r} {k}', g(k), x[k])
        if x['row'].get('perf') is None:
            c.eq(f'GZ{r} perf', g('perf'), x['perf'])
    dk = wb[DK]
    for i, x in enumerate(en.dk):
        r = R0 + i
        g = lambda k: dk[f'{DKc[k]}{r}'].value
        c.eq(f'DK{r} tip', g('tip'), tp[DK][i])
        c.eq(f'DK{r} rem0', g('rem0'), x['rem0'])
        c.eq(f'DK{r} ok', g('ok'), x['ok'])


# ===================================================================== report book
def mcol(prefix, k):
    return LG.colof(prefix, k)


def cmp_report(c, wb, en, rp, tp):
    v = rp
    lb = wb[RB.LBR]
    names = {}
    for r in range(3, 40):
        a = lb[f'A{r}'].value
        if a:
            names[a] = lb[f'B{r}'].value
    for k, e in (('选年', v.y), ('选月', v.m), ('月末序', v.mend_i), ('年基序', v.base_i), ('年初序', v.ys_i), ('本月序', v.cur_i),
                 ('末序', v.end_i), ('上月末序', v.prev_i), ('月末日', v.mend), ('报开账倒算', v.open_eq), ('报最后月序', v.last_mi),
                 ('报散客序', en.skp)):
        c.eq(f'列表 {k}', names.get(k), e)
    # 维修单底稿
    dd = wb[RB.DDG]
    for k, d in enumerate(v.dd, 1):
        r = k + 1
        for key in ('du', 'mi', 'pu', 'tc', 'amt', 'cost', 'spec', 'inper', 'rem', 'before', 'alloc', 'got', 'due', 'age', 'wq', 'kind'):
            c.eq(f'维修单底稿 {k} {key}', dd[f'{mcol("dd_", key)}{r}'].value, d[key])
    c.eq('维修单底稿 rows', dd[f'{mcol("dd_", "xi")}{len(v.dd) + 2}'].value, 0)
    # 月度底稿
    md = wb[RB.MDG]
    for m in range(1, N_MON + 1):
        for key in MD_COLS:
            c.eq(f'月度底稿 {m} {key}', md[f'{mcol("md_", key)}{m + 1}'].value, v.md[m][key])
    # 往来底稿
    wl = wb[RB.WLD]
    for w in v.wl:
        r = w['k'] + 1
        for key in ('h0', 'o0', 'm0', 'hE', 'hY', 'hP', 'oE', 'oY', 'mE', 'mY', 'mP', 'sm', 'sy', 'ym', 'yy', 'bm', 'by', 'rm', 'ry', 'pm',
                    'py', 'gim', 'giy', 'gom', 'goy', 'pool', 'unp0', 'a1', 'a2', 'a3', 'a4', 'over'):
            c.eq(f'往来底稿 {w["k"]} {key}', wl[f'{mcol("wl_", key)}{r}'].value, w[key])
    # 账户底稿
    zh = wb[RB.ZHD]
    for z in v.zh:
        r = z['a'] + 1
        for key in ('bE', 'bY', 'bP', 'inm', 'outm', 'tinm', 'toutm') + tuple(f'b{m}' for m in range(1, 13)):
            c.eq(f'账户底稿 {z["a"]} {key}', zh[f'{mcol("zh_", key)}{r}'].value, z[key])
    # 流水镜像（收钱对到维修单、管理费）
    mz = wb[RB.MZJ]
    for z in en.zj:
        r = z['j'] + 1
        c.eq(f'流水镜像 {z["j"]} oid', mz[f'{mcol("zj_", "oid")}{r}'].value, z['oid'])
        c.eq(f'流水镜像 {z["j"]} rcv', mz[f'{mcol("zj_", "rcv")}{r}'].value, z['rcv'])
        c.eq(f'流水镜像 {z["j"]} pu', mz[f'{mcol("zj_", "pu")}{r}'].value, z['pu'])        # 按【维修单补充】换过的记给
        c.eq(f'流水镜像 {z["j"]} xo', mz[f'{mcol("zj_", "xo")}{r}'].value, z['xo'])        # 收钱按车牌／单号对上的维修单
    # 销售镜像：按【维修单补充】换过的付款方、业务类型（录入本只算自动的）
    mx = wb[RB.MXS]
    for i, x in enumerate(en.xs, 1):
        if not x['doc']:
            continue
        for key in ('wbr', 'pu', 'tc'):
            c.eq(f'销售镜像 {i} {key}', mx[f'{mcol("xs_", key)}{i + 1}'].value, x[key])
        c.eq(f'销售镜像 {i} otot', mx[f'{mcol("xs_", "otot")}{i + 1}'].value, x['dtot'] if x['dtot'] is not None else 0)
    mcg = wb[RB.MCG]
    for i, x in enumerate(en.cg, 1):
        if x['doc']:
            c.eq(f'采购镜像 {i} otot', mcg[f'{mcol("cg_", "otot")}{i + 1}'].value, x['dtot'] if x['dtot'] is not None else 0)
    ml = wb[RB.MLL]
    for i, l in enumerate(en.ll, 1):
        c.eq(f'领料镜像 {i} oid', ml[f'{mcol("ll_", "oid")}{i + 1}'].value, l.get('oid', 0))
    cmp_visible(c, wb, en, v, tp)


def lines(en):
    return [(i, x) for i, x in enumerate(en.lines, 1) if x['ok'] == 1]


def cmp_visible(c, wb, en, v, tp):
    T_ = T
    # ---------------- 利润表
    lr = wb[RB.LR]
    import report118a as RA
    for lab, key, bold in RA.PL_ROWS:
        if key == '%':
            continue
        rr = RB.ROWS['lr_' + key]
        k, sg = (key[1:], -1) if key.startswith('-') else (key, 1)
        c.eq(f'利润表 {lab} 本月', lr[f'B{rr}'].value, sg * (v.md[v.cur_i][k] if v.cur_i > 0 else 0))
        c.eq(f'利润表 {lab} 本年', lr[f'C{rr}'].value, sg * v.mds(k, v.ystart_i, v.end_i))
        for m in range(1, 13):
            mi = v.base_i + m
            e = '' if mi > v.end_i or mi < 1 else sg * v.md[mi][k]
            c.eq(f'利润表 {lab} {m}月', lr.cell(rr, 3 + m).value, e)
        c.eq(f'利润表 {lab} 开账以来', lr[f'P{rr}'].value, sg * v.mds(k, 1, v.end_i))
    # ---------------- 资产负债表
    zc = wb[RB.ZC]
    rows = RB.ROWS['zc']
    for key, rr in rows.items():
        if key is None:
            continue
        c.eq(f'资产负债表 {key} 月末', zc[f'B{rr}'].value, v.bsE[key])
        c.eq(f'资产负债表 {key} 年初', zc[f'C{rr}'].value, v.bsY[key])
    # ---------------- 收支明细表
    sz = wb[RB.SZ]
    L = lines(en)
    nl = len(L)
    rin = lambda z: (z['inc'] + (z['outp'] if z['peer_i'] > 0 else 0)) if z['ok'] else 0
    rout = lambda z: (z['outp'] + (z['inc'] if z['peer_i'] > 0 else 0)) if z['ok'] else 0
    cur = [z for z in en.zj if z['mi'] == v.cur_i and z['ok']]
    grp = lambda bc: [1, 2, 3, 3, 5, 6][bc - 1]
    gt = {}
    for li, x in L:
        g = grp(x['bc'])
        gt[g] = gt.get(g, 0) + sum(rin(z) for z in cur if z['ln'] == li) - sum(rout(z) for z in cur if z['ln'] == li)
    prevb = prevg = 0
    for k, (li, x) in enumerate(L, 1):
        rr = 3 + k
        cv = sum(rin(z) for z in cur if z['ln'] == li)
        dv = -sum(rout(z) for z in cur if z['ln'] == li)
        g = grp(x['bc'])
        c.eq(f'收支明细表 行{k} 名称', sz[f'B{rr}'].value, TR(x['name']))
        c.eq(f'收支明细表 行{k} 大类', sz[f'A{rr}'].value, LINE_BLOCKS[x['bc'] - 1] if x['bc'] != prevb else '')
        c.eq(f'收支明细表 行{k} 收入', sz[f'C{rr}'].value, cv)
        c.eq(f'收支明细表 行{k} 支出', sz[f'D{rr}'].value, dv)
        c.eq(f'收支明细表 行{k} 合计', sz[f'E{rr}'].value, gt[g] if g != prevg else '')
        prevb, prevg = x['bc'], g
    rr = 3 + nl + 1
    c0 = sum(rin(z) for z in cur if z['ln'] == 0)
    d0 = -sum(rout(z) for z in cur if z['ln'] == 0)
    c.eq('收支明细表 没分行 收入', sz[f'C{rr}'].value, c0)
    c.eq('收支明细表 没分行 支出', sz[f'D{rr}'].value, d0)
    tot_c = sum(rin(z) for z in cur)
    tot_d = -sum(rout(z) for z in cur)
    c.eq('收支明细表 合计 收入', sz[f'C{rr + 1}'].value, tot_c)
    c.eq('收支明细表 合计 支出', sz[f'D{rr + 1}'].value, tot_d)
    c.eq('收支明细表 合计', sz[f'E{rr + 1}'].value, tot_c + tot_d)
    accs = [z for z in v.zh if z['ok'] == 1]
    c.eq('收支明细表 月初结余', sz[f'C{rr + 2}'].value, sum(z['bP'] for z in v.zh))
    c.eq('收支明细表 月末结余', sz[f'E{rr + 2}'].value, sum(z['bE'] for z in v.zh))
    for k, z in enumerate(accs, 1):
        r2 = 3 + k
        c.eq(f'收支明细表 账户{k}', sz[f'G{r2}'].value, TR(en.acc[z['a'] - 1]['name']))
        c.eq(f'收支明细表 账户{k} 月初', sz[f'H{r2}'].value, z['bP'])
        c.eq(f'收支明细表 账户{k} 月末', sz[f'I{r2}'].value, z['bE'])
    na = len(accs)
    c.eq('收支明细表 账户合计 月初', sz[f'H{3 + na + 1}'].value, sum(z['bP'] for z in accs))
    c.eq('收支明细表 核对', sz[f'I{3 + na + 2}'].value, xround(sum(z['bP'] for z in accs) + tot_c + tot_d - sum(z['bE'] for z in accs), 2))
    st = max(nl + 5, na + 4)
    c.eq('收支明细表 流水表头', sz[f'A{3 + st}'].value, '日期')
    for k, z in enumerate(cur[:RB.N_MLIST], 1):
        r2 = 3 + st + k
        row = z['row']
        c.eq(f'收支明细表 流水{k} 日期', sz[f'A{r2}'].value, f'{TM.ymd(z["du"]).year}年{TM.ymd(z["du"]).month}月{TM.ymd(z["du"]).day}日')
        c.eq(f'收支明细表 流水{k} 内容', sz[f'B{r2}'].value, gen(row.get('memo')))
        c.eq(f'收支明细表 流水{k} 类别', sz[f'C{r2}'].value, gen(z['cat']))
        c.eq(f'收支明细表 流水{k} 收入', sz[f'D{r2}'].value, z['inc'] if z['inc'] != 0 else '')
        c.eq(f'收支明细表 流水{k} 支出', sz[f'E{r2}'].value, -z['outp'] if z['outp'] != 0 else '')
        c.eq(f'收支明细表 流水{k} 结余合计', sz[f'F{r2}'].value, z['tsum'])
        c.eq(f'收支明细表 流水{k} 账户', sz[f'G{r2}'].value, gen(row.get('acct')))
        c.eq(f'收支明细表 流水{k} 往来单位', sz[f'I{r2}'].value, gen(row.get('party')))
    c.eq('收支明细表 流水完', sz[f'A{3 + st + min(len(cur), RB.N_MLIST) + 1}'].value, '')
    # ---------------- 首页
    hp = wb[RB.HOME]
    kp = {8: ('cnt',), 9: ('r1', 'r2', 'r3', 'r4', 'r5'), 10: ('rev',), 11: ('gross',), 13: ('np',), 14: ('cash',)}
    for rr, keys in kp.items():
        c.eq(f'首页 {rr} 本月', hp[f'B{rr}'].value, sum(v.md[v.cur_i][k] for k in keys) if v.cur_i > 0 else 0)
        c.eq(f'首页 {rr} 本年', hp[f'C{rr}'].value, sum(v.mds(k, v.ystart_i, v.end_i) for k in keys))
    cn = counts(tp)
    for i, sh in enumerate(COUNT_SHEETS):
        c.eq(f'首页 {sh} 红字', hp[f'G{8 + i}'].value, cn[sh][0])
        c.eq(f'首页 {sh} 注意', hp[f'H{8 + i}'].value, cn[sh][1])
    rc = RB.ROWS['home_checks']
    c.eq('首页 资产负债表核对', hp[f'H{rc}'].value, v.bsE['CHK'])
    c.eq('首页 收支明细表核对', hp[f'H{rc + 1}'].value, 0)
    tu = [z for z in en.zj if z['eff'] == T_['内部调账'] and z['peer_i'] == 0 and z['net'] != 0 and 1 <= z['mi'] <= v.end_i]
    c.eq('首页 内部调账没配平 笔数', hp[f'G{rc + 2}'].value, len(tu))
    c.eq('首页 内部调账没配平', hp[f'H{rc + 2}'].value, sum(z['net'] for z in tu))
    dq = [z for z in en.zj if z['ok'] and z['eff'] == 0 and z['net'] != 0 and 1 <= z['mi'] <= v.end_i]
    c.eq('首页 待查 笔数', hp[f'G{rc + 3}'].value, len(dq))
    c.eq('首页 待查', hp[f'H{rc + 3}'].value, sum(z['net'] for z in dq))
    nx = [z for z in en.zj if z['ok'] and z['ct'] == T_['收款'] and TR(z['row'].get('party')) == '' and z['kk'] != '' and z['xo'] == 0
          and z['pua'] > 0 and 1 <= z['mi'] <= v.end_i]
    c.eq('首页 收钱对不上维修单 笔数', hp[f'G{rc + 9}'].value, len(nx))
    c.eq('首页 收钱对不上维修单', hp[f'H{rc + 9}'].value, sum(z['net'] for z in nx))
    # ---------------- 对账单
    cmp_stmt(c, wb, en, v, 'kd')
    cmp_stmt(c, wb, en, v, 'gd')
    cmp_lists(c, wb, en, v)
    cmp_more(c, wb, en, v)


def h_date(en, rp, u, op, d):
    if u <= 0 or en.dw[u - 1]['ok'] != 1:
        return None
    f = (lambda x: x < d) if op == '<' else (lambda x: x <= d)
    h0 = xround(en.dw[u - 1]['ar0'] - en.dw[u - 1]['ap0'], 2)
    return xround(h0 + sum(x['amt'] for x in en.xs if x['pu'] == u and x['ok'] == 1 and f(x['date']))
                  + sum(y['hamt'] for y in en.ys if y['p'] == u and f(y['du']))
                  - sum(cx['amt'] for cx in en.cg if cx['p'] == u and cx['ok'] == 1 and f(cx['date']))
                  - sum(b['ap'] for b in en.bl if b['p'] == u and f(b['du']))
                  - sum(rp.hn(z) for z in en.zj if z['pu'] == u and f(z['du'])), 2)


def stmt_rows(en, rp, u, a, b):
    out = []
    xs_index = {id(x): i for i, x in enumerate(en.xs, 1)}
    for i, x in enumerate(en.xs, 1):
        if x['oft'] == 1 and x['ok'] == 1 and x['pu'] == u and a <= x['date'] <= b:
            out.append((x['date'] * 100000 + i, 'xs', x))
    for y in en.ys:
        if y['sk'] > 0 and y['p'] == u and a <= y['du'] <= b:
            out.append((y['sk'], 'ys', y))
    for i, cx in enumerate(en.cg, 1):
        if cx['oft'] == 1 and cx['ok'] == 1 and cx['p'] == u and a <= cx['date'] <= b:
            out.append((cx['date'] * 100000 + SK_OFF['cg'] + i, 'cg', cx))
    for bx in en.bl:
        if bx['sk'] > 0 and bx['p'] == u and a <= bx['du'] <= b:
            out.append((bx['sk'], 'bl', bx))
    for z in en.zj:
        if z['sk'] > 0 and z['pu'] == u and a <= z['du'] <= b:
            out.append((z['sk'], 'zj', z))
    out.sort(key=lambda t: t[0])
    return out


def cmp_stmt(c, wb, en, v, kind):
    sh = wb[RB.KD if kind == 'kd' else RB.GDZ]
    sel = v.v.get(kind)
    dflt = (v.ar_list[0] if v.ar_list else 0) if kind == 'kd' else (v.ap_list[0] if v.ap_list else 0)
    if sel:
        u = v.unit(sel[0], dflt)
        a = serial(sel[1]) if sel[1] else v.mstart
        b = serial(sel[2]) if sel[2] else v.mend
    else:
        u, a, b = dflt, v.mstart, v.mend
    sign = 1 if kind == 'kd' else -1
    op = h_date(en, v, u, '<', a)
    cl = h_date(en, v, u, '<=', b)
    op = 0 if op is None else sign * op
    cl = 0 if cl is None else sign * cl
    c.eq(f'{kind} 期初', sh['B5'].value, op)
    c.eq(f'{kind} 期末', sh['H5'].value, cl)
    rows = stmt_rows(en, v, u, a, b) if u > 0 else []
    bal = op
    inc = dec = 0
    r0 = RB.ROWS[kind]['r0']
    for k, (key, src, x) in enumerate(rows[:RB.N_STMT], 1):
        rr = r0 + k - 1
        if src == 'xs':
            delta, kd_, doc, item, memo = x['dtot'], f"维修单（{BTYPES[max(1, x['tc']) - 1]}）", x['doc'], x['plate'], x['owner']
        elif src == 'ys':
            delta, kd_ = x['hamt'], '登记应收' if x['ki'] == 1 else '登记应付'
            doc, item, memo = gen(x['row'].get('doc')), gen(x['row'].get('ref')), gen(x['row'].get('memo'))
        elif src == 'cg':
            delta, kd_, doc, item, memo = -x['dtot'], '入库单', x['doc'], x['item'], ''
        elif src == 'bl':
            delta, kd_ = -x['ap'], BL_KINDS[max(1, x['ki']) - 1]
            doc, item, memo = gen(x['row'].get('doc')), gen(x['row'].get('item')), ''
        else:
            delta = -v.hn(x)
            kd_ = ('收款' if x['eff'] == T['收款'] else '付款') + (f"（含优惠 {x['dsc']:.2f}）" if x['dsc'] != 0 else '')
            doc, item = '', gen(x['row'].get('ref'))
            memo = gen(x['row'].get('memo')) + '（' + gen(x['row'].get('acct')) + '）'
        delta = sign * delta
        bal = xround(bal + delta, 2)
        inc += max(0, delta)
        dec += max(0, -delta)
        c.eq(f'{kind} {k} 日期', sh[f'A{rr}'].value, key // 100000)
        c.eq(f'{kind} {k} 类型', sh[f'B{rr}'].value, kd_)
        c.eq(f'{kind} {k} 单号', sh[f'C{rr}'].value, doc)
        c.eq(f'{kind} {k} 车牌', sh[f'D{rr}'].value, item)
        c.eq(f'{kind} {k} 摘要', sh[f'E{rr}'].value, memo)
        c.eq(f'{kind} {k} 增加', sh[f'F{rr}'].value, delta if delta > 0 else '')
        c.eq(f'{kind} {k} 减少', sh[f'G{rr}'].value, -delta if delta < 0 else '')
        c.eq(f'{kind} {k} 余额', sh[f'H{rr}'].value, bal)
    c.eq(f'{kind} 完', sh[f'A{r0 + min(len(rows), RB.N_STMT)}'].value, '')
    c.eq(f'{kind} 本期增加', sh['D5'].value, inc)
    c.eq(f'{kind} 本期减少', sh['F5'].value, dec)
    c.eq(f'{kind} 期初＋增加－减少＝期末', xround(op + inc - dec, 2), cl)


def cmp_lists(c, wb, en, v):
    # ---------------- 维修单回款
    hk = wb[RB.HK]
    sel = v.v.get('hk')
    u = 0 if not sel or TR(sel[0]) == '' else (v.unit(sel[0], 0) or -1)
    only = 1 if sel and TR(sel[1]) == '是' else 0
    owe = lambda d: abs(d['due']) > 0.005
    lst = [d for d in v.dd if d['inper'] == 1 and (u == 0 or d['pu'] == u) and (owe(d) if only else (owe(d) or d['mi'] >= v.ystart_i))]
    for k, d in enumerate(lst[:RB.N_OLIST], 1):
        rr = 6 + k
        c.eq(f'维修单回款 {k} 日期', hk[f'A{rr}'].value, d['du'])
        c.eq(f'维修单回款 {k} 单号', hk[f'B{rr}'].value, d['dk'][1:])
        c.eq(f'维修单回款 {k} 付款方', hk[f'E{rr}'].value, TR(en.dw[d['pu'] - 1]['name']))
        c.eq(f'维修单回款 {k} 产值', hk[f'G{rr}'].value, d['amt'])
        c.eq(f'维修单回款 {k} 已收', hk[f'H{rr}'].value, d['got'])
        c.eq(f'维修单回款 {k} 还欠', hk[f'I{rr}'].value, d['due'])
    c.eq('维修单回款 完', hk[f'A{7 + min(len(lst), RB.N_OLIST)}'].value, '')
    c.eq('维修单回款 合计还欠', hk['I6'].value, sum(d['due'] for d in lst[:RB.N_OLIST]))
    # ---------------- 应收账款
    ys = wb[RB.YSR]
    for k, kk in enumerate(v.ar_list, 1):
        w = v.wl[kk - 1]
        rr = 5 + k
        c.eq(f'应收账款 {k} 单位', ys[f'A{rr}'].value, TR(en.dw[kk - 1]['name']))
        c.eq(f'应收账款 {k} 年初', ys[f'D{rr}'].value, w['hY'])
        c.eq(f'应收账款 {k} 产值', ys[f'E{rr}'].value, w['sy'])
        c.eq(f'应收账款 {k} 收款', ys[f'F{rr}'].value, w['ry'])
        c.eq(f'应收账款 {k} 月末', ys[f'H{rr}'].value, w['hE'])
        c.eq(f'应收账款 {k} 超账期', ys[f'O{rr}'].value, w['over'])
    c.eq('应收账款 完', ys[f'A{6 + len(v.ar_list)}'].value, '')
    # ---------------- 应付账款
    yf = wb[RB.YF]
    for k, kk in enumerate(v.ap_list, 1):
        w = v.wl[kk - 1]
        rr = 5 + k
        c.eq(f'应付账款 {k} 单位', yf[f'A{rr}'].value, TR(en.dw[kk - 1]['name']))
        c.eq(f'应付账款 {k} 年初', yf[f'C{rr}'].value, -w['hY'])
        c.eq(f'应付账款 {k} 进货', yf[f'D{rr}'].value, w['by'])
        c.eq(f'应付账款 {k} 付款', yf[f'F{rr}'].value, w['py'])
        c.eq(f'应付账款 {k} 月末', yf[f'H{rr}'].value, -w['hE'])
    # ---------------- 保险管理费 ①
    gl = wb[RB.GL]
    ins = [w for w in v.wl if w['mc']]
    for k, w in enumerate(ins, 1):
        rr = 5 + k
        late = sum((z['net'] - TM_gret(en, v, z)) for z in en.zj if z['pu'] == w['k'] and z['eff'] == T['保险管理费'] and z['net'] > 0
                   and z['du'] <= v.mend - en.mdays and z['mi'] >= 1)
        c.eq(f'保险管理费 {k} 公司', gl[f'A{rr}'].value, TR(en.dw[w['k'] - 1]['name']))
        c.eq(f'保险管理费 {k} 月末还没退', gl[f'E{rr}'].value, w['mE'])
        c.eq(f'保险管理费 {k} 超过天数', gl[f'F{rr}'].value, late)
    # ---------------- 外勤绩效 ①
    wq = wb[RB.WQ]
    sel = v.v.get('wq')
    r1 = RB.ROWS['wq']['r1']
    people = [i for i, y in enumerate(en.yg, 1) if y['ok'] == 1 and (y['ext'] == 1 or any(w['e'] == i and w['pmi'] == v.cur_i for w in en.wb))]
    for k, i in enumerate(people, 1):
        rr = r1 + k - 1
        rows = [w for w in en.wb if w['e'] == i and w['pmi'] == v.cur_i]
        c.eq(f'外勤绩效 {k} 姓名', wq[f'A{rr}'].value, TR(en.yg[i - 1]['name']))
        c.eq(f'外勤绩效 {k} 台次', wq[f'B{rr}'].value, len(rows))
        c.eq(f'外勤绩效 {k} 绩效', wq[f'G{rr}'].value, sum(w['perfu'] for w in rows))
        c.eq(f'外勤绩效 {k} 工资表', wq[f'H{rr}'].value, sum(N(g['perf']) for g in en.gz if g['e'] == i and g['mi'] == v.cur_i and g['ok']))
    e_sel = 0 if not sel else (match(en.yg_names, sel) or -1)
    r2 = RB.ROWS['wq']['r2']
    cars = [w for w in en.wb if w['ok'] and w['e'] > 0 and w['pmi'] == v.cur_i and (e_sel == 0 or w['e'] == e_sel)]
    for k, w in enumerate(cars, 1):
        rr = r2 + k - 1
        c.eq(f'外勤绩效 车{k} 车牌', wq[f'B{rr}'].value, TR(w['w'].get('plate')))
        c.eq(f'外勤绩效 车{k} 绩效', wq[f'M{rr}'].value, w['perfu'])
    c.eq('外勤绩效 车 完', wq[f'A{r2 + len(cars)}'].value, '')
    # ---------------- 工资汇总 ②
    gzh = wb[RB.GZH]
    r2 = RB.ROWS['gzh']['r2']
    up = lambda mi: 1 <= mi <= v.end_i
    emps = [i for i, y in enumerate(en.yg, 1) if y['ok'] == 1]
    tot = 0
    for k, i in enumerate(emps, 1):
        rr = r2 + k - 1
        net = sum(g['net'] for g in en.gz if g['ok'] and g['e'] == i and up(g['mi']))
        paid = sum(-z['net'] for z in en.zj if z['eff'] == T['发工资'] and z['e'] == i and up(z['mi']))
        owe_ = xround(en.yg[i - 1]['w0'] + net - paid, 2)
        tot += owe_
        c.eq(f'工资汇总 {k} 还欠', gzh[f'E{rr}'].value, owe_)
    z = RB.ROWS['gzh']['z']
    c.eq('工资汇总 合计＝资产负债表', gzh[f'E{z + 1}'].value, v.bsE['wage'] - max(0, 0))
    # ---------------- 资金汇总
    zjh = wb[RB.ZJH]
    for k, zz in enumerate([z for z in v.zh if z['ok'] == 1], 1):
        rr = 5 + k
        for col_, key in (('C', 'bY'), ('D', 'bP'), ('E', 'inm'), ('F', 'outm'), ('G', 'tinm'), ('H', 'toutm'), ('I', 'bE')):
            c.eq(f'资金汇总 {k} {key}', zjh[f'{col_}{rr}'].value, zz[key])


def months(v):
    """(m, 月序 or None when the month is shown empty)"""
    return [(m, v.base_i + m if 1 <= v.base_i + m <= v.end_i else None) for m in range(1, 13)]


def div_(a, b):
    return '' if abs(b) < 0.000001 else a / b


def cmp_more(c, wb, en, v):
    rin = lambda z: (z['inc'] + (z['outp'] if z['peer_i'] > 0 else 0)) if z['ok'] else 0
    rout = lambda z: (z['outp'] + (z['inc'] if z['peer_i'] > 0 else 0)) if z['ok'] else 0
    # ---------------- 收支年表
    sn = wb[RB.SN]
    L = lines(en)
    nl = len(L)
    rows_ = [('line', li) for li, _ in L] + [('line', 0), ('all', None), ('open', None), ('close', None)]
    for k, (kind, li) in enumerate(rows_, 1):
        rr = 3 + k
        for m, mi in months(v):
            if mi is None:
                e = ''
            elif kind == 'line':
                e = sum(rin(z) - rout(z) for z in en.zj if z['ln'] == li and z['mi'] == mi)
            elif kind == 'all':
                e = sum(rin(z) - rout(z) for z in en.zj if z['mi'] == mi)
            elif kind == 'open':
                e = sum(z['bY'] if m == 1 else N(z[f'b{m - 1}']) for z in v.zh)
            else:
                e = sum(N(z[f'b{m}']) for z in v.zh)
            c.eq(f'收支年表 {k} {m}月', sn.cell(rr, 2 + m).value, e)
    c.eq('收支年表 完', sn[f'B{3 + nl + 5}'].value, '')
    # ---------------- 经营分析 ①②③
    jy = wb[RB.JY]
    mo = lambda d: d['mi'] == v.cur_i
    yr = lambda d: v.ystart_i <= d['mi'] <= v.end_i
    for (r_first, _), key, n_ in ((RB.ROWS['jy1'], 'tc', len(BTYPES)), (RB.ROWS['jy2'], 'kind', 3)):
        tot = dict(B=0, C=0, D=0, H=0, I=0, J=0, M=0, N=0)
        for j in range(n_):
            rr = r_first + j
            sel_ = [d for d in v.dd if d[key] == j + 1]
            B = sum(1 for d in sel_ if mo(d))
            C = sum(d['amt'] for d in sel_ if mo(d))
            D = sum(d['cost'] for d in sel_ if mo(d))
            H = sum(1 for d in sel_ if yr(d))
            I = sum(d['amt'] for d in sel_ if yr(d))
            J = sum(d['cost'] for d in sel_ if yr(d))
            Mv = sum(d['got'] for d in sel_ if yr(d))
            Nv = sum(d['due'] for d in sel_ if yr(d))
            for col_, e in (('B', B), ('C', C), ('D', D), ('E', C - D), ('F', div_(C - D, C)), ('G', div_(C, B)), ('H', H), ('I', I),
                            ('J', J), ('K', I - J), ('L', div_(I - J, I)), ('M', Mv), ('N', Nv)):
                c.eq(f'经营分析 {key}{j + 1} {col_}', jy[f'{col_}{rr}'].value, e)
            for k_, e in (('B', B), ('C', C), ('D', D), ('H', H), ('I', I), ('J', J), ('M', Mv), ('N', Nv)):
                tot[k_] += e
        tr_ = r_first + n_
        for col_ in 'BCDHIJMN':
            c.eq(f'经营分析 {key} 合计 {col_}', jy[f'{col_}{tr_}'].value, tot[col_])
    m0, mt = RB.ROWS['jy3']
    tots = {}
    for m, mi in months(v):
        rr = m0 + m - 1
        vals = {}
        for j, k in enumerate(['cnt', 'r1', 'r2', 'r3', 'r4', 'r5']):
            vals[CL(2 + j)] = '' if mi is None else v.md[mi][k]
        vals['H'] = '' if mi is None else sum(v.md[mi][f'r{t}'] for t in range(1, 6))
        for j, k in enumerate(['rev', 'gross', 'np', 'cash']):
            vals[CL(9 + j)] = '' if mi is None else v.md[mi][k]
        for col_, e in vals.items():
            c.eq(f'经营分析 ③ {m}月 {col_}', jy[f'{col_}{rr}'].value, e)
            tots[col_] = tots.get(col_, 0) + N(e)
    for col_, e in tots.items():
        c.eq(f'经营分析 ③ 全年 {col_}', jy[f'{col_}{mt}'].value, e)
    r4 = RB.ROWS['jy4']
    gin = lambda z: z['net'] if z['eff'] == T['保险管理费'] and z['net'] > 0 else 0
    gout = lambda z: -z['net'] if z['eff'] == T['保险管理费'] and z['net'] < 0 else 0
    late_d = v.mend - en.mdays
    items = [sum(gin(z) for z in en.zj if yr(z)), sum(gout(z) for z in en.zj if yr(z)), sum(w['mE'] for w in v.wl if w['mE'] > 0),
             sum(gin(z) - TM_gret(en, v, z) for z in en.zj if gin(z) > 0 and z['du'] <= late_d and z['mi'] >= 1),
             sum(1 for w in en.wb if w['pmi'] == v.cur_i and w['e'] > 0), sum(w['perfu'] for w in en.wb if w['pmi'] == v.cur_i),
             sum(N(w['reb']) + N(w['res']) for w in en.wb if w['pmi'] == v.cur_i and w['e'] > 0)]
    for j, e in enumerate(items):
        c.eq(f'经营分析 ④ {j + 1}', jy[f'D{r4 + j}'].value, e)
    # ---------------- 费用明细
    fy = wb[RB.FYM]
    pcats = [(i, x) for i, x in enumerate(en.cats, 1) if x['ok'] == 1 and x['ct'] == T['损益']]
    val = lambda i, f: (sum(z['net'] for z in en.zj if z['eff'] == T['损益'] and z['cat_i'] == i and f(z['mi'])) +
                        sum(y['hamt'] for y in en.ys if y['cat_i'] == i and f(y['mi'])))
    for k, (i, x) in enumerate(pcats, 1):
        rr = RB.ROWS['fym'] + k - 1
        c.eq(f'费用明细 {k} 名称', fy[f'A{rr}'].value, TR(x['name']))
        c.eq(f'费用明细 {k} 项目', fy[f'B{rr}'].value, PL_ITEMS[max(1, x['plc']) - 1])
        c.eq(f'费用明细 {k} 本月', fy[f'C{rr}'].value, val(i, lambda mi: mi == v.cur_i))
        c.eq(f'费用明细 {k} 本年', fy[f'D{rr}'].value, val(i, lambda mi: v.ystart_i <= mi <= v.end_i))
        for m, mi in months(v):
            c.eq(f'费用明细 {k} {m}月', fy.cell(rr, 4 + m).value, '' if mi is None else val(i, lambda q, mi=mi: q == mi))
    c.eq('费用明细 完', fy[f'A{RB.ROWS["fym"] + len(pcats)}'].value, '')
    # ---------------- 配件库存
    kc = wb[RB.KCB]
    qc1 = sum(q['amt'] for q in en.qc if q['ok'] and q['it'] == 1)
    inv_at = lambda t: (qc1 + sum(x['amt'] for x in en.cg if x['mode_i'] == 1 and 1 <= x['mi'] <= t)
                        + sum(x['inv'] for x in en.bl if 1 <= x['mi'] <= t) - sum(x['cost'] for x in en.ll if 1 <= x['mi'] <= t))
    Jsel = None
    for m, mi in months(v):
        rr = 4 + m
        if mi is None:
            for col_ in 'BCDEFGHIJK':
                c.eq(f'配件库存 {m}月 {col_}', kc[f'{col_}{rr}'].value, '')
            continue
        B = xround(inv_at(mi - 1), 2)
        C = sum(x['amt'] for x in en.cg if x['mode_i'] == 1 and x['mi'] == mi)
        bl = lambda k: sum(x['inv'] for x in en.bl if x['ki'] == k and x['mi'] == mi)
        E = sum(x['cost'] for x in en.ll if x['mi'] == mi)
        vals = dict(B=B, C=C, D=bl(1), E=E, F=-bl(2), G=bl(3), H=-bl(4), I=bl(5))
        vals['J'] = xround(B + C + vals['D'] - E - vals['F'] + vals['G'] - vals['H'] + vals['I'], 2)
        vals['K'] = (sum(x['amt'] for x in en.cg if x['mode_i'] == 2 and x['mi'] == mi) +
                     sum(x['cost'] for x in en.bl if x['ki'] == 2 and x['mi'] == mi))
        for col_, e in vals.items():
            c.eq(f'配件库存 {m}月 {col_}', kc[f'{col_}{rr}'].value, e)
    c.eq('配件库存 核对', kc['J19'].value, 0)
    # ---------------- 往来借款
    wj = wb[RB.WJ]
    oc = [w for w in v.wl if w['oc']]
    for k, w in enumerate(oc, 1):
        rr = 5 + k
        d = en.dw[w['k'] - 1]
        c.eq(f'往来借款 {k} 单位', wj[f'A{rr}'].value, TR(d['name']))
        c.eq(f'往来借款 {k} 类型', wj[f'B{rr}'].value, DW_TYPES[max(1, d['ti']) - 1])
        c.eq(f'往来借款 {k} 年初', wj[f'C{rr}'].value, w['oY'])
        c.eq(f'往来借款 {k} 变动', wj[f'D{rr}'].value, xround(w['oE'] - w['oY'], 2))
        c.eq(f'往来借款 {k} 月末', wj[f'E{rr}'].value, w['oE'])
    c.eq('往来借款 完', wj[f'A{6 + len(oc)}'].value, '')
    s2 = RB.ROWS['wj']['s2']
    up = lambda mi: 1 <= mi <= v.end_i
    loans = [(i, d) for i, d in enumerate(en.dk, 1) if d['ok'] == 1]
    tot_rem = 0
    for k, (i, d) in enumerate(loans, 1):
        rr = 5 + k
        lb = sum(z['net'] for z in en.zj if z['eff'] == T['借款'] and z['lr'] == i and up(z['mi']))
        lp = sum(-z['net'] - z['intr'] for z in en.zj if z['eff'] == T['还贷款'] and z['lr'] == i and up(z['mi']))
        it = sum(z['intr'] for z in en.zj if z['lr'] == i and up(z['mi']))
        rem = xround(d['rem0'] + lb - lp, 2)
        tot_rem += rem
        for j, e in enumerate([TR(d['id']), TR(d['lender']), d['P'], d['rate'], d['n'], d['rem0'], lb, lp, it, rem]):
            c.eq(f'借款 {k} {j}', wj.cell(rr, s2 + j).value, e)
    z_ = RB.ROWS['wj']['z']
    LJ = CL(s2 + 9)
    nol = xround(sum(q['amt'] for q in en.qc if q['ok'] and q['it'] == 5) +
                 sum(z['net'] for z in en.zj if z['eff'] == T['借款'] and z['lr'] == 0 and up(z['mi'])) -
                 sum(-z['net'] - z['intr'] for z in en.zj if z['eff'] == T['还贷款'] and z['lr'] == 0 and up(z['mi'])), 2)
    c.eq('借款 没有台账的', wj[f'{LJ}{z_}'].value, nol)
    c.eq('借款 合计＝资产负债表', wj[f'{LJ}{z_ + 1}'].value, v.bsE['loan'])
    # ---------------- 保险管理费 ②③
    gl = wb[RB.GL]
    r2 = RB.ROWS['gl']['r2']
    lst = [z for z in en.zj if gin(z) > 0 and z['du'] <= v.mend and (gin(z) - TM_gret(en, v, z) > 0.005 or z['mi'] >= v.ystart_i)]
    for k, z in enumerate(lst[:RB.N_GLIST], 1):
        rr = r2 + k - 1
        gr = TM_gret(en, v, z)
        left = xround(gin(z) - gr, 2)
        state = ('已退完' if gin(z) - gr <= 0.005 else '超过天数没退' if v.mend - z['du'] > en.mdays else
                 '退了一部分' if gr > 0.005 else '还没退')
        for col_, e in (('A', z['du']), ('B', TR(en.dw[max(1, z['pu']) - 1]['name'])), ('C', z['kk'][1:] if z['kk'] else ''),
                        ('D', gen(z['row'].get('memo'))), ('E', gin(z)), ('F', gr), ('G', left),
                        ('H', v.mend - z['du'] if gin(z) - gr > 0.005 else ''), ('I', state)):
            c.eq(f'保险管理费② {k} {col_}', gl[f'{col_}{rr}'].value, e)
    c.eq('保险管理费② 完', gl[f'A{r2 + min(len(lst), RB.N_GLIST)}'].value, '')
    s3 = RB.ROWS['gl']['s3']
    seen = set()
    gx = []
    for z in en.zj:
        if gout(z) > 0:
            key = (z['pu'], z['kk'])
            first = key not in seen
            seen.add(key)
            if first:
                rows = [x for x in en.zj if x['eff'] == T['保险管理费'] and (x['pu'], x['kk']) == key and x['du'] <= v.mend]
                back = sum(gout(x) for x in rows)
                into = sum(gin(x) for x in rows)
                m0 = en.dw[z['pu'] - 1]['m0'] if z['kk'] == '' and z['pu'] > 0 else 0
                g_ = max(0, xround(back - into - m0, 2))
                if g_ > 0.005:
                    gx.append((z, g_))
    for k, (z, g_) in enumerate(gx, 1):
        rr = 5 + k
        for j, e in enumerate([z['du'], TR(en.dw[max(1, z['pu']) - 1]['name']), z['kk'][1:] if z['kk'] else '（空）', g_]):
            c.eq(f'保险管理费③ {k} {j}', gl.cell(rr, s3 + j).value, e)
    c.eq('保险管理费③ 完', gl.cell(6 + len(gx), s3).value, '')
    # ---------------- 外勤绩效 ③
    wq = wb[RB.WQ]
    r3 = RB.ROWS['wq']['r3']
    ext = [i for i, y in enumerate(en.yg, 1) if y['ok'] == 1 and y['ext'] == 1]
    for k, i in enumerate(ext, 1):
        rr = r3 + k - 1
        c.eq(f'外勤③ {k} 姓名', wq[f'A{rr}'].value, TR(en.yg[i - 1]['name']))
        tot = 0
        for m, mi in months(v):
            e = '' if mi is None else sum(w['perfu'] for w in en.wb if w['e'] == i and w['pmi'] == mi)
            tot += N(e)
            c.eq(f'外勤③ {k} {m}月', wq.cell(rr, 1 + m).value, e)
        c.eq(f'外勤③ {k} 全年', wq[f'N{rr}'].value, tot)
    # ---------------- 工资汇总 ①③
    gzh = wb[RB.GZH]
    for m, mi in months(v):
        rr = 4 + m
        vals = {}
        for j, k in enumerate(['lab1', 'lab2', 'lab3']):
            vals[CL(2 + j)] = '' if mi is None else v.md[mi][k]
        vals['E'] = '' if mi is None else sum(v.md[mi][k] for k in ('lab1', 'lab2', 'lab3'))
        vals['F'] = '' if mi is None else sum(-z['net'] for z in en.zj if z['eff'] == T['发工资'] and z['mi'] == mi)
        for col_, e in vals.items():
            c.eq(f'工资汇总① {m}月 {col_}', gzh[f'{col_}{rr}'].value, e)
    r3 = RB.ROWS['gzh']['r3']
    rows3 = [g for g in en.gz if g['ok'] and g['mi'] == v.cur_i]
    for k, g in enumerate(rows3, 1):
        rr = r3 + k - 1
        r_ = g['row']
        Y = en.yg[g['e'] - 1]
        for col_, e in (('A', TR(Y['name'])), ('C', WAGE_TO[max(1, g['to_i']) - 1]), ('D', N(g['base'])), ('E', N(g['perf'])),
                        ('F', N(g['allow'])), ('G', N(r_.get('other'))), ('H', N(r_.get('deduct'))), ('I', g['gross']),
                        ('J', N(g['ssp'])), ('K', N(r_.get('tax'))), ('L', g['net']), ('M', N(g['ssc'])), ('N', g['cost'])):
            c.eq(f'工资汇总③ {k} {col_}', gzh[f'{col_}{rr}'].value, e)
    c.eq('工资汇总③ 完', gzh[f'A{r3 + len(rows3)}'].value, '')


def TM_gret(en, v, z):
    """how much of a 管理费 transfer-in has gone back (first in, first out within 保险公司＋车牌／编号; blank keys use the opening first)"""
    key = (z['pu'], z['kk'])
    rows = [x for x in en.zj if x['eff'] == T['保险管理费'] and (x['pu'], x['kk']) == key]
    before = sum(x['net'] for x in rows if x['net'] > 0 and x['j'] < z['j'])
    back = sum(-x['net'] for x in rows if x['net'] < 0 and x['du'] <= v.mend)
    m0 = en.dw[z['pu'] - 1]['m0'] if z['kk'] == '' and z['pu'] > 0 else 0
    return min(z['net'], max(0, back - before - m0)) if z['du'] <= v.mend else 0


# ===================================================================== run
def model_check(src, book, view=None):
    """a built book (the merged recalculated copy, data_only) against the model: entry columns, tips and every report (首页 as built)"""
    en = Entry(book)
    tp = tips(en)
    rp = Report(en, view or {})
    c = Cmp()
    cmp_entry(c, src, en, tp)
    cmp_report(c, src, en, rp, tp)
    print(f'model check: {c.n} compared, {len(c.bad)} wrong', flush=True)
    for b in c.bad[:40]:
        print('   ', b)
    return c


def run(recalc, work, clean=False, reuse=False, views=None):
    book = tdata118.make(clean=clean)
    en = Entry(book)
    tp = tips(en)
    total = Cmp()
    for vi, view in VIEWS.items():
        if views and vi not in views:
            continue
        path = os.path.join(work, f'v{vi}.xlsx')
        t0 = time.time()
        if not (reuse and os.path.exists(path)):
            info = build118.recalc_merged(path, recalc, lambda wb: fill118.fill(wb, book), lambda wb, view=view: set_view(wb, view))
            print(f'view {vi}: recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  flush=True)
            for k_, e in (info.get('error_summary') or {}).items():
                print('   ', k_, e.get('count'), e.get('locations', [])[:10])
        else:
            from entry118 import build_entry
            from report118 import build_report
            wb0 = build_entry()
            build_report(wb0, ext=False)
        wb = load_workbook(path, data_only=True)
        rp = Report(en, view)
        c = Cmp()
        if vi == min(VIEWS if not views else views):
            cmp_entry(c, wb, en, tp)
        cmp_report(c, wb, en, rp, tp)
        print(f'view {vi}: {c.n} compared, {len(c.bad)} wrong', flush=True)
        for b in c.bad[:40]:
            print('   ', b)
        total.n += c.n
        total.bad += c.bad
    print('TOTAL', total.n, 'compared,', len(total.bad), 'wrong')
    return total


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    views = None
    for a in sys.argv:
        if a.startswith('--views='):
            views = [int(x) for x in a.split('=')[1].split(',')]
    if '--pair' in sys.argv:
        mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
        if mp in args:
            args.remove(mp)
        book = demo118.make(small=False)
        info = build118.main(args[1], args[0], fill=lambda wb: fill118.fill(wb, book), merged_path=mp)
        model_check(info['src'], book)
    else:
        os.makedirs(args[1], exist_ok=True)
        run(args[0], args[1], clean='--clean' in sys.argv, reuse='--reuse' in sys.argv, views=views)
