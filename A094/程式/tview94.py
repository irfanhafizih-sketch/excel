"""A094 测试：从 tmodel94 的模型算出每一张表每一格应该是多少（{(表, 格): 值}），test94 跟 LibreOffice 算的比。
黄格的选法 sel：home=(年,月)、kc=(截止,年,月)、mxz=(编码,起,止)、xm=(起,止,客户,编码)、lr=年、ys/yf=(起,止)、dz=(供应商,起,止)、
yg=(显示,客户,今天)、fh=(起,止)、jz=截止、slip=(客户,起,止,单号)。"""
import datetime as dt
from math import ceil
from openpyxl.utils import get_column_letter as CL
from tmodel94 import *
from rbase94 import (HOME, KC, MXZ, XM, LR, YS, YF, DZ, YG, FH, JZ, XSM, JHM, YDM, DYL, HXL, N_XM, N_MXZ, N_DZ, N_FH, N_YG, N_HL)
from ledger94 import XSMc, JHMc, YDMc, LSc, HLc, L0, ST_NAMES, LS_COLS, HL_COLS
from report94 import KCc, KC0, MXc, MX0, XMc, XM0
from report94b import DZc, DZR0, YGc, YG0, FHc, FH0, JZ_P0, JZ_K0, JZ_G0, YG_SHOW
from entry94c import SEL as SLIP_SEL

Y0 = dt.datetime(1899, 12, 30)


def sv(x):
    """a selector value as typed: date → serial, else as is"""
    if isinstance(x, dt.datetime):
        return serial(x)
    return x


def eomonth(y, m):
    nxt = dt.datetime(y + (m == 12), m % 12 + 1, 1)
    return serial(nxt) - 1


def ymd(s):
    d = Y0 + dt.timedelta(days=s)
    return d.year, d.month, d.day


def put_row(out, sheet, row, cmap, vals):
    for k, v in vals.items():
        out[(sheet, f'{cmap[k]}{row}')] = v


# ===================================================================================== 录入本
def entry_cells(E):
    from layout94 import XS, JH, SK, FK, TZ, YD, SP, KH, GY, XSc, JHc, SKc, FKc, TZc, YDc, SPc, KHc, GYc
    out = {}
    for P_ in E['P'][:20]:
        pass
    for i, p in enumerate(E['P'][:len([x for x in E['P'] if x['src']]) + 2]):
        r = R0 + i
        put_row(out, SP, r, SPc, dict(seq=p['seq'], tip=p['tip'], key=p['key'], first=p['first'], ok=p['ok'], c0=p['c0'], v0=p['v0'],
                                       q0v=p['q0v'], v0v=p['v0v']))
    for tab, sheet, cmap in (('K', KH, KHc), ('G', GY, GYc)):
        n = len([x for x in E[tab] if x['src']]) + 2
        for i, x in enumerate(E[tab][:n]):
            put_row(out, sheet, R0 + i, cmap, dict(seq=x['seq'], tip=x['tip'], key=x['key'], first=x['first'], ok=x['ok']))
    n = len([x for x in E['X'] if x['src']]) + 2
    for i, x in enumerate(E['X'][:n]):
        vals = dict(addr=x['addr'], phone=x['phone'], unpaid=x['unpaid'], tip=x['tip'], du=x['du'], cu=x['cu'], ctt=x['ctt'],
                    nw=x['nw'], sq=x['sq'], bn=x['bn'], ci=x['ci'], tc=x['tc'], sg=x['sg'], pi=x['pi'], q=x['q'], a=x['a'],
                    rv=x['rv'], ok=x['ok'], err=x['err'])
        src = x['src']
        for k in ('no', 'name', 'spec', 'unit', 'price', 'amt', 'pcs'):
            if k not in src:
                vals[k] = x[k]
        put_row(out, XS, R0 + i, XSc, vals)
    n = len([x for x in E['J'] if x['src']]) + 2
    for i, x in enumerate(E['J'][:n]):
        vals = dict(unpaid=x['unpaid'], tip=x['tip'], du=x['du'], su=x['su'], ctt=x['ctt'], nw=x['nw'], sq=x['sq'], bn=x['bn'],
                    si=x['si'], tc=x['tc'], sg=x['sg'], pi=x['pi'], q=x['q'], a=x['a'], pd=x['pd'], tg=x['tg'], ok=x['ok'],
                    err=x['err'])
        for k in ('no', 'name', 'spec', 'unit', 'price', 'amt', 'pcs'):
            if k not in x['src']:
                vals[k] = x[k]
        put_row(out, JH, R0 + i, JHc, vals)
    for tab, sheet, cmap, pk, ik in (('SK', SK, SKc, 'cu', 'ci'), ('FK', FK, FKc, 'su', 'si')):
        n = len([x for x in E[tab] if x['src']]) + 2
        for i, x in enumerate(E[tab][:n]):
            put_row(out, sheet, R0 + i, cmap, {'tip': x['tip'], 'du': x['du'], pk: x['pu'], ik: x['idx'], 'ok': x['ok'], 'err': x['err']})
    n = len([x for x in E['T'] if x['src']]) + 2
    for i, x in enumerate(E['T'][:n]):
        put_row(out, TZ, R0 + i, TZc, dict(name=x['name'], spec=x['spec'], unit=x['unit'], tip=x['tip'], du=x['du'], tc=x['tc'],
                                            sg=x['sg'], pi=x['pi'], q=x['q'], av=x['av'], ok=x['ok'], err=x['err']))
    n = len([x for x in E['Y'] if x['src']]) + 2
    for i, x in enumerate(E['Y'][:n]):
        vals = dict(phone=x['phone'], tip=x['tip'], du=x['du'], cu=x['cu'], ctt=x['ctt'], nw=x['nw'], sq=x['sq'], bn=x['bn'],
                    ci=x['ci'], pi=x['pi'], gk=x['gk'], ok=x['ok'], dp=x['dp'], err=x['err'], od=x['od'], dd=x['dd'], vd=x['vd'])
        for k in ('no', 'name', 'spec', 'unit', 'price', 'amt', 'sup'):
            if k not in x['src']:
                vals[k] = x[k]
        put_row(out, YD, R0 + i, YDc, vals)
    return out


def slip_cells(E, sel):
    from layout94 import XD, XSc
    from entry94c import NAME_V
    cust, a, b, no = sel
    X = E['X']
    oks = [i for i, r in enumerate(X) if r['ok'] == 1]
    last = oks[-1] if oks else None
    no_ = tr(no)
    cu = tr(cust) if tr(cust) != '' else (X[last]['cu'] if last is not None else '')
    cust_last = max([r['du'] for r in X if r['ok'] == 1 and low(r['cu']) == low(cu)] or [0])
    if cust_last == 0:
        cust_last = 0
    st = int(sv(a)) if isinstance(a, dt.datetime) else cust_last
    en = int(sv(b)) if isinstance(b, dt.datetime) else (st if isinstance(a, dt.datetime) else cust_last)
    mf = []
    for r in X:
        if r['ok'] != 1:
            mf.append(0)
        elif no_ != '':
            mf.append(1 if low(r['bn']) == low(no_) else 0)
        else:
            mf.append(1 if (low(r['cu']) == low(cu) and st <= r['du'] <= en) else 0)
    out = {}
    mc = 0
    for i, r in enumerate(X[:len([x for x in X if x['src']]) + 2]):
        mc += mf[i]
        out[(XS, f'{XSc["mf"]}{R0 + i}')] = mf[i]
        out[(XS, f'{XSc["mc"]}{R0 + i}')] = mc
    lines = [i for i, f in enumerate(mf) if f]
    n = len(lines)
    pages = min(SLIP_P, max(1, ceil(n / SLIP_K)))
    first = lines[0] if lines else None
    tq = sum(X[i]['q'] for i in lines)
    ta = sum(X[i]['a'] for i in lines)
    trv = sum(X[i]['rv'] for i in lines)
    nslip = sum(1 for i in lines if X[i]['nw'] == 1) + (1 if first is not None and X[first]['nw'] == 0 else 0)
    numtxt = '' if first is None else X[first]['bn'] + (f' 等{nslip}张' if nslip > 1 else '')
    if n == 0:
        datetxt = ''
    elif no_ != '':
        datetxt = text_date(X[first]['du'])
    else:
        datetxt = text_date(st) if st == en else f'{text_date(st)} 至 {text_date(en)}'
    showc = (X[first]['cu'] if first is not None else '') if no_ != '' else cu
    way = ''
    for i in lines:
        w = disp(X[i]['src'].get('way'))
        if w:
            way = w
    if no_ != '':
        redn = sum(1 for r in X if r['err'] == 1 and low(r['bn']) == low(no_))
    else:
        redn = sum(1 for r in X if r['err'] == 1 and low(r['cu']) == low(cu) and st <= r['du'] <= en)
    S = E['S']
    title_ = tr(S.get('title')) or (tr(S.get('shop')) + '销售单')
    names = {'单_号': no_, '单_客户': cu, '单_起': st, '单_止': en, '单_行数': n, '单_页数': pages,
             '单_首行': (first + 1) if first is not None else 0, '单_合计数量': tq, '单_合计金额': ta, '单_已收': trv,
             '单_单数': nslip, '单_编号文字': numtxt, '单_日期文字': datetxt, '单_客户显示': showc,
             '单_地址': X[first]['addr'] if first is not None else '', '单_电话': X[first]['phone'] if first is not None else '',
             '单_结算': way, '单_红字': redn, '单_标题': title_, '单_大写': cn_upper(ta)}
    order = ['单_末行', '单_号', '单_客户', '单_客末', '单_起', '单_止', '单_行数', '单_页数', '单_首行', '单_合计数量', '单_合计金额', '单_已收',
             '单_大写', '单_单数', '单_编号文字', '单_日期文字', '单_客户显示', '单_地址', '单_电话', '单_结算', '单_红字', '单_标题']
    for k, v in names.items():
        out[(XD, f'{NAME_V}{2 + order.index(k)}')] = v
    out[(XD, f'{NAME_V}{2 + order.index("单_末行")}')] = (last + 1) if last is not None else 0
    out[(XD, f'{NAME_V}{2 + order.index("单_客末")}')] = cust_last
    for p in range(1, pages + 2):
        s = 1 + (p - 1) * SLIP_ROWS
        used = p <= pages
        lastp = p == pages
        out[(XD, f'A{s}')] = title_ if used else ''
        out[(XD, f'A{s + 1}')] = ('日期：' + datetxt) if used else ''
        out[(XD, f'E{s + 1}')] = ('单据编号：' + numtxt) if used else ''
        out[(XD, f'A{s + 2}')] = ('购货单位：' + showc) if used else ''
        out[(XD, f'C{s + 2}')] = ('地址：' + names['单_地址']) if used else ''
        out[(XD, f'G{s + 2}')] = ('电话：' + names['单_电话']) if used else ''
        pq = pa = 0
        for j in range(1, SLIP_K + 1):
            r = s + 3 + j
            k = (p - 1) * SLIP_K + j
            if k <= n:
                x = X[lines[k - 1]]
                src = x['src']
                note = (XS_TYPES[x['tc'] - 1] + ' ' if x['tc'] != 1 else '') + disp(src.get('note'))
                vals = dict(A=k, B=disp(x['name']), C=disp(x['spec']), D=disp(x['unit']), E='' if x['q'] == 0 else x['q'],
                            F=x['price'] if isnum(x['price']) else '', G=x['a'],
                            H=x['pcs'] * x['sg'] if isnum(x['pcs']) else '', I=note)
                pq += x['q']
                pa += x['a']
            else:
                vals = {c: '' for c in 'ABCDEFGHI'}
            for c, v in vals.items():
                out[(XD, f'{c}{r}')] = v
        r = s + 4 + SLIP_K
        if used:
            out[(XD, f'A{r}')] = '合计' if lastp else '小计'
            out[(XD, f'B{r}')] = ('合计数量：' + f'{tq:.2f}') if lastp else ('本页数量：' + f'{pq:.2f}')
            out[(XD, f'C{r}')] = ('合计金额：' + f'{ta:,.2f}') if lastp else ('本页金额：' + f'{pa:,.2f}')
            out[(XD, f'D{r}')] = ('应收金额：' + f'{ta:,.2f}') if lastp else '（接下页）'
            out[(XD, f'G{r}')] = ('金额大写：' + cn_upper(ta)) if lastp else ''
            out[(XD, f'I{s + 6 + SLIP_K}')] = f'{p}/{pages}'
            out[(XD, f'A{s + 5 + SLIP_K}')] = '结算方式：' + way
        else:
            for c in ('A', 'B', 'C', 'D', 'G'):
                out[(XD, f'{c}{r}')] = ''
    return out


# ===================================================================================== 报表本
class View:
    def __init__(self, E, sel):
        self.E, self.sel = E, sel
        S = E['S']
        self.last = E['last']
        self.opn = E['opn']
        base = self.last if self.last > 0 else (self.opn if self.opn > 0 else serial(dt.datetime(2026, 12, 1)))
        self.base = base
        y, m, _ = ymd(base)
        hy, hm = sel.get('home', (None, None))
        self.y = hy if hy else y
        self.m = min(12, max(1, hm)) if hm else m
        self.ms = serial(dt.datetime(self.y, self.m, 1))
        self.me = eomonth(self.y, self.m)
        self.ys = serial(dt.datetime(self.y, 1, 1))

    # ── shared sums
    def sales(self, a, b): return sum(r['a'] for r in self.E['X'] if r['ok'] == 1 and a <= r['du'] <= b)
    def cost(self, a, b): return sum(r['cost'] for r in self.E['X'] if r['ok'] == 1 and a <= r['du'] <= b)
    def gain(self, a, b): return sum(m['dv'] for m in self.E['mv'] if m['src'] == 3 and m['dv'] > 0 and a <= m['d'] <= b)
    def loss(self, a, b): return -sum(m['dv'] for m in self.E['mv'] if m['src'] == 3 and m['dv'] < 0 and a <= m['d'] <= b)

    def diff(self, a, b):
        return (sum(m['cx'] for m in self.E['mv'] if a <= m['d'] <= b) +
                sum(r['a'] for r in self.E['J'] if r['ok'] == 1 and r['pi'] == 0 and a <= r['du'] <= b))

    def purch(self, a, b): return sum(r['a'] for r in self.E['J'] if r['ok'] == 1 and a <= r['du'] <= b)

    def profit(self, a, b):
        return self.sales(a, b) - self.cost(a, b) + self.gain(a, b) - self.loss(a, b) - self.diff(a, b)

    def inv_at(self, x):
        return sum(p['v0v'] for p in self.E['P'] if p['ok'] == 1) + sum(m['dv'] for m in self.E['mv'] if 0 < m['d'] <= x)

    def ar(self, i, a, b, upto=False):
        """customer i (0 = 其他): (期初 before a, 销货, 已收, 定金, 收款) in [a, b]"""
        E = self.E
        open_ = 0 if i == 0 else E['K'][i - 1]['open']
        X = [r for r in E['X'] if r['ok'] == 1 and r['ci'] == i]
        R = [r for r in E['SK'] if r['ok'] == 1 and r['idx'] == i]
        Yd = [y for y in E['Y'] if y['ci'] == i]
        pre = open_ + sum(r['net'] for r in X if r['du'] < a) - sum(r['amt'] for r in R if r['du'] < a) - sum(y['dp'] for y in Yd if y['du'] < a)
        s = sum(r['a'] for r in X if a <= r['du'] <= b)
        rv = sum(r['rv'] for r in X if a <= r['du'] <= b)
        dp = sum(y['dp'] for y in Yd if a <= y['du'] <= b)
        sk = sum(r['amt'] for r in R if a <= r['du'] <= b)
        return pre, s, rv, dp, sk

    def ap(self, i, a, b):
        E = self.E
        open_ = 0 if i == 0 else E['G'][i - 1]['open']
        J = [r for r in E['J'] if r['ok'] == 1 and r['si'] == i]
        F = [r for r in E['FK'] if r['ok'] == 1 and r['idx'] == i]
        pre = open_ + sum(r['net'] for r in J if r['du'] < a) - sum(r['amt'] for r in F if r['du'] < a)
        return pre, sum(r['a'] for r in J if a <= r['du'] <= b), sum(r['pd'] for r in J if a <= r['du'] <= b), \
            sum(r['amt'] for r in F if a <= r['du'] <= b)


def report_cells(E, sel):
    V = View(E, sel)
    out = {}
    home(V, out)
    kc(V, out)
    mxz(V, out)
    xm(V, out)
    lr(V, out)
    party(V, out, 'ys')
    party(V, out, 'yf')
    dz(V, out)
    yg(V, out)
    fh(V, out)
    jz(V, out)
    ledgers(V, out)
    return out


def home(V, out):
    E = V.E
    per = [(V.ms, V.me), (V.ys, V.me), (1, V.me)]
    rows = ['sales', 'cost', 'gp', 'gain', 'loss', 'diff', 'profit', 'purch']
    for j, (a, b) in enumerate(per):
        vals = {'sales': V.sales(a, b), 'cost': V.cost(a, b), 'gain': V.gain(a, b), 'loss': V.loss(a, b), 'diff': V.diff(a, b),
                'profit': V.profit(a, b), 'purch': V.purch(a, b)}
        vals['gp'] = vals['sales'] - vals['cost']
        for i, k in enumerate(rows):
            out[(HOME, f'{"BCD"[j]}{8 + i}')] = vals[k]
    out[(HOME, 'B18')] = V.inv_at(V.me)
    out[(HOME, 'B19')] = (sum(k['open'] for k in E['K'] if k['ok'] == 1) + sum(r['net'] for r in E['X'] if r['ok'] == 1 and r['du'] <= V.me)
                          - sum(r['amt'] for r in E['SK'] if r['ok'] == 1 and r['du'] <= V.me) - sum(y['dp'] for y in E['Y'] if y['du'] <= V.me))
    out[(HOME, 'B20')] = (sum(g['open'] for g in E['G'] if g['ok'] == 1) + sum(r['net'] for r in E['J'] if r['ok'] == 1 and r['du'] <= V.me)
                          - sum(r['amt'] for r in E['FK'] if r['ok'] == 1 and r['du'] <= V.me))
    st = stn_all(V)
    for i, code_ in enumerate((2, 1, 3)):
        out[(HOME, f'G{7 + i}')] = sum(1 for s in st if s == code_)
    for i, code_ in enumerate((1, 2, 3, 4)):
        out[(HOME, f'G{13 + i}')] = sum(1 for y in E['Y'] if y['st'] == code_)
    today = V.sel.get('yg', (None, None, None))[2]
    out[(HOME, 'G17')] = sum(1 for y in E['Y'] if overdue(y, serial(today)))
    reds = [('X', 'err'), ('J', 'err'), ('SK', 'err'), ('FK', 'err'), ('T', 'err'), ('Y', 'err')]
    for i, (tab, _k) in enumerate(reds):
        out[(HOME, f'B{24 + i}')] = sum(r['err'] for r in E[tab])
    for i, tab in enumerate(('P', 'K', 'G')):
        out[(HOME, f'B{30 + i}')] = sum(1 for r in E[tab] if r['tip'] and not r['tip'].startswith('注意'))
    out[(HOME, 'C24')] = sum(1 for r in E['X'] if r['tip'].startswith('注意'))
    out[(HOME, 'C25')] = sum(1 for r in E['J'] if r['tip'].startswith('注意'))
    out[(HOME, 'C29')] = sum(1 for r in E['Y'] if r['tip'].startswith('注意'))
    out[(HOME, 'F4')] = (f'现在看：{V.y}年{V.m}月' + (f'（最后一笔 {text_date(V.last)}）' if V.last > 0 else '（还没有记帐）'))


def overdue(y, today):
    return 1 <= y['st'] <= 4 and y['dd'] > 0 and y['dd'] < today


def stn_all(V):
    out = []
    for i, p in enumerate(V.E['P'], 1):
        if p['ok'] != 1 or p['stop'] == '是':
            out.append(0)
            continue
        q = qv(V.E, V.E['mv'], i, 10 ** 9, 'qa')
        w = p['warn']
        out.append(3 if q < -EPS else (2 if q <= EPS else (1 if w >= 0 and q <= w else 0)))
    return out


def kc(V, out):
    E, mv = V.E, V.E['mv']
    cut, ky, km = V.sel.get('kc', (None, None, None))
    cut = sv(cut) if cut else (V.last if V.last > 0 else V.base)
    y = ky or V.y
    m = min(12, max(1, km)) if km else V.m
    ms, me = serial(dt.datetime(y, m, 1)), eomonth(y, m)
    c = KCc
    tot = {k: 0 for k in ('q0', 'cqi', 'cqo', 'adj', 'qc', 'vc', 'rev', 'prof', 'qs', 'vs', 'mqi', 'mvi', 'mqo', 'mvo', 'mrv', 'mpf',
                          'qe', 've')}
    for i, p in enumerate(E['P'], 1):
        x = KC0 + i - 1
        if p['ok'] != 1:
            if i <= len([q for q in E['P'] if q['src']]) + 1:
                put_row(out, KC, x, c, {k: '' for k in ('seq', 'code', 'qc', 'st')})
            continue
        g = lambda k, d: qv(E, mv, i, d, k)
        v = dict(seq=i, code=p['key'], name=p['name'], spec=p['spec'], unit=p['unit'], cat=p['cat'], q0=p['q0v'],
                 cqi=g('cqi', cut), cqo=g('cqo', cut), qc=g('qa', cut), vc=g('va', cut), rev=g('crv', cut),
                 prof=g('crv', cut) - g('cvo', cut), qs=g('qa', ms - 1), vs=g('va', ms - 1),
                 mqi=g('cqi', me) - g('cqi', ms - 1), mvi=g('cvi', me) - g('cvi', ms - 1), mqo=g('cqo', me) - g('cqo', ms - 1),
                 mvo=g('cvo', me) - g('cvo', ms - 1), mrv=g('crv', me) - g('crv', ms - 1), qe=g('qa', me), ve=g('va', me),
                 warn=p['warn'] if p['warn'] >= 0 else '')
        v['adj'] = v['qc'] - v['q0'] - v['cqi'] + v['cqo']
        v['avg'] = v['vc'] / v['qc'] if v['qc'] > EPS else ''
        v['mpf'] = v['mrv'] - v['mvo']
        q = v['qc']
        w = p['warn']
        v['st'] = ('停用' if p['stop'] == '是' else ('负库存' if q < -EPS else ('缺货' if q <= EPS else
                                                                           ('低于预警' if w >= 0 and q <= w else '正常'))))
        put_row(out, KC, x, c, v)
        for k in tot:
            tot[k] += v[k]
    for k, s in tot.items():
        out[(KC, f'{c[k]}{KC0 - 1}')] = s
    out[(KC, 'C4')] = V.purch(1, cut)
    out[(KC, 'F4')] = V.sales(1, cut)
    out[(KC, 'J4')] = tot['mvi']
    out[(KC, 'N4')] = tot['mrv']
    out[(KC, 'R4')] = tot['vc']
    out[(KC, 'V4')] = tot['prof']


def mxz(V, out):
    E, mv = V.E, V.E['mv']
    code_, a, b = V.sel.get('mxz', (None, None, None))
    if tr(code_) == '':
        p = mv[0]['p'] if mv else next((i for i, q in enumerate(E['P'], 1) if q['ok'] == 1), 0)
    else:
        p = first_pos([q['key'] for q in E['P']], tr(code_)) or -1
    st = sv(a) if a else 1
    en = sv(b) if b else D_MAX
    rows = [m for m in mv if m['p'] == p and st <= m['d'] <= en] if p > 0 else []
    n = len(rows)
    if p > 0:
        bq, bv = qv(E, mv, p, st - 1, 'qa'), qv(E, mv, p, st - 1, 'va')
        aq, av = qv(E, mv, p, en, 'qa'), qv(E, mv, p, en, 'va')
        din = qv(E, mv, p, en, 'cqi') - qv(E, mv, p, st - 1, 'cqi')
        dout = qv(E, mv, p, en, 'cqo') - qv(E, mv, p, st - 1, 'cqo')
        sale = qv(E, mv, p, en, 'crv') - qv(E, mv, p, st - 1, 'crv')
        gp = sale - (qv(E, mv, p, en, 'cvo') - qv(E, mv, p, st - 1, 'cvo'))
    else:
        bq = bv = aq = av = din = dout = sale = gp = 0
    for ref, v in (('D4', bq), ('F4', bv), ('H4', din), ('J4', dout), ('D5', aq), ('F5', av), ('H5', sale), ('J5', gp)):
        out[(MXZ, ref)] = v
    c = MXc
    for k in range(1, min(n, N_MXZ) + 2):
        x = MX0 + k - 1
        if k > min(n, N_MXZ):
            put_row(out, MXZ, x, c, {kk: '' for kk in ('seq', 'date', 'qa', 'tip')})
            continue
        m = rows[k - 1]
        if m['src'] == 1:
            r = E['J'][m['srow'] - 1]
            typ, no, party = JH_TYPES[r['tc'] - 1], r['bn'], r['su']
        elif m['src'] == 2:
            r = E['X'][m['srow'] - 1]
            typ, no, party = XS_TYPES[r['tc'] - 1], r['bn'], r['cu']
        else:
            r = E['T'][m['srow'] - 1]
            typ, no, party = TZ_TYPES[r['tc'] - 1], '', disp(r['src'].get('note'))
        tip = ('没有库存：成本按最近的平均价（没有就按参考进价）' if m['fb'] == 1 else
               ('负库存（先卖后进）' if m['qa'] < -EPS else ('那时没有库存：这笔进货差价算进利润' if m['cx'] != 0 else '')))
        v = dict(seq=k, date=m['d'], type=typ, no=no, party=party, qin=m['dq'] if m['dq'] > 0 else '',
                 qout=-m['dq'] if m['dq'] < 0 else '', price=abs(m['dv'] / m['dq']) if m['dq'] != 0 else '', amt=m['dv'],
                 qa=m['qa'], va=m['va'], avg=m['va'] / m['qa'] if m['qa'] > EPS else '',
                 rev=m['rv'] if m['src'] == 2 else '', gp=m['rv'] + m['dv'] if m['src'] == 2 else '', tip=tip)
        put_row(out, MXZ, x, c, v)


def xm(V, out):
    E = V.E
    a, b, cust, code_ = V.sel.get('xm', (None, None, None, None))
    st = sv(a) if a else V.ms
    en = sv(b) if b else (max(st, V.me) if a else V.me)
    cu = tr(cust)
    pidx = 0 if tr(code_) == '' else (first_pos([q['key'] for q in E['P']], tr(code_)) or -1)
    rows = [(r['du'] * KEY_S + i, i) for i, r in enumerate(E['X'], 1)
            if r['ok'] == 1 and st <= r['du'] <= en and (cu == '' or low(r['cu']) == low(cu)) and (pidx == 0 or r['pi'] == pidx)]
    rows.sort()
    n = len(rows)
    c = XMc
    tot = XM0 - 1
    sel_ = [E['X'][i - 1] for _k, i in rows]
    out[(XM, f'{c["qty"]}{tot}')] = sum(r['q'] for r in sel_)
    out[(XM, f'{c["amt"]}{tot}')] = sum(r['a'] for r in sel_)
    out[(XM, f'{c["rcv"]}{tot}')] = sum(r['rv'] for r in sel_)
    out[(XM, f'{c["cost"]}{tot}')] = sum(r['cost'] for r in sel_)
    out[(XM, f'{c["unpaid"]}{tot}')] = sum(r['a'] for r in sel_) - sum(r['rv'] for r in sel_)
    out[(XM, f'{c["prof"]}{tot}')] = sum(r['a'] for r in sel_) - sum(r['cost'] for r in sel_)
    by_slot = {(m['src'], m['srow']): m for m in E['mv']}
    for k in range(1, min(n, N_XM) + 2):
        x = XM0 + k - 1
        if k > min(n, N_XM):
            put_row(out, XM, x, c, {kk: '' for kk in ('seq', 'date', 'amt', 'cost')})
            continue
        i = rows[k - 1][1]
        r = E['X'][i - 1]
        src = r['src']
        m = by_slot.get((2, i))
        v = dict(seq=k, date=r['du'], no=r['bn'], cust=r['cu'], type=XS_TYPES[r['tc'] - 1], code=disp(src.get('code')),
                 name=disp(r['name']), spec=disp(r['spec']), unit=disp(r['unit']), qty='' if r['q'] == 0 else r['q'],
                 price=r['price'] if isnum(r['price']) else '', amt=r['a'], rcv=r['rv'], unpaid=r['a'] - r['rv'],
                 uc=m['uc'] if (m and r['q'] != 0) else '', cost=r['cost'], prof=r['a'] - r['cost'], note=disp(src.get('note')))
        put_row(out, XM, x, c, v)


def lr(V, out):
    y = V.sel.get('lr') or V.y
    for mth in range(1, 13):
        a, b = serial(dt.datetime(y, mth, 1)), eomonth(y, mth)
        lr_row(V, out, 5 + mth, a, b)
    lr_row(V, out, 19, 1, D_MAX)
    for cl in 'BCDFGHIJ':
        out[(LR, f'{cl}18')] = sum(out[(LR, f'{cl}{x}')] for x in range(6, 18))


def lr_row(V, out, x, a, b):
    s, c = V.sales(a, b), V.cost(a, b)
    g, l_, d_ = V.gain(a, b), V.loss(a, b), V.diff(a, b)
    vals = dict(B=s, C=c, D=s - c, E=(s - c) / s if s else '', F=g, G=l_, H=d_, I=s - c + g - l_ - d_, J=V.purch(a, b))
    for k, v in vals.items():
        out[(LR, f'{k}{x}')] = v


def party(V, out, kind):
    E = V.E
    ys = kind == 'ys'
    sheet = YS if ys else YF
    a, b = V.sel.get(kind, (None, None))
    st = sv(a) if a else max(1, V.opn)
    en = sv(b) if b else max(st, V.last)
    lst = E['K'] if ys else E['G']
    n = N_KH if ys else N_GY
    R6 = 7
    tots = [0] * (5 if ys else 4)
    for i in range(0, n + 1):
        x = R6 + i
        if i > 0 and lst[i - 1]['ok'] != 1:
            if i <= len([q for q in lst if q['src']]) + 1:
                out[(sheet, f'A{x}')] = ''
                out[(sheet, f'B{x}')] = ''
            continue
        vals = list(V.ar(i, st, en) if ys else V.ap(i, st, en))
        if i > 0:
            pp = lst[i - 1]
            if ys:
                act = pp['open'] != 0 or any(r['ci'] == i for r in E['X']) or any(r['idx'] == i for r in E['SK']) or any(
                    y['ci'] == i for y in E['Y'])
            else:
                act = pp['open'] != 0 or any(r['si'] == i for r in E['J']) or any(r['idx'] == i for r in E['FK'])
            if not act:
                vals = [0] * len(vals)
        endv = vals[0] + vals[1] - sum(vals[2:])
        cols = 'CDEFG' if ys else 'CDEF'
        for j, v in enumerate(vals):
            out[(sheet, f'{cols[j]}{x}')] = v
            tots[j] += v
        out[(sheet, f'{"H" if ys else "G"}{x}')] = endv
    for j, v in enumerate(tots):
        out[(sheet, f'{("CDEFG" if ys else "CDEF")[j]}6')] = v


def dz(V, out):
    E = V.E
    sup, a, b = V.sel.get('dz', (None, None, None))
    if tr(sup) != '':
        su = tr(sup)
    else:
        su = ''
        for i, g in enumerate(E['G'], 1):
            if g['ok'] == 1 and (g['open'] != 0 or any(r['si'] == i for r in E['J']) or any(r['idx'] == i for r in E['FK'])):
                su = g['key']
                break
    st = sv(a) if a else max(1, V.opn)
    en = sv(b) if b else max(st, V.last)
    gi = first_pos([g['key'] for g in E['G']], su) if su else 0
    open_ = E['G'][gi - 1]['open'] if gi and E['G'][gi - 1]['ok'] == 1 else 0
    J = [(i, r) for i, r in enumerate(E['J'], 1) if r['ok'] == 1 and low(r['su']) == low(su)]
    F = [(j, r) for j, r in enumerate(E['FK'], 1) if r['ok'] == 1 and low(r['pu']) == low(su)]
    pre = open_ + sum(r['net'] for _i, r in J if r['du'] < st) - sum(r['amt'] for _j, r in F if r['du'] < st)
    ins = sum(r['a'] for _i, r in J if st <= r['du'] <= en)
    pays = sum(r['pd'] for _i, r in J if st <= r['du'] <= en) + sum(r['amt'] for _j, r in F if st <= r['du'] <= en)
    endv = pre + ins - pays
    lines = sorted([(r['du'] * KEY_S + i, 'j', i) for i, r in J if st <= r['du'] <= en] +
                   [(r['du'] * KEY_S + 50000 + j, 'f', j) for j, r in F if st <= r['du'] <= en])
    n = min(len(lines), N_DZ)
    has = su != ''
    c = DZc
    bal = pre
    out[(DZ, 'A2')] = '供应商：' + su
    for k in range(1, n + 8):
        x = DZR0 + k - 1
        seg = 0 if not has else (1 if k <= n else (k - n + 1 if k - n <= 6 else 0))
        if seg == 1:
            _key, kind, idx = lines[k - 1]
            if kind == 'j':
                r = E['J'][idx - 1]
                src = r['src']
                bal += r['a'] - r['pd']
                v = dict(date=r['du'], no=r['bn'], memo=JH_TYPES[max(1, r['tc']) - 1], code=disp(src.get('code')), name=disp(r['name']),
                         spec=disp(r['spec']), unit=disp(r['unit']), qty='' if r['q'] == 0 else r['q'],
                         price=r['price'] if isnum(r['price']) else '', amt=r['a'], paid='' if r['pd'] == 0 else r['pd'], bal=bal,
                         note=disp(src.get('note')))
            else:
                r = E['FK'][idx - 1]
                src = r['src']
                bal -= r['amt']
                way = disp(src.get('way'))
                v = dict(date=r['du'], no=disp(src.get('ref')), memo='付款' + (f'（{way}）' if way else ''), code='', name='', spec='',
                         unit='', qty='', price='', amt='', paid=r['amt'], bal=bal, note=disp(src.get('note')))
        elif seg == 2:
            v = dict(date='本期合计', no='', amt=ins, paid=pays, bal='')
        elif seg == 3:
            v = dict(date='期末未付', amt='', paid='', bal=endv)
        elif seg == 4:
            v = dict(date='大写', no=cn_upper(endv))
        elif seg == 6:
            v = dict(date='', no='我方（盖章）：', amt='供应商确认：')
        elif seg == 7:
            v = dict(date='', no='日期：', amt='日期：')
        else:
            v = dict(date='', no='', amt='')
        put_row(out, DZ, x, c, v)


def yg(V, out):
    E = V.E
    show, cust, today = V.sel.get('yg', (None, None, None))
    code_ = 1 if tr(show) == '' else (YG_SHOW.index(tr(show)) + 1 if tr(show) in YG_SHOW else 1)
    cu = tr(cust)
    td = serial(today)
    lst = []
    for i, y in enumerate(E['Y'], 1):
        st = y['st']
        ov = overdue(y, td)
        if st > 0 and (code_ == 2 or (code_ == 1 and st <= 4) or code_ == st + 2 or (code_ == 9 and ov)) and (cu == '' or low(y['cu']) == low(cu)):
            lst.append(i)
    for j, (code2) in enumerate((1, 2, 3, 4, 5, 6)):
        out[(YG, f'{CL(2 + j * 3)}4')] = sum(1 for y in E['Y'] if y['st'] == code2)
    out[(YG, f'{CL(2 + 6 * 3)}4')] = sum(1 for y in E['Y'] if overdue(y, td))
    c = YGc
    for k in range(1, len(lst) + 2):
        x = YG0 + k - 1
        if k > len(lst):
            put_row(out, YG, x, c, {kk: '' for kk in ('seq', 'date', 'st')})
            continue
        y = E['Y'][lst[k - 1] - 1]
        src = y['src']
        dz_ = lambda v: v if v > 0 else ''
        v = dict(seq=k, date=y['du'], no=y['no'] if 'no' in src else y['no'], cust=y['cu'], phone=y['phone'], code=disp(src.get('code')),
                 name=y['name'], spec=y['spec'], qty=y['qty'], price=y['price'] if isnum(y['price']) else '',
                 amt=y['amt'] if isnum(y['amt']) else '', dep=y['dp'] if y['dp'] != 0 else '', sup=y['sup'], od=dz_(y['od']),
                 dd=dz_(y['dd']), arr=y['arr'], adt=dz_(y['adt']), dlv=y['dlv'], odt=dz_(y['odt']),
                 st=ST_NAMES[y['st'] - 1] + ('（逾期）' if overdue(y, td) else ''), note=disp(src.get('note')))
        put_row(out, YG, x, c, v)


def fh(V, out):
    E = V.E
    a, b = V.sel.get('fh', (None, None))
    st = sv(a) if a else 1
    en = sv(b) if b else D_MAX
    rows = sorted([(r['du'] * KEY_S + i, i) for i, r in enumerate(E['J'], 1) if r.get('mq', 0) > 0 and st <= r['du'] <= en])
    c = FHc
    for k in range(1, len(rows) + 2):
        x = FH0 + k - 1
        if k > len(rows):
            put_row(out, FH, x, c, {kk: '' for kk in ('seq', 'date', 'qty')})
            continue
        i = rows[k - 1][1]
        r = E['J'][i - 1]
        src = r['src']
        v = dict(seq=k, date=r['du'], no=r['bn'], code=disp(src.get('code')), name=disp(r['name']), spec=disp(r['spec']), qty=r['mq'],
                 price=r['price'] if isnum(r['price']) else '', amt=0 if r['q'] == 0 else rnd(r['a'] * r['mq'] / r['q']), sup=r['su'],
                 cust=E['Y'][r['g'] - 1]['cu'], note=disp(src.get('note')))
        put_row(out, FH, x, c, v)


def jz(V, out):
    E, mv = V.E, V.E['mv']
    cut = V.sel.get('jz')
    x_ = sv(cut) if cut else (V.last if V.last > 0 else V.base)
    for i, p in enumerate(E['P'], 1):
        x = JZ_P0 + i - 1
        if p['ok'] != 1:
            continue
        q, v = qv(E, mv, i, x_, 'qa'), qv(E, mv, i, x_, 'va')
        for cl, val in zip('ABCDEFG', [p['key'], p['name'], p['spec'], p['unit'], q, v / q if q > EPS else '', v]):
            out[(JZ, f'{cl}{x}')] = val
    for kind, r0, lst, n in (('ys', JZ_K0, E['K'], N_KH), ('yf', JZ_G0, E['G'], N_GY)):
        for i in range(0, n + 1):
            x = r0 + i - 1 if i > 0 else r0 + n
            if i > 0 and lst[i - 1]['ok'] != 1:
                continue
            if kind == 'ys':
                bal = sum(V.ar(i, x_ + 1, x_ + 1)[:1])
            else:
                bal = V.ap(i, x_ + 1, x_ + 1)[0]
            out[(JZ, f'B{x}')] = bal


def ledgers(V, out):
    """hidden sheets: the worked-out columns of the mirrors and the two sorted tables"""
    E = V.E
    for i, r in enumerate(E['X'][:len([x for x in E['X'] if x['src']]) + 1], 1):
        put_row(out, XSM, R0 + i - 1, XSMc, dict(net=r['net'], cost=r['cost'], g=r['g']))
    for i, r in enumerate(E['J'][:len([x for x in E['J'] if x['src']]) + 1], 1):
        put_row(out, JHM, R0 + i - 1, JHMc, dict(net=r['net'], g=r['g'], mq=r['mq']))
    for i, y in enumerate(E['Y'][:len([x for x in E['Y'] if x['src']]) + 1], 1):
        put_row(out, YDM, R0 + i - 1, YDMc, dict(gk=y['gk2'], first=y['first'], g=y['g'], gpi=y['gpi'], ak=y['ak'], maf=y['maf'],
                                                  mdf=y['mdf'], arr=y['arr'], dlv=y['dlv'], adt=y['adt'], odt=y['odt'], st=y['st']))
    for m in E['mv']:
        x = L0 + m['t'] - 1
        put_row(out, DYL, x, LSc, {k: m[k] for k in LS_COLS if k in m and k not in ('S', 'slot')})
        out[(DYL, f'{LSc["S"]}{x}')] = m['key']
    nxt = L0 + len(E['mv'])
    out[(DYL, f'{LSc["slot"]}{nxt}')] = 0
    for e in E['ev']:
        x = L0 + e['t'] - 1
        put_row(out, HXL, x, HLc, {k: e[k] for k in HL_COLS if k in e and k != 'S'})
        out[(HXL, f'{HLc["S"]}{x}')] = e['key']
