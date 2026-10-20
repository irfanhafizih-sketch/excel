"""Synthetic test of A082: 开账 2025-10-01, books to 2026-03 (+ one April row that must not count), every key figure compared
with an independent Python model of the same rules (contracts → monthly 产值 / 我方收入 / 税点, depreciation, cash rows by
类别类型, AR / AP / other per party, balance sheet).  usage: test82.py <recalc.py> <输出资料夹> [--reuse] [--pair]"""
import datetime as dt
import math
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout82 import *
from presets82 import CATEGORIES, ACCOUNTS as PRE_ACC, EQUIPMENT as PRE_EQ
import report82
from report82 import ROWS, HOME, LR, BS, SR, CBH, SY, SBZ, YS, YF, DZ, ZY

D = dt.date
OPEN = D(2025, 10, 1)
SEL_Y, SEL_M = 2026, 3
FARD = D(2173, 10, 14)            # serial 99999


def put(ws, row, cols, values):
    for c, v in zip(cols, values):
        if v is not None:
            ws.cell(row, ci(c), v)


def xr(x, n=2):
    """Excel ROUND (half away from zero)"""
    q = Decimal(1).scaleb(-n)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP)) if x >= 0 else -xr(-x, n)


def roundup0(x):
    return math.ceil(x) if x >= 0 else -math.ceil(-x)


def mi(d):
    return d.year * 12 + d.month - 1


def eom(y, m):
    return D(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)


# ----------------------------------------------------------------------------- the made-up books
ACC_EXTRA = [('张三代付', '个人代付', '私帐', '张三先垫的钱')]
ACC_OPEN = {'对公账户': 500000, '现金': 20000, '张三代付': -3000}
PARTNER = ('华建公司', '合作方', 0.09, 0.75, 0.04, None, '合作方：基础税点 4%，多扣点数没填（默认 2 个点）')
PARTIES = [  # name, kind, 期初应收, 期初应付, 期初其他
    ('广丰建设', '客户', 20000, None, None), ('锦城建工', '客户', None, None, None), ('华建公司', '合作方', None, None, None),
    ('鑫达配件', '供应商', None, 2000, None), ('安检所', '供应商', None, None, None), ('永茂机械', '供应商', None, None, None),
    ('员工工资', '员工', None, None, None), ('李四', '个人', None, None, 5000)]
# 设备台账 rows 4-6 are the presets (T-001, L-001, T-002); T-002 gets a typed 开账前已提
EQ_EXTRA = [  # no, name, type, model, serial, buy, cost, salv, years, use, pre, manual, disp, disp_amt, note
    ('T-003', '塔式起重机', '塔吊', 'QTZ125', None, D(2026, 1, 15), 300000, 0.05, 5, D(2026, 2, 1), None, None, None, None, '开账后买的'),
    ('L-002', '施工升降机', '人货梯/智能人货梯', 'SC100', None, D(2020, 1, 10), 200000, 0.05, 5, D(2020, 2, 1), None, None, D(2026, 2, 20), 15000, '旧梯，2月卖掉'),
]
T002_PRE = 70000
CONTRACTS = [  # no, 主体, 客户, 项目, 设备, 起租, 停租, 月租, 进场, 出场, 附墙, 维保
    ('HT-001', None, '广丰建设', '广丰项目', 'T-001', D(2025, 8, 10), None, 30000, 8000, 8000, 5000, 1000),
    ('HT-002', '华建公司', '锦城建工', '锦城项目', 'L-001', D(2025, 11, 16), D(2026, 2, 10), 20000, 6000, 6000, 3000, None),
    ('HT-003', None, '锦城建工', '锦城二期', 'T-002', D(2026, 1, 20), None, 25000, 5000, 5000, 4000, 800),
    ('HT-004', None, '广丰建设', '广丰项目', 'L-002', D(2025, 9, 1), D(2026, 1, 31), 8000, 2000, 2000, None, None),
    ('HT-005', '华建公司', '锦城建工', '锦城三期', 'T-003', D(2026, 3, 5), None, 40000, 12000, None, 6000, None),
]
TZ_ROWS = [  # date, contract, item, amount, note
    (D(2025, 12, 10), 'HT-001', '维保', 500, '12月加维保'),
    (D(2026, 2, 15), 'HT-001', '租金', -5000, '停机扣租'),
    (D(2026, 3, 10), 'HT-002', '其他', 1500, '加节费'),
    (D(2026, 3, 12), 'HT-005', '租金', -2000, '停机扣租'),
    (D(2026, 1, 20), 'HT-999', '附墙', 1000, '合同编号打错'),
]
ZJ_ROWS = [  # date, acct, cat, party, eq, contract, memo, inc, out, peer, loan
    (D(2025, 10, 15), '对公账户', '收租金/收款', '广丰建设', None, 'HT-001', '收9月租金', 20000, None, None, None),
    (D(2025, 11, 5), '对公账户', '维修保养', None, 'T-001', None, '换钢丝绳', None, 2800, None, None),
    (D(2025, 12, 20), '对公账户', '收租金/收款', '华建公司', None, None, '华建付11月', 15000, None, None, None),
    (D(2025, 12, 28), '对公账户', '人工工资社保', None, None, None, '12月工资', None, 18000, None, None),
    (D(2025, 12, 31), '对公账户', '借入款', None, None, None, 'J01 到账', 200000, None, None, 'J01'),
    (D(2026, 1, 5), '对公账户', '收租金/收款', '广丰建设', None, None, '收12月租金', 50000, None, None, None),
    (D(2026, 1, 8), '现金', '燃油电力', None, 'T-001', None, '加油', None, 1200, None, None),
    (D(2026, 1, 10), '对公账户', '付供应商款', '鑫达配件', None, None, '付配件款', None, 4000, None, None),
    (D(2026, 1, 15), '对公账户', '购置设备', '永茂机械', 'T-003', None, '买T-003首付', None, 100000, None, None),
    (D(2026, 1, 18), '对公账户', '内部转账', None, None, None, '取现', None, 10000, '现金', None),
    (D(2026, 1, 25), '老板个人卡', '业务招待', None, None, None, '请客', None, 1500, None, None),
    (D(2026, 1, 31), '对公账户', '人工工资社保', None, None, None, '1月工资', None, 18000, None, None),
    (D(2026, 2, 3), '对公账户', '资金利息', None, None, None, 'J01 1月利息', None, 1000, None, 'J01'),
    (D(2026, 2, 5), '对公账户', '收租金/收款', '华建公司', None, None, '华建付款', 30000, None, None, None),
    (D(2026, 2, 10), '对公账户', '购置设备', '永茂机械', 'T-003', None, 'T-003二期', None, 150000, None, None),
    (D(2026, 2, 20), '现金', '收设备处置款', None, 'L-002', None, '卖L-002', 10000, None, None, None),
    (D(2026, 2, 25), '张三代付', '维修保养', None, 'L-001', None, '张三垫付维修', None, 600, None, None),
    (D(2026, 2, 28), '对公账户', '人工工资社保', None, None, None, '2月工资', None, 18000, None, None),
    (D(2026, 3, 1), '对公账户', '归还借款', None, None, None, '还J01', None, 50000, None, 'J01'),
    (D(2026, 3, 5), '对公账户', '股东投入', None, None, None, '股东投资', 100000, None, None, None),
    (D(2026, 3, 8), '微信', '其他收入', None, None, None, '卖废铁', 800, None, None, None),
    (D(2026, 3, 10), '对公账户', '其他往来', '锦城建工', None, None, '付押金', None, 10000, None, None),
    (D(2026, 3, 15), '对公账户', '分红/股东取款', None, None, None, '分红', None, 20000, None, None),
    (D(2026, 3, 18), '现金', None, None, None, None, '不知道', None, 300, None, None),
    (D(2026, 3, 20), '对公账户', '内部转账', None, None, None, '转错', None, 5000, '不存在账户', None),
    (D(2026, 3, 22), '对公账户', '收租金/收款', None, None, None, '不知道谁付的', 2000, None, None, None),
    (D(2026, 3, 25), '对公账户', '内部转账', None, None, None, '还张三', None, 3600, '张三代付', None),
    (D(2026, 3, 28), '对公账户', '检测费', None, None, 'HT-003', '年检', None, 1200, None, None),
    (D(2026, 3, 31), '对公账户', '办公费', None, None, None, '办公用品', None, 450, None, None),
    (D(2026, 4, 2), '对公账户', '收租金/收款', '广丰建设', None, None, '4月收款', 10000, None, None, None),
]
FY_ROWS = [  # date, cat, eq, contract, party, memo, amount
    (D(2025, 12, 31), '维修保养', 'T-001', None, '鑫达配件', '配件月结', 3500),
    (D(2026, 1, 31), '检测费', 'L-001', None, '安检所', '年检挂账', 1200),
    (D(2026, 2, 28), '维修保养', None, 'HT-003', '鑫达配件', '保养', 900),
    (D(2026, 3, 31), '人工工资社保', None, None, '员工工资', '3月工资计提', 18000),
    (D(2026, 3, 15), '收租金/收款', None, None, '鑫达配件', '类别选错', 700),
    (D(2026, 2, 10), '资金利息', None, None, '永茂机械', '分期利息', 300),
]
LOANS = [('J01', '农商银行', '短期借款', D(2025, 12, 31), D(2026, 12, 31), 200000, 0.05, None),
         ('J02', '建设银行', '长期借款', D(2024, 6, 1), D(2028, 6, 1), 300000, 0.045, 240000)]
QC_ROWS = [('实收资本', '股东', None, 1000000), ('应交税费', '增值税', None, 6000), ('预付账款', '保险', 3000, None)]


WRONG = {'不知道', '转错', '不知道谁付的', '合同编号打错', '类别选错'}      # deliberate mistakes (left out of the 示范 books)


def fill_entry(wb, clean=False):
    keep = lambda rows, i: [x for x in rows if not (clean and x[i] in WRONG)]
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = '测试租赁公司'
    jc[f'B{SET["open"]}'] = OPEN
    for i, (n, t, p, note) in enumerate(ACC_EXTRA):
        r = ACC0 + len(PRE_ACC) + i
        put(jc, r, 'DEFI', [n, t, p, note])
    for r in range(ACC0, ACC1 + 1):
        n = jc[f'D{r}'].value
        if n in ACC_OPEN:
            jc[f'G{r}'] = ACC_OPEN[n]
    put(jc, ENT0 + 1, 'NOPQRST', list(PARTNER))
    wl = wb[WL]
    for i, p in enumerate(PARTIES):
        put(wl, R0 + i, 'ABEFG', list(p))
    sb = wb[SB]
    sb[f'K{R0 + 2}'] = T002_PRE
    for i, e in enumerate(EQ_EXTRA):
        put(sb, R0 + len(PRE_EQ) + i, 'ABCDEFGHIJKLMNO', list(e))
    ht = wb[HT]
    for i, c in enumerate(CONTRACTS):
        put(ht, R0 + i, 'ABCDEFGHIJKL', list(c))
    tz = wb[TZ]
    for i, t in enumerate(keep(TZ_ROWS, 4)):
        put(tz, R0 + i, 'ABCDE', list(t))
    zj = wb[ZJ]
    for i, z in enumerate(keep(ZJ_ROWS, 6)):
        put(zj, R0 + i, 'ABCDEFGHIJK', list(z))
    fy = wb[FY]
    for i, f in enumerate(keep(FY_ROWS, 5)):
        put(fy, R0 + i, 'ABCDEFG', list(f))
    jk = wb[JK]
    for i, l in enumerate(LOANS):
        put(jk, R0 + i, 'ABCDEFGH', list(l))
    qc = wb[QC]
    for i, q in enumerate(QC_ROWS):
        put(qc, R0 + i, 'ABCD', list(q))


def fill_report(wb):
    wb[HOME]['B4'] = SEL_Y
    wb[HOME]['E4'] = SEL_M
    wb[SR]['B3'] = 1
    wb[SR]['D3'] = SEL_M
    wb[DZ]['B3'] = '华建公司'


VIEW2 = (2025, 12)          # the 开账 year: 年初 column = 开账时 balances, P&L only Oct-Dec


# ----------------------------------------------------------------------------- independent model
CAT_TYPE = {c[0]: c[1] for c in CATEGORIES}
ENT = {'本公司': (0.0, 1.0, 0.0), '华建公司': (0.09, 0.75, 0.06)}
ACC_TYPE = {a[0]: a[1] for a in list(PRE_ACC) + [(x[0], x[1], x[2], x[3]) for x in ACC_EXTRA]}
OPEN_I = mi(OPEN)


def equipment():
    rows = [tuple(e) for e in PRE_EQ]
    out = []
    for e in rows:
        out.append(dict(no=e[0], name=e[1], type=e[2], buy=e[5], cost=e[6], rate=e[7], years=e[8], use=e[9],
                        pre=T002_PRE if e[0] == 'T-002' else None, disp=None, disp_amt=0))
    for e in EQ_EXTRA:
        out.append(dict(no=e[0], name=e[1], type=e[2], buy=e[5], cost=e[6], rate=e[7], years=e[8], use=e[9], pre=e[10],
                        disp=e[12], disp_amt=e[13] or 0))
    for a in out:
        a['salv'] = xr(a['cost'] * a['rate'])
        a['Q'] = xr((a['cost'] - a['salv']) / (a['years'] * 12))
        cap = a['cost'] - a['salv']
        S = a['use'].year * 12 + a['use'].month
        acq = mi(a['buy'])
        if acq >= OPEN_I:
            T = 0
        elif a['pre'] is not None:
            T = min(cap, a['pre'])
        else:
            T = min(cap, min(OPEN_I - S, a['years'] * 12) * a['Q'] if 0 < S < OPEN_I else 0)
        U = max(S, OPEN_I)
        V = max(0, roundup0(round((cap - T) / a['Q'], 6) - 0.01))
        W = U + V - 1 if V else 0
        X = xr(cap - T - a['Q'] * V) if V else 0
        Z = mi(a['disp']) if a['disp'] else 99999
        Y = min(W, Z) if V else 0
        a.update(cap=cap, T=T, U=U, V=V, W=W, X=X, Z=Z, Y=Y, acq=acq)
        a['act'] = Z >= OPEN_I
        a['cum_disp'] = (T + a['Q'] * max(0, Y - U + 1) * (V > 0) + (X if V > 0 and W <= Z else 0)) if Z != 99999 else 0
    return out


def cumf(a, X):
    if not a['act']:
        return 0
    return a['T'] + a['Q'] * max(0, min(X, a['Y']) - a['U'] + 1) * (a['V'] > 0) + (a['X'] if a['V'] > 0 and a['W'] <= X and a['W'] <= a['Z'] else 0)


def dep(a, X):
    return cumf(a, X) - cumf(a, X - 1)


def held(a, X):
    return a['act'] and a['acq'] <= X < a['Z']


def con_month(c, y, m, upto=None):
    """days, rent, maint, fee, wall of contract c in month y-m (0 after the 首页 month)"""
    if (y, m) > (upto or (SEL_Y, SEL_M)):
        return 0, 0, 0, 0, 0
    no, ent, cust, proj, eq, st, en, R, fin, fout, wall, maint = c
    bom, e_ = D(y, m, 1), eom(y, m)
    dim = e_.day
    s = max(st, OPEN) if st else None
    e = en or FARD
    od = 0 if s is None else max(0, (min(e, e_) - max(s, bom)).days + 1)
    pr = lambda amt: 0 if od == 0 or not amt else (amt if od == dim else xr(amt / 30 * od))
    fee = (fin or 0) * (1 if st and st >= OPEN and bom <= st <= e_ else 0) + (fout or 0) * (1 if en and en >= OPEN and bom <= en <= e_ else 0)
    w = (wall or 0) * (1 if st and st >= OPEN and bom <= st <= e_ else 0)
    return od, pr(R), pr(maint), fee, w


def tkr(c):
    return ENT[c[1] or '本公司']


def payer(c):
    return c[1] if c[1] else c[2]


def net(c, rent, maint, fee, wall):
    t, k, r = tkr(c)
    return fee / (1 + t) + rent * k / (1 + t) + maint + wall - (rent + fee) * r


MONTHS_ALL = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]


def ym(d):
    return d.year * 100 + d.month


def tz_vals(t):
    date, no, item, amt, note = t
    c = next((x for x in CONTRACTS if x[0] == no), None)
    tt, k, r = tkr(c) if c else (0, 1, 0)
    rev = amt / (1 + tt) * k if item == '租金' else (amt / (1 + tt) if item == '进出场费' else amt)
    tax = amt * r if item in ('租金', '进出场费') else 0
    return dict(ym=ym(date), item=item, amt=amt, rev=rev, tax=tax, net=rev - tax, payer=payer(c) if c else '',
                eq=c[4] if c else '', notax=amt / (1 + tt) if item in ('租金', '进出场费') else 0)


def zj_vals(z):
    date, acct, cat, party, eq, con, memo, inc, out, peer, loan = z
    typ = ('待查' if not cat or cat not in CAT_TYPE else CAT_TYPE[cat]) if acct in ACC_TYPE else ''
    eq_u = eq or (next((x[4] for x in CONTRACTS if x[0] == con), '') if con else '')
    return dict(ym=ym(date), acct=acct, cat=cat, type=typ, party=party or '', net=(inc or 0) - (out or 0), inc=inc or 0, out=out or 0,
                peer=peer, peer_ok=peer in ACC_TYPE if peer else False, loan=loan, eq=eq_u)


def fy_vals(f):
    date, cat, eq, con, party, memo, amt = f
    eq_u = eq or (next((x[4] for x in CONTRACTS if x[0] == con), '') if con else '')
    return dict(ym=ym(date), cat=cat, type=CAT_TYPE.get(cat, '?'), party=party, amt=amt, eq=eq_u)


def model():
    E = equipment()
    TZv = [tz_vals(t) for t in TZ_ROWS]
    ZJv = [zj_vals(z) for z in ZJ_ROWS]
    FYv = [fy_vals(f) for f in FY_ROWS]
    M = {}
    sel = SEL_Y * 100 + SEL_M
    yfirst = SEL_Y * 100 + 1
    # ---- P&L by month of the selected year
    for m in range(1, SEL_M + 1):
        y_m = SEL_Y * 100 + m
        cm = [(c, con_month(c, SEL_Y, m)) for c in CONTRACTS]
        tzm = [t for t in TZv if t['ym'] == y_m]
        L = {}
        L['fee'] = sum(v[3] / (1 + tkr(c)[0]) for c, v in cm) + sum(t['rev'] for t in tzm if t['item'] == '进出场费')
        L['rent'] = sum(v[1] * tkr(c)[1] / (1 + tkr(c)[0]) for c, v in cm) + sum(t['rev'] for t in tzm if t['item'] == '租金')
        L['maint'] = sum(v[2] for c, v in cm) + sum(t['rev'] for t in tzm if t['item'] == '维保')
        L['wall'] = sum(v[4] for c, v in cm) + sum(t['rev'] for t in tzm if t['item'] == '附墙')
        L['oth'] = sum(t['rev'] for t in tzm if t['item'] not in ('租金', '进出场费', '维保', '附墙'))
        L['rev'] = L['fee'] + L['rent'] + L['maint'] + L['wall'] + L['oth']
        L['tax'] = sum((v[1] + v[3]) * tkr(c)[2] for c, v in cm) + sum(t['tax'] for t in tzm)
        L['net'] = L['rev'] - L['tax']
        X = SEL_Y * 12 + m - 1
        L['dep'] = sum(dep(a, X) for a in E) if m <= SEL_M else 0
        cost_cat = {}
        for z in ZJv:
            if z['ym'] == y_m and z['type'] in ('成本', '费用', '收入'):
                cost_cat[z['cat']] = cost_cat.get(z['cat'], 0) + (z['out'] - z['inc'])
        for f in FYv:
            if f['ym'] == y_m and f['type'] in ('成本', '费用'):
                cost_cat[f['cat']] = cost_cat.get(f['cat'], 0) + f['amt']
        L['cats'] = cost_cat
        L['cost'] = L['dep'] + sum(v for k, v in cost_cat.items() if CAT_TYPE[k] == '成本')
        L['gross'] = L['net'] - L['cost']
        L['exp'] = sum(v for k, v in cost_cat.items() if CAT_TYPE[k] == '费用')
        L['disp'] = sum(a['disp_amt'] - (a['cost'] - a['cum_disp']) for a in E if a['act'] and a['Z'] == X)
        L['fybad'] = -sum(f['amt'] for f in FYv if f['ym'] == y_m and f['type'] not in ('成本', '费用'))
        L['other'] = -sum(v for k, v in cost_cat.items() if CAT_TYPE[k] == '收入') + L['disp'] + L['fybad']
        L['profit'] = L['gross'] - L['exp'] + L['other']
        L['output'] = sum(v[1] + v[2] + v[3] + v[4] for c, v in cm) + sum(t['amt'] for t in tzm)
        L['days'] = sum(v[0] for c, v in cm)
        M[m] = L

    # ---- balances at the end of month index X (ym limit lim)
    def balances(X, lim):
        B = {}
        acc = {}
        for a in list(PRE_ACC) + ACC_EXTRA:
            n = a[0]
            b = ACC_OPEN.get(n, 0)
            for z in ZJv:
                if z['ym'] > lim:
                    continue
                if z['acct'] == n:
                    b += z['net']
                if z['type'] == '内部转账' and z['peer'] == n:
                    b -= z['net']
            acc[n] = b
        B['acc'] = acc
        B['cash'] = sum(v for k, v in acc.items() if ACC_TYPE[k] != '个人代付')
        B['df_pos'] = sum(max(0, v) for k, v in acc.items() if ACC_TYPE[k] == '个人代付')
        B['df_neg'] = sum(max(0, -v) for k, v in acc.items() if ACC_TYPE[k] == '个人代付')
        ar, ap, ot = {}, {}, {}
        for p in PARTIES:
            ar[p[0]] = p[2] or 0
            ap[p[0]] = p[3] or 0
            ot[p[0]] = p[4] or 0
        u_ar = u_ap = u_ot = 0

        def add(d, k, v):
            nonlocal u_ar
            if k in d:
                d[k] += v
                return 0
            return v
        for c in CONTRACTS:
            for (y, m) in MONTHS_ALL:
                if y * 100 + m > lim:
                    continue
                od, rent, maint, fee, wall = con_month(c, y, m)
                u_ar += add(ar, payer(c), net(c, rent, maint, fee, wall))
        for t in TZv:
            if t['ym'] <= lim:
                u_ar += add(ar, t['payer'], t['net'])
        for z in ZJv:
            if z['ym'] > lim:
                continue
            if z['type'] == '收款':
                u_ar += add(ar, z['party'], -z['net'])
            if z['type'] == '付款':
                u_ap += add(ap, z['party'], z['net'])
            if z['type'] == '往来':
                u_ot += add(ot, z['party'], -z['net'])
        for f in FYv:
            if f['ym'] <= lim:
                u_ap += add(ap, f['party'], f['amt'])
        B.update(ar=ar, ap=ap, ot=ot, u_ar=u_ar, u_ap=u_ap, u_ot=u_ot)
        B['ar_pos'] = sum(max(0, v) for v in ar.values())
        B['ar_neg'] = sum(max(0, -v) for v in ar.values())
        B['ap_pos'] = sum(max(0, v) for v in ap.values())
        B['ap_neg'] = sum(max(0, -v) for v in ap.values())
        B['ot_pos'] = sum(max(0, v) for v in ot.values())
        B['ot_neg'] = sum(max(0, -v) for v in ot.values())
        zs = lambda typ, cond=lambda z: True: sum(z['net'] for z in ZJv if z['ym'] <= lim and z['type'] == typ and cond(z))
        B['disp'] = sum(a['disp_amt'] for a in E if a['act'] and a['Z'] <= X) - zs('处置收款')
        B['clear'] = sum(a['cost'] for a in E if a['act'] and OPEN_I <= a['acq'] <= X) + zs('购置设备')
        B['dc'] = -zs('待查') - zs('内部转账', lambda z: not z['peer_ok']) + u_ar - u_ap + u_ot
        B['fa_cost'] = sum(a['cost'] for a in E if held(a, X))
        B['fa_dep'] = sum(cumf(a, X) for a in E if held(a, X))
        loans = {}
        for l in LOANS:
            loans[l[0]] = (l[2], (l[7] or 0) + sum(z['net'] for z in ZJv if z['ym'] <= lim and z['type'] in ('借入', '还款') and z['loan'] == l[0]))
        B['loan_s'] = sum(v for k, v in loans.values() if k != '长期借款')
        B['loan_l'] = sum(v for k, v in loans.values() if k == '长期借款')
        qc = {q[0]: (q[2] or 0) - (q[3] or 0) for q in QC_ROWS}
        B['cap'] = -qc['实收资本'] + zs('股东投入')
        B['pre'] = B['ap_neg'] + qc.get('预付账款', 0)
        B['or'] = B['ot_pos'] + B['df_pos'] + max(0, B['disp']) + max(0, B['dc']) + qc.get('其他应收款', 0)
        B['op'] = B['ot_neg'] + B['df_neg'] + max(0, -B['disp']) + max(0, -B['dc']) - qc.get('其他应付款', 0)
        B['tax'] = -qc.get('应交税费', 0)
        B['wage'] = -qc.get('应付职工薪酬', 0)
        B['fa_pre'] = max(0, -B['clear'])
        B['fa_ap'] = max(0, B['clear'])
        B['div'] = -zs('分红')
        B['assets'] = B['cash'] + B['ar_pos'] + B['pre'] + B['or'] + B['fa_cost'] - B['fa_dep'] + B['fa_pre']
        B['liab'] = B['loan_s'] + B['ap_pos'] + B['ar_neg'] + B['wage'] + B['tax'] + B['op'] + B['fa_ap'] + B['loan_l']
        return B
    BM = balances(SEL_Y * 12 + SEL_M - 1, sel)
    BA = balances(SEL_Y * 12 - 1, yfirst - 1)
    # opening RE (back-solved, same as 期初余额 表) and profit before the year
    open_assets = (sum(ACC_OPEN.values()) + sum(p[2] or 0 for p in PARTIES) - sum(p[3] or 0 for p in PARTIES) + sum(p[4] or 0 for p in PARTIES)
                   + sum(a['cost'] - a['T'] for a in E if a['acq'] < OPEN_I <= a['Z']) - sum(l[7] or 0 for l in LOANS)
                   + sum((q[2] or 0) - (q[3] or 0) for q in QC_ROWS))
    re_open = open_assets
    prev = 0
    for c in CONTRACTS:
        for (y, m) in MONTHS_ALL:
            if y < SEL_Y:
                od, rent, maint, fee, wall = con_month(c, y, m)
                prev += net(c, rent, maint, fee, wall)
    prev += sum(t['net'] for t in TZv if t['ym'] < yfirst)
    prev += sum(z['net'] for z in ZJv if z['ym'] < yfirst and z['type'] in ('成本', '费用', '收入'))
    prev -= sum(f['amt'] for f in FYv if f['ym'] < yfirst)
    prev -= sum(cumf(a, SEL_Y * 12 - 1) - a['T'] for a in E if a['act'])
    prev += sum(a['disp_amt'] - (a['cost'] - a['cum_disp']) for a in E if a['act'] and a['Z'] < SEL_Y * 12)
    ytd = sum(M[m]['profit'] for m in M)
    BM['re'] = re_open + prev + ytd - BM['div']
    BA['re'] = re_open + prev - BA['div']
    for B in (BM, BA):
        B['eq'] = B['cap'] + B['re']
    return dict(E=E, M=M, BM=BM, BA=BA, re_open=re_open, prev=prev, TZ=TZv, ZJ=ZJv, FY=FYv)


# ----------------------------------------------------------------------------- run + compare
def load_view(recalc, outdir, view, reuse):
    """recalculate the merged test books with 首页 set to view (年, 月); returns the values and the model for that view"""
    global SEL_Y, SEL_M
    from build82 import recalc_merged
    SEL_Y, SEL_M = view
    path = os.path.join(outdir, f'test82_{SEL_Y}_{SEL_M:02d}.xlsx')
    if reuse and os.path.exists(path):
        from entry82 import build_entry
        report82.build_report(build_entry(), ext=False)        # fills ROWS (cell positions)
    else:
        info = recalc_merged(path, recalc, fill_entry, fill_report)
        print(f'recalc {view}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    return load_workbook(path, data_only=True), model()


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    res = []
    wb, X = load_view(recalc, outdir, VIEW2, reuse)
    res += view2_checks(wb, X)
    wb, X = load_view(recalc, outdir, (2026, 3), reuse)

    chk = checker(res)
    print(f'---- view {SEL_Y}-{SEL_M}')
    v = lambda sh, ref: wb[sh][ref].value
    # ---------------- 利润表
    for key, mk in (('lr_fee', 'fee'), ('lr_rent', 'rent'), ('lr_maint', 'maint'), ('lr_wall', 'wall'), ('lr_oth', 'oth'), ('lr_rev', 'rev'),
                    ('lr_tax', 'tax'), ('lr_net', 'net'), ('lr_dep', 'dep'), ('lr_cost', 'cost'), ('lr_gross', 'gross'), ('lr_exp', 'exp'),
                    ('lr_disp', 'disp'), ('lr_fybad', 'fybad'), ('lr_other', 'other'), ('lr_profit', 'profit'), ('lr_output', 'output'),
                    ('lr_days', 'days')):
        chk(f'利润表 {key} 1～{SEL_M}月', tuple(v(LR, f'{CL(1 + m)}{ROWS[key]}') for m in range(1, SEL_M + 1)),
            tuple(X['M'][m][mk] for m in range(1, SEL_M + 1)))
        chk(f'利润表 {key} 本年累计', v(LR, f'N{ROWS[key]}'), sum(X['M'][m][mk] for m in range(1, SEL_M + 1)))
    chk('利润表 4月以后不显示', tuple(v(LR, f'{CL(1 + m)}{ROWS["lr_profit"]}') for m in range(SEL_M + 1, 13)), ('',) * (12 - SEL_M))
    lr = wb[LR]
    cat_rows = {lr.cell(r, 1).value: r for r in range(ROWS['lr_dep'], ROWS['lr_other'])}
    for cat in ('人工工资社保', '维修保养', '检测费', '燃油电力', '资金利息', '业务招待', '办公费'):
        chk(f'利润表 类别 {cat}', tuple(v(LR, f'{CL(1 + m)}{cat_rows[cat]}') for m in range(1, SEL_M + 1)),
            tuple(X['M'][m]['cats'].get(cat, 0) for m in range(1, SEL_M + 1)))
    chk('利润表 其他收入 卖废铁', v(LR, f'D{cat_rows["其他收入"]}'), 800)
    # ---------------- 资产负债表
    L, Rr, H = ROWS['bs_l'], ROWS['bs_r'], ROWS['bs_h']
    for key, mk in (('cash', 'cash'), ('ar', 'ar_pos'), ('pre', 'pre'), ('or', 'or'), ('fa_cost', 'fa_cost'), ('fa_dep', 'fa_dep'), ('fa_pre', 'fa_pre')):
        chk(f'资产负债表 期末 {key}', v(BS, f'C{L[key]}'), X['BM'][mk])
        chk(f'资产负债表 年初 {key}', v(BS, f'D{L[key]}'), X['BA'][mk])
    for key, mk in (('sl', 'loan_s'), ('ap', 'ap_pos'), ('adv', 'ar_neg'), ('wage', 'wage'), ('tax', 'tax'), ('op', 'op'), ('fa_ap', 'fa_ap'),
                    ('ll', 'loan_l'), ('liab', 'liab'), ('cap', 'cap'), ('re', 're'), ('eq', 'eq')):
        chk(f'资产负债表 期末 {key}', v(BS, f'G{Rr[key]}'), X['BM'][mk])
        chk(f'资产负债表 年初 {key}', v(BS, f'H{Rr[key]}'), X['BA'][mk])
    chk('资产负债表 资产总计 期末/年初', (v(BS, f'C{ROWS["bs_total"]}'), v(BS, f'D{ROWS["bs_total"]}')), (X['BM']['assets'], X['BA']['assets']))
    chk('资产负债表 模型自己平（期末/年初）', (round(X['BM']['assets'] - X['BM']['liab'] - X['BM']['eq'], 2), round(X['BA']['assets'] - X['BA']['liab'] - X['BA']['eq'], 2)), (0, 0))
    chk('资产负债表 核对 期末/年初', (v(BS, f'C{ROWS["bs_check"]}'), v(BS, f'D{ROWS["bs_check"]}')), (0, 0))
    chk('资产负债表 待查 期末/年初', (v(BS, f'K{H["dc"]}'), v(BS, f'L{H["dc"]}')), (X['BM']['dc'], X['BA']['dc']))
    chk('资产负债表 开账倒算/以前年度利润', (v(BS, f'K{H["re_open"]}'), v(BS, f'K{H["re_prev"]}')), (X['re_open'], X['prev']))
    chk('资产负债表 设备处置款/应付设备款', (v(BS, f'K{H["disp"]}'), v(BS, f'K{H["clear"]}')), (X['BM']['disp'], X['BM']['clear']))
    # ---------------- 资金月报
    zy = wb[ZY]
    accs = {zy[f'A{r}'].value: r for r in range(5, 25)}
    for n, b in X['BM']['acc'].items():
        chk(f'资金月报 {n} 月末/年初', (v(ZY, f'J{accs[n]}'), v(ZY, f'D{accs[n]}')), (b, X['BA']['acc'][n]))
    # ---------------- 往来
    ys = wb[YS]
    ysr = {ys[f'B{r}'].value: r for r in range(8, 30) if ys[f'B{r}'].value}
    for p, b in X['BM']['ar'].items():
        if abs(b) > 0.005 or abs(X['BA']['ar'][p]) > 0.005:
            chk(f'应收账款 {p} 年初/期末', (v(YS, f'D{ysr[p]}'), v(YS, f'G{ysr[p]}')), (X['BA']['ar'][p], b))
    chk('应收账款 不在表里（待查）期末', v(YS, 'G6'), X['BM']['u_ar'])
    chk('应收账款 列出的单位', tuple(sorted(ysr)), tuple(sorted(p for p in X['BM']['ar'] if abs(X['BM']['ar'][p]) > 0.005 or abs(X['BA']['ar'][p]) > 0.005
                                                            or p in ('广丰建设', '华建公司', '锦城建工'))))
    yf = wb[YF]
    yfr = {yf[f'B{r}'].value: r for r in range(8, 30) if yf[f'B{r}'].value}
    for p in ('鑫达配件', '安检所', '永茂机械', '员工工资'):
        chk(f'应付 {p} 年初/期末', (v(YF, f'D{yfr[p]}'), v(YF, f'G{yfr[p]}')), (X['BA']['ap'][p], X['BM']['ap'][p]))
    for p in ('李四', '锦城建工'):
        chk(f'其他往来 {p} 年初/期末', (v(YF, f'K{yfr[p]}'), v(YF, f'M{yfr[p]}')), (X['BA']['ot'][p], X['BM']['ot'][p]))
    # ---------------- 收入汇总
    sr = wb[SR]
    rows = []
    for r in range(5, 65):
        if sr[f'P{r}'].value not in (None, ''):
            rows.append((sr[f'P{r}'].value, sr[f'A{r}'].value, sr[f'B{r}'].value, sr[f'C{r}'].value, [sr.cell(r, 4 + j).value for j in range(11)]))
    chk('收入汇总 行（种类、序号、类型、主体）', [x[:4] for x in rows],
        [(1, '1', '塔吊', '本公司'), (1, '', '', '华建公司'), (2, '', '', '小计'), (1, '2', '人货梯/智能人货梯', '本公司'), (1, '', '', '华建公司'),
         (2, '', '', '小计'), (3, '', '其他', '设备类型不明（合同的设备编号没填或不在设备台账）'), (4, '合计', '', '本公司'), (4, '', '', '华建公司'),
         (5, '', '', '合同主体不在基础资料'), (6, '总计', '', '')])

    def sr_want(filter_):
        w = [0.0] * 11
        for c in CONTRACTS:
            if not filter_(c[4], c[1] or '本公司'):
                continue
            t, k, r = tkr(c)
            for m in range(1, 4):
                od, rent, maint, fee, wall = con_month(c, 2026, m)
                w[0] += fee; w[1] += rent; w[2] += (rent + fee) / (1 + t); w[3] += fee / (1 + t); w[4] += maint; w[5] += wall
                w[6] += rent * k / (1 + t); w[9] += (rent + fee) * r
        for tv, t in zip(X['TZ'], TZ_ROWS):
            c = next((x for x in CONTRACTS if x[0] == t[1]), None)
            if not filter_(c[4] if c else '', (c[1] or '本公司') if c else '') or not (202601 <= tv['ym'] <= 202603):
                continue
            it = tv['item']
            w[0] += tv['amt'] if it == '进出场费' else 0
            w[1] += tv['amt'] if it == '租金' else 0
            w[2] += tv['notax']
            w[3] += tv['rev'] if it == '进出场费' else 0
            w[4] += tv['rev'] if it == '维保' else 0
            w[5] += tv['rev'] if it == '附墙' else 0
            w[6] += tv['rev'] if it == '租金' else 0
            w[7] += tv['rev'] if it not in ('租金', '进出场费', '维保', '附墙') else 0
            w[9] += tv['tax']
        w[8] = sum(w[3:8])
        w[10] = w[8] - w[9]
        return tuple(w)
    typ = {e[0]: e[2] for e in list(PRE_EQ) + EQ_EXTRA}
    want_rows = [sr_want(lambda eq, en: typ.get(eq) == '塔吊' and en == '本公司'), sr_want(lambda eq, en: typ.get(eq) == '塔吊' and en == '华建公司'),
                 sr_want(lambda eq, en: typ.get(eq) == '塔吊'),
                 sr_want(lambda eq, en: typ.get(eq) == '人货梯/智能人货梯' and en == '本公司'),
                 sr_want(lambda eq, en: typ.get(eq) == '人货梯/智能人货梯' and en == '华建公司'), sr_want(lambda eq, en: typ.get(eq) == '人货梯/智能人货梯'),
                 sr_want(lambda eq, en: eq not in typ), sr_want(lambda eq, en: en == '本公司'), sr_want(lambda eq, en: en == '华建公司'),
                 sr_want(lambda eq, en: en == ''), sr_want(lambda eq, en: True)]
    for (kind, a, b, c_, vals), want in zip(rows, want_rows):
        chk(f'收入汇总 {b or a} {c_}', tuple(vals), want)
    chk('收入汇总 核对利润表', v(SR, f'N{ROWS["sr_check"]}'), 0)
    chk('收入汇总 总计＝利润表扣除税点后收入', want_rows[-1][10], sum(X['M'][m]['net'] for m in range(1, 4)))
    # ---------------- 设备收益、设备状态表
    E = {a['no']: a for a in X['E']}
    sy = wb[SY]
    syr = {sy[f'B{r}'].value: r for r in range(ROWS['sy_first'], ROWS['sy_first'] + 10) if sy[f'B{r}'].value}
    chk('设备收益 列出的设备', tuple(syr), ('T-001', 'L-001', 'T-002', 'T-003', 'L-002'))
    Xm, Xy = SEL_Y * 12 + SEL_M - 1, SEL_Y * 12 - 1
    for no, rr in syr.items():
        cons = [c for c in CONTRACTS if c[4] == no]
        days_m = sum(con_month(c, 2026, 3)[0] for c in cons)
        days_y = sum(con_month(c, 2026, m)[0] for c in cons for m in (1, 2, 3))
        rev_y = sum(net(c, *[con_month(c, 2026, m)[i] for i in (1, 2, 3, 4)]) for c in cons for m in (1, 2, 3))
        rev_y += sum(tv['net'] for tv in X['TZ'] if tv['eq'] == no and 202601 <= tv['ym'] <= 202603)
        cost_y = sum(z['out'] - z['inc'] for z in X['ZJ'] if z['eq'] == no and z['type'] == '成本' and 202601 <= z['ym'] <= 202603)
        cost_y += sum(f['amt'] for f in X['FY'] if f['eq'] == no and f['type'] == '成本' and 202601 <= f['ym'] <= 202603)
        dep_y = cumf(E[no], Xm) - cumf(E[no], Xy)
        chk(f'设备收益 {no} 本月天数/本年天数', (v(SY, f'G{rr}'), v(SY, f'N{rr}')), (days_m, days_y))
        chk(f'设备收益 {no} 本年收入/直接成本/折旧/毛利', tuple(v(SY, f'{c}{rr}') for c in 'QRST'), (rev_y, cost_y, dep_y, rev_y - cost_y - dep_y))
    chk('设备收益 合计＋其他＝利润表毛利（本年）', v(SY, 'T5') + v(SY, 'T6'), sum(X['M'][m]['gross'] for m in (1, 2, 3)))
    sz = wb[SBZ]
    szr = {sz[f'A{r}'].value: r for r in range(6, 16) if sz[f'A{r}'].value}
    st_want = {'T-001': ('使用中', '广丰项目'), 'L-001': ('闲置', ''), 'T-002': ('使用中', '锦城二期'), 'T-003': ('使用中', '锦城三期'),
               'L-002': ('已处置', '')}
    for no, (stt, proj) in st_want.items():
        chk(f'设备状态表 {no} 状态/项目', (v(SBZ, f'M{szr[no]}'), v(SBZ, f'N{szr[no]}')), (stt, proj))
        chk(f'设备状态表 {no} 本月折旧/累计/净值', tuple(v(SBZ, f'{c}{szr[no]}') for c in 'PRS'),
            (dep(E[no], Xm), cumf(E[no], Xm) if held(E[no], Xm) else 0, (E[no]['cost'] - cumf(E[no], Xm)) if held(E[no], Xm) else 0))
    chk('设备状态表 合计累计折旧＝资产负债表', v(SBZ, 'R5'), X['BM']['fa_dep'])
    chk('设备台账 T-002 开账已提/要提月数/末月差额', tuple(v(SB, f'{c}{R0 + 2}') for c in 'TVX'), (E['T-002']['T'], E['T-002']['V'], E['T-002']['X']))
    chk('设备台账 T-001 开账已提', v(SB, f'T{R0}'), E['T-001']['T'])
    chk('设备台账 L-002 处置时累计', v(SB, f'AA{R0 + 4}'), E['L-002']['cum_disp'])
    # ---------------- 对账单（华建公司 1～3月）
    hj = [c for c in CONTRACTS if payer(c) == '华建公司']
    open_ = X['BA']['ar']['华建公司']
    con_d = sum(net(c, *[con_month(c, 2026, m)[i] for i in (1, 2, 3, 4)]) for c in hj for m in (1, 2, 3))
    tz_d = sum(tv['net'] for tv in X['TZ'] if tv['payer'] == '华建公司' and 202601 <= tv['ym'] <= 202603)
    rec_d = sum(z['net'] for z in X['ZJ'] if z['type'] == '收款' and z['party'] == '华建公司' and 202601 <= z['ym'] <= 202603)
    chk('对账单 期初/合同应收/调整/收款/期末', tuple(v(DZ, f'{c}7') for c in 'BDFHJ'), (open_, con_d, tz_d, rec_d, open_ + con_d + tz_d - rec_d))
    chk('对账单 期末＝应收账款期末', v(DZ, 'J7'), X['BM']['ar']['华建公司'])
    chk('对账单 合同列表', (v(DZ, 'B12'), v(DZ, 'B13'), v(DZ, 'B14')), ('HT-002', 'HT-005', ''))
    t0, z0 = ROWS['dz_tz0'], ROWS['dz_zj0']
    chk('对账单 产值调整列表', tuple((v(DZ, f'C{t0 + i}'), v(DZ, f'D{t0 + i}'), v(DZ, f'O{t0 + i}')) for i in range(3)),
        (('HT-002', '其他', 1500), ('HT-005', '租金', -2000 / 1.09 * 0.75 + 120), ('', '', '')))
    chk('对账单 收款列表', tuple((v(DZ, f'C{z0 + i}'), v(DZ, f'O{z0 + i}')) for i in range(2)), (('对公账户', 30000), ('', '')))
    c0 = ROWS['dz_con0']
    hj2 = hj[0]
    chk('对账单 HT-002 天数/租金/进出场费/应收', tuple(v(DZ, f'{c}{c0}') for c in 'IJKO'),
        (sum(con_month(hj2, 2026, m)[0] for m in (1, 2, 3)), sum(con_month(hj2, 2026, m)[1] for m in (1, 2, 3)),
         sum(con_month(hj2, 2026, m)[3] for m in (1, 2, 3)), sum(net(hj2, *[con_month(hj2, 2026, m)[i] for i in (1, 2, 3, 4)]) for m in (1, 2, 3))))
    # ---------------- 成本汇总 by 设备类型 (1～3月)
    cb = wb[CBH]
    hdr = ROWS['cb_type_hdr']
    tcol = {cb.cell(hdr, c).value: CL(c) for c in range(2, 10)}
    cbr = {cb[f'A{r}'].value: r for r in range(hdr + 1, ROWS['cb_type_total'])}
    typ_of = {e[0]: e[2] for e in list(PRE_EQ) + EQ_EXTRA}
    for cat in ('维修保养', '检测费', '燃油电力'):
        for t in ('塔吊', '人货梯/智能人货梯'):
            want = sum(z['out'] - z['inc'] for z in X['ZJ'] if z['cat'] == cat and z['type'] == '成本' and typ_of.get(z['eq']) == t and 202601 <= z['ym'] <= 202603)
            want += sum(f['amt'] for f in X['FY'] if f['cat'] == cat and f['type'] == '成本' and typ_of.get(f['eq']) == t and 202601 <= f['ym'] <= 202603)
            chk(f'成本汇总 {cat} × {t}', v(CBH, f'{tcol[t]}{cbr[cat]}'), want)
    for t in ('塔吊', '人货梯/智能人货梯'):
        chk(f'成本汇总 设备折旧 × {t}', v(CBH, f'{tcol[t]}{cbr["设备折旧"]}'),
            sum(cumf(a, 2026 * 12 + 2) - cumf(a, 2026 * 12 - 1) for a in X['E'] if a['type'] == t))
    chk('成本汇总 人工工资社保 其他／未分设备', v(CBH, f'{tcol["其他／未分设备"]}{cbr["人工工资社保"]}'), 54000)
    chk('成本汇总 成本合计＝利润表', v(CBH, f'{tcol["合计（1～选月）"]}{ROWS["cb_type_total"]}'), sum(X['M'][m]['cost'] for m in (1, 2, 3)))
    # ---------------- 首页 checks
    hm = wb[HOME]
    hv = {hm[f'E{r}'].value: hm[f'F{r}'].value for r in range(17, 40) if hm[f'E{r}'].value}
    for lab, want in (('资产负债表核对（期末）应为 0', 0), ('资产负债表核对（年初）应为 0', 0), ('收入汇总核对（应为 0）', 0),
                      ('待查金额（期末，见资产负债表右边）', X['BM']['dc']), ('资金账户名称重复', 0), ('资金流水：要改的（红色问题提示）', 3),
                      ('费用登记：要改的（红色问题提示）', 1), ('产值调整：要改的（红色问题提示）', 1), ('租赁合同：要改的（红色问题提示）', 0),
                      ('设备台账：要改的（红色问题提示）', 0), ('往来单位：要改的（红色问题提示）', 0), ('基础资料（合同主体）：要改的（红色问题提示）', 0),
                      ('收支类别：要改的（红色问题提示）', 0), ('借款：要改的（红色问题提示）', 0), ('期初余额：要改的（红色问题提示）', 0)):
        chk(f'首页 {lab}', hv.get(lab), want)
    chk('首页 本年利润', v(HOME, 'C13'), sum(X['M'][m]['profit'] for m in (1, 2, 3)))
    chk('首页 设备 在册/使用中/闲置', (v(HOME, 'B17'), v(HOME, 'B18'), v(HOME, 'B19')), (4, 3, 1))
    chk('首页 录入本连上', v(HOME, 'A3'), '✔ 录入本已连上')
    # ---------------- 录入本的问题提示
    zj = wb[ZJ]
    tips = {zj[f'G{r}'].value: zj[f'P{r}'].value for r in range(R0, R0 + len(ZJ_ROWS))}
    chk('资金流水提示 没选类别', tips['不知道'], '缺类别（这笔先算待查）')
    chk('资金流水提示 对方账户不对', tips['转错'], '对方账户不在基础资料')
    chk('资金流水提示 收款没选单位', tips['不知道谁付的'], '收款、付款、往来要选往来单位')
    chk('资金流水提示 正常的行', (tips['还J01'], tips['年检'], tips['还张三']), ('', '', ''))
    chk('资金流水 设备(用)：合同带出设备', zj[f'Y{R0 + 27}'].value, 'T-002')
    chk('资金流水 本账户余额（张三代付）', zj[f'O{R0 + 16}'].value, -3600)
    fyw = wb[FY]
    chk('费用登记提示 类别选错', fyw[f'M{R0 + 4}'].value, '这里只登记成本、费用（收付款在资金流水记）')
    tzw = wb[TZ]
    chk('产值调整提示 合同编号不对', tzw[f'Q{R0 + 4}'].value, '合同编号不在租赁合同')
    chk('产值调整 合作方扣租 我方收入/税点', (tzw[f'N{R0 + 3}'].value, tzw[f'O{R0 + 3}'].value), (-2000 / 1.09 * 0.75, -120))
    htw = wb[HT]
    chk('租赁合同 应收对象', tuple(htw[f'P{R0 + i}'].value for i in range(5)), ('广丰建设', '华建公司', '锦城建工', '广丰建设', '华建公司'))
    jkw = wb[JK]
    chk('借款 J01/J02 当前余额', (jkw[f'L{R0}'].value, jkw[f'L{R0 + 1}'].value), (150000, 240000))
    qcw = wb[QC]
    chk('期初余额 开账未分配利润', qcw[f'I{QC_RE}'].value, X['re_open'])
    n_ok = sum(res)
    print(f'\n{n_ok}/{len(res)} ok')
    return n_ok == len(res)


def checker(res):
    def norm(x):
        if isinstance(x, (list, tuple)):
            return type(x)(norm(y) for y in x)
        return '' if x is None else x

    def close(got, want, tol):
        if isinstance(want, (int, float)) and not isinstance(want, bool):
            return isinstance(got, (int, float)) and abs(got - want) <= tol
        if isinstance(want, (list, tuple)):
            return isinstance(got, (list, tuple)) and len(got) == len(want) and all(close(g, w, tol) for g, w in zip(got, want))
        return got == want

    def chk(label, got, want, tol=0.011):
        got = norm(got)
        ok = close(got, want, tol)
        res.append(ok)
        print(('ok  ' if ok else 'FAIL'), label, got, '' if ok else f'(want {want})')
    return chk


def view2_checks(wb, X):
    """首页 = 2025-12 (the 开账 year): P&L Oct-Dec only, 年初 = 开账时"""
    res = []
    chk = checker(res)
    v = lambda sh, ref: wb[sh][ref].value
    print(f'---- view {SEL_Y}-{SEL_M}')
    for key, mk in (('lr_rev', 'rev'), ('lr_tax', 'tax'), ('lr_net', 'net'), ('lr_dep', 'dep'), ('lr_cost', 'cost'), ('lr_exp', 'exp'),
                    ('lr_profit', 'profit'), ('lr_output', 'output'), ('lr_days', 'days')):
        chk(f'[{SEL_Y}] 利润表 {key} 1～12月', tuple(v(LR, f'{CL(1 + m)}{ROWS[key]}') for m in range(1, 13)), tuple(X['M'][m][mk] for m in range(1, 13)))
    L, Rr, H = ROWS['bs_l'], ROWS['bs_r'], ROWS['bs_h']
    for key, mk in (('cash', 'cash'), ('ar', 'ar_pos'), ('pre', 'pre'), ('or', 'or'), ('fa_cost', 'fa_cost'), ('fa_dep', 'fa_dep'), ('fa_pre', 'fa_pre')):
        chk(f'[{SEL_Y}] 资产负债表 期末/年初 {key}', (v(BS, f'C{L[key]}'), v(BS, f'D{L[key]}')), (X['BM'][mk], X['BA'][mk]))
    for key, mk in (('sl', 'loan_s'), ('ap', 'ap_pos'), ('adv', 'ar_neg'), ('tax', 'tax'), ('op', 'op'), ('fa_ap', 'fa_ap'), ('ll', 'loan_l'),
                    ('liab', 'liab'), ('cap', 'cap'), ('re', 're'), ('eq', 'eq')):
        chk(f'[{SEL_Y}] 资产负债表 期末/年初 {key}', (v(BS, f'G{Rr[key]}'), v(BS, f'H{Rr[key]}')), (X['BM'][mk], X['BA'][mk]))
    chk(f'[{SEL_Y}] 资产负债表 年初＝开账（未分配利润＝倒算）', v(BS, f'H{Rr["re"]}'), X['re_open'])
    chk(f'[{SEL_Y}] 资产负债表 核对 期末/年初', (v(BS, f'C{ROWS["bs_check"]}'), v(BS, f'D{ROWS["bs_check"]}')), (0, 0))
    chk(f'[{SEL_Y}] 收入汇总 核对利润表', v(SR, f'N{ROWS["sr_check"]}'), 0)
    hj_open = X['BA']['ar']['华建公司']
    chk(f'[{SEL_Y}] 对账单 华建 期初/期末', (v(DZ, 'B7'), v(DZ, 'J7')), (hj_open, X['BM']['ar']['华建公司']))
    return res


if __name__ == '__main__':
    if '--pair' in sys.argv:       # the two linked books with the synthetic data (示范 with --clean, and for linkcheck82.py)
        import build82
        clean = '--clean' in sys.argv
        build82.main(sys.argv[2], sys.argv[1], fill=lambda wb: fill_entry(wb, clean), fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
