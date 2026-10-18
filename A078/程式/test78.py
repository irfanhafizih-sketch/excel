"""Synthetic test of the A078 books: fake data for all three companies (汽修 imports with a duplicate re-import, credit card,
loans, contracts and bills, intercompany), recalculated in LibreOffice, then the report numbers are compared with an
independent calculation in Python.   usage: test78.py <recalc.py> <outdir>"""
import datetime as dt
import os
import sys
import time
from collections import defaultdict

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci
from layout78 import *
from build78 import recalc_merged
import report78 as RP

D = dt.date
OPEN = D(2026, 1, 1)
MONTH = 3                                     # report month (2026-03)

# ------------------------------------------------------------------------------------------- the fake data
ACC_OPEN = {'汽修对公建行': 100000, '汽修现金-收银员': 5000, '物业银行': 50000, '租车建行对公': 80000, '昆华夏1205': -2000}
CARD = ('昆华夏1205', 5, 25, 50000)            # bill day, due day, limit
PARTY_EXTRA = [('张三租户', '租户', '物业', '现结', None, None), ('房东王', '房东', '物业', '月结', 10, None),
               ('租车客户甲', '租车客户', '租车', '现结', None, None), ('**公司', '客户', '汽修', None, None, None)]
PARTY_SET = {'市政': ('月结', 30), '月租车': ('ENT', '租车')}
PLATE_MAP = [('AL692', '市政')]
WH_SET = {'即进即出前台精品仓库': ('直接进成本', '装潢部')}
QA = [('汽修', '市政', 3000, None, D(2025, 12, 15)), ('汽修', '广州恒通汽车电器用品', None, 1200, None)]
QB = [('物业', '汽修', 10000)]
QO = [('汽修', '存货', 20000), ('汽修', '实收资本', 100000), ('租车', '实收资本', 50000), ('物业', '付出押金', 5000)]

H = XS_HEADERS


def xs_line(day, doc, owner, plate, group, labor, parts, total):
    row = [None] * 24
    row[0] = row[2] = day; row[3] = doc; row[4] = owner; row[5] = plate; row[12] = group
    row[11] = labor; row[18] = parts; row[23] = total
    return row


TOT = ['合计:', None, None, '共', None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, 0]
XS_ROWS = ([H] + [xs_line(D(2026, 1, 10), 'A1', '公务车', 'AL692', '机修1组', 100, 200, 300),
                  xs_line(D(2026, 1, 10), 'A1', '公务车', 'AL692', '机修1组', 50, 0, 50),
                  xs_line(D(2026, 1, 12), 'A2', '私家车', 'X1', '钣金1组', 100, 0, 120),
                  xs_line(D(2026, 2, 5), 'A3', '月租车', '粤U8124', '机修4组', 200, 300, 500)] + [TOT] +
           [H] + [xs_line(D(2026, 1, 12), 'A2', '私家车', 'X1', '钣金1组', 100, 0, 120),
                  xs_line(D(2026, 3, 3), 'A4', '公务车', 'AL692', '综合', 400, 600, 1000)] + [TOT])
# 入库明细表 layout: 单号1 日期3 供应商4 编码7 名称8 仓库12 数量13 含税20 运费22
def cg_line(doc, day, sup, item, wh, amt, freight=0):
    row = [None] * 22
    row[0] = doc; row[2] = day; row[3] = sup; row[7] = item; row[11] = wh; row[12] = 1; row[19] = amt; row[21] = freight
    return row


CG_TOT = [None, '合计:'] + [None] * 20
CG_ROWS = ([CG_HEADERS] + [cg_line('P1', D(2026, 1, 8), '广州恒通汽车电器用品', '喇叭', '配件仓库', 1000),
                           cg_line('P1', D(2026, 1, 8), '广州恒通汽车电器用品', '电磁阀', '配件仓库', 500),
                           cg_line('P2', D(2026, 2, 10), '广州欣盛（开思）', '香薰', '即进即出前台精品仓库', 300),
                           cg_line('P3', D(2026, 3, 1), '兰姐', '轮胎', '轮胎仓库', 800, 20)] + [CG_TOT])
# 维修领料统计表 layout: 领料日期2 车牌4 编码6 名称7 数量10 总成本15 销售19 部门22
def ll_line(day, plate, code, item, qty, cost, sales, dept):
    row = [None] * 23
    row[0] = '李'; row[1] = day; row[3] = plate; row[5] = code; row[6] = item; row[9] = qty; row[14] = cost; row[18] = sales; row[21] = dept
    return row


LL_TOT = [None, '合计:'] + [None] * 21
L4 = ll_line(D(2026, 3, 3), 'AL692', 'C4', '刹车片', 1, 400, 550, '综合')
LL_ROWS = ([LL_HEADERS] + [ll_line(D(2026, 1, 10), 'AL692', 'C1', '电池', 1, 150, 200, '机修1组'),
                           ll_line(D(2026, 2, 5), '粤U8124', 'C2', '机油', 2, 180, 300, '机修4组'),
                           ll_line(D(2026, 3, 3), 'AL692', 'C3', '旧电池回收', 1, 0, 50, '管理组'), L4] + [LL_TOT] +
           [LL_HEADERS, L4, LL_TOT])
BL_ROWS = [(D(2026, 1, 20), '补录入库', '兰姐', '轮胎', 1, 200, None, None),
           (D(2026, 2, 15), '补录直接领用', '创实力贴膜', '贴膜', 1, 150, '装潢部', None),
           (D(2026, 3, 31), '盘亏', None, '配件', None, 100, '机修部', '盘点'),
           (D(2026, 3, 31), '盘盈', None, '配件', None, 30, '综合', '盘点'),
           (D(2026, 2, 20), '补录直接领用', None, '砂纸', None, 60, '钣喷部', None)]
# journal: (date, account, inc, out, nature, co, cat, party, dept, proj, peer, interest, disc)
J = [(D(2026, 1, 15), '汽修对公建行', 2000, None, '收回应收', '汽修', None, '市政', None, None, None, None, None),
     (D(2026, 1, 15), '汽修现金-收银员', 100, None, '收回应收', '汽修', None, '散客', None, None, None, None, 20),
     (D(2026, 1, 20), '汽修对公建行', None, 2700, '支付应付', '汽修', None, '广州恒通汽车电器用品', None, None, None, None, None),
     (D(2026, 1, 25), '汽修对公建行', None, 8000, '费用支出', '汽修', '工资', None, '机修部', None, None, None, None),
     (D(2026, 1, 25), '汽修对公建行', None, 3000, '费用支出', '汽修', '工资', None, None, None, None, None, None),
     (D(2026, 1, 28), '老板A微信', None, 500, '费用支出', '汽修', '办公费', None, None, None, None, None, None),
     (D(2026, 2, 3), '物业银行', None, 1000, '费用支出', '物业', '电费支出', None, None, '1号', None, None, None),
     (D(2026, 2, 5), '汽修对公建行', None, 800, '费用支出', '物业', '物业维修费', None, None, '2号', None, None, None),
     (D(2026, 2, 10), '物业银行', 6000, None, '收回应收', '物业', None, '张三租户', None, None, None, None, None),
     (D(2026, 2, 12), '昆华夏1205', None, 3600, '费用支出', '租车', '车辆保险', '人保财险', None, '粤U8124', None, None, None),
     (D(2026, 2, 28), '租车建行对公', None, 2000, '信用卡还款', None, None, None, None, None, '昆华夏1205', None, None),
     (D(2026, 3, 1), '租车建行对公', 6000, None, '收回应收', '租车', None, '租车客户甲', None, None, None, None, None),
     (D(2026, 3, 5), '工商银行', None, 1825.31, '还贷款', '租车', None, None, None, 'LOAN1', None, None, None),
     (D(2026, 3, 10), '汽修对公建行', None, 10000, '账户互转', None, None, None, None, None, '物业银行', None, None),
     (D(2026, 3, 15), '汽修对公建行', 1000, None, '收回应收', '汽修', None, '市政', None, None, None, None, 50),
     (D(2026, 3, 20), '汽修对公建行', None, 290, '支付应付', '汽修', None, '广州欣盛（开思）', None, None, None, None, 10),
     (D(2026, 1, 5), '租车建行对公', 20000, None, '股东投资', '租车', None, '老板A', None, None, None, None, None),
     (D(2026, 3, 28), '物业银行', None, 3000, '利润分配', '物业', None, '老板B', None, None, None, None, None),
     (D(2026, 2, 1), '物业银行', None, 2000, '付押金', '物业', None, '房东王', None, None, None, None, None),
     (D(2026, 2, 1), '物业银行', 3000, None, '收押金', '物业', None, '张三租户', None, None, None, None, None),
     (D(2026, 3, 2), '租车建行对公', None, 50000, '资产购置', '租车', None, None, None, '粤A8461', None, None, None),
     (D(2026, 1, 31), '汽修对公建行', None, 2000, '费用支出', '汽修', '房租', None, '管理(公共)', None, None, None, None),
     (D(2026, 3, 31), '汽修对公建行', 500, None, '营业收入', '汽修', '汽修零星收入', None, '装潢部', None, None, None, None),
     (D(2026, 3, 18), '汽修现金-收银员', None, 120, '费用支出', '汽修', '直接耗材', None, '钣喷部', None, None, None, None),
     (D(2026, 3, 22), '老板A微信', 700, None, '收回应收', '汽修', None, '市政', None, None, None, None, None),
     (D(2026, 3, 26), '汽修对公建行', None, 500, '账户互转', None, None, None, None, None, '老板A微信', None, None)]
VEH = [('粤U8124', '比亚迪', '租车', D(2025, 6, 15), 96000, None, None, None),
       ('粤A8461', '帝豪', '租车', D(2026, 3, 1), 120000, None, None, None)]
LOANS = [('LOAN1', '租车', '金融机构（车贷）', '粤U8124', 60000, 0.06, 36, D(2025, 4, 5), '等额本息', None, '期初已有', None, 9),
         ('LOAN2', '租车', '金融机构（车贷）', '粤A8461', 70000, 0, 24, D(2026, 4, 1), '等额本息', None, '直付卖家', D(2026, 3, 1), 0)]
HTS = [('HT1', '物业', '出租', '1号', '张三租户', D(2026, 1, 1), D(2026, 12, 31), 3000),
       ('HT2', '租车', '出租', '粤U8124', '租车客户甲', D(2026, 3, 1), D(2026, 5, 31), 2000),
       ('HT3', '物业', '承租', '2号', '房东王', D(2025, 1, 1), D(2026, 4, 30), 1500)]
SFS = [(D(2026, 1, 1), 'HT1', None, {'water': 100, 'power': 200}), (D(2026, 2, 1), 'HT1', None, {'water': 120}),
       (D(2026, 3, 1), 'HT1', None, {'mgmt': 50}), (D(2026, 3, 1), 'HT2', None, {}),
       (D(2026, 1, 1), 'HT3', None, {'power': 300})]
NBS = [(D(2026, 2, 28), '公司间服务', '物业', '汽修', '租金收入', '房租', 2000, '管理(公共)'),
       (D(2026, 3, 31), '费用分摊', '汽修', '租车', '工资', None, 1000, None)]
YSS = [(D(2026, 2, 20), '汽修', '应收', '市政', '汽修零星收入', '机修部', 600), (D(2026, 3, 10), '物业', '应付', '房东王', '物业维修费', None, 400)]


def fill(wb):
    def put(ws, row, mapping):
        for c, v in mapping.items():
            if v is not None:
                ws[f'{c}{row}'] = v
    q = wb[QC]
    q[QC_DATE] = OPEN
    jc = wb[JC]
    for r in range(B0, ACC1 + 1):
        n = jc[f'F{r}'].value
        if n in ACC_OPEN:
            jc[f'I{r}'] = ACC_OPEN[n]
        if n == CARD[0]:
            jc[f'L{r}'], jc[f'M{r}'], jc[f'N{r}'] = CARD[1], CARD[2], CARD[3]
    for i, (p, c) in enumerate(PLATE_MAP):
        jc[f'AM{B0 + i}'], jc[f'AN{B0 + i}'] = p, c
    for r in range(B0, WH1 + 1):
        n = jc[f'AQ{r}'].value
        if n in WH_SET:
            jc[f'AR{r}'], jc[f'AS{r}'] = WH_SET[n]
    wl = wb[WL]
    last = R0
    for r in range(R0, WL1 + 1):
        n = wl[f'A{r}'].value
        if n is None:
            last = r
            break
        if n in PARTY_SET:
            a, b = PARTY_SET[n]
            if a == 'ENT':
                wl[f'H{r}'] = b
            else:
                wl[f'D{r}'], wl[f'E{r}'] = a, b
    for i, (n, t, co, st, days, ent) in enumerate(PARTY_EXTRA):
        put(wl, last + i, {'A': n, 'B': t, 'C': co, 'D': st, 'E': days, 'H': ent})
    for i, (co, p, ar, ap, d) in enumerate(QA):
        put(q, Q0 + i, {'A': co, 'B': p, 'C': ar, 'D': ap, 'E': d})
    for i, (a, b, x) in enumerate(QB):
        put(q, Q0 + i, {'I': a, 'J': b, 'K': x})
    for i, (co, it, x) in enumerate(QO):
        put(q, Q0 + i, {'O': co, 'P': it, 'Q': x})
    for sheet, rows in ((XS, XS_ROWS), (CG, CG_ROWS), (LL, LL_ROWS)):
        ws = wb[sheet]
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                if v is not None:
                    ws.cell(R0 + i, 1 + j, v)
    bl = wb[BL]
    for i, row in enumerate(BL_ROWS):
        put(bl, R0 + i, dict(zip('ABCDEFGH', row)))
    zj = wb[ZJ]
    for i, row in enumerate(J):
        d, acct, inc, out, nat, co, cat, party, dept, proj, peer, intr, disc = row
        put(zj, R0 + i, {'A': d, 'C': acct, 'D': inc, 'E': out, 'F': nat, 'G': co, 'H': cat, 'I': party, 'J': dept, 'K': proj,
                         'L': peer, 'O': intr, 'P': disc, 'M': f'测试{i + 1}'})
    cl = wb[CL]
    for i, row in enumerate(VEH):
        put(cl, R0 + i, dict(zip('ABCDEFGH', row)))
    dk = wb[DK]
    for i, row in enumerate(LOANS):
        put(dk, R0 + i, dict(zip('ABCDEFGHIJKLM', row)))
    ht = wb[HT]
    for i, row in enumerate(HTS):
        put(ht, R0 + i, dict(zip('ABCDEFGH', row)))
    sf = wb[SF]
    for i, (m, cid, rent, ch) in enumerate(SFS):
        put(sf, R0 + i, {'A': m, 'B': cid, 'C': rent})
        for k, v in ch.items():
            sf[f'{SFc[k]}{R0 + i}'] = v
    nb = wb[NB]
    for i, row in enumerate(NBS):
        put(nb, R0 + i, dict(zip('ABCDEFGH', row)))
    ys = wb[YS]
    for i, (d, co, kind, p, cat, dept, amt) in enumerate(YSS):
        put(ys, R0 + i, {'A': d, 'B': co, 'C': kind, 'D': p, 'F': cat, 'G': dept, 'I': amt})


# ------------------------------------------------------------------------------------------- independent expectations
def expected():
    from presets78 import ACCOUNTS, CATEGORIES
    owner = {a[0]: a[2] for a in ACCOUNTS}
    atype = {a[0]: a[1] for a in ACCOUNTS}
    cat_attr = {c[0]: c[1] for c in CATEGORIES}
    COS = ['汽修', '物业', '租车']
    pl = defaultdict(float)            # (co, cat, month) natural direction
    cash = defaultdict(float)          # account -> balance at Mar end
    ar = defaultdict(float); ap = defaultdict(float)     # (co, party)
    wl = defaultdict(float)            # (debtor, creditor) amounts
    other = defaultdict(float)         # (co, item)
    for a, v in ACC_OPEN.items():
        cash[a] += v
    for co, p, x, y, _d in QA:
        ar[(co, p)] += x or 0; ap[(co, p)] += y or 0
    for a, b, x in QB:
        wl[(a, b)] += x
    for co, it, x in QO:
        other[(co, it)] += x
    # imports (汽修)
    docs_seen = {}
    blk = 0
    for row in XS_ROWS:
        if row[0] == '合计:':
            blk += 1
            continue
        if not isinstance(row[2], D):
            continue
        doc = row[3]
        docs_seen.setdefault(doc, blk)
        if docs_seen[doc] != blk:
            continue
        m = row[2].month
        cust = '市政' if row[5] == 'AL692' else ('月租车' if row[4] == '月租车' else '散客')
        labor, parts, total = row[11], row[18], row[23]
        pl[('汽修', CAT_LABOR, m)] += labor; pl[('汽修', CAT_PARTS, m)] += parts; pl[('汽修', CAT_OTHER_REPAIR, m)] += total - labor - parts
        if cust == '月租车':
            wl[('租车', '汽修')] += total
            pl[('租车', '车辆维修保养', m)] += total
        else:
            ar[('汽修', cust)] += total
    inv = other[('汽修', '存货')]
    seen = {}
    blk = 0
    for row in CG_ROWS:
        if row[1] == '合计:':
            blk += 1
            continue
        if not isinstance(row[2], D):
            continue
        seen.setdefault(row[0], blk)
        if seen[row[0]] != blk:
            continue
        amt = row[19] + (row[21] or 0)
        ap[('汽修', row[3])] += amt
        if row[11] in WH_SET:
            pl[('汽修', CAT_MATERIAL, row[2].month)] += amt
        else:
            inv += amt
    seen = {}
    blk = 0
    for row in LL_ROWS:
        if row[1] == '合计:':
            blk += 1
            continue
        if not isinstance(row[1], D):
            continue
        key = (row[1], row[3], row[5], row[6], row[9], row[14])
        seen.setdefault(key, blk)
        if seen[key] != blk:
            continue
        pl[('汽修', CAT_MATERIAL, row[1].month)] += row[14]
        inv -= row[14]
    for d, kind, sup, item, qty, amt, dept, reason in BL_ROWS:
        m = d.month
        if kind == '补录入库':
            inv += amt; ap[('汽修', sup)] += amt
        elif kind == '补录直接领用':
            pl[('汽修', CAT_DIRECT, m)] += amt
            if sup:
                ap[('汽修', sup)] += amt
            else:
                inv -= amt
        elif kind == '盘盈':
            inv += amt; pl[('汽修', CAT_ADJ, m)] -= amt
        elif kind == '盘亏':
            inv -= amt; pl[('汽修', CAT_ADJ, m)] += amt
    # loans
    r1 = 0.06 / 12
    P = 60000
    pmt = P * r1 / (1 - (1 + r1) ** -36)
    bal = P
    for k in range(1, 10):
        it = bal * r1
        bal -= pmt - it
    rem0 = bal
    int10 = round(bal * r1, 2)
    loan_rem = {'LOAN1': rem0, 'LOAN2': 70000}
    # journal
    capital = defaultdict(float); dist = defaultdict(float)
    for d, acct, inc, out, nat, co, cat, party, dept, proj, peer, intr, disc in J:
        inc, out, disc = inc or 0, out or 0, disc or 0
        amt = inc + out
        m = d.month
        o = owner[acct]
        company = co or (o if o in COS else None)
        if peer:
            frm, to = (acct, peer) if out else (peer, acct)
            cash[frm] -= amt; cash[to] += amt
            of, ot = owner[frm], owner[to]
            if nat in ('股东投资', '利润分配'):
                pass
            elif of != ot:
                wl[(ot, of)] += amt
            continue
        cash[acct] += inc - out
        if o != company and company:
            if inc:
                wl[(o, company)] += amt
            else:
                wl[(company, o)] += amt
        if nat in ('营业收入', '其他收入', '费用支出'):
            sign = 1 if cat_attr[cat] in ('主营收入', '其他收入') else -1
            pl[(company, cat, m)] += (inc - out) * sign
        elif nat == '收回应收':
            ar[(company, party)] -= inc - out + disc
            pl[(company, CAT_SDISC, m)] -= disc
        elif nat == '支付应付':
            ap[(company, party)] -= out - inc + disc
            pl[(company, CAT_PDISC, m)] -= disc
        elif nat == '还贷款':
            it = int10
            pl[(company, CAT_INTEREST, m)] += it
            loan_rem[proj] -= out - it
        elif nat == '付押金':
            other[(company, '付出押金')] += out
        elif nat == '收押金':
            other[(company, '收取押金')] += inc
        elif nat == '股东投资':
            capital[company] += inc
        elif nat == '利润分配':
            dist[company] += out
        elif nat == '资产购置':
            other[(company, 'paid_' + proj)] += out
    # vehicles
    dep = {'粤U8124': 1900.0, '粤A8461': 2375.0}
    acc0 = 1900 * 6
    for m in (1, 2, 3):
        pl[('租车', CAT_DEP, m)] += 1900
    nbv = {'租车': 96000 - acc0 - 3 * 1900 + 120000}
    unpaid = 120000 - other[('租车', 'paid_粤A8461')] - 70000
    # contracts / bills
    hts = {h[0]: h for h in HTS}
    for mday, cid, rent, ch in SFS:
        h = hts[cid]
        co, dirn, obj, party, rent0 = h[1], h[2], h[3], h[4], h[7]
        rr = rent if rent is not None else rent0
        m = mday.month
        total = rr + sum(ch.values())
        if dirn == '出租':
            ar[(co, party)] += total
            pl[(co, '租车收入' if obj.startswith('粤') else '租金收入', m)] += rr
            for k, v in ch.items():
                pl[(co, dict((a, b) for a, b, _c in SF_CHARGES)[k], m)] += v
        else:
            ap[(co, party)] += total
            pl[(co, '承租租金', m)] += rr
            for k, v in ch.items():
                pl[(co, dict((a, c) for a, _b, c in SF_CHARGES)[k], m)] += v
    for d, kind, a, b, cat_a, cat_b, amt, dept in NBS:
        m = d.month
        if kind == '公司间服务':
            pl[(a, cat_a, m)] += amt
        else:
            pl[(a, cat_a, m)] -= amt
        pl[(b, cat_b or cat_a, m)] += amt
        wl[(b, a)] += amt
    for d, co, kind, p, cat, dept, amt in YSS:
        sign = 1 if cat_attr[cat] in ('主营收入', '其他收入') else -1
        if kind == '应收':
            ar[(co, p)] += amt; pl[(co, cat, d.month)] += amt * sign
        else:
            ap[(co, p)] += amt; pl[(co, cat, d.month)] -= amt * sign
    # profit per company
    def profit(co, months):
        t = 0
        for (c, cat, m), v in pl.items():
            if c == co and m in months:
                t += v if cat_attr[cat] in ('主营收入', '其他收入') else -v
        return t
    E = {}
    for co in COS:
        E[f'{co} 3月利润'] = profit(co, {3})
        E[f'{co} 本年利润'] = profit(co, {1, 2, 3})
        cash_co = sum(v for a, v in cash.items() if owner[a] == co and atype[a] != '信用卡')
        E[f'{co} 货币资金'] = cash_co
        ar_pos = sum(v for (c, p), v in ar.items() if c == co and v > 0)
        ar_neg = -sum(v for (c, p), v in ar.items() if c == co and v < 0)
        ap_pos = sum(v for (c, p), v in ap.items() if c == co and v > 0)
        ap_neg = -sum(v for (c, p), v in ap.items() if c == co and v < 0)
        E[f'{co} 应收账款'] = ar_pos; E[f'{co} 预收账款'] = ar_neg; E[f'{co} 应付账款'] = ap_pos
        E[f'{co} 预付账款'] = ap_neg + max(0, -unpaid if co == '租车' else 0)
        # 往来 net per counterparty
        cps = set()
        for (a, b) in wl:
            if a == co:
                cps.add(b)
            if b == co:
                cps.add(a)
        rec = pay = 0
        for x in cps:
            net = wl[(x, co)] - wl[(co, x)]     # x owes co
            if net > 0:
                rec += net
            else:
                pay -= net
        E[f'{co} 其他应收款（往来）'] = rec
        E[f'{co} 其他应付款（往来）'] = pay
        E[f'{co} 存货'] = inv if co == '汽修' else 0
        E[f'{co} 借款'] = sum(v for k, v in loan_rem.items() if LOANS[[l[0] for l in LOANS].index(k)][1] == co)
        E[f'{co} 实收资本'] = other[(co, '实收资本')] + capital[co]
        E[f'{co} 车辆'] = nbv.get(co, 0)
    E['汽修 存货'] = inv
    E['card_debt'] = -(ACC_OPEN['昆华夏1205'] - 3600 + 2000)
    E['loan1_remain'] = loan_rem['LOAN1']
    E['loan1_int'] = int10
    E['AR 市政 汽修'] = ar[('汽修', '市政')]
    E['AR 张三'] = ar[('物业', '张三租户')]
    E['AR 租车客户甲'] = ar[('租车', '租车客户甲')]
    E['AP 兰姐'] = ap[('汽修', '兰姐')]
    E['wl'] = wl
    E['pl'] = pl
    E['cash'] = cash
    E['unpaid'] = unpaid
    return E


# ------------------------------------------------------------------------------------------- checks
def main(recalc, outdir):
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, 'test78_merged.xlsx')
    t0 = time.time()
    info = recalc_merged(path, recalc, fill=fill, home={'B4': '汽修', 'D4': 2026, 'F4': MONTH})
    print('recalc', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary'),
          round(time.time() - t0), 's')
    wb = load_workbook(path, data_only=True)
    E = expected()
    res = []

    def chk(label, got, exp, tol=0.011):
        try:
            ok = abs(float(got or 0) - float(exp)) <= tol
        except (TypeError, ValueError):
            ok = got == exp
        res.append((ok, label, got, exp))

    bs = wb[RP.BS]
    pos = {}
    for r in range(1, bs.max_row + 1):
        v = bs.cell(r, 1).value
        if v:
            pos[v] = r
    slots = [bs.cell(4, 2 + j).value for j in range(RP.NSLOT)]
    print('slots', slots)
    for j, co in enumerate(slots):
        c = 2 + j
        g = lambda lab: bs.cell(pos[lab], c).value
        chk(f'{co} 资产负债表核对', g('核对：资产－负债－权益（应为 0）'), 0)
        chk(f'{co} 货币资金', g('货币资金（银行、现金、微信、支付宝）'), E[f'{co} 货币资金'])
        chk(f'{co} 应收账款', g('应收账款'), E[f'{co} 应收账款'])
        chk(f'{co} 预收账款', g('预收账款'), E[f'{co} 预收账款'])
        chk(f'{co} 应付账款', g('应付账款'), E[f'{co} 应付账款'])
        chk(f'{co} 预付账款', g('预付账款'), E[f'{co} 预付账款'])
        chk(f'{co} 其他应收款（往来）', g('其他应收款（往来）'), E[f'{co} 其他应收款（往来）'])
        chk(f'{co} 其他应付款（往来）', g('其他应付款（往来）'), E[f'{co} 其他应付款（往来）'])
        chk(f'{co} 存货', g('存货（汽修配件）'), E[f'{co} 存货'])
        chk(f'{co} 借款', g('借款（贷款台账）'), E[f'{co} 借款'])
        chk(f'{co} 实收资本', g('实收资本'), E[f'{co} 实收资本'])
        chk(f'{co} 车辆', g('车辆（账面净值）'), E[f'{co} 车辆'])
        chk(f'{co} 开账以来利润', g('开账以来利润'), E[f'{co} 本年利润'])
    hm = wb[RP.HOME]
    for j, co in enumerate(slots):
        chk(f'首页 {co} 本月利润', hm.cell(9, 2 + j).value, E[f'{co} 3月利润'])
        chk(f'首页 {co} 本年利润', hm.cell(10, 2 + j).value, E[f'{co} 本年利润'])
    # 利润表 (汽修 selected): every category row, months 1..3
    plws = wb[RP.PL]
    pl = E['pl']
    seen = set()
    for r in range(5, plws.max_row + 1):
        cat = plws.cell(r, 2).value
        if not cat or cat.endswith('合计') or cat in ('收入合计', '营业成本', '毛利', '净利润') or cat.startswith(('期间费用＋', '核对')):
            continue
        seen.add(cat)
        for m in (1, 2, 3):
            chk(f'利润表 汽修 {cat} {m}月', plws.cell(r, 2 + m).value, pl.get(('汽修', cat, m), 0))
    for (co, cat, m), v in pl.items():
        if co == '汽修' and abs(v) > 0.001 and cat not in seen:
            res.append((False, f'利润表 缺类别 {cat}', None, v))
    chk('利润表核对行', plws.cell(RP.ROWS.get('pl_check', 0) or 1, 15).value if RP.ROWS.get('pl_check') else 0, 0)
    # 应收汇总 (汽修)
    ars = wb[RP.ARS]
    arv = {ars.cell(r, 1).value: [ars.cell(r, c).value for c in range(1, 15)] for r in range(6, 406) if ars.cell(r, 1).value}
    chk('应收 市政 月末余额', arv.get('市政', [0] * 14)[7], E['AR 市政 汽修'])
    chk('应收 散客 月末余额', arv.get('散客', [0] * 14)[7], 0)
    chk('应收 市政 逾期', arv.get('市政', [0] * 14)[8], 200)
    chk('应收 市政 本月新增', arv.get('市政', [0] * 14)[4], 1000)
    chk('应收 市政 本月收款', arv.get('市政', [0] * 14)[5], 1700)
    chk('应收 市政 本月优惠', arv.get('市政', [0] * 14)[6], 50)
    aps = wb[RP.APS]
    apv = {aps.cell(r, 1).value: [aps.cell(r, c).value for c in range(1, 15)] for r in range(6, 406) if aps.cell(r, 1).value}
    chk('应付 兰姐 月末余额', apv.get('兰姐', [0] * 14)[7], E['AP 兰姐'])
    chk('应付 合计 = 资产负债表', aps['H5'].value, E['汽修 应付账款'] - E['汽修 预付账款'])
    # 信用卡
    xy = wb[RP.XYK]
    chk('信用卡欠款', xy['H6'].value, E['card_debt'])
    s0 = 18
    stm = {xy.cell(s0 + 3 + i, 1).value: [xy.cell(s0 + 3 + i, c).value for c in range(1, 10)] for i in range(12)}
    chk('信用卡 202603 账单', stm.get(202603, [0] * 9)[5], 3600)
    chk('信用卡 202603 未还', stm.get(202603, [0] * 9)[7], 3600)
    # 租车 loans / vehicles
    zc = wb[RP.ZC]
    k0 = RP.K0
    chk('LOAN1 剩余本金', zc[f'{RP.LOANc["remain"]}{k0}'].value, E['loan1_remain'])
    chk('LOAN1 本年利息', zc[f'{RP.LOANc["int_ytd"]}{k0}'].value, E['loan1_int'])
    chk('LOAN1 已还期数', zc[f'{RP.LOANc["k"]}{k0}'].value, 10)
    chk('粤U8124 本年折旧', zc[f'{RP.VEHc["dep_ytd"]}{RP.V0}'].value, 5700)
    chk('粤A8461 购车款未付', zc[f'{RP.VEHc["unpaid"]}{RP.V0 + 1}'].value, E['unpaid'])
    # 往来矩阵: 物业 owes 汽修
    wr = wb[RP.WLR]
    ents = [wr.cell(RP.M0, 2 + j).value for j in range(RP.N_ENT)]
    rows_ = {wr.cell(RP.M0 + 1 + i, 1).value: RP.M0 + 1 + i for i in range(RP.N_ENT)}
    wl = E['wl']
    for a in ('汽修', '物业', '租车', '老板A', '昆'):
        for b in ('汽修', '物业', '租车', '老板A', '昆'):
            if a != b and a in rows_ and b in ents:
                chk(f'往来 {a}欠{b}', wr.cell(rows_[a], 2 + ents.index(b)).value, round(wl[(a, b)] - wl[(b, a)], 2))
    # 汽修经营: department totals reconcile with company profit
    qx = wb[RP.QXJ]
    for per in ('m', 'ytd'):
        first, last, tr, pr = RP.ROWS['qxj_' + per]
        chk(f'汽修部门利润合计={per}', qx[f'M{tr}'].value, qx[f'M{pr}'].value)
    chk('汽修 期末库存', qx[f'F{RP.ROWS["qxj_inv"]}'].value, E['汽修 存货'])
    # entry book sheets: dedupe stats
    xs = wb[XS]
    counted = sum(1 for r in range(R0, R0 + 20) if xs[f'{XSc["counted"]}{r}'].value == 1)
    chk('销售导入 计入行数', counted, 5)
    ll = wb[LL]
    chk('领料导入 计入行数', sum(1 for r in range(R0, R0 + 20) if ll[f'{LLc["counted"]}{r}'].value == 1), 4)
    # tips on the journal: list them
    zj = wb[ZJ]
    tips = [(r, zj[f'{ZJc["tip"]}{r}'].value) for r in range(R0, R0 + len(J)) if zj[f'{ZJc["tip"]}{r}'].value]
    print('journal tips:', tips)
    wlws = wb[WL]
    star = [wlws[f'J{r}'].value for r in range(R0, WL1 + 1) if wlws[f'A{r}'].value == '**公司']
    res.append((bool(star) and str(star[0]).startswith('名称里不能有'), '往来单位名称有 * 要提示', star, '名称里不能有…'))
    bad = [x for x in res if not x[0]]
    for ok, lab, got, exp in res:
        if not ok:
            print('  DIFF', lab, 'got', got, 'expected', exp)
    print(f'{len(res) - len(bad)}/{len(res)} ok', round(time.time() - t0), 's')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
