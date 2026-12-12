"""01 家具厂 示范版的资料（模拟的半年帐：开账 2026-08-01，8 月～次年 1 月）：接全屋定制、工装、家具订单的项目，常用的板材、五金、
油漆、耗材进仓库、每周领到在做的项目，定做的门板、玻璃、台面直接记到项目；工人工资按项目发，外协喷涂月底对账，交付的时候安装运输；
定金、进度款、尾款按项目收。车间房租、水电、没记到项目的工资、管理费用不算到项目。"""
import math
import random
import zlib
import datetime as dt_
from dfill import *

OPEN = d(2026, 8, 1)
END = d(2027, 1, 31)

ITEMS = [  # code, name, spec, unit, cat, q0 板材仓, q0 五金油漆仓, cost, sell, safe, pack
    ('BC-01', '生态板', '18mm 1220×2440', '张', '板材', 120, 0, 168, 198, 40, 10),
    ('BC-02', '多层板', '15mm 1220×2440', '张', '板材', 60, 0, 132, 158, 20, 10),
    ('BC-03', '背板', '9mm 1220×2440', '张', '板材', 80, 0, 66, 80, 30, 10),
    ('BC-04', '颗粒板', '18mm 1220×2440', '张', '板材', 40, 0, 98, 118, 20, 10),
    ('WJ-01', '阻尼铰链', '全盖', '个', '五金', 0, 600, 6.5, None, 200, 100),
    ('WJ-02', '三节滑轨', '45cm', '副', '五金', 0, 150, 18, None, 50, 50),
    ('WJ-03', '铝合金拉手', '128孔距', '个', '五金', 0, 300, 8, None, 100, 100),
    ('WJ-04', '自攻螺丝', '4×30', '盒', '五金', 0, 40, 25, None, 10, 10),
    ('YQ-01', '木器底漆', 'PU', 'kg', '油漆', 0, 80, 38, None, 30, 20),
    ('YQ-02', '木器面漆', 'PU亚光', 'kg', '油漆', 0, 60, 46, None, 30, 20),
    ('YQ-03', '稀释剂', '', 'kg', '油漆', 0, 50, 18, None, 20, 20),
    ('HC-01', '封边条', 'PVC 22mm', '卷', '耗材', 0, 30, 85, None, 10, 10),
    ('HC-02', '白乳胶', '', 'kg', '耗材', 0, 50, 12, None, 20, 20),
    ('HC-03', '砂纸', '240目', '张', '耗材', 0, 500, 1.2, None, 200, 500),
    ('HC-04', '玻璃胶', '', '支', '耗材', 0, 60, 9, None, 20, 24),
    ('DZ-01', '吸塑门板', '定制', '平方', '定制件', 0, 0, 260, None, None, None),
    ('DZ-02', '烤漆门板', '定制', '平方', '定制件', 0, 0, 420, None, None, None),
    ('DZ-03', '钢化玻璃', '定制', '平方', '定制件', 0, 0, 120, None, None, None),
    ('DZ-04', '石英石台面', '定制', '米', '定制件', 0, 0, 680, None, None, None),
]
SUPPLIER = {'BC': '兔宝宝板材经销部', 'WJ': '东泰五金', 'YQ': '华润漆专卖店', 'HC': '永兴耗材', 'DZ-01': '欧派门板厂', 'DZ-02': '欧派门板厂',
            'DZ-03': '明亮玻璃店', 'DZ-04': '恒石台面'}
SUP_INV = {'兔宝宝板材经销部': True, '华润漆专卖店': True, '欧派门板厂': True}

UNITS = [  # name, type, inv, ch, term, ar0, ap0, or0, op0, ni0, nr0, note
    ('零星客户', '客户', '否', '家具订单', None, None, None, None, None, None, None, '零星的客人'),
    ('翡翠湾业主陈先生', '客户', '否', '全屋定制', 7, None, None, None, None, None, None, '翡翠湾3栋1202'),
    ('锦绣花园业主刘女士', '客户', '否', '全屋定制', 7, None, None, None, None, None, None, '锦绣花园5-801'),
    ('滨江一号业主王先生', '客户', '否', '全屋定制', 7, None, None, None, None, None, None, '滨江一号2-1601'),
    ('云顶别墅业主赵先生', '客户', '否', '全屋定制', 7, None, None, None, None, None, None, '云顶别墅18栋'),
    ('锦绣花园业主孙女士', '客户', '否', '全屋定制', 7, None, None, None, None, None, None, '锦绣花园7-302'),
    ('君悦酒店', '客户', '是', '工装项目', 45, None, None, None, None, None, None, '酒店客房衣柜、行李柜'),
    ('博远科技有限公司', '客户', '是', '工装项目', 30, None, None, None, None, None, None, '办公家具'),
    ('实验小学', '客户', '是', '工装项目', 60, None, None, None, None, None, None, '教室储物柜'),
    ('城东装饰公司', '客户', '是', '全屋定制', 30, 18000, None, None, None, 18000, None, '装修公司的柜子转给我们做，月结'),
    ('味府餐饮', '客户', '是', '家具订单', 15, None, None, None, None, None, None, '餐厅桌椅、卡座'),
    ('同行木业', '客户', '否', '材料转卖', 0, None, None, None, None, None, None, '同行，偶尔调点板材'),
    ('兔宝宝板材经销部', '供应商', '是', None, 30, None, 32000, None, None, None, None, '生态板、多层板、背板、颗粒板'),
    ('东泰五金', '供应商', '否', None, 30, None, 4600, None, None, None, None, '铰链、滑轨、拉手、螺丝'),
    ('华润漆专卖店', '供应商', '是', None, 30, None, 6800, None, None, None, None, '底漆、面漆、稀释剂'),
    ('永兴耗材', '供应商', '否', None, 30, None, None, None, None, None, None, '封边条、胶、砂纸'),
    ('欧派门板厂', '供应商', '是', None, 30, None, None, None, None, None, None, '吸塑、烤漆门板（按项目定做）'),
    ('明亮玻璃店', '供应商', '否', None, 30, None, None, None, None, None, None, '柜门玻璃'),
    ('恒石台面', '供应商', '否', None, 30, None, None, None, None, None, None, '石英石台面'),
    ('精工喷涂厂', '供应商', '否', None, 30, None, None, None, None, None, None, '外发喷漆，月底对账'),
    ('供电所', '供应商', '否', None, 10, None, None, None, None, None, None, '车间电费'),
    ('工业园房东', '其他', '否', None, None, None, None, 20000, None, None, None, '厂房、仓库，按季付租金，押金两万'),
    ('张师傅', '员工', '否', None, None, None, None, None, None, None, None, '木工组长'),
    ('李师傅', '员工', '否', None, None, None, None, None, None, None, None, '油漆工'),
    ('赵敏', '员工', '否', None, None, None, None, None, None, None, None, '设计师'),
    ('农商银行', '其他', '否', None, None, None, None, None, None, None, None, '流动资金贷款'),
]

ACCOUNTS = [('对公户', 1, '银行公户', 268000), ('现金', 1, '现金', 6000), ('微信', 1, '微信', 4200), ('支付宝', 1, '支付宝', 3100),
            ('老板个人卡', 1, '个人卡', 0)]

# code, name, customer, sdate, amount, 增减项, work start, work end, delivered (None = still working), c0, r0, kind, mix
#   kind: 'q' 全屋定制 (吸塑门板、玻璃), 'k' 橱柜 (台面), 'g' 工装 (烤漆、外协喷涂), 'c' 家具订单 (实木、油漆多)
PROJECTS = [
    ('XM2606-01', '翡翠湾3栋1202全屋定制', '翡翠湾业主陈先生', d(2026, 6, 18), 86000, 3600, d(2026, 7, 10), d(2026, 8, 20), d(2026, 8, 22),
     28600, 25800, 'q'),
    ('XM2607-01', '君悦酒店客房衣柜（一期）', '君悦酒店', d(2026, 7, 5), 168000, 0, d(2026, 7, 20), d(2026, 9, 25), d(2026, 9, 28), 29800,
     50400, 'g'),
    ('XM2607-02', '味府餐饮餐桌椅', '味府餐饮', d(2026, 7, 22), 42000, -1500, d(2026, 8, 1), d(2026, 8, 27), d(2026, 8, 30), 3200, 12600, 'c'),
    ('XM2608-01', '锦绣花园5-801橱柜衣柜', '锦绣花园业主刘女士', d(2026, 8, 6), 58000, 2200, d(2026, 8, 15), d(2026, 9, 20), d(2026, 9, 23),
     None, None, 'k'),
    ('XM2608-02', '博远科技办公家具', '博远科技有限公司', d(2026, 8, 18), 126000, 4800, d(2026, 9, 1), d(2026, 10, 15), d(2026, 10, 18),
     None, None, 'g'),
    ('XM2609-01', '滨江一号2-1601全屋定制', '滨江一号业主王先生', d(2026, 9, 3), 112000, 0, d(2026, 9, 20), d(2026, 11, 5), d(2026, 11, 8),
     None, None, 'k'),
    ('XM2609-02', '御景园A户型柜子', '城东装饰公司', d(2026, 9, 15), 74000, -2000, d(2026, 10, 1), d(2026, 10, 30), d(2026, 11, 2), None,
     None, 'q'),
    ('XM2610-01', '实验小学教室储物柜', '实验小学', d(2026, 10, 8), 96000, 0, d(2026, 10, 20), d(2026, 11, 25), d(2026, 11, 28), None, None,
     'g'),
    ('XM2610-02', '君悦酒店客房衣柜（二期）', '君悦酒店', d(2026, 10, 20), 185000, 6500, d(2026, 11, 10), d(2027, 1, 10), d(2027, 1, 15), None,
     None, 'g'),
    ('XM2611-01', '云顶别墅全屋实木定制', '云顶别墅业主赵先生', d(2026, 11, 6), 238000, 0, d(2026, 11, 20), d(2027, 2, 28), None, None, None,
     'c'),
    ('XM2611-02', '御景园B户型柜子', '城东装饰公司', d(2026, 11, 20), 69000, 0, d(2026, 12, 1), d(2026, 12, 27), d(2026, 12, 30), None, None,
     'q'),
    ('XM2612-01', '味府餐饮二店桌椅卡座', '味府餐饮', d(2026, 12, 5), 56000, 2800, d(2026, 12, 10), d(2027, 1, 12), d(2027, 1, 16), None,
     None, 'c'),
    ('XM2612-02', '锦绣花园7-302衣柜', '锦绣花园业主孙女士', d(2026, 12, 18), 46000, 0, d(2027, 1, 5), d(2027, 2, 10), None, None, None, 'q'),
    ('XM2701-01', '博远科技会议室家具', '博远科技有限公司', d(2027, 1, 10), 52000, 0, d(2027, 1, 20), d(2027, 2, 20), None, None, None, 'g'),
]
SALES = {'q': '赵敏', 'k': '赵敏', 'g': '张总', 'c': '张总'}

# share of the contract by kind: stock materials (板材, 五金, 油漆, 耗材), custom parts, labour, 外协喷涂, 安装运输
MIX = {'q': dict(bc=0.19, wj=0.045, yq=0.012, hc=0.018, dz={'DZ-01': 0.09, 'DZ-03': 0.015}, lab=0.19, wx=0.0, az=0.015),
       'k': dict(bc=0.17, wj=0.040, yq=0.012, hc=0.018, dz={'DZ-01': 0.07, 'DZ-04': 0.05}, lab=0.19, wx=0.0, az=0.015),
       'g': dict(bc=0.20, wj=0.035, yq=0.025, hc=0.015, dz={'DZ-02': 0.07}, lab=0.18, wx=0.045, az=0.012),
       'c': dict(bc=0.21, wj=0.018, yq=0.050, hc=0.018, dz={}, lab=0.22, wx=0.035, az=0.012)}
USES = {'q': ('BC-01', 'BC-03', 'BC-04', 'WJ-01', 'WJ-02', 'WJ-03', 'HC-01', 'HC-02', 'HC-04', 'YQ-03'),
        'k': ('BC-01', 'BC-02', 'BC-03', 'WJ-01', 'WJ-02', 'WJ-03', 'WJ-04', 'HC-01', 'HC-04', 'YQ-03'),
        'g': ('BC-01', 'BC-02', 'BC-03', 'WJ-01', 'WJ-03', 'WJ-04', 'YQ-01', 'YQ-02', 'YQ-03', 'HC-01', 'HC-02'),
        'c': ('BC-02', 'BC-04', 'WJ-04', 'YQ-01', 'YQ-02', 'YQ-03', 'HC-02', 'HC-03')}
BC_SPLIT = {'BC-01': 0.55, 'BC-02': 0.15, 'BC-03': 0.20, 'BC-04': 0.10}
WJ_SPLIT = {'WJ-01': 0.40, 'WJ-02': 0.30, 'WJ-03': 0.25, 'WJ-04': 0.05}
YQ_SPLIT = {'YQ-01': 0.45, 'YQ-02': 0.45, 'YQ-03': 0.10}
HC_SPLIT = {'HC-01': 0.55, 'HC-02': 0.20, 'HC-03': 0.10, 'HC-04': 0.15}


def _prev(day):
    return d(day.year, day.month - 1, 1) if day.month > 1 else d(day.year - 1, 12, 1)


def _next_month(day, dd):
    return d(day.year + (day.month // 12), day.month % 12 + 1, dd)


def _mondays(a, b):
    out, x = [], a
    while x.weekday() != 0:
        x += dt_.timedelta(days=1)
    while x <= b:
        out.append(x)
        x += dt_.timedelta(days=7)
    return out or [a]


def data():
    rnd = random.Random(20261216)
    it = {x[0]: x for x in ITEMS}
    loc = lambda code: '板材仓' if code.startswith('BC') else '五金油漆仓'
    st = {x[0]: (x[5] or 0) + (x[6] or 0) for x in ITEMS}
    bal = {a[0]: a[3] for a in ACCOUNTS}
    xs, cg, kt, zj, fy, tz, fp, zc, qc = [], [], [], [], [], [], [], [], []
    month_buy = {}
    due = []                                       # (date, account, amount, category, unit, memo, extra)
    labour = {}                                    # (year, month) -> {project: wages}
    outs = {}                                      # (year, month) -> {project: 外协}
    delivered_rev = {}                             # (year, month) -> revenue delivered (业务提成)
    invoiced = {}                                  # (year, month) -> 开出 the month

    def cash(day, acc, amt, cat=None, unit=None, memo=None, bmon=None, peer=None, asset=None, no=None, proj=None):
        amt = round(amt, 2)
        if amt == 0:
            return
        row = dict(date=day, acc=acc, memo=memo, no=no)
        row['inc' if amt > 0 else 'exp'] = abs(amt)
        for k, v in (('cat', cat), ('unit', unit), ('bmon', bmon), ('peer', peer), ('asset', asset), ('proj', proj)):
            if v:
                row[k] = v
        zj.append(row)
        bal[acc] += amt
        if peer:
            bal[peer] -= amt

    # ---- the issue plan: every project's stock materials in two 领料单 (when the work starts and half way; only from 开账)
    plan = {}                                      # day -> [(project, code, qty)]
    for p in PROJECTS:
        code, name, cu, sd, amt, chg, ws, we, dd_, c0, r0, kind = p
        mx = MIX[kind]
        tot = amt + chg
        mid = ws + (we - ws) / 2
        for split, share in ((BC_SPLIT, mx['bc']), (WJ_SPLIT, mx['wj']), (YQ_SPLIT, mx['yq']), (HC_SPLIT, mx['hc'])):
            use = {c: s_ for c, s_ in split.items() if c in USES[kind]}
            if not use:
                continue
            k_ = sum(use.values())
            for c, s_ in use.items():
                dec = 1 if it[c][3] == 'kg' else 0
                q_all = tot * share * s_ / k_ / it[c][7]
                q1 = round(q_all * 0.6, dec)
                for w, q in ((ws, q1), (mid, round(q_all - q1, dec))):
                    if OPEN <= w <= END and q > 0:
                        plan.setdefault(w, []).append((code, c, q))

    def need(code, day, days):
        return sum(q for w, lst in plan.items() if day <= w < day + dt_.timedelta(days=days) for (_, c, q) in lst if c == code)

    def buy(day, code, qty, price, proj=None, no=None):
        sup = SUPPLIER.get(code, SUPPLIER.get(code[:2]))
        row = dict(date=day, unit=sup, item=code, qty=qty, price=price, no=no)
        if proj:
            row['proj'] = proj
        elif loc(code) != '板材仓':
            row['loc'] = loc(code)
        if not SUP_INV.get(sup):
            row['inv'] = '否'
        cg.append(row)
        if not proj:
            st[code] += qty
        a = xr(qty * price)
        month_buy[sup] = month_buy.get(sup, 0) + a
        return a

    # ---- the custom parts and the money of every project
    for p in PROJECTS:
        code, name, cu, sd, amt, chg, ws, we, dd_, c0, r0, kind = p
        mx = MIX[kind]
        tot = amt + chg
        mid = ws + (we - ws) / 2
        for c, s in mx['dz'].items():
            when = max(OPEN, ws + dt_.timedelta(days=10))
            if when > END:
                continue
            q = round(tot * s / it[c][7], 1)
            pr = round(it[c][7] * rnd.uniform(0.97, 1.03), 2)
            buy(when, c, q, pr, proj=code, no=f'DZ{when:%m%d}')
        # money in: 定金 30% at signing, 进度款 40% half way, 尾款 30% after delivery
        dep = round(tot * 0.3, -2) if (sd >= OPEN and cu != '城东装饰公司') else 0
        if sd < OPEN:
            dep_done = r0 or 0
        else:
            dep_done = dep
        u = next(x for x in UNITS if x[0] == cu)
        big = u[2] == '是' or tot >= 100000
        acc_in = '对公户' if big else rnd.choice(['微信', '支付宝', '对公户'])
        if dep:
            due.append((sd, acc_in, dep, '项目收款', cu, f'{name}定金', dict(proj=code)))
        prog = round(tot * 0.4, -2)
        if cu == '城东装饰公司':
            if dd_:
                due.append((dd_ + dt_.timedelta(days=30), '对公户', tot, '项目收款', cu, f'{name}货款（月结）', dict(proj=code)))
            continue
        if mid >= OPEN:
            due.append((max(mid, ws), acc_in, prog, '项目收款', cu, f'{name}进度款', dict(proj=code)))
        elif mid < OPEN:
            due.append((OPEN + dt_.timedelta(days=4), acc_in, prog, '项目收款', cu, f'{name}进度款', dict(proj=code)))
        if dd_:
            rest = round(tot - dep_done - prog, 2)
            term = u[4] or 0
            due.append((dd_ + dt_.timedelta(days=term + rnd.randint(0, 3)), acc_in, rest, '项目收款', cu, f'{name}尾款', dict(proj=code)))

    due.append((d(2026, 8, 14), '对公户', 18000, '项目收款', '城东装饰公司', '收上个项目的货款', {}))
    # ---- day by day
    day = OPEN
    while day <= END:
        y, m, dd = day.year, day.month, day.day
        wd = day.weekday()
        last = (day + dt_.timedelta(days=1)).month != m
        if wd == 0:
            # 进货: what the next two weeks need plus the safety stock
            for code, x in it.items():
                if code.startswith('DZ'):
                    continue
                want = need(code, day, 14) + (x[9] or 0)
                if st[code] < want:
                    pack = x[10] or 1
                    q = math.ceil((want - st[code] + (x[9] or 0) * 0.5) / pack) * pack
                    pr = round(x[7] * rnd.uniform(0.97, 1.03), 2)
                    buy(day, code, q, pr, no=f'CG{day:%m%d}')
        if True:
            # 领用 to the projects (the day the 领料单 says)
            for proj, code, q in plan.get(day, []):
                q = min(q, st[code])
                if q <= 0:
                    continue
                row = dict(date=day, type='领用', item=code, qty=q, proj=proj, memo='领到项目')
                if loc(code) != '板材仓':
                    row['lf'] = loc(code)
                else:
                    row['lf'] = '板材仓'
                kt.append(row)
                st[code] = round(st[code] - q, 3)
        # project labour and 外协 accrue by the days worked this month
        for p in PROJECTS:
            code, name, cu, sd, amt, chg, ws, we, dd_, c0, r0, kind = p
            if ws <= day <= we and wd < 6:
                days_ = sum(1 for k in range((we - ws).days + 1) if (ws + dt_.timedelta(days=k)).weekday() < 6)
                lab = MIX[kind]['lab'] * (amt + chg) / days_
                labour.setdefault((y, m), {})
                labour[(y, m)][code] = labour[(y, m)].get(code, 0) + lab
                if MIX[kind]['wx']:
                    outs.setdefault((y, m), {})
                    outs[(y, m)][code] = outs[(y, m)].get(code, 0) + MIX[kind]['wx'] * (amt + chg) / days_
        # 交付: 安装运输 that day, the invoice for the companies
        for p in PROJECTS:
            code, name, cu, sd, amt, chg, ws, we, dd_, c0, r0, kind = p
            if dd_ == day:
                tot = amt + chg
                cash(day, '现金' if tot < 60000 else '对公户', -round(tot * MIX[kind]['az'], -1), '安装运输', None, f'{name}送货安装',
                     proj=code)
                delivered_rev[(y, m)] = delivered_rev.get((y, m), 0) + tot
                u = next(x for x in UNITS if x[0] == cu)
                if u[2] == '是':
                    fp.append(dict(date=day, dir='开出', unit=cu, no=f'{zlib.crc32(code.encode()) % 90000000 + 10000000}', kind='数电专票',
                                   amt=round(tot / 1.13, 2), tax=round(tot - round(tot / 1.13, 2), 2), ref=code))
                    invoiced[(y, m)] = invoiced.get((y, m), 0) + tot
        # 材料转卖 now and then
        if day in (d(2026, 10, 12), d(2026, 12, 8)):
            c, q = ('BC-04', 20) if m == 10 else ('BC-02', 10)
            q = min(q, st[c] - it[c][9])
            if q > 0:
                xs.append(dict(date=day, ch='材料转卖', unit='同行木业', item=c, qty=q, price=it[c][8], no=f'XS{day:%m%d}'))
                st[c] -= q
                cash(day, '微信', q * it[c][8], '销售收款', '同行木业', '同行调板材')
        if last:
            # 外协喷涂 billed per project, paid on the 15th next month
            for code, a in sorted(outs.get((y, m), {}).items()):
                a = round(a, -1)
                fy.append(dict(date=day, unit='精工喷涂厂', cat='外协加工', amt=a, proj=code, no=f'WX{day:%y%m}', memo=f'{m}月外协喷涂'))
                due.append((_next_month(day, 15), '对公户', -a, '付欠的费用', '精工喷涂厂', f'付{m}月外协喷涂', {}))
            # 电费账单
            a = round(rnd.uniform(3200, 4600), 2)
            fy.append(dict(date=day, unit='供电所', cat='车间水电费', amt=a, no=f'DF{day:%y%m}', memo=f'{m}月车间电费'))
            due.append((_next_month(day, 8), '对公户', -a, '付欠的费用', '供电所', f'付{m}月电费', {}))
            # 车间公用的耗材（不算到项目）
            for c, q in (('HC-03', 40), ('HC-02', 3)):
                q = min(q, st[c])
                if q > 0:
                    kt.append(dict(date=day, type='领用', item=c, qty=q, lf='五金油漆仓', memo='车间公用'))
                    st[c] -= q
            # suppliers: the month's invoice, paid on the 10th next month
            for sup, tot in sorted(month_buy.items()):
                tot = round(tot, 2)
                if SUP_INV.get(sup):
                    fp.append(dict(date=day, dir='收到', unit=sup, no=f'{zlib.crc32(sup.encode()) % 9000 + 1000}{m:02d}{dd:02d}',
                                   kind='数电专票', amt=round(tot / 1.13, 2), tax=round(tot - round(tot / 1.13, 2), 2)))
                due.append((_next_month(day, 10), '对公户', -tot, '材料款', sup, f'付{sup}{m}月货款', {}))
            month_buy.clear()
        if last:
            tot_lab = 0
            for code, a in sorted(labour.get((y, m), {}).items()):
                a = round(a, -1)
                tot_lab += a
                cash(day, '对公户', -a, '项目人工', None, f'{m}月工人工资（{code}）', proj=code)
            cash(day, '对公户', -max(6000, round(52000 - tot_lab, -1)), '车间工人工资', None, f'{m}月车间工资（没记到项目的）')
            cash(day, '对公户', -8500, '设计师工资', None, f'{m}月设计师工资')
            cash(day, '对公户', -7200, '管理人员工资', None, f'{m}月管理人员工资')
        if dd == 10:
            pm = _prev(day)
            rev = delivered_rev.get((pm.year, pm.month), 0)
            if rev and pm >= OPEN:
                cash(day, '对公户', -round(rev * 0.02, -1), '业务提成', None, f'{pm.month}月接单提成', bmon=pm)
        if dd == 15:
            cash(day, '对公户', -3860, '社保', None, f'{m}月社保')
            pm = _prev(day)
            t_ = invoiced.get((pm.year, pm.month), 0)
            if t_:
                cash(day, '对公户', -round(t_ * 0.012, 2), '税金及附加', None, f'{pm.month}月增值税、附加')
        if dd == 5:
            cash(day, '对公户', -6000, '展厅租金', None, f'{m}月展厅租金')
        if dd == 20:
            cash(day, '对公户', -880, '利息支出', '农商银行', f'{m}月贷款利息')
            cash(day, '对公户', -round(rnd.uniform(1500, 2600), -1), '广告推广', None, f'{m}月小区推广')
        if dd == 12:
            cash(day, '现金', -round(rnd.uniform(500, 1300), 2), '办公费', None, f'{m}月办公用品')
            cash(day, '现金', -round(rnd.uniform(300, 700), 2), '车间零星耗材', None, '锯片、手套')
        if dd == 25:
            cash(day, '微信', -round(rnd.uniform(600, 1800), -1), '业务招待费', None, '客户吃饭')
            cash(day, '现金', -round(rnd.uniform(300, 900), 2), '交通差旅', None, '量尺、送图的车费')
        if dd == 18 and m % 2 == 0:
            cash(day, '现金', -round(rnd.uniform(1200, 2400), -1), '设备维修', None, '开料机、封边机保养')
        # the rent: one quarter registered at the start of the quarter, 3 months to spread, paid that week
        if (m, dd) in ((8, 1), (11, 1)):
            fy.append(dict(date=day, unit='工业园房东', cat='厂房租金', amt=45000, n=3, no=f'FZ{day:%y%m}', memo=f'{m}～{m + 2 if m < 11 else 1}月厂房租金'))
            cash(day + dt_.timedelta(days=2), '对公户', -45000, '付欠的费用', '工业园房东', '付厂房租金（一季）')
        # 今天收付的钱
        for x in [x for x in due if x[0] == day]:
            _, acc, amt, cat, unit, memo, extra = x
            cash(day, acc, amt, cat, unit, memo, **extra)
        due = [x for x in due if x[0] != day]
        # once
        if day == d(2026, 8, 10):
            cash(day, '对公户', -6800, '购置资产', None, '设计部电脑', asset='ZC-004')
        if day == d(2026, 9, 15):
            cash(day, '对公户', -98000, '购置资产', None, '厢式货车（送货）', asset='ZC-003')
        if day == d(2026, 9, 8):
            cash(day, '现金', -2000, '员工借支', '张师傅', '张师傅借支')
        if day == d(2026, 10, 10):
            cash(day, '现金', 2000, '员工借支', '张师傅', '张师傅还借支')
        if day == d(2026, 12, 28):
            cash(day, '对公户', -30000, '老板取款', None, '老板取款')
        if day == d(2027, 1, 20):
            cash(day, '对公户', -100000, '归还借款', '农商银行', '还一部分贷款')
        # money from 微信、支付宝 to 对公户 every Monday; 现金 topped up when low
        if wd == 0:
            for acc, keep in (('微信', 5000), ('支付宝', 5000)):
                if bal[acc] - keep > 1000:
                    a = round(bal[acc] - keep, -2)
                    cash(day, acc, -a, '内部转账', None, f'{acc}转到对公户', peer='对公户')
            if bal['现金'] < 4000:
                cash(day, '对公户', -6000, '内部转账', None, '对公户取现备用', peer='现金')
        day += dt_.timedelta(days=1)
    # one board broken, one count at the year end
    kt.append(dict(date=d(2026, 10, 20), type='报损', item='BC-01', qty=2, lf='板材仓', memo='开料开坏了'))
    kt.append(dict(date=d(2026, 12, 31), type='盘亏', item='HC-03', qty=30, lf='五金油漆仓', memo='年底盘点'))
    kt.append(dict(date=d(2026, 12, 31), type='盘盈', item='WJ-04', qty=2, lt='五金油漆仓', memo='年底盘点'))
    tz.append(dict(date=d(2026, 11, 30), unit='滨江一号业主王先生', type='销售折让抹零', amt=200, memo='尾款抹零'))
    tz.append(dict(date=d(2026, 12, 31), unit='兔宝宝板材经销部', type='采购返利减免', amt=1800, memo='年底返利，冲货款'))
    zc += [dict(code='ZC-001', name='数控开料机', cat='机器设备', date=d(2024, 3, 1), cost=128000, use='生产', note='车间'),
           dict(code='ZC-002', name='自动封边机', cat='机器设备', date=d(2025, 6, 1), cost=56000, use='生产', note='车间'),
           dict(code='ZC-003', name='厢式货车', cat='运输工具', date=d(2026, 9, 15), cost=98000, use='销售', note='送货安装'),
           dict(code='ZC-004', name='设计部电脑', cat='电子设备', date=d(2026, 8, 10), cost=6800, use='管理')]
    qc += [dict(item='短期借款（我们借的）', unit='农商银行', amt=200000, note='流动资金贷款，年利率 5.28%')]
    for L in (cg, fy, kt, fp, zj):
        L.sort(key=lambda r: r['date'])
    return dict(xs=xs, cg=cg, kt=kt, zj=zj, fy=fy, tz=tz, fp=fp, zc=zc, qc=qc, bal=bal, st=st)


def book():
    from ind_furniture import CFG
    D = data()
    units = [{k: v for k, v in zip(('name', 'type', 'inv', 'ch', 'term', 'ar0', 'ap0', 'or0', 'op0', 'ni0', 'nr0', 'note'), u)
              if v is not None and v != ''} for u in UNITS]
    items = []
    for x in ITEMS:
        row = dict(code=x[0], name=x[1], spec=x[2] or None, unit=x[3], cat=x[4], q0_1=x[5] or None, q0_2=x[6] or None,
                   v0=round(((x[5] or 0) + (x[6] or 0)) * x[7], 2) or None, buy=x[7], sell=x[8], safe=x[9])
        items.append(row)
    projects = []
    for p in PROJECTS:
        code, name, cu, sd, amt, chg, ws, we, dd_, c0, r0, kind = p
        projects.append(dict(code=code, name=name, unit=cu, sdate=sd, amt=amt, chg=chg or None, ddate=dd_, c0=c0, r0=r0,
                             sales=SALES[kind], note=None))
    cats = list(CFG['categories'])
    at = [i for i, c in enumerate(cats) if c[1] == '收款'][-1] + 1
    cats[at:at] = [('销售收款', '收款', '', '卖边角材料、零星家具收的钱')]
    return dict(
        settings=dict(name='鼎盛家具', open=OPEN, term=30, retail='零星客户', loc_buy='板材仓'),
        companies=list(CFG['companies']),
        accounts=ACCOUNTS,
        categories=cats,
        lists=dict(loc=list(CFG['locations']), ch=[c for c, _ in CFG['channels']], chloc=[l_ for _, l_ in CFG['channels']],
                   icat=list(CFG['item_cats'])),
        units=units,
        items=items,
        projects=projects,
        rows={k: D[k] for k in ('xs', 'cg', 'kt', 'zj', 'fy', 'tz', 'fp', 'zc', 'qc')},
    )


def audit():
    D = data()
    b = book()
    bal = {a[0]: a[3] for a in ACCOUNTS}
    low = {}
    for r in b['rows']['zj']:
        v = (r.get('inc') or 0) - (r.get('exp') or 0)
        bal[r['acc']] += v
        if r.get('peer'):
            bal[r['peer']] -= v
        for a in (r['acc'], r.get('peer')):
            if a:
                low[a] = min(low.get(a, 0), bal[a])
    return dict(rows={k: len(v) for k, v in b['rows'].items()}, end={k: round(v) for k, v in bal.items()},
                low={k: round(v) for k, v in low.items() if v < 0}, neg_stock={k: v for k, v in D['st'].items() if v < -1e-9})


def fill(wb):
    from tbook import fill_book
    fill_book(wb, book())


def fill_report(wb):
    wb['往来对账单']['B3'] = '君悦酒店'


if __name__ == '__main__':
    print(audit())
