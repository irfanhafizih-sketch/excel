"""Synthetic test of the A086 books: a fleet with own and 外协 trucks, Aug–Oct 2026 (platform routes, merchant routes, a route
written two ways, monthly prices with carry-forward and a mid-month change, 磅差扣款, 结算批次 paid in full / short / over /
not yet, first-in-first-out platform receipts with fuel card and deductions, daily costs on days with and without trips).
Every computed column of the entry book and every report is compared with an independent Python model, three times:
首页 2026-09 (defaults), 2026-10 with 线路明细 one route by date, and a custom 起止 with 线路明细 one 结算对象 and one plate.
usage: test86.py <recalc.py> <输出资料夹> [--pair] [--clean] [--reuse]
  --clean  leave out the rows that are wrong on purpose;  --pair  also write the two real books (the 示范);
  --reuse  only re-check the last recalculated copies"""
import datetime as dt
import os
import random
import sys
from collections import defaultdict, Counter
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
import build86
from layout86 import *
from presets86 import VEHICLES, PAYS, SETTINGS
from rbase86 import HOME, LS, XM, XH, JSB, SST, YH, DC, GZ, DEFAULT_CO
import report86
from ledger86 import NRT, NOB
from entry86 import MSGS

TODAY = dt.date(2026, 10, 20)
EPS = 0.006
CHECKS = Counter()
FAILS = []


def ok(cond, label, got=None, want=None):
    CHECKS['ok' if cond else 'fail'] += 1
    if not cond:
        FAILS.append(f'{label}: 表 {got!r}  算 {want!r}')
    return cond


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def same(a, b):
    """a = workbook value, b = model value ('' = blank)"""
    if isinstance(b, dt.date) and not isinstance(b, dt.datetime):
        if isinstance(a, dt.datetime):
            return a.date() == b
        return False
    if isinstance(b, (int, float)) and not isinstance(b, bool):
        return num(a) is not None and abs(a - b) < EPS
    if b in ('', None):
        return a in (None, '') or (num(a) is not None and abs(a) < EPS and b is None)
    return str(a if a is not None else '').strip() == str(b).strip()


def r2(x):
    return round(x + 1e-9, 2) if x >= 0 else -round(-x + 1e-9, 2)


# ============================================================================== synthetic data
ROUTES = [  # name, src, dst, 商户, 结算方式, 物料, 计费吨位, 允许短少, 扣款单价, 备注
    ('A矿-甲厂', 'A矿', '甲厂', '', '智通三千APP', '沫煤', '', None, None, ''),
    ('B矿-乙站', 'B矿', '乙站', '商户乙', '线下结算', '矸石', '', 0.2, 30, ''),
    ('B矿-乙站', 'B矿', '乙站(北门)', '', '', '', '', None, None, '另一种写法'),
    ('C场-丙厂', 'C场', '丙厂', '商户乙', '', '玉米', '卸货净重', None, None, ''),
    ('D矿-丁港', 'D矿', '丁港', '', '卡一车APP', '精煤', '装货净重', 0.1, 50, ''),
    ('E矿-戊厂', 'E矿', '戊厂', '', '线下结算', '混煤', '', None, None, ''),
    ('G矿-庚厂', 'G矿', '庚厂', '', '', '', '', None, None, '没设单价'),
]
RATES = [  # 起用日期, 线路, 运价, 司机工资, 装车费, 卸车费
    (dt.date(2026, 8, 1), 'A矿-甲厂', 20, 130, 260, 20), (dt.date(2026, 9, 1), 'A矿-甲厂', None, 135, None, None),
    (dt.date(2026, 10, 1), 'A矿-甲厂', 21, None, None, None),
    (dt.date(2026, 8, 1), 'B矿-乙站', 25, 120, 150, None), (dt.date(2026, 9, 15), 'B矿-乙站', 26, None, None, None),
    (dt.date(2026, 8, 1), 'C场-丙厂', 30, 180, 150, 30),
    (dt.date(2026, 8, 1), 'D矿-丁港', 60, 240, 175, 50),
    (dt.date(2026, 9, 1), 'E矿-戊厂', 15, 100, None, None),
]
PLAN = {'A矿-甲厂': 0.35, 'B矿-乙站': 0.2, 'C场-丙厂': 0.15, 'D矿-丁港': 0.15, 'E矿-戊厂': 0.1, 'G矿-庚厂': 0.05}


def d2s(d, style):
    if style == 0:
        return f'{d.year % 100}.{d.month}.{d.day}'
    if style == 1:
        return dt.datetime(d.year, d.month, d.day)
    return f'{d.year}-{d.month:02d}-{d.day:02d}'


def make(clean):
    rnd = random.Random(86)
    own = [v[0] for v in VEHICLES if v[2] == '自有'][:8]
    ext = [v[0] for v in VEHICLES if v[2] == '外协']
    route_src = {n: [] for n, *_ in ROUTES}
    for n, s, d, *_ in ROUTES:
        route_src[n].append((s, d))
    trips, cur_drv, alt = [], {}, ['董龙龙', '姚宏文', '周永录', '李鹏利']
    day = dt.date(2026, 8, 3)
    while day <= dt.date(2026, 10, 18):
        for p in rnd.sample(own + ext, rnd.randint(2, 4)):
            for _ in range(rnd.choice([1, 1, 2])):
                name = rnd.choices(list(PLAN), weights=list(PLAN.values()))[0]
                src, dst = rnd.choice(route_src[name])
                gross = round(rnd.uniform(48, 70), 2)
                tare = round(rnd.uniform(17.9, 18.4), 2)
                net = round(gross - tare, 2)
                load = round(net + rnd.choice([-0.3, -0.1, 0, 0.05, 0.12, 0.25, 0.6, 1.2]), 2) if rnd.random() < 0.8 else None
                t = dict(date=d2s(day, rnd.choice([0, 0, 0, 1, 2])), d=day, plate=p, gross=gross, tare=tare, load=load, src=src,
                         dst=dst, route_name=name, driver=None, note=None, batch=None)
                if p in own:
                    if p not in cur_drv:
                        cur_drv[p] = None
                    if rnd.random() < 0.06:
                        cur_drv[p] = rnd.choice(alt)
                        t['driver'] = cur_drv[p]
                trips.append(t)
        day += dt.timedelta(days=rnd.choice([1, 2, 3]))
    # explicit overrides and special rows
    trips[3]['rate_x'] = 19.5
    trips[5]['note'] = '矸石未卸净，需扣司机工资'
    trips[7]['net_x'] = round(trips[7]['gross'] - trips[7]['tare'] - 0.12, 2)
    trips[9]['wage_x'] = 0
    for t in trips:
        if t['route_name'] == 'G矿-庚厂':
            t['rate_x'] = 40                                       # no 月度单价 for this route: typed on the trip
    e_trips = [t for t in trips if t['route_name'] == 'E矿-戊厂']
    e_trips[1]['pay_x'] = '运销宝APP'
    b_trips = [t for t in trips if t['route_name'] in ('B矿-乙站', 'C场-丙厂')]
    for t in b_trips:
        if t['d'] < dt.date(2026, 9, 1):
            t['batch'] = 'B8'
        elif t['d'] < dt.date(2026, 9, 16):
            t['batch'] = 'B9a'
        elif t['d'] < dt.date(2026, 10, 1):
            t['batch'] = 'B9b'
        elif t['d'] < dt.date(2026, 10, 8):
            t['batch'] = 'B10'                                     # no receipt yet
    b_trips[2]['srate_x'] = 24
    b_trips[4]['tons_x'] = round(b_trips[4]['gross'] - b_trips[4]['tare'] + 0.3, 2)
    b_trips[6]['dedu_x'] = 15
    d_trips = [t for t in trips if t['route_name'] == 'D矿-丁港']
    for t in d_trips[2:4]:
        t['batch'] = 'K1'
    d_trips[5]['load'] = None
    a_trips = [t for t in trips if t['route_name'] == 'A矿-甲厂']
    a_trips[3]['obj_x'] = '运销宝APP'
    if not clean:
        trips.append(dict(date='26.10.15', d=dt.date(2026, 10, 15), plate='88888', gross=50.0, tare=18.0, load=32.4, src='X地',
                          dst='Y地', route_name=None, driver=None, note=None, batch=None))
        trips.append(dict(date='26.10.16', d=dt.date(2026, 10, 16), plate=own[0], gross='五十', tare=18.0, load=None, src='A矿',
                          dst='甲厂', route_name='A矿-甲厂', driver=None, note=None, batch=None))
        trips.append(dict(date='26.13.1', d=None, plate=own[1], gross=50.0, tare=18.0, load=None, src='A矿', dst='甲厂',
                          route_name='A矿-甲厂', driver=None, note=None, batch=None))
    # daily costs
    fy = []
    vdays = sorted({(t['d'], t['plate']) for t in trips if t['d'] and t['plate'] in own})
    for d, p in vdays:
        if rnd.random() < 0.45:
            fy.append(dict(date=d2s(d, rnd.choice([0, 1])), d=d, plate=p, fuel=round(rnd.uniform(60, 250), 2)))
        if rnd.random() < 0.15:
            fy.append(dict(date=d2s(d, 0), d=d, plate=p, toll=rnd.choice([20, 35, 70]), park=rnd.choice([0, 15, 35]) or None,
                           note='停车过路'))
    fy.append(dict(date='26.9.9', d=dt.date(2026, 9, 9), plate=own[2], repair=650, state='故障维修', note='换篷布电机'))
    fy.append(dict(date='26.9.10', d=dt.date(2026, 9, 10), plate=own[2], state='停用', note='等配件'))
    fy.append(dict(date='26.10.11', d=dt.date(2026, 10, 11), plate=own[3], fine=200, km=320, driver='姚宏文', note='罚款'))
    fy.append(dict(date='26.10.12', d=dt.date(2026, 10, 12), plate=own[4], misc=2400, note='安装饮水机'))
    if not clean:
        fy.append(dict(date='26.10.13', d=dt.date(2026, 10, 13), plate=own[5], fuel='一百', note=None))
    # receipts
    ss = []
    a_due = lambda ts: None                                      # placeholder (amounts are typed, the model allocates)
    ss.append(dict(date='26.8.20', obj='智通三千APP', gross=3000, platf=30, round=0.4, fuel=1000, cash=1969.6, voucher='截图1'))
    ss.append(dict(date='26.9.5', obj='智通三千APP', gross=5000, loss=12.5, platf=50, fuel=1500, cash=3437.5, voucher='截图2'))
    ss.append(dict(date='26.9.25', obj='智通三千APP', gross=4200, platf=42, round=0.6, cash=4157.4, waybill='YD-无此批', voucher='截图3',
                   note='运单号对不到车次'))
    ss.append(dict(date='26.8.31', obj='商户乙', waybill='B8', gross=None, other=600, cash=None, note='代办每车扣150', voucher='转账'))
    ss.append(dict(date='26.9.18', obj='商户乙', waybill='B9a', gross=None, cash=2000, note='先付一部分'))
    ss.append(dict(date='26.10.6', obj='商户乙', waybill='B9b', gross=None, plus=50, cash=None, note='多给50'))
    ss.append(dict(date='26.10.9', obj='卡一车APP', waybill='K1', gross=None, platf=20, cash=None, note='两张运单'))
    ss.append(dict(date='26.9.30', obj='卡一车APP', gross=2500, cash=2500))
    ss.append(dict(date='26.10.10', obj='E矿-戊厂', gross=1800, round=0.5, cash=1799.5, acct='现金'))
    ss.append(dict(date='26.10.12', obj='运销宝APP', gross=900, cash=900))
    ss.append(dict(date='26.10.14', obj='商户乙', gross=800, cash=800, note='没写批次'))
    if not clean:
        ss.append(dict(date='26.10.13', obj='商户丙', gross=500, cash=500))
        ss.append(dict(date='26.9.1', obj='智通三千APP', gross=300, cash=300, note='日期比上面早'))
    return dict(trips=trips, fy=fy, ss=ss, own=own, ext=ext)


def fill_amounts(data):
    """batch receipts: amounts follow the trips of the batch (in full, short, over) — worked out from the model's 应收"""
    m = model(data, VIEWS[0], amounts_only=True)
    due = defaultdict(float)
    for t in m['trips']:
        if t['bcode']:
            due[t['bcode'][1:]] += t['due'] if isinstance(t['due'], float) else 0
    for rc in data['ss']:
        code = rc.get('waybill')
        if code == 'B8':
            rc['gross'] = r2(due['B8'])
            rc['cash'] = r2(due['B8'] - 600)
        elif code == 'B9a':
            rc['gross'] = r2(due['B9a'])
        elif code == 'B9b':
            rc['gross'] = r2(due['B9b'])
            rc['cash'] = r2(due['B9b'] + 50)
        elif code == 'K1':
            rc['gross'] = r2(due['K1'])
            rc['cash'] = r2(due['K1'] - 20)


def fill(wb, data):
    J = wb[JC]
    J[f'B{SET["today"]}'] = dt.datetime.combine(TODAY, dt.time())
    for i, rt in enumerate(ROUTES):
        for k, v in zip(['name', 'src', 'dst', 'obj', 'pay', 'mat', 'rule', 'allow', 'price', 'note'], rt):
            if v not in ('', None):
                J[f'{XLc[k]}{XL0 + i}'] = v
    for i, rt in enumerate(RATES):
        J[f'{DJc["date"]}{DJ0 + i}'] = dt.datetime.combine(rt[0], dt.time())
        for k, v in zip(['route', 'rate', 'wage', 'load', 'unload'], rt[1:]):
            if v is not None:
                J[f'{DJc[k]}{DJ0 + i}'] = v
    Y = wb[YS]
    for i, t in enumerate(data['trips']):
        r = YS0 + i
        c = lambda k: f'{YSc[k]}{r}'
        for k in ('date', 'plate', 'gross', 'tare', 'load', 'src', 'dst', 'driver', 'note', 'batch'):
            if t.get(k) not in (None, ''):
                Y[c(k)] = t[k]
        for k, col_ in (('rate_x', 'rate'), ('net_x', 'net'), ('wage_x', 'wage'), ('pay_x', 'pay'), ('srate_x', 'srate'),
                        ('tons_x', 'tons'), ('dedu_x', 'dedu'), ('obj_x', 'obj')):
            if t.get(k) is not None:
                Y[c(col_)] = t[k]
    F = wb[FY]
    for i, row in enumerate(data['fy']):
        for k in ('date', 'plate', 'driver', 'fuel', 'toll', 'park', 'repair', 'fine', 'misc', 'km', 'state', 'note'):
            if row.get(k) not in (None, ''):
                F[f'{FYc[k]}{R0 + i}'] = row[k]
    S = wb[SS]
    for i, rc in enumerate(data['ss']):
        for k in ('date', 'obj', 'waybill', 'gross', 'loss', 'owner', 'platf', 'round', 'other', 'plus', 'fuel', 'cash', 'acct',
                  'voucher', 'note'):
            if rc.get(k) not in (None, ''):
                S[f'{SSc[k]}{R0 + i}'] = rc[k]


VIEWS = [
    dict(name='2026年9月（默认）', home=dict(B=2026, D=9), xm={}),
    dict(name='2026年10月、线路明细 A矿-甲厂 按日期', home=dict(B=2026, D=10), xm=dict(route='A矿-甲厂', mode='按日期')),
    dict(name='起止 8/15～10/10、线路明细 商户乙＋车牌', home=dict(B=2026, D=8, F=dt.date(2026, 8, 15), H=dt.date(2026, 10, 10)),
         xm=dict(obj='商户乙', start=dt.date(2026, 9, 1), plate='07322')),
]


def fill_view(view):
    def f(wb):
        h = wb[HOME]
        for c, v in view['home'].items():
            h[f'{c}4'] = dt.datetime.combine(v, dt.time()) if isinstance(v, dt.date) else v
        x = wb[XM]
        for k, v in view['xm'].items():
            a = report86.XM_SEL[k]
            x[a] = dt.datetime.combine(v, dt.time()) if isinstance(v, dt.date) else v
    return f


# ============================================================================== model
def dparse(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return None
    s = str(v).strip()
    for a, b in (('/', '.'), ('-', '.'), ('年', '.'), ('月', '.'), ('日', '')):
        s = s.replace(a, b)
    if not s:
        return None
    p = s.split('.')
    try:
        if len(p) == 2:
            y, m = int(p[0]), int(p[1])
            if y < 2000:
                return None
            return dt.date(y, m, 1)
        y, m, d = int(p[0]), int(p[1]), int(p[2])
        y = 2000 + y if y < 100 else y
        return dt.date(y, m, d)
    except (ValueError, IndexError):
        return None


def tr(v):
    return '' if v is None else str(v).strip()


def model(data, view, amounts_only=False):
    out = {}
    plates = [v[0] for v in VEHICLES]
    vtype = {v[0]: v[2] for v in VEHICLES}
    main = {v[0]: v[3] for v in VEHICLES}
    pays = [p[0] for p in PAYS]
    ptype = {p[0]: p[1] for p in PAYS}
    pdays = {p[0]: p[2] for p in PAYS}
    xl_names = [r[0] for r in ROUTES]
    route_i = lambda n: xl_names.index(n) + 1 if n in xl_names else 0
    first_row = {}
    for i, r in enumerate(ROUTES):
        first_row.setdefault(r[0], i)
    rset = {r[0]: r for i, r in enumerate(ROUTES) if first_row[r[0]] == i}
    keys = {}
    for r in ROUTES:
        keys.setdefault(f'{r[1]}|{r[2]}', r[0])
    # 结算对象 list: platforms, merchants, routes without a merchant
    objs = [p[0] for p in PAYS if p[1] == '线上']
    mfirst = {}
    for i, r in enumerate(ROUTES):
        if r[3]:
            mfirst.setdefault(r[3], i)
    for i, r in enumerate(ROUTES):
        if first_row[r[0]] == i and r[3] and mfirst[r[3]] == i and r[3] not in pays:
            objs.append(r[3])
    for i, r in enumerate(ROUTES):
        if first_row[r[0]] == i and not r[3]:
            objs.append(r[0])
    otype = {o: ('平台' if o in pays else ('商户' if any(r[3] == o for r in ROUTES) else '线路')) for o in objs}
    obj_i = lambda n: objs.index(n) + 1 if n in objs else 0

    def price(item, name, d):
        k = {'rate': 2, 'wage': 3, 'load': 4, 'unload': 5}[item]
        best = None
        for rt in RATES:
            if rt[1] == name and rt[k] is not None and rt[0] <= d and (best is None or rt[0] >= best[0]):
                best = rt
        return best[k] if best else ''
    # ---- 实收登记 (first pass: what does not depend on trips)
    S = []
    for i, rc in enumerate(data['ss']):
        s = dict(rc)
        s['rn'] = i + 1
        s['ok'] = 1
        s['du'] = dparse(rc.get('date'))
        s['obj_i'] = obj_i(tr(rc.get('obj')))
        ded = sum(rc.get(k) or 0 for k in ('loss', 'owner', 'platf', 'round', 'other'))
        s['deduct'] = ded
        s['done'] = r2((rc.get('cash') or 0) + (rc.get('fuel') or 0) + ded - (rc.get('plus') or 0))
        s['settle'] = r2(rc['gross'] - ded + (rc.get('plus') or 0)) if isinstance(rc.get('gross'), (int, float)) else ''
        s['code'] = '#' + tr(rc.get('waybill')) if tr(rc.get('waybill')) else ''
        S.append(s)
    # ---- 统计表
    T = []
    for i, t in enumerate(data['trips']):
        x = dict(t)
        x['rn'] = YS0 + i
        x['ok'] = 1
        x['du'] = dparse(t['date'])
        p = tr(t['plate'])
        x['plate_i'] = plates.index(p) + 1 if p in plates else 0
        x['own'] = 1 if x['plate_i'] and vtype[p] != '外协' else 0
        g, ta = num(t['gross']), num(t['tare'])
        x['net'] = t['net_x'] if t.get('net_x') is not None else (r2(g - ta) if g is not None and ta is not None else '')
        x['route'] = keys.get(f'{tr(t["src"])}|{tr(t["dst"])}', '')
        ri = route_i(x['route'])
        x['route_i'] = ri
        rt = rset.get(x['route'])
        x['rate'] = t['rate_x'] if t.get('rate_x') is not None else (price('rate', x['route'], x['du']) if ri and x['du'] else '')
        prev = [y for y in T if tr(y['plate']) == p]
        if t.get('driver'):
            x['drv'] = t['driver']
        elif not p:
            x['drv'] = ''
        else:
            x['drv'] = prev[-1]['drv'] if prev else (main.get(p, '') if x['plate_i'] else '')
        x['mat'] = (rt[5] if ri else '')
        x['pay'] = t['pay_x'] if t.get('pay_x') else ((rt[4] if rt and rt[4] else SETTINGS['pay']))
        x['pay_i'] = pays.index(x['pay']) + 1 if x['pay'] in pays else 0
        x['online'] = 1 if x['pay_i'] and ptype[x['pay']] == '线上' else 0
        if t.get('obj_x'):
            x['obj'] = t['obj_x']
        else:
            x['obj'] = x['pay'] if x['online'] else ((rt[3] if rt and rt[3] else x['route']))
        x['obj_i'] = obj_i(x['obj'])
        rule = (rt[6] if rt and rt[6] else SETTINGS['rule'])
        allow = rt[7] if rt and rt[7] is not None else 0
        pr = rt[8] if rt and rt[8] is not None else 0
        net, load = num(x['net']), num(t['load'])
        if t.get('tons_x') is not None:
            x['tons'] = t['tons_x']
        elif net is None:
            x['tons'] = ''
        elif rule == '卸货净重':
            x['tons'] = net
        elif rule == '装货净重':
            x['tons'] = load if load is not None else net
        else:
            x['tons'] = min(net, load) if load is not None else net
        x['srate'] = t['srate_x'] if t.get('srate_x') is not None else (x['rate'] if num(x['rate']) is not None else '')
        short = max(0, load - net) if (net is not None and load is not None) else 0
        x['short'], x['allow'], x['price'] = short, allow, pr
        x['dedu'] = t['dedu_x'] if t.get('dedu_x') is not None else (r2((short - allow) * pr) if pr > 0 and short > allow + 0.0005 else 0)
        x['due'] = (r2(x['tons'] * x['srate']) - x['dedu']) if num(x['tons']) is not None and num(x['srate']) is not None else ''
        if isinstance(x['due'], (int, float)):
            x['due'] = float(r2(x['due']))
        for item, key in (('wage', 'wage'), ('load', 'loadfee'), ('unload', 'unload')):
            xk = t.get(key + '_x') if key != 'wage' else t.get('wage_x')
            if xk is not None:
                x[key] = xk
            else:
                x[key] = price(item, x['route'], x['du']) if (x['own'] and ri and x['du']) else ''
        x['duedate'] = (x['du'] + dt.timedelta(days=pdays[x['pay']])) if (x['du'] and x['pay_i']) else ''
        x['diff'] = r2(net - load) if net is not None and load is not None else ''
        x['amt'] = r2(net * x['rate']) if net is not None and num(x['rate']) is not None else ''
        x['bcode'] = '#' + tr(t.get('batch')) if tr(t.get('batch')) else ''
        x['fv'] = 1 if x['own'] and x['du'] and not any(y['du'] == x['du'] and tr(y['plate']) == p for y in T) else 0
        T.append(x)
    # ---- 实收登记 (second pass) and allocation
    for s in S:
        s['bt'] = 1 if s['code'] and any(x['bcode'].lower() == s['code'].lower() for x in T) else 0
        s['pool'] = 1 if s['bt'] == 0 else 0
    for s in S:
        same_code = [y for y in S if s['code'] and y['code'].lower() == s['code'].lower()]
        s['first'] = 1 if s['bt'] and same_code[0] is s else 0
        s['bdue'] = sum(x['due'] for x in T if s['first'] and x['bcode'].lower() == s['code'].lower() and isinstance(x['due'], float)) if s['first'] else 0
        s['bdone'] = sum(y['done'] for y in same_code) if s['first'] else 0
        s['bcash'] = sum((y.get('cash') or 0) + (y.get('fuel') or 0) for y in same_code) if s['first'] else 0
        s['blast'] = max(y['rn'] for y in same_code) if s['first'] else 0
        s['pcum'] = sum(y['done'] for y in S[:s['rn']] if y['pool'] and y['obj_i'] == s['obj_i']) if s['pool'] else 0
    pool = defaultdict(float)
    pcash = defaultdict(float)
    for s in S:
        if s['pool']:
            pool[s['obj_i']] += s['done']
            pcash[s['obj_i']] += (s.get('cash') or 0) + (s.get('fuel') or 0)
    for k, x in enumerate(T):
        due = x['due']
        if x['bcode']:
            hit = [s for s in S if s['code'].lower() == x['bcode'].lower()]
            x['bj'] = hit[0]['rn'] if hit else -1
        else:
            x['bj'] = 0
        isd = isinstance(due, float)
        x['cum'] = sum(y['due'] for y in T[:k + 1] if y['obj_i'] == x['obj_i'] and y['bj'] == 0 and isinstance(y['due'], float)) \
            if (x['obj_i'] and x['bj'] == 0 and isd) else 0
        b = S[x['bj'] - 1] if x['bj'] > 0 else None
        # 批次：按累计应收取整（一批加起来刚好等于收款）
        x['bcum'] = sum(y['due'] for y in T[:k + 1] if y['bcode'].lower() == x['bcode'].lower() and isinstance(y['due'], float)) if b else 0
        if not isd or due <= 0:
            x['clr'] = 0
        elif b:
            q = min(1, b['bdone'] / b['bdue']) if b['bdue'] > 0 else 0
            x['clr'] = r2(r2(x['bcum'] * q) - r2((x['bcum'] - due) * q)) if b['bdue'] > 0 else 0
        elif x['bj'] < 0 or not x['obj_i']:
            x['clr'] = 0
        else:
            x['clr'] = r2(max(0, min(due, pool[x['obj_i']] - (x['cum'] - due))))
        x['ccum'] = sum(y['clr'] for y in T[:k] if y['obj_i'] == x['obj_i'] and y['bj'] == 0) + x['clr'] \
            if (x['obj_i'] and x['bj'] == 0) else 0
        if not isd:
            x['got'] = ''
        elif b:
            q = b['bcash'] / b['bdue'] if b['bdue'] > 0 else 0
            x['got'] = '' if (b['bdue'] <= 0 or b['bdone'] == 0) else r2(r2(x['bcum'] * q) - r2((x['bcum'] - due) * q))
        else:
            q = pcash[x['obj_i']] / pool[x['obj_i']] if pool[x['obj_i']] > 0 else 0
            x['got'] = '' if (x['bj'] < 0 or x['clr'] <= 0 or pool[x['obj_i']] <= 0) else r2(r2(x['ccum'] * q) - r2((x['ccum'] - x['clr']) * q))
        x['gap'] = r2(due - x['got']) if isinstance(x['got'], float) else ''
        x['opn'] = 1 if (not isd or x['clr'] < due - 0.005) else 0
        if b:
            x['rec'] = b['blast'] if b['bdone'] != 0 else 0
        elif x['bj'] < 0 or x['clr'] <= 0.005:
            x['rec'] = 0
        elif x['clr'] >= due - 0.005:
            c = [s['rn'] for s in S if s['pool'] and s['obj_i'] == x['obj_i'] and s['pcum'] >= x['cum'] - 0.005]
            x['rec'] = min(c) if c else 0
        else:
            c = [s['rn'] for s in S if s['pool'] and s['obj_i'] == x['obj_i']]
            x['rec'] = max(c) if c else 0
        if not isd:
            x['done'] = ''
        elif due <= 0.005 or x['clr'] >= due - 0.005:
            x['done'] = '是'
        elif x['clr'] > 0.005:
            x['done'] = '部分'
        elif x['duedate'] and x['duedate'] < TODAY:
            x['done'] = '逾期未结'
        else:
            x['done'] = '未到期'
        rs = S[x['rec'] - 1] if x['rec'] else None
        x['sdate'] = rs['du'] if rs else ''
        x['voucher'] = tr(rs.get('voucher')) if rs else ''
        x['gapnote'] = ((f'磅差扣{x["dedu"]:.2f}元 ' if x['dedu'] > 0 else '') + (tr(rs.get('note')) if rs else '')).strip()
    out['trips'], out['ss'] = T, S
    if amounts_only:
        return out
    nonnum = lambda v: v not in (None, '') and num(v) is None
    for x in T:
        tips = [
            (not x['du'], '日期没填或认不出来（写成 26.10.28 或 2026-10-28）'),
            (not tr(x['plate']), '车牌号没填'),
            (num(x['net']) is None, '净重没算出来：毛重、皮重要填数字（或直接填净重）'),
            (num(x['net']) is not None and x['net'] <= 0, '净重不对（毛重比皮重小？）'),
            (nonnum(x.get('load')), '装货净重要填数字'),
            (x['route_i'] == 0, '线路认不出来：到【基础资料】④线路加这条（发货地、收货地照这一行写），或在「线路」直接选'),
            (num(x['rate']) is None, '运价没有：【基础资料】⑤月度单价没设这条线路（或直接填运价）'),
            (x['pay_i'] == 0, '结算方式不在【基础资料】③结算方式'),
            (x['obj_i'] == 0, '结算对象认不出来（看【基础资料】④线路的商户）'),
            (any(nonnum(x[k]) for k in ('tons', 'srate', 'dedu', 'wage', 'loadfee', 'unload')),
             '吨位、运价、磅差扣款、司机工资、装车费、卸车费要填数字'),
            (x['plate_i'] == 0, '注意：车牌号不在【基础资料】②车辆（每日流水、单车汇总、司机工资不算这一车）'),
            (not x['drv'], '注意：司机没填'),
            (num(x['diff']) is not None and abs(x['diff']) > 3, '注意：磅差超过 3 吨（看一下毛重、皮重、装货净重）'),
            (num(x['net']) is not None and x['net'] > 60, '注意：净重超过 60 吨'),
            (x['allow'] > 0 and x['price'] == 0 and x['short'] > x['allow'] + 0.0005, '注意：磅差短少超过允许，线路没设扣款单价（没扣）'),
            (x['bj'] < 0, '（这个结算批次在【实收登记】还没有收款）'),
            ((num(x['dedu']) or 0) > 0, '（磅差短少超过允许，应收已扣磅差扣款）'),
        ]
        x['tip'] = next((t for c, t in tips if c), '')
        x['err'] = 1 if x['tip'] and not x['tip'].startswith('注意') and not x['tip'].startswith('（') else 0
    for s in S:
        ded = s['deduct']
        later = [y for y in S[:s['rn']] if y['pool'] and y['obj_i'] == s['obj_i'] and y['du'] and s['du'] and y['du'] > s['du']]
        tips = [
            (not s['du'], '收款日期没填或认不出来（写成 26.10.28 或 2026-10-28）'),
            (not tr(s.get('obj')), '结算对象没选（平台、商户或线路）'),
            (s['obj_i'] == 0, '结算对象不在清单（平台在【基础资料】③结算方式，商户、线路在④线路）'),
            (any(nonnum(s.get(k)) for k in ('trips', 'tons', 'gross', 'loss', 'owner', 'platf', 'round', 'other', 'plus', 'fuel', 'cash')),
             '金额、吨位、车次要填数字'),
            (not (s.get('cash') or 0) and not (s.get('fuel') or 0) and not ded, '注意：现金实收、消费金额、扣款都没填'),
            (num(s['settle']) is not None and abs(s['settle'] - (s.get('cash') or 0) - (s.get('fuel') or 0)) > 0.005,
             '注意：结算金额≠消费金额＋现金实收（提现没提完？）'),
            (s['pool'] and s['obj_i'] > 0 and s['du'] and bool(later),
             '注意：日期比上面同一个结算对象的收款早（没填批次的收款按行的先后分到车次，最好按日期往下记）'),
            (bool(s['code']) and not s['bt'], '（统计表没有填这个结算批次的车次：这笔按先后分到车次）'),
        ]
        s['tip'] = next((t for c, t in tips if c), '')
        s['err'] = 1 if s['tip'] and not s['tip'].startswith('注意') and not s['tip'].startswith('（') else 0
    # drivers in order of first appearance
    drv = []
    for x in T:
        if x['drv'] and x['drv'] not in drv:
            drv.append(x['drv'])
    # ---- 每日费用登记
    F = []
    for i, row in enumerate(data['fy']):
        f = dict(row)
        f['du'] = dparse(row['date'])
        p = tr(row['plate'])
        f['plate_i'] = plates.index(p) + 1 if p in plates else 0
        f['ym'] = f['du'].year * 100 + f['du'].month if f['du'] else 0
        tt = [x for x in T if x['du'] == f['du'] and tr(x['plate']) == p] if f['du'] else []
        f['trip'] = 1 if tt else 0
        f['drv'] = row.get('driver') or (tt[0]['drv'] if tt else main.get(p, '') if f['plate_i'] else '')
        f['state'] = row.get('state') or '正常'
        f['total'] = sum(num(row.get(k)) or 0 for k in ('fuel', 'toll', 'park', 'repair', 'fine', 'misc'))
        f['rn'] = i + 1
        tips = [
            (not f['du'], '日期没填或认不出来（写成 26.10.28 或 2026-10-28）'),
            (not p, '车辆号牌没填'),
            (any(nonnum(row.get(k)) for k in ('fuel', 'toll', 'park', 'repair', 'fine', 'misc', 'km')), '金额、里程要填数字'),
            (f['state'] not in ('正常', '故障维修', '停用'), '车辆状态要选正常、故障维修、停用'),
            (f['plate_i'] == 0, '注意：车辆号牌不在【基础资料】车辆'),
            (not f['trip'], '（这辆车这一天没有趟次：每日流水在那一天最后单独一行）'),
        ]
        f['tip'] = next((t for c, t in tips if c), '')
        f['err'] = 1 if f['tip'] and not f['tip'].startswith('注意') and not f['tip'].startswith('（') else 0
        F.append(f)
    out['fy'] = F
    # ---- 首页 selections
    last = max((x['du'] for x in T if x['du']), default=None)
    ref = last or TODAY
    hv = view['home']
    year = hv.get('B', ref.year)
    month = hv.get('D', ref.month if year == ref.year else 12)
    ym = year * 100 + month
    m0 = dt.date(year, month, 1)
    m1 = (dt.date(year + (month == 12), month % 12 + 1, 1) - dt.timedelta(days=1))
    p0, p1 = hv.get('F', m0), hv.get('H', m1)
    out['sel'] = dict(year=year, month=month, p0=p0, p1=p1)
    xym = lambda x: x['du'].year * 100 + x['du'].month if x['du'] else 0
    # ---- 每日流水明细
    mt = [x for x in T if x['own'] and xym(x) == ym]
    solo = [f for f in F if f['ym'] == ym and not f['trip']]
    ls = []
    for d in range(1, 32):
        ls += [('t', x) for x in mt if x['du'].day == d]
        ls += [('f', f) for f in solo if f['du'].day == d]
    fysum = lambda d, pi, k: sum(num(f.get(k)) or 0 for f in F if f['du'] == d and f['plate_i'] == pi)
    rows = []
    for kind, x in ls:
        if kind == 't':
            vd = [f for f in F if f['du'] == x['du'] and f['plate_i'] == x['plate_i']] if x['fv'] else []
            cost = {k: (fysum(x['du'], x['plate_i'], k) or '') if x['fv'] else '' for k in ('fuel', 'toll', 'park', 'repair', 'fine', 'misc', 'km')}
            st = {'是': '·已结', '部分': '·部分结', '逾期未结': '·逾期未结', '': ''}.get(x['done'], '·未结')
            row = dict(A=x['du'], B=tr(x['plate']), C=x['drv'], D=x['route'], E=x['mat'], F=1, G=x['net'], H=x['rate'], I=x['amt'],
                       J=x['pay'] + st, K=x['wage'], L=x['loadfee'], M=x['unload'], N=cost['fuel'], O=cost['toll'], P=cost['park'],
                       Q=cost['repair'], R=cost['fine'], S=cost['misc'], V=cost['km'],
                       W=(vd[0]['state'] if vd else '正常'), X=(tr(x.get('note')) + (' ' + tr(vd[0].get('note')) if vd else '')).strip())
        else:
            row = dict(A=x['du'], B=tr(x['plate']), C=x['drv'], D='（当天没有趟次）', E='', F='', G='', H='', I='', J='', K='', L='', M='',
                       N=num(x.get('fuel')) or '', O=num(x.get('toll')) or '', P=num(x.get('park')) or '', Q=num(x.get('repair')) or '',
                       R=num(x.get('fine')) or '', S=num(x.get('misc')) or '', V=num(x.get('km')) or '', W=x['state'], X=tr(x.get('note')))
        row['T'] = sum(num(row[c]) or 0 for c in 'KLMNOPQRS')
        row['U'] = (num(row['I']) or 0) - row['T']
        rows.append(row)
    out['ls'] = rows
    # ---- 线路明细
    xv = view['xm']
    s0 = xv.get('start', p0)
    s1 = xv.get('end', p1)
    sr = route_i(xv['route']) if xv.get('route') else 0
    so = obj_i(xv['obj']) if xv.get('obj') else 0
    sp = xv.get('plate', '')
    grouped = xv.get('mode') != '按日期'
    pick = [x for x in T if x['du'] and s0 <= x['du'] <= s1 and (not sr or x['route_i'] == sr) and (not so or x['obj_i'] == so)
            and (not sp or tr(x['plate']) == sp)]
    xm = []
    if grouped:
        for k in list(range(1, len(xl_names) + 1)) + [NRT]:
            g = [x for x in pick if (x['route_i'] or NRT) == k]
            if not g:
                continue
            for n_, x in enumerate(g, 1):
                xm.append(('t', n_, x))
            nm_ = '（线路没认出来）' if k == NRT else xl_names[k - 1]
            xm.append(('s', nm_, g))
    else:
        xm = [('t', n_, x) for n_, x in enumerate(pick, 1)]
    out['xm'] = xm
    # ---- 线路汇总 (期起～期止)
    inp = lambda x: x['du'] and p0 <= x['du'] <= p1
    vds = {}
    for x in T:
        if x['own'] and inp(x):
            n_own = sum(1 for y in T if y['du'] == x['du'] and y['plate_i'] == x['plate_i'] and y['own'])
            vds[x['rn']] = fysum(x['du'], x['plate_i'], 'total_') if False else sum(f['total'] for f in F if f['du'] == x['du'] and f['plate_i'] == x['plate_i']) / max(1, n_own)
    xh = []
    for k in list(range(1, len(xl_names) + 1)) + [NRT]:
        if k <= len(xl_names) and first_row[xl_names[k - 1]] != k - 1:
            continue
        g = [x for x in T if inp(x) and ((x['route_i'] == k) if k <= len(xl_names) else (x['route_i'] == 0))]
        if not g:
            continue
        S_ = lambda key, own=False, cond=lambda x: True: sum(num(x[key]) or 0 for x in g if (x['own'] or not own) and cond(x))
        odc = lambda x: isinstance(x['duedate'], dt.date) and x['duedate'] < TODAY
        rt = rset.get(xl_names[k - 1]) if k <= len(xl_names) else None
        xh.append(dict(B=('（线路没认出来）' if k == NRT else xl_names[k - 1]), C=(rt[3] if rt else ''), D=(rt[4] if rt else ''),
                       E=len(g), F=sum(1 for x in g if not x['own']), G=S_('net'), H=S_('amt'), I=S_('tons'), J=S_('due'),
                       K=S_('dedu'), L=S_('clr'), M=S_('got'), N=S_('due') - S_('clr'), O=S_('due', cond=odc) - S_('clr', cond=odc),
                       P=S_('wage', True), Q=S_('loadfee', True), R=S_('unload', True), S=sum(vds.get(x['rn'], 0) for x in g),
                       T=S_('amt', True) - S_('wage', True) - S_('loadfee', True) - S_('unload', True) - sum(vds.get(x['rn'], 0) for x in g)))
    out['xh'] = xh
    # ---- 运费结算表
    jsb = []
    for j in list(range(1, len(objs) + 1)) + [None]:
        if j:
            tt = [x for x in T if x['obj_i'] == j]
            rr = [s for s in S if s['obj_i'] == j]
            name = objs[j - 1]
        else:
            tt = [x for x in T if x['obj_i'] == 0]
            rr = [s for s in S if s['obj_i'] == 0]
            name = '（结算对象认不出来）'
        act = any(x['du'] and x['du'] <= p1 for x in tt) or any(s['du'] and s['du'] <= p1 for s in rr)
        if not act:
            continue
        due_ = lambda cond: sum(x['due'] for x in tt if isinstance(x['due'], float) and x['du'] and cond(x))
        sm = lambda key, cond: sum((s.get(key) or 0) if key not in ('deduct', 'done') else s[key] for s in rr if s['du'] and cond(s))
        b0 = due_(lambda x: x['du'] < p0) - sm('done', lambda s: s['du'] < p0)
        inper = lambda o: p0 <= o['du'] <= p1
        od = lambda x: x['du'] <= p1 and isinstance(x['duedate'], dt.date) and x['duedate'] < TODAY
        nd = lambda x: x['du'] <= p1 and isinstance(x['duedate'], dt.date) and x['duedate'] >= TODAY
        opn = [x['du'] for x in tt if x['opn'] and x['du'] and x['du'] <= p1]
        lr = [s['du'] for s in rr if s['du'] and s['du'] <= p1]
        jsb.append(dict(B=name, C=(otype.get(name, '') if j else ''), E=b0, F=sum(1 for x in tt if x['du'] and inper(x)),
                        G=sum(num(x['tons']) or 0 for x in tt if x['du'] and inper(x)), H=due_(inper), I=sm('cash', inper),
                        J=sm('fuel', inper), K=sm('deduct', inper), L=sm('plus', inper), M=sm('done', inper),
                        N=b0 + due_(inper) - sm('done', inper),
                        O=due_(od) - sum(x['clr'] for x in tt if isinstance(x['due'], float) and x['du'] and od(x)),
                        P=due_(nd) - sum(x['clr'] for x in tt if isinstance(x['due'], float) and x['du'] and nd(x)),
                        Q=(min(opn) if opn else ''), R=(max(lr) if lr else '')))
    out['jsb'] = jsb
    # ---- 实收统计
    sym = lambda s: s['du'].year * 100 + s['du'].month if s['du'] else 0
    months = []
    for m in range(1, 13):
        k = year * 100 + m
        me = dt.date(year + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)
        tm = [x for x in T if xym(x) == k]
        sm_ = [s for s in S if sym(s) == k]
        e = sum(s.get('cash') or 0 for s in sm_)
        f_ = sum(s.get('fuel') or 0 for s in sm_)
        months.append(dict(B=sum(num(x['amt']) or 0 for x in tm), C=sum(num(x['due']) or 0 for x in tm), D=sum(x['dedu'] for x in tm),
                           E=e, F=f_, G=e + f_, H=sum(s['deduct'] for s in sm_), I=sum(s.get('plus') or 0 for s in sm_),
                           J=sum(s['done'] for s in sm_),
                           K=sum(num(x['due']) or 0 for x in T if x['du'] and x['du'] <= me) - sum(s['done'] for s in S if s['du'] and s['du'] <= me),
                           L=sum(num(x['amt']) or 0 for x in tm) - e - f_))
    out['sst_m'] = months
    ya = []
    for j in list(range(1, len(objs) + 1)) + [None]:
        rr = [s for s in S if s['obj_i'] == (j or 0) and s['du'] and s['du'].year == year]
        if not rr:
            continue
        ya.append(dict(B=objs[j - 1] if j else '（结算对象认不出来）',
                       **{f'm{m}': sum((s.get('cash') or 0) + (s.get('fuel') or 0) for s in rr if s['du'].month == m) for m in range(1, 13)},
                       Q=sum(s['deduct'] for s in rr), R=sum(s['done'] for s in rr)))
    out['sst_a'] = ya
    out['sst_c'] = [s for s in S if sym(s) == ym]
    # ---- 月度汇总表
    yh = []
    for m in range(1, 13):
        k = year * 100 + m
        me = dt.date(year + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)
        tm = [x for x in T if xym(x) == k and x['own']]
        fm = [f for f in F if f['ym'] == k]
        fs = lambda key: sum(num(f.get(key)) or 0 for f in fm)
        B = sum(num(x['amt']) or 0 for x in tm)
        C = sum(num(x['wage']) or 0 for x in tm)
        D = sum((num(x['loadfee']) or 0) + (num(x['unload']) or 0) for x in tm)
        E, F_ = fs('fuel'), fs('toll')
        G = fs('park') + fs('repair') + fs('fine') + fs('misc')
        H = C + D + E + F_ + G
        veh = {x['plate_i'] for x in tm}
        yh.append(dict(B=B, C=C, D=D, E=E, F=F_, G=G, H=H, I=B - H, J=len(tm), K=sum(num(x['net']) or 0 for x in tm), L=fs('km'),
                       M=len(veh), N=((B - H) / len(veh)) if veh else '', O=sum(num(x['due']) or 0 for x in T if xym(x) == k),
                       P=sum((s.get('cash') or 0) + (s.get('fuel') or 0) for s in S if sym(s) == k),
                       Q=sum(num(x['due']) or 0 for x in T if x['du'] and x['du'] <= me) - sum(s['done'] for s in S if s['du'] and s['du'] <= me)))
    out['yh'] = yh
    # ---- 单车月度汇总表
    dc = []
    seen = set()
    for v in VEHICLES:
        if v[0] in seen or v[2] == '外协':
            continue
        seen.add(v[0])
        vi = plates.index(v[0]) + 1
        tm = [x for x in T if x['plate_i'] == vi and xym(x) == ym]
        fm = [f for f in F if f['plate_i'] == vi and f['ym'] == ym]
        fs = lambda key: sum(num(f.get(key)) or 0 for f in fm)
        bad = [f for f in fm if f['state'] in ('故障维修', '停用')]
        if bad:
            kind = '停用' if any(f['state'] == '停用' for f in bad) else '故障维修'
            last_ = max(f['du'] for f in bad)
            state = f'有{kind}（{last_.month}.{last_.day}）'
        else:
            state = v[4]
        wage = sum(num(x['wage']) or 0 for x in tm)
        lu = sum((num(x['loadfee']) or 0) + (num(x['unload']) or 0) for x in tm)
        amt = sum(num(x['amt']) or 0 for x in tm)
        cost = wage + lu + fs('fuel') + fs('toll') + fs('park') + fs('repair') + fs('fine') + fs('misc')
        grid = []
        for m in range(1, 13):
            k = year * 100 + m
            tg = [x for x in T if x['plate_i'] == vi and xym(x) == k]
            grid.append(sum((num(x['amt']) or 0) - (num(x['wage']) or 0) - (num(x['loadfee']) or 0) - (num(x['unload']) or 0) for x in tg)
                        - sum(f['total'] for f in F if f['plate_i'] == vi and f['ym'] == k))
        dc.append(dict(B=v[0], C=amt, D=wage, E=lu, F=fs('fuel'), G=fs('toll'), H=fs('park') + fs('repair') + fs('fine') + fs('misc'),
                       I=cost, J=amt - cost, K=len(tm), L=sum(num(x['net']) or 0 for x in tm), M=fs('km'),
                       N=sum(x['fv'] for x in tm), O=state, P=v[6], grid=grid))
    out['dc'] = dc
    # ---- 司机工资汇总
    gz = []
    for name in drv:
        tm = [x for x in T if x['drv'] == name and xym(x) == ym and x['own']]
        if not tm:
            continue
        days = {x['du'] for x in tm}
        gz.append(dict(B=name, C=tr(tm[0]['plate']), D=len(days), E=len(tm), F=sum(num(x['net']) or 0 for x in tm),
                       G=sum(num(x['wage']) or 0 for x in tm)))
    out['gz'] = gz
    return out


# ============================================================================== compare
def check_entry(m, exp, tag):
    Y = m[YS]
    for x in exp['trips']:
        r = x['rn']
        g = lambda k: Y[f'{YSc[k]}{r}'].value
        for k, want in (('net', x['net']), ('rate', x['rate']), ('driver', x['drv']), ('mat', x['mat']), ('pay', x['pay']),
                        ('tons', x['tons']), ('srate', x['srate']), ('route', x['route']), ('obj', x['obj']), ('dedu', x['dedu']),
                        ('wage', x['wage']), ('loadfee', x['loadfee']), ('unload', x['unload']), ('due', x['due']),
                        ('diff', x['diff']), ('amt', x['amt']), ('duedate', x['duedate']), ('clr', x['clr']), ('got', x['got']),
                        ('gap', x['gap']), ('done', x['done']), ('sdate', x['sdate']), ('voucher', x['voucher']),
                        ('gapnote', x['gapnote']), ('fv', x['fv']), ('opn', x['opn']), ('rec', x['rec']), ('obj_i', x['obj_i']),
                        ('bj', x['bj']), ('tip', x['tip']), ('err', x['err'])):
            ok(same(g(k), want), f'{tag} 统计表第{r}行 {k}', g(k), want)
    S = m[SS]
    for s in exp['ss']:
        r = R0 + s['rn'] - 1
        g = lambda k: S[f'{SSc[k]}{r}'].value
        for k, want in (('settle', s['settle']), ('done', s['done']), ('pool', s['pool']), ('bdue', s['bdue']),
                        ('bdone', s['bdone']), ('bcash', s['bcash']), ('pcum', s['pcum']), ('obj_i', s['obj_i']),
                        ('tip', s['tip']), ('err', s['err'])):
            ok(same(g(k), want), f'{tag} 实收登记第{r}行 {k}', g(k), want)
    F = m[FY]
    for f in exp['fy']:
        r = R0 + f['rn'] - 1
        g = lambda k: F[f'{FYc[k]}{r}'].value
        for k, want in (('driver', f['drv']), ('state', f['state']), ('total', f['total']), ('trip', f['trip']), ('tip', f['tip']),
                        ('err', f['err'])):
            ok(same(g(k), want), f'{tag} 费用登记第{r}行 {k}', g(k), want)


def check_reports(m, exp, tag):
    L = m[LS]
    ls0 = report86.LS0
    for i, row in enumerate(exp['ls']):
        for c, want in row.items():
            got = L[f'{c}{ls0 + i}'].value
            if c == 'A':
                ok(same(got, want), f'{tag} 每日流水第{ls0 + i}行 {c}', got, want)
            elif isinstance(want, (int, float)):
                ok(same(got, want) or (want == 0 and got in (None, '')), f'{tag} 每日流水第{ls0 + i}行 {c}', got, want)
            else:
                ok(same(got, want), f'{tag} 每日流水第{ls0 + i}行 {c}', got, want)
    ok(L[f'A{ls0 + len(exp["ls"])}'].value in (None, ''), f'{tag} 每日流水多出来的行', L[f'A{ls0 + len(exp["ls"])}'].value, '')
    for c in 'GIKLMNOPQRSTU':
        want = sum(num(r_[c]) or 0 for r_ in exp['ls'])
        ok(same(L[f'{c}4'].value, want), f'{tag} 每日流水合计 {c}', L[f'{c}4'].value, want)
    X = m[XM]
    x0 = report86.XM0
    for i, item in enumerate(exp['xm']):
        r = x0 + i
        if item[0] == 't':
            _, n_, x = item
            for c, want in (('A', n_), ('B', x['du']), ('C', tr(x['plate'])), ('F', x['net']), ('J', x['amt']), ('L', tr(x['src'])),
                            ('P', x['pay']), ('Q', x['tons']), ('S', x['due']), ('T', x['got']), ('U', x['gap']), ('V', x['done']),
                            ('X', tr(x.get('batch'))), ('Y', x['route'])):
                ok(same(X[f'{c}{r}'].value, want), f'{tag} 线路明细第{r}行 {c}', X[f'{c}{r}'].value, want)
        else:
            _, name, g = item
            ok(X[f'A{r}'].value == '小计', f'{tag} 线路明细第{r}行 小计', X[f'A{r}'].value, '小计')
            ok(same(X[f'L{r}'].value, f'{name}（{len(g)}车）'), f'{tag} 线路明细第{r}行 线路', X[f'L{r}'].value, name)
            for c, key in (('F', 'net'), ('J', 'amt'), ('Q', 'tons'), ('S', 'due'), ('T', 'got'), ('U', 'gap')):
                want = sum(num(x[key]) or 0 for x in g)
                ok(same(X[f'{c}{r}'].value, want), f'{tag} 线路明细第{r}行 小计{c}', X[f'{c}{r}'].value, want)
    ok(X[f'A{x0 + len(exp["xm"])}'].value in (None, ''), f'{tag} 线路明细多出来的行', X[f'A{x0 + len(exp["xm"])}'].value, '')
    ntrip = sum(1 for it in exp['xm'] if it[0] == 't')
    ok(same(X['B6'].value, f'{ntrip}车'), f'{tag} 线路明细合计车数', X['B6'].value, ntrip)
    H = m[XH]
    for i, row in enumerate(exp['xh']):
        for c, want in row.items():
            ok(same(H[f'{c}{7 + i}'].value, want) or (want == '' and H[f'{c}{7 + i}'].value in (None, '')),
               f'{tag} 线路汇总第{7 + i}行 {c}', H[f'{c}{7 + i}'].value, want)
    ok(H[f'B{7 + len(exp["xh"])}'].value in (None, ''), f'{tag} 线路汇总多出来的行', H[f'B{7 + len(exp["xh"])}'].value, '')
    J = m[JSB]
    j0 = report86.ROWS['jsb']['list0'] if 'jsb' in report86.ROWS else 9
    for i, row in enumerate(exp['jsb']):
        for c, want in row.items():
            got = J[f'{c}{j0 + i}'].value
            ok(same(got, want) or (want == '' and got in (None, '')), f'{tag} 运费结算表第{j0 + i}行 {c}', got, want)
    for c in 'EFGHIJKLMNOP':
        want = sum(row[c] for row in exp['jsb'])
        ok(same(J[f'{c}6'].value, want), f'{tag} 运费结算表合计 {c}', J[f'{c}6'].value, want)
        want = sum(row[c] for row in exp['jsb'] if row['C'] == '平台')
        ok(same(J[f'{c}7'].value, want), f'{tag} 运费结算表线上 {c}', J[f'{c}7'].value, want)
    T_ = m[SST]
    for i, row in enumerate(exp['sst_m']):
        for c, want in row.items():
            ok(same(T_[f'{c}{6 + i}'].value, want), f'{tag} 实收统计{i + 1}月 {c}', T_[f'{c}{6 + i}'].value, want)
    a0 = report86.ROWS['sst']['obj0']
    for i, row in enumerate(exp['sst_a']):
        r = a0 + i
        ok(same(T_[f'B{r}'].value, row['B']), f'{tag} 实收统计对象第{r}行', T_[f'B{r}'].value, row['B'])
        for m_ in range(1, 13):
            c = chr(ord('C') + m_)
            ok(same(T_[f'{c}{r}'].value, row[f'm{m_}']), f'{tag} 实收统计对象第{r}行 {m_}月', T_[f'{c}{r}'].value, row[f'm{m_}'])
        ok(same(T_[f'Q{r}'].value, row['Q']), f'{tag} 实收统计对象第{r}行 扣款', T_[f'Q{r}'].value, row['Q'])
        ok(same(T_[f'R{r}'].value, row['R']), f'{tag} 实收统计对象第{r}行 结清', T_[f'R{r}'].value, row['R'])
    c0 = report86.ROWS['sst']['rec0']
    for i, s in enumerate(exp['sst_c']):
        r = c0 + i
        for c, want in (('B', s['du']), ('C', tr(s.get('obj'))), ('I', s.get('gross') or ''), ('N', s.get('cash') or '')):
            got = T_[f'{c}{r}'].value
            ok(same(got, want) or (want == '' and got in (None, '', 0)), f'{tag} 本月收款第{r}行 {c}', got, want)
    ok(T_[f'B{c0 + len(exp["sst_c"])}'].value in (None, ''), f'{tag} 本月收款多出来的行', T_[f'B{c0 + len(exp["sst_c"])}'].value, '')
    Yh = m[YH]
    for i, row in enumerate(exp['yh']):
        for c, want in row.items():
            ok(same(Yh[f'{c}{6 + i}'].value, want) or (want == '' and Yh[f'{c}{6 + i}'].value in (None, '')),
               f'{tag} 月度汇总{i + 1}月 {c}', Yh[f'{c}{6 + i}'].value, want)
    D = m[DC]
    g0 = report86.ROWS['dc']['grid0']
    for i, row in enumerate(exp['dc']):
        for c, want in row.items():
            if c == 'grid':
                for m_, v in enumerate(want, 1):
                    got = D.cell(g0 + i, 2 + m_).value
                    ok(same(got, v), f'{tag} 单车全年第{g0 + i}行 {m_}月', got, v)
                continue
            got = D[f'{c}{7 + i}'].value
            ok(same(got, want) or (want in ('', None) and got in (None, '')), f'{tag} 单车第{7 + i}行 {c}', got, want)
    G = m[GZ]
    for i, row in enumerate(exp['gz']):
        for c, want in row.items():
            ok(same(G[f'{c}{7 + i}'].value, want), f'{tag} 司机工资第{7 + i}行 {c}', G[f'{c}{7 + i}'].value, want)
    ok(G[f'B{7 + len(exp["gz"])}'].value in (None, ''), f'{tag} 司机工资多出来的行', G[f'B{7 + len(exp["gz"])}'].value, '')
    Hm = m[HOME]
    left = {8: sum(1 for x in exp['trips'] if x['own'] and x['du'] and x['du'].year * 100 + x['du'].month == exp['sel']['year'] * 100 + exp['sel']['month'])}
    ok(same(Hm['B8'].value, left[8]), f'{tag} 首页趟次', Hm['B8'].value, left[8])
    ok(same(Hm['F12'].value, sum(r_['N'] for r_ in exp['jsb'])), f'{tag} 首页期末未收', Hm['F12'].value, sum(r_['N'] for r_ in exp['jsb']))
    a0 = report86.ROWS['home']['alerts']
    T = exp['trips']
    od = [x for x in T if x['opn'] and isinstance(x['duedate'], dt.date) and x['duedate'] < TODAY]
    for n_, want in enumerate([sum(x['err'] for x in T), sum(1 for x in T if x['route_i'] == 0),
                               sum(1 for x in T if x['rate'] == ''), len(od), sum(f['err'] for f in exp['fy']),
                               sum(s_['err'] for s_ in exp['ss'])]):
        ok(same(Hm[f'B{a0 + n_}'].value, want), f'{tag} 首页提示第{a0 + n_}行', Hm[f'B{a0 + n_}'].value, want)
    want = sum((x['due'] if isinstance(x['due'], float) else 0) - x['clr'] for x in od)
    ok(same(Hm[f'C{a0 + 3}'].value, want), f'{tag} 首页逾期金额', Hm[f'C{a0 + 3}'].value, want)


def run(recalc, outdir, clean, reuse):
    data = make(clean)
    fill_amounts(data)
    if reuse:                                   # row positions of the report sheets (report86.ROWS) come from building it
        from openpyxl import Workbook
        report86.build_report(Workbook(), ext=False)
    for n_, view in enumerate(VIEWS):
        path = os.path.join(outdir, f'_test86_view{n_ + 1}.xlsx')
        if not reuse:
            info = build86.recalc_merged(path, recalc, lambda wb: fill(wb, data), fill_view(view))
            print(view['name'], 'recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  info.get('error_summary') or '')
            ok(info.get('total_errors') == 0, f'{view["name"]} 公式错误', info.get('total_errors'), 0)
        m = load_workbook(path, data_only=True)
        exp = model(data, view)
        if n_ == 0:
            check_entry(m, exp, view['name'])
        check_reports(m, exp, view['name'])
        print(view['name'], dict(CHECKS))
    return data


if __name__ == '__main__':
    recalc, outdir = sys.argv[1], sys.argv[2]
    flags = set(sys.argv[3:])
    os.makedirs(outdir, exist_ok=True)
    data = run(recalc, outdir, '--clean' in flags, '--reuse' in flags)
    for f in FAILS[:60]:
        print('  ✘', f)
    print(f'共 {sum(CHECKS.values())} 项：ok {CHECKS["ok"]}，不对 {CHECKS["fail"]}')
    if '--pair' in flags:
        build86.main(outdir, recalc, None, lambda wb: fill(wb, data), fill_view(dict(home=dict(B=2026, D=10), xm={})))
    sys.exit(1 if CHECKS['fail'] else 0)
