"""示范版资料的共用产生器（04 化妆品、05 白糖、06 注塑、07 砂石）：模拟一家小工厂半年的帐：每周一看原料、包材够不够两个礼拜用，
不够就向供应商进货（月底对账开票，下个月 10 号付）；按生产计划一批一批做（每批领料按配方、产出入成品仓，有的一批出几个产品）；
卖给客户（按账期收钱，有的每月开票）；每个月付工资、水电、维修（制造费用）这些；月底盘点、退料。
每个行业的 demo_<行业>.py 给一个 SPEC（见下面 make() 的说明），book() 照 ind_<行业>.py 的 CFG 组成录入本的资料。"""
import math
import random
import zlib
import datetime as dt_
from dfill import *


def _amt(rnd, spec, m):
    if isinstance(spec, dict):
        return spec.get(m, spec.get(0, 0))
    if isinstance(spec, tuple):
        lo, hi = spec[0], spec[1]
        step = spec[2] if len(spec) > 2 else 0.01
        return round(round(rnd.uniform(lo, hi) / step) * step, 2)
    return spec


def make(S):
    """S keys:
    open, end, seed; locs (list of locations); accounts [(name, co, type, opening)];
    items [(code, name, spec, unit, cat, kind, coef, q0 per location (tuple), cost, sell, safe, dec, pack)];
    home {kind: location}: where 原料、包材、产品、商品 are kept;
    supplier {material code: supplier}; sup_inv {supplier: (票种, 税率) or None}; pay_cat (付款类别); pay_day (下个月几号付);
    plan [dict(days={weekday,...}, base=(lo, hi, step), out=[(code, ratio)], mats={code: per base unit}, prefix=批次前缀, note=)];
    buy_days {weekday} (默认星期一), cover (够用几天);
    sales [dict(unit, ch, days={weekday} or md={day,...} or every=n, items=[codes], k=, qty=(lo,hi,step), pf=(lo,hi), pay=days, acc=,
                inv=True (月底开票), fee=rate (平台扣的, 月底费用登记), cat=收款类别, memo=)];
    monthly [(day, acc, cat, amount spec, memo, prev_month)]; once [(date, acc, amount, cat, unit, memo, extra dict)];
    bills [(类别, 欠谁, amount spec, 下个月几号付, 账户, 摘要)] 每月账单（月底记费用登记，下个月付）; bill_pay_cat;
    sweeps {acc: keep} (每周一多的存到 sweep_to); sweep_to; cash_floor (acc, floor, amount);
    loss [(code, location, ratio)] 月底盘亏; ret [(code, ratio)] 月底退料（本月领料的几成）; zc, qc, fy, tz (直接用的列)"""
    rnd = random.Random(S['seed'])
    OPEN, END = S['open'], S['end']
    locs = S['locs']
    it = {x[0]: x for x in S['items']}
    st = {(x[0], loc): q for x in S['items'] for loc, q in zip(locs, x[7])}
    home = lambda code: S.get('home_item', {}).get(code) or S['home'][it[code][5]]
    bal = {a[0]: a[3] for a in S['accounts']}
    xs, cg, kt, zj, fy, tz, fp, sc = [], [], [], [], [], [], [], []
    month_buy = {}                                   # supplier -> purchases this month
    month_sale = {}                                  # customer -> invoiced sales this month
    month_fee = {}                                   # customer -> platform fee this month
    month_issue = {}                                 # material -> issued this month
    due = []
    rq = lambda q, code: round(q, it[code][11]) if it[code][11] > 0 else int(round(q))

    def cash(day, acc, amt, cat=None, unit=None, memo=None, bmon=None, peer=None, asset=None, no=None):
        amt = round(amt, 2)
        if amt == 0:
            return
        row = dict(date=day, acc=acc, memo=memo, no=no)
        if unit:
            row['unit'] = unit
        row['inc' if amt > 0 else 'exp'] = abs(amt)
        for k, v in (('cat', cat), ('bmon', bmon), ('peer', peer), ('asset', asset)):
            if v:
                row[k] = v
        zj.append(row)
        bal[acc] += amt
        if peer:
            bal[peer] -= amt

    stt = S['settings']

    def buy(day, unit, code, qty, price, no=None):
        loc = home(code)
        row = dict(date=day, unit=unit, item=code, qty=qty, price=price, no=no)
        if loc != stt.get('loc_buy', locs[0]):
            row['loc'] = loc
        cg.append(row)
        st[(code, loc)] += qty
        amt = xr(qty * price)
        month_buy[unit] = month_buy.get(unit, 0) + amt
        return amt

    def sale(day, s, code, qty, price, no=None):
        loc = home(code)
        qty = min(qty, st[(code, loc)])
        if qty <= 0:
            return 0
        qty = rq(qty, code)
        if qty <= 0:
            return 0
        row = dict(date=day, ch=s['ch'], item=code, qty=qty, price=price, no=no)
        if s.get('unit'):
            row['unit'] = s['unit']
        if s.get('inv'):
            row['inv'] = '是'
        xs.append(row)
        st[(code, loc)] -= qty
        return xr(qty * price)

    def sc_row(day, typ, code, qty, batch, memo=None):
        row = dict(date=day, type=typ, item=code, qty=qty, batch=batch)
        dflt = stt.get('loc_out', locs[0]) if typ == '产出' else stt.get('loc_mat', locs[0])
        if home(code) != dflt:
            row['loc'] = home(code)
        if memo:
            row['memo'] = memo
        sc.append(row)

    def produce(day, p, k):
        lo, hi, step = p['base']
        base = round(rnd.uniform(lo, hi) / step) * step
        can = min((st[(m, home(m))] / per for m, per in p['mats'].items() if per > 0), default=base)
        if can < base:
            base = math.floor(can / step) * step
        if base < lo * 0.5:
            return
        batch = f'{p["prefix"]}{day:%y%m%d}{k}'
        for m, per in p['mats'].items():
            q = rq(base * per, m)
            if it[m][11] == 0:
                q = int(math.ceil(base * per - 1e-9))
            q = min(q, st[(m, home(m))])
            if q <= 0:
                continue
            sc_row(day, '领料', m, q, batch)
            st[(m, home(m))] -= q
            month_issue[m] = month_issue.get(m, 0) + q
        for code, ratio in p['out']:
            if isinstance(ratio, tuple):             # a yield that changes from batch to batch
                ratio = rnd.uniform(*ratio)
            q = rq(base * ratio, code)
            if q <= 0:
                continue
            sc_row(day, '产出', code, q, batch, p.get('note'))
            st[(code, home(code))] += q

    def daily_need(m):
        tot = 0
        for p in S['plan']:
            per = p['mats'].get(m, 0)
            if per:
                lo, hi, step = p['base']
                tot += (lo + hi) / 2 * per * len(p['days']) / 7
        return tot

    day = OPEN
    while day <= END:
        y, m, dd = day.year, day.month, day.day
        wd = day.weekday()
        nxt = lambda n: day + dt_.timedelta(days=n)
        last = nxt(1).month != m
        # ---- 进货：够不够 cover 天用
        if wd in S.get('buy_days', {0}):
            for code, sup in S['supplier'].items():
                need = daily_need(code) * S.get('cover', 14) + it[code][10]
                have = st[(code, home(code))]
                if have < need * 0.7:
                    pack = it[code][12] or 1
                    q = math.ceil((need - have) / pack) * pack
                    q = round(q, 3)
                    pr = round(it[code][8] * rnd.uniform(0.97, 1.03), 4 if it[code][8] < 1 else 2)
                    buy(day, sup, code, q, pr, no=f'CG{day:%m%d}')
        # ---- 生产
        for k, p in enumerate(S['plan'], 1):
            if wd in p['days']:
                produce(day, p, k)
        # ---- 销售
        for s in S['sales']:
            if s.get('months') and m not in s['months']:
                continue
            hit = (wd in s['days']) if 'days' in s else ((dd in s['md']) if 'md' in s else (day - OPEN).days % s['every'] == 0)
            if not hit:
                continue
            tot = 0
            for code in rnd.sample(s['items'], min(s.get('k', 1), len(s['items']))):
                lo, hi, step = s['qty']
                q = round(rnd.uniform(lo, hi) / step) * step
                pr = round(it[code][9] * rnd.uniform(*s.get('pf', (1, 1))), 2)
                tot += sale(day, s, code, q, pr, no=f'{s.get("no", "XS")}{day:%m%d}')
            if tot:
                if s.get('cash'):
                    cash(day, s['acc'], tot, s.get('cat', '销售收款'), s.get('unit'), s.get('memo', '销售收款'))
                else:
                    if s.get('inv'):
                        ms = month_sale.setdefault(s['unit'], [0, s])
                        ms[0] += tot
                    if s.get('fee'):
                        month_fee[s['unit']] = month_fee.get(s['unit'], 0) + round(tot * s['fee'], 2)
                    if not s.get('inv'):
                        amt = round(tot * (1 - s.get('fee', 0)), 2)
                        pay = nxt(s['pay'])
                        due.append((pay if pay <= END else None, s['unit'], amt, s['acc'], s.get('cat', '销售收款')))
        # ---- 月底：开票、对账、盘点、退料、平台服务费
        if last:
            for sup, tot in sorted(month_buy.items()):
                tot = round(tot, 2)
                if tot <= 0:
                    continue
                kind = S['sup_inv'].get(sup)
                if kind:
                    rate = kind[1]
                    fp.append(dict(date=day, dir='收到', unit=sup, no=f'{zlib.crc32(sup.encode()) % 9000 + 1000}{m:02d}{dd:02d}', kind=kind[0],
                                   amt=round(tot / (1 + rate), 2), tax=round(tot - round(tot / (1 + rate), 2), 2)))
                pay = d(y + (m // 12), m % 12 + 1, S.get('pay_day', 10))
                due.append((pay if pay <= END else None, sup, -tot, S.get('pay_acc', S['accounts'][0][0]), S['pay_cat']))
            month_buy.clear()
            for cu, (tot, s) in sorted(month_sale.items()):
                tot = round(tot, 2)
                fp.append(dict(date=day, dir='开出', unit=cu, no=f'{zlib.crc32(cu.encode()) % 9000 + 1000}{m:02d}{dd:02d}', kind='数电专票',
                               amt=round(tot / 1.13, 2), tax=round(tot - round(tot / 1.13, 2), 2)))
                pay = nxt(s['pay'])                  # 开票的客户按月对账，开票以后按账期付整个月的
                due.append((pay if pay <= END else None, cu, round(tot * (1 - s.get('fee', 0)), 2), s['acc'], s.get('cat', '销售收款'),
                            f'{cu}{m}月货款'))
            month_sale.clear()
            for cu, fee in sorted(month_fee.items()):
                fy.append(dict(date=day, unit=cu, cat=S.get('fee_cat', '平台服务费'), amt=round(fee, 2), no=f'PT{m:02d}', memo=f'{m}月平台扣的服务费'))
            month_fee.clear()
            for code, loc, ratio in S.get('loss', []):
                q = rq(st[(code, loc)] * ratio, code)
                if q > 0:
                    kt.append(dict(date=day, type='盘亏', item=code, qty=q, lf=loc, memo='月底盘点'))
                    st[(code, loc)] -= q
            for code, loc, ratio, memo in S.get('scrap', []):     # 报损 (expired, broken)
                q = rq(st[(code, loc)] * ratio, code)
                if q > 0:
                    kt.append(dict(date=day, type='报损', item=code, qty=q, lf=loc, memo=memo))
                    st[(code, loc)] -= q
            for cat, unit, spec, pday, acc, memo in S.get('bills', []):
                a = _amt(rnd, spec, m)
                if a:
                    fy.append(dict(date=day, unit=unit, cat=cat, amt=a, no=f'ZD{day:%y%m}', memo=memo.format(m=m)))
                    kind = S['sup_inv'].get(unit)
                    if kind:                         # the bill comes with an invoice
                        fp.append(dict(date=day, dir='收到', unit=unit, no=f'{zlib.crc32((unit + str(day)).encode()) % 90000000 + 10000000}',
                                       kind=kind[0], amt=round(a / (1 + kind[1]), 2), tax=round(a - round(a / (1 + kind[1]), 2), 2)))
                    pay = d(y + (m // 12), m % 12 + 1, pday)
                    due.append((pay if pay <= END else None, unit, -a, acc, S.get('bill_pay_cat', '付欠的费用'), f'付{memo.format(m=m)}'))
            for code, ratio in S.get('ret', []):
                q = rq(month_issue.get(code, 0) * ratio, code)
                if q > 0:
                    sc_row(day, '退料', code, q, f'TL{day:%y%m}', '月底退回仓库')
                    st[(code, home(code))] += q
            month_issue.clear()
        # ---- 今天收付的钱
        for x in [x for x in due if x[0] == day]:
            pay, unit, amt, acc, cat = x[:5]
            cash(day, acc, amt, cat, unit, x[5] if len(x) > 5 else (f'{unit}货款' if amt > 0 else f'付{unit}货款'))
        due = [x for x in due if x[0] != day]
        # ---- 每月的费用
        for mday, acc, cat, spec, memo, prev in S['monthly']:
            if dd != mday:
                continue
            pm = d(y, m - 1, 1) if m > 1 else d(y - 1, 12, 1)
            if prev and pm < OPEN:
                continue
            a = _amt(rnd, spec, m)
            if a:
                cash(day, acc, -a, cat, None, memo.format(m=m, pm=pm.month), bmon=pm if prev else None)
        for x in S.get('once', []):
            if x[0] == day:
                dt0, acc, amt, cat, unit, memo = x[:6]
                kw = x[6] if len(x) > 6 else {}
                cash(day, acc, amt, cat, unit, memo, **kw)
        if wd == 0:
            for acc, keep in S.get('sweeps', {}).items():
                if bal[acc] - keep > 1000:
                    a = round(bal[acc] - keep, -2)
                    cash(day, acc, -a, None, None, f'{acc}存到{S["sweep_to"]}', peer=S['sweep_to'])
            if S.get('cash_floor'):
                acc, floor, amt = S['cash_floor']
                if bal[acc] < floor:
                    cash(day, S['sweep_to'], -amt, None, None, f'{S["sweep_to"]}取现备用', peer=acc)
        day = nxt(1)
    # the last month's wages are paid next month (after END): accrue them at the month end (月底计提) so that month is complete
    for mday, acc, cat, spec, memo, prev in S['monthly']:
        a = _amt(rnd, spec, END.month) if prev else 0
        if a:
            fy.append(dict(date=END, unit=WAGE_UNIT[0], cat=cat, amt=a, no=f'JT{END:%y%m}',
                           memo=memo.format(m=END.month, pm=END.month) + f'（计提，{(END + dt_.timedelta(days=1)).month}月{mday}日发）'))
    key = lambda r: r['date']
    for L in (fp, cg, fy):
        L.sort(key=key)
    return dict(xs=xs, cg=cg, kt=kt, zj=zj, fy=fy + list(S.get('fy', [])), tz=list(S.get('tz', [])), fp=fp, zc=list(S.get('zc', [])),
                qc=list(S.get('qc', [])), sc=sc, bal=bal, st=st)


WAGE_UNIT = ('全体员工', '员工', '否', None, None, None, None, None, None, None, None, '工资下个月发，月底计提的记在这里')


def book(S, CFG):
    D = make(S)
    units = list(S['units']) + ([WAGE_UNIT] if any(x[5] for x in S['monthly']) else [])
    rows = {k: D[k] for k in ('xs', 'cg', 'kt', 'zj', 'fy', 'tz', 'fp', 'zc', 'qc', 'sc')}
    for k in ('fy', 'tz'):
        rows[k] = sorted(rows[k], key=lambda r: r['date'])
    locs = S['locs']
    items = []
    for x in S['items']:
        row = dict(code=x[0], name=x[1], spec=x[2], unit=x[3], cat=x[4], kind=x[5], coef=x[6] if x[6] != 1 else None,
                   v0=round(sum(x[7]) * x[8], 2) or None, buy=x[8], sell=x[9] or None, safe=x[10] or None)
        for i, q in enumerate(x[7], 1):
            row[f'q0_{i}'] = q or None
        row.update(S.get('item_extra', {}).get(x[0], {}))
        items.append(row)
    return dict(
        settings=dict(S['settings']),
        companies=list(CFG['companies']),
        accounts=S['accounts'],
        categories=list(CFG['categories']),
        lists=dict(loc=list(locs), ch=[c for c, _ in CFG['channels']], chloc=[l_ for _, l_ in CFG['channels']],
                   icat=list(CFG['item_cats'])),
        units=[{k: v for k, v in zip(('name', 'type', 'inv', 'ch', 'term', 'ar0', 'ap0', 'or0', 'op0', 'ni0', 'nr0', 'note'), u)
                if v is not None and v != ''} for u in units],
        items=items,
        rows=rows,
    ), D


def audit(b, R):
    """the lowest balance of every account (row by row) and stock that went below 0: a demo book should have neither"""
    bal = {a[0]: (a[3] or 0) for a in b['accounts']}
    low = {}
    for r in b['rows']['zj']:
        v = (r.get('inc') or 0) - (r.get('exp') or 0)
        bal[r['acc']] += v
        if r.get('peer'):
            bal[r['peer']] -= v
        for a in (r['acc'], r.get('peer')):
            if a:
                low[a] = min(low.get(a, 0), bal[a])
    rows = {k: len(v) for k, v in b['rows'].items()}
    return dict(rows=rows, end={k: round(v) for k, v in bal.items()}, low={k: round(v) for k, v in low.items() if v < 0},
                neg_stock={k: v for k, v in R['st'].items() if v < -1e-9},
                revenue=round(sum(r['qty'] * r['price'] for r in b['rows']['xs'])),
                purchases=round(sum(r['qty'] * r['price'] for r in b['rows']['cg'])))
