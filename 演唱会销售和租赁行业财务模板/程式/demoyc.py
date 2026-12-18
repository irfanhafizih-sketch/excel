"""示范版的模拟资料（不是客户的账）：星汇应援文化有限公司，2026-07-01 开账，2026 年 7 月到 2027 年 2 月（跨年）。
卖应援棒、灯牌、手幅、应援 T 恤（销售板块），把应援棒、灯牌租给应援会和现场歌迷（租赁板块）；三个业务员、一个管理人员。
make() 返回 fillyc 用的 book。资料是一天一天模拟的（钱、库存都跟着走，账户、库存不会是负数）。"""
import datetime as dt
import random

D = dt.datetime
NAME = '星汇应援文化有限公司'
OPEN = D(2026, 7, 1)
END = D(2027, 2, 28)

ACCOUNTS = [('现金', '现金', 3000, '门店、演出现场收的现金'), ('公司银行', '银行', 120000, '对公账户'),
            ('微信收款', '微信', 0, '收款码'), ('支付宝收款', '支付宝', 0, '收款码'),
            ('老板个人卡', '个人卡', 0, '老板替公司付的、收的')]

# name, unit, price, rent, comp, rcost, q0, c0, cat
PRODUCTS = [('应援棒（标准款）', '支', 35, 15, 40, 16, 300, 16, '应援棒'),
            ('应援棒（定制款）', '支', 58, 25, 60, 28, 120, 28, '应援棒'),
            ('灯牌', '块', 88, 30, 90, 40, 60, 40, '灯牌'),
            ('手幅', '条', 25, None, None, 9, 200, 9, '周边'),
            ('应援T恤', '件', 99, None, None, 42, 80, 42, '周边'),
            ('电池（2节装）', '组', 8, None, None, 2.5, 500, 2.5, '配件')]
COST = {p[0]: p[5] for p in PRODUCTS}
PRICE = {p[0]: p[2] for p in PRODUCTS}
RENT = {p[0]: p[3] for p in PRODUCTS}
COMP = {p[0]: p[4] for p in PRODUCTS}

CUSTOMERS = ['星光应援会', '月影粉丝团', '华音演出公司', '北辰应援站']
SUPPLIERS = {'应援棒（标准款）': '义乌光彩电子厂', '应援棒（定制款）': '义乌光彩电子厂', '灯牌': '东莞灯牌厂', '手幅': '广州服饰厂',
             '应援T恤': '广州服饰厂', '电池（2节装）': '义乌光彩电子厂'}
OTHERS = [('仓库房东', '供应商', '仓库年租'), ('顺通物流', '供应商', '租赁物流月结'), ('农商银行', '其他', '经营贷款')]
EMPLOYEES = [dict(name='李娜', seg='销售', post='销售主管', base=4500, ssp=450, ssc=900, join=D(2025, 3, 1)),
             dict(name='王浩', seg='销售', post='业务员', base=3800, ssp=380, ssc=760, join=D(2025, 6, 1)),
             dict(name='陈雪', seg='租赁', post='租赁专员', base=3600, ssp=360, ssc=720, rr=0.05, join=D(2025, 9, 1)),
             dict(name='赵敏', seg='公共', post='出纳会计', base=5000, ssp=500, ssc=1000, join=D(2024, 11, 1))]
COMMISSION = {'base': ('销售额', '租金'), 'mode': ('超额累进', '固定比例'), 'rate': (None, 0.04),
              'tiers': ([(0, 0.03), (20000, 0.05), (50000, 0.07)], [])}

# 演唱会（日期、场次名）：每个月三场（第二、三、四个星期六）
TOURS = ['星光巡演', '回声巡演', '银河之夜', '月影巡演', '星辰演唱会', '北辰见面会', '夏日音乐节', '冬日星光']
CITIES = ['杭州站', '上海站', '南京站', '苏州站', '合肥站', '武汉站', '成都站', '长沙站']


def _events():
    out, k = [], 0
    m = D(2026, 7, 1)
    while m <= END:
        sats = [m + dt.timedelta(days=i) for i in range(31) if (m + dt.timedelta(days=i)).month == m.month
                and (m + dt.timedelta(days=i)).weekday() == 5]
        for d in sats[1:4]:
            out.append((d, f'{d.month}·{d.day} {TOURS[k % len(TOURS)]}·{CITIES[k % len(CITIES)]}'))
            k += 1
        m = D(m.year + (m.month == 12), m.month % 12 + 1, 1)
    return out


EVENTS = _events()


def _r2(x):
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(f'{x:.15g}').quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


def comm(B, mode, rate, tiers):
    if mode == '固定比例':
        return _r2(B * rate)
    if B <= 0:
        return _r2(B * tiers[0][1])
    tot = 0.0
    for i, (t, r) in enumerate(tiers):
        nxt = tiers[i + 1][0] if i + 1 < len(tiers) else B
        tot += r * max(0.0, min(B, nxt) - t)
    return _r2(tot)


def make(seed=20261218):
    rnd = random.Random(seed)
    zj, xs, zl, cg, tz, zc, fy, wt, gz, sg = [], [], [], [], [], [], [], [], [], []
    stock = {p[0]: p[6] for p in PRODUCTS}
    unit_cost = dict(COST)
    sales_by = {}                      # (emp, ym) -> 销售额
    rent_by = {}                       # (emp, ym) -> 租金
    ar = {c: 0.0 for c in CUSTOMERS}   # 赊账的客户
    ap = {s: 0.0 for s in set(SUPPLIERS.values())}
    ym = lambda d: (d.year, d.month)

    def pay(d, cat, amt, acct, memo='', party=None, emp=None, seg=None, peer=None, inc=False):
        row = {'date': d, 'cat': cat, 'acct': acct, ('inc' if inc else 'out'): _r2(amt)}
        if memo:
            row['memo'] = memo
        if party:
            row['party'] = party
        if emp:
            row['emp'] = emp
        if seg:
            row['seg'] = seg
        if peer:
            row['peer'] = peer
        zj.append(row)

    def buy(d, prod, qty):
        sup = SUPPLIERS[prod]
        price = round(COST[prod] * rnd.choice([1.0, 1.0, 1.05, 0.97]), 2)
        cg.append({'date': d, 'sup': sup, 'prod': prod, 'qty': qty, 'price': price})
        stock[prod] += qty
        ap[sup] += _r2(qty * price)

    sellers = ['李娜', '王浩']
    TZ_ROWS = [{'date': D(2026, 8, 31), 'prod': '应援棒（标准款）', 'kind': '盘亏', 'qty': 3, 'note': '月底盘点少了 3 支'},
               {'date': D(2026, 10, 3), 'prod': '手幅', 'kind': '赠送样品', 'qty': 20, 'note': '送给演出方的样品'},
               {'date': D(2026, 12, 5), 'prod': '应援T恤', 'kind': '领用自用', 'qty': 4, 'note': '员工工作服'},
               {'date': D(2027, 1, 31), 'prod': '电池（2节装）', 'kind': '报损', 'qty': 25, 'note': '受潮'}]
    NEED = {'应援棒（标准款）': 900, '应援棒（定制款）': 480, '灯牌': 170, '手幅': 620, '应援T恤': 260, '电池（2节装）': 820}
    retail_sale_items = ['应援棒（标准款）', '应援棒（定制款）', '灯牌', '手幅', '应援T恤', '电池（2节装）']
    month_first = D(2026, 7, 1)
    months = []
    m = month_first
    while m <= END:
        months.append(m)
        m = D(m.year + (m.month == 12), m.month % 12 + 1, 1)

    # ---------------------------------------------------------------- 开账前就有的资产
    zc.append({'name': '出租用应援棒（标准款）', 'cls': '租赁用品', 'prod': '应援棒（标准款）', 'date': D(2026, 3, 15), 'qty': 400,
               'cost': 6400, 'note': '开账前买的，拿去出租'})
    zc.append({'name': '展示架、收银机', 'cls': '设备', 'date': D(2026, 5, 10), 'cost': 3600})
    for mi_, mon in enumerate(months):
        y, mo = mon.year, mon.month
        last_day = (D(y + (mo == 12), mo % 12 + 1, 1) - dt.timedelta(days=1))
        # 月初补货（库存不够两场演出的量就进货）
        for prod, (_n, unit, *_x) in zip([p[0] for p in PRODUCTS], PRODUCTS):
            need = NEED[prod] + (80 if prod == '应援棒（定制款）' and (y, mo) == (2026, 9) else 0)
            if stock[prod] < need:
                buy(D(y, mo, 1), prod, (need - stock[prod]) // 10 * 10 + 10)
        for t in TZ_ROWS:
            if (t['date'].year, t['date'].month) == (y, mo):
                tz.append(dict(t))
                stock[t['prod']] -= t['qty']
        if (y, mo) == (2026, 9):
            zc.append({'name': '出租用应援棒（定制款）', 'cls': '租赁用品', 'prod': '应援棒（定制款）', 'src': '库存转入', 'date': D(2026, 9, 3),
                       'qty': 80, 'note': '从库存拿出来出租'})
            stock['应援棒（定制款）'] -= 80
        # 网店（每周一次，王浩负责）
        for wk in (6, 13, 20, 27):
            d = D(y, mo, wk)
            if d > END:
                continue
            tot = 0.0
            for prod in rnd.sample(['应援棒（定制款）', '灯牌', '手幅', '应援T恤'], 2):
                qty = min({'应援棒（定制款）': rnd.randint(10, 25), '灯牌': rnd.randint(4, 10), '手幅': rnd.randint(15, 35),
                           '应援T恤': rnd.randint(6, 14)}[prod], stock[prod] - 10)
                if qty <= 0:
                    continue
                stock[prod] -= qty
                amt = _r2(qty * PRICE[prod])
                xs.append({'date': d, 'event': '网店', 'emp': '王浩', 'prod': prod, 'qty': qty})
                sales_by[('王浩', ym(d))] = sales_by.get(('王浩', ym(d)), 0) + amt
                tot += amt
            if tot:
                pay(d, '收销售货款', tot, '微信收款', f'网店 {mo}月{wk}日 这一周', party='零售客户', inc=True)
        evs = [e for e in EVENTS if (e[0].year, e[0].month) == (y, mo)]
        for d, ev in evs:
            # ---------------------------------------------------------- 现场零售（每个业务员几个商品）
            cash_in = {'现金': 0.0, '微信收款': 0.0, '支付宝收款': 0.0}
            for emp in sellers:
                for prod in rnd.sample(retail_sale_items, 4):
                    qty = {'应援棒（标准款）': rnd.randint(110, 190), '应援棒（定制款）': rnd.randint(40, 75), '灯牌': rnd.randint(15, 30),
                           '手幅': rnd.randint(60, 120), '应援T恤': rnd.randint(18, 36), '电池（2节装）': rnd.randint(80, 150)}[prod]
                    qty = min(qty, stock[prod] - 5)
                    if qty <= 0:
                        continue
                    stock[prod] -= qty
                    amt = _r2(qty * PRICE[prod])
                    xs.append({'date': d, 'event': ev, 'emp': emp, 'prod': prod, 'qty': qty})
                    sales_by[(emp, ym(d))] = sales_by.get((emp, ym(d)), 0) + amt
                    w = rnd.random()
                    if w < 0.55:
                        cash_in['微信收款'] += amt
                    elif w < 0.85:
                        cash_in['支付宝收款'] += amt
                    else:
                        cash_in['现金'] += amt
            for acct, amt in cash_in.items():
                if amt:
                    pay(d, '收销售货款', amt, acct, f'{ev} 现场零售', party='零售客户', inc=True)
            # ---------------------------------------------------------- 应援会订货（赊账，下个月收）
            cust = rnd.choice(CUSTOMERS)
            prod = rnd.choice(['应援棒（定制款）', '应援T恤', '手幅'])
            qty = min({'应援棒（定制款）': 100, '应援T恤': 60, '手幅': 150}[prod], stock[prod] - 5)
            if qty > 0:
                stock[prod] -= qty
                price = round(PRICE[prod] * 0.9, 2)
                xs.append({'date': max(d - dt.timedelta(days=2), D(y, mo, 1)), 'cust': cust, 'event': ev, 'emp': '李娜', 'prod': prod,
                           'qty': qty,
                           'price': price, 'note': '应援会团购九折'})
                amt = _r2(qty * price)
                sales_by[('李娜', ym(d))] = sales_by.get(('李娜', ym(d)), 0) + amt
                ar[cust] += amt
            # ---------------------------------------------------------- 出租：应援会整批（押金、归还、丢失赔偿）、现场散租
            rc = rnd.choice(CUSTOMERS)
            rp = '应援棒（标准款）' if rnd.random() < 0.7 else '应援棒（定制款）'
            rq = rnd.choice([100, 120, 150])
            if rp == '应援棒（定制款）' and d < D(2026, 9, 15):
                rp, rq = '应援棒（标准款）', 100
            ret = d + dt.timedelta(days=2)
            lost = rnd.choice([0, 0, 1, 2, 3])
            rent_amt = _r2(rq * RENT[rp])
            comp_amt = _r2(lost * COMP[rp])
            deposit = rq * 20
            row = {'date': d, 'cust': rc, 'event': ev, 'emp': '陈雪', 'prod': rp, 'qty': rq}
            if ret <= END:
                row['rdate'] = ret
                if lost:
                    row['rqty'] = rq - lost
                    row['dep'] = comp_amt
            zl.append(row)
            rent_by[('陈雪', ym(d))] = rent_by.get(('陈雪', ym(d)), 0) + rent_amt
            pay(d, '收租赁押金', deposit, '公司银行', f'{ev} 租应援棒押金', party=rc, inc=True)
            pay(d, '收租金', rent_amt, '公司银行', f'{ev} 租金', party=rc, inc=True)
            if ret <= END:
                pay(ret, '退租赁押金', deposit - comp_amt, '公司银行', f'{ev} 退押金' + (f'（扣丢失赔偿 {comp_amt:g}）' if lost else ''),
                    party=rc)
            # 现场散租（零售客户）
            q2 = rnd.randint(30, 70)
            amt2 = _r2(q2 * RENT['应援棒（标准款）'])
            zl.append({'date': d, 'event': ev, 'emp': '陈雪', 'prod': '应援棒（标准款）', 'qty': q2,
                       **({'rdate': d} if d <= END else {}), 'note': '现场散租，当场还'})
            rent_by[('陈雪', ym(d))] = rent_by.get(('陈雪', ym(d)), 0) + amt2
            pay(d, '收租金', amt2, '微信收款', f'{ev} 现场散租', party='零售客户', inc=True)
            # 场地、物流、耗材
            pay(d, '演出场地摊位费', rnd.choice([800, 1000, 1200]), '公司银行', f'{ev} 摊位费')
            pay(d, '临时人工', rnd.choice([300, 400, 500]), '现金', f'{ev} 现场帮手')
            fy.append({'date': ret if ret <= END else d, 'party': '顺通物流', 'cat': '租赁物流运费', 'amt': rnd.choice([280, 320, 360]),
                       'memo': f'{ev} 应援棒来回运费'})
        # ---------------------------------------------------------------- 每个月固定的
        pay(D(y, mo, 5), '房租', 6000, '公司银行', f'{mo}月门店房租')
        pay(D(y, mo, 15), '水电费', rnd.choice([420, 460, 510, 560]), '公司银行', f'{mo}月水电')
        pay(D(y, mo, 18), '电池耗材', rnd.choice([150, 180, 220]), '老板个人卡', '应援棒电池、清洁')
        pay(D(y, mo, 20), '快递运费', rnd.choice([260, 310, 380]), '微信收款', '网店发货快递')
        pay(D(y, mo, 25), '银行手续费', 25, '公司银行', '账户管理费')
        if mo in (8, 11, 2):
            pay(D(y, mo, 21), '广告推广费', 1500, '公司银行', '社交平台推广')
        # 微信、支付宝的钱月底转到公司银行，现金留 2000 备用，其余存银行
        for acct in ('微信收款', '支付宝收款'):
            pay(last_day, '内部转账', 0, acct, f'{mo}月{acct}转银行', peer='公司银行')
        pay(last_day, '内部转账', -2000, '现金', f'{mo}月现金存银行', peer='公司银行')
        # 收应援会的货款（上个月的）
        if mi_ > 0:
            for c in CUSTOMERS:
                if ar[c] > 0:
                    pay(D(y, mo, 8), '收销售货款', ar[c], '公司银行', '收上月团购货款', party=c, inc=True)
                    ar[c] = 0.0
        # 付供应商（上个月进的货）
        if mi_ > 0:
            for s in sorted(ap):
                if ap[s] > 0:
                    pay(D(y, mo, 12), '付供应商货款', ap[s], '公司银行', '付上月货款', party=s)
                    ap[s] = 0.0
        # 物流月结
        if mi_ > 0:
            prev = months[mi_ - 1]
            due = sum(r['amt'] for r in fy if r['party'] == '顺通物流' and (r['date'].year, r['date'].month) == (prev.year, prev.month))
            if due:
                pay(D(y, mo, 12), '付供应商货款', due, '公司银行', f'付{prev.month}月物流月结', party='顺通物流')
        # 工资（当月计提，下个月 10 号发：工资＋上个月的提成）
        for e in EMPLOYEES:
            row = {'month': D(y, mo, 1), 'emp': e['name']}
            if e['name'] in ('李娜', '王浩') and mo in (12, 1):
                row['bonus'] = 500
            if e['name'] == '赵敏' and mo == 12:
                row['bonus'] = 800
            row['tax'] = {'李娜': 45, '王浩': 18, '陈雪': 12, '赵敏': 60}[e['name']]
            gz.append(row)
        if mi_ > 0:
            prev = months[mi_ - 1]
            pym = (prev.year, prev.month)
            for e in EMPLOYEES:
                prow = [r for r in gz if r['emp'] == e['name'] and (r['month'].year, r['month'].month) == pym][0]
                gross = e['base'] + prow.get('bonus', 0)
                net = gross - e['ssp'] - prow['tax']
                if e['name'] in ('李娜', '王浩'):
                    c_ = comm(sales_by.get((e['name'], pym), 0), '超额累进', None, COMMISSION['tiers'][0])
                elif e['name'] == '陈雪':
                    c_ = comm(rent_by.get((e['name'], pym), 0), '固定比例', 0.05, None)
                else:
                    c_ = 0
                pay(D(y, mo, 10), '发工资', net + c_, '公司银行', f'发{prev.month}月工资' + ('和提成' if c_ else ''), emp=e['name'])
            ss = sum(e['ssp'] + e['ssc'] for e in EMPLOYEES) + sum(
                r['tax'] for r in gz if (r['month'].year, r['month'].month) == pym)
            pay(D(y, mo, 15), '交社保个税', ss, '公司银行', f'交{prev.month}月社保、个税')
    # ---------------------------------------------------------------- 一次性的
    fy.append({'date': D(2026, 7, 1), 'party': '仓库房东', 'cat': '房租', 'amt': 18000, 'n': 12, 'memo': '仓库一年租金（2026-07～2027-06）',
               'seg': '租赁'})
    pay(D(2026, 7, 3), '付供应商货款', 18000, '公司银行', '付仓库一年租金', party='仓库房东')
    zc.append({'name': '出租用灯牌', 'cls': '租赁用品', 'prod': '灯牌', 'date': D(2026, 10, 9), 'qty': 30, 'cost': 1260,
               'sup': '东莞灯牌厂', 'ddate': D(2027, 1, 20), 'dqty': 4, 'note': '1 月演出丢了 4 块'})
    pay(D(2026, 11, 12), '付供应商货款', 1260, '公司银行', '付出租灯牌款', party='东莞灯牌厂')
    zc.append({'name': '送货面包车', 'cls': '车辆', 'date': D(2026, 8, 18), 'cost': 42000})
    pay(D(2026, 8, 18), '付设备款', 42000, '公司银行', '买送货面包车')
    pay(D(2026, 9, 1), '借款', 50000, '公司银行', '农商银行经营贷款（一年）', party='农商银行', inc=True)
    for mo in (10, 11, 12, 1, 2):
        d = D(2026 if mo >= 10 else 2027, mo, 1)
        pay(d, '利息支出', 208.33, '公司银行', '贷款利息')
    pay(D(2026, 12, 20), '股东取款', 20000, '公司银行', '老板取年中分红')
    pay(D(2026, 12, 29), '内部转账', 900, '公司银行', '还老板个人卡垫付的耗材款', peer='老板个人卡')
    pay(D(2027, 1, 6), '内部转账', 3000, '公司银行', '取备用金', peer='现金')
    pay(D(2026, 12, 28), '税费', 1860, '公司银行', '缴第四季度增值税及附加')
    wt.append({'date': D(2026, 11, 20), 'kind': '销售折让', 'party': '华音演出公司', 'amt': 300, 'note': '包装破损让价'})
    wt.append({'date': D(2027, 2, 10), 'kind': '供应商折让', 'party': '广州服饰厂', 'amt': 200, 'note': 'T 恤色差让价'})
    sg.append({'date': D(2027, 1, 31), 'vno': 1, 'memo': '1 月推广费重分类到销售板块', 'km': '5601 销售费用', 'seg': '销售', 'dr': 300})
    sg.append({'date': D(2027, 1, 31), 'vno': 1, 'memo': '1 月推广费重分类到销售板块', 'km': '5602 管理费用', 'seg': '公共', 'cr': 300})
    # 内部转账的金额：月底把微信、支付宝的余额转到银行（转账前的余额）
    bal = {a[0]: a[2] for a in ACCOUNTS}
    zj.sort(key=lambda r: (r['date'], 0 if r.get('inc') else 1))
    lows = {}
    for r in zj:
        if r['cat'] == '内部转账' and r.get('out') == 0:
            r['out'] = _r2(bal[r['acct']])
        elif r['cat'] == '内部转账' and r.get('out') == -2000:
            r['out'] = _r2(max(0.0, bal[r['acct']] - 2000))
        amt = r.get('inc', 0) - r.get('out', 0)
        bal[r['acct']] = _r2(bal[r['acct']] + amt)
        if r['cat'] == '内部转账':
            bal[r['peer']] = _r2(bal[r['peer']] - amt)
        for a_, v_ in bal.items():
            lows[a_] = min(lows.get(a_, 0), v_)
    zj = [r for r in zj if not (r['cat'] == '内部转账' and r['out'] == 0)]
    # 库存每天的最低
    ev_ = [(r['date'], 0, r['prod'], r['qty']) for r in cg] + [(r['date'], 1, r['prod'], -r['qty']) for r in xs]
    ev_ += [(r['date'], 1, r['prod'], -r['qty']) for r in tz]
    ev_ += [(r['date'], 1, r['prod'], -r['qty']) for r in zc if r.get('src') == '库存转入']
    st = {p[0]: p[6] for p in PRODUCTS}
    slow = {}
    for d_, _o, p_, q_ in sorted(ev_, key=lambda z: (z[0], z[1])):
        st[p_] += q_
        slow[p_] = min(slow.get(p_, 10 ** 9), st[p_])
    make.lows = (lows, slow)
    xs.sort(key=lambda r: r['date'])
    zl.sort(key=lambda r: r['date'])
    cg.sort(key=lambda r: r['date'])
    fy.sort(key=lambda r: r['date'])
    units = ([{'name': '零售客户', 'type': '客户', 'note': '现场零售、散客'}]
             + [{'name': c, 'type': '客户', 'days': 30, 'contact': n, 'note': '应援会团购、整批租应援棒'}
                for c, n in zip(CUSTOMERS, ['周女士', '林先生', '孙经理', '何女士'])]
             + [{'name': s, 'type': '供应商', 'note': '进货'} for s in sorted(set(SUPPLIERS.values()))]
             + [{'name': n, 'type': t, 'note': note} for n, t, note in OTHERS])
    book = {
        'set': {'name': NAME, 'open': OPEN, 'alloc': '按收入分摊'},
        'accounts': ACCOUNTS,
        'commission': COMMISSION,
        'products': [{'code': f'SP{i + 1:03d}', 'name': p[0], 'unit': p[1], 'price': p[2], 'rent': p[3], 'comp': p[4], 'rcost': p[5],
                      'q0': p[6], 'c0': p[7], 'cat': p[8]} for i, p in enumerate(PRODUCTS)],
        'units': units,
        'employees': [{k: v for k, v in e.items()} for e in EMPLOYEES],
        'opening': [{'item': '实收资本', 'amt': 150000}],
        'zj': zj, 'xs': xs, 'zl': zl, 'cg': cg, 'tz': tz, 'zc': zc, 'fy': fy, 'wt': wt, 'gz': gz, 'sg': sg,
    }
    for p in book['products']:
        for k in ('rent', 'comp'):
            if p[k] is None:
                del p[k]
    return book, bal, stock


if __name__ == '__main__':
    b, bal, stock = make()
    print({k: len(v) for k, v in b.items() if isinstance(v, list)})
    print('balances', bal)
    print('stock', stock)
    print('lowest balances', make.lows[0])
    print('lowest stock', make.lows[1])
