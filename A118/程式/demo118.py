"""A118 示范 (and the smaller test book), 第二版: a repair shop's normal books, made day by day.
make(small=False): 2026-06 .. 2026-11, 62 repair orders a month (保养、维修、事故维修：保险、自费；挂账单位月结)；
make(small=True): 2026-06 .. 2026-08 with fewer orders and people (fits A118_SMALL=1).
One story: the 汽修 system's 结算单 export is pasted once a month (header row, one row per order, the unlabeled 合计 row; dates and
amounts as text, like her sample), money is recorded in 资金流水 (散客 pay on the day, insurers 3–7 weeks later, 挂账单位 on the 20th of
next month), parts are bought on monthly accounts (应收应付登记「配件月结」) or for cash, the insurers' 管理费 is paid on the 10th of
next month (平安 July adjusted in 管理费计提), wages on the 10th of next month (提成＝接车人 5% of the orders' 应收金额 − 返点、施救费),
invoices are exported from 电子税务局 and pasted three times (one re-pasted invoice, one void)."""
import calendar
import datetime as dt
import random
from decimal import Decimal, ROUND_HALF_UP
from layout118 import JS_HEADERS

D = dt.date
NAME = '测试汽车维修服务有限公司'          # 她 12-17 模板上改的账套名称


# 她 12-17 模板上报表本选的：首页 2026 年 9 月，维修单回款看人保财险，客户对账单看平安财险，供应商对账单看太平洋财险
REPORT_VIEW = dict(year=2026, month=9, hk=('人保财险', None), kd=('平安财险', None, None), gd=('太平洋财险', None, None))


def xr(x, n=2):
    """Excel's ROUND (15 significant digits first, half away from zero)"""
    d = Decimal(f'{x:.15g}')
    return float(d.quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def ntxt(x):
    """a number written the way the export writes it: 552.5, 1200"""
    s = f'{xr(x):.2f}'
    return s.rstrip('0').rstrip('.') if '.' in s else s


def dtxt(d, h=0, mi=0, s=0):
    """2026/6/3 9:05:00 (the export's text dates: month, day and hour not zero-padded)"""
    return f'{d.year}/{d.month}/{d.day} {h}:{mi:02d}:{s:02d}'


ACCOUNTS = [dict(name='交行对公', type='对公', keeper='交通银行', open=158600, note='基本户'),
            dict(name='建行对公', type='对公', keeper='建设银行', open=26300, note=''),
            dict(name='老板个人卡', type='个人卡', keeper='老板', open=45000, note='农行卡'),
            dict(name='备用金-前台', type='备用金', keeper='吴敏', open=1500, note='零星开支'),
            dict(name='现金', type='现金', keeper='前台', open=2000, note=''),
            dict(name='微信收款', type='微信', keeper='前台', open=3200, note='收款码')]

PARTIES = [dict(name='散客', type='客户', note='零散客户'),
           dict(name='人保财险', type='保险公司', days=45, contact='李经理', full='中国人民财产保险股份有限公司', kw='中国人民财产保险',
                mrate=0.08, ar0=18600, m0=2400, iv0=6800, note='事故车定损理赔'),
           dict(name='平安财险', type='保险公司', days=45, contact='黄经理', full='中国平安财产保险股份有限公司', kw='中国平安财产保险',
                mrate=0.1, ar0=9800, note='事故车定损理赔'),
           dict(name='太平洋财险', type='保险公司', days=45, full='中国太平洋财产保险股份有限公司', kw='中国太平洋财产保险',
                note='事故车定损理赔'),
           dict(name='鸿运物流', type='挂账单位', days=30, contact='韦主管', full='南宁鸿运物流有限公司', ar0=14250, note='货车月结'),
           dict(name='城投车队', type='挂账单位', days=60, contact='覃队长', full='南宁市城投车辆服务有限公司', ar0=6800, note='公务车月结'),
           dict(name='永安汽修厂', type='挂靠修理厂', contact='莫老板', note='挂靠维修，收点位'),
           dict(name='恒通汽配', type='供应商', days=30, full='南宁市恒通汽车配件有限公司', ap0=8600, note='配件'),
           dict(name='欣盛汽配', type='供应商', days=30, full='广西欣盛汽配贸易有限公司', ap0=3200, note='配件'),
           dict(name='美孚润滑油', type='供应商', days=30, full='南宁美孚润滑油经营部', note='机油、滤芯'),
           dict(name='华彩漆料行', type='供应商', days=30, full='南宁市华彩漆料行', note='油漆、辅料'),
           dict(name='兴旺外修', type='外修厂', days=30, note='发动机、变速箱外修'),
           dict(name='安驰拖车', type='其他', note='拖车、施救'),
           dict(name='机动车检测站', type='其他', note='代办年检'),
           dict(name='金辉物业', type='其他', o0=20000, note='厂房房东（押金）'),
           dict(name='工行设备贷', type='其他', note='设备贷款'),
           dict(name='老板', type='股东', note='')]

EMPLOYEES = [dict(name='王强', alias='王', post='接车', base=4000, allow=300, ssp=420, ssc=980, join=D(2024, 3, 1), w0=4300),
             dict(name='陈伟', alias='陈', post='接车', base=3800, allow=300, ssp=420, ssc=980, join=D(2025, 2, 10), w0=4100),
             dict(name='刘建华', post='机修', base=6500, allow=500, ssp=420, ssc=980, join=D(2022, 5, 1), w0=7000),
             dict(name='赵小军', post='机修', base=5200, allow=500, ssp=420, ssc=980, join=D(2023, 8, 1), w0=5700),
             dict(name='孙林', post='钣金', base=6000, allow=500, ssp=420, ssc=980, join=D(2023, 4, 1), w0=6500),
             dict(name='周平', post='喷漆', base=6200, allow=500, ssp=420, ssc=980, join=D(2023, 4, 1), w0=6700),
             dict(name='吴敏', post='前台接待', base=4200, allow=300, ssp=420, ssc=980, join=D(2024, 9, 1), w0=4500),
             dict(name='郑丽', post='财务', base=4500, allow=300, ssp=420, ssc=980, join=D(2022, 1, 1), w0=4800)]
RATE = 0.05

SOURCES = [dict(src='人保', unit='人保财险'), dict(src='平安', unit='平安财险'), dict(src='平安/众安', unit='平安财险'),
           dict(src='太平洋', unit='太平洋财险'), dict(src='太保', unit='太平洋财险')]
INS_SRC = {'人保财险': ['人保'], '平安财险': ['平安', '平安', '平安/众安'], '太平洋财险': ['太平洋', '太保']}
INS_BUYERS = {'人保财险': ['中国人民财产保险股份有限公司南宁市分公司', '中国人民财产保险股份有限公司柳州市分公司'],
              '平安财险': ['中国平安财产保险股份有限公司广西分公司'], '太平洋财险': ['中国太平洋财产保险股份有限公司南宁中心支公司']}
SUP_SELLERS = {p['name']: p.get('full') for p in PARTIES}

CARS = [('桂A·H6608', '鸿运物流'), ('桂A·H6611', '鸿运物流'), ('桂A·H7726', '鸿运物流'), ('桂A·T1020', '城投车队'),
        ('桂A·T1035', '城投车队')]
MODELS = ['大众朗逸', '丰田卡罗拉', '本田雅阁', '日产轩逸', '五菱宏光', '别克英朗', '哈弗H6', '比亚迪秦', '长安CS75', '吉利帝豪']
OWNERS = ['黄先生', '韦女士', '覃先生', '陆先生', '蒙女士', '梁先生', '李女士', '罗先生', '潘先生', '莫女士', '卢先生', '谢女士']
LABOR = {'保养': [80, 60], '维修': [160, 120, 260, 380, 680], '事故': [900, 1150, 1080, 820, 1350]}
PARTS = {'保养': [268, 45, 60], '维修': [420, 260, 860, 90, 1380], '事故': [1650, 2680, 980, 1560, 760, 1250]}


def _plate(rnd):
    return '桂' + rnd.choice('ABCKR') + ''.join(rnd.choice('0123456789ABCDEFGHJKLMN') for _ in range(5))


def _inv_no(rnd, used):
    while True:
        n = '2645' + ''.join(rnd.choice('0123456789') for _ in range(16))
        if n not in used:
            used.add(n)
            return n


FP_HEAD = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购方名称', '开票日期', '金额', '税额',
           '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
OUR_TAX_ID = '91450100MA5KX1186P'


def _fp_row(k, no, seller, buyer, d, total, note='', status='正常', drawer='郑丽', rnd=None):
    amt = xr(total / 1.13)
    tax = xr(total - amt)
    t = f'{d:%Y-%m-%d} {rnd.randint(9, 17):02d}:{rnd.randint(0, 59):02d}:{rnd.randint(0, 59):02d}'
    return [str(k), '', '', no, '', seller, '', buyer, t, f'{amt:.2f}', f'{tax:.2f}', f'{total:.2f}', '电子发票服务平台',
            '数电发票（增值税专用发票）', status, '是', '正常', drawer, note]


def make(small=False, seed=118, months=None):
    """months: [(y, m), …] to make a longer book (perf118 的一年量：2026-06～2027-05); default the half year above"""
    rnd = random.Random(seed)
    months = months or [(2026, m) for m in ((6, 7, 8) if small else (6, 7, 8, 9, 10, 11))]
    n_ord = 10 if small else 62
    emps = EMPLOYEES[:4] if small else EMPLOYEES
    parties = [dict(p) for p in PARTIES]
    if small:
        parties = [p for p in parties if p['name'] not in ('太平洋财险', '城投车队', '机动车检测站')]
    book = dict(settings=dict(name=NAME, open=D(2026, 6, 1)), accounts=ACCOUNTS,
                cars=[dict(plate=p, unit=u) for p, u in CARS if not small or u == '鸿运物流'], parties=parties,
                employees=[dict(e) for e in emps], sources=[s for s in SOURCES if not small or s['unit'] != '太平洋财险'],
                opening=[dict(item='配件库存（存货）', amt=86000, note='开账盘点'),
                         dict(item='固定资产净值', amt=152000, note='举升机、烤漆房、四轮定位仪'),
                         dict(item='实收资本', amt=300000, note='')],
                loans=[dict(id='GH-2025-01', lender='工行设备贷', use='烤漆房', principal=120000, rate=0.06, n=36, first=D(2025, 6, 15),
                            mode='期初已有', paid0=12, note='')],
                cash=[], ys=[], js=[], bl=[], gf=[], gz=[], xf=[], jf=[])
    cash = book['cash']
    ins_names = ['人保财险', '平安财险'] + ([] if small else ['太平洋财险'])
    gz_units = ['鸿运物流'] + ([] if small else ['城投车队'])
    car_plates = {u: [p for p, uu in CARS if uu == u] for u in gz_units}
    first = D(*months[0], 1)
    end_y, end_m = months[-1]
    end = (D(end_y, end_m + 1, 1) if end_m < 12 else D(end_y + 1, 1, 1)) - dt.timedelta(days=1)
    bal = {a['name']: a['open'] for a in ACCOUNTS}

    def pay(d, memo, cat, amt, acct, **kw):
        row = dict(date=d, memo=memo, cat=cat, acct=acct, **kw)
        if amt >= 0:
            row['inc'] = xr(amt)
        else:
            row['out'] = xr(-amt)
        cash.append(row)
        bal[acct] = xr(bal[acct] + amt)
        if kw.get('peer'):
            bal[kw['peer']] = xr(bal[kw['peer']] - amt)
        return row

    def sweep(d, acct, to, keep, memo):
        if bal[acct] - keep > 100:
            pay(d, memo, '内部调账', -xr(round((bal[acct] - keep) / 100) * 100), acct, peer=to)

    def topup(d, acct, src, low, to_amt, memo):
        if bal[acct] < low:
            pay(d, memo, '内部调账', -xr(to_amt - bal[acct]), src, peer=acct)

    takers = ['王强', '陈伟'] if small else ['王强', '陈伟', '吴敏']
    orders = []                    # dict per order
    later = []                     # (date, fn): money that comes later
    for (y, m) in months:
        last = (D(y, m + 1, 1) if m < 12 else D(y + 1, 1, 1)) - dt.timedelta(days=1)
        days = [D(y, m, d) for d in range(1, last.day + 1)]
        month_orders = []
        for k in range(n_ord):
            d = days[min(len(days) - 1, int(k * len(days) / n_ord) + rnd.randint(0, 1))]
            r = rnd.random()
            if r < 0.30:
                cat, payer = '保养', '散客'
            elif r < 0.55:
                cat, payer = '维修', '散客'
            elif r < 0.70:
                cat, payer = '维修', rnd.choice(gz_units)
            elif r < 0.90:
                cat, payer = '事故', rnd.choice(ins_names)
            else:
                cat, payer = '事故', '散客'
            plate = rnd.choice(car_plates[payer]) if payer in gz_units else _plate(rnd)
            owner = payer if payer in gz_units else rnd.choice(OWNERS)
            model = '解放J6' if payer in gz_units else rnd.choice(MODELS)
            labor = [xr(f * rnd.choice((1, 1, 1.2, 0.8))) for f in
                     rnd.sample(LABOR[cat], k=1 if cat == '保养' else rnd.randint(1, 2) if cat == '维修' else rnd.randint(2, 3))]
            parts = [xr(p * rnd.choice((1, 1, 0.9, 1.1))) for p in
                     rnd.sample(PARTS[cat], k=rnd.randint(2, 3) if cat != '维修' else rnd.randint(1, 2))]
            cost = xr(sum(xr(p * rnd.uniform(0.55, 0.68)) for p in parts))
            amt = xr(sum(labor) + sum(parts))
            x = rnd.random()
            if cat == '事故' or x < 0.75:
                er = rnd.choice(takers) if rnd.random() > 0.06 else '王/陈'
            else:
                er = ''
            src = rnd.choice(INS_SRC[payer]) if payer in ins_names else ''
            sys_cat = {'保养': '保养', '维修': '临修', '事故': '保险维修' if payer in ins_names else '自费维修'}[cat]
            if payer in ins_names and rnd.random() < 0.15:
                sys_cat = '保险+自费'
            intime = (d - dt.timedelta(days=rnd.randint(0, 3) if cat == '事故' else 0), rnd.randint(8, 17), rnd.choice((0, 15, 30, 45)))
            settle = d + dt.timedelta(days=rnd.randint(2, 6) if cat == '事故' else 0)
            month_orders.append(dict(d=d, cat=cat, payer=payer, plate=plate, owner=owner, model=model, labor=labor, parts=parts,
                                     cost=cost, amt=amt, er=er, src=src, sys_cat=sys_cat, intime=intime, settle=settle))
        month_orders.sort(key=lambda o: (o['d'], o['intime'][1], o['intime'][2]))
        rows = [list(JS_HEADERS)]
        for o in month_orders:
            done = not (o['settle'] > last or ((y, m) == months[-1] and o['d'] > last - dt.timedelta(days=6) and rnd.random() < 0.6))
            o['done'] = done
            paid_now = o['payer'] == '散客'
            got = o['amt'] if paid_now else 0
            sd = o['settle'] if done else None
            idd, ih, imi = o['intime']
            row = [dtxt(o['d']), dtxt(idd, ih, imi), o['owner'], o['plate'], o['model'], o['src'], o['sys_cat'], o['er'],
                   '已结算' if done else rnd.choice(('待修', '已派工')), '已结算' if done else '未结算', ntxt(o['amt']), ntxt(got), '0',
                   ntxt(o['amt'] - got), ntxt(sum(o['labor'])), ntxt(sum(o['parts'])), '0', '0',
                   dtxt(sd, 16, 30) if sd else '', dtxt(sd, 17, 10) if sd else '', dtxt(sd) if sd else '', '', '1', '1',
                   ntxt(o['cost']), '']
            rows.append(row)
            orders.append(o)
        tot = lambda j: ntxt(sum(float(r[j]) for r in rows[1:]))
        total = [''] * 10 + [tot(10), tot(11), tot(12), tot(13), tot(14), tot(15), '0', '0'] + [''] * 6 + [tot(24), '']
        rows.append(total)
        book['js'] += [dict(v=r) for r in rows]
    # 计提成产值改成定损金额的（保险的两张单）
    ins_orders = [i for i, o in enumerate(orders) if o['payer'] in ins_names and o['er'] in ('王强', '陈伟')]
    for i in ins_orders[1:3]:
        orders[i]['base'] = xr(orders[i]['amt'] * 0.9)
    # 结算单 AB 栏（计提成产值）：找到这张单在 js 里的行
    data_rows = [j for j, r in enumerate(book['js']) if r['v'][0] and r['v'][0] != '开单日期']
    for o, j in zip(orders, data_rows):
        if o.get('base') is not None:
            book['js'][j]['base'] = o['base']
    # ---------------------------------------------------------------- 资金流水
    ins_receipts = []              # (date, insurer, amount, plate, row)
    for o in orders:
        d, plate, amt, payer = o['d'], o['plate'], o['amt'], o['payer']
        if payer == '散客':
            acct = '微信收款' if rnd.random() < 0.7 else '现金'
            disc = xr(amt % 10) if amt % 10 and rnd.random() < 0.4 else 0
            later.append((d, lambda d=d, plate=plate, amt=amt, acct=acct, disc=disc, owner=o['owner']:
                          pay(d, f'收{plate}{owner}修车款', '收-维修收入', amt - disc, acct, party='散客', ref=plate,
                              disc=disc or None, note='抹零' if disc else None)))
        elif payer in ins_names:
            pd_ = d + dt.timedelta(days=rnd.randint(20, 48))
            if pd_ <= end:
                short = 0 if rnd.random() < 0.85 else xr(rnd.choice((3.5, 8, 12.4)))

                def rc(pd_=pd_, plate=plate, amt=amt, payer=payer, short=short):
                    row = pay(pd_, f'收{plate}{payer[:2]}理赔款', '收-维修收入', amt - short, '交行对公', party=payer, ref=plate,
                              disc=short or None, note='保险少付（定损差额）' if short else None)
                    ins_receipts.append((pd_, payer, amt - short, plate, row))
                later.append((pd_, rc))
    # 挂账单位：下个月 20 号付上个月的（开账时欠的一起付）；鸿运物流 10 月对账少 12.5（系统金额多算了），记维修收入差额
    for (y, m) in months:
        for u in gz_units:
            amt = xr(sum(o['amt'] for o in orders if o['payer'] == u and (o['d'].year, o['d'].month) == (y, m)))
            pd_ = D(y + (m == 12), m % 12 + 1, 20)
            if (y, m) == months[0]:
                amt = xr(amt + [p for p in PARTIES if p['name'] == u][0].get('ar0', 0))
            if u == '鸿运物流' and (y, m) == (2026, 10):
                amt = xr(amt - 12.5)
                book['ys'].append(dict(date=D(2026, 10, 31), kind='应付', party=u, cat='维修收入差额', amt=12.5,
                                       memo='10月对账：系统金额比实际收的多'))
            if amt and pd_ <= end:
                later.append((pd_, lambda pd_=pd_, u=u, amt=amt, m=m: pay(pd_, f'收{u}{m}月维修款', '收-维修回款', amt, '交行对公', party=u)))
    # 开账时的应收、应付
    def rc_open(d, u, amt, memo):
        row = pay(d, memo, '收-维修收入', amt, '交行对公', party=u)
        ins_receipts.append((d, u, amt, '', row))
    later.append((D(2026, 6, 18), lambda: rc_open(D(2026, 6, 18), '人保财险', 18600, '收人保5月理赔款')))
    later.append((D(2026, 7, 6), lambda: rc_open(D(2026, 7, 6), '平安财险', 9800, '收平安5月理赔款')))
    later.append((D(2026, 6, 15), lambda: pay(D(2026, 6, 15), '付恒通5月配件款', '支-应付配件款', -8600, '交行对公', party='恒通汽配')))
    later.append((D(2026, 6, 15), lambda: pay(D(2026, 6, 15), '付欣盛5月配件款', '支-应付配件款', -3200, '交行对公', party='欣盛汽配')))
    # 接车提成：接车人 5%（两个人的各一半），返点、施救费填员工从他的提成扣
    perf = {}

    def add_perf(e, y, m, v):
        perf[(e, y, m)] = xr(perf.get((e, y, m), 0) + v)
    for o in orders:
        names = [] if not o['er'] else (['王强', '陈伟'] if o['er'] == '王/陈' else [o['er']])
        for nm_ in names:
            if nm_ in ('王强', '陈伟'):
                share = 0.5 if len(names) == 2 else 1
                add_perf(nm_, o['d'].year, o['d'].month, xr((o.get('base') or o['amt']) * RATE * share))
        if o['cat'] == '事故' and names and names[0] in ('王强', '陈伟'):
            emp = names[0]
            if rnd.random() < 0.4:
                dd = o['d'] - dt.timedelta(days=rnd.randint(1, 3))
                if dd >= first:
                    fee = rnd.choice((80, 100, 120, 150))
                    later.append((dd, lambda dd=dd, plate=o['plate'], fee=fee, emp=emp:
                                  pay(dd, f'{plate}拖车费', '支-背车费', -fee, '备用金-前台', ref=plate, party='安驰拖车', emp=emp)))
                    add_perf(emp, dd.year, dd.month, -fee)
            if rnd.random() < 0.3:
                dd = o['d'] + dt.timedelta(days=rnd.randint(1, 5))
                if dd <= end:
                    reb = xr(o['amt'] * rnd.choice((0.01, 0.015)))
                    later.append((dd, lambda dd=dd, plate=o['plate'], reb=reb, emp=emp:
                                  pay(dd, f'{plate}客户返点', '支-业务费', -reb, '老板个人卡', ref=plate, emp=emp)))
                    add_perf(emp, dd.year, dd.month, -reb)
    # 配件：月结（28 号对账登记应付，下个月 15 号付），辅料（12 号登记，下个月 15 号付），急用的现买
    cost_m = {}
    for o in orders:
        k = (o['d'].year, o['d'].month)
        cost_m[k] = xr(cost_m.get(k, 0) + o['cost'])
    sup_m = {}
    for (y, m) in months:
        cash_buy = 0.0
        for day in (9, 23):
            a = xr(rnd.uniform(300, 700))
            later.append((D(y, m, day), lambda d=D(y, m, day), a=a: pay(d, '急用配件（现买）', '支-采购配件', -a, '备用金-前台',
                                                                       party='欣盛汽配')))
            cash_buy += a
        base = cost_m.get((y, m), 0) * rnd.uniform(0.95, 1.04) - cash_buy
        for sup, w in (('恒通汽配', 0.5), ('欣盛汽配', 0.3), ('美孚润滑油', 0.2)):
            a = xr(base * w)
            book['ys'].append(dict(date=D(y, m, 28), kind='应付', party=sup, cat='配件月结（登记应付）', amt=a, doc=f'{sup[:2]}{m:02d}对账',
                                   memo=f'{m}月配件月结'))
            sup_m[(sup, y, m)] = a
        paint = xr(rnd.uniform(1800, 2900))
        book['ys'].append(dict(date=D(y, m, 12), kind='应付', party='华彩漆料行', cat='支-耗材', amt=paint, memo=f'{m}月油漆、辅料'))
        sup_m[('华彩漆料行', y, m)] = paint
        sup_m[('欣盛汽配-现', y, m)] = xr(cash_buy)
        pd_ = D(y + (m == 12), m % 12 + 1, 15)
        for sup in ('恒通汽配', '欣盛汽配', '美孚润滑油', '华彩漆料行'):
            a = sup_m[(sup, y, m)]
            if pd_ <= end:
                later.append((pd_, lambda pd_=pd_, sup=sup, a=a, m=m: pay(pd_, f'付{sup[:2]}{m}月货款', '支-应付配件款', -a, '交行对公',
                                                                         party=sup)))
    # 每个月的固定开支、其他收入、工资、内部调账
    for (y, m) in months:
        nd = lambda day, y=y, m=m: D(y, m, min(day, calendar.monthrange(y, m)[1]))
        later.append((nd(5), lambda nd=nd, m=m: pay(nd(5), f'付{m}月场地租金', '支-租金', -22000, '交行对公', party='金辉物业')))
        later.append((nd(8), lambda nd=nd, m=m: pay(nd(8), f'{m}月电费', '支-电费', -xr(rnd.uniform(1500, 2300)), '交行对公')))
        later.append((nd(28), lambda nd=nd: pay(nd(28), '银行手续费', '支-财务费用', -7, '交行对公')))
        later.append((nd(15), lambda nd=nd, m=m: pay(nd(15), f'{m}月设备贷款还款', '支-还贷款', -3650.62, '交行对公', ref='GH-2025-01')))
        later.append((nd(18), lambda nd=nd, m=m: pay(nd(18), f'交{m - 1}月税费', '支-税费', -xr(rnd.uniform(900, 1600)), '交行对公')))
        for day in (2, 9, 16, 23):
            later.append((nd(day), lambda nd=nd, day=day: pay(nd(day), '耗材（手套、清洗剂）', '支-耗材', -xr(rnd.uniform(120, 260)),
                                                               '备用金-前台')))
            later.append((nd(day), lambda nd=nd, day=day: pay(nd(day), '本周洗车', '收-洗车', xr(rnd.choice((280, 360, 420, 500))),
                                                               '现金')))
        later.append((nd(11), lambda nd=nd: pay(nd(11), '配件快递运费', '支-运费', -xr(rnd.uniform(150, 380)), '备用金-前台')))
        later.append((nd(13), lambda nd=nd: pay(nd(13), '外勤加油、路费', '支-交通费', -xr(rnd.uniform(200, 420)), '备用金-前台')))
        later.append((nd(19), lambda nd=nd: pay(nd(19), '客户招待', '支-招待费', -xr(rnd.choice((300, 450, 600))), '老板个人卡')))
        later.append((nd(21), lambda nd=nd: pay(nd(21), '办公用品、打印纸', '支-办公费用', -xr(rnd.uniform(150, 300)), '备用金-前台')))
        later.append((nd(25), lambda nd=nd: pay(nd(25), '员工聚餐', '支-员工福利', -xr(rnd.uniform(500, 800)), '老板个人卡')))
        later.append((nd(26), lambda nd=nd: pay(nd(26), '救援车加油、保养', '支-车辆费用', -xr(rnd.uniform(300, 600)), '老板个人卡')))
        later.append((nd(14), lambda nd=nd: pay(nd(14), '收旧电池、废机油', '收-废旧处理', xr(rnd.uniform(300, 650)), '现金')))
        later.append((nd(27), lambda nd=nd, m=m: pay(nd(27), f'永安汽修厂{m}月挂靠点位', '收-挂靠点位', xr(rnd.choice((800, 1000, 1200))),
                                                      '微信收款', party='永安汽修厂')))
        later.append((nd(6), lambda nd=nd: pay(nd(6), '发动机外修', '支-外修费', -xr(rnd.choice((450, 600, 820))), '备用金-前台',
                                                party='兴旺外修')))
        if not small:
            for day in (7, 17):
                pl = rnd.choice(car_plates['鸿运物流'])
                later.append((nd(day), lambda nd=nd, day=day, pl=pl: pay(nd(day), f'代办{pl}年检', '收-代办年检', 320, '微信收款', ref=pl)))
                later.append((nd(day + 1), lambda nd=nd, day=day, pl=pl: pay(nd(day + 1), f'{pl}年检费', '支-代办年检费', -200, '现金',
                                                                          party='机动车检测站', ref=pl)))
        for day in (1, 8, 15, 22):
            later.append((nd(day), lambda nd=nd, day=day: topup(nd(day), '备用金-前台', '交行对公', 2000, 4000, '拨备用金')))
        for day in (7, 14, 21, 28):
            later.append((nd(day), lambda nd=nd, day=day: sweep(nd(day), '微信收款', '交行对公', 2000, '微信收款转对公')))
        later.append((nd(29), lambda nd=nd: sweep(nd(29), '现金', '建行对公', 1500, '现金存银行')))
        if (y, m) == months[0]:
            for e in emps:
                later.append((D(y, m, 10), lambda e=e, y=y, m=m: pay(D(y, m, 10), f'发{e["name"]}5月工资', '支-工资社保', -e['w0'], '交行对公',
                                                                     emp=e['name'])))
    for i, (y, m) in enumerate(months):
        for e in emps:
            other = 200 if e['post'] in ('机修', '钣金', '喷漆') and rnd.random() < 0.4 else 0
            tax = 0 if e['base'] < 5000 else xr(rnd.choice((15, 30, 45)))
            book['gz'].append(dict(month=D(y, m, 1), name=e['name'], other=other or None, tax=tax or None))
        if i + 1 < len(months):
            ny, nm_ = months[i + 1]
            for e in emps:
                g = [r for r in book['gz'] if r['name'] == e['name'] and r['month'] == D(y, m, 1)][0]
                gross = e['base'] + e['allow'] + (g.get('other') or 0) + perf.get((e['name'], y, m), 0)
                net_wo_allow = xr(gross - e['allow'] - e['ssp'] - (g.get('tax') or 0))
                pd_ = D(ny, nm_, 10)
                later.append((pd_, lambda pd_=pd_, e=e, a=net_wo_allow, m=m: pay(pd_, f'发{e["name"]}{m}月工资', '支-工资社保', -a, '交行对公',
                                                                                emp=e['name'])))
                later.append((pd_, lambda pd_=pd_, e=e, m=m: pay(pd_, f'发{e["name"]}{m}月生活补贴', '支-应付生活补贴', -e['allow'], '现金',
                                                                emp=e['name'])))
            ss = xr(sum(e['ssp'] + e['ssc'] for e in emps) + sum((r.get('tax') or 0) for r in book['gz'] if r['month'] == D(y, m, 1)))
            later.append((D(ny, nm_, 12), lambda ny=ny, nm_=nm_, ss=ss, m=m: pay(D(ny, nm_, 12), f'交{m}月社保、个税', '支-工资社保', -ss,
                                                                                  '交行对公')))
    # 一次性的：股东投入、取款、买设备、往来款、营业外、补录、应收应付登记
    later.append((D(2026, 7, 3), lambda: pay(D(2026, 7, 3), '老板投入', '收支-股东往来', 50000, '交行对公', party='老板')))
    later.append((D(2026, 8, 12), lambda: pay(D(2026, 8, 12), '买扒胎机', '支-设备资产', -9800, '交行对公', note='扒胎机一台')))
    later.append((D(2026, 7, 22), lambda: pay(D(2026, 7, 22), '借给永安汽修厂', '收支-往来款', -5000, '老板个人卡', party='永安汽修厂')))
    later.append((D(2026, 8, 22), lambda: pay(D(2026, 8, 22), '永安汽修厂还款', '收支-往来款', 5000, '老板个人卡', party='永安汽修厂')))
    later.append((D(2026, 8, 30), lambda: pay(D(2026, 8, 30), '交通违章罚款', '收支-营业外收支', -200, '老板个人卡')))
    if not small:
        later.append((D(2026, 10, 9), lambda: pay(D(2026, 10, 9), '老板取款', '收支-股东往来', -20000, '交行对公', party='老板')))
        later.append((D(2026, 11, 6), lambda: pay(D(2026, 11, 6), '对公转老板卡（付零星开支）', '内部调账', -10000, '交行对公',
                                                  peer='老板个人卡')))
        book['bl'] = [dict(date=D(2026, 9, 30), kind='盘亏', amt=650, reason='9月盘点少了刹车片、滤芯', doc='PD-2609'),
                      dict(date=D(2026, 10, 18), kind='补录直接领用', item='美孚机油4L', qty=2, amt=480, reason='自用车保养，结算单里没有'),
                      dict(date=D(2026, 11, 8), kind='补录入库', sup='恒通汽配', item='火花塞', qty=8, amt=1200, reason='漏记的进货',
                           doc='HT-1108')]
        book['ys'] += [dict(date=D(2026, 11, 30), kind='应付', party='兴旺外修', cat='支-外修费', amt=1350, ref='桂A·H6611',
                            memo='11月变速箱外修（还没付）'),
                       dict(date=D(2026, 11, 28), kind='应收', party='鸿运物流', cat='收-代办年检', amt=640, memo='代办两台车年检（月结）')]
    else:
        book['bl'] = [dict(date=D(2026, 8, 31), kind='盘亏', amt=320, reason='8月盘点', doc='PD-2608')]
    later.sort(key=lambda t: t[0])
    pending = list(later)
    later.clear()
    for d, fn in pending:
        if first <= d <= end:
            fn()
    # ---------------------------------------------------------------- 保险管理费：每个月按收款×比例计提，下个月 10 号付
    rates = {p['name']: p.get('mrate') for p in parties}
    rcv_m = {}
    for row in cash:
        if row['cat'] in ('收-维修收入', '收-维修回款') and row.get('party') in ins_names:
            k = (row['party'], row['date'].year, row['date'].month)
            rcv_m[k] = xr(rcv_m.get(k, 0) + row.get('inc', 0))
    fee_rows = []
    if not small:
        fee_rows.append((D(2026, 8, 16), lambda: pay(D(2026, 8, 16), '平安转入管理费（要退回）', '收-保险管理费', 600, '交行对公',
                                                     party='平安财险', ref='桂A·P9188')))
    fee_rows.append((D(2026, 6, 10), lambda: pay(D(2026, 6, 10), '付人保5月管理费', '支-退保险管理费', -2400, '交行对公', party='人保财险')))
    for i, (y, m) in enumerate(months):
        for u in ins_names:
            if not rates.get(u):
                continue
            acc = xr(rcv_m.get((u, y, m), 0) * rates[u])
            if u == '平安财险' and (y, m) == (2026, 7):
                acc = xr(acc - 60)                      # 个别车型利润低，管理费调整：照实际要付的填
                book['gf'].append(dict(month=D(y, m, 1), party=u, amt=acc, note='个别车型调整'))
            if u == '平安财险' and (y, m) == (2026, 8) and not small:
                acc = xr(acc + 600)
            if i + 1 < len(months) and acc:
                ny, nm_ = months[i + 1]
                paid = acc if not (u == '人保财险' and (y, m) == (2026, 8)) else xr(acc - 23.5)
                fee_rows.append((D(ny, nm_, 10), lambda ny=ny, nm_=nm_, u=u, paid=paid, m=m:
                                 pay(D(ny, nm_, 10), f'付{u[:2]}{m}月管理费', '支-退保险管理费', -paid, '交行对公', party=u)))
    cash.clear()
    bal.update({a['name']: a['open'] for a in ACCOUNTS})
    allrows = sorted(pending + fee_rows, key=lambda t: t[0])
    ins_receipts.clear()
    rnd2 = random.Random(seed + 1)
    rnd_state = rnd.getstate()
    for d, fn in allrows:
        if first <= d <= end:
            fn()
    rnd.setstate(rnd_state)
    # ---------------------------------------------------------------- 发票：销项（保险公司按收款开，挂账单位按回款开）、进项
    used = set()
    xf_inv = []                                    # (date, buyer, total, note, unit, receipts)
    xf_inv.append((D(2026, 6, 20), INS_BUYERS['人保财险'][0], 6800.0, '5月理赔', '人保财险', []))
    by_ins = {}
    for (pd_, u, amt, plate, row) in ins_receipts:
        by_ins.setdefault((u, pd_.year, pd_.month), []).append((amt, plate, row))
    for (u, y, m), recs in sorted(by_ins.items()):
        lag = 1 if not (u == '人保财险' and m == 8) else 2           # 人保 8 月收的钱 10 月才开票
        iy, im = (y + (m + lag - 1) // 12, (m + lag - 1) % 12 + 1)
        idate = D(iy, im, 25)
        if idate > end:
            continue
        buyer = INS_BUYERS[u][m % len(INS_BUYERS[u])]
        tot = xr(sum(a for a, _, _ in recs))
        plates = [p for _, p, _ in recs if p]
        xf_inv.append((idate, buyer, tot, ('车牌：' + '、'.join(plates))[:60] if plates else '开账前的理赔', u, recs))
    for row in cash:
        if row['cat'] == '收-维修回款' and row.get('party') in gz_units:
            idate = row['date'] + dt.timedelta(days=3)
            if idate <= end:
                xf_inv.append((idate, SUP_SELLERS[row['party']], row['inc'], row['memo'][1:], row['party'], []))
    xf_inv.sort(key=lambda t: t[0])
    tagged_done = False
    batches = [(D(2026, 8, 3), []), (D(2026, 10, 2), []), (end, [])] if not small else [(end, [])]
    nos = []
    for inv in xf_inv:
        no = _inv_no(rnd2, used)
        nos.append(no)
        for cut, lst in batches:
            if inv[0] <= cut:
                lst.append((no, inv))
                break
        # 平安 8 月开的那张票：收款那几行在资金流水填发票号码（按号码算）
        if not tagged_done and inv[4] == '平安财险' and inv[0].month == 8 and inv[5]:
            for _, _, crow in inv[5]:
                crow['ino'] = no
            tagged_done = True
    k = 0
    for bi, (cut, lst) in enumerate(batches):
        if not lst:
            continue
        book['xf'].append(dict(v=['发票基础信息']))
        book['xf'].append(dict(v=list(FP_HEAD)))
        if bi == 1 and batches[0][1]:                       # 重新导出的时间段跟上一次重叠：上一次最后一张又贴了一次
            no, inv = batches[0][1][-1]
            k += 1
            book['xf'].append(dict(v=_fp_row(k, no, NAME, inv[1], inv[0], inv[2], inv[3], rnd=rnd2)))
        for no, inv in lst:
            k += 1
            if bi == 1 and inv[4] == '平安财险' and inv[0].month == 9 and not any(r['v'][14] == '作废' for r in book['xf'] if len(r['v']) > 14):
                vno = _inv_no(rnd2, used)                   # 开错作废的一张
                book['xf'].append(dict(v=_fp_row(k, vno, NAME, inv[1], inv[0] - dt.timedelta(days=1), xr(inv[2] + 100), inv[3],
                                                 status='作废', rnd=rnd2)))
                k += 1
            book['xf'].append(dict(v=_fp_row(k, no, NAME, inv[1], inv[0], inv[2], inv[3], rnd=rnd2)))
    # 进项：月结的配件商每个月 28 号开（欣盛现买的一起开），华彩每三个月开一次
    jf_inv = []
    for (y, m) in months:
        for sup in ('恒通汽配', '欣盛汽配', '美孚润滑油'):
            a = sup_m[(sup, y, m)] + (sup_m[('欣盛汽配-现', y, m)] if sup == '欣盛汽配' else 0)
            jf_inv.append((D(y, m, 28), SUP_SELLERS[sup], xr(a), f'{m}月配件'))
        if m in (8, 11):
            a = sum(sup_m[('华彩漆料行', y2, m2)] for (y2, m2) in months if m - 2 <= m2 <= m)
            jf_inv.append((D(y, m, 30), SUP_SELLERS['华彩漆料行'], xr(a), f'{m - 2}-{m}月油漆辅料'))
    jb = [(D(2026, 9, 5), []), (end, [])] if not small else [(end, [])]
    for inv in sorted(jf_inv, key=lambda t: t[0]):
        for cut, lst in jb:
            if inv[0] <= cut:
                lst.append(inv)
                break
    k = 0
    for cut, lst in jb:
        if not lst:
            continue
        book['jf'].append(dict(v=list(FP_HEAD)))
        for inv in lst:
            k += 1
            book['jf'].append(dict(v=_fp_row(k, _inv_no(rnd2, used), inv[1], NAME, inv[0], inv[2], inv[3], drawer='开票员', rnd=rnd2)))
    book['_orders'] = orders
    return book


def balances(book):
    """account balances after every row (to keep the demo's accounts from going negative)"""
    bal = {a['name']: a['open'] for a in book['accounts']}
    low = {}
    for row in book['cash']:
        amt = row.get('inc', 0) - row.get('out', 0)
        bal[row['acct']] += amt
        if row.get('peer'):
            bal[row['peer']] -= amt
        for a in (row['acct'], row.get('peer')):
            if a:
                low[a] = min(low.get(a, 0), bal[a])
    return bal, low


if __name__ == '__main__':
    for small in (True, False):
        b = make(small)
        bal, low = balances(b)
        print('small' if small else 'full', {k: len(v) for k, v in b.items() if isinstance(v, list)})
        print('  end', {k: round(v, 2) for k, v in bal.items()})
        print('  low', {k: round(v, 2) for k, v in low.items()})
