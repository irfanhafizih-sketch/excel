"""A118 示范 (and the smaller test book): a repair shop's normal books, made day by day.
make(small=False): 2026-06 .. 2026-11, 62 repair orders a month (保养、维修、事故维修：保险、自费；挂账单位月结)；
make(small=True): 2026-06 .. 2026-08 with fewer orders and people (fits A118_SMALL=1).
Everything follows one story: orders are imported from the 汽修 system (维修清单汇总表, 入库明细表, 维修领料统计表 pasted as exported,
one batch a month with its 合计 row), money is recorded in 资金流水 (散客 pay on the day, insurers 3–6 weeks later, 挂账单位 on the
20th of next month), wages are paid on the 10th of next month, suppliers on the 15th."""
import datetime as dt
import random
from layout118 import XS_HEADERS, CG_HEADERS, LL_HEADERS

D = dt.date
NAME = '顺骋汽车维修服务有限公司'


def _r2(x):
    return float(f'{x + 1e-9:.2f}')


ACCOUNTS = [dict(name='交行对公', type='对公', keeper='交通银行', open=158600, note='基本户'),
            dict(name='建行对公', type='对公', keeper='建设银行', open=26300, note=''),
            dict(name='老板个人卡', type='个人卡', keeper='老板', open=45000, note='农行卡'),
            dict(name='备用金-前台', type='备用金', keeper='吴敏', open=1500, note='零星开支'),
            dict(name='现金', type='现金', keeper='前台', open=2000, note=''),
            dict(name='微信收款', type='微信', keeper='前台', open=3200, note='收款码')]

PARTIES = [dict(name='散客', type='客户', note='零散客户'),
           dict(name='人保财险', type='保险公司', days=45, contact='李经理', ar0=18600, m0=2400, note='事故车定损理赔'),
           dict(name='平安财险', type='保险公司', days=45, contact='黄经理', ar0=9800, note='事故车定损理赔'),
           dict(name='太平洋财险', type='保险公司', days=45, note='事故车定损理赔'),
           dict(name='鸿运物流', type='挂账单位', days=30, contact='韦主管', ar0=14250, note='货车月结'),
           dict(name='城投车队', type='挂账单位', days=60, contact='覃队长', ar0=6800, note='公务车月结'),
           dict(name='永安汽修厂', type='挂靠修理厂', contact='莫老板', note='挂靠维修，收点位'),
           dict(name='恒通汽配', type='供应商', days=30, ap0=8600, note='配件'),
           dict(name='欣盛汽配', type='供应商', days=30, ap0=3200, note='配件'),
           dict(name='美孚润滑油', type='供应商', days=30, note='机油、滤芯'),
           dict(name='华彩漆料行', type='供应商', days=30, note='油漆、辅料'),
           dict(name='兴旺外修', type='外修厂', days=30, note='发动机、变速箱外修'),
           dict(name='安驰拖车', type='其他', note='拖车、施救'),
           dict(name='机动车检测站', type='其他', note='代办年检'),
           dict(name='金辉物业', type='其他', o0=20000, note='厂房房东（押金）'),
           dict(name='工行设备贷', type='其他', note='设备贷款'),
           dict(name='老板', type='股东', note='')]

EMPLOYEES = [dict(name='王强', post='外勤', base=4000, allow=300, ssp=420, ssc=980, join=D(2024, 3, 1), w0=4300),
             dict(name='陈伟', post='外勤', base=3800, allow=300, ssp=420, ssc=980, join=D(2025, 2, 10), w0=4100),
             dict(name='刘建华', post='机修', base=6500, allow=500, ssp=420, ssc=980, join=D(2022, 5, 1), w0=7000),
             dict(name='赵小军', post='机修', base=5200, allow=500, ssp=420, ssc=980, join=D(2023, 8, 1), w0=5700),
             dict(name='孙林', post='钣金', base=6000, allow=500, ssp=420, ssc=980, join=D(2023, 4, 1), w0=6500),
             dict(name='周平', post='喷漆', base=6200, allow=500, ssp=420, ssc=980, join=D(2023, 4, 1), w0=6700),
             dict(name='吴敏', post='前台接待', base=4200, allow=300, ssp=420, ssc=980, join=D(2024, 9, 1), w0=4500),
             dict(name='郑丽', post='财务', base=4500, allow=300, ssp=420, ssc=980, join=D(2022, 1, 1), w0=4800)]

CARS = [('桂A·H6608', '鸿运物流'), ('桂A·H6611', '鸿运物流'), ('桂A·H7726', '鸿运物流'), ('桂A·T1020', '城投车队'),
        ('桂A·T1035', '城投车队')]
MODELS = ['大众朗逸', '丰田卡罗拉', '本田雅阁', '日产轩逸', '五菱宏光', '别克英朗', '哈弗H6', '比亚迪秦', '长安CS75', '吉利帝豪']
OWNERS = ['黄先生', '韦女士', '覃先生', '陆先生', '蒙女士', '梁先生', '李女士', '罗先生', '潘先生', '莫女士', '卢先生', '谢女士']
LABOR = {'保养': [('常规保养', 80), ('更换机油机滤', 60)], '维修': [('更换刹车片', 160), ('更换火花塞', 120), ('检修空调', 260),
                                                             ('更换减震器', 380), ('更换离合器', 680)],
         '事故': [('前杠修复喷漆', 900), ('叶子板钣金喷漆', 1150), ('车门修复喷漆', 1080), ('后杠更换喷漆', 820), ('机盖钣金喷漆', 1350)]}
PARTS = {'保养': [('美孚机油4L', 'JY-4L', 268), ('机油滤芯', 'LX-01', 45), ('空气滤芯', 'LX-02', 60)],
         '维修': [('前刹车片', 'SC-11', 420), ('火花塞', 'HHS-4', 260), ('减震器', 'JZ-07', 860), ('空调滤芯', 'LX-03', 90),
                  ('离合器片', 'LHQ-2', 1380)],
         '事故': [('前保险杠', 'BXG-F', 1650), ('大灯总成', 'DD-01', 2680), ('叶子板', 'YZB-L', 980), ('车门外板', 'CM-W', 1560),
                  ('中网', 'ZW-01', 760), ('水箱', 'SX-02', 1250)]}


def _plate(rnd):
    return '桂' + rnd.choice('ABCKR') + ''.join(rnd.choice('0123456789ABCDEFGHJKLMN') for _ in range(5))


def make(small=False, seed=118):
    rnd = random.Random(seed)
    months = [(2026, m) for m in ((6, 7, 8) if small else (6, 7, 8, 9, 10, 11))]
    n_ord = 10 if small else 62
    emps = EMPLOYEES[:4] if small else EMPLOYEES
    book = dict(settings=dict(name=NAME, open=D(2026, 6, 1)), accounts=ACCOUNTS,
                cars=[dict(plate=p, unit=u) for p, u in CARS], parties=PARTIES,
                employees=[dict(e) for e in emps],
                opening=[dict(item='配件库存（存货）', amt=86000, note='开账盘点'),
                         dict(item='固定资产净值', amt=152000, note='举升机、烤漆房、四轮定位仪'),
                         dict(item='实收资本', amt=300000, note='')],
                loans=[dict(id='GH-2025-01', lender='工行设备贷', use='烤漆房', principal=120000, rate=0.06, n=36, first=D(2025, 6, 15),
                            mode='期初已有', paid0=12, note='')],
                cash=[], ys=[], xs=[], cg=[], ll=[], bl=[], wb=[], gz=[])
    if small:
        book['parties'] = [p for p in PARTIES if p['name'] not in ('太平洋财险', '城投车队', '机动车检测站')]
        book['cars'] = [dict(plate=p, unit=u) for p, u in CARS if u == '鸿运物流']
    cash = book['cash']
    ins_names = ['人保财险', '平安财险'] + ([] if small else ['太平洋财险'])
    gz_units = ['鸿运物流'] + ([] if small else ['城投车队'])
    car_plates = {u: [p for p, uu in CARS if uu == u] for u in gz_units}

    bal = {a['name']: a['open'] for a in ACCOUNTS}

    def pay(d, memo, cat, amt, acct, **kw):
        row = dict(date=d, memo=memo, cat=cat, acct=acct, **kw)
        if amt >= 0:
            row['inc'] = _r2(amt)
        else:
            row['out'] = _r2(-amt)
        cash.append(row)
        bal[acct] = _r2(bal[acct] + amt)
        if kw.get('peer'):
            bal[kw['peer']] = _r2(bal[kw['peer']] - amt)

    def sweep(d, acct, to, keep, memo):
        if bal[acct] - keep > 100:
            pay(d, memo, '内部调账', -_r2(round((bal[acct] - keep) / 100) * 100), acct, peer=to)

    def topup(d, acct, src, low, to_amt, memo):
        if bal[acct] < low:
            pay(d, memo, '内部调账', -_r2(to_amt - bal[acct]), src, peer=acct)

    orders = []                    # (date, doc, owner, plate, model, cat, lines, payer, emp)
    seq = {}
    later = []                     # money that comes later: (date, fn)
    for (y, m) in months:
        last = (D(y, m + 1, 1) if m < 12 else D(y + 1, 1, 1)) - dt.timedelta(days=1)
        days = [D(y, m, d) for d in range(1, last.day + 1)]
        xs_rows = [list(XS_HEADERS)]
        ll_rows = [list(LL_HEADERS)]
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
            seq[d] = seq.get(d, 0) + 1
            doc = f'A{d:%y%m%d}{seq[d]:03d}'
            plate = rnd.choice(car_plates[payer]) if payer in gz_units else _plate(rnd)
            owner = payer if payer in gz_units else rnd.choice(OWNERS)
            model = '解放J6' if payer in gz_units else rnd.choice(MODELS)
            lines = []
            for lab, fee in rnd.sample(LABOR[cat], k=1 if cat == '保养' else rnd.randint(1, 2) if cat == '维修' else rnd.randint(2, 3)):
                lines.append(('labor', lab, _r2(fee * rnd.choice((1, 1, 1.2, 0.8)))))
            for pn, code, price in rnd.sample(PARTS[cat], k=rnd.randint(2, 3) if cat != '维修' else rnd.randint(1, 2)):
                qty = 1
                lines.append(('part', pn, code, qty, _r2(price * rnd.choice((1, 1, 0.9, 1.1)))))
            emp = None
            if cat == '事故' and emps[0]['post'] == '外勤':
                emp = rnd.choice([e['name'] for e in emps if e['post'] == '外勤'])
            month_orders.append((d, doc, owner, plate, model, cat, lines, payer, emp))
        month_orders.sort(key=lambda o: (o[0], o[1]))
        tot_l = tot_p = tot = 0.0
        for (d, doc, owner, plate, model, cat, lines, payer, emp) in month_orders:
            sys_cat = {'保养': '保养', '维修': rnd.choice(['维修', '临修']) if payer == '散客' else '公务车维修', '事故': '事故'}[cat]
            otot = 0.0
            for j, ln in enumerate(lines):
                row = [d, d - dt.timedelta(days=0 if cat != '事故' else rnd.randint(2, 6)), d, doc, owner, plate, model, None,
                       sys_cat if j == 0 or rnd.random() < 0.5 else None] + [None] * 15
                if ln[0] == 'labor':
                    row[9], row[10], row[11], row[12] = ln[1], ln[2], ln[2], '机修1组' if cat != '事故' else '钣喷组'
                    amt = ln[2]
                    tot_l += amt
                else:
                    row[14], row[15], row[16], row[17], row[18] = ln[1], ln[3], '个', ln[4], _r2(ln[3] * ln[4])
                    amt = _r2(ln[3] * ln[4])
                    tot_p += amt
                    cost = _r2(amt * rnd.uniform(0.55, 0.68))
                    ld = d - dt.timedelta(days=rnd.randint(0, 2 if cat != '事故' else 4))
                    if ld < D(y, m, 1):
                        ld = D(y, m, 1)
                    llr = [rnd.choice(['林', '沈', '李']), ld, None, plate, None, ln[2], ln[1], None, None, ln[3], None, None, None,
                           _r2(cost / ln[3]), cost, None, None, None, amt, _r2(amt - cost), None, '机修1组', None]
                    ll_rows.append(llr)
                row[19], row[20], row[21], row[22], row[23] = None, 0, 1, 0, amt
                xs_rows.append(row)
                otot = _r2(otot + amt)
                tot = _r2(tot + amt)
            orders.append((d, doc, owner, plate, model, cat, lines, payer, emp, otot))
        xs_rows.append(['合计:', None, None, f'{len(xs_rows) - 1}项', None, None, None, None, None, None, _r2(tot_l), _r2(tot_l), None, None,
                        None, None, None, None, _r2(tot_p), None, 0, None, 0, _r2(tot)])
        ll_rows.append([None, '合计:', None, None, None, None, None, None, None, len(ll_rows) - 1, 0, None, None, None,
                        _r2(sum(r[14] for r in ll_rows[1:])), None, None, None, _r2(sum(r[18] for r in ll_rows[1:])), None, None, None,
                        None])
        book['xs'] += [dict(v=v) for v in xs_rows]
        book['ll'] += [dict(v=v) for v in ll_rows]
        # 入库明细（每周进货；辅料仓库直接进成本）
        cg_rows = [list(CG_HEADERS)]
        sups = ['恒通汽配', '欣盛汽配', '美孚润滑油']
        need = sum(_r2(sum(ln[4] for ln in o[6] if ln[0] == 'part')) for o in orders if (o[0].year, o[0].month) == (y, m)) * 0.6
        cn = 0
        for wk, day in enumerate((3, 10, 17, 24)):
            d = D(y, m, day)
            sup = sups[wk % len(sups)]
            cn += 1
            doc = f'AJH{d:%y%m%d}{cn:04d}'
            items = rnd.sample([p for v in PARTS.values() for p in v], k=3)
            share = need / 4
            amts = [_r2(share * w) for w in (0.5, 0.3, 0.2)]
            for (pn, code, price), a in zip(items, amts):
                qty = max(1, round(a / (price * 0.6)))
                unit = _r2(a / qty)
                a = _r2(unit * qty)
                cg_rows.append([doc, None, d, sup, None, None, code, pn, pn, None, None, '配件仓库', qty, '个', unit, a, None, 0, None, a,
                                None, 0])
        d = D(y, m, 12)
        cn += 1
        doc = f'AJH{d:%y%m%d}{cn:04d}'
        for pn, a in (('银粉漆', _r2(rnd.uniform(1500, 2600))), ('砂纸、遮蔽纸', _r2(rnd.uniform(300, 600))),
                      ('清漆', _r2(rnd.uniform(800, 1300)))):
            cg_rows.append([doc, None, d, '华彩漆料行', None, None, None, pn, pn, None, None, '辅料仓库', 1, '批', a, a, None, 0, None, a,
                            None, 0])
        cg_rows.append([None, '合计:', None, None, None, None, None, None, None, None, None, None,
                        sum(r[12] for r in cg_rows[1:]), None, None, _r2(sum(r[15] for r in cg_rows[1:])), 0, None,
                        _r2(sum(r[19] for r in cg_rows[1:])), None, 0, None])
        book['cg'] += [dict(v=v) for v in cg_rows]
        # 付上个月的货款（15 号）
        book.setdefault('_cg_month', {})[(y, m)] = {}
        for r_ in cg_rows[1:-1]:
            book['_cg_month'][(y, m)][r_[3]] = _r2(book['_cg_month'][(y, m)].get(r_[3], 0) + r_[19])
    # ---------------------------------------------------------------- 资金流水（按日期）
    first = D(*months[0], 1)
    end_y, end_m = months[-1]
    end = (D(end_y, end_m + 1, 1) if end_m < 12 else D(end_y + 1, 1, 1)) - dt.timedelta(days=1)
    ins_due = []
    for (d, doc, owner, plate, model, cat, lines, payer, emp, otot) in orders:
        if payer == '散客':
            acct = '微信收款' if rnd.random() < 0.7 else '现金'
            disc = _r2(otot % 10) if otot % 10 and rnd.random() < 0.4 else 0
            later.append((d, lambda d=d, plate=plate, otot=otot, acct=acct, disc=disc, owner=owner:
                          pay(d, f'收{plate}{owner}修车款', '收-维修收入', otot - disc, acct, party='散客', ref=plate,
                              disc=disc or None, note='抹零' if disc else None)))
        elif payer in ins_names:
            pd_ = d + dt.timedelta(days=rnd.randint(20, 48))
            if pd_ <= end:
                later.append((pd_, lambda pd_=pd_, plate=plate, otot=otot, payer=payer:
                              pay(pd_, f'收{plate}{payer[:2]}理赔款', '收-维修收入', otot, '交行对公', party=payer, ref=plate)))
            if rnd.random() < 0.45:
                fee = _r2(otot * 0.08)
                gd = d + dt.timedelta(days=rnd.randint(3, 10))
                if gd <= end:
                    later.append((gd, lambda gd=gd, plate=plate, fee=fee, payer=payer:
                                  pay(gd, f'{payer[:2]}转入{plate}管理费', '收-保险管理费', fee, '交行对公', party=payer, ref=plate)))
                    back = gd + dt.timedelta(days=rnd.randint(25, 50))
                    if back <= end and rnd.random() < 0.8:
                        later.append((back, lambda back=back, plate=plate, fee=fee, payer=payer:
                                      pay(back, f'退{payer[:2]}{plate}管理费', '支-退保险管理费', -fee, '交行对公', party=payer, ref=plate)))
            if emp:
                ins_due.append((d, plate, doc, emp, payer, otot))
        elif cat == '事故' and emp:
            ins_due.append((d, plate, doc, emp, payer, otot))
    # 挂账单位：下个月 20 号付上个月的
    for (y, m) in months:
        for u in gz_units:
            amt = _r2(sum(o[9] for o in orders if o[7] == u and (o[0].year, o[0].month) == (y, m)))
            pd_ = D(y + (m == 12), m % 12 + 1, 20)
            if (y, m) == months[0]:
                amt = _r2(amt + [p for p in PARTIES if p['name'] == u][0].get('ar0', 0))
            if amt and pd_ <= end:
                later.append((pd_, lambda pd_=pd_, u=u, amt=amt, m=m: pay(pd_, f'收{u}{m}月维修款', '收-维修回款', amt, '交行对公', party=u)))
    # 开账时的应收、应付
    if not small:
        later.append((D(2026, 6, 18), lambda: pay(D(2026, 6, 18), '收人保5月理赔款', '收-维修收入', 18600, '交行对公', party='人保财险')))
        later.append((D(2026, 7, 6), lambda: pay(D(2026, 7, 6), '收平安5月理赔款', '收-维修收入', 9800, '交行对公', party='平安财险')))
        later.append((D(2026, 6, 25), lambda: pay(D(2026, 6, 25), '退人保5月管理费', '支-退保险管理费', -2400, '交行对公', party='人保财险')))
    else:
        later.append((D(2026, 6, 18), lambda: pay(D(2026, 6, 18), '收人保5月理赔款', '收-维修收入', 18600, '交行对公', party='人保财险')))
    later.append((D(2026, 6, 15), lambda: pay(D(2026, 6, 15), '付恒通5月配件款', '支-应付配件款', -8600, '交行对公', party='恒通汽配')))
    later.append((D(2026, 6, 15), lambda: pay(D(2026, 6, 15), '付欣盛5月配件款', '支-应付配件款', -3200, '交行对公', party='欣盛汽配')))
    for (y, m), sups in book.pop('_cg_month').items():
        pd_ = D(y + (m == 12), m % 12 + 1, 15)
        for s_, a in sups.items():
            if pd_ <= end:
                later.append((pd_, lambda pd_=pd_, s_=s_, a=a, m=m: pay(pd_, f'付{s_[:2]}{m}月货款', '支-应付配件款', -a, '交行对公', party=s_)))
    # 外勤：施救费、客户返点（填车牌，从外勤绩效扣）；绩效＝产值×5%－返点－施救费，算在完工那个月，下个月 10 号跟工资一起发
    perf_by = {}
    for (d, plate, doc, emp, payer, otot) in ins_due:
        res = reb = 0
        if rnd.random() < 0.4:
            dd = d - dt.timedelta(days=rnd.randint(3, 6))
            if dd >= first:
                res = rnd.choice((80, 100, 120, 150))
                later.append((dd, lambda dd=dd, plate=plate, fee=res: pay(dd, f'{plate}拖车费', '支-背车费', -fee, '备用金-前台', ref=plate,
                                                                         party='安驰拖车')))
        if rnd.random() < 0.3:
            dd = d + dt.timedelta(days=rnd.randint(1, 5))
            if dd <= end:
                reb = _r2(otot * rnd.choice((0.01, 0.015)))
                later.append((dd, lambda dd=dd, plate=plate, reb=reb: pay(dd, f'{plate}客户返点', '支-业务费', -reb, '老板个人卡', ref=plate)))
        rd = d - dt.timedelta(days=rnd.randint(2, 6))
        base = None
        if payer in ins_names and rnd.random() < 0.3:
            base = _r2(otot * 0.9)
        book['wb'].append(dict(rd=max(rd, first), plate=plate, emp=emp, payer=payer if payer in ins_names else None, base=base,
                               note='按定损金额' if base else None))
        k = (emp, d.year, d.month)
        perf_by[k] = _r2(perf_by.get(k, 0) + _r2((base if base is not None else otot) * 0.05 - reb - res))
    # 每个月的固定开支、其他收入、工资、内部调账
    for (y, m) in months:
        nd = lambda day, y=y, m=m: D(y, m, day)
        later.append((nd(5), lambda nd=nd, m=m: pay(nd(5), f'付{m}月场地租金', '支-租金', -22000, '交行对公', party='金辉物业')))
        later.append((nd(8), lambda nd=nd, m=m: pay(nd(8), f'{m}月电费', '支-电费', -_r2(rnd.uniform(1500, 2300)), '交行对公')))
        later.append((nd(28), lambda nd=nd: pay(nd(28), '银行手续费', '支-财务费用', -7, '交行对公')))
        later.append((nd(15), lambda nd=nd, m=m: pay(nd(15), f'{m}月设备贷款还款', '支-还贷款', -3650.62, '交行对公', ref='GH-2025-01')))
        later.append((nd(18), lambda nd=nd, m=m: pay(nd(18), f'交{m - 1}月税费', '支-税费', -_r2(rnd.uniform(900, 1600)), '交行对公')))
        for day in (2, 9, 16, 23):
            later.append((nd(day), lambda nd=nd, day=day: pay(nd(day), '耗材（手套、清洗剂）', '支-耗材', -_r2(rnd.uniform(120, 260)),
                                                               '备用金-前台')))
            later.append((nd(day), lambda nd=nd, day=day: pay(nd(day), '本周洗车', '收-洗车', _r2(rnd.choice((280, 360, 420, 500))),
                                                               '现金')))
        later.append((nd(11), lambda nd=nd: pay(nd(11), '配件快递运费', '支-运费', -_r2(rnd.uniform(150, 380)), '备用金-前台')))
        later.append((nd(13), lambda nd=nd: pay(nd(13), '外勤加油、路费', '支-交通费', -_r2(rnd.uniform(200, 420)), '备用金-前台')))
        later.append((nd(19), lambda nd=nd: pay(nd(19), '客户招待', '支-招待费', -_r2(rnd.choice((300, 450, 600))), '老板个人卡')))
        later.append((nd(21), lambda nd=nd: pay(nd(21), '办公用品、打印纸', '支-办公费用', -_r2(rnd.uniform(150, 300)), '备用金-前台')))
        later.append((nd(25), lambda nd=nd: pay(nd(25), '员工聚餐', '支-员工福利', -_r2(rnd.uniform(500, 800)), '老板个人卡')))
        later.append((nd(26), lambda nd=nd: pay(nd(26), '救援车加油、保养', '支-车辆费用', -_r2(rnd.uniform(300, 600)), '老板个人卡')))
        later.append((nd(14), lambda nd=nd: pay(nd(14), '收旧电池、废机油', '收-废旧处理', _r2(rnd.uniform(300, 650)), '现金')))
        later.append((nd(27), lambda nd=nd, m=m: pay(nd(27), f'永安汽修厂{m}月挂靠点位', '收-挂靠点位', _r2(rnd.choice((800, 1000, 1200))),
                                                      '微信收款', party='永安汽修厂')))
        later.append((nd(6), lambda nd=nd: pay(nd(6), '发动机外修', '支-外修费', -_r2(rnd.choice((450, 600, 820))), '备用金-前台',
                                                party='兴旺外修')))
        if not small:
            for k, day in enumerate((7, 17)):
                pl = rnd.choice(car_plates['鸿运物流'])
                later.append((nd(day), lambda nd=nd, day=day, pl=pl: pay(nd(day), f'代办{pl}年检', '收-代办年检', 320, '微信收款', ref=pl)))
                later.append((nd(day + 1), lambda nd=nd, day=day, pl=pl: pay(nd(day + 1), f'{pl}年检费', '支-代办年检费', -200, '现金',
                                                                          party='机动车检测站', ref=pl)))
        # 备用金不够就从对公拨，微信、现金每周转进对公
        for day in (1, 8, 15, 22):
            later.append((nd(day), lambda nd=nd, day=day: topup(nd(day), '备用金-前台', '交行对公', 2000, 4000, '拨备用金')))
        for day in (7, 14, 21, 28):
            later.append((nd(day), lambda nd=nd, day=day: sweep(nd(day), '微信收款', '交行对公', 2000, '微信收款转对公')))
        later.append((nd(29), lambda nd=nd: sweep(nd(29), '现金', '建行对公', 1500, '现金存银行')))
        # 工资：10 号发上个月的
        pd_ = D(y, m, 10)
        if (y, m) == months[0]:
            for e in emps:
                later.append((pd_, lambda pd_=pd_, e=e: pay(pd_, f'发{e["name"]}5月工资', '支-工资社保', -e['w0'], '交行对公', party=e['name'])))
    for i, (y, m) in enumerate(months):
        for e in emps:
            other = 200 if e['post'] in ('机修', '钣金', '喷漆') and rnd.random() < 0.4 else 0
            tax = 0 if e['base'] < 5000 else _r2(rnd.choice((15, 30, 45)))
            book['gz'].append(dict(month=D(y, m, 1), name=e['name'], other=other or None, tax=tax or None))
        if i + 1 < len(months):
            ny, nm_ = months[i + 1]
            for e in emps:
                g = [r for r in book['gz'] if r['name'] == e['name'] and r['month'] == D(y, m, 1)][0]
                gross = e['base'] + e['allow'] + (g.get('other') or 0) + perf_by.get((e['name'], y, m), 0)
                net_wo_allow = _r2(gross - e['allow'] - e['ssp'] - (g.get('tax') or 0))
                pd_ = D(ny, nm_, 10)
                later.append((pd_, lambda pd_=pd_, e=e, a=net_wo_allow, m=m: pay(pd_, f'发{e["name"]}{m}月工资', '支-工资社保', -a, '交行对公',
                                                                                party=e['name'])))
                later.append((pd_, lambda pd_=pd_, e=e, m=m: pay(pd_, f'发{e["name"]}{m}月生活补贴', '支-应付生活补贴', -e['allow'], '现金',
                                                                party=e['name'])))
            ss = _r2(sum(e['ssp'] + e['ssc'] for e in emps) + sum((r.get('tax') or 0) for r in book['gz'] if r['month'] == D(y, m, 1)))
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
                      dict(date=D(2026, 10, 18), kind='补录直接领用', item='美孚机油4L', qty=2, amt=480, reason='自用车保养，系统没开领料'),
                      dict(date=D(2026, 11, 8), kind='补录入库', sup='恒通汽配', item='火花塞', qty=8, amt=1200, reason='漏录入库',
                           doc='HT-1108')]
        book['ys'] = [dict(date=D(2026, 11, 30), kind='应付', party='兴旺外修', cat='支-外修费', amt=1350, ref='桂A·H6611',
                           memo='11月变速箱外修（还没付）'),
                      dict(date=D(2026, 11, 28), kind='应收', party='鸿运物流', cat='收-代办年检', amt=640, memo='代办两台车年检（月结）')]
    else:
        book['bl'] = [dict(date=D(2026, 8, 31), kind='盘亏', amt=320, reason='8月盘点', doc='PD-2608')]
    later.sort(key=lambda t: t[0])
    for d, fn in later:
        if first <= d <= end:
            fn()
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
