"""10 厨具零售批发 示范版的资料（模拟的半年帐：开账 2026-06-01，6～11 月）。data() 返回每张表的行（test 的模型也用它）。"""
import random
from dfill import *

OPEN = d(2026, 6, 1)
MONTHS = [(2026, m) for m in range(6, 12)]

ITEMS = [  # code, name, spec, unit, cat, q0 门店, q0 仓库, unit cost, sell, safe
    ('SBE-01', '苏泊尔炒锅', '32cm', '口', '炒锅', 12, 30, 158, 299, 10),
    ('SBE-02', '苏泊尔不粘炒锅', '30cm', '口', '炒锅', 10, 24, 128, 239, 8),
    ('ASD-01', '爱仕达不粘锅', '28cm', '口', '炒锅', 8, 20, 96, 189, 8),
    ('SBE-03', '苏泊尔汤锅', '24cm', '口', '汤锅奶锅', 6, 18, 86, 169, 6),
    ('ASD-02', '爱仕达奶锅', '18cm', '口', '汤锅奶锅', 8, 16, 52, 99, 6),
    ('SBE-04', '不锈钢蒸锅', '三层28cm', '口', '蒸锅', 5, 12, 118, 229, 4),
    ('SBE-05', '苏泊尔压力锅', '4L', '口', '压力锅', 4, 10, 168, 329, 4),
    ('SLR-01', '双立人刀具套装', '五件套', '套', '刀具', 5, 10, 380, 699, 3),
    ('SLR-02', '双立人中片刀', '18cm', '把', '刀具', 10, 20, 118, 219, 6),
    ('ZB-01', '竹砧板', '大号', '块', '砧板', 15, 40, 28, 59, 10),
    ('ZB-02', '抗菌砧板', '中号', '块', '砧板', 12, 30, 35, 79, 8),
    ('XJD-01', '电饭煲', '4L', '台', '厨房小家电', 4, 12, 198, 359, 3),
    ('XJD-02', '电磁炉', '2200W', '台', '厨房小家电', 4, 10, 168, 299, 3),
    ('XJD-03', '豆浆机', '1.2L', '台', '厨房小家电', 3, 8, 189, 339, 2),
    ('ZJ-01', '燃气灶', '双眼嵌入式', '台', '灶具', 2, 6, 520, 899, 2),
    ('CJ-01', '陶瓷餐具套装', '16件', '套', '餐具', 6, 15, 89, 168, 5),
    ('CJ-02', '不锈钢筷勺套装', '10双', '套', '餐具', 10, 30, 25, 49, 10),
    ('HB-01', '烘焙模具套装', '6件', '套', '烘焙用具', 4, 10, 46, 89, 3),
    ('SN-01', '厨房置物架', '三层', '个', '厨房收纳', 5, 12, 68, 139, 4),
    ('SN-02', '调料收纳盒', '一套', '套', '厨房收纳', 10, 25, 22, 45, 8),
    ('PJ-01', '锅盖', '32cm', '个', '配件', 10, 30, 18, 35, 10),
    ('PJ-02', '炒锅手柄', '通用', '个', '配件', 15, 40, 6, 15, 10),
]
SUPPLIER_OF = {'SBE': '苏泊尔经销商', 'ASD': '爱仕达代理', 'SLR': '双立人代理', 'XJD': '苏泊尔经销商', 'ZJ-': '苏泊尔经销商',
               'ZB-': '永康五金厂', 'CJ-': '永康五金厂', 'HB-': '永康五金厂', 'SN-': '永康五金厂', 'PJ-': '永康五金厂'}

UNITS = [  # name, type, inv, ch, term, ar0, ap0, or0, op0, ni0, nr0, note
    ('零售客户', '客户', '否', '门店零售', None, None, None, None, None, None, None, '门店的零星客人'),
    ('全体员工', '员工', '否', None, None, None, None, None, None, None, None, '工资下个月 10 号发，月底计提的记在这里'),
    ('美居装饰', '客户', '否', '批发', 30, 12800, None, None, None, None, None, '装修公司，每月拿货'),
    ('城南厨具店', '客户', '否', '批发', 30, None, None, None, None, None, None, ''),
    ('华府酒店', '客户', '是', '工程酒店', 45, None, None, None, None, None, None, '酒店厨房改造'),
    ('金厨餐饮管理', '客户', '是', '工程酒店', 30, 8600, None, None, None, 8600, None, '连锁餐饮'),
    ('抖音小店', '客户', '否', '抖音', 7, None, None, None, None, None, None, '抖音小店的货款（平台结算到抖店钱包）'),
    ('网店平台', '客户', '否', '网店平台', 15, None, None, None, None, None, None, '拼多多、淘宝的货款'),
    ('苏泊尔经销商', '供应商', '是', None, 30, None, 23500, None, None, None, None, '苏泊尔锅具、小家电'),
    ('爱仕达代理', '供应商', '是', None, 30, None, None, None, None, None, None, ''),
    ('双立人代理', '供应商', '是', None, 30, None, 9800, None, None, None, None, '刀具'),
    ('永康五金厂', '供应商', '否', None, 30, None, None, None, None, None, None, '砧板、餐具、收纳、配件'),
    ('顺丰速运', '供应商', '否', None, 30, None, None, None, None, None, None, '发货运费月结'),
    ('商铺房东', '其他', '否', None, None, None, None, 10000, None, None, None, '门店房租，押金一万'),
    ('张敏', '员工', '否', None, None, None, None, None, None, None, None, '门店店长'),
    ('王芳', '员工', '否', None, None, None, None, None, None, None, None, '销售'),
    ('李强', '员工', '否', None, None, None, None, None, None, None, None, '仓库、送货'),
    ('兴业银行', '其他', '否', None, None, None, None, None, None, None, None, '流动资金贷款'),
]

ACCOUNTS = [('佳美商贸对公户', 1, '银行公户', 86000), ('佳美电商对公户', 2, '银行公户', 32000), ('现金', 1, '现金', 3500),
            ('微信', 1, '微信', 6200), ('支付宝', 1, '支付宝', 2800), ('抖店', 2, '平台钱包', 4500), ('老板个人卡', 1, '个人卡', 0)]


def data():
    """day by day from 开账 to 2026-11-30: purchases on the 5th, shop refills on Mondays, retail on Wednesdays and Saturdays,
    抖音 weekly, 网店 and 批发 monthly, two hotel jobs; money swept into 商贸对公户 every Monday so no account runs dry"""
    import datetime as dt_
    rnd = random.Random(20261212)
    it = {x[0]: x for x in ITEMS}
    xs, cg, kt, zj, fy, tz, fp, zc, qc = [], [], [], [], [], [], [], [], []
    shop = {x[0]: x[5] for x in ITEMS}
    wh = {x[0]: x[6] for x in ITEMS}
    bal = {a[0]: a[3] for a in ACCOUNTS}

    def sale(day, ch, unit, code, qty, price, from_shop, co=None, no=None, sales=None):
        st = shop if from_shop else wh
        qty = min(qty, st[code])
        if qty <= 0:
            return 0
        row = dict(date=day, ch=ch, unit=unit, item=code, qty=qty, price=price, no=no, sales=sales)
        if not from_shop and ch == '门店零售':
            row['loc'] = '仓库'
        if co and MULTI:
            row['co'] = co
        xs.append(row)
        st[code] -= qty
        return xr(qty * price)

    def cash(day, acc, amt, cat=None, unit=None, memo=None, bmon=None, peer=None, asset=None, no=None):
        amt = round(amt, 2)
        if amt == 0:
            return
        row = dict(date=day, acc=acc, memo=memo, unit=unit, no=no)
        row['inc' if amt > 0 else 'exp'] = abs(amt)
        for k, v in (('cat', cat), ('bmon', bmon), ('peer', peer), ('asset', asset)):
            if v:
                row[k] = v
        zj.append(row)
        bal[acc] += amt
        if peer:
            bal[peer] -= amt

    def sweep(day, acc, keep, to):
        if bal[acc] - keep > 100:
            amt = round(bal[acc] - keep, -2)
            cash(day, acc, -amt, None, None, f'{acc}转到{to}', peer=to)

    due = []                                      # (pay date, customer, amount, account)
    sf = {}                                       # month -> 快递月结
    day = OPEN
    end = d(2026, 11, 30)
    while day <= end:
        y, m, dd_ = day.year, day.month, day.day
        wd = day.weekday()
        nxt = lambda days: day + dt_.timedelta(days=days)
        # ---- purchases on the 5th (into 仓库), paid 90% early next month
        if dd_ == 5:
            buys = {}
            for code, x in it.items():
                target = round((x[5] + x[6]) * 1.3)
                have = shop[code] + wh[code]
                if have < target:
                    buys.setdefault(SUPPLIER_OF[code[:3]], []).append((code, target - have + rnd.randint(0, 3), x[7]))
            for k, (sup, lines) in enumerate(buys.items(), 1):
                no = f'CG{m:02d}05{k}'
                tot = 0
                for code, q, cost in lines:
                    pr = round(cost * (1.02 if m >= 9 else 1.0), 0)
                    cg.append(dict(date=day, unit=sup, no=no, item=code, qty=q, price=pr))
                    wh[code] += q
                    tot += xr(q * pr)
                if sup in ('苏泊尔经销商', '双立人代理'):
                    fp.append(dict(date=nxt(3), dir='收到', unit=sup, no=f'3301{m:02d}{k:02d}', kind='数电专票', amt=round(tot / 1.13, 2),
                                   tax=round(tot - round(tot / 1.13, 2), 2), ref=no))
                if m < 11:
                    due.append((d(y, m + 1, 3), sup, -round(tot * 0.9, 2), '佳美商贸对公户'))
        # ---- Monday: refill the shop from 仓库, sweep money into 商贸对公户
        if wd == 0:
            for code, x in it.items():
                need = x[5] - shop[code]
                q = min(need, wh[code])
                if shop[code] < x[5] * 0.5 and q >= 2:
                    kt.append(dict(date=day, type='调拨', item=code, qty=q, lf='仓库', lt='门店', memo='补门店货'))
                    shop[code] += q
                    wh[code] -= q
            sweep(day, '现金', 3000, '佳美商贸对公户')
            sweep(day, '微信', 5000, '佳美商贸对公户')
            sweep(day, '支付宝', 2000, '佳美商贸对公户')
        # ---- retail
        if wd in (2, 5):
            tot = 0
            for code in rnd.sample(list(it), 7):
                pr = it[code][8] if rnd.random() < 0.8 else round(it[code][8] * 0.9, 0)
                tot += sale(day, '门店零售', None, code, rnd.randint(3, 7), pr, True, sales=rnd.choice(['张敏', '王芳']))
            paid = 0
            for acc, share in (('微信', 0.6), ('现金', 0.25)):
                cash(day, acc, round(tot * share, 2), '销售收款', '零售客户', '门店零售收款')
                paid += round(tot * share, 2)
            cash(day, '支付宝', tot - paid, '销售收款', '零售客户', '门店零售收款')
            if rnd.random() < 0.3:
                cash(day, '现金', -rnd.choice([20, 30, 45]), '停车费', None, '送货停车')
        # ---- 抖音 weekly (仓库, 佳美电商), settled two days later into 抖店
        if dd_ in (7, 14, 21, 28):
            tot = 0
            for code in rnd.sample(['SBE-02', 'ASD-01', 'ASD-02', 'ZB-02', 'CJ-02', 'SN-02', 'PJ-01'], 4):
                tot += sale(day, '抖音', '抖音小店', code, rnd.randint(4, 9), round(it[code][8] * 0.85, 0), False, co='佳美电商',
                            no=f'DY{m:02d}{dd_:02d}')
            due.append((nxt(2), '抖音小店', tot, '抖店'))
            cash(nxt(1) if nxt(1).month == m else day, '抖店', -rnd.choice([300, 400, 500]), '抖音投流', None, '千川投流')
        if dd_ in (9, 16, 23, 30) and m >= 6:
            pass
        # ---- 网店平台 on the 25th, paid on the 10th next month
        if dd_ == 25:
            tot = 0
            for code in rnd.sample(['SBE-03', 'SBE-04', 'XJD-01', 'XJD-02', 'HB-01'], 3):
                tot += sale(day, '网店平台', '网店平台', code, rnd.randint(2, 4), round(it[code][8] * 0.88, 0), False, co='佳美电商')
            if m < 11:
                due.append((d(y, m + 1, 10), '网店平台', tot, '佳美电商对公户'))
        # ---- 批发
        if dd_ == 12:
            tot = 0
            for code in rnd.sample(['SBE-01', 'SBE-02', 'ZB-01', 'CJ-01', 'SN-01', 'PJ-02'], 4):
                tot += sale(day, '批发', '美居装饰', code, rnd.randint(10, 18), round(it[code][8] * 0.7, 0), False, no=f'PF{m:02d}12')
            if m < 11:
                due.append((d(y, m + 1, 8), '美居装饰', round(tot * (0.8 if m < 10 else 1.0), 2), '佳美商贸对公户'))
        if dd_ == 18 and m % 2 == 0:
            tot = 0
            for code in ('ZB-02', 'CJ-02', 'PJ-01'):
                tot += sale(day, '批发', '城南厨具店', code, rnd.randint(8, 15), round(it[code][8] * 0.72, 0), False, no=f'PF{m:02d}18')
            if m < 11:
                due.append((d(y, m + 1, 20), '城南厨具店', tot, '佳美商贸对公户'))
        # ---- 工程酒店
        if (m, dd_) in ((7, 20), (10, 20)):
            tot = 0
            for code, q in (('SBE-01', 10), ('SBE-04', 6), ('ZJ-01', 3), ('SLR-01', 3)):
                tot += sale(day, '工程酒店', '华府酒店', code, q, round(it[code][8] * 0.85, 0), False, no=f'GC{m:02d}20')
            fp.append(dict(date=nxt(2), dir='开出', unit='华府酒店', no=f'2644000{m:02d}2201', kind='数电专票', amt=round(tot / 1.13, 2),
                           tax=round(tot - round(tot / 1.13, 2), 2), ref=f'GC{m:02d}20'))
            due.append((d(y, m + 1, 28), '华府酒店', tot, '佳美商贸对公户'))
        if (m, dd_) == (8, 16):
            tot = 0
            for code, q in (('SBE-05', 6), ('XJD-01', 4), ('CJ-01', 10)):
                tot += sale(day, '工程酒店', '金厨餐饮管理', code, q, round(it[code][8] * 0.85, 0), False, no='GC0816')
            due.append((d(2026, 9, 25), '金厨餐饮管理', round(tot * 0.5 + 8600, 2), '佳美商贸对公户'))
            fp.append(dict(date=nxt(2), dir='开出', unit='金厨餐饮管理', no='26440000081801', kind='数电普票', amt=8600, tax=None))
        # ---- money that comes in / goes out today (customer payments, supplier payments)
        for pay, unit, amt, acc in [x for x in due if x[0] == day]:
            if amt > 0:
                cash(day, acc, amt, '销售收款', unit, f'{unit}货款')
            else:
                cash(day, acc, amt, '采购进货', unit, f'付{unit}货款')
        # ---- monthly expenses
        if dd_ == 10 and m > 6:
            cash(day, '佳美商贸对公户', -7800, '销售人员职工薪酬', None, f'张敏、王芳 {_prev(y, m).month} 月工资', bmon=_prev(y, m))
            cash(day, '佳美商贸对公户', -4500, '管理人员职工薪酬', None, f'李强 {_prev(y, m).month} 月工资', bmon=_prev(y, m))
        if (m, dd_) == (6, 30):
            cash(day, '佳美商贸对公户', -7800, '销售人员职工薪酬', None, '张敏、王芳 6 月工资')
            cash(day, '佳美商贸对公户', -4500, '管理人员职工薪酬', None, '李强 6 月工资')
        if dd_ == 15:
            cash(day, '佳美商贸对公户', -1900, '社保医保', None, '社保')
        if dd_ == 18:
            cash(day, '佳美商贸对公户', -round(rnd.uniform(780, 1100), 2), '水电费', None, '门店水电')
        if dd_ == 19:
            cash(day, '微信', -199, '话费', None, '店里宽带话费')
        if dd_ == 21:
            cash(day, '现金', -rnd.choice([80, 120, 160]), '伙食费', None, '午饭')
        if dd_ == 9:
            cash(day, '现金', -rnd.choice([150, 200]), '交通费', None, '送货油费')
        if dd_ == 6 and m > 6:
            cash(day, '佳美商贸对公户', -sf[m - 1], '付欠的费用', '顺丰速运', f'付{m - 1}月快递费')
        if dd_ == 27:
            sweep(day, '抖店', 3000, '佳美电商对公户')
            cash(day, '抖店', 0, None)
        if dd_ == 28:
            sf[m] = round(rnd.uniform(900, 1500), 2)
            fy.append(dict(date=day, unit='顺丰速运', cat='发货运费', amt=sf[m], no=f'SF{m:02d}', memo=f'{m}月快递月结'))
            cash(day, '佳美商贸对公户', -round(rnd.uniform(20, 40), 2), '银行手续费', None, '转账手续费')
            sweep(day, '佳美电商对公户', 20000, '佳美商贸对公户')
        if dd_ == 15 and m in (7, 10):
            cash(day, '佳美商贸对公户', -round(rnd.uniform(2600, 3200), 2), '税金及附加', None, '季度增值税及附加')
        if dd_ == 14 and m in (7, 9, 11):
            cash(day, '微信', -rnd.choice([380, 520, 660]), '业务招待费', None, '请客户吃饭')
        if (m, dd_) == (8, 24):
            cash(day, '现金', -260, '售后维修费', None, '燃气灶上门维修')
            cash(day, '现金', -180, '配件费', None, '售后配件')
        if dd_ == 30 and m >= 7:
            cash(day, '佳美商贸对公户', -250 if m < 10 else -167, '利息支出', '兴业银行', '贷款利息')
        # ---- one-offs
        if day == d(2026, 6, 3):
            cash(day, '佳美商贸对公户', -24000, '付欠的费用', '商铺房东', '付半年房租（6～11 月）')
        if day == d(2026, 7, 2):
            cash(day, '佳美商贸对公户', 50000, '借入款', '兴业银行', '流动资金贷款')
        if day == d(2026, 10, 2):
            cash(day, '佳美商贸对公户', -20000, '归还借款', '兴业银行', '还贷款一部分')
        if day == d(2026, 9, 10):
            cash(day, '佳美商贸对公户', -10000, '老板取款', None, '老板拿走')
        if day == d(2026, 8, 5):
            cash(day, '现金', -2000, '员工借支', '王芳', '王芳借支')
        if day == d(2026, 10, 5):
            cash(day, '现金', 2000, '员工借支', '王芳', '王芳还借支')
        if day == d(2026, 11, 3):
            cash(day, '老板个人卡', -1800, '办公费', None, '老板垫付打印机墨盒')
        if day == d(2026, 8, 15):
            cash(day, '佳美商贸对公户', -40000, '购置资产', None, '送货车首付', asset='ZC-003')
        if day == d(2026, 9, 15):
            cash(day, '佳美商贸对公户', -28000, '购置资产', None, '送货车尾款', asset='ZC-003')
        if day == d(2026, 11, 20):
            cash(day, '现金', 800, '购置资产', None, '卖旧收银电脑', asset='ZC-002')
        if day == d(2026, 8, 9):
            cg.append(dict(date=day, unit='爱仕达代理', no='TH0809', item='ASD-01', qty=-3, price=96, note='质量问题退货'))
            wh['ASD-01'] -= 3
        if day == d(2026, 9, 6):
            cg.append(dict(date=day, unit='永康五金厂', no='YF0906', amt=120, note='进货运费'))
        if day == d(2026, 9, 30):
            kt.append(dict(date=day, type='盘亏', item='PJ-02', qty=2, lf='门店', memo='月底盘点少了'))
            shop['PJ-02'] -= 2
        if day == d(2026, 10, 15):
            kt.append(dict(date=day, type='报损', item='CJ-01', qty=1, lf='仓库', memo='搬运摔坏'))
            wh['CJ-01'] -= 1
        if day == d(2026, 11, 30):
            kt.append(dict(date=day, type='盘盈', item='ZB-01', qty=2, lt='仓库', amt=56, memo='月底盘点多了'))
            wh['ZB-01'] += 2
        day = nxt(1)
    fy.insert(0, dict(date=d(2026, 6, 1), unit='商铺房东', cat='房租', amt=24000, n=6, memo='门店房租 6～11 月'))
    fy.append(dict(date=d(2026, 11, 28), unit='商铺房东', cat='房租', amt=24000, n=6, bmon=d(2026, 12, 1), memo='门店房租 12～次年 5 月'))
    # 11 月的工资 12 月 10 号才发：月底计提
    fy.append(dict(date=d(2026, 11, 30), unit='全体员工', cat='销售人员职工薪酬', amt=7800, no='JT2611', memo='张敏、王芳 11 月工资（计提，12月10日发）'))
    fy.append(dict(date=d(2026, 11, 30), unit='全体员工', cat='管理人员职工薪酬', amt=4500, no='JT2611', memo='李强 11 月工资（计提，12月10日发）'))
    tz.append(dict(date=d(2026, 7, 28), unit='美居装饰', type='销售折让抹零', amt=35, memo='货款抹零'))
    tz.append(dict(date=d(2026, 10, 30), unit='苏泊尔经销商', type='采购返利减免', amt=1200, memo='三季度返利'))
    tz.append(dict(date=d(2026, 11, 26), unit='美居装饰', type='坏账核销', amt=180, memo='尾数收不回'))
    fp.append(dict(date=d(2026, 9, 26), dir='开出', unit='金厨餐饮管理', no='26440000092601', kind='数电专票', amt=3400, tax=442,
                   ref='GC0816'))
    zc.append(dict(code='ZC-001', name='门店货架', cat='办公家具', date=d(2025, 3, 10), cost=18000, use='销售'))
    zc.append(dict(code='ZC-002', name='收银电脑', cat='电子设备', date=d(2025, 11, 20), cost=4600, use='销售', ddate=d(2026, 11, 20),
                   dprice=800))
    zc.append(dict(code='ZC-003', name='送货车', cat='运输工具', date=d(2026, 8, 15), cost=68000, use='销售'))
    qc.append(dict(item='实收资本', amt=100000))
    key = lambda r: r['date']
    fp.sort(key=key)
    cg.sort(key=key)
    return dict(xs=xs, cg=cg, kt=kt, zj=zj, fy=fy, tz=tz, fp=fp, zc=zc, qc=qc, bal=bal, shop=shop, wh=wh)


def _prev(y, m):
    return d(y, m - 1, 1) if m > 1 else d(y - 1, 12, 1)


EXTRA_CATS = [('付欠的费用', '付款', '', '付费用登记里欠的（房租、快递月结）')]


def book():
    from ind_kitchen import CFG
    cats = list(CFG['categories'])
    at = [i for i, c in enumerate(cats) if c[1] == '付款'][-1] + 1
    cats[at:at] = EXTRA_CATS
    D = data()
    return dict(
        settings=dict(name='佳美厨具', open=OPEN, term=30, retail='零售客户', loc_buy='仓库'),
        companies=list(CFG['companies']),
        accounts=ACCOUNTS,
        categories=cats,
        lists=dict(loc=list(CFG['locations']), ch=[c for c, _ in CFG['channels']], chloc=[l_ for _, l_ in CFG['channels']],
                   icat=list(CFG['item_cats'])),
        units=[{k: v for k, v in zip(('name', 'type', 'inv', 'ch', 'term', 'ar0', 'ap0', 'or0', 'op0', 'ni0', 'nr0', 'note'), u)
                if v is not None and v != ''} for u in UNITS],
        items=[dict(code=x[0], name=x[1], spec=x[2], unit=x[3], cat=x[4], q0_1=x[5], q0_2=x[6], v0=round((x[5] + x[6]) * x[7], 2),
                    buy=x[7], sell=x[8], safe=x[9]) for x in ITEMS],
        rows={k: D[k] for k in ('xs', 'cg', 'kt', 'zj', 'fy', 'tz', 'fp', 'zc', 'qc')},
    )


def fill(wb):
    from tbook import fill_book
    fill_book(wb, book())


def fill_report(wb):
    wb['往来对账单']['B3'] = '美居装饰'
