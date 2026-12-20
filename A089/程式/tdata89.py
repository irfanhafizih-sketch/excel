"""A made-up drug-agent book for test89 / 示范 (第四版, her 12-20 layout): 开账 2026-07-01, 2026-06 … 2027-01 (crosses a year).
Not her data. book(clean) → {'cells': {sheet: {(row, col): value}}, 'used': {light sheet: rows}}; clean=False adds rows with mistakes
(each one a red or orange problem). fill(wb, book) writes it; views(): the 首页 / report selections the test looks at."""
import datetime as dt
import random
from layout89 import *

D = lambda y, m, d: dt.datetime(y, m, d)
OPEN = D(2026, 7, 1)
CO_NAME = '天津康源医药供应链有限公司'

ACCOUNTS = [('工行基本户', 80000), ('招商银行卡', 30000), ('微信', 6000), ('现金', 2000)]
CATS = [  # (name, type, 利润表项目, note)
    ('收客户回款', '收货款', '', '客户、商业打来的货款'), ('收业务员底价款', '收货款', '', '底价结算的业务员交的底价'),
    ('快递代收回款', '收货款', '', '快递公司转回的代收货款'), ('付采购货款', '付货款', '', ''), ('付商业费用', '付商业费用', '', ''),
    ('付业务高开返点', '高开返点', '', ''), ('付后勤工资', '发工资', '', ''), ('付直营店员红包', '付返利红包', '', ''),
    ('付快递费用', '费用', '配送成本', ''), ('付直营连锁支出', '费用', '返点成本', ''), ('付房租费用', '费用', '房租', ''),
    ('付社保费用', '费用', '保险', ''), ('付办公用品费用', '费用', '办公用品', ''), ('付汇款手续费', '费用', '交易手续费', ''),
    ('付其他费用', '费用', '', ''), ('收业务员高开税金款', '收费用', '', '业务员交的开票税点'), ('收业务员快递款', '收费用', '配送成本', ''),
    ('收厂家奖励返利', '其他收入', '营业返利', ''), ('收其他收入', '其他收入', '', ''), ('上游保证金', '上游保证金', '', ''),
    ('下游保证金', '下游保证金', '', ''), ('银行借款', '借款', '', ''), ('备用金借支', '往来款', '', ''), ('股东往来', '股东往来', '', ''),
    ('内部转账', '内部转账', '', '')]
BIZ = [
    dict(code='01', name='沧州华康医药', full='沧州华康医药有限公司', type='过票商业', region='沧州', r1=0.02, b1='出库金额（票面金额）',
         r2=0.01, r3a=0.09, t3=20000, r3b=0.13, paper='资质2元一本', s_noinv=0.035, s_inv=0.165, e_hi=450, e_mid='≥225元<450元',
         e_lo='<225元', e_half=0.5),
    dict(code='02', name='冀中医药物流', full='冀中医药物流有限公司', type='过票商业', region='沧州', r1=2, b1='出库金额（票面金额）',
         r3b=0.13, s_noinv=0.035, s_inv=0.165),
    dict(code='03', name='承德康宁医药', full='承德康宁医药有限公司', type='过票商业', region='承德', r1=0.03, b1='进货金额',
         r3b=0.13, paper='资质4元一本', s_inv=0.13, b3='开票减底价'),
    dict(code='04', name='安徽同济医药', full='安徽同济医药有限公司', type='厂家直发', region='安徽', r1=0.02, b1='高开金额', r3b=0.13),
    dict(code='05', name='天津康源', full=CO_NAME, type='自营', region='天津', s_inv=0.13)]
SETTLES = [  # (name, who, gkr, days, note, fast)
    ('代收货款', '商业', '按回款', 0, '商业代收客户的货款再打给我们', '是'), ('次月统结', '业务员', '按回款', 0, '业务员按底价交款', ''),
    ('预付款', '客户', '按回款', 0, '先付款再发货', ''), ('货到付款', '客户', '按回款', 0, '', ''),
    ('业务帐期', '客户', '按回款', 30, '', ''), ('直营帐期', '客户', '按回款', 60, '', '')]
PERSONS = [
    dict(code='01', name='孟立', dept='公司', rtype='后勤', rule='基本工资+工龄+社保'), dict(code='02', name='许晴', dept='公司', rtype='后勤'),
    dict(code='03', name='直营', dept='公司', rtype='公司', rule='直营：没有底价'), dict(code='04', name='保定代理', dept='代理', rtype='公司'),
    dict(code='05', name='邯郸代理', dept='代理', rtype='公司'),
    dict(code='11', name='韩东', dept='天津', rtype='业务员'), dict(code='12', name='宋佳', dept='天津', rtype='业务员'),
    dict(code='13', name='唐鹏', dept='唐山', rtype='业务员'), dict(code='14', name='高远', dept='承德', rtype='业务员', fa='不发'),
    dict(code='15', name='魏明', dept='石家庄', rtype='业务员', fa='不发')]
PRODUCTS = [  # code, name, unit, sup, cost, dj, gh, cat, gift
    ('001', '六味地黄丸', '盒', '安徽同济医药有限公司', 12.5, 14.5, 19, '中成药丸剂', None),
    ('002', '逍遥丸', '盒', '安徽同济医药有限公司', 12.5, 14.5, 19, '中成药丸剂', None),
    ('003', '归脾丸', '盒', '安徽同济医药有限公司', 10, 12.5, 17, '中成药丸剂', None),
    ('004', '补血口服液', '盒', '河南康泰医药有限公司', 12, 17.9, 38, None, None),
    ('005', '营养混悬剂400克', '桶', '珠海康力医药有限公司', 95, 138, 248, '营养混悬剂', None),
    ('006', '营养混悬剂800克', '桶', '珠海康力医药有限公司', 160, 266, 490, '营养混悬剂', None),
    ('007', '钙泡腾片', '盒', '珠海康力医药有限公司', 37, 55, 98, None, None),
    ('008', '感冒分散片', '盒', '浙江华盛医药有限公司', 3.8, 4.8, 6.5, None, None),
    ('009', '木糖醇燕窝', '盒', '北京燕坊生物科技有限公司', 75, 95, 149, None, None),
    ('010', '玻璃杯', '个', '徐州明亮玻璃制品有限公司', 1.6, None, None, None, '营养混悬剂')]
CUSTOMERS = [  # name, region, sp, biz, ktype, settle
    ('天津仁和堂药店', '天津', '韩东', '沧州华康医药', '单体药店', '代收货款'), ('天津福安大药房', '天津', '韩东', '冀中医药物流', '单体药店', '业务帐期'),
    ('静海王庄卫生室', '天津', '宋佳', '沧州华康医药', '诊所卫生室', '代收货款'), ('唐山益民药房连锁', '唐山', '唐鹏', '冀中医药物流', '连锁', '业务帐期'),
    ('承德康安药店', '承德', '高远', '承德康宁医药', '单体药店', '次月统结'), ('石家庄恒顺大药房', '石家庄', '魏明', '沧州华康医药', '单体药店', '次月统结'),
    ('河北安泰连锁', '保定', '直营', '冀中医药物流', '连锁', '直营帐期'), ('秦皇岛康华连锁', '秦皇岛', '直营', '安徽同济医药', '连锁', '直营帐期'),
    ('保定济民药房', '保定', '保定代理', '沧州华康医药', '代理', '预付款'), ('邯郸惠民药店', '邯郸', '邯郸代理', '天津康源', '代理', '预付款'),
    ('天津和平诊所', '天津', '宋佳', '天津康源', '诊所卫生室', '货到付款'), ('唐山德康药房', '唐山', '唐鹏', '安徽同济医药', '单体药店', '业务帐期')]
OPENING = [  # item, obj, amt, note, st
    ('应收账款', '河北安泰连锁', 18600, '6 月的货', ''), ('应收账款', '唐山益民药房连锁', 6400, '', '已付清'),
    ('应付货款', '珠海康力医药有限公司', 24000, '', ''), ('应收保证金', '珠海康力医药有限公司', 30000, '', ''),
    ('应付保证金', '保定代理', 5000, '', ''), ('借款', '工商银行', 100000, '一年', ''), ('应付高开返点', '韩东', 1800, '6 月的高开', ''),
    ('应付工资', '孟立', 6200, '6 月工资', ''), ('库存商品（无数量）', '赠品', 500, '', '')]
KC_OPEN = {1: ('沧州华康医药', [('六味地黄丸', 300), ('逍遥丸', 200), ('归脾丸', 150), ('补血口服液', 120), ('营养混悬剂400克', 40),
                         ('玻璃杯', 500)]),
      2: ('冀中医药物流', [('补血口服液', 80), ('感冒分散片', 400), ('营养混悬剂400克', 20)]),
      3: ('承德康宁医药', [('六味地黄丸', 100), ('钙泡腾片', 30)]),
      4: ('天津康源', [('木糖醇燕窝', 20)])}
PRICE_CHANGES = [(D(2026, 9, 1), '营养混悬剂400克', 98, None, None, '厂家调价'), (D(2026, 11, 15), '六味地黄丸', None, 15, None, '底价调整'),
                 (D(2026, 11, 15), '六味地黄丸', None, 15.5, None, '同一天又改了一次')]

MONTHS = [(2026, 7), (2026, 8), (2026, 9), (2026, 10), (2026, 11), (2026, 12), (2027, 1)]


def _gh(name):
    return {p[1]: p[6] for p in PRODUCTS}[name]


def book(clean=True):
    rnd = random.Random(20261220)
    cells = {}

    def put(sheet, r, c, v):
        if v is not None and v != '':
            cells.setdefault(sheet, {})[(r, c)] = v

    # ---- 基础资料
    put(JC, SET['name'], 'B', CO_NAME)
    put(JC, SET['open'], 'B', OPEN)
    put(JC, SET['scope'], 'B', '沧州华康医药')
    put(JC, SET['kdpre'], 'B', 1200)
    put(JC, SET['kdkw'], 'B', '京东代收')
    put(JC, SET['asof'], 'B', D(2027, 1, 20))
    for i, (n, a) in enumerate(ACCOUNTS):
        put(JC, JR0 + i, ACCc['name'], n)
        put(JC, JR0 + i, ACCc['open'], a)
    for i, row in enumerate(CATS):
        for j, k in enumerate(('name', 'type', 'item', 'note')):
            put(JC, JR0 + i, CATc[k], row[j])
    for i, d in enumerate(BIZ):
        for k, v in d.items():
            put(SY, SY_R0 + i, SYc[k], v)
    for i, row in enumerate(SETTLES):
        for k, v in zip(('name', 'who', 'gkr', 'days', 'note', 'fast'), row):
            put(KH, JS_R0 + i, JSc[k], v)
    for i, (n, reg, sp, biz, kt, st) in enumerate(CUSTOMERS):
        for k, v in dict(code=f'{i + 1:02d}', name=n, region=reg, sp=sp, biz=biz, ktype=kt, settle=st).items():
            put(KH, KH_R0 + i, KHc[k], v)
    for i, d in enumerate(PERSONS):
        for k, v in d.items():
            put(RY, RY_R0 + i, RYc[k], v)
    for i, (code, n, unit, sup, cost, dj, gh, cat, gift) in enumerate(PRODUCTS):
        for k, v in dict(code=code, name=n, unit=unit, sup=sup, cost=cost, dj=dj, gh=gh, cat=cat, gift=gift).items():
            put(SP, SP_R0 + i, SPc[k], v)
    for i, (d, p, c, dj, gh, nt) in enumerate(PRICE_CHANGES):
        for k, v in dict(date=d, prod=p, cost=c, dj=dj, gh=gh, note=nt).items():
            put(JG, JG_R0 + i, JGc[k], v)
    for i, row in enumerate(OPENING):
        for k, v in zip(('item', 'obj', 'amt', 'note', 'st'), row):
            put(QY, QY_R0 + i, QYc[k], v)
    for b, (biz, items) in KC_OPEN.items():
        C = kc_cols(b)
        put(KC, KC_HR, C['biz'], biz)
        for i, (p, q) in enumerate(items):
            put(KC, KC_R0 + i, C['no'], i + 1)
            put(KC, KC_R0 + i, C['prod'], p)
            put(KC, KC_R0 + i, C['q0'], q)
            put(KC, KC_R0 + i, C['safe'], 50)
    put(BZ, BZ_R0, BZLc['no'], 1)
    put(BZ, BZ_R0, BZLc['fac'], '珠海康力医药有限公司')
    put(BZ, BZ_R0, BZLc['amt'], 30000)
    put(BZ, BZ_R0, BZRc['no'], 1)
    put(BZ, BZ_R0, BZRc['agent'], '保定代理')
    put(BZ, BZ_R0, BZRc['amt'], 5000)
    # 任务登记: 业务员每月 (left), 全年的 (right)
    for i, (ym_, sp, tg) in enumerate((('2026-11', '韩东', 20000), (202612, '宋佳', 15000), (D(2026, 10, 1), '唐鹏', 12000),
                                        ('2026年12月', '高远', 8000))):
        put(RW, RW_R0 + i, RWLc['ym'], ym_)
        put(RW, RW_R0 + i, RWLc['sp'], sp)
        put(RW, RW_R0 + i, RWLc['target'], tg)
    for i, (y, obj, prod, mt, tg, pre) in enumerate(((2026, '天津仁和堂药店', '', '销售额', 50000, None),
                                                     (2026, '韩东', '六味地黄丸', '销售数量', 300, 20),
                                                     ('2026-11', '珠海康力医药有限公司', '', '进货额', 20000, None),
                                                     (2026, '沧州华康医药', '所有产品', '进货数量', 1000, None),
                                                     (2026, '唐鹏', '', '毛利', 10000, None))):
        for k, v in dict(y=y, obj=obj, prod=prod, metric=mt, target=tg, pre=pre).items():
            put(RW, RW_R0 + i, RWRc[k], v)

    # ---- 采购录入 (per month: each 过票商业 and the 自营 one get stock; one row shipped before 开账, one still in transit)
    gj = []
    sup_of = {p[1]: p[3] for p in PRODUCTS}
    gj.append(dict(date=D(2026, 6, 25), idate=D(2026, 7, 3), biz='沧州华康医药', prod='六味地黄丸', qty=200, price=12.5, terms='帐期',
                   st='已付清'))
    plan = [('沧州华康医药', ['六味地黄丸', '逍遥丸', '归脾丸', '补血口服液', '营养混悬剂400克']),
            ('冀中医药物流', ['补血口服液', '感冒分散片', '营养混悬剂400克', '营养混悬剂800克']),
            ('承德康宁医药', ['六味地黄丸', '钙泡腾片']), ('天津康源', ['木糖醇燕窝', '玻璃杯'])]
    for y, m in MONTHS:
        for biz, prods in plan:
            for p in prods:
                if rnd.random() < 0.35:
                    continue
                q = rnd.choice([50, 80, 100, 120, 200]) if p != '玻璃杯' else 300
                d = D(y, m, rnd.randint(1, 20))
                gj.append(dict(date=d, idate=d + dt.timedelta(days=rnd.randint(2, 6)), biz=biz, prod=p, qty=q,
                               terms='帐期', st='已付清' if (y, m) < (2026, 12) else '未付清'))
    gj[1]['disc'] = 300
    gj[-1]['idate'] = None                       # still in transit
    gj[-2]['price'] = 11.8                       # a typed 进货价
    gj.sort(key=lambda d: d['date'])
    for i, d in enumerate(gj):
        r = GJ_R0 + i
        for k, v in d.items():
            if k == 'sup':
                continue
            put(GJ, r, GJc[k], v)
        put(GJ, r, GJc['sup'], sup_of[d['prod']])
        if i % 3 == 0:
            put(GJ, r, GJc['invst'], '是')

    # ---- 销售录入
    xs = []
    custs = [c[0] for c in CUSTOMERS]
    sell = {'天津仁和堂药店': ['六味地黄丸', '逍遥丸', '补血口服液'], '天津福安大药房': ['补血口服液', '感冒分散片'],
            '静海王庄卫生室': ['归脾丸', '六味地黄丸'], '唐山益民药房连锁': ['营养混悬剂400克', '感冒分散片', '营养混悬剂800克'],
            '承德康安药店': ['六味地黄丸', '钙泡腾片'], '石家庄恒顺大药房': ['逍遥丸', '归脾丸'],
            '河北安泰连锁': ['补血口服液', '营养混悬剂400克'], '秦皇岛康华连锁': ['六味地黄丸', '逍遥丸'],
            '保定济民药房': ['六味地黄丸', '营养混悬剂400克'], '邯郸惠民药店': ['木糖醇燕窝'], '天津和平诊所': ['木糖醇燕窝'],
            '唐山德康药房': ['归脾丸', '六味地黄丸']}
    for y, m in MONTHS:
        last_day = (D(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)).day
        for _ in range(16):
            c = rnd.choice(custs)
            d = D(y, m, rnd.randint(1, last_day if (y, m) != MONTHS[-1] else 20))
            for p in rnd.sample(sell[c], k=min(len(sell[c]), rnd.randint(1, 2))):
                q = rnd.choice([2, 5, 10, 20, 30])
                row = dict(date=d, cus=c, prod=p, qty=q)
                if rnd.random() < 0.5:
                    row['price'] = round(_gh(p) * rnd.choice([0.9, 1.0, 1.05, 1.1]), 2)
                row['inv'] = rnd.choice(['是', '否', '否'])
                if rnd.random() < 0.25:
                    row['exp'] = rnd.choice([12, 18, 25])
                old = (y, m) < (2026, 11)
                row['st'] = '已付清' if (old and rnd.random() < 0.85) else rnd.choice(['未付清', '已付清', '部分清', ''])
                xs.append(row)
                if p.startswith('营养混悬剂') and rnd.random() < 0.6:
                    xs.append(dict(date=d, cus=c, prod='玻璃杯', qty=q, price=0, inv='否', st=row['st']))
    xs.append(dict(date=D(2026, 9, 12), cus='天津仁和堂药店', prod='六味地黄丸', qty=-5, inv='否', st='已付清'))   # a return
    xs.append(dict(date=D(2026, 10, 8), cus='天津仁和堂药店', prod='逍遥丸', qty=10, price=13.9, inv='否', st='已付清'))  # below 底价
    xs.append(dict(date=D(2026, 11, 3), cus='廊坊新客户药店', biz='沧州华康医药', sp='直营', prod='归脾丸', qty=6, inv='否',
                   st='未付清', settle='货到付款'))          # a customer not registered yet
    xs.append(dict(date=D(2026, 12, 5), cus='天津福安大药房', prod='感冒分散片', qty=40, inv='是', st='未付清', biz='沧州华康医药',
                   sp='宋佳', exp=30))
    xs.sort(key=lambda d: d['date'])
    for i, d in enumerate(xs):
        r = XS_R0 + i
        for k, v in d.items():
            put(XS, r, XSc[k], v)

    # ---- 资金录入
    zj = []
    for y, m in MONTHS:
        d = lambda dd: D(y, m, dd)
        zj += [dict(date=d(3), acct='工行基本户', memo=f'{m}月房租', out=5000, cat='付房租费用'),
               dict(date=d(5), acct='招商银行卡', memo='客户回款', inc=rnd.choice([15000, 18000, 22000]), cat='收客户回款'),
               dict(date=d(6), acct='招商银行卡', memo='沧州华康京东代收货款', inc=rnd.choice([3000, 4200, 5100]), cat='收客户回款'),
               dict(date=d(8), acct='工行基本户', memo='付采购货款', out=rnd.choice([20000, 25000, 30000]), cat='付采购货款'),
               dict(date=d(10), acct='微信', memo=f'{m}月后勤工资', out=9800, cat='付后勤工资', obj='孟立'),
               dict(date=d(12), acct='微信', memo='业务员高开返点', out=rnd.choice([3000, 4500]), cat='付业务高开返点', obj='韩东'),
               dict(date=d(13), acct='微信', memo='业务员高开返点', out=rnd.choice([1500, 2500]), cat='付业务高开返点', obj='唐鹏'),
               dict(date=d(15), acct='工行基本户', memo='付商业费用', out=rnd.choice([1500, 2500]), cat='付商业费用', obj='沧州华康医药'),
               dict(date=d(16), acct='微信', memo='快递费', out=rnd.choice([300, 450, 520]), cat='付快递费用'),
               dict(date=d(18), acct='工行基本户', memo='社保', out=2600, cat='付社保费用'),
               dict(date=d(20), acct='招商银行卡', memo='汇款手续费', out=15, cat='付汇款手续费'),
               dict(date=d(21), acct='微信', memo='店员红包', out=rnd.choice([200, 300]), cat='付直营店员红包', obj='河北安泰连锁'),
               dict(date=d(22), acct='微信', memo='收业务员开票税点', inc=rnd.choice([80, 120]), cat='收业务员高开税金款', obj='高远'),
               dict(date=d(23), acct='招商银行卡', memo='高远交底价款', inc=rnd.choice([2500, 3200]), cat='收业务员底价款', obj='高远'),
               dict(date=d(24), acct='工行基本户', memo='转招商', out=5000, cat='内部转账', peer='招商银行卡')]
    zj += [dict(date=D(2026, 7, 2), acct='工行基本户', memo='交厂家保证金', out=10000, cat='上游保证金', obj='浙江华盛医药有限公司'),
           dict(date=D(2026, 7, 9), acct='现金', memo='备用金', out=1000, cat='备用金借支', obj='许晴'),
           dict(date=D(2026, 8, 30), acct='工行基本户', memo='厂家返利', inc=3600, cat='收厂家奖励返利'),
           dict(date=D(2026, 9, 18), acct='工行基本户', memo='还银行借款', out=20000, cat='银行借款'),
           dict(date=D(2026, 10, 9), acct='工行基本户', memo='股东提款', out=15000, cat='股东往来'),
           dict(date=D(2026, 10, 12), acct='招商银行卡', memo='代理交保证金', inc=3000, cat='下游保证金', obj='邯郸代理'),
           dict(date=D(2026, 11, 20), acct='微信', memo='京东代收转回', inc=2600, cat='快递代收回款'),
           dict(date=D(2026, 12, 9), acct='微信', memo='收业务员快递款', inc=60, cat='收业务员快递款', obj='宋佳'),
           dict(date=D(2026, 12, 28), acct='微信', memo='直营连锁支出', out=800, cat='付直营连锁支出'),
           dict(date=D(2027, 1, 6), acct='工行基本户', memo='办公用品', out=650, cat='付办公用品费用'),
           dict(date=D(2027, 1, 7), acct='微信', memo='杂项', out=90, cat='付其他费用'),
           dict(date=D(2027, 1, 8), acct='招商银行卡', memo='没分类的钱', inc=500)]
    zj.sort(key=lambda d: d['date'])
    for i, d in enumerate(zj):
        r = ZJ_R0 + i
        for k, v in d.items():
            put(ZJ, r, ZJc[k], v)

    # ---- 直营红包费用, 商业费用 (费用单), 后勤工资, 往来调整
    hb = []
    for y, m in MONTHS:
        hb.append(dict(month=f'{y}-{m:02d}', cus='河北安泰连锁', prod='营养混悬剂400克', qty=rnd.choice([4, 6]), unit=50,
                       policy='店员每桶50元红包'))
        hb.append(dict(month=f'{y}-{m:02d}', cus='秦皇岛康华连锁', prod='逍遥丸', qty=rnd.choice([20, 30]), unit=1, policy='每盒1元'))
    for i, d in enumerate(hb):
        for k, v in d.items():
            put(HB, HB_R0 + i, HBc[k], v)
    fy = [('2026-08', '沧州华康医药', dict(f1=900, f2=210, f5=300, f6=8)), ('2026-10', '承德康宁医药', dict(f1=150, f3b=40)),
          ('2026-12', '安徽同济医药', dict(f1=95))]
    for i, (mo, biz, fees) in enumerate(fy):
        put(FY, FY_R0 + i, FYc['month'], mo)
        put(FY, FY_R0 + i, FYc['biz'], biz)
        for k, v in fees.items():
            put(FY, FY_R0 + i, FYc[k], v)
    gz = []
    for y, m in MONTHS:
        gz.append(dict(month=f'{y}-{m:02d}', name='孟立', post='经理', base=4500, sen=200, bonus=1500, ins1=400, ins2=100, ins3=25, ins4=20))
        gz.append(dict(month=f'{y}-{m:02d}', name='许晴', post='会计', base=4000, sen=100, ins1=400, ins2=100, ins3=25, ins4=20))
    for i, d in enumerate(gz):
        for k, v in d.items():
            put(GZ, GZ_R0 + i, GZc[k], v)
    tz = [dict(date=D(2026, 8, 20), obj='天津仁和堂药店', atype='客户折让', amt=120, memo='票折'),
          dict(date=D(2026, 9, 25), obj='保定济民药房', atype='坏账核销', amt=300, memo=''),
          dict(date=D(2026, 10, 25), obj='韩东', atype='业务员扣款', amt=200, memo='超期罚'),
          dict(date=D(2026, 11, 25), obj='唐鹏', atype='业务员补发', amt=150, memo=''),
          dict(date=D(2026, 12, 20), obj='沧州华康医药', atype='商业费用调整', amt=-80, memo='少收的'),
          dict(date=D(2027, 1, 5), obj='珠海康力医药有限公司', atype='厂家返利', amt=1000, memo='抵货款')]
    for i, d in enumerate(tz):
        for k, v in d.items():
            put(TZ, TZ_R0 + i, TZc[k], v)

    used = {XS: len(xs), GJ: len(gj), ZJ: len(zj), HB: len(hb), GZ: len(gz), TZ: len(tz)}
    if not clean:
        _bad(cells, used)
    return {'cells': cells, 'used': used}


def _bad(cells, used):
    """rows with mistakes (red: the row does not count; orange: it counts)"""
    def add(sheet, rows):
        r0 = ROW0[sheet] + used[sheet]
        spec = {XS: XSc, GJ: GJc, ZJ: ZJc, TZ: TZc}[sheet]
        for i, d in enumerate(rows):
            for k, v in d.items():
                cells.setdefault(sheet, {})[(r0 + i, spec[k])] = v
        used[sheet] += len(rows)
    add(XS, [dict(date='11月5号', cus='天津仁和堂药店', prod='逍遥丸', qty=3),                      # 日期不对
             dict(date=D(2026, 6, 20), cus='天津仁和堂药店', prod='逍遥丸', qty=3),               # 开账以前
             dict(date=D(2026, 11, 6), cus='天津仁和堂药店', prod='没有的药', qty=3, price=10),     # 商品不在
             dict(date=D(2026, 11, 6), cus='天津仁和堂药店', biz='不存在商业', prod='逍遥丸', qty=3),  # 商业不在
             dict(date=D(2026, 11, 7), cus='天津仁和堂药店', prod='逍遥丸', qty='三盒'),          # 数量不对
             dict(date=D(2026, 11, 7), biz='沧州华康医药', prod='逍遥丸', qty=3),                 # 没客户
             dict(date=D(2026, 11, 8), cus='天津仁和堂药店', sp='不在的人', prod='逍遥丸', qty=2, inv='否'),   # 业务员不在 (注意)
             dict(date=D(2026, 11, 8), cus='天津福安大药房', prod='感冒分散片', qty=4, settle='月底结'),   # 结算方式不在 (注意)
             dict(date=D(2026, 11, 9), cus='天津仁和堂药店', prod='逍遥丸', qty=2, st='付了'),          # 核销状态不对 (注意)
             dict(date=D(2026, 11, 9), cus='静海王庄卫生室', prod='归脾丸', qty=2)])                     # 发票情况空着 (注意)
    add(GJ, [dict(date=D(2026, 11, 2), idate=D(2026, 11, 4), biz='沧州华康医药', prod='逍遥丸', qty=10),   # 没供应商 → default; ok
             dict(date=D(2026, 11, 2), idate=D(2026, 11, 4), biz='沧州华康医药', sup='某厂', prod='没有的药', qty=10, price=5),
             dict(date=D(2026, 11, 3), idate=D(2026, 11, 4), biz='不存在商业', sup='某厂', prod='逍遥丸', qty=10),
             dict(date=D(2026, 6, 3), idate=D(2026, 6, 4), biz='沧州华康医药', sup='某厂', prod='逍遥丸', qty=10)])
    add(ZJ, [dict(date=D(2026, 11, 10), acct='工行基本户', memo='没选类别', out=50),
             dict(date=D(2026, 11, 10), acct='工行基本户', memo='类别打错', out=60, cat='付房租费'),
             dict(date=D(2026, 11, 11), acct='工行基本户', memo='转账没填对方', out=70, cat='内部转账'),
             dict(date=D(2026, 11, 11), acct='不存在账户', memo='账户不对', out=80, cat='付房租费用'),
             dict(date=D(2026, 6, 11), acct='工行基本户', memo='开账以前', out=90, cat='付房租费用'),
             dict(date=D(2026, 11, 12), acct='工行基本户', memo='收支都填', inc=10, out=20, cat='付房租费用')])
    add(TZ, [dict(date=D(2026, 11, 20), obj='韩东', atype='罚款', amt=50), dict(date=D(2026, 6, 20), obj='韩东', atype='业务员扣款', amt=50)])


def fill(wb, bk):
    for sheet, cells in bk['cells'].items():
        ws = wb[sheet]
        for (r, c), v in cells.items():
            ws[f'{c}{r}'].value = v


def sizes(bk):
    return {s: bk['used'].get(s, 0) for s in LIGHT}


def fill_view(wb, v):
    """the 首页 and report selectors of look v (after build_report: rbase89.ROWS knows where they are)"""
    from rbase89 import ROWS, HOME, YWG, YSH, YFH, KXS, GJX
    w = VIEWS[v]
    ws = wb[HOME]
    for a in ('B4', 'D4', 'F4', 'H4', 'B5'):
        ws[a].value = w.get(a)
    wb[YWG][f'C{ROWS["yw"]["r2"] + 1}'].value = w.get('yw')
    for sh_ in (YSH, YFH, KXS, GJX):
        wb[sh_]['B3'].value = w.get('year')


VIEWS = {  # 首页 B4 年, D4 月, F4 起始, H4 截止, B5 利润期间; 业务员高开 person; 应收/应付/客户销售/供应商进货 B3 year
    1: dict(B4=2026, D4=11, B5=None, yw='韩东', year=None),
    2: dict(B4=2026, D4=12, B5='本年', yw='高远', year=2026),
    3: dict(B4=None, D4=None, B5='区间', F4=D(2026, 9, 10), H4=D(2026, 12, 15), yw=None, year=2027),
    4: dict(B4=2026, D4=5, B5='本月', yw=None, year=None),            # before 开账
}
