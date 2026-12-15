"""示范版: one year (2026) of a five-shop furniture company, simulated day by day (money and stock are followed, so no account and no
brand runs below zero). The same business is written into both versions (fill_wd): a = 销售订单 / 采购登记 by brand, b = system exports by
item. Names are made up (not the client's): 盛和家居, its shops, brands, suppliers and customers.
book() -> the book; python3 -B demo_wd.py prints a summary."""
import datetime as dt
import random
from collections import defaultdict
import presets_wd as PR

OPEN = dt.date(2026, 1, 1)
REPORT_CUSTOMER = '钟先生（2335）'      # 报表本【客户对账单】打开时选的客户（订金、尾款、国补、分批交货都有）
END = dt.date(2026, 12, 31)
D = dt.date

SHOPS = ['城东店', '城西店', '南湖店', '北站店', '新区店']
SHOP_SYS = {s: '盛和家居' + s for s in SHOPS}                 # the system's shop names (b: 基础资料② 系统里的名称)
LAMBDA = {'城东店': 0.40, '城西店': 0.34, '南湖店': 0.30, '北站店': 0.25, '新区店': 0.22}
# brand: code prefix, cost rate, supplier, opening stock, items (name, price)
BRANDS = [
    ('雅居', 'YJ', 0.52, '雅居家具厂', 470000, [('真皮沙发三人位', 23800), ('布艺沙发组合', 16800), ('实木茶几', 5600), ('电视柜', 7800),
                                         ('餐桌椅一桌六椅', 15800)]),
    ('木语', 'MY', 0.50, '木语实木家具', 380000, [('胡桃木床1.8米', 16800), ('四门衣柜', 19800), ('床头柜', 2800), ('书桌', 6600),
                                          ('五斗柜', 5200)]),
    ('梦栖床垫', 'MQ', 0.45, '梦栖床垫厂', 270000, [('独立弹簧床垫1.8米', 12800), ('乳胶床垫1.5米', 9800), ('儿童床垫', 4200),
                                           ('记忆棉枕', 680)]),
    ('欧璟', 'OJ', 0.55, '欧璟家具', 430000, [('欧式床1.8米', 22800), ('欧式沙发组合', 46800), ('梳妆台', 8800), ('餐边柜', 11800)]),
    ('简宜', 'JY', 0.50, '简宜家居', 220000, [('板式衣柜', 9600), ('布艺床1.5米', 6800), ('餐桌', 4600), ('书柜', 3800)]),
    ('宜室布艺', 'YS', 0.42, '宜室布艺', 130000, [('定制窗帘', 6800), ('羊毛地毯', 3200), ('抱枕套装', 900), ('床品四件套', 2200)]),
    ('橡木坊', 'XM', 0.52, '橡木坊家具', 340000, [('实木餐桌', 13800), ('实木床1.8米', 18800), ('实木书柜', 10800), ('实木衣柜', 23800)]),
    ('其他杂牌', 'QT', 0.60, '恒达家具批发', 55000, [('鞋柜', 1600), ('换鞋凳', 800), ('挂衣架', 500), ('边几', 1200)]),
]
BNAMES = [b[0] for b in BRANDS]
BINFO = {b[0]: b for b in BRANDS}
MIX = {'城东店': {'雅居': 30, '欧璟': 25, '木语': 15, '梦栖床垫': 15, '宜室布艺': 10, '其他杂牌': 5},
       '城西店': {'木语': 30, '橡木坊': 25, '梦栖床垫': 20, '简宜': 15, '其他杂牌': 10},
       '南湖店': {'简宜': 30, '梦栖床垫': 25, '宜室布艺': 20, '雅居': 15, '其他杂牌': 10},
       '北站店': {'橡木坊': 30, '雅居': 20, '简宜': 20, '梦栖床垫': 15, '其他杂牌': 15},
       '新区店': {'欧璟': 30, '木语': 20, '宜室布艺': 20, '梦栖床垫': 20, '其他杂牌': 10}}
SURNAMES = '张王李赵刘陈杨黄周吴徐孙胡朱高林何郭马罗梁宋郑谢韩唐冯于董萧程曹袁邓许傅沈曾彭吕苏卢蒋蔡贾丁魏薛叶阎余潘杜戴夏钟汪田任姜范方石姚谭'
RENT = {'城东店': 18000, '城西店': 15000, '南湖店': 12000, '北站店': 10000, '新区店': 9000}
WAGE = {'城东店': 22000, '城西店': 20000, '南湖店': 18000, '北站店': 15000, '新区店': 13000}
UTIL = {'城东店': 2600, '城西店': 2200, '南湖店': 1800, '北站店': 1600, '新区店': 1500}
ACC = [('工行基本户', '银行公户', 1100000), ('建行一般户', '银行公户', 180000), ('现金', '现金', 30000), ('POS刷卡', 'POS刷卡', 0),
       ('微信收款', '微信', 8000), ('支付宝收款', '支付宝', 5000), ('国补结算户', '国补结算', 0), ('老板个人卡', '个人卡', 0)]
PAY_ACC = [('POS刷卡', 45), ('微信收款', 25), ('支付宝收款', 15), ('现金', 10), ('工行基本户', 5)]


def mend(d):
    return (d.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)


def next_month(d, day):
    y, m = (d.year + 1, 1) if d.month == 12 else (d.year, d.month + 1)
    return D(y, m, min(day, 28))


class Sim:
    def __init__(self, seed=20261215):
        self.R = random.Random(seed)
        self.bal = {a: v for a, _, v in ACC}
        self.stock = {b[0]: float(b[4]) for b in BRANDS}
        self.events = defaultdict(list)          # date -> [callables]
        self.cash, self.fees, self.adjust, self.purch = [], [], [], []
        self.orders = []
        self.seq = defaultdict(int)
        self.cogs_m = defaultdict(float)          # (brand, month) -> cost of goods delivered
        self.rev_shop_m = defaultdict(float)      # (shop, month) -> delivered revenue
        self.pos_m = defaultdict(float)
        self.gb_due = defaultdict(float)          # month of delivery -> 国补 to arrive in a lump
        self.ap = defaultdict(float)              # supplier -> owed
        self.ap_new = defaultdict(float)          # (supplier, year, month) -> bought that month
        self.doc = defaultdict(int)
        self.wage_owed = 118000.0                 # December's wages and commission, owed at 开账 (员工 期初其他应付)
        self.snap = {}                            # quarter end -> brand stock (b: the system's 库存余额 export)
        self.gb_late_set = False
        for sup, v in SUP_AP0.items():
            self.ap[sup] = v
        self.ap['橡木坊家具'] = -15000             # prepaid at 开账
        self.items = {}
        for b in BRANDS:
            for j, (nm_, price) in enumerate(b[5]):
                code = f'{b[1]}-{101 + j}'
                self.items[code] = dict(code=code, name=nm_, brand=b[0], price=price, cost=round(price * b[2]))

    # ---------------------------------------------------------------- money
    def pay(self, d, acc, amt, cat, memo, **kw):
        """money out (amt > 0); a shortfall is moved over from 工行 first (POS, 微信… are swept there)"""
        if acc not in ('老板个人卡',) and self.bal[acc] < amt:
            src = '工行基本户' if acc != '工行基本户' else '建行一般户'
            need = round(amt - self.bal[acc] + 1000, -2)
            if self.bal[src] >= need:
                self.transfer(d, src, acc, need, '调拨备用金')
            elif acc == '工行基本户':
                raise RuntimeError(f'{d} 工行 不够付 {amt} {memo}')
        self.bal[acc] -= amt
        row = dict(d=d, acc=acc, exp=round(amt, 2), cat=cat, memo=memo)
        row.update(kw)
        self.cash.append(row)

    def receive(self, d, acc, amt, cat, memo, **kw):
        self.bal[acc] += amt
        row = dict(d=d, acc=acc, inc=round(amt, 2), cat=cat, memo=memo)
        row.update(kw)
        self.cash.append(row)

    def transfer(self, d, a, b, amt, memo):
        self.bal[a] -= amt
        self.bal[b] += amt
        self.cash.append(dict(d=d, acc=a, exp=round(amt, 2), cat='内部转账', to=b, memo=memo))

    # ---------------------------------------------------------------- orders
    def cust(self):
        R = self.R
        return f'{R.choice(SURNAMES)}{R.choice(["先生", "女士"])}（{R.randint(1000, 9999)}）'

    def order_no(self, d):
        k = d.strftime('%y%m%d')
        self.seq[k] += 1
        return f'XS{k}{self.seq[k]:02d}'

    def new_order(self, d, shop, presale=None, lead=None):
        R = self.R
        nb = R.choices([1, 2, 3], [65, 27, 8])[0]
        mix = MIX[shop]
        brands = []
        while len(brands) < nb:
            b = R.choices(list(mix), list(mix.values()))[0]
            if b not in brands:
                brands.append(b)
        disc = R.choice([0.88, 0.9, 0.92, 0.95, 0.98, 1.0])
        lines = []
        for b in brands:
            pool = BINFO[b][5]
            k = R.choices([1, 2], [70, 30])[0]
            picks = R.sample(range(len(pool)), min(k, len(pool)))
            its = []
            for j in picks:
                it = self.items[f'{BINFO[b][1]}-{101 + j}']
                qty = 2 if it['price'] < 2000 and R.random() < 0.3 else 1
                amt = round(it['price'] * disc * qty, -1)
                its.append(dict(code=it['code'], name=it['name'], qty=qty, amt=amt, cost=it['cost'] * qty, gb=0))
            lines.append(dict(brand=b, items=its))
        total = sum(i['amt'] for ln in lines for i in ln['items'])
        gb_ok = all(i['amt'] <= 13000 for ln in lines for i in ln['items'])
        has_gb = gb_ok and R.random() < 0.3
        if has_gb:
            for ln in lines:
                for i in ln['items']:
                    i['gb'] = round(i['amt'] * 0.15, 2)
        o = dict(no=self.order_no(d), d=d, cust=self.cust(), shop=shop, lines=lines, total=total, has_gb=has_gb)
        gb = sum(i['gb'] for ln in lines for i in ln['items'])
        o['share'] = total - gb
        # lead time and batches
        r = R.random()
        if lead is None:
            lead = R.randint(3, 15) if r < 0.6 else (R.randint(20, 45) if r < 0.9 else R.randint(50, 110))
        first = d + dt.timedelta(days=lead)
        batches = [[0, first]]
        if len(lines) > 1 and R.random() < 0.35:
            batches = [[0, first], [1, first + dt.timedelta(days=R.randint(10, 40))]]
        for j, ln in enumerate(lines):
            ln['dd'] = batches[-1][1] if len(batches) > 1 and j >= 1 else first
        # payments: deposit now, the rest at (or after) delivery
        style = R.choices(['dep30', 'full', 'dep50'], [70, 15, 15])[0]
        dep = o['share'] if style == 'full' else round(o['share'] * (0.3 if style == 'dep30' else 0.5), -2)
        o['acc'] = R.choices([a for a, _ in PAY_ACC], [w for _, w in PAY_ACC])[0]
        o['late'] = R.choices([0, 1, 2], [72, 20, 8])[0]        # 0 at delivery, 1 a bit later, 2 a tail left for later
        if presale:
            o.update(presale)
        self.orders.append(o)
        if dep > 0 and not presale:
            self.receive(d, o['acc'], dep, '客户收款', '订金' if dep < o['share'] else '全款', no=o['no'])
        o['paid'] = dep if not presale else presale.get('pp', 0)
        for ln in lines:
            if ln['dd'] <= END:
                self.events[ln['dd']].append(('deliver', o, ln))
        return o

    def deliver(self, d, o, ln):
        cost = sum(i['cost'] for i in ln['items'])
        b = ln['brand']
        if self.stock[b] < cost + 2000:
            self.buy(d, b, cost + 30000, urgent=True)
        self.stock[b] -= cost
        amt = sum(i['amt'] for i in ln['items'])
        if d >= OPEN:
            self.cogs_m[(b, d.month)] += cost
            self.rev_shop_m[(o['shop'], d.month)] += amt
        gb = sum(i['gb'] for i in ln['items'])
        ln['done'] = True
        delivered_share = sum(sum(i['amt'] - i['gb'] for i in l2['items']) for l2 in o['lines'] if l2.get('done'))
        last = all(l2.get('done') for l2 in o['lines'])
        if gb:
            if self.R.random() < 0.2 or o.get('gb_late'):
                pay_d = d + dt.timedelta(days=130 if o.get('gb_late') else self.R.randint(20, 35))
                self.events[pay_d].append(('gb_one', o, gb))
            else:
                self.gb_due[(d.year, d.month)] += gb
        # installation / delivery for big orders
        if amt >= 15000 and d >= OPEN:
            fee = self.R.choice([300, 400, 500, 600, 800])
            self.pay(d, '现金', fee, '送货运费' if self.R.random() < 0.6 else '安装费', '送货安装', no=o['no'])
        need = (o['share'] if last else delivered_share) - o['paid']
        if need <= 0:
            return
        if o['late'] == 0 or not last:
            self.collect(d, o, need)
        elif o['late'] == 1:
            self.events[d + dt.timedelta(days=self.R.randint(5, 25))].append(('collect', o, need))
        else:
            tail = min(need, self.R.choice([800, 1500, 2000, 3000]))
            if need - tail > 0:
                self.collect(d, o, need - tail)
            self.events[d + dt.timedelta(days=self.R.randint(35, 80))].append(('collect', o, tail))

    def collect(self, d, o, amt):
        if amt <= 0 or d > END:
            return
        acc = o['acc'] if self.R.random() < 0.8 else self.R.choice(['POS刷卡', '微信收款', '工行基本户'])
        self.receive(d, acc, amt, '客户收款', '尾款' if o['paid'] > 0 else '货款', no=o['no'])
        o['paid'] += amt

    def ret(self, d, o, ln, it):
        """the customer brings one item back: a negative line, the money back"""
        nl = dict(brand=ln['brand'], items=[dict(code=it['code'], name=it['name'], qty=-it['qty'], amt=-it['amt'], cost=-it['cost'], gb=0)],
                  dd=d, d=d, done=True, ret=True)
        o['lines'].append(nl)
        self.stock[ln['brand']] += it['cost']
        self.cogs_m[(ln['brand'], d.month)] -= it['cost']
        self.rev_shop_m[(o['shop'], d.month)] -= it['amt']
        o['share'] -= it['amt']
        back = min(it['amt'], o['paid'])
        if back > 0:
            self.pay(d, o['acc'] if o['acc'] != '工行基本户' else '工行基本户', back, '客户收款', '退货退款', no=o['no'])
            o['paid'] -= back

    # ---------------------------------------------------------------- purchases
    def buy(self, d, b, value, urgent=False):
        """a purchase of brand b worth about `value` at cost (whole items)"""
        info = BINFO[b]
        R = self.R
        its = []
        left = value
        codes = [f'{info[1]}-{101 + j}' for j in range(len(info[5]))]
        while left > 0:
            c = R.choice(codes)
            it = self.items[c]
            q = max(1, min(4, int(left // it['cost']) or 1))
            its.append(dict(code=c, name=it['name'], qty=q, amt=it['cost'] * q))
            left -= it['cost'] * q
        merged = {}
        for i in its:
            if i['code'] in merged:
                merged[i['code']]['qty'] += i['qty']
                merged[i['code']]['amt'] += i['amt']
            else:
                merged[i['code']] = dict(i)
        its = list(merged.values())
        amt = sum(i['amt'] for i in its)
        self.doc[(d.year, d.month)] += 1
        no = f'RK{d.strftime("%y%m")}{self.doc[(d.year, d.month)]:03d}'
        self.purch.append(dict(d=d, unit=info[3], brand=b, buy=amt, ret=None, no=no, note='补货' if urgent else '月初进货', items=its))
        self.stock[b] += amt
        self.ap[info[3]] += amt
        self.ap_new[(info[3], d.year, d.month)] += amt

    def supplier_return(self, d, b, code, qty):
        info = BINFO[b]
        it = self.items[code]
        amt = it['cost'] * qty
        self.doc[(d.year, d.month)] += 1
        no = f'TH{d.strftime("%y%m")}{self.doc[(d.year, d.month)]:03d}'
        self.purch.append(dict(d=d, unit=info[3], brand=b, buy=None, ret=amt, no=no, note='质量问题退回厂家',
                               items=[dict(code=code, name=it['name'], qty=qty, amt=-amt)]))
        self.stock[b] -= amt
        self.ap[info[3]] -= amt

    # ---------------------------------------------------------------- the year
    def run(self):
        R = self.R
        self.presale()
        day = OPEN
        while day <= END:
            m = day.month
            for ev in self.events.pop(day, []):
                kind = ev[0]
                if kind == 'deliver':
                    self.deliver(day, ev[1], ev[2])
                elif kind == 'collect':
                    self.collect(day, ev[1], ev[2])
                elif kind == 'gb_one':
                    self.receive(day, '国补结算户', ev[2], '国补到账', '国补到账（单笔）', no=ev[1]['no'])
                elif kind == 'return':
                    self.ret(day, *ev[1:])
            if day.day == 3:
                self.month_purchases(day)
            if day.day == 5:
                for s in SHOPS:
                    if s == '新区店':
                        if m == 1:
                            self.pay(day, '工行基本户', RENT[s] * 12, '店铺租金', '新区店全年租金', shop=s, sm=12)
                    else:
                        self.pay(day, '工行基本户', RENT[s], '店铺租金', f'{m}月租金', shop=s)
            if day.day == 10:
                self.pay_wages(day)
            if day.day == 15:
                for s in SHOPS:
                    self.pay(day, '工行基本户', UTIL[s] + R.randint(-300, 300), '水电物业费', f'{m}月水电物业', shop=s)
                if m in (1, 4, 7, 10):
                    self.pay_tax(day)
            if day.day == 18 and self.gb_due:
                ym = (day.year, day.month - 1) if day.month > 1 else (day.year - 1, 12)
                amt = round(self.gb_due.pop(ym, 0), 2)
                if amt > 0:
                    self.receive(day, '国补结算户', amt, '国补到账', f'{ym[1]}月交货的国补')
            if day.day == 20:
                self.pay_suppliers(day)
                self.pay(day, '工行基本户', R.choice([800, 1000, 1200, 1500]), '办公费', f'{m}月办公用品')
            if day.day == 21 and 4 <= m <= 11:
                self.pay(day, '工行基本户', 1100, '利息支出', f'{m}月借款利息')
            if day.day == 28:
                self.pay(day, '工行基本户', 50, '银行手续费', '账户管理费')
                if R.random() < 0.5:
                    self.pay(day, '老板个人卡', R.choice([600, 800, 1200, 1800]), '业务招待', '客户接待')
            if day.weekday() == 0 and self.bal['POS刷卡'] > 0:
                fee = round(self.bal['POS刷卡'] * 0.0038, 2)
                self.pay(day, 'POS刷卡', fee, '商场扣点手续费', '刷卡手续费')
                self.transfer(day, 'POS刷卡', '工行基本户', round(self.bal['POS刷卡'], 2), 'POS 结算到账')
            if day.day == 1 and m > 1:
                for a in ('微信收款', '支付宝收款'):
                    if self.bal[a] > 3000:
                        self.transfer(day, a, '建行一般户', round(self.bal[a] - 2000, -2), '提现到建行')
                if self.bal['国补结算户'] > 0:
                    self.transfer(day, '国补结算户', '工行基本户', round(self.bal['国补结算户'], 2), '国补款转基本户')
            if day.day == 2 and self.bal['建行一般户'] > 150000:
                self.transfer(day, '建行一般户', '工行基本户', round(self.bal['建行一般户'] - 100000, -3), '调拨到基本户')
            if self.bal['现金'] > 25000:
                self.transfer(day, '现金', '工行基本户', round(self.bal['现金'] - 8000, -2), '现金存银行')
            self.specials(day)
            # new orders of the day
            if day <= D(2026, 12, 26):
                for s in SHOPS:
                    k = sum(1 for _ in range(4) if R.random() < LAMBDA[s] / 4)
                    for _ in range(k):
                        o = self.new_order(day, s)
                        if o['has_gb'] and day.month == 9 and not self.gb_late_set:
                            o['gb_late'] = self.gb_late_set = True
                        if not o['has_gb'] and o['late'] == 0 and R.random() < 0.025:
                            ln = o['lines'][0]
                            if ln['dd'] + dt.timedelta(days=20) <= END:
                                self.events[ln['dd'] + dt.timedelta(days=R.randint(5, 15))].append(('return', o, ln, ln['items'][0]))
            if day == mend(day):
                self.month_end(day)
            day += dt.timedelta(days=1)

    def presale(self):
        """orders signed before 开账 (2025-11/12): some still to deliver, one delivered with money still to come, one with 国补 not yet in"""
        specs = [
            (D(2025, 11, 18), '城东店', [('雅居', ['YJ-101', 'YJ-103'])], dict(pp=6000), D(2026, 1, 12)),
            (D(2025, 12, 5), '城西店', [('木语', ['MY-101']), ('梦栖床垫', ['MQ-101'])], dict(pp=5000), D(2026, 1, 20)),
            (D(2025, 12, 20), '南湖店', [('欧璟', ['OJ-101', 'OJ-104'])], dict(pp=10000), D(2026, 3, 5)),
            (D(2025, 12, 8), '北站店', [('橡木坊', ['XM-101', 'XM-102'])], dict(pp=12000), D(2025, 12, 18)),
            (D(2025, 12, 12), '新区店', [('梦栖床垫', ['MQ-101', 'MQ-104'])], dict(pp=None, gb=True), D(2025, 12, 22)),
            (D(2025, 12, 28), '城东店', [('宜室布艺', ['YS-101', 'YS-104'])], dict(pp=None, full=True), D(2026, 1, 6)),
        ]
        for d, shop, lines_, opt, dd in specs:
            lines = []
            for b, codes in lines_:
                its = []
                for c in codes:
                    it = self.items[c]
                    amt = round(it['price'] * 0.95, -1)
                    its.append(dict(code=c, name=it['name'], qty=1, amt=amt, cost=it['cost'], gb=round(amt * 0.15, 2) if opt.get('gb') else 0))
                lines.append(dict(brand=b, items=its, dd=dd))
            total = sum(i['amt'] for ln in lines for i in ln['items'])
            gb = sum(i['gb'] for ln in lines for i in ln['items'])
            pp = opt.get('pp')
            if pp is None:
                pp = total - gb
            o = dict(no=self.order_no(d), d=d, cust=self.cust(), shop=shop, lines=lines, total=total, has_gb=bool(gb), share=total - gb,
                     acc='POS刷卡', late=0, pp=pp, paid=pp)
            self.orders.append(o)
            for ln in lines:
                if dd < OPEN:
                    ln['done'] = True
                    self.stock[ln['brand']] -= 0          # 开账 stock is after this delivery
                else:
                    self.events[dd].append(('deliver', o, ln))
            if dd < OPEN:
                if o['share'] - pp > 0:
                    self.events[D(2026, 1, 8)].append(('collect', o, o['share'] - pp))
                if gb:
                    self.gb_due[(2025, 12)] += gb        # arrives 2026-01-18 with the January lump

    def month_purchases(self, d):
        m = d.month
        for b in BNAMES:
            base = BINFO[b][4]
            if self.stock[b] < base * 0.9:
                self.buy(d, b, round(base - self.stock[b] + base * 0.2, -3))
        if m == 6:
            self.supplier_return(d, '简宜', 'JY-102', 2)
        if m == 10:
            self.supplier_return(d, '欧璟', 'OJ-103', 1)

    def pay_suppliers(self, d):
        for b in BRANDS:
            sup = b[3]
            owe = round(self.ap[sup] - self.ap_new[(sup, d.year, d.month)], 2)      # this month's goods are paid next month
            if owe <= 0:
                continue
            share = 1.0 if self.R.random() < 0.7 else 0.6
            amt = round(owe * share, -2) if share < 1 else owe
            if self.bal['工行基本户'] - amt < 150000:
                amt = round(max(0, self.bal['工行基本户'] - 150000) * 0.5, -2)
            if amt <= 0:
                continue
            self.pay(d, '工行基本户', amt, '付供应商货款', '付货款', unit=sup)
            self.ap[sup] -= amt

    def pay_wages(self, d):
        owe = round(self.wage_owed, 2)
        if owe > 0:
            self.pay(d, '工行基本户', owe, '付欠的费用', f'发{(d.month - 2) % 12 + 1}月工资、提成', unit='员工')
            self.wage_owed = 0

    def pay_tax(self, d):
        if d.month == 1:
            self.pay(d, '工行基本户', 45000, '付欠的费用', '缴上年第四季度税款', unit='税务局')
        else:
            self.pay(d, '工行基本户', self.R.choice([42600, 46800, 51200]), '税费', f'缴第{(d.month - 1) // 3}季度增值税及附加',
                     pm=D(d.year, d.month - 1, 1))

    def month_end(self, d):
        m = d.month
        for s in SHOPS:
            self.fees.append(dict(d=d, cat='员工工资', amt=WAGE[s], unit='员工', shop=s, memo=f'{m}月店员工资'))
            com = round(self.rev_shop_m.get((s, m), 0) * 0.03, 2)
            if com > 0:
                self.fees.append(dict(d=d, cat='销售提成', amt=com, unit='员工', shop=s, memo=f'{m}月销售提成 3%'))
            self.wage_owed += WAGE[s] + com
        self.fees.append(dict(d=d, cat='管理人员工资', amt=12000, unit='员工', memo=f'{m}月管理人员工资'))
        self.wage_owed += 12000
        # stock count: small differences
        if m in (3, 6, 9, 12):
            for b, s, typ, amt, why in {3: [('简宜', '南湖店', '盘亏', 680, '季度盘点短少'), ('木语', '城西店', '盘盈', 260, '季度盘点多出')],
                                        6: [('其他杂牌', '北站店', '报损', 450, '鞋柜搬运碰坏')],
                                        9: [('宜室布艺', '城东店', '盘亏', 320, '季度盘点短少')],
                                        12: [('梦栖床垫', '新区店', '盘盈', 420, '季度盘点多出')]}[m]:
                self.adjust.append(dict(d=d, brand=b, shop=s, type=typ, amt=amt, why=why))
                self.stock[b] += amt if typ == '盘盈' else -amt
            self.snap[d] = dict(self.stock)

    def specials(self, d):
        """things that happen once: loan, assets, owner, ads, gifts"""
        R = self.R
        if d == D(2026, 2, 25):
            self.pay(d, '工行基本户', 118000, '购置资产', '买送货车')
        if d == D(2026, 3, 2):
            self.receive(d, '工行基本户', 300000, '借款', '银行短期借款')
        if d == D(2026, 11, 30):
            self.pay(d, '工行基本户', 300000, '借款', '还银行借款')
        if d == D(2026, 5, 10):
            self.pay(d, '工行基本户', 20000, '购置资产', '南湖店展架首付')
        if d == D(2026, 6, 10):
            self.pay(d, '工行基本户', 16000, '购置资产', '南湖店展架尾款')
        if d == D(2026, 9, 15):
            self.receive(d, '现金', 300, '购置资产', '旧收银电脑卖掉')
        if d in (D(2026, 6, 30), D(2026, 12, 28)):
            self.pay(d, '工行基本户', 150000 if d.month == 6 else 400000, '股东取款', '老板取款')
        if d == D(2026, 9, 20):
            o = self.new_order(d, '城东店', lead=118)          # a whole-house custom set: delivered next January
        if d.day == 12 and d.month in (3, 6, 9, 11):
            for b, amt in (('雅居', 8000), ('欧璟', 6000), ('木语', 5000), ('梦栖床垫', 4000)):
                self.pay(d, '工行基本户', amt + R.randint(0, 20) * 100, '广告推广', f'{b}品牌推广', brand=b)
        if d == D(2026, 5, 1):
            self.pay(d, '工行基本户', 3600, '广告推广', '城东店雅居五一活动', shop='城东店', brand='雅居')
        if d.day == 25 and d.month % 2 == 0:
            self.pay(d, '现金', R.choice([600, 900, 1200]), '差旅交通', '去厂家看样')
        if d.day == 16 and d.month in (2, 8):
            self.pay(d, '现金', R.choice([1200, 1800]), '售后维修', '上门维修', shop=R.choice(SHOPS))
        if d == D(2026, 7, 18):
            self.adjust.append(dict(d=d, brand='宜室布艺', shop='新区店', type='赠品', amt=300, why='大单送抱枕套装'))
            self.stock['宜室布艺'] -= 300

    def book(self):
        """the book (see fill_wd)"""
        self.run()
        orders = []
        for o in self.orders:
            lines = []
            for ln in o['lines']:
                its = ln['items']
                line = dict(brand=ln['brand'], amt=sum(i['amt'] for i in its), gb=round(sum(i['gb'] for i in its), 2) or None,
                            cost=sum(i['cost'] for i in its) if ln.get('done') and ln['dd'] <= END else None,
                            dd=ln['dd'] if ln['dd'] <= END else None, items=its)
                if ln.get('ret'):
                    line['d'] = ln['d']
                    line['note'] = '退货'
                lines.append(line)
            orders.append(dict(no=o['no'], d=o['d'], cust=o['cust'], shop=o['shop'], pp=o.get('pp') or None, lines=lines))
        return orders


SUP_AP0 = {'雅居家具厂': 156000, '木语实木家具': 98000, '梦栖床垫厂': 68000, '欧璟家具': 130000, '简宜家居': 54000, '宜室布艺': 32000,
           '恒达家具批发': 16000}


def book():
    s = Sim()
    orders = s.book()
    acc = [(a, t, v, '') for a, t, v in ACC]
    accounts = [(a, t, '', v, n) for a, t, v, n in acc]
    units = []
    for b in BRANDS:
        sup = b[3]
        if sup == '橡木坊家具':
            units.append((sup, '供应商', b[0], '', None, 15000, None, None, '', '实木家具，月结'))
        else:
            units.append((sup, '供应商', b[0], '', SUP_AP0.get(sup), None, None, None, '', '月结，次月 20 号付'))
    units += [('员工', '员工', '', '', None, None, None, 118000, '', '计提的工资、提成'),
              ('税务局', '其他', '', '', None, None, None, 45000, '', '开账时欠上年第四季度的税')]
    brands = [(b[0], '', '', b[4], b[2], '') for b in BRANDS]
    shops = [(sname, SHOP_SYS[sname], '', '') for sname in SHOPS]
    bk = dict(settings=dict(name='盛和家居有限公司', open=OPEN, other_brand='其他杂牌', d_tail=30, d_gb=60, d_wait=90),
              shops=shops, brands=brands, accounts=accounts, categories=list(PR.CATEGORIES), units=units,
              opening=[('实收资本', 1500000, '股东投入')],
              orders=orders, purchases=s.purch, cash=s.cash, fees=s.fees, adjust=s.adjust,
              assets=ASSETS, sim=s)
    # the system's catalogue and stock (b): the stock export at every quarter end (by brand); in December the system is 650 lower for
    # 宜室布艺 (a curtain written off in the system, not yet in 库存调整)
    bk['products'] = [(c, it['name'], it['brand'], it['cost']) for c, it in s.items.items()]
    bk['monthly'] = True
    bk['catalog'] = [(c, it['name'], it['brand'], it['cost'], it['price']) for c, it in s.items.items()]
    big = max((o for o in s.orders if len(o['lines']) >= 2), key=lambda o: sum(len(ln['items']) for ln in o['lines']))
    bk['tc_example'] = dict(no=big['no'], items=[(i['code'], abs(i['qty'])) for ln in big['lines'] for i in ln['items'] if i['qty'] > 0])
    bk['stock'] = []
    for d, st in sorted(s.snap.items()):
        rows = [('', b, '总仓', None, round(v - (650 if (d.month == 12 and b == '宜室布艺') else 0), 2)) for b, v in st.items()]
        bk['stock'].append(dict(d=d, rows=rows))
    bk['brand_code'] = lambda b: f'{BINFO[b][1]}-101'
    return bk


ASSETS = [
    dict(no='ZC001', name='城东店装修', cat='装修', shop='城东店', d=D(2024, 6, 15), orig=360000),
    dict(no='ZC002', name='城西店装修', cat='装修', shop='城西店', d=D(2024, 9, 10), orig=300000),
    dict(no='ZC003', name='南湖店装修', cat='装修', shop='南湖店', d=D(2025, 3, 5), orig=240000),
    dict(no='ZC004', name='北站店装修', cat='装修', shop='北站店', d=D(2025, 5, 20), orig=200000),
    dict(no='ZC005', name='新区店装修', cat='装修', shop='新区店', d=D(2025, 8, 8), orig=260000),
    dict(no='ZC006', name='城东店展厅灯具', cat='展具货架', shop='城东店', d=D(2025, 10, 12), orig=48000),
    dict(no='ZC007', name='送货车', cat='运输工具', d=D(2026, 2, 25), orig=118000, salv=0.05),
    dict(no='ZC008', name='南湖店展架', cat='展具货架', shop='南湖店', d=D(2026, 5, 10), orig=36000),
    dict(no='ZC009', name='收银电脑', cat='电子设备', d=D(2023, 4, 10), orig=6800, dd=D(2026, 9, 15), price=300),
]


if __name__ == '__main__':
    bk = book()
    s = bk['sim']
    n_lines = sum(len(o['lines']) for o in bk['orders'])
    print(len(bk['orders']), 'orders', n_lines, 'lines', len(bk['purchases']), 'purchases', len(bk['cash']), 'cash', len(bk['fees']), 'fees')
    print('stock', {b: round(v) for b, v in s.stock.items()})
    print('balances', {a: round(v, 2) for a, v in s.bal.items()})
    print('ap', {a: round(v, 2) for a, v in s.ap.items()})
