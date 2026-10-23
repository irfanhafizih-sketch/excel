"""Synthetic test of A080 (加油站): 开账 2025-10-01, six months of a three-tank station — meter readings for six nozzles every day
(price changes split by time, a fuel change in two tanks, a missed day, calibration returns, discounts, a 起码 typed by hand, a summary
day without readings, a nozzle row with system litres), credit sales (discount prices, a prepaying customer, the owner's own use, the
station's own use, goods on credit), deliveries (one truck split into two tanks, freight paid to the carrier or with the oil, invoices),
dips (month ends, one before a delivery the same day), non-oil goods (purchase, sale, gifts, write-off, count), the cash book (scan money
arriving the next day with fees, cash deposits, staff WeChat collections, single-sided transfers, every category type, prepaid and
amortized costs, wages, taxes with 所属月份 before and after 开账), staff advances, adjustments, tax returns — plus a few rows filled in
wrong on purpose. Every report figure is compared with an independent Python model of the same rules.
usage: test80.py <recalc.py> <输出资料夹> [--reuse]        three recalculated views: 2025-12 (实缴), 2026-03 (实缴), 2026-02 (估算)
       test80.py <recalc.py> <输出资料夹> --pair [--clean]  the two linked books with this data (示范 with --clean)"""
import datetime as dt
import os
import random
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout80 import *
from presets80 import CATEGORIES as PRE_CAT, FUELS, GOODS as PRE_GOODS, PARTIES as PRE_PARTIES

D = dt.date
T = dt.time
OPEN = D(2025, 10, 1)
X = 'X'                     # row filled in wrong on purpose (left out with --clean)
VERBOSE = False


def xr(x, n=2):
    """Excel ROUND (half away from zero, on the 15-digit value)"""
    if x is None:
        return 0.0
    q = Decimal(1).scaleb(-n)
    return float(Decimal(format(x, '.15g')).quantize(q, rounding=ROUND_HALF_UP))


def serial(d):
    return (d - D(1899, 12, 30)).days


def ymi(d):
    return d.year * 100 + d.month if isinstance(d, D) else 0


def mseq_ym(ym):
    return (ym // 100) * 12 + ym % 100 - 1


def ym_of_seq(s):
    return (s // 12) * 100 + s % 12 + 1


def num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return float(v) if num(v) else 0.0


# ============================================================================= master data
SETTINGS = dict(name='测试加油站', open=OPEN, maker='测试', vat=0.13, city=0.05, edu=0.03, edu2=0.02, sur=0.005, taxmode='实缴', unrep='是',
                credit0=5000, l_gas=1388, l_die=1176, diff_tip=50, pre_cash=1200, tax_open=3000, capital=100000)
ACCS = [('工行（对公）', '公户', '加油站', 50000), ('农信（公户）', '公户', '加油站', 20000), ('出纳（建行）', '私户', '杨安娜', 5000),
        ('现金', '现金', '加油站', 1000), ('捎吉玛', '个人代收', '捎吉玛', 0), ('乌尼尔婶婶', '私户', '乌尼尔婶婶', 0)]
TANKS = [('1号罐', '汽油', 50000, 20000, 116000, 5000), ('2号罐', '柴油', 50000, 15000, 78000, 5000), ('3号罐', '柴油', 50000, 10000, 55000, 5000)]
NOZ = [('1号机1枪', '1号机', '1号罐', '92号', 100000), ('1号机2枪', '1号机', '1号罐', '95号', 20000), ('2号机1枪', '2号机', '2号罐', '0号', 50000),
       ('2号机2枪', '2号机', '2号罐', '0号', 60000), ('3号机1枪', '3号机', '3号罐', '-10号', 7000), ('3号机2枪', '3号机', '3号罐', '-10号', 30000)]
PRODS = [(n, k, p) for n, k, p, _ in FUELS]
GOODS = [(g[0], g[4], {'尿素20L': (10, 400), '防冻液红': (5, 100)}.get(g[0], (0, 0)), g[7]) for g in PRE_GOODS]   # name, price, (q0, v0), safe
STAFF = [('杨安娜', '出纳', 5000, None, None, 0), ('捎吉玛', '加油员', 5000, D(2025, 11, 1), None, 0), ('刘旺霞', '报税会计', 800, None, None, 4800),
         ('临时工', '临时', 3000, D(2025, 10, 1), D(2025, 12, 1), 0)]
DTS = [('安全责任险（去年交的）', '保险费', 1500, 3), ('宽带网费（开账前预交）', '水电网费', 207, 3)]
OPEN_PARTY = {'米老板': (25911, 0, 0, 0), '额尔和图嘎查': (9956.88, 0, 0, 0), '高飞润滑油': (0, 500, 0, 0), '杨安娜': (0, 2912.23, 0, 0),
              '乌尼尔婶婶': (0, 0, 0, 50000)}
PARTY_EXTRA = [('安全咨询公司', '供应商'), ('设备公司', '供应商'), ('打印店', '其他'), ('韩少杰', '个人'), ('农商银行', '借款'), ('临时工', '员工')]
PARTIES = [(n, k) for n, k, *_ in PRE_PARTIES] + PARTY_EXTRA
CATS = [(c[0], c[1], c[2], c[3], c[4], c[5]) for c in PRE_CAT]


def cat_info(name):
    for n, t, item, tax, cf, months in CATS:
        if n == name:
            item_u = item or {'费用': '其他费用', '资产购置': '折旧摊销', '其他收入': '其他收入'}.get(t, '')
            cf_u = cf or CF_DEFAULT.get(t, '其他')
            return dict(type=t, item=item_u, tax=tax or '', cf=cf_u, months=months or 0)
    return None


# price schedule (product → [(date, minute, price)]): a change at minute m applies to readings taken after it
PRICES = {'92号': [(OPEN, 0, 6.90), (D(2025, 11, 20), 720, 7.10), (D(2026, 2, 25), 0, 7.25)],
          '95号': [(OPEN, 0, 7.40), (D(2025, 11, 20), 720, 7.60), (D(2026, 2, 25), 0, 7.80)],
          '0号': [(OPEN, 0, 6.30), (D(2026, 3, 6), 0, 6.50)],
          '-20号': [(D(2025, 11, 16), 0, 6.60), (D(2026, 1, 10), 0, 6.75)],
          '-10号': [(OPEN, 0, 6.50)],
          '-35号': [(D(2025, 12, 2), 0, 7.00), (D(2026, 3, 10), 0, 6.90)]}
TANK_PROD = {'1号罐': [(OPEN, None)], '2号罐': [(OPEN, '0号'), (D(2025, 11, 16), '-20号'), (D(2026, 3, 6), '0号')],
             '3号罐': [(OPEN, '-10号'), (D(2025, 12, 2), '-35号')]}


def price_at(prod, d, minute=1440):
    p = None
    for dd, mm, pr in PRICES[prod]:
        if (dd, mm) <= (d, minute):
            p = pr
    return p


def prod_of(noz, d):
    tank = [n for n in NOZ if n[0] == noz][0][2]
    if tank == '1号罐':
        return [n for n in NOZ if n[0] == noz][0][3]
    p = None
    for dd, pr in TANK_PROD[tank]:
        if dd <= d:
            p = pr
    return p


# ============================================================================= the synthetic books
def row(**kw):
    return kw


class Gen:
    def __init__(self):
        self.rnd = random.Random(80)
        self.rb, self.ga, self.jh, self.pd, self.spj, self.zj, self.fy, self.tz, self.sb = [], [], [], [], [], [], [], [], []
        self.read = {n[0]: float(n[4]) for n in NOZ}
        self.day_amt = {}            # date -> sales amount (for the cash receipts)
        self.tank_out = {}           # (tank, date, minute) -> litres sold
        self._rb()
        self._ga()
        self._jh()
        self._spj()
        self._pd()
        self._zj()
        self._fy()
        self._tz_sb()

    # ---------------------------------------------------------------- 加油日报
    def _rb(self):
        rnd = self.rnd
        LIM = {'1号机1枪': (250, 450), '1号机2枪': (20, 60), '2号机1枪': (60, 160), '2号机2枪': (30, 100), '3号机1枪': (0, 80),
               '3号机2枪': (40, 160)}
        last_prod = {n[0]: n[3] for n in NOZ}
        last_price = {n[0]: None for n in NOZ}              # the first row of every nozzle has its price typed
        d = OPEN
        pending_start = {}
        while d <= D(2026, 3, 31):
            for noz, mach, tank, _, _ in NOZ:
                if d == D(2025, 12, 5) and tank == '3号罐':
                    continue                                        # missed day: next row covers two days
                if d == D(2026, 3, 15) and tank == '3号罐':
                    continue                                        # summary row below
                lo, hi = LIM[noz]
                litres = xr(rnd.uniform(lo, hi), 2)
                prod = prod_of(noz, d)
                splits = []
                if d == D(2025, 11, 20) and tank == '1号罐':
                    splits = [(T(12, 0), xr(litres * 0.45, 2)), (None, xr(litres * 0.55, 2))]
                elif d == D(2026, 2, 20) and tank == '1号罐':
                    splits = [(T(9, 30), xr(litres * 0.3, 2)), (None, xr(litres * 0.7, 2))]
                else:
                    splits = [(None, litres)]
                for k, (tm, lit) in enumerate(splits):
                    r = row(date=d, noz=noz)
                    if tm:
                        r['time'] = tm
                    minute = tm.hour * 60 + tm.minute if tm else 1438
                    ret = 0.0
                    if d == D(2025, 12, 1) and noz in ('1号机1枪', '3号机2枪'):
                        ret = 50.0 if noz == '1号机1枪' else 30.0
                        r['ret'] = ret
                    if noz == '1号机1枪' and d.day % 10 == 3:
                        r['disc'] = 20
                    p = price_at(prod, d, minute)
                    if prod != last_prod[noz]:
                        r['prod'] = prod
                        r['price'] = p
                    elif p != last_price[noz]:
                        r['price'] = p
                    if noz in pending_start:
                        r['start'] = pending_start.pop(noz)
                    if d == D(2026, 1, 3) and noz == '2号机1枪':
                        self.read[noz] += 5.0                       # 5 litres nobody wrote down
                        r['start'] = xr(self.read[noz], 2)
                    if d == D(2026, 3, 20) and noz == '1号机2枪':
                        r['qty_in'] = lit
                        self.read[noz] = xr(self.read[noz] + lit + ret, 2)
                    else:
                        self.read[noz] = xr(self.read[noz] + lit + ret, 2)
                        r['end'] = self.read[noz]
                    last_prod[noz], last_price[noz] = prod, p
                    self.rb.append(r)
                    self.day_amt[d] = self.day_amt.get(d, 0) + lit * p - N(r.get('disc'))
                    self.tank_out.setdefault(tank, []).append((d, minute, lit))
            if d == D(2026, 3, 15):
                self.rb.append(row(date=d, tank='3号罐', prod='-35号', qty_in=300.0, amt_in=2070.0, note='油管系统当天汇总'))
                self.day_amt[d] = self.day_amt.get(d, 0) + 2070.0
                self.tank_out.setdefault('3号罐', []).append((d, 1438, 300.0))
                for noz, part in (('3号机1枪', 100.0), ('3号机2枪', 200.0)):
                    self.read[noz] = xr(self.read[noz] + part, 2)
                    pending_start[noz] = self.read[noz]
            d += dt.timedelta(days=1)
        # wrong on purpose
        self.rb.append(row(date=D(2026, 1, 15), noz='4号机1枪', end=500, _x=X))
        self.rb.append(row(date=D(2026, 3, 25), noz='1号机1枪', note='止码忘了填', _x=X))
        self.rb.append(row(date=D(2025, 9, 30), tank='1号罐', prod='92号', qty_in=10, _x=X))

    # ---------------------------------------------------------------- 挂账登记
    def _ga(self):
        g = self.ga
        d = D(2025, 10, 3)
        i = 0
        while d <= D(2026, 3, 29):
            prod = prod_of('2号机1枪', d) if i % 2 == 0 else prod_of('3号机2枪', d)
            qty = xr(20 + (i * 37) % 180, 2)
            r = row(date=d, cus='米老板', item=prod, qty=qty, car='蒙K米老板')
            if d < D(2026, 1, 1):
                if i % 3 == 0:
                    r['dprice'] = xr(price_at(prod, d) - 0.3, 2)
                elif i % 3 == 1:
                    r['disc_in'] = 10
            if i % 5 == 4:
                r['price'] = price_at(prod, d)
            g.append(r)
            d += dt.timedelta(days=4)
            i += 1
        for k, dd in enumerate([D(2025, 11, 12), D(2025, 11, 30), D(2025, 12, 20), D(2026, 1, 25), D(2026, 3, 1)]):
            prod = prod_of('2号机1枪', dd)
            g.append(row(date=dd, cus='鄂尔多斯市银盛建筑有限公司', item=prod, qty=300.0 + 50 * k, price=xr(price_at(prod, dd) + 0.5, 2),
                         inv='已开票'))
        for mm in range(6):
            y, m = (2025, 10 + mm) if mm < 3 else (2026, mm - 2)
            g.append(row(date=D(y, m, 8), cus='呼庆图', item='92号', qty=60.0 + mm, note='法人自用'))
        g.append(row(date=D(2025, 12, 12), cus='本站自用', item='92号', qty=30.0, note='去东胜培训'))
        g.append(row(date=D(2026, 2, 12), cus='本站自用', item='92号', qty=25.5))
        g.append(row(date=D(2025, 11, 2), cus='零散挂账', amt_in=100))
        g.append(row(date=D(2026, 1, 21), cus='零散挂账', item='0号', amt_in=230))
        g.append(row(date=D(2025, 12, 23), cus='米老板', item='尿素20L', qty=1))
        g.append(row(date=D(2026, 2, 2), cus='张三', item='92号', qty=40.0, _x=X))

    # ---------------------------------------------------------------- 油品进货
    def _jh(self):
        j = self.jh
        j.append(row(date=D(2025, 10, 15), tank='1号罐', prod='92号', sup='延长石油', contact='刘怀权', t_out=22.0, t_wb=22.02, tprice=8100,
                     fprice=150, wb=30, wb_to='过磅站', inv='无票', dens_lab=0.739, dens=0.745, v0=5000.5, v1=34600.5, truck='陕J77999'))
        j.append(row(date=D(2025, 11, 15), no='N1115', tank='2号罐', prod='-20号', sup='科瑞达石油', t_out=30.0, tprice=6800, fprice=100,
                     frt_to='银军运输', wb=30, wb_to='过磅站', inv='专票', dens=0.849, v0=2500, v1=23000, note='一车分两罐'))
        j.append(row(date=D(2025, 11, 15), no='N1115', tank='3号罐', prod='-20号', lit_in=14800, note='一车分两罐'))
        j.append(row(date=D(2025, 12, 10), tank='1号罐', prod='92号', sup='宁鲁石化（汉能）', t_out=20.5, tprice=8300, oil_in=170150,
                     fprice=100, wb=30, wb_to='过磅站', other=200, inv='专票', vat_in=19000, dens=0.752, lit_in=27300))
        j.append(row(date=D(2026, 1, 12), tank='3号罐', prod='-35号', sup='科瑞达石油', t_out=18.0, tprice=7200, frt_in=1800,
                     frt_to='银军运输', inv='普票', lit_in=21100))
        j.append(row(date=D(2026, 2, 20), time=T(10, 0), tank='1号罐', prod='92号', sup='延长石油', t_wb=21.0, tprice=8000, fprice=150,
                     wb=30, wb_to='过磅站', inv='无票', lit_in=28000))
        j.append(row(date=D(2026, 3, 5), tank='2号罐', prod='0号', sup='科瑞达石油', t_out=25.0, tprice=7000, fprice=100,
                     frt_to='银军运输', inv='专票', lit_in=29500))
        j.append(row(date=D(2026, 3, 18), prod='0号', sup='科瑞达石油', t_out=1.0, tprice=7000, lit_in=1200, _x=X))
        j.append(row(date=D(2026, 3, 22), tank='3号罐', prod='-35号', sup='某油厂', t_out=2.0, tprice=7300, lit_in=2500, inv='无票', _x=X))

    # ---------------------------------------------------------------- 商品进出
    def _spj(self):
        s = self.spj
        s.append(row(date=D(2025, 10, 10), type='进货', item='尿素20L', qty=20, price=38, sup='高飞润滑油'))
        s.append(row(date=D(2025, 11, 5), type='进货', item='防冻液红', qty=10, price=18, sup='杨安娜', note='出纳垫付买的'))
        s.append(row(date=D(2026, 1, 8), type='进货', item='尿素10L', qty=10, price=18, sup='高飞润滑油'))
        s.append(row(date=D(2026, 1, 9), type='进货', item='防冻液红', qty=10, price=19, sup='高飞润滑油'))
        s.append(row(date=D(2026, 2, 15), type='进货', item='玻璃水', qty=24, price=3, amt_in=70, sup='高飞润滑油'))
        rnd = random.Random(81)
        d = D(2025, 10, 4)
        while d <= D(2026, 3, 28):
            it = rnd.choice(['尿素20L', '尿素20L', '防冻液红'] + (['尿素10L'] if d > D(2026, 1, 8) else [])
                            + (['玻璃水'] if d > D(2026, 2, 15) else []))
            r = row(date=d, type='销售', item=it, qty=1 + (d.day % 2))
            if it == '防冻液红':
                r['price'] = 35
            s.append(r)
            self.day_amt[d] = self.day_amt.get(d, 0) + (35 if it == '防冻液红' else dict(尿素20L=60, 尿素10L=35, 玻璃水=10)[it]) * r['qty']
            d += dt.timedelta(days=7)
        s.append(row(date=D(2026, 2, 20), type='赠送领用', item='玻璃水', qty=4, note='送客户'))
        s.append(row(date=D(2026, 1, 20), type='报损', item='防冻液红', qty=1, note='冻裂了'))
        s.append(row(date=D(2025, 12, 31), type='盘点', item='尿素20L', qty=None, note='年底盘点'))      # qty filled after a dry run
        s.append(row(date=D(2026, 3, 31), type='盘点', item='防冻液红', qty=None))
        s.append(row(date=D(2026, 3, 1), type='销售', item='机油', qty=1, _x=X))

    # ---------------------------------------------------------------- 油罐盘点
    def _pd(self):
        p = self.pd
        for (y, m) in [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]:
            last = (D(y, m + 1, 1) - dt.timedelta(days=1)) if m < 12 else D(y, 12, 31)
            for tank in ('1号罐', '2号罐', '3号罐'):
                p.append(row(date=last, tank=tank, qty=None, who='杨安娜'))     # measured litres set after the dry run
        p.append(row(date=D(2026, 2, 20), time=T(9, 45), tank='1号罐', qty=None, note='卸油前量的'))
        p.append(row(date=D(2026, 1, 31), qty=12000, _x=X))

    # ---------------------------------------------------------------- 资金流水
    def z(self, date, acct, cat, inc=None, out=None, party=None, memo=None, fee=None, belong=None, peer=None, months=None, _x=None):
        r = dict(date=date, acct=acct, cat=cat, inc=inc, out=out, party=party, memo=memo, fee=fee, belong=belong, peer=peer, months=months)
        if _x:
            r['_x'] = _x
        self.zj.append(r)

    def _zj(self):
        z = self.z
        credit_day = {}
        for r in self.ga:
            if r.get('_x'):
                continue
            amt = N(r.get('amt_in')) or N(r.get('qty')) * (N(r.get('price')) or (price_at(r['item'], r['date']) if r.get('item') in PRICES
                                                                                    else 60))
            credit_day[r['date']] = credit_day.get(r['date'], 0) + amt
        cash_bal = 1000.0
        sjm_bal = 0.0
        short = {D(2025, 11, 7): 50, D(2025, 12, 31): 30, D(2026, 2, 11): 80}
        d = OPEN
        while d <= D(2026, 3, 31):
            due = xr(self.day_amt.get(d, 0) - credit_day.get(d, 0), 2)
            cash = xr(due * 0.3, 0)
            scan = xr(due - cash - short.get(d, 0), 2)
            bank = '工行（对公）' if d < D(2026, 1, 1) else '农信（公户）'
            if d.day % 10 == 7:
                z(d + dt.timedelta(days=1), '捎吉玛', '扫码收款', inc=scan, belong=d, memo=f'{d:%m-%d} 扫码（员工微信）')
                sjm_bal += scan
            else:
                fee = xr(scan * 0.003, 2)
                z(d + dt.timedelta(days=1), bank, '扫码收款', inc=xr(scan - fee, 2), fee=fee, belong=d, memo=f'{d:%m-%d} 扫码')
            z(d, '现金', '现金收款', inc=cash, memo=f'{d:%m-%d} 现金')
            cash_bal += cash
            if d.weekday() == 0 and cash_bal > 1500:
                amt = xr(cash_bal - 500, 0)
                z(d, '现金', '内部转款', out=amt, peer=bank, memo='现金存银行')
                cash_bal -= amt
            if d.weekday() == 6 and sjm_bal > 0:
                z(d, '捎吉玛', '内部转款', out=xr(sjm_bal, 2), memo='转婶婶')
                z(d, '乌尼尔婶婶', '内部转款', inc=xr(sjm_bal, 2), memo='捎吉玛转来')
                sjm_bal = 0.0
            d += dt.timedelta(days=1)
        # fuel and goods payments
        z(D(2025, 10, 12), '工行（对公）', '投资人投入', inc=300000, party='乌尼尔婶婶', memo='婶婶投入调油款')
        z(D(2025, 10, 13), '工行（对公）', '调油费', out=150000, party='延长石油')
        z(D(2025, 10, 16), '工行（对公）', '调油费', out=31500, party='延长石油')
        z(D(2025, 10, 15), '出纳（建行）', '过磅费', out=30, party='过磅站')
        z(D(2025, 11, 12), '工行（对公）', '调油费', out=204500, party='科瑞达石油', memo='多付 500')
        z(D(2025, 11, 18), '工行（对公）', '运费', out=3000, party='银军运输')
        z(D(2025, 11, 15), '出纳（建行）', '过磅费', out=30, party='过磅站')
        z(D(2025, 12, 8), '工行（对公）', '调油费', out=172400, party='宁鲁石化（汉能）')
        z(D(2025, 12, 10), '出纳（建行）', '过磅费', out=30, party='过磅站')
        z(D(2026, 1, 10), '农信（公户）', '调油费', out=129100, party='科瑞达石油')
        z(D(2026, 1, 15), '农信（公户）', '运费', out=1800, party='银军运输')
        z(D(2026, 2, 18), '乌尼尔婶婶', '调油费', out=50000, party='延长石油')
        z(D(2026, 2, 19), '农信（公户）', '调油费', out=121150, party='延长石油')
        z(D(2026, 2, 20), '出纳（建行）', '过磅费', out=30, party='过磅站')
        z(D(2026, 3, 3), '农信（公户）', '调油费', out=100000, party='科瑞达石油')
        z(D(2026, 3, 3), '工行（对公）', '调油费', out=75000, party='科瑞达石油')
        z(D(2025, 10, 25), '工行（对公）', '商品货款', out=1260, party='高飞润滑油')
        z(D(2026, 2, 28), '农信（公户）', '商品货款', out=370, party='高飞润滑油')
        # customers
        z(D(2025, 10, 19), '工行（对公）', '收回挂账款', inc=9956.88, party='额尔和图嘎查', memo='2025 年油款')
        z(D(2025, 10, 28), '工行（对公）', '收回挂账款', inc=25911, party='米老板', memo='去年的')
        z(D(2025, 12, 30), '出纳（建行）', '收回挂账款', inc=8000, party='米老板')
        z(D(2026, 2, 27), '农信（公户）', '收回挂账款', inc=10000, party='米老板')
        z(D(2025, 11, 10), '工行（对公）', '客户预付油款', inc=13000, party='鄂尔多斯市银盛建筑有限公司')
        z(D(2026, 3, 20), '工行（对公）', '客户预付油款', out=500, party='鄂尔多斯市银盛建筑有限公司', memo='退一部分')
        # staff advances
        z(D(2025, 10, 25), '出纳（建行）', '报销垫付款', out=2912.23, party='杨安娜', memo='去年垫付的')
        z(D(2025, 12, 31), '工行（对公）', '报销垫付款', out=688.46, party='杨安娜')
        z(D(2026, 2, 28), '农信（公户）', '报销垫付款', out=430.88, party='杨安娜')
        z(D(2026, 3, 3), '工行（对公）', '付欠费', out=10000, party='安全咨询公司', memo='应急预案尾款（部分）')
        # expenses
        for k, (y, m) in enumerate([(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]):
            bank = '工行（对公）' if y == 2025 else '农信（公户）'
            z(D(y, m, 3), bank, '电费', out=600 + 10 * k)
            z(D(y, m, 21), bank, '银行手续费', out=4.5 + k)
        z(D(2025, 10, 20), '出纳（建行）', '宽带网费', out=414, months=6, memo='预交半年')
        z(D(2025, 11, 16), '工行（对公）', '检测报告费', out=2100, memo='电气检测')
        z(D(2025, 12, 3), '工行（对公）', '应急预案', out=3000, memo='预付款')
        z(D(2026, 1, 20), '农信（公户）', '安全责任险', out=2000)
        z(D(2026, 1, 29), '农信（公户）', '设备购置', out=6600, memo='二号机主板、油管系统')
        z(D(2025, 11, 20), '出纳（建行）', '赠品采购', out=171.08)
        z(D(2026, 1, 20), '出纳（建行）', '赠品采购', out=232.89)
        z(D(2025, 12, 18), '出纳（建行）', '差旅交通', out=25)
        z(D(2026, 2, 12), '出纳（建行）', '业务招待', out=490)
        z(D(2025, 12, 16), '出纳（建行）', '新站项目投入', out=72, memo='地震报告彩打')
        z(D(2026, 3, 13), '现金', '管理杂费', out=280, memo='雇人挖厕所')
        z(D(2025, 12, 21), '工行（对公）', '银行利息', inc=13.57)
        z(D(2026, 3, 21), '农信（公户）', '银行利息', inc=10.46)
        z(D(2026, 2, 9), '农信（公户）', '其他收入', inc=326.43, memo='手续费补贴')
        # wages
        for (y, m) in [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]:
            bank = '工行（对公）' if y == 2025 else '农信（公户）'
            z(D(y, m, 25), bank, '发工资', out=5000, party='杨安娜', belong=D(y, m, 1))
        for (y, m) in [(2025, 11), (2025, 12), (2026, 1), (2026, 2)]:
            z(D(y, m, 28), '工行（对公）' if y == 2025 else '农信（公户）', '发工资', out=5000, party='捎吉玛',
              belong=D(y, m, 1))
        z(D(2025, 10, 8), '工行（对公）', '发工资', out=4800, party='刘旺霞', belong=D(2025, 9, 1), memo='上半年')
        z(D(2026, 1, 6), '农信（公户）', '发工资', out=2400, party='刘旺霞', belong=D(2025, 12, 1), memo='10～12 月')
        for m in (10, 11, 12):
            z(D(2025, m, 28), '工行（对公）', '发工资', out=3000, party='临时工', belong=D(2025, m, 1))
        # taxes
        z(D(2025, 10, 20), '工行（对公）', '增值税', out=2500, belong=D(2025, 9, 1), memo='补缴开账前的')
        tx = [(D(2025, 11, 15), 1200, 126, D(2025, 10, 1)), (D(2025, 12, 15), 900, 94.5, D(2025, 11, 1)),
              (D(2026, 1, 15), 1600, 168, D(2025, 12, 1)), (D(2026, 2, 15), 1500, 157.5, D(2026, 1, 1)), (D(2026, 3, 15), 1100, 115.5, D(2026, 2, 1))]
        for d, v, s, b in tx:
            bank = '工行（对公）' if d.year == 2025 else '农信（公户）'
            z(d, bank, '增值税', out=v, belong=b)
            z(d, bank, '城建税及附加', out=s, belong=b)
        for (y, m), b in zip([(2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)],
                             [D(2025, 10, 1), D(2025, 11, 1), D(2025, 12, 1), D(2026, 1, 1), D(2026, 2, 1)]):
            z(D(y, m, 9), '工行（对公）' if y == 2025 else '农信（公户）', '工会经费', out=216, belong=b)
        z(D(2026, 1, 10), '农信（公户）', '印花税', out=95.88, belong=D(2025, 12, 1))
        z(D(2026, 2, 20), '农信（公户）', '房产税土地使用税', out=1150.02)
        z(D(2026, 3, 20), '农信（公户）', '企业所得税', out=2000, belong=D(2026, 3, 1))
        # 往来
        z(D(2025, 10, 6), '出纳（建行）', '个人使用', out=5237.62, party='杨安娜', memo='还信用卡')
        z(D(2025, 10, 20), '出纳（建行）', '个人存入', inc=5237.62, party='杨安娜', memo='还回来')
        z(D(2026, 1, 26), '出纳（建行）', '个人使用', out=472.28, party='杨安娜', memo='自动扣贷款')
        z(D(2025, 11, 14), '出纳（建行）', '往来款', out=300, party='韩少杰', memo='投标平台费，待退回')
        z(D(2026, 3, 15), '农信（公户）', '投资人取回', out=10000, party='乌尼尔婶婶')
        z(D(2026, 1, 5), '农信（公户）', '借款', inc=30000, party='农商银行')
        z(D(2026, 3, 5), '农信（公户）', '借款', out=10000, party='农商银行')
        # wrong on purpose
        z(D(2026, 2, 5), '出纳（建行）', '杂项', out=88, memo='类别不在表里', _x=X)
        z(D(2026, 2, 6), '农信（公户）', '调油费', out=500, memo='没选单位', _x=X)
        z(D(2026, 2, 7), '农信（公户）', '内部转款', out=100, peer='农信（公户）', _x=X)
        z(D(2026, 2, 8), '出纳（建行）', '电费', out=50, fee=1, _x=X)
        z(D(2026, 2, 9), '乌尼尔婶婶', '内部转款', inc=1000, memo='只记了一边', _x=X)
        z(D(2025, 9, 28), '工行（对公）', '电费', out=99, memo='开账前', _x=X)

    # ---------------------------------------------------------------- 费用登记、调整、申报
    def _fy(self):
        f = self.fy
        f.append(row(date=D(2025, 10, 5), party='杨安娜', cat='电费', memo='0262 商电费', amt=288.23, belong=D(2025, 9, 1)))
        f.append(row(date=D(2025, 11, 7), party='杨安娜', cat='电费', memo='2635 采暖电费', amt=220.23))
        f.append(row(date=D(2025, 12, 27), party='杨安娜', cat='安全经费', memo='手套 720 双', amt=282.79))
        f.append(row(date=D(2026, 1, 2), party='杨安娜', cat='赠品采购', memo='湿巾', amt=148.09))
        f.append(row(date=D(2026, 2, 3), party='郝日娃', cat='差旅交通', memo='培训住宿', amt=400.34))
        f.append(row(date=D(2026, 2, 1), party='安全咨询公司', cat='应急预案', memo='应急预案尾款', amt=27000))
        f.append(row(date=D(2026, 3, 10), party='设备公司', cat='设备购置', memo='收款音响、小票机', amt=1225))
        f.append(row(date=D(2026, 2, 10), party='打印店', cat='新站项目投入', memo='稳评报告', amt=136))
        f.append(row(date=D(2026, 3, 1), party='某人', cat='电费', amt=50, _x=X))
        f.append(row(date=D(2026, 3, 2), party='杨安娜', cat='往来款', amt=100, _x=X))

    def _tz_sb(self):
        t = self.tz
        t.append(row(date=D(2025, 12, 31), type='营业款短款', amt=50, memo='12-31 少收'))
        t.append(row(date=D(2026, 2, 28), type='营业款长款', amt=20))
        t.append(row(date=D(2026, 3, 31), type='挂账核销（收不回来）', party='零散挂账', amt=100))
        t.append(row(date=D(2026, 3, 31), type='应付核销（不用付了）', party='高飞润滑油', amt=50))
        t.append(row(date=D(2026, 3, 31), type='其他应收核销', party='韩少杰', amt=300))
        t.append(row(date=D(2026, 3, 31), type='挂账核销（收不回来）', party='谁', amt=10, _x=X))
        self.sb.append(row(month=D(2025, 12, 1), sales=200000, out_tax=26000))
        self.sb.append(row(month=D(2026, 1, 1), vat=1500, sur=157.5))


GEN = None


def gen():
    global GEN
    if GEN is None:
        GEN = Gen()
        _settle_counts(GEN)
    return GEN


def keep(rows, clean):
    return [r for r in rows if not (clean and r.get('_x'))]


# ============================================================================= the model: entry-book columns
def find(lst, x):
    for i, v in enumerate(lst):
        if v == x and x not in ('', None):
            return i + 1
    return 0


ACC_N = [a[0] for a in ACCS]
TANK_N = [t[0] for t in TANKS]
NOZ_N = [n[0] for n in NOZ]
PROD_N = [p[0] for p in PRODS]
GOODS_N = [g[0] for g in GOODS]
PARTY_N = [p[0] for p in PARTIES]
CAT_N = [c[0] for c in CATS]
EMP_N = [s[0] for s in STAFF]


def party_kind(i):
    return WL_KINDS.index(PARTIES[i - 1][1]) + 1 if i else 0


class Entry:
    """the entry book's automatic columns for one set of rows"""

    def __init__(self, g, clean, settings):
        self.S = settings
        self.open_ym, self.open_seq = ymi(OPEN), OPEN.year * 12 + OPEN.month - 1
        self.rb = self._rb(keep(g.rb, clean))
        self.ga = self._ga(keep(g.ga, clean))
        self.jh = self._jh(keep(g.jh, clean))
        self.pd = self._pd(keep(g.pd, clean))
        self.spj = self._spj(keep(g.spj, clean))
        self.zj = self._zj(keep(g.zj, clean))
        self.fy = self._fy(keep(g.fy, clean))
        self.tz = self._tz(keep(g.tz, clean))
        self.sb = self._sb(keep(g.sb, clean))

    def _rb(self, rows):
        out = []
        last = {}
        for p, r in enumerate(rows, 1):
            e = dict(r)
            noz = r.get('noz') or ''
            ni = find(NOZ_N, noz)
            prev = last.get(noz, 0) if ni else 0
            pv = out[prev - 1] if prev else None
            if ni:
                start = r['start'] if num(r.get('start')) else (pv['end_u'] if pv else NOZ[ni - 1][4])
                if num(r.get('end')):
                    end = r['end']
                elif num(r.get('qty_in')):
                    end = start + r['qty_in'] + N(r.get('ret'))
                else:
                    end = start
                outq = end - start
            else:
                start = end = None
                outq = r['qty_in'] + N(r.get('ret')) if num(r.get('qty_in')) else 0
            qty = outq - N(r.get('ret'))
            if r.get('prod'):
                prod = r['prod']
            elif ni:
                prod = pv['prod_u'] if pv else NOZ[ni - 1][3]
            else:
                prod = ''
            pi = find(PROD_N, prod)
            pchg = (0 if pv['prod_u'] == prod else 1) if (ni and pv) else 1
            if num(r.get('price')):
                price = r['price']
            elif num(r.get('amt_in')) and qty != 0:
                price = xr(r['amt_in'] / qty, 4)
            elif ni and pchg == 0:
                price = pv['price_u']
            else:
                price = PRODS[pi - 1][2] if pi else 0
            amt = r['amt_in'] if num(r.get('amt_in')) else xr(qty * price, 2)
            tank = NOZ[ni - 1][2] if ni else (r.get('tank') or '')
            ti = find(TANK_N, tank)
            kind = (1 if PRODS[pi - 1][1] == '汽油' else 2) if pi else 0
            ym = ymi(r['date'])
            ok = 1 if (ym >= self.open_ym and ti and pi) else 0
            tm = r.get('time')
            slot = tm.hour * 60 + tm.minute if tm else 1438
            e.update(noz_i=ni, prev=prev, start_u=start, end_u=end, out=outq, qty=qty, prod_u=prod, prod_i=pi, price_u=price, amt=amt,
                     ret_amt=xr(N(r.get('ret')) * price, 2), net=amt - N(r.get('disc')), tank_u=tank, tank_i=ti, kind=kind, ym=ym, ok=ok,
                     key=(serial(r['date']) - 40000) * 10 ** 9 + slot * 10 ** 5 + 2 * 10 ** 4 + p if ok else None, disc=N(r.get('disc')),
                     ret=N(r.get('ret')), date=r['date'])
            out.append(e)
            if ni:
                last[noz] = p
        return out

    def _ga(self, rows):
        out = []
        for r in rows:
            e = dict(r)
            item = r.get('item') or ''
            pi, gi = find(PROD_N, item), find(GOODS_N, item)
            if num(r.get('price')):
                price = r['price']
            elif pi:
                cand = [x for x in self.rb if x['prod_u'] == item and x['date'] <= r['date'] and x['ok'] == 1]
                price = cand[-1]['price_u'] if cand else PRODS[pi - 1][2]
            elif gi:
                price = GOODS[gi - 1][1]
            else:
                price = ''
            amt = r['amt_in'] if num(r.get('amt_in')) else xr(N(r.get('qty')) * N(price), 2)
            if num(r.get('disc_in')):
                disc = r['disc_in']
            elif num(r.get('dprice')):
                disc = xr(N(r.get('qty')) * (N(price) - r['dprice']), 2)
            else:
                disc = 0
            ci_ = find(PARTY_N, r.get('cus'))
            ym = ymi(r['date'])
            e.update(price_u=price, amt=amt, disc=disc, due=amt - disc, ym=ym, cus_i=ci_, prod_i=pi, goods_i=gi, ckind=party_kind(ci_),
                     ok=1 if (ym >= self.open_ym and amt != 0) else 0)
            out.append(e)
        return out

    def _jh(self, rows):
        out = []
        for p, r in enumerate(rows, 1):
            e = dict(r)
            ti, pi, si = find(TANK_N, r.get('tank')), find(PROD_N, r.get('prod')), find(PARTY_N, r.get('sup'))
            fi = find(PARTY_N, r['frt_to']) if r.get('frt_to') else si
            wi = find(PARTY_N, r['wb_to']) if r.get('wb_to') else si
            kind = (1 if PRODS[pi - 1][1] == '汽油' else 2) if pi else ((1 if TANKS[ti - 1][1] == '汽油' else 2) if ti else 0)
            tons = r['t_out'] if num(r.get('t_out')) else N(r.get('t_wb'))
            oil = r['oil_in'] if num(r.get('oil_in')) else xr(tons * N(r.get('tprice')), 2)
            frt = r['frt_in'] if num(r.get('frt_in')) else xr(tons * N(r.get('fprice')), 2)
            total = oil + frt + N(r.get('wb')) + N(r.get('other'))
            lit = r['lit_in'] if num(r.get('lit_in')) else (r['v1'] - r['v0'] if num(r.get('v0')) and num(r.get('v1')) else 0)
            std = xr(tons * (self.S['l_gas'] if kind == 1 else self.S['l_die']), 2) if tons > 0 else None
            vat = r['vat_in'] if num(r.get('vat_in')) else (xr(oil * self.S['vat'] / (1 + self.S['vat']), 2) if r.get('inv') == '专票' else 0)
            ym = ymi(r['date'])
            ok = 1 if (ym >= self.open_ym and ti and lit > 0) else 0
            tm = r.get('time')
            slot = tm.hour * 60 + tm.minute if tm else 1
            e.update(tank_i=ti, prod_i=pi, sup_i=si, frt_i=fi, wb_i=wi, kind=kind, tons=tons, oil=oil, frt=frt, total=total, lit=lit, std=std,
                     vat=vat, ym=ym, ok=ok, key=(serial(r['date']) - 40000) * 10 ** 9 + slot * 10 ** 5 + 10 ** 4 + p if ok else None,
                     wb=N(r.get('wb')), other=N(r.get('other')))
            out.append(e)
        for e in out:
            no = e.get('no')
            if no:
                g_total = sum(x['total'] for x in out if x.get('no') == no)
                g_lit = sum(x['lit'] for x in out if x.get('no') == no)
            else:
                g_total, g_lit = e['total'], e['lit']
            e['share'] = g_total * e['lit'] / g_lit if g_lit > 0 else e['total']
        return out

    def _pd(self, rows):
        out = []
        for p, r in enumerate(rows, 1):
            e = dict(r)
            ti = find(TANK_N, r.get('tank'))
            ym = ymi(r['date'])
            ok = 1 if (ym >= self.open_ym and ti and num(r.get('qty'))) else 0
            tm = r.get('time')
            slot = tm.hour * 60 + tm.minute if tm else 1439
            e.update(tank_i=ti, ym=ym, ok=ok, key=(serial(r['date']) - 40000) * 10 ** 9 + slot * 10 ** 5 + 3 * 10 ** 4 + p if ok else None)
            out.append(e)
        return out

    def _spj(self, rows):
        out = []
        for p, r in enumerate(rows, 1):
            e = dict(r)
            ii, si = find(GOODS_N, r.get('item')), find(PARTY_N, r.get('sup'))
            t = r.get('type')
            if t in ('进货', '销售'):
                pr = r['price'] if num(r.get('price')) else (GOODS[ii - 1][1] if (t == '销售' and ii) else 0)
                amt = r['amt_in'] if num(r.get('amt_in')) else xr(N(r.get('qty')) * pr, 2)
            else:
                amt = None
            ym = ymi(r['date'])
            ok = 1 if (ym >= self.open_ym and ii and t in SPJ_TYPES and num(r.get('qty'))) else 0
            slot = 1 if t == '进货' else (1439 if t == '盘点' else 700)
            e.update(item_i=ii, sup_i=si, amt=amt, ym=ym, ok=ok, t=SPJ_TYPES.index(t) + 1 if ok else 0,
                     key=(serial(r['date']) - 40000) * 10 ** 9 + slot * 10 ** 5 + 4 * 10 ** 4 + p if ok else None)
            out.append(e)
        return out

    def _zj(self, rows):
        out = []
        for r in rows:
            e = dict(r)
            ai, cat = find(ACC_N, r.get('acct')), r.get('cat')
            ci_ = find(CAT_N, cat)
            info = cat_info(cat) if ci_ else None
            t = info['type'] if info else ''
            pi = find(PARTY_N, r.get('party'))
            peer = find(ACC_N, r.get('peer'))
            ym = ymi(r['date'])
            bym = ymi(r['belong']) if r.get('belong') else ym
            inc, outv = N(r.get('inc')), N(r.get('out'))
            ok = 1 if (ym >= self.open_ym and ai and (inc or outv)) else 0
            am = 0
            if ok and t in ('费用', '资产购置'):
                am = max(1, round(r['months'] if num(r.get('months')) else info['months']))
            s = max(self.open_seq, mseq_ym(bym)) if am else 0
            net = outv - inc
            mon = xr(net / am, 2) if am else 0
            pend = (net if (not ci_ or not t or (t in NEED_PARTY and not pi)) else 0) if ok else 0
            e.update(acct_i=ai, cat_i=ci_, party_i=pi, peer_i=peer, type=t, item=info['item'] if info else '', tax=info['tax'] if info else '',
                     cf=info['cf'] if info else '其他', ym=ym, bym=bym, bday=serial(r['belong']) if r.get('belong') else serial(r['date']),
                     ok=ok, am=am, s=s, e=s + am - 1 if am else 0, mon=mon, tail=net - am * mon if am else 0, pend=pend, inc=inc, out=outv,
                     fee=N(r.get('fee')), pkind=party_kind(pi))
            out.append(e)
        bal = {}
        for e in out:
            if e['ok']:
                a = e['acct_i']
                bal[a] = bal.get(a, 0) + e['inc'] - e['out']
                if e['type'] == '内部转款' and e['peer_i']:
                    bal[e['peer_i']] = bal.get(e['peer_i'], 0) + e['out'] - e['inc']
                e['bal'] = ACCS[a - 1][3] + bal[a]
            else:
                e['bal'] = None
        return out

    def _fy(self, rows):
        out = []
        for r in rows:
            e = dict(r)
            pi, ci_ = find(PARTY_N, r.get('party')), find(CAT_N, r.get('cat'))
            info = cat_info(r.get('cat')) if ci_ else None
            t = info['type'] if info else ''
            ym = ymi(r['date'])
            bym = ymi(r['belong']) if r.get('belong') else ym
            ok = 1 if (ym >= self.open_ym and t in FY_TYPES and N(r.get('amt'))) else 0
            am = max(1, round(r['months'] if num(r.get('months')) else info['months'])) if (ok and t in ('费用', '资产购置')) else 0
            s = max(self.open_seq, mseq_ym(bym)) if am else 0
            mon = xr(r['amt'] / am, 2) if am else 0
            e.update(party_i=pi, cat_i=ci_, type=t, item=info['item'] if info else '', ym=ym, bym=bym, ok=ok, am=am, s=s, e=s + am - 1 if am else 0,
                     mon=mon, tail=r['amt'] - am * mon if am else 0)
            out.append(e)
        return out

    def _tz(self, rows):
        out = []
        for r in rows:
            e = dict(r)
            pi = find(PARTY_N, r.get('party'))
            ti = TZ_TYPES.index(r['type']) + 1 if r.get('type') in TZ_TYPES else 0
            ym = ymi(r['date'])
            e.update(party_i=pi, t_i=ti, ym=ym, ok=1 if (ym >= self.open_ym and ti and N(r.get('amt')) and (ti <= 2 or pi)) else 0)
            out.append(e)
        return out

    def _sb(self, rows):
        out = []
        for r in rows:
            e = dict(r)
            e['ym'] = ymi(r['month'])
            out.append(e)
        return out


# ============================================================================= costing
def costing(E):
    """tank moving average (receipts sorted by key), cost of every 日报 row, dips; goods moving average"""
    t_q0 = {i + 1: t[3] for i, t in enumerate(TANKS)}
    t_p0 = {i + 1: (t[4] / t[3] if t[3] > 0 else 0) for i, t in enumerate(TANKS)}
    rbs = [r for r in E.rb if r['ok']]
    jhs = sorted([j for j in E.jh if j['ok']], key=lambda j: j['key'])
    pds = [p for p in E.pd if p['ok']]
    # dips first need receipts and sales only
    for p in pds:
        t, k = p['tank_i'], p['key']
        prev = [x for x in pds if x['tank_i'] == t and x['key'] < k]
        pk = max(x['key'] for x in prev) if prev else 0
        base = [x for x in prev if x['key'] == pk][0]['qty'] if prev else t_q0[t]
        rin = sum(j['lit'] for j in jhs if j['tank_i'] == t and pk < j['key'] < k)
        sout = sum(r['qty'] for r in rbs if r['tank_i'] == t and pk < r['key'] < k)
        p.update(pk=pk, base=base, rin=rin, sout=sout, book=base + rin - sout, adj=p['qty'] - (base + rin - sout))
    last_avg = {}
    for j in jhs:
        t, k = j['tank_i'], j['key']
        qb = (t_q0[t] + sum(x['lit'] for x in jhs if x['tank_i'] == t and x['key'] < k)
              - sum(r['qty'] for r in rbs if r['tank_i'] == t and r['key'] < k)
              + sum(p['adj'] for p in pds if p['tank_i'] == t and p['key'] < k))
        avgp = last_avg.get(t, t_p0[t])
        if qb + j['lit'] > 0.0001:
            avg = (qb * avgp + j['share']) / (qb + j['lit'])
        else:
            avg = j['share'] / j['lit'] if j['lit'] > 0 else avgp
        j.update(qb=qb, avgp=avgp, avg=avg)
        last_avg[t] = avg

    def avg_at(t, k):
        prev = [j for j in jhs if j['tank_i'] == t and j['key'] < k]
        return prev[-1]['avg'] if prev else t_p0[t]
    for r in E.rb:
        r['avg'] = avg_at(r['tank_i'], r['key']) if r['ok'] else 0
        r['cost'] = r['qty'] * r['avg'] if r['ok'] else 0
    for p in E.pd:
        if p['ok']:
            p['avg'] = avg_at(p['tank_i'], p['key'])
            p['adjval'] = p['adj'] * p['avg']
        else:
            p.update(adj=0, adjval=0, avg=0)
    E.jhs = jhs
    for j in E.jh:
        j.setdefault('qb', 0)
    # goods
    g_q0 = {i + 1: g[2][0] for i, g in enumerate(GOODS)}
    g_p0 = {i + 1: (g[2][1] / g[2][0] if g[2][0] > 0 else 0) for i, g in enumerate(GOODS)}
    state = {}
    for s in sorted([x for x in E.spj if x['ok']], key=lambda x: x['key']):
        it = s['item_i']
        qb, avgp = state.get(it, (g_q0[it], g_p0[it]))
        t, q = s['t'], N(s['qty'])
        dq = q if t == 1 else (q - qb if t == 5 else -q)
        qa = qb + dq
        if t == 1:
            avg = (qb * avgp + N(s['amt'])) / qa if qa > 0.0001 else (N(s['amt']) / q if q > 0 else avgp)
        else:
            avg = avgp
        s.update(qb=qb, avgp=avgp, dq=dq, qa=qa, avg=avg, cost=q * avgp if 2 <= t <= 4 else 0, adjval=dq * avgp if t == 5 else 0)
        state[it] = (qa, avg)
    for s in E.spj:
        if not s['ok']:
            s.update(dq=0, cost=0, adjval=0)


def _settle_counts(g):
    """fill the measured litres of the dips and the goods counts from a dry run of the model (book − a little loss)"""
    rnd = random.Random(82)
    E = Entry(g, False, SETTINGS)
    costing(E)
    # dips in key order, each one from the book at that time
    for idx, r in enumerate(g.pd):
        if r.get('_x') or r.get('qty') is not None:
            continue
        E = Entry(g, False, SETTINGS)
        costing(E)
        p = [x for x in E.pd if x.get('date') == r['date'] and x.get('tank') == r['tank'] and x.get('time') == r.get('time')][0]
        t, k = find(TANK_N, r['tank']), None
        tm = r.get('time')
        slot = tm.hour * 60 + tm.minute if tm else 1439
        key = (serial(r['date']) - 40000) * 10 ** 9 + slot * 10 ** 5 + 3 * 10 ** 4
        prev = [x for x in E.pd if x['ok'] and x['tank_i'] == t and x['key'] < key]
        pk = max(x['key'] for x in prev) if prev else 0
        base = [x for x in prev if x['key'] == pk][0]['qty'] if prev else TANKS[t - 1][3]
        rin = sum(j['lit'] for j in E.jh if j['ok'] and j['tank_i'] == t and pk < j['key'] < key)
        sout = sum(x['qty'] for x in E.rb if x['ok'] and x['tank_i'] == t and pk < x['key'] < key)
        book = base + rin - sout
        r['qty'] = xr(book - rnd.uniform(-15, 70), 1)
    E = Entry(g, False, SETTINGS)
    costing(E)
    for r in g.spj:
        if r['type'] == '盘点' and r.get('qty') is None:
            it = find(GOODS_N, r['item'])
            q = GOODS[it - 1][2][0]
            for s in sorted([x for x in E.spj if x['ok'] and x['item_i'] == it and x['date'] <= r['date'] and x['type'] != '盘点'],
                            key=lambda x: x['key']):
                q += N(s['qty']) if s['type'] == '进货' else -N(s['qty'])
            r['qty'] = q + (-1 if r['item'] == '尿素20L' else 1)


# ============================================================================= the model: months, balances
DTS_M = None
K_ = {k: i + 1 for i, k in enumerate(WL_KINDS)}
CUS, SUP = [K_['挂账客户']], [K_['供应商'], K_['运输']]
OTH = [0, K_['员工'], K_['个人'], K_['其他'], K_['借款'], K_['自用']]
O_CLS = [0, K_['挂账客户'], K_['供应商'], K_['运输'], K_['员工'], K_['个人'], K_['其他'], K_['自用']]


class Model:
    def __init__(self, y, m, taxmode='实缴', clean=False):
        self.y, self.m = y, m
        self.S = S = dict(SETTINGS, taxmode=taxmode)
        self.E = E = Entry(gen(), clean, S)
        costing(E)
        self.open_seq = E.open_seq
        self.cur_seq = y * 12 + m - 1
        self.cur_ym = y * 100 + m
        self.j_cur = self.cur_seq - self.open_seq
        self.j_y0 = y * 12 - self.open_seq
        self.p_y0 = max(y * 12 - 1, self.open_seq - 1)          # 年初点
        self.dts = []
        for name, it, amt, mo in DTS:
            mo = max(1, round(mo))
            mon = xr(amt / mo, 2)
            self.dts.append(dict(item=it, s=self.open_seq, e=self.open_seq + mo - 1, mon=mon, tail=amt - mo * mon, am=mo, type='期初'))
        self.months = [ym_of_seq(self.open_seq + j) for j in range(60)]
        self.mdv = []
        cp = S['credit0']
        for ym in self.months:
            d = self._md(ym, cp)
            cp = d['e_cr']
            self.mdv.append(d)
        cash = sum(a[3] for a in ACCS)
        for d in self.mdv:
            cash += d['cf_net']
            d['cash'] = cash

    def md(self, key, j):
        return self.mdv[j][key] if 0 <= j < 60 else 0.0

    def cum(self, key, j0, j1):
        return sum(self.mdv[j][key] for j in range(max(j0, 0), min(j1, 59) + 1))

    def _md(self, ym, cp):
        E, S = self.E, self.S
        seq = mseq_ym(ym)
        rb = [r for r in E.rb if r['ok'] and r['ym'] == ym]
        d = {'ym': ym}
        d['g_qty'] = sum(r['qty'] for r in rb if r['kind'] == 1)
        d['d_qty'] = sum(r['qty'] for r in rb if r['kind'] == 2)
        d['ret'] = sum(r['ret'] for r in rb)
        d['g_amt'] = sum(r['amt'] for r in rb if r['kind'] == 1)
        d['d_amt'] = sum(r['amt'] for r in rb if r['kind'] == 2)
        d['disc_rb'] = sum(r['disc'] for r in rb)
        ga = [g for g in E.ga if g['ok'] and g['ym'] == ym]
        d['disc_ga'] = sum(g['disc'] for g in ga)
        sp = [s for s in E.spj if s['ok'] and s['ym'] == ym]
        d['sp_amt'] = sum(N(s['amt']) for s in sp if s['t'] == 2)
        d['rev'] = d['g_amt'] + d['d_amt'] + d['sp_amt'] - d['disc_rb'] - d['disc_ga']
        d['g_cost'] = sum(r['cost'] for r in rb if r['kind'] == 1)
        d['d_cost'] = sum(r['cost'] for r in rb if r['kind'] == 2)
        d['loss'] = -sum(p['adjval'] for p in E.pd if p['ok'] and p['ym'] == ym)
        d['sp_cost'] = sum(s['cost'] for s in sp if s['t'] == 2)
        d['sp_loss'] = sum(s['cost'] for s in sp if s['t'] == 4) - sum(s['adjval'] for s in sp if s['t'] == 5)
        d['gift'] = sum(s['cost'] for s in sp if s['t'] == 3)
        d['cogs'] = d['g_cost'] + d['d_cost'] + d['loss'] + d['sp_cost'] + d['sp_loss']
        d['gp'] = d['rev'] - d['cogs']
        zj = [z for z in E.zj if z['ok']]
        a = {k: sum(z['out'] - z['inc'] for z in zj if z['type'] == '税费' and z['tax'] == k and z['bym'] == ym) for k in TAX_KINDS}
        for i, k in enumerate(TAX_KINDS):
            d[f'a{i}'] = a[k]
        sb = [s for s in E.sb if s['ym'] == ym]
        filled = lambda k: any(num(s.get(k)) for s in sb)
        val = lambda k: sum(N(s.get(k)) for s in sb)
        vat = S['vat']
        d['e_taxable'] = val('sales') if filled('sales') else (xr(d['rev'] / (1 + vat), 2) if S['unrep'] != '否' else 0)
        d['e_out'] = val('out_tax') if filled('out_tax') else xr(d['e_taxable'] * vat, 2)
        d['e_in'] = val('in_tax') if filled('in_tax') else sum(j['vat'] for j in E.jh if j['ok'] and j['ym'] == ym)
        d['e_xfer'] = val('xfer')
        d['e_cp'] = cp
        d['e_vat'] = val('vat') if filled('vat') else max(0.0, d['e_out'] - d['e_in'] + d['e_xfer'] - cp)
        d['e_cr'] = max(0.0, cp + d['e_in'] - d['e_xfer'] - d['e_out'] + d['e_vat'])
        rate = S['city'] + S['edu'] + S['edu2'] + S['sur']
        d['e_sur'] = val('sur') if filled('sur') else xr(d['e_vat'] * rate, 2)
        est = S['taxmode'] == '估算'
        d['t_vat'] = d['e_vat'] if est else a['增值税']
        d['t_sur'] = d['e_sur'] if est else a['附加税费']
        d['t_stamp'], d['t_prop'], d['t_union'] = a['印花税'], a['房产税土地使用税'], a['工会经费']
        d['t_other'] = a['其他税费'] + a['个人所得税']
        d['t_tot'] = d['t_vat'] + d['t_sur'] + d['t_stamp'] + d['t_prop'] + d['t_union'] + d['t_other']
        d['t_cit'] = a['企业所得税']
        wage = 0.0
        for name, post, w, st, en, owe in STAFF:
            s0 = st.year * 12 + st.month - 1 if st else self.open_seq
            e0 = en.year * 12 + en.month - 1 if en else 99999
            if s0 <= seq <= e0:
                wage += w
        d['wage_acc'] = wage

        def amort(rows, it=None, typ=None):
            tot = 0.0
            for z in rows:
                if not z.get('am'):
                    continue
                if it is not None and z['item'] != it:
                    continue
                if typ is not None and z['type'] != typ:
                    continue
                if z['s'] <= seq <= z['e']:
                    tot += z['mon']
                if z['e'] == seq:
                    tot += z['tail']
            return tot
        items = {}
        for it in PL_ITEMS:
            inc = sum(z['inc'] - z['out'] for z in zj if z['type'] == '其他收入' and z['item'] == it and z['ym'] == ym)
            items[it] = amort(E.zj, it) + amort(E.fy, it) + amort(self.dts, it) - inc
        for i, it in enumerate(PL_ITEMS):
            d[f'i{i}'] = items[it]
        ga_self = sum(g['due'] for g in ga if g['ckind'] == K_['自用'])
        d['ga_self'] = ga_self
        fee = sum(z['fee'] for z in zj if z['type'] == '营业款' and z['ym'] == ym)
        d['fee'] = fee
        for i, it in enumerate(EXP_ITEMS):
            v = items[it] + (wage if it == '人工工资' else 0) + (d['gift'] if it == '赠品促销' else 0) + (ga_self if it == '本站自用油' else 0)
            d[f'x{i}'] = v
        d['fin'] = items['手续费'] + fee + items['利息收入']
        d['exp_tot'] = sum(d[f'x{i}'] for i in range(len(EXP_ITEMS))) + d['fin']
        d['op'] = d['gp'] - d['t_tot'] - d['exp_tot']
        d['oth_inc'] = -items['其他收入']
        tz = [t for t in E.tz if t['ok'] and t['ym'] == ym]
        tzs = lambda ti: sum(t['amt'] for t in tz if t['t_i'] == ti)
        d['dk'], d['ck'], d['hx'], d['yf'], d['ohx'], d['oyf'] = (tzs(i) for i in range(1, 7))
        d['op_inc'] = -items['营业外收入'] + d['ck'] + d['yf'] + d['oyf']
        d['op_exp'] = items['营业外支出'] + d['dk'] + d['hx'] + d['ohx']
        d['profit'] = d['op'] + d['oth_inc'] + d['op_inc'] - d['op_exp']
        d['net'] = d['profit'] - d['t_cit']
        d['am_all'] = amort(E.zj) + amort(E.fy) + amort(self.dts)
        d['am_ast'] = amort(E.zj, typ='资产购置') + amort(E.fy, typ='资产购置')
        d['am_exp'] = d['am_all'] - d['am_ast']
        zt = lambda t: sum(z['out'] - z['inc'] for z in zj if z['type'] == t and z['ym'] == ym)
        ft = lambda t: sum(f['amt'] for f in E.fy if f['ok'] and f['type'] == t and f['ym'] == ym)
        d['exp_paid'] = zt('费用') + ft('费用')
        d['ast_paid'] = zt('资产购置') + ft('资产购置')
        d['new_paid'] = zt('新站项目') + ft('新站项目')
        d['wage_paid'] = zt('发工资')
        d['tax_paid'] = zt('税费')
        zc = lambda g, f: sum(z[f] for z in zj if z['cf'] == g and z['ym'] == ym)
        d['cf_sale'] = zc('销售', 'inc') - zc('销售', 'out')
        d['cf_oin'] = zc('其他', 'inc')
        d['cf_buy'] = zc('采购', 'out') - zc('采购', 'inc')
        d['cf_staff'] = zc('职工', 'out') - zc('职工', 'inc')
        d['cf_tax'] = zc('税费', 'out') - zc('税费', 'inc')
        d['cf_oout'] = zc('其他', 'out')
        d['cf_new'] = zc('新站', 'out') - zc('新站', 'inc')
        d['cf_ast'] = zc('资产', 'out') - zc('资产', 'inc')
        d['cf_iin'], d['cf_iout'] = zc('投资人', 'inc'), zc('投资人', 'out')
        d['cf_lin'], d['cf_lout'] = zc('借款', 'inc'), zc('借款', 'out')
        d['cf_x'] = sum(z['inc'] - z['out'] for z in zj if z['type'] == '内部转款' and not z['peer_i'] and z['ym'] == ym)
        d['cf_net'] = (d['cf_sale'] + d['cf_oin'] - d['cf_buy'] - d['cf_staff'] - d['cf_tax'] - d['cf_oout'] - d['cf_new'] - d['cf_ast']
                       + d['cf_iin'] - d['cf_iout'] + d['cf_lin'] - d['cf_lout'] + d['cf_x'])
        d['ga_amt'] = sum(g['amt'] for g in ga)
        d['ga_due'] = sum(g['due'] for g in ga)
        d['yyk'] = sum(z['inc'] - z['out'] for z in zj if z['type'] == '营业款' and z['ym'] == ym) + fee
        d['dzh'] = d['g_amt'] + d['d_amt'] - d['disc_rb'] + d['sp_amt'] - d['ga_amt'] - d['yyk'] - d['dk'] + d['ck']
        jh = [j for j in E.jh if j['ok'] and j['ym'] == ym]
        d['pend'] = (sum(z['pend'] for z in E.zj if z['ym'] == ym) + sum(g['due'] for g in ga if not g['cus_i'])
                     - sum(j['oil'] + j['other'] for j in jh if not j['sup_i']) - sum(j['frt'] for j in jh if not j['frt_i'])
                     - sum(j['wb'] for j in jh if not j['wb_i'])
                     - sum(N(s['amt']) for s in sp if s['t'] == 1 and not s['sup_i'])
                     - sum(f['amt'] for f in E.fy if f['ok'] and f['ym'] == ym and not f['party_i']) - d['cf_x'])
        d['jh_in'] = sum(j['share'] for j in jh)
        d['jh_vat'] = sum(j['vat'] for j in jh)
        d['sp_in'] = sum(N(s['amt']) for s in sp if s['t'] == 1)
        d['oil_v'] = d['jh_in'] - d['g_cost'] - d['d_cost'] - d['loss']
        d['sp_v'] = d['sp_in'] - d['sp_cost'] - d['sp_loss'] - d['gift']
        return d

    # ---- 往来
    def party(self, p, T):
        E = self.E
        name, kind = PARTIES[p - 1]
        ar0, ap0, oar0, oap0 = OPEN_PARTY.get(name, (0, 0, 0, 0))
        h = ar0 - ap0
        h += sum(g['due'] for g in E.ga if g['ok'] and g['cus_i'] == p and g['date'] <= T and g['ckind'] != K_['自用'])
        h -= sum(z['inc'] - z['out'] for z in E.zj if z['ok'] and z['party_i'] == p and z['type'] == '收款' and z['date'] <= T)
        h += sum(z['out'] - z['inc'] for z in E.zj if z['ok'] and z['party_i'] == p and z['type'] == '付款' and z['date'] <= T)
        for j in E.jh:
            if j['ok'] and j['date'] <= T:
                h -= (j['oil'] + j['other']) * (j['sup_i'] == p) + j['frt'] * (j['frt_i'] == p) + j['wb'] * (j['wb_i'] == p)
        h -= sum(N(s['amt']) for s in E.spj if s['ok'] and s['t'] == 1 and s['sup_i'] == p and s['date'] <= T)
        h -= sum(f['amt'] for f in E.fy if f['ok'] and f['party_i'] == p and f['date'] <= T)
        tzs = lambda ti: sum(t['amt'] for t in E.tz if t['ok'] and t['party_i'] == p and t['t_i'] == ti and t['date'] <= T)
        h += -tzs(3) + tzs(4)
        o = oar0 - oap0 + sum(z['out'] - z['inc'] for z in E.zj if z['ok'] and z['party_i'] == p and z['type'] == '往来' and z['date'] <= T)
        o += -tzs(5) + tzs(6)
        return h, o

    def parties_at(self, T):
        return [(p, PARTIES[p - 1][0], K_[PARTIES[p - 1][1]], *self.party(p, T)) for p in range(1, len(PARTIES) + 1)]

    def open_re(self):
        S = self.S
        pa = sum(a - b + c - d for a, b, c, d in (OPEN_PARTY.get(n, (0, 0, 0, 0)) for n, _ in PARTIES))
        return (sum(a[3] for a in ACCS) + S['pre_cash'] + sum(t[4] for t in TANKS) + sum(g[2][1] for g in GOODS) + sum(x[2] for x in DTS)
                + pa - sum(s[5] for s in STAFF) - S['tax_open'] - S['capital'])

    def bs(self, J, T):
        c = lambda k: self.cum(k, 0, J)
        P = self.parties_at(T)
        pos = lambda which, cls: sum(max(x[3 if which == 'h' else 4], 0) for x in P if x[2] in cls)
        neg = lambda which, cls: sum(max(-x[3 if which == 'h' else 4], 0) for x in P if x[2] in cls)
        dzh = self.S['pre_cash'] + c('dzh')
        pend = c('pend')
        dt_ = sum(x[2] for x in DTS) + c('exp_paid') - c('am_exp')
        b = {
            '货币资金': sum(a[3] for a in ACCS) + c('cf_net'),
            '营业款在途（待核对营业款）': max(0, dzh),
            '应收账款（挂账客户欠的）': pos('h', CUS),
            '预付账款（预付油款、货款）': pos('h', SUP),
            '其他应收款（员工、个人等欠的）': pos('h', OTH) + pos('o', O_CLS + [K_['借款']]),
            '待查款项（钱出去了、单位或类别没选对）': max(0, pend),
            '存货：油品（各罐）': sum(t[4] for t in TANKS) + c('oil_v'),
            '存货：非油品': sum(g[2][1] for g in GOODS) + c('sp_v'),
            '待摊费用（已付、还没摊完）': max(0, dt_),
            '固定资产（设备，减折旧）': c('ast_paid') - c('am_ast'),
            '新站项目投入（不算本站成本）': c('new_paid'),
            '应付账款（欠油厂、运输、供应商的）': neg('h', SUP),
            '预收账款（客户预付的油款）': neg('h', CUS),
            '应付职工薪酬（欠的工资）': sum(s[5] for s in STAFF) + c('wage_acc') - c('wage_paid'),
            '应交税费': self.S['tax_open'] + c('t_tot') + c('t_cit') - c('tax_paid'),
            '其他应付款（员工垫付、个人等）': neg('h', OTH) + neg('o', O_CLS),
            '营业款多收（待核对）': max(0, -dzh),
            '待查款项（钱进来了、单位或类别没选对）': max(0, -pend),
            '预提费用（费用记了、钱还没付）': max(0, -dt_),
            '短期借款': neg('o', [K_['借款']]),
            '实收资本': self.S['capital'],
            '投资人往来（投入为正；法人自用油、取用为负）': -sum(x[3] + x[4] for x in P if x[2] == K_['投资人']),
            '未分配利润': self.open_re() + c('net'),
        }
        A = ['货币资金', '营业款在途（待核对营业款）', '应收账款（挂账客户欠的）', '预付账款（预付油款、货款）', '其他应收款（员工、个人等欠的）',
             '待查款项（钱出去了、单位或类别没选对）', '存货：油品（各罐）', '存货：非油品', '待摊费用（已付、还没摊完）']
        A2 = ['固定资产（设备，减折旧）', '新站项目投入（不算本站成本）']
        L = ['应付账款（欠油厂、运输、供应商的）', '预收账款（客户预付的油款）', '应付职工薪酬（欠的工资）', '应交税费', '其他应付款（员工垫付、个人等）',
             '营业款多收（待核对）', '待查款项（钱进来了、单位或类别没选对）', '预提费用（费用记了、钱还没付）', '短期借款']
        Q = ['实收资本', '投资人往来（投入为正；法人自用油、取用为负）', '未分配利润']
        b['流动资产合计'] = sum(b[k] for k in A)
        b['非流动资产合计'] = sum(b[k] for k in A2)
        b['资产总计'] = b['流动资产合计'] + b['非流动资产合计']
        b['负债合计'] = sum(b[k] for k in L)
        b['所有者权益合计'] = sum(b[k] for k in Q)
        b['负债和所有者权益总计'] = b['负债合计'] + b['所有者权益合计']
        b['核对'] = xr(b['资产总计'] - b['负债和所有者权益总计'], 2)
        return b

    def month_end(self):
        y, m = self.y, self.m
        return (D(y, m + 1, 1) - dt.timedelta(days=1)) if m < 12 else D(y, 12, 31)

    def y0_end(self):
        s = self.p_y0
        if s < self.open_seq:
            return OPEN - dt.timedelta(days=1)
        y, m = s // 12, s % 12 + 1
        return (D(y, m + 1, 1) - dt.timedelta(days=1)) if m < 12 else D(y, 12, 31)


# ============================================================================= write the books
def put_row(ws, cmap, r, rec, keys):
    for k in keys:
        v = rec.get(k)
        if v is not None:
            ws[f'{cmap[k]}{r}'] = v


def fill_entry(wb, clean=False, taxmode='实缴'):
    g = gen()
    jc = wb[JC]
    S = dict(SETTINGS, taxmode=taxmode)
    for k, rr in SET.items():
        jc[f'B{rr}'] = S[k]
    for i in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'owner', 'open', 'no', 'note'):
            jc[f'{ACCc[k]}{i}'] = None
    for i, (n, t, o, v) in enumerate(ACCS):
        put_row(jc, ACCc, ACC0 + i, dict(name=n, type=t, owner=o, open=v), ('name', 'type', 'owner', 'open'))
    for i in range(EMP0, EMP1 + 1):
        for k in ('name', 'post', 'wage', 'start', 'end', 'owe', 'note'):
            jc[f'{EMPc[k]}{i}'] = None
    for i, (n, p, w, st, en, owe) in enumerate(STAFF):
        put_row(jc, EMPc, EMP0 + i, dict(name=n, post=p, wage=w, start=st, end=en, owe=owe or None), ('name', 'post', 'wage', 'start', 'end', 'owe'))
    for i, (n, it, amt, mo) in enumerate(DTS):
        r = DT0 + i
        jc[f'A{r}'], jc[f'B{r}'], jc[f'C{r}'], jc[f'D{r}'] = n, it, amt, mo
    yg = wb[YG]
    for i in range(TK0, TK1 + 1):
        for k in ('name', 'kind', 'cap', 'q0', 'v0', 'safe', 'note'):
            yg[f'{TKc[k]}{i}'] = None
    for i, (n, k, cap, q0, v0, safe) in enumerate(TANKS):
        put_row(yg, TKc, TK0 + i, dict(name=n, kind=k, cap=cap, q0=q0, v0=v0, safe=safe), ('name', 'kind', 'cap', 'q0', 'v0', 'safe'))
    for i in range(NZ0, NZ1 + 1):
        for k in ('name', 'machine', 'tank', 'prod', 'read0', 'note'):
            yg[f'{NZc[k]}{i}'] = None
    for i, (n, mach, tank, prod, r0) in enumerate(NOZ):
        put_row(yg, NZc, NZ0 + i, dict(name=n, machine=mach, tank=tank, prod=prod, read0=r0), ('name', 'machine', 'tank', 'prod', 'read0'))
    sp = wb[SPZ]
    for i, (n, price, (q0, v0), safe) in enumerate(GOODS):
        r = R0 + i
        assert sp[f'A{r}'].value == n
        sp[f'F{r}'] = q0 or None
        sp[f'G{r}'] = v0 or None
    wl = wb[WL]
    for i in range(R0, WL1 + 1):
        for k in ('name', 'kind', 'ar0', 'ap0', 'oar0', 'oap0', 'note'):
            wl[f'{WLc[k]}{i}'] = None
    for i, (n, k) in enumerate(PARTIES):
        a, b, c, d = OPEN_PARTY.get(n, (None,) * 4)
        put_row(wl, WLc, R0 + i, dict(name=n, kind=k, ar0=a or None, ap0=b or None, oar0=c or None, oap0=d or None),
                ('name', 'kind', 'ar0', 'ap0', 'oar0', 'oap0'))
    for sheet, cmap, rows, keys in ((RB, RBc, g.rb, RB_INPUT), (GA, GAc, g.ga, GA_INPUT), (JH, JHc, g.jh, JH_INPUT), (PD, PDc, g.pd, PD_INPUT),
                                    (SPJ, SPJc, g.spj, SPJ_INPUT), (ZJ, ZJc, g.zj, ZJ_INPUT), (FY, FYc, g.fy, FY_INPUT),
                                    (TZ, TZc, g.tz, TZ_INPUT), (SB, SBc, g.sb, SB_INPUT)):
        ws = wb[sheet]
        for i, rec in enumerate(keep(rows, clean)):
            put_row(ws, cmap, R0 + i, rec, keys)


VIEW = dict(y=2026, m=3, tax='实缴', cus='米老板')


def fill_report(wb):
    wb['首页']['B4'] = VIEW['y']
    wb['首页']['D4'] = VIEW['m']
    wb['挂账对账']['B3'] = VIEW['cus']


# ============================================================================= checks
def checker(res):
    def norm(x):
        if isinstance(x, (list, tuple)):
            return type(x)(norm(y) for y in x)
        if isinstance(x, dt.datetime):
            return x.date()
        return '' if x is None else x

    def close(got, want, tol):
        if isinstance(want, (int, float)) and not isinstance(want, bool):
            return isinstance(got, (int, float)) and not isinstance(got, bool) and abs(got - want) <= tol
        if isinstance(want, (list, tuple)):
            return isinstance(got, (list, tuple)) and len(got) == len(want) and all(close(g, w, tol) for g, w in zip(got, want))
        return got == want

    def chk(label, got, want, tol=0.011):
        got, want = norm(got), norm(want)
        ok = close(got, want, tol)
        res.append(ok)
        if not ok or VERBOSE:
            print(('ok  ' if ok else 'FAIL'), label, got, '' if ok else f'(want {want})')
    return chk


def V(ws, r, c):
    return ws.cell(r, c if isinstance(c, int) else ci(c)).value


def sumspec(M, spec, j0, j1):
    if isinstance(spec, str):
        return M.cum(spec, j0, j1)
    return sum(s * M.cum(k, j0, j1) for s, k in spec)


def spec_val(M, spec, kind, j0, j1):
    from report80a import _ratio_parts
    if kind in ('%', 'm'):
        a, b = _ratio_parts(*spec)
        den = sumspec(M, b, j0, j1)
        return sumspec(M, a, j0, j1) / den if den else 0
    return sumspec(M, spec, j0, j1)


def months_of(M, fn, blank_before_open=True):
    out = []
    for m in range(1, 13):
        j = M.j_y0 + m - 1
        out.append('' if (m > M.m or (blank_before_open and j < 0)) else fn(j))
    return out


def check_lr(wb, M, chk, tag):
    from report80a import PL
    from rbase80 import ROWS
    ws = wb['利润表']
    for label, spec, kind in PL:
        if kind == 's':
            continue
        r = ROWS['lr'][label]
        got = [V(ws, r, 1 + m) for m in range(1, 14)]
        want = months_of(M, lambda j: spec_val(M, spec, kind, j, j)) + [spec_val(M, spec, kind, M.j_y0, M.j_cur)]
        chk(f'{tag} 利润表 {label.strip()}', got, want, 0.011 if kind not in ('%', 'm') else 1e-6)
    chk(f'{tag} 利润表 核对', V(ws, ROWS['lr_chk'], 'N'), 0)


def check_xl(wb, M, chk, tag):
    from report80a import CF
    from rbase80 import ROWS
    ws = wb['现金流量表']
    open_cash = sum(a[3] for a in ACCS)
    for label, spec, kind in CF:
        if kind == 's':
            continue
        r = ROWS['xl'][label]
        got = [V(ws, r, 1 + m) for m in range(1, 14)]
        if spec == 'begin':
            want = months_of(M, lambda j: open_cash if j == 0 else M.md('cash', j - 1))
            want.append(open_cash if M.j_y0 <= 0 else M.md('cash', M.j_y0 - 1))
        elif spec == 'cash':
            want = months_of(M, lambda j: M.md('cash', j)) + [M.md('cash', M.j_cur)]
        else:
            want = months_of(M, lambda j: sumspec(M, spec, j, j)) + [sumspec(M, spec, M.j_y0, M.j_cur)]
        chk(f'{tag} 现金流量表 {label.strip()}', got, want)
    chk(f'{tag} 现金流量表 核对', V(ws, ROWS['xl_chk'], 'N'), 0)


def check_bs(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['资产负债表']
    b1 = M.bs(M.j_cur, M.month_end())
    b0 = M.bs(M.p_y0 - M.open_seq, M.y0_end())
    for label, r in ROWS['bs'].items():
        if label == '本年净利润':
            chk(f'{tag} 资产负债表 本年净利润', V(ws, r, 'B'), M.cum('net', M.j_y0, M.j_cur))
            continue
        chk(f'{tag} 资产负债表 {label}', [V(ws, r, 'B'), V(ws, r, 'C')], [b1[label], b0[label]])
    return b1


def rd_ok(M):
    return [r for r in M.E.rb if r['ok']]


def check_ys(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['营收表']
    E, ym = M.E, M.cur_ym
    rb = [r for r in rd_ok(M) if r['ym'] == ym]
    ga = [g for g in E.ga if g['ok'] and g['ym'] == ym]
    sp = [s for s in E.spj if s['ok'] and s['ym'] == ym]
    r0, xt = ROWS['ys_prod']
    tot = [0.0] * 7
    for p in range(1, 13):
        r = r0 + p - 1
        if p > len(PRODS):
            chk(f'{tag} 营收表 油品 {p}（空）', [V(ws, r, c) for c in 'ABCDE'], [''] * 5)
            continue
        name, kind, _ = PRODS[p - 1]
        rows = [x for x in rb if x['prod_i'] == p]
        qty, ret, amt = sum(x['qty'] for x in rows), sum(x['ret'] for x in rows), sum(x['amt'] for x in rows)
        disc = sum(x['disc'] for x in rows) + sum(g['disc'] for g in ga if g['prod_i'] == p)
        cost = sum(x['cost'] for x in rows)
        net = amt - disc
        want = [name, kind, qty, ret, amt, disc, net, net / qty if qty else 0, cost, net - cost, (net - cost) / net if net else 0,
                (net - cost) / qty if qty else 0]
        chk(f'{tag} 营收表 {name}', [V(ws, r, c) for c in 'ABCDEFGHIJKL'], want, 1e-4 if False else 0.011)
        for i, v in enumerate([qty, ret, amt, disc, net, cost, net - cost]):
            tot[i] += v
    r = r0 + 12
    qty = sum(s['qty'] for s in sp if s['t'] == 2)
    amt = sum(N(s['amt']) for s in sp if s['t'] == 2)
    disc = sum(g['disc'] for g in ga if g['goods_i'])
    cost = sum(s['cost'] for s in sp if s['t'] == 2)
    chk(f'{tag} 营收表 非油品', [V(ws, r, c) for c in 'CEFGIJK'], [qty, amt, disc, amt - disc, cost, amt - disc - cost,
                                                                 (amt - disc - cost) / (amt - disc) if amt - disc else 0])
    for i, v in enumerate([qty, 0, amt, disc, amt - disc, cost, amt - disc - cost]):
        tot[i] += v
    chk(f'{tag} 营收表 合计', [V(ws, xt, c) for c in 'CDEFGIJK'], tot + [tot[6] / tot[4] if tot[4] else 0])
    # 收款
    ia = ROWS['ys_cash']
    d1, d2 = D(M.y, M.m, 1), M.month_end()
    zj = [z for z in E.zj if z['ok'] and z['type'] == '营业款' and serial(d1) <= z['bday'] <= serial(d2)]
    cats = [c[0] for c in CATS if c[1] == '营业款'][:4]
    a = sum(x['amt'] for x in rb)
    b = sum(N(s['amt']) for s in sp if s['t'] == 2)
    c = sum(x['disc'] for x in rb)
    d = sum(g['amt'] for g in ga)
    due = a + b - c - d
    allr = sum(z['inc'] - z['out'] + z['fee'] for z in zj)
    ch = [sum(z['inc'] - z['out'] + z['fee'] for z in zj if z['cat'] == cc) for cc in cats]
    tzv = sum(t['amt'] for t in E.tz if t['ok'] and t['ym'] == ym and t['t_i'] == 1) - sum(t['amt'] for t in E.tz if t['ok'] and t['ym'] == ym and t['t_i'] == 2)
    got = [V(ws, ia[k], 'C') for k in ('油品销售金额（牌价）', '非油品销售', '减：当场优惠', '减：挂账（原价金额）', '应收现款')]
    got += [V(ws, ia['应收现款'] + 1 + k, 'C') for k in range(4)]
    got += [V(ws, ia[k], 'C') for k in ('其他营业款类别', '收到的营业款合计', '　其中：手续费', '本月差额（应收现款－收到）', '营业款长短款登记（短款－长款）')]
    want = [a, b, c, d, due] + ch + [allr - sum(ch), allr, sum(z['fee'] for z in zj), due - allr, tzv]
    chk(f'{tag} 营收表 收款', got, want)
    # 每天
    d0, xt = ROWS['ys_day']
    run = 0.0
    totals = [0.0] * 14
    for dd in range(1, 32):
        r = d0 + dd - 1
        try:
            day = D(M.y, M.m, dd)
        except ValueError:
            chk(f'{tag} 营收表 {dd} 日（没有）', [V(ws, r, c) for c in 'ABP'], ['', '', ''])
            continue
        s_ = serial(day)
        rr = [x for x in rb if serial(x['date']) == s_]
        row_ = [sum(x['qty'] for x in rr if x['kind'] == 1), sum(x['amt'] for x in rr if x['kind'] == 1),
                sum(x['qty'] for x in rr if x['kind'] == 2), sum(x['amt'] for x in rr if x['kind'] == 2),
                sum(x['ret_amt'] for x in rr), sum(x['disc'] for x in rr),
                sum(N(s['amt']) for s in sp if s['t'] == 2 and s['date'] == day), sum(g['amt'] for g in ga if g['date'] == day)]
        due_d = row_[1] + row_[3] - row_[5] + row_[6] - row_[7]
        zd = [z for z in E.zj if z['ok'] and z['type'] == '营业款' and z['bday'] == s_]
        chd = [sum(z['inc'] - z['out'] + z['fee'] for z in zd if z['cat'] == cc) for cc in cats[:3]]
        alld = sum(z['inc'] - z['out'] + z['fee'] for z in zd)
        other = alld - sum(chd)
        diff = due_d - sum(chd) - other
        run += diff
        vals = row_ + [due_d] + chd + [other, diff]
        chk(f'{tag} 营收表 {dd} 日', [V(ws, r, c) for c in 'BCDEFGHIJKLMNOP'], vals + [run])
        for i, v in enumerate(vals):
            totals[i] += v
    chk(f'{tag} 营收表 每天合计', [V(ws, xt, c) for c in 'BCDEFGHIJKLMNO'], totals)


def tank_q(M, t, pred_ym=None, pred_date=None):
    E = M.E
    f = (lambda x: pred_ym(x['ym'])) if pred_ym else (lambda x: pred_date(x['date']))
    return (TANKS[t - 1][3] + sum(j['lit'] for j in E.jh if j['ok'] and j['tank_i'] == t and f(j))
            - sum(r['qty'] for r in E.rb if r['ok'] and r['tank_i'] == t and f(r)) + sum(p['adj'] for p in E.pd if p['ok'] and p['tank_i'] == t and f(p)))


def tank_v(M, t, pred_ym):
    E = M.E
    return (TANKS[t - 1][4] + sum(j['share'] for j in E.jh if j['ok'] and j['tank_i'] == t and pred_ym(j['ym']))
            - sum(r['cost'] for r in E.rb if r['ok'] and r['tank_i'] == t and pred_ym(r['ym']))
            + sum(p['adjval'] for p in E.pd if p['ok'] and p['tank_i'] == t and pred_ym(p['ym'])))


def check_ygb(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['油罐进销存']
    E = M.E
    a0, a1, b0, b1 = ROWS['ygb']
    for r0, xt, lo, label in ((a0, a1, M.cur_ym, '本月'), (b0, b1, max(M.y * 100 + 1, ymi(OPEN)), '本年')):
        hi = M.cur_ym
        tot = [0.0] * 10
        for t in range(1, 9):
            r = r0 + t - 1
            if t > len(TANKS):
                chk(f'{tag} 油罐进销存 {label} 罐{t}（空）', [V(ws, r, c) for c in 'ABC'], ['', '', ''])
                continue
            inr = lambda y_: lo <= y_ <= hi
            q0 = tank_q(M, t, lambda y_: y_ < lo)
            v0 = tank_v(M, t, lambda y_: y_ < lo)
            lit = sum(j['lit'] for j in E.jh if j['ok'] and j['tank_i'] == t and inr(j['ym']))
            sh = sum(j['share'] for j in E.jh if j['ok'] and j['tank_i'] == t and inr(j['ym']))
            sq = sum(x['qty'] for x in E.rb if x['ok'] and x['tank_i'] == t and inr(x['ym']))
            sc = sum(x['cost'] for x in E.rb if x['ok'] and x['tank_i'] == t and inr(x['ym']))
            aq = sum(p['adj'] for p in E.pd if p['ok'] and p['tank_i'] == t and inr(p['ym']))
            av = sum(p['adjval'] for p in E.pd if p['ok'] and p['tank_i'] == t and inr(p['ym']))
            q1, v1 = q0 + lit - sq + aq, v0 + sh - sc + av
            safe = TANKS[t - 1][5]
            tip = '账面是负数（进油或开账升数漏记）' if q1 < 0 else ('低于安全库存' if safe > 0 and q1 < safe else '')
            vals = [q0, v0, lit, sh, sq, sc, aq, av, q1, v1]
            chk(f'{tag} 油罐进销存 {label} {TANKS[t - 1][0]}', [V(ws, r, c) for c in 'ABCDEFGHIJKLMNO'],
                [TANKS[t - 1][0], TANKS[t - 1][1]] + vals + [v1 / q1 if q1 else 0, safe, tip])
            tot = [a + b for a, b in zip(tot, vals)]
        chk(f'{tag} 油罐进销存 {label} 合计', [V(ws, xt, c) for c in 'CDEFGHIJKL'], tot)
    d0 = ROWS['ygb_day']
    for dd in range(1, 32):
        r = d0 + dd - 1
        try:
            day = D(M.y, M.m, dd)
        except ValueError:
            continue
        got, want = [], []
        for t in range(1, 5):
            c0 = 2 + (t - 1) * 3
            got += [V(ws, r, c0), V(ws, r, c0 + 1), V(ws, r, c0 + 2)]
            if t > len(TANKS):
                want += ['', '', '']
                continue
            want += [sum(j['lit'] for j in E.jh if j['ok'] and j['tank_i'] == t and j['date'] == day),
                     sum(x['qty'] for x in E.rb if x['ok'] and x['tank_i'] == t and x['date'] == day),
                     tank_q(M, t, pred_date=lambda d_: d_ <= day)]
        chk(f'{tag} 油罐进销存 每天 {dd}', got, want)
    p0 = ROWS['ygb_pd']
    pds = [p for p in E.pd if p['ok'] and p['ym'] // 100 == M.y]
    for k in range(60):
        r = p0 + k
        if k >= len(pds):
            if k < len(pds) + 2:
                chk(f'{tag} 油罐进销存 量油 {k + 1}（空）', [V(ws, r, c) for c in 'AB'], ['', ''])
            continue
        p = pds[k]
        chk(f'{tag} 油罐进销存 量油 {p["date"]} {p["tank"]}', [V(ws, r, c) for c in 'ABCDEFGHIJK'],
            [p['date'], p['tank'], p['base'], p['rin'], p['sout'], p['book'], p['qty'], p['adj'], p['adj'] / p['sout'] if p['sout'] else 0,
             p['avg'], p['adjval']], 0.011)


def check_jyc(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['进油成本']
    E = M.E
    rows = [j for j in E.jh if j['ok'] and j['ym'] // 100 == M.y]
    r0, xt = ROWS['jyc']
    tot = [0.0] * 9
    for k, j in enumerate(rows):
        r = r0 + k
        tons = j['tons']
        std = j['std'] if tons else ''
        want = [j['date'], j.get('tank') or '', j.get('prod') or '', j.get('sup') or '', j.get('inv') or '', tons if tons else '',
                j.get('tprice') if N(j.get('tprice')) else '', j['oil'], j['frt'], j['wb'] + j['other'], j['share'],
                j.get('dens') if N(j.get('dens')) else '', j['lit'], std, (j['lit'] - j['std']) if tons else '', j['share'] / j['lit'],
                (j['share'] / j['std']) if tons else '', j['qb'], j['avgp'], j['avg'], j['vat'], j.get('contact') or '']
        chk(f'{tag} 进油成本 {j["date"]} {j.get("tank")}', [V(ws, r, c) for c in 'ABCDEFGHIJKLMNOPQRSTUV'], want)
        for i, v in enumerate([tons, j['oil'], j['frt'], j['wb'] + j['other'], j['share'], j['lit'], N(std), N(want[14]), j['vat']]):
            tot[i] += v
    chk(f'{tag} 进油成本 空行', [V(ws, r0 + len(rows), c) for c in 'ABH'], ['', '', ''])
    chk(f'{tag} 进油成本 合计', [V(ws, xt, c) for c in 'FHIJKMNOU'], tot)


def check_spb(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['商品进销存']
    E = M.E
    lo, hi = max(M.y * 100 + 1, ymi(OPEN)), M.cur_ym
    ss = [s for s in E.spj if s['ok']]
    for t in range(1, len(GOODS) + 1):
        r = 5 + t
        name, price, (q0, v0), safe = GOODS[t - 1]
        it = [s for s in ss if s['item_i'] == t]
        bef = [s for s in it if s['ym'] < lo]
        inr = [s for s in it if lo <= s['ym'] <= hi]
        C = q0 + sum(s['dq'] for s in bef)
        Dv = v0 + sum(N(s['amt']) for s in bef if s['t'] == 1) - sum(s['cost'] for s in bef) + sum(s['adjval'] for s in bef)
        q = lambda t_: sum(N(s['qty']) for s in inr if s['t'] == t_)
        a = lambda t_: sum(N(s['amt']) for s in inr if s['t'] == t_)
        I = sum(s['cost'] for s in inr if s['t'] == 2)
        Mq = sum(s['dq'] for s in inr if s['t'] == 5)
        Nq = C + q(1) - q(2) - q(3) - q(4) + Mq
        O = Dv + a(1) - sum(s['cost'] for s in inr) + sum(s['adjval'] for s in inr)
        tip = '账面是负数（进货漏记）' if Nq < 0 else ('低于安全库存' if safe > 0 and Nq < safe else '')
        unit = [g[3] for g in PRE_GOODS if g[0] == name][0]
        chk(f'{tag} 商品进销存 {name}', [V(ws, r, c) for c in 'ABCDEFGHIJKLMNOPQ'],
            [name, unit, C, Dv, q(1), a(1), q(2), a(2), I, a(2) - I, q(3), q(4), Mq, Nq, O, safe, tip])


def acct_bal(M, a, T):
    E = M.E
    b = ACCS[a - 1][3]
    for z in E.zj:
        if z['ok'] and z['date'] <= T:
            if z['acct_i'] == a:
                b += z['inc'] - z['out']
            if z['type'] == '内部转款' and z['peer_i'] == a:
                b += z['out'] - z['inc']
    return b


def check_zjb(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['资金报表']
    E = M.E
    for blk, d0 in ((0, D(M.y, M.m, 1)), (1, max(D(M.y, 1, 1), OPEN))):
        r0, xt = ROWS[f'zjb{blk}']
        d1 = M.month_end()
        tot = [0.0] * 7
        for a in range(1, len(ACCS) + 1):
            r = r0 + a - 1
            rows = [z for z in E.zj if z['ok'] and d0 <= z['date'] <= d1]
            inc = sum(z['inc'] for z in rows if z['acct_i'] == a and z['type'] != '内部转款')
            out = sum(z['out'] for z in rows if z['acct_i'] == a and z['type'] != '内部转款')
            xin = sum(z['inc'] for z in rows if z['acct_i'] == a and z['type'] == '内部转款') + \
                sum(z['out'] for z in rows if z['peer_i'] == a and z['type'] == '内部转款')
            xout = sum(z['out'] for z in rows if z['acct_i'] == a and z['type'] == '内部转款') + \
                sum(z['inc'] for z in rows if z['peer_i'] == a and z['type'] == '内部转款')
            b0, b1 = acct_bal(M, a, d0 - dt.timedelta(days=1)), acct_bal(M, a, d1)
            vals = [b0, inc, out, xin, xout, b1, xr(b0 + inc - out + xin - xout - b1, 2)]
            chk(f'{tag} 资金报表 {"本月" if blk == 0 else "本年"} {ACCS[a - 1][0]}', [V(ws, r, c) for c in 'ABCDEFGHI'],
                [ACCS[a - 1][0], ACCS[a - 1][1]] + vals)
            tot = [x + y for x, y in zip(tot, vals)]
        chk(f'{tag} 资金报表 {"本月" if blk == 0 else "本年"} 合计', [V(ws, xt, c) for c in 'CDEFGHI'], tot)
        if blk == 1:
            unp = tot[3] - tot[4]
    r = ROWS['zjb_chk']
    chk(f'{tag} 资金报表 内部转款没配上、跟现金流量表核对', [V(ws, r - 1, 'H'), V(ws, r, 'H')], [unp, 0])
    r0, xt = ROWS['zjb_month']
    for a in range(1, len(ACCS) + 1):
        want = []
        for m in range(1, 13):
            T = (D(M.y, m + 1, 1) - dt.timedelta(days=1)) if m < 12 else D(M.y, 12, 31)
            want.append('' if (m > M.m or T < OPEN) else acct_bal(M, a, T))
        chk(f'{tag} 资金报表 每月余额 {ACCS[a - 1][0]}', [V(ws, r0 + a - 1, 2 + m) for m in range(1, 13)], want)


def check_gzd(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['挂账对账']
    E = M.E
    p = find(PARTY_N, VIEW['cus'])
    d0, d1 = max(D(M.y, 1, 1), OPEN), M.month_end()
    G = ROWS['gzd']
    opening = M.party(p, d0 - dt.timedelta(days=1))[0]
    chk(f'{tag} 挂账对账 期初', V(ws, ROWS['gzd_open'], 'B'), opening)
    ga = [g for g in E.ga if g['ok'] and g['cus_i'] == p and d0 <= g['date'] <= d1]
    for k, g in enumerate(ga[:300]):
        chk(f'{tag} 挂账对账 加油 {g["date"]}', [V(ws, G['g0'] + k, c) for c in 'ABCDEFG'],
            [g['date'], g.get('item') or '', N(g.get('qty')), g['price_u'], g['amt'], g['disc'], g['due']])
    chk(f'{tag} 挂账对账 加油小计', [V(ws, G['gt'], c) for c in 'CEFG'],
        [sum(N(g.get('qty')) for g in ga), sum(g['amt'] for g in ga), sum(g['disc'] for g in ga), sum(g['due'] for g in ga)])
    zj = [z for z in E.zj if z['ok'] and z['party_i'] == p and z['type'] in ('收款', '付款') and d0 <= z['date'] <= d1]
    for k, z in enumerate(zj):
        chk(f'{tag} 挂账对账 回款 {z["date"]}', [V(ws, G['z0'] + k, c) for c in 'ABCE'], [z['date'], z['acct'], z['cat'], z['inc'] - z['out']])
    chk(f'{tag} 挂账对账 回款小计', V(ws, G['zt'], 'E'), sum(z['inc'] - z['out'] for z in zj))
    tz = [t for t in E.tz if t['ok'] and t['party_i'] == p and 3 <= t['t_i'] <= 4 and d0 <= t['date'] <= d1]
    chk(f'{tag} 挂账对账 核销小计', V(ws, G['tt'], 'C'), sum((-1 if t['t_i'] == 3 else 1) * t['amt'] for t in tz))
    chk(f'{tag} 挂账对账 期末、核对', [V(ws, G['end'], 'B'), V(ws, G['chk'], 'G')], [M.party(p, d1)[0], 0])


def check_wly(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['往来余额']
    T1, T0 = M.month_end(), M.y0_end()
    act = []
    for p in range(1, len(PARTIES) + 1):
        h1, o1 = M.party(p, T1)
        h0, o0 = M.party(p, T0)
        if max(abs(h0), abs(o0), abs(h1), abs(o1)) >= 0.005:
            act.append((p, h0, o0, h1, o1))
    r0, xt = ROWS['wly']
    for k, (p, h0, o0, h1, o1) in enumerate(act):
        kind = PARTIES[p - 1][1]
        g = h1 + o1
        txt = '所有者权益（投资人往来）' if kind == '投资人' else ('对方欠我们' if g > 0 else ('我们欠对方' if g < 0 else ''))
        chk(f'{tag} 往来余额 {PARTIES[p - 1][0]}', [V(ws, r0 + k, c) for c in 'ABCDEFGH'], [PARTIES[p - 1][0], kind, h0, o0, h1, o1, g, txt])
    chk(f'{tag} 往来余额 空行', V(ws, r0 + len(act), 'A'), '')
    chk(f'{tag} 往来余额 合计', [V(ws, xt, c) for c in 'CDEFG'],
        [sum(x[1] for x in act), sum(x[2] for x in act), sum(x[3] for x in act), sum(x[4] for x in act), sum(x[3] + x[4] for x in act)])


def amort_cat(M, rows, i, seq):
    tot = 0.0
    for z in rows:
        if z.get('am') and z['cat_i'] == i:
            if z['s'] <= seq <= z['e']:
                tot += z['mon']
            if z['e'] == seq:
                tot += z['tail']
    return tot


def check_fyf(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['费用分析']
    r0, xt = ROWS['fyf_item']
    keys = [f'x{i}' for i in range(len(EXP_ITEMS))] + ['fin']
    totals = [[] for _ in range(13)]
    for k, key in enumerate(keys):
        want = months_of(M, lambda j: M.md(key, j)) + [M.cum(key, M.j_y0, M.j_cur)]
        chk(f'{tag} 费用分析 {(EXP_ITEMS + ["财务费用"])[k]}', [V(ws, r0 + k, 1 + m) for m in range(1, 14)], want)
        for i, v in enumerate(want):
            if v != '':
                totals[i].append(v)
    chk(f'{tag} 费用分析 合计', [V(ws, xt, 1 + m) for m in range(1, 14)], [sum(t) if t else '' for t in totals])
    c0, ct = ROWS['fyf_cat']
    E = M.E
    ctot = [0.0] * 13
    for i in range(1, len(CATS) + 1):
        name, t = CATS[i - 1][0], CATS[i - 1][1]
        show = t in ('费用', '资产购置')
        want = [name if show else '']
        for m in range(1, 13):
            seq = M.y * 12 + m - 1
            if not show or m > M.m or seq < M.open_seq:
                want.append('')
            else:
                v = amort_cat(M, E.zj, i, seq) + amort_cat(M, E.fy, i, seq)
                want.append(v)
                ctot[m - 1] += v
        want.append(sum(x for x in want[1:] if x != '') if show else '')
        if show:
            ctot[12] += want[-1]
        chk(f'{tag} 费用分析 类别 {name}', [V(ws, c0 + i - 1, c) for c in range(1, 15)], want)
    chk(f'{tag} 费用分析 类别合计', [V(ws, ct, c) for c in range(2, 15)], ctot)


def amort_to(mon, tail, s, e, upto):
    return mon * max(0, min(e, upto) - s + 1) + (tail if upto >= e else 0)


def check_txm(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['摊销明细']
    E = M.E
    cur, y0 = M.cur_seq, M.y * 12 - 1
    x = 6
    tot = [0.0] * 4
    for src, rows, n_ in (('资金流水', E.zj, 60), ('费用登记', E.fy, 30)):
        lst = [z for z in rows if z.get('am') and (z['am'] > 1 or z['type'] == '资产购置')]
        for k in range(n_):
            r = x + k
            if k >= len(lst):
                if k == len(lst):
                    chk(f'{tag} 摊销明细 {src} 空行', [V(ws, r, c) for c in 'ABF'], ['', '', ''])
                continue
            z = lst[k]
            amt = (z['out'] - z['inc']) if src == '资金流水' else z['amt']
            J = amort_to(z['mon'], z['tail'], z['s'], z['e'], cur) - amort_to(z['mon'], z['tail'], z['s'], z['e'], y0)
            K = amort_to(z['mon'], z['tail'], z['s'], z['e'], cur)
            want = [src, z['date'], z['cat'], z.get('memo') or '', z['item'], amt, f'{z["s"] // 12}-{z["s"] % 12 + 1:02d}', z['am'], z['mon'],
                    J, K, amt - K]
            chk(f'{tag} 摊销明细 {src} {z["date"]} {z["cat"]}', [V(ws, r, c) for c in 'ABCDEFGHIJKL'], want)
            for i, v in enumerate([amt, J, K, amt - K]):
                tot[i] += v
        x += n_
    for k, d in enumerate(M.dts):
        r = x + k
        name = DTS[k][0]
        J = amort_to(d['mon'], d['tail'], d['s'], d['e'], cur) - amort_to(d['mon'], d['tail'], d['s'], d['e'], y0)
        K = amort_to(d['mon'], d['tail'], d['s'], d['e'], cur)
        amt = DTS[k][2]
        chk(f'{tag} 摊销明细 期初待摊 {name}', [V(ws, r, c) for c in 'ABDEFGHIJKL'],
            ['期初待摊', OPEN, name, d['item'], amt, f'{d["s"] // 12}-{d["s"] % 12 + 1:02d}', d['e'] - d['s'] + 1, d['mon'], J, K, amt - K])
        for i, v in enumerate([amt, J, K, amt - K]):
            tot[i] += v
    r0, xt = ROWS['txm']
    chk(f'{tag} 摊销明细 合计', [V(ws, xt, c) for c in 'FJKL'], tot)


def check_gzh(wb, M, chk, tag):
    from rbase80 import ROWS
    ws = wb['工资汇总']
    E = M.E
    cur, y0, o = M.cur_seq, M.y * 12, M.open_seq
    zw = [z for z in E.zj if z['ok'] and z['type'] == '发工资']
    tot = [0.0] * 15
    for i, (name, post, w, st, en, owe) in enumerate(STAFF):
        r = 6 + i
        s = st.year * 12 + st.month - 1 if st else o
        e = en.year * 12 + en.month - 1 if en else 99999
        ny, na = max(0, min(e, cur) - max(s, y0, o) + 1), max(0, min(e, cur) - max(s, o) + 1)
        mine = [z for z in zw if z.get('party') == name]
        paid_y = sum(z['out'] - z['inc'] for z in mine if M.y * 100 + 1 <= z['bym'] <= M.cur_ym)
        owed = owe + w * na - sum(z['out'] - z['inc'] for z in mine if z['date'] <= M.month_end())
        mons = ['' if m > M.m else sum(z['out'] - z['inc'] for z in mine if z['bym'] == M.y * 100 + m) for m in range(1, 13)]
        chk(f'{tag} 工资汇总 {name}', [V(ws, r, c) for c in range(1, 18)], [name, w, w * ny, paid_y, owed] + mons)
        for k, v in enumerate([w * ny, paid_y, owed] + [N(x) for x in mons]):
            tot[k] += v
    r0, xt = ROWS['gzh']
    un = [z for z in zw if not z['party_i']]
    unk_y = sum(z['out'] - z['inc'] for z in un if M.y * 100 + 1 <= z['bym'] <= M.cur_ym)
    unk_all = sum(z['out'] - z['inc'] for z in un if z['date'] <= M.month_end())
    chk(f'{tag} 工资汇总 没选员工、合计', [V(ws, xt - 1, 'D'), V(ws, xt - 1, 'E')] + [V(ws, xt, c) for c in range(3, 18)],
        [unk_y, -unk_all] + [tot[0], tot[1] + unk_y, tot[2] - unk_all] + tot[3:])


def check_sfc(wb, M, chk, tag):
    from rbase80 import ROWS
    from report80c import SF_LINES
    ws = wb['税费测算']
    rows = ROWS['sfc']
    for lab, key, fm in SF_LINES:
        want = months_of(M, lambda j: M.md(key, j))
        want.append('' if key in ('e_cp', 'e_cr') else M.cum(key, M.j_y0, M.j_cur))
        chk(f'{tag} 税费测算 {lab}', [V(ws, rows[key], 1 + m) for m in range(1, 14)], want)
    tot = [[] for _ in range(13)]
    for i, kd in enumerate(TAX_KINDS):
        want = months_of(M, lambda j: M.md(f'a{i}', j)) + [M.cum(f'a{i}', M.j_y0, M.j_cur)]
        chk(f'{tag} 税费测算 实缴 {kd}', [V(ws, rows['a_' + kd], 1 + m) for m in range(1, 14)], want)
        for k, v in enumerate(want):
            if v != '':
                tot[k].append(v)
    diff = []
    for k in range(13):
        if k < 12:
            j = M.j_y0 + k
            blank = k + 1 > M.m or j < 0
            diff.append('' if blank else M.md('e_vat', j) + M.md('e_sur', j) - M.md('a0', j) - M.md('a1', j))
        else:
            diff.append(M.cum('e_vat', M.j_y0, M.j_cur) + M.cum('e_sur', M.j_y0, M.j_cur) - M.cum('a0', M.j_y0, M.j_cur)
                        - M.cum('a1', M.j_y0, M.j_cur))
    chk(f'{tag} 税费测算 估算－实缴', [V(ws, rows['diff'], 1 + m) for m in range(1, 14)], diff)


def check_home(wb, M, chk, tag, b1, red):
    from rbase80 import ROWS
    from report80a import _ratio_parts
    ws = wb['首页']
    r0 = ROWS['home_key']
    key = [('g_qty', None), ('d_qty', None), ('rev', None), ('cogs', None), ('gp', None), (('gp', 'rev'), '%'), (('fuel_gp', 'fuel_qty'), 'm'),
           ('t_tot', None), ('exp_tot', None), ('net', None)]
    for i, (spec, kind) in enumerate(key):
        k = kind or ''
        want = [spec_val(M, spec, k, M.j_cur, M.j_cur), spec_val(M, spec, k, M.j_cur - 1, M.j_cur - 1),
                spec_val(M, spec, k, M.j_y0, M.j_cur)]
        chk(f'{tag} 首页 关键数 {i + 1}', [V(ws, r0 + i, c) for c in 'BCD'], want, 1e-6 if kind else 0.011)
    right = ['货币资金', '应收账款（挂账客户欠的）', '应付账款（欠油厂、运输、供应商的）', '营业款在途（待核对营业款）', '存货：油品（各罐）',
             '应付职工薪酬（欠的工资）', '应交税费', '投资人往来（投入为正；法人自用油、取用为负）', '核对']
    chk(f'{tag} 首页 月底', [V(ws, r0 + i, 'F') for i in range(len(right))], [b1[k] for k in right])
    t0 = ROWS['home_tank']
    E = M.E
    for t in range(1, len(TANKS) + 1):
        r = t0 + t - 1
        q = tank_q(M, t, lambda y_: y_ <= M.cur_ym)
        v = tank_v(M, t, lambda y_: y_ <= M.cur_ym)
        dips = [p for p in E.pd if p['ok'] and p['tank_i'] == t and p['date'] <= M.month_end()]
        last = max(dips, key=lambda p: p['key']) if dips else None
        safe = TANKS[t - 1][5]
        tip = '低于安全库存，该进油了' if (safe > 0 and q < safe) else ('账面是负数：进油或开账升数漏记' if q < 0 else '')
        chk(f'{tag} 首页 油罐 {TANKS[t - 1][0]}', [V(ws, r, c) for c in 'ABCDEFGH'],
            [TANKS[t - 1][0], q, v / q if q else 0, v, last['date'] if last else '', last['qty'] if last else '', safe, tip])
    tt = ROWS['home_tips']
    from report80a import ENTRY_TIPS
    got = [V(ws, tt + i, 'B') for i in range(len(ENTRY_TIPS))]
    chk(f'{tag} 首页 红字行数', got, [red.get(sh, 0) for sh, _, _ in ENTRY_TIPS])


RED = {RB: 3, GA: 1, JH: 2, PD: 1, SPJ: 1, ZJ: 4, FY: 2, TZ: 1}


def entry_checks(wb, chk):
    """entry-book automatic columns with all rows (one view is enough)"""
    M = Model(2026, 3)
    E = M.E
    ws = wb[RB]
    keys = ['start_u', 'out', 'qty', 'prod_u', 'price_u', 'amt', 'tank_u', 'ym', 'ok']
    got = [[V(ws, R0 + i, RBc[k]) for k in keys] for i in range(len(E.rb))]
    want = [['' if r[k] is None else r[k] for k in keys] for r in E.rb]
    for w, g in zip(want, got):
        if w[0] == '':
            g[0] = '' if g[0] is None else g[0]
    chk('加油日报 自动算的列', got, want, 0.0051)
    ws = wb[GA]
    keys = ['price_u', 'amt', 'disc', 'due', 'ok']
    chk('挂账登记 自动算的列', [[V(ws, R0 + i, GAc[k]) for k in keys] for i in range(len(E.ga))], [[g[k] for k in keys] for g in E.ga])
    ws = wb[JH]
    keys = ['tons', 'oil', 'frt', 'total', 'lit', 'vat', 'ok']
    chk('油品进货 自动算的列', [[V(ws, R0 + i, JHc[k]) for k in keys] for i in range(len(E.jh))], [[j[k] for k in keys] for j in E.jh])
    chk('油品进货 分摊成本', [V(ws, R0 + i, JHc['share']) for i in range(len(E.jh))], [j['share'] for j in E.jh])
    ws = wb[ZJ]
    chk('资金流水 账户余额', [V(ws, R0 + i, ZJc['bal']) for i in range(len(E.zj))], [z['bal'] if z['bal'] is not None else '' for z in E.zj])
    keys = ['type', 'am', 'mon', 'tail', 'pend']
    chk('资金流水 类型、摊销', [[V(ws, R0 + i, ZJc[k]) for k in keys] for i in range(len(E.zj))],
        [[z['type'] if z['type'] else '', z['am'], z['mon'], z['tail'], z['pend']] for z in E.zj])
    ws = wb[FY]
    chk('费用登记 摊销', [[V(ws, R0 + i, FYc[k]) for k in ('am', 's', 'e', 'mon', 'tail')] for i in range(len(E.fy))],
        [[f['am'], f['s'], f['e'], f['mon'], f['tail']] for f in E.fy])
    jc = wb[JC]
    accs = [V(jc, ACC0 + i, ACCc['bal']) for i in range(len(ACCS))]
    chk('基础资料 账户当前余额', accs, [acct_bal(M, a, D(2030, 1, 1)) for a in range(1, len(ACCS) + 1)])
    chk('基础资料 开账未分配利润', V(jc, RE_ROW, 'B'), M.open_re())
    for sheet, cmap, n in ((RB, RBc, len(E.rb)), (GA, GAc, len(E.ga)), (JH, JHc, len(E.jh)), (PD, PDc, len(E.pd)), (SPJ, SPJc, len(E.spj)),
                           (ZJ, ZJc, len(E.zj)), (FY, FYc, len(E.fy)), (TZ, TZc, len(E.tz)), (SB, SBc, len(E.sb))):
        ws = wb[sheet]
        tips = [V(ws, R0 + i, cmap['tip']) for i in range(n)]
        red = [t for t in tips if t and not str(t).startswith('注意') and not str(t).startswith('（')]
        chk(f'{sheet} 红字提示行数', len(red), RED.get(sheet, 0))
        if VERBOSE:
            print(sheet, sorted(set(tips) - {None}))


VIEWS = [dict(y=2025, m=12, tax='实缴', cus='米老板'), dict(y=2026, m=3, tax='实缴', cus='米老板'), dict(y=2026, m=2, tax='估算', cus='鄂尔多斯市银盛建筑有限公司')]


def load_view(recalc, outdir, view, reuse):
    VIEW.update(view)
    path = os.path.join(outdir, f'test80_{view["y"]}_{view["m"]:02d}_{view["tax"]}.xlsx')
    if reuse and os.path.exists(path):
        from entry80 import build_entry
        import report80
        report80.build_report(build_entry(), ext=False)
    else:
        from build80 import recalc_merged
        info = recalc_merged(path, recalc, lambda wb: fill_entry(wb, False, view['tax']), fill_report)
        print(f'recalc {view["y"]}-{view["m"]} {view["tax"]}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
              info.get('error_summary') or info.get('raw'))
    return load_workbook(path, data_only=True), Model(view['y'], view['m'], view['tax'])


def check_view(wb, M, chk):
    tag = f'[{M.y}-{M.m} {M.S["taxmode"]}]'
    check_lr(wb, M, chk, tag)
    check_xl(wb, M, chk, tag)
    b1 = check_bs(wb, M, chk, tag)
    check_ys(wb, M, chk, tag)
    check_ygb(wb, M, chk, tag)
    check_jyc(wb, M, chk, tag)
    check_spb(wb, M, chk, tag)
    check_zjb(wb, M, chk, tag)
    check_gzd(wb, M, chk, tag)
    check_wly(wb, M, chk, tag)
    check_fyf(wb, M, chk, tag)
    check_txm(wb, M, chk, tag)
    check_gzh(wb, M, chk, tag)
    check_sfc(wb, M, chk, tag)
    check_home(wb, M, chk, tag, b1, RED)


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    res = []
    chk = checker(res)
    for i, view in enumerate(VIEWS):
        wb, M = load_view(recalc, outdir, view, reuse)
        n0 = len(res)
        check_view(wb, M, chk)
        if i == 1:
            entry_checks(wb, chk)
        print(f'---- view {view["y"]}-{view["m"]} {view["tax"]}: {sum(res[n0:])}/{len(res) - n0} ok')
    print(f'==== {sum(res)}/{len(res)} ok')
    return all(res)


if __name__ == '__main__':
    VERBOSE = '--verbose' in sys.argv
    if '--pair' in sys.argv:       # the two linked books with the synthetic data (示范 with --clean, and for linkcheck80.py)
        import build80
        clean = '--clean' in sys.argv
        VIEW.update(dict(y=2026, m=3, tax='实缴', cus='米老板'))
        build80.main(sys.argv[2], sys.argv[1], fill=lambda wb: fill_entry(wb, clean), fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
