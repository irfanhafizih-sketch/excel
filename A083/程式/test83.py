"""Synthetic test of A083 (广汽传祺、广汽埃安、红旗 4S 店): 开账 2025-10-01, six months of books for the three stores — cars bought one
by one (现款、厂家金融、银行承兑; 开账前就在库的车), sold to retail customers (按揭), 二级网点 and a 大客户, 配套 (精品、保险返佣、上牌、
代收购置税、金融服务费、装潢), 售后 (保养、机修、钣喷、理赔、索赔、内部), 配件入库和盘点, 厂家返利 (单车、季度抵货款、公共), 运营费用,
资金台帐 (定金、尾款、按揭放款、付车款、还融资、工资、房租、税费、借款、股东、内部转账、店间结算、个人代付), 试驾车 (开账前转的、开账后转的、
卖掉的), 固定资产、长期待摊 — with a few rows filled in wrong on purpose. Every report figure is compared with an independent Python
model of the same rules.
usage: test83.py <recalc.py> <输出资料夹> [--reuse]        three recalculated views: 2025-12 合计, 2026-03 埃安店, 2026-02 合计
       test83.py <recalc.py> <输出资料夹> --pair [--clean]  the two linked books with this data (示范 with --clean)"""
import datetime as dt
import math
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout83 import *
from presets83 import CATEGORIES as PRE_CAT, ACCOUNTS as PRE_ACC, PARTIES as PRE_PARTIES, MODELS, BRANDS
import report83
from report83 import ROWS, N_DC, N_KC, N_WL, N_CX, N_MODEL, N_STAFF, N_DEMO, N_AD, N_DET
from rbase83 import HOME, LR, MR, BSH, CFS, DCH, KCB, XF, SF, JY, CJ, WDV, ZY, FYF, ZJT, CXQ

D = dt.date
OPEN = D(2025, 10, 1)
END = D(2026, 3, 31)
ST = ['传祺店', '埃安店', '红旗店']
BRAND = ['广汽传祺', '广汽埃安', '红旗']
MAKER = ['广汽传祺厂家', '广汽埃安厂家', '一汽红旗厂家']
INV0 = [300000, 200000, 250000]          # 配件精品开账库存
RATIO = [3, 2, 2]
W = [x / sum(RATIO) for x in RATIO]
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
SALES_R = 0.6
DEMO_M, DEMO_R = 48, 0.05
AGE1, AGE2, DUE = 90, 180, 7
WAGE_S, WAGE_A, WAGE_M, RENT = (18000, 14000, 16000), (26000, 20000, 22000), 30000, 45000   # 每月工资、房租
X = 'X'                                   # marks a row that is filled in wrong on purpose (left out with --clean)


def xr(x, n=2):
    """Excel ROUND (half away from zero)"""
    q = Decimal(1).scaleb(-n)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP)) if x >= 0 else -xr(-x, n)


def eom(d):
    return D(d.year + d.month // 12, d.month % 12 + 1, 1) - dt.timedelta(days=1)


def ymi(d):
    return d.year * 100 + d.month if isinstance(d, D) else 0


def mi(d):
    return d.year * 12 + d.month - 1


def add_days(d, n):
    return d + dt.timedelta(days=n)


def put(ws, row, cols, values):
    for c, v in zip(cols, values):
        if v is not None:
            ws.cell(row, ci(c), v)


# ============================================================================= 基础资料、往来单位、期初
ACC_EXTRA = [('张经理代付', '个人代付', '张经理先垫的钱（余额为负＝公司欠他）')]
ACC_OPEN = {'基本户': (1500000, 1000000, 1200000), '一般户': (200000, 100000, 50000), '承兑保证金': (0, 0, 150000),
            'POS机': (5000, 3000, 2000), '微信': (2000, 1000, 1000), '现金-传祺店': (8000, 0, 0), '现金-埃安店': (0, 6000, 0),
            '现金-红旗店': (0, 0, 7000)}
ACC_NAMES = [a[0] for a in PRE_ACC] + [a[0] for a in ACC_EXTRA]
ACC_TYPE = {a[0]: a[1] for a in PRE_ACC + ACC_EXTRA}
CAT_EXTRA = [('售后外包服务费', '费用', '销售费用', '售后', None, '测试加的类别'), ('杂项', '费用', None, None, None, '测试：没选利润表归属')]
CAT_W = {'广告宣传费': (1, 1, 0)}
PARTY_EXTRA = [('工商银行', '金融机构', None, '承兑、借款'), ('华南二级网点', '二级网点', None, ''), ('鹏程汽贸', '二级网点', None, ''),
               ('城投公司', '客户', None, '大客户'), ('星辉装潢', '服务方', None, ''), ('永盛钣喷', '服务方', None, '钣喷外协'),
               ('远航物流', '服务方', None, '新车运输'), ('骏达配件', '供应商', None, ''), ('新视界广告', '服务方', None, ''),
               ('房东陈', '其他', None, '展厅房东'), ('员工李四', '员工', None, '')]
PARTY_DAYS = {'骏达配件': 30}
QW_ROWS = [  # 门店, 往来单位, 货款, 返利返佣, 其他往来, 融资借款[, X]
    ('传祺店', '广汽传祺厂家', -600000, 30000, 100000, None), ('埃安店', '广汽埃安厂家', -350000, None, None, None),
    ('红旗店', '一汽红旗厂家', 150000, None, None, None), ('埃安店', '零售客户', -20000, None, None, None),
    ('埃安店', '人保财险', 15000, 4000, None, None), ('传祺店', '员工工资', -(WAGE_S[0] + WAGE_A[0]), None, None, None),
    ('埃安店', '员工工资', -(WAGE_S[1] + WAGE_A[1]), None, None, None), ('红旗店', '员工工资', -(WAGE_S[2] + WAGE_A[2]), None, None, None),
    ('传祺店', '广汽汇理汽车金融', None, None, None, 'FIN0'), ('红旗店', '工商银行', None, None, None, 'FIN2'),
    ('传祺店', '已经注销的单位', 1000, None, None, None, X)]
QC_VALS = {'其他应收款': (5000, 0, 0), '应付职工薪酬': (0, 0, 10000), '应交税费': (20000, 15000, 18000), '其他应付款': (0, 0, 10000),
           '实收资本': (2000000, 1500000, 1800000)}

# ============================================================================= 车辆、销售、配套
PRICE = {'广汽传祺': [('GS4', 112000), ('GS8', 198000), ('影豹', 96000), ('M8', 236000), ('E8', 176000)],
         '广汽埃安': [('AION S MAX', 118000), ('AION Y Plus', 102000), ('AION V', 146000), ('昊铂GT', 192000)],
         '红旗': [('H5', 148000), ('H6', 176000), ('HS5', 168000), ('E-HS9', 436000), ('HQ9', 298000)]}
ENERGY = {m: e for b, m, e in MODELS}
SPECS = ['白色 豪华版', '黑色 尊贵版', '灰色 精英版', '蓝色 智享版']
STAFF = [['王强', '刘洋'], ['陈静', '赵磊'], ['孙悦', '周杰']]
NAMES = ['张先生', '李女士', '王先生', '赵女士', '刘先生', '陈女士', '杨先生', '黄女士', '周先生', '吴女士', '徐先生', '孙女士', '马先生', '朱女士',
         '胡先生', '郭女士', '何先生', '高女士', '林先生', '罗女士']
LOAN_ORG = ['广汽汇理汽车金融', '广汽汇理汽车金融', '一汽汽车金融']
INSURER = ['人保财险', '平安财险', '太保财险']


class Gen:
    """deterministic synthetic books; every list holds dicts (semantic fields) plus '_x' for rows filled in wrong on purpose"""
    def __init__(self):
        self.vh, self.xs, self.pt, self.sh, self.pj, self.pd, self.fl, self.fy, self.zj = [], [], [], [], [], [], [], [], []
        self.n_vin = 0
        self._cars()
        self._sales()
        self._pt()
        self._sh()
        self._pj_pd()
        self._fl()
        self._fy()
        self._zj()
        self.zj.sort(key=lambda z: (z['date'], z.get('_o', 0)))

    def vin(self, k):
        self.n_vin += 1
        return f'L{"QAH"[k]}4SX2025TEST{self.n_vin:04d}'

    # ---------------------------------------------------------------- 车辆台账
    def car(self, k, date, model_i, price_adj=0, **kw):
        model, price = PRICE[BRAND[k]][model_i % len(PRICE[BRAND[k]])]
        c = dict(date=date, store=ST[k], model=model, spec=SPECS[(self.n_vin + k) % 4], vin=self.vin(k), no2=f'HG{self.n_vin:06d}', maker=None,
                 price=price + price_adj, extra=None, extra_to=None, fund='现款', fin_org=None, fin_amt=None, fin_date=None, due=None, rate=None,
                 demo_date=None, note=None, k=k, slow=False)
        c.update(kw)
        self.vh.append(c)
        return c

    def _cars(self):
        n = 0
        for k in range(3):
            pre_dates = [D(2025, 7, 10 + k), D(2025, 8, 5 + k), D(2025, 8, 25 + k), D(2025, 9, 15 + k)]
            for i, d in enumerate(pre_dates):
                c = self.car(k, d, i)
                if k == 0 and i in (0, 2):
                    c.update(fund='厂家金融', fin_org='广汽汇理汽车金融', fin_amt=round(c['price'] * 0.7, -2), due=add_days(d, 120), rate=0.045)
                if k == 2 and i in (0, 1):
                    c.update(fund='银行承兑', fin_org='工商银行', fin_amt=c['price'], fin_date=d, due=add_days(d, 180), rate=0.0)
                if k == 0 and i == 1:
                    c.update(demo_date=D(2025, 8, 20), note='开账前转的试驾车')
                if i == 3:
                    c['slow'] = True                      # 一直没卖掉（库龄预警）
            for j, (y, m) in enumerate(MONTHS):
                for t, day in enumerate((3, 12, 22)):
                    d = D(y, m, day + k)
                    n += 1
                    c = self.car(k, d, j * 3 + t + 1, price_adj=(n % 5) * 1000)
                    if k == 0 and (j * 3 + t) % 2 == 0:
                        c.update(fund='厂家金融', fin_org='广汽汇理汽车金融', fin_amt=round(c['price'] * 0.7, -2), due=add_days(d, 120), rate=0.045)
                    if k == 1 and (j, t) in ((1, 0), (3, 1)):
                        c.update(fund='厂家金融', fin_org='广汽汇理汽车金融', fin_amt=round(c['price'] * 0.6, -2), due=add_days(d, 90), rate=0.05)
                    if k == 2 and t == 1:
                        c.update(fund='银行承兑', fin_org='工商银行', fin_amt=c['price'], fin_date=d, due=add_days(d, 180), rate=0.0)
                    if n % 3 == 0:
                        c.update(extra=1200, extra_to='远航物流')
                    elif n % 4 == 0:
                        c.update(extra=600)
                    if (k, j, t) == (1, 0, 0):
                        c.update(demo_date=D(2025, 11, 5), note='试驾车')
                    if (k, j, t) == (2, 1, 0):
                        c.update(demo_date=D(2025, 12, 1), note='试驾车，2026-03 卖掉')
                    if (k, j, t) == (0, 1, 0):
                        c.update(slow=True, due=add_days(d, 120))   # 融资 2026-03-03 到期还没卖
        # 车架号重复（这行不算）
        dup = dict(self.vh[5])
        dup.update(date=D(2026, 1, 5), price=99999, _x=True, note='测试：车架号重复')
        self.vh.append(dup)

    # ---------------------------------------------------------------- 销售出库
    def _sales(self):
        sold = set()
        cust_i = 0
        for k in range(3):
            plan = [3, 2, 3, 2, 3, 2]
            for j, (y, m) in enumerate(MONTHS):
                days = [8 + k, 17 + k, 25 + k]
                for t in range(plan[j]):
                    d = D(y, m, days[t])
                    pool = [c for c in self.vh if c['k'] == k and not c.get('_x') and c['vin'] not in sold and not c['slow'] and c['demo_date'] is None
                            and c['date'] <= add_days(d, -3)]
                    if not pool:
                        continue
                    c = min(pool, key=lambda c_: c_['date'])
                    sold.add(c['vin'])
                    cust_i += 1
                    margin = [0.02, -0.01, 0.04, 0.0, 0.03, -0.02][cust_i % 6]
                    price = round(c['price'] * (1 + margin), -2)
                    kind, payer, loan, loan_org = '零售', None, None, None
                    if (k, j, t) in ((0, 1, 1), (1, 2, 0)):
                        kind, payer = '批发', ('华南二级网点' if k == 0 else '鹏程汽贸')
                    elif (k, j, t) == (2, 3, 0):
                        kind, payer = '大客户', '城投公司'
                    elif cust_i % 2 == 0:
                        loan, loan_org = round(price * 0.5, -3), LOAN_ORG[k]
                    self.xs.append(dict(date=d, vin=c['vin'], cust=NAMES[cust_i % len(NAMES)] if kind == '零售' else None, payer=payer, kind=kind,
                                        staff=STAFF[k][(j + t) % 2], price=price, loan=loan, loan_org=loan_org, note=None, k=k, car=c))
        # 试驾车卖掉（资产处置）
        for k, vin_i, d, price in ((0, 1, D(2026, 2, 20), 168000), (2, None, D(2026, 3, 25), 275000)):
            c = self.vh[vin_i] if vin_i is not None else next(c_ for c_ in self.vh if c_['k'] == 2 and c_['demo_date'] == D(2025, 12, 1))
            self.xs.append(dict(date=d, vin=c['vin'], cust='试驾车买家', payer=None, kind='零售', staff=STAFF[k][0], price=price, loan=None,
                                loan_org=None, note='试驾车卖掉', k=k, car=c))
            sold.add(c['vin'])
        self.xs.sort(key=lambda x: x['date'])
        # 车架号不在车辆台账、同一台车卖两次
        first = self.xs[0]
        self.xs.append(dict(date=D(2026, 1, 9), vin='LZZZZTEST20259999', cust='错误客户', payer=None, kind='零售', staff='王强', price=100000, loan=None,
                            loan_org=None, note='测试：车架号不在车辆台账', k=0, car=None, _x=True))
        self.xs.append(dict(date=D(2026, 2, 9), vin=first['vin'], cust='错误客户', payer=None, kind='零售', staff='王强', price=100000, loan=None,
                            loan_org=None, note='测试：同一台车卖两次', k=first['k'], car=first['car'], _x=True))

    # ---------------------------------------------------------------- 配套业务
    def _pt(self):
        i = 0
        for x in self.xs:
            if x.get('_x') or x['kind'] != '零售' or x['car']['demo_date'] is not None:
                continue
            i += 1
            d, v, k = x['date'], x['vin'], x['k']
            rows = [dict(item='精品', desc='脚垫、膜', rev=2800 + 200 * (i % 3), cost=1500 + 100 * (i % 3), src='库存'),
                    dict(item='保险', desc='商业险', reb=900 + 50 * (i % 4), reb_org=INSURER[i % 3]),
                    dict(item='上牌', desc='上牌服务', rev=600, cost=400, src='服务方', vendor='上牌代办')]
            if ENERGY[x['car']['model']] != '纯电':
                tax = round(x['price'] / 1.13 * 0.1)
                rows.append(dict(item='其他', desc='代收购置税', rev=tax, cost=tax, src='服务方', vendor='税务局（代收购置税）'))
            if x['loan']:
                rows.append(dict(item='金融服务', desc='按揭服务费', rev=1500))
            if i % 2 == 0:
                rows.append(dict(item='装潢', desc='贴膜、改装', rev=2500, cost=1300, src='服务方', vendor='星辉装潢'))
            for r in rows:
                self.pt.append(dict(dict(date=d, store=None, vin=v, cust=x['cust'], payer=None, rev=None, cost=None, src=None, vendor=None, reb=None,
                                         reb_org=None, note=None, k=k), **r))
        self.pt.append(dict(date=D(2025, 12, 20), store='传祺店', vin=None, cust='散客', payer=None, item='精品', desc='柜台卖的精品', rev=1200, cost=700,
                            src='库存', vendor=None, reb=None, reb_org=None, note=None, k=0))
        self.pt.append(dict(date=D(2026, 1, 15), store='埃安店', vin=None, cust='置换客户', payer=None, item='二手车', desc='二手车置换佣金', rev=3000,
                            cost=None, src=None, vendor=None, reb=None, reb_org=None, note=None, k=1))
        self.pt.append(dict(date=D(2026, 2, 3), store='红旗店', vin=None, cust=None, payer=None, item=None, desc='测试：没选项目', rev=500, cost=None,
                            src=None, vendor=None, reb=None, reb_org=None, note=None, k=2, _x=True))
        self.pt.sort(key=lambda p: p['date'])

    # ---------------------------------------------------------------- 售后结算（按月按类型汇总一行）
    def _sh(self):
        base = {'保养': ((150, 110, 90), 180, 320, 0, 20, 200, 0), '机修': ((40, 30, 25), 400, 900, 0, 50, 560, 0),
                '钣喷': ((20, 15, 18), 1200, 800, 0, 0, 400, 600), '事故理赔': ((8, 6, 7), 1500, 3000, 0, 0, 1900, 0),
                '保修索赔': ((12, 8, 10), 300, 600, 0, 0, 600, 0), '内部': ((6, 4, 5), 0, 0, 0, 0, 300, 200), '美容': ((30, 20, 25), 150, 0, 50, 0, 40, 0)}
        for j, (y, m) in enumerate(MONTHS):
            for k in range(3):
                for kind, (cnts, lab, par, oth, dis, pc, oc) in base.items():
                    if kind == '美容' and y == 2025:
                        continue
                    cnt = round(cnts[k] * (1 + 0.04 * j))
                    payer = {'事故理赔': '人保财险' if k < 2 else '平安财险', '保修索赔': MAKER[k]}.get(kind)
                    self.sh.append(dict(date=D(y, m, 26 + k), store=ST[k], no=f'GD{y}{m:02d}{k}{kind}', plate=None, vin=None, cust=None, payer=payer,
                                        kind=kind, cnt=cnt, labor=cnt * lab or None, parts=cnt * par or None, other=cnt * oth or None,
                                        disc=cnt * dis or None, pcost=cnt * pc or None, ocost=(cnt * oc if not (kind == '内部' and k > 0) else 0) or None,
                                        vendor='永盛钣喷' if oc and not (kind == '内部' and k > 0) else None, staff=None, note=None, k=k))
        # 一张单一行的（台次空着＝1）
        self.sh.append(dict(date=D(2026, 3, 12), store='埃安店', no='GD20260312001', plate='粤A12345', vin=None, cust='个人', payer=None, kind='机修',
                            cnt=None, labor=800, parts=2600, other=None, disc=100, pcost=1700, ocost=None, vendor=None, staff='李师傅', note=None, k=1))

    def sh_total(self, s):
        return (s['labor'] or 0) + (s['parts'] or 0) + (s['other'] or 0) - (s['disc'] or 0)

    # ---------------------------------------------------------------- 配件入库、盘点
    def _pj_pd(self):
        book = list(INV0)
        self.book = {}
        for j, (y, m) in enumerate(MONTHS):
            ym = y * 100 + m
            for k in range(3):
                use = (sum(s['pcost'] or 0 for s in self.sh if s['k'] == k and ymi(s['date']) == ym)
                       + sum(p['cost'] or 0 for p in self.pt if p['k'] == k and p['src'] == '库存' and ymi(p['date']) == ym and not p.get('_x')))
                amt1 = round(use * 0.6 * (1.05 if j % 2 else 0.97), -2)
                amt2 = round(use * 0.4 * (1.02 if j % 3 else 0.95), -2)
                self.pj.append(dict(date=D(y, m, 6 + k), store=ST[k], vendor=MAKER[k], doc=f'RK{k}{ym}1', kind='配件', amt=amt1, note='原厂件', k=k))
                self.pj.append(dict(date=D(y, m, 20 + k), store=ST[k], vendor='骏达配件', doc=f'RK{k}{ym}2', kind='精品' if j % 2 else '油品', amt=amt2,
                                    note=None, k=k))
                book[k] += amt1 + amt2 - use
                self.book[(k, ym)] = book[k]
        self.pj.append(dict(dict(self.pj[4]), _x=True, note='测试：重复贴了（这行不算）'))
        self.pj.sort(key=lambda p: p['date'])
        self.pd = [dict(store='传祺店', month=D(2025, 12, 31), amt=round(self.book[(0, 202512)] - 2000), src='盘点', note='盘亏 2000'),
                   dict(store='埃安店', month=D(2026, 1, 31), amt=round(self.book[(1, 202601)] - 800), src='系统库存', note=None),
                   dict(store='传祺店', month=D(2026, 3, 31), amt=round(self.book[(0, 202603)] - 2000 + 500), src='系统库存', note=None),
                   dict(store='传祺店', month=D(2026, 3, 15), amt=1, src='系统库存', note='测试：同一个月登记两行', _x=True)]

    # ---------------------------------------------------------------- 返利登记
    def _fl(self):
        for x in self.xs:
            if x['k'] == 1 and not x.get('_x') and x['car']['demo_date'] is None:
                self.fl.append(dict(date=x['date'], store=None, maker=MAKER[1], item='单车返利', vin=x['vin'], amt=2000, way='现金到账', cdate=None,
                                    camt=None, note=None))
        self.fl += [dict(date=D(2025, 12, 31), store='传祺店', maker=MAKER[0], item='季度返利', vin=None, amt=60000, way='抵货款', cdate=D(2026, 1, 20),
                         camt=60000, note='四季度'),
                    dict(date=D(2026, 3, 31), store='传祺店', maker=MAKER[0], item='季度返利', vin=None, amt=45000, way=None, cdate=None, camt=None,
                         note='一季度（还没兑现）'),
                    dict(date=D(2026, 1, 31), store=None, maker=MAKER[2], item='年度返利', vin=None, amt=30000, way='现金到账', cdate=None, camt=None,
                         note='公共：按比例分'),
                    dict(date=D(2026, 2, 28), store='埃安店', maker=MAKER[1], item='单车返利', vin=None, amt=-1000, way=None, cdate=None, camt=None,
                         note='调减')]
        self.fl.sort(key=lambda f: f['date'])

    # ---------------------------------------------------------------- 运营费用
    def _fy(self):
        for (y, m) in MONTHS:
            d = eom(D(y, m, 1))
            for k in range(3):
                self.fy.append(dict(date=d, store=ST[k], cat='销售人员工资', party='员工工资', person=None, memo=f'{m}月销售工资', amt=WAGE_S[k]))
                self.fy.append(dict(date=d, store=ST[k], cat='售后人员工资', party='员工工资', person=None, memo=f'{m}月售后工资', amt=WAGE_A[k]))
            self.fy.append(dict(date=d, store='公共', cat='管理人员工资', party='员工工资', person=None, memo=f'{m}月管理人员工资', amt=WAGE_M))
            self.fy.append(dict(date=d, store='公共', cat='房租', party='房东陈', person=None, memo=f'{m}月房租', amt=RENT))
        self.fy += [dict(date=D(2025, 12, 31), store='传祺店', cat='广告宣传费', party='新视界广告', person='王强', memo='12月广告', amt=20000),
                    dict(date=D(2026, 1, 31), store='埃安店', cat='其他收入', party='城投公司', person=None, memo='场地出租', amt=5000),
                    dict(date=D(2026, 2, 28), store='红旗店', cat='售后外包服务费', party='永盛钣喷', person=None, memo='外包', amt=8000),
                    dict(date=D(2026, 2, 10), store='传祺店', cat='办公费', party=None, person=None, memo='测试：没填往来单位', amt=900, _x=True)]
        self.fy.sort(key=lambda f: f['date'])

    # ---------------------------------------------------------------- 资金台帐
    def z(self, date, store, acct, cat, inc=None, out=None, party=None, vin=None, memo=None, peer=None, peer_st=None, _x=False, o=0):
        if date > END:
            return
        self.zj.append(dict(date=date, store=store, acct=acct, cat=cat, party=party, vin=vin, handler=None, memo=memo, inc=inc, out=out, peer=peer,
                            peer_st=peer_st, doc=None, note=None, _x=_x, _o=o))

    def _zj(self):
        z = self.z
        pt_rev = lambda vin: sum(p['rev'] or 0 for p in self.pt if p['vin'] == vin and not p.get('_x'))
        # 车款：付厂家（现款全付，融资的付差额），附加成本付给物流
        for c in self.vh:
            if c.get('_x') or c['date'] < OPEN:
                continue
            k = c['k']
            pay = c['price'] - (c['fin_amt'] or 0) + (c['extra'] or 0 if not c['extra_to'] else 0)
            if pay:
                z(c['date'], ST[k], '基本户', '付厂家车款', out=pay, party=MAKER[k], memo=f'{c["model"]} 车款')
        for k in range(3):
            for (y, m) in MONTHS:
                fee = sum(c['extra'] for c in self.vh if c['k'] == k and c['extra_to'] == '远航物流' and ymi(c['date']) == y * 100 + m and not c.get('_x'))
                if fee:
                    z(D(y, m, 25), ST[k], '基本户', '付供应商款', out=fee, party='远航物流', memo='运费')
        # 开账时欠厂家的车款：10、11 月各付一半
        for k, amt in ((0, 600000), (1, 350000)):
            z(D(2025, 10, 9), ST[k], '基本户', '付厂家车款', out=amt / 2, party=MAKER[k], memo='开账前欠的车款')
            z(D(2025, 11, 9), ST[k], '基本户', '付厂家车款', out=amt / 2, party=MAKER[k], memo='开账前欠的车款')
        # 收车款：定金（微信）、尾款（基本户）、按揭放款（金融机构）；批发、大客户一半当时、一半一个月后；还融资
        for x in self.xs:
            if x.get('_x'):
                continue
            k, d, v, c = x['k'], x['date'], x['vin'], x['car']
            if x['payer']:
                z(d, ST[k], '基本户', '收客户款', inc=x['price'] / 2, party=x['payer'], vin=v, memo='车款一半')
                z(add_days(d, 30), ST[k], '基本户', '收客户款', inc=x['price'] / 2, party=x['payer'], vin=v, memo='车款另一半')
            else:
                dep = 5000
                z(max(OPEN, add_days(d, -10)), ST[k], '微信', '收客户款', inc=dep, party='零售客户', vin=v, memo='定金')
                rest = x['price'] - (x['loan'] or 0) - dep + pt_rev(v)
                last = d >= D(2026, 3, 17)
                z(d, ST[k], '基本户', '收客户款', inc=rest / 2 if last else rest, party='零售客户', vin=v, memo='首付、尾款、配套')
                if x['loan']:
                    z(add_days(d, 7), ST[k], '基本户', '收客户款', inc=x['loan'], party=x['loan_org'], vin=v, memo='按揭放款')
            if c['fin_amt'] and not c['slow']:
                z(add_days(d, 3), ST[k], '基本户', '归还借款', out=c['fin_amt'], party=c['fin_org'], vin=v, memo='还库存融资')
        # 配套：服务方月底付，保险返佣季度到账
        for k in range(3):
            for (y, m) in MONTHS:
                ym = y * 100 + m
                for vendor in ('上牌代办', '税务局（代收购置税）', '星辉装潢'):
                    amt = sum(p['cost'] or 0 for p in self.pt if p['k'] == k and p['vendor'] == vendor and ymi(p['date']) == ym and not p.get('_x'))
                    if amt:
                        z(eom(D(y, m, 1)), ST[k], '基本户', '付供应商款', out=amt, party=vendor, memo=f'{m}月{vendor}')
            for pay_d, lo, hi in ((D(2025, 12, 28), 202510, 202511), (D(2026, 3, 28), 202512, 202602)):
                for ins in INSURER:
                    amt = sum(p['reb'] or 0 for p in self.pt if p['k'] == k and p['reb_org'] == ins and lo <= ymi(p['date']) <= hi)
                    if amt:
                        z(pay_d, ST[k], '基本户', '收保险金融返佣', inc=amt, party=ins, memo='保险返佣')
        # 售后：散客当月 95% 刷卡，5% 下个月现金；保险理赔下个月 20 号到；厂家索赔两个月后到
        for k in range(3):
            for j, (y, m) in enumerate(MONTHS):
                ym = y * 100 + m
                rows = [s for s in self.sh if s['k'] == k and ymi(s['date']) == ym and s['kind'] != '内部']
                walk = sum(self.sh_total(s) for s in rows if not s['payer'])
                pos = round(walk * 0.95, 2)
                z(D(y, m, 26 + k), ST[k], 'POS机', '收客户款', inc=pos, party='售后散客', memo=f'{m}月售后刷卡')
                nxt = D(y + m // 12, m % 12 + 1, 5)
                z(nxt, ST[k], f'现金-{ST[k]}', '收客户款', inc=round(walk - pos, 2), party='售后散客', memo=f'{m}月售后现金')
                for s in rows:
                    if s['payer'] in INSURER:
                        z(D(y + m // 12, m % 12 + 1, 20), ST[k], '基本户', '收客户款', inc=self.sh_total(s), party=s['payer'], memo=f'{m}月理赔')
                    elif s['payer'] in MAKER and j <= 3:
                        mm = m + 2
                        z(D(y + (mm - 1) // 12, (mm - 1) % 12 + 1, 15), ST[k], '基本户', '收客户款', inc=self.sh_total(s), party=s['payer'],
                          memo=f'{m}月保修索赔')
                # POS、微信、现金每月底转到基本户
                pos_in = pos
                wx_in = sum(zz['inc'] or 0 for zz in self.zj if zz['acct'] == '微信' and zz['store'] == ST[k] and ymi(zz['date']) == ym)
                cash_in = sum(zz['inc'] or 0 for zz in self.zj if zz['acct'] == f'现金-{ST[k]}' and zz['store'] == ST[k] and ymi(zz['date']) == ym
                              and zz['cat'] == '收客户款')
                last = eom(D(y, m, 1))
                z(last, ST[k], 'POS机', '内部转账', out=pos_in, peer='基本户', memo='POS 结算', o=9)
                if wx_in:
                    z(last, ST[k], '微信', '内部转账', out=wx_in, peer='基本户', memo='微信提现', o=9)
                if cash_in:
                    z(last, ST[k], f'现金-{ST[k]}', '内部转账', out=cash_in, peer='基本户', memo='现金存银行', o=9)
        # 配件：骏达下个月 10 号付，原厂件跟车款一起月底付
        for p in self.pj:
            if p.get('_x'):
                continue
            d = p['date']
            if p['vendor'] == '骏达配件':
                z(D(d.year + d.month // 12, d.month % 12 + 1, 10), p['store'], '基本户', '付供应商款', out=p['amt'], party='骏达配件', memo='配件款')
            else:
                z(eom(d), p['store'], '基本户', '付厂家车款', out=p['amt'], party=p['vendor'], memo='原厂配件款')
        # 返利现金到账
        z(D(2025, 11, 15), '传祺店', '基本户', '收厂家返利', inc=30000, party=MAKER[0], memo='开账前的返利')
        for pay_d, lo, hi in ((D(2025, 12, 25), 202510, 202511), (D(2026, 3, 25), 202512, 202602)):
            amt = sum(f['amt'] for f in self.fl if f['maker'] == MAKER[1] and f['vin'] and lo <= ymi(f['date']) <= hi)
            z(pay_d, '埃安店', '基本户', '收厂家返利', inc=amt, party=MAKER[1], memo='单车返利')
        z(D(2026, 3, 10), None, '基本户', '收厂家返利', inc=30000, party=MAKER[2], memo='年度返利（公共）')
        # 工资（下个月 10 号发）、房租（季度末付）
        for k in range(3):
            z(D(2025, 10, 10), ST[k], '基本户', '发工资', out=WAGE_S[k] + WAGE_A[k], party='员工工资', memo='9月工资')
        for (y, m) in MONTHS:
            nxt = D(y + m // 12, m % 12 + 1, 10)
            for k in range(3):
                z(nxt, ST[k], '基本户', '发工资', out=WAGE_S[k] + WAGE_A[k], party='员工工资', memo=f'{m}月工资')
            z(nxt, '公共', '一般户', '发工资', out=WAGE_M, party='员工工资', memo=f'{m}月管理人员工资')
        z(D(2025, 12, 31), '公共', '基本户', '付供应商款', out=RENT * 3, party='房东陈', memo='四季度房租', o=5)
        z(D(2026, 3, 31), '公共', '基本户', '付供应商款', out=RENT * 3, party='房东陈', memo='一季度房租', o=5)
        z(D(2026, 1, 20), '传祺店', '一般户', '付供应商款', out=20000, party='新视界广告', memo='12月广告')
        z(D(2026, 2, 10), '埃安店', '基本户', '收客户款', inc=5000, party='城投公司', memo='场地出租')
        # 每月费用
        for j, (y, m) in enumerate(MONTHS):
            last = eom(D(y, m, 1))
            z(D(y, m, 15), '公共', '基本户', '社保公积金', out=12000, memo='社保')
            z(D(y, m, 20), '公共', '一般户', '水电费', out=8000, memo='水电')
            z(D(y, m, 21), '公共', '一般户', '办公费', out=3000, memo='办公用品')
            z(D(y, m, 25), '公共', '基本户', '银行手续费', out=150, memo='手续费')
            z(D(y, m, 25), '公共', '基本户', '利息收入', inc=200, memo='活期利息')
            for k in range(3):
                z(D(y, m, 15), ST[k], '基本户', '税费', out=(8000, 5000, 7000)[k], memo='增值税附加')
                z(last, ST[k], 'POS机', '刷卡手续费', out=(300, 200, 250)[k], memo='POS 手续费')
                z(D(y, m, 28), ST[k], '基本户', '库存融资利息', out=(3500, 800, 2500)[k], memo='融资利息')
            if j >= 2:
                z(D(y, m, 28), '红旗店', '基本户', '借款利息', out=2000, memo='借款利息')
                z(D(y, m, 16), '埃安店', '现金-埃安店', '试驾车费用', out=800, memo='试驾车油费')
        z(D(2025, 11, 18), '传祺店', '张经理代付', '业务招待费', out=3000, memo='张经理先垫')
        z(D(2025, 12, 5), '传祺店', '基本户', '内部转账', out=3000, peer='张经理代付', memo='还张经理垫的钱')
        z(D(2026, 1, 12), '埃安店', '现金-埃安店', '差旅费', out=2600, memo='差旅')
        z(D(2026, 3, 8), '红旗店', '基本户', '车展活动费', out=18000, memo='车展')
        z(D(2026, 1, 25), '公共', '一般户', '广告宣传费', out=15000, memo='联合广告（传祺、埃安）')
        z(D(2026, 2, 10), '传祺店', '基本户', '新车运输整备费', out=3000, memo='整备')
        z(D(2026, 2, 15), '公共', '一般户', '维修费', out=4000, memo='展厅维修')
        z(D(2025, 11, 20), '红旗店', '基本户', '售后工具耗材', out=6000, memo='工具')
        for k, amt in enumerate((12000, 8000, 10000)):
            z(D(2026, 1, 15), ST[k], '基本户', '销售提成奖金', out=amt, memo='年终提成')
        z(D(2026, 2, 26), '埃安店', '现金-埃安店', '废品收入', inc=800, memo='废品')
        z(D(2025, 12, 12), '红旗店', '微信', '其他收入', inc=1500, memo='其他')
        z(D(2026, 1, 5), '公共', '一般户', '杂项', out=1200, memo='杂项')
        # 借款、股东、押金、借支、资产
        z(D(2025, 11, 15), '红旗店', '基本户', '借入款', inc=500000, party='工商银行', memo='流动资金借款')
        z(D(2026, 2, 15), '红旗店', '基本户', '归还借款', out=200000, party='工商银行', memo='还借款')
        z(D(2025, 12, 1), '公共', '一般户', '股东投入', inc=350000, memo='股东增资')
        z(D(2026, 3, 20), '红旗店', '基本户', '分红/股东取款', out=50000, memo='股东取款')
        z(D(2025, 10, 12), '埃安店', '基本户', '押金保证金', out=50000, party=MAKER[1], memo='厂家保证金')
        z(D(2025, 11, 5), '传祺店', '现金-传祺店', '员工借支', out=5000, party='员工李四', memo='借支')
        z(D(2026, 1, 10), '传祺店', '现金-传祺店', '员工借支', inc=5000, party='员工李四', memo='还借支')
        z(D(2025, 11, 12), '埃安店', '基本户', '购置资产', out=50000, memo='举升机首付')
        z(D(2026, 1, 8), '埃安店', '基本户', '购置资产', out=30000, memo='举升机尾款')
        z(D(2025, 12, 5), '公共', '一般户', '购置资产', out=120000, memo='形象墙改造')
        z(D(2026, 1, 20), '传祺店', '现金-传祺店', '资产处置收款', inc=12000, memo='卖旧拖车')
        z(D(2025, 10, 20), '红旗店', '基本户', '内部转账', out=100000, peer='承兑保证金', memo='承兑保证金')
        z(D(2026, 2, 10), '埃安店', '一般户', '内部转账', out=20000, peer='一般户', peer_st='传祺店', memo='埃安店还传祺店')
        # 填错的
        z(D(2026, 1, 18), '红旗店', '现金-红旗店', None, out=500, memo='测试：没选类别', _x=True)
        z(D(2026, 2, 22), '埃安店', '基本户', '收客户款', inc=3000, party='不认识的客户', memo='测试：往来单位不在表里', _x=True)
        z(D(2025, 12, 28), '传祺店', '一般户', '内部转账', out=10000, memo='测试：内部转账没填对方账户', _x=True)


GD_ROWS = [  # 编号, 门店, 名称, 类别, 购置日期, 原值, 净残值率, 年限, 开账前已提, 处置日期, 处置价款
    ('GD01', '公共', '办公电脑服务器', '电子设备', D(2024, 5, 10), 120000, 0.05, 5, None, None, None),
    ('GD02', '埃安店', '四柱举升机', '维修设备', D(2025, 11, 10), 80000, 0.05, 10, None, None, None),
    ('GD03', '传祺店', '旧拖车', '车辆', D(2022, 3, 1), 60000, 0.05, 4, None, D(2026, 1, 15), 15000),
    ('GD04', '红旗店', '展厅灯光音响', '展厅设备', D(2025, 6, 20), 90000, 0.05, 5, 6000, None, None)]
TX_ROWS = [  # 编号, 门店, 名称, 原值, 开始摊销月份, 月数, 开账前已摊
    ('TX01', '红旗店', '展厅装修', 360000, D(2025, 6, 1), 36, None), ('TX02', '公共', '形象墙改造', 120000, D(2025, 12, 1), 24, None)]

G = None


def gen():
    global G
    if G is None:
        G = Gen()
    return G


def keep(rows, clean):
    return [r for r in rows if not (clean and (r.get('_x') if isinstance(r, dict) else r[-1] == X))]


def strip(r):
    return r[:-1] if r and r[-1] == X else r


def fin_val(v):
    """期初往来 融资借款: 'FIN0' = the 开账前 financing of 传祺店 cars, 'FIN2' = 红旗店 承兑"""
    g = gen()
    if v == 'FIN0':
        return sum(c['fin_amt'] for c in g.vh if c['k'] == 0 and c['date'] < OPEN and c['fin_amt'] and not c.get('_x'))
    if v == 'FIN2':
        return sum(c['fin_amt'] for c in g.vh if c['k'] == 2 and c['date'] < OPEN and c['fin_amt'] and not c.get('_x'))
    return v


def fill_entry(wb, clean=False):
    g = gen()
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = '测试汽车销售服务有限公司'
    jc[f'B{SET["open"]}'] = OPEN
    jc[f'B{SET["maker"]}'] = '测试'
    for k in range(3):
        r = ST0 + k
        put(jc, r, [STc['inv0'], STc['ratio']], [INV0[k], RATIO[k]])
    for i, (n, t, note) in enumerate(ACC_EXTRA):
        put(jc, ACC0 + len(PRE_ACC) + i, [ACCc['name'], ACCc['type'], ACCc['note']], [n, t, note])
    for r in range(ACC0, ACC1 + 1):
        n = jc[f'{ACCc["name"]}{r}'].value
        if n in ACC_OPEN:
            put(jc, r, [ACCc['o1'], ACCc['o2'], ACCc['o3']], list(ACC_OPEN[n]))
    lb = wb[LB]
    for i, c in enumerate(CAT_EXTRA):
        put(lb, R0 + len(PRE_CAT) + i, 'ABCDEI', [c[0], c[1], c[2], c[3], c[4], c[5]])
    for r in range(R0, LB1 + 1):
        if lb[f'A{r}'].value in CAT_W:
            put(lb, r, 'FGH', list(CAT_W[lb[f'A{r}'].value]))
    wl = wb[WL]
    for i, p in enumerate(PARTY_EXTRA):
        put(wl, R0 + len(PRE_PARTIES) + i, 'ABCG', list(p))
    for r in range(R0, WL1 + 1):
        if wl[f'A{r}'].value in PARTY_DAYS:
            wl[f'F{r}'] = PARTY_DAYS[wl[f'A{r}'].value]
    qw = wb[QW]
    for i, q in enumerate(keep(QW_ROWS, clean)):
        q = strip(q)
        put(qw, R0 + i, 'ABCDEF', [q[0], q[1], q[2], q[3], q[4], fin_val(q[5])])
    qc = wb[QC]
    for i, (item, side) in enumerate(QC_ITEMS):
        if item in QC_VALS:
            put(qc, QC0 + i, 'CDE', list(QC_VALS[item]))
    cols = lambda C, keys: [C[k] for k in keys]
    vk = ['date', 'store', 'model', 'spec', 'vin', 'no2', 'maker', 'price', 'extra', 'extra_to', 'fund', 'fin_org', 'fin_amt', 'fin_date', 'due',
          'rate', 'demo_date', 'note']
    for i, c in enumerate(keep(g.vh, clean)):
        put(wb[VH], R0 + i, cols(VHc, vk), [c[k] for k in vk])
    xk = ['date', 'vin', 'cust', 'payer', 'kind', 'staff', 'price', 'loan', 'loan_org', 'note']
    for i, x in enumerate(keep(g.xs, clean)):
        put(wb[XS], R0 + i, cols(XSc, xk), [x[k] for k in xk])
    pk = ['date', 'store', 'vin', 'cust', 'payer', 'item', 'desc', 'rev', 'cost', 'src', 'vendor', 'reb', 'reb_org', 'note']
    for i, p in enumerate(keep(g.pt, clean)):
        put(wb[PT], R0 + i, cols(PTc, pk), [p.get(k) for k in pk])
    sk = ['date', 'store', 'no', 'plate', 'vin', 'cust', 'payer', 'kind', 'cnt', 'labor', 'parts', 'other', 'disc', 'pcost', 'ocost', 'vendor', 'staff', 'note']
    for i, s in enumerate(keep(g.sh, clean)):
        put(wb[SH], R0 + i, cols(SHc, sk), [s[k] for k in sk])
    jk = ['date', 'store', 'vendor', 'doc', 'kind', 'amt', 'note']
    for i, p in enumerate(keep(g.pj, clean)):
        put(wb[PJ], R0 + i, cols(PJc, jk), [p[k] for k in jk])
    dk = ['store', 'month', 'amt', 'src', 'note']
    for i, p in enumerate(keep(g.pd, clean)):
        put(wb[PD], R0 + i, cols(PDc, dk), [p[k] for k in dk])
    fk = ['date', 'store', 'maker', 'item', 'vin', 'amt', 'way', 'cdate', 'camt', 'note']
    for i, f in enumerate(keep(g.fl, clean)):
        put(wb[FL], R0 + i, cols(FLc, fk), [f[k] for k in fk])
    yk = ['date', 'store', 'cat', 'party', 'person', 'memo', 'amt']
    for i, f in enumerate(keep(g.fy, clean)):
        put(wb[FY], R0 + i, cols(FYc, yk), [f[k] for k in yk])
    zk = ['date', 'store', 'acct', 'cat', 'party', 'vin', 'handler', 'memo', 'inc', 'out', 'peer', 'peer_st', 'doc', 'note']
    for i, z in enumerate(keep(g.zj, clean)):
        put(wb[ZJ], R0 + i, cols(ZJc, zk), [z[k] for k in zk])
    for sheet, rows, cs in ((GD, GD_ROWS, 'ABCDEFGHIJK'), (TX, TX_ROWS, 'ABCDEFG')):
        for i, row in enumerate(rows):
            put(wb[sheet], R0 + i, cs, list(row))


VIEW = {'y': 2026, 'm': 3, 'store': '合计', 'dc': (None, None), 'det': '人保财险', 'cx': {}}


def fill_report(wb):
    wb[HOME]['B4'] = VIEW['y']
    wb[HOME]['D4'] = VIEW['m']
    wb[HOME]['F4'] = VIEW['store']
    a, b = VIEW['dc']
    if a is not None:
        wb[DCH]['C3'] = a
    if b is not None:
        wb[DCH]['E3'] = b
    if VIEW.get('det'):
        wb[WDV][f'F{ROWS["wdv_det_sel"]}'] = VIEW['det']
    for ref_, v in VIEW['cx'].items():
        wb[CXQ][ref_] = v


# ============================================================================= independent model
CATS = [(c[0], c[1], c[2], c[3], c[4]) for c in PRE_CAT + CAT_EXTRA]
CAT_TYPE = {c[0]: (c[1] if c[1] in LB_TYPES else '待查') for c in CATS}
CF_NAMES = [x[1] for x in CF_ITEMS]
OPEN_MI = mi(OPEN)
OPEN_YM = ymi(OPEN)
PARTIES = [(p[0], p[1]) for p in PRE_PARTIES] + [(p[0], p[1]) for p in PARTY_EXTRA]
PARTY_NAMES = [p[0] for p in PARTIES]
PARTY_KIND = dict(PARTIES)
MODEL_BRAND = {m: b for b, m, e in MODELS}
BRAND_MAKER = {b: m for b, m, n in BRANDS}
FAR = 99999


def cat_grp(c):
    """利润表归属 used: 费用 → group (管理费用 when not chosen), 收入 → 收入"""
    t = CAT_TYPE.get(c[0])
    if t == '费用':
        return c[2] if c[2] in EXP_GROUPS else '管理费用'
    return '收入' if t == '收入' else ''


def cat_dept(c):
    return (c[3] if c[3] in DEPTS else '公共') if CAT_TYPE.get(c[0]) in ('费用', '收入') else ''


def cat_cf(name):
    c = next((c for c in CATS if c[0] == name), None)
    if c is None or CAT_TYPE[name] == '待查':
        return 0
    if c[4] in CF_NAMES:
        return CF_NAMES.index(c[4]) + 1
    return CF_BY_TYPE.get(CAT_TYPE[name], 0)


def cat_w(cat):
    w = CAT_W.get(cat)
    return [x / sum(w) for x in w] if w and sum(w) > 0 else list(W)


def onehot(k):
    return [1.0 if j == k else 0.0 for j in range(3)]


def share(store, w=None):
    return onehot(ST.index(store)) if store in ST else list(w or W)


def roundup0(x):
    """Excel ROUNDUP(x, 0)"""
    return math.ceil(x) if x >= 0 else -math.ceil(-x)


class Model:
    def __init__(self, clean, y, m, sel, dc=(None, None), cx=None, det=None):
        self.clean, self.y, self.m, self.sel = clean, y, m, sel
        self.ym = y * 100 + m
        self.mi = y * 12 + m - 1
        self.y0 = y * 100 + 1                                  # 年初月
        self.pt_mi = max(y * 12 - 1, OPEN_MI - 1)              # 年初点
        self.pt_ym = (self.pt_mi // 12) * 100 + self.pt_mi % 12 + 1
        self.mend = eom(D(y, m, 1))
        self.sel_k = ST.index(sel) if sel in ST else None
        self.dc, self.cx, self.det = dc, cx or {}, det
        g = gen()
        self.g = g
        self.qw = [strip(q) for q in keep(QW_ROWS, clean)]
        self.qw = [(q[0], q[1], q[2] or 0, q[3] or 0, q[4] or 0, fin_val(q[5]) or 0) for q in self.qw]
        self._zj_first()
        self._vh()
        self._xs()
        self._pt()
        self._vh_after()
        self._sh()
        self._pj_pd()
        self._fl()
        self._fy()
        self._zj()
        self._vh_zj()
        self._assets()
        self._inventory()
        self._pl_cache = {}

    def sel_sum(self, fn):
        return fn(self.sel_k) if self.sel_k is not None else sum(fn(k) for k in range(3))

    # ---------------------------------------------------------------- 车辆台账
    def _zj_first(self):
        self.zj_rows = keep(self.g.zj, self.clean)

    def _vh(self):
        self.vh = []
        seen = set()
        for c in keep(self.g.vh, self.clean):
            v = dict(c)
            v['st_i'] = ST.index(c['store']) + 1 if c['store'] in ST else 0
            v['brand'] = MODEL_BRAND.get(c['model'], '')
            v['cost'] = (c['price'] or 0) + (c['extra'] or 0) if c['vin'] else 0
            v['maker_u'] = c['maker'] or BRAND_MAKER.get(v['brand'], '')
            v['extra_u'] = c['extra_to'] or v['maker_u']
            v['ok'] = (isinstance(c['date'], D) and v['st_i'] > 0 and bool(c['vin']) and c['vin'] not in seen and v['brand'] != ''
                       and (c['price'] or 0) > 0 and v['maker_u'] in PARTY_NAMES and (not c['extra'] or v['extra_u'] in PARTY_NAMES)
                       and (not c['fin_amt'] or c['fin_org'] in PARTY_NAMES) and (c['demo_date'] is None or c['demo_date'] >= c['date']))
            seen.add(c['vin'])
            v['ym'] = ymi(c['date'])
            v['fin_d'] = (c['fin_date'] or c['date']) if c['fin_amt'] else None
            v['fin_ym'] = ymi(v['fin_d']) if v['fin_d'] else 0
            v['demo_ym'] = ymi(c['demo_date']) if c['demo_date'] else 0
            v['demo_mi'] = mi(c['demo_date']) if c['demo_date'] else 0
            v['post'] = v['ok'] and c['date'] >= OPEN
            v['fpost'] = v['ok'] and bool(c['fin_amt']) and v['fin_d'] is not None and v['fin_d'] >= OPEN
            v['dmdep'] = 0.0 if not v['demo_mi'] else xr(v['cost'] * (1 - DEMO_R) / DEMO_M)
            v['dbase'] = (0.0 if not v['demo_mi'] or v['demo_mi'] >= OPEN_MI else
                          min(v['cost'] * (1 - DEMO_R), v['dmdep'] * max(0, OPEN_MI - v['demo_mi'] - 1)))
            self.vh.append(v)
        self.vh_by_vin = {}
        for v in self.vh:
            self.vh_by_vin.setdefault(v['vin'], v)

    def _xs(self):
        self.xs = []
        seen = set()
        for x in keep(self.g.xs, self.clean):
            s = dict(x)
            v = self.vh_by_vin.get(x['vin'])
            s['v'] = v
            s['store'] = v['store'] if v else ''
            s['brand'] = v['brand'] if v else ''
            s['model'] = v['model'] if v else ''
            s['cost'] = v['cost'] if v else 0
            s['demo'] = bool(v and v['demo_date'] and x['date'] and v['demo_date'] < x['date'])
            s['payer_u'] = x['payer'] or RETAIL
            ok = (v is not None and isinstance(x['date'], D) and x['date'] >= OPEN and x['vin'] not in seen and (x['price'] or 0) > 0
                  and s['payer_u'] in PARTY_NAMES and (x['loan'] or 0) <= (x['price'] or 0) and (not x['loan'] or x['loan_org'] in PARTY_NAMES))
            seen.add(x['vin'])
            s['ok'] = bool(ok and v['ok'] and x['date'] >= v['date'])
            s['ym'] = ymi(x['date'])
            s['newsale'] = s['ok'] and not s['demo']
            s['gp'] = (x['price'] - s['cost']) if s['newsale'] else 0.0
            self.xs.append(s)
        self.sale_of = {}
        for s in self.xs:
            if s['ok']:
                self.sale_of.setdefault(s['vin'], s)

    def _vh_after(self):
        """sale data, 试驾车 depreciation schedule, 配套 per car (needs XS and PT)"""
        for v in self.vh:
            s = self.sale_of.get(v['vin']) if v['vin'] else None
            v['sale'] = s
            v['sale_date'] = s['date'] if s else None
            v['sym'] = ymi(v['sale_date']) if s else 0
            v['sale_mi'] = mi(v['sale_date']) if s else FAR
            v['sprice'] = s['price'] if s else 0
            v['is_demo'] = v['ok'] and v['demo_mi'] > 0 and (s is None or v['demo_date'] < v['sale_date'])
            cap = v['cost'] * (1 - DEMO_R)
            v['dm_s0'] = max(v['demo_mi'] + 1, OPEN_MI) if v['is_demo'] else 0
            v['dm_n'] = (max(0, roundup0(round((cap - v['dbase']) / v['dmdep'], 6) - 0.01)) if v['is_demo'] and v['dmdep'] > 0 else 0)
            v['dm_last'] = v['dm_s0'] + v['dm_n'] - 1 if v['dm_n'] else 0
            v['dm_adj'] = xr(cap - v['dbase'] - v['dmdep'] * v['dm_n']) if v['dm_n'] else 0.0
            v['dm_end'] = min(v['dm_last'], v['sale_mi']) if v['dm_n'] else 0
            acc_sale = self.demo_acc(v, v['sale_mi']) if v['is_demo'] else 0.0
            v['demo_pl'] = (v['sprice'] - (v['cost'] - acc_sale)) if v['is_demo'] and s else 0.0
            v['open'] = v['ok'] and v['date'] < OPEN and (v['sale_date'] is None or v['sale_date'] >= OPEN)
            v['pt_rev'] = sum(p['rev'] for p in self.pt if p['vin'] == v['vin'] and p['ok']) if v['vin'] else 0
            v['pt_cost'] = sum(p['cost'] for p in self.pt if p['vin'] == v['vin'] and p['ok']) if v['vin'] else 0
            v['pt_reb'] = sum(p['reb'] for p in self.pt if p['vin'] == v['vin'] and p['ok']) if v['vin'] else 0
        for s in self.xs:
            v = s['v']
            s['fl'] = 0.0
            s['ptgp'] = (v['pt_rev'] + v['pt_reb'] - v['pt_cost']) if s['newsale'] else 0.0

    @staticmethod
    def demo_acc(v, X):
        """accumulated 试驾车 depreciation at month index X (includes 开账前的)"""
        if not v['is_demo']:
            return 0.0
        return (v['dbase'] + v['dmdep'] * max(0, min(X, v['dm_end']) - v['dm_s0'] + 1) * (v['dm_n'] > 0)
                + (v['dm_adj'] if v['dm_n'] > 0 and v['dm_last'] <= X and v['dm_last'] <= v['sale_mi'] else 0))

    @staticmethod
    def demo_dep(v, X):
        if not v['is_demo'] or not v['dm_n']:
            return 0.0
        return ((v['dmdep'] if v['dm_s0'] <= X <= v['dm_end'] else 0) + (v['dm_adj'] if v['dm_last'] == X and v['dm_last'] <= v['sale_mi'] else 0))

    # ---------------------------------------------------------------- 配套、售后、配件、返利、运营费用
    def _pt(self):
        self.pt = []
        for p in keep(self.g.pt, self.clean):
            q = dict(p)
            v = self.vh_by_vin.get(p['vin']) if p['vin'] else None
            q['store_u'] = p['store'] or (v['store'] if v else '')
            if p['payer']:
                q['payer_u'] = p['payer']
            elif not p['vin']:
                q['payer_u'] = RETAIL
            else:
                s = self.sale_of.get(p['vin'])
                q['payer_u'] = s['payer_u'] if s else RETAIL
            q['stock'] = p['src'] == '库存'
            q['rev'], q['cost'], q['reb'] = p['rev'] or 0, p['cost'] or 0, p['reb'] or 0
            q['ok'] = (isinstance(p['date'], D) and p['date'] >= OPEN and q['store_u'] in ST and p['item'] in PT_ITEMS
                       and q['rev'] + q['cost'] + q['reb'] != 0 and (q['rev'] == 0 or q['payer_u'] in PARTY_NAMES)
                       and (q['cost'] == 0 or q['stock'] or p['vendor'] in PARTY_NAMES) and (q['reb'] == 0 or p['reb_org'] in PARTY_NAMES)
                       and (not p['vin'] or v is not None))
            q['k'] = ST.index(q['store_u']) if q['store_u'] in ST else None
            q['ym'] = ymi(p['date'])
            self.pt.append(q)

    def _sh(self):
        self.sh = []
        for s in keep(self.g.sh, self.clean):
            q = dict(s)
            q['payer_u'] = s['payer'] or AFTER
            q['inner'] = s['kind'] == '内部'
            q['cnt_u'] = 1 if s['cnt'] is None else s['cnt']
            q['total'] = (s['labor'] or 0) + (s['parts'] or 0) + (s['other'] or 0) - (s['disc'] or 0)
            for f in ('labor', 'parts', 'other', 'disc', 'pcost', 'ocost'):
                q[f] = s[f] or 0
            q['ok'] = (s['date'] >= OPEN and s['store'] in ST and s['kind'] in SH_KINDS and (q['total'] != 0 or q['pcost'] != 0 or q['ocost'] != 0)
                       and (q['inner'] or q['payer_u'] in PARTY_NAMES) and (q['ocost'] == 0 or s['vendor'] in PARTY_NAMES))
            q['k'] = ST.index(s['store'])
            q['ym'] = ymi(s['date'])
            self.sh.append(q)

    def _pj_pd(self):
        self.pj = []
        prev = []
        for p in keep(self.g.pj, self.clean):
            q = dict(p)
            dup = bool(p['doc']) and any(o['vendor'] == p['vendor'] and o['doc'] == p['doc'] and o['amt'] == p['amt'] for o in prev)
            prev.append(p)
            q['ok'] = p['date'] >= OPEN and p['store'] in ST and p['vendor'] in PARTY_NAMES and p['amt'] != 0 and not dup
            q['k'] = ST.index(p['store'])
            q['ym'] = ymi(p['date'])
            self.pj.append(q)
        self.pd = {}
        for p in keep(self.g.pd, self.clean):
            key = (ST.index(p['store']), ymi(p['month']))
            if key not in self.pd:
                self.pd[key] = p['amt']

    def _fl(self):
        self.fl = []
        for f in keep(self.g.fl, self.clean):
            q = dict(f)
            v = self.vh_by_vin.get(f['vin']) if f['vin'] else None
            q['store_u'] = f['store'] or (v['store'] if v else '')
            q['s'] = share(q['store_u'])
            q['ok'] = (f['date'] >= OPEN and f['maker'] in PARTY_NAMES and f['item'] in FL_ITEMS and f['amt'] != 0 and (not f['vin'] or v is not None)
                       and (q['store_u'] in ('', PUB) or q['store_u'] in ST))
            q['cok'] = q['ok'] and f['way'] == '抵货款' and isinstance(f['cdate'], D) and bool(f['camt']) and f['cdate'] >= OPEN
            q['ym'] = ymi(f['date'])
            q['cym'] = ymi(f['cdate']) if q['cok'] else 0
            q['a'] = [f['amt'] * x if q['ok'] else 0.0 for x in q['s']]
            q['c'] = [f['camt'] * x if q['cok'] else 0.0 for x in q['s']]
            self.fl.append(q)
        for v in self.vh:
            v['fl_amt'] = sum(f['amt'] for f in self.fl if f['ok'] and f['vin'] == v['vin']) if v['vin'] else 0
        for s in self.xs:
            s['fl'] = s['v']['fl_amt'] if s['newsale'] else 0.0
            s['comp'] = s['gp'] + s['fl'] + s['ptgp']

    def _fy(self):
        self.fy = []
        for f in keep(self.g.fy, self.clean):
            q = dict(f)
            q['t'] = CAT_TYPE.get(f['cat'], '?') if f['cat'] else ''
            q['ok'] = f['date'] >= OPEN and q['t'] in ('费用', '收入') and f['party'] in PARTY_NAMES
            q['a'] = [f['amt'] * x if q['ok'] else 0.0 for x in share(f['store'], cat_w(f['cat']))]
            q['ym'] = ymi(f['date'])
            self.fy.append(q)

    # ---------------------------------------------------------------- 资金台帐
    def _zj(self):
        self.zj = []
        bal = {a: sum(ACC_OPEN.get(a, (0, 0, 0))) for a in ACC_NAMES}
        for z in self.zj_rows:
            q = dict(z)
            inc, out = z['inc'] or 0, z['out'] or 0
            if not z['acct'] or z['acct'] not in ACC_NAMES:
                t = ''
            elif not z['cat']:
                t = '待查'
            else:
                t = CAT_TYPE.get(z['cat'], '待查')
            q['t'] = t
            q['ym'] = ymi(z['date'])
            q['net'] = (inc - out) if t else 0.0
            v = self.vh_by_vin.get(z['vin']) if z['vin'] else None
            q['st_eff'] = z['store'] or (v['store'] if v else '')
            q['s'] = [0.0] * 3 if not t else share(q['st_eff'], cat_w(z['cat']) if z['cat'] in CAT_TYPE else None)
            q['a'] = [q['net'] * x for x in q['s']]
            q['peer_ok'] = bool(z['peer']) and z['peer'] in ACC_NAMES
            q['pst'] = ST.index(z['peer_st']) + 1 if z['peer_st'] in ST else 0
            sign = 3 if q['net'] >= 0 else 7
            if t in ('', '内部转账'):
                q['cf'] = 0
            elif t == '待查':
                q['cf'] = sign
            else:
                q['cf'] = cat_cf(z['cat']) or sign
            if z['acct'] in bal:
                bal[z['acct']] += inc - out
            if t == '内部转账' and z['peer'] in bal:
                bal[z['peer']] += out - inc
            if z['acct'] in bal:
                q['bal'] = bal[z['acct']]
            q['inc'], q['out'] = inc, out
            self.zj.append(q)
        self.acc_end = bal

    def _vh_zj(self):
        for v in self.vh:
            vin = v['vin']
            v['fin_paid'] = -sum(z['net'] for z in self.zj if vin and z['vin'] == vin and z['t'] == '还款')
            v['fin_left'] = (v['fin_amt'] - v['fin_paid']) if v['fin_amt'] else 0.0
            v['recv'] = sum(z['net'] for z in self.zj if vin and z['vin'] == vin and z['t'] == '收款')

    # ---------------------------------------------------------------- 固定资产、长期待摊
    def _assets(self):
        self.assets = []
        for no, store, name, kind, buy, cost, salv_r, years, pre, disp, disp_amt in GD_ROWS:
            salv = xr(cost * salv_r)
            cap = cost - salv
            mdep = xr(cap / (years * 12))
            O = buy.year * 12 + buy.month
            acq = mi(buy)
            base = 0 if acq >= OPEN_MI else min(cap, pre if pre is not None else (min(OPEN_MI - O, years * 12) * mdep if O < OPEN_MI else 0))
            s0 = max(O, OPEN_MI)
            n = max(0, math.ceil(round((cap - base) / mdep, 6) - 0.01)) if mdep > 0 else 0
            last = s0 + n - 1 if n else 0
            adj = xr(cap - base - mdep * n) if n else 0
            di = mi(disp) if disp else FAR
            end = min(last, di) if n else 0
            cum_disp = 0 if di == FAR else base + mdep * max(0, end - s0 + 1) * (n > 0) + (adj if n > 0 and last <= di else 0)
            self.assets.append(dict(kind=1, no=no, store=store, name=name, cat=kind, buy=buy, cost=cost, mdep=mdep, s0=s0, n=n, last=last, adj=adj,
                                    end=end, di=di, base=base, acq=acq, disp_amt=disp_amt or 0, cum_disp=cum_disp, p=share(store),
                                    act=di >= OPEN_MI, open=acq < OPEN_MI <= di))
        for no, store, name, cost, start, months, pre in TX_ROWS:
            mamt = xr(cost / months)
            J = mi(start)
            base = 0 if J >= OPEN_MI else min(cost, pre if pre is not None else (min(OPEN_MI - J, months) * mamt if J < OPEN_MI else 0))
            s0 = max(J, OPEN_MI)
            n = max(0, math.ceil(round((cost - base) / mamt, 6) - 0.01))
            last = s0 + n - 1 if n else 0
            adj = xr(cost - base - mamt * n) if n else 0
            self.assets.append(dict(kind=2, no=no, store=store, name=name, cat='长期待摊', buy=start, cost=cost, mdep=mamt, s0=s0, n=n, last=last, adj=adj,
                                    end=last, di=FAR, base=base, acq=J, disp_amt=0, cum_disp=0, p=share(store), act=True, open=J < OPEN_MI))

    @staticmethod
    def cum(a, X):
        return a['base'] + a['mdep'] * max(0, min(X, a['end']) - a['s0'] + 1) * (a['n'] > 0) + (a['adj'] if a['n'] > 0 and a['last'] <= X and a['last'] <= a['di'] else 0)

    @staticmethod
    def dep(a, X):
        return ((a['mdep'] if a['n'] > 0 and a['s0'] <= X <= a['end'] else 0) + (a['adj'] if a['n'] > 0 and a['last'] == X and a['last'] <= a['di'] else 0))

    @staticmethod
    def held(a, X):
        return a['act'] and a['acq'] <= X < a['di']

    # ---------------------------------------------------------------- 配件进销存
    def kd_flows(self, k, ym_ok):
        E = sum(p['amt'] for p in self.pj if p['ok'] and p['k'] == k and ym_ok(p['ym']))
        F = sum(s['pcost'] for s in self.sh if s['ok'] and s['k'] == k and ym_ok(s['ym']))
        Gg = sum(p['cost'] for p in self.pt if p['ok'] and p['stock'] and p['k'] == k and ym_ok(p['ym']))
        return E, F, Gg

    def _inventory(self):
        """配件底稿 for the 首页 year: P[k][m] (m = 0 年初 .. 12), Q[k][m] 盘点差异, W[k] 年前盘点差异"""
        self.kP, self.kQ, self.kW, self.kEFG = {}, {}, {}, {}
        for k in range(3):
            regs = [ym for (kk, ym) in self.pd if kk == k and OPEN_YM <= ym < self.y0]
            R = max(regs) if regs else 0
            S = self.pd[(k, R)] if R else INV0[k]
            E, F, Gg = self.kd_flows(k, lambda ym: R < ym < self.y0)
            P0 = S + E - F - Gg
            E, F, Gg = self.kd_flows(k, lambda ym: ym < self.y0)
            self.kW[k] = INV0[k] + E - F - Gg - P0
            P = [P0]
            Q = [0.0]
            efg = [(0, 0, 0)]
            for m in range(1, 13):
                ym = self.y * 100 + m
                if m > self.m:
                    P.append(P[-1])
                    Q.append(0.0)
                    efg.append((0, 0, 0))
                    continue
                E, F, Gg = self.kd_flows(k, lambda x: x == ym)
                K = E - F - Gg
                reg = ym >= OPEN_YM and (k, ym) in self.pd
                P.append(self.pd[(k, ym)] if reg else P[-1] + K)
                Q.append(P[-2] + K - P[-1])
                efg.append((E, F, Gg))
            self.kP[k], self.kQ[k], self.kEFG[k] = P, Q, efg

    # ---------------------------------------------------------------- 利润表（每店每月；ym = None → 年前累计）
    def pl(self, k, ym):
        key = (k, ym)
        if key in self._pl_cache:
            return self._pl_cache[key]
        if ym is None:
            okm = lambda x: 0 < x < self.y0 if isinstance(x, int) else False
            in_m = lambda x: x < self.y0
        else:
            in_m = lambda x: x == ym
        L = {}
        xs = [s for s in self.xs if s['newsale'] and s['store'] == ST[k] and in_m(s['ym'])]
        L['car_rev'] = sum(s['price'] for s in xs)
        L['car_cost'] = sum(s['cost'] for s in xs)
        L['units'] = len(xs)
        pts = [p for p in self.pt if p['ok'] and p['k'] == k and in_m(p['ym'])]
        L['pt_rev'], L['pt_reb'], L['pt_cost'] = sum(p['rev'] for p in pts), sum(p['reb'] for p in pts), sum(p['cost'] for p in pts)
        shs = [s for s in self.sh if s['ok'] and s['k'] == k and in_m(s['ym'])]
        L['sh_rev'] = sum(s['total'] for s in shs if not s['inner'])
        L['sh_cost'] = sum(s['pcost'] + s['ocost'] for s in shs if not s['inner'])
        L['inner'] = sum(s['pcost'] + s['ocost'] for s in shs if s['inner'])
        L['sh_cnt'] = sum(s['cnt_u'] for s in shs if not s['inner'])
        L['rebate'] = sum(f['a'][k] for f in self.fl if in_m(f['ym']) and f['ym'])
        if ym is None:
            L['pj_diff'] = self.kW[k]
        else:
            L['pj_diff'] = self.kQ[k][ym % 100] if ym // 100 == self.y else None
        L['rev'] = L['car_rev'] + L['pt_rev'] + L['pt_reb'] + L['sh_rev']
        L['cost'] = L['car_cost'] - L['rebate'] + L['pt_cost'] + L['sh_cost'] + (L['pj_diff'] or 0)
        L['gross'] = L['rev'] - L['cost']
        L['gp_car'] = L['car_rev'] - L['car_cost'] + L['rebate']
        L['gp_pt'] = L['pt_rev'] + L['pt_reb'] - L['pt_cost']
        L['gp_sh'] = L['sh_rev'] - L['sh_cost'] - (L['pj_diff'] or 0)
        cats = {}
        for z in self.zj:
            if z['t'] in ('费用', '收入') and in_m(z['ym']):
                sign = -1 if z['t'] == '费用' else 1
                cats[z['cat']] = cats.get(z['cat'], 0.0) + sign * z['a'][k]
        for f in self.fy:
            if f['ok'] and in_m(f['ym']):
                cats[f['cat']] = cats.get(f['cat'], 0.0) + f['a'][k]
        L['cats'] = cats
        if ym is None:
            L['demo_dep'] = sum(self.demo_acc(v, self.pt_mi) - v['dbase'] for v in self.vh if v['st_i'] == k + 1 and v['is_demo'])
            L['fa_dep'] = sum(a['p'][k] * (self.cum(a, self.pt_mi) - a['base']) for a in self.assets if a['kind'] == 1 and a['act'])
            L['tx_amort'] = sum(a['p'][k] * (self.cum(a, self.pt_mi) - a['base']) for a in self.assets if a['kind'] == 2 and a['act'])
            L['disp_fa'] = sum(a['p'][k] * (a['disp_amt'] - (a['cost'] - a['cum_disp'])) for a in self.assets
                               if a['kind'] == 1 and a['act'] and a['di'] < FAR and (a['di'] // 12) * 100 + a['di'] % 12 + 1 < self.y0)
            L['disp_demo'] = sum(v['demo_pl'] for v in self.vh if v['st_i'] == k + 1 and 0 < v['sym'] < self.y0)
        else:
            X = (ym // 100) * 12 + ym % 100 - 1
            L['demo_dep'] = sum(self.demo_dep(v, X) for v in self.vh if v['st_i'] == k + 1)
            L['fa_dep'] = sum(a['p'][k] * self.dep(a, X) for a in self.assets if a['kind'] == 1 and a['act'])
            L['tx_amort'] = sum(a['p'][k] * self.dep(a, X) for a in self.assets if a['kind'] == 2 and a['act'])
            L['disp_fa'] = sum(a['p'][k] * (a['disp_amt'] - (a['cost'] - a['cum_disp'])) for a in self.assets
                               if a['kind'] == 1 and a['act'] and a['di'] == X)
            L['disp_demo'] = sum(v['demo_pl'] for v in self.vh if v['st_i'] == k + 1 and v['sym'] == ym)
        grp = {c[0]: cat_grp(c) for c in CATS}
        dept = {c[0]: cat_dept(c) for c in CATS}
        g_sum = lambda g_: sum(v for c, v in cats.items() if grp.get(c) == g_)
        L['exp_s'] = g_sum('销售费用') + L['demo_dep'] + L['inner']
        L['exp_x'] = 0.0
        L['exp_g'] = g_sum('管理费用') + L['fa_dep'] + L['tx_amort']
        L['exp_f'] = g_sum('财务费用')
        L['exp_t'] = g_sum('税金及附加')
        L['opex'] = L['exp_s'] + L['exp_g'] + L['exp_f'] + L['exp_t']
        L['op'] = L['gross'] - L['opex']
        L['inc_x'] = 0.0
        L['other'] = g_sum('收入') + L['disp_fa'] + L['disp_demo']
        L['profit'] = L['op'] + L['other']
        exp_cats = {c: v for c, v in cats.items() if grp.get(c) in EXP_GROUPS}
        L['dept_s'] = sum(v for c, v in exp_cats.items() if dept.get(c) == '销售') + L['demo_dep'] + L['inner']
        L['dept_a'] = sum(v for c, v in exp_cats.items() if dept.get(c) == '售后')
        L['dept_p'] = L['opex'] - L['dept_s'] - L['dept_a']
        self._pl_cache[key] = L
        return L

    def year_pl(self, k, key, upto=None):
        return sum(self.pl(k, self.y * 100 + mm)[key] for mm in range(1, (upto or self.m) + 1))

    # ---------------------------------------------------------------- 往来（每店每单位）
    def party_flows(self, k, cut, p=None, lo=None):
        """h r o l of store k for party p (None = every row) with ym <= cut (and >= lo); returns dict; with lo also dr / cr of h"""
        S = ST[k]
        y = lambda ym: ym <= cut and (lo is None or ym >= lo)
        P = lambda name: p is None or name == p
        plus = (sum(s['price'] - (s['loan'] or 0) for s in self.xs if s['ok'] and s['store'] == S and P(s['payer_u']) and y(s['ym']))
                + sum(s['loan'] or 0 for s in self.xs if s['ok'] and s['store'] == S and P(s['loan_org']) and y(s['ym']) and s['loan'])
                + sum(q['rev'] for q in self.pt if q['ok'] and q['store_u'] == S and P(q['payer_u']) and y(q['ym']))
                + sum(q['total'] for q in self.sh if q['ok'] and not q['inner'] and q['store'] == S and P(q['payer_u']) and y(q['ym']))
                + sum(f['a'][k] for f in self.fy if f['t'] == '收入' and P(f['party']) and y(f['ym']))
                + sum(v['fin_amt'] for v in self.vh if v['fpost'] and v['st_i'] == k + 1 and P(v['maker_u']) and y(v['fin_ym']))
                + sum(f['c'][k] for f in self.fl if P(f['maker']) and y(f['cym'])))
        minus = (sum(v['price'] for v in self.vh if v['post'] and v['st_i'] == k + 1 and P(v['maker_u']) and y(v['ym']))
                 + sum(v['extra'] or 0 for v in self.vh if v['post'] and v['st_i'] == k + 1 and P(v['extra_u']) and y(v['ym']))
                 + sum(q['cost'] for q in self.pt if q['ok'] and not q['stock'] and q['store_u'] == S and P(q['vendor']) and y(q['ym']))
                 + sum(q['ocost'] for q in self.sh if q['ok'] and q['store'] == S and P(q['vendor']) and y(q['ym']))
                 + sum(q['amt'] for q in self.pj if q['ok'] and q['store'] == S and P(q['vendor']) and y(q['ym']))
                 + sum(f['a'][k] for f in self.fy if f['t'] == '费用' and P(f['party']) and y(f['ym'])))
        zs = [z for z in self.zj if z['t'] in ('收款', '付款') and P(z['party']) and y(z['ym'])]
        out = {}
        if lo is not None:
            out['dr'] = plus - sum(z['a'][k] for z in zs if z['a'][k] < 0)
            out['cr'] = minus + sum(z['a'][k] for z in zs if z['a'][k] > 0)
            return out
        qw = [q for q in self.qw if q[0] == S and P(q[1])]
        out['h'] = sum(q[2] for q in qw) + plus - minus - sum(z['a'][k] for z in zs)
        out['r'] = (sum(q[3] for q in qw) + sum(f['a'][k] for f in self.fl if P(f['maker']) and y(f['ym']) and f['ym'])
                    - sum(f['c'][k] for f in self.fl if P(f['maker']) and y(f['cym']))
                    + sum(q['reb'] for q in self.pt if q['ok'] and q['store_u'] == S and P(q['reb_org']) and y(q['ym']))
                    - sum(z['a'][k] for z in self.zj if z['t'] == '收返利返佣' and P(z['party']) and y(z['ym'])))
        out['o'] = sum(q[4] for q in qw) - sum(z['a'][k] for z in self.zj if z['t'] == '往来' and P(z['party']) and y(z['ym']))
        out['l'] = (sum(q[5] for q in qw) + sum(v['fin_amt'] for v in self.vh if v['fpost'] and v['st_i'] == k + 1 and P(v['fin_org']) and y(v['fin_ym']))
                    + sum(z['a'][k] for z in self.zj if z['t'] in ('借入', '还款') and P(z['party']) and y(z['ym'])))
        return out

    def parties(self, k, cut):
        """{party: dict(h r o l)} for every 往来单位 (first occurrence), and the totals of every row (incl. blank / unknown parties)"""
        key = ('pb', k, cut)
        if key not in self._pl_cache:
            self._pl_cache[key] = ({p: self.party_flows(k, cut, p) for p in PARTY_NAMES}, self.party_flows(k, cut))
        return self._pl_cache[key]

    # ---------------------------------------------------------------- 资金
    def acc_bal(self, k, acct, cut):
        o = ACC_OPEN.get(acct, (0, 0, 0))[k]
        v = o + sum(z['a'][k] for z in self.zj if z['acct'] == acct and z['ym'] <= cut)
        v -= sum(z['a'][k] for z in self.zj if z['peer'] == acct and z['t'] == '内部转账' and z['pst'] == 0 and z['ym'] <= cut)
        v -= sum(z['net'] for z in self.zj if z['peer'] == acct and z['t'] == '内部转账' and z['pst'] == k + 1 and z['ym'] <= cut)
        return v

    def interstore(self, k, ok_ym):
        tr = [z for z in self.zj if z['t'] == '内部转账' and ok_ym(z['ym'])]
        return (sum(z['a'][k] for z in tr) - sum(z['a'][k] for z in tr if z['pst'] == 0 and z['peer_ok'])
                - sum(z['net'] for z in tr if z['pst'] == k + 1 and z['peer_ok']))

    # ---------------------------------------------------------------- 资产负债表
    def qc(self, item, k):
        return QC_VALS.get(item, (0, 0, 0))[k]

    def re_open(self, k):
        accs = sum(v[k] for v in ACC_OPEN.values())
        qw = sum(q[2] + q[3] + q[4] - q[5] for q in self.qw if q[0] == ST[k])
        before = lambda v: bool(v['demo_date']) and 0 < v['demo_mi'] < OPEN_MI
        cars = sum(v['cost'] for v in self.vh if v['open'] and v['st_i'] == k + 1 and not before(v))
        demo = sum(v['cost'] - v['dbase'] for v in self.vh if v['open'] and v['st_i'] == k + 1 and before(v))
        fa = sum(a['p'][k] * (a['cost'] - a['base']) for a in self.assets if a['open'])
        dr = sum(self.qc(i, k) for i, s in QC_ITEMS if s == '借') - sum(self.qc(i, k) for i, s in QC_ITEMS if s == '贷')
        return accs + qw + cars + demo + INV0[k] + fa + dr

    def bs(self, k, which):
        """which = 'M' (首页月份月末) or 'A' (年初)"""
        if which == 'M':
            cut, X, vcut = self.ym, self.mi, self.ym
        else:
            cut, X, vcut = self.y0 - 1, self.pt_mi, self.pt_ym
        Z = lambda t: sum(z['a'][k] for z in self.zj if z['t'] == t and z['ym'] <= cut)
        B = {}
        bals = {a: self.acc_bal(k, a, cut) for a in ACC_NAMES}
        B['cash'] = sum(v for a, v in bals.items() if ACC_TYPE[a] != '个人代付')
        B['df_pos'] = sum(v for a, v in bals.items() if ACC_TYPE[a] == '个人代付' and v > 0)
        B['df_neg'] = -sum(v for a, v in bals.items() if ACC_TYPE[a] == '个人代付' and v < 0)
        pb, tot = self.parties(k, cut)
        cls = lambda p: 1 if PARTY_KIND[p] in AR_KINDS else (2 if PARTY_KIND[p] in ('厂家', '供应商', '服务方') else (3 if PARTY_KIND[p] == '员工' else 4))
        for c_ in (1, 2, 3, 4):
            B[f'h{c_}_pos'] = sum(v['h'] for p, v in pb.items() if cls(p) == c_ and v['h'] > 0)
            B[f'h{c_}_neg'] = -sum(v['h'] for p, v in pb.items() if cls(p) == c_ and v['h'] < 0)
        for t in 'rol':
            B[f'{t}_pos'] = sum(v[t] for v in pb.values() if v[t] > 0)
            B[f'{t}_neg'] = -sum(v[t] for v in pb.values() if v[t] < 0)
        u = {t: tot[t] - sum(v[t] for v in pb.values()) for t in 'hrol'}
        stock = lambda v: v['ok'] and v['ym'] <= vcut and (v['sym'] == 0 or v['sym'] > vcut) and (not v['is_demo'] or v['demo_ym'] > vcut)
        demo = lambda v: v['is_demo'] and v['demo_ym'] <= vcut and (v['sym'] == 0 or v['sym'] > vcut)
        B['inv_car'] = sum(v['cost'] for v in self.vh if v['st_i'] == k + 1 and stock(v))
        B['inv_pj'] = self.kP[k][0] if which == 'A' else self.kP[k][self.m]
        B['fa_cost'] = sum(a['p'][k] * a['cost'] for a in self.assets if a['kind'] == 1 and self.held(a, X))
        B['fa_acc'] = sum(a['p'][k] * self.cum(a, X) for a in self.assets if a['kind'] == 1 and self.held(a, X))
        B['demo_cost'] = sum(v['cost'] for v in self.vh if v['st_i'] == k + 1 and demo(v))
        B['demo_acc'] = sum(self.demo_acc(v, X) for v in self.vh if v['st_i'] == k + 1 and demo(v))
        B['tx_net'] = sum(a['p'][k] * (a['cost'] - self.cum(a, X)) for a in self.assets if a['kind'] == 2 and self.held(a, X))
        B['clear'] = sum(a['p'][k] * a['cost'] for a in self.assets if a['act'] and OPEN_MI <= a['acq'] <= X) + Z('资产购置')
        B['disp'] = sum(a['p'][k] * a['disp_amt'] for a in self.assets if a['act'] and a['di'] <= X) - Z('资产处置')
        B['cap'] = self.qc('实收资本', k) + Z('股东投入')
        B['div'] = -Z('分红')
        B['ic'] = (-sum(z['a'][k] for z in self.zj if z['t'] == '内部转账' and z['pst'] > 0 and z['peer_ok'] and z['ym'] <= cut)
                   + sum(z['net'] for z in self.zj if z['t'] == '内部转账' and z['pst'] == k + 1 and z['peer_ok'] and z['ym'] <= cut))
        B['dc_cash'] = -Z('待查')
        B['dc_tr'] = -sum(z['a'][k] for z in self.zj if z['t'] == '内部转账' and not z['peer_ok'] and z['ym'] <= cut)
        B['dc_party'] = u['h'] + u['r'] + u['o'] - u['l']
        B['dc'] = B['dc_cash'] + B['dc_tr'] + B['dc_party']
        for item, key in (('其他应收款', 'qc_or'), ('应付职工薪酬', 'qc_wage'), ('应交税费', 'qc_tax'), ('其他应付款', 'qc_op')):
            B[key] = self.qc(item, k)
        B['re_open'] = self.re_open(k)
        B['re_prev'] = self.pl(k, None)['profit']
        B['re_year'] = self.year_pl(k, 'profit') if which == 'M' else 0.0
        B['re'] = B['re_open'] + B['re_prev'] + B['re_year'] - B['div']
        S = {}
        S['cash'], S['ar'], S['pre'] = B['cash'], B['h1_pos'], B['h2_pos']
        S['or'] = (B['h3_pos'] + B['h4_pos'] + B['r_pos'] + B['o_pos'] + B['l_neg'] + B['df_pos'] + B['qc_or'] + max(0, B['disp']) + max(0, B['dc']))
        S['or_reb'] = B['r_pos']
        S['or_dc'] = max(0, B['dc'])
        S['ic_a'] = max(0, B['ic'])
        S['inv_car'], S['inv_pj'] = B['inv_car'], B['inv_pj']
        S['ca'] = S['cash'] + S['ar'] + S['pre'] + S['or'] + S['ic_a'] + S['inv_car'] + S['inv_pj']
        S['fa_cost'] = B['fa_cost'] + B['demo_cost']
        S['fa_acc'] = B['fa_acc'] + B['demo_acc']
        S['fa_net'] = S['fa_cost'] - S['fa_acc']
        S['demo_net'] = B['demo_cost'] - B['demo_acc']
        S['tx'] = B['tx_net']
        S['fa_pre'] = max(0, -B['clear'])
        S['nca'] = S['fa_net'] + S['tx'] + S['fa_pre']
        S['assets'] = S['ca'] + S['nca']
        S['loan'], S['ap'], S['adv'] = B['l_pos'], B['h2_neg'], B['h1_neg']
        S['wage'] = B['h3_neg'] + B['qc_wage']
        S['tax'] = B['qc_tax']
        S['op'] = B['h4_neg'] + B['r_neg'] + B['o_neg'] + B['df_neg'] + B['qc_op'] + max(0, -B['disp']) + max(0, -B['dc'])
        S['op_dc'] = max(0, -B['dc'])
        S['fa_ap'] = max(0, B['clear'])
        S['ic_l'] = max(0, -B['ic'])
        S['liab'] = sum(S[x] for x in ('loan', 'ap', 'adv', 'wage', 'tax', 'op', 'fa_ap', 'ic_l'))
        S['cap'], S['re'] = B['cap'], B['re']
        S['eq'] = S['cap'] + S['re']
        S['le'] = S['liab'] + S['eq']
        return S, B

    # ---------------------------------------------------------------- 现金流量表
    def cf(self, k, lo, hi):
        rows = [z for z in self.zj if lo <= z['ym'] <= hi]
        out = {f'cf{i}': sum(z['a'][k] for z in rows if z['cf'] == i) for i in range(1, len(CF_ITEMS) + 1)}
        out['inter'] = self.interstore(k, lambda ym: lo <= ym <= hi)
        return out


# ============================================================================= run + compare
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
        if isinstance(want, dict):
            return isinstance(got, dict) and list(got) == list(want) and all(close(norm(got[x]), w, tol) for x, w in want.items())
        return got == want

    def chk(label, got, want, tol=0.011):
        got = norm(got)
        ok = close(got, want, tol)
        res.append(ok)
        if not ok or VERBOSE:
            print(('ok  ' if ok else 'FAIL'), label, got, '' if ok else f'(want {want})')
    return chk


VERBOSE = False
VIEWS = [dict(y=2025, m=12, store='合计', dc=(None, None), det='零售客户', cx={'B4': '收客户款', 'D3': 12}),
         dict(y=2026, m=3, store='埃安店', dc=(1, 3), det='广汽埃安厂家', cx={'B3': '埃安店', 'H3': '基本户'}),
         dict(y=2026, m=2, store='合计', dc=(1, None), det='人保财险', cx={'D4': '员工工资'})]
RED_WANT = {'车型品牌（车型）': 0, '车型品牌（品牌）': 0, '收支类别': 0, '往来单位': 0, '期初往来': 1, '资金台帐': 3, '车辆台账': 1, '销售出库': 2,
            '配套业务': 1, '售后结算': 0, '配件入库': 0, '配件盘点': 1, '返利登记': 0, '运营费用': 1, '固定资产': 0, '长期待摊': 0}


def load_view(recalc, outdir, view, reuse):
    VIEW.update(view)
    path = os.path.join(outdir, f'test83_{view["y"]}_{view["m"]:02d}_{view["store"]}.xlsx')
    if reuse and os.path.exists(path):
        from entry83 import build_entry
        report83.build_report(build_entry(), ext=False)        # fills ROWS (cell positions)
    else:
        from build83 import recalc_merged
        info = recalc_merged(path, recalc, lambda wb: fill_entry(wb, False), fill_report)
        print(f'recalc {view["y"]}-{view["m"]} {view["store"]}:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
              info.get('error_summary') or info.get('raw'))
    return load_workbook(path, data_only=True), Model(False, view['y'], view['m'], view['store'], view['dc'], view['cx'], view['det'])


def pick(d, keys):
    return [d[k] for k in keys]


def check_view(wb, M, chk, view):
    v = lambda sh, ref_: wb[sh][ref_].value
    tag = f'[{M.y}-{M.m} {M.sel}]'
    yms = [M.y * 100 + mm for mm in range(1, M.m + 1)]
    PL = {(k, ym): M.pl(k, ym) for k in range(3) for ym in yms}
    yv = lambda k, key: sum(PL[(k, ym)][key] for ym in yms)
    # ---------------- 利润表
    lr = ROWS['lr']
    for key in lr:
        if key == 'unit_gp':
            continue
        if key.startswith('s_'):
            label = v(LR, f'A{lr[key]}') or ''
            want_m = [PL[(k, M.ym)]['cats'].get(label, 0.0) if label else 0.0 for k in range(3)]
            want_y = [sum(PL[(k, ym)]['cats'].get(label, 0.0) for ym in yms) if label else 0.0 for k in range(3)]
            got = [v(LR, f'{c}{lr[key]}') for c in 'CDEFGHIJ']
            if label or any(abs(x or 0) > 0.005 for x in got):
                chk(f'{tag} 利润表 类别 {label or key}', got, want_m + [sum(want_m)] + want_y + [sum(want_y)])
            continue
        want_m = [PL[(k, M.ym)][key] for k in range(3)]
        want_y = [yv(k, key) for k in range(3)]
        chk(f'{tag} 利润表 {key}', [v(LR, f'{c}{lr[key]}') for c in 'CDEFGHIJ'], want_m + [sum(want_m)] + want_y + [sum(want_y)])
    used = {c for L in PL.values() for c, x in L['cats'].items() if abs(x) > 0.005}
    labels = {v(LR, f'A{lr[k_]}') for k_ in lr if k_.startswith('s_')}
    chk(f'{tag} 利润表 用到的类别都有一行', sorted(used - labels), [])
    ug = []
    for c_, src in (('M', None), ('Y', None)):
        for k in range(3):
            u = PL[(k, M.ym)]['units'] if c_ == 'M' else yv(k, 'units')
            gp = (PL[(k, M.ym)]['gp_car'] + PL[(k, M.ym)]['gp_pt']) if c_ == 'M' else (yv(k, 'gp_car') + yv(k, 'gp_pt'))
            ug.append(gp / u if u else '')
        u = sum(PL[(k, M.ym)]['units'] for k in range(3)) if c_ == 'M' else sum(yv(k, 'units') for k in range(3))
        gp = (sum(PL[(k, M.ym)]['gp_car'] + PL[(k, M.ym)]['gp_pt'] for k in range(3)) if c_ == 'M'
              else sum(yv(k, 'gp_car') + yv(k, 'gp_pt') for k in range(3)))
        ug.append(gp / u if u else '')
    chk(f'{tag} 利润表 单车综合毛利', [v(LR, f'{c}{lr["unit_gp"]}') for c in 'CDEFGHIJ'], ug)
    # ---------------- 月度利润（首页门店）
    mr = ROWS['mr']
    for key in ('rev', 'car_rev', 'cost', 'gross', 'gp_sh', 'exp_s', 'exp_g', 'exp_f', 'opex', 'other', 'profit', 'units', 'sh_cnt', 'pj_diff', 'demo_dep'):
        got = [v(MR, f'{CL(2 + mm)}{mr[key]}') for mm in range(1, 13)] + [v(MR, f'O{mr[key]}')]
        want = [M.sel_sum(lambda k: PL[(k, M.y * 100 + mm)][key]) if mm <= M.m else '' for mm in range(1, 13)]
        chk(f'{tag} 月度利润 {key}', got, want + [sum(x for x in want if x != '')])
    # ---------------- 资产负债表
    bsr, H = ROWS['bs'], ROWS['bs_h']
    SM, BM = zip(*[M.bs(k, 'M') for k in range(3)])
    SA, BA = zip(*[M.bs(k, 'A') for k in range(3)])
    for key, rr in bsr.items():
        for S_, cols in ((SM, 'CDEF'), (SA, 'GHIJ')):
            ic = sum(S_[k]['ic_a'] - S_[k]['ic_l'] for k in range(3))
            if key == 'ic_a':
                tot = max(0, ic)
            elif key == 'ic_l':
                tot = max(0, -ic)
            elif key in ('ca', 'assets'):
                tot = sum(S_[k][key] - S_[k]['ic_a'] for k in range(3)) + max(0, ic)
            elif key in ('liab', 'le'):
                tot = sum(S_[k][key] - S_[k]['ic_l'] for k in range(3)) + max(0, -ic)
            else:
                tot = sum(S_[k][key] for k in range(3))
            chk(f'{tag} 资产负债表 {key} {"期末" if cols == "CDEF" else "年初"}', [v(BSH, f'{c}{rr}') for c in cols], [S_[k][key] for k in range(3)] + [tot])
    ck = ROWS['bs_check']
    chk(f'{tag} 资产负债表 核对（期末、年初）', [v(BSH, f'{c}{ck}') for c in 'CDEFGHIJ'], [0.0] * 8)
    chk(f'{tag} 模型自己平', [round(S_[k]['assets'] - S_[k]['le'], 2) for S_ in (SM, SA) for k in range(3)], [0.0] * 6)
    for key in ('cash', 'df_pos', 'df_neg', 'h1_pos', 'h1_neg', 'h2_pos', 'h2_neg', 'h3_pos', 'h3_neg', 'h4_pos', 'h4_neg', 'r_pos', 'r_neg', 'o_pos',
                'o_neg', 'l_pos', 'l_neg', 'inv_car', 'inv_pj', 'fa_cost', 'fa_acc', 'demo_cost', 'demo_acc', 'tx_net', 'clear', 'disp', 'cap', 'div',
                'ic', 'dc_cash', 'dc_tr', 'dc_party', 'dc', 're_open', 're_prev', 're_year', 're'):
        chk(f'{tag} 资产负债表 计算明细 {key}', [v(BSH, f'{c}{H[key]}') for c in 'MNOPQR'], [BM[k][key] for k in range(3)] + [BA[k][key] for k in range(3)])
    # ---------------- 现金流量表
    cf = ROWS['cf']
    CM = [M.cf(k, M.ym, M.ym) for k in range(3)]
    CY = [M.cf(k, M.y0, M.ym) for k in range(3)]
    for key in [f'cf{i}' for i in range(1, len(CF_ITEMS) + 1)] + ['inter']:
        w_ = [CM[k][key] for k in range(3)]
        y_ = [CY[k][key] for k in range(3)]
        chk(f'{tag} 现金流量表 {key}', [v(CFS, f'{c}{cf[key]}') for c in 'CDEFGHIJ'], w_ + [sum(w_)] + y_ + [sum(y_)])
    prev_ym = M.ym - 1 if M.m > 1 else (M.y - 1) * 100 + 12
    opens_m = [sum(M.acc_bal(k, a, prev_ym) for a in ACC_NAMES) for k in range(3)]
    opens_y = [sum(M.acc_bal(k, a, M.y0 - 1) for a in ACC_NAMES) for k in range(3)]
    ends = [sum(M.acc_bal(k, a, M.ym) for a in ACC_NAMES) for k in range(3)]
    chk(f'{tag} 现金流量表 期初', [v(CFS, f'{c}{cf["open"]}') for c in 'CDEFGHIJ'], opens_m + [sum(opens_m)] + opens_y + [sum(opens_y)])
    chk(f'{tag} 现金流量表 期末', [v(CFS, f'{c}{cf["end"]}') for c in 'CDEFGHIJ'], ends + [sum(ends)] + ends + [sum(ends)])
    chk(f'{tag} 现金流量表 核对', [v(CFS, f'{c}{cf["check"]}') for c in 'CDEFGHIJ'], [0.0] * 8)
    for c_, S_ in zip('CDE', SM):
        chk(f'{tag} 现金流量表 货币资金＝资产负债表 {c_}', v(CFS, f'{c_}{cf["bs_cash"]}'), S_['cash'])
    # ---------------- 单车核算
    dcf, dct = view['dc']
    lo_m = max(1, min(12, int(dcf))) if dcf is not None else M.m
    hi_m = max(1, min(M.m, int(dct))) if dct is not None else M.m
    dc_from, dc_to = M.y * 100 + lo_m, M.y * 100 + hi_m
    rate = []
    for k in range(3):
        u = yv(k, 'units')
        rate.append((yv(k, 'dept_s') + yv(k, 'dept_p') * SALES_R) / u if u else 0.0)
    cars = [c for c in M.vh if c['ok'] and c['sym'] and not c['is_demo'] and (M.sel_k is None or c['st_i'] == M.sel_k + 1)
            and dc_from <= c['sym'] <= dc_to]
    chk(f'{tag} 单车核算 标题', v(DCH, 'A4'), f'门店：{M.sel}　　期间：{M.y}年{lo_m}～{hi_m}月　　共 {len(cars)} 台')
    d0 = ROWS['dc_first']
    got, want = [], []
    for i, c in enumerate(cars):
        rr = d0 + i
        s = c['sale']
        J = c['sprice']
        L = J - c['cost']
        Nn = c['pt_rev'] + c['pt_reb'] - c['pt_cost']
        O = L + c['fl_amt'] + Nn
        P = rate[c['st_i'] - 1]
        Q = O - P
        S = J + c['pt_rev']
        want.append([i + 1, c['sale_date'], c['store'], c['brand'], c['model'], c['vin'], s['cust'] or s['payer_u'], s['staff'] or '',
                     (c['sale_date'] - c['date']).days, J, c['cost'], L, c['fl_amt'], Nn, O, P, Q, J - Q, S, c['recv'], S - c['recv'], c['fin_left']])
        got.append([v(DCH, f'{CL(j)}{rr}') for j in range(1, 23)])
    chk(f'{tag} 单车核算 列表', got, want)
    chk(f'{tag} 单车核算 下一行空', v(DCH, f'A{d0 + len(cars)}'), '')
    tots = [sum(w[j] for w in want) for j in (9, 10, 11, 12, 13, 14, 15, 16, 18, 19, 20, 21)]
    chk(f'{tag} 单车核算 合计', [v(DCH, f'{c}7') for c in 'JKLMNOPQSTUV'], tots)
    # ---------------- 整车库存
    sel = lambda c: M.sel_k is None or c['st_i'] == M.sel_k + 1
    stockM = lambda c: c['ok'] and c['ym'] <= M.ym and (c['sym'] == 0 or c['sym'] > M.ym) and (not c['is_demo'] or c['demo_ym'] > M.ym)
    demoM = lambda c: c['is_demo'] and c['demo_ym'] <= M.ym and (c['sym'] == 0 or c['sym'] > M.ym)
    age = lambda c: (M.mend - c['date']).days
    inst = [c for c in M.vh if stockM(c) and sel(c)]
    for i in range(BR1 - BR0 + 1):
        rr = 6 + i
        b = BRANDS[i][0] if i < len(BRANDS) else ''
        cs = [c for c in inst if c['brand'] == b]
        want = ([b, len(cs), sum(c['cost'] for c in cs), sum(c['fin_left'] for c in cs), sum(1 for c in cs if age(c) > AGE1),
                 sum(1 for c in cs if age(c) > AGE2)] if b else [''] * 6)
        chk(f'{tag} 整车库存 品牌 {b or i}', [v(KCB, f'{c}{rr}') for c in 'BCDEFG'], want)
    t = ROWS['kc_total']
    tot_cost = sum(c['cost'] for c in inst)
    chk(f'{tag} 整车库存 合计', [v(KCB, f'{c}{t}') for c in 'CDEFG'], [len(inst), tot_cost, sum(c['fin_left'] for c in inst),
                                                                  sum(1 for c in inst if age(c) > AGE1), sum(1 for c in inst if age(c) > AGE2)])
    for i, (lo, hi) in enumerate(((0, 30), (31, 60), (61, 90), (91, 180), (181, 99999))):
        cs = [c for c in inst if lo <= age(c) <= hi]
        cost_ = sum(c['cost'] for c in cs)
        chk(f'{tag} 整车库存 库龄 {lo}-{hi}', [v(KCB, f'{c}{ROWS["kc_band0"] + i}') for c in 'CDE'], [len(cs), cost_, cost_ / tot_cost if tot_cost else ''])
    dm = [c for c in M.vh if demoM(c) and sel(c)]
    acc_ = sum(M.demo_acc(c, M.mi) for c in dm)
    chk(f'{tag} 整车库存 试驾车', [v(KCB, f'{c}{ROWS["kc_demo"]}') for c in 'CDEF'], [len(dm), sum(c['cost'] for c in dm), acc_, sum(c['cost'] for c in dm) - acc_])
    k0 = ROWS['kc_first']
    got, want = [], []
    for i, c in enumerate(inst):
        rr = k0 + i
        a_ = age(c)
        due_txt = ''
        if c['fin_left'] > 0.005 and c['due']:
            due_txt = '融资月底前到期；' if c['due'] <= M.mend else (f'融资{DUE}天内到期；' if c['due'] <= add_days(M.mend, DUE) else '')
        age_txt = f'库龄超过{AGE2}天' if a_ > AGE2 else (f'库龄超过{AGE1}天' if a_ > AGE1 else '')
        want.append([i + 1, c['store'], c['brand'], c['model'], c['spec'], c['vin'], c['date'], a_, c['cost'], c['fund'] or '', c['fin_org'] or '',
                     c['fin_amt'] or 0, c['fin_left'], c['due'] or '', due_txt + age_txt])
        got.append([v(KCB, f'{CL(j)}{rr}') for j in range(1, 16)])
    chk(f'{tag} 整车库存 明细', got, want)
    # ---------------- 销售分析
    yr = lambda s: M.y0 <= s['ym'] <= M.ym
    ns = [s for s in M.xs if s['newsale'] and (M.sel_k is None or s['store'] == ST[M.sel_k])]

    def xrow(rows):
        ym_ = [s for s in rows if yr(s)]
        mo = [s for s in rows if s['ym'] == M.ym]
        d_ = len(ym_)
        comp = sum(s['comp'] for s in ym_)
        return [len(mo), d_, sum(s['price'] for s in ym_), sum(s['gp'] for s in ym_), sum(s['fl'] for s in ym_), sum(s['ptgp'] for s in ym_), comp,
                comp / d_ if d_ else '', sum(s['comp'] for s in mo)]
    for i in range(BR1 - BR0 + 1):
        b = BRANDS[i][0] if i < len(BRANDS) else ''
        chk(f'{tag} 销售分析 品牌 {b or i}', [v(XF, f'{c}{ROWS["xf_brand0"] + i}') for c in 'BCDEFGHIJK'], [b] + xrow([s for s in ns if s['brand'] == b]))
    chk(f'{tag} 销售分析 合计', [v(XF, f'{c}{ROWS["xf_brand_total"]}') for c in 'CDEFGHIJK'], xrow(ns))
    models = [m_ for b_, m_, e_ in MODELS if any(s['model'] == m_ and yr(s) for s in ns)]
    got = [[v(XF, f'{c}{ROWS["xf_model0"] + i}') for c in 'BCDEFGHIJK'] for i in range(len(models) + 1)]
    chk(f'{tag} 销售分析 车型', got, [[m_] + xrow([s for s in ns if s['model'] == m_]) for m_ in models] + [[''] * 10])
    staff = []
    for s in M.xs:
        if s['staff'] and s['staff'] not in staff:
            staff.append(s['staff'])
    got = [[v(XF, f'{c}{ROWS["xf_staff0"] + i}') for c in 'BCDEFGHIJK'] for i in range(len(staff) + 1)]
    chk(f'{tag} 销售分析 销售顾问', got, [[p] + xrow([s for s in ns if s['staff'] == p]) for p in staff] + [[''] * 10])
    for mm in range(1, 13):
        rr = ROWS['xf_month0'] + mm - 1
        w_ = [PL[(k, M.y * 100 + mm)]['units'] for k in range(3)] if mm <= M.m else None
        chk(f'{tag} 销售分析 {mm}月销量', [v(XF, f'{c}{rr}') for c in 'BCDE'], (w_ + [sum(w_)]) if w_ else [''] * 4)
    # ---------------- 售后分析
    shs = [s for s in M.sh if s['ok'] and (M.sel_k is None or s['k'] == M.sel_k)]
    tot = [0.0] * 11
    for i, kind in enumerate(SH_KINDS):
        rs = [s for s in shs if s['kind'] == kind and yr(s)]
        mo = [s for s in shs if s['kind'] == kind and s['ym'] == M.ym]
        Dd, E, F, Gg = (sum(s[f] for s in rs) for f in ('labor', 'parts', 'other', 'disc'))
        Hh = 0.0 if kind == '内部' else Dd + E + F - Gg
        I, J = sum(s['pcost'] for s in rs), sum(s['ocost'] for s in rs)
        K = 0.0 if kind == '内部' else Hh - I - J
        Mm = 0.0 if kind == '内部' else sum(s['total'] for s in mo)
        row = [sum(s['cnt_u'] for s in mo), sum(s['cnt_u'] for s in rs), Dd, E, F, Gg, Hh, I, J, K, K / Hh if Hh else '', Mm]
        chk(f'{tag} 售后分析 {kind}', [v(SF, f'{c}{6 + i}') for c in 'BCDEFGHIJKLM'], row)
        tot = [a + b for a, b in zip(tot, row[:10] + [row[11]])]
    t = ROWS['sf_total']
    chk(f'{tag} 售后分析 合计', [v(SF, f'{c}{t}') for c in 'BCDEFGHIJKLM'], tot[:10] + [tot[9] / tot[6] if tot[6] else '', tot[10]])
    for mm in range(1, 13):
        rr = ROWS['sf_month0'] + mm - 1
        if mm > M.m:
            chk(f'{tag} 售后分析 {mm}月', [v(SF, f'{c}{rr}') for c in 'BDEFG'], [''] * 5)
            continue
        f_ = lambda key: M.sel_sum(lambda k: PL[(k, M.y * 100 + mm)][key])
        chk(f'{tag} 售后分析 {mm}月', [v(SF, f'{c}{rr}') for c in 'BDEFG'],
            [f_('sh_cnt'), f_('sh_rev'), f_('gp_sh'), f_('opex'), f_('gp_sh') / f_('opex') if f_('opex') else ''])
    # ---------------- 门店经营
    jy = ROWS['jy']
    md_keys = ('units', 'car_rev', 'gp_car', 'gp_pt', 'dept_s', 'sh_cnt', 'sh_rev', 'gp_sh', 'dept_a', 'dept_p', 'opex', 'other')
    for c_ in 'CDEFGHIJ':
        j = 'CDEFGHIJ'.index(c_)
        k = j % 4
        mon = j < 4
        base_ = {}
        for key in md_keys:
            if k < 3:
                base_[key] = PL[(k, M.ym)][key] if mon else yv(k, key)
            else:
                base_[key] = sum(PL[(kk, M.ym)][key] if mon else yv(kk, key) for kk in range(3))
        b = base_
        gp_s = b['gp_car'] + b['gp_pt']
        unit = gp_s / b['units'] if b['units'] else ''
        pub_s = b['dept_p'] * SALES_R
        pl_s = gp_s - b['dept_s'] - pub_s
        pub_a = b['dept_p'] - pub_s
        pl_a = b['gp_sh'] - b['dept_a'] - pub_a
        cover = b['opex'] - b['gp_sh'] - b['other']
        be = cover / unit if unit != '' and unit > 0 else ''
        want = dict(b, gp_s=gp_s, unit_gp=unit, pub_s=pub_s, pl_s=pl_s, rate_sh=b['gp_sh'] / b['sh_rev'] if b['sh_rev'] else '', pub_a=pub_a, pl_a=pl_a,
                    profit=pl_s + pl_a + b['other'], chk=0.0, cover=cover, be=be, gap=(b['units'] - be) if be != '' else '',
                    sat=b['gp_sh'] / b['opex'] if b['opex'] else '')
        chk(f'{tag} 门店经营 {c_}', [v(JY, f'{c_}{jy[key]}') for key in jy], [want[key] for key in jy])
    # ---------------- 厂家往来
    pbA = [M.parties(k, M.y0 - 1)[0] for k in range(3)]
    pbM = [M.parties(k, M.ym)[0] for k in range(3)]
    tots = [0.0] * 17
    for i in range(BR1 - BR0 + 1):
        rr = 6 + i
        if i >= len(BRANDS):
            chk(f'{tag} 厂家往来 空行 {i}', [v(CJ, f'{c}{rr}') for c in 'ABCDEFGHIJKLMNOPQRS'], [''] * 19)
            continue
        b, mk = BRANDS[i][0], BRANDS[i][1]
        f_ = lambda fn: M.sel_sum(fn)
        Cc = f_(lambda k: pbA[k][mk]['h'])
        Jj = f_(lambda k: pbM[k][mk]['h'])
        Dd = f_(lambda k: sum(c['price'] for c in M.vh if c['post'] and c['st_i'] == k + 1 and c['maker_u'] == mk and M.y0 <= c['ym'] <= M.ym)
                + sum(c['extra'] or 0 for c in M.vh if c['post'] and c['st_i'] == k + 1 and c['extra_u'] == mk and M.y0 <= c['ym'] <= M.ym))
        E = f_(lambda k: sum(1 for c in M.vh if c['post'] and c['st_i'] == k + 1 and c['maker_u'] == mk and M.y0 <= c['ym'] <= M.ym))
        F = f_(lambda k: sum(c['fin_amt'] for c in M.vh if c['fpost'] and c['st_i'] == k + 1 and c['maker_u'] == mk and M.y0 <= c['fin_ym'] <= M.ym))
        Gg = f_(lambda k: -sum(z['a'][k] for z in M.zj if z['t'] == '付款' and z['party'] == mk and M.y0 <= z['ym'] <= M.ym))
        Hh = f_(lambda k: sum(fl['c'][k] for fl in M.fl if fl['maker'] == mk and M.y0 <= fl['cym'] <= M.ym))
        K = f_(lambda k: pbA[k][mk]['r'])
        L = f_(lambda k: sum(fl['a'][k] for fl in M.fl if fl['maker'] == mk and M.y0 <= fl['ym'] <= M.ym))
        Mm = f_(lambda k: sum(z['a'][k] for z in M.zj if z['t'] == '收返利返佣' and z['party'] == mk and M.y0 <= z['ym'] <= M.ym))
        O = f_(lambda k: pbM[k][mk]['r'])
        P = f_(lambda k: pbM[k][mk]['o'])
        Q = sum(1 for s in M.xs if s['newsale'] and s['brand'] == b and yr(s) and (M.sel_k is None or s['store'] == ST[M.sel_k]))
        R = sum(1 for c in M.vh if stockM(c) and sel(c) and c['brand'] == b)
        S = sum(1 for c in M.vh if demoM(c) and sel(c) and c['brand'] == b)
        row = [Cc, Dd, E, F, Gg, Hh, Jj - Cc + Dd - F - Gg - Hh, Jj, K, L, Mm, Hh, O, P, Q, R, S]
        chk(f'{tag} 厂家往来 {b}', [v(CJ, f'{c}{rr}') for c in 'ABCDEFGHIJKLMNOPQRS'], [b, mk] + row)
        tots = [a + x for a, x in zip(tots, row)]
    t = ROWS['cj_total']
    chk(f'{tag} 厂家往来 合计', [v(CJ, f'{c}{t}') for c in 'CDEFGHIJKLMNOPQRS'], tots)
    chk(f'{tag} 厂家往来 返利核对', v(CJ, f'O{t + 1}'), 0.0)
    # ---------------- 往来对账
    sel_p = lambda pbs, p, key: M.sel_sum(lambda k: pbs[k][p][key])
    win = [{p: M.party_flows(k, M.ym, p, lo=M.y0) for p in PARTY_NAMES} for k in range(3)]
    rows_ = []
    for p in PARTY_NAMES:
        vals = [sel_p(pbA, p, 'h'), M.sel_sum(lambda k: win[k][p]['dr']), M.sel_sum(lambda k: win[k][p]['cr']), sel_p(pbM, p, 'h'),
                sel_p(pbM, p, 'r'), sel_p(pbM, p, 'o'), sel_p(pbM, p, 'l')]
        if any(abs(x) > 0.005 for x in vals):
            cls = 1 if PARTY_KIND[p] in AR_KINDS else (2 if PARTY_KIND[p] in ('厂家', '供应商', '服务方') else (3 if PARTY_KIND[p] == '员工' else 4))
            G_ = vals[3]
            nat = '' if abs(G_) < 0.005 else (['应收', '预付', '其他应收', '其他应收'][cls - 1] if G_ > 0 else ['预收', '应付', '应付工资', '其他应付'][cls - 1])
            rows_.append([len(rows_) + 1, p, PARTY_KIND[p]] + vals[:4] + [nat] + vals[4:])
    got = [[v(WDV, f'{CL(j)}{ROWS["wdv_first"] + i}') for j in range(1, 12)] for i in range(len(rows_) + 1)]
    chk(f'{tag} 往来对账 列表', got, rows_ + [[''] * 11])
    allp = lambda pbs, key: sum(M.sel_sum(lambda k: pbs[k][p][key]) for p in PARTY_NAMES)
    chk(f'{tag} 往来对账 合计', [v(WDV, f'{c}6') for c in 'DEFGIJK'],
        [allp(pbA, 'h'), sum(r[4] for r in rows_), sum(r[5] for r in rows_), allp(pbM, 'h'), allp(pbM, 'r'), allp(pbM, 'o'), allp(pbM, 'l')])
    totA = [M.parties(k, M.y0 - 1)[1] for k in range(3)]
    totM = [M.parties(k, M.ym)[1] for k in range(3)]
    un = lambda tots_, pbs, key: M.sel_sum(lambda k: tots_[k][key] - sum(pbs[k][p][key] for p in PARTY_NAMES))
    chk(f'{tag} 往来对账 待查', [v(WDV, f'{c}7') for c in 'DGIJK'], [un(totA, pbA, 'h'), un(totM, pbM, 'h'), un(totM, pbM, 'r'), un(totM, pbM, 'o'),
                                                                   un(totM, pbM, 'l')])
    dp = view['det']
    det = [z for z in M.zj if z['party'] == dp and z['t'] and M.y0 <= z['ym'] <= M.ym and abs(M.sel_sum(lambda k: z['a'][k])) > 0.005]
    got = [[v(WDV, f'{CL(j)}{ROWS["wdv_det0"] + i}') for j in range(1, 10)] for i in range(min(len(det), N_DET) + (1 if len(det) < N_DET else 0))]
    want = [[i + 1, z['date'], z['acct'], z['cat'] or '', z['vin'] or '', z['memo'] or '', z['inc'], z['out'], M.sel_sum(lambda k: z['a'][k])]
            for i, z in enumerate(det[:N_DET])] + ([[''] * 9] if len(det) < N_DET else [])
    chk(f'{tag} 往来对账 明细 {dp}', got, want)
    # ---------------- 资金余额表
    prev_ym = M.ym - 1 if M.m > 1 else (M.y - 1) * 100 + 12
    for i in range(ACC1 - ACC0 + 1):
        rr = 6 + i
        if i >= len(ACC_NAMES):
            chk(f'{tag} 资金余额表 空行 {i}', [v(ZY, f'{c}{rr}') for c in 'ABCDEFGHIJKLM'], ['', ''] + [0.0] * 10 + [''])
            continue
        a = ACC_NAMES[i]
        cur = [z for z in M.zj if z['ym'] == M.ym]
        bals = [M.acc_bal(k, a, M.ym) for k in range(3)]
        F = sum(bals)
        note = ''
        if ACC_TYPE[a] == '个人代付':
            note = '公司欠他（其他应付款）' if F < 0 else ('他欠公司（其他应收款）' if F > 0 else '')
        elif F < 0:
            note = '余额为负，请检查'
        want = [a, ACC_TYPE[a]] + bals + [F, sum(M.acc_bal(k, a, prev_ym) for k in range(3)),
                                          sum(z['inc'] for z in cur if z['acct'] == a and z['t'] != '内部转账'),
                                          sum(z['out'] for z in cur if z['acct'] == a and z['t'] != '内部转账'),
                                          sum(z['inc'] for z in cur if z['acct'] == a and z['t'] == '内部转账') + sum(z['out'] for z in cur if z['peer'] == a and z['t'] == '内部转账'),
                                          sum(z['out'] for z in cur if z['acct'] == a and z['t'] == '内部转账') + sum(z['inc'] for z in cur if z['peer'] == a and z['t'] == '内部转账'),
                                          sum(M.acc_bal(k, a, M.y0 - 1) for k in range(3)), note]
        chk(f'{tag} 资金余额表 {a}', [v(ZY, f'{c}{rr}') for c in 'ABCDEFGHIJKLM'], want)
    f0 = ROWS['zy_flow0']
    types = [x for x in LB_TYPES if x != '内部转账'] + ['待查']
    for i, t_ in enumerate(types):
        w_ = [sum(z['a'][k] for z in M.zj if z['t'] == t_ and z['ym'] == M.ym) for k in range(3)]
        chk(f'{tag} 资金流向 {t_}', [v(ZY, f'{c}{f0 + i}') for c in 'ACDEF'], [t_] + w_ + [sum(w_)])
    w_ = [M.interstore(k, lambda ym: ym == M.ym) for k in range(3)]
    chk(f'{tag} 资金流向 店间', [v(ZY, f'{c}{f0 + len(types)}') for c in 'CDEF'], w_ + [sum(w_)])
    chk(f'{tag} 资金流向核对', [v(ZY, f'{c}{ROWS["zy_flow_check"]}') for c in 'CDEF'], [0.0] * 4)
    # ---------------- 费用分析（部门）
    r0 = ROWS['fyf_dept0']
    for i, key in enumerate(('dept_s', 'dept_a', 'dept_p', 'opex')):
        w_ = [yv(k, key) for k in range(3)]
        chk(f'{tag} 费用分析 {key}', [v(FYF, f'{c}{r0 + i}') for c in 'CDEF'], w_ + [sum(w_)])
    # ---------------- 折旧摊销
    zjt = wb[ZJT]
    got = [[zjt[f'{c}{rr}'].value for c in 'BIJKLM'] for rr in range(ROWS['zjt_first'], ROWS['zjt_first'] + N_AD) if zjt[f'B{rr}'].value]
    want = []
    for a in M.assets:
        if a['act'] and a['di'] >= M.y * 12 and a['acq'] <= M.mi:
            dmv = M.dep(a, M.mi)
            dy = M.cum(a, M.mi) - M.cum(a, M.pt_mi)
            h = M.held(a, M.mi)
            cm = M.cum(a, M.mi)
            status = '已处置' if not h else ('已提完' if a['n'] > 0 and a['last'] < M.mi else ('未开始' if dmv == 0 else '在用'))
            want.append([a['no'], dmv, dy, cm if h else 0.0, (a['cost'] - cm) if h else 0.0, status])
    chk(f'{tag} 折旧摊销 列表', got, want)
    dl = [c for c in M.vh if c['is_demo'] and sel(c) and c['demo_ym'] <= M.ym and (c['sym'] == 0 or c['sym'] >= M.y0)]
    got = [[v(ZJT, f'{CL(j)}{ROWS["zjt_demo0"] + i}') for j in range(1, 13)] for i in range(len(dl) + 1)]
    want = []
    for i, c in enumerate(dl):
        accM, accA = M.demo_acc(c, M.mi), M.demo_acc(c, M.pt_mi)
        dmv = demoM(c)
        status = '已卖掉' if not dmv else ('已提完' if c['dm_n'] > 0 and c['dm_last'] < M.mi else '在用')
        want.append([i + 1, c['store'], c['model'], c['vin'], c['demo_date'], c['cost'], c['dmdep'], M.demo_dep(c, M.mi), accM - accA,
                     accM if dmv else 0.0, (c['cost'] - accM) if dmv else 0.0, status])
    chk(f'{tag} 折旧摊销 试驾车', got, want + [[''] * 12])
    # ---------------- 流水查询
    cx = view['cx']
    cst = ST.index(cx['B3']) if cx.get('B3') in ST else None
    lo = M.y * 100 + (max(1, min(12, cx['D3'])) if cx.get('D3') else 1)
    hi = M.y * 100 + (max(1, min(12, cx['F3'])) if cx.get('F3') else M.m)
    rows_ = [z for z in M.zj if z['t'] and lo <= z['ym'] <= hi and (not cx.get('H3') or cx['H3'] in (z['acct'], z['peer']))
             and (not cx.get('B4') or z['cat'] == cx['B4']) and (not cx.get('D4') or z['party'] == cx['D4']) and (not cx.get('H4') or z['vin'] == cx['H4'])
             and (cst is None or abs(z['a'][cst]) > 0.005)]
    chk(f'{tag} 流水查询 笔数', v(CXQ, 'A5'), f'共 {len(rows_)} 笔' + (f'（只列前 {N_CX} 笔）' if len(rows_) > N_CX else ''))
    got = [[v(CXQ, f'{CL(j)}{7 + i}') for j in range(1, 12)] for i in range(min(len(rows_), N_CX) + (1 if len(rows_) < N_CX else 0))]
    want = [[i + 1, z['date'], z['store'] or '', z['acct'], z['cat'] or '', z['party'] or '', z['vin'] or '', z['memo'] or '', z['inc'], z['out'],
             z['net'] if cst is None else z['a'][cst]] for i, z in enumerate(rows_[:N_CX])] + ([[''] * 11] if len(rows_) < N_CX else [])
    chk(f'{tag} 流水查询 列出的', got, want)
    # ---------------- 首页
    k0 = ROWS['home_kpi0']
    jyr = ROWS['jy']
    kp_want = []
    for key, w_ in (('units', 'M'), ('car_rev', 'M'), ('gp_car', 'M'), ('unit_gp', 'M'), ('gp_pt', 'M'), ('sh_cnt', 'M'), ('sh_rev', 'M'),
                    ('gp_sh', 'M'), ('opex', 'M'), ('profit', 'M'), ('profit', 'Y')):
        if key == 'unit_gp':
            kp_want.append(ug[:4])
            continue
        vals = [PL[(k, M.ym)][key] if w_ == 'M' else yv(k, key) for k in range(3)]
        kp_want.append(vals + [sum(vals)])
    bs_tot = lambda key: [SM[k][key] for k in range(3)] + [v(BSH, f'F{bsr[key]}')]
    stock_n = [sum(1 for c in M.vh if stockM(c) and c['st_i'] == k + 1) for k in range(3)]
    old_n = [sum(1 for c in M.vh if stockM(c) and c['st_i'] == k + 1 and age(c) > AGE2) for k in range(3)]
    kp_want += [bs_tot('cash'), stock_n + [sum(stock_n)], bs_tot('inv_car'), old_n + [sum(old_n)], bs_tot('loan'), bs_tot('ar'), bs_tot('ap'),
                [v(JY, f'{c}{jyr["sat"]}') for c in 'GHIJ']]
    for i, w_ in enumerate(kp_want):
        chk(f'{tag} 首页 {ROWS["home_kpi"][i]}', [v(HOME, f'{c}{k0 + i}') for c in 'BCDE'], w_)
    h0, h1 = ROWS['home_checks']
    checks = {v(HOME, f'H{rr}'): v(HOME, f'I{rr}') for rr in range(h0, h1 + 1)}
    for lab, want in RED_WANT.items():
        chk(f'{tag} 首页 {lab} 红色问题提示', checks.get(f'{lab}：要改的（红色问题提示）'), want)
    chk(f'{tag} 首页 核对', [checks.get('资产负债表核对（期末，三家店）应为 0'), checks.get('资产负债表核对（年初，三家店）应为 0'),
                            checks.get('现金流量表核对（应为 0）'), checks.get('资金流向核对（应为 0）'), checks.get('资金账户名称重复')], [0.0] * 5)
    chk(f'{tag} 首页 待查', checks.get('待查金额（期末，三家店）'), sum(SM[k]['or_dc'] + SM[k]['op_dc'] for k in range(3)))
    due_n = sum(1 for c in M.vh if stockM(c) and c['fin_left'] > 0.005 and c['due'] and c['due'] <= M.mend)
    chk(f'{tag} 首页 融资到期、库龄预警', [checks.get('融资月底前到期还没还完（台）'), checks.get('库龄超过预警天数（台）')], [due_n, sum(old_n)])
    chk(f'{tag} 首页 开账日期', checks.get('开账日期'), '2025-10-01')
    return SM, SA


def entry_checks(wb, chk):
    """entry-book figures: running balance of every 资金台帐 row, account balances in 基础资料, 期初余额 倒算, vehicle status"""
    M = Model(False, 2026, 3, '合计')
    zj = wb[ZJ]
    got = [zj[f'{ZJc["bal"]}{R0 + i}'].value for i in range(len(M.zj))]
    want = [z.get('bal', '') for z in M.zj]
    chk('资金台帐 每一行的本账户余额', got, want)
    jc = wb[JC]
    accs = {jc[f'{ACCc["name"]}{r}'].value: jc[f'{ACCc["bal"]}{r}'].value for r in range(ACC0, ACC1 + 1) if jc[f'{ACCc["name"]}{r}'].value}
    chk('基础资料 账户当前余额', accs, {a: M.acc_end[a] for a in ACC_NAMES})
    qc = wb[QC]
    chk('期初余额 各店开账未分配利润', [qc[f'{c}{QC_RE}'].value for c in 'JKL'], [M.re_open(k) for k in range(3)])
    vh = wb[VH]
    status = []
    for c in M.vh:
        if not c['ok']:
            status.append('')
        elif c['sale_date']:
            status.append('试驾车已售' if c['demo_date'] and c['demo_date'] < c['sale_date'] else '已售')
        else:
            status.append('试驾车' if c['demo_date'] else '在库')
    chk('车辆台账 状态', [vh[f'{VHc["status"]}{R0 + i}'].value or '' for i in range(len(M.vh))], status)
    chk('车辆台账 融资未还', [vh[f'{VHc["fin_left"]}{R0 + i}'].value for i in range(len(M.vh))], [c['fin_left'] for c in M.vh])
    xs = wb[XS]
    chk('销售出库 前端毛利', [xs[f'{XSc["gp"]}{R0 + i}'].value for i in range(len(M.xs))], [s['gp'] for s in M.xs])


def main(recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    res = []
    chk = checker(res)
    for i, view in enumerate(VIEWS):
        wb, M = load_view(recalc, outdir, view, reuse)
        n0 = len(res)
        check_view(wb, M, chk, view)
        if i == 1:
            entry_checks(wb, chk)
        print(f'---- view {view["y"]}-{view["m"]} {view["store"]}: {sum(res[n0:])}/{len(res) - n0} ok')
    print(f'==== {sum(res)}/{len(res)} ok')
    return all(res)


if __name__ == '__main__':
    VERBOSE = '--verbose' in sys.argv
    if '--pair' in sys.argv:       # the two linked books with the synthetic data (示范 with --clean, and for linkcheck83.py)
        import build83
        clean = '--clean' in sys.argv
        VIEW.update(dict(y=2026, m=3, store='合计', dc=(1, 3), det='广汽传祺厂家', cx={}))
        build83.main(sys.argv[2], sys.argv[1], fill=lambda wb: fill_entry(wb, clean), fill_report=fill_report)
        sys.exit(0)
    sys.exit(0 if main(sys.argv[1], sys.argv[2], '--reuse' in sys.argv) else 1)
