"""Test data of A107 (假资料): 开账 2025-10-01, nine stores, six months (2025-10 .. 2026-03). Builds the cells written into the entry
book (fill) — the 银豹 exports in four different layouts, hand-typed sheets, rows typed wrong on purpose (left out with clean=True)."""
import datetime as dt
import random

from layout107 import *
from presets107 import CATEGORIES, METHOD_MAP, CHANNELS, DED_MODE

D = dt.date
OPEN = D(2025, 10, 1)
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
TITLE = '示范超市连锁（假资料）'

# 门店：名称、银豹门店名称、银豹门店编号、开账库存、预估毛利率、分摊权重、面积
STORES = [('示范东门店', '东门店', '1001', 300000, None, 3, 900), ('示范西街店', None, '1002', 220000, None, 2, 600),
          ('示范南湖店', '南湖生活超市', None, 180000, 0.22, 2, 500), ('示范北站店', None, '1004', 150000, None, 1, 400),
          ('示范中心店', None, None, 260000, 0.2, 1, 700), ('示范新城店', None, None, 120000, None, 1, 300),
          ('示范河畔店', None, None, 100000, 0.25, 1, 350), ('示范山前店', None, None, 90000, None, 1, 280),
          ('示范湾区店', None, None, 110000, None, 1, 320)]
SN = [s[0] for s in STORES]
LEVEL = [32000, 21000, 18000, 15000, 26000, 12000, 10000, 9000, 11000]   # daily 营业收入 level
TRUE_M = [0.21, 0.19, 0.23, 0.2, 0.18, 0.22, 0.24, 0.2, 0.21]           # 银豹 cost margin

# 资金账户：名称、类型、所属、期初
ACCOUNTS = [('总部基本户', '银行', '总部', 500000), ('总部一般户', '银行', '总部', 80000), ('总部微信', '微信', '总部', 2000),
            ('总部支付宝', '支付宝', '总部', 1000), ('总部现金', '现金', '总部', 3000)] + \
           [(f'现金-{n[2:]}', '现金', n, 2000 + 500 * i) for i, n in enumerate(SN)] + \
           [('东门店微信', '微信', SN[0], 0), ('老板代付', '个人代付', None, 0)]
ACC_NAMES = [a[0] for a in ACCOUNTS]
CASH = {k: f'现金-{SN[k][2:]}' for k in range(9)}
CH_RATE = {'微信': 0.006, '支付宝': 0.006, '银行卡': 0.005, '聚合支付': 0.0038, '外卖平台': 0.08}

# 往来单位：编码、名称、类型、经营方式、账期、扣点率、期初应收、期初应付、期初其他
G1, G2, G3, G4 = '甲食品有限公司', '乙饮料商贸', '丙日化', '丁生鲜基地'
L1, L2 = '戊熟食专柜', '己烟酒专柜'
PARTIES = [(None, '收银赊账', '客户', None, None, None, None, None, None), (None, '税务局', '其他', None, None, None, None, None, -5000),
           ('2001', G1, '供应商', '购销', 30, None, None, 80000, None), ('2002', G2, '供应商', '购销', 45, None, None, 30000, None),
           ('2003', G3, '供应商', '购销', None, None, None, None, None), ('2004', G4, '供应商', '购销', 15, None, None, None, None),
           ('3001', L1, '供应商', '联营', None, 0.18, None, None, None), ('3002', L2, '供应商', '代销', None, 0.08, None, None, None),
           (None, '团购客户甲', '客户', None, None, None, 6000, None, None), (None, '张三', '员工', None, None, None, None, None, None),
           (None, '房东王', '其他', None, None, None, None, None, 20000), (None, '电力公司', '其他', None, None, None, None, None, None),
           (None, '修理厂', '其他', None, None, None, None, None, None), (None, '银豹服务商', '其他', None, None, None, None, None, None),
           (None, '借款人赵', '个人', None, None, None, None, None, None), (None, '摊位租户李', '客户', None, None, None, None, None, None)]
PARTIES_BAD = [('2001', G1, '供应商', '购销', None, None, None, 100, None)]          # duplicate name and code

QC_DATA = {('待到账营业款', 1): 5000, ('待到账营业款', 2): 3000, ('会员储值余额', HQ): 40000, ('购物卡券余额', HQ): 10000,
           ('短期借款', HQ): 200000, ('应付职工薪酬', HQ): 60000, ('代扣社保个税', HQ): 8000, ('实收资本', HQ): 1000000}

RATIOS = [(D(2025, 10, 1), [3, 2, 2, 1, 1, 1, 1, 1, 1]), (D(2026, 1, 1), [4, 3, 2, 1, 1, 1, 1, 1, 0])]
RATIOS_BAD = [(D(2026, 1, 20), [1, 1, 1, 1, 1, 1, 1, 1, 1]), (None, [1, 1])]

EXTRA_CATS = [('门店杂费', '费用', '测试加的类别')]
EXTRA_CATS_BAD = [('坏类别', '费用X', '类型不对')]

# 员工：姓名、门店、岗位、状态、基本、津贴、个人社保、个人公积金、公司社保、公司公积金
EMPS = []
for k in range(9):
    EMPS.append((f'店长{k + 1}', SN[k], '店长', '在职', 6000 + 200 * k, 800, 420, 200, 980, 200))
    EMPS.append((f'收银{k + 1}', SN[k], '收银员', '在职', 3200 + 50 * k, 200, 300, None, 700, None))
EMPS += [('财务甲', PUB, '会计', '在职', 5500, 500, 400, 200, 900, 200), ('采购乙', PUB, '采购', '在职', 5000, 300, 380, None, 860, None),
         ('经理丙', PUB, '经理', '在职', 9000, 1000, 600, 300, 1300, 300)]
EMPS_BAD = [('无门店丁', None, '理货', '在职', 3000, None, None, None, None, None)]


def mi_of(y, m):
    return y * 12 + m - 1


def eom(y, m):
    return D(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)


def days_of(y, m):
    d = D(y, m, 1)
    while d.month == m:
        yield d
        d += dt.timedelta(days=1)


def r2(x):
    return round(x + 1e-9, 2) if x >= 0 else -round(-x + 1e-9, 2)


# ---------------------------------------------------------------------------------------------------- 银豹 销售汇总
def pos_day(k, d):
    """营业收入, 销售额, 优惠, 退货, 成本, 单数, 会员充值 of store k on day d (deterministic)"""
    rnd = random.Random(f'{k}-{d}')
    wk = 1.18 if d.weekday() >= 5 else 1.0
    rev = r2(LEVEL[k] * wk * rnd.uniform(0.85, 1.15))
    disc = r2(rev * rnd.uniform(0.01, 0.03))
    ret = r2(rev * rnd.uniform(0, 0.008))
    sales = r2(rev + disc + ret)
    cost = r2(rev * (1 - TRUE_M[k]) * rnd.uniform(0.98, 1.02))
    cnt = int(rev / rnd.uniform(55, 70))
    topup = r2(rnd.choice([0, 0, 0, 500, 1000, 2000]))
    return dict(rev=rev, sales=sales, disc=disc, ret=ret, cost=cost, cnt=cnt, topup=topup, gp=r2(rev - cost))


def money_txt(x):
    return f'{x:,.2f}'


def sk_paste(clean):
    """rows (lists of cells A..) and per-row inputs of the 销售汇总 sheet"""
    rows, ins = [], []

    def add(cells, st_in=None, d_in=None):
        rows.append(list(cells))
        ins.append(dict(st_in=st_in, d_in=d_in))
    blank = lambda: add([])
    for (y, m) in MONTHS:
        # F1: stores 1..3, one block per store, 门店名称 (银豹 name for 1 and 3)
        for k in (0, 1, 2):
            add(['销售汇总报表', None, f'{y}-{m:02d}'])
            add(['门店名称', '日期', '销售额', '优惠金额', '退货金额', '实收金额', '销售成本', '单数', '会员充值'])
            nm = STORES[k][1] or STORES[k][0]
            tot = [0] * 7
            for d in days_of(y, m):
                p = pos_day(k, d)
                dcell = dt.datetime(d.year, d.month, d.day)
                if not clean and k == 2 and (y, m) == (2026, 1) and d.day == 5:
                    dcell = '2026-1-5'                          # garbled date
                add([nm, dcell, p['sales'], p['disc'], p['ret'], p['rev'], p['cost'], p['cnt'], p['topup']])
                for i, key in enumerate(('sales', 'disc', 'ret', 'rev', 'cost', 'cnt', 'topup')):
                    tot[i] += p[key]
            add(['合计', None] + [r2(x) for x in tot])
            blank()
        # F2: stores 4..6 in one block, text numbers, text dates; store 4 by 门店编号 only
        add(['门店销售汇总'])
        add(['日期', '门店编号', '门店', '营业额', '销售金额', '折扣金额', '退款金额', '成本', '交易笔数', '充值金额'])
        for d in days_of(y, m):
            for k in (3, 4, 5):
                p = pos_day(k, d)
                no = STORES[k][2] or ''
                name = '' if k == 3 else SN[k]
                add([d.strftime('%Y-%m-%d'), no, name, money_txt(p['rev']), money_txt(p['sales']), money_txt(p['disc']), money_txt(p['ret']),
                     money_txt(p['cost']), str(p['cnt']), money_txt(p['topup'])])
            if not clean and (y, m) == (2025, 11) and d.day == 3:
                add([d.strftime('%Y-%m-%d'), '', '未知店', '1,000.00', '1,000.00', '0', '0', '800', '10', '0'])
        blank()
        # F3: stores 7, 8: no 门店 column (batch store on the first data row), text dates 2025/10/01, 毛利 instead of 成本
        for k in (6, 7):
            add(['日期', '销售额', '优惠', '退货', '实收', '毛利', '客单数'])
            first = True
            for d in days_of(y, m):
                p = pos_day(k, d)
                st_in = SN[k] if first else None
                if not clean and k == 7 and (y, m) == (2026, 2):
                    st_in = None                                # forgot the store this time
                add([d.strftime('%Y/%m/%d'), p['sales'], p['disc'], p['ret'], p['rev'], p['gp'], p['cnt']], st_in=st_in)
                first = False
            blank()
        # F4: store 9: no 实收, no 成本
        add(['营业日期', '门店名称', '销售额', '优惠金额', '退货金额', '单数'])
        for d in days_of(y, m):
            p = pos_day(8, d)
            add([dt.datetime(d.year, d.month, d.day), SN[8], p['sales'], p['disc'], p['ret'], p['cnt']])
        blank()
    if not clean:
        # pasted again (store 1, 2025-11) and a day before 开账 (store 2)
        add(['门店名称', '日期', '销售额', '优惠金额', '退货金额', '实收金额', '销售成本', '单数', '会员充值'])
        for d in days_of(2025, 11):
            p = pos_day(0, d)
            add([STORES[0][1], dt.datetime(d.year, d.month, d.day), p['sales'], p['disc'], p['ret'], p['rev'], p['cost'], p['cnt'], p['topup']])
        add([SN[1], dt.datetime(2025, 9, 30), 1000, 0, 0, 1000, 800, 20, 0])
    return rows, ins


# ---------------------------------------------------------------------------------------------------- 支付方式
SPLIT = [('现金', 0.25), ('微信支付', 0.30), ('支付宝', 0.20), ('银联卡', 0.10), ('储值卡', 0.08), ('积分抵现', 0.01), ('优惠券', 0.01),
         ('赊账', 0.02), ('美团外卖', 0.03)]


def month_pos(k, y, m):
    tot = dict(rev=0, sales=0, disc=0, ret=0, cost=0, cnt=0, topup=0, gp=0)
    for d in days_of(y, m):
        p = pos_day(k, d)
        for key in tot:
            tot[key] += p[key]
    return {key: r2(v) for key, v in tot.items()}


def zf_paste(clean):
    rows, ins = [], []

    def add(cells, st_in=None, d_in=None):
        rows.append(list(cells))
        ins.append(dict(st_in=st_in, d_in=d_in))
    for (y, m) in MONTHS:
        for k in (0, 1, 2):                                    # P1: one store per block, batch store / date
            mp = month_pos(k, y, m)
            base = mp['rev'] + mp['topup']
            add(['支付方式汇总'])
            add(['支付方式', '笔数', '实收金额'])
            first = True
            parts = [r2(base * w) for _, w in SPLIT]
            parts[0] = r2(base - sum(parts[1:]))              # 现金 takes the rounding
            for (meth, _), amt in zip(SPLIT, parts):
                add([meth, 100, amt], st_in=SN[k] if first else None, d_in=D(y, m, 1) if first else None)
                first = False
            add(['合计', None, r2(sum(parts))])
            add([])
        add(['门店', '日期', '支付方式', '收款金额', '退款金额'])     # P2: stores 4..6, gross − refund
        for k in (3, 4, 5):
            mp = month_pos(k, y, m)
            base = mp['rev'] + mp['topup']
            parts = [r2(base * w) for _, w in SPLIT]
            parts[0] = r2(base - sum(parts[1:]))
            for (meth, _), amt in zip(SPLIT, parts):
                ref = 50.0 if meth == '微信支付' else 0
                add([SN[k], f'{y}-{m:02d}-01', meth, money_txt(amt + ref), money_txt(ref)])
        add([])
        for k in (6, 7):                                       # P3: 付款方式／金额, 98% only (未分 2%), store 8 from 2026-01
            if k == 7 and (y, m) < (2026, 1):
                continue
            mp = month_pos(k, y, m)
            base = mp['rev'] + mp['topup']
            add(['付款方式', '金额'])
            meths = [('现金', 0.40), ('微信', 0.30), ('支付宝', 0.20), ('其他', 0.03), ('赊账', 0.05)]
            first = True
            for meth, w in meths:
                add([meth, r2(base * w)], st_in=SN[k] if first else None, d_in=D(y, m, 1) if first else None)
                first = False
            if not clean and k == 6 and (y, m) == (2026, 2):
                add(['翼支付', 300])                            # not in the 对照表
            add([])
    if not clean:                                              # pasted twice
        mp = month_pos(0, 2025, 12)
        add(['支付方式', '笔数', '实收金额'])
        add(['现金', 1, r2(mp['rev'] * 0.25)], st_in=SN[0], d_in=D(2025, 12, 1))
    return rows, ins


# ---------------------------------------------------------------------------------------------------- 分类销售
CATS = [('食品', 0.4, 0.78), ('饮料', 0.25, 0.75), ('日化', 0.15, 0.7), ('生鲜', 0.2, 0.85)]


def fl_paste(clean):
    rows, ins = [], []

    def add(cells, st_in=None, d_in=None):
        rows.append(list(cells))
        ins.append(dict(st_in=st_in, d_in=d_in))
    for (y, m) in MONTHS[2:]:
        for k in (0, 1, 4):
            mp = month_pos(k, y, m)
            gp_fmt = (k == 4)
            add(['分类名称', '销售数量', '销售金额', '毛利' if gp_fmt else '销售成本'])
            first = True
            cats = CATS + ([('烟酒', 0.05, 0.9)] if k == 0 else [])
            for name, w, cr in cats:
                amt = r2(mp['rev'] * w)
                cost = r2(amt * cr)
                add([name, int(amt / 12), amt, r2(amt - cost) if gp_fmt else cost], st_in=SN[k] if first else None,
                    d_in=D(y, m, 1) if first else None)
                first = False
            add(['合计', None, None, None])
    if not clean:
        add(['分类名称', '销售数量', '销售金额', '销售成本'])
        add(['食品', 1, 100, 80], st_in=SN[0], d_in=D(2026, 1, 1))
    return rows, ins


# ---------------------------------------------------------------------------------------------------- 进货单
def jh_amount(k, y, m, j):
    rnd = random.Random(f'jh-{k}-{y}-{m}-{j}')
    return r2(LEVEL[k] * rnd.uniform(4, 8))


def jh_paste(clean):
    rows, ins = [], []

    def add(cells, st_in=None, sup_pick=None):
        rows.append(list(cells))
        ins.append(dict(st_in=st_in, d_in=None, sup_pick=sup_pick))
    sups = [(G1, '2001'), (G2, '2002'), (G4, '2004')]
    for (y, m) in MONTHS:
        add(['进货单列表', f'{y}年{m}月'])
        add(['单号', '收货门店', '供应商', '供应商编码', '进货日期', '进货金额', '单据类型', '状态'])
        for k in range(9):
            for j, (sname, code) in enumerate(sups):
                if (k + j) % 3 == 2:
                    continue
                d = D(y, m, 3 + 7 * j)
                doc = f'JH{y}{m:02d}{k + 1:02d}{j}'
                add([doc, STORES[k][1] or SN[k], sname if j != 1 else '', code if j != 0 else '', d.strftime('%Y-%m-%d'),
                     jh_amount(k, y, m, j), '采购进货', '已审核'])
        if (y, m) == (2025, 11):
            add([f'TH{y}{m:02d}01', SN[0], G1, '2001', '2025-11-20', 3200, '进货退货', '已审核'])       # 退货 → negative
            add([f'JH{y}{m:02d}99', SN[1], G2, '', '2025-11-21', 5000, '采购进货', '已作废'])           # 作废
        if (y, m) == (2026, 1):
            add([f'JH{y}{m:02d}88', SN[2], '甲食品', '', '2026-01-18', 4300, '采购进货', '已审核'], sup_pick=G1)   # 手选
            add([f'JH{y}{m:02d}77', SN[4], G3, '2003', '2026-01-25', 2600, '采购进货', '未审核'])         # 未审核
        add(['合计', None, None, None, None, None, None, None])
        add([])
    # 明细 block (store 3, 2026-02): one 单号, three items
    add(['单号', '门店', '供应商名称', '日期', '商品名称', '数量', '金额'])
    for item, qty, amt in (('牛奶', 20, 1200), ('面包', 30, 900), ('鸡蛋', 10, 450)):
        add(['MX20260201', SN[2], G3, '2026-02-12', item, qty, amt])
    if not clean:
        add(['单号', '收货门店', '供应商', '供应商编码', '进货日期', '进货金额', '单据类型', '状态'])
        add(['JH202512010', STORES[0][1], G1, '', '2025-12-03', jh_amount(0, 2025, 12, 0), '采购进货', '已审核'])   # pasted again
        add(['JH20260399', SN[5], '新供应商X', '', '2026-03-09', 1800, '采购进货', '已审核'])       # unknown supplier
    return rows, ins


# ---------------------------------------------------------------------------------------------------- hand-typed sheets
def ly_rows(clean):
    out = []
    for (y, m) in MONTHS:
        d0, d1 = D(y, m, 1), eom(y, m)
        sd = d1 + dt.timedelta(days=5)
        rnd = random.Random(f'ly-{y}-{m}')
        s2 = r2(rnd.uniform(30000, 45000))
        row = dict(date=sd, store=SN[1], party=L1, d0=d0, d1=d1, sales=s2, fees=r2(500 if m % 2 else 0), doc=f'LY{y}{m:02d}A')
        if (y, m) == (2025, 12):
            row['comm'] = 7000                                       # typed over the default
        out.append(row)
        out.append(dict(date=sd, store=SN[0], party=L2, d0=d0, d1=d1, sales=r2(rnd.uniform(20000, 26000)), doc=f'LY{y}{m:02d}B'))
    if not clean:
        out.append(dict(date=D(2026, 3, 5), store=PUB, party=L1, sales=1000, doc='LYX1'))       # 联营 must be a store
        out.append(dict(date=D(2026, 3, 6), store=SN[1], party=None, sales=1000, doc='LYX2'))
    return out


def dz_rows(clean):
    out = [dict(date=D(2025, 11, 10), store=SN[0], period='2025-10', party=G1, due=50000, ded={'后台返点': 1000, '新品费': 2000}),
           dict(date=D(2025, 12, 15), store=None, period='2025-11', party=G2, due=30000, ded={'堆头及端架': 1500, '质保金': 3000}),
           dict(date=D(2026, 1, 20), store=SN[1], period='2025-12', party=L1, due=None, ded={'水电费': 800, '付款抹零': 0.5}),
           dict(date=D(2026, 3, 5), store=SN[3], period='2026-02', party=G3, due=None, ded={'负毛利冲平': 600})]
    if not clean:
        out.append(dict(date=D(2026, 3, 6), store=SN[3], period='2026-02', party=None, ded={'新品费': 100}))
    return out


def db_rows(clean):
    out = [dict(date=D(2025, 11, 12), doc='DB01', out=SN[0], inn=SN[1], item='饮料', qty=50, amt=5000),
           dict(date=D(2026, 1, 8), doc='DB02', out=SN[3], inn=STORES[2][1], item='日化', qty=20, amt=3000),
           dict(date=D(2026, 3, 2), doc='DB03', out=SN[4], inn=SN[0], item='生鲜', qty=12, amt=1200)]
    if not clean:
        out.append(dict(date=D(2026, 3, 3), doc='DB04', out=SN[4], inn=SN[4], item='错', qty=1, amt=100))
    return out


def bs_rows(clean):
    out = [dict(date=D(2025, 10, 20), doc='BS01', store=SN[0], item='水果', qty=5, amt=800, reason='过期'),
           dict(date=D(2025, 12, 5), doc='BS02', store=SN[2], item='面包', qty=3, amt=300),
           dict(date=D(2026, 2, 11), doc='BS03', store=SN[5], item='蔬菜', qty=9, amt=450, reason='腐烂')]
    if not clean:
        out.append(dict(date=D(2026, 2, 12), doc='BS04', store='火星店', item='?', qty=1, amt=50, reason='x'))
    return out


def kc_rows(clean):
    out = [dict(date=D(2025, 12, 31), store=SN[0], kind='盘亏', amt=1500, memo='年终盘点'),
           dict(date=D(2026, 1, 31), store=SN[1], kind='盘盈', amt=400),
           dict(date=D(2026, 2, 10), store=SN[2], kind='漏录进货', party=G3, amt=2000),
           dict(date=D(2026, 3, 15), store=SN[4], kind='其他调整', amt=-300)]
    if not clean:
        out.append(dict(date=D(2026, 3, 16), store=SN[4], kind='漏录进货', amt=500))
    return out


YK_STORE1 = {(2025, 10): 305000, (2025, 11): 311000, (2025, 12): 309500, (2026, 1): 312000, (2026, 2): 308000, (2026, 3): 315500}


def yk_rows(clean):
    out = [dict(store=SN[0], month=D(y, m, 28), amt=v, src='银豹库存') for (y, m), v in YK_STORE1.items()]
    out += [dict(store=SN[1], month=D(2025, 12, 31), amt=226000, src='盘点'), dict(store=SN[1], month=D(2026, 3, 31), amt=231000, src='银豹库存'),
            dict(store=SN[5], month=D(2026, 2, 1), amt=118000, src='盘点')]
    if not clean:
        out += [dict(store=SN[0], month=D(2025, 12, 1), amt=1, src='盘点'), dict(store=SN[1], month=D(2025, 9, 1), amt=2, src='盘点')]
    return out


def fy_rows(clean):
    out = [dict(date=D(2025, 10, 5), store=SN[0], cat='房租', amt=120000, months=12, party='房东王', memo='一年房租'),
           dict(date=D(2025, 11, 3), store=PUB, cat='通讯网络费', amt=3600, months=12, start=D(2025, 11, 1), party='银豹服务商', memo='银豹年费')]
    for k in range(9):
        out.append(dict(date=D(2025, 12, 31), store=SN[k], cat='水电费', amt=r2(2000 + 150 * k), party='电力公司', memo='12月电费'))
    out += [dict(date=D(2026, 1, 15), store=SN[2], cat='维修费', amt=2500, party='修理厂'),
            dict(date=D(2026, 2, 20), store=None, cat='差旅费', amt=1200, party='张三', memo='张三垫付'),
            dict(date=D(2026, 3, 1), store=SN[1], cat='场地租金收入', amt=6000, months=3, party='摊位租户李'),
            dict(date=D(2026, 3, 10), store=SN[4], cat='广告宣传费', amt=3000, start=D(2026, 4, 1), party='修理厂', memo='4月的广告')]
    if not clean:
        out += [dict(date=D(2026, 3, 11), store=SN[4], cat='付供应商货款', amt=100, party=G1),
                dict(date=D(2026, 3, 12), store=SN[4], cat='办公费', amt=100, party='不存在的人'),
                dict(date=D(2026, 3, 13), store=SN[4], cat='办公费', amt=100, months=0, party='修理厂'),
                dict(date=D(2025, 9, 30), store=SN[4], cat='办公费', amt=100, party='修理厂')]
    return out


def gz_rows(clean):
    out = []
    for (y, m) in MONTHS:
        for e in EMPS:
            row = dict(month=D(y, m, 1), emp=e[0], days=26, act=26)
            if e[0] == '收银3' and (y, m) == (2025, 12):
                row['act'] = 22                                        # absent 4 days
            if e[0] == '店长1':
                row['bonus'] = 1500 + 100 * m
            if e[0] == '收银5' and (y, m) == (2026, 1):
                row['ot'] = 300
                row['tax'] = 12.34                                     # typed over the estimate
            if e[0] == '经理丙' and (y, m) == (2026, 2):
                row['base'] = 9500                                     # this month only
            out.append(row)
    if not clean:
        out += [dict(month=D(2026, 3, 1), emp='店长2', days=26, act=26), dict(month=D(2026, 3, 1), emp='不存在', days=26, act=26),
                dict(month=D(2025, 9, 1), emp='店长2', days=26, act=26)]
    return out


GD_ROWS = [dict(no='GD1', store=SN[0], name='冷柜', kind='冷柜冷库', buy=D(2024, 6, 15), cost=60000, salv_rate=0.05, years=5),
           dict(no='GD2', store=PUB, name='配送车', kind='车辆', buy=D(2025, 12, 1), cost=90000, salv_rate=0.05, years=4),
           dict(no='GD3', store=SN[3], name='旧货架', kind='货架', buy=D(2023, 3, 10), cost=20000, salv_rate=0, years=5, disp=D(2026, 2, 15),
                disp_amt=1500),
           dict(no='GD4', store=SN[6], name='收银机', kind='收银设备', buy=D(2025, 11, 20), cost=12000, salv_rate=0.05, years=3)]
GD_BAD = [dict(no='GD5', store=SN[6], name='没原值', kind='其他', buy=D(2025, 11, 20), years=3)]
TX_ROWS = [dict(no='TX1', store=SN[1], name='门店装修', cost=120000, start=D(2024, 7, 1), months=36),
           dict(no='TX2', store=None, name='银豹系统部署', cost=6000, start=D(2026, 1, 1), months=12)]


def zj_rows(clean):
    """资金流水 rows: dict(date, acct, store, cat, party, ch, memo, inc, out, fee, peer)"""
    out = []
    z = lambda **kw: out.append(kw)
    pay_ch = [('现金', 0.25), ('微信', 0.30), ('支付宝', 0.20), ('银行卡', 0.10)]
    for i, (y, m) in enumerate(MONTHS[:-1]):
        ny, nm_ = MONTHS[i + 1]
        for k in range(9):
            mp = month_pos(k, y, m)
            base = mp['rev'] + mp['topup']
            d = D(ny, nm_, 5)
            if k == 8:                                     # no 支付方式 data: deposits on 未分渠道
                z(date=d, acct=CASH[k], cat='收银到账', ch='未分渠道', inc=r2(base * 0.9), memo='营业款')
                continue
            for ch, w in pay_ch:
                if k >= 6 and ch == '银行卡':
                    continue
                amt = r2(base * w)
                rate = CH_RATE.get(ch, 0)
                fee = r2(amt * rate)
                if ch == '现金':
                    z(date=d, acct=CASH[k], cat='收银到账', ch=ch, inc=amt, memo='现金营业款')
                elif k == 0 and ch == '微信':
                    z(date=d, acct='东门店微信', cat='收银到账', ch=ch, inc=r2(amt - fee), fee=fee, memo='东门店微信结算')
                elif k <= 2:
                    acct = {'微信': '总部微信', '支付宝': '总部支付宝', '银行卡': '总部基本户'}[ch]
                    z(date=d, acct=acct, store=SN[k], cat='收银到账', ch=ch, inc=r2(amt - fee), fee=fee, memo=f'{SN[k]}结算')
                else:
                    acct = {'微信': '总部微信', '支付宝': '总部支付宝', '银行卡': '总部基本户'}[ch]
                    z(date=d, acct=acct, store=PUB, cat='收银到账', ch=ch, inc=r2(amt - fee), fee=fee, memo='几家店一起结算')
            if k <= 5:
                amt = r2(base * 0.03)
                z(date=D(ny, nm_, 8), acct='总部基本户', store=PUB, cat='收银到账', ch='外卖平台', inc=r2(amt * 0.92), fee=r2(amt * 0.08),
                  memo='美团结算')
            z(date=D(ny, nm_, 6), acct=CASH[k], cat='内部转账', peer='总部基本户', out=r2(base * 0.24), memo='现金交总部')
        # 门店房租（店 2..9）、总部办公费、门店杂费、废品收入
        for k in range(1, 9):
            z(date=D(y, m, 10), acct='总部基本户', store=SN[k], cat='房租', out=r2(6000 + 500 * k), memo='房租')
        z(date=D(y, m, 12), acct='总部现金', cat='办公费', out=850, memo='办公用品')
        z(date=D(y, m, 15), acct=CASH[3], cat='门店杂费', out=r2(300 + 10 * m), memo='杂费')
        z(date=D(y, m, 20), acct=CASH[4], cat='废品收入', inc=r2(120 + m), memo='纸箱')
    for (y, m) in MONTHS:
        z(date=D(y, m, 25), acct='总部基本户', cat='付供应商货款', party=G1, out=r2(150000 + 1000 * m), memo='付货款')
        z(date=D(y, m, 26), acct='总部一般户', cat='付供应商货款', party=G2, out=r2(90000 + 500 * m), memo='付货款')
        z(date=D(y, m, 27), acct='总部基本户', cat='付供应商货款', party=G4, out=r2(100000), memo='付货款')
        z(date=D(y, m, 28), acct='总部基本户', cat='利息收入', inc=r2(80 + m))
    z(date=D(2025, 10, 5), acct='总部基本户', cat='付费用欠款', party='房东王', out=120000, memo='一年房租')
    z(date=D(2025, 10, 8), acct='总部基本户', cat='其他往来', party='房东王', out=10000, memo='押金')
    z(date=D(2025, 11, 1), acct='总部基本户', cat='借入款', party='借款人赵', inc=100000)
    z(date=D(2025, 11, 20), acct='总部基本户', cat='收客户欠款', party='团购客户甲', inc=6000)
    z(date=D(2025, 12, 1), acct='总部基本户', cat='股东投入', inc=200000)
    z(date=D(2025, 12, 2), acct='总部基本户', cat='购置设备装修', out=80000, memo='配送车首付')
    z(date=D(2026, 1, 5), acct='总部基本户', cat='购置设备装修', out=16000, memo='配送车尾款＋系统部署')
    z(date=D(2026, 1, 10), acct='总部现金', cat='售卡充值', inc=5000, memo='卖购物卡')
    z(date=D(2026, 1, 12), acct='总部基本户', cat='付费用欠款', party='电力公司', out=21000, memo='付电费')
    z(date=D(2026, 1, 22), acct='总部基本户', cat='收客户欠款', party='收银赊账', inc=8000, memo='赊账回款')
    z(date=D(2026, 2, 1), acct='总部基本户', cat='归还借款', party='借款人赵', out=50000)
    z(date=D(2026, 2, 16), acct='总部基本户', cat='资产处置收款', inc=1500, memo='卖旧货架')
    z(date=D(2026, 2, 25), acct='总部基本户', cat='付费用欠款', party='张三', out=1200, memo='报销')
    z(date=D(2026, 2, 26), acct='总部基本户', cat='付费用欠款', party='修理厂', out=2000, memo='修理费')
    z(date=D(2026, 3, 20), acct='总部基本户', cat='分红/股东取款', out=30000)
    z(date=D(2026, 3, 21), acct='老板代付', cat='业务招待费', out=800, memo='老板垫付')
    z(date=D(2026, 3, 22), acct='老板代付', store=SN[5], cat='维修费', out=2000, memo='老板垫付修冷柜')
    z(date=D(2026, 3, 23), acct='总部一般户', cat='内部转账', peer='总部基本户', inc=5000, memo='基本户转一般户（记在收的一边）')
    z(date=D(2026, 3, 24), acct=CASH[6], cat='维修费', out=350, memo='修门')
    # 发工资（上个月的实发）、缴社保个税 — amounts filled by the model at fill time
    return out


def zj_bad():
    return [dict(date=D(2026, 3, 1), acct='总部基本户', memo='没类别', out=100),
            dict(date=D(2026, 3, 2), acct='总部基本户', cat='内部转账', peer='不存在的账户', out=200),
            dict(date=D(2026, 3, 3), acct='总部基本户', cat='付供应商货款', out=300, memo='没写供应商'),
            dict(date=D(2025, 9, 30), acct='总部基本户', cat='办公费', out=50),
            dict(date=D(2026, 3, 4), acct='总部基本户', cat='办公费', inc=10, out=20),
            dict(date=D(2026, 3, 5), acct='总部现金', store='东门', cat='办公费', out=60),
            dict(date=D(2026, 3, 6), acct='总部微信', cat='收银到账', inc=70),
            dict(date=D(2026, 3, 7), acct='总部现金', cat='办公费', out=80, fee=1),
            dict(date=D(2026, 3, 8), acct='总部现金', cat='坏类别', out=90)]
