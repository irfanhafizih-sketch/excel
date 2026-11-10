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
LEVEL = [16000, 10500, 9000, 7500, 13000, 6000, 5000, 4500, 5500]       # daily 营业收入 level
TRUE_M = [0.21, 0.19, 0.23, 0.2, 0.18, 0.22, 0.24, 0.2, 0.21]           # 银豹 cost margin
LY_FRAC = [0.047, 0.115] + [0] * 7          # share of the 联营 counters in the takings (银豹 has no cost for their goods)

# 资金账户：名称、类型、所属、期初
ACCOUNTS = [('总部基本户', '银行', '总部', 600000), ('总部一般户', '银行', '总部', 80000), ('总部微信', '微信', '总部', 2000),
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
           ('短期借款', HQ): 200000, ('应付职工薪酬', HQ): 125000, ('代扣社保个税', HQ): 30000, ('实收资本', HQ): 1000000}

RATIOS = [(D(2025, 10, 1), [3, 2, 2, 1, 1, 1, 1, 1, 1]), (D(2026, 1, 1), [4, 3, 2, 1, 1, 1, 1, 1, 0])]
RATIOS_BAD = [(D(2026, 1, 20), [1, 1, 1, 1, 1, 1, 1, 1, 1]), (None, [1, 1])]

EXTRA_CATS = [('门店杂费', '费用', '测试加的类别')]
EXTRA_CATS_BAD = [('坏类别', '费用X', '类型不对')]

# 员工：姓名、门店、岗位、状态、基本、津贴、个人社保、个人公积金、公司社保、公司公积金
EMPS = []
for k in range(9):
    EMPS.append((f'店长{k + 1}', SN[k], '店长', '在职', 6000 + 200 * k, 800, 420, 200, 980, 200))
    EMPS.append((f'收银{k + 1}', SN[k], '收银员', '在职', 3200 + 50 * k, 200, 300, None, 700, None))
    EMPS.append((f'理货{k + 1}', SN[k], '理货员', '在职', 3000 + 30 * k, 150, 280, None, 650, None))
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
    cost = r2(rev * (1 - LY_FRAC[k]) * (1 - TRUE_M[k]) * rnd.uniform(0.98, 1.02))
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
            add(['销售汇总报表', None, '按门店按日'])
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
SPLIT = [('现金', None), ('微信支付', 0.33), ('支付宝', 0.22), ('银联卡', 0.10), ('储值卡', 0.045), ('积分抵现', 0.005), ('优惠券', 0.01),
         ('赊账', 0.01), ('美团外卖', 0.03)]                       # 现金 takes the rest (25 %)
P3_SPLIT = [('现金', 0.40), ('微信', 0.30), ('支付宝', 0.20), ('其他', 0.03), ('赊账', 0.05)]   # 98 %: 未分渠道 = 2 % + 其他 3 %
CH_OF = dict(METHOD_MAP)


def month_pos(k, y, m):
    tot = dict(rev=0, sales=0, disc=0, ret=0, cost=0, cnt=0, topup=0, gp=0)
    for d in days_of(y, m):
        p = pos_day(k, d)
        for key in tot:
            tot[key] += p[key]
    return {key: r2(v) for key, v in tot.items()}


def has_p3(k, y, m):
    """stores 7 and 8 paste the short 付款方式 layout (store 8 only from 2026-01)"""
    return k == 6 or (k == 7 and (y, m) >= (2026, 1))


def pos_base(k, y, m):
    """营业收入 + 会员充值 of the month as the entry reads it (the F3 / F4 layouts of stores 7..9 have no 会员充值)"""
    mp = month_pos(k, y, m)
    return r2(mp['rev'] + (mp['topup'] if k <= 5 else 0))


def pay_parts(k, y, m):
    """{银豹支付方式: amount} of store k in month (y, m) as pasted in 支付方式 ({} = not pasted)"""
    base = pos_base(k, y, m)
    if k <= 5:
        parts = {meth: r2(base * w) for meth, w in SPLIT[1:]}
        return {'现金': r2(base - sum(parts.values())), **parts}
    if has_p3(k, y, m):
        return {meth: r2(base * w) for meth, w in P3_SPLIT}
    return {}


def chan_amounts(k, y, m):
    """{收银渠道: amount} of store k in month (y, m); 未分渠道 = base − the methods mapped to a channel of its own"""
    out = {}
    for meth, amt in pay_parts(k, y, m).items():
        ch = CH_OF[meth]
        if ch != '未分渠道':
            out[ch] = r2(out.get(ch, 0) + amt)
    out['未分渠道'] = r2(pos_base(k, y, m) - sum(out.values()))
    return out


def zf_paste(clean):
    rows, ins = [], []

    def add(cells, st_in=None, d_in=None):
        rows.append(list(cells))
        ins.append(dict(st_in=st_in, d_in=d_in))
    for (y, m) in MONTHS:
        for k in (0, 1, 2):                                    # P1: one store per block, batch store / date
            parts = pay_parts(k, y, m)
            add(['支付方式汇总'])
            add(['支付方式', '笔数', '实收金额'])
            first = True
            for meth, amt in parts.items():
                add([meth, 100, amt], st_in=SN[k] if first else None, d_in=D(y, m, 1) if first else None)
                first = False
            add(['合计', None, r2(sum(parts.values()))])
            add([])
        add(['门店', '日期', '支付方式', '收款金额', '退款金额'])     # P2: stores 4..6, gross − refund
        for k in (3, 4, 5):
            for meth, amt in pay_parts(k, y, m).items():
                ref = 50.0 if meth == '微信支付' else 0
                add([SN[k], f'{y}-{m:02d}-01', meth, money_txt(amt + ref), money_txt(ref)])
        add([])
        for k in (6, 7):                                       # P3: 付款方式／金额, 98% only (未分 2%), store 8 from 2026-01
            if not has_p3(k, y, m):
                continue
            add(['付款方式', '金额'])
            first = True
            for meth, amt in pay_parts(k, y, m).items():
                add([meth, amt], st_in=SN[k] if first else None, d_in=D(y, m, 1) if first else None)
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
    days = (eom(y, m) - D(y, m, 1)).days + 1
    return r2(LEVEL[k] * (1 - LY_FRAC[k]) * (1 - TRUE_M[k]) * 16 * days / 30.4 * rnd.uniform(0.92, 1.08))   # two suppliers ≈ the cost of sales


JH_SUPS = [(G1, '2001'), (G2, '2002'), (G4, '2004')]


def jh_month(j, y, m):
    """this month's 进货 (list rows) from supplier j"""
    return r2(sum(jh_amount(k, y, m, j) for k in range(9) if (k + j) % 3 != 2))


def jh_paste(clean):
    rows, ins = [], []

    def add(cells, st_in=None, sup_pick=None):
        rows.append(list(cells))
        ins.append(dict(st_in=st_in, d_in=None, sup_pick=sup_pick))
    sups = JH_SUPS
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


LY_RATE = {L1: 0.18, L2: 0.08}


def ly_ret(r):
    """返还 (应付专柜) of a 联营结算 row as the entry computes it"""
    comm = r['comm'] if 'comm' in r else r2(r['sales'] * LY_RATE[r['party']])
    return r2(r['sales'] - comm - (r.get('fees') or 0))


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
    out += [dict(store=SN[1], month=D(2025, 12, 31), amt=226000, src='盘点'), dict(store=SN[1], month=D(2026, 3, 31), amt=210000, src='银豹库存'),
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
    last = MONTHS[-1]

    def arrive(d, acct, ch, amt, store=None, rate=0.0, memo=None):
        """收银到账 of `amt` (实收 + 手续费); rows after the last test month are left out (still 待到账)"""
        if (d.year, d.month) > last or not amt:
            return
        fee = r2(amt * rate)
        z(date=d, acct=acct, store=store, cat='收银到账', ch=ch, inc=r2(amt - fee), fee=fee or None, memo=memo)
    # 开账时还没到的营业款（9 月 30 日的）：10 月 2 日到
    arrive(D(2025, 10, 2), CASH[0], '现金', QC_DATA[('待到账营业款', 1)], memo='9月30日的现金营业款（开账时待到账）')
    arrive(D(2025, 10, 2), '总部微信', '微信', QC_DATA[('待到账营业款', 2)], store=SN[1], rate=CH_RATE['微信'],
           memo='9月30日的微信结算（开账时待到账）')
    for (y, m) in MONTHS:
        ny, nm_ = y + m // 12, m % 12 + 1
        d_mid, d_end, d_next = D(y, m, 16), eom(y, m), D(ny, nm_, 2)
        takeout = credit = 0
        for k in range(9):
            ch = chan_amounts(k, y, m)
            revs = [pos_day(k, d)['rev'] for d in days_of(y, m)]
            w_a = sum(revs[:15]) / sum(revs)                 # days 1..15 settle on the 16th
            w_c = 0.8 * revs[-1] / sum(revs)                 # 80 % of the last day's takings settle on the 2nd of next month
            takeout += ch.get('外卖平台', 0)
            credit += ch.get('赊账', 0)
            for c_, amt in ch.items():
                if c_ not in ('现金', '微信', '支付宝', '银行卡', '未分渠道') or not amt:
                    continue
                a_a, a_c = r2(amt * w_a), r2(amt * w_c)
                for d_, a_ in ((d_mid, a_a), (d_end, r2(amt - a_a - a_c)), (d_next, a_c)):
                    if c_ == '现金':
                        arrive(d_, CASH[k], c_, a_, memo='现金营业款')
                    elif c_ == '微信' and k == 0:
                        arrive(d_, '东门店微信', c_, a_, rate=CH_RATE[c_], memo='东门店微信结算')
                    elif c_ == '微信':
                        arrive(d_, '总部微信', c_, a_, store=SN[k], rate=CH_RATE[c_], memo=f'{SN[k][2:]}微信结算')
                    elif c_ == '支付宝' and k == 0:         # 东门店's own 支付宝 merchant: tagged, into the same account
                        arrive(d_, '总部支付宝', c_, a_, store=SN[0], rate=CH_RATE[c_], memo='东门店支付宝结算')
                    elif c_ == '支付宝':                    # one settlement for the other stores: 门店空着, split by what each has pending
                        arrive(d_, '总部支付宝', c_, a_, rate=CH_RATE[c_], memo='支付宝结算（几家店一起）')
                    elif c_ == '银行卡':
                        arrive(d_, '总部基本户', c_, a_, rate=CH_RATE[c_], memo='银联结算（几家店一起）')
                    elif pay_parts(k, y, m):                # 未分渠道 of a store with 支付方式 (其他 + the 2 % not exported)
                        arrive(d_, CASH[k], c_, a_, memo='其他付款方式')
                    else:                                   # no 支付方式 export: 30 % cash, 70 % to the bank (tagged with the store)
                        a_k = r2(a_ * 0.3)
                        arrive(d_, CASH[k], c_, a_k, memo='营业款（没导入支付方式）')
                        arrive(d_, '总部基本户', c_, r2(a_ - a_k), store=SN[k], rate=0.0038, memo='营业款（没导入支付方式）')
        arrive(D(ny, nm_, 8), '总部基本户', '外卖平台', r2(takeout), store=PUB, rate=0.08, memo=f'美团{m}月结算（扣8%佣金）')
        if (ny, nm_) <= last and credit:
            z(date=D(ny, nm_, 20), acct='总部基本户', cat='收客户欠款', party='收银赊账', inc=r2(credit * 0.9), memo=f'收{m}月的赊账')
        # 门店房租（店 2..9）、水电（12 月的在费用登记）、包装耗材，总部配送运费、办公费，门店杂费、废品收入
        for k in range(9):
            rev = month_pos(k, y, m)['rev']
            if k:
                z(date=D(y, m, 10), acct='总部基本户', store=SN[k], cat='房租', out=r2(6000 + 500 * k), memo='房租')
            if (y, m) != (2025, 12):
                z(date=D(y, m, 18), acct='总部基本户', store=SN[k], cat='水电费', out=r2(rev * 0.012), memo=f'{m}月水电')
            z(date=D(y, m, 19), acct='总部基本户', store=SN[k], cat='包装耗材', out=r2(rev * 0.003), memo='购物袋、保鲜膜')
        z(date=D(y, m, 22), acct='总部基本户', cat='运输费', out=r2(sum(month_pos(k, y, m)['rev'] for k in range(9)) * 0.004),
          memo='配送运费（几家店一起）')
        z(date=D(y, m, 12), acct='总部现金', cat='办公费', out=850, memo='办公用品')
        z(date=D(y, m, 15), acct=CASH[3], cat='门店杂费', out=r2(300 + 10 * m), memo='杂费')
        z(date=D(y, m, 20), acct=CASH[4], cat='废品收入', inc=r2(120 + m), memo='纸箱')
    # 16 号和月底：门店现金交总部、微信支付宝提现到基本户（上次以后到的）
    for (y, m) in MONTHS:
        for lo, hi in ((D(y, m, 1), D(y, m, 16)), (D(y, m, 17), eom(y, m))):
            for acct, memo in [(CASH[k], '现金交总部') for k in range(9)] + [('东门店微信', '微信提现'), ('总部微信', '微信提现'),
                                                                            ('总部支付宝', '支付宝提现')]:
                amt = r2(sum(r['inc'] for r in out if r.get('acct') == acct and r.get('cat') == '收银到账' and lo <= r['date'] <= hi))
                if amt:
                    z(date=hi, acct=acct, cat='内部转账', peer='总部基本户', out=amt, memo=memo)
    for i, (y, m) in enumerate(MONTHS):
        for j, (sname, _), acct, day in ((0, JH_SUPS[0], '总部基本户', 25), (1, JH_SUPS[1], '总部一般户', 26), (2, JH_SUPS[2], '总部基本户', 27)):
            if i == 0:
                amt = {G1: 80000, G2: 30000}.get(sname)          # 开账时欠的
            else:
                py, pm = MONTHS[i - 1]
                amt = r2(jh_month(j, py, pm) * 0.95)             # 上个月的货款付 95%
            if amt and acct == '总部一般户':
                z(date=D(y, m, day), acct='总部基本户', cat='内部转账', peer=acct, out=amt, memo='转到一般户付货款')
            if amt:
                z(date=D(y, m, day), acct=acct, cat='付供应商货款', party=sname, out=amt, memo='付货款')
        if i:                                                    # 上个月的联营返还（结算单 5 号出、15 号付）
            py, pm = MONTHS[i - 1]
            for r in ly_rows(True):
                if (r['d1'].year, r['d1'].month) == (py, pm):
                    z(date=D(y, m, 15), acct='总部基本户', cat='付供应商货款', party=r['party'], out=ly_ret(r), memo=f'付{pm}月联营返还')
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
            dict(date=D(2026, 3, 8), acct='总部现金', cat='坏类别', out=90),
            dict(date=D(2026, 3, 9), acct=CASH[8], cat='维修费', out=9000, memo='现金不够付')]


# ---------------------------------------------------------------------------------------------------- everything together
def payroll(y, m):
    """实发合计 and 代扣＋公司社保公积金 of month (y, m) as the entry computes them (the clean rows)"""
    emp = {e[0]: e for e in EMPS}
    net = wh = 0
    for r in gz_rows(True):
        if (r['month'].year, r['month'].month) != (y, m):
            continue
        e = emp[r['emp']]
        base, allow = r.get('base', e[4]), e[5] or 0
        soc_p, fund_p, soc_c, fund_c = e[6] or 0, e[7] or 0, e[8] or 0, e[9] or 0
        absent = r2(base / r['days'] * (r['days'] - r['act'])) if r['act'] < r['days'] else 0
        gross = r2(base + allow + r.get('ot', 0) + r.get('bonus', 0) - absent)
        tax = r['tax'] if 'tax' in r else r2(max(0, max((gross - soc_p - fund_p - TAX_FREE) * a - b for a, b in TAX_BRACKETS)))
        net += r2(gross - soc_p - fund_p - tax)
        wh += r2(soc_p + fund_p + tax + soc_c + fund_c)
    return r2(net), r2(wh)


# 10 号发上个月的工资、15 号交上个月的社保公积金个税（10 月付的是开账时欠的）
PAY = [(D(2025, 10, 10), '发工资', QC_DATA[('应付职工薪酬', HQ)]), (D(2025, 10, 15), '缴社保公积金个税', QC_DATA[('代扣社保个税', HQ)])]
for _i, (_y, _m) in enumerate(MONTHS[1:]):
    _net, _wh = payroll(*MONTHS[_i])
    PAY += [(D(_y, _m, 10), '发工资', _net), (D(_y, _m, 15), '缴社保公积金个税', _wh)]


def data(clean):
    """every table of the test books (clean: without the rows typed wrong on purpose)"""
    bad = (lambda lst: []) if clean else (lambda lst: lst)
    zj = zj_rows(clean) + [dict(date=d_, acct='总部基本户', cat=c_, out=a_, memo=c_) for d_, c_, a_ in PAY]
    zj.sort(key=lambda r: r['date'])
    return dict(parties=PARTIES + bad(PARTIES_BAD), ratios=RATIOS + bad(RATIOS_BAD), cats=CATEGORIES + EXTRA_CATS + bad(EXTRA_CATS_BAD),
                emps=EMPS + bad(EMPS_BAD), sk=sk_paste(clean), zf=zf_paste(clean), fl=fl_paste(clean), jh=jh_paste(clean),
                ly=ly_rows(clean), dz=dz_rows(clean), db=db_rows(clean), bs=bs_rows(clean), kc=kc_rows(clean), yk=yk_rows(clean),
                fy=fy_rows(clean), gz=gz_rows(clean), gd=GD_ROWS + bad(GD_BAD), tx=list(TX_ROWS), zj=zj + bad(zj_bad()))


CFG0 = dict(ly=LY_MODES[0], alloc=ALLOC_MODES[0], poscost=POSCOST_MODES[0])


def fill(wb, clean=False, cfg=None):
    """write the test data into an entry book built by entry107.build_entry()"""
    cfg = dict(CFG0, **(cfg or {}))
    d = data(clean)
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = TITLE
    jc[f'B{SET["open"]}'] = OPEN
    jc[f'B{SET["maker"]}'] = '测试'
    for k in ('ly', 'alloc', 'poscost'):
        jc[f'B{SET[k]}'] = cfg[k]
    for i in range(N_ST):
        st = STORES[i] if i < len(STORES) else (None,) * 7
        for k, v in zip(['name', 'ybname', 'ybno', 'inv0', 'margin', 'weight', 'area'], st):
            jc[f'{STc[k]}{ST0 + i}'] = v
        jc[f'{STc["note"]}{ST0 + i}'] = None
    for i in range(ACC1 - ACC0 + 1):
        a = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 4
        for k, v in zip(['name', 'type', 'unit', 'open'], a):
            jc[f'{ACCc[k]}{ACC0 + i}'] = v
        jc[f'{ACCc["note"]}{ACC0 + i}'] = None
    for i, (d0, rs) in enumerate(d['ratios']):
        jc[f'{RTc["start"]}{RT0 + i}'] = d0
        for k, v in enumerate(rs, 1):
            jc[f'{rt_col(k)}{RT0 + i}'] = v
    hs = wb[HS]
    for i, (name, _, _) in enumerate(CHANNELS):
        if name in CH_RATE:
            hs[f'{CHc["rate"]}{CH0 + i}'] = CH_RATE[name]
    lb = wb[LB]
    for i, c in enumerate(d['cats']):
        for k, v in zip(['name', 'type', 'note'], c):
            lb[f'{LBc[k]}{R0 + i}'] = v
    wl = wb[WL]
    for i, p in enumerate(d['parties']):
        for k, v in zip(['code', 'name', 'kind', 'mode', 'days', 'rate', 'ar0', 'ap0', 'ot0'], p):
            wl[f'{WLc[k]}{R0 + i}'] = v
        wl[f'{WLc["note"]}{R0 + i}'] = None
    qc = wb[QC]
    items = [x[0] for x in QC_ITEMS]
    for (item, u), v in QC_DATA.items():
        qc[f'{qc_col(u)}{QC0 + items.index(item)}'] = v

    def put(sh, C, rows, r0=R0):
        ws = wb[sh]
        for i, r in enumerate(rows):
            for k, v in r.items():
                if k in C and v is not None:
                    ws[f'{C[k]}{r0 + i}'] = v
    put(ZJ, ZJc, d['zj'])
    for sh, C, key in ((SK, SKc, 'sk'), (ZF, ZFc, 'zf'), (FL, FLc, 'fl'), (JH, JHc, 'jh')):
        ws = wb[sh]
        rows, ins = d[key]
        for i, (cells, inp_) in enumerate(zip(rows, ins)):
            for j, v in enumerate(cells):
                if v is not None and v != '':
                    c = ws.cell(R0 + i, 1 + j, v)
                    if isinstance(v, (dt.date, dt.datetime)):
                        c.number_format = 'yyyy-mm-dd'           # as the export shows it
            for k, v in inp_.items():
                if v is not None:
                    ws[f'{C[k]}{R0 + i}'] = v
    put(LY, LYc, d['ly'])
    ws = wb[DZ]
    for i, r in enumerate(d['dz']):
        for k in ('date', 'store', 'period', 'party', 'sales', 'due'):
            if r.get(k) is not None:
                ws[f'{DZc[k]}{DZ0 + i}'] = r[k]
        for name, v in r['ded'].items():
            ws[f'{DZc["d" + str(DED_ITEMS.index(name) + 1)]}{DZ0 + i}'] = v
    put(DB, DBc, d['db']); put(BS, BSc, d['bs']); put(KC, KCc, d['kc']); put(YK, YKc, d['yk']); put(FY, FYc, d['fy'])
    ws = wb[YG]
    for i, e in enumerate(d['emps']):
        for k, v in zip(['name', 'store', 'post', 'state', 'base', 'allow', 'soc_p', 'fund_p', 'soc_c', 'fund_c'], e):
            if v is not None:
                ws[f'{YGc[k]}{R0 + i}'] = v
    put(GZ, GZc, d['gz']); put(GD, GDc, d['gd']); put(TX, TXc, d['tx'])
