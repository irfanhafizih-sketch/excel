"""Made-up books for test109.py / 示范 (假资料, not the client's): 开账 2025-10-01, data 2025-10 .. 2026-03.
Five 主体 (甲贸易 一般纳税人, 乙电商 小规模, 丙科技 一般纳税人, 丁跨境 境外公司, 戊商行 个体户), four warehouses (甲 主仓、甲备货仓,
乙 二仓, 丁 马来海外仓), 18 stores (抖音 3, 京东 2, 淘宝 3, 拼多多 3, 视频号 2, TikTok Shop 2 USD, Shopee 2 MYR／PHP, 速卖通 1 USD; one
closed, one opened 2026-01, several shipping from another 主体's warehouse, one with another 主体's wallet), 25 SKUs (aliases, a numeric code,
names with spaces), monthly rates for USD／MYR／PHP (one PHP 记账汇率 left empty, two 月末汇率 left empty), 销售汇总 (monthly, one 淘宝 store
by day, foreign stores in 原币), 销售出库 pasted in ERP formats, 平台账单, 账单导入 in four formats, purchases, stock adjustments (opening,
盘盈 with / without amount, 盘亏, 报损, transfers across 主体 and within one, 其他), money in 20 accounts (withdrawals across currencies,
store payouts into a 收款工具, transfers between 主体, a private card, deposits), statement checks, openings and invoices; rows typed
wrong are added unless CLEAN."""
import datetime as dt
from layout109 import *

D = dt.date
T_ = dt.datetime
OPEN = D(2025, 10, 1)
TITLE = '示范电商（假资料）'
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
CLEAN = [False]


def mend(y, m):
    return D(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)


def r2(x):
    return round(x + 1e-9, 2)


COS = [('甲贸易', '示范甲贸易有限公司', '一般纳税人', None), ('乙电商', '示范乙电子商务有限公司', '小规模纳税人', None),
       ('丙科技', '示范丙科技有限公司', '一般纳税人', None), ('丁跨境', '示范丁跨境（香港）有限公司', '境外公司', '跨境店铺都在这里'),
       ('戊商行', '示范戊商行', '个体户', None)]
WHS = [('主仓', '甲贸易', '国内仓', '大部分店铺从这里发货'), ('二仓', '乙电商', None, None), ('马来海外仓', '丁跨境', '海外仓', 'Shopee 店发货'),
       ('甲备货仓', '甲贸易', '国内仓', '甲自己的另一个仓')]
ACCS = [  # name, 主体, type, currency, opening (原币), opening rate (typed), no, note
    ('甲基本户', '甲贸易', '公户', None, 300000, None, '6222 0000 0001', None), ('甲抖音钱包', '甲贸易', '平台钱包', None, 5000, None, None, None),
    ('甲抖音二店钱包', '甲贸易', '平台钱包', None, 0, None, None, '戊商行的抖音小店也结算到这里'), ('甲京东钱包', '甲贸易', '平台钱包', None, 1000, None, None, None),
    ('乙基本户', '乙电商', '公户', None, 120000, None, None, None), ('乙淘宝支付宝', '乙电商', '支付宝', None, 8000, None, None, '两家淘宝店共用'),
    ('乙拼多多钱包', '乙电商', '平台钱包', None, 0, None, None, None), ('丙基本户', '丙科技', '公户', None, 80000, None, None, None),
    ('丙支付宝', '丙科技', '支付宝', None, 0, None, None, None), ('丙视频号钱包', '丙科技', '平台钱包', None, 0, None, None, None),
    ('丁基本户', '丁跨境', '公户', None, 60000, None, None, None), ('丁TK钱包', '丁跨境', '平台钱包', 'USD', 2000, None, None, None),
    ('丁TK二店钱包', '丁跨境', '平台钱包', 'USD', 0, None, None, None), ('丁Shopee马来钱包', '丁跨境', '平台钱包', 'MYR', 1000, None, None, None),
    ('丁Shopee菲律宾钱包', '丁跨境', '平台钱包', 'PHP', 0, None, None, None), ('丁PingPong美元', '丁跨境', '收款工具', 'USD', 1000, 7.05, None, '期初汇率按实际'),
    ('丁连连人民币', '丁跨境', '收款工具', 'CNY', 0, None, None, None), ('戊基本户', '戊商行', '公户', None, 20000, None, None, None),
    ('老板私卡', '甲贸易', '私户', None, 0, None, None, '老板个人卡替公司付钱'), ('现金', '甲贸易', '现金', None, 5000, None, None, None)]
RATES = {  # currency → [(记账, 月末) per month 1..6]; None = left empty
    'USD': [(7.10, 7.11), (7.12, 7.14), (7.15, 7.17), (7.18, None), (7.16, 7.19), (7.20, 7.22)],
    'MYR': [(1.52, 1.525), (1.53, 1.54), (1.55, 1.55), (1.54, 1.545), (1.56, 1.56), (1.57, 1.58)],
    'PHP': [(0.1250, 0.1252), (0.1255, 0.1257), (None, 0.1258), (0.1262, None), (0.1260, 0.1263), (0.1265, 0.1268)],
}
SKUS = [  # code, name, 类别, 规格, 单位, alias1, alias2, alias3, 参考成本, 参考售价, 状态
    ('DL-C01', 'Type-C数据线 1米', '数据线', '1m', '条', 'TC1M-BK', None, None, 6.5, 19.9, None),
    ('DL-C02', 'Type-C数据线 2米', '数据线', '2m', '条', 'TC2M', None, None, None, 25.9, None),
    ('DL-L01', '苹果数据线 1米', '数据线', None, '条', None, None, None, None, 29.9, None),
    ('CD-20W', '20W 快充充电器', '充电器', '20W', '个', '1001', 'PD20W', None, None, 49, None),
    ('CD-65W', '65W 氮化镓充电器', '充电器', '65W', '个', None, None, None, None, 129, None),
    ('CB-10K', '充电宝 10000mAh', '充电宝', None, '个', 'PB10000', None, None, None, 99, None),
    ('CB-20K', '充电宝 20000mAh', '充电宝', None, '个', None, None, None, None, 149, None),
    ('EJ-BT1', '蓝牙耳机 青春版', '耳机', None, '副', 'TWS-Y1', 'TK-EAR-01', None, None, 89, None),
    ('EJ-BT2', '蓝牙耳机 降噪版', '耳机', None, '副', None, None, None, None, 199, None),
    ('YX-01', '桌面小音箱', '音箱', None, '个', None, None, None, None, 99, None),
    ('KM-IP15', 'iPhone15 手机壳', '手机壳膜', None, '个', None, None, None, None, 29, None),
    ('KM-MO15', 'iPhone15 钢化膜', '手机壳膜', None, '片', None, None, None, 1.2, 9.9, None),
    ('ZJ-01', '桌面手机支架', '支架', None, '个', None, None, None, None, 25, None),
    ('ZJ-02', '车载支架', '支架', None, '个', None, None, None, None, 39, None),
    ('JS-K01', '无线键鼠套装', '键鼠', None, '套', None, None, None, None, 129, None),
    ('JS-M01', '静音鼠标', '键鼠', None, None, None, None, None, None, 49, None),
    ('CD-W01', '智能手表 运动版', '智能穿戴', None, '个', None, None, None, None, 299, None),
    ('CD-W02', '智能手环', '智能穿戴', None, '个', None, None, None, None, 149, '停售'),
    (20001, 'OTG 转接头', '其他配件', None, '个', None, None, None, None, 9.9, None),
    ('QT-HUB', 'USB 扩展坞 4口', '其他配件', None, '个', None, None, None, None, 79, None),
    ('QT-SD', '读卡器', '其他配件', None, '个', None, None, None, None, 19, None),
    ('EJ-WR', '有线耳机', '耳机', None, '副', None, None, None, None, 29, None),
    ('DL-C03', 'Type-C数据线 编织款', '数据线', None, '条', None, None, None, None, 35, None),
    ('XP-NEW', '新品 无线充电器', '充电器', None, '个', None, None, None, 30, 99, None),
    ('XP-NOREF', '新品 磁吸支架', '支架', None, '个', None, None, None, None, 59, None),
]
SKUS_BAD = [('DL-C01', '重复的数据线', '数据线', None, None, None, None, None, None, None, None, '编码重复'),
            ('BAD-AL', '别名撞了', '支架', None, None, 'CD-65W', None, None, None, None, None, '别名编码跟别的'),
            ('NO-NAME', None, None, None, None, None, None, None, None, None, None, '没填商品名称')]
COST = {'DL-C01': 5.0, 'DL-C02': 7.0, 'DL-L01': 9.0, 'CD-20W': 18.0, 'CD-65W': 45.0, 'CB-10K': 40.0, 'CB-20K': 65.0, 'EJ-BT1': 35.0,
        'EJ-BT2': 80.0, 'YX-01': 50.0, 'KM-IP15': 4.0, 'KM-MO15': 1.0, 'ZJ-01': 8.0, 'ZJ-02': 12.0, 'JS-K01': 55.0, 'JS-M01': 20.0,
        'CD-W01': 120.0, 'CD-W02': 60.0, 20001: 3.0, 'QT-HUB': 28.0, 'QT-SD': 6.0, 'EJ-WR': 10.0, 'DL-C03': 8.0, 'XP-NOREF': 25.0}
STORES = [
    dict(name='甲·抖音旗舰店', co='甲贸易', plat='抖音', wallet='甲抖音钱包', wh='主仓', weight=3, r0=20000, d0=5000, note='账单导入（中文）'),
    dict(name='甲·抖音二店', co='甲贸易', plat='抖音', wallet='甲抖音二店钱包', wh='主仓', weight=1),
    dict(name='戊·抖音小店', co='戊商行', plat='抖音', wallet='甲抖音二店钱包', wh='主仓', weight=1, note='用甲的钱包、甲的仓库'),
    dict(name='甲·京东自营店', co='甲贸易', plat='京东', wallet='甲京东钱包', wh='主仓', rate=0.07, weight=2, d0=10000, note='账单导入（收入／支出）'),
    dict(name='乙·京东店', co='乙电商', plat='京东', wh='二仓', cyc=20, weight=1, note='回款直接进银行'),
    dict(name='乙·淘宝店', co='乙电商', plat='淘宝', wallet='乙淘宝支付宝', wh='二仓', weight=2, r0=6000, note='2026 年 1 月按天记'),
    dict(name='乙·淘宝二店', co='乙电商', plat='淘宝', wallet='乙淘宝支付宝', wh='二仓', state='停用', note='2025 年底关了'),
    dict(name='丙·淘宝店', co='丙科技', plat='淘宝', wallet='丙支付宝', wh='主仓', weight=1),
    dict(name='乙·拼多多店', co='乙电商', plat='拼多多', wallet='乙拼多多钱包', wh='二仓', rate='0.6%', weight=1),
    dict(name='乙·拼多多二店', co='乙电商', plat='拼多多', wallet='乙拼多多钱包', wh='二仓', weight=1),
    dict(name='丙·拼多多店', co='丙科技', plat='拼多多', wh='主仓', cyc=30, weight=1, note='回款直接进银行'),
    dict(name='丙·视频号店', co='丙科技', plat='视频号', wallet='丙视频号钱包', wh='主仓', weight=2),
    dict(name='丙·视频号二店', co='丙科技', plat='视频号', wallet='丙视频号钱包', wh='主仓', weight=1, opend=D(2026, 1, 5)),
    dict(name='丁·TikTok美国店', co='丁跨境', plat='TikTok Shop', site='美国', wallet='丁TK钱包', wh='主仓', weight=3, r0=1500,
         note='账单导入（英文，带余额）'),
    dict(name='丁·TikTok二店', co='丁跨境', plat='TikTok Shop', site='美国', wallet='丁TK二店钱包', wh='主仓', weight=1),
    dict(name='丁·Shopee马来店', co='丁跨境', plat='Shopee', cur='MYR', site='马来西亚', wallet='丁Shopee马来钱包', wh='马来海外仓', weight=2,
         d0=500, note='账单导入（Credit／Debit）'),
    dict(name='丁·Shopee菲律宾店', co='丁跨境', plat='Shopee', cur='PHP', site='菲律宾', wallet='丁Shopee菲律宾钱包', wh='马来海外仓', weight=1),
    dict(name='丁·速卖通店', co='丁跨境', plat='速卖通', site='全球', wh='主仓', weight=1, note='放款到收款工具'),
]
STORES_BAD = [dict(name='坏店铺', co='甲贸易', plat='亚马逊', hint='平台不在【基础资料】④ 平台'),
              dict(name='甲·京东自营店', co='甲贸易', plat='京东', hint='店铺名称重复'),
              dict(name='丁·Shopee泰国店', co='丁跨境', plat='Shopee', site='泰国', hint='币种没选'),
              dict(name='丁·错钱包店', co='丁跨境', plat='TikTok Shop', wallet='丁Shopee马来钱包', hint='结算账户（钱包）的币种跟店铺不一样')]
PARTIES = [  # name, type, default 主体, need invoice
    ('深圳数码厂', '供应商', '甲贸易', None), ('东莞配件厂', '供应商', None, None), ('义乌包材', '供应商', '乙电商', '否'),
    ('跨境货代', '快递物流', '丁跨境', None), ('示范快递', '快递物流', None, None), ('张老板', '股东', None, None), ('李员工', '员工', '甲贸易', None),
    ('小额贷款公司', '借款方', '乙电商', None), ('房东', '其他', None, None)]
PARTIES_BAD = [('没类型的单位', None, None, None, '类型没选')]
OPENINGS = [  # item, 主体, party, amount
    ('应付账款', '甲贸易', '深圳数码厂', 50000), ('应付账款', '乙电商', '东莞配件厂', -3000), ('其他往来', '甲贸易', '李员工', 2000),
    ('短期借款', '乙电商', '小额贷款公司', 30000), ('店铺费用', '甲贸易', None, 8000), ('店铺费用', '丁跨境', None, -1500),
    ('内部往来', '甲贸易', None, 15000), ('内部往来', '丁跨境', None, -15000),
    ('实收资本', '甲贸易', None, 300000), ('实收资本', '乙电商', None, 100000), ('实收资本', '丙科技', None, 80000),
    ('实收资本', '丁跨境', None, 50000), ('实收资本', '戊商行', None, 20000)]
OPENINGS_BAD = [dict(item='应付账款', co='甲贸易', party=None, amt=100, hint='应付账款、其他往来要选往来单位'),
                dict(item='利润', co='甲贸易', party=None, amt=100, hint='项目只选')]
KW_EXTRA = [('抖音', '达人佣金', '推广物流扣费', '抖音的达人佣金算推广'), ('TikTok Shop', 'Affiliate commission', '平台扣费', None),
            ('Shopee', 'Shipping fee rebate', '推广物流扣费', '运费补贴冲运费')]
KW_BAD = [(None, None, '平台扣费', '没填关键词'), ('京东', '京豆', '乱写的', '项目只选')]

# ---------------------------------------------------------------- 销售汇总
BASE = [120000, 30000, 20000, 90000, 40000, 50000, 8000, 25000, 35000, 15000, 18000, 28000, 12000, 15000, 4000, 30000, 400000, 6000]


def xs_rows():
    rows = []
    for k, (y, m) in enumerate(MONTHS):
        e = mend(y, m)
        for si, S in enumerate(STORES):
            b = BASE[si]
            if si == 6 and k > 0:
                continue                                                    # 乙·淘宝二店 only Oct 2025
            if si == 12 and (y, m) < (2026, 1):
                continue                                                    # 丙·视频号二店 opened 2026-01
            gmv = round(b * (1 + 0.04 * k))
            row = dict(date=e, store=S['name'], orders=int(gmv / 60), pcs=int(gmv / 45), gmv=gmv, disc=r2(gmv * 0.02), refund=r2(gmv * 0.03),
                       ad=round(gmv * 0.06), ship=round(gmv * 0.04), oth=round(gmv * 0.01))
            if si == 5 and (y, m) == (2026, 1):
                for d in range(1, 32):
                    g = round(b * 1.12 / 31 * (1 + (d % 5) * 0.1))
                    rows.append(dict(date=D(2026, 1, d), store=S['name'], orders=int(g / 60), gmv=g, disc=r2(g * 0.02), refund=r2(g * 0.03),
                                     ad=round(g * 0.06), ship=round(g * 0.04), note='按天记'))
                continue
            if si == 3 and (y, m) == (2025, 12):
                row['fee'] = 6000
                row['note'] = '平台实际扣的'
            rows.append(row)
    return rows


XS_BAD = [dict(date=D(2025, 9, 30), store='甲·抖音旗舰店', gmv=1000, hint='（开账以前的'),
          dict(date=D(2026, 1, 31), store='不存在的店', gmv=1000, hint='店铺不在【店铺】表'),
          dict(date=D(2026, 1, 31), store='甲·抖音二店', gmv='一千', hint='金额、数量要填数字'),
          dict(date=D(2026, 1, 31), store='坏店铺', gmv=100, hint='【店铺】表这家店那一行有问题'),
          dict(date=D(2026, 2, 28), store='丙·拼多多店', gmv=100, disc=200, hint='注意：优惠、退款比销售额还多'),
          dict(date=D(2026, 1, 31), store='乙·淘宝二店', gmv=500, hint='注意：这家店已经停用'),
          dict(date=D(2025, 12, 31), store='丙·视频号二店', gmv=100, hint='注意：日期早于这家店的开店日期')]

# ---------------------------------------------------------------- 销售出库（贴上：ERP、平台导出）
# store index → [(sku code, qty per month)]
OUT_PLAN = {0: [('DL-C01', 300), ('CD-20W', 120), ('EJ-BT1', 80)], 1: [('KM-IP15', 150), ('ZJ-01', 60)], 2: [('DL-C01', 80), ('KM-IP15', 50)],
            3: [('CB-10K', 60), ('CD-65W', 40), ('JS-K01', 20)], 4: [('DL-C02', 100), ('JS-M01', 30)], 5: [('KM-MO15', 400), ('DL-C02', 60)],
            6: [('KM-MO15', 100)], 7: [('ZJ-02', 30), ('QT-SD', 40)], 8: [('KM-MO15', 300), ('DL-C02', 50)], 9: [('JS-M01', 20)],
            10: [('EJ-WR', 60), (20001, 100)], 11: [('YX-01', 25), ('QT-HUB', 30)], 12: [('DL-L01', 40)], 13: [('EJ-BT1', 90), ('CD-W01', 15)],
            14: [('CB-20K', 20)], 15: [('EJ-BT1', 40), ('CB-10K', 30)], 16: [('EJ-BT2', 15)], 17: [('CD-65W', 25), ('DL-C03', 40)]}


def out_lines():
    """(date, store index, sku code, qty, ret) for every store and month (the model and the paste blocks both use these)"""
    out = []
    for k, (y, m) in enumerate(MONTHS):
        for si, plan in OUT_PLAN.items():
            if si == 6 and k > 0:
                continue
            if si == 12 and (y, m) < (2026, 1):
                continue
            for j, (sku, q) in enumerate(plan):
                d = D(y, m, min(28, 10 + 5 * j + si % 7))
                qty = int(q * 8 * (1 + 0.05 * k))
                ret = 2 if (si + k + j) % 4 == 0 else 0
                out.append((d, si, sku, qty, ret))
    return out


def _txt(n):
    return f'{n:,}' if n >= 1000 else n


def ck_paste():
    """the 销售出库 sheet from row 4: our own header first (row 4), a few rows typed by hand, then pasted exports.
    Every row: dict(cells=[A..P], st_in, d_in, w_in)"""
    L = out_lines()
    names = {s[0]: s[1] for s in SKUS}
    rows = []
    hdr = lambda cells, **kw: rows.append(dict(cells=list(cells) + [None] * (16 - len(cells)), **kw))
    hdr(CK_PREFILL)
    # typed by hand under our header
    hdr([D(2025, 10, 5), '甲·抖音旗舰店', 'QT-HUB', None, 10, None, None, '手填的'])
    hdr([D(2025, 10, 6), '甲·京东自营店', None, '无线键鼠套装', 5, None, '主仓', '只写了名称'])
    hdr([D(2025, 11, 8), '丙·淘宝店', 'PB10000', None, 12, 1, None, '别名编码'])
    hdr([D(2025, 12, 9), '乙·京东店', 'XP-NOREF', None, 6, None, None, '还没进货就卖了'])
    hdr([D(2026, 1, 9), '乙·京东店', 'XP-NOREF', None, 4, None, None, None])
    hdr([D(2026, 2, 9), '甲·抖音二店', 'XP-NEW', None, 3, None, None, '没进货，按参考成本'])
    # batch 1: ERP export, domestic 2025-10 .. 2025-12, shuffled columns, text dates with time, text numbers, a total row
    hdr(['销售出库明细（ERP 导出）2025年第四季度'])
    hdr(['店铺名称', '发货时间', '货品名称', '商家编码', '发货数量', '退货数量', '备注', '发货仓库'])
    tot = 0
    for d, si, sku, q, r in L:
        if si < 13 and d < D(2026, 1, 1):
            code = sku
            nm_ = names[sku]
            if sku == 'DL-C01' and si == 0:
                code = 'TC1M-BK'                                         # 别名编码
            if sku == 20001:
                code = 20001                                             # 数字编码
            hdr([STORES[si]['name'], f'{d:%Y-%m-%d} 18:30:00', nm_, code, _txt(q), r or None, None, None])
            tot += q
    hdr(['合计', None, None, None, _txt(tot), None, None, None])
    # batch 2: domestic 2026-01 .. 2026-03, other column names, no warehouse column
    hdr(['付款时间', '来源店铺', '规格编码', '商品标题', '销售数量', '退款数量'])
    for d, si, sku, q, r in L:
        if si < 13 and d >= D(2026, 1, 1) and si != 5:
            code = sku
            if sku == 'CD-20W':
                code = 'PD20W'
            hdr([d, STORES[si]['name'], code, names[sku], q, r or None])
    hdr([D(2026, 2, 12), '甲·抖音旗舰店', 'ZJ-01', '桌面手机支架', 7, None])        # same batch, same day, same SKU: both count
    hdr([D(2026, 2, 12), '甲·抖音旗舰店', 'ZJ-01', '桌面手机支架', 3, None])
    # batch 3: no store column (store typed on the right, on the header row), only 乙·淘宝店 2026
    hdr(['日期', 'SKU', '商品名称', '数量'], st_in='乙·淘宝店')
    for d, si, sku, q, r in L:
        if si == 5 and d >= D(2026, 1, 1):
            hdr([f'{d:%Y/%m/%d}', sku, None, q - r])
    hdr(['2026/03/15', None, '  Type-C数据线   编织款 ', 4])                         # name with extra spaces (TRIM)
    # batch 4: cross-border (English), shop name in the export, warehouse given
    hdr(['Order date', 'Seller SKU', 'Product name', 'Quantity', 'Returned quantity', 'Shop name', 'Warehouse'])
    for d, si, sku, q, r in L:
        if si >= 13:
            code = 'TK-EAR-01' if (sku == 'EJ-BT1' and si == 13) else sku
            hdr([d, code, names[sku], q, r or None, STORES[si]['name'], STORES[si]['wh']])
    hdr([D(2026, 3, 20), 'UNKNOWN-9', '不认识的商品', 5, None, '丁·TikTok美国店', '主仓'])     # SKU 认不出
    hdr([D(2025, 9, 28), 'EJ-BT1', None, 5, None, '丁·TikTok美国店', '主仓'])               # 开账以前
    hdr([D(2026, 3, 22), 'CB-20K', None, 2, 5, '丁·TikTok二店', '主仓'])                     # 退货比出库多
    # batch 5: batch 1 pasted again (the first 6 data rows): left out
    hdr(['店铺名称', '发货时间', '货品名称', '商家编码', '发货数量', '退货数量', '备注', '发货仓库'])
    n = 0
    for d, si, sku, q, r in L:
        if si < 13 and d < D(2026, 1, 1) and n < 6:
            code = 'TC1M-BK' if (sku == 'DL-C01' and si == 0) else sku
            hdr([STORES[si]['name'], f'{d:%Y-%m-%d} 18:30:00', names[sku], code, _txt(q), r or None, None, None])
            n += 1
    if not CLEAN[0]:
        hdr(['发货日期', '店铺', 'SKU编码', '出库数量'])
        hdr(['昨天', '甲·抖音旗舰店', 'DL-C01', 3])                                    # 日期认不出
        hdr([D(2026, 3, 5), '不存在的店铺', 'DL-C01', 3])                               # 店铺认不出
        hdr([D(2026, 3, 5), '甲·抖音旗舰店', 'DL-C01', '三个'])                          # 数量认不出
        hdr([D(2026, 3, 5), '甲·抖音旗舰店', 'DL-C01', 2], w_in='不存在的仓')             # 仓库认不出
    for r in rows:
        r.setdefault('st_in', None)
        r.setdefault('d_in', None)
        r.setdefault('w_in', None)
    return rows


# ---------------------------------------------------------------- 平台账单（手填）
MANUAL = [1, 2, 5, 6, 7, 8, 9, 11, 12, 14, 16]          # stores (index) that use 平台账单
IMPORT = [0, 3, 13, 15]                                 # stores that use 账单导入


def store_rate(si):
    S = STORES[si]
    r = S.get('rate')
    if r is None:
        return {'抖音': 0.05, '京东': 0.08, '淘宝': 0.006, '拼多多': 0.006, '视频号': 0.02, 'TikTok Shop': 0.08, 'Shopee': 0.10, '速卖通': 0.08}[S['plat']]
    if isinstance(r, str):
        return float(r.rstrip('%')) / 100
    return r


def month_sales():
    """(store index, y, m) → (net, fee) as the formulas work them out (原币)"""
    out = {}
    names = {S['name']: i for i, S in enumerate(STORES)}
    for r in xs_rows():
        si = names[r['store']]
        net = r2(r.get('gmv', 0) - r.get('disc', 0) - r.get('refund', 0))
        fee = r['fee'] if 'fee' in r else r2(net * store_rate(si))
        key = (si, r['date'].year, r['date'].month)
        a, b = out.get(key, (0, 0))
        out[key] = (r2(a + net), r2(b + fee))
    return out


def settle_plan(si, k):
    """(settle, fee) of store si in month k: last month's sales (and the 期初未结算 in the first month)"""
    sales = month_sales()
    py, pm = MONTHS[k - 1] if k else (2025, 9)
    net, fee = sales.get((si, py, pm), (0, 0))
    if k == 0:
        net = r2(net + STORES[si].get('r0', 0))
    return net, fee


def zd_rows():
    out = []
    for k, (y, m) in enumerate(MONTHS):
        for si in MANUAL:
            if si == 8 and (y, m) == (2026, 2):
                continue                                                    # 乙·拼多多店 Feb bill missing → 超期
            net, fee = settle_plan(si, k)
            if si == 8 and (y, m) == (2026, 3):
                n2, f2 = settle_plan(si, 4)
                net, fee = r2(net + n2), r2(fee + f2)
            if net == 0 and fee == 0:
                continue
            row = dict(date=D(y, m, 12), store=STORES[si]['name'], settle=net, pfee=fee)
            if si == 5:
                row['refund'] = 300
                row['settle'] = r2(net + 300)
                if (y, m) == (2026, 1):
                    row['pinc'] = 500
            if si == 8:
                row['adpay'] = 1000 * (2 if (y, m) == (2026, 3) else 1)
            if si == 1 and (y, m) == (2025, 12):
                row['pen'] = 300
            if si == 16 and k == 0:
                row['dep'] = 20000
            if si == 14 and (y, m) == (2026, 1):
                row['pfee'] = r2(fee + 5)                                   # 实际扣的跟记的不一样
            out.append(row)
    out.append(dict(date=D(2026, 2, 20), store='甲·京东自营店', settle=1200, pfee=84, note='这个月账单导入也有（两边都记）'))
    return out


ZD_BAD = [dict(date=D(2026, 2, 12), store='乙·京东店', settle=100, hint='这家店没设结算账户'),
          dict(date=D(2026, 2, 12), store='乙·淘宝店', hint='没填金额', note='只写了备注')]

# ---------------------------------------------------------------- 账单导入（贴上：平台资金流水）
WD = {0: [3000, 90000, 100000, 100000, 115000, 110000], 3: [0, 70000, 80000, 75000, 85000, 80000],
      13: [0, 11000, 13000, 12000, 13000, 12000], 15: [0, 15000, 20000, 18000, 20000, 18000]}      # 钱包提现（原币）per month


def import_lines():
    """per import store: list of (datetime, type, note, amount, project) in time order (the wallet opening is the account's)"""
    out = {}
    for si in IMPORT:
        L = []
        for k, (y, m) in enumerate(MONTHS):
            net, fee = settle_plan(si, k)
            if si == 3 and (y, m) == (2025, 10):
                net, fee = 0, 0
            if net:
                L.append((T_(y, m, 5, 10, 0, 0), {0: '订单结算', 3: '货款结算', 13: 'Order settlement', 15: 'Order income'}[si], '',
                          net, 1))
            if fee:
                L.append((T_(y, m, 5, 10, 0, 1), {0: '技术服务费', 3: '平台佣金', 13: 'Commission', 15: 'Transaction fee'}[si], '',
                          -fee, 2))
            if si == 0 and net:
                L.append((T_(y, m, 8, 9, 0, 0), '达人佣金', '直播达人', -r2(net * 0.03), 4))
                L.append((T_(y, m, 9, 9, 0, 0), '售后退款', '', -800, 3))
                if k == 1:
                    L.append((T_(y, m, 11, 9, 0, 0), '保证金冻结', '', -2000, 10))
                    L.append((T_(y, m, 25, 9, 0, 0), '保证金解冻', '', 2000, 10))
                if k == 2:
                    L.append((T_(y, m, 18, 9, 0, 0), '神秘调整', '看不懂的', 66, 0))       # 没分类
                if k == 3:
                    L.append((T_(y, m, 19, 9, 0, 0), '活动返现', '', 150, 'manual'))     # 手选 其他收入
            if si == 3:
                L.append((T_(y, m, 9, 11, 0, 0), '违规扣款', '', -200, 5))
                if k == 4:
                    L.append((T_(y, m, 21, 11, 0, 0), '活动补贴', '', 600, 6))
            if si == 13 and net:
                L.append((T_(y, m, 7, 8, 0, 0), 'Affiliate commission', '', -r2(net * 0.05), 2))
                L.append((T_(y, m, 9, 8, 0, 0), 'Ads payment', '', -300, 4))
                if k == 2:
                    L.append((T_(y, m, 23, 8, 0, 0), 'Seller deposit', '', -500, 7))
            if si == 15:
                L.append((T_(y, m, 8, 12, 0, 0), 'Shipping fee rebate', '', 120, 4))
                L.append((T_(y, m, 10, 12, 0, 0), 'Refund to buyer', '', -400, 3))
            w = WD[si][k]
            if w:
                L.append((T_(y, m, 26, 15, 0, 0), {0: '提现', 3: '提现到银行', 13: 'Withdrawal to bank', 15: 'Withdrawal'}[si], '', -w, 8))
        out[si] = sorted(L, key=lambda x: x[0])
    return out


def wallet_opening(si):
    acc = STORES[si].get('wallet')
    return [a[4] for a in ACCS if a[0] == acc][0] or 0


def dr_paste():
    """the 账单导入 sheet from row 4: a title row, then four export formats (store typed on the right where the export has none),
    one batch pasted twice, a few broken rows. Every row: dict(cells=[A..T], st_in, pj_in)"""
    L = import_lines()
    rows = []
    add = lambda cells, **kw: rows.append(dict(cells=list(cells) + [None] * (20 - len(cells)), **kw))
    add(['抖店资金流水（2025年10月～2026年3月）'])
    # format A: 抖店（中文：动账方向＋动账金额＋账户余额＋动账流水号）
    bal = wallet_opening(0)
    fa = []
    for i, (t, typ, nt, amt, pj) in enumerate(L[0]):
        bal = r2(bal + amt)
        fa.append([f'{t:%Y-%m-%d %H:%M:%S}', f'DY{t:%y%m%d}{i:04d}', '出' if amt < 0 else '入', abs(amt), bal, typ, nt or None])
    head_a = ['动账时间', '动账流水号', '动账方向', '动账金额', '账户余额', '业务类型', '备注']
    add(head_a, st_in='甲·抖音旗舰店')
    for i, c in enumerate(fa):
        add(c, pj_in='其他收入' if L[0][i][4] == 'manual' else None)
    add(['合计', None, None, None, None, None, None])
    # the 2025-11 part of format A pasted again: left out (same 流水号)
    add(head_a, st_in='甲·抖音旗舰店')
    for i, c in enumerate(fa):
        if c[0].startswith('2025-11'):
            add(c)
    # format B: 京东（中文：收入金额、支出金额、余额，没有流水号；导出里有店铺栏）
    bal = wallet_opening(3)
    add(['交易时间', '店铺名称', '账务类型', '收入金额', '支出金额', '账户余额', '说明'])
    for t, typ, nt, amt, pj in L[3]:
        bal = r2(bal + amt)
        add([t, '甲·京东自营店', typ, amt if amt > 0 else None, -amt if amt < 0 else None, bal, nt or None])
    # format C: TikTok Shop（英文：Amount 带正负、Balance、Transaction ID）
    bal = wallet_opening(13)
    add(['Transaction time', 'Transaction ID', 'Type', 'Amount', 'Balance', 'Details'], st_in='丁·TikTok美国店')
    for i, (t, typ, nt, amt, pj) in enumerate(L[13]):
        bal = r2(bal + amt)
        shown = bal + (12.5 if (t.year, t.month) == (2026, 3) and pj == 8 else 0)     # 3 月平台显示的余额跟我们的对不上
        add([t, f'TK{t:%y%m%d}{i:03d}', typ, amt, round(shown, 2), nt or None])
    # format D: Shopee（英文：Credit／Debit，没有余额也没有流水号；有币种栏）
    add(['Date', 'Description', 'Credit', 'Debit', 'Currency'], st_in='丁·Shopee马来店')
    for t, typ, nt, amt, pj in L[15]:
        add([f'{t:%Y/%m/%d}', typ, amt if amt > 0 else None, -amt if amt < 0 else None, 'MYR'])
    if not CLEAN[0]:
        add([f'{D(2026, 3, 29):%Y/%m/%d}', 'Order income', 99, None, 'USD'])                       # 币种跟店铺不一样
        add(['动账时间', '动账金额', '业务类型'], st_in='甲·抖音旗舰店')
        add(['昨天', 50, '订单结算'])                                                              # 日期认不出
        add(['2026-03-03 10:00:00', 'abc', '订单结算'])                                            # 金额认不出
        add(['2025-09-30 10:00:00', 70, '订单结算'])                                               # 开账以前
        add(['2026-03-04 10:00:00', 30, '订单结算'], pj_in='乱选的')                                # 项目不对
    for r in rows:
        r.setdefault('st_in', None)
        r.setdefault('pj_in', None)
    return rows


# ---------------------------------------------------------------- 采购入库
def cg_rows():
    rows = []
    plan = [('主仓', '深圳数码厂', 'DL-C01', 900), ('主仓', '深圳数码厂', 'CD-20W', 300), ('主仓', '深圳数码厂', 'EJ-BT1', 400),
            ('主仓', '东莞配件厂', 'KM-IP15', 500), ('主仓', '东莞配件厂', 'ZJ-01', 300), ('主仓', '深圳数码厂', 'CB-10K', 200),
            ('主仓', '深圳数码厂', 'CD-65W', 150), ('主仓', '东莞配件厂', 'JS-K01', 60), ('二仓', '东莞配件厂', 'DL-C02', 500),
            ('二仓', '东莞配件厂', 'KM-MO15', 1500), ('二仓', '东莞配件厂', 'JS-M01', 100), ('主仓', '东莞配件厂', 'ZJ-02', 100),
            ('主仓', '东莞配件厂', 'QT-SD', 150), ('主仓', '深圳数码厂', 'EJ-WR', 200), ('主仓', '东莞配件厂', 20001, 300),
            ('主仓', '深圳数码厂', 'YX-01', 80), ('主仓', '东莞配件厂', 'QT-HUB', 100), ('主仓', '深圳数码厂', 'DL-L01', 150),
            ('主仓', '深圳数码厂', 'CD-W01', 50), ('马来海外仓', '深圳数码厂', 'EJ-BT1', 150), ('马来海外仓', '深圳数码厂', 'CB-10K', 100),
            ('马来海外仓', '深圳数码厂', 'EJ-BT2', 40), ('主仓', '深圳数码厂', 'CB-20K', 60), ('主仓', '东莞配件厂', 'DL-C03', 120)]
    for k, (y, m) in enumerate(MONTHS):
        for j, (wh, sup, sku, q) in enumerate(plan):
            if (j + k) % 3 == 2:
                continue
            price = COST[sku] * (1 + 0.02 * ((k + j) % 4))
            d = D(y, m, 3 + j % 20)
            show = sku
            if sku == 'CB-10K' and wh == '主仓':
                show = 'PB10000'                                            # 别名
            if sku == 'EJ-WR':
                show = '有线耳机'                                            # 商品名称
            rows.append(dict(date=d, wh=wh, sup=sup, sku=show, qty=q * 6, amt=r2(q * 6 * price)))
    rows.append(dict(date=D(2026, 3, 2), wh='主仓', sup='东莞配件厂', sku='XP-NOREF', qty=50, amt=1250, note='新品第一次进货'))
    rows.append(dict(date=D(2026, 1, 15), wh='主仓', sup='深圳数码厂', sku='DL-C01', qty=-20, amt=-100, note='退货'))
    rows.append(dict(date=D(2025, 12, 20), wh=None, sup='义乌包材', sku='KM-IP15', qty=100, amt=380, note='仓库空着＝第一个仓库'))
    return rows


CG_BAD = [dict(date=D(2026, 1, 9), wh='主仓', sup='不认识的厂', sku='DL-C01', qty=1, amt=10, hint='供应商不在【往来单位】表'),
          dict(date=D(2026, 1, 9), wh='主仓', sup='深圳数码厂', sku='没有的SKU', qty=1, amt=10, hint='SKU 不在【商品】表'),
          dict(date=D(2026, 2, 10), wh='主仓', sup='示范快递', sku='DL-C01', amt=800, hint='要填数量', note='运费只填金额')]
KC_ROWS = [dict(wh='主仓', sku='DL-C01', type='期初', qty=5000, amt=25000), dict(wh='主仓', sku='CD-20W', type='期初', qty=2500, amt=45000),
           dict(wh='主仓', sku='CB-10K', type='期初', qty=1500, amt=60000), dict(wh='主仓', sku='EJ-BT1', type='期初', qty=2000, amt=70000),
           dict(wh='主仓', sku='KM-IP15', type='期初', qty=4000, amt=16000), dict(wh='主仓', sku='ZJ-01', type='期初', qty=1500, amt=12000),
           dict(wh='二仓', sku='DL-C02', type='期初', qty=2500, amt=17500), dict(wh='二仓', sku='KM-MO15', type='期初', qty=10000, amt=10000),
           dict(wh='二仓', sku='JS-M01', type='期初', qty=1000, amt=20000), dict(wh='马来海外仓', sku='EJ-BT1', type='期初', qty=500, amt=18000),
           dict(wh='马来海外仓', sku='CB-10K', type='期初', qty=500, amt=21000),
           dict(wh='主仓', sku='ZJ-02', type='期初', qty=300, amt=3600), dict(wh='主仓', sku=20001, type='期初', qty=1500, amt=4500),
           dict(wh='主仓', sku='DL-C03', type='期初', qty=500, amt=4000),
           dict(date=D(2026, 1, 25), wh='主仓', sku='DL-C01', type='盘盈', qty=10, amt=50, note='盘点多了'),
           dict(date=D(2026, 2, 26), wh='马来海外仓', sku='EJ-BT1', type='盘盈', qty=2, note='没填金额'),
           dict(date=D(2025, 12, 31), wh='二仓', sku='DL-C02', type='盘亏', qty=5, note='月底盘点少了'),
           dict(date=D(2026, 2, 20), wh='主仓', sku='CB-10K', type='报损', qty=3, amt=120),
           dict(date=D(2025, 11, 10), wh='主仓', sku='CB-10K', type='调拨', qty=50, towh='马来海外仓', note='发到海外仓'),
           dict(date=D(2026, 2, 5), wh='主仓', sku='DL-C01', type='调拨', qty=100, towh='甲备货仓', note='同一个主体'),
           dict(date=D(2026, 1, 20), wh='主仓', sku='ZJ-01', type='其他', qty=-3, amt=-24, note='样品拿走'),
           dict(date=D(2026, 3, 10), wh='二仓', sku='KM-MO15', type='盘亏', qty=8),
           dict(date=D(2025, 10, 1), wh='二仓', sku='DL-C02', type='期初', qty=100, amt=700, hint='（期初：日期不用填')]
KC_BAD = [dict(date=D(2026, 1, 5), wh='主仓', sku='DL-C01', qty=1, hint='类型没选'),
          dict(wh='主仓', sku='ZJ-02', type='期初', qty=5, hint='期初要填金额'),
          dict(date=D(2026, 1, 6), wh='主仓', sku='DL-C01', type='调拨', qty=5, towh='主仓', hint='调入仓库跟仓库一样')]


# ---------------------------------------------------------------- 资金台帐
def z(date, memo, inc=None, out=None, acct=None, store=None, party=None, peer=None, pamt=None, hint=None, **kw):
    r = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, store=store, party=party, peer=peer, pamt=pamt, hint=hint)
    r.update(kw)                       # cat / gco / rate typed over the light-green default
    return r


WD_RATE = {13: [None, 7.08, 7.10, 7.13, 7.12, 7.15]}     # 丁TK钱包 → 丁基本户 结汇的实际汇率
MYR_USD = [None, 0.2140, 0.2160, 0.2150, 0.2170, 0.2180]  # 林吉特 → 美元


def manual_withdrawals(k):
    """manual-bill wallets: withdraw down to 2000 on the 26th (amounts from the bills recorded so far)"""
    wallets = {}
    for si in MANUAL:
        w = STORES[si].get('wallet')
        if w:
            wallets.setdefault(w, []).append(si)
    banks = {'甲抖音二店钱包': '甲基本户', '乙淘宝支付宝': '乙基本户', '乙拼多多钱包': '乙基本户', '丙支付宝': '丙基本户', '丙视频号钱包': '丙基本户',
             '丁TK二店钱包': '丁PingPong美元', '丁Shopee菲律宾钱包': '丁基本户'}
    out = []
    zd = zd_rows()
    for w, sis in wallets.items():
        bal = [a[4] for a in ACCS if a[0] == w][0] or 0
        names = [STORES[s]['name'] for s in sis]
        events = [(r['date'], 0, wchg(r)) for r in zd if r['store'] in names]
        events += [(D(y, m, 26), 1, j) for j, (y, m) in enumerate(MONTHS)]
        for d, kind, v in sorted(events, key=lambda e: (e[0], e[1])):
            if kind == 0:
                bal = r2(bal + v)
                continue
            keep = 300000 if w == '丁Shopee菲律宾钱包' else 2000
            amt = int(max(0, bal - keep) // 1000) * 1000
            bal = r2(bal - amt)
            if v == k and amt > 0:
                if w == '丁Shopee菲律宾钱包':
                    out.append(z(d, '菲律宾钱包结汇到人民币', out=amt, acct=w, peer=banks[w], pamt=r2(amt * 0.126)))
                else:
                    out.append(z(d, f'{w}提现', out=amt, acct=w, peer=banks[w]))
    return out


def wchg(b):
    g = lambda key: b.get(key) or 0
    return g('settle') - g('pfee') - g('refund') - g('adpay') - g('pen') + g('pinc') - g('dep')


def zj_rows():
    rows = []
    for k, (y, m) in enumerate(MONTHS):
        e = mend(y, m)
        # 账单导入那几家的提现（资金台帐要记一行内部转账）
        if WD[0][k]:
            amt = WD[0][k] + (500 if (y, m) == (2026, 2) else 0)            # 2 月记错 500：提现对不上
            rows.append(z(D(y, m, 26), '抖音钱包提现', out=amt, acct='甲抖音钱包', peer='甲基本户'))
        if WD[3][k]:
            rows.append(z(D(y, m, 26), '京东钱包提现', out=WD[3][k], acct='甲京东钱包', peer='甲基本户'))
        if WD[13][k]:
            usd = WD[13][k]
            rows.append(z(D(y, m, 26), 'TK 钱包结汇到人民币', out=usd, acct='丁TK钱包', peer='丁基本户', pamt=r2(usd * WD_RATE[13][k])))
        if WD[15][k]:
            myr = WD[15][k]
            rows.append(z(D(y, m, 26), 'Shopee 马来钱包转 PingPong', out=myr, acct='丁Shopee马来钱包', peer='丁PingPong美元',
                          pamt=r2(myr * MYR_USD[k])))
        rows += manual_withdrawals(k)
        rows += [z(D(y, m, 20), '千川推广充值', out=6000, acct='甲基本户', store='甲·抖音旗舰店', cat='推广充值'),
                 z(D(y, m, 21), 'TikTok 广告充值', out=800, acct='丁PingPong美元', store='丁·TikTok美国店', cat='推广充值'),
                 z(D(y, m, 25), '付快递月结', out=9000, acct='甲基本户', party='示范快递'),
                 z(D(y, m, 25), '乙付快递月结', out=5000, acct='乙基本户', party='示范快递', gco='乙电商'),
                 z(e, '工资', out=30000, acct='甲基本户', cat='工资社保'),
                 z(e, '乙工资', out=12000, acct='乙基本户', cat='工资社保'),
                 z(e, '丁工资', out=15000, acct='丁基本户', cat='工资社保'),
                 z(e, '戊房租', out=3000, acct='戊基本户', party='房东', cat='房租水电'),
                 z(D(y, m, 27), '付深圳数码厂货款', out=200000, acct='甲基本户', party='深圳数码厂'),
                 z(D(y, m, 27), '付东莞配件厂货款', out=60000, acct='甲基本户', party='东莞配件厂'),
                 z(D(y, m, 12), '乙付东莞配件厂货款', out=30000, acct='乙基本户', party='东莞配件厂'),
                 z(D(y, m, 28), '丁付深圳数码厂（海外仓的货）', out=45000, acct='丁基本户', party='深圳数码厂', gco='丁跨境'),
                 z(D(y, m, 6), '丙交回甲（主仓发的货）', out=40000, acct='丙基本户', peer='甲基本户'),
                 z(D(y, m, 28), '丁交回甲（主仓发的货）', out=60000, acct='丁基本户', peer='甲基本户'),
                 z(D(y, m, 27), '甲转给戊（戊店铺的货款进了甲的钱包）', out=15000, acct='甲基本户', peer='戊基本户')]
        if k >= 1:
            rows.append(z(D(y, m, 15), '跨境物流头程', out=4000, acct='丁基本户', party='跨境货代', cat='跨境物流头程'))
            rows.append(z(D(y, m, 27), 'PingPong 美元结汇', out=2000, acct='丁PingPong美元', peer='丁基本户', pamt=r2(2000 * (7.05 + 0.02 * k))))
            rows.append(z(D(y, m, 27), 'PingPong 结汇手续费', out=10, acct='丁PingPong美元', cat='提现手续费'))
        # 店铺回款（没有钱包的店）
        for si, acct in ((4, '乙基本户'), (10, '丙基本户')):
            net, fee = settle_plan(si, k)
            if net:
                rows.append(z(D(y, m, 18), '京东回款' if si == 4 else '拼多多回款', inc=r2(net - fee), acct=acct, store=STORES[si]['name']))
        net, fee = settle_plan(17, k)
        if net:
            usd = r2(net - fee)
            half = r2(usd / 2)
            rows.append(z(D(y, m, 19), '速卖通放款到 PingPong', inc=half, acct='丁PingPong美元', store='丁·速卖通店'))
            rows.append(z(D(y, m, 19), '速卖通放款到连连（人民币）', inc=r2((usd - half) * (7.0 + 0.03 * k)), acct='丁连连人民币',
                          store='丁·速卖通店', pamt=r2(usd - half)))
    rows += [
        z(D(2025, 11, 5), '甲转给丙周转', out=20000, acct='甲基本户', peer='丙基本户'),
        z(D(2026, 3, 6), '丁还甲', out=30000, acct='丁基本户', peer='甲基本户'),
        z(D(2025, 11, 10), '老板私卡付东莞配件厂', out=8000, acct='老板私卡', party='东莞配件厂'),
        z(D(2026, 2, 14), '老板私卡买办公用品', out=650, acct='老板私卡', cat='办公费'),
        z(D(2025, 12, 9), '品牌推广（不分店）', out=3000, acct='甲基本户', cat='推广费（直接记费用）'),
        z(D(2025, 10, 10), '京东年费', out=6000, acct='甲基本户', store='甲·京东自营店', cat='平台年费服务费'),
        z(D(2026, 1, 15), '增值税', out=8200, acct='甲基本户', cat='税费'),
        z(D(2026, 1, 15), '乙增值税', out=1100, acct='乙基本户', cat='税费'),
        z(D(2025, 12, 31), '利息收入', inc=150, acct='甲基本户', cat='利息收入'),
        z(D(2026, 3, 31), '银行手续费', out=35, acct='乙基本户', cat='银行手续费'),
        z(D(2025, 10, 20), '交 Shopee 马来保证金', out=1540, acct='丁基本户', store='丁·Shopee马来店', cat='平台保证金', pamt=1000),
        z(D(2025, 10, 22), '交视频号保证金', out=2000, acct='丙基本户', store='丙·视频号店', cat='平台保证金'),
        z(D(2025, 11, 3), '李员工借支', out=2000, acct='现金', party='李员工'),
        z(D(2026, 1, 3), '李员工还款', inc=4000, acct='现金', party='李员工'),
        z(D(2025, 11, 20), '借入小额贷款', inc=50000, acct='乙基本户', party='小额贷款公司'),
        z(D(2026, 1, 20), '还小额贷款', out=10000, acct='乙基本户', party='小额贷款公司'),
        z(D(2026, 1, 20), '借款利息', out=450, acct='乙基本户', cat='借款利息'),
        z(D(2025, 10, 8), '张老板投入丁跨境', inc=100000, acct='丁基本户', party='张老板'),
        z(D(2026, 3, 28), '甲分红', out=30000, acct='甲基本户', party='张老板', cat='股东取用分红'),
        z(D(2025, 12, 31), '所得税', out=2000, acct='甲基本户', cat='所得税'),
        z(D(2026, 3, 18), '丁付甲的软件费', out=1200, acct='丁基本户', cat='软件服务费', gco='甲贸易'),
        z(D(2026, 1, 10), '卖废纸箱', inc=300, acct='现金', cat='其他收入'),
        z(D(2026, 2, 15), '房东押金退回', inc=2000, acct='戊基本户', party='房东', cat='往来款'),
        z(D(2026, 1, 18), '丙付视频号店的客服工资', out=4000, acct='丙基本户', store='丙·视频号店', cat='工资社保'),
        z(D(2026, 2, 8), '拼多多推广（直接记费用）', out=800, acct='乙基本户', store='乙·拼多多店', cat='推广费（直接记费用）'),
        z(D(2026, 3, 2), '抖音二店钱包付快递费', out=500, acct='甲抖音二店钱包', store='甲·抖音二店', cat='快递费结算'),
        z(D(2026, 2, 27), 'TK 二店按实际汇率结汇', out=1000, acct='丁TK二店钱包', peer='丁基本户', pamt=7300, rate=7.30),
    ]
    return sorted(rows, key=lambda r: r['date'])                                 # 照日期记（余额才接得上）


ZJ_BAD = [z(D(2025, 9, 28), '开账前的', inc=1000, acct='甲基本户', cat='其他收入', hint='（开账以前的'),
          z(D(2026, 2, 5), '没分类的支出', out=1500, acct='甲基本户', hint='收支类别没选'),
          z(D(2026, 2, 6), '单位写错', out=800, acct='乙基本户', party='东莞配件', cat='付货款', hint='往来单位不在【往来单位】表'),
          z(D(2026, 2, 7), '转给自己', out=100, acct='甲基本户', peer='甲基本户', hint='对方账户不对'),
          z(D(2026, 2, 8), '两边都填', inc=100, out=100, acct='甲基本户', cat='其他收入', hint='一行只填收入或支出一边'),
          z(D(2026, 2, 9), '结汇没填对方金额', out=300, acct='丁TK钱包', peer='丁基本户', hint='对方账户的币种不一样，要填对方金额'),
          z(D(2026, 2, 9), '归属主体写错', out=60, acct='甲基本户', cat='办公费', gco='己公司', hint='归属主体不在【基础资料】② 主体')]


def dz_rows():
    """auto: 对方余额 = our balance on that day + off (worked out by the model)"""
    return [dict(date=D(2025, 12, 31), acct='甲基本户', auto=True),
            dict(date=D(2026, 3, 31), acct='丁TK钱包', auto=True, off=-12.5, hint='注意：跟对方余额对不上'),
            dict(date=D(2026, 2, 28), store='乙·淘宝店', auto=True),
            dict(date=D(2026, 3, 31), store='乙·淘宝店', auto=True, off=300, hint='注意：跟对方余额对不上'),
            dict(date=D(2026, 3, 31), party='深圳数码厂', co='甲贸易', auto=True),
            dict(date=D(2026, 2, 28), party='东莞配件厂', auto=True, off=-1000, hint='注意：跟对方余额对不上'),
            dict(date=D(2026, 3, 31), acct='乙拼多多钱包', auto=True),
            dict(date=D(2026, 2, 28), store='丁·Shopee马来店', auto=True, note='平台后台显示的待结算')]


DZ_BAD = [dict(date=D(2026, 3, 31), acct='甲基本户', store='乙·淘宝店', theirs=1, hint='账户、店铺、供应商只填一个'),
          dict(date=D(2026, 3, 31), acct='乙基本户', hint='没填对方余额')]
FP_ROWS = [dict(date=D(2025, 12, 31), dir='销项', co='甲贸易', no='12月汇总', cnt=35, amt=88495.58, tax=11504.42),
           dict(date=D(2026, 3, 31), dir='销项', store='甲·京东自营店', no='3月汇总', cnt=12, amt=26548.67, tax=3451.33),
           dict(date=D(2026, 2, 28), dir='销项', store='乙·淘宝店', cnt=20, amt=19801.98, tax=198.02),
           dict(date=D(2025, 10, 20), dir='进项', party='深圳数码厂', no='25440000000000000001', amt=72566.37, tax=9433.63),
           dict(date=D(2026, 1, 20), dir='进项', party='深圳数码厂', no='26440000000000000002', amt=73451.33, tax=9548.67, total=83000),
           dict(date=D(2026, 2, 20), dir='进项', co='乙电商', no='26440000000000000003', amt=1000, tax=130, hint='注意：进项没填供应商'),
           dict(date=D(2026, 3, 15), dir='进项', party='东莞配件厂', co='丙科技', amt=16460.18, tax=2139.82)]
FP_BAD = [dict(date=D(2026, 3, 15), co='甲贸易', amt=100, tax=13, hint='方向没选'),
          dict(date=D(2026, 3, 16), dir='进项', party='张老板', amt=100, hint='主体没选')]


def data():
    bad = lambda lst: [] if CLEAN[0] else lst
    return dict(stores=STORES + bad(STORES_BAD), parties=PARTIES + bad(PARTIES_BAD), qc=OPENINGS, qc_bad=bad(OPENINGS_BAD),
                skus=SKUS + bad(SKUS_BAD), kw=KW_EXTRA + bad(KW_BAD),
                xs=xs_rows() + bad(XS_BAD), ck=ck_paste(), zd=zd_rows() + bad(ZD_BAD), dr=dr_paste(), cg=cg_rows() + bad(CG_BAD),
                kc=KC_ROWS + bad(KC_BAD), zj=zj_rows() + bad(ZJ_BAD), dz=dz_rows() + bad(DZ_BAD), fp=FP_ROWS + bad(FP_BAD))


def fill_entry(wb, dz_theirs, alloc=None):
    """write the books into the entry book; dz_theirs = list of the 对方余额 for the 对账登记 rows (worked out by the model)"""
    from presets109 import KEYWORDS
    d = data()
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = TITLE
    jc[f'B{SET["open"]}'] = OPEN
    if alloc:
        jc[f'B{SET["alloc"]}'] = alloc
    for i, row in enumerate(COS):
        for k, v in zip(('name', 'full', 'ttype', 'note'), row):
            jc[f'{COc[k]}{CO0 + i}'] = v
    for i, row in enumerate(WHS):
        for k, v in zip(('name', 'co', 'type', 'note'), row):
            jc[f'{WHc[k]}{WH0 + i}'] = v
    for i, row in enumerate(ACCS):
        for k, v in zip(('name', 'co', 'type', 'cur', 'open', 'orate', 'no', 'note'), row):
            if k == 'orate' and v is None:
                continue                                                 # keep the light-green default
            jc[f'{ACCc[k]}{ACC0 + i}'] = v
    hl = wb[HL]
    codes = ['CNY', 'USD', 'MYR', 'PHP', 'THB', 'VND', 'SGD', 'IDR', 'TWD', 'GBP']
    for cur, months in RATES.items():
        k = codes.index(cur) + 1
        for i, (bk, en) in enumerate(months):
            hl[f'{HL_IN[k][0]}{R0 + i}'] = bk
            hl[f'{HL_IN[k][1]}{R0 + i}'] = en
    ws = wb[SP]
    for i, s in enumerate(d['skus']):
        for k, v in zip(('code', 'name', 'cat', 'spec', 'unit', 'a1', 'a2', 'a3', 'ref', 'price', 'state'), s[:11]):
            ws[f'{SPc[k]}{R0 + i}'] = v
    ws = wb[DP]
    for i, st in enumerate(d['stores']):
        for k in DP_INPUT + ['cur']:
            if k in st:
                ws[f'{DPc[k]}{R0 + i}'] = st[k]
    ws = wb[DW]
    for i, p in enumerate(d['parties']):
        for k, v in zip(('name', 'type', 'dco', 'need'), p[:4]):
            ws[f'{DWc[k]}{R0 + i}'] = v
    ws = wb[QC]
    for i, (it, co, party, amt) in enumerate(d['qc']):
        for k, v in zip(('item', 'co', 'party', 'amt'), (it, co, party, amt)):
            ws[f'{QCc[k]}{R0 + i}'] = v
    for j, q in enumerate(d['qc_bad']):
        for k in ('item', 'co', 'party', 'amt'):
            ws[f'{QCc[k]}{R0 + len(d["qc"]) + j}'] = q.get(k)
    ws = wb[FL]
    for j, (pf, kw, pj, nt) in enumerate(d['kw']):
        r = R0 + len(KEYWORDS) + j
        for k, v in zip(('plat', 'kw', 'pj', 'note'), (pf, kw, pj, nt)):
            ws[f'{FLc[k]}{r}'] = v

    def put(sh, C, rows, keys):
        w = wb[sh]
        for i, r in enumerate(rows):
            for k in keys:
                if k in r and r[k] is not None:
                    w[f'{C[k]}{R0 + i}'] = r[k]
    put(XS, XSc, d['xs'], XS_INPUT + XS_CALC)
    put(ZD, ZDc, d['zd'], ZD_INPUT)
    put(CG, CGc, d['cg'], CG_INPUT)
    put(KC, KCc, d['kc'], KC_INPUT)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ZJ_CALC)
    rows = [dict(r, theirs=t) for r, t in zip(d['dz'], dz_theirs)]
    put(DZ, DZc, rows, DZ_INPUT)
    put(FP, FPc, d['fp'], FP_INPUT + FP_CALC)
    w = wb[CK]
    for i, r in enumerate(d['ck']):
        rr = R0 + i
        for j, v in enumerate(r['cells']):
            if v is not None:
                w.cell(rr, j + 1).value = v
        for k in ('st_in', 'd_in', 'w_in'):
            if r.get(k) is not None:
                w[f'{CKc[k]}{rr}'] = r[k]
    w = wb[DR]
    for i, r in enumerate(d['dr']):
        rr = R0 + i
        for j, v in enumerate(r['cells']):
            if v is not None:
                w.cell(rr, j + 1).value = v
        for k in ('st_in', 'pj_in'):
            if r.get(k) is not None:
                w[f'{DRc[k]}{rr}'] = r[k]
